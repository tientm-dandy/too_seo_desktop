"""Perplexity adapter using Gemini UI, Excel, capture, ImgBB and overview code.

PER alone supplies authentication/answer DOM and conservative scheduling. User
assignment is decided before running; service barriers never trigger failover.
"""
from __future__ import annotations
import json
import os
import tempfile
import shutil
import time
from contextlib import ExitStack
from datetime import datetime
from copy import copy
from pathlib import Path
from urllib.parse import urlparse

from features.gemini_grok_checker import engine as gg
from features.gemini_grok_checker.dom_scripts import HIGHLIGHT_JS, FIND_PROMPT_JS
from features.gemini_grok_checker.profiles import get_profile, parse_profiles, profile_lock
from .adapter import URL, BARRIERS, PerError, create_driver, require_authenticated, snapshot, submit, Completion
from .banks import bank_dictionary, detected_banks
from openpyxl import Workbook, load_workbook

PROVIDER='perplexity'
# Same Unicode traversal, geometry/ranges/overlay as Gemini; retain PER's
# case-insensitive keyword contract without changing Gemini's strict matcher.
PER_HIGHLIGHT_JS=HIGHLIGHT_JS.replace("String(s||'').normalize('NFC')", "String(s||'').normalize('NFC').toLocaleLowerCase()")
PER_HIGHLIGHT_JS=PER_HIGHLIGHT_JS.replace("[data-toolseo-gg-overlay]';","[data-toolseo-gg-overlay],sup,.citation,[data-testid*=citation],[data-testid*=source]';")
PER_HIGHLIGHT_JS=PER_HIGHLIGHT_JS.replace("if(el.nodeType===3){append(el.nodeValue||'',el);return;}",r"if(el.nodeType===3){if(!/^(https?:\/\/|www\.)\S+$/i.test((el.nodeValue||'').trim()))append(el.nodeValue||'',el);return;}")
PROMPT_SELECTORS=['h1','[data-testid="user-message"]','[data-message-author-role="user"]']

class PerCheckpoint(gg.ExcelCheckpoint):
    """Private resumable workbook + one-sheet public PER report.

    The private Results/Overview/BANK_DETAIL checkpoint lives next to local
    screenshots; the user-selected .xlsx path always contains ONLY the six
    columns from the reference PER Google Sheet. Public exports are atomic.
    """
    PUBLIC_HEADERS = ('STT', 'Prompt', 'PER - URL ảnh',
                      'PER - Trạng thái lần check', 'PER - Link nguồn',
                      'PER - Từ khóa bắt được')

    @staticmethod
    def checkpoint_for(report_path: Path) -> Path:
        report_path = Path(report_path)
        return report_path.parent / (report_path.stem + '_Images') / 'PER_checkpoint.xlsx'

    def __init__(self, report_path: Path, jobs, resume=False):
        self.report_path = Path(report_path)
        checkpoint_path = self.checkpoint_for(self.report_path)
        super().__init__(checkpoint_path, jobs, resume)

    def export_public(self):
        """Publish only the clean six-column PER sheet, including partial runs."""
        report = Workbook()
        ws = report.active
        ws.title = 'PER'
        for row in self.summary.iter_rows(min_row=1, max_col=6):
            for src in row:
                dest = ws.cell(src.row, src.column)
                dest.value = src.value
                if isinstance(dest.value, str):
                    # User prompt / third-party source text is NEVER a formula.
                    dest.data_type = 's'
                if src.has_style:
                    # Styles cannot be moved by raw _style index between
                    # different workbooks: copy each style object instead.
                    dest.font = copy(src.font)
                    dest.fill = copy(src.fill)
                    dest.border = copy(src.border)
                    dest.alignment = copy(src.alignment)
                    dest.protection = copy(src.protection)
                    dest.number_format = src.number_format
        for col in 'ABCDEF':
            if col in self.summary.column_dimensions:
                ws.column_dimensions[col].width = self.summary.column_dimensions[col].width
        for row_index, dim in self.summary.row_dimensions.items():
            if dim.height is not None:
                ws.row_dimensions[row_index].height = dim.height
        ws.freeze_panes = 'C2'
        ws.auto_filter.ref = f'A1:F{ws.max_row}'
        for index, title in enumerate(self.PUBLIC_HEADERS, 1):
            ws.cell(1, index).value = title
        ws.sheet_view.showGridLines = False
        report.active = 0
        self.report_path.parent.mkdir(parents=True, exist_ok=True)
        fd, temp_path = tempfile.mkstemp(prefix='.per_report_', suffix='.xlsx',
                                         dir=self.report_path.parent)
        os.close(fd)
        try:
            report.save(temp_path)
            os.replace(temp_path, self.report_path)
        except Exception as exc:
            raise gg.CheckpointError('Không cập nhật được file PER 6 cột '
                                     f'{self.report_path} (đóng Excel nếu đang mở): {exc}') from exc
        finally:
            report.close()
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    def update(self, job, **kwargs):
        super().update(job, **kwargs)
        self.export_public()

    def provider_progress(self):
        processed=sum(bool(self.sheet.cell(row,7).value) for row in self.positions.values())
        confirmed=sum(self.sheet.cell(row,7).value in gg.DONE for row in self.positions.values())
        return {PROVIDER:dict(total=len(self.jobs),processed=processed,confirmed=confirmed)}

    @staticmethod
    def config_value(args, users):
        config=dict(mode='PER_GEMINI_V2',profiles=users,profile_root=str(Path(args.profile_root).resolve()),
                    tabs=args.tabs,link_type=args.link_type,keyword_box=not args.no_keyword_box,clock_box=not args.no_clock_box)
        return json.dumps(config,sort_keys=True)

    @classmethod
    def validate_saved_config(cls, book, args, users):
        if '_PER_CONFIG' not in book:
            raise ValueError('Checkpoint không thuộc PER Gemini-format v2; không tự chuyển đổi file cũ.')
        if book['_PER_CONFIG']['A1'].value != cls.config_value(args,users):
            raise ValueError('Cấu hình profile/tab/ảnh khác checkpoint PER; chọn file đúng hoặc chạy mới.')

    def validate_config(self, args, users):
        value=self.config_value(args,users)
        if '_PER_CONFIG' in self.book:
            self.validate_saved_config(self.book,args,users)
        else:
            if args.resume:raise ValueError('Checkpoint không thuộc PER Gemini-format v2; không tự chuyển đổi file cũ.')
            ws=self.book.create_sheet('_PER_CONFIG');ws['A1']=value;ws.sheet_state='hidden'
        for c in self.summary[1]:
            if isinstance(c.value,str):c.value=c.value.replace('Perplexity -','PER -')
        self.save()

    def save_banks(self,job,names):
        if 'BANK_DETAIL' not in self.book:
            self.book.create_sheet('BANK_DETAIL').append(['Dòng Excel','Lần check','Job ID','Nền tảng','Ngân hàng theo từ điển'])
        ws=self.book['BANK_DETAIL'];key=f'perplexity_row{job.excel_row}_check{job.check_index}'
        for row in range(ws.max_row,1,-1):
            if ws.cell(row,3).value==key:ws.delete_rows(row)
        for name in names:ws.append([job.excel_row,job.check_index,key,'PER',name])
        self.save()


def assigned_batches(jobs,users,tabs):
    if not 1<=tabs<=10:raise ValueError('Tab/batch phải từ 1 đến 10')
    return [(users[(i//tabs)%len(users)],jobs[i:i+tabs]) for i in range(0,len(jobs),tabs)]


def saved_result(output,job):
    row=output.positions[job.key]
    def v(c):return output.sheet.cell(row,c).value
    def lines(c):return str(v(c) or '').splitlines()
    counts=json.loads(v(19) or '{}')
    return dict(profile=str(v(6) or ''),status=str(v(7) or ''),answer=str(v(10) or ''),
        count=int(v(8) or 0),matched=[k for k in job.keywords if counts.get(k,0)],
        links=lines(11),source_note=str(v(12) or ''),images=lines(13),remote_images=lines(14),
        evidence=str(v(15) or ''),error=str(v(16) or ''),capture_status=str(v(18) or ''),
        keyword_counts=counts,conversation_url=str(v(20) or ''))


def upload_evidence(result,key):
    if not key:return result
    images=result.get('images',[]);remote=result.setdefault('remote_images',[])
    for path in images[len(remote):]:
        try:
            gg.smart_capture.validate_image(Path(path))
            remote.append(gg.upload_imgbb(path,key))
        except Exception as exc:
            result['error']=(result.get('error','')+'; ImgBB: '+type(exc).__name__).strip('; ')
            break # bounded; retry missing upload on explicit Resume, not prompt
    if len(remote)==len(images) and images:
        result['error']='; '.join(x.strip() for x in result.get('error','').split(';') if not x.strip().startswith('ImgBB:'))
    return result


def finish_evidence(driver,job,root,result,pictures,key,stop):
    try:
        links,note=gg.citations(driver,root)
        result.update(links=[u for u in links if urlparse(u).hostname not in ('www.perplexity.ai','perplexity.ai')],source_note=note)
    except Exception as exc:result['error']='Citation: '+type(exc).__name__
    for attempt in range(2):
        if stop():
            result.update(capture_status='Lỗi',error='Dừng trước chụp; giữ kết quả keyword');break
        try:
            snap=snapshot(driver)
            if gg.normalize(snap['text']).split()!=gg.normalize(result['answer']).split():
                raise RuntimeError('Answer changed before capture')
            root=snap['root']
            prompt_root=driver.execute_script(FIND_PROMPT_JS,root,PROMPT_SELECTORS,job.prompt)
            target=pictures/f'per_row{job.excel_row}_check{job.check_index}.png'
            images,mode=gg.capture(driver,root,tuple(result.get('matched') or job.keywords),target,
                absent=not bool(result.get('count')),prompt_root=prompt_root,highlight_script=PER_HIGHLIGHT_JS)
            result.update(images=images,evidence=mode,capture_status='Đã xác minh',error='')
            break
        except PerError:raise
        except Exception as exc:
            if attempt==1:result.update(capture_status='Lỗi',error='Ảnh: '+str(exc))
    return upload_evidence(result,key)


def finish_answer(driver,job,snap,profile,output,pictures,key,stop):
    root=snap['root']
    data=driver.execute_script(PER_HIGHLIGHT_JS,root,list(job.keywords),False) or {}
    if not data.get('valid'):raise PerError('ANSWER_INCOMPLETE','Không xác minh được root của câu trả lời')
    counts=data['counts'];matched=[k for k in job.keywords if counts.get(k,0)]
    result=dict(profile=profile.name,status='Xuất hiện' if matched else 'Không xuất hiện',
        answer=snap['text'],count=sum(counts.values()),matched=matched,keyword_counts=counts,
        conversation_url=snap['url'],capture_status='Chưa chụp',error='')
    output.update(job,**result) # answer checkpoint BEFORE capture/upload
    output.save_runtime(job,profile=profile.name,state='ANSWER_COMPLETE',url=snap['url'])
    banks=bank_dictionary();aliases=list(dict.fromkeys(a for values in banks.values() for a in values))
    found=driver.execute_script(PER_HIGHLIGHT_JS,root,aliases,False) or {}
    output.save_banks(job,detected_banks(found.get('counts',{}),banks))
    result=finish_evidence(driver,job,root,result,pictures,key,stop)
    output.update(job,**result);gg.emit_result_event(output,job)


def observe_saved(driver,job,profile,output,pictures,key,stop):
    """Resume evidence/observation only; never resend an uncertain submitted job."""
    saved=saved_result(output,job)
    if output.keyword_done(job) and output.valid_done(job):
        output.update(job,**upload_evidence(saved,key));gg.emit_result_event(output,job);return
    url=saved['conversation_url'];parsed=urlparse(url)
    if parsed.scheme!='https' or parsed.hostname not in ('www.perplexity.ai','perplexity.ai') or not parsed.path.startswith('/search/'):
        if output.keyword_done(job):
            saved.update(capture_status='Lỗi',error='Resume ảnh: không có URL hội thoại xác minh; không gửi lại prompt')
            output.update(job,**saved)
        else:
            output.update(job,profile=profile.name,status='ANSWER_INCOMPLETE',error='Lượt đã gửi không có URL hội thoại; không tự gửi lại',conversation_url=url)
        gg.emit_result_event(output,job);return
    # Resume checks the previously submitted URL in the EXISTING tab.
    # No extra startup/home tab is left beside the observation tab.
    home=driver.current_window_handle
    try:
        driver.get(url);state=Completion();deadline=time.monotonic()+45
        while time.monotonic()<deadline and not stop():
            snap=snapshot(driver)
            if state.observe(snap,time.monotonic()):
                if output.keyword_done(job):
                    if gg.normalize(snap['text']).split()!=gg.normalize(saved['answer']).split():
                        raise PerError('ANSWER_INCOMPLETE','Hội thoại khác câu trả lời đã lưu')
                    output.update(job,**finish_evidence(driver,job,snap['root'],saved,pictures,key,stop))
                    gg.emit_result_event(output,job)
                else:finish_answer(driver,job,snap,profile,output,pictures,key,stop)
                return
            time.sleep(.7)
        gg.log('Resume chưa có câu trả lời xác minh:',job.key)
    finally:
        driver.switch_to.window(home)


def keep_one_startup_tab(driver):
    """ChromeDriver creates a usable first tab: never add an unused PER tab.

    A dedicated profile may also restore stale windows from a previous run.
    Close only those extra handles, keeping the current ChromeDriver tab.
    """
    home=driver.current_window_handle
    for handle in list(driver.window_handles):
        if handle==home:
            continue
        driver.switch_to.window(handle)
        driver.close()
    driver.switch_to.window(home)
    return home


def run_batch(driver,jobs,profile,output,pictures,key,stop,timeout=180):
    """Strict tab-by-tab scheduler: send > wait > verify > capture > save.

    The existing first Chrome tab IS tab 1. No cross-tab polling and no
    dispatching tab 2 before tab 1 is resolved. At most `len(jobs)` tabs are
    present in the batch, and only this batch's extra tabs are closed.
    """
    if not jobs:
        return None
    home=driver.current_window_handle
    opened=[]
    blocked=None
    try:
        for index,job in enumerate(jobs):
            if stop():
                break
            if index==0:
                driver.switch_to.window(home)
            else:
                driver.switch_to.new_window('tab')
                opened.append(driver.current_window_handle)
            tab=driver.current_window_handle
            sent=False
            result_recorded=False
            output.save_runtime(job,profile=profile.name,state='NOT_SENT',status='Chưa gửi')
            try:
                # Never inherit prior conversation from the reusable first tab.
                driver.get(URL)
                require_authenticated(driver,stop)
                output.save_runtime(job,profile=profile.name,state='SUBMITTING',tab=tab,
                    sent_at=datetime.now().astimezone().isoformat(),url=gg.safe_url(driver),status='Đang gửi')
                state=submit(driver,job.prompt,stop)
                sent=True
                output.save_runtime(job,profile=profile.name,state='SUBMITTED',tab=tab,
                    url=gg.safe_url(driver),status='Đang theo dõi')
                gg.emit_ui_event('sent',provider=PROVIDER,row=job.excel_row,
                    check_index=job.check_index,profile=profile.name,tab=index+1,
                    batch_size=len(jobs))
                started=time.monotonic()
                while not stop():
                    snap=snapshot(driver)
                    now=time.monotonic()
                    if state.observe(snap,now):
                        finish_answer(driver,job,snap,profile,output,pictures,key,stop)
                        result_recorded=True
                        break
                    if now-started>=timeout:
                        output.update(job,profile=profile.name,
                            status='ANSWER_INCOMPLETE' if state.saw_text else 'TIMEOUT',
                            answer=snap['text'],conversation_url=snap['url'],
                            error='Đã gửi nhưng chưa xác nhận được câu trả lời hoàn tất')
                        gg.emit_result_event(output,job)
                        result_recorded=True
                        break
                    # Poll ONLY the current tab until resolved or timed out.
                    time.sleep(.7)
                if stop() and not result_recorded:
                    output.save_runtime(job,profile=profile.name,
                        state='STOPPED' if sent else 'NOT_SENT',
                        url=gg.safe_url(driver),
                        status='Đã dừng' if sent else 'Chưa gửi',
                        evidence={'reason':'User stop','sent':sent})
                    gg.emit_result_event(output,job)
                    result_recorded=True
            except gg.CheckpointError:
                raise
            except Exception as exc:
                status=exc.status if isinstance(exc,PerError) else 'BROWSER_ERROR'
                if not output.keyword_done(job):
                    # update() writes a complete row (including URL), so always
                    # preserve the dispatch URL in the result and runtime.
                    saved_url=gg.safe_url(driver)
                    if status in ('SEND_NOT_CONFIRMED','SEND_BUTTON_NOT_FOUND'):
                        runtime='NOT_SENT'  # safe to retry on explicit Resume
                    elif status=='SUBMISSION_UNCERTAIN':
                        runtime='SUBMISSION_UNCERTAIN'  # NEVER blindly resubmit
                    elif sent:
                        runtime='SUBMITTED'
                    elif status in ('INPUT_NOT_FOUND','AUTH_UNVERIFIED') or (
                            status=='AUTH_REQUIRED' and output.runtime(job)['state']=='NOT_SENT'):
                        runtime='NOT_SENT'
                    else:
                        runtime='SUBMISSION_UNCERTAIN' if output.runtime(job)['state']=='SUBMITTING' else 'NOT_SENT'
                    output.update(job,profile=profile.name,status=status,
                        error=str(exc),conversation_url=saved_url)
                    output.save_runtime(job,profile=profile.name,state=runtime,url=saved_url,
                        evidence={'reason':status,'sent_confirmed':sent})
                else:
                    saved=saved_result(output,job)
                    saved.update(capture_status='Lỗi',error=status+': '+str(exc))
                    output.update(job,**saved)
                gg.emit_result_event(output,job)
                result_recorded=True
                if status in BARRIERS or status in ('AUTH_UNVERIFIED','BROWSER_ERROR'):
                    blocked=status
            if blocked or stop():
                break
    finally:
        # Close only tabs 2..N, leaving the original startup tab reusable.
        for tab in reversed(opened):
            try:
                if tab in driver.window_handles:
                    driver.switch_to.window(tab)
                    driver.close()
            except Exception as exc:
                gg.log('PER_TAB_CLEANUP_ERROR:',type(exc).__name__)
        try:
            driver.switch_to.window(home)
        except Exception:
            pass
    return blocked


def run_checks(args):
    gg._set_windows_dpi_awareness()
    users=parse_profiles(args.profiles)
    if not 1<=args.tabs<=10:raise ValueError('Tab/batch phải từ 1 đến 10')
    if not args.keyword_value:raise ValueError('Nhập keyword trực tiếp trong UI')
    gg.configure_runtime(link_type=args.link_type,upload_overview=args.upload_overview,
                         clock_box=not args.no_clock_box,keyword_box=not args.no_keyword_box)
    jobs=gg.load_jobs(Path(args.input),args.sheet,args.start_row,args.prompt_col,2,[PROVIDER],args.keyword_value,args.checks_per_prompt)
    if not jobs:raise ValueError('Không có prompt')
    path=Path(args.output)
    checkpoint_path=PerCheckpoint.checkpoint_for(path)
    if not args.resume and (path.exists() or checkpoint_path.exists()):
        raise ValueError('Output hoặc checkpoint đã tồn tại; chọn Resume hoặc file mới')
    if args.resume:
        if not checkpoint_path.is_file():
            # One-time compatibility with PER sequential hotfix workbooks where
            # the full Results/Overview checkpoint was the visible output file.
            if not path.is_file():
                raise ValueError('Không tìm thấy checkpoint PER để Resume')
            probe=load_workbook(path,read_only=True)
            try:
                legacy=('_PER_CONFIG' in probe and 'Results' in probe)
                if legacy:
                    PerCheckpoint.validate_saved_config(probe,args,users)
            finally:
                probe.close()
            if not legacy:
                raise ValueError('Thiếu checkpoint trong thư mục _Images; không thể Resume từ báo cáo PER 6 cột đơn thuần')
            checkpoint_path.parent.mkdir(parents=True,exist_ok=True)
            shutil.copy2(path,checkpoint_path)
        probe=load_workbook(checkpoint_path,read_only=True)
        try:
            if '_PER_CONFIG' not in probe:
                raise ValueError('Resume cần checkpoint PER đã lưu, không dùng Excel báo cáo 6 cột')
            # ExcelCheckpoint.__init__ rebuilds and saves the summary. Reject
            # changed user order/tab assignment BEFORE it can touch the file.
            PerCheckpoint.validate_saved_config(probe,args,users)
        finally:
            probe.close()
    output=PerCheckpoint(path,jobs,args.resume);resources=ExitStack();driver=None;current=None;code=0
    captured_this_run=False
    pictures=path.parent/(path.stem+'_Images');key=os.environ.get('TOOLSEO_GG_IMGBB_KEY','').strip()
    stop=lambda:bool(args.stop_file and Path(args.stop_file).exists())
    try:
        output.validate_config(args,users)
        output.export_public()
        completed,counts=gg.progress_counts(output)
        gg.emit_ui_event('started',total=len(jobs),completed=completed,counts=counts)
        for job in jobs:
            if output.sheet.cell(output.positions[job.key],7).value:gg.emit_result_event(output,job)
        for batch_no,(number,batch) in enumerate(assigned_batches(jobs,users,args.tabs),1):
            if stop():code=130;break
            pending=[]
            for job in batch:
                result=saved_result(output,job)
                if output.valid_done(job):
                    if key and len(result['remote_images'])<len(result['images']):
                        output.update(job,**upload_evidence(result,key));gg.emit_result_event(output,job)
                    continue
                pending.append(job)
            if not pending:continue
            if current!=number:
                if driver:driver.quit();driver=None
                resources.close();resources=ExitStack()
                profile=get_profile(Path(args.profile_root),number)
                resources.enter_context(profile_lock(profile));driver=create_driver(profile);current=number
                keep_one_startup_tab(driver)
                driver.get(URL)
                try:require_authenticated(driver,stop)
                except PerError as exc:
                    gg.log(exc.status,str(exc));code=2;break
            gg.emit_ui_event('batch',provider=PROVIDER,batch=batch_no,profile=profile.name,tabs=len(pending))
            fresh=[]
            try:
                for job in pending:
                    if output.keyword_done(job) or output.needs_observation(job):
                        observe_saved(driver,job,profile,output,pictures,key,stop)
                    else:fresh.append(job)
                blocked=run_batch(driver,fresh,profile,output,pictures,key,stop)
                if any(saved_result(output,job)['images'] for job in fresh):
                    captured_this_run=True
                if blocked:gg.log('DỪNG DỊCH VỤ:',blocked);code=2;break
            except PerError as exc:gg.log(exc.status,str(exc));code=2;break
        if stop():code=130
        # Reuse an already generated/uploaded overview when Resume only replays results.
        overview=output.book['Overview'] if 'Overview' in output.book else None
        overview_ready=bool(args.resume and overview is not None and overview.max_row>1 and
            all(Path(str(overview.cell(r,4).value or '')).is_file() and
                (not args.upload_overview or bool(overview.cell(r,5).value)) for r in range(2,overview.max_row+1)))
        # Existing overview is stale if any capture was made this run.
        if not overview_ready or captured_this_run:
            gg.create_and_save_overviews(output,key,upload=args.upload_overview,providers=(PROVIDER,))
        complete,counts=gg.progress_counts(output)
        gg.emit_ui_event('summary',completed=complete,counts=counts,output=str(path))
        output.export_public()
        if code==0 and (complete<len(jobs) or any(not output.valid_done(j) for j in jobs) or
                       (key and any(len(saved_result(output,j)['remote_images'])<len(saved_result(output,j)['images']) for j in jobs))):code=1
        return code
    finally:
        if driver:
            try:driver.quit()
            except Exception:pass
        resources.close();output.book.close()


def main(argv=None):
    args=gg.make_parser().parse_args(argv)
    try:
        if args.login_user:
            from .login import login_profile
            args.finish_file=Path(args.finish_file)
            return login_profile(args)
        return run_checks(args)
    except Exception as exc:
        gg.log('PER_ERROR:',type(exc).__name__,str(exc));return 1
