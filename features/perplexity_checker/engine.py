"""Isolated PER worker. Shared GPT input, output, events and screenshot primitives."""
import argparse,time,traceback
from contextlib import ExitStack
from features.gemini_grok_checker.profiles import default_profile_root,get_profile,profile_lock
from pathlib import Path
from selenium.common.exceptions import WebDriverException,TimeoutException,NoSuchWindowException,InvalidSessionIdException
from engine.gpt_checker_v33 import load_prompts,emit_ui_event
from .adapter import create_driver,snapshot,submit,URL,PerError,BARRIERS,require_authenticated
from .banks import keywords,bank_dictionary,detected_banks,contextual_candidates
from .checkpoint import Checkpoint
from .gpt_matcher import MATCH_JS
from .capture import capture

def parser():
    p=argparse.ArgumentParser(description='Perplexity signed-in persistent profile checker')
    p.add_argument('excel',type=Path,nargs='?');p.add_argument('--output',type=Path)
    p.add_argument('--profile-root',type=Path,default=default_profile_root())
    p.add_argument('--profile',type=int,default=1)
    p.add_argument('--login-user',type=int)
    p.add_argument('--finish-file',type=Path)
    p.add_argument('--keyword-value',action='append',default=[])
    p.add_argument('--checks-per-prompt',type=int,default=3)
    p.add_argument('--max-tabs',type=int,default=1)
    p.add_argument('--timeout',type=int,default=150)
    p.add_argument('--prompt-indices',default='',help='1,3,5-8; indices of nonempty prompts')
    p.add_argument('--bank-dictionary',type=Path)
    p.add_argument('--no-screenshot',action='store_true');p.add_argument('--no-keyword-box',action='store_true')
    p.add_argument('--resume',action='store_true');p.add_argument('--stop-file',type=Path)
    return p

def selected_prompts(prompts,selection):
    if not selection.strip():return prompts
    indices=set()
    for part in selection.split(','):
        bounds=[int(x) for x in part.strip().split('-')]
        if len(bounds)==1:indices.add(bounds[0])
        elif len(bounds)==2 and bounds[0]<=bounds[1]:indices.update(range(bounds[0],bounds[1]+1))
        else:raise ValueError('Invalid prompt selection')
    if not indices or min(indices)<1 or max(indices)>len(prompts):raise ValueError('Prompt selection outside input')
    return [prompts[i-1] for i in sorted(indices)]

def run(args,driver_factory=None):
    if not 1<=args.max_tabs<=10 or not 1<=args.checks_per_prompt<=100 or args.timeout<5:raise ValueError('Invalid tabs/checks/timeout')
    if args.excel is None or args.output is None:raise ValueError('Chọn Excel và thư mục kết quả')
    profile=get_profile(args.profile_root,args.profile)
    words=keywords(args.keyword_value)
    if not words:raise ValueError('Nhập ít nhất một keyword')
    prompts=selected_prompts(load_prompts(args.excel),args.prompt_indices)
    banks=bank_dictionary(args.bank_dictionary)
    config=dict(mode='signed_in',profile=str(profile.path),prompts=prompts,keywords=words,checks=args.checks_per_prompt,banks=banks,screenshot=not args.no_screenshot,highlight=not args.no_keyword_box)
    cp=Checkpoint(args.output,config,args.resume);driver=None;code=0;resources=ExitStack()
    stop=lambda:bool(args.stop_file and args.stop_file.exists())
    total=len(prompts)*args.checks_per_prompt
    def announce(r):
        status=('Xuất hiện' if r.get('matched') else 'Không xuất hiện') if r['status']=='SUCCESS' else r['status']
        emit_ui_event('search_completed',search_index=(r['pid']-1)*args.checks_per_prompt+r['run'],prompt_index=r['pid'],check_index=r['run'],total_searches=total,status=status,keywords=r.get('matched',[]),error=r.get('error',''),link='\n'.join(r.get('images',[])))
    def save(r):
        cp.put(r);announce(r)
        try:cp.export()
        except Exception as exc:emit_ui_event('stage',message=f'EXCEL_ERROR: {exc}. Checkpoint đã lưu; đóng Excel rồi Resume để xuất lại.')
    emit_ui_event('run_started',total_searches=total,prompt_count=len(prompts),checks_per_prompt=args.checks_per_prompt,max_tabs=args.max_tabs)
    try:
        previous=cp.records()
        for r in previous:
            if r['status']=='SUBMITTED':
                r.update(status='ANSWER_INCOMPLETE',error='Interrupted after dispatch; not resent to avoid duplicate run');cp.put(r)
            announce(r)
        # Never reopen a fresh identity after a service restriction in this run.
        if any(r['status'] in BARRIERS - {'AUTH_REQUIRED'} for r in previous):
            emit_ui_event('stage',message='BLOCKED_BY_SERVICE: checkpoint có giới hạn dịch vụ; không tự chạy lại.');return 2
        done=cp.done()
        pending=[(pid,run) for pid in range(1,len(prompts)+1) for run in range(1,args.checks_per_prompt+1) if (pid,run) not in done]
        if not pending:return 0
        resources.enter_context(profile_lock(profile))
        driver=create_driver(profile) if driver_factory is None else driver_factory()
        driver.get(URL)
        require_authenticated(driver,stop)
        home=driver.current_window_handle
        for start in range(0,len(pending),args.max_tabs):
            if stop():code=130;break
            active={};blocked=None
            for pid,run_id in pending[start:start+args.max_tabs]:
                if stop() or blocked:break
                handle=None;record=dict(pid=pid,run=run_id,status='SUBMITTED',error='')
                try:
                    driver.switch_to.new_window('tab');handle=driver.current_window_handle
                    # Only navigation is retried once, before any submission.
                    for attempt in range(2):
                        try:driver.get(URL);break
                        except TimeoutException:
                            snapshot(driver) # surface restrictions before any navigation retry
                            if attempt:raise
                    snapshot(driver)
                    if stop():code=130;break
                    cp.put(record) # conservative durable dispatch marker, before Enter
                    emit_ui_event('search_started',search_index=(pid-1)*args.checks_per_prompt+run_id,prompt_index=pid,check_index=run_id,total_searches=total)
                    state=submit(driver,prompts[pid-1],stop)
                    active[handle]=(record,state,time.monotonic())
                except PerError as exc:
                    record.update(status=exc.status,error=str(exc));save(record)
                    if exc.status in BARRIERS:blocked=exc.status
                except Exception as exc:
                    record.update(status='BROWSER_ERROR',error=str(exc));save(record)
                    if isinstance(exc,(InvalidSessionIdException,NoSuchWindowException)):blocked='BROWSER_ERROR'
                finally:
                    if handle and handle not in active:
                        try:driver.switch_to.window(handle);driver.close();driver.switch_to.window(home)
                        except WebDriverException:pass
            while active and not blocked and not stop():
                for handle,(record,state,sent) in list(active.items()):
                    finished=False
                    try:
                        driver.switch_to.window(handle);snap=snapshot(driver);now=time.monotonic()
                        emit_ui_event('waiting',elapsed=int(now-sent),timeout=args.timeout,text_length=len(snap['text']),generating=snap['generating'])
                        if state.observe(snap,now):
                            root=snap['root']
                            aliases=keywords(words+[a for values in banks.values() for a in values])
                            data=driver.execute_script(MATCH_JS,root,aliases,False)
                            all_counts=data['counts'];counts={k:all_counts.get(k,0) for k in words}
                            record.update(status='SUCCESS',answer=snap['text'],counts=counts,matched=[k for k in words if counts[k]],banks=detected_banks(all_counts,banks),candidates=contextual_candidates(snap['text']),url=snap['url'],images=[])
                            if not args.no_screenshot:record['error']='SCREENSHOT_PENDING: capture interrupted if this state persists'
                            cp.put(record) # valid answer survives capture/export failure
                            if not args.no_screenshot:
                                try:
                                    if not args.no_keyword_box:driver.execute_script(MATCH_JS,root,aliases,True)
                                    record['images']=capture(driver,root,args.output/'images'/f'p{record["pid"]}_r{record["run"]}.png')
                                    record['error']=''
                                except Exception as exc:record['error']=f'SCREENSHOT_ERROR: {exc}'
                            save(record);finished=True
                        elif now-sent>=args.timeout:
                            record.update(status='ANSWER_INCOMPLETE' if state.saw_text else 'TIMEOUT',error='No verified completed new answer');save(record);finished=True
                    except PerError as exc:
                        record.update(status=exc.status,error=str(exc));save(record);finished=True
                        if exc.status in BARRIERS:blocked=exc.status
                    except Exception as exc:
                        record.update(status='BROWSER_ERROR',error=str(exc));save(record);finished=True
                        if isinstance(exc,(InvalidSessionIdException,NoSuchWindowException)):blocked='BROWSER_ERROR'
                    if finished:
                        del active[handle]
                        try:driver.close()
                        except WebDriverException:pass
                    if blocked or stop():break
                if active and not blocked and not stop():time.sleep(.3)
            for handle,(record,state,sent) in active.items():
                record.update(status=blocked or 'ANSWER_INCOMPLETE',error='Batch stopped; submitted run is not resent');save(record)
                try:driver.switch_to.window(handle);driver.close()
                except WebDriverException:pass
            if blocked:code=2;break
            if stop():code=130;break
            driver.switch_to.window(home)
        return code
    finally:
        if driver:
            try:driver.quit()
            except WebDriverException:pass
        try:
            excel=cp.export()
            emit_ui_event('run_finished',total_searches=total,completed=len(cp.records()),excel=str(excel),image_dir=str(args.output/'images'),message='PER đã lưu checkpoint và Excel.')
        finally:cp.close();resources.close()

def main(argv=None):
    args=parser().parse_args(argv)
    try:
        if args.login_user:
            from .login import login_profile
            return login_profile(args)
        return run(args)
    except Exception as exc:
        print(f'PER_ERROR: {exc}',flush=True);traceback.print_exc();return 1
