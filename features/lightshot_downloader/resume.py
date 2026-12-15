"""Atomic, resumable image downloads, with a per-folder process lock."""
from contextlib import contextmanager
from datetime import datetime
import csv
import hashlib
import json
import os
from pathlib import Path

from PIL import Image
import requests

CHECKPOINT = 'resume_download.json'


@contextmanager
def folder_lock(folder):
    stream = (folder/'.download.lock').open('a+b')
    locked = False
    try:
        if os.fstat(stream.fileno()).st_size == 0:
            stream.write(b'0');stream.flush()
        stream.seek(0)
        if os.name == 'nt':
            import msvcrt
            msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(stream, fcntl.LOCK_EX | fcntl.LOCK_NB)
        locked = True
        yield
    except OSError as error:
        if not locked:
            raise ValueError('Thư mục này đang có tiến trình tải ảnh khác.') from error
        raise
    finally:
        if locked:
            stream.seek(0)
            if os.name == 'nt':
                msvcrt.locking(stream.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(stream, fcntl.LOCK_UN)
        stream.close()


def save(folder, state):
    temp = folder/(CHECKPOINT+'.tmp')
    with temp.open('w', encoding='utf-8') as stream:
        json.dump(state, stream, ensure_ascii=False, indent=2)
        stream.flush()
        os.fsync(stream.fileno())
    os.replace(temp, folder/CHECKPOINT)


def local_file(folder, value):
    path = (folder/value).resolve()
    if not path.is_relative_to(folder.resolve()):
        raise ValueError('Đường dẫn ảnh trong checkpoint nằm ngoài thư mục tải.')
    return path


def valid_file(folder, record):
    if not record.get('file'):
        return False
    path = local_file(folder, record['file'])
    try:
        with Image.open(path) as image:
            image.verify()
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        if record.get('sha256') and record['sha256'] != digest:
            return False
        record['sha256'] = digest
        return True
    except (OSError, ValueError, SyntaxError):
        return False


def load_or_import(folder, excel, options, engine):
    checkpoint = folder/CHECKPOINT
    if checkpoint.exists():
        state = json.loads(checkpoint.read_text(encoding='utf-8'))
        if state.get('version') != 1 or not isinstance(state.get('records'), list):
            raise ValueError('Checkpoint tải ảnh không hợp lệ.')
        for r in state['records']:
            if not all(k in r for k in ('row','prompt','check','ordinal','url','status')):
                raise ValueError('Checkpoint thiếu dữ liệu ảnh.')
            if r.get('file'):
                local_file(folder,r['file'])
        return state
    report = folder/'ket_qua_tai_anh.csv'
    if not report.exists() or excel is None:
        raise ValueError('Chọn thư mục có resume_download.json. Với lượt tải bản cũ, cần CSV kết quả và chọn lại Excel/sheet/cột gốc.')
    tasks = engine.read_tasks(excel, **options)
    records = [dict(t,status='Chờ tải',file='',error='',attempts=0,history=[]) for t in tasks]
    def key(r):return (int(r['row']),int(r['check']),r['prompt'],r['url'])
    by_key = {key(r): r for r in records}
    with report.open(encoding='utf-8-sig',newline='') as stream:
        old_rows = list(csv.DictReader(stream))
    for old in old_rows:
        # CSV writer escaped cells which Excel might interpret as formulas.
        for field in ('prompt','url'):
            if old.get(field,'').startswith(("'=","'+","'-","'@")):
                old[field]=old[field][1:]
        if key(old) not in by_key:
            raise ValueError('Excel/cột đã chọn không khớp báo cáo cũ; không thể Resume an toàn.')
        r=by_key[key(old)]
        r.update(status=old['status'],error=old.get('error',''))
        if old.get('file'):
            # Existing layout has one prompt directory under the run folder.
            original=Path(old['file'])
            r['file']=str(Path(original.parent.name)/original.name)
    return dict(version=1,source=str(Path(excel).resolve()),options=options,records=records)


def run(engine, excel, output, stop_file=None, *, resume=None, retry_failed=False, **options):
    if retry_failed and not resume:
        raise ValueError('Chọn thư mục Resume để tải lại ảnh lỗi.')
    if resume:
        folder=Path(resume).resolve()
        if not folder.is_dir():raise ValueError('Thư mục Resume không tồn tại.')
    else:
        if excel is None or output is None:raise ValueError('Lượt tải mới cần Excel và thư mục lưu ảnh.')
        folder=Path(output).resolve()/('Anh_ChatGPT_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f'))
        folder.mkdir(parents=True,exist_ok=False)
    with folder_lock(folder):
        if resume:
            state=load_or_import(folder,excel,options,engine)
        else:
            tasks=engine.read_tasks(excel,**options)
            state=dict(version=1,source=str(Path(excel).resolve()),options=options,
                records=[dict(t,status='Chờ tải',file='',error='',attempts=0,history=[]) for t in tasks])
        records=state['records']
        for r in records:
            if r['status'] in ('Đã tải','Đang tải'):
                if valid_file(folder,r):r.update(status='Đã tải',error='')
                else:r.update(status='Lỗi' if r['status']=='Đã tải' else 'Chờ tải',error='Ảnh thiếu/hỏng; cần tải lại.')
        for record in records:
            if record['status'] != 'Đã tải' and not str(record.get('url') or '').strip():
                record.update(status='Không có link',error='Prompt không có URL ảnh trực tuyến trong Excel.')
        save(folder,state)
        queue=[r for r in records if r['status'] not in ('Đã tải','Không có link') and (not retry_failed or r['status']=='Lỗi')]
        stopped=False
        engine.emit('started',total=len(queue),output=str(folder),skipped=sum(r['status']=='Đã tải' for r in records))
        no_link = sum(r['status']=='Không có link' for r in records)
        for record in records:
            if record['status']=='Không có link':
                engine.emit('record',**record)
        done=0
        with requests.Session() as session:
            session.headers['User-Agent']='Mozilla/5.0 ToolSEO-ImageDownloader/1.0'
            for r in queue:
                if stop_file and Path(stop_file).exists():
                    stopped=True;break
                r.update(status='Đang tải',error='')
                r['attempts']=r.get('attempts',0)+1
                save(folder,state)
                try:
                    if not r['url']:raise ValueError('Prompt không có URL ảnh trực tuyến trong Excel.')
                    raw,ext=engine.download(session,r['url'])
                    name=engine.safe_name(r['prompt'])
                    relative=Path(f'{r["row"]-1:03d}_{name}')/f'{name}_{r["check"]:03d}_{r["ordinal"]:03d}{ext}'
                    target=local_file(folder,str(relative));target.parent.mkdir(exist_ok=True)
                    r.update(file=str(relative),sha256=hashlib.sha256(raw).hexdigest())
                    save(folder,state)
                    temp=target.with_suffix(target.suffix+'.part')
                    temp.write_bytes(raw);os.replace(temp,target)
                    r.update(status='Đã tải',error='')
                except Exception as error:
                    r.update(status='Lỗi',error=str(error))
                    if isinstance(error,engine.DownloadPaused):stopped=True
                r.setdefault('history',[]).append(dict(time=datetime.now().isoformat(timespec='seconds'),
                    status=r['status'],error=r['error']))
                save(folder,state)
                engine.save_report(folder,records)
                done+=1
                engine.emit('progress',done=done,total=len(queue),
                    success=sum(x['status']=='Đã tải' for x in records),
                    failed=sum(x['status']=='Lỗi' for x in records),no_link=no_link,**r)
                if stopped:break
        engine.save_report(folder,records)
        success=sum(r['status']=='Đã tải' for r in records)
        failed=sum(r['status']=='Lỗi' for r in records)
        pending=len(records)-success-failed-no_link
        engine.emit('categories',records=[r for r in records if r['status'] in ('Không có link','Lỗi')])
        engine.emit('finished',success=success,failed=failed,no_link=no_link,pending=pending,stopped=stopped,output=str(folder))
        return 2 if stopped else 1 if failed else 0
