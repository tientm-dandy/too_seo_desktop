"""One-time migration of bounded answer/capture/scheduler routines."""
from pathlib import Path
p=Path('features/gemini_grok_checker/engine.py')
s=p.read_text(encoding='utf-8')
a=s.index('def wait_answer(');b=s.index('\ndef citations(',a)
s=s[:a]+'''def wait_answer(driver, provider: str, previous: dict, stop_file: Path | None, timeout: int = WAIT_TIMEOUT):
    """Require a new assistant turn, stable text and independent completion signals."""
    began = time.monotonic()
    stable_since = None
    last = ''
    last_root = None
    previous_items = previous.get('items') or []
    prior_ids = {item.get('id') for item in previous_items if item.get('id')}
    seen_generating = bool(previous.get('_seen_generating'))
    diagnostic = {}
    while time.monotonic() - began < timeout:
        if stop_requested(stop_file):
            return 'Đã dừng', last, last_root
        if is_login_page(driver):
            return 'Yêu cầu đăng nhập', last, last_root
        snap = snapshot(driver, provider)
        diagnostic = {k:v for k,v in snap.items() if k != 'items'}
        if snap.get('error'):
            log('ANSWER_ERROR ' + json.dumps(diagnostic, ensure_ascii=False))
            return 'Lỗi nền tảng', last, last_root
        items = snap.get('items') or []
        item = items[-1] if items else {}
        candidate = str(item.get('text') or '').strip()
        is_new = (item.get('id') not in prior_ids if item.get('id') else
                  len(items) > int(previous.get('count',0)))
        generating = bool(snap.get('generating', True))
        seen_generating |= generating
        previous['_seen_generating'] = seen_generating
        if is_new and candidate:
            # Frameworks replace nodes without changing text; always refresh root.
            last_root = item.get('root')
            if candidate != last or generating:
                last = candidate
                stable_since = time.monotonic()
            independent_signal = item.get('complete') or (seen_generating and snap.get('composerReady') and snap.get('composerEmpty'))
            if (not generating and independent_signal and stable_since is not None
                    and time.monotonic()-stable_since >= STABLE_SECONDS):
                return 'Hoàn tất', last, last_root
        time.sleep(.5)
    log('ANSWER_TIMEOUT ' + json.dumps({**diagnostic, 'provider':provider,
        'elapsed':round(time.monotonic()-began,1),'answer_chars':len(last),
        'prior_count':previous.get('count',0),'seen_generating':seen_generating}, ensure_ascii=False))
    return 'Timeout', last, last_root

''' + s[b:]
a=s.index('    title = str(driver.title');b=s.index('    user32.ShowWindow(hwnd,9)',a)
s=s[:a]+'''    hwnd=smart_capture.chrome_hwnd(driver)
''' + s[b:]
# Check foreground again after image acquisition, not only before.
s=s.replace('    return ImageGrab.grab(bbox=(left,top,right,bottom),all_screens=True)', '''    image=ImageGrab.grab(bbox=(left,top,right,bottom),all_screens=True)
    if user32.GetForegroundWindow()!=hwnd:
        image.close()
        raise RuntimeError('Foreground đã thay đổi trong lúc chụp')
    return image''')
a=s.index('def capture(');b=s.index('\ndef upload_imgbb(',a)
s=s[:a]+'''def capture(driver, root, keywords: tuple[str,...], path: Path, *, absent: bool = False, prompt_root=None):
    """Save fresh verified evidence, then restore all scroll/zoom/overlay state."""
    if root is None:
        raise RuntimeError('Không có câu trả lời đã xác minh để chụp')
    path.parent.mkdir(parents=True, exist_ok=True)
    expected_tab = driver.current_window_handle
    try:
        if not absent:
            marks=driver.execute_script(HIGHLIGHT_JS,root,list(keywords),True) or {}
            if not marks.get('valid') or not marks.get('count'):
                raise RuntimeError('Không định vị được keyword đã đếm')
        smart_capture.prepare(driver,root,prompt_root)
        from selenium.webdriver.common.action_chains import ActionChains
        try:
            ActionChains(driver).move_by_offset(0,0).perform()
        except Exception:
            pass
        if driver.current_window_handle != expected_tab:
            raise RuntimeError('Tab đã thay đổi trước khi chụp')
        try:
            img=_full_window_capture(driver)
            mode='FULL_CHROME_WINDOW'
        except Exception as error:
            from PIL import Image
            from io import BytesIO
            log(f'Ảnh viewport dự phòng: {error}')
            img=Image.open(BytesIO(driver.get_screenshot_as_png())).convert('RGB')
            mode='VIEWPORT_ONLY'
        # Never accept geometry that changed while acquiring screen pixels.
        verified=driver.execute_script(smart_capture.ALIGN_JS,root,prompt_root,False) or {}
        if not verified.get('valid') or driver.current_window_handle != expected_tab:
            img.close()
            raise RuntimeError('Bố cục/tab không còn hợp lệ sau chụp')
        temporary=path.with_name(path.stem+'.'+uuid.uuid4().hex+'.tmp.png')
        try:
            img.save(temporary,format='PNG')
            img.close()
            smart_capture.validate_image(temporary)
            os.replace(temporary,path)
        finally:
            img.close()
            temporary.unlink(missing_ok=True)
        return [str(path.resolve())],mode
    finally:
        try:
            driver.execute_script(smart_capture.RESTORE_JS)
        except Exception as error:
            log(f'Khôi phục zoom/scroll: {error}')

''' + s[b:]
a=s.index('    state, answer, root = wait_answer(');b=s.index('\ndef _new_job_tab(',a)
s=s[:a]+'''    state, answer, root = wait_answer(driver,job.provider,previous,stop_file)
    if state in ('Timeout', 'Lỗi nền tảng') and not stop_requested(stop_file):
        log(f'Retry quan sát cùng tab (2/2): {job.provider} dòng {job.excel_row}; không gửi lại')
        state, answer, root = wait_answer(driver,job.provider,previous,stop_file,timeout=60)
    result = dict(profile=profile.name,status=state,answer=answer,
                  conversation_url=driver.current_url,capture_status='Chưa chụp')
    if state!='Hoàn tất':
        result['error']='Chưa xác minh câu trả lời hoàn tất; không kết luận keyword vắng mặt'
        return result
    if not job.keywords:
        result.update(status='Thiếu keyword',error='Ô keyword rỗng trong Excel')
        return result
    data=driver.execute_script(HIGHLIGHT_JS,root,list(job.keywords),False) or {}
    if not data.get('valid'):
        result.update(status='Lỗi DOM',error='Không xác minh được vùng nội dung câu trả lời')
        return result
    counts=data['counts']
    count=sum(counts.values())
    matched=[key for key in job.keywords if counts.get(key,0)]
    result.update(status='Xuất hiện' if count else 'Không xuất hiện',count=count,
                  matched=matched,keyword_counts=counts,answer=data.get('text',answer))
    return finish_evidence(driver,job,root,result,pictures_dir,api_key,stop_file)


def finish_evidence(driver, job, root, result, pictures_dir, api_key, stop_file):
    try:
        links,note=citations(driver,root)
        result.update(links=links,source_note=note)
    except Exception as error:
        result.update(source_note='Cần xác minh nguồn',error=f'Citation: {error}')
    images=[];remote=[];modes=''
    prompt_root=driver.execute_script(
        "return arguments[0].flatMap(s=>[...document.querySelectorAll(s)]).filter(e=>e.getClientRects().length).at(-1)||null",
        PROVIDERS[job.provider]['prompt'])
    for attempt in range(2):
        if stop_requested(stop_file):
            result.update(capture_status='Lỗi',error='Dừng trước chụp; kết quả keyword được giữ')
            break
        try:
            picture=pictures_dir/f'{job.provider}_row{job.excel_row}_{uuid.uuid4().hex[:12]}.png'
            images,modes=capture(driver,root,tuple(result.get('matched') or job.keywords),picture,
                                 absent=not bool(result.get('count')),prompt_root=prompt_root)
            result['capture_status']='Đã xác minh'
            break
        except Exception as error:
            log(f'CAPTURE_RETRY {attempt+1}/2: {type(error).__name__}: {error}')
            if attempt==1:
                result['capture_status']='Lỗi'
                result['error']=(result.get('error','')+'; Ảnh: '+str(error)).strip('; ')
    for image in images if api_key else []:
        try:
            remote.append(upload_imgbb(image,api_key))
        except Exception as error:
            # Do not log requests' payloads (API key); local evidence is retained.
            result['error']=(result.get('error','')+'; ImgBB: '+type(error).__name__).strip('; ')
    result.update(images=images,remote_images=remote,evidence=modes)
    return result


def resume_evidence(driver, job, profile, output, pictures_dir, stop_file, api_key):
    row=output.positions[job.key]
    values=[output.sheet.cell(row,i).value for i in range(1,21)]
    result=dict(profile=str(values[5] or profile.name),status=values[6],count=int(values[7] or 0),
        matched=[key for key in job.keywords if key in str(values[8] or '')],answer=str(values[9] or ''),
        links=str(values[10] or '').splitlines(),source_note=str(values[11] or ''),
        keyword_counts=json.loads(values[18] or '{}'),conversation_url=str(values[19] or ''),capture_status='Lỗi')
    url=result['conversation_url']
    host=urlparse(url).hostname
    if host not in ('gemini.google.com','grok.com') or urlparse(url).path in ('','/','/app'):
        result['error']='Resume ảnh: không có URL hội thoại; giữ kết quả keyword, không gửi lại prompt'
        return result
    driver.get(url)
    state,answer,root=wait_answer(driver,job.provider,{'count':0,'items':[]},stop_file,timeout=45)
    if state!='Hoàn tất' or normalize(answer).split()!=normalize(result['answer']).split():
        result['error']='Resume ảnh: hội thoại chưa tải xong hoặc khác câu trả lời đã lưu'
        return result
    return finish_evidence(driver,job,root,result,pictures_dir,api_key,stop_file)

''' + s[b:]
s=s.replace("    for job in jobs:\n        if stop_requested(stop_file): break", """    for job in jobs:
        if stop_requested(stop_file): break
        if output.keyword_done(job):
            # Capture-only resumes are handled after all NEW prompts have been sent.
            continue""",1)
# Capture-only resumes after normal tab processing (driver may have no windows; create in run_checks separately).
s=s.replace("    for number,batch in group_jobs_round_robin(pending,profiles,args.tabs):", "    for batch_index,(number,batch) in enumerate(provider_batches(pending,profiles,args.tabs),1):")
s=s.replace("emit_ui_event('batch', profile=profile.name, tabs=len(batch))", "emit_ui_event('batch', profile=profile.name, tabs=len(batch), provider=batch[0].provider, batch=batch_index)")
s=s.replace("                    run_batch(driver,batch,profile,output,pic_dir,stop_file,api_key)", """                    evidence_jobs=[job for job in batch if output.keyword_done(job)]
                    # Reuse this driver's initial tab for capture-only resumes first.
                    for job in evidence_jobs:
                        if stop_requested(stop_file): break
                        result=resume_evidence(driver,job,profile,output,pic_dir,stop_file,api_key)
                        output.update(job,**result)
                        emit_result_event(output,job)
                    new_jobs=[job for job in batch if not output.keyword_done(job)]
                    if new_jobs:
                        run_batch(driver,new_jobs,profile,output,pic_dir,stop_file,api_key)""")
s=s.replace("emit_ui_event('started', total=len(jobs), completed=completed, counts=counts, pending=len(pending))", "emit_ui_event('started', total=len(jobs), completed=completed, counts=counts, pending=len(pending), provider_progress=output.provider_progress())")
s=s.replace("    providers=[p.strip() for p in args.providers.split(',') if p.strip()]", "    providers=list(dict.fromkeys(p.strip() for p in args.providers.split(',') if p.strip()))")
# Input order unchanged, and original four modules untouched by this migration.
p.write_text(s,encoding='utf-8')
