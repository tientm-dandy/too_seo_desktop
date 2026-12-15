"""Bounded replacement checks; every attempt remains in the audit history."""
from dataclasses import asdict
from datetime import datetime
from uuid import uuid4


def is_found(result):
    return result is not None and result.status == 'Xuất hiện'


def validate_settings(trigger, target, rounds):
    if trigger not in range(10, 101, 10) or target not in range(10, 101, 10):
        raise ValueError('Tỷ lệ phải là 10, 20, ... 100%.')
    if target < trigger:
        raise ValueError('Tỷ lệ mục tiêu phải lớn hơn hoặc bằng ngưỡng kích hoạt.')
    if not 1 <= rounds <= 100:
        raise ValueError('Số vòng kiểm tra lại phải từ 1 đến 100.')


def run_assurance(state, trigger, target, rounds, attempt, persist, emit,
                  *, batch_attempt=None, batch_size=1):
    """A round budgets N attempts. Commit each result before consuming another tab."""
    from dataclasses import replace
    validate_settings(trigger, target, rounds)
    n = state.config['checks_per_prompt']
    batch_size = max(1, int(batch_size))
    settings = dict(trigger=trigger, target=target, rounds=rounds)
    previous = state.assurance or {}
    continuing = previous.get('status') == 'running' and previous.get('settings') == settings
    if not continuing:
        old_prompts = previous.get('prompts', {})
        state.assurance = dict(session=uuid4().hex, status='running', settings=settings, prompts={})
        for pi, prompt in enumerate(state.config['prompts'], 1):
            found = sum(is_found(r) for r in state.results if r.prompt_index == pi)
            old = old_prompts.get(str(pi), {})
            triggered = found * 100 < trigger * n or (old.get('triggered', False) and found * 100 < target * n)
            state.assurance['prompts'][str(pi)] = dict(
                baseline_found=found, triggered=triggered, round=0, pending=[], round_size=n,
                status='pending' if triggered else 'not_required')
        persist()
    policy = state.assurance
    for pi, prompt in enumerate(state.config['prompts'], 1):
        entry = policy['prompts'][str(pi)]
        if not entry['triggered']:
            continue
        indices = list(range((pi - 1) * n + 1, pi * n + 1))
        # Old checkpoints budgeted only the missing slots. Extend their current
        # round without replaying already committed attempts.
        if entry.get('round_size') != n:
            used = sum(1 for h in state.history if h.get('session') == policy['session']
                       and h.get('prompt_index') == pi and h.get('round') == entry['round']
                       and (not h.get('stopped') or h.get('accepted')))
            if entry['status'] == 'running':
                missing = [i for i in indices if not is_found(next((r for r in state.results if r.index == i), None))]
                entry['pending'] = [missing[j % len(missing)] for j in range(max(0, n-used))] if missing else []
            entry['round_size'] = n
            persist()
        while True:
            current = {r.index: r for r in state.results}
            missing = [i for i in indices if not is_found(current.get(i))]
            found = n - len(missing)
            if found * 100 >= target * n:
                entry.update(status='reached', pending=[])
                persist()
                emit(pi, found, n, entry, 'Đã đạt mục tiêu; đóng các tab còn chờ')
                break
            if not entry['pending']:
                if entry['round'] >= rounds:
                    entry['status'] = 'exhausted'
                    persist()
                    emit(pi, found, n, entry, 'Hết số vòng; chưa đạt mục tiêu')
                    break
                entry['round'] += 1
                entry['pending'] = [missing[j % len(missing)] for j in range(n)]
                entry['status'] = 'running'
                persist()
            # A previously accepted slot may occur again in this round. Its
            # next attempt is assigned to a still-missing slot instead.
            queue = entry['pending'][:batch_size if batch_attempt else 1]
            queue = [i if i in missing else missing[j % len(missing)] for j, i in enumerate(queue)]
            entry['pending'][:len(queue)] = queue
            persist()
            emit(pi, found, n, entry, f'Đang kiểm tra lại: {len(queue)} tab; còn {len(entry["pending"])} lượt trong vòng')
            stream = iter(batch_attempt(queue)) if batch_attempt else iter([attempt(queue[0])])
            try:
                for requested in queue:
                    result, stop = next(stream)
                    current = {r.index: r for r in state.results}
                    missing = [i for i in indices if not is_found(current.get(i))]
                    index = requested if requested in missing else missing[0]
                    accepted = is_found(result)
                    old = current.get(index)
                    raw_result = asdict(result) if result else None
                    if result is not None:
                        result = replace(result, index=index, prompt_index=pi,
                                         check_index=(index-1)%n+1, prompt=prompt)
                    state.history.append(dict(session=policy['session'], time=datetime.now().isoformat(timespec='seconds'),
                        prompt_index=pi, check_index=(index-1)%n+1, round=entry['round'], accepted=accepted,
                        previous=asdict(old) if old else None, result=asdict(result) if result else None,
                        attempt_result=raw_result, stopped=bool(stop)))
                    if accepted:
                        state.results[:] = [r for r in state.results if r.index != index] + [result]
                        state.results.sort(key=lambda r: r.index)
                    if not stop or accepted:
                        entry['pending'].pop(0)
                    found = sum(is_found(r) for r in state.results if r.prompt_index == pi)
                    if found * 100 >= target * n:
                        entry.update(status='reached', pending=[])
                    persist()
                    # Closing the generator immediately closes pending browser tabs.
                    if entry['status'] == 'reached':
                        break
                    if stop:
                        emit(pi, found, n, entry, 'Đã dừng do hết user; Resume để tiếp tục')
                        return False, True
            finally:
                close = getattr(stream, 'close', None)
                if close:
                    close()
    policy['status'] = 'finished'
    persist()
    return all(not e['triggered'] or e['status'] == 'reached' for e in policy['prompts'].values()), False



def write_report_sheets(book, state):
    if not state.assurance:
        return
    def sheet(name, headers):
        if name in book.sheetnames:
            del book[name]
        ws = book.create_sheet(name)
        ws.append(headers)
        ws.freeze_panes = 'A2'
        return ws
    summary = sheet('Ty_le_dam_bao', ['Prompt', 'Số check', 'Xuất hiện trước chạy lại',
        'Tỷ lệ trước chạy lại (%)', 'Xuất hiện hiện tại', 'Tỷ lệ hiện tại (%)',
        'Ngưỡng kích hoạt (%)', 'Mục tiêu (%)', 'Vòng đã bắt đầu', 'Trạng thái'])
    n = state.config['checks_per_prompt']
    settings = state.assurance['settings']
    labels = {'pending':'Chờ chạy lại', 'running':'Đang chạy lại', 'reached':'Đạt mục tiêu',
              'exhausted':'Hết vòng, chưa đạt', 'not_required':'Không thuộc ngưỡng kích hoạt'}
    for pi, prompt in enumerate(state.config['prompts'], 1):
        entry = state.assurance['prompts'].get(str(pi), {})
        before = entry.get('baseline_found', 0)
        found = sum(is_found(r) for r in state.results if r.prompt_index == pi)
        summary.append([prompt, n, before, before*100/n, found, found*100/n,
                        settings['trigger'], settings['target'], entry.get('round',0),
                        labels.get(entry.get('status'), entry.get('status',''))])
    history = sheet('Lich_su_check_lai', ['Phiên', 'Thời gian', 'Prompt', 'Check', 'Vòng',
        'Đã thay kết quả', 'Trạng thái trước', 'URL ảnh trước', 'Ảnh offline trước',
        'Trạng thái thử lại', 'URL ảnh thử lại', 'Ảnh offline thử lại', 'Lỗi', 'Link nguồn thử lại'])
    for h in state.history:
        old, new = h.get('previous') or {}, h.get('result') or {}
        history.append([h.get('session',''),h.get('time',''),h.get('prompt_index'),h.get('check_index'),
            h.get('round'), 'Có' if h.get('accepted') else 'Không',old.get('status',''),old.get('image_url',''),
            str(old.get('screenshot_path') or ''),new.get('status','Không có kết quả'),new.get('image_url',''),
            str(new.get('screenshot_path') or ''),new.get('error',''), '\n'.join(new.get('reference_links') or [])])
    from openpyxl.styles import Alignment, Font, PatternFill
    for column in ('D','F','G','H'):
        for cell in summary[column][1:]:
            cell.number_format = '0.0"%"'
    for ws in (summary, history):
        ws.auto_filter.ref = ws.dimensions
        ws.column_dimensions['A'].width = 45
        for column in range(2, ws.max_column+1):
            from openpyxl.utils import get_column_letter
            ws.column_dimensions[get_column_letter(column)].width = 23 if ws is summary else 30
        ws.row_dimensions[1].height = 42
        for cell in ws[1]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='1F4E78')
        for row in ws:
            for cell in row:
                cell.alignment = Alignment(vertical='top', wrap_text=True)
                if isinstance(cell.value, str):
                    cell.value = cell.value[:32767]
                    cell.data_type = 's'
