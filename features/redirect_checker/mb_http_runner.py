"""Chrome MB HTTP redirect collection via locally installed MV3 helper extension.

No Selenium/ChromeDriver, UI scraping, remote debugging, cookie or password access.
Chrome extension collects only main-frame events of tabs it opens. The paired
local server never listens off 127.0.0.1 and requires an unpredictable token.
This is HTTP network verification, NOT a claim of reading the LRT popup.
"""
from __future__ import annotations

import json
from collections import deque
import os
import queue
import tempfile
import re
import secrets
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

from .engine import (build_result, comparable_url, emit_event, write_row)
from .output_sort import sort_output_rows


REDIRECTS = {'301', '302', '303', '307', '308'}


def validate_http_result(source_url, data):
    """Validate source, destination and every redirect edge; reject incomplete data."""
    issues = []
    hops = data.get('hops', [])
    if (not isinstance(hops, list) or not hops or len(hops) > 30 or
            any(not isinstance(h, dict) for h in hops)):
        return ['Thiếu/không hợp lệ dữ liệu HTTP hops.']
    if comparable_url(hops[0].get('url', '')) != comparable_url(source_url):
        issues.append('HTTP Hop đầu không khớp URL cũ đang kiểm tra.')
    for i, hop in enumerate(hops):
        if not isinstance(hop, dict):
            return ['Dữ liệu HTTP hop không hợp lệ.']
        status = str(hop.get('status', ''))
        url = str(hop.get('url', ''))
        if not re.fullmatch('[1-5][0-9]{2}', status) or not url.startswith(('http://', 'https://')):
            issues.append(f'Hop {i + 1} thiếu URL hoặc HTTP status hợp lệ.')
        if i < len(hops) - 1:
            if status not in REDIRECTS:
                issues.append(f'Hop {i + 1} không phải HTTP redirect nhưng vẫn có hop tiếp theo.')
            if comparable_url(hop.get('redirect_to', '')) != comparable_url(hops[i + 1].get('url', '')):
                issues.append(f'Redirect To của Hop {i + 1} không khớp Hop {i + 2}.')
        elif hop.get('redirect_to'):
            issues.append('Hop cuối vẫn có Redirect To.')
    last = hops[-1]
    if str(last.get('status', '')) != str(data.get('final_status', '')):
        issues.append('Final Status không khớp Hop cuối.')
    if comparable_url(last.get('url', '')) != comparable_url(data.get('final_url', '')):
        issues.append('Final URL không khớp Hop cuối.')
    actual = data.get('browser_final_url') or data.get('final_url')
    if comparable_url(actual) != comparable_url(data.get('final_url', '')):
        issues.append('Chrome đã điều hướng thêm ngoài chuỗi HTTP (JS/META hoặc tab khác).')
    for warning in data.get('warnings', []):
        if warning:
            issues.append(str(warning))
    return list(dict.fromkeys(issues))


def assess_http_job(core, source, expected, data):
    """Classify a recorded chain, treating /login as an ordinary URL destination.

    Never infer loss of authentication from URL text. A genuine 301 -> 200
    with a matching expected destination is successful. A mismatch is a
    redirect issue. Incomplete or additional browser navigation is unverified.
    """
    warnings = validate_http_result(source, data)
    hops = data.get('hops', [])
    chain = ' → '.join(str(h.get('status', '')) for h in hops if isinstance(h, dict))
    last = hops[-1] if hops and isinstance(hops[-1], dict) else {}
    final_url = str(last.get('url', ''))
    status = str(last.get('status', ''))
    is_login_destination = (
        urlsplit(final_url).path.rstrip('/').lower().endswith('/login')
        and not urlsplit(source).path.rstrip('/').lower().endswith('/login')
    )
    fields, is_good = build_result(core, source, final_url, status,
                                   chain, expected, warnings)
    if warnings:
        fields[4] = 'Cần xác minh HTTP'
        fields[5] = 'Cần xác minh HTTP: ' + '; '.join(warnings[:2])[:220]
        is_good = False
    if is_login_destination:
        if not expected and is_good:
            # Do not incorrectly accept an unexpected login page when no
            # target URL was specified in the spreadsheet.
            fields[4] = 'Có vấn đề'
            is_good = False
        note = ('Final URL là /login; đã đối chiếu HTTP và URL kỳ vọng, '
                'không suy luận mất phiên đăng nhập.')
        fields[5] = (fields[5] + '; ' if fields[5] else '') + note
    return fields, is_good, warnings, chain, status


class Session:
    """Lease/ACK based dispatch. Result is ACKed only after the XLSX is saved.

    Worker's stable ID makes GET /next idempotent if its HTTP reply is lost.
    `lease` protects against attaching an older result to a newer assignment.
    The pending queue is only memory; after process interruption the existing
    Excel resume function remains the source of truth for committed STT rows.
    """

    def __init__(self, tasks, max_tabs, launch_gap_seconds=0):
        self.secret = secrets.token_urlsafe(24)
        self.tasks = list(tasks)
        self.task_by_stt = {int(row[0]): row for row in tasks}
        self.max_tabs = int(max_tabs)
        self.launch_gap_seconds = float(launch_gap_seconds)
        if not (0 <= self.launch_gap_seconds <= 30):
            raise ValueError('Khoảng cách mở URL phải từ 0 đến 30 giây.')
        self.lock = threading.RLock()
        self.active = {}  # STT -> {worker, lease, since}
        self.worker_active = {}  # stable worker ID -> STT
        self.pending = set()  # queued, not yet written to Excel
        self.committed = {}  # STT -> lease, persisted in Excel
        self.deferred = {}   # STT -> lease, NOT persisted; resume will retry
        self.confirmed = set()  # extension says it received saved ACK
        self.last_confirm = time.monotonic()
        self.drained_since = None
        self.position = 0
        self.retry_queue = deque()   # Auth-gated STT, retried only after manual re-login + probe.
        self.auth_paused = False
        self.auth_pause_since = None
        self.auth_source_url = ''
        self.auth_probe_url = ''
        self.auth_probe_expected_final = ''
        self.successful_sources = {}  # source host -> last verified HTTP 200 source
        self.auth_pause_count = 0
        self.results = queue.Queue()
        self.connected = False
        self.controller_id = None  # only one HTTP Helper dashboard per run
        self.stopped = False
        self.stop_requested = False
        self.last_touch = time.monotonic()
        self.last_commit = time.monotonic()
        self.anon_counter = 0

    def touch(self):
        with self.lock:
            self.last_touch = time.monotonic()

    def next_task(self, worker_id=None):
        with self.lock:
            if worker_id is None:  # Keep support for internal diagnostic calls.
                self.anon_counter += 1
                worker_id = f'anonymous-{self.anon_counter}'
            if not isinstance(worker_id, str) or not (1 <= len(worker_id) <= 72):
                return {'job': None, 'error': 'Worker ID không hợp lệ'}
            # Repeat exactly the previous assignment if its GET response was lost.
            stt = self.worker_active.get(worker_id)
            if stt is not None:
                state = self.active.get(stt)
                if state:
                    row = self.task_by_stt[stt]
                    return {'job': {'stt':stt, 'url':row[1], 'lease':state['lease']},
                            'stopped':False, 'replay':True}
                self.worker_active.pop(worker_id, None)
            if self.stopped or self.stop_requested or not self.connected:
                return {'job':None, 'stopped':self.stopped or self.stop_requested}
            if self.auth_paused:
                return {'job': None, 'stopped':False, 'authPaused':True}
            if len(self.active) >= self.max_tabs or (self.position >= len(self.tasks) and not self.retry_queue):
                return {'job': None, 'stopped': False, 'finished': self.is_done()}
            if self.retry_queue:
                stt = self.retry_queue.popleft()
                row = self.task_by_stt[stt]
            else:
                row = self.tasks[self.position]
                stt = int(row[0])
                self.position += 1
            url = row[1]
            lease = secrets.token_urlsafe(16)
            self.active[stt] = {'worker':worker_id, 'lease':lease, 'since':time.monotonic()}
            self.worker_active[worker_id] = stt
            return {'job': {'stt':stt, 'url':url, 'lease':lease}, 'stopped': False}

    def is_done(self):
        with self.lock:
            return (self.position >= len(self.tasks) and not self.retry_queue and
                    not self.active and self.results.empty() and not self.auth_paused)

    def receive(self, payload):
        try:
            stt = int(payload.get('stt'))
        except (ValueError, TypeError):
            return False, 'STT không hợp lệ'
        lease = payload.get('lease')
        if not isinstance(lease, str) or not lease:
            return False, 'Phiên bản extension cũ: thiếu lease. Cài HTTP Helper v15.'
        with self.lock:
            if self.committed.get(stt) == lease:
                return True, 'saved'  # duplicate/retry after ACK was lost
            if self.deferred.get(stt) == lease:
                return True, 'deferred'
            state = self.active.get(stt)
            if not state or state['lease'] != lease:
                return False, 'Lease đã hết hiệu lực hoặc STT không được giao'
            job = self.task_by_stt.get(stt)
            if not job or comparable_url(payload.get('source_url', '')) != comparable_url(job[1]):
                return False, 'URL nguồn không khớp STT đang xử lý'
            if stt not in self.pending:
                self.pending.add(stt)
                self.results.put((job, payload))
            return True, 'pending'  # server RECEIVED, not yet persisted

    def ack_status(self, stt, lease):
        with self.lock:
            if self.committed.get(stt) == lease:
                return {'ok':True, 'saved':True, 'state':'saved'}
            if self.deferred.get(stt) == lease:
                return {'ok':True, 'saved':False, 'state':'deferred', 'stopped':True}
            if stt in self.pending and self.active.get(stt, {}).get('lease') == lease:
                return {'ok':True, 'saved':False, 'state':'pending'}
            if self.active.get(stt, {}).get('lease') == lease:
                return {'ok':True, 'saved':False, 'state':'assigned'}
            return {'ok':False, 'saved':False, 'state':'unknown'}

    def confirm(self, stt, lease):
        with self.lock:
            if self.committed.get(stt) == lease:
                self.confirmed.add(stt)
                self.last_confirm = time.monotonic()
                return True
            return False

    def close_ready(self, grace_seconds=3, max_wait_seconds=90):
        """Keep localhost alive until browser received ACK (or bounded timeout)."""
        with self.lock:
            drained = (not self.auth_paused or self.stop_requested) and (not self.retry_queue or self.stop_requested) and not self.active and self.results.empty() and (
                self.stop_requested or self.position >= len(self.tasks))
            if not drained:
                self.drained_since = None
                return False
            now = time.monotonic()
            if self.drained_since is None:
                self.drained_since = now
            if self.confirmed.issuperset(self.committed) and now-self.last_confirm>=grace_seconds:
                return True
            return now-self.drained_since>=max_wait_seconds

    def _release(self, stt):
        state = self.active.pop(stt, None)
        self.pending.discard(stt)
        if state:
            self.worker_active.pop(state['worker'], None)

    def mark_committed(self, stt, lease):
        with self.lock:
            if self.active.get(stt, {}).get('lease') != lease:
                raise ValueError('STT/lease không hợp lệ khi lưu Excel')
            self.committed[stt] = lease
            self.last_commit = time.monotonic()
            self._release(stt)

    def mark_deferred(self, stt, lease):
        with self.lock:
            if self.active.get(stt, {}).get('lease') != lease:
                raise ValueError('STT/lease không hợp lệ khi tạm hoãn')
            self.deferred[stt] = lease
            self._release(stt)

    def record_success(self, source_url, final_status, final_url=''):
        if str(final_status) != '200':
            return
        with self.lock:
            hostname = urlsplit(source_url).netloc.lower()
            self.successful_sources[hostname] = (source_url, final_url)

    def pause_for_login(self, stt, lease, source_url):
        """Pause new assignments, NOT the server or already-running tabs."""
        with self.lock:
            if self.active.get(stt, {}).get('lease') != lease:
                raise ValueError('Auth pause requires active lease')
            self.mark_deferred(stt, lease)
            if not self.auth_paused:
                self.auth_pause_since = time.monotonic()
                self.auth_pause_count += 1
                self.auth_source_url = source_url
                previous = self.successful_sources.get(urlsplit(source_url).netloc.lower())
                if previous:
                    self.auth_probe_url, self.auth_probe_expected_final = previous
                else:
                    self.auth_probe_url = source_url
                    self.auth_probe_expected_final = str(self.task_by_stt[stt][2] or '')
            self.auth_paused = True

    def auth_state(self):
        with self.lock:
            return {
                'authPaused': self.auth_paused,
                'authProbeURL': self.auth_probe_url if self.auth_paused else '',
                'authDeferred': len(self.deferred),
                'authPendingWork': len(self.active),
                'authPauseCount': self.auth_pause_count,
            }

    def auth_expired(self, timeout_seconds=1800):
        with self.lock:
            return (self.auth_paused and self.auth_pause_since is not None and
                    time.monotonic() - self.auth_pause_since >= timeout_seconds)

    def resume_after_auth_probe(self, payload):
        """Never resume from a button alone: require captured main-frame HTTP proof.

        The helper re-navigates an authenticated URL in the same MB profile and
        sends its HTTP redirect chain to verify successful access. This does
        not acquire or store login credentials/cookies.
        """
        with self.lock:
            if not self.auth_paused:
                return False, 'Phiên hiện không tạm dừng xác thực.'
            if self.active or self.pending or not self.results.empty():
                return False, 'Các tab đang xử lý chưa kết thúc. Chờ hoàn thành rồi thử lại.'
            probe = self.auth_probe_url
            if not probe or comparable_url(payload.get('source_url','')) != comparable_url(probe):
                return False, 'URL xác minh không khớp URL đã cấp.'
            if validate_http_result(probe, payload):
                return False, 'Chuỗi HTTP xác minh không đầy đủ hoặc không khớp.'
            final = str(payload.get('final_url',''))
            final_status = str(payload.get('final_status',''))
            browser_final = str(payload.get('browser_final_url',''))
            if (self.auth_probe_expected_final and comparable_url(final) != comparable_url(self.auth_probe_expected_final)):
                return False, 'Trang thử không về đúng URL đích từng ghi nhận/kỳ vọng; chưa xác minh được phiên.'
            if (final_status != '200' or
                any(urlsplit(u).path.rstrip('/').lower().endswith('/login') for u in (final,browser_final))):
                return False, 'Chưa xác thực: URL thử vẫn đến /login hoặc không trả HTTP 200.'
            # Avoid treating a wholly unrelated off-site redirect as auth proof.
            if urlsplit(final).scheme not in ('http','https'):
                return False, 'URL sau xác minh không hợp lệ.'
            for stt in sorted(self.deferred):
                if stt not in self.committed and stt not in self.retry_queue:
                    self.retry_queue.append(stt)
            self.deferred.clear()
            num = len(self.retry_queue)
            self.auth_paused = False
            self.auth_pause_since = None
            self.auth_source_url = ''
            self.auth_probe_url = ''
            self.auth_probe_expected_final = ''
            return True, f'Đã xác minh HTTP 200; đưa {num} STT về hàng đợi.'

    def stalled(self, work_seconds=300, disconnected_seconds=180):
        with self.lock:
            if not self.active or (self.auth_paused and not self.stop_requested):
                return False
            now = time.monotonic()
            return (now - min(x['since'] for x in self.active.values()) > work_seconds or
                    now - self.last_touch > disconnected_seconds)


def save_workbook_atomic(workbook, destination):
    """Write a complete XLSX beside destination, then replace it atomically.

    Avoid partially written resume files on interrupted runs and do not return
    an ACK until os.replace has succeeded.
    """
    dest = Path(destination)
    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=f'.{dest.stem}.', suffix='.xlsx', dir=str(dest.parent))
    os.close(fd)
    try:
        workbook.save(tmp)
        os.replace(tmp, dest)
    finally:
        try:
            Path(tmp).unlink(missing_ok=True)
        except OSError:
            pass


def make_handler(session):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            return  # Do not log URLs or session token.

        def answer(self, status, value):
            buf = json.dumps(value, ensure_ascii=False).encode('utf-8')
            try:
                self.send_response(status)
                self.send_header('Content-Type', 'application/json; charset=utf-8')
                self.send_header('Cache-Control', 'no-store')
                self.send_header('X-Content-Type-Options', 'nosniff')
                self.send_header('Content-Length', str(len(buf)))
                self.end_headers()
                self.wfile.write(buf)
            except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
                pass  # Client can retry safely using lease/ACK.

        def authorized(self):
            valid = secrets.compare_digest(self.headers.get('X-Tool-Token', ''), session.secret)
            if valid:
                session.touch()
            return valid

        def do_GET(self):
            if not self.authorized():
                return self.answer(403, {'error':'Mã kết nối không hợp lệ'})
            route = urlsplit(self.path)
            query = parse_qs(route.query)
            if route.path == '/api/next':
                return self.answer(200, session.next_task(query.get('worker', [None])[0]))
            if route.path == '/api/ack':
                try:
                    stt = int(query.get('stt', [''])[0])
                except ValueError:
                    return self.answer(400, {'error':'STT không hợp lệ'})
                lease = query.get('lease', [''])[0]
                return self.answer(200, session.ack_status(stt, lease))
            if route.path == '/api/state':
                with session.lock:
                    return self.answer(200, {'connected':session.connected,
                                             'stopped':session.stopped,
                                             'stopRequested':session.stop_requested,
                                             'finished':session.is_done(),
                                             'active':len(session.active),
                                             'pending':len(session.pending),
                                             'saved':len(session.committed),
                                             'confirmed':len(session.confirmed),
                                             'remaining':len(session.tasks)-session.position+len(session.retry_queue),
                                             **session.auth_state(),
                                             'maxTabs':session.max_tabs,
                                             'launchGapMs':int(session.launch_gap_seconds*1000)})
            return self.answer(404, {'error':'Không tồn tại endpoint'})

        def do_POST(self):
            if not self.authorized():
                return self.answer(403, {'error':'Mã kết nối không hợp lệ'})
            try:
                size = int(self.headers.get('Content-Length', '0') or 0)
            except ValueError:
                return self.answer(400, {'error':'Content-Length không hợp lệ'})
            if not 0 < size <= 128_000:
                return self.answer(413, {'error':'Dữ liệu không hợp lệ'})
            try:
                data = json.loads(self.rfile.read(size))
                if not isinstance(data, dict):
                    raise ValueError()
            except (ValueError, UnicodeDecodeError):
                return self.answer(400, {'error':'JSON không hợp lệ'})
            if self.path == '/api/hello':
                if int(data.get('version', 0)) != 5:
                    return self.answer(426, {'error':'HTTP Helper v17 (giao thức 5) là bắt buộc; hãy cập nhật extension.'})
                with session.lock:
                    if session.stopped:
                        return self.answer(409, {'error':'Tool đã dừng'})
                    controller_id = str(data.get('controllerId') or 'legacy')[:100]
                    if session.controller_id is not None and session.controller_id != controller_id:
                        return self.answer(409, {'error':
                            'Đã có bảng điều khiển HTTP Helper kết nối. ' 
                            'Hãy dùng tab dashboard đang chạy; không mở phiên 10 tab thứ hai.'})
                    session.controller_id = controller_id
                    session.connected = True
                    session.last_touch = time.monotonic()
                return self.answer(200, {'ok':True, 'protocol':5,
                                         'maxTabs':session.max_tabs,
                                         'launchGapMs':int(session.launch_gap_seconds*1000)})
            if self.path == '/api/ping':
                return self.answer(200, {'ok':True, 'stopped':session.stopped,
                                         'stopRequested':session.stop_requested,
                                         **session.auth_state()})
            if self.path == '/api/auth-resume':
                ok, message = session.resume_after_auth_probe(data)
                return self.answer(200 if ok else 409, {'ok':ok, 'message':message,
                                                         **session.auth_state()})
            if self.path == '/api/stop':
                with session.lock:
                    session.stop_requested = True
                return self.answer(200, {'ok':True})
            if self.path == '/api/confirm':
                try:
                    stt = int(data.get('stt'))
                except (ValueError, TypeError):
                    return self.answer(400, {'error':'STT không hợp lệ'})
                ok = session.confirm(stt, data.get('lease', ''))
                return self.answer(200 if ok else 409, {'ok':ok, 'confirmed':ok})
            if self.path == '/api/result':
                ok, state = session.receive(data)
                return self.answer(200 if ok else 409,
                                   {'ok':ok, 'saved':state=='saved',
                                    'state':state, 'message':state})
            return self.answer(404, {'error':'Không tồn tại endpoint'})
    return Handler


def run_mb_http_batch(*, core, tasks, pending_tasks, output_wb, output_ws,
                      stop_file, max_tabs, total, scanned, good, bad, errors,
                      selected_choices, launch_gap_seconds=0, port=18731, connect_timeout=300,
                      server_factory=ThreadingHTTPServer):
    """Starts localhost server and awaits the helper dashboard in Chrome MB.

    No tab/window interactions are made from Python. Extension opens its own
    temporary tabs and captures events for those tab IDs only.
    """
    if not selected_choices or len(selected_choices) != 1:
        raise ValueError('Chế độ Chrome MB HTTP yêu cầu chọn đúng 1 profile MB.')
    session = Session(pending_tasks, max_tabs, launch_gap_seconds=launch_gap_seconds)
    server = None
    stopped, incomplete, did_connect = False, False, False
    try:
        try:
            server = server_factory(('127.0.0.1', port), make_handler(session))
        except OSError as exc:
            raise RuntimeError(f'Cổng HTTP nội bộ {port} đang bận. Hãy đóng lượt Tool SEO khác. ({exc})') from exc
        server.daemon_threads = True
        server.timeout = .5
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        print('CHẾ ĐỘ CHROME MB HTTP v17: /login là URL đích để đánh giá, không tự dừng phiên; kiểm tra HTTP và mapping.', flush=True)
        print('Chỉ hoạt động khi extension HTTP hỗ trợ được cài trong Chrome MB đang đăng nhập.', flush=True)
        print('Mở extension Tool SEO Redirect HTTP -> kết nối bằng mã bên dưới.', flush=True)
        print('MÃ KẾT NỐI CHROME MB: ' + session.secret, flush=True)
        emit_event('started', total=total, processed=scanned, good=good, bad=bad,
                   output_file=str(Path(core.OUTPUT_FILE).resolve()))
        deadline = time.monotonic() + connect_timeout
        while pending_tasks:
            if stop_file and Path(stop_file).is_file():
                session.stop_requested = True
            if session.stopped:
                stopped = True
                break
            # Stop after already-assigned URLs have returned: prevents losing
            # up to 10 completed results in simultaneous mode.
            if session.stop_requested:
                stopped = True
                if session.close_ready():
                    break
            if not session.connected:
                if time.monotonic() > deadline:
                    stopped, incomplete = True, True
                    print('Hết thời gian kết nối: mở Chrome MB và bấm Kết nối trong extension hỗ trợ.', flush=True)
                    break
                time.sleep(.2)
                continue
            if not did_connect:
                did_connect = True
                print('Đã kết nối extension HTTP. Chờ kết quả từ Chrome MB...', flush=True)
            try:
                job, data = session.results.get(timeout=.5)
            except queue.Empty:
                if session.is_done() and session.close_ready():
                    break
                if session.stalled():
                    stopped, incomplete = True, True
                    session.stop_requested = True
                    print('Không có tiến triển của STT đang chạy quá ngưỡng an toàn (5 phút) hoặc mất kết nối quá 3 phút. Đã lưu các STT hoàn thành; các STT còn lại cần Chạy tiếp.', flush=True)
                    break
                continue
            stt, source, expected = job
            lease = data.get('lease', '')
            fields, is_good, warnings, chain, status = assess_http_job(
                core, source, expected, data)
            write_row(output_ws, [stt, *fields])
            try:
                # Keep durable ACK for EACH STT; avoid rebuilding and sorting
                # the entire sheet (quadratic work) after every URL. Excel is
                # ordered once at the end; resume maps by STT, not row number.
                output_ws.auto_filter.ref = f'A1:G{output_ws.max_row}'
                save_workbook_atomic(output_wb, core.OUTPUT_FILE)
            except (OSError, PermissionError) as exc:
                stopped, incomplete = True, True
                session.stop_requested = True
                print(f'Không thể ghi Excel STT {stt}: {exc}. KHÔNG ACK kết quả; hãy đóng Excel đầu ra và chạy tiếp.', flush=True)
                break
            # Only HERE is the result considered successfully delivered.
            session.mark_committed(stt, lease)
            if not warnings:
                session.record_success(source, status, fields[1])
            scanned += 1
            good += int(is_good)
            bad += int(not is_good)
            errors += int(bool(warnings))
            print(f'[STT {stt}] ĐÃ LƯU/ACK · HTTP {chain or "không có dữ liệu"} -> {fields[4]}' +
                  ('; ' + '; '.join(warnings[:2]) if warnings else ''), flush=True)
            emit_event('progress', processed=scanned, total=total,
                       good=good, bad=bad, errors=errors)
            if status in {'429', '403'}:
                stopped, incomplete = True, True
                session.stop_requested = True
                print(f'STT {stt} trả HTTP {status}; tạm ngừng cấp URL mới, lưu nốt STT đã cấp.', flush=True)
    finally:
        session.stopped = True
        if server:
            server.shutdown()
            server.server_close()
        try:
            sort_output_rows(output_ws)
            try:
                save_workbook_atomic(output_wb, core.OUTPUT_FILE)
            except OSError as exc:
                stopped, incomplete = True, True
                print(f'Không lưu được Excel ở bước kết thúc: {exc}. Hãy đóng file đang mở và chạy tiếp từ bản đã lưu gần nhất.', flush=True)
        finally:
            if stop_file:
                try:
                    Path(stop_file).unlink(missing_ok=True)
                except OSError:
                    pass
    report = {'output_file': str(Path(core.OUTPUT_FILE).resolve()),
              'total': total, 'processed': scanned, 'good': good, 'bad': bad,
              'errors': errors, 'stopped': stopped, 'incomplete': incomplete}
    emit_event('stopped' if stopped else 'finished', **report)
    print('Đã lưu kết quả: ' + report['output_file'], flush=True)
    return report
