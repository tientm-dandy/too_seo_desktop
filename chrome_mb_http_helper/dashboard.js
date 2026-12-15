/* Tool SEO Mac M5 RAM-safe 1.4.1: durable ACK + retries, ten persistent tabs (one MB Chrome profile).
 * Each tab has one independent main-frame HTTP chain; no cookies/passwords.
 * HTTP source is Chrome webRequest, not the Link Redirect Trace popup.
 */
'use strict';
const BASE = 'http://127.0.0.1:18731';
const watch = new Map();          // tabId -> ONLY its current navigation
// A bounded DOM log: an unlimited textContent += log grows memory and DOM work.
const MAX_LOG_LINES = 160;
const logLines = [];
// Each slot is closed and recreated after a few jobs to release heavy page renderers.
const RECYCLE_EVERY = 5;
let token = '';
// Different dashboard tabs must not both start a second ten-tab worker pool.
const CONTROLLER_ID = 'dash-' + Math.random().toString(36).slice(2) + '-' + Date.now();
let stopped = false;
let completed = 0;
let inFlight = 0;
let launchGapMs = 0;
let lastLaunch = 0;
let heartbeatFinished = false;
let missingHeartbeats = 0;
let launchGate = Promise.resolve();
const slots = [];
const $ = id => document.getElementById(id);
const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));
function log(message) {
  const line = `[${new Date().toLocaleTimeString()}] ${String(message).slice(0, 600)}`;
  logLines.push(line);
  if (logLines.length > MAX_LOG_LINES) logLines.splice(0, logLines.length - MAX_LOG_LINES);
  $('log').textContent = logLines.join('\n') + '\n';
  $('log').scrollTop = $('log').scrollHeight;
}
function refreshSummary() {
  $('live').textContent = `Tab đã tạo: ${slots.length} · Đang kiểm tra: ${inFlight} · Đã nhận kết quả: ${completed}`;
}
function paintSlot(slot, state, job) {
  const node = slot.node;
  if (!node) return;
  node.dataset.state = state;
  const url = job?.url || '';
  const label = job ? `STT ${job.stt}` : 'Không có URL';
  node.querySelector('.slot-heading').textContent = `Tab ${String(slot.index + 1).padStart(2,'0')} · ${state}`;
  node.querySelector('.slot-job').textContent = label;
  node.querySelector('.slot-url').textContent = url ? url.slice(0, 90) : '';
  node.querySelector('.slot-url').title = url;
}
async function api(path, body) {
  const opts = {headers: {'X-Tool-Token': token}, cache:'no-store'};
  if (body !== undefined) {
    opts.method = 'POST'; opts.body = JSON.stringify(body);
    opts.headers['Content-Type'] = 'application/json';
  }
  // Prevent one hung localhost connection from blocking a worker forever.
  let abortTimeout;
  if (typeof AbortController !== 'undefined') {
    const controller = new AbortController();
    opts.signal = controller.signal;
    abortTimeout = setTimeout(() => controller.abort(), 12000);
  }
  let res;
  try { res = await fetch(BASE + path, opts); }
  finally { if (abortTimeout !== undefined) clearTimeout(abortTimeout); }
  let data = {};
  try { data = await res.json(); } catch (_) {}
  if (!res.ok) {
    const error = new Error(`${res.status} ${data.error || data.message || path}`);
    error.httpStatus = res.status;
    throw error;
  }
  return data;
}
// Only transient transport errors / 5xx / 429 are retried. Invalid token,
// obsolete extension protocol and wrong lease must be shown to the user.
function retryable(err) {
  return !err.httpStatus || err.httpStatus === 429 || err.httpStatus >= 500;
}
async function retryApi(path, body, maxMs=150000) {
  const deadline = Date.now() + maxMs;
  let attempt = 0;
  while (true) {
    try { return await api(path, body); }
    catch (err) {
      if (!retryable(err) || Date.now() >= deadline) throw err;
      attempt++;
      if (attempt === 1 || attempt % 6 === 0) {
        log(`Kết nối nội bộ gián đoạn (${path}), đang gửi lại lần ${attempt}; không bỏ STT đã nhận.`);
      }
      const wait = Math.min(7000, 400 * (2 ** Math.min(attempt, 4))) + Math.floor(Math.random() * 250);
      await sleep(Math.min(wait, Math.max(1, deadline - Date.now())));
    }
  }
}
async function confirmSaved(payload) {
  // Python needs evidence that the browser received the durable ACK before
  // it can close the localhost server. POST may be repeated safely.
  const reply = await retryApi('/api/confirm', {stt:payload.stt, lease:payload.lease}, 90000);
  if (!reply.confirmed) throw new Error('Tool SEO chưa xác nhận ACK cuối.');
}
async function sendResultUntilSaved(payload) {
  const deadline = Date.now() + 165000;
  const ack = `/api/ack?stt=${encodeURIComponent(payload.stt)}&lease=${encodeURIComponent(payload.lease)}`;
  while (Date.now() < deadline) {
    const remaining = Math.max(1000, deadline - Date.now());
    // POST is idempotent; if its response was lost, resubmit same STT+lease.
    let sent;
    try { sent = await retryApi('/api/result', payload, Math.min(remaining, 50000)); }
    catch (err) {
      if (!retryable(err)) throw err;
      continue;
    }
    if (sent.saved) { await confirmSaved(payload); return 'saved'; }
    if (sent.state === 'deferred') return 'deferred';
    // Server returns 200/pending when RECEIVED, not when XLSX was persisted.
    // Poll until the Python workbook save has finished successfully.
    while (Date.now() < deadline) {
      await sleep(550);
      try {
        const state = await api(ack);
        if (state.saved) { await confirmSaved(payload); return 'saved'; }
        if (state.state === 'deferred') return 'deferred';
        if (state.state === 'unknown') throw new Error('ACK không nhận ra STT/lease.');
      } catch (err) {
        if (!retryable(err)) throw err;
        log(`Chưa nhận ACK lưu Excel cho STT ${payload.stt}; tiếp tục đồng bộ với Python.`);
        break; // reconnect by resending same result, not fetching new job
      }
    }
  }
  throw new Error(`Quá hạn xác nhận lưu Excel cho STT ${payload.stt}. Chạy tiếp từ file kết quả đã lưu.`);
}
async function heartbeat() {
  while (!heartbeatFinished) {
    await sleep(8000);
    if (heartbeatFinished) break;
    try {
      const state = await api('/api/ping', {source:'dashboard'});
      missingHeartbeats = 0;
      if (state.stopped) stopped = true;
    } catch (err) {
      missingHeartbeats++;
      if (missingHeartbeats === 3) log('Cảnh báo: mất heartbeat với Python. Đang tự kết nối lại; kết quả chờ ACK sẽ được giữ.');
    }
  }
}
function mainFrame(d) {
  return Number.isInteger(d.tabId) && d.tabId >= 0 && d.type === 'main_frame' && d.frameId === 0;
}
chrome.webRequest.onBeforeRequest.addListener(d => {
  if (!mainFrame(d)) return;
  const x = watch.get(d.tabId);
  if (!x || x.done) return;
  if (!x.requestId) {
    x.requestId = d.requestId;
    x.initialURL = d.url;
  } else if (x.requestId !== d.requestId) {
    x.extraNavigation = true;
  }
}, {urls:['<all_urls>'], types:['main_frame']});
chrome.webRequest.onBeforeRedirect.addListener(d => {
  if (!mainFrame(d)) return;
  const x = watch.get(d.tabId);
  if (!x || x.done || x.requestId !== d.requestId) return;
  x.hops.push({url:d.url, status:String(d.statusCode), redirect_to:d.redirectUrl});
}, {urls:['<all_urls>'], types:['main_frame']});
chrome.webRequest.onCompleted.addListener(d => {
  if (!mainFrame(d)) return;
  const x = watch.get(d.tabId);
  if (!x || x.done || x.requestId !== d.requestId) return;
  x.hops.push({url:d.url, status:String(d.statusCode), redirect_to:''});
  x.done = true;
  x.resolve();
}, {urls:['<all_urls>'], types:['main_frame']});
chrome.webRequest.onErrorOccurred.addListener(d => {
  if (!mainFrame(d)) return;
  const x = watch.get(d.tabId);
  if (!x || x.done || x.requestId !== d.requestId) return;
  x.warnings.push('Lỗi tải main-frame: '+String(d.error));
  x.done = true;
  x.resolve();
}, {urls:['<all_urls>'], types:['main_frame']});

// Applies to START times only. Zero means 10 navigations may begin concurrently.
async function waitForTurn() {
  if (launchGapMs <= 0) return;
  const predecessor = launchGate;
  let release;
  launchGate = new Promise(resolve => { release = resolve; });
  await predecessor;
  try {
    const wait = lastLaunch + launchGapMs - Date.now();
    if (wait > 0) await sleep(wait);
    lastLaunch = Date.now();
  } finally { release(); }
}
// Unlike Promise.race([finished, sleep(45000)]), this cancels the timeout
// when the HTTP request finishes instead of leaving many timers outstanding.
async function waitForHttp(finishedPromise, timeoutMs) {
  let timer;
  try {
    return await Promise.race([
      finishedPromise.then(() => true),
      new Promise(resolve => { timer = setTimeout(() => resolve(false), timeoutMs); })
    ]);
  } finally {
    if (timer !== undefined) clearTimeout(timer);
  }
}

// Recycling an extension-owned tab frees its renderer and site memory. Never
// touch the user's pre-existing Chrome tabs, and recycle ONLY after durable ACK.
async function recycleSlot(slot) {
  const oldId = slot.tabId;
  watch.delete(oldId);
  await chrome.tabs.remove(oldId);
  const tab = await chrome.tabs.create({windowId:slot.windowId, url:'about:blank', active:false});
  slot.tabId = tab.id;
  log(`Tab ${slot.index+1}: đã giải phóng trang cũ và tạo tab mới sau ${slot.jobsDone} URL.`);
}

async function runJob(job, slot) {
  let started = false;
  const x = {tabId:slot.tabId, source:job.url, requestId:null, initialURL:'', hops:[],
             done:false, extraNavigation:false, warnings:[]};
  x.finished = new Promise(resolve => {x.resolve = resolve;});
  try {
    await waitForTurn();
    // A job already assigned by Tool SEO must finish even if Stop was clicked.
    // Strictly one active job per tab; old completed state's removed before navigation.
    if (watch.has(slot.tabId)) throw new Error('Tab đang xử lý STT khác.');
    watch.set(slot.tabId, x);
    paintSlot(slot, 'Đang tải', job);
    inFlight++;
    started = true;
    refreshSummary();
    try {
      await chrome.tabs.update(slot.tabId, {url:job.url, active:false});
    } catch (err) {
      x.warnings.push('Không mở được URL: '+String(err.message || err));
      x.done = true; x.resolve();
    }
    const finished = await waitForHttp(x.finished, 45000);
    if (!finished) x.warnings.push('Không hoàn thành main-frame request trong 45 giây.');
    if (!x.requestId) x.warnings.push('Không thu được requestId của main-frame.');
    if (x.extraNavigation) x.warnings.push('Có điều hướng main-frame khác ngoài HTTP redirect.');
    await sleep(650); // detect JS/META navigation outside the HTTP redirect chain
    let browserFinalURL = '';
    try {browserFinalURL = (await chrome.tabs.get(slot.tabId)).url || '';} catch (_) {}
    const hops = x.hops;
    const last = hops.length ? hops[hops.length-1] : {};
    const payload = {
      stt:job.stt, lease:job.lease, source_url:job.url, hops,
      final_url:last.url || '', final_status:last.status || '',
      browser_final_url:browserFinalURL, warnings:x.warnings
    };
    const committed = await sendResultUntilSaved(payload);
    if (committed !== 'saved') throw new Error('Kết quả không được xác nhận lưu Excel.');
    completed++;
    const chain = hops.map(h => h.status).join(' → ') || 'NO HTTP';
    log(`Tab ${slot.index+1} · STT ${job.stt} · ĐÃ LƯU/ACK · ${chain} · ${last.url || job.url}`);
    paintSlot(slot, 'Đã xong', job);
    slot.jobsDone++;
    if (slot.jobsDone % RECYCLE_EVERY === 0) {
      await recycleSlot(slot);
    } else {
      // Unload page scripts, images and media immediately after ACK. The
      // next job reuses the same tab but no longer keeps the last page alive.
      try { await chrome.tabs.update(slot.tabId, {url:'about:blank', active:false}); }
      catch (err) { log(`Tab ${slot.index+1}: không thể giải phóng trang: ${String(err.message || err)}`); }
    }
  } catch (err) {
    stopped = true;
    log(`Lỗi Tab ${slot.index+1} / STT ${job.stt}: ${String(err.message || err)}`);
    $('status').textContent = 'Bị gián đoạn – kiểm tra Nhật ký Tool SEO và chạy tiếp.';
    paintSlot(slot, 'Lỗi', job);
  } finally {
    if (watch.get(slot.tabId) === x) watch.delete(slot.tabId);
    if (started) inFlight--;
    refreshSummary();
    // DO NOT close the tab. Reuse it for the next STT. Close only after ALL jobs.
  }
}
async function worker(slot) {
  while (!stopped) {
    let reply;
    try { reply = await retryApi('/api/next?worker=tab-'+String(slot.index+1), undefined, 150000); }
    catch (err) { stopped = true; log('Không còn kết nối Tool SEO: '+String(err.message || err)); break; }
    if (reply.stopped || reply.finished) break;
    if (!reply.job) { await sleep(450); continue; }
    await runJob(reply.job, slot);
  }
  paintSlot(slot, 'Hoàn tất', null);
}
async function makeVisibleSlots(count) {
  const dashboard = await chrome.tabs.getCurrent();
  if (!dashboard || !dashboard.windowId) throw new Error('Không tìm thấy cửa sổ Chrome MB của dashboard.');
  // Create all tabs UP FRONT, within the same Chrome window. Retain each tab.
  const created = await Promise.all(Array.from({length:count}, async (_, index) => {
    const tab = await chrome.tabs.create({windowId:dashboard.windowId, url:'about:blank', active:false});
    return {index, tabId:tab.id, windowId:dashboard.windowId, jobsDone:0, node:null};
  }));
  slots.push(...created);
  slots.sort((a,b)=>a.index-b.index);
  for (const slot of slots) {
    const node = document.createElement('div');
    node.className = 'slot';
    const heading = document.createElement('div'); heading.className = 'slot-heading';
    const job = document.createElement('div'); job.className = 'slot-job';
    const url = document.createElement('div'); url.className = 'slot-url';
    node.append(heading,job,url);
    $('slots').append(node);
    slot.node = node;
    paintSlot(slot,'Đang chờ',null);
  }
  refreshSummary();
  log(`Đã mở ${slots.length} tab Chrome. Tự giải phóng trang sau mỗi URL, tạo lại tab sau ${RECYCLE_EVERY} URL/tab; giữ tối đa ${MAX_LOG_LINES} dòng nhật ký.`);
}
async function closeSlots() {
  for (const slot of slots) {
    watch.delete(slot.tabId);
    try { await chrome.tabs.remove(slot.tabId); } catch (_) {}
  }
}
async function main() {
  const stored = await chrome.storage.session.get('toolSeoToken');
  token = stored.toolSeoToken || '';
  if (!token) throw new Error('Chưa có mã kết nối. Hãy bấm icon Tool SEO để nhập mã từ Nhật ký.');
  const hello = await retryApi('/api/hello', {version:5, controllerId:CONTROLLER_ID}, 30000);
  const count = Math.min(10, Math.max(1, Number(hello.maxTabs) || 1));
  launchGapMs = Math.max(0, Number(hello.launchGapMs) || 0);
  $('status').textContent = `v17 · RAM-safe 1.4.1 · Đã kết nối · ${count} tab cố định · ACK sau khi ghi Excel · khoảng cách ${launchGapMs / 1000} giây`;
  if (count >= 5 && launchGapMs === 0) log('LƯU Ý: mở đồng thời có thể bị website giới hạn lưu lượng; chỉ dùng trong môi trường được phép.');
  $('stop').onclick = async () => {
    stopped = true;
    $('status').textContent = 'Đã ngừng cấp URL mới; chờ các URL hiện tại hoàn tất…';
    try {await api('/api/stop', {reason:'user'});} catch (_) {}
  };
  const pulse = heartbeat();
  try {
    await makeVisibleSlots(count);
    await Promise.all(slots.map(slot => worker(slot)));
  } finally {
    heartbeatFinished = true;
    await closeSlots();
  }
  $('status').textContent = stopped ? 'Đã dừng – xem kết quả đã lưu trong Tool SEO.'
                                     : `Hoàn tất ${completed} URL; đã đóng ${slots.length} tab kiểm tra.`;
  log('Kết thúc. Không đóng bất kỳ tab công việc Chrome MB có sẵn nào.');
  document.title = 'Tool SEO HTTP - Đã kết thúc';
}
main().catch(err => {
  document.title = 'Tool SEO HTTP - Đã kết thúc';
  $('status').textContent = 'Không thể chạy extension Tool SEO.';
  log(String(err.message || err));
});
