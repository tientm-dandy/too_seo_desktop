"""Verified Windows geometry and temporary page zoom; no browser preference writes."""
from __future__ import annotations

import ctypes
import time
import uuid
from ctypes import wintypes
from pathlib import Path

ZOOM_STEPS = (1.0, .9, .8, .75)


def chrome_hwnd(driver):
    """Identify THIS tab with a short-lived nonce; ambiguous titles cannot match."""
    user32 = ctypes.windll.user32
    user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.IsWindowVisible.argtypes = [wintypes.HWND]
    token = 'ToolSEO-' + uuid.uuid4().hex
    old = driver.title
    try:
        driver.execute_script('document.title=arguments[0]', token)
        driver.execute_cdp_cmd('Page.bringToFront', {})
        deadline = time.monotonic() + 3
        while time.monotonic() < deadline:
            found = []
            def visit(hwnd, _):
                title = ctypes.create_unicode_buffer(2048)
                cls = ctypes.create_unicode_buffer(256)
                user32.GetWindowTextW(hwnd, title, len(title))
                user32.GetClassNameW(hwnd, cls, len(cls))
                if token in title.value and cls.value.startswith('Chrome_WidgetWin_') and user32.IsWindowVisible(hwnd):
                    found.append(hwnd)
                return True
            callback = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)(visit)
            user32.EnumWindows(callback, 0)
            if len(found) == 1:
                return found[0]
            time.sleep(.05)
        raise RuntimeError('Không xác minh được HWND của tab Chrome đang xử lý')
    finally:
        driver.execute_script('document.title=arguments[0]', old)


def browser_zoom(driver):
    """DPR includes page zoom AND Windows monitor scale. Divide by native DPI."""
    hwnd = chrome_hwnd(driver)
    get_dpi = ctypes.windll.user32.GetDpiForWindow
    get_dpi.argtypes = [wintypes.HWND]
    get_dpi.restype = ctypes.c_uint
    dpi = get_dpi(hwnd)
    dpr = float(driver.execute_script('return window.devicePixelRatio'))
    if not dpi or not dpr:
        raise RuntimeError('Không xác minh được browser zoom / Windows DPI')
    return dpr / (dpi / 96.0)


SAVE_STATE_JS = r"""
const e=document.documentElement;
window.__ggCapture={zoom:e.style.getPropertyValue('zoom'),priority:e.style.getPropertyPriority('zoom'),
 x:scrollX,y:scrollY,scrollers:[...document.querySelectorAll('*')]
 .filter(e=>e.scrollHeight>e.clientHeight+2&&/(auto|scroll)/.test(getComputedStyle(e).overflowY))
 .map(e=>({e,x:e.scrollLeft,y:e.scrollTop}))};
return parseFloat(getComputedStyle(e).zoom)||1;
"""

RESTORE_JS = r"""
window.__ggHighlight?.dispose();const s=window.__ggCapture;
if(s){const e=document.documentElement;
 if(s.zoom)e.style.setProperty('zoom',s.zoom,s.priority);else e.style.removeProperty('zoom');
 for(const p of s.scrollers)if(p.e.isConnected)p.e.scrollTo({left:p.x,top:p.y,behavior:'instant'});
 window.scrollTo({left:s.x,top:s.y,behavior:'instant'});delete window.__ggCapture;}
"""

ALIGN_JS = r"""
const h=window.__ggHighlight, root=arguments[0],prompt=arguments[1],move=arguments[2],promptFirst=arguments[3]===true;
if(!root?.isConnected)return {valid:false};
const target=promptFirst?null:h?.ranges[0];
const bounds=()=>target?target.getBoundingClientRect():root.getBoundingClientRect();
if(promptFirst&&!prompt?.isConnected)return {valid:false};
if(move&&promptFirst){
 prompt.scrollIntoView({block:'start',inline:'nearest',behavior:'instant'});
 let sc=prompt.parentElement;
 while(sc&&!(sc.scrollHeight>sc.clientHeight+2&&/(auto|scroll)/.test(getComputedStyle(sc).overflowY)))sc=sc.parentElement;
 const offset=prompt.getBoundingClientRect().top-60;
 if(sc)sc.scrollTop+=offset;else window.scrollBy(0,offset);
}else if(move){
 (target?.startContainer.parentElement||root).scrollIntoView({block:'center',inline:'nearest',behavior:'instant'});
 // Try to include the prompt by moving the same scroll container, if it fits.
 if(prompt?.isConnected){const a=prompt.getBoundingClientRect(),b=bounds();
   if(b.bottom-a.top<innerHeight-100){
     let sc=root.parentElement;
     while(sc&&!(sc.scrollHeight>sc.clientHeight+2&&/(auto|scroll)/.test(getComputedStyle(sc).overflowY)))sc=sc.parentElement;
     if(sc)sc.scrollTop+=a.top-60;else window.scrollBy(0,a.top-60);
   }
 }
}
h?.redraw();
const r=bounds(),p=prompt?.getBoundingClientRect();
const inside=r=>r&&r.width>0&&r.height>0&&r.top>=8&&r.left>=4&&r.bottom<=innerHeight-8&&r.right<=innerWidth-4;
const rects=target?[...target.getClientRects()]:[];
const visible=target?rects.some(inside):(r.bottom>40&&r.top<innerHeight-40&&r.width>0);
// Check that a foreground popup/composer does not cover the actual text.
const check=rects.find(inside)||r;
const x=Math.max(1,Math.min(innerWidth-2,check.left+check.width/2));
const y=Math.max(1,Math.min(innerHeight-2,Math.max(40,check.top)+Math.min(check.height/2,20)));
const hit=document.elementFromPoint(x,y);
const unobscured=!!hit&&(root.contains(hit)||hit.contains(root));
const boxes=h?[...h.layer.children]:[];
const aligned=!target||boxes.some(box=>{
 const b=box.getBoundingClientRect();return rects.some(t=>Math.abs(b.left-(t.left-2))<1.5&&Math.abs(b.top-(t.top-2))<1.5&&Math.abs(b.width-(t.width+4))<1.5);
});
const promptInside=inside(p);
const promptHit=promptInside?document.elementFromPoint(p.left+p.width/2,p.top+Math.min(p.height/2,20)):null;
const promptClear=!!promptHit&&(prompt.contains(promptHit)||promptHit.contains(prompt));
return {valid:visible&&unobscured&&aligned&&(!promptFirst||(promptInside&&promptClear)),both:promptInside&&promptClear&&visible,aligned,
 geometry:[r.x,r.y,r.width,r.height,innerWidth,innerHeight,...(p?[p.x,p.y,p.width,p.height]:[])].map(x=>Math.round(x*10)/10)};
"""


def wait_layout(driver, root, prompt=None, timeout=4, *, prompt_first=False):
    last = None
    stable = 0
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        state = driver.execute_script(ALIGN_JS, root, prompt, False, prompt_first) or {}
        geometry = state.get('geometry')
        stable = stable + 1 if geometry and geometry == last else 0
        if stable >= 3:
            return state
        last = geometry
        time.sleep(.12)
    raise RuntimeError('Bố cục chưa ổn định; từ chối chụp ảnh lệch')


def prepare(driver, root, prompt=None, *, prompt_first=False):
    if prompt_first and prompt is None:
        raise RuntimeError("Không tìm thấy câu hỏi đã gửi để chụp ảnh")
    native_zoom = browser_zoom(driver)
    css_zoom = float(driver.execute_script(SAVE_STATE_JS))
    current = native_zoom * css_zoom
    steps = [max(.75, current)] + [step for step in ZOOM_STEPS if step < current - .01]
    state = {}
    for effective in dict.fromkeys(steps):
        if effective < .75:
            raise ValueError('Zoom không được dưới 75%')
        driver.execute_script("document.documentElement.style.setProperty('zoom',String(arguments[0]),'important')", effective/native_zoom)
        driver.execute_script(ALIGN_JS, root, prompt, True, prompt_first)
        state = wait_layout(driver, root, prompt, prompt_first=prompt_first)
        if state.get('valid') and (state.get('both') or prompt is None):
            break
    if not state.get('valid') and not prompt_first:
        driver.execute_script(ALIGN_JS, root, None, True)
        state = wait_layout(driver, root, prompt)
    if not state.get('valid'):
        raise RuntimeError('Keyword/câu trả lời bị che hoặc khung đỏ không khớp; không chụp')
    return state


def validate_image(path: Path):
    from PIL import Image, ImageStat
    with Image.open(path) as img:
        img.verify()
    with Image.open(path) as img:
        img.load()
        if img.width < 320 or img.height < 200:
            raise ValueError('Ảnh quá nhỏ')
        if max(ImageStat.Stat(img.convert('RGB')).stddev) < .5:
            raise ValueError('Ảnh trắng/đơn sắc, không phải bằng chứng hợp lệ')
