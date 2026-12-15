"""Perplexity DOM adapter. Persistent signed-in browser; no identity rotation, API or challenge solving."""
from __future__ import annotations
import time
from dataclasses import dataclass
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.common.exceptions import (ElementClickInterceptedException,
    ElementNotInteractableException, StaleElementReferenceException, WebDriverException)

URL = 'https://www.perplexity.ai/'
BARRIERS = {'AUTH_REQUIRED','CAPTCHA_REQUIRED','RATE_LIMITED','ACCESS_BLOCKED'}
SNAPSHOT_JS = r'''
const visible=e=>!!e&&e.getClientRects().length>0&&getComputedStyle(e).visibility!=='hidden';
const composer=[...document.querySelectorAll('textarea,[contenteditable="true"][role="textbox"],[contenteditable="true"]')].find(visible);
const composer_text=composer ? (('value' in composer ? composer.value : composer.innerText)||'').trim() : '';
const main=document.querySelector('main')||document.body;
const user_messages=[...main.querySelectorAll('[data-testid="user-message"],[data-message-author-role="user"],h1')]
 .filter(visible).map(e=>(e.innerText||e.textContent||'').trim()).filter(Boolean);
const candidates=[...main.querySelectorAll('[data-testid="answer"],.prose')]
 .filter(e=>visible(e)&&!e.closest('aside,nav,[role="dialog"],form,[data-testid*="source"],[data-testid*="related"]'));
const roots=candidates.filter(e=>!candidates.some(x=>x!==e&&x.contains(e)));
const root=roots.length===1?roots[0]:null;
const clean=root?.cloneNode(true);
clean?.querySelectorAll('button,sup,nav,aside,[data-testid*="citation"],[class*="citation"],[data-testid*="source"]').forEach(e=>e.remove());
const text=(clean?.textContent||'').trim();
const controls=[...document.querySelectorAll('button,[role="button"]')].filter(visible);
const label=e=>[e.innerText,e.getAttribute('aria-label'),e.getAttribute('title'),e.getAttribute('data-testid')].filter(Boolean).join(' ');
const generating=controls.some(e=>/^(stop|dừng)$|stop (generating|response|answer)|dừng (tạo|trả lời)/i.test(label(e)))||
 [...main.querySelectorAll('[aria-busy="true"],[data-state="streaming"]')].some(visible);
let scope=root;
for(let i=0;scope&&i<6&&!scope.querySelector('button[aria-label="Sao chép"],button[aria-label*="Copy"]');i++)scope=scope.parentElement;
const completed=!!scope&&[...scope.querySelectorAll('button')].filter(visible)
 .some(e=>/copy|sao chép/i.test(label(e)));
const dialogs=[...document.querySelectorAll('[role="dialog"],[role="alert"],iframe')].filter(visible)
 .map(e=>(e.innerText||'')+' '+(e.title||'')+' '+(e.src||'')).join('\n');
const body=(document.body.innerText||'').slice(0,25000);
let barrier='';
if(/verify (you are|that you are) human|checking your browser|just a moment|xác minh.*con người|captcha|challenges.cloudflare.com/i.test(dialogs+' '+(root?'':body)))barrier='CAPTCHA_REQUIRED';
else if(/rate limit|too many requests|you.ve reached.*limit|usage limit|out of.*searches|đạt.*giới hạn|quá nhiều yêu cầu/i.test(dialogs+' '+(root?'':body)))barrier='RATE_LIMITED';
else if(/access denied|access blocked|automated requests|bị chặn truy cập/i.test(dialogs+' '+(root?'':body)))barrier='ACCESS_BLOCKED';
else if([...document.querySelectorAll('[data-testid="login-modal"]')].some(visible))barrier='AUTH_REQUIRED';
else if(/(sign in|log in|đăng nhập).*(to continue|to ask|để tiếp tục)|create an account to continue/i.test(dialogs+' '+(!composer?body:'')))barrier='AUTH_REQUIRED';
const logged_out=[...document.querySelectorAll('button,a')].filter(visible).some(e=>
 !root?.contains(e)&&/^(sign in|log in|đăng nhập)$/i.test((e.innerText||'').trim()));
const account_control=[...document.querySelectorAll('[data-testid="user-menu"],[data-testid="account-menu"],button[aria-label="Account"],button[aria-label="Tài khoản"],button[aria-label="Profile"],button[aria-label="Hồ sơ"]')].some(visible);
return {logged_out,account_control,root,text,generating,completed,barrier,composer:!!composer,composer_text,user_messages,roots:roots.length,url:location.href};
'''

class PerError(RuntimeError):
    def __init__(self,status,message=''):
        super().__init__(message or status);self.status=status

def create_driver(profile):
    from features.gemini_grok_checker.profiles import make_driver
    return make_driver(profile, preserve_automation_indicator=True)


def require_authenticated(driver,stop=lambda:False):
    """Require a usable signed-in UI/session, never silently fall back to guest."""
    import re
    deadline=time.monotonic()+30
    while time.monotonic()<deadline:
        if stop():raise PerError('STOPPED')
        snap=snapshot(driver)
        if snap.get('logged_out'):
            raise PerError('AUTH_REQUIRED','Chọn Mở Chrome đăng nhập, đăng nhập Perplexity rồi đóng Chrome và lưu phiên.')
        # Read only presence; never store or log cookie values.
        session=any(re.search(r'(?:next-auth|authjs)\.session-token(?:\.\d+)?$', c['name']) and bool(c.get('value')) for c in driver.get_cookies())
        if snap['composer'] and (snap.get('account_control') or session):return
        time.sleep(.3)
    raise PerError('AUTH_UNVERIFIED','Không xác minh được phiên đăng nhập; chưa gửi prompt.')


def snapshot(driver):
    snap=driver.execute_script(SNAPSHOT_JS)
    if snap['barrier']:raise PerError(snap['barrier'])
    if snap.get('logged_out'):raise PerError('AUTH_REQUIRED','Perplexity đang ở trạng thái chưa đăng nhập')
    return snap

@dataclass
class Completion:
    baseline: str=''
    last: str=''
    stable_since: float=0
    saw_text: bool=False
    def observe(self,snap,now):
        text=snap.get('text','')
        fresh=bool(text and text!=self.baseline)
        self.saw_text=self.saw_text or fresh
        if text!=self.last or snap.get('generating'):
            self.last=text;self.stable_since=now
        return fresh and not snap.get('generating') and snap.get('completed',False) and now-self.stable_since>=2

# Prefer the visible submit arrow in the SAME composer as the entered prompt.
# In newer Perplexity UIs, Enter can insert a newline rather than dispatch.
SEND_BUTTON_JS = r'''
const editor=arguments[0];
const visible=e=>!!e&&e.getClientRects().length>0&&getComputedStyle(e).visibility!=='hidden';
const label=e=>[e.getAttribute('aria-label'),e.getAttribute('title'),e.getAttribute('data-testid'),e.innerText]
 .filter(Boolean).join(' ').trim().toLowerCase();
const er=editor.getBoundingClientRect();
let scopes=[];
let parent=editor;
for(let i=0;parent&&i<11;i++,parent=parent.parentElement){
 if(parent.tagName==='FORM')scopes.unshift(parent);
 else if(i>=2)scopes.push(parent);
}
for(const scope of scopes){
 const items=[...scope.querySelectorAll('button,[role="button"]')].filter(e=>visible(e)&&!e.disabled&&e.getAttribute('aria-disabled')!=='true');
 const scored=items.map(e=>{
  const r=e.getBoundingClientRect(),name=label(e),type=(e.getAttribute('type')||'').toLowerCase();
  const icon=(e.querySelector('svg')?.outerHTML||'').toLowerCase();
  if(/lucide-mic|icon-mic|microphone|lucide-audio|icon-audio/.test(icon))return null;
  if(/mic|voice|microphone|model|file|upload|attach|add|search mode|copy|share|đính kèm|giọng nói|mô hình/.test(name))return null;
  const distanceX=Math.abs(r.right-er.right),distanceY=Math.abs(r.bottom-er.bottom);
  // A composer action must be close to its own editor, never from a sidebar.
  if(r.left<er.left-35||r.right>er.right+120||r.top<er.top-80||r.bottom>er.bottom+125)return null;
  let score=0;
  if(type==='submit')score+=150;
  if(/send-button|submit-button|ask-button/.test(name))score+=120;
  if(/(^|[\s_-])(send|submit|ask|gửi)([\s_-]|$)/.test(name))score+=100;
  if(/arrow-up|arrowup|up-arrow|send|lucide-arrow-up|m6 19l6-6|m12 19v-/.test(icon))score+=70;
  if(r.left>er.left+er.width*.55)score+=15;
  score+=Math.max(0,20-distanceX/10)+Math.max(0,10-distanceY/15);
  return {e,score,arrowShape:!!e.querySelector('svg')&&r.width<=72&&r.height<=72&&r.left>er.left+er.width*.55};
 }).filter(Boolean).sort((a,b)=>b.score-a.score);
 if(scored.length && (scored[0].score>=65 ||
    // If no accessible label is provided, the rightmost circular button is
    // a last resort only inside the editor's own form.
    (scope.tagName==='FORM'&&scored[0].score>=25) ||
    (scored[0].arrowShape&&scored[0].score>=38)))return scored[0].e;
}
return null;
'''


def _clean_text(value):
    import unicodedata
    return ' '.join(unicodedata.normalize('NFC', str(value or '')).split()).casefold()


def _submitted(snap, prompt, baseline_url, baseline_answer):
    """Positive evidence of a send, not merely a keypress or an empty editor."""
    from urllib.parse import urlparse
    url = str(snap.get('url') or '')
    path = urlparse(url).path
    if url != baseline_url and path.startswith('/search/'):
        return True
    needle = _clean_text(prompt)
    if needle and any(_clean_text(t) == needle for t in snap.get('user_messages') or []):
        return True
    if snap.get('text') and _clean_text(snap['text']) != _clean_text(baseline_answer):
        return True
    if snap.get('generating'):
        return True
    return False


def _editor_text(driver, element):
    return driver.execute_script(
        "return (('value' in arguments[0] ? arguments[0].value : arguments[0].innerText) || '').trim();",
        element)


def _try_send_button(driver, editor):
    """Explicitly click the visible composer send arrow (not the model/mic)."""
    button = driver.execute_script(SEND_BUTTON_JS, editor)
    if button is None:
        return False
    try:
        button.click()
    except (ElementClickInterceptedException, ElementNotInteractableException, StaleElementReferenceException):
        # The button can redraw after typing. Re-query once before giving up.
        button = driver.execute_script(SEND_BUTTON_JS, editor)
        if button is None:
            return False
        driver.execute_script('arguments[0].click()', button)
    return True


def submit(driver,prompt,stop=lambda:False):
    """Type, explicitly click Send and verify dispatch before returning.

    One retry is allowed ONLY if the composer still holds the full prompt on
    the original homepage with no response evidence. Otherwise never resend.
    """
    deadline=time.monotonic()+30
    while time.monotonic()<deadline:
        if stop():raise PerError('STOPPED')
        snap=snapshot(driver)
        if snap.get('logged_out'):raise PerError('AUTH_REQUIRED','Phiên đăng nhập đã hết hạn')
        if snap['composer']:break
        time.sleep(.25)
    else:raise PerError('INPUT_NOT_FOUND')
    if snap['text']:raise PerError('ANSWER_INCOMPLETE','Unexpected old answer on new tab')
    boxes=driver.find_elements(By.CSS_SELECTOR,'textarea,[contenteditable="true"][role="textbox"],[contenteditable="true"]')
    box=next((e for e in boxes if e.is_displayed() and e.is_enabled()),None)
    if box is None:raise PerError('INPUT_NOT_FOUND')
    for button in driver.find_elements(By.TAG_NAME,'button'):
        if button.is_displayed() and button.text.strip() in ('Từ chối tùy chọn','Reject optional'):
            button.click();break
    box.click()
    box.send_keys(prompt)
    # Do not send anything if the editor did not actually accept the prompt.
    if _clean_text(_editor_text(driver,box))!=_clean_text(prompt):
        raise PerError('SEND_NOT_CONFIRMED','Nội dung trong ô nhập không khớp prompt; chưa gửi')
    baseline_url=snap.get('url','');baseline_answer=snap.get('text','')
    state=Completion(baseline=baseline_answer)
    for attempt in range(2):
        if stop():raise PerError('STOPPED')
        try:
            clicked=_try_send_button(driver,box)
        except WebDriverException as exc:
            raise PerError('SUBMISSION_UNCERTAIN','Nút gửi có lỗi khi nhấn: '+str(exc)) from exc
        if not clicked:
            # Do NOT press Enter: on modern Perplexity it inserts a newline,
            # leaving a filled but unsent prompt (observed user failure).
            # Re-query the current composer for an enabled Send arrow; if none
            # exists, report a definitely unsent job for safe explicit Resume.
            end_button=time.monotonic()+6
            while time.monotonic()<end_button and not stop():
                time.sleep(.3)
                boxes=driver.find_elements(By.CSS_SELECTOR,
                    'textarea,[contenteditable="true"][role="textbox"],[contenteditable="true"]')
                box=next((e for e in boxes if e.is_displayed() and e.is_enabled()),None)
                if box is None:
                    break
                try:
                    clicked=_try_send_button(driver,box)
                except WebDriverException as exc:
                    raise PerError('SUBMISSION_UNCERTAIN',
                        'Nút gửi bị lỗi khi thao tác: '+str(exc)) from exc
                if clicked:
                    break
            if not clicked:
                raise PerError('SEND_BUTTON_NOT_FOUND',
                    'Không tìm thấy nút Gửi đang hoạt động trên Perplexity; '
                    'prompt chưa gửi (tool không dùng Enter thay thế)')
        end=time.monotonic()+12
        last=snap
        while time.monotonic()<end:
            if stop():raise PerError('STOPPED')
            last=snapshot(driver)
            if _submitted(last,prompt,baseline_url,baseline_answer):
                return state
            time.sleep(.25)
        # Only a visible, unchanged prompt on the same home URL establishes
        # that this attempt did not send. Anything else may be in flight.
        can_retry=(last.get('url')==baseline_url and
                   _clean_text(last.get('composer_text'))==_clean_text(prompt) and
                   not last.get('text') and not last.get('generating'))
        if not can_retry:
            raise PerError('SUBMISSION_UNCERTAIN',
                'Đã thao tác gửi nhưng chưa xác minh được; không gửi trùng prompt')
        if attempt==0:
            # Refresh the current editor reference in case React rerendered.
            boxes=driver.find_elements(By.CSS_SELECTOR,'textarea,[contenteditable="true"][role="textbox"],[contenteditable="true"]')
            box=next((e for e in boxes if e.is_displayed() and e.is_enabled()),None)
            if box is None:raise PerError('SUBMISSION_UNCERTAIN','Ô nhập biến mất khi gửi')
    raise PerError('SEND_NOT_CONFIRMED','Prompt còn trong ô nhập; đã thử gửi 2 lần nhưng nút gửi không hoạt động')
