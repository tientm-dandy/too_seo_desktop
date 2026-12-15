"""Conservative Gemini/Grok DOM locators. No uncertain answer => no 'absent' status."""

PROVIDERS = {
    "gemini": {
        "url": "https://gemini.google.com/app",
        "composer": [
            "div.ql-editor[contenteditable='true']",
            "div[role='textbox'][contenteditable='true']",
            "[contenteditable='true'][aria-label*='prompt']",
            "[contenteditable='true'][aria-label*='Nhập']",
            "[contenteditable='true'][data-placeholder]",
            "rich-textarea [contenteditable='true']",
        ],
        "answer": [
            "model-response message-content",
            "model-response .model-response-text",
            "model-response",
            "[data-test-id='model-response']",
        ],
        "stop": ["button[aria-label*='Stop']", "button[aria-label*='Dừng']", "button[aria-label*='stop']"],
        "send": ["button[aria-label*='Send']", "button[aria-label*='Gửi']", "button[data-test-id*='send']"],
    },
    "grok": {
        "url": "https://grok.com/",
        "composer": [
            "div.tiptap[contenteditable='true']",
            "div[role='textbox'][contenteditable='true']",
            "textarea[placeholder]",
            "[contenteditable='true'][data-placeholder]",
            "[contenteditable='true']",
        ],
        "answer": [
            "[data-message-author-role='assistant']",
            "[data-testid='assistant-message']",
            "[data-role='assistant']",
            "[data-testid='message-bubble'][data-role='assistant']",
            "article[data-author='assistant']",
            ".message-row:has(.action-buttons) .response-content-markdown",
        ],
        "stop": ["button[aria-label*='Stop']", "button[aria-label*='Dừng']"],
        "send": ["button[aria-label*='Send']", "button[aria-label*='Gửi']", "button[type='submit']"],
    },
}

for _name, _config in PROVIDERS.items():
    _config['prompt'] = (['user-query', '[data-test-id="user-query"]'] if _name == 'gemini' else
                         ['[data-message-author-role="user"]', '[data-role="user"]', '.message-row .user-message'])
    _config['complete'] = (['button[data-test-id="copy-button"]', 'button[aria-label*="Copy"]',
                            'button[aria-label*="Sao chép"]', 'message-actions'] if _name == 'gemini' else
                           ['button[aria-label*="Copy"]', 'button[aria-label*="Sao chép"]', '.action-buttons'])

# Shared text traversal: one canonical stream for counts AND DOM ranges.
# Inline nodes join without invented spaces; block boundaries become whitespace.
TEXT_JS = r"""
const visible = e => {
 if (!e || !e.isConnected || e.closest('[hidden],[aria-hidden="true"]')) return false;
 for(let p=e;p;p=p.parentElement){const s=getComputedStyle(p);
   if(s.display==='none'||s.visibility==='hidden'||s.opacity==='0')return false;}
 return !!e.getClientRects().length;
};
// Do NOT fold case: MB and mb are two different user-entered keywords.
// Accent variants are normalized to NFC, but their case is preserved.
const canonical = s => String(s||'').normalize('NFC')
 .replace(/[\u200B-\u200F\u2060-\u206F\uFEFF]/g,'')
 .replace(/\s+/gu,' ');
// Unicode word boundaries (including combining marks). ASCII \b is insufficient:
// it allows Vietnamese word fragments and substring matches inside brand names.
const wordCodePoint = /[\p{L}\p{N}\p{M}_]/u;
function prevCodePoint(s,pos){
 if(pos<=0)return '';
 let i=pos-1, c=s.charCodeAt(i);
 if(c>=0xDC00&&c<=0xDFFF&&i>0)i--;
 return String.fromCodePoint(s.codePointAt(i));
}
function nextCodePoint(s,pos){return pos>=s.length?'':String.fromCodePoint(s.codePointAt(pos));}
function wholeKeywordAt(s,start,len){
 return !wordCodePoint.test(prevCodePoint(s,start)) &&
        !wordCodePoint.test(nextCodePoint(s,start+len));
}
function textStream(root) {
 let raw='', points=[];
 const excluded='button,nav,aside,textarea,input,script,style,[contenteditable="true"],'+
  '[data-message-author-role="user"],[data-role="user"],user-query,[data-toolseo-gg-overlay]';
 const append=(s,node=null)=>{for(let i=0;i<s.length;i++){raw+=s[i];points.push(node?{node,offset:i}:null);}};
 function visit(el){
   if(el.nodeType===3){append(el.nodeValue||'',el);return;}
   if(el.nodeType!==1||!visible(el)||el.matches(excluded))return;
   const block=/^(block|list-item|table-row|flex|grid)$/.test(getComputedStyle(el).display);
   if(block||el.tagName==='BR')append(' ');
   for(const child of el.childNodes)visit(child);
   if(block)append(' ');
 }
 visit(root);
 let text='', starts=[], ends=[];
 const segments=new Intl.Segmenter('vi',{granularity:'grapheme'}).segment(raw);
 for(const part of segments){
   const value=canonical(part.segment);
   for(const ch of value){
     const a=points[part.index],b=points[part.index+part.segment.length-1];
     if(ch===' '&&text.endsWith(' ')){ends[ends.length-1]=b;continue;}
     for(let j=0;j<ch.length;j++){text+=ch[j];starts.push(a);ends.push(b);}
   }
 }
 return {text,raw:raw.trim(),starts,ends};
}
"""

SNAPSHOT_JS = TEXT_JS + r"""
const provider=arguments[0],selectors=arguments[1],cfg=arguments[2]||{};
let list=[],selectorUsed='';
for(const selector of selectors){
 const candidates=[...document.querySelectorAll(selector)].filter(visible);
 list=candidates.filter(e=>!candidates.some(p=>p!==e&&p.contains(e)));
 if(list.length){selectorUsed=selector;break;}
}
window.__ggIds ||= new WeakMap();window.__ggNext ||= 1;
const items=list.map(root=>{
 if(!window.__ggIds.has(root))window.__ggIds.set(root,String(window.__ggNext++));
 const scope=root.closest('model-response,[data-message-author-role="assistant"],[data-testid="assistant-message"],[data-role="assistant"],article[data-author="assistant"],.message-row')||root;
 // Grok hides its action toolbar with opacity until hovered. Its mounted,
 // enabled Copy action is still a completion signal; answer text must also settle.
 const mountedAction=e=>e.isConnected&&!e.disabled&&!e.closest('[hidden],[aria-hidden="true"]')&&
   e.getClientRects().length&&getComputedStyle(e).display!=='none'&&getComputedStyle(e).visibility!=='hidden';
 const complete=(cfg.complete||[]).some(s=>[...scope.querySelectorAll(s)].some(mountedAction)) ||
   [...scope.querySelectorAll('button')].some(e=>mountedAction(e)&&
     /^(copy|copy response|copy text|sao chép|sao chép câu trả lời)$/i.test((e.getAttribute('aria-label')||e.getAttribute('title')||e.getAttribute('data-tooltip-content')||'').trim()));
 return {id:window.__ggIds.get(root),text:textStream(root).raw,root,complete};
});
const generating=(cfg.stop||[]).some(s=>[...document.querySelectorAll(s)].some(visible)) ||
 list.some(e=>e.matches('[aria-busy="true"]')||e.querySelector('[aria-busy="true"]'));
const alerts=[...document.querySelectorAll('[role="alert"],[data-testid="error-message"],.error-message')]
 .filter(visible).map(e=>e.innerText||'').join(' ').slice(0,600);
const error=/network|failed|try again|something went wrong|lỗi|thử lại|rate limit|too many/i.test(alerts)?alerts:'';
// Quota warnings must be outside assistant answers, prompts and side navigation.
// Never scan the whole body: a normal AI answer may discuss 'rate limits'.
const quotaPattern=/(?:you[’']?(?:ve| have)?\s+(?:reached|hit|exceeded)\s+(?:your |the |a )?(?:(?:daily|message|usage|request|rate|chat|free|model|current)\s+)*(?:limit|quota)|(?:daily |message |usage |request |rate )?limit\s+(?:reached|exceeded)|too many requests|rate limit exceeded|quota exceeded|maximum number of (?:messages|queries|requests)|đã (?:đạt|hết|vượt) giới hạn|hết lượt (?:sử dụng|nhắn tin|truy cập)|vượt quá giới hạn|quá nhiều yêu cầu|(?:bạn )?đã sử dụng hết (?:số )?lượt|you[’']?ve used all your (?:free )?messages)/i;
const quotaNodes=[...document.querySelectorAll('[role="alert"],[role="dialog"],[role="status"],'
 +'[data-testid*="error"],[data-test-id*="limit"],[class*="toast"],[class*="banner"],'
 +'[class*="error"],[class*="limit"],p,span,button')];
const excludedQuota='model-response,[data-test-id="model-response"],'+
 '[data-message-author-role="assistant"],[data-testid="assistant-message"],'+
 '[data-role="assistant"],.response-content-markdown,[data-message-author-role="user"],'+
 '[data-testid*="user-message"],user-query,[contenteditable="true"],'+
 '[role="textbox"],nav,aside,[role="navigation"]';
const quota=quotaNodes.filter(e=>visible(e)&&!e.closest(excludedQuota))
 .map(e=>(e.innerText||'').trim()).filter(t=>t&&t.length<500&&quotaPattern.test(t))[0]||'';
const composer=(cfg.composer||[]).flatMap(s=>[...document.querySelectorAll(s)]).find(e=>visible(e)&&!e.disabled&&!e.readOnly&&e.getAttribute('aria-disabled')!=='true');
const latestRoot=items.at(-1)?.root;
const latestScope=latestRoot?.closest('model-response,[data-message-author-role="assistant"],[data-role="assistant"],.message-row')||latestRoot;
const busy=!!latestScope&&(latestScope.matches('[aria-busy="true"]')||!!latestScope.querySelector('[aria-busy="true"]'));
const toolActive=!!latestScope&&[...latestScope.querySelectorAll('[data-state="running"],[data-state="loading"],[data-status="running"],[data-testid*="tool"] [role="progressbar"],.tool-call[aria-busy="true"]')].some(visible);
return {count:items.length,items,generating,error,quota,selector:selectorUsed,url:location.href,
 busy,toolActive,composerReady:!!composer,composerEmpty:composer?!(composer.value||composer.innerText||'').trim():null};
"""

HAS_STOP_JS = r"""
return arguments[0].some(s=>[...document.querySelectorAll(s)].some(e=>e.getClientRects().length&&!e.disabled));
"""

HIGHLIGHT_JS = TEXT_JS + r"""
const root=arguments[0],keywords=arguments[1]||[],draw=arguments[2]!==false;
if(!root||!visible(root))return {valid:false,count:0,counts:{}};
const stream=textStream(root),ranges=[],counts={};
for(const keyword of keywords){
 const needle=canonical(keyword).trim();let n=0,at=0;
 if(needle)while((at=stream.text.indexOf(needle,at))>=0){
   const validBoundary=wholeKeywordAt(stream.text,at,needle.length);
   const a=stream.starts[at],b=stream.ends[at+needle.length-1];
   if(validBoundary&&a&&b){n++;if(ranges.length<500){const r=document.createRange();
     r.setStart(a.node,a.offset);r.setEnd(b.node,b.offset+1);ranges.push(r);}}
   at+=needle.length;
 }
 counts[keyword]=n;
}
if(draw){
 window.__ggHighlight?.dispose();
 // Top-layer hit testing avoids stacking contexts. CSS zoom is still inherited:
 // compensate the ancestor scale before applying viewport Range rectangles.
 const layer=document.createElement('div');layer.dataset.toolseoGgOverlay='1';
 layer.setAttribute('popover','manual');
 layer.style.cssText='position:fixed;inset:0;margin:0;padding:0;border:0;width:100vw;height:100vh;max-width:none;max-height:none;background:transparent;pointer-events:none;overflow:hidden;';
 document.body.appendChild(layer);layer.showPopover();
 let frame=0;
 const redraw=()=>{
   let ancestorZoom=1;
   for(let p=layer.parentElement;p;p=p.parentElement)ancestorZoom*=parseFloat(getComputedStyle(p).zoom)||1;
   layer.style.zoom=String(1/ancestorZoom);
   layer.replaceChildren();
   for(const range of ranges)for(const r of range.getClientRects()){
     if(r.width<1||r.height<1||r.bottom<0||r.top>innerHeight)continue;
     const box=document.createElement('div');
     box.style.cssText=`position:fixed;left:${r.left-2}px;top:${r.top-2}px;width:${r.width+4}px;height:${r.height+4}px;border:2px solid #f52236;border-radius:3px;box-sizing:border-box;pointer-events:none;`;
     layer.appendChild(box);
   }
 };
 const schedule=()=>{cancelAnimationFrame(frame);frame=requestAnimationFrame(redraw);};
 document.addEventListener('scroll',schedule,true);window.addEventListener('resize',schedule);
 const resize=new ResizeObserver(schedule);resize.observe(root);
 window.__ggHighlight={root,ranges,layer,redraw,dispose:()=>{
   cancelAnimationFrame(frame);resize.disconnect();document.removeEventListener('scroll',schedule,true);
   window.removeEventListener('resize',schedule);layer.remove();delete window.__ggHighlight;
 }};
 redraw();
}
return {valid:true,count:Object.values(counts).reduce((a,b)=>a+b,0),counts,text:stream.raw};
"""

CITATION_JS = r"""
const root=arguments[0]; if (!root) return {urls:[], mayHaveSources:false};
const seen=new Set(), out=[];
const allowed=u=>{
 try { const url=new URL(u,location.href);
   if (!['http:','https:'].includes(url.protocol)) return null;
   if (['grok.com','gemini.google.com','chatgpt.com'].includes(url.hostname)) return null;
   return url.href;
 } catch(e) { return null; }
};
for (const a of root.querySelectorAll('a[href]')) {
 const url=allowed(a.getAttribute('href')); if(url && !seen.has(url)){seen.add(url);out.push(url);}
}
const sourceHint=/sources|references|nguồn|trích dẫn|tham khảo|\\+[0-9]+/i;
const mayHaveSources=Array.from(root.querySelectorAll('button,[role=button]'))
  .some(e=>sourceHint.test([e.innerText,e.getAttribute('aria-label'),e.title].filter(Boolean).join(' ')));
return {urls:out.slice(0,80),mayHaveSources};
"""


FIND_PROMPT_JS = r"""
const root=arguments[0],selectors=arguments[1],expected=arguments[2];
const norm=s=>String(s||'').normalize('NFC').replace(/[\u200B-\u200F\u2060-\u206F\uFEFF]/g,'').replace(/\s+/gu,' ').trim();
const wanted=norm(expected);
if(!root?.isConnected||!wanted)return null;
const excluded='nav,aside,[role="navigation"],textarea,input,[contenteditable="true"],button,'+
 'model-response,[data-message-author-role="assistant"],[data-role="assistant"],[data-testid="assistant-message"]';
const eligible=e=>e.isConnected&&e.getClientRects().length&&!e.closest(excluded)&&
 !root.contains(e)&&!e.contains(root)&&!!(e.compareDocumentPosition(root)&Node.DOCUMENT_POSITION_FOLLOWING);
const matches=e=>eligible(e)&&norm(e.innerText||e.textContent)===wanted;
const choose=items=>{
 const unique=[...new Set(items)].filter(matches);
 const leaves=unique.filter(e=>!unique.some(other=>other!==e&&e.contains(other)));
 leaves.sort((a,b)=>a.compareDocumentPosition(b)&Node.DOCUMENT_POSITION_FOLLOWING?-1:1);
 return leaves.at(-1)||null;
};
const known=choose(selectors.flatMap(s=>[...document.querySelectorAll(s)]));
if(known)return known;
// Exact prompt text also handles provider markup without stable role attributes.
return choose([...document.querySelectorAll('user-query,[data-testid="user-message"],article,p,div,span')]);
"""
