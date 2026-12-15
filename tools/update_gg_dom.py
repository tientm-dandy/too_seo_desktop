"""One-time source migration; retained for change audit."""
from pathlib import Path

p = Path('features/gemini_grok_checker/dom_scripts.py')
s = p.read_text(encoding='utf-8')
start = s.index('# A response is accepted')
end = s.index('CITATION_JS =')
s = s[:start] + '''# Shared text traversal: one canonical stream for counts AND DOM ranges.
# Inline nodes join without invented spaces; block boundaries become whitespace.
TEXT_JS = r"""
const visible = e => {
 if (!e || !e.isConnected || e.closest('[hidden],[aria-hidden="true"]')) return false;
 for(let p=e;p;p=p.parentElement){const s=getComputedStyle(p);
   if(s.display==='none'||s.visibility==='hidden'||s.opacity==='0')return false;}
 return !!e.getClientRects().length;
};
const canonical = s => String(s||'').normalize('NFC').toLowerCase()
 .replace(/ß/g,'ss').replace(/ς/g,'σ').replace(/[\\u200B-\\u200F\\u2060-\\u206F\\uFEFF]/g,'')
 .replace(/\\s+/gu,' ');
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
 const scope=root.closest('model-response,[data-message-author-role="assistant"],.message-row')||root;
 const complete=(cfg.complete||[]).some(s=>[...scope.querySelectorAll(s)].some(visible));
 return {id:window.__ggIds.get(root),text:textStream(root).raw,root,complete};
});
const generating=(cfg.stop||[]).some(s=>[...document.querySelectorAll(s)].some(visible)) ||
 list.some(e=>e.matches('[aria-busy="true"]')||e.querySelector('[aria-busy="true"]'));
const alerts=[...document.querySelectorAll('[role="alert"],[data-testid="error-message"],.error-message')]
 .filter(visible).map(e=>e.innerText||'').join(' ').slice(0,600);
const error=/network|failed|try again|something went wrong|lỗi|thử lại|rate limit|too many/i.test(alerts)?alerts:'';
const composer=(cfg.composer||[]).flatMap(s=>[...document.querySelectorAll(s)]).find(visible);
return {count:items.length,items,generating,error,selector:selectorUsed,url:location.href,
 composerReady:!!composer,composerEmpty:!!composer&&!(composer.value||composer.innerText||'').trim()};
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
   const a=stream.starts[at],b=stream.ends[at+needle.length-1];
   if(a&&b){n++;if(ranges.length<500){const r=document.createRange();
     r.setStart(a.node,a.offset);r.setEnd(b.node,b.offset+1);ranges.push(r);}}
   at+=needle.length;
 }
 counts[keyword]=n;
}
if(draw){
 window.__ggHighlight?.dispose();
 // A popover lives in the unscaled top layer; measured viewport rectangles are
 // never multiplied by document CSS zoom a second time.
 const layer=document.createElement('div');layer.dataset.toolseoGgOverlay='1';
 layer.setAttribute('popover','manual');
 layer.style.cssText='position:fixed;inset:0;margin:0;padding:0;border:0;width:100vw;height:100vh;max-width:none;max-height:none;background:transparent;pointer-events:none;overflow:hidden;';
 document.body.appendChild(layer);layer.showPopover();
 let frame=0;
 const redraw=()=>{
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

''' + s[end:]
p.write_text(s, encoding='utf-8')
