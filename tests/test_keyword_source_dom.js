'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const py = fs.readFileSync('engine/source_links.py','utf8');
const code = py.split('SOURCE_DOM_SCRIPT = r"""')[1].split('"""')[0];
const NODE = {DOCUMENT_POSITION_FOLLOWING:4};
global.Node = NODE;
global.getComputedStyle = () => ({display:'block',visibility:'visible',opacity:'1'});
class Element {
  constructor(tag, attrs={}, text='') {
    this.tagName=tag.toUpperCase(); this.attrs=attrs; this.text=text;
    this.parent=null; this.children=[]; this.order=++Element.nextOrder;
  }
  append(...nodes) { for(const n of nodes){n.parent=this; this.children.push(n)} return this; }
  get textContent(){return this.text || this.children.map(c=>c.textContent).join(' ')}
  get innerText(){return this.textContent}
  get href(){return this.attrs.href || ''}
  getAttribute(a){return this.attrs[a]||null}
  hasAttribute(a){return Object.hasOwn(this.attrs,a)}
  compareDocumentPosition(e){return this.order<e.order?4:0}
  getBoundingClientRect(){return {width:300,height:20}}
  closest(selector){let p=this;while(p){if(matches(p,selector))return p;p=p.parent}return null}
  querySelector(selector){return this.querySelectorAll(selector)[0] || null}
  querySelectorAll(selector){const out=[];const visit=p=>{for(const ch of p.children){if(matches(ch,selector))out.push(ch);visit(ch)}};visit(this);return out}
  click(){if(this.onClick)this.onClick()}
}
Element.nextOrder=0;
function matches(el, selector){
 return selector.split(',').some(raw=>{
  const s=raw.trim(); if(s==='*')return true;
  if(s==='button')return el.tagName==='BUTTON';
  if(s==='article[data-testid^="conversation-turn-"]')return el.tagName==='ARTICLE' && String(el.getAttribute('data-testid')||'').startsWith('conversation-turn-');
  if(s==='[data-message-author-role="user"]')return el.getAttribute('data-message-author-role')==='user';
  if(s==='[data-message-author-role="assistant"]')return el.getAttribute('data-message-author-role')==='assistant';
  if(s==='[data-turn="user"]')return el.getAttribute('data-turn')==='user';
  if(s==='[data-turn="assistant"]')return el.getAttribute('data-turn')==='assistant';
  if(s==='[data-turn]')return el.hasAttribute('data-turn');
  if(s==='[data-assistant-sources-payload]')return el.hasAttribute('data-assistant-sources-payload');
  if(s==='[role="button"]')return el.getAttribute('role')==='button';
  if(s==='[role="dialog"]')return el.getAttribute('role')==='dialog';
  if(s==='[role="menu"]')return el.getAttribute('role')==='menu';
  if(s==='[role="tooltip"]')return el.getAttribute('role')==='tooltip';
  if(s==='[data-radix-popper-content-wrapper]')return el.hasAttribute('data-radix-popper-content-wrapper');
  if(s==='[data-radix-portal]')return el.hasAttribute('data-radix-portal');
  if(s==='[data-state="open"][data-side]')return el.getAttribute('data-state')==='open'&&el.hasAttribute('data-side');
  if(s==='[data-testid*="sources"]')return String(el.getAttribute('data-testid')||'').includes('sources');
  if(s==='[data-testid*="citation"]')return String(el.getAttribute('data-testid')||'').includes('citation');
  if(s==='nav'||s==='aside'||s==='header'||s==='footer')return el.tagName===s.toUpperCase();
  if(s==='[hidden]')return el.hasAttribute('hidden');
  if(s==='[aria-hidden="true"]')return el.getAttribute('aria-hidden')==='true';
  return false;
 });
}
const body = new Element('body');const main=new Element('main');body.append(main);
const article=(id,role,text)=>{let a=new Element('article',{'data-testid':`conversation-turn-${id}`});a.append(new Element('div',{'data-message-author-role':role},text));main.append(a);return a};
article(0,'user','Prompt trước');
const previous=article(1,'assistant','');previous.children[0].append(new Element('a',{href:'https://old.example.com/wrong'},'Old'));
article(2,'user','Tổng hợp các nguồn AI');
const latest=article(3,'assistant','');
const payload=new Element('span',{'data-assistant-sources-payload':'[{"url":"https://fpt.ai/vi/bai-viet/ai"}]'});
const sources=new Element('button',{'aria-label':'Sources'},'Sources');
sources.onClick=()=>{let portal=new Element('div',{'role':'dialog'});portal.append(new Element('a',{href:'https://fpt.ai/vi/bai-viet/citation'},'Citation'));body.append(portal)};
latest.children[0].append(payload,sources);
global.document={body,querySelector:(s)=>s==='main'?main:null};
const run = Function('return function(){'+code+'}')();
const first=run('collect','Tổng hợp các nguồn AI',0);
assert.equal(first.promptFound,true);
assert.equal(first.answerFound,true);
assert.equal(first.payloads,1);
assert.deepEqual(first.urls,['https://fpt.ai/vi/bai-viet/ai']);
assert(!first.urls.some(x=>x.includes('old.example.com')));
assert.equal(first.buttons,1);
assert.equal(run('click','Tổng hợp các nguồn AI',0),true);
const overlay=run('overlay','Tổng hợp các nguồn AI',0);
assert.deepEqual(overlay.urls,['https://fpt.ai/vi/bai-viet/citation']);
console.log('PASS: current assistant only, citation payload, Sources popup, no old links');
