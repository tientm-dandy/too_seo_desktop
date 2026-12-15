const fs=require('fs');
const vm=require('vm');
const script=fs.readFileSync(process.argv[2], 'utf8');
const fixture=JSON.parse(fs.readFileSync(process.argv[3],'utf8'));
const elements=[];
function text(s){return {nodeType:3,nodeValue:s,parentElement:null};}
function el(children, display='block'){
 const x={nodeType:1,childNodes:children,isConnected:true,parentElement:null,display,
  closest(){return null;},matches(){return false;},getClientRects(){return [{width:500,height:50}]}};
 for(const c of children){c.parentElement=x;}return x;
}
const document={createRange(){return {setStart(n,o){this.start=[n,o];},setEnd(n,o){this.end=[n,o];}}}};
const context={document, getComputedStyle(x){return {display:x.display||'inline',visibility:'visible',opacity:'1'}},Intl, console};
vm.createContext(context);
const func=vm.runInContext('(function(){'+script+'})',context);
const out=[];
for(const fixtureCase of fixture){
 const root=el(fixtureCase.children.map(item=>typeof item==='string'?text(item):el([text(item.child)],'inline')));
 const result=func(root,fixtureCase.keywords,false);
 const counts=JSON.parse(JSON.stringify(result.counts));
 const expected=fixtureCase.expected;
 const fine=JSON.stringify(counts)===JSON.stringify(expected);
 out.push({test:fixtureCase.name,counts,expected,ok:fine});
 if(!fine){console.error('FAILED '+fixtureCase.name, counts, expected);process.exitCode=1;}
}
console.log(JSON.stringify(out,null,2));
