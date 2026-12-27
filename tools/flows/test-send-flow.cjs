// Runs the flow's own expressions against made-up data. Give it the definition.json that the maker wrote.
// Runs the flow's actual expressions against made-up version history.
const assert=require('assert');const A=require(process.argv[2]).properties.definition.actions;
const F={first:a=>typeof a==='string'?a[0]:a?.[0],split:(s,d)=>s.split(d),int:s=>{assert(/^\d+$/.test(s),'int '+s);return +s},if_:(c,a,b)=>c?a:b,empty:x=>x==null||x.length===0,greater:(a,b)=>a>b,lessOrEquals:(a,b)=>a<=b,and:(...a)=>a.every(Boolean),not:a=>!a,equals:(a,b)=>a===b,concat:(...a)=>a.join(''),replace:(s,a,b)=>{assert(typeof s==='string','replace null');return s.split(a).join(b)},decodeUriComponent:decodeURIComponent,join:(a,b)=>a.join(b),length:a=>a.length};
function run(trigger,versions){const out={},sent=[];let item;
 const ctx={...F,triggerBody:()=>trigger,body:n=>{assert(n in out,'no output '+n);return out[n]},outputs:n=>{assert(n in out);return out[n]},item:()=>item};
 const ev=e=>new Function(...Object.keys(ctx),'return '+e.replace(/\bif\(/g,'if_(').replace(/\?\[/g,'?.['))(...Object.values(ctx));
 const t=s=>{if(typeof s!=='string')return s;if(s[0]==='@'&&s[1]!=='{')return ev(s.slice(1));let r='',i=0;while(i<s.length){if(s.startsWith('@{',i)){let d=1,q=false,j=i+2;for(;d;j++){const c=s[j];if(c==="'")q=!q;else if(!q&&c==='{')d++;else if(!q&&c==='}')d--}r+=ev(s.slice(i+2,j-1));i=j}else r+=s[i++]}return r};
 const go=acts=>{const done=new Set();while(done.size<Object.keys(acts).length){const [n,a]=Object.entries(acts).find(([n,a])=>!done.has(n)&&Object.keys(a.runAfter).every(x=>done.has(x)))||assert.fail('bad runAfter');const I=a.inputs;
  if(a.type==='Compose')out[n]=t(I);else if(a.type==='Query')out[n]=t(I.from).filter(x=>(item=x,t(I.where)));else if(a.type==='Select')out[n]=t(I.from).map(x=>(item=x,t(I.select)));
  else if(a.type==='If'){if(a.expression.or.some(c=>{const[k,[l,r]]=Object.entries(c)[0];return F[k](t(l),r)}))go(a.actions)}
  else{const p=Object.fromEntries(Object.entries(I.parameters).map(([k,v])=>[k,t(v)]));if(n==='Get_history'){assert.equal(p.dataset,'https://x.sharepoint.com/sites/SupportHub');assert.equal(p['parameters/uri'],"_api/web/lists/getByTitle('"+process.argv[3]+"')/items(42)/versions?$top=100");out[n]={value:versions}}else sent.push([n,p])}
  done.add(n)}};go(A);return sent}
const T={ID:42,'{Link}':'https://x.sharepoint.com/sites/SupportHub/_layouts/15/listform.aspx?PageType=4',Author:{Email:'alex@x.com'}};
const u={LookupId:7,LookupValue:'Alex'},it={LookupId:9,LookupValue:'Sam <IT>'};
const v=(n,Status,Editor,Updates=null,NotifiedVersion=null)=>({VersionId:n*512,Title:'No picture',Status,Editor,Author:u,Updates,NotifiedVersion});
const v1=v(1,'New',u);let s;
assert.deepEqual(run(T,[v1]),[]);                                             // just reported
assert.deepEqual(run(T,[v(2,'New',u,'hello'),v1]),[]);                        // user's own update
s=run(T,[v(2,'In progress',it),v1]);assert.equal(s[0][1]['emailMessage/To'],'alex@x.com');assert.match(s[0][1]['emailMessage/Body'],/changed to <b>In progress/);assert.deepEqual(JSON.parse(s[1][1]['parameters/body']),{NotifiedVersion:'1024'});
s=run(T,[v(4,'New',u,'reply back'),v(3,'New',it,'a < b\nline two'),v(2,'New',it,'first'),v1]); // IT replies then a quick user reply
assert.equal(s.length,2);assert.match(s[0][1]['emailMessage/Body'],/Sam &lt;IT><\/b><br>a &lt; b<br>line two<br><br>.*first/);assert(!/reply back/.test(s[0][1]['emailMessage/Body']));
assert.deepEqual(run(T,[v(3,'In progress',it,null,'1024'),v(2,'In progress',it,'done'),v1]),[]); // retriggered by its own write: must stop
s=run(T,[v(4,'Resolved',it,'fixed','1024'),v(3,'In progress',it,null,'1024'),v(2,'In progress',it),v1]);assert.equal(s.length,2);assert.match(s[0][1]['emailMessage/Body'],/Resolved.*fixed/);
console.log('flow logic ok',process.argv[3],s[0][1]['emailMessage/Subject']);
