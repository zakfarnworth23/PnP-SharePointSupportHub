// Runs the flow's own expressions against made-up data. Give it the definition.json that the maker wrote.
const assert=require('assert');const D=require(process.argv[2]).properties.definition;const TR=D.triggers.When_an_email_arrives;
const F={first:a=>a[0],last:a=>a[a.length-1],split:(s,d)=>s.split(d),int:s=>{assert(/^\d+$/.test(s));return +s},isInt:s=>/^-?\d+$/.test(s),if_:(c,a,b)=>c?a:b,and:(...a)=>a.every(Boolean),not:a=>!a,equals:(a,b)=>a===b,concat:(...a)=>a.join(''),contains:(a,b)=>{assert(typeof a=='string'&&typeof b=='string');return a.includes(b)},startsWith:(a,b)=>a.toLowerCase().startsWith(b.toLowerCase()),toLower:s=>s.toLowerCase(),coalesce:(...a)=>a.find(x=>x!=null),decodeUriComponent:decodeURIComponent,add:(a,b)=>a+b,mul:(a,b)=>a*b,string:o=>JSON.stringify(o)};
function run(mail,item){const out={},sent=[];const ctx={...F,triggerOutputs:()=>mail,body:n=>{assert(n in out,n);return out[n]},outputs:n=>{assert(n in out,n);return out[n]}};
const ev=e=>new Function(...Object.keys(ctx),'return '+e.replace(/\bif\(/g,'if_(').replace(/\?\[/g,'?.['))(...Object.values(ctx));
const t=s=>{if(s&&typeof s=='object')return Object.fromEntries(Object.entries(s).map(([k,v])=>[k,t(v)]));if(typeof s!='string')return s;if(s[0]=='@'&&s[1]!='{')return ev(s.slice(1));let r='',i=0;while(i<s.length){if(s.startsWith('@{',i)){let d=1,q=false,j=i+2;for(;d;j++){const c=s[j];if(c=="'")q=!q;else if(!q&&c=='{')d++;else if(!q&&c=='}')d--}r+=ev(s.slice(i+2,j-1));i=j}else r+=s[i++]}return r};
if(!t(TR.conditions[0].expression))return 'ignored';
const chk=e=>{const[k,v]=Object.entries(e)[0];return k=='and'?v.every(chk):F[k](t(v[0]),t(v[1]))};
const go=acts=>{const done=new Set();while(done.size<Object.keys(acts).length){const[n,a]=Object.entries(acts).find(([n,a])=>!done.has(n)&&Object.keys(a.runAfter).every(x=>done.has(x)));
 if(a.type=='Compose')out[n]=t(a.inputs);else if(a.type=='If'){if(chk(a.expression))go(a.actions)}else{const p=t(a.inputs.parameters);if(n=='Get_request'){assert.match(p['parameters/uri'],/items\(42\)\?/);out[n]=item}else if(n=='Html_to_text')out[n]=p.Content.replace(/<br>/g,'\n').replace(/<[^>]*>?/g,'').trim();else sent.push(JSON.parse(p['parameters/body']))}done.add(n)}};go(D.actions);return sent}
const item={Title:'No picture on the projector',Status:'Waiting for reply',OData__UIVersionString:'5.0',Author:{Title:'Sam Reid',EMail:'Sam.Reid@x.com'}};
const m=(subject,from='sam.reid@x.com',body='<div>Yes, &quot;ok&quot;<br>Sam</div><div id="appendonsend"></div>From: Priya')=>({'body/subject':subject,'body/from':from,'body/body':body});
assert.deepEqual(run(m('RE: [IT Support #42] No picture on the projector'),item),[{Updates:'[Email from Sam Reid <sam.reid@x.com>]\nYes, &quot;ok&quot;\nSam',NewReply:'Yes',Status:'In progress',NotifiedVersion:'3072'}]);
let r=run(m('Fw: [IT Support #42] No picture on the projector','priya@x.com'),item);assert.equal(r[0].NewReply,'');assert.equal(r[0].Status,'Waiting for reply');assert.match(r[0].Updates,/^\[Email from priya@x.com </);
assert.equal(run(m('[IT Support #42] No picture on the projector - Room 7'),item),'ignored');       // the app's own email
assert.equal(run(m('Automatic reply: [IT Support #42] No picture on the projector'),item),'ignored');
assert.equal(run(m('Lunch?'),item),'ignored');
assert.deepEqual(run(m('RE: [Site Team #42] Radiator cold'),item),[]);                               // another list's request
assert.deepEqual(run(m('RE: [IT Support #42] No picture on the projector','sam.reid@evil.com'),item),[]);
assert.deepEqual(run(m('RE: order #abc] thing'),item),[]);
assert.deepEqual(run(m('RE: [IT Support #42] No picture on the projector #7',undefined,undefined),{...item,Title:'No picture on the projector #7'}).length,1);
console.log('ok replies flow',process.argv[2]);
