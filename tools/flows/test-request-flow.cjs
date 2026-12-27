// Runs the new requests flow's own expressions against made-up emails. Usage: test-request-flow.cjs definition.json "IT Support" [email.html]
const assert=require('assert'),fs=require('fs');const D=JSON.parse(fs.readFileSync(process.argv[2],'utf8').replace(/YOURDOMAIN/g,'X.com').replace(/YOURMAILBOX/g,'team@x.com')).properties.definition,TEAM=process.argv[3];const TR=D.triggers.When_an_email_arrives;
const str=x=>{assert.equal(typeof x,'string');return x};
const F={first:a=>a[0],last:a=>a[a.length-1],split:(s,d)=>str(s).split(d),if_:(c,a,b)=>{assert.equal(typeof c,'boolean');return c?a:b},and:(...a)=>a.every(x=>{assert.equal(typeof x,'boolean');return x}),not:a=>{assert.equal(typeof a,'boolean');return !a},
 equals:(a,b)=>a===b,contains:(a,b)=>a.includes(b),startsWith:(a,b)=>str(a).toLowerCase().startsWith(b.toLowerCase()),toLower:s=>str(s).toLowerCase(),trim:s=>str(s).trim(),empty:s=>s.length===0,take:(s,n)=>s.slice(0,n),
 replace:(s,a,b)=>str(s).split(a).join(b),concat:(...a)=>a.join(''),coalesce:(...a)=>a.find(x=>x!=null),decodeUriComponent:decodeURIComponent,string:o=>JSON.stringify(o),json:JSON.parse,base64ToBinary:s=>Buffer.from(s,'base64').toString()};
function run(mail,{known=true}={}){const out={},did=[];let item;const get=n=>{assert(n in out,'not run yet: '+n);return out[n]};
 const ctx={...F,triggerOutputs:()=>mail,body:get,outputs:get,items:()=>item};
 const ev=e=>new Function(...Object.keys(ctx),'return '+e.replace(/\bif\(/g,'if_(').replace(/\?\[/g,'?.['))(...Object.values(ctx));
 const t=s=>{if(Array.isArray(s))return s.map(t);if(s&&typeof s=='object')return Object.fromEntries(Object.entries(s).map(([k,v])=>[k,t(v)]));if(typeof s!='string')return s;if(s[0]=='@'&&s[1]!='{')return ev(s.slice(1));let r='',i=0;while(i<s.length){if(s.startsWith('@{',i)){let d=1,q=false,j=i+2;for(;d;j++){const c=s[j];if(c=="'")q=!q;else if(!q&&c=='{')d++;else if(!q&&c=='}')d--}r+=ev(s.slice(i+2,j-1));i=j}else r+=s[i++]}return r};
 if(!t(TR.conditions[0].expression))return 'ignored';
 const chk=e=>{const[k,v]=Object.entries(e)[0];return k=='and'?v.every(chk):k=='not'?!chk(v):F[k](t(v[0]),t(v[1]))};
 const go=acts=>{const state={};const names=Object.keys(acts);while(names.some(n=>!state[n])){const n=names.find(n=>!state[n]&&Object.keys(acts[n].runAfter).every(x=>state[x]));assert(n,'stuck');const a=acts[n];
  if(!Object.entries(a.runAfter).every(([x,s])=>s.includes(state[x]))){state[n]='Skipped';continue}
  state[n]='Succeeded';if(a.type=='Compose')out[n]=t(a.inputs);else if(a.type=='If'){if(chk(a.expression))go(a.actions)}else if(a.type=='Foreach'){for(item of t(a.foreach))go(a.actions)}else{const p=t(a.inputs.parameters);
   if(n=='Html_to_text')out[n]=p.Content.replace(/<br>/g,'\n').replace(/<[^>]*>?/g,'').trim();
   else if(n=='Find_person'){assert.equal(p['parameters/uri'],'_api/web/ensureuser');if(!known){state[n]='Failed';continue}out[n]={Title:'Sam "Sammy" Reid',LoginName:'i:0#.f|membership|'+JSON.parse(p['parameters/body']).logonName}}
   else if(n=='Create_request'){assert.match(p['parameters/uri'],/getByTitle\('.*Requests.*'\)\/items$/);out[n]={Id:43};did.push(['create',JSON.parse(p['parameters/body'])])}
   else if(n=='Make_it_theirs'){assert.match(p['parameters/uri'],/items\(43\)\/ValidateUpdateListItem$/);did.push(['owner',JSON.parse(p['parameters/body'])])}
   else if(n=='Get_list')out[n]={Id:'list-id'};else if(n=='Add_attachment')did.push(['file',p.table,p.itemId,p.displayName,p.body]);else if(n=='Tell_the_person')did.push(['mail',p]);else assert.fail(n)}}};go(D.actions);return did}
const box=D.actions.Team_mailbox.inputs,domain=D.actions.Internal_domains.inputs[0].toLowerCase();
const m=(subject,from='Sam.Reid@'+domain,more={})=>({'body/subject':subject,'body/from':from,'body/body':'<div>The printer says "paper jam" & <br>beeps</div>',...more});
const made=run(m('Printer broken in Room 7',undefined,{'body/attachments':[{name:'photo #1.jpg',contentBytes:'QUJD',isInline:false},{name:'logo.png',contentBytes:'QUJD',isInline:true}]}));
assert.deepEqual(made.map(x=>x[0]).sort(),['create','file','mail','owner']);const of=n=>made.find(x=>x[0]==n);
const person={name:'Sam "Sammy" Reid',email:'sam.reid@'+domain,key:'i:0#.f|membership|sam.reid@'+domain};
assert.deepEqual({...of('create')[1],OnBehalfOf:JSON.parse(of('create')[1].OnBehalfOf)},{Title:'Printer broken in Room 7',Description:'The printer says "paper jam" & \nbeeps',Location:'Sent by email',Category:'Other',Priority:'Normal',OnBehalfOf:person});
assert.deepEqual(JSON.parse(of('owner')[1].formValues[0].FieldValue),[{Key:person.key}]);assert.deepEqual(of('file').slice(1),['list-id',43,'photo _1.jpg','ABC']);
const mail=of('mail')[1];assert.equal(mail['emailMessage/MailboxAddress'],box);assert.equal(mail['emailMessage/To'],person.email);assert(mail['emailMessage/Subject'].startsWith(`[${TEAM}`)&&mail['emailMessage/Subject'].endsWith(' #43] Printer broken in Room 7'));
assert(mail['emailMessage/Body'].includes('--- Reply above this line')&&mail['emailMessage/Body'].includes('"paper jam" &amp; <br>beeps')&&!/\{[a-z ]+\}/.test(mail['emailMessage/Body']));
if(process.argv[4])fs.writeFileSync(process.argv[4],mail['emailMessage/Body']);
assert.equal(run(m('')) [0][1].Title,'Request by email');assert.equal(run(m('x'.repeat(400)))[0][1].Title.length,150);
assert.equal(run(m('FW: Broken window'))[0][0],'create');
for(const from of ['bob@gmail.com','sam@'+domain+'.evil.com','sam@evil-'+domain,'"x@'+domain+'"@evil.com',box])assert.deepEqual(run(m('Printer broken',from)),[],from);
assert.deepEqual(run(m('Printer broken'),{known:false}),[]);
for(const s of ['RE: [IT Support #42] No picture','Re: lunch',`[${TEAM} #42] No picture`,`[${TEAM}] No picture`,'Fw: [Site Team #4] Cold','Automatic reply: Printer','Undeliverable: x','Accepted: Meeting'])assert.equal(run(m(s)),'ignored',s);
for(const f of ['noreply@','No-Reply@','postmaster@'])assert.equal(run(m('Report',f+domain)),'ignored');
console.log('ok new requests flow',TEAM);
