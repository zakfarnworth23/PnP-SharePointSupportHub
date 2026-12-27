// Runs the email flow's own expressions against made-up threads and a made-up list. Usage: test-email-flow.cjs definition.json "IT Support" ["Site name"]
const assert=require('assert'),fs=require('fs');const [,,file,TEAM,PLACE='',OTHER='']=process.argv;
const D=JSON.parse(fs.readFileSync(file,'utf8').replace(/YOURDOMAIN/g,'X.com').replace(/YOURMAILBOX/g,'team@x.com')).properties.definition;const TR=D.triggers.When_an_email_arrives;
const box=D.actions.Team_mailbox.inputs,domain=D.actions.Internal_domains.inputs[0].toLowerCase(),TAG=`[${TEAM}${PLACE&&' '+PLACE}`;
const str=x=>{assert.equal(typeof x,'string',JSON.stringify(x));return x},bool=x=>{assert.equal(typeof x,'boolean');return x};
const F={first:a=>a==null?null:a[0]??null,last:a=>a[a.length-1],split:(s,d)=>str(s).split(d),join:(a,d)=>a.join(d),union:(a,b)=>[...new Set([...a,...b])],if_:(c,a,b)=>bool(c)?a:b,and:(...a)=>a.every(bool),or:(...a)=>a.some(bool),not:a=>!bool(a),equals:(a,b)=>a===b,
 contains:(a,b)=>{assert(a!=null&&b!=null);return a.includes(b)},startsWith:(a,b)=>str(a).toLowerCase().startsWith(b.toLowerCase()),toLower:s=>str(s).toLowerCase(),trim:s=>str(s).trim(),empty:s=>s.length===0,take:(s,n)=>s.slice(0,n),isInt:s=>/^-?\d+$/.test(s),int:s=>+s,add:(a,b)=>a+b,mul:(a,b)=>a*b,
 replace:(s,a,b)=>str(s).split(a).join(b),concat:(...a)=>a.map(x=>x??'').join(''),coalesce:(...a)=>a.find(x=>x!=null)??null,decodeUriComponent:decodeURIComponent,encodeUriComponent:encodeURIComponent,string:o=>typeof o=='string'?o:JSON.stringify(o)??'',json:JSON.parse,base64ToBinary:s=>Buffer.from(s,'base64').toString(),utcNow:()=>'now',formatDateTime:()=>'20261227-101500'};
let list=[],sent=[],files=[];const accounts={sam:'Sam "Sammy" Reid',alex:'Alex Morgan',jo:'Jo Ellis',priya:'Priya Shah',scanner:null};const staff=['priya'];const at=n=>`${n}@${domain}`,login=n=>'i:0#.f|membership|'+at(n);
function run(mail){const out={};let item,current;const get=n=>{assert(n in out,'not run yet: '+n);return out[n]};
 const ctx={...F,triggerOutputs:()=>mail,body:get,outputs:get,items:()=>item,item:()=>current,false:false};delete ctx.false;
 const ev=e=>{const v=new Function(...Object.keys(ctx),'return '+e.replace(/\bif\(/g,'if_(').replace(/\?\[/g,'?.['))(...Object.values(ctx));return v===undefined?null:v};
 const t=s=>{if(Array.isArray(s))return s.map(t);if(s&&typeof s=='object')return Object.fromEntries(Object.entries(s).map(([k,v])=>[k,t(v)]));if(typeof s!='string')return s;if(s[0]=='@'&&s[1]!='{')return ev(s.slice(1));let r='',i=0;while(i<s.length){if(s.startsWith('@{',i)){let d=1,q=false,j=i+2;for(;d;j++){const c=s[j];if(c=="'")q=!q;else if(!q&&c=='{')d++;else if(!q&&c=='}')d--}r+=ev(s.slice(i+2,j-1))??'';i=j}else r+=s[i++]}return r};
 if(!t(TR.conditions[0].expression))return 'ignored';
 const chk=e=>{const[k,v]=Object.entries(e)[0];return k=='and'?v.every(chk):k=='or'?v.some(chk):k=='not'?!chk(v):F[k](t(v[0]),t(v[1]))};let failed=false;
 const go=acts=>{const state={},names=Object.keys(acts);while(names.some(n=>!state[n])){const n=names.find(n=>!state[n]&&Object.keys(acts[n].runAfter).every(x=>state[x]));assert(n,'stuck');const a=acts[n];
  if(!Object.entries(a.runAfter).every(([x,s])=>s.includes(state[x]))){state[n]='Skipped';continue}state[n]='Succeeded';
  if(a.type=='Compose')out[n]=t(a.inputs);else if(a.type=='If')go(chk(a.expression)?a.actions:a.else.actions);else if(a.type=='Foreach'){for(item of t(a.foreach))go(a.actions)}
  else if(a.type=='Query'){out[n]=t(a.inputs.from).filter(x=>{current=x;return bool(t(a.inputs.where))})}
  else{const p=t(a.inputs.parameters),u=p['parameters/uri']||'',body=p['parameters/body']&&JSON.parse(p['parameters/body']);
   if(/_text$/.test(n))out[n]=p.Content.replace(/<br>/g,'\n').replace(/<[^>]*>?/g,'').trim();
   else if(u=='_api/web/ensureuser'){const who=Object.keys(accounts).find(k=>at(k)==body.logonName);if(!who||!accounts[who]){state[n]='Failed';out[n]={error:'no'};failed=true;continue}out[n]={Title:accounts[who],LoginName:login(who)}}
   else if(u.includes('/sitegroups/')){assert(u.includes(`getByName('${TEAM} Staff`));out[n]={value:staff.map(x=>({Email:'',LoginName:login(x)}))}}
   else if(u.endsWith('?$select=Id'))out[n]={Id:'list-id'};
   else if(u.includes('$filter=')){const f=/\$filter=(\w+) eq '?([^']*)'?$/.exec(u);assert(f,u);out[n]={value:list.filter(x=>String(x[f[1]]??'')===decodeURIComponent(f[2])).slice(-1)}}
   else if(u.endsWith('/items')){const x={Id:43+list.length,Status:'New',OData__UIVersionString:'1.0',Updates:[],Author:{Title:'Flow',EMail:at('flow'),Name:login('flow')},...body};list.push(x);out[n]={Id:x.Id}}
   else if(u.endsWith('ValidateUpdateListItem')){const x=list.find(x=>u.includes(`items(${x.Id})`));const k=JSON.parse(body.formValues[0].FieldValue)[0].Key;const who=Object.keys(accounts).find(a=>login(a)==k);x.Author={Title:accounts[who],EMail:x.blankEmail?null:at(who)[0].toUpperCase()+at(who).slice(1),Name:k};x.OnBehalfOf=null}
   else if(p['parameters/headers']?.['X-HTTP-Method']=='MERGE'){const x=list.find(x=>u.endsWith(`items(${x.Id})`));assert(x);x.Updates.push(body.Updates);Object.assign(x,{...body,Updates:x.Updates})}
   else if(p.displayName)files.push([p.table,+p.itemId,p.displayName,p.body]);else if(p['emailMessage/To'])sent.push(p);else assert.fail(n)}}};go(D.actions);return failed?'failed':'done'}
const mail=(from,subject,{to=box,cc='',conv='conv+1/=',text='Hello',files}={})=>({'body/from':from.includes('@')?from:at(from),'body/subject':subject,'body/toRecipients':to,'body/ccRecipients':cc,'body/conversationId':conv,'body/body':`<div>${text}</div>`,'body/attachments':files});
const people=x=>x.Cc.split(';').filter(Boolean).sort();
const takesNew=D.actions.New_emails_become_requests.inputs=='Yes';
if(!takesNew){run(mail('sam','Printer broken'));assert.equal(list.length,0)}
else{
 // Sam emails the team, with Alex and people outside copied in.
 run(mail('Sam','Printer broken',{cc:`Alex@${domain}; bob@gmail.com;${box.toUpperCase()}`,text:'It says "jam" &<br>beeps',files:[{name:'a#1.jpg',contentBytes:'QUJD',isInline:false},{name:'logo.png',contentBytes:'QUJD',isInline:true}]}));
 assert.equal(list.length,1);const one=list[0];assert.equal(one.Title,'Printer broken');assert.equal(one.Description,'It says "jam" &\nbeeps');assert.equal(one.Author.Title,accounts.sam);assert.deepEqual(people(one),[at('alex')]);assert.deepEqual(files,[['list-id',43,'a_1.jpg','ABC']]);
 assert.equal(sent[0]['emailMessage/To'],at('sam'));assert.equal(sent[0]['emailMessage/Cc'],at('alex'));assert.equal(sent[0]['emailMessage/MailboxAddress'],box);assert(sent[0]['emailMessage/Subject'].startsWith(TAG.split(' #')[0])&&sent[0]['emailMessage/Subject'].endsWith(' #43] Printer broken'));assert(!/\{[a-z ]+\}/.test(sent[0]['emailMessage/Body']));
 // Alex uses Reply All on the first email, which has no number, and copies in Jo.
 one.Status='Waiting for reply';run(mail('alex','RE: Printer broken',{to:`${box};${at('sam')}`,cc:at('jo'),text:'Mine too<div id="appendonsend"></div>From: Sam',files:[{name:'b.png',contentBytes:'QUJD'}]}));
 assert.equal(list.length,1);assert.equal(one.Updates[0],`[Email from Alex Morgan <${at('alex')}>]\nMine too`);assert.equal(one.NewReply,'Yes');assert.equal(one.Status,'In progress');assert.deepEqual(people(one),[at('alex'),at('jo')]);assert.deepEqual(files[1],['list-id',43,'20261227-101500 b.png','ABC']);
 // Sam answers the confirmation, in a different thread, with the number.
 run(mail('sam',`RE: ${TAG} #43] Printer broken`,{conv:'conv2'}));assert(one.Updates[1].startsWith('[Email from Sam "Sammy" Reid <'));assert.deepEqual(people(one),[at('alex'),at('jo')]);
 // Staff answering from Outlook aren't copied in, and it isn't marked as a new reply.
 run(mail('priya','RE: Printer broken',{to:`${at('sam')};${box}`}));assert(one.Updates[2].startsWith('[Email from Priya Shah'));assert.equal(one.NewReply,'');assert(!people(one).includes(at('priya')));
 // Things that must not get in.
 const before=JSON.stringify(list);for(const x of [mail('bob@gmail.com','RE: Printer broken'),mail('bob@gmail.com','New thing',{conv:'z'}),mail('sam@evil-'+domain,'x',{conv:'z'}),mail(box,'x',{conv:'z'}),mail('sam','RE: lunch',{conv:'z'}),mail('sam',`RE: ${TAG} #43] Something else`,{conv:'z'}),mail('sam',`RE: ${TAG} #999] Printer broken`,{conv:'z'}),mail('sam',`Fw: ${TAG} #999] Cold`,{conv:'z'}),mail('sam','RE: order #abc] thing',{conv:'z'})])run(x);
 for(const s of [`${TAG} #43] Printer broken`,'Automatic reply: Printer broken','Undeliverable: x','Accepted: Meeting'])assert.equal(run(mail('sam',s)),'ignored',s);assert.equal(run(mail('noreply','Report',{conv:'z'})),'ignored');
 assert.equal(run(mail('scanner','Scan',{conv:'z'})),'failed');assert.equal(JSON.stringify(list),before);assert.equal(sent.length,1);
 // No conversation ID must not match requests without one, and a new email with an old subject is a new request.
 list.push({...one,Id:90,Title:'By panel',ConversationId:null,Updates:[]});run(mail('sam','RE: x',{conv:undefined}));assert.equal(list[1].Updates.length,0);run(mail('jo','Printer broken',{conv:'other',cc:at('jo')}));assert.equal(list.length,3);assert.equal(list[2].Cc,'');
 run(mail('jo','',{conv:'o3'}));assert.equal(list[3].Title,'Request by email');run(mail('jo','x'.repeat(400),{conv:'o4'}));assert.equal(list[4].Title.length,150);
}
// Replies to a request that was sent from the panel. SharePoint may not know the person's email address yet.
list=[{Id:42,Title:'No picture',Status:'Waiting for reply',OData__UIVersionString:'5.0',Cc:null,OnBehalfOf:null,ConversationId:null,Updates:[],Author:{Title:accounts.sam,EMail:null,Name:login('sam')}}];
run(mail('sam',`RE: ${TAG} #42] No picture`,{cc:at('jo')}));assert.equal(list[0].NewReply,'Yes');assert.equal(list[0].NotifiedVersion,'3072');assert.deepEqual(people(list[0]),[at('jo')]);
if(OTHER){const n=list[0].Updates.length;run(mail('sam',`RE: ${OTHER} #42] No picture`,{conv:'q'}));assert.equal(list[0].Updates.length,n,'took another site’s reply');const c=list.length;run(mail('sam',`FW: ${OTHER} #42] No picture`,{conv:'q'}));assert.equal(list.length,c)}
console.log('ok email flow',TEAM,PLACE);
