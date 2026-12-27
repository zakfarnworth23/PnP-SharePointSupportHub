# Makes helpdesk/flow/*-Emails-*.zip. Usage: make-email-flow.py OUT.zip "IT Support" "IT Support Requests" shared|own definition.json
# Handles everything that arrives in a team's mailbox. Replies go into the conversation of the request they belong to, with
# their files and anyone new who is copied in. New emails from people in the organisation become requests.
import json,os,re,zipfile,sys,uuid
OUT,TEAM,LIST,KIND,DEF=sys.argv[1:6]
U=lambda k:str(uuid.uuid5(uuid.NAMESPACE_URL,f'support-hub/emails/{TEAM}/{k}'))
FLOW,SPA,SPC,OA,OC,HA,HC=map(U,('flow','spa','spc','oa','oc','ha','hc'))
NAME=f'Support Hub - {TEAM} emails'
A="@parameters('$authentication')"; ok=lambda n:{n:["Succeeded"]}; done=lambda n:{n:["Succeeded","Failed"]}; P="/providers/Microsoft.PowerApps/apis/"
def act(api,op,params,after=None,**k):
    o={"runAfter":after or {},"type":"OpenApiConnection","inputs":{"host":{"apiId":P+api,"connectionName":api,"operationId":op},"parameters":params,"authentication":A}}; o.update(k); return o
def compose(inputs,after=None,about=None):
    o={"runAfter":after or {},"type":"Compose","inputs":inputs}
    if about: o["description"]=about
    return o
def when(expression,actions,after,other=None,about=None):
    o={"runAfter":after,"type":"If","expression":expression,"actions":actions,"else":{"actions":other or {}}}
    if about: o["description"]=about
    return o
yes=lambda x:{"equals":[x,True]}
query=lambda frm,where,after:{"runAfter":after,"type":"Query","inputs":{"from":frm,"where":where}}
SITE="@outputs('Support_Hub_site')"; HDR={"Accept":"application/json;odata=nometadata"}; JSONH={**HDR,"Content-Type":"application/json;odata=nometadata"}
def http(method,uri,after,body=None,extra=None):
    p={"dataset":SITE,"parameters/method":method,"parameters/uri":uri,"parameters/headers":{**(JSONH if body else HDR),**(extra or {})}}
    if body: p["parameters/body"]=body
    return act("shared_sharepointonline","HttpRequest",p,after)
T=lambda f:f"coalesce(triggerOutputs()?['body/{f}'],'')"
SUBJ=T('subject'); LOW=f"toLower({SUBJ})"; FROM=f"toLower({T('from')})"; CONV=T('conversationId')
TO=f"replace(toLower(concat({T('toRecipients')},';',{T('ccRecipients')})),' ','')"
BOX="toLower(outputs('Team_mailbox'))"; DOMAINS="json(toLower(string(outputs('Internal_domains'))))"
LISTURL=f"_api/web/lists/getByTitle('{LIST}')"; NUM="outputs('Request_number')"; NEW="body('Create_request')?['Id']"
esc=lambda x:f"replace(replace(replace({x},'&','&amp;'),'<','&lt;'),decodeUriComponent('%0A'),'<br>')"

# The apps' own emails start with [. The rest of these are sent by machines.
skip=[f"startsWith({LOW},'{x}')" for x in ('[','automatic reply','out of office','undeliverable','accepted:','declined:','tentative:','canceled:','cancelled:')]
cond="@and("+",".join(f"not({s})" for s in skip)+f",not(contains({FROM},'noreply')),not(contains({FROM},'no-reply')),not(startsWith({FROM},'postmaster@')))"
params={"mailboxAddress":"YOURMAILBOX","folderId":"Inbox","includeAttachments":True} if KIND=='shared' else {"folderPath":"Inbox","includeAttachments":True}
trig=act("shared_office365","SharedMailboxOnNewEmailV2" if KIND=='shared' else "OnNewEmailV3",params,splitOn="@triggerOutputs()?['body/value']",conditions=[{"expression":cond}],
  # One at a time, so that a reply can't be looked at before the request it belongs to has been made.
  runtimeConfiguration={"concurrency":{"runs":1}}); del trig["runAfter"]
if KIND=='shared': trig["recurrence"]={"frequency":"Minute","interval":5}
else: trig["type"]="OpenApiConnectionNotification"

def add_files(prefix,item,after):
    name="replace(replace(items('%s')?['name'],'#','_'),'%%','_')"%prefix
    if prefix=='For_each_file': name=f"concat(formatDateTime(utcNow(),'yyyyMMdd-HHmmss'),' ',{name})"  # The request may already have an image.png.
    return {"runAfter":after,"type":"Foreach","foreach":"@coalesce(triggerOutputs()?['body/attachments'],json('[]'))","runtimeConfiguration":{"concurrency":{"repetitions":1}},"actions":{
      f"If_{prefix[9:]}_is_not_in_a_signature":when({"not":yes(f"@items('{prefix}')?['isInline']")},{
        f"Add_{prefix[9:]}":act("shared_sharepointonline","CreateAttachment",{"dataset":SITE,"table":"@body('Get_list')?['Id']","itemId":"@"+item,"displayName":"@"+name,"body":f"@base64ToBinary(items('{prefix}')?['contentBytes'])"})},{})}}

# ---- replies
cut=T('body')
for m in ['<div id="appendonsend"','<div id="divRplyFwdMsg"','<div class="gmail_quote','<blockquote type="cite"','--- Reply above this line']: cut=f"first(split({cut},'{m}'))"
R="outputs('Request')"
people=lambda source,others:f"@and(not(empty(item())),contains({DOMAINS},last(split(item(),'@'))),not(equals(item(),{BOX})),not(equals(item(),{others})))"
reply={
 "Reply_text":act("shared_conversionservice","HtmlToText",{"Content":f"<p>@{{{cut}}}</p>"}),
 "Reporter":compose(f"@{{toLower(coalesce({R}?['Author']?['EMail'],last(split(coalesce({R}?['Author']?['Name'],''),'|'))))}}",ok("Reply_text")),
 "Is_from_the_reporter":compose(f"@or(equals({FROM},outputs('Reporter')),contains(toLower(coalesce({R}?['OnBehalfOf'],'')),concat('\"',{FROM},'\"')))",ok("Reporter"),"The second part is for a request that a member of staff logged for them."),
 "Sender":http("POST","_api/web/ensureuser",ok("Is_from_the_reporter"),"{\"logonName\":\"@{"+FROM+"}\"}"),
 "Staff":http("GET",f"_api/web/sitegroups/getByName('{TEAM} Staff')/users?$select=Email,LoginName",done("Sender")),
 "Is_from_staff":compose(f"@or(contains(toLower(string(body('Staff'))),concat('\"',{FROM},'\"')),contains(toLower(string(body('Staff'))),concat('|',{FROM},'\"')))",done("Staff")),
 "Is_for_the_team":compose("@or(outputs('Is_from_the_reporter'),not(outputs('Is_from_staff')))",ok("Is_from_staff"),"From the person who sent the request, or someone they copied in."),
 "Copied_in":query(f"@split(concat(replace(toLower(coalesce({R}?['Cc'],'')),' ',''),';',{TO},';',if(outputs('Is_from_staff'),'',{FROM})),';')",people('',"outputs('Reporter')"),ok("Is_for_the_team")),
 "Changes":compose({
   "Updates":f"@{{concat('[Email from ',if(outputs('Is_from_the_reporter'),coalesce({R}?['Author']?['Title'],{FROM}),coalesce(body('Sender')?['Title'],{FROM})),' <',{FROM},'>]',decodeUriComponent('%0A'),body('Reply_text'))}}",
   "NewReply":"@{if(outputs('Is_for_the_team'),'Yes','')}",
   "Status":f"@{{if(and(outputs('Is_for_the_team'),equals({R}?['Status'],'Waiting for reply')),'In progress',{R}?['Status'])}}",
   "Cc":"@{join(union(body('Copied_in'),body('Copied_in')),';')}",
   "NotifiedVersion":f"@{{add(mul(int(first(split({R}?['OData__UIVersionString'],'.'))),512),512)}}"},ok("Copied_in"),"NotifiedVersion stops the other flow emailing people about their own reply."),
 "Save_the_reply":http("POST",LISTURL+f"/items(@{{{NUM}}})",ok("Changes"),"@{string(outputs('Changes'))}",{"X-HTTP-Method":"MERGE","IF-MATCH":"*"}),
 "For_each_file":add_files("For_each_file",NUM,ok("Save_the_reply"))}

# ---- new requests, answered in the same design as the apps' emails
here=os.path.dirname(os.path.abspath(__file__)); layout=json.load(open(os.path.join(here,'../../panel/installer/Files/emails.json')))['layout']
font=re.search(r"font-family:([^;]*);",layout).group(1)
para=lambda t:f'<p style="margin:0 0 16px;font-family:{font};font-size:15px;line-height:22px;color:#323130;">{t}</p>'
text=esc("body('Email_text')")
words={'reply line':'<div style="padding:0 0 12px;">--- Reply above this line ---</div>','logo':TEAM,'team':'','heading':'We’ve got your request',
 'about':f"#@{{{NEW}}}, @{{{esc(chr(111)+'utputs('+chr(39)+'Subject'+chr(39)+')')}}}",
 'message':para("Hi @{"+esc("first(split(outputs('Person')?['name'],' '))")+"},")+para("We’ll email you when there is news. To add to it, reply to this email or open the Support tab on any SharePoint page. Anyone you copied in gets our replies too."),
 'quote':f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td bgcolor="#f3f2f1" style="padding:16px 20px;font-family:{font};font-size:15px;line-height:22px;color:#323130;background:#f3f2f1;">@{{{text}}}</td></tr></table>',
 'details':'','button':'','footer':f"You’re getting this because you emailed {TEAM}, or were copied in.",'organisation':''}
html=re.sub(r'\{([^{}]+)\}',lambda m:words.get(m.group(1),m.group(0)),layout).replace('<br></td></tr>\n</table></td></tr></table>','</td></tr>\n</table></td></tr></table>')
create={
 "Email_text":act("shared_conversionservice","HtmlToText",{"Content":f"<p>@{{{T('body')}}}</p>"}),
 "Subject":compose(f"@{{if(empty(trim({SUBJ})),'Request by email',take(trim({SUBJ}),150))}}",ok("Email_text")),
 "Find_person":dict(http("POST","_api/web/ensureuser",ok("Subject"),"{\"logonName\":\"@{"+FROM+"}\"}"),description="Stops here if the sender isn't someone with an account in the organisation."),
 "Person":compose({"name":"@{body('Find_person')?['Title']}","email":"@{"+FROM+"}","key":"@{body('Find_person')?['LoginName']}"},ok("Find_person")),
 "Also_copied_in":query(f"@split({TO},';')",people('',FROM),ok("Person")),
 "New_request":compose({"Title":"@{outputs('Subject')}","Description":"@{body('Email_text')}","Location":"Sent by email","Category":"Other","Priority":"Normal","OnBehalfOf":"@{string(outputs('Person'))}",
   "Cc":"@{join(union(body('Also_copied_in'),body('Also_copied_in')),';')}","ConversationId":f"@{{{CONV}}}"},ok("Also_copied_in")),
 "Create_request":http("POST",LISTURL+"/items",ok("New_request"),"@{string(outputs('New_request'))}"),
 "Owner":compose({"formValues":[{"FieldName":"Author","FieldValue":"@{concat('[{\"Key\":\"',body('Find_person')?['LoginName'],'\"}]')}"},{"FieldName":"OnBehalfOf","FieldValue":""}],"bNewDocumentUpdate":True},ok("Create_request"),
   "Makes the sender the person who sent the request, so that they see it in the Support panel. If this fails, the Helpdesk does it."),
 "Make_it_theirs":http("POST",LISTURL+f"/items(@{{{NEW}}})/ValidateUpdateListItem",ok("Owner"),"@{string(outputs('Owner'))}"),
 "For_each_attachment":add_files("For_each_attachment",NEW,done("Make_it_theirs")),
 "Tell_them":act("shared_office365","SharedMailboxSendEmailV2",{"emailMessage/MailboxAddress":"@outputs('Team_mailbox')","emailMessage/To":"@"+FROM,"emailMessage/Cc":"@join(union(body('Also_copied_in'),body('Also_copied_in')),';')",
   "emailMessage/Subject":f"[{TEAM} #@{{{NEW}}}] @{{outputs('Subject')}}","emailMessage/Body":html,"emailMessage/Importance":"Normal"},ok("Create_request"))}

# ---- which of the two it is
PLACE="if(empty(outputs('Site_name')),'',concat(' ',toLower(outputs('Site_name'))))"
SELECT="?$select=Id,Title,Status,Cc,OnBehalfOf,ConversationId,OData__UIVersionString,Author/Title,Author/EMail,Author/Name&$expand=Author&$top=1&$orderby=Id desc&$filter="
handle={
 "Get_list":http("GET",LISTURL+"?$select=Id",{}),
 "Number_in_subject":compose(f"@{{if(and(contains({LOW},concat({PLACE},' #')),contains({LOW},'] ')),first(split(last(split(first(split({SUBJ},'] ')),' #')),']')),'')}}",ok("Get_list"),"For example 42 in RE: [IT Support #42]."),
 "Find_by_conversation":http("GET",LISTURL+f"/items{SELECT}ConversationId eq '@{{if(empty({CONV}),'none',encodeUriComponent({CONV}))}}'",ok("Number_in_subject")),
 "Find_by_number":http("GET",LISTURL+f"/items{SELECT}Id eq @{{if(isInt(outputs('Number_in_subject')),outputs('Number_in_subject'),'0')}}",ok("Find_by_conversation")),
 "Request":compose("@if(isInt(outputs('Number_in_subject')),first(body('Find_by_number')?['value']),first(body('Find_by_conversation')?['value']))",ok("Find_by_number"),
   "Replies to the first email don't have a number, but Outlook gives every email in a thread the same conversation ID."),
 "Request_number":compose(f"@{{{R}?['Id']}}",ok("Request")),
 "If_it_belongs_to_a_request":when({"and":[{"not":{"equals":[f"@{NUM}",""]}},{"or":[{"equals":["@isInt(outputs('Number_in_subject'))",False]},{"contains":["@"+SUBJ,f"@coalesce({R}?['Title'],'no title')"]}]}]},reply,ok("Request_number"),{
   "If_it_is_a_new_request":when({"and":[{"equals":["@toLower(outputs('New_emails_become_requests'))","yes"]},{"not":{"startsWith":["@"+LOW,"re:"]}},{"equals":["@outputs('Number_in_subject')",""]},{"equals":[f"@{NUM}",""]}]},create,{})},
   "An email with a number must include that request's own subject too.")}
actions={
 "Support_Hub_site":compose("https://YOURTENANT.sharepoint.com/sites/SupportHub",about="CHANGE THIS: the address of the SharePoint site with this team's list."),
 "Team_mailbox":compose("YOURMAILBOX",ok("Support_Hub_site"),"CHANGE THIS: the address of the mailbox in the first step."),
 "Internal_domains":compose(["YOURDOMAIN"],ok("Team_mailbox"),"CHANGE THIS: only emails from these domains are used, and only people on them are copied in."),
 "New_emails_become_requests":compose("Yes" if KIND=='shared' else "No",ok("Internal_domains"),"Yes or No. With No, only replies are used."),
 "Site_name":compose("",ok("New_emails_become_requests"),"Leave this empty, unless this is for a second site."),
 "Is_for_another_site":compose(False,ok("Site_name"),"The installer fills this in if there is more than one site."),
 "If_it_is_internal":when({"and":[{"contains":["@"+DOMAINS,f"@last(split({FROM},'@'))"]},{"not":{"equals":["@"+BOX,"@"+FROM]}},{"equals":["@outputs('Is_for_another_site')",False]}]},handle,ok("Is_for_another_site"))}
apis=[("shared_sharepointonline","SharePoint",SPA,SPC),("shared_office365","Office 365 Outlook",OA,OC),("shared_conversionservice","Content Conversion",HA,HC)]
defn={"name":FLOW,"id":"/providers/Microsoft.Flow/flows/"+FLOW,"type":"Microsoft.Flow/flows","properties":{"apiId":P+"shared_logicflows","displayName":NAME,
 "definition":{"$schema":"https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#","contentVersion":"1.0.0.0","parameters":{"$connections":{"defaultValue":{},"type":"Object"},"$authentication":{"defaultValue":{},"type":"SecureObject"}},"triggers":{"When_an_email_arrives":trig},"actions":actions},
 "connectionReferences":{a:{"connectionName":a.replace('shared_','shared-')+"-supporthub","source":"Embedded","id":P+a,"tier":"NotSpecified"} for a,_,_,_ in apis},"flowFailureAlertSubscribed":False}}
res={FLOW:{"type":"Microsoft.Flow/flows","suggestedCreationType":"New","creationType":"Existing, New, Update","details":{"displayName":NAME},"configurableBy":"User","hierarchy":"Root","dependsOn":[x for a in apis for x in a[2:]]}}
for a,t,i,c in apis:
    res[i]={"id":P+a,"name":a,"type":"Microsoft.PowerApps/apis","suggestedCreationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"System","hierarchy":"Child","dependsOn":[]}
    res[c]={"type":"Microsoft.PowerApps/apis/connections","suggestedCreationType":"Existing","creationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"User","hierarchy":"Child","dependsOn":[i]}
man={"schema":"1.0","details":{"displayName":NAME,"description":"Puts emails to a team into the Helpdesk.","createdTime":"2026-12-27T00:00:00Z","packageTelemetryId":U('pkg'),"creator":"N/A","sourceEnvironment":""},"resources":res}
B='Microsoft.Flow/flows/'
with zipfile.ZipFile(OUT,'w',zipfile.ZIP_DEFLATED) as o:
    w=lambda n,v:o.writestr(n,json.dumps(v,separators=(',',':'),ensure_ascii=False))
    w('manifest.json',man); w(B+'manifest.json',{"packageSchemaVersion":"1.0","flowAssets":{"assetPaths":[FLOW]}})
    w(B+FLOW+'/definition.json',defn); w(B+FLOW+'/apisMap.json',{a:i for a,_,i,_ in apis}); w(B+FLOW+'/connectionsMap.json',{a:c for a,_,_,c in apis})
json.dump(defn,open(DEF,'w'))
