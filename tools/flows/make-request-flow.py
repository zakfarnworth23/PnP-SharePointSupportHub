# Makes helpdesk/flow/*-New-Requests.zip. Usage: make-request-flow.py OUT.zip "IT Support" "IT Support Requests" definition.json
# Turns a new email to a team's shared mailbox, from someone in the organisation, into a request from that person.
import json,os,re,zipfile,sys,uuid
OUT,TEAM,LIST,DEF=sys.argv[1:5]
U=lambda k:str(uuid.uuid5(uuid.NAMESPACE_URL,f'support-hub/new-requests/{TEAM}/{k}'))
FLOW,SPA,SPC,OA,OC,HA,HC=map(U,('flow','spa','spc','oa','oc','ha','hc'))
NAME=f'Support Hub - turn new emails into {TEAM} requests'
A="@parameters('$authentication')"; ok=lambda n:{n:["Succeeded"]}; P="/providers/Microsoft.PowerApps/apis/"
def act(api,op,params,after=None,**k):
    o={"runAfter":after or {},"type":"OpenApiConnection","inputs":{"host":{"apiId":P+api,"connectionName":api,"operationId":op},"parameters":params,"authentication":A}}; o.update(k); return o
def compose(inputs,after=None,about=None):
    o={"runAfter":after or {},"type":"Compose","inputs":inputs}
    if about: o["description"]=about
    return o
SITE="@outputs('Support_Hub_site')"; HDR={"Accept":"application/json;odata=nometadata"}; JSONH={**HDR,"Content-Type":"application/json;odata=nometadata"}
def http(method,uri,after,body=None):
    p={"dataset":SITE,"parameters/method":method,"parameters/uri":uri,"parameters/headers":JSONH if body else HDR}
    if body: p["parameters/body"]=body
    return act("shared_sharepointonline","HttpRequest",p,after)
SUBJ="coalesce(triggerOutputs()?['body/subject'],'')"; LOW=f"toLower({SUBJ})"; FROM="toLower(coalesce(triggerOutputs()?['body/from'],''))"
# The apps' own emails start with [. Replies belong to a request or to an ordinary conversation. The rest are sent by machines.
skip=[f"startsWith({LOW},'{x}')" for x in ('[','re:','automatic reply','out of office','undeliverable','accepted:','declined:','tentative:','canceled:','cancelled:')]
# In lower case so that the installer, which adds a site's name to this check in the replies flow, leaves it alone here.
skip+=[f"contains({LOW},' #'),contains({LOW},'] ')"]
cond="@and("+",".join(f"not({s})" for s in skip[:-1])+f",not(and({skip[-1]})),not(contains({FROM},'noreply')),not(contains({FROM},'no-reply')),not(startsWith({FROM},'postmaster@')))"
trig=act("shared_office365","SharedMailboxOnNewEmailV2",{"mailboxAddress":"YOURMAILBOX","folderId":"Inbox","includeAttachments":True},
  recurrence={"frequency":"Minute","interval":5},splitOn="@triggerOutputs()?['body/value']",conditions=[{"expression":cond}]); del trig["runAfter"]
ITEMS=f"_api/web/lists/getByTitle('{LIST}')/items"; ID="body('Create_request')?['Id']"
esc=lambda x:f"replace(replace(replace({x},'&','&amp;'),'<','&lt;'),decodeUriComponent('%0A'),'<br>')"
# The same design as the apps' emails.
here=os.path.dirname(os.path.abspath(__file__)); layout=json.load(open(os.path.join(here,'../../panel/installer/Files/emails.json')))['layout']
font=re.search(r"font-family:([^;]*);",layout).group(1)
para=lambda t:f'<p style="margin:0 0 16px;font-family:{font};font-size:15px;line-height:22px;color:#323130;">{t}</p>'
box=f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td bgcolor="#f3f2f1" style="padding:16px 20px;font-family:{font};font-size:15px;line-height:22px;color:#323130;background:#f3f2f1;">@{{{esc("body(%sHtml_to_text%s)"%(chr(39),chr(39)))}}}</td></tr></table>'
words={'reply line':'<div style="padding:0 0 12px;">--- Reply above this line ---</div>','logo':TEAM,'team':'','heading':'We’ve got your request',
 'about':f"#@{{{ID}}}, @{{{esc(chr(111)+'utputs('+chr(39)+'Subject'+chr(39)+')')}}}",'message':para(f"Hi @{{{esc('first(split(outputs('+chr(39)+'Person'+chr(39)+')?['+chr(39)+'name'+chr(39)+'],'+chr(39)+' '+chr(39)+'))')}}},")+para(f"We’ll email you when there is news. To add to it, reply to this email or open the Support tab on any SharePoint page."),
 'quote':box,'details':'','button':'','footer':f"You’re getting this because you emailed {TEAM}.",'organisation':''}
html=re.sub(r'\{([^{}]+)\}',lambda m:words[m.group(1)] if m.group(1) in words else m.group(0),layout).replace('<br></td></tr>\n</table></td></tr></table>','</td></tr>\n</table></td></tr></table>')
inside={
 "Html_to_text":act("shared_conversionservice","HtmlToText",{"Content":"<p>@{coalesce(triggerOutputs()?['body/body'],'')}</p>"}),
 "Subject":compose(f"@{{if(empty(trim({SUBJ})),'Request by email',take(trim({SUBJ}),150))}}",ok("Html_to_text")),
 "Find_person":dict(http("POST","_api/web/ensureuser",ok("Subject"),"{\"logonName\":\"@{"+FROM+"}\"}"),description="Stops here if the sender isn't someone with an account in the organisation."),
 "Person":compose({"name":"@{body('Find_person')?['Title']}","email":"@{"+FROM+"}","key":"@{body('Find_person')?['LoginName']}"},ok("Find_person")),
 "New_request":compose({"Title":"@{outputs('Subject')}","Description":"@{body('Html_to_text')}","Location":"Sent by email","Category":"Other","Priority":"Normal","OnBehalfOf":"@{string(outputs('Person'))}"},ok("Person")),
 "Create_request":http("POST",ITEMS,ok("New_request"),"@{string(outputs('New_request'))}"),
 "Owner":compose({"formValues":[{"FieldName":"Author","FieldValue":"@{concat('[{\"Key\":\"',body('Find_person')?['LoginName'],'\"}]')}"},{"FieldName":"OnBehalfOf","FieldValue":""}],"bNewDocumentUpdate":True},ok("Create_request"),
   "Makes the sender the person who sent the request, so that they see it in the Support panel. If this fails, the Helpdesk does it."),
 "Make_it_theirs":http("POST",ITEMS+f"(@{{{ID}}})/ValidateUpdateListItem",ok("Owner"),"@{string(outputs('Owner'))}"),
 "Get_list":http("GET",f"_api/web/lists/getByTitle('{LIST}')?$select=Id",{"Make_it_theirs":["Succeeded","Failed"]}),
 "For_each_attachment":{"runAfter":ok("Get_list"),"type":"Foreach","foreach":"@coalesce(triggerOutputs()?['body/attachments'],json('[]'))","runtimeConfiguration":{"concurrency":{"repetitions":1}},"actions":{
   "If_it_is_a_file":{"runAfter":{},"type":"If","description":"Pictures in a signature are left out.","expression":{"not":{"equals":["@items('For_each_attachment')?['isInline']",True]}},"else":{"actions":{}},"actions":{
     "Add_attachment":act("shared_sharepointonline","CreateAttachment",{"dataset":SITE,"table":"@body('Get_list')?['Id']","itemId":"@"+ID,"displayName":"@replace(replace(items('For_each_attachment')?['name'],'#','_'),'%','_')","body":"@base64ToBinary(items('For_each_attachment')?['contentBytes'])"})}}}},
 "Tell_the_person":act("shared_office365","SharedMailboxSendEmailV2",{"emailMessage/MailboxAddress":"@outputs('Team_mailbox')","emailMessage/To":"@"+FROM,
   "emailMessage/Subject":f"[{TEAM} #@{{{ID}}}] @{{outputs('Subject')}}","emailMessage/Body":html,"emailMessage/Importance":"Normal"},ok("Create_request"))}
actions={
 "Support_Hub_site":compose("https://YOURTENANT.sharepoint.com/sites/SupportHub",about="CHANGE THIS: the address of the SharePoint site with this team's list."),
 "Team_mailbox":compose("YOURMAILBOX",ok("Support_Hub_site"),"CHANGE THIS: the same shared mailbox as in the first step."),
 "Internal_domains":compose(["YOURDOMAIN"],ok("Team_mailbox"),"CHANGE THIS: only emails from these domains become requests."),
 "If_it_is_internal":{"runAfter":ok("Internal_domains"),"type":"If","expression":{"and":[{"contains":["@json(toLower(string(outputs('Internal_domains'))))",f"@last(split({FROM},'@'))"]},{"not":{"equals":["@toLower(outputs('Team_mailbox'))","@"+FROM]}}]},"actions":inside,"else":{"actions":{}}}}
apis=[("shared_sharepointonline","SharePoint",SPA,SPC),("shared_office365","Office 365 Outlook",OA,OC),("shared_conversionservice","Content Conversion",HA,HC)]
defn={"name":FLOW,"id":"/providers/Microsoft.Flow/flows/"+FLOW,"type":"Microsoft.Flow/flows","properties":{"apiId":P+"shared_logicflows","displayName":NAME,
 "definition":{"$schema":"https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#","contentVersion":"1.0.0.0","parameters":{"$connections":{"defaultValue":{},"type":"Object"},"$authentication":{"defaultValue":{},"type":"SecureObject"}},"triggers":{"When_an_email_arrives":trig},"actions":actions},
 "connectionReferences":{a:{"connectionName":a.replace('shared_','shared-')+"-supporthub","source":"Embedded","id":P+a,"tier":"NotSpecified"} for a,_,_,_ in apis},"flowFailureAlertSubscribed":False}}
res={FLOW:{"type":"Microsoft.Flow/flows","suggestedCreationType":"New","creationType":"Existing, New, Update","details":{"displayName":NAME},"configurableBy":"User","hierarchy":"Root","dependsOn":[x for a in apis for x in a[2:]]}}
for a,t,i,c in apis:
    res[i]={"id":P+a,"name":a,"type":"Microsoft.PowerApps/apis","suggestedCreationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"System","hierarchy":"Child","dependsOn":[]}
    res[c]={"type":"Microsoft.PowerApps/apis/connections","suggestedCreationType":"Existing","creationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"User","hierarchy":"Child","dependsOn":[i]}
man={"schema":"1.0","details":{"displayName":NAME,"description":"Turns new emails from people in the organisation into requests.","createdTime":"2026-12-27T00:00:00Z","packageTelemetryId":U('pkg'),"creator":"N/A","sourceEnvironment":""},"resources":res}
B='Microsoft.Flow/flows/'
with zipfile.ZipFile(OUT,'w',zipfile.ZIP_DEFLATED) as o:
    w=lambda n,v:o.writestr(n,json.dumps(v,separators=(',',':'),ensure_ascii=False))
    w('manifest.json',man); w(B+'manifest.json',{"packageSchemaVersion":"1.0","flowAssets":{"assetPaths":[FLOW]}})
    w(B+FLOW+'/definition.json',defn); w(B+FLOW+'/apisMap.json',{a:i for a,_,i,_ in apis}); w(B+FLOW+'/connectionsMap.json',{a:c for a,_,_,c in apis})
json.dump(defn,open(DEF,'w'))
