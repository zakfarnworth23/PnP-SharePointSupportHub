# Makes helpdesk/flow/*-Email-Replies-*.zip. Usage: make-reply-flow.py OUT.zip "IT Support" "IT Support Requests" shared|own definition.json
import json,zipfile,sys,uuid
OUT,TEAM,LIST,KIND,DEF=sys.argv[1:6]
U=lambda k:str(uuid.uuid5(uuid.NAMESPACE_URL,f'support-hub/replies/{TEAM}/{k}'))
FLOW,SPA,SPC,OA,OC,HA,HC=map(U,('flow','spa','spc','oa','oc','ha','hc'))
NAME=f'Support Hub - save email replies to {TEAM} requests'
A="@parameters('$authentication')"; ok=lambda n:{n:["Succeeded"]}
P="/providers/Microsoft.PowerApps/apis/"
def act(api,op,params,after=None,**k):
    o={"runAfter":after or {},"type":"OpenApiConnection","inputs":{"host":{"apiId":P+api,"connectionName":api,"operationId":op},"parameters":params,"authentication":A}}; o.update(k); return o
SITE="https://YOURTENANT.sharepoint.com/sites/SupportHub"
SUBJ="coalesce(triggerOutputs()?['body/subject'],'')"; FROM="toLower(coalesce(triggerOutputs()?['body/from'],''))"
ITEM=f"_api/web/lists/getByTitle('{LIST}')/items(@{{outputs('Request_number')}})"
cond=f"@and(contains({SUBJ},' #'),contains({SUBJ},'] '),not(startsWith({SUBJ},'[')),not(startsWith(toLower({SUBJ}),'automatic reply')))"
params={"mailboxAddress":"YOURMAILBOX","folderId":"Inbox"} if KIND=='shared' else {"folderPath":"Inbox"}
trig=act("shared_office365","SharedMailboxOnNewEmailV2" if KIND=='shared' else "OnNewEmailV3",params,splitOn="@triggerOutputs()?['body/value']",conditions=[{"expression":cond}]); del trig["runAfter"]
if KIND=='shared': trig["recurrence"]={"frequency":"Minute","interval":5}
else: trig["type"]="OpenApiConnectionNotification"
cut="coalesce(triggerOutputs()?['body/body'],'')"
for m in ['<div id="appendonsend"','<div id="divRplyFwdMsg"','<div class="gmail_quote','<blockquote type="cite"','--- Reply above this line']: cut=f"first(split({cut},'{m}'))"
HDR={"Accept":"application/json;odata=nometadata"}
actions={
 "Request_number":{"runAfter":{},"type":"Compose","description":"The number in the subject, for example 42 in [IT Support #42].","inputs":f"@first(split(last(split(first(split({SUBJ},'] ')),' #')),']'))"},
 "If_it_is_a_number":{"runAfter":ok("Request_number"),"type":"If","expression":{"equals":["@isInt(outputs('Request_number'))",True]},"else":{"actions":{}},"actions":{
  "Get_request":act("shared_sharepointonline","HttpRequest",{"dataset":SITE,"parameters/method":"GET","parameters/uri":ITEM+"?$select=Id,Title,Status,OData__UIVersionString,Author/Title,Author/EMail&$expand=Author","parameters/headers":HDR}),
  "If_it_belongs_to_this_request":{"runAfter":ok("Get_request"),"type":"If","description":"The subject must include this request's own subject, and the sender must be in the organisation.",
   "expression":{"and":[{"equals":[f"@contains({SUBJ},body('Get_request')?['Title'])",True]},{"equals":[f"@last(split({FROM},'@'))","@last(split(toLower(body('Get_request')?['Author']?['EMail']),'@'))"]}]},
   "else":{"actions":{}},"actions":{
    "Html_to_text":act("shared_conversionservice","HtmlToText",{"Content":f"<p>@{{{cut}}}</p>"}),
    "Is_from_the_reporter":{"runAfter":ok("Html_to_text"),"type":"Compose","inputs":f"@equals({FROM},toLower(body('Get_request')?['Author']?['EMail']))"},
    "Changes":{"runAfter":ok("Is_from_the_reporter"),"type":"Compose","description":"NotifiedVersion stops the other flow emailing people about their own reply.","inputs":{
      "Updates":f"@{{concat('[Email from ',if(outputs('Is_from_the_reporter'),body('Get_request')?['Author']?['Title'],{FROM}),' <',{FROM},'>]',decodeUriComponent('%0A'),body('Html_to_text'))}}",
      "NewReply":"@{if(outputs('Is_from_the_reporter'),'Yes','')}",
      "Status":"@{if(and(outputs('Is_from_the_reporter'),equals(body('Get_request')?['Status'],'Waiting for reply')),'In progress',body('Get_request')?['Status'])}",
      "NotifiedVersion":"@{add(mul(int(first(split(body('Get_request')?['OData__UIVersionString'],'.'))),512),512)}"}},
    "Save_the_reply":act("shared_sharepointonline","HttpRequest",{"dataset":SITE,"parameters/method":"POST","parameters/uri":ITEM,
      "parameters/headers":{**HDR,"Content-Type":"application/json;odata=nometadata","X-HTTP-Method":"MERGE","IF-MATCH":"*"},"parameters/body":"@{string(outputs('Changes'))}"},ok("Changes"))}}}}}
apis=[("shared_sharepointonline","SharePoint",SPA,SPC),("shared_office365","Office 365 Outlook",OA,OC),("shared_conversionservice","Content Conversion",HA,HC)]
defn={"name":FLOW,"id":"/providers/Microsoft.Flow/flows/"+FLOW,"type":"Microsoft.Flow/flows","properties":{"apiId":P+"shared_logicflows","displayName":NAME,
 "definition":{"$schema":"https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#","contentVersion":"1.0.0.0","parameters":{"$connections":{"defaultValue":{},"type":"Object"},"$authentication":{"defaultValue":{},"type":"SecureObject"}},"triggers":{"When_an_email_arrives":trig},"actions":actions},
 "connectionReferences":{a:{"connectionName":a.replace('shared_','shared-')+"-supporthub","source":"Embedded","id":P+a,"tier":"NotSpecified"} for a,_,_,_ in apis},"flowFailureAlertSubscribed":False}}
res={FLOW:{"type":"Microsoft.Flow/flows","suggestedCreationType":"New","creationType":"Existing, New, Update","details":{"displayName":NAME},"configurableBy":"User","hierarchy":"Root","dependsOn":[x for a in apis for x in a[2:]]}}
for a,t,i,c in apis:
    res[i]={"id":P+a,"name":a,"type":"Microsoft.PowerApps/apis","suggestedCreationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"System","hierarchy":"Child","dependsOn":[]}
    res[c]={"type":"Microsoft.PowerApps/apis/connections","suggestedCreationType":"Existing","creationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"User","hierarchy":"Child","dependsOn":[i]}
man={"schema":"1.0","details":{"displayName":NAME,"description":"Adds email replies to the request they belong to.","createdTime":"2026-12-27T00:00:00Z","packageTelemetryId":U('pkg'),"creator":"N/A","sourceEnvironment":""},"resources":res}
B='Microsoft.Flow/flows/'
with zipfile.ZipFile(OUT,'w',zipfile.ZIP_DEFLATED) as o:
    w=lambda n,v:o.writestr(n,json.dumps(v,separators=(',',':'),ensure_ascii=False))
    w('manifest.json',man); w(B+'manifest.json',{"packageSchemaVersion":"1.0","flowAssets":{"assetPaths":[FLOW]}})
    w(B+FLOW+'/definition.json',defn); w(B+FLOW+'/apisMap.json',{a:i for a,_,i,_ in apis}); w(B+FLOW+'/connectionsMap.json',{a:c for a,_,_,c in apis})
json.dump(defn,open(DEF,'w'))
