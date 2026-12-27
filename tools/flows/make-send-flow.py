# Makes panel/flow/*-Email-Users.zip. Usage: make-send-flow.py OUT.zip "IT Support" "IT Support Requests" definition.json
import json,zipfile,sys,uuid
OUT,TEAM,LIST=sys.argv[1:4]
U=lambda k:str(uuid.uuid5(uuid.NAMESPACE_URL,'support-hub/'+TEAM+'/'+k))
FLOW,SPA,SPC,OA,OC=map(U,('flow','spa','spc','oa','oc'))
NAME=f'Support Hub - email users about {TEAM} updates'
A="@parameters('$authentication')"
def act(api,op,params,after=None,**k):
    o={"runAfter":after or {},"type":"OpenApiConnection","inputs":{"host":{"apiId":"/providers/Microsoft.PowerApps/apis/"+api,"connectionName":api,"operationId":op},"parameters":params,"authentication":A}}; o.update(k); return o
ok=lambda n:{n:["Succeeded"]}
esc=lambda x:f"replace(replace(replace({x},'&','&amp;'),'<','&lt;'),decodeUriComponent('%0A'),'<br>')"
SITE="@{first(split(triggerBody()?['{Link}'],'/_layouts'))}"
ITEM="_api/web/lists/getByTitle('"+LIST+"')/items(@{triggerBody()?['ID']})"
trig=act("shared_sharepointonline","GetOnUpdatedItems",{"dataset":"https://YOURTENANT.sharepoint.com/sites/SupportHub","table":"00000000-0000-0000-0000-000000000000"},
  recurrence={"frequency":"Minute","interval":5},splitOn="@triggerOutputs()?['body/value']",runtimeConfiguration={"concurrency":{"runs":1}}); del trig["runAfter"]
filt=lambda frm,where,after:{"runAfter":ok(after),"type":"Query","inputs":{"from":frm,"where":where}}
actions={
 "Get_history":act("shared_sharepointonline","HttpRequest",{"dataset":SITE,"parameters/method":"GET","parameters/uri":ITEM+"/versions?$top=100","parameters/headers":{"Accept":"application/json;odata=nometadata"}},
   description="Every saved version of the request, newest first."),
 "Last_notified_version":{"runAfter":ok("Get_history"),"type":"Compose","description":"The newest version the user has already been told about. 512 is version 1.0, when the request was made.",
   "inputs":"@int(if(empty(first(body('Get_history')?['value'])?['NotifiedVersion']),'512',first(body('Get_history')?['value'])?['NotifiedVersion']))"},
 "New_versions":filt("@body('Get_history')?['value']","@greater(item()?['VersionId'],outputs('Last_notified_version'))","Last_notified_version"),
 "Old_versions":filt("@body('Get_history')?['value']","@lessOrEquals(item()?['VersionId'],outputs('Last_notified_version'))","New_versions"),
 "New_replies":dict(filt("@body('New_versions')","@and(not(empty(item()?['Updates'])),not(equals(item()?['Editor']?['LookupId'],item()?['Author']?['LookupId'])))","Old_versions"),description="Entries in the Updates column by anyone other than the person who reported it."),
 "Reply_text":{"runAfter":ok("New_replies"),"type":"Select","inputs":{"from":"@body('New_replies')","select":"@concat('<b>',"+esc("item()?['Editor']?['LookupValue']")+",'</b><br>',"+esc("item()?['Updates']")+")"}},
 "Status_changed":{"runAfter":ok("Reply_text"),"type":"Compose","inputs":"@and(not(empty(body('New_versions'))),not(empty(body('Old_versions'))),not(equals(first(body('New_versions'))?['Status'],first(body('Old_versions'))?['Status'])))"},
 "If_there_is_something_to_tell_the_user":{"runAfter":ok("Status_changed"),"type":"If",
   "expression":{"or":[{"equals":["@outputs('Status_changed')",True]},{"greater":["@length(body('New_replies'))",0]}]},
   "actions":{
    "Email_the_user":act("shared_office365","SendEmailV2",{"emailMessage/To":"@triggerBody()?['Author']?['Email']",
      "emailMessage/Subject":"["+TEAM+" #@{triggerBody()?['ID']}] @{first(body('Get_history')?['value'])?['Title']}",
      "emailMessage/Body":"<p>@{if(outputs('Status_changed'),'The status of your request has changed to','Status:')} <b>@{first(body('Get_history')?['value'])?['Status']}</b></p><p>@{join(body('Reply_text'),'<br><br>')}</p><p>To reply, open Support Hub and choose My Incidents &amp; Requests.</p>",
      "emailMessage/Importance":"Normal"}),
    "Remember_what_was_sent":act("shared_sharepointonline","HttpRequest",{"dataset":SITE,"parameters/method":"POST","parameters/uri":ITEM,
      "parameters/headers":{"Accept":"application/json;odata=nometadata","Content-Type":"application/json;odata=nometadata","X-HTTP-Method":"MERGE","IF-MATCH":"*"},
      "parameters/body":"{\"NotifiedVersion\":\"@{first(body('Get_history')?['value'])?['VersionId']}\"}"},ok("Email_the_user"))},
   "else":{"actions":{}}}}
defn={"name":FLOW,"id":"/providers/Microsoft.Flow/flows/"+FLOW,"type":"Microsoft.Flow/flows","properties":{"apiId":"/providers/Microsoft.PowerApps/apis/shared_logicflows","displayName":NAME,
 "definition":{"$schema":"https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#","contentVersion":"1.0.0.0","parameters":{"$connections":{"defaultValue":{},"type":"Object"},"$authentication":{"defaultValue":{},"type":"SecureObject"}},
  "triggers":{"When_a_request_is_created_or_modified":trig},"actions":actions},
 "connectionReferences":{a:{"connectionName":a.replace('shared_','shared-')+"-supporthub","source":"Embedded","id":"/providers/Microsoft.PowerApps/apis/"+a,"tier":"NotSpecified"} for a in("shared_sharepointonline","shared_office365")},"flowFailureAlertSubscribed":False}}
api=lambda i,n,t:{"id":"/providers/Microsoft.PowerApps/apis/"+n,"name":n,"type":"Microsoft.PowerApps/apis","suggestedCreationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"System","hierarchy":"Child","dependsOn":[]}
con=lambda t,dep:{"type":"Microsoft.PowerApps/apis/connections","suggestedCreationType":"Existing","creationType":"Existing","details":{"displayName":t,"iconUri":""},"configurableBy":"User","hierarchy":"Child","dependsOn":[dep]}
man={"schema":"1.0","details":{"displayName":NAME,"description":"Emails the reporter when "+TEAM+" adds an update or changes the status.","createdTime":"2026-12-26T00:00:00Z","packageTelemetryId":U("pkg"),"creator":"N/A","sourceEnvironment":""},
 "resources":{FLOW:{"type":"Microsoft.Flow/flows","suggestedCreationType":"New","creationType":"Existing, New, Update","details":{"displayName":NAME},"configurableBy":"User","hierarchy":"Root","dependsOn":[SPA,SPC,OA,OC]},
 SPA:api(SPA,"shared_sharepointonline","SharePoint"),SPC:con("SharePoint",SPA),OA:api(OA,"shared_office365","Office 365 Outlook"),OC:con("Office 365 Outlook",OA)}}
B='Microsoft.Flow/flows/'
with zipfile.ZipFile(sys.argv[1],'w',zipfile.ZIP_DEFLATED) as o:
    w=lambda n,v:o.writestr(n,json.dumps(v,separators=(',',':'),ensure_ascii=False))
    w('manifest.json',man); w(B+'manifest.json',{"packageSchemaVersion":"1.0","flowAssets":{"assetPaths":[FLOW]}})
    w(B+FLOW+'/definition.json',defn); w(B+FLOW+'/apisMap.json',{"shared_sharepointonline":SPA,"shared_office365":OA}); w(B+FLOW+'/connectionsMap.json',{"shared_sharepointonline":SPC,"shared_office365":OC})
json.dump(defn,open(sys.argv[4],'w'))
