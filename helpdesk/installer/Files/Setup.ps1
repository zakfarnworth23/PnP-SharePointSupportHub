# Helpdesk installer and updater. Started by "2 - INSTALL OR UPDATE (double-click me).cmd". Safe to run again.
# The updater passes the tenant it signed in to as -SharePoint.
param([string] $SharePoint, [switch] $KeepSignIn)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')
$helpdeskId = 'e2a96f41-0c5d-4b7e-9d38-71b6c0f4a2d5'

function Add-ReplyFlow([string] $Team, [string] $SiteUrl, [string] $ListUrl, [string] $Mailbox, $Site) {
  $kind = if ($shared) { 'shared' } else { 'own' }
  Set-FlowPackage $Team "$($Team -replace ' ', '-')-Email-Replies-$kind.zip" 'receive replies' $SiteUrl $ListUrl $Mailbox $Site
}

# The flow that turns new emails into requests. Somebody's own mailbox gets emails about other things, so it's only for shared
# ones. A site that uses the main address doesn't get one, because nothing in an email says which site it's about.
function Add-NewRequestFlow([string] $Team, [string] $SiteUrl, [string] $ListUrl, [string] $Mailbox, [string] $MainMailbox, $Site) {
  if (-not $shared -or ($Site.Key -and $Mailbox -eq $MainMailbox)) { return }
  Set-FlowPackage $Team "$($Team -replace ' ', '-')-New-Requests.zip" 'new requests from email' $SiteUrl $ListUrl $Mailbox $Site
}

# Adds what the Helpdesk needs to one team's list for one site, and its private notes list. Existing requests are not changed.
function Add-HelpdeskParts([string] $Team, [string] $ListUrl, [string] $NotesUrl, $Site) {
  $list = Find-List "$ListUrl$($Site.Path)"
  if (-not $list) { throw "The $Team list was not found. Set up the Support Hub panel first." }
  $listId = "$($list.Id)"
  Write-Host "  Getting the $Team list$(if ($Site.Key) { " for $($Site.Name)" }) ready. This can take a minute..."
  $columns = @(Get-PnPField -List $listId | ForEach-Object InternalName)
  foreach ($name in 'NewReply', 'NewForUser', 'OnBehalfOf') {
    if ($columns -notcontains $name) { Add-PnPField -List $listId -DisplayName $name -InternalName $name -Type Text | Out-Null }
  }
  $xml = [ordered]@{
    AssignedTo = '<Field Type="User" Name="AssignedTo" StaticName="AssignedTo" DisplayName="Assigned to" UserSelectionMode="PeopleOnly" />'
    ResolvedDate = '<Field Type="DateTime" Name="ResolvedDate" StaticName="ResolvedDate" DisplayName="Resolved date" Format="DateTime" />'
  }
  foreach ($name in $xml.Keys) {
    if ($columns -notcontains $name) { Add-PnPFieldFromXml -List $listId -FieldXml $xml[$name] | Out-Null }
  }
  $status = Get-PnPField -List $listId -Identity 'Status'
  $choices = @($status.Choices | Where-Object { $_ })
  if (-not $choices -and $status.SchemaXml) { $choices = @(([xml] $status.SchemaXml).Field.CHOICES.CHOICE) }
  if (-not $choices) { $choices = @('New', 'In progress', 'Resolved') }
  if ($choices -notcontains 'Waiting for reply') {
    $new = @($choices | Where-Object { $_ -ne 'Resolved' }) + 'Waiting for reply' + @($choices | Where-Object { $_ -eq 'Resolved' })
    Set-PnPField -List $listId -Identity 'Status' -Values @{ Choices = [string[]] $new } | Out-Null
  }
  Set-PnPField -List $listId -Identity 'Status' -Values @{ Indexed = $true } | Out-Null

  $staff = "$Team Staff$($Site.Label)"
  if (-not (Get-PnPGroup | Where-Object Title -eq $staff)) { New-PnPGroup -Title $staff | Out-Null }
  Set-PnPListPermission -Identity $listId -Group $staff -AddRole 'Full Control'

  # Private notes: only this team and the site's owners. The permissions are set before anything can be written.
  $notesId = Get-OrAddList "$Team Notes$($Site.Label)" "$NotesUrl$($Site.Path)"
  Set-PnPList -Identity $notesId -BreakRoleInheritance -DisableCommenting $true | Out-Null
  Set-PnPListPermission -Identity $notesId -Group (Get-PnPGroup -AssociatedOwnerGroup).Id -AddRole 'Full Control'
  Set-PnPListPermission -Identity $notesId -Group $staff -AddRole 'Contribute'
  $columns = @(Get-PnPField -List $notesId | ForEach-Object InternalName)
  if ($columns -notcontains 'RequestId') { Add-PnPField -List $notesId -DisplayName 'RequestId' -InternalName 'RequestId' -Type Number -AddToDefaultView | Out-Null }
  if ($columns -notcontains 'Note') {
    Add-PnPFieldFromXml -List $notesId -FieldXml '<Field Type="Note" Name="Note" StaticName="Note" DisplayName="Note" NumLines="6" RichText="FALSE" />' | Out-Null
  }
  Set-PnPField -List $notesId -Identity 'RequestId' -Values @{ Indexed = $true } | Out-Null
}

# Creates the full-page Helpdesk on the Support Hub site.
function Add-HelpdeskPage {
  $page = '/sites/SupportHub/SitePages/Helpdesk.aspx'
  $existing = $null
  try { $existing = Get-PnPPage -Identity 'Helpdesk' } catch { $existing = $null }
  $exists = [bool] $existing
  if ($exists -and -not (Get-PnPPageComponent -Page 'Helpdesk' | Where-Object { "$($_.WebPartId)".Trim('{}') -eq $helpdeskId })) {
    # Made when the Helpdesk was still part of the Support Hub app.
    Write-Host '  Replacing the earlier Helpdesk page.'
    Remove-PnPPage -Identity 'Helpdesk' -Force
    $exists = $false
  }
  if ($exists) { Write-Host '  The Helpdesk page is already there.' }
  else {
    Add-PnPPage -Name 'Helpdesk' -Title 'Helpdesk' -LayoutType SingleWebPartAppPage | Out-Null
    try {
      # A newly uploaded app can take a few minutes to be available on the site.
      for ($try = 1; $try -le 12; $try++) {
        $part = Get-PnPPageComponent -Page 'Helpdesk' -ListAvailable | Where-Object { "$($_.Id)".Trim('{}') -eq $helpdeskId } | Select-Object -First 1
        if ($part) { break }
        if ($try -eq 1) { Write-Host '  Waiting for SharePoint to make the new app available. This can take a few minutes...' }
        Start-Sleep -Seconds 20
      }
      if (-not $part) { throw 'SharePoint has not made the new app available yet.' }
      Add-PnPPageWebPart -Page 'Helpdesk' -Component $part | Out-Null
      Set-PnPPage -Identity 'Helpdesk' -Publish | Out-Null
    }
    catch {
      # Don't leave an empty page behind, so that running this again starts cleanly.
      $reason = $_
      Remove-PnPPage -Identity 'Helpdesk' -Force
      throw $reason
    }
    Write-Host "  Created the Helpdesk page: https://$tenant.sharepoint.com$page"
  }
  Set-HubSetting 'HelpdeskUrl' $page
  if (-not (Get-PnPNavigationNode -Location TopNavigationBar | Where-Object Title -eq 'Helpdesk')) {
    Add-PnPNavigationNode -Location TopNavigationBar -Title 'Helpdesk' -Url $page | Out-Null
  }
}

Start-Transcript -Path (Join-Path $PSScriptRoot 'setup-log.txt') -Append | Out-Null
try {
  Write-Host "`nHELPDESK SETUP" -ForegroundColor Cyan
  Write-Host 'Installs the Helpdesk, or updates it. Your requests are kept.'
  Write-Host 'Sign in as a Global Administrator when a browser window opens.'
  Write-Host 'Press Enter to accept a value shown in [brackets].'
  Assert-PowerShell

  $tenant = Select-Tenant
  $entraTenant = if ($saved['EntraTenant']) { $saved['EntraTenant'] } else { "$tenant.onmicrosoft.com" }
  $mailboxes = if ($saved['Mailboxes']) { $saved['Mailboxes'] }
    else { Read-Answer 'Mailboxes' 'Are the two team email addresses shared mailboxes? Y, or N if each one is somebody''s own mailbox' '^(y|n|yes|no)$' }
  $shared = $mailboxes -match '^y'
  Save-Answers
  $hubUrl = "https://$tenant.sharepoint.com/sites/SupportHub"
  $adminUrl = "https://$tenant-admin.sharepoint.com"
  Write-Host "Setting up on $hubUrl"

  Write-Step 'Step 1 of 5: Signing in'
  Install-PnP
  $clientId = Get-ClientId

  Write-Step 'Step 2 of 5: Lists and flows'
  Connect-Site $hubUrl
  $settingsList = "$((Find-List 'Lists/SupportHubSettings').Id)"
  if (-not $settingsList) { throw 'The Support Hub Settings list was not found. Set up the Support Hub panel first.' }
  $current = @{}
  Get-PnPListItem -List $settingsList | ForEach-Object { $current[$_['Title']] = "$($_['SettingValue'])" }
  $itUrl = if ($current['ITSiteUrl']) { $current['ITSiteUrl'].TrimEnd('/') } else { $hubUrl }
  $siteTeamUrl = if ($current['SiteTeamSiteUrl']) { $current['SiteTeamSiteUrl'].TrimEnd('/') } else { $hubUrl }
  $sites = @(Get-Sites | Where-Object SetUpAs)
  $sites | Where-Object SetUpAs -eq 'Main' | ForEach-Object { $_.Others = @($sites | Where-Object Key | ForEach-Object Name) }
  Connect-Site $itUrl
  foreach ($site in $sites) {
    Add-HelpdeskParts 'IT Support' 'Lists/SupportHubRequests' 'Lists/ITSupportNotes' $site
    $mailbox = if ($site.ITEmail) { $site.ITEmail } else { $current['ITSupportEmail'] }
    Add-ReplyFlow 'IT Support' $itUrl 'Lists/SupportHubRequests' $mailbox $site
    Add-NewRequestFlow 'IT Support' $itUrl 'Lists/SupportHubRequests' $mailbox $current['ITSupportEmail'] $site
  }
  Connect-Site $siteTeamUrl
  foreach ($site in $sites) {
    Add-HelpdeskParts 'Site Team' 'Lists/SiteTeamRequests' 'Lists/SiteTeamNotes' $site
    $mailbox = if ($site.SiteTeamEmail) { $site.SiteTeamEmail } else { $current['SiteTeamEmail'] }
    Add-ReplyFlow 'Site Team' $siteTeamUrl 'Lists/SiteTeamRequests' $mailbox $site
    Add-NewRequestFlow 'Site Team' $siteTeamUrl 'Lists/SiteTeamRequests' $mailbox $current['SiteTeamEmail'] $site
  }

  Write-Step 'Step 3 of 5: Uploading the Helpdesk app'
  Publish-App 'support-hub-helpdesk.sppkg'

  Write-Step 'Step 4 of 5: Permission to send email'
  Approve-Mail 'support-hub-helpdesk.sppkg'

  Write-Step 'Step 5 of 5: Helpdesk page'
  Invoke-Optional 'Helpdesk page: wait 15 minutes, then run this again. It carries on from here.' {
    Connect-Site $hubUrl
    Add-HelpdeskPage
  }

  Write-Host "`nHELPDESK FINISHED" -ForegroundColor Green
  if ($todo.Count) {
    Write-Host 'Please do these by hand:' -ForegroundColor Yellow
    $todo | ForEach-Object { Write-Host "  - $_" }
  }
  Write-Host "Open it at: $hubUrl/SitePages/Helpdesk.aspx"
  Write-Host 'For email replies, and to turn new emails into requests, import the flows from the Flows folder and turn them on. See the READ ME.'
}
catch {
  $failed = $true
  Write-Host "`nSETUP STOPPED: $($_.Exception.Message)" -ForegroundColor Red
  Write-Host "This happened at: $($_.InvocationInfo.MyCommand) (line $($_.InvocationInfo.ScriptLineNumber))"
  Write-Host 'Nothing you already had was removed. Fix the problem and run the installer again; it carries on from where it was.'
  Write-Host "Details are in Files\setup-log.txt."
}
finally {
  Clear-SignIn
  Stop-Transcript | Out-Null
}
# Tells the updater whether it worked.
if ($failed) { exit 1 }
