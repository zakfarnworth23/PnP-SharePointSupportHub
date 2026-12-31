# Intranet cards installer and updater. Started by "2 - INSTALL OR UPDATE (double-click me).cmd". Safe to run again.
# The updater passes the tenant it signed in to as -SharePoint.
param([string] $SharePoint, [switch] $KeepSignIn)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

# A list that everyone can read and these groups can change.
function Set-StaffEdit([string] $ListId, [string[]] $Groups) {
  Set-OwnersOnly $ListId
  foreach ($group in $Groups) { Set-PnPListPermission -Identity $ListId -Group $group -AddRole 'Contribute' }
}

# The staff groups for one team on this site: one for each place, if there are several.
function Get-StaffGroups([string] $Team) {
  return @(Get-PnPGroup | ForEach-Object { "$($_.Title)" } | Where-Object { $_ -eq "$Team Staff" -or $_ -like "$Team Staff - *" })
}

# A team whose lists are on another site has its staff there, so this makes a group for them here.
function Get-Editors([string] $Team, [string] $TeamUrl) {
  if ($TeamUrl -eq $hubUrl) { return Get-StaffGroups $Team }
  Connect-Site $TeamUrl
  $people = @(Get-StaffGroups $Team | ForEach-Object { Get-PnPGroupMember -Group $_ } | ForEach-Object { "$($_.LoginName)" } | Where-Object { $_ -and $_ -ne 'SHAREPOINT\system' } | Select-Object -Unique)
  Connect-Site $hubUrl
  $group = "$Team - card editors"
  if (-not (Test-Group $group)) { New-PnPGroup -Title $group | Out-Null }
  $has = @(Get-PnPGroupMember -Group $group | ForEach-Object { "$($_.LoginName)" })
  foreach ($person in $people | Where-Object { $has -notcontains $_ }) { Add-PnPGroupMember -LoginName $person -Group $group }
  Write-Host "  $Team staff are on another site, so they are in the group '$group' here. Run this again after adding someone."
  return $group
}

Start-Transcript -Path (Join-Path $PSScriptRoot 'setup-log.txt') -Append | Out-Null
try {
  Write-Host "`nINTRANET CARDS SETUP" -ForegroundColor Cyan
  Write-Host 'Installs the cards, or updates them. Cards already on your pages are kept.'
  Write-Host 'Sign in as a Global Administrator when a browser window opens.'
  Assert-PowerShell

  $tenant = Select-Tenant
  $entraTenant = if ($saved['EntraTenant']) { $saved['EntraTenant'] } else { "$tenant.onmicrosoft.com" }
  Save-Answers
  $hubUrl = "https://$tenant.sharepoint.com/sites/SupportHub"
  $adminUrl = "https://$tenant-admin.sharepoint.com"

  Write-Step 'Step 1 of 3: Signing in'
  Install-PnP
  $clientId = Get-ClientId

  Write-Step 'Step 2 of 3: Lists'
  Connect-Site $hubUrl
  $settingsList = "$((Find-List 'Lists/SupportHubSettings').Id)"
  if (-not $settingsList) { throw 'The Support Hub was not found. Set it up first, then run this again.' }
  $current = @{}
  Get-PnPListItem -List $settingsList | ForEach-Object { $current[$_['Title']] = "$($_['SettingValue'])".TrimEnd('/') }
  $itStaff = @(Get-Editors 'IT Support' $(if ($current['ITSiteUrl']) { $current['ITSiteUrl'] } else { $hubUrl }))
  $siteStaff = @(Get-Editors 'Site Team' $(if ($current['SiteTeamSiteUrl']) { $current['SiteTeamSiteUrl'] } else { $hubUrl }))

  $isNew = -not (Find-List 'Lists/SupportHubStatus')
  $statusId = Get-OrAddList 'Service Status' 'Lists/SupportHubStatus'
  Add-Columns $statusId ([ordered]@{
    State = 'Choice', 'Status', '<Default>Working</Default><CHOICES><CHOICE>Working</CHOICE><CHOICE>Problem</CHOICE><CHOICE>Planned</CHOICE></CHOICES>'
    Headline = 'Text', 'What is happening', ''; Message = 'Note', 'More', ''; SortOrder = 'Number', 'Order', ''
  })
  Set-StaffEdit $statusId $itStaff
  if ($isNew) {
    $order = 0
    foreach ($service in 'Email and calendar', 'Wi-Fi and internet', 'Printing', 'Phones') {
      $order += 10
      Add-PnPListItem -List $statusId -Values @{ Title = $service; State = 'Working'; SortOrder = $order } | Out-Null
    }
    Write-Host '  Added four services to start with. Change them in the Helpdesk, under Service status.'
  }
  $figuresId = Get-OrAddList 'Support Hub Figures' 'Lists/SupportHubFigures'
  Add-Columns $figuresId ([ordered]@{ Hours = 'Number', 'Usually answered within (hours)', ''; Requests = 'Number', 'From how many requests', '' })
  Set-StaffEdit $figuresId @($itStaff + $siteStaff | Select-Object -Unique)

  Write-Step 'Step 3 of 3: Uploading the cards'
  Publish-App 'support-hub-cards.sppkg'

  Write-Host "`nINTRANET CARDS FINISHED" -ForegroundColor Green
  if ($todo.Count) {
    Write-Host 'Please do these by hand:' -ForegroundColor Yellow
    $todo | ForEach-Object { Write-Host "  - $_" }
  }
  Write-Host 'To add one: edit a page, choose +, and search for Support:'
  Write-Host 'They can take a few minutes to show there.'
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
