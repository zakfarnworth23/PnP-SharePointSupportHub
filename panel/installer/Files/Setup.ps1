# Support Hub installer. Started by the INSTALL and UPDATE files.
# Safe to run again: sites, lists and requests are kept, and earlier answers are offered as defaults.
# With -Update it only uploads the new version of the app. The updater passes the tenant it signed in to as -SharePoint.
param([switch] $Update, [string] $SharePoint, [switch] $KeepSignIn)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')
$panelId = '2978679a-f46c-48fa-b76f-9896d7db1cbd'

# Opens a normal Windows "choose a file" window.
function Select-Logo {
  try {
    Add-Type -AssemblyName System.Windows.Forms
    $window = [System.Windows.Forms.Form]::new()
    $window.TopMost = $true
    $dialog = [System.Windows.Forms.OpenFileDialog]::new()
    $dialog.Title = 'Choose your logo'
    $dialog.Filter = 'Pictures (*.png;*.jpg;*.jpeg;*.svg;*.gif;*.webp)|*.png;*.jpg;*.jpeg;*.svg;*.gif;*.webp'
    $result = $dialog.ShowDialog($window)
    $window.Dispose()
    if ("$result" -eq 'OK') { return $dialog.FileName }
    return ''
  }
  catch {
    Write-Host "  The file window couldn't be opened." -ForegroundColor Yellow
    return "$(Read-Host 'Drag the logo onto this window and press Enter (or just Enter to skip)')".Trim('"', "'", ' ', '&')
  }
}

function Find-Site([string] $Url) {
  return Get-PnPTenantSite -Filter "Url -like '$Url'" | Where-Object { $_.Url.TrimEnd('/') -eq $Url -and $_.Status -in $null, 'Active' }
}

# Creates a communication site and waits for it, saying how it is going. (New-PnPSite waits up to 13 minutes in silence,
# and doesn't pass on the reason if SharePoint gives up.)
function New-Site([string] $Title, [string] $Url) {
  $byHand = "Make it yourself: SharePoint admin center > Active sites > Create > Communication site, called '$Title', with the address $Url. Then run this again and it carries on from there."
  $statusUrl = "/_api/SPSiteManager/status?url='$([Uri]::EscapeDataString($Url))'"
  # An earlier run may have started it.
  $site = Invoke-PnPSPRestMethod -Url $statusUrl
  if ($site.SiteStatus -notin 1, 2) {
    $language = (Get-PnPWeb -Includes Language).Language
    $request = @{
      Title = $Title; Url = $Url; Lcid = $(if ($language) { $language } else { 1033 }); WebTemplate = 'SITEPAGEPUBLISHING#0'
      SiteDesignId = '00000000-0000-0000-0000-000000000000'; ShareByEmailEnabled = $false; Description = ''
    }
    $site = Invoke-PnPSPRestMethod -Method Post -Url '/_api/SPSiteManager/create' -Content (@{ request = $request } | ConvertTo-Json)
  }
  # 1 is still being made, 2 is ready, 3 is failed and 4 is that the address is taken.
  for ($try = 1; $site.SiteStatus -ne 2; $try++) {
    if ($site.SiteStatus -eq 4) { throw "SharePoint says $Url is already taken. Look for it in SharePoint admin center > Deleted sites. Restore it, or permanently delete it, then run this again." }
    if ($site.SiteStatus -ne 1) { throw "SharePoint couldn't create $Url (status $($site.SiteStatus)). $($site.ErrorMessage) $byHand" }
    if ($try -gt 90) { throw "SharePoint is still creating $Url after 15 minutes. It may finish by itself, so try again later. $byHand" }
    if ($try % 6 -eq 0) { Write-Host "  Still being created by SharePoint ($($try / 6) min)..." }
    Start-Sleep -Seconds 10
    try {
      $site = Invoke-PnPSPRestMethod -Url $statusUrl
      # The status can stay at 1 after the site is ready, so look for the site itself too.
      if ($site.SiteStatus -eq 1 -and (Find-Site $Url)) { break }
    }
    catch { Write-Verbose 'Asks again next time.' }
  }
  Write-Host '  Created.'
}

# Everyone in the organisation can add items, but only sees and edits their own.
function Set-SubmitOnly([string] $ListId) {
  $everyone = "c:0-.f|rolemanager|spo-grid-all-users/$(Get-PnPTenantId)"
  Set-PnPList -Identity $ListId -BreakRoleInheritance -CopyRoleAssignments -ReadSecurity 2 -WriteSecurity 2 | Out-Null
  Set-PnPListPermission -Identity $ListId -User $everyone -AddRole 'Contribute'
}

# Creates one team's list, or upgrades a list made by an earlier version of this script.
function Set-RequestList([string] $Title, [string] $Url, [string[]] $TextColumns, [System.Collections.IDictionary] $ChoiceColumns, [string] $StaffGroup) {
  $listId = Get-OrAddList $Title $Url
  Write-Host '  Checking its columns and permissions. This can take a minute...'
  $columns = @(Get-PnPField -List $listId | ForEach-Object { $_.InternalName })
  foreach ($name in $TextColumns) {
    if ($columns -notcontains $name) { Add-PnPField -List $listId -DisplayName $name -InternalName $name -Type Text | Out-Null }
  }
  # The form in the panel takes its options from these columns.
  foreach ($name in $ChoiceColumns.Keys) {
    $choices = ($ChoiceColumns[$name] | ForEach-Object { "<CHOICE>$_</CHOICE>" }) -join ''
    $xml = "<Field Type=""Choice"" Name=""$name"" StaticName=""$name"" DisplayName=""$name""><CHOICES>$choices</CHOICES></Field>"
    if ($columns -notcontains $name) { Add-PnPFieldFromXml -List $listId -FieldXml $xml | Out-Null; continue }
    if ((Get-PnPField -List $listId -Identity $name).TypeAsString -eq 'Choice') { continue }
    # Version 1.5.0 and earlier made this a text column.
    try {
      Set-PnPField -List $listId -Identity $name -Values @{ TypeAsString = 'Choice' } | Out-Null
      Set-PnPField -List $listId -Identity $name -Values @{ Choices = [string[]] $ChoiceColumns[$name] } | Out-Null
    }
    catch { Write-Warning "Couldn't change the $name column in '$Title' to a Choice column. Change its type in the list settings and add: $($ChoiceColumns[$name] -join ', ')" }
  }
  $xmlColumns = [ordered]@{
    Description = '<Field Type="Note" Name="Description" StaticName="Description" DisplayName="Description" NumLines="6" RichText="FALSE" />'
    Status = '<Field Type="Choice" Name="Status" StaticName="Status" DisplayName="Status"><Default>New</Default><CHOICES><CHOICE>New</CHOICE><CHOICE>In progress</CHOICE><CHOICE>Resolved</CHOICE></CHOICES></Field>'
    Updates = '<Field Type="Note" Name="Updates" StaticName="Updates" DisplayName="Updates" NumLines="6" RichText="FALSE" AppendOnly="TRUE" />'
  }
  # Each entry in Updates is kept in the version history. Item comments are turned off so there is one place to reply.
  Set-PnPList -Identity $listId -Title $Title -EnableVersioning $true -MajorVersions 500 -DisableCommenting $true | Out-Null
  foreach ($name in $xmlColumns.Keys) {
    if ($columns -notcontains $name) { Add-PnPFieldFromXml -List $listId -FieldXml $xmlColumns[$name] | Out-Null }
  }
  Set-PnPField -List $listId -Identity 'Author' -Values @{ Indexed = $true } | Out-Null
  # Only set up the view once, so later changes to it are kept.
  $view = Get-PnPView -List $listId | Where-Object DefaultView | Select-Object -First 1
  if ($view -and @($view.ViewFields) -notcontains 'Updates') {
    $viewColumns = @('ID', 'LinkTitle', 'Status', 'Updates', 'Location') + @($ChoiceColumns.Keys) + @('Priority', 'Author', 'Created')
    Set-PnPView -List $listId -Identity $view.Id -Fields $viewColumns | Out-Null
  }
  Set-SubmitOnly $listId
  # Members of this group can see and manage every request in this list, but not the other team's.
  if (-not (Get-PnPGroup | Where-Object Title -eq $StaffGroup)) {
    New-PnPGroup -Title $StaffGroup | Out-Null
    Write-Host "  Created group: $StaffGroup"
  }
  Set-PnPListPermission -Identity $listId -Group $StaffGroup -AddRole 'Full Control'
}

function Add-Staff([string] $Group, [string] $People) {
  foreach ($person in ($People -split '[,;]' | ForEach-Object Trim | Where-Object { $_ })) {
    Invoke-Optional "Staff: add $person to the $Group group on that team's site." {
      Add-PnPGroupMember -LoginName $person -Group $Group
      Write-Host "  Added $person to $Group"
    }
  }
}

function Test-Lockdown([string] $Url) {
  # This SharePoint feature can stop people who only have access to one list from using it through the panel.
  if (Get-PnPFeature -Scope Site | Where-Object { "$($_.DefinitionId)" -eq '7c637b23-06c4-472d-9a9a-7c762762c2c7' }) {
    $todo.Add("Only if ordinary users see errors in the panel: on $Url, turn off 'Limited-access user permission lockdown mode' in Site settings > Site collection features, or give everyone read access to the site.")
  }
}

function Add-TeamFlows([string] $Team, [string] $SiteUrl, [string] $ListUrl) {
  Set-FlowPackage "$($Team -replace ' ', '-')-Email-Users.zip" "$Team - send emails.zip" $SiteUrl $ListUrl
}

Start-Transcript -Path (Join-Path $PSScriptRoot 'setup-log.txt') -Append | Out-Null
try {
  Write-Host "`n$(if ($Update) { 'SUPPORT HUB UPDATE' } else { 'SUPPORT HUB SETUP' })" -ForegroundColor Cyan
  Write-Host 'Sign in as a Global Administrator when a browser window opens.'
  Write-Host 'Press Enter to accept a value shown in [brackets].'

  Assert-PowerShell

  $updateOnly = [bool] $Update

  if (-not $updateOnly) {
  Write-Step 'Your organisation'
  $tenant = Select-Tenant -Ask
  $entraTenant = if ($SharePoint -and $saved['EntraTenant']) { $saved['EntraTenant'] }
    else { Read-Answer 'EntraTenant' 'Microsoft 365 domain' '^[\w.-]+\.[\w.-]+$' "$tenant.onmicrosoft.com" }
  $hubUrl = "https://$tenant.sharepoint.com/sites/SupportHub"

  Write-Step 'Where each team''s list goes'
  Write-Host '  Type a site name (such as IT) or paste its address. A site that does not exist will be created.'
  Write-Host '  Press Enter to use the Support Hub site.'
  $sitePattern = "^([\w-]+|https://$tenant\.sharepoint\.com(/.*)?)$"
  $itUrl = Get-SiteAddress (Read-Answer 'ITSite' 'IT Support site' $sitePattern -Optional)
  $siteTeamUrl = Get-SiteAddress (Read-Answer 'SiteTeamSite' 'Site Team site' $sitePattern -Optional)

  Write-Step 'Emails and staff'
  $email = '[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+'
  $itEmail = Read-Answer 'ITSupportEmail' 'Email address that receives IT requests' "^$email$"
  $siteTeamEmail = Read-Answer 'SiteTeamEmail' 'Email address that receives Site Team requests' "^$email$"
  $people = "^$email(\s*[,;]\s*$email)*$"
  $itStaff = Read-Answer 'ITStaff' 'IT staff who manage requests: sign-in addresses, separated by commas (Enter to skip)' $people -Optional
  $siteTeamStaff = Read-Answer 'SiteTeamStaff' 'Site Team staff who manage requests (Enter to skip)' $people -Optional
  $website = Read-Answer 'Website' 'Site Team website, starting with https:// (Enter to skip)' '^https://\S+$' -Optional
  $logo = ''
  if (Confirm-Yes 'Choose a logo now? A file window opens. (N keeps the one you have)') { $logo = Select-Logo }
  if ($logo -and -not (Test-Path -LiteralPath $logo -PathType Leaf)) { Write-Host '  That file was not found, so the logo is unchanged.' -ForegroundColor Yellow; $logo = '' }
  Save-Answers

  Write-Host "`nReady to set up:" -ForegroundColor Cyan
  Write-Host "  Support Hub site     $hubUrl"
  Write-Host "  IT Support list on   $itUrl"
  Write-Host "  Site Team list on    $siteTeamUrl"
  Write-Host "  Emails to            $itEmail and $siteTeamEmail"
  Write-Host "  Logo                 $(if ($logo) { Split-Path $logo -Leaf } else { 'no change' })"
  if (-not (Confirm-Yes 'Is this right?')) { Write-Host 'Nothing was changed. Run the installer again to start over.'; return }

  }
  else {
    Write-Host 'This uploads the new version of the app and makes fresh copies of the flows to import. Your sites, lists, settings and logo are not touched.'
    $tenant = Select-Tenant
    $entraTenant = if ($saved['EntraTenant']) { $saved['EntraTenant'] } else { "$tenant.onmicrosoft.com" }
    Write-Host "Updating $tenant.sharepoint.com"
    Save-Answers
  }

  Write-Step $(if ($Update) { 'Step 1 of 4: PnP PowerShell' } else { 'Step 1 of 6: PnP PowerShell' })
  Install-PnP

  Write-Step $(if ($Update) { 'Step 2 of 4: App registration' } else { 'Step 2 of 6: App registration for this installer' })
  $clientId = Get-ClientId

  $adminUrl = "https://$tenant-admin.sharepoint.com"
  if (-not $updateOnly) {
  Write-Step 'Step 3 of 6: SharePoint sites'
  Connect-Site $adminUrl
  $titles = [ordered]@{ $hubUrl = 'Support Hub' }
  if (-not $titles.Contains($itUrl)) { $titles[$itUrl] = 'IT Support' }
  if (-not $titles.Contains($siteTeamUrl)) { $titles[$siteTeamUrl] = 'Site Team' }
  foreach ($url in $titles.Keys) {
    if (Find-Site $url) { Write-Host "  Found: $url"; continue }
    Write-Host "  Creating: $url"
    New-Site $titles[$url] $url
  }

  Write-Step 'Step 4 of 6: Lists, settings and staff'
  Connect-Site $hubUrl
  Write-Host '  Giving everyone read access to the Support Hub site...'
  $everyone = "c:0-.f|rolemanager|spo-grid-all-users/$(Get-PnPTenantId)"
  # The Support Hub site holds only settings and the logo, which everyone's panel needs to read.
  Set-PnPWebPermission -User $everyone -AddRole 'Read'
  Write-Host '  Checking the settings list...'
  $settingsList = Get-OrAddList 'Support Hub Settings' 'Lists/SupportHubSettings'
  if (@(Get-PnPField -List $settingsList | ForEach-Object InternalName) -notcontains 'SettingValue') {
    Add-PnPField -List $settingsList -DisplayName 'SettingValue' -InternalName 'SettingValue' -Type Text -AddToDefaultView | Out-Null
  }
  # Only owners can change the settings. Members and everyone else can read them.
  Set-PnPList -Identity $settingsList -BreakRoleInheritance -CopyRoleAssignments | Out-Null
  try { Set-PnPListPermission -Identity $settingsList -Group (Get-PnPGroup -AssociatedMemberGroup).Id -RemoveRole 'Edit' }
  catch { Write-Verbose 'Members already have no edit access.' }
  $logoUrl = ''
  if ($logo) {
    Invoke-Optional 'Logo: open the Support Hub panel, choose Customise (the paintbrush) and choose your logo there.' {
      (Get-PnPWeb).Lists.EnsureSiteAssetsLibrary() | Out-Null
      Invoke-PnPQuery
      # A new name each time, so nobody keeps seeing the old logo from their browser's cache.
      $logoName = "support-hub-logo-$(Get-Date -Format yyyyMMddHHmmss)$([IO.Path]::GetExtension($logo).ToLower())"
      Add-PnPFile -Path $logo -Folder 'SiteAssets' -NewFileName $logoName | Out-Null
      $script:logoUrl = "/sites/SupportHub/SiteAssets/$logoName"
      Write-Host "  Uploaded your logo"
    }
  }
  $entered = [ordered]@{
    ITSiteUrl = $itUrl; SiteTeamSiteUrl = $siteTeamUrl; ITSupportEmail = $itEmail; SiteTeamEmail = $siteTeamEmail
    SiteTeamUrl = $website; LogoUrl = $logoUrl; OrganisationName = ''; TrackRequests = ''
  }
  Write-Host '  Saving the settings...'
  $defaults = @{ OrganisationName = 'Support Hub'; TrackRequests = 'Yes' }
  $existing = @{}
  Get-PnPListItem -List $settingsList | ForEach-Object { $existing[$_['Title']] = $_ }
  foreach ($name in $entered.Keys) {
    $value = $entered[$name]
    if (-not $existing.ContainsKey($name)) {
      if (-not $value) { $value = "$($defaults[$name])" }
      Add-PnPListItem -List $settingsList -Values @{ Title = $name; SettingValue = $value } | Out-Null
    }
    # Settings that weren't asked about, or were left blank, keep whatever is in the list.
    elseif ($value -and $existing[$name]['SettingValue'] -ne $value) {
      Set-PnPListItem -List $settingsList -Identity $existing[$name].Id -Values @{ SettingValue = $value } | Out-Null
      Write-Host "  Updated setting: $name"
    }
  }

  # NotifiedVersion is used by the flows to remember what they have already emailed the user about.
  Connect-Site $itUrl
  Set-RequestList 'IT Support Requests' 'Lists/SupportHubRequests' @('Location', 'Priority', 'NotifiedVersion') ([ordered]@{
    Category = 'PC', 'Laptop', 'Internet connectivity', 'Blocked website', 'Audio Visual', 'Other'
    Equipment = 'Projector', 'Interactive screen', 'Speakers / sound system'
  }) 'IT Support Staff'
  Add-Staff 'IT Support Staff' $itStaff
  Add-TeamFlows 'IT Support' $itUrl 'Lists/SupportHubRequests'
  Test-Lockdown $itUrl

  Connect-Site $siteTeamUrl
  Set-RequestList 'Site Team Requests' 'Lists/SiteTeamRequests' @('Location', 'Priority', 'NotifiedVersion') ([ordered]@{
    Category = 'Repairs', 'Heating or lighting', 'Cleaning', 'Furniture or room set-up', 'Health and safety', 'Other'
  }) 'Site Team Staff'
  Add-Staff 'Site Team Staff' $siteTeamStaff
  Add-TeamFlows 'Site Team' $siteTeamUrl 'Lists/SiteTeamRequests'
  Test-Lockdown $siteTeamUrl

  }
  else {
    Write-Step 'Step 3 of 4: Flows for your sites'
    Invoke-Optional 'Flows: run the full installer (file 2) if you need them to import. Flows you have already imported keep working.' {
      $hubUrl = "https://$tenant.sharepoint.com/sites/SupportHub"
      Connect-Site $hubUrl
      $current = @{}
      Get-PnPListItem -List (Find-List 'Lists/SupportHubSettings').Id | ForEach-Object { $current["$($_['Title'])"] = "$($_['SettingValue'])" }
      $teams = @(@('IT Support', 'ITSiteUrl', 'Lists/SupportHubRequests'), @('Site Team', 'SiteTeamSiteUrl', 'Lists/SiteTeamRequests'))
      foreach ($team in $teams) {
        $teamUrl = if ($current[$team[1]]) { $current[$team[1]].TrimEnd('/') } else { $hubUrl }
        Connect-Site $teamUrl
        Add-TeamFlows $team[0] $teamUrl $team[2]
      }
      Write-Host '  Only import these if you have not already. Flows you imported before keep working.'
    }
  }

  Write-Step $(if ($Update) { 'Step 4 of 4: Upload the new version' } else { 'Step 5 of 6: Side panel in SharePoint' })
  Publish-App 'support-hub.sppkg'
  if (-not $updateOnly) {
  Invoke-Optional 'Side panel: in the App Catalog site, open the Tenant Wide Extensions list and check that SupportHubPanel is there and not disabled.' {
    $isPanel = { "$($_['TenantWideExtensionComponentId'])".Trim('{}') -eq $panelId }
    for ($try = 1; $try -le 20; $try++) {
      $extensions = "$((Find-List 'Lists/TenantWideExtensions').Id)"
      if ($extensions) { break }
      if ($try -eq 1) { Write-Host '  Waiting for the App Catalog to finish setting itself up...' }
      Start-Sleep -Seconds 15
    }
    if (-not $extensions) { throw 'The Tenant Wide Extensions list was not found.' }
    for ($try = 1; $try -le 3; $try++) {
      $extension = Get-PnPListItem -List $extensions | Where-Object $isPanel
      if ($extension) { break }
      Start-Sleep -Seconds 5
    }
    if (-not $extension) {
      Add-PnPListItem -List $extensions -Values @{
        Title = 'SupportHubPanel'
        TenantWideExtensionComponentId = $panelId
        TenantWideExtensionLocation = 'ClientSideExtension.ApplicationCustomizer'
        TenantWideExtensionComponentProperties = '{"siteUrl":"/sites/SupportHub"}'
        TenantWideExtensionSequence = 0
        TenantWideExtensionDisabled = $false
      } | Out-Null
    }
    Write-Host '  The Support tab will show on every modern SharePoint page.'
  }

  Write-Step 'Step 6 of 6: Permission to send email'
  Approve-Mail 'support-hub.sppkg'
  }

  Write-Host "`n$(if ($Update) { 'UPDATE FINISHED' } else { 'SETUP FINISHED' })" -ForegroundColor Green
  if ($todo.Count) {
    Write-Host 'Please do these by hand:' -ForegroundColor Yellow
    $todo | ForEach-Object { Write-Host "  - $_" }
  }
  if (-not $Update) { Write-Host 'Last step: import the two flows from the Flows folder, and turn them on. See the READ ME.' }
  Write-Host 'Changes can take up to 30 minutes to appear in SharePoint.'
}
catch {
  $failed = $true
  Write-Host "`nSETUP STOPPED: $($_.Exception.Message)" -ForegroundColor Red
  Write-Host 'Nothing you already had was removed. Fix the problem and run the installer again; it carries on from where it was.'
  Write-Host "Details are in Files\setup-log.txt."
}
finally {
  Clear-SignIn
  Stop-Transcript | Out-Null
}
# Tells the updater whether it worked.
if ($failed) { exit 1 }
