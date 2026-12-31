# Used by Setup.ps1. The Support Hub panel, the Helpdesk and the Knowledge Base each have a copy of this file.
$root = Split-Path $PSScriptRoot
# Kept for this Windows user rather than in the folder, so that every version of the installers finds the same answers.
$answersFolder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Support Hub'
$failed = $false
$todo = [System.Collections.Generic.List[string]]::new()
$saved = @{}
$guid = '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$'

# Each tenant has its own answers, so that setting up a second one never uses the first one's.
$answersFile = ''

# The newest answers: from this version, from an earlier one, or left in a Support Hub folder by one earlier still.
function Find-Answers {
  $kept = Get-ChildItem $answersFolder -Filter 'answers*.json' -File -ErrorAction SilentlyContinue |
    Sort-Object @{ Expression = { $_.Name -ne 'answers.json' } }, LastWriteTime -Descending | Select-Object -First 1
  if ($kept) { return $kept.FullName }
  $places = @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'), (Join-Path $HOME 'Downloads'))
  # Next to this installer too, but not when the updater runs this from a temporary folder.
  if ((Split-Path $PSScriptRoot -Leaf) -eq 'Files') { $places += $root, (Split-Path $root), (Split-Path (Split-Path $root)) }
  $places | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique |
    ForEach-Object { Get-ChildItem $_ -Filter 'answers.json' -File -Recurse -Depth 4 -ErrorAction SilentlyContinue } |
    Where-Object { $_.Directory.Name -eq 'Files' -and (Test-Path (Join-Path $_.DirectoryName 'Setup.ps1')) } |
    Sort-Object LastWriteTime -Descending | Select-Object -First 1 -ExpandProperty FullName
}
$found = Find-Answers
if ($found) { $saved = Get-Content -LiteralPath $found -Raw | ConvertFrom-Json -AsHashtable }

# contoso, from contoso, contoso.sharepoint.com or the address of any page there.
function Get-TenantName([string] $Text) { return [regex]::Match($Text.Trim(), '^(?:https://)?([\w-]+)').Groups[1].Value.ToLower() -replace '-(admin|my)$', '' }

# Switches to one tenant's answers. Answers from another tenant are not carried over.
function Use-Tenant([string] $Name) {
  $script:answersFile = Join-Path $answersFolder "answers-$Name.json"
  # Earlier versions kept one file, whichever tenant it was for.
  foreach ($file in $script:answersFile, (Join-Path $answersFolder 'answers.json')) {
    if ((Get-TenantName "$($script:saved['Tenant'])") -eq $Name) { break }
    $script:saved = if (Test-Path -LiteralPath $file) { Get-Content -LiteralPath $file -Raw | ConvertFrom-Json -AsHashtable } else { @{} }
  }
  if ((Get-TenantName "$($script:saved['Tenant'])") -ne $Name) { $script:saved = @{} }
  $script:saved['Tenant'] = $Name
}

# The tenant to set up: the one the updater signed in to, or else the one in the answers. With -Ask, or if this PC has set
# up more than one, it asks.
function Select-Tenant([switch] $Ask) {
  if ($SharePoint) { Use-Tenant $SharePoint; return $SharePoint }
  $several = @(Get-ChildItem $answersFolder -Filter 'answers-*.json' -File -ErrorAction SilentlyContinue).Count -gt 1
  $before = "$($saved['Tenant'])"
  $answer = $before
  if ($Ask -or $several -or -not $before) {
    $answer = Read-Answer 'Tenant' 'SharePoint name or address (for contoso.sharepoint.com, type contoso)' '^(https://)?[\w-]+(\.sharepoint\.com.*)?/?$'
    $saved['Tenant'] = $before
  }
  $name = Get-TenantName $answer
  Use-Tenant $name
  return $name
}

function Write-Step([string] $Text) { Write-Host "`n== $Text" -ForegroundColor Cyan }

function Save-Answers {
  New-Item $answersFolder -ItemType Directory -Force | Out-Null
  $script:saved | ConvertTo-Json | Set-Content -LiteralPath $answersFile
}

# Asks a question. Enter keeps the value in [brackets]; typing none clears an optional one.
function Read-Answer([string] $Key, [string] $Question, [string] $Pattern, [string] $Default, [switch] $Optional) {
  if ($saved.ContainsKey($Key)) { $Default = $saved[$Key] }
  $prompt = if ($Default) { "$Question [$Default]" } else { $Question }
  while ($true) {
    $answer = "$(Read-Host $prompt)".Trim()
    if ($answer -eq '') { $answer = $Default }
    if ($Optional -and $answer -eq 'none') { $answer = '' }
    if (($Optional -and $answer -eq '') -or $answer -match $Pattern) { $saved[$Key] = $answer; return $answer }
    Write-Host '  That does not look right. Please try again.' -ForegroundColor Yellow
  }
}

function Confirm-Yes([string] $Question) { return "$(Read-Host "$Question (Y/N)")".Trim() -match '^y' }

# A step that can be done by hand if it fails, so the rest of the setup still finishes.
function Invoke-Optional([string] $Manual, [scriptblock] $Action) {
  try { & $Action }
  catch {
    Write-Host "  This step didn't work: $($_.Exception.Message)" -ForegroundColor Yellow
    $todo.Add($Manual)
  }
}

# Accepts a short name (IT) or the address of any page on the site.
function Get-SiteAddress([string] $Text) {
  if ($Text -eq '') { return $hubUrl }
  if ($Text -match '^[\w-]+$') { return "https://$tenant.sharepoint.com/sites/$Text" }
  $address = [regex]::Match($Text, '^https://[^/]+(/(sites|teams)/[^/?#]+)?').Value
  if (([uri] $address).Host -ne "$tenant.sharepoint.com") { throw "$address is not in $tenant.sharepoint.com" }
  return $address
}

$connectedTo = ''
$rememberSignIn = $true
$signedIn = $false
function Connect-Site([string] $Url) {
  # Already signed in to this site, so there is no need to ask again.
  if ($script:connectedTo -eq $Url) { return }
  $script:connectedTo = ''
  Write-Host "  Connecting to $Url"
  if (-not $script:signedIn) { Write-Host '  WAITING FOR YOU TO SIGN IN. If you cannot see a browser window, look behind this one or on the taskbar.' -ForegroundColor Yellow }
  for ($try = 1; ; $try++) {
    try {
      # Remembering the sign-in means only one browser window, instead of one for every site.
      Connect-PnPOnline -Url $Url -ClientId $clientId -Interactive -PersistLogin:$script:rememberSignIn -WarningAction SilentlyContinue
      Get-PnPWeb | Out-Null
      $script:connectedTo = $Url
      $script:signedIn = $script:rememberSignIn
      return
    }
    catch {
      # Some PCs can't store a sign-in, so carry on without that.
      $script:rememberSignIn = $false
      # New sites and new app registrations can take a minute or two to work.
      if ($try -ge 6) { throw "Couldn't open $Url. Check that you are an owner of this site. $($_.Exception.Message)" }
      Write-Host "  Waiting for $Url ..."
      Start-Sleep -Seconds 20
    }
  }
}

# Adds the columns for the other people involved in a request, and for matching emails to it. Both installers call this, for every site.
function Add-EmailColumns([string] $ListId) {
  $columns = @(Get-PnPField -List $ListId | ForEach-Object InternalName)
  if ($columns -notcontains 'Cc') {
    Add-PnPFieldFromXml -List $ListId -FieldXml '<Field Type="Note" Name="Cc" StaticName="Cc" DisplayName="Copied in" NumLines="3" RichText="FALSE" />' | Out-Null
  }
  if ($columns -notcontains 'ConversationId') { Add-PnPField -List $ListId -DisplayName 'ConversationId' -InternalName 'ConversationId' -Type Text | Out-Null }
  # The Knowledge Base articles that the Helpdesk has sent, if that is installed.
  if ($columns -notcontains 'Articles') {
    Add-PnPFieldFromXml -List $ListId -FieldXml '<Field Type="Note" Name="Articles" StaticName="Articles" DisplayName="Articles" NumLines="3" RichText="FALSE" />' | Out-Null
  }
  # Who a request is for, until it has been handed over to them, and who raised it for them.
  foreach ($name in 'OnBehalfOf', 'RaisedBy') {
    if ($columns -notcontains $name) { Add-PnPField -List $ListId -DisplayName $name -InternalName $name -Type Text | Out-Null }
  }
  # When the team first answered, for the times on the intranet cards.
  if ($columns -notcontains 'FirstReply') {
    Add-PnPFieldFromXml -List $ListId -FieldXml '<Field Type="DateTime" Name="FirstReply" StaticName="FirstReply" DisplayName="First answered" Format="DateTime" />' | Out-Null
  }
  Set-PnPField -List $ListId -Identity 'ConversationId' -Values @{ Indexed = $true } | Out-Null
}

# Finds a list by its address, for example Lists/SupportHubRequests. Returns nothing if there isn't one.
# (Get-PnPList -Identity can stop with an error when a list doesn't exist, so this looks through them all.)
function Find-List([string] $Url) {
  return Get-PnPList | Where-Object { $_.RootFolder.ServerRelativeUrl -like "*/$Url" } | Select-Object -First 1
}

# Returns the list's ID, creating the list first if needed.
function Get-OrAddList([string] $Title, [string] $Url) {
  $list = Find-List $Url
  if ($list) { Write-Host "  Kept existing list: $Title"; return "$($list.Id)" }
  New-PnPList -Title $Title -Url $Url -Template GenericList | Out-Null
  for ($try = 1; $try -le 10; $try++) {
    $list = Find-List $Url
    if ($list) { Write-Host "  Created list: $Title"; return "$($list.Id)" }
    Start-Sleep -Seconds 3
  }
  throw "The list '$Title' was created but SharePoint isn't showing it yet. Wait a minute and run the installer again."
}

# The end of the addresses of a site's lists. The apps work it out in the same way.
function Get-SiteKey([string] $SetUpAs) { return ($SetUpAs.ToLowerInvariant() -replace '[^a-z0-9]+', '-').Trim('-') }

# The rows of the Support Hub Sites list. Main is the first site, whose lists are the original ones. The installer fills in
# SetUpAs once a site's lists are ready, and its lists and groups keep that name even if the site is renamed.
function Get-Sites {
  $list = Find-List 'Lists/SupportHubSites'
  if (-not $list) { return @{ Id = 0; Name = ''; SetUpAs = 'Main'; Key = ''; Label = ''; Path = ''; ITEmail = ''; SiteTeamEmail = '' } }
  Get-PnPListItem -List "$($list.Id)" | ForEach-Object {
    $setUpAs = "$($_['SetUpAs'])".Trim()
    $key = if ($setUpAs -and $setUpAs -ne 'Main') { Get-SiteKey $setUpAs } else { '' }
    @{
      Id = $_['ID'] ?? $_.Id; Name = "$($_['Title'])".Trim(); SetUpAs = $setUpAs; Key = $key
      # What goes on the end of the names and the addresses of its lists.
      Label = $(if ($key) { " - $setUpAs" } else { '' }); Path = $(if ($key) { "-$key" } else { '' })
      ITEmail = "$($_['ITSupportEmail'])".Trim(); SiteTeamEmail = "$($_['SiteTeamEmail'])".Trim()
    }
  }
}

# Copies a flow into the Flows folder, pointed at this site, list and mailbox, ready to import. $Site is a row from Get-Sites.
# On the first site's, Others can have the names of the other sites. NoNewRequests is for a site without a mailbox of its own,
# because nothing in an email says which site it's about.
function Set-FlowPackage([string] $Team, [string] $Template, [string] $Kind, [string] $SiteUrl, [string] $ListUrl, [string] $Mailbox, $Site) {
  $folder = Join-Path $root 'Flows'
  New-Item $folder -ItemType Directory -Force | Out-Null
  $name = "$Team$($Site.Label) - $Kind.zip"
  $package = Join-Path $folder $name
  Copy-Item -LiteralPath (Join-Path $PSScriptRoot "flows/$Template") -Destination $package -Force
  $listId = (Find-List "$ListUrl$($Site.Path)").Id
  Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::Open($package, 'Update')
  try {
    foreach ($entry in @($zip.Entries | Where-Object Name -in 'definition.json', 'manifest.json')) {
      $path = $entry.FullName
      $reader = [System.IO.StreamReader]::new($entry.Open())
      $json = $reader.ReadToEnd()
      $reader.Dispose()
      $json = $json -replace '"dataset":"https://[^"]*"', """dataset"":""$SiteUrl""" -replace '"table":"[^"@]*"', """table"":""$listId"""
      # In the flow for the team's emails, these are in steps of their own.
      $domains = @(if ($saved['Domains']) { $saved['Domains'] } elseif ($Mailbox) { ($Mailbox -split '@')[-1] })
      $json = $json.Replace('https://YOURTENANT.sharepoint.com/sites/SupportHub', $SiteUrl)
      $json = $json.Replace('"YOURDOMAIN"', (($domains | ForEach-Object { $_ | ConvertTo-Json }) -join ','))
      $json = $json.Replace('YOURMAILBOX', $Mailbox)
      if ($Site.Key) {
        # The site's name is in the subject of its emails, so that two sites can share a mailbox.
        $text = ($Site.Name | ConvertTo-Json).Trim('"')
        $json = $json.Replace("getByTitle('$Team Requests')", "getByTitle('$Team Requests$($Site.Label)')").Replace("[$Team #", "[$Team $text #")
        $json = $json.Replace("getByName('$Team Staff')", "getByName('$Team Staff$($Site.Label)')")
        $json = $json.Replace('"inputs":"","description":"Leave this empty', """inputs"":""$text"",""description"":""Leave this empty""".TrimEnd('"'))
        if ($Site.NoNewRequests) { $json = $json.Replace('"inputs":"Yes","description":"Yes or No', '"inputs":"No","description":"Yes or No') }
        $json = $json -replace '"displayName":"(Support Hub - [^"]*)"', """displayName"":""`$1$($Site.Label)"""
      }
      elseif ($Site.Others) {
        # The first site's name isn't in its subjects, so its flow has to leave the other sites' emails alone.
        $subject = "toLower(coalesce(triggerOutputs()?['body/subject'],''))"
        $tests = ($Site.Others | ForEach-Object { ",contains($subject,' $(($_.ToLowerInvariant() | ConvertTo-Json).Trim('"').Replace("'", "''")) #')" }) -join ''
        $json = $json.Replace('"inputs":false,"description":"The installer', """inputs"":""@or(false$tests)"",""description"":""The installer""".TrimEnd('"'))
      }
      $entry.Delete()
      $writer = [System.IO.StreamWriter]::new($zip.CreateEntry($path).Open())
      $writer.Write($json)
      $writer.Dispose()
    }
  }
  finally { $zip.Dispose() }
  Write-Host "  Ready to import: Flows\$name"
}

function Set-HubSetting([string] $Name, [string] $Value) {
  $item = Get-PnPListItem -List $settingsList | Where-Object { $_['Title'] -eq $Name } | Select-Object -First 1
  if (-not $item) { Add-PnPListItem -List $settingsList -Values @{ Title = $Name; SettingValue = $Value } | Out-Null }
  elseif ($item['SettingValue'] -ne $Value) { Set-PnPListItem -List $settingsList -Identity $item.Id -Values @{ SettingValue = $Value } | Out-Null }
}

function Assert-PowerShell {
  if ($PSVersionTable.PSVersion -lt [version] '7.6') {
    throw "PowerShell 7.6 or newer is needed (this is $($PSVersionTable.PSVersion)). Run this in a command window, then start again:  winget upgrade --id Microsoft.PowerShell"
  }
}

function Install-PnP {
  $module = Get-Module PnP.PowerShell -ListAvailable | Sort-Object Version -Descending | Select-Object -First 1
  if (-not $module -or $module.Version -lt [version] '3.0') {
    Write-Host '  Installing the PnP.PowerShell module for your account...'
    Install-Module PnP.PowerShell -Scope CurrentUser -Force -AllowClobber -Repository PSGallery
  }
  Import-Module PnP.PowerShell
}

# Finds or creates the app registration that PnP PowerShell signs in with, and returns its client ID.
function Get-ClientId {
  $clientId = $saved['ClientId']
  if (-not $clientId) {
    Write-Host '  PnP PowerShell signs in through an app registration in your own Microsoft Entra ID.'
    # The updater has already looked for one.
    if (-not $SharePoint) { $clientId = Read-Answer 'ClientId' 'Client ID, if you already have one for PnP PowerShell (Enter to create one)' $guid -Optional }
    if (-not $clientId) {
      Write-Host '  Creating "Support Hub Setup". Sign in, then sign in again and choose Accept.'
      try {
        $result = Register-PnPEntraIDAppForInteractiveLogin -ApplicationName 'Support Hub Setup' -Tenant $entraTenant -SharePointDelegatePermissions 'AllSites.FullControl'
        $clientId = "$($result | ForEach-Object { $_.PSObject.Properties['AzureAppId/ClientId'] } | ForEach-Object Value | Select-Object -Last 1)"
      }
      catch { Write-Host "  It couldn't be created automatically: $($_.Exception.Message)" -ForegroundColor Yellow }
      if (-not $clientId) {
        Write-Host '  Find it at https://entra.microsoft.com > App registrations > All applications > Support Hub Setup.'
        $clientId = Read-Answer 'ClientId' 'Copy its Application (client) ID here' $guid
      }
    }
    $saved['ClientId'] = $clientId
    Save-Answers
  }
  Write-Host "  Client ID: $clientId"
  return $clientId
}

# The address of the App Catalog. If there isn't one, asks for it to be created and waits until SharePoint shows it.
function Get-Catalog {
  Connect-Site $adminUrl
  $catalog = Get-PnPTenantAppCatalogUrl
  while (-not $catalog) {
    Write-Host '  Your organisation has no App Catalog yet. Open SharePoint admin center > More features > Apps > Open. That creates it.'
    Write-Host "  The admin center is at $adminUrl"
    if (-not (Confirm-Yes 'Have you done that?')) { throw 'An App Catalog is needed. Create it, then run the installer again.' }
    Write-Host '  Waiting for SharePoint to show it. This can take a few minutes, and carries on by itself...'
    for ($try = 1; -not $catalog -and $try -le 40; $try++) {
      if ($try -gt 1) { Start-Sleep -Seconds 30 }
      # Reconnects each time, because PnP keeps the first answer for as long as it is connected.
      try {
        Connect-PnPOnline -Url $adminUrl -ClientId $clientId -Interactive -PersistLogin:$script:rememberSignIn -WarningAction SilentlyContinue
        $catalog = Get-PnPTenantAppCatalogUrl
      }
      catch { Write-Verbose 'Asks again next time.' }
      if (-not $catalog -and $try % 4 -eq 0) { Write-Host "  Still waiting ($($try / 2) min)..." }
    }
  }
  return $catalog
}

# Uploads an app to the App Catalog and turns it on for all sites.
function Publish-App([string] $FileName) {
  $catalog = Get-Catalog
  for ($try = 1; ; $try++) {
    try {
      Connect-Site $catalog
      # The upload looks the address up again from here. A new App Catalog doesn't know its own address for a while.
      if (-not (Get-PnPTenantAppCatalogUrl)) { throw 'The new App Catalog is not ready yet.' }
      Add-PnPApp -Path (Join-Path $PSScriptRoot $FileName) -Scope Tenant -Publish -SkipFeatureDeployment -Overwrite | Out-Null
      break
    }
    catch {
      if ($_.Exception.Message -notmatch 'webFullUrl|catalog|not found|not exist|unavailable|40[34]|50[0-9]') { throw }
      if ($try -ge 40) { throw "The App Catalog still isn't ready after 20 minutes. Try again in an hour. $($_.Exception.Message)" }
      if ($try -eq 1) { Write-Host '  The App Catalog is not ready for apps yet. Waiting for it, which can take a few minutes if it is new...' }
      elseif ($try % 4 -eq 0) { Write-Host "  Still waiting ($($try / 2) min)..." }
      # A new connection, because PnP keeps the first answer for as long as it is connected.
      $script:connectedTo = ''
      Start-Sleep -Seconds 30
    }
  }
  Write-Host '  Uploaded and turned on for all sites.'
}

# Removes the remembered sign-in, so that nobody else can use it on this PC.
function Clear-SignIn {
  # The updater runs another installer after this one, which can use the same sign-in.
  if (-not $script:connectedTo -or ($KeepSignIn -and -not $failed)) { return }
  try { Disconnect-PnPOnline -ClearPersistedLogin -WarningAction SilentlyContinue } catch { Write-Verbose 'Nothing to clear.' }
}

# True or false, or nothing if SharePoint won't say. On some tenants it only answers "Unknown Error".
function Test-MailApproved([string] $Scope = 'Mail.Send') {
  for ($try = 1; $try -le 2; $try++) {
    try { return [bool] (Get-PnPTenantServicePrincipalPermissionGrants | Where-Object { "$($_.Scope)" -split '\s+' -contains $Scope }) }
    catch { if ($try -eq 1) { Start-Sleep -Seconds 3 } }
  }
}

# Lets the apps send email. Uploading an app asks SharePoint for this, but a new tenant can be slow to show the request, or
# lose it, so this waits and then uploads the app again.
function Approve-Mail([string] $FileName, [string[]] $Scopes = @('Mail.Send', 'Mail.Send.Shared')) {
  $manual = 'Email permission: SharePoint admin center > Advanced > API access, then approve ' + ($Scopes -join ' and ') + '. If it is not there, run this again.'
  Invoke-Optional $manual {
    Connect-Site $adminUrl
    $known = @{}
    foreach ($scope in $Scopes) { $known[$scope] = Test-MailApproved $scope }
    $wanted = @($Scopes | Where-Object { -not $known[$_] })
    if (-not $wanted) { Write-Host '  Already approved.'; return }
    Write-Host '  Mail.Send lets the apps send email as the person signed in. Without it, no emails are sent.'
    if ($Scopes -contains 'Mail.Send.Shared') { Write-Host '  Mail.Send.Shared lets staff send from their team''s address, but only if Exchange allows them to.' }
    Write-Host '  SharePoint gives these to every SPFx add-in in your organisation, not only Support Hub.'
    if (-not (Confirm-Yes "Approve $($wanted -join ' and ')?")) { $todo.Add($manual); return }
    # What SharePoint gives the permission to. It can be turned off, or not made yet.
    if (-not (Get-PnPTenantServicePrincipal).AccountEnabled) { Enable-PnPTenantServicePrincipal -Force | Out-Null }
    for ($try = 1; $wanted; $try++) {
      foreach ($scope in $wanted) {
        $request = Get-PnPTenantServicePrincipalPermissionRequests | Where-Object Scope -eq $scope | Select-Object -First 1
        if ($request) {
          Approve-PnPTenantServicePrincipalPermissionRequest -RequestId $request.Id -Force | Out-Null
          Write-Host "  Approved $scope."
          $wanted = @($wanted | Where-Object { $_ -ne $scope })
        }
      }
      if (-not $wanted) { break }
      # Nothing is waiting to be approved, so it probably has been already.
      if ($wanted | Where-Object { $null -eq $known[$_] }) { throw "SharePoint won't say whether $($wanted -join ' and ') is approved, so check it." }
      if ($try -ge 24) { throw "SharePoint is not showing the request for $($wanted -join ' and ')." }
      if ($try -eq 1) { Write-Host '  Waiting for SharePoint to show the request. This can take a few minutes...' }
      if ($try -eq 6) {
        Write-Host '  Uploading the app again, so that SharePoint asks again...'
        Publish-App $FileName
        Connect-Site $adminUrl
      }
      Start-Sleep -Seconds 10
    }
    Write-Host '  Close any open SharePoint tabs, and allow a few minutes before you send a test.'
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
    # [string] matters: PnP sends the wrong thing for text that comes straight from ConvertTo-Json.
    $body = [string] (@{ request = $request } | ConvertTo-Json)
    $site = Invoke-PnPSPRestMethod -Method Post -Url '/_api/SPSiteManager/create' -Content $body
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

function Get-Everyone { return "c:0-.f|rolemanager|spo-grid-all-users/$(Get-PnPTenantId)" }

function Test-Group([string] $Name) { return [bool] (Get-PnPGroup | Where-Object Title -eq $Name) }

function Add-Staff([string] $Group, [string] $People) {
  foreach ($person in ($People -split '[,;]' | ForEach-Object Trim | Where-Object { $_ })) {
    Invoke-Optional "Staff: add $person to the $Group group on that team's site." {
      Add-PnPGroupMember -LoginName $person -Group $Group
      Write-Host "  Added $person to $Group"
    }
  }
}

# Everyone can read these lists, but only owners can change them.
function Set-OwnersOnly([string] $ListId) {
  Set-PnPList -Identity $ListId -BreakRoleInheritance -CopyRoleAssignments | Out-Null
  try { Set-PnPListPermission -Identity $ListId -Group (Get-PnPGroup -AssociatedMemberGroup).Id -RemoveRole 'Edit' }
  catch { Write-Verbose 'Members already have no edit access.' }
}

# Adds the columns that a list doesn't have yet, from their XML, and shows them all.
function Add-Columns([string] $ListId, [System.Collections.IDictionary] $Columns) {
  $existing = @(Get-PnPField -List $ListId | ForEach-Object InternalName)
  $added = $false
  foreach ($name in $Columns.Keys) {
    if ($existing -contains $name) { continue }
    $type, $label, $inside = $Columns[$name]
    Add-PnPFieldFromXml -List $ListId -FieldXml "<Field Type=""$type"" Name=""$name"" StaticName=""$name"" DisplayName=""$label"" $(if ($type -eq 'Note') { 'NumLines="6" RichText="FALSE"' })>$inside</Field>" | Out-Null
    $added = $true
  }
  if ($added) {
    $view = Get-PnPView -List $ListId | Where-Object DefaultView | Select-Object -First 1
    if ($view) { Set-PnPView -List $ListId -Identity $view.Id -Fields (@('LinkTitle') + @($Columns.Keys)) | Out-Null }
  }
}

# Asks an optional question whose answer isn't kept for next time.
function Read-Once([string] $Question, [string] $Pattern) {
  while ($true) {
    $answer = "$(Read-Host $Question)".Trim()
    if (-not $answer -or $answer -match $Pattern) { return $answer }
    Write-Host '  That does not look right. Please try again.' -ForegroundColor Yellow
  }
}
