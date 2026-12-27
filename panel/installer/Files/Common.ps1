# Used by Setup.ps1. The Support Hub panel and the Helpdesk each have a copy of this file.
$root = Split-Path $PSScriptRoot
# Kept for this Windows user rather than in the folder, so that every version of the installers finds the same answers.
$answersFolder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Support Hub'
$answersFile = Join-Path $answersFolder 'answers.json'
$failed = $false
$todo = [System.Collections.Generic.List[string]]::new()
$saved = @{}
$guid = '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$'

# Uses the saved answers, or the newest ones left in a Support Hub folder by an earlier version.
function Find-Answers {
  if (Test-Path $answersFile) { return $answersFile }
  $places = @($root, [Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'), (Join-Path $HOME 'Downloads'), (Split-Path $root), (Split-Path (Split-Path $root)))
  $places | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique |
    ForEach-Object { Get-ChildItem $_ -Filter 'answers.json' -File -Recurse -Depth 4 -ErrorAction SilentlyContinue } |
    Where-Object { $_.Directory.Name -eq 'Files' -and (Test-Path (Join-Path $_.DirectoryName 'Setup.ps1')) } |
    Sort-Object LastWriteTime -Descending | Select-Object -First 1 -ExpandProperty FullName
}
$found = Find-Answers
if ($found) { $saved = Get-Content -LiteralPath $found -Raw | ConvertFrom-Json -AsHashtable }

function Write-Step([string] $Text) { Write-Host "`n== $Text" -ForegroundColor Cyan }

function Save-Answers {
  New-Item $answersFolder -ItemType Directory -Force | Out-Null
  $saved | ConvertTo-Json | Set-Content -LiteralPath $answersFile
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

# Copies a flow into the Flows folder, pointed at this site, list and mailbox, ready to import.
function Set-FlowPackage([string] $Template, [string] $Name, [string] $SiteUrl, [string] $ListUrl, [string] $Mailbox) {
  $folder = Join-Path $root 'Flows'
  New-Item $folder -ItemType Directory -Force | Out-Null
  $package = Join-Path $folder $Name
  Copy-Item -LiteralPath (Join-Path $PSScriptRoot "flows/$Template") -Destination $package -Force
  $listId = (Find-List $ListUrl).Id
  Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::Open($package, 'Update')
  try {
    $entry = $zip.Entries | Where-Object Name -eq 'definition.json'
    $path = $entry.FullName
    $reader = [System.IO.StreamReader]::new($entry.Open())
    $json = $reader.ReadToEnd()
    $reader.Dispose()
    $json = $json -replace '"dataset":"https://[^"]*"', """dataset"":""$SiteUrl""" -replace '"table":"[^"]*"', """table"":""$listId"""
    $json = $json.Replace('YOURMAILBOX', $Mailbox)
    $entry.Delete()
    $writer = [System.IO.StreamWriter]::new($zip.CreateEntry($path).Open())
    $writer.Write($json)
    $writer.Dispose()
  }
  finally { $zip.Dispose() }
  Write-Host "  Ready to import: Flows\$Name"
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
    $clientId = Read-Answer 'ClientId' 'Client ID, if you already have one for PnP PowerShell (Enter to create one)' $guid -Optional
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

# Uploads an app to the App Catalog and turns it on for all sites.
function Publish-App([string] $FileName) {
  Connect-Site $adminUrl
  $catalog = Get-PnPTenantAppCatalogUrl
  while (-not $catalog) {
    Write-Host '  Your organisation has no App Catalog yet. Open SharePoint admin center > More features > Apps > Open. That creates it.'
    if (-not (Confirm-Yes 'Have you done that?')) { throw 'An App Catalog is needed. Create it, then run the installer again.' }
    $catalog = Get-PnPTenantAppCatalogUrl
  }
  Connect-Site $catalog
  Add-PnPApp -Path (Join-Path $PSScriptRoot $FileName) -Scope Tenant -Publish -SkipFeatureDeployment -Overwrite | Out-Null
  Write-Host '  Uploaded and turned on for all sites.'
}

# Removes the remembered sign-in, so that nobody else can use it on this PC.
function Clear-SignIn {
  if (-not $script:connectedTo) { return }
  try { Disconnect-PnPOnline -ClearPersistedLogin -WarningAction SilentlyContinue } catch { Write-Verbose 'Nothing to clear.' }
}

function Approve-Mail {
  $manual = 'Email permission: SharePoint admin center > Advanced > API access, then approve Mail.Send.'
  Invoke-Optional $manual {
    Connect-Site $adminUrl
    if (Get-PnPTenantServicePrincipalPermissionGrants | Where-Object { "$($_.Scope)" -split '\s+' -contains 'Mail.Send' }) {
      Write-Host '  Already approved.'
      return
    }
    $request = Get-PnPTenantServicePrincipalPermissionRequests | Where-Object Scope -eq 'Mail.Send' | Select-Object -First 1
    if (-not $request) { throw 'The request is not showing yet.' }
    Write-Host '  Emails are sent from the signed-in person''s own mailbox, which needs Mail.Send.'
    Write-Host '  SharePoint gives this to every SPFx add-in in your organisation, not only Support Hub.'
    if (Confirm-Yes 'Approve Mail.Send?') {
      Approve-PnPTenantServicePrincipalPermissionRequest -RequestId $request.Id -Force | Out-Null
      Write-Host '  Approved.'
    }
    else { $todo.Add($manual) }
  }
}
