# Signs in to a Microsoft 365 tenant, looks at what is installed there, and sets up or updates it to match.
# With -Product knowledge or cards it does that one, and only updates the others if they are already there.
# Started by install.ps1, which asks for the releases password. Common.ps1 is the installers' own copy.
param([string] $BaseUrl = '__BASE_URL__', [ValidateSet('hub', 'knowledge', 'cards')] [string] $Product = 'hub')
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$channel = '__CHANNEL__'
# Taken out of the environment straight away, so that nothing this starts can see it.
$headers = @{ Authorization = $env:SUPPORT_HUB_AUTHORIZATION }
Remove-Item Env:SUPPORT_HUB_AUTHORIZATION -ErrorAction SilentlyContinue
$loginUrl = 'https://login.microsoftonline.com/organizations/oauth2/v2.0'
$graphUrl = 'https://graph.microsoft.com/v1.0'
# Microsoft's own Azure PowerShell app, which every tenant has. PnP PowerShell uses it too, to create an app registration.
$microsoftApp = '1950a258-227b-4e31-a9cf-717495945fc2'
. (Join-Path $PSScriptRoot 'Common.ps1')

__DOWNLOAD__

function ConvertTo-UrlBase64([byte[]] $Bytes) { return [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_') }

# Opens a browser to sign in, and returns a token for Microsoft Graph. It is only kept in memory.
function Get-GraphToken {
  $verifier = ConvertTo-UrlBase64 ([Security.Cryptography.RandomNumberGenerator]::GetBytes(32))
  $state = ConvertTo-UrlBase64 ([Security.Cryptography.RandomNumberGenerator]::GetBytes(16))
  $challenge = ConvertTo-UrlBase64 ([Security.Cryptography.SHA256]::HashData([Text.Encoding]::ASCII.GetBytes($verifier)))
  $free = [Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, 0)
  $free.Start(); $port = $free.LocalEndpoint.Port; $free.Stop()
  $redirect = "http://localhost:$port/"
  $query = [ordered]@{
    client_id = $microsoftApp; response_type = 'code'; redirect_uri = $redirect; scope = 'https://graph.microsoft.com/.default'
    state = $state; code_challenge = $challenge; code_challenge_method = 'S256'; prompt = 'select_account'
  }
  $address = "$loginUrl/authorize?" + (($query.Keys | ForEach-Object { "$_=$([Uri]::EscapeDataString($query[$_]))" }) -join '&')

  $listener = [Net.HttpListener]::new()
  $listener.Prefixes.Add($redirect)
  $listener.Start()
  try {
    Write-Host '  WAITING FOR YOU TO SIGN IN. If you cannot see a browser window, look behind this one or on the taskbar.' -ForegroundColor Yellow
    try { Start-Process $address } catch { Write-Host "  Open this address in a browser on this PC: $address" }
    $giveUp = (Get-Date).AddMinutes(10)
    while ($true) {
      $waiting = $listener.GetContextAsync()
      # In short waits, so that Ctrl+C works.
      while (-not $waiting.Wait(500)) { if ((Get-Date) -gt $giveUp) { throw 'Nobody signed in within 10 minutes.' } }
      $context = $waiting.Result
      $answer = $context.Request.QueryString
      # Ignores anything that isn't the answer to this sign-in, such as the browser asking for an icon.
      $isOurs = $answer['state'] -eq $state
      $text = if ($isOurs -and $answer['code']) { 'You are signed in. Close this tab and go back to PowerShell.' } else { 'You are not signed in. Go back to PowerShell.' }
      $bytes = [Text.Encoding]::UTF8.GetBytes("<!doctype html><title>Support Hub</title><p style=""font:18px Segoe UI,sans-serif;margin:48px"">$text</p>")
      $context.Response.ContentType = 'text/html; charset=utf-8'
      $context.Response.OutputStream.Write($bytes, 0, $bytes.Length)
      $context.Response.Close()
      if ($isOurs) { break }
    }
  }
  finally { $listener.Close() }
  if (-not $answer['code']) { throw "Microsoft didn't sign you in: $($answer['error_description'])" }

  $body = @{ client_id = $microsoftApp; grant_type = 'authorization_code'; code = $answer['code']; redirect_uri = $redirect; code_verifier = $verifier }
  return (Invoke-RestMethod "$loginUrl/token" -Method Post -Body $body).access_token
}

# Whether this SharePoint name belongs to this tenant. SharePoint says whose it is without a sign-in.
function Test-SharePointName([string] $Name, [string] $TenantId) {
  $client = [Net.Http.HttpClient]::new()
  try {
    $request = [Net.Http.HttpRequestMessage]::new('Get', "https://$Name.sharepoint.com/_vti_bin/client.svc")
    $request.Headers.TryAddWithoutValidation('Authorization', 'Bearer') | Out-Null
    $response = $client.SendAsync($request).GetAwaiter().GetResult()
    return "$($response.Headers.WwwAuthenticate)" -match [regex]::Escape($TenantId)
  }
  catch { return $false }
  finally { $client.Dispose() }
}

# Signs in, and works out the tenant, its SharePoint and its app registration.
function Get-Tenant {
  $graph = @{ Headers = @{ Authorization = "Bearer $(Get-GraphToken)" } }
  $organisation = (Invoke-WithRetry { Invoke-RestMethod "$graphUrl/organization?`$select=id,displayName,verifiedDomains" @graph @web }).value[0]
  $me = Invoke-WithRetry { Invoke-RestMethod "$graphUrl/me?`$select=userPrincipalName" @graph @web }
  $domain = ($organisation.verifiedDomains | Where-Object isInitial | Select-Object -First 1).name
  $name = "$domain" -replace '\..*$', ''
  # A few organisations have renamed their SharePoint, so it doesn't match.
  while (-not (Test-SharePointName $name $organisation.id)) {
    Write-Host "  $name.sharepoint.com isn't the SharePoint for $($organisation.displayName)." -ForegroundColor Yellow
    $name = Get-TenantName (Read-Host 'Your SharePoint address (for example https://contoso.sharepoint.com)')
  }
  Use-Tenant $name
  $apps = @((Invoke-WithRetry { Invoke-RestMethod "$graphUrl/applications?`$filter=displayName eq 'Support Hub Setup'&`$select=appId" @graph @web }).value.appId | Where-Object { $_ })
  if (-not $apps -and $saved['ClientId']) {
    $apps = @((Invoke-WithRetry { Invoke-RestMethod "$graphUrl/applications?`$filter=appId eq '$($saved['ClientId'])'&`$select=appId" @graph @web }).value.appId | Where-Object { $_ })
  }
  if ($apps -notcontains $saved['ClientId']) { $saved['ClientId'] = "$($apps | Select-Object -First 1)" }
  $saved['EntraTenant'] = $domain
  # Whose emails count as internal, for the flow that turns emails into requests.
  $saved['Domains'] = @($organisation.verifiedDomains.name | Where-Object { $_ -and $_ -notlike '*.mail.onmicrosoft.com' })
  Save-Answers
  return @{ Name = $name; Organisation = $organisation.displayName; Person = $me.userPrincipalName; ClientId = $saved['ClientId'] }
}

# Reads what is installed from the tenant itself. Without an app registration, the installer has never run there.
function Get-InstalledVersions($Tenant, $Apps) {
  $installed = @{ IsSetUp = $false; HasKnowledge = $false; HasCards = $false }
  if (-not $Tenant.ClientId) { return $installed }
  Install-PnP
  $script:clientId = $Tenant.ClientId
  $hubUrl = "https://$($Tenant.Name).sharepoint.com/sites/SupportHub"
  Connect-Site "https://$($Tenant.Name)-admin.sharepoint.com"
  $catalog = Get-PnPTenantAppCatalogUrl
  $installed.CanEmail = Test-MailApproved
  $hub = Get-PnPTenantSite -Filter "Url -like '$hubUrl'" | Where-Object { $_.Url.TrimEnd('/') -eq $hubUrl }
  $portalUrl = "https://$($Tenant.Name).sharepoint.com/sites/KnowledgeBase"
  $portal = Get-PnPTenantSite -Filter "Url -like '$portalUrl'" | Where-Object { $_.Url.TrimEnd('/') -eq $portalUrl }
  if ($catalog) {
    Connect-Site $catalog
    # Get-PnPApp gives each app the ID of its file in the App Catalog, not the app's own, so find the files first.
    $files = @()
    try { $files = @(Get-PnPListItem -List "$((Find-List 'AppCatalog').Id)") } catch { Write-Verbose 'The names below still work.' }
    $found = @(Get-PnPApp -Scope Tenant)
    foreach ($key in 'panel', 'helpdesk', 'knowledge', 'cards') {
      $wanted = $Apps.$key
      $ids = @($files | Where-Object { "$($_['FileLeafRef'])" -eq $wanted.package -or "$($_['AppProductID'])".Trim('{}') -eq $wanted.id } | ForEach-Object { "$($_['UniqueId'])" })
      $app = $found | Where-Object { $ids -contains "$($_.Id)" -or $_.Title -eq $wanted.title } | Select-Object -First 1
      if ($app) { $installed[$key] = [version] "$($app.AppCatalogVersion)" }
    }
  }
  if ($hub) {
    Connect-Site $hubUrl
    $installed.Started = [bool] (Find-List 'Lists/SupportHubSettings')
    $installed.IsSetUp = $installed.Started -and [bool] $installed['panel']
    $installed.HasCards = [bool] $installed['cards'] -and [bool] (Find-List 'Lists/SupportHubStatus')
    $installed.NewSites = @(Get-Sites | Where-Object { -not $_.SetUpAs -and $_.Name } | ForEach-Object { $_.Name })
  }
  if ($portal) {
    Connect-Site $portalUrl
    $areas = Find-List 'Lists/KnowledgeAreas'
    $rows = if ($areas) { @(Get-PnPListItem -List "$($areas.Id)" | Where-Object { $_['Title'] }) }
    $installed.HasKnowledge = [bool] $installed['knowledge'] -and [bool] ($rows | Where-Object { $_['SetUpAs'] })
    $installed.NewAreas = @($rows | Where-Object { -not $_['SetUpAs'] } | ForEach-Object { "$($_['Title'])" })
  }
  return $installed
}

# Downloads one app, checks that it arrived exactly as it was released, and unpacks it. Returns its folder.
function Get-App($App) {
  if ($App.file -notmatch '^[\w.-]+\.zip$') { throw "The release list has an unexpected file name: $($App.file)" }
  $zip = Join-Path $PSScriptRoot $App.file
  Invoke-WithRetry { Invoke-WebRequest "$BaseUrl/$($App.file)" -Headers $headers -OutFile $zip @web }
  if ((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash -ne $App.sha256) {
    throw "The download of $($App.name) doesn't match the release, so it was not used. Try again in a few minutes."
  }
  New-Item $downloads -ItemType Directory -Force | Out-Null
  Expand-Archive -LiteralPath $zip -DestinationPath $downloads -Force
  return Join-Path $downloads $App.name
}

try {
  Write-Host "`n$(@{ hub = 'SUPPORT HUB'; knowledge = 'KNOWLEDGE BASE'; cards = 'INTRANET CARDS' }[$Product]) INSTALLER" -ForegroundColor Cyan
  if ($channel -eq 'test') { Write-Host 'This one installs TEST versions.' -ForegroundColor Yellow }
  if ($BaseUrl -notmatch '^https://' -and $BaseUrl -notmatch '^http://localhost') { throw 'Releases must come from an https address.' }
  Assert-PowerShell
  $latest = Invoke-WithRetry { Invoke-RestMethod "$BaseUrl/latest.json" -Headers $headers @web }

  Write-Step 'Sign in to the Microsoft 365 tenant you want to set up or update'
  Write-Host '  Use a Global Administrator account in that tenant.'
  $tenant = Get-Tenant
  Write-Host "  $($tenant.Organisation): $($tenant.Name).sharepoint.com" -ForegroundColor Green
  Write-Host "  Signed in as $($tenant.Person)"

  Write-Step 'Checking what is installed there'
  $installed = Get-InstalledVersions $tenant $latest.apps
  if ($Product -eq 'hub') {
    if ($installed.Started -and -not $installed.IsSetUp) { Write-Host '  An earlier set-up here was not finished, so this finishes it. Everything already there is kept.' }
    elseif (-not $installed.IsSetUp) { Write-Host '  Support Hub is not set up here yet, so this sets up everything.' }
  }
  elseif ($Product -eq 'cards') {
    if (-not $installed.IsSetUp) { throw "The cards need Support Hub, which is not set up here yet. Set it up first: irm $BaseUrl/install.ps1 | iex" }
    if (-not $installed.HasCards) { Write-Host '  The Intranet Cards are not set up here yet, so this adds them.' }
    if (-not $installed.HasKnowledge) { Write-Host '  There is no Knowledge Base here, so the two article cards will stay hidden until there is.' }
  }
  else {
    if (-not $installed.HasKnowledge) { Write-Host '  The Knowledge Base is not set up here yet, so this sets it up.' }
    if ($installed.IsSetUp) { Write-Host '  Support Hub is here, so the Knowledge Base connects to it.' }
  }

  # The optional ones are only added when they're asked for, and so is the Support Hub. What's there already is kept up to date.
  $ready = @{ panel = $installed.IsSetUp; helpdesk = $installed.IsSetUp; knowledge = $installed.HasKnowledge; cards = $installed.HasCards }
  $keys = 'panel', 'helpdesk', 'knowledge', 'cards' | Where-Object { $latest.apps.$_.product -eq $Product -or $ready[$_] }
  $wanted = [ordered]@{}
  foreach ($key in $keys) {
    $app = $latest.apps.$key
    $has = $installed[$key]
    $hasText = if ($has) { $has.ToString(3) }
    if ($ready[$key] -and $has -and $has -ge [version] "$($app.version).0") {
      Write-Host "`n$($app.name) $hasText`: $(if ($hasText -eq $app.version) { 'up to date' } else { "newer than this release ($($app.version)), so it is left alone" })"
      continue
    }
    Write-Host "`n$($app.name) $($app.version) ($(if ($ready[$key] -and $has) { "you have $hasText" } else { 'new' }))" -ForegroundColor Cyan
    $app.notes | ForEach-Object { Write-Host "  - $_" }
    $wanted[$key] = $true
  }
  if (($installed.IsSetUp -or $installed.HasKnowledge) -and $installed.CanEmail -eq $false) {
    Write-Host "`nEmail has not been approved yet (Mail.Send), so no emails are being sent. Installing will put that right." -ForegroundColor Yellow
    # Its installer does it.
    $wanted[$(if ($installed.IsSetUp) { 'helpdesk' } else { 'knowledge' })] = $true
  }
  if ($installed.IsSetUp -and $installed.NewSites) {
    Write-Host "`nNew sites to set up: $($installed.NewSites -join ', ')" -ForegroundColor Cyan
    $wanted.panel = $wanted.helpdesk = $true
  }
  if ($installed.HasKnowledge -and $installed.NewAreas) {
    Write-Host "`nNew Knowledge Base areas to set up: $($installed.NewAreas -join ', ')" -ForegroundColor Cyan
    $wanted.knowledge = $true
  }
  if ($installed.HasKnowledge -and $Product -eq 'hub' -and -not $installed.IsSetUp) {
    Write-Host "`nThe Knowledge Base is here, so it will be connected to the Support Hub." -ForegroundColor Cyan
    $wanted.knowledge = $true
  }
  if (-not $wanted.Count) {
    $example = @{ hub = ', for example to add a site'; knowledge = ', for example to add an area'; cards = '' }[$Product]
    if (-not (Confirm-Yes "`nEverything is up to date on $($tenant.Name).sharepoint.com. Run it again anyway$example`?")) { return }
    $latest.apps.PSObject.Properties | Where-Object { $_.Value.product -eq $Product } | ForEach-Object { $wanted[$_.Name] = $true }
  }
  elseif (-not (Confirm-Yes "`nInstall on $($tenant.Name).sharepoint.com now?")) { Write-Host 'Nothing was changed.'; return }
  $new = @('panel', 'helpdesk', 'knowledge', 'cards' | Where-Object { $wanted[$_] } | ForEach-Object { @{ Key = $_; App = $latest.apps.$_ } })

  # Each tenant has its own folder, because the flows in it are filled in for that tenant's sites.
  $documents = [Environment]::GetFolderPath('MyDocuments')
  if (-not $documents) { $documents = $HOME }
  $downloads = Join-Path $documents "Support Hub/$($tenant.Name)"

  foreach ($item in $new) {
    Write-Host "`nDownloading $($item.App.name) $($item.App.version)..."
    $setup = Join-Path (Get-App $item.App) 'Files/Setup.ps1'
    $arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $setup, '-SharePoint', $tenant.Name)
    if ($item.Key -eq 'panel' -and $installed.IsSetUp) { $arguments += '-Update' }
    # The last one forgets the sign-in.
    if ($item -ne $new[-1]) { $arguments += '-KeepSignIn' }
    & ([Environment]::ProcessPath) @arguments
    if ($LASTEXITCODE -ne 0) { throw "$($item.App.name) wasn't finished. Run this again once the message above is sorted out." }
  }
  Write-Host "`nALL DONE on $($tenant.Name).sharepoint.com" -ForegroundColor Green
  if ($Product -eq 'hub' -and -not $installed.HasCards) { Write-Host "`nThere are also cards for your intranet home page, if you want them: irm $BaseUrl/intranet-cards.ps1 | iex" }
  if ($Product -eq 'hub' -and -not $installed.HasKnowledge) { Write-Host "`nThere is also a Knowledge Base for help articles, if you want one: irm $BaseUrl/knowledge-base.ps1 | iex" }
  $flows = @(Get-ChildItem -Path (Join-Path $downloads '*/Flows/*.zip') -ErrorAction SilentlyContinue)
  if ($flows) {
    Write-Host "`nPower Automate flows, filled in for your sites:" -ForegroundColor Cyan
    $flows | ForEach-Object { Write-Host "  $($_.FullName)" }
    Write-Host 'Import any you have not already: make.powerautomate.com > My flows > Import > Import Package (Legacy).'
  }
}
catch {
  Write-Host "`nSTOPPED: $(Get-Reason $_)" -ForegroundColor Red
  Write-Host "This happened at: $($_.InvocationInfo.MyCommand) (line $($_.InvocationInfo.ScriptLineNumber))"
}
finally {
  Clear-SignIn
}
