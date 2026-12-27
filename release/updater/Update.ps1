# Fetches the newest Support Hub versions and installs the ones you don't have.
# Started by install.ps1, which asks for the releases password.
param([string] $BaseUrl = '__BASE_URL__')
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$channel = '__CHANNEL__'
# Taken out of the environment straight away, so that nothing this starts can see it.
$headers = @{ Authorization = $env:SUPPORT_HUB_AUTHORIZATION }
Remove-Item Env:SUPPORT_HUB_AUTHORIZATION -ErrorAction SilentlyContinue
$settings = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Support Hub'
$documents = [Environment]::GetFolderPath('MyDocuments')
if (-not $documents) { $documents = $HOME }
$downloads = Join-Path $documents 'Support Hub'
$installedFile = Join-Path $settings 'installed.json'

# Every reason behind an error. "See inner exception" on its own doesn't help anyone.
function Get-Reason($ErrorRecord) {
  $reasons = @()
  for ($e = $ErrorRecord.Exception; $e; $e = $e.InnerException) {
    if ($reasons -notcontains $e.Message) { $reasons += $e.Message }
  }
  return $reasons -join ' '
}

# Tries again if the connection drops. An answer from the site, such as a wrong password, is passed straight on.
function Invoke-WithRetry([scriptblock] $Action) {
  for ($attempt = 1; ; $attempt++) {
    try { return & $Action }
    catch {
      if ($_.Exception.Response -or $attempt -ge 4) { throw }
      Write-Host '  The connection to the releases site dropped. Trying again...' -ForegroundColor Yellow
      Start-Sleep -Seconds 3
    }
  }
}

function Get-Installed {
  if (Test-Path -LiteralPath $installedFile) { return Get-Content -LiteralPath $installedFile -Raw | ConvertFrom-Json -AsHashtable }
  return @{}
}

# Downloads one app, checks that it arrived exactly as it was released, and unpacks it. Returns its folder.
function Get-App($App) {
  if ($App.file -notmatch '^[\w.-]+\.zip$') { throw "The release list has an unexpected file name: $($App.file)" }
  $zip = Join-Path ([IO.Path]::GetTempPath()) $App.file
  Invoke-WithRetry { Invoke-WebRequest "$BaseUrl/$($App.file)" -Headers $headers -OutFile $zip }
  $hash = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash
  if ($hash -ne $App.sha256) {
    Remove-Item -LiteralPath $zip
    throw "The download of $($App.name) doesn't match the release, so it was not used. Try again in a few minutes."
  }
  New-Item $downloads -ItemType Directory -Force | Out-Null
  Expand-Archive -LiteralPath $zip -DestinationPath $downloads -Force
  Remove-Item -LiteralPath $zip
  return Join-Path $downloads $App.name
}

try {
  Write-Host "`nSUPPORT HUB UPDATER" -ForegroundColor Cyan
  if ($channel -eq 'test') { Write-Host 'This one installs TEST versions.' -ForegroundColor Yellow }
  if ($BaseUrl -notmatch '^https://' -and $BaseUrl -notmatch '^http://localhost') { throw 'Releases must come from an https address.' }
  $latest = Invoke-WithRetry { Invoke-RestMethod "$BaseUrl/latest.json" -Headers $headers }
  $installed = Get-Installed

  $new = @()
  foreach ($key in 'panel', 'helpdesk') {
    $app = $latest.apps.$key
    if ($installed[$key] -eq $app.version) { Write-Host "`n$($app.name) $($app.version): up to date"; continue }
    Write-Host "`n$($app.name) $($app.version)$(if ($installed[$key]) { " (you have $($installed[$key]))" })" -ForegroundColor Cyan
    $app.notes | ForEach-Object { Write-Host "  - $_" }
    $new += @{ Key = $key; App = $app }
  }
  if (-not $new) {
    if ("$(Read-Host "`nEverything is up to date. Install again anyway? (Y/N)")".Trim() -notmatch '^y') { return }
    $new = 'panel', 'helpdesk' | ForEach-Object { @{ Key = $_; App = $latest.apps.$_ } }
  }
  elseif ("$(Read-Host "`nInstall now? (Y/N)")".Trim() -notmatch '^y') { Write-Host 'Nothing was changed.'; return }

  # The side panel has a longer set-up the first time, which also makes the sites, lists and settings.
  $isSetUp = $true
  if (-not $installed['panel']) {
    $isSetUp = "$(Read-Host 'Is Support Hub already set up on your SharePoint? (Y/N)')".Trim() -notmatch '^n'
  }

  foreach ($item in $new) {
    Write-Host "`nDownloading $($item.App.name) $($item.App.version)..."
    $folder = Get-App $item.App
    $setup = Join-Path $folder 'Files/Setup.ps1'
    $arguments = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $setup)
    if ($item.Key -eq 'panel' -and $isSetUp) { $arguments += '-Update' }
    & ([Environment]::ProcessPath) @arguments
    if ($LASTEXITCODE -ne 0) { throw "$($item.App.name) wasn't finished. Run this again once the message above is sorted out." }
    $installed[$item.Key] = $item.App.version
    New-Item $settings -ItemType Directory -Force | Out-Null
    $installed | ConvertTo-Json | Set-Content -LiteralPath $installedFile
  }
  Write-Host "`nALL DONE" -ForegroundColor Green
  $flows = @(Get-ChildItem -Path (Join-Path $downloads '*/Flows/*.zip') -ErrorAction SilentlyContinue)
  if ($flows) {
    Write-Host "`nPower Automate flows, filled in for your sites:" -ForegroundColor Cyan
    $flows | ForEach-Object { Write-Host "  $($_.FullName)" }
    Write-Host 'Import any you have not already: make.powerautomate.com > My flows > Import > Import Package (Legacy).'
  }
}
catch {
  Write-Host "`nUPDATE STOPPED: $(Get-Reason $_)" -ForegroundColor Red
  exit 1
}
