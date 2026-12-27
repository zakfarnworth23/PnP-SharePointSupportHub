# Installs or updates Support Hub. Run it with: irm __BASE_URL__/install.ps1 | iex
# It works in the PowerShell that comes with Windows. It asks for the releases password, then fetches and starts the updater.
& {
  $ErrorActionPreference = 'Stop'
  $ProgressPreference = 'SilentlyContinue'
  $baseUrl = '__BASE_URL__'
  $folder = $null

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

  function Find-PowerShell7 {
    $usual = "$env:ProgramFiles\PowerShell\7\pwsh.exe"
    if (Test-Path -LiteralPath $usual) { return $usual }
    $found = Get-Command pwsh -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return $found.Source }
  }

  try {
    Write-Host "`nSUPPORT HUB" -ForegroundColor Cyan
    $pwsh = Find-PowerShell7
    if (-not $pwsh) {
      Write-Host 'Installing PowerShell 7 from Microsoft...'
      try { winget install --id Microsoft.PowerShell --source winget | Out-Host } catch { }
      $pwsh = Find-PowerShell7
      if (-not $pwsh) { throw 'PowerShell 7 could not be found. Install it from the Microsoft Store, then run this again.' }
    }

    $folder = Join-Path ([IO.Path]::GetTempPath()) "support-hub-$([Guid]::NewGuid())"
    New-Item $folder -ItemType Directory | Out-Null
    $script = Join-Path $folder 'Update.ps1'
    for ($try = 1; ; $try++) {
      $typed = Read-Host 'Releases password' -AsSecureString
      $password = (New-Object System.Net.NetworkCredential('', $typed)).Password
      $authorization = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("releases:$password"))
      try {
        Invoke-WithRetry { Invoke-WebRequest "$baseUrl/Update.ps1" -Headers @{ Authorization = $authorization } -OutFile $script -UseBasicParsing }
        break
      }
      catch {
        $status = 0
        if ($_.Exception.Response) { $status = [int]$_.Exception.Response.StatusCode }
        if ($status -eq 503) { throw 'The releases site has no password set yet. Add RELEASES_PASSWORD in Vercel, then redeploy.' }
        if ($status -ne 401) { throw }
        if ($try -ge 3) { throw 'That password is not right. Run this again when you have the right one.' }
        Write-Host 'That password is not right. Try again.' -ForegroundColor Yellow
      }
    }

    # Handed over this way so that it isn't on a command line, where other programs could see it.
    $env:SUPPORT_HUB_AUTHORIZATION = $authorization
    & $pwsh -NoProfile -ExecutionPolicy Bypass -File $script
  }
  catch {
    Write-Host "`nSTOPPED: $(Get-Reason $_)" -ForegroundColor Red
  }
  finally {
    Remove-Item Env:SUPPORT_HUB_AUTHORIZATION -ErrorAction SilentlyContinue
    if ($folder -and (Test-Path -LiteralPath $folder)) { Remove-Item -LiteralPath $folder -Recurse -Force }
  }
}
