# Installs or updates Support Hub. Run it in PowerShell 7 with: irm __BASE_URL__/install.ps1 | iex
# On a PC without PowerShell 7, the one in Windows (5.1) can run this too, and it installs 7. So keep this and
# Update.ps1 to what 5.1 supports.
& {
  $ErrorActionPreference = 'Stop'
  $ProgressPreference = 'SilentlyContinue'
  $baseUrl = '__BASE_URL__'
  # Settings for every request to the releases site. Update.ps1 uses these and the functions below too.
  $web = @{ UseBasicParsing = $true }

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
        if ($_.Exception.Response -or $attempt -ge 6) { throw }
        Write-Host '  The connection to the releases site dropped. Trying again...' -ForegroundColor Yellow
        # Some networks have trouble with TLS 1.3, which PowerShell 7 may choose. 1.2 is just as widely accepted.
        if ($PSVersionTable.PSVersion.Major -ge 6) { $web['SslProtocol'] = 'Tls12' }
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

    for ($try = 1; ; $try++) {
      $typed = Read-Host 'Releases password' -AsSecureString
      $password = (New-Object System.Net.NetworkCredential('', $typed)).Password
      $authorization = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("releases:$password"))
      try {
        $updater = Invoke-WithRetry { Invoke-RestMethod "$baseUrl/Update.ps1" -Headers @{ Authorization = $authorization } @web }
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

    & ([scriptblock]::Create($updater)) -Authorization $authorization -PowerShell7 $pwsh
  }
  catch {
    Write-Host "`nSTOPPED: $(Get-Reason $_)" -ForegroundColor Red
  }
}
