# Installs or updates the __PRODUCT_NAME__. Run it in PowerShell 7 with: irm __BASE_URL__/__SCRIPT__ | iex
# It asks for the releases password, then fetches Update.ps1 and runs it in PowerShell 7.
# On a PC without PowerShell 7, the one in Windows (5.1) can run this too, so keep this file to what 5.1 supports.
& {
  $ErrorActionPreference = 'Stop'
  $ProgressPreference = 'SilentlyContinue'
  $baseUrl = '__BASE_URL__'
  $folder = $null

__DOWNLOAD__

  function Find-PowerShell7 {
    $usual = "$env:ProgramFiles\PowerShell\7\pwsh.exe"
    if (Test-Path -LiteralPath $usual) { return $usual }
    $found = Get-Command pwsh -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return $found.Source }
  }

  try {
    Write-Host "`n$('__PRODUCT_NAME__'.ToUpper())" -ForegroundColor Cyan
    $pwsh = Find-PowerShell7
    if (-not $pwsh) {
      Write-Host 'Installing PowerShell 7 from Microsoft...'
      try { winget install --id Microsoft.PowerShell --source winget | Out-Host } catch { }
      $pwsh = Find-PowerShell7
      if (-not $pwsh) { throw 'PowerShell 7 could not be found. Install it from the Microsoft Store, then run this again.' }
    }

    $folder = Join-Path ([IO.Path]::GetTempPath()) "support-hub-$([Guid]::NewGuid())"
    New-Item $folder -ItemType Directory | Out-Null
    for ($try = 1; ; $try++) {
      $typed = Read-Host 'Releases password' -AsSecureString
      $password = (New-Object System.Net.NetworkCredential('', $typed)).Password
      $authorization = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("releases:$password"))
      try {
        foreach ($file in 'Update.ps1', 'Common.ps1') {
          Invoke-WithRetry { Invoke-WebRequest "$baseUrl/$file" -Headers @{ Authorization = $authorization } -OutFile (Join-Path $folder $file) @web }
        }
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
    & $pwsh -NoProfile -ExecutionPolicy Bypass -File (Join-Path $folder 'Update.ps1') -Product '__PRODUCT__'
  }
  catch {
    Write-Host "`nSTOPPED: $(Get-Reason $_)" -ForegroundColor Red
  }
  finally {
    Remove-Item Env:SUPPORT_HUB_AUTHORIZATION -ErrorAction SilentlyContinue
    if ($folder -and (Test-Path -LiteralPath $folder)) { Remove-Item -LiteralPath $folder -Recurse -Force }
  }
}
