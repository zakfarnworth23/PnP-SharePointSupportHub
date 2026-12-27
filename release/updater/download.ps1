# Settings for every request to the releases site.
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
      Write-Host '  The connection dropped. Trying again...' -ForegroundColor Yellow
      # Some networks have trouble with TLS 1.3, which PowerShell 7 may choose. 1.2 is just as widely accepted.
      if ($PSVersionTable.PSVersion.Major -ge 6) { $web['SslProtocol'] = 'Tls12' }
      Start-Sleep -Seconds 3
    }
  }
}
