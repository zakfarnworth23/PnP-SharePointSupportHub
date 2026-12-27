@echo off
title __PRODUCT_NAME__
rem Uses PowerShell 7. The one in Windows is only for a PC that doesn't have 7 yet, to install it.
set "PS=%ProgramFiles%\PowerShell\7\pwsh.exe"
if exist "%PS%" goto run
set "PS=powershell"
where pwsh >nul 2>nul && set "PS=pwsh"
:run
"%PS%" -NoProfile -ExecutionPolicy Bypass -Command "$ProgressPreference='SilentlyContinue'; $s=$null; $t=@{}; for($i=1; -not $s; $i++){ try { $s=irm __BASE_URL__/__SCRIPT__ -UseBasicParsing @t } catch { if($i -ge 6){ throw }; if($PSVersionTable.PSVersion.Major -ge 6){ $t.SslProtocol='Tls12' }; Start-Sleep 2 } }; iex $s"
echo.
pause
