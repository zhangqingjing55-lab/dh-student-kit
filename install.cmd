@echo off
setlocal
set "DH_KIT_ACTION=install"
if /i "%~1"=="configure" set "DH_KIT_ACTION=configure"
if /i "%~1"=="uninstall" set "DH_KIT_ACTION=uninstall"
set "DH_KIT_ROOT=%~dp0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -Command "$ErrorActionPreference='Stop'; $dirs=@(Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*','HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*' -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -like '*DeepSeek*Harness*' } | ForEach-Object { $_.InstallLocation }); $dirs+=@(Get-Process -Name 'DeepSeek Harness' -ErrorAction SilentlyContinue | Where-Object { $_.Path } | ForEach-Object { Split-Path -Parent $_.Path }); $dirs+=(Join-Path $env:LOCALAPPDATA 'Programs\DeepSeek Harness'); $found=@($dirs | Where-Object { $_ -and (Test-Path -LiteralPath (Join-Path $_ 'DeepSeek Harness.exe')) } | ForEach-Object { Join-Path $_ 'resources\runtime\primary-runtime\dependencies\python\python.exe' } | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Sort-Object -Unique); if ($found.Count -ne 1) { throw 'Cannot locate a unique official DeepSeek Harness Desktop runtime. Open Desktop, check the installation and retry.' }; & $found[0] -I -B -X utf8 (Join-Path $env:DH_KIT_ROOT 'setup_kit.py') $env:DH_KIT_ACTION; exit $LASTEXITCODE"
set "RESULT=%ERRORLEVEL%"
if not defined DH_KIT_BATCH pause
exit /b %RESULT%
