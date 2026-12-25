@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo [build] 检查 ps2exe ...
powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)) { Install-PackageProvider -Name NuGet -Force -Scope CurrentUser | Out-Null }; if (-not (Get-Module -ListAvailable -Name ps2exe)) { Install-Module ps2exe -Scope CurrentUser -Force -AllowClobber -Repository PSGallery }"
if errorlevel 1 goto :err

echo [build] 编译无控制台安装程序 ...
powershell -NoProfile -ExecutionPolicy Bypass -Command "Invoke-ps2exe -inputFile '%~dp0TableFillerSetup.ps1' -outputFile '%~dp0TableFiller-Setup.exe' -noConsole -sta -iconFile '%~dp0TableFiller.ico' -title '表格批量填写工具 安装程序' -product '表格批量填写工具' -company 'findzhouqwq' -version '1.4.12.0'"
if errorlevel 1 goto :err

if not "%SIGN_PFX%"=="" goto :sign
if not "%SIGN_THUMBPRINT%"=="" goto :sign
echo [warn] 未设置签名证书，安装程序未签名，SmartScreen 可能拦截。
goto :done

:sign
echo [build] 对安装程序进行代码签名 ...
call "%~dp0sign-setup.bat" "%~dp0TableFiller-Setup.exe"
if errorlevel 1 goto :err

:done
echo.
echo [done] 已生成 installer\TableFiller-Setup.exe
exit /b 0

:err
echo.
echo [error] 编译失败。请确认已安装 PowerShell 5.1+ 并能访问 PowerShell Gallery。
exit /b 1
