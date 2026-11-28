@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
set "quiet="
set "action=install"
if /i "%~1"=="/quiet" set "quiet=1"
if /i "%~2"=="/quiet" set "quiet=1"
if /i "%~1"=="/uninstall" set "action=uninstall"
set "id=MuJian.PowerPoint"
set "cls={0690D7F4-D606-4C02-9A0B-1F1E8B4658B0}"
set "owner=MuJianPowerPointOwner"
set "prog=HKCU\Software\Classes\MuJian.PowerPoint"
set "class=HKCU\Software\Classes\CLSID\%cls%"
set "entry=HKCU\Software\Microsoft\Office\PowerPoint\Addins\MuJian.PowerPoint"
set "wl=HKCU\Software\Kingsoft\Office\WPP\AddinsWL"
set "views=32"
if /i "%PROCESSOR_ARCHITECTURE%"=="AMD64" set "views=64 32"
if /i "%PROCESSOR_ARCHITECTURE%"=="ARM64" set "views=64 32"
if defined PROCESSOR_ARCHITEW6432 set "views=64 32"
if not defined LOCALAPPDATA goto :failure
for %%P in ("%LOCALAPPDATA%\MuJian\PowerPointAddin") do set "root=%%~fP"
set "candidate=%LOCALAPPDATA%\MuJian"
call :plainDirectory || goto :conflict
set "candidate=%root%"
call :plainDirectory || goto :conflict
if exist "%root%\" (
  findstr /x /l /c:"%cls%" "%root%\install.id" >nul 2>nul || goto :conflict
)
if /i "%action%"=="uninstall" goto :remove
pushd "%~dp0" || goto :failure
for %%F in (MuJian.PowerPoint.dll Microsoft.Web.WebView2.Core.dll Microsoft.Web.WebView2.WinForms.dll x86\WebView2Loader.dll x64\WebView2Loader.dll WebView2-LICENSE.txt WebView2-NOTICE.txt) do if not exist "%%F" (
  echo 安装包缺少 %%F。
  goto :failure
)
for %%V in (%views%) do (
  call :checkView %%V || goto :conflict
)
set "digest="
for /f "delims=" %%H in ('certutil.exe -hashfile MuJian.PowerPoint.dll SHA256 ^| findstr /i /r "^[0-9a-f][0-9a-f]*$"') do set "digest=%%H"
if "%digest:~63,1%"=="" goto :failure
if not "%digest:~64,1%"=="" goto :failure
if not exist "%root%\" (
  md "%root%" || goto :failure
  >"%root%\install.id" echo %cls%
)
set "payload=%root%\v-%digest%"
set "candidate=%payload%"
call :plainDirectory || goto :conflict
if not exist "%payload%\" (
  md "%payload%" || goto :failure
  >"%payload%\install.id" echo %cls%
)
findstr /x /l /c:"%cls%" "%payload%\install.id" >nul 2>nul || goto :conflict
for %%A in (x86 x64) do (
  set "candidate=%payload%\%%A"
  call :plainDirectory || goto :conflict
  if not exist "%payload%\%%A\" md "%payload%\%%A" || goto :failure
)
for %%F in (MuJian.PowerPoint.dll Microsoft.Web.WebView2.Core.dll Microsoft.Web.WebView2.WinForms.dll x86\WebView2Loader.dll x64\WebView2Loader.dll WebView2-LICENSE.txt WebView2-NOTICE.txt) do (
  if not exist "%payload%\%%F" copy /y "%%F" "%payload%\%%F" >nul || goto :failure
  fc /b "%%F" "%payload%\%%F" >nul || goto :conflict
)
set "MuJianInstallDll=%payload%\MuJian.PowerPoint.dll"
set "uri=file:///%MuJianInstallDll:\=/%"
set "identity=MuJian.PowerPoint, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
if not defined uri goto :failure

for %%V in (%views%) do (
  call :writeView %%V || goto :failure
)
echo 幕间插件已安装到当前用户。重启宿主后，在 PowerPoint 的“幕间”选项卡或 WPS 幻灯片右键菜单中选择“网页放映”。
goto :success

:plainDirectory
if not exist "%candidate%\" exit /b 0
for %%J in ("%candidate%") do set "attributes=%%~aJ"
if not "%attributes:l=%"=="%attributes%" exit /b 1
exit /b 0

:checkView
for %%K in ("%class%" "%prog%" "%entry%") do (
  reg.exe query "%%~K" /reg:%1 >nul 2>nul && (
    reg.exe query "%%~K" /v "%owner%" /reg:%1 2>nul | findstr /l /c:"%cls%" >nul || exit /b 1
  )
)
reg.exe query "%wl%" /v "%id%" /reg:%1 >nul 2>nul || exit /b 0
reg.exe query "%entry%" /v "%owner%" /reg:%1 2>nul | findstr /l /c:"%cls%" >nul || exit /b 1
reg.exe query "%wl%" /v "%id%" /reg:%1 2>nul | findstr /e /l /c:"    %id%" >nul || exit /b 1
exit /b 0

:writeView
for %%K in ("%class%" "%prog%" "%entry%") do (
  reg.exe add "%%~K" /v "%owner%" /t REG_SZ /d "%cls%" /f /reg:%1 >nul || exit /b 1
)
reg.exe add "%prog%" /ve /d "MuJian.PowerPoint" /f /reg:%1 >nul || exit /b 1
reg.exe add "%prog%\CLSID" /ve /d "%cls%" /f /reg:%1 >nul || exit /b 1
reg.exe add "%class%" /ve /d "StageLink.PowerPointAddIn" /f /reg:%1 >nul || exit /b 1
reg.exe add "%class%\ProgId" /ve /d "%id%" /f /reg:%1 >nul || exit /b 1
set "server=%class%\InprocServer32"
reg.exe add "%server%" /ve /d "mscoree.dll" /f /reg:%1 >nul || exit /b 1
reg.exe add "%server%" /v ThreadingModel /t REG_SZ /d Both /f /reg:%1 >nul || exit /b 1
reg.exe add "%server%" /v Class /t REG_SZ /d "StageLink.PowerPointAddIn" /f /reg:%1 >nul || exit /b 1
reg.exe add "%server%" /v Assembly /t REG_SZ /d "%identity%" /f /reg:%1 >nul || exit /b 1
reg.exe add "%server%" /v RuntimeVersion /t REG_SZ /d v4.0.30319 /f /reg:%1 >nul || exit /b 1
reg.exe add "%server%" /v CodeBase /t REG_SZ /d "%uri%" /f /reg:%1 >nul || exit /b 1
reg.exe add "%entry%" /v FriendlyName /d "幕间 · 网页放映" /f /reg:%1 >nul || exit /b 1
reg.exe add "%entry%" /v Description /d "在演讲者屏幕操作网页，并将同一画面投影到观众屏。" /f /reg:%1 >nul || exit /b 1
reg.exe query "%entry%" /v LoadBehavior /reg:%1 >nul 2>nul || (
  reg.exe add "%entry%" /v LoadBehavior /t REG_DWORD /d 3 /f /reg:%1 >nul || exit /b 1
)
reg.exe add "%wl%" /v "%id%" /t REG_SZ /d "%id%" /f /reg:%1 >nul || exit /b 1
exit /b 0

:remove
if not exist "%root%\install.id" (
  echo 当前用户没有这份安装记录。
  goto :success
)
for %%V in (%views%) do (
  call :checkView %%V || goto :conflict
)
for %%V in (%views%) do (
  call :removeView %%V || goto :failure
)
for /d %%D in ("%root%\v-*") do (
  set "payload=%%~fD"
  call :removePayload || goto :failure
)
del "%root%\install.id" || goto :failure
rd "%root%" 2>nul
echo 已卸载当前用户的幕间插件。
goto :success

:removeView
reg.exe query "%wl%" /v "%id%" /reg:%1 2>nul | findstr /e /l /c:"    %id%" >nul && (
  reg.exe delete "%wl%" /v "%id%" /f /reg:%1 >nul || exit /b 1
)
for %%K in ("%entry%" "%prog%" "%class%") do (
  reg.exe query "%%~K" /v "%owner%" /reg:%1 2>nul | findstr /l /c:"%cls%" >nul && (
    reg.exe delete "%%~K" /f /reg:%1 >nul || exit /b 1
  )
)
exit /b 0

:removePayload
set "candidate=%payload%"
call :plainDirectory || exit /b 1
findstr /x /l /c:"%cls%" "%payload%\install.id" >nul 2>nul || exit /b 0
for %%D in (x86 x64) do (
  set "candidate=%payload%\%%D"
  call :plainDirectory || exit /b 1
)
for %%F in (MuJian.PowerPoint.dll Microsoft.Web.WebView2.Core.dll Microsoft.Web.WebView2.WinForms.dll x86\WebView2Loader.dll x64\WebView2Loader.dll WebView2-LICENSE.txt WebView2-NOTICE.txt) do (
  if exist "%payload%\%%F" del "%payload%\%%F"
  if exist "%payload%\%%F" (
    echo 请关闭已加载插件的 PowerPoint 或 WPS 演示，然后再运行卸载。
    exit /b 1
  )
)
del "%payload%\install.id"
rd "%payload%\x86" 2>nul
rd "%payload%\x64" 2>nul
rd "%payload%" 2>nul
exit /b 0

:conflict
echo 存在名称相同但归属或内容不同的文件或注册项，请检查后重试。
goto :failure
:failure
echo 操作未完成。可在处理上述问题后运行同一命令重试。
if not defined quiet pause
exit /b 1
:success
if not defined quiet pause
exit /b 0
