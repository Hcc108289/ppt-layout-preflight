@echo off
setlocal DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
set "PYTHONUTF8=1"
set "PYTHONDONTWRITEBYTECODE=1"
set "PYARG="
set "PPT_SHARED="
set "PPT_ACTION="
if /I "%~1"=="--check" set "PPT_ACTION=--check"
if /I "%~1"=="--self-test" set "PPT_ACTION=--self-test"
if /I "%~1"=="--no-open" set "PPT_ACTION=--no-open"
if exist ".runtime\python\python.exe" goto local
if exist "..\runtime\python\python.exe" if exist "..\runtime\python\python314._pth" (
  set "PYEXE=..\runtime\python\python.exe"
  set "PPT_SHARED=yes"
  goto probe
)
if exist ".venv\Scripts\python.exe" (
  set "PYEXE=.venv\Scripts\python.exe"
  goto probe
)
where.exe py.exe >nul 2>nul
if not errorlevel 1 (
  set "PYEXE=py.exe"
  set "PYARG=-3"
  goto probe
)
where.exe python.exe 2>nul | findstr.exe /I /V /C:"WindowsApps" >nul
if errorlevel 1 goto missing
set "PYEXE=python.exe"
:probe
"%PYEXE%" %PYARG% -B launcher.py --check
if errorlevel 1 goto missing
goto run
:local
set "PYEXE=.runtime\python\python.exe"
set "PYARG="
"%PYEXE%" -B launcher.py --check
if errorlevel 1 goto broken
:run
if /I "%PPT_ACTION%"=="--check" goto done
echo PPT Preflight - Compare PDFs exported from two computers.
echo Keep this window open. Press Ctrl+C to stop the local server.
"%PYEXE%" %PYARG% -B launcher.py %PPT_ACTION%
if errorlevel 1 goto fail
:done
popd
exit /b 0
:missing
echo Local PDF tools or Python 3.10+ are not ready.
if defined PPT_ACTION goto fail
if exist ".runtime" goto broken
if /I not "%PROCESSOR_ARCHITECTURE%"=="AMD64" if /I not "%PROCESSOR_ARCHITEW6432%"=="AMD64" goto unsupported
echo.
echo Optional setup for Windows x64. No admin rights or system install.
if not defined PPT_SHARED goto alltools
echo Shared Python found. Only Poppler 26.09.0-0 from GitHub is needed.
goto confirm
:alltools
echo Will fetch Python 3.14.11, Pillow 13.0.0 and Poppler 26.09.0-0
echo from python.org, files.pythonhosted.org and GitHub.
:confirm
echo SHA-256 verified. Private runtime in .runtime only. No slides sent.
echo See README.md for source links and offline setup.
choice /C YN /N /M "Set up local tools now? (Y/N) "
if errorlevel 2 goto fail
if not errorlevel 1 goto fail
where.exe curl.exe >nul 2>nul || goto unsupported
where.exe tar.exe >nul 2>nul || goto unsupported
where.exe powershell.exe >nul 2>nul || goto unsupported
set "STAGE=.prepare-%RANDOM%-%RANDOM%"
if exist "%STAGE%" goto fail
mkdir "%STAGE%\poppler" || goto fail
if defined PPT_SHARED goto getpoppler
mkdir "%STAGE%\python" || goto setupfail
call :get python.zip https://www.python.org/ftp/python/3.14.11/python-3.14.11-embed-amd64.zip 52b9775fe08eb7344068fb2ea161482cd78fdccbbe921603271cd60aaaec5964 || goto setupfail
call :get pillow.whl https://files.pythonhosted.org/packages/50/e2/7ad17747517e4c813dca78257d6bb593466f8231baf1384bc98d92745edb/pillow-13.0.0-cp314-cp314-win_amd64.whl f7cbb7a64e7ec664775195e4f81923bc8a93d9451b963f844e59118f63147a7a || goto setupfail
tar.exe -xf "%STAGE%\python.zip" -C "%STAGE%\python" || goto setupfail
tar.exe -xf "%STAGE%\pillow.whl" -C "%STAGE%\python" || goto setupfail
if not exist "%STAGE%\python\python314.zip" goto setupfail
> "%STAGE%\python\python314._pth" echo python314.zip
>> "%STAGE%\python\python314._pth" echo .
>> "%STAGE%\python\python314._pth" echo ..\..
:getpoppler
call :get poppler.zip https://github.com/oschwartz10612/poppler-windows/releases/download/v26.09.0-0/Release-26.09.0-0.zip 7a6f256a0ddf7536182246a5733331bf4677cbcc34f4663774947ad34556c8d0 || goto setupfail
tar.exe -xf "%STAGE%\poppler.zip" -C "%STAGE%\poppler" || goto setupfail
if exist ".runtime" goto setupfail
ren "%STAGE%" ".runtime" || goto setupfail
if not defined PPT_SHARED set "PYEXE=.runtime\python\python.exe"
set "PYARG="
"%PYEXE%" -B launcher.py --self-test || goto broken
goto run
:get
echo Verifying %~1
if exist "offline\%~1" (
  copy /b "offline\%~1" "%STAGE%\%~1" >nul || exit /b 1
) else (
  curl.exe --fail --location --proto "=https" --proto-redir "=https" --connect-timeout 20 --max-time 360 --retry 1 --output "%STAGE%\%~1" "%~2" || exit /b 1
)
powershell.exe -NoProfile -NonInteractive -Command "$ErrorActionPreference='Stop'; if ((Get-FileHash -LiteralPath '%STAGE%\%~1' -Algorithm SHA256).Hash -ne '%~3') { Write-Host 'SHA-256 mismatch. Stopped.'; exit 1 }" || exit /b 1
exit /b 0
:setupfail
echo Setup failed. Nothing from a failed download was launched.
echo Check network and disk permissions. Remove the incomplete %STAGE% folder before retrying.
goto fail
:broken
echo Local runtime is incomplete or failed its check.
echo See README.md. Move .runtime aside before setting up again.
goto fail
:unsupported
echo The optional setup needs Windows x64 with curl, tar and Windows PowerShell.
:fail
echo For help see README.md in this folder. An offline report is available at example/sample-report.html.
if not defined PPT_ACTION pause
popd
exit /b 1
