@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "DUFE_CLEAN="
set "DUFE_TMP="
set "SRC=%~dp0"
set "MODE=--install"
set "INTERACTIVE=0"
if "%~1"=="" set "INTERACTIVE=1"
if "%~1"=="--install" goto start
if "%~1"=="--upgrade" set "MODE=--upgrade"
if "%~1"=="--ensure" set "MODE=--ensure"
if "%~1"=="--check" set "MODE=--check"
if "%~1"=="--with-office" set "MODE=--with-office"
if not "%~1"=="" if "%MODE%"=="--install" exit /b 2
:start
set "DUFE_INTERACTIVE=%INTERACTIVE%"
chcp 65001 >nul
set "ROOT=%LOCALAPPDATA%\dufe-course-paper"
if defined DUFE_HOME set "ROOT=%DUFE_HOME%"
if not defined LOCALAPPDATA if not defined DUFE_HOME goto failed
for %%F in ("%ROOT%") do if /I not "%%~fF"=="%ROOT%" goto failed
set "PY=%ROOT%\venv\Scripts\python.exe"
if "%MODE%"=="--check" goto finish
if not exist "%PY%" goto bootstrap
"%PY%" -E -s -B -X utf8 "%SRC%scripts\setup_runtime.py" --probe
if not errorlevel 1 goto finish
:bootstrap
if exist "%ROOT%\venv" if not exist "%PY%" goto broken
if not exist "%ROOT%" mkdir "%ROOT%"
if not exist "%ROOT%" goto failed
set "UVEXE="
for %%F in (uv.exe) do set "UVEXE=%%~$PATH:F"
if defined UVEXE goto create
set "CPU=%PROCESSOR_ARCHITECTURE%"
if defined PROCESSOR_ARCHITEW6432 set "CPU=%PROCESSOR_ARCHITEW6432%"
set "DUFE_ARCH="
if /I "%CPU%"=="AMD64" set "DUFE_ARCH=x86_64"
if /I "%CPU%"=="AMD64" set "DUFE_HASH=b656d0fee47bfac6d2656743c74131b248aaadcfa7359fa0b0c05b07d8ed576a"
if /I "%CPU%"=="ARM64" set "DUFE_ARCH=aarch64"
if /I "%CPU%"=="ARM64" set "DUFE_HASH=c01879cbb34ff21add63abe9a3ff44ce164eebf630b559b9a0fc3776604a86b9"
if not defined DUFE_ARCH goto failed
set "DUFE_TMP=%ROOT%\bootstrap-%RANDOM%-%RANDOM%"
mkdir "%DUFE_TMP%" || goto failed
set "DUFE_CLEAN=1"
echo Downloading official uv and verifying SHA-256...
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -NonInteractive -Command ^
 "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; $z=Join-Path $env:DUFE_TMP 'uv.zip';" ^
 "$url='https://github.com/astral-sh/uv/releases/download/0.13.13/uv-'+$env:DUFE_ARCH+'-pc-windows-msvc.zip';" ^
 "Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile $z -TimeoutSec 240;" ^
 "if ((Get-FileHash -LiteralPath $z -Algorithm SHA256).Hash -ne $env:DUFE_HASH) {throw 'SHA-256 mismatch'};" ^
 "Expand-Archive -LiteralPath $z -DestinationPath $env:DUFE_TMP"
if errorlevel 1 goto failed
set "UVEXE=%DUFE_TMP%\uv.exe"
if not exist "%UVEXE%" goto failed
:create
if exist "%PY%" goto packages
echo Preparing a private Python 3.12 environment...
"%UVEXE%" venv --no-project --no-config --python 3.12 "%ROOT%\venv"
if errorlevel 1 goto failed
:packages
"%UVEXE%" pip install --no-config --python "%PY%" --only-binary :all: --require-hashes -r "%SRC%requirements.lock"
if errorlevel 1 goto failed
:finish
if not exist "%PY%" goto missing
"%PY%" -E -s -B -X utf8 "%SRC%scripts\setup_runtime.py" %MODE%
if errorlevel 1 goto failed
set "RESULT=0"
goto done
:missing
echo No dedicated runtime yet. Run setup.cmd --ensure.
exit /b 2
:broken
echo Incomplete runtime. Back up or rename the venv directory before retrying.
:failed
echo Setup did not complete. Please check the messages above.
set "RESULT=2"
:done
if defined DUFE_CLEAN rmdir /s /q "%DUFE_TMP%"
if "%INTERACTIVE%"=="1" pause
exit /b %RESULT%
