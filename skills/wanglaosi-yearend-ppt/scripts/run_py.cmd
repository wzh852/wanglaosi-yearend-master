@echo off
setlocal EnableExtensions EnableDelayedExpansion

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

REM Cross-platform adaptive Python runner (Windows):
REM 1) Reuse host Python >= 3.8 (skip Microsoft\WindowsApps stubs; prefer >= 3.10 or working pypdf).
REM 2) If host is 3.8/3.9 without pypdf, try bundled offline runtime first, then fallback to host_compat.
REM 3) If no host Python found, check cached private runtime or unpack offline_runtime\ with zero internet.

for %%I in ("%~dp0..") do set "SKILL_DIR=%%~fI"
if defined YEAREND_RUNTIME_HOME (
  set "RUNTIME_HOME=%YEAREND_RUNTIME_HOME%"
) else (
  set "RUNTIME_HOME=%USERPROFILE%\.yearend-master\runtime"
)

set "CHOSEN_PY="
set "PY_SOURCE="

REM 1. Explicit override via YEAREND_PYTHON
if defined YEAREND_PYTHON (
  call :probe_py "%YEAREND_PYTHON%"
  if defined _PROBE_VER (
    set "CHOSEN_PY=!_PROBE_VER!"
    set "PY_SOURCE=override"
  )
)

REM 2. Probe host Python >= 3.8
set "BEST_COMPAT_PY="
set /a "BEST_COMPAT_MINOR=-1"
if not defined CHOSEN_PY if not "%YEAREND_FORCE_BUNDLED%"=="1" (
  set /a "BEST_FULL_MINOR=-1"
  set "BEST_FULL_PY="

  for /f "usebackq delims=" %%P in (`py -0p 2^>nul`) do (
    for /f "tokens=2 delims= " %%Q in ("%%P") do (
      if exist "%%~Q" call :consider_host "%%~Q"
    )
    if exist "%%~P" call :consider_host "%%~P"
  )
  for /f "usebackq delims=" %%P in (`py -3 -c "import sys; print(sys.executable)" 2^>nul`) do (
    call :consider_host "%%P"
  )
  for %%C in (python python3) do (
    for /f "usebackq delims=" %%P in (`where %%C 2^>nul`) do (
      call :consider_host "%%P"
    )
  )
  for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*" "%ProgramFiles%\Python3*" "C:\Python3*") do (
    if exist "%%~D\python.exe" call :consider_host "%%~D\python.exe"
  )
  if defined BEST_FULL_PY (
    set "CHOSEN_PY=!BEST_FULL_PY!"
    set "PY_SOURCE=host"
  )
)

REM 3. Check cached bundled/offline runtime
if not defined CHOSEN_PY (
  for %%D in ("%SKILL_DIR%\runtime" "%SKILL_DIR%\..\runtime" "%SKILL_DIR%\..\..\runtime" "%RUNTIME_HOME%") do (
    if exist "%%~D\python.exe" (
      call :probe_py "%%~D\python.exe"
      if defined _PROBE_VER (
        set "CHOSEN_PY=!_PROBE_VER!"
        set "PY_SOURCE=bundled_cached"
        goto :py_found
      )
    )
  )
)

REM 4. Zero-network offline auto-install from bundled offline_runtime\
if not defined CHOSEN_PY (
  for %%O in ("%YEAREND_OFFLINE_RUNTIME_DIR%" "%SKILL_DIR%\offline_runtime" "%SKILL_DIR%\..\offline_runtime" "%SKILL_DIR%\..\..\offline_runtime" "%RUNTIME_HOME%\..\offline_runtime" "%USERPROFILE%\.yearend-master\offline_runtime") do (
    if not "%%~O"=="" if exist "%%~O" (
      for %%Z in ("%%~O\*windows*.zip" "%%~O\*.zip") do (
        if exist "%%~Z" (
          call :install_zip "%%~Z"
          if defined CHOSEN_PY goto :py_found
        )
      )
    )
  )
)

REM 5. Fallback to host Python 3.8/3.9 without pypdf when no offline archive is present
if not defined CHOSEN_PY if defined BEST_COMPAT_PY (
  set "CHOSEN_PY=%BEST_COMPAT_PY%"
  set "PY_SOURCE=host_compat"
)

:py_found
if not defined CHOSEN_PY (
  echo [ERROR] No usable Python ^(^>= 3.8^) found on host and no matching offline_runtime archive available. 1>&2
  exit /b 1
)

if "%~1"=="--check-env" (
  "%CHOSEN_PY%" -B -c "import json, platform, sys; from pathlib import Path; sd=Path(sys.argv[2]); vd=sd/'scripts'/'vendor'; ov=sd.parent/'wanglaosi-yearend-organizer'/'scripts'/'vendor'; sys.path.insert(0, str(vd if vd.is_dir() else ov)); x_ok=False; p_ok=False; exec('try:\n import xlrd; x_ok=True\nexcept Exception: pass'); exec('try:\n import pypdf; p_ok=(sys.version_info>=(3,10))\nexcept Exception: pass'); print(json.dumps({'ok':True,'source':sys.argv[1],'python':sys.executable,'version':platform.python_version(),'platform':'windows-' + platform.machine().lower(),'pypdf_supported':p_ok,'xlrd_supported':x_ok}, ensure_ascii=False, indent=2))" "%PY_SOURCE%" "%SKILL_DIR%"
  exit /b %ERRORLEVEL%
)

"%CHOSEN_PY%" -B %*
exit /b %ERRORLEVEL%

:probe_py
set "_PROBE_VER="
set "_PROBE_MINOR="
set "_PROBE_PYPDF=0"
set "_CAND=%~1"
if not defined _CAND exit /b 1
if not "!_CAND:Microsoft\WindowsApps=!"=="!_CAND!" exit /b 1
if not exist "!_CAND!" exit /b 1
for /f "usebackq tokens=1,2,3 delims=|" %%A in (`""!_CAND!" -B -c "import sys,json,zipfile,xml.etree.ElementTree; assert sys.version_info>=(3,8); p=0; exec('try:\n import pypdf; p=1\nexcept Exception: pass'); print(sys.executable+'|'+str(sys.version_info[1])+'|'+str(p))" 2^>nul"`) do (
  set "_PROBE_VER=%%A"
  set "_PROBE_MINOR=%%B"
  set "_PROBE_PYPDF=%%C"
)
exit /b 0

:consider_host
set "_HOST_CAND=%~1"
if not defined _HOST_CAND exit /b 1
call :probe_py "!_HOST_CAND!"
if not defined _PROBE_MINOR exit /b 1
if !_PROBE_MINOR! GTR !BEST_COMPAT_MINOR! (
  set /a "BEST_COMPAT_MINOR=!_PROBE_MINOR!"
  set "BEST_COMPAT_PY=!_PROBE_VER!"
)
if !_PROBE_MINOR! GEQ 10 (
  if !_PROBE_MINOR! GTR !BEST_FULL_MINOR! (
    set /a "BEST_FULL_MINOR=!_PROBE_MINOR!"
    set "BEST_FULL_PY=!_PROBE_VER!"
  )
) else if "!_PROBE_PYPDF!"=="1" (
  if !_PROBE_MINOR! GTR !BEST_FULL_MINOR! (
    set /a "BEST_FULL_MINOR=!_PROBE_MINOR!"
    set "BEST_FULL_PY=!_PROBE_VER!"
  )
)
exit /b 0

:install_zip
set "_ZIP=%~1"
for %%R in ("%RUNTIME_HOME%\..") do set "_RPARENT=%%~fR"
if not exist "%_RPARENT%" mkdir "%_RPARENT%" 2>nul
set "_STG=%_RPARENT%\.rt_staging_%RANDOM%"
if exist "%_STG%" rmdir /s /q "%_STG%" 2>nul
mkdir "%_STG%" 2>nul
tar -xf "%_ZIP%" -C "%_STG%" 2>nul
if errorlevel 1 (
  powershell -NoProfile -Command "Expand-Archive -LiteralPath '%_ZIP%' -DestinationPath '%_STG%' -Force" >nul 2>&1
)
set "_FND="
if exist "%_STG%\python.exe" set "_FND=%_STG%"
if not defined _FND (
  for /d %%D in ("%_STG%\*") do (
    if exist "%%~D\python.exe" set "_FND=%%~D"
  )
)
if not defined _FND (
  rmdir /s /q "%_STG%" 2>nul
  exit /b 1
)
if exist "%RUNTIME_HOME%" rmdir /s /q "%RUNTIME_HOME%" 2>nul
move /y "%_FND%" "%RUNTIME_HOME%" >nul 2>&1
if exist "%_STG%" rmdir /s /q "%_STG%" 2>nul
if exist "%RUNTIME_HOME%\python.exe" (
  call :probe_py "%RUNTIME_HOME%\python.exe"
  if defined _PROBE_VER (
    set "CHOSEN_PY=%RUNTIME_HOME%\python.exe"
    set "PY_SOURCE=offline_installed"
    exit /b 0
  )
)
exit /b 1
