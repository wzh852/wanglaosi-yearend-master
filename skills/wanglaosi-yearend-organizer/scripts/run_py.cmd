@echo off
setlocal EnableExtensions DisableDelayedExpansion

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

REM Cross-platform adaptive Python runner (Windows):
REM - Explicit DisableDelayedExpansion (safe even if caller shell used /V:ON).
REM - Kernel-enforced exclusive lock (.rt_install.flock via FILE_SHARE_NONE) auto-released on Ctrl-C/crash.
REM - Pre-move .target_home written inside Python (immune to '&'/'(' in path names).

for %%I in ("%~dp0..") do set "SKILL_DIR=%%~fI"
if defined YEAREND_RUNTIME_HOME (
  set "RUNTIME_HOME=%YEAREND_RUNTIME_HOME%"
) else (
  set "RUNTIME_HOME=%USERPROFILE%\.yearend-master\runtime"
)
if "%RUNTIME_HOME:~-1%"=="\" set "RUNTIME_HOME=%RUNTIME_HOME:~0,-1%"

set "_HOST_ARCH=%PROCESSOR_ARCHITECTURE%"
if defined PROCESSOR_ARCHITEW6432 set "_HOST_ARCH=%PROCESSOR_ARCHITEW6432%"

set "CHOSEN_PY="
set "CHOSEN_PY_ARGS="
set "PY_SOURCE="
set "WRONG_PLAT_ARCHIVE="

if defined YEAREND_PYTHON call :try_override "%YEAREND_PYTHON%"

set "BEST_COMPAT_PY="
set "BEST_COMPAT_ARGS="
set /a "BEST_COMPAT_MINOR=-1"
set "BEST_FULL_PY="
set "BEST_FULL_ARGS="
set /a "BEST_FULL_MINOR=-1"
if not defined CHOSEN_PY if not "%YEAREND_FORCE_BUNDLED%"=="1" call :find_host_py

if not defined CHOSEN_PY call :recover_bak_if_missing
if not defined CHOSEN_PY call :find_cached_rt

if not defined CHOSEN_PY call :try_offline_installs

if not defined CHOSEN_PY if defined BEST_COMPAT_PY call :use_best_compat

if not defined CHOSEN_PY goto :missing_py

if not "%~1"=="--check-env" goto :run_user_script
if defined CHOSEN_PY_ARGS (
  "%CHOSEN_PY%" %CHOSEN_PY_ARGS% -B -c "import json, platform, sys; from pathlib import Path; sd=Path(sys.argv[2]); vd=sd/'scripts'/'vendor'; out={'ok':True,'skill':sd.name,'source':sys.argv[1],'python':sys.executable,'version':platform.python_version(),'platform':'windows-' + platform.machine().lower()}; (sys.path.insert(0, str(vd)) if vd.is_dir() else None); x_ok=False; p_ok=False; exec('try:\n import xlrd; x_ok=True\nexcept Exception: pass') if vd.is_dir() else None; exec('try:\n import pypdf; p_ok=(sys.version_info>=(3,10))\nexcept Exception: pass') if vd.is_dir() else None; (out.update({'pypdf_supported':p_ok,'xlrd_supported':x_ok}) if vd.is_dir() else None); print(json.dumps(out, ensure_ascii=False, indent=2))" "%PY_SOURCE%" "%SKILL_DIR%"
) else (
  "%CHOSEN_PY%" -B -c "import json, platform, sys; from pathlib import Path; sd=Path(sys.argv[2]); vd=sd/'scripts'/'vendor'; out={'ok':True,'skill':sd.name,'source':sys.argv[1],'python':sys.executable,'version':platform.python_version(),'platform':'windows-' + platform.machine().lower()}; (sys.path.insert(0, str(vd)) if vd.is_dir() else None); x_ok=False; p_ok=False; exec('try:\n import xlrd; x_ok=True\nexcept Exception: pass') if vd.is_dir() else None; exec('try:\n import pypdf; p_ok=(sys.version_info>=(3,10))\nexcept Exception: pass') if vd.is_dir() else None; (out.update({'pypdf_supported':p_ok,'xlrd_supported':x_ok}) if vd.is_dir() else None); print(json.dumps(out, ensure_ascii=False, indent=2))" "%PY_SOURCE%" "%SKILL_DIR%"
)
exit /b %ERRORLEVEL%

:run_user_script
if defined CHOSEN_PY_ARGS (
  "%CHOSEN_PY%" %CHOSEN_PY_ARGS% -B %*
) else (
  "%CHOSEN_PY%" -B %*
)
exit /b %ERRORLEVEL%

:missing_py
if defined WRONG_PLAT_ARCHIVE (
  echo [ERROR] Wrong offline package platform or arch: Windows x64 requires windows-x86_64 archive on AMD64, found %WRONG_PLAT_ARCHIVE% ^(host arch=%_HOST_ARCH%^). 1>&2
) else (
  echo [ERROR] No usable Python ^(^>= 3.8^) found on host and no matching Windows x64 offline_runtime archive available. 1>&2
)
exit /b 1

:use_best_compat
set "CHOSEN_PY=%BEST_COMPAT_PY%"
set "CHOSEN_PY_ARGS=%BEST_COMPAT_ARGS%"
set "PY_SOURCE=host_compat"
exit /b 0

:try_override
call :probe_py "%~1" ""
if not defined _PROBE_VER exit /b 1
set "CHOSEN_PY=%_PROBE_VER%"
set "CHOSEN_PY_ARGS="
set "PY_SOURCE=override"
exit /b 0

:find_host_py
where py >nul 2>&1
if not errorlevel 1 (
  where powershell >nul 2>&1
  if not errorlevel 1 (
    for /f "usebackq delims=" %%T in (`powershell -NoProfile -Command "try { $psi=New-Object Diagnostics.ProcessStartInfo('py', '-0'); $psi.UseShellExecute=$false; $psi.CreateNoWindow=$true; $psi.RedirectStandardOutput=$true; $psi.RedirectStandardError=$true; $pr=[Diagnostics.Process]::Start($psi); $so=$pr.StandardOutput.ReadToEndAsync(); $se=$pr.StandardError.ReadToEndAsync(); if(-not $pr.WaitForExit(15000)){ try{$pr.Kill()}catch{}; exit 1 }; if($pr.ExitCode -eq 0 -and $so.Wait(1500)){ $so.Result -split '\r?\n' | ForEach-Object { if($_ -match '^\s*(-[A-Za-z0-9._:/-]+)\b'){ $matches[1] } } } } catch { }" 2^>nul`) do call :consider_host "py" "%%~T"
  ) else (
    for /f "tokens=1 delims= " %%T in ('py -0 2^>nul') do call :consider_py_tag "%%~T"
  )
)
for %%C in (python python3) do (
  for /f "usebackq delims=" %%P in (`where %%C 2^>nul`) do call :consider_host "%%~P" ""
)
for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*" "%ProgramFiles%\Python3*" "C:\Python3*") do (
  if exist "%%~D\python.exe" call :consider_host "%%~D\python.exe" ""
)
if defined BEST_FULL_PY (
  set "CHOSEN_PY=%BEST_FULL_PY%"
  set "CHOSEN_PY_ARGS=%BEST_FULL_ARGS%"
  set "PY_SOURCE=host"
)
exit /b 0

:consider_py_tag
set "_PT=%~1"
if not defined _PT exit /b 0
if not "%_PT:~0,1%"=="-" exit /b 0
call :consider_host "py" "%_PT%"
exit /b 0

:recover_bak_if_missing
if exist "%RUNTIME_HOME%" (
  for %%I in ("%RUNTIME_HOME%") do set "_RTA=%%~aI"
  if defined _RTA if not "%_RTA%"=="%_RTA:l=%" exit /b 0
  if not exist "%RUNTIME_HOME%\.rt_unverified" exit /b 0
)
for %%R in ("%RUNTIME_HOME%\..") do set "_RPARENT=%%~fR"
set "_HAS_BAK="
for /d %%B in ("%_RPARENT%\.rt_bak_*") do set "_HAS_BAK=1"
if not defined _HAS_BAK exit /b 0
where powershell >nul 2>&1
if errorlevel 1 exit /b 1
set "_PY_RT_HOME=%RUNTIME_HOME%"
set "_PY_RPARENT=%_RPARENT%"
powershell -NoProfile -Command "$ErrorActionPreference='Stop'; $rp=$env:_PY_RPARENT; $rt=$env:_PY_RT_HOME; function HexOf([string]$s){ [BitConverter]::ToString([Text.Encoding]::UTF8.GetBytes($s)).Replace('-','').ToLowerInvariant() }; $cs='using System; using System.Text; using System.Runtime.InteropServices; public static class Kp { [DllImport(~kernel32.dll~, CharSet=CharSet.Unicode, SetLastError=true)] public static extern IntPtr CreateFileW(string p, uint acc, uint sh, IntPtr sa, uint cd, uint fl, IntPtr h); [DllImport(~kernel32.dll~, CharSet=CharSet.Unicode, SetLastError=true)] public static extern uint GetFinalPathNameByHandleW(IntPtr h, StringBuilder sb, uint sz, uint fl); [DllImport(~kernel32.dll~)] public static extern bool CloseHandle(IntPtr h); }'.Replace('~', [char]34); Add-Type -TypeDefinition $cs -ErrorAction Stop; function FinalId([string]$p){ $full=[IO.Path]::GetFullPath($p).TrimEnd('\'); $tail=@(); $cur=$full; while($cur){ $prb=if($cur -match '^[A-Za-z]:$'){$cur+'\'}else{$cur}; if(Test-Path -LiteralPath $prb){ break }; $leaf=Split-Path $cur -Leaf; if(-not $leaf){ break }; $tail+=$leaf; $cur=Split-Path $cur -Parent }; if(-not $cur){ return $null }; $prb=if($cur -match '^[A-Za-z]:$'){$cur+'\'}else{$cur}; if(-not (Test-Path -LiteralPath $prb)){ return $null }; $h=[Kp]::CreateFileW($prb,0,7,[IntPtr]::Zero,3,0x02000000,[IntPtr]::Zero); if($h -eq [IntPtr]::Zero -or $h.ToInt64() -eq -1){ return $null }; try{ $sb=New-Object System.Text.StringBuilder 4096; $n=[Kp]::GetFinalPathNameByHandleW($h,$sb,$sb.Capacity,0); if($n -eq 0 -or $n -ge $sb.Capacity){ return $null }; $res=$sb.ToString(); if($res.StartsWith('\\?\UNC\')){$res='\\'+$res.Substring(8)}elseif($res.StartsWith('\\?\')){$res=$res.Substring(4)} }finally{[void][Kp]::CloseHandle($h)}; for($i=$tail.Length-1;$i -ge 0;$i--){ $res=Join-Path $res $tail[$i] }; return $res.TrimEnd('\') }; $rth=HexOf $rt; $rtfh=HexOf ([IO.Path]::GetFullPath($rt)); $rtfp=FinalId $rt; $rtfph=if($rtfp){HexOf $rtfp}else{$rtfh}; $q=[char]34; $fl=Join-Path $rp '.rt_install.flock'; $fs=$null; for($i=0;$i -lt 50;$i++){ try { $fs=[IO.File]::Open($fl,[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None); break } catch { Start-Sleep -Milliseconds 200 } }; if(-not $fs){ exit 1 }; try { $unv=$false; if(Test-Path -LiteralPath $rt){ $ri=Get-Item -LiteralPath $rt -Force; if($ri.Attributes -band [IO.FileAttributes]::ReparsePoint){ exit 0 }; $uvp=Join-Path $rt '.rt_unverified'; if(-not (Test-Path -LiteralPath $uvp -PathType Leaf)){ exit 0 }; $uvi=Get-Item -LiteralPath $uvp -Force; if($uvi.Attributes -band [IO.FileAttributes]::ReparsePoint){ exit 0 }; $uvtxt=[IO.File]::ReadAllText($uvp,[Text.Encoding]::ASCII); if(-not (($uvtxt -ceq $rth) -or ($uvtxt -ceq $rtfh) -or ($uvtxt -ceq $rtfph))){ exit 0 }; $unv=$true }; foreach($d in (Get-ChildItem -LiteralPath $rp -Directory -Filter '.rt_bak_*' | Sort-Object Name)){ if($d.Attributes -band [IO.FileAttributes]::ReparsePoint){ continue }; $mk=Join-Path $d.FullName '.target_home'; if(-not (Test-Path -LiteralPath $mk -PathType Leaf)){ continue }; $mki=Get-Item -LiteralPath $mk -Force; if($mki.Attributes -band [IO.FileAttributes]::ReparsePoint){ continue }; $hv=[IO.File]::ReadAllText($mk,[Text.Encoding]::ASCII); if(-not ($hv -ceq $rth)){ continue }; $pe=Join-Path $d.FullName 'python.exe'; if(-not (Test-Path -LiteralPath $pe)){ continue }; try { $psi=New-Object Diagnostics.ProcessStartInfo($pe, ('-B -c '+$q+'import sys,json,zipfile,xml.etree.ElementTree; v=sys.version_info; sys.exit(0 if (v[0]==3 and v[1] in range(8,99)) or v[0] in range(4,99) else 1)'+$q)); $psi.UseShellExecute=$false; $psi.CreateNoWindow=$true; $pr=[Diagnostics.Process]::Start($psi); if(-not $pr.WaitForExit(15000)){ try{$pr.Kill()}catch{}; continue }; if($pr.ExitCode -ne 0){ continue }; $uvc=Join-Path $d.FullName '.rt_unverified'; $prevUv=$null; if(Test-Path -LiteralPath $uvc){ $uvci=Get-Item -LiteralPath $uvc -Force; if(($uvci.Attributes -band [IO.FileAttributes]::ReparsePoint) -or -not (Test-Path -LiteralPath $uvc -PathType Leaf)){ continue }; $prevUv=[IO.File]::ReadAllBytes($uvc) }; $utmp=Join-Path $d.FullName ('.rt_unverified.tmp_'+$PID+'_'+[Guid]::NewGuid().ToString('N').Substring(0,8)); [IO.File]::WriteAllText($utmp,$rtfph,[Text.Encoding]::ASCII); Move-Item -LiteralPath $utmp -Destination $uvc -Force; $dead=''; if($unv -and (Test-Path -LiteralPath $rt)){ $dead=Join-Path $rp ('.rt_dead_'+$PID+'_'+[Guid]::NewGuid().ToString('N').Substring(0,8)); Move-Item -LiteralPath $rt -Destination $dead -Force }; try { Move-Item -LiteralPath $d.FullName -Destination $rt -Force } catch { if($prevUv -ne $null){ [IO.File]::WriteAllBytes($uvc,$prevUv) }else{ Remove-Item -LiteralPath $uvc -Force -ErrorAction SilentlyContinue }; if($dead -and (Test-Path -LiteralPath $dead) -and -not (Test-Path -LiteralPath $rt)){ try{ Move-Item -LiteralPath $dead -Destination $rt -Force }catch{} }; continue }; $per=Join-Path $rt 'python.exe'; $okf=$false; if(Test-Path -LiteralPath $per){ try { $psif=New-Object Diagnostics.ProcessStartInfo($per, ('-B -c '+$q+'import sys,json,zipfile,xml.etree.ElementTree; v=sys.version_info; sys.exit(0 if (v[0]==3 and v[1] in range(8,99)) or v[0] in range(4,99) else 1)'+$q)); $psif.UseShellExecute=$false; $psif.CreateNoWindow=$true; $prf=[Diagnostics.Process]::Start($psif); if($prf.WaitForExit(15000)){ $okf=($prf.ExitCode -eq 0) } else { try{$prf.Kill()}catch{} } } catch { $okf=$false } }; $uvr=Join-Path $rt '.rt_unverified'; if($okf){ try { Remove-Item -LiteralPath $uvr -Force } catch { $okf=$false } }; if(-not $okf){ if((Test-Path -LiteralPath $rt) -and -not (Test-Path -LiteralPath $d.FullName)){ try{ Move-Item -LiteralPath $rt -Destination $d.FullName -Force; if($prevUv -ne $null){ [IO.File]::WriteAllBytes($uvc,$prevUv) }else{ Remove-Item -LiteralPath $uvc -Force -ErrorAction SilentlyContinue } }catch{} }; if($dead -and (Test-Path -LiteralPath $dead) -and -not (Test-Path -LiteralPath $rt)){ try{ Move-Item -LiteralPath $dead -Destination $rt -Force }catch{} }; continue }; $p2=Join-Path $rt '.rt_prev_target_home'; $m2=Join-Path $rt '.target_home'; if(Test-Path -LiteralPath $p2 -PathType Leaf){ $p2i=Get-Item -LiteralPath $p2 -Force; if(-not ($p2i.Attributes -band [IO.FileAttributes]::ReparsePoint)){ Move-Item -LiteralPath $p2 -Destination $m2 -Force -ErrorAction SilentlyContinue } }elseif(Test-Path -LiteralPath $m2){ $m2i=Get-Item -LiteralPath $m2 -Force; if(-not ($m2i.Attributes -band [IO.FileAttributes]::ReparsePoint)){ Remove-Item -LiteralPath $m2 -Force -ErrorAction SilentlyContinue } }; if($dead -and (Test-Path -LiteralPath $dead)){ Remove-Item -LiteralPath $dead -Recurse -Force -ErrorAction SilentlyContinue }; break } catch { continue } } } finally { $fs.Dispose() }" >nul 2>&1
exit /b 0

:find_cached_rt
for %%D in ("%SKILL_DIR%\runtime" "%SKILL_DIR%\..\runtime" "%SKILL_DIR%\..\..\runtime" "%RUNTIME_HOME%") do (
  if not defined CHOSEN_PY call :try_cached_dir "%%~D"
)
exit /b 0

:try_cached_dir
set "_RT_D=%~1"
if not exist "%_RT_D%\python.exe" exit /b 1
set "_RT_ATTR="
for %%I in ("%_RT_D%") do set "_RT_ATTR=%%~aI"
if not defined _RT_ATTR exit /b 1
if /i not "%_RT_ATTR:~0,1%"=="d" exit /b 1
if not "%_RT_ATTR%"=="%_RT_ATTR:l=%" exit /b 1
for %%I in ("%_RT_D%") do set "_RT_C=%%~fI"
if exist "%_RT_D%\.rt_unverified" (
  where powershell >nul 2>&1
  if errorlevel 1 exit /b 1
  set "_PY_CHK_D=%_RT_D%"
  set "_PY_CHK_C=%_RT_C%"
  powershell -NoProfile -Command "try { $d=$env:_PY_CHK_D; $c=$env:_PY_CHK_C; function HexOf([string]$s){ [BitConverter]::ToString([Text.Encoding]::UTF8.GetBytes($s)).Replace('-','').ToLowerInvariant() }; $cs='using System; using System.Text; using System.Runtime.InteropServices; public static class Kp { [DllImport(~kernel32.dll~, CharSet=CharSet.Unicode, SetLastError=true)] public static extern IntPtr CreateFileW(string p, uint acc, uint sh, IntPtr sa, uint cd, uint fl, IntPtr h); [DllImport(~kernel32.dll~, CharSet=CharSet.Unicode, SetLastError=true)] public static extern uint GetFinalPathNameByHandleW(IntPtr h, StringBuilder sb, uint sz, uint fl); [DllImport(~kernel32.dll~)] public static extern bool CloseHandle(IntPtr h); }'.Replace('~', [char]34); Add-Type -TypeDefinition $cs -ErrorAction Stop; function FinalId([string]$p){ $full=[IO.Path]::GetFullPath($p).TrimEnd('\'); $prb=if($full -match '^[A-Za-z]:$'){$full+'\'}else{$full}; if(-not (Test-Path -LiteralPath $prb)){ return $null }; $h=[Kp]::CreateFileW($prb,0,7,[IntPtr]::Zero,3,0x02000000,[IntPtr]::Zero); if($h -eq [IntPtr]::Zero -or $h.ToInt64() -eq -1){ return $null }; try{ $sb=New-Object System.Text.StringBuilder 4096; $n=[Kp]::GetFinalPathNameByHandleW($h,$sb,$sb.Capacity,0); if($n -eq 0 -or $n -ge $sb.Capacity){ return $null }; $res=$sb.ToString(); if($res.StartsWith('\\?\UNC\')){$res='\\'+$res.Substring(8)}elseif($res.StartsWith('\\?\')){$res=$res.Substring(4)}; return $res.TrimEnd('\') }finally{[void][Kp]::CloseHandle($h)} }; $dh=HexOf $d; $ch=HexOf $c; $rph=HexOf ([IO.Path]::GetFullPath($c)); $fp=FinalId $c; if(-not $fp){ exit 1 }; $fph=HexOf $fp; $uv=Join-Path $d '.rt_unverified'; if(-not (Test-Path -LiteralPath $uv -PathType Leaf)){ exit 0 }; $uvi=Get-Item -LiteralPath $uv -Force; if($uvi.Attributes -band [IO.FileAttributes]::ReparsePoint){ exit 0 }; $ut=[IO.File]::ReadAllText($uv,[Text.Encoding]::ASCII); if(($ut -ceq $dh) -or ($ut -ceq $ch) -or ($ut -ceq $rph) -or ($ut -ceq $fph)){ exit 1 } else { exit 0 } } catch { exit 1 }" >nul 2>&1
  if errorlevel 1 exit /b 1
)
call :probe_py "%_RT_D%\python.exe" ""
if not defined _PROBE_VER exit /b 1
set "CHOSEN_PY=%_PROBE_VER%"
set "CHOSEN_PY_ARGS="
set "PY_SOURCE=bundled_cached"
exit /b 0

:try_offline_installs
for %%O in ("%YEAREND_OFFLINE_RUNTIME_DIR%" "%SKILL_DIR%\offline_runtime" "%SKILL_DIR%\..\offline_runtime" "%SKILL_DIR%\..\..\offline_runtime" "%RUNTIME_HOME%\..\offline_runtime" "%USERPROFILE%\.yearend-master\offline_runtime") do (
  if not defined CHOSEN_PY if not "%%~O"=="" if exist "%%~O" call :try_one_offline_dir "%%~O"
)
exit /b 0

:try_one_offline_dir
set "_ODIR=%~1"
if /i "%_HOST_ARCH%"=="AMD64" (
  for %%Z in ("%_ODIR%\*windows*x86_64*.zip" "%_ODIR%\*windows*amd64*.zip") do (
    if not defined CHOSEN_PY if exist "%%~Z" call :install_zip "%%~Z"
  )
)
if defined CHOSEN_PY exit /b 0
if not defined WRONG_PLAT_ARCHIVE (
  for %%F in ("%_ODIR%\*.zip" "%_ODIR%\*.tar.gz" "%_ODIR%\*.tgz" "%_ODIR%\*.tar.xz") do (
    if not defined WRONG_PLAT_ARCHIVE if exist "%%~F" set "WRONG_PLAT_ARCHIVE=%%~nxF"
  )
)
exit /b 0

:set_probe_res
set "_PROBE_VER=%_CAND%"
set "_PROBE_ARGS=%_CAND_ARGS%"
set "_PROBE_MINOR=%~1"
set "_PROBE_PYPDF=%~2"
exit /b 0

:probe_py
set "_PROBE_VER="
set "_PROBE_ARGS="
set "_PROBE_MINOR="
set "_PROBE_PYPDF=0"
set "_CAND=%~1"
set "_CAND_ARGS=%~2"
if not defined _CAND exit /b 1
set "_NOWAPPS=%_CAND:Microsoft\WindowsApps=%"
if /i not "%_NOWAPPS%"=="%_CAND%" exit /b 1
if not defined _CAND_ARGS (
  if not exist "%_CAND%" exit /b 1
)
where powershell >nul 2>&1
if not errorlevel 1 (
  for /f "usebackq tokens=1,2 delims=|" %%A in (`powershell -NoProfile -Command "try { $q=[char]34; $sq=[char]39; $sc='import sys,json,zipfile,xml.etree.ElementTree; v=sys.version_info; assert (v[0]==3 and v[1] in range(8,99)) or v[0] in range(4,99); assert ('+$sq+'microsoft\\windowsapps'+$sq+' not in sys.executable.lower()); p=0; exec('+$sq+'try:\n import pypdf; p=1\nexcept Exception: pass'+$sq+'); print(str(v[1])+'+$sq+'|'+$sq+'+str(p))'; $al=if($env:_CAND_ARGS){ $env:_CAND_ARGS+' -B -c '+$q+$sc+$q } else { '-B -c '+$q+$sc+$q }; $psi=New-Object Diagnostics.ProcessStartInfo($env:_CAND, $al); $psi.UseShellExecute=$false; $psi.CreateNoWindow=$true; $psi.RedirectStandardOutput=$true; $psi.RedirectStandardError=$true; $pr=[Diagnostics.Process]::Start($psi); $so=$pr.StandardOutput.ReadToEndAsync(); $se=$pr.StandardError.ReadToEndAsync(); if(-not $pr.WaitForExit(15000)){ try{$pr.Kill()}catch{}; exit 1 }; if($pr.ExitCode -eq 0 -and $so.Wait(1500)){ Write-Output $so.Result.TrimEnd([char]13,[char]10) } else { exit 1 } } catch { exit 1 }" 2^>nul`) do call :set_probe_res "%%~A" "%%~B"
  if not defined _PROBE_VER exit /b 1
  exit /b 0
)
if defined _CAND_ARGS (
  for /f "usebackq tokens=1,2 delims=|" %%A in (`""%_CAND%" %_CAND_ARGS% -B -c "import sys,json,zipfile,xml.etree.ElementTree; v=sys.version_info; assert (v[0]==3 and v[1] in range(8,99)) or v[0] in range(4,99); assert ('microsoft\\windowsapps' not in sys.executable.lower()); p=0; exec('try:\n import pypdf; p=1\nexcept Exception: pass'); print(str(v[1])+'|'+str(p))" 2^>nul"`) do call :set_probe_res "%%~A" "%%~B"
) else (
  for /f "usebackq tokens=1,2 delims=|" %%A in (`""%_CAND%" -B -c "import sys,json,zipfile,xml.etree.ElementTree; v=sys.version_info; assert (v[0]==3 and v[1] in range(8,99)) or v[0] in range(4,99); assert ('microsoft\\windowsapps' not in sys.executable.lower()); p=0; exec('try:\n import pypdf; p=1\nexcept Exception: pass'); print(str(v[1])+'|'+str(p))" 2^>nul"`) do call :set_probe_res "%%~A" "%%~B"
)
if not defined _PROBE_VER exit /b 1
exit /b 0

:consider_host
set "_HOST_CAND=%~1"
set "_HOST_ARGS=%~2"
if not defined _HOST_CAND exit /b 1
call :probe_py "%_HOST_CAND%" "%_HOST_ARGS%"
if not defined _PROBE_MINOR exit /b 1
if %_PROBE_MINOR% GTR %BEST_COMPAT_MINOR% call :set_best_compat
if %_PROBE_MINOR% GEQ 10 goto :check_best_full
if "%_PROBE_PYPDF%"=="1" goto :check_best_full
exit /b 0

:set_best_compat
set /a "BEST_COMPAT_MINOR=%_PROBE_MINOR%"
set "BEST_COMPAT_PY=%_PROBE_VER%"
set "BEST_COMPAT_ARGS=%_PROBE_ARGS%"
exit /b 0

:check_best_full
if %_PROBE_MINOR% GTR %BEST_FULL_MINOR% (
  set /a "BEST_FULL_MINOR=%_PROBE_MINOR%"
  set "BEST_FULL_PY=%_PROBE_VER%"
  set "BEST_FULL_ARGS=%_PROBE_ARGS%"
)
exit /b 0

:install_zip
set "_ZIP=%~1"
for %%R in ("%RUNTIME_HOME%\..") do set "_RPARENT=%%~fR"
if not exist "%_RPARENT%" mkdir "%_RPARENT%" 2>nul
set "_STG=%_RPARENT%\.rt_staging_%RANDOM%_%RANDOM%"
if exist "%_STG%" rmdir /s /q "%_STG%" 2>nul
mkdir "%_STG%" 2>nul
if errorlevel 1 exit /b 1
tar -xf "%_ZIP%" -C "%_STG%" 2>nul
if errorlevel 1 (
  powershell -NoProfile -Command "Expand-Archive -LiteralPath '%_ZIP%' -DestinationPath '%_STG%' -Force" >nul 2>&1
)
set "_FND="
if exist "%_STG%\python.exe" set "_FND=%_STG%"
if not defined _FND (
  for /d %%D in ("%_STG%\*") do (
    if not defined _FND if exist "%%~D\python.exe" set "_FND=%%~D"
    if not defined _FND for /d %%E in ("%%~D\*") do (
      if not defined _FND if exist "%%~E\python.exe" set "_FND=%%~E"
    )
  )
)
if not defined _FND (
  rmdir /s /q "%_STG%" 2>nul
  exit /b 1
)
call :probe_py "%_FND%\python.exe"
if not defined _PROBE_VER (
  rmdir /s /q "%_STG%" 2>nul
  exit /b 1
)

set "_PY_RPARENT=%_RPARENT%"
set "_PY_RT_HOME=%RUNTIME_HOME%"
set "_PY_FND=%_FND%"
set "_PY_BAK=%_RPARENT%\.rt_bak_%RANDOM%_%RANDOM%"
set "_PY_NEW=%_RPARENT%\.rt_new_%RANDOM%_%RANDOM%"
"%_FND%\python.exe" -B -c "import pathlib,sys; exec('\n'.join(l[8:] for l in pathlib.Path(sys.argv[1]).read_text(encoding='ascii').splitlines() if l.startswith(':::PY:::')))" "%~f0" >nul 2>&1
if errorlevel 1 (
  rmdir /s /q "%_STG%" 2>nul
  exit /b 1
)
rmdir /s /q "%_STG%" 2>nul
if not exist "%RUNTIME_HOME%\python.exe" exit /b 1
set "CHOSEN_PY=%RUNTIME_HOME%\python.exe"
set "CHOSEN_PY_ARGS="
set "PY_SOURCE=offline_installed"
exit /b 0

:::PY:::import ctypes, os, shutil, subprocess, sys, time, uuid
:::PY:::from pathlib import Path
:::PY:::
:::PY:::rp = os.environ["_PY_RPARENT"]
:::PY:::rt = os.environ["_PY_RT_HOME"]
:::PY:::rt_hex = rt.encode("utf-8").hex()
:::PY:::fnd = os.environ["_PY_FND"]
:::PY:::
:::PY:::k32 = ctypes.WinDLL("kernel32", use_last_error=True)
:::PY:::k32.CreateFileW.argtypes = [
:::PY:::    ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32,
:::PY:::    ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
:::PY:::]
:::PY:::k32.CreateFileW.restype = ctypes.c_void_p
:::PY:::k32.CloseHandle.argtypes = [ctypes.c_void_p]
:::PY:::k32.CloseHandle.restype = ctypes.c_int
:::PY:::k32.GetFileAttributesW.argtypes = [ctypes.c_wchar_p]
:::PY:::k32.GetFileAttributesW.restype = ctypes.c_uint32
:::PY:::
:::PY:::def _is_reparse(p):
:::PY:::    attrs = k32.GetFileAttributesW(p)
:::PY:::    return attrs != 0xFFFFFFFF and bool(attrs & 0x0400)
:::PY:::
:::PY:::os.makedirs(rp, exist_ok=True)
:::PY:::flock_path = os.path.join(rp, ".rt_install.flock")
:::PY:::invalid_handle = ctypes.c_void_p(-1).value
:::PY:::handle = None
:::PY:::for _ in range(450):
:::PY:::    cand = k32.CreateFileW(flock_path, 0xC0000000, 0, None, 4, 0x80, None)
:::PY:::    if cand and cand != invalid_handle:
:::PY:::        handle = cand
:::PY:::        break
:::PY:::    time.sleep(0.2)
:::PY:::if not handle:
:::PY:::    sys.exit(1)
:::PY:::
:::PY:::def _probe(py_exe):
:::PY:::    if not os.path.isfile(py_exe):
:::PY:::        return False
:::PY:::    try:
:::PY:::        return subprocess.run(
:::PY:::            [py_exe, "-B", "-c", "import sys,json,zipfile,xml.etree.ElementTree; assert sys.version_info>=(3,8)"],
:::PY:::            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15,
:::PY:::        ).returncode == 0
:::PY:::    except (OSError, subprocess.SubprocessError):
:::PY:::        return False
:::PY:::
:::PY:::def _unique_sibling(prefix):
:::PY:::    while True:
:::PY:::        cand = os.path.join(rp, "%s%s_%s" % (prefix, os.getpid(), uuid.uuid4().hex[:8]))
:::PY:::        if not os.path.lexists(cand):
:::PY:::            return cand
:::PY:::
:::PY:::rt_uv_hexes = {p.encode("utf-8").hex() for p in (rt, os.path.normpath(rt), os.path.realpath(rt)) if p}
:::PY:::
:::PY:::def _is_own_unverified(dir_p):
:::PY:::    uv = os.path.join(dir_p, ".rt_unverified")
:::PY:::    if _is_reparse(uv) or os.path.islink(uv) or not os.path.isfile(uv):
:::PY:::        return False
:::PY:::    try:
:::PY:::        return Path(uv).read_text(encoding="ascii") in rt_uv_hexes
:::PY:::    except (OSError, UnicodeDecodeError):
:::PY:::        return False
:::PY:::
:::PY:::def _write_safe_marker(dir_p, fname, data_b):
:::PY:::    mp = os.path.join(dir_p, fname)
:::PY:::    prev = None
:::PY:::    if os.path.lexists(mp):
:::PY:::        if _is_reparse(mp) or os.path.islink(mp) or not os.path.isfile(mp):
:::PY:::            raise OSError("unsafe marker target")
:::PY:::        with open(mp, "rb") as rf:
:::PY:::            prev = rf.read()
:::PY:::    tmp_mp = os.path.join(dir_p, ".%s.tmp_%s_%s" % (fname, os.getpid(), uuid.uuid4().hex[:8]))
:::PY:::    flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_BINARY", 0)
:::PY:::    try:
:::PY:::        mfd = os.open(tmp_mp, flags, 0o644)
:::PY:::        try:
:::PY:::            view = memoryview(data_b)
:::PY:::            while view:
:::PY:::                written = os.write(mfd, view)
:::PY:::                if written <= 0:
:::PY:::                    raise OSError("short write")
:::PY:::                view = view[written:]
:::PY:::        finally:
:::PY:::            os.close(mfd)
:::PY:::        if os.path.lexists(mp) and (_is_reparse(mp) or os.path.islink(mp) or not os.path.isfile(mp)):
:::PY:::            raise OSError("unsafe marker target")
:::PY:::        os.replace(tmp_mp, mp)
:::PY:::    except BaseException:
:::PY:::        try:
:::PY:::            if os.path.lexists(tmp_mp):
:::PY:::                os.remove(tmp_mp)
:::PY:::        except OSError:
:::PY:::            pass
:::PY:::        raise
:::PY:::    return prev
:::PY:::
:::PY:::def _restore_marker_file(dir_p, fname, prev):
:::PY:::    try:
:::PY:::        if prev is not None:
:::PY:::            _write_safe_marker(dir_p, fname, prev)
:::PY:::        else:
:::PY:::            mp = os.path.join(dir_p, fname)
:::PY:::            if os.path.lexists(mp) and not _is_reparse(mp) and not os.path.islink(mp):
:::PY:::                os.remove(mp)
:::PY:::    except OSError:
:::PY:::        pass
:::PY:::
:::PY:::def _restore_marker_state(dir_p, prev):
:::PY:::    try:
:::PY:::        pv_p = os.path.join(dir_p, ".rt_prev_target_home")
:::PY:::        if os.path.lexists(pv_p) and not _is_reparse(pv_p) and not os.path.islink(pv_p):
:::PY:::            os.remove(pv_p)
:::PY:::    except OSError:
:::PY:::        pass
:::PY:::    _restore_marker_file(dir_p, ".target_home", prev)
:::PY:::
:::PY:::def _finalize_restored_markers(dir_p):
:::PY:::    prev_p = os.path.join(dir_p, ".rt_prev_target_home")
:::PY:::    mk_p = os.path.join(dir_p, ".target_home")
:::PY:::    if os.path.lexists(prev_p) and not _is_reparse(prev_p) and not os.path.islink(prev_p) and os.path.isfile(prev_p):
:::PY:::        if not (os.path.lexists(mk_p) and (_is_reparse(mk_p) or os.path.islink(mk_p) or not os.path.isfile(mk_p))):
:::PY:::            try:
:::PY:::                os.replace(prev_p, mk_p)
:::PY:::            except OSError:
:::PY:::                pass
:::PY:::    elif os.path.lexists(mk_p) and not _is_reparse(mk_p) and not os.path.islink(mk_p):
:::PY:::        try:
:::PY:::            os.remove(mk_p)
:::PY:::        except OSError:
:::PY:::            pass
:::PY:::
:::PY:::def _run_locked():
:::PY:::    if os.path.lexists(rt) and (_is_reparse(rt) or os.path.islink(rt) or not os.path.isdir(rt)):
:::PY:::        return 1
:::PY:::
:::PY:::    unverified_rt = os.path.isdir(rt) and _is_own_unverified(rt)
:::PY:::
:::PY:::    if not os.path.lexists(rt) or unverified_rt:
:::PY:::        for cand_d in sorted(Path(rp).glob(".rt_bak_*")):
:::PY:::            if _is_reparse(str(cand_d)) or cand_d.is_symlink() or not cand_d.is_dir():
:::PY:::                continue
:::PY:::            mk = cand_d / ".target_home"
:::PY:::            if _is_reparse(str(mk)) or mk.is_symlink() or not mk.is_file():
:::PY:::                continue
:::PY:::            try:
:::PY:::                if mk.read_text(encoding="ascii") != rt_hex:
:::PY:::                    continue
:::PY:::            except (OSError, UnicodeDecodeError):
:::PY:::                continue
:::PY:::            if _probe(str(cand_d / "python.exe")):
:::PY:::                try:
:::PY:::                    rec_prev_uv = _write_safe_marker(str(cand_d), ".rt_unverified", os.path.realpath(rt).encode("utf-8").hex().encode("ascii"))
:::PY:::                except OSError:
:::PY:::                    continue
:::PY:::                dead_rec = ""
:::PY:::                if unverified_rt and os.path.lexists(rt):
:::PY:::                    dead_rec = _unique_sibling(".rt_dead_")
:::PY:::                    try:
:::PY:::                        os.replace(rt, dead_rec)
:::PY:::                    except OSError:
:::PY:::                        _restore_marker_file(str(cand_d), ".rt_unverified", rec_prev_uv)
:::PY:::                        return 1
:::PY:::                try:
:::PY:::                    os.replace(str(cand_d), rt)
:::PY:::                except OSError:
:::PY:::                    _restore_marker_file(str(cand_d), ".rt_unverified", rec_prev_uv)
:::PY:::                    if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt):
:::PY:::                        try:
:::PY:::                            os.replace(dead_rec, rt)
:::PY:::                        except OSError:
:::PY:::                            pass
:::PY:::                    continue
:::PY:::                except BaseException:
:::PY:::                    _restore_marker_file(str(cand_d), ".rt_unverified", rec_prev_uv)
:::PY:::                    if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt):
:::PY:::                        try:
:::PY:::                            os.replace(dead_rec, rt)
:::PY:::                        except OSError:
:::PY:::                            pass
:::PY:::                    raise
:::PY:::                commit_ok = False
:::PY:::                if _probe(os.path.join(rt, "python.exe")):
:::PY:::                    try:
:::PY:::                        os.remove(os.path.join(rt, ".rt_unverified"))
:::PY:::                        commit_ok = True
:::PY:::                    except OSError:
:::PY:::                        commit_ok = False
:::PY:::                if not commit_ok:
:::PY:::                    try:
:::PY:::                        if os.path.lexists(rt) and not os.path.exists(str(cand_d)):
:::PY:::                            os.replace(rt, str(cand_d))
:::PY:::                            _restore_marker_file(str(cand_d), ".rt_unverified", rec_prev_uv)
:::PY:::                    except OSError:
:::PY:::                        pass
:::PY:::                    if dead_rec and os.path.exists(dead_rec) and not os.path.lexists(rt):
:::PY:::                        try:
:::PY:::                            os.replace(dead_rec, rt)
:::PY:::                        except OSError:
:::PY:::                            pass
:::PY:::                    continue
:::PY:::                _finalize_restored_markers(rt)
:::PY:::                if dead_rec and os.path.exists(dead_rec):
:::PY:::                    shutil.rmtree(dead_rec, ignore_errors=True)
:::PY:::                return 0
:::PY:::
:::PY:::    if os.path.isdir(rt) and not _is_own_unverified(rt) and _probe(os.path.join(rt, "python.exe")):
:::PY:::        return 0
:::PY:::
:::PY:::    bak = _unique_sibling(".rt_bak_")
:::PY:::    dead = _unique_sibling(".rt_dead_")
:::PY:::    tmpn = _unique_sibling(".rt_new_")
:::PY:::    swap_armed = False
:::PY:::    verified_ok = False
:::PY:::    prev_mark = None
:::PY:::    try:
:::PY:::        shutil.copytree(fnd, tmpn, symlinks=True)
:::PY:::        _write_safe_marker(tmpn, ".rt_unverified", os.path.realpath(rt).encode("utf-8").hex().encode("ascii"))
:::PY:::        if os.path.lexists(rt):
:::PY:::            if unverified_rt:
:::PY:::                os.replace(rt, dead)
:::PY:::            else:
:::PY:::                mk_p = os.path.join(rt, ".target_home")
:::PY:::                if os.path.lexists(mk_p):
:::PY:::                    if _is_reparse(mk_p) or os.path.islink(mk_p) or not os.path.isfile(mk_p):
:::PY:::                        raise OSError("unsafe marker target")
:::PY:::                    with open(mk_p, "rb") as rf:
:::PY:::                        prev_mark = rf.read()
:::PY:::                    _write_safe_marker(rt, ".rt_prev_target_home", prev_mark)
:::PY:::                try:
:::PY:::                    _write_safe_marker(rt, ".target_home", rt_hex.encode("ascii"))
:::PY:::                    os.replace(rt, bak)
:::PY:::                except BaseException:
:::PY:::                    _restore_marker_state(rt, prev_mark)
:::PY:::                    raise
:::PY:::        swap_armed = True
:::PY:::        os.replace(tmpn, rt)
:::PY:::        if _probe(os.path.join(rt, "python.exe")):
:::PY:::            os.remove(os.path.join(rt, ".rt_unverified"))
:::PY:::            verified_ok = True
:::PY:::            if os.path.exists(bak):
:::PY:::                shutil.rmtree(bak, ignore_errors=True)
:::PY:::            if os.path.exists(dead):
:::PY:::                shutil.rmtree(dead, ignore_errors=True)
:::PY:::            return 0
:::PY:::    except BaseException:
:::PY:::        pass
:::PY:::    finally:
:::PY:::        if not verified_ok:
:::PY:::            if swap_armed and os.path.lexists(rt) and not os.path.lexists(tmpn):
:::PY:::                shutil.rmtree(rt, ignore_errors=True)
:::PY:::            if os.path.exists(tmpn):
:::PY:::                shutil.rmtree(tmpn, ignore_errors=True)
:::PY:::            if os.path.exists(bak) and not os.path.lexists(rt):
:::PY:::                try:
:::PY:::                    os.replace(bak, rt)
:::PY:::                    _finalize_restored_markers(rt)
:::PY:::                except OSError:
:::PY:::                    pass
:::PY:::            elif os.path.exists(dead) and not os.path.lexists(rt):
:::PY:::                try:
:::PY:::                    os.replace(dead, rt)
:::PY:::                except OSError:
:::PY:::                    pass
:::PY:::    return 1
:::PY:::
:::PY:::try:
:::PY:::    sys.exit(_run_locked())
:::PY:::finally:
:::PY:::    k32.CloseHandle(ctypes.c_void_p(handle))
