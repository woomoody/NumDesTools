@echo off
setlocal

set "PACK_DIR=%~dp0"
for %%I in ("%PACK_DIR%.") do set "PROJ_ROOT=%%~dpI"

rem Existing manual/debug launchers call this without a source. Rebuild explicitly;
rem the opted-in PostBuildEvent calls us again WITH its current output path (no recursion).
if "%~1"=="" goto :BuildAndPack
if /i "%~1"=="/y" goto :BuildAndPack

set "SRC64=%PROJ_ROOT%NumDesTools\bin\Release\net9.0-windows\publish\NumDesTools-AddIn64-packed.xll"
set "XLL64=%PACK_DIR%NumDesToolsPack64.xll"
rem Explicit source supports isolated/custom MSBuild output. Optional destination is a test seam.
if not "%~1"=="" if /i not "%~1"=="/y" set "SRC64=%~f1"
if not "%~2"=="" set "XLL64=%~f2"

echo Source: %SRC64%

if not exist "%SRC64%" (
    echo [64bit] Source not found. Build Release with -p:EnablePackaging=true first.
    exit /b 1
)

rem Copy to a same-volume stage, verify, then atomically replace; never delete the usable package first.
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -NonInteractive -Command "$ErrorActionPreference='Stop'; function GetHash([string]$p) { $s=[IO.File]::OpenRead($p); $h=[Security.Cryptography.SHA256]::Create(); try { [Convert]::ToBase64String($h.ComputeHash($s)) } finally { $s.Dispose(); $h.Dispose() } }; $stage=$env:XLL64+'.stage-'+[Guid]::NewGuid().ToString('N'); try { [IO.File]::Copy($env:SRC64,$stage); if ((GetHash $env:SRC64) -ne (GetHash $stage)) { throw 'Package hash mismatch' }; if ([IO.File]::Exists($env:XLL64)) { [IO.File]::Replace($stage,$env:XLL64,[NullString]::Value) } else { [IO.File]::Move($stage,$env:XLL64) } } finally { if ([IO.File]::Exists($stage)) { [IO.File]::Delete($stage) } }"
if errorlevel 1 exit /b 1
echo [64bit] %XLL64% generated.
endlocal & exit /b 0

:BuildAndPack
dotnet build "%PROJ_ROOT%NumDesTools\NumDesTools.csproj" -c Release -p:EnablePackaging=true -p:RunExcelDnaSetDebuggerOptions=false
if errorlevel 1 exit /b 1
endlocal & exit /b 0
