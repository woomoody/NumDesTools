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
pwsh -NoProfile -NonInteractive -Command "$ErrorActionPreference='Stop'; $stage=$env:XLL64+'.stage-'+[Guid]::NewGuid().ToString('N'); try { Copy-Item -LiteralPath $env:SRC64 -Destination $stage; if ((Get-FileHash -LiteralPath $env:SRC64).Hash -ne (Get-FileHash -LiteralPath $stage).Hash) { throw 'Package hash mismatch' }; if (Test-Path -LiteralPath $env:XLL64) { [IO.File]::Replace($stage,$env:XLL64,[NullString]::Value) } else { [IO.File]::Move($stage,$env:XLL64) } } finally { if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Force } }"
if errorlevel 1 exit /b 1
echo [64bit] %XLL64% generated.
endlocal & exit /b 0

:BuildAndPack
dotnet build "%PROJ_ROOT%NumDesTools\NumDesTools.csproj" -c Release -p:EnablePackaging=true -p:RunExcelDnaSetDebuggerOptions=false
if errorlevel 1 exit /b 1
endlocal & exit /b 0
