@echo off
setlocal EnableExtensions
title Assembly Works - fix Word read-only (Protected View)

echo ============================================================
echo  Assembly Works - fix Word opening documents as read-only
echo ============================================================
echo.
echo  This does two things:
echo.
echo    1. Tells Word to trust this folder and your Downloads
echo       folder, so it stops using Protected View for them.
echo    2. Removes the "this file came from the internet" mark
echo       from documents and zips you have already downloaded.
echo.
echo  Nothing is deleted and no document is changed. Close Word
echo  before continuing.
echo.
pause
echo.

set "GENFOLDER=%~dp0"
set "KEYROOT=HKCU\Software\Microsoft\Office"

echo [1/2] Trusting folders in Word...
for %%V in (16.0 15.0) do (
  reg query "%KEYROOT%\%%V\Word" >nul 2>&1 && (
    reg add "%KEYROOT%\%%V\Word\Security\Trusted Locations\AWIncorpDocs" /v Path /t REG_SZ /d "%GENFOLDER%" /f >nul 2>&1
    reg add "%KEYROOT%\%%V\Word\Security\Trusted Locations\AWIncorpDocs" /v AllowSubfolders /t REG_DWORD /d 1 /f >nul 2>&1
    reg add "%KEYROOT%\%%V\Word\Security\Trusted Locations\AWIncorpDocs" /v Description /t REG_SZ /d "AW Incorp Docs Generator" /f >nul 2>&1
    reg add "%KEYROOT%\%%V\Word\Security\Trusted Locations\AWDownloads" /v Path /t REG_SZ /d "%USERPROFILE%\Downloads\" /f >nul 2>&1
    reg add "%KEYROOT%\%%V\Word\Security\Trusted Locations\AWDownloads" /v AllowSubfolders /t REG_DWORD /d 1 /f >nul 2>&1
    reg add "%KEYROOT%\%%V\Word\Security\Trusted Locations\AWDownloads" /v Description /t REG_SZ /d "Downloads - AW generated packs" /f >nul 2>&1
    echo       Office %%V : trusted this folder and Downloads.
  )
)
echo.

echo [2/2] Unblocking documents already downloaded...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$p=@('%USERPROFILE%\Downloads','%GENFOLDER%'); $n=0; foreach($d in $p){ if(Test-Path -LiteralPath $d){ Get-ChildItem -LiteralPath $d -Recurse -Include *.docx,*.doc,*.zip -ErrorAction SilentlyContinue | ForEach-Object { try{ Unblock-File -LiteralPath $_.FullName -ErrorAction Stop; $n++ }catch{} } } }; Write-Host ('      Unblocked ' + $n + ' file(s).')"

echo.
echo ============================================================
echo  Done. Close Word completely, then open a document again.
echo  New downloads are covered too - the trusted-folder setting
echo  is permanent, so you should not need to run this again.
echo ============================================================
echo.
pause
