
@echo off
set "cacheDir=C:\Users\dentonlt\AppData\Local\Microsoft\Office\16.0\Wef"

:: if Word is running ... abort. Can't clear cache yet.
tasklist | findstr /I "WINWORD.EXE" >NUL
if "%ERRORLEVEL%"=="0" (
    echo Word is running - close that, first.
	exit /b
) 

if not exist "%cacheDir%" (
    echo Word cache folder not found. Aborting.
    exit /b
)

cd /d "%cacheDir%"

:: Delete all files in the root and subdirectories
:: /s recurse (subdirectories)
:: /f force
:: /q quiet
del /s /f /q *

:: Delete all empty subdirectories remaining
for /f "delims=" %%i in ('dir /b /ad') do rmdir /s /q "%%i"

echo "Done clearing %cacheDir%"