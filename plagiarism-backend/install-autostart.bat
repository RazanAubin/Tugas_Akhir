@echo off
echo Mendaftarkan Plagiarism Backend ke Windows Startup...

set STARTUP_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup
set BAT_FILE=F:\UPJ\UPJ\Kodingan TA\plagiarism-backend\start-server.bat

copy "%BAT_FILE%" "%STARTUP_DIR%\plagiarism-backend.bat"

echo.
echo ✅ Berhasil! Backend akan otomatis jalan saat Windows nyala.
echo    File disalin ke: %STARTUP_DIR%
pause