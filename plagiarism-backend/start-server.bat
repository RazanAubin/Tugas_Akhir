@echo off
REM Jalankan backend Python
start /min "" "C:\Program Files\PlagiarismDetector\backend\plagiarism-backend.exe"

REM Jalankan server untuk add-in HTML
start /min "" cmd /c "npx serve C:\Program Files\PlagiarismDetector\addin\dist -p 3000 --ssl-cert %APPDATA%\.office-addin-dev-certs\localhost.crt --ssl-key %APPDATA%\.office-addin-dev-certs\localhost.key"
exit