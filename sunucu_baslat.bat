@echo off
cd /d "%~dp0"
echo ============================================
echo  Portfoy Takip - Yerel Sunucu
echo ============================================
echo.
echo Bilgisayardan:  http://localhost:8080
echo Telefondan (ayni Wi-Fi aginda): asagidaki IPv4 adresini kullanin
echo   ornek: http://192.168.1.25:8080
echo.
ipconfig | findstr /i "IPv4"
echo.
start "" "http://localhost:8080/index.html"
python -m http.server 8080
pause
