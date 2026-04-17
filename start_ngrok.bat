@echo off
chcp 65001 > nul
echo ================================================
echo  STAYHOME 個別支援計画ツール (インターネット公開)
echo ================================================
echo.
echo [1] アプリを起動します...
start "STAYHOME Server" cmd /k "cd /d %~dp0 && python start.py"

echo [2] 少し待ってからngrokを起動します...
timeout /t 3 /nobreak > nul

echo [3] ngrokでURLを発行します...
echo.
echo ★ 表示される "Forwarding" のURLをコピーして共有してください ★
echo   例: https://xxxx-xxx-xxx.ngrok-free.app
echo.
ngrok http 5050 --log=stdout
