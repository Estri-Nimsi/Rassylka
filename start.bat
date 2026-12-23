@echo off
chcp 65001 > nul
start msedge --remote-debugging-port=9222 --user-data-dir="%TEMP%\EdgeMailBot" "https://mpgu.su"
echo ¬ойдите в почту в открывшемс€ браузере, закройте MasRas.xlsm и нажмите любую клавишу дл€ старта рассылки...
pause > nul
node send.js
pause
