@echo off
chcp 65001 >nul
echo Открываю сообщение в Блокноте...
start /wait notepad "%~dp0message.txt"
echo Открываю список получателей в Excel...
start /wait "" "%~dp0recipients.xlsx"
echo.
python "%~dp0send.py"
pause
