@echo off
rem ---------------------------------------------------------------------------
rem  Auto-restart wrapper for the Telegram catalog bot.
rem  If the bot process exits (crash / network drop), wait 10s and start again.
rem  Output is appended to tmp\bot.log. Launched hidden by run_bot_hidden.vbs.
rem ---------------------------------------------------------------------------
setlocal
set "PROJ=C:\Users\mans-PK\Documents\cloude local\catalog-bot"
set "PYTHONUTF8=1"
cd /d "%PROJ%"

:loop
echo [%date% %time%] bot start >> "%PROJ%\tmp\bot.log"
".venv\Scripts\python.exe" "bot.py" >> "%PROJ%\tmp\bot.log" 2>&1
echo [%date% %time%] bot exited (code %errorlevel%), restart in 10s >> "%PROJ%\tmp\bot.log"
ping -n 11 127.0.0.1 >nul 2>&1
goto loop
