@echo off
rem ---------------------------------------------------------------------------
rem  Stop the bot AND its auto-restart loop (double-click to run).
rem ---------------------------------------------------------------------------
rem 1) kill the restart loop first, so it won't respawn the bot
wmic process where "name='cmd.exe' and commandline like '%%run_bot_loop.cmd%%'" call terminate >nul 2>&1
rem 2) kill the bot process itself
wmic process where "name='python.exe' and commandline like '%%bot.py%%'" call terminate >nul 2>&1
echo Bot stopped.
timeout /t 3 /nobreak >nul
