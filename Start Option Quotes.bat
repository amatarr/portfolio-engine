@echo off
cd /d "%~dp0"
echo Starting the LSEG option price push loop (Option Feed Prototype.xlsx -> Supabase -> Streamlit).
echo Open Option Feed Prototype.xlsx first, in an Excel where the LSEG tab is signed in.
echo Closing this window stops the option updates.
echo.

:loop
py push_option_quotes.py
echo.
echo Push loop exited unexpectedly -- restarting in 5 seconds...
timeout /t 5 /nobreak >nul
goto loop
