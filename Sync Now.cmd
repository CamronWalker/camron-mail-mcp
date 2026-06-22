@echo off
REM Double-click to run an on-demand mail sync with visible progress.
title Camron Mail Sync
echo Running mail sync (attaching to Outlook)...
echo.
cscript //nologo "%~dp0SyncAllMail.vbs"
echo.
pause
