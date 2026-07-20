@echo off
REM One-time (idempotent) pass: re-open every already-synced message in Outlook
REM and backfill any real attachments that are missing on disk. Safe to re-run.
REM Outlook must be open and logged in.
title Camron Mail - Repair Attachments
echo Repairing attachments across the whole synced archive...
echo (re-opens each message in Outlook; this can take several minutes)
echo.
cscript //nologo "%~dp0SyncAllMail.vbs" /repair
echo.
pause
