@echo off
rem Starts the PPTX clipboard helper for Pipeline Drawer (keep this window open while using it)
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0pptx-clipboard-helper.ps1"
