@echo off
:: Launch the Document Review Agent app
:: Double-click this file to start

cd /d "%~dp0"
pythonw review_app.py

:: If pythonw fails (not on PATH), try python
if errorlevel 1 (
    python review_app.py
)
