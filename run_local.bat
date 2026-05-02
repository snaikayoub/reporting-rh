@echo off
setlocal

REM Local mode (data stored in ./app_data)
set REPORTING_RH_DATA_DIR=%~dp0app_data

streamlit run "%~dp0app.py"
