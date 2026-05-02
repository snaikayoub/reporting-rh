@echo off
setlocal

REM Centralized mode example.
REM Change this path to a shared folder on your server.
set REPORTING_RH_DATA_DIR=D:\reporting-rh-data

REM Optional explicit DB path
set REPORTING_RH_DB_PATH=%REPORTING_RH_DATA_DIR%\reporting_rh.sqlite

streamlit run "%~dp0app.py" --server.address 0.0.0.0 --server.port 8501
