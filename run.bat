@echo off
title AI Catalogue Maker + Office Tools
cd /d %~dp0
if not exist .venv (
  echo First run: installing dependencies, please wait...
  py -m venv .venv
  .venv\Scripts\pip install -r requirements.txt
)
echo Starting... open http://127.0.0.1:8765 in your browser
start http://127.0.0.1:8765
.venv\Scripts\python backend\app.py
pause
