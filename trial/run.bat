@echo off
chcp 65001 >nul
if not exist .venv (python -m venv .venv & .venv\Scripts\pip install -r requirements.txt)
start http://127.0.0.1:8765
.venv\Scripts\python server.py
