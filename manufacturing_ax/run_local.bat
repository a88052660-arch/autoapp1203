@echo off
cd /d "%~dp0"
if not exist .venv\Scripts\streamlit.exe (
  echo 가상환경이 없습니다. README.md의 설치 단계를 먼저 실행하세요.
  pause
  exit /b 1
)
.venv\Scripts\streamlit.exe run app.py
pause
