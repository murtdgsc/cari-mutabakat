@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .env (
  copy .env.ornek .env >nul
  echo .env dosyasi olusturuldu. Not Defteri ile acip bilgileri doldurun, sonra tekrar calistirin.
  notepad .env
  pause
  exit /b
)
if not exist .venv (
  echo Ilk kurulum yapiliyor, biraz surebilir...
  python -m venv .venv || (echo Python bulunamadi. https://www.python.org adresinden kurun ve "Add to PATH" secin. & pause & exit /b)
  .venv\Scripts\pip install -r requirements.txt
)
start "" http://localhost:5000
.venv\Scripts\python app.py
pause
