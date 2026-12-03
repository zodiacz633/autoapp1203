@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  py -3.13 -m venv .venv
  if errorlevel 1 py -3 -m venv .venv
)
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
pip install -r requirements.txt
python batch.py
if errorlevel 1 echo 처리 중 오류가 발생했습니다. 위 오류 메시지를 확인하세요.
pause
