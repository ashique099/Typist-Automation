@echo off
REM Claude API key test - batata hai key chal rahi hai ya nahi, aur kyon nahi.
cd /d %~dp0
if exist settings.bat call "%~dp0settings.bat"
if exist .venv\Scripts\python.exe (
  .venv\Scripts\python test_api_key.py %*
) else (
  py -3 test_api_key.py %* 2>nul || python test_api_key.py %*
)
pause
