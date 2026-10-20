@echo off
cd /d "%~dp0"
where py >nul 2>nul && (py -3 server.py & goto :eof)
where python >nul 2>nul && (python server.py & goto :eof)
echo Python 3 not found. Install Python 3.12+ or add runtime\python\pythonw.exe.
pause
