@echo off
cd /d "%~dp0"
where pythonw >nul 2>nul && (start "" pythonw "주간운영계획.py" & exit /b)
where pyw >nul 2>nul && (start "" pyw "주간운영계획.py" & exit /b)
python "주간운영계획.py"
pause
