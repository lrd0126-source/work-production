@echo off
cd /d "%~dp0"
echo 필요한 구성요소(openpyxl, xlrd)를 설치합니다...
echo.
python -m pip install --upgrade openpyxl xlrd
if errorlevel 1 py -m pip install --upgrade openpyxl xlrd
echo.
echo 설치가 끝났어요. 이제 "실행.bat"를 더블클릭하세요.
pause
