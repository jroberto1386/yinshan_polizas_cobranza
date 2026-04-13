@echo off
cd /d "%~dp0"
python -m venv venv 2>nul
call venv\Scripts\activate
pip install flask openpyxl pandas -q
echo.
echo ========================================
echo   Cobranza CFDI ^ Yinshan ^ Puerto 5052
echo   http://localhost:5052
echo ========================================
python app.py
pause
