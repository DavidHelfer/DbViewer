@echo off
echo ============================================
echo  DbViewer - Instalacao de Dependencias
echo ============================================
echo.
echo Instalando pyodbc e openpyxl...
python -m pip install pyodbc openpyxl
echo.
echo ============================================
echo  Instalacao concluida!
echo  Execute:  python dbviewer.py
echo ============================================
pause
