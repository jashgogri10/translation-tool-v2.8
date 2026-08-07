@echo off
title Build TranslationTool.exe
color 0A
cd /d "%~dp0"
echo.
echo  ============================================================
echo   BUILD STANDALONE EXE — Translation Tool v2.7
echo  ============================================================
echo.

python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python not found. Install from python.org
    pause & exit /b 1
)

echo [1/3] Installing build tools...
python -m pip install pyinstaller streamlit python-docx lxml openpyxl --quiet
if %errorlevel% neq 0 ( echo [ERROR] pip failed & pause & exit /b 1 )

echo [2/3] Building EXE (3-5 minutes)...

:: Collect streamlit package data
for /f "delims=" %%i in ('python -c "import streamlit; import os; print(os.path.dirname(streamlit.__file__))"') do set STDIR=%%i

pyinstaller --clean --noconfirm ^
    --name TranslationTool ^
    --onedir ^
    --noconsole ^
    --add-data "rules;rules" ^
    --add-data ".streamlit;.streamlit" ^
    --add-data "%STDIR%;streamlit" ^
    --add-data "app.py;." ^
    --add-data "processor.py;." ^
    --add-data "parser_engine.py;." ^
    --add-data "rules_engine.py;." ^
    --add-data "replacement_engine.py;." ^
    --add-data "run_mapper.py;." ^
    --add-data "highlighter.py;." ^
    --add-data "glossary_engine.py;." ^
    --add-data "sop_loader.py;." ^
    --add-data "spanish_tab_processor.py;." ^
    --add-data "verification_report_engine.py;." ^
    --add-data "comparison_engine.py;." ^
    --add-data "models.py;." ^
    --add-data "config.py;." ^
    --add-data "utils.py;." ^
    --hidden-import streamlit ^
    --hidden-import streamlit.runtime ^
    --hidden-import streamlit.runtime.scriptrunner ^
    --hidden-import streamlit.web ^
    --hidden-import streamlit.web.cli ^
    --hidden-import streamlit.components ^
    --hidden-import docx ^
    --hidden-import lxml ^
    --hidden-import lxml.etree ^
    --hidden-import openpyxl ^
    --hidden-import openpyxl.styles ^
    --collect-all streamlit ^
    --collect-all altair ^
    launcher.py

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Build failed. See errors above.
    pause & exit /b 1
)

echo.
echo [3/3] Creating launch wrapper...

:: Create a simple wrapper bat inside dist/TranslationTool/
echo @echo off > "dist\TranslationTool\START.bat"
echo cd /d "%%~dp0" >> "dist\TranslationTool\START.bat"
echo start "" TranslationTool.exe >> "dist\TranslationTool\START.bat"

echo.
echo  ============================================================
echo   SUCCESS!
echo   Folder: dist\TranslationTool\
echo   Share the entire TranslationTool folder with your team.
echo   They run: TranslationTool.exe (or START.bat)
echo  ============================================================
echo.
pause
