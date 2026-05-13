@echo off
:: Lanzador silencioso — usa pythonw para no mostrar consola
where pythonw >nul 2>&1
if %errorlevel% equ 0 (
    start "" pythonw "%~dp0pdf_to_word.py"
    exit /b
)
:: Fallback: python normal (muestra ventana de consola)
where python >nul 2>&1
if %errorlevel% equ 0 (
    start "" python "%~dp0pdf_to_word.py"
    exit /b
)
echo Python no encontrado. Instala Python desde https://python.org
pause
