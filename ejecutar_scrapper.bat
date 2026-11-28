@echo off
setlocal
python -B "%~dp0scrapper_linkedin.py" --interval-minutes 30 %*
if errorlevel 1 (
    echo El scrapper termino con un error. Revisa el mensaje anterior.
    pause
    exit /b 1
)
