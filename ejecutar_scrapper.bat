@echo off
setlocal
pushd "%~dp0" || exit /b 1
python -B "scrapper_linkedin.py" --interval-minutes 30 %*
set "SCRAPPER_EXIT=%errorlevel%"
popd
if not "%SCRAPPER_EXIT%"=="0" (
    echo El scrapper termino con un error. Revisa el mensaje anterior.
    pause
)
exit /b %SCRAPPER_EXIT%
