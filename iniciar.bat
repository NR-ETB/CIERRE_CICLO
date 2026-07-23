@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
  py -3 app.py
  goto :end
)

where python >nul 2>nul
if %errorlevel%==0 (
  python app.py
  goto :end
)

echo No se encontro Python 3 en el equipo.
echo Instala Python 3.11 o superior y vuelve a ejecutar este archivo.
pause

:end
if not %errorlevel%==0 pause
endlocal
