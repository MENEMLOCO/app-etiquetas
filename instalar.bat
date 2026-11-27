@echo off
cd /d "%~dp0"
set PY=python
where py >nul 2>nul && set PY=py
echo Instalando lo necesario para el programa de etiquetas...
%PY% -m pip install --upgrade pillow qrcode pywin32
if errorlevel 1 (
  echo.
  echo No se pudo instalar. Revisa que Python este instalado con "Add python.exe to PATH".
  pause
  exit /b 1
)
echo.
echo Listo. Ya podes abrir Etiquetas.pyw con doble clic, o armar el .exe con crear_exe.bat
pause
