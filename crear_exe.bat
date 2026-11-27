@echo off
cd /d "%~dp0"
set PY=python
where py >nul 2>nul && set PY=py
echo Armando Etiquetas.exe (tarda uno o dos minutos)...
%PY% -m pip install --upgrade pyinstaller pillow qrcode pywin32
%PY% -m PyInstaller --noconfirm --clean --onefile --windowed --name Etiquetas --icon icono.ico --add-data "icono.ico;." --hidden-import win32timezone Etiquetas.pyw
if not exist "dist\Etiquetas.exe" (
  echo.
  echo No se pudo armar el .exe. Mira los mensajes de arriba.
  pause
  exit /b 1
)
copy /y "dist\Etiquetas.exe" "Etiquetas.exe" >nul
rmdir /s /q build >nul 2>nul
rmdir /s /q dist >nul 2>nul
del /q Etiquetas.spec >nul 2>nul
echo.
echo Listo: Etiquetas.exe quedo en esta carpeta. Lo podes copiar a cualquier PC con Windows.
pause
