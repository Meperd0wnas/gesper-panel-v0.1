@echo off
setlocal
rem ---------------------------------------------------------------------------
rem Desinstala el Panel GESPER para el usuario actual de Windows: borra el
rem registro en Excel, el acceso directo del escritorio y los archivos de
rem %LOCALAPPDATA%\GESPER. No toca ningun otro libro de Excel.
rem
rem Plantilla: instalador/ del repositorio. Solo caracteres ASCII.
rem ---------------------------------------------------------------------------

set "ID={{ID}}"
set "DESTINO=%LOCALAPPDATA%\GESPER"
set "LIBRO={{ACTIVACION}}"
set "CLAVE=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"

echo.
echo   Panel GESPER - desinstalacion
echo   ------------------------------------------------
echo.

rem Con el libro de activacion abierto, Windows no deja borrarlo.
:esperar_excel
tasklist /fi "imagename eq EXCEL.EXE" 2>nul | findstr /i "EXCEL.EXE" >nul
if errorlevel 1 goto :desinstalar
echo   Excel esta abierto. Guarda tu trabajo, cierra TODAS las ventanas de
echo   Excel y despues pulsa una tecla aqui para seguir.
pause >nul
echo.
goto :esperar_excel

:desinstalar
reg delete "%CLAVE%" /v "%ID%" /f >nul 2>&1
reg delete "%CLAVE%\%ID%" /f >nul 2>&1
if exist "%DESTINO%\manifest.xml" del /q "%DESTINO%\manifest.xml"
if exist "%DESTINO%\%LIBRO%" del /q "%DESTINO%\%LIBRO%"
rmdir "%DESTINO%" 2>nul
powershell -NoProfile -Command "$a = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Panel GESPER.lnk'; if (Test-Path -LiteralPath $a) { Remove-Item -LiteralPath $a }" >nul 2>&1

reg query "%CLAVE%" /v "%ID%" >nul 2>&1
if not errorlevel 1 goto :quedo_algo
if exist "%DESTINO%\%LIBRO%" goto :quedo_algo

echo   LISTO: el Panel GESPER se quito de este equipo.
echo   Tus libros GESPER no se tocaron.
echo.
pause
exit /b 0

:quedo_algo
echo   No pude quitar todo. Reinicia el equipo y vuelve a ejecutar este
echo   archivo. Si sigue igual, muestrale este mensaje a TI:
echo   %CLAVE%
echo   %DESTINO%
echo.
pause
exit /b 1
