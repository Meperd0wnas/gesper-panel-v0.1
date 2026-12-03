@echo off
setlocal
rem ---------------------------------------------------------------------------
rem Instala el Panel GESPER {{VERSION}} para el usuario actual de Windows.
rem
rem No necesita permisos de administrador, Node.js ni certificados:
rem   1. copia el manifiesto y "{{ACTIVACION}}" a %LOCALAPPDATA%\GESPER;
rem   2. registra el manifiesto en HKCU\...\WEF\Developer, la misma clave que
rem      usa office-addin-debugging;
rem   3. crea el acceso directo "Panel GESPER" en el escritorio;
rem   4. abre el libro de activacion. Excel no carga un complemento solo por
rem      estar en esa clave: lo activa al abrir un libro que lo trae, y el
rem      boton dura mientras ese libro siga abierto.
rem El panel se carga desde {{URL}}
rem
rem Plantilla: instalador/ del repositorio. La genera scripts/empaquetar.js;
rem solo caracteres ASCII (cmd.exe lee este archivo con la pagina de codigos
rem de la consola).
rem ---------------------------------------------------------------------------

set "ID={{ID}}"
set "ORIGEN=%~dp0"
set "DESTINO=%LOCALAPPDATA%\GESPER"
set "LIBRO={{ACTIVACION}}"
set "CLAVE=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"

echo.
echo   Panel GESPER {{VERSION}} - instalacion
echo   ------------------------------------------------
echo.

if not exist "%ORIGEN%manifest.xml" goto :sin_archivos
if not exist "%ORIGEN%%LIBRO%" goto :sin_archivos

rem Excel lee el registro al arrancar, y bloquea el libro de activacion si esta abierto.
:esperar_excel
tasklist /fi "imagename eq EXCEL.EXE" 2>nul | findstr /i "EXCEL.EXE" >nul
if errorlevel 1 goto :instalar
echo   Excel esta abierto. Guarda tu trabajo, cierra TODAS las ventanas de
echo   Excel y despues pulsa una tecla aqui para seguir.
echo   ^(Si ya no hay ninguna ventana y el aviso sigue, cierra Excel desde el
echo   Administrador de tareas.^)
pause >nul
echo.
goto :esperar_excel

:instalar
if not exist "%DESTINO%" mkdir "%DESTINO%"
copy /y "%ORIGEN%manifest.xml" "%DESTINO%\manifest.xml" >nul
if errorlevel 1 goto :fallo_copia
copy /y "%ORIGEN%%LIBRO%" "%DESTINO%\%LIBRO%" >nul
if errorlevel 1 goto :fallo_copia

reg add "%CLAVE%" /v "%ID%" /t REG_SZ /d "%DESTINO%\manifest.xml" /f >nul
if errorlevel 1 goto :fallo_registro
echo   [1 de 3] Panel registrado en Excel.

rem El escritorio puede estar en OneDrive: la ruta se le pregunta a Windows.
powershell -NoProfile -Command "try { $ErrorActionPreference = 'Stop'; $a = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) 'Panel GESPER.lnk')); $a.TargetPath = Join-Path $env:DESTINO $env:LIBRO; $a.Description = 'Activa el Panel GESPER en Excel'; $a.Save() } catch { exit 1 }" >nul 2>&1
if errorlevel 1 goto :sin_acceso
echo   [2 de 3] Acceso directo "Panel GESPER" creado en el escritorio.
goto :activar

:sin_acceso
echo   [2 de 3] No pude crear el acceso directo en el escritorio. El panel
echo            funciona igual: en su lugar, abre este archivo:
echo            %DESTINO%\%LIBRO%

:activar
echo   [3 de 3] Abriendo Excel con el libro de activacion...
start "" "%DESTINO%\%LIBRO%"
echo.
echo   LISTO. Ahora, en Excel:
echo.
echo   1. Si ves la barra amarilla "Vista protegida", pulsa el boton
echo      "Habilitar edicion". El panel se abre a la derecha.
echo   2. Minimiza ese libro. NO LO CIERRES mientras trabajas.
echo   3. Abre tu libro GESPER y pulsa "Panel GESPER" en la ficha Inicio.
echo.
echo   Los proximos dias, empieza con el acceso directo "Panel GESPER" del
echo   escritorio. Los detalles estan en "Manual del Panel GESPER".
echo.
pause
exit /b 0

:sin_archivos
echo   Faltan archivos junto a este instalador.
echo.
echo   Descomprime el ZIP completo ^(clic derecho sobre el ZIP, "Extraer todo"^)
echo   y ejecuta "Instalar Panel GESPER" desde la carpeta descomprimida.
goto :fin_con_error

:fallo_copia
echo   No pude copiar los archivos del panel a:
echo   %DESTINO%
goto :fin_con_error

:fallo_registro
echo   Windows no dejo registrar el panel en Excel. Puede que una politica de
echo   la empresa lo impida. Muestrale este mensaje a TI:
echo   %CLAVE%
goto :fin_con_error

:fin_con_error
echo.
echo   El panel NO quedo instalado.
echo.
pause
exit /b 1
