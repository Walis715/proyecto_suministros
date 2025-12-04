@echo off
:: -----------------------------------------------------------------
:: SCRIPT PARA INICIAR LA APLICACION DE CONTROL DE SUMINISTROS
:: -----------------------------------------------------------------

echo ===============================================================
echo               INICIANDO SERVIDOR DE SUMINISTROS...
echo            (Por favor, no cierres esta ventana)
echo ===============================================================

:: Se mueve a la carpeta donde esta este mismo script.
:: Esto es clave para que siempre funcione, sin importar desde donde se ejecute.
cd /d "%~dp0"

echo.
echo Activando el entorno virtual (venv)...
call .\venv\Scripts\activate

echo.
echo Entorno virtual activado. Iniciando la aplicacion (app.py)...
echo.

:: Ejecuta la aplicacion de Flask. La terminal se quedara aqui, mostrando los logs.
python app.py

echo.
echo La aplicacion se ha detenido.

:: La instruccion 'pause' es util. Si hay un error al iniciar,
:: la ventana no se cerrara de golpe y se podra leer el mensaje.
pause