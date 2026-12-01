@echo off
setlocal
cd /d "%~dp0"
echo Iniciando automacao...
set "PYTHON=%LocalAppData%\Programs\Python\Python314\python.exe"
if exist "%PYTHON%" (
	"%PYTHON%" "%~dp0executar_automacao.py"
	set "codigo=%errorlevel%"
	goto finalizar
)
where py >nul 2>&1
if not errorlevel 1 (
	py -3.14 "%~dp0executar_automacao.py"
	set "codigo=%errorlevel%"
	goto finalizar
)
echo Python 3.14 nao foi encontrado neste computador.
echo Instale Python 3.14 ou configure o caminho em executar_automacao.bat.
set "codigo=1"
goto finalizar

:finalizar
echo.
if "%codigo%"=="0" (
	echo Automacao encerrada.
) else (
	echo A automacao terminou com erro. Codigo: %codigo%
)
pause
endlocal
exit /b %codigo%
