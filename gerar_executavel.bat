@echo off
setlocal
cd /d "%~dp0"

set "PYTHON=%LOCALAPPDATA%\Programs\Python\Python314\python.exe"
set "PYTHON_ARGS="
if exist "%PYTHON%" goto instalar

where py >nul 2>&1
if not errorlevel 1 (
	set "PYTHON=py"
	set "PYTHON_ARGS=-3.14"
	goto instalar
)

echo Python 3.14 nao foi encontrado.
goto erro

:instalar
%PYTHON% %PYTHON_ARGS% -m pip install -r "%~dp0INSTRUÇÕES\requirements.txt"
if errorlevel 1 goto erro

%PYTHON% %PYTHON_ARGS% -m pip install pyinstaller
if errorlevel 1 goto erro

%PYTHON% %PYTHON_ARGS% -m PyInstaller --noconfirm --clean --onefile --windowed --name AutomacaoRelatorios executar_automacao.py
if errorlevel 1 goto erro

echo Executavel criado em dist\AutomacaoRelatorios.exe
pause
endlocal
exit /b 0

:erro
echo Falha ao preparar ou gerar o executavel. Consulte a mensagem acima.
pause
endlocal
exit /b 1
