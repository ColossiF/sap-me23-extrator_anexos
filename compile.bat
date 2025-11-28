@echo off
setlocal
echo =============================================
echo   Compilador SAP ME23 - Download de Anexos
echo =============================================
echo.

set /p PYFILE=Digite o nome do arquivo .py (ex: anexos_gui_v11.py): 
if "%PYFILE%"=="" (
    echo Erro: Nenhum nome informado.
    pause
    exit /b
)

if not exist "%PYFILE%" (
    echo Erro: O arquivo "%PYFILE%" nao foi encontrado nesta pasta.
    pause
    exit /b
)

set NAME=Baixar_Anexos_ME23
set ICON=icon.ico

echo.
echo Compilando "%PYFILE%" ...
echo.

pyinstaller --onefile --noconsole --icon "%ICON%" --name "%NAME%" "%PYFILE%"

echo.
echo =============================================
echo   Compilacao concluida!
echo   Executavel: dist\%NAME%.exe
echo =============================================
pause
endlocal
