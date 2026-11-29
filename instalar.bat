@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

for %%f in (app.py abrir.bat requirements.txt) do if not exist "%%f" (
  echo Falta o arquivo %%f. O antivirus pode ter posto em quarentena: restaure de la, ou baixe o programa de novo.
  pause
  exit /b 1
)
(echo.>".teste_de_gravacao") 2>nul || goto somente_leitura
del ".teste_de_gravacao"
if not "%CD:~150,1%"=="" goto caminho_longo

set "TENTOU="
:achar_python
set "PY="
py -3 -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>&1 && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>&1 && set "PY=python"
if not defined PY for /d %%d in ("%LOCALAPPDATA%\Programs\Python\Python3*" "%ProgramFiles%\Python3*") do (
  "%%~d\python.exe" -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>&1 && set PY="%%~d\python.exe"
)
if defined PY goto python_ok
if defined TENTOU goto link_python
echo O Python 3.10 ou mais novo nao foi encontrado neste computador.
where winget >nul 2>&1 || goto link_python
set "R="
set /p "R=Instalar o Python agora, so para o seu usuario (nao precisa de administrador)? [s/N] "
if /i not "%R%"=="s" goto link_python
set "TENTOU=1"
winget install -e --id Python.Python.3.13 --scope user --silent --accept-package-agreements --accept-source-agreements
goto achar_python

:link_python
echo Instale o Python pelo site https://www.python.org/downloads/ ^(marque "Add python.exe to PATH"^) e rode instalar.bat de novo.
pause
exit /b 1

:python_ok
echo Preparando o programa...
set "VPY=.venv\Scripts\python.exe"
if exist "%VPY%" "%VPY%" -c "" >nul 2>&1 || rmdir /s /q .venv 2>nul
if not exist "%VPY%" %PY% -m venv .venv || goto erro
"%VPY%" -c "from openpyxl import load_workbook" >nul 2>&1 && goto pacotes_ok
"%VPY%" -m pip install -q --disable-pip-version-check --timeout 15 --retries 1 --force-reinstall -r requirements.txt || goto sem_pip
:pacotes_ok
"%VPY%" app.py --verificar || goto parou

"%VPY%" baixar_base.py --perguntar
if /i "%~1"=="/seguir" exit /b 0

echo.
echo Pronto. Para abrir: abrir.bat
pause
exit /b 0

:caminho_longo
echo O caminho desta pasta e longo demais para o Windows ^(mais de 150 letras^):
echo %CD%
echo Mova a pasta do programa para um lugar mais curto, como Documentos, e rode instalar.bat de novo.
pause
exit /b 1

:somente_leitura
echo Esta pasta nao aceita gravacao: %CD%
echo Mova a pasta do programa para Documentos e rode instalar.bat de novo.
pause
exit /b 1

:sem_pip
echo.
echo Nao deu para baixar o openpyxl, que o programa usa para ler planilhas ^(pypi.org^).
echo Na rede da empresa, o proxy ou o firewall costuma bloquear: peca para a TI liberar pypi.org e
echo files.pythonhosted.org, ou rode instalar.bat uma vez em outra rede ^(o celular roteando serve^).
pause
exit /b 1

:erro
echo.
echo A instalacao parou. Rode instalar.bat de novo; se repetir, reinstale o Python.
:parou
pause
exit /b 1
