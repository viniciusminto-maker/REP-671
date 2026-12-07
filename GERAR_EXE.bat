@echo off
cd /d "%~dp0"
echo ============================================================
echo   Gerando RelogiosExcelAFD.exe
echo ============================================================

set PY=
where python >nul 2>nul && set PY=python
if "%PY%"=="" (where py >nul 2>nul && set PY=py)
if "%PY%"=="" (
  echo [ERRO] Python nao encontrado. Instale em python.org e marque "Add Python to PATH".
  goto :fim_erro
)

rem Ambiente isolado: o .exe leva SO o necessario (fica pequeno em qualquer PC)
if not exist .venv_build\Scripts\python.exe (
  echo [1/3] Criando ambiente de build...
  %PY% -m venv .venv_build || goto :fim_erro
)
set VPY=.venv_build\Scripts\python.exe

echo [2/3] Instalando dependencias...
%VPY% -m pip install --quiet --upgrade pip
%VPY% -m pip install --quiet -r requirements.txt || goto :fim_erro

echo [3/3] Compilando (1-2 minutos)...
if not exist build mkdir build
%VPY% RelogiosExcelAFD.py --icone build\icone.ico
%VPY% -m PyInstaller --noconfirm --onefile --noconsole --clean --name RelogiosExcelAFD ^
  --icon "%~dp0build\icone.ico" --hidden-import PIL.ImageTk ^
  --workpath build --distpath dist --specpath build RelogiosExcelAFD.py || goto :fim_erro

copy /Y "dist\RelogiosExcelAFD.exe" "RelogiosExcelAFD.exe" >nul
rmdir /s /q build dist

echo.
echo PRONTO! RelogiosExcelAFD.exe gerado nesta pasta.
echo Para outro computador basta copiar o .exe (o config.json e criado na 1a vez).
if not "%1"=="nopause" pause
exit /b 0

:fim_erro
echo [ERRO] Falha ao gerar. Veja as mensagens acima.
if not "%1"=="nopause" pause
exit /b 1
