@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
title Check-list QR

where py >nul 2>nul
if errorlevel 1 (
  echo Python nao encontrado. Instale em https://www.python.org/downloads/ e marque "Add python.exe to PATH".
  pause
  exit /b 1
)

py -c "import flask, openpyxl, qrcode" >nul 2>nul
if errorlevel 1 (
  echo Instalando dependencias, aguarde...
  py -m pip install -r requirements.txt
  if errorlevel 1 (
    echo Falha ao instalar dependencias.
    pause
    exit /b 1
  )
)

:senha
if "%ADMIN_PASSWORD%"=="" set /p ADMIN_PASSWORD=Crie uma senha para exportar a planilha (minimo 12 caracteres): 
if not defined ADMIN_PASSWORD goto senha
if "%ADMIN_PASSWORD:~11,1%"=="" (
  echo Senha curta demais.
  set "ADMIN_PASSWORD="
  goto senha
)

set "IP="
for /f "usebackq delims=" %%i in (`powershell -NoProfile -Command "(Get-NetIPConfiguration | Where-Object { $_.IPv4DefaultGateway -ne $null } | Select-Object -First 1).IPv4Address.IPAddress"`) do set "IP=%%i"
if "%IP%"=="" (
  echo Nao consegui descobrir o IP automaticamente. Digite o IP do Wi-Fi/rede ^(comando ipconfig^):
  set /p IP=IP: 
)

set HOST=0.0.0.0
set BASE_URL=http://%IP%:5000
echo.
echo Servidor em %BASE_URL%  ^(celulares na mesma rede Wi-Fi^)
echo Para encerrar: feche esta janela ou pressione Ctrl+C.
echo.
py app.py
pause
