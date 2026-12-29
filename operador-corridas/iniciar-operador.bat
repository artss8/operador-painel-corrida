@echo off
rem Abre o operador de corridas e o navegador. Deixe esta janela aberta durante a corrida.
cd /d "%~dp0"
title Operador de corridas AM LEDS
rem "where python" acha o atalho da loja do Windows mesmo sem Python instalado; por isso o teste de verdade.
python -c "import sys" >nul 2>nul
if errorlevel 1 (
  echo Nao achei o Python neste computador. Instale o Python e rode: pip install -r requirements.txt
  pause
  exit /b 1
)
python -c "import flask" >nul 2>nul
if errorlevel 1 (
  echo Falta instalar o que o operador usa neste usuario do Windows.
  echo Aperte uma tecla para instalar agora ^(precisa de internet^) ou feche esta janela.
  pause >nul
  python -m pip install -r requirements.txt
  python -c "import flask" >nul 2>nul
  if errorlevel 1 (
    echo.
    echo Nao consegui instalar. Confira a internet e abra este arquivo de novo.
    pause
    exit /b 1
  )
)
set OPERADOR_ABRIR=1
python app.py
echo.
echo O operador parou. Se foi sem querer, abra este arquivo de novo.
pause
