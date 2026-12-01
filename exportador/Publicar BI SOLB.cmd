@echo off
rem Exporta os dados dos paineis Excel para o BI web (GitHub Pages) e publica.
rem So conferir sem publicar:  "Publicar BI SOLB.cmd" --sem-publicar
cd /d "%~dp0"
set "AUT=C:\THIAGO\BIODATA\SOLB\RELATORIOS\Automatizado"
set "RT=C:\THIAGO\BIODATA\SOLB\RELATORIOS\Atualizador-SOLB-Portatil (1)\Atualizador SOLB Portatil\runtime"
set "PYTHONHOME=%RT%"
set "PYTHONPATH=%RT%\Lib\site-packages"
set "PYTHONIOENCODING=utf-8"
"%RT%\python.exe" exportar_bi.py --config "%AUT%\config.ini" %*
