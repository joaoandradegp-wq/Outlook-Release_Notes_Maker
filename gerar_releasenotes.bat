@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
title GMUD - Gerar PPTX

:produto
echo ==========================================
echo   GMUD - Gerar PPTX
echo ==========================================
echo.
echo   Para qual produto?
echo     1 = Livre
echo     2 = Fleet
echo.
set "PRODUTO="
set /p "PRODUTO=Produto (1 ou 2): "

echo %PRODUTO%| findstr /r /x "[12]" >nul
if errorlevel 1 (
  echo.
  echo Valor invalido. Digite 1 para Livre ou 2 para Fleet.
  echo.
  goto produto
)

:pedir
echo.
echo   Digite o numero do mes (1 a 12).
echo   Ex: 9 = Setembro. O ano e o atual
echo   (ou o anterior, se o mes ainda nao chegou).
echo.
set "MES="
set /p "MES=Mes: "

echo %MES%| findstr /r /x "[1-9] 1[0-2] 0[1-9]" >nul
if errorlevel 1 (
  echo.
  echo Valor invalido. Use um numero de 1 a 12.
  goto pedir
)
if "%MES:~0,1%"=="0" set "MES=%MES:~1%"

set "GMUD_PRODUTO=%PRODUTO%"
set "GMUD_MES=%MES%"
set "GMUD_PYTHON=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
echo.
if "%PRODUTO%"=="2" (echo Rodando para FLEET, mes %GMUD_MES%...) else (echo Rodando para LIVRE, mes %GMUD_MES%...)
echo.
node index.js

echo.
pause
endlocal
