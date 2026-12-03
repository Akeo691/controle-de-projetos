@echo off
cd /d "%~dp0"
echo ============================================
echo   PUBLICAR NOVA VERSAO (atualizacao automatica)
echo ============================================
where node >nul 2>nul || (echo Instale o Node.js LTS em https://nodejs.org & pause & exit /b)
if "%GH_TOKEN%"=="" (
  echo.
  echo Cole o seu token do GitHub e aperte Enter.
  echo ^(O token fica so nesta janela; nao e salvo em nenhum arquivo.^)
  set /p GH_TOKEN=Token: 
)
if "%GH_TOKEN%"=="" (echo Token vazio. & pause & exit /b)
echo.
echo Versao atual no package.json:
findstr /c:"\"version\"" package.json
echo ^(Para lancar uma atualizacao, o numero da versao precisa ser MAIOR que a anterior.^)
pause
call npm install --no-audit --no-fund
if not exist app\lib mkdir app\lib
copy /y node_modules\pdfjs-dist\build\pdf.min.js app\lib\ >nul
copy /y node_modules\pdfjs-dist\build\pdf.worker.min.js app\lib\ >nul
call npm run publicar
echo.
echo Se terminou sem erro, a versao foi publicada no GitHub.
echo Quem ja tem o programa vera o aviso de atualizacao ao abri-lo.
pause
