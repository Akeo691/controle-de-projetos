@echo off
cd /d "%~dp0"
where node >nul 2>nul || (echo Instale o Node.js LTS em https://nodejs.org & pause & exit /b)
echo === Instalando dependencias ===
call npm install --no-audit --no-fund
if not exist app\lib mkdir app\lib
copy /y node_modules\pdfjs-dist\build\pdf.min.js app\lib\ >nul
copy /y node_modules\pdfjs-dist\build\pdf.worker.min.js app\lib\ >nul
if exist node_modules\electron\dist\electron.exe goto eok
echo.
echo === Baixando e extraindo o Electron ===
node node_modules\electron\install.js
powershell -NoProfile -ExecutionPolicy Bypass -Command "$c=Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'electron\Cache'; $z=(Get-ChildItem -Recurse $c -Filter 'electron-v31*-win32-x64.zip' | Select-Object -First 1).FullName; if(-not $z){throw 'zip do Electron nao encontrado'}; $d=Join-Path (Get-Location) 'node_modules\electron\dist'; Remove-Item -Recurse -Force $d -ErrorAction SilentlyContinue; Expand-Archive -LiteralPath $z -DestinationPath $d -Force; [IO.File]::WriteAllText((Join-Path (Get-Location) 'node_modules\electron\path.txt'),'electron.exe')"
if exist node_modules\electron\dist\electron.exe goto eok
echo.
echo ERRO: o electron.exe nao foi instalado.
echo Tire uma foto desta tela e envie para o Claude.
pause
exit /b
:eok
echo.
echo === Criando o instalador (alguns minutos) ===
call npm run dist
echo.
echo Se deu certo, o instalador esta na pasta "dist": Controle de Projetos Setup.
pause
