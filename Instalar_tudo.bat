@echo off
rem Instalador do SAFT_EXCEL (conversor de SAF-T de faturacao para Excel).
rem Usa sempre o Python 3.12 (estavel). Instala-o se faltar.
rem Correr de novo este ficheiro atualiza o programa (entidades e historico mantem-se).
setlocal enabledelayedexpansion
set ORIGEM=%~dp0SAFT_EXCEL
set DESTINO=%LOCALAPPDATA%\SAFT_EXCEL\Programa

if not exist "%ORIGEM%\saft_gui.py" (
  echo Nao encontrei os ficheiros. Extraia o zip TODO antes de correr este ficheiro.
  pause
  exit /b 1
)

rem --- Procurar o Python 3.12 (e so o 3.12) ---
set PYEXE=
for /f "delims=" %%P in ('py -3.12 -c "import sys;print(sys.executable)" 2^>nul') do set PYEXE=%%P
if not defined PYEXE if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set PYEXE=%LOCALAPPDATA%\Programs\Python\Python312\python.exe
if not defined PYEXE if exist "%LOCALAPPDATA%\Python\pythoncore-3.12-64\python.exe" set PYEXE=%LOCALAPPDATA%\Python\pythoncore-3.12-64\python.exe
if not defined PYEXE if exist "%ProgramFiles%\Python312\python.exe" set PYEXE=%ProgramFiles%\Python312\python.exe

if not defined PYEXE (
  echo === O Python 3.12 nao esta instalado. A instalar a versao estavel... ===
  winget install -e --id Python.Python.3.12 --scope user --accept-source-agreements --accept-package-agreements
  echo.
  echo O Python 3.12 foi instalado. FECHE esta janela e volte a fazer duplo clique no Instalar_tudo.bat.
  pause
  exit /b 0
)

echo === A usar o Python: !PYEXE! ===

rem --- Confirmar que o Python tem a parte grafica (tkinter) ---
"!PYEXE!" -c "import tkinter" >nul 2>nul
if errorlevel 1 (
  echo.
  echo Este Python nao tem o componente tcl/tk, necessario para a janela do programa.
  echo Reinstale o Python 3.12 a partir de python.org com a opcao "tcl/tk and IDLE" marcada.
  pause
  exit /b 1
)

echo === A copiar o programa ===
robocopy "%ORIGEM%" "%DESTINO%" /E /R:3 /W:2 /NFL /NDL /NJH /NJS /NP >nul

echo === A instalar os componentes (pode demorar) ===
"!PYEXE!" -m pip install -q --upgrade pip
"!PYEXE!" -m pip install -q -r "%DESTINO%\requirements.txt"
if errorlevel 1 (
  echo A tentar instalar so para este utilizador...
  "!PYEXE!" -m pip install -q --user -r "%DESTINO%\requirements.txt"
)
"!PYEXE!" -c "import lxml, xlsxwriter, cryptography" >nul 2>nul
if errorlevel 1 (
  echo.
  echo Falhou a instalacao dos componentes. Tire uma foto a esta janela e envie ao responsavel.
  pause
  exit /b 1
)

echo === A criar o atalho no Ambiente de Trabalho ===
set "PYEXE_PS=!PYEXE!"
powershell -NoProfile -Command "$p=$env:PYEXE_PS -replace 'python\.exe$','pythonw.exe'; $d=Join-Path $env:LOCALAPPDATA 'SAFT_EXCEL\Programa'; $l=Join-Path ([Environment]::GetFolderPath('Desktop')) 'SAFT Excel.lnk'; if(Test-Path $l){Remove-Item $l}; $s=(New-Object -ComObject WScript.Shell).CreateShortcut($l); $s.TargetPath=$p; $s.Arguments=([char]34+(Join-Path $d 'saft_gui.py')+[char]34); $s.WorkingDirectory=$d; $s.Description='SAF-T Faturacao para Excel'; $s.Save(); Write-Host ('Atalho: '+$p)"

echo.
echo === Instalado. ===
echo Abra o programa pelo icone "SAFT Excel" no Ambiente de Trabalho.
pause
