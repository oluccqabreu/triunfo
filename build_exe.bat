@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo  GESTAO FUNERARIAS - MACHADO + CAMINHOS DE LUZ
echo ============================================================
echo.
echo [1/3] Instalando dependencias...
python -m pip install -r requirements.txt
if errorlevel 1 goto :error

echo.
echo [2/3] Gerando executavel...
python -m PyInstaller ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --icon "assets\app.ico" ^
  --name "GestaoFunerarias" ^
  --collect-submodules openpyxl ^
  --collect-submodules reportlab ^
  --add-data "schema.sql;." ^
  --add-data "config.json;." ^
  --add-data "assets;assets" ^
  main.py
if errorlevel 1 goto :error

echo.
echo [3/3] Concluido.
if exist "dist\GestaoFunerarias.exe" (
  echo.
  echo EXE criado em:
  echo %CD%\dist\GestaoFunerarias.exe
) else (
  echo O PyInstaller terminou, mas o executavel nao foi localizado.
)
goto :end

:error
echo.
echo ERRO ao gerar o aplicativo. Veja as linhas acima para identificar a causa.

:end
pause
endlocal
