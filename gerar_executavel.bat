@echo off
setlocal
cd /d "%~dp0"

echo =======================================================
echo  Tracking Logistico FOTUS - Compilacao do executavel
echo =======================================================
echo.
echo [1/3] Instalando dependencias do projeto...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m pip install pyinstaller
echo.

echo [2/3] Compilando a partir do arquivo .spec...
pyinstaller "Tracking Logistico FOTUS.spec" --noconfirm
if errorlevel 1 goto erro
echo.

echo [3/3] Concluido.
echo =======================================================
echo  Executavel gerado em: dist\Tracking Logistico FOTUS.exe
echo.
echo  IMPORTANTE: copie o arquivo db_supabase_config.json
echo  (ou um .env com SUPABASE_URL e SUPABASE_KEY) para a
echo  mesma pasta do .exe, ou configure pela tela "Supabase"
echo  na primeira execucao.
echo =======================================================
goto fim

:erro
echo.
echo *** FALHA NA COMPILACAO - verifique as mensagens acima. ***

:fim
pause
