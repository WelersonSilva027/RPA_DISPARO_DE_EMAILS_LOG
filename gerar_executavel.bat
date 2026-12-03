@echo off
setlocal
cd /d "%~dp0"

echo =======================================================
echo  RPA_DISPARO_DE_EMAILS_LOG - Compilacao do executavel
echo =======================================================
echo.
echo [1/3] Instalando dependencias do projeto...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m pip install pyinstaller
echo.

echo [2/3] Compilando a partir do arquivo .spec...
rem Gera fora da pasta sincronizada: o OneDrive abre os arquivos recem
rem criados para sincronizar e o PyInstaller nao consegue substitui-los,
rem deixando o dist/ com a versao anterior sem avisar.
set "SAIDA=%LOCALAPPDATA%\rpa_build"
pyinstaller "RPA_DISPARO_DE_EMAILS_LOG.spec" --noconfirm --distpath "%SAIDA%\dist" --workpath "%SAIDA%\work"
if errorlevel 1 goto erro
echo.

echo [3/3] Concluido.
echo =======================================================
echo  Pasta gerada em: %SAIDA%\dist\RPA_DISPARO_DE_EMAILS_LOG
echo.
echo  O build e uma PASTA, nao um .exe solto. Publique com:
echo    python publicar_versao.py --pasta "%SAIDA%\dist\RPA_DISPARO_DE_EMAILS_LOG"
echo.
echo  Os dados do usuario ficam em %%LOCALAPPDATA%%\FOTUS,
echo  fora da pasta do app, para sobreviverem a atualizacao.
echo =======================================================
goto fim

:erro
echo.
echo *** FALHA NA COMPILACAO - verifique as mensagens acima. ***

:fim
pause
