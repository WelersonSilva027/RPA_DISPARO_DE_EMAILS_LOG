@echo off
echo =======================================================
echo Instalando dependencias necessarias para compilacao...
echo =======================================================
pip install pyinstaller
echo.
echo =======================================================
echo Iniciando a compilacao do executavel. Isso pode demorar alguns minutos...
echo =======================================================
pyinstaller --noconsole --onefile --name "Tracking Logistico FOTUS" --icon "icon.ico" --splash "logo_app_nobg.png" --add-data "*.png;." app_logistica.py
echo.
echo =======================================================
echo PROCESSO CONCLUIDO!
echo O seu arquivo foi gerado dentro da pasta 'dist'.
echo =======================================================
pause
