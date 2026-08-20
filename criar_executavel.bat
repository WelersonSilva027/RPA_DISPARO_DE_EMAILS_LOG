@echo off
echo --- INICIANDO A CRIACAO DO APP ---
call venv\Scripts\activate
pip install pyinstaller
pyinstaller --noconsole --onefile --icon="icon.ico" --add-data "logo_fotus.png;." --add-data "logo_fotus_branca.png;." --add-data "logo_app_nobg.png;." --add-data "icon.ico;." --collect-all customtkinter --collect-all matplotlib app_logistica.py
echo.
echo --- PROCESSO FINALIZADO ---
echo O novo arquivo esta na pasta 'dist'.
pause