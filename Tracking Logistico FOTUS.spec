# -*- mode: python ; coding: utf-8 -*-
#
# Receita de build do Tracking Logistico FOTUS.
# Gere com:  pyinstaller "Tracking Logistico FOTUS.spec" --noconfirm
#
# Observacao: db_supabase_config.json NAO e empacotado de proposito.
# A chave fica ao lado do .exe (ou em um .env) e e configurada pela
# tela "Supabase" do app, evitando embutir credencial no binario.

a = Analysis(
    ['app_logistica.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('*.png', '.'),
        ('icon.ico', '.'),
    ],
    hiddenimports=[
        # Camada de sincronizacao e suas dependencias
        'supabase_sync',
        'requests',
        'dotenv',
        # Backend grafico usado pelos dashboards
        'matplotlib.backends.backend_tkagg',
        # Integracao com o Outlook
        'win32com',
        'win32com.client',
        'win32timezone',
        # Leitura rapida de planilhas
        'python_calamine',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # Reduz o tamanho do binario: nao usamos estes backends/modulos
        'PyQt5',
        'PyQt6',
        'PySide2',
        'PySide6',
        'tornado',
        'notebook',
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)
splash = Splash(
    'logo_app_nobg.png',
    binaries=a.binaries,
    datas=a.datas,
    text_pos=None,
    text_size=12,
    minify_script=True,
    always_on_top=True,
)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    splash,
    splash.binaries,
    [],
    name='Tracking Logistico FOTUS',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['icon.ico'],
)
