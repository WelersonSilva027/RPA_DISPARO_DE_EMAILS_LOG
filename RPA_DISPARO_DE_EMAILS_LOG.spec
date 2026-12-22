# -*- mode: python ; coding: utf-8 -*-
#
# Receita de build do RPA_DISPARO_DE_EMAILS_LOG.
# Gere com:  pyinstaller "RPA_DISPARO_DE_EMAILS_LOG.spec" --noconfirm
#
# Build em PASTA (onedir), nao em arquivo unico. Medido nesta maquina: o
# onefile descompactava 66 MB no %TEMP% a cada abertura e a janela levava
# 26 s para aparecer, sempre - o antivirus varre os ~3.400 arquivos extraidos
# toda vez. Em pasta a abertura cai para ~5 s, porque nao ha extracao.
# O preco e distribuir um ZIP em vez de um .exe solto; o atualizador troca a
# pasta inteira.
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
        # Anexos do e-mail de parametrizacao. Vao na pasta, nao soltos
        # na raiz, porque sao sete arquivos com nome de documento e
        # ficariam misturados com as DLLs do pacote.
        ('anexos_parametrizacao/*', 'anexos_parametrizacao'),
    ],
    hiddenimports=[
        # Camada de sincronizacao e suas dependencias
        'supabase_sync',
        # Resolve onde ficam os dados do usuario
        'caminhos',
        # Importador da planilha de contatos por unidade
        'importador_transportadoras',
        'openpyxl',
        # Agrupamento e situacao do cadastro de transportadoras
        'cadastro_transportadoras',
        # Apuracao da tela de Contabilizacao de Envios
        'contabilizacao',
        # Separa a carga importada nas unidades que estao dentro dela
        'carga_unidades',
        # Monta o PDF de Orientacoes de Faturamento, um por filial
        'orientacoes_faturamento',
        'fpdf',
        # Recorte da tela de Comprovantes de Entrega
        'comprovantes',
        # Atualizacao automatica do proprio executavel
        'atualizador',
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
        # lxml so e usado pelo Datafrete_agent, que e outro aplicativo e nao
        # entra neste build (~5 MB).
        'lxml',
        'lxml.etree',
        'lxml.objectify',
        # Suporte a AVIF: este app so lida com PNG e ICO (~7 MB).
        'PIL.AvifImagePlugin',
        '_avif',
        # Nao sao necessarios em tempo de execucao.
        'setuptools',
        'pkg_resources',
        'pydoc_data',
        # 'unittest' NAO pode sair: pyparsing.testing o importa no topo, e o
        # matplotlib carrega pyparsing. Sem ele o app nem abre.
        #   ModuleNotFoundError: No module named 'unittest'
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)
splash = Splash(
    # Imagem propria, 500x168. Antes era logo_app_nobg.png, de 1024x1024: o
    # PyInstaller a reduzia para 480x480 e o resultado era um quadrado enorme
    # no meio da tela. A faixa escura do rodape existe para receber o texto
    # de progresso abaixo.
    'splash_fotus.png',
    binaries=a.binaries,
    datas=a.datas,
    text_pos=(26, 147),
    text_size=9,
    text_color='#C7D3E6',
    text_default='Iniciando...',
    minify_script=True,
    always_on_top=True,
)

exe = EXE(
    pyz,
    a.scripts,
    splash,
    [],
    exclude_binaries=True,
    name='RPA_DISPARO_DE_EMAILS_LOG',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    # UPX nao esta instalado nesta maquina, entao upx=True era letra morta.
    # Deixar explicito evita a impressao de que o binario esta comprimido.
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['icon.ico'],
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    splash.binaries,
    strip=False,
    upx=False,
    name='RPA_DISPARO_DE_EMAILS_LOG',
)
