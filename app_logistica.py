import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox, Toplevel
import pandas as pd
import json
import html
import os
import re
from datetime import datetime, date, timedelta
import win32com.client as win32
import numpy as np
import io
import base64
import glob
import shutil
import sys
import time
from PIL import Image
from supabase_sync import SupabaseSync
import importador_transportadoras as imp_transp
import cadastro_transportadoras as cad_transp
import comprovantes as comp
import relatorio_entregas as rel_entregas
import contabilizacao as contab
import atualizador
import caminhos
import threading

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


def atualizar_splash(mensagem):
    """Escreve no rodape da tela de abertura, se ela existir.

    Sem isto o usuario encara uma imagem parada ate a janela surgir, sem saber
    se o app travou. Fora do executavel empacotado nao ha splash e a chamada
    nao faz nada.
    """
    try:
        import pyi_splash
        if pyi_splash.is_alive():
            pyi_splash.update_text(mensagem)
    except Exception:
        pass


def fechar_splash():
    """Fecha a tela de abertura. Chamar duas vezes e inofensivo."""
    try:
        import pyi_splash
        if pyi_splash.is_alive():
            pyi_splash.close()
    except Exception:
        pass


def parse_datas(serie):
    """Converte uma Series (datetime, DD/MM/YYYY ou YYYY-MM-DD) para datetime64[ns] sem inverter dia e mes."""
    if pd.api.types.is_datetime64_any_dtype(serie):
        return pd.to_datetime(serie, errors='coerce').astype('datetime64[ns]')

    resultado = pd.Series(pd.NaT, index=serie.index, dtype='datetime64[ns]')
    is_dt_obj = serie.apply(lambda v: isinstance(v, (pd.Timestamp, datetime, date)))
    if is_dt_obj.any():
        resultado.loc[is_dt_obj] = pd.to_datetime(serie.loc[is_dt_obj], errors='coerce').astype('datetime64[ns]')

    restante = serie.loc[~is_dt_obj]
    if restante.empty:
        return resultado

    texto = restante.astype(str).str.strip()
    valido = ~texto.isin(['', 'nan', 'None', 'NaT', 'nat', 'null', 'NULL']) & restante.notna()
    texto = texto.loc[valido]
    if texto.empty:
        return resultado

    mask_iso = texto.str.match(r'^\d{4}[-/\.]\d{1,2}[-/\.]\d{1,2}')
    if mask_iso.any():
        iso_parsed = pd.to_datetime(
            texto.loc[mask_iso], format='mixed', dayfirst=False, yearfirst=True, errors='coerce'
        ).astype('datetime64[ns]')
        resultado.loc[iso_parsed.index] = iso_parsed

    mask_br = (~mask_iso) & texto.str.match(r'^\d{1,2}[-/\.]\d{1,2}[-/\.]\d{2,4}')
    if mask_br.any():
        br_parsed = pd.to_datetime(
            texto.loc[mask_br], format='mixed', dayfirst=True, errors='coerce'
        ).astype('datetime64[ns]')
        resultado.loc[br_parsed.index] = br_parsed

    mask_outros = (~mask_iso) & (~mask_br)
    if mask_outros.any():
        outros_parsed = pd.to_datetime(
            texto.loc[mask_outros], format='mixed', dayfirst=True, errors='coerce'
        ).astype('datetime64[ns]')
        resultado.loc[outros_parsed.index] = outros_parsed

    return resultado


def processar_datas_tracking(df, usar_data_filtro_existente=False):
    """Padroniza datas de previsao/emissao e recalcula Dias em Atraso e Dias Restantes."""
    tem_prev = 'Prev. entrega' in df.columns
    if tem_prev:
        df['Prev. entrega'] = parse_datas(df['Prev. entrega'])
        prev_norm = df['Prev. entrega'].dt.normalize()
        hoje = pd.Timestamp.now().normalize()
        df['Dias em Atraso'] = (hoje - prev_norm).dt.days.fillna(0).astype(int)
        df['Dias Restantes'] = (prev_norm - hoje).dt.days.fillna(-999).astype(int)
    else:
        df['Dias em Atraso'] = 0
        df['Dias Restantes'] = 0

    candidatos_dt = ['DATA_FILTRO', 'Dt. emi.', 'Emissão NF', 'Data Emissão'] if usar_data_filtro_existente else ['Dt. emi.', 'Emissão NF', 'Data Emissão']
    col_dt = next((c for c in candidatos_dt if c in df.columns), None)
    if col_dt:
        df['DATA_FILTRO'] = parse_datas(df[col_dt])
    else:
        df['DATA_FILTRO'] = pd.NaT
    return tem_prev

# --- GRÁFICOS ---
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib.pyplot as plt

# --- CONFIGURAÇÕES VISUAIS ---
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

# Cores FOTUS
COLOR_SIDEBAR = "#1B3B6F"
COLOR_BG_MAIN = "#F0F2F5"
COLOR_CARD = "#FFFFFF"
COLOR_ACCENT = "#F39C12"
COLOR_TEXT_MENU = "#FFFFFF"
COLOR_BTN_HOVER = "#152e55"
COLOR_SUCCESS = "#27AE60"
COLOR_ERROR = "#C0392B"
COLOR_PURPLE = "#8E44AD"
COLOR_INFO = "#2980B9"

# Tons de apoio. Antes cada tela escolhia o proprio cinza ou o proprio fundo
# colorido (#F0F8FF, #FDF2E9, #F4F6F7, #f8f9fa, #f1f1f1...), e o conjunto nao
# parecia o mesmo produto. Superficie branca com borda discreta substitui os
# blocos tingidos: a cor passa a significar acao, nao decoracao.
COLOR_BORDA = "#DCE1E8"
COLOR_SUPERFICIE = "#F7F9FC"
COLOR_TEXTO = "#1F2933"
COLOR_TEXTO_SUAVE = "#6B7684"
COLOR_MENU_ATIVO = "#2B5499"
COLOR_MENU_SECAO = "#7E93B8"

# Tipografia: tres tamanhos e dois pesos dao hierarquia suficiente. A mistura
# anterior (Segoe UI 26/14/13/11, Arial 10, pesos variados) deixava titulos de
# cartao do mesmo tamanho de rotulos de campo.
FONTE_TITULO = ("Segoe UI Semibold", 19)
FONTE_SECAO = ("Segoe UI Semibold", 14)
FONTE_CORPO = ("Segoe UI", 13)
FONTE_ROTULO = ("Segoe UI Semibold", 11)
FONTE_APOIO = ("Segoe UI", 11)
FONTE_MONO = ("Consolas", 11)

# Nome da coluna como vem da planilha de tracking.
COLUNA_SITUACAO = "Situação"

# Paleta Padronizada
COLORS_STATUS = {
    "Entregue - No Prazo": "#27AE60",       # Verde
    "Entregue - Fora do Prazo": "#C0392B",  # Vermelho
    "Em Trânsito - No Prazo": "#1B3B6F",    # Azul Escuro
    "Em Trânsito - Fora do Prazo": "#F39C12" # Laranja
}

# --- ARQUIVOS ---
# Os dados ficam fora da pasta do aplicativo, porque a atualizacao substitui
# essa pasta inteira. Ver caminhos.py.
DIR_DADOS = caminhos.diretorio_dados()
ARQUIVO_DB = os.path.join(DIR_DADOS, "db_transportadoras.json")
ARQUIVO_DB_UNIDADE = os.path.join(DIR_DADOS, "db_transportadoras_unidade.json")
ARQUIVO_HISTORICO = os.path.join(DIR_DADOS, "db_historico.json")
ARQUIVO_AUDIT_HIST = os.path.join(DIR_DADOS, "db_auditoria_hist.json")
ARQUIVO_CONFIG = os.path.join(DIR_DADOS, "db_config_times.json")
ARQUIVO_COMPROVANTES = os.path.join(DIR_DADOS, "db_comprovantes.json")
ARQUIVO_CONFIG_APP = os.path.join(DIR_DADOS, "db_config_app.json")
PASTA_DADOS = os.path.join(DIR_DADOS, "dados_filiais")
PASTA_BACKUP = os.path.join(DIR_DADOS, "backups_locais")
ARQUIVO_UNIDADES = os.path.join(DIR_DADOS, "db_unidades.json")
PASTA_RELATORIOS = os.path.join(DIR_DADOS, "relatorios_entregas")
PASTA_RELATORIOS_ENVIOS = os.path.join(DIR_DADOS, "relatorios_envios")
MAX_BACKUPS = 10

# Cidade que aparece no cabecalho do relatorio diario. So as tres ja usadas
# vem preenchidas; as demais o usuario digita uma vez na propria tela e ficam
# gravadas. Dado de endereco nao se adivinha.
CIDADES_PADRAO = {
    "ES": "Viana/ES",
    "PE": "Cabo de Santo Agostinho/PE",
    "MT": "Cuiabá/MT",
}

# Siglas das filiais com time de CC configuravel
SIGLAS_TIMES = ["ES", "SP", "GO", "MT", "SC", "PE", "PA", "BA"]

# Rotulo do cadastro global na tela de contatos. O contato de uma unidade
# tem precedencia sobre ele na hora do disparo.
ESCOPO_GLOBAL = "Global (todas as unidades)"

# Versao do aplicativo. E comparada com a linha ativa de app_versoes no
# Supabase para oferecer a atualizacao automatica, entao precisa subir a
# cada build publicado.
VERSAO_APP = "36.8"

# ---------------------------------------------------------------------------
# Molde unico dos e-mails que saem para transportadora
#
# Os tres disparos - cobranca de atraso, solicitacao de XML de CTE e
# acompanhamento preventivo - chegam na MESMA caixa de entrada do mesmo
# transportador. Ate a 35.8 chegavam com tres caras: o preventivo saia sem
# logo, sem cabecalho e sem rodape, parecendo vir de outra empresa, e o CSS
# dos outros dois estava copiado em dois lugares - mexer num deixava o outro
# para tras.
#
# A area que assina muda por tipo; o resto e identico, e e isso que faz o
# transportador reconhecer de quem veio.
# ---------------------------------------------------------------------------
ESTILO_EMAIL = (
    "body{font-family:'Segoe UI',Arial,sans-serif;color:#333;"
    "background-color:#f9f9f9;padding:20px;}"
    " .container{max-width:800px;margin:0 auto;background-color:#fff;"
    "border-radius:8px;box-shadow:0 2px 10px rgba(0,0,0,0.1);overflow:hidden;}"
    " .header{background-color:" + COLOR_SIDEBAR + ";padding:20px;text-align:center;}"
    " .content{padding:15px;}"
    " .footer{background-color:#f1f1f1;padding:15px;text-align:center;"
    "font-size:12px;color:#777;border-top:1px solid #ddd;}"
    " table{border-collapse:collapse;width:100%;margin-top:10px;}"
    "th{background-color:" + COLOR_SIDEBAR + ";color:white;padding:2px 4px;"
    "font-size:11px;text-align:center;}"
    "td{border:1px solid #eee;padding:2px 4px;font-size:11px;text-align:center;}"
    "tr:nth-child(even){background-color:#f8f9fa;}"
    " h2{color:" + COLOR_SIDEBAR + ";margin-top:0;margin-bottom:10px;}"
    " p{margin:4px 0;font-size:12px;}"
    # Caixa de destaque. Barra lateral e fundo chapado em vez de sombra ou
    # borda arredondada: o Outlook renderiza HTML pelo motor do Word, que
    # ignora quase tudo que nao seja cor de fundo, borda simples e padding.
    " .destaque{background-color:#fff8e1;border-left:4px solid #f0a500;"
    "padding:10px 12px;margin-top:12px;}"
)

AREA_COBRANCA = "Monitoramento de Performance &amp; SLA"
AREA_XML = "Auditoria de Controle e Tracking"
AREA_PREVENTIVO = "Gestão Preventiva de Entregas"
AREA_COMPROVANTE = "Documentação Fiscal e Comprovação de Entrega"

# Parametrizacao do SSW, para o comprovante cair direto no TMS Datafrete.
# Os VALORES nao moram aqui: o repositorio e publico, e um token de
# integracao publicado permitiria lancar ocorrencia de entrega falsa no TMS.
# Ficam na tabela config_app do Supabase, preenchidos na propria tela.
SSW_URL = "ssw_url"
SSW_TOKEN = "ssw_token"
SSW_CNPJ = "ssw_cnpj"
CHAVES_SSW = (("Endereço (URL)", SSW_URL, "https://..."),
              ("Token", SSW_TOKEN, "00000000-0000-0000-0000-000000000000"),
              ("CNPJ", SSW_CNPJ, "somente números"))

# A parametrizacao sozinha nao basta: o comprovante so chega ao nosso TMS se a
# transportadora lancar a ocorrencia com ESTE codigo. Anexado sob qualquer
# outro, o arquivo fica parado no SSW dela e a cobranca continua saindo, com
# os dois lados achando que o combinado foi cumprido. Por isso vai destacado
# no e-mail, e nao como mais uma linha da tabela de campos.
OCOREN_COMPROVANTE = "61"
OCOREN_COMPROVANTE_DESCRICAO = "Comprovante Digital Anexado"

# E-mail do time do SSW, que entra em copia so nas cobrancas das
# transportadoras marcadas. Fica fora de CHAVES_SSW porque e opcional por
# conta propria: da para ter a parametrizacao sem avisar o time, e vice-versa.
SSW_TIME = "ssw_time"

# Quais transportadoras usam SSW. Uma linha por transportadora em config_app,
# com o nome normalizado na chave - o mesmo nome normalizado que o cadastro
# usa, para "BRASPRESS" e "Braspress " serem a mesma marca.
PREFIXO_SSW_TRANSP = "ssw_transp:"

# Quais transportadoras usam o ROUTECH, o nosso sistema de entregas. Elas ja
# anexam o canhoto por la, entao cobrar por e-mail e pedir de novo o que a
# empresa ja tem: ficam de fora do disparo por padrao. A marca e separada da
# do SSW de proposito - uma transportadora pode usar os dois, um so ou nenhum.
PREFIXO_ROUTECH_TRANSP = "routech_transp:"


def chave_ssw_transportadora(nome):
    return PREFIXO_SSW_TRANSP + imp_transp.normalizar_nome(str(nome or ""))


# Qual sistema de comprovante a transportadora usa. E UM eixo so: as marcas
# antigas eram duas caixas independentes, e "usa SSW e ROUTECH ao mesmo tempo"
# nunca quis dizer nada. As chaves antigas continuam sendo escritas junto -
# uma maquina que ainda nao atualizou le so elas, e perderia a marcacao.
PREFIXO_SISTEMA_TRANSP = "sistema_transp:"
SISTEMA_NENHUM = ""
SISTEMA_SSW = "ssw"
SISTEMA_ROUTECH = "routech"
SISTEMA_PROPRIO = "proprio"

# Rotulo mostrado na tela para cada valor gravado.
SISTEMAS = ((SISTEMA_NENHUM, "Nenhum"),
            (SISTEMA_SSW, "SSW"),
            (SISTEMA_ROUTECH, "ROUTECH"),
            (SISTEMA_PROPRIO, "Próprio"))
ROTULO_SISTEMA = dict(SISTEMAS)
VALOR_SISTEMA = {rotulo: valor for valor, rotulo in SISTEMAS}


def chave_sistema_transportadora(nome):
    return PREFIXO_SISTEMA_TRANSP + imp_transp.normalizar_nome(str(nome or ""))


def chave_routech_transportadora(nome):
    return PREFIXO_ROUTECH_TRANSP + imp_transp.normalizar_nome(str(nome or ""))

# Imagem embutida no cabecalho. O HTML aponta para "cid:logo_fotus"; sem o
# anexo correspondente o transportador recebe um quadrado quebrado no topo.
ARQUIVO_LOGO_EMAIL = "logo_fotus_branca.png"
CID_LOGO_EMAIL = "logo_fotus"

# --- MAPA DE FILIAIS OFICIAL ---
MAPA_FILIAIS = {
    "07117654000149": "ES - Espírito Santo",
    "07117654000815": "SP - São Paulo",
    "07117654000653": "GO - Goiás",
    "07117654001030": "MT - Mato Grosso",
    "07117654000572": "SC - Santa Catarina",
    "07117654000491": "PE - Pernambuco",
    "07117654000734": "PA - Pará",
    "07117654000904": "BA - Bahia"
}

class AppLogistica(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title(f"Fotus Energia Solar - Intelligent Process Automation v{VERSAO_APP}")
        self.minsize(1100, 680)
        try: 
            self.state('zoomed') 
        except: 
            self.geometry("1366x768")
        
        self.grid_columnconfigure(0, minsize=275, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        try:
            self.iconbitmap(resource_path("icon.ico"))
        except:
            pass

        if not os.path.exists(PASTA_DADOS):
            os.makedirs(PASTA_DADOS)
            
        atualizar_splash("Carregando contatos e historico...")
        self.dados_transportadoras = self.carregar_json(ARQUIVO_DB)
        # Contatos por unidade: {sigla: {nome: emails}}. Tem precedencia
        # sobre o cadastro global porque a mesma transportadora atende
        # filiais diferentes com contatos diferentes.
        self.dados_transportadoras_unidade = self.carregar_json(ARQUIVO_DB_UNIDADE)
        self.indice_transp_unidade = imp_transp.construir_indice(self.dados_transportadoras_unidade)
        self.historico_envios = self.carregar_json(ARQUIVO_HISTORICO, is_list=True)
        self.historico_auditoria = self.carregar_json(ARQUIVO_AUDIT_HIST, is_list=True)
        self.config_times = self.carregar_json(ARQUIVO_CONFIG)
        self.supabase = SupabaseSync()
        
        self.df_atual = None
        self.df_dash = None
        self.filial_atual = "Geral"
        self.df_auditoria = None
        self.df_preventivo = None
        self.df_xml = None
        self.filial_xml = "Geral"
        # Relatorio diario de entregas: a planilha do dia, o que foi apurado
        # dela e as imagens ja gravadas em disco.
        self.df_entregas = None
        self.df_comprovantes = None
        self.comprovantes_solicitados = self.carregar_json(
            ARQUIVO_COMPROVANTES, is_list=True)
        self.config_app = self.carregar_json(ARQUIVO_CONFIG_APP)
        self.origem_entregas = ""
        self.relatorios_entregas = []
        self.imagens_entregas = {}
        self.texto_data_entregas = date.today().strftime("%d/%m/%Y")
        self.texto_meta_entregas = "90"
        self.var_entregas_todas = ctk.BooleanVar(value=False)
        self.cidades_unidades = self.carregar_json(ARQUIVO_UNIDADES)
        for sigla, cidade in CIDADES_PADRAO.items():
            self.cidades_unidades.setdefault(sigla, cidade)
        
        # Recorte da tela de Contabilização de Envios. Começa no mês corrente
        # porque é o que a operação olha no dia a dia; o histórico inteiro está
        # a um clique de distância no seletor de período.
        self.var_envios_periodo = ctk.StringVar(value=contab.PERIODO_MES)
        self.var_envios_unidade = ctk.StringVar(value=self.TODAS_UNIDADES)
        self.var_envios_tipo = ctk.StringVar(value=self.TODOS_TIPOS)

        self.var_force_send = ctk.BooleanVar(value=False)
        self.var_dash_view = ctk.StringVar(value="Visão Individual")
        self.var_busca_transp = ctk.StringVar() # Variável para busca de contatos
        self.var_escopo_transp = ctk.StringVar(value=ESCOPO_GLOBAL)
        self.var_situacao_transp = ctk.StringVar(value=self.TODAS_SITUACOES)
        self.invalidar_filiais_do_banco()
        self.invalidar_sinc()
        self.var_destino_transp = ctk.StringVar(value=self.DESTINO_CONTATOS)
        self._grupos_transp = None
        
        for s in SIGLAS_TIMES:
            if s not in self.config_times:
                self.config_times[s] = ""
        self.salvar_json(ARQUIVO_CONFIG, self.config_times)
        atualizar_splash("Sincronizando com o Supabase...")
        self.sincronizar_contatos_e_historico()
        # Sem travar a abertura: a consulta roda em thread e so avisa se houver versao nova.
        self.after(2500, lambda: self.verificar_atualizacao(silencioso=True))

        atualizar_splash("Montando a interface...")

        # --- SIDEBAR ---
        self.sidebar = ctk.CTkFrame(self, width=275, corner_radius=0, fg_color=COLOR_SIDEBAR)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        try:
            img = Image.open(resource_path("logo_fotus_branca.png"))
            w, h = img.size
            ratio = w / h
            new_w = 140
            new_h = int(new_w / ratio)
            self.logo_image = ctk.CTkImage(light_image=img, dark_image=img, size=(new_w, new_h))
            ctk.CTkLabel(self.sidebar, text="", image=self.logo_image).pack(pady=(16, 4))
        except:
            ctk.CTkLabel(self.sidebar, text="FOTUS", font=("Segoe UI", 32, "bold"), text_color="white").pack(pady=(24, 14))

        # Rodape fixo da sidebar (empacotado antes do menu para nunca ser cortado).
        # Saiu daqui o logo do robo de 84 px e a assinatura "LOGISTICS
        # INTELLIGENCE": eram a terceira e a quarta repeticao da marca na mesma
        # coluna, e o espaco que ocupavam obrigava o menu a rolar, escondendo
        # itens. A marca aparece no topo e na tela de abertura; aqui ela so
        # tirava lugar da navegacao.
        footer_sidebar = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        footer_sidebar.pack(side="bottom", fill="x", padx=16, pady=(6, 14))

        self.btn_supabase_status = ctk.CTkButton(
            footer_sidebar,
            text="☁️ Supabase",
            fg_color="#2A4A7F",
            hover_color="#33578F",
            height=34,
            font=FONTE_APOIO,
            anchor="w",
            command=self.abrir_config_supabase,
        )
        self.btn_supabase_status.pack(fill="x", pady=(0, 6))
        self._atualizar_status_supabase()

        # Acao destrutiva sem peso visual. Antes era um bloco vermelho solido,
        # o elemento mais chamativo da tela inteira, logo acima do menu - e o
        # que ele faz e apagar a base. Fica discreto e so se pinta de vermelho
        # quando o ponteiro esta em cima.
        self.btn_limpar_base = ctk.CTkButton(
            footer_sidebar,
            text="🗑️  Limpar base de dados",
            fg_color="transparent",
            hover_color="#8E2F25",
            text_color="#90A4C4",
            height=30,
            font=FONTE_APOIO,
            anchor="w",
            command=self.limpar_base_dados,
        )
        self.btn_limpar_base.pack(fill="x", pady=(0, 8))

        ctk.CTkLabel(footer_sidebar, text=f"versão {VERSAO_APP}",
                     font=("Segoe UI", 10), text_color="#5E7399").pack(anchor="w")

        # Navegacao agrupada: dez itens numa lista unica nao dizem o que vem
        # antes do que. Com o rodape enxuto todos cabem sem rolagem.
        self.menu_scroll = ctk.CTkScrollableFrame(self.sidebar, fg_color="transparent")
        self.menu_scroll.pack(fill="both", expand=True, padx=0, pady=(2, 4))

        self._secao_menu("OPERAÇÃO", primeira=True)
        self.btn_painel = self.criar_btn_menu("🚀   Painel de Disparo", self.show_painel, master=self.menu_scroll)
        self.btn_xml = self.criar_btn_menu("📄   Cobrança XML CTE", self.show_painel_xml, master=self.menu_scroll)
        self.btn_entregas = self.criar_btn_menu("📦   Entregas do Dia", self.show_relatorio_entregas, master=self.menu_scroll)
        self.btn_comprov = self.criar_btn_menu("📝   Comprovantes", self.show_comprovantes, master=self.menu_scroll)

        self._secao_menu("ANÁLISE")
        self.btn_dash = self.criar_btn_menu("📊   Relatório Gerencial", self.show_dashboard, master=self.menu_scroll)
        self.btn_comp = self.criar_btn_menu("🌎   Análise de Filiais", self.show_comparativo, master=self.menu_scroll)
        self.btn_prev = self.criar_btn_menu("⏳   Gestão Preventiva", self.show_preventivo, master=self.menu_scroll)
        self.btn_sla = self.criar_btn_menu("📈   Detalhes SLA", self.show_sla, master=self.menu_scroll)
        self.btn_audit = self.criar_btn_menu("🔍   Auditoria", self.show_auditoria, master=self.menu_scroll)
        # Saiu de CADASTROS: deixou de ser uma lista de registros e passou a ser
        # a apuracao de quanto a operacao cobrou no periodo. O rotulo e curto
        # porque "Contabilizacao de Envios" nao cabe na largura da barra - o
        # titulo da tela traz o nome inteiro.
        self.btn_hist = self.criar_btn_menu("🧾   Contabilização", self.show_contabilizacao, master=self.menu_scroll)

        self._secao_menu("CADASTROS")
        self.btn_cad = self.criar_btn_menu("👥   Gestão Contatos", self.show_cadastro, master=self.menu_scroll)
        self.btn_modelos = self.criar_btn_menu("📚   Modelos de Planilha", self.show_modelos, master=self.menu_scroll)

        # --- CONTEÚDO ---
        self.content_area = ctk.CTkFrame(self, corner_radius=0, fg_color=COLOR_BG_MAIN)
        self.content_area.grid(row=0, column=1, sticky="nsew")
        self.content_area.grid_columnconfigure(0, weight=1)
        self.content_area.grid_rowconfigure(1, weight=1)

        self.topbar = ctk.CTkFrame(self.content_area, height=64, fg_color=COLOR_CARD,
                                   corner_radius=0)
        self.topbar.grid(row=0, column=0, sticky="ew")
        self.topbar.pack_propagate(False)
        # Fio no lugar da sombra: separa a barra do fundo sem pesar.
        ctk.CTkFrame(self.content_area, height=1, fg_color=COLOR_BORDA,
                     corner_radius=0).grid(row=0, column=0, sticky="sew")

        self.lbl_page_title = ctk.CTkLabel(self.topbar, text="Visão Geral",
                                           font=FONTE_TITULO, text_color=COLOR_TEXTO)
        self.lbl_page_title.pack(side="left", padx=28, pady=16)

        frame_ctx = ctk.CTkFrame(self.topbar, fg_color="transparent")
        frame_ctx.pack(side="right", padx=28)
        ctk.CTkLabel(frame_ctx, text="Filial em foco", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(0, 10))
        self.opt_filial = ctk.CTkOptionMenu(
            frame_ctx, values=["Nenhuma"] + self.listar_filiais_salvas(),
            width=210, height=34, font=FONTE_CORPO, fg_color=COLOR_SIDEBAR,
            button_color=COLOR_BTN_HOVER, command=self.trocar_contexto)
        self.opt_filial.pack(side="left")

        self.main_frame = ctk.CTkFrame(self.content_area, fg_color="transparent")
        self.main_frame.grid(row=1, column=0, sticky="nsew", padx=25, pady=20)

        self.show_painel()

    # --- HELPERS ---
    def _secao_menu(self, titulo, primeira=False):
        """Rotulo que separa os grupos do menu lateral."""
        ctk.CTkLabel(
            self.menu_scroll, text=titulo, font=("Segoe UI Semibold", 10),
            text_color=COLOR_MENU_SECAO, anchor="w",
        ).pack(fill="x", padx=16, pady=(4 if primeira else 10, 3))

    def criar_btn_menu(self, texto, comando, master=None):
        """Item do menu lateral, com destaque para a tela aberta.

        O destaque e aplicado envolvendo o comando, e nao em cada show_*: sao
        dez telas, e exigir que cada uma se marque seria uma linha a esquecer
        toda vez que surgisse a decima primeira.
        """
        alvo = master if master is not None else self.sidebar
        if not hasattr(self, "_btns_menu"):
            self._btns_menu = []

        btn = ctk.CTkButton(
            alvo, text=f"  {texto}",
            fg_color="transparent", text_color=COLOR_TEXT_MENU,
            hover_color=COLOR_BTN_HOVER, anchor="w", height=36,
            font=FONTE_CORPO, corner_radius=8,
        )
        btn.configure(command=lambda: self._abrir_tela(btn, comando))
        btn.pack(fill="x", padx=10, pady=1)
        self._btns_menu.append(btn)
        return btn

    def _abrir_tela(self, btn, comando):
        for outro in getattr(self, "_btns_menu", []):
            outro.configure(fg_color="transparent", text_color=COLOR_TEXT_MENU)
        btn.configure(fg_color=COLOR_MENU_ATIVO, text_color="#FFFFFF")
        comando()

    def limpar_main_frame(self):
        for widget in self.main_frame.winfo_children():
            widget.destroy()
        # O peso das linhas/colunas sobrevive aos filhos destruidos. Sem zerar,
        # a tela seguinte herda a grade da anterior e, por exemplo, estica um
        # cabecalho que deveria ter altura fixa.
        for i in range(8):
            self.main_frame.grid_rowconfigure(i, weight=0, minsize=0, uniform="")
            self.main_frame.grid_columnconfigure(i, weight=0, minsize=0, uniform="")

    def carregar_json(self, f, is_list=False):
        if os.path.exists(f):
            try:
                with open(f, 'r', encoding='utf-8') as file:
                    return json.load(file)
            except:
                pass
        return [] if is_list else {}

    def salvar_json(self, f, d):
        """Grava o JSON, menos quando o arquivo ja tem exatamente esse conteudo.

        A Analise de Filiais espelhava em disco as oito filiais vindas do
        Supabase a CADA abertura da tela - cerca de 9 MB reescritos sem uma
        linha de diferenca. Rodando pelo codigo-fonte, com a pasta dentro do
        OneDrive, cada ida a tela custava de sete a dez segundos so nisso.

        Comparar custa uma leitura; gravar custa a sincronizacao inteira.
        """
        texto = json.dumps(d, indent=4)
        try:
            with open(f, 'r', encoding='utf-8') as file:
                if file.read() == texto:
                    return False
        except (OSError, ValueError):
            pass  # nao existe, esta ilegivel ou mudou: grava por cima
        with open(f, 'w', encoding='utf-8') as file:
            file.write(texto)
        return True

    # Por quantos segundos as filiais baixadas do banco continuam valendo.
    # Trocar de tela e voltar nao e motivo para baixar de novo 7 mil
    # registros; importar uma planilha e, e por isso a importacao derruba o
    # cache em vez de esperar o prazo.
    VALIDADE_FILIAIS = 90

    def invalidar_filiais_do_banco(self):
        self._filiais_banco = None
        self._filiais_banco_em = 0.0

    def filiais_do_banco(self, forcar=False):
        """Filiais vindas do Supabase, reaproveitadas por um tempo curto.

        A Analise de Filiais baixava tudo de novo a cada abertura. Quem
        alternava entre telas pagava de um a dois segundos de espera a cada
        ida, sem nenhum dado novo do outro lado.
        """
        agora = time.time()
        if (not forcar and getattr(self, "_filiais_banco", None) is not None
                and agora - getattr(self, "_filiais_banco_em", 0) < self.VALIDADE_FILIAIS):
            return self._filiais_banco
        dados = self.supabase.carregar_todas_filiais()
        if dados is not None:
            self._filiais_banco = dados
            self._filiais_banco_em = agora
        return dados

    def listar_filiais_salvas(self):
        locais = {f.replace(".json", "") for f in os.listdir(PASTA_DADOS) if f.endswith(".json")}
        if hasattr(self, "supabase") and self.supabase.is_configured():
            remotas = self.supabase.listar_filiais()
            self._atualizar_status_supabase()
            if remotas is not None:
                locais.update(remotas)
        return sorted(locais)

    def _atualizar_status_supabase(self):
        btn = self.__dict__.get("btn_supabase_status")
        if btn is None:
            return
        if not self.supabase.is_configured():
            btn.configure(text="⚪ Supabase: não configurado", fg_color="#4A5A75")
        elif self.supabase.online:
            btn.configure(text="🟢 Supabase: online", fg_color="#1E6F49")
        else:
            btn.configure(text="🟡 Supabase: cache local", fg_color="#9C6A1C")

    def _backup_seguranca(self, arquivo):
        """Guarda uma copia do arquivo antes de sobrescreve-lo com dados remotos."""
        if not os.path.exists(arquivo):
            return
        try:
            if not os.path.exists(PASTA_BACKUP):
                os.makedirs(PASTA_BACKUP)
            # Milissegundos no carimbo: dois syncs no mesmo segundo nao se sobrescrevem.
            carimbo = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
            base = os.path.basename(arquivo).replace(".json", "")
            destino = os.path.join(PASTA_BACKUP, f"{base}_{carimbo}.json")
            with open(arquivo, "r", encoding="utf-8") as origem:
                conteudo = origem.read()
            with open(destino, "w", encoding="utf-8") as saida:
                saida.write(conteudo)

            # Mantem apenas os backups mais recentes de cada arquivo.
            antigos = sorted(glob.glob(os.path.join(PASTA_BACKUP, f"{base}_*.json")))
            for obsoleto in antigos[:-MAX_BACKUPS]:
                try:
                    os.remove(obsoleto)
                except OSError:
                    pass
        except Exception:
            pass

    VALIDADE_SINC = 60
    # Quantos dias de entregas passadas interessam ao controle de
    # canhotos ja cobrados. Maior do que a maior janela da tela (60),
    # para a consulta nao crescer sem limite nem perder registro util.
    VALIDADE_COMPROVANTES = 120

    def invalidar_sinc(self):
        """Faz a proxima sincronizacao ir ao banco, mesmo se for logo em seguida."""
        self._sinc_em = 0.0

    def sincronizar_contatos_e_historico(self, forcar=True):
        """Sincroniza transportadoras, times CC e historico de disparos do Supabase.

        Protecao anti-perda: uma resposta remota VAZIA nunca sobrescreve um cache
        local populado. Nesse caso o cache local e promovido ao Supabase (seed da
        base compartilhada), evitando que uma base recem-criada zere os dados.

        Com forcar=False a ida ao banco e pulada se a ultima tiver menos de
        VALIDADE_SINC segundos. Isso e so para ABRIR TELA: trocar de tela varias
        vezes seguidas nao repete o download, que trava a janela por 1 a 2
        segundos. Todo caminho que precisa do dado quentinho - disparo de e-mail,
        botao de atualizar, cadastro de transportadora nova - chama sem o
        parametro e continua indo ao banco sempre.
        """
        if not hasattr(self, "supabase") or not self.supabase.is_configured():
            self._atualizar_status_supabase()
            return False

        agora = time.time()
        if not forcar and agora - getattr(self, "_sinc_em", 0.0) < self.VALIDADE_SINC:
            self._atualizar_status_supabase()
            return getattr(self, "_sinc_ok", False)

        ok_algum = False
        transps = self.supabase.carregar_transportadoras()
        if transps is not None:
            if not transps and self.dados_transportadoras:
                if self.supabase.migrar_transportadoras(self.dados_transportadoras):
                    self.log(f"☁️ Supabase sem transportadoras: {len(self.dados_transportadoras)} contatos locais enviados.")
            else:
                self._backup_seguranca(ARQUIVO_DB)
                self.dados_transportadoras = transps
                self.salvar_json(ARQUIVO_DB, self.dados_transportadoras)
                self.invalidar_grupos_transp()
            ok_algum = True

        # Contatos por unidade: mesma protecao anti-perda do cadastro global.
        # A tabela pode nao existir ainda num Supabase antigo; nesse caso
        # carregar_* devolve None e o cache local segue valendo.
        por_unidade = self.supabase.carregar_transportadoras_unidade()
        if por_unidade is not None:
            if not por_unidade and self.dados_transportadoras_unidade:
                if self.supabase.migrar_transportadoras_unidade(self.dados_transportadoras_unidade):
                    qtd = sum(len(v) for v in self.dados_transportadoras_unidade.values())
                    self.log(f"☁️ Supabase sem contatos por unidade: {qtd} enviados do cache local.")
            elif por_unidade:
                self._backup_seguranca(ARQUIVO_DB_UNIDADE)
                self.dados_transportadoras_unidade = por_unidade
                self.salvar_json(ARQUIVO_DB_UNIDADE, self.dados_transportadoras_unidade)
                self.recarregar_indice_unidade()
                total = sum(len(v) for v in por_unidade.values())
                self.log(f"☁️ Contatos por unidade sincronizados: {total} em {len(por_unidade)} unidades.")
            ok_algum = True

        # Canhotos ja cobrados. Sem isto, a segunda maquina recobraria tudo o
        # que a primeira ja pediu. So entra o que ainda pode cair na janela da
        # tela; sem o corte a consulta cresceria para sempre.
        corte = (datetime.now() - timedelta(days=self.VALIDADE_COMPROVANTES)
                 ).strftime("%Y-%m-%d")
        pedidos = self.supabase.carregar_comprovantes_solicitados(desde=corte)
        if pedidos is not None:
            if not pedidos and self.comprovantes_solicitados:
                if self.supabase.registrar_comprovantes(self.comprovantes_solicitados):
                    self.log(f"☁️ Supabase sem comprovantes cobrados: "
                             f"{len(self.comprovantes_solicitados)} enviados do cache local.")
            else:
                self._backup_seguranca(ARQUIVO_COMPROVANTES)
                self.comprovantes_solicitados = pedidos
                self.salvar_json(ARQUIVO_COMPROVANTES, pedidos)
            ok_algum = True

        # Parametros da operacao. Tabela opcional: um Supabase antigo nao a
        # tem, e nesse caso o que estiver no cache local segue valendo.
        parametros = self.supabase.carregar_config_app()
        if parametros is not None:
            if not parametros and self.config_app:
                for chave, valor in self.config_app.items():
                    self.supabase.salvar_config_app(chave, valor)
            elif parametros:
                self.config_app = parametros
                self.salvar_json(ARQUIVO_CONFIG_APP, parametros)
            ok_algum = True

        times = self.supabase.carregar_config_times()
        if times is not None:
            for s in SIGLAS_TIMES:
                times.setdefault(s, "")
            remoto_vazio = not any(str(v or "").strip() for v in times.values())
            local_populado = any(str(v or "").strip() for v in (self.config_times or {}).values())
            if remoto_vazio and local_populado:
                if self.supabase.migrar_config_times(self.config_times):
                    self.log("☁️ Supabase sem times de CC: configuração local enviada.")
            else:
                self._backup_seguranca(ARQUIVO_CONFIG)
                self.config_times = times
                self.salvar_json(ARQUIVO_CONFIG, self.config_times)
            ok_algum = True

        hist = self.supabase.carregar_historico()
        if hist is not None:
            # Primeiro sobe o que ficou para tras, depois adota a lista remota.
            # Nesta ordem um disparo gravado com o banco fora do ar entra no
            # historico compartilhado; na ordem inversa ele seria sobrescrito.
            pendentes = [ev for ev in self.historico_envios if ev.get("pendente")]
            if pendentes and self.supabase.migrar_historico(pendentes):
                self.log(f"☁️ {len(pendentes)} disparo(s) pendente(s) enviados ao Supabase.")
                # So desmarca os pendentes se a releitura der certo. Se a rede
                # cair entre o envio e a releitura, eles continuam na lista:
                # na proxima sincronizacao o migrar_historico reconhece que ja
                # estao no banco e nao duplica nada.
                atualizado = self.supabase.carregar_historico()
                if atualizado is not None:
                    hist, pendentes = atualizado, []

            if not hist and self.historico_envios:
                if self.supabase.migrar_historico(self.historico_envios):
                    self.log(f"☁️ Supabase sem histórico: {len(self.historico_envios)} registros locais enviados.")
            else:
                self._backup_seguranca(ARQUIVO_HISTORICO)
                # O que ainda nao subiu continua na frente da lista, marcado,
                # ate conseguir subir. A tela avisa quando ha pendencia.
                self.historico_envios = pendentes + hist
                self.salvar_json(ARQUIVO_HISTORICO, self.historico_envios)
            ok_algum = True

        # Marca a hora mesmo quando deu errado: assim uma rede fora do ar nao
        # faz cada troca de tela esperar o timeout de novo. Quem precisa do dado
        # quentinho chama com forcar e passa direto por esta marca.
        self._sinc_em = time.time()
        self._sinc_ok = ok_algum
        self._atualizar_status_supabase()
        return ok_algum

    def sincronizar_com_supabase(self, incluir_filiais=True):
        ok = self.sincronizar_contatos_e_historico()
        if incluir_filiais and hasattr(self, "opt_filial"):
            valores = ["Nenhuma"] + self.listar_filiais_salvas()
            self.opt_filial.configure(values=valores)
        return ok

    def _salvar_filial_cache_e_supabase(self, filial, df):
        path_save = os.path.join(PASTA_DADOS, f"{filial}.json")
        df_save = df.copy()
        for col in ['DATA_FILTRO', 'Prev. entrega']:
            if col in df_save.columns:
                df_save[col] = df_save[col].astype(str)
        json_str = df_save.to_json(orient="records", indent=4)
        with open(path_save, "w", encoding="utf-8") as f:
            f.write(json_str)

        if self.supabase.is_configured():
            registros = json.loads(json_str)
            self.supabase.salvar_filial(filial, registros)
            self._atualizar_status_supabase()
        self.invalidar_filiais_do_banco()

    def _sincronizar_novas_transportadoras(self, transps_planilha):
        """Registra transportadoras novas e devolve quantas seguem sem e-mail.

        "Nova" e nome que o cadastro ainda nao conhece NEM pela grafia
        normalizada. Ate aqui bastava uma diferenca de caixa para nascer uma
        linha nova: foi assim que "KR Transportes" e "KR TRANSPORTES"
        passaram a conviver, uma com contato e outra sem. O disparo sempre as
        tratou como uma so - o cadastro e que nao - e quem abria a tela de
        contatos via a mesma empresa duas vezes.
        """
        unicas = sorted({str(t).strip() for t in transps_planilha if str(t).strip()})
        conhecidas = {imp_transp.normalizar_nome(n) for n in self.dados_transportadoras}
        novas = [t for t in unicas if imp_transp.normalizar_nome(t) not in conhecidas]

        if self.supabase.is_configured():
            if novas:
                self.supabase.inserir_novas_transportadoras(novas)
            self.sincronizar_contatos_e_historico()

        # A sincronizacao acima pode ter trazido do banco um nome que aqui
        # ainda nao existia, entao a lista de conhecidas e refeita.
        conhecidas = {imp_transp.normalizar_nome(n) for n in self.dados_transportadoras}
        gravar = False
        for ts in novas:
            chave = imp_transp.normalizar_nome(ts)
            if chave not in conhecidas:
                self.dados_transportadoras[ts] = ""
                conhecidas.add(chave)
                gravar = True
        if gravar:
            self.salvar_json(ARQUIVO_DB, self.dados_transportadoras)
            self.invalidar_grupos_transp()
        return sum(1 for ts in novas
                   if not str(self.dados_transportadoras.get(ts) or "").strip())

    def _centralizar_modal(self, win, largura, altura):
        win.update_idletasks()
        x = max(0, self.winfo_rootx() + (self.winfo_width() - largura) // 2)
        y = max(0, self.winfo_rooty() + (self.winfo_height() - altura) // 2)
        win.geometry(f"{largura}x{altura}+{x}+{y}")

    def abrir_config_supabase(self):
        top = Toplevel(self)
        top.title("Configuração & Sincronização Supabase")
        top.minsize(540, 470)
        top.configure(bg=COLOR_BG_MAIN)
        self._centralizar_modal(top, 580, 490)
        top.transient(self)
        top.grab_set()

        card = ctk.CTkFrame(top, fg_color=COLOR_CARD, corner_radius=12,
                            border_width=1, border_color=COLOR_BORDA)
        card.pack(fill="both", expand=True, padx=20, pady=20)

        ctk.CTkLabel(card, text="Conexão com o Supabase", font=FONTE_TITULO,
                     text_color=COLOR_TEXTO).pack(pady=(20, 4))
        status_txt = "Conectado" if self.supabase.online else ("Não configurado" if not self.supabase.is_configured() else f"Offline ({self.supabase.last_error[:60]})")
        lbl_status = ctk.CTkLabel(card, text=f"Status atual: {status_txt}",
                                  text_color=COLOR_TEXTO_SUAVE, font=FONTE_APOIO,
                                  wraplength=490)
        lbl_status.pack(pady=(0, 14), padx=20)

        ctk.CTkLabel(card, text="SUPABASE_URL", anchor="w", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE).pack(fill="x", padx=25)
        ent_url = ctk.CTkEntry(card, placeholder_text="https://seu-projeto.supabase.co",
                               height=34, font=FONTE_CORPO, border_color=COLOR_BORDA)
        ent_url.insert(0, self.supabase.url)
        ent_url.pack(fill="x", padx=25, pady=(4, 10))

        ctk.CTkLabel(card, text="SUPABASE_KEY (anon / publishable)", anchor="w",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE).pack(fill="x", padx=25)
        ent_key = ctk.CTkEntry(card, placeholder_text="sb_publishable_...", show="*",
                               height=34, font=FONTE_CORPO, border_color=COLOR_BORDA)
        ent_key.insert(0, self.supabase.key)
        ent_key.pack(fill="x", padx=25, pady=(4, 16))

        def acao_salvar_testar():
            url = ent_url.get().strip()
            key = ent_key.get().strip()
            self.supabase.salvar_config(url, key)
            ok, msg = self.supabase.testar_conexao()
            self._atualizar_status_supabase()
            if ok:
                self.sincronizar_com_supabase(incluir_filiais=True)
                lbl_status.configure(text="Status atual: Conectado", text_color=COLOR_SUCCESS)
                messagebox.showinfo("Supabase", msg, parent=top)
            else:
                lbl_status.configure(text=f"Erro: {msg[:55]}", text_color=COLOR_ERROR)
                messagebox.showerror("Supabase", msg, parent=top)

        def acao_sincronizar():
            if not self.supabase.is_configured():
                messagebox.showwarning("Supabase", "Configure URL e Key primeiro.", parent=top)
                return
            ok = self.sincronizar_com_supabase(incluir_filiais=True)
            if ok:
                lbl_status.configure(text="Status atual: Sincronizado", text_color=COLOR_SUCCESS)
                messagebox.showinfo("Supabase", "Contatos, times, histórico e filiais sincronizados!", parent=top)
            else:
                messagebox.showerror("Supabase", f"Falha ao sincronizar: {self.supabase.last_error}", parent=top)

        def acao_migrar_local():
            if not self.supabase.is_configured():
                messagebox.showwarning("Supabase", "Configure e salve URL e Key primeiro.", parent=top)
                return
            if not messagebox.askyesno("Migrar Dados Locais", "Enviar os dados locais (transportadoras, times, histórico e filiais salvas) para o Supabase?", parent=top):
                return
            ok_t = self.supabase.migrar_transportadoras(self.dados_transportadoras)
            ok_c = self.supabase.migrar_config_times(self.config_times)
            ok_h = self.supabase.migrar_historico(self.historico_envios)
            ok_f = True
            for fname in os.listdir(PASTA_DADOS):
                if fname.endswith(".json"):
                    filial = fname.replace(".json", "")
                    regs = self.carregar_json(os.path.join(PASTA_DADOS, fname), is_list=True)
                    if not self.supabase.salvar_filial(filial, regs):
                        ok_f = False
            self._atualizar_status_supabase()
            if ok_t and ok_c and ok_h and ok_f:
                self.sincronizar_com_supabase(incluir_filiais=True)
                messagebox.showinfo("Migração Concluída", "Todos os dados locais foram enviados ao Supabase!", parent=top)
            else:
                messagebox.showwarning("Migração Parcial", f"Alguns envios falharam: {self.supabase.last_error}", parent=top)

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.pack(fill="x", padx=25, pady=4)
        ctk.CTkButton(btn_row, text="Testar e salvar", font=FONTE_CORPO, height=36,
                      fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
                      command=acao_salvar_testar).pack(side="left", expand=True,
                                                       fill="x", padx=(0, 5))
        self.botao_secundario(btn_row, "Sincronizar agora", acao_sincronizar).pack(
            side="left", expand=True, fill="x", padx=(5, 0))

        self.botao_secundario(card, "Enviar os dados locais para o Supabase",
                              acao_migrar_local).pack(fill="x", padx=25, pady=(10, 8))
        ctk.CTkLabel(card,
                     text="Antes do primeiro uso, rode 'supabase_schema.sql' no SQL Editor do Supabase.",
                     text_color=COLOR_TEXTO_SUAVE, font=FONTE_APOIO,
                     wraplength=490).pack(pady=(4, 16), padx=20)

    def extrair_uf_segura(self, texto):
        t = str(texto).upper().strip()
        if "/" in t: return t.split("/")[-1].strip()
        elif "-" in t: return t.split("-")[-1].strip()
        return "N/A"

    def limpar_cnpj(self, valor):
        return re.sub(r'\D', '', str(valor))
    
    def limpar_base_dados(self):
        if messagebox.askyesno("Limpar Base", "Tem certeza? Isso apagará todas as planilhas importadas (local e Supabase)."):
            try:
                files = glob.glob(os.path.join(PASTA_DADOS, "*.json"))
                for f in files:
                    os.remove(f)
                if self.supabase.is_configured():
                    self.supabase.limpar_filiais()
                    self._atualizar_status_supabase()
                self.invalidar_filiais_do_banco()
                self.invalidar_sinc()
                self.opt_filial.configure(values=["Nenhuma"])
                self.opt_filial.set("Nenhuma")
                self.df_atual = None
                self.df_dash = None
                self.filial_atual = "Geral"
                self.show_painel()
                messagebox.showinfo("Sucesso", "Base limpa! Reimporte as planilhas.")
            except Exception as e:
                messagebox.showerror("Erro", str(e))

    def registrar_historico(self, transp, qtd, filial="", tipo=contab.TIPO_COBRANCA,
                            destinatarios=""):
        """Grava um disparo no banco e no cache local.

        O que nao chegou ao banco fica marcado como pendente. Sem essa marca a
        sincronizacao seguinte trocaria o cache local pela lista remota - que
        nao contem o disparo - e o envio feito com o Supabase fora do ar
        desapareceria da contabilizacao sem deixar rastro.

        `destinatarios` guarda para onde o e-mail saiu. Sem isso, saber se uma
        cobranca foi enviada dependia de o transportador responder - e silencio
        nao distinguia "nao recebeu" de "recebeu e nao respondeu".
        """
        agora = datetime.now()
        evento = {
            "destinatarios": str(destinatarios or ""),
            "data": agora.strftime("%d/%m/%Y"),
            "hora": agora.strftime("%H:%M"),
            "transportadora": str(transp).strip(),
            "qtd_notas": int(qtd),
            "filial": filial or self.filial_atual,
            "usuario": self.supabase.usuario_atual(),
            "tipo": tipo,
            "data_ref": agora.strftime("%Y-%m-%d"),
        }

        gravado = False
        if self.supabase.is_configured():
            gravado = self.supabase.registrar_historico(evento)
            self._atualizar_status_supabase()
        if not gravado:
            evento["pendente"] = True

        self.historico_envios.insert(0, evento)
        self.salvar_json(ARQUIVO_HISTORICO, self.historico_envios)

    def registrar_audit_hist(self, filial, qtd_erros):
        hoje = datetime.now().strftime("%d/%m/%Y")
        for item in self.historico_auditoria:
            if item.get("data") == hoje and item.get("filial") == filial:
                item["qtd_erros"] = int(qtd_erros)
                self.salvar_json(ARQUIVO_AUDIT_HIST, self.historico_auditoria)
                return
        
        novo_registro = {
            "data": hoje,
            "filial": filial,
            "qtd_erros": int(qtd_erros),
            "timestamp": datetime.now().timestamp()
        }
        self.historico_auditoria.append(novo_registro)
        self.salvar_json(ARQUIVO_AUDIT_HIST, self.historico_auditoria)

    def verificar_envio_hoje(self, transp, tipo=contab.TIPO_COBRANCA, filial=None):
        """Esta transportadora ja recebeu hoje este disparo, por esta unidade?

        A regra esta em contabilizacao.ja_enviado, que explica o porque de cada
        criterio. Aqui fica so o recorte do dia.
        """
        hoje = datetime.now().strftime("%d/%m/%Y")
        # Filtra pela data crua ANTES de normalizar: assim so os disparos de
        # hoje pagam o custo da normalizacao, e nao o historico inteiro - que
        # agora vem completo do banco, sem teto.
        do_dia = [contab.normalizar(ev) for ev in self.historico_envios
                  if ev.get("data") == hoje]
        return contab.ja_enviado(do_dia, transp, tipo,
                                 contab.sigla_unidade(filial or self.filial_atual))

    def log(self, mensagem):
        if hasattr(self, 'txt_log_operacoes') and self.txt_log_operacoes.winfo_exists():
            ts = datetime.now().strftime("[%H:%M:%S]")
            self.txt_log_operacoes.configure(state="normal")
            self.txt_log_operacoes.insert("0.0", f"{ts} {mensagem}\n")
            self.txt_log_operacoes.configure(state="disabled")

    # ------------------------------------------------------------------
    # Atualizacao automatica
    # ------------------------------------------------------------------
    def verificar_atualizacao(self, silencioso=True):
        """Consulta a versao publicada sem travar a interface.

        Roda em thread porque a consulta depende da rede: na abertura, um
        Supabase lento deixaria a janela congelada antes de aparecer.
        """
        if not self.supabase.is_configured():
            if not silencioso:
                messagebox.showinfo("Atualizacao", "Configure o Supabase para receber atualizacoes.")
            return

        def consultar():
            try:
                info = self.supabase.carregar_versao_publicada()
            except Exception:
                info = None
            self.after(0, lambda: self._tratar_versao(info, silencioso))

        threading.Thread(target=consultar, daemon=True).start()

    def _tratar_versao(self, info, silencioso):
        if not info:
            if not silencioso:
                messagebox.showinfo("Atualizacao", f"Voce esta na versao {VERSAO_APP}.\nNenhuma versao publicada foi encontrada.")
            return

        remota = str(info.get("versao") or "")
        if not atualizador.ha_atualizacao(VERSAO_APP, remota):
            self.log(f"\u2714\ufe0f Versao {VERSAO_APP} esta atualizada.")
            if not silencioso:
                messagebox.showinfo("Atualizacao", f"Voce ja esta na versao mais recente ({VERSAO_APP}).")
            return

        self.log(f"\u2b06\ufe0f Versao {remota} disponivel (voce esta na {VERSAO_APP}).")

        if not atualizador.executavel_atual():
            # Rodando pelo codigo-fonte nao ha binario para trocar.
            if not silencioso:
                messagebox.showinfo(
                    "Atualizacao",
                    f"Versao {remota} publicada.\n\nComo o app esta rodando pelo codigo-fonte, "
                    "atualize pelo Git em vez do executavel.",
                )
            return

        notas = str(info.get("notas") or "").strip()
        obrigatoria = bool(info.get("obrigatoria"))
        texto = f"Versao {remota} disponivel (voce esta na {VERSAO_APP})."
        if notas:
            texto += f"\n\nNovidades:\n{notas}"
        texto += "\n\nO app vai baixar a atualizacao e reabrir sozinho.\nAtualizar agora?"

        if obrigatoria:
            messagebox.showwarning("Atualizacao obrigatoria", f"Versao {remota} e obrigatoria.\n\n{notas}")
            self._aplicar_atualizacao(info)
        elif messagebox.askyesno("Atualizacao disponivel", texto):
            self._aplicar_atualizacao(info)

    def _aplicar_atualizacao(self, info):
        """Baixa, confere o hash e agenda a troca do executavel."""
        exe_atual = atualizador.executavel_atual()
        pasta_app = atualizador.pasta_do_app()
        if not exe_atual or not pasta_app:
            return

        # O pacote publicado e a pasta inteira do aplicativo, compactada. O
        # download e a extracao acontecem ACIMA da instalacao, porque e a pasta
        # de baixo que sera substituida.
        acima = os.path.dirname(pasta_app)
        destino = os.path.join(acima, "_rpa_nova_versao.zip")
        pasta_extraida = os.path.join(acima, "_rpa_nova_versao")

        janela = Toplevel(self)
        janela.title("Baixando atualizacao")
        janela.geometry("420x150")
        janela.transient(self)
        janela.grab_set()
        ctk.CTkLabel(janela, text=f"Baixando a versão {info.get('versao')}...",
                     font=FONTE_SECAO, text_color=COLOR_TEXTO).pack(pady=(22, 10))
        barra = ctk.CTkProgressBar(janela, width=340, progress_color=COLOR_SIDEBAR)
        barra.set(0)
        barra.pack(pady=4)
        lbl = ctk.CTkLabel(janela, text="iniciando...", font=FONTE_APOIO,
                           text_color=COLOR_TEXTO_SUAVE)
        lbl.pack(pady=6)

        estado = {}

        def progresso(baixado, total):
            if total:
                estado["fracao"] = baixado / total
                estado["texto"] = f"{baixado / 1048576:.1f} MB de {total / 1048576:.1f} MB"
            else:
                estado["texto"] = f"{baixado / 1048576:.1f} MB"

        def pintar():
            if "fracao" in estado:
                barra.set(estado["fracao"])
            if "texto" in estado:
                lbl.configure(text=estado["texto"])
            if not estado.get("fim"):
                self.after(200, pintar)

        def baixar():
            ok, resultado = atualizador.baixar(
                str(info.get("url_download")),
                destino,
                sha256_esperado=str(info.get("sha256") or "") or None,
                progresso=progresso,
            )
            if ok:
                # Extrair aqui, e nao na volta para a interface: sao mais de
                # 100 MB em milhares de arquivos, e a janela ficaria congelada.
                estado["texto"] = "Extraindo a versao nova..."
                try:
                    resultado = atualizador.extrair_zip(destino, pasta_extraida)
                    os.remove(destino)
                except Exception as e:
                    ok, resultado = False, f"falha ao abrir o pacote baixado: {e}"
                    for lixo in (destino, pasta_extraida):
                        try:
                            shutil.rmtree(lixo) if os.path.isdir(lixo) else os.remove(lixo)
                        except OSError:
                            pass
            estado["fim"] = True
            self.after(0, lambda: concluir(ok, resultado))

        def concluir(ok, resultado):
            try:
                janela.grab_release()
                janela.destroy()
            except Exception:
                pass

            if not ok:
                self.log(f"\u274c Falha ao baixar a atualizacao: {resultado}")
                messagebox.showerror(
                    "Falha na atualizacao",
                    f"Nao foi possivel atualizar:\n{resultado}\n\nO aplicativo continua funcionando normalmente.",
                )
                return

            try:
                # resultado traz a pasta ja extraida. O PID vai para o script:
                # ele espera ESTE processo sair antes de trocar a pasta.
                bat = atualizador.montar_script_troca(
                    pasta_app, resultado, os.path.basename(exe_atual), pid=os.getpid(),
                    pasta_extracao=pasta_extraida,
                )
                atualizador.disparar_troca(bat)
            except Exception as e:
                self.log(f"\u274c Falha ao preparar a troca: {e}")
                messagebox.showerror("Falha na atualizacao", f"Download concluido, mas a troca falhou:\n{e}")
                return

            messagebox.showinfo(
                "Atualizacao pronta",
                "O aplicativo vai fechar e reabrir ja atualizado.\nAguarde alguns segundos.",
            )
            self.destroy()

        threading.Thread(target=baixar, daemon=True).start()
        pintar()

    def sigla_filial(self, filial=None):
        """Sigla de duas letras da filial ("PA - Para" -> "PA")."""
        alvo = filial if filial is not None else self.filial_atual
        return str(alvo or "").split(" - ")[0].strip().upper()

    def emails_da_transportadora(self, nome, filial=None):
        """Contatos de cobranca de uma transportadora na filial informada.

        Procura primeiro o contato especifico da unidade; so cai para o
        cadastro global quando a unidade nao tem contato proprio. A ordem
        importa: a Braspress, por exemplo, atende o PA com uma equipe e as
        demais filiais com outra, e o cadastro global mandaria a cobranca do
        PA para a regional errada.
        """
        nome = str(nome or "").strip()
        if not nome:
            return ""

        sigla = self.sigla_filial(filial)
        if sigla and self.indice_transp_unidade:
            emails, _casado, _conf = imp_transp.resolver(
                nome, sigla, self.indice_transp_unidade
            )
            if emails:
                if cad_transp.eh_unidade_remetente(";".join(emails)):
                    return self.emails_do_time(sigla)
                return self.tratar_emails(";".join(emails))

        # Cadastro global: tenta a chave exata e, so se falhar, compara pelo
        # nome normalizado. O mesmo transportador aparece nas cargas com
        # grafias diferentes ("KR Transportes" e "KR TRANSPORTES" sao duas
        # entradas, e so uma tem contato). A comparacao aqui e exata apos
        # normalizar, sem aproximacao: nome parecido nao pode virar contato de
        # outra empresa.
        direto = str(self.dados_transportadoras.get(nome) or "").strip()
        if cad_transp.eh_unidade_remetente(direto):
            return self.emails_do_time(sigla)
        if direto:
            return self.tratar_emails(direto)

        alvo = imp_transp.normalizar_nome(nome)
        for cadastrado, emails in self.dados_transportadoras.items():
            if imp_transp.normalizar_nome(cadastrado) != alvo:
                continue
            if cad_transp.eh_unidade_remetente(emails):
                return self.emails_do_time(sigla)
            if str(emails or "").strip():
                return self.tratar_emails(emails)
        return ""

    def _avisar_sem_contato(self, transportadoras, filial=None):
        """Avisa no log quem tem pendencia e vai ser pulada por falta de e-mail.

        O alerta de "novas transportadoras" so pega quem entrou agora. Quem
        esta no cadastro ha meses sem contato passava batido ate o disparo
        pular a empresa - quando a carga ja estava atrasada e o e-mail nao
        saiu. Aqui a conta e feita com a planilha ainda na tela.
        """
        sem = sorted({str(t).strip() for t in (transportadoras or [])
                      if str(t).strip()
                      and not self.emails_da_transportadora(t, filial)})
        if not sem:
            return 0
        amostra = ", ".join(sem[:4]) + (f" e mais {len(sem) - 4}" if len(sem) > 4 else "")
        self.log(f"⚠️ {len(sem)} transportadora(s) com pendência e sem e-mail: {amostra}.")
        self.log("   Cadastre em Gestão de Contatos — o filtro “Sem contato” lista todas.")
        return len(sem)

    def emails_do_time(self, sigla):
        """Contatos do time da filial - destino de quem "cobra a unidade".

        Transportadora marcada assim nao tem contato externo a cobrar: e o
        "Cliente Retira | FOB", os Correios, o transporte proprio da Fotus.
        Quem responde pela entrega e a unidade que despachou, entao a
        cobranca vai para o time dela em vez de ser engolida em silencio.
        """
        return self.tratar_emails(self.config_times.get(str(sigla or ""), ""))

    def recarregar_indice_unidade(self):
        """Reconstroi o indice de busca apos alterar os contatos por unidade."""
        self.indice_transp_unidade = imp_transp.construir_indice(
            self.dados_transportadoras_unidade
        )
        self.invalidar_grupos_transp()

    def invalidar_grupos_transp(self):
        """Manda recalcular o agrupamento do cadastro na proxima consulta."""
        self._grupos_transp = None

    def grupos_transportadoras(self):
        """Cadastro agrupado por destino de cobranca, calculado sob demanda.

        Montar os grupos compara cada nome com as oito unidades. Refazer isso
        a cada tecla digitada na busca deixava a lista travada, entao o
        resultado fica guardado ate alguem mexer no cadastro.
        """
        if getattr(self, "_grupos_transp", None) is None:
            self._grupos_transp = cad_transp.agrupar(
                self.dados_transportadoras.keys(),
                self.dados_transportadoras,
                indice=self.indice_transp_unidade,
            )
        return self._grupos_transp

    def tratar_emails(self, texto):
        if not texto: return ""
        return ";".join([e.strip() for e in str(texto).replace(",", ";").replace("\n", ";").split(";") if e.strip()])

    def copia_da_cobranca(self, sigla=None):
        """Quem entra em copia numa cobranca de atraso.

        O time da filial e lido do CADASTRO, na hora do envio, e nao do campo
        da tela. O campo e preenchido uma vez, quando a tela monta ou a
        planilha entra; integrante cadastrado depois disso ficava de fora
        mesmo com o banco ja sincronizado - a cobranca saia para a lista de
        minutos atras, e nada na tela denunciava isso.

        O que estiver digitado no campo continua valendo e e somado: ele serve
        para incluir alguem pontualmente. Tirar alguem da copia se faz na
        Gestao de Contatos, que e a fonte, e nao apagando do campo.
        """
        partes = [self.emails_do_time(sigla or self.sigla_filial())]
        if hasattr(self, "entry_cc"):
            partes.append(self.entry_cc.get())
        return self.unir_emails(*partes)

    def _mostrar_time_da_filial(self, sigla):
        """Traz para o campo o time da filial escolhida no menu.

        O time da filial da PLANILHA entra em copia de qualquer jeito, no
        envio. Este menu serve para puxar o time de outra filial quando a
        cobranca interessa as duas.
        """
        if not hasattr(self, "entry_cc"):
            return
        self.entry_cc.delete(0, "end")
        self.entry_cc.insert(0, self.config_times.get(str(sigla or ""), ""))

    @staticmethod
    def unir_emails(*textos):
        """Junta listas de e-mail sem repetir ninguem, na ordem de entrada.

        A comparacao ignora caixa: o mesmo endereco escrito de dois jeitos e
        a mesma pessoa, e apareceria duas vezes no registro do disparo.
        """
        vistos, saida = set(), []
        for texto in textos:
            for e in str(texto or "").replace(",", ";").replace("\n", ";").split(";"):
                e = e.strip()
                if e and e.lower() not in vistos:
                    vistos.add(e.lower())
                    saida.append(e)
        return ";".join(saida)

    def _adicionar_destinatarios(self, mail, emails_str, tipo=1, evitar=None):
        """ tipo 1 = To, 2 = CC

        evitar sao enderecos ja usados no e-mail. Passando o "para" ao montar
        a copia, ninguem aparece duas vezes na mesma mensagem - o que
        acontecia sempre que a cobranca ia para a propria unidade, ja que o
        time da filial tambem entra em copia por padrao.
        """
        if not emails_str: return
        usados = {e.strip().lower()
                  for e in str(evitar or "").split(";") if e.strip()}
        for e in [e.strip() for e in str(emails_str).split(";") if e.strip()]:
            if e.lower() in usados:
                continue
            usados.add(e.lower())
            recipient = mail.Recipients.Add(e)
            recipient.Type = tipo

    def padronizar_status(self, row):
        s = str(row.get('Situação', '')).lower()
        if "entreg" in s:
            if "fora" in s: return "Entregue - Fora do Prazo"
            return "Entregue - No Prazo"
        elif "trânsito" in s or "transito" in s:
            if "fora" in s: return "Em Trânsito - Fora do Prazo"
            return "Em Trânsito - No Prazo"
        return "Outros"

    def trocar_contexto(self, escolha):
        if escolha == "Nenhuma": return
        path = os.path.join(PASTA_DADOS, f"{escolha}.json")
        df_carregado = None
        if self.supabase.is_configured():
            regs = self.supabase.carregar_filial(escolha)
            self._atualizar_status_supabase()
            # Lista vazia nao sobrescreve o cache local: cai no arquivo em disco.
            if regs:
                df_carregado = pd.DataFrame(regs)
                self.salvar_json(path, regs)

        if df_carregado is None and os.path.exists(path):
            df_carregado = pd.read_json(path)

        if df_carregado is not None:
            try:
                self.df_atual = df_carregado
                processar_datas_tracking(self.df_atual, usar_data_filtro_existente=True)
                
                self.df_atual['Status_Padrao'] = self.df_atual.apply(self.padronizar_status, axis=1)
                
                self.df_dash = self.df_atual.copy()
                self.filial_atual = escolha
                self.opt_filial.set(escolha)
                self.processar_auditoria() 
                messagebox.showinfo("Sucesso", f"Dados de {escolha} carregados!")
                self.show_dashboard()
            except Exception as e: 
                messagebox.showerror("Erro", str(e))

    def processar_auditoria(self):
        if self.df_atual is None: return
        erros = []
        df = self.df_atual
        col_dt = next((c for c in ['Dt. emi.', 'Emissão NF', 'Data Emissão'] if c in df.columns), None)
        col_cod = next((c for c in ['Cód. últ. ocorrência', 'Cod Ocorrencia'] if c in df.columns), None)
        col_ctrc = next((c for c in ['CTRC', 'Conhecimento', 'CTE'] if c in df.columns), 'CTRC')

        for idx, row in df.iterrows():
            divs = []
            val_nf = str(row.get('NF', ''))
            if not val_nf or val_nf.lower() == 'nan': 
                divs.append("Sem NF")

            if col_dt:
                val_dt = row.get(col_dt)
                if pd.isna(val_dt) or str(val_dt).strip() == '': 
                    divs.append("Data de Emissão Vazia")

            if col_cod:
                val_cod = str(row.get(col_cod, '')).strip().replace('.0', '')
                if val_cod in ['99', '-', 'nan', 'None', '']: 
                    divs.append(f"Erro Parametrização (Cód {val_cod})")

            val_transp = str(row.get('Transportadora', ''))
            if not val_transp or val_transp.lower() == 'nan': 
                divs.append("Transportadora não identificada")

            if divs:
                erros.append({
                    "Transportadora": row.get('Transportadora', 'N/A'), 
                    "NF": val_nf if val_nf and val_nf != 'nan' else 'S/N',
                    "CTRC": row.get(col_ctrc, '-'),
                    "Situação": str(row.get('Situação', '')),
                    "Divergencias": ", ".join(divs)
                })
        self.df_auditoria = pd.DataFrame(erros)

    def acao_upload(self):
        f = filedialog.askopenfilename()
        if not f: return
        try:
            self.log("--- LENDO ARQUIVO ---")
            df = pd.read_excel(f)
            df.columns = [c.strip() for c in df.columns]
            
            tem_prev = processar_datas_tracking(df, usar_data_filtro_existente=False)
            if not tem_prev:
                self.log("Aviso: Sem 'Prev. entrega'.")

            if 'Destino' in df.columns: 
                df['UF'] = df['Destino'].apply(self.extrair_uf_segura)
            else: 
                df['UF'] = "N/A"

            # --- DETECÇÃO DE FILIAL APRIMORADA ---
            self.filial_atual = "Geral (Sem CNPJ)"
            if 'Remetente' in df.columns:
                remetentes_unicos = df['Remetente'].dropna().astype(str).unique()
                encontrou = False
                for r in remetentes_unicos:
                    r_limpo = self.limpar_cnpj(r)
                    for cnpj_key, nome_filial in MAPA_FILIAIS.items():
                        if cnpj_key in r_limpo:
                            self.filial_atual = nome_filial
                            encontrou = True
                            break
                    if encontrou: break
            
            df['Status_Padrao'] = df.apply(self.padronizar_status, axis=1)
            self.df_atual = df
            self.df_dash = df.copy()
            self.processar_auditoria()
            
            qtd_erros = len(self.df_auditoria) if self.df_auditoria is not None else 0
            self.registrar_audit_hist(self.filial_atual, qtd_erros)
            
            novas_transp_adicionadas = 0
            if 'Transportadora' in df.columns:
                novas_transp_adicionadas = self._sincronizar_novas_transportadoras(df['Transportadora'].unique())

            self._salvar_filial_cache_e_supabase(self.filial_atual, df)
            
            self.opt_filial.configure(values=["Nenhuma"] + self.listar_filiais_salvas())
            self.opt_filial.set(self.filial_atual)

            cond1 = df['Situação'].astype(str).str.contains("Fora do prazo", case=False, na=False)
            cond2 = df['Situação'].astype(str).str.contains("Trânsito", case=False, na=False)
            pendentes = df[cond1 & cond2]['Transportadora'].unique()
            lista_pendentes = sorted(list(pendentes))
            self.opt_transp_individual.configure(values=lista_pendentes)
            if lista_pendentes:
                self.opt_transp_individual.set(lista_pendentes[0])

            self.log(f"Dados de {self.filial_atual} salvos.")
            self.btn_disparar.configure(state="normal")
            self.btn_disparar_individual.configure(state="normal")
            self._avisar_sem_contato(pendentes)
            # Confirmacao no proprio passo 1: o log fica no rodape e o usuario
            # precisa saber ali mesmo que o arquivo entrou e qual filial saiu.
            if hasattr(self, "lbl_arquivo"):
                self.lbl_arquivo.configure(
                    text=f"{len(df)} registros · {self.filial_atual} · {len(pendentes)} com pendência",
                    text_color=COLOR_SUCCESS)
            
            sigla = self.filial_atual.split(" - ")[0]
            if sigla in self.config_times:
                self.opt_filial_painel.set(sigla)
                self.entry_cc.delete(0, "end")
                self.entry_cc.insert(0, self.config_times[sigla])

            if qtd_erros > 0:
                self.log(f"ALERTA: {qtd_erros} erros detectados.")
                messagebox.showwarning("Divergências", f"⚠️ Encontramos {qtd_erros} problemas. Veja a aba Auditoria.")

            if novas_transp_adicionadas > 0:
                resp = messagebox.askyesno("Novas Transportadoras", f"Foram detectadas {novas_transp_adicionadas} novas transportadoras sem e-mail cadastrado.\nDeseja preencher os e-mails agora na tela de Gestão de Contatos?")
                if resp:
                    self.show_cadastro()
                    return

        except Exception as e: 
            self.log(f"ERRO: {str(e)}")

    # --- NOVO: EXPORTAÇÃO E SHARE ---
    def gerar_grafico_base64(self, fig):
        buf = io.BytesIO()
        fig.savefig(buf, format='png', bbox_inches='tight')
        buf.seek(0)
        img_str = base64.b64encode(buf.read()).decode("utf-8")
        plt.close(fig) 
        return img_str

    def acao_exportar_excel(self, df_target, nome_padrao="Relatorio"):
        if df_target is None or df_target.empty:
            messagebox.showwarning("Aviso", "Sem dados para exportar.")
            return
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", 
                                                 initialfile=f"{nome_padrao}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                                                 filetypes=[("Excel", "*.xlsx")])
        if file_path:
            try:
                df_target.to_excel(file_path, index=False)
                messagebox.showinfo("Sucesso", "Arquivo Excel exportado com sucesso!")
            except Exception as e:
                messagebox.showerror("Erro", f"Falha ao salvar: {e}")

    def acao_gerar_relatorio_mobile(self, df_target, titulo="Relatório FOTUS"):
        if df_target is None or df_target.empty:
            messagebox.showwarning("Aviso", "Sem dados para gerar relatório.")
            return

        file_path = filedialog.asksaveasfilename(defaultextension=".html", 
                                                 initialfile=f"Relatorio_Mobile_{datetime.now().strftime('%Y%m%d')}.html",
                                                 filetypes=[("HTML", "*.html")])
        if not file_path: return

        # KPIs
        total = len(df_target)
        atraso = 0; sla = 0; no_prazo = 0
        if 'Status_Padrao' in df_target.columns:
            s = df_target['Status_Padrao']
            atraso = len(df_target[s.str.contains("Fora do Prazo", na=False)])
            no_prazo = total - atraso
            sla = (no_prazo / total * 100) if total > 0 else 0
            
            v_ent_ok = len(df_target[s == "Entregue - No Prazo"])
            v_ent_nok = len(df_target[s == "Entregue - Fora do Prazo"])
            v_tra_ok = len(df_target[s == "Em Trânsito - No Prazo"])
            v_tra_nok = len(df_target[s == "Em Trânsito - Fora do Prazo"])
            vals_status = [v_ent_ok, v_ent_nok, v_tra_ok, v_tra_nok]
            labels_status = ["Entr. OK", "Entr. ATR", "Trans. OK", "Trans. ATR"]
            colors_status = [COLORS_STATUS["Entregue - No Prazo"], COLORS_STATUS["Entregue - Fora do Prazo"], 
                             COLORS_STATUS["Em Trânsito - No Prazo"], COLORS_STATUS["Em Trânsito - Fora do Prazo"]]
        else:
             vals_status = []

        # 1. Gráfico Status (COLUNAS)
        fig1 = Figure(figsize=(5, 4), dpi=100)
        ax1 = fig1.add_subplot(111)
        bars1 = ax1.bar(labels_status, vals_status, color=colors_status)
        ax1.set_title("Distribuição de Status")
        ax1.spines['top'].set_visible(False)
        ax1.spines['right'].set_visible(False)
        ax1.spines['left'].set_visible(False)
        ax1.get_yaxis().set_visible(False)
        ax1.set_xticklabels(labels_status, rotation=30, ha='right')
        fig1.tight_layout()
        
        for b in bars1:
            h = b.get_height()
            if h > 0:
                pct = (h/total*100) if total > 0 else 0
                ax1.text(b.get_x()+b.get_width()/2, h, f'{int(h)}\n({pct:.1f}%)', ha='center', va='bottom', fontsize=8)
        img_chart1 = self.gerar_grafico_base64(fig1)

        # 2. Top Transportadoras
        if 'Filial_Origem' in df_target.columns:
            top_series = df_target.groupby(['Transportadora', 'Filial_Origem']).size().sort_values(ascending=False).head(5)
            top_labels = [f"{t[0][:15]} ({t[1]})" for t in top_series.index]
            top_values = top_series.values
            top_transp_data = {f"{k[0]} ({k[1]})": v for k, v in top_series.items()}
        else:
            top_series = df_target['Transportadora'].value_counts().head(5)
            top_labels = [t[:20] for t in top_series.index]
            top_values = top_series.values
            top_transp_data = top_series.to_dict()

        fig2 = Figure(figsize=(8, 5), dpi=100, facecolor=COLOR_CARD)
        ax2 = fig2.add_subplot(111)
        ax2.set_facecolor(COLOR_CARD)
        y_pos = np.arange(len(top_values))
        ax2.barh(y_pos, top_values, color=COLOR_SIDEBAR)
        ax2.set_yticks(y_pos)
        ax2.set_yticklabels(top_labels, fontsize=9)
        ax2.invert_yaxis()
        ax2.set_title("Maior Volume de Cargas")
        ax2.spines['top'].set_visible(False)
        ax2.spines['right'].set_visible(False)
        
        for i, v in enumerate(top_values):
            pct = (v/total*100) if total > 0 else 0
            ax2.text(v, i, f' {v} ({pct:.1f}%)', va='center', fontsize=9, fontweight='bold')
        fig2.tight_layout()
        img_chart2 = self.gerar_grafico_base64(fig2)

        # 2.1 Gráfico Top UF
        if 'UF' in df_target.columns:
             top_uf = df_target['UF'].value_counts().head(5)
             top_uf_labels = top_uf.index
             top_uf_values = top_uf.values
             top_uf_data = top_uf.to_dict()
        else:
             top_uf_data = {}
             top_uf_values = []
             
        if len(top_uf_values) > 0:
            fig_uf = Figure(figsize=(8, 5), dpi=100)
            ax_uf = fig_uf.add_subplot(111)
            y_pos_uf = np.arange(len(top_uf_values))
            ax_uf.barh(y_pos_uf, top_uf_values, color=COLOR_ACCENT)
            ax_uf.set_yticks(y_pos_uf)
            ax_uf.set_yticklabels(top_uf_labels, fontsize=9)
            ax_uf.invert_yaxis()
            
            # Título Dinâmico
            titulo_uf = f"Top 5 Estados de DESTINO"
            if self.filial_atual != "Geral":
                titulo_uf += f" (Saindo de {self.filial_atual.split(' - ')[0]})"
            ax_uf.set_title(titulo_uf)
            
            ax_uf.spines['top'].set_visible(False)
            ax_uf.spines['right'].set_visible(False)
            for i, v in enumerate(top_uf_values):
                pct = (v/total*100) if total > 0 else 0
                ax_uf.text(v, i, f' {v} ({pct:.1f}%)', va='center', fontsize=9, fontweight='bold')
            fig_uf.tight_layout()
            img_chart_uf = self.gerar_grafico_base64(fig_uf)
        else:
            img_chart_uf = ""

        # 3 e 4. Comparativos com % e QTD
        extra_charts_html = ""
        if 'Status_Padrao' in df_target.columns:
            col_agrup = 'Filial_Origem' if 'Filial_Origem' in df_target.columns else 'UF'
            if col_agrup not in df_target.columns:
                 df_target['CD'] = "Geral"
                 col_agrup = 'CD'
            filiais = df_target[col_agrup].unique()
            
            # --- ENTREGAS ---
            fig_ent = Figure(figsize=(8, 6), dpi=100); ax_ent = fig_ent.add_subplot(111)
            statuses_ent = ["Entregue - No Prazo", "Entregue - Fora do Prazo"]
            x = np.arange(len(filiais)); width = 0.35
            
            for i, status in enumerate(statuses_ent):
                vals = []
                for f in filiais:
                    d_filial = df_target[df_target[col_agrup] == f]
                    v = len(d_filial[d_filial['Status_Padrao'] == status])
                    vals.append(v)
                
                offset = (i - 0.5) * width
                bars = ax_ent.bar(x + offset, vals, width, label=status, color=COLORS_STATUS.get(status, "gray"))
                
                for k, b in enumerate(bars):
                    h = b.get_height()
                    if h > 0:
                        # Calcula % relativo ao total da FILIAL
                        total_filial = len(df_target[df_target[col_agrup] == filiais[k]])
                        pct = (h/total_filial*100) if total_filial > 0 else 0
                        ax_ent.text(b.get_x()+b.get_width()/2, h, f'{int(h)}\n({pct:.1f}%)', ha='center', va='bottom', fontsize=8, fontweight='bold')

            ax_ent.set_xticks(x); ax_ent.set_xticklabels(filiais, rotation=30, ha='right', fontsize=9)
            ax_ent.legend(loc='upper center', bbox_to_anchor=(0.5, 1.15), ncol=2)
            ax_ent.set_title("Comparativo: Entregas Finalizadas")
            ax_ent.spines['top'].set_visible(False); ax_ent.spines['right'].set_visible(False)
            fig_ent.tight_layout()
            img_chart_ent = self.gerar_grafico_base64(fig_ent)

            # --- TRÂNSITO ---
            fig_tra = Figure(figsize=(8, 6), dpi=100); ax_tra = fig_tra.add_subplot(111)
            statuses_tra = ["Em Trânsito - No Prazo", "Em Trânsito - Fora do Prazo"]
            
            for i, status in enumerate(statuses_tra):
                vals = []
                for f in filiais:
                    d_filial = df_target[df_target[col_agrup] == f]
                    v = len(d_filial[d_filial['Status_Padrao'] == status])
                    vals.append(v)
                
                offset = (i - 0.5) * width
                bars = ax_tra.bar(x + offset, vals, width, label=status, color=COLORS_STATUS.get(status, "gray"))
                
                for k, b in enumerate(bars):
                    h = b.get_height()
                    if h > 0: 
                        total_filial = len(df_target[df_target[col_agrup] == filiais[k]])
                        pct = (h/total_filial*100) if total_filial > 0 else 0
                        ax_tra.text(b.get_x()+b.get_width()/2, h, f'{int(h)}\n({pct:.1f}%)', ha='center', va='bottom', fontsize=8, fontweight='bold')

            ax_tra.set_xticks(x); ax_tra.set_xticklabels(filiais, rotation=30, ha='right', fontsize=9)
            ax_tra.legend(loc='upper center', bbox_to_anchor=(0.5, 1.15), ncol=2)
            ax_tra.set_title("Comparativo: Status em Trânsito (Volume)")
            ax_tra.spines['top'].set_visible(False); ax_tra.spines['right'].set_visible(False)
            fig_tra.tight_layout()
            img_chart_tra = self.gerar_grafico_base64(fig_tra)
            
            extra_charts_html = f"""<div class="card"><img src="data:image/png;base64,{img_chart_ent}" alt="Entregas"></div><div class="card"><img src="data:image/png;base64,{img_chart_tra}" alt="Transito"></div>"""

        rows_transp = ""
        for k, v in top_transp_data.items():
             pct = (v/total*100) if total > 0 else 0
             rows_transp += f"<tr><td>{k}</td><td style='text-align:right'><b>{v}</b> <span style='color:#777; font-size:11px'>({pct:.1f}%)</span><div style='background:#eee; height:4px; width:100%; border-radius:2px; margin-top:2px'><div style='background:{COLOR_SIDEBAR}; height:4px; width:{pct}%; border-radius:2px'></div></div></td></tr>"
        
        rows_uf = ""
        for k, v in top_uf_data.items():
             pct = (v/total*100) if total > 0 else 0
             rows_uf += f"<tr><td>{k}</td><td style='text-align:right'><b>{v}</b> <span style='color:#777; font-size:11px'>({pct:.1f}%)</span><div style='background:#eee; height:4px; width:100%; border-radius:2px; margin-top:2px'><div style='background:{COLOR_ACCENT}; height:4px; width:{pct}%; border-radius:2px'></div></div></td></tr>"

        html_content = f"""<!DOCTYPE html><html lang="pt-br"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0"><title>{titulo}</title><style>body {{ font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; background-color: #F0F2F5; margin: 0; padding: 0; }}.header {{ background-color: {COLOR_SIDEBAR}; color: white; padding: 20px; text-align: center; }}.header h1 {{ margin: 0; font-size: 22px; }}.header p {{ margin: 5px 0 0; opacity: 0.8; font-size: 14px; }}.container {{ padding: 15px; max-width: 800px; margin: 0 auto; }}.card {{ background: white; border-radius: 12px; padding: 15px; margin-bottom: 15px; box-shadow: 0 2px 5px rgba(0,0,0,0.05); overflow: hidden; }}.kpi-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-bottom: 10px; }}.kpi-box {{ background: #f8f9fa; padding: 15px; border-radius: 8px; text-align: center; border: 1px solid #eee; }}.kpi-val {{ font-size: 20px; font-weight: bold; color: {COLOR_SIDEBAR}; }}.kpi-label {{ font-size: 11px; color: #666; text-transform: uppercase; letter-spacing: 1px; }}.sla-box {{ background: {COLOR_SUCCESS if sla >= 90 else COLOR_ACCENT}; color: white; }}.sla-box .kpi-val {{ color: white; }}.sla-box .kpi-label {{ color: rgba(255,255,255,0.9); }}table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}th {{ text-align: left; border-bottom: 2px solid #eee; padding: 8px 5px; color: #888; font-weight: 600; }}td {{ border-bottom: 1px solid #eee; padding: 8px 5px; }}img {{ max-width: 100%; height: auto; display: block; margin: 0 auto; }}h3 {{ color: {COLOR_SIDEBAR}; font-size: 16px; margin-bottom: 15px; border-bottom: 2px solid {COLOR_ACCENT}; display: inline-block; padding-bottom: 5px; }}.footer {{ text-align: center; padding: 20px; color: #999; font-size: 12px; }}</style></head><body><div class="header"><h1>FOTUS Analytics</h1><p>{titulo}</p><p style="font-size: 12px">{datetime.now().strftime('%d/%m/%Y %H:%M')}</p></div><div class="container"><div class="card"><div class="kpi-grid"><div class="kpi-box"><div class="kpi-val">{total}</div><div class="kpi-label">Volume Total</div></div><div class="kpi-box sla-box"><div class="kpi-val">{sla:.1f}%</div><div class="kpi-label">SLA Global</div></div><div class="kpi-box"><div class="kpi-val" style="color:{COLOR_SUCCESS}">{no_prazo}</div><div class="kpi-label">No Prazo</div></div><div class="kpi-box"><div class="kpi-val" style="color:{COLOR_ERROR}">{atraso}</div><div class="kpi-label">Em Atraso</div></div></div></div><div class="card"><img src="data:image/png;base64,{img_chart1}" alt="Gráfico Status"></div>{extra_charts_html}<div class="card"><h3>🏆 Top 5 - Maior Volume de Cargas</h3><table><thead><tr><th>Nome</th><th style="text-align:right">Vol (Part %)</th></tr></thead><tbody>{rows_transp}</tbody></table><br><img src="data:image/png;base64,{img_chart2}" alt="Gráfico Destaques"></div><div class="card"><h3>📍 Top 5 Estados de DESTINO</h3><table><thead><tr><th>Estado</th><th style="text-align:right">Vol (Part %)</th></tr></thead><tbody>{rows_uf}</tbody></table><br><img src="data:image/png;base64,{img_chart_uf}" alt="Gráfico UF"></div></div><div class="footer">Gerado automaticamente por FOTUS Analytics v35.1</div></body></html>"""
        try:
            with open(file_path, "w", encoding="utf-8") as f: f.write(html_content)
            messagebox.showinfo("Sucesso", "Relatório Mobile com Gráficos gerado!")
        except Exception as e: messagebox.showerror("Erro", str(e))

    # --- HTML GENERATORS (RESTAURADOS) ---
    def montar_email_transportadora(self, titulo, paragrafos, tabela_html,
                                    filial, area):
        """Monta o corpo de um e-mail para transportadora no molde da casa.

        paragrafos ja vem com o HTML que cada disparo precisa (negrito, link
        do EDI). Nada e escapado aqui de proposito: o texto e montado pelo
        proprio app, nunca digitado por quem recebe.
        """
        corpo = "\n                    ".join(f"<p>{p}</p>" for p in paragrafos)
        # O format-detection desliga o "achismo de telefone" do Outlook e do
        # iOS, que pinta de azul e vira link qualquer sequencia comprida de
        # digitos: o token do SSW, o CNPJ, o numero da NF e o do CT-e viravam
        # links de ligacao, e o transportador copiava o valor errado.
        return f"""
        <html><head>
        <meta name="format-detection" content="telephone=no,date=no,address=no">
        <style>{ESTILO_EMAIL}</style></head>
        <body>
            <div class="container">
                <div class="header">
                    <img src="cid:{CID_LOGO_EMAIL}" alt="FOTUS Distribuidora Solar" height="45">
                </div>
                <div class="content">
                    <h2>{titulo}</h2>
                    {corpo}
                    {tabela_html}
                </div>
                <div class="footer">
                    <b>Logística FOTUS - {filial}</b><br>
                    {area}
                </div>
            </div>
        </body></html>
        """

    def anexar_logo(self, mail):
        """Embute a logo do cabecalho na mensagem.

        Estava copiado em quatro pontos de disparo e faltava no preventivo,
        que por isso saia sem cabecalho nenhum.
        """
        caminho = resource_path(ARQUIVO_LOGO_EMAIL)
        if not os.path.exists(caminho):
            self.log("⚠️ Logo do e-mail não encontrada; o cabeçalho sai sem imagem.")
            return False
        anexo = mail.Attachments.Add(caminho)
        anexo.PropertyAccessor.SetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x3712001F", CID_LOGO_EMAIL)
        return True

    def gerar_html_cobranca(self, transportadora, df_pendencias):
        df_sorted = df_pendencias.sort_values(by='Dias em Atraso', ascending=False).copy()
        if 'Prev. entrega' in df_sorted.columns:
            dt_prev = parse_datas(df_sorted['Prev. entrega'])
            df_sorted['Prev. entrega'] = dt_prev.dt.strftime('%d/%m/%Y').fillna('')
            
        sigla = self.filial_atual.split(" - ")[0]
        df_sorted['Remetente'] = f"FOTUS {sigla}"
        
        colunas_exibir = ['Remetente', 'NF', 'CTRC', 'Destino', 'Prev. entrega', 'Situação', 'Dias em Atraso']
        colunas = [c for c in colunas_exibir if c in df_sorted.columns]
        
        dias_max = df_sorted['Dias em Atraso'].max() if not df_sorted.empty else 0
        tabela_html = df_sorted[colunas].to_html(index=False)

        return self.montar_email_transportadora(
            "Pendência de Entrega",
            [
                f"Olá, equipe <b>{transportadora}</b>,",
                "Identificamos que as entregas abaixo constam com status "
                "<b style=\"color:red;\">FORA DO PRAZO</b> em nosso sistema, "
                f"algumas com atrasos críticos (acima de <b>{dias_max} dias</b>).",
                "Essa situação está impactando diretamente os nossos indicadores "
                "de nível de serviço (SLA) e a avaliação de performance da "
                f"<b>{transportadora}</b> conosco.",
                "Precisamos de um status real e uma previsão de entrega imediata "
                "para as seguintes notas por gentileza:",
            ],
            tabela_html, self.filial_atual, AREA_COBRANCA)

    def gerar_html_preventivo(self, transportadora, df_prev):
        df_sorted = df_prev.copy()
        if 'Prev. entrega' in df_sorted.columns:
            df_sorted['_Prev_dt'] = parse_datas(df_sorted['Prev. entrega'])
            df_sorted = df_sorted.sort_values(by='_Prev_dt', ascending=True)
            df_sorted['Prev. entrega'] = df_sorted['_Prev_dt'].dt.strftime('%d/%m/%Y').fillna('')
            
        sigla = self.filial_atual.split(" - ")[0]
        df_sorted['Remetente'] = f"FOTUS {sigla}"

        colunas = [c for c in ('Remetente', 'NF', 'Destino', 'Prev. entrega')
                   if c in df_sorted.columns]
        tabela_html = df_sorted[colunas].to_html(index=False)

        return self.montar_email_transportadora(
            "Acompanhamento Preventivo de Entrega",
            [
                f"Olá, equipe <b>{transportadora}</b>,",
                "Gostaríamos de confirmar a previsão de entrega para as notas "
                "abaixo, que têm prazo de entrega "
                "<b>vencendo nos próximos dias</b>.",
                "Está tudo certo para a entrega no prazo? Há alguma pendência?",
            ],
            tabela_html, self.filial_atual, AREA_PREVENTIVO)

    def gerar_html_auditoria(self, df_erros):
        df_copy = df_erros.copy()
        sigla = self.filial_atual.split(" - ")[0]
        df_copy['Remetente'] = f"FOTUS {sigla}"
        
        colunas_auditoria = ['Remetente', 'Transportadora', 'NF', 'Divergencias']
        colunas_existentes = [c for c in colunas_auditoria if c in df_copy.columns]
        
        html = f"""
        <html><head><style>body{{font-family:Arial,sans-serif;color:#333;}}h3{{color:{COLOR_SIDEBAR};}}table{{border-collapse:collapse;width:100%;}}th{{background-color:{COLOR_SIDEBAR};color:white;padding:4px 8px;font-size:11px;text-align:left;}}td{{border:1px solid #ddd;padding:4px 8px;font-size:11px;}}tr:nth-child(even){{background-color:#f2f2f2;}}</style></head>
        <body>
            <h3>⚠️ Relatório de Divergências (Em Trânsito) - {self.filial_atual}</h3>
            <p>O sistema de monitoramento identificou <b>{len(df_erros)} pendências</b> em cargas ativas que impedem as análises e rastreamentos corretos pelos clientes e time interno.</p>
            <p>Por favor, realizem as correções (Importação de XML, ajuste de ocorrência, data de emissão, etc) o mais breve possível.</p>
            <br>{df_copy[colunas_existentes].to_html(index=False)}<br>
            <p style="color:gray;font-size:11px;">RPA – Auditoria de Controle e Tracking Fotus</p>
        </body></html>
        """
        return html

    # --- FUNÇÕES DE DISPARO ---
    def acao_disparar(self):
        if self.df_atual is None: return
        self.log(">>> Iniciando Disparo em Lote...")
        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos e histórico sincronizados em tempo real via Supabase.")
        df = self.df_atual
        if 'Dias em Atraso' not in df.columns: df['Dias em Atraso'] = 0
        cond1 = df['Situação'].astype(str).str.contains("Fora do prazo", case=False, na=False)
        cond2 = df['Situação'].astype(str).str.contains("Trânsito", case=False, na=False)
        pendentes = df[cond1 & cond2]
        # Escolher quem recebe, e de quebra a confirmacao que faltava: este
        # era o unico disparo em lote que saia direto do clique.
        escolhidas = self.escolher_transportadoras(
            "Cobrança de atraso: quem vai ser cobrado",
            self._pares_para_escolha(pendentes, "Transportadora"))
        if not escolhidas:
            self.log("⏹️ Disparo cancelado.")
            return
        count = 0
        email_cc = self.copia_da_cobranca()
        force = self.var_force_send.get()

        for t in escolhidas:
            if not force and self.verificar_envio_hoje(t):
                self.log(f"⏹️ Pulei {t} (Já enviado hoje).")
                continue
            email_to = self.emails_da_transportadora(t)
            if email_to:
                df_t = pendentes[pendentes['Transportadora'] == t]
                corpo = self.gerar_html_cobranca(t, df_t)
                try:
                    outlook = win32.Dispatch('Outlook.Application')
                    mail = outlook.CreateItem(0)
                    self._adicionar_destinatarios(mail, email_to, 1)
                    self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                    mail.Subject = f"Pendência de Entrega - {t} ({self.filial_atual}) - {datetime.now().strftime('%d/%m/%Y')}"
                    self.anexar_logo(mail)
                    mail.HTMLBody = corpo
                    mail.Send()
                    self.registrar_historico(
                        t, len(df_t),
                        destinatarios=self._texto_destinatarios(email_to, email_cc))
                    self.log(f"✅ Enviado: {t} ({len(df_t)} notas)")
                    count += 1
                    self.update()
                    time.sleep(5)
                except Exception as e:
                    self.log(f"❌ Erro ao enviar para {t}: {e}")
            else:
                self.log(f"⚠️ Pulei {t}: Sem e-mail cadastrado.")
        self.log(f"--- FIM: {count} enviados. ---")
        messagebox.showinfo("Disparo Concluído", f"{count} e-mails enviados.")

    def acao_disparar_individual(self):
        target = self.opt_transp_individual.get()
        if not target or target == "Carregue a planilha...": return
        self.log(f">>> Disparo Individual: {target}")
        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")
        df = self.df_atual
        cond1 = df['Situação'].astype(str).str.contains("Fora do prazo", case=False, na=False)
        cond2 = df['Situação'].astype(str).str.contains("Trânsito", case=False, na=False)
        df_target = df[cond1 & cond2 & (df['Transportadora'] == target)]
        if df_target.empty:
            self.log(f"⚠️ Sem pendências para {target}.")
            return
        
        email_to = self.emails_da_transportadora(target)
        if not email_to:
            self.log(f"⚠️ Sem e-mail para {target}.")
            return

        # O e-mail sai direto, sem passar pelo rascunho do Outlook. Antes a
        # janela aberta era a confirmacao; sem ela, um clique errado no menu
        # manda cobranca para a transportadora e nao ha como voltar atras.
        if not messagebox.askyesno(
                "Confirmar disparo individual",
                f"Enviar a cobrança de {len(df_target)} nota(s) para {target}?\n\n"
                f"O e-mail é enviado na hora, sem abrir rascunho."):
            return

        corpo = self.gerar_html_cobranca(target, df_target)
        try:
            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)
            self._adicionar_destinatarios(mail, email_to, 1)
            email_cc = self.copia_da_cobranca()
            self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
            mail.Subject = f"Pendência de Entrega - {target} ({self.filial_atual}) - {datetime.now().strftime('%d/%m/%Y')}"
            self.anexar_logo(mail)
            mail.HTMLBody = corpo
            mail.Send()
            self.registrar_historico(
                target, len(df_target),
                destinatarios=self._texto_destinatarios(email_to, email_cc))
            self.log(f"✅ Enviado para {target}!")
            messagebox.showinfo("Sucesso", f"Enviado para {target}")
        except Exception as e:
            self.log(f"❌ Erro: {e}")

    # --- TELA 1: PAINEL ---
    def cartao(self, master, numero, titulo, descricao=None):
        """Cartao branco com borda, numerado. Devolve o corpo para preencher.

        Substitui os blocos de fundo colorido que cada tela inventava
        (#F0F8FF, #FDF2E9, #F4F6F7...). A cor volta a significar acao: azul
        para o passo principal, verde so para o disparo, vermelho so para o
        que destroi.
        """
        cartao = ctk.CTkFrame(master, fg_color=COLOR_CARD, corner_radius=12,
                              border_width=1, border_color=COLOR_BORDA)
        cartao.pack(fill="x", pady=(0, 10))

        topo = ctk.CTkFrame(cartao, fg_color="transparent")
        topo.pack(fill="x", padx=20, pady=(14, 0))

        if numero:
            ctk.CTkLabel(topo, text=str(numero), width=26, height=26,
                         corner_radius=13, fg_color=COLOR_SIDEBAR,
                         text_color="#FFFFFF",
                         font=("Segoe UI Semibold", 12)).pack(side="left", padx=(0, 10))

        rotulos = ctk.CTkFrame(topo, fg_color="transparent")
        rotulos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(rotulos, text=titulo, font=FONTE_SECAO,
                     text_color=COLOR_TEXTO, anchor="w").pack(fill="x")
        if descricao:
            ctk.CTkLabel(rotulos, text=descricao, font=FONTE_APOIO,
                         text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")

        corpo = ctk.CTkFrame(cartao, fg_color="transparent")
        corpo.pack(fill="x", padx=20, pady=(10, 14))
        return corpo

    def aviso_vazio(self, master, titulo, dica=None):
        """Estado vazio: diz o que falta e o que fazer, em vez de so "Sem dados"."""
        quadro = ctk.CTkFrame(master, fg_color="transparent")
        quadro.pack(fill="both", expand=True)
        caixa = ctk.CTkFrame(quadro, fg_color=COLOR_CARD, corner_radius=12,
                             border_width=1, border_color=COLOR_BORDA)
        caixa.place(relx=0.5, rely=0.4, anchor="center")
        ctk.CTkLabel(caixa, text=titulo, font=FONTE_SECAO,
                     text_color=COLOR_TEXTO).pack(padx=46, pady=(26, 2))
        ctk.CTkLabel(caixa, text=dica or "", font=FONTE_APOIO,
                     text_color=COLOR_TEXTO_SUAVE).pack(padx=46, pady=(0, 26))
        return quadro

    def barra(self, master):
        """Faixa branca de filtros e acoes no topo da tela. O caller posiciona."""
        return ctk.CTkFrame(master, fg_color=COLOR_CARD, corner_radius=12,
                            border_width=1, border_color=COLOR_BORDA)

    def botao_secundario(self, master, texto, comando, largura=100, cor=None):
        """Acao de apoio: contorno, nunca preenchida.

        Exportar, imprimir e abrir detalhe disputavam atencao com o disparo
        quando todos eram botoes solidos de cores diferentes.
        """
        cor = cor or COLOR_SIDEBAR
        return ctk.CTkButton(master, text=texto, font=FONTE_CORPO, height=34,
                             width=largura, fg_color="transparent",
                             border_width=1, border_color=COLOR_BORDA,
                             text_color=cor, hover_color=COLOR_SUPERFICIE,
                             command=comando)

    # As tabelas sao feitas com widgets simples do tkinter, nao com CTkLabel.
    # Motivo: um CTkLabel e, por dentro, tres widgets (moldura + tela de
    # desenho + rotulo). Numa tabela de 80 linhas x 7 colunas isso vira quase
    # dois mil widgets, que o Windows leva segundos para criar e mais ainda
    # para destruir - e era isso que travava a troca de tela. Um tk.Label e um
    # widget so. A aparencia nao muda: o tema esta fixo em claro, as cores sao
    # hexadecimais fixas e as fontes sao tuplas comuns, entao nao ha nada do
    # CustomTkinter em jogo numa celula de texto sobre fundo chapado.
    ALTURA_CELULA = 28  # altura padrao de um CTkLabel, antes da ampliacao

    def px(self, valor):
        """Converte uma medida de projeto para pixels da tela atual.

        Os widgets do CustomTkinter ja multiplicam padx, pady e altura pela
        ampliacao do Windows (125%, 150%...) sozinhos. Os widgets simples do
        tkinter nao multiplicam nada, entao as tabelas fariam a conta na mao -
        sem isso elas encolheriam em telas ampliadas.
        """
        if getattr(self, "_escala", None) is None:
            try:
                self._escala = ctk.ScalingTracker.get_widget_scaling(self)
            except Exception:
                self._escala = 1.0
        return round(valor * self._escala)

    def _linha_grade(self, master, colunas, fundo, respiro):
        linha = tk.Frame(master, bg=fundo)
        linha.pack(fill="x")
        # A altura vem da grade, nao do rotulo: assim a linha fica do mesmo
        # tamanho de sempre, mesmo com um texto curto dentro. O piso cobre a
        # celula mais o respiro de cima e de baixo, que e como o Tk conta.
        linha.grid_rowconfigure(
            0, minsize=self.px(self.ALTURA_CELULA) + 2 * self.px(respiro))
        for i, (_titulo, peso, _ancora) in enumerate(colunas):
            linha.grid_columnconfigure(i, weight=peso, uniform="grade")
        return linha

    def _fio(self, master):
        """O fio fino que separa duas linhas da tabela."""
        tk.Frame(master, height=1, bg=COLOR_BORDA).pack(fill="x")

    def cabecalho_tabela(self, master, colunas):
        """colunas = [(titulo, peso, ancora), ...]. Mesma grade das linhas."""
        linha = self._linha_grade(master, colunas, COLOR_SUPERFICIE, 9)
        for i, (titulo, _peso, ancora) in enumerate(colunas):
            tk.Label(linha, text=titulo, font=FONTE_ROTULO, bg=COLOR_SUPERFICIE,
                     fg=COLOR_TEXTO_SUAVE, anchor=ancora).grid(
                row=0, column=i, sticky="ew", padx=self.px(14), pady=self.px(9))
        self._fio(master)
        return linha

    def linha_tabela(self, master, colunas, valores, cores=None, destaque=(),
                     quebra=None, widgets=None):
        """Linha de tabela separada por um fio, em vez de blocos coloridos.

        `widgets` troca o texto de uma coluna por um controle: {indice: fabrica},
        onde a fabrica recebe a linha e devolve o widget ja criado. E assim que
        a tabela de comprovantes ganha a caixa de marcacao do SSW sem precisar
        de um segundo montador de tabela.
        """
        linha = self._linha_grade(master, colunas, COLOR_CARD, 8)
        for i, (_titulo, _peso, ancora) in enumerate(colunas):
            fabrica = (widgets or {}).get(i)
            if fabrica is not None:
                # A ancora de uma celula de TEXTO e a do Label, e ali "center"
                # vale. Aqui ela vira sticky do grid, que so entende n/e/s/w -
                # "center" derrubava a tela inteira com TclError. No grid,
                # centralizar e nao grudar em lado nenhum.
                fabrica(linha).grid(
                    row=0, column=i,
                    sticky="" if ancora == "center" else ancora,
                    padx=self.px(14), pady=self.px(4))
                continue
            tk.Label(linha, text=str(valores[i]), anchor=ancora,
                     font=FONTE_ROTULO if i in destaque else FONTE_CORPO,
                     bg=COLOR_CARD, fg=(cores or {}).get(i, COLOR_TEXTO),
                     wraplength=self.px(quebra) if quebra else 0).grid(
                row=0, column=i, sticky="ew", padx=self.px(14), pady=self.px(8))
        self._fio(master)
        return linha

    def moldura_tabela(self, master):
        """Cartao branco que embrulha uma tabela, para o fio nao ficar solto."""
        quadro = ctk.CTkFrame(master, fg_color=COLOR_CARD, corner_radius=12,
                              border_width=1, border_color=COLOR_BORDA)
        quadro.pack(fill="x", pady=(0, 10))
        return quadro

    def estilo_eixo(self, ax, titulo="", n_barras=None):
        """Mesma pele em todos os graficos: sem moldura, grade discreta."""
        if titulo:
            ax.set_title(titulo, fontsize=10, fontweight="bold",
                         color=COLOR_TEXTO, pad=12)
        for lado in ("top", "right"):
            ax.spines[lado].set_visible(False)
        for lado in ("left", "bottom"):
            ax.spines[lado].set_color(COLOR_BORDA)
        ax.tick_params(colors=COLOR_TEXTO_SUAVE, labelsize=8, length=0)
        ax.grid(axis="y", color=COLOR_BORDA, linewidth=0.8)
        ax.set_axisbelow(True)
        # Com uma ou duas categorias o matplotlib estica a barra ate ela virar
        # um bloco de cor atravessando o grafico. Limitar o eixo devolve a
        # proporcao de sempre.
        if n_barras and n_barras < 4:
            ax.set_xlim(-0.8, n_barras - 0.2)
        return ax

    def cartao_grafico(self, master):
        """Cartao branco de grafico, com a mesma borda dos demais cartoes."""
        return ctk.CTkFrame(master, fg_color=COLOR_CARD, corner_radius=12,
                            border_width=1, border_color=COLOR_BORDA)

    def show_painel(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Painel de Controle e Disparo")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(1, weight=0)

        passos = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        passos.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        # --- 1. planilha ---
        c1 = self.cartao(passos, 1, "Importar a planilha de tracking",
                         "A filial é identificada pelo CNPJ que estiver no arquivo.")
        linha1 = ctk.CTkFrame(c1, fg_color="transparent")
        linha1.pack(fill="x")
        self.btn_upload = ctk.CTkButton(
            linha1, text="📂  Escolher arquivo...", font=FONTE_CORPO,
            height=38, width=200, fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
            command=self.acao_upload)
        self.btn_upload.pack(side="left")
        self.lbl_arquivo = ctk.CTkLabel(linha1, text="Nenhuma planilha carregada.",
                                        font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                                        anchor="w")
        self.lbl_arquivo.pack(side="left", padx=14)

        # --- 2. destinatarios ---
        c2 = self.cartao(passos, 2, "Conferir quem recebe a cópia",
                         "O time da filial entra em cópia sempre, direto do "
                         "cadastro. O que for digitado aqui é somado.")
        grade = ctk.CTkFrame(c2, fg_color="transparent")
        grade.pack(fill="x")
        grade.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(grade, text="Filial", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
            row=0, column=0, sticky="w", pady=(0, 4))
        ctk.CTkLabel(grade, text="E-mails em cópia", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
            row=0, column=1, sticky="w", padx=(12, 0), pady=(0, 4))

        # O menu nao tinha acao nenhuma: trocar a filial aqui nao mudava a
        # copia nem o disparo, e dava a entender que mudava.
        self.opt_filial_painel = ctk.CTkOptionMenu(
            grade, values=list(self.config_times.keys()), width=120, height=34,
            font=FONTE_CORPO, fg_color=COLOR_SIDEBAR, button_color=COLOR_BTN_HOVER,
            command=self._mostrar_time_da_filial)
        self.opt_filial_painel.grid(row=1, column=0, sticky="w")
        self.entry_cc = ctk.CTkEntry(
            grade, placeholder_text="nome@fotus.com.br; outro@fotus.com.br",
            height=34, font=FONTE_CORPO, border_color=COLOR_BORDA)
        self.entry_cc.grid(row=1, column=1, sticky="ew", padx=(12, 0))

        # --- 3. disparo ---
        c3 = self.cartao(passos, 3, "Disparar as cobranças",
                         "Só entram transportadoras em trânsito e fora do prazo.")
        self.btn_disparar = ctk.CTkButton(
            c3, text="🚀  Disparar todas as pendências",
            font=("Segoe UI Semibold", 14), height=44,
            fg_color=COLOR_SUCCESS, hover_color="#1E8449",
            state="disabled", command=self.acao_disparar)
        self.btn_disparar.pack(fill="x")
        self.sw_force = ctk.CTkSwitch(
            c3, text="Forçar envio (ignorar quem já recebeu hoje)",
            variable=self.var_force_send, onvalue=True, offvalue=False,
            font=FONTE_APOIO, progress_color=COLOR_ACCENT)
        self.sw_force.pack(anchor="w", pady=(12, 0))

        ctk.CTkFrame(c3, height=1, fg_color=COLOR_BORDA).pack(fill="x", pady=16)
        ctk.CTkLabel(c3, text="Ou envie para uma transportadora específica",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").pack(fill="x", pady=(0, 8))

        linha3 = ctk.CTkFrame(c3, fg_color="transparent")
        linha3.pack(fill="x")
        self.opt_transp_individual = ctk.CTkOptionMenu(
            linha3, values=["Carregue a planilha..."], width=300, height=36,
            font=FONTE_CORPO, fg_color="#44546F", button_color="#374661")
        self.opt_transp_individual.pack(side="left")
        self.btn_disparar_individual = ctk.CTkButton(
            linha3, text="Enviar", font=FONTE_CORPO, height=36, width=120,
            fg_color="transparent", border_width=1, border_color=COLOR_SIDEBAR,
            text_color=COLOR_SIDEBAR, hover_color="#E4EAF4",
            state="disabled", command=self.acao_disparar_individual)
        self.btn_disparar_individual.pack(side="left", padx=10)

        self.txt_log_operacoes = self.painel_log(self.main_frame, 1)

        # Persistencia
        if self.df_atual is not None:
            self.log(f"♻️ Dados de {self.filial_atual} restaurados da memória.")
            self.lbl_arquivo.configure(
                text=f"Planilha de {self.filial_atual} em memória.",
                text_color=COLOR_SUCCESS)
            self.btn_disparar.configure(state="normal")
            self.btn_disparar_individual.configure(state="normal")
            df = self.df_atual
            cond1 = df[COLUNA_SITUACAO].astype(str).str.contains("Fora do prazo", case=False, na=False)
            cond2 = df[COLUNA_SITUACAO].astype(str).str.contains("Trânsito", case=False, na=False)
            pendentes = df[cond1 & cond2]['Transportadora'].unique()
            self.opt_transp_individual.configure(values=sorted(list(pendentes)))
            sigla = self.filial_atual.split(" - ")[0]
            if sigla in self.config_times:
                self.opt_filial_painel.set(sigla)
                self.entry_cc.delete(0, "end")
                self.entry_cc.insert(0, self.config_times[sigla])

    # --- TELA 7: PREVENTIVO ---
    COLUNAS_PREVENTIVO = (("Transportadora", 2, "w"), ("NF", 1, "center"),
                          ("Destino", 2, "w"), ("Vence em", 1, "center"))

    def show_preventivo(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Gest\u00e3o Preventiva de Entregas")
        if self.df_atual is None:
            self.aviso_vazio(self.main_frame, "Nenhuma planilha carregada",
                             "Importe o tracking no Painel de Disparo para ver o que vence.")
            return

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(1, weight=1)

        filtro = self.barra(self.main_frame)
        filtro.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ctk.CTkLabel(filtro, text="Vencem em", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(18, 12), pady=14)
        self.seg_btn = ctk.CTkSegmentedButton(
            filtro, values=["Hoje (0 dias)", "1 Dia", "3 Dias", "5 Dias"],
            font=FONTE_CORPO, height=32, fg_color="#5B6B86",
            selected_color=COLOR_SIDEBAR, selected_hover_color=COLOR_BTN_HOVER,
            unselected_color="#5B6B86", unselected_hover_color="#4A5873",
            text_color="#FFFFFF", command=self.aplicar_filtro_preventivo)
        self.seg_btn.set("3 Dias")
        self.seg_btn.pack(side="left", pady=14)

        self.scroll_prev = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        self.scroll_prev.grid(row=1, column=0, sticky="nsew")

        acoes = self.barra(self.main_frame)
        acoes.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        self.btn_send_prev = ctk.CTkButton(
            acoes, text="Disparar todas", font=("Segoe UI Semibold", 14), height=40,
            width=240, fg_color=COLOR_SUCCESS, hover_color="#1E8449",
            state="disabled", command=self.acao_disparar_preventivo_geral)
        self.btn_send_prev.pack(side="left", padx=18, pady=14)

        self.btn_send_one_prev = self.botao_secundario(
            acoes, "Enviar s\u00f3 para esta", self.acao_disparar_preventivo_individual, 160)
        self.btn_send_one_prev.configure(state="disabled")
        self.btn_send_one_prev.pack(side="right", padx=(10, 18), pady=14)

        self.opt_transp_prev = ctk.CTkOptionMenu(
            acoes, values=["Filtrando..."], width=250, height=34, font=FONTE_CORPO,
            fg_color="#44546F", button_color="#374661")
        self.opt_transp_prev.pack(side="right", pady=14)

        self.aplicar_filtro_preventivo("3 Dias")

    def aplicar_filtro_preventivo(self, valor):
        dias_map = {"Hoje (0 dias)": 0, "1 Dia": 1, "3 Dias": 3, "5 Dias": 5}
        limite = dias_map.get(valor, 3)
        df = self.df_atual
        cond1 = df[COLUNA_SITUACAO].astype(str).str.contains("Tr\u00e2nsito", case=False, na=False)
        cond2 = df[COLUNA_SITUACAO].astype(str).str.contains("No prazo", case=False, na=False)
        cond3 = (df['Dias Restantes'] >= 0) & (df['Dias Restantes'] <= limite)
        self.df_preventivo = df[cond1 & cond2 & cond3].copy()

        if not self.df_preventivo.empty:
            transps = sorted(self.df_preventivo['Transportadora'].unique())
            self.opt_transp_prev.configure(values=transps)
            self.opt_transp_prev.set(transps[0])
            self.btn_send_one_prev.configure(state="normal")
        else:
            self.opt_transp_prev.configure(values=["Sem dados"])
            self.opt_transp_prev.set("Sem dados")
            self.btn_send_one_prev.configure(state="disabled")

        for w in self.scroll_prev.winfo_children():
            w.destroy()

        if self.df_preventivo.empty:
            self.aviso_vazio(self.scroll_prev, "Nada vencendo neste per\u00edodo",
                             "Aumente o prazo acima para olhar mais adiante.")
            self.btn_send_prev.configure(state="disabled", text="Nada a cobrar")
            return

        total_notas = len(self.df_preventivo)
        self.btn_send_prev.configure(
            state="normal", text=f"Disparar todas ({total_notas} notas)")

        quadro = self.moldura_tabela(self.scroll_prev)
        self.cabecalho_tabela(quadro, self.COLUNAS_PREVENTIVO)

        for _, r in self.df_preventivo.iterrows():
            nome = str(r['Transportadora'])
            nome = nome[:28] + ".." if len(nome) > 28 else nome
            hoje = r['Dias Restantes'] == 0
            vence = "Hoje" if hoje else f"{int(r['Dias Restantes'])} dias"
            self.linha_tabela(
                quadro, self.COLUNAS_PREVENTIVO,
                [nome, r['NF'], r['Destino'], vence],
                cores={3: COLOR_ERROR if hoje else COLOR_TEXTO_SUAVE},
                destaque=(3,))

    def acao_disparar_preventivo_geral(self):
        if self.df_preventivo is None or self.df_preventivo.empty: return
        self.sincronizar_contatos_e_historico()
        count = 0
        email_cc = self.tratar_emails(self.config_times.get(self.filial_atual.split(" - ")[0], ""))
        escolhidas = self.escolher_transportadoras(
            "Preventivo: quem vai receber",
            self._pares_para_escolha(self.df_preventivo, "Transportadora"))
        if not escolhidas:
            self.log("⏹️ Preventivo cancelado.")
            return

        for t in escolhidas:
            email_to = self.emails_da_transportadora(t)
            if email_to:
                df_t = self.df_preventivo[self.df_preventivo['Transportadora'] == t]
                try:
                    outlook = win32.Dispatch('Outlook.Application')
                    mail = outlook.CreateItem(0)
                    self._adicionar_destinatarios(mail, email_to, 1)
                    self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                    mail.Subject = f"Acompanhamento Preventivo - {t} ({self.filial_atual}) - {datetime.now().strftime('%d/%m/%Y')}"
                    self.anexar_logo(mail)
                    mail.HTMLBody = self.gerar_html_preventivo(t, df_t)
                    mail.Send()
                    self.registrar_historico(
                        t, len(df_t), tipo=contab.TIPO_PREVENTIVO,
                        destinatarios=self._texto_destinatarios(email_to, email_cc))
                    self.log(f"✅ Preventivo enviado: {t} ({len(df_t)} notas)")
                    count += 1
                    self.update()
                    time.sleep(5)
                # O "except: pass" que estava aqui engolia a falha inteira: o
                # e-mail nao saia e ninguem ficava sabendo, nem pelo log.
                except Exception as e:
                    self.log(f"❌ Erro ao enviar preventivo para {t}: {e}")
            else:
                self.log(f"⚠️ Pulei {t}: Sem e-mail cadastrado.")
        self.log(f"--- FIM do preventivo: {count} enviados. ---")
        messagebox.showinfo("Sucesso", f"{count} e-mails preventivos enviados!")

    def acao_disparar_preventivo_individual(self):
        target = self.opt_transp_prev.get()
        if not target or target == "Sem dados": return
        self.sincronizar_contatos_e_historico()
        df_t = self.df_preventivo[self.df_preventivo['Transportadora'] == target]
        if df_t.empty: return
        
        email_to = self.emails_da_transportadora(target)
        email_cc = self.tratar_emails(self.config_times.get(self.filial_atual.split(" - ")[0], ""))
        
        if not email_to:
            messagebox.showerror("Erro", "Sem e-mail cadastrado.")
            return

        # Mesma razao do disparo individual de atraso: sem o rascunho do
        # Outlook no caminho, a confirmacao aqui e a unica chance de parar.
        if not messagebox.askyesno(
                "Confirmar preventivo individual",
                f"Enviar o acompanhamento preventivo de {len(df_t)} nota(s) "
                f"para {target}?\n\nO e-mail é enviado na hora, sem abrir rascunho."):
            return

        try:
            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)
            self._adicionar_destinatarios(mail, email_to, 1)
            self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
            mail.Subject = f"Acompanhamento Preventivo - {target} ({self.filial_atual}) - {datetime.now().strftime('%d/%m/%Y')}"
            self.anexar_logo(mail)
            mail.HTMLBody = self.gerar_html_preventivo(target, df_t)
            mail.Send()
            self.registrar_historico(
                target, len(df_t), tipo=contab.TIPO_PREVENTIVO,
                destinatarios=self._texto_destinatarios(email_to, email_cc))
            self.log(f"✅ Preventivo enviado para {target} ({len(df_t)} notas).")
            messagebox.showinfo("Sucesso", f"Preventivo enviado para {target}!")
        except Exception as e: messagebox.showerror("Erro", str(e))

    # --- TELA 8: COMPARATIVO EM LOTE ---
    def show_comparativo(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Análise Comparativa de Filiais")
        
        topo = self.barra(self.main_frame)
        topo.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(topo, text="Todas as filiais com planilha salva",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE).pack(
            side="left", padx=18, pady=14)

        btn_frame = ctk.CTkFrame(topo, fg_color="transparent")
        btn_frame.pack(side="right", padx=18, pady=10)

        ctk.CTkButton(btn_frame, text="Importar v\u00e1rias planilhas", font=FONTE_CORPO,
                      height=34, width=190, fg_color=COLOR_SIDEBAR,
                      hover_color=COLOR_BTN_HOVER,
                      command=self.acao_importar_lote_comparativo).pack(side="left")

        all_dfs = []
        if self.supabase.is_configured():
            remotas = self.filiais_do_banco()
            self._atualizar_status_supabase()
            if remotas:
                for sigla, regs in remotas.items():
                    try:
                        # Filial vazia no remoto nao sobrescreve a planilha ja salva em disco.
                        if not regs:
                            continue
                        self.salvar_json(os.path.join(PASTA_DADOS, f"{sigla}.json"), regs)
                        df = pd.DataFrame(regs)
                        if df.empty:
                            continue
                        df['Filial_Origem'] = sigla
                        if 'Status_Padrao' not in df.columns:
                            df['Status_Padrao'] = df.apply(self.padronizar_status, axis=1)
                        all_dfs.append(df)
                    except: pass

        if not all_dfs:
            files = [f for f in os.listdir(PASTA_DADOS) if f.endswith('.json')]
            if not files:
                self.aviso_vazio(self.main_frame, "Nenhuma filial salva ainda",
                                 "Importe as planilhas das filiais para comparar.")
                return
            for f in files:
                try:
                    df = pd.read_json(os.path.join(PASTA_DADOS, f))
                    sigla = f.replace(".json", "")
                    df['Filial_Origem'] = sigla
                    if 'Status_Padrao' not in df.columns:
                        df['Status_Padrao'] = df.apply(self.padronizar_status, axis=1)
                    all_dfs.append(df)
                except: pass
            
        if not all_dfs: return
        df_comp = pd.concat(all_dfs)
        
        self.btn_export_xls = self.botao_secundario(
            btn_frame, "Exportar Excel",
            lambda: self.acao_exportar_excel(df_comp, "Comparativo"), 130)
        self.btn_export_xls.pack(side="left", padx=8)

        self.btn_export_mob = self.botao_secundario(
            btn_frame, "Relat\u00f3rio mobile",
            lambda: self.acao_gerar_relatorio_mobile(df_comp, "Relat\u00f3rio Comparativo"), 140)
        self.btn_export_mob.pack(side="left")

        grid = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        grid.pack(fill="both", expand=True)
        
        # 1. Volume
        vol_por_filial = df_comp['Filial_Origem'].value_counts()
        f1 = self.cartao_grafico(grid)
        f1.pack(fill="x", padx=10, pady=8)
        
        fig1 = Figure(figsize=(9, 3.8), dpi=90, facecolor=COLOR_CARD)
        ax1 = fig1.add_subplot(111)
        ax1.set_facecolor(COLOR_CARD)
        bars1 = ax1.bar(vol_por_filial.index, vol_por_filial.values, color=COLOR_SIDEBAR, width=0.5)
        self.estilo_eixo(ax1, "Volume total por CD", n_barras=len(vol_por_filial))
        
        total_vol = vol_por_filial.sum()
        for b in bars1: 
            h = b.get_height()
            pct = (h / total_vol * 100) if total_vol > 0 else 0
            ax1.text(b.get_x()+b.get_width()/2, h, f'{int(h)}\n({pct:.1f}%)', ha='center', va='bottom', fontsize=8)
        fig1.tight_layout()
        FigureCanvasTkAgg(fig1, master=f1).get_tk_widget().pack(fill="both", expand=True, padx=5, pady=5)
        
        # 2. SLA
        sla_data = []
        filiais = df_comp['Filial_Origem'].unique()
        for f in filiais:
            d = df_comp[df_comp['Filial_Origem'] == f]
            ent_ok = len(d[d['Status_Padrao'] == "Entregue - No Prazo"])
            ent_nok = len(d[d['Status_Padrao'] == "Entregue - Fora do Prazo"])
            total_ent = ent_ok + ent_nok
            sla = (ent_ok / total_ent * 100) if total_ent > 0 else 0
            sla_data.append((f, sla, total_ent))
        sla_data.sort(key=lambda x: x[1], reverse=True)
        
        f2 = self.cartao_grafico(grid)
        f2.pack(fill="x", padx=10, pady=8)
        fig2 = Figure(figsize=(9, 3.8), dpi=90, facecolor=COLOR_CARD)
        ax2 = fig2.add_subplot(111)
        ax2.set_facecolor(COLOR_CARD)
        bars2 = ax2.bar([x[0] for x in sla_data], [x[1] for x in sla_data], color=COLOR_SUCCESS, width=0.5)
        self.estilo_eixo(ax2, "Eficiência de entrega (SLA %) — só entregas finalizadas",
                         n_barras=len(sla_data))
        
        for i, b in enumerate(bars2): 
            vol = sla_data[i][2]
            ax2.text(b.get_x()+b.get_width()/2, b.get_height(), f'{b.get_height():.1f}%\n(N={int(vol)})', ha='center', va='bottom', fontsize=8)
        fig2.tight_layout()
        FigureCanvasTkAgg(fig2, master=f2).get_tk_widget().pack(fill="both", expand=True, padx=5, pady=5)

        # 3. Comparativo ENTREGA
        f3 = self.cartao_grafico(grid)
        f3.pack(fill="x", padx=10, pady=8)
        
        fig3 = Figure(figsize=(9, 4.6), dpi=90, facecolor=COLOR_CARD)
        ax3 = fig3.add_subplot(111)
        ax3.set_facecolor(COLOR_CARD)
        statuses_ent = ["Entregue - No Prazo", "Entregue - Fora do Prazo"]
        x = np.arange(len(filiais))
        width = 0.35
        
        for i, status in enumerate(statuses_ent):
            vals = []
            for f in filiais:
                v = len(df_comp[(df_comp['Filial_Origem'] == f) & (df_comp['Status_Padrao'] == status)])
                vals.append(v)
            
            offset = (i - 0.5) * width
            bars = ax3.bar(x + offset, vals, width, label=status, color=COLORS_STATUS.get(status, "gray"))
            
            for k, b in enumerate(bars):
                h = b.get_height()
                if h > 0: 
                    # Calcula % relativo ao total da FILIAL
                    total_filial = len(df_comp[df_comp['Filial_Origem'] == filiais[k]])
                    pct = (h/total_filial*100) if total_filial > 0 else 0
                    ax3.text(b.get_x()+b.get_width()/2, h, f'{int(h)}\n({pct:.1f}%)', ha='center', va='bottom', fontsize=7, fontweight='bold')

        ax3.set_xticks(x)
        ax3.set_xticklabels(filiais)
        ax3.legend(loc='upper center', bbox_to_anchor=(0.5, 1.18), ncol=2,
                   frameon=False, fontsize=9)
        self.estilo_eixo(ax3, "Entregas finalizadas, por filial")
        fig3.tight_layout()
        FigureCanvasTkAgg(fig3, master=f3).get_tk_widget().pack(fill="both", expand=True, padx=5, pady=5)

        # 4. Comparativo TRÂNSITO
        f4 = self.cartao_grafico(grid)
        f4.pack(fill="x", padx=10, pady=8)
        
        fig4 = Figure(figsize=(9, 4.6), dpi=90, facecolor=COLOR_CARD)
        ax4 = fig4.add_subplot(111)
        ax4.set_facecolor(COLOR_CARD)
        statuses_tra = ["Em Trânsito - No Prazo", "Em Trânsito - Fora do Prazo"]
        
        for i, status in enumerate(statuses_tra):
            vals = []
            for f in filiais:
                v = len(df_comp[(df_comp['Filial_Origem'] == f) & (df_comp['Status_Padrao'] == status)])
                vals.append(v)
            offset = (i - 0.5) * width
            bars = ax4.bar(x + offset, vals, width, label=status, color=COLORS_STATUS.get(status, "gray"))
            for k, b in enumerate(bars):
                h = b.get_height()
                if h > 0: 
                    total_filial = len(df_comp[df_comp['Filial_Origem'] == filiais[k]])
                    pct = (h/total_filial*100) if total_filial > 0 else 0
                    ax4.text(b.get_x()+b.get_width()/2, h, f'{int(h)}\n({pct:.1f}%)', ha='center', va='bottom', fontsize=7, fontweight='bold')

        ax4.set_xticks(x)
        ax4.set_xticklabels(filiais)
        ax4.legend(loc='upper center', bbox_to_anchor=(0.5, 1.18), ncol=2,
                   frameon=False, fontsize=9)
        self.estilo_eixo(ax4, "Status em trânsito, por filial")
        fig4.tight_layout()
        FigureCanvasTkAgg(fig4, master=f4).get_tk_widget().pack(fill="both", expand=True, padx=5, pady=5)

    def acao_importar_lote_comparativo(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx *.xls")])
        if not files: return
        sucesso = 0
        for f in files:
            try:
                df = pd.read_excel(f)
                df.columns = [c.strip() for c in df.columns]
                
                processar_datas_tracking(df, usar_data_filtro_existente=False)

                if 'Destino' in df.columns: 
                    df['UF'] = df['Destino'].apply(self.extrair_uf_segura)
                else: 
                    df['UF'] = "N/A"

                filial_detectada = "Geral"
                if 'Remetente' in df.columns:
                    amostra = df['Remetente'].dropna().astype(str).unique()
                    encontrou = False
                    for r in amostra:
                        r_limpo = self.limpar_cnpj(r)
                        for cnpj_key, nome_filial in MAPA_FILIAIS.items():
                            if cnpj_key in r_limpo:
                                filial_detectada = nome_filial
                                encontrou = True
                                break
                        if encontrou:
                            break
                
                df['Status_Padrao'] = df.apply(self.padronizar_status, axis=1)
                self._salvar_filial_cache_e_supabase(filial_detectada, df)
                sucesso += 1
            except: pass
        
        if hasattr(self, "opt_filial"):
            self.opt_filial.configure(values=["Nenhuma"] + self.listar_filiais_salvas())
        messagebox.showinfo("Importação em Lote", f"{sucesso} arquivos processados com sucesso!")
        self.show_comparativo() # Atualiza a tela

    # --- DEMAIS TELAS ---
    def show_dashboard(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text=f"Dashboard - {self.filial_atual}")

        if self.df_dash is None:
            self.aviso_vazio(self.main_frame, "Sem dados para exibir",
                             "Importe o tracking no Painel de Disparo.")
            return

        topo = self.barra(self.main_frame)
        topo.pack(fill="x", pady=(0, 12))

        self.seg_view = ctk.CTkSegmentedButton(
            topo, values=["Vis\u00e3o Individual", "Vis\u00e3o Comparativa"],
            font=FONTE_CORPO, height=32, fg_color="#5B6B86",
            selected_color=COLOR_SIDEBAR, selected_hover_color=COLOR_BTN_HOVER,
            unselected_color="#5B6B86", unselected_hover_color="#4A5873",
            text_color="#FFFFFF", command=self.toggle_dashboard_view)
        self.seg_view.set(self.var_dash_view.get())
        self.seg_view.pack(side="left", padx=18, pady=12)

        self.botao_secundario(
            topo, "Relat\u00f3rio mobile",
            lambda: self.acao_gerar_relatorio_mobile(
                self.df_dash, f"Relat\u00f3rio {self.filial_atual}"), 140).pack(
            side="right", padx=(8, 18), pady=12)
        self.botao_secundario(
            topo, "Exportar Excel",
            lambda: self.acao_exportar_excel(
                self.df_dash, f"Dash_{self.filial_atual}"), 130).pack(
            side="right", pady=12)

        if self.var_dash_view.get() == "Vis\u00e3o Comparativa":
            self.show_dashboard_comparativo()
        else:
            self.show_dashboard_individual()

    def toggle_dashboard_view(self, value):
        self.var_dash_view.set(value)
        self.show_dashboard()

    def show_dashboard_comparativo(self):
        # Lógica duplicada propositalmente para manter a função isolada se necessário, 
        # mas na prática chama a mesma lógica da tela 8, porém renderizada dentro do Dashboard tab
        # Para simplificar, vou redirecionar para a tela 8 que já é completa
        self.show_comparativo()

    def show_dashboard_individual(self):
        if self.df_dash is None:
            self.aviso_vazio(self.main_frame, "Sem dados para exibir",
                             "Importe o tracking no Painel de Disparo.")
            return
        df = self.df_dash
        total = len(df)

        filtro = self.barra(self.main_frame)
        filtro.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(filtro, text="Per\u00edodo", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(18, 12), pady=12)
        self.dt_ini = ctk.CTkEntry(filtro, width=110, height=32, font=FONTE_CORPO,
                                   border_color=COLOR_BORDA, placeholder_text="dd/mm/aaaa")
        self.dt_ini.pack(side="left", padx=(0, 6), pady=12)
        ctk.CTkLabel(filtro, text="at\u00e9", font=FONTE_APOIO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=4)
        self.dt_fim = ctk.CTkEntry(filtro, width=110, height=32, font=FONTE_CORPO,
                                   border_color=COLOR_BORDA, placeholder_text="dd/mm/aaaa")
        self.dt_fim.pack(side="left", padx=(6, 12), pady=12)
        ctk.CTkButton(filtro, text="Filtrar", font=FONTE_CORPO, width=90, height=32,
                      fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
                      command=self.aplicar_filtro).pack(side="left", pady=12)
        self.botao_secundario(filtro, "Limpar", self.limpar_filtro, 90).pack(
            side="left", padx=10, pady=12)

        atraso = len(df[df['Situação'].astype(str).str.contains("Fora do prazo", case=False, na=False)])
        no_prazo = total - atraso
        sla = (no_prazo/total*100) if total > 0 else 0
        
        kpi_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        kpi_frame.pack(fill="x", pady=(0, 14))
        self.create_kpi_card(kpi_frame, "Volumes", str(total), COLOR_SIDEBAR).pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.create_kpi_card(kpi_frame, "No Prazo", str(no_prazo), COLOR_SUCCESS).pack(side="left", fill="x", expand=True, padx=6)
        self.create_kpi_card(kpi_frame, "Atraso", str(atraso), COLOR_ERROR).pack(side="left", fill="x", expand=True, padx=6)
        self.create_kpi_card(kpi_frame, "SLA", f"{sla:.1f}%", COLOR_ACCENT).pack(side="left", fill="x", expand=True, padx=(6, 0))

        grid = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        grid.pack(fill="both", expand=True)
        grid.grid_columnconfigure(0, weight=1, uniform="dash_col")
        grid.grid_columnconfigure(1, weight=1, uniform="dash_col")
        grid.grid_rowconfigure(0, weight=1, uniform="dash_row")
        grid.grid_rowconfigure(1, weight=1, uniform="dash_row")

        s = df['Status_Padrao']
        v_ent_ok = len(df[s == "Entregue - No Prazo"])
        v_ent_nok = len(df[s == "Entregue - Fora do Prazo"])
        v_tra_ok = len(df[s == "Em Trânsito - No Prazo"])
        v_tra_nok = len(df[s == "Em Trânsito - Fora do Prazo"])
        
        self.criar_grafico_barras(grid, 
                                  ['Entregue\n- No Prazo', 'Entregue\n- Fora do Prazo', 'Em Trânsito\n- No Prazo', 'Em Trânsito\n- Fora do Prazo'], 
                                  [v_ent_ok, v_ent_nok, v_tra_ok, v_tra_nok], "Status Geral", 
                                  [COLORS_STATUS["Entregue - No Prazo"], COLORS_STATUS["Entregue - Fora do Prazo"], COLORS_STATUS["Em Trânsito - No Prazo"], COLORS_STATUS["Em Trânsito - Fora do Prazo"]], 0, 0)

        top5_t = df['Transportadora'].value_counts().head(5)
        self.criar_grafico_barras(grid, self.rotulos_curtos(top5_t.index),
                                  top5_t.values, "Top 5 Transportadoras (Vol)",
                                  COLOR_SIDEBAR, 0, 1)

        if 'UF' in df.columns:
            top_uf = df['UF'].value_counts().head(5)
            self.criar_grafico_barras(grid, top_uf.index.tolist(), top_uf.values, "Top 5 UF (Vol)", COLOR_ACCENT, 1, 0)
        else: 
            self.criar_placeholder_grafico(grid, "Sem UF", 1, 0)

        if 'UF' in df.columns:
            stats = []
            for uf in df['UF'].unique():
                d = df[df['UF'] == uf]
                tt = len(d)
                if tt > 5:
                    at = len(d[d['Situação'].astype(str).str.contains("Fora do prazo", case=False, na=False)])
                    sl = ((tt-at)/tt)*100
                    stats.append((uf, sl))
            stats.sort(key=lambda x:x[1], reverse=True)
            top = stats[:5]
            if top: 
                self.criar_grafico_barras(grid, [x[0] for x in top], [x[1] for x in top], "Top 5 UF (Melhor SLA)", "#27AE60", 1, 1, is_sla=True)
            else: 
                self.criar_placeholder_grafico(grid, "Insuficiente", 1, 1)
        else: 
            self.criar_placeholder_grafico(grid, "Sem UF", 1, 1)

    def create_kpi_card(self, p, t, v, c):
        """Numero grande, rotulo discreto e um fio colorido no topo.

        A cor passa a ser um acento, nao o fundo: quatro cartoes solidos
        competiam entre si e nenhum lia como o mais importante.
        """
        card = ctk.CTkFrame(p, fg_color=COLOR_CARD, corner_radius=12,
                            border_width=1, border_color=COLOR_BORDA)
        ctk.CTkFrame(card, height=3, fg_color=c, corner_radius=2).pack(
            fill="x", padx=14, pady=(12, 0))
        ctk.CTkLabel(card, text=v, font=("Segoe UI Semibold", 28),
                     text_color=COLOR_TEXTO).pack(pady=(10, 0))
        ctk.CTkLabel(card, text=t, font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE).pack(pady=(0, 14))
        return card

    def criar_grafico_barras(self, p, l, v, t, c, r, col, is_sla=False):
        f = self.cartao_grafico(p)
        f.grid(row=r, column=col, padx=5, pady=5, sticky="nsew")
        fig = Figure(figsize=(4, 3), dpi=90, facecolor=COLOR_CARD)
        ax = fig.add_subplot(111)
        ax.set_facecolor(COLOR_CARD)
        bars = ax.bar(l, v, color=c, width=0.5)
        self.estilo_eixo(ax, t, n_barras=len(l))
        ax.tick_params(labelsize=7)
        fig.subplots_adjust(bottom=0.2)
        
        total = sum(v) if not is_sla else 0
        for bar in bars:
            height = bar.get_height()
            if height == 0: continue
            if is_sla: label = f"{height:.1f}%"
            else: pct = (height/total*100) if total > 0 else 0; label = f"{int(height)}\n({pct:.1f}%)"
            ax.text(bar.get_x()+bar.get_width()/2., height, label, ha='center', va='bottom', fontsize=7, fontweight='bold')
        FigureCanvasTkAgg(fig, master=f).get_tk_widget().pack(fill="both", expand=True, padx=5, pady=5)

    def rotulos_curtos(self, nomes, limite=12):
        """Encurta sem deixar dois rotulos iguais.

        Cortar em 10 caracteres fazia "TRANSPORTES ALFA" e "TRANSPORTES BETA"
        virarem o mesmo rotulo, e o matplotlib somava as duas barras numa so.
        """
        nomes = [str(n) for n in nomes]
        tamanho = limite
        while tamanho < 40:
            curtos = [n if len(n) <= tamanho else n[:tamanho].rstrip() + ".."
                      for n in nomes]
            if len(set(curtos)) == len(curtos):
                return curtos
            tamanho += 4
        return nomes

    def criar_placeholder_grafico(self, p, t, r, c):
        f = self.cartao_grafico(p)
        f.grid(row=r, column=c, padx=5, pady=5, sticky="nsew")
        ctk.CTkLabel(f, text=t, font=FONTE_APOIO,
                     text_color=COLOR_TEXTO_SUAVE).place(relx=0.5, rely=0.5, anchor="center")

    def aplicar_filtro(self):
        try:
            d_i = pd.to_datetime(self.dt_ini.get(), dayfirst=True)
            d_f = pd.to_datetime(self.dt_fim.get(), dayfirst=True)
            mask = (self.df_atual['DATA_FILTRO'] >= d_i) & (self.df_atual['DATA_FILTRO'] <= d_f)
            self.df_dash = self.df_atual.loc[mask].copy()
            self.show_dashboard()
        except: 
            pass

    def limpar_filtro(self):
        self.df_dash = self.df_atual.copy()
        self.show_dashboard()

    COLUNAS_AUDITORIA = (("Transportadora", 2, "w"), ("NF", 1, "center"),
                         ("O que est\u00e1 divergente", 2, "w"))

    def show_auditoria(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Auditoria de Dados")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(1, weight=1)

        topo = self.barra(self.main_frame)
        topo.grid(row=0, column=0, sticky="ew", pady=(0, 10))

        texto = ctk.CTkFrame(topo, fg_color="transparent")
        texto.pack(side="left", padx=18, pady=12, fill="x", expand=True)
        ctk.CTkLabel(texto, text="Diverg\u00eancias de cadastro e importa\u00e7\u00e3o",
                     font=FONTE_SECAO, text_color=COLOR_TEXTO, anchor="w").pack(fill="x")
        ctk.CTkLabel(texto, text="S\u00e3o os erros que impedem o rastreamento correto das notas.",
                     font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")

        self.var_ocultar = ctk.BooleanVar(value=True)
        ctk.CTkSwitch(topo, text="S\u00f3 em tr\u00e2nsito", variable=self.var_ocultar,
                      font=FONTE_CORPO, text_color=COLOR_TEXTO,
                      command=self.refresh_auditoria_table,
                      progress_color=COLOR_SIDEBAR, onvalue=True,
                      offvalue=False).pack(side="left", padx=18)

        self.botao_secundario(topo, "Hist\u00f3rico e ranking",
                              self.abrir_historico_divergencias, 170).pack(
            side="right", padx=18, pady=12)

        self.scroll_audit = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        self.scroll_audit.grid(row=1, column=0, sticky="nsew")

        acoes = self.barra(self.main_frame)
        acoes.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        qtd = len(self.df_auditoria) if self.df_auditoria is not None else 0
        sigla = self.filial_atual.split(" - ")[0]
        self.btn_env_audit = ctk.CTkButton(
            acoes, text=f"Enviar relat\u00f3rio ({qtd} erros) para o time {sigla}",
            font=("Segoe UI Semibold", 14), height=40, fg_color=COLOR_SIDEBAR,
            hover_color=COLOR_BTN_HOVER, command=self.enviar_email_interno)
        self.btn_env_audit.pack(fill="x", padx=18, pady=14)

        self.refresh_auditoria_table()

    def refresh_auditoria_table(self):
        for w in self.scroll_audit.winfo_children():
            w.destroy()

        sigla = self.filial_atual.split(" - ")[0]
        if self.df_auditoria is None or self.df_auditoria.empty:
            self.aviso_vazio(self.scroll_audit, "Nenhuma diverg\u00eancia",
                             "Os dados da \u00faltima planilha importada est\u00e3o consistentes.")
            self.btn_env_audit.configure(state="disabled", text="Nada a reportar")
            return

        df_show = self.df_auditoria.copy()
        if self.var_ocultar.get():
            df_show = df_show[~df_show[COLUNA_SITUACAO].astype(str).str.contains(
                "Entregue", case=False, na=False)]

        if df_show.empty:
            self.aviso_vazio(self.scroll_audit, "Nada em tr\u00e2nsito com diverg\u00eancia",
                             "Desligue o filtro acima para ver tamb\u00e9m o que j\u00e1 foi entregue.")
            self.btn_env_audit.configure(state="disabled", text="Nada a reportar")
            return

        quadro = self.moldura_tabela(self.scroll_audit)
        self.cabecalho_tabela(quadro, self.COLUNAS_AUDITORIA)
        for _, r in df_show.iterrows():
            self.linha_tabela(quadro, self.COLUNAS_AUDITORIA,
                              [r['Transportadora'], r['NF'], r['Divergencias']],
                              cores={2: COLOR_ERROR}, quebra=360)

        self.btn_env_audit.configure(
            state="normal",
            text=f"Enviar relat\u00f3rio ({len(df_show)} erros) para o time {sigla}")

    def enviar_email_interno(self):
        if self.df_auditoria is None: return
        self.sincronizar_contatos_e_historico()
        sigla = self.filial_atual.split(" - ")[0]
        email_time = self.tratar_emails(self.config_times.get(sigla, ""))
        
        if not email_time:
            messagebox.showerror("Erro", f"Sem e-mails para {sigla}.")
            return

        df_envio = self.df_auditoria.copy()
        if self.var_ocultar.get():
            df_envio = df_envio[~df_envio['Situação'].astype(str).str.contains("Entregue", case=False, na=False)]

        try:
            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)
            self._adicionar_destinatarios(mail, email_time, 1)
            mail.Subject = f"Ação Necessária: Divergências de Dados - {self.filial_atual}"
            mail.HTMLBody = self.gerar_html_auditoria(df_envio)
            # Este continua em rascunho de proposito: vai para o time interno,
            # e quem manda costuma escrever uma linha antes de enviar. A
            # mensagem nao pode dizer "enviado" - o e-mail ainda esta aberto.
            mail.Display()
            messagebox.showinfo(
                "Rascunho aberto",
                "O relatório de auditoria foi aberto no Outlook.\n"
                "Confira e clique em Enviar.")
        except Exception as e: 
            messagebox.showerror("Erro Outlook", str(e))

    def abrir_historico_divergencias(self):
        if not self.historico_auditoria:
            messagebox.showinfo("Info", "Ainda não há histórico salvo.")
            return
            
        top = Toplevel(self)
        top.title("Análise Histórica de Divergências")
        top.minsize(720, 500)
        top.configure(bg=COLOR_BG_MAIN)
        self._centralizar_modal(top, 920, 620)
        top.transient(self)
        
        df_hist = pd.DataFrame(self.historico_auditoria)
        
        tabview = ctk.CTkTabview(
            top, fg_color=COLOR_CARD, border_width=1, border_color=COLOR_BORDA,
            segmented_button_fg_color="#5B6B86",
            segmented_button_selected_color=COLOR_SIDEBAR,
            segmented_button_selected_hover_color=COLOR_BTN_HOVER,
            segmented_button_unselected_color="#5B6B86",
            segmented_button_unselected_hover_color="#4A5873",
            text_color="#FFFFFF")
        tabview.pack(fill="both", expand=True, padx=20, pady=20)
        tabview.add("Evolução (Atual)")
        tabview.add("Ranking Geral")
        
        df_filial = df_hist[df_hist['filial'] == self.filial_atual].copy()
        if not df_filial.empty:
            df_filial['data_dt'] = parse_datas(df_filial['data'])
            df_filial = df_filial.sort_values('data_dt')
            
            fig1 = Figure(figsize=(8, 5), dpi=100, facecolor=COLOR_CARD)
            ax1 = fig1.add_subplot(111)
            ax1.set_facecolor(COLOR_CARD)
            ax1.plot(df_filial['data'], df_filial['qtd_erros'], marker='o',
                     color=COLOR_SIDEBAR, linewidth=2)
            self.estilo_eixo(ax1, f"Evolução de erros - {self.filial_atual}")
            fig1.tight_layout()
            
            FigureCanvasTkAgg(fig1, master=tabview.tab("Evolução (Atual)")).get_tk_widget().pack(fill="both", expand=True)
        else:
            self.aviso_vazio(tabview.tab("Evolução (Atual)"),
                             f"Sem histórico para {self.filial_atual}",
                             "O histórico começa na primeira importação com divergências.")

        ranking = df_hist.groupby('filial')['qtd_erros'].sum().sort_values(ascending=True)
        
        fig2 = Figure(figsize=(8, 5), dpi=100)
        ax2 = fig2.add_subplot(111)
        bars = ax2.barh(ranking.index, ranking.values, color=COLOR_SIDEBAR)
        self.estilo_eixo(ax2, "Ranking acumulado de divergências")
        ax2.grid(axis="y", visible=False)
        ax2.grid(axis="x", color=COLOR_BORDA, linewidth=0.8)
        
        for bar in bars:
            width = bar.get_width()
            ax2.text(width + 0.5, bar.get_y() + bar.get_height()/2, f'{int(width)}',
                     va='center', fontsize=8, color=COLOR_TEXTO)
        
        fig2.tight_layout()
        FigureCanvasTkAgg(fig2, master=tabview.tab("Ranking Geral")).get_tk_widget().pack(fill="both", expand=True)

    # Rotulos do filtro de situacao da lista de contatos.
    TODAS_SITUACOES = "Todas"
    # Escolha de destino da cobranca no painel de edicao.
    DESTINO_CONTATOS = "E-mails cadastrados"
    DESTINO_TIME = "Time da unidade remetente"
    # Acima disso a lista fica lenta de montar e ninguem le ate o fim: o
    # filtro e a busca existem justamente para chegar antes.
    LIMITE_LISTA_TRANSP = 400

    def _opcoes_situacao(self):
        """Valores do filtro, cada um com quantas transportadoras tem."""
        contagem = cad_transp.contar(self.grupos_transportadoras())
        opcoes = [f"{self.TODAS_SITUACOES} ({contagem['total']})"]
        for s in cad_transp.ORDEM_SITUACAO:
            opcoes.append(f"{cad_transp.ROTULO_SITUACAO[s]} ({contagem[s]})")
        return opcoes

    def _situacao_escolhida(self):
        """Situacao por tras do rotulo escolhido, ou None para "Todas"."""
        rotulo = str(self.var_situacao_transp.get() or "").split(" (")[0]
        for s, texto in cad_transp.ROTULO_SITUACAO.items():
            if texto == rotulo:
                return s
        return None

    def show_cadastro(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Gest\u00e3o de Contatos")
        self.sincronizar_contatos_e_historico(forcar=False)

        # A lista precisa caber "ACCERT TRANSPORTES E LOGISTICA" sem cortar no
        # meio; o resto da largura vai para a area de edicao.
        self.main_frame.grid_columnconfigure(0, weight=0, minsize=362)
        self.main_frame.grid_columnconfigure(1, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)

        # --- coluna da esquerda: achar a transportadora ---
        f_left = ctk.CTkFrame(self.main_frame, fg_color=COLOR_CARD, corner_radius=12,
                              border_width=1, border_color=COLOR_BORDA)
        f_left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        self.var_busca_transp.set("")
        ctk.CTkLabel(f_left, text="Buscar transportadora", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(
            fill="x", padx=16, pady=(14, 4))
        busca = ctk.CTkEntry(f_left, textvariable=self.var_busca_transp, height=36,
                             font=FONTE_CORPO, border_color=COLOR_BORDA)
        busca.pack(fill="x", padx=14, pady=(0, 8))
        busca.bind("<KeyRelease>", self.filtrar_lista_transp)

        # Filtro por situacao do contato: e por aqui que se chega a lista de
        # quem ainda nao tem e-mail, que antes so aparecia no disparo, ja
        # tarde demais.
        opcoes = self._opcoes_situacao()
        self.var_situacao_transp.set(opcoes[0])
        self.opt_situacao_transp = ctk.CTkOptionMenu(
            f_left, variable=self.var_situacao_transp, values=opcoes,
            command=self.filtrar_lista_transp, height=34, font=FONTE_CORPO,
            fg_color="#44546F", button_color="#374661", dynamic_resizing=False)
        self.opt_situacao_transp.pack(fill="x", padx=14, pady=(0, 6))

        self.lbl_resumo_transp = ctk.CTkLabel(
            f_left, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w", justify="left", wraplength=316)
        self.lbl_resumo_transp.pack(fill="x", padx=16, pady=(0, 8))

        # Importacao em massa dos contatos a partir da planilha por unidade.
        self.botao_secundario(f_left, "Importar planilha por unidade",
                              self.acao_importar_planilha_contatos).pack(
            fill="x", padx=14, pady=(0, 6))
        self.btn_unificar_transp = self.botao_secundario(
            f_left, "Unificar nomes semelhantes", self.abrir_unificacao_transp)
        self.btn_unificar_transp.pack(fill="x", padx=14, pady=(0, 10))

        ctk.CTkFrame(f_left, height=1, fg_color=COLOR_BORDA).pack(fill="x")

        self.scroll_cad = ctk.CTkScrollableFrame(f_left, fg_color="transparent")
        self.scroll_cad.pack(fill="both", expand=True, padx=6, pady=6)

        # --- coluna da direita: editar o contato ---
        f_edit = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        f_edit.grid(row=0, column=1, sticky="nsew")

        c_tr = self.cartao(f_edit, None, "Contato da transportadora",
                           "Para onde vai a cobran\u00e7a de cada transportador.")
        self.lbl_sel_transp = ctk.CTkLabel(
            c_tr, text="Selecione na lista ao lado...", font=FONTE_SECAO,
            text_color=COLOR_TEXTO_SUAVE, anchor="w", wraplength=480)
        self.lbl_sel_transp.pack(fill="x", pady=(0, 2))

        # As outras grafias do mesmo cadastro. Sem isto, quem edita nao tem
        # como saber que a carga pode chegar escrita de outro jeito e ainda
        # assim cair neste mesmo contato.
        self.lbl_variantes_transp = ctk.CTkLabel(
            c_tr, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w", justify="left", wraplength=520)
        self.lbl_variantes_transp.pack(fill="x", pady=(0, 12))

        # Escopo do contato. Sem isto, editar uma transportadora que ja tem
        # contato de unidade gravaria no cadastro global e a alteracao seria
        # silenciosamente ignorada no disparo, que consulta a unidade primeiro.
        ctk.CTkLabel(c_tr, text="Vale para", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")
        self.var_escopo_transp.set(ESCOPO_GLOBAL)
        ctk.CTkOptionMenu(c_tr, variable=self.var_escopo_transp,
                          values=[ESCOPO_GLOBAL] + SIGLAS_TIMES,
                          command=self.trocar_escopo_transp, height=34,
                          font=FONTE_CORPO, fg_color="#44546F",
                          button_color="#374661").pack(fill="x", pady=(4, 6))

        self.lbl_escopo_info = ctk.CTkLabel(
            c_tr, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            wraplength=520, justify="left", anchor="w")
        self.lbl_escopo_info.pack(fill="x", pady=(0, 8))

        # "Cliente Retira | FOB", Correios e o transporte proprio da Fotus
        # nunca terao um contato externo a cobrar. Em vez de ficarem para
        # sempre na lista de pendencias, a cobranca deles vai para o time da
        # unidade que despachou - que e quem responde pela entrega.
        ctk.CTkLabel(c_tr, text="Para onde vai a cobran\u00e7a", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")
        self.var_destino_transp.set(self.DESTINO_CONTATOS)
        ctk.CTkOptionMenu(c_tr, variable=self.var_destino_transp,
                          values=[self.DESTINO_CONTATOS, self.DESTINO_TIME],
                          command=self.trocar_destino_transp, height=34,
                          font=FONTE_CORPO, fg_color="#44546F",
                          button_color="#374661").pack(fill="x", pady=(4, 10))

        self.lbl_email_transp = ctk.CTkLabel(
            c_tr, text="E-mails, separados por ponto e v\u00edrgula",
            font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE, anchor="w")
        self.lbl_email_transp.pack(fill="x")
        self.txt_email_transp = ctk.CTkTextbox(
            c_tr, height=95, font=FONTE_CORPO, fg_color=COLOR_SUPERFICIE,
            text_color=COLOR_TEXTO, border_width=1, border_color=COLOR_BORDA)
        self.txt_email_transp.pack(fill="x", pady=(4, 12))
        ctk.CTkButton(c_tr, text="Salvar contato", font=FONTE_CORPO, height=38,
                      fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
                      command=self.salvar_contato_transp).pack(fill="x")

        c_tm = self.cartao(f_edit, None, "Time da filial, em c\u00f3pia",
                           "Quem da FOTUS entra em c\u00f3pia nos disparos daquela filial.")
        ctk.CTkLabel(c_tm, text="Filial", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")
        self.opt_filial_edit = ctk.CTkOptionMenu(
            c_tm, values=list(self.config_times.keys()),
            command=self.carregar_emails_time, height=34, font=FONTE_CORPO,
            fg_color="#44546F", button_color="#374661")
        self.opt_filial_edit.pack(fill="x", pady=(4, 10))

        ctk.CTkLabel(c_tm, text="E-mails do time, separados por ponto e v\u00edrgula",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").pack(fill="x")
        self.txt_email_time = ctk.CTkTextbox(
            c_tm, height=95, font=FONTE_CORPO, fg_color=COLOR_SUPERFICIE,
            text_color=COLOR_TEXTO, border_width=1, border_color=COLOR_BORDA)
        self.txt_email_time.pack(fill="x", pady=(4, 12))
        ctk.CTkButton(c_tm, text="Salvar time", font=FONTE_CORPO, height=38,
                      fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
                      command=self.salvar_contato_time).pack(fill="x")

        self.render_lista_lateral()
        self.carregar_emails_time(self.opt_filial_edit.get())

    def filtrar_lista_transp(self, _evento=None):
        self.render_lista_lateral(self.var_busca_transp.get().lower())

    def render_lista_lateral(self, filtro=""):
        """Uma linha por transportadora, com a situacao do contato a vista.

        A lista mostra grupos, nao grafias: "ALLY TRANSPORTES" e "Ally
        Transportes" sao um destino so para o disparo e viravam duas linhas
        aqui, dando a entender que havia dois cadastros a manter.
        """
        for w in self.scroll_cad.winfo_children():
            w.destroy()

        grupos = self.grupos_transportadoras()
        contagem = cad_transp.contar(grupos)
        unidas = contagem["grafias"] - contagem["total"]
        resumo = f"{contagem['total']} transportadoras"
        if unidas:
            resumo += f" · {unidas} grafias repetidas unidas"
        if contagem[cad_transp.SEM_CONTATO]:
            resumo += f"\n⚠️ {contagem[cad_transp.SEM_CONTATO]} sem e-mail cadastrado"
        self.lbl_resumo_transp.configure(text=resumo)

        visiveis = cad_transp.filtrar(grupos, filtro, self._situacao_escolhida())
        selecionada = getattr(self, "transp_selecionada", None)

        for grupo in visiveis[:self.LIMITE_LISTA_TRANSP]:
            nome = grupo["nome"]
            situacao = grupo["situacao"]
            marcada = nome == selecionada
            # Corta com reticencias em vez de truncar seco: sem o sinal,
            # "ACCERT TRANSPORTES E LOGISTICA" vira "ACCERT TRANSPORTES E
            # LOGISTICA" cortado e parece outro cadastro.
            curto = nome if len(nome) <= 28 else nome[:27] + "…"
            rotulo = f" {cad_transp.MARCA_SITUACAO[situacao]}  {curto}"
            if len(grupo["variantes"]) > 1:
                rotulo += f"  ({len(grupo['variantes'])}×)"
            # So o que exige acao ganha cor: pintar as quatro situacoes
            # deixaria a lista inteira colorida e nada saltaria aos olhos.
            if marcada:
                cor = COLOR_SIDEBAR
            elif situacao == cad_transp.SEM_CONTATO:
                cor = COLOR_ERROR
            else:
                cor = COLOR_TEXTO
            ctk.CTkButton(
                self.scroll_cad, text=rotulo, font=FONTE_CORPO, height=32,
                anchor="w", corner_radius=8,
                fg_color=COLOR_SUPERFICIE if marcada else "transparent",
                text_color=cor, hover_color=COLOR_SUPERFICIE,
                command=lambda x=nome: self.selecionar_transp(x)).pack(fill="x", pady=1)

        if not visiveis:
            ctk.CTkLabel(self.scroll_cad, text="Nenhum resultado.", font=FONTE_APOIO,
                         text_color=COLOR_TEXTO_SUAVE).pack(pady=14)
        elif len(visiveis) > self.LIMITE_LISTA_TRANSP:
            ctk.CTkLabel(
                self.scroll_cad,
                text=f"+{len(visiveis) - self.LIMITE_LISTA_TRANSP} não exibidas.\nUse a busca.",
                font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE).pack(pady=10)

    def _grupo_de(self, nome):
        """Grupo a que uma grafia pertence."""
        for grupo in self.grupos_transportadoras():
            if nome == grupo["nome"] or nome in grupo["variantes"]:
                return grupo
        return None

    def selecionar_transp(self, nome):
        self.transp_selecionada = nome
        self.lbl_sel_transp.configure(text=nome, text_color=COLOR_TEXTO)
        self.render_lista_lateral(self.var_busca_transp.get().lower())
        self.carregar_emails_transp()

    def trocar_escopo_transp(self, _valor=None):
        """Recarrega a caixa de e-mails ao trocar de unidade."""
        self.carregar_emails_transp()

    def _entrada_unidade(self, nome, sigla):
        """Chave ja existente dessa transportadora na unidade, se houver.

        Evita criar "BRASPRESS TRANSPORTES URGENTES LTDA" ao lado de
        "Braspress Transportes" na mesma unidade: a edicao atualiza a entrada
        que o disparo ja encontra, em vez de duplicar o cadastro.
        """
        por_nome = (self.dados_transportadoras_unidade or {}).get(sigla) or {}
        if nome in por_nome:
            return nome
        _emails, casado, _conf = imp_transp.resolver(nome, sigla, self.indice_transp_unidade)
        return casado if casado and casado in por_nome else None

    def trocar_destino_transp(self, _valor=None):
        """Liga ou desliga a caixa de e-mails conforme o destino escolhido."""
        time_da_unidade = self.var_destino_transp.get() == self.DESTINO_TIME
        if time_da_unidade:
            self.txt_email_transp.delete("0.0", "end")
            self.txt_email_transp.configure(state="disabled")
            self.lbl_email_transp.configure(
                text="A cobrança vai para o time da filial que despachou, "
                     "cadastrado em “Time da filial” abaixo.")
        else:
            self.txt_email_transp.configure(state="normal")
            self.lbl_email_transp.configure(
                text="E-mails, separados por ponto e vírgula")

    def carregar_emails_transp(self):
        """Mostra os e-mails do escopo escolhido e diz qual vale no disparo."""
        nome = self.lbl_sel_transp.cget("text")
        self.txt_email_transp.configure(state="normal")
        self.txt_email_transp.delete("0.0", "end")
        if "Selecione" in nome:
            self.lbl_escopo_info.configure(text="")
            self.lbl_variantes_transp.configure(text="")
            self.var_destino_transp.set(self.DESTINO_CONTATOS)
            self.trocar_destino_transp()
            return

        grupo = self._grupo_de(nome)
        outras = [v for v in (grupo["variantes"] if grupo else []) if v != nome]
        self.lbl_variantes_transp.configure(
            text=("Também cadastrada como: " + " · ".join(outras)) if outras else "")

        escopo = self.var_escopo_transp.get()
        if escopo == ESCOPO_GLOBAL:
            emails = str(self.dados_transportadoras.get(nome) or "")
            if not cad_transp.enderecos(emails) and not cad_transp.eh_unidade_remetente(emails):
                # A grafia selecionada pode estar vazia com o contato gravado
                # numa irma: e esse o contato que o disparo usaria.
                emails = str((grupo or {}).get("emails") or "")
        else:
            chave = self._entrada_unidade(nome, escopo)
            emails = str((self.dados_transportadoras_unidade.get(escopo) or {}).get(chave) or "") if chave else ""

        if cad_transp.eh_unidade_remetente(emails):
            self.var_destino_transp.set(self.DESTINO_TIME)
        else:
            self.var_destino_transp.set(self.DESTINO_CONTATOS)
            if emails:
                self.txt_email_transp.insert("0.0", emails.replace(",", ";").replace(";", ";\n"))
        self.trocar_destino_transp()

        # Lista as unidades com contato proprio: sao elas que mandam no disparo.
        com_contato = []
        for sigla in SIGLAS_TIMES:
            chave = self._entrada_unidade(nome, sigla)
            if chave and str((self.dados_transportadoras_unidade.get(sigla) or {}).get(chave) or "").strip():
                com_contato.append(sigla)

        if escopo == ESCOPO_GLOBAL and com_contato:
            self.lbl_escopo_info.configure(
                text=("\u26a0\ufe0f Unidades com contato pr\u00f3prio: " + ", ".join(com_contato) +
                      ".\nNessas filiais o disparo usa o contato da unidade, n\u00e3o este global."),
                text_color=COLOR_ERROR,
            )
        elif escopo == ESCOPO_GLOBAL:
            self.lbl_escopo_info.configure(
                text="Usado em todas as filiais que n\u00e3o tiverem contato pr\u00f3prio.",
                text_color=COLOR_TEXTO_SUAVE,
            )
        else:
            marca = " (j\u00e1 cadastrada)" if escopo in com_contato else " (ainda sem contato)"
            self.lbl_escopo_info.configure(
                text=f"Contato exclusivo da filial {escopo}{marca}. Tem prioridade sobre o global.",
                text_color=COLOR_INFO,
            )

    def acao_importar_planilha_contatos(self):
        """Importa os e-mails das transportadoras da planilha por unidade.

        Cada aba da planilha vira uma unidade. O que casa com seguranca e
        aplicado; o que ficou ambiguo e apenas relatado, para que ninguem
        receba cobranca de outra empresa por um casamento errado de nome.
        """
        caminho_padrao = os.path.join(DIR_DADOS, "E-mails Transportadores por Unidade.xlsx")
        caminho = filedialog.askopenfilename(
            title="Planilha de e-mails por unidade",
            initialdir=DIR_DADOS,
            initialfile=os.path.basename(caminho_padrao) if os.path.isfile(caminho_padrao) else "",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls")],
        )
        if not caminho:
            return

        try:
            dados, relatorio = imp_transp.ler_planilha(caminho)
        except Exception as e:
            messagebox.showerror("Erro ao ler planilha", str(e))
            self.log(f"❌ Falha ao ler a planilha de contatos: {e}")
            return

        if not dados:
            messagebox.showwarning("Planilha vazia", "Nenhuma aba com transportadoras foi encontrada.")
            return

        plano = imp_transp.planejar_importacao(dados, self.dados_transportadoras.keys())

        resumo_abas = "\n".join(
            f"   • {a['aba']}  ->  {a['sigla']}: {a['transportadoras']} transportadoras"
            for a in relatorio["abas"]
        )
        pergunta = (
            "Planilha lida com sucesso.\n\n"
            f"{resumo_abas}\n\n"
            f"Total: {relatorio['linhas_lidas']} linhas e {relatorio['emails_validos']} e-mails válidos.\n\n"
            f"Serão vinculadas {len(plano['automaticos'])} transportadoras já conhecidas.\n"
            f"{len(plano['confirmar'])} ficaram ambíguas e NÃO serão alteradas.\n"
            f"{len(plano['novos_da_planilha'])} nomes novos entram no cadastro.\n\n"
            "Confirma a importação?"
        )
        if not messagebox.askyesno("Importar contatos por unidade", pergunta):
            return

        # 1) Contatos por unidade: fonte principal na hora do disparo.
        #    MESCLA, nao substitui. A planilha atualiza quem ela traz, e o que
        #    foi cadastrado a mao na tela de contatos continua valendo. Trocar
        #    o dicionario inteiro apagaria silenciosamente o preenchimento
        #    manual do time a cada reimportacao.
        self._backup_seguranca(ARQUIVO_DB_UNIDADE)
        for sigla, por_nome in dados.items():
            destino = self.dados_transportadoras_unidade.setdefault(sigla, {})
            for nome, emails in por_nome.items():
                if emails:
                    destino[nome] = ";".join(emails)

        mantidos = sum(
            1
            for sigla, por_nome in self.dados_transportadoras_unidade.items()
            for nome in por_nome
            if nome not in (dados.get(sigla) or {})
        )

        self.salvar_json(ARQUIVO_DB_UNIDADE, self.dados_transportadoras_unidade)
        self.recarregar_indice_unidade()

        # 2) Cadastro global: so preenche quem esta vazio E aparece numa unica
        #    unidade. Com a transportadora em varias unidades nao existe um
        #    contato global correto, e chutar um mandaria a cobranca para a
        #    regional errada quando a filial nao for identificada.
        unidades_por_nome = {}
        for sigla, por_nome in dados.items():
            for nome in por_nome:
                unidades_por_nome.setdefault(nome, []).append(sigla)

        preenchidos = 0
        for conhecido, nome_planilha in plano["automaticos"].items():
            if str(self.dados_transportadoras.get(conhecido) or "").strip():
                continue  # ja tem contato: nao sobrescreve
            unidades = unidades_por_nome.get(nome_planilha, [])
            if len(unidades) != 1:
                continue
            emails = dados[unidades[0]].get(nome_planilha) or []
            if emails:
                self.dados_transportadoras[conhecido] = ";".join(emails)
                preenchidos += 1

        # Nomes novos entram sem e-mail no global; o contato util fica por unidade.
        for nome in plano["novos_da_planilha"]:
            self.dados_transportadoras.setdefault(nome, "")

        self._backup_seguranca(ARQUIVO_DB)
        self.salvar_json(ARQUIVO_DB, self.dados_transportadoras)
        self.invalidar_grupos_transp()

        # 3) Supabase: e isto que faz os contatos sobreviverem a troca de maquina.
        enviado = False
        if self.supabase.is_configured():
            ok_u = self.supabase.migrar_transportadoras_unidade(self.dados_transportadoras_unidade)
            ok_g = self.supabase.migrar_transportadoras(self.dados_transportadoras)
            enviado = bool(ok_u and ok_g)
            self._atualizar_status_supabase()

        caminho_relatorio = self._gravar_relatorio_importacao(relatorio, plano, caminho)
        total_contatos = sum(len(v) for v in self.dados_transportadoras_unidade.values())

        self.log(
            f"📥 Importação concluída: {total_contatos} contatos em "
            f"{len(self.dados_transportadoras_unidade)} unidades."
        )
        messagebox.showinfo(
            "Importação concluída",
            f"{total_contatos} contatos gravados em {len(self.dados_transportadoras_unidade)} unidades.\n"
            f"{preenchidos} transportadoras do cadastro global foram preenchidas.\n"
            f"{len(plano['confirmar'])} ambíguas ficaram para conferência manual.\n"
            f"{mantidos} contatos cadastrados à mão foram preservados.\n\n"
            + ("Enviado ao Supabase: disponível em qualquer máquina."
               if enviado else
               "Supabase não configurado: os contatos ficaram apenas nesta máquina.")
            + f"\n\nRelatório: {caminho_relatorio}"
        )
        self.show_cadastro()

    def _gravar_relatorio_importacao(self, relatorio, plano, origem):
        """Grava um .txt com o que entrou e, principalmente, o que NAO entrou."""
        caminho = os.path.join(DIR_DADOS, "relatorio_importacao_contatos.txt")
        linhas = [
            "RELATORIO DE IMPORTACAO DE CONTATOS POR UNIDADE",
            f"Planilha: {origem}",
            f"Data: {datetime.now().strftime('%d/%m/%Y %H:%M')}",
            "",
            "ABAS LIDAS",
        ]
        for a in relatorio["abas"]:
            linhas.append(
                f"  {a['aba']} -> {a['sigla']}: {a['transportadoras']} transportadoras, {a['linhas']} linhas"
            )
        linhas += ["", f"E-mails validos: {relatorio['emails_validos']}", ""]

        if plano["confirmar"]:
            linhas.append("AMBIGUAS - NAO APLICADAS, confira manualmente:")
            for item in plano["confirmar"]:
                cands = ", ".join(item["candidatos"])
                linhas.append(
                    f"  {item['nome_base']}  ->  candidatos: {cands}  (nota {item['nota']:.2f})"
                )
            linhas.append("")

        if plano["sem_contato"]:
            linhas.append("SEM CORRESPONDENCIA NA PLANILHA (seguem sem e-mail):")
            linhas += [f"  {n}" for n in plano["sem_contato"]]
            linhas.append("")

        if relatorio["linhas_sem_email"]:
            linhas.append("LINHAS DA PLANILHA SEM NENHUM E-MAIL:")
            linhas += [f"  [{s}] {n}" for s, n in relatorio["linhas_sem_email"]]
            linhas.append("")

        if relatorio["emails_invalidos"]:
            linhas.append("ENDERECOS DESCARTADOS POR FORMATO INVALIDO:")
            linhas += [f"  [{s}] {n}: {e}" for s, n, e in relatorio["emails_invalidos"]]

        try:
            with open(caminho, "w", encoding="utf-8") as f:
                f.write("\n".join(linhas))
        except Exception as e:
            self.log(f"⚠️ Nao consegui gravar o relatorio: {e}")
        return caminho

    def salvar_contato_transp(self):
        nm = self.lbl_sel_transp.cget("text")
        if "Selecione" in nm: return
        raw = self.txt_email_transp.get("0.0", "end").replace("\n", "").strip()
        # Limpa espaços extras
        clean_emails = ";".join([x.strip() for x in raw.split(";") if x.strip()])
        if self.var_destino_transp.get() == self.DESTINO_TIME:
            clean_emails = cad_transp.DESTINO_UNIDADE
        escopo = self.var_escopo_transp.get()
        if escopo == ESCOPO_GLOBAL:
            # A edicao vale para todas as grafias do grupo. Gravar so na
            # selecionada separaria de novo o que a tela mostra unido, e a
            # carga que chegasse com a outra grafia ficaria sem contato.
            grupo = self._grupo_de(nm)
            alvos = list(grupo["variantes"]) if grupo else [nm]
            for alvo in alvos:
                self.dados_transportadoras[alvo] = clean_emails
            self.salvar_json(ARQUIVO_DB, self.dados_transportadoras)
            self.invalidar_grupos_transp()
        else:
            # Atualiza a entrada que o disparo ja encontra nessa unidade; se
            # ainda nao existir, cadastra sob o nome como veio das cargas.
            chave = self._entrada_unidade(nm, escopo) or nm
            self.dados_transportadoras_unidade.setdefault(escopo, {})[chave] = clean_emails
            self.salvar_json(ARQUIVO_DB_UNIDADE, self.dados_transportadoras_unidade)
            self.recarregar_indice_unidade()
            nm = chave

        if self.supabase.is_configured():
            if escopo == ESCOPO_GLOBAL:
                ok = self.supabase.salvar_transportadora(nm, clean_emails)
            else:
                ok = self.supabase.salvar_transportadora_unidade(nm, escopo, clean_emails)
            self._atualizar_status_supabase()
            if ok:
                messagebox.showinfo("Sucesso", "Salvo e sincronizado no Supabase!")
            else:
                messagebox.showwarning("Salvo Localmente", f"Salvo localmente, mas falhou ao enviar ao Supabase:\n{self.supabase.last_error}")
        else:
            messagebox.showinfo("Sucesso", "Salvo localmente!")

    def abrir_unificacao_transp(self):
        """Propoe unir grafias que parecem a mesma empresa.

        Nada e aplicado sozinho. O cadastro real tem pares com nota alta que
        sao empresas diferentes - "CTNL CENTRAL NORTE LOGISTICA" e "NORTE
        TRANSPORTES LTDA", "ELO TRANSPORTES LTDA" e "Elo Forte" - e uni-los
        mandaria a cobranca de um para a caixa do outro. Por isso as
        propostas por semelhanca vem desmarcadas: so entram as que alguem
        leu e confirmou.
        """
        grupos = self.grupos_transportadoras()
        propostas = cad_transp.sugerir_unificacoes(grupos, self.dados_transportadoras)
        if not propostas:
            messagebox.showinfo(
                "Nada a unificar",
                "Nenhum nome repetido sobrou no cadastro.\n\n"
                "As grafias que o disparo já trata como uma só foram unidas "
                "automaticamente e aparecem numa linha só na lista.")
            return

        top = Toplevel(self)
        top.title("Unificar nomes semelhantes")
        top.configure(bg=COLOR_BG_MAIN)
        top.minsize(820, 560)
        self._centralizar_modal(top, 900, 640)
        top.transient(self)
        top.grab_set()

        cabecalho = ctk.CTkFrame(top, fg_color=COLOR_CARD, corner_radius=0)
        cabecalho.pack(fill="x")
        ctk.CTkLabel(cabecalho, text="Unificar nomes semelhantes", font=FONTE_TITULO,
                     text_color=COLOR_TEXTO, anchor="w").pack(
            fill="x", padx=22, pady=(16, 2))
        ctk.CTkLabel(
            cabecalho, anchor="w", justify="left", font=FONTE_APOIO,
            text_color=COLOR_TEXTO_SUAVE, wraplength=680,
            text="Unificar faz as grafias passarem a usar o mesmo destino de "
                 "cobrança — nenhum cadastro é apagado. Depois disso elas "
                 "aparecem numa linha só na lista.\n"
                 "⚠️ Confira cada marcação: nome parecido nem sempre é a mesma "
                 "empresa, e unir duas diferentes manda a cobrança de uma para "
                 "a caixa da outra.").pack(fill="x", padx=22, pady=(0, 16))

        corpo = ctk.CTkScrollableFrame(top, fg_color="transparent")
        corpo.pack(fill="both", expand=True, padx=16, pady=12)

        escolhas = []
        for proposta in propostas:
            cartao = ctk.CTkFrame(corpo, fg_color=COLOR_CARD, corner_radius=10,
                                  border_width=1, border_color=COLOR_BORDA)
            cartao.pack(fill="x", pady=(0, 8))

            # As fortes tem o mesmo nucleo de nome e ja vem marcadas; as
            # fracas sao palpite por semelhanca e exigem leitura.
            marcada = ctk.BooleanVar(value=proposta["forte"])
            escolhas.append((marcada, proposta))

            selo = ("Mesma empresa em grafias diferentes" if proposta["forte"]
                    else f"Parecidos ({int(proposta['nota'] * 100)}%) — confira")
            # O CTkCheckBox nao quebra linha: nome longo demais sairia
            # cortado na borda sem aviso.
            titulo = proposta["sugerido"]
            if len(titulo) > 52:
                titulo = titulo[:51] + "…"
            ctk.CTkCheckBox(
                cartao, text=titulo, variable=marcada,
                font=FONTE_SECAO, text_color=COLOR_TEXTO,
                fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER).pack(
                fill="x", padx=16, pady=(14, 4))
            ctk.CTkLabel(cartao, text=selo, font=FONTE_APOIO, anchor="w",
                         text_color=COLOR_SUCCESS if proposta["forte"] else COLOR_ACCENT
                         ).pack(fill="x", padx=42, pady=(0, 6))

            for nome in proposta["nomes"]:
                sit = proposta["situacoes"].get(nome)
                ctk.CTkLabel(
                    cartao, anchor="w", justify="left", font=FONTE_APOIO,
                    text_color=COLOR_TEXTO_SUAVE, wraplength=700,
                    text=f"{cad_transp.MARCA_SITUACAO.get(sit, '')}  {nome}"
                         f"   ·   {cad_transp.ROTULO_SITUACAO.get(sit, '')}").pack(
                    fill="x", padx=42)

            destino = ("Passa a cobrar a unidade remetente"
                       if any(cad_transp.eh_unidade_remetente(
                           self.dados_transportadoras.get(n))
                           for g in grupos if g["nome"] in proposta["nomes"]
                           for n in g["variantes"])
                       else (f"{len(proposta['emails'])} e-mail(s) reunidos"
                             if proposta["emails"] else "Nenhum e-mail a reunir"))
            ctk.CTkLabel(cartao, text=destino, font=FONTE_APOIO, anchor="w",
                         text_color=COLOR_INFO).pack(fill="x", padx=42, pady=(6, 14))

        rodape = ctk.CTkFrame(top, fg_color=COLOR_CARD, corner_radius=0)
        rodape.pack(fill="x")
        ctk.CTkButton(rodape, text="Unificar selecionados", font=FONTE_CORPO,
                      height=38, fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
                      command=lambda: self._aplicar_unificacoes(escolhas, grupos, top)
                      ).pack(side="right", padx=16, pady=14)
        self.botao_secundario(rodape, "Cancelar", top.destroy, largura=120).pack(
            side="right", pady=14)

    def _aplicar_unificacoes(self, escolhas, grupos, janela):
        """Grava as unificacoes marcadas e devolve a lista ja agrupada."""
        marcadas = [p for var, p in escolhas if var.get()]
        if not marcadas:
            messagebox.showinfo("Nada selecionado",
                                "Marque ao menos uma proposta para unificar.",
                                parent=janela)
            return

        mudancas = {}
        for proposta in marcadas:
            mudancas.update(cad_transp.aplicar_unificacao(
                proposta, grupos, self.dados_transportadoras))

        if not mudancas:
            messagebox.showinfo(
                "Nada a mudar",
                "As grafias selecionadas não têm e-mail a compartilhar.\n"
                "Cadastre o contato numa delas e unifique depois.",
                parent=janela)
            return

        self._backup_seguranca(ARQUIVO_DB)
        self.dados_transportadoras.update(mudancas)
        self.salvar_json(ARQUIVO_DB, self.dados_transportadoras)
        self.invalidar_grupos_transp()

        enviado = True
        if self.supabase.is_configured():
            enviado = self.supabase.migrar_transportadoras(self.dados_transportadoras)
            self._atualizar_status_supabase()

        janela.destroy()
        self.render_lista_lateral(self.var_busca_transp.get().lower())
        self.opt_situacao_transp.configure(values=self._opcoes_situacao())
        self.var_situacao_transp.set(self._opcoes_situacao()[0])

        self.log(f"🔗 {len(marcadas)} unificação(ões) aplicada(s) a "
                 f"{len(mudancas)} grafia(s).")
        if enviado:
            messagebox.showinfo(
                "Unificado",
                f"{len(marcadas)} grupo(s) unificado(s), "
                f"{len(mudancas)} grafia(s) atualizada(s).")
        else:
            messagebox.showwarning(
                "Salvo localmente",
                "Unificado localmente, mas falhou ao enviar ao Supabase:\n"
                f"{self.supabase.last_error}")

    def carregar_emails_time(self, filial):
        self.txt_email_time.delete("0.0", "end")
        e = self.config_times.get(filial, "")
        if e: 
            self.txt_email_time.insert("0.0", e.replace(",", ";").replace(";", ";\n"))

    def salvar_contato_time(self):
        f = self.opt_filial_edit.get()
        raw = self.txt_email_time.get("0.0", "end").replace("\n", "").strip()
        clean_emails = ";".join([x.strip() for x in raw.split(";") if x.strip()])
        self.config_times[f] = clean_emails
        self.salvar_json(ARQUIVO_CONFIG, self.config_times)
        if self.supabase.is_configured():
            ok = self.supabase.salvar_config_time(f, clean_emails)
            self._atualizar_status_supabase()
            if ok:
                messagebox.showinfo("Sucesso", "Time salvo e sincronizado no Supabase!")
            else:
                messagebox.showwarning("Salvo Localmente", f"Salvo localmente, mas falhou ao enviar ao Supabase:\n{self.supabase.last_error}")
        else:
            messagebox.showinfo("Sucesso", "Time Salvo localmente!")

    def show_sla(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="SLA Detalhado")

        if self.df_dash is None:
            self.aviso_vazio(self.main_frame, "Sem dados para exibir",
                             "Importe o tracking no Painel de Disparo.")
            return

        self.main_frame.grid_columnconfigure(0, weight=0, minsize=280)
        self.main_frame.grid_columnconfigure(1, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)

        f_list = ctk.CTkFrame(self.main_frame, fg_color=COLOR_CARD, corner_radius=12,
                              border_width=1, border_color=COLOR_BORDA)
        f_list.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        ctk.CTkLabel(f_list, text="Transportadora", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(
            fill="x", padx=16, pady=(14, 8))

        self.scroll_sla = ctk.CTkScrollableFrame(f_list, fg_color="transparent")
        self.scroll_sla.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        self.f_chart = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.f_chart.grid(row=0, column=1, sticky="nsew")

        self.render_lista_sla("Geral")
        self.upd_sla(self.df_dash, "Geral")

    def render_lista_sla(self, selecionada):
        """Lista de transportadoras do SLA, com a atual destacada."""
        for w in self.scroll_sla.winfo_children():
            w.destroy()

        def item(texto, nome, df):
            marcada = nome == selecionada
            ctk.CTkButton(
                self.scroll_sla, text=f"  {texto}", font=FONTE_CORPO, height=32,
                anchor="w", corner_radius=8,
                fg_color=COLOR_SUPERFICIE if marcada else "transparent",
                text_color=COLOR_SIDEBAR if marcada else COLOR_TEXTO,
                hover_color=COLOR_SUPERFICIE,
                command=lambda: (self.render_lista_sla(nome), self.upd_sla(df, nome))
            ).pack(fill="x", pady=1)

        item("Geral (todas)", "Geral", self.df_dash)
        for t in sorted(self.df_dash['Transportadora'].unique()):
            item(str(t)[:26], t, self.df_dash[self.df_dash['Transportadora'] == t])

    def upd_sla(self, df, t):
        for w in self.f_chart.winfo_children():
            w.destroy()

        s = df[COLUNA_SITUACAO].astype(str).str.lower()

        # Os quatro pilares: entregue e em transito, dentro e fora do prazo.
        v_ent_ok = len(df[s.str.contains("entreg") & s.str.contains("no prazo")])
        v_ent_nok = len(df[s.str.contains("entreg") & s.str.contains("fora do prazo")])
        v_tra_ok = len(df[s.str.contains("tr\u00e2nsito") & s.str.contains("no prazo")])
        v_tra_nok = len(df[s.str.contains("tr\u00e2nsito") & s.str.contains("fora do prazo")])
        total = v_ent_ok + v_ent_nok + v_tra_ok + v_tra_nok

        cabecalho = ctk.CTkFrame(self.f_chart, fg_color="transparent")
        cabecalho.pack(fill="x", pady=(0, 10))
        ctk.CTkLabel(cabecalho, text=t, font=FONTE_TITULO, text_color=COLOR_TEXTO,
                     anchor="w").pack(side="left")
        ctk.CTkLabel(cabecalho, text=f"{total} notas", font=FONTE_APOIO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="right")

        f = self.cartao_grafico(self.f_chart)
        f.configure(height=430)
        f.pack(fill="x")
        # Sem travar a altura, a figura esticava ate o rodape e as barras
        # viravam um paredao de cor.
        f.pack_propagate(False)

        fig = Figure(figsize=(6, 4), dpi=90, facecolor=COLOR_CARD)
        ax = fig.add_subplot(111)
        ax.set_facecolor(COLOR_CARD)
        bars = ax.bar(['Entregue\nno prazo', 'Entregue\nfora do prazo',
                       'Em tr\u00e2nsito\nno prazo', 'Em tr\u00e2nsito\nfora do prazo'],
                      [v_ent_ok, v_ent_nok, v_tra_ok, v_tra_nok],
                      width=0.5,
                      color=[COLORS_STATUS["Entregue - No Prazo"],
                             COLORS_STATUS["Entregue - Fora do Prazo"],
                             COLORS_STATUS["Em Tr\u00e2nsito - No Prazo"],
                             COLORS_STATUS["Em Tr\u00e2nsito - Fora do Prazo"]])
        self.estilo_eixo(ax)
        fig.tight_layout()

        for b in bars:
            h = b.get_height()
            pct = (h / total * 100) if total > 0 else 0
            ax.text(b.get_x() + b.get_width() / 2., h, f'{int(h)}\n({pct:.1f}%)',
                    ha='center', va='bottom', fontsize=8, fontweight='bold',
                    color=COLOR_TEXTO)

        FigureCanvasTkAgg(fig, master=f).get_tk_widget().pack(
            fill="both", expand=True, padx=16, pady=16)

    # --- TELA: COMPROVANTES DE ENTREGA ---
    #
    # A planilha de entregas diz o que foi entregue e quando. O canhoto
    # assinado, porem, fica com a transportadora ate alguem pedir - e pedir a
    # mao, uma transportadora por vez, era o que ninguem fazia. Esta tela le a
    # mesma planilha da tela de Entregas do Dia, separa as entregas concluidas
    # na janela escolhida e manda uma cobranca por transportadora.
    #
    # O que ja foi pedido nao volta na leva seguinte: cada documento cobrado
    # vira um registro em comprovantes_solicitados, no banco, para a cobranca
    # feita numa maquina valer para as outras.

    ROTULO_JANELA = {7: "Últimos 7 dias", 15: "Últimos 15 dias",
                     30: "Últimos 30 dias", 60: "Últimos 60 dias"}

    def _janela_escolhida(self):
        rotulo = self.var_janela_comprov.get()
        for dias, texto in self.ROTULO_JANELA.items():
            if texto == rotulo:
                return dias
        return comp.JANELA_PADRAO

    def show_comprovantes(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Comprovantes de Entrega")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)

        passos = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        passos.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        # --- 1. planilha ---
        c1 = self.cartao(passos, 1, "Carregar as entregas realizadas",
                         "A mesma planilha da tela de Entregas do Dia. "
                         "Se ela já estiver carregada lá, é aproveitada aqui.")
        linha1 = ctk.CTkFrame(c1, fg_color="transparent")
        linha1.pack(fill="x")
        ctk.CTkButton(
            linha1, text="📂  Escolher arquivo...", font=FONTE_CORPO,
            height=38, width=200, fg_color=COLOR_SIDEBAR,
            hover_color=COLOR_BTN_HOVER,
            command=self.acao_importar_comprovantes).pack(side="left")
        self.lbl_arquivo_comprov = ctk.CTkLabel(
            linha1, text="Nenhuma planilha carregada.", font=FONTE_APOIO,
            text_color=COLOR_TEXTO_SUAVE, anchor="w")
        self.lbl_arquivo_comprov.pack(side="left", padx=14)

        # A planilha da tela de Entregas serve: e a mesma leitura e as mesmas
        # colunas. Reaproveitar evita escolher o arquivo duas vezes.
        if self.df_comprovantes is None and self.df_entregas is not None:
            self.df_comprovantes = self.df_entregas
            self.origem_comprovantes = getattr(self, "origem_entregas", "Entregas do Dia")

        # --- 2. recorte ---
        c2 = self.cartao(passos, 2, "Escolher os dias e a cópia",
                         "Marque os dias de entrega que quer cobrar. Entregas "
                         "já cobradas não voltam: cada canhoto é pedido uma vez "
                         "só. O time da unidade remetente entra em cópia "
                         "automaticamente, como nas demais cobranças.")
        grade = ctk.CTkFrame(c2, fg_color="transparent")
        grade.pack(fill="x")
        grade.grid_columnconfigure(0, weight=0)
        grade.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(grade, text="Buscar entregas de", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
            row=0, column=0, sticky="w", pady=(0, 4))
        ctk.CTkLabel(grade, text="E-mails em cópia (além do time da unidade)",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").grid(
            row=0, column=1, sticky="w", padx=(12, 0), pady=(0, 4))

        self.var_janela_comprov = ctk.StringVar(
            value=self.ROTULO_JANELA[comp.JANELA_PADRAO])
        ctk.CTkOptionMenu(
            grade, values=[self.ROTULO_JANELA[d] for d in comp.JANELAS],
            variable=self.var_janela_comprov, width=200, height=34,
            font=FONTE_CORPO, fg_color=COLOR_SIDEBAR,
            button_color=COLOR_BTN_HOVER,
            command=lambda _v: self.atualizar_dias_comprovantes()).grid(
            row=1, column=0, sticky="w")
        self.entry_cc_comprov = ctk.CTkEntry(
            grade, placeholder_text="nome@empresa.com.br; outro@empresa.com.br",
            height=34, font=FONTE_CORPO, border_color=COLOR_BORDA)
        self.entry_cc_comprov.grid(row=1, column=1, sticky="ew", padx=(12, 0))

        barra_dias = ctk.CTkFrame(c2, fg_color="transparent")
        barra_dias.pack(fill="x", pady=(14, 4))
        ctk.CTkLabel(barra_dias, text="Dias de entrega", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(side="left")
        ctk.CTkButton(barra_dias, text="Desmarcar todos", font=FONTE_APOIO,
                      height=26, width=120, fg_color="transparent",
                      text_color=COLOR_SIDEBAR, hover_color=COLOR_SUPERFICIE,
                      command=lambda: self._marcar_todos_dias(False)).pack(side="right")
        ctk.CTkButton(barra_dias, text="Marcar todos", font=FONTE_APOIO,
                      height=26, width=110, fg_color="transparent",
                      text_color=COLOR_SIDEBAR, hover_color=COLOR_SUPERFICIE,
                      command=lambda: self._marcar_todos_dias(True)).pack(side="right")

        # Altura fixa: com 60 dias marcados a lista empurraria o botao de
        # disparo para fora da tela.
        self.quadro_dias_comprov = ctk.CTkScrollableFrame(
            c2, fg_color=COLOR_SUPERFICIE, height=132, corner_radius=8)
        self.quadro_dias_comprov.pack(fill="x")

        # --- 3. previa ---
        c3 = self.cartao(passos, 3, "Conferir o que será cobrado",
                         "Diga qual sistema cada transportadora usa: SSW e "
                         "Próprio recebem as instruções de parametrização, "
                         "ROUTECH fica de fora da cobrança — esses já anexam "
                         "o canhoto por lá.")
        self.lbl_resumo_comprov = ctk.CTkLabel(
            c3, text="Carregue a planilha para ver.", font=FONTE_CORPO,
            text_color=COLOR_TEXTO_SUAVE, anchor="w")
        self.lbl_resumo_comprov.pack(fill="x", pady=(0, 8))

        # Quem usa ROUTECH sai do disparo por padrao. O interruptor existe
        # para o caso de o canhoto nao ter subido no sistema e ser preciso
        # cobrar assim mesmo - e excecao, nao rotina, por isso comeca desligado.
        linha_rt = ctk.CTkFrame(c3, fg_color="transparent")
        linha_rt.pack(fill="x", pady=(0, 8))
        self.var_incluir_routech = ctk.BooleanVar(value=False)
        ctk.CTkSwitch(linha_rt, text="Cobrar também de quem usa ROUTECH",
                      variable=self.var_incluir_routech, font=FONTE_CORPO,
                      text_color=COLOR_TEXTO, progress_color=COLOR_SIDEBAR,
                      onvalue=True, offvalue=False,
                      command=self.atualizar_previa_comprovantes).pack(side="left")
        self.quadro_previa_comprov = ctk.CTkFrame(c3, fg_color="transparent")
        self.quadro_previa_comprov.pack(fill="x")

        # --- 4. parametrizacao SSW ---
        c_ssw = self.cartao(
            passos, 4, "Parametrização SSW (opcional)",
            "Se preenchido, o e-mail ensina a transportadora a configurar o SSW "
            "para o comprovante cair direto no TMS Datafrete.")
        self.entries_ssw = {}
        grade_ssw = ctk.CTkFrame(c_ssw, fg_color="transparent")
        grade_ssw.pack(fill="x")
        for col, (rotulo, chave, exemplo) in enumerate(CHAVES_SSW):
            grade_ssw.grid_columnconfigure(col, weight=1)
            ctk.CTkLabel(grade_ssw, text=rotulo, font=FONTE_ROTULO,
                         text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
                row=0, column=col, sticky="w",
                padx=(0 if col == 0 else 12, 0), pady=(0, 4))
            campo = ctk.CTkEntry(grade_ssw, placeholder_text=exemplo, height=34,
                                 font=FONTE_CORPO, border_color=COLOR_BORDA)
            campo.grid(row=1, column=col, sticky="ew",
                       padx=(0 if col == 0 else 12, 0))
            campo.insert(0, str(self.config_app.get(chave, "") or ""))
            self.entries_ssw[chave] = campo

        linha_time = ctk.CTkFrame(c_ssw, fg_color="transparent")
        linha_time.pack(fill="x", pady=(10, 0))
        ctk.CTkLabel(linha_time, text="E-mail do time SSW (entra em cópia)",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").pack(fill="x", pady=(0, 4))
        self.entry_ssw_time = ctk.CTkEntry(
            linha_time, placeholder_text="suporte@exemplo.com.br", height=34,
            font=FONTE_CORPO, border_color=COLOR_BORDA)
        self.entry_ssw_time.pack(fill="x")
        self.entry_ssw_time.insert(0, str(self.config_app.get(SSW_TIME, "") or ""))
        ctk.CTkLabel(
            linha_time,
            text="Só entra em cópia das transportadoras marcadas como SSW no passo 3.",
            font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(
            fill="x", pady=(4, 0))

        rodape_ssw = ctk.CTkFrame(c_ssw, fg_color="transparent")
        rodape_ssw.pack(fill="x", pady=(10, 0))
        ctk.CTkButton(rodape_ssw, text="Salvar parametrização", font=FONTE_CORPO,
                      height=34, width=190, fg_color=COLOR_SIDEBAR,
                      hover_color=COLOR_BTN_HOVER,
                      command=self.salvar_ssw).pack(side="left")
        self.lbl_ssw = ctk.CTkLabel(
            rodape_ssw, text="", font=FONTE_APOIO,
            text_color=COLOR_TEXTO_SUAVE, anchor="w")
        self.lbl_ssw.pack(side="left", padx=12)
        self._status_ssw()

        # --- 5. disparo ---
        c4 = self.cartao(passos, 5, "Solicitar os comprovantes",
                         "Um e-mail por destinatário: quando a transportadora "
                         "tem equipe própria por unidade, cada uma recebe os "
                         "CT-e da sua filial.")
        self.btn_comprov_lote = ctk.CTkButton(
            c4, text="📝  Solicitar de todas as transportadoras",
            font=("Segoe UI Semibold", 14), height=44,
            fg_color=COLOR_SUCCESS, hover_color="#1E8449",
            state="disabled", command=self.acao_disparar_comprovantes)
        self.btn_comprov_lote.pack(fill="x")

        ctk.CTkFrame(c4, height=1, fg_color=COLOR_BORDA).pack(fill="x", pady=16)

        linha4 = ctk.CTkFrame(c4, fg_color="transparent")
        linha4.pack(fill="x")
        self.opt_transp_comprov = ctk.CTkOptionMenu(
            linha4, values=["Carregue a planilha..."], width=320, height=38,
            font=FONTE_CORPO, fg_color=COLOR_SIDEBAR,
            button_color=COLOR_BTN_HOVER)
        self.opt_transp_comprov.pack(side="left")
        ctk.CTkButton(
            linha4, text="Solicitar apenas desta", font=FONTE_CORPO, height=38,
            fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
            command=self.acao_disparar_individual_comprovante).pack(
            side="left", padx=10)

        self.atualizar_dias_comprovantes()

    def acao_importar_comprovantes(self):
        arquivos = filedialog.askopenfilenames(
            title="Planilha de entregas realizadas",
            filetypes=[("Planilhas", "*.xlsx *.xls *.csv"), ("Todos", "*.*")])
        if not arquivos:
            return
        try:
            df = rel_entregas.ler_planilhas(list(arquivos))
        except Exception as e:
            messagebox.showerror("Erro", f"Não consegui ler a planilha:\n{e}")
            return
        self.df_comprovantes = df
        self.origem_comprovantes = (os.path.basename(arquivos[0])
                                    if len(arquivos) == 1 else f"{len(arquivos)} arquivos")
        self.atualizar_dias_comprovantes()

    def _linhas_comprovantes(self):
        """Converte a planilha nas linhas simples que o modulo puro espera.

        A deteccao de colunas e a mesma da tela de Entregas do Dia, inclusive a
        guarda que impede usar a data PREVISTA de entrega no lugar da realizada
        - erro que cobraria canhoto de carga que ainda esta na estrada.
        """
        df = self.df_comprovantes
        if df is None or df.empty:
            return []
        cols = rel_entregas.detectar_colunas(df)
        col_transp, col_sit = cols.get("transportadora"), cols.get("situacao")
        col_entrega, col_ctrc = cols.get("entrega"), cols.get("ctrc")
        if not (col_transp and col_sit and col_entrega and col_ctrc):
            return None  # planilha sem o que e preciso; quem chama avisa

        datas = rel_entregas.para_data(df[col_entrega])
        col_atraso, col_remet = cols.get("atraso"), cols.get("remetente")
        linhas = []
        for pos, (_, row) in enumerate(df.iterrows()):
            quando = datas.iloc[pos]
            classe = rel_entregas.classificar(
                row.get(col_sit), row.get(col_atraso) if col_atraso else None)
            unidade = None
            if col_remet:
                unidade = rel_entregas.resolver_unidade(row.get(col_remet), MAPA_FILIAIS)
            linhas.append({
                "transportadora": row.get(col_transp),
                "ctrc": row.get(col_ctrc),
                "entrega": None if pd.isna(quando) else quando.to_pydatetime(),
                "classe": classe,
                "unidade": unidade or "",
            })
        return linhas

    def _grupos_comprovantes(self):
        """{transportadora: linhas} do recorte atual, ou None se faltar coluna."""
        linhas = self._linhas_comprovantes()
        if linhas is None:
            return None
        selecionadas, _repetidas = comp.selecionar(
            linhas, dias=self._janela_escolhida(),
            ja_cobrados=comp.chaves_cobradas(self.comprovantes_solicitados),
            datas=self._dias_marcados())
        grupos = comp.agrupar(selecionadas)

        # Quem usa ROUTECH ja anexa o canhoto no sistema: cobrar por e-mail e
        # pedir de novo o que a Fotus ja tem. Fica de fora, a nao ser que o
        # interruptor do passo 3 mande cobrar assim mesmo.
        self._ocultos_routech = []
        if not self._var_ligada("var_incluir_routech"):
            mantidos = {}
            for nome, ls in grupos.items():
                if self.usa_routech(nome):
                    self._ocultos_routech.append((nome, len(ls)))
                else:
                    mantidos[nome] = ls
            grupos = mantidos
        return grupos

    def _var_ligada(self, atributo):
        """True se a variavel de tela existe e esta marcada.

        A tela pode nao estar montada: o disparo e a lista de dias consultam
        isto antes de o cartao 3 existir.
        """
        var = getattr(self, atributo, None)
        try:
            return bool(var.get()) if var is not None else False
        except Exception:
            return False

    def atualizar_previa_comprovantes(self, _valor=None):
        if not hasattr(self, "quadro_previa_comprov") or \
                not self.quadro_previa_comprov.winfo_exists():
            return
        for w in self.quadro_previa_comprov.winfo_children():
            w.destroy()

        if self.df_comprovantes is None:
            self.lbl_arquivo_comprov.configure(
                text="Nenhuma planilha carregada.", text_color=COLOR_TEXTO_SUAVE)
            self.btn_comprov_lote.configure(state="disabled")
            return

        self.lbl_arquivo_comprov.configure(
            text=f"{len(self.df_comprovantes)} linhas · "
                 f"{getattr(self, 'origem_comprovantes', 'planilha')}",
            text_color=COLOR_SUCCESS)

        grupos = self._grupos_comprovantes()
        if grupos is None:
            self.lbl_resumo_comprov.configure(
                text="A planilha não tem as colunas de transportadora, situação, "
                     "data de entrega e CTe. Confira o arquivo.",
                text_color=COLOR_ERROR)
            self.btn_comprov_lote.configure(state="disabled")
            self.opt_transp_comprov.configure(values=["Carregue a planilha..."])
            self.opt_transp_comprov.set("Carregue a planilha...")
            return

        self._grupos_comprov_atual = grupos
        resumo = comp.resumir(grupos)
        if not grupos:
            self.lbl_resumo_comprov.configure(
                text="Nenhuma entrega a cobrar neste período — ou os comprovantes "
                     "já foram solicitados.", text_color=COLOR_TEXTO_SUAVE)
            self.btn_comprov_lote.configure(state="disabled")
            self.opt_transp_comprov.configure(values=["Nada a cobrar"])
            self.opt_transp_comprov.set("Nada a cobrar")
            return

        self.lbl_resumo_comprov.configure(
            text=f"{resumo['documentos']} comprovante(s) a pedir de "
                 f"{resumo['transportadoras']} transportadora(s).",
            text_color=COLOR_TEXTO)
        self.btn_comprov_lote.configure(state="normal")

        nomes = [n for n, _ in resumo["por_transportadora"]]
        self.opt_transp_comprov.configure(values=nomes)
        self.opt_transp_comprov.set(nomes[0])

        quadro = self.moldura_tabela(self.quadro_previa_comprov)
        colunas = self.COLUNAS_PREVIA_COMPROV
        self.cabecalho_tabela(quadro, colunas)
        self.marcas_sistema = {}
        for nome, qtd in resumo["por_transportadora"][:self.LIMITE_PREVIA_COMPROV]:
            unidades = comp.unidades_do_grupo(grupos[nome])
            texto_contato, cor_contato = self._situacao_contato(nome, grupos[nome])
            self.linha_tabela(
                quadro, colunas,
                [nome, contab.numero(qtd), ", ".join(unidades),
                 texto_contato, ""],
                cores={1: COLOR_SIDEBAR, 3: cor_contato},
                destaque=(1,),
                widgets={
                    4: lambda pai, n=nome: self._menu_sistema(pai, n)})
        sobra = len(resumo["por_transportadora"]) - self.LIMITE_PREVIA_COMPROV
        if sobra > 0:
            ctk.CTkLabel(self.quadro_previa_comprov,
                         text=f"+ {sobra} transportadora(s) não listada(s) aqui, "
                              f"mas incluída(s) no disparo.",
                         font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                         anchor="w").pack(fill="x", pady=(6, 0))

        ocultos = getattr(self, "_ocultos_routech", [])
        if ocultos:
            docs = sum(q for _n, q in ocultos)
            nomes = ", ".join(n for n, _q in ocultos[:3])
            if len(ocultos) > 3:
                nomes += f" e mais {len(ocultos) - 3}"
            ctk.CTkLabel(
                self.quadro_previa_comprov,
                text=f"🚚 {len(ocultos)} transportadora(s) de fora por usarem "
                     f"ROUTECH ({docs} CT-e): {nomes}. O canhoto delas vem pelo "
                     f"sistema — ligue a chave acima para cobrar assim mesmo.",
                font=FONTE_APOIO, text_color=COLOR_INFO, anchor="w",
                wraplength=self.px(760), justify="left").pack(fill="x", pady=(6, 0))

    def _caixa_marca(self, pai, variavel, acao=None):
        """Caixa de marcacao do tamanho de uma celula de tabela."""
        return ctk.CTkCheckBox(
            pai, variable=variavel, text="", width=self.px(18),
            checkbox_width=self.px(18), checkbox_height=self.px(18),
            fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
            bg_color=COLOR_CARD, command=acao)

    @staticmethod
    def _pares_para_escolha(df, coluna):
        """[(transportadora, quantas notas)], na ordem alfabetica.

        Ordem alfabetica, e nao a da planilha: a lista existe para procurar
        um nome e desmarcar, e a ordem da planilha muda a cada importacao.
        """
        if df is None or df.empty or coluna not in df.columns:
            return []
        contagem = df[coluna].astype(str).value_counts()
        return sorted(((nome, int(qtd)) for nome, qtd in contagem.items()),
                      key=lambda par: par[0].upper())

    # Uma coluna so para o sistema: SSW, ROUTECH e proprio sao alternativas,
    # nao caixas independentes. Com duas caixas dava para marcar as duas.
    # O peso 3 e por causa do menu: com 2, "ROUTECH" saia cortado na celula.
    COLUNAS_PREVIA_COMPROV = (("Transportadora", 4, "w"), ("Comprovantes", 2, "e"),
                              ("Unidades", 3, "w"), ("Contato", 3, "w"),
                              ("Sistema", 3, "w"))

    COLUNAS_ESCOLHA = (("", 2, "center"), ("Transportadora", 7, "w"),
                       ("Notas", 2, "e"), ("Contato", 4, "w"))
    LIMITE_ESCOLHA = 200

    def escolher_transportadoras(self, titulo, pares, filial=None, aviso=""):
        """Janela para escolher quem vai ser cobrado. Devolve a lista, ou None.

        None e "cancelei": o disparo nao acontece. Lista vazia nao volta daqui
        - sem ninguem marcado o botao de disparar fica desligado, para nao
        existir um clique que parece enviar e nao envia.

        Todas comecam marcadas: o caso comum e cobrar todo mundo, e a escolha
        existe para TIRAR quem nao deve receber hoje.
        """
        if not pares:
            return None
        pares = list(pares)[:self.LIMITE_ESCOLHA]
        escolha = {"ok": False}
        marcas = {}

        janela = Toplevel(self)
        janela.title(titulo)
        janela.geometry(f"{self.px(620)}x{self.px(560)}")
        janela.configure(bg=COLOR_BG_MAIN)
        janela.transient(self)
        janela.grab_set()

        ctk.CTkLabel(janela, text=titulo, font=FONTE_SECAO,
                     text_color=COLOR_TEXTO).pack(pady=(self.px(18), self.px(4)))
        lbl_resumo = ctk.CTkLabel(janela, text="", font=FONTE_APOIO,
                                  text_color=COLOR_TEXTO_SUAVE)
        lbl_resumo.pack()
        if aviso:
            ctk.CTkLabel(janela, text=aviso, font=FONTE_APOIO,
                         text_color=COLOR_ACCENT, wraplength=self.px(560),
                         justify="left").pack(pady=(self.px(6), 0))

        corpo = ctk.CTkScrollableFrame(janela, fg_color="transparent")
        corpo.pack(fill="both", expand=True, padx=self.px(18), pady=self.px(10))

        def resumir():
            marcadas = [n for n, v in marcas.items() if v.get()]
            notas = sum(q for n, q in pares if n in marcadas)
            lbl_resumo.configure(
                text=f"{len(marcadas)} de {len(pares)} transportadora(s) · "
                     f"{notas} nota(s)")
            btn_ok.configure(state="normal" if marcadas else "disabled")

        quadro = self.moldura_tabela(corpo)
        self.cabecalho_tabela(quadro, self.COLUNAS_ESCOLHA)
        for nome, qtd in pares:
            var = ctk.BooleanVar(value=True)
            marcas[nome] = var
            tem_email = bool(self.emails_da_transportadora(nome, filial))
            self.linha_tabela(
                quadro, self.COLUNAS_ESCOLHA,
                ["", nome, contab.numero(qtd),
                 "ok" if tem_email else "sem e-mail"],
                cores={3: COLOR_SUCCESS if tem_email else COLOR_ERROR},
                widgets={0: lambda pai, v=var: self._caixa_marca(pai, v, resumir)})

        rodape = ctk.CTkFrame(janela, fg_color="transparent")
        rodape.pack(fill="x", padx=self.px(18), pady=(0, self.px(16)))

        def marcar_todas(valor):
            for v in marcas.values():
                v.set(valor)
            resumir()

        self.botao_secundario(rodape, "Marcar todas",
                              lambda: marcar_todas(True), 120).pack(side="left")
        self.botao_secundario(rodape, "Desmarcar todas",
                              lambda: marcar_todas(False), 130).pack(
            side="left", padx=self.px(8))

        def confirmar():
            escolha["ok"] = True
            janela.destroy()

        btn_ok = ctk.CTkButton(
            rodape, text="Disparar", font=("Segoe UI Semibold", 14),
            height=self.px(38), width=self.px(140), fg_color=COLOR_SUCCESS,
            hover_color="#1E8449", command=confirmar)
        btn_ok.pack(side="right")
        self.botao_secundario(rodape, "Cancelar", janela.destroy, 110).pack(
            side="right", padx=self.px(8))

        resumir()
        janela.wait_window()
        if not escolha["ok"]:
            return None
        return [n for n, v in marcas.items() if v.get()]

    def _menu_sistema(self, pai, transportadora):
        """O seletor da coluna Sistema da previa."""
        atual = self.sistema_da_transportadora(transportadora)
        var = ctk.StringVar(value=ROTULO_SISTEMA.get(atual, "Nenhum"))
        self.marcas_sistema[transportadora] = var
        return ctk.CTkOptionMenu(
            pai, variable=var, values=[rotulo for _v, rotulo in SISTEMAS],
            # "ROUTECH" e o rotulo mais comprido e saia cortado com menos
            # que isto - a pessoa lia "ROUTECI" e nao sabia o que estava ali.
            width=self.px(116), height=self.px(24), font=FONTE_APOIO,
            fg_color=COLOR_SIDEBAR, button_color=COLOR_BTN_HOVER,
            bg_color=COLOR_CARD, dropdown_font=FONTE_APOIO,
            command=lambda rotulo, n=transportadora: self.marcar_sistema(
                n, VALOR_SISTEMA.get(rotulo, SISTEMA_NENHUM)))

    def _situacao_contato(self, nome, linhas):
        """(texto, cor) da coluna Contato, olhando TODAS as unidades do grupo.

        Olhar so a primeira unidade dizia "ok" quando a equipe de outra filial
        nao tinha e-mail - e a cobranca dela sumia sem aviso. Aqui a conta e
        por unidade, que e como o disparo resolve o destinatario.
        """
        lotes = comp.dividir_por_destino(
            linhas, lambda u, n=nome: self.emails_da_transportadora(n, u))
        com, sem = [l for l in lotes if l["destino"]], [l for l in lotes if not l["destino"]]
        if not com:
            return "sem e-mail", COLOR_ERROR
        if sem:
            faltam = sum(len(l["linhas"]) for l in sem)
            return (f"{faltam} CT-e sem e-mail ({', '.join(sem[0]['unidades'])})",
                    COLOR_ACCENT)
        if len(com) == 1:
            return "ok", COLOR_SUCCESS
        return f"ok · {len(com)} e-mails", COLOR_SUCCESS

    LIMITE_PREVIA_COMPROV = 40

    # --- selecao dos dias a cobrar ---
    #
    # O time fecha o relatorio de entregas do dia e, no dia seguinte, quer
    # cobrar o canhoto daquelas entregas - nao da semana toda. Por isso a
    # janela e so um filtro de busca: quem decide o que sai sao os dias
    # marcados aqui.
    def _dias_marcados(self):
        """O conjunto de dias marcados, ou None quando nao ha lista montada."""
        marcas = getattr(self, "marcas_dias_comprov", None)
        if not marcas:
            return None
        return {dia for dia, var in marcas.items() if var.get()}

    def _marcar_todos_dias(self, ligado):
        for var in getattr(self, "marcas_dias_comprov", {}).values():
            var.set(ligado)
        self.atualizar_previa_comprovantes()

    def atualizar_dias_comprovantes(self, _valor=None):
        """Remonta a lista de dias. Chamada ao abrir, ao importar e ao trocar a janela."""
        if not hasattr(self, "quadro_dias_comprov") or \
                not self.quadro_dias_comprov.winfo_exists():
            return
        anteriores = {dia for dia, var in
                      getattr(self, "marcas_dias_comprov", {}).items() if var.get()}
        for w in self.quadro_dias_comprov.winfo_children():
            w.destroy()
        self.marcas_dias_comprov = {}

        linhas = self._linhas_comprovantes() if self.df_comprovantes is not None else []
        if not linhas:
            ctk.CTkLabel(self.quadro_dias_comprov,
                         text="Carregue a planilha para ver os dias.",
                         font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                         anchor="w").pack(fill="x", padx=10, pady=8)
            self.atualizar_previa_comprovantes()
            return

        dias = comp.dias_disponiveis(
            linhas, dias=self._janela_escolhida(),
            ja_cobrados=comp.chaves_cobradas(self.comprovantes_solicitados))
        if not dias:
            ctk.CTkLabel(self.quadro_dias_comprov,
                         text="Nenhuma entrega a cobrar nesta janela.",
                         font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                         anchor="w").pack(fill="x", padx=10, pady=8)
            self.atualizar_previa_comprovantes()
            return

        for dia, quantos in dias:
            # Trocar a janela nao pode desmarcar o que ja estava escolhido; um
            # dia novo entra marcado, que e o caso comum de cobrar tudo.
            var = ctk.BooleanVar(value=dia in anteriores if anteriores else True)
            self.marcas_dias_comprov[dia] = var
            ctk.CTkCheckBox(
                self.quadro_dias_comprov, variable=var,
                text=f"{dia.strftime('%d/%m/%Y')}  ·  {quantos} entrega(s)",
                font=FONTE_CORPO, text_color=COLOR_TEXTO,
                checkbox_width=18, checkbox_height=18,
                fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
                command=self.atualizar_previa_comprovantes).pack(
                anchor="w", padx=10, pady=3)
        self.atualizar_previa_comprovantes()

    # --- parametrizacao do SSW ---
    def parametros_ssw(self):
        """(url, token, cnpj) se os tres estiverem preenchidos; senao None."""
        valores = [str(self.config_app.get(chave, "") or "").strip()
                   for _rotulo, chave, _ex in CHAVES_SSW]
        return tuple(valores) if all(valores) else None

    def _marca_ligada(self, chave):
        return str(self.config_app.get(chave, "")).strip() == "1"

    def _gravar_config(self, chave, valor, rotulo, transportadora):
        """Guarda um parametro por transportadora no banco e no cache local.

        Nao e so preferencia de tela: decide quem recebe instrucao de
        parametrizacao, quando o time do SSW entra em copia e quem fica de
        fora do disparo. Se ficasse so na maquina, cada pessoa cobraria de um
        jeito.
        """
        self.config_app[chave] = valor
        self.salvar_json(ARQUIVO_CONFIG_APP, self.config_app)
        if self.supabase.is_configured() and \
                not self.supabase.salvar_config_app(chave, valor):
            self.log(f"⚠️ {rotulo} de {transportadora} salvo só nesta "
                     f"máquina; o banco não respondeu.")

    def sistema_da_transportadora(self, transportadora):
        """Qual sistema de comprovante esta transportadora usa.

        Le a chave nova; faltando ela, deduz das duas marcas antigas. Ninguem
        precisa remarcar o que ja estava configurado, e uma base que nunca
        viu a chave nova continua respondendo certo.
        """
        # Ausente e diferente de vazio. "" e o valor de "Nenhum", escolhido a
        # mao, e precisa vencer a marca antiga; chave que nunca existiu e que
        # cai no formato anterior. Tratar os dois como iguais fazia TODA
        # transportadora ainda nao remarcada responder "nenhum" - as 34 ja
        # configuradas perderiam a marcacao de uma vez.
        bruto = self.config_app.get(chave_sistema_transportadora(transportadora))
        if bruto is not None:
            valor = str(bruto).strip().lower()
            if valor in ROTULO_SISTEMA:
                return valor
        if self._marca_ligada(chave_ssw_transportadora(transportadora)):
            return SISTEMA_SSW
        if self._marca_ligada(chave_routech_transportadora(transportadora)):
            return SISTEMA_ROUTECH
        return SISTEMA_NENHUM

    def marcar_sistema(self, transportadora, sistema):
        """Grava o sistema da transportadora, e so um por vez.

        As marcas antigas sao escritas junto, em espelho: uma maquina que
        ainda nao atualizou le apenas ssw_transp/routech_transp, e sem isto a
        transportadora apareceria la como se nao usasse sistema nenhum.
        "Proprio" nao tem equivalente antigo - la ela fica sem instrucao, que
        e o comportamento daquela versao.
        """
        sistema = sistema if sistema in ROTULO_SISTEMA else SISTEMA_NENHUM
        self._gravar_config(chave_sistema_transportadora(transportadora),
                            sistema, "Sistema", transportadora)
        self._gravar_config(chave_ssw_transportadora(transportadora),
                            "1" if sistema == SISTEMA_SSW else "",
                            "Marca de SSW", transportadora)
        self._gravar_config(chave_routech_transportadora(transportadora),
                            "1" if sistema == SISTEMA_ROUTECH else "",
                            "Marca de ROUTECH", transportadora)
        # Marcar a primeira transportadora como SSW e o momento em que o time
        # do SSW sem endereco passa a importar: o aviso do passo 4 sai dali.
        self._status_ssw()
        # O sistema muda quem entra no disparo, entao a previa e refeita:
        # marcar ROUTECH e ver a transportadora sair da lista. Depois do
        # evento, e nao durante: remontar a tabela destroi o proprio controle
        # que acabou de ser usado.
        self.after_idle(self.atualizar_previa_comprovantes)

    def transportadoras_com_sistema(self, sistema):
        """Nomes normalizados marcados com um sistema.

        Varre os dois formatos: a chave nova e, para quem ainda nao foi
        remarcado, a marca antiga equivalente. Contar so um dos dois daria
        numero errado no meio da transicao.
        """
        achados = set()
        for chave, valor in self.config_app.items():
            texto = str(valor or "").strip()
            if chave.startswith(PREFIXO_SISTEMA_TRANSP):
                if texto.lower() == sistema:
                    achados.add(chave[len(PREFIXO_SISTEMA_TRANSP):])
                elif texto.lower() in ROTULO_SISTEMA:
                    # Marcado com OUTRO sistema: a chave nova manda, entao a
                    # marca antiga dele nao pode contar mais abaixo.
                    achados.discard(chave[len(PREFIXO_SISTEMA_TRANSP):])
        antigos = {SISTEMA_SSW: PREFIXO_SSW_TRANSP,
                   SISTEMA_ROUTECH: PREFIXO_ROUTECH_TRANSP}
        prefixo = antigos.get(sistema)
        if prefixo:
            for chave, valor in self.config_app.items():
                if not chave.startswith(prefixo) or str(valor).strip() != "1":
                    continue
                nome = chave[len(prefixo):]
                # De novo: so a chave que EXISTE manda. Ausente cai aqui.
                atual = self.config_app.get(PREFIXO_SISTEMA_TRANSP + nome)
                if atual is not None:
                    atual = str(atual).strip().lower()
                    if atual in ROTULO_SISTEMA and atual != sistema:
                        continue
                achados.add(nome)
        return sorted(achados)

    def usa_ssw(self, transportadora):
        """Esta transportadora foi marcada como usuaria do SSW?"""
        return self.sistema_da_transportadora(transportadora) == SISTEMA_SSW

    def usa_routech(self, transportadora):
        """Esta transportadora anexa o canhoto pelo ROUTECH?"""
        return self.sistema_da_transportadora(transportadora) == SISTEMA_ROUTECH

    def usa_sistema_proprio(self, transportadora):
        """Sistema proprio: cobra a parametrizacao, sem o time do SSW em copia.

        Quem parametriza do outro lado e a TI da propria transportadora, e o
        time do SSW nao tem o que fazer num assunto que nao e do SSW.
        """
        return self.sistema_da_transportadora(transportadora) == SISTEMA_PROPRIO

    def emails_time_ssw(self):
        """O e-mail do time do SSW, se cadastrado."""
        return self.tratar_emails(self.config_app.get(SSW_TIME, ""))

    def _status_ssw(self):
        if not hasattr(self, "lbl_ssw") or not self.lbl_ssw.winfo_exists():
            return
        if not self.parametros_ssw():
            self.lbl_ssw.configure(
                text="Em branco: o e-mail sai sem a parte do SSW.",
                text_color=COLOR_TEXTO_SUAVE)
            return

        # O quarto campo e opcional, mas ficar em branco com transportadoras
        # marcadas quase sempre e esquecimento, nao escolha: as instrucoes
        # saem e o time do SSW nao fica sabendo de nenhuma delas.
        marcadas = len(self.transportadoras_com_sistema(SISTEMA_SSW))
        if marcadas and not self.emails_time_ssw():
            self.lbl_ssw.configure(
                text=f"As instruções vão no e-mail, mas o time do SSW está sem "
                     f"endereço — ele não entra em cópia de nenhuma das "
                     f"{marcadas} transportadoras marcadas.",
                text_color=COLOR_ACCENT)
            return
        self.lbl_ssw.configure(
            text="Preenchido: as instruções do SSW vão no e-mail.",
            text_color=COLOR_SUCCESS)

    def salvar_ssw(self):
        """Guarda a parametrizacao no banco, para valer em todas as maquinas."""
        pendentes = []
        campos = [(chave, self.entries_ssw[chave]) for _r, chave, _e in CHAVES_SSW]
        campos.append((SSW_TIME, self.entry_ssw_time))
        for chave, entrada in campos:
            valor = str(entrada.get() or "").strip()
            if valor == str(self.config_app.get(chave, "") or "").strip():
                continue
            self.config_app[chave] = valor
            if self.supabase.is_configured() and not self.supabase.salvar_config_app(chave, valor):
                pendentes.append(chave)
        self.salvar_json(ARQUIVO_CONFIG_APP, self.config_app)
        self._status_ssw()
        if pendentes:
            self.log("⚠️ Parametrização salva nesta máquina, mas não no banco. "
                     "Outras máquinas não vão vê-la até a próxima sincronização.")
            messagebox.showwarning(
                "Salvo só aqui",
                "Não consegui gravar no Supabase. A parametrização vale nesta "
                "máquina; confira a conexão e salve de novo.")
        else:
            self.log("✅ Parametrização do SSW salva.")
            messagebox.showinfo("Salvo", "Parametrização do SSW salva.")

    def _bloco_ssw_email(self, transportadora):
        """O trecho que pede a parametrizacao do envio de comprovantes.

        Sai para quem usa SSW e para quem usa sistema proprio, com a mesma
        tabela de dados e textos diferentes: num caso quem mexe e o
        responsavel pelo SSW, no outro e a TI da propria transportadora.
        Quem usa ROUTECH ja anexa por la, e quem nao usa sistema nenhum
        recebe o e-mail limpo - instrucao de um sistema que a transportadora
        nao tem e so ruido.
        """
        sistema = self.sistema_da_transportadora(transportadora)
        if sistema not in (SISTEMA_SSW, SISTEMA_PROPRIO):
            return ""
        dados = self.parametros_ssw()
        if not dados:
            return ""
        url, token, cnpj = (html.escape(v) for v in dados)
        if sistema == SISTEMA_PROPRIO:
            abertura = (
                "<p>Como o envio dos comprovantes é feito por sistema próprio "
                "de vocês, pedimos que <b>acionem o time de TI interno</b> para "
                "parametrizar o envio dos comprovantes digitais para o nosso "
                "sistema, com os dados abaixo. Feito isso, os comprovantes "
                "passam a chegar automaticamente, sem necessidade de resposta "
                "a este e-mail:</p>")
        else:
            abertura = (
                "<p>Caso utilizem o sistema <b>SSW</b>, pedimos que o responsável "
                "atualize a <b>parametrização na parte de comprovante de entrega</b> "
                "com os dados abaixo. Assim os comprovantes passam a chegar "
                "automaticamente, sem necessidade de resposta a este e-mail:</p>")
        return (
            abertura +
            "<table>"
            "<tr><th>Campo</th><th>Valor</th></tr>"
            f"<tr><td><b>URL</b></td><td>{url}</td></tr>"
            f"<tr><td><b>TOKEN</b></td><td>{token}</td></tr>"
            f"<tr><td><b>CNPJ</b></td><td>{cnpj}</td></tr>"
            "</table>"
            '<div class="destaque">'
            "<p><b>Importante:</b> ao anexar o comprovante, o envio deve ser "
            "feito com o código de ocorrência "
            f"<b>{OCOREN_COMPROVANTE} – {OCOREN_COMPROVANTE_DESCRICAO}</b>.</p>"
            "<p>É esse código que conecta o documento ao CT-e no nosso TMS, "
            "que já está parametrizado para recebê-lo. Anexado sob outro "
            "código, o comprovante não chega até nós e a cobrança continua "
            "sendo enviada.</p>"
            "</div>")

    def gerar_html_comprovante(self, transportadora, linhas):
        """Corpo do e-mail que pede os canhotos de uma transportadora."""
        unidades = comp.unidades_do_grupo(linhas)
        corpo = ["<tr><th>Unidade remetente</th><th>CT-e</th>"
                 "<th>Data da entrega</th></tr>"]
        for linha in sorted(linhas, key=lambda l: l["entrega"]):
            # Escapado porque vem da planilha: um nome com & ou < quebraria a
            # tabela no Outlook. O resto do texto e montado aqui.
            corpo.append(
                "<tr>"
                f"<td>{html.escape(str(linha.get('unidade') or comp.SEM_UNIDADE))}</td>"
                f"<td>{html.escape(comp.texto_documento(linha))}</td>"
                f"<td>{linha['entrega'].strftime('%d/%m/%Y')}</td>"
                "</tr>")
        tabela = "<table>" + "".join(corpo) + "</table>"

        paragrafos = [
            f"Prezados(as), <b>{html.escape(str(transportadora))}</b>,",
            "As entregas abaixo constam como <b>concluídas</b> em nosso "
            "rastreamento, e ainda não recebemos o comprovante de entrega "
            "(canhoto assinado) de cada uma.",
            "Pedimos a gentileza de <b>enviar os comprovantes em resposta a "
            "este e-mail</b>, em PDF ou imagem legível, identificando o número "
            "do CT-e correspondente.",
            "O comprovante é o documento que encerra a entrega para efeito "
            "fiscal e de auditoria. Caso algum CT-e da lista já tenha sido "
            "enviado, por favor nos informe na resposta.",
        ]
        # A parametrizacao do SSW resolve o problema na origem: configurada uma
        # vez, o comprovante passa a chegar sozinho e esta cobranca deixa de
        # ser necessaria para essa transportadora. Por isso o bloco vem DEPOIS
        # do pedido - quem nao usa SSW ja leu o que precisa e para ali.
        ssw = self._bloco_ssw_email(transportadora)
        filial = unidades[0] if len(unidades) == 1 else "Unidades diversas"
        return self.montar_email_transportadora(
            f"Solicitação de Comprovante de Entrega — {len(linhas)} CT-e(s)",
            paragrafos, tabela + ssw, filial, AREA_COMPROVANTE)

    def _marcar_comprovantes(self, transportadora, linhas):
        """Grava os documentos cobrados, no banco e no cache local.

        Chamado DEPOIS do envio: marcar antes faria um erro do Outlook esconder
        a cobranca para sempre, porque a proxima leva pularia esses documentos.
        """
        registros = comp.registros_para_marcar(transportadora, linhas)
        if not registros:
            return
        gravado = False
        if self.supabase.is_configured():
            gravado = self.supabase.registrar_comprovantes(registros)
        if not gravado:
            for r in registros:
                r["pendente"] = True
        conhecidas = comp.chaves_cobradas(self.comprovantes_solicitados)
        self.comprovantes_solicitados.extend(
            r for r in registros if r["chave"] not in conhecidas)
        self.salvar_json(ARQUIVO_COMPROVANTES, self.comprovantes_solicitados)

    def _enviar_comprovante(self, transportadora, linhas, email_cc):
        """Pede os canhotos de uma transportadora. Devolve quantos e-mails sairam.

        Um e-mail por destinatario, nao por transportadora. A mesma empresa
        pode ter uma equipe por unidade - a Braspress atende o PA com um time e
        as demais filiais com outro - e resolver o contato so pela primeira
        unidade do grupo deixava as outras equipes sem receber nada, mesmo com
        o contato cadastrado, e ainda marcava os CT-e delas como ja cobrados.

        Quando o contato e o mesmo para todas as unidades, as linhas voltam num
        lote so: continua saindo um unico e-mail, com todos os documentos.
        """
        lotes = comp.dividir_por_destino(
            linhas, lambda u: self.emails_da_transportadora(transportadora, u))
        enviados = 0
        for lote in lotes:
            if not lote["destino"]:
                self.log(f"⚠️ {transportadora}: {len(lote['linhas'])} CT-e de "
                         f"{', '.join(lote['unidades'])} sem e-mail cadastrado. "
                         f"Seguem pendentes — cadastre em Gestão de Contatos.")
                continue
            if enviados:
                # Respiro entre dois e-mails da mesma transportadora, igual ao
                # do lote: o Outlook enfileira melhor do que em rajada.
                self.update()
                time.sleep(5)
            self._enviar_lote_comprovante(transportadora, lote, email_cc)
            enviados += 1
        return enviados

    def _enviar_lote_comprovante(self, transportadora, lote, email_cc):
        """Envia um e-mail com os documentos de um unico destinatario."""
        linhas, unidades = lote["linhas"], lote["unidades"]
        email_to = lote["destino"]
        filial = unidades[0] if unidades else self.filial_atual
        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)
        self._adicionar_destinatarios(mail, email_to, 1)
        # O time da unidade remetente entra em copia, como ja acontece na
        # cobranca de atraso e no preventivo - la o campo de copia ja vem
        # preenchido com ele ao escolher a filial. Esta tela cobre varias
        # unidades de uma vez, entao cada e-mail leva o time da unidade
        # daquele lote: quem despachou acompanha a cobranca da sua carga, e
        # saber que o disparo saiu deixa de depender da resposta de ninguem.
        copias = [self.emails_do_time(self.sigla_filial(u)) for u in unidades]
        copias.append(email_cc)
        # O time do SSW so entra quando a transportadora usa SSW: nas demais
        # nao ha nada para ele tratar.
        if self.usa_ssw(transportadora):
            copias.append(self.emails_time_ssw())
        copia_final = self.tratar_emails("; ".join(c for c in copias if c))
        if copia_final:
            self._adicionar_destinatarios(mail, copia_final, 2, evitar=email_to)
        mail.Subject = (f"Solicitação de Comprovante de Entrega - {transportadora} "
                        f"- {datetime.now().strftime('%d/%m/%Y')}")
        self.anexar_logo(mail)
        mail.HTMLBody = self.gerar_html_comprovante(transportadora, linhas)
        mail.Send()
        self.registrar_historico(
            transportadora, len(linhas), filial=filial,
            tipo=contab.TIPO_COMPROVANTE,
            destinatarios=self._texto_destinatarios(email_to, copia_final))
        self._marcar_comprovantes(transportadora, linhas)
        self.log(f"   ✉️ {transportadora} · {', '.join(unidades)} → "
                 f"{email_to}" + (f" (cópia: {copia_final})" if copia_final else ""))
        return True

    @staticmethod
    def _texto_destinatarios(para, copia):
        """Como o disparo fica registrado no historico, para conferir depois."""
        partes = [f"para: {para}"] if para else []
        if copia:
            partes.append(f"cópia: {copia}")
        return " | ".join(partes)

    def acao_disparar_comprovantes(self):
        grupos = getattr(self, "_grupos_comprov_atual", None)
        if not grupos:
            return
        if not messagebox.askyesno(
                "Confirmar solicitação em lote",
                f"Pedir o comprovante de entrega a TODAS as {len(grupos)} "
                f"transportadoras do recorte?"):
            return

        # Antes de disparar, o historico tem de estar quente: a contabilizacao
        # e a marca do que ja foi pedido vem do banco compartilhado.
        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")

        email_cc = self.tratar_emails(self.entry_cc_comprov.get())
        enviados = 0
        for transportadora, linhas in grupos.items():
            try:
                saiu = self._enviar_comprovante(transportadora, linhas, email_cc)
                if saiu:
                    self.log(f"✅ Comprovantes solicitados a {transportadora} "
                             f"({len(linhas)} CT-e" +
                             (f", {saiu} e-mails por unidade)." if saiu > 1 else ")."))
                    enviados += saiu
                    self.update()
                    time.sleep(5)
            except Exception as e:
                self.log(f"❌ Falha ao solicitar de {transportadora}: {e}")
        self.log(f"🚀 Solicitação em lote concluída. {enviados} e-mails enviados.")
        messagebox.showinfo("Solicitação concluída",
                            f"{enviados} e-mail(s) de comprovante enviado(s).")
        self.atualizar_dias_comprovantes()

    def acao_disparar_individual_comprovante(self):
        grupos = getattr(self, "_grupos_comprov_atual", None)
        alvo = self.opt_transp_comprov.get()
        if not grupos or alvo not in grupos:
            return
        linhas = grupos[alvo]
        if not messagebox.askyesno(
                "Confirmar solicitação",
                f"Pedir o comprovante de {len(linhas)} CT-e(s) apenas "
                f"para {alvo}?"):
            return

        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")

        email_cc = self.tratar_emails(self.entry_cc_comprov.get())
        try:
            saiu = self._enviar_comprovante(alvo, linhas, email_cc)
            if saiu:
                self.log(f"✅ Comprovantes solicitados a {alvo} "
                         f"({len(linhas)} CT-e" +
                         (f", {saiu} e-mails por unidade)." if saiu > 1 else ")."))
                messagebox.showinfo(
                    "Enviado",
                    f"Solicitação enviada para {alvo}." if saiu == 1 else
                    f"{saiu} e-mails enviados para {alvo} — um por equipe de "
                    f"unidade, cada um com os CT-e daquela unidade.")
            else:
                messagebox.showwarning("Aviso",
                                       "Transportador sem e-mail cadastrado.")
        except Exception as e:
            self.log(f"❌ Falha ao solicitar de {alvo}: {e}")
            messagebox.showerror("Erro", f"Falha ao enviar:\n{e}")
        self.atualizar_dias_comprovantes()

    # --- TELA: CONTABILIZAÇÃO DE ENVIOS ---
    #
    # Substituiu a antiga tela de Histórico, que listava um disparo por linha
    # sem total, sem período e sem corte por unidade. O registro sempre esteve
    # no Supabase; o que faltava era ler o histórico inteiro e somá-lo.
    COLUNAS_RANKING_ENVIOS = (("Transportadora", 4, "w"), ("Disparos", 2, "e"),
                              ("Notas", 2, "e"), ("Participação", 3, "w"),
                              ("Último envio", 2, "e"))

    COLUNAS_DETALHE_ENVIOS = (("Data", 2, "w"), ("Hora", 1, "w"),
                              ("Transportadora", 4, "w"), ("Tipo", 3, "w"),
                              ("Unidade", 2, "w"), ("Notas", 1, "e"),
                              ("Responsável", 3, "w"), ("Enviado para", 5, "w"))

    # Registro anterior a 36.4, ou base sem a coluna: o rastro nao existe. Dizer
    # isso e melhor do que celula vazia, que se le como "nao foi enviado".
    SEM_RASTRO = "não registrado"

    LIMITE_RANKING_ENVIOS = 20
    LIMITE_DETALHE_ENVIOS = 80
    TODAS_UNIDADES = "Todas as unidades"
    TODOS_TIPOS = "Todos os tipos"

    def show_contabilizacao(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Contabilização de Envios")
        self.sincronizar_contatos_e_historico(forcar=False)
        self._render_contabilizacao()

    def _recarregar_contabilizacao(self):
        # Botao "Atualizar do banco": aqui o usuario pediu dado novo, sempre vai.
        self.sincronizar_contatos_e_historico()
        self._render_contabilizacao()

    def _render_contabilizacao(self, _valor=None):
        """Redesenha a tela com o recorte atual. Chamada a cada troca de filtro."""
        self.limpar_main_frame()
        eventos = contab.normalizar_lista(self.historico_envios)
        if not eventos:
            self.aviso_vazio(
                self.main_frame, "Nenhum disparo registrado",
                "O histórico começa no primeiro envio e fica no banco: "
                "quem abrir o app em outra máquina vê os mesmos números.")
            return

        scroll = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        scroll.pack(fill="both", expand=True)

        inicio, fim = contab.periodo(self.var_envios_periodo.get())
        unidade = self.var_envios_unidade.get()
        unidade = None if unidade == self.TODAS_UNIDADES else unidade
        rotulo_tipo = self.var_envios_tipo.get()
        tipos = None
        if rotulo_tipo != self.TODOS_TIPOS:
            tipos = tuple(t for t in contab.TIPOS if contab.ROTULO_TIPO[t] == rotulo_tipo)

        recorte = contab.recorte(eventos, inicio, fim, unidade, tipos)
        resumo = contab.apurar(recorte)
        # Guardados para o relatório HTML, que exporta exatamente o que a tela
        # está mostrando - e não o histórico inteiro.
        self._resumo_envios = resumo
        self._periodo_envios = (inicio, fim)

        self._filtros_envios(scroll, eventos, resumo, inicio, fim)
        if not recorte:
            self.aviso_vazio(scroll, "Nenhum disparo neste recorte",
                             "Troque o período, a unidade ou o tipo de disparo.")
            return

        self._kpis_envios(scroll, resumo)
        self._graficos_envios(scroll, resumo)
        self._tabelas_envios(scroll, resumo, recorte)

    def _filtros_envios(self, master, eventos, resumo, inicio, fim):
        barra = self.barra(master)
        barra.pack(fill="x", pady=(0, 12))

        linha = ctk.CTkFrame(barra, fg_color="transparent")
        linha.pack(fill="x", padx=18, pady=(12, 2))

        def seletor(rotulo, valores, variavel, largura):
            ctk.CTkLabel(linha, text=rotulo, font=FONTE_ROTULO,
                         text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(0, 8))
            ctk.CTkOptionMenu(linha, values=valores, variable=variavel,
                              width=largura, height=32, font=FONTE_CORPO,
                              fg_color=COLOR_SIDEBAR, button_color=COLOR_BTN_HOVER,
                              command=self._render_contabilizacao).pack(
                side="left", padx=(0, 18))

        unidades = [self.TODAS_UNIDADES] + sorted({ev["unidade"] for ev in eventos})
        if self.var_envios_unidade.get() not in unidades:
            self.var_envios_unidade.set(self.TODAS_UNIDADES)
        tipos = [self.TODOS_TIPOS] + [contab.ROTULO_TIPO[t] for t in contab.TIPOS]

        seletor("Período", list(contab.PERIODOS), self.var_envios_periodo, 150)
        seletor("Unidade", unidades, self.var_envios_unidade, 150)
        seletor("Tipo", tipos, self.var_envios_tipo, 190)

        rodape = ctk.CTkFrame(barra, fg_color="transparent")
        rodape.pack(fill="x", padx=18, pady=(0, 12))
        # Botões empacotados antes do texto: assim quem encolhe quando a janela
        # é estreita é a legenda, e não a ação.
        self.botao_secundario(rodape, "Relatório HTML",
                              self.acao_relatorio_envios, 140).pack(side="right")
        self.botao_secundario(rodape, "Atualizar do banco",
                              self._recarregar_contabilizacao, 150).pack(
            side="right", padx=(0, 8))
        ctk.CTkLabel(rodape, text=self._legenda_envios(resumo, inicio, fim),
                     font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").pack(side="left", fill="x", expand=True)

        if resumo["pendentes"]:
            aviso = ctk.CTkFrame(barra, fg_color="#FDF3E3", corner_radius=8)
            aviso.pack(fill="x", padx=18, pady=(0, 12))
            ctk.CTkLabel(
                aviso, font=FONTE_APOIO, text_color="#8A5A10", anchor="w",
                text=(f"⚠️  {resumo['pendentes']} disparo(s) ainda não chegaram ao banco "
                      "e estão contados só nesta máquina. Sobem sozinhos na "
                      "próxima sincronização.")).pack(fill="x", padx=12, pady=8)

    def _legenda_envios(self, resumo, inicio, fim):
        partes = [contab.texto_periodo(inicio, fim)]
        if resumo["disparos"]:
            partes.append(f"{contab.numero(resumo['disparos'])} disparos")
            partes.append(f"média de {resumo['media_notas']:.1f} notas por disparo")
            if resumo["ultimo"]:
                partes.append(f"último em {contab.texto_data(resumo['ultimo'])}")
        return "  ·  ".join(partes)

    def _kpis_envios(self, master, resumo):
        quadro = ctk.CTkFrame(master, fg_color="transparent")
        quadro.pack(fill="x", pady=(0, 12))
        cartoes = (
            ("Notas nos e-mails", resumo["notas"], COLOR_SIDEBAR),
            ("Disparos", resumo["disparos"], COLOR_INFO),
            ("Transportadoras", resumo["transportadoras"], COLOR_SUCCESS),
            ("Dias com envio", resumo["dias"], COLOR_ACCENT),
        )
        ultimo = len(cartoes) - 1
        for i, (titulo, valor, cor) in enumerate(cartoes):
            pad = (0, 6) if i == 0 else ((6, 0) if i == ultimo else 6)
            self.create_kpi_card(quadro, titulo, contab.numero(valor), cor).pack(
                side="left", fill="x", expand=True, padx=pad)

    def _grafico_envios(self, master, linha, coluna, titulo, rotulos, valores, cor):
        cartao = self.cartao_grafico(master)
        cartao.grid(row=linha, column=coluna, padx=5, pady=5, sticky="nsew")
        if not rotulos:
            ctk.CTkLabel(cartao, text=f"{titulo}\n\nsem dados no recorte",
                         font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE).pack(
                expand=True, pady=50)
            return

        def desenhar():
            # O cartao pode ter sumido se o usuario trocou de tela antes do
            # desenho sair; ai nao ha mais onde desenhar.
            if not cartao.winfo_exists():
                return
            fig = Figure(figsize=(4.6, 2.7), dpi=90, facecolor=COLOR_CARD)
            ax = fig.add_subplot(111)
            ax.set_facecolor(COLOR_CARD)
            barras = ax.bar(rotulos, valores, color=cor, width=0.55)
            self.estilo_eixo(ax, titulo, n_barras=len(rotulos))
            ax.tick_params(labelsize=7)
            fig.subplots_adjust(left=0.14, right=0.97, top=0.85, bottom=0.22)
            for barra, valor in zip(barras, valores):
                if valor:
                    ax.text(barra.get_x() + barra.get_width() / 2,
                            barra.get_height(), contab.numero(valor),
                            ha="center", va="bottom", fontsize=7,
                            fontweight="bold")
            FigureCanvasTkAgg(fig, master=cartao).get_tk_widget().pack(
                fill="both", expand=True, padx=5, pady=5)

        # O cartao ja esta na grade, no lugar certo e do tamanho certo; so o
        # desenho de dentro fica para quando a tela terminar de aparecer. Sao
        # quatro graficos de quase um segundo cada: feitos aqui mesmo, a janela
        # congela durante a troca de tela. O resultado final e identico.
        self.after_idle(desenhar)

    def _graficos_envios(self, master, resumo):
        grade = ctk.CTkFrame(master, fg_color="transparent")
        grade.pack(fill="x", pady=(0, 6))
        grade.grid_columnconfigure(0, weight=1, uniform="envios")
        grade.grid_columnconfigure(1, weight=1, uniform="envios")

        meses = resumo["por_mes"][-12:]
        self._grafico_envios(grade, 0, 0, "Notas por mês",
                             [m[0] for m in meses], [m[2] for m in meses],
                             COLOR_SIDEBAR)

        topo = resumo["por_transportadora"][:5]
        self._grafico_envios(grade, 0, 1, "Top 5 transportadoras (notas)",
                             self.rotulos_curtos([t[0] for t in topo], 10),
                             [t[2] for t in topo], COLOR_INFO)

        unidades = resumo["por_unidade"][:8]
        self._grafico_envios(grade, 1, 0, "Notas por unidade",
                             [u[0] for u in unidades], [u[2] for u in unidades],
                             COLOR_SUCCESS)

        tipos = resumo["por_tipo"]
        self._grafico_envios(grade, 1, 1, "Notas por tipo de disparo",
                             [contab.ROTULO_CURTO.get(t[0], t[0]) for t in tipos],
                             [t[2] for t in tipos],
                             [contab.COR_TIPO.get(t[0], COLOR_SIDEBAR) for t in tipos])

    def _titulo_secao(self, master, texto, apoio=""):
        quadro = ctk.CTkFrame(master, fg_color="transparent")
        quadro.pack(fill="x", pady=(10, 6))
        ctk.CTkLabel(quadro, text=texto, font=FONTE_SECAO, text_color=COLOR_TEXTO,
                     anchor="w").pack(fill="x")
        if apoio:
            ctk.CTkLabel(quadro, text=apoio, font=FONTE_APOIO,
                         text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")

    CELULAS_BARRA = 18

    @classmethod
    def _barra_texto(cls, parte, maior, pct):
        """Barra proporcional ao primeiro colocado, com a fatia do total ao lado.

        A barra nao e escalada pela fatia do total de proposito: o lider leva
        28% e a cauda fica abaixo de 1%, entao a coluna inteira viraria vinte
        linhas com um quadradinho so. Escalada pelo lider, a distribuicao se le.
        O percentual ao lado continua sendo a fatia do total.
        """
        cheios = 0
        if parte > 0 and maior > 0:
            cheios = max(1, round(parte / maior * cls.CELULAS_BARRA))
        return ("█" * cheios + " " * (cls.CELULAS_BARRA - cheios)
                + f" {pct:.1f}%")

    def _tabelas_envios(self, master, resumo, eventos):
        total = resumo["notas"] or 1
        ranking = resumo["por_transportadora"][:self.LIMITE_RANKING_ENVIOS]
        resto = len(resumo["por_transportadora"]) - len(ranking)
        self._titulo_secao(
            master, "Ranking por transportadora",
            f"+ {resto} fora do top {self.LIMITE_RANKING_ENVIOS}." if resto > 0 else "")

        quadro = self.moldura_tabela(master)
        self.cabecalho_tabela(quadro, self.COLUNAS_RANKING_ENVIOS)
        maior = ranking[0][2] if ranking else 0
        for nome, disparos, notas, ultimo in ranking:
            self.linha_tabela(
                quadro, self.COLUNAS_RANKING_ENVIOS,
                [nome, contab.numero(disparos), contab.numero(notas),
                 self._barra_texto(notas, maior, notas / total * 100),
                 contab.texto_data(ultimo)],
                cores={2: COLOR_SIDEBAR, 3: COLOR_INFO}, destaque=(2,))

        mostrados = eventos[:self.LIMITE_DETALHE_ENVIOS]
        sobra = len(eventos) - len(mostrados)
        self._titulo_secao(
            master, "Disparos do recorte",
            f"Os {len(mostrados)} mais recentes de {contab.numero(len(eventos))}."
            if sobra > 0 else "")

        detalhe = self.moldura_tabela(master)
        self.cabecalho_tabela(detalhe, self.COLUNAS_DETALHE_ENVIOS)
        for ev in mostrados:
            self.linha_tabela(
                detalhe, self.COLUNAS_DETALHE_ENVIOS,
                [("⚠️ " if ev["pendente"] else "") + ev["data"], ev["hora"],
                 ev["transportadora"], contab.ROTULO_TIPO.get(ev["tipo"], ev["tipo"]),
                 ev["unidade"], contab.numero(ev["qtd_notas"]), ev["usuario"],
                 ev["destinatarios"] or self.SEM_RASTRO],
                cores={5: COLOR_SUCCESS,
                       7: COLOR_TEXTO if ev["destinatarios"] else COLOR_TEXTO_SUAVE},
                destaque=(5,), quebra=320)

    # --- RELATÓRIO HTML DA CONTABILIZAÇÃO ---
    def _figura_envios_base64(self, titulo, rotulos, valores, cor, horizontal=False):
        if not rotulos:
            return ""
        fig = Figure(figsize=(8, 4.2), dpi=100, facecolor=COLOR_CARD)
        ax = fig.add_subplot(111)
        ax.set_facecolor(COLOR_CARD)
        if horizontal:
            posicoes = np.arange(len(valores))
            ax.barh(posicoes, valores, color=cor, height=0.6)
            ax.set_yticks(posicoes)
            ax.set_yticklabels(rotulos, fontsize=9)
            ax.invert_yaxis()
            ax.grid(axis="x", color=COLOR_BORDA, linewidth=0.8)
            for i, valor in enumerate(valores):
                ax.text(valor, i, f"  {contab.numero(valor)}", va="center",
                        fontsize=9, fontweight="bold")
        else:
            barras = ax.bar(rotulos, valores, color=cor, width=0.55)
            ax.grid(axis="y", color=COLOR_BORDA, linewidth=0.8)
            for barra, valor in zip(barras, valores):
                ax.text(barra.get_x() + barra.get_width() / 2, barra.get_height(),
                        contab.numero(valor), ha="center", va="bottom",
                        fontsize=9, fontweight="bold")
        ax.set_title(titulo, fontsize=11, fontweight="bold", color=COLOR_TEXTO, pad=12)
        for lado in ("top", "right"):
            ax.spines[lado].set_visible(False)
        for lado in ("left", "bottom"):
            ax.spines[lado].set_color(COLOR_BORDA)
        ax.tick_params(colors=COLOR_TEXTO_SUAVE, length=0)
        ax.set_axisbelow(True)
        fig.tight_layout()
        return self.gerar_grafico_base64(fig)

    def _graficos_envios_base64(self, resumo):
        meses = resumo["por_mes"][-12:]
        topo = resumo["por_transportadora"][:10]
        unidades = resumo["por_unidade"][:8]
        tipos = resumo["por_tipo"]
        return {
            "mes": self._figura_envios_base64(
                "Notas por mês", [m[0] for m in meses], [m[2] for m in meses],
                COLOR_SIDEBAR),
            "transportadoras": self._figura_envios_base64(
                "Top 10 transportadoras (notas)", [t[0][:28] for t in topo],
                [t[2] for t in topo], COLOR_INFO, horizontal=True),
            "unidades": self._figura_envios_base64(
                "Notas por unidade", [u[0] for u in unidades],
                [u[2] for u in unidades], COLOR_SUCCESS),
            "tipos": self._figura_envios_base64(
                "Notas por tipo de disparo",
                [contab.ROTULO_CURTO.get(t[0], t[0]) for t in tipos],
                [t[2] for t in tipos],
                [contab.COR_TIPO.get(t[0], COLOR_SIDEBAR) for t in tipos]),
        }

    def acao_relatorio_envios(self):
        """Grava o relatório do recorte atual e abre no navegador."""
        resumo = getattr(self, "_resumo_envios", None)
        if not resumo or not resumo["disparos"]:
            messagebox.showwarning("Aviso", "Sem disparos no recorte escolhido.")
            return

        legenda = [contab.texto_periodo(*getattr(self, "_periodo_envios", (None, None)))]
        if self.var_envios_unidade.get() != self.TODAS_UNIDADES:
            legenda.append(self.var_envios_unidade.get())
        if self.var_envios_tipo.get() != self.TODOS_TIPOS:
            legenda.append(self.var_envios_tipo.get())

        try:
            pagina = contab.montar_html(
                resumo, "Contabilização de Envios", " · ".join(legenda),
                self._graficos_envios_base64(resumo), versao=VERSAO_APP)
            if not os.path.exists(PASTA_RELATORIOS_ENVIOS):
                os.makedirs(PASTA_RELATORIOS_ENVIOS)
            caminho = os.path.join(
                PASTA_RELATORIOS_ENVIOS,
                f"Envios_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html")
            with open(caminho, "w", encoding="utf-8") as arquivo:
                arquivo.write(pagina)
            os.startfile(caminho)
        except Exception as erro:
            messagebox.showerror("Erro", f"Falha ao gerar o relatório: {erro}")

    COLUNAS_TRACKING = (
        ("Transportadora", "Nome da transportadora, usado para agrupar os e-mails."),
        (COLUNA_SITUACAO, "Status da entrega (ex.: Entregue - No Prazo, Em Tr\u00e2nsito)."),
        ("Prev. entrega", "Data prevista da entrega."),
        ("Remetente", "Nome ou CNPJ da filial; \u00e9 por ele que a filial \u00e9 identificada."),
        ("Destino", "Cidade e estado de destino, usados para separar UFs."),
        ("NF", "N\u00famero da nota fiscal."),
        ("Dt. emi. (ou Emiss\u00e3o NF)", "Data de emiss\u00e3o da nota fiscal."),
    )

    COLUNAS_ENTREGAS_PLANILHA = (
        ("Transportadora", "Quem fez a entrega; \u00e9 por ela que o relat\u00f3rio agrupa."),
        (COLUNA_SITUACAO, "Precisa dizer \"Entregue\" e se foi no prazo ou fora dele."),
        ("Dt. ent.", "Data em que a entrega aconteceu; \u00e9 o filtro do dia."),
        ("Remetente", "Nome ou CNPJ da filial, que identifica a unidade."),
    )

    COLUNAS_XML = (
        ("NF", "N\u00famero da nota fiscal pendente."),
        ("Pedido", "N\u00famero do pedido."),
        ("Remetente", "Nome e CNPJ do remetente."),
        ("Destinat\u00e1rio", "Nome e CNPJ do destinat\u00e1rio."),
        ("Tomador", "Nome e CNPJ do tomador."),
        ("Transportador", "Nome da transportadora que vai receber a cobran\u00e7a."),
        ("Origem", "Local de origem (ex.: Viana/ES)."),
        ("Destino", "Local de destino."),
        ("Valor total (R$)", "Valor total da nota."),
        ("Peso (KG)", "Peso da mercadoria."),
        ("Qtd Vol (UN)", "Quantidade de volumes."),
        ("Emiss\u00e3o", "Data de emiss\u00e3o da nota fiscal."),
    )

    def _lista_colunas(self, master, colunas):
        """Nome da coluna e o que ela significa, lado a lado."""
        grade = ctk.CTkFrame(master, fg_color="transparent")
        grade.pack(fill="x")
        grade.grid_columnconfigure(0, weight=0, minsize=190)
        grade.grid_columnconfigure(1, weight=1)
        for i, (nome, desc) in enumerate(colunas):
            ctk.CTkLabel(grade, text=nome, font=FONTE_ROTULO, text_color=COLOR_TEXTO,
                         anchor="w").grid(row=i, column=0, sticky="w", pady=3)
            ctk.CTkLabel(grade, text=desc, font=FONTE_APOIO,
                         text_color=COLOR_TEXTO_SUAVE, anchor="w",
                         justify="left", wraplength=520).grid(
                row=i, column=1, sticky="ew", pady=3)

    def show_modelos(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Modelos de Importa\u00e7\u00e3o")

        scroll = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=(0, 4))

        c1 = self.cartao(scroll, 1, "Planilha principal (tracking e dashboards)",
                         "Sem estas colunas, os pain\u00e9is de envio e os relat\u00f3rios n\u00e3o fecham.")
        self._lista_colunas(c1, self.COLUNAS_TRACKING)

        c2 = self.cartao(scroll, 2, "Planilha de cobran\u00e7a de XML (CTE)",
                         "Usada s\u00f3 na tela de Cobran\u00e7a XML CTE.")
        self._lista_colunas(c2, self.COLUNAS_XML)

        c3 = self.cartao(scroll, 3, "Planilha de entregas do dia",
                         "Usada na tela Entregas do Dia, que monta a imagem do grupo.")
        self._lista_colunas(c3, self.COLUNAS_ENTREGAS_PLANILHA)

    # --- TELA: COBRANÇA XML CTE ---
    def painel_log(self, master, linha):
        """Area de log padrao, identica nas telas que disparam e-mail."""
        quadro = ctk.CTkFrame(master, fg_color=COLOR_CARD, corner_radius=12,
                              border_width=1, border_color=COLOR_BORDA)
        quadro.grid(row=linha, column=0, sticky="ew", pady=(4, 0))
        ctk.CTkLabel(quadro, text="Log de operações", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(
            fill="x", padx=18, pady=(10, 3))
        caixa = ctk.CTkTextbox(quadro, height=96, fg_color=COLOR_SUPERFICIE,
                               text_color=COLOR_TEXTO, font=FONTE_MONO,
                               border_width=0)
        caixa.pack(fill="x", padx=18, pady=(0, 12))
        caixa.configure(state="disabled")
        return caixa

    def show_painel_xml(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Cobrança de Arquivos XML CTE")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(1, weight=0)

        passos = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        passos.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        # --- 1. planilha ---
        c1 = self.cartao(passos, 1, "Importar a planilha de pendências",
                         "A filial é identificada pelo CNPJ que estiver no arquivo.")
        linha1 = ctk.CTkFrame(c1, fg_color="transparent")
        linha1.pack(fill="x")
        self.btn_upload_xml = ctk.CTkButton(
            linha1, text="📂  Escolher arquivo...", font=FONTE_CORPO,
            height=38, width=200, fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
            command=self.acao_upload_xml)
        self.btn_upload_xml.pack(side="left")
        self.lbl_arquivo_xml = ctk.CTkLabel(
            linha1, text="Nenhuma planilha carregada.", font=FONTE_APOIO,
            text_color=COLOR_TEXTO_SUAVE, anchor="w")
        self.lbl_arquivo_xml.pack(side="left", padx=14)

        # --- 2. destinatarios ---
        c2 = self.cartao(passos, 2, "Conferir os destinatários",
                         "O EDI recebe a cobrança; o time da filial entra em cópia.")
        grade = ctk.CTkFrame(c2, fg_color="transparent")
        grade.pack(fill="x")
        grade.grid_columnconfigure(0, weight=1)
        grade.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(grade, text="E-mail EDI (destinatário)", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
            row=0, column=0, sticky="w", pady=(0, 4))
        ctk.CTkLabel(grade, text="E-mails em cópia", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
            row=0, column=1, sticky="w", padx=(12, 0), pady=(0, 4))

        self.entry_email_edi = ctk.CTkEntry(
            grade, placeholder_text="edi@transportadora.com.br", height=34,
            font=FONTE_CORPO, border_color=COLOR_BORDA)
        self.entry_email_edi.grid(row=1, column=0, sticky="ew")
        self.entry_cc_xml = ctk.CTkEntry(
            grade, placeholder_text="nome@fotus.com.br; outro@fotus.com.br",
            height=34, font=FONTE_CORPO, border_color=COLOR_BORDA)
        self.entry_cc_xml.grid(row=1, column=1, sticky="ew", padx=(12, 0))

        # --- 3. disparo ---
        c3 = self.cartao(passos, 3, "Disparar as cobranças",
                         "Uma cobrança por transportador, com as NFs pendentes dele.")
        self.btn_disparar_xml_lote = ctk.CTkButton(
            c3, text="🚀  Disparar todas as pendências",
            font=("Segoe UI Semibold", 14), height=44,
            fg_color=COLOR_SUCCESS, hover_color="#1E8449",
            state="disabled", command=self.acao_disparar_xml)
        self.btn_disparar_xml_lote.pack(fill="x")

        ctk.CTkFrame(c3, height=1, fg_color=COLOR_BORDA).pack(fill="x", pady=16)
        ctk.CTkLabel(c3, text="Ou envie para um transportador específico",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").pack(fill="x", pady=(0, 8))

        linha3 = ctk.CTkFrame(c3, fg_color="transparent")
        linha3.pack(fill="x")
        self.opt_transp_individual_xml = ctk.CTkOptionMenu(
            linha3, values=["Carregue a planilha..."], width=300, height=36,
            font=FONTE_CORPO, fg_color="#44546F", button_color="#374661")
        self.opt_transp_individual_xml.pack(side="left")
        self.btn_disparar_individual_xml = ctk.CTkButton(
            linha3, text="Enviar", font=FONTE_CORPO, height=36, width=120,
            fg_color="transparent", border_width=1, border_color=COLOR_SIDEBAR,
            text_color=COLOR_SIDEBAR, hover_color="#E4EAF4",
            state="disabled", command=self.acao_disparar_individual_xml)
        self.btn_disparar_individual_xml.pack(side="left", padx=10)

        self.txt_log_operacoes = self.painel_log(self.main_frame, 1)

        if self.df_xml is not None:
            self.log(f"♻️ Planilha de XML restaurada da memória ({len(self.df_xml)} registros).")
            self.lbl_arquivo_xml.configure(
                text=f"{len(self.df_xml)} registros · {self.filial_xml} em memória.",
                text_color=COLOR_SUCCESS)
            self.btn_disparar_xml_lote.configure(state="normal")
            self.btn_disparar_individual_xml.configure(state="normal")
            transps = sorted(list(self.df_xml['Transportador'].unique()))
            self.opt_transp_individual_xml.configure(values=transps)
            if transps:
                self.opt_transp_individual_xml.set(transps[0])

        self.entry_cc_xml.delete(0, "end")
        if self.filial_xml:
            sigla = self.filial_xml.split(" - ")[0]
            self.entry_cc_xml.insert(0, self.config_times.get(sigla, ""))

    def acao_upload_xml(self):
        f = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if not f: return
        try:
            df = pd.read_excel(f)
            df.columns = [c.strip() for c in df.columns]
            
            if 'Transportador' not in df.columns:
                messagebox.showerror("Erro", "Coluna 'Transportador' não encontrada na planilha.")
                return
                
            self.filial_xml = "Geral"
            if 'Remetente' in df.columns:
                remetentes_unicos = df['Remetente'].dropna().astype(str).unique()
                encontrou = False
                for r in remetentes_unicos:
                    r_limpo = self.limpar_cnpj(r)
                    for cnpj_key, nome_filial in MAPA_FILIAIS.items():
                        if cnpj_key in r_limpo:
                            self.filial_xml = nome_filial
                            encontrou = True
                            break
                    if encontrou: break
            
            self.df_xml = df
            
            novas_transp_adicionadas = self._sincronizar_novas_transportadoras(df['Transportador'].unique())

            transps = sorted(list(df['Transportador'].unique()))
            self.opt_transp_individual_xml.configure(values=transps)
            if transps:
                self.opt_transp_individual_xml.set(transps[0])

            self.btn_disparar_xml_lote.configure(state="normal")
            self.btn_disparar_individual_xml.configure(state="normal")

            self.log(f"✅ Planilha de XML carregada: {len(df)} registros. Filial detectada: {self.filial_xml}.")
            self._avisar_sem_contato(transps, self.filial_xml)
            # Confirmacao no proprio passo 1, como no painel de disparo: o log
            # fica no rodape e o usuario precisa ver ali que o arquivo entrou.
            if hasattr(self, "lbl_arquivo_xml"):
                self.lbl_arquivo_xml.configure(
                    text=f"{len(df)} registros · {self.filial_xml} · {len(transps)} transportadores",
                    text_color=COLOR_SUCCESS)

            sigla = self.filial_xml.split(" - ")[0]
            self.entry_cc_xml.delete(0, "end")
            self.entry_cc_xml.insert(0, self.config_times.get(sigla, ""))

            if novas_transp_adicionadas > 0:
                resp = messagebox.askyesno("Novas Transportadoras", f"Foram detectadas {novas_transp_adicionadas} novas transportadoras sem e-mail cadastrado.\nDeseja preencher os e-mails agora na tela de Gestão de Contatos?")
                if resp:
                    self.show_cadastro()
                    return
        except Exception as e: 
            messagebox.showerror("Erro", f"Falha ao ler planilha: {str(e)}")

    def gerar_html_cobranca_xml(self, transportadora, df_pendencias):
        df_copy = df_pendencias.copy()
        if 'Emissão' in df_copy.columns:
            df_copy['Emissão_dt'] = parse_datas(df_copy['Emissão']).dt.normalize()
            hoje = pd.Timestamp.now().normalize()
            df_copy['QUANTIDADE DIAS PENDENTE'] = (
                (hoje - (df_copy['Emissão_dt'] + pd.Timedelta(days=1))).dt.days
            ).fillna(0).clip(lower=0).astype(int)
            emissao_fallback = df_copy['Emissão'].where(df_copy['Emissão'].notna(), '').astype(str)
            df_copy['EMISSÃO NF'] = df_copy['Emissão_dt'].dt.strftime('%d/%m/%Y').fillna(emissao_fallback)
        else:
            df_copy['QUANTIDADE DIAS PENDENTE'] = 0
            df_copy['EMISSÃO NF'] = ''
            
        def abbreviar_remetente(r):
            r_limpo = self.limpar_cnpj(r)
            for cnpj_key, nome_filial in MAPA_FILIAIS.items():
                if cnpj_key in r_limpo:
                    sigla = nome_filial.split(' - ')[0]
                    return f"FOTUS {sigla}"
            return str(r)[:15] + "..." if len(str(r)) > 15 else str(r)
            
        if 'Remetente' in df_copy.columns:
            df_copy['Remetente'] = df_copy['Remetente'].apply(abbreviar_remetente)
            
        colunas_esperadas = ['Remetente', 'NF', 'EMISSÃO NF', 'Destino', 'QUANTIDADE DIAS PENDENTE']
        colunas_exibir = [c for c in colunas_esperadas if c in df_copy.columns]
        
        if 'QUANTIDADE DIAS PENDENTE' in df_copy.columns:
            df_copy = df_copy[df_copy['QUANTIDADE DIAS PENDENTE'] > 5]
            if df_copy.empty: return None
            df_copy = df_copy.sort_values(by='QUANTIDADE DIAS PENDENTE', ascending=False)
            
        tabela_html = df_copy[colunas_exibir].to_html(index=False)
        edi = str(self.entry_email_edi.get() or "").strip()

        # Sem o endereco do EDI a frase saia truncada - "para o nosso e-mail
        # do EDI: para que os mesmos sejam..." - e o transportador ficava sem
        # saber para onde mandar o XML. O disparo ja barra esse caso; aqui o
        # texto ainda assim se sustenta sozinho.
        if edi:
            destino = ("diretamente para o nosso e-mail do EDI: "
                       f"<b><a href=\"mailto:{edi}\">{edi}</a></b>")
        else:
            destino = "em resposta a este e-mail"

        return self.montar_email_transportadora(
            "Solicitação de Arquivos XML (CTEs)",
            [
                f"Olá, equipe <b>{transportadora}</b>,",
                "Gostaríamos de solicitar o envio dos arquivos "
                "<b>XML referentes aos CTEs</b> das notas relacionadas abaixo.",
                "Por gentileza, pedimos a padronização e envio dos arquivos "
                f"{destino} para que os mesmos sejam devidamente "
                "parametrizados em nosso sistema.",
            ],
            tabela_html, self.filial_xml, AREA_XML)

    def _edi_preenchido(self):
        """Barra o disparo de XML sem o endereco do EDI.

        E o unico dado que o e-mail precisa e que nao vem da planilha: sem
        ele o transportador recebe o pedido sem saber para onde responder.
        """
        if str(self.entry_email_edi.get() or "").strip():
            return True
        messagebox.showwarning(
            "Falta o e-mail do EDI",
            "Preencha o e-mail do EDI antes de disparar.\n\n"
            "É o endereço para onde o transportador deve mandar os XMLs; "
            "sem ele o pedido sai sem destino.")
        self.log("⛔ Disparo de XML cancelado: e-mail do EDI em branco.")
        return False

    def acao_disparar_xml(self):
        if self.df_xml is None: return
        if not self._edi_preenchido(): return
        df = self.df_xml
        
        escolhidas = self.escolher_transportadoras(
            "Cobrança de XML: quem vai ser cobrado",
            self._pares_para_escolha(df, "Transportador"), filial=self.filial_xml)
        if not escolhidas:
            self.log("⏹️ Disparo de XML cancelado.")
            return

        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")

        count = 0

        email_cc = self.tratar_emails(self.entry_cc_xml.get())

        for t in escolhidas:
            email_to = self.emails_da_transportadora(t, self.filial_xml)
            df_t = df[df['Transportador'] == t]
            corpo = self.gerar_html_cobranca_xml(t, df_t)
            if not corpo: continue
            try:
                if not email_to: continue
                outlook = win32.Dispatch('Outlook.Application')
                mail = outlook.CreateItem(0)
                self._adicionar_destinatarios(mail, email_to, 1)
                if email_cc:
                    self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                mail.Subject = f"Pendência de Arquivo XML (CTE) - {t} ({self.filial_xml}) - {datetime.now().strftime('%d/%m/%Y')}"
                
                self.anexar_logo(mail)
                    
                mail.HTMLBody = corpo
                mail.Send()
                self.registrar_historico(
                    t, len(df_t), filial=self.filial_xml, tipo=contab.TIPO_XML,
                    destinatarios=self._texto_destinatarios(email_to, email_cc))
                self.log(f"✅ E-mail XML enviado para {t}.")
                count += 1
                self.update()
                time.sleep(5)
            except Exception as e:
                self.log(f"❌ Falha ao enviar para {t}: {str(e)}")
        self.log(f"🚀 Disparo em lote concluído. {count} e-mails enviados.")
        messagebox.showinfo("Disparo Concluído", f"{count} e-mails de cobrança XML enviados.")

    def acao_disparar_individual_xml(self):
        target = self.opt_transp_individual_xml.get()
        if not target or target == "Carregue a planilha...": return
        if not self._edi_preenchido(): return
        df = self.df_xml
        df_target = df[df['Transportador'] == target]
        if df_target.empty: return
        
        resp = messagebox.askyesno("Confirmar Disparo Individual", f"Deseja enviar cobrança XML APENAS para {target}?")
        if not resp: return

        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")
        
        email_to = self.emails_da_transportadora(target, self.filial_xml)
        email_cc = self.tratar_emails(self.entry_cc_xml.get())
        
        corpo = self.gerar_html_cobranca_xml(target, df_target)
        if not corpo:
            messagebox.showinfo("Aviso", f"Não há notas com mais de 5 dias de pendência para {target}.")
            return
            
        try:
            if not email_to:
                messagebox.showwarning("Aviso", "Transportador sem e-mail cadastrado.")
                return
            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)
            self._adicionar_destinatarios(mail, email_to, 1)
            if email_cc: self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
            mail.Subject = f"Pendência de Arquivo XML (CTE) - {target} ({self.filial_xml}) - {datetime.now().strftime('%d/%m/%Y')}"
            
            self.anexar_logo(mail)
                
            mail.HTMLBody = corpo
            mail.Send()
            # A tela de XML tem filial propria, detectada na planilha, e ela
            # pode nao ser a filial em foco no topo do app. Sem passar isto o
            # disparo entrava na Contabilizacao pela unidade errada.
            self.registrar_historico(
                target, len(df_target), filial=self.filial_xml, tipo=contab.TIPO_XML,
                destinatarios=self._texto_destinatarios(email_to, email_cc))
            self.log(f"✅ E-mail XML individual enviado para {target}.")
            messagebox.showinfo("Sucesso", f"Enviado para {target}!")
        except Exception as e:
            self.log(f"❌ Falha ao enviar individual para {target}: {str(e)}")
            messagebox.showerror("Erro", str(e))

    # ------------------------------------------------------------------
    # Relatorio diario de entregas
    # ------------------------------------------------------------------
    COLUNAS_ENTREGAS = (("Unidade", 3, "w"), ("Cidade no cabeçalho", 3, "w"),
                        ("DACTEs no mês", 2, "e"),
                        # Peso 2 nos dois: com a coluna de DACTEs a mais, o
                        # peso 1 cortava o "N" de "No prazo" no cabecalho.
                        ("Entregas", 2, "e"), ("No prazo", 2, "e"),
                        ("Fora do prazo", 2, "e"), ("% no prazo", 2, "e"),
                        # Peso 4: os dois botoes da linha somam ~216 px e com
                        # peso 3 o "Abrir" saia cortado na borda da coluna.
                        ("Imagem do dia", 4, "e"))

    def show_relatorio_entregas(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Entregas do Dia")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(1, weight=0)

        passos = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        passos.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        # --- 1. planilha do dia ---
        c1 = self.cartao(passos, 1, "Importar as entregas do dia",
                         "Pode escolher mais de um arquivo. A unidade sai do CNPJ do remetente.")
        linha1 = ctk.CTkFrame(c1, fg_color="transparent")
        linha1.pack(fill="x")
        self.btn_upload_entregas = ctk.CTkButton(
            linha1, text="📂  Escolher arquivo(s)...", font=FONTE_CORPO,
            height=38, width=210, fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
            command=self.acao_importar_entregas)
        self.btn_upload_entregas.pack(side="left")
        self.lbl_arquivo_entregas = ctk.CTkLabel(
            linha1, text="Nenhuma planilha carregada.", font=FONTE_APOIO,
            text_color=COLOR_TEXTO_SUAVE, anchor="w")
        self.lbl_arquivo_entregas.pack(side="left", padx=14)

        # --- 2. dia, meta e conferencia ---
        c2 = self.cartao(passos, 2, "Conferir o dia, a meta e as unidades",
                         "Entram só as linhas entregues na data escolhida.")
        filtros = ctk.CTkFrame(c2, fg_color="transparent")
        filtros.pack(fill="x")

        ctk.CTkLabel(filtros, text="Dia das entregas", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(0, 8))
        self.entry_data_entregas = ctk.CTkEntry(
            filtros, width=120, height=34, font=FONTE_CORPO,
            border_color=COLOR_BORDA, justify="center")
        self.entry_data_entregas.insert(0, self.texto_data_entregas)
        self.entry_data_entregas.pack(side="left")
        self.entry_data_entregas.bind("<Return>", lambda _e: self.atualizar_previa_entregas())
        self.entry_data_entregas.bind("<FocusOut>", lambda _e: self.atualizar_previa_entregas())

        self.botao_secundario(filtros, "Hoje", lambda: self._definir_dia_entregas(0),
                              largura=64).pack(side="left", padx=(8, 0))
        self.botao_secundario(filtros, "Ontem", lambda: self._definir_dia_entregas(1),
                              largura=72).pack(side="left", padx=6)

        ctk.CTkLabel(filtros, text="Meta no prazo", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(22, 8))
        self.entry_meta_entregas = ctk.CTkEntry(
            filtros, width=64, height=34, font=FONTE_CORPO,
            border_color=COLOR_BORDA, justify="center")
        self.entry_meta_entregas.insert(0, self.texto_meta_entregas)
        self.entry_meta_entregas.pack(side="left")
        self.entry_meta_entregas.bind("<Return>", lambda _e: self.atualizar_previa_entregas())
        self.entry_meta_entregas.bind("<FocusOut>", lambda _e: self.atualizar_previa_entregas())
        ctk.CTkLabel(filtros, text="%", font=FONTE_CORPO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(4, 0))

        ctk.CTkCheckBox(
            filtros, text="Sem filtrar por data", variable=self.var_entregas_todas,
            font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE, checkbox_width=18,
            checkbox_height=18, fg_color=COLOR_SIDEBAR, hover_color=COLOR_BTN_HOVER,
            command=self.atualizar_previa_entregas).pack(side="left", padx=(22, 0))

        self.quadro_previa_entregas = ctk.CTkFrame(c2, fg_color="transparent")
        self.quadro_previa_entregas.pack(fill="x", pady=(14, 0))

        # --- barra fixa: a acao principal nunca fica abaixo da dobra ---
        # Com oito unidades a tabela empurraria o botao para fora da tela, e o
        # usuario teria de rolar para fazer a unica coisa que a tela faz.
        barra = self.barra(self.main_frame)
        barra.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        dentro = ctk.CTkFrame(barra, fg_color="transparent")
        dentro.pack(fill="x", padx=18, pady=12)

        self.btn_gerar_entregas = ctk.CTkButton(
            dentro, text="Gerar as imagens do dia", font=("Segoe UI Semibold", 14),
            height=42, width=260, fg_color=COLOR_SUCCESS, hover_color="#1E8449",
            state="disabled", command=self.acao_gerar_relatorios_entregas)
        self.btn_gerar_entregas.pack(side="left")
        self.botao_secundario(dentro, "Copiar todas", self.acao_copiar_todas_entregas,
                              largura=130).pack(side="left", padx=10)
        self.botao_secundario(dentro, "📁  Abrir pasta", self.acao_abrir_pasta_entregas,
                              largura=150).pack(side="left")
        self.lbl_status_entregas = ctk.CTkLabel(
            dentro, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w")
        self.lbl_status_entregas.pack(side="left", fill="x", expand=True)

        if self.df_entregas is not None:
            self.lbl_arquivo_entregas.configure(
                text=f"{len(self.df_entregas)} linhas · {self.origem_entregas}",
                text_color=COLOR_SUCCESS)
        self.atualizar_previa_entregas(invalidar=False)

    def _definir_dia_entregas(self, dias_atras):
        dia = date.today() - timedelta(days=dias_atras)
        self.entry_data_entregas.delete(0, "end")
        self.entry_data_entregas.insert(0, dia.strftime("%d/%m/%Y"))
        self.var_entregas_todas.set(False)
        self.atualizar_previa_entregas()

    def _dia_e_meta(self):
        """Le a data e a meta digitadas. Devolve (data, meta, erro)."""
        meta = 90.0
        texto_meta = self.entry_meta_entregas.get().strip().replace(",", ".")
        if texto_meta:
            try:
                meta = max(0.0, min(float(texto_meta), 100.0))
            except ValueError:
                return None, 90.0, f"Meta inválida: \"{texto_meta}\". Use um número de 0 a 100."
        self.texto_meta_entregas = self.entry_meta_entregas.get().strip()

        if self.var_entregas_todas.get():
            return None, meta, None
        texto = self.entry_data_entregas.get().strip()
        self.texto_data_entregas = texto
        try:
            return datetime.strptime(texto, "%d/%m/%Y").date(), meta, None
        except ValueError:
            return None, meta, f"Data inválida: \"{texto}\". Use o formato DD/MM/AAAA."

    def _guardar_cidades_digitadas(self):
        """Passa para a memoria o que estiver nos campos de cidade."""
        for sigla, entry in getattr(self, "entries_cidade_entregas", {}).items():
            try:
                if entry.winfo_exists():
                    self.cidades_unidades[sigla] = entry.get().strip()
            except Exception:
                pass

    def _status_entregas(self, mensagem, cor=None):
        if hasattr(self, "lbl_status_entregas") and self.lbl_status_entregas.winfo_exists():
            self.lbl_status_entregas.configure(text=mensagem,
                                               text_color=cor or COLOR_TEXTO_SUAVE)

    def acao_importar_entregas(self):
        arquivos = filedialog.askopenfilenames(
            title="Planilha de entregas do dia",
            filetypes=[("Planilhas", "*.xlsx *.xls *.csv"), ("Todos", "*.*")])
        if not arquivos:
            return
        try:
            df = rel_entregas.ler_planilhas(list(arquivos))
        except Exception as e:
            self._status_entregas(f"Não consegui ler a planilha: {e}", COLOR_ERROR)
            messagebox.showerror("Erro", f"Não consegui ler a planilha:\n{e}")
            return

        self.df_entregas = df
        self.origem_entregas = (os.path.basename(arquivos[0]) if len(arquivos) == 1
                                else f"{len(arquivos)} arquivos")
        self.lbl_arquivo_entregas.configure(
            text=f"{len(df)} linhas · {self.origem_entregas}", text_color=COLOR_SUCCESS)
        self.atualizar_previa_entregas()

    def atualizar_previa_entregas(self, invalidar=True):
        """Reapura e redesenha a conferencia.

        `invalidar` apaga as imagens ja geradas: mudar o dia ou a meta torna
        o que esta em disco um retrato de outra apuracao.
        """
        if not hasattr(self, "quadro_previa_entregas") or \
                not self.quadro_previa_entregas.winfo_exists():
            return
        if invalidar:
            self.imagens_entregas = {}
        # A cidade digitada tem de sobreviver ao redesenho. Sem isto, sair do
        # campo ja reconstroi a tabela e o texto recem-digitado some - e o
        # clique no botao de gerar e exatamente o que tira o foco do campo.
        self._guardar_cidades_digitadas()
        for widget in self.quadro_previa_entregas.winfo_children():
            widget.destroy()
        self.entries_cidade_entregas = {}

        if self.df_entregas is None:
            ctk.CTkLabel(self.quadro_previa_entregas,
                         text="Importe a planilha do dia para ver o resumo por unidade.",
                         font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                         anchor="w").pack(fill="x")
            self.btn_gerar_entregas.configure(state="disabled")
            return

        dia, meta, erro = self._dia_e_meta()
        if erro:
            self._aviso_previa_entregas(erro)
            return

        self.relatorios_entregas, avisos = rel_entregas.apurar(
            self.df_entregas, data=dia, mapa_filiais=MAPA_FILIAIS,
            cidades=self.cidades_unidades, meta=meta)

        if not self.relatorios_entregas:
            self._aviso_previa_entregas(" ".join(avisos) or "Nada a apurar nesta data.")
            return

        quadro = self.moldura_tabela(self.quadro_previa_entregas)
        self.cabecalho_tabela(quadro, self.COLUNAS_ENTREGAS)
        for rel in self.relatorios_entregas:
            self._linha_previa_entregas(quadro, rel, meta)

        total = sum(r["entregas"] for r in self.relatorios_entregas)
        quando = dia.strftime("%d/%m/%Y") if dia else "todas as datas do arquivo"
        rodape = f"{total} entregas em {len(self.relatorios_entregas)} unidade(s) · {quando}"
        if avisos:
            rodape += " · " + " ".join(avisos)
        ctk.CTkLabel(self.quadro_previa_entregas, text=rodape, font=FONTE_APOIO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w",
                     wraplength=1000, justify="left").pack(fill="x", pady=(6, 0))
        self.btn_gerar_entregas.configure(state="normal")

    def _linha_previa_entregas(self, quadro, rel, meta):
        linha = self._linha_grade(quadro, self.COLUNAS_ENTREGAS, COLOR_CARD)
        ctk.CTkLabel(linha, text=rel["unidade"], font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO, anchor="w").grid(
            row=0, column=0, sticky="ew", padx=14, pady=7)

        entry = ctk.CTkEntry(linha, height=30, font=FONTE_APOIO,
                             border_color=COLOR_BORDA)
        entry.insert(0, self.cidades_unidades.get(rel["sigla"], ""))
        entry.grid(row=0, column=1, sticky="ew", padx=14, pady=7)
        self.entries_cidade_entregas[rel["sigla"]] = entry

        # Travessao quando nao deu para apurar: um zero pareceria um mes sem
        # nenhuma emissao, que e coisa muito diferente.
        dactes = rel.get("dactes_mes")
        valores = ("—" if dactes is None else f"{dactes:,}".replace(",", "."),
                   rel["entregas"], rel["no_prazo"], rel["fora"],
                   f"{rel['pct']:.1f}%".replace(".", ","))
        cores = (COLOR_TEXTO_SUAVE, COLOR_TEXTO, COLOR_SIDEBAR,
                 COLOR_ERROR if rel["fora"] else COLOR_TEXTO_SUAVE,
                 COLOR_SUCCESS if rel["pct"] >= meta else COLOR_ACCENT)
        for i, (valor, cor) in enumerate(zip(valores, cores)):
            ctk.CTkLabel(linha, text=str(valor), font=FONTE_ROTULO, text_color=cor,
                         anchor="e").grid(row=0, column=2 + i, sticky="ew",
                                          padx=14, pady=7)

        acoes = ctk.CTkFrame(linha, fg_color="transparent")
        acoes.grid(row=0, column=7, sticky="e", padx=14, pady=5)
        caminho = self.imagens_entregas.get(rel["sigla"])
        if caminho:
            ctk.CTkButton(acoes, text="Copiar imagem", font=FONTE_APOIO, height=30,
                          width=124, fg_color=COLOR_SIDEBAR,
                          hover_color=COLOR_BTN_HOVER,
                          command=lambda c=caminho, r=rel:
                              self.acao_copiar_imagem_entregas(c, r)).pack(side="left")
            self.botao_secundario(
                acoes, "Abrir", lambda c=caminho: self.acao_abrir_imagem_entregas(c),
                largura=76).pack(side="left", padx=(8, 0))
        else:
            ctk.CTkLabel(acoes, text="ainda não gerada", font=FONTE_APOIO,
                         text_color=COLOR_TEXTO_SUAVE).pack(side="left")
        ctk.CTkFrame(quadro, height=1, fg_color=COLOR_BORDA).pack(fill="x")

    def _aviso_previa_entregas(self, mensagem):
        """Mostra no lugar da tabela o motivo de nao haver o que apurar."""
        self.relatorios_entregas = []
        ctk.CTkLabel(self.quadro_previa_entregas, text=mensagem, font=FONTE_APOIO,
                     text_color=COLOR_ERROR, anchor="w", wraplength=1000,
                     justify="left").pack(fill="x")
        self.btn_gerar_entregas.configure(state="disabled")

    def acao_gerar_relatorios_entregas(self):
        if not self.relatorios_entregas:
            return
        self._guardar_cidades_digitadas()
        self.salvar_json(ARQUIVO_UNIDADES, self.cidades_unidades)

        dia = self.relatorios_entregas[0]["data"] or date.today()
        pasta = os.path.join(PASTA_RELATORIOS, dia.strftime("%Y-%m-%d"))
        geradas = {}
        try:
            for rel in self.relatorios_entregas:
                rel["cidade"] = self.cidades_unidades.get(rel["sigla"], "")
                caminho = os.path.join(pasta, rel_entregas.nome_do_arquivo(rel))
                rel_entregas.desenhar(rel, caminho)
                geradas[rel["sigla"]] = caminho
        except Exception as e:
            self._status_entregas(f"Falha ao gerar a imagem: {e}", COLOR_ERROR)
            messagebox.showerror("Erro", f"Falha ao gerar a imagem:\n{e}")
            return

        self.imagens_entregas = geradas
        self.atualizar_previa_entregas(invalidar=False)

        # Gerar e copiar sao o mesmo gesto no fim do dia: a imagem existe para
        # ir ao grupo. Copiando aqui, o caminho inteiro vira importar, gerar e
        # colar - sem passar de unidade em unidade.
        copiadas = self.acao_copiar_todas_entregas(silencioso=True)
        recado = (f"{len(geradas)} imagem(ns) gerada(s) · pasta de "
                  f"{dia.strftime('%d/%m/%Y')}")
        if copiadas:
            recado += " · já copiadas: cole no grupo com Ctrl+V"
        self._status_entregas(recado, COLOR_SUCCESS)

    def acao_copiar_todas_entregas(self, silencioso=False):
        """Poe todas as imagens do dia na area de transferencia, como arquivos.

        Um Ctrl+V no WhatsApp ou no Teams anexa as unidades todas de uma vez.
        `silencioso` e para quando ja houve recado de quem chamou.
        """
        caminhos = [self.imagens_entregas.get(r["sigla"])
                    for r in self.relatorios_entregas]
        caminhos = [c for c in caminhos if c]
        if not caminhos:
            if not silencioso:
                self._status_entregas("Gere as imagens do dia primeiro.", COLOR_ACCENT)
            return 0
        try:
            total = rel_entregas.copiar_arquivos_para_area_de_transferencia(caminhos)
        except Exception as e:
            if not silencioso:
                self._status_entregas(f"Não consegui copiar as imagens: {e}",
                                      COLOR_ERROR)
                messagebox.showerror("Erro", f"Não consegui copiar as imagens:\n{e}")
            return 0
        if not silencioso:
            self._status_entregas(
                f"{total} imagem(ns) copiada(s). Cole no grupo com Ctrl+V.",
                COLOR_SUCCESS)
        return total

    def acao_copiar_imagem_entregas(self, caminho, rel):
        try:
            rel_entregas.copiar_para_area_de_transferencia(caminho)
            self._status_entregas(
                f"{rel['titulo']} copiada. É só colar no grupo (Ctrl+V).", COLOR_SUCCESS)
        except Exception as e:
            self._status_entregas(f"Não consegui copiar a imagem: {e}", COLOR_ERROR)
            messagebox.showerror("Erro", f"Não consegui copiar a imagem:\n{e}")

    def acao_abrir_imagem_entregas(self, caminho):
        try:
            os.startfile(caminho)
        except Exception as e:
            messagebox.showerror("Erro", f"Não consegui abrir o arquivo:\n{e}")

    def acao_abrir_pasta_entregas(self):
        pasta = PASTA_RELATORIOS
        if self.imagens_entregas:
            pasta = os.path.dirname(next(iter(self.imagens_entregas.values())))
        try:
            os.makedirs(pasta, exist_ok=True)
            os.startfile(pasta)
        except Exception as e:
            messagebox.showerror("Erro", f"Não consegui abrir a pasta:\n{e}")

if __name__ == "__main__":
    # O splash fica de pe ate a janela existir e estar desenhada. Fechando antes,
    # como era feito, sobra um intervalo em que nada aparece na tela e o app
    # parece ter morrido. O finally garante que uma falha na construcao nao
    # deixe a imagem orfa na frente de tudo.
    atualizar_splash("Iniciando...")
    try:
        app = AppLogistica()
        app.update_idletasks()
    finally:
        fechar_splash()

    app.mainloop()