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
import calendar
import shutil
import sys
import time
from contextlib import contextmanager
from PIL import Image
from supabase_sync import SupabaseSync
import importador_transportadoras as imp_transp
import cadastro_transportadoras as cad_transp
import comprovantes as comp
import carga_unidades as carga
import cobranca_financeira as fin
import orientacoes_faturamento as orient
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
ARQUIVO_CONFIG = os.path.join(DIR_DADOS, "db_config_times.json")
ARQUIVO_COMPROVANTES = os.path.join(DIR_DADOS, "db_comprovantes.json")
ARQUIVO_CONFIG_APP = os.path.join(DIR_DADOS, "db_config_app.json")
# Edicoes de contato que ainda nao chegaram ao banco. Ver
# _registrar_pendencia_contato: sem esta fila, o que e salvo com o Supabase
# fora do ar some na sincronizacao seguinte.
ARQUIVO_PENDENCIAS = os.path.join(DIR_DADOS, "db_pendencias_contatos.json")
PASTA_DADOS = os.path.join(DIR_DADOS, "dados_filiais")
PASTA_BACKUP = os.path.join(DIR_DADOS, "backups_locais")
ARQUIVO_UNIDADES = os.path.join(DIR_DADOS, "db_unidades.json")
PASTA_RELATORIOS = os.path.join(DIR_DADOS, "relatorios_entregas")
PASTA_RELATORIOS_ENVIOS = os.path.join(DIR_DADOS, "relatorios_envios")
# As relacoes que vao anexadas na cobranca de fatura. Ficam em disco,
# e nao numa pasta temporaria: o Outlook le o arquivo depois do Send(),
# e uma pasta apagada no fim da funcao deixava o anexo vazio. O que
# passa de DIAS_ANEXO_FIN e limpo no proximo disparo.
PASTA_ANEXOS_FIN = os.path.join(DIR_DADOS, "relacoes_financeiro")
DIAS_ANEXO_FIN = 30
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
VERSAO_APP = "37.8"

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
AREA_FINANCEIRO = "Faturamento e Fechamento de Frete"

# Fechamento de fatura: o financeiro cobra em dois ritmos, e o texto do
# e-mail muda so na palavra e nas datas.
FECHAMENTO_QUINZENAL = fin.FECHAMENTO_QUINZENAL
FECHAMENTO_MENSAL = fin.FECHAMENTO_MENSAL
FECHAMENTOS = ((FECHAMENTO_QUINZENAL, "Quinzenal"), (FECHAMENTO_MENSAL, "Mensal"))
ROTULO_FECHAMENTO = dict(FECHAMENTOS)
VALOR_FECHAMENTO = {rotulo: valor for valor, rotulo in FECHAMENTOS}

AREA_PARAMETRIZACAO = "Integração e Parametrização de EDI"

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
# --- parametrizacao geral ---
# Pasta com os anexos que acompanham o e-mail. Os exemplos de arquivo EDI que
# vao aqui NAO sao os arquivos reais: aqueles traziam razao social e CNPJ de
# uma transportadora, numeros de CT-e e faturas com valor, banco e conta. O
# anexo serve para a TI do outro lado ver POSICAO DE CAMPO, e mandar a fatura
# de uma transportadora para outra seria vazamento de dado de terceiro.
PASTA_ANEXOS_PARAM = "anexos_parametrizacao"
ANEXOS_PARAM = (
    "Códigos SSW.pdf",
    "Lista de Ocorrências SSW.xlsx",
    "EdiProcedaOCOREN.pdf",
    "EdiProcedaDocCob.pdf",
    "Exemplo arquivo Ocoren.TXT",
    "Exemplo arquivo Ocoren.1.TXT",
    "Exemplo arquivo DOCCOB.TXT",
)

PARAM_GERAL = "geral"
PARAM_COMPROVANTE = "comprovante"
PARAM_BAIXA = "baixa"
MODALIDADES_PARAM = (
    (PARAM_GERAL, "Geral (transportador novo)"),
    (PARAM_COMPROVANTE, "Parametrização de Comprovantes"),
    (PARAM_BAIXA, "Parametrização de Baixa de Entregas"),
)
ROTULO_PARAM = dict(MODALIDADES_PARAM)
VALOR_PARAM = {rotulo: valor for valor, rotulo in MODALIDADES_PARAM}

# Os codigos que a transportadora precisa lancar, na ordem em que acontecem na
# viagem. Vieram da "Lista de Ocorrencias SSW" da propria operacao e foram
# conferidos contra os arquivos OCOREN de exemplo: la, o codigo 00 e o que a
# transportadora manda quando autoriza o CT-e, e o 01 quando entrega.
# Os codigos vao SEMPRE com dois digitos. No registro 342 do OCOREN o campo
# de ocorrencia ocupa duas posicoes fixas (colunas 29 e 30), e o nosso TMS so
# reconhece a ocorrencia nesse formato: "01" e entrega realizada, "1 " nao e
# nada. A planilha de referencia lista os numeros sem o zero ("0", "1", "10"),
# e foi dali que a tabela deste e-mail saiu errada na primeira versao.
LARGURA_CODIGO_OCOREN = 2
OCORRENCIAS_PARAM = (
    ("00", "Processo de Transporte já Iniciado",
     "CT-e autorizado: é o que abre o rastreio da carga no nosso TMS."),
    ("96", "Saída de Unidade",
     "A carga deixou a unidade de origem ou de passagem."),
    ("48", "Chegada em Unidade de Transbordo",
     "Parada intermediária, quando a carga troca de veículo ou de filial."),
    ("98", "Chegada na cidade ou filial de destino",
     "A carga chegou à praça de destino e entra na fila de entrega."),
    ("97", "Saída para Entrega",
     "O veículo saiu para entregar: é o aviso de que a entrega é hoje."),
    ("01", "Entrega Realizada Normalmente",
     "Dá baixa na entrega e encerra a contagem de prazo."),
    (OCOREN_COMPROVANTE, OCOREN_COMPROVANTE_DESCRICAO,
     "Anexa o comprovante digital ao CT-e. É o que encerra a cobrança."),
)

# O que cada modalidade cobra com mais forca. O e-mail lista todos os codigos
# de qualquer jeito - quem recebe precisa da tabela inteira para parametrizar
# uma vez so - mas os da modalidade saem em negrito e no texto de abertura.
CODIGOS_DA_MODALIDADE = {
    # No geral o negrito vai nos QUATRO marcos que a operacao nomeou: emissao
    # do CT-e, chegada na filial, entrega e comprovante. Os tres de
    # movimentacao (96, 48, 97) continuam na tabela, para a parametrizacao ser
    # feita de uma vez so, mas sem negrito - destacar os sete e o mesmo que
    # nao destacar nenhum.
    PARAM_GERAL: ("00", "98", "01", OCOREN_COMPROVANTE),
    PARAM_COMPROVANTE: (OCOREN_COMPROVANTE,),
    PARAM_BAIXA: ("00", "96", "48", "98", "97", "01"),
}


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
        self.config_times = self.carregar_json(ARQUIVO_CONFIG)
        # Edicoes de contato ainda nao confirmadas no banco. Ver
        # _registrar_pendencia_contato e _enviar_pendencias_contatos.
        self.pendencias_contatos = self._normalizar_pendencias(
            self.carregar_json(ARQUIVO_PENDENCIAS))
        self.supabase = SupabaseSync()
        
        self.df_atual = None
        self.filial_atual = "Geral"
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
        self.var_busca_transp = ctk.StringVar() # Variável para busca de contatos
        self.var_escopo_transp = ctk.StringVar(value=ESCOPO_GLOBAL)
        self.var_situacao_transp = ctk.StringVar(value=self.TODAS_SITUACOES)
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
        self.btn_param = self.criar_btn_menu("🔧   Parametrização", self.show_parametrizacao, master=self.menu_scroll)
        self.btn_fin = self.criar_btn_menu("💰   Cobranças Financeiras", self.show_cobranca_financeira, master=self.menu_scroll)

        self._secao_menu("ANÁLISE")
        self.btn_prev = self.criar_btn_menu("⏳   Gestão Preventiva", self.show_preventivo, master=self.menu_scroll)
        # Saiu de CADASTROS: deixou de ser uma lista de registros e passou a ser
        # a apuracao de quanto a operacao cobrou no periodo. O rotulo e curto
        # porque "Contabilizacao de Envios" nao cabe na largura da barra - o
        # titulo da tela traz o nome inteiro.
        self.btn_hist = self.criar_btn_menu("🧾   Contabilização", self.show_contabilizacao, master=self.menu_scroll)

        self._secao_menu("CADASTROS")
        self.btn_cad = self.criar_btn_menu("👥   Gestão Contatos", self.show_cadastro, master=self.menu_scroll)
        self.btn_modelos = self.criar_btn_menu("📚   Modelos de Planilha", self.show_modelos, master=self.menu_scroll)

        self._secao_menu("FERRAMENTAS")
        self.btn_teste = self.criar_btn_menu("🧪   Teste de E-mails", self.show_teste_emails, master=self.menu_scroll)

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

    def respiro(self, segundos=5):
        """Pausa entre dois envios, sem congelar a janela.

        O Outlook enfileira melhor quando os e-mails nao saem em rajada, e
        por isso existe a pausa. O problema nunca foi esperar, foi COMO: um
        `time.sleep` para o laco de eventos do Tk, e a janela deixa de
        redesenhar, nao aceita rolagem e o Windows a marca como "nao
        respondendo". Num lote de dez e-mails eram cinquenta segundos assim,
        bem no momento em que a pessoa mais quer ver o andamento.

        A espera continua a mesma; o que muda e que ela vai fatiada, e a cada
        fatia a interface processa o que estiver na fila.

        Tudo aqui dentro e protegido, e de proposito: estas chamadas ficam
        dentro do `try` de cada envio, entao uma falha nesta pausa cairia no
        `except` do laco e abortaria o restante do lote. Ja aconteceu - a
        primeira versao usava time.monotonic() e so o primeiro e-mail saiu.
        Uma pausa que da errado nao pode cancelar um disparo.
        """
        fatia = 0.05
        for _ in range(max(int(segundos / fatia), 0)):
            try:
                self.update()
                time.sleep(fatia)
            except Exception:
                # Janela fechada no meio do lote, ou relogio substituido.
                return

    @contextmanager
    def montagem_rapida(self, container):
        """Tira o container da tela enquanto ele e preenchido, e devolve no fim.

        Cada widget que entra num container visivel faz o Tk recalcular o
        tamanho de tudo que ja esta ali. Num CTkScrollableFrame isso custa
        ainda mais caro, porque a area de rolagem e refeita a cada vez: nas
        medidas deste projeto, 60 linhas com um seletor cada custaram 6,0s
        montadas na tela contra 1,2s montadas fora dela - a mesma tela, 80%
        mais rapida, porque o recalculo passa de um por widget para um no fim.

        Nao muda uma linha do que e criado, so a ordem: enche primeiro,
        mostra depois. Sai pelo `finally` para que uma falha no meio da
        montagem nao deixe a tela sem o container.
        """
        # Quem recebe os widgets costuma ser o miolo de um CTkScrollableFrame,
        # e esse miolo vive dentro de um canvas: grid_remove e pack_forget nao
        # valem nele. Subimos ate o primeiro ancestral que o pack ou o grid
        # conhecem - na pratica a area de rolagem do proprio scrollable.
        #
        # Ja tentamos esconder a area de conteudo inteira, que em laboratorio
        # pareceu melhor (0,93s contra 1,44s). No app e muito pior: devolver o
        # painel inteiro obriga o Tk a remedir tudo que esta nele, graficos
        # inclusive, e a Parametrizacao saltou de 2,7s para 11,2s. O recorte
        # pequeno ganha justamente por ser pequeno.
        alvo, gerente = container, ""
        for _ in range(5):
            try:
                gerente = alvo.winfo_manager()
            except Exception:
                gerente = ""
            if gerente in ("grid", "pack") or alvo.master is None:
                break
            alvo = alvo.master

        info = None
        try:
            if gerente == "grid":
                # grid_remove guarda as opcoes de posicao; grid() as devolve.
                alvo.grid_remove()
            elif gerente == "pack":
                # pack_forget esquece tudo, entao as opcoes vao na mao.
                info = alvo.pack_info()
                alvo.pack_forget()
            # Quem entra no `with` recebe o container que pediu, nunca o
            # ancestral que escondemos: e nele que os widgets sao criados.
            yield container
        finally:
            try:
                if gerente == "grid":
                    alvo.grid()
                elif gerente == "pack" and info is not None:
                    alvo.pack(**info)
            except Exception:
                pass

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

    def _backup_seguranca(self, arquivo, novo=None):
        """Guarda uma copia do arquivo antes de sobrescreve-lo com dados remotos.

        Com `novo`, nao gasta uma vaga quando o conteudo que vai entrar e
        igual ao que ja esta no disco - o caso de longe mais comum, porque a
        sincronizacao roda a cada disparo e quase sempre traz exatamente o
        mesmo cadastro. Sem esse corte, as dez vagas se esgotavam num turno de
        trabalho e a copia que guardava a edicao perdida ja tinha saido da
        pasta quando alguem notava a falta.
        """
        if not os.path.exists(arquivo):
            return
        if novo is not None:
            try:
                with open(arquivo, "r", encoding="utf-8") as atual:
                    if atual.read() == json.dumps(novo, indent=4):
                        return
            except (OSError, ValueError):
                pass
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

            # Mantem apenas os backups mais recentes DESTE arquivo.
            #
            # O padrao precisa casar o carimbo, e nao qualquer sufixo: um nome
            # base e prefixo do outro, entao "db_transportadoras_*.json"
            # casava tambem "db_transportadoras_unidade_<carimbo>.json". Como
            # o digito do carimbo vem antes da letra "u" na ordem alfabetica,
            # as copias do cadastro global ficavam todas na cabeca da lista e
            # eram as primeiras a ser apagadas - inclusive a que acabara de
            # ser criada. Resultado: a pasta tinha 10 copias do arquivo por
            # unidade e NENHUMA do cadastro global, justo o arquivo que esta
            # protecao existe para salvar.
            padrao = os.path.join(PASTA_BACKUP, f"{base}_[0-9]*_[0-9]*_[0-9]*.json")
            marca = re.compile(re.escape(base) + r"_\d{8}_\d{6}_\d{3}\.json$")
            antigos = sorted(c for c in glob.glob(padrao)
                             if marca.match(os.path.basename(c)))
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

    # --- EDICOES DE CONTATO AINDA NAO CONFIRMADAS NO BANCO ---
    #
    # A sincronizacao adota o cadastro do banco INTEIRO: o dicionario local e
    # substituido pelo que veio de la. Enquanto o historico tinha o marcador
    # "pendente" para o que nao subiu, os contatos nao tinham nada - entao uma
    # edicao salva com o Supabase fora do ar (ou que falhou por qualquer outro
    # motivo) era revertida sem aviso na sincronizacao seguinte. O usuario via
    # "Salvo Localmente", e minutos depois o e-mail antigo estava de volta.
    #
    # Aqui o que vale e sempre o ultimo valor digitado para aquela chave, entao
    # basta guardar esse valor - nao e preciso uma fila de operacoes.
    @staticmethod
    def _normalizar_pendencias(dados):
        """Garante as tres gavetas, mesmo com arquivo ausente ou corrompido."""
        dados = dados if isinstance(dados, dict) else {}
        return {
            "global": dict(dados.get("global") or {}),
            "unidade": {str(s): dict(v or {})
                        for s, v in (dados.get("unidade") or {}).items()},
            "times": dict(dados.get("times") or {}),
            # config_app nao guarda so parametro: guarda endereco de e-mail de
            # verdade - faturamento da filial, EDI, time financeiro, time do
            # SSW. E a metade "filiais" da queixa.
            "config_app": dict(dados.get("config_app") or {}),
        }

    def _ha_pendencias_contatos(self):
        pend = getattr(self, "pendencias_contatos", None) or {}
        return bool(pend.get("global") or pend.get("times")
                    or pend.get("config_app")
                    or any(pend.get("unidade", {}).values()))

    def _registrar_pendencia_contato(self, tipo, nome, emails, sigla=None):
        """Guarda uma edicao que nao chegou ao banco, para a proxima tentativa."""
        pend = self.pendencias_contatos
        if tipo == "global":
            pend["global"][str(nome)] = str(emails or "")
        elif tipo == "times":
            pend["times"][str(sigla)] = str(emails or "")
        elif tipo == "config_app":
            pend["config_app"][str(nome)] = str(emails or "")
        else:
            pend["unidade"].setdefault(str(sigla), {})[str(nome)] = str(emails or "")
        self.salvar_json(ARQUIVO_PENDENCIAS, pend)

    def _enviar_config_app(self, chave, valor):
        """Grava um parametro no banco e enfileira se nao conseguir.

        Varios desses parametros sao enderecos de e-mail, e a sincronizacao
        adota o config_app remoto inteiro. Sem a fila, um endereco de
        faturamento salvo com a rede instavel voltava ao valor antigo sozinho
        - e a tela ainda prometia que ele "sobe na proxima sincronizacao".
        """
        if not self.supabase.is_configured():
            return True
        if self.supabase.salvar_config_app(chave, valor):
            self._baixar_pendencia_contato("config_app", [chave])
            return True
        self._registrar_pendencia_contato("config_app", chave, valor)
        return False

    def _baixar_pendencia_contato(self, tipo, nomes, sigla=None):
        """Tira da fila o que acabou de subir com sucesso."""
        pend = self.pendencias_contatos
        alvo = (pend["global"] if tipo == "global"
                else pend["times"] if tipo == "times"
                else pend["config_app"] if tipo == "config_app"
                else pend["unidade"].get(str(sigla)) or {})
        mudou = False
        for nome in nomes:
            if str(nome) in alvo:
                del alvo[str(nome)]
                mudou = True
        if mudou:
            self.salvar_json(ARQUIVO_PENDENCIAS, pend)

    def _enviar_pendencias_contatos(self):
        """Sobe o que ficou para tras. Devolve True se algo subiu agora.

        Roda ANTES das leituras da sincronizacao: assim o banco ja responde
        com a edicao incluida, e nao e preciso remendar o cache depois. O que
        nao conseguir subir continua na fila e e reaplicado sobre o cadastro
        remoto, para a tela nao voltar ao valor antigo.
        """
        if not self._ha_pendencias_contatos():
            return False

        pend = self.pendencias_contatos
        enviou = False

        if pend["global"] and self.supabase.migrar_transportadoras(pend["global"]):
            enviou = True
            pend["global"] = {}

        por_unidade = {s: v for s, v in pend["unidade"].items() if v}
        if por_unidade and self.supabase.migrar_transportadoras_unidade(por_unidade):
            enviou = True
            pend["unidade"] = {}

        if pend["times"] and self.supabase.migrar_config_times(pend["times"]):
            enviou = True
            pend["times"] = {}

        # config_app vai chave a chave: nao ha envio em lote para ela, e o que
        # falhar de novo continua na fila.
        if pend["config_app"]:
            restantes = {}
            for chave, valor in pend["config_app"].items():
                if self.supabase.salvar_config_app(chave, valor):
                    enviou = True
                else:
                    restantes[chave] = valor
            pend["config_app"] = restantes

        if enviou:
            self.salvar_json(ARQUIVO_PENDENCIAS, pend)
            self.log("☁️ Edições de contato pendentes enviadas ao Supabase.")
        return enviou

    def _reaplicar_pendencias_contatos(self):
        """Poe de volta, sobre o cadastro vindo do banco, o que ainda nao subiu.

        Sem isto a tela mostraria o valor antigo ate a rede voltar, e quem
        editou concluiria - com razao - que o aplicativo perdeu a alteracao.
        """
        if not self._ha_pendencias_contatos():
            return
        pend = self.pendencias_contatos
        for nome, emails in pend["global"].items():
            self.dados_transportadoras[nome] = emails
        for sigla, por_nome in pend["unidade"].items():
            for nome, emails in (por_nome or {}).items():
                self.dados_transportadoras_unidade.setdefault(sigla, {})[nome] = emails
        for sigla, emails in pend["times"].items():
            self.config_times[sigla] = emails
        for chave, valor in pend["config_app"].items():
            self.config_app[chave] = valor
        self.invalidar_grupos_transp()
        self.recarregar_indice_unidade()
        self.log("⚠️ Há edições de contato que ainda não subiram ao banco. "
                 "Elas valem nesta máquina e sobem na próxima sincronização.")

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
        # Vira True se alguma SUBIDA falhar: a funcao nao pode devolver
        # sucesso so porque as leituras funcionaram. O disparo chama esta
        # funcao e escreve "sincronizados em tempo real" com base no retorno.
        falhou_subida = False
        # Antes de qualquer leitura: o que foi editado aqui e nao chegou ao
        # banco sobe agora. Na ordem inversa, a leitura traria o cadastro sem
        # a edicao e o passo seguinte a sobrescreveria.
        self._enviar_pendencias_contatos()

        transps = self.supabase.carregar_transportadoras()
        if transps is not None:
            if not transps and self.dados_transportadoras:
                if self.supabase.migrar_transportadoras(self.dados_transportadoras):
                    self.log(f"☁️ Supabase sem transportadoras: {len(self.dados_transportadoras)} contatos locais enviados.")
                else:
                    # NAO enfileira o cadastro inteiro aqui. A fila guarda
                    # EDICOES ("este contato ficou assim"); despejar nela as
                    # centenas de linhas do cache transformaria esta maquina
                    # na dona do banco, reescrevendo tudo a cada sincronizacao
                    # e apagando o que outra maquina tivesse cadastrado. A
                    # semeadura se repete sozinha: a condicao que a disparou
                    # (banco vazio) continua valendo na proxima volta.
                    falhou_subida = True
                    self.log("⚠️ Não consegui enviar os contatos locais ao Supabase. "
                             "Tento de novo na próxima sincronização.")
            else:
                self._backup_seguranca(ARQUIVO_DB, transps)
                self.dados_transportadoras = transps
                self.salvar_json(ARQUIVO_DB, self.dados_transportadoras)
                self.invalidar_grupos_transp()
                # Grafias da mesma empresa que levam a contatos diferentes
                # fazem a edicao parecer que "nao pegou". Avisa uma vez por
                # sincronizacao, sem decidir nada sozinho.
                self._avisar_grafias_divergentes()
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
                else:
                    # Mesma razao do cadastro global: a semeadura se repete sozinha.
                    falhou_subida = True
                    self.log("⚠️ Não consegui enviar os contatos por unidade ao Supabase. "
                             "Tento de novo na próxima sincronização.")
            elif por_unidade:
                self._backup_seguranca(ARQUIVO_DB_UNIDADE, por_unidade)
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
                self._backup_seguranca(ARQUIVO_COMPROVANTES, pedidos)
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
                # Guarda copia antes de adotar o remoto: aqui moram enderecos
                # de e-mail de verdade (faturamento, EDI, financeiro, SSW), e
                # este era o unico bloco da sincronizacao sem rede de seguranca.
                self._backup_seguranca(ARQUIVO_CONFIG_APP, parametros)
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
                    # Idem: semeadura nao e edicao, nao entra na fila.
                    falhou_subida = True
                    self.log("⚠️ Não consegui enviar os times de CC ao Supabase. "
                             "Tento de novo na próxima sincronização.")
            else:
                self._backup_seguranca(ARQUIVO_CONFIG, times)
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
                self._backup_seguranca(ARQUIVO_HISTORICO, pendentes + hist)
                # O que ainda nao subiu continua na frente da lista, marcado,
                # ate conseguir subir. A tela avisa quando ha pendencia.
                self.historico_envios = pendentes + hist
                self.salvar_json(ARQUIVO_HISTORICO, self.historico_envios)
            ok_algum = True

        # O que nao conseguiu subir volta a valer por cima do cadastro remoto.
        # Sem isto a edicao sumiria da tela ate a rede voltar.
        self._reaplicar_pendencias_contatos()

        # Marca a hora mesmo quando deu errado: assim uma rede fora do ar nao
        # faz cada troca de tela esperar o timeout de novo. Quem precisa do dado
        # quentinho chama com forcar e passa direto por esta marca.
        self._sinc_em = time.time()
        # Sucesso de verdade e: as leituras funcionaram E nada ficou por subir.
        # Antes bastava a LEITURA ter dado certo para a funcao devolver True, e
        # o disparo entao anunciava "contatos sincronizados em tempo real"
        # mesmo com a gravacao tendo falhado.
        ok_algum = ok_algum and not falhou_subida and not self._ha_pendencias_contatos()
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
                self.invalidar_sinc()
                self.opt_filial.configure(values=["Nenhuma"])
                self.opt_filial.set("Nenhuma")
                self.df_atual = None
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

    def _avisar_grafias_divergentes(self):
        """Avisa quando duas grafias do MESMO nome levam a contatos diferentes.

        Nao decide por ninguem: qual das listas esta certa so quem cuida do
        contato sabe, e unir na marra mandaria cobranca para a caixa errada.
        Mas ficar calado e justamente o que fazia a edicao "nao pegar": o
        disparo usa a grafia que veio na carga, e a irma pode ter outro
        contato. A tela "Unificar nomes semelhantes" resolve em um clique.
        """
        def assinatura(emails):
            if cad_transp.eh_unidade_remetente(emails):
                return cad_transp.DESTINO_UNIDADE
            return ";".join(sorted(e.lower()
                                   for e in cad_transp.enderecos(emails)))

        por_chave = {}
        for nome, emails in (self.dados_transportadoras or {}).items():
            valor = assinatura(emails)
            if valor:
                por_chave.setdefault(
                    imp_transp.normalizar_nome(nome), set()).add(valor)

        divergentes = sorted(k for k, v in por_chave.items() if len(v) > 1)
        if not divergentes:
            return 0
        amostra = ", ".join(divergentes[:3])
        if len(divergentes) > 3:
            amostra += f" e mais {len(divergentes) - 3}"
        self.log(f"⚠️ {len(divergentes)} transportadora(s) com grafias que levam "
                 f"a contatos DIFERENTES: {amostra}.")
        self.log("   O disparo usa a grafia que vier na carga, então o e-mail "
                 "pode sair para a lista antiga.")
        self.log("   Resolva em Gestão de Contatos → “Unificar nomes semelhantes”.")
        return len(divergentes)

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
        # winfo_exists, e nao so hasattr: trocar de tela destroi os widgets do
        # Painel, mas o atributo continua apontando para o objeto morto, e
        # hasattr segue dizendo que sim. Ler dele levanta TclError - e, como
        # isto roda no meio do laco de envio, o disparo inteiro morria sem
        # mandar nada. O cartao financeiro ja fazia a checagem certa.
        campo = getattr(self, "entry_cc", None)
        if campo is not None and campo.winfo_exists():
            partes.append(campo.get())
        return self.unir_emails(*partes)

    def copia_da_cobranca_xml(self, sigla=None):
        """Quem entra em cópia na cobrança de XML, pela regra do atraso.

        O time sai do CADASTRO, não do campo da tela: com várias unidades
        carregadas o campo mostra só a primeira, e sem isto o CT-e do GO
        sairia com o time do ES em cópia.
        """
        partes = [self.emails_do_time(sigla or self.sigla_filial(self.filial_xml))]
        # Mesma armadilha do widget destruido: ver copia_da_cobranca.
        campo = getattr(self, "entry_cc_xml", None)
        if campo is not None and campo.winfo_exists():
            partes.append(campo.get())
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
                
                self.filial_atual = escolha
                self.opt_filial.set(escolha)
                messagebox.showinfo("Sucesso", f"Dados de {escolha} carregados!")
            except Exception as e: 
                messagebox.showerror("Erro", str(e))

    def acao_upload(self):
        arquivos = filedialog.askopenfilenames(
            title="Planilhas de rastreamento (uma ou várias unidades)",
            filetypes=[("Planilhas", "*.xlsx *.xls *.csv"), ("Todos", "*.*")])
        if not arquivos:
            return
        try:
            self.log(f"--- LENDO {len(arquivos)} ARQUIVO(S) ---")
            lidos = []
            for caminho in arquivos:
                parte = carga.ler_um(caminho)
                lidos.append(parte)
                self.log(f"   {os.path.basename(caminho)}: {len(parte)} registros")
            df = carga.juntar(lidos)
            if df.empty:
                self.log("Nenhuma linha nas planilhas escolhidas.")
                return

            tem_prev = processar_datas_tracking(df, usar_data_filtro_existente=False)
            if not tem_prev:
                self.log("Aviso: Sem 'Prev. entrega'.")

            if 'Destino' in df.columns: 
                df['UF'] = df['Destino'].apply(self.extrair_uf_segura)
            else: 
                df['UF'] = "N/A"

            df['Status_Padrao'] = df.apply(self.padronizar_status, axis=1)

            # A unidade sai LINHA A LINHA, e nao do primeiro remetente que
            # casa com o mapa: uma exportacao com duas unidades dentro ia
            # inteira para a filial da primeira linha, e a cobranca saia em
            # nome da unidade errada, com o time errado em copia.
            self.dfs_unidades, resumo = carga.separar(df, MAPA_FILIAIS)
            self.df_atual = df

            novas_transp_adicionadas = 0
            if 'Transportadora' in df.columns:
                novas_transp_adicionadas = self._sincronizar_novas_transportadoras(df['Transportadora'].unique())

            # Cada unidade vai para a SUA chave, em disco e no banco: e assim
            # que o menu de filiais salvas e o cache seguem valendo quando a
            # carga traz varias de uma vez.
            for unidade, fatia in self.dfs_unidades.items():
                self._salvar_filial_cache_e_supabase(unidade, fatia)
                self.log(f"   {unidade}: {len(fatia)} registros salvos.")

            # A filial em foco e a maior da carga, e serve so para os campos
            # que ainda falam de uma unidade. O disparo nao depende dela:
            # ele percorre self.dfs_unidades.
            self.filial_atual = next(iter(self.dfs_unidades), "Geral (Sem CNPJ)")

            self.opt_filial.configure(values=["Nenhuma"] + self.listar_filiais_salvas())
            self.opt_filial.set(self.filial_atual)

            cond1 = df['Situação'].astype(str).str.contains("Fora do prazo", case=False, na=False)
            cond2 = df['Situação'].astype(str).str.contains("Trânsito", case=False, na=False)
            pendentes = df[cond1 & cond2]['Transportadora'].unique()
            lista_pendentes = sorted(list(pendentes))
            self.opt_transp_individual.configure(values=lista_pendentes)
            if lista_pendentes:
                self.opt_transp_individual.set(lista_pendentes[0])

            self.log(f"{len(self.dfs_unidades)} unidade(s) salva(s).")
            self.btn_disparar.configure(state="normal")
            self.btn_disparar_individual.configure(state="normal")
            # O aviso de "sem contato" e por UNIDADE, e nao pela carga
            # inteira: a mesma transportadora pode ter contato no ES e nenhum
            # no PA, e um aviso global esconderia a unidade descoberta.
            for unidade, fatia in self.dfs_unidades.items():
                pend_unidade = self._pendentes_de(fatia)
                if pend_unidade is not None and not pend_unidade.empty:
                    self._avisar_sem_contato(
                        pend_unidade['Transportadora'].unique(), unidade)
            # Confirmacao no proprio passo 1: o log fica no rodape e o usuario
            # precisa saber ali mesmo o que entrou e em quantas unidades.
            if hasattr(self, "lbl_arquivo"):
                self.lbl_arquivo.configure(
                    text=(carga.texto_do_resumo(resumo, len(arquivos))
                          + f" · {len(pendentes)} transportadora(s) com pendência"),
                    text_color=COLOR_SUCCESS)
            
            sigla = self.filial_atual.split(" - ")[0]
            if sigla in self.config_times:
                self.opt_filial_painel.set(sigla)
                # O campo de copia NAO e pre-preenchido com o time da
                # filial. O time ja entra sozinho no envio, lido do
                # cadastro (ver copia_da_cobranca). Preenchendo aqui, o
                # texto virava uma COPIA CONGELADA do cadastro: quem
                # fosse removido da Gestao de Contatos continuava em
                # copia, porque seu endereco seguia escrito no campo - e
                # numa carga de varias unidades o time da primeira
                # filial entrava em copia no e-mail de todas as outras.
                # O campo fica livre para acrescimos pontuais.
                self.entry_cc.delete(0, "end")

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

    def gerar_html_cobranca(self, transportadora, df_pendencias, unidade=None):
        """O corpo da cobrança de atraso. `unidade` manda; sem ela, a em foco.

        Com várias unidades carregadas a mesma transportadora recebe um
        e-mail por unidade. Se o remetente e o rodapé saíssem da filial em
        foco, todos sairiam em nome da maior unidade da carga.
        """
        unidade = unidade or self.filial_atual
        df_sorted = df_pendencias.sort_values(by='Dias em Atraso', ascending=False).copy()
        if 'Prev. entrega' in df_sorted.columns:
            dt_prev = parse_datas(df_sorted['Prev. entrega'])
            df_sorted['Prev. entrega'] = dt_prev.dt.strftime('%d/%m/%Y').fillna('')

        sigla = self.sigla_filial(unidade)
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
            tabela_html, unidade, AREA_COBRANCA)

    def gerar_html_preventivo(self, transportadora, df_prev, unidade=None):
        """O corpo do preventivo. `unidade` manda; sem ela, a filial em foco."""
        unidade = unidade or self.filial_atual
        df_sorted = df_prev.copy()
        if 'Prev. entrega' in df_sorted.columns:
            df_sorted['_Prev_dt'] = parse_datas(df_sorted['Prev. entrega'])
            df_sorted = df_sorted.sort_values(by='_Prev_dt', ascending=True)
            df_sorted['Prev. entrega'] = df_sorted['_Prev_dt'].dt.strftime('%d/%m/%Y').fillna('')
            
        sigla = self.sigla_filial(unidade)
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
            tabela_html, unidade, AREA_PREVENTIVO)

    # --- FUNÇÕES DE DISPARO ---
    @staticmethod
    def _pendentes_de(df):
        """As linhas em trânsito e fora do prazo - as que se cobram."""
        if df is None or df.empty or 'Situação' not in df.columns:
            return None if df is None else df.iloc[0:0]
        situacao = df['Situação'].astype(str)
        return df[situacao.str.contains("Fora do prazo", case=False, na=False)
                  & situacao.str.contains("Trânsito", case=False, na=False)]

    def fatias_xml(self):
        """{unidade: fatia} do que a tela de XML tem carregado."""
        fatias = getattr(self, "dfs_xml", None)
        if fatias:
            return dict(fatias)
        if self.df_xml is None or self.df_xml.empty:
            return {}
        return {self.filial_xml: self.df_xml}

    def por_unidade(self, df):
        """{unidade: fatia} de um recorte já filtrado.

        A marca vem da importação (carga.COLUNA_UNIDADE), gravada linha a
        linha. Recorte sem a marca é de uma filial só - carregada do cache
        pelo menu - e vira um grupo único, que é o comportamento de antes.
        """
        if df is None or df.empty:
            return {}
        if carga.COLUNA_UNIDADE not in df.columns:
            return {self.filial_atual: df}
        fatias = {}
        for unidade in df[carga.COLUNA_UNIDADE].dropna().unique():
            fatias[str(unidade)] = df[df[carga.COLUNA_UNIDADE] == unidade]
        return fatias or {self.filial_atual: df}

    def fatias_carregadas(self):
        """{unidade: df} do que está na tela, de todas as unidades.

        Quem importou pela tela tem self.dfs_unidades. Quem puxou uma filial
        do cache pelo menu tem só o df_atual - e aí a carga é aquela unidade
        única, que é exatamente o comportamento de antes.
        """
        fatias = getattr(self, "dfs_unidades", None)
        if fatias:
            return fatias
        if self.df_atual is None:
            return {}
        return {self.filial_atual: self.df_atual}

    def _pendencias_por_unidade(self, alvo=None):
        """{unidade: pendências} de tudo que está carregado.

        `alvo` restringe a uma transportadora. Unidade sem nada a cobrar não
        entra: o laço do disparo não precisa saber que ela existe.
        """
        por_unidade = {}
        for unidade, fatia in self.fatias_carregadas().items():
            if fatia is not None and 'Dias em Atraso' not in fatia.columns:
                fatia['Dias em Atraso'] = 0
            pend = self._pendentes_de(fatia)
            if pend is None or pend.empty:
                continue
            if alvo is not None:
                pend = pend[pend['Transportadora'].astype(str) == alvo]
                if pend.empty:
                    continue
            por_unidade[unidade] = pend
        return por_unidade

    def acao_disparar(self):
        if not self.fatias_carregadas():
            return
        self.log(">>> Iniciando Disparo em Lote...")
        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos e histórico sincronizados em tempo real via Supabase.")

        pendentes_por_unidade = self._pendencias_por_unidade()
        if not pendentes_por_unidade:
            self.log("Nada a cobrar: nenhuma linha em trânsito e fora do prazo.")
            messagebox.showinfo("Sem pendências",
                                "Nenhuma linha em trânsito e fora do prazo.")
            return

        # A escolha é por NOME, e não por nome e unidade: quem dispara decide
        # QUEM cobrar; o ONDE sai da própria planilha. A conta mostrada é a
        # soma das unidades, para a lista não repetir a mesma empresa.
        total_por_transp = {}
        for pend in pendentes_por_unidade.values():
            for nome, qtd in self._pares_para_escolha(pend, "Transportadora"):
                total_por_transp[nome] = total_por_transp.get(nome, 0) + qtd
        varias = len(pendentes_por_unidade) > 1
        escolhidas = self.escolher_transportadoras(
            "Cobrança de atraso: quem vai ser cobrado",
            sorted(total_por_transp.items(), key=lambda par: par[0].upper()),
            aviso=(f"{len(pendentes_por_unidade)} unidades carregadas. Quem "
                   "tem pendência em mais de uma recebe um e-mail por "
                   "unidade, com o time daquela unidade em cópia."
                   if varias else ""))
        if not escolhidas:
            self.log("⏹️ Disparo cancelado.")
            return

        count = 0
        force = self.var_force_send.get()
        for unidade, pend in pendentes_por_unidade.items():
            if varias:
                self.log(f"--- {unidade} ---")
            # Contato e cópia saem da UNIDADE da fatia, não da filial em foco:
            # a mesma transportadora atende o PA com uma equipe e as demais
            # com outra, e quem acompanha é o time da unidade que despachou.
            email_cc = self.copia_da_cobranca(self.sigla_filial(unidade))
            for t in escolhidas:
                df_t = pend[pend['Transportadora'].astype(str) == t]
                if df_t.empty:
                    continue
                if not force and self.verificar_envio_hoje(t, filial=unidade):
                    self.log(f"⏹️ Pulei {t} (Já enviado hoje por {unidade}).")
                    continue
                email_to = self.emails_da_transportadora(t, unidade)
                if not email_to:
                    self.log(f"⚠️ Pulei {t}: Sem e-mail cadastrado em {unidade}.")
                    continue
                corpo = self.gerar_html_cobranca(t, df_t, unidade)
                try:
                    outlook = win32.Dispatch('Outlook.Application')
                    mail = outlook.CreateItem(0)
                    self._adicionar_destinatarios(mail, email_to, 1)
                    self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                    mail.Subject = f"Pendência de Entrega - {t} ({unidade}) - {datetime.now().strftime('%d/%m/%Y')}"
                    self.anexar_logo(mail)
                    mail.HTMLBody = corpo
                    mail.Send()
                    self.registrar_historico(
                        t, len(df_t), filial=unidade,
                        destinatarios=self._texto_destinatarios(email_to, email_cc))
                    self.log(f"✅ Enviado: {t} ({len(df_t)} notas · {unidade})")
                    count += 1
                    self.respiro()
                except Exception as e:
                    self.log(f"❌ Erro ao enviar para {t} ({unidade}): {e}")
        self.log(f"--- FIM: {count} enviados. ---")
        messagebox.showinfo(
            "Disparo Concluído",
            f"{count} e-mail(s) enviado(s) em "
            f"{len(pendentes_por_unidade)} unidade(s).")

    def acao_disparar_individual(self):
        target = self.opt_transp_individual.get()
        if not target or target == "Carregue a planilha...": return
        self.log(f">>> Disparo Individual: {target}")
        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")

        # Uma fatia por unidade, igual ao disparo em lote: a transportadora
        # escolhida pode ter pendência em mais de uma, e um e-mail só sairia
        # em nome da filial em foco, com as notas das outras dentro.
        por_unidade = self._pendencias_por_unidade(alvo=target)
        if not por_unidade:
            self.log(f"⚠️ Sem pendências para {target}.")
            return

        total = sum(len(d) for d in por_unidade.values())
        # O e-mail sai direto, sem passar pelo rascunho do Outlook. Antes a
        # janela aberta era a confirmacao; sem ela, um clique errado no menu
        # manda cobranca para a transportadora e nao ha como voltar atras.
        if not messagebox.askyesno(
                "Confirmar disparo individual",
                f"Enviar a cobrança de {total} nota(s) para {target}?\n\n"
                f"{len(por_unidade)} e-mail(s), um por unidade: "
                f"{', '.join(por_unidade)}.\n\n"
                f"O e-mail é enviado na hora, sem abrir rascunho."):
            return

        enviados = 0
        for unidade, df_target in por_unidade.items():
            email_to = self.emails_da_transportadora(target, unidade)
            if not email_to:
                self.log(f"⚠️ Sem e-mail para {target} em {unidade}.")
                continue
            corpo = self.gerar_html_cobranca(target, df_target, unidade)
            try:
                outlook = win32.Dispatch('Outlook.Application')
                mail = outlook.CreateItem(0)
                self._adicionar_destinatarios(mail, email_to, 1)
                email_cc = self.copia_da_cobranca(self.sigla_filial(unidade))
                self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                mail.Subject = f"Pendência de Entrega - {target} ({unidade}) - {datetime.now().strftime('%d/%m/%Y')}"
                self.anexar_logo(mail)
                mail.HTMLBody = corpo
                mail.Send()
                self.registrar_historico(
                    target, len(df_target), filial=unidade,
                    destinatarios=self._texto_destinatarios(email_to, email_cc))
                self.log(f"✅ Enviado: {target} ({len(df_target)} notas · {unidade})")
                enviados += 1
            except Exception as e:
                self.log(f"❌ Erro ao enviar para {target} ({unidade}): {e}")
        if enviados:
            messagebox.showinfo(
                "Disparo individual",
                f"{enviados} e-mail(s) enviado(s) para {target}.")

    # --- TELA 1: PAINEL ---
    def quebrar_na_largura(self, rotulo, margem=8):
        """Faz o texto quebrar na largura real do pai, e não num valor fixo.

        Um wraplength fixo não serve: o mesmo cartão mede 600px na coluna da
        Gestão de Contatos e 1300px numa tela inteira, e o px(900) que estava
        espalhado pelas telas estourava a borda nas janelas menores - a frase
        terminava no meio de uma palavra.
        """
        def ajustar(evento, _lbl=rotulo):
            largura = max(evento.width - margem, 200)
            # Só reconfigura quando muda: configurar a cada <Configure>
            # realimenta o próprio evento e a tela entra em laço.
            if _lbl.cget("wraplength") != largura:
                _lbl.configure(wraplength=largura)
        rotulo.master.bind("<Configure>", ajustar, add="+")
        return rotulo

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
            # Sem wraplength o CTkLabel nao quebra linha: a descricao sumia na
            # borda do cartao e a frase terminava no meio de uma palavra. Um
            # limite fixo nao serve - o mesmo cartao mede 600px na coluna da
            # Gestao de Contatos e 1300px numa tela inteira -, entao a quebra
            # acompanha a largura real.
            legenda = ctk.CTkLabel(rotulos, text=descricao, font=FONTE_APOIO,
                                   text_color=COLOR_TEXTO_SUAVE, anchor="w",
                                   justify="left")
            legenda.pack(fill="x")
            self.quebrar_na_largura(legenda)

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
                # O campo de copia NAO e pre-preenchido com o time da
                # filial. O time ja entra sozinho no envio, lido do
                # cadastro (ver copia_da_cobranca). Preenchendo aqui, o
                # texto virava uma COPIA CONGELADA do cadastro: quem
                # fosse removido da Gestao de Contatos continuava em
                # copia, porque seu endereco seguia escrito no campo - e
                # numa carga de varias unidades o time da primeira
                # filial entrava em copia no e-mail de todas as outras.
                # O campo fica livre para acrescimos pontuais.
                self.entry_cc.delete(0, "end")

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

        with self.montagem_rapida(self.scroll_prev):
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
        por_unidade = self.por_unidade(self.df_preventivo)
        varias = len(por_unidade) > 1

        total_por_transp = {}
        for prev in por_unidade.values():
            for nome, qtd in self._pares_para_escolha(prev, "Transportadora"):
                total_por_transp[nome] = total_por_transp.get(nome, 0) + qtd
        escolhidas = self.escolher_transportadoras(
            "Preventivo: quem vai receber",
            sorted(total_por_transp.items(), key=lambda par: par[0].upper()),
            aviso=(f"{len(por_unidade)} unidades carregadas. Quem tem carga a "
                   "vencer em mais de uma recebe um e-mail por unidade."
                   if varias else ""))
        if not escolhidas:
            self.log("⏹️ Preventivo cancelado.")
            return

        count = 0
        for unidade, prev in por_unidade.items():
            if varias:
                self.log(f"--- {unidade} ---")
            # Mesma regra da cobrança: contato e cópia são os da unidade que
            # despachou, lidos do cadastro na hora do envio.
            email_cc = self.copia_da_cobranca(self.sigla_filial(unidade))
            for t in escolhidas:
                df_t = prev[prev['Transportadora'].astype(str) == t]
                if df_t.empty:
                    continue
                email_to = self.emails_da_transportadora(t, unidade)
                if not email_to:
                    self.log(f"⚠️ Pulei {t}: Sem e-mail cadastrado em {unidade}.")
                    continue
                try:
                    outlook = win32.Dispatch('Outlook.Application')
                    mail = outlook.CreateItem(0)
                    self._adicionar_destinatarios(mail, email_to, 1)
                    self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                    mail.Subject = f"Acompanhamento Preventivo - {t} ({unidade}) - {datetime.now().strftime('%d/%m/%Y')}"
                    self.anexar_logo(mail)
                    mail.HTMLBody = self.gerar_html_preventivo(t, df_t, unidade)
                    mail.Send()
                    # A unidade entra no registro: sem ela o evento vale como
                    # "sem unidade", que bloqueia o preventivo de TODAS as
                    # outras filiais naquele dia.
                    self.registrar_historico(
                        t, len(df_t), filial=unidade, tipo=contab.TIPO_PREVENTIVO,
                        destinatarios=self._texto_destinatarios(email_to, email_cc))
                    self.log(f"✅ Preventivo enviado: {t} ({len(df_t)} notas · {unidade})")
                    count += 1
                    self.respiro()
                # O "except: pass" que estava aqui engolia a falha inteira: o
                # e-mail nao saia e ninguem ficava sabendo, nem pelo log.
                except Exception as e:
                    self.log(f"❌ Erro ao enviar preventivo para {t} ({unidade}): {e}")
        self.log(f"--- FIM do preventivo: {count} enviados. ---")
        messagebox.showinfo("Sucesso", f"{count} e-mails preventivos enviados!")

    def acao_disparar_preventivo_individual(self):
        target = self.opt_transp_prev.get()
        if not target or target == "Sem dados": return
        self.sincronizar_contatos_e_historico()
        df_t = self.df_preventivo[self.df_preventivo['Transportadora'] == target]
        if df_t.empty: return

        # Uma fatia por unidade, igual ao lote: pegar so a primeira mandava um
        # e-mail so, com as notas de uma unidade, e as outras filiais ficavam
        # sem acompanhamento nenhum - sem nada na tela dizendo isso.
        por_unidade = self.por_unidade(df_t)
        if not por_unidade: return

        # Mesma razao do disparo individual de atraso: sem o rascunho do
        # Outlook no caminho, a confirmacao aqui e a unica chance de parar.
        if not messagebox.askyesno(
                "Confirmar preventivo individual",
                f"Enviar o acompanhamento preventivo de {len(df_t)} nota(s) "
                f"para {target}?"
                + (f"\n\nSão {len(por_unidade)} e-mail(s), um por unidade: "
                   f"{', '.join(por_unidade)}."
                   if len(por_unidade) > 1 else "")
                + "\n\nO e-mail é enviado na hora, sem abrir rascunho."):
            return

        enviados = 0
        for unidade, df_u in por_unidade.items():
            email_to = self.emails_da_transportadora(target, unidade)
            email_cc = self.copia_da_cobranca(self.sigla_filial(unidade))
            if not email_to:
                self.log(f"⚠️ Sem e-mail para {target} em {unidade}.")
                continue
            try:
                outlook = win32.Dispatch('Outlook.Application')
                mail = outlook.CreateItem(0)
                self._adicionar_destinatarios(mail, email_to, 1)
                self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                mail.Subject = f"Acompanhamento Preventivo - {target} ({unidade}) - {datetime.now().strftime('%d/%m/%Y')}"
                self.anexar_logo(mail)
                mail.HTMLBody = self.gerar_html_preventivo(target, df_u, unidade)
                mail.Send()
                self.registrar_historico(
                    target, len(df_u), filial=unidade, tipo=contab.TIPO_PREVENTIVO,
                    destinatarios=self._texto_destinatarios(email_to, email_cc))
                self.log(f"✅ Preventivo enviado para {target} "
                         f"({len(df_u)} notas · {unidade}).")
                enviados += 1
                if len(por_unidade) > 1:
                    self.respiro()
            except Exception as e:
                messagebox.showerror("Erro", str(e))
                return
        if enviados:
            messagebox.showinfo("Sucesso",
                                f"{enviados} preventivo(s) enviado(s) para {target}!")
        else:
            messagebox.showerror("Erro", "Sem e-mail cadastrado.")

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

        c_tr = self.cartao(
            f_edit, None, "1. Contato da transportadora",
            "ELES. Recebe a cobran\u00e7a de atraso, o preventivo, o XML e o "
            "comprovante. O financeiro do parceiro \u00e9 outro, e fica na tela "
            "de Cobran\u00e7as Financeiras.")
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

        c_tm = self.cartao(
            f_edit, None, "2. Time da filial, em c\u00f3pia",
            "N\u00d3S. Entra em c\u00f3pia na cobran\u00e7a de atraso, no preventivo, "
            "no XML e no comprovante \u2014 n\u00e3o na de fatura.")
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

        # Segundo cartao, e nao mais um campo no primeiro: quem edita a copia
        # da cobranca de atraso nao e quem edita a da fatura, e os dois
        # conjuntos nao se misturam em nenhum disparo.
        c_fin = self.cartao(
            f_edit, None, "3. Time financeiro, em c\u00f3pia",
            "N\u00d3S. Entra em c\u00f3pia S\u00d3 na cobran\u00e7a de fatura e boleto. "
            "N\u00e3o \u00e9 o time de cima, que acompanha atraso.")
        ctk.CTkLabel(c_fin, text="Filial", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")
        self.opt_filial_fin = ctk.CTkOptionMenu(
            c_fin, values=list(self.config_times.keys()),
            command=self.carregar_emails_financeiro, height=34,
            font=FONTE_CORPO, fg_color="#44546F", button_color="#374661")
        self.opt_filial_fin.pack(fill="x", pady=(4, 10))

        ctk.CTkLabel(
            c_fin, text="Financeiro da unidade, separados por ponto e v\u00edrgula",
            font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w").pack(fill="x")
        self.txt_email_fin = ctk.CTkTextbox(
            c_fin, height=80, font=FONTE_CORPO, fg_color=COLOR_SUPERFICIE,
            text_color=COLOR_TEXTO, border_width=1, border_color=COLOR_BORDA)
        self.txt_email_fin.pack(fill="x", pady=(4, 12))

        ctk.CTkLabel(
            c_fin, text="Financeiro central \u2014 entra em c\u00f3pia em todas as filiais",
            font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w").pack(fill="x")
        self.txt_email_fin_geral = ctk.CTkTextbox(
            c_fin, height=80, font=FONTE_CORPO, fg_color=COLOR_SUPERFICIE,
            text_color=COLOR_TEXTO, border_width=1, border_color=COLOR_BORDA)
        self.txt_email_fin_geral.pack(fill="x", pady=(4, 12))
        ctk.CTkButton(c_fin, text="Salvar time financeiro", font=FONTE_CORPO,
                      height=38, fg_color=COLOR_SIDEBAR,
                      hover_color=COLOR_BTN_HOVER,
                      command=self.salvar_contato_financeiro).pack(fill="x")

        # Quarto cartao. Os dois campos daqui NAO recebem copia de nada: sao
        # os enderecos que a FOTUS publica para o parceiro, e saem impressos
        # no documento de Orientacoes que vai anexado na cobranca de fatura.
        # Ficavam so no PDF que o time mandava a mao, um por filial, e por
        # isso nao havia onde conferir nem corrigir um endereco errado.
        c_fat = self.cartao(
            f_edit, None, "4. Faturamento: para onde o parceiro envia",
            "ELES. N\u00e3o recebe c\u00f3pia: sai impresso no anexo de "
            "Orienta\u00e7\u00f5es da cobran\u00e7a de fatura.")
        ctk.CTkLabel(c_fat, text="Filial", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").pack(fill="x")
        self.opt_filial_fat = ctk.CTkOptionMenu(
            c_fat, values=list(self.config_times.keys()),
            command=self.carregar_emails_faturamento, height=34,
            font=FONTE_CORPO, fg_color="#44546F", button_color="#374661")
        self.opt_filial_fat.pack(fill="x", pady=(4, 10))

        ctk.CTkLabel(
            c_fat, text="DACTEs, faturas e boletos \u2014 endere\u00e7o desta filial",
            font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w").pack(fill="x")
        self.entry_fat_cte = ctk.CTkEntry(
            c_fat, height=34, font=FONTE_CORPO, fg_color=COLOR_SUPERFICIE,
            text_color=COLOR_TEXTO, border_width=1, border_color=COLOR_BORDA)
        self.entry_fat_cte.pack(fill="x", pady=(4, 12))

        ctk.CTkLabel(
            c_fat, text="XMLs, DOCCOB e OCOREN \u2014 o mesmo para todas as filiais",
            font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w").pack(fill="x")
        self.entry_fat_edi = ctk.CTkEntry(
            c_fat, height=34, font=FONTE_CORPO, fg_color=COLOR_SUPERFICIE,
            text_color=COLOR_TEXTO, border_width=1, border_color=COLOR_BORDA)
        self.entry_fat_edi.pack(fill="x", pady=(4, 12))

        self.lbl_aviso_fat = ctk.CTkLabel(
            c_fat, text="", font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w", justify="left")
        self.lbl_aviso_fat.pack(fill="x", pady=(0, 8))
        self.quebrar_na_largura(self.lbl_aviso_fat)

        ctk.CTkButton(c_fat, text="Salvar endere\u00e7os de faturamento",
                      font=FONTE_CORPO, height=38, fg_color=COLOR_SIDEBAR,
                      hover_color=COLOR_BTN_HOVER,
                      command=self.salvar_contato_faturamento).pack(fill="x")

        self.render_lista_lateral()
        self.carregar_emails_time(self.opt_filial_edit.get())
        self.carregar_emails_financeiro(self.opt_filial_fin.get())
        self.carregar_emails_faturamento(self.opt_filial_fat.get())

    def filtrar_lista_transp(self, _evento=None):
        self.render_lista_lateral(self.var_busca_transp.get().lower())

    def render_lista_lateral(self, filtro=""):
        """Uma linha por transportadora, com a situacao do contato a vista.

        A lista mostra grupos, nao grafias: "ALLY TRANSPORTES" e "Ally
        Transportes" sao um destino so para o disparo e viravam duas linhas
        aqui, dando a entender que havia dois cadastros a manter.
        """
        with self.montagem_rapida(self.scroll_cad):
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
        # A confianca do casamento NAO pode ser ignorada. resolver() devolve o
        # melhor candidato no ultimo return mesmo quando a nota e baixinha - e
        # quem chama e que decide se aquilo serve. Sem o corte, editar
        # "EDUAL OPERADOR LOGISTICO" na BA gravava os e-mails na linha da
        # LOGCHIO OPERADOR LOGISTICO (nota 0.33): o contato sumia de onde foi
        # digitado e, pior, passava a valer para outra empresa. No cadastro de
        # hoje sao 171 pares assim. Aqui vale o mesmo corte do disparo.
        _emails, casado, conf = imp_transp.resolver(
            nome, sigla, self.indice_transp_unidade)
        if casado and casado in por_nome and conf >= imp_transp.CORTE_AUTOMATICO:
            return casado
        return None

    def trocar_destino_transp(self, _valor=None):
        """Liga ou desliga a caixa de e-mails conforme o destino escolhido."""
        time_da_unidade = self.var_destino_transp.get() == self.DESTINO_TIME
        if time_da_unidade:
            # Guarda o que estava escrito ANTES de limpar. Sem isso, marcar
            # "cobrar a unidade", voltar atras e salvar gravava uma lista
            # vazia - em TODAS as grafias do grupo e no banco. O contato
            # inteiro da transportadora se perdia num clique sem querer.
            atual = self.txt_email_transp.get("0.0", "end").strip()
            if atual:
                self._emails_transp_guardado = atual
            self.txt_email_transp.delete("0.0", "end")
            self.txt_email_transp.configure(state="disabled")
            self.lbl_email_transp.configure(
                text="A cobrança vai para o time da filial que despachou, "
                     "cadastrado em “Time da filial” abaixo.")
        else:
            self.txt_email_transp.configure(state="normal")
            guardado = getattr(self, "_emails_transp_guardado", "")
            if guardado and not self.txt_email_transp.get("0.0", "end").strip():
                self.txt_email_transp.insert("0.0", guardado)
            self.lbl_email_transp.configure(
                text="E-mails, separados por ponto e vírgula")

    def carregar_emails_transp(self):
        """Mostra os e-mails do escopo escolhido e diz qual vale no disparo."""
        nome = self.lbl_sel_transp.cget("text")
        # Zera o rascunho guardado pelo botao de destino: ele vale so para a
        # transportadora/escopo que estava na tela, e vazar daqui para a
        # proxima gravaria os contatos de uma na outra.
        self._emails_transp_guardado = ""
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
        # So o que esta importacao de fato mudou sobe ao banco. Mandar o cache
        # inteiro faria esta maquina reescrever por cima do contato que outra
        # acabou de cadastrar - inclusive devolvendo ao banco as grafias sem
        # e-mail, que apagariam la o endereco recem-gravado.
        tocados_unidade, tocados_global = {}, {}
        for sigla, por_nome in dados.items():
            destino = self.dados_transportadoras_unidade.setdefault(sigla, {})
            # Reaproveita a grafia que ja existe na filial, em vez de criar
            # outra ao lado. A planilha costuma trazer o nome em caixa alta
            # onde o cadastro o tem em caixa mista: gravando pelo nome cru
            # a filial ficava com as DUAS chaves, e construir_indice - que
            # indexa pelo nome normalizado - guardava so uma delas. Qual
            # sobrevivia dependia da ordem do dicionario, ou seja, mudava a
            # cada sincronizacao, e a lista perdida simplesmente nao era usada.
            existentes = {imp_transp.normalizar_nome(k): k for k in destino}
            for nome, emails in por_nome.items():
                if emails:
                    chave = existentes.get(imp_transp.normalizar_nome(nome), nome)
                    destino[chave] = ";".join(emails)
                    tocados_unidade.setdefault(sigla, {})[chave] = destino[chave]
                    existentes.setdefault(imp_transp.normalizar_nome(nome), chave)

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
                tocados_global[conhecido] = self.dados_transportadoras[conhecido]
                preenchidos += 1

        # Nomes novos entram sem e-mail no global; o contato util fica por unidade.
        for nome in plano["novos_da_planilha"]:
            if nome not in self.dados_transportadoras:
                self.dados_transportadoras[nome] = ""
                tocados_global[nome] = ""

        self._backup_seguranca(ARQUIVO_DB)
        self.salvar_json(ARQUIVO_DB, self.dados_transportadoras)
        self.invalidar_grupos_transp()

        # 3) Supabase: e isto que faz os contatos sobreviverem a troca de maquina.
        enviado = False
        if self.supabase.is_configured():
            ok_u = (self.supabase.migrar_transportadoras_unidade(tocados_unidade)
                    if tocados_unidade else True)
            ok_g = (self.supabase.migrar_transportadoras(tocados_global)
                    if tocados_global else True)
            enviado = bool(ok_u and ok_g)
            if not enviado:
                # Vai para a fila: estas SAO edicoes, e sem elas a
                # sincronizacao seguinte desfaz a importacao inteira.
                for nome, em in tocados_global.items():
                    self._registrar_pendencia_contato("global", nome, em)
                for sg, por_nm in tocados_unidade.items():
                    for nm_u, em_u in por_nm.items():
                        self._registrar_pendencia_contato("unidade", nm_u, em_u, sigla=sg)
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
        # A quebra de linha e SEPARADOR, nao sujeira. A caixa e montada com
        # ";\n" entre os contatos, e a ultima linha fica sem o ponto e virgula
        # final; apagando o "\n" (era .replace("\n", "")) o endereco digitado
        # numa linha nova colava no anterior e os DOIS viravam lixo:
        #   "sac@transportadora.invalido" + "novo@transportadora.invalido"
#   viravam "sac@transportadora.invalidonovo@transportadora.invalido"
        # O contato novo nao chegava a ninguem e o que ja funcionava parava de
        # funcionar - tudo isso com a tela dizendo "Salvo e sincronizado".
        # cad_transp.enderecos ja trata ";", "," e "\n" e tira a marca de
        # unidade remetente; juntar remove repetidos ignorando a caixa.
        raw = self.txt_email_transp.get("0.0", "end")
        clean_emails = cad_transp.juntar(cad_transp.enderecos(raw))
        if self.var_destino_transp.get() == self.DESTINO_TIME:
            clean_emails = cad_transp.DESTINO_UNIDADE
        escopo = self.var_escopo_transp.get()
        alvos = []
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
            por_nome = self.dados_transportadoras_unidade.setdefault(escopo, {})
            if clean_emails:
                por_nome[chave] = clean_emails
            else:
                # Apagar o contato TIRA a chave daqui, em vez de deixa-la
                # apontando para "". A linha do banco nao pode ser removida
                # (a tabela nao tem politica de DELETE), entao ela fica la com
                # e-mail vazio - e a leitura ja descarta linha sem e-mail. Se
                # a chave vazia ficasse no cache, o cache nunca bateria com o
                # que o banco devolve, e a guarda anti-perda da sincronizacao
                # ("banco vazio, sobe o local") reenviaria contatos apagados.
                por_nome.pop(chave, None)
                if not por_nome:
                    self.dados_transportadoras_unidade.pop(escopo, None)
            self.salvar_json(ARQUIVO_DB_UNIDADE, self.dados_transportadoras_unidade)
            self.recarregar_indice_unidade()
            nm = chave

        if self.supabase.is_configured():
            if escopo == ESCOPO_GLOBAL:
                # TODAS as grafias do grupo, e nao so a que estava na tela.
                # O dicionario local acabou de receber a edicao em todas elas;
                # mandar uma so deixaria as demais com o valor ANTIGO no banco,
                # e a sincronizacao seguinte - que adota o cadastro remoto
                # inteiro - traria esse valor antigo de volta. Era por isso que
                # um e-mail recem-cadastrado reaparecia sem o endereco novo, e
                # que apagar um endereco nao "pegava": a grafia irma seguia
                # com ele no banco. 44 das 197 transportadoras tem mais de uma
                # grafia, entao o problema aparecia o tempo todo.
                ok = self.supabase.migrar_transportadoras(
                    {alvo: clean_emails for alvo in alvos})
            else:
                ok = self.supabase.salvar_transportadora_unidade(nm, escopo, clean_emails)
            self._atualizar_status_supabase()
            if ok:
                if escopo == ESCOPO_GLOBAL:
                    self._baixar_pendencia_contato("global", alvos)
                else:
                    self._baixar_pendencia_contato("unidade", [nm], sigla=escopo)
                messagebox.showinfo("Sucesso", "Salvo e sincronizado no Supabase!")
            else:
                # Fica na fila: a proxima sincronizacao tenta de novo, em vez
                # de adotar o cadastro do banco por cima desta edicao.
                if escopo == ESCOPO_GLOBAL:
                    for alvo in alvos:
                        self._registrar_pendencia_contato("global", alvo, clean_emails)
                else:
                    self._registrar_pendencia_contato(
                        "unidade", nm, clean_emails, sigla=escopo)
                messagebox.showwarning(
                    "Salvo Localmente",
                    "Salvo localmente, mas falhou ao enviar ao Supabase:\n"
                    f"{self.supabase.last_error}\n\n"
                    "A alteração fica guardada e sobe sozinha na próxima "
                    "sincronização — ela não será perdida.")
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
            # So as grafias unificadas. Mandar o cadastro inteiro devolveria ao
            # banco tambem as grafias sem e-mail do cache, apagando la o
            # contato que outra maquina tivesse acabado de cadastrar.
            enviado = self.supabase.migrar_transportadoras(mudancas)
            self._atualizar_status_supabase()
            if enviado:
                self._baixar_pendencia_contato("global", list(mudancas))
            else:
                # So as grafias que mudaram: a fila guarda a edicao, nao o
                # cadastro inteiro.
                for nome, emails in mudancas.items():
                    self._registrar_pendencia_contato("global", nome, emails)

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

    def carregar_emails_financeiro(self, filial):
        """Traz para a tela o financeiro da unidade e o financeiro central."""
        def preencher(caixa, texto):
            caixa.delete("0.0", "end")
            if texto:
                caixa.insert("0.0", texto.replace(",", ";").replace(";", ";\n"))
        preencher(self.txt_email_fin,
                  self.config_app.get(fin.chave_time_financeiro(filial), ""))
        preencher(self.txt_email_fin_geral,
                  self.config_app.get(fin.CHAVE_TIME_FINANCEIRO_GERAL, ""))

    def carregar_emails_faturamento(self, sigla):
        """Traz para a tela os endereços de faturamento da filial escolhida."""
        if not hasattr(self, "entry_fat_cte"):
            return
        self.entry_fat_cte.delete(0, "end")
        self.entry_fat_cte.insert(
            0, str(self.config_app.get(orient.chave_email_cte(sigla), "") or ""))
        self.entry_fat_edi.delete(0, "end")
        self.entry_fat_edi.insert(
            0, str(self.config_app.get(orient.CHAVE_EMAIL_EDI, "") or ""))
        self._mostrar_situacao_faturamento()

    def _mostrar_situacao_faturamento(self):
        """Quantas filiais já têm endereço, e o que falta para o anexo sair."""
        if not hasattr(self, "lbl_aviso_fat"):
            return
        com = [s for s in SIGLAS_TIMES
               if str(self.config_app.get(orient.chave_email_cte(s), "") or "").strip()]
        tem_edi = bool(str(self.config_app.get(orient.CHAVE_EMAIL_EDI, "") or "").strip())
        tem_doc = bool(orient.conteudo_cadastrado(self.config_app).get("blocos"))
        partes = [f"{len(com)} de {len(SIGLAS_TIMES)} filiais com endereço",
                  "EDI cadastrado" if tem_edi else "⚠️ sem endereço de EDI"]
        if not tem_doc:
            partes.append("⚠️ o texto das Orientações ainda não foi cadastrado: "
                          "sem ele a cobrança de fatura sai sem o anexo")
        self.lbl_aviso_fat.configure(
            text=" · ".join(partes),
            text_color=COLOR_TEXTO_SUAVE if (tem_edi and tem_doc) else COLOR_ACCENT)

    def salvar_contato_faturamento(self):
        """Grava os endereços de faturamento: o da filial e o de EDI.

        Vão para config_app, e não para o código, pela mesma razão das
        credenciais do SSW: o repositório é público e o pacote da release
        também. Trocar um endereço aqui vale no próximo disparo, sem versão
        nova do aplicativo.
        """
        sigla = self.opt_filial_fat.get()
        cte = self.entry_fat_cte.get().strip()
        edi = self.entry_fat_edi.get().strip()
        for rotulo, valor in (("da filial", cte), ("de EDI", edi)):
            if valor and not cad_transp.enderecos(valor):
                messagebox.showerror(
                    "Endereço inválido",
                    f"O endereço {rotulo} não parece um e-mail: {valor}")
                return
        pares = ((orient.chave_email_cte(sigla), cte),
                 (orient.CHAVE_EMAIL_EDI, edi))
        for chave, valor in pares:
            self.config_app[chave] = valor
        self.salvar_json(ARQUIVO_CONFIG_APP, self.config_app)
        if self.supabase.is_configured():
            # Tenta SEMPRE os dois. O break que havia aqui abortava no primeiro
            # erro, e o segundo endereco (o de EDI) nao chegava a ser tentado -
            # logo nao entrava na fila de pendencias, que so guarda a chave que
            # falhou de fato. A sincronizacao seguinte entao o desfazia calada.
            falharam = [chave for chave, valor in pares
                        if not self._enviar_config_app(chave, valor)]
            if falharam:
                messagebox.showwarning(
                    "Salvo só nesta máquina",
                    "Não consegui gravar no banco agora. O endereço vale "
                    "aqui e sobe sozinho na próxima sincronização — ele não "
                    "será perdido.")
        self._mostrar_situacao_faturamento()
        self.log(f"💾 Endereços de faturamento de {sigla} atualizados.")
        messagebox.showinfo(
            "Endereços salvos",
            f"Faturamento de {sigla} atualizado.\n\nEles aparecem no anexo de "
            "Orientações da próxima cobrança de fatura.")

    def salvar_contato_financeiro(self):
        """Grava os dois campos do cartão financeiro de uma vez."""
        def lido(caixa):
            # A quebra de linha separa contatos: apaga-la colaria o endereco
            # digitado numa linha nova no anterior. Ver salvar_contato_transp.
            return cad_transp.juntar(cad_transp.enderecos(caixa.get("0.0", "end")))
        filial = self.opt_filial_fin.get()
        mudou = self._guardar_time_financeiro(
            fin.chave_time_financeiro(filial), lido(self.txt_email_fin))
        mudou |= self._guardar_time_financeiro(
            fin.CHAVE_TIME_FINANCEIRO_GERAL, lido(self.txt_email_fin_geral))
        if not mudou:
            messagebox.showinfo("Nada a salvar",
                                "Os contatos já estavam como você deixou.")
            return
        if self.supabase.is_configured():
            self._atualizar_status_supabase()
        messagebox.showinfo(
            "Sucesso",
            f"Time financeiro de {filial} e financeiro central salvos.")

    def salvar_contato_time(self):
        f = self.opt_filial_edit.get()
        # Quebra de linha e separador, nao sujeira. Ver salvar_contato_transp:
        # apagando o "\n" o integrante acrescentado numa linha nova colava no
        # anterior e os dois endereços se perdiam.
        raw = self.txt_email_time.get("0.0", "end")
        clean_emails = cad_transp.juntar(cad_transp.enderecos(raw))
        self.config_times[f] = clean_emails
        self.salvar_json(ARQUIVO_CONFIG, self.config_times)
        if self.supabase.is_configured():
            ok = self.supabase.salvar_config_time(f, clean_emails)
            self._atualizar_status_supabase()
            if ok:
                self._baixar_pendencia_contato("times", [f], sigla=f)
                messagebox.showinfo("Sucesso", "Time salvo e sincronizado no Supabase!")
            else:
                # Mesma fila dos contatos de transportadora: sem ela, a
                # sincronizacao seguinte adota os times do banco e desfaz esta
                # edicao sem avisar.
                self._registrar_pendencia_contato("times", f, clean_emails, sigla=f)
                messagebox.showwarning(
                    "Salvo Localmente",
                    "Salvo localmente, mas falhou ao enviar ao Supabase:\n"
                    f"{self.supabase.last_error}\n\n"
                    "A alteração fica guardada e sobe sozinha na próxima "
                    "sincronização — ela não será perdida.")
        else:
            messagebox.showinfo("Sucesso", "Time Salvo localmente!")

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
        with self.montagem_rapida(self.quadro_previa_comprov):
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

    # O peso 3 da terceira coluna e por causa do rotulo, nao do numero: com
    # 2 cabia "Notas" e "Unidades" saia cortado como "nidades".
    COLUNAS_ESCOLHA = (("", 2, "center"), ("Transportadora", 7, "w"),
                       ("Notas", 3, "e"), ("Contato", 4, "w"))
    LIMITE_ESCOLHA = 200

    def escolher_transportadoras(self, titulo, pares, filial=None, aviso="",
                                 rotulo_qtd="Notas", rotulo_item="nota",
                                 marcadas=True):
        """Janela para escolher quem vai ser cobrado. Devolve a lista, ou None.

        None e "cancelei": o disparo nao acontece. Lista vazia nao volta daqui
        - sem ninguem marcado o botao de disparar fica desligado, para nao
        existir um clique que parece enviar e nao envia.

        `marcadas` decide como a janela abre, e os dois casos sao opostos de
        proposito. Numa cobranca a lista ja veio recortada pela planilha do
        dia: sao as transportadoras com pendencia, o caso comum e cobrar todas
        e a escolha existe para TIRAR alguem. Na parametrizacao a lista e o
        cadastro inteiro - quase duzentas - e disparar para todas seria quase
        sempre engano, entao ninguem vem marcado.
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
            # Nome proprio: "marcadas" e o parametro que diz como a janela
            # abre, e sombrea-lo aqui dentro fazia o segundo caso ler o
            # primeiro.
            escolhidas = [n for n, v in marcas.items() if v.get()]
            notas = sum(q for n, q in pares if n in escolhidas)
            lbl_resumo.configure(
                text=f"{len(escolhidas)} de {len(pares)} transportadora(s) · "
                     f"{notas} {rotulo_item}(s)")
            btn_ok.configure(state="normal" if escolhidas else "disabled")

        colunas = tuple(
            (rotulo_qtd, peso, ancora) if titulo_col == "Notas"
            else (titulo_col, peso, ancora)
            for titulo_col, peso, ancora in self.COLUNAS_ESCOLHA)
        quadro = self.moldura_tabela(corpo)
        self.cabecalho_tabela(quadro, colunas)
        for nome, qtd in pares:
            var = ctk.BooleanVar(value=marcadas)
            marcas[nome] = var
            tem_email = bool(self.emails_da_transportadora(nome, filial))
            self.linha_tabela(
                quadro, colunas,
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
        if not self._enviar_config_app(chave, valor):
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
            if not self._enviar_config_app(chave, valor):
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

        A unidade tambem separa, mesmo com contato unico: um e-mail que cobre
        duas filiais entra na Contabilizacao por uma so, e a outra fica como
        se nunca tivesse cobrado - inclusive para a trava de disparo repetido.
        """
        lotes = comp.dividir_por_destino(
            linhas, lambda u: self.emails_da_transportadora(transportadora, u),
            por_unidade=True)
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
                self.respiro()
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
                        f"({filial}) - {datetime.now().strftime('%d/%m/%Y')}")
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
                    self.respiro()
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

    # --- parametrizacao geral ---
    # Tela propria porque a cobranca aqui nao e de um documento atrasado: e do
    # ajuste que faz TODO o resto funcionar. Enquanto a transportadora nao
    # lanca os codigos certos, nada chega ao nosso TMS - nem o rastreio, nem a
    # baixa, nem o comprovante - e as outras telas ficam cobrando o sintoma.
    TITULO_PARAM = {
        PARAM_GERAL: "Parametrização de EDI — envio de ocorrências e comprovantes",
        PARAM_COMPROVANTE: "Parametrização do envio de comprovantes de entrega",
        PARAM_BAIXA: "Parametrização das ocorrências de entrega",
    }
    ASSUNTO_PARAM = {
        PARAM_GERAL: "Parametrização de EDI — FOTUS Distribuidora Solar",
        PARAM_COMPROVANTE: "Parametrização do envio de comprovantes — FOTUS",
        PARAM_BAIXA: "Parametrização das ocorrências de entrega — FOTUS",
    }
    ABERTURA_PARAM = {
        PARAM_GERAL: [
            "Vocês passam a atender a <b>FOTUS Distribuidora Solar</b>, e para "
            "que a operação funcione dos dois lados precisamos que o envio de "
            "informações seja parametrizado desde o início.",
            "Trabalhamos com <b>EDI no padrão Proceda</b>. Toda a visibilidade "
            "da carga — e a baixa da cobrança no fim — vem das ocorrências que "
            "vocês lançam. Os códigos abaixo são os que o nosso sistema espera:",
        ],
        PARAM_COMPROVANTE: [
            "Precisamos ajustar com vocês o <b>envio dos comprovantes de "
            "entrega</b>. Hoje eles não estão chegando ao nosso sistema, e sem "
            "o comprovante a cobrança de atraso continua sendo disparada "
            "mesmo depois de a carga ter sido entregue.",
            "O comprovante chega até nós pelo EDI, anexado ao CT-e. O código "
            "abaixo é o que faz essa ligação:",
        ],
        PARAM_BAIXA: [
            "Precisamos ajustar com vocês o <b>lançamento das ocorrências de "
            "entrega</b>. Sem elas, a carga fica sem movimentação no nosso "
            "sistema e aparece como atrasada mesmo já tendo sido entregue.",
            "Os códigos abaixo acompanham a carga do embarque à entrega, na "
            "ordem em que acontecem:",
        ],
    }

    def _anexos_parametrizacao(self):
        """Os anexos do e-mail: os que existem e os que faltaram."""
        pasta = resource_path(PASTA_ANEXOS_PARAM)
        achados, faltando = [], []
        for nome in ANEXOS_PARAM:
            caminho = os.path.join(pasta, nome)
            if os.path.exists(caminho):
                achados.append(caminho)
            else:
                faltando.append(nome)
        return achados, faltando

    def _tabela_ocorrencias_param(self, modalidade):
        """A tabela de códigos. Todos aparecem; os da modalidade vão em negrito.

        A tabela inteira sai mesmo quando a cobrança é de um item só: quem vai
        mexer na parametrização prefere fazer tudo de uma vez a ser chamado de
        novo daqui a um mês pelo código seguinte.
        """
        chave = CODIGOS_DA_MODALIDADE.get(modalidade, ())
        linhas = []
        for codigo, nome, porque in OCORRENCIAS_PARAM:
            abre, fecha = ("<b>", "</b>") if codigo in chave else ("", "")
            linhas.append(
                f"<tr><td>{abre}{html.escape(codigo)}{fecha}</td>"
                f"<td>{abre}{html.escape(nome)}{fecha}</td>"
                # A coluna de explicacao e texto corrido: centralizada, como
                # as demais celulas da folha de estilo, fica dificil de ler.
                f'<td style="text-align:left">{html.escape(porque)}</td></tr>')
        # O aviso vem junto da tabela, e nao num paragrafo solto: quem vai
        # parametrizar le a tabela e para ali. Vale para as tres modalidades,
        # porque todas mandam a mesma tabela.
        aviso = (
            '<div class="destaque">'
            "<p><b>Os códigos vão sempre com dois dígitos.</b> No layout "
            "OCOREN, o campo <i>Código de Ocorrência na Entrega</i> é "
            f"numérico de <b>{LARGURA_CODIGO_OCOREN} posições</b> e "
            "obrigatório (registro OEN, campo 5, coluna 29). Escreve-se "
            "<b>00</b>, <b>01</b>, <b>48</b>, <b>61</b> — nunca <b>0</b> ou "
            "<b>1</b>.</p>"
            "<p>Enviada com um dígito só, a ocorrência não é reconhecida pelo "
            "nosso TMS: a carga segue sem movimentação no nosso sistema, a "
            "entrega não recebe baixa e a cobrança de atraso continua saindo "
            "mesmo com a carga já entregue.</p>"
            "<p>Atenção a um detalhe da planilha de códigos em anexo: ela "
            "lista os números de referência sem o zero à esquerda (0, 1, 2). "
            "No arquivo, esses mesmos códigos vão completados para duas "
            "posições — <b>00</b>, <b>01</b>, <b>02</b>. Os arquivos de "
            "exemplo anexados já estão nesse formato.</p>"
            "</div>")
        return ("<table><tr><th>Código</th><th>Ocorrência</th>"
                "<th>O que ele informa</th></tr>" + "".join(linhas)
                + "</table>" + aviso)

    def _bloco_sistema_param(self, transportadora):
        """Como pedir a parametrização, conforme o sistema da transportadora.

        Quatro situações, não duas. Quem usa ROUTECH já envia por lá e só
        precisa lançar o código certo; quem usa SSW tem um responsável que
        mexe na tela de parametrização; quem tem sistema próprio precisa
        acionar a TI de casa; e de quem ainda não foi classificado não dá para
        presumir nada — nesse caso o texto cobre os dois caminhos.
        """
        sistema = self.sistema_da_transportadora(transportadora)
        if sistema == SISTEMA_ROUTECH:
            return (
                "<p>Pelo nosso cadastro, vocês operam com o <b>ROUTECH</b>, que "
                "já se comunica com o nosso sistema. Nesse caso não há nada a "
                "configurar: o que pedimos é que as ocorrências acima sejam "
                "<b>lançadas nos eventos certos</b> — é o lançamento, e não o "
                "sistema, que faz a informação chegar até nós.</p>")
        dados = self.parametros_ssw()
        if not dados:
            return ""
        url, token, cnpj = (html.escape(v) for v in dados)
        if sistema == SISTEMA_PROPRIO:
            abertura = (
                "<p>Como o envio é feito por <b>sistema próprio de vocês</b>, "
                "pedimos que <b>acionem o time de TI interno</b> para "
                "parametrizar o envio para o nosso sistema, com os dados "
                "abaixo:</p>")
        elif sistema == SISTEMA_SSW:
            abertura = (
                "<p>Pelo nosso cadastro vocês utilizam o <b>SSW</b>. Pedimos "
                "que o responsável atualize a <b>parametrização de envio</b> "
                "com os dados abaixo:</p>")
        else:
            abertura = (
                "<p>Para que esses lançamentos cheguem até nós, o envio precisa "
                "apontar para o nosso sistema. Se vocês utilizam o <b>SSW</b>, "
                "o responsável deve atualizar a parametrização de envio; se o "
                "sistema for <b>próprio</b>, o time de TI de vocês faz esse "
                "ajuste. Em qualquer um dos casos, os dados são estes:</p>")
        return (
            abertura +
            "<table>"
            "<tr><th>Campo</th><th>Valor</th></tr>"
            f"<tr><td><b>URL</b></td><td>{url}</td></tr>"
            f"<tr><td><b>TOKEN</b></td><td>{token}</td></tr>"
            f"<tr><td><b>CNPJ</b></td><td>{cnpj}</td></tr>"
            "</table>")

    def gerar_html_parametrizacao(self, transportadora, modalidade):
        """O corpo do e-mail de parametrização."""
        # A saudacao nominal vem antes do texto fixo da modalidade: sem ela o
        # e-mail abria em "Voces passam a atender a FOTUS...", sem dizer com
        # quem falava - os outros quatro modelos todos cumprimentam pelo nome.
        paragrafos = [f"Prezados(as), <b>{html.escape(str(transportadora))}</b>,"]
        paragrafos += list(self.ABERTURA_PARAM.get(
            modalidade, self.ABERTURA_PARAM[PARAM_GERAL]))
        corpo = self._tabela_ocorrencias_param(modalidade)
        corpo += self._bloco_sistema_param(transportadora)
        corpo += (
            '<div class="destaque">'
            "<p><b>O mais importante:</b> o comprovante de entrega deve ser "
            f"anexado com o código <b>{OCOREN_COMPROVANTE} – "
            f"{OCOREN_COMPROVANTE_DESCRICAO}</b>.</p>"
            "<p>É esse código que liga o documento ao CT-e no nosso TMS, que "
            "já está parametrizado para recebê-lo. Anexado sob outro código, o "
            "comprovante não chega até nós e a cobrança de atraso continua "
            "sendo enviada, mesmo com a carga entregue.</p>"
            "</div>")
        _achados, faltando = self._anexos_parametrizacao()
        if len(faltando) < len(ANEXOS_PARAM):
            corpo += (
                "<p>Seguem em anexo a tabela de códigos, os layouts do padrão "
                "Proceda (OCOREN e DOCCOB) e arquivos de exemplo já no formato "
                "esperado.</p>")
        corpo += (
            "<p>Qualquer dúvida na configuração, é só responder a este e-mail "
            "que acompanhamos o ajuste com vocês.</p>")
        return self.montar_email_transportadora(
            self.TITULO_PARAM.get(modalidade, self.TITULO_PARAM[PARAM_GERAL]),
            paragrafos, corpo, self.filial_atual, AREA_PARAMETRIZACAO)

    def copia_da_parametrizacao(self, transportadora):
        """Quem entra em cópia. O time do SSW só quando o assunto é dele."""
        partes = [self.emails_do_time(self.sigla_filial(
            self.var_filial_param.get() if hasattr(self, "var_filial_param") else ""))]
        if hasattr(self, "entry_cc_param"):
            partes.append(self.entry_cc_param.get())
        if self.usa_ssw(transportadora):
            partes.append(self.emails_time_ssw())
        return self.unir_emails(*partes)

    def _filial_da_parametrizacao(self):
        """A filial escolhida NESTA tela, ou None quando nenhuma foi escolhida.

        A copia ja saia por este seletor; o destinatario, nao - ele caia em
        self.filial_atual, que e a filial da planilha aberta no Painel. Com
        duas filiais em jogo, a cobranca ia para o contato da unidade errada,
        e a copia para o time da certa.
        """
        escolhida = (self.var_filial_param.get()
                     if hasattr(self, "var_filial_param") else "")
        return None if escolhida in ("", self.SEM_FILIAL) else escolhida

    def _enviar_parametrizacao(self, transportadora, modalidade):
        """Manda o e-mail de parametrização para uma transportadora."""
        email_to = self.emails_da_transportadora(
            transportadora, self._filial_da_parametrizacao())
        if not email_to:
            self.log(f"⚠️ {transportadora}: sem e-mail cadastrado. "
                     f"Cadastre em Gestão de Contatos.")
            return False
        email_cc = self.copia_da_parametrizacao(transportadora)
        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)
        self._adicionar_destinatarios(mail, email_to, 1)
        self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
        mail.Subject = self.ASSUNTO_PARAM.get(
            modalidade, self.ASSUNTO_PARAM[PARAM_GERAL])
        mail.HTMLBody = self.gerar_html_parametrizacao(transportadora, modalidade)
        self.anexar_logo(mail)
        achados, faltando = self._anexos_parametrizacao()
        for caminho in achados:
            mail.Attachments.Add(caminho)
        if faltando:
            # Sem os anexos o e-mail ainda vale - a tabela de codigos esta no
            # corpo - mas quem recebe perde o layout e os exemplos.
            self.log(f"⚠️ Anexo(s) não encontrado(s): {', '.join(faltando)}. "
                     f"O e-mail saiu sem eles.")
        mail.Send()
        self.registrar_historico(
            transportadora, 1, filial=self.filial_atual,
            tipo=contab.TIPO_PARAMETRIZACAO,
            destinatarios=self._texto_destinatarios(email_to, email_cc))
        self.log(f"✅ {transportadora}: parametrização enviada "
                 f"({len(achados)} anexo(s)). {self._texto_destinatarios(email_to, email_cc)}")
        return True

    def _modalidade_param(self):
        rotulo = self.var_modalidade_param.get()
        return VALOR_PARAM.get(rotulo, PARAM_GERAL)

    def _pares_parametrizacao(self):
        """[(transportadora, quantas unidades atende)], do cadastro.

        A lista nao vem de planilha: parametrizacao se cobra de quem esta no
        cadastro, nao de quem apareceu no tracking de hoje.
        """
        termo = ((self.entry_busca_param.get() or "").strip().lower()
                 if hasattr(self, "entry_busca_param") else "")
        pares = []
        for grupo in self.grupos_transportadoras():
            nome = grupo["nome"]
            if termo and termo not in nome.lower():
                continue
            pares.append((nome, len(grupo.get("unidades") or [])))
        return pares

    def acao_disparar_parametrizacao(self):
        """Dispara a parametrização para as transportadoras escolhidas."""
        modalidade = self._modalidade_param()
        pares = self._pares_parametrizacao()
        if not pares:
            messagebox.showinfo("Nada a cobrar",
                                "Nenhuma transportadora no cadastro com esse filtro.")
            return
        escolhidas = self.escolher_transportadoras(
            f"{ROTULO_PARAM[modalidade]}: quem vai receber",
            pares, rotulo_qtd="Unidades", rotulo_item="unidade",
            marcadas=False,
            aviso="Nenhuma vem marcada: a parametrização é cobrada de quem "
                  "você escolher, não do cadastro inteiro.")
        if not escolhidas:
            self.log("⏹️ Disparo de parametrização cancelado.")
            return

        self.sincronizar_contatos_e_historico()
        self.log(f"--- PARAMETRIZAÇÃO: {ROTULO_PARAM[modalidade]} ---")
        enviados, falhas = 0, 0
        for i, nome in enumerate(escolhidas):
            if i:
                # Mesmo respiro dos outros disparos em lote: o Outlook
                # enfileira melhor do que em rajada.
                self.respiro()
            try:
                if self._enviar_parametrizacao(nome, modalidade):
                    enviados += 1
                else:
                    falhas += 1
            except Exception as e:
                falhas += 1
                self.log(f"❌ {nome}: {e}")
        self.log(f"--- FIM: {enviados} enviado(s), {falhas} sem envio ---")
        messagebox.showinfo(
            "Parametrização",
            f"{enviados} e-mail(s) enviado(s)."
            + (f"\n{falhas} não saíram — veja o log." if falhas else ""))
        self.atualizar_previa_parametrizacao()

    def show_parametrizacao(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Parametrização de EDI")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)
        passos = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        passos.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        # --- 1. o que cobrar ---
        c1 = self.cartao(passos, 1, "Escolher o que cobrar",
                         "Os três e-mails levam a tabela completa de códigos e "
                         "os mesmos anexos. O que muda é o texto de abertura e "
                         "quais códigos saem em negrito.")
        self.var_modalidade_param = ctk.StringVar(value=ROTULO_PARAM[PARAM_GERAL])
        ctk.CTkSegmentedButton(
            c1, values=[r for _v, r in MODALIDADES_PARAM],
            variable=self.var_modalidade_param, font=FONTE_CORPO,
            height=36, selected_color=COLOR_SIDEBAR,
            selected_hover_color=COLOR_BTN_HOVER,
            command=lambda _v=None: self._descrever_modalidade()).pack(
            anchor="w", fill="x")
        self.lbl_modalidade = ctk.CTkLabel(
            c1, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w", justify="left")
        self.lbl_modalidade.pack(fill="x", pady=(10, 0))
        self.quebrar_na_largura(self.lbl_modalidade)

        # --- 2. copia ---
        c2 = self.cartao(passos, 2, "Conferir quem recebe a cópia",
                         "O time da filial escolhida entra em cópia, direto do "
                         "cadastro. O time do SSW entra sozinho, e só nas "
                         "transportadoras marcadas como SSW.")
        grade = ctk.CTkFrame(c2, fg_color="transparent")
        grade.pack(fill="x")
        grade.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(grade, text="Filial", font=FONTE_ROTULO,
                     text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
            row=0, column=0, sticky="w", pady=(0, 4))
        ctk.CTkLabel(grade, text="E-mails em cópia (além do time)",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").grid(row=0, column=1, sticky="w",
                                      padx=(12, 0), pady=(0, 4))
        # A filial em foco pode ser "Geral", que nao e unidade nenhuma e nao
        # tem time: nesse caso o seletor abre em "Nenhum" e a copia sai so com
        # o que for digitado ao lado.
        atual = self.sigla_filial()
        self.var_filial_param = ctk.StringVar(
            value=atual if atual in SIGLAS_TIMES else self.SEM_FILIAL)
        ctk.CTkOptionMenu(
            grade, values=[self.SEM_FILIAL] + list(SIGLAS_TIMES),
            variable=self.var_filial_param,
            width=120, height=34, font=FONTE_CORPO, fg_color=COLOR_SIDEBAR,
            button_color=COLOR_BTN_HOVER,
            command=self._mostrar_time_param).grid(row=1, column=0, sticky="w")
        self.entry_cc_param = ctk.CTkEntry(
            grade, placeholder_text="nome@empresa.com.br; outro@empresa.com.br",
            height=34, font=FONTE_CORPO, border_color=COLOR_BORDA)
        self.entry_cc_param.grid(row=1, column=1, sticky="ew", padx=(12, 0))

        # --- 3. transportadoras ---
        c3 = self.cartao(passos, 3, "Conferir o sistema de cada transportadora",
                         "O texto do e-mail muda conforme o sistema: SSW fala "
                         "com o responsável pela parametrização, Próprio pede "
                         "o time de TI interno, ROUTECH só pede o lançamento "
                         "certo. A marcação é a mesma da tela de Comprovantes.")
        busca = ctk.CTkFrame(c3, fg_color="transparent")
        busca.pack(fill="x", pady=(0, 10))
        # Sem textvariable de proposito: com ele o CustomTkinter entende que
        # a caixa ja esta preenchida e nunca mostra o texto de ajuda.
        self.entry_busca_param = ctk.CTkEntry(
            busca, height=34, font=FONTE_CORPO, border_color=COLOR_BORDA,
            placeholder_text="Buscar transportadora pelo nome...")
        self.entry_busca_param.pack(side="left", fill="x", expand=True)
        self.entry_busca_param.bind(
            "<KeyRelease>", lambda _e: self.atualizar_previa_parametrizacao())
        self.lbl_resumo_param = ctk.CTkLabel(
            busca, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE)
        self.lbl_resumo_param.pack(side="left", padx=14)

        # Sem rolagem propria: a pagina ja rola, e area rolavel dentro de
        # area rolavel faz a roda do mouse mover uma ou outra conforme onde o
        # ponteiro esta. O botao de disparo nao depende mais disso - ele fica
        # fixo embaixo.
        self.quadro_param = ctk.CTkFrame(c3, fg_color="transparent")
        self.quadro_param.pack(fill="x")

        # --- disparo: barra fixa, fora da area rolavel ---
        # Nas outras telas o botao de disparo e o ultimo cartao e exige
        # rolagem. Aqui nao da: a lista do cadastro tem quase duzentas linhas
        # e empurrava o botao para fora da tela - quem abria a tela nao via o
        # que fazer nela. Numa tela cujo proposito e disparar, o botao fica
        # sempre a vista.
        self.main_frame.grid_rowconfigure(1, weight=0)
        self.main_frame.grid_rowconfigure(2, weight=0)
        acao = self.barra(self.main_frame)
        acao.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        dentro = ctk.CTkFrame(acao, fg_color="transparent")
        dentro.pack(fill="x", padx=18, pady=14)
        ctk.CTkButton(
            dentro, text="📨  Escolher e disparar parametrização",
            font=("Segoe UI Semibold", 15), height=46, width=self.px(360),
            fg_color=COLOR_SUCCESS, hover_color="#1E8449",
            command=self.acao_disparar_parametrizacao).pack(side="left")
        achados, faltando = self._anexos_parametrizacao()
        texto_anexos = (
            "Nenhuma transportadora vem marcada na janela de escolha.\n"
            f"Vão {len(achados)} anexos: tabela de códigos, layouts OCOREN e "
            "DOCCOB e os arquivos de exemplo.")
        if faltando:
            # Aqui vale listar: o nome e a pista de qual arquivo repor.
            texto_anexos += f"\nFALTAM: {', '.join(faltando)}"
        ctk.CTkLabel(dentro, text=texto_anexos, font=FONTE_APOIO,
                     text_color=COLOR_ERROR if faltando else COLOR_TEXTO_SUAVE,
                     anchor="w", justify="left",
                     wraplength=self.px(820)).pack(side="left", padx=(16, 0))

        # O log fica fora da area rolavel, como no Painel e no XML: ele
        # precisa estar visivel enquanto o lote dispara.
        self.txt_log_operacoes = self.painel_log(self.main_frame, 2)

        self._descrever_modalidade()
        self._mostrar_time_param(self.var_filial_param.get())
        self.atualizar_previa_parametrizacao()

    DESCRICAO_PARAM = {
        PARAM_GERAL: "Para quem acabou de entrar: pede a parametrização "
                     "inteira, do embarque ao comprovante. Saem em negrito os "
                     "quatro marcos — emissão do CT-e, chegada na filial, "
                     "entrega e comprovante.",
        PARAM_COMPROVANTE: "Para quem entrega mas não manda o canhoto. "
                           "Destaca o código 61, que é o que liga o "
                           "comprovante ao CT-e no nosso TMS.",
        PARAM_BAIXA: "Para quem entrega e a carga continua aparecendo em "
                     "trânsito. Destaca os códigos de movimentação e de "
                     "entrega, do embarque à baixa.",
    }

    def _descrever_modalidade(self):
        if hasattr(self, "lbl_modalidade") and self.lbl_modalidade.winfo_exists():
            self.lbl_modalidade.configure(
                text=self.DESCRICAO_PARAM.get(self._modalidade_param(), ""))

    def _mostrar_time_param(self, sigla):
        """Traz para o campo o time da filial escolhida, igual ao painel."""
        if not hasattr(self, "entry_cc_param"):
            return
        self.entry_cc_param.delete(0, "end")
        self.entry_cc_param.insert(0, self.config_times.get(str(sigla or ""), ""))

    SEM_FILIAL = "Nenhum"
    COLUNAS_PARAM = (("Transportadora", 6, "w"), ("Unidades", 2, "e"),
                     ("Contato", 3, "w"), ("Sistema", 3, "w"))
    LIMITE_PARAM = 60

    def atualizar_previa_parametrizacao(self):
        """Redesenha a lista de transportadoras com a coluna Sistema."""
        if not hasattr(self, "quadro_param") or not self.quadro_param.winfo_exists():
            return
        pares = self._pares_parametrizacao()
        self.lbl_resumo_param.configure(
            text=f"{len(pares)} transportadora(s) no cadastro")
        # Esta e a tela mais pesada do app: ate LIMITE_PARAM linhas, cada uma
        # com um seletor de sistema. Montar fora da tela e o que a mantem
        # instantanea - ver montagem_rapida.
        with self.montagem_rapida(self.quadro_param):
            for w in self.quadro_param.winfo_children():
                w.destroy()
            if not pares:
                ctk.CTkLabel(self.quadro_param,
                             text="Nenhuma transportadora com esse nome.",
                             font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                             anchor="w").pack(fill="x")
                return
            quadro = self.moldura_tabela(self.quadro_param)
            self.cabecalho_tabela(quadro, self.COLUNAS_PARAM)
            self.marcas_sistema = {}
            for nome, unidades in pares[:self.LIMITE_PARAM]:
                tem_email = bool(self.emails_da_transportadora(nome))
                self.linha_tabela(
                    quadro, self.COLUNAS_PARAM,
                    [nome, str(unidades), "ok" if tem_email else "sem e-mail", ""],
                    cores={2: COLOR_SUCCESS if tem_email else COLOR_ERROR},
                    widgets={3: lambda pai, n=nome: self._menu_sistema(pai, n)})
            sobra = len(pares) - self.LIMITE_PARAM
            if sobra > 0:
                ctk.CTkLabel(
                    self.quadro_param,
                    text=f"+ {sobra} não listada(s) aqui. Use a busca para marcar "
                         f"o sistema de uma delas — todas entram na janela de "
                         f"escolha do disparo.",
                    font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
                    anchor="w").pack(fill="x", pady=(6, 0))

    # --- cobranca de faturas do fechamento ---
    # O fechamento do financeiro trava quando a transportadora nao manda a
    # fatura dos CT-e do periodo. Ate aqui a cobranca saia a mao, um e-mail
    # por parceiro, relendo a planilha do ERP a cada vez.
    #
    # A planilha e o "Importacao de XML de Notas", que nao foi feita para
    # isto: quem le e normaliza e o modulo cobranca_financeira. Esta tela
    # cuida so do que o usuario decide - as datas do fechamento, o tamanho da
    # lista e para quem vai.
    TITULO_FINANCEIRO = {
        FECHAMENTO_QUINZENAL: "Fechamento Quinzenal — Envio de Fatura",
        FECHAMENTO_MENSAL: "Fechamento Mensal — Envio de Fatura",
    }
    ASSUNTO_FINANCEIRO = {
        FECHAMENTO_QUINZENAL: "Fechamento quinzenal — envio de fatura | FOTUS",
        FECHAMENTO_MENSAL: "Fechamento mensal — envio de fatura | FOTUS",
    }
    # Peso 6 na primeira coluna: razao social do ERP e longa ("FL BRASIL
    # HOLDING LOGISTICA E TRANSPORTE") e, com peso 4, o nome saia cortado
    # justamente onde o usuario precisa reconhecer de quem e a linha.
    COLUNAS_FINANCEIRO = [
        ("Transportadora", 6, "w"), ("CT-e sem fatura", 1, "center"),
        ("Valor no período", 2, "e"), ("E-mail de cobrança", 4, "w"),
    ]
    LIMITE_LISTAGEM_PADRAO = 15

    def _dia_da_semana(self, data):
        return fin.dia_da_semana(data)

    def _sugerir_fechamento(self, tipo, hoje=None):
        return fin.sugerir_fechamento(tipo, hoje)

    def _data_do_campo(self, entry, rotulo):
        """Lê dd/mm/aaaa de um campo. Devolve None e avisa se não der."""
        texto = str(entry.get() or "").strip()
        try:
            return datetime.strptime(texto, "%d/%m/%Y").date()
        except ValueError:
            messagebox.showwarning(
                "Data inválida",
                f"O campo \"{rotulo}\" precisa estar no formato dd/mm/aaaa.\n\n"
                f"Está assim: {texto or '(vazio)'}")
            return None

    def _dados_fechamento(self):
        """O que o usuário preencheu, já conferido. None se algo não serve."""
        prazo = self._data_do_campo(self.entry_prazo_fin, "Prazo para a fatura")
        if prazo is None:
            return None
        vencimento = self._data_do_campo(self.entry_venc_fin, "Vencimento")
        if vencimento is None:
            return None
        referencia = str(self.entry_ref_fin.get() or "").strip()
        if not referencia:
            messagebox.showwarning(
                "Falta a referência",
                "Preencha a referência do fechamento (ex.: 1ª quinz. "
                "Dezembro/2026). É o que diz ao transportador qual período "
                "está sendo cobrado.")
            return None
        return {
            "tipo": VALOR_FECHAMENTO.get(self.var_tipo_fin.get(),
                                         FECHAMENTO_QUINZENAL),
            "referencia": referencia,
            "prazo": prazo,
            "vencimento": vencimento,
            "horario": str(self.entry_hora_fin.get() or "").strip() or "meio-dia",
            "limite": self._limite_listagem(),
            "com_valor": bool(self.var_valor_fin.get()),
        }

    def _limite_listagem(self):
        """Quantos CT-e a tabela do e-mail mostra antes de virar resumo."""
        try:
            limite = int(str(self.entry_limite_fin.get() or "").strip())
        except ValueError:
            return self.LIMITE_LISTAGEM_PADRAO
        return max(0, limite)

    def _tabela_financeiro(self, grupo, limite, com_valor):
        """A relação de CT-e, ou o resumo quando a lista fica longa demais.

        Um parceiro do arquivo de teste tinha 68 documentos: a tabela inteira
        no corpo do e-mail vira uma parede que ninguém lê, e ainda assim o
        número e o valor precisam aparecer.
        """
        linhas = grupo["linhas"]
        total = fin.texto_valor(grupo["total"])
        if limite and len(linhas) > limite:
            return (
                '<div class="destaque">'
                f"<p>São <b>{len(linhas)} CT-e</b> emitidos no período, somando "
                f"<b>{total}</b>, ainda sem fatura lançada no nosso sistema.</p>"
                "<p>A relação completa é extensa e fica à disposição: é só "
                "responder a este e-mail que enviamos documento a documento.</p>"
                "</div>")

        cabecalho = ["<tr><th>CT-e</th><th>Nota fiscal</th><th>Emissão</th>"]
        if com_valor:
            cabecalho.append("<th>Valor</th>")
        corpo = ["".join(cabecalho) + "</tr>"]
        for linha in linhas:
            emissao = linha["emissao"].strftime("%d/%m/%Y") if linha["emissao"] else "—"
            celulas = [f"<td>{html.escape(linha['cte'])}</td>",
                       f"<td>{html.escape(linha['nf'])}</td>",
                       f"<td>{emissao}</td>"]
            if com_valor:
                celulas.append(f"<td>{fin.texto_valor(linha['valor'])}</td>")
            corpo.append("<tr>" + "".join(celulas) + "</tr>")
        if com_valor:
            corpo.append(
                f"<tr><th colspan=\"3\">Total — {len(linhas)} CT-e</th>"
                f"<th>{total}</th></tr>")
        else:
            corpo.append(f"<tr><th colspan=\"3\">Total — {len(linhas)} CT-e</th></tr>")
        return "<table>" + "".join(corpo) + "</table>"

    def gerar_html_financeiro(self, grupo, dados):
        """O corpo do e-mail de cobrança de fatura."""
        tipo = dados["tipo"]
        qual = "quinzenal" if tipo == FECHAMENTO_QUINZENAL else "mensal"
        prazo = dados["prazo"]
        paragrafos = [
            f"Prezados(as), <b>{html.escape(str(grupo['transportadora']))}</b>,",
            f"Estamos em <b>fechamento {qual}</b> e, como é de conhecimento "
            "dos senhores, temos prazo contábil para o lançamento de todos os "
            "CT-e relacionados.",
            "Solicitamos, por gentileza, o envio da fatura referente ao "
            f"fechamento <b>{html.escape(dados['referencia'])}</b> até o "
            f"<b>{html.escape(dados['horario'])} de "
            f"{self._dia_da_semana(prazo)}, {prazo:%d/%m}</b>.",
            "Lembramos que a fatura deve ter vencimento em "
            f"<b>{dados['vencimento']:%d/%m/%Y}</b>.",
        ]
        corpo = self._tabela_financeiro(grupo, dados["limite"], dados["com_valor"])
        corpo += (
            "<p>Caso alguma fatura já tenha sido enviada, pedimos a gentileza "
            "de nos reencaminhar junto com o boleto, para conferirmos o "
            "lançamento.</p>"
            "<p>Certos de vossa compreensão e parceria, ficamos no aguardo.</p>")
        return self.montar_email_transportadora(
            self.TITULO_FINANCEIRO.get(tipo, self.TITULO_FINANCEIRO[FECHAMENTO_QUINZENAL]),
            paragrafos, corpo, self.filial_atual, AREA_FINANCEIRO)

    # --- contatos do time financeiro, em copia ---
    #
    # Sao outra estrutura, e nao um apelido da de sempre: quem acompanha
    # atraso de entrega na unidade nao e quem concilia fatura. Misturar as
    # duas enchia a cobranca de fatura de gente da operacao e deixava o
    # financeiro de fora justamente do e-mail que ele precisa ver.
    def emails_financeiro_filial(self, sigla):
        """Financeiro da unidade, em cópia nas cobranças de fatura."""
        return self.tratar_emails(self.config_app.get(
            fin.chave_time_financeiro(sigla), ""))

    def emails_financeiro_geral(self):
        """Financeiro central, em cópia em toda cobrança de fatura."""
        return self.tratar_emails(
            self.config_app.get(fin.CHAVE_TIME_FINANCEIRO_GERAL, ""))

    def copia_da_cobranca_financeira(self, sigla=None):
        """Quem entra em cópia numa cobrança de fatura.

        Mesma regra da cobrança de atraso: o cadastro manda, e é lido na hora
        do envio, não quando a tela montou. O campo da tela soma a quem já
        está cadastrado, para incluir alguém pontualmente.
        """
        partes = [self.emails_financeiro_filial(sigla or self.sigla_filial()),
                  self.emails_financeiro_geral()]
        campo = getattr(self, "entry_cc_fin", None)
        if campo is not None and campo.winfo_exists():
            partes.append(campo.get())
        return self.unir_emails(*partes)

    def _guardar_time_financeiro(self, chave, emails):
        """Grava um contato financeiro, local e no banco. True se mudou."""
        valor = self.tratar_emails(emails)
        if self.config_app.get(chave, "") == valor:
            return False
        self.config_app[chave] = valor
        self.salvar_json(ARQUIVO_CONFIG_APP, self.config_app)
        # Falha aqui nao pode ser engolida: sem a fila, a sincronizacao
        # seguinte adota o config_app do banco e desfaz este contato.
        self._enviar_config_app(chave, valor)
        return True

    # --- cadastro de contato financeiro ---
    def email_financeiro(self, grupo):
        """E-mail de cobrança guardado para a raiz do CNPJ do parceiro."""
        return str(self.config_app.get(
            fin.chave_email_financeiro(grupo.get("raiz") or ""), "") or "").strip()

    def _guardar_email_financeiro(self, raiz, emails):
        """Grava o contato financeiro de um parceiro, local e no banco."""
        chave = fin.PREFIXO_EMAIL_FINANCEIRO + str(raiz or "")
        valor = self.tratar_emails(emails)
        if self.config_app.get(chave, "") == valor:
            return False
        self.config_app[chave] = valor
        self.salvar_json(ARQUIVO_CONFIG_APP, self.config_app)
        # Falha aqui nao pode ser engolida: sem a fila, a sincronizacao
        # seguinte adota o config_app do banco e desfaz este contato.
        self._enviar_config_app(chave, valor)
        return True

    def _guardar_contatos_da_tela(self):
        """Grava os campos de e-mail da tabela. Devolve quantos mudaram.

        Chamado pelo botão e também pelo disparo: quem acabou de digitar o
        contato e clicou direto em disparar não pode perder o que escreveu.
        """
        return sum(bool(self._guardar_email_financeiro(raiz, campo.get()))
                   for raiz, campo in getattr(self, "campos_email_fin", {}).items())

    def acao_salvar_contatos_financeiro(self):
        salvos = self._guardar_contatos_da_tela()
        self.log(f"💾 Contatos financeiros: {salvos} alterado(s).")
        messagebox.showinfo(
            "Contatos salvos",
            f"{salvos} contato(s) financeiro(s) alterado(s).\n\n"
            "Ficam guardados pela raiz do CNPJ, então valem para todas as "
            "filiais da mesma transportadora.")

    # --- importacao ---
    def acao_importar_financeiro(self):
        caminho = filedialog.askopenfilename(
            title="Planilha do financeiro (Importação de XML de Notas)",
            filetypes=[("Planilhas", "*.xls *.xlsx"), ("Todos", "*.*")])
        if not caminho:
            return
        # O mapa marca cada linha com a filial que tomou o servico: e ela
        # que decide o endereco de faturamento, a copia e o documento de
        # orientacoes que vai anexado.
        linhas, erro = fin.ler(caminho, MAPA_FILIAIS)
        if erro:
            self.log(f"❌ {erro}")
            messagebox.showerror("Planilha não lida", erro)
            return
        self.linhas_fin = linhas
        self.cancelados_fin = fin.contar_cancelados(linhas)
        unidades = sorted({l["unidade"] for l in linhas if l["unidade"]})
        self.log(f"📥 Planilha do financeiro: {len(linhas)} documento(s), "
                 f"{self.cancelados_fin} cancelado(s)"
                 + (f", {len(unidades)} unidade(s)." if unidades else "."))
        # Vai ao banco sempre: e daqui que vem o config_app, onde moram os
        # contatos financeiros. Se um colega cadastrou o e-mail de um parceiro
        # hoje de manha, a tabela precisa ja abrir com ele preenchido.
        self.sincronizar_contatos_e_historico()
        self.render_financeiro()

    def _grupos_financeiro(self):
        if not getattr(self, "linhas_fin", None):
            return []
        return fin.agrupar(self.linhas_fin,
                           incluir_cancelados=bool(self.var_cancelados_fin.get()),
                           por_unidade=True)

    # --- disparo ---
    def acao_disparar_financeiro(self):
        grupos = self._grupos_financeiro()
        if not grupos:
            messagebox.showwarning(
                "Sem planilha", "Importe a planilha do financeiro primeiro.")
            return
        dados = self._dados_fechamento()
        if dados is None:
            return

        self._guardar_contatos_da_tela()
        sem_contato = [g["transportadora"] for g in grupos
                       if not self.email_financeiro(g)]
        if sem_contato:
            self.log("⚠️ Sem e-mail de cobrança, serão pulados: "
                     + ", ".join(sem_contato))
        com_contato = [g for g in grupos if self.email_financeiro(g)]
        if not com_contato:
            messagebox.showwarning(
                "Nenhum contato financeiro",
                "Nenhum parceiro da planilha tem e-mail de cobrança "
                "cadastrado.\n\nPreencha a coluna \"E-mail de cobrança\" na "
                "tabela antes de disparar.")
            return

        pares = [(g["transportadora"], g["quantidade"]) for g in com_contato]
        escolhidas = self.escolher_transportadoras(
            f"{ROTULO_FECHAMENTO[dados['tipo']]}: quem vai ser cobrado",
            pares, rotulo_qtd="CT-e", rotulo_item="CT-e",
            aviso=(f"{len(sem_contato)} parceiro(s) ficaram de fora por não "
                   "terem e-mail de cobrança." if sem_contato else ""))
        if not escolhidas:
            self.log("Disparo do fechamento cancelado.")
            return

        self.limpar_anexos_financeiro_antigos()
        enviados, falhas = 0, 0
        for grupo in com_contato:
            if grupo["transportadora"] not in escolhidas:
                continue
            if self._enviar_financeiro(grupo, dados):
                enviados += 1
            else:
                falhas += 1
        self.log(f"✅ Fechamento: {enviados} cobrança(s) enviada(s), "
                 f"{falhas} falha(s).")
        messagebox.showinfo(
            "Disparo concluído",
            f"{enviados} cobrança(s) de fatura enviada(s).\n"
            f"{falhas} falha(s).\n"
            f"{len(sem_contato)} parceiro(s) sem e-mail de cobrança.")
        self.render_financeiro()

    def _mostrar_copia_financeira(self):
        """Diz na tela quantos contatos do cadastro já entram em cópia.

        Mostra a contagem, não os endereços: a lista inteira numa linha só
        empurrava a tabela para baixo, e quem quer conferir nome a nome abre
        a Gestão de Contatos, que é onde se edita.
        """
        campo = getattr(self, "lbl_copia_fin", None)
        if campo is None or not campo.winfo_exists():
            return
        unidade = self.emails_financeiro_filial(self.sigla_filial())
        geral = self.emails_financeiro_geral()
        def quantos(texto):
            return len([e for e in str(texto or "").split(";") if e.strip()])
        n_unidade, n_geral = quantos(unidade), quantos(geral)
        if not n_unidade and not n_geral:
            campo.configure(
                text="⚠️ Nenhum contato financeiro cadastrado: a cobrança sai "
                     "sem cópia interna. Cadastre em Gestão de Contatos → "
                     "Time financeiro.")
            return
        campo.configure(
            text=f"Já entram em cópia, do cadastro: {n_unidade} do financeiro "
                 f"da unidade e {n_geral} do financeiro central. "
                 f"Para mudar, use a Gestão de Contatos.")

    def anexo_orientacoes(self, unidade):
        """Gera o PDF de Orientações de Faturamento da filial. (caminho, erro).

        Gerado na hora, a cada disparo, e não guardado entre fechamentos: o
        CNPJ, o endereço de faturamento e as próprias regras saem do cadastro,
        e um PDF de ontem mandaria o parceiro faturar onde já não se fatura.
        """
        conteudo = orient.conteudo_cadastrado(self.config_app)
        sigla = self.sigla_filial(unidade)
        enderecos = orient.enderecos_da_filial(self.config_app, sigla)
        faltam = orient.contatos_que_faltam(conteudo.get("blocos"), enderecos)
        destino = os.path.join(PASTA_ANEXOS_FIN, orient.nome_do_arquivo(sigla))
        caminho, erro = orient.gerar(
            destino, conteudo, enderecos,
            cnpj=self.cnpj_da_filial(unidade), rodape=conteudo.get("rodape", ""))
        if caminho and faltam:
            # O PDF sai, mas sem a linha que falta. Quem recebe nao fica
            # sabendo para onde mandar o boleto, entao o aviso tem de aparecer.
            erro = ("sem endereço cadastrado para: " + ", ".join(faltam)
                    + ". O documento foi anexado sem essa linha.")
        return caminho, erro

    def cnpj_da_filial(self, unidade):
        """CNPJ da unidade, do mesmo mapa que separa a carga."""
        alvo = self.sigla_filial(unidade)
        for cnpj, nome in MAPA_FILIAIS.items():
            if nome.split(" - ")[0].upper() == alvo:
                return cnpj
        return ""

    def limpar_anexos_financeiro_antigos(self):
        """Apaga as relações de fechamentos passados.

        Elas ficam em disco porque o Outlook lê o arquivo depois do envio,
        mas não servem para nada depois que o fechamento virou: sem esta
        limpeza a pasta junta uma planilha por transportadora por quinzena.
        """
        if not os.path.isdir(PASTA_ANEXOS_FIN):
            return
        limite = time.time() - DIAS_ANEXO_FIN * 86400
        for nome in os.listdir(PASTA_ANEXOS_FIN):
            caminho = os.path.join(PASTA_ANEXOS_FIN, nome)
            try:
                if os.path.isfile(caminho) and os.path.getmtime(caminho) < limite:
                    os.remove(caminho)
            except OSError:
                pass

    def _enviar_financeiro(self, grupo, dados):
        email_to = self.email_financeiro(grupo)
        if not email_to:
            return False
        # A unidade do grupo manda: cada filial tem o seu financeiro em
        # copia, o seu CNPJ tomador e o seu endereco de faturamento.
        unidade = grupo.get("unidade") or self.filial_atual
        email_cc = self.copia_da_cobranca_financeira(self.sigla_filial(unidade))
        # A relação vai sempre, resumindo o corpo ou não: é dela que sai a
        # conciliação do outro lado, e e-mail não se filtra nem se soma.
        anexo, erro_anexo = fin.gerar_planilha(grupo, dados, PASTA_ANEXOS_FIN)
        if erro_anexo:
            self.log(f"⚠️ {grupo['transportadora']}: {erro_anexo} "
                     f"O e-mail saiu com a relação apenas no corpo.")
        # E o documento de orientações da FILIAL, que diz ao parceiro como
        # emitir e para onde mandar fatura e boleto.
        guia, erro_guia = self.anexo_orientacoes(unidade)
        if erro_guia:
            self.log(f"⚠️ Orientações de {unidade}: {erro_guia}")
        try:
            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)
            self._adicionar_destinatarios(mail, email_to, 1)
            self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
            mail.Subject = self.ASSUNTO_FINANCEIRO.get(
                dados["tipo"], self.ASSUNTO_FINANCEIRO[FECHAMENTO_QUINZENAL])
            mail.HTMLBody = self.gerar_html_financeiro(grupo, dados)
            self.anexar_logo(mail)
            if anexo:
                mail.Attachments.Add(anexo)
            if guia:
                mail.Attachments.Add(guia)
            mail.Send()
        except Exception as e:
            self.log(f"❌ {grupo['transportadora']}: {e}")
            return False
        self.log(f"📨 {grupo['transportadora']} ({unidade}): "
                 f"{grupo['quantidade']} CT-e "
                 f"({fin.texto_valor(grupo['total'])}) → {email_to}"
                 + (f" | relação em anexo: {os.path.basename(anexo)}"
                    if anexo else "")
                 + (f" | orientações: {os.path.basename(guia)}" if guia else ""))
        self.registrar_historico(
            grupo["transportadora"], grupo["quantidade"],
            filial=unidade, tipo=contab.TIPO_FINANCEIRO,
            destinatarios=self._texto_destinatarios(email_to, email_cc))
        return True

    # --- tela ---
    def show_cobranca_financeira(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Cobranças Financeiras")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)
        self.scroll_fin = passos = ctk.CTkScrollableFrame(
            self.main_frame, fg_color="transparent")
        passos.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        c1 = self.cartao(passos, 1, "Importar a planilha do financeiro",
                         "O relatório \"Importação de XML de Notas\" do ERP, "
                         "com os CT-e que ainda não têm fatura lançada.")
        linha1 = ctk.CTkFrame(c1, fg_color="transparent")
        linha1.pack(fill="x")
        ctk.CTkButton(
            linha1, text="📂  Escolher arquivo...", font=FONTE_CORPO, height=38,
            width=self.px(200), fg_color=COLOR_SIDEBAR,
            hover_color=COLOR_BTN_HOVER,
            command=self.acao_importar_financeiro).pack(side="left")
        # O resumo fica em linha propria, e nao ao lado do botao: com 15
        # transportadoras e o aviso dos cancelados ele passa de cem
        # caracteres e era cortado na borda do cartao.
        self.lbl_resumo_fin = ctk.CTkLabel(
            c1, text="Nenhuma planilha carregada.", font=FONTE_CORPO,
            text_color=COLOR_TEXTO_SUAVE, anchor="w", justify="left")
        self.lbl_resumo_fin.pack(fill="x", pady=(10, 0))
        self.quebrar_na_largura(self.lbl_resumo_fin)
        self.var_cancelados_fin = ctk.BooleanVar(value=False)
        self.chk_cancelados_fin = ctk.CTkCheckBox(
            c1, text="Incluir também os CT-e cancelados",
            variable=self.var_cancelados_fin, font=FONTE_APOIO,
            checkbox_width=18, checkbox_height=18,
            command=self.render_financeiro)
        self.chk_cancelados_fin.pack(anchor="w", pady=(10, 0))

        c2 = self.cartao(passos, 2, "Datas do fechamento",
                         "É o que muda a cada quinzena. Nada aqui é calculado "
                         "sozinho na hora do envio: vale o que estiver nos "
                         "campos.")
        self.var_tipo_fin = ctk.StringVar(value=ROTULO_FECHAMENTO[FECHAMENTO_QUINZENAL])
        ctk.CTkSegmentedButton(
            c2, values=[r for _v, r in FECHAMENTOS], variable=self.var_tipo_fin,
            font=FONTE_CORPO, height=34, selected_color=COLOR_SIDEBAR,
            selected_hover_color=COLOR_BTN_HOVER,
            command=self._trocar_tipo_fechamento).pack(anchor="w", pady=(0, 12))

        grade = ctk.CTkFrame(c2, fg_color="transparent")
        grade.pack(fill="x")
        for i in range(4):
            grade.grid_columnconfigure(i, weight=1)
        rotulos = ("Referência do fechamento", "Prazo para a fatura",
                   "Horário limite", "Vencimento da fatura")
        for i, texto in enumerate(rotulos):
            ctk.CTkLabel(grade, text=texto, font=FONTE_ROTULO,
                         text_color=COLOR_TEXTO_SUAVE, anchor="w").grid(
                row=0, column=i, sticky="w", padx=(0 if i == 0 else 12, 0),
                pady=(0, 4))
        self.entry_ref_fin = ctk.CTkEntry(grade, height=34, font=FONTE_CORPO,
                                          border_color=COLOR_BORDA)
        self.entry_ref_fin.grid(row=1, column=0, sticky="ew")
        self.entry_prazo_fin = ctk.CTkEntry(grade, height=34, font=FONTE_CORPO,
                                            border_color=COLOR_BORDA)
        self.entry_prazo_fin.grid(row=1, column=1, sticky="ew", padx=(12, 0))
        self.entry_hora_fin = ctk.CTkEntry(grade, height=34, font=FONTE_CORPO,
                                           border_color=COLOR_BORDA)
        self.entry_hora_fin.grid(row=1, column=2, sticky="ew", padx=(12, 0))
        self.entry_venc_fin = ctk.CTkEntry(grade, height=34, font=FONTE_CORPO,
                                           border_color=COLOR_BORDA)
        self.entry_venc_fin.grid(row=1, column=3, sticky="ew", padx=(12, 0))
        self.lbl_previa_fin = ctk.CTkLabel(
            c2, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w", justify="left")
        self.lbl_previa_fin.pack(fill="x", pady=(10, 0))
        self.quebrar_na_largura(self.lbl_previa_fin)
        for campo in (self.entry_ref_fin, self.entry_prazo_fin,
                      self.entry_hora_fin, self.entry_venc_fin):
            campo.bind("<KeyRelease>", lambda _e: self.atualizar_previa_fin())
        self._preencher_datas_fechamento(FECHAMENTO_QUINZENAL)

        c3 = self.cartao(passos, 3, "Como listar os CT-e",
                         "Alguns parceiros têm dezenas de documentos no "
                         "período. Passando do limite, o e-mail troca a "
                         "tabela pela contagem e pelo valor total.")
        opcoes = ctk.CTkFrame(c3, fg_color="transparent")
        opcoes.pack(fill="x")
        ctk.CTkLabel(opcoes, text="Listar até", font=FONTE_CORPO,
                     text_color=COLOR_TEXTO).pack(side="left")
        self.entry_limite_fin = ctk.CTkEntry(
            opcoes, width=self.px(70), height=32, font=FONTE_CORPO,
            justify="center", border_color=COLOR_BORDA)
        self.entry_limite_fin.insert(0, str(self.LIMITE_LISTAGEM_PADRAO))
        self.entry_limite_fin.pack(side="left", padx=8)
        ctk.CTkLabel(opcoes, text="CT-e por e-mail (0 = sempre listar tudo)",
                     font=FONTE_CORPO, text_color=COLOR_TEXTO).pack(side="left")
        self.var_valor_fin = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            c3, text="Mostrar o valor de cada CT-e e o total no e-mail",
            variable=self.var_valor_fin, font=FONTE_APOIO,
            checkbox_width=18, checkbox_height=18).pack(anchor="w", pady=(10, 0))

        c4 = self.cartao(passos, 4, "Para quem vai a cobrança",
                         "O contato financeiro é guardado pela raiz do CNPJ: "
                         "vale para todas as filiais da transportadora e já "
                         "vem preenchido nas próximas quinzenas.")
        linha4 = ctk.CTkFrame(c4, fg_color="transparent")
        linha4.pack(fill="x", pady=(0, 10))
        ctk.CTkLabel(linha4, text="Mais alguém em cópia, só neste disparo",
                     font=FONTE_ROTULO, text_color=COLOR_TEXTO_SUAVE,
                     anchor="w").pack(anchor="w", pady=(0, 4))
        self.entry_cc_fin = ctk.CTkEntry(
            linha4, height=34, font=FONTE_CORPO, border_color=COLOR_BORDA,
            placeholder_text="fulano@fotus.com.br; outro@fotus.com.br")
        self.entry_cc_fin.pack(fill="x")
        # Sem esta linha, o campo vazio dava a entender que a cobranca sairia
        # sem copia nenhuma - e quem tentasse "consertar" digitando aqui
        # estaria duplicando quem ja vem do cadastro.
        self.lbl_copia_fin = ctk.CTkLabel(
            linha4, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w", justify="left")
        self.lbl_copia_fin.pack(fill="x", pady=(6, 0))
        self.quebrar_na_largura(self.lbl_copia_fin)
        self._mostrar_copia_financeira()
        self.quadro_tabela_fin = ctk.CTkFrame(c4, fg_color="transparent")
        self.quadro_tabela_fin.pack(fill="x")

        acao = self.barra(self.main_frame)
        acao.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.main_frame.grid_rowconfigure(1, weight=0)
        self.main_frame.grid_rowconfigure(2, weight=0)
        dentro = ctk.CTkFrame(acao, fg_color="transparent")
        dentro.pack(fill="x", padx=18, pady=14)
        self.btn_disparar_fin = ctk.CTkButton(
            dentro, text="🚀  Disparar cobrança de fatura",
            font=("Segoe UI Semibold", 15), height=46, width=self.px(280),
            fg_color=COLOR_SUCCESS, hover_color="#1E8449", state="disabled",
            command=self.acao_disparar_financeiro)
        self.btn_disparar_fin.pack(side="left")
        self.botao_secundario(dentro, "💾  Salvar contatos",
                              self.acao_salvar_contatos_financeiro, 180).pack(
            side="left", padx=(10, 0))
        ctk.CTkLabel(
            dentro,
            text="Um e-mail por transportadora, com os CT-e dela.\n"
                 "Quem não tiver e-mail de cobrança é pulado e aparece no log.",
            font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE, anchor="w",
            justify="left").pack(side="left", padx=(16, 0))

        self.txt_log_operacoes = self.painel_log(self.main_frame, 2)
        self.render_financeiro()

    def _trocar_tipo_fechamento(self, _rotulo=None):
        self._preencher_datas_fechamento(
            VALOR_FECHAMENTO.get(self.var_tipo_fin.get(), FECHAMENTO_QUINZENAL))

    def _preencher_datas_fechamento(self, tipo):
        referencia, prazo, vencimento = self._sugerir_fechamento(tipo)
        for campo, valor in ((self.entry_ref_fin, referencia),
                             (self.entry_prazo_fin, prazo.strftime("%d/%m/%Y")),
                             (self.entry_venc_fin, vencimento.strftime("%d/%m/%Y"))):
            campo.delete(0, "end")
            campo.insert(0, valor)
        self.entry_hora_fin.delete(0, "end")
        self.entry_hora_fin.insert(0, "meio-dia")
        self.atualizar_previa_fin()

    def atualizar_previa_fin(self):
        """Mostra a frase do prazo montada, com o dia da semana da data."""
        if not hasattr(self, "lbl_previa_fin") or not self.lbl_previa_fin.winfo_exists():
            return
        try:
            prazo = datetime.strptime(
                str(self.entry_prazo_fin.get() or "").strip(), "%d/%m/%Y").date()
        except ValueError:
            self.lbl_previa_fin.configure(
                text="Prazo em formato não reconhecido — use dd/mm/aaaa.")
            return
        referencia = str(self.entry_ref_fin.get() or "").strip() or "(sem referência)"
        horario = str(self.entry_hora_fin.get() or "").strip() or "meio-dia"
        self.lbl_previa_fin.configure(
            text=f"No e-mail: \"…fatura referente ao fechamento {referencia} "
                 f"até o {horario} de {self._dia_da_semana(prazo)}, "
                 f"{prazo:%d/%m}\".")

    def render_financeiro(self):
        """Redesenha o resumo e a tabela de parceiros da planilha."""
        if not hasattr(self, "quadro_tabela_fin") or not self.quadro_tabela_fin.winfo_exists():
            return
        with self.montagem_rapida(self.quadro_tabela_fin):
            for w in self.quadro_tabela_fin.winfo_children():
                w.destroy()
            self.campos_email_fin = {}

            grupos = self._grupos_financeiro()
            if not grupos:
                self.btn_disparar_fin.configure(state="disabled")
                ctk.CTkLabel(self.quadro_tabela_fin,
                             text="Importe a planilha para ver os parceiros.",
                             font=FONTE_CORPO, text_color=COLOR_TEXTO_SUAVE).pack(
                    anchor="w", pady=10)
                return

            resumo = fin.resumo(grupos)
            cancelados = getattr(self, "cancelados_fin", 0)
            aviso = ""
            if cancelados and not self.var_cancelados_fin.get():
                aviso = (f" · {cancelados} CT-e cancelado(s) fora da conta — "
                         "marque a caixa acima para incluí-los")
            elif cancelados:
                aviso = f" · com os {cancelados} cancelado(s) incluídos"
            self.lbl_resumo_fin.configure(
                text=f"{resumo['parceiros']} transportadora(s) · "
                     f"{resumo['documentos']} CT-e sem fatura · "
                     f"{fin.texto_valor(resumo['total'])}{aviso}")

            quadro = self.moldura_tabela(self.quadro_tabela_fin)
            self.cabecalho_tabela(quadro, self.COLUNAS_FINANCEIRO)
            for grupo in grupos:
                nome = grupo["transportadora"]
                if len(grupo["cnpjs"]) > 1:
                    nome += f"  ({len(grupo['cnpjs'])} CNPJs)"

                def campo(master, g=grupo):
                    entry = ctk.CTkEntry(
                        master, height=30, font=FONTE_CORPO,
                        border_color=COLOR_BORDA, width=self.px(260),
                        placeholder_text="faturamento@transportadora.com.br")
                    guardado = self.email_financeiro(g)
                    if guardado:
                        entry.insert(0, guardado)
                    self.campos_email_fin[g["raiz"]] = entry
                    return entry

                self.linha_tabela(
                    quadro, self.COLUNAS_FINANCEIRO,
                    [nome, grupo["quantidade"], fin.texto_valor(grupo["total"]), ""],
                    widgets={3: campo})
            self.btn_disparar_fin.configure(state="normal")

    # --- teste de e-mails ---
    # Mandar o primeiro e-mail de um modelo novo direto para a transportadora
    # e descobrir o erro de portugues, o campo em branco ou o bloco que nao
    # devia aparecer DEPOIS que ele saiu. Esta tela monta qualquer um dos
    # modelos com dados inventados e manda so para quem for digitado aqui.
    #
    # Tres garantias, e elas sao o motivo da tela existir:
    # 1. o destinatario sai EXCLUSIVAMENTE do campo desta tela - nenhum
    #    endereco de transportadora e lido em lugar nenhum deste fluxo;
    # 2. nada e registrado na Contabilizacao e nenhum comprovante e marcado
    #    como pedido, entao testar nao contamina a apuracao nem faz a cobranca
    #    de verdade pular um documento;
    # 3. o assunto vai com [TESTE] na frente, para ninguem confundir com uma
    #    cobranca real se a mensagem for encaminhada.
    TESTE_TRANSPORTADORA = "TRANSPORTADORA EXEMPLO LTDA"
    FILIAL_TESTE = "SP - São Paulo"
    MODELOS_TESTE = (
        ("cobranca", "Cobrança de atraso"),
        ("preventivo", "Acompanhamento preventivo"),
        ("xml", "Cobrança XML CTE"),
        ("comprovante", "Comprovante de entrega"),
        ("param_geral", "Parametrização: transportador novo"),
        ("param_comprovante", "Parametrização: comprovantes"),
        ("param_baixa", "Parametrização: baixa de entregas"),
        ("fin_quinzenal", "Financeiro: fechamento quinzenal"),
        ("fin_mensal", "Financeiro: fechamento mensal"),
        ("fin_longo", "Financeiro: lista longa (vira resumo)"),
    )
    ROTULO_MODELO_TESTE = dict(MODELOS_TESTE)
    VALOR_MODELO_TESTE = {r: v for v, r in MODELOS_TESTE}

    def _modelo_teste(self):
        return self.VALOR_MODELO_TESTE.get(self.var_modelo_teste.get(), "cobranca")

    def _dados_teste(self, modelo):
        """Planilha inventada para o modelo escolhido.

        Datas relativas a hoje: um e-mail de teste com data de 2024 passa a
        impressao de que o app esta lendo dado velho.
        """
        hoje = date.today()
        if modelo == "cobranca":
            return pd.DataFrame([
                {"NF": "000111222", "CTRC": "CTE-9001", "Destino": "SP/CIDADE EXEMPLO",
                 "Prev. entrega": (hoje - timedelta(days=9)).strftime("%d/%m/%Y"),
                 "Situação": "Fora do prazo - Em Trânsito", "Dias em Atraso": 9},
                {"NF": "000111223", "CTRC": "CTE-9002", "Destino": "MG/CIDADE EXEMPLO",
                 "Prev. entrega": (hoje - timedelta(days=4)).strftime("%d/%m/%Y"),
                 "Situação": "Fora do prazo - Em Trânsito", "Dias em Atraso": 4},
            ])
        if modelo == "preventivo":
            return pd.DataFrame([
                {"NF": "000333444", "Destino": "RS/CIDADE EXEMPLO",
                 "Prev. entrega": (hoje + timedelta(days=1)).strftime("%d/%m/%Y")},
                {"NF": "000333445", "Destino": "PR/CIDADE EXEMPLO",
                 "Prev. entrega": (hoje + timedelta(days=3)).strftime("%d/%m/%Y")},
            ])
        if modelo == "xml":
            # Acima de 5 dias, senao o proprio gerador descarta a linha.
            return pd.DataFrame([
                {"Remetente": "FOTUS SP", "NF": "000555666",
                 "Emissão": (hoje - timedelta(days=12)).strftime("%d/%m/%Y"),
                 "Destino": "BA/CIDADE EXEMPLO"},
                {"Remetente": "FOTUS SP", "NF": "000555667",
                 "Emissão": (hoje - timedelta(days=8)).strftime("%d/%m/%Y"),
                 "Destino": "GO/CIDADE EXEMPLO"},
            ])
        if modelo.startswith("fin_"):
            # Quarenta documentos no modelo "longo" para passar do limite e
            # mostrar o resumo; seis nos outros, que cabem na tabela.
            quantos = 40 if modelo == "fin_longo" else 6
            linhas = [
                {"transportadora": self.TESTE_TRANSPORTADORA,
                 "cnpj": "00000000000191", "cte": str(90100 + i),
                 "nf": str(215600 + i),
                 "emissao": datetime.combine(hoje - timedelta(days=16 - (i % 14)),
                                             datetime.min.time()),
                 "valor": 180.0 + i * 37.5, "cancelado": False,
                 "situacao": "Uso autorizado"}
                for i in range(quantos)]
            grupos = fin.agrupar(linhas)
            return grupos[0] if grupos else None
        if modelo == "comprovante":
            return [
                {"unidade": "SP", "ctrc": "CTE-9101",
                 "entrega": datetime.combine(hoje - timedelta(days=6), datetime.min.time())},
                {"unidade": "SP", "ctrc": "CTE-9102",
                 "entrega": datetime.combine(hoje - timedelta(days=3), datetime.min.time())},
            ]
        return None

    def _html_teste(self, modelo, sistema):
        """Monta o corpo do modelo escolhido, fingindo o sistema marcado.

        A marca do sistema e gravada so na memoria e desfeita no finally: ela
        decide o texto do e-mail, e uma transportadora inventada nao pode
        sobrar no config_app - de la ela iria para o banco na proxima
        gravacao e apareceria nas telas de verdade.
        """
        nome = self.TESTE_TRANSPORTADORA
        chave = chave_sistema_transportadora(nome)
        antes = {"sistema": self.config_app.get(chave),
                 "filial": self.filial_atual, "xml": self.filial_xml}
        self.config_app[chave] = sistema
        # Os geradores assinam o e-mail com a filial da planilha que estiver
        # carregada. Aqui nao ha planilha: sem isso a assinatura sairia
        # "Geral" e o teste nao mostraria o cabecalho que o transportador ve.
        self.filial_atual = self.filial_xml = self.FILIAL_TESTE
        try:
            if modelo == "cobranca":
                return self.gerar_html_cobranca(nome, self._dados_teste(modelo))
            if modelo == "preventivo":
                return self.gerar_html_preventivo(nome, self._dados_teste(modelo))
            if modelo == "xml":
                return self.gerar_html_cobranca_xml(nome, self._dados_teste(modelo))
            if modelo == "comprovante":
                return self.gerar_html_comprovante(nome, self._dados_teste(modelo))
            if modelo.startswith("fin_"):
                return self.gerar_html_financeiro(self._dados_teste(modelo),
                                                  self._fechamento_de_teste(modelo))
            modalidade = {"param_geral": PARAM_GERAL,
                          "param_comprovante": PARAM_COMPROVANTE,
                          "param_baixa": PARAM_BAIXA}.get(modelo, PARAM_GERAL)
            return self.gerar_html_parametrizacao(nome, modalidade)
        finally:
            if antes["sistema"] is None:
                self.config_app.pop(chave, None)
            else:
                self.config_app[chave] = antes["sistema"]
            self.filial_atual, self.filial_xml = antes["filial"], antes["xml"]

    def _fechamento_de_teste(self, modelo):
        """Datas de exemplo do fechamento, calculadas de hoje."""
        tipo = FECHAMENTO_MENSAL if modelo == "fin_mensal" else FECHAMENTO_QUINZENAL
        referencia, prazo, vencimento = self._sugerir_fechamento(tipo)
        return {"tipo": tipo, "referencia": referencia, "prazo": prazo,
                "vencimento": vencimento, "horario": "meio-dia",
                "limite": self.LIMITE_LISTAGEM_PADRAO, "com_valor": True}

    def _assunto_teste(self, modelo):
        if modelo.startswith("param_"):
            modalidade = {"param_geral": PARAM_GERAL,
                          "param_comprovante": PARAM_COMPROVANTE,
                          "param_baixa": PARAM_BAIXA}[modelo]
            base = self.ASSUNTO_PARAM[modalidade]
        elif modelo.startswith("fin_"):
            base = self.ASSUNTO_FINANCEIRO[
                self._fechamento_de_teste(modelo)["tipo"]]
        else:
            base = {
                "cobranca": "Pendência de Entrega — FOTUS Distribuidora Solar",
                "preventivo": "Acompanhamento Preventivo de Entrega — FOTUS",
                "xml": "Pendência de XML/CT-e — FOTUS Distribuidora Solar",
                "comprovante": "Solicitação de Comprovante de Entrega — FOTUS",
            }[modelo]
        return f"[TESTE] {base}"

    def _destinatarios_teste(self):
        return self.tratar_emails(self.entry_para_teste.get())

    def acao_previa_teste(self):
        """Abre o e-mail no navegador, sem enviar nada a ninguem."""
        modelo = self._modelo_teste()
        try:
            corpo = self._html_teste(modelo, self._sistema_teste())
        except Exception as e:
            messagebox.showerror("Erro ao montar", str(e))
            return
        if not corpo:
            messagebox.showwarning(
                "Sem conteúdo",
                "Este modelo não gerou corpo com os dados de exemplo.")
            return
        destino = os.path.join(DIR_DADOS, "previa_email_teste.html")
        with open(destino, "w", encoding="utf-8") as f:
            # A logo vai por cid: no Outlook, que o navegador nao resolve - a
            # previa mostra o texto e a tabela, nao o cabecalho com a imagem.
            f.write(corpo)
        os.startfile(destino)
        self.log(f"👁️ Prévia aberta no navegador: {os.path.basename(destino)}")

    def _sistema_teste(self):
        return VALOR_SISTEMA.get(self.var_sistema_teste.get(), SISTEMA_NENHUM)

    def acao_enviar_teste(self):
        """Envia o modelo escolhido SO para os endereços desta tela."""
        para = self._destinatarios_teste()
        if not para:
            messagebox.showwarning(
                "Sem destinatário",
                "Digite ao menos um e-mail da equipe para receber o teste.")
            return
        modelo = self._modelo_teste()
        rotulo = self.ROTULO_MODELO_TESTE[modelo]
        if not messagebox.askyesno(
                "Enviar teste",
                f"Enviar o modelo \"{rotulo}\" para:\n\n{para}\n\n"
                f"Nada será registrado na Contabilização."):
            return
        try:
            corpo = self._html_teste(modelo, self._sistema_teste())
            if not corpo:
                messagebox.showwarning(
                    "Sem conteúdo",
                    "Este modelo não gerou corpo com os dados de exemplo.")
                return
            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)
            # Nenhuma copia: o teste vai so para quem foi digitado aqui.
            self._adicionar_destinatarios(mail, para, 1)
            mail.Subject = self._assunto_teste(modelo)
            mail.HTMLBody = corpo
            self.anexar_logo(mail)
            if modelo.startswith("param_"):
                achados, _faltando = self._anexos_parametrizacao()
                for caminho in achados:
                    mail.Attachments.Add(caminho)
            # No fechamento o anexo e parte do que se esta testando: sem ele
            # o ensaio nao mostra o e-mail que o transportador recebe.
            if modelo.startswith("fin_"):
                anexo, erro = fin.gerar_planilha(
                    self._dados_teste(modelo), self._fechamento_de_teste(modelo),
                    PASTA_ANEXOS_FIN)
                if anexo:
                    mail.Attachments.Add(anexo)
                elif erro:
                    self.log(f"⚠️ Teste: {erro}")
            mail.Send()
        except Exception as e:
            self.log(f"❌ Teste não enviado: {e}")
            messagebox.showerror("Erro no envio", str(e))
            return
        self.log(f"🧪 Teste enviado — {rotulo} → {para}")
        messagebox.showinfo("Enviado", f"Teste enviado para:\n{para}")

    def show_teste_emails(self):
        self.limpar_main_frame()
        self.lbl_page_title.configure(text="Teste de E-mails")

        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(0, weight=1)
        passos = ctk.CTkScrollableFrame(self.main_frame, fg_color="transparent")
        passos.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        c1 = self.cartao(passos, 1, "Escolher o modelo",
                         "Monta o e-mail com uma transportadora e notas "
                         "inventadas. Nenhum dado da operação é usado.")
        self.var_modelo_teste = ctk.StringVar(
            value=self.ROTULO_MODELO_TESTE["cobranca"])
        ctk.CTkOptionMenu(
            c1, values=[r for _v, r in self.MODELOS_TESTE],
            variable=self.var_modelo_teste, width=self.px(340), height=36,
            font=FONTE_CORPO, fg_color=COLOR_SIDEBAR,
            button_color=COLOR_BTN_HOVER,
            command=lambda _v=None: self._descrever_teste()).pack(anchor="w")
        self.lbl_teste_modelo = ctk.CTkLabel(
            c1, text="", font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE,
            anchor="w", justify="left")
        self.lbl_teste_modelo.pack(fill="x", pady=(10, 0))
        self.quebrar_na_largura(self.lbl_teste_modelo)

        c2 = self.cartao(passos, 2, "Fingir qual sistema a transportadora usa",
                         "Muda o trecho de parametrização do e-mail. Serve "
                         "para ver os quatro textos sem precisar remarcar "
                         "ninguém no cadastro de verdade.")
        self.var_sistema_teste = ctk.StringVar(value=ROTULO_SISTEMA[SISTEMA_SSW])
        ctk.CTkSegmentedButton(
            c2, values=[r for _v, r in SISTEMAS], variable=self.var_sistema_teste,
            font=FONTE_CORPO, height=36, selected_color=COLOR_SIDEBAR,
            selected_hover_color=COLOR_BTN_HOVER).pack(anchor="w", fill="x")

        c3 = self.cartao(passos, 3, "Para quem mandar",
                         "Só estes endereços recebem. Nenhum e-mail de "
                         "transportadora é lido nesta tela.")
        self.entry_para_teste = ctk.CTkEntry(
            c3, height=36, font=FONTE_CORPO, border_color=COLOR_BORDA,
            placeholder_text="nome@fotus.com.br; outro@fotus.com.br")
        self.entry_para_teste.pack(fill="x")
        atalhos = ctk.CTkFrame(c3, fg_color="transparent")
        atalhos.pack(fill="x", pady=(10, 0))
        ctk.CTkLabel(atalhos, text="Usar o time de:", font=FONTE_APOIO,
                     text_color=COLOR_TEXTO_SUAVE).pack(side="left", padx=(0, 8))
        for sigla in SIGLAS_TIMES:
            if not self.config_times.get(sigla):
                continue
            ctk.CTkButton(
                atalhos, text=sigla, font=FONTE_APOIO, height=26, width=44,
                fg_color="transparent", border_width=1, border_color=COLOR_BORDA,
                text_color=COLOR_SIDEBAR, hover_color=COLOR_SUPERFICIE,
                command=lambda s=sigla: self._usar_time_no_teste(s)).pack(
                side="left", padx=2)

        acao = self.barra(self.main_frame)
        acao.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.main_frame.grid_rowconfigure(1, weight=0)
        self.main_frame.grid_rowconfigure(2, weight=0)
        dentro = ctk.CTkFrame(acao, fg_color="transparent")
        dentro.pack(fill="x", padx=18, pady=14)
        ctk.CTkButton(
            dentro, text="📨  Enviar teste", font=("Segoe UI Semibold", 15),
            height=46, width=self.px(200), fg_color=COLOR_SUCCESS,
            hover_color="#1E8449", command=self.acao_enviar_teste).pack(side="left")
        self.botao_secundario(dentro, "👁️  Ver prévia sem enviar",
                              self.acao_previa_teste, 220).pack(
            side="left", padx=(10, 0))
        ctk.CTkLabel(
            dentro,
            text="O assunto vai com [TESTE] na frente.\nNada entra na "
                 "Contabilização e nenhum comprovante é marcado como pedido.",
            font=FONTE_APOIO, text_color=COLOR_TEXTO_SUAVE, anchor="w",
            justify="left").pack(side="left", padx=(16, 0))

        self.txt_log_operacoes = self.painel_log(self.main_frame, 2)
        self._descrever_teste()

    DESCRICAO_TESTE = {
        "cobranca": "Duas notas fora do prazo, uma com 9 dias de atraso.",
        "preventivo": "Duas notas com entrega prevista para os próximos dias.",
        "xml": "Duas notas sem XML, emitidas há mais de uma semana. O texto "
               "usa o e-mail do EDI cadastrado na tela de Cobrança XML CTE.",
        "comprovante": "Dois CT-e entregues e sem canhoto. O trecho de "
                       "parametrização muda conforme o sistema escolhido "
                       "acima.",
        "param_geral": "A tabela dos sete códigos, com os quatro marcos em "
                       "negrito, mais os sete anexos.",
        "param_comprovante": "A mesma tabela, com o 61 em negrito e o texto "
                             "voltado a quem entrega e não manda o canhoto.",
        "param_baixa": "A mesma tabela, com os códigos de movimentação em "
                       "negrito e o 61 fora do destaque.",
        "fin_quinzenal": "Seis CT-e sem fatura, com valor e total, e o prazo "
                         "montado a partir das datas sugeridas para hoje.",
        "fin_mensal": "O mesmo, no texto do fechamento mensal.",
        "fin_longo": "Quarenta CT-e: passa do limite de 15 e o e-mail troca a "
                     "tabela pela contagem e pelo valor total.",
    }

    def _descrever_teste(self):
        if hasattr(self, "lbl_teste_modelo") and self.lbl_teste_modelo.winfo_exists():
            self.lbl_teste_modelo.configure(
                text=self.DESCRICAO_TESTE.get(self._modelo_teste(), ""))

    def _usar_time_no_teste(self, sigla):
        """Soma o time da unidade ao campo, sem apagar o que ja esta la."""
        atual = self.entry_para_teste.get()
        juntos = self.unir_emails(atual, self.config_times.get(sigla, ""))
        self.entry_para_teste.delete(0, "end")
        self.entry_para_teste.insert(0, juntos)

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
        # Duas tabelas de uma vez, ate LIMITE_RANKING + LIMITE_DETALHE linhas.
        with self.montagem_rapida(master):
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

        # Sem pre-preenchimento: o time sai do cadastro no envio
        # (copia_da_cobranca_xml). Ver a nota em acao_upload.
        self.entry_cc_xml.delete(0, "end")

    def acao_upload_xml(self):
        arquivos = filedialog.askopenfilenames(
            title="Planilhas de XML pendente (uma ou várias unidades)",
            filetypes=[("Excel", "*.xlsx *.xls")])
        if not arquivos: return
        try:
            lidos = []
            for caminho in arquivos:
                lidos.append(carga.ler_um(caminho))
            df = carga.juntar(lidos)
            if df.empty:
                messagebox.showerror("Erro", "Nenhuma linha nas planilhas escolhidas.")
                return

            if 'Transportador' not in df.columns:
                messagebox.showerror("Erro", "Coluna 'Transportador' não encontrada na planilha.")
                return

            # Unidade linha a linha, como no Painel de Disparo.
            self.dfs_xml, resumo_xml = carga.separar(df, MAPA_FILIAIS)
            self.filial_xml = next(iter(self.dfs_xml), "Geral")

            self.df_xml = df
            
            novas_transp_adicionadas = self._sincronizar_novas_transportadoras(df['Transportador'].unique())

            transps = sorted(list(df['Transportador'].unique()))
            self.opt_transp_individual_xml.configure(values=transps)
            if transps:
                self.opt_transp_individual_xml.set(transps[0])

            self.btn_disparar_xml_lote.configure(state="normal")
            self.btn_disparar_individual_xml.configure(state="normal")

            self.log(f"✅ XML: {len(df)} registros em "
                     f"{len(self.dfs_xml)} unidade(s).")
            for unidade, fatia in self.dfs_xml.items():
                self._avisar_sem_contato(fatia['Transportador'].unique(), unidade)
            # Confirmacao no proprio passo 1, como no painel de disparo: o log
            # fica no rodape e o usuario precisa ver ali que o arquivo entrou.
            if hasattr(self, "lbl_arquivo_xml"):
                self.lbl_arquivo_xml.configure(
                    text=(carga.texto_do_resumo(resumo_xml, len(arquivos))
                          + f" · {len(transps)} transportadores"),
                    text_color=COLOR_SUCCESS)

            self.entry_cc_xml.delete(0, "end")

            if novas_transp_adicionadas > 0:
                resp = messagebox.askyesno("Novas Transportadoras", f"Foram detectadas {novas_transp_adicionadas} novas transportadoras sem e-mail cadastrado.\nDeseja preencher os e-mails agora na tela de Gestão de Contatos?")
                if resp:
                    self.show_cadastro()
                    return
        except Exception as e: 
            messagebox.showerror("Erro", f"Falha ao ler planilha: {str(e)}")

    def gerar_html_cobranca_xml(self, transportadora, df_pendencias, unidade=None):
        """O corpo da cobrança de XML. `unidade` manda; sem ela, a da planilha."""
        unidade = unidade or self.filial_xml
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
        edi = self._email_edi()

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
            tabela_html, unidade, AREA_XML)

    def _email_edi(self):
        """O endereco do EDI que a tela de Cobranca XML CTE guarda.

        A tela de Teste de E-mails monta o mesmo corpo sem ter esse campo na
        frente: ler o widget direto levantaria AttributeError.
        """
        campo = getattr(self, "entry_email_edi", None)
        if campo is None or not campo.winfo_exists():
            return ""
        return str(campo.get() or "").strip()

    def _edi_preenchido(self):
        """Barra o disparo de XML sem o endereco do EDI.

        E o unico dado que o e-mail precisa e que nao vem da planilha: sem
        ele o transportador recebe o pedido sem saber para onde responder.
        """
        if self._email_edi():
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
        fatias = self.fatias_xml()
        if not fatias: return
        varias = len(fatias) > 1

        # A escolha é por NOME: quem está em mais de uma unidade recebe um
        # e-mail por unidade, cada um com o time daquela filial em cópia.
        total = {}
        for fatia in fatias.values():
            for nome, qtd in self._pares_para_escolha(fatia, "Transportador"):
                total[nome] = total.get(nome, 0) + qtd
        escolhidas = self.escolher_transportadoras(
            "Cobrança de XML: quem vai ser cobrado",
            sorted(total.items(), key=lambda par: par[0].upper()),
            filial=None if varias else self.filial_xml,
            aviso=(f"{len(fatias)} unidades carregadas. Quem tem CT-e pendente "
                   "em mais de uma recebe um e-mail por unidade."
                   if varias else ""))
        if not escolhidas:
            self.log("⏹️ Disparo de XML cancelado.")
            return

        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")

        count = 0
        for unidade, df in fatias.items():
            if varias:
                self.log(f"--- {unidade} ---")
            email_cc = self.copia_da_cobranca_xml(self.sigla_filial(unidade))
            for t in escolhidas:
                df_t = df[df['Transportador'].astype(str) == t]
                if df_t.empty: continue
                email_to = self.emails_da_transportadora(t, unidade)
                corpo = self.gerar_html_cobranca_xml(t, df_t, unidade)
                if not corpo: continue
                try:
                    if not email_to:
                        self.log(f"⚠️ Pulei {t}: Sem e-mail cadastrado em {unidade}.")
                        continue
                    outlook = win32.Dispatch('Outlook.Application')
                    mail = outlook.CreateItem(0)
                    self._adicionar_destinatarios(mail, email_to, 1)
                    if email_cc:
                        self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                    mail.Subject = f"Pendência de Arquivo XML (CTE) - {t} ({unidade}) - {datetime.now().strftime('%d/%m/%Y')}"

                    self.anexar_logo(mail)

                    mail.HTMLBody = corpo
                    mail.Send()
                    self.registrar_historico(
                        t, len(df_t), filial=unidade, tipo=contab.TIPO_XML,
                        destinatarios=self._texto_destinatarios(email_to, email_cc))
                    self.log(f"✅ E-mail XML enviado para {t} ({unidade}).")
                    count += 1
                    self.respiro()
                except Exception as e:
                    self.log(f"❌ Falha ao enviar para {t} ({unidade}): {str(e)}")
        self.log(f"🚀 Disparo em lote concluído. {count} e-mails enviados.")
        messagebox.showinfo("Disparo Concluído",
                            f"{count} e-mails de cobrança XML enviados em "
                            f"{len(fatias)} unidade(s).")

    def acao_disparar_individual_xml(self):
        target = self.opt_transp_individual_xml.get()
        if not target or target == "Carregue a planilha...": return
        if not self._edi_preenchido(): return

        # Uma fatia por unidade: a transportadora que atende duas filiais
        # recebe um e-mail de cada, e não um só com tudo misturado.
        por_unidade = {}
        for unidade, df in self.fatias_xml().items():
            fatia = df[df['Transportador'].astype(str) == target]
            if not fatia.empty:
                por_unidade[unidade] = fatia
        if not por_unidade: return
        total = sum(len(d) for d in por_unidade.values())

        resp = messagebox.askyesno(
            "Confirmar Disparo Individual",
            f"Deseja enviar cobrança XML APENAS para {target}?"
            + (f"\n\nSão {len(por_unidade)} e-mail(s), um por unidade: "
               f"{', '.join(por_unidade)} ({total} registros)."
               if len(por_unidade) > 1 else ""))
        if not resp: return

        if self.sincronizar_contatos_e_historico():
            self.log("☁️ Contatos sincronizados em tempo real via Supabase.")

        enviados = 0
        for unidade, df_target in por_unidade.items():
            email_to = self.emails_da_transportadora(target, unidade)
            email_cc = self.copia_da_cobranca_xml(self.sigla_filial(unidade))

            corpo = self.gerar_html_cobranca_xml(target, df_target, unidade)
            if not corpo:
                self.log(f"⏹️ {unidade}: nada com mais de 5 dias para {target}.")
                continue

            try:
                if not email_to:
                    self.log(f"⚠️ Sem e-mail para {target} em {unidade}.")
                    continue
                outlook = win32.Dispatch('Outlook.Application')
                mail = outlook.CreateItem(0)
                self._adicionar_destinatarios(mail, email_to, 1)
                if email_cc: self._adicionar_destinatarios(mail, email_cc, 2, evitar=email_to)
                mail.Subject = f"Pendência de Arquivo XML (CTE) - {target} ({unidade}) - {datetime.now().strftime('%d/%m/%Y')}"

                self.anexar_logo(mail)

                mail.HTMLBody = corpo
                mail.Send()
                # A tela de XML tem unidade propria, detectada na planilha, e
                # ela pode nao ser a filial em foco no topo do app. Sem passar
                # isto o disparo entrava na Contabilizacao pela unidade errada.
                self.registrar_historico(
                    target, len(df_target), filial=unidade, tipo=contab.TIPO_XML,
                    destinatarios=self._texto_destinatarios(email_to, email_cc))
                self.log(f"✅ E-mail XML individual enviado para {target} ({unidade}).")
                enviados += 1
            except Exception as e:
                self.log(f"❌ Falha ao enviar individual para {target} ({unidade}): {str(e)}")
                messagebox.showerror("Erro", str(e))
                return
        if enviados:
            messagebox.showinfo("Sucesso",
                                f"{enviados} e-mail(s) enviados para {target}!")
        else:
            messagebox.showinfo("Aviso",
                                f"Não há notas com mais de 5 dias de pendência "
                                f"para {target}.")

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
        # O respiro e o mesmo pady das celulas abaixo. Quando _linha_grade
        # ganhou o parametro, esta chamada ficou para tras e a previa parou
        # de montar - sem previa, o botao de gerar nunca saia de "desativado".
        linha = self._linha_grade(quadro, self.COLUNAS_ENTREGAS, COLOR_CARD, 7)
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