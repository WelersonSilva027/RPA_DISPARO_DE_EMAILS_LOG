# -*- coding: utf-8 -*-
"""Monta o PDF de Orientacoes Obrigatorias de Faturamento, um por filial.

Este modulo e o MOTOR do documento, e nao o documento. Nada do que a Fotus
combina com os parceiros mora aqui: nem o CNPJ, nem o endereco para onde o
transportador manda DACTE e boleto, nem as regras de fechamento. Tudo isso
vem de fora, da tabela config_app no Supabase, pela mesma razao que as
credenciais do SSW: o repositorio e publico, e o ZIP da release tambem.

O que fica no fonte e so a forma - cabecalho, cores, como uma lista e uma
tabela sao desenhadas. Trocar uma data de fechamento ou um e-mail nao exige
versao nova do aplicativo; e edicao na tela de Gestao de Contatos.

O conteudo chega como uma lista de blocos, cada um com um `tipo` que este
modulo sabe desenhar:

    {"tipo": "lista",    "titulo": ..., "intro": ..., "itens": [...], "nota": ...}
    {"tipo": "tabela",   "titulo": ..., "linhas": [[esquerda, direita], ...]}
    {"tipo": "destaque", "titulo": ..., "texto": ...}
    {"tipo": "contatos", "titulo": ..., "linhas": [{"rotulo":..., "chave":...}]}

Em "contatos" a linha nao traz o endereco: traz a CHAVE dele. O endereco sai
do dicionario `enderecos`, montado na hora com o que esta cadastrado para
aquela filial. Assim o mesmo conteudo serve as oito unidades, e o e-mail de
uma nunca vaza no documento de outra.
"""
import os
import re

try:
    from fpdf import FPDF
    from fpdf.enums import XPos, YPos
except ImportError:  # pragma: no cover - so acontece em ambiente incompleto
    FPDF = None


# Paleta da Fotus, a mesma do app e dos relatorios de entrega.
AZUL = (27, 59, 111)
AZUL_CLARO = (232, 240, 250)
AMARELO = (242, 195, 0)
AMARELO_CLARO = (255, 249, 224)
CINZA = (90, 95, 105)
PRETO = (33, 37, 41)
BRANCO = (255, 255, 255)
BORDA = (210, 215, 225)

MARGEM = 15.0
LARGURA_A4 = 210.0
UTIL = LARGURA_A4 - 2 * MARGEM

TIPOS = ("lista", "tabela", "destaque", "contatos")

# Onde o conteudo mora, na tabela config_app do Supabase. Mesma solucao da
# parametrizacao do SSW: chave/valor, sem DDL, e editavel pela tela sem
# precisar de versao nova do aplicativo.
PREFIXO_EMAIL_CTE = "faturamento_cte:"     # um por filial
CHAVE_EMAIL_EDI = "faturamento_edi"        # um so, de todas
CHAVE_CONTEUDO = "faturamento_orientacoes"  # o documento, em JSON

# As chaves que um bloco de contatos pode pedir. "cte" muda por filial;
# "edi" e o mesmo para todas.
CHAVE_CTE = "cte"
CHAVE_EDI = "edi"


def chave_email_cte(sigla):
    """Chave de config_app do e-mail de uma filial."""
    return PREFIXO_EMAIL_CTE + _texto(sigla).split(" - ")[0].upper()


def enderecos_da_filial(config_app, sigla):
    """{"cte": ..., "edi": ...} com o que esta cadastrado para a filial."""
    config_app = config_app or {}
    return {
        CHAVE_CTE: _texto(config_app.get(chave_email_cte(sigla))),
        CHAVE_EDI: _texto(config_app.get(CHAVE_EMAIL_EDI)),
    }


def conteudo_cadastrado(config_app):
    """O documento guardado em config_app, ou {} se nao houver ou nao parsear.

    JSON invalido devolve vazio em vez de estourar: quem edita e uma pessoa,
    pela tela, e um documento quebrado nao pode impedir a cobranca de sair.
    """
    import json
    bruto = _texto((config_app or {}).get(CHAVE_CONTEUDO))
    if not bruto:
        return {}
    try:
        dados = json.loads(bruto)
    except (ValueError, TypeError):
        return {}
    return dados if isinstance(dados, dict) else {}

# Nome do arquivo gerado. A sigla entra para o anexo dizer de qual unidade e,
# igual ao PDF que o time ja mandava a mao.
PREFIXO_ARQUIVO = "Orientacoes Obrigatorias Faturamento"


def _sem_acento(texto):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFKD", str(texto))
                   if not unicodedata.combining(c))


def nome_do_arquivo(sigla):
    """"ES - Orientacoes Obrigatorias Faturamento.pdf".

    Aceita tanto a sigla ("ES") quanto o nome inteiro da unidade
    ("ES - Espirito Santo"): quem chama tem ora um, ora outro na mao, e
    juntar os dois daria "ESESPIRITOSANTO" no nome do anexo.
    """
    bruto = _texto(sigla).split(" - ")[0]
    limpa = re.sub(r"[^A-Za-z0-9]+", "", _sem_acento(bruto)).upper()
    return f"{limpa} - {PREFIXO_ARQUIVO}.pdf" if limpa else f"{PREFIXO_ARQUIVO}.pdf"


def formatar_cnpj(valor):
    """00.000.000/0000-00. Devolve o que veio quando nao sao 14 digitos."""
    d = re.sub(r"\D", "", str(valor or ""))
    if len(d) != 14:
        return str(valor or "")
    return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"


# As fontes base do PDF (Helvetica e companhia) cobrem latin-1, que da conta
# do portugues inteiro - acento, cedilha, til. O que elas NAO tem e a
# pontuacao tipografica que todo editor de texto insere sozinho: travessao,
# aspas curvas, reticencias. O conteudo aqui vem digitado por gente, e um
# travessao colado de um e-mail derrubava a geracao com
# "outside the range of characters supported by the font".
#
# Embutir uma fonte Unicode resolveria, ao preco de ~700 KB no pacote por
# causa de meia duzia de sinais. Trocar os sinais sai mais barato e nao muda
# o sentido de nada.
_EQUIVALENTES = {
    "\u2014": "-", "\u2013": "-", "\u2212": "-",      # travessao, meia-risca
    "\u201c": '"', "\u201d": '"', "\u201e": '"',      # aspas curvas duplas
    "\u2018": "'", "\u2019": "'", "\u201a": "'",      # aspas curvas simples
    "\u2026": "...", "\u2022": "-", "\u00a0": " ",    # reticencias, bullet, nbsp
    "\u2192": "->", "\u2265": ">=", "\u2264": "<=",
    "\u20ac": "EUR", "\u2122": "(TM)", "\u2713": "v",
}


def para_fonte(texto):
    """O texto como a fonte do PDF consegue escrever, sem perder sentido.

    Primeiro troca a pontuacao tipografica por equivalente ASCII; o que ainda
    assim nao couber em latin-1 perde o acento, e so entao vira "?". Em
    portugues a terceira etapa nao chega a acontecer.
    """
    bruto = str(texto if texto is not None else "")
    for de, para in _EQUIVALENTES.items():
        bruto = bruto.replace(de, para)
    try:
        bruto.encode("latin-1")
        return bruto
    except UnicodeEncodeError:
        pass
    saida = []
    for c in bruto:
        try:
            c.encode("latin-1")
            saida.append(c)
        except UnicodeEncodeError:
            simples = _sem_acento(c)
            try:
                simples.encode("latin-1")
                saida.append(simples)
            except UnicodeEncodeError:
                saida.append("?")
    return "".join(saida)


def _texto(valor):
    """Normaliza o que vem do cadastro: sempre str, sem espaco sobrando."""
    return para_fonte(valor).strip()


def blocos_validos(blocos):
    """Os blocos que este modulo sabe desenhar, na ordem em que vieram.

    Um bloco de tipo desconhecido e descartado em vez de estourar: o conteudo
    vem do banco e pode ter sido editado por alguem com uma versao mais nova
    do app do que a que esta rodando aqui.
    """
    if not isinstance(blocos, (list, tuple)):
        return []
    return [b for b in blocos
            if isinstance(b, dict) and _texto(b.get("tipo")) in TIPOS]


class _Documento(FPDF if FPDF else object):
    """Uma pagina A4 com o rodape fixo do documento."""

    def __init__(self, rodape=""):
        super().__init__(orientation="P", unit="mm", format="A4")
        self._rodape = _texto(rodape)
        self.set_auto_page_break(auto=True, margin=18)
        self.set_margins(MARGEM, MARGEM, MARGEM)

    def footer(self):
        if not self._rodape:
            return
        self.set_y(-15)
        self.set_draw_color(*AMARELO)
        self.set_line_width(0.6)
        self.line(MARGEM, self.get_y(), LARGURA_A4 - MARGEM, self.get_y())
        self.set_y(-12)
        self.set_font("Helvetica", "", 7.5)
        self.set_text_color(*CINZA)
        self.cell(0, 5, self._rodape, align="L")


def _cabecalho(pdf, titulo, rotulo_cnpj, cnpj):
    """Faixa azul com o titulo a esquerda e o CNPJ da unidade a direita."""
    y = pdf.get_y()
    altura = 20.0
    pdf.set_fill_color(*AZUL)
    pdf.rect(MARGEM, y, UTIL, altura, style="F")
    # Fio amarelo embaixo, como no documento que o time ja usava.
    pdf.set_fill_color(*AMARELO)
    pdf.rect(MARGEM, y + altura, UTIL, 1.6, style="F")

    pdf.set_text_color(*BRANCO)
    pdf.set_xy(MARGEM + 6, y + 4)
    pdf.set_font("Helvetica", "B", 13)
    pdf.multi_cell(UTIL * 0.58, 6, _texto(titulo), align="L")

    if _texto(cnpj):
        pdf.set_xy(MARGEM + UTIL * 0.60, y + 5)
        pdf.set_font("Helvetica", "B", 7.5)
        pdf.multi_cell(UTIL * 0.40 - 6, 4, _texto(rotulo_cnpj), align="R")
        pdf.set_x(MARGEM + UTIL * 0.60)
        pdf.set_font("Helvetica", "", 10)
        pdf.multi_cell(UTIL * 0.40 - 6, 5, formatar_cnpj(cnpj), align="R")

    pdf.set_y(y + altura + 1.6 + 7)


def _titulo_secao(pdf, texto):
    if not _texto(texto):
        return
    pdf.set_fill_color(*AZUL_CLARO)
    pdf.set_text_color(*AZUL)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(UTIL, 8, "   " + _texto(texto), align="L", fill=True,
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(3)


def _paragrafo(pdf, texto, tamanho=9, estilo=""):
    if not _texto(texto):
        return
    pdf.set_text_color(*PRETO)
    pdf.set_font("Helvetica", estilo, tamanho)
    pdf.multi_cell(UTIL, 5, _texto(texto), align="L")
    pdf.ln(1.5)


def _itens(pdf, itens):
    """Bullets. O recuo mantem a segunda linha alinhada com a primeira."""
    pdf.set_text_color(*PRETO)
    pdf.set_font("Helvetica", "", 9)
    for item in itens or []:
        if not _texto(item):
            continue
        y = pdf.get_y()
        pdf.set_xy(MARGEM + 2, y)
        pdf.cell(4, 5, chr(149))
        pdf.set_xy(MARGEM + 6, y)
        pdf.multi_cell(UTIL - 6, 5, _texto(item), align="L")
        pdf.ln(1)
    pdf.ln(1.5)


def _bloco_lista(pdf, bloco):
    _titulo_secao(pdf, bloco.get("titulo"))
    _paragrafo(pdf, bloco.get("intro"))
    _itens(pdf, bloco.get("itens"))
    _paragrafo(pdf, bloco.get("nota"))


def _linha_de_duas(pdf, esquerda, direita, fundo, negrito_esquerda=True):
    """Uma linha de duas colunas com a altura da coluna mais alta.

    A altura se mede ANTES de desenhar: o fundo precisa cobrir as duas
    colunas por inteiro, e a da direita costuma quebrar em mais linhas.
    """
    larg_esq = UTIL * 0.42
    larg_dir = UTIL - larg_esq
    pdf.set_font("Helvetica", "B" if negrito_esquerda else "", 9)
    linhas_esq = len(pdf.multi_cell(larg_esq - 6, 5, _texto(esquerda),
                                    align="L", dry_run=True, output="LINES"))
    pdf.set_font("Helvetica", "", 9)
    linhas_dir = len(pdf.multi_cell(larg_dir - 6, 5, _texto(direita),
                                    align="L", dry_run=True, output="LINES"))
    altura = max(linhas_esq, linhas_dir, 1) * 5 + 4

    if pdf.get_y() + altura > pdf.h - pdf.b_margin:
        pdf.add_page()

    y = pdf.get_y()
    pdf.set_fill_color(*fundo)
    pdf.rect(MARGEM, y, UTIL, altura, style="F")
    pdf.set_draw_color(*BORDA)
    pdf.set_line_width(0.2)
    pdf.rect(MARGEM, y, UTIL, altura, style="D")

    pdf.set_text_color(*PRETO)
    pdf.set_xy(MARGEM + 3, y + 2)
    pdf.set_font("Helvetica", "B" if negrito_esquerda else "", 9)
    pdf.multi_cell(larg_esq - 6, 5, _texto(esquerda), align="L")
    pdf.set_xy(MARGEM + larg_esq + 3, y + 2)
    pdf.set_font("Helvetica", "", 9)
    pdf.multi_cell(larg_dir - 6, 5, _texto(direita), align="L")
    pdf.set_y(y + altura)


def _bloco_tabela(pdf, bloco):
    _titulo_secao(pdf, bloco.get("titulo"))
    _paragrafo(pdf, bloco.get("intro"))
    for linha in bloco.get("linhas") or []:
        if isinstance(linha, (list, tuple)) and len(linha) >= 2:
            _linha_de_duas(pdf, linha[0], linha[1], AMARELO_CLARO)
    pdf.ln(4)


def _bloco_destaque(pdf, bloco):
    _linha_de_duas(pdf, bloco.get("titulo"), bloco.get("texto"), AMARELO_CLARO)
    pdf.ln(4)


def _bloco_contatos(pdf, bloco, enderecos):
    """A unica parte do documento que muda de unidade para unidade.

    O endereco sai de `enderecos` pela chave da linha. Linha cuja chave nao
    tem endereco cadastrado e PULADA: um documento que diz "mande para" sem
    dizer para onde faz o parceiro telefonar perguntando, e e pior do que a
    secao nao aparecer - o chamador avisa antes de enviar.
    """
    linhas = []
    for linha in bloco.get("linhas") or []:
        if not isinstance(linha, dict):
            continue
        destino = _texto((enderecos or {}).get(_texto(linha.get("chave"))))
        if destino:
            linhas.append((_texto(linha.get("rotulo")), destino))
    if not linhas:
        return
    _titulo_secao(pdf, bloco.get("titulo"))
    _paragrafo(pdf, bloco.get("intro"))
    for rotulo, destino in linhas:
        _linha_de_duas(pdf, rotulo, destino, BRANCO)
    pdf.ln(4)


def contatos_que_faltam(blocos, enderecos):
    """Chaves de contato que o documento pede e o cadastro nao tem.

    Serve para a tela avisar ANTES de enviar: o PDF sai sem a linha, e quem
    recebe nao fica sabendo para onde mandar o boleto.
    """
    faltam = []
    for bloco in blocos_validos(blocos):
        if _texto(bloco.get("tipo")) != "contatos":
            continue
        for linha in bloco.get("linhas") or []:
            if not isinstance(linha, dict):
                continue
            chave = _texto(linha.get("chave"))
            if chave and not _texto((enderecos or {}).get(chave)):
                faltam.append(chave)
    return sorted(set(faltam))


def gerar(destino, conteudo, enderecos, cnpj="", rodape=""):
    """Grava o PDF de uma unidade. Devolve (caminho, erro); nunca levanta.

    `conteudo` e o que esta cadastrado (titulo, rotulo do CNPJ e os blocos),
    `enderecos` sao os e-mails daquela filial e `cnpj` o CNPJ dela. O erro
    volta como texto para a tela registrar no log e seguir - a cobranca sair
    sem o anexo e melhor do que nao sair.
    """
    if FPDF is None:
        return None, "biblioteca de PDF indisponível (fpdf2 não instalada)."
    blocos = blocos_validos((conteudo or {}).get("blocos"))
    if not blocos:
        return None, ("as orientações de faturamento ainda não foram "
                      "cadastradas em Gestão de Contatos.")
    try:
        pasta = os.path.dirname(destino)
        if pasta:
            os.makedirs(pasta, exist_ok=True)
        pdf = _Documento(rodape)
        pdf.add_page()
        _cabecalho(pdf, (conteudo or {}).get("titulo"),
                   (conteudo or {}).get("rotulo_cnpj"), cnpj)
        for bloco in blocos:
            tipo = _texto(bloco.get("tipo"))
            if tipo == "lista":
                _bloco_lista(pdf, bloco)
            elif tipo == "tabela":
                _bloco_tabela(pdf, bloco)
            elif tipo == "destaque":
                _bloco_destaque(pdf, bloco)
            elif tipo == "contatos":
                _bloco_contatos(pdf, bloco, enderecos)
        pdf.output(destino)
        return destino, ""
    except Exception as e:  # o anexo nunca pode derrubar a cobranca
        return None, f"falha ao montar o PDF de orientações: {e}"
