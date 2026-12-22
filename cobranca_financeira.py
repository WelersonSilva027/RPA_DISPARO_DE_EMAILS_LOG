# -*- coding: utf-8 -*-
"""Leitura do relatorio de CT-e ainda sem fatura, do fechamento do financeiro.

O arquivo e o "Importacao de XML de Notas" exportado do ERP. Ele nao foi
feito para este app: traz 87 colunas, 35 delas vazias, duas linhas de
cabecalho antes dos titulos de verdade e numeros em ponto flutuante. Tudo o
que a tela precisa sai daqui ja normalizado, para que a interface nao tenha
que saber nada disso.

Por que agrupar por CNPJ e nao por nome: o nome vem da razao social do ERP
e nao bate com a grafia que a operacao usa no cadastro de contatos - uma
empresa que ali e "T R X TRANSPORTES LTDA" esta no cadastro como "TRX".
Pior, o mesmo grupo aparece em duas linhas, uma como "... TRANSPORTES" e
outra como "... TRANSPORTES E LOGISTICA". O CNPJ e o unico identificador
estavel do arquivo.
"""
import calendar
import os
import re
import unicodedata
from datetime import date, timedelta

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# A planilha tem duas linhas antes dos titulos: o nome do relatorio e a linha
# de emissao/usuario. Os titulos estao na terceira (indice 2).
LINHA_CABECALHO = 2

COL_PARCEIRO = "Nome Parceiro (Parceiro)"
COL_CNPJ = "Cnpj Parceiro"
COL_CTE = "Nro Nota"
COL_NF = "Serie/Nro Documento"
COL_EMISSAO = "Dh. Emissão"
COL_VALOR = "Valor da Nota"
COL_SITUACAO = "Situação CT-e"
COL_STATUS = "Status"
COL_DIAS = "Dias Emissão Doc"
# O CNPJ de quem TOMOU o servico, que e a filial FOTUS que respondera pela
# fatura. Opcional de proposito: uma exportacao antiga pode nao ter a coluna,
# e nesse caso a carga vira uma unidade so - que e como era ate a 37.6.
COL_TOMADOR = "CNPJ/CPF"

OBRIGATORIAS = (COL_PARCEIRO, COL_CNPJ, COL_CTE, COL_EMISSAO, COL_VALOR)

# Linha cujo tomador nao casa com nenhuma filial. Mesmo criterio do Painel de
# Disparo: nao se descarta, agrupa-se a parte para conferencia.
SEM_UNIDADE = "Geral (Sem CNPJ)"

SITUACAO_CANCELADO = "CT-e cancelado"
SEM_CNPJ = "sem-cnpj"
SEM_DOCUMENTO = "—"

PREFIXO_EMAIL_FINANCEIRO = "financeiro_email:"
# Quem da FOTUS entra em copia na cobranca de fatura. Nao sao as mesmas
# pessoas da cobranca de atraso: la quem acompanha e a operacao da unidade,
# aqui quem concilia e o financeiro - da unidade e o central. As duas
# estruturas convivem; esta mora no config_app, com prefixo por sigla.
PREFIXO_TIME_FINANCEIRO = "financeiro_time:"
CHAVE_TIME_FINANCEIRO_GERAL = "financeiro_time_geral"

# --- datas do fechamento ----------------------------------------------------
# Regra de negocio, nao de tela: ficam aqui para poderem ser percorridas no
# calendario inteiro pelo teste, sem abrir janela nenhuma.
FECHAMENTO_QUINZENAL = "quinzenal"
FECHAMENTO_MENSAL = "mensal"

# Em caixa alta porque e como o financeiro escreve o prazo hoje: "ate o
# meio-dia de QUINTA FEIRA".
DIAS_SEMANA = ("SEGUNDA FEIRA", "TERÇA FEIRA", "QUARTA FEIRA", "QUINTA FEIRA",
               "SEXTA FEIRA", "SÁBADO", "DOMINGO")
MESES_EXTENSO = ("", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                 "Julho", "Agosto", "Setembro", "Outubro", "Novembro",
                 "Dezembro")
DIA_DO_PRAZO = 3        # quinta-feira
DIA_DO_VENCIMENTO = 30


def dia_da_semana(data):
    """QUINTA FEIRA — como o financeiro escreve no e-mail hoje."""
    return DIAS_SEMANA[data.weekday()]


def sugerir_fechamento(tipo, hoje=None):
    """Referencia, prazo e vencimento de partida. Tudo editavel na tela.

    Sao sugestao, nao regra: o prazo contabil muda com feriado e com o
    calendario de cada mes, e quem fecha sabe disso melhor que o app. O que
    se quer e que o caso comum ja venha preenchido certo.

    `hoje` existe para o teste percorrer o calendario sem esperar o ano virar.
    """
    hoje = hoje or date.today()
    if tipo == FECHAMENTO_QUINZENAL:
        quinzena = "1ª" if hoje.day <= 15 else "2ª"
        mes, ano = hoje.month, hoje.year
    else:
        # O fechamento mensal cobra a 2a quinzena - a 1a ja saiu na cobranca
        # quinzenal. E, feito nos primeiros dias do mes, o que fecha e o mes
        # que acabou de passar. E assim que o modelo do financeiro esta
        # escrito hoje.
        quinzena = "2ª"
        mes, ano = hoje.month, hoje.year
        if hoje.day <= 10:
            mes, ano = (12, ano - 1) if mes == 1 else (mes - 1, ano)
    referencia = f"{quinzena} quinz. {MESES_EXTENSO[mes]}/{ano}"

    # Proxima quinta-feira: e o dia que aparece nos dois modelos que o
    # financeiro usa hoje. Nunca devolve hoje - o prazo precisa ser futuro.
    prazo = hoje + timedelta(days=(DIA_DO_PRAZO - hoje.weekday()) % 7 or 7)
    # Vencimento no dia 30 do MESMO mes do prazo: prazo 17/12 vence 30/12,
    # prazo 05/01 vence 30/01. Em fevereiro o dia 30 nao existe, entao cai no
    # ultimo do mes.
    ultimo = calendar.monthrange(prazo.year, prazo.month)[1]
    vencimento = date(prazo.year, prazo.month, min(DIA_DO_VENCIMENTO, ultimo))
    return referencia, prazo, vencimento


def raiz_cnpj(cnpj):
    """Os 8 primeiros digitos: o que e comum as filiais de uma transportadora.

    No primeiro arquivo real, uma transportadora apareceu com tres CNPJs e
    outra com quatro. Sao filiais da mesma empresa, e a fatura do fechamento
    e uma so. Agrupar pelo CNPJ inteiro partiria a cobranca em tres e-mails
    para a mesma transportadora; agrupar pela raiz da o mesmo resultado que
    o codigo de matriz do ERP, sem depender dele.
    """
    return so_digitos(cnpj)[:8]


def chave_email_financeiro(cnpj):
    """Onde o e-mail de cobranca de um parceiro fica guardado no config_app.

    Guardado pela raiz: cadastrar o financeiro de uma transportadora uma vez
    vale para todas as filiais dela, hoje e nas que aparecerem depois.
    """
    return PREFIXO_EMAIL_FINANCEIRO + raiz_cnpj(cnpj)


def chave_time_financeiro(sigla):
    """Chave do time financeiro de uma unidade dentro do config_app."""
    return PREFIXO_TIME_FINANCEIRO + str(sigla or "").strip().upper()


def so_digitos(valor):
    return re.sub(r"\D", "", str(valor or ""))


def normalizar_cnpj(valor):
    """O CNPJ do arquivo vem como float (7117654000149.0): vira texto de 14.

    Zeros a esquerda se perdem no float, e e justamente o caso da FOTUS
    (07117654...). Completar a esquerda devolve o numero certo para 14
    digitos; para CPF (11 digitos) nao completa, para nao inventar um CNPJ.
    """
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    digitos = so_digitos(texto)
    if not digitos:
        return ""
    if len(digitos) <= 14:
        return digitos.zfill(14) if len(digitos) > 11 else digitos
    return digitos[:14]


def formatar_cnpj(valor):
    """00.000.000/0000-00 quando der; senao devolve o que veio.

    Passa por normalizar_cnpj de proposito: o valor cru do arquivo termina em
    ".0", e tirar so os nao-digitos transformaria 7117654000149.0 em
    71176540001490 - quatorze digitos, CNPJ nenhum.
    """
    d = normalizar_cnpj(valor)
    if len(d) != 14:
        return str(valor or "")
    return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"


def texto_valor(valor):
    """R$ 1.234,56 - o e-mail vai para o financeiro do outro lado."""
    try:
        v = float(valor)
    except (TypeError, ValueError):
        return "—"
    inteiro, centavos = f"{v:,.2f}".split(".")
    return "R$ " + inteiro.replace(",", ".") + "," + centavos


def texto_documento(valor):
    """Numero do documento sem os zeros a esquerda do ERP (000215509)."""
    texto = str(valor or "").strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    if not texto or texto.lower() == "nan":
        return SEM_DOCUMENTO
    sem_zeros = texto.lstrip("0")
    return sem_zeros or texto


def colunas_que_faltam(df):
    return [c for c in OBRIGATORIAS if c not in df.columns]


def _unidade_do_tomador(valor, mapa):
    """Nome da filial FOTUS a partir do CNPJ do tomador, ou "" sem mapa.

    O criterio e o mesmo do resto do app (carga_unidades, que por sua vez usa
    relatorio_entregas.resolver_unidade): CNPJ primeiro, sigla da UF depois.
    Um criterio so, em vez de um por tela.
    """
    if not mapa:
        return ""
    import carga_unidades as carga
    return carga.unidade_da_linha(valor, mapa)


def ler(caminho, mapa=None):
    """Le o relatorio e devolve as linhas que interessam, ja normalizadas.

    Com `mapa`, cada linha sai marcada com a filial FOTUS que tomou o
    servico. A marca e o NOME da unidade, nunca o numero lido da planilha: a
    coluna do tomador e a mesma que guardaria um CPF se o tomador fosse
    pessoa fisica, e documento de terceiro nao se retem sem necessidade.

    Devolve (linhas, erro). Nunca levanta por planilha errada: quem chama
    mostra o erro na tela, porque trocar de arquivo na hora do fechamento e
    rotina, nao excecao.
    """
    try:
        df = pd.read_excel(caminho, header=LINHA_CABECALHO)
    except Exception as e:  # arquivo aberto no Excel, formato trocado, etc.
        return [], f"Não consegui ler a planilha: {e}"

    faltam = colunas_que_faltam(df)
    if faltam:
        return [], ("Esta planilha não parece o relatório de Importação de XML "
                    "de Notas. Faltam as colunas: " + ", ".join(faltam))

    df = df[df[COL_PARCEIRO].notna()]
    linhas = []
    for _, r in df.iterrows():
        cnpj = normalizar_cnpj(r.get(COL_CNPJ))
        emissao = pd.to_datetime(r.get(COL_EMISSAO), errors="coerce")
        try:
            valor = float(r.get(COL_VALOR))
        except (TypeError, ValueError):
            valor = 0.0
        linhas.append({
            "transportadora": str(r.get(COL_PARCEIRO) or "").strip(),
            "cnpj": cnpj,
            "cte": texto_documento(r.get(COL_CTE)),
            "nf": texto_documento(r.get(COL_NF)),
            "emissao": None if pd.isna(emissao) else emissao.to_pydatetime(),
            "valor": valor,
            "cancelado": str(r.get(COL_SITUACAO) or "").strip() == SITUACAO_CANCELADO,
            "situacao": str(r.get(COL_SITUACAO) or "").strip(),
            # So o NOME da unidade. O numero que identificou a filial e
            # usado e descartado na linha seguinte - ver o docstring.
            "unidade": _unidade_do_tomador(
                r.get(COL_TOMADOR) if COL_TOMADOR in df.columns else "", mapa),
        })
    if not linhas:
        return [], "A planilha foi lida, mas não há nenhuma linha com parceiro."
    return linhas, ""


def agrupar(linhas, incluir_cancelados=False, por_unidade=False):
    """Um grupo por CNPJ, do que tem mais documentos para o que tem menos.

    O nome exibido e o mais comprido entre os que aparecem para o mesmo CNPJ:
    "ALFA TRANSPORTES E LOGISTICA" diz mais do que "ALFA TRANSPORTES", e as
    duas grafias sao a mesma empresa.

    Com `mapa`, a FILIAL tambem separa: o mesmo parceiro que atendeu duas
    unidades vira dois grupos, e portanto duas cobrancas. Tem de ser assim
    porque cada filial tem o seu proprio endereco de faturamento, o seu time
    financeiro em copia e o seu documento de orientacoes - uma cobranca que
    misturasse as duas mandaria o parceiro faturar no endereco errado.
    """
    grupos = {}
    for linha in linhas:
        if linha["cancelado"] and not incluir_cancelados:
            continue
        raiz = raiz_cnpj(linha["cnpj"])
        chave = raiz or SEM_CNPJ + ":" + linha["transportadora"].upper()
        unidade = str(linha.get("unidade") or "")
        if por_unidade:
            chave = (unidade, chave)
        g = grupos.setdefault(chave, {
            "raiz": raiz, "cnpjs": set(), "unidade": unidade,
            "transportadora": linha["transportadora"],
            "linhas": [], "total": 0.0,
        })
        if len(linha["transportadora"]) > len(g["transportadora"]):
            g["transportadora"] = linha["transportadora"]
        if linha["cnpj"]:
            g["cnpjs"].add(linha["cnpj"])
        g["linhas"].append(linha)
        g["total"] += linha["valor"]
    for g in grupos.values():
        g["cnpjs"] = sorted(g["cnpjs"])
        # O CNPJ mostrado e o da filial com mais documentos no periodo; as
        # demais aparecem na tela como "e mais N CNPJ".
        g["cnpj"] = g["cnpjs"][0] if g["cnpjs"] else ""
        # Do documento mais antigo para o mais novo: o que esta parado ha mais
        # tempo e o que trava o fechamento.
        g["linhas"].sort(key=lambda l: (l["emissao"] is None, l["emissao"]))
        g["quantidade"] = len(g["linhas"])
    # O grupo sem unidade reconhecida vai por ultimo, como no Painel de
    # Disparo: ele nao e uma filial, e um aviso de conferencia.
    return sorted(grupos.values(),
                  key=lambda g: (g.get("unidade") == SEM_UNIDADE,
                                 -g["quantidade"], g["transportadora"]))


def contar_cancelados(linhas):
    return sum(1 for l in linhas if l["cancelado"])


def resumo(grupos):
    """Quantos parceiros, quantos documentos e quanto some no total."""
    return {
        "parceiros": len(grupos),
        "documentos": sum(g["quantidade"] for g in grupos),
        "total": sum(g["total"] for g in grupos),
    }


# --- ANEXO: a relacao de CT-e que vai junto do e-mail --------------------
#
# O corpo do e-mail resume quando a lista passa do limite, mas o financeiro
# do transportador precisa da relacao inteira para conciliar e emitir a
# fatura. Dai o anexo: vai sempre, resumindo o corpo ou nao.
#
# O que NAO entra aqui: o relatorio do ERP traz o nome do destinatario da
# carga, que muitas vezes e pessoa fisica. Esse dado nao tem uso nenhum na
# cobranca da fatura e nao pode sair da FOTUS num anexo. A planilha leva so
# o que identifica o documento: CT-e, NF, emissao e valor.
COLUNAS_ANEXO = (("CT-e", 16), ("NF", 18), ("Emissão", 14), ("Valor (R$)", 16))
ABA_ANEXO = "CT-e sem fatura"
PREFIXO_ARQUIVO_ANEXO = "Relacao_CTe_sem_fatura"
FORMATO_MOEDA = '#,##0.00'

_COR_CABECALHO = "1F3864"
_COR_TOTAL = "D9E2F3"


def _sem_acento(texto):
    """Nome de arquivo sem acento e sem caractere que o Windows recuse."""
    cru = unicodedata.normalize("NFKD", str(texto or ""))
    cru = "".join(c for c in cru if not unicodedata.combining(c))
    cru = re.sub(r"[^A-Za-z0-9]+", "_", cru)
    return cru.strip("_")


def nome_do_anexo(transportadora, referencia, unidade=""):
    """Nome do arquivo que o transportador recebe.

    Leva o nome dele e o periodo porque o anexo e arquivado no e-mail: sem
    isso, dois fechamentos seguidos chegam como "relacao.xlsx" e quem recebe
    nao sabe qual e qual.

    E leva a UNIDADE porque desde a separacao por filial o mesmo parceiro
    recebe uma cobranca por unidade. Os arquivos sao gravados em disco antes
    de o Outlook ler: com o mesmo nome, a relacao do segundo grupo
    sobrescrevia a do primeiro, e as duas filiais podiam cobrar com a mesma
    planilha anexada.
    """
    sigla = _sem_acento(str(unidade or "").split(" - ")[0]).strip()
    partes = [PREFIXO_ARQUIVO_ANEXO, sigla, _sem_acento(transportadora)[:60],
              _sem_acento(referencia)[:40]]
    return "_".join(p for p in partes if p) + ".xlsx"


def gerar_planilha(grupo, dados, pasta):
    """Escreve a relacao de CT-e do grupo e devolve o caminho do arquivo.

    Devolve (caminho, erro); nunca levanta. Um anexo que falha nao pode
    derrubar a cobranca inteira: o e-mail ainda vale sem ele, e quem dispara
    ve o aviso no log.
    """
    referencia = str((dados or {}).get("referencia") or "")
    try:
        os.makedirs(pasta, exist_ok=True)
        caminho = os.path.join(
            pasta, nome_do_anexo(grupo.get("transportadora"), referencia,
                                 grupo.get("unidade")))
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = ABA_ANEXO

        borda = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
        titulo = f"{grupo.get('transportadora', '')} — CT-e sem fatura lançada"
        ws.cell(1, 1, titulo).font = Font(bold=True, size=13)
        ws.merge_cells(start_row=1, start_column=1,
                       end_row=1, end_column=len(COLUNAS_ANEXO))
        cnpjs = grupo.get("cnpjs") or ([grupo["cnpj"]] if grupo.get("cnpj") else [])
        subtitulo = "Fechamento: " + (referencia or "não informado")
        if cnpjs:
            subtitulo += "   |   CNPJ: " + ", ".join(formatar_cnpj(c) for c in cnpjs)
        ws.cell(2, 1, subtitulo).font = Font(size=10, color="595959")
        ws.merge_cells(start_row=2, start_column=1,
                       end_row=2, end_column=len(COLUNAS_ANEXO))

        linha_titulos = 4
        for i, (rotulo, largura) in enumerate(COLUNAS_ANEXO, start=1):
            c = ws.cell(linha_titulos, i, rotulo)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=_COR_CABECALHO)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = borda
            ws.column_dimensions[get_column_letter(i)].width = largura

        linha = linha_titulos
        for item in grupo.get("linhas", []):
            linha += 1
            emissao = item.get("emissao")
            valores = (item.get("cte") or SEM_DOCUMENTO,
                       item.get("nf") or SEM_DOCUMENTO,
                       emissao.date() if emissao else SEM_DOCUMENTO,
                       float(item.get("valor") or 0.0))
            for i, valor in enumerate(valores, start=1):
                c = ws.cell(linha, i, valor)
                c.border = borda
                if i == 3 and emissao:
                    c.number_format = "DD/MM/YYYY"
                    c.alignment = Alignment(horizontal="center")
                elif i == 4:
                    c.number_format = FORMATO_MOEDA
                else:
                    c.alignment = Alignment(horizontal="center")

        # O total fecha a planilha como numero, nao como texto: o financeiro
        # do transportador confere somando a coluna, e um "R$ 1.234,56"
        # escrito a mao nao soma.
        linha += 1
        rotulo = ws.cell(linha, 1, f"TOTAL — {len(grupo.get('linhas', []))} CT-e")
        rotulo.font = Font(bold=True)
        rotulo.fill = PatternFill("solid", fgColor=_COR_TOTAL)
        ws.merge_cells(start_row=linha, start_column=1,
                       end_row=linha, end_column=3)
        total = ws.cell(linha, 4, float(grupo.get("total") or 0.0))
        total.font = Font(bold=True)
        total.fill = PatternFill("solid", fgColor=_COR_TOTAL)
        total.number_format = FORMATO_MOEDA
        for i in range(1, len(COLUNAS_ANEXO) + 1):
            ws.cell(linha, i).border = borda

        ws.freeze_panes = ws.cell(linha_titulos + 1, 1)
        ws.auto_filter.ref = (f"A{linha_titulos}:"
                              f"{get_column_letter(len(COLUNAS_ANEXO))}{linha - 1}")
        wb.save(caminho)
        return caminho, ""
    except Exception as e:  # pasta sem permissao, arquivo aberto no Excel
        return "", f"não consegui gerar a relação em anexo: {e}"
