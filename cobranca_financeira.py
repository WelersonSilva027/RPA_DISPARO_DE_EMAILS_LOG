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
import re
from datetime import date, timedelta

import pandas as pd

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

OBRIGATORIAS = (COL_PARCEIRO, COL_CNPJ, COL_CTE, COL_EMISSAO, COL_VALOR)

SITUACAO_CANCELADO = "CT-e cancelado"
SEM_CNPJ = "sem-cnpj"
SEM_DOCUMENTO = "—"

PREFIXO_EMAIL_FINANCEIRO = "financeiro_email:"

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


def ler(caminho):
    """Le o relatorio e devolve as linhas que interessam, ja normalizadas.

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
        })
    if not linhas:
        return [], "A planilha foi lida, mas não há nenhuma linha com parceiro."
    return linhas, ""


def agrupar(linhas, incluir_cancelados=False):
    """Um grupo por CNPJ, do que tem mais documentos para o que tem menos.

    O nome exibido e o mais comprido entre os que aparecem para o mesmo CNPJ:
    "ALFA TRANSPORTES E LOGISTICA" diz mais do que "ALFA TRANSPORTES", e as
    duas grafias sao a mesma empresa.
    """
    grupos = {}
    for linha in linhas:
        if linha["cancelado"] and not incluir_cancelados:
            continue
        raiz = raiz_cnpj(linha["cnpj"])
        chave = raiz or SEM_CNPJ + ":" + linha["transportadora"].upper()
        g = grupos.setdefault(chave, {
            "raiz": raiz, "cnpjs": set(),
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
    return sorted(grupos.values(),
                  key=lambda g: (-g["quantidade"], g["transportadora"]))


def contar_cancelados(linhas):
    return sum(1 for l in linhas if l["cancelado"])


def resumo(grupos):
    """Quantos parceiros, quantos documentos e quanto some no total."""
    return {
        "parceiros": len(grupos),
        "documentos": sum(g["quantidade"] for g in grupos),
        "total": sum(g["total"] for g in grupos),
    }
