# -*- coding: utf-8 -*-
"""Separa uma carga de planilhas nas unidades que estao dentro dela.

Ate aqui o Painel de Disparo lia UM arquivo e decidia a filial pelo PRIMEIRO
remetente que casasse com o mapa de CNPJ. Isso bastava enquanto o fluxo era
"exportar a planilha de uma unidade, importar, disparar, repetir" - mas
cobrava um preco silencioso: numa planilha com mais de uma unidade dentro,
todas as linhas eram gravadas sob a filial do primeiro remetente encontrado.
A cobranca saia com o nome da unidade errada e o time errado em copia, e nada
na tela denunciava.

Aqui a unidade e decidida LINHA A LINHA. O criterio e o mesmo que a tela de
Entregas do Dia ja usava (relatorio_entregas.resolver_unidade): CNPJ do
remetente primeiro, sigla da UF como segunda tentativa. Um criterio so para o
app inteiro, em vez de dois que divergem.
"""
import pandas as pd

import relatorio_entregas as rel

# Linha cujo remetente nao casa com nenhuma unidade. Nao e descartada: some
# da cobranca seria pior do que aparecer num grupo que pede conferencia.
SEM_UNIDADE = "Geral (Sem CNPJ)"

COLUNA_REMETENTE = "Remetente"
# Gravada em cada fatia para que a tela saiba de onde a linha veio sem ter de
# refazer a conta - e para o disparo poder cobrar pela unidade certa.
COLUNA_UNIDADE = "__unidade__"


def coluna_de_remetente(df):
    """Acha a coluna do remetente, aceitando variacao de caixa e acento."""
    if df is None or len(getattr(df, "columns", [])) == 0:
        return None
    alvo = rel._simples(COLUNA_REMETENTE)
    for coluna in df.columns:
        if rel._simples(str(coluna)) == alvo:
            return coluna
    return None


def unidade_da_linha(valor, mapa):
    """Nome da unidade do remetente, ou SEM_UNIDADE quando nao da para dizer."""
    return rel.resolver_unidade(valor, mapa) or SEM_UNIDADE


def separar(df, mapa, coluna=None):
    """Devolve {unidade: fatia} e o resumo da separacao.

    A ordem e da unidade com mais linhas para a com menos, e SEM_UNIDADE vai
    por ultimo mesmo quando e grande: ela nao e uma unidade, e um aviso.
    """
    vazio = ({}, {"linhas": 0, "unidades": 0, "sem_unidade": 0, "coluna": None})
    if df is None or len(df) == 0:
        return vazio
    coluna = coluna or coluna_de_remetente(df)
    if coluna is None:
        # Sem a coluna nao da para separar; a carga inteira vira um grupo so,
        # para a tela avisar em vez de o disparo sair em nome de quem nao e.
        fatia = df.copy()
        fatia[COLUNA_UNIDADE] = SEM_UNIDADE
        return ({SEM_UNIDADE: fatia},
                {"linhas": len(df), "unidades": 0, "sem_unidade": len(df),
                 "coluna": None})

    unidades = df[coluna].map(lambda v: unidade_da_linha(v, mapa))
    fatias = {}
    for nome in unidades.unique():
        fatia = df[unidades == nome].copy()
        fatia[COLUNA_UNIDADE] = nome
        fatias[nome] = fatia

    def ordem(item):
        nome, fatia = item
        return (nome == SEM_UNIDADE, -len(fatia), nome)

    fatias = dict(sorted(fatias.items(), key=ordem))
    return (fatias, {
        "linhas": len(df),
        "unidades": len([n for n in fatias if n != SEM_UNIDADE]),
        "sem_unidade": len(fatias.get(SEM_UNIDADE, [])),
        "coluna": str(coluna),
    })


def ler_um(caminho):
    """Le um arquivo de carga, Excel ou CSV, com as colunas ja aparadas.

    O seletor da tela aceita .csv, e pd.read_excel nao le csv: sem este
    desvio o arquivo escolhido estourava na leitura e a importacao inteira
    caia no "ERRO:" do rodape, sem dizer que o problema era o formato.
    """
    if str(caminho).lower().endswith(".csv"):
        # sep=None deixa o proprio pandas descobrir se e virgula ou ponto e
        # virgula - exportacao brasileira costuma vir com ponto e virgula.
        df = pd.read_csv(caminho, sep=None, engine="python")
    else:
        df = pd.read_excel(caminho)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def ler(caminhos):
    """Le varios arquivos de uma vez e devolve tudo numa planilha so."""
    return juntar([ler_um(c) for c in caminhos])


def juntar(dfs):
    """Empilha as planilhas lidas numa so, preservando as colunas de todas."""
    partes = [d for d in dfs if d is not None and len(d) > 0]
    if not partes:
        return pd.DataFrame()
    return pd.concat(partes, ignore_index=True)


def texto_do_resumo(resumo, arquivos=1):
    """Uma linha para a tela: o que entrou e o que pede conferencia."""
    if not resumo or not resumo.get("linhas"):
        return "Nenhuma linha encontrada nas planilhas."
    partes = [f"{resumo['linhas']} registros",
              f"{arquivos} arquivo(s)" if arquivos != 1 else "1 arquivo",
              f"{resumo['unidades']} unidade(s)"]
    texto = " · ".join(partes)
    if resumo.get("coluna") is None:
        return texto + " · ⚠️ sem coluna de remetente: nada foi separado"
    if resumo.get("sem_unidade"):
        texto += (f" · ⚠️ {resumo['sem_unidade']} linha(s) sem unidade "
                  "reconhecida")
    return texto
