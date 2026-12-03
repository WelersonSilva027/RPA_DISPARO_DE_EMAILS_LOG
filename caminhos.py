r"""Onde o aplicativo guarda dados e configuracao.

A pasta do executavel nao serve mais. A atualizacao passou a substituir a
pasta inteira do aplicativo, e os JSONs do usuario - inclusive a credencial do
Supabase, que e digitada a mao uma vez - sumiriam junto a cada versao nova.

Os dados ficam em %LOCALAPPDATA%\FOTUS, que sobrevive a troca, a mudanca de
lugar do aplicativo e a conta roaming do Windows.

Rodando pelo codigo-fonte nada muda: os arquivos continuam ao lado do script,
para nao misturar dados de desenvolvimento com os da instalacao real.
"""

import os
import shutil
import sys

NOME_APP = "RPA_DISPARO_DE_EMAILS_LOG"

# Instalacoes anteriores gravavam tudo junto ao .exe. Estes sao os nomes a
# resgatar na primeira abertura da versao nova.
ARQUIVOS_HERDADOS = (
    "db_transportadoras.json",
    "db_transportadoras_unidade.json",
    "db_historico.json",
    "db_auditoria_hist.json",
    "db_config_times.json",
    "db_supabase_config.json",
)
PASTAS_HERDADAS = ("dados_filiais", "backups_locais")


def pasta_do_executavel():
    """Pasta do .exe, ou None rodando pelo codigo-fonte."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return None


def _migrar(origem, destino):
    """Copia os dados de uma instalacao que os guardava junto ao executavel.

    Copia, nao move: se algo falhar no meio, a instalacao antiga continua
    intacta. Nada e sobrescrito, entao chamar varias vezes e inofensivo - o
    que ja existe no destino e sempre o mais recente.
    """
    for nome in ARQUIVOS_HERDADOS:
        de, para = os.path.join(origem, nome), os.path.join(destino, nome)
        if os.path.isfile(de) and not os.path.exists(para):
            try:
                shutil.copy2(de, para)
            except OSError:
                pass
    for nome in PASTAS_HERDADAS:
        de, para = os.path.join(origem, nome), os.path.join(destino, nome)
        if os.path.isdir(de) and not os.path.exists(para):
            try:
                shutil.copytree(de, para)
            except OSError:
                pass


def diretorio_dados():
    """Pasta estavel para dados e configuracoes, ja criada."""
    exe = pasta_do_executavel()
    if exe is None:
        return os.path.dirname(os.path.abspath(__file__))

    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    destino = os.path.join(base, "FOTUS", NOME_APP)
    try:
        os.makedirs(destino, exist_ok=True)
        _migrar(exe, destino)
    except OSError:
        # Sem permissao em LOCALAPPDATA o app ainda precisa abrir: volta ao
        # comportamento antigo em vez de morrer na primeira linha.
        return exe
    return destino
