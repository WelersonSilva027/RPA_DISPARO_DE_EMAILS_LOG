"""
Importador de e-mails de transportadoras a partir da planilha por unidade.

A planilha "E-mails Transportadores por Unidade.xlsx" traz uma ABA por unidade
(FOTUS SP, FOTUS SC, FOTUS MT, ...). Em cada aba, a coluna A tem o nome do
transportador e as colunas seguintes repetem o cabecalho "E-MAIL TRANSPORTADOR",
uma por contato. A quantidade de colunas varia de aba para aba.

Por que os e-mails ficam por unidade, e nao num cadastro unico: a mesma
transportadora atende filiais diferentes com contatos diferentes. A Braspress,
por exemplo, usa bel./mao./the. no PA e cob./cwb./vix. nas demais unidades.
Unificar os contatos mandaria a cobranca do PA para a regional errada.

Este modulo nao depende de tkinter: pode ser testado e executado isolado.
"""

import functools
import os
import re
import unicodedata

# Sufixos societarios e termos genericos: ajudam a reconhecer que
# "BRASPRESS TRANSPORTES URGENTES LTDA" e "Braspress Transportes" sao a mesma
# empresa, sem deixar o nome vazio quando o termo generico e tudo que existe.
SUFIXOS_SOCIETARIOS = {
    "LTDA", "LTD", "ME", "EPP", "EIRELI", "SA", "S A", "CIA", "MEI",
    "MATRIZ", "FILIAL", "EI",
}
TERMOS_GENERICOS = {
    "TRANSPORTES", "TRANSPORTE", "TRANSPORTADORA", "LOGISTICA", "LOG",
    "COMERCIO", "SERVICOS", "CARGAS", "CARGA", "RODOVIARIO", "RODOVIARIA",
    "URGENTES", "OPERADOR", "OPERACOES", "HOLDING", "EXPRESS", "EXPRESSO",
    "E", "DE", "DO", "DA", "DOS", "DAS", "EM",
}

# Siglas das unidades conforme aparecem nas abas da planilha.
_RE_SIGLA = re.compile(r"\b([A-Z]{2})\b")


@functools.lru_cache(maxsize=8192)
def _normalizar_texto(s):
    s = s.replace("\xa0", " ")
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    s = re.sub(r"[^A-Za-z0-9]+", " ", s).upper()
    return re.sub(r"\s+", " ", s).strip()


def normalizar_nome(texto):
    """Caixa alta, sem acento, sem pontuacao e sem espaco duplo.

    Tambem troca o espaco inquebravel (\xa0) que vem colado em alguns nomes
    exportados do sistema de origem e que, invisivel, quebra a comparacao.

    O resultado fica em cache porque esta funcao e o fundo do poco de todo o
    casamento de nomes. Comparar 200 transportadoras contra 8 unidades a
    chamava dezenas de milhares de vezes sobre o mesmo punhado de textos, e
    a tela de contatos levava quase cinco segundos para montar.
    """
    if texto is None:
        return ""
    return _normalizar_texto(str(texto))


@functools.lru_cache(maxsize=8192)
def _tokens_normalizados(normalizado):
    brutos = [t for t in normalizado.split() if t]
    sem_sufixo = [t for t in brutos if t not in SUFIXOS_SOCIETARIOS] or brutos
    significativos = [t for t in sem_sufixo if t not in TERMOS_GENERICOS]
    # Tupla, e nao lista: o valor fica no cache e e devolvido a varios
    # chamadores, entao precisa ser imutavel para ninguem alterar o de outro.
    return tuple(significativos or sem_sufixo)


def tokens_nucleo(texto):
    """Tokens que de fato identificam a empresa.

    Remove sufixo societario e, depois, termos genericos do ramo. Se a remocao
    zerar o nome (ex.: "TRANSPORTADORA"), devolve o nivel anterior em vez de
    vazio - um nome vazio casaria com qualquer outro.
    """
    return list(_tokens_normalizados(normalizar_nome(texto)))


def chave_nucleo(texto):
    return " ".join(_tokens_normalizados(normalizar_nome(texto)))


def pontuar(nome_a, nome_b):
    """Confianca de 0 a 1 de que os dois nomes sao a mesma transportadora.

    Deliberadamente conservador: so devolve nota alta quando o nucleo coincide
    por inteiro ou esta contido no outro com pelo menos dois tokens. Casos
    duvidosos ficam abaixo do corte e vao para confirmacao humana, porque um
    falso positivo manda cobranca para outra empresa.
    """
    if not nome_a or not nome_b:
        return 0.0
    if normalizar_nome(nome_a) == normalizar_nome(nome_b):
        return 1.0

    chave_a, chave_b = chave_nucleo(nome_a), chave_nucleo(nome_b)
    if chave_a and chave_a == chave_b:
        return 0.95

    set_a, set_b = set(tokens_nucleo(nome_a)), set(tokens_nucleo(nome_b))
    if not set_a or not set_b:
        return 0.0

    intersecao = set_a & set_b
    if not intersecao:
        return 0.0

    # Um nucleo inteiramente contido no outro ("ACCERT" dentro de
    # "ACCERT LOGISTICA"): forte com 2+ tokens, apenas sugestao com 1.
    if intersecao == set_a or intersecao == set_b:
        return 0.85 if len(intersecao) >= 2 else 0.70

    return len(intersecao) / len(set_a | set_b)


# ---------------------------------------------------------------------------
# Leitura da planilha
# ---------------------------------------------------------------------------

_RE_EMAIL = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")


def sigla_da_aba(nome_aba):
    """Extrai a sigla da unidade do nome da aba ("FOTUS SP" -> "SP").

    Devolve o nome normalizado inteiro quando nao ha sigla reconhecivel, para
    que uma aba fora do padrao apareca no relatorio em vez de sumir calada.
    """
    limpo = normalizar_nome(nome_aba)
    candidatos = [s for s in _RE_SIGLA.findall(limpo) if s != "FOTUS"]
    return candidatos[-1] if candidatos else limpo


def extrair_emails(valor):
    """Separa e valida os e-mails de uma celula.

    As celulas trazem sujeira real: quebra de linha colada no endereco
    ("\nfulano@exemplo.com.br"), espaco a esquerda e varios enderecos no mesmo
    campo separados por ; ou virgula. O que nao passar no formato e descartado
    e devolvido a parte, para constar no relatorio de importacao.
    """
    if valor is None:
        return [], []
    bruto = str(valor).replace(",", " ").replace(";", " ")
    validos, invalidos = [], []
    for pedaco in bruto.split():
        item = pedaco.strip().strip(".<>()[]\"'").lower()
        if not item:
            continue
        if _RE_EMAIL.match(item):
            validos.append(item)
        elif "@" in item:
            invalidos.append(pedaco.strip())
    return validos, invalidos


def ler_planilha(caminho):
    """Le todas as abas e devolve (dados, relatorio).

    dados: {sigla_unidade: {nome_na_planilha: [email, ...]}}
    relatorio: contadores e problemas encontrados, para exibir ao usuario.
    """
    import openpyxl

    if not os.path.isfile(caminho):
        raise FileNotFoundError(caminho)

    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    dados, relatorio = {}, {
        "abas": [], "linhas_lidas": 0, "emails_validos": 0,
        "emails_invalidos": [], "linhas_sem_email": [],
    }

    for nome_aba in wb.sheetnames:
        sigla = sigla_da_aba(nome_aba)
        linhas = list(wb[nome_aba].iter_rows(values_only=True))
        if not linhas:
            continue

        por_nome = dados.setdefault(sigla, {})
        qtd_linhas = 0

        for linha in linhas[1:]:  # pula o cabecalho
            if not linha or not linha[0] or not str(linha[0]).strip():
                continue
            nome = str(linha[0]).replace("\xa0", " ").strip()
            qtd_linhas += 1

            emails = []
            for celula in linha[1:]:
                validos, invalidos = extrair_emails(celula)
                emails.extend(validos)
                for ruim in invalidos:
                    relatorio["emails_invalidos"].append((sigla, nome, ruim))

            # dedup preservando a ordem em que os contatos aparecem na planilha
            vistos, limpos = set(), []
            for e in emails:
                if e not in vistos:
                    vistos.add(e)
                    limpos.append(e)

            if not limpos:
                relatorio["linhas_sem_email"].append((sigla, nome))
                continue

            # mesma transportadora repetida na aba: une os contatos
            if nome in por_nome:
                for e in limpos:
                    if e not in por_nome[nome]:
                        por_nome[nome].append(e)
            else:
                por_nome[nome] = limpos

        relatorio["abas"].append({
            "aba": nome_aba, "sigla": sigla,
            "linhas": qtd_linhas, "transportadoras": len(por_nome),
        })
        relatorio["linhas_lidas"] += qtd_linhas

    wb.close()
    relatorio["emails_validos"] = sum(
        len(v) for unidade in dados.values() for v in unidade.values()
    )
    return dados, relatorio


# ---------------------------------------------------------------------------
# Resolucao nome-da-carga -> contatos
# ---------------------------------------------------------------------------

# Acima deste corte o casamento e aplicado sozinho; entre ele e CORTE_SUGESTAO
# o caso vai para confirmacao humana; abaixo, e tratado como "sem contato".
CORTE_AUTOMATICO = 0.85
CORTE_SUGESTAO = 0.50


def construir_indice(dados_por_unidade):
    """Monta o indice de busca: {sigla: {chave_normalizada: (nome, [emails])}}.

    Pre-normalizar aqui evita refazer o trabalho a cada envio e torna o
    caminho rapido (nome identico) uma consulta direta em dicionario.
    """
    indice = {}
    for sigla, por_nome in (dados_por_unidade or {}).items():
        mapa = {}
        for nome, emails in por_nome.items():
            lista = emails if isinstance(emails, list) else [
                e for e in str(emails).replace(",", ";").replace("\n", ";").split(";")
                if e.strip()
            ]
            limpos = [e.strip() for e in lista if e.strip()]
            chave = normalizar_nome(nome)
            # Duas grafias da mesma empresa na MESMA unidade (a mesma
            # razao social em caixa alta e em caixa mista) caem nesta chave. Antes a
            # segunda simplesmente sobrescrevia a primeira e os contatos dela
            # sumiam do disparo, sem nada no log - e qual das duas vencia
            # dependia da ordem do dicionario. Juntar as listas e o unico
            # desfecho que nao perde endereco de ninguem.
            if chave in mapa:
                nome_antes, antes = mapa[chave]
                vistos = {e.lower() for e in antes}
                antes = antes + [e for e in limpos if e.lower() not in vistos]
                mapa[chave] = (nome_antes, antes)
            else:
                mapa[chave] = (nome, limpos)
        indice[sigla] = mapa
    return indice


def resolver(nome_carga, sigla, indice, permitir_aproximado=True):
    """Acha os contatos de uma transportadora numa unidade.

    Devolve (emails, nome_casado, confianca). Confianca 1.0 e nome identico;
    0.0 com lista vazia significa que nada foi encontrado - o chamador decide
    se cai para o cadastro global ou avisa o usuario.
    """
    mapa = (indice or {}).get(sigla) or {}
    if not mapa:
        return [], None, 0.0

    alvo = normalizar_nome(nome_carga)
    if alvo in mapa:
        nome, emails = mapa[alvo]
        return list(emails), nome, 1.0

    if not permitir_aproximado:
        return [], None, 0.0

    melhor_nota, melhor = 0.0, None
    empatado = False
    for chave, (nome, emails) in mapa.items():
        nota = pontuar(alvo, chave)
        if nota > melhor_nota:
            melhor_nota, melhor, empatado = nota, (nome, emails), False
        elif nota == melhor_nota and nota > 0:
            empatado = True

    # Empate no topo e ambiguidade real: nao da para escolher sozinho.
    if melhor and melhor_nota >= CORTE_AUTOMATICO and not empatado:
        return list(melhor[1]), melhor[0], melhor_nota
    return [], (melhor[0] if melhor else None), melhor_nota


def planejar_importacao(dados_por_unidade, nomes_conhecidos):
    """Cruza a planilha com os nomes que aparecem nas cargas.

    nomes_conhecidos sao as chaves do cadastro atual (nomes como o sistema de
    origem escreve). O resultado separa o que pode ser aplicado sozinho do que
    precisa de confirmacao, para que nenhuma cobranca v� para a empresa errada
    sem alguem ter olhado.
    """
    conhecidos = list(nomes_conhecidos or [])
    indice_planilha = {}
    for sigla, por_nome in (dados_por_unidade or {}).items():
        for nome in por_nome:
            indice_planilha.setdefault(normalizar_nome(nome), nome)

    automaticos, confirmar, sem_contato = {}, [], []

    for conhecido in conhecidos:
        alvo = normalizar_nome(conhecido)
        if alvo in indice_planilha:
            automaticos[conhecido] = indice_planilha[alvo]
            continue

        notas = sorted(
            ((pontuar(alvo, chave), nome) for chave, nome in indice_planilha.items()),
            key=lambda x: (-x[0], x[1]),
        )
        if not notas or notas[0][0] < CORTE_SUGESTAO:
            sem_contato.append(conhecido)
            continue

        melhor_nota = notas[0][0]
        empatados = [n for n in notas if n[0] == melhor_nota]
        if melhor_nota >= CORTE_AUTOMATICO and len(empatados) == 1:
            automaticos[conhecido] = notas[0][1]
        else:
            confirmar.append({
                "nome_base": conhecido,
                "candidatos": [n for _, n in notas[:3]],
                "nota": melhor_nota,
            })

    # Nomes que so existem na planilha: entram como cadastro novo, pois podem
    # aparecer numa carga futura.
    casados = set(automaticos.values())
    novos = sorted({
        nome for nome in indice_planilha.values() if nome not in casados
    })

    return {
        "automaticos": automaticos,
        "confirmar": confirmar,
        "sem_contato": sorted(sem_contato),
        "novos_da_planilha": novos,
    }
