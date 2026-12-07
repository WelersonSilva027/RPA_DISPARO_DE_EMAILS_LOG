"""
Visao consolidada do cadastro de transportadoras.

Duas perguntas que a tela de contatos nao sabia responder:

1. Quem ainda esta sem e-mail? Com mais de duzentos nomes cadastrados, a
   falta de contato so aparecia no momento do disparo, quando a
   transportadora era pulada - tarde demais, com a carga ja atrasada.

2. Por que a mesma empresa aparece varias vezes? Cada unidade escreve o nome
   a sua maneira e o sistema de origem exporta ora em caixa alta, ora em
   caixa mista. "ALLY TRANSPORTES" e "Ally Transportes" sao duas linhas na
   tela e um unico destino no disparo.

O agrupamento aqui e deliberadamente conservador. Juntar duas empresas
diferentes manda a cobranca para quem nao deve, que e o pior erro possivel
neste projeto. Por isso so sao unidas sozinhas as grafias que o disparo JA
trata como uma so; o resto e proposto e espera confirmacao humana. O cadastro
real mostra bem por que:

    0.70  'E.L TRANSPORTES E LOGISTICA'  <->  'L M C LACERDA LTDA'
    0.70  'CTNL CENTRAL NORTE LOGISTICA' <->  'NORTE TRANSPORTES LTDA'
    0.70  'ELO TRANSPORTES LTDA'         <->  'Elo Forte'

Tres pares acima do corte de sugestao, tres empresas diferentes em cada um.

Modulo puro: sem tkinter, sem rede, sem pandas.
"""

import importador_transportadoras as imp

# Gravado no lugar dos enderecos quando a cobranca daquela transportadora
# deve ir para o time da propria filial que despachou. E o caso do "Cliente
# Retira | FOB", dos Correios e do transporte proprio da Fotus: nao existe
# contato externo a cobrar, mas existe alguem responsavel pela entrega.
#
# A marca nao e um endereco valido, de proposito. Se um dia escapar para o
# Outlook por um caminho novo, falha na hora - em vez de enviar em silencio
# para um destino errado.
DESTINO_UNIDADE = "[UNIDADE REMETENTE]"

SEM_CONTATO = "sem"
SO_UNIDADE = "unidade"
COM_GLOBAL = "global"
UNIDADE_REMETENTE = "remetente"

SITUACOES = (SEM_CONTATO, SO_UNIDADE, COM_GLOBAL, UNIDADE_REMETENTE)

ROTULO_SITUACAO = {
    SEM_CONTATO: "Sem contato",
    SO_UNIDADE: "Só por unidade",
    COM_GLOBAL: "Com contato",
    UNIDADE_REMETENTE: "Cobra a unidade",
}

# Explicacao que vai na tela, no lugar de obrigar quem edita a adivinhar o
# que a marca colorida quer dizer.
AJUDA_SITUACAO = {
    SEM_CONTATO: "Nenhum e-mail cadastrado: o disparo pula esta transportadora.",
    SO_UNIDADE: "Sem contato global, mas com contato próprio em: {unidades}.",
    COM_GLOBAL: "Contato global, usado nas filiais sem contato próprio.",
    UNIDADE_REMETENTE: "A cobrança vai para o time da filial que despachou.",
}

MARCA_SITUACAO = {
    SEM_CONTATO: "●",       # circulo cheio
    SO_UNIDADE: "◐",        # circulo meio cheio
    COM_GLOBAL: "○",        # circulo vazio
    UNIDADE_REMETENTE: "⌂",  # casinha
}

COR_SITUACAO = {
    SEM_CONTATO: "#C0392B",
    SO_UNIDADE: "#2980B9",
    COM_GLOBAL: "#27AE60",
    UNIDADE_REMETENTE: "#8E44AD",
}

# Ordem em que as situacoes aparecem nos contadores: o que exige acao
# primeiro.
ORDEM_SITUACAO = (SEM_CONTATO, SO_UNIDADE, UNIDADE_REMETENTE, COM_GLOBAL)


# ---------------------------------------------------------------------------
# Leitura do campo de e-mails
# ---------------------------------------------------------------------------

def eh_unidade_remetente(valor):
    """O campo guarda a marca de "cobrar a unidade remetente"."""
    return DESTINO_UNIDADE in str(valor or "").upper()


def enderecos(valor):
    """Enderecos de um campo de e-mails, sem a marca de unidade remetente.

    O campo aceita ponto e virgula, virgula e quebra de linha porque e isso
    que chega quando alguem cola uma lista de contatos de outro lugar.
    """
    if not valor:
        return []
    bruto = str(valor).replace(",", ";").replace("\n", ";")
    limpos = []
    for item in bruto.split(";"):
        item = item.strip()
        if item and DESTINO_UNIDADE not in item.upper():
            limpos.append(item)
    return limpos


def juntar(emails):
    """Texto a gravar no campo a partir de uma lista de enderecos."""
    vistos, limpos = set(), []
    for e in emails or []:
        item = str(e).strip()
        if not item:
            continue
        if item.lower() in vistos:
            continue
        vistos.add(item.lower())
        limpos.append(item)
    return ";".join(limpos)


def _chave_destino(valor):
    """Identidade do destino gravado, para comparar duas grafias.

    Ordem e caixa dos enderecos nao distinguem destino: quem recebe e o
    mesmo.
    """
    if eh_unidade_remetente(valor):
        return (DESTINO_UNIDADE,)
    return tuple(sorted(e.lower() for e in enderecos(valor)))


# ---------------------------------------------------------------------------
# Situacao de uma transportadora
# ---------------------------------------------------------------------------

def _resolver_unidades(nome, indice):
    """Contato que cada filial usaria para este nome: {sigla: valor}."""
    achados = {}
    for sigla in sorted(indice or {}):
        emails, _casado, _nota = imp.resolver(nome, sigla, indice)
        if emails:
            achados[sigla] = ";".join(emails)
    return achados


def _global_efetivo(nome, glob):
    """E-mail global deste nome, considerando as outras grafias iguais.

    O disparo, quando nao acha a chave exata, procura qualquer cadastro cujo
    nome normalizado seja o mesmo. Esta funcao segue a mesma regra, para que
    a tela mostre o que o envio realmente faria.
    """
    direto = (glob or {}).get(nome)
    if eh_unidade_remetente(direto) or enderecos(direto):
        return direto
    alvo = imp.normalizar_nome(nome)
    for cadastrado, valor in (glob or {}).items():
        if imp.normalizar_nome(cadastrado) != alvo:
            continue
        if eh_unidade_remetente(valor) or enderecos(valor):
            return valor
    return ""


def situacao(nome, glob=None, indice=None, unidades=None):
    """Em que pe esta o contato desta transportadora."""
    valor = _global_efetivo(nome, glob)
    if eh_unidade_remetente(valor):
        return UNIDADE_REMETENTE
    if enderecos(valor):
        return COM_GLOBAL
    achados = unidades if unidades is not None else _resolver_unidades(nome, indice)
    if achados:
        if all(eh_unidade_remetente(v) for v in achados.values()):
            return UNIDADE_REMETENTE
        return SO_UNIDADE
    return SEM_CONTATO


def _assinatura(nome, glob, indice, unidades=None):
    """Para onde a cobranca deste nome vai, filial por filial.

    Duas grafias com a mesma assinatura levam ao mesmo lugar em toda unidade.
    Mostra-las como duas linhas so confunde quem edita - e, pior, esconde que
    editar uma nao muda a outra.
    """
    achados = unidades if unidades is not None else _resolver_unidades(nome, indice)
    por_unidade = tuple(
        (sigla, _chave_destino(achados[sigla])) for sigla in sorted(achados)
    )
    return (_chave_destino(_global_efetivo(nome, glob)), por_unidade)


def nome_de_exibicao(variantes):
    """Qual grafia representa o grupo na tela.

    A mais completa vence: e a razao social, nao o apelido, e e ela que
    permite distinguir "NORTE TRANSPORTES LTDA" de "CTNL CENTRAL NORTE
    LOGISTICA". Empate entre grafias do mesmo tamanho fica com a de caixa
    mista, que foi digitada por alguem; a caixa alta vem do export.
    """
    return sorted(variantes, key=lambda n: (-len(n), n.isupper(), n))[0]


# ---------------------------------------------------------------------------
# Agrupamento
# ---------------------------------------------------------------------------

def agrupar(nomes, glob=None, por_unidade=None, indice=None):
    """Uma linha por destino de cobranca.

    Regra 1 - grafias identicas depois de normalizar ("ALLY TRANSPORTES" e
    "Ally Transportes"). O disparo ja as trata como uma so, entao mostrar
    duas linhas e apenas ruido.

    Regra 2 - mesmo nucleo ("BRASPRESS TRANSPORTES" e "BRASPRESS TRANSPORTES
    URGENTES LTDA") E o mesmo destino em todas as filiais. A segunda condicao
    e o que impede unir por palpite: enquanto duas grafias levarem a caixas
    diferentes, continuam sendo duas linhas - porque sao mesmo duas coisas
    diferentes para quem dispara. Unifica-las e uma acao explicita, que passa
    a valer justamente por igualar os destinos.

    Devolve uma lista de dicionarios, ordenada pelo nome de exibicao.
    """
    indice = indice if indice is not None else imp.construir_indice(por_unidade or {})
    glob = glob or {}
    limpos = [str(n).strip() for n in (nomes or []) if str(n).strip()]

    por_norma = {}
    for nome in limpos:
        por_norma.setdefault(imp.normalizar_nome(nome), []).append(nome)

    blocos = {}
    for variantes in por_norma.values():
        principal = nome_de_exibicao(variantes)
        achados = _resolver_unidades(principal, indice)
        chave = (imp.chave_nucleo(principal),
                 _assinatura(principal, glob, indice, achados))
        bloco = blocos.setdefault(chave, {"variantes": [], "unidades": achados})
        bloco["variantes"].extend(variantes)

    grupos = []
    for bloco in blocos.values():
        variantes = sorted(set(bloco["variantes"]))
        principal = nome_de_exibicao(variantes)
        achados = bloco["unidades"]
        grupos.append({
            "nome": principal,
            "variantes": variantes,
            "situacao": situacao(principal, glob, indice, achados),
            "unidades": sorted(achados),
            "emails": _global_efetivo(principal, glob),
        })
    return sorted(grupos, key=lambda g: g["nome"].upper())


def contar(grupos):
    """Quantas transportadoras em cada situacao, para o cabecalho da tela."""
    saida = {s: 0 for s in SITUACOES}
    for grupo in grupos or []:
        saida[grupo["situacao"]] = saida.get(grupo["situacao"], 0) + 1
    saida["total"] = len(grupos or [])
    saida["grafias"] = sum(len(g["variantes"]) for g in grupos or [])
    return saida


def filtrar(grupos, termo="", situacao_alvo=None):
    """Busca por texto em qualquer grafia, mais o filtro de situacao.

    Procurar em todas as grafias importa: quem digita "braspress" precisa
    achar a linha mesmo que ela se chame "BRASPRESS TRANSPORTES URGENTES
    LTDA" na tela.
    """
    alvo = str(termo or "").strip().lower()
    saida = []
    for grupo in grupos or []:
        if situacao_alvo and grupo["situacao"] != situacao_alvo:
            continue
        if alvo and not any(alvo in v.lower() for v in grupo["variantes"]):
            continue
        saida.append(grupo)
    return saida


# ---------------------------------------------------------------------------
# Propostas de unificacao
# ---------------------------------------------------------------------------

def _emails_do_grupo(grupo, glob):
    """Uniao dos enderecos de todas as grafias do grupo."""
    todos = []
    for variante in grupo["variantes"]:
        todos.extend(enderecos((glob or {}).get(variante)))
    return todos


def sugerir_unificacoes(grupos, glob=None, limite=None):
    """Grupos que parecem a mesma empresa mas levam a destinos diferentes.

    Nada e aplicado aqui: a funcao levanta candidatos para alguem olhar.

    As propostas vem separadas em duas forcas. "forte" e mesmo nucleo
    identico - "TRANSPORTADORA PEREGRINA" e "TRANSPORTADORA PEREGRINA LTDA".
    "fraca" e semelhanca acima do corte de sugestao com nucleos diferentes, e
    e onde moram os falsos positivos citados no topo deste arquivo: vem
    desmarcada e exige leitura.
    """
    limite = imp.CORTE_SUGESTAO if limite is None else limite
    glob = glob or {}
    propostas = []

    # Fortes: todos os grupos que compartilham o mesmo nucleo.
    por_nucleo = {}
    for grupo in grupos or []:
        por_nucleo.setdefault(imp.chave_nucleo(grupo["nome"]), []).append(grupo)

    fortes = set()
    for nucleo, lista in por_nucleo.items():
        if len(lista) < 2:
            continue
        nomes = [g["nome"] for g in lista]
        fortes.update(nomes)
        propostas.append({
            "forte": True,
            "nota": 0.95,
            "nomes": sorted(nomes),
            "sugerido": nome_de_exibicao(nomes),
            "emails": sorted({e.lower()
                              for g in lista for e in _emails_do_grupo(g, glob)}),
            "situacoes": {g["nome"]: g["situacao"] for g in lista},
        })

    # Fracas: pares semelhantes com nucleos diferentes.
    restantes = [g for g in grupos or [] if g["nome"] not in fortes]
    for i, a in enumerate(restantes):
        for b in restantes[i + 1:]:
            nota = imp.pontuar(a["nome"], b["nome"])
            if nota < limite:
                continue
            propostas.append({
                "forte": False,
                "nota": round(nota, 2),
                "nomes": sorted([a["nome"], b["nome"]]),
                "sugerido": nome_de_exibicao([a["nome"], b["nome"]]),
                "emails": sorted({e.lower()
                                  for g in (a, b)
                                  for e in _emails_do_grupo(g, glob)}),
                "situacoes": {g["nome"]: g["situacao"] for g in (a, b)},
            })

    return sorted(propostas, key=lambda p: (not p["forte"], -p["nota"],
                                            p["sugerido"].upper()))


def aplicar_unificacao(proposta, grupos, glob):
    """Alteracoes do cadastro global que unificam uma proposta.

    Devolve {nome: valor} para gravar - nada e apagado. Unificar aqui e
    igualar o destino de todas as grafias: e isso que faz o agrupamento da
    tela junta-las na linha seguinte, e e o que garante que uma carga que
    chegue com qualquer uma das grafias encontre o contato.

    Grafia marcada como "cobrar a unidade remetente" contamina o grupo de
    proposito: se uma das grafias e um "Cliente Retira", todas sao.
    """
    alvos = []
    for grupo in grupos or []:
        if grupo["nome"] in (proposta.get("nomes") or []):
            alvos.extend(grupo["variantes"])
    if not alvos:
        return {}

    if any(eh_unidade_remetente(glob.get(v)) for v in alvos):
        valor = DESTINO_UNIDADE
    else:
        reunidos = []
        for variante in alvos:
            reunidos.extend(enderecos(glob.get(variante)))
        valor = juntar(reunidos)
        if not valor:
            return {}

    return {v: valor for v in sorted(set(alvos))
            if str(glob.get(v) or "").strip() != valor}
