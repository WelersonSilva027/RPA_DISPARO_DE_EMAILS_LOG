"""Cobranca do comprovante de entrega (canhoto) das entregas ja concluidas.

A planilha de entregas diz quais cargas foram entregues e quando. O que faltava
era pedir o comprovante de volta: quem entregou tem o canhoto assinado, e o
documento so vira arquivo da Fotus quando alguem pede.

Aqui ficam as funcoes puras - escolher o que cobrar, de quem, e marcar o que ja
foi cobrado. Sem interface, sem rede e sem pandas, como em contabilizacao.py,
para os testes rodarem sem abrir o aplicativo nem ler planilha.

Por que a chave e transportadora + CTe: o numero do CTe e sequencial de cada
transportadora, entao duas transportadoras diferentes tem CTe 1234 ao mesmo
tempo. So o par identifica o documento. A unidade nao entra: ela e consequencia
do CTe, nao parte da identidade, e uma planilha que resolva a unidade de um
jeito diferente na semana seguinte faria o mesmo documento ser cobrado de novo.
"""

from datetime import date, timedelta

import cadastro_transportadoras as _cad
import importador_transportadoras as _nomes

# Janelas oferecidas na tela, em dias corridos para tras a partir de hoje.
# Quinze dias e o padrao: da tempo de a transportadora digitalizar o canhoto e
# ainda e recente o bastante para a cobranca fazer sentido.
JANELAS = (7, 15, 30, 60)
JANELA_PADRAO = 15

SEM_UNIDADE = "Sem unidade"
SEM_DOCUMENTO = "—"


def chave(transportadora, ctrc):
    """Identidade estavel de um documento, para nao cobrar duas vezes.

    O zero a esquerda cai: a mesma planilha traz "01234" numa exportacao e
    "1234" na seguinte, conforme a coluna venha como texto ou como numero.
    Sem isso o mesmo canhoto seria pedido de novo toda semana.
    """
    nome = _nomes.normalizar_nome(str(transportadora or ""))
    numero = "".join(c for c in str(ctrc or "") if c.isalnum()).upper()
    numero = numero.lstrip("0")
    if not numero:
        return ""
    return f"{nome}|{numero}"


def _como_data(valor):
    """Aceita date, datetime ou None. Texto nao e convertido aqui de proposito:
    quem le a planilha ja tem pandas e converte melhor do que isto faria."""
    if isinstance(valor, date):
        # datetime e subclasse de date; .date() normaliza os dois casos.
        return valor.date() if hasattr(valor, "hour") else valor
    return None


def entregue(linha):
    """A linha representa uma entrega concluida?

    A planilha ja chega classificada pela tela de entregas, que sabe distinguir
    "Entregue - Fora do Prazo" de "Em Transito". Aqui so se confere que a
    classificacao existe: sem ela a linha nao e entrega concluida.
    """
    return bool(linha.get("classe"))


def selecionar(linhas, hoje=None, dias=JANELA_PADRAO, ja_cobrados=(), datas=None):
    """As entregas concluidas na janela que ainda nao tiveram o canhoto pedido.

    `ja_cobrados` e um conjunto de chaves, como as que `chave` devolve. Linha
    sem numero de CTe fica de fora: sem documento nao ha o que pedir, e ela
    seria recobrada para sempre por nao ter identidade para marcar.

    `datas` recorta por dia de entrega: None aceita a janela inteira, e um
    conjunto de datas aceita so esses dias. E assim que se cobra "o que foi
    entregue ontem" no dia seguinte, sem arrastar junto a semana toda.
    """
    hoje = hoje or date.today()
    inicio = hoje - timedelta(days=int(dias))
    vistos = set(ja_cobrados or ())
    escolhidas, repetidas = [], []

    for linha in linhas:
        if not entregue(linha):
            continue
        quando = _como_data(linha.get("entrega"))
        if quando is None or not (inicio <= quando <= hoje):
            continue
        if datas is not None and quando not in datas:
            continue
        k = chave(linha.get("transportadora"), linha.get("ctrc"))
        if not k:
            continue
        if k in vistos:
            repetidas.append(linha)
            continue
        vistos.add(k)  # tambem evita a mesma linha duas vezes na planilha
        escolhidas.append(dict(linha, chave=k, entrega=quando))

    escolhidas.sort(key=lambda l: (l.get("transportadora") or "", l["entrega"]))
    return escolhidas, repetidas


def agrupar(selecionadas):
    """{transportadora: [linhas]}, uma entrada por empresa.

    O agrupamento e pelo nome normalizado, nao pelo texto cru: a mesma empresa
    chega como "BRASPRESS" numa linha e "Braspress " na outra, e agrupar pelo
    texto mandaria dois e-mails para o mesmo destinatario. E a mesma licao do
    cadastro, onde "KR Transportes" e "KR TRANSPORTES" conviviam. O nome
    mostrado e escolhido por `nome_de_exibicao`, que ja decide isso no cadastro.
    """
    variantes, linhas_por_chave = {}, {}
    for linha in selecionadas:
        bruto = str(linha.get("transportadora") or "").strip()
        k = _nomes.normalizar_nome(bruto)
        variantes.setdefault(k, set()).add(bruto)
        linhas_por_chave.setdefault(k, []).append(linha)

    return {_cad.nome_de_exibicao(variantes[k]): v
            for k, v in linhas_por_chave.items()}


def unidades_do_grupo(linhas):
    """As unidades remetentes que aparecem nas entregas de uma transportadora.

    Uma cobranca pode juntar entregas de mais de uma unidade. Quem recebe
    precisa saber de qual filial cada canhoto e, e o app precisa saber a quem
    mandar copia.
    """
    vistas = []
    for linha in linhas:
        u = str(linha.get("unidade") or "").strip() or SEM_UNIDADE
        if u not in vistas:
            vistas.append(u)
    return vistas


def resumir(grupos):
    """Numeros para a tela: quantas transportadoras, quantos documentos."""
    documentos = sum(len(v) for v in grupos.values())
    return {
        "transportadoras": len(grupos),
        "documentos": documentos,
        "por_transportadora": sorted(
            ((nome, len(linhas)) for nome, linhas in grupos.items()),
            key=lambda par: (-par[1], par[0])),
    }


def texto_documento(linha):
    """Como o CTe aparece na tabela do e-mail."""
    return str(linha.get("ctrc") or "").strip() or SEM_DOCUMENTO


def registros_para_marcar(transportadora, linhas, unidade_padrao=""):
    """Os registros a gravar depois que a cobranca saiu.

    Um por documento. Sao eles que fazem a proxima leva pular o que ja foi
    pedido, entao gravar de menos recobra e gravar de mais perde a cobranca.
    """
    saida = []
    for linha in linhas:
        k = linha.get("chave") or chave(transportadora, linha.get("ctrc"))
        if not k:
            continue
        saida.append({
            "chave": k,
            "transportadora": str(transportadora or "").strip(),
            "ctrc": texto_documento(linha),
            "unidade": str(linha.get("unidade") or unidade_padrao or "").strip(),
            "entrega": linha["entrega"].strftime("%Y-%m-%d")
                       if _como_data(linha.get("entrega")) else "",
        })
    return saida


def chaves_cobradas(registros):
    """O conjunto de chaves ja cobradas, a partir dos registros guardados."""
    return {str(r.get("chave") or "") for r in (registros or []) if r.get("chave")}


def dias_disponiveis(linhas, hoje=None, dias=JANELA_PADRAO, ja_cobrados=()):
    """[(dia, quantos documentos)] da janela, do mais recente para o mais antigo.

    E o que a tela oferece para marcar. Conta o que SOBROU depois de tirar o
    que ja foi cobrado: um dia inteiro ja cobrado some da lista, em vez de
    aparecer com zero e confundir quem marca.
    """
    selecionadas, _ = selecionar(linhas, hoje=hoje, dias=dias,
                                 ja_cobrados=ja_cobrados)
    contagem = {}
    for linha in selecionadas:
        contagem[linha["entrega"]] = contagem.get(linha["entrega"], 0) + 1
    return sorted(contagem.items(), reverse=True)


def normalizar_destino(texto):
    """Chave estavel de um destino de e-mail.

    "A@x.com; b@x.com" e "b@x.com;A@X.com" sao o mesmo destino e precisam virar
    a mesma chave. Sem isso a mesma equipe receberia dois e-mails, um por
    unidade, so porque o cadastro escreveu os enderecos em outra ordem.
    """
    enderecos = {e.strip().lower()
                 for e in str(texto or "").replace(",", ";").replace("\n", ";").split(";")
                 if e.strip()}
    return ";".join(sorted(enderecos))


def dividir_por_destino(linhas, destino_de_unidade, por_unidade=False):
    """Um envio por destinatario distinto: [{destino, unidades, linhas}].

    Com `por_unidade`, a unidade tambem separa: duas filiais que compartilham
    o mesmo contato recebem um e-mail cada, e nao um so com tudo junto. E o
    que o disparo usa, porque um envio que cobre duas unidades entra na
    Contabilizacao por uma so - a outra fica como se nunca tivesse cobrado.

    Uma transportadora que entregou por duas unidades pode ter uma equipe
    diferente em cada uma - a Braspress atende o PA com um time e as demais
    filiais com outro. Resolver o contato so pela primeira unidade do grupo
    deixava a outra equipe sem receber nada, embora o contato dela estivesse
    cadastrado, e ainda assim marcava os CT-e dela como ja cobrados.

    Unidades cujo destino resolve igual voltam juntas num envio so: com
    cadastro global a transportadora continua recebendo um unico e-mail com
    todos os CT-e. O lote sem destino volta tambem, com `destino` vazio, para
    quem chama avisar e nao marcar esses documentos como cobrados.
    """
    lotes = {}
    for linha in linhas:
        unidade = str(linha.get("unidade") or "").strip() or SEM_UNIDADE
        bruto = destino_de_unidade(unidade)
        chave_destino = normalizar_destino(bruto)
        chave_lote = (chave_destino, unidade) if por_unidade else chave_destino
        lote = lotes.get(chave_lote)
        if lote is None:
            lote = {"destino": str(bruto or "").strip(),
                    "unidades": [], "linhas": []}
            lotes[chave_lote] = lote
        if unidade not in lote["unidades"]:
            lote["unidades"].append(unidade)
        lote["linhas"].append(linha)
    # Quem tem destino sai primeiro; a ordem entre eles e a da unidade, para o
    # disparo ser sempre o mesmo com a mesma planilha.
    return sorted(lotes.values(),
                  key=lambda l: (not l["destino"], l["unidades"][0]))
