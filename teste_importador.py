"""
Testes do importador de e-mails por unidade.

Rode com:  python teste_importador.py

O risco que estes testes guardam e o pior possivel neste projeto: casar o nome
errado faz a cobranca de atraso sair para outra empresa. Por isso boa parte dos
casos verifica o que o importador se RECUSA a fazer sozinho.
"""

import sys
import importador_transportadoras as imp

_falhas = []


def checar(descricao, obtido, esperado):
    if obtido == esperado:
        print(f"  ok   {descricao}")
    else:
        print(f"  FALHA {descricao}\n        esperado: {esperado!r}\n        obtido:   {obtido!r}")
        _falhas.append(descricao)


print("normalizacao")
checar("espaco inquebravel vira espaco comum",
       imp.normalizar_nome("ALMAKS TRANSPORTES E COMERCIO\xa0LTDA"),
       "ALMAKS TRANSPORTES E COMERCIO LTDA")
checar("acento e pontuacao somem",
       imp.normalizar_nome("Solu\u00e7\u00e3o Loca\u00e7\u00e3o & Transportes Ltda."),
       "SOLUCAO LOCACAO TRANSPORTES LTDA")
checar("nome so de termo generico nao fica vazio",
       imp.tokens_nucleo("TRANSPORTADORA"), ["TRANSPORTADORA"])

print("casamento de nomes")
checar("razao social longa casa com nome curto",
       imp.pontuar("BRASPRESS TRANSPORTES URGENTES LTDA", "Braspress Transportes") >= imp.CORTE_AUTOMATICO,
       True)
checar("sufixo -ME nao separa a mesma empresa",
       imp.pontuar("ACCERT TRANSPORTES E LOGISTICA LTDA-ME", "Accert Transportes E Logistica LTDA") >= imp.CORTE_AUTOMATICO,
       True)
checar("empresas distintas NAO casam automaticamente",
       imp.pontuar("KR TRANSPORTES", "WBA TRANSPORTES") >= imp.CORTE_AUTOMATICO,
       False)
checar("generico puro nao casa com qualquer um",
       imp.pontuar("TRANSPORTES LTDA", "QUALILOG TRANSPORTES LTDA") >= imp.CORTE_AUTOMATICO,
       False)

print("extracao de e-mails")
checar("quebra de linha colada no endereco",
       imp.extrair_emails("\nfulano@exemplo.com.br")[0], ["fulano@exemplo.com.br"])
checar("varios enderecos na mesma celula",
       imp.extrair_emails("a@x.com; b@y.com, c@z.com")[0], ["a@x.com", "b@y.com", "c@z.com"])
checar("texto sem arroba e ignorado",
       imp.extrair_emails("sem email")[0], [])
checar("endereco quebrado e reportado",
       imp.extrair_emails("fulano@semdominio")[1], ["fulano@semdominio"])

print("sigla da aba")
checar("FOTUS SP -> SP", imp.sigla_da_aba("FOTUS SP"), "SP")
checar("FOTUS MT -> MT", imp.sigla_da_aba("FOTUS MT"), "MT")

print("resolucao por unidade (o ponto central)")
dados = {
    "PA": {"Braspress Transportes": ["contato.pa@transportadora-exemplo.com"]},
    "SP": {"Braspress Transportes": ["contato.sp@transportadora-exemplo.com"]},
}
indice = imp.construir_indice(dados)
checar("mesma transportadora, contato do PA",
       imp.resolver("BRASPRESS TRANSPORTES URGENTES LTDA", "PA", indice)[0],
       ["contato.pa@transportadora-exemplo.com"])
checar("mesma transportadora, contato de SP",
       imp.resolver("BRASPRESS TRANSPORTES URGENTES LTDA", "SP", indice)[0],
       ["contato.sp@transportadora-exemplo.com"])
checar("unidade sem cadastro devolve vazio",
       imp.resolver("BRASPRESS TRANSPORTES URGENTES LTDA", "ES", indice)[0], [])
checar("transportadora desconhecida devolve vazio",
       imp.resolver("EMPRESA INEXISTENTE XYZ", "SP", indice)[0], [])

print("empate nao e resolvido sozinho")
ambiguo = imp.construir_indice({"SP": {"Alfa Transportes": ["a@x.com"],
                                       "Beta Transportes": ["b@x.com"]}})
checar("nome que empata entre dois cadastros nao escolhe",
       imp.resolver("Transportes", "SP", ambiguo)[0], [])

print("plano de importacao preserva o que ja existe")
plano = imp.planejar_importacao(
    {"SP": {"Braspress Transportes": ["x@transportadora-exemplo.com"]}},
    ["BRASPRESS TRANSPORTES URGENTES LTDA", "EMPRESA SEM PLANILHA"],
)
checar("casa a conhecida", plano["automaticos"],
       {"BRASPRESS TRANSPORTES URGENTES LTDA": "Braspress Transportes"})
checar("a que nao esta na planilha fica intocada",
       plano["sem_contato"], ["EMPRESA SEM PLANILHA"])


# ---------------------------------------------------------------------------
# Mapa de filiais
#
# Le as constantes direto do fonte com ast, sem importar o app (que puxa
# tkinter, matplotlib e o Outlook). O alvo aqui e um bug silencioso: chave
# repetida num dict literal nao da erro em Python - a ultima simplesmente
# vence e a primeira some sem aviso. Foi o que aconteceu com o CNPJ
# 07117654000653, declarado para ES e depois para GO: toda carga de ES com
# esse CNPJ era roteada como GO.
# ---------------------------------------------------------------------------
import ast


def _ler_constantes(caminho="app_logistica.py"):
    with open(caminho, encoding="utf-8") as f:
        arvore = ast.parse(f.read())
    mapa_pares, siglas = None, None
    for no in arvore.body:
        if not isinstance(no, ast.Assign):
            continue
        nome = getattr(no.targets[0], "id", None)
        if nome == "MAPA_FILIAIS" and isinstance(no.value, ast.Dict):
            mapa_pares = [
                (ast.literal_eval(k), ast.literal_eval(v))
                for k, v in zip(no.value.keys, no.value.values)
            ]
        elif nome == "SIGLAS_TIMES":
            siglas = ast.literal_eval(no.value)
    return mapa_pares, siglas


print("mapa de filiais")
_pares, _siglas = _ler_constantes()
checar("MAPA_FILIAIS foi encontrado no fonte", _pares is not None, True)
checar("SIGLAS_TIMES foi encontrado no fonte", _siglas is not None, True)

_cnpjs = [c for c, _ in _pares]
_duplicados = sorted({c for c in _cnpjs if _cnpjs.count(c) > 1})
checar("nenhum CNPJ declarado duas vezes", _duplicados, [])

checar("todo CNPJ tem 14 digitos",
       sorted({c for c in _cnpjs if not (c.isdigit() and len(c) == 14)}), [])

_siglas_mapa = sorted({nome.split(" - ")[0] for _, nome in _pares})
checar("toda filial do mapa esta em SIGLAS_TIMES",
       [s for s in _siglas_mapa if s not in (_siglas or [])], [])
checar("toda sigla de SIGLAS_TIMES tem CNPJ no mapa",
       [s for s in (_siglas or []) if s not in _siglas_mapa], [])
checar("MT cadastrado", "MT" in _siglas_mapa, True)


# ---------------------------------------------------------------------------
# Atualizacao automatica
#
# O risco aqui e duplo: deixar de oferecer uma atualizacao que existe, e pior,
# substituir um app que funciona por um arquivo corrompido. A troca so pode
# acontecer com o conteudo conferido.
# ---------------------------------------------------------------------------
import hashlib
import os
import shutil
import tempfile
import zipfile

import atualizador


print("comparacao de versao")
checar("le numero a numero", atualizador.versao_tupla("35.10.2"), (35, 10, 2))
checar("35.10 e mais nova que 35.9 (nao compara como texto)",
       atualizador.ha_atualizacao("35.9", "35.10"), True)
checar("35.9 nao e mais nova que 35.10",
       atualizador.ha_atualizacao("35.10", "35.9"), False)
checar("mesma versao nao atualiza", atualizador.ha_atualizacao("35.1", "35.1"), False)
checar("versao maior atualiza", atualizador.ha_atualizacao("35.1", "36.0"), True)
checar("remota vazia nao atualiza", atualizador.ha_atualizacao("35.1", ""), False)
checar("prefixo 'v' nao atrapalha", atualizador.ha_atualizacao("v35.1", "v35.2"), True)

print("rodando pelo codigo-fonte nao ha binario a trocar")
checar("executavel_atual devolve None fora do .exe", atualizador.executavel_atual(), None)


class _RespostaFalsa:
    """Imita o streaming do requests, sem rede."""

    def __init__(self, dados, content_length=None):
        self._dados = dados
        self.headers = {"Content-Length": str(content_length if content_length is not None else len(dados))}

    def raise_for_status(self):
        pass

    def iter_content(self, chunk_size=1):
        for i in range(0, len(self._dados), chunk_size):
            yield self._dados[i:i + chunk_size]

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def _com_resposta(dados, content_length=None):
    original = atualizador.requests.get
    atualizador.requests.get = lambda *a, **k: _RespostaFalsa(dados, content_length)
    return original


print("download conferido")
CONTEUDO = b"executavel-de-mentira" * 500
HASH_OK = hashlib.sha256(CONTEUDO).hexdigest()

_orig = _com_resposta(CONTEUDO)
try:
    with tempfile.TemporaryDirectory() as tmp:
        destino = os.path.join(tmp, "novo.exe")

        ok, _ = atualizador.baixar("http://x/y.exe", destino, sha256_esperado=HASH_OK)
        checar("baixa quando o hash confere", ok, True)
        checar("arquivo foi gravado", os.path.isfile(destino), True)
        checar("conteudo integro", open(destino, "rb").read(), CONTEUDO)

        destino2 = os.path.join(tmp, "novo2.exe")
        ok2, msg2 = atualizador.baixar("http://x/y.exe", destino2, sha256_esperado="0" * 64)
        checar("RECUSA quando o hash nao confere", ok2, False)
        checar("nao deixa arquivo para tras", os.path.isfile(destino2), False)
        checar("explica o motivo", "nao confere" in msg2, True)

        # Content-Length maior que o recebido: download truncado.
        atualizador.requests.get = lambda *a, **k: _RespostaFalsa(CONTEUDO, content_length=len(CONTEUDO) + 999)
        destino3 = os.path.join(tmp, "novo3.exe")
        ok3, msg3 = atualizador.baixar("http://x/y.exe", destino3)
        checar("RECUSA download truncado", ok3, False)
        checar("nao deixa arquivo truncado", os.path.isfile(destino3), False)

        # Sem lixo temporario sobrando apos as falhas.
        checar("nenhum arquivo .parcial sobrou",
               [f for f in os.listdir(tmp) if f.endswith(".parcial")], [])
finally:
    atualizador.requests.get = _orig

print("script de troca da pasta")
with tempfile.TemporaryDirectory() as tmp:
    pasta = os.path.join(tmp, "RPA_DISPARO_DE_EMAILS_LOG")
    nova = os.path.join(tmp, "_rpa_nova_versao")
    os.makedirs(pasta)
    os.makedirs(nova)
    open(os.path.join(pasta, "RPA_DISPARO_DE_EMAILS_LOG.exe"), "wb").write(b"antigo")
    bat = atualizador.montar_script_troca(
        pasta, nova, "RPA_DISPARO_DE_EMAILS_LOG.exe", pid=4242)
    texto = open(bat, encoding="utf-8").read()
    pasta_win = atualizador.caminho_windows(pasta)

    checar("script foi criado", os.path.isfile(bat), True)
    checar("aponta para a instalacao atual", pasta_win in texto, True)
    checar("aponta para a pasta extraida", atualizador.caminho_windows(nova) in texto, True)
    checar("guarda a versao anterior", ".anterior" in texto, True)
    checar("restaura se a instalacao falhar", ":restaurar" in texto, True)
    checar("reabre o app no fim", 'start "" "%EXE%"' in texto, True)
    checar("desiste em vez de esperar para sempre", "GTR 90" in texto, True)

    # O cmd mantem o .bat aberto enquanto roda: dentro da pasta trocada, ele
    # seria renomeado junto e o script morreria no meio da substituicao.
    checar("o script fica fora da pasta que ele substitui",
           os.path.dirname(os.path.abspath(bat)).lower(),
           os.path.dirname(os.path.abspath(pasta)).lower())

    # O cmd.exe le "/" como inicio de switch: um caminho com barra normal faz
    # move e rmdir falharem calados, e a atualizacao nao acontece.
    checar("nenhuma barra normal nos caminhos do script",
           [l for l in texto.splitlines() if l.startswith('set "PASTA=') and "/" in l], [])
    checar("o exe e montado dentro da pasta nova",
           'set "EXE=' + pasta_win + chr(92) + 'RPA_DISPARO_DE_EMAILS_LOG.exe"' in texto, True)

    # tasklist corta o nome da imagem em 25 caracteres, entao a espera e por PID.
    checar("espera pelo PID, nao pelo nome", 'PID eq %PID%' in texto, True)
    checar("o PID recebido vai para o script", 'set "PID=4242"' in texto, True)

    # Renomear a pasta so e possivel depois que nada dentro dela esta em uso;
    # por isso ha novas tentativas em vez de desistir na primeira falha.
    checar("troca por renomeacao da pasta",
           'move /y "%PASTA%" "%ANTERIOR%"' in texto, True)
    checar("insiste antes de desistir", "TROCA% GEQ" in texto, True)
    checar("nao usa copy como teste de app fechado", "copy /y" in texto, False)

    # Sobrar a instalacao anterior significa 108 MB parados ao lado do app.
    checar("insiste para apagar a versao anterior", ":limpar" in texto, True)
    checar("mas desiste em vez de travar a janela", "LIMPEZA% GEQ" in texto, True)
    checar("so limpa depois de reabrir o app",
           texto.index('start "" "%EXE%"') < texto.index(":limpar"), True)

print("pacote ZIP")
with tempfile.TemporaryDirectory() as tmp:
    origem = os.path.join(tmp, "RPA_DISPARO_DE_EMAILS_LOG")
    os.makedirs(os.path.join(origem, "_internal"))
    open(os.path.join(origem, "RPA_DISPARO_DE_EMAILS_LOG.exe"), "wb").write(b"exe")
    open(os.path.join(origem, "_internal", "x.dll"), "wb").write(b"dll")
    zipado = shutil.make_archive(os.path.join(tmp, "pacote"), "zip", tmp,
                                 "RPA_DISPARO_DE_EMAILS_LOG")

    destino = os.path.join(tmp, "saida")
    pasta = atualizador.extrair_zip(zipado, destino)
    checar("extrai e devolve a pasta do app",
           os.path.basename(pasta), "RPA_DISPARO_DE_EMAILS_LOG")
    checar("o executavel veio junto",
           os.path.isfile(os.path.join(pasta, "RPA_DISPARO_DE_EMAILS_LOG.exe")), True)
    checar("as dependencias vieram junto",
           os.path.isfile(os.path.join(pasta, "_internal", "x.dll")), True)

    # Um ZIP e arquivo baixado da internet: um membro apontando para fora
    # sobrescreveria arquivos do usuario.
    malicioso = os.path.join(tmp, "malicioso.zip")
    with zipfile.ZipFile(malicioso, "w") as z:
        z.writestr("../fuga.txt", "nao deveria sair")
    try:
        atualizador.extrair_zip(malicioso, os.path.join(tmp, "saida2"))
        recusou = False
    except IOError:
        recusou = True
    checar("RECUSA pacote que escreve fora da pasta", recusou, True)
    checar("nada escapou", os.path.exists(os.path.join(tmp, "fuga.txt")), False)


print("leitura do .env pelo publicador")
# O publicador roda na maquina de quem faz o build e precisa de duas
# credenciais. Elas vivem no .env, que nao e versionado; estes testes usam um
# arquivo ficticio, com nomes proprios, para nao depender do .env real.
import publicar_versao

with tempfile.TemporaryDirectory() as tmp:
    with open(os.path.join(tmp, ".env"), "w", encoding="utf-8") as f:
        f.write(
            "# comentario\n"
            "\n"
            "TESTE_SIMPLES=valor-simples\n"
            # "set X=..." e "export X=..." sao como a linha sai de um passo a
            # passo de terminal colado no arquivo. Sem limpar o prefixo, a
            # variavel passaria a se chamar "set X" e nunca seria encontrada.
            "set TESTE_COM_SET=valor-do-set\n"
            "export TESTE_COM_EXPORT=valor-do-export\n"
            '  TESTE_ASPAS = "com aspas"  \n'
            "TESTE_REPETIDA=primeiro\n"
            "set TESTE_REPETIDA=segundo\n"
            "TESTE_NO_AMBIENTE=do-arquivo\n"
            "TESTE_SEM_IGUAL\n"
        )

    for chave in ("TESTE_SIMPLES", "TESTE_COM_SET", "TESTE_COM_EXPORT",
                  "TESTE_ASPAS", "TESTE_REPETIDA", "TESTE_SEM_IGUAL"):
        os.environ.pop(chave, None)
    os.environ["TESTE_NO_AMBIENTE"] = "do-terminal"

    anterior = os.getcwd()
    os.chdir(tmp)
    try:
        arquivos, chaves = publicar_versao.carregar_env()
    finally:
        os.chdir(anterior)

    checar("le uma linha normal", os.environ.get("TESTE_SIMPLES"), "valor-simples")
    checar("tira o prefixo set", os.environ.get("TESTE_COM_SET"), "valor-do-set")
    checar("tira o prefixo export", os.environ.get("TESTE_COM_EXPORT"),
           "valor-do-export")
    checar("tira aspas e espacos", os.environ.get("TESTE_ASPAS"), "com aspas")
    checar("a ultima repeticao vence", os.environ.get("TESTE_REPETIDA"), "segundo")
    # Quem exportou no terminal quer sobrescrever o arquivo naquela publicacao.
    checar("o ambiente tem prioridade sobre o arquivo",
           os.environ.get("TESTE_NO_AMBIENTE"), "do-terminal")
    checar("linha sem = e ignorada", "TESTE_SEM_IGUAL" in os.environ, False)
    checar("nao inventa a chave 'set X'", "set TESTE_COM_SET" in chaves, False)
    checar("le o .env do diretorio atual",
           os.path.join(tmp, ".env") in arquivos, True)
    # O resumo impresso na publicacao mostra estes nomes; os valores sao
    # segredo e nunca saem da funcao.
    checar("devolve os nomes das chaves",
           {"TESTE_SIMPLES", "TESTE_COM_SET"}.issubset(set(chaves)), True)


print()
if _falhas:
    print(f"{len(_falhas)} FALHA(S): " + "; ".join(_falhas))
    sys.exit(1)
print("Todos os testes passaram.")
