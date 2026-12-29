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


def vem_antes(texto, primeiro, segundo):
    """True so se os dois trechos existem e estao nessa ordem.

    Com texto.index cru, uma checagem de ordem ESTOURA quando a ancora some
    - e um teste que quebra interrompe a suite e esconde todas as checagens
    seguintes. Ordem errada e ancora ausente sao ambas falhas, nao acidentes.
    """
    i, j = texto.find(primeiro), texto.find(segundo)
    return i >= 0 and j >= 0 and i < j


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

    # Incidente da 35.4: o cmd herdava o diretorio atual do aplicativo, que e a
    # propria pasta a renomear. O Windows recusa renomear a pasta que e o
    # diretorio atual de um processo, entao o move falhava "em uso por outro
    # processo" nas 15 tentativas e ninguem recebia a versao nova.
    checar("sai da pasta antes de tentar renomear", 'cd /d "%~dp0"' in texto, True)
    checar("o cd vem antes do primeiro move",
           vem_antes(texto, 'cd /d "%~dp0"', "move /y"), True)
    checar("registra o resultado num log", "_atualizacao.log" in texto, True)

    # Com Git ou utilitarios Unix no PATH, "find" e "timeout" resolvem para as
    # versoes GNU e a espera pelo aplicativo acaba na hora: a troca seria
    # tentada com ele ainda aberto, e falharia.
    checar("chama tasklist, find e timeout pelo caminho do Windows",
           [c for c in ("tasklist.exe", "find.exe", "timeout.exe")
            if '"%SYS%' + chr(92) + c + '"' not in texto], [])
    checar("define onde fica o System32", 'set "SYS=%SystemRoot%' in texto, True)

    # O script e montado com f-string, onde "\t" e "\f" viram tabulacao e
    # avanco de pagina sem aviso nenhum e o comando sai corrompido.
    checar("nenhum escape acidental virou caractere de controle",
           [repr(l) for l in texto.splitlines()
            if any(c in l for c in "\t\f\v\b\r\a")], [])

    # A casca da extracao ficava na pasta do usuario depois de cada atualizacao.
    # No layout real o pacote tem pasta de topo, entao a versao nova fica DENTRO
    # da pasta de extracao e so a casca sobra para apagar.
    dentro = os.path.join(nova, "RPA_DISPARO_DE_EMAILS_LOG")
    bat2 = atualizador.montar_script_troca(
        pasta, dentro, "RPA_DISPARO_DE_EMAILS_LOG.exe", pid=4242, pasta_extracao=nova)
    checar("apaga a casca da extracao no fim",
           'set "EXTRACAO=' + atualizador.caminho_windows(nova) + '"'
           in open(bat2, encoding="utf-8").read(), True)

    # Quando o zip nao tem pasta de topo, extrair_zip devolve a propria pasta de
    # extracao: apaga-la levaria junto o aplicativo recem-instalado.
    bat3 = atualizador.montar_script_troca(
        pasta, nova, "RPA_DISPARO_DE_EMAILS_LOG.exe", pid=4242, pasta_extracao=nova)
    checar("nao apaga a extracao quando ela e a propria versao nova",
           'set "EXTRACAO="' in open(bat3, encoding="utf-8").read(), True)

    # E nunca uma pasta que contenha a instalacao: seria apagar o aplicativo.
    bat4 = atualizador.montar_script_troca(
        pasta, dentro, "RPA_DISPARO_DE_EMAILS_LOG.exe", pid=4242, pasta_extracao=tmp)
    checar("nao apaga uma pasta que contem o aplicativo",
           'set "EXTRACAO="' in open(bat4, encoding="utf-8").read(), True)

    disparos = {}

    class _PopenFalso:
        def __init__(self, *args, **kwargs):
            disparos["args"], disparos["kwargs"] = args, kwargs

    _popen_real = atualizador.subprocess.Popen
    atualizador.subprocess.Popen = _PopenFalso
    try:
        atualizador.disparar_troca(bat)
    finally:
        atualizador.subprocess.Popen = _popen_real

    checar("a troca nao e disparada de dentro da pasta trocada",
           os.path.abspath(disparos["kwargs"]["cwd"]).lower(),
           os.path.abspath(tmp).lower())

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
           vem_antes(texto, 'start "" "%EXE%"', ":limpar"), True)

    # Dezembro/2026: o antivirus removeu o executavel recem-baixado numa
    # maquina do time. O script trocava a pasta assim mesmo e, mais adiante,
    # apagava a versao anterior - a maquina ficava sem aplicativo nenhum e
    # sem como voltar. Daqui em diante a troca so avanca com o .exe em maos.
    _exe = chr(92) + "RPA_DISPARO_DE_EMAILS_LOG.exe"
    checar("nao instala um pacote sem executavel",
           'if not exist "%NOVA%' + _exe + '" goto semexe' in texto, True)
    checar("a conferencia vem antes de mexer na instalacao",
           vem_antes(texto, "goto semexe", 'move /y "%PASTA%"'), True)
    checar("e confere de novo depois da troca",
           'if not exist "%EXE%" goto restaurar' in texto, True)
    checar("so apaga a versao anterior depois dessa conferencia",
           vem_antes(texto, 'if not exist "%EXE%" goto restaurar',
                     ":limpar"), True)

    # Restaurar e devolver a anterior ao lugar. A pasta ocupada precisa sair
    # da frente, mas so quando ha mesmo uma anterior para voltar: senao um
    # erro de disco deixaria a maquina sem nenhuma das duas.
    checar("tira a pasta da frente apenas com a anterior em maos",
           'if exist "%ANTERIOR%" if exist "%PASTA%" rmdir' in texto, True)
    checar("e avisa quando nem a anterior volta",
           'if not exist "%EXE%" goto semresgate' in texto, True)

    # Um goto para um rotulo inexistente faz o cmd encerrar o script na hora,
    # no meio da troca, sem erro na tela. A conferencia e barata.
    _linhas = [l.strip() for l in texto.splitlines()
               if not l.strip().lower().startswith("rem ")]
    _rotulos = {l[1:] for l in _linhas
                if l.startswith(":") and not l.startswith("::")}
    _gotos = {l.split("goto", 1)[1].strip() for l in _linhas if "goto " in l}
    checar("todo goto tem um rotulo correspondente", sorted(_gotos - _rotulos), [])
    checar("e nenhum rotulo ficou orfao", sorted(_rotulos - _gotos), [])

# ---------------------------------------------------------------------------
# A troca de versao, rodada de verdade pelo cmd.exe. As checagens acima leem
# o script; estas executam. O executavel de mentira e o where.exe do proprio
# Windows - um programa inofensivo que serve so para existir ou sumir.
# ---------------------------------------------------------------------------
print("troca de versao, executando o script")

import subprocess

_MODELO = os.path.join(os.environ.get("SystemRoot", "C:" + chr(92) + "Windows"),
                       "System32", "where.exe")

if os.name != "nt" or not os.path.isfile(_MODELO):
    print("  -- pulado: estes casos so rodam no Windows")
else:
    def _rodar_troca(base, com_exe_novo, some_depois_da_troca):
        """Monta instalacao + versao nova e executa o .bat.

        Devolve (existe_app, marca_instalada, sobrou_anterior, log).
        """
        app = os.path.join(base, "RPA_DISPARO_DE_EMAILS_LOG")
        extracao = os.path.join(base, "_rpa_nova_versao")
        nova = os.path.join(extracao, "RPA_DISPARO_DE_EMAILS_LOG")
        os.makedirs(app)
        os.makedirs(nova)
        shutil.copy(_MODELO, os.path.join(app, "RPA_DISPARO_DE_EMAILS_LOG.exe"))
        open(os.path.join(app, "marca.txt"), "w").write("ANTIGA")
        open(os.path.join(nova, "marca.txt"), "w").write("NOVA")
        if com_exe_novo:
            shutil.copy(_MODELO, os.path.join(nova, "RPA_DISPARO_DE_EMAILS_LOG.exe"))

        caminho = atualizador.montar_script_troca(
            app, nova, "RPA_DISPARO_DE_EMAILS_LOG.exe", pid=999999,
            pasta_script=base, pasta_extracao=extracao)
        script = open(caminho, encoding="utf-8").read()

        # O antivirus apagando o executavel JA instalado nao se reproduz sob
        # encomenda: o del entra no script, logo apos a troca, para levar a
        # execucao ao bloco de restauracao - que e o codigo sob teste.
        if some_depois_da_troca:
            script = script.replace(
                'move /y "%NOVA%" "%PASTA%" >nul 2>&1',
                'move /y "%NOVA%" "%PASTA%" >nul 2>&1\r\ndel /q "%EXE%" >nul 2>&1', 1)
        # Sem isto cada caso pisca uma janela de console na tela de quem roda
        # os testes. Que o start aponta para o lugar certo as checagens de
        # leitura ja garantem; aqui o que importa e o aplicativo sobreviver.
        script = script.replace('start "" "%EXE%"', "rem start")
        open(caminho, "w", encoding="utf-8").write(script)

        # stdin fechado: os avisos terminam em "pause", que sem isto ficaria
        # esperando uma tecla para sempre.
        subprocess.run(["cmd.exe", "/c", caminho], stdin=subprocess.DEVNULL,
                       capture_output=True, timeout=120, cwd=base)

        exe = os.path.join(app, "RPA_DISPARO_DE_EMAILS_LOG.exe")
        marca = os.path.join(app, "marca.txt")
        log = os.path.join(base, "_atualizacao.log")
        return (os.path.isfile(exe),
                open(marca).read() if os.path.isfile(marca) else "",
                os.path.isdir(app + ".anterior"),
                open(log, encoding="utf-8", errors="replace").read()
                if os.path.isfile(log) else "")

    # A) o pacote chega sem o executavel: nada pode ser tocado.
    with tempfile.TemporaryDirectory() as tmp:
        _exe, _marca, _sobrou, _log = _rodar_troca(tmp, com_exe_novo=False,
                                                   some_depois_da_troca=False)
        checar("pacote incompleto: o aplicativo continua de pe", _exe, True)
        checar("pacote incompleto: e continua sendo a versao antiga", _marca, "ANTIGA")
        checar("pacote incompleto: nao sobra pasta .anterior", _sobrou, False)
        checar("pacote incompleto: o log explica o cancelamento",
               "instalacao cancelada" in _log, True)
        checar("pacote incompleto: a casca do download e removida",
               os.path.isdir(os.path.join(tmp, "_rpa_nova_versao")), False)

    # B) o executavel some depois da troca: a anterior volta ao lugar.
    with tempfile.TemporaryDirectory() as tmp:
        _exe, _marca, _sobrou, _log = _rodar_troca(tmp, com_exe_novo=True,
                                                   some_depois_da_troca=True)
        checar("executavel removido: o aplicativo volta a existir", _exe, True)
        checar("executavel removido: e e a versao que funcionava", _marca, "ANTIGA")
        checar("executavel removido: a pasta .anterior nao fica para tras",
               _sobrou, False)
        checar("executavel removido: o log registra a restauracao",
               "versao anterior restaurada" in _log, True)

    # C) o caminho normal continua normal.
    with tempfile.TemporaryDirectory() as tmp:
        _exe, _marca, _sobrou, _log = _rodar_troca(tmp, com_exe_novo=True,
                                                   some_depois_da_troca=False)
        checar("atualizacao normal: instala a versao nova", _marca, "NOVA")
        checar("atualizacao normal: com o executavel no lugar", _exe, True)
        checar("atualizacao normal: limpa a pasta anterior", _sobrou, False)
        checar("atualizacao normal: o log diz que concluiu",
               "troca concluida" in _log, True)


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


print("ordem das entradas no pacote publicado")
# O Explorer do Windows extrai na ordem em que o ZIP foi escrito. Com o .exe
# no comeco, o icone aparece segundos antes das DLLs de que ele depende, e
# quem clicar nesse intervalo recebe "O Windows nao pode acessar o
# dispositivo, caminho ou arquivo especificado" - mensagem que aponta para o
# executavel e nao diz uma palavra sobre a DLL que falta. Foi o que aconteceu
# na 35.7. O .exe tem de ser a ULTIMA entrada.
with tempfile.TemporaryDirectory() as tmp:
    pasta = os.path.join(tmp, "APP_FICTICIO")
    os.makedirs(os.path.join(pasta, "_internal", "fundo"))
    arquivos = {
        "APP_FICTICIO.exe": b"executavel",
        "leia-me.txt": b"texto",
        "_internal/python312.dll": b"biblioteca",
        "_internal/fundo/dado.pyd": b"modulo",
    }
    for interno, conteudo in arquivos.items():
        with open(os.path.join(pasta, interno.replace("/", os.sep)), "wb") as f:
            f.write(conteudo)

    pacote = publicar_versao.compactar(pasta)
    try:
        with zipfile.ZipFile(pacote) as z:
            nomes = z.namelist()
            lidos = {n: z.read(n) for n in nomes}

        checar("o .exe e a ultima entrada do ZIP",
               nomes[-1], "APP_FICTICIO/APP_FICTICIO.exe")
        checar("a DLL e gravada antes do .exe",
               nomes.index("APP_FICTICIO/_internal/python312.dll")
               < nomes.index("APP_FICTICIO/APP_FICTICIO.exe"), True)
        # Reordenar nao pode perder nem alterar arquivo: o pacote tem de
        # entregar a pasta inteira, com a pasta na raiz.
        checar("o pacote leva todos os arquivos", len(nomes), len(arquivos))
        checar("o conteudo chega intacto",
               lidos, {"APP_FICTICIO/" + k: v for k, v in arquivos.items()})
        checar("a pasta do app fica na raiz do ZIP",
               all(n.startswith("APP_FICTICIO/") for n in nomes), True)
    finally:
        os.remove(pacote)


print("relatorio diario de entregas")
# O erro caro aqui e contar como entrega do dia o que nao foi entregue - ou
# contar a entrega na unidade errada. O relatorio vai para a diretoria.
import os as _os
import tempfile as _tempfile
from datetime import date as _date

import pandas as _pd

import relatorio_entregas as _rel

_MAPA = {
    "07117654000149": "ES - Espírito Santo",
    "07117654000491": "PE - Pernambuco",
}

_CABECALHO_DATAFRETE = _pd.DataFrame(columns=[
    "NF", "CTRC", "Destino", "Dt. emi.", "Dt. ent.", "Remetente", "Situação",
    "Transportadora", "Dia(s) atraso"])
_achadas = _rel.detectar_colunas(_CABECALHO_DATAFRETE)
checar("acha a transportadora na planilha do Datafrete",
       _achadas.get("transportadora"), "Transportadora")
checar("acha a situacao", _achadas.get("situacao"), "Situação")
checar("acha a data de entrega", _achadas.get("entrega"), "Dt. ent.")
checar("acha o remetente", _achadas.get("remetente"), "Remetente")

_outro = _rel.detectar_colunas(_pd.DataFrame(columns=[
    "Transportador", "Status da entrega", "Data de entrega", "Filial"]))
checar("aceita outros nomes de coluna",
       (_outro.get("transportadora"), _outro.get("situacao"),
        _outro.get("entrega"), _outro.get("remetente")),
       ("Transportador", "Status da entrega", "Data de entrega", "Filial"))

# Pegar a data prevista no lugar da realizada mudaria o dia inteiro do
# relatorio, em silencio.
_prevista = _rel.detectar_colunas(_pd.DataFrame(columns=[
    "Transportadora", "Situação", "Data entrega prevista", "Remetente"]))
checar("nao confunde data prevista com data de entrega",
       _prevista.get("entrega"), None)

# A exportacao traz DUAS colunas "Dt. emi.": a da NF, logo depois do numero
# dela, e a do CTRC, logo depois do CTRC (o pandas renomeia para "Dt. emi..1").
# Pelo nome sao iguais; pegar a da NF jogaria o DACTE no mes anterior.
_REAL = _pd.DataFrame(columns=[
    "Pedido", "Série", "NF", "Dt. emi.", "Remetente", "Destinatário",
    "Transportadora", "Destino", "CTRC", "Dt. emi..1", "Dt. início",
    "Prev. entrega", "Dt. ent.", "Dia(s) atraso", "Situação"])
_real = _rel.detectar_colunas(_REAL)
checar("acha o numero do CTRC", _real.get("ctrc"), "CTRC")
checar("acha a emissao do CTRC, e nao a da nota fiscal",
       _real.get("emissao"), "Dt. emi..1")
checar("nao confunde emissao do CTRC com data de entrega",
       _real.get("entrega"), "Dt. ent.")

checar("nome explicito de emissao do CTRC ganha da posicao",
       _rel.coluna_emissao_ctrc(_pd.DataFrame(columns=[
           "Dt. emissão CTRC", "NF", "Dt. emi.", "CTRC"]), "CTRC"),
       "Dt. emissão CTRC")
# Sem CTRC nao da para saber qual emissao e qual: melhor nao arriscar.
checar("sem coluna de CTRC nao escolhe data de emissao",
       _rel.coluna_emissao_ctrc(_pd.DataFrame(columns=["NF", "Dt. emi."]), None),
       None)
checar("emissao antes do CTRC e da nota, nao serve",
       _rel.coluna_emissao_ctrc(_pd.DataFrame(columns=["Dt. emi.", "CTRC"]), "CTRC"),
       None)

checar("entregue no prazo", _rel.classificar("Entregue - No prazo"), "no_prazo")
checar("entregue fora do prazo", _rel.classificar("Entregue - Fora do prazo"), "fora")
# A linha que mais aparece na planilha e esta: atrasada, mas ainda na rua.
# Contar isso como entrega do dia inflaria o numero mandado para a gestao.
checar("em transito nao e entrega", _rel.classificar("Trânsito - Fora do prazo"), None)
checar("entregue sem dizer o prazo usa os dias de atraso",
       _rel.classificar("Entregue", dias_atraso=2), "fora")
checar("entregue com zero dia de atraso conta no prazo",
       _rel.classificar("Entregue", dias_atraso=0), "no_prazo")

checar("acha a unidade pelo CNPJ",
       _rel.resolver_unidade("FOTUS ENERGIA SOLAR LTDA (07.117.654/0004-91)", _MAPA),
       "PE - Pernambuco")
checar("acha a unidade pela sigla", _rel.resolver_unidade("Viana/ES", _MAPA),
       "ES - Espírito Santo")
checar("CNPJ de fora nao vira unidade",
       _rel.resolver_unidade("OUTRA EMPRESA (11.222.333/0001-44)", _MAPA), None)

checar("frota propria recebe selo",
       _rel.selo_do_transportador("TRANSPORTADOR FOTUS"), "frota própria")
checar("cliente que retira recebe selo FOB",
       _rel.selo_do_transportador("CLIENTE RETIRA | FOB"), "FOB")
checar("transportadora comum nao recebe selo",
       _rel.selo_do_transportador("M S TRANSPORTES"), None)


def _planilha():
    # A ordem das chaves vira a ordem das colunas, e ela importa: a emissao da
    # NF vem antes do CTRC e a do CTRC logo depois dele, como na exportacao.
    def linha(cnpj, transp, situacao, dia, ctrc, emi_ctrc, emi_nf):
        return {"NF": 1, "Dt. emi.": emi_nf,
                "Remetente": f"FOTUS ENERGIA SOLAR LTDA ({cnpj})",
                "Transportadora": transp, "CTRC": ctrc, "Dt. emi..1": emi_ctrc,
                "Situação": situacao, "Dt. ent.": dia}
    return _pd.DataFrame([
        linha("07.117.654/0001-49", "ALFA", "Entregue - No prazo", "02/12/2026",
              "1001", "01/12/2026", "29/11/2026"),
        # mesmo CTRC, segunda nota: nao pode contar dois DACTEs
        linha("07.117.654/0001-49", "ALFA", "Entregue - No prazo", "02/12/2026",
              "1001", "01/12/2026", "29/11/2026"),
        linha("07.117.654/0001-49", "ALFA", "Entregue - Fora do prazo", "02/12/2026",
              "1002", "02/12/2026", "30/11/2026"),
        # CTRC do mes anterior: fica de fora do comparativo
        linha("07.117.654/0001-49", "BETA", "Entregue - No prazo", "02/12/2026",
              "1003", "30/11/2026", "27/11/2026"),
        linha("07.117.654/0001-49", "ZULU", "Entregue - No prazo", "02/12/2026",
              "1004", "03/12/2026", "01/12/2026"),
        linha("07.117.654/0004-91", "GAMA", "Entregue - No prazo", "02/12/2026",
              "2001", "02/12/2026", "01/12/2026"),
        # ruido que nao pode entrar na conta do dia
        linha("07.117.654/0001-49", "ALFA", "Entregue - No prazo", "01/12/2026",
              "1005", "01/12/2026", "28/11/2026"),
        # ainda na rua: nao e entrega, mas o DACTE foi emitido no mes
        linha("07.117.654/0001-49", "DELTA", "Trânsito - Fora do prazo", None,
              "1006", "05/12/2026", "02/12/2026"),
    ])


_rels, _avisos = _rel.apurar(_planilha(), data=_date(2026, 12, 2),
                             mapa_filiais=_MAPA, cidades={"ES": "Viana/ES"})
checar("separa uma apuracao por unidade", [r["sigla"] for r in _rels], ["ES", "PE"])
_es = _rels[0]
checar("conta so as entregas do dia", _es["entregas"], 5)
checar("separa no prazo e fora", (_es["no_prazo"], _es["fora"]), (4, 1))
checar("percentual no prazo", round(_es["pct"], 1), 80.0)
checar("ordena por volume e depois por nome",
       [l["nome"] for l in _es["linhas"]], ["ALFA", "BETA", "ZULU"])
checar("leva a cidade cadastrada para o cabecalho", _es["cidade"], "Viana/ES")
checar("unidade sem cidade cadastrada fica em branco", _rels[1]["cidade"], "")

# O comparativo do mes: 1001 (repetido em duas notas, conta uma vez), 1002,
# 1004, 1005 (entregue noutro dia) e 1006 (ainda na rua). Fica de fora o 1003,
# emitido em novembro. Se o codigo lesse a emissao da NF, daria 2.
checar("conta DACTEs unicos emitidos no mes", _es["dactes_mes"], 5)
checar("diz de que mes e o comparativo", _es["mes_dactes"], "dezembro/2026")
checar("cada unidade tem o seu proprio total de DACTEs",
       _rels[1]["dactes_mes"], 1)

_sem_ctrc = _planilha().drop(columns=["CTRC", "Dt. emi..1"])
_rels_sc, _avisos_sc = _rel.apurar(_sem_ctrc, data=_date(2026, 12, 2),
                                   mapa_filiais=_MAPA)
checar("sem as colunas do CTRC a imagem sai sem o comparativo",
       _rels_sc[0]["dactes_mes"], None)
checar("e o aviso explica o que faltou",
       any("DACTEs do mês" in a for a in _avisos_sc), True)

_vazio, _avisos_vazio = _rel.apurar(_planilha(), data=_date(2026, 11, 15),
                                    mapa_filiais=_MAPA)
checar("dia sem entrega nao inventa relatorio", _vazio, [])
checar("e diz quais dias a planilha tem",
       "01/12" in _avisos_vazio[0] and "02/12" in _avisos_vazio[0], True)

_sem, _avisos_sem = _rel.apurar(_pd.DataFrame({"Nota": [1], "Valor": [2]}),
                                data=_date(2026, 12, 2), mapa_filiais=_MAPA)
checar("planilha errada nao e apurada", _sem, [])
checar("e o aviso mostra as colunas que vieram",
       "Nota" in _avisos_sem[0] and "Valor" in _avisos_sem[0], True)

_tudo, _ = _rel.apurar(_planilha(), data=None, mapa_filiais=_MAPA)
# Sem data entram as 7 entregues (inclusive a do dia anterior) e fica de fora
# a que ainda esta em transito.
checar("sem data apura todas as entregues do arquivo",
       sum(r["entregas"] for r in _tudo), 7)

checar("nome do arquivo tem unidade e dia", _rel.nome_do_arquivo(_es),
       "Entregas_ES_2026-12-02.png")

# Copiar as imagens como ARQUIVOS: o Windows so guarda uma imagem por vez, e
# com CF_HDROP um unico Ctrl+V anexa as unidades todas de uma vez. O bloco tem
# de sair do jeito que o shell espera, senao a colagem nao traz nada.
_arqs = [_os.path.join("C:\\", "relatorios", n) for n in
         ("Entregas_ES_2026-12-02.png", "Entregas_PE_2026-12-02.png")]
_bloco = _rel.montar_lista_de_arquivos(_arqs)
import struct as _struct
_desloc, _x, _y, _nc, _wide = _struct.unpack("<IiiII", _bloco[:20])
checar("a lista comeca logo depois do cabecalho de 20 bytes", _desloc, 20)
checar("os nomes vao em Unicode", _wide, 1)
checar("nao se diz area nao-cliente", _nc, 0)
checar("o conjunto termina em nulo duplo",
       _bloco[-4:], "\0\0".encode("utf-16-le"))
checar("os caminhos voltam inteiros e na ordem",
       _bloco[20:].decode("utf-16-le").rstrip("\0").split("\0"), _arqs)

# O desenho so quebra quando roda: um nome gigante, uma unidade so e 0%
# ja derrubaram versoes anteriores de relatorios parecidos.
_destino = _os.path.join(_tempfile.mkdtemp(prefix="teste_relatorio_"), "r.png")
_extremo = dict(_es, linhas=[dict(_es["linhas"][0],
                                 nome="TRANSPORTES E LOGISTICA DO BRASIL LTDA ME " * 3,
                                 entregas=1, no_prazo=0, fora=1, pct=0.0)],
                entregas=1, no_prazo=0, fora=1, pct=0.0)
_rel.desenhar(_extremo, _destino)
from PIL import Image as _Image
checar("desenha o PNG na largura cheia", _Image.open(_destino).size[0], 2240)
checar("uma unidade so tambem gera imagem", _os.path.getsize(_destino) > 10000, True)

# A banda muda de tres para quatro cartoes conforme o comparativo exista ou
# nao, e os dois caminhos precisam desenhar.
_quatro = dict(_es, dactes_mes=12345, mes_dactes="setembro/2026")
_rel.desenhar(_quatro, _destino)
checar("desenha com o cartao de DACTEs", _os.path.getsize(_destino) > 10000, True)
_rel.desenhar(dict(_es, dactes_mes=None), _destino)
checar("desenha sem o cartao de DACTEs", _os.path.getsize(_destino) > 10000, True)


# ---------------------------------------------------------------------------
# Contabilizacao de envios
#
# O historico e o unico registro de que um e-mail de cobranca saiu. Tres riscos
# guardados aqui:
#
#  - o mesmo disparo tem duas caras (ate a 35.6 o tipo vinha colado no nome,
#    "BRASPRESS (XML CTE)"). Ler errado duplica a transportadora no ranking, e
#    comparar errado duplica o registro no banco a cada sincronizacao;
#  - um disparo gravado com o Supabase fora do ar so existe na maquina de quem
#    disparou. Se a sincronizacao seguinte adotar a lista remota antes de
#    subi-lo, ele some;
#  - o banco pode nao ter recebido a migracao das colunas tipo/data_ref. O app
#    precisa continuar gravando, e nao desistir do registro.
# ---------------------------------------------------------------------------
import contabilizacao as contab
from datetime import date as _date

print("contabilizacao: leitura de um registro")
_xml = contab.normalizar({"transportadora": "BRASPRESS (XML CTE)",
                          "data": "04/12/2026", "qtd_notas": 7})
checar("sufixo antigo vira tipo", _xml["tipo"], contab.TIPO_XML)
checar("e sai do nome da transportadora", _xml["transportadora"], "BRASPRESS")

# O caso perigoso: o ALTER TABLE cria tipo com DEFAULT 'cobranca', entao num
# banco sem o UPDATE de migracao as linhas de XML dizem "cobranca". Acreditar
# na coluna contaria cobranca de XML como cobranca de atraso.
_misto = contab.normalizar({"transportadora": "BRASPRESS (XML CTE)",
                            "tipo": "cobranca", "data": "04/12/2026"})
checar("sufixo no nome vence a coluna com valor padrao", _misto["tipo"], contab.TIPO_XML)
checar("coluna vale quando o nome esta limpo",
       contab.normalizar({"transportadora": "BRASPRESS", "tipo": "preventivo"})["tipo"],
       contab.TIPO_PREVENTIVO)
checar("tipo desconhecido nao derruba a leitura",
       contab.normalizar({"transportadora": "X", "tipo": "sei la"})["tipo"],
       contab.TIPO_COBRANCA)

checar("filial vira sigla", contab.sigla_unidade("ES - Espírito Santo"), "ES")
checar("filial vazia tem nome proprio, nao string vazia",
       contab.sigla_unidade(""), contab.SEM_UNIDADE)
checar("data_ref tem precedencia sobre o texto",
       contab.normalizar({"data": "01/01/2020", "data_ref": "2026-12-04"})["dia"],
       _date(2026, 12, 4))
checar("sem data_ref le o texto dd/mm/aaaa",
       contab.normalizar({"data": "04/12/2026"})["dia"], _date(2026, 12, 4))
checar("data ilegivel vira None, nao a data de hoje",
       contab.normalizar({"data": "sem data"})["dia"], None)
checar("qtd_notas invalida vira zero",
       contab.normalizar({"qtd_notas": "N/A"})["qtd_notas"], 0)

print("contabilizacao: recorte")
_base = contab.normalizar_lista([
    {"data": "04/12/2026", "hora": "10:00", "transportadora": "A", "qtd_notas": 5,
     "filial": "ES - Espírito Santo", "tipo": "cobranca"},
    {"data": "20/11/2026", "hora": "09:00", "transportadora": "B", "qtd_notas": 3,
     "filial": "GO - Goiás", "tipo": "preventivo"},
    {"data": "sem data", "hora": "", "transportadora": "C", "qtd_notas": 9,
     "filial": "", "tipo": "cobranca"},
])
checar("lista vem do mais recente para o mais antigo",
       [e["transportadora"] for e in _base], ["A", "B", "C"])
checar("periodo recorta",
       [e["transportadora"] for e in
        contab.recorte(_base, _date(2026, 12, 1), _date(2026, 12, 31))], ["A"])
checar("registro sem data fica fora quando ha periodo",
       "C" in [e["transportadora"] for e in
               contab.recorte(_base, _date(2020, 1, 1), _date(2030, 1, 1))], False)
checar("e entra quando nao ha periodo",
       len(contab.recorte(_base)), 3)
checar("unidade recorta",
       [e["transportadora"] for e in contab.recorte(_base, unidade="GO")], ["B"])
checar("tipo recorta",
       [e["transportadora"] for e in
        contab.recorte(_base, tipos=(contab.TIPO_PREVENTIVO,))], ["B"])

print("contabilizacao: trava de disparo repetido no dia")
# A mesma transportadora atende varias filiais, com contato regional proprio.
# Ate a 35.6 a trava olhava so o nome: o disparo do ES pela manha cancelava o
# de GO a tarde, e as pendencias de GO ficavam sem cobranca naquele dia.
_hoje = contab.normalizar_lista([
    {"data": "04/12/2026", "transportadora": "Braspress Transportes",
     "filial": "ES - Espírito Santo", "tipo": "cobranca"},
])
checar("mesma empresa, mesma unidade, mesmo tipo: bloqueia",
       contab.ja_enviado(_hoje, "BRASPRESS TRANSPORTES", contab.TIPO_COBRANCA, "ES"),
       True)
checar("OUTRA unidade nao e bloqueada",
       contab.ja_enviado(_hoje, "BRASPRESS TRANSPORTES", contab.TIPO_COBRANCA, "GO"),
       False)
checar("outro tipo de disparo nao e bloqueado",
       contab.ja_enviado(_hoje, "BRASPRESS TRANSPORTES", contab.TIPO_XML, "ES"),
       False)
checar("outra transportadora nao e bloqueada",
       contab.ja_enviado(_hoje, "KR TRANSPORTES", contab.TIPO_COBRANCA, "ES"), False)
# Registro anterior a 35.0 nao sabe de qual filial saiu: mantem o
# comportamento antigo e bloqueia qualquer unidade.
_antigo_sem_filial = contab.normalizar_lista([
    {"data": "04/12/2026", "transportadora": "BRASPRESS", "filial": ""},
])
checar("registro sem unidade bloqueia qualquer unidade",
       contab.ja_enviado(_antigo_sem_filial, "BRASPRESS", contab.TIPO_COBRANCA, "GO"),
       True)
checar("dia sem disparo nenhum nao bloqueia",
       contab.ja_enviado([], "BRASPRESS", contab.TIPO_COBRANCA, "ES"), False)

print("contabilizacao: apuracao")
_resumo = contab.apurar(_base)
checar("soma as notas", _resumo["notas"], 17)
checar("conta os disparos", _resumo["disparos"], 3)
checar("conta os dias distintos com envio", _resumo["dias"], 2)
checar("unidade sem nome nao conta como unidade", _resumo["unidades"], 2)

# As duas grafias sao a MESMA transportadora. Contar duas vezes inflaria o
# numero que vai para a apresentacao de resultados.
_duplicada = contab.normalizar_lista([
    {"data": "01/12/2026", "transportadora": "BRASPRESS", "qtd_notas": 4},
    {"data": "02/12/2026", "transportadora": "BRASPRESS (XML CTE)", "qtd_notas": 6},
])
_res_dup = contab.apurar(_duplicada)
checar("mesma transportadora em duas grafias conta uma vez",
       _res_dup["transportadoras"], 1)
checar("mas os tipos continuam separados", len(_res_dup["por_tipo"]), 2)
checar("e as notas somam", _res_dup["notas"], 10)

# As planilhas de origem escrevem o mesmo nome de jeitos diferentes. Contar
# "Transportador Fotus" e "TRANSPORTADOR FOTUS" como duas empresas parte o
# volume da maior transportadora ao meio no slide de resultados.
_grafias = contab.apurar(contab.normalizar_lista([
    {"data": "01/12/2026", "transportadora": "Transportador Fotus", "qtd_notas": 854},
    {"data": "04/12/2026", "transportadora": "TRANSPORTADOR FOTUS", "qtd_notas": 444},
    {"data": "02/12/2026", "transportadora": "Lastro Transportes e Logística", "qtd_notas": 10},
    {"data": "03/12/2026", "transportadora": "LASTRO TRANSPORTES E LOGISTICA", "qtd_notas": 5},
]))
checar("caixa e acento nao criam transportadora nova",
       _grafias["transportadoras"], 2)
checar("e o volume soma na mesma linha",
       _grafias["por_transportadora"][0][2], 1298)
checar("a grafia exibida e a do disparo mais recente",
       _grafias["por_transportadora"][0][0], "TRANSPORTADOR FOTUS")
# O limite do agrupamento: nomes de fato diferentes seguem separados, porque
# juntar empresas distintas mandaria cobranca para a errada.
checar("nomes realmente diferentes continuam separados",
       contab.apurar(contab.normalizar_lista([
           {"data": "01/12/2026", "transportadora": "KR TRANSPORTES"},
           {"data": "01/12/2026", "transportadora": "WBA TRANSPORTES"},
       ]))["transportadoras"], 2)

_meses = contab.apurar(contab.normalizar_lista([
    {"data": "10/12/2026", "transportadora": "A", "qtd_notas": 1},
    {"data": "10/01/2026", "transportadora": "A", "qtd_notas": 2},
]))["por_mes"]
checar("meses saem em ordem cronologica", [m[0] for m in _meses], ["jan/26", "dez/26"])

print("contabilizacao: periodos")
checar("este mes comeca no dia 1",
       contab.periodo(contab.PERIODO_MES, _date(2026, 12, 7)),
       (_date(2026, 12, 1), _date(2026, 12, 7)))
checar("tres meses atravessam a virada do ano",
       contab.periodo(contab.PERIODO_TRIMESTRE, _date(2026, 1, 15)),
       (_date(2025, 11, 1), _date(2026, 1, 15)))
checar("este ano comeca em janeiro",
       contab.periodo(contab.PERIODO_ANO, _date(2026, 12, 7))[0], _date(2026, 1, 1))
checar("tudo nao tem limite", contab.periodo(contab.PERIODO_TUDO), (None, None))
checar("milhar com ponto", contab.numero(7834), "7.834")

print("contabilizacao: relatorio HTML")
_html = contab.montar_html(
    contab.apurar(contab.normalizar_lista([
        {"data": "04/12/2026", "transportadora": "TRANSPORTES <script>", "qtd_notas": 5},
        {"data": "04/12/2026", "transportadora": "OUTRA", "qtd_notas": 2,
         "pendente": True},
    ])),
    "Contabilização de Envios", "Todo o histórico", versao="35.7")
checar("o nome da transportadora e escapado", "<script>" in _html, False)
checar("e aparece escapado", "&lt;script&gt;" in _html, True)
checar("traz o total de notas", ">7<" in _html, True)
checar("avisa que ha disparo fora do banco", "ainda não chegaram ao banco" in _html, True)
checar("nao sobrou marcador de formatacao", "%(azul)s" in _html, False)
checar("fecha o documento", _html.rstrip().endswith("</html>"), True)

# ---------------------------------------------------------------------------
# Supabase: historico
# ---------------------------------------------------------------------------
import supabase_sync


class _Banco(supabase_sync.SupabaseSync):
    """Supabase de mentira: responde do roteiro e guarda o que recebeu.

    Uma resposta str no roteiro significa erro (vira last_error e devolve None),
    qualquer outra coisa e o corpo da resposta.
    """

    def __init__(self, roteiro):
        self.roteiro = list(roteiro)
        self.chamadas = []
        super().__init__(config_path=os.path.join(tempfile.mkdtemp(), "cfg.json"))
        self.url, self.key = "https://exemplo.invalid", "chave"

    def _request(self, method, tabela, params=None, json_body=None, extra_headers=None):
        self.chamadas.append({"metodo": method, "params": params or {},
                              "corpo": json_body})
        resposta = self.roteiro.pop(0) if self.roteiro else []
        if isinstance(resposta, str):
            self.last_error, self.online = resposta, False
            return None
        self.last_error, self.online = "", True
        return resposta


_ERRO_COLUNA = 'HTTP 400: {"code":"42703","message":"column historico_envios.tipo does not exist"}'
_ERRO_CACHE = "HTTP 400: {\"code\":\"PGRST204\",\"message\":\"Could not find the 'tipo' column in the schema cache\"}"
_ERRO_REDE = "HTTPSConnectionPool: Max retries exceeded (Connection aborted)"

print("cadastro: campo de e-mails e marca de unidade remetente")
import cadastro_transportadoras as cad

checar("reconhece a marca de unidade remetente",
       cad.eh_unidade_remetente(cad.DESTINO_UNIDADE), True)
checar("campo vazio nao e marca", cad.eh_unidade_remetente(""), False)
checar("endereco comum nao e marca",
       cad.eh_unidade_remetente("fulano@exemplo.com.br"), False)
# A marca nunca pode sair como destinatario: o Outlook aceitaria a string e
# o e-mail iria parar em lugar nenhum, sem erro visivel.
checar("a marca nao vira endereco", cad.enderecos(cad.DESTINO_UNIDADE), [])
checar("separa por ; , e quebra de linha",
       cad.enderecos("a@x.com; b@x.com,c@x.com\nd@x.com"),
       ["a@x.com", "b@x.com", "c@x.com", "d@x.com"])
checar("junta sem repetir, ignorando caixa",
       cad.juntar(["A@x.com", "a@X.com", "b@x.com"]), "A@x.com;b@x.com")


print("cadastro: situacao de cada transportadora")
_glob = {
    "COM GLOBAL": "cobranca@com.br",
    "SO UNIDADE": "",
    "SEM NADA": "",
    "CLIENTE RETIRA": cad.DESTINO_UNIDADE,
}
_unid = {"ES": {"SO UNIDADE": "es@com.br"}, "SP": {}}
_idx = imp.construir_indice(_unid)

checar("com e-mail global", cad.situacao("COM GLOBAL", _glob, _idx), cad.COM_GLOBAL)
checar("so com contato de unidade",
       cad.situacao("SO UNIDADE", _glob, _idx), cad.SO_UNIDADE)
checar("sem contato nenhum", cad.situacao("SEM NADA", _glob, _idx), cad.SEM_CONTATO)
checar("cobra a unidade remetente",
       cad.situacao("CLIENTE RETIRA", _glob, _idx), cad.UNIDADE_REMETENTE)
# O disparo, ao nao achar a chave exata, procura outra grafia com o mesmo
# nome normalizado. A tela tem de mostrar o mesmo, senao acusa "sem contato"
# em quem o envio atende.
_glob2 = {"KR TRANSPORTES": "kr@com.br", "KR Transportes": ""}
checar("a grafia sem e-mail herda o contato da irma",
       cad.situacao("KR Transportes", _glob2, {}), cad.COM_GLOBAL)


print("cadastro: agrupamento das grafias")
checar("nome de exibicao e a razao social mais completa",
       cad.nome_de_exibicao(["BRASPRESS TRANSPORTES",
                             "BRASPRESS TRANSPORTES URGENTES LTDA"]),
       "BRASPRESS TRANSPORTES URGENTES LTDA")
checar("empate de tamanho fica com a caixa mista",
       cad.nome_de_exibicao(["ALLY TRANSPORTES", "Ally Transportes"]),
       "Ally Transportes")

_g = cad.agrupar(["ALLY TRANSPORTES", "Ally Transportes"],
                 {"ALLY TRANSPORTES": "ally@com.br", "Ally Transportes": ""})
checar("caixa diferente vira uma linha so", len(_g), 1)
checar("e a linha guarda as duas grafias", _g[0]["variantes"],
       ["ALLY TRANSPORTES", "Ally Transportes"])
checar("herdando o contato", _g[0]["situacao"], cad.COM_GLOBAL)

# Esta e a trava central do modulo. Mesmo nucleo nao basta: enquanto as duas
# grafias levarem a caixas diferentes sao dois destinos, e junta-las na tela
# esconderia que editar uma nao muda a outra.
_mesmo_nucleo = {"PEREGRINA TRANSPORTES": "um@com.br",
                 "PEREGRINA TRANSPORTES LTDA": "outro@com.br"}
_g2 = cad.agrupar(sorted(_mesmo_nucleo), _mesmo_nucleo)
checar("mesmo nucleo com destinos diferentes continua separado", len(_g2), 2)

_igual = {"PEREGRINA TRANSPORTES": "um@com.br",
          "PEREGRINA TRANSPORTES LTDA": "um@com.br"}
_g3 = cad.agrupar(sorted(_igual), _igual)
checar("mesmo nucleo com o mesmo destino vira uma linha", len(_g3), 1)
# Ordem e caixa dos enderecos nao mudam quem recebe.
_ordem = {"PEREGRINA TRANSPORTES": "a@x.com;b@x.com",
          "PEREGRINA TRANSPORTES LTDA": "B@x.com;A@x.com"}
checar("ordem e caixa dos enderecos nao criam linha nova",
       len(cad.agrupar(sorted(_ordem), _ordem)), 1)

# Empresas diferentes com nucleos diferentes nao podem encostar uma na outra,
# por mais parecidas que as notas digam que sao.
_perigo = {"E.L TRANSPORTES E LOGISTICA": "", "L M C LACERDA LTDA": ""}
checar("nomes parecidos de empresas diferentes seguem separados",
       len(cad.agrupar(sorted(_perigo), _perigo)), 2)


print("cadastro: contagem e busca")
_base = {"COM GLOBAL": "a@x.com", "SO UNIDADE": "", "SEM NADA": "",
         "CLIENTE RETIRA": cad.DESTINO_UNIDADE}
_grupos = cad.agrupar(sorted(_base), _base, indice=_idx)
_cont = cad.contar(_grupos)
checar("conta o total", _cont["total"], 4)
checar("conta os sem contato", _cont[cad.SEM_CONTATO], 1)
checar("conta os so de unidade", _cont[cad.SO_UNIDADE], 1)
checar("conta os que cobram a unidade", _cont[cad.UNIDADE_REMETENTE], 1)
checar("filtra por situacao",
       [g["nome"] for g in cad.filtrar(_grupos, situacao_alvo=cad.SEM_CONTATO)],
       ["SEM NADA"])
# Quem digita "braspress" precisa achar a linha mesmo que ela se chame
# "BRASPRESS TRANSPORTES URGENTES LTDA" na tela.
_busca = cad.agrupar(["BRASPRESS TRANSPORTES URGENTES LTDA", "Braspress Transportes"],
                     {"BRASPRESS TRANSPORTES URGENTES LTDA": "b@x.com",
                      "Braspress Transportes": "b@x.com"})
checar("a busca olha todas as grafias",
       len(cad.filtrar(_busca, "braspress transportes urgentes")), 1)


print("cadastro: propostas de unificacao")
_cad = {"PEREGRINA TRANSPORTES": "um@com.br",
        "PEREGRINA TRANSPORTES LTDA": "outro@com.br",
        "E.L TRANSPORTES E LOGISTICA": "el@com.br",
        "L M C LACERDA LTDA": "lmc@com.br"}
_gr = cad.agrupar(sorted(_cad), _cad)
_props = cad.sugerir_unificacoes(_gr, _cad)
_fortes = [p for p in _props if p["forte"]]
_fracas = [p for p in _props if not p["forte"]]
checar("mesmo nucleo e proposta forte", len(_fortes), 1)
checar("e reune os dois nomes", _fortes[0]["nomes"],
       ["PEREGRINA TRANSPORTES", "PEREGRINA TRANSPORTES LTDA"])
# O par abaixo tem nota 0.70 e sao duas empresas diferentes. Precisa aparecer
# como fraca - desmarcada, para alguem ler - e nunca como forte.
_par = [p for p in _fracas
        if set(p["nomes"]) == {"E.L TRANSPORTES E LOGISTICA", "L M C LACERDA LTDA"}]
checar("empresas diferentes so entram como proposta fraca", len(_par), 1)
checar("e nenhuma delas vira forte",
       any(set(p["nomes"]) == {"E.L TRANSPORTES E LOGISTICA", "L M C LACERDA LTDA"}
           for p in _fortes), False)


print("cadastro: aplicar a unificacao")
_mudancas = cad.aplicar_unificacao(_fortes[0], _gr, _cad)
checar("as duas grafias passam a ter o mesmo destino",
       sorted(_mudancas), ["PEREGRINA TRANSPORTES", "PEREGRINA TRANSPORTES LTDA"])
checar("reunindo os enderecos das duas",
       sorted(cad.enderecos(list(_mudancas.values())[0])),
       ["outro@com.br", "um@com.br"])
checar("e nada e apagado do cadastro",
       all(n in _cad for n in _mudancas), True)
_depois = dict(_cad, **_mudancas)
checar("depois de aplicar, viram uma linha so",
       len(cad.agrupar(sorted(_depois), _depois)), 3)
# "Cliente Retira" nao tem contato externo; se uma grafia ja foi marcada
# assim, unificar nao pode transformar o grupo numa cobranca normal.
_retira = {"CLIENTE RETIRA FOB": cad.DESTINO_UNIDADE,
           "CLIENTE RETIRA FOB LTDA": "alguem@com.br"}
_gr2 = cad.agrupar(sorted(_retira), _retira)
_p2 = [p for p in cad.sugerir_unificacoes(_gr2, _retira) if p["forte"]]
_m2 = cad.aplicar_unificacao(_p2[0], _gr2, _retira)
checar("a marca de unidade remetente vence na unificacao",
       set(_m2.values()), {cad.DESTINO_UNIDADE})


print("supabase: coluna ausente x queda de rede")
_b = _Banco([])
_b.last_error = _ERRO_COLUNA
checar("reconhece 42703", _b._coluna_ausente(), True)
_b.last_error = _ERRO_CACHE
checar("reconhece PGRST204", _b._coluna_ausente(), True)
_b.last_error = _ERRO_REDE
checar("NAO confunde queda de rede com coluna ausente", _b._coluna_ausente(), False)

print("supabase: leitura do historico")
_linha_nova = {"data_envio": "04/12/2026", "hora_envio": "14:40",
               "transportadora": "ALMAKS", "qtd_notas": 5,
               "filial": "ES - Espírito Santo", "usuario": "fulano",
               "tipo": "xml_cte", "data_ref": "2026-12-04"}
_b = _Banco([[_linha_nova]])
_lido = _b.carregar_historico()
checar("le com as colunas novas", _lido[0]["tipo"], "xml_cte")
checar("marca o banco como migrado", _b.historico_estendido, True)
checar("pediu tipo e data_ref", "tipo" in _b.chamadas[0]["params"]["select"], True)
checar("e tambem o rastro do envio",
       "destinatarios" in _b.chamadas[0]["params"]["select"], True)

_b = _Banco([_ERRO_COLUNA, _ERRO_COLUNA,
             [{"data_envio": "04/12/2026", "hora_envio": "14:40",
               "transportadora": "ALMAKS (XML CTE)", "qtd_notas": 5,
               "filial": "", "usuario": "fulano"}]])
_lido = _b.carregar_historico()
checar("banco sem migracao cai para as colunas antigas", len(_lido), 1)
checar("e nao pede mais as colunas novas",
       "tipo" in _b.chamadas[2]["params"]["select"], False)
checar("marca o banco como nao migrado", _b.historico_estendido, False)

# Base com tipo mas sem destinatarios (a de hoje, antes da migracao 36.4):
# perder o rastro nao pode levar junto o tipo, de que a Contabilizacao depende
# para separar comprovante de cobranca.
_b = _Banco([_ERRO_COLUNA, [dict(_linha_nova)]])
_lido = _b.carregar_historico()
checar("base sem o rastro mantem o tipo", _lido[0]["tipo"], "xml_cte")
checar("e continua marcada como migrada", _b.historico_estendido, True)
checar("so o rastro e dado por ausente", _b.destinatarios_ok, False)
checar("sem pedir o formato mais antigo", len(_b.chamadas), 2)
checar("e o destinatario volta vazio", _lido[0]["destinatarios"], "")

_b = _Banco([_ERRO_REDE])
checar("queda de rede devolve None (o cache local segue valendo)",
       _b.carregar_historico(), None)
checar("e nao tenta o formato antigo por engano", len(_b.chamadas), 1)
checar("nem conclui nada sobre o banco", _b.historico_estendido, None)

print("supabase: gravacao do historico")
_evento = {"data": "04/12/2026", "hora": "14:40", "transportadora": "ALMAKS",
           "qtd_notas": 5, "filial": "ES - Espírito Santo", "usuario": "fulano",
           "tipo": "xml_cte", "data_ref": "2026-12-04"}

_b = _Banco([[]])
checar("grava com as colunas novas", _b.registrar_historico(_evento), True)
checar("mandou o tipo", _b.chamadas[0]["corpo"][0]["tipo"], "xml_cte")

_b = _Banco([_ERRO_CACHE, _ERRO_CACHE, []])
checar("banco sem migracao ainda grava o disparo",
       _b.registrar_historico(_evento), True)
checar("na ultima tentativa manda so as colunas antigas",
       "tipo" in _b.chamadas[2]["corpo"][0], False)
checar("sem perder a quantidade de notas",
       _b.chamadas[2]["corpo"][0]["qtd_notas"], 5)

# Base com tipo e sem rastro: grava o tipo, so larga o destinatario.
_b = _Banco([_ERRO_CACHE, []])
checar("base sem o rastro ainda grava o tipo",
       _b.registrar_historico(dict(_evento, destinatarios="para: x@y.com")), True)
checar("e e o rastro que fica de fora",
       ("tipo" in _b.chamadas[1]["corpo"][0],
        "destinatarios" in _b.chamadas[1]["corpo"][0]), (True, False))
checar("o rastro ia na primeira tentativa",
       _b.chamadas[0]["corpo"][0]["destinatarios"], "para: x@y.com")

_b = _Banco([_ERRO_REDE])
checar("queda de rede devolve falha", _b.registrar_historico(_evento), False)
checar("e NAO repete o INSERT (gravaria em dobro)", len(_b.chamadas), 1)

print("supabase: o mesmo disparo nas duas grafias")
_antigo = {"data": "04/12/2026", "hora": "14:40",
           "transportadora": "ALMAKS (XML CTE)", "qtd_notas": 5,
           "filial": "", "usuario": "fulano", "tipo": ""}
_novo = {"data": "04/12/2026", "hora": "14:40", "transportadora": "ALMAKS",
         "qtd_notas": 5, "filial": "", "usuario": "fulano", "tipo": "xml_cte"}
checar("registro antigo e novo tem a mesma identidade",
       supabase_sync.SupabaseSync._chave_historico(_antigo),
       supabase_sync.SupabaseSync._chave_historico(_novo))

# Com a chave crua, o GET devolveria "ALMAKS (XML CTE)", o pendente diria
# "ALMAKS", e o app reenviaria o mesmo disparo em toda sincronizacao.
_b = _Banco([[{"data_envio": "04/12/2026", "hora_envio": "14:40",
               "transportadora": "ALMAKS (XML CTE)", "qtd_notas": 5,
               "filial": "", "usuario": "fulano"}]])
checar("nao reenvia o que ja esta no banco", _b.migrar_historico([_novo]), True)
checar("e nao chega a fazer o INSERT",
       [c["metodo"] for c in _b.chamadas], ["GET"])

_b = _Banco([[], []])
checar("envia o que falta", _b.migrar_historico([_novo]), True)
checar("com um INSERT", [c["metodo"] for c in _b.chamadas], ["GET", "POST"])
checar("levando o tipo certo", _b.chamadas[1]["corpo"][0]["tipo"], "xml_cte")

_b = _Banco([_ERRO_REDE])
checar("sem conseguir ler o banco, nao envia nada no escuro",
       _b.migrar_historico([_novo]), False)

print("fila de pendentes no aplicativo")
# O app nao pode ser importado aqui (puxa tkinter, matplotlib e o Outlook),
# entao a garantia e lida no fonte. A ORDEM e o ponto: subir os pendentes
# depois de adotar a lista remota apagaria o disparo que so existe nesta
# maquina - o unico registro de que o e-mail saiu.
_fonte_app = open("app_logistica.py", encoding="utf-8").read()
_METODOS_APP = {n.name: n for n in ast.walk(ast.parse(_fonte_app))
                if isinstance(n, ast.FunctionDef)}


def corpo_metodo_de(fonte, nome):
    """Fonte de uma funcao ou metodo, recortada pelo ast.

    Fatiar o texto "ate o proximo def" quebrava a cada metodo renomeado,
    removido ou reordenado - e um teste que ESTOURA interrompe a suite e
    esconde todas as checagens seguintes. Nome que nao existe devolve vazio,
    e a checagem falha como falha, sem derrubar o resto.
    """
    for no in ast.walk(ast.parse(fonte)):
        if isinstance(no, ast.FunctionDef) and no.name == nome:
            return ast.get_source_segment(fonte, no) or ""
    return ""


def corpo_metodo(nome):
    """O mesmo, para os metodos de app_logistica.py."""
    no = _METODOS_APP.get(nome)
    return (ast.get_source_segment(_fonte_app, no) or "") if no else ""
_sinc = corpo_metodo("sincronizar_contatos_e_historico")
checar("a sincronizacao sobe os pendentes",
       "migrar_historico(pendentes)" in _sinc, True)
checar("ANTES de adotar a lista remota",
       _sinc.index("migrar_historico(pendentes)")
       < _sinc.index("self.historico_envios = pendentes + hist"), True)

_reg = corpo_metodo("registrar_historico")
checar("o disparo que nao chegou ao banco fica marcado",
       'evento["pendente"] = True' in _reg, True)
checar("e e gravado no cache local do mesmo jeito",
       "self.historico_envios.insert(0, evento)" in _reg, True)
checar("o preventivo passou a ser contabilizado",
       _fonte_app.count("tipo=contab.TIPO_PREVENTIVO"), 2)
_trava = corpo_metodo("verificar_envio_hoje")
checar("a trava do dia considera a unidade", "sigla_unidade" in _trava, True)
checar("e normaliza so os disparos de hoje",
       _trava.index('ev.get("data") == hoje') > _trava.index("contab.normalizar(ev)"),
       True)
checar("e a cobranca de XML nao suja mais o nome da transportadora",
       '(XML CTE)"' in _fonte_app, False)


print("cadastro agrupado no aplicativo")
# De novo pelo fonte: o app puxa tkinter, matplotlib e o Outlook.
_emails = corpo_metodo("emails_da_transportadora")
# A marca de "cobrar a unidade" tem de ser testada ANTES de o valor virar
# destinatario, nos dois escopos. Se escapasse, o Outlook receberia a
# string "[UNIDADE REMETENTE]" no lugar de um endereco.
checar("a marca e tratada no contato por unidade",
       _emails.index("eh_unidade_remetente") < _emails.index("# Cadastro global"),
       True)
checar("e tambem no cadastro global",
       _emails.count("eh_unidade_remetente"), 3)
checar("caindo sempre no time da filial",
       _emails.count("self.emails_do_time(sigla)"), 3)

# Editar uma grafia precisa valer para as outras do grupo, senao a tela
# mostra unido o que o cadastro mantem separado.
_salvar = corpo_metodo("salvar_contato_transp")
checar("salvar o contato grava a marca escolhida",
       "cad_transp.DESTINO_UNIDADE" in _salvar, True)
checar("e vale para todas as grafias do grupo",
       "for alvo in alvos" in _salvar, True)

# O time da filial ja entra em copia por padrao; sem evitar, apareceria
# duas vezes sempre que a cobranca fosse para a propria unidade.
import re as _re
_copias = [c for c in _re.findall(r"_adicionar_destinatarios\([^)]*\)", _fonte_app)
           if _re.search(r",\s*2\b", c)]
checar("ha chamadas de copia para conferir", len(_copias) >= 5, True)
checar("e toda copia evita quem ja esta no para",
       [c for c in _copias if "evitar=" not in c], [])

# Uma diferenca de caixa nao pode mais criar cadastro novo: era assim que
# "KR Transportes" e "KR TRANSPORTES" passaram a conviver.
_novas = corpo_metodo("_sincronizar_novas_transportadoras")
checar("transportadora nova e comparada pelo nome normalizado",
       "normalizar_nome" in _novas, True)
checar("e o agrupamento e recalculado depois",
       "invalidar_grupos_transp" in _novas, True)

# O agrupamento e caro; recalcular a cada tecla travava a busca.
_render = corpo_metodo("render_lista_lateral")
checar("a lista usa o agrupamento guardado",
       "self.grupos_transportadoras()" in _render, True)
checar("e avisa quantas estao sem e-mail",
       "sem e-mail cadastrado" in _render, True)


print("troca de tela sem travar")
# A validade vale SO para abrir tela. Se um disparo passasse a ler cache, a
# trava que impede cobrar a mesma transportadora duas vezes no mesmo dia
# poderia deixar duas maquinas dispararem em duplicidade.
_assinatura = "def sincronizar_contatos_e_historico(self, forcar=True)"
checar("a sincronizacao vai ao banco por padrao", _assinatura in _fonte_app, True)
_sinc2 = _fonte_app[_fonte_app.index(_assinatura):]
_sinc2 = _sinc2[:_sinc2.index("def sincronizar_com_supabase")]
checar("e pula a ida se foi ha pouco",
       "not forcar and agora - getattr(self, \"_sinc_em\", 0.0) < self.VALIDADE_SINC" in _sinc2,
       True)
checar("marcando a hora mesmo quando deu errado",
       "self._sinc_em = time.time()" in _sinc2, True)

_relaxados = _fonte_app.count("self.sincronizar_contatos_e_historico(forcar=False)")
checar("so duas telas aceitam o cache", _relaxados, 2)
for _tela in ("def show_cadastro", "def show_contabilizacao"):
    _t = _fonte_app[_fonte_app.index(_tela):][:400]
    checar(f"{_tela[4:]} abre sem esperar a rede",
           "sincronizar_contatos_e_historico(forcar=False)" in _t, True)

# Todo caminho que manda e-mail precisa do historico de verdade.
for _acao in ("def acao_disparar(", "def acao_disparar_individual(",
              "def acao_disparar_preventivo_geral(", "def acao_disparar_xml(",
              "def acao_disparar_individual_xml(",
              "def _recarregar_contabilizacao("):
    _t = _fonte_app[_fonte_app.index(_acao):][:900]
    checar(f"{_acao[4:-1]} continua indo ao banco",
           "sincronizar_contatos_e_historico(forcar=False)" in _t, False)

# Uma celula de tabela e texto chapado: tres widgets viravam um.
_grade = corpo_metodo("_linha_grade")
checar("as celulas da tabela sao widgets simples",
       _grade.count("ctk.CTkLabel"), 0)
checar("e as molduras das linhas tambem", _grade.count("ctk.CTkFrame"), 0)
checar("a altura da linha vem da grade, nao do texto",
       "grid_rowconfigure(" in _grade, True)
# Sem a conta da ampliacao, a tabela encolhe numa tela a 125% ou 150%.
_tabela_toda = (_grade + corpo_metodo("linha_tabela")
                + corpo_metodo("cabecalho_tabela"))
checar("o espacamento acompanha a ampliacao do Windows",
       _tabela_toda.count("self.px("), 9)
checar("e nenhuma medida ficou crua",
       [m for m in ("padx=14", "pady=8", "pady=9") if m in _tabela_toda], [])

_px = corpo_metodo("px")
checar("a ampliacao vem do proprio CustomTkinter",
       "ScalingTracker.get_widget_scaling" in _px, True)
checar("e nao quebra se ele nao souber responder", "except Exception" in _px, True)

# Os quatro graficos custam ~0,7s cada: feitos na hora, a janela congela.
_graf = corpo_metodo("_grafico_envios")
checar("o grafico e desenhado depois da tela aparecer",
       "self.after_idle(desenhar)" in _graf, True)
checar("e desiste se o cartao ja sumiu", "cartao.winfo_exists()" in _graf, True)

# Regravar 9 MB identicos numa pasta sincronizada custava segundos.
_salvar_json = corpo_metodo("salvar_json")
checar("nao regrava o JSON que nao mudou", "return False" in _salvar_json, True)


print("comprovante de entrega: o que entra na cobranca")
import comprovantes as _cp
from datetime import date as _date, datetime as _dt, timedelta as _td

_HOJE = _date(2026, 12, 10)
def _linha(transp, ctrc, dias, classe="no_prazo", unidade="SP - Sao Paulo"):
    return {"transportadora": transp, "ctrc": ctrc, "classe": classe,
            "unidade": unidade, "entrega": _HOJE - _td(days=dias)}

_base = [
    _linha("BRASPRESS", "1234", 2),
    _linha("BRASPRESS", "1235", 5, classe="fora"),
    _linha("Braspress ", "01234", 2),          # mesma empresa, mesmo documento
    _linha("ACCERT", "1234", 9, unidade="GO - Goias"),  # CTe igual, outra empresa
    _linha("ACCERT", "999", 40, unidade="GO - Goias"),  # fora da janela
    _linha("XPTO", "77", 3, classe=None),      # ainda em transito
    _linha("XPTO", "", 3),                     # sem documento para cobrar
]

_sel, _rep = _cp.selecionar(_base, hoje=_HOJE, dias=15)
checar("so entra entrega concluida", [l["ctrc"] for l in _sel if l["classe"] is None], [])
checar("so entra o que tem documento", [l for l in _sel if not l["ctrc"]], [])
checar("entrega velha fica de fora", "999" in [l["ctrc"] for l in _sel], False)
checar("e a janela maior a traz de volta",
       "999" in [l["ctrc"] for l in _cp.selecionar(_base, hoje=_HOJE, dias=60)[0]], True)

# O zero a esquerda e a diferenca de caixa sao a mesma armadilha do cadastro:
# sem tratar, o mesmo canhoto e pedido de novo toda semana.
checar("zero a esquerda nao cria documento novo",
       _cp.chave("BRASPRESS", "01234"), _cp.chave("BRASPRESS", "1234"))
checar("a planilha repetida nao duplica a cobranca", len(_rep), 1)
checar("mas o mesmo CTe de outra transportadora e outro documento",
       _cp.chave("ACCERT", "1234") != _cp.chave("BRASPRESS", "1234"), True)

_grupos = _cp.agrupar(_sel)
checar("grafia diferente nao vira segundo e-mail", sorted(_grupos), ["ACCERT", "BRASPRESS"])
checar("e os documentos ficam todos no mesmo grupo", len(_grupos["BRASPRESS"]), 2)
checar("o resumo conta documento, nao linha",
       _cp.resumir(_grupos)["documentos"], 3)

# Cobrado uma vez, nao volta - e e o banco que guarda, para valer entre maquinas.
_marcados = _cp.registros_para_marcar("BRASPRESS", _grupos["BRASPRESS"])
checar("o registro guarda um por documento", len(_marcados), 2)
_sel2, _ = _cp.selecionar(_base, hoje=_HOJE, dias=15,
                          ja_cobrados=_cp.chaves_cobradas(_marcados))
checar("o que ja foi pedido nao volta",
       sorted({l["transportadora"] for l in _sel2}), ["ACCERT"])
checar("e quem nao foi cobrado continua na lista", len(_sel2), 1)

# Uma cobranca pode juntar entregas de mais de uma unidade.
_multi = [_linha("RODONAVES", "1", 1), _linha("RODONAVES", "2", 2, unidade="PA - Para")]
checar("as unidades do grupo aparecem na ordem em que surgem",
       _cp.unidades_do_grupo(_multi), ["SP - Sao Paulo", "PA - Para"])
checar("datetime da planilha vira data",
       _cp.selecionar([{"transportadora": "T", "ctrc": "5", "classe": "no_prazo",
                        "entrega": _dt(2026, 12, 9, 14, 30)}],
                      hoje=_HOJE, dias=15)[0][0]["entrega"], _date(2026, 12, 9))

print("comprovante de entrega no aplicativo")
_tela = corpo_metodo("show_comprovantes")
checar("a tela reaproveita a planilha de Entregas do Dia",
       "self.df_comprovantes = self.df_entregas" in _tela, True)
checar("a data de entrega sai da deteccao de colunas, nao de um palpite",
       'cols.get("entrega")' in corpo_metodo("_linhas_comprovantes"), True)

# Marcar antes do envio esconderia a cobranca para sempre se o Outlook falhasse.
_envio = corpo_metodo("_enviar_comprovante") + corpo_metodo("_enviar_lote_comprovante")
checar("o documento so e marcado depois do envio",
       _envio.index("mail.Send()") < _envio.index("self._marcar_comprovantes"), True)
checar("e o disparo entra na contabilizacao",
       "contab.TIPO_COMPROVANTE" in _envio, True)
checar("a copia evita quem ja esta no para", "evitar=email_to" in _envio, True)
checar("transportadora sem e-mail e avisada, nao silenciada",
       "sem e-mail cadastrado" in _envio.lower(), True)

# O bug: a mesma transportadora entregando por duas unidades tinha o contato
# resolvido so pela PRIMEIRA unidade do grupo. A equipe da outra filial, mesmo
# cadastrada, nao recebia nada - e os CT-e dela eram marcados como cobrados.
checar("o destinatario sai de todas as unidades, nao so da primeira",
       "dividir_por_destino" in _envio, True)
checar("e a unidade sem contato nao e marcada como cobrada",
       _envio.index('if not lote["destino"]:') < _envio.index("_enviar_lote_comprovante"),
       True)

# O que vem da planilha e escapado: um nome com & quebraria a tabela.
_html = corpo_metodo("gerar_html_comprovante")
checar("o que vem da planilha e escapado no e-mail",
       _html.count("html.escape("), 3)
checar("e o e-mail usa a casca unica da casa",
       "self.montar_email_transportadora(" in _html, True)
checar("com a area propria no rodape", "AREA_COMPROVANTE" in _html, True)

# Antes de disparar, o historico compartilhado tem de estar quente.
for _acao in ("acao_disparar_comprovantes", "acao_disparar_individual_comprovante"):
    checar(f"{_acao} vai ao banco antes de enviar",
           "self.sincronizar_contatos_e_historico()" in corpo_metodo(_acao), True)

checar("o tipo novo tem rotulo, rotulo curto e cor",
       all(contab.TIPO_COMPROVANTE in d for d in
           (contab.ROTULO_TIPO, contab.ROTULO_CURTO, contab.COR_TIPO)), True)
checar("e entra na lista de tipos da contabilizacao",
       contab.TIPO_COMPROVANTE in contab.TIPOS, True)


print("comprovante: escolher os dias e a parametrizacao do SSW")
# O time fecha o relatorio de entregas do dia e, no dia seguinte, cobra o
# canhoto daquelas entregas - nao da semana toda.
_dias = _cp.dias_disponiveis(_base, hoje=_HOJE, dias=15)
checar("os dias vem do mais recente para o mais antigo",
       [d for d, _q in _dias], sorted([d for d, _q in _dias], reverse=True))
# O dia d-2 tem duas linhas na planilha, mas uma e a duplicata "01234":
# o que se conta e documento, nao linha.
checar("com a contagem de documentos, nao de linhas",
       dict(_dias)[_HOJE - _td(days=2)], 1)
checar("um dia inteiro ja cobrado some da lista",
       (_HOJE - _td(days=2)) in dict(_cp.dias_disponiveis(
           _base, hoje=_HOJE, dias=15,
           ja_cobrados=_cp.chaves_cobradas(_marcados))), False)

_so_um_dia = {_HOJE - _td(days=9)}
checar("marcar um dia so cobra aquele dia",
       sorted({l["transportadora"] for l in
               _cp.selecionar(_base, hoje=_HOJE, dias=15, datas=_so_um_dia)[0]}),
       ["ACCERT"])
checar("nenhum dia marcado nao cobra nada",
       _cp.selecionar(_base, hoje=_HOJE, dias=15, datas=set())[0], [])
checar("e sem recorte de dia a janela inteira vale",
       len(_cp.selecionar(_base, hoje=_HOJE, dias=15, datas=None)[0]), 3)

# O repositorio e publico: um token de integracao no codigo permitiria lancar
# ocorrencia de entrega falsa no TMS. So os NOMES das chaves moram no fonte.
checar("o fonte guarda so o nome das chaves do SSW",
       [c for c in ("ssw_url", "ssw_token", "ssw_cnpj") if c in _fonte_app],
       ["ssw_url", "ssw_token", "ssw_cnpj"])
import re as _re2
def _tokens_de_verdade(texto):
    """Acha algo com cara de token, ignorando o exemplo do campo.

    O texto de exemplo mostra o FORMATO (so zeros e tracos) e ajuda quem
    preenche; um token real tem digitos variados.
    """
    achados = _re2.findall(r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}",
                           texto, _re2.IGNORECASE)
    return [t for t in achados if len(set(t.replace("-", ""))) > 2]

checar("e nenhum token de verdade ficou no fonte",
       _tokens_de_verdade(_fonte_app), [])
_ssw_fonte = _fonte_app[_fonte_app.index("SSW_URL = "):_fonte_app.index("CHAVES_SSW")]
checar("nem endereco de integracao fixo no fonte",
       _re2.findall(r"https?://[^\"\'\s]+", _ssw_fonte), [])
for _arquivo in ("comprovantes.py", "supabase_sync.py", "supabase_schema.sql",
                 "README.md"):
    _txt = open(_arquivo, encoding="utf-8").read()
    checar(f"{_arquivo} tambem esta limpo", _tokens_de_verdade(_txt), [])

# O bloco do SSW so entra com os TRES campos preenchidos: meio preenchido
# mandaria a transportadora configurar errado.
_ssw = corpo_metodo("parametros_ssw")
checar("a parametrizacao so vale com os tres campos", "all(valores)" in _ssw, True)
_bloco = corpo_metodo("_bloco_ssw_email")
checar("sem parametrizacao o e-mail sai sem o bloco", 'return ""' in _bloco, True)
checar("e os valores sao escapados", _bloco.count("html.escape"), 1)

# Token e CNPJ viravam link de telefone no Outlook e no iOS.
_casca = corpo_metodo("montar_email_transportadora")
checar("o e-mail desliga o achismo de telefone",
       'name="format-detection"' in _casca, True)

# A parametrizacao vive no banco para valer em todas as maquinas.
_salvar_ssw = corpo_metodo("salvar_ssw")
# Desde 29/12/2026 a gravacao passa por _enviar_config_app, que manda ao
# banco E enfileira se falhar - antes a falha era engolida e a
# sincronizacao seguinte desfazia o cadastro.
checar("salvar manda para o banco",
       "_enviar_config_app" in _salvar_ssw, True)
checar("e avisa quando so deu para salvar aqui",
       "Salvo só aqui" in _salvar_ssw, True)


print("comprovante: quem usa SSW")
# O time do SSW nao tem o que tratar com quem nao usa SSW, e instrucao de um
# sistema que a transportadora nao tem e so ruido no e-mail.
_marca = corpo_metodo("marcar_sistema") + corpo_metodo("_gravar_config")
checar("a marca e por transportadora, pelo nome normalizado",
       "chave_ssw_transportadora(transportadora)" in _marca, True)
checar("e vai para o banco, nao fica so na maquina",
       "_enviar_config_app" in _marca, True)
_chave = corpo_metodo("chave_ssw_transportadora")
checar("grafia diferente da a mesma marca",
       "normalizar_nome" in _chave, True)

_bloco2 = corpo_metodo("_bloco_ssw_email")
checar("o bloco so sai para quem usa SSW ou sistema proprio",
       "sistema not in (SISTEMA_SSW, SISTEMA_PROPRIO)" in _bloco2, True)


print("comprovante: o codigo de ocorrencia que liga no TMS")
# A parametrizacao sozinha nao basta. O comprovante so chega ao TMS se a
# transportadora lancar a ocorrencia com o codigo combinado; sob outro codigo
# o arquivo fica parado no SSW dela e a cobranca continua saindo, com os dois
# lados achando que cumpriram o combinado.
#
# Em vez de procurar o texto no fonte, aqui o metodo e RODADO: so o
# _bloco_ssw_email e compilado, com um objeto minimo no lugar do app - que
# nao pode ser importado (puxa tkinter, matplotlib e o Outlook).
import html as _html

_arv_app = ast.parse(_fonte_app)
_def_bloco = [n for n in ast.walk(_arv_app)
              if isinstance(n, ast.FunctionDef) and n.name == "_bloco_ssw_email"][0]
_ns = {"html": _html,
       "OCOREN_COMPROVANTE": "61",
       "OCOREN_COMPROVANTE_DESCRICAO": "Comprovante Digital Anexado",
       "SISTEMA_SSW": "ssw", "SISTEMA_PROPRIO": "proprio"}
exec(compile(ast.Module(body=[_def_bloco], type_ignores=[]),
             "<bloco_ssw>", "exec"), _ns)


class _AppFalso:
    """So o que o metodo realmente usa."""
    def __init__(self, marcada=True, parametros=("u", "t", "c"), sistema="ssw"):
        self._sistema = sistema if marcada else ""
        self._parametros = parametros

    def sistema_da_transportadora(self, _transportadora):
        return self._sistema

    def parametros_ssw(self):
        return self._parametros

    _bloco_ssw_email = _ns["_bloco_ssw_email"]


_com_ssw = _AppFalso().\
    _bloco_ssw_email("ALFA CARGAS")
checar("o e-mail de parametrizacao traz o codigo da ocorrencia",
       "61" in _com_ssw, True)
checar("com o nome da ocorrencia por extenso",
       "Comprovante Digital Anexado" in _com_ssw, True)
checar("em destaque, e nao solto no meio do texto",
       'class="destaque"' in _com_ssw, True)
checar("e o destaque tem estilo de verdade no molde do e-mail",
       ".destaque{" in _fonte_app, True)

# Quem nao usa SSW nao recebe instrucao de um sistema que nao tem.
checar("sem a marca de SSW, nenhuma instrucao sai",
       _AppFalso(marcada=False)._bloco_ssw_email("BETA"), "")
# Parametrizacao incompleta mandaria configurar errado.
checar("sem parametrizacao completa, tambem nao",
       _AppFalso(parametros=None)._bloco_ssw_email("BETA"), "")

# O codigo esta na constante, nao digitado dentro do HTML: o dia em que a
# transportadora mudar de codigo, muda-se um lugar so.
_ns2 = dict(_ns)
_ns2["OCOREN_COMPROVANTE"] = "99"
_ns2["OCOREN_COMPROVANTE_DESCRICAO"] = "Outro Nome"
exec(compile(ast.Module(body=[_def_bloco], type_ignores=[]),
             "<bloco_ssw>", "exec"), _ns2)


class _AppFalso2(_AppFalso):
    _bloco_ssw_email = _ns2["_bloco_ssw_email"]


_outro = _AppFalso2()._bloco_ssw_email("ALFA CARGAS")
checar("trocar a constante troca o e-mail",
       "99" in _outro and "Outro Nome" in _outro, True)
checar("e nao sobra nenhum vestigio do codigo antigo",
       "Comprovante Digital Anexado" in _outro, False)

_env = corpo_metodo("_enviar_comprovante") + corpo_metodo("_enviar_lote_comprovante")
checar("o time do SSW entra so nas marcadas",
       "if self.usa_ssw(transportadora)" in _env, True)
checar("e entra em copia, nao como destinatario",
       "copia_final, 2" in _env, True)
checar("sem brigar com quem ja esta no para", "evitar=email_to" in _env, True)
checar("o time do SSW e opcional por conta propria",
       "SSW_TIME" in _fonte_app and "SSW_TIME" not in
       _fonte_app[_fonte_app.index("CHAVES_SSW = ("):_fonte_app.index("# E-mail do time do SSW")],
       True)

# A tabela ganhou um controle numa coluna sem virar um segundo montador.
_lt = corpo_metodo("linha_tabela")
checar("a tabela aceita um widget numa coluna", "widgets" in _lt, True)
checar("e as outras colunas seguem texto simples", "tk.Label(linha" in _lt, True)


print("cobranca de atraso: a copia sai do cadastro, nao da tela")
# Relatado em 18/12/2026: "nao esta disparando para novos integrantes e
# emails das filiais, mesmo sincronizando novamente o banco". Os dados
# chegavam - banco e instalacao estavam identicos -, mas a cobranca de atraso
# era a UNICA que montava a copia a partir do texto da caixa da tela. A caixa
# e preenchida quando a tela monta; quem fosse cadastrado depois ficava de
# fora, e nada na tela denunciava. O preventivo e o comprovante sempre leram
# o cadastro na hora do envio.
_defs = {n.name: n for n in ast.walk(ast.parse(_fonte_app))
         if isinstance(n, ast.FunctionDef)}
_usados = ("copia_da_cobranca", "unir_emails", "emails_do_time",
           "sigla_filial", "tratar_emails", "_mostrar_time_da_filial")
_ns_cc = {}
exec(compile(ast.Module(body=[_defs[n] for n in _usados], type_ignores=[]),
             "<copia>", "exec"), _ns_cc)


class _CaixaFalsa:
    """O campo de e-mails da tela.

    `vivo` simula o widget ja destruido: trocar de tela destroi os campos do
    Painel, mas o atributo do app continua apontando para o objeto morto.
    """
    def __init__(self, texto="", vivo=True):
        self._texto = texto
        self._vivo = vivo

    def winfo_exists(self):
        return self._vivo

    def get(self):
        if not self._vivo:
            raise RuntimeError("widget destruido")
        return self._texto

    def delete(self, *_a):
        self._texto = ""

    def insert(self, _pos, texto):
        self._texto = texto


class _AppCopia:
    def __init__(self, time_da_filial, digitado=""):
        self.filial_atual = "SP - Sao Paulo"
        self.config_times = {"SP": time_da_filial}
        self.entry_cc = _CaixaFalsa(digitado)

    for _n in _usados:
        locals()[_n] = _ns_cc[_n]
    unir_emails = staticmethod(_ns_cc["unir_emails"])
    del _n


# O caso do relato: a caixa guarda a lista de quando a tela montou; o cadastro
# ja tem o integrante novo.
_app = _AppCopia("a@fotus.invalido;b@fotus.invalido;nova@fotus.invalido",
                 digitado="a@fotus.invalido;b@fotus.invalido")
_copia = _app.copia_da_cobranca()
checar("integrante cadastrado depois entra na copia",
       "nova@fotus.invalido" in _copia, True)
checar("e os que ja estavam continuam", 
       all(e in _copia for e in ("a@fotus.invalido", "b@fotus.invalido")), True)
checar("sem ninguem repetido", len(_copia.split(";")), 3)

# O que a pessoa digita a mais continua valendo.
_app2 = _AppCopia("a@fotus.invalido", digitado="extra@fotus.invalido")
checar("o endereco digitado na hora e somado",
       sorted(_app2.copia_da_cobranca().split(";")),
       ["a@fotus.invalido", "extra@fotus.invalido"])

# Mesmo endereco escrito em caixas diferentes e a mesma pessoa.
_app3 = _AppCopia("Pessoa@Fotus.Invalido", digitado="pessoa@fotus.invalido")
checar("caixa diferente nao vira destinatario duplicado",
       len(_app3.copia_da_cobranca().split(";")), 1)

# Filial sem time cadastrado nao pode estourar nem inventar endereco.
_app4 = _AppCopia("", digitado="")
checar("filial sem time cadastrado devolve vazio", _app4.copia_da_cobranca(), "")

# unir_emails: a ordem de entrada e preservada, o separator vira ";"
checar("junta listas com virgula e quebra de linha",
       _ns_cc["unir_emails"]("a@x.in, b@x.in", "c@x.in\nd@x.in"),
       "a@x.in;b@x.in;c@x.in;d@x.in")
checar("e nao deixa campo vazio virar endereco",
       _ns_cc["unir_emails"]("", None, "  ;  "), "")

# O menu de filial nao fazia nada: nem mudava a copia, nem o disparo.
_app5 = _AppCopia("a@fotus.invalido")
_app5.config_times["GO"] = "go1@fotus.invalido;go2@fotus.invalido"
_app5._mostrar_time_da_filial("GO")
checar("escolher outra filial traz o time dela para o campo",
       _app5.entry_cc.get(), "go1@fotus.invalido;go2@fotus.invalido")

# A fonte da copia, nos dois disparos de atraso. Aceita com e sem argumento:
# desde a carga multi-unidade o disparo em lote passa a SIGLA da unidade da
# fatia, porque o time em copia e o da unidade que despachou. O que a
# checagem protege continua sendo o mesmo - a copia sai do cadastro, lido na
# hora do envio, e nao do que esta digitado na caixa.
for _nome in ("acao_disparar", "acao_disparar_individual"):
    _corpo = ast.get_source_segment(_fonte_app, _defs[_nome])
    checar(f"{_nome}: a copia vem do cadastro",
           "copia_da_cobranca(" in _corpo, True)
    checar(f"{_nome}: e nao do texto da caixa",
           "entry_cc.get()" in _corpo, False)

# Sem rastro nao ha como responder "para quem foi?" - foi essa pergunta que
# abriu o diagnostico, e so o comprovante sabia responder.
for _nome in ("acao_disparar", "acao_disparar_individual",
              "acao_disparar_preventivo_geral", "acao_disparar_preventivo_individual",
              "acao_disparar_xml", "acao_disparar_individual_xml"):
    _corpo = ast.get_source_segment(_fonte_app, _defs[_nome])
    checar(f"{_nome}: registra para quem o e-mail foi",
           "_texto_destinatarios(" in _corpo, True)


print("disparo em lote: escolher quem vai ser cobrado")
# Pedido de 18/12/2026: selecao manual de qual transportador cobrar. Uma
# janela so para as tres telas, em vez de tres listas na interface - e ela
# substitui a confirmacao, que no atraso em lote nao existia: o clique
# disparava para todo mundo na hora.
_pares = _ns_cc.get("_pares_para_escolha")
if _pares is None:
    _defs_esc = {n.name: n for n in ast.walk(ast.parse(_fonte_app))
                 if isinstance(n, ast.FunctionDef)}
    _ns_esc = {}
    exec(compile(ast.Module(body=[_defs_esc["_pares_para_escolha"]],
                            type_ignores=[]), "<escolha>", "exec"), _ns_esc)
    _pares = _ns_esc["_pares_para_escolha"]

_df_esc = _pd.DataFrame({"Transportadora": ["zeta", "ALFA", "ALFA", "beta", "ALFA"],
                         "NF": [1, 2, 3, 4, 5]})
checar("conta as notas de cada transportadora",
       dict(_pares(_df_esc, "Transportadora")),
       {"ALFA": 3, "beta": 1, "zeta": 1})
checar("em ordem alfabetica, nao na ordem da planilha",
       [n for n, _q in _pares(_df_esc, "Transportadora")],
       ["ALFA", "beta", "zeta"])
checar("planilha vazia nao oferece ninguem",
       _pares(_pd.DataFrame({"Transportadora": []}), "Transportadora"), [])
checar("coluna que nao existe tambem nao estoura",
       _pares(_df_esc, "Transportador"), [])
checar("nem planilha nenhuma", _pares(None, "Transportadora"), [])

# Cancelar nao pode enviar nada, e os tres tem de usar a lista escolhida.
for _nome in ("acao_disparar", "acao_disparar_preventivo_geral", "acao_disparar_xml"):
    _corpo = corpo_metodo(_nome)
    checar(f"{_nome}: pergunta quem vai ser cobrado",
           "escolher_transportadoras(" in _corpo, True)
    checar(f"{_nome}: e envia so para quem foi escolhido",
           "for t in escolhidas:" in _corpo, True)
    _parar = _corpo.find("if not escolhidas:")
    _enviar = _corpo.find("mail.Send()")
    checar(f"{_nome}: cancelar para antes de qualquer envio",
           _parar >= 0 and _enviar >= 0 and _parar < _enviar, True)

_esc = corpo_metodo("escolher_transportadoras")
checar("cancelar devolve None, nao lista vazia", 'if not escolha["ok"]' in _esc, True)
checar("a marcacao inicial e parametro, nao fixa",
       "ctk.BooleanVar(value=marcadas)" in _esc, True)
checar("e o padrao continua sendo marcar todas", "marcadas=True" in _esc, True)
checar("a janela mostra quem esta sem e-mail cadastrado",
       "sem e-mail" in _esc, True)
checar("e nao deixa disparar sem ninguem marcado",
       'state="normal" if escolhidas else "disabled"' in _esc, True)
checar("a janela prende o foco ate ser respondida",
       "grab_set()" in _esc and "wait_window()" in _esc, True)


print("comprovante: um sistema por transportadora")
# SSW, ROUTECH e sistema proprio sao alternativas: eram duas caixas
# independentes, e dava para marcar as duas - combinacao que nunca quis dizer
# nada. Viraram uma coluna so. As 34 transportadoras ja marcadas nao podem
# precisar ser remarcadas, e uma maquina que ainda nao atualizou le apenas as
# chaves antigas.
import html as _html2

_arv_sis = ast.parse(_fonte_app)
_quero = {"PREFIXO_SISTEMA_TRANSP", "PREFIXO_SSW_TRANSP", "PREFIXO_ROUTECH_TRANSP",
          "SISTEMA_NENHUM", "SISTEMA_SSW", "SISTEMA_ROUTECH", "SISTEMA_PROPRIO",
          "SISTEMAS", "ROTULO_SISTEMA", "VALOR_SISTEMA", "CHAVES_SSW",
          "SSW_URL", "SSW_TOKEN", "SSW_CNPJ",
          "OCOREN_COMPROVANTE", "OCOREN_COMPROVANTE_DESCRICAO"}
_corpo_ns = []
for _n in _arv_sis.body:
    if isinstance(_n, ast.Assign) and any(
            isinstance(a, ast.Name) and a.id in _quero for a in _n.targets):
        _corpo_ns.append(_n)
    elif isinstance(_n, ast.FunctionDef) and _n.name.startswith("chave_"):
        _corpo_ns.append(_n)

_defs_sis = {n.name: n for n in ast.walk(_arv_sis) if isinstance(n, ast.FunctionDef)}
_metodos_sis = ("sistema_da_transportadora", "_marca_ligada", "usa_ssw",
                "usa_routech", "usa_sistema_proprio", "marcar_sistema",
                "_gravar_config", "transportadoras_com_sistema",
                "_bloco_ssw_email", "parametros_ssw",
                # A gravacao de parametro passou a usar a fila de pendencias:
                # sem ela, uma falha de rede some com o endereco na
                # sincronizacao seguinte. Os metodos da fila entram aqui para
                # o harness exercitar o caminho de verdade.
                "_enviar_config_app", "_registrar_pendencia_contato",
                "_baixar_pendencia_contato")
# O caminho do JSON local nao importa aqui: salvar_json e inerte no harness.
_ns_sis = {"imp_transp": imp, "html": _html2, "ARQUIVO_CONFIG_APP": "<local>",
           "ARQUIVO_PENDENCIAS": "<pendencias>"}
exec(compile(ast.Module(body=_corpo_ns + [_defs_sis[m] for m in _metodos_sis],
                        type_ignores=[]), "<sistema>", "exec"), _ns_sis)


class _AppSistema:
    """App minimo: so o cadastro e os registros do que foi gravado."""
    def __init__(self, config_app=None):
        self.config_app = dict(config_app or {})
        self.gravou_no_banco = []
        self.avisos = []
        self.pendencias_contatos = {"global": {}, "unidade": {},
                                    "times": {}, "config_app": {}}

    # o que os metodos chamam de volta
    def salvar_json(self, *_a):
        pass

    def log(self, msg):
        self.avisos.append(msg)

    def _status_ssw(self):
        pass

    def after_idle(self, *_a):
        pass

    def atualizar_previa_comprovantes(self):
        pass

    class _Sup:
        def is_configured(self):
            return True

    supabase = _Sup()

    for _n in _metodos_sis:
        locals()[_n] = _ns_sis[_n]
    del _n


def _com_banco(app):
    """Faz salvar_config_app registrar o que foi gravado."""
    app.supabase.salvar_config_app = lambda c, v: (
        app.gravou_no_banco.append((c, v)) or True)
    return app


_ch_ssw = _ns_sis["chave_ssw_transportadora"]
_ch_rt = _ns_sis["chave_routech_transportadora"]
_ch_sis = _ns_sis["chave_sistema_transportadora"]

# Quem ja estava marcado continua valendo, sem remarcar nada.
_antigo = _AppSistema({_ch_ssw("BRASPRESS"): "1", _ch_rt("ALMAKS"): "1"})
checar("marca antiga de SSW continua lida", _antigo.usa_ssw("BRASPRESS"), True)
checar("marca antiga de ROUTECH continua lida", _antigo.usa_routech("ALMAKS"), True)
checar("e grafia diferente da a mesma marca", _antigo.usa_ssw("Braspress "), True)
checar("quem nao foi marcado nao usa sistema nenhum",
       _antigo.sistema_da_transportadora("OUTRA"), "")

# A coluna nova manda sobre a marca antiga.
_misto = _AppSistema({_ch_ssw("ALFA"): "1", _ch_sis("ALFA"): "routech"})
checar("a coluna nova vence a marca antiga", _misto.usa_routech("ALFA"), True)
checar("e a antiga deixa de valer", _misto.usa_ssw("ALFA"), False)

# Sistema proprio: cobra, com instrucao, mas sem o time do SSW em copia.
_prop = _AppSistema({_ch_sis("BETA"): "proprio"})
checar("sistema proprio e reconhecido", _prop.usa_sistema_proprio("BETA"), True)
checar("e nao conta como SSW", _prop.usa_ssw("BETA"), False)
checar("nem como ROUTECH", _prop.usa_routech("BETA"), False)

# Gravar escreve a chave nova E as antigas em espelho.
_grav = _com_banco(_AppSistema())
_grav.marcar_sistema("GAMA", "ssw")
_chaves = dict(_grav.gravou_no_banco)
checar("gravar escreve a coluna nova", _chaves.get(_ch_sis("GAMA")), "ssw")
checar("e espelha a marca antiga de SSW", _chaves.get(_ch_ssw("GAMA")), "1")
checar("desligando a de ROUTECH", _chaves.get(_ch_rt("GAMA")), "")

# Trocar de sistema nao pode deixar a marca anterior para tras.
_troca = _com_banco(_AppSistema({_ch_ssw("DELTA"): "1"}))
_troca.marcar_sistema("DELTA", "routech")
_c2 = dict(_troca.gravou_no_banco)
checar("trocar para ROUTECH apaga a marca antiga de SSW", _c2.get(_ch_ssw("DELTA")), "")
checar("e liga a de ROUTECH", _c2.get(_ch_rt("DELTA")), "1")
checar("a transportadora passa a usar ROUTECH", _troca.usa_routech("DELTA"), True)

# Sistema proprio nao tem equivalente antigo: as duas marcas ficam desligadas.
_pr2 = _com_banco(_AppSistema({_ch_ssw("EPSILON"): "1"}))
_pr2.marcar_sistema("EPSILON", "proprio")
_c3 = dict(_pr2.gravou_no_banco)
checar("proprio desliga as duas marcas antigas",
       (_c3.get(_ch_ssw("EPSILON")), _c3.get(_ch_rt("EPSILON"))), ("", ""))

# Contagem por sistema, no meio da transicao.
_conta = _AppSistema({_ch_ssw("UM"): "1", _ch_ssw("DOIS"): "1",
                      _ch_sis("TRES"): "ssw", _ch_sis("DOIS"): "proprio",
                      _ch_rt("QUATRO"): "1"})
checar("conta os dois formatos sem duplicar",
       _conta.transportadoras_com_sistema("ssw"), ["TRES", "UM"])
checar("e quem trocou de sistema sai da conta",
       "DOIS" in _conta.transportadoras_com_sistema("ssw"), False)
checar("ROUTECH tambem e contado", _conta.transportadoras_com_sistema("routech"),
       ["QUATRO"])
checar("e o proprio tambem", _conta.transportadoras_com_sistema("proprio"), ["DOIS"])

# O e-mail muda de texto conforme o sistema.
_PARAMS = {_ns_sis["SSW_URL"]: "https://exemplo.invalido/x",
           _ns_sis["SSW_TOKEN"]: "00000000-1111-2222-3333-444444444444",
           _ns_sis["SSW_CNPJ"]: "00000000000191"}

_e_ssw = _AppSistema({**_PARAMS, _ch_sis("ALFA"): "ssw"})._bloco_ssw_email("ALFA")
_e_pro = _AppSistema({**_PARAMS, _ch_sis("BETA"): "proprio"})._bloco_ssw_email("BETA")
_e_rt = _AppSistema({**_PARAMS, _ch_sis("GAMA"): "routech"})._bloco_ssw_email("GAMA")
_e_nada = _AppSistema(_PARAMS)._bloco_ssw_email("DELTA")

checar("quem usa SSW recebe o texto do SSW", "sistema <b>SSW</b>" in _e_ssw, True)
checar("quem usa sistema proprio recebe o texto da TI interna",
       "time de TI interno" in _e_pro, True)
checar("e nao ouve falar de SSW", "SSW" in _e_pro, False)
checar("os dois levam os dados de integracao",
       all("TOKEN" in e for e in (_e_ssw, _e_pro)), True)
checar("e os dois destacam o codigo 61",
       all("Comprovante Digital Anexado" in e for e in (_e_ssw, _e_pro)), True)
checar("quem usa ROUTECH nao recebe instrucao", _e_rt, "")
checar("quem nao usa sistema nenhum tambem nao", _e_nada, "")

# O time do SSW em copia e so de quem usa SSW - a TI que parametriza o sistema
# proprio e da propria transportadora.
# Recorte por ast: fatiar texto ate o "proximo def" quebra assim que alguem
# reordena os metodos, e um teste que estoura esconde os seguintes.
_env2 = ast.get_source_segment(_fonte_app, _defs_sis["_enviar_lote_comprovante"])
checar("o time do SSW entra so para quem usa SSW",
       "if self.usa_ssw(transportadora)" in _env2, True)
checar("e nao para sistema proprio",
       "usa_sistema_proprio" in _env2, False)


print("comprovante: um e-mail por destinatario")
# O defeito relatado: "nao copia todos da unidade que importamos e que ja
# possui o contato salvo". A transportadora que entrega por duas filiais caia
# num grupo so, e o contato saia da PRIMEIRA unidade da lista - que depende da
# ordem das linhas da planilha. Dai parecer intermitente.
_ontem = _date.today() - _td(days=1)
_ls = [{"transportadora": "BRASPRESS", "ctrc": "1001", "entrega": _ontem,
        "classe": "Entregue", "unidade": "PA - Para"},
       {"transportadora": "BRASPRESS", "ctrc": "1002", "entrega": _ontem,
        "classe": "Entregue", "unidade": "SP - Sao Paulo"},
       {"transportadora": "BRASPRESS", "ctrc": "1003", "entrega": _ontem,
        "classe": "Entregue", "unidade": "SP - Sao Paulo"}]
_sel, _ = _cp.selecionar(_ls, dias=15)

_cad = {"PA - Para": "pa@exemplo.invalido", "SP - Sao Paulo": "sp@exemplo.invalido"}
_lotes = _cp.dividir_por_destino(_sel, lambda u: _cad.get(u, ""))
checar("equipe propria por unidade rende um e-mail para cada", len(_lotes), 2)
checar("e cada uma recebe so os CT-e da sua filial",
       sorted(len(l["linhas"]) for l in _lotes), [1, 2])
checar("nenhum documento se perde no caminho",
       sum(len(l["linhas"]) for l in _lotes), 3)

# Cadastro global: um contato para todas. Dividir aqui mandaria tres e-mails
# para o mesmo endereco - pior do que o defeito que estamos corrigindo.
_um = _cp.dividir_por_destino(_sel, lambda u: "central@exemplo.invalido")
checar("contato unico continua sendo um e-mail so", len(_um), 1)
checar("com os documentos das duas unidades juntos", len(_um[0]["linhas"]), 3)
checar("e as duas unidades aparecem na lista", len(_um[0]["unidades"]), 2)

# Mesma equipe escrita noutra ordem ou noutra caixa e a mesma equipe.
_mesma = _cp.dividir_por_destino(
    _sel, lambda u: "a@x.invalido;b@x.invalido" if u.startswith("PA")
    else "B@X.invalido; a@x.invalido")
checar("ordem e caixa dos enderecos nao duplicam o e-mail", len(_mesma), 1)

# Unidade sem contato nao pode ser marcada como cobrada: era a perda silenciosa.
_falta = _cp.dividir_por_destino(
    _sel, lambda u: "" if u.startswith("SP") else "pa@exemplo.invalido")
_sem = [l for l in _falta if not l["destino"]]
checar("a unidade sem contato volta num lote a parte", len(_sem), 1)
checar("com os documentos que nao foram pedidos a ninguem",
       len(_sem[0]["linhas"]), 2)
checar("e o lote que tem destino vem primeiro", bool(_falta[0]["destino"]), True)

# Ninguem cadastrado: nada sai, e nada e marcado.
_nada = _cp.dividir_por_destino(_sel, lambda u: "")
checar("sem contato nenhum, nada tem destino",
       [l["destino"] for l in _nada], [""])


print("comprovante: quem usa ROUTECH")
# Quem anexa o canhoto no ROUTECH ja entregou o documento: cobrar por e-mail e
# pedir de novo o que a Fotus ja tem.
_rt = corpo_metodo("usa_routech")
checar("ROUTECH e alternativa ao SSW, nao marca separada",
       "SISTEMA_ROUTECH" in _rt, True)
checar("e a escolha vai para o banco",
       "_enviar_config_app" in corpo_metodo("_gravar_config"), True)
_chave_rt = corpo_metodo("chave_routech_transportadora")
checar("grafia diferente da a mesma marca", "normalizar_nome" in _chave_rt, True)
checar("as duas marcas nao se misturam na config_app",
       "routech_transp:" in _fonte_app and "ssw_transp:" in _fonte_app, True)

_grp = corpo_metodo("_grupos_comprovantes")
checar("quem usa ROUTECH fica de fora do disparo",
       "self.usa_routech(nome)" in _grp, True)
checar("mas da para cobrar assim mesmo pelo interruptor",
       "var_incluir_routech" in _grp, True)
checar("e a tela diz quem ficou de fora",
       "_ocultos_routech" in _grp and "_ocultos_routech" in _fonte_app[
           _fonte_app.index("def atualizar_previa_comprovantes"):], True)

# O interruptor comeca desligado: a rotina e nao cobrar de quem usa ROUTECH.
_tela_rt = _fonte_app[_fonte_app.index("var_incluir_routech = ctk.BooleanVar"):][:80]
checar("o interruptor comeca desligado", "value=False" in _tela_rt, True)

# A coluna Contato olhava so a primeira unidade e dizia "ok" com a outra
# filial sem e-mail cadastrado.
_sit = corpo_metodo("_situacao_contato")
checar("a previa confere o contato de todas as unidades",
       "dividir_por_destino" in _sit, True)

# Os tres campos preenchidos e o time em branco: as instrucoes saiam e o time
# do SSW nao ficava sabendo de nenhuma cobranca. Nada acusava isso na tela.
_st = corpo_metodo("_status_ssw")
checar("a tela acusa o time do SSW sem endereco",
       "transportadoras_com_sistema(SISTEMA_SSW)" in _st
       and "emails_time_ssw" in _st, True)
checar("so quando ha transportadora marcada", "if marcadas and not" in _st, True)
_mk = corpo_metodo("marcar_sistema")
checar("e o aviso aparece ao marcar a primeira", "_status_ssw()" in _mk, True)
checar("e a previa e refeita, para a marca valer na hora",
       "atualizar_previa_comprovantes" in _mk, True)


print("comprovante: saber que o e-mail saiu")
_fonte_sync = open("supabase_sync.py", encoding="utf-8").read()
_fonte_contab = open("contabilizacao.py", encoding="utf-8").read()
# Sem o time da unidade em copia, a unica prova de envio era o transportador
# responder - e silencio nao distingue "nao recebeu" de "nao respondeu".
_lote = corpo_metodo("_enviar_lote_comprovante")
checar("o time da unidade entra em copia, como nas demais cobrancas",
       "self.emails_do_time(self.sigla_filial(u)) for u in unidades" in _lote, True)
checar("o campo digitado continua valendo", "copias.append(email_cc)" in _lote, True)
checar("e ninguem aparece duas vezes", "evitar=email_to" in _lote, True)
checar("o log diz para onde o e-mail foi", "cópia:" in _lote, True)
checar("e o disparo fica registrado com os destinatarios",
       "destinatarios=self._texto_destinatarios" in _lote, True)

# O registro so vale se sobreviver ao banco antigo.
_gh = corpo_metodo_de(_fonte_sync, "_gravar_historico")
checar("o rastro tem eixo proprio no banco", "destinatarios_ok" in _gh, True)
checar("perder o rastro nao leva o tipo junto",
       _gh.count("historico_estendido = False"), 1)
checar("e queda de rede nunca repete o INSERT",
       _gh.count("if not self._coluna_ausente():"), 2)

# A Contabilizacao mostra o rastro; registro antigo diz isso, nao fica vazio.
_det = _fonte_app[_fonte_app.index("COLUNAS_DETALHE_ENVIOS = ("):]
_det = _det[:_det.index("LIMITE_RANKING_ENVIOS")]
checar("a Contabilizacao tem a coluna do envio", "Enviado para" in _det, True)
checar("e registro sem rastro nao parece nao enviado", "SEM_RASTRO" in _det, True)
_norm = corpo_metodo_de(_fonte_contab, "normalizar")
checar("o normalizador carrega o rastro", '"destinatarios"' in _norm, True)


print("disparo: envia direto, e so depois de confirmar")
# Os disparos individuais abriam o rascunho do Outlook e a pessoa conferia
# antes de clicar em Enviar. Agora saem sozinhos - e a janela que era a
# conferencia deixou de existir, entao a confirmacao passa a ser obrigatoria:
# sem ela um clique errado no menu manda cobranca e nao ha como voltar atras.
_arvore = ast.parse(_fonte_app)
_metodos = {n.name: n for n in ast.walk(_arvore) if isinstance(n, ast.FunctionDef)}

def _chamadas(no):
    """[(linha, texto)] de cada chamada dentro do metodo, em ordem."""
    saida = []
    for sub in ast.walk(no):
        if not isinstance(sub, ast.Call):
            continue
        alvo = sub.func
        nome = (alvo.attr if isinstance(alvo, ast.Attribute)
                else getattr(alvo, "id", ""))
        saida.append((sub.lineno, nome))
    return sorted(saida)

DISPAROS = ["acao_disparar", "acao_disparar_individual",
            "acao_disparar_preventivo_geral", "acao_disparar_preventivo_individual",
            "acao_disparar_xml", "acao_disparar_individual_xml",
            "_enviar_lote_comprovante"]

for _nome in DISPAROS:
    _no = _metodos.get(_nome)
    _chs = _chamadas(_no) if _no else []
    _nomes_ch = [c for _l, c in _chs]
    checar(f"{_nome}: nao abre rascunho", "Display" in _nomes_ch, False)
    checar(f"{_nome}: envia de fato", "Send" in _nomes_ch, True)

# A confirmacao e por disparo individual; o lote confirma no proprio botao, e
# o lote de comprovantes confirma em acao_disparar_comprovantes.
for _nome in ("acao_disparar_individual", "acao_disparar_preventivo_individual",
              "acao_disparar_individual_xml"):
    _chs = _chamadas(_metodos[_nome])
    _envios = [l for l, c in _chs if c == "Send"]
    _perguntas = [l for l, c in _chs if c == "askyesno"]
    checar(f"{_nome}: pergunta antes de enviar", bool(_perguntas), True)
    # Sem Send o metodo nao envia nada, e a checagem acima ja acusou o que
    # importa. Aqui so nao se pode estourar: um teste que quebra esconde as
    # falhas seguintes.
    checar(f"{_nome}: e a pergunta vem antes do envio",
           bool(_perguntas) and bool(_envios)
           and min(_perguntas) < min(_envios), True)

# A tela de XML carrega varias unidades de uma vez. Cada e-mail e de UMA
# unidade: contato, copia, assunto e registro saem dela, e nao da filial que
# estiver em foco no topo do app - nem da primeira fatia da planilha.
for _nome in ("acao_disparar_xml", "acao_disparar_individual_xml"):
    _corpo = ast.get_source_segment(_fonte_app, _metodos[_nome])
    checar(f"{_nome}: percorre as unidades carregadas",
           "fatias_xml()" in _corpo, True)
    checar(f"{_nome}: contabiliza pela unidade da linha",
           "filial=unidade" in _corpo and "filial=self.filial_xml" not in _corpo, True)
    checar(f"{_nome}: copia e a do time da unidade, lida do cadastro",
           "copia_da_cobranca_xml(self.sigla_filial(unidade))" in _corpo, True)
    checar(f"{_nome}: o campo da tela nao e a fonte da copia",
           "self.tratar_emails(self.entry_cc_xml.get())" in _corpo, False)
    checar(f"{_nome}: assunto diz a unidade", "({unidade})" in _corpo, True)
    checar(f"{_nome}: contato da transportadora e o da unidade",
           any(f"emails_da_transportadora({_a}, unidade)" in _corpo
               for _a in ("t", "target")), True)
    checar(f"{_nome}: o corpo do e-mail tambem leva a unidade",
           any(f"gerar_html_cobranca_xml({_a}, df_t" in _corpo
               or f"gerar_html_cobranca_xml({_a}, df_target, unidade)" in _corpo
               for _a in ("t", "target")), True)

# A copia do XML segue a mesma regra do atraso: o time vem do cadastro na hora
# do envio, e o campo da tela so acrescenta. Preenchido uma vez na importacao,
# o campo mostra o time de UMA unidade - a copia das outras sairia errada.
_copia_xml = ast.get_source_segment(_fonte_app, _metodos["copia_da_cobranca_xml"])
checar("a copia do xml le o time do cadastro",
       "self.emails_do_time(" in _copia_xml, True)
checar("a copia do xml ainda soma o que foi digitado",
       "entry_cc_xml" in _copia_xml, True)


print("as quatro telas que sairam")
# Pedido em 18/12/2026: Relatorio Gerencial, Analise de Filiais, Detalhes SLA e
# Auditoria sairam do app. Dois riscos a guardar aqui: a tela voltar por
# descuido num merge, e - o que de fato aconteceu durante o corte - sobrar uma
# chamada apontando para o que foi apagado.
_SUMIRAM = (
    # Relatorio Gerencial
    "show_dashboard", "show_dashboard_individual", "show_dashboard_comparativo",
    "toggle_dashboard_view", "criar_grafico_barras", "criar_placeholder_grafico",
    "aplicar_filtro", "limpar_filtro",
    # Analise de Filiais
    "show_comparativo", "acao_importar_lote_comparativo", "filiais_do_banco",
    "invalidar_filiais_do_banco",
    # Detalhes SLA
    "show_sla", "render_lista_sla", "upd_sla",
    # Auditoria
    "show_auditoria", "refresh_auditoria_table", "enviar_email_interno",
    "abrir_historico_divergencias", "gerar_html_auditoria", "processar_auditoria",
    "registrar_audit_hist",
    # so tinham botao nas duas primeiras telas
    "acao_exportar_excel", "acao_gerar_relatorio_mobile",
)
_restaram = [n for n in _SUMIRAM if n in _METODOS_APP]
checar("nenhum dos metodos das quatro telas voltou", _restaram, [])
# Callback tambem conta: "command=self.show_dashboard" nao e chamada, mas
# estoura do mesmo jeito no clique. A fronteira \b e obrigatoria:
# "self.aplicar_filtro" casa dentro de "self.aplicar_filtro_preventivo",
# que esta vivo na Gestao Preventiva.
import re as _re
_citados = [n for n in _SUMIRAM
            if _re.search(rf"self\.{n}\b", _fonte_app)]
checar("e ninguem mais cita esses metodos", _citados, [])
checar("o menu lateral nao tem mais as quatro",
       [r for r in ("Relat\u00f3rio Gerencial", "An\u00e1lise de Filiais",
                    "Detalhes SLA", "\U0001f50d   Auditoria")
        if r in _fonte_app], [])
checar("o arquivo de divergencias deixou de ser gravado",
       "ARQUIVO_AUDIT_HIST" in _fonte_app, False)
checar("e o banco nao baixa mais todas as filiais de uma vez",
       "carregar_todas_filiais" in _fonte_sync, False)

# Esta e a checagem que pega o erro de verdade: um self.X() que nao existe.
# Nenhum teste de comportamento pegaria - e o metodo orfao so estoura quando
# alguem clica. Herdados do tkinter (after, destroy, winfo_*) nao contam; se
# um dia o app usar um metodo so do CustomTkinter, acrescente-o a _DO_CTK.
import tkinter as _tk
_DO_CTK = {"_set_appearance_mode", "_set_scaling", "block_update_dimensions_event",
           "unblock_update_dimensions_event"}
_HERDADOS = set(dir(_tk.Tk)) | set(dir(object)) | _DO_CTK
_classe_app = [n for n in ast.parse(_fonte_app).body
               if isinstance(n, ast.ClassDef)][0]
_proprios = {n.name for n in _classe_app.body
             if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef))}
_atribuidos = {n.attr for n in ast.walk(_classe_app)
               if isinstance(n, ast.Attribute) and isinstance(n.ctx, ast.Store)
               and isinstance(n.value, ast.Name) and n.value.id == "self"}
_de_classe = {t.id for n in _classe_app.body if isinstance(n, ast.Assign)
              for t in n.targets if isinstance(t, ast.Name)}
_chamadas_mortas = sorted({
    n.func.attr for n in ast.walk(_classe_app)
    if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
    and isinstance(n.func.value, ast.Name) and n.func.value.id == "self"
    and n.func.attr not in _proprios and n.func.attr not in _HERDADOS
    and n.func.attr not in _atribuidos and n.func.attr not in _de_classe})
checar("nenhum self.X() aponta para metodo inexistente", _chamadas_mortas, [])

print("parametrizacao: a tela que cobra o ajuste de EDI")
import os as _os_par

_NS_APP = {}
for _no in ast.parse(_fonte_app).body:
    if (isinstance(_no, ast.Assign) and len(_no.targets) == 1
            and isinstance(_no.targets[0], ast.Name)):
        try:
            _NS_APP[_no.targets[0].id] = eval(
                compile(ast.Expression(_no.value), "<app>", "eval"), {}, _NS_APP)
        except Exception:
            pass          # o que depende de import nao e constante de texto
A_OCORRENCIAS = _NS_APP["OCORRENCIAS_PARAM"]
A_ANEXOS = _NS_APP["ANEXOS_PARAM"]

_param = corpo_metodo("acao_disparar_parametrizacao")
# Os tres disparos de cobranca abrem com todo mundo marcado; a parametrizacao
# abre com ninguem. A lista dela e o cadastro inteiro: disparar para 194
# transportadoras de uma vez seria quase sempre engano.
checar("a parametrizacao abre sem ninguem marcado",
       "marcadas=False" in _param, True)
for _acao in ("acao_disparar", "acao_disparar_preventivo_geral", "acao_disparar_xml"):
    checar(f"{_acao} continua abrindo com todas marcadas",
           "marcadas=" in corpo_metodo(_acao), False)
checar("cancelar para antes de qualquer envio",
       vem_antes(_param, "if not escolhidas", "_enviar_parametrizacao"), True)
checar("a lista sai do cadastro, nao de planilha",
       "grupos_transportadoras()" in corpo_metodo("_pares_parametrizacao"), True)

_html_par = corpo_metodo("gerar_html_parametrizacao")
_tab_par = corpo_metodo("_tabela_ocorrencias_param")
checar("o e-mail monta a tabela de codigos",
       "_tabela_ocorrencias_param" in _html_par, True)
checar("todos os codigos entram na tabela",
       "for codigo, nome, porque in OCORRENCIAS_PARAM" in _tab_par, True)
checar("e os da modalidade saem em negrito",
       "CODIGOS_DA_MODALIDADE" in _tab_par and "<b>" in _tab_par, True)
checar("o comprovante tem caixa de destaque propria",
       'class="destaque"' in _html_par and "OCOREN_COMPROVANTE" in _html_par, True)

# Os sete codigos que a operacao pediu, com o 61 no fim.
_cods = [c for c, _n, _p in A_OCORRENCIAS]
checar("os sete codigos estao na ordem da viagem",
       _cods, ["00", "96", "48", "98", "97", "01", "61"])
checar("e o comprovante e o ultimo", _cods[-1], "61")

# Dois digitos, sempre. No registro 342 do OCOREN o campo de ocorrencia tem
# duas posicoes fixas, e o TMS so reconhece a ocorrencia assim: "01" e entrega
# realizada, "1" nao e nada. A planilha de referencia lista os numeros sem o
# zero a esquerda, e foi dali que a primeira versao desta tabela saiu errada.
checar("todo codigo tem exatamente dois digitos",
       sorted({len(c) for c in _cods}), [_NS_APP["LARGURA_CODIGO_OCOREN"]])
checar("e todos sao so digitos", [c for c in _cods if not c.isdigit()], [])
checar("o destaque tambem usa dois digitos",
       [c for grupo in _NS_APP["CODIGOS_DA_MODALIDADE"].values()
        for c in grupo if len(c) != 2], [])
checar("o e-mail avisa que sao dois digitos",
       "sempre com dois dígitos" in _tab_par
       and "LARGURA_CODIGO_OCOREN" in _tab_par, True)
checar("e diz o que acontece com um digito so",
       "não é reconhecida pelo" in _tab_par, True)
# A planilha de codigos anexada lista "0", "1", "2" sem o zero a esquerda - e
# ela vai no mesmo e-mail. Sem essa ressalva, o anexo desmente o corpo e quem
# recebe segue o anexo.
checar("e explica a planilha anexa, que lista sem o zero",
       "sem o zero à esquerda" in _tab_par, True)

# O formato cobrado tem que ser o mesmo que esta nos anexos de exemplo: se o
# e-mail pedir "01" e o arquivo mostrar "1", quem recebe segue o arquivo.
import os as _os_cod
for _arq_ex in ("Exemplo arquivo Ocoren.TXT", "Exemplo arquivo Ocoren.1.TXT"):
    _cam = _os_cod.path.join("anexos_parametrizacao", _arq_ex)
    _ocorr = [l[28:30] for l in open(_cam, encoding="latin-1").read().splitlines()
              if l[:3] == "342"]
    checar(f"{_arq_ex}: ocorrencia com dois digitos no anexo",
           sorted({len(c) for c in _ocorr}) if _ocorr else [],
           [_NS_APP["LARGURA_CODIGO_OCOREN"]])
    checar(f"{_arq_ex}: e e um codigo que o e-mail explica",
           [c for c in _ocorr if c not in _cods], [])

# Destacar os sete e o mesmo que nao destacar nenhum: no geral o negrito vai
# nos quatro marcos que a operacao nomeou.
_DEST = _NS_APP["CODIGOS_DA_MODALIDADE"]
checar("o geral destaca os quatro marcos",
       sorted(_DEST[_NS_APP["PARAM_GERAL"]]), ["00", "01", "61", "98"])
checar("o de comprovante destaca so o 61",
       list(_DEST[_NS_APP["PARAM_COMPROVANTE"]]), ["61"])
checar("e o de baixa nao destaca o 61",
       "61" in _DEST[_NS_APP["PARAM_BAIXA"]], False)
checar("mas a tabela inteira sai nos tres",
       all(len(A_OCORRENCIAS) == 7 for _ in _DEST), True)

_sis_par = corpo_metodo("_bloco_sistema_param")
checar("ROUTECH nao recebe dados de parametrizacao",
       vem_antes(_sis_par, "SISTEMA_ROUTECH", "parametros_ssw"), True)
checar("sistema proprio chama a TI interna",
       "time de TI interno" in _sis_par, True)
checar("e quem nao foi classificado recebe os dois caminhos",
       "sistema for <b>pr\u00f3prio</b>" in _sis_par, True)

_cop_par = corpo_metodo("copia_da_parametrizacao")
checar("o time do SSW so entra em copia de quem usa SSW",
       "if self.usa_ssw(transportadora)" in _cop_par, True)
checar("e a copia da filial sai do cadastro",
       "emails_do_time" in _cop_par, True)

_env_par = corpo_metodo("_enviar_parametrizacao")
checar("o disparo entra na contabilizacao",
       "contab.TIPO_PARAMETRIZACAO" in _env_par, True)
checar("com rastro de para quem foi",
       "_texto_destinatarios" in _env_par, True)
checar("sem e-mail cadastrado nao envia",
       vem_antes(_env_par, "if not email_to", "mail.Send()"), True)
checar("o e-mail leva os anexos",
       "mail.Attachments.Add(caminho)" in _env_par, True)
checar("e avisa no log quando algum anexo falta",
       "faltando" in _env_par and "self.log" in _env_par, True)

# --- os anexos ---
_pasta_anexos = _os_par.path.join(_os_par.path.dirname(_os_par.path.abspath("app_logistica.py")),
                                  "anexos_parametrizacao")
_presentes = sorted(_os_par.listdir(_pasta_anexos)) if _os_par.path.isdir(_pasta_anexos) else []
checar("a pasta de anexos tem os sete arquivos", len(_presentes), 7)
for _nome_anexo in A_ANEXOS:
    checar(f"anexo presente: {_nome_anexo}",
           _os_par.path.exists(_os_par.path.join(_pasta_anexos, _nome_anexo)), True)

# Este e o teste que importa mais: o repositorio e publico e o ZIP da release
# tambem. Se alguem repuser o arquivo ORIGINAL por cima do sanitizado, o dado
# de uma transportadora - e uma fatura com valor, banco e conta - vai junto
# para qualquer um que baixe o pacote.
# Os termos vao partidos ao meio pelo mesmo motivo da varredura do fonte mais
# abaixo: esta lista e a guarda contra o vazamento, e escrita por extenso ela
# publicava no repositorio justamente a razao social e o CNPJ que existe para
# proteger. Partido, o teste funciona igual e o dado nao fica legivel no fonte.
_PROIBIDO = ("MV" + "G", "020820" + "08000684", "BRADE" + "SCO",
             "GOYT" + "ACA", "ITAPER" + "UNA", "TERESO" + "POLIS",
             "ARARU" + "AMA")
for _txt in ("Exemplo arquivo Ocoren.TXT", "Exemplo arquivo Ocoren.1.TXT",
             "Exemplo arquivo DOCCOB.TXT"):
    _caminho = _os_par.path.join(_pasta_anexos, _txt)
    if not _os_par.path.exists(_caminho):
        checar(f"{_txt}: existe", False, True)
        continue
    _conteudo = open(_caminho, encoding="latin-1").read()
    _achados = [p for p in _PROIBIDO if p.lower() in _conteudo.lower()]
    checar(f"{_txt}: sem dado real de terceiro", _achados, [])
    _linhas_txt = [l for l in _conteudo.splitlines() if l.strip()]
    _larguras = {len(l) for l in _linhas_txt}
    checar(f"{_txt}: layout de largura fixa preservado", len(_larguras), 1)

_meta = _os_par.path.join(_pasta_anexos, "Lista de Ocorr\u00eancias SSW.xlsx")
if _os_par.path.exists(_meta):
    import openpyxl as _xl
    _props = _xl.load_workbook(_meta).properties
    checar("a planilha nao leva nome de pessoa nos metadados",
           [v for v in (_props.creator, _props.lastModifiedBy)
            if v and "FOTUS" not in str(v)], [])


print()
print("teste de e-mails: o ensaio que nao toca a operacao")

_envio_teste = corpo_metodo("acao_enviar_teste")
_monta_teste = corpo_metodo("_html_teste")
_tela_teste = corpo_metodo("show_teste_emails")
checar("a tela de teste existe", bool(_envio_teste and _monta_teste and _tela_teste), True)

# O ensaio nao pode encostar na apuracao nem no cadastro: se registrasse,
# cada rodada de teste inflaria a Contabilizacao; se marcasse comprovante,
# a cobranca de verdade pularia o documento.
for _proibido in ("registrar_historico", "_marcar_comprovantes",
                  "sincronizar_contatos_e_historico", "salvar_json",
                  "salvar_config_app", "registrar_envio"):
    checar(f"o envio de teste nao chama {_proibido}",
           _proibido in _envio_teste, False)

# E o motivo de a tela existir: nenhum endereco de transportadora e lido.
for _proibido in ("emails_da_transportadora", "copia_da_parametrizacao",
                  "copia_da_cobranca", "emails_time_ssw"):
    checar(f"o envio de teste nao busca {_proibido}",
           _proibido in _envio_teste, False)
checar("o destinatario vem so do campo da tela",
       "_destinatarios_teste" in _envio_teste, True)
checar("o teste nao manda ninguem em copia",
       _envio_teste.count("_adicionar_destinatarios"), 1)

checar("o assunto do teste sai marcado",
       '[TESTE] ' in corpo_metodo("_assunto_teste"), True)

# A transportadora inventada e marcada no config_app so para decidir o texto.
# Sem o finally ela sobraria e iria para o banco na proxima gravacao.
# Olhar o que esta DENTRO do finally, e nao a palavra: mover a restauracao
# para fora dele deixaria o texto igual e a protecao desfeita.
_final_teste = "\n".join(
    ast.unparse(_s)
    for _t in ast.walk(_METODOS_APP["_html_teste"]) if isinstance(_t, ast.Try)
    for _s in _t.finalbody)
checar("a marca de sistema do teste e desfeita no finally",
       "config_app" in _final_teste, True)
checar("a filial tambem volta ao que era no finally",
       "self.filial_atual" in _final_teste and "self.filial_xml" in _final_teste,
       True)

_classe_app = next(_n for _n in ast.parse(_fonte_app).body
                   if isinstance(_n, ast.ClassDef) and _n.name == "AppLogistica")


def _const_da_classe(nome):
    """Constante declarada no corpo de AppLogistica, lida sem importar Tk."""
    for _n in _classe_app.body:
        if (isinstance(_n, ast.Assign) and isinstance(_n.targets[0], ast.Name)
                and _n.targets[0].id == nome):
            return ast.literal_eval(_n.value)
    return None


_modelos = [v for v, _r in _const_da_classe("MODELOS_TESTE")]
checar("os dez modelos estao na lista", len(_modelos), 10)
_bloco_desc = _fonte_app[_fonte_app.index("    DESCRICAO_TESTE = {"):]
_bloco_desc = _bloco_desc[:_bloco_desc.index("\n    def ")]
for _m in _modelos:
    checar(f"{_m}: tem descricao na tela", f'"{_m}"' in _bloco_desc, True)
    # O ramo pode ser pelo nome inteiro ou pelo prefixo da familia
    # ("param_", "fin_"): o que nao pode e um modelo na lista sem gerador.
    _familia = _m.split("_")[0] + "_"
    checar(f"{_m}: tem ramo no gerador",
           any(f'"{_chave}"' in _texto
               for _chave in (_m, _familia)
               for _texto in (_monta_teste, corpo_metodo("_dados_teste"))), True)

# A previa so grava um arquivo local - nao existe caminho dela para o Outlook.
_previa = corpo_metodo("acao_previa_teste")
checar("a previa nao dispara e-mail", "Dispatch" in _previa or "Send" in _previa, False)

# O gerador do XML nao pode mais depender do widget de uma tela so.
checar("o e-mail do EDI passa por um helper",
       _fonte_app.count("self.entry_email_edi.get()"), 0)
checar("o helper do EDI existe", bool(corpo_metodo("_email_edi")), True)

# Defeito achado pela propria tela de teste: a parametrizacao abria sem dizer
# com quem falava, diferente dos outros quatro modelos.
checar("a parametrizacao cumprimenta pelo nome",
       "Prezados(as), <b>{html.escape(str(transportadora))}</b>"
       in corpo_metodo("gerar_html_parametrizacao"), True)

checar("o menu leva a tela de teste",
       "self.show_teste_emails" in _fonte_app, True)


print()
print("cobranca financeira: o fechamento que cobra a fatura")
import cobranca_financeira as _fin


# --- numeros que vem da planilha do ERP ---
checar("o CNPJ perde o zero a esquerda no float e e recomposto",
       _fin.normalizar_cnpj("7117654000149.0"), "07117654000149")
checar("e o formatado nao engole o .0 como digito",
       _fin.formatar_cnpj("7117654000149.0"), "07.117.654/0001-49")
checar("CPF de 11 digitos nao vira CNPJ inventado",
       _fin.normalizar_cnpj("2927125619.0"), "2927125619")
checar("a raiz junta as filiais da mesma transportadora",
       _fin.raiz_cnpj("11111111000170") == _fin.raiz_cnpj("11111111000259"), True)
checar("o contato financeiro e guardado pela raiz",
       _fin.chave_email_financeiro("11111111000170"), "financeiro_email:11111111")
checar("valor sai no formato do Brasil", _fin.texto_valor(1642.5), "R$ 1.642,50")
checar("valor ausente nao quebra o e-mail", _fin.texto_valor(None), "—")
checar("o numero do documento perde os zeros do ERP",
       _fin.texto_documento("000215509"), "215509")
checar("documento vazio vira travessao",
       _fin.texto_documento(float("nan")), _fin.SEM_DOCUMENTO)

# Planilha de mentira, com CNPJ inventado: a real traz razao social e CNPJ de
# transportadora, valor de cada frete e NOME DE PESSOA FISICA dos
# destinatarios das cargas. Nada dela entra no repositorio, nem como exemplo.
def _doc(cnpj, cte, dia, valor, cancelado=False):
    return {"transportadora": "EXEMPLO " + cnpj[:4], "cnpj": cnpj, "cte": cte,
            "nf": "2156" + cte, "emissao": _dt(2026, 12, dia),
            "valor": valor, "cancelado": cancelado,
            "situacao": _fin.SITUACAO_CANCELADO if cancelado else "Uso autorizado"}

_amostra = [
    _doc("11111111000170", "101", 10, 100.0),
    _doc("11111111000259", "102", 12, 200.0),
    _doc("22222222000133", "103", 11, 50.0),
    _doc("22222222000133", "104", 9, 75.0, cancelado=True),
]
_grupos = _fin.agrupar(_amostra)
checar("as duas filiais da mesma empresa viram um grupo so", len(_grupos), 2)
_juntos = [g for g in _grupos if g["raiz"] == "11111111"][0]
checar("o grupo soma as filiais", (_juntos["quantidade"], _juntos["total"]), (2, 300.0))
checar("e guarda os CNPJs que apareceram", len(_juntos["cnpjs"]), 2)
checar("o cancelado fica de fora por padrao",
       sum(g["quantidade"] for g in _grupos), 3)
checar("mas entra quando a tela pede",
       sum(g["quantidade"] for g in _fin.agrupar(_amostra, incluir_cancelados=True)), 4)
checar("e sao contados para o aviso da tela", _fin.contar_cancelados(_amostra), 1)
checar("o grupo lista do documento mais antigo para o mais novo",
       [l["cte"] for l in _juntos["linhas"]], ["101", "102"])
checar("o resumo fecha com a soma dos grupos",
       _fin.resumo(_grupos)["total"], 350.0)
checar("planilha trocada e recusada, sem estourar",
       _fin.colunas_que_faltam(_pd.DataFrame({"Outra": [1]})), list(_fin.OBRIGATORIAS))
_vazio, _erro = _fin.ler(__file__)
checar("arquivo que nao e planilha devolve erro, nao excecao",
       (_vazio, bool(_erro)), ([], True))

# --- as datas do fechamento, percorrendo o calendario ---
# Os dois casos abaixo sao os modelos que o financeiro usa hoje, com as datas
# que estao neles. Se a regra mudar, e aqui que aparece.
checar("quinzenal reproduz o modelo de 14/12/2026",
       _fin.sugerir_fechamento(_fin.FECHAMENTO_QUINZENAL, _date(2026, 12, 14)),
       ("1ª quinz. Dezembro/2026", _date(2026, 12, 17), _date(2026, 12, 30)))
checar("mensal reproduz o modelo de 04/01/2027",
       _fin.sugerir_fechamento(_fin.FECHAMENTO_MENSAL, _date(2027, 1, 4)),
       ("2ª quinz. Dezembro/2026", _date(2027, 1, 7), _date(2027, 1, 30)))
checar("depois do dia 15 a quinzena vira a segunda",
       _fin.sugerir_fechamento(_fin.FECHAMENTO_QUINZENAL, _date(2026, 12, 18))[0],
       "2ª quinz. Dezembro/2026")
checar("o mensal feito no comeco de janeiro fecha dezembro do ano anterior",
       _fin.sugerir_fechamento(_fin.FECHAMENTO_MENSAL, _date(2027, 1, 8))[0],
       "2ª quinz. Dezembro/2026")
checar("passado o dia 10, o mensal ja fala do mes corrente",
       _fin.sugerir_fechamento(_fin.FECHAMENTO_MENSAL, _date(2027, 1, 20))[0],
       "2ª quinz. Janeiro/2027")

_todos = [_fin.sugerir_fechamento(_fin.FECHAMENTO_QUINZENAL, _date(2027, 1, 1)
                                  + _td(days=_i)) for _i in range(400)]
checar("o prazo cai sempre numa quinta-feira",
       {_fin.dia_da_semana(_p) for _r, _p, _v in _todos}, {"QUINTA FEIRA"})
checar("e nunca e hoje nem uma data passada",
       all(_p > _date(2027, 1, 1) + _td(days=_i)
           for _i, (_r, _p, _v) in enumerate(_todos)), True)
checar("o vencimento cai no mes do prazo",
       {(_v.month == _p.month) for _r, _p, _v in _todos}, {True})
# 30, ou o ultimo do mes quando nao chega la. Escrito como a regra e nao
# como a lista de dias porque fevereiro bissexto tem 29 - a primeira versao
# deste teste so esperava 28 e acusou um acerto como se fosse defeito.
import calendar as _cal
checar("e no dia 30, ou no ultimo do mes quando o mes e mais curto",
       {_v.day == min(30, _cal.monthrange(_v.year, _v.month)[1])
        for _r, _p, _v in _todos}, {True})

# --- o que a tela faz com isso ---
_envio_fin = corpo_metodo("_enviar_financeiro")
_disparo_fin = corpo_metodo("acao_disparar_financeiro")
_tabela_fin = corpo_metodo("_tabela_financeiro")
checar("a tela existe", bool(corpo_metodo("show_cobranca_financeira")), True)
checar("o disparo registra na Contabilizacao como fatura",
       "tipo=contab.TIPO_FINANCEIRO" in _envio_fin, True)
checar("o tipo novo esta na lista da contabilizacao",
       contab.TIPO_FINANCEIRO in contab.TIPOS, True)
checar("e tem rotulo nos dois tamanhos",
       bool(contab.ROTULO_TIPO.get(contab.TIPO_FINANCEIRO))
       and bool(contab.ROTULO_CURTO.get(contab.TIPO_FINANCEIRO)), True)
checar("quem nao tem e-mail de cobranca e pulado, nao cobrado as cegas",
       "if not email_to:" in _envio_fin, True)
checar("e o disparo avisa quem ficou de fora",
       "sem_contato" in _disparo_fin, True)
checar("o usuario escolhe quem vai ser cobrado",
       "escolher_transportadoras" in _disparo_fin, True)
checar("a lista longa vira contagem e valor, nao uma parede de linhas",
       "if limite and len(linhas) > limite:" in _tabela_fin, True)
checar("as datas usadas no e-mail sao as dos campos, nao recalculadas",
       "_sugerir_fechamento" in _disparo_fin, False)
checar("data mal digitada barra o disparo antes de qualquer envio",
       vem_antes(_disparo_fin, "_dados_fechamento", "_enviar_financeiro"), True)
checar("a planilha do financeiro nao pode ir para o repositorio",
       "*.xls\n" in open(".gitignore", encoding="utf-8").read(), True)

# E os parceiros que so aparecem NELA tambem nao podem vazar pelo fonte: a
# primeira versao da tela trazia dois deles em comentario, e isso foi parar
# no bytecode do .exe publicado. Os termos vao partidos ao meio para a
# varredura nao encontrar a si mesma.
# A Braspress fica de fora de proposito: e o exemplo canonico do projeto para
# explicar normalizacao de nome, e esta no repositorio desde o comeco.
_PARCEIROS_DA_PLANILHA = ("TT" + "JB", "ACRO" + "LOG", "EURE" + "KA",
                          "SOL EXPR" + "ESSO", "TEC" + "MAR", "M V " + "G",
                          "MV" + "G", "D PA" + "ULA", "FAVOR" + "ITA")
for _arq in _os_par.listdir("."):
    if not _arq.endswith((".py", ".md", ".spec")):
        continue
    _texto = open(_arq, encoding="utf-8").read().upper()
    _achados = [p for p in _PARCEIROS_DA_PLANILHA
                if p in _texto and _arq != "teste_importador.py"]
    checar(f"{_arq}: sem nome de parceiro do financeiro", _achados, [])

print()
print("anexo e copia do financeiro: a relacao que vai junto e quem recebe")
import datetime as _datetime
import openpyxl as _openpyxl

# --- a estrutura de contatos do financeiro e separada da da operacao ---
checar("a chave do time financeiro nao colide com a do e-mail do parceiro",
       _fin.chave_time_financeiro("SP").startswith(_fin.PREFIXO_EMAIL_FINANCEIRO),
       False)
checar("a sigla entra em caixa alta, venha como vier",
       _fin.chave_time_financeiro("sp"), _fin.chave_time_financeiro(" SP "))
checar("e existe uma chave so para o financeiro central",
       bool(_fin.CHAVE_TIME_FINANCEIRO_GERAL
            and _fin.CHAVE_TIME_FINANCEIRO_GERAL
            != _fin.PREFIXO_TIME_FINANCEIRO), True)

_copia_fin = ast.unparse(_METODOS_APP["copia_da_cobranca_financeira"])
# O ponto da mudanca: a cobranca de fatura NAO pode cair no cadastro da
# operacao. Se um dia alguem "simplificar" reaproveitando config_times, a
# copia volta a ser a da cobranca de atraso sem ninguem perceber.
checar("a copia da fatura nao le o cadastro da operacao",
       "config_times" in _copia_fin, False)
checar("ela le o financeiro da unidade",
       "emails_financeiro_filial" in _copia_fin, True)
checar("e o financeiro central",
       "emails_financeiro_geral" in _copia_fin, True)
_envio_fin = ast.unparse(_METODOS_APP["_enviar_financeiro"])
checar("o envio da fatura usa a copia financeira",
       "copia_da_cobranca_financeira" in _envio_fin, True)
checar("e nao a copia da cobranca de atraso",
       "copia_da_cobranca(" in _envio_fin, False)

# --- o anexo ---
checar("o envio gera a relacao", "gerar_planilha" in _envio_fin, True)
checar("e usa a pasta propria", "PASTA_ANEXOS_FIN" in _envio_fin, True)
# Gerar nao e anexar: a primeira versao desta checagem olhava so a chamada
# de gerar_planilha, e tirar o Attachments.Add passava calado - o arquivo
# era escrito em disco e o e-mail saia sem ele.
checar("e o arquivo gerado e mesmo anexado",
       "Attachments.Add(anexo)" in _envio_fin, True)
checar("so quando ha arquivo", "if anexo:" in _envio_fin, True)
_teste_envio = ast.unparse(_METODOS_APP["acao_enviar_teste"])
checar("o ensaio do fechamento tambem anexa a relacao",
       "gerar_planilha" in _teste_envio
       and "Attachments.Add(anexo)" in _teste_envio, True)
_disparo_fin = ast.unparse(_METODOS_APP["acao_disparar_financeiro"])
checar("o disparo limpa as relacoes antigas",
       "limpar_anexos_financeiro_antigos" in _disparo_fin, True)

_rotulos_anexo = [r for r, _largura in _fin.COLUNAS_ANEXO]
checar("o anexo leva CT-e, NF, emissao e valor",
       _rotulos_anexo, ["CT-e", "NF", "Emissão", "Valor (R$)"])
# A planilha de origem traz o nome do destinatario da carga, que e pessoa
# fisica. Ele nao tem uso na cobranca da fatura e nao pode sair da FOTUS
# dentro de um anexo que vai para a transportadora.
_PROIBIDO_NO_ANEXO = ("DESTINAT", "CLIENTE", "CPF", "RAZAO", "RAZÃO")
checar("e nada que identifique o destinatario da carga",
       [r for r in _rotulos_anexo
        if any(p in r.upper() for p in _PROIBIDO_NO_ANEXO)], [])
# Nao basta o anexo nao mostrar: o modulo nao pode nem ler a coluna. Toda
# constante COL_* vira chave de leitura da planilha, entao e ali que um
# campo de pessoa fisica entraria.
_COLUNAS_LIDAS = {_n: _v for _n, _v in vars(_fin).items()
                  if _n.startswith("COL_") and isinstance(_v, str)}
checar("o modulo le mais de uma coluna da planilha",
       len(_COLUNAS_LIDAS) > 3, True)
# COL_TOMADOR e a excecao, e por isso esta nomeada aqui uma a uma: a coluna
# se chama "CNPJ/CPF" na planilha, entao bate no filtro, mas e ela que diz
# qual filial FOTUS tomou o servico - sem ela a cobranca nao sabe para qual
# endereco de faturamento mandar o parceiro. O que a torna aceitavel e a
# checagem logo abaixo: o numero e usado para achar a unidade e descartado
# na mesma linha, nunca guardado. Qualquer OUTRA coluna com CPF, destinatario
# ou razao social continua proibida.
_LIDAS_COM_RESSALVA = {"COL_TOMADOR"}
checar("e nenhuma delas e do destinatario da carga",
       sorted(_n for _n, _v in _COLUNAS_LIDAS.items()
              if _n not in _LIDAS_COM_RESSALVA
              and any(_p in _v.upper() for _p in _PROIBIDO_NO_ANEXO)), [])
# E o que a leitura guarda por linha tambem nao pode carregar o nome.
_FONTE_FIN = open("cobranca_financeira.py", encoding="utf-8").read()
_CAMPOS_DA_LINHA = sorted(
    _k.value for _no in ast.walk(ast.parse(_FONTE_FIN))
    if isinstance(_no, ast.FunctionDef) and _no.name == "ler"
    for _d in ast.walk(_no) if isinstance(_d, ast.Dict)
    for _k in _d.keys if isinstance(_k, ast.Constant) and isinstance(_k.value, str))
checar("a leitura guarda so o que a cobranca usa",
       _CAMPOS_DA_LINHA,
       ["cancelado", "cnpj", "cte", "emissao", "nf", "situacao",
        "transportadora", "unidade", "valor"])
# O numero do tomador nao fica em lugar nenhum: a unica coisa que a linha
# guarda e o NOME da unidade, devolvido por _unidade_do_tomador. Se alguem
# trocar isso por "guarda o CNPJ e resolve depois", a planilha passa a reter
# um documento que pode ser de pessoa fisica.
_LER_FIN = next(_n for _n in ast.walk(ast.parse(_FONTE_FIN))
                if isinstance(_n, ast.FunctionDef) and _n.name == "ler")
_VALOR_UNIDADE = [ast.unparse(_v) for _d in ast.walk(_LER_FIN)
                  if isinstance(_d, ast.Dict)
                  for _k, _v in zip(_d.keys, _d.values)
                  if isinstance(_k, ast.Constant) and _k.value == "unidade"]
checar("a unidade da linha e resolvida, nao o numero do tomador",
       all(_v.startswith("_unidade_do_tomador(") for _v in _VALOR_UNIDADE)
       and bool(_VALOR_UNIDADE), True)
def _usos_de(arvore, nome):
    """Linhas onde o nome e LIDO (a atribuicao que o cria nao conta)."""
    return sorted({_n.lineno for _n in ast.walk(arvore)
                   if isinstance(_n, ast.Name) and _n.id == nome
                   and isinstance(_n.ctx, ast.Load)})
checar("e COL_TOMADOR so e usado dentro da leitura",
       _usos_de(ast.parse(_FONTE_FIN), "COL_TOMADOR"),
       _usos_de(_LER_FIN, "COL_TOMADOR"))

_PASTA_ANEXO_TESTE = _os_par.path.join(_tempfile.mkdtemp(), "relacoes")
_GRUPO_TESTE = {
    "transportadora": "TRANSPORTADORA EXEMPLO LTDA",
    "raiz": "11111111", "cnpj": "11111111000170", "cnpjs": ["11111111000170"],
    "quantidade": 2, "total": 300.75,
    "linhas": [
        {"cte": "1001", "nf": "55", "emissao": _datetime.datetime(2026, 12, 2),
         "valor": 100.25},
        {"cte": "1002", "nf": "56", "emissao": _datetime.datetime(2026, 12, 3),
         "valor": 200.50},
    ],
}
_caminho_anexo, _erro_anexo = _fin.gerar_planilha(
    _GRUPO_TESTE, {"referencia": "1ª quinz. Dezembro/2026"}, _PASTA_ANEXO_TESTE)
checar("a relacao e gerada sem erro", _erro_anexo, "")
checar("e o arquivo existe", _os_par.path.isfile(_caminho_anexo), True)
checar("o nome do arquivo nao tem acento nem barra",
       any(c in _os_par.path.basename(_caminho_anexo) for c in "ªçé/\\:"), False)

_ws_anexo = _openpyxl.load_workbook(_caminho_anexo).active
_valores_anexo = [[c.value for c in linha] for linha in _ws_anexo.iter_rows()]
_texto_anexo = " ".join(str(v) for linha in _valores_anexo for v in linha
                        if v is not None)
checar("o anexo traz os documentos do grupo",
       "1001" in _texto_anexo and "1002" in _texto_anexo, True)
# O total precisa ser NUMERO: quem recebe confere somando a coluna, e um
# "R$ 300,75" escrito como texto nao soma.
_linha_total = _valores_anexo[-1]
checar("o total e numero, e nao texto",
       isinstance(_linha_total[3], (int, float)), True)
checar("e bate com a soma do grupo", round(_linha_total[3], 2), 300.75)
checar("a quantidade aparece no total", "2 CT-e" in str(_linha_total[0]), True)
checar("o valor sai com formato de moeda",
       _ws_anexo.cell(5, 4).number_format, _fin.FORMATO_MOEDA)
checar("e a data com formato de data",
       _ws_anexo.cell(5, 3).number_format, "DD/MM/YYYY")

# Anexo que falha nao pode derrubar a cobranca: o e-mail ainda vale com a
# relacao no corpo.
_sem_saida, _erro_sem_saida = _fin.gerar_planilha(
    _GRUPO_TESTE, {"referencia": "x"}, _os_par.path.join("\x00invalido", "z"))
checar("pasta impossivel devolve erro em vez de levantar", bool(_erro_sem_saida), True)
checar("e nao devolve caminho nenhum", _sem_saida, "")
checar("o envio avisa no log quando o anexo falha",
       "erro_anexo" in _envio_fin, True)

# --- a tela de contatos edita as duas estruturas ---
_contatos = ast.unparse(_METODOS_APP["salvar_contato_financeiro"])
checar("salvar o financeiro grava a unidade",
       "chave_time_financeiro" in _contatos, True)
checar("e o central", "CHAVE_TIME_FINANCEIRO_GERAL" in _contatos, True)
checar("salvar o time da operacao nao mexe no financeiro",
       "financeiro" in ast.unparse(_METODOS_APP["salvar_contato_time"]).lower(),
       False)

print()
print("assinaturas: toda chamada bate com o metodo que ela chama")

# Nome definido duas vezes nao e erro de sintaxe: a segunda definicao
# simplesmente apaga a primeira, em silencio. Uma edicao que recortou o
# arquivo pelo indice errado duplicou seis metodos de uma vez e passou pela
# suite inteira - a classe continuava "valida", so que com metade do codigo
# morto e a outra metade rodando duas vezes mais nova.
import collections as _collections

def _repetidos(nomes):
    return sorted(_n for _n, _c in _collections.Counter(nomes).items() if _c > 1)

checar("nenhum metodo da tela definido duas vezes",
       _repetidos([_n.name for _n in _classe_app.body
                   if isinstance(_n, (ast.FunctionDef, ast.AsyncFunctionDef))]), [])
for _mod in ("app_logistica.py", "cobranca_financeira.py", "relatorio_entregas.py",
             "contabilizacao.py", "carga_unidades.py",
             "cadastro_transportadoras.py", "importador_transportadoras.py"):
    _topo = ast.parse(open(_mod, encoding="utf-8").read()).body
    checar(f"{_mod}: nenhuma funcao de topo repetida",
           _repetidos([_n.name for _n in _topo
                       if isinstance(_n, (ast.FunctionDef, ast.AsyncFunctionDef))]), [])
    checar(f"{_mod}: nenhuma classe repetida",
           _repetidos([_n.name for _n in _topo if isinstance(_n, ast.ClassDef)]), [])

# A tela de Entregas do Dia ficou 11 dias sem gerar imagem porque
# _linha_grade ganhou um parametro e uma das tres chamadas ficou para tras.
# Nada acusou: o erro so aparece quando a tela monta a tabela, com planilha
# carregada, que e algo que nenhum teste de modulo alcanca. Esta varredura
# confere a aridade de toda chamada a metodo da propria classe ou do proprio
# modulo - e o tipo de erro que uma refatoracao espalha sem querer.
def _assinaturas(corpo, pular_self):
    """{nome: (minimo, maximo ou None, nomes aceitos)} de cada funcao."""
    fora = {}
    for _n in corpo:
        if not isinstance(_n, (ast.FunctionDef, ast.AsyncFunctionDef)):
            continue
        _a = _n.args
        _dec = {_d.id for _d in _n.decorator_list if isinstance(_d, ast.Name)}
        _pos = _a.posonlyargs + _a.args
        if pular_self and "staticmethod" not in _dec:
            _pos = _pos[1:]
        fora[_n.name] = (len(_pos) - len(_a.defaults),
                         None if _a.vararg else len(_pos),
                         {_k.arg for _k in _a.kwonlyargs} | {_p.arg for _p in _pos})
    return fora


def _chamadas_erradas(raiz, assinaturas, dono):
    """Chamadas dono.x(...) cuja contagem de argumentos nao fecha."""
    erradas = []
    for _n in ast.walk(raiz):
        if not (isinstance(_n, ast.Call) and isinstance(_n.func, ast.Attribute)):
            continue
        _v = _n.func.value
        if not (isinstance(_v, ast.Name) and _v.id == dono):
            continue
        _assin = assinaturas.get(_n.func.attr)
        if _assin is None:
            continue
        if any(isinstance(_a, ast.Starred) for _a in _n.args):
            continue
        if any(_k.arg is None for _k in _n.keywords):
            continue
        _min, _max, _nomes = _assin
        _dados = len(_n.args)
        _nomeados = {_k.arg for _k in _n.keywords if _k.arg}
        if _nomeados - _nomes:
            erradas.append(f"linha {_n.lineno}: {dono}.{_n.func.attr}() recebe "
                           f"{sorted(_nomeados - _nomes)}, que nao existe")
        elif _dados + len(_nomeados) < _min:
            erradas.append(f"linha {_n.lineno}: {dono}.{_n.func.attr}() passa "
                           f"{_dados + len(_nomeados)}, precisa de {_min}")
        elif _max is not None and _dados > _max:
            erradas.append(f"linha {_n.lineno}: {dono}.{_n.func.attr}() passa "
                           f"{_dados}, aceita {_max}")
    return erradas

checar("a classe da tela tem metodo demais para conferir a olho",
       len(_assinaturas(_classe_app.body, True)) > 150, True)
checar("nenhuma chamada self.x() da tela erra a assinatura",
       _chamadas_erradas(_classe_app, _assinaturas(_classe_app.body, True), "self"),
       [])

# Os modulos puros, chamados pelo nome do import dentro deles mesmos.
for _mod, _apelido in (("cobranca_financeira.py", "cobranca_financeira"),
                       ("relatorio_entregas.py", "relatorio_entregas"),
                       ("contabilizacao.py", "contabilizacao"),
                       ("cadastro_transportadoras.py", "cadastro_transportadoras")):
    _arvore_mod = ast.parse(open(_mod, encoding="utf-8").read())
    _assin_mod = _assinaturas(_arvore_mod.body, False)
    # chamada direta, sem ponto: ler(...), agrupar(...)
    _erradas = []
    for _n in ast.walk(_arvore_mod):
        if not (isinstance(_n, ast.Call) and isinstance(_n.func, ast.Name)):
            continue
        _assin = _assin_mod.get(_n.func.id)
        if _assin is None or any(isinstance(_a, ast.Starred) for _a in _n.args):
            continue
        if any(_k.arg is None for _k in _n.keywords):
            continue
        _min, _max, _nomes = _assin
        _nomeados = {_k.arg for _k in _n.keywords if _k.arg}
        if _nomeados - _nomes:
            _erradas.append(f"linha {_n.lineno}: {_n.func.id}() recebe "
                            f"{sorted(_nomeados - _nomes)}, que nao existe")
        elif len(_n.args) + len(_nomeados) < _min:
            _erradas.append(f"linha {_n.lineno}: {_n.func.id}() passa "
                            f"{len(_n.args) + len(_nomeados)}, precisa de {_min}")
        elif _max is not None and len(_n.args) > _max:
            _erradas.append(f"linha {_n.lineno}: {_n.func.id}() passa "
                            f"{len(_n.args)}, aceita {_max}")
    checar(f"{_mod}: nenhuma chamada interna erra a assinatura", _erradas, [])

# E as chamadas que a tela faz aos modulos, que e onde a assinatura cruza
# arquivo - rel_entregas.apurar(...), fin.gerar_planilha(...).
for _apelido, _arquivo in (("fin", "cobranca_financeira.py"),
                           ("rel_entregas", "relatorio_entregas.py"),
                           ("contab", "contabilizacao.py")):
    _assin_mod = _assinaturas(ast.parse(
        open(_arquivo, encoding="utf-8").read()).body, False)
    checar(f"a tela chama {_arquivo} com a assinatura certa",
           _chamadas_erradas(_arv_app, _assin_mod, _apelido), [])

# E a tela chama o separador de unidades com a assinatura certa tambem.
checar("a tela chama carga_unidades com a assinatura certa",
       _chamadas_erradas(_arv_app, _assinaturas(ast.parse(
           open("carga_unidades.py", encoding="utf-8").read()).body, False),
           "carga"), [])


print("carga de varias unidades de uma vez")
# Pedido em 22/12/2026: importar as planilhas de TODAS as unidades de uma vez
# e disparar cada cobranca pela unidade a que ela pertence. Antes a filial da
# carga era decidida pelo PRIMEIRO remetente que casasse com o mapa, e toda a
# planilha ia para ela: a cobranca saia com o nome da unidade errada, o time
# errado em copia e o registro na unidade errada.
import carga_unidades as _carga
import pandas as pd

_MAPA_TESTE = {"11111111": "ES - Espirito Santo",
               "22222222": "SP - Sao Paulo",
               "33333333": "GO - Goias"}
_base = pd.DataFrame({
    "Remetente": ["FOTUS 11111111000100", "FOTUS 22222222000100",
                  "FOTUS 11111111000100", "EMPRESA QUALQUER LTDA",
                  "FOTUS 33333333000100", "FOTUS 22222222000100",
                  "FOTUS 22222222000100"],
    "Transportadora": list("ABCDEFG"),
})
_fatias, _resumo = _carga.separar(_base, _MAPA_TESTE)
checar("cada linha vai para a sua unidade",
       {u: len(d) for u, d in _fatias.items()},
       {"SP - Sao Paulo": 3, "ES - Espirito Santo": 2,
        "GO - Goias": 1, _carga.SEM_UNIDADE: 1})
checar("a maior unidade vem primeiro", list(_fatias)[0], "SP - Sao Paulo")
# Quem nao casou nao e unidade, e um aviso: vai por ultimo mesmo QUANDO E A
# MAIOR FATIA, senao a tela abre no grupo que ninguem deveria cobrar. O caso
# que prova a regra e esse - com o grupo pequeno, ordenar por tamanho ja o
# joga para o fim e a protecao podia sumir sem ninguem notar.
checar("o grupo sem unidade vai por ultimo", list(_fatias)[-1], _carga.SEM_UNIDADE)
_maioria_sem = _carga.separar(pd.DataFrame({
    "Remetente": ["EMPRESA X"] * 5 + ["FOTUS 11111111000100"]}), _MAPA_TESTE)[0]
checar("mesmo sendo a maior fatia, o grupo sem unidade vai por ultimo",
       list(_maioria_sem), ["ES - Espirito Santo", _carga.SEM_UNIDADE])
checar("o resumo conta so as unidades de verdade", _resumo["unidades"], 3)
checar("e avisa quantas linhas ficaram sem unidade", _resumo["sem_unidade"], 1)
checar("nenhuma linha se perde no caminho",
       sum(len(d) for d in _fatias.values()), len(_base))
# A marca em cada fatia e o que faz o disparo saber de onde a linha veio sem
# refazer a conta - e o que a tela usa ao recarregar uma filial do cache.
checar("cada fatia carrega a marca da unidade",
       all((d[_carga.COLUNA_UNIDADE] == u).all() for u, d in _fatias.items()), True)

_so_maior = _carga.separar(pd.DataFrame({"Remetente": ["EMPRESA X"] * 4}), _MAPA_TESTE)[0]
checar("planilha sem nenhuma unidade reconhecida nao some",
       list(_so_maior), [_carga.SEM_UNIDADE])
# Sem coluna de remetente nao da para separar. A carga vira um grupo so e o
# resumo diz isso: o disparo nao pode sair em nome de quem nao se sabe.
_sem_col, _res_sem = _carga.separar(pd.DataFrame({"Transportadora": ["A"]}), _MAPA_TESTE)
checar("sem coluna de remetente nada e separado", _res_sem["coluna"], None)
checar("e a tela avisa em vez de adivinhar",
       "sem coluna de remetente" in _carga.texto_do_resumo(_res_sem), True)
checar("planilha vazia nao quebra", _carga.separar(pd.DataFrame(), _MAPA_TESTE)[0], {})
checar("REMETENTE em caixa alta tambem e encontrado",
       _carga.coluna_de_remetente(pd.DataFrame({"REMETENTE": ["x"]})), "REMETENTE")
checar("juntar empilha as planilhas lidas",
       len(_carga.juntar([_base, _base])), 2 * len(_base))
checar("juntar aguenta lista vazia", len(_carga.juntar([])), 0)
checar("o texto do resumo diz quantos arquivos entraram",
       "3 arquivo(s)" in _carga.texto_do_resumo(_resumo, 3), True)

# Os quatro disparos percorrem UNIDADES, e cada e-mail e de uma so. Sem isso
# o lote inteiro sairia em nome da primeira filial da carga.
for _nome, _fonte_fatias in (("acao_disparar", "_pendencias_por_unidade("),
                             ("acao_disparar_individual", "_pendencias_por_unidade("),
                             ("acao_disparar_preventivo_geral", "por_unidade("),
                             ("acao_disparar_preventivo_individual", "por_unidade("),
                             ("acao_disparar_xml", "fatias_xml()"),
                             ("acao_disparar_individual_xml", "fatias_xml()")):
    _corpo = ast.get_source_segment(_fonte_app, _metodos[_nome])
    checar(f"{_nome}: percorre as unidades carregadas",
           _fonte_fatias in _corpo, True)
    # Ter as fatias nao basta: o preventivo individual chegou a tomar so a
    # PRIMEIRA (next(iter(...))) e mandava um e-mail so - as demais filiais
    # ficavam sem acompanhamento, e nada na tela dizia isso. Tem de haver um
    # laco de verdade sobre as unidades.
    _tem_laco = any(
        isinstance(_n, ast.For)
        and isinstance(_n.target, ast.Tuple)
        and any(getattr(_alvo, "id", "") == "unidade" for _alvo in _n.target.elts)
        for _n in ast.walk(_metodos[_nome]))
    checar(f"{_nome}: percorre TODAS as unidades, nao so a primeira",
           _tem_laco, True)
    checar(f"{_nome}: registra o disparo na unidade da linha",
           "filial=unidade" in _corpo, True)
    checar(f"{_nome}: assunto diz de qual unidade e a cobranca",
           "({unidade})" in _corpo, True)
    # A filial em foco no topo do app nao pode mandar em nada aqui: com varias
    # unidades carregadas ela e so a primeira fatia da lista.
    checar(f"{_nome}: a filial em foco nao decide o envio",
           "self.filial_atual" in _corpo, False)

# E o upload aceita varios arquivos de uma vez, nas duas telas que importam.
for _nome in ("acao_upload", "acao_upload_xml"):
    _corpo = ast.get_source_segment(_fonte_app, _metodos[_nome])
    checar(f"{_nome}: aceita varias planilhas de uma vez",
           "askopenfilenames(" in _corpo, True)
    checar(f"{_nome}: separa a carga por unidade",
           "carga.separar(" in _corpo, True)
    checar(f"{_nome}: empilha o que foi lido antes de separar",
           "carga.juntar(" in _corpo, True)

# Comprovantes: a unidade separa mesmo quando o contato e o mesmo. Um e-mail
# que cobre duas filiais entra na Contabilizacao por uma so, e a outra fica
# como se nunca tivesse cobrado - inclusive para a trava de repetido no dia.
_linhas_comp = [{"unidade": "ES - Espirito Santo", "ctrc": "1"},
                {"unidade": "GO - Goias", "ctrc": "2"},
                {"unidade": "ES - Espirito Santo", "ctrc": "3"}]
_lotes = _cp.dividir_por_destino(_linhas_comp, lambda u: "contato@exemplo.invalido",
                                  por_unidade=True)
checar("comprovante sai um por unidade, mesmo com contato unico",
       sorted(l["unidades"][0] for l in _lotes),
       ["ES - Espirito Santo", "GO - Goias"])
checar("e nenhum lote mistura duas unidades",
       all(len(l["unidades"]) == 1 for l in _lotes), True)
checar("sem por_unidade o contato unico continua juntando",
       len(_cp.dividir_por_destino(_linhas_comp,
                                    lambda u: "contato@exemplo.invalido")), 1)
_corpo_comp = ast.get_source_segment(_fonte_app, _metodos["_enviar_comprovante"])
checar("o disparo de comprovante pede a divisao por unidade",
       "por_unidade=True" in _corpo_comp, True)


print("os disparos, rodando de verdade, com duas unidades carregadas")
# Ler o fonte nao basta. Um disparo pode ter o laco sobre unidades e ainda
# assim mandar para uma so - foi o que aconteceu com o preventivo individual,
# que tomava next(iter(...)) e as outras filiais ficavam sem nada. Aqui os
# metodos RODAM, com Outlook, banco e disco de mentira, e o que se confere e
# quantos e-mails sairam e para quem.
import app_logistica as _A

class _Bobo:
    """Responde qualquer coisa sem fazer nada - widget, Outlook, banco."""
    def __init__(self, **kw): self.__dict__.update(kw)
    def __getattr__(self, nome): return lambda *a, **k: None

class _MailFalso:
    def __init__(self, caixa):
        self._caixa, self.to, self.cc = caixa, [], []
        self.Subject, self.HTMLBody = "", ""
    def Send(self):
        self._caixa.append({"para": list(self.to), "copia": list(self.cc),
                            "assunto": self.Subject, "corpo": self.HTMLBody})

def _app_de_ensaio(caixa, historico):
    """A tela sem Tk, com tudo que grava ou envia substituido."""
    app = _A.AppLogistica.__new__(_A.AppLogistica)
    # Sem isto, getattr numa instancia sem Tk recursa no __getattr__ do Tkinter.
    app.tk = object()
    app.supabase = _Bobo(is_configured=lambda: False)
    app.salvar_json = lambda *a, **k: (_ for _ in ()).throw(
        AssertionError("o teste tentou gravar em disco"))
    app._salvar_filial_cache_e_supabase = lambda *a, **k: None
    app.log = lambda m: None
    app.update = lambda: None
    app.sincronizar_contatos_e_historico = lambda: False
    app.anexar_logo = lambda m: None
    app.historico_envios = []
    app.filial_atual = "ES - Espírito Santo"
    app.config_times = {s: f"time.{s.lower()}@exemplo.invalido" for s in ("ES", "GO")}
    app.registrar_historico = lambda tr, q, **k: historico.append({"t": tr, **k})
    app.emails_da_transportadora = lambda nome, filial=None: (
        f"contato.{_A.AppLogistica.sigla_filial(app, filial).lower()}@exemplo.invalido")
    app._adicionar_destinatarios = lambda m, e, tipo, evitar=None: (
        m.to if tipo == 1 else m.cc).append(e)
    app.entry_cc = _Bobo(get=lambda: "")
    app.entry_cc_xml = _Bobo(get=lambda: "")
    app.var_force_send = _Bobo(get=lambda: False)
    app.verificar_envio_hoje = lambda *a, **k: False
    app._edi_preenchido = lambda: True
    app.escolher_transportadoras = lambda *a, **k: ["BRASPRESS"]
    return app

_CNPJ = {n.split(" - ")[0]: c for c, n in _A.MAPA_FILIAIS.items()}
_NOME = {n.split(" - ")[0]: n for n in _A.MAPA_FILIAIS.values()}
_hoje = pd.Timestamp.now().normalize()

def _rodar(metodo, preparar):
    """Roda um disparo e devolve (e-mails enviados, historico gravado)."""
    caixa, historico = [], []
    app = _app_de_ensaio(caixa, historico)
    _guardados = (_A.win32, _A.time, _A.messagebox)
    _A.win32 = _Bobo(Dispatch=lambda p: _Bobo(
        CreateItem=lambda n: _MailFalso(caixa)))
    _A.time = _Bobo(sleep=lambda s: None)
    _A.messagebox = _Bobo(askyesno=lambda *a, **k: True)
    try:
        preparar(app)
        getattr(_A.AppLogistica, metodo)(app)
    finally:
        _A.win32, _A.time, _A.messagebox = _guardados
    return caixa, historico

# Uma transportadora so, com carga nas DUAS unidades: o numero de e-mails e a
# resposta inteira - um significa que uma filial ficou sem cobranca.
def _duas_unidades(colunas):
    return pd.DataFrame({
        "Remetente": [f"FOTUS {_CNPJ['ES']}0100", f"FOTUS {_CNPJ['GO']}0100"],
        **colunas})

def _prep_preventivo(app):
    base = _duas_unidades({
        "Transportadora": ["BRASPRESS", "BRASPRESS"],
        "Prev. entrega": [_hoje + pd.Timedelta(days=2)] * 2,
        "NF": ["1", "2"], "Destino": ["VITORIA/ES", "GOIANIA/GO"]})
    app.df_preventivo = _carga.juntar(
        list(_carga.separar(base, _A.MAPA_FILIAIS)[0].values()))
    app.opt_transp_prev = _Bobo(get=lambda: "BRASPRESS")

def _prep_xml(app):
    base = _duas_unidades({
        "Transportador": ["BRASPRESS", "BRASPRESS"], "NF": ["10", "11"],
        "Emissão": [_hoje - pd.Timedelta(days=20)] * 2,
        "Destino": ["VITORIA/ES", "GOIANIA/GO"]})
    app.dfs_xml, _ = _carga.separar(base, _A.MAPA_FILIAIS)
    app.df_xml = base
    app.filial_xml = next(iter(app.dfs_xml))
    app.opt_transp_individual_xml = _Bobo(get=lambda: "BRASPRESS")

def _prep_atraso(app):
    base = _duas_unidades({
        "Transportadora": ["BRASPRESS", "BRASPRESS"], "NF": ["20", "21"],
        "Situação": ["Em Trânsito - Fora do prazo"] * 2,
        "Prev. entrega": [_hoje - pd.Timedelta(days=3)] * 2,
        "Destino": ["VITORIA/ES", "GOIANIA/GO"]})
    app.dfs_unidades, _ = _carga.separar(base, _A.MAPA_FILIAIS)
    app.df_atual = _carga.juntar(list(app.dfs_unidades.values()))
    app.opt_transp_individual = _Bobo(get=lambda: "BRASPRESS")

for _metodo, _prep in (("acao_disparar_preventivo_geral", _prep_preventivo),
                       ("acao_disparar_preventivo_individual", _prep_preventivo),
                       ("acao_disparar_xml", _prep_xml),
                       ("acao_disparar_individual_xml", _prep_xml),
                       ("acao_disparar", _prep_atraso),
                       ("acao_disparar_individual", _prep_atraso)):
    _caixa, _hist = _rodar(_metodo, _prep)
    checar(f"{_metodo}: a transportadora das duas unidades recebe dois e-mails",
           len(_caixa), 2)
    # O assunto do XML ja tem um "(CTE)" antes da unidade, entao a unidade se
    # procura pelo nome, e nao pelo primeiro parenteses.
    checar(f"{_metodo}: cada assunto diz a sua unidade",
           sorted(u for e in _caixa for u in (_NOME["ES"], _NOME["GO"])
                  if f"({u})" in e["assunto"]),
           sorted([_NOME["ES"], _NOME["GO"]]))
    # O time em copia e o da unidade daquele e-mail, nao o da filial em foco.
    checar(f"{_metodo}: cada e-mail leva o time da sua unidade em copia",
           sorted(c for e in _caixa for c in e["copia"] if c),
           ["time.es@exemplo.invalido", "time.go@exemplo.invalido"])
    checar(f"{_metodo}: a Contabilizacao registra as duas unidades",
           sorted(h.get("filial", "") for h in _hist),
           sorted([_NOME["ES"], _NOME["GO"]]))

print("faturamento: o que o parceiro recebe e para onde ele responde")
import orientacoes_faturamento as _orient
import glob as _glob

# --- A guarda que mais importa: nenhum endereco real no repositorio ---------
# O repositorio e publico e o ZIP da release tambem. Os enderecos de
# faturamento da FOTUS e o de EDI do parceiro moram no config_app, nunca no
# codigo - mesma regra das credenciais do SSW.
#
# A checagem nao LISTA o que e proibido, porque a lista publicaria justamente
# o dado que ela protege. Ela faz o contrario: todo e-mail encontrado no
# fonte tem de ser reconhecidamente de mentira. Assim ela pega tambem o
# endereco que ninguem previu.
_DOMINIOS_DE_TESTE = (".invalido", ".invalid", ".example", ".test", ".local",
                      "x.com", "y.com", "z.com", "x.in", "github.com",
                      "exemplo.com.br", "empresa.com.br",
                      "transportadora.com.br", "transportadora-exemplo.com")
# Placeholder de campo vazio pode usar o dominio real, desde que o usuario
# seja claramente fictício: e texto de ajuda, nao o endereco de ninguem.
_USUARIOS_GENERICOS = ("nome", "outro", "fulano", "beltrano", "sicrano",
                       "email", "usuario", "alguem", "voce", "seu.email")

def _emails_do_arquivo(caminho):
    import re
    bruto = open(caminho, encoding="utf-8", errors="replace").read()
    return re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", bruto)

def _enderecos_suspeitos():
    suspeitos = []
    for caminho in (_glob.glob("*.py") + _glob.glob("*.md")
                    + _glob.glob("*.spec") + _glob.glob("*.bat")):
        for endereco in _emails_do_arquivo(caminho):
            baixo = endereco.lower()
            dominio = baixo.split("@")[1]
            # com.br e sufixo, nao dominio registravel: um endereco que
            # termina em "arroba com.br" nao e de ninguem. Ja um endereco de
            # dominio real TERMINA em com.br e precisa continuar sendo pego -
            # dai a comparacao ser exata, e nao por sufixo.
            #
            # (Este comentario nao traz endereco de exemplo de proposito: a
            # primeira versao trazia, e a propria checagem o acusou. Guarda
            # que se contradiz no fonte nao e guarda.)
            if dominio in ("com.br", "com"):
                continue
            if any(baixo.endswith(d) or d in baixo for d in _DOMINIOS_DE_TESTE):
                continue
            if baixo.split("@")[0] in _USUARIOS_GENERICOS:
                continue
            suspeitos.append(f"{caminho}: {endereco}")
    return sorted(set(suspeitos))

checar("nenhum endereco de e-mail real no fonte", _enderecos_suspeitos(), [])
# E a varredura precisa estar olhando para alguma coisa: um glob quebrado
# passaria calada e a guarda inteira viraria enfeite.
checar("a varredura de enderecos olha o fonte de verdade",
       len(_glob.glob("*.py")) > 5, True)
checar("e enxerga os enderecos de mentira que existem",
       len([e for a in _glob.glob("*.py") for e in _emails_do_arquivo(a)]) > 10, True)

# --- O motor do documento --------------------------------------------------
checar("o nome do anexo leva a sigla, nao o estado",
       _orient.nome_do_arquivo("GO - Goiás"),
       "GO - Orientacoes Obrigatorias Faturamento.pdf")
checar("e aceita so a sigla tambem",
       _orient.nome_do_arquivo("ES"),
       "ES - Orientacoes Obrigatorias Faturamento.pdf")
checar("CNPJ sai formatado", _orient.formatar_cnpj("00000000000191"),
       "00.000.000/0001-91")
checar("CNPJ torto volta como veio", _orient.formatar_cnpj("123"), "123")

# A fonte base do PDF cobre latin-1. A pontuacao que todo editor insere
# sozinho (travessao, aspas curvas) nao esta nela, e derrubava a geracao.
checar("travessao vira hifen", _orient.para_fonte("a \u2014 b"), "a - b")
checar("aspas curvas viram retas", _orient.para_fonte("\u201cx\u201d"), '"x"')
checar("reticencias viram tres pontos", _orient.para_fonte("a\u2026"), "a...")
checar("acento portugues passa inteiro",
       _orient.para_fonte("ação não serviço três"), "ação não serviço três")
checar("o que nao cabe vira interrogacao, sem estourar",
       _orient.para_fonte("日"), "?")

checar("bloco de tipo desconhecido e descartado",
       [b["tipo"] for b in _orient.blocos_validos(
           [{"tipo": "lista"}, {"tipo": "inventado"}, "nao e dict"])],
       ["lista"])
checar("conteudo que nao e JSON nao derruba nada",
       _orient.conteudo_cadastrado({_orient.CHAVE_CONTEUDO: "{quebrado"}), {})

# A chave do endereco e por filial; a de EDI e uma so.
checar("a chave do endereco e por filial",
       _orient.chave_email_cte("GO - Goiás"), "faturamento_cte:GO")
_CFG = {"faturamento_cte:GO": "a@exemplo.invalido",
        "faturamento_edi": "b@exemplo.invalido"}
checar("a filial cadastrada recebe o seu endereco",
       _orient.enderecos_da_filial(_CFG, "GO")["cte"], "a@exemplo.invalido")
checar("a filial sem cadastro nao herda o da outra",
       _orient.enderecos_da_filial(_CFG, "SP")["cte"], "")
checar("mas o EDI vale para todas",
       _orient.enderecos_da_filial(_CFG, "SP")["edi"], "b@exemplo.invalido")

# Linha de contato sem endereco cadastrado nao sai no PDF, e e relatada:
# um documento que diz "mande para" sem dizer para onde e pior do que a
# secao faltando, porque quem recebe so descobre telefonando.
_BLOCOS_CONTATO = [{"tipo": "contatos", "titulo": "ENVIO",
                    "linhas": [{"rotulo": "A", "chave": "cte"},
                               {"rotulo": "B", "chave": "edi"}]}]
checar("o que falta e relatado antes de enviar",
       _orient.contatos_que_faltam(_BLOCOS_CONTATO, {"cte": "a@exemplo.invalido"}),
       ["edi"])
checar("com tudo cadastrado nao falta nada",
       _orient.contatos_que_faltam(_BLOCOS_CONTATO, {"cte": "a@x.invalido",
                                                     "edi": "b@x.invalido"}), [])

# --- O PDF sai mesmo, e so com o endereco DAQUELA filial -------------------
_CONTEUDO_TESTE = {
    "titulo": "DOCUMENTO DE EXEMPLO",
    "rotulo_cnpj": "CNPJ DE EXEMPLO",
    "blocos": [
        {"tipo": "lista", "titulo": "SEÇÃO", "intro": "intro",
         "itens": ["um", "dois"]},
        {"tipo": "tabela", "titulo": "TABELA", "linhas": [["a", "b"]]},
        {"tipo": "destaque", "titulo": "PRAZO", "texto": "texto"},
        {"tipo": "contatos", "titulo": "ENVIO",
         "linhas": [{"rotulo": "Documentos", "chave": "cte"},
                    {"rotulo": "Arquivos", "chave": "edi"}]},
    ],
}
_PASTA_PDF = _tempfile.mkdtemp()
_pdf_es, _erro_es = _orient.gerar(
    _os_par.path.join(_PASTA_PDF, "es.pdf"), _CONTEUDO_TESTE,
    {"cte": "es@exemplo.invalido", "edi": "edi@exemplo.invalido"},
    cnpj="00000000000191")
checar("o PDF da filial e gerado", bool(_pdf_es) and not _erro_es, True)
checar("e tem tamanho de documento, nao de arquivo vazio",
       _os_par.path.getsize(_pdf_es) > 1000 if _pdf_es else False, True)
_pdf_go, _ = _orient.gerar(
    _os_par.path.join(_PASTA_PDF, "go.pdf"), _CONTEUDO_TESTE,
    {"cte": "go@exemplo.invalido", "edi": "edi@exemplo.invalido"},
    cnpj="00000000000272")
import pypdf as _pypdf
_texto_es = _pypdf.PdfReader(_pdf_es).pages[0].extract_text()
_texto_go = _pypdf.PdfReader(_pdf_go).pages[0].extract_text()
checar("o documento do ES leva o endereco do ES",
       "es@exemplo.invalido" in _texto_es, True)
# O erro que esta protecao evita: o parceiro de uma filial recebendo o
# endereco de faturamento de outra, e mandando o boleto para quem nao paga.
checar("e nao leva o da outra filial", "go@exemplo.invalido" in _texto_es, False)
checar("o documento do GO leva o endereco do GO",
       "go@exemplo.invalido" in _texto_go and "es@exemplo.invalido" not in _texto_go,
       True)
# Cada linha de contato tem de ler a SUA chave. Pegar "o primeiro endereco
# que houver" passaria nas duas checagens acima - o documento do ES continua
# sem nada do GO - e mandaria o parceiro remeter o XML para a caixa de
# faturamento, que nao processa EDI.
checar("cada linha de contato le a sua propria chave",
       "edi@exemplo.invalido" in _texto_es and "edi@exemplo.invalido" in _texto_go,
       True)
checar("e as duas linhas nao viram o mesmo endereco",
       _texto_es.count("es@exemplo.invalido"), 1)
checar("o CNPJ impresso e o da filial do documento",
       "00.000.000/0001-91" in _texto_es and "00.000.000/0002-72" in _texto_go, True)
checar("sem conteudo cadastrado o PDF nao sai, e diz por que",
       "não foram cadastradas" in _orient.gerar(
           _os_par.path.join(_PASTA_PDF, "x.pdf"), {}, {})[1], True)

# --- A cobranca de fatura, agora por filial --------------------------------
# Cada filial tem CNPJ tomador, endereco de faturamento e financeiro proprios.
# Uma cobranca que misturasse duas mandaria o parceiro faturar no lugar errado.
_LINHA_FIN = lambda u, cte: {
    "transportadora": "TRANSPORTADORA EXEMPLO", "cnpj": "11111111000170",
    "cte": cte, "nf": "9", "emissao": None, "valor": 10.0,
    "cancelado": False, "situacao": "", "unidade": u}
_LINHAS_FIN = [_LINHA_FIN("ES - Espírito Santo", "1"),
               _LINHA_FIN("ES - Espírito Santo", "2"),
               _LINHA_FIN("GO - Goiás", "3"),
               _LINHA_FIN(_fin.SEM_UNIDADE, "4")]
checar("sem separar, o parceiro e um grupo so",
       len(_fin.agrupar(_LINHAS_FIN)), 1)
_GRUPOS_FIN = _fin.agrupar(_LINHAS_FIN, por_unidade=True)
checar("por unidade, vira um grupo por filial",
       [(g["unidade"], g["quantidade"]) for g in _GRUPOS_FIN],
       [("ES - Espírito Santo", 2), ("GO - Goiás", 1), (_fin.SEM_UNIDADE, 1)])
checar("o grupo sem unidade vai por ultimo",
       _GRUPOS_FIN[-1]["unidade"], _fin.SEM_UNIDADE)
checar("nenhum documento se perde na separacao",
       sum(g["quantidade"] for g in _GRUPOS_FIN), len(_LINHAS_FIN))

# O nome do anexo leva a unidade. Sem isso as duas relacoes sao gravadas com
# o MESMO nome na mesma pasta, e a segunda sobrescreve a primeira antes de o
# Outlook ler - as duas filiais cobravam com a planilha de uma delas.
_n_es = _fin.nome_do_anexo("TRANSP", "quinzena", "ES - Espírito Santo")
_n_go = _fin.nome_do_anexo("TRANSP", "quinzena", "GO - Goiás")
checar("a relacao de cada filial tem nome proprio", _n_es != _n_go, True)
checar("e a sigla aparece no nome", "ES" in _n_es and "GO" in _n_go, True)

_envio_fin2 = ast.get_source_segment(_fonte_app, _METODOS_APP["_enviar_financeiro"])
checar("a cobranca usa a unidade do grupo",
       'grupo.get("unidade")' in _envio_fin2, True)
checar("a copia e a do financeiro daquela filial",
       "copia_da_cobranca_financeira(self.sigla_filial(unidade))" in _envio_fin2, True)
checar("o historico registra a filial do grupo",
       "filial=unidade" in _envio_fin2, True)
checar("o documento de orientacoes vai anexado",
       "anexo_orientacoes(unidade)" in _envio_fin2
       and "Attachments.Add(guia)" in _envio_fin2, True)
checar("e a falta dele e avisada em vez de derrubar o envio",
       "erro_guia" in _envio_fin2, True)

_anexo_ori = ast.get_source_segment(_fonte_app, _METODOS_APP["anexo_orientacoes"])
checar("o anexo e gerado na hora, do cadastro",
       "conteudo_cadastrado(self.config_app)" in _anexo_ori, True)
checar("com os enderecos daquela filial",
       "enderecos_da_filial(self.config_app, sigla)" in _anexo_ori, True)
checar("e avisa quando um endereco nao esta cadastrado",
       "contatos_que_faltam" in _anexo_ori, True)

# --- A tela: onde se cadastra cada coisa -----------------------------------
# O relato foi "e confuso onde cadastrar cada e-mail financeiro". Sao quatro
# destinos diferentes, dois nossos e dois deles, e ate aqui os cartoes nao
# diziam em qual disparo cada um entra.
_TELA_CAD = corpo_metodo("show_cadastro")
for _n, _rotulo in ((1, "Contato da transportadora"),
                    (2, "Time da filial"),
                    (3, "Time financeiro"),
                    (4, "Faturamento")):
    checar(f"o cartao {_n} esta numerado na tela",
           f'"{_n}. {_rotulo}' in _TELA_CAD, True)
# O fonte guarda o acento escapado (\u00e7), entao a busca e pelo que de
# fato esta escrito no arquivo.
checar("a tela diz que o financeiro do parceiro fica na outra tela",
       "Financeiras" in _TELA_CAD and "Cobran" in _TELA_CAD, True)

_salvar_fat = ast.get_source_segment(_fonte_app, _METODOS_APP["salvar_contato_faturamento"])
checar("o endereco de faturamento vai para o config_app",
       "_enviar_config_app" in _salvar_fat, True)
checar("e tambem para o cache local, para valer sem banco",
       "ARQUIVO_CONFIG_APP" in _salvar_fat, True)
checar("endereco invalido e recusado antes de gravar",
       "cad_transp.enderecos" in _salvar_fat, True)


# ---------------------------------------------------------------------------
# A pausa entre dois envios nao pode derrubar o lote
#
# Os disparos esperam alguns segundos entre um e-mail e outro para o Outlook
# nao receber tudo em rajada. Essa pausa roda DENTRO do `try` de cada envio,
# entao o que falhar ali cai no `except` do laco e aborta o que faltava.
#
# Aconteceu: a primeira versao de respiro() usou time.monotonic(), que o
# ensaio nao fornece, e so o primeiro e-mail de dois saiu - sem erro visivel,
# a filial seguinte simplesmente ficava sem cobranca. A forma do metodo
# estava certa; o comportamento, nao.
print("\n--- a pausa entre envios nao derruba o lote ---")

_pausa_app = _A.AppLogistica.__new__(_A.AppLogistica)
_pausa_app.tk = object()
_chamadas = []
_pausa_app.update = lambda: _chamadas.append(1)

_guardado_time = _A.time
try:
    # O relogio do ensaio so tem sleep, igual ao de _rodar.
    _A.time = _Bobo(sleep=lambda s: None)
    _erro = None
    try:
        _A.AppLogistica.respiro(_pausa_app, 0.2)
    except Exception as e:
        _erro = e
    checar("a pausa nao levanta com um relogio sem monotonic", _erro, None)
    checar("e ainda assim deixa a interface respirar", _chamadas != [], True)

    # Janela fechada no meio do lote: update explode, a pausa so volta.
    _morto = _A.AppLogistica.__new__(_A.AppLogistica)
    _morto.tk = object()
    _morto.update = lambda: (_ for _ in ()).throw(RuntimeError("janela fechada"))
    _erro2 = None
    try:
        _A.AppLogistica.respiro(_morto, 0.2)
    except Exception as e:
        _erro2 = e
    checar("janela fechada no meio da pausa nao vira excecao", _erro2, None)
finally:
    _A.time = _guardado_time

# ---------------------------------------------------------------------------
# A montagem fora da tela SEMPRE devolve o container
#
# montagem_rapida esconde um pedaco da tela para enche-lo sem o Tk remedir
# tudo a cada widget. O ganho e grande, mas o risco tambem: se o container
# nao voltar, a tela fica em branco e o app parece quebrado - sem erro
# nenhum no log. Por isso a devolucao mora num `finally`, e por isso existe
# este teste.
print("\n--- a montagem fora da tela devolve o que escondeu ---")

class _Caixa:
    """Widget de mentira que anota se esta na tela, e se ja saiu dela.

    `saiu` e o que importa: olhar so `na_tela` no fim nao distingue "escondeu
    e devolveu" de "nunca escondeu" - os dois terminam visiveis. Foi assim
    que uma mutacao que nunca escondia nada passou calada por este teste.
    """
    def __init__(self, gerente, master=None):
        self._gerente, self.master, self.na_tela = gerente, master, True
        self.saiu = False
        self._info = {"side": "top", "fill": "both"}
    def winfo_manager(self): return self._gerente
    def grid_remove(self): self.na_tela = False; self.saiu = True
    def grid(self, **k): self.na_tela = True
    def pack_info(self): return dict(self._info)
    def pack_forget(self): self.na_tela = False; self.saiu = True
    def pack(self, **k): self.na_tela = True

def _com_montagem(container, corpo):
    app = _A.AppLogistica.__new__(_A.AppLogistica)
    app.tk = object()
    app.main_frame = None
    with _A.AppLogistica.montagem_rapida(app, container):
        corpo()
    return container

_g = _Caixa("grid")
_com_montagem(_g, lambda: None)
checar("com grid, o container sai da tela para ser enchido", _g.saiu, True)
checar("com grid, o container volta para a tela", _g.na_tela, True)

_p = _Caixa("pack")
_com_montagem(_p, lambda: None)
checar("com pack, o container sai da tela para ser enchido", _p.saiu, True)
checar("com pack, o container volta para a tela", _p.na_tela, True)

# O que mais importa: falhar no meio da montagem nao pode deixar a tela vazia.
_f = _Caixa("grid")
_estourou = False
try:
    _com_montagem(_f, lambda: (_ for _ in ()).throw(ValueError("linha ruim")))
except ValueError:
    _estourou = True
checar("uma falha no meio da montagem continua subindo", _estourou, True)
checar("mas o container volta para a tela mesmo assim", _f.na_tela, True)

# O miolo de um CTkScrollableFrame e gerenciado por canvas: quem precisa sair
# da tela e um ancestral. Sem subir, o container fica visivel e o ganho some.
_raiz = _Caixa("grid")
_meio = _Caixa("canvas", master=_raiz)
_com_montagem(_meio, lambda: None)
checar("sobe ate quem o grid conhece quando o miolo e canvas", _raiz.saiu, True)
checar("e o ancestral volta para a tela depois", _raiz.na_tela, True)
checar("o miolo gerenciado por canvas nao e mexido", _meio.saiu, False)

_fonte_montagem = ast.get_source_segment(_fonte_app, _METODOS_APP["montagem_rapida"])
checar("a devolucao mora num finally", "finally" in _fonte_montagem, True)
checar("quem entra no with recebe o container que pediu",
       "yield container" in _fonte_montagem, True)

# Nenhum disparo pode voltar a usar o sleep que congela a janela.
checar("nenhum disparo congela a janela com sleep(5)",
       "time.sleep(5)" in _fonte_app, False)
_fonte_respiro = ast.get_source_segment(_fonte_app, _METODOS_APP["respiro"])
checar("a pausa processa a fila da interface", "self.update()" in _fonte_respiro, True)
checar("e protege cada fatia", "except" in _fonte_respiro, True)

# ---------------------------------------------------------------------------
# O canal de teste nao pode alcancar o time
#
# --teste publica como pre-lancamento e nao grava em app_versoes. As duas
# coisas importam, e por motivos diferentes: o pre-lancamento mantem o link
# /releases/latest/download servindo a versao estavel, e nao registrar
# impede que o app das maquinas veja uma versao nova e se atualize sozinho.
# Perder qualquer uma das duas leva uma versao em prova para o time inteiro.
print("\n--- o canal de teste nao alcanca o time ---")

_fonte_pub = open("publicar_versao.py", encoding="utf-8").read()
_pub = ast.parse(_fonte_pub)
_fn_pub = {n.name: n for n in ast.walk(_pub) if isinstance(n, ast.FunctionDef)}

_src_release = ast.get_source_segment(_fonte_pub, _fn_pub["publicar_release"])
checar("a release sai como pre-lancamento no modo teste",
       "\"prerelease\": bool(teste)" in _src_release, True)

# Promover de teste para producao: sem tirar a marca de pre-lancamento, o
# link do README continua servindo a versao ANTERIOR enquanto as maquinas que
# ja tem o app atualizam pela tabela. Duas versoes em campo ao mesmo tempo.
checar("uma release de teste aprovada deixa de ser pre-lancamento",
       '"prerelease": False' in _src_release, True)
# prerelease e make_latest sao campos separados, e o GitHub nao deduz um do
# outro: tirar so a marca de pre-lancamento deixou o link do README servindo
# a versao anterior enquanto a nova ja estava registrada. Aconteceu na 37.8.
checar("e passa a ser a mais recente para o link do time",
       '"make_latest": "true"' in _src_release, True)
checar("e so quando a publicacao nao e de teste",
       'release.get("prerelease") and not teste' in _src_release, True)
# Procurar o texto "raise SystemExit" nao basta: trocar a condicao por
# `if False:` deixa o raise no lugar e inalcancavel, a promocao falha calada
# e a versao e registrada assim mesmo. Olha-se a arvore.
def _barra_promocao_falha(no_fn):
    for no in ast.walk(no_fn):
        if not isinstance(no, ast.If):
            continue
        # if <algo>.status_code >= 300: ... raise ...
        cond = no.test
        # A condicao tem de ser sobre a RESPOSTA DA PROMOCAO. Pedir so um
        # "status_code" qualquer casava com o `if r.status_code == 200` que
        # envolve este bloco - e ai qualquer mutacao aqui dentro passava.
        olha_a_promocao = any(
            isinstance(x, ast.Attribute) and x.attr == "status_code"
            and isinstance(x.value, ast.Name) and x.value.id == "r_patch"
            for x in ast.walk(cond))
        if not olha_a_promocao or not isinstance(cond, ast.Compare):
            continue
        if any(isinstance(x, ast.Raise) for x in ast.walk(no)):
            return True
    return False

checar("se a promocao falhar, nada e registrado",
       _barra_promocao_falha(_fn_pub["publicar_release"]), True)

_src_main = ast.get_source_segment(_fonte_pub, _fn_pub["main"])
checar("existe a opcao --teste", "\"--teste\"" in _src_main, True)
checar("o modo teste e repassado a publicacao", "teste=args.teste" in _src_main, True)

# A gravacao em app_versoes tem de ficar DEPOIS de um return guardado pela
# condicao `args.teste`. Procurar o texto "if args.teste:" nao basta: trocar
# a condicao por `if False:` deixa o texto parecido, o registro volta a
# acontecer no modo teste e o time inteiro recebe a versao em prova. Por
# isso aqui se olha a arvore, e nao a letra.
def _sai_cedo_no_modo_teste(no_main):
    for no in ast.walk(no_main):
        if not isinstance(no, ast.If):
            continue
        cond = no.test
        olha_args_teste = (
            isinstance(cond, ast.Attribute) and cond.attr == "teste"
            and isinstance(cond.value, ast.Name) and cond.value.id == "args")
        if not olha_args_teste:
            continue
        if any(isinstance(x, ast.Return) for x in ast.walk(no)):
            return True
    return False

checar("o modo teste sai por um return guardado por args.teste",
       _sai_cedo_no_modo_teste(_fn_pub["main"]), True)

# E o registro nao pode estar dentro desse mesmo if.
def _registro_fora_do_if_de_teste(no_main):
    dentro = False
    for no in ast.walk(no_main):
        if isinstance(no, ast.If):
            cond = no.test
            if (isinstance(cond, ast.Attribute) and cond.attr == "teste"
                    and isinstance(cond.value, ast.Name) and cond.value.id == "args"):
                trecho = ast.unparse(no)
                if "app_versoes" in trecho:
                    dentro = True
    return not dentro

checar("e o registro da versao fica fora desse if",
       _registro_fora_do_if_de_teste(_fn_pub["main"]), True)
checar("e avisa que o time nao sera atualizado",
       "NAO foi registrada" in _src_main, True)

print("contatos: a edicao chega ao banco em TODAS as grafias")
# Relatado em 29/12/2026: "alguns emails novos nao sao copiados no
# transportador; remocoes tambem nao sao replicadas 100%". A tela de contatos
# lista GRUPOS: editar "Ally Transportes" grava a mesma lista em todas as
# grafias do grupo no cache local. Mas o envio ao banco mandava so a grafia
# selecionada. Como a sincronizacao seguinte adota o cadastro remoto INTEIRO,
# as demais grafias voltavam ao valor antigo - o e-mail novo sumia, e o
# endereco removido ressuscitava. No cadastro de hoje sao 44 grupos com mais
# de uma grafia, de 197: o problema aparecia o tempo todo.
_salvar = corpo_metodo("salvar_contato_transp")
checar("o envio global leva todas as grafias do grupo",
       "migrar_transportadoras(" in _salvar and "for alvo in alvos" in _salvar,
       True)
checar("e nao mais uma grafia so",
       "salvar_transportadora(nm, clean_emails)" in _salvar, False)
checar("a falha de envio vira pendencia, nao silencio",
       "_registrar_pendencia_contato" in _salvar, True)

print()
print("contatos: a quebra de linha separa, nao gruda")
# A caixa e montada com ";\n" entre os contatos, e a ultima linha fica sem o
# ponto e virgula. Lendo com .replace("\n", "") o endereco digitado numa linha
# nova colava no anterior: "sac@x.com" + "novo@x.com" -> "sac@xcomnovo@x.com".
# O contato novo nao chegava a ninguem E o que ja funcionava parava de
# funcionar, tudo com a tela dizendo "Salvo e sincronizado".
import cadastro_transportadoras as _cadt

_na_caixa = "cob@acme.invalido;\nsac@acme.invalido"       # como a tela mostra
_editado = _na_caixa + "\nnovo@acme.invalido"              # Enter + digitar
_gravado = _cadt.juntar(_cadt.enderecos(_editado))
checar("os tres enderecos sobrevivem",
       _gravado.split(";"),
       ["cob@acme.invalido", "sac@acme.invalido", "novo@acme.invalido"])
checar("nenhum endereco grudado", "acme.invalidonovo" in _gravado, False)
# O que importa e a LEITURA da caixa, nao o comentario que explica o defeito:
# a busca por 'replace' solta encontraria o proprio texto que documenta o bug.
for _nome_m in ("salvar_contato_transp", "salvar_contato_time",
                "salvar_contato_financeiro"):
    _corpo = corpo_metodo(_nome_m)
    checar(f"{_nome_m}: a caixa nao e lida apagando a quebra de linha",
           'get("0.0", "end").replace("\\n", "")' in _corpo, False)
    checar(f"{_nome_m}: e sim pelo separador que trata ';', ',' e '\\n'",
           "cad_transp.enderecos(" in _corpo, True)

print()
print("contatos por unidade: nao gravar na linha de outra empresa")
# resolver() devolve o melhor candidato no ultimo return MESMO quando recusa o
# casamento (nota abaixo de 0.85 ou empate). _entrada_unidade usava esse nome
# sem olhar a nota: editar "EDUAL OPERADOR LOGISTICO" na BA gravava os
# e-mails na linha da LOGCHIO OPERADOR LOGISTICO (nota 0.33). O contato sumia
# de onde foi digitado e passava a valer para outra empresa.
_ns_eu = {"imp_transp": imp}
exec(compile(ast.Module(body=[_METODOS_APP["_entrada_unidade"]], type_ignores=[]),
             "<eu>", "exec"), _ns_eu)


class _AppUnidade:
    _entrada_unidade = _ns_eu["_entrada_unidade"]

    def __init__(self, por_unidade):
        self.dados_transportadoras_unidade = por_unidade
        self.indice_transp_unidade = imp.construir_indice(por_unidade)


_app_u = _AppUnidade({"BA": {"LOGCHIO OPERADOR LOGISTICO LTDA": "x@logchio.invalido"}})
checar("nome de outra empresa com nota baixa e recusado",
       _app_u._entrada_unidade("EDUAL OPERADOR LOGISTICO LTDA", "BA"), None)
checar("a grafia identica continua sendo reaproveitada",
       _app_u._entrada_unidade("LOGCHIO OPERADOR LOGISTICO LTDA", "BA"),
       "LOGCHIO OPERADOR LOGISTICO LTDA")
_app_u2 = _AppUnidade({"SP": {"Braspress Transportes Urgentes Ltda": "a@b.invalido"}})
checar("e o casamento forte (mesmo nucleo) tambem",
       _app_u2._entrada_unidade("BRASPRESS TRANSPORTES", "SP"),
       "Braspress Transportes Urgentes Ltda")

print()
print("indice por unidade: duas grafias na mesma filial somam, nao se apagam")
# mapa[normalizar_nome(nome)] sobrescrevia: a segunda grafia apagava os
# contatos da primeira, e qual sobrevivia dependia da ordem do dicionario.
_ind = imp.construir_indice(
    {"SP": {"Alfa Transportes": "a@alfa.invalido",
            "ALFA TRANSPORTES": "b@alfa.invalido;a@alfa.invalido"}})
_em, _cas, _cf = imp.resolver("Alfa Transportes", "SP", _ind)
checar("os contatos das duas grafias entram",
       _em, ["a@alfa.invalido", "b@alfa.invalido"])
checar("sem repetir ninguem", len(_em), len(set(_em)))

print()
print("backup: a copia do cadastro global nao se autodestroi")
# base='db_transportadoras' e o padrao 'db_transportadoras_*.json' casava
# tambem 'db_transportadoras_unidade_<carimbo>.json' - um nome e prefixo do
# outro. Como o digito do carimbo vem antes do 'u', as copias do cadastro
# global ficavam na cabeca da lista e eram as primeiras apagadas. A pasta
# tinha 10 copias do arquivo por unidade e NENHUMA do global.
import glob as _glob
import re as _re

_tmp_bk = _tempfile.mkdtemp()
for _i in range(12):
    for _b in ("db_transportadoras", "db_transportadoras_unidade"):
        open(_os.path.join(_tmp_bk, f"{_b}_2026122{_i%10}_1200{_i:02d}_000.json"),
             "w").write("{}")


def _antigos(base):
    """A mesma selecao que _backup_seguranca faz hoje."""
    padrao = _os.path.join(_tmp_bk, f"{base}_[0-9]*_[0-9]*_[0-9]*.json")
    marca = _re.compile(_re.escape(base) + r"_\d{8}_\d{6}_\d{3}\.json$")
    return sorted(c for c in _glob.glob(padrao)
                  if marca.match(_os.path.basename(c)))


checar("o padrao do global so pega o global",
       all("unidade" not in _os.path.basename(c)
           for c in _antigos("db_transportadoras")), True)
checar("e pega todos os dele", len(_antigos("db_transportadoras")), 12)
checar("o padrao do por-unidade pega so os dele",
       len(_antigos("db_transportadoras_unidade")), 12)
checar("_backup_seguranca usa o padrao com carimbo",
       "[0-9]*_[0-9]*_[0-9]*" in corpo_metodo("_backup_seguranca"), True)
_shutil_rm = __import__("shutil").rmtree
_shutil_rm(_tmp_bk, ignore_errors=True)

print()
print("leitura paginada: lote curto nao e fim de tabela")
# page_size=1000 so funcionava porque coincide com o 'Max rows' padrao do
# Supabase. Com o teto em 500, o PRIMEIRO lote ja vinha curto, a leitura
# parava ali e o app gravava a lista truncada por cima do cache - contatos
# sumiam em silencio.
import supabase_sync as _ss


class _SyncFalso(_ss.SupabaseSync):
    """Servidor de mentira que respeita um teto de linhas por resposta."""

    def __init__(self, total, teto, conta=True):
        self.total, self.teto, self.conta = total, teto, conta
        self.chamadas = 0
        self.url, self.key = "http://x.invalido", "k"
        self.timeout = (1, 1)
        self.online, self.last_error = True, ""
        self.ultimo_total = None

    def _request(self, method, tabela, params=None, json_body=None,
                 extra_headers=None):
        self.chamadas += 1
        faixa = (extra_headers or {}).get("Range", "0-999")
        ini, fim = (int(x) for x in faixa.split("-"))
        # O PostgREST entrega no maximo 'teto' linhas, por mais que se peca.
        linhas = [{"nome": f"T{i}"}
                  for i in range(ini, min(fim + 1, ini + self.teto, self.total))]
        # Com count=exact ele informa o total no Content-Range.
        self.ultimo_total = self.total if self.conta else None
        return linhas


checar("o total e lido do Content-Range",
       _ss.SupabaseSync._total_do_range("0-999/1200"), 1200)
checar("e '*' (servidor que nao contou) vira None",
       _ss.SupabaseSync._total_do_range("0-999/*"), None)

_s = _SyncFalso(total=1200, teto=500)
checar("le a tabela inteira mesmo com o teto abaixo do lote pedido",
       len(_s._get_paginado("transportadoras", "nome")), 1200)
_s2 = _SyncFalso(total=30, teto=1000)
checar("tabela menor que a pagina se resolve numa requisicao so",
       (len(_s2._get_paginado("transportadoras", "nome")), _s2.chamadas),
       (30, 1))
# Servidor que nao conta: resta o criterio antigo, e ele nao pode travar.
_s3 = _SyncFalso(total=30, teto=1000, conta=False)
checar("sem contagem, a leitura ainda termina",
       len(_s3._get_paginado("transportadoras", "nome")), 30)

print()
print("fila de pendencias: edicao offline nao se perde")
# A sincronizacao adota o cadastro do banco inteiro. Sem fila, o que fosse
# salvo com o Supabase fora do ar era revertido sem aviso - e a tela ainda
# dizia "Salvo Localmente", prometendo uma persistencia que nao existia.
checar("a sincronizacao sobe as pendencias antes de ler",
       _sinc.index("_enviar_pendencias_contatos()")
       < _sinc.index("carregar_transportadoras()"), True)
checar("e reaplica o que nao subiu, para a tela nao voltar atras",
       "_reaplicar_pendencias_contatos()" in _sinc, True)
checar("config_app (e-mails das filiais) tem backup antes de ser trocado",
       "_backup_seguranca(ARQUIVO_CONFIG_APP" in _sinc, True)
checar("o retorno deixa de ser sucesso quando alguma subida falhou",
       "not falhou_subida" in _sinc, True)
_norm = corpo_metodo("_normalizar_pendencias")
checar("a fila tem as quatro gavetas",
       all(g in _norm for g in ("global", "unidade", "times", "config_app")),
       True)

print()
print("copia da cobranca: o campo nao congela mais o cadastro")
# O campo era pre-preenchido com o time da filial. Como a copia e a UNIAO do
# cadastro (lido no envio) com o texto do campo, quem fosse REMOVIDO da Gestao
# de Contatos continuava em copia: seu endereco seguia escrito no campo. E
# numa carga de varias unidades o time da primeira filial entrava em copia no
# e-mail de todas as outras.
checar("acao_upload nao pre-preenche a copia",
       "entry_cc.insert" in corpo_metodo("acao_upload"), False)
checar("a tela do painel tambem nao",
       "entry_cc.insert" in corpo_metodo("show_painel"), False)
checar("nem a de XML",
       "entry_cc_xml.insert" in corpo_metodo("acao_upload_xml"), False)
checar("mas puxar o time de outra filial continua existindo",
       "entry_cc.insert" in corpo_metodo("_mostrar_time_da_filial"), True)

print()
print("copia: campo de tela ja destruida nao derruba o disparo")
# Trocar de tela destroi os widgets do Painel, mas o atributo do app continua
# apontando para o objeto morto e hasattr segue dizendo que sim. Ler dele
# levanta erro no MEIO do laco de envio: o disparo preventivo inteiro morria
# sem mandar nada. O cartao financeiro ja checava winfo_exists.
_morto = _AppCopia("time@fotus.invalido", digitado="extra@fotus.invalido")
_morto.entry_cc._vivo = False
checar("o disparo continua, usando so o cadastro",
       _morto.copia_da_cobranca(), "time@fotus.invalido")
_vivo = _AppCopia("time@fotus.invalido", digitado="extra@fotus.invalido")
checar("e com a tela montada o campo continua somando",
       sorted(_vivo.copia_da_cobranca().split(";")),
       ["extra@fotus.invalido", "time@fotus.invalido"])
for _m in ("copia_da_cobranca", "copia_da_cobranca_xml"):
    checar(f"{_m} checa se o widget existe",
           "winfo_exists()" in corpo_metodo(_m), True)

print()
print("parametrizacao: destinatario e copia saem da MESMA filial")
# A copia ja saia pelo seletor da tela; o destinatario caia em filial_atual,
# a filial da planilha aberta no Painel. Com duas filiais em jogo, a cobranca
# ia para o contato de uma e a copia para o time da outra.
_env_par = corpo_metodo("_enviar_parametrizacao")
checar("o destinatario usa a filial da tela",
       "_filial_da_parametrizacao()" in _env_par, True)
checar("e nao mais a chamada sem filial",
       "emails_da_transportadora(transportadora)" in _env_par, False)
checar("'Nenhum' vira None, para cair no cadastro global",
       "self.SEM_FILIAL" in corpo_metodo("_filial_da_parametrizacao"), True)

print()
print("cadastro: grafias que levam a contatos diferentes sao denunciadas")
# O disparo resolve o cadastro global pela grafia que veio NA CARGA. Se a
# grafia irma tiver outra lista, o e-mail sai para a lista antiga e quem
# editou jura que salvou - porque salvou mesmo, na outra grafia. Unir na
# marra mandaria cobranca para a caixa errada, entao o app so avisa.
_ns_div = {"cad_transp": _cadt, "imp_transp": imp}
exec(compile(ast.Module(body=[_METODOS_APP["_avisar_grafias_divergentes"]],
                        type_ignores=[]), "<div>", "exec"), _ns_div)


class _AppDiv:
    _avisar_grafias_divergentes = _ns_div["_avisar_grafias_divergentes"]

    def __init__(self, dados):
        self.dados_transportadoras = dados
        self.linhas = []

    def log(self, msg):
        self.linhas.append(msg)


_d1 = _AppDiv({"Alfa Transportes": "x@alfa.invalido",
               "ALFA TRANSPORTES": "x@alfa.invalido;y@alfa.invalido"})
checar("duas listas diferentes na mesma empresa viram aviso",
       _d1._avisar_grafias_divergentes(), 1)
checar("e o aviso diz onde resolver",
       any("Unificar nomes semelhantes" in l for l in _d1.linhas), True)

# So a ordem e o separador mudando NAO e divergencia: tratar_emails ja
# normaliza isso no envio, e um alarme falso por semana ensina a ignorar.
_d2 = _AppDiv({"Alfa Transportes": "a@x.invalido,b@x.invalido",
               "ALFA TRANSPORTES": "b@x.invalido;a@x.invalido"})
checar("ordem e separador diferentes nao alarmam",
       _d2._avisar_grafias_divergentes(), 0)
# Grafia vazia ao lado de uma preenchida nao e conflito: o disparo ja procura
# a irma que tem contato.
_d3 = _AppDiv({"Alfa Transportes": "", "ALFA TRANSPORTES": "a@x.invalido"})
checar("grafia vazia ao lado de preenchida nao alarma",
       _d3._avisar_grafias_divergentes(), 0)
_d4 = _AppDiv({"Alfa": _cadt.DESTINO_UNIDADE, "ALFA": "a@x.invalido"})
checar("cobrar a unidade x contato externo e divergencia de verdade",
       _d4._avisar_grafias_divergentes(), 1)
checar("a sincronizacao chama o aviso",
       "_avisar_grafias_divergentes()" in _sinc, True)

print()
print("de ponta a ponta: salvar, sincronizar e o e-mail sair certo")
# Os tres sintomas do relato, simulados contra um banco de mentira:
#   1) e-mail NOVO nao e copiado no transportador;
#   2) REMOCAO nao e replicada;
#   3) salvar com o banco fora do ar e perder a edicao na sincronizacao.
# O gargalo era sempre o mesmo: a tela grava TODAS as grafias do grupo no
# cache local, mas mandava uma so ao banco - e a sincronizacao adota o banco
# inteiro por cima do cache.
_METODOS_FLUXO = ("salvar_contato_transp", "_entrada_unidade",
                  "emails_da_transportadora", "emails_do_time", "tratar_emails",
                  "sigla_filial", "recarregar_indice_unidade",
                  "invalidar_grupos_transp", "grupos_transportadoras",
                  "_grupo_de", "_registrar_pendencia_contato",
                  "_baixar_pendencia_contato", "_enviar_pendencias_contatos",
                  "_reaplicar_pendencias_contatos", "_ha_pendencias_contatos",
                  "_normalizar_pendencias", "_avisar_grafias_divergentes")


class _MsgFalso:
    """messagebox que so anota, sem abrir janela."""
    def __init__(self):
        self.ditos = []

    def showinfo(self, t, m, **k):
        self.ditos.append(("info", t, m))

    def showwarning(self, t, m, **k):
        self.ditos.append(("aviso", t, m))

    def showerror(self, t, m, **k):
        self.ditos.append(("erro", t, m))


_msg = _MsgFalso()
_ns_fluxo = {"cad_transp": _cadt, "imp_transp": imp, "messagebox": _msg,
             "ARQUIVO_DB": "<db>", "ARQUIVO_DB_UNIDADE": "<dbu>",
             "ARQUIVO_PENDENCIAS": "<pend>", "ESCOPO_GLOBAL": "Global (todas)",
             "SIGLAS_TIMES": ("SP", "ES")}
exec(compile(ast.Module(body=[_METODOS_APP[m] for m in _METODOS_FLUXO],
                        type_ignores=[]), "<fluxo>", "exec"), _ns_fluxo)


class _BancoFalso:
    """Tabela transportadoras: chave literal, sem DELETE, como no Supabase."""
    def __init__(self, no_ar=True):
        self.linhas = {}
        self.no_ar = no_ar

    def is_configured(self):
        return True

    def migrar_transportadoras(self, dados):
        if not self.no_ar:
            return False
        self.linhas.update({str(k).strip(): str(v or "").strip()
                            for k, v in dados.items()})
        return True

    def salvar_transportadora_unidade(self, nome, filial, emails):
        return self.no_ar

    def migrar_transportadoras_unidade(self, dados):
        return self.no_ar

    def migrar_config_times(self, dados):
        return self.no_ar

    def salvar_config_app(self, c, v):
        return self.no_ar

    def carregar_transportadoras(self):
        return dict(self.linhas) if self.no_ar else None

    last_error = "banco fora do ar"


class _Campo:
    def __init__(self, t=""):
        self.t = t

    def get(self, *a):
        return self.t

    def cget(self, _):
        return self.t

    def delete(self, *a):
        self.t = ""

    def insert(self, _p, t):
        self.t = t

    def configure(self, **k):
        pass


class _Var:
    def __init__(self, v):
        self.v = v

    def get(self):
        return self.v

    def set(self, v):
        self.v = v


class _AppFluxo:
    DESTINO_TIME = "Time da unidade remetente"
    DESTINO_CONTATOS = "Contatos"
    for _n in _METODOS_FLUXO:
        locals()[_n] = _ns_fluxo[_n]
    _normalizar_pendencias = staticmethod(_ns_fluxo["_normalizar_pendencias"])
    del _n

    def __init__(self, cadastro, banco):
        self.dados_transportadoras = dict(cadastro)
        self.dados_transportadoras_unidade = {}
        self.indice_transp_unidade = {}
        self.config_times = {"SP": "time.sp@fotus.invalido"}
        self.supabase = banco
        self.pendencias_contatos = self._normalizar_pendencias({})
        self._grupos_transp = None
        self.filial_atual = "SP - Sao Paulo"
        self.lbl_sel_transp = _Campo()
        self.txt_email_transp = _Campo()
        self.var_destino_transp = _Var(self.DESTINO_CONTATOS)
        self.var_escopo_transp = _Var("Global (todas)")
        self.linhas = []

    def salvar_json(self, *_a):
        pass

    def log(self, m):
        self.linhas.append(m)

    def _atualizar_status_supabase(self):
        pass

    def editar(self, nome, texto):
        """O que a pessoa faz na tela: escolher a empresa e digitar a lista."""
        self.lbl_sel_transp.t = nome
        self.txt_email_transp.t = texto
        self.salvar_contato_transp()

    def sincronizar(self):
        """O miolo da sincronizacao: sobe o pendente e adota o banco."""
        self._enviar_pendencias_contatos()
        remoto = self.supabase.carregar_transportadoras()
        if remoto is not None and remoto:
            self.dados_transportadoras = remoto
            self.invalidar_grupos_transp()
        self._reaplicar_pendencias_contatos()


# As duas grafias da mesma empresa, como estao no cadastro real: uma com
# contato, a outra vazia.
_CAD = {"Alfa Transportes": "cob@alfa.invalido", "ALFA TRANSPORTES": ""}
_banco = _BancoFalso()
_banco.linhas = dict(_CAD)

# --- 1) o e-mail novo ---
_app = _AppFluxo(_CAD, _banco)
_app.editar("Alfa Transportes", "cob@alfa.invalido;\nnovo@alfa.invalido")
checar("o e-mail novo chega ao banco na grafia editada",
       "novo@alfa.invalido" in _banco.linhas["Alfa Transportes"], True)
checar("E TAMBEM na grafia irma",
       "novo@alfa.invalido" in _banco.linhas["ALFA TRANSPORTES"], True)
_app.sincronizar()
checar("sobrevive a sincronizacao",
       "novo@alfa.invalido" in _app.dados_transportadoras["Alfa Transportes"], True)
checar("e o disparo usa a lista nova, venha a carga na grafia que vier",
       "novo@alfa.invalido" in _app.emails_da_transportadora("ALFA TRANSPORTES"),
       True)

# --- 2) a remocao ---
_app.editar("Alfa Transportes", "cob@alfa.invalido")
_app.sincronizar()
checar("o endereco removido sai do banco nas duas grafias",
       any("novo@alfa.invalido" in v for v in _banco.linhas.values()), False)
checar("e nao volta na sincronizacao",
       "novo@alfa.invalido" in _app.emails_da_transportadora("Alfa Transportes"),
       False)
checar("e o disparo tambem nao o usa mais",
       _app.emails_da_transportadora("ALFA TRANSPORTES"), "cob@alfa.invalido")

# --- 3) salvar com o banco fora do ar ---
_banco_off = _BancoFalso(no_ar=False)
_banco_off.linhas = dict(_CAD)
_app2 = _AppFluxo(_CAD, _banco_off)
_app2.editar("Alfa Transportes", "cob@alfa.invalido;offline@alfa.invalido")
checar("a tela avisa que so deu para salvar aqui",
       any(t == "aviso" for t, _, _ in _msg.ditos), True)
checar("e promete que a alteracao nao se perde",
       any("não será perdida" in m for _, _, m in _msg.ditos), True)
checar("a edicao fica na fila", _app2._ha_pendencias_contatos(), True)
# A rede volta.
_banco_off.no_ar = True
_app2.sincronizar()
checar("ao voltar, a edicao sobe sozinha",
       "offline@alfa.invalido" in _banco_off.linhas["Alfa Transportes"], True)
checar("nas duas grafias",
       "offline@alfa.invalido" in _banco_off.linhas["ALFA TRANSPORTES"], True)
checar("a fila esvazia", _app2._ha_pendencias_contatos(), False)
checar("e o disparo ja sai com ela",
       "offline@alfa.invalido" in _app2.emails_da_transportadora("Alfa Transportes"),
       True)

print()
print("subida ao banco: manda o que mudou, nao o cache inteiro")
# migrar_transportadoras faz upsert de TUDO que recebe, inclusive das grafias
# com e-mail vazio. Enviando o cache inteiro, esta maquina reescrevia o banco
# a cada importacao/unificacao e apagava la o contato que outra tinha acabado
# de cadastrar - uma remocao que ninguem pediu.
_imp_cont = corpo_metodo("acao_importar_planilha_contatos")
checar("a importacao envia so as grafias tocadas",
       "migrar_transportadoras(tocados_global)" in _imp_cont, True)
checar("e so as unidades tocadas",
       "migrar_transportadoras_unidade(tocados_unidade)" in _imp_cont, True)
checar("e nao mais o dicionario inteiro",
       "migrar_transportadoras(self.dados_transportadoras)" in _imp_cont, False)
checar("falha na importacao vai para a fila",
       "_registrar_pendencia_contato" in _imp_cont, True)
_unif = corpo_metodo("_aplicar_unificacoes")
checar("a unificacao envia so as grafias unificadas",
       "migrar_transportadoras(mudancas)" in _unif, True)
checar("e nao o cadastro inteiro",
       "migrar_transportadoras(self.dados_transportadoras)" in _unif, False)

print()
print("semeadura de banco vazio nao entope a fila de edicoes")
# A fila guarda EDICOES. Despejar nela as centenas de linhas do cache tornaria
# esta maquina a dona do banco, reescrevendo tudo a cada sincronizacao. A
# semeadura se repete sozinha: a condicao que a dispara (banco vazio) continua
# valendo na volta seguinte.
_semeia = _sinc[_sinc.index("carregar_transportadoras()"):]
checar("a semeadura do global nao enfileira o cache",
       "for nome, emails in self.dados_transportadoras.items()" in _semeia, False)
checar("a semeadura por unidade tambem nao",
       "_registrar_pendencia_contato(\"unidade\", nm_u" in _semeia, False)
checar("mas a falha continua marcada", _semeia.count("falhou_subida = True") >= 3, True)

print()
print("faturamento: a falha do primeiro endereco nao abandona o segundo")
# O break abortava o laco na primeira falha, entao a segunda chave (o endereco
# de EDI) nao chegava a ser TENTADA - e a fila so guarda o que falhou de fato.
# A sincronizacao seguinte entao desfazia o cadastro em silencio.
_salvar_fat2 = corpo_metodo("salvar_contato_faturamento")
checar("as duas chaves sao sempre tentadas",
       "falharam = [chave for chave, valor in pares" in _salvar_fat2, True)
# Pelo ast, nao pelo texto: a palavra "break" aparece no comentario que
# explica o defeito, e a busca crua encontraria a si mesma.
checar("sem break no meio do laco",
       any(isinstance(no, ast.Break)
           for no in ast.walk(_METODOS_APP["salvar_contato_faturamento"])),
       False)
checar("e o aviso promete que a alteracao nao se perde",
       "perdido" in _salvar_fat2, True)

print()
if _falhas:
    print(f"{len(_falhas)} FALHA(S): " + "; ".join(_falhas))
    sys.exit(1)
print("Todos os testes passaram.")
