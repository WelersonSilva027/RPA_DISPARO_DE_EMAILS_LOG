"""
Atualizacao automatica do executavel.

Como funciona: a tabela app_versoes no Supabase guarda qual e a versao corrente,
a URL do instalador no Storage e o SHA-256 do arquivo. O app compara com a
propria versao na abertura e, havendo uma mais nova, baixa, confere o hash e
troca o executavel.

No Windows um .exe em execucao nao pode ser sobrescrito por ele mesmo. Por isso
a troca e feita por um .bat que o app dispara e abandona: o script espera o
processo encerrar, substitui o arquivo, reabre o app e se apaga.

O hash nao e detalhe: sem ele, um download truncado substituiria um app que
funciona por um que nao abre, e ninguem da logistica teria como voltar atras.

Este modulo nao depende de tkinter e pode ser testado isolado.
"""

import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

import requests

TIMEOUT_PADRAO = (10, 120)


def versao_tupla(texto):
    """"35.10.2" -> (35, 10, 2). Compara numero a numero, nao como texto.

    Sem isso "35.10" sairia como anterior a "35.9", que e o erro classico de
    comparar versao com <= de string.
    """
    numeros = re.findall(r"\d+", str(texto or ""))
    return tuple(int(n) for n in numeros) or (0,)


def ha_atualizacao(versao_atual, versao_remota):
    """True quando a remota e estritamente mais nova que a instalada."""
    if not versao_remota:
        return False
    return versao_tupla(versao_remota) > versao_tupla(versao_atual)


def executavel_atual():
    """Caminho do .exe em execucao, ou None rodando pelo codigo-fonte.

    Rodando pelo fonte nao ha binario a substituir, e tentar a troca
    sobrescreveria o python.exe do sistema.
    """
    if getattr(sys, "frozen", False):
        return os.path.abspath(sys.executable)
    return None


def sha256_arquivo(caminho, bloco=1024 * 1024):
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for pedaco in iter(lambda: f.read(bloco), b""):
            h.update(pedaco)
    return h.hexdigest()


def baixar(url, destino, sha256_esperado=None, progresso=None, timeout=TIMEOUT_PADRAO):
    """Baixa para um arquivo temporario, confere o hash e so entao move.

    Devolve (ok, mensagem). Escrever direto no destino deixaria um arquivo pela
    metade caso a rede caia no meio, e esse arquivo seria usado na troca.
    """
    pasta = os.path.dirname(os.path.abspath(destino)) or "."
    os.makedirs(pasta, exist_ok=True)

    temporario = None
    try:
        with requests.get(url, stream=True, timeout=timeout) as resp:
            resp.raise_for_status()
            total = int(resp.headers.get("Content-Length") or 0)
            baixado = 0

            fd, temporario = tempfile.mkstemp(suffix=".parcial", dir=pasta)
            with os.fdopen(fd, "wb") as saida:
                for pedaco in resp.iter_content(chunk_size=256 * 1024):
                    if not pedaco:
                        continue
                    saida.write(pedaco)
                    baixado += len(pedaco)
                    if progresso:
                        progresso(baixado, total)

        if total and baixado != total:
            raise IOError(f"download incompleto: {baixado} de {total} bytes")

        if sha256_esperado:
            obtido = sha256_arquivo(temporario)
            if obtido.lower() != str(sha256_esperado).lower():
                raise IOError(
                    "arquivo baixado nao confere com o publicado "
                    f"(esperado {str(sha256_esperado)[:12]}..., obtido {obtido[:12]}...)"
                )

        if os.path.exists(destino):
            os.remove(destino)
        os.replace(temporario, destino)
        temporario = None
        return True, destino

    except Exception as e:
        return False, str(e)

    finally:
        if temporario and os.path.exists(temporario):
            try:
                os.remove(temporario)
            except OSError:
                pass


def caminho_windows(p):
    """Caminho absoluto com barras invertidas.

    O cmd.exe trata "/" como inicio de switch, entao um caminho com barra
    normal faz copy e move falharem silenciosamente. Misturar separadores -
    "C:/pasta/sub\\arquivo.exe" - e o bastante para quebrar a troca.
    """
    return os.path.normpath(os.path.abspath(p)).replace("/", "\\")


def pasta_do_app():
    """Pasta que contem o executavel, ou None rodando pelo codigo-fonte.

    E ela que a atualizacao substitui por inteiro. Os dados do usuario nao
    moram aqui de proposito (ver caminhos.py), senao sumiriam a cada versao.
    """
    exe = executavel_atual()
    return os.path.dirname(exe) if exe else None


def extrair_zip(caminho_zip, destino):
    """Extrai o ZIP publicado e devolve a pasta do aplicativo dentro dele.

    Recusa entradas que escapem do destino. Um ZIP e um arquivo baixado da
    internet: sem essa checagem, um membro chamado ".." sobrescreveria
    arquivos fora da pasta de destino.
    """
    if os.path.exists(destino):
        shutil.rmtree(destino, ignore_errors=True)
    os.makedirs(destino, exist_ok=True)

    raiz = os.path.realpath(destino)
    with zipfile.ZipFile(caminho_zip) as z:
        for membro in z.namelist():
            alvo = os.path.realpath(os.path.join(destino, membro))
            if alvo != raiz and not alvo.startswith(raiz + os.sep):
                raise IOError(f"entrada suspeita no pacote: {membro}")
        z.extractall(destino)

    # O ZIP traz uma pasta unica na raiz; e ela que vai para o lugar do app.
    itens = [os.path.join(destino, n) for n in os.listdir(destino)]
    pastas = [i for i in itens if os.path.isdir(i)]
    if len(pastas) == 1 and len(itens) == 1:
        return pastas[0]
    return destino


def montar_script_troca(pasta_atual, pasta_nova, nome_exe, pid=None, pasta_script=None,
                        pasta_extracao=None):
    """Gera o .bat que substitui a pasta do aplicativo depois que ele fecha.

    O script fica na pasta ACIMA da instalacao, nunca dentro dela: o cmd mantem
    o .bat aberto enquanto executa, e ele seria renomeado junto com a pasta que
    esta substituindo.

    A espera e por PID, nao por nome: o tasklist corta o nome da imagem em 25
    caracteres e "RPA_DISPARO_DE_EMAILS_LOG.exe" nao aparece inteiro, entao
    filtrar por nome nunca casaria.

    A troca e por renomeacao, tentada varias vezes. O Windows so deixa renomear
    a pasta depois que nenhum arquivo dela esta em uso, e um app recem-fechado
    pode segurar o executavel por alguns instantes. Renomear primeiro deixa o
    nome livre e preserva a versao anterior para restaurar, caso a instalacao
    falhe no meio.
    """
    pasta_atual = caminho_windows(pasta_atual)
    pasta_nova = caminho_windows(pasta_nova)
    acima = pasta_script or os.path.dirname(pasta_atual)
    caminho_bat = os.path.join(caminho_windows(acima), "_atualizar_rpa.bat")
    pid = int(pid) if pid else os.getpid()

    # A pasta onde o pacote foi extraido vira uma casca vazia depois que a
    # versao nova sai de dentro dela, e ficava para tras na pasta do usuario.
    # O script a apaga no fim, mas so depois de provar que ela nao contem o
    # aplicativo: quando o zip nao traz pasta de topo, extrair_zip devolve a
    # propria pasta de extracao, e um rmdir ali levaria junto a instalacao que
    # acabou de ser feita - ou, se alguem informar a pasta de cima, tudo.
    extracao = caminho_windows(pasta_extracao) if pasta_extracao else ""
    if extracao:
        raiz = extracao.rstrip("\\").lower() + "\\"
        instalacao = pasta_atual.rstrip("\\").lower() + "\\"
        # A versao nova estar dentro dela e o caso normal e esperado: quando o
        # rmdir roda, ela ja foi movida para fora. O que nao pode e a extracao
        # ser a propria versao nova, nem conter a pasta do aplicativo.
        if raiz == pasta_nova.rstrip("\\").lower() + "\\" or instalacao.startswith(raiz):
            extracao = ""

    conteudo = f"""@echo off
chcp 65001 >nul
title Atualizando RPA Disparo de Emails LOG

rem O diretorio atual chega herdado do aplicativo e costuma ser a PROPRIA pasta
rem que este script vai renomear. O Windows nao renomeia uma pasta que e o
rem diretorio atual de algum processo, entao o move falhava com "em uso por
rem outro processo" nas 15 tentativas. Sair para a pasta de cima, onde este
rem .bat esta, solta a pasta antes da primeira tentativa.
cd /d "%~dp0"

set "PASTA={pasta_atual}"
set "NOVA={pasta_nova}"
set "ANTERIOR={pasta_atual}.anterior"
set "EXE={pasta_atual}\\{nome_exe}"
set "PID={pid}"
set "EXTRACAO={extracao}"
set "LOG=%~dp0_atualizacao.log"

rem tasklist, find e timeout sao chamados pelo caminho completo. Numa maquina
rem com Git ou utilitarios Unix no PATH, "find" e "timeout" resolvem para as
rem versoes GNU, que entendem outros parametros: a espera pelo aplicativo
rem terminaria na hora e a troca seria tentada com ele ainda aberto.
set "SYS=%SystemRoot%\\System32"

>>"%LOG%" echo [%DATE% %TIME%] inicio - pasta=%PASTA%

echo Aguardando o aplicativo fechar...
set TENTATIVA=0

:esperar
set /a TENTATIVA+=1
if %TENTATIVA% GTR 90 goto trocar
"%SYS%\\tasklist.exe" /FI "PID eq %PID%" /NH 2>nul | "%SYS%\\find.exe" "%PID%" >nul
if errorlevel 1 goto trocar
"%SYS%\\timeout.exe" /t 1 /nobreak >nul
goto esperar

:trocar
echo Instalando a versao nova...

rem Antes de tocar na instalacao que funciona, conferir que a versao nova
rem tem mesmo o executavel. Um antivirus que apague o arquivo recem-baixado
rem deixa a pasta no lugar, cheia de arquivos de apoio: sem esta guarda a
rem troca seguia e levava junto a unica copia boa que existia na maquina.
if not exist "%NOVA%\\{nome_exe}" goto semexe

set TROCA=0

:tentar
set /a TROCA+=1
rmdir /s /q "%ANTERIOR%" >nul 2>&1
move /y "%PASTA%" "%ANTERIOR%" >nul 2>&1
if not errorlevel 1 goto instalar
if %TROCA% GEQ 15 goto falhou
"%SYS%\\timeout.exe" /t 2 /nobreak >nul
goto tentar

:instalar
move /y "%NOVA%" "%PASTA%" >nul 2>&1
if errorlevel 1 goto restaurar

rem A mesma conferencia depois da troca: o antivirus pode remover o
rem executavel entre a verificacao acima e este ponto. Sem isto o script
rem seguia como se tivesse dado certo, o start falhava em silencio e a
rem limpeza apagava a versao anterior - o usuario ficava sem aplicativo.
if not exist "%EXE%" goto restaurar

>>"%LOG%" echo [%DATE% %TIME%] troca concluida, reabrindo
echo Pronto. Reabrindo...
start "" "%EXE%"

if defined EXTRACAO rmdir /s /q "%EXTRACAO%" >nul 2>&1

set LIMPEZA=0
:limpar
if not exist "%ANTERIOR%" goto fim
set /a LIMPEZA+=1
rmdir /s /q "%ANTERIOR%" >nul 2>&1
if not exist "%ANTERIOR%" goto fim
if %LIMPEZA% GEQ 10 goto fim
"%SYS%\\timeout.exe" /t 1 /nobreak >nul
goto limpar

:restaurar
>>"%LOG%" echo [%DATE% %TIME%] falha ao instalar a nova - restaurando a anterior
echo Falha ao instalar a versao nova. Restaurando a anterior...

rem Ha dois caminhos ate aqui. No primeiro o move nem aconteceu e a pasta
rem nao existe. No segundo ela existe com a versao nova sem executavel, e
rem precisa sair da frente - mas so quando a anterior esta ali para voltar,
rem senao um erro de disco deixaria a maquina sem nenhuma das duas.
if exist "%ANTERIOR%" if exist "%PASTA%" rmdir /s /q "%PASTA%" >nul 2>&1
move /y "%ANTERIOR%" "%PASTA%" >nul 2>&1
if not exist "%EXE%" goto semresgate

>>"%LOG%" echo [%DATE% %TIME%] versao anterior restaurada
echo A versao anterior foi restaurada e continua funcionando.
start "" "%EXE%"
goto fim

:semresgate
>>"%LOG%" echo [%DATE% %TIME%] NAO foi possivel restaurar - sem executavel
echo.
echo Nao foi possivel restaurar a versao anterior.
echo.
echo Se isto aconteceu logo apos a atualizacao, o antivirus provavelmente
echo removeu o executavel. Procure a TI antes de baixar de novo: baixar
echo outra vez sem liberar o aplicativo no antivirus repete o problema.
echo.
echo Registro desta atualizacao: %LOG%
echo.
pause
goto fim

:semexe
>>"%LOG%" echo [%DATE% %TIME%] versao nova sem executavel - instalacao cancelada
echo.
echo A versao baixada esta incompleta: o executavel nao veio junto.
echo Isso costuma ser o antivirus removendo o arquivo apos o download.
echo.
echo NADA foi alterado: a versao instalada continua no lugar e funcionando.
echo Fale com a TI para liberar o aplicativo no antivirus.
echo.

rem O pacote baixado esta incompleto e nao serve para nada - sao centenas
rem de MB. Nao ha evidencia a guardar: o arquivo que a TI quer examinar e
rem justamente o que sumiu. A instalacao nao foi tocada ate aqui.
if defined EXTRACAO rmdir /s /q "%EXTRACAO%" >nul 2>&1

pause
goto fim

:falhou
>>"%LOG%" echo [%DATE% %TIME%] nao foi possivel renomear a pasta em 15 tentativas
echo.
echo Nao foi possivel trocar a pasta: algo ainda esta usando o aplicativo.
echo A versao anterior continua instalada e funcionando.
echo.
echo Feche o RPA, feche as janelas abertas na pasta dele e execute
echo este arquivo novamente com um duplo clique.
echo.
pause

:fim
del "%~f0" >nul 2>&1
"""
    with open(caminho_bat, "w", encoding="utf-8") as f:
        f.write(conteudo)
    return caminho_bat


def disparar_troca(caminho_bat):
    """Inicia o script numa janela propria e devolve na hora.

    CREATE_NEW_CONSOLE, e nao DETACHED_PROCESS: sem console o "timeout" do cmd
    falha de imediato, as esperas do script evaporam e a troca e tentada antes
    de o aplicativo ter saido. Com console proprio as pausas funcionam, o
    script sobrevive ao app fechar e o usuario ainda ve o progresso.

    O diretorio de trabalho e o da pasta do .bat, nunca o do aplicativo: um
    processo filho herda o diretorio atual de quem o criou, e o cmd ficaria
    segurando justamente a pasta que precisa renomear.
    """
    CREATE_NEW_CONSOLE = 0x00000010
    CREATE_NEW_PROCESS_GROUP = 0x00000200
    subprocess.Popen(
        ["cmd", "/c", caminho_bat],
        cwd=os.path.dirname(os.path.abspath(caminho_bat)),
        creationflags=CREATE_NEW_CONSOLE | CREATE_NEW_PROCESS_GROUP,
        close_fds=True,
    )
