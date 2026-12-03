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


def montar_script_troca(pasta_atual, pasta_nova, nome_exe, pid=None, pasta_script=None):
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

    conteudo = f"""@echo off
chcp 65001 >nul
title Atualizando RPA Disparo de Emails LOG

set "PASTA={pasta_atual}"
set "NOVA={pasta_nova}"
set "ANTERIOR={pasta_atual}.anterior"
set "EXE={pasta_atual}\\{nome_exe}"
set "PID={pid}"

echo Aguardando o aplicativo fechar...
set TENTATIVA=0

:esperar
set /a TENTATIVA+=1
if %TENTATIVA% GTR 90 goto trocar
tasklist /FI "PID eq %PID%" /NH 2>nul | find "%PID%" >nul
if errorlevel 1 goto trocar
timeout /t 1 /nobreak >nul
goto esperar

:trocar
echo Instalando a versao nova...
set TROCA=0

:tentar
set /a TROCA+=1
rmdir /s /q "%ANTERIOR%" >nul 2>&1
move /y "%PASTA%" "%ANTERIOR%" >nul 2>&1
if not errorlevel 1 goto instalar
if %TROCA% GEQ 15 goto falhou
timeout /t 2 /nobreak >nul
goto tentar

:instalar
move /y "%NOVA%" "%PASTA%" >nul 2>&1
if errorlevel 1 goto restaurar

echo Pronto. Reabrindo...
start "" "%EXE%"

set LIMPEZA=0
:limpar
if not exist "%ANTERIOR%" goto fim
set /a LIMPEZA+=1
rmdir /s /q "%ANTERIOR%" >nul 2>&1
if not exist "%ANTERIOR%" goto fim
if %LIMPEZA% GEQ 10 goto fim
timeout /t 1 /nobreak >nul
goto limpar

:restaurar
echo Falha ao instalar a versao nova. Restaurando a anterior...
move /y "%ANTERIOR%" "%PASTA%" >nul 2>&1
start "" "%EXE%"
goto fim

:falhou
echo Nao foi possivel atualizar: o aplicativo continua aberto.
echo Feche o RPA e execute este arquivo novamente.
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
    """
    CREATE_NEW_CONSOLE = 0x00000010
    CREATE_NEW_PROCESS_GROUP = 0x00000200
    subprocess.Popen(
        ["cmd", "/c", caminho_bat],
        creationflags=CREATE_NEW_CONSOLE | CREATE_NEW_PROCESS_GROUP,
        close_fds=True,
    )
