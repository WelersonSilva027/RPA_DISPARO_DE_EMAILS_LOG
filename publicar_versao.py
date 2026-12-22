"""
Publica uma nova versao do executavel para o time.

Publica o pacote como Release do GitHub e registra a linha correspondente em
app_versoes, no Supabase. A partir dai, todo app aberto nas maquinas do time
detecta a versao nova, baixa, confere o SHA-256 e se substitui sozinho.

Por que a Release, e nao o Storage do Supabase: o repositorio e publico, entao
o asset tem link direto, sem login e sem teto de 50 MB por arquivo. E o
endereco do download nao revela o projeto Supabase, que fica acessivel so a
quem recebe a URL e a chave por canal interno.

O time baixa sempre pelo mesmo endereco, que nunca muda:
    .../releases/latest/download/RPA_DISPARO_DE_EMAILS_LOG.zip

Ja a linha gravada em app_versoes aponta para a URL COM A TAG da versao. Essa
separacao e o que mantem o SHA-256 confiavel: se apontasse para "latest", a
publicacao seguinte trocaria o arquivo sob um hash ja registrado e toda
atualizacao em andamento seria recusada por divergencia.

Uso:
    python publicar_versao.py --notas "Correcao X e melhoria Y"

As duas credenciais saem do .env da pasta do projeto (que o .gitignore
mantem fora do repositorio):

    SUPABASE_SERVICE_KEY=<service_role key>
    GITHUB_TOKEN=<token com permissao de escrita em Releases>

Quem preferir pode exporta-las no terminal; o que ja estiver no ambiente
tem prioridade sobre o arquivo.

Por que a service_role key, e nao a do app: a chave que acompanha o executavel
tem permissao apenas de LEITURA em app_versoes e no bucket. Se ela pudesse
publicar, qualquer pessoa de posse do .exe conseguiria apontar a atualizacao
para um arquivo malicioso que o time inteiro executaria na abertura seguinte.
A chave de publicacao fica com quem faz o build, nunca dentro do app.

Rode com --dry-run para conferir tudo sem enviar nada.
"""

import argparse
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile

import requests

import atualizador

ARQUIVO_CFG = "db_supabase_config.json"
API_GITHUB = "https://api.github.com"
ENVIO_GITHUB = "https://uploads.github.com"
# Nome fixo, sempre apontando para a versao corrente. E o link que o time
# usa para instalar pela primeira vez e que fica publicado no README: se
# fosse versionado, quebraria a cada release.
NOME_ESTAVEL = "RPA_DISPARO_DE_EMAILS_LOG.zip"
PASTA_PADRAO = os.path.join("dist", "RPA_DISPARO_DE_EMAILS_LOG")


def ler_versao_do_fonte(caminho="app_logistica.py"):
    """Le VERSAO_APP do codigo, para o publicado nunca divergir do compilado."""
    with open(caminho, encoding="utf-8") as f:
        m = re.search(r'^VERSAO_APP\s*=\s*"([^"]+)"', f.read(), re.M)
    if not m:
        raise SystemExit("VERSAO_APP nao encontrada em app_logistica.py")
    return m.group(1)


def carregar_env(nome=".env"):
    """Preenche com o .env o que ainda nao estiver no ambiente.

    O que ja foi exportado no terminal manda: assim da para trocar uma
    credencial numa publicacao especifica sem editar o arquivo. Entre dois
    arquivos, o .env ao lado do script vence o do diretorio atual: ele e o
    que pertence a este repositorio.

    Aceita linhas "set X=..." e "export X=...". E assim que elas saem de um
    passo a passo de terminal colado dentro do arquivo, e sem essa limpeza a
    variavel passaria a se chamar "set X" e nunca seria encontrada.

    Devolve (arquivos lidos, nomes das chaves). Nunca os valores: eles so
    existem para ir no cabecalho da requisicao.
    """
    pastas = [os.path.abspath("."), os.path.dirname(os.path.abspath(__file__))]
    caminhos = []
    for pasta in pastas:
        caminho = os.path.join(pasta, nome)
        if os.path.isfile(caminho) and caminho not in caminhos:
            caminhos.append(caminho)

    valores = {}
    for caminho in caminhos:
        with open(caminho, encoding="utf-8") as f:
            for linha in f:
                linha = linha.strip()
                if not linha or linha.startswith("#"):
                    continue
                for prefixo in ("set ", "export "):
                    if linha.lower().startswith(prefixo):
                        linha = linha[len(prefixo):].lstrip()
                        break
                chave, igual, valor = linha.partition("=")
                chave = chave.strip()
                if not igual or not chave:
                    continue
                valores[chave] = valor.strip().strip('"').strip("'")

    for chave, valor in valores.items():
        os.environ.setdefault(chave, valor)
    return caminhos, sorted(valores)


def ler_url_projeto():
    if os.path.isfile(ARQUIVO_CFG):
        with open(ARQUIVO_CFG, encoding="utf-8") as f:
            cfg = json.load(f)
        url = str(cfg.get("url") or "").strip().rstrip("/")
        if url:
            return url
    url = os.environ.get("SUPABASE_URL", "").strip().rstrip("/")
    if not url:
        raise SystemExit("URL do Supabase nao encontrada (db_supabase_config.json ou SUPABASE_URL).")
    return url


def compactar(pasta):
    """Compacta a pasta do build num ZIP temporario, com o .exe por ULTIMO.

    O ZIP carrega a pasta inteira, com o nome dela na raiz: e assim que o
    aplicativo a extrai e a poe no lugar da instalacao anterior.

    A ORDEM das entradas importa, e nao e detalhe. O Explorer do Windows
    extrai na ordem em que o arquivo foi escrito, e o shutil.make_archive
    deixava o executavel como segunda entrada de 2090: um segundo depois de
    comecar a extracao o icone ja estava la, com o _internal ainda pela
    metade. Quem clicasse nele nesse intervalo recebia

        "O Windows nao pode acessar o dispositivo, caminho ou arquivo
         especificado."

    que e o que o Windows responde quando o executavel existe mas a DLL de
    que ele depende - python312.dll, entrada 77 - ainda nao foi gravada. A
    mensagem aponta para o .exe e nao diz nada sobre a DLL, entao parece
    arquivo corrompido ou bloqueio de antivirus, e nao e nem um nem outro.

    Escrito por ultimo, o .exe so aparece quando todo o resto ja esta em
    disco: ver o icone passa a significar que da para clicar.
    """
    pasta = os.path.abspath(pasta.rstrip("/").rstrip(os.sep))
    raiz, nome = os.path.dirname(pasta), os.path.basename(pasta)
    destino = os.path.join(tempfile.gettempdir(), f"{nome}_publicacao.zip")
    if os.path.exists(destino):
        os.remove(destino)

    itens = []
    for atual, _subpastas, arquivos in os.walk(pasta):
        for arquivo in arquivos:
            completo = os.path.join(atual, arquivo)
            interno = os.path.relpath(completo, raiz).replace(os.sep, "/")
            itens.append((completo, interno))

    # sort estavel: os .exe recebem chave 1 e vao para o fim; todo o resto
    # mantem a ordem natural da pasta.
    itens.sort(key=lambda par: par[1].lower().endswith(".exe"))

    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for completo, interno in itens:
            z.write(completo, interno)
    return destino


def repositorio_do_git():
    """Descobre owner/repo pelo remote, para nao fixar o endereco no codigo."""
    saida = subprocess.run(["git", "remote", "get-url", "origin"],
                           capture_output=True, text=True).stdout.strip()
    if not saida:
        raise SystemExit("Nao consegui ler o remote 'origin' deste repositorio.")
    caminho = saida.replace("git@github.com:", "").replace("https://github.com/", "")
    return caminho.removesuffix(".git").strip("/")


def publicar_release(repo, token, versao, notas, pacote, nome_asset, sha,
                     teste=False):
    """Cria (ou reusa) a Release da versao e sobe o pacote como asset.

    Devolve a URL com a tag, que e imutavel: e ela que vai para app_versoes,
    junto com o hash desta versao.
    """
    cab = {"Authorization": f"Bearer {token}",
           "Accept": "application/vnd.github+json",
           "X-GitHub-Api-Version": "2022-11-28"}
    tag = f"v{versao}"

    r = requests.get(f"{API_GITHUB}/repos/{repo}/releases/tags/{tag}",
                     headers=cab, timeout=30)
    if r.status_code == 200:
        release = r.json()
        print(f"  release {tag} ja existia; reaproveitando.")
        # Promover de teste para producao e o caminho normal: a versao foi
        # publicada com --teste, aprovada, e agora sai sem --teste. Sem este
        # PATCH a release continuaria marcada como pre-lancamento, e o
        # /releases/latest/download - o link do README - seguiria servindo a
        # versao ANTERIOR. Quem ja tem o app atualizaria pela tabela e quem
        # baixasse do zero pegaria outra coisa: duas versoes em campo, sem
        # nada na tela dizendo isso.
        if release.get("prerelease") and not teste:
            # make_latest junto, e nao so prerelease: sao dois campos, e o
            # GitHub nao deduz um do outro. Tirar a marca de pre-lancamento
            # sozinha deixou /releases/latest/download servindo a versao
            # ANTERIOR, mesmo com a nova ja registrada - conferido na 37.8,
            # onde o link do README continuou na 37.7 ate este campo ir junto.
            r_patch = requests.patch(
                f"{API_GITHUB}/repos/{repo}/releases/{release['id']}",
                headers=cab, timeout=30,
                json={"prerelease": False, "make_latest": "true"},
            )
            if r_patch.status_code >= 300:
                raise SystemExit(
                    f"A release {tag} continua como pre-lancamento e nao foi "
                    f"possivel promove-la ({r_patch.status_code}). O link do "
                    f"time serviria a versao anterior; nada foi registrado."
                )
            release = r_patch.json()
            print("  deixou de ser pre-lancamento: o link do time passa a servi-la.")
    else:
        r = requests.post(
            f"{API_GITHUB}/repos/{repo}/releases", headers=cab, timeout=60,
            json={"tag_name": tag, "name": f"Versao {versao}",
                  "body": notas or f"Versao {versao}.", "draft": False,
                  # Pre-lancamento nao entra no /releases/latest/download: e
                  # isso que mantem o time na versao estavel enquanto se
                  # testa esta aqui. Quem testa usa a URL com a tag.
                  "prerelease": bool(teste)},
        )
        if r.status_code >= 300:
            raise SystemExit(f"Falha ao criar a release ({r.status_code}): {r.text[:300]}")
        release = r.json()
        print(f"  release {tag} criada.")

    # Um asset com o mesmo nome bloqueia o upload; remove antes de reenviar.
    for asset in release.get("assets", []):
        if asset.get("name") == nome_asset:
            requests.delete(f"{API_GITHUB}/repos/{repo}/releases/assets/{asset['id']}",
                            headers=cab, timeout=30)
            print("  asset anterior removido.")

    with open(pacote, "rb") as f:
        r = requests.post(
            f"{ENVIO_GITHUB}/repos/{repo}/releases/{release['id']}/assets",
            headers={**cab, "Content-Type": "application/zip"},
            params={"name": nome_asset}, data=f, timeout=(10, 900),
        )
    if r.status_code >= 300:
        raise SystemExit(f"Falha ao enviar o pacote ({r.status_code}): {r.text[:300]}")

    url = f"https://github.com/{repo}/releases/download/{tag}/{nome_asset}"

    # Mesma conferencia de sempre: baixa de volta e compara. Um asset truncado
    # vira um app que nao abre na maquina de todo mundo.
    print("Conferindo o que ficou publicado...")
    baixado = requests.get(url, timeout=(10, 900), allow_redirects=True)
    if baixado.status_code >= 300:
        raise SystemExit(f"Pacote enviado mas nao esta acessivel ({baixado.status_code}).")
    if hashlib.sha256(baixado.content).hexdigest() != sha:
        raise SystemExit(
            """O pacote na Release nao confere com o local.
Versao NAO registrada, para que ninguem baixe um arquivo corrompido."""
        )
    print("  conferido: o pacote publicado e identico ao local.")
    return url


def main():
    ap = argparse.ArgumentParser(description="Publica uma nova versao do app.")
    ap.add_argument("--pasta", default=PASTA_PADRAO,
                    help=f"pasta do build onedir (padrao: {PASTA_PADRAO})")
    ap.add_argument("--notas", default="", help="o que mudou nesta versao (aparece para o usuario)")
    ap.add_argument("--obrigatoria", action="store_true", help="forca a atualizacao sem perguntar")
    ap.add_argument("--dry-run", action="store_true", help="confere tudo sem enviar")
    ap.add_argument("--teste", action="store_true",
                    help="canal de teste: publica como pre-lancamento e NAO registra "
                         "a versao, entao o time continua na versao estavel")
    args = ap.parse_args()

    arquivos_env, chaves_env = carregar_env()
    versao = ler_versao_do_fonte()
    url_projeto = ler_url_projeto()

    if not os.path.isdir(args.pasta):
        raise SystemExit(
            f"""Pasta do build nao encontrada: {args.pasta}
Rode gerar_executavel.bat antes (o build agora gera uma pasta, nao um .exe)."""
        )
    exe_na_pasta = os.path.join(args.pasta, "RPA_DISPARO_DE_EMAILS_LOG.exe")
    if not os.path.isfile(exe_na_pasta):
        raise SystemExit(f"A pasta existe mas nao contem o executavel: {exe_na_pasta}")

    print("Compactando a pasta do aplicativo...")
    pacote = compactar(args.pasta)
    tamanho = os.path.getsize(pacote)
    print("Calculando SHA-256...")
    sha = atualizador.sha256_arquivo(pacote)
    repo = repositorio_do_git()
    tag = f"v{versao}"

    # url_download leva a TAG de proposito: ela e gravada junto com o
    # SHA-256 desta versao. Se apontasse para "latest", a publicacao
    # seguinte trocaria o arquivo sob um hash ja registrado e toda
    # atualizacao em andamento seria recusada por divergencia.
    url_download = f"https://github.com/{repo}/releases/download/{tag}/{NOME_ESTAVEL}"
    # Este e o endereco que o time guarda: segue sempre a versao corrente.
    url_estavel = f"https://github.com/{repo}/releases/latest/download/{NOME_ESTAVEL}"

    print()
    print("  versao   :", versao)
    print("  pacote   :", os.path.basename(pacote), f"({tamanho / 1048576:.1f} MB)")
    print("  conteudo :", args.pasta)
    print("  sha256   :", sha)
    print("  repo     :", repo)
    print("  release  :", tag)
    print("  asset    :", NOME_ESTAVEL)
    print("  url      :", url_download)
    print("  link fixo:", url_estavel)
    print("  obrigat. :", args.obrigatoria)
    print("  notas    :", args.notas or "(sem notas)")
    if arquivos_env:
        # So os nomes das chaves: o valor nunca vai para a tela nem para o log.
        print("  .env     :", arquivos_env[0], "->", ", ".join(chaves_env))
    print()

    if args.dry_run:
        print("--dry-run: nada foi enviado.")
        return

    token = os.environ.get("GITHUB_TOKEN", "").strip()
    if not token:
        raise SystemExit(
            """Defina GITHUB_TOKEN no .env da pasta do projeto (ou no ambiente)
com um token que possa escrever Releases neste repositorio: fine-grained
com Contents: read and write, ou classico com o escopo "repo".
Ele fica so com quem faz o build, nunca dentro do aplicativo."""
        )

    chave = os.environ.get("SUPABASE_SERVICE_KEY", "").strip()
    if not chave and args.teste:
        # No canal de teste nada e registrado, entao a chave de escrita nao faz falta.
        chave = ""
    elif not chave:
        raise SystemExit(
            "Defina SUPABASE_SERVICE_KEY no .env (ou no ambiente), com a service_role key.\n"
            "Ela fica em Supabase > Project Settings > API > service_role.\n"
            "NAO use a chave do aplicativo: ela so tem permissao de leitura."
        )

    cabecalho = {"apikey": chave, "Authorization": f"Bearer {chave}"}

    print("Publicando a Release no GitHub...")
    url_download = publicar_release(repo, token, versao, args.notas,
                                    pacote, NOME_ESTAVEL, sha, teste=args.teste)

    if args.teste:
        print()
        print("CANAL DE TESTE - a versao NAO foi registrada.")
        print("O time continua recebendo a versao estavel; ninguem e atualizado por esta.")
        print()
        print("Link para testar (so quem tiver este endereco):")
        print("  ", url_download)
        print()
        print("Quando aprovar, publique de novo SEM --teste para liberar ao time.")
        return

    print("Registrando a versao...")
    linha = {
        "versao": versao,
        "url_download": url_download,
        "sha256": sha,
        "notas": args.notas,
        "obrigatoria": bool(args.obrigatoria),
        "ativa": True,
    }
    resp = requests.post(
        f"{url_projeto}/rest/v1/app_versoes",
        headers={**cabecalho,
                 "Content-Type": "application/json",
                 "Prefer": "resolution=merge-duplicates,return=minimal"},
        params={"on_conflict": "versao"},
        json=[linha],
        timeout=(10, 60),
    )
    if resp.status_code >= 300:
        raise SystemExit(f"Falha ao registrar a versao ({resp.status_code}): {resp.text[:300]}")

    # Nao ha segundo upload: o proprio GitHub resolve "latest" para a
    # Release mais recente, entao o endereco do time nunca muda.
    print()
    print("Link de download do time (sempre a versao corrente):")
    print("  ", url_estavel)

    print()
    print(f"Versao {versao} publicada. O time recebe o aviso ao abrir o app.")


if __name__ == "__main__":
    main()
