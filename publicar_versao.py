"""
Publica uma nova versao do executavel para o time.

Envia o .exe para o bucket app-releases do Supabase Storage e registra a linha
correspondente em app_versoes. A partir dai, todo app aberto nas maquinas do
time detecta a versao nova, baixa, confere o SHA-256 e se substitui sozinho.

Uso:
    set SUPABASE_SERVICE_KEY=<service_role key>
    python publicar_versao.py --notas "Correcao X e melhoria Y"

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
import shutil
import sys
import tempfile

import requests

import atualizador

ARQUIVO_CFG = "db_supabase_config.json"
BUCKET = "app-releases"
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
    """Compacta a pasta do build num ZIP temporario e devolve o caminho.

    O ZIP carrega a pasta inteira, com o nome dela na raiz: e assim que o
    aplicativo a extrai e a poe no lugar da instalacao anterior.
    """
    pasta = os.path.abspath(pasta.rstrip("/").rstrip(os.sep))
    raiz, nome = os.path.dirname(pasta), os.path.basename(pasta)
    destino = os.path.join(tempfile.gettempdir(), f"{nome}_publicacao")
    return shutil.make_archive(destino, "zip", raiz, nome)


def enviar_e_conferir(url_projeto, cabecalho, caminho_local, nome_remoto, sha_esperado):
    """Sobe o arquivo e baixa de volta para conferir que chegou inteiro.

    Conferir depois do upload nao e zelo excessivo: um binario truncado no
    Storage vira um app que nao abre na maquina de todo mundo, e so se
    descobre quando alguem reclama.
    """
    url = f"{url_projeto}/storage/v1/object/public/{BUCKET}/{nome_remoto}"
    with open(caminho_local, "rb") as f:
        resp = requests.post(
            f"{url_projeto}/storage/v1/object/{BUCKET}/{nome_remoto}",
            headers={**cabecalho,
                     "Content-Type": "application/octet-stream",
                     "x-upsert": "true"},
            data=f,
            timeout=(10, 600),
        )
    if resp.status_code >= 300:
        raise SystemExit(
            f"Falha no upload de {nome_remoto} ({resp.status_code}): {resp.text[:300]}")

    baixado = requests.get(url, timeout=(10, 300))
    if baixado.status_code >= 300:
        raise SystemExit(
            f"{nome_remoto} foi enviado mas nao esta acessivel ({baixado.status_code}).")
    if hashlib.sha256(baixado.content).hexdigest() != sha_esperado:
        raise SystemExit(
            f"""O arquivo {nome_remoto} no Storage nao confere com o local.
Versao NAO registrada, para que ninguem baixe um binario corrompido."""
        )
    return url


def main():
    ap = argparse.ArgumentParser(description="Publica uma nova versao do app.")
    ap.add_argument("--pasta", default=PASTA_PADRAO,
                    help=f"pasta do build onedir (padrao: {PASTA_PADRAO})")
    ap.add_argument("--notas", default="", help="o que mudou nesta versao (aparece para o usuario)")
    ap.add_argument("--obrigatoria", action="store_true", help="forca a atualizacao sem perguntar")
    ap.add_argument("--dry-run", action="store_true", help="confere tudo sem enviar")
    args = ap.parse_args()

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
    nome_remoto = f"RPA_DISPARO_DE_EMAILS_LOG_v{versao}.zip"
    # url_download fica versionada de proposito: ela e gravada junto com o
    # SHA-256 desta versao. Se apontasse para o nome fixo, uma publicacao
    # posterior trocaria o arquivo sob um hash ja registrado e toda
    # atualizacao em andamento passaria a ser recusada.
    url_download = f"{url_projeto}/storage/v1/object/public/{BUCKET}/{nome_remoto}"
    url_estavel = f"{url_projeto}/storage/v1/object/public/{BUCKET}/{NOME_ESTAVEL}"

    print()
    print("  versao   :", versao)
    print("  pacote   :", os.path.basename(pacote), f"({tamanho / 1048576:.1f} MB)")
    print("  conteudo :", args.pasta)
    print("  sha256   :", sha)
    print("  destino  :", nome_remoto)
    print("  url      :", url_download)
    print("  link fixo:", url_estavel)
    print("  obrigat. :", args.obrigatoria)
    print("  notas    :", args.notas or "(sem notas)")
    print()

    if args.dry_run:
        print("--dry-run: nada foi enviado.")
        return

    chave = os.environ.get("SUPABASE_SERVICE_KEY", "").strip()
    if not chave:
        raise SystemExit(
            "Defina SUPABASE_SERVICE_KEY com a service_role key.\n"
            "Ela fica em Supabase > Project Settings > API > service_role.\n"
            "NAO use a chave do aplicativo: ela so tem permissao de leitura."
        )

    cabecalho = {"apikey": chave, "Authorization": f"Bearer {chave}"}

    print("Enviando o executavel para o Storage...")
    enviar_e_conferir(url_projeto, cabecalho, pacote, nome_remoto, sha)
    print("  enviado e conferido.")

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

    # O link fixo e atualizado por ultimo, de proposito. Se ele falhar, a versao
    # ja esta registrada e a atualizacao automatica funciona; o link apenas
    # continua servindo a versao anterior, que se atualiza sozinha na abertura.
    print("Atualizando o link fixo de download...")
    enviar_e_conferir(url_projeto, cabecalho, pacote, NOME_ESTAVEL, sha)
    print("  ", url_estavel)

    print()
    print(f"Versao {versao} publicada. O time recebe o aviso ao abrir o app.")


if __name__ == "__main__":
    main()
