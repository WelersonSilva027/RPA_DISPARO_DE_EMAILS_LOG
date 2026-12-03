"""Cliente REST leve para sincronizacao em tempo real com Supabase (PostgREST)."""

import getpass
import json
import os
import sys

import requests
from dotenv import load_dotenv

import caminhos


def _pasta_do_app():
    """Onde procurar um .env: ao lado do executavel ou do script.

    Nao e a pasta de dados. O .env e do mantenedor, acompanha o
    aplicativo; os dados do usuario ficam em outro lugar (caminhos.py).
    """
    return caminhos.pasta_do_executavel() or os.path.dirname(os.path.abspath(__file__))

# Caminho absoluto, e fora da pasta do aplicativo: a atualizacao substitui
# aquela pasta inteira, e a credencial digitada pelo usuario sumiria a cada
# versao nova. Ver caminhos.py.
ARQUIVO_SUPABASE_CFG = os.path.join(caminhos.diretorio_dados(), "db_supabase_config.json")


def _carregar_envs():
    """Carrega variaveis de .env no diretorio atual e ao lado do executavel/script."""
    caminhos = [
        os.path.join(os.path.abspath("."), ".env"),
        os.path.join(_pasta_do_app(), ".env"),
    ]

    for caminho in caminhos:
        if os.path.exists(caminho):
            load_dotenv(caminho, override=False)


class SupabaseSync:
    """Camada de persistencia e sincronizacao via API REST do Supabase."""

    def __init__(self, config_path=ARQUIVO_SUPABASE_CFG, timeout=(5, 20)):
        self.config_path = config_path
        self.timeout = timeout
        self.url = ""
        self.key = ""
        self.online = False
        self.last_error = ""
        self.session = requests.Session()
        self.recarregar_config()

    def recarregar_config(self):
        """Recarrega URL e chave a partir de .env e do arquivo local de configuracao."""
        _carregar_envs()
        cfg_local = {}
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    cfg_local = json.load(f) or {}
            except Exception:
                cfg_local = {}

        url = str(cfg_local.get("url") or os.getenv("SUPABASE_URL") or "").strip().rstrip("/")
        key = str(cfg_local.get("key") or os.getenv("SUPABASE_KEY") or "").strip()
        self.url = url
        self.key = key
        self.online = False
        self.last_error = ""

    def salvar_config(self, url, key):
        """Persiste URL e chave localmente e atualiza a configuracao ativa."""
        self.url = str(url or "").strip().rstrip("/")
        self.key = str(key or "").strip()
        with open(self.config_path, "w", encoding="utf-8") as f:
            json.dump({"url": self.url, "key": self.key}, f, indent=4)

    def is_configured(self):
        return bool(self.url and self.key)

    def usuario_atual(self):
        try:
            return getpass.getuser() or os.getenv("USERNAME", "desconhecido")
        except Exception:
            return os.getenv("USERNAME", "desconhecido")

    def _headers(self, extra=None):
        headers = {
            "apikey": self.key,
            "Authorization": f"Bearer {self.key}",
            "Content-Type": "application/json",
            "Accept": "application/json",
        }
        if extra:
            headers.update(extra)
        return headers

    def _endpoint(self, tabela):
        return f"{self.url}/rest/v1/{tabela}"

    def _request(self, method, tabela, params=None, json_body=None, extra_headers=None):
        if not self.is_configured():
            self.online = False
            self.last_error = "Supabase nao configurado."
            return None

        try:
            resp = self.session.request(
                method=method,
                url=self._endpoint(tabela),
                params=params,
                json=json_body,
                headers=self._headers(extra_headers),
                timeout=self.timeout,
            )
            if not resp.ok:
                self.online = False
                self.last_error = f"HTTP {resp.status_code}: {resp.text[:300]}"
                return None

            self.online = True
            self.last_error = ""
            if not resp.text:
                return []
            return resp.json()
        except requests.RequestException as exc:
            self.online = False
            self.last_error = str(exc)
            return None

    def _get_paginado(self, tabela, select, order=None, page_size=1000):
        """Busca todos os registros usando paginacao Range do PostgREST."""
        todos = []
        offset = 0
        while True:
            params = {"select": select}
            if order:
                params["order"] = order
            extra = {"Range": f"{offset}-{offset + page_size - 1}", "Range-Unit": "items"}
            lote = self._request("GET", tabela, params=params, extra_headers=extra)
            if lote is None:
                return None
            todos.extend(lote)
            if len(lote) < page_size:
                break
            offset += page_size
        return todos

    def testar_conexao(self):
        """Valida conectividade e acesso as tabelas principais no Supabase."""
        if not self.is_configured():
            return False, "Informe a URL e a chave do Supabase."

        for tabela, col in [
            ("transportadoras", "nome"),
            ("config_times", "sigla"),
            ("historico_envios", "id"),
            ("filiais_dados", "filial"),
        ]:
            res = self._request("GET", tabela, params={"select": col, "limit": "1"})
            if res is None:
                return False, f"Falha na tabela '{tabela}': {self.last_error}"

        return True, "Conexao com Supabase validada com sucesso!"

    # --- TRANSPORTADORAS ---
    def carregar_transportadoras(self):
        rows = self._get_paginado("transportadoras", "nome,emails", order="nome.asc")
        if rows is None:
            return None
        return {str(r["nome"]): str(r.get("emails") or "") for r in rows if r.get("nome")}

    def salvar_transportadora(self, nome, emails):
        payload = [{"nome": str(nome).strip(), "emails": str(emails or "").strip()}]
        res = self._request(
            "POST",
            "transportadoras",
            params={"on_conflict": "nome"},
            json_body=payload,
            extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
        )
        return res is not None

    def inserir_novas_transportadoras(self, nomes):
        """Insere novas transportadoras sem sobrescrever e-mails ja cadastrados no banco."""
        limpos = sorted({str(n).strip() for n in nomes if str(n).strip()})
        if not limpos:
            return True
        for i in range(0, len(limpos), 200):
            lote = [{"nome": nome, "emails": ""} for nome in limpos[i:i + 200]]
            res = self._request(
                "POST",
                "transportadoras",
                params={"on_conflict": "nome"},
                json_body=lote,
                extra_headers={"Prefer": "resolution=ignore-duplicates,return=minimal"},
            )
            if res is None:
                return False
        return True

    def migrar_transportadoras(self, dados):
        """Envia todas as transportadoras locais para o Supabase (atualiza existentes)."""
        itens = [{"nome": str(k).strip(), "emails": str(v or "").strip()} for k, v in dados.items() if str(k).strip()]
        for i in range(0, len(itens), 200):
            res = self._request(
                "POST",
                "transportadoras",
                params={"on_conflict": "nome"},
                json_body=itens[i:i + 200],
                extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
            )
            if res is None:
                return False
        return True

    # --- TRANSPORTADORAS POR UNIDADE ---
    def carregar_transportadoras_unidade(self):
        """Devolve {filial: {nome: emails}} ou None se a consulta falhar.

        None e vazio significam coisas diferentes: None e falha de rede ou
        tabela ausente (o app mantem o cache local), {} e banco realmente sem
        contatos por unidade (vale migrar o local para la).
        """
        rows = self._get_paginado(
            "transportadoras_unidade", "nome,filial,emails", order="filial.asc"
        )
        if rows is None:
            return None
        dados = {}
        for r in rows:
            nome, filial = str(r.get("nome") or "").strip(), str(r.get("filial") or "").strip()
            emails = str(r.get("emails") or "").strip()
            # Linha sem e-mail nao carrega informacao: no disparo da no mesmo
            # que nao existir, e a tabela nao aceita DELETE (protecao anti-perda),
            # entao limpar um contato deixa a linha para tras. Filtrar aqui
            # impede que esse residuo entre no cache local.
            if nome and filial and emails:
                dados.setdefault(filial, {})[nome] = emails
        return dados

    def salvar_transportadora_unidade(self, nome, filial, emails):
        payload = [{
            "nome": str(nome).strip(),
            "filial": str(filial).strip(),
            "emails": str(emails or "").strip(),
        }]
        res = self._request(
            "POST",
            "transportadoras_unidade",
            params={"on_conflict": "nome,filial"},
            json_body=payload,
            extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
        )
        return res is not None

    def migrar_transportadoras_unidade(self, dados):
        """Envia {filial: {nome: emails}} em lotes, atualizando o que ja existe."""
        itens = []
        for filial, por_nome in (dados or {}).items():
            filial = str(filial).strip()
            if not filial:
                continue
            for nome, emails in (por_nome or {}).items():
                nome = str(nome).strip()
                if nome:
                    itens.append({
                        "nome": nome,
                        "filial": filial,
                        "emails": str(emails or "").strip(),
                    })
        for i in range(0, len(itens), 200):
            res = self._request(
                "POST",
                "transportadoras_unidade",
                params={"on_conflict": "nome,filial"},
                json_body=itens[i:i + 200],
                extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
            )
            if res is None:
                return False
        return True

    # --- VERSAO PUBLICADA DO APP ---
    def carregar_versao_publicada(self):
        """Linha ativa mais recente de app_versoes, ou None se nao der para ler.

        Devolve None tambem quando a tabela ainda nao existe: um Supabase que
        nao recebeu o schema novo apenas nao oferece atualizacao, sem quebrar
        a abertura do app.
        """
        rows = self._request(
            "GET",
            "app_versoes",
            params={
                "select": "versao,url_download,sha256,notas,obrigatoria,publicada_em",
                "ativa": "eq.true",
                "order": "publicada_em.desc",
                "limit": "1",
            },
        )
        if not rows:
            return None
        linha = rows[0]
        if not str(linha.get("versao") or "").strip():
            return None
        if not str(linha.get("url_download") or "").strip():
            return None
        return linha

    # --- CONFIG TIMES ---
    def carregar_config_times(self):
        rows = self._request("GET", "config_times", params={"select": "sigla,emails", "order": "sigla.asc"})
        if rows is None:
            return None
        return {str(r["sigla"]): str(r.get("emails") or "") for r in rows if r.get("sigla")}

    def salvar_config_time(self, sigla, emails):
        payload = [{"sigla": str(sigla).strip(), "emails": str(emails or "").strip()}]
        res = self._request(
            "POST",
            "config_times",
            params={"on_conflict": "sigla"},
            json_body=payload,
            extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
        )
        return res is not None

    def migrar_config_times(self, dados):
        itens = [{"sigla": str(k).strip(), "emails": str(v or "").strip()} for k, v in dados.items() if str(k).strip()]
        if not itens:
            return True
        res = self._request(
            "POST",
            "config_times",
            params={"on_conflict": "sigla"},
            json_body=itens,
            extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
        )
        return res is not None

    # --- HISTORICO DE ENVIOS ---
    def carregar_historico(self, limit=500):
        rows = self._request(
            "GET",
            "historico_envios",
            params={
                "select": "data_envio,hora_envio,transportadora,qtd_notas,filial,usuario",
                "order": "id.desc",
                "limit": str(limit),
            },
        )
        if rows is None:
            return None
        return [
            {
                "data": str(r.get("data_envio") or ""),
                "hora": str(r.get("hora_envio") or ""),
                "transportadora": str(r.get("transportadora") or ""),
                "qtd_notas": int(r.get("qtd_notas") or 0),
                "filial": str(r.get("filial") or ""),
                "usuario": str(r.get("usuario") or ""),
            }
            for r in rows
        ]

    def registrar_historico(self, evento):
        payload = [
            {
                "data_envio": str(evento.get("data") or ""),
                "hora_envio": str(evento.get("hora") or ""),
                "transportadora": str(evento.get("transportadora") or ""),
                "qtd_notas": int(evento.get("qtd_notas") or 0),
                "filial": str(evento.get("filial") or ""),
                "usuario": str(evento.get("usuario") or self.usuario_atual()),
            }
        ]
        res = self._request(
            "POST",
            "historico_envios",
            json_body=payload,
            extra_headers={"Prefer": "return=minimal"},
        )
        return res is not None

    def migrar_historico(self, eventos):
        """Envia historico local evitando duplicar registros ja existentes no Supabase."""
        existentes = self.carregar_historico(limit=5000)
        if existentes is None:
            return False

        chaves_existentes = {
            (e["data"], e["hora"], e["transportadora"], int(e["qtd_notas"]))
            for e in existentes
        }

        novos = []
        for ev in reversed(eventos):
            chave = (
                str(ev.get("data") or ""),
                str(ev.get("hora") or ""),
                str(ev.get("transportadora") or ""),
                int(ev.get("qtd_notas") or 0),
            )
            if chave not in chaves_existentes:
                chaves_existentes.add(chave)
                novos.append(
                    {
                        "data_envio": chave[0],
                        "hora_envio": chave[1],
                        "transportadora": chave[2],
                        "qtd_notas": chave[3],
                        "filial": str(ev.get("filial") or ""),
                        "usuario": str(ev.get("usuario") or self.usuario_atual()),
                    }
                )

        for i in range(0, len(novos), 200):
            res = self._request(
                "POST",
                "historico_envios",
                json_body=novos[i:i + 200],
                extra_headers={"Prefer": "return=minimal"},
            )
            if res is None:
                return False
        return True

    # --- DADOS DAS FILIAIS ---
    def listar_filiais(self):
        rows = self._request(
            "GET",
            "filiais_dados",
            params={"select": "filial", "order": "filial.asc"},
        )
        if rows is None:
            return None
        return [str(r["filial"]) for r in rows if r.get("filial")]

    def carregar_filial(self, filial):
        rows = self._request(
            "GET",
            "filiais_dados",
            params={"select": "registros", "filial": f"eq.{filial}", "limit": "1"},
        )
        if rows is None or not rows:
            return None
        return rows[0].get("registros") or []

    def carregar_todas_filiais(self):
        rows = self._request(
            "GET",
            "filiais_dados",
            params={"select": "filial,registros", "order": "filial.asc"},
        )
        if rows is None:
            return None
        return {str(r["filial"]): (r.get("registros") or []) for r in rows if r.get("filial")}

    def salvar_filial(self, filial, registros):
        payload = [
            {
                "filial": str(filial).strip(),
                "registros": registros,
                "total_registros": len(registros),
                "atualizado_por": self.usuario_atual(),
            }
        ]
        res = self._request(
            "POST",
            "filiais_dados",
            params={"on_conflict": "filial"},
            json_body=payload,
            extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
        )
        return res is not None

    def limpar_filiais(self):
        # PostgREST exige filtro no DELETE
        res = self._request(
            "DELETE",
            "filiais_dados",
            params={"filial": "neq.__none__"},
            extra_headers={"Prefer": "return=minimal"},
        )
        return res is not None
