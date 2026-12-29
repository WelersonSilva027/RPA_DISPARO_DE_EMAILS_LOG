"""Cliente REST leve para sincronizacao em tempo real com Supabase (PostgREST)."""

import getpass
import json
import os
import sys

import requests
from dotenv import load_dotenv

import caminhos
import contabilizacao

# Colunas do historico. A dupla (tipo, data_ref) so existe depois da migracao
# descrita em supabase_schema.sql; num banco que ainda nao a recebeu, as
# consultas caem automaticamente no conjunto antigo. Ver _coluna_ausente.
CAMPOS_HISTORICO = "data_envio,hora_envio,transportadora,qtd_notas,filial,usuario"
CAMPOS_HISTORICO_NOVO = CAMPOS_HISTORICO + ",tipo,data_ref"
# A coluna de rastro chegou depois: base com tipo mas sem ela nao pode
# perder o tipo junto.
CAMPOS_HISTORICO_RASTRO = CAMPOS_HISTORICO_NOVO + ",destinatarios"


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
        # Total de linhas informado pelo servidor na ultima leitura paginada.
        self.ultimo_total = None
        # None = ainda nao se sabe se o banco tem as colunas tipo/data_ref.
        # True/False depois da primeira consulta ao historico.
        self.historico_estendido = None
        self.destinatarios_ok = None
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
        # Trocar de projeto e trocar de banco: o que valia para o anterior
        # nao vale para este.
        self.historico_estendido = None
        self.destinatarios_ok = None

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
            # Quantas linhas a tabela tem ao todo, quando o servidor conta.
            # E o que permite a leitura paginada saber se ela acabou ou se foi
            # o servidor que cortou a resposta. Ver _get_paginado.
            self.ultimo_total = self._total_do_range(
                resp.headers.get("Content-Range"))
            if not resp.text:
                return []
            return resp.json()
        except requests.RequestException as exc:
            self.online = False
            self.last_error = str(exc)
            return None

    def _get_paginado(self, tabela, select, order=None, page_size=1000, params_extra=None):
        """Busca todos os registros usando paginacao Range do PostgREST.

        Nao se encerra por "lote menor que o pedido": isso tambem acontece
        quando o servidor corta a resposta no teto de linhas do projeto
        (Settings > API > Max rows). Com esse teto abaixo de page_size o
        PRIMEIRO lote ja vinha curto, a leitura parava ali e o app concluia
        que aquele era o cadastro inteiro - gravando a lista truncada por cima
        do cache local e fazendo contatos sumirem em silencio.

        Agora a parada e por lote VAZIO, e o quanto o servidor de fato entregou
        define o proximo offset.
        """
        todos = []
        offset = 0
        while True:
            params = {"select": select}
            if params_extra:
                params.update(params_extra)
            if order:
                params["order"] = order
            extra = {
                "Range": f"{offset}-{offset + page_size - 1}",
                "Range-Unit": "items",
                # Pede a contagem exata: e ela que vem no Content-Range e diz
                # quantas linhas a tabela tem de verdade.
                "Prefer": "count=exact",
            }
            self.ultimo_total = None
            lote = self._request("GET", tabela, params=params, extra_headers=extra)
            if lote is None:
                return None
            todos.extend(lote)
            if not lote:
                break
            total = self.ultimo_total
            if total is not None:
                # Com o total na mao a parada e exata, e uma tabela menor que
                # a pagina se resolve numa requisicao so.
                if len(todos) >= total:
                    break
            elif len(lote) < page_size:
                # Servidor que nao conta: resta o criterio antigo.
                break
            # Avanca pelo que veio, nao pelo que foi pedido: se o servidor
            # entregou menos do que se pediu (teto de linhas do projeto), a
            # proxima pagina tem de comecar onde esta de fato parou.
            offset += len(lote)
        return todos

    @staticmethod
    def _total_do_range(cabecalho):
        """Total de linhas no Content-Range ("0-999/1200"), ou None."""
        if not cabecalho or "/" not in str(cabecalho):
            return None
        bruto = str(cabecalho).rsplit("/", 1)[-1].strip()
        try:
            return int(bruto)
        except ValueError:
            return None  # "*": o servidor nao contou

    def _coluna_ausente(self):
        """O ultimo erro foi "essa coluna nao existe" - e nao rede ou permissao?

        Importa distinguir: diante de coluna ausente vale repetir a operacao no
        formato antigo, mas diante de uma queda de rede repetir so dobraria a
        espera e, no caso de um INSERT, poderia gravar o registro duas vezes.
        O PostgREST devolve 42703 no SELECT e PGRST204 no INSERT.
        """
        erro = (self.last_error or "").lower()
        return ("42703" in erro or "pgrst204" in erro
                or "does not exist" in erro or "schema cache" in erro)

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
        # A ordem precisa ser TOTAL. A paginacao por Range manda uma requisicao
        # por pagina, e so e correta se as linhas sairem sempre na mesma ordem;
        # com "filial.asc" sozinho, as linhas de uma mesma filial saem em ordem
        # indefinida e a fronteira entre paginas pode pular um contato (ele
        # some do cadastro) ou repeti-lo. A chave primaria e (nome, filial).
        rows = self._get_paginado(
            "transportadoras_unidade", "nome,filial,emails",
            order="filial.asc,nome.asc",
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
    #
    # Este e o registro de quantos e-mails a operacao disparou, e e o que
    # sustenta a tela de Contabilizacao de Envios. Duas regras valem aqui:
    #
    #  - a tabela e append-only para a chave do app (sem UPDATE nem DELETE no
    #    RLS), entao corrigir um registro gravado errado exige o painel do
    #    Supabase. Melhor gravar certo na primeira vez;
    #  - a leitura nao tem teto. Antes havia limit=500 e o app sobrescrevia o
    #    cache local com a lista truncada, apagando daqui os disparos mais
    #    antigos sem avisar ninguem.
    def _buscar_historico(self, campos, limite=None):
        if limite:
            return self._request(
                "GET",
                "historico_envios",
                params={"select": campos, "order": "id.desc", "limit": str(limite)},
            )
        return self._get_paginado("historico_envios", campos, order="id.desc")

    def _linha_historico(self, evento, estendido, com_rastro):
        """Evento do app -> linha da tabela, com ou sem as colunas novas."""
        linha = {
            "data_envio": str(evento.get("data") or ""),
            "hora_envio": str(evento.get("hora") or ""),
            "transportadora": str(evento.get("transportadora") or ""),
            "qtd_notas": int(evento.get("qtd_notas") or 0),
            "filial": str(evento.get("filial") or ""),
            "usuario": str(evento.get("usuario") or self.usuario_atual()),
        }
        if estendido:
            linha["tipo"] = str(evento.get("tipo") or contabilizacao.TIPO_COBRANCA)
            if evento.get("data_ref"):
                linha["data_ref"] = str(evento["data_ref"])[:10]
        # Para quem o e-mail saiu. Eixo proprio: base sem a coluna grava o
        # disparo do mesmo jeito, so sem o rastro.
        if com_rastro and evento.get("destinatarios"):
            linha["destinatarios"] = str(evento["destinatarios"])[:2000]
        return linha

    def _inserir_historico(self, linhas):
        for i in range(0, len(linhas), 200):
            res = self._request(
                "POST",
                "historico_envios",
                json_body=linhas[i:i + 200],
                extra_headers={"Prefer": "return=minimal"},
            )
            if res is None:
                return False
        return True

    def _gravar_historico(self, eventos):
        """Insere tentando as colunas novas e caindo para as antigas se faltarem.

        Os dois eixos sao independentes de proposito. `destinatarios` chegou na
        36.4, muito depois de `tipo` e `data_ref`; tratados juntos, uma base com
        `tipo` mas sem `destinatarios` perderia tambem o tipo, e a Contabilizacao
        deixaria de separar os comprovantes das demais cobrancas.
        """
        if self.destinatarios_ok is not False:
            if self._inserir_historico(
                    [self._linha_historico(e, True, True) for e in eventos]):
                self.destinatarios_ok = True
                self.historico_estendido = True
                return True
            if not self._coluna_ausente():
                return False
            self.destinatarios_ok = False

        if self.historico_estendido is not False:
            if self._inserir_historico(
                    [self._linha_historico(e, True, False) for e in eventos]):
                self.historico_estendido = True
                return True
            if not self._coluna_ausente():
                return False
            self.historico_estendido = False
        return self._inserir_historico(
            [self._linha_historico(e, False, False) for e in eventos])

    @staticmethod
    def _chave_historico(evento):
        """Identidade de um disparo, na forma canonica.

        Precisa passar pela normalizacao porque o mesmo disparo tem duas caras:
        no banco antigo o tipo vinha colado no nome ("X (XML CTE)") e aqui vem
        em campo proprio. Comparar os dicionarios crus acharia que sao eventos
        diferentes e duplicaria o historico a cada sincronizacao.
        """
        pronto = contabilizacao.normalizar(evento)
        return (pronto["data"], pronto["hora"], pronto["chave"],
                pronto["qtd_notas"], pronto["tipo"])

    def carregar_historico(self, limite=None):
        """Historico inteiro, do mais recente para o mais antigo, ou None se falhar.

        None e lista vazia significam coisas diferentes: None e falha de rede
        (o app mantem o cache local), [] e banco realmente sem historico.
        """
        # Cada degrau so desce se o erro foi "coluna nao existe". Diante de uma
        # queda de rede a busca para aqui: repetir no formato antigo dobraria a
        # espera e concluiria que o banco nao tem colunas que ele tem.
        rows = None
        if self.destinatarios_ok is not False and self.historico_estendido is not False:
            rows = self._buscar_historico(CAMPOS_HISTORICO_RASTRO, limite)
            if rows is not None:
                self.destinatarios_ok = True
                self.historico_estendido = True
            elif not self._coluna_ausente():
                return None
            else:
                self.destinatarios_ok = False
        if rows is None and self.historico_estendido is not False:
            rows = self._buscar_historico(CAMPOS_HISTORICO_NOVO, limite)
            if rows is not None:
                self.historico_estendido = True
            elif not self._coluna_ausente():
                return None
            else:
                self.historico_estendido = False
        if rows is None and self.historico_estendido is False:
            rows = self._buscar_historico(CAMPOS_HISTORICO, limite)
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
                "tipo": str(r.get("tipo") or ""),
                "data_ref": str(r.get("data_ref") or ""),
                "destinatarios": str(r.get("destinatarios") or ""),
            }
            for r in rows
        ]

    def registrar_historico(self, evento):
        return self._gravar_historico([evento])

    def migrar_historico(self, eventos):
        """Envia eventos locais que ainda nao estao no banco, sem duplicar."""
        eventos = list(eventos or [])
        if not eventos:
            return True

        existentes = self.carregar_historico()
        if existentes is None:
            return False

        chaves = {self._chave_historico(e) for e in existentes}
        novos = []
        for ev in reversed(eventos):
            chave = self._chave_historico(ev)
            if chave in chaves:
                continue
            chaves.add(chave)
            novos.append(ev)

        if not novos:
            return True
        return self._gravar_historico(novos)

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

    # --- COMPROVANTES DE ENTREGA JA SOLICITADOS ---
    #
    # Guarda um registro por documento cobrado, para a proxima leva nao pedir o
    # mesmo canhoto de novo. Fica no banco, e nao so no disco, porque duas
    # pessoas cobram das mesmas transportadoras: um registro local faria a
    # segunda maquina recobrar tudo que a primeira ja pediu.
    def carregar_comprovantes_solicitados(self, desde=None):
        """Lista os documentos ja cobrados, ou None se a consulta falhar.

        `desde` (AAAA-MM-DD) limita pela data de ENTREGA, nao pela data da
        cobranca: so interessa o que ainda pode cair na janela da tela, e sem
        o corte a consulta cresceria para sempre.
        """
        # Paginado como as demais leituras de valor: sem Range, o PostgREST
        # corta a resposta no teto de linhas do projeto e devolve um
        # subconjunto arbitrario. O app gravava essa lista truncada por cima
        # do cache e voltava a cobrar canhotos que ja tinham sido pedidos.
        extra = {"entrega": f"gte.{desde}"} if desde else None
        rows = self._get_paginado(
            "comprovantes_solicitados",
            "chave,transportadora,ctrc,unidade,entrega",
            order="chave.asc",
            params_extra=extra,
        )
        if rows is None:
            return None
        return [r for r in rows if str(r.get("chave") or "").strip()]

    def registrar_comprovantes(self, registros):
        """Grava os documentos cobrados. A chave e a PK, entao repetir nao duplica."""
        itens = [r for r in (registros or []) if str(r.get("chave") or "").strip()]
        if not itens:
            return True
        usuario = self.usuario_atual()
        for i in range(0, len(itens), 200):
            payload = [{
                "chave": r["chave"],
                "transportadora": str(r.get("transportadora") or "").strip(),
                "ctrc": str(r.get("ctrc") or "").strip(),
                "unidade": str(r.get("unidade") or "").strip(),
                "entrega": str(r.get("entrega") or "") or None,
                "usuario": usuario,
            } for r in itens[i:i + 200]]
            res = self._request(
                "POST",
                "comprovantes_solicitados",
                params={"on_conflict": "chave"},
                json_body=payload,
                extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
            )
            if res is None:
                return False
        return True

    # --- PARAMETROS DA OPERACAO (config_app) ---
    #
    # Valores que mudam sem versao nova e que nao podem morar no codigo, porque
    # o repositorio e publico. Hoje: a parametrizacao do SSW que as
    # transportadoras cadastram para o comprovante cair no TMS.
    def carregar_config_app(self):
        """{chave: valor} ou None se a consulta falhar."""
        rows = self._request("GET", "config_app", params={"select": "chave,valor"})
        if rows is None:
            return None
        return {str(r.get("chave") or "").strip(): str(r.get("valor") or "")
                for r in rows if str(r.get("chave") or "").strip()}

    def salvar_config_app(self, chave, valor):
        res = self._request(
            "POST",
            "config_app",
            params={"on_conflict": "chave"},
            json_body=[{"chave": str(chave).strip(), "valor": str(valor or "").strip()}],
            extra_headers={"Prefer": "resolution=merge-duplicates,return=minimal"},
        )
        return res is not None
