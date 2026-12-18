"""Contabilizacao de envios: quantos e-mails sairam, para quem, de qual unidade.

Os registros moram no Supabase (tabela historico_envios) e o aplicativo guarda
uma copia local apenas como cache e como fila do que ainda nao subiu. Aqui ficam
somente as funcoes puras que leem essa lista - normalizar um registro, recortar
um periodo, apurar os numeros e montar o relatorio HTML. Sem interface grafica,
sem rede e sem pandas, para que os testes rodem sem abrir o app.

Por que normalizar: o historico tem tres geracoes de registro convivendo.
  1. Ate a 35.6 nao havia coluna de tipo, e a cobranca de XML gravava o tipo
     colado no nome ("BRASPRESS (XML CTE)"), o que fazia a mesma transportadora
     aparecer duas vezes no ranking.
  2. Ate a 35.0 nao havia filial, e 355 dos 383 registros estao sem unidade.
  3. A partir da 35.7 cada registro traz tipo e data_ref proprios.
Nenhum desses registros pode ser descartado - sao o historico da operacao -,
entao a leitura reconcilia os tres formatos em um so.
"""

import html
from datetime import date, datetime

# So para normalizar_nome (caixa alta, sem acento, sem pontuacao). O modulo e
# stdlib puro - o openpyxl la dentro e importado so dentro da funcao que le a
# planilha -, entao isto nao pesa na contabilizacao nem nos testes.
import importador_transportadoras as _nomes

# --- TIPOS DE DISPARO ---------------------------------------------------------
TIPO_COBRANCA = "cobranca"
TIPO_XML = "xml_cte"
TIPO_PREVENTIVO = "preventivo"
TIPO_COMPROVANTE = "comprovante"
TIPO_PARAMETRIZACAO = "parametrizacao"
TIPO_FINANCEIRO = "financeiro"

TIPOS = (TIPO_COBRANCA, TIPO_XML, TIPO_PREVENTIVO, TIPO_COMPROVANTE,
         TIPO_PARAMETRIZACAO, TIPO_FINANCEIRO)

ROTULO_TIPO = {
    TIPO_COBRANCA: "Cobrança de atraso",
    TIPO_XML: "Cobrança XML CTE",
    TIPO_PREVENTIVO: "Acompanhamento preventivo",
    TIPO_COMPROVANTE: "Comprovante de entrega",
    TIPO_PARAMETRIZACAO: "Parametrização",
    TIPO_FINANCEIRO: "Cobrança de fatura",
}

# Versao curta, para rotulo de eixo de grafico, onde o nome inteiro empilharia
# linhas sobre as barras.
ROTULO_CURTO = {
    TIPO_COBRANCA: "Cobrança",
    TIPO_XML: "XML CTE",
    TIPO_PREVENTIVO: "Preventivo",
    TIPO_COMPROVANTE: "Comprovante",
    TIPO_PARAMETRIZACAO: "Parametrização",
    TIPO_FINANCEIRO: "Fatura",
}

# Marca que a versao antiga colava no nome da transportadora. Continua sendo
# lida para que o passado entre na conta no tipo certo, mesmo sem a coluna.
SUFIXO_XML = "(XML CTE)"

SEM_UNIDADE = "Sem unidade"
SEM_USUARIO = "Não informado"

MESES_CURTOS = ("jan", "fev", "mar", "abr", "mai", "jun",
                "jul", "ago", "set", "out", "nov", "dez")

PERIODO_MES = "Este mês"
PERIODO_TRIMESTRE = "Últimos 3 meses"
PERIODO_ANO = "Este ano"
PERIODO_TUDO = "Tudo"
PERIODOS = (PERIODO_MES, PERIODO_TRIMESTRE, PERIODO_ANO, PERIODO_TUDO)


# --- FORMATACAO ---------------------------------------------------------------
def numero(valor):
    """1388 -> "1.388". Separador de milhar brasileiro."""
    try:
        return "{:,}".format(int(valor)).replace(",", ".")
    except (TypeError, ValueError):
        return "0"


def rotulo_mes(ano, mes):
    """(2026, 12) -> "dez/26"."""
    return f"{MESES_CURTOS[mes - 1]}/{str(ano)[-2:]}"


def texto_data(dia):
    return dia.strftime("%d/%m/%Y") if dia else "—"


# --- NORMALIZACAO -------------------------------------------------------------
def limpar_nome(nome):
    """Separa o nome da transportadora do tipo que a versao antiga colou nele.

    Devolve (nome, tipo) - tipo e None quando o nome nao carrega marca nenhuma.
    """
    texto = " ".join(str(nome or "").split())
    if texto.upper().endswith(SUFIXO_XML):
        return texto[:-len(SUFIXO_XML)].strip(), TIPO_XML
    return texto, None


def sigla_unidade(filial):
    """"ES - Espírito Santo" -> "ES". Vazio vira SEM_UNIDADE, nunca "".

    Agrupar por string vazia esconderia os registros antigos numa linha sem
    rotulo; nomeada, a lacuna fica visivel no relatorio.
    """
    texto = str(filial or "").strip()
    if not texto:
        return SEM_UNIDADE
    return texto.split(" - ")[0].strip().upper() or SEM_UNIDADE


def _para_dia(evento):
    """Data do disparo como date, lendo data_ref (nova) ou data (antiga)."""
    iso = str(evento.get("data_ref") or "").strip()[:10]
    if iso:
        try:
            return date.fromisoformat(iso)
        except ValueError:
            pass
    texto = str(evento.get("data") or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    return None


def normalizar(evento):
    """Um registro do historico em forma canonica, venha de onde vier."""
    nome, tipo_no_nome = limpar_nome(evento.get("transportadora"))
    tipo_gravado = str(evento.get("tipo") or "").strip().lower()
    # O sufixo no nome vence a coluna: num banco que ainda nao rodou a migracao
    # a coluna tipo nasce com o DEFAULT 'cobranca' mesmo nas linhas de XML, e
    # acreditar nela contaria cobranca de XML como cobranca de atraso.
    if tipo_no_nome:
        tipo = tipo_no_nome
    elif tipo_gravado in TIPOS:
        tipo = tipo_gravado
    else:
        tipo = TIPO_COBRANCA

    try:
        qtd = int(evento.get("qtd_notas") or 0)
    except (TypeError, ValueError):
        qtd = 0

    return {
        "data": str(evento.get("data") or ""),
        "dia": _para_dia(evento),
        "hora": str(evento.get("hora") or ""),
        "transportadora": nome,
        # Identidade da transportadora para somar. As planilhas de origem
        # escrevem o mesmo nome de formas diferentes ("Transportador Fotus" e
        # "TRANSPORTADOR FOTUS"), e sem isto a mesma empresa aparece duas vezes
        # no ranking com o volume partido ao meio. So caixa, acento e
        # pontuacao entram na conta: nomes de fato diferentes continuam
        # separados, porque juntar empresas distintas seria pior.
        "chave": _nomes.normalizar_nome(nome) or nome.upper(),
        "qtd_notas": qtd,
        "filial": str(evento.get("filial") or ""),
        "unidade": sigla_unidade(evento.get("filial")),
        "usuario": str(evento.get("usuario") or "").strip() or SEM_USUARIO,
        "tipo": tipo,
        # Para quais enderecos o disparo saiu. Vazio nos registros anteriores a
        # 36.4 e nas bases que ainda nao rodaram a migracao - por isso a tela
        # mostra "nao registrado" em vez de deixar a celula em branco, que
        # pareceria "nao foi enviado".
        "destinatarios": str(evento.get("destinatarios") or "").strip(),
        "pendente": bool(evento.get("pendente")),
    }


def normalizar_lista(eventos):
    """Lista canonica, do disparo mais recente para o mais antigo."""
    limpos = [normalizar(ev) for ev in (eventos or [])]
    limpos.sort(key=lambda e: (e["dia"] or date.min, e["hora"]), reverse=True)
    return limpos


# --- RECORTE ------------------------------------------------------------------
def periodo(nome, hoje=None):
    """Intervalo (inicio, fim) de um periodo predefinido. (None, None) = tudo."""
    hoje = hoje or date.today()
    if nome == PERIODO_MES:
        return date(hoje.year, hoje.month, 1), hoje
    if nome == PERIODO_TRIMESTRE:
        ano, mes = hoje.year, hoje.month - 2
        if mes <= 0:
            ano, mes = ano - 1, mes + 12
        return date(ano, mes, 1), hoje
    if nome == PERIODO_ANO:
        return date(hoje.year, 1, 1), hoje
    return None, None


def texto_periodo(inicio, fim):
    if not inicio and not fim:
        return "Todo o histórico"
    if inicio and fim:
        return f"{texto_data(inicio)} a {texto_data(fim)}"
    return f"a partir de {texto_data(inicio)}" if inicio else f"até {texto_data(fim)}"


def ja_enviado(eventos, transportadora, tipo, unidade):
    """Entre os eventos de HOJE (ja normalizados), existe um disparo igual?

    Tres coisas entram na comparacao, cada uma por um motivo:

    - a CHAVE do nome, nao o texto: a mesma transportadora vem escrita de
      jeitos diferentes conforme a planilha importada, e "BRASPRESS" contra
      "Braspress Transportes" deixaria passar o segundo e-mail do dia;
    - o TIPO: a cobranca de XML gravava o tipo colado no nome e hoje grava o
      nome limpo. Sem separar, uma cobranca de XML pela manha bloquearia a
      cobranca de atraso da tarde para a mesma empresa;
    - a UNIDADE: a mesma transportadora atende varias filiais, com contato
      regional proprio e notas proprias. Sem isto o disparo do ES pela manha
      cancelava o de GO a tarde, e as pendencias de GO ficavam sem cobranca
      naquele dia - sem ninguem perceber, porque o log so dizia "ja enviado".

    Registro sem unidade bloqueia qualquer unidade. Na pratica nao acontece
    (todo disparo desde a 35.0 grava a filial), mas para o que ja esta gravado
    nao da para afirmar de qual filial saiu, e o comportamento anterior era
    justamente bloquear.
    """
    alvo = normalizar({"transportadora": transportadora})["chave"]
    for ev in eventos:
        if ev.get("chave") != alvo or ev.get("tipo") != tipo:
            continue
        if ev.get("unidade") in (unidade, SEM_UNIDADE):
            return True
    return False


def recorte(eventos, inicio=None, fim=None, unidade=None, tipos=None):
    """Filtra eventos JA normalizados por periodo, unidade e tipo.

    Registro sem data legivel fica de fora quando ha recorte de periodo: nao da
    para afirmar que ele pertence ao intervalo. Sem recorte, ele entra.
    """
    escolhidos = []
    for ev in eventos:
        dia = ev.get("dia")
        if inicio or fim:
            if dia is None:
                continue
            if inicio and dia < inicio:
                continue
            if fim and dia > fim:
                continue
        if unidade and ev.get("unidade") != unidade:
            continue
        if tipos and ev.get("tipo") not in tipos:
            continue
        escolhidos.append(ev)
    return escolhidos


# --- APURACAO -----------------------------------------------------------------
def apurar(eventos):
    """Numeros da tela a partir de uma lista ja normalizada e ja recortada."""
    por_mes, por_transp, por_unidade, por_tipo, por_usuario = {}, {}, {}, {}, {}
    dias = set()
    notas = 0
    pendentes = 0
    primeiro = ultimo = None

    for ev in eventos:
        qtd = ev["qtd_notas"]
        notas += qtd
        if ev["pendente"]:
            pendentes += 1

        dia = ev["dia"]
        if dia:
            dias.add(dia)
            if primeiro is None or dia < primeiro:
                primeiro = dia
            if ultimo is None or dia > ultimo:
                ultimo = dia
            mes = por_mes.setdefault((dia.year, dia.month), [0, 0])
            mes[0] += 1
            mes[1] += qtd

        # [disparos, notas, ultimo dia, grafia exibida]. A grafia mostrada e a
        # do disparo mais recente: se o nome foi corrigido na planilha, o
        # ranking mostra o nome novo, nao o historico.
        transp = por_transp.setdefault(ev["chave"], [0, 0, None, ev["transportadora"]])
        transp[0] += 1
        transp[1] += qtd
        if dia and (transp[2] is None or dia > transp[2]):
            transp[2] = dia
            transp[3] = ev["transportadora"]

        for mapa, chave in ((por_unidade, ev["unidade"]),
                            (por_tipo, ev["tipo"]),
                            (por_usuario, ev["usuario"])):
            linha = mapa.setdefault(chave, [0, 0])
            linha[0] += 1
            linha[1] += qtd

    disparos = len(eventos)

    def _ordenado(mapa):
        return sorted(((k, v[0], v[1]) for k, v in mapa.items()),
                      key=lambda linha: (-linha[2], -linha[1], linha[0]))

    return {
        "disparos": disparos,
        "notas": notas,
        "transportadoras": len(por_transp),
        "unidades": len([u for u in por_unidade if u != SEM_UNIDADE]),
        "dias": len(dias),
        "media_notas": (notas / disparos) if disparos else 0.0,
        "primeiro": primeiro,
        "ultimo": ultimo,
        "pendentes": pendentes,
        # Cronologico: o grafico de evolucao precisa do mes antigo a esquerda.
        "por_mes": [(rotulo_mes(a, m), v[0], v[1])
                    for (a, m), v in sorted(por_mes.items())],
        "por_transportadora": sorted(
            ((v[3], v[0], v[1], v[2]) for v in por_transp.values()),
            key=lambda linha: (-linha[2], -linha[1], linha[0])),
        "por_unidade": _ordenado(por_unidade),
        "por_tipo": _ordenado(por_tipo),
        "por_usuario": _ordenado(por_usuario),
    }


# --- RELATORIO HTML -----------------------------------------------------------
_AZUL = "#1B3B6F"
_LARANJA = "#F39C12"
_VERDE = "#27AE60"
_ROXO = "#8E44AD"

COR_TIPO = {
    TIPO_COBRANCA: _AZUL,
    TIPO_XML: _ROXO,
    TIPO_PREVENTIVO: _LARANJA,
    TIPO_COMPROVANTE: _VERDE,
}

_ESTILO = """
body{font-family:'Segoe UI',Roboto,Helvetica,Arial,sans-serif;background:#F0F2F5;margin:0;padding:0;color:#1F2933}
.header{background:%(azul)s;color:#fff;padding:22px;text-align:center}
.header h1{margin:0;font-size:22px}
.header p{margin:6px 0 0;opacity:.85;font-size:13px}
.container{padding:16px;max-width:860px;margin:0 auto}
.card{background:#fff;border-radius:12px;padding:16px;margin-bottom:14px;box-shadow:0 2px 5px rgba(0,0,0,.05);overflow:hidden}
.kpi-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.kpi-box{background:#F7F9FC;padding:15px;border-radius:8px;text-align:center;border:1px solid #DCE1E8}
.kpi-val{font-size:24px;font-weight:700;color:%(azul)s}
.kpi-label{font-size:11px;color:#6B7684;text-transform:uppercase;letter-spacing:1px;margin-top:2px}
table{width:100%%;border-collapse:collapse;font-size:13px}
th{text-align:left;border-bottom:2px solid #eee;padding:8px 5px;color:#6B7684;font-weight:600}
th.n{text-align:right}
td{border-bottom:1px solid #eee;padding:8px 5px}
td.n{text-align:right;white-space:nowrap}
td.n:last-child{width:34%%}
img{max-width:100%%;height:auto;display:block;margin:0 auto}
h3{color:%(azul)s;font-size:15px;margin:0 0 14px;border-bottom:2px solid %(laranja)s;display:inline-block;padding-bottom:5px}
.aviso{background:#FDF3E3;border:1px solid %(laranja)s;color:#8A5A10;border-radius:8px;padding:11px 14px;font-size:13px;margin-bottom:14px}
.barra{background:#eee;height:4px;border-radius:2px;margin-top:3px}
.barra i{display:block;height:4px;border-radius:2px;background:%(azul)s}
.footer{text-align:center;padding:18px;color:#9AA4B2;font-size:12px}
@media print{body{background:#fff}.card{box-shadow:none;border:1px solid #DCE1E8;page-break-inside:avoid}}
""" % {"azul": _AZUL, "laranja": _LARANJA}


def _esc(texto):
    return html.escape(str(texto), quote=True)


def _kpi(valor, rotulo, cor=None):
    estilo = f' style="color:{cor}"' if cor else ""
    return (f'<div class="kpi-box"><div class="kpi-val"{estilo}>{valor}</div>'
            f'<div class="kpi-label">{_esc(rotulo)}</div></div>')


def _linhas_participacao(linhas, total, cor=_AZUL, rotulo_de=None):
    """Nome, disparos, notas e a fatia do total - em tabela de tres colunas."""
    saida = ""
    for linha in linhas:
        nome, disparos, notas = linha[0], linha[1], linha[2]
        pct = (notas / total * 100) if total else 0
        texto = rotulo_de(nome) if rotulo_de else nome
        saida += (f"<tr><td>{_esc(texto)}</td>"
                  f'<td class="n">{numero(disparos)}</td>'
                  f'<td class="n"><b>{numero(notas)}</b> '
                  f'<span style="color:#9AA4B2;font-size:11px">({pct:.1f}%)</span>'
                  f'<div class="barra"><i style="width:{pct:.1f}%;background:{cor}"></i></div>'
                  f"</td></tr>")
    return saida


def _card_grafico(imagem, alt):
    if not imagem:
        return ""
    return f'<div class="card"><img src="data:image/png;base64,{imagem}" alt="{_esc(alt)}"></div>'


def montar_html(resumo, titulo, subtitulo, graficos=None, versao="", gerado_em=None,
                limite_transportadoras=15):
    """Relatorio de uma pagina, para abrir no navegador e imprimir em PDF.

    Recebe os graficos ja codificados em base64 (ou nada) para nao depender de
    matplotlib: assim a montagem do HTML pode ser testada sozinha.
    """
    graficos = graficos or {}
    gerado_em = gerado_em or datetime.now()
    notas = resumo["notas"]

    aviso = ""
    if resumo.get("pendentes"):
        aviso = (f'<div class="aviso">⚠️ {numero(resumo["pendentes"])} disparo(s) '
                 "ainda não chegaram ao banco e estão contados apenas nesta máquina. "
                 "Eles sobem sozinhos na próxima sincronização.</div>")

    kpis = (_kpi(numero(notas), "Notas nos e-mails")
            + _kpi(numero(resumo["disparos"]), "Disparos")
            + _kpi(numero(resumo["transportadoras"]), "Transportadoras", _VERDE)
            + _kpi(numero(resumo["dias"]), "Dias com envio", _LARANJA))

    linhas_mes = ""
    for rotulo, disparos, notas_mes in resumo["por_mes"]:
        pct = (notas_mes / notas * 100) if notas else 0
        linhas_mes += (f"<tr><td>{_esc(rotulo)}</td>"
                       f'<td class="n">{numero(disparos)}</td>'
                       f'<td class="n"><b>{numero(notas_mes)}</b> '
                       f'<span style="color:#9AA4B2;font-size:11px">({pct:.1f}%)</span></td></tr>')

    topo = resumo["por_transportadora"][:limite_transportadoras]
    linhas_transp = ""
    for nome, disparos, notas_t, ultimo in topo:
        pct = (notas_t / notas * 100) if notas else 0
        linhas_transp += (f"<tr><td>{_esc(nome)}<br>"
                          f'<span style="color:#9AA4B2;font-size:11px">último: '
                          f"{texto_data(ultimo)}</span></td>"
                          f'<td class="n">{numero(disparos)}</td>'
                          f'<td class="n"><b>{numero(notas_t)}</b> '
                          f'<span style="color:#9AA4B2;font-size:11px">({pct:.1f}%)</span>'
                          f'<div class="barra"><i style="width:{pct:.1f}%"></i></div></td></tr>')

    resto = len(resumo["por_transportadora"]) - len(topo)
    rodape_transp = ""
    if resto > 0:
        rodape_transp = (f'<p style="color:#9AA4B2;font-size:12px;margin:10px 0 0">'
                         f"+ {numero(resto)} transportadoras fora do top "
                         f"{limite_transportadoras}.</p>")

    cabecalho = ('<thead><tr><th>%s</th><th class="n">Disparos</th>'
                 '<th class="n">Notas</th></tr></thead>')

    corpo = f"""<div class="card">{aviso}<div class="kpi-grid">{kpis}</div></div>
{_card_grafico(graficos.get("mes"), "Evolução mensal")}
<div class="card"><h3>📅 Mês a mês</h3><table>{cabecalho % "Mês"}<tbody>{linhas_mes}</tbody></table></div>
{_card_grafico(graficos.get("transportadoras"), "Transportadoras")}
<div class="card"><h3>🏆 Transportadoras acionadas</h3><table>{cabecalho % "Transportadora"}<tbody>{linhas_transp}</tbody></table>{rodape_transp}</div>
{_card_grafico(graficos.get("unidades"), "Unidades")}
<div class="card"><h3>🏢 Por unidade</h3><table>{cabecalho % "Unidade"}<tbody>{_linhas_participacao(resumo["por_unidade"], notas, _VERDE)}</tbody></table></div>
{_card_grafico(graficos.get("tipos"), "Tipos de disparo")}
<div class="card"><h3>✉️ Por tipo de disparo</h3><table>{cabecalho % "Tipo"}<tbody>{_linhas_participacao(resumo["por_tipo"], notas, _ROXO, lambda t: ROTULO_TIPO.get(t, t))}</tbody></table></div>
<div class="card"><h3>👤 Por responsável</h3><table>{cabecalho % "Usuário"}<tbody>{_linhas_participacao(resumo["por_usuario"], notas, _LARANJA)}</tbody></table></div>"""

    return f"""<!DOCTYPE html>
<html lang="pt-br"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{_esc(titulo)}</title><style>{_ESTILO}</style></head>
<body><div class="header"><h1>{_esc(titulo)}</h1><p>{_esc(subtitulo)}</p>
<p style="font-size:12px">Gerado em {gerado_em.strftime('%d/%m/%Y às %H:%M')}</p></div>
<div class="container">{corpo}</div>
<div class="footer">FOTUS Energia Solar · Contabilização de Envios{(' · v' + versao) if versao else ''}</div>
</body></html>"""
