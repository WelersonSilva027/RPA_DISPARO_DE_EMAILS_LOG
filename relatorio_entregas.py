"""Relatorio diario de entregas por unidade.

Todo fim de dia o time manda no grupo de gestao um print com quantas entregas
sairam no dia naquela unidade e como cada transportadora se saiu. Esse print
era montado a mao. Aqui a planilha do dia vira a imagem pronta para colar -
uma por unidade, no mesmo desenho que o grupo ja conhece.

O modulo nao conhece a interface: le a planilha, apura e desenha. Da para
testar a apuracao inteira sem abrir o aplicativo.

Por que Pillow e nao HTML: o aplicativo e distribuido como executavel e um
navegador embutido (Playwright/Chromium) multiplicaria o tamanho do pacote por
tres. O Pillow ja vem junto por causa dos logos.
"""

import io
import os
import re
import struct
import sys
import unicodedata
from datetime import date, datetime

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

# ---------------------------------------------------------------- leitura ---

# Os nomes das colunas mudam conforme o relatorio exportado do Datafrete (e
# conforme quem exportou). Em vez de exigir um cabecalho exato, cada papel
# aceita os nomes que ja apareceram, comparados sem acento e sem pontuacao.
ALIASES = {
    "transportadora": (
        "transportadora", "transportador", "nome transportadora",
        "nome do transportador", "transp",
    ),
    "situacao": (
        "situacao", "situacao entrega", "status", "status entrega",
        "status da entrega", "situacao da entrega",
    ),
    "entrega": (
        "dt ent", "dt entrega", "data entrega", "data da entrega",
        "dt da entrega", "entrega", "data de entrega", "dt entrega real",
        "data real de entrega", "dt baixa", "data baixa",
    ),
    "remetente": (
        "remetente", "unidade", "filial", "empresa", "origem", "cd",
    ),
    "atraso": (
        "dias atraso", "dia(s) atraso", "dias em atraso", "atraso",
        "dias de atraso",
    ),
    "ctrc": (
        "ctrc", "numero ctrc", "numero do ctrc", "nr ctrc", "num ctrc",
        "n ctrc", "dacte", "numero dacte", "cte", "numero cte", "nr cte",
        "conhecimento",
    ),
}

# A data de emissao nao entra em ALIASES: nome nenhum a distingue da emissao
# da nota fiscal. Quem decide e a posicao, em coluna_emissao_ctrc.
EMISSAO_ALIASES = ("dt emi", "data emi", "emissao", "dt emissao",
                   "data emissao", "data de emissao")

# Selos que o modelo aprovado mostra ao lado do nome. Servem para o leitor do
# grupo nao cobrar prazo de quem nao e transportadora contratada.
SELOS = (
    ("frota própria", ("fotus",)),
    ("FOB", ("fob", "cliente retira")),
)

DIAS_SEMANA = ("Segunda-feira", "Terça-feira", "Quarta-feira", "Quinta-feira",
               "Sexta-feira", "Sábado", "Domingo")


def _simples(texto):
    """Minusculo, sem acento e sem pontuacao: para comparar nomes de coluna."""
    texto = unicodedata.normalize("NFKD", str(texto))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = re.sub(r"[^a-z0-9]+", " ", texto.lower())
    return texto.strip()


# Palavras que desqualificam uma coluna para o papel, mesmo que o nome comece
# igual. "Data entrega prevista" comeca como "data entrega", e usa-la como data
# real faria o relatorio contar o dia errado sem avisar ninguem.
PROIBIDOS = {
    "entrega": ("prev", "sla", "estim", "ajust", "promet", "limite"),
    # Queremos o numero do CTRC, nao a data dele nem a chave de acesso.
    "ctrc": ("data", "dt ", "emi", "chave", "serie", "valor", "status"),
}


def coluna_emissao_ctrc(df, col_ctrc):
    """Acha a data de emissao do CTRC - nao a da nota fiscal.

    A exportacao do Datafrete traz DUAS colunas chamadas "Dt. emi.": a
    primeira vem logo depois do numero da NF e e a emissao da nota; a segunda
    vem logo depois do numero do CTRC e e a emissao do conhecimento (o pandas
    renomeia a repetida para "Dt. emi..1"). Pelo nome sao indistinguiveis,
    entao quem decide e a posicao: vale a primeira coluna de emissao que
    aparece DEPOIS da coluna de CTRC. Em 5.122 linhas conferidas o CTRC nunca
    foi emitido antes da nota, e usar a da NF jogaria o DACTE no mes anterior.

    Sem coluna de CTRC nao ha como escolher, e devolver nada e melhor do que
    devolver a data errada: o comparativo do mes simplesmente nao sai.
    """
    colunas = list(df.columns)
    candidatas = [(i, c) for i, c in enumerate(colunas)
                  if any(_simples(c).startswith(a) for a in EMISSAO_ALIASES)]
    if not candidatas:
        return None

    # Nome explicito ganha de qualquer posicao: "Dt. emissao CTRC" e claro.
    for _, c in candidatas:
        if any(m in _simples(c) for m in ("ctrc", "cte", "dacte", "conhecimento")):
            return c

    if col_ctrc is None or col_ctrc not in colunas:
        return None
    pos = colunas.index(col_ctrc)
    depois = [c for i, c in candidatas if i > pos]
    return depois[0] if depois else None


def detectar_colunas(df):
    """Diz qual coluna da planilha cumpre cada papel. Ausente = papel sem chave."""
    mapa = {_simples(c): c for c in df.columns}
    achadas = {}
    for papel, nomes in ALIASES.items():
        proibidos = PROIBIDOS.get(papel, ())
        for nome in nomes:
            if nome in mapa:
                achadas[papel] = mapa[nome]
                break
        else:
            # Segunda passada, mais frouxa: "Dt. ent. (realizada)" vira
            # "dt ent realizada" e nao bate exato, mas comeca pelo alias.
            for chave, original in mapa.items():
                if any(termo in chave for termo in proibidos):
                    continue
                if any(chave.startswith(nome) for nome in nomes):
                    achadas[papel] = original
                    break

    emissao = coluna_emissao_ctrc(df, achadas.get("ctrc"))
    if emissao is not None:
        achadas["emissao"] = emissao
    return achadas


def para_data(serie):
    """Converte a coluna de entrega para data, sem inverter dia e mes.

    O projeto ja tem um conversor parecido em app_logistica.py, mas importar de
    la criaria ciclo (a tela importa este modulo). Aqui o problema tambem e
    menor: uma coluna so, e o que interessa e a data, nao a hora.
    """
    if pd.api.types.is_datetime64_any_dtype(serie):
        return pd.to_datetime(serie, errors="coerce")

    texto = serie.astype(str).str.strip()
    iso = texto.str.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}")
    saida = pd.Series(pd.NaT, index=serie.index, dtype="datetime64[ns]")
    if iso.any():
        saida.loc[iso] = pd.to_datetime(texto.loc[iso], format="mixed",
                                        yearfirst=True, errors="coerce")
    resto = ~iso
    if resto.any():
        saida.loc[resto] = pd.to_datetime(texto.loc[resto], format="mixed",
                                          dayfirst=True, errors="coerce")
    return saida


def classificar(situacao, dias_atraso=None):
    """'no_prazo', 'fora' ou None quando a linha nao e uma entrega concluida."""
    texto = _simples(situacao)
    if "entreg" not in texto:
        return None
    if "fora" in texto or "atras" in texto:
        return "fora"
    if "no prazo" in texto or "dentro" in texto:
        return "no_prazo"
    # Planilha que so diz "Entregue": o atraso vem na coluna de dias.
    try:
        if dias_atraso is not None and float(dias_atraso) > 0:
            return "fora"
    except (TypeError, ValueError):
        pass
    return "no_prazo"


def selo_do_transportador(nome):
    """Etiqueta ao lado do nome, ou None."""
    texto = _simples(nome)
    for selo, termos in SELOS:
        if any(termo in texto for termo in termos):
            return selo
    return None


def resolver_unidade(valor, mapa_filiais):
    """Descobre a filial pelo CNPJ do remetente; se nao der, pela sigla da UF."""
    texto = str(valor or "")
    digitos = re.sub(r"\D", "", texto)
    if digitos:
        for cnpj, nome in mapa_filiais.items():
            if cnpj and cnpj in digitos:
                return nome
    # A sigla tem de estar sozinha, como palavra. Sem o \b, "OUTRA EMPRESA"
    # casava com ES (o final de "EMPRES-A") e a entrega ia para a filial
    # errada - o tipo de erro que so aparece depois, no numero da diretoria.
    siglas = {nome.split(" - ")[0].upper(): nome for nome in mapa_filiais.values()}
    for achado in re.findall(r"\b[A-Z]{2}\b", texto.upper()):
        if achado in siglas:
            return siglas[achado]
    return None


def ler_planilhas(caminhos):
    """Le um ou varios arquivos e devolve tudo num DataFrame so."""
    partes = []
    for caminho in caminhos:
        if str(caminho).lower().endswith(".csv"):
            df = pd.read_csv(caminho, sep=None, engine="python")
        else:
            df = pd.read_excel(caminho)
        df.columns = [str(c).strip() for c in df.columns]
        df["__arquivo__"] = os.path.basename(caminho)
        partes.append(df)
    if not partes:
        return pd.DataFrame()
    return pd.concat(partes, ignore_index=True)


MESES = ("janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho",
         "agosto", "setembro", "outubro", "novembro", "dezembro")


def dactes_do_mes(dados, colunas, data, avisos):
    """Conta DACTEs unicos emitidos no mes, por unidade.

    Conta sobre a planilha INTEIRA, nao sobre as entregas do dia: o numero
    existe para comparar o que foi emitido no mes com o que foi entregue hoje,
    entao inclui o que ainda esta em transito e o que ja foi entregue antes.

    A contagem e de CTRCs distintos, nao de linhas: um conhecimento pode vir
    repetido quando carrega mais de uma nota.

    Sem data de referencia, o mes e o da emissao mais recente do arquivo.
    """
    col_emissao, col_ctrc = colunas.get("emissao"), colunas.get("ctrc")
    if not col_emissao or not col_ctrc:
        faltando = []
        if not col_ctrc:
            faltando.append("número do CTRC")
        if not col_emissao:
            faltando.append("data de emissão do CTRC")
        nomes = ", ".join(str(c) for c in dados.columns if not str(c).startswith("__"))
        avisos.append("Não encontrei a coluna de " + " e de ".join(faltando)
                      + ": a imagem sai sem o total de DACTEs do mês. "
                      "A planilha tem: " + nomes)
        return {}, ""

    emissao = para_data(dados[col_emissao])
    if emissao.notna().sum() == 0:
        avisos.append("A coluna \"" + str(col_emissao) + "\" não tem datas "
                      "legíveis: a imagem sai sem o total de DACTEs do mês.")
        return {}, ""

    ref = data or emissao.max().date()
    # Comparacao com NaT devolve False, entao linhas sem emissao ficam de fora.
    no_mes = dados[(emissao.dt.year == ref.year) & (emissao.dt.month == ref.month)]

    contagem = {}
    for unidade, bloco in no_mes.groupby("__unidade__", sort=False):
        numeros = bloco[col_ctrc].dropna().astype(str).str.strip()
        contagem[unidade] = int(numeros[numeros != ""].nunique())
    return contagem, MESES[ref.month - 1] + "/" + str(ref.year)


def apurar(df, data=None, mapa_filiais=None, cidades=None, meta=90.0,
           unidade_padrao=None):
    """Apura a planilha e devolve (relatorios, avisos).

    `data` None apura tudo o que estiver no arquivo - util quando a propria
    exportacao ja veio filtrada pelo dia e nao traz coluna de entrega.
    """
    mapa_filiais = mapa_filiais or {}
    cidades = cidades or {}
    avisos = []

    if df is None or df.empty:
        return [], ["A planilha nao tem linhas."]

    colunas = detectar_colunas(df)
    faltando = [p for p in ("transportadora", "situacao") if p not in colunas]
    if faltando:
        nomes = ", ".join(str(c) for c in df.columns)
        avisos.append(
            "Nao encontrei a coluna de "
            + " e de ".join("transportadora" if f == "transportadora" else "situação"
                            for f in faltando)
            + ". A planilha tem: " + nomes)
        return [], avisos

    dados = df.copy()
    col_atraso = colunas.get("atraso")
    dados["__classe__"] = [
        classificar(s, dados[col_atraso].iloc[i] if col_atraso else None)
        for i, s in enumerate(dados[colunas["situacao"]])
    ]
    # A unidade e resolvida na planilha inteira, e nao so nas entregas do dia,
    # porque a contagem de DACTEs do mes precisa dela em todas as linhas.
    col_rem = colunas.get("remetente")
    if col_rem:
        dados["__unidade__"] = [
            resolver_unidade(v, mapa_filiais) or unidade_padrao or "Sem unidade"
            for v in dados[col_rem]
        ]
    else:
        dados["__unidade__"] = unidade_padrao or "Sem unidade"
        avisos.append("A planilha nao identifica a filial: "
                      "escolha a unidade antes de gerar.")

    entregues = dados[dados["__classe__"].notna()].copy()
    if entregues.empty:
        avisos.append("Nenhuma linha da planilha esta como entregue.")
        return [], avisos

    if data is not None:
        col_data = colunas.get("entrega")
        if col_data:
            entregues["__data__"] = para_data(entregues[col_data]).dt.date
            no_dia = entregues[entregues["__data__"] == data]
            if no_dia.empty:
                dias = sorted({d for d in entregues["__data__"] if pd.notna(d)})
                dica = ""
                if dias:
                    dica = (" A planilha tem entregas de "
                            + ", ".join(d.strftime("%d/%m") for d in dias[-5:]) + ".")
                avisos.append("Nenhuma entrega em "
                              + data.strftime("%d/%m/%Y") + "." + dica)
                return [], avisos
            entregues = no_dia
        else:
            avisos.append("A planilha nao tem coluna de data de entrega: "
                          "apurei todas as linhas entregues do arquivo.")

    dactes, mes_dactes = dactes_do_mes(dados, colunas, data, avisos)

    relatorios = []
    for unidade, bloco in entregues.groupby("__unidade__", sort=True):
        linhas = []
        for nome, grupo in bloco.groupby(colunas["transportadora"], sort=True):
            total = len(grupo)
            fora = int((grupo["__classe__"] == "fora").sum())
            linhas.append({
                "nome": str(nome).strip(),
                "entregas": total,
                "no_prazo": total - fora,
                "fora": fora,
                "pct": (total - fora) * 100.0 / total if total else 0.0,
                "selo": selo_do_transportador(nome),
            })
        linhas.sort(key=lambda l: (-l["entregas"], l["nome"]))

        total = len(bloco)
        fora = int((bloco["__classe__"] == "fora").sum())
        sigla = unidade.split(" - ")[0].strip()
        relatorios.append({
            "unidade": unidade,
            "sigla": sigla,
            "titulo": "Unidade Fotus " + sigla if len(sigla) <= 3 else unidade,
            "cidade": cidades.get(sigla, ""),
            "data": data,
            "entregas": total,
            "no_prazo": total - fora,
            "fora": fora,
            "pct": (total - fora) * 100.0 / total if total else 0.0,
            "meta": meta,
            # None quando nao deu para apurar: a imagem sai sem o cartao, em
            # vez de mostrar um zero que pareceria um mes sem emissao.
            "dactes_mes": dactes.get(unidade, 0) if mes_dactes else None,
            "mes_dactes": mes_dactes,
            "linhas": linhas,
        })

    relatorios.sort(key=lambda r: r["unidade"])
    return relatorios, avisos


# ----------------------------------------------------------------- desenho ---

ESCALA = 2  # a imagem sai com 2240 px de largura: nitida em qualquer tela

AZUL = (4, 66, 129)
AZUL_CARTAO = (23, 80, 138)
AZUL_TRILHA = (49, 100, 151)
LARANJA = (224, 112, 27)
LARANJA_FAIXA = (250, 182, 31)
BARRA_RESTO = (251, 226, 203)
TEXTO = (38, 38, 38)
SUAVE = (107, 114, 128)
APAGADO = (199, 199, 199)
BORDA = (226, 231, 238)
SEPARADOR = (246, 248, 250)
SELO_FUNDO = (255, 241, 209)
SELO_TEXTO = (138, 90, 0)
CLARO = (220, 229, 238)
BRANCO = (255, 255, 255)

LARGURA = 1120
MARGEM = 28
ALT_CABECALHO = 110
ALT_FAIXA = 4
ALT_BANDA = 176
TOPO_TABELA = ALT_CABECALHO + ALT_FAIXA + ALT_BANDA + 22
ALT_CAB_TABELA = 50
ALT_LINHA = 44
ALT_TOTAL = 44
FOLGA_TABELA = 24
ALT_RODAPE = 48

# A imagem e lida no celular, dentro do grupo. As colunas de numero ficavam
# todas encostadas na borda direita e sobrava um vao morto no meio da tabela:
# espalha-las ocupa a largura que ja existia e deixa cada numero respirar.
PAD_CARTAO = 20
X_ENTREGAS = 712
X_NO_PRAZO = 816
X_FORA = 920
X_BARRA = 940
LARG_BARRA = 52
ALT_BARRA = 12
X_PCT = 1072

FONTES = {
    "regular": "segoeui.ttf",
    "semibold": "seguisb.ttf",
    "bold": "segoeuib.ttf",
    "mono": "consola.ttf",
    "mono_bold": "consolab.ttf",
}
_CACHE_FONTE = {}
_CACHE_LOGO = {}


def _e(valor):
    """Converte a medida do desenho (base 1120) para pixel da imagem final."""
    return int(round(valor * ESCALA))


def _recurso(nome):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, nome)


def _fonte(estilo, tamanho):
    chave = (estilo, tamanho)
    if chave in _CACHE_FONTE:
        return _CACHE_FONTE[chave]
    arquivo = FONTES[estilo]
    tentativas = [
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", arquivo),
        arquivo,
    ]
    fonte = None
    for caminho in tentativas:
        try:
            fonte = ImageFont.truetype(caminho, _e(tamanho))
            break
        except OSError:
            continue
    if fonte is None:
        # Fora do Windows (ou com a fonte removida) a imagem ainda sai, so
        # muda o tipo: melhor que o relatorio nao existir.
        try:
            fonte = ImageFont.load_default(size=_e(tamanho))
        except TypeError:
            fonte = ImageFont.load_default()
    _CACHE_FONTE[chave] = fonte
    return fonte


def _logo(nome, cor_alvo, largura):
    """Carrega um logo e repinta a parte clara na cor pedida.

    Os PNGs do projeto sao as versoes brancas, feitas para o banner colorido
    do Excel. No fundo branco do relatorio elas sumiriam.
    """
    chave = (nome, cor_alvo, largura)
    if chave in _CACHE_LOGO:
        return _CACHE_LOGO[chave]
    try:
        img = Image.open(_recurso(nome)).convert("RGBA")
    except OSError:
        return None
    if cor_alvo:
        pixels = img.load()
        for y in range(img.height):
            for x in range(img.width):
                r, g, b, a = pixels[x, y]
                if a and max(r, g, b) - min(r, g, b) < 24:  # cinza/branco
                    pixels[x, y] = cor_alvo + (a,)
    altura = max(1, int(round(img.height * largura / img.width)))
    img = img.resize((largura, altura), Image.LANCZOS)
    _CACHE_LOGO[chave] = img
    return img


def _txt(d, xy, texto, fonte, cor, ancora="la"):
    d.text(xy, texto, font=fonte, fill=cor, anchor=ancora)


def _largura(d, texto, fonte):
    return d.textlength(texto, font=fonte)


def _encurtar(d, texto, fonte, limite):
    """Corta o nome comprido com reticencias, em vez de deixar invadir a coluna."""
    if _largura(d, texto, fonte) <= limite:
        return texto
    while texto and _largura(d, texto + "…", fonte) > limite:
        texto = texto[:-1]
    return texto.rstrip() + "…"


def _retangulo(img, caixa, raio, cor, cantos=(True, True, True, True)):
    """Retangulo arredondado suavizado (o Pillow desenha sem antialias)."""
    x0, y0, x1, y1 = (int(round(v)) for v in caixa)
    larg, alt = x1 - x0, y1 - y0
    if larg <= 0 or alt <= 0:
        return
    ss = 4
    mascara = Image.new("L", (larg * ss, alt * ss), 0)
    ImageDraw.Draw(mascara).rounded_rectangle(
        (0, 0, larg * ss - 1, alt * ss - 1), radius=raio * ss, fill=255,
        corners=cantos)
    mascara = mascara.resize((larg, alt), Image.LANCZOS)
    img.paste(Image.new("RGB", (larg, alt), cor), (x0, y0), mascara)


def _ponto(cx, cy, raio, graus):
    from math import cos, radians, sin
    return (cx + raio * cos(radians(graus)), cy + raio * sin(radians(graus)))


def _medidor(img, cx, cy, raio, espessura, fracao, meta):
    """Semicirculo com o percentual no prazo e um risco laranja na meta."""
    ss = 3
    lado = (raio + espessura) * 2 + _e(10)
    camada = Image.new("RGBA", (lado * ss, lado * ss), (0, 0, 0, 0))
    dd = ImageDraw.Draw(camada)
    c = lado * ss / 2
    r = raio * ss
    grossura = espessura * ss
    # O Pillow desenha o traco para DENTRO da caixa: a elipse informada e a
    # borda externa do arco, nao a linha do meio. Sem compensar, o medidor sai
    # com metade da espessura a menos de raio e descola do texto.
    fora = r + grossura / 2
    caixa = (c - fora, c - fora, c + fora, c + fora)

    def arco(ate, cor):
        dd.arc(caixa, 180, ate, fill=cor, width=grossura)
        for ang in (180, ate):
            px, py = _ponto(c, c, r, ang)
            dd.ellipse((px - grossura / 2, py - grossura / 2,
                        px + grossura / 2, py + grossura / 2), fill=cor)

    arco(360, AZUL_TRILHA + (255,))
    if fracao > 0.001:
        arco(180 + 180 * min(fracao, 1.0), BRANCO + (255,))

    ang_meta = 180 + 180 * min(max(meta, 0.0), 100.0) / 100.0
    p1 = _ponto(c, c, r - grossura * 0.75, ang_meta)
    p2 = _ponto(c, c, r + grossura * 0.75, ang_meta)
    dd.line((p1, p2), fill=LARANJA_FAIXA + (255,), width=int(grossura * 0.28))

    camada = camada.resize((lado, lado), Image.LANCZOS)
    img.paste(camada, (int(cx - lado / 2), int(cy - lado / 2)), camada)


def _pct(valor, casas=1):
    return ("{:." + str(casas) + "f}").format(valor).replace(".", ",") + "%"


def _num(valor):
    """Milhar separado por ponto, como se escreve em portugues."""
    return "{:,}".format(int(valor)).replace(",", ".")


def _data_por_extenso(data):
    if not data:
        return ""
    return DIAS_SEMANA[data.weekday()] + ", " + data.strftime("%d/%m/%Y")


def desenhar(rel, destino, gerado_em=None):
    """Desenha o relatorio de uma unidade e grava o PNG em `destino`."""
    linhas = rel["linhas"]
    altura = (TOPO_TABELA + ALT_CAB_TABELA + len(linhas) * ALT_LINHA
              + ALT_TOTAL + FOLGA_TABELA + ALT_RODAPE)
    img = Image.new("RGB", (_e(LARGURA), _e(altura)), BRANCO)
    d = ImageDraw.Draw(img)

    _cabecalho(img, d, rel)
    _banda(img, d, rel)
    _tabela(img, d, rel)
    _rodape(d, rel, altura, gerado_em or datetime.now())

    os.makedirs(os.path.dirname(os.path.abspath(destino)), exist_ok=True)
    img.save(destino)
    return destino


def _cabecalho(img, d, rel):
    logo = _logo("logo_fotus_branca.png", AZUL, _e(132))
    if logo is not None:
        img.paste(logo, (_e(MARGEM), _e(ALT_CABECALHO / 2) - logo.height // 2), logo)

    marca = _logo("logo_datafrete_excel.png", (43, 52, 64), _e(124))
    if marca is not None:
        img.paste(marca, (_e(LARGURA - MARGEM) - marca.width,
                          _e(ALT_CABECALHO / 2) - marca.height // 2), marca)

    meio = _e(LARGURA / 2)
    _txt(d, (meio, _e(26)), "Controle de Entregas · Relatório diário",
         _fonte("regular", 12), SUAVE, "ma")
    _txt(d, (meio, _e(44)), rel["titulo"], _fonte("semibold", 24), AZUL, "ma")
    legenda = _data_por_extenso(rel["data"])
    if rel.get("cidade"):
        legenda = rel["cidade"] + (" · " + legenda if legenda else "")
    _txt(d, (meio, _e(80)), legenda, _fonte("regular", 13), TEXTO, "ma")

    d.rectangle((0, _e(ALT_CABECALHO), _e(LARGURA),
                 _e(ALT_CABECALHO + ALT_FAIXA)), fill=LARANJA_FAIXA)


def _banda(img, d, rel):
    topo = ALT_CABECALHO + ALT_FAIXA
    d.rectangle((0, _e(topo), _e(LARGURA), _e(topo + ALT_BANDA)), fill=AZUL)

    cx, cy = _e(144), _e(topo + 140)
    _medidor(img, cx, cy, _e(89), _e(22), rel["pct"] / 100.0, rel["meta"])
    _txt(d, (cx, _e(topo + 112)), _pct(rel["pct"]),
         _fonte("mono_bold", 32), BRANCO, "mm")
    # Fonte pequena de proposito: a legenda passa entre as duas pontas do
    # arco, e com um corpo maior ela encostaria nelas.
    _txt(d, (cx, _e(topo + 138)), "no prazo · meta " + _pct(rel["meta"]),
         _fonte("regular", 13), CLARO, "mm")

    transportadoras = len(rel["linhas"])
    cartoes = []
    # O volume do mes vem primeiro: e o pano de fundo contra o qual se le o
    # dia. Os tres numeros do dia ficam juntos logo em seguida.
    if rel.get("dactes_mes") is not None:
        cartoes.append(("DACTEs emitidos", _num(rel["dactes_mes"]), BRANCO,
                        rel.get("mes_dactes", "")))
    cartoes += [
        ("Entregas", _num(rel["entregas"]), BRANCO,
         "{} transportadora{}".format(transportadoras,
                                      "s" if transportadoras != 1 else "")),
        ("No prazo", _num(rel["no_prazo"]), BRANCO, _pct(rel["pct"])),
        ("Fora do prazo", _num(rel["fora"]),
         LARANJA_FAIXA if rel["fora"] else BRANCO,
         _pct(100.0 - rel["pct"]) if rel["entregas"] else "0,0%"),
    ]
    # Com quatro cartoes a faixa precisa de cartoes mais estreitos, senao eles
    # encostam no medidor. A borda externa do arco fica em x=244.
    larg, gap = (196 if len(cartoes) == 4 else 262), 10
    x = LARGURA - MARGEM - larg * len(cartoes) - gap * (len(cartoes) - 1)
    for rotulo, valor, cor_valor, apoio in cartoes:
        _retangulo(img, (_e(x), _e(topo + 38), _e(x + larg), _e(topo + 136)),
                   _e(12), AZUL_CARTAO)
        _txt(d, (_e(x + 24), _e(topo + 54)), rotulo, _fonte("regular", 13), CLARO)
        _txt(d, (_e(x + 24), _e(topo + 73)), valor, _fonte("mono_bold", 30), cor_valor)
        _txt(d, (_e(x + 24), _e(topo + 114)), apoio, _fonte("regular", 12), CLARO)
        x += larg + gap


def _tabela(img, d, rel):
    linhas = rel["linhas"]
    topo = TOPO_TABELA
    baixo = topo + ALT_CAB_TABELA + len(linhas) * ALT_LINHA + ALT_TOTAL + FOLGA_TABELA
    _retangulo(img, (_e(MARGEM), _e(topo), _e(LARGURA - MARGEM), _e(baixo)),
               _e(14), BORDA)
    _retangulo(img, (_e(MARGEM) + 2, _e(topo) + 2,
                     _e(LARGURA - MARGEM) - 2, _e(baixo) - 2), _e(13), BRANCO)

    f_cab = _fonte("regular", 13)
    base = topo + ALT_CAB_TABELA - 18
    _txt(d, (_e(MARGEM + PAD_CARTAO), _e(base)), "Transportadora", f_cab, SUAVE)
    for x, rotulo in ((X_ENTREGAS, ("Entregas",)),
                      (X_NO_PRAZO, ("No", "prazo")),
                      (X_FORA, ("Fora do", "prazo")),
                      (X_PCT, ("% no prazo",))):
        for i, parte in enumerate(reversed(rotulo)):
            _txt(d, (_e(x), _e(base - i * 17)), parte, f_cab, SUAVE, "ra")
    d.rectangle((_e(MARGEM) + 2, _e(topo + ALT_CAB_TABELA),
                 _e(LARGURA - MARGEM) - 2, _e(topo + ALT_CAB_TABELA) + 2),
                fill=BORDA)

    f_nome = _fonte("semibold", 17)
    f_num = _fonte("mono_bold", 18)
    f_pct = _fonte("mono_bold", 18)
    f_selo = _fonte("semibold", 12)

    y = topo + ALT_CAB_TABELA
    for i, linha in enumerate(linhas):
        centro = y + ALT_LINHA / 2
        if i:
            d.rectangle((_e(MARGEM) + 2, _e(y), _e(LARGURA - MARGEM) - 2,
                         _e(y) + 2), fill=SEPARADOR)

        x_nome = MARGEM + PAD_CARTAO
        espaco = X_ENTREGAS - 70 - x_nome
        selo = linha.get("selo")
        largura_selo = 0
        if selo:
            largura_selo = _largura(d, selo, f_selo) / ESCALA + 36
        nome = _encurtar(d, linha["nome"].upper(), f_nome,
                         _e(espaco - largura_selo))
        _txt(d, (_e(x_nome), _e(centro)), nome, f_nome, TEXTO, "lm")
        if selo:
            inicio = x_nome + _largura(d, nome, f_nome) / ESCALA + 14
            larg_selo = _largura(d, selo, f_selo) / ESCALA + 26
            _retangulo(img, (_e(inicio), _e(centro - 13),
                             _e(inicio + larg_selo), _e(centro + 13)),
                       _e(8), SELO_FUNDO)
            _txt(d, (_e(inicio + larg_selo / 2), _e(centro)), selo, f_selo,
                 SELO_TEXTO, "mm")

        _txt(d, (_e(X_ENTREGAS), _e(centro)), _num(linha["entregas"]), f_num,
             TEXTO, "rm")
        _txt(d, (_e(X_NO_PRAZO), _e(centro)), _num(linha["no_prazo"]), f_num,
             AZUL if linha["no_prazo"] else APAGADO, "rm")
        _txt(d, (_e(X_FORA), _e(centro)), _num(linha["fora"]), f_num,
             LARANJA if linha["fora"] else APAGADO, "rm")

        _barra(img, X_BARRA, centro, linha["pct"])
        cheio = linha["pct"] >= rel["meta"]
        _txt(d, (_e(X_PCT), _e(centro)), _pct(linha["pct"]), f_pct,
             AZUL if cheio else LARANJA, "rm")
        y += ALT_LINHA

    _retangulo(img, (_e(MARGEM) + 2, _e(y), _e(LARGURA - MARGEM) - 2,
                     _e(y + ALT_TOTAL)), _e(10), AZUL)
    centro = y + ALT_TOTAL / 2
    _txt(d, (_e(MARGEM + PAD_CARTAO), _e(centro)), "Total geral",
         _fonte("semibold", 17), BRANCO, "lm")
    _txt(d, (_e(X_ENTREGAS), _e(centro)), _num(rel["entregas"]), f_num, BRANCO, "rm")
    _txt(d, (_e(X_NO_PRAZO), _e(centro)), _num(rel["no_prazo"]), f_num, BRANCO, "rm")
    _txt(d, (_e(X_FORA), _e(centro)), _num(rel["fora"]), f_num, BRANCO, "rm")
    _barra(img, X_BARRA, centro, rel["pct"], cor=BRANCO,
           resto=(60, 112, 160))
    _txt(d, (_e(X_PCT), _e(centro)), _pct(rel["pct"]), f_pct, BRANCO, "rm")


def _barra(img, x, centro, pct, cor=AZUL, resto=BARRA_RESTO):
    """Barrinha de proporcao: o olho compara a linha sem ler o numero."""
    y0, y1 = _e(centro - ALT_BARRA / 2), _e(centro + ALT_BARRA / 2)
    _retangulo(img, (_e(x), y0, _e(x + LARG_BARRA), y1), _e(ALT_BARRA / 2), resto)
    cheio = max(0.0, min(pct, 100.0)) / 100.0 * LARG_BARRA
    if cheio >= 1:
        _retangulo(img, (_e(x), y0, _e(x + cheio), y1), _e(ALT_BARRA / 2), cor)


def _rodape(d, rel, altura, gerado_em):
    y = _e(altura - ALT_RODAPE / 2 - 2)
    _txt(d, (_e(MARGEM + PAD_CARTAO), y),
         "Fonte: TMS Datafrete · status de entrega no prazo e fora do prazo · "
         "gerado em " + gerado_em.strftime("%d/%m/%Y às %H:%M"),
         _fonte("regular", 13), SUAVE, "lm")
    _txt(d, (_e(LARGURA - MARGEM - PAD_CARTAO), y), "Ao seu lado, em cada canto",
         _fonte("semibold", 14), AZUL, "rm")


# --------------------------------------------------------------- area de --
# ------------------------------------------------------- transferencia ----

def copiar_para_area_de_transferencia(caminho):
    """Poe a imagem na area de transferencia, pronta para colar no grupo.

    E o passo que fecha o trabalho: o relatorio existe para virar um print
    numa conversa, nao um arquivo guardado numa pasta.
    """
    import win32clipboard

    img = Image.open(caminho).convert("RGB")
    buffer = io.BytesIO()
    img.save(buffer, "BMP")
    # O formato CF_DIB e o BMP sem os 14 bytes de cabecalho de arquivo.
    dados = buffer.getvalue()[14:]
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_DIB, dados)
    finally:
        win32clipboard.CloseClipboard()


def montar_lista_de_arquivos(caminhos):
    """Monta o bloco CF_HDROP com os arquivos, como faz o Explorer ao copiar.

    A estrutura DROPFILES tem 20 bytes: o deslocamento onde comeca a lista,
    um POINT de dois inteiros, um sinalizador de area nao-cliente e outro que
    diz se os nomes sao Unicode. Depois vem a lista, cada caminho terminado em
    nulo e um nulo a mais fechando o conjunto.

    Separada do resto para poder ser conferida sem mexer na area de
    transferencia da maquina de quem roda os testes.
    """
    cabecalho = struct.pack("<IiiII", 20, 0, 0, 0, 1)
    lista = "\0".join(os.path.abspath(c) for c in caminhos) + "\0\0"
    return cabecalho + lista.encode("utf-16-le")


def copiar_arquivos_para_area_de_transferencia(caminhos):
    """Poe TODAS as imagens do dia na area de transferencia, como arquivos.

    O Windows so guarda uma imagem por vez, entao copiar imagem a imagem
    obrigaria a voltar no aplicativo entre um Ctrl+V e outro. Copiando como
    ARQUIVOS, um unico Ctrl+V no WhatsApp ou no Teams anexa as unidades todas
    de uma vez - que e como o relatorio vai para o grupo no fim do dia.
    """
    import win32clipboard

    caminhos = [c for c in caminhos if c and os.path.isfile(c)]
    if not caminhos:
        return 0
    dados = montar_lista_de_arquivos(caminhos)
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_HDROP, dados)
    finally:
        win32clipboard.CloseClipboard()
    return len(caminhos)


def nome_do_arquivo(rel):
    """Nome previsivel, para o arquivo ser achado depois sem procurar."""
    dia = rel["data"] or date.today()
    sigla = re.sub(r"[^A-Za-z0-9]+", "", rel["sigla"]) or "Geral"
    return "Entregas_{}_{}.png".format(sigla, dia.strftime("%Y-%m-%d"))
