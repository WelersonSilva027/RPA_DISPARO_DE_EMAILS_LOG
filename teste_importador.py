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
       imp.extrair_emails("\fulano@exemplo.com.br")[0], ["fulano@exemplo.com.br"])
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
    "PA": {"Braspress Transportes": ["contato@transportadora-exemplo.com"]},
    "SP": {"Braspress Transportes": ["contato@transportadora-exemplo.com"]},
}
indice = imp.construir_indice(dados)
checar("mesma transportadora, contato do PA",
       imp.resolver("BRASPRESS TRANSPORTES URGENTES LTDA", "PA", indice)[0],
       ["contato@transportadora-exemplo.com"])
checar("mesma transportadora, contato de SP",
       imp.resolver("BRASPRESS TRANSPORTES URGENTES LTDA", "SP", indice)[0],
       ["contato@transportadora-exemplo.com"])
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
    {"SP": {"Braspress Transportes": ["contato@transportadora-exemplo.com"]}},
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

print()
if _falhas:
    print(f"{len(_falhas)} FALHA(S): " + "; ".join(_falhas))
    sys.exit(1)
print("Todos os testes passaram.")
