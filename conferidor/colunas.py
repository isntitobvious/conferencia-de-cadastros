"""Detecta o cabeçalho, a primeira linha de dados e a coluna de cada campo, pelo nome e pelo conteúdo."""
import re

from openpyxl.utils import get_column_letter

from .documentos import cnpj_valido, limpar_cnpj
from .planilha import linhas_com_dado
from .texto import e_formula, normalizar

SINONIMOS = {
    "cnpj": ["CNPJ", "CGC", "CNPJ CPF", "CPF CNPJ", "STCD1", "TAX NUMBER 1", "NUMERO FISCAL 1", "ID FISCAL 1",
             "TAX ID"],
    "razao_social": ["RAZAO SOCIAL", "NOME DA EMPRESA", "NOME EMPRESA", "EMPRESA", "NOME", "NAME1", "NAME 1",
                     "NOME 1", "MAIN NAME", "NOME FORNECEDOR", "NOME CLIENTE", "NOME DO FORNECEDOR",
                     "NOME DO CLIENTE", "DENOMINACAO", "FORNECEDOR", "CLIENTE", "COMPANY NAME", "COMPANY",
                     "LEGAL NAME", "CORPORATE NAME"],
    "funcao_parceiro": ["PARVW", "FUNCAO PARCEIRO", "FUNCAO DE PARCEIRO", "PARTNER FUNCTION"],
    "nome_fantasia": ["NOME FANTASIA", "FANTASIA", "CRITERIO DE PESQUISA", "TERMO DE PESQUISA",
                      "CRITERIO PESQUISA", "TERMO PESQUISA", "SORTL", "SORT1", "SEARCH TERM", "SEARCH TERM 1",
                      "NOME CURTO"],
    "rua": ["RUA", "LOGRADOURO", "ENDERECO", "STRAS", "STREET", "AVENIDA RUA"],
    "numero": ["NUMERO", "NUM", "NRO", "N", "NO", "HOUSE NUM1", "HOUSE NUM", "HOUSE NUMBER", "NUMERO DO LOCAL",
               "STREET NUMBER"],
    "complemento": ["COMPLEMENTO", "HOUSE NUM2", "COMPL"],
    "bairro": ["BAIRRO", "ORT02", "DISTRICT", "CITY2", "CITY 2", "NEIGHBORHOOD", "NEIGHBOURHOOD"],
    "bairro2": ["BAIRRO 2", "DISTRICT 2", "BAIRRO DISTRICT 2"],
    "cidade": ["CIDADE", "MUNICIPIO", "ORT01", "CITY", "LOCALIDADE", "CITY1", "CITY 1"],
    "cep": ["CEP", "PSTLZ", "CODIGO POSTAL", "POSTAL CODE", "COD POSTAL", "ZIP", "ZIP CODE", "POST CODE1",
            "POST CODE"],
    "uf": ["UF", "ESTADO", "REGIO", "REGION", "SIGLA ESTADO", "STATE"],
    "telefone": ["TELEFONE", "FONE", "TEL", "TELF1", "CELULAR", "TELEFONE 1", "TEL 1", "PHONE", "TELEPHONE", "TEL NUMBER"],
    "ie": ["INSCRICAO ESTADUAL", "INSC ESTADUAL", "INSCR ESTADUAL", "INSC EST", "IE", "I E", "STCD3",
           "TAX NUMBER 3", "NUMERO FISCAL 3", "ID FISCAL 3", "STATE REGISTRATION"],
    "email": ["EMAIL", "E MAIL", "SMTP ADDR", "CORREIO ELETRONICO", "E MAIL ADDRESS"],
}
GENERICOS = {"FORNECEDOR", "CLIENTE", "IE", "I E", "COMPL", "NOME", "N", "NO", "NUM", "NRO", "TEL", "EMPRESA", "ESTADO", "FONE",
             "COMPANY", "STATE", "ZIP"}
UFS = set("AC AL AP AM BA CE DF ES GO MA MT MS MG PA PB PR PE PI RJ RN RS RO RR SC SP SE TO".split())
TIPOS_RUA = ("RUA", "R", "AV", "AVENIDA", "ALAMEDA", "AL", "TRAVESSA", "TV", "PRACA", "PC",
             "RODOVIA", "ROD", "ESTRADA", "EST", "LARGO", "VIA", "BECO")
FORMATO_FIXO = {"numero", "cnpj", "cep", "uf", "email", "telefone"}
AMOSTRA = 200
MINIMO = 2.0


def _texto(valor):
    return "" if valor is None or e_formula(valor) else str(valor).strip()


def _tokens(texto):
    return normalizar(texto, "x").split()


def _pontos_cabecalho(campo, cabecalho):
    """3 = igual a um nome conhecido; 2 = contém um nome conhecido; 0 = nada."""
    toks = _tokens(cabecalho)
    if not toks:
        return 0
    melhor = 0
    for sin in SINONIMOS[campo]:
        s = sin.split()
        if toks == s:
            melhor = max(melhor, 3)
        elif sin not in GENERICOS and any(toks[i:i + len(s)] == s for i in range(len(toks) - len(s) + 1)):
            melhor = max(melhor, 2)
    return melhor


def _digitos(v):
    return "".join(c for c in v if c.isdigit())


def _cnpj(v):
    c = limpar_cnpj(v)
    return bool(re.fullmatch(r"[\dA-Za-z.\-/\s]+", v)) and cnpj_valido(c) and (len(_digitos(v)) >= 11 or not c.isdigit())


def _telefone(v):
    return len(_digitos(v)) in (10, 11) and not _cnpj(v) and not re.search(r"[A-Za-z@]", v)


SUFIXOS_EMPRESA = {"LTDA", "SA", "S", "A", "EIRELI", "ME", "EPP", "CIA", "COMERCIO", "INDUSTRIA", "SERVICOS",
                   "TRANSPORTES", "DISTRIBUIDORA", "MEI"}
_cidades_cache = []


def _cidades():
    """Nomes de municípios (sem acento) da lista do IBGE."""
    if not _cidades_cache:
        from .fontes import MunicipiosIBGE
        _cidades_cache.append({c for (_, c) in MunicipiosIBGE().carregar()})
    return _cidades_cache[0]


def _cidade(v):
    return normalizar(v, "cidade") in _cidades()


def _razao(v):
    toks = normalizar(v, "x").split()
    return len(toks) >= 2 and bool(SUFIXOS_EMPRESA & set(toks))


TESTES = {
    "razao_social": _razao,
    "cidade": _cidade,
    "numero": lambda v: bool(re.fullmatch(r"\d{1,5}[A-Za-z]?|S/?N|SN", v.upper())),
    "cnpj": _cnpj,
    "cep": lambda v: bool(re.fullmatch(r"\d{5}-?\d{3}", v)),
    "uf": lambda v: v.upper() in UFS,
    "email": lambda v: "@" in v,
    "telefone": _telefone,
    "rua": lambda v: (normalizar(v, "x").split() or [""])[0] in TIPOS_RUA,
}
LIMIAR = {"razao_social": 0.6, "cidade": 0.7, "numero": 0.7, "cnpj": 0.6, "cep": 0.7, "uf": 0.8, "email": 0.5, "telefone": 0.6, "rua": 0.4}


def valores_da_coluna(ws, coluna, desde, limite=AMOSTRA):
    """Valores não vazios da coluna a partir da linha `desde`."""
    out = []
    for r in linhas_com_dado(ws, desde, [coluna]):
        v = _texto(ws.cell(r, coluna).value)
        if v:
            out.append(v)
            if len(out) >= limite:
                break
    return out


def exemplos(ws, coluna, desde, n=2, largura=24):
    return [v if len(v) <= largura else v[:largura - 1] + "…"
            for v in valores_da_coluna(ws, coluna, desde, n)]


def descrever_colunas(ws, linha_cabecalho, primeira_linha=None):
    """Por coluna: número, letra, cabeçalho e dois exemplos."""
    desde = primeira_linha or linha_cabecalho + 1
    return [{"numero": c, "letra": get_column_letter(c),
             "cabecalho": _texto(ws.cell(linha_cabecalho, c).value),
             "exemplos": exemplos(ws, c, desde)}
            for c in range(1, ws.max_column + 1)
            if _texto(ws.cell(linha_cabecalho, c).value) or valores_da_coluna(ws, c, desde, 1)]


def _linha_de_dados(ws, r):
    """True se a linha tem algum valor com cara de CEP, UF, e-mail ou CNPJ válido."""
    return any(TESTES[t](v) for t in ("cep", "uf", "email", "cnpj")
               for v in (_texto(c.value) for c in ws[r]) if v)


def detectar_primeira_linha(ws, linha_cabecalho, coluna_cnpj):
    """Parte da primeira linha com CNPJ válido e sobe enquanto a de cima for de dados (CNPJ vazio no começo)."""
    if coluna_cnpj:
        for r in linhas_com_dado(ws, linha_cabecalho + 1, [coluna_cnpj]):
            if _cnpj(_texto(ws.cell(r, coluna_cnpj).value)):
                while r - 1 > linha_cabecalho and _linha_de_dados(ws, r - 1):
                    r -= 1
                return r
    return linha_cabecalho + 1


def detectar_cabecalho(ws, max_linhas=30):
    """Linha mais parecida com nomes de coluna (textos variados, nomes conhecidos); 1 se nada se destaca."""
    melhor, linha_melhor = -1, 1
    for r in range(1, min(max_linhas, ws.max_row) + 1):
        textos = [_texto(c.value) for c in ws[r]
                  if isinstance(c.value, str) and _texto(c.value) and not _texto(c.value).isdigit()]
        conhecidos = sum(any(_pontos_cabecalho(campo, t) >= 2 for campo in SINONIMOS)
                         for t in textos)
        pontos = len({normalizar(t, "x") for t in textos}) + 5 * conhecidos
        if pontos > melhor:
            melhor, linha_melhor = pontos, r
    return linha_melhor


def sugerir(ws, linha_cabecalho, primeira_linha=None):
    """{campo: número da coluna}, só o que achou com confiança."""
    cols = range(1, ws.max_column + 1)
    cabecalhos = {c: _texto(ws.cell(linha_cabecalho, c).value) for c in cols}
    topo = {c: [t for r in range(1, (primeira_linha or linha_cabecalho + 1))
                if r != linha_cabecalho
                for t in [_texto(ws.cell(r, c).value)] if t and len(t.split()) <= 4]
            for c in cols}
    valores = {c: valores_da_coluna(ws, c, primeira_linha or linha_cabecalho + 1) for c in cols}
    candidatos = []
    for campo in SINONIMOS:
        for c in cols:
            pontos = max(_pontos_cabecalho(campo, t) for t in [cabecalhos[c]] + topo[c])
            teste = TESTES.get(campo)
            if teste and valores[c]:
                taxa = sum(teste(v) for v in valores[c]) / len(valores[c])
                if taxa >= LIMIAR[campo]:
                    pontos += 3 * taxa
                elif campo in FORMATO_FIXO and taxa < 0.2 and pontos < 3:
                    pontos = 0
            if pontos >= MINIMO:
                candidatos.append((pontos, campo, c))
    resultado, usadas = {}, set()
    for pontos, campo, c in sorted(candidatos, key=lambda t: (-t[0], t[2])):
        if campo not in resultado and c not in usadas:
            resultado[campo] = c
            usadas.add(c)
    return resultado


def detectar(wb, aba=None):
    """(aba, linha do cabeçalho, primeira linha de dados, {campo: coluna}); sem aba, a com CNPJ e mais campos."""
    def analisar(ws):
        linha = detectar_cabecalho(ws)
        primeira = detectar_primeira_linha(ws, linha, sugerir(ws, linha).get("cnpj"))
        return linha, primeira, sugerir(ws, linha, primeira)

    if aba is not None:
        return (aba, *analisar(wb[aba]))
    achados = {nome: analisar(wb[nome]) for nome in wb.sheetnames}
    melhor = max(achados, key=lambda n: ("cnpj" in achados[n][2], len(achados[n][2]), wb[n].max_row))
    return (melhor, *achados[melhor])
