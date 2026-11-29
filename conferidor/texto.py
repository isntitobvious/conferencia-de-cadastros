"""Funções de texto compartilhadas pela conferência e pela padronização."""
import re
import unicodedata
from difflib import SequenceMatcher

SO_DIGITOS = {"cep", "telefone"}


def normalizar(valor, campo=""):
    s = "" if valor is None else str(valor)
    if campo in SO_DIGITOS:
        digitos = "".join(c for c in s if c.isdigit())
        if campo == "telefone" and digitos.startswith("55") and len(digitos) >= 12:
            digitos = digitos[2:]
        return digitos
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    if campo == "numero":
        s = "".join(c for c in s.upper() if c.isalnum())
        return s.lstrip("0") or ("0" if s else "")
    if campo and campo != "email":
        s = re.sub(r"(?<=\d)[.\-/](?=\d)", "", s)
        s = "".join(c if c.isalnum() or c.isspace() else " " for c in s)
    return " ".join(s.upper().split())


TIPOS_E_LIGACOES = {"RUA", "R", "AVENIDA", "AV", "TRAVESSA", "TV", "ALAMEDA", "AL", "PRACA", "PC",
                    "RODOVIA", "ROD", "ESTRADA", "EST", "SETOR", "QUADRA", "BLOCO", "LOTE", "KM", "DE", "DA", "DO", "DAS", "DOS", "E"}


NUMEROS = {nome: str(n) for n, nomes in enumerate([
    (), ("UM", "UMA", "PRIMEIRO"), ("DOIS", "DUAS"), ("TRES",), ("QUATRO",), ("CINCO",), ("SEIS",), ("SETE",), ("OITO",),
    ("NOVE",), ("DEZ",), ("ONZE",), ("DOZE",), ("TREZE",), ("QUATORZE", "CATORZE"), ("QUINZE",), ("DEZESSEIS",),
    ("DEZESSETE",), ("DEZOITO",), ("DEZENOVE",), ("VINTE",)]) for nome in nomes}
NUMEROS["TRINTA"] = "30"


def mesmo_numero(palavra):
    """'TREZE' e '13' e '013' viram '13'; '1O' (1º sem o símbolo) vira '1'. O resto fica igual."""
    if palavra in NUMEROS:
        return NUMEROS[palavra]
    if re.fullmatch(r"\d+O?", palavra):
        return palavra.rstrip("O").lstrip("0") or "0"
    return palavra


def palavras_significativas(texto):
    t = "".join(c if c.isalnum() else " " for c in normalizar(texto))
    return [mesmo_numero(p) for p in t.split() if p not in TIPOS_E_LIGACOES]


def mesma_palavra(a, b):
    """Igual, ou abreviação: DR/DOUTOR, PQ/PARQUE, JD/JARDIM (letras na ordem, mesma inicial)."""
    if a == b:
        return True
    curta, longa = sorted((a, b), key=len)
    if len(curta) > 4 or curta[0] != longa[0]:
        return False
    it = iter(longa)
    return all(c in it for c in curta)


def tokens(texto):
    """[(palavra, abreviada)]: abreviada = escrita com ponto. Letras soltas seguidas viram uma palavra ("S.A." = "SA")."""
    s = unicodedata.normalize("NFKD", str(texto or ""))
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    s = re.sub(r"(?<=\d)[.\-/](?=\d)", "", s)
    saida = []
    for m in re.finditer(r"([A-Z0-9]+)(\.?)", s):
        palavra, ponto = m.group(1), bool(m.group(2))
        if len(palavra) == 1 and palavra.isalpha() and saida and saida[-1][2]:
            saida[-1] = (saida[-1][0] + palavra, False, True)
        else:
            saida.append((palavra, ponto, len(palavra) == 1 and palavra.isalpha()))
    return [(mesmo_numero(p), ab) for p, ab, _ in saida]


def mesmo_token(ta, tb, tolerancia=False):
    """Duas palavras de tokens() são a mesma; com tolerância, aceita letra trocada ("Correa"/"Correia")."""
    (x, ab_x), (y, ab_y) = ta, tb
    if x == y:
        return True
    if not (x.isalpha() and y.isalpha()):
        return False
    (curta, ab), (longa, _) = sorted(((x, ab_x), (y, ab_y)), key=lambda t: len(t[0]))
    if mesma_palavra(x, y) or (ab and len(curta) >= 2 and longa.startswith(curta)):
        return True
    if not tolerancia or len(curta) < 4:
        return False
    uma_letra = len(x) == len(y) and sum(a != b for a, b in zip(x, y)) == 1
    return uma_letra or SequenceMatcher(None, x, y).ratio() >= 0.8


def equivalentes(a, b, tolerancia=False):
    """Mesmo texto escrito de outro jeito: caixa, acento, pontuação ou abreviação ("Dr" = "DOUTOR")."""
    ta, tb = tokens(a), tokens(b)
    return bool(ta) and len(ta) == len(tb) and all(mesmo_token(x, y, tolerancia) for x, y in zip(ta, tb))


def e_formula(valor):
    """Célula com fórmula do Excel; o resultado não está no arquivo lido, então não se mexe nela."""
    return (isinstance(valor, str) and valor.startswith("=")) or type(valor).__name__ in (
        "ArrayFormula", "DataTableFormula")


COMPLEMENTO_MARCAS = {"BLOCO", "BL", "TORRE", "SALA", "SL", "ANDAR", "CONJ", "CONJUNTO", "CJ", "APTO", "APT",
                      "APARTAMENTO", "LOJA", "LJ", "LOTE", "LOTES", "LT", "GALPAO", "EDIFICIO", "PAVIMENTO",
                      "SOBRELOJA", "FUNDOS", "TERREO"}
COMPLEMENTO_MARCAS_COMPARACAO = COMPLEMENTO_MARCAS | {"QUADRA", "QD", "EDIF", "EDF", "ED"}
_ROMANO = re.compile(r"(?=[IVXLC])X{0,3}(IX|IV|V?I{0,3})")


def chave_palavra(palavra):
    s = unicodedata.normalize("NFKD", palavra)
    return re.sub(r"[^A-Z0-9]", "", "".join(c for c in s if not unicodedata.combining(c)).upper())


def separar_complemento(rua):
    """(logradouro, complemento) de um campo de rua que traz os dois. Começa na primeira marca (que não seja"""
    palavras = str(rua or "").split()
    for i in range(1, len(palavras)):
        chave = chave_palavra(palavras[i])
        depois = chave_palavra(palavras[i + 1]) if i + 1 < len(palavras) else ""
        if chave in PREDIO and depois and depois not in PREPOSICOES and (chave != "TORRE" or i >= 2):
            return _sem_ponta(palavras[:i]), " ".join(palavras[i:])
        if chave in COMPLEMENTO_MARCAS and (any(c.isdigit() for c in depois) or (len(depois) == 1 and depois.isalpha())
                                            or (depois and _ROMANO.fullmatch(depois))):
            return _sem_ponta(palavras[:i]), " ".join(palavras[i:])
    return " ".join(palavras), ""


PREDIO = {"EDIF", "EDIFICIO", "EDF", "TORRE"}
PREPOSICOES = {"DE", "DA", "DO", "DAS", "DOS", "E"}


def _sem_ponta(palavras):
    """Tira hífen e vírgula que sobram no fim do logradouro."""
    while palavras and palavras[-1] in ("-", "–", ","):
        palavras = palavras[:-1]
    return " ".join(palavras).rstrip(" ,;-")
