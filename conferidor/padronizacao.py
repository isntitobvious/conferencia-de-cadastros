"""Padronização de endereço: logradouro, número, CEP, bairro e cidade."""
import gzip
import re
import unicodedata
from functools import lru_cache
from pathlib import Path

from .texto import mesma_palavra, palavras_significativas, normalizar

LIMITE = 5
TIPOS = {
    "RUA": ("R.", "Rua"), "R": ("R.", "Rua"),
    "AVENIDA": ("Av.", "Avenida"), "AV": ("Av.", "Avenida"),
    "ALAMEDA": ("Al.", "Alameda"), "AL": ("Al.", "Alameda"),
    "RODOVIA": ("Rod.", "Rodovia"), "ROD": ("Rod.", "Rodovia"),
    "RODOVIARIO": ("Rod.", "Rodovia"),
    "PRACA": ("Praça", "Praça"), "PRAÇA": ("Praça", "Praça"), "PCA": ("Praça", "Praça"), "PÇA": ("Praça", "Praça"),
}
_TITULOS = [("Doutor", "Dr."), ("Doutora", "Drª."), ("Presidente", "Pres."), ("Presidenta", "Presª."),
            ("Prefeito", "Pref."), ("Prefeita", "Prefª."), ("Deputado", "Dep."), ("Deputada", "Depª."),
            ("Vereador", "Ver."), ("Vereadora", "Verª."), ("Tenente", "Ten."), ("Marechal", "Mal."),
            ("Coronel", "Cel."), ("General", "Gal."), ("Capitão", "Cap."), ("Major", "Maj."),
            ("Comendador", "Com."), ("Comendadora", "Comª."), ("Engenheiro", "Eng."), ("Engenheira", "Engª."),
            ("Desembargador", "Des."), ("Desembargadora", "Desª."), ("Senador", "Sen."), ("Senadora", "Senª."),
            ("Reverendo", "Rev."), ("Professor", "Prof."), ("Professora", "Profª."), ("Distrito", "Distr.")]
TITULOS = {chave: abrev for extenso, abrev in _TITULOS
           for chave in (normalizar(extenso, "x"), normalizar(abrev, "x"))}
EXTENSO = {chave: extenso for extenso, abrev in _TITULOS
           for chave in (normalizar(extenso, "x"), normalizar(abrev, "x"))}
ABREV_BAIRRO = {"JARDIM": "Jd.", "JD": "Jd.", "VILA": "Vl.", "VL": "Vl.", "PARQUE": "Pq.", "PQ": "Pq.",
                "ALAMEDA": "Al.", "AL": "Al.", "DISTRITO": "Distr."}
EXTENSO_BAIRRO = {"JD": "Jardim", "VL": "Vila", "PQ": "Parque", "AL": "Alameda", "DISTR": "Distrito"}
MINUSCULAS = {"DE", "DA", "DO", "DAS", "DOS", "E"}
ROMANO = re.compile(r"(?=[IVXLC])X{0,3}(IX|IV|V?I{0,3})")


SEM_VOGAL_NAO_E_SIGLA = {"KM", "DR", "DRA", "SR", "SRA", "PC", "TRV", "ST"}


SIGLAS_COM_VOGAL = {"SAUN", "SHIS", "SHIN", "SIA", "SAIN", "SAAN", "SGAN", "SGAS", "SEPN", "SEPS", "EPIA", "EPTG", "EPNB",
                    "QI", "QL", "QE", "SRIA", "SRAE", "QNA", "QNE", "QNO", "CNA"}


SIGLAS_FIXAS = SIGLAS_COM_VOGAL | {"SBS", "SBN", "SCS", "SQS", "SQN", "SHN", "SHS", "SCN", "SDS", "SDN", "CLN", "CLS", "CRN",
                                   "CRS", "SRTVS", "SRTVN", "SCRN", "SCRS", "SMPW", "SHLS", "SHLN", "SQSW", "SQNW"}


def _sigla(palavra):
    """Sigla de setor (SBS, SQN): 2 a 4 letras sem vogal, ou da lista de Brasília."""
    return palavra in SIGLAS_COM_VOGAL or (2 <= len(palavra) <= 4 and palavra.isalpha() and palavra.isascii()
            and not set(palavra) & set("AEIOU") and palavra not in SEM_VOGAL_NAO_E_SIGLA)


ABREV_COMPLEMENTO = {"QD", "LT", "BL", "CJ", "CONJ", "SL", "LJ", "AP", "APTO", "CS", "TR"}


def _palavra_titulo(miolo, primeira):
    up = miolo.upper()
    if not primeira and up in MINUSCULAS:
        return up.lower()
    if any(c.isdigit() for c in miolo) and "-" in miolo:
        return up
    if up in ABREV_COMPLEMENTO:
        return up.capitalize()
    if ROMANO.fullmatch(up) or up in ("S/N", "SN") or _sigla(up):
        return up
    if any(c.isdigit() for c in miolo):
        return miolo
    return "-".join("'".join(p.capitalize() for p in h.split("'")) for h in miolo.split("-"))


def titulo(texto):
    """'RUA JOSE BIFANO' -> 'Rua Jose Bifano'; de/da/do/e em minúscula, romanos e rodovias (BR-116) em maiúscula."""
    saida = []
    for i, tok in enumerate(texto.split()):
        miolo = tok.rstrip(",.;")
        resto = tok[len(miolo):]
        if miolo.upper() == "S/N":
            saida.append(miolo.upper() + resto)
            continue
        partes = re.split(r"([()/])", miolo)
        saida.append("".join(p if len(p) == 1 and not p.isalnum() or not p else _palavra_titulo(p, i == 0)
                             for p in partes) + resto)
    return " ".join(saida)


def _sem_tipo_e_numero(texto):
    """Palavras do nome, sem o tipo (Rua/Av...) e sem números no fim."""
    palavras = palavras_significativas(texto)
    while palavras and any(c.isdigit() for c in palavras[-1]):
        palavras.pop()
    return palavras


def _mesmo_nome(a, b):
    pa, pb = _sem_tipo_e_numero(a), _sem_tipo_e_numero(b)
    return bool(pa) and len(pa) == len(pb) and all(mesma_palavra(x, y) for x, y in zip(pa, pb))


def limpar_numero_final(texto):
    """Tira o número que a base de CEP põe no fim ('... José Diniz 3465')."""
    toks = texto.split()
    while toks and (any(c.isdigit() for c in toks[-1]) or toks[-1].lower().rstrip(".") in ("km", "n")):
        toks.pop()
    return " ".join(toks)


SEM_ACENTO = {chave for chave in TIPOS} | {
    "SETOR", "QUADRA", "QD", "BLOCO", "BLOCOS", "BL", "LOTE", "LOTES", "TORRE", "TORRES", "ANDAR", "SALA", "SL", "CONJUNTO", "CONJ", "CJ",
    "APARTAMENTO", "APTO", "LOJA", "PAVIMENTO", "SOBRELOJA", "FUNDOS", "KM", "BR", "TRAVESSA", "ESTRADA", "VIA",
    "LARGO", "VIELA", "SAUN", "SHIS", "SHIN", "SIA", "SAIN", "SAAN", "SGAN", "SGAS", "SHLS", "SHLN", "SMPW"}


@lru_cache(maxsize=1)
def _palavras_sem_acento():
    """Palavras que só existem sem acento (gerada do dicionário do pyspellchecker, pt)."""
    try:
        with gzip.open(Path(__file__).with_name("dados") / "sem_acento.txt.gz", "rt", encoding="utf-8") as f:
            return frozenset(f.read().split())
    except OSError:
        return frozenset()


@lru_cache(maxsize=1)
def _com_acento():
    """{SEM ACENTO: com acento} só quando a palavra sem acento não existe sozinha (JOSE -> josé; SECRETARIA fica)."""
    try:
        with gzip.open(Path(__file__).with_name("dados") / "com_acento.txt.gz", "rt", encoding="utf-8") as f:
            return dict(linha.rstrip("\n").split("\t") for linha in f if "\t" in linha)
    except OSError:
        return {}


def acentuar(texto):
    """Acentua as palavras que só têm grafia acentuada, mantendo a caixa."""
    def troca(m):
        palavra = m.group(0)
        forma = _com_acento().get(palavra.upper())
        if not forma:
            return palavra
        if palavra.isupper() and len(palavra) > 1:
            return forma.upper()
        return forma[0].upper() + forma[1:] if palavra[0].isupper() else forma
    return re.sub(r"[^\W\d_]+", troca, texto)


def _sem_acento_possivel(texto):
    palavras = re.findall(r"[^\W_]+", normalizar(texto, "x"))
    return bool(palavras) and all(len(p) == 1 or p in SEM_ACENTO or p in _palavras_sem_acento() or p in MINUSCULAS
                                  or any(c.isdigit() for c in p) or ROMANO.fullmatch(p) or _sigla(p)
                                  or p in _com_acento() for p in palavras)


def _acentuada(texto):
    return any(unicodedata.category(c) == "Mn" for c in unicodedata.normalize("NFD", texto))


def _acento_diferente(a, b):
    """Mesmas palavras, na mesma quantidade, mas com acento/cedilha diferente (França x Franca)."""
    pa, pb = a.lower().split(), b.lower().split()
    return len(pa) == len(pb) and any(x != y and _sem_acento(x) == _sem_acento(y) for x, y in zip(pa, pb))


def _sem_acento(palavra):
    return "".join(c for c in unicodedata.normalize("NFD", palavra) if unicodedata.category(c) != "Mn")


def _ajuste_de_caixa(texto):
    """"Da/De/Do" no meio vira minúscula; sigla de setor (Saun, Sbs) vira maiúscula."""
    saida = []
    for i, tok in enumerate(texto.split()):
        miolo = tok.rstrip(",.;")
        up = miolo.upper()
        if i > 0 and up in MINUSCULAS and miolo != up.lower() and miolo == miolo.capitalize():
            tok = up.lower() + tok[len(miolo):]
        elif up in SIGLAS_FIXAS:
            tok = up + tok[len(miolo):]
        saida.append(tok)
    return " ".join(saida)


def _grafia(texto, candidatos, igual):
    """Texto todo maiúsculo (ou minúsculo) troca pela grafia da primeira fonte que bate; sem fonte, só a caixa."""
    t = " ".join(str(texto or "").split())
    if not t or not (t == t.upper() or t == t.lower()):
        for c in ([candidatos] if isinstance(candidatos, str) else candidatos or []):
            if c and _acentuada(c) and igual(t, c) and (not _acentuada(t) or _acento_diferente(t, c)):
                t = c.replace("ü", "u").replace("Ü", "U")
                break
        return _ajuste_de_caixa(t), True
    for c in ([candidatos] if isinstance(candidatos, str) else candidatos or []):
        if c and igual(t, c):
            return _ajuste_de_caixa(c.replace("ü", "u").replace("Ü", "U")), True
    return acentuar(titulo(t)), _sem_acento_possivel(t)


def padronizar_rua(texto, ortografia=None, abreviar=False):
    """ortografia: logradouro da base de CEP, se houver. Devolve (texto padronizado, grafia confirmada)."""
    cand = limpar_numero_final(ortografia) if ortografia else None
    palavras = str(texto or "").split()
    if cand and palavras and ortografia.split()[-1] == palavras[-1]:
        cand = ortografia
    if cand and len(cand.split()) != len(str(texto or "").split()):
        cand = None
    t, ok = _grafia(texto, cand, _mesmo_nome)
    primeira, _, resto = t.partition(" ")
    tipo = TIPOS.get(primeira.rstrip(".").upper())
    if not resto:
        return t, ok
    titulo_ = _titulo_abreviado if abreviar else _titulo_extenso
    resto = " ".join(titulo_(p) for p in resto.split())
    if not tipo:
        return f"{primeira} {resto}", ok
    abreviado, extenso = tipo
    if not abreviar or len(resto) <= LIMITE:
        return f"{extenso} {resto}", ok
    return f"{abreviado} {resto}", ok


def _titulo_abreviado(palavra):
    """'Doutor' -> 'Dr.', 'VER' -> 'Ver.'; o resto fica igual."""
    return TITULOS.get(normalizar(palavra, "x"), palavra)


def _titulo_extenso(palavra):
    """'Dr.' -> 'Doutor', 'Profª.' -> 'Professora'; o resto fica igual."""
    return EXTENSO.get(normalizar(palavra, "x"), palavra)


def _mesmo_texto(a, b):
    pa, pb = normalizar(a, "x").split(), normalizar(b, "x").split()
    return bool(pa) and len(pa) == len(pb) and all(mesma_palavra(x, y) for x, y in zip(pa, pb))


def padronizar_bairro(texto, ortografia=None, abreviar=False):
    """Bairro com a grafia correta; Jd., Vl., Pq. etc. se abreviar, senão por extenso."""
    t, ok = _grafia(texto, ortografia, _mesmo_texto)
    palavras = t.split()
    if len(palavras) > 1 and abreviar:
        palavras = [ABREV_BAIRRO.get(p.rstrip(".").upper()) or _titulo_abreviado(p) for p in palavras]
    elif len(palavras) > 1:
        palavras = [EXTENSO_BAIRRO.get(p.rstrip(".").upper()) or _titulo_extenso(p) if p.endswith(".") or p.isupper()
                    else p for p in palavras]
    return " ".join(palavras), ok


def padronizar_cidade(texto, ortografia=None):
    """ortografia: um nome ou uma lista de nomes corretos (IBGE, base de CEP)."""
    return _grafia(texto, ortografia, _mesmo_texto)


def formatar_numero(valor):
    s = str(valor if valor is not None else "").strip()
    if normalizar(s, "numero") in ("", "SN", "SNRO", "SEMNUMERO"):
        return "S/N"
    return (s.lstrip("0") or "S/N") if s.isdigit() else s


def formatar_cep(valor, hifen=True):
    d = normalizar(valor, "cep")
    if len(d) != 8:
        return str(valor or "")
    return f"{d[:5]}-{d[5:]}" if hifen else d


def formatar_telefone(digitos, pontuado=False):
    """'11900000001' -> '(11) 90000-0001' se pontuado; fora do padrão (DDD + 8 ou 9 dígitos) fica só com dígitos."""
    if pontuado and len(digitos) == 8 and digitos[:2] in ("30", "40"):
        return f"{digitos[:4]}-{digitos[4:]}"
    if not pontuado or len(digitos) not in (10, 11):
        return digitos
    if digitos[:4] in ("0800", "0300", "0500", "0900"):
        return f"{digitos[:4]} {digitos[4:-4]} {digitos[-4:]}"
    return f"({digitos[:2]}) {digitos[2:-4]}-{digitos[-4:]}"


def formatar_cnpj(cnpj, formato="numeros"):
    """cnpj: 14 dígitos. formato: "numeros" (padrão) ou "pontuado" (00.000.000/0000-00)."""
    if formato == "pontuado":
        return f"{cnpj[:2]}.{cnpj[2:5]}.{cnpj[5:8]}/{cnpj[8:12]}-{cnpj[12:]}"
    return cnpj
