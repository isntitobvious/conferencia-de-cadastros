"""Validação de documentos pelos dígitos verificadores, sem consulta externa: CNPJ e inscrição estadual."""
import re


ALFANUMERICO = re.compile(r"[0-9A-Z]{12}[0-9]{2}")


def limpar_cnpj(valor):
    """CNPJ sem pontuação, com 14 dígitos (zero à esquerda restaurado); o alfanumérico (IN RFB 2.229/2024) fica em maiúsculas."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    sem_pontuacao = re.sub(r"[\s./-]", "", str(valor)).upper()
    if ALFANUMERICO.fullmatch(sem_pontuacao) and not sem_pontuacao.isdigit():
        return sem_pontuacao
    d = "".join(c for c in str(valor) if c.isdigit())
    return d.zfill(14) if 0 < len(d) <= 14 else d


def cnpj_valido(c):
    """Módulo 11; cada caractere vale ASCII - 48 (A = 17)."""
    if not ALFANUMERICO.fullmatch(c or "") or c == c[0] * 14:
        return False
    for n in (12, 13):
        pesos = list(range(n - 7, 1, -1)) + list(range(9, 1, -1))
        soma = sum((ord(c[i]) - 48) * pesos[i] for i in range(n))
        dv = 0 if soma % 11 < 2 else 11 - soma % 11
        if int(c[n]) != dv:
            return False
    return True


def estragado_pelo_excel(valor, digitos):
    """CNPJ que o Excel arredondou (notação científica ou últimos dígitos zerados); zero faltando no começo não conta."""
    if isinstance(valor, str):
        return bool(re.search(r"\d[.,]?\d*E[+-]?\d+", valor.upper()))
    return len(digitos) >= 12 and len(digitos) - len(digitos.rstrip("0")) >= 3


def _digitos(v):
    return re.sub(r"\D", "", str(v if v is not None else ""))


def _sp(d):
    if len(d) != 12:
        return False
    dv1 = sum(int(d[i]) * w for i, w in enumerate([1, 3, 4, 5, 6, 7, 8, 10])) % 11 % 10
    dv2 = sum(int(d[i]) * w for i, w in enumerate([3, 2, 10, 9, 8, 7, 6, 5, 4, 3, 2])) % 11 % 10
    return dv1 == int(d[8]) and dv2 == int(d[11])


def _df(d):
    if len(d) != 13 or not d.startswith("07") and not d.startswith("08"):
        return False

    def dv(ds):
        s, w = 0, 2
        for x in reversed(ds):
            s += int(x) * w
            w = w + 1 if w < 9 else 2
        r = s % 11
        return 0 if r < 2 else 11 - r

    a = dv(d[:11])
    return a == int(d[11]) and dv(d[:11] + str(a)) == int(d[12])


def _pr(d):
    if len(d) != 10:
        return False

    def dv(ds, pesos):
        r = sum(int(a) * b for a, b in zip(ds, pesos)) % 11
        return 0 if r < 2 else 11 - r

    return (dv(d[:8], [3, 2, 7, 6, 5, 4, 3, 2]) == int(d[8])
            and dv(d[:9], [4, 3, 2, 7, 6, 5, 4, 3, 2]) == int(d[9]))


ALGORITMOS = {"SP": _sp, "DF": _df, "PR": _pr}


def validar_ie(uf, ie):
    """True/False pelos dígitos verificadores; None se vazio ou sem algoritmo para o estado; 'ISENTO' é válido."""
    if re.sub(r"[^A-Z]", "", str(ie or "").upper()) == "ISENTO":
        return True
    d = _digitos(ie)
    f = ALGORITMOS.get(str(uf or "").upper().strip())
    if not d or not f:
        return None
    return f(d)
