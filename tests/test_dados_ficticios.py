"""Todo dado do repositório é fictício: CNPJ válido só com ordem 0000, que não existe; nenhum CPF válido; e-mail só em domínio reservado."""
import gzip
import re
import subprocess
import sys
import unittest
import zipfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import load_workbook  # noqa: E402

from conferidor.documentos import cnpj_valido  # noqa: E402

DOMINIOS = ("example.com", "example.org", "example.net", "users.noreply.github.com")
EXEMPLO_DO_MANUAL = "12ABC34501DE35"
FORA = {".git", ".venv", "cache", "historico", "base_receita", "saida", "__pycache__"}


def arquivos():
    try:
        nomes = subprocess.run(["git", "ls-files"], cwd=RAIZ, capture_output=True, text=True, check=True).stdout.split("\n")
        return [RAIZ / n for n in nomes if n]
    except (OSError, subprocess.CalledProcessError):
        return [p for p in RAIZ.rglob("*") if p.is_file() and not FORA & set(p.relative_to(RAIZ).parts)]


def conteudo(p):
    if p.suffix == ".gz":
        return gzip.decompress(p.read_bytes()).decode("utf-8", "replace")
    if p.suffix == ".xlsx":
        with zipfile.ZipFile(p) as z:
            xml = " ".join(z.read(n).decode("utf-8", "replace") for n in z.namelist())
        celulas = " ".join(str(c) for ws in load_workbook(p).worksheets for r in ws.iter_rows(values_only=True) for c in r if c is not None)
        return xml + " " + celulas
    bruto = p.read_bytes()
    return "" if b"\0" in bruto else bruto.decode("utf-8", "replace")


def cpf_valido(d):
    if len(set(d)) == 1:
        return False
    for n in (9, 10):
        if sum(int(d[i]) * (n + 1 - i) for i in range(n)) * 10 % 11 % 10 != int(d[n]):
            return False
    return True


def problemas_em(nome, t):
    achados = []
    for m in re.findall(r"(?<![\w.])[0-9A-Z]{2}\.?[0-9A-Z]{3}\.?[0-9A-Z]{3}/?[0-9A-Z]{4}-?\d{2}(?![\w])", t):
        d = re.sub(r"[./-]", "", m)
        if d != EXEMPLO_DO_MANUAL and cnpj_valido(d) and d[8:12] != "0000":
            achados.append(f"{nome}: CNPJ {m}")
    for m in re.findall(r"(?<![\d.])\d{12,13}(?![\d])", t):
        d = m.zfill(14)
        if cnpj_valido(d) and d[8:12] != "0000":
            achados.append(f"{nome}: CNPJ sem zero {m}")
    for m in re.findall(r"(?<![\d.])\d{3}\.?\d{3}\.?\d{3}-?\d{2}(?![\d.])", t):
        d = re.sub(r"\D", "", m)
        if len(d) == 11 and cpf_valido(d):
            achados.append(f"{nome}: CPF {m}")
    for dominio in re.findall(r"[\w.+-]+@([\w-]+(?:\.[\w-]+)+)", t):
        dominio = dominio.lower()
        if not any(dominio == d or dominio.endswith("." + d) for d in DOMINIOS):
            achados.append(f"{nome}: e-mail em {dominio}")
    return achados


class TestDadosFicticios(unittest.TestCase):
    def test_nada_real(self):
        achados = []
        for p in arquivos():
            if p.exists():
                achados += problemas_em(p.relative_to(RAIZ).as_posix(), conteudo(p))
        self.assertEqual(achados, [])

    def test_nada_de_uso_local_no_repositorio(self):
        proibidos = []
        for p in arquivos():
            rel = p.relative_to(RAIZ)
            if (FORA - {".git"}) & set(rel.parts) or rel.name == "config.local.json" or rel.suffix == ".parte" \
                    or (rel.suffix in (".xlsx", ".xlsm", ".csv") and rel.as_posix() != "exemplo/planilha_exemplo.xlsx"):
                proibidos.append(rel.as_posix())
        self.assertEqual(proibidos, [])

    def test_a_trava_pega_dado_real(self):
        def com_dv(base, valido):
            return next(base + f"{d:02d}" for d in range(100) if valido(base + f"{d:02d}"))
        cnpj = com_dv("".join(str((i * 7) % 10) for i in range(8)) + "0001", cnpj_valido)
        alfanumerico = com_dv("AB" + cnpj[2:12], cnpj_valido)
        sem_zero = com_dv("0" + cnpj[1:12], cnpj_valido).lstrip("0")
        cpf = com_dv(cnpj[:9], lambda d: cpf_valido(d))
        texto = " ".join([cnpj, alfanumerico, sem_zero, cpf, "a@" + "gmail.com", "b@" + "naoexample.com"])
        self.assertEqual(len(problemas_em("t", texto)), 6)
        self.assertEqual(problemas_em("t", "90234567000034 12ABC34501DE35 x@a.example.com"), [])


if __name__ == "__main__":
    unittest.main()
