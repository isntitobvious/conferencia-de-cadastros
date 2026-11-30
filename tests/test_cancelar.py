import io
import json
import sys
import tempfile
import threading
import time
import unittest
from unittest import mock
import urllib.error
import urllib.request
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "exemplo"))

import app  # noqa: E402
import gerar_exemplo  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from conferidor.conferencia import Cancelado, conferir  # noqa: E402
from conferidor.config import Fontes  # noqa: E402
from conferidor.fontes import CEPArquivo, Consulta, FonteArquivo  # noqa: E402


def xlsx(linhas):
    wb = Workbook()
    for linha in linhas:
        wb.active.append(linha)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


class Lenta:
    """Fonte de CNPJ que demora, para dar tempo de cancelar no meio."""
    nome = "lenta"

    def __init__(self):
        self.chamadas = 0

    def buscar(self, c):
        self.chamadas += 1
        time.sleep(0.05)
        return Consulta(c, "ok", situacao="ATIVA", fonte="t", dados={"uf": "SP"})


class Servidor:
    def __init__(self, fontes):
        self.servidor = app.criar_servidor(fontes, 0)
        threading.Thread(target=self.servidor.serve_forever, daemon=True).start()
        self.base = f"http://127.0.0.1:{self.servidor.server_address[1]}"

    def chamar(self, rota, dados=None):
        req = urllib.request.Request(self.base + rota, data=dados, method="POST" if dados is not None else "GET")
        try:
            with urllib.request.urlopen(req) as r:
                return r.status, json.loads(r.read() or b"{}")
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read())

    def fechar(self):
        self.servidor.shutdown()


class TestCancelar(unittest.TestCase):
    def test_planilha_so_com_cabecalho_ou_vazia_nao_comeca(self):
        tmp = Path(tempfile.mkdtemp())
        _, respostas = gerar_exemplo.gerar(tmp)
        s = Servidor(Fontes(FonteArquivo(respostas), CEPArquivo(respostas / "cep")))
        self.addCleanup(s.fechar)
        for nome, linhas in (("cabecalho", [["CNPJ", "Razão Social"]]), ("vazia", [[None, None]]), ("sem linhas", [])):
            with self.subTest(nome):
                s.chamar("/api/sair-do-exemplo", b"")
                codigo, d = s.chamar("/api/planilha?nome=x.xlsx", xlsx(linhas))
                if codigo == 200:
                    s.chamar("/api/cnpj", json.dumps({"coluna": 1}).encode())
                    codigo, d = s.chamar("/api/conferir", b"")
                self.assertEqual((codigo, d["erro"]), (400, "A planilha não tem linhas para conferir."))
                self.assertEqual(s.chamar("/api/andamento")[1]["status"], "livre")

    def test_planilha_normal_continua_conferindo(self):
        tmp = Path(tempfile.mkdtemp())
        entrada, respostas = gerar_exemplo.gerar(tmp)
        s = Servidor(Fontes(FonteArquivo(respostas), CEPArquivo(respostas / "cep")))
        self.addCleanup(s.fechar)
        s.chamar("/api/planilha?nome=p.xlsx", entrada.read_bytes())
        self.assertEqual(s.chamar("/api/conferir", b"")[0], 200)
        for _ in range(100):
            if s.chamar("/api/andamento")[1]["status"] != "rodando":
                break
            time.sleep(0.1)
        self.assertEqual(s.chamar("/api/andamento")[1]["status"], "pronto")

    def test_cancelar_no_meio_descarta_tudo_e_solta_a_planilha(self):
        fonte = Lenta()
        tmp = Path(tempfile.mkdtemp())
        with mock.patch.object(tempfile, "tempdir", str(tmp)):  # a sessão cria a pasta de trabalho aqui dentro
            s = Servidor(Fontes(fonte))
        self.addCleanup(s.fechar)
        linhas = [["CNPJ", "UF"]] + [[gerar_exemplo.cnpj(f"{10000000 + i:08d}0001"), "sp"] for i in range(400)]
        s.chamar("/api/planilha?nome=grande.xlsx", xlsx(linhas))
        s.chamar("/api/conferir", b"")
        for _ in range(100):
            if fonte.chamadas >= 8:
                break
            time.sleep(0.05)
        antes = time.monotonic()
        self.assertEqual(s.chamar("/api/cancelar", b"")[0], 200)
        self.assertLess(time.monotonic() - antes, 3)
        parciais = fonte.chamadas
        time.sleep(0.5)
        self.assertLessEqual(fonte.chamadas - parciais, 4)  # só as consultas já em curso terminam
        self.assertEqual(s.chamar("/api/andamento")[1]["status"], "livre")
        self.assertEqual(s.chamar("/api/conferir", b"")[1]["erro"], "Envie a planilha primeiro.")
        self.assertEqual(list(tmp.glob("conferencia-*/grande*")), [])  # nem a planilha, nem saída, nem relatório

    def test_cancelar_sem_nada_rodando_nao_quebra(self):
        tmp = Path(tempfile.mkdtemp())
        _, respostas = gerar_exemplo.gerar(tmp)
        s = Servidor(Fontes(FonteArquivo(respostas), CEPArquivo(respostas / "cep")))
        self.addCleanup(s.fechar)
        self.assertEqual(s.chamar("/api/cancelar", b"")[0], 200)

    def test_conferir_cancelado_antes_de_comecar_nao_grava(self):
        tmp = Path(tempfile.mkdtemp())
        entrada, respostas = gerar_exemplo.gerar(tmp)
        parar = threading.Event()
        parar.set()
        with self.assertRaises(Cancelado):
            conferir(entrada, tmp / "saida.xlsx", {"cnpj": 3}, FonteArquivo(respostas), cancelar=parar)
        self.assertFalse((tmp / "saida.xlsx").exists())
