"""Planilha de referência como fonte de CNPJ, e a troca de fonte pela tela."""
import json
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import Workbook  # noqa: E402

import app  # noqa: E402
from conferidor import config  # noqa: E402
from conferidor.fontes import FontePlanilha  # noqa: E402


def planilha_de_referencia(pasta):
    wb = Workbook()
    ws = wb.active
    ws.append(["CNPJ", "Razão Social", "Logradouro", "Número", "Bairro", "Cidade", "CEP", "UF", "Situação cadastral"])
    ws.append([90234567000034, "Padaria", "Rua das Flores", 100, "Centro", "São Paulo", 1001000, "SP", "Ativa"])
    ws.append(["90.678.901/0000-49", "Oficina", "Rua A", "1", "Centro", "Recife", "50010-000", "PE", "Baixada"])
    arq = Path(pasta) / "ref.xlsx"
    wb.save(arq)
    return arq


class TestPlanilhaDeReferencia(unittest.TestCase):
    def test_busca_e_situacao(self):
        f = FontePlanilha(planilha_de_referencia(tempfile.mkdtemp()))
        q = f.buscar("90234567000034")
        self.assertEqual((q.status, q.situacao, q.dados["cep"], q.dados["rua"]), ("ok", "ATIVA", "01001000", "Rua das Flores"))
        self.assertEqual(f.buscar("90678901000049").situacao, "BAIXADA")
        self.assertEqual(f.buscar("99000111000084").status, "nao_encontrado")

    def test_textos_dizem_que_veio_da_referencia(self):
        from conferidor.conferencia import conferir
        pasta = Path(tempfile.mkdtemp())
        fonte = FontePlanilha(planilha_de_referencia(pasta))
        wb = Workbook()
        wb.active.append(["CNPJ", "Logradouro", "Número"])
        wb.active.append(["90.234.567/0000-34", "Rua Errada", "100"])
        wb.active.append(["99.000.111/0000-84", "Rua B", "1"])
        wb.save(pasta / "p.xlsx")
        r = conferir(pasta / "p.xlsx", pasta / "s.xlsx", {"cnpj": 1, "rua": 2, "numero": 3}, fonte)
        self.assertIn(("Rua", "Planilha"), [(m[2], m[5]) for m in r["mudou"]])
        self.assertIn("CNPJ não existe na referência", [m[2] for m in r["manual"]])
        self.assertNotIn("Receita", json.dumps(r["mudou"] + r["manual"], ensure_ascii=False))

    def test_rua_chamada_receita_nao_muda_de_nome(self):
        from conferidor.conferencia import conferir
        pasta = Path(tempfile.mkdtemp())
        wb = Workbook()
        ws = wb.active
        ws.append(["CNPJ", "Razão Social", "Logradouro", "Número", "Bairro", "Cidade", "CEP", "UF", "Situação cadastral"])
        ws.append(["90234567000034", "Padaria", "Rua da Receita", "5", "Centro", "São Paulo", "01001-000", "SP", "Ativa"])
        wb.save(pasta / "ref.xlsx")
        planilha = Workbook()
        planilha.active.append(["CNPJ", "Logradouro", "Número"])
        planilha.active.append(["90234567000034", "Rua Velha", "1"])
        planilha.save(pasta / "p.xlsx")
        r = conferir(pasta / "p.xlsx", pasta / "s.xlsx", {"cnpj": 1, "rua": 2, "numero": 3}, FontePlanilha(pasta / "ref.xlsx"))
        self.assertIn(("Rua", "Rua da Receita"), [(m[2], m[4]) for m in r["mudou"]])

    def test_arquivo_que_nao_existe(self):
        with self.assertRaises(ValueError):
            FontePlanilha(Path(tempfile.mkdtemp()) / "nada.xlsx")


class TestFontePelaTela(unittest.TestCase):
    def setUp(self):
        self.pasta = Path(tempfile.mkdtemp())
        self.arq = self.pasta / "config.json"
        self.arq.write_text('{"conferir_cep": false, "nome_das_cidades": false}', encoding="utf-8")
        cfg = config.carregar(self.arq)
        self.servidor = app.criar_servidor(config.montar_fontes(cfg), 0, cfg=cfg, caminho_config=self.arq)
        threading.Thread(target=self.servidor.serve_forever, daemon=True).start()
        self.base = f"http://127.0.0.1:{self.servidor.server_address[1]}"

    def tearDown(self):
        self.servidor.shutdown()
        self.servidor.server_close()

    def post(self, rota, dados):
        req = urllib.request.Request(self.base + rota, data=json.dumps(dados).encode(), method="POST")
        with urllib.request.urlopen(req) as r:
            return json.loads(r.read())

    def test_planilha_de_referencia(self):
        ref = planilha_de_referencia(self.pasta)
        d = self.post("/api/ajustes", {"fonte": "planilha", "planilha_referencia": str(ref)})
        self.assertEqual(d["fonte"], "planilha")
        self.assertEqual(d["nome_fonte"], "Planilha de referência ref.xlsx")
        self.assertEqual(json.loads(self.arq.with_name("config.local.json").read_text(encoding="utf-8"))["fonte"], "planilha")

    def test_planilha_que_nao_existe_nao_grava(self):
        antes = self.arq.read_text(encoding="utf-8")
        with self.assertRaises(urllib.error.HTTPError) as c:
            self.post("/api/ajustes", {"fonte": "planilha", "planilha_referencia": str(self.pasta / "nada.xlsx")})
        self.assertEqual(c.exception.code, 400)
        self.assertIn("não encontrada", json.loads(c.exception.read())["erro"])
        self.assertEqual(self.arq.read_text(encoding="utf-8"), antes)

    def test_escolher_caminho(self):
        original = app.escolher_caminho
        app.escolher_caminho = lambda tipo: f"C:/{tipo}"
        try:
            self.assertEqual(self.post("/api/escolher", {"tipo": "pasta"})["caminho"], "C:/pasta")
            with self.assertRaises(urllib.error.HTTPError):
                self.post("/api/escolher", {"tipo": "outro"})
        finally:
            app.escolher_caminho = original


if __name__ == "__main__":
    unittest.main()
