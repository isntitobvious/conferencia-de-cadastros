import json
import re
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.request
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "exemplo"))

import app  # noqa: E402
import gerar_exemplo  # noqa: E402
from conferidor.config import Fontes  # noqa: E402
from conferidor.fontes import CEPArquivo, FonteArquivo  # noqa: E402


class TestApp(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        tmp = Path(tempfile.mkdtemp())
        cls.entrada, respostas = gerar_exemplo.gerar(tmp)
        fontes = Fontes(FonteArquivo(respostas), CEPArquivo(respostas / "cep"))
        cls.servidor = app.criar_servidor(fontes, 0)
        threading.Thread(target=cls.servidor.serve_forever, daemon=True).start()
        cls.base = f"http://127.0.0.1:{cls.servidor.server_address[1]}"

    @classmethod
    def tearDownClass(cls):
        cls.servidor.shutdown()

    def chamar(self, rota, dados=None):
        req = urllib.request.Request(self.base + rota, data=dados, method="POST" if dados is not None else "GET")
        with urllib.request.urlopen(req) as r:
            return r.headers, r.read()

    def erro(self, rota, dados=None):
        """Mensagem de um pedido que deve ser recusado com 400."""
        with self.assertRaises(urllib.error.HTTPError) as c:
            self.chamar(rota, dados)
        self.assertEqual(c.exception.code, 400)
        return json.loads(c.exception.read())["erro"]

    def esperar(self):
        for _ in range(100):
            j = json.loads(self.chamar("/api/andamento")[1])
            if j["status"] != "rodando":
                return j
            time.sleep(0.1)

    def test_fluxo_completo(self):
        _, corpo = self.chamar("/api/planilha?nome=planilha.xlsx", self.entrada.read_bytes())
        d = json.loads(corpo)
        self.assertEqual(d["coluna_cnpj"], "C")
        self.assertEqual(d["linhas"], 13)
        self.chamar("/api/conferir", b"")
        for _ in range(100):
            j = json.loads(self.chamar("/api/andamento")[1])
            if j["status"] != "rodando":
                break
            time.sleep(0.2)
        self.assertEqual(j["status"], "pronto")
        r = json.loads(self.chamar("/api/resultado")[1])
        self.assertEqual(r["linhas"], 13)
        self.assertTrue(any(m[2] == "Telefone" and m[4] == "1110000101" for m in r["mudou"]))
        cab, xlsx = self.chamar("/api/baixar")
        self.assertIn("_conferida.xlsx", cab["Content-Disposition"])
        self.assertTrue(xlsx.startswith(b"PK"))
        from io import BytesIO
        from openpyxl import load_workbook
        self.assertEqual(len(load_workbook(BytesIO(xlsx)).sheetnames), 1)
        cab, rel = self.chamar("/api/relatorio")
        self.assertIn("_relatorio.xlsx", cab["Content-Disposition"])
        self.assertEqual(load_workbook(BytesIO(rel)).sheetnames, ["o que mudou", "conferir na mão"])

    def test_arquivo_errado_nao_derruba_a_planilha_anterior(self):
        self.chamar("/api/planilha?nome=planilha.xlsx", self.entrada.read_bytes())
        self.assertIn(".xlsx, .xlsm ou .csv", self.erro("/api/planilha?nome=foto.png", b"x"))
        self.assertIn("Não consegui abrir", self.erro("/api/planilha?nome=quebrada.xlsx", b"nao e planilha"))
        self.assertIn("vazio", self.erro("/api/planilha?nome=vazia.xlsx", b""))
        self.assertIn("aba", self.erro("/api/planilha?nome=planilha.xlsx&aba=Nao%20existe", self.entrada.read_bytes()))
        self.chamar("/api/conferir", b"")
        self.assertEqual(self.esperar()["status"], "pronto")

    def test_coluna_do_cnpj_escolhida_na_mao(self):
        from io import BytesIO
        from openpyxl import Workbook
        wb = Workbook()
        wb.active.append(["Documento", "Empresa"])
        wb.active.append(["sem numero", "Padaria"])
        arq = BytesIO()
        wb.save(arq)
        d = json.loads(self.chamar("/api/planilha?nome=sem_cnpj.xlsx", arq.getvalue())[1])
        self.assertIsNone(d["coluna_cnpj"])
        self.assertIn("coluna do CNPJ", self.erro("/api/conferir", b""))
        self.assertIn("inválida", self.erro("/api/cnpj", b'{"coluna": 99}'))
        self.assertIn("inválida", self.erro("/api/cnpj", b'{"coluna": "abc"}'))
        self.chamar("/api/cnpj", b'{"coluna": 1}')
        self.chamar("/api/conferir", b"")
        j = self.esperar()
        self.assertEqual(j["status"], "pronto")
        r = json.loads(self.chamar("/api/resultado")[1])
        self.assertEqual(r["manual"][0][2], "CNPJ não informado")

    def test_pessoa_escolhe_a_coluna_de_cada_campo(self):
        d = json.loads(self.chamar("/api/planilha?nome=planilha.xlsx", self.entrada.read_bytes())[1])
        telefone = next(c for c in d["todos"] if c["chave"] == "telefone")["numero"]
        d = json.loads(self.chamar("/api/colunas", json.dumps({"campo": "email", "coluna": telefone}).encode())[1])
        campos = {c["chave"]: c["numero"] for c in d["todos"]}
        self.assertEqual(campos["email"], telefone)
        self.assertIsNone(campos["telefone"])
        d = json.loads(self.chamar("/api/colunas", json.dumps({"campo": "email", "coluna": ""}).encode())[1])
        self.assertIsNone({c["chave"]: c["numero"] for c in d["todos"]}["email"])
        self.assertIn("obrigatória", self.erro("/api/colunas", json.dumps({"campo": "cnpj", "coluna": ""}).encode()))
        self.assertIn("Campo inválido", self.erro("/api/colunas", json.dumps({"campo": "x", "coluna": 1}).encode()))

    def test_csv(self):
        csv = "CNPJ;Nome;Telefone\n90.234.567/0000-34;Padaria São João;(11) 1000-0101\n".encode("cp1252")
        d = json.loads(self.chamar("/api/planilha?nome=lista.csv", csv)[1])
        self.assertEqual((d["linhas"], d["coluna_cnpj"]), (1, "A"))
        self.chamar("/api/conferir", b"")
        self.assertEqual(self.esperar()["status"], "pronto")
        cab, _ = self.chamar("/api/baixar")
        self.assertIn("lista_conferida.xlsx", cab["Content-Disposition"])

    def test_pagina_inicial(self):
        cab, corpo = self.chamar("/")
        self.assertIn("text/html", cab["Content-Type"])
        self.assertIn("Conferência de cadastros".encode(), corpo)


if __name__ == "__main__":
    unittest.main()


class TestAjuda(unittest.TestCase):
    def test_paginas_de_ajuda(self):
        for rota in (*app.PAGINAS_DE_AJUDA, "/ajuda/licenca"):
            corpo = app.pagina_de_ajuda(rota).decode("utf-8")
            self.assertIn('<a href="/">Voltar</a>', corpo)
            self.assertNotIn("```", corpo)
            for img in re.findall(r'src="(/docs/[^"]+)"', corpo):
                self.assertTrue((app.RAIZ / img.lstrip("/")).exists(), img)
            for link in re.findall(r'href="(/ajuda[^"#]*)', corpo):
                self.assertIn(link, {*app.PAGINAS_DE_AJUDA, "/ajuda/licenca"}, (rota, link))
        readme = app.pagina_de_ajuda("/ajuda").decode("utf-8")
        self.assertIn('href="/ajuda/referencia#avisos-de-conferir-na-mão"', readme)
        self.assertIn('id="avisos-de-conferir-na-mão"', app.pagina_de_ajuda("/ajuda/referencia").decode("utf-8"))
        self.assertIn("<ol>", readme)
        self.assertNotIn("[![", readme)
        self.assertGreater(readme.count("<p>"), 8)

    def test_markdown_escapa_html(self):
        self.assertNotIn("<script>", app.markdown_para_html("texto <script>x</script>"))
