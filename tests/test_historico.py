"""Histórico das conferências, limites separados de bairro e cidade e ajustes embutidos na página."""
import json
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
from conferidor import config  # noqa: E402
from conferidor.config import Fontes  # noqa: E402
from conferidor.fontes import CEPArquivo, FonteArquivo  # noqa: E402


class TestHistorico(unittest.TestCase):
    def setUp(self):
        tmp = Path(tempfile.mkdtemp())
        self.entrada, respostas = gerar_exemplo.gerar(tmp)
        self.historico = tmp / "historico"
        self.servidor = app.criar_servidor(Fontes(FonteArquivo(respostas), CEPArquivo(respostas / "cep")), 0,
                                           historico=self.historico)
        threading.Thread(target=self.servidor.serve_forever, daemon=True).start()
        self.base = f"http://127.0.0.1:{self.servidor.server_address[1]}"

    def tearDown(self):
        self.servidor.shutdown()
        self.servidor.server_close()

    def chamar(self, rota, dados=None):
        req = urllib.request.Request(self.base + rota, data=dados, method="POST" if dados is not None else "GET")
        with urllib.request.urlopen(req) as r:
            return r.headers, r.read()

    def conferir(self):
        self.chamar("/api/planilha?nome=planilha.xlsx", self.entrada.read_bytes())
        self.chamar("/api/conferir", b"")
        for _ in range(100):
            if json.loads(self.chamar("/api/andamento")[1])["status"] != "rodando":
                return
            time.sleep(0.05)

    def test_guarda_e_baixa(self):
        self.conferir()
        itens = json.loads(self.chamar("/api/historico")[1])
        self.assertEqual(len(itens), 1)
        h = itens[0]
        self.assertEqual((h["arquivo"], h["linhas"], h["origem"]), ("planilha.xlsx", 13, "Exemplo"))
        self.assertIn("por extenso", h["regras"].lower())
        cab, corpo = self.chamar(f"/api/historico/{h['id']}/planilha")
        self.assertIn("_conferida.xlsx", cab["Content-Disposition"])
        self.assertTrue(corpo.startswith(b"PK"))
        cab, _ = self.chamar(f"/api/historico/{h['id']}/relatorio")
        self.assertIn("_relatorio.xlsx", cab["Content-Disposition"])
        for rota in (f"/api/historico/{h['id']}/outro", "/api/historico/..%2F..%2Fx/planilha", "/api/historico/123/planilha"):
            with self.assertRaises(urllib.error.HTTPError) as c:
                self.chamar(rota)
            self.assertEqual(c.exception.code, 404)

    def test_fica_so_com_as_ultimas(self):
        original = app.HISTORICO
        app.HISTORICO = 2
        try:
            for _ in range(3):
                self.conferir()
        finally:
            app.HISTORICO = original
        self.assertEqual(len(json.loads(self.chamar("/api/historico")[1])), 2)
        self.assertEqual(len([p for p in self.historico.iterdir() if p.is_dir()]), 2)

    def test_pagina_ja_vem_com_os_ajustes(self):
        pagina = self.chamar("/")[1].decode("utf-8")
        self.assertNotIn("/*AJUSTES*/null", pagina)
        self.assertIn('"regras":', pagina)


class TestExemplo(unittest.TestCase):
    """O exemplo usa respostas gravadas, não entra no histórico e não mexe na origem escolhida."""

    def test_exemplo_e_volta(self):
        pasta = Path(tempfile.mkdtemp())
        arq = pasta / "config.json"
        arq.write_text('{"conferir_cep": false, "nome_das_cidades": false}', encoding="utf-8")
        cfg = config.carregar(arq)
        servidor = app.criar_servidor(config.montar_fontes(cfg), 0, cfg=cfg, caminho_config=arq, historico=pasta / "h")
        threading.Thread(target=servidor.serve_forever, daemon=True).start()
        base = f"http://127.0.0.1:{servidor.server_address[1]}"

        def chamar(rota, dados=None):
            req = urllib.request.Request(base + rota, data=dados, method="POST" if dados is not None else "GET")
            with urllib.request.urlopen(req) as r:
                return json.loads(r.read())
        try:
            antes = arq.read_text(encoding="utf-8")
            d = chamar("/api/exemplo", b"")
            self.assertTrue(d["exemplo"])
            self.assertEqual(chamar("/api/ajustes")["origem"], "Exemplo")
            chamar("/api/conferir", b"")
            for _ in range(100):
                if chamar("/api/andamento")["status"] != "rodando":
                    break
                time.sleep(0.05)
            r = chamar("/api/resultado")
            self.assertTrue(r["exemplo"])
            motivos = {m[2] for m in r["manual"]}
            self.assertTrue({"CNPJ baixado", "CNPJ inválido", "CNPJ repetido na planilha", "CPF na coluna do CNPJ"} <= motivos, motivos)
            campos = {m[2] for m in r["mudou"]}
            self.assertTrue({"CNPJ", "CEP", "Rua", "Complemento", "E-mail", "Telefone"} <= campos, campos)
            self.assertEqual(chamar("/api/historico"), [])
            self.assertEqual(chamar("/api/sair-do-exemplo", b"")["origem"], "API")
            self.assertEqual(arq.read_text(encoding="utf-8"), antes)
        finally:
            servidor.shutdown()
            servidor.server_close()


class TestLimites(unittest.TestCase):
    def test_formato_antigo_e_novo(self):
        self.assertEqual(config.limites(35), {"bairro": 35, "cidade": 35})
        self.assertEqual(config.limites(None), {"bairro": None, "cidade": None})
        self.assertEqual(config.limites({"bairro": 30}), {"bairro": 30, "cidade": None})
        for ruim in ("35", {"bairro": 0}, {"cidade": True}, [35]):
            with self.assertRaises(ValueError):
                config.limites(ruim)

    def test_limite_com_um_numero_so_vale_para_os_dois(self):
        arq = Path(tempfile.mkdtemp()) / "config.json"
        arq.write_text('{"limite": 40}', encoding="utf-8")
        self.assertEqual(config.carregar(arq)["limite"], {"bairro": 40, "cidade": 40})

    def test_limite_so_do_bairro(self):
        from openpyxl import Workbook
        from conferidor.conferencia import conferir
        from conferidor.fontes import Consulta
        grande = "Jardim " + "Muito Comprido " * 3

        class Fonte:
            nome = "teste"

            def buscar(self, c):
                return Consulta(c, "ok", dados={"bairro": grande, "cidade": grande}, situacao="ATIVA", fonte="teste")

        pasta = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Bairro", "Cidade"])
        wb.active.append(["90234567000034", grande, grande])
        wb.save(pasta / "e.xlsx")
        r = conferir(pasta / "e.xlsx", pasta / "s.xlsx", {"cnpj": 1, "bairro": 2, "cidade": 3}, Fonte(),
                     limite={"bairro": 20, "cidade": None})
        motivos = [m[2] for m in r["manual"]]
        self.assertTrue(any(m.startswith("Bairro passa de 20") for m in motivos))
        self.assertFalse(any(m.startswith("Cidade passa") for m in motivos))


if __name__ == "__main__":
    unittest.main()
