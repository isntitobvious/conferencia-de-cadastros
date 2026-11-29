"""Computador de empresa: arquivo apagado pelo antivírus, porta ocupada, API bloqueada."""
import os
import socket
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import Workbook  # noqa: E402

import app  # noqa: E402
from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402


class TestInstalacao(unittest.TestCase):
    def test_lista_cobre_os_arquivos_do_programa(self):
        pastas = ["conferidor/*.py", "conferidor/dados/*"]
        reais = {p.relative_to(RAIZ).as_posix() for g in pastas for p in RAIZ.glob(g)}
        self.assertLessEqual(reais, set(app.NECESSARIOS))

    def test_arquivo_que_falta_vira_frase(self):
        with mock.patch.object(app, "NECESSARIOS", ("web/index.html", "nao/existe.py")):
            with self.assertRaises(SystemExit) as e:
                app.conferir_instalacao()
        self.assertIn("nao/existe.py", str(e.exception))
        self.assertNotIn("web/index.html", str(e.exception))
        self.assertIn("antivírus", str(e.exception))


class TestPorta(unittest.TestCase):
    def test_porta_ocupada_usa_a_proxima(self):
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            s.listen()
            ocupada = s.getsockname()[1]
            with mock.patch.object(app, "ja_aberta", return_value=False):
                porta, aberta = app.porta_livre(ocupada, 5)
        self.assertGreater(porta, ocupada)
        self.assertFalse(aberta)

    def test_tela_ja_aberta_e_reaproveitada(self):
        with mock.patch.object(app, "ja_aberta", return_value=True):
            self.assertEqual(app.porta_livre(8501), (8501, True))


class TestApiBloqueada(unittest.TestCase):
    def conferir(self, sem_rede):
        class Fonte:
            nome = "teste"

            def buscar(self, c):
                if c in sem_rede:
                    return Consulta(c, "erro", fonte="t", erro="BrasilAPI: sem conexão (recusada)")
                return Consulta(c, "ok", situacao="ATIVA", fonte="t", dados={"uf": "SP"})

        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "UF"])
        for c in ("90234567000034", "90890123000057"):
            wb.active.append([c, "sp"])
        wb.save(p / "e.xlsx")
        return conferir(p / "e.xlsx", p / "s.xlsx", {"cnpj": 1, "uf": 2}, Fonte())

    def test_tudo_bloqueado_vira_um_aviso_so(self):
        r = self.conferir({"90234567000034", "90890123000057"})
        self.assertIn("Sem acesso à API", r["aviso"])
        self.assertEqual(r["manual"], [])
        self.assertEqual(r["linhas_alteradas"], 2)
        self.assertEqual((r["linhas"], r["sem_consulta"]), (0, 2))

    def test_parte_bloqueada_fica_na_lista(self):
        r = self.conferir({"90890123000057"})
        self.assertIn("1 CNPJ ficou sem consulta", r["aviso"])
        self.assertEqual(len(r["manual"]), 1)
        self.assertEqual((r["linhas"], r["sem_consulta"]), (1, 1))

    def test_com_rede_sem_aviso(self):
        self.assertEqual(self.conferir(set())["aviso"], "")


class TestFila(unittest.TestCase):
    def test_um_aviso_de_cep_por_linha(self):
        from conferidor.conferencia import _um_aviso_de_cep
        avisos = [("CEP de outro estado", "a"), ("CEP aponta para outra rua", "b"),
                  ("CEP não encontrado na base de CEP", "c"), ("Telefone", "d")]
        self.assertEqual(_um_aviso_de_cep(avisos), [("CEP não encontrado na base de CEP", "c"), ("Telefone", "d")])

    def test_fonte_propria_aparece_pelo_nome(self):
        class Banco:
            nome = "Banco da empresa"

            def buscar(self, c):
                return Consulta(c, "ok", situacao="ATIVA", fonte=self.nome, dados={"uf": "RJ"})

        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "UF"])
        wb.active.append(["90234567000034", "SP"])
        wb.save(p / "e.xlsx")
        r = conferir(p / "e.xlsx", p / "s.xlsx", {"cnpj": 1, "uf": 2}, Banco())
        self.assertEqual(r["mudou"][0][5], "Banco da empresa")

    def test_terminal_com_frases_da_tela(self):
        import json
        import subprocess
        p = Path(tempfile.mkdtemp())
        (p / "vazia.xlsx").write_bytes(b"")
        cfg = p / "config.json"
        cfg.write_text(json.dumps({"fonte": "base_local", "base_local": str(p / "sem_base")}), encoding="utf-8")
        wb = Workbook()
        wb.active.append(["CNPJ"])
        wb.active.append(["90234567000034"])
        wb.save(p / "e.xlsx")
        rodar = lambda *a: subprocess.run([sys.executable, str(RAIZ / "conferir.py"), *a], capture_output=True,  # noqa: E731
                                          cwd=p, env={**os.environ, "PYTHONIOENCODING": "utf-8"}).stderr.decode("utf-8")
        self.assertIn("O arquivo está vazio", rodar(str(p / "vazia.xlsx")))
        self.assertIn("Ainda não há dados baixados", rodar(str(p / "e.xlsx"), "--config", str(cfg)))


if __name__ == "__main__":
    unittest.main()
