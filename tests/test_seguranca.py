"""Servidor local só atende a própria tela; planilha com lixo no fim não trava."""
import http.client
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import Workbook  # noqa: E402

import app  # noqa: E402
from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402


class TestOrigem(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.servidor = app.criar_servidor(app.fontes_do_exemplo(), 0)
        threading.Thread(target=cls.servidor.serve_forever, daemon=True).start()
        cls.porta = cls.servidor.server_address[1]

    @classmethod
    def tearDownClass(cls):
        cls.servidor.shutdown()
        cls.servidor.server_close()

    def pedir(self, metodo, rota, cabecalhos):
        c = http.client.HTTPConnection("127.0.0.1", self.porta, timeout=10)
        c.request(metodo, rota, body=b"" if metodo == "POST" else None, headers=cabecalhos)
        status = c.getresponse().status
        c.close()
        return status

    def test_aceita_a_propria_tela(self):
        local = f"127.0.0.1:{self.porta}"
        self.assertEqual(self.pedir("GET", "/api/ajustes", {"Host": local}), 200)
        self.assertEqual(self.pedir("GET", "/api/ajustes", {"Host": f"localhost:{self.porta}"}), 200)
        self.assertEqual(self.pedir("POST", "/api/sair-do-exemplo", {"Host": local, "Origin": f"http://{local}"}), 200)

    def test_recusa_outro_site(self):
        local = f"127.0.0.1:{self.porta}"
        self.assertEqual(self.pedir("GET", "/api/ajustes", {"Host": "evil.example"}), 403)
        self.assertEqual(self.pedir("POST", "/api/conferir", {"Host": local, "Origin": "http://evil.example"}), 403)


class TestPlanilhaComLixoNoFim(unittest.TestCase):
    def test_celula_perdida_na_ultima_linha_nao_trava(self):
        class Fonte:
            nome = "teste"

            def buscar(self, c):
                return Consulta(c, "ok", situacao="ATIVA", fonte="t", dados={"uf": "SP"})

        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "UF"])
        wb.active.append(["90234567000034", "sp"])
        wb.active.cell(1048576, 5).value = "x"
        wb.save(p / "e.xlsx")
        inicio = time.monotonic()
        r = conferir(p / "e.xlsx", p / "s.xlsx", {"cnpj": 1, "uf": 2}, Fonte())
        self.assertEqual(r["linhas"], 1)
        self.assertLess(time.monotonic() - inicio, 20)


if __name__ == "__main__":
    unittest.main()
