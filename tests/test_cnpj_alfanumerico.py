"""CNPJ alfanumérico (IN RFB 2.229/2024). Exemplo oficial da Receita: 12.ABC.345/01DE-35 (perguntas e respostas,"""
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import Workbook, load_workbook  # noqa: E402

from conferidor.conferencia import conferir  # noqa: E402
from conferidor.documentos import cnpj_valido, limpar_cnpj  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402
from conferidor.padronizacao import formatar_cnpj  # noqa: E402


class TestCnpjAlfanumerico(unittest.TestCase):
    def test_exemplo_oficial(self):
        self.assertEqual(limpar_cnpj("12.ABC.345/01DE-35"), "12ABC34501DE35")
        self.assertEqual(limpar_cnpj("12abc34501de35"), "12ABC34501DE35")
        self.assertTrue(cnpj_valido("12ABC34501DE35"))
        self.assertFalse(cnpj_valido("12ABC34501DE34"))
        self.assertEqual(formatar_cnpj("12ABC34501DE35", "pontuado"), "12.ABC.345/01DE-35")

    def test_numerico_continua_igual(self):
        self.assertEqual(limpar_cnpj(360305000023), "00360305000023")
        self.assertEqual(limpar_cnpj("N/A"), "")
        self.assertTrue(cnpj_valido("90234567000034"))

    def test_conferencia_com_alfanumerico(self):
        class Fonte:
            nome = "teste"

            def buscar(self, c):
                if c == "12ABC34501DE35":
                    return Consulta(c, "ok", dados={"rua": "RUA DAS FLORES", "numero": "10"}, situacao="ATIVA", fonte="t")
                return Consulta(c, "nao_encontrado", fonte="t")

        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Logradouro", "Número"])
        wb.active.append(["12.abc.345/01de-35", "R DAS FLORES", "10"])
        wb.active.append(["12.ABC.345/01DE-34", "Rua B", "1"])
        wb.save(p / "e.xlsx")
        r = conferir(p / "e.xlsx", p / "s.xlsx", {"cnpj": 1, "rua": 2, "numero": 3}, Fonte(),
                     formatos={"cnpj": "pontuado"})
        self.assertEqual(load_workbook(p / "s.xlsx").active["A2"].value, "12.ABC.345/01DE-35")
        motivos = {m[0]: m[2] for m in r["manual"]}
        self.assertNotIn(2, motivos)
        self.assertEqual(motivos[3], "CNPJ inválido")


if __name__ == "__main__":
    unittest.main()
