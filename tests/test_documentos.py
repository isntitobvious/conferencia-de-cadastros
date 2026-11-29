import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook  # noqa: E402

from conferidor.conferencia import _avisos_ie  # noqa: E402
from conferidor.documentos import cnpj_valido, limpar_cnpj, validar_ie  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402


class TestCNPJ(unittest.TestCase):
    def test_digito_verificador(self):
        self.assertTrue(cnpj_valido("90234567000034"))
        self.assertFalse(cnpj_valido("90234567000182"))
        self.assertFalse(cnpj_valido("11111111111111"))
        self.assertFalse(cnpj_valido("9023456700011"))

    def test_limpar(self):
        self.assertEqual(limpar_cnpj("90.234.567/0000-34"), "90234567000034")
        self.assertEqual(limpar_cnpj(360305000023), "00360305000023")
        self.assertEqual(limpar_cnpj(360305000023.0), "00360305000023")
        self.assertEqual(limpar_cnpj(None), "")


class TestIE(unittest.TestCase):
    def test_digitos(self):
        self.assertTrue(validar_ie("SP", "110.042.490.114"))
        self.assertFalse(validar_ie("SP", "110042490115"))
        self.assertTrue(validar_ie("DF", "0730000000066"))
        self.assertFalse(validar_ie("DF", "0730000000067"))
        self.assertTrue(validar_ie("PR", "1234567850"))
        self.assertFalse(validar_ie("PR", "1234567851"))
        self.assertIsNone(validar_ie("MG", "0623079040081"))
        self.assertIsNone(validar_ie("SP", ""))
        self.assertTrue(validar_ie("MG", "ISENTO"))

    def test_aviso_so_para_digito_errado(self):
        ws = Workbook().active
        consultas, cnpjs, linhas = {}, {}, []
        for r, (uf, ie) in enumerate([("DF", "0730000000066"), ("DF", "0730000000067"), ("MG", "123"),
                                      ("DF", ""), ("DF", None)], 1):
            ws.cell(r, 1, ie)
            cnpjs[r] = f"{r:014d}"
            consultas[cnpjs[r]] = Consulta(cnpjs[r], "ok", {"uf": uf}, situacao="ATIVA")
            linhas.append(r)
        avisos = _avisos_ie(ws, linhas, {"ie": 1}, cnpjs, consultas)
        self.assertEqual(list(avisos), [2])
        self.assertEqual(avisos[2][0], "IE com dígitos inválidos")


if __name__ == "__main__":
    unittest.main()
