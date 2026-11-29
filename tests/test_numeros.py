"""Identificadores salvos como número: zero à esquerda perdido, notação científica, saída como texto."""
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from apoio import conferir_com_relatorio  # noqa: E402
from conferidor.documentos import estragado_pelo_excel
from conferidor.fontes import Consulta

DADOS = {"razao_social": "X", "rua": "RUA DAS FLORES", "numero": "65", "cep": "01001000", "uf": "SP"}


class Fonte:
    def buscar(self, c):
        return Consulta(c, "ok", dict(DADOS), situacao="ATIVA", fonte="teste", data_consulta="hoje")


def rodar(linhas):
    pasta = Path(tempfile.mkdtemp())
    wb = Workbook()
    ws = wb.active
    ws.append(["CNPJ", "Rua", "Número", "CEP", "UF", "Telefone", "IE"])
    for l in linhas:
        ws.append(l)
    wb.save(pasta / "e.xlsx")
    cols = {"cnpj": 1, "rua": 2, "numero": 3, "cep": 4, "uf": 5, "telefone": 6, "ie": 7}
    conferir_com_relatorio(pasta / "e.xlsx", pasta / "s.xlsx", cols, Fonte(), linha_cabecalho=1, primeira_linha=2, abreviar=True, limite=35)
    out = load_workbook(pasta / "s.xlsx")
    return out["Sheet"], list(out["o que mudou"].iter_rows(min_row=2, values_only=True)), \
        list(out["conferir na mão"].iter_rows(min_row=2, values_only=True))


class TestNumeros(unittest.TestCase):
    def test_cnpj_sem_zero_volta_completo_como_texto(self):
        ws, mud, _ = rodar([[360305000023, "R. das Flores", 65, "01001-000", "SP", 1113334444, ""]])
        self.assertEqual(ws["A2"].value, "00360305000023")
        self.assertEqual(ws["A2"].number_format, "@")
        self.assertIn(("CNPJ", "360305000023", "00360305000023"), [(m[2], m[3], m[4]) for m in mud])

    def test_mudancas_e_conferir_na_mao_em_ordem_crescente_de_linha(self):
        _, mud, man = rodar([["90890123000057", "Rua x", 1, "01001-000", "SP", "", ""],
                             [360305000023, "R. das Flores", 65, "01001000", "sp", "", ""],
                             ["12345678", "R. das Flores", 65, "01001-000", "SP", "", ""],
                             [1234567000004, "R. das Flores", 65, 1001000, "SP", "", ""]])
        for tabela in (mud, man):
            linhas = [m[0] for m in tabela]
            self.assertEqual(linhas, sorted(linhas))
        self.assertEqual([m[0] for m in mud][:1], [2])

    def test_cep_de_7_digitos_ganha_zero_e_hifen(self):
        ws, mud, _ = rodar([[360305000023, "R. das Flores", 65, 1001000, "SP", "", ""]])
        self.assertEqual(ws["D2"].value, "01001-000")
        self.assertEqual([(m[2], m[3], m[5]) for m in mud if m[2] == "CEP"], [("CEP", "1001000", "Padronização")])

    def test_telefone_e_ie_numericos_saem_como_texto_sem_mudar_digitos(self):
        ws, _, _ = rodar([[360305000023, "R. das Flores", 65, "01001-000", "SP", 1113334444, 110042490114]])
        self.assertEqual((ws["F2"].value, ws["G2"].value), ("1113334444", "110042490114"))
        self.assertEqual(ws["G2"].number_format, "@")

    def test_cnpj_curto_invalido_aparece_como_esta(self):
        _, _, man = rodar([[12345678, "RUA X", 1, "01001-000", "SP", "", ""]])
        self.assertEqual(man[0][:3], (2, "12345678", "CNPJ inválido"))

    def test_cnpj_vazio_aparece_vazio(self):
        _, _, man = rodar([[None, "RUA X", 1, "01001-000", "SP", "", ""]])
        self.assertEqual((man[0][0], man[0][1] or "", man[0][2]), (2, "", "CNPJ vazio"))

    def test_fim_zerado_ou_notacao_cientifica_nao_tem_conserto(self):
        self.assertTrue(estragado_pelo_excel(33000200000000.0, "33000200000000"))
        self.assertTrue(estragado_pelo_excel("3,30002E+13", "330002013"))
        self.assertFalse(estragado_pelo_excel(191, "191"))
        _, _, man = rodar([[33000200000000, "RUA X", 1, "01001-000", "SP", "", ""]])
        self.assertEqual(man[0][2], "CNPJ parece estragado pelo Excel")

    def test_cnpj_com_mascara_fica_so_com_numeros(self):
        ws, mud, _ = rodar([["90.890.123/0000-57", "R. das Flores", 65, "01001-000", "SP", "", ""]])
        self.assertEqual(ws["A2"].value, "90890123000057")
        self.assertEqual(len([m for m in mud if m[2] == "CNPJ"]), 1)


class TestRegrasGerais(unittest.TestCase):
    def test_telefone_com_ddd_inexistente_nao_substitui_o_valido(self):
        from conferidor.conferencia import _ddd_valido
        self.assertFalse(_ddd_valido("0010000104"))
        self.assertTrue(_ddd_valido("6112069000"))
        self.assertTrue(_ddd_valido("1113334444"))

    def test_letra_trocada_isolada_e_equivalente_com_tolerancia(self):
        from conferidor.texto import equivalentes
        self.assertTrue(equivalentes("Av. Eng. Luís Carlos Berrini", "Av. Eng. Luiz Carlos Berrini", tolerancia=True))
        self.assertFalse(equivalentes("Av. Eng. Luís Carlos Berrini", "Av. Eng. Luiz Carlos Berrini"))

    def test_e2e_telefone_luis_e_cidade(self):
        class F2:
            def buscar(self, c):
                d = {"razao_social": "X", "rua": "AVENIDA ENGENHEIRO LUIZ CARLOS BERRINI", "cidade": "SAO PAULO",
                     "telefone": "0010000104"}
                return Consulta(c, "ok", d, situacao="ATIVA", fonte="t", data_consulta="h", telefones=["0010000104"])
        class Mun:
            def nome(self, uf, texto):
                return "São Paulo" if str(texto).lower().replace("ã", "a").startswith("sao pa") else None
        pasta = Path(tempfile.mkdtemp())
        wb = Workbook(); ws = wb.active
        ws.append(["CNPJ", "Rua", "Cidade", "Telefone"])
        ws.append(["90890123000057", "Avenida Engenheiro Luís Carlos Berrini", "Sao Paolo", "(61) 1206-9000"])
        wb.save(pasta / "e.xlsx")
        conferir_com_relatorio(pasta / "e.xlsx", pasta / "s.xlsx", {"cnpj": 1, "rua": 2, "cidade": 3, "telefone": 4}, F2(),
                 linha_cabecalho=1, primeira_linha=2, fonte_municipios=Mun(), abreviar=True, limite=35)
        out = load_workbook(pasta / "s.xlsx")
        ws = out["Sheet"]
        self.assertEqual(ws["B2"].value, "Av. Eng. Luís Carlos Berrini")
        self.assertEqual(ws["C2"].value, "São Paulo")
        self.assertEqual(ws["D2"].value, "6112069000")
        motivos = [r[2] for r in out["conferir na mão"].iter_rows(min_row=2, values_only=True)]
        self.assertNotIn("Telefone da Receita com DDD inexistente", motivos)


if __name__ == "__main__":
    unittest.main()
