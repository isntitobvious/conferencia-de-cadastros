"""Uso de ponta a ponta com a Receita simulada: planilha bagunçada (títulos no topo, cabeçalho em inglês,"""
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "exemplo"))

from openpyxl import Workbook, load_workbook  # noqa: E402

import gerar_exemplo  # noqa: E402
from conferidor.colunas import detectar  # noqa: E402
from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import CEPArquivo, FonteArquivo  # noqa: E402
from conferidor.planilha import abrir_planilha  # noqa: E402

CAB = ["Código", "Tax Number 1", "Main Name", "Street", "House Number", "District", "City", "Postal Code",
       "Region", "Telephone", "E-Mail Address", "Obs"]
LINHAS = [
    ["001", "90.234.567/0000-34", "Padaria Sao Joao Ltda", "R. das Flores", "100", "Centro", "São Paulo", "01001-000",
     "SP", "1110000101", "contato@saojoao.example.com", "certo"],
    ["002", "90678901000049", "Oficina Mecanica Sul Ltda", "Rua dos Andradas", "1234", "Centro Histórico",
     "Porto Alegre", "90020-015", "RS", "(51) 1000-0909", "ERRADO@x.example.com", "telefone e e-mail errados"],
    ["003", "88999000000007", "Empresa Inventada Ltda", "Rua X", "1", "Centro", "Recife", "50010-000", "PE", "", "",
     "CNPJ que não existe"],
    ["004", "90234567000182", "Padaria", "", "", "", "", "", "", "", "", "dígito errado"],
    ["005", "90.234.567/0000-34", "Padaria Sao Joao Ltda", "R. das Flores", "100", "Centro", "São Paulo",
     "01001-000", "SP", "", "", "repetido"],
    ["006", 360305000023, "Industria Textil Alfa Ltda", "rua teste", "10", "centro", "goiania", 1001000, "go", "", "",
     "zero comido"],
    ["007", "1,12223E+13", "Padaria", "", "", "", "", "", "", "", "", "notação científica"],
    ["008", 90234567000000, "Padaria", "", "", "", "", "", "", "", "", "fim zerado"],
    ["009", "", "Sem CNPJ Ltda", "Rua A", "1", "", "", "", "", "", "", "vazio"],
    ["010", "N/A", "Sem CNPJ 2", "", "", "", "", "", "", "", "", "N/A"],
    ["Total", "", "", "", "", "", "", "", "", "", "", ""],
    CAB,
    ["011", "90789012000059", "Loja Antiga Ltda", "Rua Velha", "1", "Centro", "Recife", "50010-000", "PE", "", "",
     "baixada"],
    ["012", "90345678000018", "Mercearia Boa Saude", "", "", "", "", "", "", "", "", "só CNPJ e nome"],
]


class TestPlanilhaBaguncada(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        _, respostas = gerar_exemplo.gerar(cls.tmp)
        cls.fonte, cls.cep = FonteArquivo(respostas), CEPArquivo(respostas / "cep")
        wb = Workbook()
        ws = wb.active
        ws.append(["RELATÓRIO DE PARCEIROS"])
        ws.append(["gerado em 01/01/2026"])
        ws.append([])
        ws.append(CAB)
        ws.append(["código interno", "CNPJ do parceiro", "razão", "rua", "nº", "bairro", "cidade", "cep", "uf", "fone",
                   "e-mail", ""])
        for linha in LINHAS:
            ws.append(linha)
        cls.entrada = cls.tmp / "entrada.xlsx"
        wb.save(cls.entrada)
        cls.r = cls.rodar(cls.entrada, cls.tmp / "saida.xlsx")

    @classmethod
    def rodar(cls, entrada, saida):
        aba, cab, primeira, colunas = detectar(abrir_planilha(entrada))
        return conferir(entrada, saida, colunas, cls.fonte, aba=aba, linha_cabecalho=cab, primeira_linha=primeira,
                        fonte_cep=cls.cep, abreviar=True, limite=35)

    def motivo(self, linha):
        return [m[2] for m in self.r["manual"] if m[0] == linha]

    def test_acha_cabecalho_dados_e_colunas(self):
        aba, cab, primeira, colunas = detectar(abrir_planilha(self.entrada))
        self.assertEqual((cab, primeira), (4, 6))
        self.assertEqual({c: colunas[c] for c in ("cnpj", "razao_social", "rua", "cep", "telefone", "email")},
                         {"cnpj": 2, "razao_social": 3, "rua": 4, "cep": 8, "telefone": 10, "email": 11})

    def test_cada_caso_tem_o_aviso_certo(self):
        self.assertIn("CNPJ repetido na planilha", self.motivo(6))
        self.assertIn("CNPJ não existe na Receita", self.motivo(8))
        self.assertIn("CNPJ inválido", self.motivo(9))
        self.assertIn("CNPJ parece estragado pelo Excel", self.motivo(12))
        self.assertIn("CNPJ parece estragado pelo Excel", self.motivo(13))
        self.assertIn("CNPJ vazio", self.motivo(14))
        self.assertIn("CNPJ não informado", self.motivo(15))
        self.assertIn("Linha de cabeçalho repetida", self.motivo(17))
        self.assertIn("CNPJ baixado", self.motivo(18))

    def test_corrige_o_que_esta_errado(self):
        mudou = {(m[0], m[2]): m[4] for m in self.r["mudou"]}
        self.assertEqual(mudou[(7, "Telefone")], "5110000505")
        self.assertEqual(mudou[(7, "E-mail")], "fiscal@oficsul.example.com")
        self.assertEqual(mudou[(11, "CNPJ")], "00360305000023")
        self.assertEqual(mudou[(19, "Rua")], "Av. Brasil")
        self.assertEqual({m[2] for m in self.r["mudou"] if m[0] == 6}, {"CNPJ"})

    def test_uma_entrada_por_celula(self):
        chaves = [(m[0], m[2]) for m in self.r["mudou"]]
        self.assertEqual(len(chaves), len(set(chaves)))
        cep = [m for m in self.r["mudou"] if m[:3] == (11, "00360305000023", "CEP")][0]
        self.assertEqual((cep[3], cep[4]), ("1001000", "75132-000"))

    def test_planilha_gerada_so_tem_os_dados(self):
        antes, depois = load_workbook(self.entrada), load_workbook(self.tmp / "saida.xlsx")
        self.assertEqual(antes.sheetnames, depois.sheetnames)
        self.assertEqual(antes.active.dimensions, depois.active.dimensions)
        self.assertEqual(depois.active.cell(6, 12).value, "certo")

    def test_segunda_rodada_nao_muda_nada(self):
        r2 = self.rodar(self.tmp / "saida.xlsx", self.tmp / "saida2.xlsx")
        self.assertEqual(r2["mudou"], [])


if __name__ == "__main__":
    unittest.main()
