"""Dado do cliente que não pode sumir e mensagens que precisam ser claras."""
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import Workbook  # noqa: E402

from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402
from conferidor.planilha import abrir_planilha  # noqa: E402

DADOS = {"90234567000034": {"rua": "AVENIDA REPUBLICA DO CHILE", "numero": "65", "bairro": "CENTRO", "cep": "20031912"},
         "90678901000049": {"rua": "AVENIDA PAULISTA", "numero": "100", "bairro": "BELA VISTA", "cep": "01310100"}}


class Fonte:
    nome = "teste"

    def buscar(self, c):
        return Consulta(c, "ok", dados=DADOS[c], situacao="ATIVA", fonte="teste")


def rodar(cab, linhas, cols):
    p = Path(tempfile.mkdtemp())
    wb = Workbook()
    wb.active.append(cab)
    for linha in linhas:
        wb.active.append(linha)
    wb.save(p / "e.xlsx")
    return conferir(p / "e.xlsx", p / "s.xlsx", cols, Fonte())


class TestDadoNaoSome(unittest.TestCase):
    def test_numero_na_rua_sem_coluna_de_numero_nao_some(self):
        r = rodar(["CNPJ", "Endereço"], [["90234567000034", "AV REPUBLICA DO CHILE 65"], ["90678901000049", "Rua Augusta 500"]],
                  {"cnpj": 1, "rua": 2})
        ruas = {m[0]: m[4] for m in r["mudou"] if m[2] == "Rua"}
        self.assertTrue(ruas[2].endswith(", 65"), ruas[2])
        self.assertEqual(ruas[3], "Avenida Paulista, 100")

    def test_complemento_do_endereco_antigo_avisa(self):
        r = rodar(["CNPJ", "Logradouro", "Número", "Complemento"], [["90678901000049", "Rua Augusta Sala 12", "500", ""]],
                  {"cnpj": 1, "rua": 2, "numero": 3, "complemento": 4})
        avisos = {m[2]: m[3] for m in r["manual"]}
        self.assertIn("Sala 12", avisos["Complemento do endereço antigo removido"])

    def test_cpf_na_coluna_do_cnpj(self):
        r = rodar(["CNPJ"], [["123.456.789-00"]], {"cnpj": 1})
        self.assertEqual(r["manual"][0][2], "CPF na coluna do CNPJ")

    def test_pdf_diz_o_que_fazer(self):
        with self.assertRaises(ValueError) as c:
            abrir_planilha("relatorio.pdf")
        self.assertIn("exporte", str(c.exception))

    def test_linha_sem_cnpj_ganha_formato(self):
        r = rodar(["CNPJ", "UF", "E-mail", "CEP"], [["", "sp", " TESTE@EXAMPLE.COM ", "1310100"]],
                  {"cnpj": 1, "uf": 2, "email": 3, "cep": 4})
        depois = {m[2]: m[4] for m in r["mudou"]}
        self.assertEqual((depois["UF"], depois["E-mail"], depois["CEP"]), ("SP", "teste@example.com", "01310-100"))
        self.assertEqual({m[5] for m in r["mudou"]}, {"Padronização"})

    def test_cabecalho_repetido_e_total_nao_contam(self):
        r = rodar(["CNPJ", "Logradouro"], [["90234567000034", "Avenida Republica do Chile"], ["CNPJ", "Logradouro"],
                                           ["Total", ""]], {"cnpj": 1, "rua": 2})
        self.assertEqual(r["linhas"], 1)

    def test_espaco_no_email_aparece(self):
        r = rodar(["CNPJ", "E-mail"], [["90234567000034", "  contato@a.example.com "]], {"cnpj": 1, "email": 2})
        self.assertIn(("E-mail", "contato@a.example.com"), [(m[2], m[4]) for m in r["mudou"]])

    def test_nome_que_nao_bate_nao_troca_nada(self):
        class OutraEmpresa(Fonte):
            def buscar(self, c):
                q = super().buscar(c)
                q.dados = {**q.dados, "razao_social": "BANCO QUALQUER S.A."}
                return q
        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Razão Social", "Logradouro"])
        wb.active.append(["90678901000049", "Padaria Pão Quente Ltda", "Rua Augusta"])
        wb.save(p / "e.xlsx")
        r = conferir(p / "e.xlsx", p / "s.xlsx", {"cnpj": 1, "razao_social": 2, "rua": 3}, OutraEmpresa())
        self.assertEqual([m for m in r["mudou"] if m[2] != "CNPJ"], [])
        self.assertIn("Nome não bate com o CNPJ", [m[2] for m in r["manual"]])

    def test_cnpj_nao_encontrado_ganha_formato(self):
        class Nada(Fonte):
            def buscar(self, c):
                return Consulta(c, "nao_encontrado", fonte="teste")
        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "UF", "Telefone", "Número", "Logradouro"])
        wb.active.append(["90.234.567/0000-34", "sp", "(11) 1333-4444", "", "RUA DAS FLORES"])
        wb.save(p / "e.xlsx")
        r = conferir(p / "e.xlsx", p / "s.xlsx", {"cnpj": 1, "uf": 2, "telefone": 3, "numero": 4, "rua": 5}, Nada())
        depois = {m[2]: m[4] for m in r["mudou"]}
        self.assertEqual(depois, {"CNPJ": "90234567000034", "UF": "SP", "Telefone": "1113334444", "Número": "S/N",
                                  "Rua": "Rua das Flores"})

    def test_complemento_antigo_sem_coluna_nao_vai_para_a_rua_nova(self):
        r = rodar(["CNPJ", "Logradouro", "Número"], [["90678901000049", "Rua Augusta Conjunto 4", "500"]],
                  {"cnpj": 1, "rua": 2, "numero": 3})
        ruas = [m[4] for m in r["mudou"] if m[2] == "Rua"]
        self.assertEqual(ruas, ["Avenida Paulista"])
        self.assertIn("Complemento do endereço antigo removido", [m[2] for m in r["manual"]])

    def test_atualizar_nome(self):
        class ComNome(Fonte):
            def buscar(self, c):
                q = super().buscar(c)
                q.dados = {**q.dados, "razao_social": "PADARIA SAO JOAO LTDA"}
                return q
        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Razão Social"])
        wb.active.append(["90234567000034", "PADARIA SAO JOAO LTDA"])
        wb.active.append(["90678901000049", "Padaria São João Ltda"])
        wb.save(p / "e.xlsx")
        cols = {"cnpj": 1, "razao_social": 2}
        r = conferir(p / "e.xlsx", p / "s.xlsx", cols, ComNome())
        self.assertNotIn("Nome da empresa", [m[2] for m in r["mudou"]])
        r = conferir(p / "e.xlsx", p / "s.xlsx", cols, ComNome(), atualizar_nome=True)
        nomes = {m[0]: m[4] for m in r["mudou"] if m[2] == "Nome da empresa"}
        self.assertEqual(nomes, {2: "Padaria São João Ltda"})

    def test_espaco_nas_pontas_sai_e_o_de_dentro_fica(self):
        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Razão Social", "Complemento"])
        wb.active.append(["90234567000034", "  Padaria  Pão Quente  ", "  SALA 06  "])
        wb.save(p / "e.xlsx")
        cols = {"cnpj": 1, "razao_social": 2, "complemento": 3}
        conferir(p / "e.xlsx", p / "s.xlsx", cols, Fonte())
        from openpyxl import load_workbook
        ws = load_workbook(p / "s.xlsx").active
        self.assertEqual((ws["B2"].value, ws["C2"].value), ("Padaria  Pão Quente", "SALA 06"))
        self.assertEqual(conferir(p / "s.xlsx", p / "s2.xlsx", cols, Fonte())["mudou"], [])

    def test_nome_da_empresa_bem_escrito(self):
        from conferidor.conferencia import nome_da_empresa
        self.assertEqual(nome_da_empresa("PETROLEO NACIONAL S A PETROLAR"), "Petróleo Nacional S.A. Petrolar")
        self.assertEqual(nome_da_empresa("CAIXA ECONOMICA MUNICIPAL"), "Caixa Econômica Municipal")


if __name__ == "__main__":
    unittest.main()
