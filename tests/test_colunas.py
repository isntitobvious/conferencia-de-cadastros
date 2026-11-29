import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook  # noqa: E402

from conferidor.conferencia import resolver_coluna  # noqa: E402
import tempfile

from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import FonteArquivo  # noqa: E402
from conferidor.colunas import descrever_colunas, detectar_cabecalho, detectar_primeira_linha, sugerir  # noqa: E402


def planilha(linhas):
    wb = Workbook()
    ws = wb.active
    for l in linhas:
        ws.append(l)
    return ws


DADOS = [
    ["90890123000057", "PETROLAR SA", "PETROLAR", "AV REPUBLICA DO CHILE", "65", "CENTRO",
     "RIO DE JANEIRO", "20031-170", "RJ", "(21) 1166-0000", "a@petrolar.example.com"],
    ["00360305000023", "BANCO QUORVEL SA", "", "SAUN QUADRA 5", "SN", "ASA NORTE", "BRASILIA",
     "70040912", "DF", "6114939002", ""],
    ["01234567000004", "BEBIDAS GAMA SA", "GAMA", "RUA DR RENATO", "1017", "ITAIM", "SAO PAULO",
     "04530001", "SP", "11 1313-5680", "x@gama.example.com"],
]
CAMPOS = ["cnpj", "razao_social", "nome_fantasia", "rua", "numero", "bairro", "cidade", "cep",
          "uf", "telefone", "email"]


class TestColunas(unittest.TestCase):
    def confere(self, ws, linha, ordem=CAMPOS):
        esperado = {campo: i + 1 for i, campo in enumerate(ordem)}
        self.assertEqual(sugerir(ws, linha), esperado)

    def test_planilha_organizada(self):
        ws = planilha([["CNPJ", "Razão Social", "Nome Fantasia", "Rua", "Número", "Bairro", "Cidade",
                        "CEP", "UF", "Telefone", "E-mail"]] + DADOS)
        self.assertEqual(detectar_cabecalho(ws), 1)
        self.confere(ws, 1)

    def test_nomes_diferentes_e_ordem_embaralhada(self):
        ordem = ["uf", "cep", "email", "cnpj", "cidade", "razao_social", "telefone", "rua",
                 "bairro", "numero", "nome_fantasia"]
        nomes = {"uf": "Estado", "cep": "CEP", "email": "Correio eletrônico", "cnpj": "CGC",
                 "cidade": "Município", "razao_social": "Nome", "telefone": "Fone",
                 "rua": "Logradouro", "bairro": "Bairro", "numero": "Nº", "nome_fantasia": "Fantasia"}
        idx = {c: i for i, c in enumerate(CAMPOS)}
        ws = planilha([[nomes[c] for c in ordem]] + [[l[idx[c]] for c in ordem] for l in DADOS])
        self.confere(ws, 1, ordem)

    def test_sem_cabecalho_util_acha_pelo_conteudo(self):
        ws = planilha([["col1", "col2", "col3", "col4", "col5", "col6", "col7", "col8", "col9",
                        "col10", "col11"]] + DADOS)
        s = sugerir(ws, 1)
        for campo in ("cnpj", "rua", "cep", "uf", "telefone", "email"):
            self.assertEqual(s[campo], CAMPOS.index(campo) + 1, campo)
        self.assertNotIn("bairro", s)

    def test_modelo_com_linhas_de_titulo_e_cabecalho_repetido(self):
        topo = [["Tabela/Table/Structure"] + ["LFA1", "LFB1", "LFA1", "WYT3", "LFA1", "LFA1",
                "LFA1", "LFA1", "LFA1", "LFA1"],
                ["Campo", "STCD1", "NAME1", "STRAS", "HOUSE_NUM1", "ORT02", "ORT01", "PSTLZ",
                 "REGIO", "TELF1", "SMTP_ADDR"],
                ["Descrição", "CNPJ", "Nome 1", "Rua", "Número", "Bairro", "Cidade", "CEP", "UF",
                 "Telefone", "E-mail"]]
        linhas = topo + [[""] + l[:2] + l[3:] for l in DADOS]
        ws = planilha(linhas)
        r = detectar_cabecalho(ws)
        self.assertIn(r, (2, 3))
        s = sugerir(ws, 3)
        self.assertEqual([s[c] for c in ("cnpj", "razao_social", "rua", "cep", "uf", "email")],
                         [2, 3, 4, 8, 9, 11])

    def test_primeira_linha_pula_descricao_e_conferir_usa_numeros(self):
        ws = planilha([["LFA1", "LFA1"], ["STCD1", "NAME1"], ["CNPJ", "Nome 1"],
                       ["90890123000057", "PETROLAR"], ["00360305000023", "BB"]])
        self.assertEqual(detectar_primeira_linha(ws, 2, 1), 4)
        tmp = Path(tempfile.mkdtemp())
        entrada = tmp / "in.xlsx"
        ws.parent.save(entrada)
        raiz = Path(__file__).resolve().parent.parent
        r = conferir(entrada, tmp / "out.xlsx", {"cnpj": 1, "razao_social": 2},
                     FonteArquivo(raiz / "exemplo" / "respostas"), linha_cabecalho=2, primeira_linha=4, abreviar=True, limite=35)
        self.assertEqual(r["linhas"], 2)

    def test_nome_do_campo_em_outra_linha_do_topo(self):
        ws = planilha([["Fornecedor"] * 3,
                       ["Tax number 1", "Name 1", "Search term 1"],
                       [],
                       ["Informe o número do documento do fornecedor sem pontuação alguma",
                        "Razão social conforme consta no cadastro da Receita",
                        "Campo usado nas buscas internas do cadastro"],
                       ["Obrigatório"] * 3,
                       ["90890123000057", "ALFA SA", "Alfa"],
                       ["00360305000023", "BETA SA", "Beta"]])
        s = sugerir(ws, 4, 6)
        self.assertEqual(s.get("nome_fantasia"), 3)

    def test_descrever_mostra_letra_e_exemplo(self):
        ws = planilha([["CNPJ", "Rua"]] + DADOS)
        d = descrever_colunas(ws, 1)
        self.assertEqual((d[0]["letra"], d[0]["exemplos"][0]), ("A", "90890123000057"))
        self.assertEqual(d[1]["cabecalho"], "Rua")

    def test_cabecalho_repetido_exige_numero(self):
        ws = planilha([["LFA1", "LFA1", "CNPJ"]] + [[1, 2, 3]])
        with self.assertRaises(ValueError) as e:
            resolver_coluna(ws, 1, "LFA1")
        self.assertIn("mais de uma coluna (A, B)", str(e.exception))
        self.assertEqual(resolver_coluna(ws, 1, 2), 2)
        self.assertEqual(resolver_coluna(ws, 1, "CNPJ"), 3)
        with self.assertRaises(ValueError):
            resolver_coluna(ws, 1, 9)


class TestModeloVariasLinhas(unittest.TestCase):
    """Modelo com 4 linhas de cabeçalho (tabela, código, nome, descrição); dados inventados."""

    def planilha(self):
        topo = [
            ["LFA1"] * 12,
            ["NAME1", "NAME2", "REGIO", "ORT02", "ORT01", "PSTLZ", "SORT1", "HOUSE_NUM1", "STREET", "STR_SUPPL1", "STCD1", "STCD3"],
            ["Nome 1", "Nome 2", "Estado", "Bairro", "Cidade", "CEP", "Search term 1", "Número", "Rua", "Complemento",
             "Tax Number 1", "Tax Number 3"],
            ["Descrição do campo"] * 12,
        ]
        dados = [["Gama Comercial Ltda", None, None, None, None, "15000-000", None, None, None, None, None, None],
                 ["Alfa Transportes Ltda", None, "PR", "Centro ", "Curitiba ", "80010-000", "Alfa", "S/N",
                  "Rod. Br 376 Km 649 ", "Posto", "90890123000057", "1234567850"],
                 ["Beta Química Fina Ltda", None, "SP", "Jd. Primavera", "Campinas", "13010-000", "Beta", "444",
                  "R. das Flores", None, "00360305000023", "110042490114"]]
        return planilha(topo + dados)

    def test_acha_os_campos_e_a_primeira_linha(self):
        ws = self.planilha()
        lc = detectar_cabecalho(ws)
        p = detectar_primeira_linha(ws, lc, sugerir(ws, lc).get("cnpj"))
        self.assertEqual(p, 5)
        self.assertEqual(sugerir(ws, lc, p), {
            "razao_social": 1, "uf": 3, "bairro": 4, "cidade": 5, "cep": 6, "nome_fantasia": 7, "numero": 8,
            "rua": 9, "complemento": 10, "cnpj": 11, "ie": 12})

    def test_bairro_2_e_complemento_com_o_mesmo_codigo(self):
        topo = [["LFA1", "ADRC", "ADRC", "LFA1", "ADRC", "LFA1"],
                ["STCD1", "ORT02", "STR_SUPPL1", "STREET", "STR_SUPPL1", "PSTLZ"],
                ["Tax Number 1 (CNPJ)", "Bairro/District", "Bairro/District 2", "Rua/Street",
                 "HOUSE_NUM2 (Complemento)", "Código postal/ Postal Code"]]
        dados = [["90890123000057", "Centro", "Empresarial", "R. das Flores", "Sala 3", "15000-000"],
                 ["00360305000023", "Jd. Primavera", None, "Av. Brasil", None, "13010-000"]]
        ws = planilha(topo + dados)
        self.assertEqual(sugerir(ws, 3, 4), {"cnpj": 1, "bairro": 2, "bairro2": 3, "rua": 4,
                                             "complemento": 5, "cep": 6})

    def test_sem_cabecalho_nenhum_acha_pelo_conteudo(self):
        ws = planilha([["Alfa Transportes Ltda", "83190-000", "90890123000057", "PR"],
                       ["Beta Química Fina Ltda", "13212-370", "00360305000023", "SP"]])
        s = sugerir(ws, 1, 1)
        self.assertEqual((s["razao_social"], s["cep"], s["cnpj"], s["uf"]), (1, 2, 3, 4))


class TestFormulas(unittest.TestCase):
    """Modelos com colunas de conferência por fórmula e linhas de fórmulas sem dados."""

    def planilha(self):
        topo = [["CNPJ", "Razão social", "Rua", "Check"]]
        dados = [["90890123000057", "Alfa Transportes Ltda", "AV BRASIL", "=LEN(B2)"],
                 ["00360305000023", "=A3&B3", "RUA DAS FLORES", "=LEN(B3)"]]
        vazias = [[None, None, None, f"=LEN(B{n})"] for n in range(4, 9)]
        return planilha(topo + dados + vazias)

    def test_linhas_so_com_formula_nao_sao_dados_e_formula_nao_e_alterada(self):
        ws = self.planilha()
        tmp = Path(tempfile.mkdtemp())
        ws.parent.save(tmp / "f.xlsx")
        from conferidor.fontes import Consulta
        r = conferir(tmp / "f.xlsx", tmp / "s.xlsx", {"cnpj": 1, "razao_social": 2, "rua": 3},
                     type("F", (), {"buscar": lambda self, c: Consulta(
                         c, "ok", {"razao_social": "ALFA TRANSPORTES LTDA", "rua": "AVENIDA BRASIL"},
                         situacao="ATIVA", fonte="teste", data_consulta="hoje")})(), abreviar=True, limite=35)
        self.assertEqual(r["linhas"], 2)
        from openpyxl import load_workbook
        out = load_workbook(tmp / "s.xlsx")["Sheet"]
        self.assertEqual(out["B3"].value, "=A3&B3")
        self.assertEqual(out["D2"].value, "=LEN(B2)")
        self.assertEqual(out["C2"].value, "Av. Brasil")


if __name__ == "__main__":
    unittest.main()


class TestFuncaoParceiro(unittest.TestCase):
    def test_detecta_parvw_pelo_codigo(self):
        from openpyxl import Workbook
        wb = Workbook(); ws = wb.active
        ws.append(["WYT3", "LFA1", "LFA1"]); ws.append(["PARVW", "NAME1", "STCD1"])
        ws.append(["Função parceiro", "Nome", "CNPJ"])
        ws.append(["NO", "Alfa Ltda", "90890123000057"]); ws.append(["AD", None, None])
        linha = detectar_cabecalho(ws)
        self.assertEqual(sugerir(ws, linha)["funcao_parceiro"], 1)
