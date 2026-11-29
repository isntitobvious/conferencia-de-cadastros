"""Arquivos de entrada pouco comuns, empresas do exterior, ruas escritas de jeitos diferentes e onde ficam os ajustes."""
import json
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "exemplo"))

from openpyxl import Workbook, load_workbook  # noqa: E402

import gerar_exemplo  # noqa: E402
from conferidor import config  # noqa: E402
from conferidor.colunas import detectar  # noqa: E402
from conferidor.conferencia import conferir, contar_linhas  # noqa: E402
from conferidor.endereco import rua_parecida  # noqa: E402
from conferidor.fontes import CEPArquivo, Consulta, FonteArquivo  # noqa: E402
from conferidor.planilha import abrir_planilha  # noqa: E402


class TestEntrada(unittest.TestCase):
    def test_csv_de_uma_coluna(self):
        arq = Path(tempfile.mkdtemp()) / "lista.csv"
        arq.write_text("CNPJ\n90234567000034\n90890123000057\n", encoding="utf-8")
        ws = abrir_planilha(arq).active
        self.assertEqual([ws.cell(r, 1).value for r in (1, 2, 3)], ["CNPJ", "90234567000034", "90890123000057"])

    def test_contagem_do_envio_igual_a_do_resultado(self):
        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Logradouro"])
        wb.active.append(["90234567000034", "Rua A"])
        wb.active.append(["CNPJ", "Logradouro"])
        wb.active.append(["Total", ""])
        wb.save(p / "e.xlsx")
        aba, cab, pri, cols = detectar(abrir_planilha(p / "e.xlsx"))
        self.assertEqual(contar_linhas(abrir_planilha(p / "e.xlsx")[aba], cols, cab, pri), (1, 2))

    def test_planilha_corrigida_sem_cores_nem_comentarios(self):
        pasta = Path(tempfile.mkdtemp())
        entrada, respostas = gerar_exemplo.gerar(pasta)
        aba, cab, pri, cols = detectar(abrir_planilha(entrada))
        conferir(entrada, pasta / "s.xlsx", cols, FonteArquivo(respostas), fonte_cep=CEPArquivo(respostas / "cep"),
                 aba=aba, linha_cabecalho=cab, primeira_linha=pri)
        ws = load_workbook(pasta / "s.xlsx").active
        for linha in ws.iter_rows():
            for c in linha:
                self.assertIsNone(c.comment)
                self.assertIn(c.fill.fgColor.rgb, ("00000000", None))

    def test_cabecalhos_em_ingles_e_codigos_de_sistema(self):
        esperado = ["cnpj", "razao_social", "rua", "numero", "bairro", "cidade", "uf", "cep", "telefone", "email"]
        for cab in (["Tax ID", "Company Name", "Street", "Street Number", "District", "City", "State", "ZIP Code",
                     "Phone", "Email"],
                    ["STCD1", "NAME1", "STREET", "HOUSE_NUM1", "CITY2", "CITY1", "REGION", "POST_CODE1", "TEL_NUMBER",
                     "SMTP_ADDR"]):
            wb = Workbook()
            wb.active.append(cab)
            wb.active.append(["90234567000034", "Padaria Sao Joao Ltda", "Rua das Flores", "100", "Centro",
                              "Sao Paulo", "SP", "01001-000", "1113334444", "a@b.example.com"])
            arq = Path(tempfile.mkdtemp()) / "e.xlsx"
            wb.save(arq)
            colunas = detectar(abrir_planilha(arq))[3]
            with self.subTest(cabecalho=cab[0]):
                self.assertEqual({c: colunas.get(c) for c in esperado}, {c: i + 1 for i, c in enumerate(esperado)})


class TestExteriorERuas(unittest.TestCase):
    def test_empresa_do_exterior(self):
        class Fonte:
            nome = "teste"

            def buscar(self, c):
                return Consulta(c, "ok", situacao="ATIVA", fonte="t",
                                dados={"rua": "  5TH AVENUE ", "cidade": "NEW YORK", "uf": "EX", "cep": "10001"})

        p = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Logradouro", "Cidade", "UF", "CEP"])
        wb.active.append(["90234567000034", "", "", "ex", ""])
        wb.save(p / "e.xlsx")
        r = conferir(p / "e.xlsx", p / "s.xlsx", {"cnpj": 1, "rua": 2, "cidade": 3, "uf": 4, "cep": 5}, Fonte())
        depois = {m[2]: m[4] for m in r["mudou"]}
        self.assertEqual((depois["Rua"], depois["Cidade"], depois["UF"], depois["CEP"]),
                         ("5TH AVENUE", "NEW YORK", "EX", "10001"))
        self.assertEqual(r["manual"], [])

    def test_numero_por_extenso_e_zero_na_frente(self):
        self.assertTrue(rua_parecida("Rua Treze", "Rua 13"))
        self.assertTrue(rua_parecida("Rua 7 de Setembro", "Rua Sete de Setembro"))
        self.assertTrue(rua_parecida("CSB 07", "CSB 7"))
        self.assertFalse(rua_parecida("Rua 13", "Rua 14"))


class TestAjustesLocais(unittest.TestCase):
    def test_escolhas_ficam_no_config_local(self):
        pasta = Path(tempfile.mkdtemp())
        padrao = pasta / "config.json"
        padrao.write_text('{"fonte": "api"}', encoding="utf-8")
        config.salvar({"abreviar": True}, padrao)
        self.assertEqual(json.loads(padrao.read_text(encoding="utf-8")), {"fonte": "api"})
        self.assertTrue(config.carregar(padrao)["abreviar"])
        (pasta / "config.local.json").write_text("{quebrado", encoding="utf-8")
        with self.assertRaises(ValueError) as c:
            config.carregar(padrao)
        self.assertIn("config.local.json", str(c.exception))


if __name__ == "__main__":
    unittest.main()
