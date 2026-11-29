"""Origem "Só padronizar": só a escrita muda, nada vai para a internet."""
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import load_workbook  # noqa: E402

import app  # noqa: E402
from conferidor import config  # noqa: E402
from conferidor.colunas import detectar  # noqa: E402
from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402
from conferidor.planilha import abrir_planilha  # noqa: E402

EXEMPLO = RAIZ / "exemplo" / "planilha_exemplo.xlsx"


def rodar(entrada, saida, fonte):
    aba, cab, primeira, colunas = detectar(abrir_planilha(entrada))
    return conferir(entrada, saida, colunas, fonte, aba=aba, linha_cabecalho=cab, primeira_linha=primeira,
                    fonte_municipios=config.MunicipiosIBGE())


def valores(arq):
    return [[c.value for c in linha] for linha in load_workbook(arq).active.iter_rows()]


class TestSoPadronizar(unittest.TestCase):
    def setUp(self):
        self.pasta = Path(tempfile.mkdtemp())

    def test_nada_vai_para_a_internet(self):
        cfg = config.carregar(self.pasta / "config.json")
        cfg["fonte"] = "nenhuma"
        fontes = config.montar_fontes(cfg)
        self.assertIsNone(fontes.cnpj)
        self.assertIsNone(fontes.cep)
        with mock.patch("conferidor.fontes.http_get", side_effect=AssertionError("internet")), \
                mock.patch("urllib.request.urlopen", side_effect=AssertionError("internet")):
            r = conferir(EXEMPLO, self.pasta / "s.xlsx", detectar(abrir_planilha(EXEMPLO))[3], fontes.cnpj,
                         fonte_municipios=fontes.municipios)
        self.assertEqual(r["fonte"], "Só padronizar")
        self.assertEqual(r["aviso"], "")
        self.assertTrue(r["mudou"])
        self.assertEqual({m[5] for m in r["mudou"]}, {"Padronização"})
        motivos = {m[2] for m in r["manual"]}
        self.assertIn("CNPJ inválido", motivos)
        self.assertFalse(motivos & {"CNPJ baixado", "CNPJ não existe na Receita", "Erro ao consultar a Receita"})

    def test_igual_a_padronizacao_sem_dados_da_fonte_e_idempotente(self):
        class SemDados:
            nome = "sem dados"

            def buscar(self, c):
                return Consulta(c, "nao_encontrado", fonte=self.nome)

        rodar(EXEMPLO, self.pasta / "a.xlsx", None)
        rodar(EXEMPLO, self.pasta / "b.xlsx", SemDados())
        self.assertEqual(valores(self.pasta / "a.xlsx"), valores(self.pasta / "b.xlsx"))
        shutil.copy(self.pasta / "a.xlsx", self.pasta / "a2.xlsx")
        self.assertEqual(rodar(self.pasta / "a2.xlsx", self.pasta / "c.xlsx", None)["mudou"], [])

    def test_limite_de_letras_avisa_sem_fonte(self):
        aba, cab, primeira, colunas = detectar(abrir_planilha(EXEMPLO))
        r = conferir(EXEMPLO, self.pasta / "l.xlsx", colunas, None, aba=aba, linha_cabecalho=cab, primeira_linha=primeira,
                     limite={"bairro": 5, "cidade": 5})
        self.assertTrue(any("passa de 5" in m[2] for m in r["manual"]))

    def test_planilha_de_referencia_dentro_da_pasta_dos_ajustes(self):
        arq = self.pasta / "config.json"
        shutil.copy(EXEMPLO, self.pasta / "ref.xlsx")
        cfg = config.carregar(arq)
        sessao = app.Sessao(config.montar_fontes(cfg), cfg, arq, self.pasta / "h")
        sessao.salvar_ajustes({"fonte": "planilha", "planilha_referencia": str(self.pasta / "ref.xlsx")})
        self.assertEqual(config.carregar(arq)["planilha_referencia"], (self.pasta / "ref.xlsx").resolve())

    def test_opcao_da_tela_fica_gravada(self):
        arq = self.pasta / "config.json"
        cfg = config.carregar(arq)
        sessao = app.Sessao(config.montar_fontes(cfg), cfg, arq, self.pasta / "h")
        sessao.salvar_ajustes({"fonte": "nenhuma"})
        self.assertEqual(json.loads(config.local(arq).read_text(encoding="utf-8"))["fonte"], "nenhuma")
        a = sessao.ajustes()
        self.assertEqual((a["origem"], a["nome_fonte"]), ("Só padronizar", "Só padronizar"))
        sessao.salvar_ajustes({"atualizar_nome": True})
        self.assertIn("nome mantido", sessao.ajustes()["regras"])


if __name__ == "__main__":
    unittest.main()
