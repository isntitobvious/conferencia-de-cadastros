"""Todas as combinações de regras (escrita x formatos x limites) sobre a planilha de exemplo e a dos 27 estados."""
import itertools
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "exemplo"))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import gerar_exemplo  # noqa: E402
import test_brasil  # noqa: E402
from conferidor.colunas import detectar  # noqa: E402
from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import CEPArquivo, FonteArquivo  # noqa: E402
from conferidor.planilha import abrir_planilha  # noqa: E402

COMBINACOES = list(itertools.product((False, True), ("numeros", "pontuado"), ("hifen", "numeros"),
                                     ("numeros", "pontuado"), (None, {"bairro": 12, "cidade": 10}), (False, True)))


class TestRegrasCombinadas(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pasta = Path(tempfile.mkdtemp())
        entrada, respostas = gerar_exemplo.gerar(cls.pasta / "exemplo")
        aba, cab, pri, cols = detectar(abrir_planilha(entrada))
        cls.planilhas = {
            "exemplo": (entrada, cols, dict(fonte=FonteArquivo(respostas), fonte_cep=CEPArquivo(respostas / "cep"),
                                            aba=aba, linha_cabecalho=cab, primeira_linha=pri)),
        }
        t = test_brasil.TestBrasil
        t.setUpClass()
        cls.planilhas["brasil"] = (t.entrada, test_brasil.COLS, dict(fonte=test_brasil.Fonte(), fonte_cep=test_brasil.CEP(),
                                                                     fonte_municipios=test_brasil.Municipios()))

    def test_toda_combinacao_e_idempotente(self):
        for nome, (entrada, cols, kw) in self.planilhas.items():
            for abreviar, cnpj, cep, tel, limite, nome in COMBINACOES:
                regras = dict(abreviar=abreviar, limite=limite, formatos={"cnpj": cnpj, "cep": cep, "telefone": tel},
                              atualizar_nome=nome)
                with self.subTest(planilha=nome, **{k: str(v) for k, v in regras.items()}):
                    s1 = self.pasta / "s1.xlsx"
                    r1 = conferir(entrada, s1, cols, **kw, **regras)
                    r2 = conferir(s1, self.pasta / "s2.xlsx", cols, **kw, **regras)
                    self.assertEqual(r2["mudou"], [])
                    self.assertEqual(r1["linhas"], r2["linhas"])
                    motivos1 = sorted((m[0], m[2]) for m in r1["manual"])
                    motivos2 = sorted((m[0], m[2]) for m in r2["manual"])
                    self.assertTrue(set(motivos2) <= set(motivos1), set(motivos2) - set(motivos1))


if __name__ == "__main__":
    unittest.main()
