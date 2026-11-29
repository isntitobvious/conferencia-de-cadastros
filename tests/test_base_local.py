import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from conferidor.fontes import FonteBaseLocal  # noqa: E402

ESTAB = ('"90234567";"0000";"34";"1";"EXEMPLO COMERCIO";"02";"19931123";"01";"";"";"19900821";"4712100";"";"AVENIDA";"DAS FLORES";'
         '"100";"";"CENTRO";"01001000";"SP";"7107";"11";"13334444";"";"";"";"";"Contato@X.EXAMPLE.COM";"";""\n'
         '"99000111";"0000";"84";"1";"";"08";"19921125";"01";"";"";"19870219";"1531901";"";"RUA";"DAS PALMEIRAS";"10";"";"CENTRO";"90020015";"RS";"8577";"";"";"";"";"";"";"";"";""\n')


def pasta(nome="2026-10"):
    p = Path(tempfile.mkdtemp()) / nome
    p.mkdir()
    from conferidor.fontes import ARQUIVOS_DO_MES
    conteudo = {"Estabelecimentos0.zip": ESTAB, "Empresas0.zip": '"90234567";"EXEMPLO COMERCIO LTDA";"2062";"49";"0";"01";""\n',
                "Municipios.zip": '"7107";"SAO PAULO"\n"8577";"SANTA MARIA"\n'}
    for arq in ARQUIVOS_DO_MES:
        with zipfile.ZipFile(p / arq, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("dados.csv", conteudo.get(arq, "").encode("latin-1"))
    return p


class TestBaseLocal(unittest.TestCase):
    def test_le_so_os_cnpjs_pedidos_e_guarda_o_mes(self):
        p, cache = pasta(), Path(tempfile.mkdtemp())
        f = FonteBaseLocal(p, cache)
        f.preparar(["90234567000034", "99000111000084", "11111111111111"])
        q = f.buscar("90234567000034")
        self.assertEqual((q.status, q.situacao, q.data_consulta), ("ok", "ATIVA", "2026-10"))
        self.assertEqual(q.dados["rua"], "AVENIDA DAS FLORES")
        self.assertEqual((q.dados["cidade"], q.dados["razao_social"], q.dados["telefone"]),
                         ("SAO PAULO", "EXEMPLO COMERCIO LTDA", "1113334444"))
        self.assertEqual(q.dados["email"], "contato@x.example.com")
        self.assertEqual(f.buscar("99000111000084").situacao, "BAIXADA")
        self.assertEqual(f.buscar("11111111111111").status, "nao_encontrado")
        self.assertTrue((cache / "base_local_2026-10.json").exists())
        for z in p.glob("*.zip"):
            z.unlink()
        g = FonteBaseLocal(p, cache)
        g.preparar(["90234567000034"])
        self.assertEqual(g.buscar("90234567000034").status, "ok")

    def test_nao_encontrado_some_quando_chegam_mais_zips(self):
        p, cache = pasta(), Path(tempfile.mkdtemp())
        FonteBaseLocal(p, cache).preparar(["99999999000000"])
        with zipfile.ZipFile(p / "Estabelecimentos1.zip", "w") as z:
            z.writestr("d.csv", ESTAB.split("\n")[0].replace("90234567", "99999999").replace('"34"', '"00"').encode("latin-1") + b"\n")
        f = FonteBaseLocal(p, cache)
        f.preparar(["99999999000000"])
        self.assertEqual(f.buscar("99999999000000").status, "ok")

    def test_pasta_incompleta_diz_o_que_falta(self):
        p = pasta()
        (p / "Municipios.zip").unlink()
        with self.assertRaises(FileNotFoundError) as e:
            FonteBaseLocal(p, tempfile.mkdtemp()).preparar(["90234567000034"])
        self.assertIn("incompleta", str(e.exception))

    def test_download_com_lista_incompleta_da_erro(self):
        import baixar_base
        from unittest import mock
        with mock.patch.object(baixar_base, "meses_disponiveis", return_value=["2026-10"]),                 mock.patch.object(baixar_base, "listar", return_value={"Estabelecimentos0.zip": 10}),                 mock.patch.object(baixar_base, "baixar") as baixar:
            with self.assertRaises(baixar_base.BaixaIncompleta):
                baixar_base.baixar_mes(tempfile.mkdtemp())
        baixar.assert_not_called()

    def test_cep_fora_do_formato_nao_sai(self):
        from unittest import mock
        from conferidor.fontes import CEPBrasilAPI
        with mock.patch("conferidor.fontes.http_get") as get:
            fonte = CEPBrasilAPI(tempfile.mkdtemp())
            for cep in ("013101001", "0131010", "0131O100", "０1310100", "", None):
                self.assertEqual(fonte.buscar(cep), {})
        get.assert_not_called()


class TestMesIncompleto(unittest.TestCase):
    def test_download_interrompido_usa_o_mes_anterior_completo(self):
        from conferidor.config import pasta_do_mes
        from conferidor.fontes import ARQUIVOS_DO_MES
        raiz = Path(tempfile.mkdtemp())
        (raiz / "2026-10").mkdir()
        for n in ARQUIVOS_DO_MES:
            (raiz / "2026-10" / n).write_bytes(b"")
        (raiz / "2026-11").mkdir()
        (raiz / "2026-11" / "Estabelecimentos0.zip").write_bytes(b"")
        (raiz / "2026-11" / "Estabelecimentos1.parte").write_bytes(b"")
        self.assertEqual(pasta_do_mes(raiz).name, "2026-10")
        for n in ARQUIVOS_DO_MES:
            (raiz / "2026-11" / n).write_bytes(b"")
        self.assertEqual(pasta_do_mes(raiz).name, "2026-11")


if __name__ == "__main__":
    unittest.main()
