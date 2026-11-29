"""Planilha inteira com fonte simulada: tudo certo, poucos e muitos defeitos, mal uso."""
import hashlib
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import Workbook, load_workbook  # noqa: E402

from conferidor.conferencia import conferir  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402

CAB = ["CNPJ", "Nome", "Rua", "Número", "Complemento", "Bairro", "Cidade", "UF", "CEP", "Telefone"]
COLS = {"cnpj": 1, "razao_social": 2, "rua": 3, "numero": 4, "complemento": 5, "bairro": 6,
        "cidade": 7, "uf": 8, "cep": 9, "telefone": 10}


def cnpj(n):
    base = [int(d) for d in f"{90200000 + n:08d}0000"]
    for pesos in ([5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2], [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]):
        resto = sum(a * b for a, b in zip(base, pesos)) % 11
        base.append(0 if resto < 2 else 11 - resto)
    return "".join(map(str, base))


EMPRESAS = {
    1: ("ALFA INDUSTRIA E COMERCIO LTDA", "RUA DAS FLORES", "100", "JARDIM AMERICA", "SAO PAULO", "SP", "01310100", "1113334444"),
    2: ("BETA DISTRIBUIDORA DE MEDICAMENTOS SA", "AVENIDA PAULISTA", "2000", "BELA VISTA", "SAO PAULO", "SP", "01310200", "1112223333"),
    3: ("GAMA LOGISTICA LTDA", "RODOVIA ANHANGUERA", "500", "VILA INDUSTRIAL", "CAMPINAS", "SP", "13050000", "1914445555"),
    4: ("DELTA QUIMICA LTDA", "ALAMEDA SANTOS", "45", "CERQUEIRA CESAR", "SAO PAULO", "SP", "01419000", "1115556666"),
    5: ("OMEGA FARMA EIRELI", "RUA DOUTOR RENATO PAES DE BARROS", "10", "ITAIM BIBI", "SAO PAULO", "SP", "04530000", "1116667777"),
}
BAIXADA = 90


class Fonte:
    def __init__(self):
        self.dados = {}
        for n, (nome, rua, num, bairro, cidade, uf, cep, fone) in EMPRESAS.items():
            self.dados[cnpj(n)] = Consulta(cnpj(n), "ok", {
                "razao_social": nome, "nome_fantasia": "", "rua": rua, "numero": num, "bairro": bairro,
                "cidade": cidade, "cep": cep, "uf": uf, "telefone": fone, "email": ""},
                telefones=[fone], situacao="ATIVA", fonte="t", data_consulta="h")
        self.dados[cnpj(BAIXADA)] = Consulta(cnpj(BAIXADA), "ok", {"razao_social": "ZETA LTDA", "rua": "RUA X"},
                                             situacao="BAIXADA", fonte="t", data_consulta="h")
        self.chamadas = 0

    def buscar(self, c):
        self.chamadas += 1
        return self.dados.get(c) or Consulta(c, "nao_encontrado", situacao="", fonte="t", data_consulta="h")


CERTAS = {
    1: ["Alfa Indústria e Comércio Ltda", "R. das Flores", "100", "", "Jd. América", "São Paulo", "SP", "01310-100", "1113334444"],
    2: ["Beta Distribuidora de Medicamentos S.A.", "Av. Paulista", "2000", "", "Bela Vista", "São Paulo", "SP", "01310-200", "1112223333"],
    3: ["Gama Logística Ltda", "Rod. Anhanguera", "500", "", "Vl. Industrial", "Campinas", "SP", "13050-000", "1914445555"],
    4: ["Delta Química Ltda", "Al. Santos", "45", "", "Cerqueira César", "São Paulo", "SP", "01419-000", "1115556666"],
    5: ["Omega Farma Eireli", "R. Dr. Renato Paes de Barros", "10", "", "Itaim Bibi", "São Paulo", "SP", "04530-000", "1116667777"],
}


ACENTOS = {
    "01310100": ("Rua das Flores", "Jardim América", "São Paulo", "SP"),
    "01310200": ("Avenida Paulista", "Bela Vista", "São Paulo", "SP"),
    "13050000": ("Rodovia Anhanguera", "Vila Industrial", "Campinas", "SP"),
    "01419000": ("Alameda Santos", "Cerqueira César", "São Paulo", "SP"),
    "04530000": ("Rua Doutor Renato Paes de Barros", "Itaim Bibi", "São Paulo", "SP"),
}


class CEP:
    def buscar(self, cep):
        a = ACENTOS.get(cep)
        return {"rua": a[0], "bairro": a[1], "cidade": a[2], "uf": a[3], "servico": "t"} if a else {}


class Municipios:
    def nome(self, uf, cidade):
        from conferidor.texto import normalizar
        return {"SAO PAULO": "São Paulo", "CAMPINAS": "Campinas", "SANTOS": "Santos"}.get(normalizar(cidade, "cidade"))


def planilha(linhas, cabecalho=CAB, extra_topo=0):
    wb = Workbook()
    ws = wb.active
    for i in range(extra_topo):
        ws.append([f"Título {i}"])
    ws.append(cabecalho)
    for l in linhas:
        ws.append(l)
    arq = Path(tempfile.mkdtemp()) / "p.xlsx"
    wb.save(arq)
    return arq


def rodar(linhas, cols=COLS, cabecalho=CAB, extra_topo=0, fonte=None, **kw):
    arq = planilha(linhas, cabecalho, extra_topo)
    saida = arq.parent / "s.xlsx"
    hash_antes = hashlib.sha256(arq.read_bytes()).hexdigest()
    kw.setdefault("fonte_cep", CEP())
    kw.setdefault("fonte_municipios", Municipios())
    kw.setdefault("abreviar", True)
    kw.setdefault("limite", 35)
    r = conferir(arq, saida, cols, fonte or Fonte(), linha_cabecalho=1 + extra_topo, **kw)
    assert hashlib.sha256(arq.read_bytes()).hexdigest() == hash_antes, "o original foi alterado"
    return r, load_workbook(saida), saida


def linha(n, **mudar):
    v = [cnpj(n)] + list(CERTAS[n])
    nomes = {"nome": 1, "rua": 2, "numero": 3, "compl": 4, "bairro": 5, "cidade": 6, "uf": 7, "cep": 8, "fone": 9}
    for k, val in mudar.items():
        v[nomes[k]] = val
    return v


def motivos(r):
    return [m[2] for m in r["manual"]]


def sem_acento_confirmado(r):
    """Campos citados no aviso de acentos não confirmados."""
    return [parte.split(":")[0] for m in r["manual"] if m[2] == "Acentos não confirmados" for parte in m[3].split(". ")]


class TestPadraoCorreios(unittest.TestCase):
    """Sem abreviar (o padrão): endereço por extenso, como os Correios escrevem."""

    def test_receita_em_maiusculas_vira_extenso(self):
        vazias = [[cnpj(n), CERTAS[n][0], "", "", "", "", "", "", "", ""] for n in EMPRESAS]
        r, wb, _ = rodar(vazias, abreviar=False, limite=None)
        ws = wb.active
        self.assertEqual([ws.cell(i, 3).value for i in range(2, 7)],
                         ["Rua das Flores", "Avenida Paulista", "Rodovia Anhanguera", "Alameda Santos",
                          "Rua Doutor Renato Paes de Barros"])
        self.assertEqual([ws.cell(i, 6).value for i in range(2, 7)],
                         ["Jardim América", "Bela Vista", "Vila Industrial", "Cerqueira César", "Itaim Bibi"])

    def test_abreviado_vira_extenso_e_extenso_nao_muda(self):
        r, wb, _ = rodar([linha(5), linha(1, rua="Rua das Flores", bairro="Jardim América")], abreviar=False, limite=None)
        self.assertEqual([(m[2], m[4]) for m in r["mudou"]],
                         [("Rua", "Rua Doutor Renato Paes de Barros")])

    def test_sem_limite_nao_avisa_tamanho(self):
        grande = "Jardim " + "Muito Comprido " * 4
        r, _, _ = rodar([linha(1, bairro=grande)], abreviar=False, limite=None)
        self.assertFalse([m for m in motivos(r) if "passa de" in m])


class TestFormatos(unittest.TestCase):
    def test_pontuado(self):
        f = {"cnpj": "pontuado", "cep": "hifen", "telefone": "pontuado"}
        r, wb, _ = rodar([linha(1)], formatos=f)
        ws = wb.active
        c = cnpj(1)
        self.assertEqual(ws.cell(2, 1).value, f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}")
        self.assertEqual(ws.cell(2, 9).value, "01310-100")
        self.assertEqual(ws.cell(2, 10).value, "(11) 1333-4444")

    def test_so_numeros(self):
        r, wb, _ = rodar([linha(1, fone="(11) 1333-4444")], formatos={"cnpj": "numeros", "cep": "numeros"})
        ws = wb.active
        self.assertEqual((ws.cell(2, 1).value, ws.cell(2, 9).value, ws.cell(2, 10).value),
                         (cnpj(1), "01310100", "1113334444"))

    def test_cnpj_pontuado_vira_so_numeros_por_padrao(self):
        c = cnpj(1)
        pontuado = f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"
        r, wb, _ = rodar([[pontuado] + CERTAS[1]])
        self.assertEqual(wb.active.cell(2, 1).value, c)
        self.assertEqual([m[2:5] for m in r["mudou"]], [("CNPJ", pontuado, c)])

    def test_baixado_nao_muda_conteudo_mas_segue_o_formato(self):
        r, wb, _ = rodar([[cnpj(BAIXADA), "Zeta Ltda"] + [""] * 8], formatos={"cnpj": "pontuado"})
        c = cnpj(BAIXADA)
        self.assertEqual(wb.active.cell(2, 1).value, f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}")
        self.assertEqual({m[5] for m in r["mudou"]}, {"Padronização"})


class TestTudoCerto(unittest.TestCase):
    def test_planilha_ja_padronizada_nao_muda_nada(self):
        r, wb, saida = rodar([linha(n) for n in EMPRESAS])
        self.assertEqual(r["mudou"], [])
        self.assertEqual(r["manual"], [])
        self.assertEqual(wb.sheetnames, ["Sheet"])

    def test_rodar_de_novo_na_saida_nao_muda_nada(self):
        _, _, saida = rodar([linha(n, bairro="JARDIM AMERICA", rua="RUA DAS FLORES") for n in (1, 2, 3)])
        r2 = conferir(saida, saida.parent / "s2.xlsx", COLS, Fonte(), fonte_cep=CEP(), fonte_municipios=Municipios(), abreviar=True, limite=35)
        self.assertEqual(r2["mudou"], [])

    def test_saida_so_com_resultado(self):
        _, wb, _ = rodar([linha(1, fone="(11) 1333-4444")])
        ws = wb.worksheets[0]
        self.assertEqual(ws.max_column, len(CAB))
        self.assertEqual(len(wb.sheetnames), 1)
        self.assertEqual(ws.cell(2, 10).value, "1113334444")


class TestPoucosDefeitos(unittest.TestCase):
    def test_so_o_defeituoso_muda(self):
        linhas = [linha(1, fone="(11) 1333 4444"), linha(2, numero="20"), linha(3, cep="13050-001"),
                  linha(4), linha(5, bairro="Itaim")]
        r, wb, _ = rodar(linhas)
        campos = {(m[0], m[2]) for m in r["mudou"]}
        self.assertIn((2, "Telefone"), campos)
        self.assertIn((3, "Número"), campos)
        self.assertIn((4, "CEP"), campos)
        self.assertEqual({m[0] for m in r["mudou"]} & {5}, set())
        self.assertEqual(wb.worksheets[0].cell(3, 4).value, "2000")


class TestMuitosDefeitos(unittest.TestCase):
    def test_tudo_maiusculo_sem_padrao(self):
        errada = [cnpj(1), "ALFA INDUSTRIA E COMERCIO LTDA", "RUA DAS FLORES", "00100", "", "JARDIM AMERICA",
                  "SAO PAULO", "sp", "01310100", "(11) 1333-4444"]
        r, wb, _ = rodar([errada])
        ws = wb.worksheets[0]
        v = [c.value for c in ws[2]]
        self.assertEqual(v[0], cnpj(1))
        self.assertEqual(v[1], errada[1])
        self.assertEqual(v[2], "R. das Flores")
        self.assertEqual(v[3], "100")
        self.assertEqual(v[5], "Jd. América")
        self.assertEqual(v[6], "São Paulo")
        self.assertEqual(v[7], "SP")
        self.assertEqual(v[8], "01310-100")
        self.assertEqual(v[9], "1113334444")

    def test_rua_cidade_e_bairro_errados_vem_da_receita(self):
        r, wb, _ = rodar([linha(1, rua="Rua Errada", bairro="Outro", cidade="Santos")])
        v = [c.value for c in wb.worksheets[0][2]]
        self.assertEqual((v[2], v[5], v[6]), ("R. das Flores", "Jd. América", "São Paulo"))

    def test_cidade_sem_acento_vira_a_oficial(self):
        r, wb, _ = rodar([linha(1, cidade="Sao Paolo")])
        self.assertEqual(wb.worksheets[0].cell(2, 7).value, "São Paulo")


class TestEmail(unittest.TestCase):
    COLS_EMAIL = dict(COLS, email=11)

    def test_email_maiusculo_vira_minusculo_mesmo_sem_email_na_receita(self):
        r, wb, _ = rodar([linha(1) + ["ATENDIMENTO@EXAMPLE.COM"], linha(2) + [" Contato@example.com "], linha(3) + [None]],
                         cols=self.COLS_EMAIL, cabecalho=CAB + ["E-mail"])
        ws = wb.worksheets[0]
        self.assertEqual([ws.cell(i, 11).value for i in (2, 3, 4)], ["atendimento@example.com", "contato@example.com", None])

    def test_email_ja_minusculo_nao_muda(self):
        r, _, _ = rodar([linha(1) + ["a@b.example.com"]], cols=self.COLS_EMAIL, cabecalho=CAB + ["E-mail"])
        self.assertEqual(r["mudou"], [])


class TestComplemento(unittest.TestCase):
    def test_complemento_sai_da_rua_e_vai_para_a_coluna(self):
        r, wb, _ = rodar([linha(2, rua="Av. Paulista Sala 12")])
        ws = wb.worksheets[0]
        self.assertEqual((ws.cell(2, 3).value, ws.cell(2, 5).value), ("Av. Paulista", "Sala 12"))

    def test_complemento_igual_ao_da_coluna_so_sai_da_rua(self):
        r, wb, _ = rodar([linha(2, rua="Av. Paulista Sala 12", compl="Sala 12")])
        ws = wb.worksheets[0]
        self.assertEqual((ws.cell(2, 3).value, ws.cell(2, 5).value), ("Av. Paulista", "Sala 12"))
        self.assertNotIn("Complemento já tinha outro texto", motivos(r))

    def test_complemento_diferente_junta_e_avisa(self):
        r, wb, _ = rodar([linha(2, rua="Av. Paulista Sala 12", compl="Térreo")])
        self.assertEqual(wb.worksheets[0].cell(2, 5).value, "Térreo Sala 12")
        self.assertIn("Complemento já tinha outro texto", motivos(r))

    def test_complemento_com_numero_e_bloco(self):
        r, wb, _ = rodar([linha(2, rua="Av. Paulista, 2000 Bloco 5 Sala 301")])
        ws = wb.worksheets[0]
        self.assertEqual(ws.cell(2, 3).value, "Av. Paulista")
        self.assertEqual(ws.cell(2, 5).value, "Bloco 5 Sala 301")

    def test_sem_coluna_de_complemento_nada_se_perde(self):
        cols = {k: v for k, v in COLS.items() if k != "complemento"}
        r, wb, _ = rodar([linha(2, rua="Av. Paulista Sala 12")], cols=cols)
        self.assertEqual(wb.worksheets[0].cell(2, 3).value, "Av. Paulista Sala 12")
        self.assertIn("Complemento na rua", motivos(r))

    def test_nome_de_rua_com_palavra_de_complemento_nao_e_cortado(self):
        r, wb, _ = rodar([linha(1, rua="R. das Flores")])
        self.assertEqual(wb.worksheets[0].cell(2, 5).value, None)


class TestEnderecoEmBloco(unittest.TestCase):
    CAB2 = CAB + ["Bairro 2"]
    COLS2 = {**COLS, "bairro2": 11}

    def test_endereco_de_outro_lugar_troca_tudo_e_limpa_complemento(self):
        r, wb, _ = rodar([linha(1, rua="Av. Brasil", numero="999", compl="Sala 3")])
        ws = wb.worksheets[0]
        self.assertEqual((ws.cell(2, 3).value, ws.cell(2, 4).value, ws.cell(2, 5).value),
                         ("R. das Flores", "100", None))
        self.assertIn((2, "Complemento"), [(m[0], m[2]) for m in r["mudou"]])

    def test_mesmo_endereco_mantem_complemento(self):
        r, wb, _ = rodar([linha(1, compl="Sala 3")])
        self.assertEqual(wb.worksheets[0].cell(2, 5).value, "Sala 3")
        self.assertEqual(r["mudou"], [])

    def test_numero_de_km_escrito_diferente_e_o_mesmo_lugar(self):
        f = Fonte()
        f.dados[cnpj(3)].dados["numero"] = "KM29,5"
        r, wb, _ = rodar([linha(3, numero="29.5", compl="Mod B4")], fonte=f)
        self.assertEqual(wb.worksheets[0].cell(2, 5).value, "Mod B4")

    def test_bairro_que_continua_no_bairro_2_nao_e_divergencia(self):
        r, wb, _ = rodar([linha(1, bairro="Jd.") + ["América"]], cols=self.COLS2, cabecalho=self.CAB2)
        ws = wb.worksheets[0]
        self.assertEqual((ws.cell(2, 6).value, ws.cell(2, 11).value), ("Jd.", "América"))
        self.assertEqual(r["mudou"], [])

    def test_bairro_trocado_pela_receita_limpa_o_bairro_2(self):
        r, wb, _ = rodar([linha(1, bairro="Alphaville Centro Industrial e") + ["Empresarial"]],
                         cols=self.COLS2, cabecalho=self.CAB2)
        ws = wb.worksheets[0]
        self.assertEqual((ws.cell(2, 6).value, ws.cell(2, 11).value), ("Jd. América", None))

    def test_receita_sem_rua_nao_mistura_bairro_e_cep_dela(self):
        f = Fonte()
        f.dados[cnpj(1)].dados.update(rua="", numero="", bairro="LOTEAMENTO NOVO", cep="01310200")
        r, wb, _ = rodar([linha(1)], fonte=f)
        ws = wb.worksheets[0]
        self.assertEqual((ws.cell(2, 6).value, ws.cell(2, 9).value), ("Jd. América", "01310-100"))
        self.assertEqual(r["mudou"], [])
        self.assertIn("Receita sem rua: endereço da planilha mantido", motivos(r))

    def test_cep_geral_de_cidade_que_a_receita_confirma_nao_avisa(self):
        f = Fonte()
        f.dados[cnpj(3)].dados["cep"] = "13050000"
        r, _, _ = rodar([linha(3)], fonte=f, fonte_cep=type("C", (), {"buscar": lambda s, c: {}})())
        self.assertNotIn("CEP não encontrado na base de CEP", motivos(r))

    def test_rua_generica_da_base_de_cep_nao_desmente_a_rua(self):
        from conferidor.conferencia import rua_generica
        self.assertTrue(all(map(rua_generica, ["Área Rural", "Rua A", "Rua SD 545", "Rua SN 8"])))
        self.assertFalse(any(map(rua_generica, ["Rua das Flores", "Avenida Paulista", "Rua Sete"])))

    def test_rua_que_os_correios_confirmam_nao_e_trocada_pela_da_receita_mais_vaga(self):
        f = Fonte()
        f.dados[cnpj(1)].dados["rua"] = "SETOR SCE/SUL"
        r, wb, _ = rodar([linha(1)], fonte=f)
        self.assertEqual(wb.worksheets[0].cell(2, 3).value, "R. das Flores")
        self.assertNotIn("CEP aponta para outra rua", motivos(r))

    def test_celular_com_ou_sem_o_9_e_o_mesmo_numero(self):
        f = Fonte()
        f.dados[cnpj(1)].telefones = ["1113334444", "1100000001"]
        r, wb, _ = rodar([linha(1, fone="11900000001")], fonte=f)
        self.assertEqual(wb.worksheets[0].cell(2, 10).value, "11900000001")
        self.assertEqual(r["mudou"], [])

    def test_telefone_de_verdade_diferente_a_receita_vence(self):
        r, wb, _ = rodar([linha(1, fone="1110505050")])
        self.assertEqual(wb.worksheets[0].cell(2, 10).value, "1113334444")


class TestNomeXCnpj(unittest.TestCase):
    def test_nome_de_outra_empresa_avisa_e_nao_altera(self):
        r, wb, _ = rodar([linha(1, nome="Flora Cosméticos S.A.")])
        self.assertIn("Nome não bate com o CNPJ", motivos(r))
        self.assertEqual(wb.worksheets[0].cell(2, 2).value, "Flora Cosméticos S.A.")

    def test_abreviacao_e_sufixo_nao_avisam(self):
        for nome in ("ALFA IND. E COM.", "Alfa Indústria", "alfa industria e comercio ltda", "Alfa"):
            r, _, _ = rodar([linha(1, nome=nome)])
            self.assertNotIn("Nome não bate com o CNPJ", motivos(r), nome)

    def test_nome_vazio_nao_avisa(self):
        r, _, _ = rodar([linha(1, nome=None)])
        self.assertNotIn("Nome não bate com o CNPJ", motivos(r))


class TestMalUso(unittest.TestCase):
    def test_sem_coluna_de_cnpj(self):
        arq = planilha([linha(1)])
        with self.assertRaises(ValueError):
            conferir(arq, arq.parent / "s.xlsx", {"rua": 3}, Fonte(), abreviar=True, limite=35)

    def test_saida_igual_a_entrada(self):
        arq = planilha([linha(1)])
        with self.assertRaises(ValueError):
            conferir(arq, arq, COLS, Fonte(), abreviar=True, limite=35)

    def test_so_cabecalho(self):
        r, _, _ = rodar([])
        self.assertEqual((r["linhas"], r["mudou"], r["manual"]), (0, [], []))

    def test_linhas_em_branco_no_meio(self):
        r, _, _ = rodar([linha(1), [None] * 10, [], linha(2)])
        self.assertEqual(r["linhas"], 2)
        self.assertEqual(r["manual"], [])

    def test_titulo_acima_do_cabecalho(self):
        r, _, _ = rodar([linha(1)], extra_topo=3)
        self.assertEqual((r["linhas"], r["manual"]), (1, []))

    def test_cabecalho_repetido_no_meio(self):
        r, _, _ = rodar([linha(1), CAB, linha(2)])
        self.assertEqual([m[2] for m in r["manual"]], ["Linha de cabeçalho repetida"])
        self.assertEqual(r["manual"][0][0], 3)

    def test_cnpj_nao_informado(self):
        r, _, _ = rodar([linha(1, ), ["N/A"] + linha(2)[1:], ["-"] + linha(3)[1:], [None] + linha(4)[1:]])
        ms = {m[0]: m[2] for m in r["manual"]}
        self.assertEqual(ms[3], "CNPJ não informado")
        self.assertEqual(ms[4], "CNPJ não informado")
        self.assertEqual(ms[5], "CNPJ vazio")

    def test_linha_de_total(self):
        r, _, _ = rodar([linha(1), ["Total", "15 fornecedores"] + [None] * 8])
        self.assertEqual([m[2] for m in r["manual"]], ["Linha que não parece cadastro"])

    def test_empresa_chamada_total_sem_cnpj_e_cnpj_vazio(self):
        r, _, _ = rodar([[None, "Total Engenharia Ltda"] + [None] * 8])
        self.assertEqual(motivos(r), ["CNPJ vazio"])

    def test_cnpj_invalido_inexistente_e_baixado(self):
        errado = cnpj(1)[:-1] + ("0" if cnpj(1)[-1] != "0" else "1")
        r, wb, _ = rodar([linha(1, rua="RUA DAS FLORES") and [errado] + linha(1)[1:], [cnpj(77)] + linha(2)[1:],
                          [cnpj(BAIXADA)] + linha(3)[1:]])
        ms = {m[0]: m[2] for m in r["manual"]}
        self.assertEqual(ms[2], "CNPJ inválido")
        self.assertEqual(ms[3], "CNPJ não existe na Receita")
        self.assertEqual(ms[4], "CNPJ baixado")
        self.assertEqual([m for m in r["mudou"] if m[0] in (2, 3, 4)], [])

    def test_cnpj_como_numero_perde_zero_a_esquerda(self):
        c = cnpj(1)
        r, wb, _ = rodar([[int(c)] + linha(1)[1:]])
        self.assertEqual(wb.worksheets[0].cell(2, 1).value, c)

    def test_cnpj_em_notacao_cientifica_vai_para_a_mao(self):
        r, _, _ = rodar([[1.23456789012345e+13] + linha(1)[1:]])
        self.assertTrue(any("CNPJ" in m for m in motivos(r)))

    def test_cnpj_com_espacos_quebra_de_linha_e_nbsp(self):
        c = cnpj(1)
        r, wb, _ = rodar([[f" {c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}\n"] + linha(1)[1:],
                          [c[:8] + " " + c[8:]] + linha(1)[1:]])
        self.assertEqual(r["manual"][0][2], "CNPJ repetido na planilha")
        self.assertEqual(len([m for m in r["manual"] if "inválido" in m[2]]), 0)

    def test_cnpj_repetido_um_aviso_so(self):
        r, _, _ = rodar([linha(1), linha(2), linha(1)])
        rep = [m for m in r["manual"] if m[2] == "CNPJ repetido na planilha"]
        self.assertEqual(len(rep), 1)
        self.assertIn("Linhas 2, 4", rep[0][3])

    def test_tipos_estranhos_nas_celulas_nao_quebram(self):
        estranho = [cnpj(1), True, date(2024, 1, 2), 12.5, 0, "😀 rua", "x" * 500, 3, None, "abc"]
        r, wb, _ = rodar([estranho])
        self.assertEqual(r["linhas"], 1)

    def test_formula_nao_e_alterada(self):
        ws_linha = linha(1)
        ws_linha[2] = '=CONCATENATE("RUA ","DAS FLORES")'
        r, wb, _ = rodar([ws_linha])
        self.assertEqual(wb.worksheets[0].cell(2, 3).value, '=CONCATENATE("RUA ","DAS FLORES")')

    def test_celula_mesclada_e_coluna_extra_preservadas(self):
        arq = planilha([linha(1) + ["obs minha"], linha(2) + ["outra"]], cabecalho=CAB + ["Obs"])
        wb = load_workbook(arq)
        wb.worksheets[0].merge_cells("K2:K3")
        wb.save(arq)
        conferir(arq, arq.parent / "s.xlsx", COLS, Fonte(), abreviar=True, limite=35)
        out = load_workbook(arq.parent / "s.xlsx").worksheets[0]
        self.assertEqual(out["K2"].value, "obs minha")
        self.assertEqual(out.cell(1, 11).value, "Obs")
        self.assertIn("K2:K3", [str(m) for m in out.merged_cells.ranges])

    def test_cabecalho_com_nomes_diferentes_por_nome_de_coluna(self):
        cab = ["C.N.P.J.", "Razão Social", "Logradouro", "Nº", "Compl.", "Bairro", "Município", "Estado", "Cep", "Fone"]
        cols = {"cnpj": "C.N.P.J.", "rua": "Logradouro", "bairro": "Bairro", "cidade": "Município"}
        r, wb, _ = rodar([linha(1, rua="RUA DAS FLORES", bairro="JARDIM AMERICA")], cols=cols, cabecalho=cab)
        self.assertEqual(wb.worksheets[0].cell(2, 3).value, "R. das Flores")

    def test_colunas_trocadas_nao_destroem(self):
        cols = dict(COLS, rua=6, bairro=3)
        r, wb, _ = rodar([linha(1)], cols=cols)
        v = [c.value for c in wb.worksheets[0][2]]
        self.assertEqual((v[2], v[5]), ("Jd. América", "R. das Flores"))
        self.assertEqual(r["linhas"], 1)

    def test_muitas_linhas_iguais_consultam_uma_vez(self):
        f = Fonte()
        rodar([linha(1)] * 30, fonte=f)
        self.assertEqual(f.chamadas, 1)

    def test_volume(self):
        r, _, _ = rodar([linha(n) for n in EMPRESAS] * 100)
        self.assertEqual(r["linhas"], 500)
        self.assertEqual(r["mudou"], [])


class TestLimite35(unittest.TestCase):
    def test_bairro_repetido_acima_de_35_vira_um_aviso(self):
        longo = "Alphaville Centro Industrial e Empresarial/Alphaville."
        f = Fonte()
        f.dados[cnpj(1)].dados["bairro"] = longo
        r, wb, _ = rodar([linha(1, bairro=longo)] * 1 + [linha(1, bairro=longo)], fonte=f)
        avisos = [m for m in r["manual"] if m[2] == "Bairro passa de 35 caracteres"]
        self.assertEqual(len(avisos), 1)
        self.assertEqual(wb.worksheets[0].cell(2, 6).value, longo)


class TestBrasilia(unittest.TestCase):
    def test_receita_so_com_o_setor_usa_a_rua_da_base_de_cep(self):
        f = Fonte()
        f.dados[cnpj(1)].dados.update(rua="SETOR SBS", cep="70070010", cidade="BRASILIA", uf="DF", bairro="ASA SUL")
        base = type("C", (), {"buscar": lambda self, cep: {"rua": "SBS Quadra 4 Bloco A Lotes 3/4", "bairro": "Asa Sul",
                                                           "cidade": "Brasília", "uf": "DF", "servico": "t"}})()
        r, wb, _ = rodar([linha(1, rua="Rua Errada", cidade="Brasília", uf="DF", cep="70070-010", bairro="Asa Sul")],
                         fonte=f, fonte_cep=base)
        self.assertEqual(wb.worksheets[0].cell(2, 3).value, "SBS Quadra 4 Bloco A Lotes 3/4")
        self.assertNotIn("Rua", sem_acento_confirmado(r))


class TestNomeParecido(unittest.TestCase):
    def test_casos(self):
        from conferidor.conferencia import nome_parecido
        certos = [("Petrolar", "PETROLEO NACIONAL S A PETROLAR", ""), ("Sanevale", "COMPANHIA DE SANEAMENTO BASICO DO VALE SANEVALE", ""),
                  ("Granja Boa", "GBA S.A.", "GRANJA BOA"), ("Cia Siderurgica do Vale", "COMPANHIA SIDERURGICA DO VALE", ""),
                  ("Lojas Alfa S/A", "LOJAS ALFA S.A. - EM RECUPERACAO JUDICIAL", ""), ("08123456 Fulano de Tal", "FULANO DE TAL 12345678900", "")]
        for plan, razao, fantasia in certos:
            self.assertTrue(nome_parecido(plan, razao, fantasia), plan)
        errados = [("Loja Beta", "MINERADORA GAMA S.A.", ""), ("Banco Quorvel", "BANCO TALVIRA S.A.", ""), ("Flora", "BEBIDAS DELTA S.A.", "")]
        for plan, razao, fantasia in errados:
            self.assertFalse(nome_parecido(plan, razao, fantasia), plan)


class TestCaixaMistaSemAcento(unittest.TestCase):
    def test_acento_e_preposicao_de_quem_digitou_sem_acento(self):
        casos = [("Rua Voluntarios Da Franca", "Rua Voluntários da Franca", "R. Voluntários da Franca"),
                 ("Av. Republica Do Chile", "Avenida República do Chile", "Av. República do Chile")]
        for digitado, base, esperado in casos:
            from conferidor.padronizacao import padronizar_rua
            self.assertEqual(padronizar_rua(digitado, base, abreviar=True)[0], esperado)

    def test_bairro_e_cidade_com_acento_da_base(self):
        from conferidor.padronizacao import padronizar_bairro, padronizar_cidade
        self.assertEqual(padronizar_bairro("Vila Butanta", "Vila Butantã", abreviar=True)[0], "Vl. Butantã")
        self.assertEqual(padronizar_cidade("Sao Paulo", ["São Paulo"])[0], "São Paulo")

    def test_acento_a_mais_que_a_base_nao_tem_vence_a_base(self):
        from conferidor.padronizacao import padronizar_rua, padronizar_cidade
        self.assertEqual(padronizar_rua("Rua Voluntários da França", "Rua Voluntários da Franca", abreviar=True)[0], "R. Voluntários da Franca")
        self.assertEqual(padronizar_cidade("Franca", ["Franca"])[0], "Franca")

    def test_quem_ja_acentuou_nao_e_desfeito(self):
        from conferidor.padronizacao import padronizar_rua
        self.assertEqual(padronizar_rua("Rua José Bonifácio", "Rua Jose Bonifacio", abreviar=True)[0], "R. José Bonifácio")

    def test_sigla_em_caixa_mista_vira_maiuscula(self):
        from conferidor.padronizacao import padronizar_rua
        self.assertEqual(padronizar_rua("Quadra Saun Quadra 5", abreviar=True)[0], "Quadra SAUN Quadra 5")


class TestBrasiliaIgualNosDoisLados(unittest.TestCase):
    def test_bloco_fica_na_rua_com_ou_sem_base_de_cep(self):
        for rua in ("SAUN Quadra 5 Bloco B Torre I, II e III", "SBN Quadra 1 Bloco A"):
            f = Fonte()
            f.dados[cnpj(1)].dados["rua"] = rua.upper()
            r, wb, _ = rodar([linha(1, rua=rua)], fonte=f)
            self.assertEqual(wb.worksheets[0].cell(2, 3).value, rua)
            self.assertIsNone(wb.worksheets[0].cell(2, 5).value)


class TestBairroCortadoEFoneInvalido(unittest.TestCase):
    def test_bairro_cortado_pela_receita_usa_o_da_base(self):
        f = Fonte()
        f.dados[cnpj(1)].dados["bairro"] = "ALPHAVILLE CENTRO INDUSTRIAL E EMPRESARIAL/ALPHAV"
        base = type("C", (), {"buscar": lambda self, cep: {"rua": "Rua das Flores", "bairro": "Alphaville Centro Industrial e Empresarial/Alphaville.",
                                                           "cidade": "São Paulo", "uf": "SP", "servico": "t"}})()
        r, wb, _ = rodar([linha(1, bairro="X")], fonte=f, fonte_cep=base)
        self.assertEqual(wb.worksheets[0].cell(2, 6).value, "Alphaville Centro Industrial e Empresarial/Alphaville")
        self.assertIn("Bairro passa de 35 caracteres", motivos(r))
        self.assertNotIn("Bairro", sem_acento_confirmado(r))

    def test_telefone_da_planilha_com_ddd_inexistente_avisa(self):
        f = Fonte()
        f.dados[cnpj(1)].dados["telefone"] = ""
        f.dados[cnpj(1)].telefones = []
        r, wb, _ = rodar([linha(1, fone="(00) 1000-0104")], fonte=f)
        self.assertIn("Telefone com DDD inexistente", motivos(r))
        self.assertEqual(wb.worksheets[0].cell(2, 10).value, "0010000104")


class TestBrasiliaBaseVence(unittest.TestCase):
    def test_rua_errada_recebe_a_da_base_quando_a_receita_e_do_mesmo_setor(self):
        f = Fonte()
        f.dados[cnpj(1)].dados.update(rua="QUADRA SAUN QUADRA 5 BLOCO B TORRE I, II, III", cep="70040912", cidade="BRASILIA", uf="DF", bairro="ASA NORTE")
        base = type("C", (), {"buscar": lambda self, cep: {"rua": "SAUN Quadra 5 Lote B Torres I, II e III", "bairro": "Asa Norte",
                                                           "cidade": "Brasília", "uf": "DF", "servico": "t"}})()
        r, wb, _ = rodar([linha(1, rua="Setor Bancário Sul Quadra 4", cidade="Brasília", uf="DF", cep="70040-912", bairro="Asa Norte")],
                         fonte=f, fonte_cep=base)
        self.assertEqual(wb.worksheets[0].cell(2, 3).value, "SAUN Quadra 5 Lote B Torres I, II e III")


if __name__ == "__main__":
    unittest.main()


class TestSiglaQnaESnro(unittest.TestCase):
    def test_qna_maiuscula_e_snro_vira_sn(self):
        from conferidor.padronizacao import titulo, formatar_numero
        self.assertEqual(titulo("QUADRA QNA 47"), "Quadra QNA 47")
        self.assertEqual(formatar_numero("SNRO"), "S/N")


class TestTituloSeparadores(unittest.TestCase):
    def test_parenteses_barra_e_zero(self):
        from conferidor.padronizacao import titulo, formatar_numero
        self.assertEqual(titulo("NOVE (COHAB II)"), "Nove (Cohab II)")
        self.assertEqual(titulo("ZONA RURAL/SERRAGEM"), "Zona Rural/Serragem")
        self.assertEqual(formatar_numero("00"), "S/N")


class TestPalavrasSemAcento(unittest.TestCase):
    def test_palavra_comum_sem_acento_nao_pede_conferencia(self):
        from conferidor.padronizacao import _sem_acento_possivel
        self.assertTrue(_sem_acento_possivel("CENTRO"))
        self.assertTrue(_sem_acento_possivel("ZONA RURAL"))
        self.assertFalse(_sem_acento_possivel("REBOUCAS"))
        self.assertFalse(_sem_acento_possivel("SITIO SAO PEDRO"))
