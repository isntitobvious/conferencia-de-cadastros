import hashlib
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(RAIZ / "exemplo"))

from openpyxl import load_workbook  # noqa: E402

import gerar_exemplo  # noqa: E402
from apoio import conferir_com_relatorio  # noqa: E402
from conferidor.conferencia import conferir  # noqa: E402
from conferidor.documentos import cnpj_valido, limpar_cnpj  # noqa: E402
from conferidor.endereco import rua_parecida  # noqa: E402
from conferidor.planilha import abrir_planilha  # noqa: E402
from conferidor.texto import normalizar  # noqa: E402
from conferidor.fontes import CEPArquivo, CEPBrasilAPI, FonteArquivo, FonteBrasilAPI  # noqa: E402

COLUNAS = {"cnpj": "CNPJ", "razao_social": "Razão Social", "nome_fantasia": "Nome Fantasia", "rua": "Rua",
           "numero": "Número", "bairro": "Bairro", "cidade": "Cidade", "cep": "CEP", "uf": "UF",
           "telefone": "Telefone", "email": "E-mail"}
C = gerar_exemplo.C


class TestRegras(unittest.TestCase):
    def test_normalizar(self):
        self.assertEqual(normalizar("  Padaria  São João "), "PADARIA SAO JOAO")
        self.assertEqual(normalizar("01001-000", "cep"), "01001000")
        self.assertEqual(normalizar("Alfa S.A.", "razao_social"), normalizar("ALFA S A", "razao_social"))
        self.assertEqual(normalizar("Rua Dr. Renato", "rua"), "RUA DR RENATO")
        self.assertEqual(normalizar("S/N", "numero"), normalizar("sn", "numero"))
        self.assertEqual(normalizar("00186", "numero"), normalizar("186", "numero"))
        self.assertNotEqual(normalizar("a.b@x.example.com", "email"), normalizar("ab@x.example.com", "email"))

    def test_cnpj(self):
        self.assertTrue(cnpj_valido("90234567000034"))
        self.assertFalse(cnpj_valido("11111111111111"))
        self.assertFalse(cnpj_valido("90234567000182"))
        self.assertEqual(limpar_cnpj(12345670001.0), "00012345670001")
        self.assertEqual(limpar_cnpj("90.234.567/0000-34"), "90234567000034")


class TestRua(unittest.TestCase):
    def test_rua_parecida(self):
        self.assertTrue(rua_parecida("RUA DR RENATO PAES DE BARROS", "Rua Doutor Renato Paes de Barros"))
        self.assertTrue(rua_parecida("AVENIDA VER JOSE DINIZ", "Avenida Vereador José Diniz 3465"))
        self.assertTrue(rua_parecida("QUADRA SAUN QUADRA 5 BLOCO B TORRE I, II, III",
                                     "SAUN Quadra 5 Lote B Torres I, II e III"))
        self.assertTrue(rua_parecida("SETOR SBS", "SBS Quadra 4 Bloco A Lotes 3/4"))
        self.assertFalse(rua_parecida("AVENIDA BRASIL", "Rua Augusta"))
        self.assertFalse(rua_parecida("RUA DAS FLORES", "Praça da Sé"))


class TestCSV(unittest.TestCase):
    def test_csv_ponto_e_virgula_cp1252(self):
        arq = Path(tempfile.mkdtemp()) / "lista.csv"
        arq.write_bytes("CNPJ;Razão Social\n00012345670001;Indústria Alfa\n".encode("cp1252"))
        ws = abrir_planilha(arq).worksheets[0]
        self.assertEqual([c.value for c in ws[2]], ["00012345670001", "Indústria Alfa"])


class TestConferencia(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        cls.entrada, respostas = gerar_exemplo.gerar(cls.tmp)
        cls.hash_antes = hashlib.sha256(cls.entrada.read_bytes()).hexdigest()
        cls.saida = cls.tmp / "saida.xlsx"
        cls.resumo = conferir_com_relatorio(cls.entrada, cls.saida, COLUNAS, FonteArquivo(respostas),
                              fonte_cep=CEPArquivo(respostas / "cep"), abreviar=True, limite=35)
        wb = load_workbook(cls.saida)
        cls.dados = wb["Cadastros"]
        cls.mudou = [tuple(r) for r in wb["o que mudou"].iter_rows(min_row=2, values_only=True)]
        cls.manual = [tuple(r) for r in wb["conferir na mão"].iter_rows(min_row=2, values_only=True)]

    def mudancas(self, linha):
        return {m[2]: (m[3], m[4]) for m in self.mudou if m[0] == linha}

    def motivos(self, linha):
        return [m[2] for m in self.manual if m[0] == linha]

    def test_original_intacto(self):
        self.assertEqual(hashlib.sha256(self.entrada.read_bytes()).hexdigest(), self.hash_antes)

    def test_nao_aceita_sobrescrever_original(self):
        with self.assertRaises(ValueError):
            conferir(self.entrada, self.entrada, COLUNAS, FonteArquivo(self.tmp / "respostas"), abreviar=True, limite=35)

    def test_caixa_acento_e_formato_do_cep_nao_contam(self):
        self.assertEqual(self.mudancas(2), {"Rua": ("Rua das Flores", "R. das Flores"),
                                          "Telefone": ("(11) 1000-0101", "1110000101")})

    def test_rua_e_bairro_mudam(self):
        m = self.mudancas(3)
        self.assertEqual(m["Rua"], ("R. Brasil", "Av. Brasil"))
        self.assertEqual(m["Bairro"], ("Jd América", "Jd. América"))
        self.assertNotIn("E-mail", m)

    def test_mesmo_endereco_com_cep_da_receita_de_outra_rua_mantem_o_da_planilha(self):
        self.assertNotIn("CEP", self.mudancas(3))
        aviso = [m for m in self.manual if m[0] == 3 and m[2].startswith("CEP")]
        self.assertEqual([a[2] for a in aviso], ["CEP diverge da Receita (planilha mantida)"])
        self.assertIn("Planilha: 01430-002 (Avenida Brasil). Receita: 01430-001 (Rua Augusta)", aviso[0][3])

    def test_cep_cidade_errada_e_inexistente(self):
        self.assertIn("CEP aponta para outra cidade", self.motivos(11))
        self.assertIn("CEP não encontrado na base de CEP", self.motivos(6))

    def test_cep_que_bate_nao_avisa(self):
        for linha in (2, 4, 5):
            self.assertFalse([m for m in self.motivos(linha) if "CEP" in m], linha)

    def test_fantasia_nunca_e_preenchida_nem_trocada(self):
        from conferidor.fontes import Consulta
        from conferidor.conferencia import comparar
        q = Consulta("1", "ok", {"nome_fantasia": "BETA CENTER E TRANSPORTES"})
        self.assertIsNone(comparar("nome_fantasia", "Beta Center", q))
        self.assertIsNone(comparar("nome_fantasia", "", q))

    def test_nome_de_mei_com_pontos_e_igual(self):
        self.assertEqual(normalizar("12.345.678 JOSE DA SILVA", "razao_social"),
                         normalizar("12345678 José Da Silva", "razao_social"))

    def test_espaco_sobrando_nao_e_mudanca(self):
        import tempfile
        from openpyxl import Workbook
        from conferidor.fontes import Consulta
        wb = Workbook(); ws = wb.active
        ws.append(["CNPJ", "Rua"]); ws.append(["90890123000057", "Av. República do Chile "])
        arq = Path(tempfile.mkdtemp()) / "e.xlsx"; wb.save(arq)
        fonte = type("F", (), {"buscar": lambda self, c: Consulta(c, "ok", {"rua": "AVENIDA REPUBLICA DO CHILE"},
                                                                    situacao="ATIVA", fonte="t", data_consulta="h")})()
        r = conferir(arq, arq.parent / "s.xlsx", {"cnpj": 1, "rua": 2}, fonte, abreviar=True, limite=35)
        self.assertEqual(r["mudancas"], 0)
        self.assertEqual(load_workbook(arq.parent / "s.xlsx").worksheets[0]["B2"].value, "Av. República do Chile")

    def test_fantasia_vazia_na_fonte_mantem(self):
        self.assertNotIn("Nome fantasia", self.mudancas(4))
        self.assertEqual(self.dados["E4"].value, "Alim Norte")

    def test_telefone_igual_ao_segundo_mantem(self):
        self.assertEqual(self.mudancas(5)["Telefone"], ("(41) 1000-0405", "4110000405"))

    def test_telefone_e_email_trocam(self):
        m = self.mudancas(6)
        self.assertEqual(m["Telefone"][1], "5110000505")
        self.assertEqual(m["E-mail"][1], "fiscal@oficsul.example.com")

    def test_baixada_e_inapta_so_avisam(self):
        self.assertEqual(self.mudancas(7), {})
        self.assertEqual(self.mudancas(8), {})
        self.assertEqual(self.motivos(7), ["CNPJ baixado"])
        self.assertEqual(self.motivos(8), ["CNPJ inapto"])

    def test_nao_encontrado_e_invalido(self):
        self.assertEqual(self.motivos(9), ["CNPJ não existe na Receita"])
        self.assertIn("inválido", self.motivos(10)[0])

    def test_cnpj_numerico_sem_zero(self):
        self.assertNotIn("Nome da empresa", self.mudancas(11))

    def test_repetido_avisa_uma_vez_com_as_linhas(self):
        avisos = [(r, m) for r in range(2, 30) for m in self.motivos(r) if "repetido" in m]
        self.assertEqual(len(avisos), 1)

    def test_aba_corrigida_sem_colunas_extras(self):
        self.assertEqual(self.dados.max_column, load_workbook(self.entrada)["Cadastros"].max_column)


def Resp(status, corpo=None):
    """Resposta HTTP simulada, no formato de fontes.http_get: (código, corpo em bytes)."""
    return status, json.dumps(corpo or {}).encode()


class TestCEP(unittest.TestCase):
    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_viacep_assume_quando_brasilapi_limita(self, get, _sleep):
        viacep = {"cep": "01001-000", "logradouro": "Praça da Sé", "bairro": "Sé",
                  "localidade": "São Paulo", "uf": "SP"}
        get.side_effect = [Resp(429), Resp(200, viacep)]
        f = CEPBrasilAPI(tempfile.mkdtemp(), intervalo=0)
        self.assertEqual(f.buscar("01001000"),
                         {"rua": "Praça da Sé", "bairro": "Sé", "cidade": "São Paulo", "uf": "SP",
                          "servico": "ViaCEP"})
        self.assertEqual(f.buscar("01001000")["cidade"], "São Paulo")

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_viacep_cep_inexistente(self, get, _sleep):
        get.side_effect = [Resp(429), Resp(200, {"erro": True})]
        self.assertEqual(CEPBrasilAPI(tempfile.mkdtemp(), intervalo=0).buscar("99999999"), {})


class TestBrasilAPI(unittest.TestCase):
    """Sem rede: simula as respostas HTTP."""

    def setUp(self):
        self.cache = Path(tempfile.mkdtemp())
        self.fonte = FonteBrasilAPI(self.cache, intervalo=0)
        self.corpo = gerar_exemplo.RESPOSTAS[C[1]]

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_429_tenta_de_novo_e_grava_cache(self, get, _sleep):
        get.side_effect = [Resp(429), Resp(200, self.corpo)]
        q = self.fonte.buscar(C[1])
        self.assertEqual((q.status, q.dados["rua"]), ("ok", "AVENIDA BRASIL"))
        self.assertEqual(get.call_count, 2)
        self.assertEqual(self.fonte.buscar(C[1]).dados["cidade"], "SAO PAULO")
        self.assertEqual(get.call_count, 2)

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_429_usa_servidor_reserva_e_registra_origem(self, get, _sleep):
        get.side_effect = [Resp(429), Resp(200, self.corpo)]
        q = self.fonte.buscar(C[1])
        self.assertEqual((q.status, q.fonte), ("ok", "Minha Receita"))
        self.assertEqual(self.fonte._ordem()[-1][0], "BrasilAPI")
        self.assertEqual(self.fonte.buscar(C[1]).fonte, "Minha Receita")

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_404_vai_para_cache(self, get, _sleep):
        get.return_value = Resp(404)
        self.assertEqual(self.fonte.buscar(C[7]).status, "nao_encontrado")
        self.assertTrue((self.cache / f"{C[7]}.json").exists())

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_resposta_que_nao_e_json_vira_erro_da_linha(self, get, _sleep):
        get.return_value = (200, b"<html>manutencao</html>")
        q = self.fonte.buscar(C[1])
        self.assertEqual(q.status, "erro")
        self.assertFalse((self.cache / f"{C[1]}.json").exists())

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_cache_cortado_ou_vencido_consulta_de_novo(self, get, _sleep):
        from datetime import date, timedelta
        get.return_value = Resp(200, self.corpo)
        arq = self.cache / f"{C[1]}.json"
        arq.write_text('{"http": 200, "corpo": {"razao', encoding="utf-8")
        self.assertEqual(self.fonte.buscar(C[1]).status, "ok")
        velho = (date.today() - timedelta(days=40)).isoformat()
        arq.write_text(json.dumps({"http": 404, "corpo": {}, "data_consulta": velho}), encoding="utf-8")
        self.assertEqual(self.fonte.buscar(C[1]).status, "ok")
        self.assertEqual(get.call_count, 2)

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_sem_internet_desiste_rapido(self, get, sleep):
        from conferidor.fontes import ErroDeRede
        get.side_effect = ErroDeRede("sem rede")
        for c in C[:6]:
            self.assertEqual(self.fonte.buscar(c).status, "erro")
        self.assertEqual(get.call_count, 4 + 2 * 5)
        self.assertEqual(sleep.call_count, 1)

    @mock.patch("conferidor.fontes.time.sleep")
    @mock.patch("conferidor.fontes.http_get")
    def test_erro_nao_vai_para_cache(self, get, _sleep):
        get.return_value = Resp(503)
        q = self.fonte.buscar(C[1])
        self.assertEqual(q.status, "erro")
        self.assertEqual(get.call_count, 8)
        self.assertFalse((self.cache / f"{C[1]}.json").exists())


if __name__ == "__main__":
    unittest.main()


class TestNaoDespadronizar(unittest.TestCase):
    """Planilha já padronizada: nada pode mudar, mesmo que a Receita escreva diferente."""

    def test_equivalentes(self):
        from conferidor.texto import equivalentes
        self.assertTrue(equivalentes("Alfa Equip. e Serv. De Informática Ltda",
                                     "ALFA EQUIPAMENTOS E SERVICOS DE INFORMATICA LTDA"))
        self.assertTrue(equivalentes("Estrada Municipal Ver. Joao Silva",
                                     "ESTRADA MUNICIPAL VEREADOR JOAO SILVA"))
        self.assertTrue(equivalentes("Alfa S.A.", "ALFA S/A"))
        self.assertFalse(equivalentes("Rua 7 de Setembro", "Rua 8 de Setembro"))
        self.assertFalse(equivalentes("Alfa Equip. Ltda", "ALFA PADARIA LTDA"))
        self.assertFalse(equivalentes("Rua Brasil", "Rua Brasilia"))

    def test_planilha_padronizada_nao_muda(self):
        import tempfile
        from openpyxl import Workbook
        from conferidor.fontes import Consulta
        linha = ["90890123000057", "Alfa Equip. e Serv. De Informática Ltda", "Alfa",
                 "Estrada Municipal Ver. Joao Silva", "S/N", "Pq. Residencial Primavera",
                 "Vitória", "29010-000", "ES", "2713334444"]
        wb = Workbook(); ws = wb.active
        ws.append(["CNPJ", "Nome", "Fantasia", "Rua", "Número", "Bairro", "Cidade", "CEP", "UF", "Tel"])
        ws.append(linha)
        arq = Path(tempfile.mkdtemp()) / "p.xlsx"; wb.save(arq)
        dados = {"razao_social": "ALFA EQUIPAMENTOS E SERVICOS DE INFORMATICA LTDA", "nome_fantasia": "",
                 "rua": "ESTRADA MUNICIPAL VEREADOR JOAO SILVA", "numero": "S/N",
                 "bairro": "PARQUE RESIDENCIAL PRIMAVERA", "cidade": "VITORIA", "cep": "29010000",
                 "uf": "es", "telefone": "2713334444"}
        fonte = type("F", (), {"buscar": lambda self, c: Consulta(c, "ok", dados, situacao="ATIVA",
                                                                   fonte="t", data_consulta="h")})()
        cols = {"cnpj": 1, "razao_social": 2, "nome_fantasia": 3, "rua": 4, "numero": 5, "bairro": 6,
                "cidade": 7, "cep": 8, "uf": 9, "telefone": 10}
        r = conferir(arq, arq.parent / "s.xlsx", cols, fonte, abreviar=True, limite=35)
        wb2 = load_workbook(arq.parent / "s.xlsx")
        self.assertEqual([c.value for c in wb2.worksheets[0][2]][:10], linha)
        self.assertEqual(r["mudancas"], 0)
        self.assertEqual(r["linhas_alteradas"], 0)


def _rodar(linha, dados, cols=None, cep=None):
    """Roda a conferência numa planilha de uma linha, com a Receita simulada. Devolve (linha final, mudou, manual)."""
    import tempfile
    from openpyxl import Workbook
    from conferidor.fontes import Consulta
    cols = cols or {"cnpj": 1, "razao_social": 2, "rua": 3, "bairro": 4}
    base = {"razao_social": "", "rua": "", "bairro": "", "cidade": "", "cep": "", "uf": "", "numero": ""}
    wb = Workbook(); ws = wb.active
    ws.append(["CNPJ", "Nome", "Rua", "Bairro", "CEP"][:len(cols)]); ws.append(["90890123000057"] + linha)
    arq = Path(tempfile.mkdtemp()) / "p.xlsx"; wb.save(arq)
    fonte = type("F", (), {"buscar": lambda self, c: Consulta(c, "ok", {**base, **dados}, situacao="ATIVA",
                                                               fonte="t", data_consulta="h")})()
    conferir_com_relatorio(arq, arq.parent / "s.xlsx", cols, fonte, fonte_cep=cep, abreviar=True, limite=35)
    out = load_workbook(arq.parent / "s.xlsx")
    return ([c.value for c in out.worksheets[0][2]][1:len(cols)],
            [tuple(r) for r in out["o que mudou"].iter_rows(min_row=2, values_only=True)],
            [tuple(r) for r in out["conferir na mão"].iter_rows(min_row=2, values_only=True)])


class CEPFalso:
    def __init__(self, info):
        self.info = info

    def buscar(self, cep):
        return self.info


class TestGrafiaENomes(unittest.TestCase):
    def test_rua_igual_a_base_de_cep_fica_e_avisa(self):
        cep = CEPFalso({"rua": "Rua Antônio Corrêa de Matos", "bairro": "Distrito Alfa", "cidade": "Cidade Alfa",
                        "uf": "SP", "servico": "t"})
        final, mudou, manual = _rodar(["Beta", "R. Antônio Corrêa de Matos", "Distrito Alfa", "01000-000"],
                                      {"rua": "RUA ANTONIO CORREIA DE MATOS", "cep": "01000000", "uf": "SP",
                                       "cidade": "CIDADE ALFA", "bairro": "DISTRITO ALFA"},
                                      cols={"cnpj": 1, "razao_social": 2, "rua": 3, "bairro": 4, "cep": 5}, cep=cep)
        self.assertEqual(final[1], "R. Antônio Corrêa de Matos")
        self.assertNotIn("Rua", [m[2] for m in mudou])
        self.assertIn("A da planilha é igual à base de CEP", [m[3] for m in manual if m[2].startswith("Rua diverge")][0])

    def test_rua_com_letra_trocada_fica_e_avisa(self):
        final, mudou, manual = _rodar(["Beta", "R. Antônio Corrêa de Matos", "Centro"],
                                      {"rua": "RUA ANTONIO CORREIA DE MATOS"})
        self.assertEqual(final[1], "R. Antônio Corrêa de Matos")
        self.assertIn("Rua diverge da Receita (planilha mantida)", [m[2] for m in manual])

    def test_rua_totalmente_diferente_vai_para_a_receita(self):
        final, mudou, _ = _rodar(["Beta", "Av. Dom Pedro", "Centro"],
                                 {"rua": "RUA SENADOR ALMEIDA"})
        self.assertEqual(final[1], "R. Sen. Almeida")
        self.assertIn(("Rua", "Av. Dom Pedro", "R. Sen. Almeida", "API"), [m[2:] for m in mudou])

    def test_parenteses_repetido_da_receita_nao_vira_palavra(self):
        final, _, _ = _rodar(["Gama", "Av. Eng. Pedro Alves", "Centro"],
                             {"rua": "AVENIDA ENGENHEIRO PEDRO ALVES (ENG°)"})
        self.assertEqual(final[1], "Av. Eng. Pedro Alves")

    def test_complemento_junto_da_rua_nao_e_divergencia(self):
        final, mudou, manual = _rodar(["Caixa", "SBS Quadra 4 Lotes 3/4", "Asa Sul"], {"rua": "SETOR SBS"})
        self.assertEqual(final[1], "SBS Quadra 4 Lotes 3/4")
        self.assertNotIn("Rua", [m[2] for m in mudou])
        self.assertFalse([m for m in manual if m[2].startswith("Rua diverge")])

    def test_receita_com_tipo_e_complemento_na_rua_nao_troca_a_da_planilha(self):
        final, mudou, _ = _rodar(["Beta", "SBN Quadra 1 Bloco A", "Asa Norte"], {"rua": "SETOR SBN QUADRA 1 BLOCO A"})
        self.assertEqual(final[1], "SBN Quadra 1 Bloco A")
        self.assertNotIn("Rua", [m[2] for m in mudou])

    def test_rua_da_receita_sai_sem_o_complemento(self):
        final, mudou, _ = _rodar(["BB", "Rua Outra Coisa 10", "Asa Norte"],
                                 {"rua": "QUADRA SAUN QUADRA 5 BLOCO B TORRE I, II, III"})
        self.assertEqual(final[1], "Quadra SAUN Quadra 5 Bloco B Torre I, II, III")

    def test_rua_igual_a_da_receita_com_complemento_nos_dois_lados_fica(self):
        final, mudou, _ = _rodar(["BB", "Quadra SAUN Quadra 5 Bloco B Torre I, II, III", "Asa Norte"],
                                 {"rua": "QUADRA SAUN QUADRA 5 BLOCO B TORRE I, II, III"})
        self.assertEqual(final[1], "Quadra SAUN Quadra 5 Bloco B Torre I, II, III")
        self.assertNotIn("Rua", [m[2] for m in mudou])

    def test_complemento_com_edificio_ou_numero_junto_da_rua_nao_troca_a_rua(self):
        for planilha, receita, esperado in [
                ("Rua Henri Dunant - Edif Torre A e Torre B", "RUA HENRI DUNANT", "R. Henri Dunant - Edif Torre A e Torre B"),
                ("Av Queiroz Filho, 1560 Bloco 5 Sala 301", "AVENIDA QUEIROZ FILHO", "Av. Queiroz Filho, 1560 Bloco 5 Sala 301")]:
            final, mudou, _ = _rodar(["Beta", planilha, "Centro"], {"rua": receita, "numero": "1560"})
            self.assertEqual(final[1], esperado)
            self.assertNotIn("API", [m[5] for m in mudou if m[2] == "Rua"], planilha)

    def test_rua_com_numero_e_andar_mantem_a_grafia_da_base_de_cep(self):
        cep = CEPFalso({"rua": "Praia de Botafogo", "bairro": "Botafogo", "cidade": "Rio de Janeiro", "uf": "RJ", "servico": "t"})
        final, mudou, _ = _rodar(["Beta", "Praia de Botafogo 186 Andar 18", "Botafogo", "22250-145"],
                                 {"rua": "PRAIA BOTAFOGO", "numero": "186", "cep": "22250145", "uf": "RJ",
                                  "cidade": "RIO DE JANEIRO", "bairro": "BOTAFOGO"},
                                 cols={"cnpj": 1, "razao_social": 2, "rua": 3, "bairro": 4, "cep": 5}, cep=cep)
        self.assertEqual(final[1], "Praia de Botafogo 186 Andar 18")
        self.assertNotIn("Rua", [m[2] for m in mudou])

    def test_telefone_com_codigo_do_pais_e_o_mesmo(self):
        from conferidor.fontes import Consulta
        from conferidor.conferencia import comparar
        q = Consulta("1", "ok", {"telefone": "5111217000"}, telefones=["5111217000", "5111217307"])
        self.assertIsNone(comparar("telefone", "+55 51 1121-7307", q))
        self.assertEqual(comparar("telefone", "55 1333-4444", q), "5111217000")

    def test_cidade_acima_de_35_avisa_e_marca_a_celula(self):
        final, _, manual = _rodar(["Beta", "Av. Brasil", "Centro"], {}, cols={"cnpj": 1, "razao_social": 2, "rua": 3, "cidade": 4})
        self.assertNotIn("Cidade passa de 35 caracteres", [m[2] for m in manual])
        final, _, manual = _rodar(["Beta", "Av. Brasil", "Santa Bárbara d'Oeste do Alto Vale do Rio Grande"], {},
                                  cols={"cnpj": 1, "razao_social": 2, "rua": 3, "cidade": 4})
        self.assertIn("Cidade passa de 35 caracteres", [m[2] for m in manual])

    def test_bairro_acima_de_35_avisa(self):
        final, _, manual = _rodar(["Beta", "Av. Brasil", "Conjunto Habitacional Residencial Vila Nova Esperança"], {})
        self.assertIn("Bairro passa de 35 caracteres", [m[2] for m in manual])


class TestExtensaoAD(unittest.TestCase):
    def test_linha_com_ad_e_ignorada(self):
        import tempfile
        from openpyxl import Workbook
        from conferidor.fontes import Consulta
        wb = Workbook(); ws = wb.active
        ws.append(["CNPJ", "Rua", "PARVW"])
        ws.append(["90890123000057", "Rua das Flores", "NO"])
        ws.append([None, "SALA 12 CONTINUACAO DO ENDERECO", "AD"])
        ws.append(["", "OUTRA CONTINUACAO", " ad "])
        arq = Path(tempfile.mkdtemp()) / "p.xlsx"; wb.save(arq)
        fonte = type("F", (), {"buscar": lambda self, c: Consulta(c, "ok", {"rua": "RUA DAS FLORES"}, situacao="ATIVA",
                                                                   fonte="t", data_consulta="h")})()
        r = conferir_com_relatorio(arq, arq.parent / "s.xlsx", {"cnpj": 1, "rua": 2, "funcao_parceiro": 3}, fonte, abreviar=True, limite=35)
        self.assertEqual(r["linhas"], 1)
        out = load_workbook(arq.parent / "s.xlsx")
        self.assertEqual(out["conferir na mão"].max_row, 1)
        self.assertEqual(out.worksheets[0]["B3"].value, "SALA 12 CONTINUACAO DO ENDERECO")


class TestNumeroNaRua(unittest.TestCase):
    def test_sn_no_fim_da_rua_da_receita_e_ignorado(self):
        final, mudou, _ = _rodar(["Fazenda", "Fazenda Boa Vista", "Centro"], {"rua": "FAZENDA BOA VISTA S/N", "numero": "S/N"})
        self.assertEqual(final[1], "Fazenda Boa Vista")
        self.assertNotIn("Rua", [m[2] for m in mudou])

    def test_numero_igual_ao_da_coluna_numero_sai_da_rua(self):
        final, mudou, _ = _rodar(["Posto", "Rod. BR 050 KM", "Centro"], {"rua": "RODOVIA BR 050 KM 168", "numero": "168"})
        self.assertEqual(final[1], "Rod. BR 050 KM")
        self.assertNotIn("Rua", [m[2] for m in mudou])

    def test_sn_continua_maiusculo(self):
        from conferidor.padronizacao import padronizar_rua
        self.assertEqual(padronizar_rua("FAZENDA BOA VISTA S/N", abreviar=True)[0], "Fazenda Boa Vista S/N")
