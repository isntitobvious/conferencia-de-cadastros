import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from conferidor.fontes import MunicipiosIBGE  # noqa: E402
from conferidor.padronizacao import (formatar_cep, formatar_numero, padronizar_bairro,  # noqa: E402
                                     padronizar_cidade, padronizar_rua, titulo)

def texto_rua(texto, ortografia=None):
    return padronizar_rua(texto, ortografia, abreviar=True)[0]


def texto_bairro(texto, ortografia=None):
    return padronizar_bairro(texto, ortografia, abreviar=True)[0]


def texto_cidade(texto, ortografia=None):
    return padronizar_cidade(texto, ortografia)[0]


class TestRua(unittest.TestCase):
    def test_exemplos(self):
        self.assertEqual(texto_rua("Rua Robert Bosch"), "R. Robert Bosch")
        self.assertEqual(texto_rua("RUA NADIR"), "Rua Nadir")
        self.assertEqual(texto_rua("Rua Brasil"), "R. Brasil")
        self.assertEqual(texto_rua("R. Nadir"), "Rua Nadir")
        self.assertEqual(texto_rua("AVENIDA PAULISTA"), "Av. Paulista")
        self.assertEqual(texto_rua("ALAMEDA SANTOS"), "Al. Santos")
        self.assertEqual(texto_rua("RODOVIA PRESIDENTE DUTRA"), "Rod. Pres. Dutra")

    def test_outros_tipos_nao_abreviam(self):
        self.assertEqual(texto_rua("SETOR SBS"), "Setor SBS")
        self.assertEqual(texto_rua("PCA DA SE 10"), texto_rua("PRACA DA SE 10"))
        self.assertEqual(texto_rua("VIELA VP 1E"), "Viela VP 1E")
        self.assertEqual(texto_rua("PRACA DOUTOR WALDEMAR D'AMBROSIO"),
                         "Praça Dr. Waldemar D'Ambrósio")

    def test_titulos(self):
        self.assertEqual(texto_rua("AVENIDA VEREADOR JOSE DINIZ"), "Av. Ver. José Diniz")
        self.assertEqual(texto_rua("Rua Doutor Paulo Silva"), "R. Dr. Paulo Silva")

    def test_grafia_da_base_de_cep_traz_acentos(self):
        self.assertEqual(texto_rua("RUA JOSE BIFANO", "Rua José Bifano"), "R. José Bifano")
        self.assertEqual(texto_rua("AVENIDA VER JOSE DINIZ", "Avenida Vereador José Diniz 3465"),
                         "Av. Ver. José Diniz")
        self.assertEqual(texto_rua("RODOVIA PRESIDENTE DUTRA", "Rodovia Presidente Dutra km 222,2"),
                         "Rod. Pres. Dutra")
        self.assertEqual(texto_rua("AVENIDA BRASIL", "Rua Augusta"), "Av. Brasil")

    def test_texto_com_minusculas_mantem_a_grafia(self):
        self.assertEqual(texto_rua("Rua José Bifano"), "R. José Bifano")

    def test_tudo_minusculo_tambem_e_corrigido(self):
        self.assertEqual(texto_rua("rua josé bifano"), "R. José Bifano")

    def test_titulo(self):
        self.assertEqual(titulo("RUA SETE DE SETEMBRO"), "Rua Sete de Setembro")
        self.assertEqual(titulo("RUA XV DE NOVEMBRO"), "Rua XV de Novembro")
        self.assertEqual(titulo("RODOVIA BR-116 KM 5"), "Rodovia BR-116 Km 5")
        self.assertEqual(titulo("RUA 7 DE SETEMBRO"), "Rua 7 de Setembro")
        self.assertEqual(titulo("TORRE I, II, III"), "Torre I, II, III")


class TestNumeroCep(unittest.TestCase):
    def test_numero(self):
        for v in ("SN", "S/N", "s n", "", None):
            self.assertEqual(formatar_numero(v), "S/N", v)
        self.assertEqual(formatar_numero("00186"), "186")
        self.assertEqual(formatar_numero(65), "65")
        self.assertEqual(formatar_numero("123A"), "123A")

    def test_cep(self):
        self.assertEqual(formatar_cep("01310200"), "01310-200")
        self.assertEqual(formatar_cep("01310-200"), "01310-200")
        self.assertEqual(formatar_cep(""), "")


class TestBairroCidade(unittest.TestCase):
    def test_abreviacoes_do_bairro(self):
        self.assertEqual(texto_bairro("VILA MARIANA"), "Vl. Mariana")
        self.assertEqual(texto_bairro("JARDIM AMERICA"), "Jd. América")
        self.assertEqual(texto_bairro("Parque Industrial"), "Pq. Industrial")
        self.assertEqual(texto_bairro("ALAMEDA SANTOS"), "Al. Santos")
        self.assertEqual(texto_bairro("JD AMERICA"), "Jd. América")

    def test_distrito_abrevia(self):
        self.assertEqual(texto_bairro("DISTRITO INDUSTRIAL"), "Distr. Industrial")

    def test_grafia_da_fonte(self):
        self.assertEqual(texto_bairro("JARDIM AMERICA", "Jardim América"), "Jd. América")
        self.assertEqual(texto_bairro("CERQUEIRA CESAR", "Cerqueira César"), "Cerqueira César")
        self.assertEqual(padronizar_bairro("CERQUEIRA CESAR", "Cerqueira César", abreviar=True)[1], True)
        self.assertEqual(padronizar_bairro("CERQUEIRA CESAR", abreviar=True), ("Cerqueira César", True))
        self.assertEqual(padronizar_bairro("JUQUERIQUERE", abreviar=True)[1], False)

    def test_cidade(self):
        self.assertEqual(texto_cidade("SAO PAULO", ["São Paulo"]), "São Paulo")
        self.assertEqual(texto_cidade("BADY BASSITT", "Bady Bassitt"), "Bady Bassitt")
        self.assertEqual(padronizar_cidade("SAO PAULO", [None, "São Paulo"]), ("São Paulo", True))
        self.assertEqual(padronizar_cidade("SAO PAULO"), ("São Paulo", True))
        self.assertEqual(padronizar_cidade("JUQUERIQUERE"), ("Juqueriquere", False))

    def test_texto_ja_bem_escrito_nao_muda(self):
        self.assertEqual(padronizar_cidade("São Paulo", "Outra"), ("São Paulo", True))


class TestMunicipiosIBGE(unittest.TestCase):
    def test_nome_oficial_sem_internet(self):
        m = MunicipiosIBGE()
        self.assertEqual(len(m.carregar()), 5571)
        self.assertEqual(m.nome("SP", "SAO PAULO"), "São Paulo")
        self.assertEqual(m.nome("rj", "niteroi"), "Niterói")
        self.assertEqual(m.nome("sp", "bady bassitt"), "Bady Bassitt")
        self.assertIsNone(m.nome("RJ", "SAO PAULO"))


class TestTitulos(unittest.TestCase):
    def test_sempre_abreviados_em_qualquer_logradouro(self):
        for extenso, abrev in [("Doutor", "Dr."), ("Doutora", "Drª."), ("Presidente", "Pres."),
                               ("Vereador", "Ver."), ("Coronel", "Cel."), ("Major", "Maj."),
                               ("Professor", "Prof."), ("Professora", "Profª."), ("Tenente", "Ten."),
                               ("Engenheiro", "Eng."), ("Capitão", "Cap."), ("Marechal", "Mal."),
                               ("Senador", "Sen."), ("Distrito", "Distr."),
                               ("Presidenta", "Presª."), ("Prefeito", "Pref."), ("Deputada", "Depª."),
                               ("General", "Gal."), ("Comendadora", "Comª."), ("Engenheira", "Engª."),
                               ("Desembargador", "Des."), ("Senadora", "Senª."), ("Reverendo", "Rev.")]:
            with self.subTest(extenso):
                self.assertEqual(texto_rua(f"Estrada {extenso} Joao Silva"), f"Estrada {abrev} Joao Silva")
                self.assertEqual(texto_rua(f"Rua {extenso} Silva Santos"), f"R. {abrev} Silva Santos")

    def test_ja_abreviado_fica(self):
        self.assertEqual(texto_rua("Estrada Municipal Ver. Joao Silva"), "Estrada Municipal Ver. Joao Silva")

    def test_bairro_abrevia_titulo_e_distrito(self):
        self.assertEqual(texto_bairro("Vila Doutor Silva"), "Vl. Dr. Silva")
        self.assertEqual(texto_bairro("DISTRITO INDUSTRIAL"), "Distr. Industrial")


class TestBairroQualquerPosicao(unittest.TestCase):
    def test_abrevia_no_meio_e_sem_limite(self):
        self.assertEqual(texto_bairro("Conjunto Jardim Primavera"), "Conjunto Jd. Primavera")
        self.assertEqual(texto_bairro("JARDIM VILA NOVA"), "Jd. Vl. Nova")
        self.assertEqual(texto_bairro("Jardim Ip"), "Jd. Ip")


class TestTrema(unittest.TestCase):
    def test_trema_da_base_de_cep_antiga_sai(self):
        self.assertEqual(texto_bairro("PQ ANHANGUERA", "Parque Anhangüera"), "Pq. Anhanguera")
        self.assertEqual(texto_rua("RUA LINGUICA", "Rua Lingüiça"), "R. Linguiça")


class TestSiglaSemVogal(unittest.TestCase):
    def test_sigla_de_setor_fica_em_maiuscula(self):
        self.assertEqual(titulo("SBS QUADRA 4 LOTES 3/4"), "SBS Quadra 4 Lotes 3/4")
        self.assertEqual(titulo("SETOR SBN QUADRA 1"), "Setor SBN Quadra 1")
        self.assertEqual(titulo("RODOVIA BR-116 KM 5"), "Rodovia BR-116 Km 5")
        self.assertEqual(titulo("RUA DR SILVA"), "Rua Dr Silva")


class TestSemAcentoPossivel(unittest.TestCase):
    def test_texto_so_com_palavras_sem_acento_vem_confirmado(self):
        self.assertTrue(padronizar_rua("QUADRA SAUN QUADRA 5", abreviar=True)[1])
        self.assertTrue(padronizar_rua("SBS QUADRA 4 LOTES 3/4", abreviar=True)[1])
        self.assertTrue(padronizar_rua("RUA ANTONIO CARLOS", abreviar=True)[1])
        self.assertFalse(padronizar_rua("RUA JUQUERIQUERE", abreviar=True)[1])
        self.assertFalse(padronizar_rua("PRACA TIRADENTES", abreviar=True)[1])


class TestBaseSemPalavra(unittest.TestCase):
    def test_base_de_cep_sem_o_de_nao_vira_grafia(self):
        self.assertEqual(texto_rua("PRAIA DE BOTAFOGO", "Praia Botafogo"), "Praia de Botafogo")


if __name__ == "__main__":
    unittest.main()


class TestSiglasDeBrasilia(unittest.TestCase):
    def test_siglas_ficam_em_maiusculas(self):
        from conferidor.padronizacao import padronizar_rua
        for entrada, esperado in [("SBS QUADRA 4 LOTES 3/4", "SBS Quadra 4 Lotes 3/4"), ("QUADRA SAUN QUADRA 5", "Quadra SAUN Quadra 5"),
                                  ("SHIN QI 11 CONJUNTO 2", "SHIN QI 11 Conjunto 2")]:
            self.assertEqual(padronizar_rua(entrada, abreviar=True)[0], esperado)


class TestExtenso(unittest.TestCase):
    def test_rua_e_bairro_por_extenso(self):
        self.assertEqual(padronizar_rua("R. Dr. Arnaldo")[0], "Rua Doutor Arnaldo")
        self.assertEqual(padronizar_rua("AV PROFª MARIA")[0], "Avenida Professora Maria")
        self.assertEqual(padronizar_rua("Rua Capitão Faria")[0], "Rua Capitão Faria")
        self.assertEqual(padronizar_bairro("Jd. Paulista")[0], "Jardim Paulista")
        self.assertEqual(padronizar_bairro("VL MARIANA")[0], "Vila Mariana")
        self.assertEqual(padronizar_bairro("Alto da Lapa")[0], "Alto da Lapa")

    def test_formatos(self):
        from conferidor.padronizacao import formatar_cnpj, formatar_telefone
        self.assertEqual(formatar_cep("01310100", hifen=False), "01310100")
        self.assertEqual(formatar_telefone("11900000001", True), "(11) 90000-0001")
        self.assertEqual(formatar_telefone("1113334444", True), "(11) 1333-4444")
        self.assertEqual(formatar_telefone("08000000000", True), "0800 000 0000")
        self.assertEqual(formatar_telefone("08000000000", False), "08000000000")
        self.assertEqual(formatar_cnpj("00360305000023", "pontuado"), "00.360.305/0000-23")
        self.assertEqual(formatar_cnpj("00360305000023"), "00360305000023")
