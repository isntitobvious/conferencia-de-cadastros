"""Endereços dos 27 estados e casos difíceis, por extenso e abreviados, sem mudar nada na segunda rodada."""
import sys
import tempfile
import unittest
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

from openpyxl import Workbook, load_workbook  # noqa: E402

from conferidor.conferencia import conferir  # noqa: E402
from conferidor.documentos import validar_ie  # noqa: E402
from conferidor.fontes import Consulta  # noqa: E402
from conferidor.padronizacao import formatar_telefone  # noqa: E402
from conferidor.texto import normalizar  # noqa: E402


def cnpj(n):
    base = f"{n:08d}0000"
    d = [int(x) for x in base]
    for k in (12, 13):
        pesos = list(range(k - 7, 1, -1)) + list(range(9, 1, -1))
        s = sum(d[i] * pesos[i] for i in range(k))
        d.append(0 if s % 11 < 2 else 11 - s % 11)
    return "".join(map(str, d))


CASOS = [
    ("AC", "RUA BENJAMIN CONSTANT", "Rua Benjamin Constant", "100", "CENTRO", "Centro", "RIO BRANCO", "Rio Branco",
     "69900062", "Rua Benjamin Constant", "R. Benjamin Constant", "Centro"),
    ("AL", "AVENIDA FERNANDES LIMA", "Avenida Fernandes Lima", "8", "FAROL", "Farol", "MACEIO", "Maceió",
     "57050000", "Avenida Fernandes Lima", "Av. Fernandes Lima", "Farol"),
    ("AP", "AVENIDA PADRE JULIO MARIA LOMBAERD", "Avenida Padre Júlio Maria Lombaerd", "50", "CENTRAL", "Central", "MACAPA", "Macapá",
     "68900073", "Avenida Padre Júlio Maria Lombaerd", "Av. Padre Júlio Maria Lombaerd", "Central"),
    ("AM", "CONJUNTO ADRIANOPOLIS RUA 5", "Conjunto Adrianópolis Rua 5", "12", "ADRIANOPOLIS", "Adrianópolis",
     "MANAUS", "Manaus", "69057000", "Conjunto Adrianópolis Rua 5", "Conjunto Adrianópolis Rua 5", "Adrianópolis"),
    ("BA", "AVENIDA SETE DE SETEMBRO", "Avenida Sete de Setembro", "1000", "VITORIA", "Vitória", "SALVADOR",
     "Salvador", "40080001", "Avenida Sete de Setembro", "Av. Sete de Setembro", "Vitória"),
    ("CE", "RUA BARAO DO RIO BRANCO", "Rua Barão do Rio Branco", "1071", "CENTRO", "Centro", "FORTALEZA",
     "Fortaleza", "60025061", "Rua Barão do Rio Branco", "R. Barão do Rio Branco", "Centro"),
    ("DF", "SBS QUADRA 4 BLOCO A LOTE 32", "SBS Quadra 4 Bloco A Lote 32", "", "ASA SUL", "Asa Sul", "BRASILIA",
     "Brasília", "70070140", "SBS Quadra 4 Bloco A Lote 32", "SBS Quadra 4 Bloco A Lote 32", "Asa Sul"),
    ("ES", "AVENIDA JERONIMO MONTEIRO", "Avenida Jerônimo Monteiro", "240", "CENTRO", "Centro", "VITORIA",
     "Vitória", "29010002", "Avenida Jerônimo Monteiro", "Av. Jerônimo Monteiro", "Centro"),
    ("GO", "RUA 7 QD 12 LT 5", "Rua 7", "", "SETOR CENTRAL", "Setor Central", "GOIANIA", "Goiânia",
     "74023020", "Rua 7 Qd 12 Lt 5", "R. 7 Qd 12 Lt 5", "Setor Central"),
    ("MA", "RUA GRANDE", "Rua Grande", "1200", "CENTRO", "Centro", "SAO LUIS", "São Luís",
     "65020250", "Rua Grande", "R. Grande", "Centro"),
    ("MT", "AVENIDA HISTORIADOR RUBENS DE MENDONCA", "Avenida Historiador Rubens de Mendonça", "1856", "BOSQUE DA SAUDE",
     "Bosque da Saúde", "CUIABA", "Cuiabá", "78050000", "Avenida Historiador Rubens de Mendonça",
     "Av. Historiador Rubens de Mendonça", "Bosque da Saúde"),
    ("MS", "RUA 14 DE JULHO", "Rua 14 de Julho", "300", "CENTRO", "Centro", "CAMPO GRANDE", "Campo Grande",
     "79002330", "Rua 14 de Julho", "R. 14 de Julho", "Centro"),
    ("MG", "AVENIDA AFONSO PENA", "Avenida Afonso Pena", "1500", "CENTRO", "Centro", "BELO HORIZONTE",
     "Belo Horizonte", "30130005", "Avenida Afonso Pena", "Av. Afonso Pena", "Centro"),
    ("PA", "TRAVESSA PADRE EUTIQUIO", "Travessa Padre Eutíquio", "1000", "BATISTA CAMPOS", "Batista Campos",
     "BELEM", "Belém", "66023710", "Travessa Padre Eutíquio", "Travessa Padre Eutíquio", "Batista Campos"),
    ("PB", "AVENIDA EPITACIO PESSOA", "Avenida Epitácio Pessoa", "2000", "TAMBAUZINHO", "Tambauzinho",
     "JOAO PESSOA", "João Pessoa", "58040000", "Avenida Epitácio Pessoa", "Av. Epitácio Pessoa", "Tambauzinho"),
    ("PR", "RUA XV DE NOVEMBRO", "Rua XV de Novembro", "800", "CENTRO", "Centro", "CURITIBA", "Curitiba",
     "80020310", "Rua XV de Novembro", "R. XV de Novembro", "Centro"),
    ("PE", "AVENIDA GUARARAPES", "Avenida Guararapes", "50", "SANTO ANTONIO", "Santo Antônio", "RECIFE",
     "Recife", "50010000", "Avenida Guararapes", "Av. Guararapes", "Santo Antônio"),
    ("PI", "RUA DOM PEDRO II", "Rua Dom Pedro II", "10", "CENTRO", "Centro", "BOM JESUS", "Bom Jesus",
     "64900000", "Rua Dom Pedro II", "R. Dom Pedro II", "Centro"),
    ("RJ", "AVENIDA PRIMEIRO DE MARCO", "Avenida Primeiro de Março", "66", "CENTRO", "Centro", "RIO DE JANEIRO",
     "Rio de Janeiro", "20010000", "Avenida Primeiro de Março", "Av. Primeiro de Março", "Centro"),
    ("RN", "AVENIDA PRUDENTE DE MORAIS", "Avenida Prudente de Morais", "500", "TIROL", "Tirol", "NATAL", "Natal",
     "59020400", "Avenida Prudente de Morais", "Av. Prudente de Morais", "Tirol"),
    ("RS", "RUA DOS ANDRADAS", "Rua dos Andradas", "1234", "CENTRO HISTORICO", "Centro Histórico", "BOM JESUS",
     "Bom Jesus", "95290000", "Rua dos Andradas", "R. dos Andradas", "Centro Histórico"),
    ("RO", "AVENIDA SETE DE SETEMBRO", "Avenida Sete de Setembro", "237", "CENTRO", "Centro", "PORTO VELHO",
     "Porto Velho", "76801097", "Avenida Sete de Setembro", "Av. Sete de Setembro", "Centro"),
    ("RR", "AVENIDA CAPITAO ENE GARCEZ", "Avenida Capitão Ene Garcez", "2413", "AEROPORTO", "Aeroporto",
     "BOA VISTA", "Boa Vista", "69310000", "Avenida Capitão Ene Garcez", "Av. Cap. Ene Garcez", "Aeroporto"),
    ("SC", "RUA FELIPE SCHMIDT", "Rua Felipe Schmidt", "515", "CENTRO", "Centro", "FLORIANOPOLIS", "Florianópolis",
     "88010001", "Rua Felipe Schmidt", "R. Felipe Schmidt", "Centro"),
    ("SP", "RODOVIA BR-116 KM 10", "Rodovia BR-116", "", "JARDIM SAO MARCOS", "Jardim São Marcos", "EMBU-GUACU",
     "Embu-Guaçu", "06900000", "Rodovia BR-116 Km 10", "Rod. BR-116 Km 10", "Jd. São Marcos"),
    ("SE", "AVENIDA BARAO DE MARUIM", "Avenida Barão de Maruim", "100", "SAO JOSE", "São José", "ARACAJU",
     "Aracaju", "49015040", "Avenida Barão de Maruim", "Av. Barão de Maruim", "São José"),
    ("TO", "QUADRA 104 SUL ALAMEDA 2", "Quadra 104 Sul Alameda 2", "", "PLANO DIRETOR SUL", "Plano Diretor Sul",
     "PALMAS", "Palmas", "77020018", "Quadra 104 Sul Alameda 2", "Quadra 104 Sul Alameda 2", "Plano Diretor Sul"),
]
EXTRAS = [
    ("SP", "FAZENDA BOA ESPERANCA", "Fazenda Boa Esperança", "", "ZONA RURAL", "Zona Rural", "SANTA BARBARA D'OESTE",
     "Santa Bárbara d'Oeste", "13450000", "Fazenda Boa Esperança", "Fazenda Boa Esperança", "Zona Rural"),
    ("AL", "SITIO SAO JOSE", "Sítio São José", "", "ZONA RURAL", "Zona Rural", "OLHO D'AGUA DAS FLORES",
     "Olho d'Água das Flores", "57442000", "Sítio São José", "Sítio São José", "Zona Rural"),
    ("TO", "ESTRADA MUNICIPAL DO CAPAO", "Estrada Municipal do Capão", "", "ZONA RURAL", "Zona Rural", "PAU D'ARCO",
     "Pau d'Arco", "77945000", "Estrada Municipal do Capão", "Estrada Municipal do Capão", "Zona Rural"),
    ("SC", "RUA SETE DE SETEMBRO", "Rua Sete de Setembro", "45", "CENTRO", "Centro", "SAO DOMINGOS", "São Domingos",
     "89835000", "Rua Sete de Setembro", "R. Sete de Setembro", "Centro"),
    ("GO", "AVENIDA PRIMEIRO DE MAIO", "Avenida Primeiro de Maio", "7", "VILA NOVA", "Vila Nova", "SAO DOMINGOS",
     "São Domingos", "73860000", "Avenida Primeiro de Maio", "Av. Primeiro de Maio", "Vl. Nova"),
]
TODOS = CASOS + EXTRAS
CNPJS = {cnpj(96100000 + i): caso for i, caso in enumerate(TODOS)}


class Fonte:
    nome = "teste"

    def buscar(self, c):
        uf, rua, _, num, bairro, _, cidade, _, cep, *_ = CNPJS[c]
        return Consulta(c, "ok", situacao="ATIVA", fonte="teste", telefones=["1113334444"],
                        dados={"rua": rua, "numero": num, "bairro": bairro, "cidade": cidade, "cep": cep, "uf": uf,
                               "telefone": "1113334444", "email": "", "razao_social": "EMPRESA TESTE LTDA"})


class CEP:
    def buscar(self, cep):
        for _, _, rua, _, _, bairro, _, cidade, c, *_ in TODOS:
            if c == cep:
                return {"rua": rua, "bairro": bairro, "cidade": cidade, "uf": "", "servico": "teste"}
        return {}


class Municipios:
    def nome(self, uf, cidade):
        for u, *_, cid_r, cid_ok, _c, _e, _a, _b in [(t[0], t[6], t[7], t[8], t[9], t[10], t[11]) for t in TODOS]:
            if u == uf and normalizar(cidade, "cidade") in (normalizar(cid_r, "cidade"), normalizar(cid_ok, "cidade")):
                return cid_ok
        return None


COLS = {"cnpj": 1, "rua": 2, "numero": 3, "bairro": 4, "cidade": 5, "uf": 6, "cep": 7, "telefone": 8}


def rodar(arq, abreviar, saida):
    return conferir(arq, saida, COLS, Fonte(), fonte_cep=CEP(), fonte_municipios=Municipios(), abreviar=abreviar)


class TestBrasil(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pasta = Path(tempfile.mkdtemp())
        wb = Workbook()
        wb.active.append(["CNPJ", "Logradouro", "Número", "Bairro", "Cidade", "UF", "CEP", "Telefone"])
        for c, (uf, rua, *_r) in CNPJS.items():
            wb.active.append([c, "", "", "", "", uf.lower(), "", "(11) 1333-4444"])
        cls.entrada = cls.pasta / "brasil.xlsx"
        wb.save(cls.entrada)

    def conferir_estilo(self, abreviar):
        saida = self.pasta / f"saida_{abreviar}.xlsx"
        rodar(self.entrada, abreviar, saida)
        ws = load_workbook(saida).active
        return saida, {ws.cell(r, 1).value: [ws.cell(r, c).value for c in range(2, 9)] for r in range(2, ws.max_row + 1)}

    def test_extenso_e_abreviado_nos_27_estados(self):
        for abreviar in (False, True):
            saida, linhas = self.conferir_estilo(abreviar)
            for c, caso in CNPJS.items():
                uf, *_, cidade_ok, cep, extenso, abrev, bairro_abrev = caso[0], *caso[1:7], caso[7], caso[8], caso[9], \
                    caso[10], caso[11]
                rua, numero, bairro, cidade, uf_saida, cep_saida, _ = linhas[c]
                with self.subTest(uf=uf, cidade=cidade_ok, abreviar=abreviar):
                    self.assertEqual(rua, abrev if abreviar else extenso)
                    self.assertEqual(cidade, cidade_ok)
                    self.assertEqual(uf_saida, uf)
                    self.assertEqual(cep_saida, f"{cep[:5]}-{cep[5:]}")
                    self.assertEqual(numero, caso[3] or "S/N")
                    if abreviar:
                        self.assertEqual(bairro, bairro_abrev)
            r = rodar(saida, abreviar, self.pasta / f"de_novo_{abreviar}.xlsx")
            self.assertEqual(r["mudou"], [], f"abreviar={abreviar}")

    def test_telefones(self):
        casos = {"11900000001": "(11) 90000-0001", "1113334444": "(11) 1333-4444", "21900000002": "(21) 90000-0002",
                 "6113334444": "(61) 1333-4444", "08000000000": "0800 000 0000", "03000000000": "0300 000 0000",
                 "40000000": "4000-0000", "900000001": "900000001"}
        for digitos, pontuado in casos.items():
            self.assertEqual(formatar_telefone(digitos, True), pontuado)
            self.assertEqual(formatar_telefone(digitos, False), digitos)
        for texto in ("+55 (11) 90000-0001", "55 11 90000 0001", "(11)90000-0001"):
            self.assertEqual(normalizar(texto, "telefone"), "11900000001")

    def test_todos_os_ddds_do_pais(self):
        from conferidor.conferencia import DDDS, _ddd_valido
        anatel = set("11 12 13 14 15 16 17 18 19 21 22 24 27 28 31 32 33 34 35 37 38 41 42 43 44 45 46 47 48 49 51 53 54 "
                     "55 61 62 63 64 65 66 67 68 69 71 73 74 75 77 79 81 82 83 84 85 86 87 88 89 91 92 93 94 95 96 97 "
                     "98 99".split())
        self.assertEqual(DDDS, anatel)
        for ddd in anatel:
            self.assertTrue(_ddd_valido(ddd + "13334444"))
            self.assertTrue(_ddd_valido(ddd + "900000001"))
        for falso in ("20", "23", "25", "26", "29", "30", "36", "39", "40", "50", "52", "56", "57", "58", "59", "60",
                      "70", "72", "76", "78", "80", "90"):
            self.assertFalse(_ddd_valido(falso + "13334444"), falso)

    def test_cep_de_cada_estado(self):
        from conferidor.conferencia import cep_da_uf
        for caso in TODOS:
            self.assertTrue(cep_da_uf(caso[8], caso[0]), caso[:1] + caso[8:9])
        self.assertFalse(cep_da_uf("01001000", "RJ"))
        self.assertFalse(cep_da_uf("69900062", "AM"))

    def test_aviso_de_cep_de_outro_estado(self):
        class Errada:
            nome = "teste"

            def buscar(self, c):
                return Consulta(c, "ok", situacao="ATIVA", fonte="t", dados={"cep": "01001000", "uf": "RJ"})

        wb = Workbook()
        wb.active.append(["CNPJ", "CEP", "UF"])
        wb.active.append([next(iter(CNPJS)), "01001-000", "RJ"])
        wb.save(self.pasta / "uf.xlsx")
        r = conferir(self.pasta / "uf.xlsx", self.pasta / "uf_s.xlsx", {"cnpj": 1, "cep": 2, "uf": 3}, Errada())
        self.assertIn("CEP de outro estado", [m[2] for m in r["manual"]])

    def test_os_27_estados_estao_na_matriz(self):
        self.assertEqual({c[0] for c in CASOS}, {"AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS",
                                                  "MG", "PA", "PB", "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC",
                                                  "SP", "SE", "TO"})

    def test_inscricao_estadual(self):
        self.assertTrue(validar_ie("SP", "110.042.490.114"))
        self.assertTrue(validar_ie("SP", "ISENTO"))
        self.assertTrue(validar_ie("DF", "07.300.001/001-09"))
        self.assertTrue(validar_ie("PR", "123.45678-50"))
        self.assertFalse(validar_ie("SP", "110.042.490.115"))
        self.assertIsNone(validar_ie("RJ", "12345678"))

    def test_email_com_espaco_e_maiusculas(self):
        wb = Workbook()
        wb.active.append(["CNPJ", "E-mail"])
        c = next(iter(CNPJS))
        wb.active.append([c, "  Contato@empresa.example.com "])
        wb.save(self.pasta / "email.xlsx")
        r = conferir(self.pasta / "email.xlsx", self.pasta / "email_s.xlsx", {"cnpj": 1, "email": 2}, Fonte())
        self.assertEqual([m[4] for m in r["mudou"] if m[2] == "E-mail"], ["contato@empresa.example.com"])


if __name__ == "__main__":
    unittest.main()
