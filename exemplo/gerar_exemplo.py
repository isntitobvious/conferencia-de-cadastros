"""Gera a planilha de exemplo e respostas simuladas (formato BrasilAPI), com dados inventados."""
import json
from pathlib import Path

from openpyxl import Workbook

AQUI = Path(__file__).parent


def cnpj(base12):
    d = [int(x) for x in base12]
    for n in (12, 13):
        pesos = list(range(n - 7, 1, -1)) + list(range(9, 1, -1))
        s = sum(d[i] * pesos[i] for i in range(n))
        d.append(0 if s % 11 < 2 else 11 - s % 11)
    return "".join(map(str, d))


C = [cnpj(b) for b in ("902345670000", "903456780000", "904567890000", "905678900000",
                       "906789010000", "907890120000", "778889990000", "889990000000",
                       "990001110000", "003603050000")]


def resposta(c, razao, fantasia, tipo, logr, num, bairro, cidade, cep, uf, tel1, tel2, email,
             situacao="ATIVA"):
    return {"cnpj": c, "razao_social": razao, "nome_fantasia": fantasia,
            "descricao_tipo_de_logradouro": tipo, "logradouro": logr, "numero": num,
            "complemento": "", "bairro": bairro, "municipio": cidade, "cep": cep, "uf": uf,
            "ddd_telefone_1": tel1, "ddd_telefone_2": tel2, "email": email,
            "descricao_situacao_cadastral": situacao}


RESPOSTAS = {
    C[0]: resposta(C[0], "PADARIA SAO JOAO LTDA", "SAO JOAO", "RUA", "DAS FLORES", "100",
                   "CENTRO", "SAO PAULO", "01001000", "SP", "1110000101", "", "contato@saojoao.example.com"),
    C[1]: resposta(C[1], "MERCEARIA BOA SAUDE LTDA", "BOA SAUDE", "AVENIDA", "BRASIL", "2500",
                   "JARDIM AMERICA", "SAO PAULO", "01430001", "SP", "1110000202", "", ""),
    C[2]: resposta(C[2], "DISTRIBUIDORA ALIMENTOS NORTE LTDA", "", "RUA", "SETE DE SETEMBRO", "45",
                   "CENTRO", "BELEM", "66010000", "PA", "9110000303", "", None),
    C[3]: resposta(C[3], "CLUBE VIDA PLENA S.A.", "VIDA PLENA", "RUA", "XV DE NOVEMBRO", "800",
                   "CENTRO", "CURITIBA", "80020310", "PR", "4110000404", "4110000405", "adm@vidaplena.example.com"),
    C[4]: resposta(C[4], "OFICINA MECANICA SUL LTDA", "OFICSUL", "RUA", "DOS ANDRADAS", "1234",
                   "CENTRO HISTORICO", "PORTO ALEGRE", "90020015", "RS", "5110000505", "", "fiscal@oficsul.example.com"),
    C[5]: resposta(C[5], "LOJA ANTIGA LTDA", "", "RUA", "VELHA", "1", "CENTRO", "RECIFE",
                   "50010000", "PE", "", "", None, situacao="BAIXADA"),
    C[6]: resposta(C[6], "EMBALAGENS RAPIDAS LTDA", "", "RUA", "NOVA", "50", "CENTRO", "SALVADOR",
                   "40010000", "BA", "", "", None, situacao="INAPTA"),
    C[8]: resposta(C[8], "LIVRARIA ATLAS LTDA", "ATLAS", "AVENIDA", "PAULISTA", "1000", "BELA VISTA",
                   "SAO PAULO", "01310100", "SP", "1110000606", "", "vendas@livrariaatlas.example.com"),
    C[9]: resposta(C[9], "INDUSTRIA TEXTIL ALFA LTDA", "ALFA TEXTIL", "RUA", "ALFA", "10",
                   "DISTRITO INDUSTRIAL", "ANAPOLIS", "75132000", "GO", "6210000707", "", ""),
}

CAB = ["Código", "Tipo", "CNPJ", "Razão Social", "Nome Fantasia", "Rua", "Número", "Bairro",
       "Cidade", "CEP", "UF", "Telefone", "E-mail", "Complemento"]
LINHAS = [
    [1, "Cliente", C[0], "Padaria São João Ltda", "São João", "Rua das Flores", "100", "Centro",
     "São Paulo", "01001-000", "SP", "(11) 1000-0101", "contato@saojoao.example.com"],
    [2, "Cliente", C[1], "Mercearia Boa Saúde Ltda", "Boa Saúde", "R. Brasil", "2500", "Jd América",
     "São Paulo", "01430-002", "SP", "(11) 1000-0202", "compras@boasaude.example.com"],
    [3, "Fornecedor", C[2], "Distribuidora Alimentos Norte Ltda", "Alim Norte", "Rua Sete de Setembro",
     "45", "Centro", "Belém", "66010-000", "PA", "(91) 1000-0303", "vendas@mednorte.example.com"],
    [4, "Cliente", C[3], "Clube Vida Plena S.A.", "Vida Plena", "Rua XV de Novembro", "800", "Centro",
     "Curitiba", "80020-310", "PR", "(41) 1000-0405", "adm@vidaplena.example.com"],
    [5, "Fornecedor", C[4], "Oficina Mecânica Sul Ltda", "Oficsul", "Rua dos Andradas", "1234",
     "Centro Histórico", "Porto Alegre", "90020-015", "RS", "(51) 1000-0909", "contato@oficsul.example.com"],
    [6, "Cliente", C[5], "Loja Antiga Ltda", "Loja Antiga", "Rua Velha", "1", "Centro", "Recife",
     "50010-000", "PE", "", ""],
    [7, "Fornecedor", C[6], "Embalagens Rápidas Ltda", "", "Rua Nova", "50", "Centro", "Salvador",
     "40010-000", "BA", "", ""],
    [8, "Cliente", C[7], "Empresa Fantasma Ltda", "", "Rua X", "0", "Centro", "Natal", "59010-000",
     "RN", "", ""],
    [9, "Cliente", "11.111.111/1111-11", "CNPJ Errado Ltda", "", "Rua Y", "1", "Centro", "Natal",
     "59010-000", "RN", "", ""],
    [10, "Fornecedor", int(C[9]), "Ind. Têxtil Alfa", "Alfa Têxtil", "Rua Alfa", "10",
     "Distrito Industrial", "Anápolis", "75132-000", "GO", "(62) 1000-0707", "sac@alfatextil.example.com"],
    [11, "Cliente", C[0], "Padaria São João Ltda (filial duplicada)", "São João", "Rua das Flores",
     "100", "Centro", "São Paulo", "01001-000", "SP", "(11) 1000-0101", "contato@saojoao.example.com"],
    [12, "Cliente", C[8], "Livraria Atlas Ltda", "Atlas", "AV PAULISTA CONJ 52", "1000", "BELA VISTA",
     "SAO PAULO", 1310100, "sp", "11 1000-0606", " VENDAS@LIVRARIAATLAS.EXAMPLE.COM ", ""],
    [13, "Cliente", "123.456.789-00", "Fulano de Tal Exemplo (pessoa física)", "", "Rua das Acácias", "12", "Centro",
     "Niteroi", "24020-000", "rj", "", "FULANO@EXAMPLE.COM"],
]


CEP_DIVERGENTE = {
    "01430001": {"street": "Rua Augusta", "city": "São Paulo", "state": "SP"},
    "01430002": {"street": "Avenida Brasil", "city": "São Paulo", "state": "SP"},
    "75132000": {"street": "", "city": "Goiânia", "state": "GO"},
}
CEP_INEXISTENTE = {"90020015"}


def gerar_ceps(pasta):
    pasta.mkdir(parents=True, exist_ok=True)
    for r in RESPOSTAS.values():
        corpo = {"street": f"{r['descricao_tipo_de_logradouro']} {r['logradouro']}".title(),
                 "city": r["municipio"].title(), "state": r["uf"], "neighborhood": r["bairro"].title()}
        _gravar_cep(pasta, r["cep"], corpo)
    for cep, corpo in CEP_DIVERGENTE.items():
        _gravar_cep(pasta, cep, corpo)
    for cep in CEP_INEXISTENTE:
        (pasta / f"{cep}.json").write_text(json.dumps(
            {"http": 404, "corpo": {}, "data_consulta": "2026-10-20"}), encoding="utf-8")


def _gravar_cep(pasta, cep, corpo):
    corpo = {"cep": cep, "service": "simulado", **corpo}
    (pasta / f"{cep}.json").write_text(json.dumps(
        {"http": 200, "corpo": corpo, "data_consulta": "2026-10-20"}, ensure_ascii=False), encoding="utf-8")


def gerar(destino=AQUI):
    destino = Path(destino)
    pasta = destino / "respostas"
    pasta.mkdir(parents=True, exist_ok=True)
    for c in C:
        r = RESPOSTAS.get(c)
        corpo = {"http": 200, "corpo": r} if r else {"http": 404, "corpo": {}}
        corpo["data_consulta"] = "2026-10-20"
        (pasta / f"{c}.json").write_text(json.dumps(corpo, ensure_ascii=False, indent=1), encoding="utf-8")

    gerar_ceps(pasta / "cep")

    wb = Workbook()
    ws = wb.active
    ws.title = "Cadastros"
    ws.append(CAB)
    for linha in LINHAS:
        ws.append(linha)
    wb.save(destino / "planilha_exemplo.xlsx")
    return destino / "planilha_exemplo.xlsx", pasta


if __name__ == "__main__":
    print(gerar())
