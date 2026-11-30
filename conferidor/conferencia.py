"""Conferência da planilha com a Receita."""
import re
from datetime import date
from functools import partial
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from dataclasses import replace
from pathlib import Path

from .documentos import cnpj_valido, estragado_pelo_excel, limpar_cnpj, validar_ie
from .endereco import (bairro_completo, conferir_cep, decidir, faz_parte_da_rua, mesmo_endereco, rua_da_base_mais_completa,
                       rua_generica, rua_parecida, rua_sem_numero, setor_de_brasilia, so_difere_no_complemento)
from .fontes import CAMPOS as CAMPOS_DA_FONTE, SEM_CONEXAO, Consulta, FonteBrasilAPI
from .padronizacao import (acentuar, titulo, formatar_cep, formatar_cnpj, formatar_telefone, formatar_numero, limpar_numero_final,
                           padronizar_bairro, padronizar_cidade, padronizar_rua)
from .planilha import abrir_planilha, como_texto, linhas_com_dado, resolver_coluna
from .texto import e_formula, equivalentes, mesmo_token, normalizar, separar_complemento, tokens

NOMES_CAMPOS = {
    "razao_social": "Nome da empresa", "nome_fantasia": "Nome fantasia", "rua": "Rua",
    "numero": "Número", "bairro": "Bairro", "cidade": "Cidade", "cep": "CEP", "uf": "UF",
    "telefone": "Telefone", "email": "E-mail", "complemento": "Complemento", "bairro2": "Bairro 2",
}
CAMPOS = {"cnpj": "CNPJ", **NOMES_CAMPOS, "ie": "Inscrição estadual", "funcao_parceiro": "Função de parceiro"}
TEXTO_LIVRE = {"nome_fantasia", "rua", "bairro", "cidade"}
FORMATOS = {"cnpj": "numeros", "cep": "hifen", "telefone": "numeros"}
SITUACAO_NO_AVISO = {"BAIXADA": "baixado", "INAPTA": "inapto", "SUSPENSA": "suspenso", "NULA": "nulo"}


class Cancelado(Exception):
    """A pessoa cancelou a conferência; nada é gravado."""


def conferir(entrada, saida, colunas, fonte, aba=None, linha_cabecalho=1, primeira_linha=None,
             fonte_cep=None, fonte_municipios=None, progresso=None, abreviar=False, limite=None,
             formatos=None, atualizar_nome=False, cancelar=None):
    """Confere `entrada` com a `fonte` e grava a planilha corrigida em `saida` (nunca a mesma).
    `cancelar` (threading.Event): ao ser acionado, para logo e levanta Cancelado sem gravar nada."""
    def parou():
        if cancelar is not None and cancelar.is_set():
            raise Cancelado()

    if cancelar is not None:
        avisar = progresso

        def progresso(feitos, total, etapa):
            parou()
            if avisar:
                avisar(feitos, total, etapa)
    entrada, saida = Path(entrada), Path(saida)
    formatos = {**FORMATOS, **(formatos or {})}
    if entrada.resolve() == saida.resolve():
        raise ValueError("A saída não pode ser o mesmo arquivo da planilha original.")
    if "cnpj" not in colunas:
        raise ValueError("Falta a coluna do CNPJ.")
    wb = abrir_planilha(entrada)
    ws = wb[aba] if aba else wb.worksheets[0]
    col = {campo: resolver_coluna(ws, linha_cabecalho, ref) for campo, ref in colunas.items()}

    linhas = _linhas_de_cadastro(ws, col, primeira_linha or linha_cabecalho + 1)
    cnpjs = {r: limpar_cnpj(_lido(ws, r, col["cnpj"])) for r in linhas}
    mudou, manual = Mudancas(), []
    _completar_zeros(ws, linhas, col, cnpjs, mudou, formatos["cep"] == "hifen")

    validos = sorted({c for c in cnpjs.values() if cnpj_valido(c)})
    if hasattr(fonte, "preparar"):
        fonte.preparar(validos, progresso)
    consultas = _buscar_todos(fonte.buscar, validos, progresso, "CNPJs", cancelar) if fonte else {}
    sem_rede = sum(q.status == "erro" and SEM_CONEXAO in (q.erro or "") for q in consultas.values())
    if fonte_cep and "cep" in col:
        ativas = [(r, c) for r, c in cnpjs.items() if c in consultas and _ativa(consultas[c])]
        ceps = {normalizar(consultas[c].dados.get("cep"), "cep") for _, c in ativas} \
            | {normalizar(_lido(ws, r, col["cep"]), "cep") for r, _ in ativas}
        _buscar_todos(fonte_cep.buscar, sorted(c for c in ceps if len(c) == 8), progresso, "CEPs", cancelar)
    avisos_ie = _avisos_ie(ws, linhas, col, cnpjs, consultas) if "ie" in col else {}

    cabecalhos = {normalizar(ws.cell(linha_cabecalho, c).value) for c in _colunas_de_dados(col)} - {""}
    linhas_do_cnpj = {}
    for r in linhas:
        linhas_do_cnpj.setdefault(cnpjs[r], []).append(r)

    ignoradas = sem_consulta = 0
    for r in linhas:
        parou()
        cnpj = cnpjs[r]
        repetidas = linhas_do_cnpj[cnpj]
        if cnpj and len(repetidas) > 1 and r == repetidas[0]:
            manual.append((r, cnpj, "CNPJ repetido na planilha",
                           f"Linhas {', '.join(map(str, repetidas))}. Conferido mesmo assim."))
        if not cnpj_valido(cnpj):
            aviso = _cnpj_sem_consulta(ws, r, col, cnpj, cabecalhos)
            manual.append((r, *aviso))
            if aviso[1] in NAO_E_CADASTRO:
                ignoradas += 1
            else:
                _so_formato(ws, r, col, aviso[0], mudou, fonte_municipios, formatos, abreviar)
            continue
        if fonte is None:
            _so_formato(ws, r, col, cnpj, mudou, fonte_municipios, formatos, abreviar, cnpj)
            valores = {c: str(ws.cell(r, col[c]).value or "") for c in ("bairro", "cidade") if c in col}
            manual.extend((r, cnpj, *a) for a in _avisos_de_limite(valores, limite))
            continue
        q = consultas[cnpj]
        sem_consulta += q.status == "erro" and SEM_CONEXAO in (q.erro or "")
        if q.status == "erro" and sem_rede == len(consultas):
            _so_formato(ws, r, col, cnpj, mudou, fonte_municipios, formatos, abreviar, cnpj)
            continue
        if q.status in ("nao_encontrado", "erro"):
            if q.status == "nao_encontrado":
                manual.append((r, cnpj, "CNPJ não existe na Receita",
                               "Não está na planilha de referência." if getattr(fonte, "referencia", False)
                               else "Conferir se o número está certo."))
            else:
                manual.append((r, cnpj, "Erro ao consultar a Receita", f"{q.erro}. Rode de novo."))
            _so_formato(ws, r, col, cnpj, mudou, fonte_municipios, formatos, abreviar, cnpj)
        else:
            manual.extend((r, cnpj, *a) for a in _conferir_linha(ws, r, col, q, mudou, fonte_cep, fonte_municipios,
                                                                         abreviar, limite, formatos, atualizar_nome))
            if r in avisos_ie:
                manual.append((r, cnpj, *avisos_ie[r]))

    _aparar(ws, linhas, col)
    _identificadores_como_texto(ws, linhas, col)
    saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(saida)

    rotulo = getattr(fonte, "rotulo", None) or ("API" if isinstance(fonte, FonteBrasilAPI) else getattr(fonte, "nome", "API"))
    origem = {"Receita": rotulo, "Formato": "Padronização"}
    mudancas = [(*m[:5], origem.get(m[5], m[5])) for m in mudou.lista()]
    manual = _agrupar_limites(sorted(manual, key=lambda m: m[0]))
    if getattr(fonte, "referencia", False):
        manual = _sem_receita(manual)
    datas = sorted(q.data_consulta for q in consultas.values() if re.fullmatch(r"\d{4}-\d{2}-\d{2}", q.data_consulta or ""))
    quando = "consulta de hoje" if not datas or datas[0] == date.today().isoformat() else \
        f"dados consultados desde {date.fromisoformat(datas[0]):%d/%m/%Y}"
    nome_fonte = f"{getattr(fonte, 'nome', 'fonte')}, {quando}" if fonte else "Só padronizar"
    if hasattr(fonte, "mes"):
        faltam = fonte.faltando()
        nome_fonte = f"{fonte.nome}, mês {fonte.mes}" + (f", incompleta: faltam {len(faltam)} arquivos" if faltam else "")
    aviso = ""
    if sem_rede and sem_rede == len(consultas):
        aviso = ("Sem acesso à API (internet desligada ou bloqueada pela rede da empresa): os dados não foram "
                 "atualizados, só a escrita foi padronizada. Sem internet, use a origem Arquivo ou banco "
                 "ou Planilha.")
    elif sem_rede:
        aviso = (f"{sem_rede} CNPJ{'s ficaram' if sem_rede > 1 else ' ficou'} sem consulta por falta de acesso à API: "
                 "estão em Conferir na mão. Confira de novo para completar.")
    return {"aviso": aviso, "linhas": len(linhas) - ignoradas - sem_consulta, "sem_consulta": sem_consulta,
            "mudancas": len(mudancas), "conferir_na_mao": len(manual),
            "linhas_alteradas": len({m[0] for m in mudancas}), "saida": str(saida),
            "mudou": mudancas, "manual": manual,
            "fonte": nome_fonte}


def _avisos_de_limite(valores, limite):
    limites = limite if isinstance(limite, dict) else {"bairro": limite, "cidade": limite}
    return [(f"{NOMES_CAMPOS[campo]} passa de {n} caracteres", f"Tem {len(valores[campo] or '')}: {valores[campo]}. Ajustar na mão.")
            for campo, n in limites.items() if n and campo in valores and len(valores[campo] or "") > n]


NAO_E_CADASTRO = {"Linha de cabeçalho repetida", "Linha que não parece cadastro"}


def _so_formato(ws, r, col, exibido, mudou, municipios, formatos, abreviar=False, cnpj=None):
    """Linha sem dados da fonte: só a escrita é padronizada. cnpj: o CNPJ válido da linha, se houver."""
    campos = ("cnpj", "rua", "numero", "bairro", "uf", "cidade", "email", "cep", "telefone")
    valores = {c: _lido(ws, r, col[c]) for c in campos if c in col and (c != "cnpj" or cnpj)}
    novos = {}
    if cnpj and "cnpj" in valores:
        novos["cnpj"] = formatar_cnpj(cnpj, formatos["cnpj"])
    if "numero" in valores and (valores.get("rua") or valores["numero"] not in (None, "")):
        novos["numero"] = formatar_numero(valores["numero"])
    if valores.get("rua"):
        novos["rua"] = padronizar_rua(str(valores["rua"]), abreviar=abreviar)[0]
    if valores.get("bairro"):
        novos["bairro"] = padronizar_bairro(str(valores["bairro"]), abreviar=abreviar)[0]
    if "uf" in valores:
        novos["uf"] = str(valores["uf"] or "").strip().upper()
    if "email" in valores:
        novos["email"] = str(valores["email"] or "").strip().lower()
    if valores.get("cep"):
        novos["cep"] = formatar_cep(valores["cep"], formatos["cep"] == "hifen")
    if valores.get("telefone"):
        fone = normalizar(valores["telefone"], "telefone")
        if _ddd_valido(fone):
            novos["telefone"] = formatar_telefone(fone, formatos["telefone"] == "pontuado")
    if valores.get("cidade") and municipios:
        uf = novos.get("uf") or ""
        novos["cidade"] = municipios.nome(uf, valores["cidade"]) or valores["cidade"] if uf else valores["cidade"]
    for campo, valor in novos.items():
        antes = valores[campo]
        if valor and str(antes if antes is not None else "") != valor:
            mudou.registrar(r, exibido, "CNPJ" if campo == "cnpj" else NOMES_CAMPOS[campo], antes, valor, "Formato")
            ws.cell(r, col[campo]).value = valor


SUFIXOS_DA_EMPRESA = {"LTDA": "Ltda", "SA": "S.A.", "S/A": "S/A", "ME": "ME", "EPP": "EPP", "EIRELI": "EIRELI",
                      "MEI": "MEI", "CIA": "Cia", "SS": "S/S"}


def nome_da_empresa(texto):
    """'BEBIDAS GAMA S.A.' -> 'Bebidas Gama S.A.'. Só a caixa muda; sem fonte de acento, a grafia fica como veio."""
    t = " ".join(str(texto or "").split())
    if t != t.upper() and t != t.lower():
        return t
    saida = []
    for palavra in acentuar(titulo(t)).split():
        chave = re.sub(r"[^\w/]", "", palavra).upper()
        saida.append(SUFIXOS_DA_EMPRESA.get(chave, palavra) if chave in SUFIXOS_DA_EMPRESA else palavra)
    return re.sub(r"\bS A\b", "S.A.", " ".join(saida))


TRECHOS_DA_RECEITA = [("Receita:", "Referência:"), ("pela Receita", "pela referência"), ("A Receita tem", "A referência tem"),
                      ("não a da Receita", "não a da referência")]


def _sem_receita(avisos):
    """Fonte que não é a Receita: os avisos passam a dizer "referência"."""
    saida = []
    for linha, cnpj, motivo, detalhe in avisos:
        motivo = re.sub(r"\b(na|da|a) Receita\b", r"\1 referência", motivo)
        motivo = re.sub(r"\bReceita\b", "Referência", motivo)
        for antes, depois in TRECHOS_DA_RECEITA:
            detalhe = detalhe.replace(antes, depois) if isinstance(detalhe, str) else detalhe
        saida.append((linha, cnpj, motivo, detalhe))
    return saida


class Mudancas:
    """O que mudou, uma entrada por célula (valor original e final)."""

    def __init__(self):
        self._itens = {}

    def registrar(self, r, cnpj, campo, antes, depois, origem):
        item = self._itens.get((r, campo))
        if item:
            item[4], item[5] = depois, origem
        else:
            self._itens[(r, campo)] = [r, cnpj, campo, antes, depois, origem]

    def lista(self):
        return sorted((tuple(m) for m in self._itens.values()), key=lambda m: m[0])


def _lido(ws, r, c):
    """Valor da célula; fórmula conta como vazia (o resultado não está no arquivo)."""
    v = ws.cell(r, c).value
    return None if e_formula(v) else v


def _ativa(q):
    return q.status == "ok" and q.situacao == "ATIVA"


def _colunas_de_dados(col):
    return [i for c, i in col.items() if c != "funcao_parceiro"]


def _linhas_de_cadastro(ws, col, primeira):
    """Linhas com algum dado; função de parceiro AD é continuação de endereço e fica de fora."""
    dados = _colunas_de_dados(col)

    def continuacao(r):
        return "funcao_parceiro" in col and normalizar(_lido(ws, r, col["funcao_parceiro"])) == "AD"

    return [r for r in linhas_com_dado(ws, primeira, dados) if not continuacao(r)
            and any(_lido(ws, r, c) not in (None, "") for c in dados)]


def contar_linhas(ws, colunas, linha_cabecalho, primeira):
    """(linhas de cadastro, linhas puladas), contadas como a conferência fará."""
    col = {c: n for c, n in colunas.items() if isinstance(n, int)}
    if "cnpj" not in col:
        return len(linhas_com_dado(ws, primeira)), 0
    linhas = _linhas_de_cadastro(ws, col, primeira)
    cabecalhos = {normalizar(ws.cell(linha_cabecalho, c).value) for c in _colunas_de_dados(col)} - {""}
    puladas = sum(1 for r in linhas if not cnpj_valido(limpar_cnpj(_lido(ws, r, col["cnpj"])))
                  and _linha_que_nao_e_cadastro(como_texto(_lido(ws, r, col["cnpj"])) or "",
                                                [_lido(ws, r, c) for c in _colunas_de_dados(col)], cabecalhos))
    return len(linhas) - puladas, puladas


def _completar_zeros(ws, linhas, col, cnpjs, mudou, hifen=True):
    """CNPJ e CEP guardados como número perdem o zero à esquerda; só completa o que o dígito verificador ou o tamanho confirma."""
    for r in linhas:
        valor = _lido(ws, r, col["cnpj"])
        digitos = "".join(c for c in como_texto(valor) or "" if c.isdigit())
        if cnpj_valido(cnpjs[r]) and digitos != cnpjs[r] and (not isinstance(valor, str) or valor.strip().isdigit()):
            mudou.registrar(r, cnpjs[r], "CNPJ", como_texto(valor), cnpjs[r], "Formato")
            ws.cell(r, col["cnpj"]).value = cnpjs[r]
        if "cep" in col:
            valor = _lido(ws, r, col["cep"])
            d = normalizar(valor, "cep")
            if len(d) == 7 and (not isinstance(valor, str) or valor.strip().isdigit()):
                cep = formatar_cep(d.zfill(8), hifen)
                exibido = cnpjs[r] if cnpj_valido(cnpjs[r]) else como_texto(_lido(ws, r, col["cnpj"])) or ""
                mudou.registrar(r, exibido, "CEP", como_texto(valor), cep, "Formato")
                ws.cell(r, col["cep"]).value = cep


def _cnpj_sem_consulta(ws, r, col, cnpj, cabecalhos):
    """(CNPJ como está na célula, motivo, detalhe) de uma linha sem CNPJ consultável."""
    bruto = como_texto(_lido(ws, r, col["cnpj"])) or ""
    outra = _linha_que_nao_e_cadastro(bruto, [_lido(ws, r, c) for c in _colunas_de_dados(col)], cabecalhos)
    if outra:
        return (bruto, *outra)
    if not cnpj.strip("0"):
        if bruto.strip() and not any(ch.isdigit() for ch in bruto):
            return bruto, "CNPJ não informado", f"Na célula: {bruto.strip()}."
        return "", "CNPJ vazio", ""
    if estragado_pelo_excel(_lido(ws, r, col["cnpj"]), cnpj):
        return (bruto, "CNPJ parece estragado pelo Excel",
                "Zeros no fim ou notação científica. Pegar o valor de novo no sistema de origem.")
    digitos = "".join(ch for ch in bruto if ch.isdigit())
    if len(digitos) == 11:
        return bruto, "CPF na coluna do CNPJ", "Tem 11 dígitos: é CPF (pessoa física). Não é conferido."
    return bruto, "CNPJ inválido", "Dígito verificador ou tamanho errado."


def _conferir_linha(ws, r, col, q, mudou, fonte_cep, fonte_municipios, abreviar=False, limite=None, formatos=None,
                    atualizar_nome=False):
    """Aplica na linha os valores da Receita e da padronização; devolve os avisos (motivo, detalhe)."""
    avisos = []
    nome = _lido(ws, r, col["razao_social"]) if "razao_social" in col else None
    if nome and not nome_parecido(nome, q.dados.get("razao_social"), q.dados.get("nome_fantasia")):
        fantasia = q.dados.get("nome_fantasia")
        avisos.append(("Nome não bate com o CNPJ",
                       f"Planilha: {nome}. Receita: {q.dados.get('razao_social')}"
                       f"{f' ({fantasia})' if fantasia else ''}. Conferir se o CNPJ é desta empresa. "
                       f"Os dados desta linha não foram trocados."))
    if q.situacao != "ATIVA":
        situacao = SITUACAO_NO_AVISO.get(q.situacao, q.situacao.lower() or "sem situação")
        avisos.append((f"CNPJ {situacao}", "Os dados desta linha não foram trocados."))
    if avisos:
        _so_formato(ws, r, col, q.cnpj, mudou, fonte_municipios, {**FORMATOS, **(formatos or {})}, abreviar, q.cnpj)
        return avisos
    if atualizar_nome and nome and q.dados.get("razao_social"):
        novo, atual = nome_da_empresa(q.dados["razao_social"]), str(nome)
        escrito_a_mao = atual not in (atual.upper(), atual.lower())
        so_falta_acento = acentuar(atual) != atual and equivalentes(atual, novo)
        if novo != atual and (not (escrito_a_mao and equivalentes(atual, novo)) or so_falta_acento):
            mudou.registrar(r, q.cnpj, NOMES_CAMPOS["razao_social"], nome, novo, "Receita")
            ws.cell(r, col["razao_social"]).value = novo

    formatos = {**FORMATOS, **(formatos or {})}
    cnpj_formatado = formatar_cnpj(q.cnpj, formatos["cnpj"])
    celula = ws.cell(r, col["cnpj"])
    if cnpj_formatado and not e_formula(celula.value) and como_texto(celula.value) != cnpj_formatado:
        mudou.registrar(r, q.cnpj, "CNPJ", como_texto(celula.value), cnpj_formatado, "Formato")
        celula.value = cnpj_formatado
    cep_planilha = normalizar(_lido(ws, r, col["cep"]), "cep") if "cep" in col else ""
    finais, sem_confirmar, avisos_endereco = _valores_finais(ws, r, col, q, fonte_cep, fonte_municipios,
                                                                 abreviar, limite, formatos)
    avisos.extend(avisos_endereco)
    for campo, (valor, da_receita) in finais.items():
        celula = ws.cell(r, col[campo])
        antes = "" if celula.value is None else str(celula.value)
        if antes == str(valor):
            continue
        if campo == "email" or " ".join(antes.split()) != " ".join(str(valor).split()):
            mudou.registrar(r, q.cnpj, NOMES_CAMPOS[campo], celula.value, valor,
                            "Receita" if da_receita else "Formato")
        celula.value = valor
    if sem_confirmar:
        valores = ". ".join(f"{campo}: {ws.cell(r, col[c]).value}" for c, campo in NOMES_CAMPOS.items()
                            if campo in sem_confirmar and c in col)
        avisos.append(("Acentos não confirmados",
                       f"{valores}. Veio em maiúsculas e nenhuma fonte tem a grafia com acento; conferir."))
    if fonte_cep and "cep" in col and not exterior(ws, r, col, q):
        final = {c: _lido(ws, r, col[c]) if c in col else "" for c in ("rua", "cidade", "uf")}
        cep_final = normalizar(_lido(ws, r, col["cep"]), "cep")
        for motivo, detalhe in conferir_cep(fonte_cep, cep_final, cep_planilha, final):
            if motivo == "CEP não encontrado na base de CEP" and cep_final.endswith("000") \
                    and cep_final == normalizar(q.dados.get("cep"), "cep"):
                continue
            avisos.append((motivo, detalhe))
    return _um_aviso_de_cep(avisos)


AVISOS_DE_CEP = ("CEP não encontrado na base de CEP", "CEP de outro estado", "CEP aponta para outro estado",
                 "CEP aponta para outra cidade", "CEP aponta para outra rua", "CEP diverge da Receita (planilha mantida)",
                 "Não deu para consultar o CEP")


def _um_aviso_de_cep(avisos):
    do_cep = [a for a in avisos if a[0] in AVISOS_DE_CEP]
    if len(do_cep) < 2:
        return avisos
    fica = min(do_cep, key=lambda a: AVISOS_DE_CEP.index(a[0]))
    return [a for a in avisos if a[0] not in AVISOS_DE_CEP or a is fica]


def exterior(ws, r, col, q):
    """Endereço fora do Brasil (UF "EX"): sem CEP, sem município do IBGE, sem regra dos Correios."""
    uf = q.dados.get("uf") or (_lido(ws, r, col["uf"]) if "uf" in col else "")
    return str(uf or "").strip().upper() == "EX"


def _valores_do_exterior(ws, r, col, q):
    """Dados da fonte como vêm, sem espaço sobrando; e-mail em minúsculas, UF em maiúsculas."""
    finais = {}
    for campo in CAMPOS_DA_FONTE:
        if campo in col and campo != "razao_social":
            atual = ws.cell(r, col[campo]).value
            novo = comparar(campo, atual, q)
            valor = " ".join(str((atual if novo is None else novo) or "").split())
            valor = valor.lower() if campo == "email" else valor.upper() if campo == "uf" else valor
            finais[campo] = (valor, novo is not None)
    return finais


def _aparar(ws, linhas, col):
    """Tira espaço no começo e no fim dos campos mapeados; não conta como mudança."""
    for r in linhas:
        for c in _colunas_de_dados(col):
            celula = ws.cell(r, c)
            if isinstance(celula.value, str) and not e_formula(celula.value) and celula.value != celula.value.strip():
                celula.value = celula.value.strip()


def _identificadores_como_texto(ws, linhas, col):
    """Grava como texto para o Excel não comer o zero de novo."""
    for r in linhas:
        for campo in ("cnpj", "cep", "ie", "telefone"):
            if campo in col:
                celula = ws.cell(r, col[campo])
                if celula.value is not None and not e_formula(celula.value):
                    celula.value = como_texto(celula.value)
                    celula.number_format = "@"


def _mesmo_fone(a, b):
    """Mesmo número com ou sem o 9 do celular (a Receita guarda muito celular antigo)."""
    def sem_nono(f):
        return f[:2] + f[3:] if len(f) == 11 and f[2] == "9" else f
    return bool(a) and sem_nono(a) == sem_nono(b)


def comparar(campo, valor_planilha, consulta):
    """Devolve o novo valor se houver diferença a aplicar, senão None."""
    novo = consulta.dados.get(campo, "")
    if normalizar(novo, campo) == "":
        return None
    atual = normalizar(valor_planilha, campo)
    if campo == "nome_fantasia":
        return None
    if campo in TEXTO_LIVRE and atual and equivalentes(valor_planilha, novo):
        return None
    if campo == "email":
        novo = novo.lower()
        if atual == normalizar(novo, campo):
            return None
    elif campo == "telefone":
        if any(_mesmo_fone(atual, normalizar(t, campo)) for t in consulta.telefones):
            return None
    elif atual == normalizar(novo, campo):
        return None
    return novo


SEM_PESO_NO_NOME = {"LTDA", "SA", "ME", "EPP", "EIRELI", "MEI", "SS", "CIA", "DE", "DA", "DO", "DAS", "DOS", "E", "EM",
                    "BANCO", "COMPANHIA", "EMPRESA", "GRUPO", "INDUSTRIA", "INDUSTRIAS", "IND", "COMERCIO", "COM",
                    "IMPORTACAO", "EXPORTACAO", "DISTRIBUIDORA", "SERVICOS", "SERVICO", "BRASIL", "BRASILEIRA",
                    "BRASILEIRO", "NACIONAL"}


def nome_parecido(planilha, *receita):
    """O nome da planilha é de alguma das empresas da Receita (razão social ou fantasia)?"""
    def palavras(texto):
        return [t for t in tokens(texto)
                if t[0] not in SEM_PESO_NO_NOME and len(t[0]) > 1 and not (t[0].isdigit() and len(t[0]) >= 8)]
    minhas = palavras(planilha)
    if not minhas:
        return True
    for nome in receita:
        deles = palavras(nome)
        if deles and sum(any(mesmo_token(a, b, True) for b in deles) for a in minhas) / len(minhas) >= 0.25:
            return True
    return not any(palavras(n) for n in receita)


def _linha_que_nao_e_cadastro(cnpj, celulas, cabecalhos):
    """Cabeçalho repetido ou linha de total/resumo: (motivo, detalhe) ou None."""
    preenchidas = [c for c in celulas if c not in (None, "")]
    textos = [normalizar(c) for c in preenchidas]
    if textos and sum(t in cabecalhos for t in textos) >= max(1, (len(textos) + 1) // 2):
        return "Linha de cabeçalho repetida", "Não é cadastro; ignorada."
    letras, numeros = sum(ch.isalpha() for ch in cnpj), sum(ch.isdigit() for ch in cnpj)
    if (preenchidas and re.fullmatch(r"\s*((sub)?total( geral)?|soma)\s*:?\s*", str(preenchidas[0]), re.I)) \
            or (letras >= 3 and 0 < numeros < 8):
        return "Linha que não parece cadastro", "Total, resumo ou anotação; ignorada."
    return None


def _agrupar_limites(manual):
    """Mesmo aviso de limite em várias linhas (filiais) vira um só, na primeira."""
    ocorrencias = {}
    for m in manual:
        if "passa de" in m[2]:
            ocorrencias.setdefault((m[2], m[3]), []).append(m[0])
    repetidos = {k: rs for k, rs in ocorrencias.items() if len(rs) > 1}
    saida, vistos = [], set()
    for m in sorted(manual, key=lambda m: m[0]):
        k = (m[2], m[3])
        if k in repetidos:
            if k in vistos:
                continue
            vistos.add(k)
            m = (*m[:3], f"{m[3]} Linhas {', '.join(map(str, repetidos[k]))}.")
        saida.append(m)
    return saida


FAIXAS_DE_CEP = {
    "SP": [(1000, 19999)], "RJ": [(20000, 28999)], "ES": [(29000, 29999)], "MG": [(30000, 39999)],
    "BA": [(40000, 48999)], "SE": [(49000, 49999)], "PE": [(50000, 56999)], "AL": [(57000, 57999)],
    "PB": [(58000, 58999)], "RN": [(59000, 59999)], "CE": [(60000, 63999)], "PI": [(64000, 64999)],
    "MA": [(65000, 65999)], "PA": [(66000, 68899)], "AP": [(68900, 68999)], "AM": [(69000, 69299), (69400, 69899)],
    "RR": [(69300, 69399)], "AC": [(69900, 69999)], "DF": [(70000, 72799), (73000, 73699)],
    "GO": [(72800, 72999), (73700, 76799)], "RO": [(76800, 76999)], "TO": [(77000, 77999)], "MT": [(78000, 78899)],
    "MS": [(79000, 79999)], "PR": [(80000, 87999)], "SC": [(88000, 89999)], "RS": [(90000, 99999)],
}


def cep_da_uf(cep, uf):
    inicio = int(cep[:5])
    return any(a <= inicio <= b for a, b in FAIXAS_DE_CEP[uf])


DDDS = set("11 12 13 14 15 16 17 18 19 21 22 24 27 28 31 32 33 34 35 37 38 41 42 43 44 45 46 47 48 49 51 53 54 55 "
           "61 62 63 64 65 66 67 68 69 71 73 74 75 77 79 81 82 83 84 85 86 87 88 89 91 92 93 94 95 96 97 98 99".split())


def _ddd_valido(fone):
    """DDD existente; 0800/0300 e números de até 9 dígitos (sem DDD) também passam."""
    return fone[:2] in DDDS or fone[:4] in ("0800", "0300") or (fone and len(fone) <= 9)


def _valores_finais(ws, r, col, q, fonte_cep, municipios=None, abreviar=False, limite=None, formatos=None):
    """({campo: (valor final, veio_da_Receita)}, [campos com grafia não confirmada], avisos) de uma linha ativa."""
    formatos = {**FORMATOS, **(formatos or {})}
    finais, sem_confirmar, avisos = {}, [], []
    col = {c: i for c, i in col.items() if not e_formula(ws.cell(r, i).value)}
    if exterior(ws, r, col, q):
        return _valores_do_exterior(ws, r, col, q), [], []
    if "rua" in col and str(ws.cell(r, col["rua"]).value or "").strip() and not str(q.dados.get("rua") or "").strip():
        diferentes = [str(q.dados[c]).strip() for c in ("numero", "bairro", "cep")
                      if c in col and comparar(c, ws.cell(r, col[c]).value, q) is not None]
        if diferentes:
            avisos.append(("Receita sem rua: endereço da planilha mantido",
                           f"A Receita tem outro dado sem a rua: {', '.join(diferentes)}. Conferir."))
        q = replace(q, dados={c: v for c, v in q.dados.items() if c not in ("numero", "bairro", "cep")})
    for campo in CAMPOS_DA_FONTE:
        if campo in col and campo != "razao_social":
            atual = ws.cell(r, col[campo]).value
            novo = comparar(campo, atual, q)
            finais[campo] = (atual if novo is None else novo, novo is not None)
    if "cep" in finais:
        finais["cep"] = (formatar_cep(finais["cep"][0], formatos["cep"] == "hifen"), finais["cep"][1])
    if "telefone" in finais:
        fone, da_receita = normalizar(finais["telefone"][0], "telefone"), finais["telefone"][1]
        if da_receita and not _ddd_valido(fone):
            fone, da_receita = normalizar(ws.cell(r, col["telefone"]).value, "telefone"), False
        elif fone and not da_receita and not _ddd_valido(fone):
            avisos.append(("Telefone com DDD inexistente", f"Planilha: {fone}. Conferir."))
        finais["telefone"] = (formatar_telefone(fone, formatos["telefone"] == "pontuado"), da_receita)
    if "email" in finais:
        finais["email"] = (str(finais["email"][0] or "").strip().lower(), finais["email"][1])
    if "numero" in finais:
        finais["numero"] = (formatar_numero(finais["numero"][0]), finais["numero"][1])
    if "uf" in finais:
        finais["uf"] = (str(finais["uf"][0] or "").strip().upper(), finais["uf"][1])

    mesmo_local = mesmo_endereco(ws, r, col, q)
    if mesmo_local and "cep" in finais and finais["cep"][1] and fonte_cep:
        cep_p, rua_p = normalizar(ws.cell(r, col["cep"]).value, "cep"), str(ws.cell(r, col["rua"]).value or "")
        ip = (fonte_cep.buscar(cep_p) if len(cep_p) == 8 else None) or {}
        ir = fonte_cep.buscar(normalizar(finais["cep"][0], "cep")) or {}
        if ip.get("rua") and rua_parecida(ip["rua"], rua_p) and not (ir.get("rua") and rua_parecida(ir["rua"], rua_p)):
            avisos.append(("CEP diverge da Receita (planilha mantida)",
                           f"Planilha: {formatar_cep(cep_p)} ({ip['rua']}). Receita: {finais['cep'][0]} "
                           f"({ir.get('rua') or 'sem rua na base de CEP'}). Nos Correios, o CEP da planilha é o da rua."))
            finais["cep"] = (formatar_cep(cep_p, formatos["cep"] == "hifen"), False)
    if mesmo_local is False and "complemento" in col and str(ws.cell(r, col["complemento"]).value or "").strip():
        finais["complemento"] = ("", True)

    cep = normalizar(finais["cep"][0], "cep") if "cep" in finais else ""
    info = (fonte_cep.buscar(cep) if fonte_cep and len(cep) == 8 else None) or {}
    uf = str(finais["uf"][0] if "uf" in finais else q.dados.get("uf", "") or "")

    sobrepor = {}

    def grafia(campo, padronizador, ortografia, base=None, tolerancia=True):
        atual = str(ws.cell(r, col[campo]).value or "")
        receita = sobrepor.get(campo) or q.dados.get(campo, "")
        completa = complemento = None
        if campo == "rua":
            numeros = [q.dados.get("numero"), ws.cell(r, col["numero"]).value if "numero" in col else None]
            receita = rua_sem_numero(receita, numeros)
            logradouro, complemento = separar_complemento(atual)
            if complemento and (faz_parte_da_rua(complemento, info.get("rua")) or setor_de_brasilia(logradouro)):
                logradouro, complemento = atual, ""
            if complemento and "complemento" in col and mesmo_local is False:
                avisos.append(("Complemento do endereço antigo removido",
                               f"Estava na rua: {complemento}. O endereço foi trocado pela Receita; conferir se ainda vale."))
                complemento = ""
            if complemento and "complemento" in col:
                existente = str(ws.cell(r, col["complemento"]).value or "").strip()
                if not existente:
                    finais["complemento"] = (complemento, False)
                elif not equivalentes(existente, complemento):
                    finais["complemento"] = (f"{existente} {complemento}", False)
                    avisos.append(("Complemento já tinha outro texto",
                                   f"Coluna Complemento: {existente}. Da rua: {complemento}. Juntei os dois."))
                atual = rua_sem_numero(logradouro, numeros).rstrip(" ,;") or atual
            elif complemento:
                avisos.append(("Complemento na rua", f"Sem coluna de Complemento mapeada: {complemento}."))
                completa, atual = atual, rua_sem_numero(logradouro, numeros).rstrip(" ,;") or atual
            else:
                atual = rua_sem_numero(atual, numeros).rstrip(" ,;") or atual
            if so_difere_no_complemento(atual, receita, numeros):
                valor, ok = padronizador(completa or atual)
                finais[campo] = (valor, False)
                if not ok:
                    sem_confirmar.append(NOMES_CAMPOS[campo])
                return
            rec_log, rec_compl = separar_complemento(receita)
            if rec_compl and not faz_parte_da_rua(rec_compl, info.get("rua")) and not setor_de_brasilia(rec_log):
                if "complemento" in col:
                    if not str(ws.cell(r, col["complemento"]).value or "").strip():
                        finais["complemento"] = (rec_compl, True)
                    receita = rec_log
                else:
                    avisos.append(("Complemento na rua", f"Sem coluna de Complemento mapeada: {rec_compl}."))
        if campo == "rua" and base and atual.strip() and str(receita or "").strip() \
                and rua_parecida(atual, base) and not rua_parecida(receita, base) \
                and not equivalentes(atual, receita):
            valor, ok = padronizador(atual, ortografia)
            finais[campo] = (valor, False)
            avisos.append(("Rua diverge da Receita (planilha mantida)",
                           f"Planilha: {valor}. Receita: {padronizador(receita, ortografia)[0]}. "
                           f"Nos Correios, a rua do CEP é a da planilha."))
            if not ok:
                sem_confirmar.append(NOMES_CAMPOS[campo])
            return
        continuacao = str(ws.cell(r, col["bairro2"]).value or "").strip() \
            if campo == "bairro" and "bairro2" in col else ""
        valor, da_receita, ok, aviso = decidir(f"{atual} {continuacao}" if continuacao else atual, receita,
                                                lambda t: padronizador(t, ortografia), base, tolerancia)
        if continuacao and da_receita:
            finais["bairro2"] = ("", True)
        elif continuacao:
            valor, ok = padronizador(atual, ortografia)
        if campo == "rua" and da_receita:
            maior = rua_da_base_mais_completa(receita, info.get("rua"))
            if not maior and setor_de_brasilia(receita) and setor_de_brasilia(info.get("rua")) \
                    and rua_parecida(receita, info["rua"]):
                maior = info["rua"]
            if maior:
                valor, ok = padronizador(maior, ortografia)
        if completa and not da_receita:
            valor = padronizador(completa, ortografia)[0]
        elif completa:
            avisos.remove(("Complemento na rua", f"Sem coluna de Complemento mapeada: {complemento}."))
            avisos.append(("Complemento do endereço antigo removido",
                           f"Estava na rua: {complemento}. O endereço foi trocado pela Receita; conferir se ainda vale."))
        finais[campo] = (valor, da_receita)
        if aviso:
            avisos.append((f"{NOMES_CAMPOS[campo]} diverge da Receita (planilha mantida)", aviso))
        if not ok:
            sem_confirmar.append(NOMES_CAMPOS[campo])

    if "rua" in col:
        rua_cep = info.get("rua") if info.get("rua") and not rua_generica(info["rua"]) else None
        grafia("rua", partial(padronizar_rua, abreviar=abreviar), rua_cep, limpar_numero_final(rua_cep) if rua_cep else None)
        if "rua" in finais and "numero" not in col:
            valor, da_receita = finais["rua"]
            original = separar_complemento(str(ws.cell(r, col["rua"]).value or ""))[0]
            achado = re.search(r"(?:,|\bn[º°o.]*)?\s*(\d+[A-Za-z]?)\s*$", original, re.I)
            numero = formatar_numero(q.dados.get("numero")) if da_receita else (achado[1] if achado else "")
            if numero and numero != "S/N" and not re.search(rf"\b{re.escape(numero)}\b", str(valor)):
                finais["rua"] = (f"{valor}, {numero}", da_receita)
    if "bairro" in col:
        completo = bairro_completo(q.dados.get("bairro"), info.get("bairro"))
        if completo:
            sobrepor["bairro"] = completo
        grafia("bairro", partial(padronizar_bairro, abreviar=abreviar), info.get("bairro"), info.get("bairro"))
    if "cidade" in col:
        candidatos = []
        for texto in (ws.cell(r, col["cidade"]).value, q.dados.get("cidade")):
            nome = municipios.nome(uf, texto) if municipios and texto else None
            if nome:
                candidatos.append(nome)
        candidatos.append(info.get("cidade"))
        grafia("cidade", padronizar_cidade, candidatos, tolerancia=False)
    cep_final, uf_final = (normalizar(finais[c][0], c) if c in finais else "" for c in ("cep", "uf"))
    if len(cep_final) == 8 and uf_final in FAIXAS_DE_CEP and not cep_da_uf(cep_final, uf_final):
        avisos.append(("CEP de outro estado", f"CEP {formatar_cep(cep_final)} não é de {uf_final}. Conferir CEP e UF."))
    avisos += _avisos_de_limite({c: v for c, (v, _) in finais.items()}, limite)
    return ({c: (v if v is not None else "", rec) for c, (v, rec) in finais.items()}, sem_confirmar, avisos)


def _avisos_ie(ws, linhas, col, cnpjs, cache):
    """{linha: (motivo, detalhe)} de IE com dígito verificador errado; estado sem algoritmo não é avisado."""
    avisos = {}
    for r in linhas:
        q = cache.get(cnpjs[r])
        ie = ws.cell(r, col["ie"]).value
        if not q or q.status != "ok" or q.situacao != "ATIVA" or e_formula(ie) or not str(ie or "").strip():
            continue
        uf = q.dados.get("uf") or (ws.cell(r, col["uf"]).value if "uf" in col else "")
        uf = "" if e_formula(uf) else uf
        if validar_ie(uf, ie) is False:
            avisos[r] = ("IE com dígitos inválidos", f"{ie} ({uf}): o dígito verificador não bate.")
    return avisos


def _buscar_todos(buscar, chaves, progresso, etapa, cancelar=None, threads=4):
    """{chave: buscar(chave)}, em paralelo. Cancelado: larga o que falta e levanta Cancelado sem esperar as consultas em curso."""
    resultados = {}
    if not chaves:
        return resultados
    pool = ThreadPoolExecutor(max_workers=threads)
    try:
        futuros = {pool.submit(buscar, c): c for c in chaves}
        pendentes, feitos = set(futuros), 0
        while pendentes:
            prontos, pendentes = wait(pendentes, timeout=0.2, return_when=FIRST_COMPLETED)
            if cancelar is not None and cancelar.is_set():
                raise Cancelado()
            for fut in prontos:
                c = futuros[fut]
                try:
                    resultados[c] = fut.result()
                except Exception as e:
                    resultados[c] = Consulta(c, "erro", erro=str(e)) if etapa == "CNPJs" else None
                feitos += 1
                if progresso:
                    progresso(feitos, len(chaves), etapa)
    finally:
        pool.shutdown(wait=False, cancel_futures=True)
    return resultados
    with ThreadPoolExecutor(max_workers=threads) as pool:
        futuros = {pool.submit(buscar, c): c for c in chaves}
        for i, fut in enumerate(as_completed(futuros), 1):
            c = futuros[fut]
            try:
                resultados[c] = fut.result()
            except Exception as e:
                resultados[c] = Consulta(c, "erro", erro=str(e)) if etapa == "CNPJs" else None
            if progresso:
                progresso(i, len(chaves), etapa)
    return resultados
