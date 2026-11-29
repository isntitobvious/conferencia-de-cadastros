"""Comparação de endereços: planilha, Receita e base de CEP."""
import re

from .padronizacao import SIGLAS_FIXAS, formatar_numero
from .texto import (COMPLEMENTO_MARCAS_COMPARACAO, chave_palavra, equivalentes, mesma_palavra, mesmo_token,
                    normalizar, palavras_significativas, separar_complemento, tokens)


def rua_parecida(a, b):
    """True se a maioria das palavras da rua mais curta aparece na outra."""
    pa, pb = palavras_significativas(a), palavras_significativas(b)
    if not pa or not pb:
        return False
    curta, longa = sorted((pa, pb), key=len)
    achadas = sum(any(mesma_palavra(p, q) or mesmo_token((p, False), (q, False), True) for q in longa)
                  for p in curta)
    return achadas / len(curta) >= 0.6


OUTRO = {"rua": "outra rua", "cidade": "outra cidade", "UF": "outro estado"}


def rua_generica(rua):
    """Logradouro sem nome real na base de CEP ("Área Rural", "Rua A", "Rua SD 545"): não confirma nem desmente."""
    toks = normalizar(rua, "x").split()
    if toks[:2] == ["AREA", "RURAL"]:
        return True
    return len(toks) >= 2 and toks[0] in ("RUA", "R", "AVENIDA", "AV", "TRAVESSA", "ALAMEDA") \
        and re.fullmatch(r"[A-Z]{1,3}\d*( \d+)?|\d+", " ".join(toks[1:])) is not None


def _bate(info, endereco):
    """Lista de campos (cidade, UF, rua) em que a base de CEP diverge do endereço."""
    problemas = []
    if endereco["cidade"] and normalizar(info["cidade"]) != normalizar(endereco["cidade"]) \
            and not equivalentes(info["cidade"], endereco["cidade"]):
        problemas.append("cidade")
    if endereco["uf"] and normalizar(info["uf"]) != normalizar(endereco["uf"]):
        problemas.append("UF")
    if info["rua"] and not rua_generica(info["rua"]) and endereco["rua"] \
            and not rua_parecida(info["rua"], endereco["rua"]):
        problemas.append("rua")
    return problemas


def conferir_cep(fonte_cep, cep, cep_planilha, endereco):
    """Confere o CEP final contra rua/cidade/UF: lista de (motivo, detalhe), um por problema."""
    if not cep:
        return []
    info = fonte_cep.buscar(cep)
    if info is None:
        return [("Não deu para consultar o CEP", "Rode de novo.")]
    if not info:
        return [("CEP não encontrado na base de CEP", f"CEP {cep}.")]
    problemas = _bate(info, endereco)
    if not problemas:
        return []
    na_linha = f"{endereco['rua']} / {endereco['cidade']}-{endereco['uf']}"
    detalhe = (f"Linha: CEP {cep}, {na_linha}. Base de CEP ({info['servico']}) diz: "
               f"{info['rua'] or '(sem rua)'} / {info['cidade']}-{info['uf']}.")
    palpite = "Nenhum CEP conhecido bate; conferir nos Correios."
    if cep_planilha and cep_planilha != cep:
        outro = fonte_cep.buscar(cep_planilha)
        if outro:
            detalhe += (f" CEP antigo da planilha {cep_planilha}: "
                        f"{outro['rua'] or '(sem rua)'} / {outro['cidade']}-{outro['uf']}.")
            if not _bate(outro, endereco):
                palpite = f"Palpite: o CEP antigo da planilha ({cep_planilha}) parece o certo."
    return [(f"CEP aponta para {OUTRO[p]}", f"{detalhe} {palpite}") for p in problemas]


def rua_sem_numero(rua, numeros):
    """Tira do fim do logradouro o S/N ou o número que a Receita põe ali (é da coluna Número)."""
    toks = str(rua or "").split()
    nums = {normalizar(n, "numero") for n in numeros} - {""}
    while len(toks) > 2:
        t = normalizar(toks[-1], "numero")
        if t == "SN" or (t.isdigit() and t in nums):
            toks.pop()
        else:
            break
    return " ".join(toks)


def faz_parte_da_rua(complemento, rua_da_base):
    """O suposto complemento aparece no logradouro da base de CEP, então é parte da rua (setores de Brasília)."""
    if not rua_da_base:
        return False
    trecho, base = tokens(complemento)[:2], tokens(rua_da_base)
    n = len(trecho)
    return bool(n) and any(all(mesmo_token(a, b) for a, b in zip(trecho, base[i:i + n])) and len(base[i:i + n]) == n
                           for i in range(len(base)))


def bairro_completo(receita, da_base):
    """Bairro da Receita cortado ("Alphaville Centro Industrial e Empresarial/alphav"): devolve o nome inteiro da base, ou None."""
    if not receita or not da_base or len(str(receita)) < 45:
        return None
    r, b = normalizar(receita, "x").split(), normalizar(da_base, "x").replace(".", "").split()
    if len(b) < len(r) or not all(x == y for x, y in zip(r[:-1], b)):
        return None
    ultimo_r, ultimo_b = r[-1], b[len(r) - 1] if len(b) >= len(r) else ""
    if len(r) == len(b) and len(ultimo_r) >= 3 and ultimo_b.startswith(ultimo_r) and ultimo_b != ultimo_r:
        return str(da_base).rstrip(".")
    return None


def setor_de_brasilia(rua):
    """"SAUN Quadra 5", "SBS Quadra 4": em Brasília, Bloco/Lote/Torre depois da quadra é parte do endereço."""
    palavras = [t[0] for t in tokens(rua)]
    return any(p in SIGLAS_FIXAS for p in palavras) and any(p in ("QUADRA", "QD") for p in palavras)


def rua_da_base_mais_completa(receita, rua_da_base):
    """A Receita só traz o setor ("Setor SBS") e a base tem a rua inteira ("SBS Quadra 4 Bloco A"): devolve a da base, ou None."""
    if not receita or not rua_da_base:
        return None
    r, b = tokens(receita), tokens(rua_da_base)
    for ini in (r, r[1:]):
        if ini and len(b) > len(ini) and all(mesmo_token(x, y) for x, y in zip(ini, b)) \
                and any(chave_palavra(t[0]) in COMPLEMENTO_MARCAS_COMPARACAO for t in b[len(ini):]):
            return rua_da_base
    return None


def mesmo_endereco(ws, r, col, q):
    """Mesma rua e mesmo número na planilha e na Receita (S/N num dos lados não diverge). None se falta a rua."""
    rua_p = str(ws.cell(r, col["rua"]).value or "") if "rua" in col else ""
    rua_r = str(q.dados.get("rua") or "")
    if not rua_p.strip() or not rua_r.strip():
        return None
    num_p, num_r = (ws.cell(r, col["numero"]).value if "numero" in col else None), q.dados.get("numero")
    nums = [formatar_numero(n) for n in (num_p, num_r)]
    digitos = [re.sub(r"\D", "", n).lstrip("0") for n in nums]
    if "S/N" not in nums and digitos[0] != digitos[1]:
        return False
    numeros = [num_r, num_p]
    return rua_parecida(rua_sem_numero(separar_complemento(rua_p)[0], numeros),
                        rua_sem_numero(separar_complemento(rua_r)[0], numeros)) \
        or so_difere_no_complemento(rua_p, rua_r, numeros)


def so_difere_no_complemento(atual, receita, numeros=()):
    """Mesmo logradouro; a diferença é só complemento posto no campo da rua por uma das fontes."""
    la, ca = separar_complemento(atual)
    la = rua_sem_numero(la, numeros)
    lr, cr = separar_complemento(receita)
    ta, tr = tokens(la), tokens(lr)
    for base in (tr, tr[1:]):
        n = len(base)
        if n and (ca or cr) and len(ta) == n and all(mesmo_token(x, y) for x, y in zip(ta, base)):
            return True
        if n and len(ta) > n and all(mesmo_token(x, y) for x, y in zip(ta, base)) \
                and chave_palavra(ta[n][0]) in COMPLEMENTO_MARCAS_COMPARACAO:
            return True
    return False


def sem_parenteses_redundantes(texto):
    """Tira o trecho entre parênteses que só repete palavras do texto ("... ALVES (ENG°)")."""
    texto = str(texto or "")
    for trecho in re.findall(r"\([^)]*\)", texto):
        fora = tokens(texto.replace(trecho, " "))
        dentro = tokens(trecho)
        if dentro and all(any(mesmo_token(t, f) for f in fora) for t in dentro):
            texto = texto.replace(trecho, " ")
    return " ".join(texto.split())


def decidir(atual, receita, padronizar, base=None, tolerancia=True):
    """Regra única para rua, bairro e cidade. Devolve (valor, veio_da_receita, grafia_confirmada, aviso)."""
    receita = sem_parenteses_redundantes(receita)
    atual_p, atual_ok = padronizar(atual)
    receita_p, receita_ok = padronizar(receita)
    if not receita_p or not str(atual).strip():
        return (atual_p, False, atual_ok, None) if not receita_p else (receita_p, True, receita_ok, None)
    if equivalentes(atual, receita) or equivalentes(atual_p, receita_p):
        return atual_p, False, atual_ok, None
    if base and equivalentes(atual_p, base):
        return atual_p, False, atual_ok, f"Planilha: {atual_p}. Receita: {receita_p}. A da planilha é igual à base de CEP."
    if tolerancia and equivalentes(atual_p, receita_p, tolerancia=True):
        return atual_p, False, atual_ok, f"Planilha: {atual_p}. Receita: {receita_p}. Só tem letra diferente."
    return receita_p, True, receita_ok, None
