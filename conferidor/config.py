"""Configuração: de onde vêm os dados e onde fica o cache."""
import json
import os
import re
from dataclasses import dataclass
from pathlib import Path

from .fontes import ARQUIVOS_DO_MES, CEPBrasilAPI, FonteBaseLocal, FonteBrasilAPI, FontePlanilha, MunicipiosIBGE

RAIZ = Path(__file__).resolve().parent.parent
PADRAO = {"fonte": "api", "base_local": "base_receita", "planilha_referencia": "", "pasta_cache": "cache",
          "conferir_cep": True, "nome_das_cidades": True, "abreviar": False, "atualizar_nome": False,
          "limite": {"bairro": None, "cidade": None},
          "formatos": {"cnpj": "numeros", "cep": "hifen", "telefone": "numeros"}}
OPCOES_FORMATO = {"cnpj": ("numeros", "pontuado"), "cep": ("hifen", "numeros"),
                  "telefone": ("numeros", "pontuado")}


@dataclass
class Fontes:
    cnpj: object
    cep: object = None
    municipios: object = None


def local(caminho):
    """config.local.json guarda as escolhas do usuário; atualizar o programa não o apaga."""
    return Path(caminho).with_name("config.local.json")


def carregar(caminho=None):
    """config.json, depois config.local.json; o que faltar vem de PADRAO."""
    caminho = Path(caminho) if caminho else RAIZ / "config.json"
    cfg = dict(PADRAO)
    for arq in (caminho, local(caminho)):
        if arq.exists():
            try:
                cfg.update(json.loads(arq.read_text(encoding="utf-8")))
            except json.JSONDecodeError as e:
                raise ValueError(f"{arq.name} tem um erro na linha {e.lineno}, coluna {e.colno}: {e.msg}. "
                                 f"Corrija ou apague o arquivo para voltar aos padrões.") from None
    cfg["formatos"] = {**PADRAO["formatos"], **(cfg.get("formatos") or {})}
    for campo, valor in cfg["formatos"].items():
        if valor not in OPCOES_FORMATO.get(campo, (valor,)):
            raise ValueError(f'"formatos" > "{campo}" no config.json deve ser '
                             f'{" ou ".join(OPCOES_FORMATO[campo])}, não "{valor}".')
    cfg["limite"] = limites(cfg["limite"])
    for chave in ("base_local", "pasta_cache", "planilha_referencia"):
        cfg[chave] = (caminho.parent / cfg[chave]).resolve() if cfg[chave] else ""
    return cfg


def limites(valor):
    """{"bairro": n ou None, "cidade": n ou None}; um número só vale para os dois."""
    if valor is None or isinstance(valor, int) and not isinstance(valor, bool):
        valor = {"bairro": valor, "cidade": valor}
    if not isinstance(valor, dict):
        raise ValueError('"limite" no config.json deve ser {"bairro": número ou null, "cidade": número ou null}.')
    saida = {}
    for campo in ("bairro", "cidade"):
        n = valor.get(campo)
        if n is not None and (not isinstance(n, int) or isinstance(n, bool) or not 1 <= n <= 999):
            raise ValueError(f'"limite" > "{campo}" deve ser um número de 1 a 999, ou null.')
        saida[campo] = n
    return saida


def salvar(mudancas, caminho=None):
    """Grava só `mudancas` no config.local.json."""
    arq = local(Path(caminho) if caminho else RAIZ / "config.json")
    try:
        atual = json.loads(arq.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        atual = {}
    atual.update(mudancas)
    tmp = arq.with_name(arq.name + ".tmp")
    tmp.write_text(json.dumps(atual, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, arq)


def pasta_do_mes(pasta):
    """A própria pasta, ou a subpasta AAAA-MM mais recente com todos os arquivos do mês."""
    pasta = Path(pasta)
    meses = sorted(p for p in pasta.glob("????-??") if re.fullmatch(r"\d{4}-\d{2}", p.name)
                   and all((p / n).exists() for n in ARQUIVOS_DO_MES))
    return meses[-1] if meses else pasta


def estilo(cfg):
    """Argumentos de padronização para conferir()."""
    return {"abreviar": bool(cfg["abreviar"]), "limite": cfg["limite"], "formatos": cfg["formatos"],
            "atualizar_nome": bool(cfg.get("atualizar_nome"))}


def montar_fontes(cfg):
    cache = Path(cfg["pasta_cache"])
    if cfg["fonte"] == "api":
        cnpj = FonteBrasilAPI(cache / "cnpj")
    elif cfg["fonte"] == "base_local":
        cnpj = FonteBaseLocal(pasta_do_mes(cfg["base_local"]), cache)
    elif cfg["fonte"] == "planilha":
        if not cfg.get("planilha_referencia"):
            raise ValueError("Escolha a planilha de referência.")
        cnpj = FontePlanilha(cfg["planilha_referencia"])
    elif cfg["fonte"] == "nenhuma":
        cnpj = None
    else:
        raise ValueError(f'"fonte" no config.json deve ser "api", "base_local", "planilha" ou "nenhuma", não "{cfg["fonte"]}".')
    return Fontes(cnpj=cnpj,
                  cep=CEPBrasilAPI(cache) if cfg["conferir_cep"] and cnpj else None,
                  municipios=MunicipiosIBGE() if cfg["nome_das_cidades"] else None)
