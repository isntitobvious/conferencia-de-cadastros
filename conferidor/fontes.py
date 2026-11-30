"""Fontes de dados: CNPJ (API ou base mensal da Receita), CEP e nomes de municípios."""
import csv
import gzip
import json
import os
import re
import threading
import time
import urllib.error
import urllib.request
import zipfile
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

VALIDADE_DIAS = 30
AGENTE = "conferencia-de-cadastros"


SEM_REDE = 4
SEM_CONEXAO = "sem conexão"


class ErroDeRede(OSError):
    pass


def http_get(url, timeout=20):
    """(código HTTP, corpo em bytes); ErroDeRede sem conexão ou no tempo esgotado."""
    pedido = urllib.request.Request(url, headers={"User-Agent": AGENTE, "Accept": "application/json"})
    try:
        with urllib.request.urlopen(pedido, timeout=timeout) as r:
            return r.status, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()
    except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
        raise ErroDeRede(str(getattr(e, "reason", e))) from None


def gravar_json(arq, dados):
    """Grava via temporário para não deixar arquivo cortado."""
    arq.parent.mkdir(parents=True, exist_ok=True)
    tmp = arq.with_name(arq.name + ".tmp")
    tmp.write_text(json.dumps(dados, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, arq)


def ler_cache(arq):
    """Resposta guardada, ou None se não há, está quebrada ou venceu."""
    try:
        salvo = json.loads(arq.read_text(encoding="utf-8"))
        idade = (date.today() - date.fromisoformat(salvo["data_consulta"])).days
    except (OSError, ValueError, KeyError, TypeError):
        return None
    return salvo if idade <= VALIDADE_DIAS else None

CAMPOS = ["razao_social", "nome_fantasia", "rua", "numero", "bairro",
          "cidade", "cep", "uf", "telefone", "email"]


@dataclass
class Consulta:
    cnpj: str
    status: str
    dados: dict = field(default_factory=dict)
    telefones: list = field(default_factory=list)
    situacao: str = ""
    fonte: str = ""
    data_consulta: str = ""
    erro: str = ""


class FonteBrasilAPI:
    """BrasilAPI (dados públicos da Receita), com cache em cache/<cnpj>.json."""
    nome = "BrasilAPI"
    urls = [("BrasilAPI", "https://brasilapi.com.br/api/cnpj/v1/{chave}"),
            ("Minha Receita", "https://minhareceita.org/{chave}")]

    parar = None  # threading.Event: acionado, as consultas desistem em vez de tentar de novo

    def __init__(self, pasta_cache="cache", intervalo=0.4, tentativas=4, timeout=20):
        self.cache = Path(pasta_cache)
        self.cache.mkdir(parents=True, exist_ok=True)
        self.intervalo = self.intervalo_base = intervalo
        self._ok = 0
        self._vez = -1
        self._frio = {}
        self.tentativas = tentativas
        self.timeout = timeout
        self._ultima = 0.0
        self._trava = threading.Lock()
        self._falhas_de_rede = 0

    def buscar(self, cnpj):
        http, corpo, data, origem = self._get(cnpj, self.cache / f"{cnpj}.json")
        if http is None:
            return Consulta(cnpj, "erro", fonte=self.nome, erro=corpo)
        return self._converter(cnpj, http, corpo, data, origem)

    def _get(self, chave, arq):
        """(http, corpo, data_consulta, origem) ou (None, mensagem_de_erro, None, None)."""
        salvo = ler_cache(arq)
        if salvo:
            return salvo["http"], salvo["corpo"], salvo["data_consulta"], salvo.get("origem", self.nome)
        espera = 2.0
        ultimo_erro = ""
        tentativas = 1 if self._falhas_de_rede >= SEM_REDE else self.tentativas
        for rodada in range(tentativas):
            for nome, url in self._ordem():
                if self.parar is not None and self.parar.is_set():
                    return None, "cancelado", None, None
                with self._trava:
                    pausa = self.intervalo - (time.monotonic() - self._ultima)
                    if pausa > 0:
                        time.sleep(pausa)
                    self._ultima = time.monotonic()
                try:
                    status, bruto = http_get(url.format(chave=chave), self.timeout)
                except ErroDeRede as e:
                    self._falhas_de_rede += 1
                    ultimo_erro = f"{nome}: {SEM_CONEXAO} ({e})"
                    continue
                self._falhas_de_rede = 0
                if status == 400 and not chave.isdigit():
                    status = 404
                if status in (200, 404):
                    try:
                        corpo = json.loads(bruto) if status == 200 else {}
                    except ValueError:
                        ultimo_erro = f"{nome}: resposta que não é dado"
                        continue
                    self._sucesso()
                    hoje = date.today().isoformat()
                    try:
                        gravar_json(arq, {"http": status, "corpo": corpo, "data_consulta": hoje, "origem": nome})
                    except OSError:
                        pass
                    return status, corpo, hoje, nome
                ultimo_erro = f"{nome}: HTTP {status}"
                if status == 429:
                    self._frio[nome] = time.monotonic() + 30
                    self.intervalo = min(max(self.intervalo, 0.25) * 2, 2.0)
                    self._ok = 0
                elif status not in (500, 502, 503, 504):
                    return None, ultimo_erro, None, None
            if self._falhas_de_rede >= SEM_REDE:
                break
            if rodada < tentativas - 1:
                if self.parar is not None:
                    self.parar.wait(espera)
                else:
                    time.sleep(espera)
                espera *= 2
        return None, ultimo_erro, None, None

    def _ordem(self):
        """Alterna quem vai primeiro; os que acabaram de limitar ficam por último."""
        with self._trava:
            self._vez += 1
            n = len(self.urls)
            ordem = [self.urls[(self._vez + i) % n] for i in range(n)]
        agora = time.monotonic()
        return sorted(ordem, key=lambda u: self._frio.get(u[0], 0) > agora)

    def _sucesso(self):
        """Após 10 respostas boas seguidas, volta a acelerar até o intervalo configurado."""
        self._ok += 1
        if self._ok >= 10 and self.intervalo > self.intervalo_base:
            self.intervalo = max(self.intervalo_base, self.intervalo / 2)
            self._ok = 0

    def _converter(self, cnpj, http, d, data_consulta, origem=None):
        origem = origem or self.nome
        if http == 404:
            return Consulta(cnpj, "nao_encontrado", fonte=origem, data_consulta=data_consulta)
        tipo = (d.get("descricao_tipo_de_logradouro") or "").strip()
        logr = (d.get("logradouro") or "").strip()
        rua = f"{tipo} {logr}" if tipo and not logr.upper().startswith(tipo.upper()) else logr
        tels = [t.strip() for t in (d.get("ddd_telefone_1"), d.get("ddd_telefone_2")) if t and t.strip()]
        dados = {
            "razao_social": d.get("razao_social") or "",
            "nome_fantasia": d.get("nome_fantasia") or "",
            "rua": rua,
            "numero": d.get("numero") or "",
            "bairro": d.get("bairro") or "",
            "cidade": d.get("municipio") or "",
            "cep": str(d.get("cep") or ""),
            "uf": d.get("uf") or "",
            "telefone": tels[0] if tels else "",
            "email": d.get("email") or "",
        }
        return Consulta(cnpj, "ok", dados=dados, telefones=tels,
                        situacao=(d.get("descricao_situacao_cadastral") or "").upper(),
                        fonte=origem, data_consulta=data_consulta)


class FonteArquivo(FonteBrasilAPI):
    """Lê respostas gravadas (formato do cache da BrasilAPI), sem rede."""
    nome = "respostas gravadas"

    def __init__(self, pasta):
        self.cache = Path(pasta)

    def _get(self, chave, arq):
        try:
            salvo = json.loads(arq.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None, "sem resposta gravada", None, None
        return salvo["http"], salvo["corpo"], salvo["data_consulta"], salvo.get("origem", self.nome)


class CEPBrasilAPI(FonteBrasilAPI):
    """CEP via BrasilAPI v2 (cache em <pasta_cache>/cep/); buscar devolve dict, {} se não existe, None em erro."""
    urls = [("BrasilAPI", "https://brasilapi.com.br/api/cep/v2/{chave}"),
            ("ViaCEP", "https://viacep.com.br/ws/{chave}/json/")]

    def __init__(self, pasta_cache="cache", **kw):
        super().__init__(Path(pasta_cache) / "cep", **kw)

    def buscar(self, cep):
        if not re.fullmatch(r"[0-9]{8}", str(cep or "")):
            return {}
        http, d, _, origem = self._get(cep, self.cache / f"{cep}.json")
        if http is None:
            return None
        if http == 404 or d.get("erro"):
            return {}
        if origem == "ViaCEP":
            return {"rua": d.get("logradouro") or "", "bairro": d.get("bairro") or "",
                    "cidade": d.get("localidade") or "", "uf": d.get("uf") or "",
                    "servico": "ViaCEP"}
        return {"rua": d.get("street") or "", "bairro": d.get("neighborhood") or "",
                "cidade": d.get("city") or "", "uf": d.get("state") or "",
                "servico": d.get("service") or ""}


class CEPArquivo(CEPBrasilAPI):
    """Respostas de CEP gravadas, sem rede."""
    def __init__(self, pasta):
        self.cache = Path(pasta)

    _get = FonteArquivo._get


class MunicipiosIBGE:
    """Municípios do IBGE embutidos em dados/municipios.txt.gz (funciona offline); nome(uf, cidade) devolve a grafia oficial ou None."""
    arquivo = Path(__file__).with_name("dados") / "municipios.txt.gz"
    _mapa = None

    def carregar(self):
        from .texto import normalizar
        if MunicipiosIBGE._mapa is None:
            with gzip.open(self.arquivo, "rt", encoding="utf-8") as f:
                pares = [linha.rstrip("\n").split(";", 1) for linha in f if ";" in linha]
            MunicipiosIBGE._mapa = {(uf, normalizar(nome, "cidade")): nome for uf, nome in pares}
        return MunicipiosIBGE._mapa

    def nome(self, uf, cidade):
        from .texto import normalizar
        return self.carregar().get((str(uf or "").upper().strip(), normalizar(cidade, "cidade")))


ARQUIVOS_DO_MES = [f"{tipo}{i}.zip" for tipo in ("Estabelecimentos", "Empresas") for i in range(10)] + ["Municipios.zip"]


def base_incompleta(pasta):
    """Frase para a pasta do mês sem todos os arquivos, ou None se ela está completa."""
    faltam = [n for n in ARQUIVOS_DO_MES if not (Path(pasta) / n).exists()]
    if not faltam:
        return None
    if len(faltam) == len(ARQUIVOS_DO_MES):
        return "Ainda não há dados baixados. Clique em Baixar dados ou escolha a pasta."
    return (f"A base em {pasta} está incompleta: faltam {len(faltam)} arquivos ({', '.join(faltam[:3])}"
            f"{'...' if len(faltam) > 3 else ''}). Clique em Baixar dados para completar.")

SITUACOES = {"01": "NULA", "02": "ATIVA", "03": "SUSPENSA", "04": "INAPTA", "08": "BAIXADA"}


class FonteBaseLocal:
    """Base mensal de CNPJ da Receita, lida dos .zip de uma pasta (ex.: base_receita/2026-11)."""
    nome = "Receita Federal (base mensal)"
    rotulo = "Arquivo"

    def __init__(self, pasta, pasta_cache="cache"):
        self.pasta = Path(pasta)
        self.mes = self.pasta.name if re.fullmatch(r"\d{4}-\d{2}", self.pasta.name) else "mês não identificado"
        self.arquivo = Path(pasta_cache) / f"base_local_{self.pasta.name}.json"
        self._dados = json.loads(self.arquivo.read_text(encoding="utf-8")) if self.arquivo.exists() else {}

    def faltando(self):
        """Arquivos do mês ausentes da pasta (base incompleta faz CNPJ existente aparecer como não encontrado)."""
        return [n for n in ARQUIVOS_DO_MES if not (self.pasta / n).exists()]

    def preparar(self, cnpjs, progresso=None):
        estabelecimentos = sorted(self.pasta.glob("Estabelecimentos*.zip"))
        empresas = sorted(self.pasta.glob("Empresas*.zip"))
        arquivos = sorted(f"{z.name}:{z.stat().st_size}" for z in estabelecimentos + empresas)
        if self._dados.get("_zips") != arquivos:
            self._dados = {c: d for c, d in self._dados.items() if d is not None and c != "_zips"}
        faltam = {c for c in cnpjs if c not in self._dados}
        if not faltam:
            return
        if self.faltando():
            raise FileNotFoundError(base_incompleta(self.pasta))
        municipios = {l[0]: l[1] for l in self._linhas(self.pasta / "Municipios.zip")}
        total, feitos = len(estabelecimentos) + len(empresas), 0
        achados = {}
        for z in estabelecimentos:
            for l in self._linhas(z, {c[:8] for c in faltam}):
                if l[0] + l[1] + l[2] in faltam:
                    achados[l[0] + l[1] + l[2]] = l
            feitos += 1
            if progresso:
                progresso(feitos, total, "Base da Receita")
        razoes = {}
        for z in empresas:
            for l in self._linhas(z, {c[:8] for c in achados}):
                razoes[l[0]] = l[1]
            feitos += 1
            if progresso:
                progresso(feitos, total, "Base da Receita")
        self._dados["_zips"] = arquivos
        for c in faltam:
            self._dados[c] = self._registro(achados[c], razoes.get(c[:8], ""), municipios) if c in achados else None
        self.arquivo.parent.mkdir(parents=True, exist_ok=True)
        self.arquivo.write_text(json.dumps(self._dados, ensure_ascii=False), encoding="utf-8")

    @staticmethod
    def _linhas(arquivo_zip, basicos=None):
        """Linhas do CSV cujo CNPJ básico (8 dígitos) está em `basicos` (None = todas)."""
        filtro = {b.encode() for b in basicos} if basicos is not None else None
        with zipfile.ZipFile(arquivo_zip) as z, z.open(z.namelist()[0]) as f:
            for bruta in f:
                if filtro is None or bruta[1:9] in filtro:
                    yield next(csv.reader([bruta.decode("latin-1")], delimiter=";"))

    @staticmethod
    def _registro(l, razao, municipios):
        tipo, logr = l[13].strip(), l[14].strip()
        tels = [d + t for d, t in ((l[21], l[22]), (l[23], l[24])) if t.strip()]
        return {"situacao": SITUACOES.get(l[5], l[5]), "razao_social": razao, "nome_fantasia": l[4],
                "rua": f"{tipo} {logr}".strip() if tipo and not logr.upper().startswith(tipo.upper()) else logr,
                "numero": l[15], "bairro": l[17], "cidade": municipios.get(l[20], ""), "cep": l[18],
                "uf": l[19], "telefones": tels, "email": l[27].strip().lower()}

    def buscar(self, cnpj):
        if cnpj not in self._dados:
            return Consulta(cnpj, "erro", fonte=self.nome, erro="a base local não foi lida para este CNPJ")
        d = self._dados[cnpj]
        if d is None:
            return Consulta(cnpj, "nao_encontrado", fonte=self.nome, data_consulta=self.mes)
        dados = {c: d.get(c, "") for c in CAMPOS if c != "telefone"}
        dados["telefone"] = d["telefones"][0] if d["telefones"] else ""
        return Consulta(cnpj, "ok", dados=dados, telefones=d["telefones"], situacao=d["situacao"],
                        fonte=self.nome, data_consulta=self.mes)


class FontePlanilha:
    """Planilha de referência (.xlsx, .xlsm ou .csv) com o cadastro de confiança; CNPJ obrigatório."""

    def __init__(self, caminho):
        from .colunas import detectar
        from .documentos import limpar_cnpj
        from .planilha import abrir_planilha, como_texto
        from .texto import normalizar
        self.caminho = Path(caminho)
        if not self.caminho.is_file():
            raise ValueError(f"Planilha de referência não encontrada: {self.caminho}")
        self.nome = f"planilha de referência {self.caminho.name}"
        self.referencia = True
        self.rotulo = "Planilha"
        wb = abrir_planilha(self.caminho)
        aba, linha_cab, primeira, col = detectar(wb)
        if "cnpj" not in col:
            raise ValueError(f"A planilha de referência {self.caminho.name} não tem uma coluna de CNPJ reconhecível.")
        ws = wb[aba]
        situacao = next((c.column for c in ws[linha_cab] if "SITUACAO" in normalizar(c.value)), None)
        self._dados = {}
        for r in range(primeira, ws.max_row + 1):
            cnpj = limpar_cnpj(ws.cell(r, col["cnpj"]).value)
            if cnpj.strip("0"):
                d = {c: (como_texto(ws.cell(r, col[c]).value) or "").strip() if c in col else "" for c in CAMPOS}
                if d["cep"].isdigit() and len(d["cep"]) == 7:
                    d["cep"] = d["cep"].zfill(8)
                sit = normalizar(ws.cell(r, situacao).value) if situacao else ""
                self._dados.setdefault(cnpj, (d, sit.split()[0] if sit else "ATIVA"))

    def buscar(self, cnpj):
        if cnpj not in self._dados:
            return Consulta(cnpj, "nao_encontrado", fonte=self.nome)
        d, situacao = self._dados[cnpj]
        return Consulta(cnpj, "ok", dados=dict(d), telefones=[d["telefone"]] if d["telefone"] else [],
                        situacao=situacao, fonte=self.nome)
