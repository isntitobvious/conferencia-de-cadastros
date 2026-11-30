"""Tela da conferência, no navegador. Rode: python app.py"""
import atexit
import html
import http.client
import json
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

RAIZ = Path(__file__).resolve().parent
NECESSARIOS = ("baixar_base.py", "config.json", "web/index.html", "exemplo/planilha_exemplo.xlsx",
               "exemplo/respostas", "conferidor/dados/com_acento.txt.gz", "conferidor/dados/sem_acento.txt.gz",
               "conferidor/dados/municipios.txt.gz",
               *(f"conferidor/{m}.py" for m in ("__init__", "colunas", "conferencia", "config", "documentos",
                                                "endereco", "fontes", "padronizacao", "planilha", "texto")))


def conferir_instalacao():
    """Aborta com uma mensagem clara se falta arquivo do programa."""
    faltam = [p for p in NECESSARIOS if not (RAIZ / p).exists()]
    if faltam:
        raise SystemExit(f"Faltam arquivos do programa: {', '.join(faltam)}.\nO antivírus pode ter posto em "
                         "quarentena: restaure de lá, ou baixe o programa de novo e copie por cima da pasta "
                         "(os ajustes e o histórico ficam).")
    try:
        from openpyxl import load_workbook  # noqa: F401
    except ImportError:
        raise SystemExit("Falta terminar a instalação: rode instalar.bat (no Linux e no macOS, ./instalar.sh).")
    teste = RAIZ / ".teste_de_gravacao"
    try:
        teste.write_bytes(b"")
        teste.unlink()
    except OSError:
        raise SystemExit(f"A pasta {RAIZ} não aceita gravação, e o programa guarda nela o cache e o histórico.\n"
                         "Mova a pasta do programa para Documentos e abra de novo.")


conferir_instalacao()

from openpyxl.utils import get_column_letter  # noqa: E402

import baixar_base  # noqa: E402
from conferidor import config  # noqa: E402
from conferidor.colunas import descrever_colunas, detectar  # noqa: E402
from conferidor.conferencia import CAMPOS, Cancelado, conferir, contar_linhas  # noqa: E402
from conferidor.fontes import CEPArquivo, FonteArquivo, MunicipiosIBGE, base_incompleta  # noqa: E402
from conferidor.planilha import FORMATOS, abrir_planilha, formato_nao_aceito, gravar_relatorio  # noqa: E402

TAMANHO_MAXIMO = 100 * 1024 * 1024
PORTA = 8501
REPOSITORIO = "https://github.com/isntitobvious/conferencia-de-cadastros"
DESATUALIZADA = "A tela está desatualizada em relação ao programa. Recarregue a página (Ctrl+F5) e tente de novo."
HISTORICO = 30


JANELA_DE_ESCOLHA = """
import sys, tkinter
from tkinter import filedialog
raiz = tkinter.Tk()
raiz.withdraw()
raiz.attributes("-topmost", True)
if sys.argv[1] == "pasta":
    print(filedialog.askdirectory(parent=raiz, title="Pasta dos dados") or "")
else:
    print(filedialog.askopenfilename(parent=raiz, title="Planilha de referência",
                                     filetypes=[("Planilhas", "*.xlsx *.xlsm *.csv")]) or "")
"""


def escolher_caminho(tipo):
    """Escolhe pasta ou planilha; devolve o caminho ou "" se cancelou. Processo à parte: o tkinter exige a thread principal."""
    try:
        r = subprocess.run([sys.executable, "-c", JANELA_DE_ESCOLHA, tipo], capture_output=True, text=True,
                           encoding="utf-8", timeout=600)
    except (OSError, subprocess.TimeoutExpired):
        r = None
    if r is None or r.returncode != 0:
        raise ErroDeUso("Não deu para abrir a janela de escolha neste computador. Ponha o caminho no "
                        "config.local.json, como explica a referência, e abra o programa de novo.")
    return r.stdout.strip()


class ErroDeUso(Exception):
    """Erro causado pelo que a pessoa fez; a mensagem vai para a tela como está."""


def curto(texto, n):
    texto = " ".join(str(texto or "").split())
    return texto if len(texto) <= n else texto[:n - 1] + "…"


class Sessao:
    """Uma planilha e uma conferência por vez: a tela roda no computador de quem usa."""

    def __init__(self, fontes, cfg=None, caminho_config=None, historico=None):
        self.fontes = fontes
        self.cfg = cfg or config.carregar(Path(tempfile.gettempdir()) / "conferencia-sem-config" / "config.json")
        self.caminho_config = caminho_config
        self.fonte_fixa = cfg is None
        self.baixa = {"status": "livre"}
        self.fontes_reais = None
        self.pasta = Path(tempfile.mkdtemp(prefix="conferencia-"))
        atexit.register(shutil.rmtree, self.pasta, True)
        self.historico = Path(historico) if historico else self.pasta / "historico"
        self.entrada = self.saida = None
        self.aba, self.linha_cab, self.primeira, self.colunas = None, 1, 2, {}
        self.max_coluna = 0
        self.job = {"status": "livre"}
        self._trava = threading.Lock()
        self._cancelar = self._thread = None

    @property
    def exemplo(self):
        return self.fontes_reais is not None

    def sair_do_exemplo(self):
        if self.exemplo:
            self.fontes, self.fontes_reais = self.fontes_reais, None

    def abrir_exemplo(self):
        """A planilha de exemplo com as respostas gravadas: não usa internet nem mexe nos ajustes."""
        dados = (RAIZ / "exemplo" / "planilha_exemplo.xlsx").read_bytes()
        descricao = self.abrir("planilha_exemplo.xlsx", dados)
        self.fontes_reais, self.fontes = self.fontes, fontes_do_exemplo()
        return {**descricao, "exemplo": True}

    def abrir(self, nome, dados, aba=None):
        nome = Path(nome or "planilha.xlsx").name
        if self.job["status"] == "rodando":
            raise ErroDeUso("Espere a conferência atual terminar.")
        if not (aba is not None and self.entrada is not None and nome == self.entrada.name):
            self.sair_do_exemplo()
        if Path(nome).suffix.lower() not in FORMATOS:
            raise ErroDeUso(formato_nao_aceito(Path(nome).suffix))
        if not dados:
            raise ErroDeUso("O arquivo está vazio. Abra no Excel, confira se tem dados e salve de novo.")
        candidato = self.pasta / "enviado" / nome
        candidato.parent.mkdir(exist_ok=True)
        candidato.write_bytes(dados)
        try:
            wb = abrir_planilha(candidato)
        except Exception:
            raise ErroDeUso("Não consegui abrir o arquivo. Salve como .xlsx no Excel e tente de novo."
                            " Se ele tem senha, tire a senha no Excel; se não abre nem no Excel, peça o arquivo de novo.") from None
        if aba is not None and aba not in wb.sheetnames:
            raise ErroDeUso(f"A planilha não tem a aba '{aba}'.")
        folha = wb[aba] if aba is not None else wb.worksheets[0]
        if not any(v not in (None, "") for linha in folha.iter_rows(values_only=True) for v in linha):
            raise ErroDeUso("A planilha não tem linhas para conferir.")
        detectado = detectar(wb, aba)
        entrada = self.pasta / nome
        shutil.move(candidato, entrada)
        self.entrada, self.saida = entrada, None
        self.aba, self.linha_cab, self.primeira, self.colunas = detectado
        self.max_coluna = wb[self.aba].max_column
        self.job = {"status": "livre"}
        return self.descricao(wb[self.aba])

    def descricao(self, ws):
        desc = {d["numero"]: d for d in descrever_colunas(ws, self.linha_cab, self.primeira)}
        campos = [{"campo": nome, "coluna": get_column_letter(self.colunas[c]),
                   "cabecalho": curto(desc[self.colunas[c]]["cabecalho"], 50),
                   "exemplo": curto(" ".join(desc[self.colunas[c]]["exemplos"][:1]), 30)}
                  for c, nome in CAMPOS.items() if c in self.colunas and self.colunas[c] in desc]
        todos = [{"chave": c, "campo": nome, "numero": self.colunas.get(c),
                  "exemplo": curto(" ".join(desc[self.colunas[c]]["exemplos"][:1]), 30) if self.colunas.get(c) in desc else ""}
                 for c, nome in CAMPOS.items() if c != "funcao_parceiro" or c in self.colunas]
        return {"nome": self.entrada.name, "abas": ws.parent.sheetnames, "aba": self.aba, "fonte": self.nome_da_fonte(),
                "todos": todos,
                **dict(zip(("linhas", "ignoradas"), contar_linhas(ws, self.colunas, self.linha_cab, self.primeira))),
                "linha_cabecalho": self.linha_cab,
                "primeira_linha": self.primeira, "campos": campos,
                "coluna_cnpj": get_column_letter(self.colunas["cnpj"]) if "cnpj" in self.colunas else None,
                "colunas": [{"numero": n, "texto": " - ".join(p for p in (
                    d["letra"], curto(d["cabecalho"], 40), curto(" ".join(d["exemplos"][:1]), 24)) if p)}
                    for n, d in desc.items()]}

    def escolher_cnpj(self, numero):
        self.definir_coluna("cnpj", numero)

    def definir_coluna(self, campo, numero):
        """Liga uma coluna a um campo (numero vazio: o campo não está na planilha); uma coluna serve a um campo só."""
        if self.entrada is None:
            raise ErroDeUso("Envie a planilha primeiro.")
        if self.job["status"] == "rodando":
            raise ErroDeUso("Espere a conferência atual terminar.")
        if campo not in CAMPOS:
            raise ErroDeUso("Campo inválido.")
        if numero in (None, "", 0):
            if campo == "cnpj":
                raise ErroDeUso("A coluna do CNPJ é obrigatória.")
            self.colunas.pop(campo, None)
        else:
            try:
                numero = int(numero)
            except (TypeError, ValueError):
                raise ErroDeUso("Coluna inválida.") from None
            if not 1 <= numero <= self.max_coluna:
                raise ErroDeUso("Coluna inválida.")
            if campo != "cnpj" and self.colunas.get("cnpj") == numero:
                raise ErroDeUso(f"A coluna {get_column_letter(numero)} é a do CNPJ. Escolha outra.")
            self.colunas = {c: n for c, n in self.colunas.items() if n != numero}
            self.colunas[campo] = numero
        return self.descricao(abrir_planilha(self.entrada)[self.aba])

    def iniciar(self):
        with self._trava:
            if self.entrada is None:
                raise ErroDeUso("Envie a planilha primeiro.")
            if "cnpj" not in self.colunas:
                raise ErroDeUso("Escolha a coluna do CNPJ.")
            if self.job["status"] == "rodando":
                return
            if not contar_linhas(abrir_planilha(self.entrada)[self.aba], self.colunas, self.linha_cab, self.primeira)[0]:
                raise ErroDeUso("A planilha não tem linhas para conferir.")
            if self.caminho_config and not self.exemplo:
                try:
                    self.cfg = config.carregar(self.caminho_config)
                    self.fontes = config.montar_fontes(self.cfg)
                except ValueError as e:
                    raise ErroDeUso(str(e)) from None
            self.saida = self.pasta / f"{self.entrada.stem}_conferida.xlsx"
            etapas = (["Base da Receita"] if hasattr(self.fontes.cnpj, "preparar") else []) + ["CNPJs"] \
                + (["CEPs"] if self.fontes.cep and "cep" in self.colunas else [])
            self.job = {"status": "rodando", "feitos": 0, "total": 0, "etapa": "Lendo a planilha", "fracao": 0,
                        "etapas": etapas}
            self._cancelar = threading.Event()
            for f in (self.fontes.cnpj, self.fontes.cep):
                if hasattr(f, "parar"):
                    f.parar = self._cancelar
            self._thread = threading.Thread(target=self._rodar, args=(self.job, self._cancelar), daemon=True)
        self._thread.start()

    def cancelar(self):
        """Para a conferência, joga fora o que ela tinha feito e solta a planilha."""
        with self._trava:
            if self.job["status"] != "rodando":
                return
            self._cancelar.set()
            self.job = {"status": "livre"}
        self._thread.join(5)
        for arquivo in (self.saida, self.saida.with_name(f"{self.entrada.stem}_relatorio.xlsx"), self.entrada):
            arquivo.unlink(missing_ok=True)
        self.entrada = self.saida = None
        self.sair_do_exemplo()

    def _rodar(self, job, cancelar):
        def progresso(feitos, total, etapa):
            etapas = job["etapas"]
            fracao = (etapas.index(etapa) + feitos / max(total, 1)) / len(etapas) if etapa in etapas else 0
            job.update(feitos=feitos, total=total, etapa=etapa, fracao=max(fracao, job["fracao"]))

        try:
            r = conferir(self.entrada, self.saida, self.colunas, self.fontes.cnpj, aba=self.aba,
                         linha_cabecalho=self.linha_cab, primeira_linha=self.primeira, fonte_cep=self.fontes.cep,
                         fonte_municipios=self.fontes.municipios, progresso=progresso, cancelar=cancelar,
                         **config.estilo(self.cfg))
            if cancelar.is_set():
                return
            gravar_relatorio(self.saida.with_name(f"{self.entrada.stem}_relatorio.xlsx"), r["mudou"], r["manual"])
            try:
                if not self.exemplo:
                    self.guardar_no_historico(r)
            except OSError:
                pass
            if not cancelar.is_set():
                self.job = {"status": "pronto", "resumo": r}
        except Cancelado:
            pass
        except Exception as e:
            if not cancelar.is_set():
                self.job = {"status": "erro", "erro": str(e) if isinstance(e, FileNotFoundError) else f"A conferência parou: {e}"}

    def regras(self):
        """Texto curto das regras em uso, para a tela e o histórico."""
        f = self.cfg["formatos"]
        partes = ["abreviado" if self.cfg["abreviar"] else "por extenso",
                  "nome atualizado" if self.cfg.get("atualizar_nome") and self.cfg["fonte"] != "nenhuma" else "nome mantido",
                  "CNPJ com pontuação" if f["cnpj"] == "pontuado" else "CNPJ só números",
                  "CEP com hífen" if f["cep"] == "hifen" else "CEP só números",
                  "telefone com pontuação" if f["telefone"] == "pontuado" else "telefone só números"]
        for campo, n in self.cfg["limite"].items():
            if n:
                partes.append(f"avisar {campo} com mais de {n} letras")
        texto = ", ".join(partes)
        return texto[:1].upper() + texto[1:]

    def origem(self):
        if self.fonte_fixa or self.exemplo:
            return "Exemplo"
        return {"api": "API", "base_local": "Arquivo", "planilha": "Planilha", "nenhuma": "Só padronizar"}.get(
            self.cfg["fonte"], getattr(self.fontes.cnpj, "nome", self.cfg["fonte"]))

    def guardar_no_historico(self, r):
        agora = datetime.now()
        pasta = self.historico / f"{agora:%Y%m%d_%H%M%S_%f}"
        pasta.mkdir(parents=True)
        shutil.copy2(self.saida, pasta / self.saida.name)
        relatorio = self.saida.with_name(f"{self.entrada.stem}_relatorio.xlsx")
        shutil.copy2(relatorio, pasta / relatorio.name)
        resumo = {"data": agora.isoformat(timespec="seconds"), "arquivo": self.entrada.name, "linhas": r["linhas"],
                  "mudaram": r["linhas_alteradas"], "conferir": r["conferir_na_mao"], "origem": self.origem(),
                  "regras": self.regras(), "planilha": self.saida.name, "relatorio": relatorio.name}
        (pasta / "resumo.json").write_text(json.dumps(resumo, ensure_ascii=False, indent=1), encoding="utf-8")
        for velha in sorted(p for p in self.historico.iterdir() if p.is_dir())[:-HISTORICO]:
            shutil.rmtree(velha, ignore_errors=True)

    def listar_historico(self):
        if not self.historico.exists():
            return []
        itens = []
        for p in sorted((p for p in self.historico.iterdir() if (p / "resumo.json").exists()), reverse=True):
            try:
                itens.append({"id": p.name, **json.loads((p / "resumo.json").read_text(encoding="utf-8"))})
            except (OSError, ValueError):
                continue
        return itens

    def arquivo_do_historico(self, ident, tipo):
        """Caminho da planilha ou do relatório de uma conferência guardada, ou None."""
        if not re.fullmatch(r"\d{8}_\d{6}_\d{6}", ident or "") or tipo not in ("planilha", "relatorio"):
            return None
        resumo = self.historico / ident / "resumo.json"
        if not resumo.exists():
            return None
        nome = Path(json.loads(resumo.read_text(encoding="utf-8"))[tipo]).name
        caminho = self.historico / ident / nome
        return caminho if caminho.exists() else None

    def nome_da_fonte(self):
        cnpj = self.fontes.cnpj
        if self.fonte_fixa:
            return getattr(cnpj, "nome", "fonte")
        if hasattr(cnpj, "caminho"):
            return f"Planilha de referência {cnpj.caminho.name}"
        if hasattr(cnpj, "mes"):
            faltam = len(cnpj.faltando())
            if faltam == 21:
                return "Base mensal da Receita (nenhum mês baixado)"
            return f"Base mensal da Receita, mês {cnpj.mes}" + (f" (incompleta: faltam {faltam} arquivos)" if faltam else "")
        if self.cfg["fonte"] == "nenhuma":
            return "Só padronizar"
        if self.cfg["fonte"] != "api":
            return getattr(cnpj, "nome", self.cfg["fonte"])
        return "BrasilAPI, pela internet"

    def ajustes(self):
        cfg = self.cfg
        return {"fonte": cfg["fonte"], "fonte_fixa": self.fonte_fixa, "nome_fonte": self.nome_da_fonte(),
                "origem": self.origem(), "regras": self.regras(), "repositorio": REPOSITORIO,
                "base_local": str(cfg["base_local"]), "planilha_referencia": str(cfg.get("planilha_referencia") or ""),
                "abreviar": bool(cfg["abreviar"]), "atualizar_nome": bool(cfg.get("atualizar_nome")),
                "limite": cfg["limite"],
                "formatos": cfg["formatos"], "baixa": self.baixa}

    def salvar_ajustes(self, novos):
        if self.job["status"] == "rodando":
            raise ErroDeUso("Espere a conferência atual terminar.")
        if not isinstance(novos, dict):
            raise ErroDeUso("Ajustes inválidos.")
        mudancas = {}
        if "abreviar" in novos:
            mudancas["abreviar"] = bool(novos["abreviar"])
        if "atualizar_nome" in novos:
            mudancas["atualizar_nome"] = bool(novos["atualizar_nome"])
        if "limite" in novos:
            valor = novos["limite"]
            if isinstance(valor, dict):
                valor = {c: None if v in (None, "", 0) else v for c, v in valor.items()}
                valor = {**self.cfg["limite"], **valor}
            try:
                mudancas["limite"] = config.limites(valor)
            except ValueError:
                raise ErroDeUso("O limite de caracteres precisa ser um número de 1 a 999, ou ficar vazio.") from None
        if isinstance(novos.get("formatos"), dict):
            formatos = dict(self.cfg["formatos"])
            for campo, valor in novos["formatos"].items():
                if valor not in config.OPCOES_FORMATO.get(campo, ()):
                    raise ErroDeUso("Formato inválido.")
                formatos[campo] = valor
            mudancas["formatos"] = formatos
        if not self.fonte_fixa and "fonte" in novos:
            if novos["fonte"] not in ("api", "base_local", "planilha", "nenhuma", self.cfg["fonte"]):
                raise ErroDeUso("Fonte inválida.")
            mudancas["fonte"] = novos["fonte"]
            pasta_cfg = Path(self.caminho_config).resolve().parent if self.caminho_config else config.RAIZ
            for chave in ("base_local", "planilha_referencia"):
                if str(novos.get(chave) or "").strip():
                    caminho = Path(str(novos[chave]).strip()).expanduser().resolve()
                    try:
                        mudancas[chave] = str(caminho.relative_to(pasta_cfg))
                    except ValueError:
                        mudancas[chave] = str(caminho)
        cfg = {**self.cfg, **mudancas}
        for chave in ("base_local", "planilha_referencia"):
            if chave in mudancas:
                cfg[chave] = ((Path(self.caminho_config).resolve().parent if self.caminho_config else config.RAIZ) / mudancas[chave]).resolve()
        if cfg["fonte"] == "base_local" and (erro := base_incompleta(config.pasta_do_mes(cfg["base_local"]))):
            raise ErroDeUso(erro)
        if not self.fonte_fixa:
            try:
                self.fontes = config.montar_fontes(cfg)
            except (ValueError, OSError) as e:
                raise ErroDeUso(str(e)) from None
        self.sair_do_exemplo()
        self.cfg = cfg
        if self.caminho_config:
            config.salvar(mudancas, self.caminho_config)
        return self.ajustes()

    def baixar_base(self):
        if self.fonte_fixa:
            raise ErroDeUso("No modo de exemplo a fonte não muda.")
        if self.baixa["status"] == "rodando":
            return
        self.baixa = {"status": "rodando", "feitos": 0, "total": 0, "mes": ""}

        def progresso(feitos, total, mes):
            self.baixa.update(feitos=feitos, total=total, mes=mes)

        def rodar():
            try:
                baixar_base.baixar_mes(self.cfg["base_local"], progresso=progresso)
                self.baixa = {"status": "pronto", "mes": self.baixa["mes"]}
                if self.cfg["fonte"] == "base_local" and self.job["status"] != "rodando":
                    self.fontes = config.montar_fontes(self.cfg)
            except (ConnectionError, TimeoutError, baixar_base.urllib.error.URLError):
                self.baixa = {"status": "erro", "erro": baixar_base.SEM_CONEXAO}
            except Exception as e:
                self.baixa = {"status": "erro", "erro": f"O download parou: {e}. Tente de novo: ele continua de onde parou."}

        threading.Thread(target=rodar, daemon=True).start()

    def resultado(self):
        r = self.job["resumo"]
        limpar = lambda linhas: [["" if v is None else v for v in linha] for linha in linhas]  # noqa: E731
        return {"nome": self.entrada.name, "linhas": r["linhas"], "sem_consulta": r["sem_consulta"], "alteradas": r["linhas_alteradas"],
                "conferir": r["conferir_na_mao"], "fonte": r["fonte"], "exemplo": self.exemplo,
                "aviso": r.get("aviso", ""),
                "mudou": limpar(r["mudou"]), "manual": limpar(r["manual"])}


PAGINAS_DE_AJUDA = {"/ajuda": "README.md", "/ajuda/tutorial": "docs/tutorial.md", "/ajuda/guias": "docs/guias.md",
                    "/ajuda/referencia": "docs/referencia.md", "/ajuda/como-funciona": "docs/como-funciona.md"}
LINKS_DE_AJUDA = {Path(arq).name: rota for rota, arq in PAGINAS_DE_AJUDA.items()} | {"LICENSE": "/ajuda/licenca"}


def _link_de_ajuda(destino):
    """'docs/guias.md#baixar' ou '../README.md#instalar' -> rota da página de ajuda, com a âncora."""
    caminho, _, ancora = destino.partition("#")
    rota = LINKS_DE_AJUDA.get(Path(caminho).name) if caminho else ""
    return destino if rota is None else rota + (f"#{ancora}" if ancora else "")


def _ancora(titulo):
    """Mesma âncora que o GitHub gera: minúsculas, sem pontuação, espaços viram hífen."""
    return re.sub(r"[^\w\- ]", "", titulo.lower()).replace(" ", "-")


def _em_linha(texto):
    t = html.escape(texto, quote=False)
    t = re.sub(r"`([^`]+)`", r"<code>\1</code>", t)
    t = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", t)
    t = re.sub(r"!\[([^\]]*)\]\((?:docs/)?(imagens/[\w.-]+\.png)\)", r'<img alt="\1" src="/docs/\2">', t)
    t = re.sub(r"!\[([^\]]*)\]\((https://img\.shields\.io/[^)]+)\)", r'<img alt="\1" src="\2">', t)
    t = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", lambda m: f'<a href="{_link_de_ajuda(m[2])}">{m[1]}</a>', t)
    return re.sub(r"&lt;(https?://[^&]+)&gt;", r'<a href="\1">\1</a>', t)


def markdown_para_html(texto):
    """Só o que a documentação usa: títulos, parágrafos, listas, tabelas, blocos de código, negrito, links e imagens."""
    saida, bloco, lista, tabela = [], None, False, []

    def fechar():
        nonlocal lista, tabela
        if lista:
            saida.append(f"</{lista}>")
            lista = False
        if tabela:
            linhas = [[c.strip() for c in l.strip("|").split("|")] for l in tabela if not re.fullmatch(r"[|\s:-]+", l)]
            cab = "".join(f"<th>{_em_linha(c)}</th>" for c in linhas[0])
            corpo = "".join("<tr>" + "".join(f"<td>{_em_linha(c)}</td>" for c in l) + "</tr>" for l in linhas[1:])
            saida.append(f"<table><thead><tr>{cab}</tr></thead><tbody>{corpo}</tbody></table>")
            tabela = []

    for linha in texto.splitlines():
        if bloco is None and "badge" in linha and linha.lstrip().startswith(("![", "[![")):
            continue
        if bloco is not None:
            if linha.strip().startswith("```"):
                saida.append(f"<pre>{html.escape(chr(10).join(bloco))}</pre>")
                bloco = None
            else:
                bloco.append(linha)
            continue
        if linha.strip().startswith("```"):
            fechar()
            bloco = []
        elif linha.startswith("|"):
            tabela.append(linha)
        elif m := re.match(r"(#{1,4}) (.*)", linha):
            fechar()
            saida.append(f'<h{len(m[1])} id="{_ancora(m[2])}">{_em_linha(m[2])}</h{len(m[1])}>')
        elif m := re.match(r"\s*(-|\d+\.) (.*)", linha):
            tipo = "ul" if m[1] == "-" else "ol"
            if tabela or lista not in (False, tipo):
                fechar()
            if not lista:
                saida.append(f"<{tipo}>")
                lista = tipo
            saida.append(f"<li>{_em_linha(m[2])}")
        elif not linha.strip():
            fechar()
            saida.append("")
        elif lista and linha.startswith("  "):
            saida.append(" " + _em_linha(linha.strip()))
        else:
            if tabela:
                fechar()
            if saida and saida[-1].startswith("<p>") and not saida[-1].endswith("</p>"):
                saida[-1] += " " + _em_linha(linha.strip())
            else:
                fechar()
                saida.append("<p>" + _em_linha(linha.strip()))
    fechar()
    return "\n".join(l + "</p>" if l.startswith("<p>") else l for l in saida if l)


def pagina_de_ajuda(rota):
    if rota == "/ajuda/licenca":
        corpo = f"<pre>{html.escape((RAIZ / 'LICENSE').read_text(encoding='utf-8'))}</pre>"
    else:
        corpo = markdown_para_html((RAIZ / PAGINAS_DE_AJUDA[rota]).read_text(encoding="utf-8"))
    estilo = (":root{color-scheme:light dark}body{max-width:760px;margin:0 auto;padding:24px 20px 48px;"
              "font:15px/1.6 system-ui,'Segoe UI',sans-serif}img{max-width:100%;border:1px solid #8884;border-radius:8px}"
              "pre{padding:10px 12px;border:1px solid #8884;border-radius:8px;overflow:auto}code,pre{font-size:13px}"
              "table{border-collapse:collapse;width:100%;font-size:14px}th,td{text-align:left;padding:6px 8px;"
              "border-bottom:1px solid #8884;vertical-align:top}a{color:inherit}")
    return (f'<!doctype html><html lang="pt-BR"><meta charset="utf-8"><meta name="viewport" '
            f'content="width=device-width,initial-scale=1"><title>Ajuda</title><style>{estilo}</style>'
            f'<p><a href="/">Voltar</a></p>{corpo}</html>').encode("utf-8")


def criar_servidor(fontes, porta=PORTA, cfg=None, caminho_config=None, historico=None):
    sessao = Sessao(fontes, cfg, caminho_config, historico)

    class Tratador(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def _enviar(self, corpo, tipo, status=200, extra=None):
            self.send_response(status)
            self.send_header("Content-Type", tipo)
            self.send_header("Content-Length", str(len(corpo)))
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            self.wfile.write(corpo)

        def _json(self, dados, status=200):
            self._enviar(json.dumps(dados, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8", status)

        def _arquivo(self, caminho):
            self._enviar(caminho.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         extra={"Content-Disposition": f'attachment; filename="{caminho.name}"'})

        def _de_fora(self):
            """Pedido que não veio desta tela (outro site aberto no navegador): recusado."""
            porta = self.server.server_address[1]
            locais = {f"localhost:{porta}", f"127.0.0.1:{porta}"}
            origem = self.headers.get("Origin")
            if self.headers.get("Host") not in locais or (origem and origem.split("//")[-1] not in locais):
                self._json({"erro": "Pedido recusado."}, 403)
                return True
            return False

        def do_GET(self):
            if self._de_fora():
                return
            rota = urlparse(self.path).path
            pronto = sessao.job["status"] == "pronto"
            if rota == "/":
                inicial = json.dumps(sessao.ajustes(), ensure_ascii=False).replace("</", "<\\/")
                pagina = (RAIZ / "web" / "index.html").read_text(encoding="utf-8").replace("/*AJUSTES*/null", inicial)
                self._enviar(pagina.encode("utf-8"), "text/html; charset=utf-8")
            elif rota == "/api/historico":
                self._json(sessao.listar_historico())
            elif m := re.fullmatch(r"/api/historico/([\w]+)/(planilha|relatorio)", rota):
                caminho = sessao.arquivo_do_historico(m[1], m[2])
                if caminho:
                    self._arquivo(caminho)
                else:
                    self._json({"erro": "Essa conferência não está mais no histórico (ficam as últimas 30)."}, 404)
            elif rota in PAGINAS_DE_AJUDA or rota == "/ajuda/licenca":
                self._enviar(pagina_de_ajuda(rota), "text/html; charset=utf-8")
            elif re.fullmatch(r"/docs/imagens/[\w-]+\.png", rota) and (RAIZ / rota.lstrip("/")).exists():
                self._enviar((RAIZ / rota.lstrip("/")).read_bytes(), "image/png")
            elif rota == "/api/ajustes":
                self._json(sessao.ajustes())
            elif rota == "/api/andamento":
                self._json({k: v for k, v in sessao.job.items() if k != "resumo"})
            elif rota in ("/api/resultado", "/api/baixar", "/api/relatorio") and not pronto:
                self._json({"erro": "Ainda não há resultado: confira a planilha primeiro."}, 409)
            elif rota == "/api/resultado":
                self._json(sessao.resultado())
            elif rota == "/api/baixar":
                self._arquivo(sessao.saida)
            elif rota == "/api/relatorio":
                self._arquivo(sessao.saida.with_name(f"{sessao.entrada.stem}_relatorio.xlsx"))
            else:
                self._json({"erro": DESATUALIZADA}, 404)

        def do_POST(self):
            if self._de_fora():
                return
            url = urlparse(self.path)
            q = {k: v[0] for k, v in parse_qs(url.query).items()}
            try:
                tamanho = int(self.headers.get("Content-Length") or 0)
                if tamanho < 0:
                    raise ValueError
                if tamanho > TAMANHO_MAXIMO:
                    raise ErroDeUso("Arquivo grande demais (mais de 100 MB).")
                corpo = self.rfile.read(tamanho)
                if url.path == "/api/planilha":
                    self._json(sessao.abrir(q.get("nome"), corpo, q.get("aba")))
                elif url.path == "/api/exemplo":
                    self._json(sessao.abrir_exemplo())
                elif url.path == "/api/sair-do-exemplo":
                    sessao.sair_do_exemplo()
                    self._json(sessao.ajustes())
                elif url.path == "/api/colunas":
                    pedido = json.loads(corpo or b"{}")
                    self._json(sessao.definir_coluna(pedido.get("campo"), pedido.get("coluna")))
                elif url.path == "/api/cnpj":
                    sessao.escolher_cnpj(json.loads(corpo or b"{}").get("coluna"))
                    self._json({"ok": True})
                elif url.path == "/api/ajustes":
                    self._json(sessao.salvar_ajustes(json.loads(corpo or b"{}")))
                elif url.path == "/api/escolher":
                    tipo = json.loads(corpo or b"{}").get("tipo")
                    if tipo not in ("pasta", "planilha"):
                        raise ErroDeUso("Pedido inválido.")
                    self._json({"caminho": escolher_caminho(tipo)})
                elif url.path == "/api/baixar-base":
                    sessao.baixar_base()
                    self._json({"ok": True})
                elif url.path == "/api/conferir":
                    sessao.iniciar()
                    self._json({"ok": True})
                elif url.path == "/api/cancelar":
                    sessao.cancelar()
                    self._json({"ok": True})
                else:
                    self._json({"erro": DESATUALIZADA}, 404)
            except ErroDeUso as e:
                self._json({"erro": str(e)}, 400)
            except (ValueError, AttributeError, TypeError):
                self._json({"erro": "Pedido inválido."}, 400)
            except OSError as e:
                self._json({"erro": f"Não deu para gravar no computador: {e}"}, 500)

    return Servidor(("127.0.0.1", porta), Tratador)


class Servidor(ThreadingHTTPServer):
    allow_reuse_address = sys.platform != "win32"


def ja_aberta(porta):
    """Esta tela já responde nessa porta?"""
    try:
        c = http.client.HTTPConnection("127.0.0.1", porta, timeout=2)
        c.request("GET", "/", headers={"Host": f"localhost:{porta}"})
        return b"<title>Confer" in c.getresponse().read(4096)
    except (OSError, http.client.HTTPException):
        return False


def porta_livre(inicio, tentativas=20):
    """(porta, já_aberta): a porta com esta tela já aberta, ou a primeira livre a partir de `inicio`."""
    for porta in range(inicio, inicio + tentativas):
        if ja_aberta(porta):
            return porta, True
        with socket.socket() as s:
            try:
                s.bind(("127.0.0.1", porta))
                return porta, False
            except OSError:
                continue
    raise SystemExit(f"As portas {inicio} a {inicio + tentativas - 1} estão ocupadas por outros programas. "
                     f"Feche algum deles, ou abra com outra porta: abrir.bat --porta 9000")


def fontes_do_exemplo():
    """Respostas gravadas para a planilha de exemplo: dá para experimentar sem internet e sem dados reais."""
    respostas = RAIZ / "exemplo" / "respostas"
    fonte = FonteArquivo(respostas)
    fonte.rotulo = "Exemplo"
    return config.Fontes(fonte, CEPArquivo(respostas / "cep"), MunicipiosIBGE())


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser(description="Abre a tela da conferência no navegador.")
    p.add_argument("--exemplo", action="store_true", help="usa a planilha e as respostas de exemplo, sem internet")
    p.add_argument("--porta", type=int, default=PORTA, help=f"porta do endereço local (padrão: {PORTA})")
    p.add_argument("--sem-navegador", action="store_true", help="não abre o navegador sozinho")
    p.add_argument("--verificar", action="store_true", help="só confere a instalação e sai")
    a = p.parse_args()
    if a.verificar:
        sys.exit(0)
    a.porta, aberta = porta_livre(a.porta)
    if aberta:
        print(f"A tela já estava aberta em http://localhost:{a.porta}")
        if not a.sem_navegador:
            webbrowser.open(f"http://localhost:{a.porta}")
        sys.exit(0)
    try:
        if a.exemplo:
            servidor = criar_servidor(fontes_do_exemplo(), a.porta)
        else:
            cfg = config.carregar()
            servidor = criar_servidor(config.montar_fontes(cfg), a.porta, cfg=cfg,
                                      caminho_config=config.RAIZ / "config.json", historico=RAIZ / "historico")
    except ValueError as e:
        raise SystemExit(str(e))
    except OSError as e:
        raise SystemExit(f"Não deu para abrir a tela na porta {a.porta} ({e}). Abra de novo.")
    url = f"http://localhost:{servidor.server_address[1]}"
    print(f"Conferência de cadastros em {url} (Ctrl+C para fechar)")
    if not a.sem_navegador:
        webbrowser.open(url)
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass
