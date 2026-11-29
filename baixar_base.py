"""Baixa a base mensal de CNPJ da Receita Federal para usar como fonte local.

    python baixar_base.py              baixa o mês mais recente para base_receita/AAAA-MM
    python baixar_base.py 2026-10      baixa um mês específico
    python baixar_base.py --listar     só mostra os meses disponíveis

Baixa só o que a conferência usa: Estabelecimentos0-9, Empresas0-9 e Municipios (cerca de 7 GB).
Se parar no meio, rode de novo: arquivo já completo não é baixado outra vez.
"""
import argparse
import base64
import re
import sys
import urllib.error
import urllib.request
from pathlib import Path
from xml.etree import ElementTree

COMPARTILHAMENTO = "gn672Ad4CF8N6TK"
WEBDAV = "https://arquivos.receitafederal.gov.br/public.php/webdav/Dados/Cadastros/CNPJ/"
NECESSARIOS = re.compile(r"(Estabelecimentos\d|Empresas\d|Municipios)\.zip")
RAIZ = Path(__file__).resolve().parent
AUTORIZACAO = "Basic " + base64.b64encode(f"{COMPARTILHAMENTO}:".encode()).decode()


def _abrir(url, metodo="GET", cabecalhos=None, timeout=120):
    pedido = urllib.request.Request(url, method=metodo,
                                    headers={"Authorization": AUTORIZACAO, "User-Agent": "conferencia-de-cadastros",
                                             **(cabecalhos or {})})
    return urllib.request.urlopen(pedido, timeout=timeout)


def listar(caminho=""):
    """{nome: tamanho em bytes} de uma pasta do compartilhamento."""
    with _abrir(WEBDAV + caminho, "PROPFIND", {"Depth": "1"}) as r:
        conteudo = r.read()
    itens = {}
    for resp in ElementTree.fromstring(conteudo).iter("{DAV:}response"):
        nome = resp.findtext("{DAV:}href").rstrip("/").rsplit("/", 1)[-1]
        tamanho = resp.findtext(".//{DAV:}getcontentlength")
        itens[nome] = int(tamanho) if tamanho else None
    return itens


class BaixaIncompleta(Exception):
    pass


def baixar(url, destino, tamanho, avancou=None):
    """Baixa um arquivo, continuando de onde parou. `avancou(n)` recebe cada pedaço de n bytes."""
    if destino.exists() and destino.stat().st_size == tamanho:
        if avancou:
            avancou(tamanho)
        return
    parcial = destino.with_suffix(".parte")
    feito = parcial.stat().st_size if parcial.exists() else 0
    cabecalho = {"Range": f"bytes={feito}-"} if feito else {}
    with _abrir(url, cabecalhos=cabecalho) as r:
        if feito and r.status != 206:
            feito = 0
        if avancou:
            avancou(feito)
        with open(parcial, "ab" if feito else "wb") as f:
            while bloco := r.read(1024 * 1024):
                f.write(bloco)
                if avancou:
                    avancou(len(bloco))
    if parcial.stat().st_size != tamanho:
        raise BaixaIncompleta(f"{destino.name} veio incompleto. Tente de novo para continuar de onde parou.")
    parcial.replace(destino)


def meses_disponiveis():
    return sorted(n for n in listar() if re.fullmatch(r"\d{4}-\d{2}", n))


def baixar_mes(pasta, mes=None, progresso=None):
    """Baixa um mês (padrão: o mais recente) para pasta/AAAA-MM; `progresso(feitos, total, mes)` conta bytes."""
    meses = meses_disponiveis()
    mes = mes or meses[-1]
    if mes not in meses:
        raise BaixaIncompleta(f"Mês {mes} não está disponível. Meses: {', '.join(meses[-6:])}")
    arquivos = {n: t for n, t in listar(mes + "/").items() if NECESSARIOS.fullmatch(n)}
    if len(arquivos) != 21:
        raise BaixaIncompleta(f"A Receita ainda não publicou todos os arquivos de {mes} ({len(arquivos)} de 21). "
                              f"Tente mais tarde.")
    destino = Path(pasta) / mes
    destino.mkdir(parents=True, exist_ok=True)
    total, feitos = sum(arquivos.values()), 0

    def avancou(n):
        nonlocal feitos
        feitos += n
        if progresso:
            progresso(feitos, total, mes)

    for nome, tamanho in sorted(arquivos.items()):
        baixar(f"{WEBDAV}{mes}/{nome}", destino / nome, tamanho, avancou)
    return destino


SEM_CONEXAO = "Sem conexão com o servidor da Receita. Confira a internet e tente de novo; o que já baixou fica."


def main():
    p = argparse.ArgumentParser(description="Baixa a base mensal de CNPJ da Receita Federal.")
    p.add_argument("mes", nargs="?", help="AAAA-MM (padrão: o mais recente)")
    p.add_argument("--pasta", type=Path, default=RAIZ / "base_receita", help="padrão: base_receita/")
    p.add_argument("--listar", action="store_true", help="só mostra os meses disponíveis")
    p.add_argument("--perguntar", action="store_true",
                   help="pergunta antes de baixar e, com sim, passa a usar a base (usado pelo instalar)")
    a = p.parse_args()
    if a.listar:
        try:
            print("\n".join(meses_disponiveis()))
        except (urllib.error.URLError, OSError, ElementTree.ParseError):
            sys.exit(SEM_CONEXAO)
        return
    if a.perguntar:
        try:
            resposta = input("Baixar agora a base de CNPJ da Receita (cerca de 7 GB)? "
                             "Sem ela, o programa usa a API. [s/N] ").strip().lower()
        except EOFError:
            resposta = ""
        if resposta not in ("s", "sim"):
            return

    def mostrar(feitos, total, mes):
        print(f"\rMês {mes}: {feitos / 1e9:.2f} de {total / 1e9:.2f} GB", end="", flush=True)

    try:
        destino = baixar_mes(a.pasta, a.mes, mostrar)
    except BaixaIncompleta as e:
        sys.exit(f"\n{e}")
    except (urllib.error.URLError, OSError, ElementTree.ParseError):
        sys.exit(f"\n{SEM_CONEXAO}")
    if a.perguntar:
        from conferidor import config
        config.salvar({"fonte": "base_local"})
        print(f"\nBase de {destino.name} baixada. O programa passa a usar a base deste computador.")
        return
    print(f"\nPronto: {destino}. Para usar, escolha a base mensal na tela ou ponha \"fonte\": \"base_local\" "
          f"no config.json.")


if __name__ == "__main__":
    main()
