"""Conferência pelo terminal.

    python conferir.py planilha.xlsx              confere e grava a planilha corrigida e o relatório em saida/
    python conferir.py planilha.xlsx --colunas    só mostra as colunas que o programa reconheceu
"""
import argparse
import sys
from datetime import datetime
from pathlib import Path

from openpyxl.utils import get_column_letter

from conferidor import config
from conferidor.colunas import detectar
from conferidor.conferencia import CAMPOS, conferir
from conferidor.fontes import base_incompleta
from conferidor.planilha import abrir_planilha, gravar_relatorio


def main():
    p = argparse.ArgumentParser(description="Confere uma planilha de cadastros com os dados da Receita.")
    p.add_argument("planilha", type=Path)
    p.add_argument("--aba", help="nome da aba (padrão: a que tem a coluna do CNPJ)")
    p.add_argument("--saida", type=Path, help="pasta do resultado (padrão: saida/)")
    p.add_argument("--config", type=Path, help="padrão: config.json da pasta do programa")
    p.add_argument("--colunas", action="store_true", help="só mostra as colunas reconhecidas, sem conferir")
    a = p.parse_args()

    if not a.planilha.exists():
        sys.exit(f"Arquivo não encontrado: {a.planilha}")
    if a.planilha.is_file() and a.planilha.stat().st_size == 0:
        sys.exit("O arquivo está vazio. Abra no Excel, confira se tem dados e salve de novo.")
    try:
        cfg = config.carregar(a.config)
        wb = abrir_planilha(a.planilha)
    except ValueError as e:
        sys.exit(str(e))
    if a.aba and a.aba not in wb.sheetnames:
        sys.exit(f"A planilha não tem a aba '{a.aba}'. Abas: {', '.join(wb.sheetnames)}")
    aba, linha_cab, primeira, colunas = detectar(wb, a.aba)
    print(f"Aba '{aba}': cabeçalho na linha {linha_cab}, dados a partir da linha {primeira}.")
    for campo, nome in CAMPOS.items():
        if campo in colunas:
            print(f"  {nome}: coluna {get_column_letter(colunas[campo])}")
    if a.colunas:
        return
    if "cnpj" not in colunas:
        sys.exit("Não achei a coluna do CNPJ. Use a tela (python app.py) para escolher a coluna.")

    if cfg["fonte"] == "base_local" and (erro := base_incompleta(config.pasta_do_mes(cfg["base_local"]))):
        sys.exit(erro.replace("Clique em Baixar dados", "Rode python baixar_base.py"))
    try:
        fontes = config.montar_fontes(cfg)
    except ValueError as e:
        sys.exit(str(e))
    pasta = a.saida or Path("saida")
    carimbo = f"{datetime.now():%Y%m%d_%H%M}"
    saida = pasta / f"{a.planilha.stem}_conferida_{carimbo}.xlsx"

    def mostrar(feitos, total, etapa):
        print(f"\r{etapa}: {feitos} de {total}   ", end="", flush=True)

    r = conferir(a.planilha, saida, colunas, fontes.cnpj, aba=aba, linha_cabecalho=linha_cab,
                 primeira_linha=primeira, fonte_cep=fontes.cep, fonte_municipios=fontes.municipios,
                 progresso=mostrar, **config.estilo(cfg))
    relatorio = pasta / f"{a.planilha.stem}_relatorio_{carimbo}.xlsx"
    gravar_relatorio(relatorio, r["mudou"], r["manual"])
    sem = f", {r['sem_consulta']} sem consulta" if r["sem_consulta"] else ""
    print(f"\n{r['linhas']} linhas conferidas{sem}, {r['linhas_alteradas']} com alteração, "
          f"{r['conferir_na_mao']} para conferir na mão. Fonte: {r['fonte']}.")
    print(f"Planilha corrigida: {saida}\nRelatório: {relatorio}")


if __name__ == "__main__":
    main()
