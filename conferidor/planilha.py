"""Leitura e gravação de planilhas (.xlsx, .xlsm e .csv)."""
import csv
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


FORMATOS = (".xlsx", ".xlsm", ".csv")


def formato_nao_aceito(sufixo):
    """Mensagem para arquivo que não é planilha."""
    if sufixo.lower() == ".pdf":
        return ("PDF não é planilha: exporte o relatório do seu sistema como .xlsx ou .csv "
                "(ou copie a tabela do PDF para o Excel e salve como .xlsx).")
    if sufixo.lower() == ".xls":
        return "Arquivo .xls antigo: abra no Excel e salve como .xlsx."
    return f"Formato {sufixo or 'sem extensão'} não é aceito: use uma planilha .xlsx, .xlsm ou .csv."


def abrir_planilha(caminho):
    """.csv vira uma pasta de trabalho com uma aba."""
    caminho = Path(caminho)
    if caminho.suffix.lower() not in FORMATOS:
        raise ValueError(formato_nao_aceito(caminho.suffix))
    if caminho.suffix.lower() != ".csv":
        try:
            return load_workbook(caminho)
        except (OSError, KeyError, ValueError, BadZipFile) as e:
            raise ValueError(f"Não consegui abrir {caminho.name}. Salve como .xlsx no Excel e tente de novo."
                             " Se ele tem senha, tire a senha no Excel; se não abre nem no Excel, peça o arquivo de novo.") from e
    bruto = caminho.read_bytes()
    try:
        texto = bruto.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = bruto.decode("cp1252")
    try:
        dialeto = csv.Sniffer().sniff(texto[:5000], delimiters=";,\t")
    except csv.Error:
        dialeto = csv.excel
    wb = Workbook()
    ws = wb.active
    ws.title = caminho.stem[:31]
    for linha in csv.reader(texto.splitlines(), dialeto):
        ws.append(linha)
    return wb


def linhas_com_dado(ws, primeira, colunas=None):
    """Linhas com algum valor, sem varrer até a última que o Excel declara (célula perdida na linha 1.048.576)."""
    colunas = set(colunas) if colunas is not None else None
    celulas = getattr(ws, "_cells", None)
    if celulas is None:
        return range(primeira, ws.max_row + 1)
    return sorted({r for (r, c), cel in list(celulas.items())
                   if r >= primeira and (colunas is None or c in colunas) and cel.value not in (None, "")})


def resolver_coluna(ws, linha_cabecalho, ref):
    """Número da coluna, a partir do número (int) ou do texto do cabeçalho."""
    if isinstance(ref, int):
        if not 1 <= ref <= ws.max_column:
            raise ValueError(f"Coluna {ref} não existe na aba '{ws.title}'.")
        return ref
    achadas = [c.column for c in ws[linha_cabecalho]
               if c.value is not None and str(c.value).strip() == str(ref).strip()]
    if not achadas:
        existentes = [str(c.value).strip() for c in ws[linha_cabecalho] if c.value is not None]
        raise ValueError(f"Coluna '{ref}' não encontrada na linha {linha_cabecalho} da aba "
                         f"'{ws.title}'. Cabeçalhos nessa linha: {existentes}")
    if len(achadas) > 1:
        letras = ", ".join(get_column_letter(c) for c in achadas)
        raise ValueError(f"O cabeçalho '{ref}' aparece em mais de uma coluna ({letras}). "
                         f"Use o número da coluna no lugar do nome.")
    return achadas[0]


def como_texto(valor):
    """Identificador (CNPJ, CEP, IE, telefone) como texto; número vira texto sem ".0"."""
    if valor is None or isinstance(valor, str):
        return valor
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return str(valor)


def gravar_relatorio(caminho, mudancas, manual):
    """Planilha com duas abas: o que mudou e o que conferir na mão."""
    wb = Workbook()
    del wb[wb.sheetnames[0]]
    _aba(wb, "o que mudou", ["Linha", "CNPJ", "Campo", "Valor antigo", "Valor novo", "Origem"], mudancas)
    _aba(wb, "conferir na mão", ["Linha", "CNPJ", "Motivo", "Detalhe"], manual)
    wb.save(caminho)


def _aba(wb, titulo, cabecalho, linhas):
    ws = wb.create_sheet(titulo)
    ws.append(cabecalho)
    for c in ws[1]:
        c.font = Font(bold=True)
    for linha in linhas:
        ws.append(list(linha))
    for letra, largura in zip("ABCDEF", (8, 18, 30, 45, 45, 60)):
        ws.column_dimensions[letra].width = largura
