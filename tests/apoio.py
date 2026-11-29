"""Funções de apoio dos testes."""
from openpyxl import load_workbook

from conferidor.conferencia import conferir
from conferidor.planilha import _aba


def conferir_com_relatorio(entrada, saida, *args, **kwargs):
    """Roda a conferência e acrescenta à planilha gerada as abas do relatório, para os testes lerem tudo de um lugar."""
    r = conferir(entrada, saida, *args, **kwargs)
    wb = load_workbook(saida)
    _aba(wb, "o que mudou", ["Linha", "CNPJ", "Campo", "Valor antigo", "Valor novo", "Origem"], r["mudou"])
    _aba(wb, "conferir na mão", ["Linha", "CNPJ", "Motivo", "Detalhe"], r["manual"])
    wb.save(saida)
    return r
