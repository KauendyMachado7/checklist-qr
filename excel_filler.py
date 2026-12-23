"""Preenche o modelo Excel a partir dos registros do banco.

O modelo (gerado por scripts/build_template.py) é preservado: só a tabela de registros de cada
aba é escrita. Posições das células: layout.py.
"""
from datetime import date

import openpyxl
from openpyxl.styles import Alignment

import layout as X

MAX_ROWS = X.MAX_ROWS
FIRST_ROW, LAST_ROW = X.FIRST_ROW, X.LAST_ROW

LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRITE_COLS = (X.COL_DATA, X.COL_TURNO, X.COL_OPERADOR, X.COL_HOR_INI, X.COL_HOR_FIM,
              X.COL_SITUACAO, X.COL_OBS, X.COL_ACAO, X.COL_VISTO)


def _set_text(cell, value):
    """Grava texto vindo do usuário SEMPRE como texto, nunca como fórmula.

    O openpyxl trata qualquer string iniciada por "=" como fórmula. Sem esta função, um
    operador poderia digitar =HYPERLINK(...) e executar algo quando alguém abrisse a planilha.
    """
    cell.value = value
    cell.data_type = "s"


def _clear_rows(ws, n_items):
    """Esvazia a área de registro; colunas sem item continuam com o traço do modelo."""
    for r in range(FIRST_ROW, LAST_ROW + 1):
        for col in WRITE_COLS:
            ws[f"{col}{r}"].value = None
        for i in range(X.N_ITEM_COLS):
            ws.cell(r, X.FIRST_ITEM_COL + i).value = "–" if i >= n_items else None


def situacao(respostas):
    """Qualquer item não conforme bloqueia o equipamento até a correção."""
    return X.BLOQUEADO if "NC" in respostas else X.LIBERADO


def _write_row(ws, r, sub, n_items):
    _set_text(ws[f"{X.COL_OPERADOR}{r}"], sub["operador"])
    _set_text(ws[f"{X.COL_TURNO}{r}"], sub["turno"])
    ws[f"{X.COL_DATA}{r}"] = date.fromisoformat(sub["data"])
    ws[f"{X.COL_DATA}{r}"].number_format = "dd/mm/yyyy"
    for col, key in ((X.COL_HOR_INI, "horimetro_inicio"), (X.COL_HOR_FIM, "horimetro_fim")):
        v = sub[key]
        ws[f"{col}{r}"] = int(v) if float(v).is_integer() else v
        ws[f"{col}{r}"].number_format = "General"
    for i in range(n_items):
        c = ws.cell(r, X.FIRST_ITEM_COL + i)
        _set_text(c, sub["respostas"][i])
        c.alignment = CENTER
    _set_text(ws[f"{X.COL_SITUACAO}{r}"], situacao(sub["respostas"][:n_items]))
    if sub["observacao"]:
        _set_text(ws[f"{X.COL_OBS}{r}"], sub["observacao"])
        ws[f"{X.COL_OBS}{r}"].alignment = LEFT


def build_workbook(template_path, catalog, rows_by_slug):
    """Retorna (workbook, avisos). Cada aba recebe até 15 registros (limite do modelo)."""
    wb = openpyxl.load_workbook(template_path)
    warnings = []
    for eq in catalog.values():
        ws = wb[eq.sheet]
        _clear_rows(ws, eq.n_items)
        rows = rows_by_slug.get(eq.slug, [])
        if len(rows) > MAX_ROWS:
            warnings.append(f"{eq.sheet}: {len(rows)} registros, exibindo os {MAX_ROWS} mais recentes")
            rows = rows[-MAX_ROWS:]
        for offset, sub in enumerate(rows):
            _write_row(ws, FIRST_ROW + offset, sub, eq.n_items)
    return wb, warnings
