"""Catálogo de equipamentos, lido diretamente do template Excel.

Cada aba do template = um equipamento. Assim, para cadastrar uma nova máquina
basta duplicar uma aba no Excel: formulário e QR code passam a existir sozinhos.
"""
import re
import unicodedata
from dataclasses import dataclass, field

import openpyxl

import layout as X


@dataclass(frozen=True)
class Equipment:
    slug: str
    sheet: str
    ident: str
    nome: str
    setor: str
    local: str
    patrimonio: str
    id_secundario: str
    items: tuple = field(default_factory=tuple)
    groups: tuple = field(default_factory=tuple)   # grupo de cada item (mesma ordem de items)

    @property
    def n_items(self):
        return len(self.items)


def slugify(text):
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")


def _s(v):
    return "" if v is None else str(v).strip()


def load_catalog(template_path):
    wb = openpyxl.load_workbook(template_path)
    catalog = {}
    for ws in wb.worksheets:
        items, groups = [], []
        r = X.ITEMS_FIRST_ROW
        while ws[f"{X.COL_ITEM_TEXTO}{r}"].value and len(items) < X.N_ITEM_COLS:
            items.append(_s(ws[f"{X.COL_ITEM_TEXTO}{r}"].value))
            groups.append(_s(ws[f"{X.COL_ITEM_GRUPO}{r}"].value))
            r += 1
        eq = Equipment(
            slug=slugify(ws.title), sheet=ws.title,
            ident=_s(ws[X.CELL_IDENT].value), nome=_s(ws[X.CELL_NOME].value),
            setor=_s(ws[X.CELL_SETOR].value), local=_s(ws[X.CELL_LOCAL].value),
            patrimonio=_s(ws[X.CELL_PATRIMONIO].value), id_secundario=_s(ws[X.CELL_SECUNDARIO].value),
            items=tuple(items), groups=tuple(groups),
        )
        catalog[eq.slug] = eq
    return catalog
