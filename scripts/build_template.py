"""Gera o modelo de planilha (data/checklist_template.xlsx) do zero.

Uso:  py scripts/build_template.py

Cada aba = um equipamento. Os itens abaixo foram escritos para este projeto, a partir de
categorias gerais de inspeção pré-uso de plataformas elevatórias (documentação, estrutura,
sistemas, comandos de segurança, proteção contra queda e ambiente). Eles são um ponto de
partida: a empresa que for usar deve validar a lista com seu SESMT e com o manual do fabricante.
"""
import sys
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import layout as X  # noqa: E402

OUT = Path(__file__).resolve().parent.parent / "data" / "checklist_template.xlsx"

# --------------------------------------------------------------------- itens
G_DOC, G_EST, G_SIS = "Documentação", "Estrutura e rodagem", "Sistemas hidráulico e elétrico"
G_CMD, G_EPI, G_AMB = "Comandos e dispositivos de segurança", "Proteção contra queda", "Ambiente de operação"

ITEM = {
    "doc1": (G_DOC, "Manual do operador na máquina, legível e compatível com o modelo."),
    "doc2": (G_DOC, "Placa de identificação e de capacidade legíveis; adesivos de segurança completos."),
    "doc3": (G_DOC, "Inspeção periódica e manutenção registradas e dentro do prazo."),
    "est_art": (G_EST, "Estrutura, plataforma e articulações sem trincas, amassados ou deformações."),
    "est_tes": (G_EST, "Estrutura, plataforma e braços da tesoura sem trincas, amassados ou deformações."),
    "art1": (G_EST, "Braço, cilindros e mangueiras do braço sem danos; giro da torre sem ruído ou folga."),
    "tes1": (G_EST, "Escora de segurança da tesoura guardada no suporte e em bom estado."),
    "tes2": (G_EST, "Proteção antiburaco recolhe e trava normalmente."),
    "grd": (G_EST, "Guarda-corpo, rodapé e portão ou corrente de acesso íntegros, com trava funcionando."),
    "pneu": (G_EST, "Pneus e rodas sem cortes, desgaste excessivo ou fixação solta."),
    "hid1": (G_SIS, "Sem vazamento de óleo, combustível ou eletrólito; mangueiras e conexões em bom estado."),
    "hid2": (G_SIS, "Nível de óleo hidráulico e carga da bateria ou combustível adequados."),
    "cmd1": (G_CMD, "Comandos do solo e da plataforma funcionam e voltam ao neutro ao soltar."),
    "cmd2": (G_CMD, "Botões de emergência do solo e da plataforma funcionam."),
    "cmd3": (G_CMD, "Alarmes de movimento e de descida, buzina e luzes de sinalização funcionam."),
    "cmd4": (G_CMD, "Sensores de inclinação, sobrecarga e limite de movimento sem aviso de falha."),
    "cmd5": (G_CMD, "Dispositivo de descida de emergência acessível e em condições de uso."),
    "cmd6": (G_CMD, "Freios e direção respondem normalmente em teste a baixa velocidade."),
    "epi1": (G_EPI, "Ponto de ancoragem íntegro; cinto tipo paraquedista e talabarte inspecionados."),
    "amb1": (G_AMB, "Piso firme e nivelado, sem buracos, desníveis ou obstáculos aéreos."),
    "amb2": (G_AMB, "Distância segura de redes elétricas; área abaixo isolada e sinalizada."),
    "amb3": (G_AMB, "Clima adequado: sem vento forte, chuva ou descargas elétricas."),
    "amb4": (G_AMB, "Extintor de incêndio presente, carregado e dentro da validade."),
}

COMUM_FINAL = ["pneu", "hid1", "hid2", "cmd1", "cmd2", "cmd3"]
EQUIPAMENTOS = [
    # aba, ident, tipo, setor, local, patrimônio, secundário, itens
    ("Plataforma Articulada", "PLT-001", "Plataforma Articulada", "Setor A", "Prédio A", "PAT-0001", "EQP-001",
     ["doc1", "doc2", "doc3", "est_art", "art1", "grd", "pneu", "hid1", "hid2", "cmd1", "cmd2", "cmd3",
      "cmd5", "cmd6", "epi1", "amb1", "amb2", "amb3", "amb4"]),
    ("Plataforma Tesoura (1)", "PLT-002", "Plataforma Tipo Tesoura", "Setor B", "Prédio A", "PAT-0002", "EQP-002",
     ["doc1", "doc2", "doc3", "est_tes", "tes1", "tes2", "grd", "pneu", "hid1", "hid2", "cmd1", "cmd2",
      "cmd3", "cmd4", "cmd5", "cmd6", "epi1", "amb1", "amb2", "amb3"]),
    ("Plataforma Tesoura (2)", "PLT-003", "Plataforma Tipo Tesoura", "Setor B", "Prédio A", "PAT-0003", "EQP-003",
     ["doc1", "doc2", "doc3", "est_tes", "tes1", "tes2", "grd", "pneu", "hid1", "hid2", "cmd1", "cmd2",
      "cmd3", "cmd5", "cmd6", "epi1", "amb1", "amb2", "amb3", "amb4"]),
    ("Plataforma Tesoura (3)", "PLT-004", "Plataforma Tipo Tesoura", "Setor B", "Prédio B", "PAT-0004", "EQP-004",
     ["doc1", "doc2", "doc3", "est_tes", "tes1", "grd", "pneu", "hid1", "hid2", "cmd1", "cmd2", "cmd3",
      "cmd5", "cmd6", "epi1", "amb1", "amb3"]),
    ("Plataforma Tesoura (4)", "PLT-005", "Plataforma Tipo Tesoura", "Setor B", "Prédio B", "PAT-0005", "EQP-005",
     ["doc1", "doc3", "est_tes", "tes1", "grd", "pneu", "hid1", "hid2", "cmd1", "cmd2", "cmd3",
      "cmd5", "cmd6", "epi1", "amb1", "amb3"]),
]

# ---------------------------------------------------------------------- estilo
INK, TEAL, TEAL_L = "1F2A33", "0F4C5C", "DCEBEE"
GRAY_L, GRAY_M = "F1F3F4", "C9CFD2"
RED_L, GREEN_L = "F8D7DA", "D8EFDD"
thin = Side(style="thin", color=GRAY_M)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
F = lambda c: PatternFill("solid", start_color=c, end_color=c)  # noqa: E731
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)


def put(ws, ref, value=None, *, bold=False, size=10, color=INK, fill=None, align=CENTER, border=True):
    c = ws[ref]
    c.value = value
    c.font = Font(name="Calibri", bold=bold, size=size, color=color)
    c.alignment = align
    if fill:
        c.fill = F(fill)
    if border:
        c.border = BOX
    return c


def merge(ws, rng, value=None, **kw):
    first = rng.split(":")[0]
    ws.merge_cells(rng)
    put(ws, first, value, **kw)
    for row in ws[rng]:                       # borda e cor em todas as células da faixa
        for cell in row:
            if kw.get("border", True):
                cell.border = BOX
            if kw.get("fill"):
                cell.fill = F(kw["fill"])


def build_sheet(ws, eq):
    aba, ident, tipo, setor, local, patr, sec, keys = eq
    n = len(keys)
    if n > X.N_ITEM_COLS:
        raise ValueError(f"{aba}: no máximo {X.N_ITEM_COLS} itens")
    last_col = X.COL_VISTO

    widths = {"A": 12, "B": 7, "C": 26, "D": 11, "E": 11, X.COL_SITUACAO: 14,
              X.COL_OBS: 42, X.COL_ACAO: 30, X.COL_VISTO: 14}
    for i in range(X.N_ITEM_COLS):
        widths[L(X.FIRST_ITEM_COL + i)] = 4.6
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    merge(ws, f"A1:{last_col}1", "Inspeção pré-uso de plataforma elevatória", bold=True, size=16,
          color="FFFFFF", fill=TEAL, border=False)
    ws.row_dimensions[1].height = 32
    merge(ws, f"A2:{last_col}2", "Registro diário de inspeção, feito pelo operador antes de iniciar o turno",
          size=10, color=TEAL, fill=TEAL_L, border=False)

    # identificação
    for rng, label in (("A4:B4", "Equipamento"), ("D4:E4", "Tipo"), ("Q4:S4", "Setor"),
                       ("A5:B5", "Local"), ("D5:E5", "Patrimônio"), ("Q5:S5", "Nº secundário")):
        merge(ws, rng, label, bold=True, fill=GRAY_L, size=9)
    for rng, val in (("C4:C4", ident), ("F4:P4", tipo), ("T4:Z4", setor),
                     ("C5:C5", local), ("F5:P5", patr), ("T5:Z5", sec)):
        if ":" in rng and rng.split(":")[0] != rng.split(":")[1]:
            merge(ws, rng, val, bold=True, align=LEFT)
        else:
            put(ws, rng.split(":")[0], val, bold=True, align=LEFT)
    if ((X.CELL_IDENT, X.CELL_NOME, X.CELL_SETOR) != ("C4", "F4", "T4")
            or (X.CELL_LOCAL, X.CELL_PATRIMONIO, X.CELL_SECUNDARIO) != ("C5", "F5", "T5")):
        raise ValueError("layout.py e build_template.py estão fora de sincronia")

    merge(ws, f"A7:{last_col}7",
          "Resposta de cada item:  C = conforme   ·   NC = não conforme   ·   NA = não se aplica.   "
          "Qualquer NC deixa o equipamento BLOQUEADO até a correção.",
          size=9, color=INK, fill="FFF4D6", border=False, align=LEFT)

    # cabeçalho da tabela
    heads = {X.COL_DATA: "Data", X.COL_TURNO: "Turno", X.COL_OPERADOR: "Operador",
             X.COL_HOR_INI: "Horímetro início", X.COL_HOR_FIM: "Horímetro fim",
             X.COL_SITUACAO: "Situação", X.COL_OBS: "Observações",
             X.COL_ACAO: "Ação corretiva (técnico SST)", X.COL_VISTO: "Visto SST"}
    for col, text in heads.items():
        put(ws, f"{col}{X.HEADER_ROW}", text, bold=True, color="FFFFFF", fill=TEAL, size=9)
    for i in range(X.N_ITEM_COLS):
        used = i < n
        put(ws, f"{L(X.FIRST_ITEM_COL + i)}{X.HEADER_ROW}", i + 1 if used else "–", bold=True,
            color="FFFFFF" if used else "9AA3A8", fill=TEAL if used else GRAY_M, size=9)
    ws.row_dimensions[X.HEADER_ROW].height = 40

    # linhas de registro (vazias; o código preenche)
    for r in range(X.FIRST_ROW, X.LAST_ROW + 1):
        ws.row_dimensions[r].height = 21
        for ci in range(1, ws[f"{last_col}1"].column + 1):
            c = ws.cell(r, ci)
            c.border = BOX
            c.alignment = CENTER
            c.font = Font(name="Calibri", size=10, color=INK)
            if X.FIRST_ITEM_COL + n <= ci < X.FIRST_ITEM_COL + X.N_ITEM_COLS:
                c.fill = F(GRAY_L)
                c.value = "–"
        ws[f"{X.COL_OPERADOR}{r}"].alignment = LEFT
        ws[f"{X.COL_OBS}{r}"].alignment = LEFT
        ws[f"{X.COL_ACAO}{r}"].alignment = LEFT
    # cores automáticas por conteúdo
    items_rng = f"{L(X.FIRST_ITEM_COL)}{X.FIRST_ROW}:{L(X.FIRST_ITEM_COL + X.N_ITEM_COLS - 1)}{X.LAST_ROW}"
    ws.conditional_formatting.add(items_rng, CellIsRule(operator="equal", formula=['"NC"'],
                                  fill=F(RED_L), font=Font(bold=True, color="9B1C2B")))
    sit = f"{X.COL_SITUACAO}{X.FIRST_ROW}:{X.COL_SITUACAO}{X.LAST_ROW}"
    ws.conditional_formatting.add(sit, CellIsRule(operator="equal", formula=[f'"{X.BLOQUEADO}"'],
                                  fill=F(RED_L), font=Font(bold=True, color="9B1C2B")))
    ws.conditional_formatting.add(sit, CellIsRule(operator="equal", formula=[f'"{X.LIBERADO}"'],
                                  fill=F(GREEN_L), font=Font(bold=True, color="1E6B34")))

    # legenda dos itens
    merge(ws, f"A{X.ITEMS_FIRST_ROW - 2}:{last_col}{X.ITEMS_FIRST_ROW - 2}", "Itens de verificação",
          bold=True, color="FFFFFF", fill=TEAL, align=LEFT, border=False)
    put(ws, f"A{X.ITEMS_FIRST_ROW - 1}", "Nº", bold=True, fill=TEAL_L, size=9)
    merge(ws, f"B{X.ITEMS_FIRST_ROW - 1}:E{X.ITEMS_FIRST_ROW - 1}", "Grupo", bold=True, fill=TEAL_L, size=9)
    merge(ws, f"F{X.ITEMS_FIRST_ROW - 1}:{last_col}{X.ITEMS_FIRST_ROW - 1}", "O que verificar",
          bold=True, fill=TEAL_L, size=9, align=LEFT)
    for i, key in enumerate(keys):
        r = X.ITEMS_FIRST_ROW + i
        grupo, texto = ITEM[key]
        put(ws, f"A{r}", i + 1, bold=True)
        merge(ws, f"B{r}:E{r}", grupo, size=9, fill=GRAY_L, align=LEFT)
        merge(ws, f"F{r}:{last_col}{r}", texto, align=LEFT)
        ws.row_dimensions[r].height = 20

    end = X.ITEMS_FIRST_ROW + n + 1
    merge(ws, f"A{end}:{last_col}{end + 1}",
          "Modelo de apoio. Base: NR-35 (inspeção de rotina antes de cada jornada, registro das inspeções e "
          "guarda da documentação por no mínimo 5 anos) e o manual do fabricante da máquina. O conteúdo deve "
          "ser validado pelo SESMT / responsável técnico da empresa que for usá-lo.",
          size=8, color="5A666E", align=LEFT, border=False)
    ws.row_dimensions[end].height = 18
    ws.row_dimensions[end + 1].height = 18

    ws.freeze_panes = f"F{X.FIRST_ROW}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.print_area = f"A1:{last_col}{end + 1}"
    ws.print_options.horizontalCentered = True


def main():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for eq in EQUIPAMENTOS:
        build_sheet(wb.create_sheet(eq[0]), eq)
    wb.properties.creator = "checklist-qr"
    wb.properties.lastModifiedBy = "checklist-qr"
    wb.properties.title = "Inspeção pré-uso de plataformas elevatórias"
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print("modelo gerado em", OUT)


if __name__ == "__main__":
    main()
