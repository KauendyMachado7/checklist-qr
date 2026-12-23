"""Posições das células do modelo de planilha (lidas por catalog.py e escritas por excel_filler.py).

O modelo é gerado por scripts/build_template.py a partir destas mesmas constantes,
então layout e código nunca ficam fora de sincronia.
"""
# bloco de identificação (valor de cada campo)
CELL_IDENT, CELL_NOME, CELL_SETOR = "C4", "F4", "T4"
CELL_LOCAL, CELL_PATRIMONIO, CELL_SECUNDARIO = "C5", "F5", "T5"

# tabela de registros: uma linha por inspeção
HEADER_ROW = 9
FIRST_ROW, LAST_ROW = 10, 24
MAX_ROWS = LAST_ROW - FIRST_ROW + 1

COL_DATA, COL_TURNO, COL_OPERADOR = "A", "B", "C"
COL_HOR_INI, COL_HOR_FIM = "D", "E"
FIRST_ITEM_COL, N_ITEM_COLS = 6, 21          # colunas F..Z = itens 1..21
COL_SITUACAO, COL_OBS, COL_ACAO, COL_VISTO = "AA", "AB", "AC", "AD"

# lista de itens (legenda), logo abaixo da tabela
ITEMS_FIRST_ROW = 28                         # A = número, B = grupo, F = descrição
COL_ITEM_GRUPO, COL_ITEM_TEXTO = "B", "F"

# textos gravados na planilha para cada resposta
ANSWER_LABEL = {"C": "C", "NC": "NC", "NA": "NA"}
LIBERADO, BLOQUEADO = "LIBERADO", "BLOQUEADO"
