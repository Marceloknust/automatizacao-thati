"""
Separador de Invoice por Aprovador + Offshore/Onshore
=====================================================
Executável portátil: basta colocar na mesma pasta que o arquivo
"INVOICE OFFSHORE-ONSHORE.xlsx" e executar.

Saída: subpasta "Arquivos INVOICE separados/Offshore" e "Arquivos INVOICE separados/Onshore".
Preserva fórmulas e formatação do arquivo original.
"""

import os
import sys
import re
import copy
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.workbook.properties import CalcProperties

# ── Detectar pasta do executável (funciona como .py e como .exe) ──────────────
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_FILE = os.path.join(BASE_DIR, "INVOICE OFFSHORE-ONSHORE.xlsx")

if not os.path.isfile(INPUT_FILE):
    print("=" * 60)
    print("ERRO: Arquivo não encontrado:")
    print(f"  {INPUT_FILE}")
    print("=" * 60)
    input("\nPressione ENTER para sair...")
    sys.exit(1)

print("=" * 60)
print("  Separador de Invoice por Aprovador")
print("=" * 60)
print(f"\nArquivo: {os.path.basename(INPUT_FILE)}")
print()

# ── Criar subpastas ──────────────────────────────────────────────────────────
OUTPUT_DIR = os.path.join(BASE_DIR, "Arquivos INVOICE separados")
for subdir in ("Offshore", "Onshore"):
    os.makedirs(os.path.join(OUTPUT_DIR, subdir), exist_ok=True)

# ── Ler workbook original preservando fórmulas + valores ─────────────────────
print("Lendo arquivo...")
wb = load_workbook(INPUT_FILE)           # fórmulas
wb_v = load_workbook(INPUT_FILE, data_only=True)  # valores calculados
ws = wb["Database"]
ws_v = wb_v["Database"]

HEADER_ROW = 1
APROVADOR_COL = 4   # D = "Aprovador Responsável"
TIPO_COL = 60       # BH = "Onshore / Offshore"
MAX_COL = ws.max_column

# ── Colunas que DEVEM manter fórmulas (todas as demais viram valor) ─────────
FORMULA_COLS = {
    13,  # CUSTO FOLHA - FIXO
    24,  # CUSTOS EXTRAS
    25,  # Remun. Total (+ 130,10%)
    26,  # 20% INSS Empresa
    27,  # 5,8% INSS Terceiros
    28,  # 3% SAT
    29,  # 8% FGTS
    30,  # Férias (1 mês + 1/3)
    31,  # 13o Salário (8,33%)
    32,  # Encargos sociais sobre férias e 13o
    33,  # FGTS 13o e aviso
    34,  # Multa FGTS
    35,  # ENCARGOS TOTAIS
    36,  # ENCAGOS CUSTOS FOLHA - FIXO
    37,  # DEMAIS CUSTOS RESCISÓRIOS
    38,  # ENCARGOS CUSTOS EXTRAS
    43,  # Plano de Saúde/Plano Dental
    44,  # Seguro de Vida
    45,  # CUSTO BENEFÍCIOS
    46,  # Sub Total
    47,  # Aldelia FEE 5,98%
    48,  # Subtotal + Fee
    49,  # PIS (1,65%)
    50,  # COFINS(7,6%)
    51,  # ISS (5%)
    52,  # TOTAL NOTA FISCAL
    58,  # REEMBOLSO LOGÍSTICA
    59,  # TOTAL GERAL
}

# ── Colunas que devem ficar ocultas ─────────────────────────────────────────
HIDDEN_HEADERS = {
    "SALARIO", "HORAS JORNADAS 41.6%", "HORAS JORNADAS 44%",
    "AD INTERVALO 32,50%", "AD PERICULOSIDADE", "AD. NOTURNO  26%",
    "CURSO/TREINAMENTO", "HORA EXTRA - OFFSHORE", "FOLGA INDENIZADA",
    "DOBRA OFFSHORE", "DOBRA MÊS ANTERIOR", "DIF FUNÇÃO", "DSR",
    "ADIC. NOTURNO", "HORA EXTRA 50% - BANCO", "BONUS",
    "Remun. Total (+ 130,10%)", "20% INSS Empresa",
    "5,8% INSS Terceiros (Sesc, Senac, Sebrae, Sal. Educação)",
    "3% SAT - Seguro Acidente de Trabalho", "8% FGTS",
    "Férias (1 mês + 1/3) ", "13o Salário (8,33%)",
    "Encargos sociais sobre férias e 13o ", "FGTS 13o e aviso",
    "Multa FGTS ", "ENCARGOS TOTAIS",
    "Exames médicos (Focus)", "EPI/Treinamento/Reembolsos",
    "Vale Transporte", "Vale Refeição ", "Plano de Saúde/Plano Dental",
    "Seguro de Vida", "Sub Total", "Subtotal + Fee",
    "Transporte Aéreo", "Transporte Terrestre", "Hotel",
    "Locação Veículo", "Uber",
}

# Mapear headers → letras de coluna para ocultar
HIDDEN_COL_LETTERS = set()
for col_idx in range(1, MAX_COL + 1):
    hdr = ws.cell(row=HEADER_ROW, column=col_idx).value
    if hdr and hdr in HIDDEN_HEADERS:
        HIDDEN_COL_LETTERS.add(get_column_letter(col_idx))

# ── Colunas-chave para a tabela resumo ──────────────────────────────────────
TOTAL_NF_COL = None     # AZ = "TOTAL NOTA FISCAL"
REEMBOLSO_COL = None    # BF = "REEMBOLSO LOGÍSTICA"
for col_idx in range(1, MAX_COL + 1):
    hdr = ws.cell(row=HEADER_ROW, column=col_idx).value
    if hdr == "TOTAL NOTA FISCAL":
        TOTAL_NF_COL = col_idx
    elif hdr == "REEMBOLSO LOGÍSTICA":
        REEMBOLSO_COL = col_idx

# ── Estilos da tabela resumo ────────────────────────────────────────────────
SUMMARY_FONT = Font(name="Calibri", color="FFFFFF", bold=True)
SUMMARY_TITLE_FILL = PatternFill(start_color="ADADAD", end_color="ADADAD", fill_type="solid")
TOTAL_NF_FILL = PatternFill(start_color="83E28E", end_color="83E28E", fill_type="solid")
TOTAL_NF_FONT = Font(name="Calibri", color="000000", bold=True)
REEMBOLSO_FILL = PatternFill(start_color="F7C7AC", end_color="F7C7AC", fill_type="solid")
REEMBOLSO_FONT = Font(name="Calibri", color="000000", bold=True)
MEDICAO_FILL = PatternFill(start_color="A6C9EC", end_color="A6C9EC", fill_type="solid")
MEDICAO_FONT = Font(name="Calibri", color="000000", bold=True)
BRL_FORMAT = '_("R$"* #,##0.00_);_("R$"* \\(#,##0.00\\);_("R$"* "-"??_);_(@_)'
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
# ── Regex para referências de células em fórmulas ────────────────────────────
CELL_REF_RE = re.compile(r"(\$?[A-Z]{1,3}\$?)(\d+)")


def adjust_formula(formula, src_row, dst_row):
    """Ajusta referências de linha numa fórmula de src_row para dst_row."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    if src_row == dst_row:
        return formula

    def _replace(match):
        col_part = match.group(1)
        row_num = int(match.group(2))
        # Só ajusta se a referência de linha bater com a linha de origem
        # e se NÃO houver $ antes do número ($ = linha absoluta)
        if row_num == src_row and not col_part.endswith("$"):
            return f"{col_part}{dst_row}"
        return match.group(0)

    return CELL_REF_RE.sub(_replace, formula)


def copy_cell_style(src_cell, dst_cell):
    """Copia todos os atributos de estilo de uma célula para outra."""
    dst_cell.font = copy.copy(src_cell.font)
    dst_cell.fill = copy.copy(src_cell.fill)
    dst_cell.border = copy.copy(src_cell.border)
    dst_cell.alignment = copy.copy(src_cell.alignment)
    dst_cell.number_format = src_cell.number_format
    dst_cell.protection = copy.copy(src_cell.protection)


# ── Coletar combinações (aprovador, tipo) → linhas ──────────────────────────
combinations = {}
for row_idx in range(2, ws.max_row + 1):
    aprovador = ws.cell(row=row_idx, column=APROVADOR_COL).value
    tipo = ws.cell(row=row_idx, column=TIPO_COL).value
    if aprovador and tipo:
        key = (str(aprovador).strip(), str(tipo).strip())
        combinations.setdefault(key, []).append(row_idx)

n_aprovadores = len(set(k[0] for k in combinations))
print(f"Aprovadores encontrados: {n_aprovadores}")
print(f"Combinações (aprovador × tipo): {len(combinations)}")
print()

# ── Caracteres inválidos para nomes de arquivo ──────────────────────────────
INVALID_CHARS = re.compile(r'[<>:"/\\|?*]')

# ── Cache do cabeçalho e largura de colunas ──────────────────────────────────
header_values = []
header_styles = []
for col_idx in range(1, MAX_COL + 1):
    cell = ws.cell(row=HEADER_ROW, column=col_idx)
    header_values.append(cell.value)
    header_styles.append({
        "font": copy.copy(cell.font),
        "fill": copy.copy(cell.fill),
        "border": copy.copy(cell.border),
        "alignment": copy.copy(cell.alignment),
        "number_format": cell.number_format,
        "protection": copy.copy(cell.protection),
    })

col_widths = {}
for col_letter, dim in ws.column_dimensions.items():
    col_widths[col_letter] = (dim.width, dim.hidden)

header_height = ws.row_dimensions[HEADER_ROW].height

# ── Colunas numéricas para a linha Total (excluir texto/data) ────────────────
# Colunas de texto/data que NÃO devem ser somadas
SKIP_TOTAL_COLS = {1, 2, 3, 4, 5, 60, 61}  # A,B,C,D,E,BH,BI

# ── Gerar arquivos por aprovador + tipo ──────────────────────────────────────
print("Gerando arquivos...\n")
created = 0

for (aprovador, tipo), src_rows in sorted(combinations.items()):
    safe_name = INVALID_CHARS.sub("-", aprovador)
    safe_tipo = tipo.capitalize()  # "Offshore" ou "Onshore"
    filename = f"INVOICE {safe_tipo.upper()} - {safe_name}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, safe_tipo, filename)

    new_wb = Workbook()
    new_wb.calculation = CalcProperties(fullCalcOnLoad=True)
    new_ws = new_wb.active
    new_ws.title = "Database"

    # ── Cabeçalho (linha 1) ──
    for col_idx in range(1, MAX_COL + 1):
        dst_cell = new_ws.cell(row=1, column=col_idx)
        dst_cell.value = header_values[col_idx - 1]
        style = header_styles[col_idx - 1]
        dst_cell.font = copy.copy(style["font"])
        dst_cell.fill = copy.copy(style["fill"])
        dst_cell.border = copy.copy(style["border"])
        dst_cell.alignment = copy.copy(style["alignment"])
        dst_cell.number_format = style["number_format"]
        dst_cell.protection = copy.copy(style["protection"])

    # ── Linhas de dados ──
    last_data_row = 1  # track last row written
    for new_row, src_row in enumerate(src_rows, start=2):
        for col_idx in range(1, MAX_COL + 1):
            src_cell = ws.cell(row=src_row, column=col_idx)
            src_cell_v = ws_v.cell(row=src_row, column=col_idx)
            dst_cell = new_ws.cell(row=new_row, column=col_idx)

            value = src_cell.value

            if col_idx in FORMULA_COLS and isinstance(value, str) and value.startswith("="):
                # Coluna de fórmula: manter fórmula ajustada
                dst_cell.value = adjust_formula(value, src_row, new_row)
            else:
                # Demais colunas: colar como valor (usar valor calculado)
                cached = src_cell_v.value
                if cached is not None:
                    dst_cell.value = cached
                else:
                    dst_cell.value = value if not (isinstance(value, str) and value.startswith("=")) else None

            copy_cell_style(src_cell, dst_cell)
        last_data_row = new_row

    # ── Linha em branco + Linha "Total" ──
    total_row = last_data_row + 2  # 1 linha em branco entre dados e total
    total_font = Font(name="Calibri", bold=True)
    total_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    new_ws.cell(row=total_row, column=2).value = "Total"
    new_ws.cell(row=total_row, column=2).font = total_font
    new_ws.cell(row=total_row, column=2).fill = total_fill

    for col_idx in range(1, MAX_COL + 1):
        if col_idx in SKIP_TOTAL_COLS:
            continue
        col_letter = get_column_letter(col_idx)
        first_data = 2
        last_data = last_data_row
        formula = f"=SUM({col_letter}{first_data}:{col_letter}{last_data})"
        cell = new_ws.cell(row=total_row, column=col_idx)
        cell.value = formula
        cell.font = total_font
        cell.fill = total_fill
        cell.number_format = BRL_FORMAT

    # ── Bordas em todas as células com dados (cabeçalho + dados + total) ────
    for row_idx in range(1, total_row + 1):
        for col_idx in range(1, MAX_COL + 1):
            new_ws.cell(row=row_idx, column=col_idx).border = THIN_BORDER

    # ── Tabela resumo (3 linhas abaixo do Total) ────────────────────────────
    summary_start = total_row + 3

    # Linha 1: Título "OFFSHORE/ONSHORE" mesclado em B e C
    new_ws.merge_cells(start_row=summary_start, start_column=2,
                       end_row=summary_start, end_column=3)
    title_cell = new_ws.cell(row=summary_start, column=2)
    title_cell.value = "OFFSHORE/ONSHORE"
    title_cell.font = SUMMARY_FONT
    title_cell.fill = SUMMARY_TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    # Fill cell C too (merged, but style needed)
    c_cell = new_ws.cell(row=summary_start, column=3)
    c_cell.fill = SUMMARY_TITLE_FILL

    # Linha 2: TOTAL NOTA FISCAL
    r = summary_start + 1
    new_ws.cell(row=r, column=2).value = "TOTAL NOTA FISCAL"
    new_ws.cell(row=r, column=2).font = TOTAL_NF_FONT
    new_ws.cell(row=r, column=2).fill = TOTAL_NF_FILL
    if TOTAL_NF_COL:
        nf_letter = get_column_letter(TOTAL_NF_COL)
        new_ws.cell(row=r, column=3).value = f"={nf_letter}{total_row}"
    new_ws.cell(row=r, column=3).font = TOTAL_NF_FONT
    new_ws.cell(row=r, column=3).fill = TOTAL_NF_FILL
    new_ws.cell(row=r, column=3).number_format = BRL_FORMAT

    # Linha 3: TOTAL REEMBOLSO LOGÍSTICA
    r = summary_start + 2
    new_ws.cell(row=r, column=2).value = "TOTAL REEMBOLSO LOGÍSTICA"
    new_ws.cell(row=r, column=2).font = REEMBOLSO_FONT
    new_ws.cell(row=r, column=2).fill = REEMBOLSO_FILL
    if REEMBOLSO_COL:
        re_letter = get_column_letter(REEMBOLSO_COL)
        new_ws.cell(row=r, column=3).value = f"={re_letter}{total_row}"
    new_ws.cell(row=r, column=3).font = REEMBOLSO_FONT
    new_ws.cell(row=r, column=3).fill = REEMBOLSO_FILL
    new_ws.cell(row=r, column=3).number_format = BRL_FORMAT

    # Linha 4: TOTAL MEDIÇÃO
    r = summary_start + 3
    nf_row = summary_start + 1
    re_row = summary_start + 2
    new_ws.cell(row=r, column=2).value = "TOTAL MEDIÇÃO"
    new_ws.cell(row=r, column=2).font = MEDICAO_FONT
    new_ws.cell(row=r, column=2).fill = MEDICAO_FILL
    new_ws.cell(row=r, column=3).value = f"=C{nf_row}+C{re_row}"
    new_ws.cell(row=r, column=3).font = MEDICAO_FONT
    new_ws.cell(row=r, column=3).fill = MEDICAO_FILL
    new_ws.cell(row=r, column=3).number_format = BRL_FORMAT

    # ── Bordas na tabela resumo ──
    for sr in range(summary_start, summary_start + 4):
        for sc in (2, 3):
            new_ws.cell(row=sr, column=sc).border = THIN_BORDER

    # ── Largura de colunas + colunas ocultas ──
    for col_letter, (width, _) in col_widths.items():
        new_ws.column_dimensions[col_letter].width = width
        new_ws.column_dimensions[col_letter].hidden = col_letter in HIDDEN_COL_LETTERS
    # Garantir que colunas sem dimensão explícita também fiquem ocultas
    for col_letter in HIDDEN_COL_LETTERS:
        if col_letter not in col_widths:
            new_ws.column_dimensions[col_letter].hidden = True

    # ── Altura do cabeçalho ──
    if header_height:
        new_ws.row_dimensions[1].height = header_height

    # ── Congelar painéis (primeira linha) ──
    new_ws.freeze_panes = "A2"

    # ── Salvar ──
    new_wb.save(output_path)
    created += 1
    print(f"  [{created:3d}] {safe_tipo}/{filename}")

print(f"\n{'=' * 60}")
print(f"  Concluído! {created} arquivos gerados.")
print(f"  Pasta: {OUTPUT_DIR}")
print(f"{'=' * 60}")
input("\nPressione ENTER para sair...")
