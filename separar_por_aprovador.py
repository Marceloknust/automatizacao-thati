r"""
Separador de Logística por Aprovador + Offshore/Onshore
========================================================
Executável portátil: basta colocar na mesma pasta que o arquivo
"Logística - MM-AAAA.xlsx" (ou "Logística.xlsx") e executar.
O arquivo com a data mais recente será processado automaticamente.

Saída: subpasta "Arquivos separados/Offshore" e "Arquivos separados/Onshore".
"""

import pandas as pd
import os
import re
import sys
import glob
from datetime import datetime
from openpyxl.styles import Font, PatternFill

# ── Detectar pasta do executável (funciona tanto como .py quanto como .exe) ───
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ── Localizar o arquivo de Logística ──────────────────────────────────────────
# Prioridade 1: "Logística - MM-AAAA.xlsx" (pega o mais recente)
# Prioridade 2: "Logística.xlsx" (sem data)
DATE_RE = re.compile(r"Logística - (\d{2})-(\d{4})\.xlsx$", re.IGNORECASE)

dated_files: list[tuple[datetime, str]] = []
for filepath in glob.glob(os.path.join(BASE_DIR, "Logística - *.xlsx")):
    match = DATE_RE.search(os.path.basename(filepath))
    if match:
        month, year = int(match.group(1)), int(match.group(2))
        try:
            dated_files.append((datetime(year, month, 1), filepath))
        except ValueError:
            pass

INPUT_FILE = None
if dated_files:
    dated_files.sort(reverse=True)
    INPUT_FILE = dated_files[0][1]
else:
    plain = os.path.join(BASE_DIR, "Logística.xlsx")
    if os.path.isfile(plain):
        INPUT_FILE = plain

if not INPUT_FILE:
    print("=" * 60)
    print("ERRO: Nenhum arquivo de Logística encontrado na pasta:")
    print(f"  {BASE_DIR}")
    print()
    print("Aceito: 'Logística - MM-AAAA.xlsx' ou 'Logística.xlsx'")
    print("=" * 60)
    input("\nPressione ENTER para sair...")
    sys.exit(1)

print("=" * 60)
print("  Separador de Logística por Aprovador")
print("=" * 60)
print(f"\nArquivo: {os.path.basename(INPUT_FILE)}")
print()

# ── Configurações ──────────────────────────────────────────────────────────────
OUTPUT_DIR = os.path.join(BASE_DIR, "Arquivos separados")
TIPO_COL = "Offshore/Onshore"

SHEETS_CONFIG = [
    {
        "name": "AVIPAM",
        "header": 0,
        "aprovador_col": "Aprovador",
        "usecols": None,
        "valor_cols": ["Valor"],
        "date_cols": [],
    },
    {
        "name": "VTA",
        "header": 0,
        "aprovador_col": "Aprovadores",
        "usecols": None,
        "valor_cols": ["Valor a Pagar"],
        "date_cols": ["Data"],
    },
    {
        "name": "Expresso Premium",
        "header": 1,
        "aprovador_col": "Aprovadores",
        "usecols": "B:K",
        "valor_cols": ["Valor a Pagar"],
        "date_cols": ["Data"],
    },
    {
        "name": "Uber",
        "header": 0,
        "aprovador_col": "Aprovador",
        "usecols": None,
        "valor_cols": ["Valor"],
        "date_cols": ["Data da solicitação (UTC)"],
    },
]

# ── Estilos ────────────────────────────────────────────────────────────────────
HEADER_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
HEADER_FONT = Font(name="Calibri", color="000000")
BRL_FORMAT = 'R$ #,##0.00'
DATE_FORMAT = 'DD/MM/YYYY'
INVALID_CHARS = re.compile(r'[<>:"/\\|?*]')

# ── Criar subpastas Offshore e Onshore ────────────────────────────────────────
for subdir in ("Offshore", "Onshore"):
    os.makedirs(os.path.join(OUTPUT_DIR, subdir), exist_ok=True)

# ── Leitura e coleta de aprovadores ───────────────────────────────────────────
sheet_data: dict[str, dict] = {}
all_combinations: set[tuple[str, str]] = set()  # (aprovador, tipo)

print("Lendo abas...")
for config in SHEETS_CONFIG:
    name = config["name"]
    read_kwargs: dict = {
        "io": INPUT_FILE,
        "sheet_name": name,
        "header": config["header"],
    }
    if config["usecols"]:
        read_kwargs["usecols"] = config["usecols"]

    try:
        df = pd.read_excel(**read_kwargs)
    except ValueError:
        print(f"  [!] Aba '{name}' não encontrada — ignorada.")
        continue

    df = df.dropna(how="all")

    aprovador_col = config["aprovador_col"]
    if aprovador_col not in df.columns:
        print(f"  [!] Coluna '{aprovador_col}' ausente na aba '{name}' — ignorada.")
        continue
    if TIPO_COL not in df.columns:
        print(f"  [!] Coluna '{TIPO_COL}' ausente na aba '{name}' — ignorada.")
        continue

    df = df[df[aprovador_col].notna() & df[TIPO_COL].notna()].copy()
    df[aprovador_col] = df[aprovador_col].astype(str).str.strip()
    df[TIPO_COL] = df[TIPO_COL].astype(str).str.strip()

    for dc in config.get("date_cols", []):
        if dc in df.columns:
            df[dc] = pd.to_datetime(df[dc], errors="coerce")

    sheet_data[name] = {
        "df": df,
        "aprovador_col": aprovador_col,
        "valor_cols": config.get("valor_cols", []),
        "date_cols": config.get("date_cols", []),
    }

    for _, row in df[[aprovador_col, TIPO_COL]].drop_duplicates().iterrows():
        all_combinations.add((row[aprovador_col], row[TIPO_COL]))

    print(f"  ✓ {name}: {len(df)} linhas")

if not all_combinations:
    print("\nNenhum aprovador encontrado. Verifique o arquivo.")
    input("\nPressione ENTER para sair...")
    sys.exit(1)

print(f"\nTotal de combinações (aprovador × tipo): {len(all_combinations)}")
print(f"Gerando arquivos em: {OUTPUT_DIR}\n")

# ── Geração dos arquivos por aprovador + tipo ────────────────────────────────
created = 0
for aprovador, tipo in sorted(all_combinations):
    safe_name = INVALID_CHARS.sub("-", aprovador)
    safe_tipo = tipo.capitalize()  # "Offshore" ou "Onshore"
    output_path = os.path.join(
        OUTPUT_DIR, safe_tipo,
        f"Logística PRIO {safe_tipo} - {safe_name}.xlsx",
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, data in sheet_data.items():
            df = data["df"]
            aprovador_col = data["aprovador_col"]

            filtered = df[
                (df[aprovador_col] == aprovador) & (df[TIPO_COL] == tipo)
            ]
            if not filtered.empty:
                filtered.to_excel(writer, sheet_name=sheet_name, index=False)

        # Se nenhuma aba foi escrita, o arquivo fica vazio — pular
        if not writer.book.worksheets:
            continue

        for ws in writer.book.worksheets:
            for cell in ws[1]:
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT

            header_map = {cell.value: cell.column for cell in ws[1]}
            ws_name = ws.title

            for col_name in sheet_data[ws_name]["valor_cols"]:
                col_idx = header_map.get(col_name)
                if col_idx is None:
                    continue
                for row_idx in range(2, ws.max_row + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    if cell.value is not None:
                        cell.number_format = BRL_FORMAT

            for col_name in sheet_data[ws_name]["date_cols"]:
                col_idx = header_map.get(col_name)
                if col_idx is None:
                    continue
                for row_idx in range(2, ws.max_row + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    if cell.value is not None:
                        cell.number_format = DATE_FORMAT

    created += 1
    print(f"  [{created}] {safe_tipo}/{safe_name}")

print(f"\n{'=' * 60}")
print(f"  Concluído! {created} arquivos gerados.")
print(f"{'=' * 60}")
input("\nPressione ENTER para sair...")
