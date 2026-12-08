import json
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config import DIR_PARAMETROS


def cargar_uvt(ruta_params: Path = None) -> float:
    if ruta_params is None:
        ruta_params = DIR_PARAMETROS / "parametros.json"
    if not ruta_params.exists():
        raise FileNotFoundError(f"No se encuentra el archivo de parametros: {ruta_params}")
    with open(ruta_params, "r", encoding="utf-8") as f:
        return json.load(f)["uvt"]


def normalizar_nombre_columna(nombre: str) -> str:
    nombre = str(nombre).lower().strip()
    for src, dst in [
        ("á", "a"), ("ä", "a"),
        ("é", "e"), ("ë", "e"),
        ("í", "i"), ("ï", "i"),
        ("ó", "o"), ("ö", "o"),
        ("ú", "u"), ("ü", "u"),
    ]:
        nombre = nombre.replace(src, dst)
    return re.sub(r"[^a-z0-9_]", "_", nombre)


def tiene_encabezado(df: pd.DataFrame) -> bool:
    primera_fila = df.iloc[0]
    valores_numericos = sum(
        1 for v in primera_fila if isinstance(v, (int, float)) and not pd.isna(v)
    )
    return valores_numericos < len(primera_fila) * 0.5


# ============================================================
# FORMATO EXCEL
# ============================================================
def aplicar_formato_excel(ruta_archivo: Path):
    wb = load_workbook(ruta_archivo)
    ws = wb.active

    COLOR_HEADER_BG = "1E3A5F"
    COLOR_HEADER_FG = "FFFFFF"
    COLOR_VERDE     = "C6EFCE"
    COLOR_NARANJA   = "FFCC99"
    COLOR_ROJO      = "FFC7CE"

    header_fill  = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    header_font  = Font(bold=True, color=COLOR_HEADER_FG, name="Calibri", size=11)
    center_align = Alignment(horizontal="center", vertical="center")
    left_align   = Alignment(horizontal="left",   vertical="center")
    thin_border  = Border(
        bottom=Side(style="thin", color="C9D6E3"),
        right=Side(style="thin",  color="C9D6E3"),
    )

    max_row = ws.max_row
    max_col = ws.max_column

    ws.row_dimensions[1].height = 28
    for col in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill      = header_fill
        cell.font      = header_font
        cell.alignment = center_align
        cell.border    = thin_border

    for row in range(2, max_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font      = Font(name="Calibri", size=10)
            cell.alignment = center_align if col != 2 else left_align
            cell.border    = thin_border

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                val_len = len(str(cell.value)) if cell.value is not None else 0
                max_len = max(max_len, val_len)
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 40)

    ws.freeze_panes = "A2"

    col_diff_idx = None
    for idx, cell in enumerate(ws[1], start=1):
        if cell.value == "Diferencia":
            col_diff_idx = idx
            break

    if col_diff_idx:
        for row in range(2, max_row + 1):
            cell = ws.cell(row=row, column=col_diff_idx)
            valor = cell.value
            if isinstance(valor, (int, float)):
                if valor == 0:
                    cell.fill = PatternFill("solid", fgColor=COLOR_VERDE)
                elif 1 <= valor <= 999:
                    cell.fill = PatternFill("solid", fgColor=COLOR_NARANJA)
                elif valor >= 1000 or valor < 0:
                    cell.fill = PatternFill("solid", fgColor=COLOR_ROJO)

    wb.save(ruta_archivo)
    wb.close()
