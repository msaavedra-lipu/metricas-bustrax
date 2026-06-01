
# formateo_tabla_CdeV.py
# Módulo de formato visual para el reporte de Creación de Viajes

from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from datetime import datetime, date

# ── Colores ──────────────────────────────────────────────────
COLOR_TITLE_BG  = "1F4E79"   # azul marino oscuro (título)
COLOR_TITLE_FG  = "FFFFFF"   # blanco
COLOR_ROW_ALT   = "DCE6F1"   # azul muy claro (filas alternadas)
COLOR_TOTAL_BG  = "BDD7EE"   # azul claro (fila Total general)

# ── Bordes ───────────────────────────────────────────────────
_THIN   = Side(border_style="thin",   color="B8CCE4")
_MEDIUM = Side(border_style="medium", color="1F4E79")
_NONE   = Side(border_style=None)

_BORDER_DATA  = Border(top=_THIN,   bottom=_THIN,   left=_THIN,   right=_THIN)
_BORDER_HEAD  = Border(top=_MEDIUM, bottom=_MEDIUM, left=_THIN,   right=_THIN)
_BORDER_TOTAL = Border(top=_MEDIUM, bottom=_MEDIUM, left=_THIN,   right=_THIN)


def aplicar_formato_CdeV(ws, titulo: str = "CREACION DE VIAJES") -> None:
    """
    Aplica formato a la hoja `ws` asumiendo:
      Fila 1  : vacía -> se convierte en título (merged, azul marino)
      Fila 2  : encabezados (Unidad de Negocio | fechas ...)
      Filas 3..N-1 : datos por unidad de negocio
      Fila N  : "Total general"
    """
    n_rows = ws.max_row
    n_cols = ws.max_column

    # FILA 1 — TÍTULO
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    title_cell = ws.cell(row=1, column=1)
    title_cell.value     = titulo
    title_cell.font      = Font(name="Calibri", size=12, bold=True, color=COLOR_TITLE_FG)
    title_cell.fill      = PatternFill(fill_type="solid", fgColor=COLOR_TITLE_BG)
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 22

    # FILA 2 — ENCABEZADOS
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=2, column=c)
        cell.font      = Font(name="Calibri", size=10, bold=True)
        cell.alignment = Alignment(
            horizontal="left" if c == 1 else "center",
            vertical="center"
        )
        cell.border = _BORDER_HEAD

        if c > 1:
            val = cell.value
            if isinstance(val, (datetime, date)):
                cell.number_format = "DD/MM/YYYY"
            elif isinstance(val, str):
                try:
                    cell.value = datetime.strptime(val.strip(), "%Y-%m-%d")
                    cell.number_format = "DD/MM/YYYY"
                except Exception:
                    pass

    ws.row_dimensions[2].height = 18
    ws.auto_filter.ref = f"A2:{get_column_letter(n_cols)}2"

    # FILAS 3..N — DATOS Y TOTAL GENERAL
    fill_white = PatternFill(fill_type="solid", fgColor="FFFFFF")
    fill_alt   = PatternFill(fill_type="solid", fgColor=COLOR_ROW_ALT)
    fill_total = PatternFill(fill_type="solid", fgColor=COLOR_TOTAL_BG)

    for r in range(3, n_rows + 1):
        is_total = (r == n_rows)
        fill     = fill_total if is_total else (fill_white if (r % 2 == 0) else fill_alt)
        border   = _BORDER_TOTAL if is_total else _BORDER_DATA

        for c in range(1, n_cols + 1):
            cell           = ws.cell(row=r, column=c)
            cell.fill      = fill
            cell.border    = border
            cell.font      = Font(name="Calibri", size=10, bold=is_total)
            if c == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            else:
                cell.alignment    = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0"

        ws.row_dimensions[r].height = 16

    # ANCHOS DE COLUMNA
    for col_idx in range(1, n_cols + 1):
        col_letter = get_column_letter(col_idx)
        first_cell = ws.cell(row=1, column=col_idx)
        if isinstance(first_cell, MergedCell):
            continue

        max_len = 0
        for r in range(2, n_rows + 1):
            v = ws.cell(row=r, column=col_idx).value
            if v is not None:
                display = v.strftime("%d/%m/%Y") if isinstance(v, (datetime, date)) else str(v)
                max_len = max(max_len, len(display))

        ws.column_dimensions[col_letter].width = max(max_len + 2, 10)
