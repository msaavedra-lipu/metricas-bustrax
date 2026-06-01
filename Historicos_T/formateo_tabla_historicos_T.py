
# formateo_tabla_historicos_T.py
# Estilos Excel para el reporte Historicos T.
# Columnas de conteo (NO, SI, en blanco, Total general) → formato entero.
# Columnas de razon (Si vs Total, Si vs SiNo) → formato porcentaje con escala de color.
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from openpyxl.cell.cell import MergedCell

THIN = Side(border_style="thin", color="000000")
MEDIUM = Side(border_style="medium", color="000000")
THICK = Side(border_style="thick", color="000000")

_COUNT_HEADERS = {"no", "si", "(en blanco)", "total general"}
_PCT_HEADERS   = {"si vs total", "si vs sino"}


def _autofit_columns(ws, extra=2):
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if isinstance(cell, MergedCell) or cell.value is None:
                continue
            v = cell.value
            fmt = getattr(cell, "number_format", "") or ""
            try:
                if isinstance(v, (int, float)) and "%" in fmt:
                    disp = f"{int(round(float(v) * 100))}%"
                else:
                    disp = str(v)
            except Exception:
                disp = str(v)
            if len(disp) > max_len:
                max_len = len(disp)
        if max_len > 0:
            ws.column_dimensions[col_letter].width = max(max_len + 1, 6)


def aplicar_formato_tabla(
    ws,
    start_row,
    start_col,
    end_row,
    end_col,
    header_row,
    titulo=None,
    treat_blanks_as_zero=True,
):
    # --------------------------------------------------------
    # TITULO
    # --------------------------------------------------------
    if titulo is not None and header_row > start_row:
        try:
            ws.merge_cells(
                start_row=start_row, start_column=start_col,
                end_row=start_row, end_column=end_col,
            )
        except Exception:
            pass
        title_cell = ws.cell(row=start_row, column=start_col)
        if not title_cell.value:
            title_cell.value = titulo
        title_cell.font = Font(name="Calibri", size=11, bold=True)
        title_cell.alignment = Alignment(horizontal="center", vertical="center")

    # --------------------------------------------------------
    # Identificar tipo de columna por header
    # --------------------------------------------------------
    col_type = {}   # col_index → "count" | "pct" | "label"
    pct_cols = []
    for col in range(start_col, end_col + 1):
        h = str(ws.cell(row=header_row, column=col).value or "").strip().lower()
        if h in _PCT_HEADERS:
            col_type[col] = "pct"
            pct_cols.append(col)
        elif h in _COUNT_HEADERS:
            col_type[col] = "count"
        else:
            col_type[col] = "label"

    # --------------------------------------------------------
    # ENCABEZADOS
    # --------------------------------------------------------
    for col in range(start_col, end_col + 1):
        try:
            cell = ws.cell(row=header_row, column=col)
            cell.font = Font(name="Calibri", size=9, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        except Exception:
            continue

    # --------------------------------------------------------
    # DATOS
    # --------------------------------------------------------
    for r in range(header_row + 1, end_row + 1):
        for c in range(start_col, end_col + 1):
            try:
                cell = ws.cell(row=r, column=c)
            except Exception:
                continue

            ctype = col_type.get(c, "label")

            if ctype == "count":
                if cell.value is None and treat_blanks_as_zero:
                    try:
                        cell.value = 0
                    except Exception:
                        pass
                try:
                    if isinstance(cell.value, float) and cell.value == int(cell.value):
                        cell.value = int(cell.value)
                    cell.number_format = "#,##0"
                except Exception:
                    pass

            elif ctype == "pct":
                try:
                    if isinstance(cell.value, str):
                        try:
                            cell.value = float(cell.value.replace(",", "."))
                        except Exception:
                            pass
                    cell.number_format = "0.0%"
                except Exception:
                    pass

            try:
                cell.font = Font(name="Calibri", size=9)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            except Exception:
                pass

    # --------------------------------------------------------
    # BORDES GENERALES (thin en todo)
    # --------------------------------------------------------
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            try:
                ws.cell(row=r, column=c).border = Border(
                    top=THIN, bottom=THIN, left=THIN, right=THIN
                )
            except Exception:
                pass

    # Contorno exterior
    for c in range(start_col, end_col + 1):
        try:
            cell = ws.cell(row=start_row, column=c)
            cell.border = Border(left=cell.border.left, right=cell.border.right, top=MEDIUM, bottom=cell.border.bottom)
        except Exception:
            pass
        try:
            cell = ws.cell(row=end_row, column=c)
            cell.border = Border(left=cell.border.left, right=cell.border.right, top=cell.border.top, bottom=THICK)
        except Exception:
            pass
    for r in range(start_row, end_row + 1):
        try:
            cell = ws.cell(row=r, column=start_col)
            cell.border = Border(left=MEDIUM, right=cell.border.right, top=cell.border.top, bottom=cell.border.bottom)
        except Exception:
            pass
        try:
            cell = ws.cell(row=r, column=end_col)
            cell.border = Border(left=cell.border.left, right=THICK, top=cell.border.top, bottom=cell.border.bottom)
        except Exception:
            pass

    # Borde medium entre datos y total (penultima fila)
    first_data_row = header_row + 1
    last_data_row  = end_row - 1
    if last_data_row >= first_data_row:
        for c in range(start_col, end_col + 1):
            try:
                cell = ws.cell(row=first_data_row, column=c)
                cell.border = Border(left=cell.border.left, right=cell.border.right, top=MEDIUM, bottom=cell.border.bottom)
            except Exception:
                pass
            try:
                cell = ws.cell(row=last_data_row, column=c)
                cell.border = Border(left=cell.border.left, right=cell.border.right, top=cell.border.top, bottom=MEDIUM)
            except Exception:
                pass

    # --------------------------------------------------------
    # ESCALA DE COLOR en columnas de porcentaje (datos, sin total)
    # --------------------------------------------------------
    if pct_cols and last_data_row >= first_data_row:
        for col in pct_cols:
            col_letter = get_column_letter(col)
            rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
            try:
                ws.conditional_formatting.add(
                    rng,
                    ColorScaleRule(
                        start_type="min",  start_color="FF0000",
                        mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                        end_type="max",    end_color="00AA00",
                    ),
                )
            except Exception:
                pass

    # Escala en la fila de total (ultima fila) para columnas pct
    if pct_cols:
        for col in pct_cols:
            col_letter = get_column_letter(col)
            rng_total = f"{col_letter}{end_row}:{col_letter}{end_row}"
            try:
                ws.conditional_formatting.add(
                    rng_total,
                    ColorScaleRule(
                        start_type="min",  start_color="FF0000",
                        mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                        end_type="max",    end_color="00AA00",
                    ),
                )
            except Exception:
                pass

    # --------------------------------------------------------
    # AUTO-FIT
    # --------------------------------------------------------
    _autofit_columns(ws)

    return True
