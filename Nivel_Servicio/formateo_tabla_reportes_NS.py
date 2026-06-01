
# formateo_tabla_reportes_NS.py
# Version corregida para NS v9+

from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from openpyxl.cell.cell import MergedCell

# ------------------------------------------------------------
# DEFINICION DE BORDES
# ------------------------------------------------------------
THIN = Side(border_style="thin", color="000000")
MEDIUM = Side(border_style="medium", color="000000")
THICK = Side(border_style="thick", color="000000")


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
                if isinstance(v, (datetime, date)) and "yyyy" in fmt.lower():
                    disp = v.strftime("%Y-%m-%d")
                elif isinstance(v, (int, float)) and "%" in fmt:
                    disp = f"{int(round(float(v) * 100))}%"
                else:
                    disp = str(v)
            except Exception:
                disp = str(v)
            if len(disp) > max_len:
                max_len = len(disp)
        if max_len > 0:
            ws.column_dimensions[col_letter].width = max(max_len + 1, 6)


# ------------------------------------------------------------
# FUNCION PRINCIPAL
# ------------------------------------------------------------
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

    # ========================================================
    # 0) COMBINAR CELDAS DEL TITULO
    # ========================================================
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

    # ========================================================
    # 1) ENCABEZADOS
    # ========================================================
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = Font(name="Calibri", size=9, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

        if col != start_col:
            val = cell.value
            if isinstance(val, (datetime, date)):
                cell.number_format = "yyyy-mm-dd"
            elif isinstance(val, str):
                try:
                    parsed = datetime.strptime(val.strip(), "%Y-%m-%d")
                    cell.value = parsed
                    cell.number_format = "yyyy-mm-dd"
                except Exception:
                    pass

    # ========================================================
    # 2) DATOS Y FORMATO %
    # ========================================================
    for r in range(header_row + 1, end_row + 1):
        for c in range(start_col, end_col + 1):

            cell = ws.cell(row=r, column=c)

            if (
                c > start_col
                and (cell.value is None or cell.value == "")
                and treat_blanks_as_zero
            ):
                cell.value = 0

            if isinstance(cell.value, (int, float)) and c > start_col:
                cell.number_format = "0%"

            cell.font = Font(name="Calibri", size=9)
            cell.alignment = Alignment(horizontal="center", vertical="center")

    # ========================================================
    # 3) BORDES BASE (THIN)
    # ========================================================
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            ws.cell(row=r, column=c).border = Border(
                top=THIN, bottom=THIN, left=THIN, right=THIN
            )

    # ========================================================
    # 4) CONTORNO EXTERNO CONTINUO
    # ========================================================
    for c in range(start_col, end_col + 1):
        ws.cell(row=start_row, column=c).border = Border(
            top=THICK, left=THIN, right=THIN, bottom=THIN
        )
        ws.cell(row=end_row, column=c).border = Border(
            bottom=THICK, left=THIN, right=THIN, top=THIN
        )

    for r in range(start_row, end_row + 1):
        ws.cell(row=r, column=start_col).border = Border(
            left=THICK, top=ws.cell(row=r, column=start_col).border.top,
            bottom=ws.cell(row=r, column=start_col).border.bottom,
            right=THIN
        )
        ws.cell(row=r, column=end_col).border = Border(
            right=THICK, top=ws.cell(row=r, column=end_col).border.top,
            bottom=ws.cell(row=r, column=end_col).border.bottom,
            left=THIN
        )

    # ========================================================
    # 5) IDENTIFICAR COLUMNAS CLAVE
    # ========================================================
    headers = []
    for c in range(start_col, end_col + 1):
        v = ws.cell(row=header_row, column=c).value
        headers.append("" if v is None else str(v).strip().lower())

    min_col = None
    acum_col = None

    for idx, h in enumerate(headers):
        if h in ("min", "min.", "minimo", "minimum"):
            min_col = start_col + idx
        if h in ("acumulado", "acum", "total acumulado"):
            acum_col = start_col + idx

    if min_col is None:
        min_col = end_col

    if acum_col is None:
        acum_col = min_col - 1

    first_date_col = start_col + 1
    last_date_col = acum_col - 1

    date_cols = (
        list(range(first_date_col, last_date_col + 1))
        if last_date_col >= first_date_col
        else []
    )

    # ========================================================
    # 6) INTERLINEADO HORIZONTAL (MEDIUM)
    # ========================================================
    first_data_row = header_row + 1
    last_data_row = end_row - 1

    if last_data_row >= first_data_row:
        for c in range(start_col, end_col + 1):

            ws.cell(row=first_data_row, column=c).border = Border(
                top=MEDIUM,
                bottom=ws.cell(row=first_data_row, column=c).border.bottom,
                left=ws.cell(row=first_data_row, column=c).border.left,
                right=ws.cell(row=first_data_row, column=c).border.right,
            )

            ws.cell(row=last_data_row, column=c).border = Border(
                bottom=MEDIUM,
                top=ws.cell(row=last_data_row, column=c).border.top,
                left=ws.cell(row=last_data_row, column=c).border.left,
                right=ws.cell(row=last_data_row, column=c).border.right,
            )

    # ========================================================
    # 7) INTERLINEADO VERTICAL ENTRE FECHAS Y ACUMULADO
    # ========================================================
    if last_date_col >= first_date_col:
        for r in range(header_row, end_row + 1):
            ws.cell(row=r, column=last_date_col).border = Border(
                right=MEDIUM,
                left=ws.cell(row=r, column=last_date_col).border.left,
                top=ws.cell(row=r, column=last_date_col).border.top,
                bottom=ws.cell(row=r, column=last_date_col).border.bottom,
            )

            ws.cell(row=r, column=acum_col).border = Border(
                left=MEDIUM,
                right=ws.cell(row=r, column=acum_col).border.right,
                top=ws.cell(row=r, column=acum_col).border.top,
                bottom=ws.cell(row=r, column=acum_col).border.bottom,
            )

    # ========================================================
    # 8) ESCALA DE COLORES EN FECHAS
    # ========================================================
    if date_cols:
        rng = f"{get_column_letter(first_date_col)}{first_data_row}:{get_column_letter(last_date_col)}{last_data_row}"

        ws.conditional_formatting.add(
            rng,
            ColorScaleRule(
                start_type="min",
                start_color="FF0000",
                mid_type="percentile",
                mid_value=50,
                mid_color="FFFFFF",
                end_type="max",
                end_color="00AA00",
            ),
        )

    # ========================================================
    # 9) REGLA VALOR < MIN  (ALTO CONTRASTE)
    # ========================================================
    fill_red = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    font_white = Font(color="FFFFFF", bold=True)

    min_letter = get_column_letter(min_col)

    for col in date_cols:
        col_letter = get_column_letter(col)
        rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
        formula = f"=INDIRECT(\"{col_letter}\"&ROW())<INDIRECT(\"{min_letter}\"&ROW())"

        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[formula], font=font_white, fill=fill_red),
        )

    # ========================================================
    # 9B) REGLA VALOR == MIN  (SOLO NEGRITA)
    # ========================================================
    font_bold_only = Font(bold=True)

    for col in date_cols:
        col_letter = get_column_letter(col)
        rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"

        formula_equal = f"=INDIRECT(\"{col_letter}\"&ROW())=INDIRECT(\"{min_letter}\"&ROW())"

        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[formula_equal], font=font_bold_only),
        )

    # ========================================================
    # 10) ESCALA EN COLUMNA ACUMULADO
    # ========================================================
    acum_letter = get_column_letter(acum_col)
    rng_acum = f"{acum_letter}{first_data_row}:{acum_letter}{last_data_row}"

    ws.conditional_formatting.add(
        rng_acum,
        ColorScaleRule(
            start_type="min",
            start_color="FF0000",
            mid_type="percentile",
            mid_value=50,
            mid_color="FFFFFF",
            end_type="max",
            end_color="00AA00",
        ),
    )

    # ========================================================
    # 11) ESCALA EN FILA ACUMULADO
    # ========================================================
    if date_cols:
        rng_row = f"{get_column_letter(first_date_col)}{end_row}:{get_column_letter(last_date_col)}{end_row}"
        ws.conditional_formatting.add(
            rng_row,
            ColorScaleRule(
                start_type="min",
                start_color="FF0000",
                mid_type="percentile",
                mid_value=50,
                mid_color="FFFFFF",
                end_type="max",
                end_color="00AA00",
            ),
        )

    # ========================================================
    # 12) AUTO-FIT FINAL
    # ========================================================
    _autofit_columns(ws)

    return True
