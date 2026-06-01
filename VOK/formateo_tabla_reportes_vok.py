
# formateo_tabla_reportes_vok.py
# Modulo para aplicar estilos a tablas de reportes en Excel
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from openpyxl.cell.cell import MergedCell

# Bordes predefinidos
THIN = Side(border_style="thin", color="000000")
MEDIUM = Side(border_style="medium", color="000000")
THICK = Side(border_style="thick", color="000000")


# ------------------------------------------------------------
# AUTO-FIT de columnas
# ------------------------------------------------------------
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
# APLICAR FORMATO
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
    # --------------------------------------------------------
    # COMBINAR CELDAS DEL TITULO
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
    # ENCABEZADOS
    # --------------------------------------------------------
    for col in range(start_col, end_col + 1):
        try:
            cell = ws.cell(row=header_row, column=col)
            cell.font = Font(name="Calibri", size=9, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if col != start_col:
                val = cell.value
                if isinstance(val, (datetime, date)):
                    cell.number_format = "yyyy-mm-dd"
                else:
                    try:
                        if isinstance(val, str) and val.strip():
                            parsed = datetime.strptime(val.strip(), "%Y-%m-%d")
                            cell.value = parsed
                            cell.number_format = "yyyy-mm-dd"
                    except Exception:
                        cell.number_format = "@"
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

            if c > start_col and (cell.value is None or cell.value == "") and treat_blanks_as_zero:
                try:
                    cell.value = 0
                except Exception:
                    pass

            if isinstance(cell.value, (datetime, date)):
                try:
                    cell.number_format = "yyyy-mm-dd"
                except Exception:
                    pass

            if c > start_col:
                if isinstance(cell.value, str):
                    try:
                        fv = float(cell.value.replace(",", "."))
                        cell.value = fv
                    except Exception:
                        pass
                try:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0%"
                except Exception:
                    pass

            try:
                cell.font = Font(name="Calibri", size=9)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            except Exception:
                pass

    # --------------------------------------------------------
    # BORDES generales
    # --------------------------------------------------------
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            try:
                ws.cell(row=r, column=c).border = Border(
                    top=THIN, bottom=THIN, left=THIN, right=THIN
                )
            except Exception:
                pass

    # Contornos
    for c in range(start_col, end_col + 1):
        try:
            ws.cell(row=start_row, column=c).border = Border(
                left=ws.cell(row=start_row, column=c).border.left,
                right=ws.cell(row=start_row, column=c).border.right,
                top=MEDIUM,
                bottom=ws.cell(row=start_row, column=c).border.bottom,
            )
        except Exception:
            pass
        try:
            ws.cell(row=end_row, column=c).border = Border(
                left=ws.cell(row=end_row, column=c).border.left,
                right=ws.cell(row=end_row, column=c).border.right,
                top=ws.cell(row=end_row, column=c).border.top,
                bottom=THICK,
            )
        except Exception:
            pass

    for r in range(start_row, end_row + 1):
        try:
            ws.cell(row=r, column=start_col).border = Border(
                left=MEDIUM,
                right=ws.cell(row=r, column=start_col).border.right,
                top=ws.cell(row=r, column=start_col).border.top,
                bottom=ws.cell(row=r, column=start_col).border.bottom,
            )
        except Exception:
            pass
        try:
            ws.cell(row=r, column=end_col).border = Border(
                left=ws.cell(row=r, column=end_col).border.left,
                right=THICK,
                top=ws.cell(row=r, column=end_col).border.top,
                bottom=ws.cell(row=r, column=end_col).border.bottom,
            )
        except Exception:
            pass

    # --------------------------------------------------------
    # BLOQUES DE BORDES ADICIONALES
    # --------------------------------------------------------
    try:
        first_data_row = header_row + 1
        last_data_row = end_row - 1
        if last_data_row >= first_data_row:
            for c in range(start_col, end_col + 1):
                try:
                    cell_top = ws.cell(row=first_data_row, column=c)
                    cell_top.border = Border(
                        left=cell_top.border.left,
                        right=cell_top.border.right,
                        top=MEDIUM,
                        bottom=cell_top.border.bottom,
                    )
                except Exception:
                    pass
                try:
                    cell_bottom = ws.cell(row=last_data_row, column=c)
                    cell_bottom.border = Border(
                        left=cell_bottom.border.left,
                        right=cell_bottom.border.right,
                        top=cell_bottom.border.top,
                        bottom=MEDIUM,
                    )
                except Exception:
                    pass
    except Exception:
        pass

    # --------------------------------------------------------
    # Identificar encabezados en header_row
    # --------------------------------------------------------
    headers = []
    for c in range(start_col, end_col + 1):
        try:
            v = ws.cell(row=header_row, column=c).value
            headers.append("" if v is None else str(v).strip())
        except Exception:
            headers.append("")

    # Buscar columna 'min'
    min_col = None
    for idx, h in enumerate(headers):
        if h and h.strip().lower() in ("min", "min.", "minimum", "minimo"):
            min_col = start_col + idx
            break
    if min_col is None:
        min_col = end_col

    # Buscar columna 'Promedio'
    prom_col = None
    for idx, h in enumerate(headers):
        if h and h.strip().lower() in ("promedio", "prom", "average", "% vok", "% logueo", "prom acot"):
            prom_col = start_col + idx
            break
    if prom_col is None:
        prom_col = min_col - 1 if (min_col - 1) >= (start_col + 1) else start_col + 1

    first_date_col = start_col + 1
    last_date_col = prom_col - 1
    if last_date_col < first_date_col:
        date_cols = []
    else:
        date_cols = list(range(first_date_col, last_date_col + 1))

    min_col_letter = get_column_letter(min_col)
    first_data_row = header_row + 1
    last_data_row = end_row - 1

    # --------------------------------------------------------
    # BORDES MEDIUM a los costados de la seccion de fechas
    # --------------------------------------------------------
    try:
        if last_date_col >= first_date_col:
            for r in range(header_row, end_row + 1):
                try:
                    cell_l = ws.cell(row=r, column=first_date_col)
                    cell_l.border = Border(
                        left=MEDIUM,
                        right=cell_l.border.right,
                        top=cell_l.border.top,
                        bottom=cell_l.border.bottom,
                    )
                except Exception:
                    pass
            for r in range(header_row, end_row + 1):
                try:
                    cell_r = ws.cell(row=r, column=last_date_col)
                    cell_r.border = Border(
                        left=cell_r.border.left,
                        right=MEDIUM,
                        top=cell_r.border.top,
                        bottom=cell_r.border.bottom,
                    )
                except Exception:
                    pass
    except Exception:
        pass

    # --------------------------------------------------------
    # 1) ESCALA DE COLORES EN COLUMNAS DE FECHA
    # --------------------------------------------------------
    if date_cols:
        first = date_cols[0]
        last = date_cols[-1]
        start_rr = header_row + 1
        end_rr = end_row - 1 if end_row - 1 >= start_rr else None
        if end_rr:
            rng_dates = f"{get_column_letter(first)}{start_rr}:{get_column_letter(last)}{end_rr}"
            try:
                ws.conditional_formatting.add(
                    rng_dates,
                    ColorScaleRule(
                        start_type="min", start_color="FF0000",
                        mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                        end_type="max", end_color="00AA00",
                    ),
                )
            except Exception:
                pass

    # --------------------------------------------------------
    # 2) TEXTO + RELLENO rojo cuando fecha < min (por columna)
    # --------------------------------------------------------
    fill_red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    font_red = Font(color="9C0006", bold=True)

    for col in date_cols:
        col_letter = get_column_letter(col)
        start_rr = header_row + 1
        end_rr = end_row - 1 if end_row - 1 >= start_rr else None
        if not end_rr:
            continue
        rng = f"{col_letter}{start_rr}:{col_letter}{end_rr}"
        try:
            formula = f"=INDIRECT(\"{col_letter}\"&ROW())<INDIRECT(\"{min_col_letter}\"&ROW())"
            try:
                ws.conditional_formatting.add(
                    rng, FormulaRule(formula=[formula], font=font_red, fill=fill_red),
                )
            except Exception:
                try:
                    ws.conditional_formatting.add(
                        rng, FormulaRule(formula=[formula], font=font_red),
                    )
                except Exception:
                    pass
        except Exception:
            pass

    # --------------------------------------------------------
    # 3) ESCALA DE COLORES en columna PROMEDIO
    # --------------------------------------------------------
    try:
        if prom_col >= start_col + 1 and prom_col <= end_col - 1:
            prom_letter = get_column_letter(prom_col)
            start_rr = header_row + 1
            end_rr = end_row - 1 if end_row - 1 >= start_rr else None
            if end_rr:
                rng_prom_col = f"{prom_letter}{start_rr}:{prom_letter}{end_rr}"
                try:
                    ws.conditional_formatting.add(
                        rng_prom_col,
                        ColorScaleRule(
                            start_type="min", start_color="FF0000",
                            mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                            end_type="max", end_color="00AA00",
                        ),
                    )
                except Exception:
                    pass
    except Exception:
        pass

    # --------------------------------------------------------
    # 4) ESCALA DE COLORES en FILA de PROMEDIO (ultima fila)
    # --------------------------------------------------------
    if date_cols:
        first = date_cols[0]
        last = date_cols[-1]
        rng_prom_row = f"{get_column_letter(first)}{end_row}:{get_column_letter(last)}{end_row}"
        try:
            ws.conditional_formatting.add(
                rng_prom_row,
                ColorScaleRule(
                    start_type="min", start_color="FF0000",
                    mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                    end_type="max", end_color="00AA00",
                ),
            )
        except Exception:
            pass

    # ========================================================
    # 9) REGLA VALOR < MIN (ALTO CONTRASTE)
    # ========================================================
    fill_red = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    font_white = Font(color="FFFFFF", bold=True)
    min_letter = get_column_letter(min_col)

    for col in date_cols:
        col_letter = get_column_letter(col)
        rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
        formula = f"=INDIRECT(\"{col_letter}\"&ROW())<INDIRECT(\"{min_letter}\"&ROW())"
        ws.conditional_formatting.add(
            rng, FormulaRule(formula=[formula], font=font_white, fill=fill_red),
        )

    # ========================================================
    # 9B) REGLA VALOR == MIN (SOLO NEGRITA)
    # ========================================================
    font_bold_only = Font(bold=True)

    for col in date_cols:
        col_letter = get_column_letter(col)
        rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
        formula_equal = f"=INDIRECT(\"{col_letter}\"&ROW())=INDIRECT(\"{min_letter}\"&ROW())"
        ws.conditional_formatting.add(
            rng, FormulaRule(formula=[formula_equal], font=font_bold_only),
        )

    # --------------------------------------------------------
    # AUTO-FIT final
    # --------------------------------------------------------
    _autofit_columns(ws)

    return True
