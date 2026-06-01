#!/usr/bin/env python3
"""
procesar_Historicos_T.py
Cruza Historicos T (RID=27), Viajes (RID=10) y Rutas (RID=1) para generar
un reporte Excel con pivot de enc (SI/NO/en blanco) por codigo de unidad.

Formulas replicadas del Excel de referencia:
  Rutas  llave = client + "-" + shift + "-" + route
  Viajes Llave = group  + "-" + shift + "-" + des
  ruleta       = VLOOKUP(Llave_viaje -> rutas.llave -> roulette)   [0 si no encontrado]
  vok          = 1 si start_status + end_status == "donedone"
  enc          = VLOOKUP(id_viaje -> historicos_T.viaje -> enc)    ["" si no encontrado]

Filtros aplicados (equivalentes a hoja "td" del Excel de referencia):
  Tipo de Viaje = "N"
  shift         = "IN"
  ruleta        = 0
  vok           = 1
  status        < 9
"""

import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

try:
    from . import formateo_tabla_historicos_T as ftr
except ImportError:
    sys.path.insert(0, str(Path(__file__).parent))
    import formateo_tabla_historicos_T as ftr  # noqa: E402

if getattr(sys, 'frozen', False):
    OUTPUT_DIR = Path(sys.executable).parent / "Historicos_T" / "output"
else:
    OUTPUT_DIR = Path(__file__).parent / "output"

OUTPUT_PREFIX = "HT_v1"


def read_csv_try(path):
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return pd.read_csv(path, encoding=enc)
        except UnicodeDecodeError:
            continue
        except Exception as e:
            print(f"  No se pudo leer {path}: {e}")
            return None
    print(f"  No se pudo leer {path} con ningun encoding conocido")
    return None


def _link(path):
    uri = "file:///" + str(path).replace("\\", "/")
    return f"\033]8;;{uri}\033\\{path}\033]8;;\033\\"


def main(hist_file_path=None, viajes_file_path=None, rutas_file_path=None):
    if hist_file_path is None or viajes_file_path is None or rutas_file_path is None:
        if len(sys.argv) != 4:
            print(f"Uso: python {sys.argv[0]} <historicos_T.csv> <viajes.csv> <rutas.csv>")
            sys.exit(1)
        hist_file_path  = sys.argv[1]
        viajes_file_path = sys.argv[2]
        rutas_file_path  = sys.argv[3]

    for p in (hist_file_path, viajes_file_path, rutas_file_path):
        if not os.path.exists(p):
            print(f"  No existe: {p}")
            sys.exit(1)

    hist   = read_csv_try(hist_file_path)
    viajes = read_csv_try(viajes_file_path)
    rutas  = read_csv_try(rutas_file_path)

    if hist is None or viajes is None or rutas is None:
        sys.exit(1)

    print("  Procesando datos...")

    # ---- LLAVES ----
    # Rutas: client + "-" + shift + "-" + route
    rutas["llave"] = (
        rutas.get("client", pd.Series(dtype=str)).astype(str) + "-" +
        rutas.get("shift",  pd.Series(dtype=str)).astype(str) + "-" +
        rutas.get("route",  pd.Series(dtype=str)).astype(str)
    )

    # Viajes: group + "-" + shift + "-" + des
    viajes["Llave"] = (
        viajes.get("group", pd.Series(dtype=str)).astype(str) + "-" +
        viajes.get("shift", pd.Series(dtype=str)).astype(str) + "-" +
        viajes.get("des",   pd.Series(dtype=str)).astype(str)
    )

    llave_dict = (
        rutas.drop_duplicates(subset=["llave"])
             .set_index("llave")["roulette"]
             .to_dict()
        if "roulette" in rutas.columns else {}
    )

    viajes["Ruleta"] = pd.to_numeric(
        viajes["Llave"].map(llave_dict).fillna(0), errors="coerce"
    ).fillna(0)

    # ---- VOK y STATUS ----
    viajes["vok"] = (
        (viajes.get("start_status", pd.Series(dtype=str)).astype(str) +
         viajes.get("end_status",   pd.Series(dtype=str)).astype(str)) == "donedone"
    ).astype(int)

    viajes["status_num"] = pd.to_numeric(
        viajes.get("status", pd.Series(dtype=str)), errors="coerce"
    )

    # ---- FILTROS SOBRE VIAJES ----
    mask = (
        (viajes.get("Tipo de Viaje") == "N") &
        (viajes.get("shift") == "IN") &
        (viajes["Ruleta"] == 0) &
        (viajes["vok"] == 1) &
        (viajes["status_num"] < 9)
    )
    filtro = viajes[mask].copy()
    print(f"  Viajes filtrados (N, IN, ruleta=0, vok=1, status<9): {len(filtro)}")

    # ---- JOIN CON HISTORICOS T (enc y code) ----
    hist_merge = hist[["viaje", "enc", "code"]].copy()
    hist_merge["viaje"] = pd.to_numeric(hist_merge["viaje"], errors="coerce")
    hist_merge = hist_merge.drop_duplicates(subset=["viaje"])

    filtro["id_num"] = pd.to_numeric(filtro.get("id"), errors="coerce")
    filtro = filtro.merge(hist_merge, left_on="id_num", right_on="viaje", how="left")

    con_hist    = filtro["code"].notna().sum()
    sin_hist    = filtro["code"].isna().sum()
    print(f"  Viajes con registro en Historicos T: {con_hist}")
    if sin_hist > 0:
        print(f"  Viajes sin registro en Historicos T (excluidos del pivot): {sin_hist}")

    filtro = filtro.dropna(subset=["code"])

    # ---- ENC LABEL ----
    filtro["enc_label"] = (
        filtro["enc"]
        .fillna("(en blanco)")
        .replace("", "(en blanco)")
    )

    # ---- PIVOT TD: business_unit × fecha, Promedio HisEncDoneDone ----
    # Replica hoja "td" del Excel de referencia: SI/(SI+NO) por BU y dia
    filtro["enc_bin"] = (filtro["enc"].fillna("") == "SI").astype(int)
    filtro["fecha_viaje"] = pd.to_datetime(
        filtro.get("start_date"), errors="coerce"
    ).dt.date

    pivot_td = filtro.pivot_table(
        index="business_unit",
        columns="fecha_viaje",
        values="enc_bin",
        aggfunc="mean",
    )
    pivot_td.index.name = "business_unit"
    pivot_td = pivot_td.sort_index()

    pivot_td["Total general"] = filtro.groupby("business_unit")["enc_bin"].mean()

    fecha_totals = filtro.groupby("fecha_viaje")["enc_bin"].mean()
    total_row_td = pd.DataFrame(
        [fecha_totals.to_dict() | {"Total general": filtro["enc_bin"].mean()}],
        index=pd.Index(["Total general"], name="business_unit"),
    )
    pivot_td_final = pd.concat([pivot_td, total_row_td])

    pivot_td_sorted = pivot_td.sort_values("Total general", ascending=False, na_position="last")
    pivot_td_sorted_final = pd.concat([pivot_td_sorted, total_row_td])

    # ---- PIVOT ----
    pivot = (
        filtro.groupby(["code", "enc_label"])["id"]
        .count()
        .unstack(fill_value=0)
    )

    for col in ["NO", "SI", "(en blanco)"]:
        if col not in pivot.columns:
            pivot[col] = 0

    pivot = pivot[["NO", "SI", "(en blanco)"]].copy()
    pivot.index.name = "code"
    pivot = pivot.sort_index()

    # Metricas por fila
    pivot["Total general"] = pivot["NO"] + pivot["SI"] + pivot["(en blanco)"]
    pivot["Si vs Total"] = pivot["SI"] / pivot["Total general"].replace(0, pd.NA)
    pivot["Si vs SiNo"]  = pivot["SI"] / (pivot["SI"] + pivot["NO"]).replace(0, pd.NA)

    # Fila de totales
    total_no    = int(pivot["NO"].sum())
    total_si    = int(pivot["SI"].sum())
    total_blank = int(pivot["(en blanco)"].sum())
    total_gen   = total_no + total_si + total_blank
    total_row = pd.DataFrame([{
        "NO":           total_no,
        "SI":           total_si,
        "(en blanco)":  total_blank,
        "Total general": total_gen,
        "Si vs Total":  total_si / total_gen if total_gen > 0 else None,
        "Si vs SiNo":   total_si / (total_si + total_no) if (total_si + total_no) > 0 else None,
    }], index=pd.Index(["Total general"], name="code"))

    pivot_final  = pd.concat([pivot, total_row])

    # Hoja ordenada: descendente por Si vs Total
    pivot_sorted = pivot.sort_values("Si vs Total", ascending=False, na_position="last")
    pivot_sorted_final = pd.concat([pivot_sorted, total_row])

    # ---- NOMBRE DE SALIDA ----
    fechas    = pd.to_datetime(hist.get("fecha"), errors="coerce")
    fecha_min = fechas.min().date() if not fechas.isna().all() else "sin-fecha"
    fecha_max = fechas.max().date() if not fechas.isna().all() else "sin-fecha"
    timestamp = datetime.now().strftime("%H%M")

    output_name = (
        f"{OUTPUT_PREFIX}_{fecha_min}_{timestamp}.xlsx"
        if fecha_min == fecha_max
        else f"{OUTPUT_PREFIX}_{fecha_min}_a_{fecha_max}_{timestamp}.xlsx"
    )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_file = OUTPUT_DIR / output_name

    # ---- EXCEL ----
    TITLE        = "ENC POR CÓDIGO (HISTÓRICOS T)"
    TITLE_SORTED = "ENC POR CÓDIGO (HISTÓRICOS T - ORDENADO)"
    TITLE_TD        = "Indicadores Históricos T"
    TITLE_TD_SORTED = "Indicadores Históricos T - Ordenado"

    sheets = [
        ("Enc por Codigo",  pivot_final,        TITLE),
        ("Enc Ordenado",    pivot_sorted_final,  TITLE_SORTED),
    ]

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        pivot_td_sorted_final.to_excel(writer, sheet_name="Ind. Históricos T - Ordenado")
        pivot_td_final.to_excel(writer, sheet_name="Indicadores Históricos T")
        pivot_sorted_final.to_excel(writer, sheet_name="Enc Ordenado")
        pivot_final.to_excel(writer, sheet_name="Enc por Codigo")

        workbook = writer.book

        for sheet_name, _, titulo in sheets:
            ws = workbook[sheet_name]

            ws.insert_rows(1)
            ws.cell(1, 1, titulo).font = Font(size=14, bold=True)
            ws.cell(1, 1).alignment = Alignment(horizontal="center")

            ftr.aplicar_formato_tabla(
                ws,
                start_row=1,
                start_col=1,
                end_row=ws.max_row,
                end_col=ws.max_column,
                header_row=2,
                titulo=titulo,
            )

        MEDIUM = Side(border_style="medium", color="000000")

        def _formatear_hoja_td(ws, titulo):
            ws.insert_rows(1)
            ws.cell(1, 1, titulo).font = Font(size=11, bold=True)
            ws.cell(1, 1).alignment = Alignment(horizontal="center")
            ftr.aplicar_formato_tabla(
                ws, start_row=1, start_col=1,
                end_row=ws.max_row, end_col=ws.max_column,
                header_row=2, titulo=titulo,
            )
            # Formato fecha y % DESPUÉS del formateador (evita que pise con #,##0)
            for col_idx in range(2, ws.max_column + 1):
                cell_hdr = ws.cell(2, col_idx)
                if cell_hdr.value is not None:
                    cell_hdr.number_format = "DD/MM/YY"
            for row_idx in range(3, ws.max_row + 1):
                for col_idx in range(2, ws.max_column + 1):
                    cell = ws.cell(row_idx, col_idx)
                    if cell.value is not None:
                        cell.number_format = "0.0%"
            # Borde izquierdo grueso en columna "Total general" (última columna)
            total_col = ws.max_column
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row_idx, total_col)
                b = cell.border
                cell.border = Border(
                    left=MEDIUM, right=b.right, top=b.top, bottom=b.bottom
                )
            first_data, last_data = 3, ws.max_row - 1
            if last_data >= first_data:
                for col_idx in range(2, ws.max_column + 1):
                    col_letter = get_column_letter(col_idx)
                    ws.conditional_formatting.add(
                        f"{col_letter}{first_data}:{col_letter}{last_data}",
                        ColorScaleRule(
                            start_type="min",      start_color="FF0000",
                            mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                            end_type="max",        end_color="00AA00",
                        ),
                    )
            # Autofit recalculado con los formatos ya aplicados
            for col_idx in range(1, ws.max_column + 1):
                max_len = 0
                for row_idx in range(1, ws.max_row + 1):
                    cell = ws.cell(row_idx, col_idx)
                    if cell.value is None:
                        continue
                    fmt = cell.number_format or ""
                    v = cell.value
                    if isinstance(v, (int, float)) and "%" in fmt:
                        disp = f"{v * 100:.1f}%"
                    elif hasattr(v, "strftime"):
                        disp = "00/00/00"  # ancho proxy para DD/MM/YY
                    else:
                        disp = str(v)
                    max_len = max(max_len, len(disp))
                if max_len > 0:
                    ws.column_dimensions[get_column_letter(col_idx)].width = max(max_len + 2, 6)

        _formatear_hoja_td(workbook["Indicadores Históricos T"],       TITLE_TD)
        _formatear_hoja_td(workbook["Ind. Históricos T - Ordenado"],   TITLE_TD_SORTED)

    print(f"\n  Historicos T generado: {_link(output_file)}\n")


if __name__ == "__main__":
    main()
