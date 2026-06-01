#!/usr/bin/env python3
"""
procesar_Logueo.py — Adaptado de FA_crea_Logueo_v4.py para Python puro en Windows.
Cambios respecto al original:
  - OUTPUT_DIR usa pathlib relativo al script (no ruta /mnt/c/...)
  - Acepta input_file como argumento de funcion ademas de sys.argv
  - sys.path incluye el directorio del script para importar el modulo de formato
"""

import os
import re
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Font, Alignment

# Importar modulo de formato: relativo cuando se carga como paquete, absoluto standalone
try:
    from . import formateo_tabla_reportes_vok as ftr
except ImportError:
    sys.path.insert(0, str(Path(__file__).parent))
    import formateo_tabla_reportes_vok as ftr  # noqa: E402

# Resolucion de rutas compatible con PyInstaller
if getattr(sys, 'frozen', False):
    OUTPUT_DIR = Path(sys.executable).parent / "Logueo" / "output"
else:
    OUTPUT_DIR = Path(__file__).parent / "output"
OUTPUT_PREFIX = "LOGUEO_v4"
OPERADOR_NO_REGISTRADO = "OPERADOR NO REGISTRADO"
SIN_INFO_UNIDAD = "SIN INFORMACION DE UNIDAD"
FILTRO_GRUPO_PREFIX = "GRUPO VIAJES ESPECIALES -"


def normalize_text(val):
    if pd.isna(val):
        return ""
    return str(val).strip()


def is_empty(val):
    if pd.isna(val):
        return True
    return str(val).strip().lower() in {"", "nan", "null", "none"}


def is_valid_nomina(val):
    if is_empty(val):
        return 0
    return 1 if re.fullmatch(r"\d+", str(val).strip()) else 0


def trimmed_mean_numeric(values, trim_proportion=0.10):
    s = pd.to_numeric(pd.Series(values), errors="coerce").dropna().sort_values()
    n = len(s)
    if n == 0:
        return np.nan
    k = int(n * (trim_proportion / 2))
    if k * 2 >= n:
        return s.mean()
    return s.iloc[k:n - k].mean()


def filtrar_sin_asignar(df, col="business_unit"):
    if col not in df.columns:
        return df
    return df[df[col].astype(str).str.strip().str.upper() != "SIN ASIGNAR"]


def filtrar_grupo_especial(df):
    if "group" not in df.columns:
        return df
    mask = (
        df["group"].astype(str).str.strip().str.upper()
        .str.startswith(FILTRO_GRUPO_PREFIX.upper())
    )
    return df[~mask]


def _link(path):
    uri = "file:///" + str(path).replace("\\", "/")
    return f"\033]8;;{uri}\033\\{path}\033]8;;\033\\"


def main(input_file=None):
    if input_file is None:
        if len(sys.argv) != 2:
            print(f"Uso: python {sys.argv[0]} <archivo_logueo.csv>")
            sys.exit(1)
        input_file = sys.argv[1]

    if not os.path.exists(input_file):
        print(f"  No existe: {input_file}")
        sys.exit(1)

    print("  Procesando logueo...")

    # utf-8-sig maneja el BOM que genera Windows/Excel y el propio script de descarga
    df = pd.read_csv(input_file, dtype=str, encoding="utf-8-sig")
    df = filtrar_sin_asignar(df, "business_unit")
    df = filtrar_grupo_especial(df)

    df["operador_norm"] = df["operador"].apply(normalize_text)
    df["OPERADOR NO REGISTRADO"] = np.where(df["operador_norm"] == OPERADOR_NO_REGISTRADO, 1, 0)
    df["SIN INFORMACION DE UNIDAD"] = np.where(df["operador_norm"] == SIN_INFO_UNIDAD, 1, 0)
    df["Sin logueo"] = df["operador"].apply(lambda x: 1 if is_empty(x) else 0)
    df["Con nombre"] = np.where(
        (df["OPERADOR NO REGISTRADO"] == 0) &
        (df["SIN INFORMACION DE UNIDAD"] == 0) &
        (df["Sin logueo"] == 0),
        1, 0,
    )
    df["num de nomina"] = df["no. de nomina"].apply(is_valid_nomina)
    df["Count"] = 1

    s_dates = pd.to_datetime(df.get("start_date"), errors="coerce")
    df["start_date"] = s_dates.dt.date

    # ---- PIVOT KPI LOGUEO ----
    pivot_log = pd.pivot_table(
        df,
        index="business_unit",
        columns="start_date",
        values="num de nomina",
        aggfunc="mean",
        margins=True,
        margins_name="Promedio",
    )

    # ---- DETALLE ----
    detalle_logueo = (
        df.groupby(["business_unit", "start_date"], dropna=False)
        .agg(
            count=("Count", "sum"),
            operador_no_registrado=("OPERADOR NO REGISTRADO", "sum"),
            sin_info_unidad=("SIN INFORMACION DE UNIDAD", "sum"),
            sin_logueo=("Sin logueo", "sum"),
            con_nombre=("Con nombre", "sum"),
            num_nomina_valida=("num de nomina", "sum"),
        )
        .reset_index()
        .sort_values(["business_unit", "start_date"])
    )
    detalle_logueo["pct_logueo"] = np.where(
        detalle_logueo["count"] > 0,
        detalle_logueo["num_nomina_valida"] / detalle_logueo["count"],
        0,
    )

    # ---- NOMBRE SALIDA ----
    fecha_min = df["start_date"].min()
    fecha_max = df["start_date"].max()
    timestamp = datetime.now().strftime("%H%M")
    output_name = (
        f"{OUTPUT_PREFIX}_{fecha_min}_{timestamp}.xlsx"
        if fecha_min == fecha_max
        else f"{OUTPUT_PREFIX}_{fecha_min}_a_{fecha_max}_{timestamp}.xlsx"
    )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_file = OUTPUT_DIR / output_name

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        pivot_log.to_excel(writer, sheet_name="Porcentaje de Logueo")
        detalle_logueo.to_excel(writer, sheet_name="Detalle Logueo", index=False)

        workbook = writer.book
        ws = workbook["Porcentaje de Logueo"]

        ws.insert_rows(1)
        title = "PORCENTAJE DE LOGUEO"
        ws.cell(1, 1, title)
        ws.cell(1, 1).font = Font(size=14, bold=True)
        ws.cell(1, 1).alignment = Alignment(horizontal="center")

        headers = [cell.value for cell in ws[2]]
        fecha_cols = [i + 1 for i, v in enumerate(headers) if i > 0 and v != "Promedio"]

        last_col = ws.max_column
        col_media = last_col + 1
        col_std   = last_col + 2
        col_max   = last_col + 3
        col_min   = last_col + 4

        ws.cell(2, col_media, "Prom Acot")
        ws.cell(2, col_std,   "Desv Std")
        ws.cell(2, col_max,   "MAX")
        ws.cell(2, col_min,   "min")

        for row in range(3, ws.max_row + 1):
            values = [ws.cell(row, c).value for c in fecha_cols]
            numeric_vals = pd.to_numeric(pd.Series(values), errors="coerce").dropna().values
            if len(numeric_vals) == 0:
                continue
            media_acotada = trimmed_mean_numeric(numeric_vals)
            desviacion = float(pd.Series(numeric_vals).std(ddof=0))
            ws.cell(row, col_media, media_acotada)
            ws.cell(row, col_std,   desviacion)
            ws.cell(row, col_max,   float(media_acotada + desviacion))
            ws.cell(row, col_min,   float(media_acotada - desviacion))

        # ---- HOJA ORDENADA POR PROMEDIO ----
        data_sorted = []
        fila_promedio_vals = None
        headers = [ws.cell(2, c).value for c in range(1, ws.max_column + 1)]
        col_promedio = headers.index("Promedio") + 1

        for row in range(3, ws.max_row + 1):
            unidad = ws.cell(row, 1).value
            valor_promedio = ws.cell(row, col_promedio).value
            row_values = [ws.cell(row, c).value for c in range(1, ws.max_column + 1)]
            if unidad == "Promedio":
                fila_promedio_vals = row_values
                continue
            data_sorted.append((valor_promedio if valor_promedio is not None else -1, row_values))

        data_sorted.sort(key=lambda x: (x[0] is None, x[0]), reverse=True)
        sorted_rows = [r[1] for r in data_sorted]

        ws_sorted = workbook.create_sheet("Logueo Ordenado")
        title_sorted = "PORCENTAJE DE LOGUEO (ORDENADO)"
        ws_sorted.cell(1, 1, title_sorted)
        ws_sorted.cell(1, 1).font = Font(size=14, bold=True)
        ws_sorted.cell(1, 1).alignment = Alignment(horizontal="center")

        for col in range(1, ws.max_column + 1):
            ws_sorted.cell(2, col, ws.cell(2, col).value)

        write_row = 3
        for row_values in sorted_rows:
            for col_idx, value in enumerate(row_values, start=1):
                ws_sorted.cell(write_row, col_idx, value)
            write_row += 1

        if fila_promedio_vals is not None:
            for col_idx, value in enumerate(fila_promedio_vals, start=1):
                ws_sorted.cell(write_row, col_idx, value)

        ftr.aplicar_formato_tabla(ws, 1, 1, ws.max_row, ws.max_column, 2, title, True)
        ftr.aplicar_formato_tabla(ws_sorted, 1, 1, ws_sorted.max_row, ws_sorted.max_column, 2, title_sorted, True)

    print(f"\n  Logueo generado: {_link(output_file)}\n")


if __name__ == "__main__":
    main()
