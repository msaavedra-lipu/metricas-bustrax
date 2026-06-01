#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
procesar_NS.py — Adaptado de FA_crea_NS_v9.py para Python puro en Windows.
Cambios respecto al original:
  - OUTPUT_DIR usa pathlib relativo al script (no ruta /mnt/c/...)
  - Acepta csv_file como argumento de funcion ademas de sys.argv
  - sys.path incluye el directorio del script para importar el modulo de formato
"""

import os
import re
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook

# Importar modulo de formato: relativo cuando se carga como paquete, absoluto standalone
try:
    from . import formateo_tabla_reportes_NS as ftr
except ImportError:
    sys.path.insert(0, str(Path(__file__).parent))
    import formateo_tabla_reportes_NS as ftr  # noqa: E402

# Resolucion de rutas compatible con PyInstaller
if getattr(sys, 'frozen', False):
    OUTPUT_DIR = Path(sys.executable).parent / "Nivel_Servicio" / "output"
else:
    OUTPUT_DIR = Path(__file__).parent / "output"
OUTPUT_PREFIX = "NS_v9_SIN_RULETAS_"


def _link(path):
    uri = "file:///" + str(path).replace("\\", "/")
    return f"\033]8;;{uri}\033\\{path}\033]8;;\033\\"


def trimmed_mean(values, trim=0.10):
    s = pd.to_numeric(pd.Series(values), errors="coerce").dropna().sort_values()
    n = len(s)
    if n == 0:
        return np.nan
    k = int(n * trim / 2)
    if k * 2 >= n:
        return float(s.mean())
    return float(s.iloc[k:n - k].mean())


def main(csv_file=None):
    print("Ejecutando procesar_NS.py")

    if csv_file is None:
        if len(sys.argv) < 2:
            print("Uso: python procesar_NS.py <archivo.csv>")
            sys.exit(1)
        csv_file = sys.argv[1]

    if not os.path.isfile(csv_file):
        print(f"  Archivo CSV no encontrado: {csv_file}")
        sys.exit(1)

    base = os.path.basename(csv_file)
    m = re.search(
        r"reporte_Nivel_de_Servicio_NO-RULETAS_(\d{4}-\d{2}-\d{2})--(\d{4}-\d{2}-\d{2})_(\d{4})\.csv",
        base,
    )
    if not m:
        print("  Nombre de archivo no valido")
        sys.exit(1)

    fi, ff, hora = m.groups()
    out_file = f"{OUTPUT_PREFIX}_{fi}--{ff}_{hora}.xlsx"

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = OUTPUT_DIR / out_file

    # ---- LECTURA CSV ----
    # utf-8-sig maneja el BOM que genera Windows/Excel y el propio script de descarga
    df = pd.read_csv(csv_file, encoding="utf-8-sig")
    df.columns = df.columns.str.strip()

    req = {"Unidad de Negocios", "Fecha", "tot", "ret_1", "ret_10"}
    if not req.issubset(df.columns):
        print("  Faltan columnas requeridas")
        sys.exit(1)

    # ---- FILTRO SIN ASIGNAR ----
    df["Unidad de Negocios"] = df["Unidad de Negocios"].astype(str).str.strip()
    mask_sin_asignar = df["Unidad de Negocios"].str.lower() == "sin asignar"
    print(f"  Registros 'sin asignar': {int(mask_sin_asignar.sum())}")
    df = df[~mask_sin_asignar].copy()

    # ---- PROCESAMIENTO ----
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce").dt.date

    grp = df.groupby(["Unidad de Negocios", "Fecha"], as_index=False).agg(
        tot=("tot", "sum"),
        ret1=("ret_1", "sum"),
        ret10=("ret_10", "sum"),
    )

    grp["NS"] = np.where(
        grp["tot"] == 0,
        0.0,
        (grp["tot"] - grp["ret1"] - grp["ret10"]) / grp["tot"],
    )

    pivot = grp.pivot_table(
        index="Unidad de Negocios",
        columns="Fecha",
        values="NS",
        aggfunc="first",
    ).sort_index(axis=1)

    # ---- ACUMULADOS ----
    acum_fecha = grp.groupby("Fecha").apply(
        lambda x: (x["tot"] * x["NS"]).sum() / x["tot"].sum() if x["tot"].sum() else np.nan
    )
    acum_unidad = grp.groupby("Unidad de Negocios").apply(
        lambda x: (x["tot"] * x["NS"]).sum() / x["tot"].sum() if x["tot"].sum() else np.nan
    )

    pivot.loc["Acumulado"] = acum_fecha
    pivot["Acumulado"] = acum_unidad
    pivot.loc["Acumulado", "Acumulado"] = (
        (grp["tot"] * grp["NS"]).sum() / grp["tot"].sum() if grp["tot"].sum() else np.nan
    )

    # ---- ESCRIBIR EXCEL BASE ----
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        pivot.to_excel(writer, sheet_name="NS", startrow=1)

    wb = load_workbook(out_path)
    ws = wb["NS"]

    header_row = 2
    first_data = 3
    last_col = ws.max_column

    headers = [ws.cell(header_row, c).value for c in range(1, last_col + 1)]
    date_cols = [i + 1 for i, h in enumerate(headers) if i > 0 and h != "Acumulado"]

    for c in range(1, ws.max_column + 1):
        ws.cell(1, c).value = None

    # ---- COLUMNAS METRICAS ----
    cols = {
        "Prom Acot": last_col + 1,
        "Desv Std":  last_col + 2,
        "MAX":       last_col + 3,
        "min":       last_col + 4,
    }
    for name, col in cols.items():
        ws.cell(header_row, col, name)

    for r in range(first_data, ws.max_row + 1):
        vals = [
            ws.cell(r, c).value for c in date_cols
            if isinstance(ws.cell(r, c).value, (int, float))
        ]
        if not vals:
            continue
        mean_t = trimmed_mean(vals)
        std = float(pd.Series(vals).std(ddof=0))
        min_v = min(vals) if std < 0.05 else mean_t - std
        max_v = min(1.0, mean_t + std)

        ws.cell(r, cols["Prom Acot"], mean_t)
        ws.cell(r, cols["Desv Std"],  std)
        ws.cell(r, cols["MAX"],       max_v)
        ws.cell(r, cols["min"],       min_v)

    # ---- FORMATO PRINCIPAL ----
    ftr.aplicar_formato_tabla(
        ws=ws,
        start_row=1,
        start_col=1,
        end_row=ws.max_row,
        end_col=ws.max_column,
        header_row=header_row,
        titulo="NIVEL DE SERVICIO",
        treat_blanks_as_zero=False,
    )

    # ---- HOJA ORDENADA POR ACUMULADO ----
    col_acum = headers.index("Acumulado") + 1
    data_sorted = []

    for r in range(first_data, ws.max_row + 1):
        unidad = ws.cell(r, 1).value
        if unidad == "Acumulado":
            continue
        val_acum = ws.cell(r, col_acum).value
        sort_val = val_acum if isinstance(val_acum, (int, float)) else -1
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        data_sorted.append((sort_val, row_vals))

    data_sorted.sort(key=lambda x: x[0], reverse=True)

    ws_sorted = wb.create_sheet("NS Ordenado por Acumulado")
    for c in range(1, ws.max_column + 1):
        ws_sorted.cell(header_row, c, ws.cell(header_row, c).value)

    write_row = first_data
    for _, row_vals in data_sorted:
        for c_idx, val in enumerate(row_vals, start=1):
            ws_sorted.cell(write_row, c_idx, val)
        write_row += 1

    for r in range(first_data, ws.max_row + 1):
        if ws.cell(r, 1).value == "Acumulado":
            for c in range(1, ws.max_column + 1):
                ws_sorted.cell(write_row, c, ws.cell(r, c).value)
            break

    ftr.aplicar_formato_tabla(
        ws=ws_sorted,
        start_row=1,
        start_col=1,
        end_row=ws_sorted.max_row,
        end_col=ws_sorted.max_column,
        header_row=header_row,
        titulo="NIVEL DE SERVICIO (ORDENADO)",
        treat_blanks_as_zero=False,
    )

    wb.save(out_path)
    print(f"  NS generado: {_link(out_path)}")


if __name__ == "__main__":
    main()
