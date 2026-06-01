#!/usr/bin/env python3
"""
procesar_VOK.py — Adaptado de FA_crea_VOK_v14.py para Python puro en Windows.
Cambios respecto al original:
  - output_dir usa pathlib relativo al script (no ruta /mnt/c/...)
  - Acepta argumentos de funcion ademas de sys.argv
  - sys.path incluye el directorio del script para importar el modulo de formato
"""

import os
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Font, Alignment, PatternFill

# Importar modulo de formato: relativo cuando se carga como paquete, absoluto standalone
try:
    from . import formateo_tabla_reportes_vok as ftr
except ImportError:
    sys.path.insert(0, str(Path(__file__).parent))
    import formateo_tabla_reportes_vok as ftr  # noqa: E402

# Resolucion de rutas compatible con PyInstaller
if getattr(sys, 'frozen', False):
    OUTPUT_DIR = Path(sys.executable).parent / "VOK" / "output"
else:
    OUTPUT_DIR = Path(__file__).parent / "output"
OUTPUT_PREFIX = "VOK_v14"


def read_csv_try(path):
    # Probar en orden: utf-8-sig (BOM de Windows/Excel), utf-8, cp1252, latin-1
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


def _link(path):
    uri = "file:///" + str(path).replace("\\", "/")
    return f"\033]8;;{uri}\033\\{path}\033]8;;\033\\"


def main(viajes_file_path=None, rutas_file_path=None):
    if viajes_file_path is None or rutas_file_path is None:
        if len(sys.argv) != 3:
            print(f"Uso: python {sys.argv[0]} <archivo_viajes.csv> <archivo_rutas.csv>")
            sys.exit(1)
        viajes_file_path = sys.argv[1]
        rutas_file_path = sys.argv[2]

    if not os.path.exists(viajes_file_path):
        print(f"  No existe: {viajes_file_path}")
        sys.exit(1)
    if not os.path.exists(rutas_file_path):
        print(f"  No existe: {rutas_file_path}")
        sys.exit(1)

    viajes = read_csv_try(viajes_file_path)
    rutas = read_csv_try(rutas_file_path)

    if viajes is None or rutas is None:
        sys.exit(1)

    viajes = filtrar_sin_asignar(viajes, "business_unit")
    rutas = filtrar_sin_asignar(rutas, "business_unit")

    print("  Procesando datos...")

    # ---- LLAVES ----
    rutas["llave"] = (
        rutas.get("business_unit", "").astype(str) + "-" +
        rutas.get("client", "").astype(str) + "-" +
        rutas.get("route", "").astype(str) + "-" +
        rutas.get("ID Ruta", "").astype(str) + "-" +
        rutas.get("shift", "").astype(str)
    )

    viajes["Llave"] = (
        viajes.get("business_unit", "").astype(str) + "-" +
        viajes.get("group", "").astype(str) + "-" +
        viajes.get("des", "").astype(str) + "-" +
        viajes.get("ID Ruta", "").astype(str) + "-" +
        viajes.get("shift", "").astype(str)
    )

    llave_dict = (
        rutas.drop_duplicates(subset=["llave"]).set_index("llave")["roulette"].to_dict()
        if "roulette" in rutas.columns else {}
    )

    viajes["Ruleta"] = viajes["Llave"].map(llave_dict).fillna(0)
    viajes["Vok"] = (
        (viajes.get("start_status", "").astype(str) +
         viajes.get("end_status", "").astype(str)) == "donedone"
    ).astype(int)
    viajes["Count"] = range(1, len(viajes) + 1)

    s_dates = pd.to_datetime(viajes.get("start_date"), errors="coerce")
    viajes["start_date"] = s_dates.dt.date
    viajes["Sem"] = s_dates.dt.isocalendar().week

    # ---- FILTROS ----
    filtro_vok = viajes[
        (viajes.get("Tipo de Viaje") == "N") &
        (viajes.get("shift") == "IN") &
        (viajes["Ruleta"] == 0)
    ]

    # ---- RESUMEN VOK ----
    totales = (
        viajes.groupby(["business_unit", "start_date"]).size().reset_index(name="Viajes Totales")
    )
    validos_vok = (
        filtro_vok.groupby(["business_unit", "start_date"]).size().reset_index(name="Viajes Validos")
    )
    vok_ok = (
        filtro_vok[filtro_vok["Vok"] == 1]
        .groupby(["business_unit", "start_date"]).size().reset_index(name="VOK")
    )

    resumen_vok = (
        totales
        .merge(validos_vok, on=["business_unit", "start_date"], how="left")
        .merge(vok_ok, on=["business_unit", "start_date"], how="left")
        .fillna(0)
    )
    resumen_vok["% VOK"] = (
        resumen_vok["VOK"] / resumen_vok["Viajes Validos"].replace(0, pd.NA)
    )

    # ---- PIVOTS ----
    pivot_vok = pd.pivot_table(
        filtro_vok,
        index="business_unit",
        columns="start_date",
        values="Vok",
        aggfunc="mean",
        margins=True,
        margins_name="Promedio",
        dropna=False,
    ).replace({np.nan: None})

    pivot_detalle_vok = pd.pivot_table(
        viajes,
        index=["business_unit", "shift", "Tipo de Viaje", "Ruleta", "Vok"],
        columns="start_date",
        values="Count",
        aggfunc="count",
        fill_value=0,
    )

    # ---- NOMBRE SALIDA ----
    fecha_min = viajes["start_date"].min()
    fecha_max = viajes["start_date"].max()
    timestamp = datetime.now().strftime("%H%M")
    output_name = (
        f"{OUTPUT_PREFIX}_{fecha_min}_{timestamp}.xlsx"
        if fecha_min == fecha_max
        else f"{OUTPUT_PREFIX}_{fecha_min}_a_{fecha_max}_{timestamp}.xlsx"
    )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_file = OUTPUT_DIR / output_name

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        pivot_vok.to_excel(writer, sheet_name="Promedio de Vok")
        pivot_detalle_vok.to_excel(writer, sheet_name="Detalle VOK")
        resumen_vok.to_excel(writer, sheet_name="Resumen VOK", index=False)

        workbook = writer.book
        ws = workbook["Promedio de Vok"]

        ws.insert_rows(1)
        title = "PORCENTAJE DE VOK"
        ws.cell(1, 1, title).font = Font(size=14, bold=True)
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
            minimo_val = (
                float(np.min(numeric_vals)) if desviacion < 0.05
                else float(media_acotada - desviacion)
            )
            maximo_val = float(min(1.0, media_acotada + desviacion))
            ws.cell(row, col_media, media_acotada)
            ws.cell(row, col_std,   desviacion)
            ws.cell(row, col_max,   maximo_val)
            ws.cell(row, col_min,   minimo_val)

        ftr.aplicar_formato_tabla(
            ws, start_row=1, start_col=1, end_row=ws.max_row, end_col=ws.max_column,
            header_row=2, titulo=title, treat_blanks_as_zero=False,
        )

        fill_sin_datos = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="lightGray")
        for row in range(3, ws.max_row + 1):
            for col in fecha_cols:
                if ws.cell(row, col).value in (None, ""):
                    ws.cell(row, col).fill = fill_sin_datos

        # ---- HOJA ORDENADA POR PROM ACOT ----
        data_sorted = []
        for row in range(3, ws.max_row + 1):
            unidad = ws.cell(row, 1).value
            prom_acot = ws.cell(row, col_media).value
            if unidad == "Promedio":
                continue
            row_values = [ws.cell(row, c).value for c in range(1, ws.max_column + 1)]
            sort_val = prom_acot if prom_acot is not None else -1
            data_sorted.append((sort_val, row_values))

        data_sorted.sort(key=lambda x: x[0], reverse=True)
        sorted_rows = [r[1] for r in data_sorted]

        ws_sorted = workbook.create_sheet("Promedio de Vok Ordenado")
        for col in range(1, ws.max_column + 1):
            ws_sorted.cell(2, col, ws.cell(2, col).value)

        title_sorted = "PORCENTAJE DE VOK (ORDENADO)"
        ws_sorted.cell(1, 1, title_sorted).font = Font(size=14, bold=True)
        ws_sorted.cell(1, 1).alignment = Alignment(horizontal="center")

        write_row = 3
        for row_values in sorted_rows:
            for col_idx, value in enumerate(row_values, start=1):
                ws_sorted.cell(write_row, col_idx, value)
            write_row += 1

        for r in range(3, ws.max_row + 1):
            if ws.cell(r, 1).value == "Promedio":
                for c in range(1, ws.max_column + 1):
                    ws_sorted.cell(write_row, c, ws.cell(r, c).value)
                break

        ftr.aplicar_formato_tabla(
            ws_sorted, start_row=1, start_col=1, end_row=ws_sorted.max_row,
            end_col=ws_sorted.max_column, header_row=2,
            titulo=title_sorted, treat_blanks_as_zero=False,
        )

    print(f"\n  VOK generado: {_link(output_file)}\n")


if __name__ == "__main__":
    main()
