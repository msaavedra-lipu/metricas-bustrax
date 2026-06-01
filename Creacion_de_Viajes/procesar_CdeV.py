#!/usr/bin/env python3
"""
procesar_CdeV.py
Genera el reporte de Creacion de Viajes a partir del CSV de Viajes LISTADO (RID=5).
Equivalente Python de FA_crea_CdeV_v3.py

Filtros:
  Estado de Viaje != "Cancelado"
  momento == "AUTOMATICO"

Pivot: business_unit x start_date, valores = conteo de viajes
"""

import os
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd


def _sin_acento(s: str) -> str:
    return unicodedata.normalize("NFD", s).encode("ascii", "ignore").decode("ascii").upper()

try:
    from . import formateo_tabla_CdeV as ftr
except ImportError:
    sys.path.insert(0, str(Path(__file__).parent))
    import formateo_tabla_CdeV as ftr  # noqa: E402

if getattr(sys, 'frozen', False):
    OUTPUT_DIR = Path(sys.executable).parent / "Creacion_de_Viajes" / "output"
else:
    OUTPUT_DIR = Path(__file__).parent / "output"


def _link(path):
    uri = "file:///" + str(path).replace("\\", "/")
    return f"\033]8;;{uri}\033\\{path}\033]8;;\033\\"


def read_csv_try(path):
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            df = pd.read_csv(path, encoding=enc, low_memory=False)
            df.columns = (
                df.columns.astype(str).str.strip()
                .str.replace('﻿', '', regex=False)
                .str.replace('"', '', regex=False)
            )
            df = df.loc[:, ~df.columns.duplicated()]
            return df
        except UnicodeDecodeError:
            continue
        except Exception as e:
            print(f"  No se pudo leer {path}: {e}")
            return None
    print(f"  No se pudo leer {path} con ningun encoding conocido")
    return None


def main(csv_path=None):
    if csv_path is None:
        if len(sys.argv) < 2:
            print(f"Uso: python {sys.argv[0]} archivo.csv")
            sys.exit(1)
        csv_path = sys.argv[1]

    if not os.path.exists(csv_path):
        print(f"  No existe: {csv_path}")
        sys.exit(1)

    print("  Procesando datos...")
    df = read_csv_try(csv_path)
    if df is None:
        sys.exit(1)

    required = {"business_unit", "start_date", "Estado de Viaje", "momento"}
    missing = required - set(df.columns)
    if missing:
        print(f"  ERROR: Faltan columnas: {missing}")
        sys.exit(1)

    df["business_unit"] = df["business_unit"].astype(str).str.strip()

    def limpiar_fecha(x):
        if pd.isna(x):
            return None
        if isinstance(x, str):
            if "," in x:
                x = x.split(",")[0]
            return x.strip()
        return x

    df["start_date"] = df["start_date"].apply(limpiar_fecha)
    df["start_date"] = pd.to_datetime(df["start_date"], errors="coerce").dt.date

    df_filtrado = df[
        (df["Estado de Viaje"] != "Cancelado") &
        (df["momento"].astype(str).apply(_sin_acento) == "AUTOMATICO")
    ].copy()

    print(f"  Viajes no cancelados y automaticos: {len(df_filtrado)}")

    df_filtrado["_count"] = 1
    pivot = pd.pivot_table(
        df_filtrado,
        index="business_unit",
        columns="start_date",
        values="_count",
        aggfunc="sum",
        fill_value=0,
    )
    pivot = pivot.reindex(sorted(pivot.columns), axis=1).astype(int)
    pivot.index.name   = "Unidad de Negocio"
    pivot.columns.name = None
    pivot.loc["Total general"] = pivot.sum(axis=0).astype(int)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_name = f"CdV_v1_{datetime.now().strftime('%Y-%m-%d_%H%M')}.xlsx"
    output_file = OUTPUT_DIR / output_name

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        pivot.to_excel(writer, sheet_name="Creacion de Viajes", startrow=1)
        ws = writer.book["Creacion de Viajes"]
        ftr.aplicar_formato_CdeV(ws, titulo="CREACION DE VIAJES")

    print(f"\n  Creacion de Viajes generado: {_link(output_file)}\n")


if __name__ == "__main__":
    main()
