#!/usr/bin/env python3
"""
descargar_CdeV.py
Descarga el reporte Viajes LISTADO (RID=5) desde Bustrax por bloques de 2 dias.
Equivalente Python de FA_descarga_rep_CreacionDeViajes_v3.sh
"""

import csv
import json
import os
import sys
import threading
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

import requests
from dotenv import load_dotenv

if getattr(sys, 'frozen', False):
    _ROOT = Path(sys.executable).parent
else:
    _ROOT = Path(__file__).resolve().parent.parent

ENV_PATH = _ROOT / ".env"
load_dotenv(ENV_PATH)

OUTPUT_DIR = _ROOT / "Creacion_de_Viajes" / "input"
URL = "https://api.bustrax.io/engine/get_reports.php"
RID = "5"
VER = "1.1.0"

HEADERS_CSV = [
    "id", "id_servicio", "business_unit", "des", "Tipo de Viaje", "ID Ruta",
    "desc_adicional", "car", "status", "shift", "group", "start_date",
    "start_time", "start_eta", "start_status", "end_date", "end_time",
    "end_eta", "end_status", "record_quality", "km cotizado", "km promedio",
    "km_calc", "km_calc + vac", "km_vac_inicial", "km_vac_final", "operador",
    "no. de nomina", "usuario", "fecha de creacion", "momento", "Sem Via",
    "Sol Viaje", "Diagnostico Viaje", "Estado de Viaje", "Nota de Cancelacion",
    "Cancelado por", "Fecha de cancelacion",
]

JSON_KEYS = [
    "id", "id_servicio", "business_unit", "des", "Tipo de Viaje", "ID Ruta",
    "desc_adicional", "car", "status", "shift", "group", "start_date",
    "start_time", "start_eta", "start_status", "end_date", "end_time",
    "end_eta", "end_status", "record_quality", "km cotizado", "km promedio",
    "km_calc", "km_calc + vac", "km_vac_inicial", "km_vac_final", "operador",
    "no. de nomina", "usuario", "fecha de creacion", "momento", "Sem Via",
    "Sol Viaje", "Diagnostico Viaje", "Estado de Viaje", "Nota de Cancelación",
    "Cancelado por", "Fecha de cancelación",
]

_HEADERS_HTTP = {
    "Origin": "https://w2.bustrax.io",
    "Referer": "https://w2.bustrax.io/",
    "User-Agent": "Mozilla/5.0",
}


def _post_con_progreso(data: list, timeout: int, prefijo: str = "    ") -> requests.Response:
    resultado: dict = {"resp": None, "error": None, "headers_ok": False}
    headers_ev = threading.Event()
    done_ev = threading.Event()

    def _worker():
        try:
            resp = requests.post(
                URL, data=data, headers=_HEADERS_HTTP,
                timeout=(15, timeout), stream=True,
            )
            resultado["resp"] = resp
            resultado["headers_ok"] = True
            headers_ev.set()
            resp.content
        except Exception as e:
            resultado["error"] = e
            headers_ev.set()
        finally:
            done_ev.set()

    threading.Thread(target=_worker, daemon=True).start()

    print(f"{prefijo}[1/3] Conectando con Bustrax...", end="", flush=True)
    inicio = time.time()
    while not headers_ev.wait(timeout=1):
        seg = int(time.time() - inicio)
        print(f"\r{prefijo}[1/3] Conectando con Bustrax... {seg}s", end="", flush=True)

    seg1 = int(time.time() - inicio)

    if not resultado["headers_ok"]:
        err = resultado["error"]
        print(f"\r{prefijo}[1/3] Sin respuesta tras {seg1}s.{' ' * 20}")
        raise err

    print(f"\r{prefijo}[1/3] Conectando con Bustrax... {seg1}s")
    print(f"{prefijo}[2/3] Respuesta recibida. Descargando archivo...")

    print(f"{prefijo}[3/3] Descargando archivo...", end="", flush=True)
    inicio2 = time.time()
    while not done_ev.wait(timeout=1):
        seg = int(time.time() - inicio2)
        print(f"\r{prefijo}[3/3] Descargando archivo... {seg}s", end="", flush=True)

    seg2 = int(time.time() - inicio2)

    if resultado["error"] is not None:
        err = resultado["error"]
        print(f"\r{prefijo}[3/3] Error ({seg2}s).{' ' * 20}")
        raise err

    print(f"\r{prefijo}[3/3] Descargado ({seg1 + seg2}s total).{' ' * 10}")
    return resultado["resp"]


def _fetch_block(user: str, token: str, from_date: str, to_date: str) -> list:
    print(f"    Descargando rango: {from_date} -> {to_date}...")

    post_data = [
        ("type", "get_report_result"),
        ("data[rid]", RID),
        ("data[ver]", VER),
        ("data[iuser]", user),
        ("data[bttkn]", token),
        ("data[inputs][]", "all"),
        ("data[inputs][]", from_date),
        ("data[inputs][]", to_date),
    ]

    TIMEOUT = 600
    resp = None
    for intento in range(1, 3):
        try:
            if intento == 2:
                print("    --- Reintento 2/2 ---")
            resp = _post_con_progreso(post_data, TIMEOUT)
            break
        except (requests.Timeout, requests.RequestException) as e:
            if intento == 2:
                raise RuntimeError(f"Sin respuesta tras 2 intentos para {from_date} -> {to_date}")

    if resp.status_code != 200:
        raise RuntimeError(f"HTTP {resp.status_code} para {from_date} -> {to_date}")

    text_lower = resp.text.lower()
    if "invalid" in text_lower and "token" in text_lower:
        raise RuntimeError("Token invalido o expirado")

    return resp.json()


def descargar_cdv(start_date: str = None, end_date: str = None) -> Optional[Path]:
    user  = os.getenv("BUSTRAX_USER")
    token = os.getenv("BUSTRAX_TOKEN_CDV")

    if not user or not token:
        print("  ERROR: BUSTRAX_USER o BUSTRAX_TOKEN_CDV no definidos en .env")
        return None

    today = date.today()
    if not start_date:
        start_date = (today - timedelta(days=1)).isoformat()
    if not end_date:
        end_date = (today + timedelta(days=2)).isoformat()

    timestamp = datetime.now().strftime("%H%M")
    output_file = f"reporte_Viajes_LISTADO_{start_date}--{end_date}_{timestamp}.csv"
    output_path = OUTPUT_DIR / output_file

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    all_records = []
    current = date.fromisoformat(start_date)
    end = date.fromisoformat(end_date)

    print(f"\n  Descargando VIAJES LISTADO por bloques ({start_date} -> {end_date}, RID={RID})...")

    try:
        while current <= end:
            next_day = current + timedelta(days=1)
            if next_day > end:
                next_day = end
            block = _fetch_block(user, token, current.isoformat(), next_day.isoformat())
            if isinstance(block, list):
                all_records.extend(block)
            current += timedelta(days=2)
    except (requests.RequestException, RuntimeError) as e:
        print(f"  Error: {e}")
        return None

    print(f"  Total registros descargados: {len(all_records)}")

    with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS_CSV)
        for rec in all_records:
            writer.writerow([rec.get(k, "") for k in JSON_KEYS])

    print(f"  Archivo generado: {output_path}")
    return output_path


if __name__ == "__main__":
    args = sys.argv[1:]
    result = descargar_cdv(*args[:2])
    if not result:
        sys.exit(1)
