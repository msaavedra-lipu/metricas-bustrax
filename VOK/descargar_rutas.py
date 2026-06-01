#!/usr/bin/env python3
"""
descargar_rutas.py — Reemplaza FA_descarga_rep_Rutas-listado_v1.sh
Descarga el reporte Rutas Listado (RID=1) desde la API Bustrax.
"""

import csv
import json
import os
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Optional

import requests
from dotenv import load_dotenv

# Resolucion de rutas: funciona en desarrollo y en ejecutable PyInstaller
if getattr(sys, 'frozen', False):
    _ROOT = Path(sys.executable).parent          # junto al .exe
else:
    _ROOT = Path(__file__).resolve().parent.parent  # raiz del proyecto

ENV_PATH = _ROOT / ".env"
load_dotenv(ENV_PATH)

OUTPUT_DIR = _ROOT / "VOK" / "input"
URL = "https://api.bustrax.io/engine/get_reports.php"
RID = "1"
VER = "1.1.0"

HEADERS_CSV = [
    "id", "business_unit", "client", "clave", "route", "Tipo de ruta",
    "ID Ruta", "last_7d_trips", "roulette", "cars", "cars_by_daytime",
    "shift", "weekdays", "has_points", "daytimes", "km_set", "km_average",
    "route_price", "Activa/Inactiva",
]

JSON_KEYS = [
    "id", "business_unit", "client", "clave", "route", "Tipo de ruta",
    "ID Ruta", "last_7d_trips", "roulette", "cars", "cars_by_daytime",
    "shift", "weekdays", "has_points", "daytimes", "km_set", "km_average",
    "route_price", "Activa/Inactiva",
]


_HEADERS_HTTP = {
    "Origin": "https://w2.bustrax.io",
    "Referer": "https://w2.bustrax.io/",
    "User-Agent": "Mozilla/5.0",
}


def _post_con_progreso(data: list, timeout: int, prefijo: str = "  ") -> requests.Response:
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
            resp.content  # fuerza descarga completa del cuerpo
        except Exception as e:
            resultado["error"] = e
            headers_ev.set()
        finally:
            done_ev.set()

    threading.Thread(target=_worker, daemon=True).start()

    # [1/3] Conectando — contador en vivo
    print(f"{prefijo}[1/3] Conectando con Bustrax...", end="", flush=True)
    inicio = time.time()
    while not headers_ev.wait(timeout=1):
        seg = int(time.time() - inicio)
        print(f"\r{prefijo}[1/3] Conectando con Bustrax... {seg}s", end="", flush=True)

    seg1 = int(time.time() - inicio)

    if not resultado["headers_ok"]:
        err = resultado["error"]
        print(f"\r{prefijo}[1/3] Sin respuesta tras {seg1}s.{' ' * 20}")
        if isinstance(err, requests.ConnectionError):
            print(f"{prefijo}      Error de conexion: no se pudo contactar con Bustrax.")
        elif isinstance(err, requests.Timeout):
            print(f"{prefijo}      Tiempo de espera agotado ({timeout}s).")
        else:
            print(f"{prefijo}      Error: {err}")
        raise err

    print(f"\r{prefijo}[1/3] Conectando con Bustrax... {seg1}s")
    # [2/3] Confirmacion de respuesta
    print(f"{prefijo}[2/3] Respuesta de Bustrax recibida. Comenzando descarga del archivo...")

    # [3/3] Descarga del cuerpo — contador en vivo
    print(f"{prefijo}[3/3] Descargando archivo...", end="", flush=True)
    inicio2 = time.time()
    while not done_ev.wait(timeout=1):
        seg = int(time.time() - inicio2)
        print(f"\r{prefijo}[3/3] Descargando archivo... {seg}s", end="", flush=True)

    seg2 = int(time.time() - inicio2)

    if resultado["error"] is not None:
        err = resultado["error"]
        print(f"\r{prefijo}[3/3] Error al descargar ({seg2}s).{' ' * 20}")
        print(f"{prefijo}      {err}")
        raise err

    print(f"\r{prefijo}[3/3] Archivo descargado ({seg1 + seg2}s total).{' ' * 10}")
    return resultado["resp"]


def descargar_rutas(output_dir: Path = None) -> Optional[Path]:
    user = os.getenv("BUSTRAX_USER")
    token = os.getenv("BUSTRAX_TOKEN_NS")

    if not user or not token:
        print("  ERROR: BUSTRAX_USER o BUSTRAX_TOKEN_NS no definidos en .env")
        return None

    dest = Path(output_dir) if output_dir else OUTPUT_DIR
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    output_file = f"reporte_Rutas__listado_{timestamp}.csv"
    output_path = dest / output_file

    # Si ya existe el archivo exacto, no descargar de nuevo
    if output_path.exists():
        print(f"  Ya existe archivo de rutas: {output_path}")
        print("  No se descargara nuevamente.")
        return output_path

    dest.mkdir(parents=True, exist_ok=True)

    print(f"\n  Descargando reporte 'Rutas Listado' (RID={RID})...")

    post_data = [
        ("type", "get_report_result"),
        ("data[rid]", RID),
        ("data[ver]", VER),
        ("data[iuser]", user),
        ("data[bttkn]", token),
        ("data[inputs][]", "all"),
    ]

    TIMEOUT = 600
    resp = None
    for intento in range(1, 3):
        try:
            if intento == 2:
                print("\n  --- Reintento 2/2 ---")
            resp = _post_con_progreso(post_data, TIMEOUT)
            break
        except (requests.Timeout, requests.RequestException):
            if intento == 2:
                print("  Se agotaron los reintentos. Intentalo mas tarde.")
                return None

    if resp.status_code != 200:
        print(f"  Error HTTP ({resp.status_code})")
        return None

    text_lower = resp.text.lower()
    if "invalid" in text_lower or "expired" in text_lower:
        print("  Token invalido o expirado.")
        return None

    try:
        records = resp.json()
    except json.JSONDecodeError:
        print("  JSON invalido o vacio.")
        return None

    if not isinstance(records, list):
        print(f"  Formato inesperado: {type(records)}")
        return None

    with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS_CSV)
        for rec in records:
            writer.writerow([rec.get(k, "") for k in JSON_KEYS])

    print(f"  Reporte de rutas generado: {output_path}")
    return output_path


if __name__ == "__main__":
    result = descargar_rutas()
    if not result:
        sys.exit(1)
