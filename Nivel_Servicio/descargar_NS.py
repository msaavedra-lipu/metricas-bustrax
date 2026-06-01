#!/usr/bin/env python3
"""
descargar_NS.py — Reemplaza FA_descarga_rep_NS_v4_1.sh
Descarga el reporte Nivel de Servicio SIN RULETAS (RID=39) desde la API Bustrax.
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

# Resolucion de rutas: funciona en desarrollo y en ejecutable PyInstaller
if getattr(sys, 'frozen', False):
    _ROOT = Path(sys.executable).parent          # junto al .exe
else:
    _ROOT = Path(__file__).resolve().parent.parent  # raiz del proyecto

ENV_PATH = _ROOT / ".env"
load_dotenv(ENV_PATH)

OUTPUT_DIR = _ROOT / "Nivel_Servicio" / "input"
URL = "https://api.bustrax.io/engine/get_reports.php"
RID = "39"
VER = "1.1.0"

HEADERS_CSV = [
    "Unidad de Negocios", "Cliente", "Fecha", "Turno",
    "tot", "ret_1", "ret_10", "ret_1_s", "ret_2_s",
    "porc_1_salida", "porc_10_salida", "porc_1_llegada", "porc_10_llegada",
    "nivel_servicio_salida", "nivel_servicio_llegada",
]

JSON_KEYS = [
    "Unidad de Negocios", "Cliente", "Fecha", "Turno",
    "tot", "ret_1", "ret_10", "ret_1_s", "ret_2_s",
    "porc_1_salida", "porc_10_salida", "porc_1_llegada", "porc_10_llegada",
    "nivel_servicio_salida", "nivel_servicio_llegada",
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


def descargar_ns(start_date: str = None, end_date: str = None) -> Optional[Path]:
    user = os.getenv("BUSTRAX_USER")
    token = os.getenv("BUSTRAX_TOKEN_NS")

    if not user or not token:
        print("  ERROR: BUSTRAX_USER o BUSTRAX_TOKEN_NS no definidos en .env")
        return None

    today = date.today()
    if not start_date:
        start_date = (today - timedelta(days=8)).isoformat()
    if not end_date:
        end_date = (today - timedelta(days=1)).isoformat()

    if start_date > end_date:
        print("  ERROR: start_date no puede ser mayor que end_date")
        return None

    timestamp = datetime.now().strftime("%H%M")
    base_name = f"reporte_Nivel_de_Servicio_NO-RULETAS_{start_date}--{end_date}_{timestamp}.csv"
    output_path = OUTPUT_DIR / base_name

    # Evitar sobrescritura
    if output_path.exists():
        counter = 1
        while True:
            output_path = OUTPUT_DIR / f"{base_name[:-4]}({counter}).csv"
            if not output_path.exists():
                break
            counter += 1

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print(f"\n  Descargando 'Nivel de Servicio' SIN RULETAS ({start_date} -> {end_date}, RID={RID})...")

    # Usar lista de tuplas para soportar claves repetidas (data[inputs][])
    post_data = [
        ("type", "get_report_result"),
        ("data[rid]", RID),
        ("data[ver]", VER),
        ("data[iuser]", user),
        ("data[bttkn]", token),
        ("data[inputs][]", "all"),
        ("data[inputs][]", start_date),
    ]

    # El API puede tardar varios minutos; se muestra progreso en vivo y se reintenta 1 vez.
    TIMEOUT = 300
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
        print("  Respuesta JSON invalida.")
        return None

    if not isinstance(records, list):
        print(f"  Formato inesperado: {type(records)}")
        return None

    # Filtrar por rango de fechas (misma logica que jq en el .sh original)
    filtered = [r for r in records if start_date <= str(r.get("Fecha", "")) <= end_date]
    print(f"  Registros en rango: {len(filtered)} de {len(records)} totales")

    # Escribir CSV con BOM UTF-8 (igual que printf '\xEF\xBB\xBF' en bash)
    with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS_CSV)
        for rec in filtered:
            writer.writerow([rec.get(k, "") for k in JSON_KEYS])

    print(f"  Reporte generado: {output_path}")
    return output_path


if __name__ == "__main__":
    args = sys.argv[1:]
    result = descargar_ns(*args[:2])
    if not result:
        sys.exit(1)
