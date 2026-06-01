#!/usr/bin/env python3
"""
descargar_historicos_T.py
Descarga el reporte Historicos T (RID=27) desde Bustrax en un solo request.
No requiere seleccion de unidades de negocio; retorna todas por defecto.
Usa curl.exe via subprocess para garantizar compatibilidad con la API.
"""

import csv
import json
import os
import subprocess
import sys
import tempfile
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv

if getattr(sys, 'frozen', False):
    _ROOT = Path(sys.executable).parent
else:
    _ROOT = Path(__file__).resolve().parent.parent

ENV_PATH = _ROOT / ".env"
load_dotenv(ENV_PATH)

OUTPUT_DIR = _ROOT / "Historicos_T" / "input"
URL = "https://api.bustrax.io/engine/get_reports.php"
RID = "27"
VER = "1.1.0"

HEADERS_CSV = [
    "viaje", "fecha", "h_ini", "h_fin", "unidad", "U_calc",
    "status", "enc", "stops_all", "Punto_ini", "Punto_fin",
    "Total_Paradas", "Paradas_Enc", "Paradas_No_Enc", "code",
]

JSON_KEYS = HEADERS_CSV


def _fetch_block(user: str, token: str, from_date: str, to_date: str) -> list:
    print(f"    Descargando rango: {from_date} -> {to_date}...")

    tmp_fd, tmp_path = tempfile.mkstemp(suffix=".json")
    os.close(tmp_fd)

    try:
        cmd = [
            "curl", "-s", URL,
            "-H", "Origin: https://w2.bustrax.io",
            "-H", "Referer: https://w2.bustrax.io/",
            "-H", "User-Agent: Mozilla/5.0",
            "--data", "type=get_report_result",
            "--data", f"data[rid]={RID}",
            "--data", f"data[ver]={VER}",
            "--data", f"data[iuser]={user}",
            "--data-urlencode", f"data[bttkn]={token}",
            "--data", f"data[inputs][]={from_date}",
            "--data", f"data[inputs][]={to_date}",
            "-o", tmp_path,
            "--max-time", "700",
        ]

        print("    [1/2] Consultando Bustrax (puede tardar ~4 min)...", end="", flush=True)
        inicio = time.time()

        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)

        while proc.poll() is None:
            time.sleep(1)
            seg = int(time.time() - inicio)
            print(f"\r    [1/2] Consultando Bustrax (puede tardar ~4 min)... {seg}s", end="", flush=True)

        seg_total = int(time.time() - inicio)

        if proc.returncode != 0:
            stderr_out = proc.stderr.read().decode("utf-8", errors="replace").strip()
            print(f"\r    [1/2] Error curl (codigo {proc.returncode}).{' ' * 40}")
            raise RuntimeError(f"curl error (codigo {proc.returncode}): {stderr_out}")

        print(f"\r    [1/2] Completado ({seg_total}s).{' ' * 50}")

        with open(tmp_path, "r", encoding="utf-8") as f:
            content = f.read()

        if not content.strip():
            raise RuntimeError("Respuesta vacia del servidor")

        text_lower = content.lower()
        if "invalid" in text_lower and "token" in text_lower:
            raise RuntimeError("Token invalido o expirado")

        return json.loads(content)

    finally:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass


def descargar_historicos_t(start_date: str = None, end_date: str = None) -> Optional[Path]:
    user = os.getenv("BUSTRAX_USER")
    token = os.getenv("BUSTRAX_TOKEN_VOK")

    if not user or not token:
        print("  ERROR: BUSTRAX_USER o BUSTRAX_TOKEN_VOK no definidos en .env")
        return None

    today = date.today()
    if not start_date:
        start_date = (today - timedelta(days=8)).isoformat()
    if not end_date:
        end_date = (today - timedelta(days=1)).isoformat()

    timestamp = datetime.now().strftime("%H%M")
    output_file = f"reporte_Historicos_T_{start_date}--{end_date}_{timestamp}.csv"
    output_path = OUTPUT_DIR / output_file

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print(f"\n  Descargando HISTORICOS T ({start_date} -> {end_date}, RID={RID})...")

    try:
        records = _fetch_block(user, token, start_date, end_date)
        all_records = records if isinstance(records, list) else []
    except (RuntimeError, json.JSONDecodeError, OSError) as e:
        print(f"  Error: {e}")
        return None

    print(f"  Total registros descargados: {len(all_records)}")

    with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS_CSV)
        for rec in all_records:
            writer.writerow([rec.get(k, "") for k in JSON_KEYS])

    print(f"  Archivo de Historicos T generado: {output_path}")
    return output_path


if __name__ == "__main__":
    args = sys.argv[1:]
    result = descargar_historicos_t(*args[:2])
    if not result:
        sys.exit(1)
