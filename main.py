#!/usr/bin/env python3
"""
main.py — Orquestador principal (reemplaza master_NS.sh y master_VOK.sh)

Uso:
    python main.py ns [fecha_inicio] [fecha_fin]
    python main.py vok [fecha_inicio] [fecha_fin]
    python main.py logueo [fecha_inicio] [fecha_fin]
    python main.py historicos-t [fecha_inicio] [fecha_fin]

Si no se pasan fechas, el default es: 8 dias antes hasta 1 dia antes de hoy.
"""

import sys
import io
import argparse
from datetime import date, timedelta
from pathlib import Path

# Directorio raiz de la aplicacion (junto al .exe en modo frozen, raiz del proyecto en dev)
_APP_DIR = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent

# Forzar UTF-8 en la consola de Windows para evitar UnicodeEncodeError
if sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
if sys.stderr.encoding.lower() != "utf-8":
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")


def parse_dates(args_start, args_end, days_back=8):
    today = date.today()
    start = args_start or (today - timedelta(days=days_back)).isoformat()
    end = args_end or (today - timedelta(days=1)).isoformat()
    return start, end


def run_ns(start_date: str, end_date: str):
    from Nivel_Servicio.descargar_NS import descargar_ns
    from Nivel_Servicio.procesar_NS import main as procesar_ns

    print(f"\n Iniciando flujo NS ({start_date} -> {end_date})...")

    print("  Descargando archivo de NIVEL DE SERVICIO...")
    csv_path = descargar_ns(start_date, end_date)
    if not csv_path:
        print("  ERROR: No se pudo descargar el reporte NS.")
        sys.exit(1)

    print(f"  CSV: {csv_path}")
    print("  Procesando con Python...")
    procesar_ns(str(csv_path))
    print("  Flujo NS completado.")


def run_vok(start_date: str, end_date: str):
    from VOK.descargar_viajes_VOK import descargar_viajes
    from VOK.descargar_rutas import descargar_rutas
    from VOK.procesar_VOK import main as procesar_vok

    print(f"\n Iniciando flujo VOK ({start_date} -> {end_date})...")

    print("\n  1) Descargando archivo de VIAJES FACTURACIÓN...")
    viajes_path = descargar_viajes(start_date, end_date)
    if not viajes_path:
        print("  ERROR: No se pudo descargar el reporte de Viajes.")
        sys.exit(1)
    print(f"  Viajes: {viajes_path}")

    print("\n  2) Descargando archivo de RUTAS LISTADO...")
    rutas_path = descargar_rutas()
    if not rutas_path:
        print("  ERROR: No se pudo descargar el reporte de Rutas.")
        sys.exit(1)
    print(f"  Rutas: {rutas_path}")

    print("\n  3) Procesando VOK...")
    procesar_vok(str(viajes_path), str(rutas_path))
    print("  Flujo VOK completado.")


def _ultimo_csv(patron: str):
    """Devuelve el CSV descargado más recientemente que coincida con el patrón glob, o None."""
    import glob as _glob
    import os
    archivos = _glob.glob(patron)
    if not archivos:
        return None
    return max(archivos, key=os.path.getmtime)


def run_historicos_t(start_date: str, end_date: str, solo_procesar: bool = False):
    from Historicos_T.procesar_Historicos_T import main as procesar_historicos_t

    if solo_procesar:
        print("\n Modo --solo-procesar: usando CSVs mas recientes en input/...")

        ht_input = _APP_DIR / "Historicos_T" / "input"
        hist_path   = _ultimo_csv(str(ht_input / "reporte_Historicos_T_*.csv"))
        viajes_path = _ultimo_csv(str(ht_input / "reporte_Viajes__Facturacion_*.csv"))
        rutas_path  = _ultimo_csv(str(ht_input / "reporte_Rutas__listado_*.csv"))

        faltantes = [
            ("Historicos T", hist_path),
            ("Viajes",       viajes_path),
            ("Rutas",        rutas_path),
        ]
        for nombre, p in faltantes:
            if not p:
                print(f"  ERROR: No se encontro CSV de {nombre} en input/.")
                sys.exit(1)
            print(f"  {nombre}: {p}")
    else:
        from VOK.descargar_viajes_VOK import descargar_viajes
        from VOK.descargar_rutas import descargar_rutas
        from Historicos_T.descargar_historicos_T import descargar_historicos_t

        print(f"\n Iniciando flujo Historicos T ({start_date} -> {end_date})...")

        print("\n  1) Descargando archivo de HISTORICOS T...")
        hist_path = descargar_historicos_t(start_date, end_date)
        if not hist_path:
            print("  ERROR: No se pudo descargar el reporte de Historicos T.")
            sys.exit(1)
        print(f"  Historicos T: {hist_path}")

        ht_input = _APP_DIR / "Historicos_T" / "input"

        print("\n  2) Descargando archivo de VIAJES FACTURACION...")
        viajes_path = descargar_viajes(start_date, end_date, output_dir=ht_input)
        if not viajes_path:
            print("  ERROR: No se pudo descargar el reporte de Viajes.")
            sys.exit(1)
        print(f"  Viajes: {viajes_path}")

        print("\n  3) Descargando archivo de RUTAS LISTADO...")
        rutas_path = descargar_rutas(output_dir=ht_input)
        if not rutas_path:
            print("  ERROR: No se pudo descargar el reporte de Rutas.")
            sys.exit(1)
        print(f"  Rutas: {rutas_path}")

    print("\n  Procesando Historicos T...")
    procesar_historicos_t(str(hist_path), str(viajes_path), str(rutas_path))
    print("  Flujo Historicos T completado.")


def run_cdv(start_date: str, end_date: str):
    from Creacion_de_Viajes.descargar_CdeV import descargar_cdv
    from Creacion_de_Viajes.procesar_CdeV import main as procesar_cdv

    print(f"\n Iniciando flujo Creacion de Viajes ({start_date} -> {end_date})...")

    print("\n  1) Descargando archivo de VIAJES LISTADO...")
    csv_path = descargar_cdv(start_date, end_date)
    if not csv_path:
        print("  ERROR: No se pudo descargar el reporte de Viajes Listado.")
        sys.exit(1)
    print(f"  CSV: {csv_path}")

    print("\n  2) Procesando Creacion de Viajes...")
    procesar_cdv(str(csv_path))
    print("  Flujo Creacion de Viajes completado.")


def run_logueo(start_date: str, end_date: str):
    from VOK.descargar_viajes_VOK import descargar_viajes
    from Logueo.procesar_Logueo import main as procesar_logueo

    print(f"\n Iniciando flujo Logueo ({start_date} -> {end_date})...")

    print("\n  1) Descargando archivo de VIAJES FACTURACIÓN...")
    viajes_path = descargar_viajes(start_date, end_date)
    if not viajes_path:
        print("  ERROR: No se pudo descargar el reporte de Viajes.")
        sys.exit(1)
    print(f"  Viajes: {viajes_path}")

    print("\n  2) Procesando Logueo...")
    procesar_logueo(str(viajes_path))
    print("  Flujo Logueo completado.")


def main():
    parser = argparse.ArgumentParser(
        description="Generador de reportes diarios Bustrax — solo Python",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Ejemplos:\n"
            "  python main.py ns\n"
            "  python main.py ns 2025-12-01 2025-12-08\n"
            "  python main.py vok\n"
            "  python main.py vok 2025-12-01 2025-12-08\n"
            "  python main.py logueo\n"
            "  python main.py logueo 2025-12-01 2025-12-08\n"
            "  python main.py historicos-t\n"
            "  python main.py historicos-t 2025-12-01 2025-12-08\n"
        ),
    )
    sub = parser.add_subparsers(dest="comando", required=True)

    ns_p = sub.add_parser("ns", help="Reporte Nivel de Servicio (descarga + procesa)")
    ns_p.add_argument("inicio", nargs="?", help="Fecha inicio YYYY-MM-DD (default: hoy-8)")
    ns_p.add_argument("fin", nargs="?", help="Fecha fin YYYY-MM-DD (default: hoy-1)")

    vok_p = sub.add_parser("vok", help="Reporte VOK (descarga viajes + rutas + procesa)")
    vok_p.add_argument("inicio", nargs="?", help="Fecha inicio YYYY-MM-DD (default: hoy-8)")
    vok_p.add_argument("fin", nargs="?", help="Fecha fin YYYY-MM-DD (default: hoy-1)")

    log_p = sub.add_parser("logueo", help="Reporte Logueo (descarga viajes + procesa)")
    log_p.add_argument("inicio", nargs="?", help="Fecha inicio YYYY-MM-DD (default: hoy-8)")
    log_p.add_argument("fin", nargs="?", help="Fecha fin YYYY-MM-DD (default: hoy-1)")

    cdv_p = sub.add_parser("cdv", help="Reporte Creacion de Viajes (descarga RID5 + procesa)")
    cdv_p.add_argument("inicio", nargs="?", help="Fecha inicio YYYY-MM-DD (default: hoy-1)")
    cdv_p.add_argument("fin", nargs="?", help="Fecha fin YYYY-MM-DD (default: hoy+2)")

    ht_p = sub.add_parser("historicos-t", help="Reporte Historicos T (descarga RID27+RID10+RID1 + procesa)")
    ht_p.add_argument("inicio", nargs="?", help="Fecha inicio YYYY-MM-DD (default: hoy-8)")
    ht_p.add_argument("fin", nargs="?", help="Fecha fin YYYY-MM-DD (default: hoy-1)")
    ht_p.add_argument("--solo-procesar", action="store_true",
                      help="Omite descargas y usa los CSVs mas recientes en las carpetas input/")

    args = parser.parse_args()

    if args.comando == "cdv":
        today = date.today()
        start = getattr(args, "inicio", None) or (today - timedelta(days=1)).isoformat()
        end   = getattr(args, "fin",    None) or (today + timedelta(days=2)).isoformat()
        run_cdv(start, end)
    elif args.comando == "ns":
        start, end = parse_dates(getattr(args, "inicio", None), getattr(args, "fin", None))
        run_ns(start, end)
    elif args.comando == "vok":
        start, end = parse_dates(getattr(args, "inicio", None), getattr(args, "fin", None))
        run_vok(start, end)
    elif args.comando == "logueo":
        start, end = parse_dates(getattr(args, "inicio", None), getattr(args, "fin", None))
        run_logueo(start, end)
    elif args.comando == "historicos-t":
        start, end = parse_dates(getattr(args, "inicio", None), getattr(args, "fin", None), days_back=15)
        run_historicos_t(start, end, solo_procesar=getattr(args, "solo_procesar", False))


if __name__ == "__main__":
    main()
