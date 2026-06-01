#!/usr/bin/env bash
# Script para descargar Historicos T (RID=27)

# Cargar variables de entorno desde .env
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ENV_FILE="$SCRIPT_DIR/../.env"
if [[ -f "$ENV_FILE" ]]; then
    set -a; source "$ENV_FILE"; set +a
else
    echo "❌ ERROR: No se encontró el archivo .env en $ENV_FILE"
    exit 1
fi

# -------------------------------
# CONFIGURACIÓN GENERAL
# -------------------------------

USER="$BUSTRAX_USER"
RID="27"
VER="1.1.0"
URL="https://api.bustrax.io/engine/get_reports.php"
TOKEN="$BUSTRAX_TOKEN_VOK"

OUTPUT_DIR="/mnt/c/Users/ITPartners/Proyectos_con_claude/Metricas diarias solo con python/Historicos_T/input"

# -------------------------------
# MANEJO DE FECHAS
# -------------------------------

if [[ -n "$1" && -n "$2" ]]; then
    START_DATE="$1"
    DATA_END_DATE="$2"
elif [[ -n "$1" ]]; then
    START_DATE="$1"
    DATA_END_DATE=$(date -d "-1 day" +%Y-%m-%d)
else
    START_DATE=$(date -d "-8 days" +%Y-%m-%d)
    DATA_END_DATE=$(date -d "-1 day" +%Y-%m-%d)
fi

# Validación de formato de fechas
date -d "$START_DATE" >/dev/null 2>&1 || { echo "❌ Fecha inicio inválida"; exit 1; }
date -d "$DATA_END_DATE" >/dev/null 2>&1 || { echo "❌ Fecha fin inválida"; exit 1; }

if [[ "$START_DATE" > "$DATA_END_DATE" ]]; then
    echo "❌ ERROR: START_DATE no puede ser mayor que END_DATE"
    exit 1
fi

TS_HORA=$(date +%H%M)
BASE_NAME="reporte_Historicos_T_${START_DATE}--${DATA_END_DATE}_${TS_HORA}.csv"
OUTPUT_PATH="$OUTPUT_DIR/$BASE_NAME"

TEMP_JSON="/tmp/historicos_t_temp.json"

# -------------------------------
# EVITAR SOBRESCRITURA
# -------------------------------
if [[ -f "$OUTPUT_PATH" ]]; then
    echo "📄 Ya existe un archivo con el mismo nombre:"
    echo "   $BASE_NAME"
    echo "🔄 Generando una variante para evitar sobrescritura..."

    COUNTER=1
    NEW_NAME="${BASE_NAME%.csv}($COUNTER).csv"
    NEW_PATH="$OUTPUT_DIR/$NEW_NAME"

    while [[ -f "$NEW_PATH" ]]; do
        COUNTER=$((COUNTER+1))
        NEW_NAME="${BASE_NAME%.csv}($COUNTER).csv"
        NEW_PATH="$OUTPUT_DIR/$NEW_NAME"
    done

    OUTPUT_PATH="$NEW_PATH"
    echo "🆕 Nuevo nombre asignado: $OUTPUT_PATH"
fi

# -------------------------------
# DESCARGA DEL REPORTE
# -------------------------------
echo -e "\n⬇ Descargando 'Historicos T' del periodo $START_DATE al $DATA_END_DATE (RID=$RID)..."

# RID=27 recibe exactamente 2 argumentos: fecha_inicio y fecha_fin (sin "all")
HTTP_STATUS=$(curl -w "%{http_code}" -o "$TEMP_JSON" -s "$URL" \
  -H 'Origin: https://w2.bustrax.io' \
  -H 'Referer: https://w2.bustrax.io/' \
  -H 'User-Agent: Mozilla/5.0' \
  --data 'type=get_report_result' \
  --data "data[rid]=$RID" \
  --data "data[ver]=$VER" \
  --data "data[iuser]=$USER" \
  --data-urlencode "data[bttkn]=$TOKEN" \
  --data "data[inputs][]=$START_DATE" \
  --data "data[inputs][]=$DATA_END_DATE")

# -------------------------------
# VALIDACIONES
# -------------------------------
if [[ "$HTTP_STATUS" -ne 200 ]]; then
    echo "❌ Error HTTP ($HTTP_STATUS) al descargar el reporte."
    rm -f "$TEMP_JSON"
    exit 1
fi

if grep -qi "invalid\|expired" "$TEMP_JSON"; then
    echo "❌ ERROR: Token inválido o expirado."
    rm -f "$TEMP_JSON"
    exit 1
fi

# Mostrar primeros 300 chars para diagnóstico
echo "🔍 DEBUG respuesta (primeros 300 chars):"
head -c 300 "$TEMP_JSON"
echo ""

if ! jq empty "$TEMP_JSON" 2>/dev/null; then
    echo "❌ ERROR: JSON recibido inválido o vacío."
    rm -f "$TEMP_JSON"
    exit 1
fi

# -------------------------------
# CREAR CSV
# -------------------------------
printf '\xEF\xBB\xBF' > "$OUTPUT_PATH"
echo 'viaje,fecha,h_ini,h_fin,unidad,U_calc,status,enc,stops_all,Punto_ini,Punto_fin,Total_Paradas,Paradas_Enc,Paradas_No_Enc,code' >> "$OUTPUT_PATH"

jq -r '
  .[]
  | [
      .viaje,
      .fecha,
      .h_ini,
      .h_fin,
      .unidad,
      .U_calc,
      .status,
      .enc,
      .stops_all,
      .Punto_ini,
      .Punto_fin,
      .Total_Paradas,
      .Paradas_Enc,
      .Paradas_No_Enc,
      .code
    ]
  | @csv
' "$TEMP_JSON" >> "$OUTPUT_PATH"

rm -f "$TEMP_JSON"

# -------------------------------
# RESULTADO FINAL
# -------------------------------
TOTAL=$(tail -n +2 "$OUTPUT_PATH" | wc -l)
echo "✅ Reporte generado: $OUTPUT_PATH"
echo "   Registros: $TOTAL"
