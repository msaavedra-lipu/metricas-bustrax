import sys
import uuid
import threading
import subprocess
from pathlib import Path
from datetime import datetime

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, HTMLResponse

app = FastAPI()

BASE_DIR = Path(__file__).parent

OUTPUT_DIRS = {
    "ns":           BASE_DIR / "Nivel_Servicio" / "output",
    "vok":          BASE_DIR / "VOK" / "output",
    "logueo":       BASE_DIR / "Logueo" / "output",
    "historicos-t": BASE_DIR / "Historicos_T" / "output",
    "cdv":          BASE_DIR / "Creacion_de_Viajes" / "output",
}

COMANDOS_VALIDOS = set(OUTPUT_DIRS.keys())

jobs: dict = {}
jobs_lock = threading.Lock()


def _archivo_mas_reciente(output_dir: Path):
    archivos = sorted(output_dir.glob("*.xlsx"), key=lambda f: f.stat().st_mtime, reverse=True)
    return archivos[0] if archivos else None


def _ejecutar_reporte(job_id: str, args: list):
    try:
        result = subprocess.run(
            [sys.executable, "main.py"] + args,
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
        )
        log_lines = (result.stdout + result.stderr).splitlines()
        exitcode = result.returncode
    except Exception as exc:
        log_lines = [f"Error al ejecutar: {exc}"]
        exitcode = -1

    comando = args[0]
    output_file = None
    if exitcode == 0:
        archivo = _archivo_mas_reciente(OUTPUT_DIRS[comando])
        if archivo:
            output_file = str(archivo)

    with jobs_lock:
        jobs[job_id]["status"] = "ok" if exitcode == 0 else "error"
        jobs[job_id]["log"] = log_lines
        jobs[job_id]["output_file"] = output_file


@app.get("/health")
def health():
    return {"status": "ok"}


@app.post("/reportes/{comando}")
def iniciar_reporte(comando: str, fecha_inicio: str = None, fecha_fin: str = None):
    if comando not in COMANDOS_VALIDOS:
        raise HTTPException(400, f"Comando inválido. Válidos: {sorted(COMANDOS_VALIDOS)}")

    args = [comando]
    if fecha_inicio:
        args.append(fecha_inicio)
    if fecha_fin:
        args.append(fecha_fin)

    job_id = str(uuid.uuid4())[:8]
    with jobs_lock:
        jobs[job_id] = {
            "status": "running",
            "comando": comando,
            "args": args,
            "started_at": datetime.now().isoformat(),
            "log": [],
            "output_file": None,
        }

    t = threading.Thread(target=_ejecutar_reporte, args=(job_id, args), daemon=True)
    t.start()

    return {"job_id": job_id}


@app.get("/reportes/{job_id}/status")
def estado_reporte(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(404, "Job no encontrado")
    return {
        "job_id": job_id,
        "status": job["status"],
        "comando": job["comando"],
        "started_at": job["started_at"],
        "tiene_archivo": job["output_file"] is not None,
    }


@app.get("/reportes/{job_id}/log")
def log_reporte(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(404, "Job no encontrado")
    return {"log": job["log"]}


@app.get("/reportes/{job_id}/descargar")
def descargar_reporte(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(404, "Job no encontrado")
    if job["status"] == "running":
        raise HTTPException(409, "El reporte aún está en ejecución")
    if not job["output_file"]:
        raise HTTPException(404, "No se generó ningún archivo")
    path = Path(job["output_file"])
    if not path.exists():
        raise HTTPException(404, "Archivo no encontrado en disco")
    return FileResponse(
        path,
        filename=path.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/", response_class=HTMLResponse)
def ui():
    return """<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Métricas Bustrax</title>
<style>
  body { font-family: sans-serif; max-width: 600px; margin: 40px auto; padding: 0 16px; }
  h1 { font-size: 1.4rem; }
  label { display: block; margin-top: 12px; font-size: .9rem; }
  select, input { width: 100%; padding: 6px; margin-top: 4px; box-sizing: border-box; }
  button { margin-top: 16px; padding: 8px 20px; cursor: pointer; }
  #status { margin-top: 16px; padding: 10px; background: #f4f4f4; border-radius: 4px;
            white-space: pre-wrap; font-size: .85rem; display: none; }
  a#link { display: none; margin-top: 12px; font-weight: bold; }
</style>
</head>
<body>
<h1>Métricas Bustrax</h1>
<label>Reporte
  <select id="cmd">
    <option value="ns">Nivel de Servicio</option>
    <option value="vok">VOK</option>
    <option value="logueo">Logueo</option>
    <option value="historicos-t">Históricos T</option>
    <option value="cdv">Creación de Viajes</option>
  </select>
</label>
<label>Fecha inicio (opcional, YYYY-MM-DD)
  <input type="date" id="fi">
</label>
<label>Fecha fin (opcional, YYYY-MM-DD)
  <input type="date" id="ff">
</label>
<button onclick="iniciar()">Generar reporte</button>
<div id="status"></div>
<a id="link" target="_blank">Descargar Excel</a>

<script>
let jobId = null, timer = null;

async function iniciar() {
  const cmd = document.getElementById('cmd').value;
  const fi  = document.getElementById('fi').value;
  const ff  = document.getElementById('ff').value;
  let url = `/reportes/${cmd}`;
  const params = new URLSearchParams();
  if (fi) params.append('fecha_inicio', fi);
  if (ff) params.append('fecha_fin', ff);
  if ([...params].length) url += '?' + params;

  mostrar('Iniciando...');
  document.getElementById('link').style.display = 'none';
  const res  = await fetch(url, { method: 'POST' });
  const data = await res.json();
  jobId = data.job_id;
  mostrar(`Job iniciado: ${jobId}\\nEsperando resultados...`);
  timer = setInterval(verificar, 3000);
}

async function verificar() {
  const res  = await fetch(`/reportes/${jobId}/status`);
  const data = await res.json();
  if (data.status === 'running') return;
  clearInterval(timer);
  if (data.status === 'ok' && data.tiene_archivo) {
    mostrar('Reporte listo.');
    const a = document.getElementById('link');
    a.href  = `/reportes/${jobId}/descargar`;
    a.textContent = 'Descargar Excel';
    a.style.display = 'block';
  } else {
    const logRes  = await fetch(`/reportes/${jobId}/log`);
    const logData = await logRes.json();
    mostrar('Error:\\n' + logData.log.join('\\n'));
  }
}

function mostrar(txt) {
  const el = document.getElementById('status');
  el.style.display = 'block';
  el.textContent   = txt;
}
</script>
</body>
</html>"""
