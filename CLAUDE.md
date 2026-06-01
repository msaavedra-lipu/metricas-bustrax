# CLAUDE.md — metricas-bustrax

Guía de contexto para Claude Code sobre este proyecto.

## Idioma

Siempre responder en español neutro o, en su defecto, español de México o España. Nunca usar modismos ni conjugaciones propias del español de Argentina (p. ej., evitar "tenés", "podés", "vos").

## Descripción general

Wrapper de despliegue para el pipeline Python de métricas Bustrax (NS, VOK, Logueo, Históricos T, Creación de Viajes). Expone cada reporte como un endpoint HTTP a través de FastAPI y sirve una UI web mínima para generar y descargar los Excels.

- **Repo fuente (pipeline Python original):** `C:\Users\ITPartners\Proyectos_con_claude\Metricas diarias solo con python`
- **Repo de despliegue (este):** `C:\Users\ITPartners\Proyectos_con_claude\metricas-bustrax`
- **GitHub:** `https://github.com/msaavedra-lipu/metricas-bustrax`

## Arquitectura

```
Internet ──► Nginx (puerto 1010) ──► FastAPI / uvicorn (puerto 8000 interno)
                                          │
                                    subprocess: python main.py <comando>
                                          │
                                    Excel generado en */output/
```

- **Servidor:** AWS EC2, IP `14.16.1.40`, puerto 1010 abierto (HTTP)
- **Acceso SSH:** archivo `.pem` + usuario `ubuntu`
- No hay S3 ni n8n; los Excels se sirven directamente desde el contenedor.

## Archivos clave

| Archivo | Propósito |
|---|---|
| `main_api.py` | FastAPI: endpoints HTTP + UI web mínima |
| `main.py` | Orquestador CLI original (sin cambios) |
| `Dockerfile` | Imagen Python 3.12-slim, corre uvicorn en puerto 8000 |
| `docker-compose.yml` | Servicios `metricas-api` + `nginx`, volumen `output_data` |
| `nginx/nginx.conf` | Proxy reverso: escucha 1010 → metricas-api:8000 |
| `.env` | Credenciales Bustrax (nunca subir al repo) |
| `.env.example` | Plantilla de variables (sí está en el repo) |

## Variables de entorno (.env)

```
BUSTRAX_USER=
BUSTRAX_TOKEN_NS=
BUSTRAX_TOKEN_VOK=
BUSTRAX_TOKEN_CDV=
```

`BUSTRAX_TOKEN_LOGUEO` no es necesario; el reporte de Logueo usa el mismo token que NS.

## Endpoints de main_api.py

| Método | Ruta | Descripción |
|---|---|---|
| `GET` | `/` | UI web (HTML) |
| `GET` | `/health` | Health check |
| `POST` | `/reportes/{comando}` | Inicia un reporte en background, devuelve `job_id` |
| `GET` | `/reportes/{job_id}/status` | Estado del job (running / ok / error) |
| `GET` | `/reportes/{job_id}/log` | Salida de consola del proceso |
| `GET` | `/reportes/{job_id}/descargar` | Descarga el Excel generado |

Comandos válidos: `ns`, `vok`, `logueo`, `historicos-t`, `cdv`.  
Para `historicos-t` se aceptan query params opcionales `fecha_inicio` y `fecha_fin` (YYYY-MM-DD).

## Directorios de salida por comando

```python
OUTPUT_DIRS = {
    "ns":           "Nivel_Servicio/output",
    "vok":          "VOK/output",
    "logueo":       "Logueo/output",
    "historicos-t": "Historicos_T/output",
    "cdv":          "Creacion_de_Viajes/output",
}
```

## Comandos Docker

```bash
# Primera vez (en el servidor)
docker compose up -d --build

# Ver logs
docker compose logs -f

# Reiniciar tras cambios en el código
git pull
docker compose up -d --build

# Detener
docker compose down
```

## Flujo Git básico

```powershell
# Clonar (primera vez, reemplaza TU_TOKEN)
git clone https://TU_TOKEN@github.com/msaavedra-lipu/metricas-bustrax.git

# Subir cambios
git add .
git commit -m "descripción del cambio"
git push
```

Si git pide login en el navegador, cancelar y en su lugar configurar el remote con el token:
```powershell
git remote set-url origin https://TU_TOKEN@github.com/msaavedra-lipu/metricas-bustrax.git
```

## Estado del despliegue (al 2026-06-01)

- [x] Repo creado en GitHub (`msaavedra-lipu/metricas-bustrax`)
- [x] Archivos base copiados y primer commit pusheado
- [x] `main_api.py`, `Dockerfile`, `docker-compose.yml`, `nginx/nginx.conf` listos
- [ ] Clonar repo en el servidor (`ubuntu@14.16.1.40`)
- [ ] Crear `.env` en el servidor con credenciales reales
- [ ] `docker compose up -d --build` en el servidor
- [ ] Verificar que `http://14.16.1.40:1010/health` responde `{"status":"ok"}`
