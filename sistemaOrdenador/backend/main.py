"""API web simple para ordenar listas Excel y rellenar un formato final."""

from __future__ import annotations

import shutil
from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

try:
    from .services.ordenar_listas import procesar_listas
    from .services.rellenar_formato import procesar_relleno
except ImportError:  # Permite ejecutar con: python main.py desde backend/
    from services.ordenar_listas import procesar_listas
    from services.rellenar_formato import procesar_relleno

BASE_DIR = Path(__file__).resolve().parent
PROJECT_DIR = BASE_DIR.parent
FRONTEND_DIR = PROJECT_DIR / "frontend"
UPLOADS_DIR = BASE_DIR / "uploads"
OUTPUTS_DIR = BASE_DIR / "outputs"

UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="Sistema Ordenador de Listas", version="0.1.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

if FRONTEND_DIR.exists():
    app.mount("/static", StaticFiles(directory=FRONTEND_DIR), name="static")


def _extension_excel(nombre: str) -> str:
    extension = Path(nombre).suffix.lower()
    if extension not in {".xlsx", ".xlsm"}:
        raise HTTPException(status_code=400, detail="Solo se aceptan archivos .xlsx o .xlsm")
    return extension


def _guardar_upload(archivo: UploadFile, prefijo: str) -> Path:
    extension = _extension_excel(archivo.filename or "")
    destino = UPLOADS_DIR / f"{prefijo}_{uuid4().hex}{extension}"
    with destino.open("wb") as buffer:
        shutil.copyfileobj(archivo.file, buffer)
    return destino


def _nombre_salida(prefijo: str) -> Path:
    return OUTPUTS_DIR / f"{prefijo}_{uuid4().hex}.xlsx"


def _respuesta(mensaje: str, resumen: dict, archivo: Path) -> dict:
    return {
        "mensaje": mensaje,
        "resumen": resumen,
        "archivo": archivo.name,
        "download_url": f"/api/descargar/{archivo.name}",
    }


@app.get("/", include_in_schema=False)
def index() -> FileResponse:
    index_path = FRONTEND_DIR / "index.html"
    if not index_path.exists():
        raise HTTPException(status_code=404, detail="No se encontró frontend/index.html")
    return FileResponse(index_path)


@app.get("/api/salud")
def salud() -> dict[str, str]:
    return {"estado": "ok"}


@app.post("/api/procesar-listas")
def subir_y_procesar_listas(archivo_base: UploadFile = File(...)) -> dict:
    """Sube el Excel con Lista1/Lista2 y genera el archivo ordenado."""
    try:
        ruta_base = _guardar_upload(archivo_base, "base")
        ruta_salida = _nombre_salida("listas_ordenadas")
        resumen = procesar_listas(str(ruta_base), str(ruta_salida))
        return _respuesta("Listas procesadas correctamente.", resumen, ruta_salida)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/rellenar-formato")
def subir_y_rellenar_formato(
    archivo_lista_ordenada: UploadFile = File(...), archivo_formato: UploadFile = File(...)
) -> dict:
    """Sube Lista3_ordenada y un formato para completar columnas D:G."""
    try:
        ruta_lista = _guardar_upload(archivo_lista_ordenada, "lista_ordenada")
        ruta_formato = _guardar_upload(archivo_formato, "formato")
        ruta_salida = _nombre_salida("formato_rellenado")
        resumen = procesar_relleno(str(ruta_lista), str(ruta_formato), str(ruta_salida))
        return _respuesta("Formato rellenado correctamente.", resumen, ruta_salida)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/proceso-completo")
def ejecutar_proceso_completo(
    archivo_base: UploadFile = File(...), archivo_formato: UploadFile = File(...)
) -> dict:
    """Ejecuta ambos pasos: ordenar listas y rellenar el formato final."""
    try:
        ruta_base = _guardar_upload(archivo_base, "base")
        ruta_formato = _guardar_upload(archivo_formato, "formato")

        ruta_ordenada = _nombre_salida("listas_ordenadas")
        resumen_orden = procesar_listas(str(ruta_base), str(ruta_ordenada))

        ruta_final = _nombre_salida("resultado_final")
        resumen_relleno = procesar_relleno(str(ruta_ordenada), str(ruta_formato), str(ruta_final))

        resumen = {"ordenar_listas": resumen_orden, "rellenar_formato": resumen_relleno}
        respuesta = _respuesta("Proceso completo ejecutado correctamente.", resumen, ruta_final)
        respuesta["archivo_intermedio"] = ruta_ordenada.name
        respuesta["download_intermedio_url"] = f"/api/descargar/{ruta_ordenada.name}"
        return respuesta
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/descargar/{nombre_archivo}")
def descargar(nombre_archivo: str) -> FileResponse:
    """Descarga un archivo generado desde la carpeta outputs."""
    ruta = (OUTPUTS_DIR / nombre_archivo).resolve()
    if OUTPUTS_DIR.resolve() not in ruta.parents or not ruta.exists():
        raise HTTPException(status_code=404, detail="Archivo no encontrado")
    return FileResponse(
        ruta,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=nombre_archivo,
    )
