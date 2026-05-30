# Sistema Ordenador de Listas

Primera versión web en FastAPI para adaptar los dos procesos originales de Google Colab a una aplicación local sencilla.

## Estructura

```text
sistemaOrdenador/
├── backend/
│   ├── main.py
│   ├── services/
│   │   ├── ordenar_listas.py
│   │   └── rellenar_formato.py
│   ├── uploads/
│   └── outputs/
└── frontend/
    └── index.html
```

## Dependencias

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Ejecución

```bash
uvicorn sistemaOrdenador.backend.main:app --reload
```

Luego abre <http://127.0.0.1:8000/>.

## Endpoints

- `GET /`: interfaz HTML simple.
- `GET /api/salud`: prueba de salud del backend.
- `POST /api/procesar-listas`: recibe un Excel con `Lista1` y `Lista2`, genera el archivo ordenado.
- `POST /api/rellenar-formato`: recibe el archivo con `Lista3_ordenada` y el formato final, completa columnas D:G.
- `POST /api/proceso-completo`: ejecuta ambos procesos con el archivo base y el formato.
- `GET /api/descargar/{nombre_archivo}`: descarga archivos generados en `backend/outputs`.

## Notas sobre la adaptación

- Se eliminó Google Colab/Drive; ahora los archivos se suben desde el navegador.
- La limpieza de ID se mantiene con la misma lógica del script original: espacios invisibles, saltos de línea, tabs, trim fuerte, `123.0` a `123` y colapso de espacios internos.
- La función de limpieza se centralizó para que ambos servicios comparen IDs exactamente igual.
- No se agregó login, base de datos, Docker, roles, historial ni framework frontend avanzado.
