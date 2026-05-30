"""Servicio para rellenar el formato final usando Lista3_ordenada."""

from __future__ import annotations

import os
from typing import Any

import openpyxl

from .ordenar_listas import HOJAS_SALIDA, limpiar_id

HOJA_LISTA = HOJAS_SALIDA["lista3"]
HOJA_FORMATO = "Hoja1"

FILA_INICIO_FORMATO = 3

# En el formato:
# A = N
# C = ID (ya escrito previamente en el formato)
# D = Col2
# E = Col3
# F = Col4
# G = Col5
COLUMNA_ID_FORMATO = 3  # C
COLUMNA_COL2 = 4  # D
COLUMNA_COL3 = 5  # E
COLUMNA_COL4 = 6  # F
COLUMNA_COL5 = 7  # G


def fila_esta_vacia(ws: Any, row: int, max_col: int = 5) -> bool:
    """True si las primeras max_col columnas de esa fila están vacías."""
    for c in range(1, max_col + 1):
        v = ws.cell(row=row, column=c).value
        if v not in (None, ""):
            return False
    return True


def cargar_lista_base_como_mapa(
    ruta_archivo: str, nombre_hoja: str = HOJA_LISTA
) -> tuple[dict[str, tuple[Any, Any, Any, Any]], dict[str, int]]:
    """
    Lee la lista base (ID, Col2..5) y devuelve:
    - un diccionario {ID_limpio: (col2, col3, col4, col5)}
    - un resumen con conteos
    """
    if not os.path.exists(ruta_archivo):
        raise FileNotFoundError(f"No se encontró el archivo de lista en: {ruta_archivo}")

    wb = openpyxl.load_workbook(ruta_archivo, data_only=True)
    if nombre_hoja not in wb.sheetnames:
        raise ValueError(
            f"No existe la hoja '{nombre_hoja}' en el archivo de lista. "
            f"Hojas encontradas: {wb.sheetnames}"
        )
    ws = wb[nombre_hoja]

    mapa_registros: dict[str, tuple[Any, Any, Any, Any]] = {}
    fila = 2  # después del encabezado
    duplicados: list[str] = []

    while fila <= ws.max_row:
        if fila_esta_vacia(ws, fila, max_col=5):
            fila += 1
            continue

        id_val = ws.cell(row=fila, column=1).value  # A = ID
        col2 = ws.cell(row=fila, column=2).value  # B = Col2
        col3 = ws.cell(row=fila, column=3).value  # C = Col3
        col4 = ws.cell(row=fila, column=4).value  # D = Col4
        col5 = ws.cell(row=fila, column=5).value  # E = Col5

        id_limpio = limpiar_id(id_val)

        if id_limpio != "":
            if id_limpio in mapa_registros:
                duplicados.append(id_limpio)
            else:
                mapa_registros[id_limpio] = (col2, col3, col4, col5)

        fila += 1

    return mapa_registros, {
        "ids_cargados_lista_base": len(mapa_registros),
        "duplicados_lista_base": len(duplicados),
    }


def rellenar_formato_por_id(
    ruta_formato: str,
    ruta_salida: str,
    mapa_registros: dict[str, tuple[Any, Any, Any, Any]],
    hoja_formato: str = HOJA_FORMATO,
) -> dict[str, int | str]:
    """
    Recorre el formato y busca el ID que ya está escrito en la columna C.
    Si encuentra ese ID en la lista base, completa D:G.
    """
    if not os.path.exists(ruta_formato):
        raise FileNotFoundError(f"No se encontró el archivo de formato en: {ruta_formato}")

    wb = openpyxl.load_workbook(ruta_formato)
    if hoja_formato not in wb.sheetnames:
        raise ValueError(
            f"No existe la hoja '{hoja_formato}' en el archivo de formato. "
            f"Hojas encontradas: {wb.sheetnames}"
        )
    ws = wb[hoja_formato]

    filas_rellenadas = 0
    ids_encontrados = 0
    ids_no_encontrados = 0

    for fila in range(FILA_INICIO_FORMATO, ws.max_row + 1):
        val_a = ws.cell(row=fila, column=1).value  # A = N
        val_id_formato = ws.cell(row=fila, column=COLUMNA_ID_FORMATO).value  # C = ID

        # Solo trabajamos en filas donde A es número
        if not isinstance(val_a, (int, float)):
            continue

        id_formato_limpio = limpiar_id(val_id_formato)

        # Si no hay ID en el formato, no se rellena nada
        if id_formato_limpio == "":
            continue

        ids_encontrados += 1

        if id_formato_limpio in mapa_registros:
            col2, col3, col4, col5 = mapa_registros[id_formato_limpio]

            ws.cell(row=fila, column=COLUMNA_COL2, value=col2)  # D
            ws.cell(row=fila, column=COLUMNA_COL3, value=col3)  # E
            ws.cell(row=fila, column=COLUMNA_COL4, value=col4)  # F
            ws.cell(row=fila, column=COLUMNA_COL5, value=col5)  # G

            filas_rellenadas += 1
        else:
            ids_no_encontrados += 1
            # Aquí NO borramos nada; solo deja esa fila como está

    os.makedirs(os.path.dirname(ruta_salida), exist_ok=True)
    wb.save(ruta_salida)

    return {
        "archivo_generado": os.path.basename(ruta_salida),
        "filas_rellenadas": filas_rellenadas,
        "ids_formato_revisados": ids_encontrados,
        "ids_no_encontrados_formato": ids_no_encontrados,
    }


def procesar_relleno(
    ruta_lista: str,
    ruta_formato: str,
    ruta_salida: str,
    hoja_lista: str = HOJA_LISTA,
    hoja_formato: str = HOJA_FORMATO,
) -> dict[str, int | str]:
    """Carga Lista3_ordenada, rellena el formato y combina los conteos."""
    mapa_registros, resumen_lista = cargar_lista_base_como_mapa(ruta_lista, nombre_hoja=hoja_lista)
    resumen_relleno = rellenar_formato_por_id(
        ruta_formato, ruta_salida, mapa_registros, hoja_formato=hoja_formato
    )
    return {**resumen_lista, **resumen_relleno}
