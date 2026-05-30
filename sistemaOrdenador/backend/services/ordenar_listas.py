"""Servicio para ordenar/comparar Lista1 y Lista2.

La lógica proviene del script original de Colab, adaptada para recibir rutas de
archivos locales y devolver un resumen utilizable por la API web.
"""

from __future__ import annotations

import os
import re
from typing import Any

import pandas as pd

HOJA_LISTA1 = "Lista1"
HOJA_LISTA2 = "Lista2"

COLUMNA_ID_LISTA1 = "ID"
COLUMNA_ID_LISTA2 = "ID (orden correcto)"

HOJAS_SALIDA = {
    "lista3": "Lista3_ordenada",
    "solo_lista1": "Solo_en_Lista1",
    "solo_lista2": "Solo_en_Lista2",
    "sin_id_lista1": "Sin_ID_Lista1",
    "sin_id_lista2": "Sin_ID_Lista2",
    "duplicados_lista1": "Duplicados_Lista1",
}


def limpiar_id(valor: Any) -> str:
    """
    Limpieza "a prueba de Excel":
    - Acepta número/texto/NaN
    - Quita espacios normales e invisibles, saltos de línea, tabs
    - Corrige típicos "123.0" -> "123"
    - Si queda vacío -> ""
    """
    if valor is None or (isinstance(valor, float) and pd.isna(valor)) or pd.isna(valor):
        return ""

    v = str(valor)

    # Quitar espacios invisibles comunes + normalizar espacios
    v = v.replace("\u00A0", " ")  # NBSP
    v = v.replace("\u2007", " ")  # figure space
    v = v.replace("\u202F", " ")  # narrow NBSP

    # Quitar saltos/tabulaciones
    v = v.replace("\n", " ").replace("\r", " ").replace("\t", " ")

    # Trim fuerte
    v = v.strip()

    if v == "":
        return ""

    # Si Excel lo convirtió a float tipo "123.0"
    # Solo lo convertimos si ES exacto: dígitos + ".0"
    if re.fullmatch(r"\d+\.0", v):
        v = v[:-2]

    # Colapsar múltiples espacios internos a uno (por si copiaste de PDF/tabla)
    v = re.sub(r"\s+", " ", v)

    return v


def tiene_otro_dato(row: pd.Series, columnas_excluir: list[str]) -> bool:
    """
    Detecta si una fila tiene cualquier dato real (no vacío)
    excluyendo columnas auxiliares y la columna ID.
    """
    for col in row.index:
        if col in columnas_excluir:
            continue
        val = row[col]
        if val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val):
            continue
        if str(val).strip() != "":
            return True
    return False


def leer_excel_como_texto(ruta: str, hoja: str) -> pd.DataFrame:
    """
    Lee la hoja como texto para evitar:
    - pérdida de ceros (00123)
    - 123.0 por conversiones raras
    """
    return pd.read_excel(ruta, sheet_name=hoja, dtype=str, engine="openpyxl")


def _drop_aux(df: pd.DataFrame) -> pd.DataFrame:
    for col_drop in ["ID_limpio", "tiene_otro_dato"]:
        if col_drop in df.columns:
            df.drop(columns=[col_drop], inplace=True, errors="ignore")
    return df


def procesar_listas(
    ruta_entrada: str,
    ruta_salida: str,
    hoja_lista1: str = HOJA_LISTA1,
    hoja_lista2: str = HOJA_LISTA2,
    columna_id_lista1: str = COLUMNA_ID_LISTA1,
    columna_id_lista2: str = COLUMNA_ID_LISTA2,
) -> dict[str, int | str]:
    """Procesa Lista1 y Lista2, guarda el Excel resultante y devuelve conteos."""
    if not os.path.exists(ruta_entrada):
        raise FileNotFoundError(f"No se encontró el archivo en: {ruta_entrada}")

    # 1) Leer Excel (TODO como texto)
    df1 = leer_excel_como_texto(ruta_entrada, hoja_lista1)
    df2 = leer_excel_como_texto(ruta_entrada, hoja_lista2)

    # 1.1) Validaciones útiles (para que no falle silencioso)
    if columna_id_lista1 not in df1.columns:
        raise ValueError(
            f"En {hoja_lista1} falta la columna exacta: '{columna_id_lista1}'. "
            f"Columnas encontradas: {list(df1.columns)}"
        )
    if columna_id_lista2 not in df2.columns:
        raise ValueError(
            f"En {hoja_lista2} falta la columna exacta: '{columna_id_lista2}'. "
            f"Columnas encontradas: {list(df2.columns)}"
        )

    # 2) ID limpio
    df1["ID_limpio"] = df1[columna_id_lista1].apply(limpiar_id)
    df2["ID_limpio"] = df2[columna_id_lista2].apply(limpiar_id)

    # 3) Marcar filas sin ID pero con otros datos
    df1["tiene_otro_dato"] = df1.apply(
        lambda row: tiene_otro_dato(
            row, columnas_excluir=[columna_id_lista1, "ID_limpio", "tiene_otro_dato"]
        ),
        axis=1,
    )
    df2["tiene_otro_dato"] = df2.apply(
        lambda row: tiene_otro_dato(
            row, columnas_excluir=[columna_id_lista2, "ID_limpio", "tiene_otro_dato"]
        ),
        axis=1,
    )

    sin_id_lista1 = df1[(df1["ID_limpio"] == "") & (df1["tiene_otro_dato"])].copy()
    sin_id_lista2 = df2[(df2["ID_limpio"] == "") & (df2["tiene_otro_dato"])].copy()

    df1_validos = df1[df1["ID_limpio"] != ""].copy()
    df2_validos = df2[df2["ID_limpio"] != ""].copy()

    # 4) Duplicados en Lista1
    duplicados_mascara = df1_validos["ID_limpio"].duplicated(keep=False)
    duplicados_lista1 = df1_validos[duplicados_mascara].copy()

    # Nos quedamos con la primera ocurrencia por ID
    df1_unicos = df1_validos.drop_duplicates(subset="ID_limpio", keep="first").copy()

    # 5) Sets de IDs
    ids1 = set(df1_unicos["ID_limpio"])
    ids2 = set(df2_validos["ID_limpio"])

    ids_en_ambas = ids1.intersection(ids2)
    ids_solo_en_lista1 = ids1 - ids2
    ids_solo_en_lista2 = ids2 - ids1

    # 6) Lista3_ordenada: orden de Lista2, data de Lista1
    mapa_id_fila = df1_unicos.set_index("ID_limpio")

    filas_lista3 = []
    for id_ in df2_validos["ID_limpio"]:
        if id_ in ids_en_ambas:
            filas_lista3.append(mapa_id_fila.loc[id_])

    lista3_ordenada = (
        pd.DataFrame(filas_lista3) if filas_lista3 else pd.DataFrame(columns=df1_unicos.columns)
    )

    # 7) Solo en lista1 / solo en lista2
    solo_en_lista1 = df1_unicos[df1_unicos["ID_limpio"].isin(ids_solo_en_lista1)].copy()
    solo_en_lista2 = df2_validos[df2_validos["ID_limpio"].isin(ids_solo_en_lista2)].copy()

    # 8) Quitar columnas auxiliares antes de exportar
    lista3_ordenada = _drop_aux(lista3_ordenada)
    solo_en_lista1 = _drop_aux(solo_en_lista1)
    solo_en_lista2 = _drop_aux(solo_en_lista2)
    sin_id_lista1 = _drop_aux(sin_id_lista1)
    sin_id_lista2 = _drop_aux(sin_id_lista2)
    duplicados_lista1 = _drop_aux(duplicados_lista1)

    # 9) Guardar
    os.makedirs(os.path.dirname(ruta_salida), exist_ok=True)
    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        lista3_ordenada.to_excel(writer, sheet_name=HOJAS_SALIDA["lista3"], index=False)
        solo_en_lista1.to_excel(writer, sheet_name=HOJAS_SALIDA["solo_lista1"], index=False)
        solo_en_lista2.to_excel(writer, sheet_name=HOJAS_SALIDA["solo_lista2"], index=False)
        sin_id_lista1.to_excel(writer, sheet_name=HOJAS_SALIDA["sin_id_lista1"], index=False)
        sin_id_lista2.to_excel(writer, sheet_name=HOJAS_SALIDA["sin_id_lista2"], index=False)
        duplicados_lista1.to_excel(writer, sheet_name=HOJAS_SALIDA["duplicados_lista1"], index=False)

    return {
        "archivo_generado": os.path.basename(ruta_salida),
        "ids_validos_lista1": len(df1_validos),
        "ids_validos_lista2": len(df2_validos),
        "ids_en_ambas": len(ids_en_ambas),
        "ids_solo_en_lista1": len(ids_solo_en_lista1),
        "ids_solo_en_lista2": len(ids_solo_en_lista2),
        "sin_id_lista1": len(sin_id_lista1),
        "sin_id_lista2": len(sin_id_lista2),
        "duplicados_lista1": len(duplicados_lista1),
    }
