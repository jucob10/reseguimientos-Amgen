# -*- coding: utf-8 -*-
"""
==============================================================
  RESEGUIMIENTOS AMGEN — Cruce con la base de asignación
==============================================================
La base de asignación de enfermeros (un caso por enfermero y por mes) se
publica junto con la página, cifrada con contraseña: el repositorio y la
página son públicos y la base trae números de caso.

  - cifrar / descifrar: AES-GCM con clave derivada de la contraseña (PBKDF2).
  - cruzar: une cada asignación (caso × mes) con el resultado del análisis
    del caso, por Número del caso.
  - por_enfermero: informe por enfermero asignado.

La base se actualiza con actualizar_asignacion.bat.
"""

import gzip
import io
import os
import re

import pandas as pd
from cryptography.exceptions import InvalidTag
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from openpyxl import Workbook

import validaciones as val
from consolidar_data import _hoja_tabla

COL_CASO = val.COL_CASO
COL_PERIODO = "Periodo"
COL_ANO = "Año"
COL_MES = "Mes"
COL_ENFERMERO = "Enfermero(a) asignado"
COL_ZONA = "Zona asignación"
COL_PROGRAMA = "Programa"
COL_EN_BD = "En BD pacientes"
COL_RESULTADO = "Resultado"

# Columnas que se guardan de la base original → nombre en la página
COLUMNAS_BASE = {
    "Period": COL_PERIODO,
    "Fecha Asignado": "Fecha asignado",
    "Número del caso": COL_CASO,
    "Enfermero Asignado": COL_ENFERMERO,
    "ZONA": COL_ZONA,
    "Program": "Programa asignación",
    "Razon de Estado Mes": "Razón de estado del mes",
}

MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
         "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]

RES_NO_BD = "No está en BD pacientes"
RES_SIN_SEG = "Sin seguimiento"
RES_SIN_HALL = "Sin hallazgos"
RES_CON_HALL = "Con hallazgos"

_MAGIA = b"RSASIG1"
_ITERACIONES = 390_000


# ─────────────────────────────────────────────────────────────────────────────
#  CIFRADO
# ─────────────────────────────────────────────────────────────────────────────
def _clave(contrasena: str, sal: bytes) -> bytes:
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=sal, iterations=_ITERACIONES)
    return kdf.derive(contrasena.encode("utf-8"))


def cifrar(df: pd.DataFrame, contrasena: str) -> bytes:
    datos = gzip.compress(df.to_csv(index=False).encode("utf-8"))
    sal, nonce = os.urandom(16), os.urandom(12)
    return _MAGIA + sal + nonce + AESGCM(_clave(contrasena, sal)).encrypt(nonce, datos, _MAGIA)


def descifrar(contenido: bytes, contrasena: str) -> pd.DataFrame:
    """Retorna la base de asignación. ValueError si la contraseña no es correcta."""
    if not contenido.startswith(_MAGIA):
        raise ValueError("El archivo de asignación no tiene el formato esperado")
    n = len(_MAGIA)
    sal, nonce, cifrado = contenido[n:n + 16], contenido[n + 16:n + 28], contenido[n + 28:]
    try:
        datos = AESGCM(_clave(contrasena, sal)).decrypt(nonce, cifrado, _MAGIA)
    except InvalidTag:
        raise ValueError("Contraseña incorrecta") from None
    df = pd.read_csv(io.BytesIO(gzip.decompress(datos)), dtype={COL_CASO: str},
                     parse_dates=["Fecha asignado"])
    return _completar(df)


# ─────────────────────────────────────────────────────────────────────────────
#  PREPARACIÓN
# ─────────────────────────────────────────────────────────────────────────────
def _limpiar_texto(serie: pd.Series) -> pd.Series:
    return serie.astype("string").str.strip().str.replace(r"\s+", " ", regex=True)


def preparar_base(df_original: pd.DataFrame) -> pd.DataFrame:
    """Toma la hoja 'Datos' del Excel de asignación y deja solo las columnas necesarias."""
    faltan = [c for c in COLUMNAS_BASE if c not in df_original.columns]
    if faltan:
        raise ValueError(f"Al archivo de asignación le faltan las columnas: {', '.join(faltan)}")
    df = df_original[list(COLUMNAS_BASE)].rename(columns=COLUMNAS_BASE)
    df = df.dropna(subset=[COL_CASO, COL_PERIODO])
    df[COL_PERIODO] = df[COL_PERIODO].astype(int)
    for col in (COL_CASO, COL_ENFERMERO, "Programa asignación", "Razón de estado del mes"):
        df[col] = _limpiar_texto(df[col])
    df[COL_CASO] = df[COL_CASO].str.upper()
    df[COL_ZONA] = _limpiar_texto(df[COL_ZONA]).str.upper()
    return df.reset_index(drop=True)


def _completar(df: pd.DataFrame) -> pd.DataFrame:
    df[COL_PERIODO] = df[COL_PERIODO].astype(int)
    df[COL_ANO] = df[COL_PERIODO] // 100
    df[COL_MES] = df[COL_PERIODO] % 100
    return df


def nombre_mes(mes: int) -> str:
    return f"{int(mes):02d} - {MESES[int(mes) - 1]}" if 1 <= int(mes) <= 12 else str(mes)


# ─────────────────────────────────────────────────────────────────────────────
#  CRUCE
# ─────────────────────────────────────────────────────────────────────────────
def cruzar(reporte: dict, asignacion: pd.DataFrame) -> dict:
    """
    Une cada asignación (caso × mes) con el resultado del análisis del caso.
    Retorna dict con:
      detalle   : una fila por asignación, con el resultado del caso
      hallazgos : los hallazgos de los casos asignados, una vez por cada mes asignado
    """
    cons = reporte["consolidado"].copy()
    cons[COL_CASO] = _limpiar_texto(cons[COL_CASO]).str.upper()
    cols_caso = [c for c in [COL_CASO, COL_PROGRAMA, "Estado", "Razón del estado", "Enfermero(a) de campo",
                             val.COL_INICIO, *val.VALIDACIONES, val.COL_N_CRITERIOS, val.COL_N_HALLAZGOS]
                 if c in cons.columns]
    casos = cons[cols_caso].drop_duplicates(COL_CASO).rename(columns={val.COL_INICIO: "Último seguimiento"})

    det = asignacion.merge(casos, on=COL_CASO, how="left", indicator=True)
    en_bd = det.pop("_merge") == "both"
    det[COL_EN_BD] = en_bd.map({True: "Sí", False: "No"})
    if COL_PROGRAMA in det.columns:
        det[COL_PROGRAMA] = det[COL_PROGRAMA].fillna(det["Programa asignación"])
    else:
        det[COL_PROGRAMA] = det["Programa asignación"]
    n_hall = pd.to_numeric(det.get(val.COL_N_HALLAZGOS), errors="coerce")
    det[COL_RESULTADO] = RES_CON_HALL
    det.loc[n_hall == 0, COL_RESULTADO] = RES_SIN_HALL
    det.loc[n_hall.isna(), COL_RESULTADO] = RES_SIN_SEG
    det.loc[~en_bd, COL_RESULTADO] = RES_NO_BD

    claves = [COL_CASO, COL_PERIODO, COL_ANO, COL_MES, COL_ENFERMERO, COL_ZONA, COL_PROGRAMA]
    df_h = reporte["hallazgos"].copy()
    df_h[COL_CASO] = _limpiar_texto(df_h[COL_CASO]).str.upper()
    df_h = df_h.drop(columns=[c for c in (COL_PROGRAMA,) if c in df_h.columns])
    hall = det[claves].merge(df_h, on=COL_CASO, how="inner")

    orden = claves + [c for c in det.columns if c not in claves]
    return {"detalle": det[orden], "hallazgos": hall}


def filtrar(cruce: dict, ano=None, meses=None, programas=None, enfermeros=None) -> dict:
    """Aplica los filtros a detalle y hallazgos. Listas vacías o None = todos."""
    def mascara(df):
        m = pd.Series(True, index=df.index)
        if ano is not None:
            m &= df[COL_ANO] == ano
        if meses:
            m &= df[COL_MES].isin(meses)
        if programas:
            m &= df[COL_PROGRAMA].isin(programas)
        if enfermeros:
            m &= df[COL_ENFERMERO].isin(enfermeros)
        return m
    return {k: df[mascara(df)] for k, df in cruce.items()}


def por_enfermero(detalle: pd.DataFrame, hallazgos: pd.DataFrame) -> pd.DataFrame:
    """Informe por enfermero asignado."""
    if detalle.empty:
        return pd.DataFrame()
    g = detalle.groupby(COL_ENFERMERO, dropna=False)
    tabla = pd.DataFrame({
        "Casos asignados": g.size(),
        RES_NO_BD: g[COL_RESULTADO].apply(lambda s: (s == RES_NO_BD).sum()),
        RES_SIN_SEG: g[COL_RESULTADO].apply(lambda s: (s == RES_SIN_SEG).sum()),
        "Casos validados": g[COL_RESULTADO].apply(lambda s: s.isin([RES_SIN_HALL, RES_CON_HALL]).sum()),
        "Casos con hallazgos": g[COL_RESULTADO].apply(lambda s: (s == RES_CON_HALL).sum()),
    })
    tabla["% con hallazgos"] = (tabla["Casos con hallazgos"] / tabla["Casos validados"].where(tabla["Casos validados"] > 0)
                                * 100).round(1).fillna(0)
    if not hallazgos.empty:
        sev = hallazgos.groupby([COL_ENFERMERO, "Severidad"]).size().unstack(fill_value=0)
        tabla["Hallazgos"] = hallazgos.groupby(COL_ENFERMERO).size()
        for s in (val.ALTA, val.MEDIA, val.BAJA):
            tabla[s] = sev[s] if s in sev.columns else 0
    else:
        tabla["Hallazgos"] = 0
        for s in (val.ALTA, val.MEDIA, val.BAJA):
            tabla[s] = 0
    for v in val.VALIDACIONES:
        if v in detalle.columns:
            tabla[v] = g[v].apply(lambda s: (s.notna() & (s != "OK")).sum())
    tabla = tabla.fillna(0)
    enteros = [c for c in tabla.columns if c != "% con hallazgos"]
    tabla[enteros] = tabla[enteros].astype(int)
    return tabla.sort_values("Casos asignados", ascending=False).reset_index()


# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL
# ─────────────────────────────────────────────────────────────────────────────
def exportar_excel(informe: pd.DataFrame, detalle: pd.DataFrame, hallazgos: pd.DataFrame) -> bytes:
    """Excel del cruce (con los filtros aplicados): Por enfermero, Casos asignados, Hallazgos."""
    hall = hallazgos.copy()
    if "Fecha llamada" in hall.columns:
        hall["Fecha llamada"] = pd.to_datetime(hall["Fecha llamada"]).dt.strftime("%d/%m/%Y %H:%M")
    wb = Workbook(write_only=True)
    _hoja_tabla(wb, informe, "Por enfermero", "1F4E79")
    _hoja_tabla(wb, detalle, "Casos asignados", "1F4E79",
                colores_celda={COL_RESULTADO: {RES_CON_HALL: "F8CBAD", RES_SIN_SEG: "FFE699",
                                               RES_NO_BD: "D9D9D9", RES_SIN_HALL: "C6EFCE"}})
    _hoja_tabla(wb, hall, "Hallazgos", "833C0B",
                colores_celda={"Severidad": {val.ALTA: "F8CBAD", val.MEDIA: "FFE699", val.BAJA: "DDEBF7"}},
                anchos={"Hallazgo": 70, "DETALLE": 70})
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def nombre_archivo_excel(ano, meses) -> str:
    sufijo = f"{ano}" + (("_" + "-".join(f"{int(m):02d}" for m in sorted(meses))) if meses else "")
    return f"Cruce_asignacion_{re.sub(r'[^0-9_-]', '', sufijo)}.xlsx"
