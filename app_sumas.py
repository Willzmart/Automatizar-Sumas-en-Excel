"""App para sumar las horas de cada trabajador en un Excel.

Instalar:  python -m pip install streamlit openpyxl pandas
Ejecutar:  python -m streamlit run app_sumas.py
"""
import re
from collections import Counter
from copy import copy
from datetime import date
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

# Celdas donde va el total por defecto
TOTALES_DEFECTO = ["O", "P", "Q"]

FECHA = re.compile(r"^\s*\d{1,2}[./-]\d{1,2}[./-]\d{4}")


def es_fecha(v):
    return isinstance(v, date) or (isinstance(v, str) and bool(FECHA.match(v)))


def vacia(v):
    return v is None or str(v).strip() == ""


def detectar(ws):
    """Devuelve (columna fecha, columna nombre, columnas de total)."""
    filas = list(ws.iter_rows(values_only=True))
    fechas = Counter(c for f in filas for c, v in enumerate(f, 1) if es_fecha(v))
    if not fechas:
        return None, None, []
    c_fecha = fechas.most_common(1)[0][0]
    # Fila de nombre: no tiene fecha y la siguiente fila si
    cabezas = [a for a, b in zip(filas, filas[1:])
               if not es_fecha(a[c_fecha - 1]) and es_fecha(b[c_fecha - 1])]
    textos = Counter(c for f in cabezas for c, v in enumerate(f, 1)
                     if isinstance(v, str) and not v.startswith("=")
                     and re.search(r"[^\W\d_]{2}", v))
    if not textos:
        return c_fecha, None, []
    c_nombre = textos.most_common(1)[0][0]
    totales = sorted({c for f in cabezas for c, v in enumerate(f, 1)
                      if c > c_nombre and not vacia(v)
                      and (isinstance(v, (int, float)) or str(v).startswith("="))})
    return c_fecha, c_nombre, totales


def procesar(contenido, hoja, col_fecha, col_nombre, col_dni, sumas,
             es_xlsm=False):
    """Suma cada bloque y repite DNI y nombre en sus filas de fechas.

    sumas = {columna donde va el total: columna que se suma}.
    """
    wb = load_workbook(BytesIO(contenido), keep_vba=es_xlsm)
    ws = wb[hoja]
    valores = load_workbook(BytesIO(contenido), data_only=True)[hoja]
    f_col = column_index_from_string(col_fecha)
    n_col = column_index_from_string(col_nombre)

    # Cada bloque: [fila del nombre, primera fecha, ultima fecha]
    bloques = []
    for fila in range(1, ws.max_row + 1):
        if es_fecha(ws.cell(fila, f_col).value):
            if bloques:
                bloques[-1][1] = bloques[-1][1] or fila
                bloques[-1][2] = fila
        elif not vacia(ws.cell(fila, n_col).value):
            bloques.append([fila, None, None])

    resumen, omitidos, sin_dni, textos = [], [], [], 0
    for fila, ini, fin in bloques:
        nombre = str(ws.cell(fila, n_col).value).strip()
        if ini is None:
            omitidos.append(f"Fila {fila}: {nombre}")
            continue
        dni = valores[f"{col_dni}{fila}"].value
        if vacia(dni):
            sin_dni.append(nombre)
        # Repite DNI y nombre en cada fila de fechas del trabajador
        for columna in (col_dni, col_nombre):
            cabeza = ws[f"{columna}{fila}"]
            dato = valores[f"{columna}{fila}"].value
            if vacia(dato):
                continue
            for f in range(ini, fin + 1):
                celda = ws[f"{columna}{f}"]
                if vacia(celda.value):  # no pisa datos existentes
                    celda.value = dato
                    celda.number_format = cabeza.number_format
                    celda.alignment = copy(cabeza.alignment)
        registro = {"DNI": "" if vacia(dni) else str(dni), "Trabajador": nombre,
                    "Filas sumadas": fin - ini + 1}
        for destino, origen in sumas.items():
            ws[f"{destino}{fila}"] = f"=SUM({origen}{ini}:{origen}{fin})"
            datos = [valores[f"{origen}{f}"].value for f in range(ini, fin + 1)]
            registro[f"Total {destino}"] = round(
                float(sum(v for v in datos if isinstance(v, (int, float)))), 2)
            textos += sum(isinstance(v, str) and v.strip() != "" for v in datos)
        resumen.append(registro)

    salida = BytesIO()
    wb.save(salida)
    return salida.getvalue(), pd.DataFrame(resumen), omitidos, sin_dni, textos


def main():
    st.set_page_config(page_title="Suma de horas", layout="wide")
    st.title("Suma de horas por trabajador")

    archivo = st.file_uploader("Sube tu Excel", type=["xlsx", "xlsm"])
    if archivo is None:
        st.info("Sube un archivo .xlsx o .xlsm para empezar.")
        return
    contenido = archivo.getvalue()
    try:
        wb = load_workbook(BytesIO(contenido))
    except Exception:
        st.error("No se pudo abrir el archivo. Revisa que no tenga contraseña "
                 "y guárdalo de nuevo como .xlsx.")
        return

    hojas = [h.title for h in wb.worksheets]
    hoja = st.selectbox("Hoja", hojas) if len(hojas) > 1 else hojas[0]
    ws = wb[hoja]
    c_fecha, c_nombre, _ = detectar(ws)
    ult_col = max([ws.max_column]
                  + [column_index_from_string(x) for x in TOTALES_DEFECTO])
    letras = [get_column_letter(c) for c in range(1, ult_col + 1)]
    clave = f"{archivo.file_id}-{hoja}"  # reinicia las opciones al cambiar archivo

    st.subheader("Columnas")
    st.caption("Se detectan solas. Corrígelas si alguna no coincide con tu Excel.")
    a, b, e, c = st.columns(4)
    col_fecha = a.selectbox("Fechas", letras, key=f"f{clave}",
                            index=c_fecha - 1 if c_fecha else None)
    col_nombre = b.selectbox("Nombres (se repite en cada fila)", letras, key=f"n{clave}",
                             index=c_nombre - 1 if c_nombre else None)
    col_dni = e.selectbox("DNI (se repite en cada fila)", letras, key=f"i{clave}",
                          index=c_nombre - 2 if c_nombre and c_nombre > 1 else None)
    destinos = c.multiselect("Celdas donde va el total", letras, key=f"d{clave}",
                             default=TOTALES_DEFECTO)
    if not (col_fecha and col_nombre and col_dni and destinos):
        st.warning("Elige las columnas que faltan para calcular.")
        return

    sumas = {}
    for col, d in zip(st.columns(len(destinos)), destinos):
        sumas[d] = col.selectbox(f"El total en {d} suma la columna", letras,
                                 index=letras.index(d), key=f"s{d}{clave}")

    ruta = Path(archivo.name)
    datos, tabla, omitidos, sin_dni, textos = procesar(
        contenido, hoja, col_fecha, col_nombre, col_dni, sumas,
        ruta.suffix.lower() == ".xlsm")

    st.subheader("Resultado")
    if tabla.empty:
        st.error("No se encontró ningún trabajador con fechas debajo. "
                 "Revisa las columnas de fechas y nombres.")
        return
    st.write(f"Trabajadores procesados: **{len(tabla)}**")
    ceros = [d for d in sumas if (tabla[f"Total {d}"] == 0).all()]
    if ceros:
        st.warning(f"Todos los totales salen en 0 en: {', '.join(ceros)}. "
                   "Revisa qué columna se está sumando.")
    if sin_dni:
        st.warning(f"Sin DNI al costado del nombre: {', '.join(sin_dni)}.")
    if textos:
        st.warning(f"{textos} celdas están como texto y Excel no las suma.")
    st.dataframe(tabla, hide_index=True)
    if omitidos:
        with st.expander(f"Filas sin fechas debajo, no sumadas ({len(omitidos)})"):
            st.write("\n".join(f"- {o}" for o in omitidos))
    st.download_button("Descargar Excel con sumas", datos, type="primary",
                       file_name=f"{ruta.stem}_con_sumas{ruta.suffix}")


if __name__ == "__main__":
    main()
