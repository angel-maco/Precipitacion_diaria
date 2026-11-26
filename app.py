from hashlib import sha256
from pathlib import Path
from os import getenv
from zipfile import BadZipFile

import streamlit as st
from xlrd import XLRDError
from openpyxl.utils.exceptions import InvalidFileException

from calculo import (
    abrir_excel, acumular, construir_fechas, exportar_excel,
    leer_excel, leer_texto, normalizar_flags,
)

st.set_page_config(page_title="Precipitación diaria", layout="wide")
st.title("Acumulados diarios de precipitación")
st.caption("Cada día abarca desde las 08:00 hasta las 07:00 del día siguiente, inclusive.")

paquete_local = getenv("PRECIPITACION_PAQUETE_LOCAL")
if paquete_local:
    paquete = Path(paquete_local)
    st.download_button("Descargar programa para instalar", paquete.read_bytes(), paquete.name, "application/zip")

archivo = st.file_uploader("Carga un archivo horario", type=["txt", "csv", "xlsx", "xls", "xlsm"])
if archivo is None:
    st.stop()

contenido = archivo.getvalue()
identificador = sha256(contenido).hexdigest()
extension = Path(archivo.name).suffix.lower().lstrip(".")
encabezado = st.checkbox("La primera fila contiene los nombres de las columnas", value=True)
try:
    if extension in {"xls", "xlsx", "xlsm"}:
        with abrir_excel(contenido, extension) as libro:
            hoja = st.selectbox("Hoja de Excel", libro.sheet_names, key=f"hoja-{identificador}")
            datos = leer_excel(libro, hoja, encabezado)
        origen = (identificador, hoja, encabezado)
    else:
        separadores = {"Automático": None, "Coma": ",", "Punto y coma": ";", "Tabulación": "\t",
                       "Barra vertical": "|", "Espacios (columnas sin espacios internos)": r"\s+"}
        separador = st.selectbox("Separador de columnas", list(separadores))
        datos = leer_texto(contenido, separadores[separador], encabezado)
        origen = (identificador, separador, encabezado)
except (ValueError, OSError, ImportError, UnicodeError, SyntaxError, BadZipFile, XLRDError, InvalidFileException) as error:
    st.error(f"No se pudo leer el archivo. {error}")
    st.stop()
if datos.empty or len(datos.columns) < 2:
    st.error("Se requieren filas de datos y al menos dos columnas. Si es un TXT o CSV, revisa el separador.")
    st.stop()
if not encabezado:
    datos.columns = [f"Columna {i}" for i in range(1, len(datos.columns) + 1)]

with st.expander("Vista previa del archivo", expanded=True):
    st.dataframe(datos.head(10).astype("string"), hide_index=True)

st.subheader("Columnas y criterios")
columnas = list(datos.columns)
separadas = st.radio("¿Cómo están registradas la fecha y la hora?", ["Juntas", "En columnas separadas"],
                     horizontal=True) == "En columnas separadas"
fecha = st.selectbox("Columna de fecha" if separadas else "Columna de fecha y hora", columnas,
                     index=None, key=f"fecha-{origen}")
hora = None
fraccion = False
if separadas:
    hora = st.selectbox("Columna de hora", [columna for columna in columnas if columna != fecha],
                        index=None, key=f"hora-{origen}-{fecha}")
    fraccion = st.checkbox("Interpretar las horas numéricas como fracciones de día de Excel")
pp = st.selectbox("Columna de precipitación", [c for c in columnas if c not in (fecha, hora)],
                  index=None, key=f"pp-{origen}-{fecha}-{hora}")
with st.expander("Formatos y mínimo de datos"):
    orden = st.selectbox("Orden para fechas ambiguas", ["Día/mes/año", "Mes/día/año"])
    formato = st.text_input("Formato exacto de fecha, opcional",
                            placeholder="%d/%m/%Y" if separadas else "%d/%m/%Y %H:%M").strip()
    decimal = st.selectbox("Separador decimal de la precipitación", ["Punto", "Coma"])
    minimo = st.number_input("Mínimo de horas válidas para publicar el acumulado", 1, 24, 24)

usar_flag = st.checkbox("¿Deseas aplicar un filtro por flag?")
flag = None
elegidos = []
if usar_flag:
    flag = st.selectbox("Columna de flag", [c for c in columnas if c not in (fecha, hora, pp)],
                        index=None, key=f"flag-{origen}-{fecha}-{hora}-{pp}")
    if flag is not None:
        valores = normalizar_flags(datos[flag])
        opciones = sorted(valores.unique())
        elegidos = st.multiselect("Flags permitidos", opciones,
                                  format_func=lambda valor: repr(valor) if valor else "(celda vacía)",
                                  key=f"valores-{origen}-{flag}")

configuracion = (origen, fecha, hora, pp, separadas, fraccion, orden, formato, decimal, minimo,
                 usar_flag, flag, tuple(elegidos))
listo = fecha is not None and pp is not None and (not separadas or hora is not None)
listo = listo and (not usar_flag or (flag is not None and bool(elegidos)))
if st.button("Calcular acumulados", type="primary", disabled=not listo):
    st.session_state.pop("resultado", None)
    try:
        fechas = construir_fechas(datos[fecha], datos[hora] if separadas else None, formato or None,
                                  orden == "Día/mes/año", fraccion)
        resultado, control, resumen = acumular(
            fechas, datos[pp], minimo, valores.isin(elegidos) if usar_flag else None, decimal == "Coma",
        )
        st.session_state["resultado"] = (configuracion, resultado, control, resumen)
    except (ValueError, TypeError, OverflowError) as error:
        st.error(str(error))

guardado = st.session_state.get("resultado")
if guardado is not None and guardado[0] == configuracion:
    _, resultado, control, resumen = guardado
    st.subheader("Acumulados diarios")
    st.caption(f"{resultado['Precipitación acumulada'].count()} de {len(resultado)} días alcanzaron el mínimo de {minimo} horas válidas.")
    st.dataframe(resultado, hide_index=True)
    with st.expander("Cobertura y registros descartados"):
        st.write(f"Filas con fecha u hora ilegible: {resumen['fechas_invalidas']}. "
                 f"Filas fuera de una hora exacta: {resumen['fuera_de_hora']}. "
                 f"Precipitación ausente, no numérica o negativa: {resumen['pp_invalida']}. "
                 f"Filas excluidas por flag: {resumen['flags_excluidos']}.")
        st.dataframe(control, hide_index=True)
    a, b = st.columns(2)
    a.download_button("Descargar CSV", resultado.to_csv(index=False).encode("utf-8-sig"),
                      "precipitacion_diaria.csv", "text/csv")
    b.download_button("Descargar Excel", exportar_excel(resultado, control),
                      "precipitacion_diaria.xlsx",
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
