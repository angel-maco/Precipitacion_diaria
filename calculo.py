from io import BytesIO, StringIO

import pandas as pd


def leer_texto(contenido, separador, encabezado):
    codificacion = "utf-16" if contenido.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
    try:
        texto = contenido.decode(codificacion)
    except UnicodeDecodeError:
        texto = contenido.decode("cp1252")
    return pd.read_csv(
        StringIO(texto), sep=separador, engine="python",
        header=0 if encabezado else None, dtype=str, keep_default_na=False,
    )


def abrir_excel(contenido, extension):
    return pd.ExcelFile(BytesIO(contenido), engine="xlrd" if extension == "xls" else "openpyxl")


def leer_excel(libro, hoja, encabezado):
    return libro.parse(hoja, header=0 if encabezado else None, dtype=object, keep_default_na=False)


def normalizar_flags(columna):
    return columna.astype("string").fillna("").str.strip()


def construir_fechas(fecha, hora=None, formato=None, dia_primero=True, hora_fraccion=False):
    texto = fecha.astype("string").str.strip()
    if formato is None:
        # Las fechas ISO conservan su orden aunque el archivo use día/mes/año.
        es_iso = texto.str.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[ T]|$)", na=False)
        fechas = pd.to_datetime(texto.where(es_iso), format="mixed", errors="coerce")
        otras = pd.to_datetime(texto.where(~es_iso), format="mixed", dayfirst=dia_primero, errors="coerce")
        fechas = fechas.where(es_iso, otras)
    else:
        fechas = pd.to_datetime(texto, format=formato, errors="coerce")

    if not pd.api.types.is_datetime64_dtype(fechas.dtype):
        raise ValueError("Usa fechas y horas locales sin zonas horarias ni offsets.")
    if hora is None:
        return fechas

    horas = hora.astype("string").str.strip()
    numeros = pd.to_numeric(horas.str.replace(",", ".", regex=False), errors="coerce")
    if hora_fraccion:
        horas_numericas = (numeros * 24).round(9)
    else:
        horas_numericas = numeros
    horas_numericas = horas_numericas.where(horas_numericas.between(0, 23) & (horas_numericas % 1 == 0))

    # Excel puede entregar las horas como objetos datetime.time.
    es_reloj = horas.str.fullmatch(r"(?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d(?:\.\d+)?)?", na=False)
    relojes = horas.where(es_reloj)
    sin_segundos = relojes.str.count(":").eq(1).fillna(False)
    relojes = relojes.mask(sin_segundos, relojes + ":00")
    intervalo = pd.to_timedelta(relojes, errors="coerce")
    intervalo = intervalo.fillna(pd.to_timedelta(horas_numericas.astype(float), unit="h"))
    return fechas.dt.normalize() + intervalo


def acumular(fechas, precipitacion, minimo=24, flags_validos=None, coma_decimal=False):
    fuera_de_hora = fechas.notna() & fechas.ne(fechas.dt.floor("h"))
    fecha_valida = fechas.notna() & ~fuera_de_hora
    if not fecha_valida.any():
        raise ValueError("No se encontró ninguna fecha con una hora exacta válida.")

    texto = precipitacion.astype("string").str.strip()
    if coma_decimal:
        texto = texto.str.replace(",", ".", regex=False)
    lluvia = pd.to_numeric(texto, errors="coerce").astype(float)
    # Los valores negativos suelen representar códigos de ausencia en precipitación.
    lluvia = lluvia.where(lluvia.ge(0) & lluvia.lt(float("inf")))
    usable = fecha_valida & lluvia.notna()
    excluidas_flag = usable & ~flags_validos if flags_validos is not None else pd.Series(False, index=fechas.index)
    lluvia = lluvia.where(usable & ~excluidas_flag)

    horas = pd.DataFrame({"hora": fechas[fecha_valida], "pp": lluvia[fecha_valida]})
    duplicadas = horas["hora"].duplicated(keep=False)
    if duplicadas.any():
        ejemplos = horas.loc[duplicadas, "hora"].drop_duplicates().head(5)
        listado = ", ".join(ejemplos.dt.strftime("%Y-%m-%d %H:%M"))
        raise ValueError(f"Hay horas duplicadas ({listado}). Corrige el archivo y procesa una estación o serie por vez.")

    horas["día"] = (horas["hora"] - pd.Timedelta(hours=8)).dt.normalize()
    grupos = horas.groupby("día")
    calendario = pd.date_range(horas["día"].min(), horas["día"].max(), freq="D")
    cantidad = grupos["pp"].count().reindex(calendario, fill_value=0)
    presentes = grupos.size().reindex(calendario, fill_value=0)
    acumulada = grupos["pp"].sum(min_count=1).reindex(calendario).where(cantidad >= minimo)
    resultado = pd.DataFrame({
        "Fecha": calendario.strftime("%Y-%m-%d"),
        "Precipitación acumulada": acumulada.to_numpy(),
        "Cantidad de datos considerados": cantidad.to_numpy(),
    })
    control = resultado[["Fecha"]].copy()
    control["Horas sin registro"] = (24 - presentes).to_numpy()
    control["Registros descartados"] = (presentes - cantidad).to_numpy()
    control["Horas sin dato válido"] = (24 - cantidad).to_numpy()
    resumen = {
        "fechas_invalidas": int(fechas.isna().sum()),
        "fuera_de_hora": int(fuera_de_hora.sum()),
        "pp_invalida": int((fecha_valida & ~usable).sum()),
        "flags_excluidos": int(excluidas_flag.sum()),
    }
    return resultado, control, resumen


def exportar_excel(resultado, control):
    salida = BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as escritor:
        resultado.to_excel(escritor, sheet_name="Acumulados", index=False)
        control.to_excel(escritor, sheet_name="Cobertura", index=False)
        for hoja in escritor.sheets.values():
            hoja.freeze_panes = "B2"
            hoja.auto_filter.ref = hoja.dimensions
            for columna in hoja.columns:
                hoja.column_dimensions[columna[0].column_letter].width = len(str(columna[0].value)) + 4
    return salida.getvalue()
