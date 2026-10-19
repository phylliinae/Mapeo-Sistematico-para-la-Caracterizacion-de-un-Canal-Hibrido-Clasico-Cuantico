
import os
import pandas as pd
import unicodedata

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# =============================================================================
# CONFIGURACIÓN
# =============================================================================

CARPETA = (
    r"C:\Users\Camil\PycharmProjects"
    r"\Mapeo-Sistematico-para-la-Caracterizacion-de-un-Canal-Hibrido-Clasico-Cuantico"
    r"\Metricas"
)

ARCHIVO_ENTRADA = os.path.join(
    CARPETA,
    "AnalisisRegistros.xlsx"
)

ARCHIVO_SALIDA = os.path.join(
    CARPETA,
    "Matriz_extraccion_metricas.xlsx"
)

HOJA_ENTRADA = 0  # Primera hoja del archivo
HOJA_SALIDA = "Extraccion"


# =============================================================================
# CARGA DEL ARCHIVO
# =============================================================================

print("=" * 80)
print("GENERACIÓN DE MATRIZ DE EXTRACCIÓN - MÉTRICAS")
print("=" * 80)

print("\nCargando archivo:")
print(ARCHIVO_ENTRADA)

if not os.path.exists(ARCHIVO_ENTRADA):
    raise FileNotFoundError(
        f"No se encontró el archivo:\n{ARCHIVO_ENTRADA}"
    )

df = pd.read_excel(
    ARCHIVO_ENTRADA,
    sheet_name=HOJA_ENTRADA,
    dtype=str
).fillna("")

df.columns = df.columns.astype(str).str.strip()

print(f"\nRegistros encontrados: {len(df)}")
print(f"Columnas encontradas: {len(df.columns)}")


# =============================================================================
# COLUMNAS ORIGINALES
# =============================================================================
#
# Se conservan las columnas de identificación y análisis del registro.
# =============================================================================

columnas_base = [
    "Tipo",
    "Paper",
    "Bases de datos",
    "Acceso",
    "Link",
    "Año",
    "Autores",
    "Mecanismo de coordinación",
    "Evalúa el mecanismo",
    "Considera comunicación",
    "Presenta métricas",
    "¿Incluido?",
    "Comentarios"
]


# =============================================================================
# VERIFICAR COLUMNAS
# =============================================================================

faltantes = [
    columna
    for columna in columnas_base
    if columna not in df.columns
]

if faltantes:

    print("\nADVERTENCIA:")
    print("No se encontraron las siguientes columnas:")

    for columna in faltantes:
        print(f"  - {columna}")

    raise ValueError(
        "\nEl archivo no contiene todas las columnas esperadas."
    )


# =============================================================================
# FILTRAR REGISTROS QUE EVALÚAN EL MECANISMO
# =============================================================================

def normalizar_texto(valor):

    texto = str(valor).strip().lower()

    texto = unicodedata.normalize("NFKD", texto)

    return "".join(
        caracter
        for caracter in texto
        if not unicodedata.combining(caracter)
    )


mascara = (
    df["Evalúa el mecanismo"]
    .apply(normalizar_texto)
    .eq("si")
)

df_filtrado = df.loc[mascara, columnas_base].copy()

print("\nFiltrado aplicado:")
print("Criterio: Evalúa el mecanismo = Sí")
print(f"Registros que cumplen el criterio: {len(df_filtrado)}")

if df_filtrado.empty:

    raise ValueError(
        "No se encontraron registros con 'Sí' "
        "en la columna 'Evalúa el mecanismo'."
    )


# =============================================================================
# COLUMNAS DE EXTRACCIÓN
# =============================================================================
#
# RQ1. ¿Qué mecanismos de coordinación se identifican en los sistemas
#      distribuidos?
#
# RQ2. ¿Cómo se caracterizan o clasifican los mecanismos de coordinación
#      identificados?
#
# RQ3. ¿Qué mecanismos de coordinación han sido comparados en la literatura?
#
# Objetivo:
# Identificar los mecanismos de coordinación, sus características,
# las dimensiones utilizadas para clasificarlos y las comparaciones
# reportadas en los estudios seleccionados.
# =============================================================================

columnas_extraccion = [
    "Mecanismos de coordinación identificados",
    "Características y clasificación de los mecanismos",
    "Mecanismos comparados",
    "Métricas utilizadas en las comparaciones",
    "Tipo de evaluación",
    "Pertinencia y justificación"
]


# =============================================================================
# AGREGAR COLUMNAS VACÍAS
# =============================================================================

df_matriz = df_filtrado.copy()

for columna in columnas_extraccion:
    df_matriz[columna] = ""


# =============================================================================
# CREACIÓN DEL ARCHIVO XLSX
# =============================================================================

print("\nGenerando archivo:")
print(ARCHIVO_SALIDA)

with pd.ExcelWriter(
    ARCHIVO_SALIDA,
    engine="openpyxl"
) as writer:

    df_matriz.to_excel(
        writer,
        sheet_name=HOJA_SALIDA,
        index=False
    )


# =============================================================================
# FORMATO DEL ARCHIVO
# =============================================================================

wb = load_workbook(ARCHIVO_SALIDA)

ws = wb[HOJA_SALIDA]


# =============================================================================
# ESTILOS
# =============================================================================

relleno_encabezado = PatternFill(
    fill_type="solid",
    fgColor="1F4E78"
)

fuente_encabezado = Font(
    color="FFFFFF",
    bold=True
)

borde = Border(
    left=Side(style="thin", color="D9E1F2"),
    right=Side(style="thin", color="D9E1F2"),
    top=Side(style="thin", color="D9E1F2"),
    bottom=Side(style="thin", color="D9E1F2")
)


# =============================================================================
# FORMATO DE ENCABEZADOS
# =============================================================================

for cell in ws[1]:

    cell.fill = relleno_encabezado

    cell.font = fuente_encabezado

    cell.alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )

    cell.border = borde


# =============================================================================
# FORMATO DE CELDAS
# =============================================================================

for row in ws.iter_rows(
    min_row=2,
    max_row=ws.max_row
):

    for cell in row:

        cell.alignment = Alignment(
            vertical="top",
            wrap_text=True
        )

        cell.border = borde


# =============================================================================
# HIPERVÍNCULOS
# =============================================================================

if "Link" in df_matriz.columns:

    indice_link = df_matriz.columns.get_loc("Link") + 1

    for fila in range(2, ws.max_row + 1):

        cell = ws.cell(
            row=fila,
            column=indice_link
        )

        url = str(cell.value).strip()

        if url.startswith(("https://", "http://")):

            cell.hyperlink = url
            cell.style = "Hyperlink"


# =============================================================================
# FILTROS
# =============================================================================

ws.auto_filter.ref = ws.dimensions


# =============================================================================
# CONGELAR ENCABEZADOS
# =============================================================================

ws.freeze_panes = "C2"


# =============================================================================
# ALTURA DEL ENCABEZADO
# =============================================================================

ws.row_dimensions[1].height = 45


# =============================================================================
# ANCHO DE COLUMNAS
# =============================================================================

for i in range(1, ws.max_column + 1):

    nombre_columna = ws.cell(
        row=1,
        column=i
    ).value

    if nombre_columna in [
        "Paper",
        "Mecanismos de coordinación identificados"
    ]:

        ancho = 40

    elif nombre_columna in [
        "Autores",
        "Mecanismo de coordinación",
        "Mecanismos comparados",
        "Características y clasificación de los mecanismos"
    ]:

        ancho = 35

    elif nombre_columna in [
        "Comentarios",
        "Pertinencia y justificación",
        "Métricas utilizadas en las comparaciones"
    ]:

        ancho = 40

    elif nombre_columna in [
        "Link",
        "Bases de datos"
    ]:

        ancho = 30

    elif nombre_columna in [
        "Función en la coordinación del sistema distribuido",
        "Tipo de evaluación"
    ]:

        ancho = 30

    else:

        ancho = 18

    ws.column_dimensions[
        get_column_letter(i)
    ].width = ancho


# =============================================================================
# GUARDAR
# =============================================================================

wb.save(ARCHIVO_SALIDA)


# =============================================================================
# RESULTADO
# =============================================================================

print("\n" + "=" * 80)
print("PROCESO COMPLETADO")
print("=" * 80)

print(f"\nRegistros originales: {len(df)}")
print(f"Registros seleccionados: {len(df_matriz)}")

print("\nArchivo generado:")
print(ARCHIVO_SALIDA)

print("\nColumnas originales conservadas:")

for columna in columnas_base:
    print(f"  - {columna}")

print("\nColumnas de extracción agregadas:")

for columna in columnas_extraccion:
    print(f"  - {columna}")

print("\nTotal de columnas:")
print(len(df_matriz.columns))

