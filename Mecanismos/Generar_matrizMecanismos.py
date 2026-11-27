import os
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# =============================================================================
# CONFIGURACIÓN
# =============================================================================

CARPETA = Path(__file__).resolve().parent
GENERADOS = CARPETA.parent / "generados" / CARPETA.name
GENERADOS.mkdir(parents=True, exist_ok=True)
ARCHIVO_ENTRADA = CARPETA / "Comparacion_registros_mecanismos.xlsx"
ARCHIVO_SALIDA = GENERADOS / "Plantilla_mecanismos.xlsx"
HOJA_ENTRADA = "Comparacion"



# =============================================================================
# CARGA DEL ARCHIVO
# =============================================================================

print("=" * 80)
print("GENERACIÓN DE MATRIZ DE EXTRACCIÓN - MECANISMOS DE COORDINACIÓN")
print("=" * 80)

print("\nCargando archivo:")
print(ARCHIVO_ENTRADA)

if not os.path.exists(ARCHIVO_ENTRADA):
    raise FileNotFoundError(
        f"No se encontró el archivo:\n{ARCHIVO_ENTRADA}"
    )

df = pd.read_excel(
    ARCHIVO_ENTRADA,
    sheet_name=HOJA_ENTRADA
)

print(f"\nHoja utilizada: {HOJA_ENTRADA}")
print(f"Registros encontrados: {len(df)}")
print(f"Columnas encontradas: {len(df.columns)}")


# =============================================================================
# COLUMNAS DE LA MATRIZ DE CONSOLIDACIÓN
# =============================================================================

columnas_base = [
    "ID grupo",
    "Título",
    "DOI",
    "WOS",
    "EBSCO",
    "Scopus",
    "IEEE Xplore",
    "Cantidad de bases",
    "Bases",
    "Duplicado",
    "Tipo de coincidencia",
    "Clasificación"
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
# CONSERVAR COLUMNAS ORIGINALES
# =============================================================================

df_matriz = df[columnas_base].copy()


# =============================================================================
# COLUMNAS DE EXTRACCIÓN
# =============================================================================
#
# RQ1. ¿Qué mecanismos de coordinación se identifican en los sistemas
#      distribuidos y, particularmente, en sistemas distribuidos cuánticos?
#
# RQ2. ¿Qué características presentan los mecanismos de coordinación
#      identificados?
#
# RQ3. ¿Qué función cumplen los mecanismos de coordinación en la
#      coordinación de los componentes del sistema distribuido?
#
# RQ4. ¿Qué métricas o criterios se utilizan para evaluar los mecanismos
#      de coordinación identificados?
#
# Objetivo:
# Identificar, caracterizar y analizar los mecanismos de coordinación
# utilizados en sistemas distribuidos, considerando su función y los
# criterios empleados para evaluar su comportamiento.
# =============================================================================

columnas_extraccion = [
    "Mecanismo de coordinación identificado",
    "Descripción y características principales",
    "Función en la coordinación del sistema distribuido",
    "Métricas o criterios de evaluación",
    "Pertinencia y justificación"
]


# =============================================================================
# AGREGAR COLUMNAS VACÍAS
# =============================================================================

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
        sheet_name="Extraccion",
        index=False
    )


# =============================================================================
# FORMATO DEL ARCHIVO
# =============================================================================

wb = load_workbook(ARCHIVO_SALIDA)

ws = wb["Extraccion"]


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

    if nombre_columna == "Título":

        ancho = 40

    elif nombre_columna == "Mecanismo de coordinación identificado":

        ancho = 35

    elif nombre_columna in [
        "Descripción y características principales",
        "Función en la coordinación del sistema distribuido",
        "Métricas o criterios de evaluación",
        "Pertinencia y justificación"
    ]:

        ancho = 40

    elif nombre_columna in [
        "DOI",
        "Bases"
    ]:

        ancho = 28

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

print(f"\nRegistros incluidos: {len(df_matriz)}")

print("\nArchivo generado:")
print(ARCHIVO_SALIDA)

print("\nColumnas originales:")

for columna in columnas_base:
    print(f"  - {columna}")

print("\nColumnas de extracción:")

for columna in columnas_extraccion:
    print(f"  - {columna}")

print("\nTotal de columnas:")
print(len(df_matriz.columns))