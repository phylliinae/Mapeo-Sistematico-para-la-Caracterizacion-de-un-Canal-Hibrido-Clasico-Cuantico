from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ============================================================
# CONFIGURACIÓN
# ============================================================

CARPETA = Path(__file__).resolve().parent

ARCHIVO_ENTRADA = CARPETA / "Matriz_extraccion_mecanismos.xlsx"

ARCHIVO_SALIDA = CARPETA / "Definiciones_papers_mecanismos.xlsx"

# COLUMNA QUE DEFINE LA SELECCIÓN
COLUMNA_FILTRO = "Mecanismo de coordinación identificado"


# ============================================================
# FUNCIÓN PARA IDENTIFICAR "SÍ"
# ============================================================

def es_si(valor):

    if pd.isna(valor):
        return False

    valor = str(valor).strip().lower()

    return valor in ["sí", "si"]


# ============================================================
# VERIFICAR ARCHIVO
# ============================================================

print("=" * 70)
print("LECTURA DEL ARCHIVO")
print("=" * 70)

print("\nArchivo:")
print(ARCHIVO_ENTRADA)

if not ARCHIVO_ENTRADA.exists():

    print("\nERROR: no se encontró el archivo.")
    raise SystemExit(1)


# ============================================================
# LEER EXCEL
# ============================================================

df = pd.read_excel(ARCHIVO_ENTRADA)

# Limpiar encabezados
df.columns = [str(col).strip() for col in df.columns]


# ============================================================
# MOSTRAR COLUMNAS
# ============================================================

print("\n" + "=" * 70)
print("COLUMNAS DETECTADAS")
print("=" * 70)

for i, columna in enumerate(df.columns, 1):
    print(f"{i}. [{columna}]")


# ============================================================
# VERIFICAR COLUMNA DE FILTRO
# ============================================================

if COLUMNA_FILTRO not in df.columns:

    print("\nERROR: no se encontró la columna:")
    print(f"[{COLUMNA_FILTRO}]")

    print("\nColumnas disponibles:")

    for columna in df.columns:
        print(f"- [{columna}]")

    raise SystemExit(1)


# ============================================================
# MOSTRAR VALORES DE LA COLUMNA
# ============================================================

print("\n" + "=" * 70)
print(f"VALORES DE '{COLUMNA_FILTRO}'")
print("=" * 70)

print(df[COLUMNA_FILTRO].value_counts(dropna=False))


# ============================================================
# FILTRAR PAPERS CON "SÍ"
# ============================================================

df_seleccionados = df[
    df[COLUMNA_FILTRO].apply(es_si)
].copy()


# ============================================================
# RESULTADOS
# ============================================================

print("\n" + "=" * 70)
print("RESULTADO DE LA SELECCIÓN")
print("=" * 70)

print(f"\nTotal de papers:          {len(df)}")
print(f"Papers seleccionados:     {len(df_seleccionados)}")
print(f"Papers no seleccionados:  {len(df) - len(df_seleccionados)}")


# ============================================================
# MOSTRAR PAPERS SELECCIONADOS
# ============================================================

print("\n" + "=" * 70)
print("PAPERS SELECCIONADOS")
print("=" * 70)

if df_seleccionados.empty:

    print("\nNo hay papers marcados con 'Sí'.")

else:

    for _, fila in df_seleccionados.iterrows():

        print(f"\nID grupo: {fila.get('ID grupo', 'No disponible')}")
        print(f"Título: {fila.get('Título', 'No disponible')}")
        print(
            f"{COLUMNA_FILTRO}: "
            f"{fila[COLUMNA_FILTRO]}"
        )


# ============================================================
# GUARDAR RESULTADO EN EXCEL
# ============================================================

df_seleccionados.to_excel(
    ARCHIVO_SALIDA,
    index=False
)


# ============================================================
# FORMATEAR EXCEL
# ============================================================

wb = load_workbook(ARCHIVO_SALIDA)
ws = wb.active

# Nombre de la hoja
ws.title = "Papers seleccionados"


# ------------------------------------------------------------
# ENCABEZADO
# ------------------------------------------------------------

relleno = PatternFill(
    fill_type="solid",
    fgColor="1F4E78"
)

fuente = Font(
    color="FFFFFF",
    bold=True
)

borde = Border(
    bottom=Side(
        style="thin",
        color="D9E1F2"
    )
)

for celda in ws[1]:

    celda.fill = relleno
    celda.font = fuente

    celda.alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )

    celda.border = borde


# ------------------------------------------------------------
# FILTRO Y CONGELAR ENCABEZADO
# ------------------------------------------------------------

ws.auto_filter.ref = ws.dimensions
ws.freeze_panes = "A2"


# ------------------------------------------------------------
# ANCHOS DE COLUMNA
# ------------------------------------------------------------

anchos = {
    "A": 10,
    "B": 60,
    "C": 32,
    "D": 10,
    "E": 10,
    "F": 10,
    "G": 15,
    "H": 18,
    "I": 38,
    "J": 15,
    "K": 28,
    "L": 30,
    "M": 30,
    "N": 55,
    "O": 45,
    "P": 35,
    "Q": 45
}

for columna, ancho in anchos.items():

    ws.column_dimensions[columna].width = ancho


# ------------------------------------------------------------
# AJUSTAR TEXTO
# ------------------------------------------------------------

for fila in ws.iter_rows():

    for celda in fila:

        # Mantener centrado el encabezado
        if celda.row == 1:

            celda.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        else:

            celda.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )


# ------------------------------------------------------------
# ALTURA DEL ENCABEZADO
# ------------------------------------------------------------

ws.row_dimensions[1].height = 45


# ============================================================
# GUARDAR CAMBIOS
# ============================================================

wb.save(ARCHIVO_SALIDA)


# ============================================================
# FINAL
# ============================================================

print("\n" + "=" * 70)
print("ARCHIVO GENERADO")
print("=" * 70)

print("\nArchivo de salida:")
print(ARCHIVO_SALIDA)

print(f"\nPapers seleccionados: {len(df_seleccionados)}")

if len(df_seleccionados) == 11:
    print("Correcto: se encontraron los 11 papers esperados.")

elif len(df_seleccionados) != 11:
    print(
        "ADVERTENCIA: se esperaban 11 papers, "
        f"pero se encontraron {len(df_seleccionados)}. "
        "Revisa los valores de la columna de selección."
    )

print("\nProceso terminado.")