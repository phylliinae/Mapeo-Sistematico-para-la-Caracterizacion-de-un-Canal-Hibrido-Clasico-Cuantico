
import os
import re
import unicodedata
import pandas as pd
from collections import defaultdict
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


# ============================================================
# CONFIGURACIÓN
# ============================================================

CARPETA_BASE = (
    r"C:\Users\Camil\PycharmProjects"
    r"\Mapeo-Sistematico-para-la-Caracterizacion-de-un-Canal-Hibrido-Clasico-Cuantico"
)

ARCHIVO_SALIDA = os.path.join(
    CARPETA_BASE,
    "consolidado_registros_y_duplicados.xlsx"
)

ARCHIVOS = [
    {
        "ruta": os.path.join(
            CARPETA_BASE,
            "Mecanismos",
            "Definiciones_papers_mecanismos.xlsx"
        ),
        "dimension": "Mecanismos",
        "hoja": "Papers seleccionados",
    },
    {
        "ruta": os.path.join(
            CARPETA_BASE,
            "Metricas",
            "Matriz_extraccion_metricas.xlsx"
        ),
        "dimension": "Métricas",
        "hoja": "Extraccion",
    },
    {
        "ruta": os.path.join(
            CARPETA_BASE,
            "Comunicacion",
            "MatrizFinal.xlsx"
        ),
        "dimension": "Comunicación",
        "hoja": "Sheet1",
    },
    {
        "ruta": os.path.join(
            CARPETA_BASE,
            "Herramientas",
            "matriz_herramientas_identificadas.xlsx"
        ),
        "dimension": "Herramientas",
        "hoja": "Sheet1",
    },
]


# ============================================================
# FUNCIONES AUXILIARES
# ============================================================

def normalizar(texto):
    """Normaliza títulos para detectar diferencias de formato."""
    if pd.isna(texto):
        return ""

    texto = str(texto).strip().lower()

    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(
        caracter for caracter in texto
        if not unicodedata.combining(caracter)
    )

    # Ignora diferencias de puntuación y espacios
    texto = re.sub(r"[^a-z0-9]+", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def buscar_columna(df, posibles_nombres):
    """Encuentra una columna aunque cambie su formato o acentuación."""
    columnas_normalizadas = {
        normalizar(columna): columna
        for columna in df.columns
    }

    for nombre in posibles_nombres:
        clave = normalizar(nombre)
        if clave in columnas_normalizadas:
            return columnas_normalizadas[clave]

    return None


def limpiar_valor(valor):
    """Convierte valores vacíos en celdas vacías."""
    if pd.isna(valor):
        return ""

    valor = str(valor).strip()

    if valor.lower() in {"nan", "none", "nat"}:
        return ""

    return valor


# ============================================================
# LECTURA DE LOS ARCHIVOS
# ============================================================

registros = []

for archivo in ARCHIVOS:
    ruta = archivo["ruta"]
    dimension = archivo["dimension"]
    hoja = archivo["hoja"]

    if not os.path.exists(ruta):
        raise FileNotFoundError(
            f"No se encontró el archivo:\n{ruta}"
        )

    df = pd.read_excel(ruta, sheet_name=hoja)

    columna_id = buscar_columna(
        df, ["ID grupo", "ID", "Grupo ID"]
    )

    columna_titulo = buscar_columna(
        df, ["Título", "Titulo", "Title", "Paper"]
    )

    columna_doi = buscar_columna(
        df, ["DOI", "Digital Object Identifier"]
    )

    if columna_titulo is None:
        raise ValueError(
            f"No se encontró la columna del título en:\n{ruta}"
        )

    for _, fila in df.iterrows():
        titulo = limpiar_valor(fila[columna_titulo])

        # Omite únicamente filas sin título
        if not titulo:
            continue

        id_grupo = (
            limpiar_valor(fila[columna_id])
            if columna_id is not None else ""
        )

        doi = (
            limpiar_valor(fila[columna_doi])
            if columna_doi is not None else ""
        )

        registros.append({
            "ID grupo": id_grupo,
            "Título": titulo,
            "DOI": doi,
            "Dimensión": dimension,
            "Archivo de origen": os.path.basename(ruta),
            "Ruta de origen": ruta,
            "Clave de título": normalizar(titulo),
        })


# ============================================================
# HOJA 1: CONSERVAR TODOS LOS REGISTROS
# ============================================================

df_registros = pd.DataFrame(registros)

# Conserva las filas originales, incluso si hay títulos repetidos.
df_registros = df_registros[
    [
        "ID grupo",
        "Título",
        "DOI",
        "Dimensión",
        "Archivo de origen",
    ]
]


# ============================================================
# HOJA 2: IDENTIFICAR DUPLICADOS ENTRE ARCHIVOS
# ============================================================

grupos = defaultdict(list)

for registro in registros:
    clave = registro["Clave de título"]

    if clave:
        grupos[clave].append(registro)

duplicados = []

for clave, coincidencias in grupos.items():

    # Un duplicado requiere aparecer en más de un archivo.
    archivos_distintos = {
        registro["Ruta de origen"]
        for registro in coincidencias
    }

    if len(archivos_distintos) > 1:

        titulos = list(dict.fromkeys(
            registro["Título"]
            for registro in coincidencias
        ))

        dimensiones = list(dict.fromkeys(
            registro["Dimensión"]
            for registro in coincidencias
        ))

        archivos_origen = list(dict.fromkeys(
            registro["Archivo de origen"]
            for registro in coincidencias
        ))

        duplicados.append({
            "Título": titulos[0],
            "Variantes del título": " | ".join(titulos),
            "Cantidad de apariciones": len(coincidencias),
            "Cantidad de archivos": len(archivos_distintos),
            "Dimensiones donde aparece": " | ".join(dimensiones),
            "Archivos donde se repite": " | ".join(archivos_origen),
        })

df_duplicados = pd.DataFrame(
    duplicados,
    columns=[
        "Título",
        "Variantes del título",
        "Cantidad de apariciones",
        "Cantidad de archivos",
        "Dimensiones donde aparece",
        "Archivos donde se repite",
    ]
)

if not df_duplicados.empty:
    df_duplicados = df_duplicados.sort_values(
        by="Título",
        key=lambda columna: columna.str.lower()
    )


# ============================================================
# EXPORTAR A EXCEL
# ============================================================

with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as writer:

    df_registros.to_excel(
        writer,
        sheet_name="Registros",
        index=False
    )

    df_duplicados.to_excel(
        writer,
        sheet_name="Duplicados",
        index=False
    )

    # Dar formato a ambas hojas
    for nombre_hoja in ["Registros", "Duplicados"]:
        ws = writer.sheets[nombre_hoja]

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.sheet_view.showGridLines = False

        # Encabezados
        for celda in ws[1]:
            celda.font = Font(
                bold=True,
                color="FFFFFF"
            )
            celda.fill = PatternFill(
                fill_type="solid",
                fgColor="244062"
            )
            celda.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        ws.row_dimensions[1].height = 32

        # Ajustar ancho de columnas
        for columna in ws.columns:
            letra = get_column_letter(columna[0].column)
            encabezado = str(columna[0].value or "")

            if encabezado in {
                "Título",
                "Variantes del título",
                "Dimensiones donde aparece",
                "Archivos donde se repite",
            }:
                ancho = 48
            elif encabezado in {
                "Archivo de origen",
                "Cantidad de apariciones",
                "Cantidad de archivos",
            }:
                ancho = 27
            else:
                ancho = min(
                    max(
                        len(str(celda.value or ""))
                        for celda in columna
                    ) + 2,
                    35
                )

            ws.column_dimensions[letra].width = ancho

        # Ajustar las celdas del contenido
        for fila in ws.iter_rows(min_row=2):
            for celda in fila:
                celda.alignment = Alignment(
                    vertical="top",
                    wrap_text=True
                )

        # Crear tabla de Excel si existen filas de datos
        if ws.max_row >= 2:
            nombre_tabla = (
                "TablaRegistros"
                if nombre_hoja == "Registros"
                else "TablaDuplicados"
            )

            tabla = Table(
                displayName=nombre_tabla,
                ref=ws.dimensions
            )

            estilo = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False
            )

            tabla.tableStyleInfo = estilo
            ws.add_table(tabla)


# ============================================================
# RESUMEN
# ============================================================

print("Archivo generado correctamente.")
print(f"Ubicación: {ARCHIVO_SALIDA}")
print(f"Registros conservados: {len(df_registros)}")
print(f"Artículos con duplicados entre archivos: {len(df_duplicados)}")

print("\nRegistros por dimensión:")
print(df_registros["Dimensión"].value_counts().to_string())

print("\nDuplicados encontrados:")
if df_duplicados.empty:
    print("No se encontraron títulos repetidos entre archivos.")
else:
    print(df_duplicados[
        [
            "Título",
            "Dimensiones donde aparece",
            "Archivos donde se repite",
        ]
    ].to_string(index=False))

