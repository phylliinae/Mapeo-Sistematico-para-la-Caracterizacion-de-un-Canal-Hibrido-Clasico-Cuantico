from pathlib import Path
from tempfile import NamedTemporaryFile
import re
import unicodedata

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


RESULTADOS = Path(__file__).resolve().parents[1] / "resultados"
SALIDA = RESULTADOS / "consolidado_registros_y_duplicados.xlsx"

# Referencias de cada estudio en las tablas 15–18 del manuscrito.
MATRICES = {
    "Mecanismos": ("mecanismos.xlsx", {17, 18, 19, 20, 26, 27, 28}),
    "Métricas": ("metricas.xlsx", {18, 26, 28, *range(29, 43)}),
    "Herramientas": ("herramientas.xlsx", set(range(43, 60))),
    "Comunicación": ("comunicacion.xlsx", {21, 22, 23, 24, 25, 46, *range(60, 66)}),
}


def normalizar(titulo):
    texto = unicodedata.normalize("NFKD", titulo.casefold())
    return re.sub(r"[^a-z0-9]", "", texto)


def leer_matrices():
    tablas = []
    for dimension, (nombre, esperadas) in MATRICES.items():
        tabla = pd.read_excel(RESULTADOS / nombre, sheet_name="Extraccion", keep_default_na=False)
        if len(tabla) != len(esperadas) or set(tabla["Referencia"]) != esperadas:
            raise ValueError(f"{nombre}: las referencias difieren del apéndice.")
        if not tabla["Título"].map(normalizar).all():
            raise ValueError(f"{nombre}: hay títulos vacíos.")
        tabla["Dimensión"] = dimension
        tabla["Archivo de origen"] = nombre
        tablas.append(tabla)

    columnas = ["Referencia", "Título", "DOI", "Fuente del DOI", "Dimensión", "Archivo de origen"]
    return pd.concat(tablas, ignore_index=True)[columnas]


def identificar_coincidencias(registros):
    titulos = registros["Título"].map(normalizar)
    doi = registros["DOI"].str.strip().str.lower()
    for clave in (titulos, doi):
        asignaciones = registros[clave.ne("")].groupby(clave)["Referencia"].nunique()
        if asignaciones.gt(1).any():
            raise ValueError("Un mismo título o DOI está asignado a distintas referencias.")

    duplicados = []
    for referencia, grupo in registros.groupby("Referencia"):
        if len(grupo) == 1:
            continue
        if titulos.loc[grupo.index].nunique() != 1 or len(set(doi.loc[grupo.index]) - {""}) > 1:
            raise ValueError(f"Identidad bibliográfica contradictoria en la referencia {referencia}.")
        duplicados.append({
            "Referencia": referencia,
            "Título": grupo["Título"].iloc[0],
            "Variantes del título": " | ".join(grupo["Título"].unique()),
            "Cantidad de apariciones": len(grupo),
            "Dimensiones donde aparece": " | ".join(grupo["Dimensión"]),
            "Archivos donde se repite": " | ".join(grupo["Archivo de origen"]),
        })
    return pd.DataFrame(duplicados)


def escribir_libro(writer, registros, duplicados):
    registros.to_excel(writer, sheet_name="Registros", index=False)
    duplicados.to_excel(writer, sheet_name="Duplicados", index=False)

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


def main():
    registros = leer_matrices()
    duplicados = identificar_coincidencias(registros)
    # Reemplazar el consolidado solo después de cerrar el nuevo libro completo.
    with NamedTemporaryFile(dir=RESULTADOS, suffix=".xlsx", delete=False) as archivo:
        temporal = Path(archivo.name)
    try:
        with pd.ExcelWriter(temporal, engine="openpyxl") as writer:
            escribir_libro(writer, registros, duplicados)
        temporal.replace(SALIDA)
    finally:
        temporal.unlink(missing_ok=True)
    print(f"{SALIDA.name}: {len(registros)} registros, "
          f"{registros['Referencia'].nunique()} estudios y {len(duplicados)} coincidencias.")


if __name__ == "__main__":
    main()
