
from pathlib import Path
import pandas as pd

# ============================================================
# CONFIGURACIÓN
# ============================================================

CARPETA = Path(__file__).resolve().parent
GENERADOS = CARPETA.parent / "generados" / CARPETA.name
GENERADOS.mkdir(parents=True, exist_ok=True)

ARCHIVO_ENTRADA = CARPETA / "Matriz_extraccion_herramientas.xlsx"
ARCHIVO_SALIDA = GENERADOS / "Seleccion_herramientas.xlsx"

COLUMNA_FILTRO = "Herramienta/Librería identificada"


# ============================================================
# LEER ARCHIVO
# ============================================================

df = pd.read_excel(ARCHIVO_ENTRADA)

# Verificar que exista la columna requerida
if COLUMNA_FILTRO not in df.columns:
    raise ValueError(
        f"No se encontró la columna '{COLUMNA_FILTRO}'.\n"
        f"Columnas disponibles: {df.columns.tolist()}"
    )


# ============================================================
# FILTRAR ARTÍCULOS CON "SÍ"
# ============================================================

valores_validos = ["sí", "si"]

df_filtrado = df[
    df[COLUMNA_FILTRO]
    .astype("string")
    .str.strip()
    .str.lower()
    .isin(valores_validos)
].copy()


# ============================================================
# EXPORTAR RESULTADOS
# ============================================================

df_filtrado.to_excel(ARCHIVO_SALIDA, index=False)


# ============================================================
# RESUMEN
# ============================================================

print(f"Total de artículos encontrados: {len(df_filtrado)}")
print(f"Archivo guardado en: {ARCHIVO_SALIDA}")
