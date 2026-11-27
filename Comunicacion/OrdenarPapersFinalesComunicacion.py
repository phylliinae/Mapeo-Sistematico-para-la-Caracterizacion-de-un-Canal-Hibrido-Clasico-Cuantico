
from pathlib import Path
import pandas as pd

CARPETA = Path(__file__).resolve().parent
GENERADOS = CARPETA.parent / "generados" / CARPETA.name
GENERADOS.mkdir(parents=True, exist_ok=True)
archivo_entrada = CARPETA / "Matriz_extraccion_comunicacion.xlsx"
archivo_salida = GENERADOS / "Seleccion_comunicacion.xlsx"

# 3. Leer el Excel
df = pd.read_excel(archivo_entrada)

# 4. Filtrar los papers con "Sí" en Enfoques de integración
columna = "Enfoques de integración"

df_filtrado = df[
    df[columna].astype(str).str.strip().str.lower().isin(["sí", "si"])
]

# 5. Crear un nuevo Excel con los resultados
df_filtrado.to_excel(archivo_salida, index=False)

# 6. Mostrar el resultado
print(f"Total de papers encontrados: {len(df_filtrado)}")
print(f"Archivo guardado como: {archivo_salida}")
