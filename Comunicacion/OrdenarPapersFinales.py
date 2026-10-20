
import pandas as pd

# 1. Archivo Excel original
archivo_entrada = "matriz_extraccion_comunicacionFinal.xlsx"

# 2. Nombre del nuevo archivo
archivo_salida = "matrizFinal.xlsx"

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
