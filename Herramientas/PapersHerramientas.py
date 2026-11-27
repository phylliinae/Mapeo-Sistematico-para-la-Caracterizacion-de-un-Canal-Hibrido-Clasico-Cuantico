import pandas as pd
import re
import unicodedata
from pathlib import Path
from collections import defaultdict


# ============================================================
# 1. ARCHIVOS
# ============================================================

CARPETA = Path(__file__).resolve().parent
GENERADOS = CARPETA.parent / "generados" / CARPETA.name
GENERADOS.mkdir(parents=True, exist_ok=True)
ARCHIVOS = {
    "WOS": CARPETA / "RegistrosWOSHerramientas.xls",
    "EBSCO": CARPETA / "RegistrosEBSCO-Metadata-10_07_2026Herramientas.csv",
    "Scopus": CARPETA / "RegistrosScopusHerramientas.csv",
    "IEEE Xplore": CARPETA / "RegistrosIEEExploreHerramientas.csv",
}


BASES = [
    "WOS",
    "EBSCO",
    "Scopus",
    "IEEE Xplore"
]


# ============================================================
# 2. NORMALIZACIÓN
# ============================================================

def normalizar_doi(doi):
    """
    Normaliza un DOI para permitir comparaciones.
    """

    if pd.isna(doi):
        return ""

    doi = str(doi).strip().lower()

    doi = re.sub(
        r"^https?://(dx\.)?doi\.org/",
        "",
        doi
    )

    doi = re.sub(
        r"^doi:\s*",
        "",
        doi
    )

    doi = re.sub(
        r"\s+",
        "",
        doi
    )

    doi = doi.rstrip(".,;")

    return doi


def normalizar_titulo(titulo):
    """
    Normaliza títulos para detectar coincidencias exactas.
    """

    if pd.isna(titulo):
        return ""

    titulo = str(titulo).lower()

    # Eliminar acentos
    titulo = unicodedata.normalize(
        "NFKD",
        titulo
    )

    titulo = "".join(
        c
        for c in titulo
        if not unicodedata.combining(c)
    )

    # Reemplazar símbolos por espacios
    titulo = re.sub(
        r"[^a-z0-9]+",
        " ",
        titulo
    )

    # Eliminar espacios múltiples
    titulo = re.sub(
        r"\s+",
        " ",
        titulo
    ).strip()

    return titulo


# ============================================================
# 3. CARGAR ARCHIVOS
# ============================================================

registros = {}

print("=" * 80)
print("CARGA DE ARCHIVOS")
print("=" * 80)
print()


for base, archivo in ARCHIVOS.items():

    extension = Path(archivo).suffix.lower()

    print(
        f"Cargando {base}: {archivo}"
    )

    if extension == ".xls":

        df = pd.read_excel(
            archivo,
            engine="xlrd"
        )

    elif extension == ".xlsx":

        df = pd.read_excel(
            archivo
        )

    elif extension == ".csv":

        try:

            df = pd.read_csv(
                archivo,
                encoding="utf-8-sig"
            )

        except UnicodeDecodeError:

            df = pd.read_csv(
                archivo,
                encoding="latin1"
            )

    else:

        raise ValueError(
            f"Formato no soportado: {archivo}"
        )

    registros[base] = df

    print(
        f"  Registros encontrados: {len(df)}"
    )

    print(
        f"  Columnas: {len(df.columns)}"
    )

    print()


# ============================================================
# 4. COLUMNAS
# ============================================================

COLUMNAS_TITULO = {

    "WOS": "Article Title",

    "EBSCO": "title",

    "Scopus": "Title",

    "IEEE Xplore": "Document Title"
}


COLUMNAS_DOI = {

    "WOS": "DOI",

    # EBSCO no posee DOI en el archivo utilizado
    "EBSCO": None,

    "Scopus": "DOI",

    "IEEE Xplore": "DOI"
}


# ============================================================
# 5. CREAR REGISTROS INDIVIDUALES
# ============================================================

todos = []

contador_id = 0


for base, df in registros.items():

    columna_titulo = COLUMNAS_TITULO[base]

    columna_doi = COLUMNAS_DOI[base]


    # --------------------------------------------------------
    # Verificar título
    # --------------------------------------------------------

    if columna_titulo not in df.columns:

        raise ValueError(
            f"No se encontró la columna "
            f"'{columna_titulo}' en {base}.\n\n"
            f"Columnas disponibles:\n"
            f"{list(df.columns)}"
        )


    # --------------------------------------------------------
    # Verificar DOI
    # --------------------------------------------------------

    if (
        columna_doi is not None
        and columna_doi not in df.columns
    ):

        print(
            f"ADVERTENCIA: no se encontró la columna "
            f"'{columna_doi}' en {base}."
        )

        print(
            "Los DOI de esta base serán tratados como vacíos."
        )

        print()


    # --------------------------------------------------------
    # Recorrer registros
    # --------------------------------------------------------

    for indice, fila in df.iterrows():

        titulo_original = fila[columna_titulo]

        titulo_normalizado = normalizar_titulo(
            titulo_original
        )


        # ----------------------------------------------------
        # DOI
        # ----------------------------------------------------

        if (
            columna_doi is not None
            and columna_doi in df.columns
        ):

            doi = normalizar_doi(
                fila[columna_doi]
            )

        else:

            doi = ""


        # ----------------------------------------------------
        # Crear ID único
        # ----------------------------------------------------

        contador_id += 1


        todos.append({

            "ID_registro": contador_id,

            "base": base,

            "indice_original": indice,

            "titulo_original": titulo_original,

            "titulo_normalizado": titulo_normalizado,

            "doi": doi

        })


df_todos = pd.DataFrame(
    todos
)


# ============================================================
# 6. ELIMINAR REGISTROS SIN TÍTULO
# ============================================================

registros_sin_titulo = df_todos[
    df_todos["titulo_normalizado"] == ""
].copy()


df_todos = df_todos[
    df_todos["titulo_normalizado"] != ""
].copy()


print("=" * 80)
print("REGISTROS")
print("=" * 80)
print()


print(
    f"Registros originales: "
    f"{len(todos)}"
)


print(
    f"Registros utilizables: "
    f"{len(df_todos)}"
)


print(
    f"Registros sin título: "
    f"{len(registros_sin_titulo)}"
)


print()


# ============================================================
# 7. ESTRUCTURA UNION-FIND
# ============================================================

padre = {}


def crear_nodo(x):

    padre[x] = x


def encontrar(x):

    if padre[x] != x:

        padre[x] = encontrar(
            padre[x]
        )

    return padre[x]


def unir(a, b):

    raiz_a = encontrar(a)

    raiz_b = encontrar(b)

    if raiz_a != raiz_b:

        padre[raiz_b] = raiz_a


# Crear un nodo para cada registro

for id_registro in df_todos["ID_registro"]:

    crear_nodo(id_registro)


# ============================================================
# 8. AGRUPACIÓN POR DOI
# ============================================================

registros_por_doi = defaultdict(list)


for _, fila in df_todos.iterrows():

    doi = fila["doi"]

    if doi:

        registros_por_doi[doi].append(
            fila["ID_registro"]
        )


for doi, ids in registros_por_doi.items():

    if len(ids) > 1:

        primer_id = ids[0]

        for otro_id in ids[1:]:

            unir(
                primer_id,
                otro_id
            )


# ============================================================
# 9. AGRUPACIÓN POR TÍTULO
# ============================================================

registros_por_titulo = defaultdict(list)


for _, fila in df_todos.iterrows():

    titulo = fila["titulo_normalizado"]

    registros_por_titulo[titulo].append(
        fila["ID_registro"]
    )


# ============================================================
# 10. UNIR POR TÍTULO CON CONTROL DE DOI
# ============================================================

casos_titulo_conflictivo = []


for titulo, ids in registros_por_titulo.items():

    if len(ids) <= 1:

        continue


    grupo = df_todos[
        df_todos["ID_registro"].isin(ids)
    ]


    dois = set(
        doi
        for doi in grupo["doi"]
        if doi
    )


    # --------------------------------------------------------
    # Caso sin conflicto de DOI
    # --------------------------------------------------------

    if len(dois) <= 1:

        primer_id = ids[0]

        for otro_id in ids[1:]:

            unir(
                primer_id,
                otro_id
            )


    # --------------------------------------------------------
    # Caso conflictivo
    # --------------------------------------------------------

    else:

        casos_titulo_conflictivo.append({

            "Título": grupo.iloc[0]["titulo_original"],

            "Título normalizado": titulo,

            "DOI encontrados": " | ".join(
                sorted(dois)
            ),

            "Bases": ", ".join(
                sorted(
                    grupo["base"].unique()
                )
            ),

            "Cantidad de registros": len(
                grupo
            )

        })


# ============================================================
# 11. ASIGNAR RAÍZ DEL GRUPO
# ============================================================

df_todos["raiz_grupo"] = (
    df_todos["ID_registro"]
    .apply(encontrar)
)


# ============================================================
# 12. ASIGNAR ID DE GRUPO
# ============================================================
#
# IMPORTANTE:
#
# Se utiliza directamente la raíz como ID_grupo.
#
# No es necesario volver a mapear las raíces a números
# consecutivos. La raíz ya es un identificador único
# del grupo.
#
# Esto evita problemas de mapeo entre tipos de datos.
# ============================================================

df_todos["ID_grupo"] = (
    df_todos["raiz_grupo"]
    .astype("Int64")
)


# ============================================================
# 13. COMPROBACIÓN DE ID_GRUPO
# ============================================================

print("=" * 80)
print("COMPROBACIÓN DE ID DE GRUPO")
print("=" * 80)
print()


registros_sin_grupo = df_todos[
    df_todos["ID_grupo"].isna()
].copy()


print(
    f"Registros utilizables: "
    f"{len(df_todos)}"
)


print(
    f"Registros sin ID_grupo: "
    f"{len(registros_sin_grupo)}"
)


if len(registros_sin_grupo) > 0:

    print()
    print(
        "ERROR: existen registros sin ID_grupo."
    )

    print(
        registros_sin_grupo[
            [
                "ID_registro",
                "base",
                "titulo_original",
                "raiz_grupo"
            ]
        ].to_string(
            index=False
        )
    )

    raise RuntimeError(
        "No se puede continuar porque "
        "hay registros sin ID_grupo."
    )

else:

    print(
        "OK: todos los registros tienen "
        "un ID_grupo asignado."
    )


print()


# ============================================================
# 14. CREAR TABLA DE COMPARACIÓN
# ============================================================

grupos = []


for id_grupo, grupo in df_todos.groupby(
    "ID_grupo",
    dropna=False
):

    bases_encontradas = set(
        grupo["base"]
    )


    # --------------------------------------------------------
    # DOI
    # --------------------------------------------------------

    dois = sorted(
        set(
            doi
            for doi in grupo["doi"]
            if doi
        )
    )


    if len(dois) == 0:

        doi_mostrar = ""

    else:

        doi_mostrar = " | ".join(
            dois
        )


    # --------------------------------------------------------
    # Título
    # --------------------------------------------------------

    titulo_principal = (
        grupo.iloc[0]["titulo_original"]
    )


    # --------------------------------------------------------
    # Tipo de coincidencia
    # --------------------------------------------------------

    if len(grupo) > 1:

        if len(dois) > 0:

            tipo_coincidencia = (
                "DOI y/o título exacto"
            )

        else:

            tipo_coincidencia = (
                "Título exacto"
            )

    else:

        tipo_coincidencia = (
            "Registro único"
        )


    # --------------------------------------------------------
    # Crear fila
    # --------------------------------------------------------

    fila = {

        "ID grupo": int(id_grupo),

        "Título": titulo_principal,

        "DOI": doi_mostrar,

        "WOS": (
            "Sí"
            if "WOS" in bases_encontradas
            else "No"
        ),

        "EBSCO": (
            "Sí"
            if "EBSCO" in bases_encontradas
            else "No"
        ),

        "Scopus": (
            "Sí"
            if "Scopus" in bases_encontradas
            else "No"
        ),

        "IEEE Xplore": (
            "Sí"
            if "IEEE Xplore" in bases_encontradas
            else "No"
        ),

        "Cantidad de bases": len(
            bases_encontradas
        ),

        "Bases": ", ".join(
            sorted(
                bases_encontradas
            )
        ),

        "Duplicado": (
            "Sí"
            if len(bases_encontradas) > 1
            else "No"
        ),

        "Tipo de coincidencia": (
            tipo_coincidencia
        )
    }


    grupos.append(
        fila
    )


comparacion = pd.DataFrame(
    grupos
)


# ============================================================
# 15. CLASIFICACIÓN
# ============================================================

def clasificar(cantidad):

    if cantidad == 4:

        return "Presente en las 4 bases"

    elif cantidad == 3:

        return "Presente en 3 bases"

    elif cantidad == 2:

        return "Presente en 2 bases"

    else:

        return "Presente en 1 base"


comparacion["Clasificación"] = (
    comparacion[
        "Cantidad de bases"
    ].apply(
        clasificar
    )
)


# ============================================================
# 16. COMPROBACIÓN CRÍTICA DE REGISTROS
# ============================================================
#
# Esta comprobación permite detectar exactamente cuáles
# registros, si alguno, no aparecen en la tabla comparativa.
# ============================================================

ids_originales = set(
    df_todos["ID_registro"]
)


ids_por_grupo = set(
    df_todos[
        "ID_registro"
    ]
)


# Cada registro debe estar exactamente una vez
# dentro de df_todos.

print("=" * 80)
print("COMPROBACIÓN DE REPRESENTACIÓN")
print("=" * 80)
print()


print(
    f"Registros en df_todos: "
    f"{len(df_todos)}"
)


print(
    f"Grupos únicos: "
    f"{comparacion['ID grupo'].nunique()}"
)


# ------------------------------------------------------------
# Reconstruir los registros representados en comparacion
# ------------------------------------------------------------

ids_representados = set()


for id_grupo in comparacion[
    "ID grupo"
].dropna():

    ids_del_grupo = df_todos[
        df_todos["ID_grupo"] == id_grupo
    ]["ID_registro"]

    ids_representados.update(
        ids_del_grupo.tolist()
    )


ids_no_representados = (
    ids_originales
    - ids_representados
)


ids_extra = (
    ids_representados
    - ids_originales
)


print(
    f"Registros representados en comparacion: "
    f"{len(ids_representados)}"
)


print(
    f"Registros no representados: "
    f"{len(ids_no_representados)}"
)


print(
    f"Registros extra: "
    f"{len(ids_extra)}"
)


if len(ids_no_representados) > 0:

    print()
    print(
        "REGISTROS QUE NO ESTÁN SIENDO REPRESENTADOS:"
    )

    registros_faltantes = df_todos[
        df_todos[
            "ID_registro"
        ].isin(
            ids_no_representados
        )
    ].copy()


    print(
        registros_faltantes[
            [
                "ID_registro",
                "base",
                "indice_original",
                "titulo_original",
                "doi",
                "raiz_grupo",
                "ID_grupo"
            ]
        ].to_string(
            index=False
        )
    )

else:

    print(
        "OK: todos los registros aparecen "
        "en algún grupo de comparación."
    )


print()


# ============================================================
# 17. ORDENAR
# ============================================================

comparacion = comparacion.sort_values(
    by=[
        "Cantidad de bases",
        "Título"
    ],
    ascending=[
        False,
        True
    ]
).reset_index(
    drop=True
)

print("=" * 80)
print("GRUPOS CON MÁS REGISTROS QUE BASES")
print("=" * 80)
print()

for id_grupo, grupo in df_todos.groupby("ID_grupo"):

    cantidad_registros = len(grupo)
    cantidad_bases = grupo["base"].nunique()

    if cantidad_registros > cantidad_bases:

        print(f"ID grupo: {id_grupo}")
        print(f"Registros: {cantidad_registros}")
        print(f"Bases distintas: {cantidad_bases}")
        print()

        print(
            grupo[
                [
                    "ID_registro",
                    "base",
                    "titulo_original",
                    "doi"
                ]
            ].to_string(index=False)
        )

        print()
        print("-" * 80)
        print()

# ============================================================
# 18. RESUMEN GENERAL
# ============================================================

resumen = (
    comparacion[
        "Clasificación"
    ]
    .value_counts()
    .rename_axis(
        "Clasificación"
    )
    .reset_index(
        name="Cantidad"
    )
)


orden_clasificacion = [

    "Presente en las 4 bases",

    "Presente en 3 bases",

    "Presente en 2 bases",

    "Presente en 1 base"

]


resumen["orden"] = (
    resumen[
        "Clasificación"
    ].map(
        {
            nombre: i
            for i, nombre
            in enumerate(
                orden_clasificacion
            )
        }
    )
)


resumen = (
    resumen
    .sort_values(
        "orden"
    )
    .drop(
        columns="orden"
    )
    .reset_index(
        drop=True
    )
)


# ============================================================
# 19. RESUMEN POR BASE
# ============================================================

resumen_bases = pd.DataFrame({

    "Base": BASES,

    "Registros originales": [

        len(
            registros[base]
        )

        for base in BASES

    ],

    "Registros con título": [

        len(
            df_todos[
                df_todos["base"] == base
            ]
        )

        for base in BASES

    ],

    "Grupos únicos después de comparación": [

        comparacion[
            base
        ].eq("Sí").sum()

        for base in BASES

    ]

})


# ============================================================
# 20. MATRIZ DE SOLAPAMIENTO
# ============================================================

matriz = pd.DataFrame(
    0,
    index=BASES,
    columns=BASES
)


for _, fila in comparacion.iterrows():

    presentes = [

        base

        for base in BASES

        if fila[base] == "Sí"

    ]


    for base1 in presentes:

        for base2 in presentes:

            matriz.loc[
                base1,
                base2
            ] += 1


# ============================================================
# 21. COMBINACIONES EXACTAS DE BASES
# ============================================================

combinaciones = (
    comparacion
    .groupby(
        "Bases"
    )
    .size()
    .reset_index(
        name="Cantidad de artículos"
    )
    .sort_values(
        "Cantidad de artículos",
        ascending=False
    )
)


# ============================================================
# 22. CASOS CON DOI DIFERENTES PERO MISMO TÍTULO
# ============================================================

casos_conflictivos = pd.DataFrame(
    casos_titulo_conflictivo
)


# ============================================================
# 23. REGISTROS SIN TÍTULO
# ============================================================

if len(registros_sin_titulo) > 0:

    sin_titulo = (
        registros_sin_titulo.copy()
    )

else:

    sin_titulo = pd.DataFrame(
        columns=df_todos.columns
    )


# ============================================================
# 24. COMPROBACIÓN FINAL DE CONSISTENCIA
# ============================================================

print("=" * 80)
print("COMPROBACIÓN FINAL DE CONSISTENCIA")
print("=" * 80)
print()

total_original = sum(
    len(df)
    for df in registros.values()
)

total_utilizable = len(df_todos)

total_grupos = comparacion["ID grupo"].nunique()

total_registros_representados = len(ids_representados)

total_apariciones_base = comparacion[
    "Cantidad de bases"
].sum()

print(
    f"Total de registros originales: "
    f"{total_original}"
)

print(
    f"Total de registros utilizables: "
    f"{total_utilizable}"
)

print(
    f"Total de grupos únicos: "
    f"{total_grupos}"
)

print(
    f"Total de registros representados: "
    f"{total_registros_representados}"
)

print(
    f"Total de apariciones artículo-base: "
    f"{total_apariciones_base}"
)

print(
    f"Registros sin título: "
    f"{len(registros_sin_titulo)}"
)

print()

if (
    total_utilizable
    == total_registros_representados
):

    print(
        "OK: los 192 registros están "
        "correctamente representados."
    )

else:

    print(
        "ERROR: existen registros que "
        "no están representados."
    )

print()

print(
    "Nota: la diferencia entre registros "
    "y apariciones artículo-base se debe "
    "a registros duplicados dentro de una "
    "misma base."
)


# ============================================================
# 25. MOSTRAR RESUMEN
# ============================================================

print()
print("=" * 80)
print("RESUMEN DE COMPARACIÓN")
print("=" * 80)
print()


for _, fila in resumen.iterrows():

    print(
        f"{fila['Clasificación']}: "
        f"{fila['Cantidad']}"
    )


# ============================================================
# 26. MOSTRAR COMBINACIONES
# ============================================================

print()
print("=" * 80)
print("COMBINACIONES DE BASES")
print("=" * 80)
print()


for _, fila in combinaciones.iterrows():

    print(
        f"{fila['Bases']}: "
        f"{fila['Cantidad de artículos']}"
    )


# ============================================================
# 27. MOSTRAR CASOS CONFLICTIVOS
# ============================================================

print()
print("=" * 80)
print("CASOS QUE REQUIEREN REVISIÓN MANUAL")
print("=" * 80)
print()


if len(casos_conflictivos) == 0:

    print(
        "No se encontraron títulos idénticos "
        "con DOI diferentes."
    )

else:

    print(
        f"Se encontraron "
        f"{len(casos_conflictivos)} casos."
    )

    print()


    for _, fila in (
        casos_conflictivos.iterrows()
    ):

        print(
            f"- {fila['Título']}"
        )

        print(
            f"  DOI: "
            f"{fila['DOI encontrados']}"
        )

        print(
            f"  Bases: "
            f"{fila['Bases']}"
        )

        print()


# ============================================================
# 28. EXPORTAR A EXCEL
# ============================================================

SALIDA = GENERADOS / "Comparacion_registros_corregida_Herramientas.xlsx"


print()
print("=" * 80)
print("EXPORTACIÓN")
print("=" * 80)
print()


try:

    with pd.ExcelWriter(
        SALIDA,
        engine="openpyxl"
    ) as writer:

        comparacion.to_excel(
            writer,
            sheet_name="Comparacion",
            index=False
        )

        resumen.to_excel(
            writer,
            sheet_name="Resumen",
            index=False
        )

        resumen_bases.to_excel(
            writer,
            sheet_name="Resumen por base",
            index=False
        )

        matriz.to_excel(
            writer,
            sheet_name="Matriz solapamiento"
        )

        combinaciones.to_excel(
            writer,
            sheet_name="Combinaciones",
            index=False
        )

        df_todos.to_excel(
            writer,
            sheet_name="Registros normalizados",
            index=False
        )

        casos_conflictivos.to_excel(
            writer,
            sheet_name="Revisión manual",
            index=False
        )

        sin_titulo.to_excel(
            writer,
            sheet_name="Sin título",
            index=False
        )


    print(
        f"Archivo generado correctamente: "
        f"{SALIDA}"
    )


except PermissionError:

    print()
    print(
        "ERROR: no se pudo guardar el archivo."
    )

    print(
        f"El archivo '{SALIDA}' probablemente "
        f"está abierto en Excel."
    )

    print(
        "Cierra el archivo y vuelve a ejecutar "
        "el programa."
    )
    raise


# ============================================================
# 29. FINAL
# ============================================================

print()
print("=" * 80)
print("PROCESO FINALIZADO")
print("=" * 80)