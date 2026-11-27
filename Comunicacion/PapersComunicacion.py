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
    "WOS": CARPETA / "RegistrosWOSComunicacion.xls",
    "EBSCO": CARPETA / "RegistrosEBSCOComunicacion.csv",
    "Scopus": CARPETA / "RegistrosScopusComunicacion.csv",
    "IEEE Xplore": CARPETA / "RegistrosIEEExploreComunicacion.csv",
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

    # Eliminar URL de DOI
    doi = re.sub(
        r"^https?://(dx\.)?doi\.org/",
        "",
        doi
    )

    # Eliminar prefijo doi:
    doi = re.sub(
        r"^doi:\s*",
        "",
        doi
    )

    # Eliminar espacios
    doi = re.sub(
        r"\s+",
        "",
        doi
    )

    # Eliminar signos finales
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
# 3. FUNCIONES AUXILIARES PARA COLUMNAS
# ============================================================

def buscar_columna(df, candidatos, nombre_base):
    """
    Busca una columna entre varios nombres posibles.
    La comparación ignora mayúsculas/minúsculas y espacios.
    """

    columnas_normalizadas = {
        str(col).strip().lower(): col
        for col in df.columns
    }

    for candidato in candidatos:

        clave = candidato.strip().lower()

        if clave in columnas_normalizadas:
            return columnas_normalizadas[clave]

    raise ValueError(
        f"No se encontró ninguna de las columnas "
        f"{candidatos} en {nombre_base}.\n\n"
        f"Columnas disponibles:\n"
        f"{list(df.columns)}"
    )


def buscar_columna_opcional(df, candidatos):
    """
    Busca una columna opcional.
    Devuelve None si no existe.
    """

    columnas_normalizadas = {
        str(col).strip().lower(): col
        for col in df.columns
    }

    for candidato in candidatos:

        clave = candidato.strip().lower()

        if clave in columnas_normalizadas:
            return columnas_normalizadas[clave]

    return None


# ============================================================
# 4. CARGAR ARCHIVOS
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
# 5. CONFIGURACIÓN DE COLUMNAS
# ============================================================

COLUMNAS_TITULO = {

    "WOS": [
        "Article Title",
        "Title"
    ],

    "EBSCO": [
        "title",
        "Title"
    ],

    "Scopus": [
        "Title",
        "title"
    ],

    "IEEE Xplore": [
        "Document Title",
        "Title"
    ]
}


COLUMNAS_DOI = {

    "WOS": [
        "DOI",
        "doi"
    ],

    "EBSCO": [
        "DOI",
        "doi"
    ],

    "Scopus": [
        "DOI",
        "doi"
    ],

    "IEEE Xplore": [
        "DOI",
        "doi"
    ]
}


# Columnas opcionales para enriquecer la revisión
COLUMNAS_AUTORES = {

    "WOS": [
        "Author Full Names",
        "Authors",
        "Author"
    ],

    "EBSCO": [
        "authors",
        "Authors"
    ],

    "Scopus": [
        "Authors",
        "Author full names",
        "Author Full Names"
    ],

    "IEEE Xplore": [
        "Authors",
        "Author Full Names"
    ]
}


COLUMNAS_ANIO = {

    "WOS": [
        "Publication Year",
        "Year"
    ],

    "EBSCO": [
        "publicationDate",
        "Publication Date"
    ],

    "Scopus": [
        "Year",
        "Publication Year"
    ],

    "IEEE Xplore": [
        "Publication Year",
        "Year"
    ]
}


# ============================================================
# 6. CREAR REGISTROS INDIVIDUALES
# ============================================================

todos = []

contador_id = 0


for base, df in registros.items():

    print("=" * 80)
    print(f"PROCESANDO {base}")
    print("=" * 80)

    # --------------------------------------------------------
    # Buscar título
    # --------------------------------------------------------

    columna_titulo = buscar_columna(
        df,
        COLUMNAS_TITULO[base],
        base
    )

    print(
        f"  Columna título: {columna_titulo}"
    )

    # --------------------------------------------------------
    # Buscar DOI
    # --------------------------------------------------------

    columna_doi = buscar_columna_opcional(
        df,
        COLUMNAS_DOI[base]
    )

    if columna_doi is None:

        print(
            "  DOI: no disponible"
        )

    else:

        print(
            f"  Columna DOI: {columna_doi}"
        )

    # --------------------------------------------------------
    # Buscar autores
    # --------------------------------------------------------

    columna_autores = buscar_columna_opcional(
        df,
        COLUMNAS_AUTORES[base]
    )

    if columna_autores is not None:

        print(
            f"  Columna autores: {columna_autores}"
        )

    else:

        print(
            "  Autores: no disponible"
        )

    # --------------------------------------------------------
    # Buscar año
    # --------------------------------------------------------

    columna_anio = buscar_columna_opcional(
        df,
        COLUMNAS_ANIO[base]
    )

    if columna_anio is not None:

        print(
            f"  Columna año: {columna_anio}"
        )

    else:

        print(
            "  Año: no disponible"
        )

    print()

    # --------------------------------------------------------
    # Recorrer registros
    # --------------------------------------------------------

    for indice, fila in df.iterrows():

        contador_id += 1

        titulo_original = fila[
            columna_titulo
        ]

        titulo_normalizado = normalizar_titulo(
            titulo_original
        )

        # ----------------------------------------------------
        # DOI
        # ----------------------------------------------------

        if columna_doi is not None:

            doi = normalizar_doi(
                fila[columna_doi]
            )

        else:

            doi = ""

        # ----------------------------------------------------
        # Autores
        # ----------------------------------------------------

        if columna_autores is not None:

            autores = fila[
                columna_autores
            ]

        else:

            autores = ""

        # ----------------------------------------------------
        # Año
        # ----------------------------------------------------

        if columna_anio is not None:

            anio = fila[
                columna_anio
            ]

        else:

            anio = ""

        # ----------------------------------------------------
        # Crear ID único
        # ----------------------------------------------------

        todos.append({

            "ID_registro": contador_id,

            "base": base,

            "indice_original": indice,

            "titulo_original": titulo_original,

            "titulo_normalizado":
                titulo_normalizado,

            "doi": doi,

            "autores": autores,

            "anio": anio

        })


df_todos = pd.DataFrame(
    todos
)


# ============================================================
# 7. ELIMINAR REGISTROS SIN TÍTULO
# ============================================================

registros_sin_titulo = df_todos[
    df_todos[
        "titulo_normalizado"
    ] == ""
].copy()


df_todos = df_todos[
    df_todos[
        "titulo_normalizado"
    ] != ""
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
# 8. UNION-FIND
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

for id_registro in df_todos[
    "ID_registro"
]:

    crear_nodo(
        id_registro
    )


# ============================================================
# 9. AGRUPACIÓN POR DOI
# ============================================================

registros_por_doi = defaultdict(list)


for _, fila in df_todos.iterrows():

    doi = fila["doi"]

    if doi:

        registros_por_doi[
            doi
        ].append(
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
# 10. AGRUPACIÓN POR TÍTULO
# ============================================================

registros_por_titulo = defaultdict(list)


for _, fila in df_todos.iterrows():

    titulo = fila[
        "titulo_normalizado"
    ]

    registros_por_titulo[
        titulo
    ].append(
        fila["ID_registro"]
    )


# ============================================================
# 11. UNIR POR TÍTULO CON CONTROL DE DOI
# ============================================================

casos_titulo_conflictivo = []


for titulo, ids in registros_por_titulo.items():

    if len(ids) <= 1:

        continue

    grupo = df_todos[
        df_todos[
            "ID_registro"
        ].isin(ids)
    ]

    dois = set(

        doi

        for doi in grupo["doi"]

        if doi

    )

    # --------------------------------------------------------
    # Sin conflicto de DOI
    # --------------------------------------------------------

    if len(dois) <= 1:

        primer_id = ids[0]

        for otro_id in ids[1:]:

            unir(
                primer_id,
                otro_id
            )

    # --------------------------------------------------------
    # Conflicto
    # --------------------------------------------------------

    else:

        casos_titulo_conflictivo.append({

            "Título":
                grupo.iloc[0][
                    "titulo_original"
                ],

            "Título normalizado":
                titulo,

            "DOI encontrados":
                " | ".join(
                    sorted(dois)
                ),

            "Autores":
                " | ".join(
                    grupo[
                        "autores"
                    ]
                    .dropna()
                    .astype(str)
                    .unique()
                ),

            "Años":
                " | ".join(
                    sorted(
                        set(
                            grupo[
                                "anio"
                            ]
                            .dropna()
                            .astype(str)
                        )
                    )
                ),

            "Bases":
                ", ".join(
                    sorted(
                        grupo[
                            "base"
                        ].unique()
                    )
                ),

            "Cantidad de registros":
                len(grupo)

        })


# ============================================================
# 12. ASIGNAR RAÍZ DEL GRUPO
# ============================================================

df_todos[
    "raiz_grupo"
] = df_todos[
    "ID_registro"
].apply(
    encontrar
)


# ============================================================
# 13. ID DE GRUPO
# ============================================================

df_todos[
    "ID_grupo"
] = df_todos[
    "raiz_grupo"
].astype("Int64")


# ============================================================
# 14. COMPROBACIÓN DE ID_GRUPO
# ============================================================

print("=" * 80)
print("COMPROBACIÓN DE ID DE GRUPO")
print("=" * 80)
print()

registros_sin_grupo = df_todos[
    df_todos[
        "ID_grupo"
    ].isna()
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
        "ERROR: existen registros "
        "sin ID_grupo."
    )

    print(
        registros_sin_grupo[
            [
                "ID_registro",
                "base",
                "titulo_original",
                "doi",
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
# 15. CREAR TABLA DE COMPARACIÓN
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
        grupo.iloc[0][
            "titulo_original"
        ]
    )

    # --------------------------------------------------------
    # Autores
    # --------------------------------------------------------

    autores_unicos = [

        str(x)

        for x in grupo[
            "autores"
        ].dropna()

        if str(x).strip()
    ]

    autores_mostrar = " | ".join(
        dict.fromkeys(
            autores_unicos
        )
    )

    # --------------------------------------------------------
    # Año
    # --------------------------------------------------------

    anios_unicos = [

        str(x)

        for x in grupo[
            "anio"
        ].dropna()

        if str(x).strip()
    ]

    anio_mostrar = " | ".join(
        sorted(
            set(anios_unicos)
        )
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

        "ID grupo":
            int(id_grupo),

        "Título":
            titulo_principal,

        "Autores":
            autores_mostrar,

        "Año":
            anio_mostrar,

        "DOI":
            doi_mostrar,

        "WOS":
            (
                "Sí"
                if "WOS"
                in bases_encontradas
                else "No"
            ),

        "EBSCO":
            (
                "Sí"
                if "EBSCO"
                in bases_encontradas
                else "No"
            ),

        "Scopus":
            (
                "Sí"
                if "Scopus"
                in bases_encontradas
                else "No"
            ),

        "IEEE Xplore":
            (
                "Sí"
                if "IEEE Xplore"
                in bases_encontradas
                else "No"
            ),

        "Cantidad de bases":
            len(
                bases_encontradas
            ),

        "Bases":
            ", ".join(
                sorted(
                    bases_encontradas
                )
            ),

        "Duplicado":
            (
                "Sí"
                if len(
                    bases_encontradas
                ) > 1
                else "No"
            ),

        "Tipo de coincidencia":
            tipo_coincidencia

    }

    grupos.append(
        fila
    )


comparacion = pd.DataFrame(
    grupos
)


# ============================================================
# 16. CLASIFICACIÓN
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


comparacion[
    "Clasificación"
] = comparacion[
    "Cantidad de bases"
].apply(
    clasificar
)


# ============================================================
# 17. COMPROBACIÓN DE REPRESENTACIÓN
# ============================================================

ids_originales = set(
    df_todos[
        "ID_registro"
    ]
)


ids_representados = set()


for id_grupo in comparacion[
    "ID grupo"
].dropna():

    ids_del_grupo = df_todos[
        df_todos[
            "ID_grupo"
        ] == id_grupo
    ][
        "ID_registro"
    ]

    ids_representados.update(
        ids_del_grupo.tolist()
    )


ids_no_representados = (
    ids_originales
    -
    ids_representados
)


ids_extra = (
    ids_representados
    -
    ids_originales
)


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

print(
    f"Registros representados: "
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
        "REGISTROS NO REPRESENTADOS:"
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
        "en algún grupo."
    )

print()


# ============================================================
# 18. ORDENAR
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


# ============================================================
# 19. MOSTRAR GRUPOS CON MÁS REGISTROS
# ============================================================

print("=" * 80)
print("GRUPOS CON MÁS REGISTROS QUE BASES")
print("=" * 80)
print()


for id_grupo, grupo in df_todos.groupby(
    "ID_grupo"
):

    cantidad_registros = len(
        grupo
    )

    cantidad_bases = grupo[
        "base"
    ].nunique()

    if cantidad_registros > cantidad_bases:

        print(
            f"ID grupo: {id_grupo}"
        )

        print(
            f"Registros: "
            f"{cantidad_registros}"
        )

        print(
            f"Bases distintas: "
            f"{cantidad_bases}"
        )

        print()

        print(
            grupo[
                [
                    "ID_registro",
                    "base",
                    "titulo_original",
                    "doi",
                    "autores",
                    "anio"
                ]
            ].to_string(
                index=False
            )
        )

        print()
        print("-" * 80)
        print()


# ============================================================
# 20. RESUMEN GENERAL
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


resumen[
    "orden"
] = resumen[
    "Clasificación"
].map({

    nombre: i

    for i, nombre

    in enumerate(
        orden_clasificacion
    )

})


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
# 21. RESUMEN POR BASE
# ============================================================

resumen_bases = pd.DataFrame({

    "Base":
        BASES,

    "Registros originales": [

        len(
            registros[base]
        )

        for base in BASES

    ],

    "Registros con título": [

        len(
            df_todos[
                df_todos[
                    "base"
                ] == base
            ]
        )

        for base in BASES

    ],

    "Grupos únicos después de comparación": [

        comparacion[
            base
        ].eq(
            "Sí"
        ).sum()

        for base in BASES

    ]

})


# ============================================================
# 22. MATRIZ DE SOLAPAMIENTO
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
# 23. COMBINACIONES EXACTAS DE BASES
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
# 24. CASOS CON DOI DIFERENTES Y MISMO TÍTULO
# ============================================================

casos_conflictivos = pd.DataFrame(
    casos_titulo_conflictivo
)


# ============================================================
# 25. REGISTROS SIN TÍTULO
# ============================================================

if len(
    registros_sin_titulo
) > 0:

    sin_titulo = (
        registros_sin_titulo.copy()
    )

else:

    sin_titulo = pd.DataFrame(
        columns=df_todos.columns
    )


# ============================================================
# 26. COMPROBACIÓN FINAL
# ============================================================

print("=" * 80)
print("COMPROBACIÓN FINAL DE CONSISTENCIA")
print("=" * 80)
print()


total_original = sum(
    len(df)
    for df in registros.values()
)


total_utilizable = len(
    df_todos
)


total_grupos = (
    comparacion[
        "ID grupo"
    ].nunique()
)


total_registros_representados = (
    len(
        ids_representados
    )
)


total_apariciones_base = (
    comparacion[
        "Cantidad de bases"
    ].sum()
)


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
    ==
    total_registros_representados
):

    print(
        "OK: todos los registros utilizables "
        "están correctamente representados."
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
    "a los registros presentes en más de "
    "una base de datos."
)


# ============================================================
# 27. MOSTRAR RESUMEN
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
# 28. MOSTRAR COMBINACIONES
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
# 29. MOSTRAR CASOS CONFLICTIVOS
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
            f"  Autores: "
            f"{fila['Autores']}"
        )

        print(
            f"  Años: "
            f"{fila['Años']}"
        )

        print(
            f"  Bases: "
            f"{fila['Bases']}"
        )

        print()


# ============================================================
# 30. EXPORTAR A EXCEL
# ============================================================

SALIDA = GENERADOS / "Comparacion_registros_corregida_Comunicacion.xlsx"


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

        # ----------------------------------------------------
        # Comparación principal
        # ----------------------------------------------------

        comparacion.to_excel(

            writer,

            sheet_name="Comparacion",

            index=False

        )

        # ----------------------------------------------------
        # Resumen
        # ----------------------------------------------------

        resumen.to_excel(

            writer,

            sheet_name="Resumen",

            index=False

        )

        # ----------------------------------------------------
        # Resumen por base
        # ----------------------------------------------------

        resumen_bases.to_excel(

            writer,

            sheet_name="Resumen por base",

            index=False

        )

        # ----------------------------------------------------
        # Matriz de solapamiento
        # ----------------------------------------------------

        matriz.to_excel(

            writer,

            sheet_name="Matriz solapamiento"

        )

        # ----------------------------------------------------
        # Combinaciones
        # ----------------------------------------------------

        combinaciones.to_excel(

            writer,

            sheet_name="Combinaciones",

            index=False

        )

        # ----------------------------------------------------
        # Registros normalizados
        # ----------------------------------------------------

        df_todos.to_excel(

            writer,

            sheet_name="Registros normalizados",

            index=False

        )

        # ----------------------------------------------------
        # Revisión manual
        # ----------------------------------------------------

        casos_conflictivos.to_excel(

            writer,

            sheet_name="Revisión manual",

            index=False

        )

        # ----------------------------------------------------
        # Sin título
        # ----------------------------------------------------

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
# 31. FINAL
# ============================================================

print()
print("=" * 80)
print("PROCESO FINALIZADO")
print("=" * 80)