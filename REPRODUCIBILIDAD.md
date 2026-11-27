# Reproducibilidad del mapeo sistemático

El punto de partida para reproducir el recuento publicado son las cuatro matrices de [resultados](resultados/). Las carpetas por dimensión conservan la evidencia de búsqueda, selección y revisión que precedió a esas matrices. La numeración de referencias corresponde a la bibliografía del manuscrito definitivo.

## Entorno y ejecución

Se comprobaron los once scripts con Python 3.14.5 y las versiones indicadas en [requirements.txt](requirements.txt). `pandas` procesa los registros tabulares, `openpyxl` lee y escribe XLSX y `xlrd` lee las exportaciones XLS de Web of Science. Desde la raíz, con un entorno virtual activo:

```shell
python -m pip install -r requirements.txt
python Mecanismos/PapersMecanismos.py
python Mecanismos/Generar_matrizMecanismos.py
python Mecanismos/PapersDefinidosMecanismos.py
python Unificacion/PapersTotales.py
```

Cada script resuelve sus rutas respecto de su propio archivo. Los scripts temáticos escriben en `generados/<dimensión>/`, directorio que se crea al ejecutarlos. Una nueva ejecución reemplaza únicamente la salida derivada del mismo nombre. Los generadores y filtros leen los libros conservados en la carpeta temática, por lo que pueden reproducirse de forma independiente. El consolidador escribe en `resultados/`.

## 1. Búsqueda y registros de origen

Las cadenas documentan la estrategia aplicada en Scopus, IEEE Xplore, Web of Science y EBSCO. Los archivos que comienzan por `Registros` identifican la fuente en su nombre. Scopus e IEEE Xplore se conservan en CSV y Web of Science en XLS. EBSCO se conserva en CSV en tres dimensiones. En métricas, el libro XLSX de EBSCO contiene una caracterización de las publicaciones. Herramientas conserva además un análisis inicial de Scopus.

[Cadenas de mecanismos](Mecanismos/Cadena%20de%20Mecanismos.docx) · [Cadenas de métricas](Metricas/Cadenas%20Metricas.docx) · [Cadenas de herramientas](Herramientas/Cadenas%20Herramientas.docx) · [Cadenas de comunicación](Comunicacion/Cadenas%20Comunicacion.docx)

## 2. Procesamiento automatizado por dimensión

En la tabla, los nombres de salida son relativos a `generados/<dimensión>/`. Para ejecutar una etapa, use `python` seguido de la ruta del script enlazado.

| Script | Entrada conservada | Salida y función |
|---|---|---|
| [PapersMecanismos.py](Mecanismos/PapersMecanismos.py) | Cuatro archivos de registros de mecanismos | `Comparacion_registros_mecanismos.xlsx`. Normaliza títulos y DOI, agrupa coincidencias y conserva las fuentes. |
| [PapersHerramientas.py](Herramientas/PapersHerramientas.py) | Cuatro archivos de registros de herramientas | `Comparacion_registros_corregida_Herramientas.xlsx`. Compara registros y resume el solapamiento entre fuentes. |
| [PapersComunicacion.py](Comunicacion/PapersComunicacion.py) | Cuatro archivos de registros de comunicación | `Comparacion_registros_corregida_Comunicacion.xlsx`. Agrupa publicaciones y genera hojas de comparación y revisión. |
| [Generar_matrizMecanismos.py](Mecanismos/Generar_matrizMecanismos.py) | [Comparación de mecanismos](Mecanismos/Comparacion_registros_mecanismos.xlsx), hoja `Comparacion` | `Plantilla_mecanismos.xlsx`, con campos para el análisis manual. |
| [Generar_matrizMetricas.py](Metricas/Generar_matrizMetricas.py) | [Análisis de métricas](Metricas/AnalisisRegistrosMetricas.xlsx), primera hoja | `Plantilla_metricas.xlsx`. Selecciona filas con «Sí» en `Evalúa el mecanismo` y prepara los campos de extracción. La decisión de inclusión se documenta en `¿Incluido?`. |
| [Generar_matriz_herramientas.py](Herramientas/Generar_matriz_herramientas.py) | [Comparación de herramientas](Herramientas/Comparacion_registros_corregida_Herramientas.xlsx), hoja `Comparacion` | `Plantilla_herramientas.xlsx`, con campos para describir uso, capacidades e integración. |
| [Generar_matrizComunicacion.py](Comunicacion/Generar_matrizComunicacion.py) | [Comparación de comunicación](Comunicacion/Comparacion_registros_corregida_Comunicacion.xlsx), hoja `Comparacion` | `Plantilla_comunicacion.xlsx`, con campos sobre integración y evaluación. |
| [PapersDefinidosMecanismos.py](Mecanismos/PapersDefinidosMecanismos.py) | [Matriz de trabajo de mecanismos](Mecanismos/Matriz_extraccion_mecanismos.xlsx) | `Seleccion_mecanismos.xlsx`. Filtra las marcas «Sí» en `Mecanismo de coordinación identificado`. |
| [OrdenarPapersFinalesHerramientas.py](Herramientas/OrdenarPapersFinalesHerramientas.py) | [Matriz de trabajo de herramientas](Herramientas/Matriz_extraccion_herramientas.xlsx) | `Seleccion_herramientas.xlsx`. Filtra las marcas «Sí» en `Herramienta/Librería identificada`. |
| [OrdenarPapersFinalesComunicacion.py](Comunicacion/OrdenarPapersFinalesComunicacion.py) | [Matriz de trabajo de comunicación](Comunicacion/Matriz_extraccion_comunicacion.xlsx) | `Seleccion_comunicacion.xlsx`. Filtra las marcas «Sí» en `Enfoques de integración`. |

## 3. Revisión manual y preparación de las matrices definitivas

La revisión de los textos, la aplicación de los criterios de elegibilidad y las respuestas a las preguntas de investigación corresponden al trabajo de revisión manual. Los comparadores conservan la procedencia bibliográfica y los filtros recuperan las marcas de sus respectivas entradas. La selección de publicación se verificó estudio por estudio contra los apéndices A–D.

| Tabla | Libro de procedencia | Referencias en la matriz definitiva |
|---|---|---|
| 15 · Mecanismos | [Selección de mecanismos](Mecanismos/Definiciones_papers_mecanismos.xlsx) | 17–20, 26–28 |
| 16 · Métricas | [Extracción de métricas](Metricas/Matriz_extraccion_metricas.xlsx) | 18, 26, 28–42 |
| 17 · Herramientas | [Herramientas identificadas](Herramientas/matriz_herramientas_identificadas.xlsx) | 43–59 |
| 18 · Comunicación | [Definiciones de comunicación](Comunicacion/Definiciones_papers_comunicacion.xlsx), [comparación bibliográfica](Comunicacion/Comparacion_registros_corregida_Comunicacion.xlsx) y tabla 18 | 21–25, 46, 60–65 |

Las matrices definitivas conservan los campos de análisis de su dimensión e incorporan `Referencia`, `Título`, `DOI` y `Fuente del DOI`. Para comunicación se conservaron los once estudios del libro de definiciones que figuran en la tabla 18. Se incorporó el grupo 58, *Secure and Scalable File Encryption for Cloud Systems via Distributed Integration of Quantum and Classical Cryptography* ([25], DOI `10.3390/app15147782`), con los datos bibliográficos del libro de comparación y una síntesis de RQ10–RQ12 a partir de la página 40. El grupo 65, *A Secure Scheme Based on a Hybrid of Classical-Quantum Communications Protocols for Managing Classical Blockchains* (DOI `10.3390/e25050811`), se conserva en los antecedentes de trabajo. La [selección parcial de comunicación](Comunicacion/MatrizFinalComunicacion.xlsx) y el [consolidado histórico](consolidado_registros_y_duplicados.xlsx) documentan etapas anteriores.

**Identidad bibliográfica.** La referencia del manuscrito identifica el estudio y el DOI identifica la versión del registro. Los DOI se contrastaron por título en las exportaciones y se conservó el de la versión seleccionada cuando existían varias. Por ejemplo, [18] cita *DAGs for the Masses* (arXiv:2506.13998) y las matrices incluyen *Brief Announcement: DAGs for the Masses* (DOI `10.4230/LIPIcs.DISC.2025.45`). En [40] el manuscrito cita la versión de revista y el DOI de la exportación identifica la de congreso. En [59] se recuperó el DOI directamente de la bibliografía. Los campos DOI de [41] y [53] quedaron vacíos por falta de un DOI acreditado en las fuentes consultadas. El manuscrito remite a arXiv:2405.04606 y arXiv:2512.01807, respectivamente.

## 4. Consolidación y comprobación del corpus

[El consolidador](Unificacion/PapersTotales.py) lee la hoja `Extraccion` de cada matriz de [resultados](resultados/). Comprueba las referencias esperadas por dimensión, la presencia de títulos y la coherencia de títulos normalizados y DOI entre apariciones de un estudio. Agrupa por referencia para conservar la identidad de la publicación y la procedencia de cada contribución. Escribe el libro de forma temporal y reemplaza el consolidado al completar la escritura.

En [el consolidado definitivo](resultados/consolidado_registros_y_duplicados.xlsx), `Registros` debe contener **53 filas de datos** y **49 referencias distintas**. En `Duplicados` deben aparecer exactamente cuatro estudios, cada uno con dos contribuciones.

| Referencia | Publicación compartida | Dimensiones |
|---|---|---|
| 18 | *Brief Announcement: DAGs for the Masses* | Mecanismos y métricas |
| 26 | *How to Evaluate Distributed Coordination Systems? – A Survey and Analysis* | Mecanismos y métricas |
| 28 | *Consistency Issue and Related Trade-offs in Distributed Replicated Systems and Databases: A Review* | Mecanismos y métricas |
| 46 | *AdaptDQC: Adaptive Distributed Quantum Computing With Quantitative Performance Analysis* | Herramientas y comunicación |
