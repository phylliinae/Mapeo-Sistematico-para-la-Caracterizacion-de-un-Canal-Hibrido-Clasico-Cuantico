# Mapeo sistemático para la caracterización de un canal híbrido clásico-cuántico

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.23826048.svg)](https://doi.org/10.5281/zenodo.23826048)

Material complementario de la tesis *Caracterización del desempeño de un canal híbrido clásico-cuántico en los mecanismos de coordinación de sistemas distribuidos*. El mapeo identifica los mecanismos de coordinación y los factores de la comunicación híbrida clásico-cuántica que permiten evaluar su impacto en un sistema distribuido.

## Dimensiones y resultados

Las matrices definitivas reúnen **53 registros correspondientes a 49 estudios únicos**. Cada fila representa la contribución de un estudio a una dimensión. Tres estudios aportan tanto a mecanismos como a métricas y uno aporta a herramientas y comunicación. La columna `Referencia` permite localizar cada publicación en las tablas 15–18 y en la bibliografía del manuscrito.

| Dimensión | Objeto de análisis | Registros | Matriz definitiva |
|---|---|---:|---|
| Mecanismos de coordinación | Protocolos identificados, características y comparaciones entre mecanismos | 7 | [Tabla 15 · Mecanismos](resultados/mecanismos.xlsx) |
| Métricas de evaluación | Medidas de desempeño, aspectos de comunicación y criterios de comparación | 17 | [Tabla 16 · Métricas](resultados/metricas.xlsx) |
| Herramientas y librerías de implementación | Capacidades de implementación y simulación de sistemas distribuidos con recursos cuánticos | 17 | [Tabla 17 · Herramientas](resultados/herramientas.xlsx) |
| Integración y comunicación cuántica | Enfoques de integración, funciones de los canales clásico y cuántico y formas de evaluación | 12 | [Tabla 18 · Comunicación](resultados/comunicacion.xlsx) |

El [consolidado general](resultados/consolidado_registros_y_duplicados.xlsx) reúne las contribuciones en la hoja `Registros` e identifica las cuatro publicaciones compartidas en `Duplicados`.

## Metodología

El estudio sigue las directrices de Petersen, Vakkalanka y Kuzniarz (2015), *Guidelines for conducting systematic mapping studies in software engineering: An update*. A partir de preguntas por dimensión, se adaptaron las cadenas de búsqueda a **Scopus, IEEE Xplore, Web of Science y EBSCO**. La revisión consideró publicaciones del período 2022–2026. Se depuraron los registros bibliográficos, se aplicaron criterios de inclusión y exclusión y se extrajo información de los textos seleccionados para responder las preguntas del mapeo.

## Estructura y consulta

| Ubicación | Contenido |
|---|---|
| [Mecanismos](Mecanismos/), [Métricas](Metricas/), [Herramientas](Herramientas/) y [Comunicación](Comunicacion/) | Cadenas de búsqueda, registros por fuente, libros de depuración o selección, matrices de trabajo y scripts de cada dimensión. |
| [Unificación](Unificacion/) | Script que consolida las cuatro matrices definitivas. |
| [Resultados](resultados/) | Cuatro matrices definitivas y consolidado de la versión de publicación. |
| [Reproducibilidad](REPRODUCIBILIDAD.md) | Entorno de ejecución, entradas y salidas de cada script, procedencia de los datos y verificaciones del corpus. |

Para regenerar el consolidado, ejecute desde la raíz con un entorno de Python activo:

```shell
python -m pip install -r requirements.txt
python Unificacion/PapersTotales.py
```

## Citación del material complementario

DOI de Zenodo: [10.5281/zenodo.23826048](https://doi.org/10.5281/zenodo.23826048).
