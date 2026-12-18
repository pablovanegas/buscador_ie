# Buscador IE + Tablero de permanencia escolar · Medellín

Buscador de instituciones educativas de la Secretaría de Educación de Medellín. Incluye todas las instituciones del buscador y permite filtrar las que ofrecen **modelos flexibles** en 2026: **Brújula**, **Aceleración del Aprendizaje** y **Pensar 1, 2 y 3**. Cada institución tiene además su **tablero de permanencia escolar** (estrategia En el Colegio Contamos con Vos).

### 👉 [Abrir el buscador](https://pablovanegas.github.io/buscador_ie/) · [Abrir el tablero de permanencia](https://pablovanegas.github.io/buscador_ie/tablero.html)

**230 instituciones oficiales** · de ellas, **100 con modelos flexibles 2026**

## Enlaces útiles

| Enlace | Para qué sirve |
|---|---|
| [Busca tu cupo](https://www.medellin.edu.co/tucupo/) | Solicitar o consultar un cupo escolar en una institución oficial de Medellín. |
| [Medellín 360](https://pablovanegas.github.io/buscador_ie/medellin360.html) | Formulario piloto para reportar un niño, niña o adolescente que está fuera del colegio. **Por ahora es una página de ejemplo: no envía los reportes.** Desde ahí se vuelve al buscador. |
| [Buscador de colegios a nivel nacional](https://sineb.mineducacion.gov.co/bcol/app?service=page/BuscandoColegioBasico) | Consultar cualquier institución del país (MinEducación, SINEB): sedes, jornadas y grados. |
| [Tableros Power BI](https://app.powerbi.com/view?r=eyJrIjoiZThmMjY3ZjQtZGE3Ni00YmU4LThlMzUtMTk3MTEzNTlmZDhjIiwidCI6IjljNDhlMDg4LTVlNDQtNGIwZC05M2EwLWVlYjJjNjEyN2MzZCIsImMiOjR9&embedImagePlaceholder=true) | Tableros de datos para consulta y análisis. |

Los cuatro enlaces también están en la parte superior del buscador.

## Guía rápida

1. **Busca** en la caja grande por nombre de la institución, sede, barrio o código DANE. La tecla `/` lleva directo a ella.
2. **Filtra** debajo de la caja de búsqueda por comuna o corregimiento, núcleo educativo, modelo flexible (menú desplegable, con «Con algún modelo flexible») y jornada. El panel lateral suma grado, especialidad y servicios.
3. **Elige la vista**:
   - **Tarjetas**: resumen de cada institución; las que tienen modelos flexibles muestran cuáles ofrecen y en qué jornadas.
   - **Mapa**: ubicación de la sede principal de cada institución.
   - **Guía**: qué es cada modelo y cómo leer los datos.
4. **Ficha**: abre el detalle de la institución en la pestaña **Servicios**; también trae contacto, oferta educativa (modelos flexibles con sus jornadas y sedes, jornadas y grados regulares), sedes y servicios.
5. **Busca tu cupo**: el botón amarillo está en cada tarjeta, ficha y punto del mapa.
6. **Permanencia**: el botón verde de la ficha abre en una pestaña nueva el tablero de permanencia de la institución (`tablero.html#ie-<DANE>`). Desde el tablero se puede elegir otra institución, imprimir o volver a su ficha.

### Los modelos

| Modelo | Grados que cubre en un año |
|---|---|
| Brújula | 1°, 2° y 3° |
| Aceleración del Aprendizaje | 4° y 5° |
| Pensar 1 | 6° y 7° |
| Pensar 2 | 8° y 9° |
| Pensar 3 | 10° y 11° |

Son para estudiantes en **extraedad** (dos o más años por encima de la edad de su grado).

## Tablero de permanencia escolar

Resultados de la estrategia de monitoreo y seguimiento a la permanencia escolar, por institución y por sede:

- **Ausentismo**: estudiantes reportados como ausentes, cuántos están acompañados y activos (hoy matriculados en el SIMAT) y el porcentaje, por sede.
- **Mesas de permanencia** realizadas con la institución.
- **Retirados con matrícula gestionada**: estudiantes retirados que, con el acompañamiento de la estrategia, hoy están matriculados en la institución, según la sede de la que se retiraron.
- **La institución**: matrícula oficial, medias técnicas, PAE y transporte, rector, guardián de permanencia y apoyo transversal (según el DUE).
- **Sedes** en el mapa, con dirección y barrio según el Directorio Único de Establecimientos.

Los datos salen de las bases de la estrategia, que tienen datos personales de estudiantes y **nunca se suben al repositorio**. El script lee esas bases desde una carpeta del equipo y escribe en `datos/tablero.js` solo conteos:

```bash
python3 scripts/actualizar_tablero.py --bases "RUTA/DE/LA/CARPETA/DE/BASES" --corte 2026-11-01
```

El mismo script corrige la **ubicación de las instituciones y sus sedes** con la capa de sedes educativas del DUE (coordenadas, dirección y barrio) y deja el detalle de cada cambio en `datos/auditoria_ubicaciones.xlsx`. Reglas, fuentes y opciones en [`datos/README.md`](datos/README.md#tablero-de-permanencia-y-ubicaciones).

## Datos

- **Datos del buscador**: contacto, ubicación y servicios de las instituciones.
- **Modelos flexibles 2026**, Secretaría de Educación de Medellín: qué modelos ofrece cada una de las 100 instituciones oficiales, en qué sedes y jornadas.
- **SINEB – MinEducación**: jornadas, grados y sedes de cada institución.
- **Capa de sedes educativas del DUE**: dirección, barrio y coordenadas de cada sede.
- **Bases de la estrategia de permanencia** (ausentismo, retirados, mesas, matrícula oficial y DUE): solo para el tablero, y solo como conteos.
- Solo se publican **instituciones oficiales**: las privadas no aparecen.
- En el buscador solo se publican **contactos institucionales**: no hay nombres de rectores, correos personales ni celulares. El tablero muestra el nombre del rector, del guardián de permanencia y del apoyo transversal de cada institución, sin teléfonos ni correos.
- No se publican la **jornada nocturna** (ni en la página ni en los Excel) ni la **jornada completa**. El buscador no publica cifras de grupos o estudiantes; el tablero publica solo conteos por institución y sede, nunca datos de un estudiante.

El detalle de las fuentes, el cruce y cómo actualizar está en [`datos/README.md`](datos/README.md). Para regenerar los datos de la página, en este orden:

```bash
python3 scripts/integrar_sineb.py
python3 scripts/actualizar_tablero.py --bases "RUTA/DE/LA/CARPETA/DE/BASES"
```

## Estructura

| Ruta | Contenido |
|---|---|
| `index.html` | El buscador completo (una sola página, con los datos incluidos). |
| `tablero.html` | Tablero de permanencia escolar: una sola plantilla para todas las instituciones (`tablero.html#ie-<DANE>`). |
| `medellin360.html` | Formulario Medellín 360 (piloto v2, página de ejemplo que todavía no envía reportes), enlazado desde la cabecera del buscador. |
| `formularios/` | Formularios de Microsoft Forms, cada uno con su especificación (`.md`) y un Word para la importación rápida (`.docx`). El del tablero (`forms_tablero_permanencia`) pide a cada institución la información del tablero de permanencia, solo conteos. El de seguimiento (`forms_seguimiento_cupo`) es de uso interno y lleva caso por caso la gestión del cupo de un estudiante. Este último sí recoge datos personales: sus respuestas nunca van al repositorio. |
| `assets/` | Logo de la Alcaldía de Medellín y sello de En el Colegio Contamos con Vos. |
| `datos/` | Fuentes en Excel, libros de apoyo, `tablero.js` (datos del tablero) y reportes de auditoría. |
| `scripts/integrar_sineb.py` | Genera los datos del buscador y los libros de Excel. |
| `scripts/actualizar_tablero.py` | Corrige ubicaciones con el DUE y genera los datos del tablero y sus reportes. |
