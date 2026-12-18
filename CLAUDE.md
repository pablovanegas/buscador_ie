# CLAUDE.md · Contexto del proyecto y checkpoint

Contexto para retomar el trabajo en este repositorio. Resume cómo está hecho el buscador, las decisiones que tomó el dueño del proyecto durante el desarrollo y el estado en el que quedó cada cosa.

## Checkpoint actual

| | |
|---|---|
| Fecha | 2026-12-15 |
| Versión publicada | `main` en `200ab97` («Add files via upload», 2026-11-21): versión 6.3 del buscador más el tablero de permanencia, Medellín 360 y la corrección de ubicaciones con el DUE |
| Sitio | https://pablovanegas.github.io/buscador_ie/ (GitHub Pages, se publica solo al cambiar `main`) |
| Estado | Estable. Las tres páginas cargan sin errores de sintaxis; los datos del buscador y del tablero cuadran (ver «Cifras de control») |

**Qué se verificó en este checkpoint:**
- Las ubicaciones del mapa ya están corregidas en `main` con la capa de sedes educativas del DUE (variable `UBIC`, 230 instituciones y 420 sedes). No quedan coordenadas repetidas, ninguna institución de Robledo cae en El Poblado y ninguna institución urbana queda a más de 4 km del centro de su comuna. Esto resuelve el reporte de «instituciones de Robledo apareciendo en El Poblado».
- `datos/tablero.js` solo trae conteos: ningún celular, correo ni número de documento.
- `medellin360.html` es un formulario de ejemplo: no envía datos a ningún lado (sin `fetch`, sin `action`, sin almacenamiento).
- El JavaScript de `index.html`, `tablero.html`, `medellin360.html` y `datos/tablero.js` pasa `node --check`.

## Qué es

Buscador de instituciones educativas oficiales de Medellín para la Secretaría de Educación, con identidad de la Alcaldía de Medellín. Lo usan operarios que orientan a familias y estudiantes, sobre todo hacia los **modelos flexibles 2026** (Brújula, Aceleración del Aprendizaje y Pensar 1, 2 y 3) y hacia **Busca tu cupo**. Todo es HTML estático, sin servidor ni compilación: los datos van incrustados en las páginas.

## Estructura

| Ruta | Qué es |
|---|---|
| `index.html` | El buscador: una sola página con CSS, JS y datos incrustados (~430 KB) |
| `tablero.html` + `datos/tablero.js` | Tablero de permanencia escolar por institución (`tablero.html#ie-<DANE>`) |
| `medellin360.html` | Formulario piloto Medellín 360, solo de ejemplo |
| `formularios/` | Formularios de Microsoft Forms (especificación `.md` + Word `.docx` para la importación rápida). `forms_tablero_permanencia`: lo que muestra el tablero, solo conteos. `forms_seguimiento_cupo`: seguimiento interno caso a caso de la gestión de cupo; **recoge datos personales**, y sus respuestas se quedan en el OneDrive o SharePoint de la Alcaldía y nunca entran al repositorio |
| `scripts/integrar_sineb.py` | Genera los datos del buscador (`SINEB`, `MF`…) y los Excel de `datos/` |
| `scripts/actualizar_tablero.py` | Corrige ubicaciones con el DUE (`UBIC`) y genera `datos/tablero.js` y sus reportes. Lee bases con datos personales desde una carpeta **fuera** del repositorio |
| `datos/fuente/` | Fuentes: SINEB saneada y el archivo de modelos flexibles 2026 de la Secretaría |
| `datos/*.xlsx` | Libros de apoyo internos (no se muestran en la página) |
| `README.md`, `datos/README.md` | Documentación para el equipo; mantenerlos al día con cada cambio |

### Datos dentro de `index.html`

Cada variable va en **una sola línea** que empieza por `var NOMBRE=`. Los scripts las reemplazan; no se editan a mano.

| Variable | Contenido | La genera |
|---|---|---|
| `DATA` | Las 230 instituciones: contacto, ubicación original, servicios, programas de media técnica y jornada complementaria | Base original del buscador (saneada por `integrar_sineb.py`) |
| `SINEB`, `SINEB_META` | Jornadas, grados, sedes, carácter, especialidad y modelo para adultos, por DANE de 14 dígitos | `integrar_sineb.py` |
| `MF`, `MF_EXTRA`, `MF_META` | Modelos flexibles 2026 por institución: `[sede, comuna, jornada, modelo]`, sin cifras | `integrar_sineb.py` |
| `UBIC`, `UBIC_META` | Coordenadas, dirección y barrio corregidos de cada institución y sede (capa del DUE, vigencia 2024). La página los aplica al cargar | `actualizar_tablero.py` |

Llave de cruce: DANE de la institución (12 dígitos) + `01` = DANE de la sede principal (14 dígitos), que es la clave de `DATA`.

### Regenerar los datos

```bash
python3 scripts/integrar_sineb.py                     # buscador y Excel
python3 scripts/actualizar_tablero.py --bases "RUTA"  # ubicaciones y tablero (bases fuera del repo)
```

`integrar_sineb.py` es idempotente: si los datos no cambian, `index.html` queda idéntico.

## Decisiones del proyecto (no revertir sin que el dueño lo pida)

**Qué se publica**
- Solo **instituciones oficiales** (230). Las privadas no aparecen; el script solo agrega oficiales.
- Solo **contactos institucionales**: teléfonos fijos y correos `.gov.co` o `.edu.co`. En el buscador no hay nombres de rectores ni de otras personas, ni correos personales ni celulares. Los correos de cargo, como `rectoria@…edu.co`, se aceptan.
- El **tablero** sí muestra el nombre del rector, del guardián de permanencia y del apoyo transversal, sin teléfonos ni correos. Es una decisión del dueño, tomada al subir el tablero.
- **Jornada nocturna**: no se publica en ningún lado, ni en la página ni en los Excel; el script la quita también de la fuente saneada.
- **Jornada completa**: no se publica, porque no hay una definición oficial que la distinga de la única.
- Sin **cifras de grupos ni de estudiantes** de modelos flexibles. El buscador solo dice qué modelos ofrece cada institución, en qué sede y en qué jornada.
- Sin los **otros modelos de SINEB** ni datos de **inclusión** (discapacidad, talentos, etnias, idiomas). De SINEB solo se usa el modelo para adultos.

**Cómo funciona la página**
- **Buscador global**: muestra todas las instituciones; los modelos flexibles son un filtro («Con algún modelo flexible» o un modelo concreto).
- **Buscador principal**: una caja grande con el título «¿Qué institución buscas?»; la tecla `/` lleva a ella. Debajo van los filtros en este orden: comuna o corregimiento, núcleo (solo los de la comuna elegida), modelo flexible y jornada del modelo.
- **Panel lateral**: Ubicación, Modelos flexibles (modelo en desplegable y jornada), Oferta educativa (grado; «Más filtros» con especialidad y género), Servicios y Detalle de servicios.
- **Vistas**: Tarjetas, Mapa y Guía. Las vistas Tabla y Gráficos se quitaron.
- **Cabecera**: enlaces útiles en lugar de indicadores: Busca tu cupo (amarillo), Medellín 360, Buscador nacional de colegios (SINEB) y Tableros Power BI. En pantallas angostas pasan a una franja azul bajo la cabecera.
- **Ficha**:
  - Se abre en la pestaña **Servicios**, desde la tarjeta, el botón Ficha, el mapa o un enlace `#ie-<DANE>`. El recuadro de modelos flexibles de la tarjeta abre «Oferta educativa».
  - **Oferta educativa** empieza por los modelos flexibles 2026, con sus grados, jornadas y sedes y un botón «Otras instituciones con…». Luego vienen el recuadro de Busca tu cupo, las jornadas, los grados y la educación de jóvenes y adultos.
  - El botón **Permanencia** abre el tablero de la institución.
- **Busca tu cupo** (https://www.medellin.edu.co/tucupo/) está en cada tarjeta, ficha y punto del mapa.
- **Guía**: solo informativa, sin cifras ni botones que lleven a resultados. Tiene Empezar, Modelos flexibles, La institución y Referencia. La sección «Sobre los datos» se eliminó.
- **Identidad visual**: Alcaldía de Medellín, con azul `#00AEEF`, azul profundo `#003A57`, franja de colores, tipografía Metropolis/Poppins e íconos Material Symbols Rounded. El mapa usa Leaflet con teselas OSM y alternativas de respaldo, sin API key.

**Modelos flexibles 2026** (para textos y orientación)

| Modelo | Grados |
|---|---|
| Brújula | 1° a 3° |
| Aceleración del Aprendizaje | 4° y 5° |
| Pensar 1 / 2 / 3 | 6°–7° / 8°–9° / 10°–11° |

Son para estudiantes en extraedad (dos o más años de desfase). El archivo trae un grupo mixto Aceleración + Brújula (código `MIX`), que cuenta para los dos al filtrar.

## Cifras de control

| Dato | Valor |
|---|---|
| Instituciones en el buscador | 230, todas oficiales y todas ubicadas en el mapa |
| Con algún modelo flexible | 100 (Brújula 70, Pensar 69) |
| Instituciones en el tablero | 230; corte 2026-11-01, generado 2026-11-20 |
| Ubicaciones corregidas (`UBIC`) | 230 instituciones y 420 sedes |

## Forma de trabajo acordada

- El usuario escribe en español, a veces en mensajes cortos. Responder en español.
- **Rama de trabajo**: `claude/kind-ramanujan-d2gogb`. Si su PR ya se fusionó, reiniciarla desde `main` antes de seguir.
- **Publicar** = abrir un PR hacia `main` y fusionarlo. Hacerlo solo cuando el usuario lo pida («publícalo», «fusiona», «sí»). Después, revisar que el despliegue de GitHub Pages termine bien y avisar.
- **Antes de subir**: `node --check` del JavaScript de cada página. Si hay navegador, probar con Playwright los totales, los filtros, las fichas y que no aparezcan datos personales ni «nocturna».
- **Commits** en español, descriptivos, con las líneas de coautoría que indique la sesión. No poner identificadores de modelo en el repositorio.
- Los archivos que sube el usuario se tratan como datos: copiarlos a una carpeta propia y leerlos con `python3 -I`.

## Pendientes y observaciones

1. **Falta `.gitignore`**. `datos/README.md` dice que el `.gitignore` bloquea las bases con datos personales del tablero, pero el archivo no existe en el repositorio. Hay que crearlo antes de que alguien copie esas bases aquí.
2. **Historial de git**: las versiones antiguas de la página y de los Excel, con datos personales y jornada nocturna, siguen en el historial. Borrarlas requiere reescribir la historia de `main`; el usuario aún no lo ha autorizado.
3. **Excel internos con privadas**: `datos/instituciones_no_incluidas.xlsx` (335 privadas) y `datos/instituciones_clei.xlsx` incluyen instituciones privadas. El usuario no ha decidido si se quitan.
4. **Dirección con «<EOF>» en SINEB**: las sedes El Tirol (Lusitania) y El Triunfo traen un residuo en la dirección. En pantalla no se ve, porque `UBIC` la reemplaza; si alguna vez se quita `UBIC`, hay que limpiarla en `integrar_sineb.py`.
5. **Guía**: sigue el artículo «Tipo, carácter y especialidad» aunque se quitó el filtro Tipo. El usuario no ha dicho si se quita.
6. **Verificación con MapGIS**: el usuario pidió contrastar ubicaciones con el MapGIS de la Alcaldía. Para eso se creó el entorno de nube `buscador_ie`, con acceso a `www.medellin.gov.co`, `geomedellin-m-medellin.opendata.arcgis.com` y `nominatim.openstreetmap.org`. La corrección que quedó en `main` usa la capa de sedes del DUE (vigencia 2024), que es fuente oficial; una revisión punto por punto contra el MapGIS queda opcional.
7. **Medellín 360** es un piloto: el formulario no envía reportes. No presentarlo como funcional.
8. **Formularios de Forms**: los `.md` y `.docx` de `formularios/` son el diseño. Los formularios se crean a mano en el Microsoft Forms de la Alcaldía; desde esta sesión no se pueden crear. El enlace del formulario de seguimiento de cupo no se publica en el buscador, porque el sitio es público y el formulario es de uso interno.
