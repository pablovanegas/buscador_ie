# Datos del buscador

| Archivo | Contenido |
|---|---|
| `fuente/colegios_medellin_sineb.xlsx` | Base de SINEB – MinEducación («Buscando Colegio»), Medellín, consulta del 2026-10-16. 568 instituciones y 759 sedes. **Copia saneada:** sin rectores, correos personales, celulares ni jornada nocturna (ver «Privacidad» y «Jornada nocturna»). |
| `fuente/IE_con_Modelos_Flexibles_2026_V2.xlsx` | Secretaría de Educación de Medellín: grupos de **modelos flexibles 2026** (Brújula, Aceleración del Aprendizaje, Pensar 1, 2 y 3), con institución, sede, comuna, jornada y estudiantes por grupo. Se usa para el filtro y los datos de modelos flexibles de la página. |
| `instituciones_no_incluidas.xlsx` | Las 338 instituciones de la base que **no** están en el buscador: 335 no oficiales (privadas) y 3 oficiales. Incluye sus sedes, modelos, grados y tarifas publicadas. |
| `instituciones_clei.xlsx` | Oferta para jóvenes y adultos, del buscador y de la base SINEB: **IES CLEI** (116) e **IES Modelos flexibles** (212, con una columna por modelo), más las hojas de CLEI en/fuera del buscador, un resumen por tema y un resumen por modelo. Distingue **fin de semana** (filas en amarillo), si CLEI y el fin de semana coinciden en la misma sede, y la **atención e inclusión** (adultos, discapacidad, talentos excepcionales, zona rural). |
| `reporte_cruce_html_sineb.xlsx` | Calidad del cruce entre el buscador y SINEB, con las diferencias de nombre, teléfono y correo institucionales de cada institución. |
| `tablero.js` | Datos del tablero de permanencia (`TABLERO` y `TABLERO_META`): conteos por institución y sede. Lo genera `scripts/actualizar_tablero.py`; no se edita a mano. |
| `auditoria_ubicaciones.xlsx` | Auditoría de ubicaciones contra la capa de sedes educativas del DUE: para cada sede principal y cada sede, la dirección, el barrio y las coordenadas antes y después, la distancia y el estado (bien ubicada, revisar, mal ubicada). Incluye las diferencias de pertenencia de sedes entre la capa 2024 y SINEB 2026. |
| `reporte_tablero.xlsx` | Calidad del tablero: indicadores por institución (para cuadrar con Power BI), mesas fuera de corte o repetidas, nombres que no cruzaron y casos fuera del buscador. Sin datos de estudiantes. |

## Cómo se integró

1. **Llave de cruce:** el buscador usa el código DANE de la sede principal (14 dígitos), que es el DANE de la institución (12 dígitos) seguido de `01`. Las 230 instituciones del buscador cruzan con SINEB.
2. **Qué se agregó a cada institución** (variable `SINEB` en `index.html`):
   - jornadas escolares;
   - grados ofrecidos, incluidos los ciclos para adultos (CLEI), Aceleración del aprendizaje y la formación complementaria de la Normal;
   - si atiende adultos y su modelo para adultos (población «ADULTOS» de la hoja Modelos). Los demás modelos de SINEB y los datos de inclusión (discapacidades, capacidades excepcionales, etnias e idiomas) no se publican;
   - tipo, carácter, especialidad, género, zona y prestador del servicio;
   - todas las sedes activas, con su dirección, teléfono fijo, jornadas y grados;
   - teléfonos fijos y correos institucionales según SINEB.
3. **Privacidad:** no se publica ningún dato personal, ni en la página ni en los Excel. Se eliminan los nombres de rectores, los correos que no son de un dominio institucional (`.gov.co` o `.edu.co`), los correos institucionales con el nombre de una persona (lista `CORREOS_PERSONALES` del script) y los números de celular. Solo quedan teléfonos fijos y correos institucionales.
4. **Datos de contacto:** se conservan los datos de contacto del buscador. Cuando SINEB tiene otros, la ficha los muestra aparte, marcados como «según SINEB».
5. **Jornada nocturna:** por decisión del proyecto, no se publica en ningún lado: ni en la página ni en los Excel. El script la quita de las listas de jornadas y elimina las columnas que la marcan, también en la fuente saneada.
6. **Jornada completa:** tampoco se publica, porque no hay una definición oficial que la distinga de la jornada única. El script la quita de las jornadas de SINEB (página y libro de CLEI) y de los modelos flexibles.
7. **Lo que no se usó:** las columnas de tarifas, ICFES, computadores, internet y estrato vienen vacías o casi vacías para las instituciones oficiales, así que no se incluyeron.

## Modelos flexibles 2026 (página)

La página muestra las 230 instituciones oficiales del buscador y permite filtrar las 100 que ofrecen modelos flexibles 2026. La página no publica cifras de grupos ni de estudiantes. El script lee el archivo así:

1. Toma las hojas de Brújula/Aceleración y de Pensar, quita las filas de «Total general» y normaliza el modelo (`BRUJULA ` con espacio final, `AA./BRUJ` = grupo mixto Aceleración + Brújula).
2. Cruza cada institución por nombre con el Consolidado de SINEB para obtener su DANE. Las 104 cruzan: 100 son oficiales y ya estaban en el buscador; las otras 4 son privadas (no oficiales) y no se publican. Si el archivo trae una institución oficial que no esté en el buscador, se agrega en `MF_EXTRA` con datos de SINEB y sin coordenadas.
3. Escribe en `index.html` las variables `MF` (por institución: sede, comuna, jornada y modelo, sin repetir y sin cifras), `MF_EXTRA` y `MF_META`. La jornada `COMPLETA` se deja vacía.


## Actualizar

Reemplaza el Excel de `fuente/` por una consulta nueva y ejecuta:

```bash
python3 scripts/integrar_sineb.py --sanear-fuente
```

`--sanear-fuente` quita los datos personales y la jornada nocturna de la consulta nueva antes de guardarla en el repositorio. No subas la consulta original sin sanear.

Para actualizar los modelos flexibles, reemplaza `fuente/IE_con_Modelos_Flexibles_2026_V2.xlsx` con la misma estructura de hojas y vuelve a ejecutar el script.

El script es idempotente: vuelve a generar las variables `SINEB`, `MF`, `MF_EXTRA` y `MF_META` en `index.html` y los libros de Excel.

## Tablero de permanencia y ubicaciones

`scripts/actualizar_tablero.py` se corre **después** de `integrar_sineb.py`:

```bash
python3 scripts/actualizar_tablero.py --bases "RUTA/DE/LA/CARPETA/DE/BASES" [--corte 2026-11-01] [--regla-ausentes matricula|reportada] [--solo-auditoria]
```

### Bases

Van en una carpeta **fuera del repositorio**: tienen nombres, documentos, teléfonos y otros datos personales de estudiantes y no se suben a GitHub (el `.gitignore` las bloquea si alguien las copia aquí). El script reconoce cada archivo por su nombre; también se pueden indicar a mano con `--ausentismo`, `--retirados`, `--matricula`, `--mesas`, `--due` y `--sedes`. Si hay dos archivos del mismo tipo, usa el más reciente y lo avisa.

| Base | Nombre contiene | Qué se usa |
|---|---|---|
| Reporte de ausentismo para informes (hoja Gestión) | `ausentismo` | DANE de la institución de matrícula y de la que reportó, DANE de la sede, estado del caso y fecha de reporte. |
| Base completa cruzada de retirados | `retirad` | Estado SIMAT, «IE SIMAT», estado del cupo, sede de la que se retiró, per_id y documento (solo para no contar dos veces a un estudiante). |
| Matrícula oficial | `matricula` | Matrícula oficial total por institución. |
| Mesas de permanencia (exportación de Forms) | `mesas` | Fecha e institución de cada mesa. La columna con nombres de estudiantes no se lee para nada que se publique. |
| DUE y directorio de núcleos (hoja DUE) | `due` | Rector, guardián y apoyo transversal de la sede principal; ubicación geocodificada para las sedes que no están en la capa. Celulares y correos no se publican. |
| Capa de sedes educativas (`sedes_educativas_p.xls`) | `sedes_educativas` | Dirección, barrio y coordenadas de cada sede (fuente correcta de ubicación). |

### Reglas del tablero

1. **Ausentes**: casos del reporte de ausentismo con fecha de reporte hasta el corte. Por defecto se asignan a la **institución de matrícula** (como en el tablero de ejemplo de la I.E. Marco Fidel Suárez); con `--regla-ausentes reportada` se asignan a la institución que los reportó. **Acompañado y activo** = estado del caso «Reintegrado». La sede es `DANE_SEDE`; si esa sede no es de la institución, el caso se suma a la sede principal (regla de matrícula) o va a «Hoy en otra institución» (regla reportada).
2. **Retirados con matrícula gestionada**: Estado SIMAT = MATRICULADO en la institución de «IE SIMAT», contando una vez a cada estudiante (mismo per_id o mismo documento). Se agrupan por la **sede de la que se retiraron** (`codigo_dane_sede` de la base); si se retiraron de otra institución, van a «Venían de otras instituciones». La base no trae la sede donde quedaron matriculados.
3. **Mesas de permanencia**: registros con fecha hasta el corte. Se cuentan todas las filas, como en el ejemplo; las filas idénticas salvo el acta salen en el reporte para revisarlas.
4. **Matrícula oficial**: total por institución (el archivo no trae matrícula por sede).
5. **Cruces por nombre** (Mesas e «IE SIMAT», que no traen DANE): se comparan los nombres normalizados con los del buscador, la matrícula, el DUE y las sedes de SINEB. Los que no cruzan salen en el reporte.
6. **Corte**: `--corte` (por defecto 1 de noviembre de 2026) es la fecha que muestra el tablero y el límite para mesas y reportes de ausentismo.

### Ubicaciones

La capa de sedes educativas del DUE es la fuente correcta. El script cruza por código DANE la sede principal de cada institución (14 dígitos) y cada sede de SINEB (12 dígitos):

- **Coordenadas**: siempre las de la capa. Si una sede no está en la capa, se usa la ubicación geocodificada del DUE.
- **Dirección**: se conserva la del buscador si es la misma dirección escrita de otra forma; si es distinta, se reemplaza por la de la capa en formato legible («Carrera 70 # 53-02»).
- **Barrio**: el de la capa.
- **Qué sedes tiene cada institución**: lo sigue diciendo SINEB 2026. La capa es vigencia 2024 y algunas sedes cambiaron de institución (hoja «Pertenencia» de la auditoría).

Las correcciones se guardan en la variable `UBIC` de `index.html` (una línea, después de `MF_META`) y la página las aplica al cargar. `integrar_sineb.py` no la toca, así que se pueden correr los dos scripts en cualquier momento; el resultado es el mismo. `--solo-auditoria` genera el Excel de auditoría sin cambiar la página ni el tablero.
