# Formulario Microsoft Forms · Seguimiento a la gestión de cupo

Formulario para registrar y seguir, caso por caso, la gestión del cupo escolar de un estudiante: desde la primera orientación hasta que queda matriculado en el SIMAT. Lo usa el equipo que orienta a familias con el buscador y con **Busca tu cupo** (https://www.medellin.edu.co/tucupo/).

**Cómo funciona:** un solo formulario con dos caminos.
- **Caso nuevo:** se registran el estudiante, el acudiente y la solicitud.
- **Seguimiento:** cada avance (radicado, cupo asignado, matriculado…) es una respuesta nueva con el número de documento del estudiante.

En el Excel de respuestas, todas las filas con el mismo documento forman la historia del caso, y la más reciente dice su estado actual. Forms no permite editar una respuesta anterior; por eso cada avance va como una fila nueva.

## Datos personales: reglas de uso

Este formulario **sí recoge datos personales** de menores de edad y de sus acudientes (Ley 1581 de 2012), a diferencia del formulario del tablero. Por eso:

1. Se configura **solo para personas de la organización**. No se comparte el enlace con el público ni se publica en el buscador.
2. Pide la **autorización del acudiente** antes de cualquier dato personal. Sin autorización, el formulario termina sin registrar datos.
3. Solo pide lo necesario para gestionar el cupo y contactar a la familia: no pide dirección, correo, EPS ni datos de salud.
4. **Las respuestas nunca se suben al repositorio ni al sitio.** El Excel de respuestas queda en el OneDrive o SharePoint de la Alcaldía, con acceso solo para el equipo.
5. Solo los **conteos** (por ejemplo, cuántos casos quedaron matriculados) pueden pasar a un tablero.

## Crear el formulario rápido

`forms_seguimiento_cupo.docx` trae las 32 preguntas, con la misma numeración de este documento. En Forms: **Nuevo formulario → Importación rápida →** elegir ese archivo. Después ajuste a mano:
- las preguntas **obligatorias**;
- los tipos **fecha**, **número** y **lista desplegable**;
- los saltos entre secciones de la tabla «Estructura».

## Configuración en Forms

| Opción | Valor |
|---|---|
| Título | Seguimiento a la gestión de cupo escolar |
| Descripción | Secretaría de Educación de Medellín. Registre un caso nuevo o el avance de un caso ya registrado. Formulario de uso interno: contiene datos personales protegidos por la Ley 1581 de 2012. |
| Quién puede responder | Solo las personas de mi organización |
| Registrar nombre | Sí: queda constancia de quién registró cada avance |
| Una respuesta por persona | No |
| Quién ve las respuestas | Solo el equipo de la estrategia (no compartir el resumen de respuestas) |

## Estructura

| Sección | Contenido | Preguntas | Después |
|---|---|---|---|
| 1 | Registro | 1–3 | Pregunta 3: caso nuevo → 2 · seguimiento → 6 |
| 2 | Autorización | 4 | Sí → 3 · No → 8 |
| 3 | Estudiante | 5–11 | → 4 |
| 4 | Acudiente | 12–14 | → 5 |
| 5 | Solicitud | 15–22 | → 7 |
| 6 | Seguimiento de un caso | 23–27 | → 7 |
| 7 | Acciones y próximo paso | 28–31 | Enviar |
| 8 | Sin autorización | 32 | Enviar |

Para que el salto funcione, configure en cada sección **«Después de esta sección, ir a…»** según la última columna.

Las preguntas marcadas **(obligatoria)** llevan activado el interruptor «Obligatorio».

---

## Sección 1 · Registro

**1. Fecha del registro** (obligatoria)
Fecha

**2. Cargo de quien registra** (obligatoria)
Opción:
- Orientador(a) del buscador o de atención al ciudadano
- Guardián de permanencia
- Apoyo transversal
- Rector(a) o coordinador(a)
- Otro

**3. Tipo de registro** (obligatoria)
Opción:
- Caso nuevo
- Seguimiento de un caso ya registrado

Ramificación: **Caso nuevo → Sección 2** · **Seguimiento → Sección 6**.

## Sección 2 · Autorización

**4. ¿El acudiente autorizó el tratamiento de los datos del estudiante para gestionar el cupo?** (obligatoria)
Opción: Sí / No
Ayuda: explique al acudiente que los datos se usan solo para gestionar el cupo y hacerle seguimiento (Ley 1581 de 2012).
Ramificación: **Sí → Sección 3** · **No → Sección 8**.

## Sección 3 · Estudiante

**5. Tipo de documento del estudiante** (obligatoria)
Lista desplegable:
- Registro civil
- Tarjeta de identidad
- Cédula de ciudadanía
- Permiso por Protección Temporal (PPT)
- Pasaporte o documento extranjero
- Sin documento

**6. Número de documento del estudiante** (obligatoria)
Texto
Ayuda: sin puntos ni espacios. Es la llave del caso: escríbalo igual en cada seguimiento. Si no tiene documento, escriba «SD-» y la fecha de nacimiento (SD-2014-05-21).

**7. Nombres y apellidos del estudiante** (obligatoria)
Texto

**8. Fecha de nacimiento** (obligatoria)
Fecha

**9. Último grado aprobado** (obligatoria)
Lista desplegable: Ninguno · Transición · 1° · 2° · 3° · 4° · 5° · 6° · 7° · 8° · 9° · 10° · 11°

**10. ¿Cuánto tiempo lleva por fuera del colegio?** (obligatoria)
Opción:
- No está por fuera (es un traslado)
- Menos de 3 meses
- Entre 3 y 12 meses
- Más de un año
- Nunca ha estudiado

**11. Comuna o corregimiento donde vive** (obligatoria)
Lista desplegable: la misma lista de 21 comunas y corregimientos del formulario del tablero (1 - Popular … 90 - Corregimiento de Santa Elena).

## Sección 4 · Acudiente

**12. Nombre del acudiente** (obligatoria)
Texto

**13. Parentesco con el estudiante** (obligatoria)
Opción: Madre · Padre · Abuelo(a) · Tío(a) · Hermano(a) mayor · Otro familiar · Otro

**14. Teléfono de contacto** (obligatoria)
Texto · Restricción: Número
Ayuda: el número al que se le hará el seguimiento.

## Sección 5 · Solicitud

**15. Motivo de la solicitud** (obligatoria)
Opción:
- Ingreso por primera vez
- Reingreso después de un retiro
- Traslado de institución
- Extraedad: necesita un modelo flexible
- Jóvenes y adultos (CLEI)
- Otro

**16. Grado o programa solicitado** (obligatoria)
Lista desplegable:
- Transición
- 1° · 2° · 3° · 4° · 5° · 6° · 7° · 8° · 9° · 10° · 11° (una opción por grado)
- Brújula (1° a 3°)
- Aceleración del Aprendizaje (4° y 5°)
- Pensar 1 (6° y 7°)
- Pensar 2 (8° y 9°)
- Pensar 3 (10° y 11°)
- CLEI (jóvenes y adultos)

Ayuda: para estudiantes en extraedad (dos o más años por encima de la edad de su grado), use el buscador con el filtro «Modelo flexible» para ver qué instituciones ofrecen cada modelo.

**17. Jornada preferida**
Opción: Mañana · Tarde · Única · Cualquiera

**18. Institución solicitada** (obligatoria)
Texto
Ayuda: nombre como aparece en el buscador.

**19. Código DANE de la institución solicitada**
Texto · Restricción: Número
Ayuda: está en la ficha de la institución en el buscador.

**20. ¿Se radicó la solicitud en Busca tu cupo?** (obligatoria)
Opción: Sí · No, todavía no · No aplica

**21. Número de solicitud o radicado**
Texto
Ayuda: si Busca tu cupo entregó un número, escríbalo aquí.

**22. Estado del caso** (obligatoria)
Opción (la misma lista de la pregunta 24):
- Orientado: aún no radica la solicitud
- Solicitud radicada en Busca tu cupo
- Cupo asignado
- Matriculado: activo en el SIMAT
- Sin cupo en la institución pedida: remitido a otra
- El acudiente desiste
- No se logró contactar
- Cerrado por otra razón

## Sección 6 · Seguimiento de un caso

**23. Número de documento del estudiante** (obligatoria)
Texto
Ayuda: el mismo con el que se registró el caso nuevo.

**24. Nuevo estado del caso** (obligatoria)
Opción:
- Orientado: aún no radica la solicitud
- Solicitud radicada en Busca tu cupo
- Cupo asignado
- Matriculado: activo en el SIMAT
- Sin cupo en la institución pedida: remitido a otra
- El acudiente desiste
- No se logró contactar
- Cerrado por otra razón

**25. Institución asignada**
Texto
Ayuda: si ya tiene cupo o fue remitido, el nombre como aparece en el buscador.

**26. Código DANE de la institución asignada**
Texto · Restricción: Número

**27. ¿El estudiante ya aparece matriculado en el SIMAT?** (obligatoria)
Opción: Sí · No · Aún no se ha verificado

## Sección 7 · Acciones y próximo paso

**28. Acción realizada** (obligatoria)
Texto · Respuesta larga
Ayuda: por ejemplo, «Se orientó con el buscador y se radicó en Busca tu cupo» o «Se llamó al acudiente para confirmar la matrícula».

**29. Próxima acción**
Texto
Ayuda: déjela vacía si el caso quedó cerrado (matriculado, desiste o cerrado).

**30. Fecha de la próxima revisión**
Fecha

**31. Observaciones**
Texto · Respuesta larga

## Sección 8 · Sin autorización

Texto de la sección: *Sin la autorización del acudiente no se registran datos personales. Oriente al acudiente para que solicite el cupo directamente en Busca tu cupo (https://www.medellin.edu.co/tucupo/).*

**32. Orientación dada al acudiente**
Texto · Respuesta larga
Ayuda: no escriba nombres ni documentos.

---

## Cómo leer el seguimiento en Excel

1. En Forms: **Respuestas → Abrir en Excel**. El libro debe quedar en el OneDrive o SharePoint de la Alcaldía.
2. Agregue una **columna «Documento»** que tome la pregunta 6 si está llena y, si no, la 23. Fórmula: `=SI(<celda de la pregunta 6><>"";<celda de la pregunta 6>;<celda de la pregunta 23>)`.
3. Ordene por documento y fecha. La última fila de cada documento es el **estado actual** del caso; las anteriores son su historia.
4. **Casos por revisar:** los que no están cerrados («Matriculado», «Desiste», «Cerrado») y cuya fecha de próxima revisión (30) ya pasó.
5. **Indicadores sin datos personales** (los únicos que pueden ir a un tablero): casos abiertos, casos con solicitud radicada y casos matriculados en el SIMAT, por comuna o por institución.

## Relación con el buscador y el tablero

- El buscador sirve para elegir la institución (preguntas 18, 19, 25 y 26): su nombre y su código DANE están en la ficha.
- El estado **«Matriculado: activo en el SIMAT»** equivale a «acompañado y activo» en el tablero de permanencia.
- El **enlace del formulario no se publica en el buscador**, porque el sitio es público y el formulario es de uso interno.
