# Formulario Microsoft Forms · Reporte para el tablero de permanencia escolar

Formulario para que cada institución reporte, con corte a una fecha, toda la información que muestra el tablero de permanencia (`tablero.html`).

**Regla de privacidad:** el formulario pide **solo conteos** y datos institucionales. No pide nombres, documentos, teléfonos ni ningún otro dato de estudiantes. De las personas, solo pide los nombres de quienes ocupan tres cargos (rectoría, guardián de permanencia y apoyo transversal), que el tablero ya publica. No pide sus teléfonos ni sus correos.

## Crear el formulario rápido

`forms_tablero_permanencia.docx` trae las 81 preguntas, con las 7 secciones de sede ya escritas. En Forms: **Nuevo formulario → Importación rápida →** elegir ese archivo. Después ajuste a mano lo que la importación no trae, siguiendo este documento:
- las preguntas **obligatorias**;
- el tipo de cada pregunta (**número**, **fecha** o **lista desplegable**);
- la **ramificación** de la pregunta 11 y de «¿La institución tiene otra sede?».

En el Word las preguntas van numeradas de corrido (1 a 81). Aquí, en cambio, cada sede usa la misma numeración (18 a 25).

## Configuración en Forms

| Opción | Valor |
|---|---|
| Título | Reporte de permanencia escolar por institución |
| Descripción | Secretaría de Educación de Medellín · Estrategia En el Colegio Contamos con Vos. Diligencie un formulario por institución en cada corte. Solo se piden conteos: no escriba nombres, documentos ni datos de estudiantes. |
| Quién puede responder | Solo las personas de mi organización |
| Registrar nombre | Sí, para saber quién envió cada reporte |
| Una respuesta por persona | No: una institución reporta en cada corte |
| Respuestas numéricas | En cada pregunta de número: **Restricciones → Número → Mayor o igual que 0** |

## Estructura

| Sección | Contenido | Preguntas |
|---|---|---|
| 1 | Identificación | 1–6 |
| 2 | La institución | 7–14 |
| 3 | Mesas de permanencia | 15–17 |
| 4 a 10 | Sede 1 a Sede 7 (una sección por sede, con ramificación) | 18–25 en cada sede |
| 11 | Casos fuera de las sedes de la institución | 26–28 |
| 12 | Retirados con matrícula gestionada (totales) | 29–32 |
| 13 | Cierre | 33–34 |

Las preguntas marcadas **(obligatoria)** llevan activado el interruptor «Obligatorio».

---

## Sección 1 · Identificación

**1. Código DANE de la institución** (obligatoria)
Texto · Restricción: Número
Ayuda: 12 dígitos, el de la sede principal (por ejemplo, 105001001198).

**2. Nombre de la institución** (obligatoria)
Texto

**3. Comuna o corregimiento** (obligatoria)
Lista desplegable:
- 1 - Popular
- 2 - Santa Cruz
- 3 - Manrique
- 4 - Aranjuez
- 5 - Castilla
- 6 - Doce de Octubre
- 7 - Robledo
- 8 - Villa Hermosa
- 9 - Buenos Aires
- 10 - La Candelaria
- 11 - Laureles Estadio
- 12 - La América
- 13 - San Javier
- 14 - El Poblado
- 15 - Guayabal
- 16 - Belén
- 50 - Corregimiento de Palmitas
- 60 - Corregimiento de San Cristóbal
- 70 - Corregimiento de Altavista
- 80 - Corregimiento de San Antonio de Prado
- 90 - Corregimiento de Santa Elena

**4. Núcleo educativo** (obligatoria)
Texto · Restricción: Número
Ayuda: por ejemplo, 922.

**5. Fecha de corte del reporte** (obligatoria)
Fecha
Ayuda: los conteos de este formulario deben ir hasta esta fecha.

**6. Cargo de quien diligencia** (obligatoria)
Opción (una respuesta):
- Rector(a)
- Guardián de permanencia
- Apoyo transversal
- Coordinador(a)
- Otro

## Sección 2 · La institución

**7. Matrícula oficial total** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0
Ayuda: total de estudiantes matriculados en la institución, todas las sedes.

**8. Nombre del rector(a)** (obligatoria)
Texto

**9. Nombre del guardián de permanencia**
Texto
Ayuda: déjelo vacío si la institución no tiene guardián asignado.

**10. Nombre del apoyo transversal**
Texto
Ayuda: déjelo vacío si no tiene.

**11. ¿La institución ofrece media técnica?** (obligatoria)
Opción: Sí / No
Ramificación: **No → ir a la pregunta 13**.

**12. Programas de media técnica**
Texto · Respuesta larga
Ayuda: escriba un programa por línea, por ejemplo «Desarrollo de Software».

**13. ¿Tiene Programa de Alimentación Escolar (PAE)?** (obligatoria)
Opción: Sí / No

**14. ¿Tiene transporte escolar?** (obligatoria)
Opción: Sí / No

## Sección 3 · Mesas de permanencia

Texto de la sección: *Espacios institucionales de análisis, articulación y toma de decisiones para identificar tempranamente el ausentismo y definir acciones de acompañamiento a los estudiantes y sus familias.*

**15. Número de mesas de permanencia realizadas hasta la fecha de corte** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0

**16. Fecha de la última mesa realizada**
Fecha

**17. Principales acciones acordadas en las mesas**
Texto · Respuesta larga
Ayuda: describa acciones generales. No escriba nombres ni datos de estudiantes.

## Secciones 4 a 10 · Sede 1 a Sede 7

Cree la sección **Sede 1** con las preguntas 18 a 25. Después use **Duplicar sección** seis veces y cambie el número en el título y en cada pregunta («Sede 2», «Sede 3»…). La sede 1 es siempre la sede principal.

Texto de la sección: *Estudiante acompañado y activo: estudiante reportado en ausentismo que recibió acompañamiento de la estrategia y hoy aparece matriculado en el SIMAT.*

**18. Sede N · Nombre de la sede** (obligatoria)
Texto
Ayuda (solo en la sede 1): la sede 1 es la sede principal.

**19. Sede N · Código DANE de la sede**
Texto · Restricción: Número
Ayuda: 12 dígitos.

**20. Sede N · Dirección**
Texto

**21. Sede N · Barrio o vereda**
Texto

**22. Sede N · Estudiantes reportados en ausentismo** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0
Ayuda: estudiantes matriculados en esta sede reportados como ausentes hasta la fecha de corte.

**23. Sede N · De ellos, acompañados y activos** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0
Ayuda: no puede ser mayor que la pregunta anterior.

**24. Sede N · Retirados con matrícula gestionada que se retiraron de esta sede** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0
Ayuda: estudiantes que se habían retirado de esta sede y que, con el acompañamiento de la estrategia, hoy están matriculados en la institución.

**25. ¿La institución tiene otra sede?** (obligatoria; no va en la Sede 7)
Opción: Sí / No
Ramificación: **Sí → sección de la sede siguiente** · **No → Sección 11**.

En la sección **Sede 7**, quite la pregunta 25 y configure en la sección: **después de esta sección, ir a la Sección 11**.

## Sección 11 · Casos fuera de las sedes de la institución

**26. Ausentes que hoy están en sedes de otras instituciones**
Texto · Restricción: Número, mayor o igual que 0
Ayuda: estudiantes de la institución reportados en ausentismo que aparecen en sedes de otras instituciones. Si no hay, escriba 0.

**27. De ellos, acompañados y activos**
Texto · Restricción: Número, mayor o igual que 0

**28. Retirados con matrícula gestionada que venían de otras instituciones**
Texto · Restricción: Número, mayor o igual que 0
Ayuda: estudiantes retirados de otra institución que hoy están matriculados en esta.

## Sección 12 · Retirados con matrícula gestionada (totales)

**29. Total de retirados con matrícula gestionada** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0
Ayuda: debe ser igual a la suma de la pregunta 24 de todas las sedes más la pregunta 28.

**30. De ellos, con cupo matriculado** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0

**31. De ellos, con datos inconsistentes en la gestión** (obligatoria)
Texto · Restricción: Número, mayor o igual que 0

**32. De ellos, en otros estados de la gestión**
Texto · Restricción: Número, mayor o igual que 0
Ayuda: las preguntas 30, 31 y 32 deben sumar el total de la pregunta 29.

## Sección 13 · Cierre

**33. Observaciones**
Texto · Respuesta larga

**34. Confirmación** (obligatoria)
Opción (varias respuestas), una sola casilla:
- Confirmo que este reporte no incluye nombres, documentos, teléfonos ni otros datos de estudiantes.

---

## Revisiones que Forms no hace

Forms no compara una respuesta con otra. Al revisar las respuestas exportadas a Excel, compruebe:

1. En cada sede y en la sección 11, los acompañados y activos no superan a los ausentes.
2. La pregunta 29 es igual a la suma de la pregunta 24 de todas las sedes más la pregunta 28.
3. Las preguntas 30 + 31 + 32 suman la pregunta 29.
4. La fecha de la última mesa (16) no es posterior a la fecha de corte (5).

## Correspondencia con el tablero

Así se llena cada dato del tablero (`datos/tablero.js`) a partir de las respuestas:

| Tablero | Campo en `tablero.js` | Pregunta |
|---|---|---|
| Nombre, comuna y núcleo | `n`, `com`, `nuc` | 2, 3, 4 |
| Corte | `TABLERO_META.corte` | 5 |
| Matrícula oficial | `mat` | 7 |
| Rectoría, guardián y apoyo | `eq.rec`, `eq.gua`, `eq.apo` | 8, 9, 10 |
| Medias técnicas | `mt` | 11, 12 |
| PAE y transporte | `pae`, `tra` | 13, 14 |
| Mesas de permanencia | `mes` | 15 |
| Sedes: nombre, código, dirección y barrio | `sd[].n`, `sd[].c`, `sd[].dir`, `sd[].b` | 18–21 |
| Ausentes y acompañados por sede | `sd[].a` = [ausentes, acompañados] | 22, 23 |
| Retirados por sede de retiro | `sd[].r` | 24 |
| Hoy en otra institución | `otr.a` | 26, 27 |
| Venían de otras instituciones | `otr.r` | 28 |
| Retirados: total, con cupo, inconsistentes y otros estados | `ret` = [total, cupo, inconsistentes, otros] | 29–32 |
| Indicadores de la cabecera (ausentes, acompañados y % de activos) | Se calculan sumando las sedes | 22, 23 |

Las coordenadas de las sedes para el mapa no se piden: salen de la capa de sedes educativas del DUE (variable `UBIC`).
