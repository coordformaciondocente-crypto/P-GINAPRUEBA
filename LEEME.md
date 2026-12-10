# Publicación y operación del sitio de la Jornada UVP

## ⚡ Actualización del 10 de diciembre de 2026 · qué hacer, en orden

1. **Respaldo:** en la hoja, Archivo → Crear una copia (o menú *Jornada UVP → Crear respaldo de la hoja ahora* cuando ya esté el código nuevo).
2. **Apps Script:** Extensiones → Apps Script → borra todo y pega el `Code.gs` de esta carpeta → Guardar → ejecuta `authorizeServices` (crea las pestañas «Bitácora de cambios» y «Tlaxcala presencial» y pide permiso de Drive para los respaldos) → **Implementar → Administrar implementaciones → lápiz → Nueva versión → Implementar**. Mientras no publiques la versión nueva, el sitio muestra «Actualización pendiente» y no permite inscribir (protege los cupos).
3. **Lista de Tlaxcala:** abre `constancias-PRIVADO/tlaxcala_inscritos.csv`, copia desde la fila 2 y pégalo como valores en la pestaña **Tlaxcala presencial** desde A2. También puedes cargarla desde `admin.html` → *Tlaxcala presencial* → *Cargar o reemplazar la lista*. Ya incluye el ajuste de Sergio Roberto Arellano Alonso (8073): jornada completa, Grupo 1, 09:00 a 13:00 h.
4. **Automatizaciones (opcional, recomendadas):** menú *Jornada UVP* → *Activar envío diario de enlaces de Zoom (7:00)*, *Activar recordatorio del día anterior (17:00)*, *Activar resumen diario por correo (20:00)* y *Activar respaldo diario (23:00)*. Su estado real se ve en `admin.html` → *Automatizaciones*.
5. **GitHub (sitio oficial):** sube `index.html`, `admin.html`, `catalog.json` y la carpeta `assets` (incluye `assets/img/juan-martin-lopez-calva.png`). **No subas `Code.gs`**: contiene las ligas de Zoom. Si ya está en el repositorio, bórralo desde GitHub (abre el archivo → ⋯ → Delete file).
6. **Repositorio de Tehuacán:** reemplaza su contenido por `redireccion-tehuacan/index.html` (renómbralo a `index.html` al subirlo) y borra ahí `Code.gs`, `admin.html` y `catalog.json`. Así ya no existe un segundo registro con cupos virtuales separados: todo se inscribe en el sitio unificado.
7. Abre el sitio con Ctrl + F5 y revisa que «En vivo» muestre cifras (no «—»).

### Reglas nuevas que aplica el servidor
- **Mínimo una actividad.** Si alguien se vuelve a inscribir, su registro se **actualiza** (añade o reemplaza) y se conserva la fecha original; la columna «Última actualización» y la **Bitácora de cambios** guardan cada movimiento.
- **Cupo virtual compartido:** un curso virtual tiene un solo cupo para Puebla, Tlaxcala y Tehuacán; cualquier inscripción de cualquier sede lo descuenta.
- **Presenciales exclusivos:** Puebla (Teocalli), Tehuacán (`TEHUACAN-001…009`, Plantel Tehuacán) y Tlaxcala (solo consulta: su inscripción presencial ya se hizo con el formulario del plantel).
- **Cierres por plantel:** Puebla y Tlaxcala el 11-dic-2026 23:59; Tehuacán el 19-ene-2027 23:59 (`REGISTRATION_CLOSE_BY_CAMPUS` en `Code.gs` y `registrationCloseByCampus` en `catalog.json`). Una actividad que ya comenzó no admite inscripciones nuevas.
- **Contador público:** suma docentes únicos del sitio + docentes de la lista presencial de Tlaxcala que no se registraron en el sitio (`INCLUDE_TLAXCALA_IN_TOTAL`). Cupos programados: 4,270 en 73 actividades.
- **Mi agenda:** muestra el estado de cada curso, permite imprimir el comprobante en cualquier momento y deja la constancia bloqueada hasta que el curso concluye y se registra la asistencia.

### Tablero de gestión (`admin.html`)
Tablero con indicadores, semáforo, centro de notificaciones, cierres por plantel, gráficas (avance acumulado, docentes por plantel, ocupación por tipo de cupo, días de sesión, mapa de calor por horario, divisiones, tipo de personal, número de actividades), actividades con mayor demanda y traslapes. Secciones: Cupos y sesiones (con filtros), Inscritos, Tlaxcala presencial, Códigos y QR, Constancias, Encuesta, Bitácora, Reportes (PDF ejecutivo y libro de Excel) y Automatizaciones. Se actualiza solo cada 60 s. Para verlo sin datos reales en `localhost`, usa la clave **12345678910** (datos ficticios).

---

Sigue los pasos en orden. La fuente única de datos es el Excel maestro **Puebla_JFSD_Ene27_completada.xlsx**; las ligas de Zoom salen del Word **2. Invitaciones_Zoom_JFSD_2026_2027.docx**. Ambos viven en la carpeta `fuentes/` (junto a `sitio-jornada/`).

## Qué hay en cada carpeta

| Ubicación | Para qué sirve | ¿Se sube a GitHub? |
|---|---|---|
| `sitio-jornada/index.html` | Sitio público (incluye el **Formulario de asistencia**) | Sí |
| `sitio-jornada/admin.html` | Panel de coordinación (protegido con clave) | Sí |
| `sitio-jornada/catalog.json` | Cursos, fechas, aulas, cupos, formulario y preguntas (generado desde el Excel) | Sí |
| `sitio-jornada/assets/img/` | Logotipo, fotos institucionales y edificio Teocalli | Sí |
| `sitio-jornada/assets/fonts/` | Roboto (Apache 2.0), tipografía de los datos variables de la constancia | Sí |
| `sitio-jornada/constancias/` | `constancia.pdf` (plantilla única horizontal), `certificado-ia-agentica.pdf` (vertical) y `generador.js` | Sí |
| `sitio-jornada/Code.gs` | Código de Apps Script (se pega en la hoja). No contiene ligas ni claves | Sí |
| `constancias-PRIVADO/enlaces_zoom.csv` | Ligas de Zoom de cada sesión virtual | **No** |
| `constancias-PRIVADO/codigos_constancias.csv` | Código de QR de cada curso | **No** |
| `constancias-PRIVADO/REVISION_EXCEL.md` | Diferencias que coordinación debe confirmar | **No** |
| `fuentes/` | Excel, invitaciones de Zoom, ajustes del 28 de noviembre y constancias de referencia | **No** |
| `herramientas/excel_a_catalogo.py` | Convierte Excel + invitaciones en `catalog.json`, `Code.gs` y los CSV privados | No hace falta |

---

## Paso 1. Si cambias el Excel o las invitaciones de Zoom, regenera los datos

Desde la carpeta `1. La MICH`:

```powershell
python -m pip install openpyxl python-docx
python herramientas/excel_a_catalogo.py
```

Actualiza `catalog.json`, el bloque `OFFERINGS` de `Code.gs`, `enlaces_zoom.csv`, `codigos_constancias.csv` (conserva los códigos que ya existían) y `REVISION_EXCEL.md`. **Revisa ese último archivo** antes de publicar.

Reglas que aplica:
- Horario y duración: los de **Calendarización**. Título, facilitador, objetivo, temas y acreditación: los de **Propuesta**.
- Ligas de Zoom: las del Word de invitaciones (se emparejan con cada sesión por título y fecha); el Excel queda de respaldo.
- Cupo: columna de su modalidad, **un solo cupo por curso**, aunque tenga varias fechas.
- Cupo actualizado: +40 para cursos virtuales por Zoom y +10 para cursos presenciales, excepto Arte-terapia, Teatro aplicado, Programación asistida con IA, Introducción a la IA agéntica y Aprende a usar Power BI. Las ofertas en línea por plataforma no reciben aumento.
- La oferta virtual se comparte entre los tres planteles; la oferta presencial verificada actual es la de Puebla.
- «Requiere computadora»: cuando la fila *Liga de conexión* dice «Traer/Llevar equipo de cómputo».

La agenda y la oferta académica permanecen ocultas hasta que el visitante elija su ubicación. El selector agrupa el Plantel Teocalli (Puebla capital) y Tehuacán bajo el estado de Puebla, y el plantel Tlaxcala bajo Tlaxcala. Después se muestra un calendario y listado integrados: cursos virtuales compartidos, cursos presenciales de Puebla y las actividades presenciales de Tehuacán o Tlaxcala. Estas últimas son solo de consulta y no admiten inscripción hasta validar sus cupos. El mapa y la conferencia inaugural en Teocalli aparecen únicamente al elegir Puebla.

El programa integral visible abarca del **14 de diciembre de 2026 al 22 de enero de 2027**. Tehuacán corresponde al **20–22 de enero de 2027**; sus cupos indicados en la fuente no están cargados al contador activo. Para Tlaxcala, se muestran **24 horas** en total, resultantes de seis sesiones de 4 horas (dos por eje); el archivo dice “20 hrs” en el título, pero su calendario detallado suma 24. Tlaxcala no documenta cupos. Mantén estas propuestas regionales fuera de `OFFERINGS` y no habilites sus inscripciones hasta que coordinación valide cupos y equivalencias con la fuente activa.

Los 63 cursos regulares activos y la conferencia inaugural (80 lugares) usan IDs con prefijo `PUEBLA-` o `VIRTUAL-`; la conferencia se inscribe solo desde Puebla, el **4 de enero de 2027 de 10:00 a 12:00**, en Salón Ágora, Teocalli. El ID anterior queda como alias en `Code.gs`; inscripciones, códigos, asistencias, registros de Zoom y constancias históricos se leen con el ID nuevo sin reescribir las hojas. Las 12 actividades regionales visibles tienen IDs únicos `TLAXCALA-` y `TEHUACAN-`, pero no participan en el contador ni aceptan inscripciones.

La conferencia solo aceptará inscripciones cuando la implementación publicada de Apps Script incluya su cupo y reporte **3,840 lugares programados**. Hasta desplegar esa versión, el sitio mostrará «Actualización pendiente» y bloqueará los registros para evitar desincronizar el contador.

**No importes ni reemplaces la hoja histórica desde un Excel sin comparar primero matrícula, sede, cursos, asistencia y constancias contra la hoja activa.** La combinación automática solo aplica cuando una persona añade actividades desde el formulario; no fusiona ni borra registros históricos importados.

## Paso 2. Apps Script (con la cuenta coord.formaciondocente@uvp.mx)

1. Abre la hoja de cálculo de la jornada → **Extensiones → Apps Script**.
2. Borra todo y pega el contenido de `sitio-jornada/Code.gs`. Revisa `SITE_URL` (la dirección de GitHub Pages, p. ej. `https://coordformaciondocente-crypto.github.io/jfsd2027/`). Guarda.
3. Ejecuta **`authorizeServices`** y acepta los permisos. Se crean/actualizan las pestañas `Inscripciones`, `Enlaces Zoom`, `Envíos Zoom`, `Códigos de constancia`, `Asistencia` y `Constancias`.
   - `Inscripciones` gana dos columnas: **Cursos inscritos (detalle)** y **Total de cursos** (se rellenan solas, también para las filas que ya existían).
   - Si la pestaña `Constancias` era de una versión anterior, se renombra a «Constancias (versión anterior)» y se crea una nueva.
4. **Implementar → Administrar implementaciones → lápiz → Versión: Nueva versión → Implementar.** Acceso: **Cualquier usuario**. La URL `/exec` no cambia (y es la que ya está en `index.html` y `admin.html`).
   - Cada cambio en `Code.gs` exige publicar una versión nueva; si no, sigue corriendo el código anterior.
   - Los correos salen de la cuenta que publica la implementación: debe ser `coord.formaciondocente@uvp.mx`.

## Paso 3. Cargar ligas de Zoom y códigos

1. Abre `constancias-PRIVADO/enlaces_zoom.csv` en Excel, copia todo **desde la fila 2** y pégalo como valores en la pestaña **Enlaces Zoom** desde A2.
2. Abre `constancias-PRIVADO/codigos_constancias.csv`, copia desde la fila 2 y pégalo en **Códigos de constancia** desde A2.
3. En la hoja: **Jornada UVP → Configurar clave del panel administrativo**; luego **Configurar claves de coordinación por plantel** para asignar claves distintas a Puebla, Tlaxcala y Tehuacán. Para acceso agregado de solo lectura, usa **Configurar clave de visor**. Las claves de coordinación y visor se guardan como hashes en las propiedades del script.
4. Opcional: **Jornada UVP → Activar envío diario de enlaces de Zoom (7:00)**.

## Paso 4. Subir el sitio a GitHub

Dentro de `sitio-jornada` (ya es un repositorio de git):

```powershell
git add -A
git commit -m "Actualización de la Jornada: formulario de asistencia, constancias y ajustes del 28 de noviembre"
git push
```

Si es la primera vez, antes conecta el repositorio: `git remote add origin https://github.com/coordformaciondocente-crypto/jfsd2027.git` y usa `git push -u origin main`. Después: **Settings → Pages → main / (root)**. Espera un par de minutos y recarga con Ctrl + F5.

## Paso 5. Probar desde el enlace publicado

1. Las cifras «En vivo» cargan (si dicen «—», revisa que publicaste la nueva versión del script).
2. Selecciona un plantel e inscríbete con un correo de prueba (puede ser Gmail) a uno o más cursos compatibles, incluyendo uno virtual y uno presencial de Puebla. Revisa el correo: **una sola liga de Zoom**, el **aula**, Google Calendar y el `.ics`.
3. **Mi agenda**: consulta con el mismo correo y matrícula, y prueba «Reenviar a mi correo».
4. Formulario de asistencia y constancias: pruébalos únicamente con una actividad de prueba cuya última sesión ya haya concluido y un código de prueba. No cambies fechas de cursos reales para saltarte la validación del cierre.
5. Las cancelaciones del panel se conservan en `Inscripciones canceladas`. El reinicio masivo está deshabilitado de forma predeterminada; no lo habilites ni limpies las hojas históricas para probar.

---

## Reglas de inscripción (ajustes del 28 de noviembre)

- **Cierre automático: 11 de diciembre de 2026, 23:59 h** (`REGISTRATION_CLOSE` en `Code.gs`). Después, el servidor rechaza inscripciones y cambios aunque queden lugares, y el sitio bloquea el formulario. Un cambio de fecha exige publicar versión nueva.
- **Cualquier correo electrónico** es válido (institucional, Gmail, Outlook…).
- **Inscripción existente:** «Ya tengo una inscripción» viene activada por defecto. Con la misma sede y matrícula, las actividades nuevas se suman a las anteriores y el reporte se regenera. Si se desmarca, se reemplaza la selección completa; la persona debe seleccionar todas las actividades que desea conservar.
- **Excel actualizado:** la pestaña «Reporte por participante» en la hoja es la fuente sincronizada; para descargar un `.xlsx` actualizado, usa Archivo → Descargar después del movimiento. No se escribe en un archivo Excel local guardado en un dispositivo.
- Primero se debe elegir una ubicación: Plantel Teocalli (Puebla capital), Plantel Tehuacán o Plantel Tlaxcala. Esa elección revela la agenda y la oferta integradas. Los cursos virtuales se muestran en las tres sedes. Puebla permite inscribirse a sus cursos presenciales verificados, a los compartidos y a la conferencia inaugural (cupo máximo 80); Tlaxcala y Tehuacán permiten inscribirse a los cursos compartidos. Sus propuestas presenciales se intercalan en la agenda y el listado para consulta, pero no se inscriben hasta validar sus cupos.
- El correo de confirmación trae: cursos, fechas, **aula y piso** (presencial) o **una sola liga de Zoom** por curso virtual —aunque tenga varias sesiones— con la aclaración de que sirve para todas, y Google Calendar + `.ics`.
- Los cursos **UVEG en línea** (plataforma) llevan el aviso oficial: matriculación el 4 de enero y fecha límite el 1 de febrero (`PLATFORM_NOTICE` en `Code.gs`).
- Si la persona elige **«Otro»** en división, aparece un recuadro para escribirla.
- **Mínimo de actividades:** se permite inscribirse a partir de un curso o conferencia; se mantienen las validaciones de cupo y traslape.
- **Reporte por participante:** la pestaña «Reporte por participante» se regenera automáticamente después de cada alta, adición, modificación o cancelación de inscripción. Las ediciones manuales en la pestaña «Inscripciones» también la actualizan. Descárgala como Excel desde Archivo → Descargar; el panel conserva una exportación CSV.
- **Ocupación diaria:** el panel muestra docentes nuevos, inscripciones a cursos y ocupación acumulada por fecha de registro, con descarga CSV.

## Formulario de asistencia y constancias

Botón dorado **Formulario de asistencia** en la barra superior y en la portada. Se abre a pantalla completa (con «Regresar a la portada»).

1. **Al cierre de cada curso** se proyecta el QR del curso (panel → Códigos y QR → **QR**). Abre el formulario con el código escrito. El servidor impide el registro antes de que termine la última sesión; la columna **Inicio** del código también puede imponer una hora posterior. En cursos autogestivos, coordinación debe fijar **Inicio** después de validar la conclusión.
2. **Sección 1:** nombre completo, correo, clave administrativa, curso (agrupado por eje), código del QR, plantel (Puebla, Tehuacán, Tlaxcala) y división/área/departamento (con «Otro»).
3. **Sección 2:** tres escalas de 1 a 5 (nivel de aprendizaje, expertiz del facilitador, aplicabilidad), dos de acuerdo/desacuerdo de 5 niveles (comentarios útiles del tutor; cumplió expectativas) y dos preguntas abiertas obligatorias.
4. **Al enviar** aparece la ventana de confirmación y el servidor manda por correo el **comprobante digital con todas las respuestas** y un **código de descarga de 8 caracteres**.
5. Una vez acreditado el curso, la persona descarga su PDF en la sección *Constancias* con **matrícula + código**. `CERT_DOWNLOAD_OPEN = ""` permite la descarga al concluir el flujo de acreditación; si se define una fecha global, la descarga espera hasta esa fecha. Si no encuentra el código, «Reenviar mi código» lo manda al correo registrado.

| Plantilla | Cuándo |
|---|---|
| `constancia.pdf` | Cursos (2 h o de 4 a 12 h) y talleres (3 h), de diciembre y de enero. La palabra «curso/taller» y el mes salen del dato |
| `certificado-ia-agentica.pdf` | «Introducción a la IA agéntica» (Certificado, 9 h) |

**Formato de la constancia** (replica la «constancia bien realizada»): todo el texto variable va centrado sobre la misma columna blanca que «Se otorga la presente» y «Constancia»; «a: Nombre» en una línea (si es muy largo baja de tamaño y pasa a dos); título hasta 2 renglones (3 si es larguísimo); «con una duración de X horas»; lema y fecha «H. Puebla de Z. a 22 de diciembre 2026». No se imprime el renglón «Impartido el…». Folio y QR de verificación quedan en la esquina inferior derecha, lejos de las firmas.

Controles de seguridad:
- **Una sola constancia por matrícula y curso.** Un segundo intento no duplica ni cambia el nombre.
- **Asistencia real:** si pegas la lista en la pestaña **Asistencia** (Curso ID | Matrícula | Nombre), solo esas matrículas registran asistencia en ese curso. Con `REQUIRE_ATTENDANCE_LIST = true` se exige lista para todos.
- La columna **Inscrito en la jornada** marca si la matrícula estaba inscrita en ese curso.
- Seis intentos fallidos de código por matrícula bloquean la descarga 15 minutos.
- Coordinación puede **revocar**, **restablecer** o **corregir el nombre** desde el panel; todo queda en **Historial**.
- **Verificar un folio:** cualquiera escanea el QR del PDF o escribe el folio y ve si es auténtica.

## Espacio de gestión y perfiles (`admin.html`)

Entra desde **Espacio de gestión** en la navegación del sitio, o abre `https://TU_USUARIO.github.io/TU_REPOSITORIO/admin.html`.

- **Visor:** consulta indicadores agregados, sin nombres, correos, matrículas ni acciones de escritura. Configura su clave desde **Jornada UVP → Configurar clave de visor**.
- **Docente:** consulta únicamente su agenda con correo y matrícula desde «Mi agenda»; no accede a información de otras personas.
- **Administrativo:** usa la clave independiente de su plantel; el servidor limita inscritos, constancias, reportes y exportaciones a esa sede.
- **Coordinación general:** usa la clave administrativa y puede consultar las tres sedes. No compartas esta clave.
- Para previsualizar la interfaz sin datos reales, en `localhost` se acepta la clave **12345678910**. Solo muestra datos ficticios y no sirve en el sitio publicado ni abre la hoja.
- Las claves reales se configuran en Apps Script; no las guardes en el código ni en el sitio.

- **Cupos por curso:** inscritos, ocupación y disponibles; CSV de cupos y CSV de **inscritos con todos sus cursos**.
- **Reporte ejecutivo:** ocupación diaria por fecha, exportación CSV e impresión/guardado del resumen como PDF desde el navegador.
- **Semáforo y avisos:** docentes con/sin actividades, ocupación, cursos concluidos y participaciones con asistencia/evaluación pendiente. Son indicadores derivados de la base; el panel no envía alertas externas.
- **Códigos y QR:** activar o desactivar, fechas de inicio y cierre, regenerar un código, imprimir el QR.
- **Constancias:** filtrar, revocar o restablecer, corregir nombres, CSV con todos los datos y respuestas, y **ZIP** con todas las constancias de un curso.
- **Encuesta de satisfacción:** promedio de cada pregunta por curso.
- Las cancelaciones se archivan en `Inscripciones canceladas`. El reinicio de datos solo funciona si administración habilita explícitamente la propiedad de prueba `ALLOW_TEST_RESET=true`; no se usa en producción ni para recuperar la base.

## Ajustes frecuentes

| Quiero… | Dónde |
|---|---|
| Cambiar cursos, horarios, aulas o cupos | El Excel → Paso 1 → pegar `Code.gs` y nueva versión → subir a GitHub |
| Cerrar inscripciones antes | `Code.gs`: `REGISTRATION_OPEN = false`, nueva versión |
| Mover el cierre del 11 de diciembre | `Code.gs`: `REGISTRATION_CLOSE` y, en `herramientas/excel_a_catalogo.py`, `registrationClose` |
| Cambiar la fecha de descarga de constancias | `Code.gs`: `CERT_DOWNLOAD_OPEN` (`""` = al concluir y acreditar el curso) |
| Exigir lista de asistencia | `Code.gs`: `REQUIRE_ATTENDANCE_LIST = true` |
| Cambiar una liga de Zoom | Pestaña **Enlaces Zoom** (no hace falta tocar el sitio) |
| Cambiar fotos del encabezado | `assets/img/fotos/jornada-1..5.jpg` (1600 px de ancho, ~150 KB) |
| Cambiar los pisos del Teocalli | `herramientas/excel_a_catalogo.py` → `teocalli` |
| Teléfono o correo de contacto | `index.html` (busca 266 94 88) y `CONTACT_*` en `Code.gs` |

## Privacidad

- Las ligas de Zoom no se publican en la página; solo viajan por correo a los inscritos. **`Code.gs` las contiene: no lo subas a GitHub.**
- La URL de Apps Script solo escribe filas y devuelve cifras agregadas en el sitio público. El panel exige una clave; el servidor aplica los permisos de cada perfil y solo responde a páginas en `github.io` o `localhost`.
- No publiques la hoja de cálculo: contiene nombres, correos y matrículas.

## Novedades de esta versión (después de pegar el nuevo Code.gs, crea una **nueva versión** de la implementación)

- **Ligas de Zoom en el correo de confirmación:** ahora van dentro del propio Code.gs (bloque `ZOOM_DEFAULT`, generado de las invitaciones). Ya no dependen de la pestaña «Enlaces Zoom», que solo sirve para corregir o agregar ligas.
- **Contador de cupos:** la matrícula se guarda como texto (antes Sheets podía quitar ceros a la izquierda y contar dos veces a la misma persona), los cupos se recalculan justo al escribir y la página ya no acepta una respuesta atrasada sobre una más reciente.
- **Panel (`admin.html`) → pestaña «Inscritos»:** lista dentro del alcance del perfil, **Modificar**, cancelar y archivar, y **Constancia de prueba**. El reinicio está bloqueado por defecto para proteger los registros históricos.
- **Constancias:** el formulario se habilita al concluir cada curso y la descarga se habilita después de acreditar ese curso; no se depende de una fecha global de descarga.
