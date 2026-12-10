/**
 * Jornada de Formación y Superación Docente · UVP — Apps Script (versión 3)
 *
 * Pestañas que crea y usa en la hoja:
 *   Inscripciones            registro de docentes y cursos elegidos
 *   Enlaces Zoom             ligas de cada sesión virtual (pega aquí constancias-PRIVADO/enlaces_zoom.csv)
 *   Envíos Zoom              bitácora de ligas enviadas (no se repiten)
 *   Códigos de constancia    un código por curso (pega aquí constancias-PRIVADO/codigos_constancias.csv)
 *   Asistencia               opcional: Curso ID | Matrícula | Nombre — si un curso tiene lista, solo esas matrículas emiten
 *   Constancias              Formulario de asistencia: registro, valoración, folio y código de descarga de cada constancia
 *   Reporte por participante generado desde el menú (una fila por persona con todos sus cursos)
 *
 * Después de cada cambio: Implementar → Administrar implementaciones → editar → Nueva versión.
 * El bloque OFFERINGS lo regenera herramientas/excel_a_catalogo.py a partir del Excel maestro.
 */

/* ===================== CONFIGURACIÓN ===================== */
const SITE_URL = "https://coordformaciondocente-crypto.github.io/jfsd2027/";   // dirección de GitHub Pages (con / al final); cámbiala si tu repositorio se llama distinto
const CONTACT_EMAIL = "coord.formaciondocente@uvp.mx";
const CONTACT_PHONE = "(222) 266 94 88, ext. 777";
const REGISTRATION_OPEN = true;                              // false = cierra inscripciones antes de tiempo
const REGISTRATION_CLOSE = "2026-12-11T23:59:59-06:00";      // cierre general (Puebla y Tlaxcala): nadie se inscribe después, aunque haya lugares
/* Cierre por plantel. Un plantel que no aparezca aquí usa REGISTRATION_CLOSE.
   Los cursos virtuales son UNO SOLO para las tres sedes: su cupo es compartido aunque cada plantel cierre en otra fecha. */
const REGISTRATION_CLOSE_BY_CAMPUS = {
  "Puebla": "2026-12-11T23:59:59-06:00",
  "Tlaxcala": "2026-12-11T23:59:59-06:00",
  "Tehuacán": "2027-01-19T23:59:59-06:00"
};
const INCLUDE_TLAXCALA_IN_TOTAL = true;                      // suma al contador público a quienes se inscribieron con el formulario presencial de Tlaxcala
const ADMIN_DIGEST_EMAIL = "coord.formaciondocente@uvp.mx";  // destinatario del resumen diario (menú Jornada UVP)
const CERT_OPEN = "";                                        // el QR de cada curso determina cuándo se habilita el formulario
const CERT_CLOSE = "";                                       // vacío = sin cierre del formulario
const CERT_DOWNLOAD_OPEN = "";                               // la constancia queda disponible al acreditar el curso
const REQUIRE_ATTENDANCE_LIST = false;                       // true = solo registran asistencia las matrículas de la pestaña Asistencia
const FOLIO_PREFIX = "JFSD27";
const TZ = "America/Mexico_City";
const STATS_CACHE_SECONDS = 8;
const PLATFORM_NOTICE = "Información importante sobre tu curso en plataforma (UVEG en línea): Te informamos que tu matriculación en la plataforma se realizará el 4 de enero, fecha a partir de la cual podrás iniciar tus actividades. La fecha límite para concluir el curso satisfactoriamente es el 1 de febrero. Te pedimos tomar las previsiones necesarias para completar todos los módulos dentro de este periodo, ya que una vez cerrada la plataforma no habrá prórroga.";

/* ===================== HOJAS ===================== */
const SHEET_NAME = "Inscripciones";
const HEADERS = [
  "Fecha de registro", "Folio", "Nombre completo", "Correo", "Plantel",
  "División o área", "Tipo de personal", "Nivel académico", "Nivel de posgrado",
  "Programa(s)", "Antigüedad UVP", "Matrícula docente o administrativa",
  "Cursos (IDs JSON)", "Consentimiento de privacidad",
  "Cursos inscritos (detalle)", "Total de cursos", "Última actualización"
];
const LOG_SHEET = "Bitácora de cambios";
const LOG_HEADERS = ["Fecha", "Acción", "Origen", "Matrícula", "Nombre", "Plantel", "Cursos antes", "Cursos después", "Detalle"];
const TLAX_SHEET = "Tlaxcala presencial";
const TLAX_HEADERS = ["Nombre completo", "Correo", "Turno", "Grupo", "Horario", "Participación", "Ejes", "Licenciaturas", "Antigüedad UVP", "Marca temporal", "Nota de coordinación"];
const REMINDER_LOG_SHEET = "Envíos recordatorios";
const OLD_HEADER_NAMES = { 11: "Clave docente o administrativa", 12: "Sesiones (IDs JSON)" };
const CODES_SHEET = "Códigos de constancia";
const CODES_HEADERS = ["Código", "Curso ID", "Curso o taller", "Fecha", "Horario", "Horas", "Clasificación", "Inicio", "Cierre", "Activo"];
const ZOOM_SHEET = "Enlaces Zoom";
const ZOOM_HEADERS = ["Curso ID", "Fecha", "Horario", "Curso", "Enlace de Zoom", "ID de reunión", "Código de acceso", "Sala"];
const ZOOM_LOG_SHEET = "Envíos Zoom";
const ATT_SHEET = "Asistencia";
const CERT_SHEET = "Constancias";
const CERT_HEADERS = [
  "Fecha de registro", "Folio", "Nombre completo", "Matrícula", "Código", "Curso ID", "Curso o taller",
  "Fecha(s) de impartición", "Horario", "Horas", "Clasificación", "Plantilla", "Estatus", "Fecha de emisión",
  "Inscrito en la jornada", "R1 Nivel de aprendizaje (1-5)", "R2 Expertiz del facilitador (1-5)",
  "R3 Aplicabilidad en la práctica educativa (1-5)", "R4 El tutor proporcionó comentarios útiles",
  "R5 El curso cumplió con mis expectativas", "Aprendizaje clave y cómo lo aplicará", "Cursos o talleres que le gustaría recibir",
  "Descargas", "Última descarga", "Historial", "Correo", "Plantel", "División, área o departamento",
  "Código de descarga", "Comprobante enviado"
];
const C = { fecha: 0, folio: 1, nombre: 2, matricula: 3, codigo: 4, cursoId: 5, curso: 6, fechas: 7, horario: 8, horas: 9,
  tipo: 10, plantilla: 11, estatus: 12, emision: 13, inscrito: 14, r1: 15, r2: 16, r3: 17, r4: 18, r5: 19, aprendizaje: 20,
  sugeridos: 21, descargas: 22, ultima: 23, historial: 24, correo: 25, plantel: 26, division: 27, codigoDescarga: 28, comprobante: 29 };
const CERT_OK = "Emitida";
const CERT_REVOKED = "Revocada";
const LIKERT = ["Totalmente de acuerdo", "De acuerdo", "Ni de acuerdo ni en desacuerdo", "En desacuerdo", "Totalmente en desacuerdo"];
const SURVEY_LABELS = ["Nivel de aprendizaje", "Expertiz del facilitador", "Aplicabilidad en la práctica educativa", "Comentarios útiles del tutor", "El curso cumplió mis expectativas"];

/* Oferta: [id, título, cupo, horas, tipo, modalidad, sesiones, ID anterior, planteles]
   Un curso con varias fechas es UNA inscripción con UN solo cupo. */
const OFFERINGS = [
  ["VIRTUAL-D3V", "Diseño de instrumentos de evaluación en la era digital, innovación y eficiencia con IA", 90, 2.0, "Curso", "Virtual", [["2026-12-21", "09:00", "11:00", "Virtual", "Zoom"]], "D3V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-B4V", "Estrategias de ciberseguridad y protección de la información en entornos educativos", 40, 2.0, "Curso", "Presencial", [["2026-12-21", "15:00", "17:00", "Presencial", "Aula 6004 · Teocalli"]], "B4V", ["Puebla"]],
  ["PUEBLA-PS9P", "¿Cómo ayudar a que el estudiante gestione sus emociones durante la clase desde una perspectiva académica?", 40, 2.0, "Curso", "Presencial", [["2026-12-21", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]], "PS9P", ["Puebla"]],
  ["VIRTUAL-D1V", "Momentos Clave: Estructurando la evaluación en el aula y estrategias de retroalimentación efectiva", 90, 2.0, "Curso", "Virtual", [["2026-12-22", "12:00", "14:00", "Virtual", "Zoom"]], "D1V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-P1V", "Diseño y estructuración de secuencias didacticas", 90, 2.0, "Curso", "Virtual", [["2026-12-23", "15:00", "17:00", "Virtual", "Zoom"]], "P1V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-P11P", "Empoderamiento y autoridad asertiva en el aula", 40, 2.0, "Curso", "Presencial", [["2026-12-28", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]], "P11P", ["Puebla"]],
  ["PUEBLA-D2P", "Pausas activas y técnicas de mindfulness o atención plena en el aula", 40, 2.0, "Curso", "Presencial", [["2026-12-28", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]], "D2P", ["Puebla"]],
  ["PUEBLA-PS10P", "Primeros Auxilios Psicológicos y Gestión de Crisis en el Aula", 40, 2.0, "Curso", "Presencial", [["2026-12-29", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]], "PS10P", ["Puebla"]],
  ["VIRTUAL-F1V", "Divulgación científica: el conocimiento más allá del aula", 90, 2.0, "Curso", "Virtual", [["2026-12-30", "09:00", "11:00", "Virtual", "Zoom"]], "F1V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-CONFERENCIA-INAUGURAL", "Conferencia inaugural de la Jornada de Formación y Superación Docente", 80, 2, "Conferencia", "Presencial", [["2027-01-04", "10:00", "12:00", "Presencial", "Salón Ágora · Teocalli"]], "PUEBLA-CONFERENCIA-INAUGURAL", ["Puebla"]],
  ["VIRTUAL-F2V", "La ética del cuidado en la docencia, humanizando la educación desde la empatía y la coresponsabilidad", 90, 2.0, "Curso", "Virtual", [["2027-01-04", "12:00", "14:00", "Virtual", "Zoom"]], "F2V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-E2V", "Aprende a usar Power BI", 20, 8.0, "Curso", "Presencial", [["2027-01-04", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"], ["2027-01-06", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"], ["2027-01-11", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"], ["2027-01-13", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"]], "E2V", ["Puebla"]],
  ["PUEBLA-P10P", "Metodologías activas en la educación superior: aprendizaje basado en retos, investigación y servicio", 40, 3.0, "Taller", "Presencial", [["2027-01-04", "15:00", "18:00", "Presencial", "Aula 6004 · Teocalli"]], "P10P", ["Puebla"]],
  ["PUEBLA-PS11P", "Salud mental y bienestar digital en el docente: ansiedad, atención y uso de pantallas", 40, 2.0, "Curso", "Presencial", [["2027-01-04", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]], "PS11P", ["Puebla"]],
  ["PUEBLA-P6P", "Arte-terapia en el aula: creatividad, expresión y bienestar", 20, 3.0, "Taller", "Presencial", [["2027-01-05", "09:00", "12:00", "Presencial", "Ágora · Teocalli"]], "P6P", ["Puebla"]],
  ["PUEBLA-T2P", "Introducción a la IA agéntica", 15, 9.0, "Certificado", "Presencial", [["2027-01-05", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"], ["2027-01-07", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"], ["2027-01-12", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"]], "T2P", ["Puebla"]],
  ["PUEBLA-D4P", "Proyectos formativos y retroalimentación efectiva", 40, 2.0, "Curso", "Presencial", [["2027-01-05", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]], "D4P", ["Puebla"]],
  ["PUEBLA-T6P", "Realidad extendida y simulación inmersiva en el aula", 40, 3.0, "Curso", "Presencial", [["2027-01-05", "09:00", "12:00", "Presencial", "Laboratorio de Cómputo 1 · Teocalli"]], "T6P", ["Puebla"]],
  ["VIRTUAL-F3V", "Dilemas éticos que viven los docentes, diálogos reflexivos para concretar criterios para tomar decisiones", 90, 2.0, "Curso", "Virtual", [["2027-01-05", "12:00", "14:00", "Virtual", "Zoom"]], "F3V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-T1P", "Tecnología para educar, manejo básico de equipos y proyectores", 40, 2.0, "Curso", "Presencial", [["2027-01-05", "15:00", "17:00", "Presencial", "Aula 6103 · Teocalli"]], "T1P", ["Puebla"]],
  ["VIRTUAL-E6P", "Búsqueda Bibliográfica y Curaduría de Literatura Científica Asistida por IA", 70, 2.0, "Curso", "Virtual", [["2027-01-06", "09:00", "11:00", "Virtual", "Zoom"]], "E6P", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-E7P", "Evaluación por niveles de conocimiento y desempeño", 40, 2.0, "Curso", "Presencial", [["2027-01-06", "09:00", "11:00", "Presencial", "Aula 6005 · Teocalli"]], "E7P", ["Puebla"]],
  ["PUEBLA-E5P", "Pensamiento Analítico y Lógico", 40, 2.0, "Curso", "Presencial", [["2027-01-06", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]], "E5P", ["Puebla"]],
  ["VIRTUAL-F4V", "Filosofía y educación en México, voces y reflexiones de nuestros autores", 90, 2.0, "Curso", "Virtual", [["2027-01-06", "12:00", "14:00", "Virtual", "Zoom"]], "F4V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-P2V", "Diseño Universal del Aprendizaje (DUA).", 90, 2.0, "Curso", "Virtual", [["2027-01-07", "09:00", "11:00", "Virtual", "Zoom"]], "P2V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-D5P", "Estrategias didácticas para motivar al estudiante universitario", 40, 2.0, "Curso", "Presencial", [["2027-01-07", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]], "D5P", ["Puebla"]],
  ["VIRTUAL-P5V", "Diseño de instrumentos inclusivos y retroalimentación efectiva", 90, 2.0, "Curso", "Virtual", [["2027-01-07", "12:00", "14:00", "Virtual", "Zoom"]], "P5V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-G1V", "Protocolos de atención ante situaciones de género, violencia o discriminación de la UVP", 90, 2.0, "Curso", "Virtual", [["2027-01-07", "12:00", "14:00", "Virtual", "Zoom"]], "G1V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-E8V", "Bioinformática aplicada a las ciencias biomédicas", 90, 4.0, "Curso", "Virtual", [["2027-01-07", "15:00", "17:00", "Virtual", "Zoom"], ["2027-01-14", "15:00", "17:00", "Virtual", "Zoom"]], "E8V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-F5V", "El Método trascendental y su aplicación en un aula hologramática", 90, 2.0, "Curso", "Virtual", [["2027-01-07", "15:00", "17:00", "Virtual", "Zoom"]], "F5V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-T5V", "Gamificación en la educación: recomendaciones para introducirla en el aula", 90, 2.0, "Curso", "Virtual", [["2027-01-08", "09:00", "11:00", "Virtual", "Zoom"]], "T5V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-F8P", "Humanismo y formación integral: el sentido de educar en la universidad", 40, 2.0, "Curso", "Presencial", [["2027-01-08", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]], "F8P", ["Puebla"]],
  ["PUEBLA-PS6P", "Laboratorio de soluciones: técnicas para manejar conflictos en el aula", 40, 2.0, "Curso", "Presencial", [["2027-01-08", "09:00", "11:00", "Presencial", "Aula 6004 · Teocalli"]], "PS6P", ["Puebla"]],
  ["VIRTUAL-P3V", "Retos y posibilidades del DUA en los materiales digitales", 90, 2.0, "Curso", "Virtual", [["2027-01-08", "12:00", "14:00", "Virtual", "Zoom"]], "P3V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-T3P", "Conoce la nueva plataforma UVP Online", 40, 2.0, "Curso", "Presencial", [["2027-01-08", "15:00", "17:00", "Presencial", "Laboratorio de Cómputo 1 · Teocalli"]], "T3P", ["Puebla"]],
  ["PUEBLA-SO5P", "Prevención de la discriminación y promoción de la inclusión en el aula universitaria", 40, 2.0, "Curso", "Presencial", [["2027-01-08", "15:00", "17:00", "Presencial", "Aula 6104 · Teocalli"]], "SO5P", ["Puebla"]],
  ["PUEBLA-SO3P", "Prevención del Burnout y Autocuidado: Reflexión entre Pares y Salud Ocupacional Docente", 40, 2.0, "Curso", "Presencial", [["2027-01-08", "15:00", "17:00", "Presencial", "Aula 6103 · Teocalli"]], "SO3P", ["Puebla"]],
  ["PUEBLA-PS4P", "Neurociencia del aprendizaje y neuronas espejo: aplicaciones en la enseñanza universitaria.", 40, 3.0, "Taller", "Presencial", [["2027-01-11", "09:00", "12:00", "Presencial", "Aula 6004 · Teocalli"]], "PS4P", ["Puebla"]],
  ["PUEBLA-F6P", "Repensar la enseñanza universitaria: hacia experiencias de aprendizaje significativo.", 40, 2.0, "Curso", "Presencial", [["2027-01-11", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]], "F6P", ["Puebla"]],
  ["VIRTUAL-T7V", "Workspace, gestión de Aulas Virtuales y seguimiento del Aprendizaje", 90, 2.0, "Curso", "Virtual", [["2027-01-11", "12:00", "14:00", "Virtual", "Zoom"]], "T7V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-PS2V", "Estrategias para disminuir las Barreras de Aprendizaje y Participación en la universidad", 90, 2.0, "Curso", "Virtual", [["2027-01-11", "15:00", "17:00", "Virtual", "Zoom"]], "PS2V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-SO2V", "Pedagogía de la esperanza, repensando la docencia desde otra mirada.", 90, 2.0, "Curso", "Virtual", [["2027-01-11", "15:00", "17:00", "Virtual", "Zoom"]], "SO2V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-E3V", "Terapias alternativas para especies de grande porte", 90, 3.0, "Curso", "Virtual", [["2027-01-11", "15:00", "18:00", "Virtual", "Zoom"]], "E3V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-PS5P", "Incognita, ¿mi enseñanza docente es un ejemplo para mis estudiantes?", 40, 2.0, "Taller", "Presencial", [["2027-01-12", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]], "PS5P", ["Puebla"]],
  ["VIRTUAL-PS3V", "Más allá de la etiqueta, comprendiendo a las personas neurodivergentes en el aula", 90, 2.0, "Curso", "Virtual", [["2027-01-12", "09:00", "11:00", "Virtual", "Zoom"]], "PS3V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-SO1V", "Introducción a los DH y perspectiva de género para su aplicación en los espacios universitarios", 90, 2.0, "Curso", "Virtual", [["2027-01-12", "12:00", "14:00", "Virtual", "Zoom"]], "SO1V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-P4P", "Aprendizaje basado en juegos, rol y narrativa: escape rooms, simulaciones y juegos de mesa educativos", 40, 3.0, "Taller", "Presencial", [["2027-01-12", "15:00", "18:00", "Presencial", "Ágora · Teocalli"]], "P4P", ["Puebla"]],
  ["PUEBLA-T4P", "Diseñar con IA, no con prompts: taller de producción de materiales de clase", 40, 3.0, "Taller", "Presencial", [["2027-01-12", "15:00", "18:00", "Presencial", "Laboratorio de Cómputo 1 · Teocalli"]], "T4P", ["Puebla"]],
  ["VIRTUAL-PS7V", "La aplicación de los principios Montessori en educación superior", 90, 2.0, "Curso", "Virtual", [["2027-01-13", "09:00", "11:00", "Virtual", "Zoom"]], "PS7V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-F7P", "¿Realmente promovemos el pensamiento crítico? La pregunta como estrategia para promover el pensamiento crítico.", 40, 3.0, "Taller", "Presencial", [["2027-01-13", "09:00", "12:00", "Presencial", "Aula 6003 · Teocalli"]], "F7P", ["Puebla"]],
  ["VIRTUAL-TP11V", "Conoce la nueva plataforma UVP Online", 90, 2.0, "Curso", "Virtual", [["2027-01-13", "12:00", "14:00", "Virtual", "Zoom"]], "TP11V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-E4V", "Diseño de casos clínicos para la enseñanza de Nutrición", 90, 3.0, "Curso", "Virtual", [["2027-01-13", "15:00", "18:00", "Virtual", "Zoom"]], "E4V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-P9P", "Estrategias para la enseñanza y el aprendizaje en el área de la salud", 40, 2.0, "Curso", "Presencial", [["2027-01-14", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]], "P9P", ["Puebla"]],
  ["PUEBLA-T10P", "Programación Asistida con IA", 15, 3.0, "Curso", "Presencial", [["2027-01-14", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"]], "T10P", ["Puebla"]],
  ["PUEBLA-P7P", "Teatro aplicado e improvisación para la docencia: voz, escucha y presencia", 20, 3.0, "Taller", "Presencial", [["2027-01-14", "15:00", "18:00", "Presencial", "Ágora · Teocalli"]], "P7P", ["Puebla"]],
  ["VIRTUAL-D6V", "El uso responsable de la IA en estudiantes", 90, 2.0, "Curso", "Virtual", [["2027-01-15", "09:00", "11:00", "Virtual", "Zoom"]], "D6V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-P8P", "Metodologías activas para grupos numerosos", 40, 3.0, "Taller", "Presencial", [["2027-01-15", "09:00", "12:00", "Presencial", "Aula 6003 · Teocalli"]], "P8P", ["Puebla"]],
  ["PUEBLA-TA2P", "Narrativa de ideas y argumentos", 40, 3.0, "Curso", "Presencial", [["2027-01-15", "09:00", "12:00", "Presencial", "Aula 6004 · Teocalli"]], "TA2P", ["Puebla"]],
  ["VIRTUAL-PS8V", "Inteligencia emocional y autorregulación en la práctica docente", 90, 2.0, "Curso", "Virtual", [["2027-01-15", "12:00", "14:00", "Virtual", "Zoom"]], "PS8V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-G2V", "Protocolos de seguridad y actuación ante emergencias de la UVP", 90, 2.0, "Curso", "Virtual", [["2027-01-15", "12:00", "14:00", "Virtual", "Zoom"]], "G2V", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["PUEBLA-D7P", "Enfoque de competencias en el proceso enseñanza-aprendizaje", 40, 2.0, "Curso", "Presencial", [["2027-01-15", "15:00", "17:00", "Presencial", "Aula 6105 · Teocalli"]], "D7P", ["Puebla"]],
  ["PUEBLA-TA1P", "Genially en Acción micrositios e Imágenes Interactivas", 40, 2.0, "Curso", "Presencial", [["2027-01-15", "15:00", "17:00", "Presencial", "Aula 6104 · Teocalli"]], "TA1P", ["Puebla"]],
  ["VIRTUAL-B1O", "Certificado Tlamatini", 50, 0, "Curso", "Online (plataforma)", [], "B1O", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["VIRTUAL-T5P", "Estrategias para evitar el IAgiarismo", 50, 3.0, "Curso", "Online (plataforma)", [], "T5P", ["Puebla", "Tlaxcala", "Tehuacán"]],
  ["TEHUACAN-001", "Metodologías activas en la educación superior: aprendizaje basado en retos, investigación y servicio", 50, 4.0, "Taller", "Presencial", [["2027-01-20", "09:00", "13:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN001", ["Tehuacán"]],
  ["TEHUACAN-002", "Proyectos formativos y retroalimentación efectiva", 50, 2.0, "Curso", "Presencial", [["2027-01-20", "15:00", "17:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN002", ["Tehuacán"]],
  ["TEHUACAN-003", "Diseño de instrumentos inclusivos y retroalimentación efectiva", 50, 2.0, "Curso", "Presencial", [["2027-01-20", "17:20", "19:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN003", ["Tehuacán"]],
  ["TEHUACAN-004", "Neurociencia del aprendizaje y neuronas espejo: aplicaciones en la enseñanza universitaria", 50, 4.0, "Taller", "Presencial", [["2027-01-21", "09:00", "13:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN004", ["Tehuacán"]],
  ["TEHUACAN-005", "Primeros Auxilios Psicológicos y Gestión de Crisis en el Aula", 50, 2.0, "Curso", "Presencial", [["2027-01-21", "15:00", "17:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN005", ["Tehuacán"]],
  ["TEHUACAN-006", "Laboratorio de soluciones: técnicas para manejar conflictos en el aula", 50, 2.0, "Curso", "Presencial", [["2027-01-21", "17:20", "19:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN006", ["Tehuacán"]],
  ["TEHUACAN-007", "Conoce la nueva plataforma UVP Online", 40, 2.0, "Curso", "Presencial", [["2027-01-22", "09:00", "11:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN007", ["Tehuacán"]],
  ["TEHUACAN-008", "Generación de materiales educativos con IA", 40, 2.0, "Curso", "Presencial", [["2027-01-22", "11:20", "13:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN008", ["Tehuacán"]],
  ["TEHUACAN-009", "Humanismo y formación integral: el sentido de educar en la universidad", 50, 4.0, "Curso", "Presencial", [["2027-01-22", "15:00", "19:00", "Presencial", "Plantel Tehuacán"]], "TEHUACAN009", ["Tehuacán"]]
];

const LEGACY_COURSE_IDS = {};
OFFERINGS.forEach(function (r) { if (r[7]) LEGACY_COURSE_IDS[r[7]] = r[0]; });
function canonicalCourseId(value) {
  const id = String(value == null ? "" : value).trim();
  return LEGACY_COURSE_IDS[id] || id;
}

/* Ligas de Zoom incluidas aquí (las genera herramientas/excel_a_catalogo.py desde las invitaciones). La pestaña «Enlaces Zoom» puede corregirlas o completarlas. */
const ZOOM_DEFAULT = [
  ["VIRTUAL-D1V", "2026-12-22", "https://zoom.us/j/97834066476", "97834066476", "", "Sala 1"],
  ["VIRTUAL-D6V", "2027-01-15", "https://zoom.us/j/94725856796", "94725856796", "", "Sala 1"],
  ["VIRTUAL-PS7V", "2027-01-13", "https://zoom.us/j/94838364487", "94838364487", "", "Sala 1"],
  ["VIRTUAL-P1V", "2026-12-23", "https://zoom.us/j/97194558750", "97194558750", "", "Sala 1"],
  ["VIRTUAL-P2V", "2027-01-07", "https://zoom.us/j/97685365019", "97685365019", "", "Sala 1"],
  ["VIRTUAL-P3V", "2027-01-08", "https://zoom.us/j/97553125710", "97553125710", "", "Sala 1"],
  ["VIRTUAL-P5V", "2027-01-07", "https://zoom.us/j/94013803556", "94013803556", "", "Sala 2"],
  ["VIRTUAL-PS2V", "2027-01-11", "https://zoom.us/j/8728975902?omn=99976236011", "8728975902", "", "Sala 3"],
  ["VIRTUAL-PS3V", "2027-01-12", "https://zoom.us/j/97791735860", "97791735860", "", "Sala 1"],
  ["VIRTUAL-PS8V", "2027-01-15", "https://zoom.us/j/99407935484", "99407935484", "", "Sala 2"],
  ["VIRTUAL-F1V", "2026-12-30", "https://zoom.us/j/93430511245", "93430511245", "", "Sala 1"],
  ["VIRTUAL-F2V", "2027-01-04", "https://zoom.us/j/93338209018", "93338209018", "", "Sala 2"],
  ["VIRTUAL-F3V", "2027-01-05", "https://zoom.us/j/93295286236", "93295286236", "", "Sala 2"],
  ["VIRTUAL-F4V", "2027-01-06", "https://zoom.us/j/92866229538", "92866229538", "", "Sala 1"],
  ["VIRTUAL-F5V", "2027-01-07", "https://zoom.us/j/8728975902?omn=91752150752", "8728975902", "", "Sala 3"],
  ["VIRTUAL-D3V", "2026-12-21", "https://zoom.us/j/98403319296", "98403319296", "", "Sala 1"],
  ["VIRTUAL-TP11V", "2027-01-13", "https://zoom.us/j/96167040403", "96167040403", "", "Sala 1"],
  ["VIRTUAL-T5V", "2027-01-08", "https://zoom.us/j/93405333781", "93405333781", "", "Sala 2"],
  ["VIRTUAL-T7V", "2027-01-11", "https://zoom.us/j/99824969849", "99824969849", "", "Sala 1"],
  ["VIRTUAL-SO1V", "2027-01-12", "https://zoom.us/j/96224354861", "96224354861", "", "Sala 2"],
  ["VIRTUAL-SO2V", "2027-01-11", "https://zoom.us/j/95328460792", "95328460792", "", "Sala 1"],
  ["VIRTUAL-G1V", "2027-01-07", "https://zoom.us/j/96467133168", "96467133168", "", "Sala 1"],
  ["VIRTUAL-G2V", "2027-01-15", "https://zoom.us/j/96550169230", "96550169230", "", "Sala 1"],
  ["VIRTUAL-E3V", "2027-01-11", "https://zoom.us/j/97616545869", "97616545869", "", "Sala 2"],
  ["VIRTUAL-E4V", "2027-01-13", "https://zoom.us/j/96087135658", "96087135658", "", "Sala 2"],
  ["VIRTUAL-E8V", "2027-01-07", "https://zoom.us/j/95746685520?pwd=a9bOto2IeL7OqkS1tZJHCbQb4wbMbg.1", "95746685520", "265598", "Sala 2"],
  ["VIRTUAL-E8V", "2027-01-14", "https://zoom.us/j/95746685520?pwd=a9bOto2IeL7OqkS1tZJHCbQb4wbMbg.1", "95746685520", "265598", "Sala 2"],
  ["VIRTUAL-E6P", "2027-01-06", "https://zoom.us/j/93224746111", "93224746111", "", "Sala 1"]
];

/* ===================== ENTRADAS WEB ===================== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || "");
  if (!/^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback)) {
    return ContentService.createTextOutput("Callback JSONP inválido.").setMimeType(ContentService.MimeType.TEXT);
  }
  let data;
  try {
    const action = String(p.action || "stats");
    if (action === "config") data = getPublicConfig();
    else if (action === "codigo") data = checkCourseCode(p.curso, p.codigo);
    else if (action === "verificar") data = verifyFolio(p.folio);
    else data = getPublicStats();
  } catch (error) {
    console.error("Consulta fallida: " + error.message);
    data = { ok: false, message: "Servicio no disponible en este momento." };
  }
  return ContentService.createTextOutput(callback + "(" + JSON.stringify(data) + ");")
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e) {
  let payload = {};
  try {
    if (!e || !e.parameter || !e.parameter.payload) throw new Error("No se recibieron los datos del formulario.");
    payload = JSON.parse(e.parameter.payload);
    let result;
    if (payload.kind === "constancia") result = issueCertificate(payload);
    else if (payload.kind === "redescarga") result = redownloadCertificate(payload);
    else if (payload.kind === "miAgenda") result = myAgenda(payload);
    else if (payload.kind === "tlaxcala") result = tlaxcalaLookup(payload);
    else if (payload.kind === "admin") result = handleAdmin(payload);
    else result = saveRegistration(payload);
    return responsePage(result, payload.origin);
  } catch (error) {
    console.error("Solicitud fallida: " + error.message);
    return responsePage({ type: resultType(payload.kind), requestId: payload.requestId || "", ok: false,
      message: error.message || "No fue posible completar la solicitud." }, payload.origin);
  }
}

function resultType(kind) {
  if (kind === "admin") return "uvp-admin-result";
  if (kind === "constancia" || kind === "redescarga") return "uvp-constancia-result";
  if (kind === "miAgenda" || kind === "tlaxcala") return "uvp-agenda-result";
  return "uvp-registration-result";
}

/* La respuesta viaja al sitio por postMessage; window.top alcanza la página aunque Google la envuelva en otro iframe. */
function responsePage(result, origin) {
  result.type = result.type || "uvp-registration-result";
  const target = isAllowedOrigin(origin) ? origin : "*";
  if (target === "*" && result.type !== "uvp-registration-result") {
    result = { type: result.type, requestId: result.requestId, ok: false, message: "Abre el sitio desde su dirección publicada." };
  }
  const serialized = JSON.stringify(result).replace(/</g, "\\u003c");
  const html = '<!doctype html><meta charset="utf-8"><script>(window.top||window.parent).postMessage(' +
    serialized + ', ' + JSON.stringify(target) + ');</script>';
  return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function isAllowedOrigin(origin) {
  const o = String(origin || "");
  return /^https:\/\/[a-z0-9-]+\.github\.io$/i.test(o) || /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/.test(o) ||
    (SITE_URL.indexOf("http") === 0 && o.length > 8 && SITE_URL.indexOf(o) === 0);
}

function getPublicConfig() {
  const now = new Date();
  const porPlantel = {};
  ["Puebla", "Tlaxcala", "Tehuacán"].forEach(function (c) { porPlantel[c] = { abierta: isRegistrationOpen(now, c), cierre: registrationCloseFor(c) }; });
  return { ok: true, inscripciones: isRegistrationOpen(now), cierreInscripciones: REGISTRATION_CLOSE, inscripcionesPorPlantel: porPlantel,
    constancias: isCertificateWindowOpen(now), apertura: CERT_OPEN, cierre: CERT_CLOSE, descarga: isDownloadOpen(now), descargaDesde: CERT_DOWNLOAD_OPEN };
}

function registrationCloseFor(campus) {
  if (campus) {
    const k = Object.keys(REGISTRATION_CLOSE_BY_CAMPUS).filter(function (c) { return campusKey(c) === campusKey(campus); })[0];
    if (k) return REGISTRATION_CLOSE_BY_CAMPUS[k];
  }
  return REGISTRATION_CLOSE;
}

/* Sin plantel: abierta si al menos una sede sigue abierta (el sitio público decide por sede). */
function isRegistrationOpen(now, campus) {
  if (!REGISTRATION_OPEN) return false;
  const open = function (close) { return !(close && now.getTime() > new Date(close).getTime()); };
  if (campus) return open(registrationCloseFor(campus));
  return open(REGISTRATION_CLOSE) || Object.keys(REGISTRATION_CLOSE_BY_CAMPUS).some(function (c) { return open(REGISTRATION_CLOSE_BY_CAMPUS[c]); });
}

/* Un curso ya iniciado no admite inscripciones nuevas (quien ya lo tenía lo conserva). */
function courseStarted(course, now) {
  if (!course || !course.meetings.length) return false;
  const first = course.meetings.reduce(function (a, b) { return (a.date + a.start) < (b.date + b.start) ? a : b; });
  return new Date(first.date + "T" + first.start + ":00-06:00").getTime() <= now.getTime();
}

function isDownloadOpen(now) {
  return !CERT_DOWNLOAD_OPEN || now.getTime() >= new Date(CERT_DOWNLOAD_OPEN).getTime();
}

/* ===================== MENÚ DE LA HOJA ===================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Jornada UVP")
    .addItem("Configurar clave del panel administrativo", "configurarClaveAdmin")
    .addItem("Configurar claves de coordinación por plantel", "configurarClavesCoordinacion")
    .addItem("Configurar clave de visor", "configurarClaveVisor")
    .addSeparator()
    .addItem("Crear códigos para cursos sin código", "generarCodigosFaltantes")
    .addItem("Escribir enlaces QR de cada código", "escribirEnlacesQR")
    .addSeparator()
    .addItem("Reporte: cursos inscritos por participante", "generarReporteInscritos")
    .addSeparator()
    .addItem("Enviar enlaces de Zoom pendientes", "enviarEnlacesZoom")
    .addItem("Activar envío diario de enlaces de Zoom (7:00)", "activarEnvioDiarioZoom")
    .addItem("Activar recordatorio del día anterior (17:00)", "activarRecordatorios")
    .addSeparator()
    .addItem("Crear respaldo de la hoja ahora", "crearRespaldo")
    .addItem("Activar respaldo diario (23:00)", "activarRespaldoDiario")
    .addItem("Activar resumen diario por correo (20:00)", "activarResumenDiario")
    .addToUi();
}

function authorizeServices() {
  getRegistrationSheet();
  getCodesSheet();
  getZoomSheet();
  getZoomLog();
  getAttendanceSheet();
  getCertificateSheet();
  getLogSheet();
  getTlaxcalaSheet();
  DriveApp.getRootFolder();
  MailApp.getRemainingDailyQuota();
  ScriptApp.getProjectTriggers();
  const me = Session.getEffectiveUser().getEmail();
  if (me && me.toLowerCase() !== CONTACT_EMAIL.toLowerCase()) {
    console.warn("Los correos saldrán desde " + me + ". Para que salgan desde " + CONTACT_EMAIL + ", publica el script con esa cuenta.");
  }
  console.log("Listo. Cursos en OFFERINGS: " + OFFERINGS.length);
}

function configurarClaveAdmin() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("Clave del panel administrativo", "Escribe una clave de al menos 10 caracteres. No la compartas; configura claves separadas para cada coordinación.", ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  if (key.length < 10) { ui.alert("La clave debe tener al menos 10 caracteres."); return; }
  const coordinatorHashes = JSON.parse(PropertiesService.getScriptProperties().getProperty("COORDINATOR_KEY_HASHES") || "{}");
  if (Object.keys(coordinatorHashes).some(function (campus) { return coordinatorHashes[campus] === hashCoordinatorKey(key); })) {
    ui.alert("La clave administrativa debe ser distinta de todas las claves de coordinación.");
    return;
  }
  PropertiesService.getScriptProperties().setProperty("ADMIN_KEY", key);
  ui.alert("Clave guardada. Úsala para entrar a admin.html en el sitio publicado.");
}

function configurarClavesCoordinacion() {
  const ui = SpreadsheetApp.getUi();
  const campuses = ["Puebla", "Tlaxcala", "Tehuacán"];
  const hashes = {};
  const seen = {};
  const adminKey = PropertiesService.getScriptProperties().getProperty("ADMIN_KEY") || "";
  for (let i = 0; i < campuses.length; i++) {
    const campus = campuses[i];
    const result = ui.prompt("Clave de coordinación · " + campus,
      "Escribe una clave de al menos 10 caracteres. Déjala vacía para desactivar el acceso de este plantel.", ui.ButtonSet.OK_CANCEL);
    if (result.getSelectedButton() !== ui.Button.OK) return;
    const key = result.getResponseText().trim();
    if (!key) continue;
    if (key.length < 10) { ui.alert("La clave debe tener al menos 10 caracteres."); return; }
    if (key === adminKey || seen[key]) { ui.alert("Cada plantel necesita una clave distinta de la clave administrativa y de las otras sedes."); return; }
    seen[key] = true;
    hashes[campus] = hashCoordinatorKey(key);
  }
  PropertiesService.getScriptProperties().setProperty("COORDINATOR_KEY_HASHES", JSON.stringify(hashes));
  ui.alert("Accesos de coordinación guardados. Comparte cada clave solo con la coordinación de su plantel.");
}

function configurarClaveVisor() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("Clave del perfil visor", "El visor solo puede consultar indicadores agregados; no verá datos personales ni podrá modificar registros. Escribe una clave de al menos 10 caracteres.", ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  if (key.length < 10) { ui.alert("La clave debe tener al menos 10 caracteres."); return; }
  const properties = PropertiesService.getScriptProperties();
  const adminKey = properties.getProperty("ADMIN_KEY") || "";
  const coordinatorHashes = JSON.parse(properties.getProperty("COORDINATOR_KEY_HASHES") || "{}");
  if (key === adminKey || Object.keys(coordinatorHashes).some(function (campus) {
    return coordinatorHashes[campus] === hashCoordinatorKey(key);
  })) {
    ui.alert("La clave de visor debe ser distinta de las claves administrativas y de coordinación.");
    return;
  }
  properties.setProperty("VIEWER_KEY_HASH", hashCoordinatorKey(key));
  ui.alert("Clave de visor guardada. Solo tendrá acceso de lectura a los indicadores agregados.");
}

function hashCoordinatorKey(key) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(key), Utilities.Charset.UTF_8));
}

/* ===================== OFERTA ===================== */
function getCourseMap() {
  const map = {};
  OFFERINGS.forEach(function (r) {
    map[r[0]] = { id: r[0], title: r[1], capacity: Number(r[2]), hours: Number(r[3]), type: r[4], modality: r[5],
      availableCampuses: Array.isArray(r[8]) ? r[8] : (r[5] === "Presencial" ? ["Puebla"] : ["Puebla", "Tlaxcala", "Tehuacán"]),
      meetings: (r[6] || []).map(function (m) { return { date: m[0], start: m[1], end: m[2], modality: m[3], room: m[4] }; }) };
  });
  return map;
}

function campusKey(value) {
  return String(value == null ? "" : value).trim().toLowerCase().replace(/á/g, "a");
}

function isCourseAvailableAt(course, campus) {
  return !!course && Array.isArray(course.availableCampuses) &&
    course.availableCampuses.some(function (name) { return campusKey(name) === campusKey(campus); });
}

function canAccessCampus(access, campus) {
  return access.role === "admin" || (!!access.campus && campusKey(access.campus) === campusKey(campus));
}

function visibleCourseIds(access, courses) {
  return Object.keys(courses).filter(function (id) {
    return access.role === "admin" || access.role === "viewer" || isCourseAvailableAt(courses[id], access.campus);
  });
}

function toMinutes(t) { const p = String(t).split(":"); return Number(p[0]) * 60 + Number(p[1] || 0); }

function validateNoOverlaps(ids, courses) {
  const slots = [];
  ids.forEach(function (id) {
    courses[id].meetings.forEach(function (m) { slots.push({ id: id, date: m.date, a: toMinutes(m.start), b: toMinutes(m.end) }); });
  });
  for (let i = 0; i < slots.length; i++) {
    for (let j = i + 1; j < slots.length; j++) {
      const x = slots[i], y = slots[j];
      if (x.id !== y.id && x.date === y.date && x.a < y.b && y.a < x.b) {
        throw new Error("«" + courses[x.id].title + "» y «" + courses[y.id].title + "» coinciden en horario el " + fmtIso(x.date) + ".");
      }
    }
  }
}

/* ===================== INSCRIPCIONES Y CUPOS ===================== */
function getRegistrationSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Vincula este proyecto de Apps Script a la hoja de cálculo de la jornada.");
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
    return sheet;
  }
  if (sheet.getMaxColumns() < HEADERS.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), HEADERS.length - sheet.getMaxColumns());
  const current = sheet.getRange(1, 1, 1, HEADERS.length).getDisplayValues()[0];
  // Las dos columnas nuevas (detalle y total) pueden faltar en hojas creadas por versiones anteriores: se agregan solas.
  const ok = HEADERS.every(function (h, i) { return current[i] === h || current[i] === OLD_HEADER_NAMES[i] || (i >= 14 && !current[i]); });
  if (!ok) throw new Error("La fila 1 de la pestaña Inscripciones no coincide con los encabezados esperados.");
  if (current.join("|") !== HEADERS.join("|")) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
    rellenarDetalleInscritos(sheet);
  }
  return sheet;
}

/* Rellena "Cursos inscritos (detalle)" y "Total de cursos" en las filas que aún no los tienen. */
function rellenarDetalleInscritos(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return;
  const courses = getCourseMap();
  const idsCol = sheet.getRange(2, 13, last - 1, 1).getValues();
  const out = idsCol.map(function (r) { const ids = parseIds(r[0]); return [courseDetail(ids, courses), ids.length]; });
  sheet.getRange(2, 15, out.length, 2).setValues(out);
}

/* Texto con TODOS los cursos de una persona: título · fechas · lugar (una línea por curso). */
function courseDetail(ids, courses) {
  return ids.map(function (id) {
    const c = courses[id];
    if (!c) return id;
    const when = c.meetings.length ? c.meetings.map(function (m) { return fmtIso(m.date) + " " + m.start + "–" + m.end + " (" + m.room + ")"; }).join("; ") : "Autogestivo en plataforma";
    return "[" + id + "] " + c.title + " — " + when;
  }).join("\n");
}

/* Regenera el informe que se puede descargar desde Google Sheets como un libro de Excel. */
function generarReporteInscritos(silent) {
  const rows = readRegistrations();
  const courses = getCourseMap();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Reporte por participante");
  if (!sheet) sheet = ss.insertSheet("Reporte por participante");
  sheet.clear();
  const head = ["Nombre completo", "Correo", "Matrícula", "Plantel", "División o área", "Tipo de personal", "Total de cursos", "Cursos inscritos (detalle)", "Fecha de registro"];
  const data = rows.map(function (r) {
    const ids = parseIds(r[12]);
    return [r[2], r[3], r[11], r[4], r[5], r[6], ids.length, courseDetail(ids, courses), r[0] instanceof Date ? fmtDateTime(r[0]) : r[0]];
  });
  sheet.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
  if (data.length) sheet.getRange(2, 1, data.length, head.length).setValues(data);
  sheet.setFrozenRows(1);
  sheet.getRange(2, 8, Math.max(1, data.length), 1).setWrap(true);
  if (!silent) toast("Reporte listo: " + data.length + " participantes. Pestaña «Reporte por participante».");
}

function syncEnrollmentViews() {
  SpreadsheetApp.flush();
  const stats = refreshStatsCache();
  generarReporteInscritos(true);
  return stats;
}

function onEdit(e) {
  if (!e || !e.range || e.range.getSheet().getName() !== "Inscripciones" || e.range.getRow() < 2) return;
  SpreadsheetApp.flush();
  generarReporteInscritos(true);
  refreshStatsCache();
}

function readRegistrations() {
  const sheet = getRegistrationSheet();
  const last = sheet.getLastRow();
  return last > 1 ? sheet.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
}

function archiveCancelledRegistration(row, reason) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Inscripciones canceladas");
  const headers = HEADERS.concat(["Fecha de cancelación", "Motivo"]);
  if (!sheet) {
    sheet = ss.insertSheet("Inscripciones canceladas");
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  if (sheet.getMaxColumns() < headers.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  const existingHeaders = sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
  if (headers.some(function (header, i) { return existingHeaders[i] !== header; })) {
    throw new Error("La pestaña «Inscripciones canceladas» tiene encabezados inesperados; no se archivó ni eliminó el registro.");
  }
  const target = sheet.getLastRow() + 1;
  sheet.getRange(target, 12).setNumberFormat("@");
  sheet.getRange(target, 1, 1, headers.length).setValues([row.concat([new Date(), safeCellValue(reason)])]);
}

function computeStats(campusScope) {
  const rows = readRegistrations();
  const courses = getCourseMap();
  const globalCounts = {};
  const localCounts = {};
  Object.keys(courses).forEach(function (id) { globalCounts[id] = 0; localCounts[id] = 0; });
  const people = {}, emails = {}, names = {};
  const porPlantel = { "Puebla": 0, "Tlaxcala": 0, "Tehuacán": 0 };
  let inscripciones = 0;
  rows.forEach(function (row) {
    const local = !campusScope || campusKey(row[4]) === campusKey(campusScope);
    const key = normalizeKey(row[11]) || String(row[3]).toLowerCase();
    if (local && key && !people[key]) {
      people[key] = true;
      const pk = Object.keys(porPlantel).filter(function (c) { return campusKey(c) === campusKey(row[4]); })[0];
      if (pk) porPlantel[pk] += 1;
    }
    emails[String(row[3]).trim().toLowerCase()] = true;
    names[normalizeName(row[2])] = true;
    parseIds(row[12]).forEach(function (id) {
      if (globalCounts.hasOwnProperty(id)) {
        globalCounts[id] += 1;   // cupo GLOBAL: un curso virtual se llena con docentes de las tres sedes
        if (local) { localCounts[id] += 1; inscripciones += 1; }
      }
    });
  });
  // Tlaxcala presencial: docentes inscritos con el formulario del plantel que no se registraron también en el sitio.
  let tlaxcalaSoloPresencial = 0;
  if (INCLUDE_TLAXCALA_IN_TOTAL && (!campusScope || campusKey(campusScope) === campusKey("Tlaxcala"))) {
    readTlaxcala().forEach(function (r) {
      if ((r.correo && emails[r.correo.toLowerCase()]) || names[normalizeName(r.nombre)]) return;
      tlaxcalaSoloPresencial += 1;
    });
    porPlantel["Tlaxcala"] += tlaxcalaSoloPresencial;
  }
  const byCourse = {};
  let capacity = 0, available = 0;
  Object.keys(courses).forEach(function (id) {
    if (campusScope && !isCourseAvailableAt(courses[id], campusScope)) return;
    const cap = courses[id].capacity;
    const left = Math.max(0, cap - globalCounts[id]);
    capacity += cap; available += left;
    byCourse[id] = { inscritos: campusScope ? localCounts[id] : globalCounts[id], inscritosTotal: globalCounts[id], capacidad: cap, disponibles: left };
  });
  return { ok: true, totalInscritos: Object.keys(people).length + tlaxcalaSoloPresencial, registradosSitio: Object.keys(people).length,
    tlaxcalaPresencial: tlaxcalaSoloPresencial, porPlantel: porPlantel, inscripciones: inscripciones,
    cuposProgramados: capacity, cuposDisponibles: available, byCourse: byCourse, actualizado: new Date().toISOString() };
}

/* Caché breve que se borra con cada inscripción: todas las secciones ven la misma cifra. */
function getPublicStats() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get("stats3");
  if (hit) return JSON.parse(hit);
  // Si alguien se está inscribiendo (candado tomado) no se guarda en caché: así nunca queda una cifra anterior a la escritura.
  const lock = LockService.getScriptLock();
  const free = lock.tryLock(4000);
  try {
    const stats = computeStats();
    if (free) cache.put("stats3", JSON.stringify(stats), STATS_CACHE_SECONDS);
    return stats;
  } finally { if (free) lock.releaseLock(); }
}

/* Recalcula los cupos justo después de escribir y los deja en caché para todos. */
function refreshStatsCache() {
  const stats = computeStats();
  try { CacheService.getScriptCache().put("stats3", JSON.stringify(stats), STATS_CACHE_SECONDS); } catch (e) { /* sin caché */ }
  return stats;
}

function saveRegistration(payload) {
  if (!payload || typeof payload !== "object") throw new Error("Los datos recibidos no son válidos.");
  if (String(payload.website || "").trim()) throw new Error("No se pudo validar el formulario.");
  const fullName = cleanText(payload.fullName, 120, "nombre");
  const email = cleanText(payload.email, 160, "correo");
  const matricula = cleanText(payload.matricula, 50, "matrícula");
  const campus = cleanText(payload.campus, 80, "plantel");
  const now = new Date();
  if (!isRegistrationOpen(now, campus)) {
    const close = registrationCloseFor(campus);
    throw new Error(close ? "Las inscripciones del plantel " + campus + " cerraron el " + fmtDateTime(new Date(close)) + " h. Ya no es posible inscribirse ni modificar la selección." : "El periodo de inscripción está cerrado.");
  }
  const division = cleanText(payload.division, 120, "división");
  const personType = cleanText(payload.personType, 120, "tipo de personal");
  const academicLevel = cleanText(payload.academicLevel || "No imparto clase", 220, "nivel académico");
  const postgraduateLevel = cleanText(payload.postgraduateLevel || "No aplica", 100, "nivel de posgrado");
  const experience = cleanText(payload.experience, 60, "antigüedad");
  const programs = Array.isArray(payload.programs) ? payload.programs.map(function (p) { return cleanText(p, 160, "programa"); }) : [];
  const requestId = cleanText(payload.requestId, 80, "folio");
  let ids = Array.isArray(payload.courses) ? payload.courses.map(canonicalCourseId) : [];
  if (!isValidEmail(email)) throw new Error("Escribe un correo electrónico válido.");
  if (!payload.privacyConsent) throw new Error("Debes aceptar el aviso de uso de datos para continuar.");
  if (!ids.length) throw new Error("Elige al menos una actividad.");
  if (new Set(ids).size !== ids.length) throw new Error("Hay cursos repetidos en tu selección.");
  const courses = getCourseMap();
  ids.forEach(function (id) { if (!courses[id]) throw new Error("La selección incluye un curso que ya no está en la oferta. Recarga la página."); });
  if (ids.some(function (id) { return !isCourseAvailableAt(courses[id], campus); })) {
    throw new Error("Uno o más cursos no pertenecen a la oferta de este plantel. Recarga la página y revisa tu selección.");
  }

  // El candado impide que dos personas ocupen a la vez el último lugar (los cursos virtuales cuentan las tres sedes juntas).
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sheet = getRegistrationSheet();
    const rows = readRegistrations();
    const key = normalizeKey(matricula);
    const matches = [];
    rows.forEach(function (row, i) { if (normalizeKey(row[11]) === key) matches.push(i); });
    if (matches.length > 1) throw new Error("Hay registros repetidos para esta matrícula. Contacta a coordinación.");
    const existing = matches.length ? matches[0] : -1;
    if (existing >= 0 && String(rows[existing][1]) === requestId) {
      return { type: "uvp-registration-result", requestId: requestId, ok: true, message: "Tu inscripción ya estaba registrada.",
        courses: parseIds(rows[existing][12]), stats: computeStats() };
    }
    if (existing >= 0 && campusKey(rows[existing][4]) !== campusKey(campus)) {
      throw new Error("La matrícula ya está asociada al plantel " + rows[existing][4] + ". Elige ese plantel para agregar o modificar actividades.");
    }
    const before = existing >= 0 ? parseIds(rows[existing][12]) : [];
    if (existing >= 0 && payload.appendActivities) {
      ids = Array.from(new Set(before.concat(ids)));
    }
    const added = ids.filter(function (id) { return before.indexOf(id) < 0; });
    const started = added.filter(function (id) { return courseStarted(courses[id], now); });
    if (started.length) {
      throw new Error("Ya comenzó: " + started.map(function (id) { return "«" + courses[id].title + "»"; }).join(", ") + ". Quítalo de tu selección.");
    }
    validateNoOverlaps(ids, courses);
    const usage = {};
    ids.forEach(function (id) { usage[id] = 0; });
    rows.forEach(function (row, i) {
      if (i === existing) return;
      parseIds(row[12]).forEach(function (id) { if (usage.hasOwnProperty(id)) usage[id] += 1; });
    });
    const full = added.filter(function (id) { return usage[id] >= courses[id].capacity; });
    if (full.length) {
      CacheService.getScriptCache().remove("stats3");
      return { type: "uvp-registration-result", requestId: requestId, ok: false, full: full, stats: computeStats(),
        message: "Se acaba de llenar: " + full.map(function (id) { return "«" + courses[id].title + "»"; }).join(", ") + ". Quítalo de tu selección y elige otro." };
    }
    // La fecha de registro original se conserva; cada cambio queda en «Última actualización» y en la bitácora.
    const firstDate = existing >= 0 && rows[existing][0] instanceof Date && !isNaN(rows[existing][0].getTime()) ? rows[existing][0] : now;
    const values = [firstDate, safeCellValue(requestId), safeCellValue(fullName), safeCellValue(email), safeCellValue(campus),
      safeCellValue(division), safeCellValue(personType), safeCellValue(academicLevel), safeCellValue(postgraduateLevel),
      safeCellValue(programs.join(" | ")), safeCellValue(experience), safeCellValue(matricula), JSON.stringify(ids), "Sí",
      courseDetail(ids, courses), ids.length, now];
    const target = existing >= 0 ? existing + 2 : sheet.getLastRow() + 1;
    sheet.getRange(target, 12).setNumberFormat("@");   // texto: Sheets no debe quitar ceros a la izquierda de la matrícula
    sheet.getRange(target, 1, 1, HEADERS.length).setValues([values]);
    logChange(existing >= 0 ? "Modificación" : "Alta", "Sitio público", matricula, fullName, campus, before, ids, existing >= 0 && payload.appendActivities ? "Añadió actividades" : "");
    SpreadsheetApp.flush();
    const fresh = syncEnrollmentViews();
    let note = "";
    try { sendAgendaEmail(email, fullName, ids, courses, existing >= 0 ? "update" : "new"); }
    catch (mailError) {
      console.error("Correo no enviado: " + mailError.message);
      note = " No se pudo enviar el correo de confirmación; escribe a " + CONTACT_EMAIL + ".";
    }
    return { type: "uvp-registration-result", requestId: requestId, ok: true, stats: fresh,
      courses: ids,
      message: (existing >= 0 ? "Tu inscripción se actualizó." : "Tu inscripción quedó registrada.") + " Revisa tu correo (y la carpeta de spam)." + note };
  } finally {
    lock.releaseLock();
  }
}

/* Mi agenda: con correo + matrícula muestra la inscripción, el estado de cada curso y, si se pide, la reenvía con las ligas de Zoom. */
function myAgenda(payload) {
  const requestId = cleanText(payload.requestId, 80, "folio");
  const email = cleanText(payload.email, 160, "correo").toLowerCase();
  const key = normalizeKey(cleanText(payload.matricula, 50, "matrícula"));
  const base = { type: "uvp-agenda-result", requestId: requestId };
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("agfail-" + email) || 0);
  if (fails >= 10) return Object.assign(base, { ok: false, message: "Demasiados intentos. Espera 15 minutos o escribe a " + CONTACT_EMAIL + "." });
  const row = readRegistrations().filter(function (r) { return String(r[3]).trim().toLowerCase() === email && normalizeKey(r[11]) === key; })[0];
  if (!row) { cache.put("agfail-" + email, String(fails + 1), 900); return Object.assign(base, { ok: false, message: "No encontramos una inscripción con ese correo y matrícula." }); }
  const courses = getCourseMap();
  const ids = parseIds(row[12]).filter(function (id) { return courses[id]; });
  const certs = readCertificateRows(getCertificateSheet()).filter(function (r) { return r.matricula === key; });
  const now = Date.now();
  const estado = {};
  ids.forEach(function (id) {
    const c = courses[id];
    const last = c.meetings.length ? c.meetings.reduce(function (a, b) { return (a.date + a.end) > (b.date + b.end) ? a : b; }) : null;
    const concluded = last ? new Date(last.date + "T" + last.end + ":00-06:00").getTime() <= now : false;
    const cert = certs.filter(function (r) { return r.cursoId === id; })[0];
    estado[id] = { concluido: concluded, asistencia: cert ? (cert.estatus === CERT_OK ? "Registrada" : "Revocada") : "Pendiente",
      constancia: cert && cert.estatus === CERT_OK ? "Disponible" : (concluded ? "Llena el Formulario de asistencia" : "Se habilita al concluir el curso"),
      folio: cert && cert.estatus === CERT_OK ? cert.folio : "" };
  });
  let sent = false;
  if (payload.reenviar) {
    if (cache.get("resend-" + email)) return Object.assign(base, { ok: false, message: "Ya te reenviamos tu agenda hace unos minutos. Revisa tu correo (y la carpeta de spam)." });
    sendAgendaEmail(String(row[3]).trim(), String(row[2]), ids, courses, "resend");
    cache.put("resend-" + email, "1", 600);
    sent = true;
  }
  return Object.assign(base, { ok: true, nombre: String(row[2]), plantel: String(row[4]), matricula: String(row[11]),
    registro: row[0] instanceof Date ? fmtDateTime(row[0]) : "", actualizado: row[16] instanceof Date ? fmtDateTime(row[16]) : "",
    cursos: ids, estado: estado, reenviado: sent });
}

/* ===================== TLAXCALA (inscripción presencial hecha con el formulario del plantel) ===================== */
function getTlaxcalaSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TLAX_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(TLAX_SHEET);
    sheet.getRange(1, 1, 1, TLAX_HEADERS.length).setValues([TLAX_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readTlaxcala() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TLAX_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, TLAX_HEADERS.length).getDisplayValues()
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      return { nombre: String(r[0]).trim(), correo: String(r[1]).trim(), turno: String(r[2]).trim(), grupo: String(r[3]).trim(), horario: String(r[4]).trim(),
        participacion: String(r[5]).trim(), ejes: String(r[6]).split("|").map(function (x) { return x.trim(); }).filter(String),
        licenciaturas: String(r[7]).trim(), antiguedad: String(r[8]).trim(), marca: String(r[9]).trim(), nota: String(r[10]).trim() };
    });
}

function normalizeName(v) {
  return String(v == null ? "" : v).normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9ñ ]/g, " ").replace(/\s+/g, " ").trim();
}

/* Consulta pública: nombre completo exacto o correo. Solo devuelve el registro de esa persona. */
function tlaxcalaLookup(payload) {
  const requestId = cleanText(payload.requestId, 80, "folio");
  const base = { type: "uvp-agenda-result", requestId: requestId };
  const q = String(payload.consulta || "").trim();
  if (q.length < 6 || q.length > 160) return Object.assign(base, { ok: false, message: "Escribe tu nombre completo (como en el formulario) o tu correo." });
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("tlxfail") || 0);
  if (fails >= 60) return Object.assign(base, { ok: false, message: "Demasiadas consultas. Intenta en unos minutos." });
  const byMail = q.indexOf("@") > 0;
  const n = normalizeName(q);
  const hit = readTlaxcala().filter(function (r) {
    return byMail ? r.correo.toLowerCase() === q.toLowerCase() : normalizeName(r.nombre) === n;
  })[0];
  if (!hit) {
    cache.put("tlxfail", String(fails + 1), 300);
    return Object.assign(base, { ok: false, message: "No encontramos ese nombre en la lista presencial de Tlaxcala. Escríbelo completo, como en el formulario, o escribe a " + CONTACT_EMAIL + "." });
  }
  return Object.assign(base, { ok: true, tlaxcala: { nombre: hit.nombre, turno: hit.turno, grupo: hit.grupo, horario: hit.horario,
    participacion: hit.participacion, ejes: hit.ejes, nota: hit.nota } });
}

function tlaxcalaSummary(rows) {
  const s = { total: rows.length, matutino: 0, vespertino: 0, completa: 0, porEje: { "Didáctico/pedagógico": 0, "Psicológico": 0, "Tecnológico": 0 } };
  rows.forEach(function (r) {
    if (/matutino/i.test(r.turno)) s.matutino += 1; else s.vespertino += 1;
    if (/completa/i.test(r.participacion)) s.completa += 1;
    r.ejes.forEach(function (e) { if (s.porEje.hasOwnProperty(e)) s.porEje[e] += 1; });
  });
  return s;
}

/* ===================== BITÁCORA, RESPALDOS Y AUTOMATIZACIONES ===================== */
function getLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET);
    sheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function logChange(action, origin, matricula, nombre, campus, before, after, detail) {
  try {
    const sheet = getLogSheet();
    const row = sheet.getLastRow() + 1;
    sheet.getRange(row, 4).setNumberFormat("@");
    sheet.getRange(row, 1, 1, LOG_HEADERS.length).setValues([[new Date(), action, origin, safeCellValue(matricula), safeCellValue(nombre), safeCellValue(campus),
      (before || []).join(", "), (after || []).join(", "), safeCellValue(detail || "")]]);
  } catch (e) { console.error("Bitácora no escrita: " + e.message); }
}

function readLog(limit) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const n = Math.min(limit || 200, sheet.getLastRow() - 1);
  return sheet.getRange(sheet.getLastRow() - n + 1, 1, n, LOG_HEADERS.length).getValues().reverse().map(function (r) {
    return { fecha: r[0] instanceof Date ? r[0].toISOString() : String(r[0]), accion: String(r[1]), origen: String(r[2]), matricula: String(r[3]),
      nombre: String(r[4]), plantel: String(r[5]), antes: String(r[6]), despues: String(r[7]), detalle: String(r[8]) };
  });
}

/* Copia completa de la hoja en Drive (misma carpeta). Menú o activador diario. */
function crearRespaldo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = "Respaldo Jornada UVP " + Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HHmm");
  DriveApp.getFileById(ss.getId()).makeCopy(name);
  toast("Respaldo creado en Drive: «" + name + "».");
}
function activarRespaldoDiario() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "crearRespaldo") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("crearRespaldo").timeBased().everyDays(1).atHour(23).inTimezone(TZ).create();
  toast("Listo: cada noche a las 23:00 se guardará una copia de la hoja en Drive.");
}

/* Recordatorio el día anterior a cada sesión (presencial o virtual). No repite envíos. */
function enviarRecordatorios() {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let log = ss.getSheetByName(REMINDER_LOG_SHEET);
    if (!log) { log = ss.insertSheet(REMINDER_LOG_SHEET); log.getRange(1, 1, 1, 3).setValues([["Fecha de envío", "Correo", "Curso|Fecha"]]).setFontWeight("bold"); log.setFrozenRows(1); }
    const sent = {};
    if (log.getLastRow() > 1) log.getRange(2, 2, log.getLastRow() - 1, 2).getValues().forEach(function (r) { sent[String(r[0]).toLowerCase() + "|" + r[1]] = true; });
    const tomorrow = Utilities.formatDate(new Date(Date.now() + 86400000), TZ, "yyyy-MM-dd");
    const courses = getCourseMap();
    let n = 0;
    readRegistrations().forEach(function (row) {
      const email = String(row[3]).trim();
      if (!isValidEmail(email)) return;
      const items = [];
      parseIds(row[12]).forEach(function (id) {
        const c = courses[id];
        if (!c) return;
        c.meetings.forEach(function (m) {
          const k = id + "|" + m.date;
          if (m.date === tomorrow && !sent[email.toLowerCase() + "|" + k]) items.push({ c: c, m: m, k: k });
        });
      });
      if (!items.length || MailApp.getRemainingDailyQuota() < 1) return;
      const html = "<div style='font-family:Arial,sans-serif;color:#1f1828;max-width:560px'><h2 style='color:#4a176d'>Mañana tienes actividad en la Jornada</h2><p>Hola " + escapeHtml(row[2]) + ":</p><ul>" +
        items.map(function (x) { return "<li style='margin-bottom:10px'><strong>" + escapeHtml(x.c.title) + "</strong><br>" + escapeHtml(meetingLabel(x.m)) + placeHtml(x.m) + "</li>"; }).join("") +
        "</ul><p>Las ligas de Zoom de los cursos virtuales llegan en un correo aparte. Al cierre se compartirá el QR del Formulario de asistencia.</p><p>Dudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE + "</p></div>";
      try {
        sendMail({ to: email, subject: "Recordatorio: mañana tienes actividad · Jornada UVP", htmlBody: html,
          body: items.map(function (x) { return x.c.title + " · " + meetingLabel(x.m); }).join("\n") });
        const now = new Date();
        log.getRange(log.getLastRow() + 1, 1, items.length, 3).setValues(items.map(function (x) { return [now, email, x.k]; }));
        n += 1;
      } catch (err) { console.error("Recordatorio no enviado a " + email + ": " + err.message); }
    });
    toast("Recordatorios enviados: " + n + ".");
  } finally { lock.releaseLock(); }
}
function activarRecordatorios() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "enviarRecordatorios") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("enviarRecordatorios").timeBased().everyDays(1).atHour(17).inTimezone(TZ).create();
  toast("Listo: cada día a las 17:00 se enviará el recordatorio de las sesiones del día siguiente.");
}

/* Resumen diario por correo a coordinación: inscritos, cupos, cursos llenos y casi llenos. */
function enviarResumenDiario() {
  const stats = computeStats();
  const courses = getCourseMap();
  const full = [], low = [];
  Object.keys(stats.byCourse).forEach(function (id) {
    const s = stats.byCourse[id];
    if (s.disponibles === 0) full.push(courses[id].title); else if (s.disponibles <= 5) low.push(courses[id].title + " (" + s.disponibles + ")");
  });
  const html = "<div style='font-family:Arial,sans-serif;max-width:600px'><h2 style='color:#4a176d'>Resumen diario · Jornada UVP</h2>" +
    "<p><strong>" + stats.totalInscritos + "</strong> docentes inscritos · <strong>" + stats.inscripciones + "</strong> inscripciones a cursos · <strong>" +
    stats.cuposDisponibles + "</strong> de " + stats.cuposProgramados + " lugares disponibles.</p>" +
    "<p>Por plantel: " + Object.keys(stats.porPlantel).map(function (k) { return escapeHtml(k) + " " + stats.porPlantel[k]; }).join(" · ") + "</p>" +
    "<h3>Cursos llenos (" + full.length + ")</h3><ul>" + full.map(function (t) { return "<li>" + escapeHtml(t) + "</li>"; }).join("") + "</ul>" +
    "<h3>Últimos lugares (" + low.length + ")</h3><ul>" + low.map(function (t) { return "<li>" + escapeHtml(t) + "</li>"; }).join("") + "</ul>" +
    "<p><a href='" + siteBase() + "admin.html'>Abrir el tablero</a></p></div>";
  sendMail({ to: ADMIN_DIGEST_EMAIL, subject: "Resumen diario · Jornada UVP · " + Utilities.formatDate(new Date(), TZ, "dd/MM/yyyy"), htmlBody: html,
    body: stats.totalInscritos + " docentes inscritos; " + stats.cuposDisponibles + " lugares disponibles." });
}
function activarResumenDiario() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "enviarResumenDiario") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("enviarResumenDiario").timeBased().everyDays(1).atHour(20).inTimezone(TZ).create();
  toast("Listo: cada día a las 20:00 llegará el resumen a " + ADMIN_DIGEST_EMAIL + ".");
}

/* ===================== CORREOS ===================== */
function meetingLabel(m) { return fmtIso(m.date) + " · " + m.start + "–" + m.end + " h"; }

/* El Excel guarda «Aula 6003 · Teocalli»; en los correos basta «Aula 6003». */
function cleanRoom(room) { return String(room).replace(/\s*·\s*Teocalli$/i, ""); }

function roomFloor(room) {
  const r = String(room);
  if (/Kukulc/i.test(r)) return "";
  if (/móvil 63/i.test(r)) return " (cuarto piso)";
  if (/Laboratorio/i.test(r)) return " (tercer piso)";
  if (/61\d\d/.test(r)) return " (segundo piso)";
  if (/60\d\d|Ágora/i.test(r)) return " (primer piso)";
  return "";
}

function meetingLocation(m) {
  const room = cleanRoom(m.room);
  if (/Tehuac/i.test(room)) return "Plantel Tehuacán (aula por confirmar en el plantel)";
  return room + roomFloor(m.room) + (/Kukulc/i.test(room) ? "" : ", Edificio Teocalli");
}

function toUtcStamp(date, time) {
  return Utilities.formatDate(new Date(date + "T" + time + ":00-06:00"), "UTC", "yyyyMMdd'T'HHmmss'Z'");
}

function googleCalLink(title, m, location) {
  return "https://calendar.google.com/calendar/render?action=TEMPLATE&text=" + encodeURIComponent(title + " · Jornada UVP") +
    "&dates=" + toUtcStamp(m.date, m.start) + "/" + toUtcStamp(m.date, m.end) + "&location=" + encodeURIComponent(location) +
    "&details=" + encodeURIComponent("Jornada de Formación y Superación Docente UVP");
}

function buildIcs(ids, courses, zoom) {
  const stamp = Utilities.formatDate(new Date(), "UTC", "yyyyMMdd'T'HHmmss'Z'");
  const lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//UVP//Jornada de Formacion Docente//ES", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"];
  ids.forEach(function (id) {
    const c = courses[id];
    c.meetings.forEach(function (m, i) {
      const z = (zoom[id] || {})[m.date];
      const loc = m.modality === "Virtual" ? (z ? z.link : "Zoom") : meetingLocation(m);
      lines.push("BEGIN:VEVENT", "UID:" + id + "-" + m.date + "-" + i + "@jornada.uvp.mx", "DTSTAMP:" + stamp,
        "DTSTART:" + toUtcStamp(m.date, m.start), "DTEND:" + toUtcStamp(m.date, m.end),
        "SUMMARY:" + icsText(c.title), "LOCATION:" + icsText(loc),
        "DESCRIPTION:" + icsText("Jornada de Formación y Superación Docente UVP" + (z ? "\nZoom: " + z.link + (z.pass ? "\nCódigo de acceso: " + z.pass : "") : "")),
        "BEGIN:VALARM", "TRIGGER:-PT30M", "ACTION:DISPLAY", "DESCRIPTION:Recordatorio", "END:VALARM", "END:VEVENT");
    });
  });
  lines.push("END:VCALENDAR");
  return lines.join("\r\n");
}

function icsText(s) { return String(s).replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\n/g, "\\n"); }

function placeHtml(m) {
  if (m.modality === "Virtual") return "<br><strong>Modalidad:</strong> virtual (Zoom)";
  return "<br><strong>Aula:</strong> " + escapeHtml(meetingLocation(m));
}

/* Sesiones virtuales de un curso agrupadas por liga: una liga distinta = un bloque; la misma liga NO se repite por sesión. */
function virtualGroups(id, c, zoom) {
  const groups = {};
  c.meetings.forEach(function (m) {
    if (m.modality !== "Virtual") return;
    const z = (zoom[id] || {})[m.date] || null;
    const key = z ? z.link : "_sin_liga";
    groups[key] = groups[key] || { z: z, meetings: [] };
    groups[key].meetings.push(m);
  });
  return Object.keys(groups).map(function (k) { return groups[k]; });
}

function zoomBlockHtml(g, total) {
  if (!g.z) return "<div style='margin:6px 0 10px;color:#8a4a10'>La liga de Zoom te llegará a este correo antes de la sesión.</div>";
  const same = g.meetings.length > 1 || total > 1;
  return "<div style='margin:6px 0 10px'><strong>Liga de Zoom</strong>" + zoomHtml(g.z) +
    (same ? "<br><span style='font-size:12.5px;color:#4a176d'><em>Esta misma liga sirve para entrar a " + (g.meetings.length > 1 ? "todas las sesiones del curso (" + g.meetings.map(function (m) { return fmtIso(m.date); }).join(", ") + ")" : "todas las sesiones virtuales del curso") + ".</em></span>" : "") + "</div>";
}

function sendAgendaEmail(email, fullName, ids, courses, mode) {
  const zoom = readZoomLinks();
  const sentZoom = [];
  const items = ids.map(function (id) {
    const c = courses[id];
    const groups = virtualGroups(id, c, zoom);
    groups.forEach(function (g) { if (g.z) g.meetings.forEach(function (m) { sentZoom.push(id + "|" + m.date); }); });
    const meets = c.meetings.map(function (m) {
      const z = (zoom[id] || {})[m.date];
      const loc = m.modality === "Virtual" ? (z ? z.link : "Zoom") : meetingLocation(m);
      return "<div style='margin:6px 0 8px'>" + escapeHtml(meetingLabel(m)) + placeHtml(m) +
        "<br><a href='" + googleCalLink(c.title, m, loc) + "' style='font-size:12px;color:#7425a5'>Agregar a Google Calendar</a></div>";
    }).join("");
    const virtualCount = c.meetings.filter(function (m) { return m.modality === "Virtual"; }).length;
    const platform = c.meetings.length ? "" :
      "<div style='margin:8px 0;padding:12px;background:#eaf3ff;border-radius:10px;font-size:13.5px'>" + escapeHtml(PLATFORM_NOTICE) + "</div>";
    return "<li style='margin-bottom:16px'><strong>" + escapeHtml(c.title) + "</strong>" +
      (c.meetings.length > 1 ? "<br><em style='font-size:12px'>Curso de " + c.meetings.length + " sesiones: asiste a todas.</em>" : "") +
      meets + groups.map(function (g) { return zoomBlockHtml(g, virtualCount); }).join("") + platform + "</li>";
  }).join("");
  const subject = mode === "resend" ? "Tu agenda de la Jornada UVP" : (mode === "update" ? "Actualización de tu inscripción · Jornada UVP" : "Confirmación de inscripción · Jornada UVP");
  const intro = mode === "resend" ? "Te reenviamos tu agenda." : (mode === "update" ? "Tu selección se actualizó." : "Tu inscripción quedó registrada.");
  const html = "<div style='font-family:Arial,sans-serif;color:#1f1828;max-width:600px'>" +
    "<div style='background:linear-gradient(120deg,#2a0f40,#7425a5,#c41d65);color:#fff;padding:18px 22px;border-radius:14px'><h2 style='margin:0'>Jornada de Formación y Superación Docente</h2></div>" +
    "<p>Hola " + escapeHtml(fullName) + ":</p><p>" + intro + " Estos son tus cursos:</p><ul style='padding-left:18px'>" + items + "</ul>" +
    venueHtml(ids, courses) +
    "<p>Adjuntamos el archivo <strong>jornada-uvp.ics</strong>: ábrelo para agregar todas tus sesiones a tu calendario.</p>" +
    "<p style='background:#fff5e3;padding:12px;border-radius:10px'>Para acreditar el curso debes permanecer hasta el cierre de la sesión y completar el registro final con el código QR que se compartirá al terminar la actividad (Formulario de asistencia en el sitio de la jornada).</p>" +
    "<p>Dudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE + "</p></div>";
  const plain = "Hola " + fullName + ":\n\n" + intro + "\n\n" + ids.map(function (id) {
    const c = courses[id];
    const links = virtualGroups(id, c, zoom).filter(function (g) { return g.z; }).map(function (g) { return "  Liga de Zoom (la misma para todas las sesiones del curso): " + g.z.link + (g.z.pass ? " · código " + g.z.pass : ""); });
    return c.title + "\n" + (c.meetings.length ? c.meetings.map(function (m) { return "  " + meetingLabel(m) + " · " + (m.modality === "Virtual" ? "Virtual (Zoom)" : "Aula: " + meetingLocation(m)); }).join("\n") : "  Curso en plataforma. " + PLATFORM_NOTICE) +
      (links.length ? "\n" + links.join("\n") : "");
  }).join("\n\n") + "\n\nDudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE;
  const ics = Utilities.newBlob(buildIcs(ids, courses, zoom), "text/calendar", "jornada-uvp.ics");
  sendMail({ to: email, subject: subject, body: plain, htmlBody: html, attachments: [ics] });
  logZoomSent(email, sentZoom);
}
/* Párrafo de sede según los cursos presenciales elegidos (Teocalli en Puebla o Plantel Tehuacán). */
function venueHtml(ids, courses) {
  const rooms = [];
  ids.forEach(function (id) { (courses[id].meetings || []).forEach(function (m) { if (m.modality === "Presencial") rooms.push(String(m.room)); }); });
  let html = "";
  if (rooms.some(function (r) { return /Teocalli|Kukulc/i.test(r); })) {
    html += "<p>Tus sesiones presenciales de Puebla son en el <strong>Complejo Teocalli</strong> (Tamaulipas 327, El Cerrito, Puebla): <a href='https://www.google.com/maps/search/?api=1&query=UVP+Complejo+Teocalli+Tamaulipas+327+El+Cerrito+Puebla'>ver ubicación en Google Maps</a>.</p>";
  }
  if (rooms.some(function (r) { return /Tehuac/i.test(r); })) {
    html += "<p>Tus sesiones presenciales de Tehuacán son en el <strong>Plantel Tehuacán de la UVP</strong>. Llega 10 minutos antes; la coordinación del plantel te indicará el aula.</p>";
  }
  return html;
}
function sendMail(opts) {
  opts.name = "Jornada de Formación Docente UVP";
  opts.replyTo = CONTACT_EMAIL;
  MailApp.sendEmail(opts);
}

/* ===================== ENLACES DE ZOOM ===================== */
function getZoomSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ZOOM_SHEET);
  if (!sheet) sheet = ss.insertSheet(ZOOM_SHEET);
  const first = sheet.getLastRow() ? sheet.getRange(1, 1, 1, ZOOM_HEADERS.length).getDisplayValues()[0] : [];
  if (first[0] !== ZOOM_HEADERS[0] || first[1] !== ZOOM_HEADERS[1]) {
    sheet.clear();
    sheet.getRange(1, 1, 1, ZOOM_HEADERS.length).setValues([ZOOM_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readZoomLinks() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ZOOM_SHEET);
  const map = {};
  ZOOM_DEFAULT.forEach(function (r) {
    map[r[0]] = map[r[0]] || {};
    map[r[0]][normalizeDate(r[1])] = { link: r[2], meetingId: r[3], pass: r[4], sala: r[5] };
  });
  if (!sheet || sheet.getLastRow() < 2) return map;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, ZOOM_HEADERS.length).getDisplayValues().forEach(function (r) {
    const link = String(r[4]).trim();
    if (!/^https:\/\//i.test(link)) return;
    const id = canonicalCourseId(r[0]);
    map[id] = map[id] || {};
    map[id][normalizeDate(r[1])] = { link: link, meetingId: String(r[5]).trim(), pass: String(r[6]).trim(), sala: String(r[7]).trim() };
  });
  return map;
}

function normalizeDate(v) {
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2) : s;
}

function zoomHtml(z) {
  return "<br><a href='" + escapeHtml(z.link) + "' style='display:inline-block;margin-top:6px;background:#2d8cff;color:#fff;padding:8px 14px;border-radius:999px;text-decoration:none;font-weight:bold'>Entrar a Zoom</a>" +
    (z.meetingId ? "<br><span style='font-size:13px'>ID de reunión: " + escapeHtml(z.meetingId) + "</span>" : "") +
    (z.pass ? "<br><span style='font-size:13px'>Código de acceso: " + escapeHtml(z.pass) + "</span>" : "");
}

function getZoomLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ZOOM_LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(ZOOM_LOG_SHEET);
    sheet.getRange(1, 1, 1, 3).setValues([["Fecha de envío", "Correo", "Curso|Fecha"]]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function logZoomSent(email, keys) {
  if (!keys.length) return;
  const sheet = getZoomLog();
  const now = new Date();
  sheet.getRange(sheet.getLastRow() + 1, 1, keys.length, 3).setValues(keys.map(function (k) { return [now, email, k]; }));
}

/* Menú y activador diario: envía las ligas que cada inscrito aún no recibió. Nunca repite un envío. */
function enviarEnlacesZoom() {
  const zoom = readZoomLinks();
  if (!Object.keys(zoom).length) { toast("Todavía no hay ligas en la pestaña " + ZOOM_SHEET + "."); return; }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const courses = getCourseMap();
    const log = getZoomLog();
    const sent = {};
    if (log.getLastRow() > 1) log.getRange(2, 2, log.getLastRow() - 1, 2).getValues().forEach(function (r) {
      const key = String(r[1]).split("|");
      if (key.length === 2) key[0] = canonicalCourseId(key[0]);
      sent[String(r[0]).toLowerCase() + "|" + key.join("|")] = true;
    });
    const today = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
    let emails = 0;
    readRegistrations().forEach(function (row) {
      const email = String(row[3]).trim();
      if (!isValidEmail(email)) return;
      const items = [];
      parseIds(row[12]).forEach(function (id) {
        const c = courses[id];
        if (!c) return;
        virtualGroups(id, c, zoom).forEach(function (g) {
          if (!g.z || g.meetings.every(function (m) { return m.date < today; })) return;
          const keys = g.meetings.map(function (m) { return id + "|" + m.date; });
          if (keys.some(function (k) { return sent[email.toLowerCase() + "|" + k]; })) return;   // una liga por curso: no se repite
          items.push({ c: c, g: g, keys: keys });
        });
      });
      if (!items.length || MailApp.getRemainingDailyQuota() < 1) return;
      const html = "<div style='font-family:Arial,sans-serif;color:#1f1828;max-width:560px'><h2 style='color:#4a176d'>Tu liga de Zoom</h2>" +
        "<p>Hola " + escapeHtml(row[2]) + ":</p><ul>" + items.map(function (x) {
          return "<li style='margin-bottom:12px'><strong>" + escapeHtml(x.c.title) + "</strong><br>" + x.g.meetings.map(function (m) { return escapeHtml(meetingLabel(m)); }).join("<br>") +
            zoomHtml(x.g.z) + (x.g.meetings.length > 1 ? "<br><em style='font-size:12.5px;color:#4a176d'>Esta misma liga sirve para todas las sesiones del curso.</em>" : "") + "</li>";
        }).join("") + "</ul><p style='background:#fff5e3;padding:12px;border-radius:10px'>Conéctate con tu nombre completo. Al cierre se compartirá un código QR: úsalo en el Formulario de asistencia del sitio para registrar tu asistencia.</p>" +
        "<p>Dudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE + "</p></div>";
      try {
        sendMail({ to: email, subject: "Liga de Zoom de tus sesiones · Jornada UVP", htmlBody: html,
          body: items.map(function (x) { return x.c.title + " (" + x.g.meetings.map(meetingLabel).join(" | ") + "): " + x.g.z.link; }).join("\n") });
        logZoomSent(email, [].concat.apply([], items.map(function (x) { return x.keys; })));
        emails += 1;
      } catch (err) { console.error("Zoom no enviado a " + email + ": " + err.message); }
    });
    toast("Correos con ligas de Zoom enviados: " + emails + ".");
  } finally { lock.releaseLock(); }
}

function activarEnvioDiarioZoom() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "enviarEnlacesZoom") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("enviarEnlacesZoom").timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
  toast("Listo: cada día a las 7:00 se enviarán las ligas de Zoom pendientes.");
}

/* ===================== CÓDIGOS DE CURSO (QR al cierre) ===================== */
function getCodesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CODES_SHEET);
  if (!sheet) sheet = ss.insertSheet(CODES_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CODES_HEADERS.length).setValues([CODES_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  } else if (sheet.getRange(1, 2).getDisplayValue() !== CODES_HEADERS[1]) {
    sheet.getRange(1, 1, 1, CODES_HEADERS.length).setValues([CODES_HEADERS]).setFontWeight("bold");
  }
  return sheet;
}

function readCodes() {
  const sheet = getCodesSheet();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, CODES_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, codigo: normalizeCode(r[0]), cursoId: canonicalCourseId(r[1]), curso: String(r[2]), fecha: String(r[3]),
      horario: String(r[4]), horas: Number(r[5]), inicio: toDateValue(r[7]), cierre: toDateValue(r[8]),
      activo: String(r[9]).trim().toUpperCase() === "SI" };
  }).filter(function (c) { return c.codigo; });
}

function clasificar(course) {
  if (/certific/i.test(course.type)) return { tipo: "CERTIFICADO" };
  const h = Number(course.hours);
  if (h === 3) return { tipo: "TALLER" };
  if (h === 2 || (h >= 4 && h <= 12)) return { tipo: "CURSO" };
  return { tipo: "REVISIÓN" };
}

function plantillaPara(course) {
  // Una sola plantilla horizontal para curso y taller (diciembre y enero); el certificado de IA agéntica es vertical.
  return clasificar(course).tipo === "CERTIFICADO" ? "certificado-ia-agentica.pdf" : "constancia.pdf";
}

function isCertificateWindowOpen(now) {
  if (CERT_OPEN && now.getTime() < new Date(CERT_OPEN).getTime()) return false;
  if (CERT_CLOSE && now.getTime() > new Date(CERT_CLOSE).getTime()) return false;
  return true;
}

/* Valida que el código (el del QR proyectado al cierre) corresponda al curso elegido y esté vigente. */
function checkCourseCode(cursoId, codigo) {
  const code = normalizeCode(codigo);
  const id = canonicalCourseId(cursoId);
  if (!isCertificateWindowOpen(new Date())) return { ok: false, message: "El Formulario de asistencia se habilita el " + fmtDateTime(new Date(CERT_OPEN)) + " h." };
  if (!code) return { ok: false, message: "Escribe el código QR que se compartió al cierre del curso." };
  const found = readCodes().filter(function (c) { return c.codigo === code; })[0];
  if (!found) return { ok: false, message: "El código no es válido. Revísalo o vuelve a escanear el QR." };
  if (id && found.cursoId !== id) return { ok: false, message: "Ese código pertenece a otro curso. Revisa el curso que elegiste." };
  if (!found.activo) return { ok: false, message: "Este código está desactivado. Contacta a coordinación." };
  const now = new Date();
  if (found.inicio && now < found.inicio) return { ok: false, message: "Podrás registrar tu asistencia a partir del " + fmtDateTime(found.inicio) + ", al terminar el curso." };
  if (found.cierre && now > found.cierre) return { ok: false, message: "El plazo para registrar la asistencia de este curso terminó el " + fmtDateTime(found.cierre) + "." };
  const course = getCourseMap()[found.cursoId];
  if (!course) return { ok: false, message: "El curso de este código ya no está en la oferta. Contacta a coordinación." };
  if (!course.meetings.length && !found.inicio) {
    return { ok: false, message: "La actividad autogestiva requiere que coordinación registre en «Inicio» la fecha de conclusión validada antes de emitir constancias." };
  }
  const last = course.meetings[course.meetings.length - 1];
  if (last) {
    const end = new Date(last.date + "T" + last.end + ":00-06:00");
    if (new Date() < end) return { ok: false, message: "El formulario se habilitará al concluir el curso, el " + fmtDateTime(end) + " h." };
  }
  if (clasificar(course).tipo === "REVISIÓN") return { ok: false, message: "Esta actividad requiere revisión administrativa antes de emitir constancia. Contacta a coordinación." };
  return { ok: true, codigo: code, cursoId: course.id, curso: course.title, horas: course.hours, fechas: course.meetings.map(function (m) { return m.date; }) };
}

function newCode(used, length) {
  const alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  let code;
  do { code = ""; for (let i = 0; i < (length || 6); i++) code += alphabet.charAt(Math.floor(Math.random() * alphabet.length)); } while (used[code]);
  used[code] = true;
  return code;
}

function generarCodigosFaltantes() {
  const sheet = getCodesSheet();
  const codes = readCodes();
  const used = {}, has = {};
  codes.forEach(function (c) { used[c.codigo] = true; has[c.cursoId] = true; });
  const courses = getCourseMap();
  const rows = [];
  OFFERINGS.forEach(function (r) {
    if (r[4] === "Conferencia" || has[r[0]]) return;
    const course = courses[r[0]];
    const last = course.meetings[course.meetings.length - 1];
    rows.push([newCode(used), r[0], r[1], course.meetings.map(function (m) { return m.date; }).join(" y ") || "Autogestivo",
      last ? last.start + "-" + last.end : "Autogestivo", r[3] || "", clasificar(course).tipo, last ? last.date + " " + last.end : "", "", "SI"]);
  });
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, CODES_HEADERS.length).setValues(rows);
  toast("Códigos nuevos: " + rows.length + ".");
}

function escribirEnlacesQR() {
  if (!siteBase()) { toast("Primero escribe SITE_URL al inicio del código."); return; }
  const sheet = getCodesSheet();
  sheet.getRange(1, CODES_HEADERS.length + 1).setValue("Enlace para el QR").setFontWeight("bold");
  readCodes().forEach(function (c) { sheet.getRange(c.row, CODES_HEADERS.length + 1).setValue(siteBase() + "?constancia=" + c.codigo); });
  toast("Enlaces escritos. También puedes imprimir los QR desde admin.html.");
}

/* ===================== ASISTENCIA (opcional) ===================== */
function getAttendanceSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ATT_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(ATT_SHEET);
    sheet.getRange(1, 1, 1, 3).setValues([["Curso ID", "Matrícula", "Nombre"]]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function attendanceFor(cursoId) {
  const sheet = getAttendanceSheet();
  if (sheet.getLastRow() < 2) return null;
  const list = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
    .filter(function (r) { return canonicalCourseId(r[0]) === cursoId; }).map(function (r) { return normalizeKey(r[1]); });
  return list.length ? list : null;
}

/* ===================== FORMULARIO DE ASISTENCIA Y CONSTANCIAS ===================== */
/* Flujo: 1) la persona llena el Formulario de asistencia con el código del QR del curso;
 * 2) se guarda todo y se le envía por correo su comprobante y un código de descarga;
 * 3) desde CERT_DOWNLOAD_OPEN descarga su constancia con matrícula + código. */
function getCertificateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CERT_SHEET);
  if (sheet && sheet.getLastRow() > 0) {
    const cols = Math.min(CERT_HEADERS.length, sheet.getMaxColumns());
    const current = sheet.getRange(1, 1, 1, cols).getDisplayValues()[0];
    if (cols < CERT_HEADERS.length || current.join("|") !== CERT_HEADERS.join("|")) {   // la estructura cambió: se conserva la hoja vieja
      let old = CERT_SHEET + " (versión anterior)";
      if (ss.getSheetByName(old)) old += " " + Utilities.formatDate(new Date(), TZ, "yyyyMMdd-HHmm");
      sheet.setName(old);
      sheet = null;
    }
  }
  if (!sheet) sheet = ss.insertSheet(CERT_SHEET);
  if (sheet.getMaxColumns() < CERT_HEADERS.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), CERT_HEADERS.length - sheet.getMaxColumns());
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CERT_HEADERS.length).setValues([CERT_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
    const rule = SpreadsheetApp.newDataValidation().requireValueInList([CERT_OK, CERT_REVOKED], true).build();
    sheet.getRange(2, C.estatus + 1, Math.max(1, sheet.getMaxRows() - 1), 1).setDataValidation(rule);
  }
  return sheet;
}

function readCertificateRows(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, CERT_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, registro: r[C.fecha], folio: String(r[C.folio]), nombre: String(r[C.nombre]), matricula: normalizeKey(r[C.matricula]),
      matriculaTexto: String(r[C.matricula]), codigo: String(r[C.codigo]), cursoId: canonicalCourseId(r[C.cursoId]), curso: String(r[C.curso]),
      fechas: String(r[C.fechas]), horario: String(r[C.horario]), horas: Number(r[C.horas]), tipo: String(r[C.tipo]),
      plantilla: String(r[C.plantilla]), estatus: String(r[C.estatus]).trim(), emision: r[C.emision], inscrito: String(r[C.inscrito]),
      respuestas: [r[C.r1], r[C.r2], r[C.r3], r[C.r4], r[C.r5]].map(String), aprendizaje: String(r[C.aprendizaje] || ""), sugeridos: String(r[C.sugeridos] || ""),
      correo: String(r[C.correo] || ""), plantel: String(r[C.plantel] || ""), division: String(r[C.division] || ""),
      codigoDescarga: normalizeCode(r[C.codigoDescarga]), descargas: Number(r[C.descargas]) || 0, historial: String(r[C.historial] || "") };
  });
}

function newFolio(rows) {
  const used = {};
  rows.forEach(function (r) { used[r.folio] = true; });
  let folio;
  do { folio = FOLIO_PREFIX + "-" + Utilities.getUuid().replace(/-/g, "").slice(0, 8).toUpperCase(); } while (used[folio]);
  return folio;
}

function newDownloadCode(rows) {
  const used = {};
  rows.forEach(function (r) { if (r.codigoDescarga) used[r.codigoDescarga] = true; });
  return newCode(used, 8);
}

function addHistory(sheet, row, text) {
  const cell = sheet.getRange(row, C.historial + 1);
  const prev = String(cell.getValue() || "");
  const line = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm") + " · " + text;
  cell.setValue(prev ? prev + "\n" + line : line);
}

function certificatePayload(r, course) {
  const c = course || getCourseMap()[r.cursoId] || { meetings: [] };
  return { folio: r.folio, nombre: r.nombre, curso: r.curso, cursoId: r.cursoId, horas: r.horas, tipo: r.tipo, plantilla: r.plantilla,
    fechas: c.meetings.map(function (m) { return m.date; }), horario: r.horario, emision: formatIsoDate(r.emision || new Date()) };
}

function downloadDateText() { return CERT_DOWNLOAD_OPEN ? fmtIso(formatIsoDate(new Date(CERT_DOWNLOAD_OPEN))) : "el día de tu registro"; }

/* Comprobante por correo: todos los datos y respuestas + código para descargar la constancia. */
function sendAttendanceReceipt(r) {
  const li = function (k, v) { return "<tr><td style='padding:5px 10px;color:#6b6474;vertical-align:top'>" + escapeHtml(k) + "</td><td style='padding:5px 10px'>" + escapeHtml(v) + "</td></tr>"; };
  const open = isDownloadOpen(new Date());
  const html = "<div style='font-family:Arial,sans-serif;color:#1f1828;max-width:620px'>" +
    "<div style='background:linear-gradient(120deg,#2a0f40,#7425a5,#c41d65);color:#fff;padding:18px 22px;border-radius:14px'><h2 style='margin:0'>Comprobante de asistencia y evaluación</h2><div style='opacity:.85;font-size:13px'>Jornada de Formación y Superación Docente</div></div>" +
    "<p>Hola " + escapeHtml(r.nombre) + ": registramos tu asistencia a <strong>" + escapeHtml(r.curso) + "</strong>. ¡Gracias por tu participación!</p>" +
    "<div style='margin:14px 0;padding:16px;border-radius:12px;background:#fff5e3;text-align:center'>" +
      "<div style='font-size:13px;color:#6b6474'>Tu código para descargar la constancia</div>" +
      "<div style='font-family:Consolas,monospace;font-size:28px;font-weight:bold;letter-spacing:4px;color:#4a176d'>" + escapeHtml(r.codigoDescarga) + "</div>" +
      "<div style='font-size:13px'>" + (open ? "Ya puedes descargarla" : "Podrás descargarla a partir del <strong>" + escapeHtml(downloadDateText()) + "</strong>") + " en <a href='" + siteBase() + "#constancias'>" + escapeHtml(siteBase() || "el sitio de la jornada") + "</a> con tu matrícula y este código.</div></div>" +
    "<h3 style='margin:18px 0 6px;color:#4a176d'>Comprobante digital</h3><table style='border-collapse:collapse;font-size:14px'>" +
      li("Folio", r.folio) + li("Curso o taller", r.curso) + li("Fecha(s)", r.fechas) + li("Nombre", r.nombre) + li("Correo", r.correo) + li("Clave administrativa", r.matriculaTexto) +
      li("Plantel", r.plantel) + li("División, área o departamento", r.division) +
      li(SURVEY_LABELS[0] + " (1-5)", r.respuestas[0]) + li(SURVEY_LABELS[1] + " (1-5)", r.respuestas[1]) + li(SURVEY_LABELS[2] + " (1-5)", r.respuestas[2]) +
      li("El tutor proporcionó comentarios útiles", r.respuestas[3]) + li("El curso cumplió con mis expectativas", r.respuestas[4]) +
      li("Aprendizaje clave / cómo lo aplicarás", r.aprendizaje) + li("Cursos o talleres que te gustaría recibir", r.sugeridos) +
    "</table><p style='margin-top:18px'>Dudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE + "</p></div>";
  sendMail({ to: r.correo, subject: "Comprobante de asistencia y código de tu constancia · Jornada UVP", htmlBody: html,
    body: "Registramos tu asistencia a " + r.curso + ".\nFolio: " + r.folio + "\nCódigo para descargar tu constancia: " + r.codigoDescarga +
      (open ? "" : "\nDisponible a partir del " + downloadDateText()) + "\nSitio: " + siteBase() + "#constancias\n\nDudas: " + CONTACT_EMAIL });
}

/* Formulario de asistencia: datos + código del QR + valoración → registro, folio, código de descarga y comprobante. */
function issueCertificate(payload) {
  if (String(payload.website || "").trim()) throw new Error("No se pudo validar el formulario.");
  const requestId = cleanText(payload.requestId, 80, "folio");
  const nombre = cleanText(payload.nombre, 120, "nombre");
  const correo = cleanText(payload.correo, 160, "correo");
  if (!isValidEmail(correo)) throw new Error("Escribe un correo electrónico válido.");
  const matricula = cleanText(payload.matricula, 50, "clave administrativa");
  const cursoId = canonicalCourseId(cleanText(payload.cursoId, 20, "curso"));
  const plantel = cleanText(payload.plantel, 80, "plantel");
  const division = cleanText(payload.division, 200, "división, área o departamento");
  const scale = [payload.r1, payload.r2, payload.r3].map(Number);
  if (scale.some(function (n) { return !(n >= 1 && n <= 5) || Math.floor(n) !== n; })) throw new Error("Responde las tres escalas de valoración (1 a 5).");
  const likert = [payload.r4, payload.r5].map(String);
  if (likert.some(function (a) { return LIKERT.indexOf(a) < 0; })) throw new Error("Responde las dos preguntas de acuerdo/desacuerdo.");
  const aprendizaje = cleanText(payload.aprendizaje, 1000, "aprendizaje clave");
  const sugeridos = cleanText(payload.sugeridos, 1000, "cursos o talleres que te gustaría recibir");
  const answers = scale.concat(likert);
  const base = { type: "uvp-constancia-result", requestId: requestId };

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const access = checkCourseCode(cursoId, payload.codigo);
    if (!access.ok) throw new Error(access.message);
    const key = normalizeKey(matricula);
    const att = attendanceFor(cursoId);
    if ((att || REQUIRE_ATTENDANCE_LIST) && (!att || att.indexOf(key) < 0)) {
      throw new Error("Tu matrícula no aparece en la lista de asistencia de este curso. Escribe a " + CONTACT_EMAIL + ".");
    }
    const sheet = getCertificateSheet();
    const rows = readCertificateRows(sheet);
    const course = getCourseMap()[cursoId];
    const dup = rows.filter(function (r) { return r.matricula === key && r.cursoId === cursoId; })[0];
    if (dup) {
      if (dup.estatus !== CERT_OK) return Object.assign(base, { ok: false, message: "Tu registro de este curso fue revocado. Escribe a " + CONTACT_EMAIL + "." });
      addHistory(sheet, dup.row, "Intento de nuevo registro: se conserva el original");
      return Object.assign(base, { ok: true, duplicado: true, folio: dup.folio, correo: dup.correo,
        message: "Ya habías registrado tu asistencia a este curso (folio " + dup.folio + "). Tu código de descarga se envió a " + (dup.correo || "tu correo") + "; si no lo encuentras, usa «Reenviar mi código» en la sección Constancias." });
    }
    const inscrito = readRegistrations().some(function (r) { return normalizeKey(r[11]) === key && parseIds(r[12]).indexOf(cursoId) >= 0; });
    const folio = newFolio(rows);
    const codigoDescarga = newDownloadCode(rows);
    const last = course.meetings[course.meetings.length - 1];
    const emision = last ? new Date(last.date + "T12:00:00-06:00") : new Date();
    const fechas = course.meetings.map(function (m) { return m.date; }).join(" y ") || "Autogestivo";
    const row = [new Date(), folio, safeCellValue(nombre), safeCellValue(matricula), access.codigo, cursoId, course.title,
      fechas, last ? last.start + "-" + last.end : "Autogestivo", course.hours, clasificar(course).tipo, plantillaPara(course), CERT_OK, emision, inscrito ? "Sí" : "No"]
      .concat(answers).concat([safeCellValue(aprendizaje), safeCellValue(sugeridos), 0, "", Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm") + " · Registrada desde el Formulario de asistencia",
        safeCellValue(correo), safeCellValue(plantel), safeCellValue(division), codigoDescarga, "No"]);
    sheet.getRange(sheet.getLastRow() + 1, C.matricula + 1).setNumberFormat("@");
    sheet.appendRow(row);
    SpreadsheetApp.flush();
    const r = readCertificateRows(sheet).filter(function (x) { return x.folio === folio; })[0];
    let sent = true, note = "";
    try { sendAttendanceReceipt(r); sheet.getRange(r.row, C.comprobante + 1).setValue("Sí"); }
    catch (mailError) { sent = false; console.error("Comprobante no enviado: " + mailError.message); note = " No pudimos enviar el correo; escribe a " + CONTACT_EMAIL + " con tu folio."; }
    return Object.assign(base, { ok: true, folio: folio, correo: correo, correoEnviado: sent, descargaAbierta: isDownloadOpen(new Date()),
      descargaDesde: CERT_DOWNLOAD_OPEN, message: "Registramos tu asistencia y evaluación." + note });
  } finally {
    lock.releaseLock();
  }
}

/* Descargar constancia (matrícula + código recibido por correo) o reenviar el código al correo registrado. */
function redownloadCertificate(payload) {
  const requestId = cleanText(payload.requestId, 80, "folio");
  const key = normalizeKey(cleanText(payload.matricula, 50, "matrícula"));
  const base = { type: "uvp-constancia-result", requestId: requestId };
  const cache = CacheService.getScriptCache();
  const sheet = getCertificateSheet();
  const mine = readCertificateRows(sheet).filter(function (r) { return r.matricula === key; });

  if (payload.reenviar) {
    const correo = String(payload.correo || "").trim().toLowerCase();
    if (cache.get("rescode-" + key)) return Object.assign(base, { ok: false, message: "Ya te reenviamos tu código hace unos minutos. Revisa tu correo (y la carpeta de spam)." });
    const ok = mine.filter(function (r) { return r.estatus === CERT_OK && r.correo.toLowerCase() === correo; });
    if (!ok.length) return Object.assign(base, { ok: false, message: "No encontramos registros de asistencia con esa matrícula y ese correo." });
    ok.forEach(function (r) { sendAttendanceReceipt(r); });
    cache.put("rescode-" + key, "1", 600);
    return Object.assign(base, { ok: true, reenviado: true, message: "Te enviamos tu comprobante y tu código a " + ok[0].correo + "." });
  }

  const fails = Number(cache.get("dlfail-" + key) || 0);
  if (fails >= 6) return Object.assign(base, { ok: false, message: "Demasiados intentos. Espera 15 minutos o escribe a " + CONTACT_EMAIL + "." });
  const code = normalizeCode(payload.codigo);
  const chosen = mine.filter(function (r) { return r.codigoDescarga && r.codigoDescarga === code; })[0];
  if (!chosen) {
    cache.put("dlfail-" + key, String(fails + 1), 900);
    return Object.assign(base, { ok: false, message: "La matrícula o el código de descarga no coinciden. Revisa el correo con tu comprobante." });
  }
  if (chosen.estatus !== CERT_OK) return Object.assign(base, { ok: false, message: "Esta constancia fue revocada. Escribe a " + CONTACT_EMAIL + "." });
  if (!isDownloadOpen(new Date())) return Object.assign(base, { ok: false, pendiente: true, message: "Tu registro está confirmado. Podrás descargar tu constancia a partir del " + downloadDateText() + "." });
  sheet.getRange(chosen.row, C.descargas + 1).setValue(chosen.descargas + 1);
  sheet.getRange(chosen.row, C.ultima + 1).setValue(new Date());
  addHistory(sheet, chosen.row, "Descarga");
  return Object.assign(base, { ok: true, constancia: certificatePayload(chosen) });
}

function verifyFolio(folio) {
  const f = String(folio || "").trim().toUpperCase();
  if (!/^[A-Z0-9-]{8,40}$/.test(f)) return { ok: false, message: "Folio no válido." };
  const r = readCertificateRows(getCertificateSheet()).filter(function (x) { return x.folio.toUpperCase() === f; })[0];
  if (!r || r.estatus !== CERT_OK) return { ok: true, valida: false, message: "No existe una constancia vigente con ese folio." };
  return { ok: true, valida: true, folio: r.folio, nombre: r.nombre, curso: r.curso, horas: r.horas, fechas: r.fechas, emision: formatIsoDate(r.emision) };
}

function dailyRegistrationStats(rows, totalCapacity, campusScope) {
  const days = {};
  const courses = getCourseMap();
  rows.forEach(function (row) {
    if (campusScope && campusKey(row[4]) !== campusKey(campusScope)) return;
    const date = row[0] instanceof Date ? row[0] : new Date(row[0]);
    // Registros históricos sin fecha (auditoría del 8-dic): se agrupan aparte en lugar de romper el reporte.
    const day = isNaN(date.getTime()) ? "Sin fecha" : Utilities.formatDate(date, TZ, "yyyy-MM-dd");
    const person = normalizeKey(row[11]) || normalizeKey(row[3]);
    if (!person) return;
    if (!days[day]) days[day] = { people: {}, docentes: 0, cursos: 0 };
    if (days[day].people[person]) return;
    days[day].people[person] = true;
    days[day].docentes += 1;
    parseIds(row[12]).forEach(function (id) { if (courses[id]) days[day].cursos += 1; });
  });
  let cumulative = 0;
  return Object.keys(days).sort(function (a, b) { return a === "Sin fecha" ? -1 : b === "Sin fecha" ? 1 : a.localeCompare(b); }).map(function (day) {
    const data = days[day];
    cumulative += data.cursos;
    return { fecha: day, docentes: data.docentes, cursos: data.cursos, cursosAcumulados: cumulative,
      ocupacionPct: totalCapacity ? Math.round(cumulative * 10000 / totalCapacity) / 100 : 0 };
  });
}

/* Indicadores del tablero: participantes por día de sesión y por franja, desglose por plantel/división/tipo y traslapes. */
function dashboardExtras(registrations, visibleIds, courses, withNames) {
  const porDia = {}, porFranja = {}, porDivision = {}, porTipo = {}, porNumCursos = {}, porModalidad = { Presencial: 0, Virtual: 0, "Online (plataforma)": 0 };
  const traslapes = [];
  registrations.forEach(function (row) {
    const ids = parseIds(row[12]).filter(function (id) { return visibleIds.indexOf(id) >= 0 && courses[id]; });
    const div = String(row[5] || "Sin dato").replace(/^Otro:.*/, "Otro");
    porDivision[div] = (porDivision[div] || 0) + 1;
    const tipo = String(row[6] || "Sin dato");
    porTipo[tipo] = (porTipo[tipo] || 0) + 1;
    const nk = ids.length >= 6 ? "6+" : String(ids.length);
    porNumCursos[nk] = (porNumCursos[nk] || 0) + 1;
    const person = normalizeKey(row[11]) || String(row[3]).toLowerCase();
    const slots = [];
    ids.forEach(function (id) {
      const c = courses[id];
      porModalidad[c.modality] = (porModalidad[c.modality] || 0) + 1;
      c.meetings.forEach(function (m) {
        const d = porDia[m.date] = porDia[m.date] || { people: {}, sesiones: {}, inscripciones: 0, presencial: 0, virtual: 0 };
        d.people[person] = true; d.sesiones[id] = true; d.inscripciones += 1;
        if (m.modality === "Virtual") d.virtual += 1; else d.presencial += 1;
        const f = m.date + "|" + m.start;
        porFranja[f] = (porFranja[f] || 0) + 1;
        slots.push({ id: id, date: m.date, a: toMinutes(m.start), b: toMinutes(m.end) });
      });
    });
    for (let i = 0; i < slots.length; i++) for (let j = i + 1; j < slots.length; j++) {
      const x = slots[i], y = slots[j];
      if (x.id !== y.id && x.date === y.date && x.a < y.b && y.a < x.b) {
        traslapes.push(withNames ? { nombre: String(row[2]), matricula: String(row[11]), fecha: x.date, cursos: [courses[x.id].title, courses[y.id].title] } : { fecha: x.date });
      }
    }
  });
  return {
    porDia: Object.keys(porDia).sort().map(function (k) { const d = porDia[k]; return { fecha: k, docentes: Object.keys(d.people).length, cursos: Object.keys(d.sesiones).length, inscripciones: d.inscripciones, presencial: d.presencial, virtual: d.virtual }; }),
    porFranja: Object.keys(porFranja).sort().map(function (k) { const p = k.split("|"); return { fecha: p[0], inicio: p[1], inscripciones: porFranja[k] }; }),
    porDivision: porDivision, porTipo: porTipo, porNumCursos: porNumCursos, porModalidad: porModalidad,
    traslapes: traslapes.slice(0, 200), totalTraslapes: traslapes.length
  };
}

function scheduledSessionStats(access, courses, stats) {
  const rows = [];
  visibleCourseIds(access, courses).forEach(function (id) {
    const course = courses[id], enrollment = stats.byCourse[id];
    const meetings = course.meetings.length ? course.meetings : [{ date: "Autogestivo", start: "", end: "", modality: course.modality, room: "Plataforma" }];
    meetings.forEach(function (meeting) {
      rows.push({ cursoId: id, curso: course.title, fecha: meeting.date, inicio: meeting.start, fin: meeting.end,
        modalidad: meeting.modality || course.modality, lugar: meeting.room || "", inscritos: enrollment.inscritos,
        capacidad: enrollment.capacidad, disponibles: enrollment.disponibles,
        ocupacionPct: enrollment.capacidad ? Math.round(enrollment.inscritos * 10000 / enrollment.capacidad) / 100 : 0 });
    });
  });
  return rows.sort(function (a, b) {
    return (a.fecha + a.inicio + a.curso).localeCompare(b.fecha + b.inicio + b.curso, "es");
  });
}

function followupSummary(registrations, visibleIds, courses, stats, certificateRows) {
  const withActivities = registrations.map(function (row) {
    return { row: row, ids: parseIds(row[12]).filter(function (id) { return visibleIds.indexOf(id) >= 0; }) };
  });
  const expected = new Set();
  const concluded = visibleIds.filter(function (id) {
    const meetings = courses[id].meetings;
    if (!meetings.length) return false;
    const last = meetings.reduce(function (a, b) { return (a.date + a.end) > (b.date + b.end) ? a : b; });
    return new Date(last.date + "T" + (last.end || "23:59") + ":00-06:00").getTime() <= Date.now();
  });
  withActivities.forEach(function (person) {
    person.ids.forEach(function (id) {
      if (concluded.indexOf(id) >= 0) expected.add(normalizeKey(person.row[11]) + "|" + id);
    });
  });
  const submitted = new Set(certificateRows.filter(function (r) {
    return r.estatus === CERT_OK && r.inscrito === "Sí";
  }).map(function (r) { return r.matricula + "|" + r.cursoId; }));
  let pending = 0;
  expected.forEach(function (key) { if (!submitted.has(key)) pending += 1; });
  const activityEnrollments = withActivities.reduce(function (total, person) { return total + person.ids.length; }, 0);
  return {
    docentes: registrations.length,
    sinActividades: withActivities.filter(function (person) { return !person.ids.length; }).length,
    confirmados: withActivities.filter(function (person) { return person.ids.length > 0; }).length,
    actividadesInscritas: activityEnrollments,
    cursosConcluidos: concluded.length,
    asistenciaPendiente: pending,
    evaluacionPendiente: pending,
    cursosLlenos: visibleIds.filter(function (id) { return stats.byCourse[id] && stats.byCourse[id].disponibles === 0; }).length
  };
}

/* ===================== PANEL ADMINISTRATIVO ===================== */
function handleAdmin(payload) {
  const requestId = cleanText(payload.requestId, 80, "folio");
  const base = { type: "uvp-admin-result", requestId: requestId };
  const access = checkAdminKey(payload.key);
  const op = String(payload.op || "");
  const expectedRole = String(payload.profile || "");
  if (expectedRole && expectedRole !== access.role) throw new Error("La clave no corresponde al perfil seleccionado.");
  if (access.role === "viewer" && op !== "resumen") throw new Error("El perfil visor solo tiene permiso para consultar indicadores agregados.");
  const courses = getCourseMap();

  if (op === "resumen") {
    const campusScope = access.role === "admin" || access.role === "viewer" ? "" : access.campus;
    const stats = computeStats(campusScope);
    const daily = dailyRegistrationStats(readRegistrations(), stats.cuposProgramados, campusScope);
    const sessions = scheduledSessionStats(access, courses, stats);
    const inScope = function (campus) {
      return access.role === "admin" || access.role === "viewer" || (!!access.campus && campusKey(access.campus) === campusKey(campus));
    };
    const registrations = readRegistrations().filter(function (r) { return inScope(r[4]); });
    const certificateRows = readCertificateRows(getCertificateSheet()).filter(function (r) { return inScope(r.plantel); });
    const certs = access.role === "viewer" ? [] : certificateRows;
    const per = {};
    certs.forEach(function (r) {
      const p = per[r.cursoId] = per[r.cursoId] || { emitidas: 0, revocadas: 0, n: 0, suma: [0, 0, 0, 0, 0] };
      if (r.estatus === CERT_OK) p.emitidas += 1; else p.revocadas += 1;
      p.n += 1;
      r.respuestas.forEach(function (a, i) { p.suma[i] += i < 3 ? (Number(a) || 0) : (LIKERT.indexOf(a) >= 0 ? 5 - LIKERT.indexOf(a) : 0); });
    });
    const courseIds = visibleCourseIds(access, courses);
    const followup = followupSummary(registrations, courseIds, courses, stats, certificateRows);
    const extras = dashboardExtras(registrations, courseIds, courses, access.role !== "viewer");
    const tlx = !campusScope || campusKey(campusScope) === campusKey("Tlaxcala") ? tlaxcalaSummary(readTlaxcala()) : null;
    const testResetAllowed = access.role === "admin" && PropertiesService.getScriptProperties().getProperty("ALLOW_TEST_RESET") === "true";
    return Object.assign(base, { ok: true, role: access.role, campus: access.campus || "", canReset: testResetAllowed,
      stats: stats, daily: daily, ventana: getPublicConfig(), preguntas: SURVEY_LABELS,
      sessions: sessions, seguimiento: followup, extras: extras, tlaxcala: tlx,
      cierres: (function () { const o = {}; ["Puebla", "Tlaxcala", "Tehuacán"].forEach(function (c) { o[c] = { cierre: registrationCloseFor(c), abierta: isRegistrationOpen(new Date(), c) }; }); return o; })(),
      cursos: courseIds.map(function (id) { return Object.assign({}, courses[id], stats.byCourse[id], { cert: per[id] || null }); }),
      codigos: access.role === "viewer" ? [] : readCodes().map(function (c) {
        return { codigo: c.codigo, cursoId: c.cursoId, curso: c.curso, fecha: c.fecha, horario: c.horario, horas: c.horas,
          clasificacion: courses[c.cursoId] ? clasificar(courses[c.cursoId]).tipo : "REVISIÓN", activo: c.activo,
          inicio: c.inicio ? c.inicio.toISOString() : "", cierre: c.cierre ? c.cierre.toISOString() : "", emitidas: (per[c.cursoId] || {}).emitidas || 0 };
      }).filter(function (c) { return courseIds.indexOf(c.cursoId) >= 0; }),
      totales: { emitidas: certificateRows.filter(function (r) { return r.estatus === CERT_OK; }).length, revocadas: certificateRows.filter(function (r) { return r.estatus !== CERT_OK; }).length } });
  }

  if (op === "registros") {
    const id = canonicalCourseId(payload.cursoId || "");
    if (id && (!courses[id] || !visibleCourseIds(access, courses).includes(id))) throw new Error("No tienes permiso para consultar las constancias de este curso.");
    const rows = readCertificateRows(getCertificateSheet()).filter(function (r) {
      return canAccessCampus(access, r.plantel) && (!id || r.cursoId === id);
    });
    return Object.assign(base, { ok: true, registros: rows.map(function (r) {
      return { folio: r.folio, registro: r.registro ? new Date(r.registro).toISOString() : "", nombre: r.nombre, matricula: r.matriculaTexto, correo: r.correo,
        plantel: r.plantel, division: r.division, cursoId: r.cursoId, curso: r.curso, fechas: r.fechas, horas: r.horas, tipo: r.tipo, estatus: r.estatus, inscrito: r.inscrito,
        emision: formatIsoDate(r.emision), descargas: r.descargas, respuestas: r.respuestas, aprendizaje: r.aprendizaje, sugeridos: r.sugeridos, historial: r.historial };
    }) });
  }

  if (op === "inscritos") {
    return Object.assign(base, { ok: true, inscritos: readRegistrations().filter(function (r) {
      return canAccessCampus(access, r[4]);
    }).map(function (r) {
      const ids = parseIds(r[12]);
      return { nombre: r[2], correo: r[3], matricula: String(r[11]), plantel: r[4], division: r[5], tipo: r[6], total: ids.length, ids: ids, cursos: courseDetail(ids, courses),
        registro: r[0] instanceof Date ? fmtDateTime(r[0]) : String(r[0]), actualizado: r[16] instanceof Date ? fmtDateTime(r[16]) : "" };
    }) });
  }

  if (op === "automatizaciones") {
    if (access.role !== "admin") throw new Error("Solo coordinación general consulta las automatizaciones.");
    const names = { enviarEnlacesZoom: "Envío de ligas de Zoom (07:00)", enviarRecordatorios: "Recordatorio el día previo (17:00)",
      enviarResumenDiario: "Resumen diario a coordinación (20:00)", crearRespaldo: "Respaldo de la hoja en Drive (23:00)" };
    const active = {};
    ScriptApp.getProjectTriggers().forEach(function (t) { active[t.getHandlerFunction()] = true; });
    let quota = null;
    try { quota = MailApp.getRemainingDailyQuota(); } catch (e) { quota = null; }
    return Object.assign(base, { ok: true, correoResumen: ADMIN_DIGEST_EMAIL, cuotaCorreo: quota,
      tareas: Object.keys(names).map(function (k) { return { funcion: k, nombre: names[k], activa: !!active[k] }; }) });
  }

  if (op === "tlaxcala") {
    if (!canAccessCampus(access, "Tlaxcala")) throw new Error("No tienes permiso para consultar la lista de Tlaxcala.");
    return Object.assign(base, { ok: true, lista: readTlaxcala() });
  }

  if (op === "tlaxcalaImportar") {
    if (access.role !== "admin") throw new Error("Solo coordinación general puede cargar la lista de Tlaxcala.");
    const filas = Array.isArray(payload.filas) ? payload.filas : [];
    if (!filas.length || filas.length > 2000) throw new Error("La lista está vacía o es demasiado grande.");
    const data = filas.map(function (r) {
      if (!Array.isArray(r)) throw new Error("Formato de lista no válido.");
      const row = TLAX_HEADERS.map(function (_, i) { return safeCellValue(String(r[i] == null ? "" : r[i]).slice(0, 600)); });
      if (!row[0]) throw new Error("Hay una fila sin nombre.");
      return row;
    });
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const sheet = getTlaxcalaSheet();
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (sheet.getLastRow() > 1) sheet.copyTo(ss).setName(TLAX_SHEET + " respaldo " + Utilities.formatDate(new Date(), TZ, "yyyyMMdd-HHmmss"));
      if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, TLAX_HEADERS.length).clearContent();
      sheet.getRange(2, 1, data.length, TLAX_HEADERS.length).setValues(data);
      logChange("Carga de lista", "Panel", "", "", "Tlaxcala", [], [], data.length + " docentes (presencial)");
      const fresh = refreshStatsCache();
      return Object.assign(base, { ok: true, stats: fresh, message: "Lista de Tlaxcala cargada: " + data.length + " docentes. La anterior quedó en una pestaña de respaldo." });
    } finally { lock.releaseLock(); }
  }

  if (op === "bitacora") {
    return Object.assign(base, { ok: true, bitacora: readLog(300).filter(function (r) { return access.role === "admin" || !r.plantel || canAccessCampus(access, r.plantel); }) });
  }

  if (op === "estatus") {
    const estatus = String(payload.estatus || "");
    if ([CERT_OK, CERT_REVOKED].indexOf(estatus) < 0) throw new Error("Estatus no válido.");
    const folios = (payload.folios || []).map(String);
    const sheet = getCertificateSheet();
    let n = 0;
    readCertificateRows(sheet).forEach(function (r) {
      if (!canAccessCampus(access, r.plantel) || folios.indexOf(r.folio) < 0 || r.estatus === estatus) return;
      sheet.getRange(r.row, C.estatus + 1).setValue(estatus);
      addHistory(sheet, r.row, (estatus === CERT_OK ? "Restablecida" : "Revocada") + " (panel)" + (payload.nota ? " · " + String(payload.nota).slice(0, 140) : ""));
      n += 1;
    });
    return Object.assign(base, { ok: true, message: "Registros actualizados: " + n + "." });
  }

  if (op === "corregir") {
    const folio = String(payload.folio || "");
    const nombre = cleanText(payload.nombre, 120, "nombre");
    const sheet = getCertificateSheet();
    const r = readCertificateRows(sheet).filter(function (x) { return x.folio === folio; })[0];
    if (!r || !canAccessCampus(access, r.plantel)) throw new Error("No existe ese folio o no tienes permiso para modificarlo.");
    sheet.getRange(r.row, C.nombre + 1).setValue(safeCellValue(nombre));
    addHistory(sheet, r.row, "Corrección autorizada de nombre: «" + r.nombre + "» → «" + nombre + "»");
    return Object.assign(base, { ok: true, message: "Nombre corregido. La próxima descarga usará el nombre nuevo." });
  }

  if (op === "codigo") {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const sheet = getCodesSheet();
      const codes = readCodes();
      const code = normalizeCode(payload.codigo || "");
      const target = codes.filter(function (c) { return c.codigo === code; })[0];
      const used = {}; codes.forEach(function (c) { used[c.codigo] = true; });
      if (payload.accion === "nuevo") {
        const c = courses[canonicalCourseId(payload.cursoId || "")];
        if (!c || !visibleCourseIds(access, courses).includes(c.id)) throw new Error("Elige un curso de tu plantel.");
        const nuevo = newCode(used);
        const last = c.meetings[c.meetings.length - 1];
        sheet.appendRow([nuevo, c.id, c.title, c.meetings.map(function (m) { return m.date; }).join(" y ") || "Autogestivo",
          last ? last.start + "-" + last.end : "Autogestivo", c.hours, clasificar(c).tipo, payload.inicio ? new Date(payload.inicio) : "", payload.cierre ? new Date(payload.cierre) : "", "SI"]);
        return Object.assign(base, { ok: true, codigo: nuevo, message: "Código creado: " + nuevo });
      }
      if (!target) throw new Error("No existe ese código.");
      if (!visibleCourseIds(access, courses).includes(target.cursoId)) throw new Error("No tienes permiso para modificar este código.");
      if (payload.accion === "regenerar") {
        const nuevo = newCode(used);
        sheet.getRange(target.row, 1).setValue(nuevo);
        return Object.assign(base, { ok: true, codigo: nuevo, message: "Código reemplazado. El anterior (" + code + ") ya no funciona." });
      }
      sheet.getRange(target.row, 10).setValue(payload.activo ? "SI" : "NO");
      sheet.getRange(target.row, 8).setValue(payload.inicio ? new Date(payload.inicio) : "");
      sheet.getRange(target.row, 9).setValue(payload.cierre ? new Date(payload.cierre) : "");
      return Object.assign(base, { ok: true, message: "Código " + code + " actualizado." });
    } finally { lock.releaseLock(); }
  }

  if (op === "inscritoGuardar") {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const rows = readRegistrations();
      const found = findRegistration(rows, payload.matricula);
      const ids = (Array.isArray(payload.cursos) ? payload.cursos : []).map(canonicalCourseId);
      if (!ids.length) throw new Error("Deja al menos una actividad. Para cancelar la inscripción usa «Cancelar y archivar».");
      if (new Set(ids).size !== ids.length) throw new Error("Hay cursos repetidos.");
      ids.forEach(function (id) { if (!courses[id]) throw new Error("Curso no válido: " + id); });
      if (!payload.ignorarTraslapes) validateNoOverlaps(ids, courses);
      if (!payload.ignorarCupo) {
        const usage = {};
        rows.forEach(function (row, i) { if (i !== found) parseIds(row[12]).forEach(function (id) { usage[id] = (usage[id] || 0) + 1; }); });
        const full = ids.filter(function (id) { return (usage[id] || 0) >= courses[id].capacity; });
        if (full.length) throw new Error("Sin lugares en: " + full.map(function (id) { return "«" + courses[id].title + "»"; }).join(", ") + ". Marca «Permitir sin cupo» si quieres hacerlo de todos modos.");
      }
      const nombre = payload.nombre ? cleanText(payload.nombre, 120, "nombre") : String(rows[found][2]);
      const correo = payload.correo ? cleanText(payload.correo, 160, "correo") : String(rows[found][3]);
      if (!isValidEmail(correo)) throw new Error("El correo no es válido.");
      if (!canAccessCampus(access, rows[found][4])) throw new Error("No tienes permiso para modificar esta inscripción.");
      if (ids.some(function (id) { return !isCourseAvailableAt(courses[id], rows[found][4]); })) {
        throw new Error("La selección contiene cursos que no pertenecen al plantel de esta inscripción.");
      }
      const sheet = getRegistrationSheet();
      const r = found + 2;
      const before = parseIds(rows[found][12]);
      sheet.getRange(r, 3, 1, 2).setValues([[safeCellValue(nombre), safeCellValue(correo)]]);
      sheet.getRange(r, 13).setValue(JSON.stringify(ids));
      sheet.getRange(r, 15, 1, 3).setValues([[courseDetail(ids, courses), ids.length, new Date()]]);
      logChange("Modificación", "Panel (" + (access.role === "admin" ? "coordinación general" : access.campus) + ")", rows[found][11], nombre, rows[found][4], before, ids,
        (payload.ignorarCupo ? "Sin validar cupo. " : "") + (payload.ignorarTraslapes ? "Sin validar traslapes." : ""));
      const fresh = syncEnrollmentViews();
      let note = "";
      if (payload.avisar) {
        try { sendAgendaEmail(correo, nombre, ids, courses, "update"); note = " Se envió el correo con su nueva agenda."; }
        catch (err) { note = " No se pudo enviar el correo."; }
      }
      return Object.assign(base, { ok: true, stats: fresh, message: "Inscripción de " + nombre + " actualizada: " + ids.length + " curso(s)." + note });
    } finally { lock.releaseLock(); }
  }

  if (op === "inscritoEliminar") {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const rows = readRegistrations();
      const found = findRegistration(rows, payload.matricula);
      const nombre = String(rows[found][2]);
      if (!canAccessCampus(access, rows[found][4])) throw new Error("No tienes permiso para cancelar esta inscripción.");
      archiveCancelledRegistration(rows[found], "Cancelación desde el panel");
      logChange("Cancelación", "Panel (" + (access.role === "admin" ? "coordinación general" : access.campus) + ")", rows[found][11], nombre, rows[found][4], parseIds(rows[found][12]), [], "Archivada en «Inscripciones canceladas»");
      getRegistrationSheet().getRange(found + 2, 1, 1, HEADERS.length).clearContent();
      compactarInscripciones();
      const fresh = syncEnrollmentViews();
      return Object.assign(base, { ok: true, stats: fresh, message: "Se eliminó la inscripción de " + nombre + ". Sus lugares quedaron libres." });
    } finally { lock.releaseLock(); }
  }

  if (op === "reiniciar") {
    if (access.role !== "admin") throw new Error("Solo administración puede acceder a esta operación.");
    if (PropertiesService.getScriptProperties().getProperty("ALLOW_TEST_RESET") !== "true") {
      throw new Error("El reinicio está deshabilitado. Los registros históricos se conservan; no se habilita para datos reales.");
    }
    if (String(payload.confirmacion || "").trim().toUpperCase() !== "REINICIAR") throw new Error("Escribe REINICIAR para confirmar.");
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const stamp = Utilities.formatDate(new Date(), TZ, "yyyyMMdd-HHmmss");
      const done = [];
      const wipe = function (sheet, label, cols) {
        const n = sheet.getLastRow() - 1;
        if (n < 1) return;
        sheet.copyTo(ss).setName("Respaldo " + label + " " + stamp);
        sheet.getRange(2, 1, n, cols).clearContent();
        done.push(n + " de " + label);
      };
      wipe(getRegistrationSheet(), "inscripciones", HEADERS.length);
      if (payload.constancias) wipe(getCertificateSheet(), "constancias", CERT_HEADERS.length);
      if (payload.zoom) wipe(getZoomLog(), "envíos Zoom", 3);
      const fresh = syncEnrollmentViews();
      return Object.assign(base, { ok: true, stats: fresh, message: done.length
        ? "Listo: se reiniciaron " + done.join(", ") + ". Quedó una copia en pestañas «Respaldo …» (puedes borrarlas)." : "No había nada que reiniciar." });
    } finally { lock.releaseLock(); }
  }

  if (op === "constanciaPrueba") {
    const cursoId = canonicalCourseId(payload.cursoId || "");
    const c = courses[cursoId];
    if (!c) throw new Error("Elige un curso.");
    const matricula = cleanText(payload.matricula, 50, "matrícula");
    const key = normalizeKey(matricula);
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const sheet = getCertificateSheet();
      const rows = readCertificateRows(sheet);
      let r = rows.filter(function (x) { return x.matricula === key && x.cursoId === cursoId; })[0];
      const reg = readRegistrations().filter(function (x) { return normalizeKey(x[11]) === key; })[0];
      if (access.role !== "admin" &&
          (!reg || !canAccessCampus(access, reg[4]) || !isCourseAvailableAt(c, reg[4]) || (r && !canAccessCampus(access, r.plantel)))) {
        throw new Error("No tienes permiso para generar una constancia de prueba para esta persona o curso.");
      }
      if (!r) {
        const nombre = cleanText(payload.nombre || (reg && reg[2]) || "", 120, "nombre");
        const code = readCodes().filter(function (x) { return x.cursoId === cursoId; })[0];
        const last = c.meetings[c.meetings.length - 1];
        const folio = newFolio(rows);
        const row = [new Date(), folio, safeCellValue(nombre), safeCellValue(matricula), code ? code.codigo : "PRUEBA", cursoId, c.title,
          c.meetings.map(function (m) { return m.date; }).join(" y ") || "Autogestivo", last ? last.start + "-" + last.end : "Autogestivo", c.hours,
          clasificar(c).tipo, plantillaPara(c), CERT_OK, last ? new Date(last.date + "T12:00:00-06:00") : new Date(),
          reg && parseIds(reg[12]).indexOf(cursoId) >= 0 ? "Sí" : "No", 5, 5, 5, LIKERT[0], LIKERT[0], "Constancia de prueba generada desde el panel", "", 0, "",
          Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm") + " · CONSTANCIA DE PRUEBA generada desde el panel",
          safeCellValue(reg ? reg[3] : ""), safeCellValue(reg ? reg[4] : ""), safeCellValue(reg ? reg[5] : ""), newDownloadCode(rows), "No"];
        sheet.getRange(sheet.getLastRow() + 1, C.matricula + 1).setNumberFormat("@");
        sheet.appendRow(row);
        SpreadsheetApp.flush();
        r = readCertificateRows(sheet).filter(function (x) { return x.folio === folio; })[0];
      }
      return Object.assign(base, { ok: true, constancia: certificatePayload(r, c), folio: r.folio, codigoDescarga: r.codigoDescarga,
        message: "Constancia de prueba lista (folio " + r.folio + ")." });
    } finally { lock.releaseLock(); }
  }

  if (op === "lote") {
    const id = canonicalCourseId(payload.cursoId || "");
    if (!courses[id] || !visibleCourseIds(access, courses).includes(id)) throw new Error("No tienes permiso para descargar constancias de este curso.");
    const rows = readCertificateRows(getCertificateSheet()).filter(function (r) {
      return canAccessCampus(access, r.plantel) && r.cursoId === id && r.estatus === CERT_OK;
    });
    return Object.assign(base, { ok: true, constancias: rows.map(function (r) { return certificatePayload(r, courses[id]); }) });
  }

  throw new Error("Operación no reconocida.");
}

/* Posición (0-based) de la inscripción de una matrícula; falla si no existe o está repetida. */
function findRegistration(rows, matricula) {
  const key = normalizeKey(matricula);
  const idx = [];
  rows.forEach(function (r, i) { if (normalizeKey(r[11]) === key) idx.push(i); });
  if (!idx.length) throw new Error("No existe una inscripción con esa matrícula.");
  if (idx.length > 1) throw new Error("Hay registros repetidos con esa matrícula; corrígelo directamente en la hoja.");
  return idx[0];
}

/* Quita las filas vacías que dejó una eliminación para que la hoja siga continua. */
function compactarInscripciones() {
  const sheet = getRegistrationSheet();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const all = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const keep = all.filter(function (r) { return r.some(function (v) { return String(v) !== ""; }); });
  if (keep.length === all.length) return;
  sheet.getRange(2, 1, all.length, HEADERS.length).clearContent();
  if (keep.length) sheet.getRange(2, 1, keep.length, HEADERS.length).setValues(keep);
}

function checkAdminKey(key) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("admin-fails") || 0);
  if (fails >= 8) throw new Error("Demasiados intentos. Espera 15 minutos.");
  const properties = PropertiesService.getScriptProperties();
  const real = properties.getProperty("ADMIN_KEY") || "";
  const coordinatorHashes = JSON.parse(properties.getProperty("COORDINATOR_KEY_HASHES") || "{}");
  const viewerHash = properties.getProperty("VIEWER_KEY_HASH") || "";
  const supplied = String(key || "");
  if (real && supplied === real) {
    cache.remove("admin-fails");
    return { role: "admin", campus: "" };
  }
  if (supplied) {
    const digest = hashCoordinatorKey(supplied);
    const campuses = ["Puebla", "Tlaxcala", "Tehuacán"];
    for (let i = 0; i < campuses.length; i++) {
      if (coordinatorHashes[campuses[i]] && coordinatorHashes[campuses[i]] === digest) {
        cache.remove("admin-fails");
        return { role: "coordinator", campus: campuses[i] };
      }
    }
    if (viewerHash && viewerHash === digest) {
      cache.remove("admin-fails");
      return { role: "viewer", campus: "" };
    }
  }
  if (!real && !Object.keys(coordinatorHashes).length && !viewerHash) {
    throw new Error("Configura la clave administrativa desde el menú Jornada UVP de la hoja.");
  }
  cache.put("admin-fails", String(fails + 1), 900);
  throw new Error("Clave incorrecta.");
}

/* ===================== UTILIDADES ===================== */
function siteBase() { return SITE_URL.indexOf("http") === 0 ? SITE_URL.replace(/index\.html$/, "").replace(/\/?$/, "/") : ""; }
function toast(msg) { try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, "Jornada UVP", 8); } catch (e) { /* sin interfaz */ } console.log(msg); }
function isValidEmail(v) { return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(v || "").trim()); }   // cualquier dominio
function normalizeCode(v) { return String(v == null ? "" : v).trim().toUpperCase().replace(/\s+/g, ""); }
/* Matrícula/clave comparable: sin espacios, en mayúsculas y sin ceros a la izquierda si es solo números (Sheets los quita al guardar). */
function normalizeKey(v) {
  const t = String(v == null ? "" : v).trim().toUpperCase().replace(/\s+/g, "");
  return /^\d+$/.test(t) ? t.replace(/^0+(?=\d)/, "") : t;
}
function fmtIso(iso) {
  const meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
  const p = String(iso).split("-");
  return p.length === 3 ? Number(p[2]) + " de " + meses[Number(p[1]) - 1] + " de " + p[0] : String(iso);
}
function formatIsoDate(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, "yyyy-MM-dd") : String(v == null ? "" : v).slice(0, 10); }
function fmtDateTime(d) { return Utilities.formatDate(d, TZ, "dd/MM/yyyy HH:mm"); }
function toDateValue(v) {
  if (v instanceof Date) return v;
  let t = String(v == null ? "" : v).trim();
  if (!t) return null;
  t = t.replace(" ", "T");
  if (/^\d{4}-\d{2}-\d{2}$/.test(t)) t += "T00:00";
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(t)) t += ":00";
  if (!/([zZ]|[+-]\d\d:?\d\d)$/.test(t)) t += "-06:00";
  const d = new Date(t);
  return isNaN(d.getTime()) ? null : d;
}
function cleanText(v, max, label) {
  const t = String(v == null ? "" : v).trim();
  if (!t || t.length > max) throw new Error("Revisa el campo " + label + ".");
  return t;
}
function safeCellValue(v) { const t = String(v == null ? "" : v).trim(); return /^[=+\-@]/.test(t) ? "'" + t : t; }
function parseIds(v) {
  if (!v) return [];
  try { const p = JSON.parse(String(v)); return Array.isArray(p) ? p.map(canonicalCourseId) : []; } catch (e) { return []; }
}
function escapeHtml(v) {
  return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; });
}
