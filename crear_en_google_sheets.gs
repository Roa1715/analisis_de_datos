/**
 * ============================================================================
 * RIWI ASISTENCIA — CONSTRUCCIÓN AUTOMÁTICA DE BD EN GOOGLE SHEETS + FORM
 * ============================================================================
 * Módulo: Análisis de Datos (Semana 01 — Trayecto 2)
 * Cumplimiento Ley 1581 de 2012: 100% datos ficticios (sin cédulas ni teléfonos).
 *
 * CÓMO USAR:
 * 1. Abre una Hoja de cálculo de Google en blanco (https://sheets.new).
 * 2. Ve a: Extensiones › Apps Script.
 * 3. Borra el código de ejemplo, pega TODO este archivo y haz clic en Guardar.
 * 4. En la barra superior selecciona `construirBaseDeDatosRiwi` y haz clic en Ejecutar.
 *    (Autoriza los permisos solicitados la primera vez).
 * 5. Opcional (Paso 3 de la guía): selecciona `crearFormularioAsistencia` y haz clic
 *    en Ejecutar para crear y vincular automáticamente el Google Form «Registro de asistencia».
 */

function construirBaseDeDatosRiwi() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.rename("Riwi_Asistencia_BD");
  ss.setSpreadsheetLocale("es_CO");
  ss.setSpreadsheetTimeZone("America/Bogota");

  // 1. Crear / limpiar las 6 hojas exactas
  var nombresHojas = ["Coders", "Clanes", "Sesiones", "Asistencias", "Catalogos", "KPIs"];
  var hojas = {};
  nombresHojas.forEach(function(nombre) {
    var sh = ss.getSheetByName(nombre);
    if (!sh) {
      sh = ss.insertSheet(nombre);
    } else {
      sh.clear();
      sh.clearConditionalFormatRules();
      sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function(p) { p.remove(); });
    }
    hojas[nombre] = sh;
  });

  // Eliminar hoja inicial por defecto ("Hoja 1" / "Sheet1") si sobra
  ss.getSheets().forEach(function(sh) {
    if (nombresHojas.indexOf(sh.getName()) === -1) {
      ss.deleteSheet(sh);
    }
  });

  // ==========================================================================
  // HOJA 1: Coders (30 coders ficticios C001-C030)
  // ==========================================================================
  var shCoders = hojas["Coders"];
  var headersCoders = [["CoderID", "Nombre ficticio", "Clan", "Cohorte", "Jornada", "Ruta", "Estado"]];
  var datosCoders = [["C001", "Valentina Gómez Ruiz", "Turing", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C002", "Mateo Salazar Ríos", "Turing", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C003", "Luciana Herrera Castro", "Turing", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C004", "Santiago Morales Vega", "Turing", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C005", "Isabella Rojas Pardo", "Turing", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C006", "Sebastián Navarro Gil", "Turing", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C007", "Mariana Delgado Ortiz", "Turing", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C008", "Alejandro Vargas Peña", "Turing", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C009", "Camila Mendoza Silva", "Turing", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C010", "Daniel Quintero León", "Turing", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C011", "Nicolás Ospina Cruz", "Ritchie", "Cohorte 4", "Tarde", "Desarrollo Web", "Activo"], ["C012", "Sofía Benítez Arias", "Ritchie", "Cohorte 4", "Tarde", "IA y Datos", "Activo"], ["C013", "Samuel Cárdenas Mora", "Ritchie", "Cohorte 4", "Tarde", "Desarrollo Web", "Activo"], ["C014", "Gabriela Suárez Nieto", "Ritchie", "Cohorte 4", "Tarde", "IA y Datos", "Activo"], ["C015", "Emiliano Torres Mejía", "Ritchie", "Cohorte 4", "Tarde", "Desarrollo Web", "Activo"], ["C016", "Valeria Ramírez Soto", "Ritchie", "Cohorte 4", "Tarde", "IA y Datos", "Activo"], ["C017", "Tomás Montoya Franco", "Ritchie", "Cohorte 4", "Tarde", "Desarrollo Web", "Activo"], ["C018", "Antonella Patiño Londoño", "Ritchie", "Cohorte 4", "Tarde", "IA y Datos", "Activo"], ["C019", "Jerónimo Bedoya Marín", "Ritchie", "Cohorte 4", "Tarde", "Desarrollo Web", "Activo"], ["C020", "Sara Muñoz Correa", "Ritchie", "Cohorte 4", "Tarde", "IA y Datos", "Activo"], ["C021", "Juan José Álvarez Pérez", "Lovelace", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C022", "Manuela Zapata Giraldo", "Lovelace", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C023", "Martín Arango Botero", "Lovelace", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C024", "Salomé Echavarría Duque", "Lovelace", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C025", "David Escobar Uribe", "Lovelace", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C026", "Laura Castaño Posada", "Lovelace", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C027", "Felipe Rendón Ocampo", "Lovelace", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C028", "Juliana Agudelo Villa", "Lovelace", "Cohorte 4", "Mañana", "IA y Datos", "Activo"], ["C029", "Andrés Felipe Cano Mesa", "Lovelace", "Cohorte 4", "Mañana", "Desarrollo Web", "Activo"], ["C030", "Paula Andrea Vélez Hoyos", "Lovelace", "Cohorte 4", "Mañana", "IA y Datos", "Activo"]];
  shCoders.getRange(1, 1, 1, 7).setValues(headersCoders);
  shCoders.getRange(2, 1, datosCoders.length, 7).setValues(datosCoders);
  estilizarTabla_(shCoders, 1, 7, datosCoders.length + 1);

  // ==========================================================================
  // HOJA 2: Clanes (3 clanes)
  // ==========================================================================
  var shClanes = hojas["Clanes"];
  var headersClanes = [["Clan", "TL", "Jornada"]];
  var datosClanes = [["Turing", "Camila Restrepo", "Mañana"], ["Ritchie", "Andrés Mejía", "Tarde"], ["Lovelace", "Sofía Cardona", "Mañana"]];
  shClanes.getRange(1, 1, 1, 3).setValues(headersClanes);
  shClanes.getRange(2, 1, datosClanes.length, 3).setValues(datosClanes);
  estilizarTabla_(shClanes, 1, 3, datosClanes.length + 1);

  // ==========================================================================
  // HOJA 3: Sesiones (12 sesiones Sep 2026)
  // ==========================================================================
  var shSesiones = hojas["Sesiones"];
  var headersSesiones = [["SesionID", "Fecha", "Jornada", "HoraInicio", "Tipo"]];
  var rawSesiones = [["S01", "2026-09-02", "Mañana", "08:00", "Presencial"], ["S02", "2026-09-04", "Tarde", "14:00", "Taller"], ["S03", "2026-09-07", "Mañana", "08:00", "Presencial"], ["S04", "2026-09-09", "Tarde", "14:00", "Taller"], ["S05", "2026-09-11", "Mañana", "08:00", "Review"], ["S06", "2026-09-14", "Tarde", "14:00", "Presencial"], ["S07", "2026-09-16", "Mañana", "08:00", "Taller"], ["S08", "2026-09-18", "Tarde", "14:00", "Review"], ["S09", "2026-09-21", "Mañana", "08:00", "Presencial"], ["S10", "2026-09-23", "Tarde", "14:00", "Taller"], ["S11", "2026-09-25", "Mañana", "08:00", "Review"], ["S12", "2026-09-28", "Tarde", "14:00", "Presencial"]];
  var datosSesiones = rawSesiones.map(function(r) {
    var p = r[1].split("-");
    return [r[0], new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])), r[2], r[3], r[4]];
  });
  shSesiones.getRange(1, 1, 1, 5).setValues(headersSesiones);
  shSesiones.getRange(2, 1, datosSesiones.length, 5).setValues(datosSesiones);
  shSesiones.getRange(2, 2, datosSesiones.length, 1).setNumberFormat("yyyy-mm-dd");
  estilizarTabla_(shSesiones, 1, 5, datosSesiones.length + 1);

  // ==========================================================================
  // HOJA 5: Catalogos (antes de validaciones) + Protección
  // ==========================================================================
  var shCatalogos = hojas["Catalogos"];
  var datosCatalogos = [
    ["Estados", "Jornadas", "Rutas"],
    ["Presente", "Mañana", "Desarrollo Web"],
    ["Tarde", "Tarde", "IA y Datos"],
    ["Ausente", "", ""],
    ["Excusa", "", ""]
  ];
  shCatalogos.getRange(1, 1, datosCatalogos.length, 3).setValues(datosCatalogos);
  estilizarTabla_(shCatalogos, 1, 3, datosCatalogos.length);
  var proteccion = shCatalogos.protect().setDescription("Protección de catálogos maestros Riwi");
  proteccion.setWarningOnly(true);

  // ==========================================================================
  // HOJA 4: Asistencias (360 registros + Columnas calculadas I, J, K + Validaciones)
  // ==========================================================================
  var shAsist = hojas["Asistencias"];
  var headersAsist = [[
    "RegistroID", "Fecha", "SesionID", "CoderID", "Estado",
    "HoraLlegada", "MinutosTarde", "Justificacion",
    "Clan", "DiaSemana", "EsAsistencia"
  ]];
  var rawAsist = [["A001", "2026-09-02", "S01", "C001", "Presente", "07:57", 0, ""], ["A002", "2026-09-02", "S01", "C002", "Presente", "07:57", 0, ""], ["A003", "2026-09-02", "S01", "C003", "Presente", "07:53", 0, ""], ["A004", "2026-09-02", "S01", "C004", "Presente", "07:56", 0, ""], ["A005", "2026-09-02", "S01", "C005", "Presente", "07:56", 0, ""], ["A006", "2026-09-02", "S01", "C006", "Presente", "07:50", 0, ""], ["A007", "2026-09-02", "S01", "C007", "Presente", "07:58", 0, ""], ["A008", "2026-09-02", "S01", "C008", "Presente", "07:55", 0, ""], ["A009", "2026-09-02", "S01", "C009", "Presente", "07:55", 0, ""], ["A010", "2026-09-02", "S01", "C010", "Presente", "07:57", 0, ""], ["A011", "2026-09-02", "S01", "C011", "Tarde", "14:22", 22, ""], ["A012", "2026-09-02", "S01", "C012", "Tarde", "14:20", 20, ""], ["A013", "2026-09-02", "S01", "C013", "Presente", "13:57", 0, ""], ["A014", "2026-09-02", "S01", "C014", "Presente", "13:55", 0, ""], ["A015", "2026-09-02", "S01", "C015", "Ausente", "", 0, ""], ["A016", "2026-09-02", "S01", "C016", "Tarde", "14:19", 19, ""], ["A017", "2026-09-02", "S01", "C017", "Presente", "13:56", 0, ""], ["A018", "2026-09-02", "S01", "C018", "Presente", "13:56", 0, ""], ["A019", "2026-09-02", "S01", "C019", "Tarde", "14:08", 8, ""], ["A020", "2026-09-02", "S01", "C020", "Presente", "13:54", 0, ""], ["A021", "2026-09-02", "S01", "C021", "Presente", "07:58", 0, ""], ["A022", "2026-09-02", "S01", "C022", "Presente", "07:53", 0, ""], ["A023", "2026-09-02", "S01", "C023", "Presente", "07:51", 0, ""], ["A024", "2026-09-02", "S01", "C024", "Presente", "07:54", 0, ""], ["A025", "2026-09-02", "S01", "C025", "Tarde", "08:16", 16, ""], ["A026", "2026-09-02", "S01", "C026", "Presente", "07:56", 0, ""], ["A027", "2026-09-02", "S01", "C027", "Presente", "07:58", 0, ""], ["A028", "2026-09-02", "S01", "C028", "Tarde", "08:15", 15, ""], ["A029", "2026-09-02", "S01", "C029", "Presente", "07:55", 0, ""], ["A030", "2026-09-02", "S01", "C030", "Excusa", "", 0, "Examen diagnóstico de salud"], ["A031", "2026-09-04", "S02", "C001", "Presente", "07:58", 0, ""], ["A032", "2026-09-04", "S02", "C002", "Presente", "08:00", 0, ""], ["A033", "2026-09-04", "S02", "C003", "Presente", "07:54", 0, ""], ["A034", "2026-09-04", "S02", "C004", "Presente", "07:52", 0, ""], ["A035", "2026-09-04", "S02", "C005", "Presente", "07:55", 0, ""], ["A036", "2026-09-04", "S02", "C006", "Excusa", "", 0, "Examen diagnóstico de salud"], ["A037", "2026-09-04", "S02", "C007", "Presente", "07:50", 0, ""], ["A038", "2026-09-04", "S02", "C008", "Presente", "07:51", 0, ""], ["A039", "2026-09-04", "S02", "C009", "Presente", "07:50", 0, ""], ["A040", "2026-09-04", "S02", "C010", "Presente", "07:57", 0, ""], ["A041", "2026-09-04", "S02", "C011", "Presente", "13:55", 0, ""], ["A042", "2026-09-04", "S02", "C012", "Ausente", "", 0, ""], ["A043", "2026-09-04", "S02", "C013", "Presente", "13:57", 0, ""], ["A044", "2026-09-04", "S02", "C014", "Presente", "13:53", 0, ""], ["A045", "2026-09-04", "S02", "C015", "Presente", "13:52", 0, ""], ["A046", "2026-09-04", "S02", "C016", "Presente", "13:57", 0, ""], ["A047", "2026-09-04", "S02", "C017", "Presente", "14:00", 0, ""], ["A048", "2026-09-04", "S02", "C018", "Presente", "13:53", 0, ""], ["A049", "2026-09-04", "S02", "C019", "Tarde", "14:18", 18, ""], ["A050", "2026-09-04", "S02", "C020", "Presente", "13:52", 0, ""], ["A051", "2026-09-04", "S02", "C021", "Presente", "07:55", 0, ""], ["A052", "2026-09-04", "S02", "C022", "Presente", "07:57", 0, ""], ["A053", "2026-09-04", "S02", "C023", "Presente", "07:57", 0, ""], ["A054", "2026-09-04", "S02", "C024", "Presente", "07:59", 0, ""], ["A055", "2026-09-04", "S02", "C025", "Presente", "07:51", 0, ""], ["A056", "2026-09-04", "S02", "C026", "Presente", "07:55", 0, ""], ["A057", "2026-09-04", "S02", "C027", "Presente", "07:52", 0, ""], ["A058", "2026-09-04", "S02", "C028", "Presente", "07:58", 0, ""], ["A059", "2026-09-04", "S02", "C029", "Presente", "07:54", 0, ""], ["A060", "2026-09-04", "S02", "C030", "Presente", "07:56", 0, ""], ["A061", "2026-09-07", "S03", "C001", "Presente", "07:52", 0, ""], ["A062", "2026-09-07", "S03", "C002", "Ausente", "", 0, ""], ["A063", "2026-09-07", "S03", "C003", "Tarde", "08:25", 25, ""], ["A064", "2026-09-07", "S03", "C004", "Ausente", "", 0, ""], ["A065", "2026-09-07", "S03", "C005", "Tarde", "08:19", 19, ""], ["A066", "2026-09-07", "S03", "C006", "Tarde", "08:19", 19, ""], ["A067", "2026-09-07", "S03", "C007", "Ausente", "", 0, ""], ["A068", "2026-09-07", "S03", "C008", "Presente", "07:56", 0, ""], ["A069", "2026-09-07", "S03", "C009", "Presente", "07:59", 0, ""], ["A070", "2026-09-07", "S03", "C010", "Ausente", "", 0, ""], ["A071", "2026-09-07", "S03", "C011", "Tarde", "14:16", 16, ""], ["A072", "2026-09-07", "S03", "C012", "Presente", "13:52", 0, ""], ["A073", "2026-09-07", "S03", "C013", "Presente", "13:53", 0, ""], ["A074", "2026-09-07", "S03", "C014", "Presente", "13:52", 0, ""], ["A075", "2026-09-07", "S03", "C015", "Ausente", "", 0, ""], ["A076", "2026-09-07", "S03", "C016", "Presente", "13:55", 0, ""], ["A077", "2026-09-07", "S03", "C017", "Tarde", "14:10", 10, ""], ["A078", "2026-09-07", "S03", "C018", "Presente", "13:54", 0, ""], ["A079", "2026-09-07", "S03", "C019", "Presente", "13:59", 0, ""], ["A080", "2026-09-07", "S03", "C020", "Presente", "13:53", 0, ""], ["A081", "2026-09-07", "S03", "C021", "Presente", "07:51", 0, ""], ["A082", "2026-09-07", "S03", "C022", "Presente", "07:52", 0, ""], ["A083", "2026-09-07", "S03", "C023", "Presente", "07:50", 0, ""], ["A084", "2026-09-07", "S03", "C024", "Tarde", "08:10", 10, ""], ["A085", "2026-09-07", "S03", "C025", "Excusa", "", 0, "Trámite académico universitario"], ["A086", "2026-09-07", "S03", "C026", "Tarde", "08:26", 26, ""], ["A087", "2026-09-07", "S03", "C027", "Excusa", "", 0, "Cita médica EPS con soporte"], ["A088", "2026-09-07", "S03", "C028", "Ausente", "", 0, ""], ["A089", "2026-09-07", "S03", "C029", "Presente", "07:51", 0, ""], ["A090", "2026-09-07", "S03", "C030", "Presente", "07:53", 0, ""], ["A091", "2026-09-09", "S04", "C001", "Tarde", "08:09", 9, ""], ["A092", "2026-09-09", "S04", "C002", "Presente", "07:58", 0, ""], ["A093", "2026-09-09", "S04", "C003", "Presente", "07:58", 0, ""], ["A094", "2026-09-09", "S04", "C004", "Presente", "07:59", 0, ""], ["A095", "2026-09-09", "S04", "C005", "Presente", "08:00", 0, ""], ["A096", "2026-09-09", "S04", "C006", "Presente", "07:58", 0, ""], ["A097", "2026-09-09", "S04", "C007", "Tarde", "08:06", 6, ""], ["A098", "2026-09-09", "S04", "C008", "Presente", "07:51", 0, ""], ["A099", "2026-09-09", "S04", "C009", "Presente", "07:57", 0, ""], ["A100", "2026-09-09", "S04", "C010", "Presente", "07:57", 0, ""], ["A101", "2026-09-09", "S04", "C011", "Presente", "13:54", 0, ""], ["A102", "2026-09-09", "S04", "C012", "Presente", "14:00", 0, ""], ["A103", "2026-09-09", "S04", "C013", "Presente", "13:54", 0, ""], ["A104", "2026-09-09", "S04", "C014", "Presente", "13:52", 0, ""], ["A105", "2026-09-09", "S04", "C015", "Presente", "13:57", 0, ""], ["A106", "2026-09-09", "S04", "C016", "Presente", "13:55", 0, ""], ["A107", "2026-09-09", "S04", "C017", "Excusa", "", 0, "Trámite académico universitario"], ["A108", "2026-09-09", "S04", "C018", "Presente", "14:00", 0, ""], ["A109", "2026-09-09", "S04", "C019", "Ausente", "", 0, ""], ["A110", "2026-09-09", "S04", "C020", "Presente", "13:56", 0, ""], ["A111", "2026-09-09", "S04", "C021", "Presente", "07:57", 0, ""], ["A112", "2026-09-09", "S04", "C022", "Presente", "07:54", 0, ""], ["A113", "2026-09-09", "S04", "C023", "Presente", "07:54", 0, ""], ["A114", "2026-09-09", "S04", "C024", "Presente", "07:53", 0, ""], ["A115", "2026-09-09", "S04", "C025", "Presente", "07:58", 0, ""], ["A116", "2026-09-09", "S04", "C026", "Excusa", "", 0, "Cita médica EPS con soporte"], ["A117", "2026-09-09", "S04", "C027", "Presente", "07:52", 0, ""], ["A118", "2026-09-09", "S04", "C028", "Presente", "07:54", 0, ""], ["A119", "2026-09-09", "S04", "C029", "Presente", "08:00", 0, ""], ["A120", "2026-09-09", "S04", "C030", "Presente", "07:59", 0, ""], ["A121", "2026-09-11", "S05", "C001", "Presente", "07:55", 0, ""], ["A122", "2026-09-11", "S05", "C002", "Presente", "07:53", 0, ""], ["A123", "2026-09-11", "S05", "C003", "Ausente", "", 0, ""], ["A124", "2026-09-11", "S05", "C004", "Excusa", "", 0, "Cita médica EPS con soporte"], ["A125", "2026-09-11", "S05", "C005", "Presente", "07:54", 0, ""], ["A126", "2026-09-11", "S05", "C006", "Presente", "07:56", 0, ""], ["A127", "2026-09-11", "S05", "C007", "Excusa", "", 0, "Incapacidad médica ambulatoria"], ["A128", "2026-09-11", "S05", "C008", "Presente", "07:51", 0, ""], ["A129", "2026-09-11", "S05", "C009", "Presente", "07:59", 0, ""], ["A130", "2026-09-11", "S05", "C010", "Tarde", "08:14", 14, ""], ["A131", "2026-09-11", "S05", "C011", "Presente", "13:59", 0, ""], ["A132", "2026-09-11", "S05", "C012", "Presente", "13:50", 0, ""], ["A133", "2026-09-11", "S05", "C013", "Presente", "13:57", 0, ""], ["A134", "2026-09-11", "S05", "C014", "Presente", "13:52", 0, ""], ["A135", "2026-09-11", "S05", "C015", "Presente", "13:59", 0, ""], ["A136", "2026-09-11", "S05", "C016", "Presente", "13:58", 0, ""], ["A137", "2026-09-11", "S05", "C017", "Excusa", "", 0, "Calamidad doméstica familiar"], ["A138", "2026-09-11", "S05", "C018", "Presente", "13:57", 0, ""], ["A139", "2026-09-11", "S05", "C019", "Presente", "13:50", 0, ""], ["A140", "2026-09-11", "S05", "C020", "Presente", "13:50", 0, ""], ["A141", "2026-09-11", "S05", "C021", "Presente", "07:56", 0, ""], ["A142", "2026-09-11", "S05", "C022", "Presente", "07:50", 0, ""], ["A143", "2026-09-11", "S05", "C023", "Presente", "08:00", 0, ""], ["A144", "2026-09-11", "S05", "C024", "Presente", "07:58", 0, ""], ["A145", "2026-09-11", "S05", "C025", "Presente", "07:59", 0, ""], ["A146", "2026-09-11", "S05", "C026", "Presente", "07:51", 0, ""], ["A147", "2026-09-11", "S05", "C027", "Presente", "07:58", 0, ""], ["A148", "2026-09-11", "S05", "C028", "Ausente", "", 0, ""], ["A149", "2026-09-11", "S05", "C029", "Tarde", "08:16", 16, ""], ["A150", "2026-09-11", "S05", "C030", "Presente", "07:50", 0, ""], ["A151", "2026-09-14", "S06", "C001", "Ausente", "", 0, ""], ["A152", "2026-09-14", "S06", "C002", "Presente", "07:56", 0, ""], ["A153", "2026-09-14", "S06", "C003", "Presente", "07:51", 0, ""], ["A154", "2026-09-14", "S06", "C004", "Presente", "07:56", 0, ""], ["A155", "2026-09-14", "S06", "C005", "Presente", "07:50", 0, ""], ["A156", "2026-09-14", "S06", "C006", "Presente", "07:56", 0, ""], ["A157", "2026-09-14", "S06", "C007", "Ausente", "", 0, ""], ["A158", "2026-09-14", "S06", "C008", "Presente", "08:00", 0, ""], ["A159", "2026-09-14", "S06", "C009", "Presente", "07:55", 0, ""], ["A160", "2026-09-14", "S06", "C010", "Presente", "07:53", 0, ""], ["A161", "2026-09-14", "S06", "C011", "Presente", "13:51", 0, ""], ["A162", "2026-09-14", "S06", "C012", "Ausente", "", 0, ""], ["A163", "2026-09-14", "S06", "C013", "Ausente", "", 0, ""], ["A164", "2026-09-14", "S06", "C014", "Presente", "13:53", 0, ""], ["A165", "2026-09-14", "S06", "C015", "Ausente", "", 0, ""], ["A166", "2026-09-14", "S06", "C016", "Presente", "13:54", 0, ""], ["A167", "2026-09-14", "S06", "C017", "Tarde", "14:11", 11, ""], ["A168", "2026-09-14", "S06", "C018", "Tarde", "14:22", 22, ""], ["A169", "2026-09-14", "S06", "C019", "Presente", "13:56", 0, ""], ["A170", "2026-09-14", "S06", "C020", "Presente", "13:50", 0, ""], ["A171", "2026-09-14", "S06", "C021", "Presente", "08:00", 0, ""], ["A172", "2026-09-14", "S06", "C022", "Ausente", "", 0, ""], ["A173", "2026-09-14", "S06", "C023", "Presente", "07:54", 0, ""], ["A174", "2026-09-14", "S06", "C024", "Presente", "08:00", 0, ""], ["A175", "2026-09-14", "S06", "C025", "Ausente", "", 0, ""], ["A176", "2026-09-14", "S06", "C026", "Ausente", "", 0, ""], ["A177", "2026-09-14", "S06", "C027", "Ausente", "", 0, ""], ["A178", "2026-09-14", "S06", "C028", "Ausente", "", 0, ""], ["A179", "2026-09-14", "S06", "C029", "Presente", "07:54", 0, ""], ["A180", "2026-09-14", "S06", "C030", "Presente", "07:56", 0, ""], ["A181", "2026-09-16", "S07", "C001", "Presente", "07:59", 0, ""], ["A182", "2026-09-16", "S07", "C002", "Presente", "07:53", 0, ""], ["A183", "2026-09-16", "S07", "C003", "Presente", "07:56", 0, ""], ["A184", "2026-09-16", "S07", "C004", "Presente", "07:54", 0, ""], ["A185", "2026-09-16", "S07", "C005", "Presente", "07:52", 0, ""], ["A186", "2026-09-16", "S07", "C006", "Presente", "07:54", 0, ""], ["A187", "2026-09-16", "S07", "C007", "Presente", "07:50", 0, ""], ["A188", "2026-09-16", "S07", "C008", "Presente", "07:50", 0, ""], ["A189", "2026-09-16", "S07", "C009", "Presente", "07:57", 0, ""], ["A190", "2026-09-16", "S07", "C010", "Presente", "07:59", 0, ""], ["A191", "2026-09-16", "S07", "C011", "Presente", "13:50", 0, ""], ["A192", "2026-09-16", "S07", "C012", "Presente", "13:56", 0, ""], ["A193", "2026-09-16", "S07", "C013", "Presente", "13:50", 0, ""], ["A194", "2026-09-16", "S07", "C014", "Presente", "13:55", 0, ""], ["A195", "2026-09-16", "S07", "C015", "Presente", "13:57", 0, ""], ["A196", "2026-09-16", "S07", "C016", "Presente", "13:59", 0, ""], ["A197", "2026-09-16", "S07", "C017", "Presente", "13:51", 0, ""], ["A198", "2026-09-16", "S07", "C018", "Presente", "14:00", 0, ""], ["A199", "2026-09-16", "S07", "C019", "Presente", "13:53", 0, ""], ["A200", "2026-09-16", "S07", "C020", "Presente", "13:58", 0, ""], ["A201", "2026-09-16", "S07", "C021", "Presente", "07:53", 0, ""], ["A202", "2026-09-16", "S07", "C022", "Tarde", "08:14", 14, ""], ["A203", "2026-09-16", "S07", "C023", "Presente", "07:57", 0, ""], ["A204", "2026-09-16", "S07", "C024", "Presente", "07:59", 0, ""], ["A205", "2026-09-16", "S07", "C025", "Presente", "07:50", 0, ""], ["A206", "2026-09-16", "S07", "C026", "Presente", "07:59", 0, ""], ["A207", "2026-09-16", "S07", "C027", "Presente", "07:59", 0, ""], ["A208", "2026-09-16", "S07", "C028", "Presente", "07:58", 0, ""], ["A209", "2026-09-16", "S07", "C029", "Presente", "07:55", 0, ""], ["A210", "2026-09-16", "S07", "C030", "Presente", "07:52", 0, ""], ["A211", "2026-09-18", "S08", "C001", "Presente", "07:56", 0, ""], ["A212", "2026-09-18", "S08", "C002", "Presente", "07:52", 0, ""], ["A213", "2026-09-18", "S08", "C003", "Presente", "07:59", 0, ""], ["A214", "2026-09-18", "S08", "C004", "Presente", "07:53", 0, ""], ["A215", "2026-09-18", "S08", "C005", "Excusa", "", 0, "Cita médica EPS con soporte"], ["A216", "2026-09-18", "S08", "C006", "Presente", "07:53", 0, ""], ["A217", "2026-09-18", "S08", "C007", "Ausente", "", 0, ""], ["A218", "2026-09-18", "S08", "C008", "Presente", "07:57", 0, ""], ["A219", "2026-09-18", "S08", "C009", "Excusa", "", 0, "Calamidad doméstica familiar"], ["A220", "2026-09-18", "S08", "C010", "Presente", "07:50", 0, ""], ["A221", "2026-09-18", "S08", "C011", "Presente", "13:58", 0, ""], ["A222", "2026-09-18", "S08", "C012", "Tarde", "14:20", 20, ""], ["A223", "2026-09-18", "S08", "C013", "Presente", "13:50", 0, ""], ["A224", "2026-09-18", "S08", "C014", "Presente", "13:50", 0, ""], ["A225", "2026-09-18", "S08", "C015", "Presente", "13:51", 0, ""], ["A226", "2026-09-18", "S08", "C016", "Presente", "13:52", 0, ""], ["A227", "2026-09-18", "S08", "C017", "Tarde", "14:16", 16, ""], ["A228", "2026-09-18", "S08", "C018", "Presente", "13:53", 0, ""], ["A229", "2026-09-18", "S08", "C019", "Presente", "13:50", 0, ""], ["A230", "2026-09-18", "S08", "C020", "Tarde", "14:15", 15, ""], ["A231", "2026-09-18", "S08", "C021", "Presente", "07:54", 0, ""], ["A232", "2026-09-18", "S08", "C022", "Presente", "07:52", 0, ""], ["A233", "2026-09-18", "S08", "C023", "Presente", "07:55", 0, ""], ["A234", "2026-09-18", "S08", "C024", "Presente", "07:57", 0, ""], ["A235", "2026-09-18", "S08", "C025", "Presente", "08:00", 0, ""], ["A236", "2026-09-18", "S08", "C026", "Tarde", "08:14", 14, ""], ["A237", "2026-09-18", "S08", "C027", "Presente", "07:58", 0, ""], ["A238", "2026-09-18", "S08", "C028", "Presente", "07:51", 0, ""], ["A239", "2026-09-18", "S08", "C029", "Presente", "07:50", 0, ""], ["A240", "2026-09-18", "S08", "C030", "Presente", "07:53", 0, ""], ["A241", "2026-09-21", "S09", "C001", "Presente", "07:50", 0, ""], ["A242", "2026-09-21", "S09", "C002", "Presente", "07:57", 0, ""], ["A243", "2026-09-21", "S09", "C003", "Tarde", "08:21", 21, ""], ["A244", "2026-09-21", "S09", "C004", "Tarde", "08:17", 17, ""], ["A245", "2026-09-21", "S09", "C005", "Presente", "07:53", 0, ""], ["A246", "2026-09-21", "S09", "C006", "Presente", "07:55", 0, ""], ["A247", "2026-09-21", "S09", "C007", "Tarde", "08:19", 19, ""], ["A248", "2026-09-21", "S09", "C008", "Tarde", "08:12", 12, ""], ["A249", "2026-09-21", "S09", "C009", "Presente", "07:58", 0, ""], ["A250", "2026-09-21", "S09", "C010", "Presente", "07:56", 0, ""], ["A251", "2026-09-21", "S09", "C011", "Presente", "13:55", 0, ""], ["A252", "2026-09-21", "S09", "C012", "Ausente", "", 0, ""], ["A253", "2026-09-21", "S09", "C013", "Presente", "13:50", 0, ""], ["A254", "2026-09-21", "S09", "C014", "Ausente", "", 0, ""], ["A255", "2026-09-21", "S09", "C015", "Tarde", "14:10", 10, ""], ["A256", "2026-09-21", "S09", "C016", "Tarde", "14:13", 13, ""], ["A257", "2026-09-21", "S09", "C017", "Presente", "13:56", 0, ""], ["A258", "2026-09-21", "S09", "C018", "Ausente", "", 0, ""], ["A259", "2026-09-21", "S09", "C019", "Ausente", "", 0, ""], ["A260", "2026-09-21", "S09", "C020", "Tarde", "14:18", 18, ""], ["A261", "2026-09-21", "S09", "C021", "Tarde", "08:17", 17, ""], ["A262", "2026-09-21", "S09", "C022", "Presente", "07:59", 0, ""], ["A263", "2026-09-21", "S09", "C023", "Presente", "07:58", 0, ""], ["A264", "2026-09-21", "S09", "C024", "Ausente", "", 0, ""], ["A265", "2026-09-21", "S09", "C025", "Presente", "07:55", 0, ""], ["A266", "2026-09-21", "S09", "C026", "Tarde", "08:10", 10, ""], ["A267", "2026-09-21", "S09", "C027", "Ausente", "", 0, ""], ["A268", "2026-09-21", "S09", "C028", "Presente", "07:54", 0, ""], ["A269", "2026-09-21", "S09", "C029", "Tarde", "08:18", 18, ""], ["A270", "2026-09-21", "S09", "C030", "Presente", "07:51", 0, ""], ["A271", "2026-09-23", "S10", "C001", "Presente", "07:51", 0, ""], ["A272", "2026-09-23", "S10", "C002", "Presente", "07:58", 0, ""], ["A273", "2026-09-23", "S10", "C003", "Presente", "07:59", 0, ""], ["A274", "2026-09-23", "S10", "C004", "Presente", "07:58", 0, ""], ["A275", "2026-09-23", "S10", "C005", "Presente", "07:57", 0, ""], ["A276", "2026-09-23", "S10", "C006", "Presente", "07:57", 0, ""], ["A277", "2026-09-23", "S10", "C007", "Presente", "07:54", 0, ""], ["A278", "2026-09-23", "S10", "C008", "Ausente", "", 0, ""], ["A279", "2026-09-23", "S10", "C009", "Presente", "07:58", 0, ""], ["A280", "2026-09-23", "S10", "C010", "Presente", "07:52", 0, ""], ["A281", "2026-09-23", "S10", "C011", "Presente", "13:55", 0, ""], ["A282", "2026-09-23", "S10", "C012", "Ausente", "", 0, ""], ["A283", "2026-09-23", "S10", "C013", "Presente", "13:53", 0, ""], ["A284", "2026-09-23", "S10", "C014", "Presente", "13:57", 0, ""], ["A285", "2026-09-23", "S10", "C015", "Ausente", "", 0, ""], ["A286", "2026-09-23", "S10", "C016", "Presente", "14:00", 0, ""], ["A287", "2026-09-23", "S10", "C017", "Presente", "14:00", 0, ""], ["A288", "2026-09-23", "S10", "C018", "Presente", "13:55", 0, ""], ["A289", "2026-09-23", "S10", "C019", "Presente", "13:52", 0, ""], ["A290", "2026-09-23", "S10", "C020", "Presente", "13:58", 0, ""], ["A291", "2026-09-23", "S10", "C021", "Presente", "07:56", 0, ""], ["A292", "2026-09-23", "S10", "C022", "Presente", "07:54", 0, ""], ["A293", "2026-09-23", "S10", "C023", "Presente", "07:52", 0, ""], ["A294", "2026-09-23", "S10", "C024", "Tarde", "08:06", 6, ""], ["A295", "2026-09-23", "S10", "C025", "Tarde", "08:07", 7, ""], ["A296", "2026-09-23", "S10", "C026", "Presente", "08:00", 0, ""], ["A297", "2026-09-23", "S10", "C027", "Presente", "07:57", 0, ""], ["A298", "2026-09-23", "S10", "C028", "Presente", "07:55", 0, ""], ["A299", "2026-09-23", "S10", "C029", "Presente", "07:59", 0, ""], ["A300", "2026-09-23", "S10", "C030", "Presente", "07:51", 0, ""], ["A301", "2026-09-25", "S11", "C001", "Presente", "07:50", 0, ""], ["A302", "2026-09-25", "S11", "C002", "Presente", "07:56", 0, ""], ["A303", "2026-09-25", "S11", "C003", "Presente", "07:58", 0, ""], ["A304", "2026-09-25", "S11", "C004", "Presente", "07:55", 0, ""], ["A305", "2026-09-25", "S11", "C005", "Presente", "07:51", 0, ""], ["A306", "2026-09-25", "S11", "C006", "Presente", "07:55", 0, ""], ["A307", "2026-09-25", "S11", "C007", "Presente", "07:53", 0, ""], ["A308", "2026-09-25", "S11", "C008", "Presente", "07:56", 0, ""], ["A309", "2026-09-25", "S11", "C009", "Presente", "07:56", 0, ""], ["A310", "2026-09-25", "S11", "C010", "Presente", "07:55", 0, ""], ["A311", "2026-09-25", "S11", "C011", "Tarde", "14:21", 21, ""], ["A312", "2026-09-25", "S11", "C012", "Presente", "13:54", 0, ""], ["A313", "2026-09-25", "S11", "C013", "Tarde", "14:10", 10, ""], ["A314", "2026-09-25", "S11", "C014", "Tarde", "14:20", 20, ""], ["A315", "2026-09-25", "S11", "C015", "Presente", "14:00", 0, ""], ["A316", "2026-09-25", "S11", "C016", "Presente", "13:52", 0, ""], ["A317", "2026-09-25", "S11", "C017", "Presente", "13:57", 0, ""], ["A318", "2026-09-25", "S11", "C018", "Excusa", "", 0, "Incapacidad médica ambulatoria"], ["A319", "2026-09-25", "S11", "C019", "Presente", "13:53", 0, ""], ["A320", "2026-09-25", "S11", "C020", "Presente", "13:59", 0, ""], ["A321", "2026-09-25", "S11", "C021", "Presente", "07:51", 0, ""], ["A322", "2026-09-25", "S11", "C022", "Presente", "07:51", 0, ""], ["A323", "2026-09-25", "S11", "C023", "Presente", "07:56", 0, ""], ["A324", "2026-09-25", "S11", "C024", "Ausente", "", 0, ""], ["A325", "2026-09-25", "S11", "C025", "Presente", "07:51", 0, ""], ["A326", "2026-09-25", "S11", "C026", "Presente", "07:56", 0, ""], ["A327", "2026-09-25", "S11", "C027", "Presente", "07:50", 0, ""], ["A328", "2026-09-25", "S11", "C028", "Presente", "07:55", 0, ""], ["A329", "2026-09-25", "S11", "C029", "Presente", "07:50", 0, ""], ["A330", "2026-09-25", "S11", "C030", "Presente", "07:59", 0, ""], ["A331", "2026-09-28", "S12", "C001", "Ausente", "", 0, ""], ["A332", "2026-09-28", "S12", "C002", "Presente", "07:51", 0, ""], ["A333", "2026-09-28", "S12", "C003", "Presente", "07:50", 0, ""], ["A334", "2026-09-28", "S12", "C004", "Presente", "07:57", 0, ""], ["A335", "2026-09-28", "S12", "C005", "Presente", "07:53", 0, ""], ["A336", "2026-09-28", "S12", "C006", "Presente", "07:55", 0, ""], ["A337", "2026-09-28", "S12", "C007", "Presente", "07:53", 0, ""], ["A338", "2026-09-28", "S12", "C008", "Presente", "07:58", 0, ""], ["A339", "2026-09-28", "S12", "C009", "Presente", "07:51", 0, ""], ["A340", "2026-09-28", "S12", "C010", "Presente", "07:53", 0, ""], ["A341", "2026-09-28", "S12", "C011", "Ausente", "", 0, ""], ["A342", "2026-09-28", "S12", "C012", "Presente", "13:57", 0, ""], ["A343", "2026-09-28", "S12", "C013", "Presente", "13:53", 0, ""], ["A344", "2026-09-28", "S12", "C014", "Tarde", "14:23", 23, ""], ["A345", "2026-09-28", "S12", "C015", "Tarde", "14:13", 13, ""], ["A346", "2026-09-28", "S12", "C016", "Presente", "13:51", 0, ""], ["A347", "2026-09-28", "S12", "C017", "Ausente", "", 0, ""], ["A348", "2026-09-28", "S12", "C018", "Excusa", "", 0, "Cita médica EPS con soporte"], ["A349", "2026-09-28", "S12", "C019", "Ausente", "", 0, ""], ["A350", "2026-09-28", "S12", "C020", "Ausente", "", 0, ""], ["A351", "2026-09-28", "S12", "C021", "Presente", "07:57", 0, ""], ["A352", "2026-09-28", "S12", "C022", "Presente", "07:58", 0, ""], ["A353", "2026-09-28", "S12", "C023", "Presente", "07:54", 0, ""], ["A354", "2026-09-28", "S12", "C024", "Ausente", "", 0, ""], ["A355", "2026-09-28", "S12", "C025", "Presente", "07:59", 0, ""], ["A356", "2026-09-28", "S12", "C026", "Presente", "07:59", 0, ""], ["A357", "2026-09-28", "S12", "C027", "Tarde", "08:15", 15, ""], ["A358", "2026-09-28", "S12", "C028", "Tarde", "08:20", 20, ""], ["A359", "2026-09-28", "S12", "C029", "Presente", "07:57", 0, ""], ["A360", "2026-09-28", "S12", "C030", "Presente", "07:51", 0, ""]];
  var datosAsist = rawAsist.map(function(r) {
    var p = r[1].split("-");
    var fechaObj = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
    var horaVal = "";
    if (r[5]) {
      var hp = r[5].split(":");
      horaVal = (Number(hp[0]) * 60 + Number(hp[1])) / 1440;
    }
    return [r[0], fechaObj, r[2], r[3], r[4], horaVal, r[6], r[7]];
  });

  shAsist.getRange(1, 1, 1, 11).setValues(headersAsist);
  shAsist.getRange(2, 1, datosAsist.length, 8).setValues(datosAsist);
  shAsist.getRange(2, 2, datosAsist.length, 1).setNumberFormat("yyyy-mm-dd");
  shAsist.getRange(2, 6, datosAsist.length, 1).setNumberFormat("hh:mm");
  shAsist.getRange(2, 7, datosAsist.length, 1).setNumberFormat("0");

  // Columnas calculadas exactas en español Colombia (es_CO)
  var formulasIJK = [];
  for (var row = 2; row <= datosAsist.length + 1; row++) {
    formulasIJK.push([
      "=BUSCARX(D" + row + ";Coders!A:A;Coders!C:C)",
      '=TEXTO(B' + row + ';"dddd")',
      '=SI(O(E' + row + '="Presente";E' + row + '="Tarde");1;0)'
    ]);
  }
  shAsist.getRange(2, 9, formulasIJK.length, 3).setFormulas(formulasIJK);
  shAsist.getRange(2, 11, formulasIJK.length, 1).setNumberFormat("0");
  estilizarTabla_(shAsist, 1, 11, datosAsist.length + 1);

  // Validaciones de datos en Asistencias
  var ruleEstado = SpreadsheetApp.newDataValidation()
    .requireValueInRange(shCatalogos.getRange("A2:A5"), true)
    .setAllowInvalid(false)
    .setHelpText("Seleccione un estado válido desde Catalogos (Presente, Tarde, Ausente, Excusa).")
    .build();
  shAsist.getRange("E2:E500").setDataValidation(ruleEstado);

  var ruleCoder = SpreadsheetApp.newDataValidation()
    .requireValueInRange(shCoders.getRange("A2:A31"), true)
    .setAllowInvalid(false)
    .setHelpText("Seleccione un CoderID válido desde Coders (C001–C030).")
    .build();
  shAsist.getRange("D2:D500").setDataValidation(ruleCoder);

  var ruleHora = SpreadsheetApp.newDataValidation()
    .requireNumberBetween(0.25, 0.9166667)
    .setAllowInvalid(true)
    .setHelpText("Ingrese una hora válida entre 06:00 y 22:00 (formato HH:MM).")
    .build();
  shAsist.getRange("F2:F500").setDataValidation(ruleHora);

  // ==========================================================================
  // HOJA 6: KPIs (Fórmulas exactas es_CO + QUERY + Formato Condicional + Resumen Clan x Día)
  // ==========================================================================
  var shKPI = hojas["KPIs"];
  shKPI.getRange("A1:F1").merge()
    .setValue("RIWI ASISTENCIA — TABLERO DE KPIs Y SEGUIMIENTO (COHORTE 4)")
    .setBackground("#1B365D").setFontColor("#FFFFFF").setFontWeight("bold").setFontSize(14);
  shKPI.setRowHeight(1, 32);

  // Tarjetas KPI
  shKPI.getRange("A3:F3").setValues([[
    "% Asistencia Global", "% Puntualidad Global", "Min. Promedio Retraso",
    "Total Ausencias", "Coders >= 3 Ausencias", "Total Registros"
  ]]).setBackground("#EDF2F7").setFontWeight("bold").setHorizontalAlignment("center");

  shKPI.getRange("A4:F4").setFormulas([[
    "=SUMA(Asistencias!K:K)/CONTARA(Asistencias!A2:A)",
    '=CONTAR.SI(Asistencias!E2:E;"Presente")/CONTARA(Asistencias!A2:A)',
    '=PROMEDIO.SI(Asistencias!E:E;"Tarde";Asistencias!G:G)',
    '=CONTAR.SI(Asistencias!E2:E;"Ausente")',
    '=CONTAR.SI(B8:B37;">=3")',
    "=CONTARA(Asistencias!A2:A)"
  ]]).setFontSize(15).setFontWeight("bold").setFontColor("#1B365D").setHorizontalAlignment("center");
  shKPI.getRange("A4:B4").setNumberFormat("0.0%");
  shKPI.getRange("C4").setNumberFormat("0.0");
  shKPI.getRange("D4:F4").setNumberFormat("#,##0");
  shKPI.setRowHeight(4, 34);

  // Sección 1: Ausencias por coder con QUERY nativo de Google Sheets
  shKPI.getRange("A6:C6").merge()
    .setValue("1. AUSENCIAS POR CODER (FÓRMULA =QUERY NATIVA)")
    .setBackground("#D9E1F2").setFontWeight("bold").setFontColor("#1B365D");

  shKPI.getRange("A7").setFormula(
    '=QUERY(Asistencias!A:K;"select D, count(A) where E = 'Ausente' group by D order by count(A) desc label D 'CoderID', count(A) 'Ausencias'";1)'
  );
  shKPI.getRange("C7").setValue("Nombre / Clan").setBackground("#1B365D").setFontColor("#FFFFFF").setFontWeight("bold");
  shKPI.getRange("A7:B7").setBackground("#1B365D").setFontColor("#FFFFFF").setFontWeight("bold");
  for (var k = 8; k <= 37; k++) {
    shKPI.getRange(k, 3).setFormula('=SI(A' + k + '="";"";BUSCARX(A' + k + ';Coders!A:A;Coders!B:B)&" ("&BUSCARX(A' + k + ';Coders!A:A;Coders!C:C)&")")');
  }

  // Formato condicional: resaltar coders con >= 3 ausencias
  var reglaAlerta = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied("=$B8>=3")
    .setBackground("#FFC7CE")
    .setFontColor("#9C0006")
    .setBold(true)
    .setRanges([shKPI.getRange("A8:C37")])
    .build();
  shKPI.setConditionalFormatRules([reglaAlerta]);

  // Sección 2: Tabla resumen Asistencia por Clan y Día de la semana (equivalente a Tabla Dinámica)
  shKPI.getRange("E6:I6").merge()
    .setValue("2. % ASISTENCIA POR CLAN Y DÍA DE LA SEMANA")
    .setBackground("#D9E1F2").setFontWeight("bold").setFontColor("#1B365D");
  shKPI.getRange("E7:I7").setValues([["Clan", "Lunes", "Miércoles", "Viernes", "Total Clan"]])
    .setBackground("#1B365D").setFontColor("#FFFFFF").setFontWeight("bold").setHorizontalAlignment("center");

  var clanesLista = ["Turing", "Ritchie", "Lovelace"];
  for (var cIdx = 0; cIdx < clanesLista.length; cIdx++) {
    var rr = 8 + cIdx;
    shKPI.getRange(rr, 5).setValue(clanesLista[cIdx]).setFontWeight("bold");
    shKPI.getRange(rr, 6).setFormula('=SUMAPRODUCTO((Asistencias!$I$2:$I$361=$E' + rr + ')*(DIASEM(Asistencias!$B$2:$B$361;2)=1)*Asistencias!$K$2:$K$361)/SUMAPRODUCTO((Asistencias!$I$2:$I$361=$E' + rr + ')*(DIASEM(Asistencias!$B$2:$B$361;2)=1))');
    shKPI.getRange(rr, 7).setFormula('=SUMAPRODUCTO((Asistencias!$I$2:$I$361=$E' + rr + ')*(DIASEM(Asistencias!$B$2:$B$361;2)=3)*Asistencias!$K$2:$K$361)/SUMAPRODUCTO((Asistencias!$I$2:$I$361=$E' + rr + ')*(DIASEM(Asistencias!$B$2:$B$361;2)=3))');
    shKPI.getRange(rr, 8).setFormula('=SUMAPRODUCTO((Asistencias!$I$2:$I$361=$E' + rr + ')*(DIASEM(Asistencias!$B$2:$B$361;2)=5)*Asistencias!$K$2:$K$361)/SUMAPRODUCTO((Asistencias!$I$2:$I$361=$E' + rr + ')*(DIASEM(Asistencias!$B$2:$B$361;2)=5))');
    shKPI.getRange(rr, 9).setFormula('=CONTAR.SI.CONJUNTO(Asistencias!$I$2:$I$361;$E' + rr + ';Asistencias!$K$2:$K$361;1)/CONTAR.SI(Asistencias!$I$2:$I$361;$E' + rr + ')');
  }
  shKPI.getRange("F8:I10").setNumberFormat("0.0%");

  // Ajustar anchos automáticamente
  nombresHojas.forEach(function(nombre) {
    hojas[nombre].autoResizeColumns(1, hojas[nombre].getLastColumn());
  });

  SpreadsheetApp.flush();
  Logger.log("¡Base de datos Riwi_Asistencia_BD construida con éxito!");
}

/**
 * PASO 3 DE LA GUÍA: Crea automáticamente el Google Form «Registro de asistencia»
 * con los 5 campos exactos y lo vincula a esta Hoja de cálculo de Google.
 */
function crearFormularioAsistencia() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCoders = ss.getSheetByName("Coders");
  var shSesiones = ss.getSheetByName("Sesiones");

  var listaCoders = shCoders
    ? shCoders.getRange(2, 1, shCoders.getLastRow() - 1, 1).getValues().map(function(r) { return r[0]; })
    : ["C001", "C002", "C003"];
  var listaSesiones = shSesiones
    ? shSesiones.getRange(2, 1, shSesiones.getLastRow() - 1, 1).getValues().map(function(r) { return r[0]; })
    : ["S01", "S02", "S03"];

  var form = FormApp.create("Registro de asistencia");
  form.setDescription(
    "Formulario oficial de captura de asistencias — Riwi (Cohorte 4). " +
    "Nota de privacidad (Ley 1581 de 2012): se utiliza únicamente el identificador interno CoderID."
  );

  // 1. CoderID
  form.addListItem()
    .setTitle("CoderID")
    .setHelpText("Selecciona tu identificador asignado (ej. C001).")
    .setChoiceValues(listaCoders)
    .setRequired(true);

  // 2. Sesión
  form.addListItem()
    .setTitle("Sesión")
    .setHelpText("Selecciona la sesión correspondiente.")
    .setChoiceValues(listaSesiones)
    .setRequired(true);

  // 3. Estado
  form.addMultipleChoiceItem()
    .setTitle("Estado")
    .setChoiceValues(["Presente", "Tarde", "Ausente", "Excusa"])
    .setRequired(true);

  // 4. Hora de llegada
  form.addTimeItem()
    .setTitle("Hora de llegada")
    .setHelpText("Indica tu hora de llegada (deja en blanco si el estado es Ausente o Excusa).")
    .setRequired(false);

  // 5. Justificación
  form.addParagraphTextItem()
    .setTitle("Justificación")
    .setHelpText("Obligatorio únicamente cuando el estado sea Excusa (ej. cita médica EPS).")
    .setRequired(false);

  // Vincular las respuestas del formulario directamente a este Google Sheet
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  Logger.log("Formulario creado y vinculado con éxito!");
  Logger.log("URL para responder (captura): " + form.getPublishedUrl());
  Logger.log("URL para editar: " + form.getEditUrl());
}

/**
 * Helper visual para cabeceras y filas inmovilizadas.
 */
function estilizarTabla_(sheet, headerRow, numCols, lastRow) {
  sheet.setFrozenRows(headerRow);
  sheet.getRange(headerRow, 1, 1, numCols)
    .setBackground("#1B365D")
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");
  sheet.setRowHeight(headerRow, 24);
  if (lastRow > headerRow) {
    sheet.getRange(headerRow, 1, lastRow - headerRow + 1, numCols)
      .setBorder(true, true, true, true, true, true, "#D1D5DB", SpreadsheetApp.BorderStyle.SOLID);
  }
}
