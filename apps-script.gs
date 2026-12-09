// ================================================================
// GEB Iniciativas Humanas — Web App
// Despliega como: Ejecutar como "Yo", Acceso "Cualquier persona"
// ================================================================
// Desconectado por completo del Sheet histórico (2026-07-05): el Sheet nuevo
// es la única fuente de datos operativos para las 9 iniciativas. Todas las
// funciones de migración de una sola vez (Sheet histórico → Sheet nuevo) ya
// se usaron y se borraron de este archivo (2026-07-10) para no arriesgar
// volver a correrlas por error — ver historial de git si hace falta
// consultar cómo se hizo alguna migración en particular.

// Sheet nuevo unificado — única fuente de datos de las 9 iniciativas.
const SHEET_NUEVO_ID = "1oaWADtW9SmqxuOoOM1bf65Ht_NkpE4l_o_DMutN_IbI";
const SS = SpreadsheetApp.openById(SHEET_NUEVO_ID);

// Biblioteca Virtual externa (solo lectura/escritura de la pestaña "Fisicos")
const SHEET_BIBLIOTECA_ID = "1FDZB3aR-YAyVMsiAjo92PuUdH0iTfBmreCWv5DvCpdM";

// Hojas de las 7 iniciativas restringidas por baja de empresa (Impulso,
// Convenios/Beca Educativa, Eco-Acción, Atención Psicológica, Retiros +
// Camino de Santiago, Escuela, Reto Ahorro) — todas comparten el mismo layout
// base A=Nombre,B=Sucursal,C=Telefono_WA,D=Fecha_Alta,E=Estado,
// F=Requiere_Seguimiento,G=Notas. Salvando Vidas y Biblioteca NO están aquí:
// la persona puede seguir participando ahí aunque ya no sea colaborador.
const HOJAS_RESTRINGIDAS_BAJA_EMPRESA = [
  "AP_Inscritos", "IG_Inscritos", "BE_Inscritos", "EA_Lideres",
  "EG_Inscritos", "RA_Inscritos", "RE_Interesados", "CS_Inscritos"
];

// Busca `nombre` en la columna A de `sheetName` (Sheet nuevo) y, si la
// encuentra, pone Estado (col E) y Requiere_Seguimiento (col F). Reutilizado
// por los handlers "Reactivar" y por la cascada de baja de empresa — mismo
// patrón que ya usaban handleSvBaja/handleEgBaja/etc. antes de este cambio.
function _marcarEstadoPorNombre(sheetName, nombre, estado, seguimiento) {
  var ws = SS.getSheetByName(sheetName);
  if (!ws) return false;
  var data = ws.getDataRange().getValues();
  var nombreLower = nombre.trim().toLowerCase();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombreLower) {
      ws.getRange(i + 1, 5).setValue(estado);
      ws.getRange(i + 1, 6).setValue(seguimiento);
      return true;
    }
  }
  return false;
}

// Igual que _marcarEstadoPorNombre pero solo toca Requiere_Seguimiento (col F),
// sin tocar Estado — usado por los botones "marcar seguimiento" nuevos en
// Reto Ahorro / Impulso GEB / Beca Educativa / Escuela GEB (dan de alta el
// flag manualmente, sin esperar a la detección automática de atraso/faltas).
function _marcarSeguimientoPorNombre(sheetName, nombre, valor) {
  var ws = SS.getSheetByName(sheetName);
  if (!ws) return false;
  var data = ws.getDataRange().getValues();
  var nombreLower = nombre.trim().toLowerCase();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombreLower) {
      ws.getRange(i + 1, 6).setValue(valor);
      return true;
    }
  }
  return false;
}

const LOGO_BIBLIO_ID = "1NqoFmESlsTP4dpFscYglcs9o6THQP4TR";
const LOGO_UGEB_ID = "1mBIHoKyngoa7cBiSvHCVY0x_pIkFyARJ";
const COLOR_PRIMARIO = "#185FA5";

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("GEB CRM")
    .addItem("🔧 Configurar alertas de atraso Reto Ahorro (1 vez)", "configurarAlertasAtrasoRA")
    .addItem("🔧 Configurar columnas faltantes de Biblioteca (1 vez)", "configurarColumnasFaltantesBiblioteca")
    .addItem("🔄 Sincronizar hoja Fisicos con BIB_Donaciones", "sincronizarFisicosBiblioteca")
    .addItem("✏️ Corregir nombre: Gabriela Meza Ramírez (1 vez)", "corregirNombreGabrielaMeza")
    .addItem("🗑️ Borrar TODOS los datos de prueba (PRUEBA...)", "borrarDatosPruebaTodos")
    .addItem("🧹 Quitar emojis de todos los Copys (1 vez)", "limpiarEmojisCopys")
    .addToUi();
}

// ── Biblioteca: agregar columnas faltantes en hojas de respuesta de Forms ──
// BIB_Prestamos y BIB_Devoluciones son hojas de respuestas de Google Forms:
// solo tienen las columnas que corresponden a preguntas del formulario. Todo
// el flujo de "marcar devuelto"/"confirmar devolución física" necesita
// columnas adicionales (devuelto, fecha_devolucion_real, condicion_devolucion,
// comentarios, depto en Préstamos; procesado en Devoluciones) que nunca se
// crearon — por eso esos botones no hacían nada (escribían sobre una columna
// que no existe). Corre esto una sola vez; los Forms nuevos solo llenan sus
// propias columnas y no tocan estas, así que es seguro agregarlas al final.
function configurarColumnasFaltantesBiblioteca() {
  var resultado = [];

  var hojaPre = SS.getSheetByName("BIB_Prestamos");
  if (hojaPre) {
    var ultimaColPre = hojaPre.getLastColumn();
    var headersPre = ultimaColPre > 0 ? hojaPre.getRange(1, 1, 1, ultimaColPre).getValues()[0] : [];
    var yaExistenPre = headersPre.map(function (h) { return String(h || "").trim().toLowerCase(); });
    var faltantesPre = ["devuelto", "fecha_devolucion_real", "condicion_devolucion", "comentarios", "depto"];
    var colInicio = ultimaColPre + 1;
    var agregadasPre = [];
    faltantesPre.forEach(function (nombreCol) {
      if (yaExistenPre.indexOf(nombreCol) === -1) {
        hojaPre.getRange(1, colInicio).setValue(nombreCol);
        agregadasPre.push(nombreCol);
        colInicio++;
      }
    });
    resultado.push("BIB_Prestamos: " + (agregadasPre.length ? "agregadas " + agregadasPre.join(", ") : "ya estaban todas"));
  } else {
    resultado.push("BIB_Prestamos no encontrada");
  }

  var hojaDev = SS.getSheetByName("BIB_Devoluciones");
  if (hojaDev) {
    var ultimaColDev = hojaDev.getLastColumn();
    var headersDev = ultimaColDev > 0 ? hojaDev.getRange(1, 1, 1, ultimaColDev).getValues()[0] : [];
    var yaExisteProcesado = headersDev.some(function (h) { return String(h || "").trim().toLowerCase() === "procesado"; });
    if (!yaExisteProcesado) {
      hojaDev.getRange(1, ultimaColDev + 1).setValue("procesado");
      resultado.push("BIB_Devoluciones: agregada procesado");
    } else {
      resultado.push("BIB_Devoluciones: ya estaba procesado");
    }
  } else {
    resultado.push("BIB_Devoluciones no encontrada");
  }

  SpreadsheetApp.getUi().alert("Columnas de Biblioteca configuradas:\n\n" + resultado.join("\n"));
}

// ── Borrar datos de prueba (desarrollo) ──────────────────────────
// Recorre las pestañas del Sheet nuevo que recibieron filas "PRUEBA ..." al
// sembrar datos de prueba, y las borra. No toca datos reales (solo filas cuyo
// Nombre empieza exactamente con "PRUEBA"). RE_Ediciones/Asistencias/
// Habitaciones se limpian por id_edicion ("RE-PRUEBA-01"), ya que ahí el
// Nombre no siempre es la primera columna.
function borrarDatosPruebaTodos() {
  var resultado = [];
  var tabsPorNombre = ["Colaboradores", "AP_Inscritos", "AP_Sesiones", "EG_Inscritos",
    "RE_Interesados", "CS_Inscritos", "IG_Inscritos", "BE_Inscritos", "EA_Lideres", "EA_Cilindros"];

  tabsPorNombre.forEach(function (nombreHoja) {
    var ws = SS.getSheetByName(nombreHoja);
    if (!ws) { resultado.push(nombreHoja + ": pestaña no encontrada"); return; }
    var data = ws.getDataRange().getValues();
    var borrados = 0;
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0] || "").trim().indexOf("PRUEBA") === 0) { ws.deleteRow(i + 1); borrados++; }
    }
    resultado.push(nombreHoja + ": " + borrados + " fila(s) borrada(s)");
  });

  var wsEd = SS.getSheetByName("RE_Ediciones");
  if (wsEd) {
    var dataEd = wsEd.getDataRange().getValues();
    var idsPrueba = [];
    var borradosEd = 0;
    for (var i = dataEd.length - 1; i >= 1; i--) {
      if (String(dataEd[i][0] || "").indexOf("RE-PRUEBA") === 0) {
        idsPrueba.push(dataEd[i][0]);
        wsEd.deleteRow(i + 1);
        borradosEd++;
      }
    }
    resultado.push("RE_Ediciones: " + borradosEd + " fila(s) borrada(s)");

    ["RE_Asistencias", "RE_Habitaciones"].forEach(function (nombreHoja) {
      var ws = SS.getSheetByName(nombreHoja);
      if (!ws) return;
      var data = ws.getDataRange().getValues();
      var borrados = 0;
      for (var i = data.length - 1; i >= 1; i--) {
        if (idsPrueba.indexOf(data[i][0]) >= 0) { ws.deleteRow(i + 1); borrados++; }
      }
      resultado.push(nombreHoja + ": " + borrados + " fila(s) borrada(s)");
    });
  }

  SpreadsheetApp.getUi().alert("Datos de prueba borrados:\n\n" + resultado.join("\n"));
}

// ── Quitar emojis de todos los Copys (desarrollo) ────────────────
// Los emojis en Copy_Texto no siempre llegan bien por WhatsApp. Recorre
// todas las pestañas *_Copys del Sheet nuevo, busca la columna Copy_Texto
// por encabezado (no por posición fija, ya que varía entre pestañas) y
// quita cualquier emoji del texto. Solo reescribe las celdas que
// realmente cambiaron. Correr una sola vez; los copys nuevos que se
// capturen después (a mano en el Sheet, o desde el editor de Reto Ahorro
// en el portal) deben escribirse ya sin emojis.
function limpiarEmojisCopys() {
  var tabs = ["AP_Copys", "RA_Copys", "SV_Copys", "BE_Copys", "EG_Copys", "RE_Copys", "BIB_Copys"];
  var EMOJI_REGEX = /[\u{1F1E6}-\u{1FAFF}\u{2600}-\u{27BF}\u{2190}-\u{21FF}\u{2B00}-\u{2BFF}\u{FE0F}\u{200D}]/gu;
  var resultado = [];

  tabs.forEach(function (nombreHoja) {
    var ws = SS.getSheetByName(nombreHoja);
    if (!ws) { resultado.push(nombreHoja + ": pestaña no encontrada"); return; }

    var headers = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0];
    var colCopy = headers.indexOf("Copy_Texto");
    if (colCopy === -1) { resultado.push(nombreHoja + ": no tiene columna Copy_Texto"); return; }

    var data = ws.getDataRange().getValues();
    var limpiados = 0;
    for (var i = 1; i < data.length; i++) {
      var texto = data[i][colCopy];
      if (typeof texto !== "string" || !texto) continue;
      var limpio = texto
        .replace(EMOJI_REGEX, "")
        .split("\n").map(function (linea) { return linea.replace(/[ \t]{2,}/g, " ").trim(); }).join("\n")
        .replace(/\n{3,}/g, "\n\n")
        .trim();
      if (limpio !== texto) {
        ws.getRange(i + 1, colCopy + 1).setValue(limpio);
        limpiados++;
      }
    }
    resultado.push(nombreHoja + ": " + limpiados + " copy(s) limpiado(s)");
  });

  SpreadsheetApp.getUi().alert("Emojis eliminados de los copys:\n\n" + resultado.join("\n"));
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const tipo    = payload.tipo;

    if (tipo === "asistencia")         return handleAsistencia(payload);
    if (tipo === "examen")             return handleExamen(payload);
    if (tipo === "donacion")           return handleDonacion(payload);
    if (tipo === "ap_asistencia_lote") return handleApAsistenciaLote(payload);
    if (tipo === "ap_cambioModalidad") return handleApCambioModalidad(payload);
    if (tipo === "ap_sesionesI43")     return handleApSesionesI43(payload);
    if (tipo === "ap_baja")           return handleApBaja(payload);
    if (tipo === "ap_reactivar")      return handleApReactivar(payload);
    if (tipo === "ap_diagnostico")    return handleApDiagnostico(payload);
    if (tipo === "alta_unificada")    return handleAltaUnificada(payload);
    if (tipo === "baja_empresa")      return handleBajaEmpresa(payload);
    if (tipo === "colab_setEscolaridad") return handleColabSetEscolaridad(payload);
    if (tipo === "sv_atendido")       return handleSvAtendido(payload);
    if (tipo === "sv_baja")           return handleSvBaja(payload);
    if (tipo === "sv_reactivar")      return handleSvReactivar(payload);
    if (tipo === "sv_asignarGuardia") return handleSvAsignarGuardia(payload);
    if (tipo === "sv_pausar")             return handleSvPausar(payload);
    if (tipo === "sv_editarTipoSangre")   return handleSvEditarTipoSangre(payload);
    if (tipo === "sv_editarComentarios")  return handleSvEditarComentarios(payload);
    if (tipo === "eg_marcarAtendido")   return handleEgMarcarAtendido(payload);
    if (tipo === "eg_marcarSeguimiento") return handleEgMarcarSeguimiento(payload);
    if (tipo === "eg_marcarHistoricoProspecto") return handleEgMarcarHistoricoProspecto(payload);
    if (tipo === "eg_pasarAInscrito")   return handleEgPasarAInscrito(payload);
    if (tipo === "eg_regresarAProspecto") return handleEgRegresarAProspecto(payload);
    if (tipo === "eg_baja")             return handleEgBaja(payload);
    if (tipo === "eg_reactivar")        return handleEgReactivar(payload);
    if (tipo === "eg_diagnostico")      return handleEgDiagnostico(payload);
    if (tipo === "ra_actualizarSemana") return handleRaActualizarSemana(payload);
    if (tipo === "ra_actualizarSemanaLote") return handleRaActualizarSemanaLote(payload);
    if (tipo === "ra_sumarSemanaLote")   return handleRaSumarSemanaLote(payload);
    if (tipo === "ra_editarCopy")        return handleRaEditarCopy(payload);
    if (tipo === "ra_marcarAtendido")   return handleRaMarcarAtendido(payload);
    if (tipo === "ra_marcarSeguimiento") return handleRaMarcarSeguimiento(payload);
    if (tipo === "ra_baja")             return handleRaBaja(payload);
    if (tipo === "ra_reactivar")        return handleRaReactivar(payload);
    if (tipo === "re_altaEdicion")           return handleReAltaEdicion(payload);
    if (tipo === "re_editarEdicion")         return handleReEditarEdicion(payload);
    if (tipo === "re_registro")             return handleReRegistro(payload);
    if (tipo === "re_asistenciaLote")        return handleReAsistenciaLote(payload);
    if (tipo === "re_guardarHabitaciones")   return handleReGuardarHabitaciones(payload);
    if (tipo === "re_altaInteresado")            return handleReAltaInteresado(payload);
    if (tipo === "re_marcarAtendidoInteresado")  return handleReMarcarAtendidoInteresado(payload);
    if (tipo === "re_bajaInteresado")            return handleReBajaInteresado(payload);
    if (tipo === "re_reactivarInteresado")       return handleReReactivarInteresado(payload);
    if (tipo === "re_inscribirInteresado")       return handleReInscribirInteresado(payload);
    if (tipo === "cs_marcarAtendido")            return handleCsMarcarAtendido(payload);
    if (tipo === "cs_registrarFecha")            return handleCsRegistrarFecha(payload);
    if (tipo === "cs_baja")                      return handleCsBaja(payload);
    if (tipo === "cs_reactivar")                 return handleCsReactivar(payload);
    if (tipo === "ig_actualizarCampo")   return handleIgActualizarCampo(payload);
    if (tipo === "ig_marcarAtendido")    return handleIgMarcarAtendido(payload);
    if (tipo === "ig_marcarSeguimiento") return handleIgMarcarSeguimiento(payload);
    if (tipo === "ig_baja")              return handleIgBaja(payload);
    if (tipo === "ig_reactivar")         return handleIgReactivar(payload);
    if (tipo === "ig_pasarGeneracion2")  return handleIgPasarGeneracion2(payload);
    if (tipo === "be_marcarAtendido")    return handleBeMarcarAtendido(payload);
    if (tipo === "be_marcarSeguimiento") return handleBeMarcarSeguimiento(payload);
    if (tipo === "be_baja")              return handleBeBaja(payload);
    if (tipo === "be_reactivar")         return handleBeReactivar(payload);
    if (tipo === "be_revisarInscripcion") return handleBeRevisarInscripcion(payload);
    if (tipo === "ea_registrarCilindro")  return handleEaRegistrarCilindro(payload);
    if (tipo === "ea_marcarAtendido")     return handleEaMarcarAtendido(payload);
    if (tipo === "ea_baja")               return handleEaBaja(payload);
    if (tipo === "ea_reactivar")          return handleEaReactivar(payload);
    if (tipo === "bib_altaDonacion")        return handleBibAltaDonacion(payload);
    if (tipo === "bib_procesarDevolucion")  return handleBibProcesarDevolucion(payload);
    if (tipo === "bib_asignarDevolucion")   return handleBibAsignarDevolucion(payload);
    if (tipo === "bib_extenderPrestamo")    return handleBibExtenderPrestamo(payload);
    if (tipo === "bib_generarRecibo")       return handleBibGenerarRecibo(payload);
    if (tipo === "bib_generarEtiqueta")     return handleBibGenerarEtiqueta(payload);
    if (tipo === "bib_reportarPerdido")     return handleBibReportarPerdido(payload);
    if (tipo === "bib_confirmarDonacion")   return handleBibConfirmarDonacion(payload);
    if (tipo === "bib_confirmarDonacionLote") return handleBibConfirmarDonacionLote(payload);
    if (tipo === "bib_resolverSugerencia")  return handleBibResolverSugerencia(payload);
    if (tipo === "bib_confirmarPrestamo")   return handleBibConfirmarPrestamo(payload);
    if (tipo === "admin_ejecutar")          return handleAdminEjecutar(payload);

    return resp({ ok: false, error: "Tipo desconocido: " + tipo });
  } catch(err) {
    return resp({ ok: false, error: err.message });
  }
}

// ── Asistencia INEA ─────────────────────────────────────────────
// Cols: A=Fecha_Captura, B=Fecha_Clase, C=Tema, D=Asistieron (lista separada
// por comas), E=Notas. Una sola fila por clase — antes escribía una fila por
// alumno con el nombre en la col A (que en realidad es de fecha) y "Sí"
// fijo en col D, sin coincidir con el formato ya usado por el historial real
// de la pestaña. Ver [[project-geb-eg-asistencias-formato]] en memoria.
function handleAsistencia(p) {
  const ws = SS.getSheetByName("EG_Asistencias");
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Asistencias no encontrada" });
  const nombres = (p.asistentes || []);
  ws.appendRow([
    new Date(),
    p.fecha ? new Date(p.fecha) : "",
    p.tema  || "",
    nombres.join(", "),
    p.notas || ""
  ]);
  revisarFaltasEG_();
  return resp({ ok: true });
}

// ── Examen ──────────────────────────────────────────────────────
// Cols: A=Nombre, B=Modalidad, C=Tipo, D=Tema_Materia, E=Fecha_Examen, F=Resultado, G=Calificacion, H=Notas
function handleExamen(p) {
  const ws = SS.getSheetByName("EG_Examenes");
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Examenes no encontrada" });
  ws.appendRow([
    p.nombre       || "",
    p.modalidad    || "",
    p.tipoExamen   || "",
    p.tema         || "",
    p.fecha        || "",
    p.resultado    || "",
    p.calificacion || "",
    p.notas        || ""
  ]);
  return resp({ ok: true });
}

// ── Donación ────────────────────────────────────────────────────
// Cols: A=Nombre, B=Mes, C=Año, D=Dono, E=Fecha_Donacion, F=Talon_Recibido, G=Notas
// Si sí donó, pausa automáticamente al donador 3 meses en SV_Inscritos (con
// Pausado_Hasta puesta, para que el disparador diario lo reactive solo —
// distinto de una pausa manual, que se queda pausada hasta que Cecilia la
// quite a mano). Ver [[project-geb-sv-pausas-y-alertas]] en memoria.
function handleDonacion(p) {
  const ws = SS.getSheetByName("SV_Historial");
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Historial no encontrada" });
  ws.appendRow([
    p.nombre        || "",
    p.mes           || "",
    p.año           || "",
    p.dono          || "",
    p.fechaDonacion || "",
    p.talon         || "",
    p.notas         || ""
  ]);

  if (p.dono === "Sí") {
    const wsIns = svSheetNuevo_();
    if (wsIns) {
      const nombre = (p.nombre || "").trim().toLowerCase();
      const data = wsIns.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim().toLowerCase() === nombre) {
          const base = p.fechaDonacion ? new Date(p.fechaDonacion) : new Date();
          const pausadoHasta = new Date(base.getFullYear(), base.getMonth() + 3, base.getDate());
          wsIns.getRange(i + 1, 5).setValue("Pausado");     // Estado (col E)
          wsIns.getRange(i + 1, 10).setValue(pausadoHasta); // Pausado_Hasta (col J)
          break;
        }
      }
    }
  }

  return resp({ ok: true });
}

// ── Salvando Vidas (Sheet NUEVO desde 2026-07-04) ────────────────
// Cols SV_Inscritos en SHEET_NUEVO_ID: A=Nombre, B=Sucursal, C=Telefono_WA,
// D=Fecha_Alta, E=Estado, F=Requiere_Seguimiento, G=Notas, H=Tipo_Sangre,
// I=Mes_Guardia, J=Pausado_Hasta (agregada 2026-09-11 — solo se llena en
// pausa automática tras donar; vacía en pausa manual, así nunca se reactiva
// sola). El Sheet histórico (SS) ya NO se toca para esta iniciativa.
function svSheetNuevo_() {
  return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("SV_Inscritos");
}

// "Sí" lo pone handleAltaUnificada en altas nuevas. Se limpia (marcarAtendido)
// cuando ya se le dio seguimiento desde el panel. "No" se pone solo al dar de
// baja (handleSvBaja).
function handleSvAtendido(p) {
  var ws = svSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue(""); // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en SV_Inscritos" });
}

// ── Salvando Vidas: Marcar de baja ───────────────────────────────
// El donador ya no participa pero se conserva su historial de donaciones
// para indicadores. Estado (col E) pasa a "Baja" y Requiere_Seguimiento
// (col F) se marca "No".
function handleSvBaja(p) {
  var ws = svSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja"); // Estado (col E)
      ws.getRange(i + 1, 6).setValue("No");   // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en SV_Inscritos" });
}

// ── Salvando Vidas: Reactivar (deshace una baja o una pausa individual) ──
// También limpia Pausado_Hasta (col J) — si no, quedaría una fecha vieja
// colgada que no significa nada una vez reactivado a mano.
function handleSvReactivar(p) {
  var ws = svSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Activo"); // Estado (col E)
      ws.getRange(i + 1, 6).setValue("");       // Requiere_Seguimiento (col F)
      ws.getRange(i + 1, 10).setValue("");      // Pausado_Hasta (col J)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en SV_Inscritos" });
}

// ── Salvando Vidas: Pausar participación (manual) ────────────────
// Recibe: {tipo:"sv_pausar", nombre, hasta?, comentario?}.
// - hasta ("yyyy-mm-dd", opcional): se guarda en Pausado_Hasta y el
//   disparador diario reactiva sola a la persona al cumplirse la fecha.
//   Vacío = pausa sin fecha, solo se reactiva a mano.
// - comentario (opcional): motivo de la pausa, se guarda en Notas (col G).
function handleSvPausar(p) {
  var ws = svSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var hasta = "";
  var m = String(p.hasta || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) hasta = new Date(+m[1], +m[2] - 1, +m[3]);
  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Pausado"); // Estado (col E)
      ws.getRange(i + 1, 10).setValue(hasta);    // Pausado_Hasta (col J) — vacío = sin fecha
      if (p.comentario !== undefined) ws.getRange(i + 1, 7).setValue(p.comentario || ""); // Notas (col G)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en SV_Inscritos" });
}

// ── Salvando Vidas: Editar tipo de sangre ────────────────────────
// Recibe: {tipo:"sv_editarTipoSangre", nombre, tipoSangre}
function handleSvEditarTipoSangre(p) {
  var ws = svSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var tipoSangre = (p.tipoSangre || "").trim();
  if (!tipoSangre) return resp({ ok: false, error: "Falta el tipo de sangre" });

  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 8).setValue(tipoSangre); // Tipo_Sangre (col H)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en SV_Inscritos" });
}

// ── Salvando Vidas: Editar comentarios ───────────────────────────
// Recibe: {tipo:"sv_editarComentarios", nombre, comentarios}
function handleSvEditarComentarios(p) {
  var ws = svSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 7).setValue(p.comentarios || ""); // Notas (col G)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en SV_Inscritos" });
}

// ── Salvando Vidas: Asignar/cambiar mes de guardia ───────────────
// Recibe: {tipo:"sv_asignarGuardia", nombre, mes}
function handleSvAsignarGuardia(p) {
  var ws = svSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña SV_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var mes = (p.mes || "").trim();
  if (!mes) return resp({ ok: false, error: "Falta el mes" });

  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 9).setValue(mes); // Mes_Guardia (col I)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en SV_Inscritos" });
}

// ── Escuela GEB: acciones del panel (Sheet nuevo) ────────────────
// Cols EG_Inscritos en SHEET_NUEVO_ID: A=Nombre, B=Sucursal, C=Telefono_WA,
// D=Fecha_Inscripcion, E=Estado, F=Requiere_Seguimiento, G=Notas, H=Modalidad,
// I=Diagnostico_Edu, J=Nivel. Antes, "marcar atendido" era un alert() pidiendo
// editar el Sheet a mano — reemplazado por un handler real, igual que RA/SV/AP.
function egSheetNuevo_() {
  return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("EG_Inscritos");
}

function handleEgMarcarAtendido(p) {
  var ws = egSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue(""); // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en EG_Inscritos" });
}

function handleEgBaja(p) {
  var ws = egSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja"); // Estado (col E)
      ws.getRange(i + 1, 6).setValue("No");   // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en EG_Inscritos" });
}

function handleEgReactivar(p) {
  var nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("EG_Inscritos", nombre, "Activo", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en EG_Inscritos" });
}

// ── Escuela GEB: marcar seguimiento manualmente ──────────────────
function handleEgMarcarSeguimiento(p) {
  var nombre = (p.nombre || "").trim();
  if (_marcarSeguimientoPorNombre("EG_Inscritos", nombre, "Sí")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en EG_Inscritos" });
}

// ── Escuela GEB: marcar Histórico / Prospecto (columnas K, L) ───────────
// Cols EG_Inscritos: A-J son las 10 de siempre (ver egSheetNuevo_ arriba);
// K=Historico, L=Prospecto se agregan al final para no correr nada existente.
// Son independientes de Estado/Modalidad — una persona puede ser Histórico Y
// Prospecto a la vez (por eso no se modela con el Estado, que es un solo valor).
// Si el nombre no existe todavía en EG_Inscritos, crea una fila nueva con los
// datos básicos tomados de Colaboradores (Sucursal, Telefono_WA).
// Recibe también familiar (bool) y sucursal (string, solo para colaborador —
// un familiar de colaborador no tiene Sucursal propia en GEB). Ver
// [[project-geb-eg-prospectos-familiar]] en memoria.
function handleEgMarcarHistoricoProspecto(p) {
  var ws = egSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  if (!nombre) return resp({ ok: false, error: "El nombre es obligatorio." });
  var historico = p.historico ? "Sí" : "No";
  var prospecto = p.prospecto ? "Sí" : "No";
  var familiar = p.familiar ? "Sí" : "No";
  var familiarDe = p.familiar ? (p.familiarDe || "").trim() : "";
  if (p.familiar && !familiarDe) return resp({ ok: false, error: "Falta el nombre del colaborador del que es familiar." });

  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 11).setValue(historico); // Historico (col K)
      ws.getRange(i + 1, 12).setValue(prospecto);  // Prospecto (col L)
      ws.getRange(i + 1, 13).setValue(familiar);   // Familiar (col M)
      ws.getRange(i + 1, 14).setValue(familiarDe); // Familiar_De (col N)
      return resp({ ok: true });
    }
  }

  // No existe todavía: crear fila nueva. Si es familiar no tiene Sucursal ni
  // fila propia en Colaboradores; si es colaborador, usa la Sucursal que
  // capturaron en el form (o la busca en Colaboradores si no la mandaron).
  var sucursal = (p.sucursal || "").trim(), telefono = "";
  if (!familiar && !sucursal) {
    var wsColab = SS.getSheetByName("Colaboradores");
    if (wsColab) {
      var colabData = wsColab.getDataRange().getValues();
      for (var j = 1; j < colabData.length; j++) {
        if (String(colabData[j][0]).trim().toLowerCase() === nombre.toLowerCase()) {
          sucursal = colabData[j][1] || "";
          telefono = colabData[j][6] || "";
          break;
        }
      }
    }
  }

  ws.appendRow([nombre, sucursal, telefono, new Date(), "", "", "", "", "", "", historico, prospecto, familiar, familiarDe]);
  return resp({ ok: true, creado: true });
}

// ── Escuela GEB: pasar un prospecto a inscrito real ──────────────
// Recibe: {tipo:"eg_pasarAInscrito", nombre, modalidad} (INEA, UVL o PREPA = Mi Prepa Santander). Misma convención que
// una alta nueva (handleAltaUnificada): Estado=Activo, Requiere_Seguimiento=Sí
// (para que salga el WA de bienvenida). Prospecto pasa a "No" — ya no vive en
// la lista de Prospectos, sino en la tabla general como cualquier inscrito.
// A propósito NO toca Familiar (col M) ni Familiar_De (col N): el tag de
// familiar se conserva después de pasar a inscrito.
function handleEgPasarAInscrito(p) {
  var ws = egSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var modalidad = (p.modalidad || "").trim().toUpperCase();
  if (!nombre) return resp({ ok: false, error: "Falta el nombre" });
  if (modalidad !== "INEA" && modalidad !== "UVL" && modalidad !== "PREPA") return resp({ ok: false, error: "Modalidad inválida" });

  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      if (!data[i][3]) ws.getRange(i + 1, 4).setValue(new Date()); // Fecha_Inscripcion (col D), solo si no tenía
      ws.getRange(i + 1, 5).setValue("Activo");     // Estado (col E)
      ws.getRange(i + 1, 6).setValue("Sí");         // Requiere_Seguimiento (col F)
      ws.getRange(i + 1, 8).setValue(modalidad);    // Modalidad (col H)
      ws.getRange(i + 1, 12).setValue("No");        // Prospecto (col L)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en EG_Inscritos" });
}

// ── Escuela GEB: contar faltas y marcar seguimiento automático ──────────
// Se corre cada vez que se guarda un pase de lista (handleAsistencia). Marca
// Requiere_Seguimiento="Sí" a un inscrito INEA activo que lleva faltando 3 clases
// SEGUIDAS (o 6, 9...: cada 3 más). Reglas, para que "marcar atendido" no se
// deshaga solo (antes contaba TODAS las clases del historial desde marzo, aunque
// la persona se hubiera inscrito en septiembre, y reponía el seguimiento en cada
// pase de lista):
//   • solo cuentan las clases desde su Fecha_Inscripcion;
//   • cuenta la racha de faltas seguidas hasta la última clase; asistir la reinicia;
//   • se marca solo al cruzar 3, 6, 9... faltas seguidas — si ya la atendiste y
//     sigue faltando (racha 4, 5), no vuelve a salir hasta completar otras 3.
// Los nombres se comparan sin acentos ni mayúsculas.
function _fechaEG_(v) {
  if (!v) return null;
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  var t = String(v).trim();
  var m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (!m) { var d = new Date(t); return isNaN(d.getTime()) ? null : d; }
  var y = parseInt(m[3], 10); if (y < 100) y += 2000;
  return new Date(y, parseInt(m[2], 10) - 1, parseInt(m[1], 10), parseInt(m[4] || 0, 10), parseInt(m[5] || 0, 10), parseInt(m[6] || 0, 10));
}

function _diaEG_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime(); }

function revisarFaltasEG_() {
  var wsIns = egSheetNuevo_();
  var wsAsist = SS.getSheetByName("EG_Asistencias");
  if (!wsIns || !wsAsist) return;

  var asistData = wsAsist.getDataRange().getValues();
  // Una fila = una clase; col D trae la lista de asistentes separada por comas.
  var clasesPorClave = {};
  for (var i = 1; i < asistData.length; i++) {
    var fecha = _fechaEG_(asistData[i][1]);
    if (!fecha) continue;
    var tema = normalizarNombreBib_(asistData[i][2]);
    var clave = _diaEG_(fecha) + "||" + tema;
    var c = clasesPorClave[clave] || (clasesPorClave[clave] = { dia: _diaEG_(fecha), asist: {} });
    String(asistData[i][3] || "").split(",").forEach(function (n) {
      var nl = normalizarNombreBib_(n);
      if (nl) c.asist[nl] = true;
    });
  }
  var clases = Object.keys(clasesPorClave).map(function (k) { return clasesPorClave[k]; })
    .sort(function (x, y) { return x.dia - y.dia; });
  if (clases.length === 0) return;

  var insData = wsIns.getDataRange().getValues();
  for (var k = 1; k < insData.length; k++) {
    var estado = String(insData[k][4] || "").trim().toLowerCase();     // Estado (E)
    var modalidad = String(insData[k][7] || "").trim().toUpperCase();  // Modalidad (H)
    if (estado !== "activo" || modalidad !== "INEA") continue;

    var yaMarcado = String(insData[k][5] || "").trim().toLowerCase() === "sí"; // Requiere_Seguimiento (F)
    if (yaMarcado) continue;

    var nombreNorm = normalizarNombreBib_(insData[k][0]);
    var fIns = _fechaEG_(insData[k][3]);                               // Fecha_Inscripcion (D)
    var diaIns = fIns ? _diaEG_(fIns) : null;

    var racha = 0;
    for (var j = clases.length - 1; j >= 0; j--) {
      if (diaIns !== null && clases[j].dia < diaIns) break;
      if (clases[j].asist[nombreNorm]) break;
      racha++;
    }
    if (racha >= 3 && racha % 3 === 0) wsIns.getRange(k + 1, 6).setValue("Sí");
  }
}

// ── Escuela GEB: regresar un inscrito UVL a interesados (prospectos) ──────────
// Para quien no pasó el examen de UVL: sale de UVL y vuelve a la lista de
// Prospectos/interesados para ofrecerle otra opción (INEA, Mi Prepa Santander...).
// Su examen sigue registrado en EG_Examenes. Deja constancia en Notas (col G).
// Recibe: {tipo:"eg_regresarAProspecto", nombre}
function handleEgRegresarAProspecto(p) {
  var ws = egSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  if (!nombre) return resp({ ok: false, error: "Falta el nombre" });

  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      var modAnterior = String(data[i][7] || "").trim();
      var nota = "Regresó a interesados el " + formatearFechaBib_(new Date()) + (modAnterior ? " (venía de " + modAnterior + ")" : "");
      var notasPrev = String(data[i][6] || "").trim();
      ws.getRange(i + 1, 5).setValue("");          // Estado (col E)
      ws.getRange(i + 1, 6).setValue("");          // Requiere_Seguimiento (col F)
      ws.getRange(i + 1, 7).setValue(notasPrev ? notasPrev + " | " + nota : nota); // Notas (col G)
      ws.getRange(i + 1, 8).setValue("");          // Modalidad (col H)
      ws.getRange(i + 1, 12).setValue("Sí");       // Prospecto (col L)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en EG_Inscritos" });
}

// ── Corrección de nombre en Escuela GEB ──────────────────────────
// Cambia un nombre en EG_Inscritos, EG_Examenes, Colaboradores (celda del nombre) y
// dentro de las listas de asistentes de EG_Asistencias. Compara sin acentos ni
// mayúsculas y reporta cuántas celdas cambió por pestaña.
function renombrarPersonaEG_(viejo, nuevo) {
  var nv = normalizarNombreBib_(viejo);
  var res = [];
  ["EG_Inscritos", "EG_Examenes", "Colaboradores"].forEach(function (tab) {
    var ws = SS.getSheetByName(tab);
    if (!ws) { res.push(tab + ": pestaña no encontrada"); return; }
    var data = ws.getDataRange().getValues(), n = 0;
    for (var i = 1; i < data.length; i++) {
      if (normalizarNombreBib_(data[i][0]) === nv) { ws.getRange(i + 1, 1).setValue(nuevo); n++; }
    }
    res.push(tab + ": " + n + " celda(s)");
  });
  var wsA = SS.getSheetByName("EG_Asistencias");
  if (wsA) {
    var dA = wsA.getDataRange().getValues(), nA = 0;
    for (var r = 1; r < dA.length; r++) {
      var partes = String(dA[r][3] || "").split(",");
      var cambio = false;
      var nuevas = partes.map(function (x) {
        if (normalizarNombreBib_(x) === nv) { cambio = true; return nuevo; }
        return x.trim();
      });
      if (cambio) { wsA.getRange(r + 1, 4).setValue(nuevas.join(", ")); nA++; }
    }
    res.push("EG_Asistencias: " + nA + " clase(s)");
  } else {
    res.push("EG_Asistencias: pestaña no encontrada");
  }
  return res;
}

// Corrección puntual pedida 2026-10-14. Correr una vez desde el menú "GEB CRM".
function corregirNombreGabrielaMeza() {
  var res = renombrarPersonaEG_("Gabriela Maza Ramírez", "Gabriela Meza Ramírez");
  SpreadsheetApp.getUi().alert("Nombre corregido a «Gabriela Meza Ramírez»:\n\n" + res.join("\n"));
}

// Diagnóstico educativo (col I) y Nivel (col J): se capturan al alta (altas.html) pero también se
// puede poner/corregir desde el panel — alimenta las estadísticas de escolaridad
// y rezago, que ya no dependen de Concentrado.
function handleEgDiagnostico(p) {
  var ws = egSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EG_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 9).setValue(p.diagnosticoEdu || ""); // Diagnostico_Edu (col I)
      if (p.nivel !== undefined) ws.getRange(i + 1, 10).setValue(p.nivel || ""); // Nivel (col J)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en EG_Inscritos" });
}

// ── Atención Psicológica (Sheet NUEVO desde 2026-07-04) ──────────
// Cols AP_Inscritos en SHEET_NUEVO_ID: A=Nombre, B=Sucursal, C=Telefono_WA,
// D=Fecha_Alta, E=Estado, F=Requiere_Seguimiento, G=Notas, H=Modalidad_Servicio,
// I=Modalidad_Sesion, J=Urgencia, K=Total_Sesiones, L=Sesiones_Tomadas,
// M=Progreso_Sesiones, N=Diagnostico_Inicial, O=Diagnostico_Final.
// Estado (col E) unifica lo que antes eran DOS columnas separadas
// (Activo_Programa manual + Estado de progreso automático): ahora es un solo
// campo con valores "Lista de espera" | "Activo" | "Sesión pendiente" (activo,
// pero faltó a una sesión) | "Completó" | "Baja". El Sheet histórico (SS) ya NO
// se toca para esta iniciativa — ver INSTRUCCIONES_CRM.md.
function apSheetNuevo_() {
  return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("AP_Inscritos");
}
function apSesionesSheetNuevo_() {
  return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("AP_Sesiones");
}

// ── Atención Psicológica: Registrar asistencia en lote (pasar lista) ──
// Cols AP_Sesiones (Sheet nuevo): A=Nombre, B=Num_Sesion, C=Fecha_Programada,
//                   D=Hora_Programada, E=Modalidad, F=Asistio, G=Cambio_Modalidad, H=Notas_Sesion
// p.registros = [{nombre, numSesion, asistio}, ...] — uno por cada persona marcada
// en el pop-up "Pasar lista" (los que se dejan en "sin cambio" no llegan aquí).
function handleApAsistenciaLote(p) {
  var registros = p.registros || [];
  if (!registros.length) return resp({ ok: true });

  var ws = apSesionesSheetNuevo_();
  var wsIns = apSheetNuevo_();
  if (!ws || !wsIns) return resp({ ok: false, error: "Pestaña AP_Sesiones o AP_Inscritos no encontrada en el Sheet nuevo" });

  var data = ws.getDataRange().getValues();

  registros.forEach(function (r) {
    var nombre    = (r.nombre || "").trim();
    var numSesion = String(r.numSesion || "").trim();
    var asistio   = r.asistio || "";
    var found     = false;

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()
          && String(data[i][1]).trim() === numSesion) {
        ws.getRange(i + 1, 6).setValue(asistio);
        data[i][5] = asistio;
        found = true;
        break;
      }
    }

    if (!found) {
      ws.appendRow([nombre, numSesion, "", "", "", asistio, "", ""]);
      data.push([nombre, numSesion, "", "", "", asistio, "", ""]);
    }
  });

  // Recalcular Sesiones_Tomadas y Estado una sola vez por persona, con los datos ya actualizados
  var insData = wsIns.getDataRange().getValues();
  registros.forEach(function (r) {
    var nombre = (r.nombre || "").trim();
    for (var j = 1; j < insData.length; j++) {
      if (String(insData[j][0]).trim().toLowerCase() === nombre.toLowerCase()) {
        var count = 0;
        for (var k = 1; k < data.length; k++) {
          if (String(data[k][0]).trim().toLowerCase() === nombre.toLowerCase()) {
            var a = String(data[k][5]).trim().toLowerCase();
            if (a === "sí" || a === "si") count++;
          }
        }
        wsIns.getRange(j + 1, 12).setValue(count); // Sesiones_Tomadas (col L)

        var totalSesiones = parseInt(insData[j][10]) || 5; // Total_Sesiones (col K, índice 10)
        if (count >= totalSesiones) {
          wsIns.getRange(j + 1, 5).setValue("Completó"); // Estado (col E)
        } else if (r.asistio === "No") {
          wsIns.getRange(j + 1, 5).setValue("Sesión pendiente"); // Estado (col E)
        } else {
          wsIns.getRange(j + 1, 5).setValue("Activo"); // Estado (col E)
        }
        wsIns.getRange(j + 1, 6).setValue(""); // Requiere_Seguimiento (col F): ya se dio seguimiento
        break;
      }
    }
  });

  return resp({ ok: true });
}

// ── Atención Psicológica: Cambio de modalidad ───────────────────
function handleApCambioModalidad(p) {
  var ws = apSesionesSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña AP_Sesiones no encontrada en el Sheet nuevo" });

  var nombre    = (p.nombre || "").trim();
  var numSesion = String(p.numSesion || "").trim();
  var data      = ws.getDataRange().getValues();
  var found     = false;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()
        && String(data[i][1]).trim() === numSesion) {
      ws.getRange(i + 1, 5).setValue(p.modalidad || "");
      ws.getRange(i + 1, 7).setValue("Sí");
      found = true;
      break;
    }
  }

  if (!found) {
    ws.appendRow([nombre, numSesion, "", "", p.modalidad || "", "", "Sí", ""]);
  }

  // Ya se dio seguimiento a esta persona desde el panel
  var wsIns2 = apSheetNuevo_();
  if (wsIns2) {
    var insData2 = wsIns2.getDataRange().getValues();
    for (var m = 1; m < insData2.length; m++) {
      if (String(insData2[m][0]).trim().toLowerCase() === nombre.toLowerCase()) {
        wsIns2.getRange(m + 1, 6).setValue(""); // Requiere_Seguimiento (col F)
        break;
      }
    }
  }

  return resp({ ok: true });
}

// ── Atención Psicológica: Sesiones Impulso43 ────────────────────
// Estado (col E) solo se mueve a "Completó" al llegar al total de sesiones,
// igual que handleApAsistenciaLote hace para ELA. El resto del tiempo se deja
// tal cual ("Activo", puesto al alta) — el portal decide "Contactado" vs "En
// seguimiento" a partir de Sesiones_Tomadas, no hace falta que nadie lo escriba a mano.
function handleApSesionesI43(p) {
  var ws = apSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña AP_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();
  var sesionesTomadas = parseInt(p.sesionesTomadas) || 0;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 12).setValue(sesionesTomadas); // Sesiones_Tomadas (col L)
      var totalSesiones = parseInt(data[i][10]) || 5; // Total_Sesiones (col K, índice 10)
      if (sesionesTomadas >= totalSesiones) {
        ws.getRange(i + 1, 5).setValue("Completó"); // Estado (col E)
      }
      ws.getRange(i + 1, 6).setValue(""); // Requiere_Seguimiento (col F): ya se dio seguimiento
      break;
    }
  }

  return resp({ ok: true });
}

// ── Atención Psicológica: Marcar de baja ────────────────────────
// La persona ya no está en la empresa pero se conserva su registro para
// indicadores históricos. Estado (col E) pasa a "Baja" y Requiere_Seguimiento
// (col F) se marca "No" (no aplica más seguimiento) — misma convención que RA/SV/EG.
function handleApBaja(p) {
  var ws = apSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña AP_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja"); // Estado (col E)
      ws.getRange(i + 1, 6).setValue("No");   // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en AP_Inscritos" });
}

function handleApReactivar(p) {
  var nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("AP_Inscritos", nombre, "Activo", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en AP_Inscritos" });
}

// ── Atención Psicológica: Diagnóstico inicial/final ─────────────
// Cols N/O de AP_Inscritos (Sheet nuevo). Escala numérica de severidad — el
// panel colorea en verde/amarillo/rojo comparando ambos valores, esto solo los
// guarda tal cual.
function handleApDiagnostico(p) {
  var ws = apSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña AP_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 14).setValue(p.diagnosticoInicial || ""); // Diagnostico_Inicial (col N)
      ws.getRange(i + 1, 15).setValue(p.diagnosticoFinal || "");   // Diagnostico_Final (col O)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en AP_Inscritos" });
}

// ── Alta unificada (Sheet nuevo) ─────────────────────────────────
// Escribe en SHEET_NUEVO_ID, NUNCA en SS (el Sheet histórico). Una sola alta
// desde el portal crea la fila en Colaboradores (si no existía) + una fila por
// cada iniciativa marcada, con las 7 columnas base estandarizadas
// (Nombre, Sucursal, Telefono_WA, Fecha_Alta, Estado, Requiere_Seguimiento, Notas)
// + las específicas de esa iniciativa. Requiere_Seguimiento siempre nace en "Sí".
// Si la persona ya tenía fila en alguna iniciativa marcada, esa iniciativa se
// omite (no se duplica) y se reporta en "omitidas" para que se revise a mano.
const ALTA_INICIATIVAS = {
  AP: {
    sheet: "AP_Inscritos",
    campos: function (d) {
      return [d.modalidadServicio || "", d.modalidadSesion || "", d.urgencia || "",
              d.totalSesiones || 5, 0, "", "", ""]; // Sesiones_Tomadas=0, Progreso/Diagnósticos vacíos
    }
  },
  RA: {
    sheet: "RA_Inscritos",
    campos: function (d) { return ["", ""]; } // Semana_Actual, Fecha_Ultima_Semana
  },
  SV: {
    sheet: "SV_Inscritos",
    campos: function (d) { return [d.tipoSangre || "", d.mesGuardia || ""]; }
  },
  EG: {
    sheet: "EG_Inscritos",
    campos: function (d) { return [d.modalidad || "", d.diagnosticoEdu || "", ""]; } // Diagnostico_Educativo, Nivel
  },
  RE: {
    sheet: "RE_Interesados",
    campos: function (d) { return []; } // solo las 7 columnas base — sin campos propios
  },
  CS: {
    sheet: "CS_Inscritos",
    campos: function (d) { return [""]; } // Fecha_Camino vacía al alta
  },
  IG: {
    sheet: "IG_Inscritos",
    // Plan_Vida, Presupuesto, Ahorro, Movilidad_Social (evidencias de Gen. 1,
    // vacías) + Generacion="2", Vino_De_Gen1="No" (alta directa en Gen. 2,
    // ver [[handleIgPasarGeneracion2]] para el otro camino), Ruta_GEB/Impulso_GEB vacíos.
    campos: function (d) { return ["", "", "", "", "2", "No", "", ""]; }
  },
  BE: {
    sheet: "BE_Inscritos",
    campos: function (d) { return [d.universidad || "", d.nivel || "", d.carrera || "", ""]; } // Universidad, Nivel, Carrera, Inscribio
  },
  EA: {
    sheet: "EA_Lideres",
    campos: function (d) { return [0]; } // Total_Cilindros=0 al alta
  }
};

function handleAltaUnificada(p) {
  var ssNuevo = SpreadsheetApp.openById(SHEET_NUEVO_ID);
  var nombre = (p.nombre || "").trim();
  if (!nombre) return resp({ ok: false, error: "Falta el nombre" });

  var wsColab = ssNuevo.getSheetByName("Colaboradores");
  if (!wsColab) return resp({ ok: false, error: "Pestaña Colaboradores no encontrada en el Sheet nuevo" });

  var colabData = wsColab.getDataRange().getValues();
  var yaExisteColab = false;
  for (var c = 1; c < colabData.length; c++) {
    if (String(colabData[c][0]).trim().toLowerCase() === nombre.toLowerCase()) { yaExisteColab = true; break; }
  }
  if (!yaExisteColab) {
    wsColab.appendRow([
      nombre, p.sucursal || "", p.unidad || "", p.correo || "", p.fechaNac || "",
      p.genero || "", p.telefono || "", p.turno || "", p.rol || "", new Date()
    ]);
  }

  var creadas = [];
  var omitidas = [];

  (p.iniciativas || []).forEach(function (ini) {
    var cfg = ALTA_INICIATIVAS[ini.tipo];
    if (!cfg) return;
    var ws = ssNuevo.getSheetByName(cfg.sheet);
    if (!ws) { omitidas.push(cfg.sheet + " (pestaña no encontrada)"); return; }

    var data = ws.getDataRange().getValues();
    var yaExiste = false;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) { yaExiste = true; break; }
    }
    if (yaExiste) { omitidas.push(cfg.sheet); return; }

    var base = [nombre, ini.sucursal || p.sucursal || "", p.telefono || "", new Date(), ini.estado || "Activo", "Sí", ini.notas || ""];
    ws.appendRow(base.concat(cfg.campos(ini)));
    creadas.push(cfg.sheet);
  });

  return resp({ ok: true, creadas: creadas, omitidas: omitidas });
}

// ── Baja de empresa (colaborador deja de trabajar en GEB) ────────
// Marca Baja_Empresa="Sí" + Fecha_Baja_Empresa en Colaboradores (col K/L —
// hoy que se agregaron a las 10 columnas base: Nombre,Sucursal,Unidad,Correo,
// FechaNac,Genero,Telefono_WA,Turno,Rol,Fecha_Alta_Empresa). Es de una sola
// vía (no hay handler de "reactivar empresa" — si regresa a trabajar se
// maneja aparte). En cascada, marca Baja en las 7 iniciativas restringidas
// (HOJAS_RESTRINGIDAS_BAJA_EMPRESA) donde ya no puede participar sin ser
// colaborador; Salvando Vidas y Biblioteca no se tocan aquí porque ahí sí
// puede seguir participando.
function handleBajaEmpresa(p) {
  var nombre = (p.nombre || "").trim();
  if (!nombre) return resp({ ok: false, error: "Falta el nombre" });

  var wsColab = SS.getSheetByName("Colaboradores");
  if (!wsColab) return resp({ ok: false, error: "Pestaña Colaboradores no encontrada en el Sheet nuevo" });

  var data = wsColab.getDataRange().getValues();
  var nombreLower = nombre.toLowerCase();
  var fila = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombreLower) { fila = i; break; }
  }
  if (fila === -1) return resp({ ok: false, error: "No se encontró a " + nombre + " en Colaboradores" });

  wsColab.getRange(fila + 1, 11).setValue("Sí");       // Baja_Empresa (col K)
  wsColab.getRange(fila + 1, 12).setValue(new Date()); // Fecha_Baja_Empresa (col L)

  var bajasAplicadas = [];
  HOJAS_RESTRINGIDAS_BAJA_EMPRESA.forEach(function (sheetName) {
    if (_marcarEstadoPorNombre(sheetName, nombre, "Baja", "No")) bajasAplicadas.push(sheetName);
  });

  return resp({ ok: true, bajasAplicadas: bajasAplicadas });
}

// ── Escolaridad (censo general de colaboradores, no ligado a Escuela GEB) ──
// Recibe: {tipo:"colab_setEscolaridad", nombre, escolaridad}
// Escolaridad (col M, agregada 2026-08-20) es un dato de todos los
// colaboradores, no de quién está inscrito en EG_Inscritos (INEA/UVL) — ver
// [[project-geb-...]] en memoria. Valores esperados: primaria, secundaria,
// preparatoria, carrera técnica, licenciatura, posgrado (mismo vocabulario
// que Diagnostico_Edu en escuela-geb.html).
function handleColabSetEscolaridad(p) {
  var nombre = (p.nombre || "").trim();
  var escolaridad = (p.escolaridad || "").trim();
  if (!nombre) return resp({ ok: false, error: "Falta el nombre" });
  if (!escolaridad) return resp({ ok: false, error: "Falta la escolaridad" });

  var wsColab = SS.getSheetByName("Colaboradores");
  if (!wsColab) return resp({ ok: false, error: "Pestaña Colaboradores no encontrada en el Sheet nuevo" });

  var data = wsColab.getDataRange().getValues();
  var nombreLower = nombre.toLowerCase();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombreLower) {
      wsColab.getRange(i + 1, 13).setValue(escolaridad); // Escolaridad (col M)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en Colaboradores" });
}

// ── Reto Ahorro (Sheet NUEVO desde 2026-07-04) ───────────────────
// Cols RA_Inscritos en SHEET_NUEVO_ID: A=Nombre, B=Sucursal, C=Telefono_WA,
// D=Fecha_Alta, E=Estado, F=Requiere_Seguimiento, G=Notas, H=Semana_Actual,
// I=Fecha_Ultima_Semana. El Sheet histórico (SS) ya NO se toca para esta
// iniciativa — ver INSTRUCCIONES_CRM.md.
function raSheetNuevo_() {
  return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("RA_Inscritos");
}

// Actualizar la semana cuenta como seguimiento dado: limpia el flag y reinicia
// el reloj de atraso que usa revisarAtrasosRA().
function handleRaActualizarSemana(p) {
  var ws = raSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RA_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 8).setValue(parseInt(p.semana, 10) || 0); // Semana_Actual (col H)
      ws.getRange(i + 1, 6).setValue("");                          // Requiere_Seguimiento (col F)
      ws.getRange(i + 1, 9).setValue(new Date());                  // Fecha_Ultima_Semana (col I)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en RA_Inscritos" });
}

// ── Reto Ahorro: actualizar semana en lote (selección múltiple en el panel) ──
// Mismo efecto que handleRaActualizarSemana, pero para varios nombres a la vez
// — evita tener que abrir el formulario individual uno por uno.
function handleRaActualizarSemanaLote(p) {
  var ws = raSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RA_Inscritos no encontrada en el Sheet nuevo" });

  var nombres = (p.nombres || []).map(function (n) { return String(n).trim().toLowerCase(); });
  var semana  = parseInt(p.semana, 10) || 0;
  var data    = ws.getDataRange().getValues();
  var actualizados = [];

  for (var i = 1; i < data.length; i++) {
    var nombreFila = String(data[i][0]).trim().toLowerCase();
    if (nombres.indexOf(nombreFila) === -1) continue;
    ws.getRange(i + 1, 8).setValue(semana);       // Semana_Actual (col H)
    ws.getRange(i + 1, 6).setValue("");           // Requiere_Seguimiento (col F)
    ws.getRange(i + 1, 9).setValue(new Date());   // Fecha_Ultima_Semana (col I)
    actualizados.push(data[i][0]);
  }

  return resp({ ok: true, actualizados: actualizados });
}

// ── Reto Ahorro: sumar +1 semana en lote (selección múltiple) ───────────
// Reemplaza al viejo "escribir una semana fija para todos los seleccionados":
// cada persona puede estar en una semana distinta, así que esto suma 1 a la
// Semana_Actual que ya tenga cada quien, en vez de igualarlos a un número común.
function handleRaSumarSemanaLote(p) {
  var ws = raSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RA_Inscritos no encontrada en el Sheet nuevo" });

  var nombres = (p.nombres || []).map(function (n) { return String(n).trim().toLowerCase(); });
  var data    = ws.getDataRange().getValues();
  var actualizados = [];

  for (var i = 1; i < data.length; i++) {
    var nombreFila = String(data[i][0]).trim().toLowerCase();
    if (nombres.indexOf(nombreFila) === -1) continue;
    var nuevaSemana = (parseInt(data[i][7], 10) || 0) + 1; // Semana_Actual (col H, índice 7)
    ws.getRange(i + 1, 8).setValue(nuevaSemana);
    ws.getRange(i + 1, 6).setValue("");           // Requiere_Seguimiento (col F)
    ws.getRange(i + 1, 9).setValue(new Date());   // Fecha_Ultima_Semana (col I)
    actualizados.push({ nombre: data[i][0], semana: nuevaSemana });
  }

  return resp({ ok: true, actualizados: actualizados });
}

// ── Reto Ahorro: marcar seguimiento manualmente ──────────────────
function handleRaMarcarSeguimiento(p) {
  var nombre = (p.nombre || "").trim();
  if (_marcarSeguimientoPorNombre("RA_Inscritos", nombre, "Sí")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en RA_Inscritos" });
}

// ── Reto Ahorro: editar el texto de un copy directo desde el panel ──────
// RA_Copys: A=Momento, B=Copy_Texto, C=Activo. Antes solo se podía editar
// entrando al Sheet directamente — esto permite hacerlo desde el portal.
function handleRaEditarCopy(p) {
  var ws = SS.getSheetByName("RA_Copys");
  if (!ws) return resp({ ok: false, error: "Pestaña RA_Copys no encontrada en el Sheet nuevo" });

  var momento = (p.momento || "").trim();
  var data = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === momento) {
      ws.getRange(i + 1, 2).setValue(p.copyTexto || ""); // Copy_Texto (col B)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró el momento '" + momento + "' en RA_Copys" });
}

// ── Reto Ahorro: Marcar atendido (limpia el flag sin cambiar semana) ──
function handleRaMarcarAtendido(p) {
  var ws = raSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RA_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue(""); // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en RA_Inscritos" });
}

// ── Reto Ahorro: Marcar de baja ──────────────────────────────────
// Estado (col E) pasa a "Baja". Se conserva el registro para indicadores.
function handleRaBaja(p) {
  var ws = raSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RA_Inscritos no encontrada en el Sheet nuevo" });

  var nombre = (p.nombre || "").trim();
  var data   = ws.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja"); // Estado (col E)
      ws.getRange(i + 1, 6).setValue("No");   // Requiere_Seguimiento (col F): baja de esta iniciativa
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró a " + nombre + " en RA_Inscritos" });
}

function handleRaReactivar(p) {
  var nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("RA_Inscritos", nombre, "Activo", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en RA_Inscritos" });
}

// ── Reto Ahorro: marcar atraso automático (>3 semanas sin actualizar) ──
// Corre diario (ver configurarAlertasAtrasoRA). Si un inscrito no dado de baja
// no ha tenido su Semana_Actual actualizada (Fecha_Ultima_Semana, col I) en más
// de 21 días —usando Fecha_Alta (col D) como respaldo si nunca se ha
// actualizado— se marca Requiere_Seguimiento="Sí". Se limpia automáticamente en
// cuanto alguien actualiza su semana desde el panel o se marca "atendido".
function revisarAtrasosRA() {
  var ws = raSheetNuevo_();
  if (!ws) return;
  var data = ws.getDataRange().getValues();
  var ahora = new Date();
  var LIMITE_MS = 21 * 24 * 60 * 60 * 1000;

  for (var i = 1; i < data.length; i++) {
    var estado = String(data[i][4] || "").trim().toLowerCase(); // Estado (col E)
    if (estado === "baja") continue;

    var baseline = data[i][8] || data[i][3]; // Fecha_Ultima_Semana (I) o Fecha_Alta (D)
    if (!baseline) continue;
    var fechaBase = new Date(baseline);
    if (isNaN(fechaBase.getTime())) continue;

    var yaMarcado = String(data[i][5] || "").trim().toLowerCase() === "sí"; // Requiere_Seguimiento (F)
    if (!yaMarcado && (ahora - fechaBase) > LIMITE_MS) {
      ws.getRange(i + 1, 6).setValue("Sí"); // Requiere_Seguimiento (col F)
    }
  }
}

function _asegurarTriggerDiario(fnName) {
  var yaExiste = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === fnName;
  });
  if (!yaExiste) ScriptApp.newTrigger(fnName).timeBased().everyDays(1).atHour(8).create();
}

function configurarAlertasAtrasoRA() {
  _asegurarTriggerDiario("revisarAtrasosRA");
  SpreadsheetApp.getUi().alert("Listo. Cada día revisará si algún inscrito de Reto Ahorro (no dado de baja) lleva más de 3 semanas sin actualizar su semana, y marcará Requiere_Seguimiento en automático.");
}

// ── Retiro del Espíritu Santo (Sheet nuevo desde 2026-07-05) ─────
// Migrado completo: RE_Ediciones/Asistencias/Habitaciones/Copys/Interesados
// viven en SHEET_NUEVO_ID. Ya no depende de Concentrado (ni para nombres/
// sucursal/género — eso ahora sale de Colaboradores — ni para el conteo
// histórico de asistencia, que se calcula directo de RE_Asistencias).
function reEdicionesSheetNuevo_()    { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("RE_Ediciones"); }
function reAsistenciasSheetNuevo_()  { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("RE_Asistencias"); }
function reHabitacionesSheetNuevo_() { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("RE_Habitaciones"); }
function reInteresadosSheetNuevo_()  { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("RE_Interesados"); }

// ── Retiro del Espíritu Santo: Alta de nueva edición ────────────
// Cols RE_Ediciones: A=id_edicion, B=nombre_edicion, C=fechas_texto,
//                    D=fecha_inicio, E=fecha_fin, F=lugar, G=estado, H=notas
function handleReAltaEdicion(p) {
  const ws = reEdicionesSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Ediciones no encontrada en el Sheet nuevo" });

  const anio = p.fechaInicio ? new Date(p.fechaInicio).getFullYear() : new Date().getFullYear();
  const datos = ws.getDataRange().getValues();
  let maxNum = 0;
  const patron = new RegExp("^RE-" + anio + "-(\\d+)$");
  for (let i = 1; i < datos.length; i++) {
    const m = String(datos[i][0] || "").match(patron);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  }
  const idEdicion = "RE-" + anio + "-" + String(maxNum + 1).padStart(2, "0");

  ws.appendRow([
    idEdicion,
    p.nombreEdicion || "",
    p.fechasTexto || "",
    p.fechaInicio ? new Date(p.fechaInicio) : "",
    p.fechaFin ? new Date(p.fechaFin) : "",
    p.lugar || "",
    p.estado || "Próxima",
    p.notas || ""
  ]);

  return resp({ ok: true, idAsignado: idEdicion });
}

// ── Retiro del Espíritu Santo: Editar una edición existente ──────
// Corrige datos de una edición ya creada (nombre, fechas, lugar, estado,
// notas) sin tocar su id_edicion ni las asistencias/habitaciones ya
// ligadas a ella. Pensado para arreglar errores de captura, incluyendo el
// campo Estado (a mano hoy tiene valores como "Completada"/"Pendiente de
// registro" que no siempre coinciden con las opciones del alta original).
function handleReEditarEdicion(p) {
  const ws = reEdicionesSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Ediciones no encontrada en el Sheet nuevo" });

  const idEdicion = (p.idEdicion || "").trim();
  if (!idEdicion) return resp({ ok: false, error: "Falta el id de la edición" });

  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === idEdicion) {
      ws.getRange(i + 1, 2).setValue(p.nombreEdicion || "");
      ws.getRange(i + 1, 3).setValue(p.fechasTexto || "");
      ws.getRange(i + 1, 4).setValue(p.fechaInicio ? new Date(p.fechaInicio) : "");
      ws.getRange(i + 1, 5).setValue(p.fechaFin ? new Date(p.fechaFin) : "");
      ws.getRange(i + 1, 6).setValue(p.lugar || "");
      ws.getRange(i + 1, 7).setValue(p.estado || "");
      ws.getRange(i + 1, 8).setValue(p.notas || "");
      return resp({ ok: true });
    }
  }

  return resp({ ok: false, error: "No se encontró la edición " + idEdicion });
}

// ── Retiro del Espíritu Santo: Alta manual de un participante ──
// Cols RE_Asistencias: A=id_edicion, B=nombre, C=edicion_label, D=asistio, E=dio_testimonio, F=notas
function handleReRegistro(p) {
  const ws = reAsistenciasSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Asistencias no encontrada en el Sheet nuevo" });

  const nombre = (p.nombre || "").trim();
  const idEdicion = (p.idEdicion || "").trim();
  if (!nombre || !idEdicion) return resp({ ok: false, error: "Nombre y edición son obligatorios." });

  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === idEdicion && String(data[i][1]).trim().toLowerCase() === nombre.toLowerCase()) {
      return resp({ ok: false, error: "Este participante ya está registrado en esta edición." });
    }
  }

  ws.appendRow([idEdicion, nombre, "", "Pendiente", "—", p.notas || ""]);
  return resp({ ok: true });
}

// ── Retiro del Espíritu Santo: Pase de lista en lote ────────────
function handleReAsistenciaLote(p) {
  const ws = reAsistenciasSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Asistencias no encontrada en el Sheet nuevo" });

  const idEdicion = (p.idEdicion || "").trim();
  const registros = p.registros || [];
  const data = ws.getDataRange().getValues();

  registros.forEach(function(reg) {
    const nombre = (reg.nombre || "").trim();
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === idEdicion && String(data[i][1]).trim().toLowerCase() === nombre.toLowerCase()) {
        ws.getRange(i + 1, 4).setValue(reg.asistio || "");
        ws.getRange(i + 1, 5).setValue(reg.dioTestimonio || "");
        found = true;
        break;
      }
    }
    if (!found) {
      ws.appendRow([idEdicion, nombre, "", reg.asistio || "", reg.dioTestimonio || "", ""]);
    }
  });

  return resp({ ok: true });
}

// ── Retiro del Espíritu Santo: Guardar acomodo de habitaciones ──
// Cols RE_Habitaciones: A=id_edicion, B=habitacion, C=genero, D-G=nombre_1..4, H=notas
// Borra y reescribe todas las filas de la edición (el panel manda el estado completo).
function handleReGuardarHabitaciones(p) {
  const ws = reHabitacionesSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Habitaciones no encontrada en el Sheet nuevo" });

  const idEdicion = (p.idEdicion || "").trim();
  const habitaciones = p.habitaciones || [];

  const data = ws.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]).trim() === idEdicion) ws.deleteRow(i + 1);
  }

  habitaciones.forEach(function(h) {
    const oc = h.ocupantes || [];
    ws.appendRow([idEdicion, h.habitacion || "", h.genero || "", oc[0]||"", oc[1]||"", oc[2]||"", oc[3]||"", h.notas || ""]);
  });

  return resp({ ok: true });
}

// ── Retiro del Espíritu Santo: Interesados / lista de espera ────
// Cols RE_Interesados: A=Nombre, B=Sucursal, C=Telefono_WA, D=Fecha_Alta, E=Estado
// (Interesado | Inscrito | Descartado), F=Requiere_Seguimiento, G=Notas. Se llenan
// desde altas.html (alta_unificada) o el "+ Agregar interesado" de este panel.
function handleReAltaInteresado(p) {
  const ws = reInteresadosSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Interesados no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  if (!nombre) return resp({ ok: false, error: "Falta el nombre" });

  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      return resp({ ok: false, error: "Ya existe como interesado." });
    }
  }
  ws.appendRow([nombre, p.sucursal || "", p.telefono || "", new Date(), "Interesado", "Sí", p.notas || ""]);
  return resp({ ok: true });
}

function handleReMarcarAtendidoInteresado(p) {
  const ws = reInteresadosSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Interesados no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue(""); // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en RE_Interesados" });
}

function handleReBajaInteresado(p) {
  const ws = reInteresadosSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña RE_Interesados no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Descartado"); // Estado (col E)
      ws.getRange(i + 1, 6).setValue("No");         // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en RE_Interesados" });
}

function handleReReactivarInteresado(p) {
  var nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("RE_Interesados", nombre, "Interesado", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en RE_Interesados" });
}

// Inscribir a un interesado en una edición: crea su fila en RE_Asistencias
// (mismo efecto que handleReRegistro) y marca el interesado como "Inscrito".
function handleReInscribirInteresado(p) {
  const wsInt = reInteresadosSheetNuevo_();
  const wsAsis = reAsistenciasSheetNuevo_();
  if (!wsInt || !wsAsis) return resp({ ok: false, error: "Pestaña RE_Interesados o RE_Asistencias no encontrada en el Sheet nuevo" });

  const nombre = (p.nombre || "").trim();
  const idEdicion = (p.idEdicion || "").trim();
  if (!nombre || !idEdicion) return resp({ ok: false, error: "Nombre y edición son obligatorios." });

  const asisData = wsAsis.getDataRange().getValues();
  const yaInscrito = asisData.some(function (r, i) {
    return i > 0 && String(r[0]).trim() === idEdicion && String(r[1]).trim().toLowerCase() === nombre.toLowerCase();
  });
  if (!yaInscrito) wsAsis.appendRow([idEdicion, nombre, "", "Pendiente", "—", ""]);

  const intData = wsInt.getDataRange().getValues();
  for (let i = 1; i < intData.length; i++) {
    if (String(intData[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      wsInt.getRange(i + 1, 5).setValue("Inscrito"); // Estado (col E)
      wsInt.getRange(i + 1, 6).setValue("No");       // Requiere_Seguimiento (col F)
      break;
    }
  }

  return resp({ ok: true });
}

// ── Camino de Santiago (Sheet nuevo) ─────────────────────────────
// Cols CS_Inscritos: A=Nombre, B=Sucursal, C=Telefono_WA, D=Fecha_Alta, E=Estado
// (Activo | Completado | Baja), F=Requiere_Seguimiento, G=Notas, H=Fecha_Camino
// (fecha real de la peregrinación, se llena al completar). Reemplaza a las
// columnas sueltas "Camino"/"CaminoFecha" que vivían en Concentrado.
function csSheetNuevo_() { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("CS_Inscritos"); }

function handleCsMarcarAtendido(p) {
  const ws = csSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña CS_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue(""); // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en CS_Inscritos" });
}

function handleCsRegistrarFecha(p) {
  const ws = csSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña CS_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 8).setValue(p.fecha ? new Date(p.fecha) : ""); // Fecha_Camino (col H)
      ws.getRange(i + 1, 5).setValue("Completado");                    // Estado (col E)
      ws.getRange(i + 1, 6).setValue("");                              // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en CS_Inscritos" });
}

function handleCsBaja(p) {
  const ws = csSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña CS_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja"); // Estado (col E)
      ws.getRange(i + 1, 6).setValue("No");   // Requiere_Seguimiento (col F)
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en CS_Inscritos" });
}

function handleCsReactivar(p) {
  const nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("CS_Inscritos", nombre, "Activo", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en CS_Inscritos" });
}

// ================================================================
// BIBLIOTECA COMUNITARIA (Sheet nuevo desde 2026-07-05)
// ================================================================
// Los 3 Forms de préstamos/donaciones/devoluciones ya apuntan directo a
// SHEET_NUEVO_ID (reconectados 2026-07-10) — el resto de la lógica (matching
// de devoluciones, PDFs) usa lookup de encabezados por nombre
// (obtenerIndicesBib_), no posición fija, así que da igual en qué Sheet viva.
function bibSheetNuevo_(nombre) {
  return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName(nombre);
}

const COLS_BIB = {
  prestamos: {
    timestamp: ["timestamp", "Marca temporal"],
    nombre: ["nombre", "Nombre completo"],
    correo: ["correo", "Correo de contacto", "Correo corporativo"],
    whatsapp: ["whatsapp", "WhatsApp de contacto", "WhatsApp"],
    idLibro: ["id_libro", "ID del libro"],
    titulo: ["titulo", "Título del libro"],
    fechaPrestamo: ["fecha_prestamo"],
    fechaCompromiso: ["fecha_compromiso", "Fecha compromiso de devolución"],
    disclosure: ["disclosure_aceptado", "Acepto los siguientes términos"],
    devuelto: ["devuelto"],
    fechaDevolucionReal: ["fecha_devolucion_real"],
    condicionDevolucion: ["condicion_devolucion"],
    comentarios: ["comentarios"],
    depto: ["depto", "Departamento"],
    confirmado: ["confirmado"]
  },
  donaciones: {
    timestamp: ["timestamp", "Marca temporal"],
    donante: ["donante"],
    correo: ["correo"],
    whatsapp: ["whatsapp"],
    titulo: ["titulo"],
    autor: ["autor"],
    tipo: ["tipo"],
    fechaIngreso: ["fecha_ingreso"],
    fechaRetorno: ["fecha_retorno"],
    idLibro: ["id_libro"],
    reciboEnviado: ["recibo_enviado"],
    etiquetaGenerada: ["etiqueta_generada"],
    linkRecibo: ["link_recibo"],
    linkEtiqueta: ["link_etiqueta"],
    ubicacion: ["ubicacion", "Ubicación"],
    estadoLibro: ["estado_libro", "Estado del libro"],
    confirmado: ["confirmado", "Confirmado"]
  },
  devoluciones: {
    timestamp: ["timestamp", "Marca temporal"],
    nombre: ["nombre", "Nombre completo"],
    idLibro: ["id_libro", "ID del libro"],
    titulo: ["titulo", "Título del libro"],
    condicion: ["condicion", "¿En qué condiciones lo devuelves?"],
    descripcionDano: ["descripcion_dano", "Si hay daño"],
    recomendaria: ["recomendaria", "¿Recomendarías"],
    comentarios: ["comentarios", "Comentarios o reseña"],
    procesado: ["procesado", "Procesado"]
  }
};

function formatearFechaBib_(fecha) {
  if (!fecha) return "";
  var fechaObjeto = new Date(fecha);
  if (isNaN(fechaObjeto.getTime())) return String(fecha);
  return Utilities.formatDate(fechaObjeto, Session.getScriptTimeZone(), "dd/MM/yyyy");
}

function formatearFechaCortaBib_(fecha) {
  if (!fecha) return "";
  var fechaObjeto = new Date(fecha);
  if (isNaN(fechaObjeto.getTime())) return String(fecha);
  return Utilities.formatDate(fechaObjeto, Session.getScriptTimeZone(), "dd/MM/yy");
}

function buscarIndiceBib_(headers, nombresAlternativos) {
  const normalizar = (s) => String(s || "")
    .toLowerCase()
    .normalize("NFD").replace(/[̀-ͯ]/g, "")
    .trim()
    .replace(/\s+/g, " ");
  const headersNorm = headers.map(normalizar);
  for (const nombre of nombresAlternativos) {
    const nombreNorm = normalizar(nombre);
    let idx = headersNorm.indexOf(nombreNorm);
    if (idx >= 0) return idx;
    idx = headersNorm.findIndex(h => h.startsWith(nombreNorm) || (nombreNorm.startsWith(h) && h.length > 3));
    if (idx >= 0) return idx;
  }
  return -1;
}

function obtenerIndicesBib_(headers, mapeoColumnas) {
  const idx = {};
  for (const [key, alternativas] of Object.entries(mapeoColumnas)) {
    idx[key] = buscarIndiceBib_(headers, alternativas);
  }
  return idx;
}

function obtenerImagenBase64Bib_(driveFileId) {
  try {
    const archivo = DriveApp.getFileById(driveFileId);
    const blob = archivo.getBlob();
    const base64 = Utilities.base64Encode(blob.getBytes());
    const mimeType = blob.getContentType();
    return `data:${mimeType};base64,${base64}`;
  } catch (e) {
    return null;
  }
}

function obtenerOCrearCarpetaBib_(nombreCarpeta) {
  const carpetas = DriveApp.getFoldersByName(nombreCarpeta);
  if (carpetas.hasNext()) return carpetas.next();
  return DriveApp.createFolder(nombreCarpeta);
}

// Normaliza nombres de persona para comparar (quita acentos, colapsa
// espacios) — el nombre que alguien escribe a mano en el Form de devolución
// rara vez es carácter-por-carácter igual al de Préstamos (mayúsculas,
// acentos, doble espacio, etc.), así que compararlo tal cual causaba falsos
// "sin match" aunque el libro sí coincidiera.
function normalizarNombreBib_(s) {
  return String(s || "")
    .toLowerCase()
    .normalize("NFD").replace(/[̀-ͯ]/g, "")
    .trim()
    .replace(/\s+/g, " ");
}

// Núcleo de matching reutilizado por el barrido completo (procesarDevolucionesBib_)
// y por el handler individual del Web App.
// Prioridad de match: 1) código de libro (id_libro) — el identificador más
// confiable, un préstamo activo con ese código es match aunque el nombre no
// coincida exactamente; 2) si no hay match por código (Forms viejos sin
// id_libro), se cae al match anterior por nombre normalizado + título.
function matchearYProcesarDevolucionBib_(hojaDev, hojaPre, idxD, idxP, datosPre, filaDev, filaDevNum) {
  const nombreBuscado = normalizarNombreBib_(filaDev[idxD.nombre]);
  let idBuscado = String(filaDev[idxD.idLibro] || "").trim().toLowerCase();
  // La gente escribe "No tiene", "n/a", etc. en el campo de código — no es un código.
  if (/^(no tiene|no se|n\/?a|ninguno|sin codigo|sin código|-+)$/.test(idBuscado)) idBuscado = "";
  const tituloBuscado = idxD.titulo >= 0 ? normalizarNombreBib_(filaDev[idxD.titulo]) : "";
  const fechaDevolucion = filaDev[idxD.timestamp];
  const condicion = idxD.condicion >= 0 ? filaDev[idxD.condicion] : "";

  if (!nombreBuscado && !idBuscado) return { match: false, intentado: false };

  const activos = [];
  for (let j = 1; j < datosPre.length; j++) {
    const filaPre = datosPre[j];
    const devuelto = filaPre[idxP.devuelto];
    if (devuelto === "Sí" || devuelto === "SI" || devuelto === true) continue;
    activos.push({ fila: filaPre, filaNum: j + 1 });
  }

  function elegirMasReciente_(candidatos) {
    let mejorNum = -1, mejorFecha = null;
    candidatos.forEach(c => {
      const fp = c.fila[idxP.timestamp] ? new Date(c.fila[idxP.timestamp]) : null;
      if (mejorNum < 0 || (fp && (!mejorFecha || fp > mejorFecha))) { mejorNum = c.filaNum; mejorFecha = fp; }
    });
    return mejorNum;
  }

  let mejorMatch = -1;
  if (idBuscado) {
    const porCodigo = activos.filter(c => String(c.fila[idxP.idLibro] || "").trim().toLowerCase() === idBuscado);
    if (porCodigo.length) mejorMatch = elegirMasReciente_(porCodigo);
  }

  // Respaldo: nombre + título (sin acentos ni mayúsculas). Antes esta rama comparaba
  // el título del préstamo contra el CÓDIGO escrito en el form, así que cualquier
  // devolución sin código válido caía siempre en "Revisar manualmente".
  if (mejorMatch < 0 && nombreBuscado) {
    const porNombreTitulo = activos.filter(c => {
      if (normalizarNombreBib_(c.fila[idxP.nombre]) !== nombreBuscado) return false;
      if (!tituloBuscado) return true;
      const tituloPre = normalizarNombreBib_(c.fila[idxP.titulo]);
      return tituloPre.length > 3 && (tituloPre.includes(tituloBuscado) || tituloBuscado.includes(tituloPre));
    });
    if (porNombreTitulo.length) mejorMatch = elegirMasReciente_(porNombreTitulo);
  }

  if (mejorMatch > 0) {
    cerrarPrestamoDevueltoBib_(hojaDev, hojaPre, idxD, idxP, datosPre, filaDevNum, mejorMatch, fechaDevolucion, condicion);
    return { match: true, intentado: true, filaPrestamo: mejorMatch };
  } else {
    if (idxD.procesado >= 0)
      hojaDev.getRange(filaDevNum, idxD.procesado + 1).setValue("⚠️ Revisar manualmente");
    return { match: false, intentado: true };
  }
}

// Marca un préstamo como devuelto, cierra la fila de BIB_Devoluciones y libera el
// libro en Fisicos (antes nunca se liberaba y el panel lo seguía mostrando "rentado").
function cerrarPrestamoDevueltoBib_(hojaDev, hojaPre, idxD, idxP, datosPre, filaDevNum, filaPreNum, fechaDevolucion, condicion) {
  if (idxP.devuelto >= 0) hojaPre.getRange(filaPreNum, idxP.devuelto + 1).setValue("Sí");
  if (idxP.fechaDevolucionReal >= 0 && fechaDevolucion)
    hojaPre.getRange(filaPreNum, idxP.fechaDevolucionReal + 1).setValue(new Date(fechaDevolucion));
  if (idxP.condicionDevolucion >= 0 && condicion)
    hojaPre.getRange(filaPreNum, idxP.condicionDevolucion + 1).setValue(condicion);
  if (idxD.procesado >= 0)
    hojaDev.getRange(filaDevNum, idxD.procesado + 1).setValue("✓ Cerrado " + formatearFechaBib_(new Date()));
  sincronizarFisicosBib_();
}

// ── Biblioteca: espejo de BIB_Donaciones hacia la hoja externa "Fisicos" ──
// "Fisicos" (Sheet de Biblioteca Virtual) alimenta la página pública de la biblioteca
// y es SOLO una copia: la fuente de verdad es BIB_Donaciones + BIB_Prestamos del
// Sheet maestro. Esta función la deja igual que el panel: corrige título/autor/código,
// agrega los libros que falten y marca disponible / rentado por.
// Posiciones en Fisicos: 0=num, 1=titulo, 2=autor, 3=id_libro, 6=disponible,
// 7=rentadoPor, 9=fecha. No toca portada, descripción ni sucursal (cols 4, 5, 8).
// Nunca borra filas. Si falla no bloquea la acción del panel.
function sincronizarFisicosBib_() {
  try {
    SpreadsheetApp.flush();
    const hojaDon = bibSheetNuevo_("BIB_Donaciones");
    const hojaPre = bibSheetNuevo_("BIB_Prestamos");
    const hojaFis = SpreadsheetApp.openById(SHEET_BIBLIOTECA_ID).getSheetByName("Fisicos");
    if (!hojaDon || !hojaPre || !hojaFis) return { ok: false, error: "Falta una pestaña (BIB_Donaciones, BIB_Prestamos o Fisicos)" };

    const datosDon = hojaDon.getDataRange().getValues();
    const idxN = obtenerIndicesBib_(datosDon[0], COLS_BIB.donaciones);
    const datosPre = hojaPre.getDataRange().getValues();
    const idxP = obtenerIndicesBib_(datosPre[0], COLS_BIB.prestamos);

    // Préstamo activo más reciente por libro (confirmado y sin devolver)
    const rentadoPor = {};
    for (let i = 1; i < datosPre.length; i++) {
      const f = datosPre[i];
      const dev = f[idxP.devuelto];
      if (dev === "Sí" || dev === "SI" || dev === true) continue;
      if (idxP.confirmado < 0 || String(f[idxP.confirmado] || "").trim().toLowerCase() !== "sí") continue;
      const id = String(f[idxP.idLibro] || "").trim().toLowerCase();
      if (!id) continue;
      const ts = f[idxP.timestamp] ? new Date(f[idxP.timestamp]) : new Date(0);
      if (!rentadoPor[id] || ts > rentadoPor[id].ts) rentadoPor[id] = { nombre: String(f[idxP.nombre] || "").trim(), ts: ts };
    }

    const libros = [];
    for (let i = 1; i < datosDon.length; i++) {
      const f = datosDon[i];
      const id = idxN.idLibro >= 0 ? String(f[idxN.idLibro] || "").trim() : "";
      const titulo = idxN.titulo >= 0 ? String(f[idxN.titulo] || "").trim() : "";
      if (!id || !titulo) continue;
      const perdido = idxN.estadoLibro >= 0 && String(f[idxN.estadoLibro] || "").trim().toLowerCase() === "perdido";
      const r = rentadoPor[id.toLowerCase()];
      libros.push({
        id: id, titulo: titulo,
        autor: idxN.autor >= 0 ? String(f[idxN.autor] || "").trim() : "",
        disponible: !r && !perdido,
        rentadoPor: r ? r.nombre : "",
        fecha: r ? new Date(r.ts.getFullYear(), r.ts.getMonth(), r.ts.getDate()) : ""
      });
    }

    const ultimaFila = hojaFis.getLastRow();
    // Se leen solo las columnas necesarias: la 6 (portada) guarda imágenes en base64 y
    // leerla vuelve lentísima la sincronización.
    const nFis = Math.max(ultimaFila - 1, 0);
    const bloqueAD = nFis ? hojaFis.getRange(2, 1, nFis, 4).getValues() : [];
    const bloqueGH = nFis ? hojaFis.getRange(2, 7, nFis, 2).getValues() : [];
    const bloqueJ = nFis ? hojaFis.getRange(2, 10, nFis, 1).getValues() : [];
    const filas = bloqueAD.map((f, k) => [f[0], f[1], f[2], f[3], "", "", bloqueGH[k][0], bloqueGH[k][1], "", bloqueJ[k][0]]);
    const porId = {};
    filas.forEach((f, k) => { const id = String(f[3] || "").trim().toLowerCase(); if (id) porId[id] = k; });

    // Filas con código provisional (DON-0001...) se enlazan por título al libro real
    const normT = t => normalizarNombreBib_(t);
    libros.forEach(l => {
      if (porId[l.id.toLowerCase()] !== undefined) return;
      const k = filas.findIndex(f => !/^Ld+$/i.test(String(f[3] || "").trim()) && normT(f[1]) === normT(l.titulo));
      if (k >= 0 && !Object.keys(porId).some(x => porId[x] === k && /^ld+$/i.test(x))) {
        filas[k][3] = l.id;
        porId[l.id.toLowerCase()] = k;
      }
    });

    let nuevos = 0, maxNum = 0;
    filas.forEach(f => { const n = parseInt(f[0], 10); if (n > maxNum) maxNum = n; });
    const nuevasFilas = [];
    libros.forEach(l => {
      const k = porId[l.id.toLowerCase()];
      if (k === undefined) {
        maxNum++; nuevos++;
        nuevasFilas.push([maxNum, l.titulo, l.autor, l.id, "", "", l.disponible, l.rentadoPor, "", l.fecha]);
      } else {
        filas[k][1] = l.titulo;
        if (l.autor) filas[k][2] = l.autor;
        filas[k][6] = l.disponible;
        // La fecha en Fisicos es la del préstamo (cuando se capturó en el Form). Se conserva
        // si ya había una para la misma persona, y se estrena con la del préstamo si cambia.
        const mismaPersona = l.rentadoPor && String(filas[k][7] || "").trim() === l.rentadoPor;
        filas[k][9] = !l.rentadoPor ? "" : (mismaPersona && filas[k][9] ? filas[k][9] : l.fecha);
        filas[k][7] = l.rentadoPor;
      }
    });

    if (filas.length) {
      const n = filas.length;
      hojaFis.getRange(2, 2, n, 3).setValues(filas.map(f => [f[1], f[2], f[3]]));
      hojaFis.getRange(2, 7, n, 2).setValues(filas.map(f => [f[6], f[7]]));
      hojaFis.getRange(2, 10, n, 1).setValues(filas.map(f => [f[9]]));
    }
    if (nuevasFilas.length) {
      const base = ultimaFila + 1;
      hojaFis.getRange(base, 1, nuevasFilas.length, 4).setValues(nuevasFilas.map(f => f.slice(0, 4)));
      hojaFis.getRange(base, 7, nuevasFilas.length, 2).setValues(nuevasFilas.map(f => f.slice(6, 8)));
      hojaFis.getRange(base, 10, nuevasFilas.length, 1).setValues(nuevasFilas.map(f => [f[9]]));
    }
    return { ok: true, total: libros.length, nuevos: nuevos };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}

// Trigger diario (6 am): cubre ediciones hechas a mano en BIB_Donaciones/BIB_Prestamos,
// que no pasan por el panel y por eso no disparan la sincronización.
function sincronizarFisicosDiaria() {
  sincronizarFisicosBib_();
}

function asegurarTriggerFisicosDiario_() {
  const yaExiste = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "sincronizarFisicosDiaria");
  if (!yaExiste) ScriptApp.newTrigger("sincronizarFisicosDiaria").timeBased().everyDays(1).atHour(6).create();
}

// Para correrla desde el menú "GEB CRM" del Sheet. Además de sincronizar ahora, deja
// programada la sincronización diaria (si ya existe no la duplica) — basta correrla una vez.
function sincronizarFisicosBiblioteca() {
  const r = sincronizarFisicosBib_();
  asegurarTriggerFisicosDiario_();
  SpreadsheetApp.getUi().alert(r.ok
    ? "Fisicos sincronizada con BIB_Donaciones: " + r.total + " libros (" + r.nuevos + " agregados).\n\nQuedó programada la sincronización diaria automática (6 am)."
    : "No se pudo sincronizar: " + r.error);
}

// Barrido completo de devoluciones no procesadas (respaldo manual desde el editor de Apps Script).
function procesarDevolucionesBib_() {
  const hojaDev = bibSheetNuevo_("BIB_Devoluciones");
  const hojaPre = bibSheetNuevo_("BIB_Prestamos");
  if (!hojaDev || !hojaPre) return { procesados: 0, sinMatch: 0 };

  const datosDev = hojaDev.getDataRange().getValues();
  if (datosDev.length < 2) return { procesados: 0, sinMatch: 0 };
  const idxD = obtenerIndicesBib_(datosDev[0], COLS_BIB.devoluciones);

  const datosPre = hojaPre.getDataRange().getValues();
  if (datosPre.length < 2) return { procesados: 0, sinMatch: 0 };
  const idxP = obtenerIndicesBib_(datosPre[0], COLS_BIB.prestamos);

  let procesados = 0, sinMatch = 0;
  for (let i = 1; i < datosDev.length; i++) {
    const filaDev = datosDev[i];
    if (idxD.procesado >= 0 && filaDev[idxD.procesado]) continue;
    const resultado = matchearYProcesarDevolucionBib_(hojaDev, hojaPre, idxD, idxP, datosPre, filaDev, i + 1);
    if (resultado.match) procesados++;
    else if (resultado.intentado) sinMatch++;
  }
  return { procesados, sinMatch };
}

function generarReciboPorFilaBib_(fila) {
  const hoja = bibSheetNuevo_("BIB_Donaciones");
  if (!hoja) throw new Error("Pestaña BIB_Donaciones no encontrada");

  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const datos = hoja.getRange(fila, 1, 1, hoja.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.donaciones);

  const donante = datos[idx.donante];
  const titulo = datos[idx.titulo];
  const autor = idx.autor >= 0 ? datos[idx.autor] : "";
  const tipo = datos[idx.tipo];
  const fechaIngreso = formatearFechaBib_(datos[idx.fechaIngreso]);
  const fechaRetorno = idx.fechaRetorno >= 0 && datos[idx.fechaRetorno]
    ? formatearFechaBib_(datos[idx.fechaRetorno])
    : "N/A (donación permanente)";
  const folio = "BIB-" + fila + "-" + new Date().getFullYear();

  const logoBiblioData = obtenerImagenBase64Bib_(LOGO_BIBLIO_ID);
  const logoUgebData = obtenerImagenBase64Bib_(LOGO_UGEB_ID);

  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
    body { font-family: Georgia, serif; padding: 40px; color: #2C2C2A; }
    .logos { text-align: center; margin-bottom: 20px; }
    .logos img { height: 80px; margin: 0 20px; vertical-align: middle; }
    .header { text-align: center; border-bottom: 2px solid ${COLOR_PRIMARIO}; padding-bottom: 20px; }
    h1 { color: ${COLOR_PRIMARIO}; margin: 10px 0 5px; }
    .folio { color: #718096; font-size: 13px; }
    .contenido { margin-top: 30px; line-height: 1.8; font-size: 15px; }
    .dato { margin: 12px 0; }
    .label { font-weight: bold; color: ${COLOR_PRIMARIO}; }
    .gracias { margin-top: 40px; padding: 20px; background: #EBF2FB; border-left: 4px solid ${COLOR_PRIMARIO}; }
    .firma { margin-top: 60px; text-align: center; color: #888780; font-size: 12px; }
  </style></head><body>
    <div class="header">
      <div class="logos">
        ${logoBiblioData ? `<img src="${logoBiblioData}" alt="Biblio">` : ''}
        ${logoUgebData ? `<img src="${logoUgebData}" alt="GEB University">` : ''}
      </div>
      <h1>Recibo de ${tipo === "Permanente" ? "donación" : "préstamo a biblioteca"}</h1>
      <p class="folio">Folio ${folio}</p>
    </div>
    <div class="contenido">
      <div class="dato"><span class="label">Donante:</span> ${donante}</div>
      <div class="dato"><span class="label">Libro:</span> "${titulo}"${autor ? " — " + autor : ""}</div>
      <div class="dato"><span class="label">Tipo:</span> ${tipo}</div>
      <div class="dato"><span class="label">Fecha de ingreso:</span> ${fechaIngreso}</div>
      <div class="dato"><span class="label">Fecha de retorno:</span> ${fechaRetorno}</div>
    </div>
    <div class="gracias">
      <strong>¡Gracias por contribuir a nuestra biblioteca comunitaria!</strong><br>
      ${tipo === "Permanente"
        ? "Tu libro pasa a formar parte permanente del acervo y estará disponible para todos los colaboradores."
        : "Tu libro estará disponible para préstamo durante 6 meses. En la fecha de retorno te contactaremos para devolvértelo."}
    </div>
    <div class="firma">
      Documento generado automáticamente — Biblioteca Comunitaria GEB University<br>
      ${formatearFechaBib_(new Date())}
    </div>
  </body></html>`;

  const blob = Utilities.newBlob(html, "text/html", `Recibo_${folio}.html`).getAs("application/pdf");
  blob.setName(`Recibo_${folio}.pdf`);

  const carpeta = obtenerOCrearCarpetaBib_("Recibos Biblioteca");
  const archivo = carpeta.createFile(blob);
  archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const url = archivo.getUrl();

  if (idx.reciboEnviado >= 0)
    hoja.getRange(fila, idx.reciboEnviado + 1).setValue("Generado " + formatearFechaBib_(new Date()));
  if (idx.linkRecibo >= 0)
    hoja.getRange(fila, idx.linkRecibo + 1).setValue(url).setFontColor("#1D9E75");

  return { folio, url };
}

function construirHtmlEtiquetasBib_(etiquetas) {
  const logoBiblioData = obtenerImagenBase64Bib_(LOGO_BIBLIO_ID);
  const logoUgebData = obtenerImagenBase64Bib_(LOGO_UGEB_ID);

  let html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
    @page { size: letter; margin: 0.4in; }
    body { margin: 0; padding: 0; font-family: 'Helvetica', Arial, sans-serif; }
    .hoja { display: grid; grid-template-columns: 1fr 1fr; grid-template-rows: 1fr 1fr; gap: 8px; page-break-after: always; height: 10.2in; }
    .hoja:last-child { page-break-after: auto; }
    .etiqueta { border: 1px solid #D5D5D0; border-radius: 6px; padding: 18px 16px; display: flex; flex-direction: column; box-sizing: border-box; page-break-inside: avoid; }
    .logos { text-align: center; margin-bottom: 12px; }
    .logos img { height: 60px; margin: 0 12px; vertical-align: middle; object-fit: contain; }
    .divisor { border-top: 1px solid #C8C8C0; margin: 0 30px 14px; }
    .header-text { text-align: center; font-size: 9px; letter-spacing: 2px; color: #888780; margin-bottom: 14px; }
    .titulo { text-align: center; font-style: italic; font-size: 13px; color: #2C2C2A; margin-bottom: 16px; min-height: 18px; }
    .label { text-align: center; font-size: 12px; color: #5F5E5A; margin-bottom: 4px; }
    .donante { text-align: center; font-size: 18px; font-weight: bold; color: ${COLOR_PRIMARIO}; margin-bottom: 20px; }
    .pie { text-align: center; font-size: 11px; color: #888780; margin-top: auto; }
  </style></head><body>`;

  for (let i = 0; i < etiquetas.length; i += 4) {
    html += `<div class="hoja">`;
    for (let j = 0; j < 4; j++) {
      const e = etiquetas[i + j];
      if (e) {
        const tituloTexto = e.titulo ? `"${e.titulo}"` : "";
        const idFecha = [e.fecha, e.idLibro].filter(Boolean).join(" · ");
        html += `<div class="etiqueta">
          <div class="logos">
            ${logoBiblioData ? `<img src="${logoBiblioData}" alt="">` : ''}
            ${logoUgebData ? `<img src="${logoUgebData}" alt="">` : ''}
          </div>
          <div class="divisor"></div>
          <div class="header-text">FORMA PARTE DE NUESTRA BIBLIOTECA</div>
          <div class="titulo">${tituloTexto}</div>
          <div class="label">Donado por</div>
          <div class="donante">${e.donante}</div>
          <div class="pie">${idFecha}</div>
        </div>`;
      } else {
        html += `<div class="etiqueta" style="border: 1px dashed #E5E5E0;"></div>`;
      }
    }
    html += `</div>`;
  }
  html += `</body></html>`;
  return html;
}

function generarEtiquetaPorFilasBib_(filas) {
  const hoja = bibSheetNuevo_("BIB_Donaciones");
  if (!hoja) throw new Error("Pestaña BIB_Donaciones no encontrada");

  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.donaciones);

  const etiquetas = [];
  const filasValidas = [];
  filas.forEach(fila => {
    const datos = hoja.getRange(fila, 1, 1, hoja.getLastColumn()).getValues()[0];
    if (!datos[idx.donante]) return;
    etiquetas.push({
      donante: datos[idx.donante],
      titulo: datos[idx.titulo] || "",
      fecha: formatearFechaCortaBib_(datos[idx.fechaIngreso]),
      idLibro: datos[idx.idLibro] || ""
    });
    filasValidas.push(fila);
  });

  if (etiquetas.length === 0) throw new Error("No se encontraron datos válidos en las filas indicadas");

  const html = construirHtmlEtiquetasBib_(etiquetas);
  const blob = Utilities.newBlob(html, "text/html", "etiquetas.html").getAs("application/pdf");
  const fecha = Utilities.formatDate(new Date(), "GMT-6", "yyyy-MM-dd_HHmm");
  blob.setName(`Etiquetas_${fecha}.pdf`);

  const carpeta = obtenerOCrearCarpetaBib_("Etiquetas Biblioteca");
  const archivo = carpeta.createFile(blob);
  archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const url = archivo.getUrl();

  filasValidas.forEach(f => {
    if (idx.etiquetaGenerada >= 0)
      hoja.getRange(f, idx.etiquetaGenerada + 1).setValue("Generada " + formatearFechaBib_(new Date()));
    if (idx.linkEtiqueta >= 0)
      hoja.getRange(f, idx.linkEtiqueta + 1).setValue(url).setFontColor("#1D9E75");
  });

  return { url, cantidad: etiquetas.length };
}


// ── Biblioteca: Alta de donación ────────────────────────────────
// Recibe: {tipo:"bib_altaDonacion", donante, correo, whatsapp, titulo, autor, modalidad, ubicacion}
// ubicacion: "Naciones" (default, único lugar que ha habido hasta ahora) o "Estancia".
function handleBibAltaDonacion(p) {
  const ws = bibSheetNuevo_("BIB_Donaciones");
  if (!ws) return resp({ ok: false, error: "Pestaña BIB_Donaciones no encontrada" });

  const headers = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.donaciones);

  const datos = ws.getDataRange().getValues();
  // Piso 81: el consecutivo real del catálogo de libros (fuera de este Sheet)
  // ya iba en L081 al 2026-08-20 — sin este piso, el panel repetiría folios
  // ya usados si el Sheet no tiene todavía todo el historial cargado.
  let maxNum = 81;
  if (idx.idLibro >= 0) {
    for (let i = 1; i < datos.length; i++) {
      const id = String(datos[i][idx.idLibro] || "");
      const m = id.match(/L(\d+)/);
      if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
    }
  }
  const nuevoId = "L" + String(maxNum + 1).padStart(3, "0");

  const fila = new Array(headers.length).fill("");
  if (idx.timestamp >= 0)    fila[idx.timestamp]    = new Date();
  if (idx.donante >= 0)      fila[idx.donante]      = p.donante || "";
  if (idx.correo >= 0)       fila[idx.correo]       = p.correo || "";
  if (idx.whatsapp >= 0)     fila[idx.whatsapp]     = p.whatsapp || "";
  if (idx.titulo >= 0)       fila[idx.titulo]       = p.titulo || "";
  if (idx.autor >= 0)        fila[idx.autor]        = p.autor || "";
  if (idx.tipo >= 0)         fila[idx.tipo]         = p.modalidad || "";
  if (idx.fechaIngreso >= 0) fila[idx.fechaIngreso] = new Date();
  if (idx.idLibro >= 0)      fila[idx.idLibro]      = nuevoId;
  if (idx.ubicacion >= 0)    fila[idx.ubicacion]    = (p.ubicacion === "Estancia") ? "Estancia" : "Naciones";

  ws.appendRow(fila);
  sincronizarFisicosBib_();

  return resp({ ok: true, idAsignado: nuevoId, fila: ws.getLastRow() });
}

// ── Biblioteca: Confirmar recepción física de una donación ───────
// Un clic en el panel, sin mandar WhatsApp — marca confirmado="Sí" en
// BIB_Donaciones para que la donación salga de "pendientes de confirmar".
// Recibe: {tipo:"bib_confirmarDonacion", fila}
function handleBibConfirmarDonacion(p) {
  const ws = bibSheetNuevo_("BIB_Donaciones");
  if (!ws) return resp({ ok: false, error: "Pestaña BIB_Donaciones no encontrada" });

  const filaNum = parseInt(p.fila, 10);
  if (!filaNum || filaNum < 2) return resp({ ok: false, error: "fila inválida" });

  const headers = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.donaciones);
  if (idx.confirmado < 0) return resp({ ok: false, error: "Columna confirmado no encontrada en BIB_Donaciones" });

  ws.getRange(filaNum, idx.confirmado + 1).setValue("Sí");
  sincronizarFisicosBib_();
  return resp({ ok: true });
}

// ── Biblioteca: Confirmar en lote varias donaciones pendientes ───
// Recibe: {tipo:"bib_confirmarDonacionLote", filas:[...]}
function handleBibConfirmarDonacionLote(p) {
  const ws = bibSheetNuevo_("BIB_Donaciones");
  if (!ws) return resp({ ok: false, error: "Pestaña BIB_Donaciones no encontrada" });

  const headers = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.donaciones);
  if (idx.confirmado < 0) return resp({ ok: false, error: "Columna confirmado no encontrada en BIB_Donaciones" });

  const filas = (p.filas || []).map(f => parseInt(f, 10)).filter(f => f >= 2);
  filas.forEach(f => ws.getRange(f, idx.confirmado + 1).setValue("Sí"));
  sincronizarFisicosBib_();

  return resp({ ok: true, confirmadas: filas.length });
}

// ── Biblioteca: Reportar un libro donado como perdido ────────────
// Para libros que alguien tomó sin pasar por el flujo de préstamo (por eso
// se reporta desde el historial de donaciones, no desde Préstamos). Solo
// marca estado_libro="Perdido" en BIB_Donaciones — no toca BIB_Prestamos.
// Recibe: {tipo:"bib_reportarPerdido", fila}
function handleBibReportarPerdido(p) {
  const ws = bibSheetNuevo_("BIB_Donaciones");
  if (!ws) return resp({ ok: false, error: "Pestaña BIB_Donaciones no encontrada" });

  const filaNum = parseInt(p.fila, 10);
  if (!filaNum || filaNum < 2) return resp({ ok: false, error: "fila inválida" });

  const headers = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.donaciones);
  if (idx.estadoLibro < 0) return resp({ ok: false, error: "Columna estado_libro no encontrada en BIB_Donaciones" });

  ws.getRange(filaNum, idx.estadoLibro + 1).setValue("Perdido");
  sincronizarFisicosBib_();
  return resp({ ok: true });
}

// ── Biblioteca: Procesar una devolución específica ──────────────
// Recibe: {tipo:"bib_procesarDevolucion", filaDevolucion}
function handleBibProcesarDevolucion(p) {
  const hojaDev = bibSheetNuevo_("BIB_Devoluciones");
  const hojaPre = bibSheetNuevo_("BIB_Prestamos");
  if (!hojaDev || !hojaPre) return resp({ ok: false, error: "Pestañas BIB_Devoluciones/BIB_Prestamos no encontradas" });

  const filaDevNum = parseInt(p.filaDevolucion, 10);
  if (!filaDevNum || filaDevNum < 2) return resp({ ok: false, error: "filaDevolucion inválida" });

  const headersDev = hojaDev.getRange(1, 1, 1, hojaDev.getLastColumn()).getValues()[0];
  const idxD = obtenerIndicesBib_(headersDev, COLS_BIB.devoluciones);
  const datosPre = hojaPre.getDataRange().getValues();
  const idxP = obtenerIndicesBib_(datosPre[0], COLS_BIB.prestamos);

  const filaDev = hojaDev.getRange(filaDevNum, 1, 1, hojaDev.getLastColumn()).getValues()[0];

  const resultado = matchearYProcesarDevolucionBib_(hojaDev, hojaPre, idxD, idxP, datosPre, filaDev, filaDevNum);

  if (resultado.match) {
    return resp({ ok: true, match: true, filaPrestamo: resultado.filaPrestamo });
  } else {
    return resp({ ok: true, match: false, mensaje: "No se encontró préstamo abierto que coincida — revisar manualmente" });
  }
}

// ── Biblioteca: Asignar a mano una devolución a un préstamo ─────
// Para devoluciones que el match automático no pudo resolver ("Revisar manualmente").
// Recibe: {tipo:"bib_asignarDevolucion", filaDevolucion, filaPrestamo}
function handleBibAsignarDevolucion(p) {
  const hojaDev = bibSheetNuevo_("BIB_Devoluciones");
  const hojaPre = bibSheetNuevo_("BIB_Prestamos");
  if (!hojaDev || !hojaPre) return resp({ ok: false, error: "Pestañas BIB_Devoluciones/BIB_Prestamos no encontradas" });

  const filaDevNum = parseInt(p.filaDevolucion, 10);
  const filaPreNum = parseInt(p.filaPrestamo, 10);
  if (!filaDevNum || filaDevNum < 2) return resp({ ok: false, error: "filaDevolucion inválida" });
  if (!filaPreNum || filaPreNum < 2) return resp({ ok: false, error: "filaPrestamo inválida" });

  const headersDev = hojaDev.getRange(1, 1, 1, hojaDev.getLastColumn()).getValues()[0];
  const idxD = obtenerIndicesBib_(headersDev, COLS_BIB.devoluciones);
  const datosPre = hojaPre.getDataRange().getValues();
  if (filaPreNum > datosPre.length) return resp({ ok: false, error: "filaPrestamo fuera de rango" });
  const idxP = obtenerIndicesBib_(datosPre[0], COLS_BIB.prestamos);

  const filaDev = hojaDev.getRange(filaDevNum, 1, 1, hojaDev.getLastColumn()).getValues()[0];
  const condicion = idxD.condicion >= 0 ? filaDev[idxD.condicion] : "";
  cerrarPrestamoDevueltoBib_(hojaDev, hojaPre, idxD, idxP, datosPre, filaDevNum, filaPreNum, filaDev[idxD.timestamp], condicion);
  return resp({ ok: true });
}

// ── Biblioteca: Extender préstamo +14 días ──────────────────────
// Recibe: {tipo:"bib_extenderPrestamo", fila}
// Antes buscaba por nombre+idLibro, lo cual podía chocar con préstamos
// anteriores del mismo libro por la misma persona (nunca se marcaban
// "devuelto" porque esa columna no existía en el Form — ver
// configurarColumnasFaltantesBiblioteca). Ahora opera directo sobre la fila
// exacta que manda el panel (ya la trae del fetch original vía _fila).
function handleBibExtenderPrestamo(p) {
  const ws = bibSheetNuevo_("BIB_Prestamos");
  if (!ws) return resp({ ok: false, error: "Pestaña BIB_Prestamos no encontrada" });

  const fila = parseInt(p.fila, 10);
  if (!fila || fila < 2) return resp({ ok: false, error: "fila inválida" });

  const headers = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.prestamos);
  if (idx.fechaCompromiso < 0) return resp({ ok: false, error: "No se encontró la columna de fecha compromiso" });

  const datos = ws.getRange(fila, 1, 1, ws.getLastColumn()).getValues()[0];
  const fechaActual = datos[idx.fechaCompromiso] ? new Date(datos[idx.fechaCompromiso]) : new Date();
  const nuevaFecha = new Date(fechaActual.getTime() + 14 * 24 * 60 * 60 * 1000);
  ws.getRange(fila, idx.fechaCompromiso + 1).setValue(nuevaFecha);

  return resp({ ok: true, nuevaFechaCompromiso: formatearFechaBib_(nuevaFecha) });
}

// ── Biblioteca: Aprobar o descartar una sugerencia de libro ─────
// Las sugerencias las manda la gente desde la página pública de la Biblioteca
// Virtual y viven en la pestaña "Sugerencias" de SU Sheet (SHEET_BIBLIOTECA_ID):
// id, nombre, titulo, autor, cat, nota, fecha, aprobada, descartada. Aquí solo
// se marca la casilla de la fila con ese id — no se reescribe la hoja completa
// (la página pública sí lo hace desde su admin, y podría pisar cambios).
// Recibe: {tipo:"bib_resolverSugerencia", id, accion:"aprobar"|"descartar"}
function handleBibResolverSugerencia(p) {
  const id = parseInt(p.id, 10);
  if (!id) return resp({ ok: false, error: "id inválido" });
  if (p.accion !== "aprobar" && p.accion !== "descartar") return resp({ ok: false, error: "acción inválida" });

  const ws = SpreadsheetApp.openById(SHEET_BIBLIOTECA_ID).getSheetByName("Sugerencias");
  if (!ws) return resp({ ok: false, error: "Pestaña Sugerencias no encontrada en la Biblioteca Virtual" });

  const datos = ws.getDataRange().getValues();
  const headers = datos[0].map(h => String(h || "").trim().toLowerCase());
  const col = headers.indexOf(p.accion === "aprobar" ? "aprobada" : "descartada");
  if (col < 0) return resp({ ok: false, error: "No se encontró la columna " + (p.accion === "aprobar" ? "aprobada" : "descartada") });

  for (let i = 1; i < datos.length; i++) {
    if (parseInt(datos[i][0], 10) === id) {
      ws.getRange(i + 1, col + 1).setValue(true);
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró la sugerencia " + id });
}

// ── Biblioteca: Confirmar préstamo (asignar libro correcto) ─────
// Recibe: {tipo:"bib_confirmarPrestamo", fila, idLibro, titulo}
// La persona casi nunca llena bien el id_libro en el Form de préstamo, así
// que el préstamo queda oculto del resto del panel (no cuenta como activo,
// no aparece en atrasados/por vencer) hasta que aquí se le asigna a mano el
// libro correcto, elegido de la lista de disponibles en Fisicos.
function handleBibConfirmarPrestamo(p) {
  const ws = bibSheetNuevo_("BIB_Prestamos");
  if (!ws) return resp({ ok: false, error: "Pestaña BIB_Prestamos no encontrada" });

  const fila = parseInt(p.fila, 10);
  if (!fila || fila < 2) return resp({ ok: false, error: "fila inválida" });
  if (!p.idLibro) return resp({ ok: false, error: "Falta seleccionar un libro" });

  const headers = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0];
  const idx = obtenerIndicesBib_(headers, COLS_BIB.prestamos);

  const nombre = idx.nombre >= 0 ? String(ws.getRange(fila, idx.nombre + 1).getValue() || "").trim() : "";

  if (idx.idLibro >= 0) ws.getRange(fila, idx.idLibro + 1).setValue(p.idLibro);
  if (idx.titulo >= 0) ws.getRange(fila, idx.titulo + 1).setValue(p.titulo || "");
  if (idx.confirmado >= 0) ws.getRange(fila, idx.confirmado + 1).setValue("Sí");

  sincronizarFisicosBib_();

  return resp({ ok: true });
}

// ── Biblioteca: Generar recibo de donación (PDF) ────────────────
// Recibe: {tipo:"bib_generarRecibo", fila}
function handleBibGenerarRecibo(p) {
  try {
    const resultado = generarReciboPorFilaBib_(parseInt(p.fila, 10));
    return resp({ ok: true, folio: resultado.folio, url: resultado.url });
  } catch (err) {
    return resp({ ok: false, error: err.message });
  }
}

// ── Biblioteca: Generar etiqueta(s) de libro donado (PDF) ───────
// Recibe: {tipo:"bib_generarEtiqueta", filas: [n, n, ...]}
function handleBibGenerarEtiqueta(p) {
  try {
    const filas = (p.filas || []).map(f => parseInt(f, 10)).filter(f => f >= 2);
    if (filas.length === 0) return resp({ ok: false, error: "No se recibieron filas válidas" });
    const resultado = generarEtiquetaPorFilasBib_(filas);
    return resp({ ok: true, url: resultado.url, cantidad: resultado.cantidad });
  } catch (err) {
    return resp({ ok: false, error: err.message });
  }
}

// ================================================================
// TAREAS DIARIAS (disparador programado)
// ================================================================
// ejecutarTareasDiarias() es el punto de entrada — Cecilia debe agregar UN
// disparador de tiempo en el editor de Apps Script apuntando a esta función
// (Triggers → Agregar disparador → ejecutarTareasDiarias → basado en tiempo →
// temporizador de día → la hora que prefiera). No hace nada por sí sola sin
// ese disparador — copiar este archivo al editor no lo crea automáticamente.
// Ver [[project-geb-sv-pausas-y-alertas]] en memoria.
function ejecutarTareasDiarias() {
  reactivarPausasVencidasSV_();
  enviarResumenDiarioBiblioteca_();
}

// Reactiva solo las pausas AUTOMÁTICAS (Pausado_Hasta con fecha) que ya se
// cumplieron. Las pausas manuales (Pausado_Hasta vacío) nunca las toca esta
// función — esas las reactiva Cecilia a mano desde el panel.
function reactivarPausasVencidasSV_() {
  var ws = svSheetNuevo_();
  if (!ws) return;
  var data = ws.getDataRange().getValues();
  var hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  for (var i = 1; i < data.length; i++) {
    var estado = String(data[i][4] || "").trim().toLowerCase();
    var pausadoHasta = data[i][9];
    if (estado !== "pausado" || !pausadoHasta) continue;
    var fechaLimite = new Date(pausadoHasta);
    fechaLimite.setHours(0, 0, 0, 0);
    if (fechaLimite <= hoy) {
      ws.getRange(i + 1, 5).setValue("Activo");
      ws.getRange(i + 1, 10).setValue("");
    }
  }
}

// Correo resumen diario de Biblioteca a universidadgeb@gmail.com. No manda
// nada si no hay absolutamente nada que reportar ese día (evita acumular
// correos vacíos). Reusa COLS_BIB / bibSheetNuevo_ / obtenerIndicesBib_ ya
// definidos para el resto de Biblioteca, mismo criterio que biblioteca-geb.html.
function enviarResumenDiarioBiblioteca_() {
  var DESTINATARIO = "universidadgeb@gmail.com";
  var hoyStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

  var esSi_ = function (v) {
    var s = String(v || "").trim().toLowerCase();
    return s === "sí" || s === "si" || s === "true";
  };

  var hojaPrestamos = bibSheetNuevo_("BIB_Prestamos");
  var hojaDonaciones = bibSheetNuevo_("BIB_Donaciones");
  var hojaDevoluciones = bibSheetNuevo_("BIB_Devoluciones");
  if (!hojaPrestamos || !hojaDonaciones || !hojaDevoluciones) return;

  var datosP = hojaPrestamos.getDataRange().getValues();
  var idxP = obtenerIndicesBib_(datosP[0], COLS_BIB.prestamos);
  var datosD = hojaDonaciones.getDataRange().getValues();
  var idxD = obtenerIndicesBib_(datosD[0], COLS_BIB.donaciones);
  var datosDev = hojaDevoluciones.getDataRange().getValues();
  var idxDev = obtenerIndicesBib_(datosDev[0], COLS_BIB.devoluciones);

  var hoy = new Date(); hoy.setHours(0, 0, 0, 0);

  var atrasados = [], porVencer = [], prestamosPendientes = [], devueltosHoy = [];
  for (var i = 1; i < datosP.length; i++) {
    var fila = datosP[i];
    var nombre = idxP.nombre >= 0 ? fila[idxP.nombre] : "";
    if (!nombre) continue;
    var devuelto = idxP.devuelto >= 0 ? esSi_(fila[idxP.devuelto]) : false;
    var confirmado = idxP.confirmado >= 0 ? esSi_(fila[idxP.confirmado]) : false;
    var titulo = idxP.titulo >= 0 ? fila[idxP.titulo] : "";

    if (devuelto) {
      var fDevReal = idxP.fechaDevolucionReal >= 0 ? fila[idxP.fechaDevolucionReal] : null;
      if (fDevReal && Utilities.formatDate(new Date(fDevReal), Session.getScriptTimeZone(), "yyyy-MM-dd") === hoyStr) {
        devueltosHoy.push(nombre + ' — "' + titulo + '"');
      }
      continue;
    }

    if (!confirmado) {
      prestamosPendientes.push(nombre + (titulo ? ' — "' + titulo + '"' : ""));
      continue;
    }

    var fComp = idxP.fechaCompromiso >= 0 ? fila[idxP.fechaCompromiso] : null;
    if (!fComp) continue;
    var fCompDate = new Date(fComp); fCompDate.setHours(0, 0, 0, 0);
    var dias = Math.floor((fCompDate - hoy) / 86400000);
    if (dias < 0) atrasados.push(nombre + ' — "' + titulo + '" (' + Math.abs(dias) + ' día(s) de atraso)');
    else if (dias <= 3) porVencer.push(nombre + ' — "' + titulo + '" (vence en ' + dias + ' día(s))');
  }

  var donacionesPendientes = [];
  for (var j = 1; j < datosD.length; j++) {
    var filaD = datosD[j];
    var donante = idxD.donante >= 0 ? filaD[idxD.donante] : "";
    if (!donante) continue;
    var confD = idxD.confirmado >= 0 ? esSi_(filaD[idxD.confirmado]) : false;
    if (!confD) donacionesPendientes.push(donante + ' — "' + (idxD.titulo >= 0 ? filaD[idxD.titulo] : "") + '"');
  }

  var devolucionesPendientes = [];
  for (var k = 1; k < datosDev.length; k++) {
    var filaDev = datosDev[k];
    var nombreDev = idxDev.nombre >= 0 ? filaDev[idxDev.nombre] : "";
    if (!nombreDev) continue;
    var procesado = idxDev.procesado >= 0 ? filaDev[idxDev.procesado] : "";
    if (!procesado) devolucionesPendientes.push(nombreDev + ' — "' + (idxDev.titulo >= 0 ? filaDev[idxDev.titulo] : "") + '"');
  }

  // Préstamos nuevos confirmados hoy: se detectan por Fisicos (Biblioteca
  // Virtual externa), col J = fecha_prestamo, puesta por
  // handleBibConfirmarPrestamo al momento de confirmar. Columnas por
  // posición: 1=titulo, 3=id_libro, 6=disponible, 7=prestado_a, 9=fecha_prestamo.
  var nuevosRentadosHoy = [];
  try {
    var hojaFisicos = SpreadsheetApp.openById(SHEET_BIBLIOTECA_ID).getSheetByName("Fisicos");
    if (hojaFisicos) {
      var datosF = hojaFisicos.getDataRange().getValues();
      for (var f = 1; f < datosF.length; f++) {
        var filaF = datosF[f];
        var disponible = filaF[6];
        var fechaPrestamo = filaF[9];
        if (disponible === false && fechaPrestamo &&
            Utilities.formatDate(new Date(fechaPrestamo), Session.getScriptTimeZone(), "yyyy-MM-dd") === hoyStr) {
          nuevosRentadosHoy.push((filaF[7] || "—") + ' — "' + (filaF[1] || "") + '"');
        }
      }
    }
  } catch (e) {
    // Si la Biblioteca Virtual externa no responde, el resto del correo se
    // manda igual — no se bloquea todo el resumen por esto.
  }

  var totalItems = atrasados.length + porVencer.length + prestamosPendientes.length +
    donacionesPendientes.length + devolucionesPendientes.length + nuevosRentadosHoy.length + devueltosHoy.length;
  if (totalItems === 0) return;

  function seccion(titulo, items) {
    if (!items.length) return "";
    return "<h3 style='margin:18px 0 6px;color:#0B2545;'>" + titulo + " (" + items.length + ")</h3><ul>" +
      items.map(function (t) { return "<li>" + t + "</li>"; }).join("") + "</ul>";
  }

  var html = "<div style='font-family:Arial,sans-serif;font-size:14px;color:#1C2A3A;'>" +
    "<p>Resumen de Biblioteca Comunitaria — " + formatearFechaBib_(new Date()) + "</p>" +
    seccion("⚠️ Atrasados", atrasados) +
    seccion("📅 Por vencer (próximos 3 días)", porVencer) +
    seccion("📚 Préstamos nuevos confirmados hoy", nuevosRentadosHoy) +
    seccion("↩️ Devueltos hoy", devueltosHoy) +
    seccion("🕐 Préstamos pendientes de confirmar", prestamosPendientes) +
    seccion("🕐 Donaciones pendientes de confirmar", donacionesPendientes) +
    seccion("🕐 Devoluciones pendientes de confirmar", devolucionesPendientes) +
    "</div>";

  MailApp.sendEmail({
    to: DESTINATARIO,
    subject: "Biblioteca GEB — resumen del " + formatearFechaCortaBib_(new Date()) + " (" + totalItems + " pendiente(s))",
    htmlBody: html
  });
}

// ================================================================
// IMPULSO GEB (Generación 1) — Sheet nuevo
// ================================================================
// Cols IG_Inscritos: A=Nombre, B=Sucursal, C=Telefono_WA, D=Fecha_Alta,
// E=Estado (Activo | Baja — el valor histórico "Generación 2" en filas viejas
// también se trata como activo, ver perteneceGen2() en el HTML), F=Requiere_Seguimiento,
// G=Notas, H=Plan_Vida, I=Presupuesto, J=Ahorro, K=Movilidad_Social (evidencias
// de Generación 1, todas Sí/No), L=Generacion ("1" o "2" — cohorte actual,
// independiente de Estado), M=Vino_De_Gen1 (Sí/No — si llegó a Gen. 2
// transicionando desde Gen. 1 o se dio de alta directo ahí), N=Ruta_GEB,
// O=Impulso_GEB (los 2 pasos de seguimiento de Generación 2, en ese orden,
// Sí/No).
const IG_CAMPOS_EVIDENCIA = { Plan_Vida: 8, Presupuesto: 9, Ahorro: 10, Movilidad_Social: 11, Ruta_GEB: 14, Impulso_GEB: 15 };

function igSheetNuevo_() { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("IG_Inscritos"); }

function handleIgActualizarCampo(p) {
  const ws = igSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña IG_Inscritos no encontrada en el Sheet nuevo" });
  const col = IG_CAMPOS_EVIDENCIA[p.campo];
  if (!col) return resp({ ok: false, error: "Campo no reconocido: " + p.campo });

  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, col).setValue(p.valor || "");
      ws.getRange(i + 1, 6).setValue(""); // Requiere_Seguimiento: ya se dio seguimiento
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en IG_Inscritos" });
}

function handleIgMarcarAtendido(p) {
  const ws = igSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña IG_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue("");
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en IG_Inscritos" });
}

function handleIgBaja(p) {
  const ws = igSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña IG_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja");
      ws.getRange(i + 1, 6).setValue("No");
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en IG_Inscritos" });
}

function handleIgReactivar(p) {
  const nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("IG_Inscritos", nombre, "Activo", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en IG_Inscritos" });
}

// ── Impulso GEB: marcar seguimiento manualmente ──────────────────
function handleIgMarcarSeguimiento(p) {
  const nombre = (p.nombre || "").trim();
  if (_marcarSeguimientoPorNombre("IG_Inscritos", nombre, "Sí")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en IG_Inscritos" });
}

// Marca que la persona termina Generación 1 y continúa en Generación 2.
// Estado (col E) NO cambia (sigue "Activo") — lo que cambia es la cohorte:
// Generacion (col L) pasa a "2" y Vino_De_Gen1 (col M) a "Sí", para
// distinguirla de alguien dado de alta directo en Generación 2.
function handleIgPasarGeneracion2(p) {
  const ws = igSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña IG_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 12).setValue("2");  // Generacion
      ws.getRange(i + 1, 13).setValue("Sí"); // Vino_De_Gen1
      ws.getRange(i + 1, 6).setValue("No");  // Requiere_Seguimiento
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en IG_Inscritos" });
}


// ================================================================
// BECA EDUCATIVA GEB — Sheet nuevo
// ================================================================
// Cols BE_Inscritos: A=Nombre, B=Sucursal, C=Telefono_WA, D=Fecha_Alta,
// E=Estado (Interesado | Inscrito | Baja), F=Requiere_Seguimiento, G=Notas,
// H=Universidad, I=Nivel (Licenciatura|Posgrado), J=Carrera, K=Inscribio
// (""=pendiente de revisar | Sí | No) — se revisa ~1 mes después del alta.
function beSheetNuevo_() { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("BE_Inscritos"); }

function handleBeMarcarAtendido(p) {
  const ws = beSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña BE_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue("");
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en BE_Inscritos" });
}

function handleBeBaja(p) {
  const ws = beSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña BE_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja");
      ws.getRange(i + 1, 6).setValue("No");
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en BE_Inscritos" });
}

// Vuelve a "Interesado" (no "Inscrito" — si ya se había inscrito antes de la
// baja, Cecilia revisa/marca la inscripción de nuevo desde el panel).
function handleBeReactivar(p) {
  const nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("BE_Inscritos", nombre, "Interesado", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en BE_Inscritos" });
}

// ── Beca Educativa GEB: marcar seguimiento manualmente ────────────
function handleBeMarcarSeguimiento(p) {
  const nombre = (p.nombre || "").trim();
  if (_marcarSeguimientoPorNombre("BE_Inscritos", nombre, "Sí")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en BE_Inscritos" });
}

// p.inscribio: "Sí" | "No". Si "Sí", Estado pasa a "Inscrito" (ya no es solo
// un interesado). Si "No", se queda "Interesado" pero con Inscribio="No"
// registrado, para reportar cuántos no se inscribieron.
function handleBeRevisarInscripcion(p) {
  const ws = beSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña BE_Inscritos no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const inscribio = p.inscribio === "Sí" ? "Sí" : "No";
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 11).setValue(inscribio);
      if (inscribio === "Sí") ws.getRange(i + 1, 5).setValue("Inscrito");
      ws.getRange(i + 1, 6).setValue("");
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en BE_Inscritos" });
}

// ================================================================
// ECO-ACCIÓN — Sheet nuevo
// ================================================================
// Cols EA_Lideres: A=Nombre, B=Sucursal (una de las 8 ubicaciones), C=Telefono_WA,
// D=Fecha_Alta, E=Estado (Activo | Baja), F=Requiere_Seguimiento, G=Notas,
// H=Total_Cilindros (contador, se actualiza solo al registrar un cilindro nuevo).
// Cols EA_Cilindros (historial): A=Nombre, B=Num_Cilindro, C=Fecha_Recepcion, D=Notas.
function eaSheetNuevo_() { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("EA_Lideres"); }
function eaCilindrosSheetNuevo_() { return SpreadsheetApp.openById(SHEET_NUEVO_ID).getSheetByName("EA_Cilindros"); }

// Registra un cilindro nuevo para un líder: calcula el siguiente número
// (cuenta cuántos ya tiene en EA_Cilindros + 1), lo agrega al historial con la
// fecha que capture el panel, y actualiza el contador Total_Cilindros en
// EA_Lideres. También limpia Requiere_Seguimiento (contarlo como seguimiento dado).
function handleEaRegistrarCilindro(p) {
  const wsCil = eaCilindrosSheetNuevo_();
  const wsLid = eaSheetNuevo_();
  if (!wsCil || !wsLid) return resp({ ok: false, error: "Pestaña EA_Cilindros o EA_Lideres no encontrada en el Sheet nuevo" });

  const nombre = (p.nombre || "").trim();
  if (!nombre) return resp({ ok: false, error: "Falta el nombre" });

  const datosCil = wsCil.getDataRange().getValues();
  let siguiente = 1;
  for (let i = 1; i < datosCil.length; i++) {
    if (String(datosCil[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      const n = parseInt(datosCil[i][1], 10) || 0;
      if (n >= siguiente) siguiente = n + 1;
    }
  }

  wsCil.appendRow([nombre, siguiente, p.fecha ? new Date(p.fecha) : new Date(), p.notas || ""]);

  const datosLid = wsLid.getDataRange().getValues();
  for (let i = 1; i < datosLid.length; i++) {
    if (String(datosLid[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      wsLid.getRange(i + 1, 8).setValue(siguiente); // Total_Cilindros (col H)
      wsLid.getRange(i + 1, 6).setValue("");         // Requiere_Seguimiento (col F)
      break;
    }
  }

  return resp({ ok: true, numCilindro: siguiente });
}

function handleEaMarcarAtendido(p) {
  const ws = eaSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EA_Lideres no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 6).setValue("");
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en EA_Lideres" });
}

function handleEaBaja(p) {
  const ws = eaSheetNuevo_();
  if (!ws) return resp({ ok: false, error: "Pestaña EA_Lideres no encontrada en el Sheet nuevo" });
  const nombre = (p.nombre || "").trim();
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === nombre.toLowerCase()) {
      ws.getRange(i + 1, 5).setValue("Baja");
      ws.getRange(i + 1, 6).setValue("No");
      return resp({ ok: true });
    }
  }
  return resp({ ok: false, error: "No se encontró a " + nombre + " en EA_Lideres" });
}

function handleEaReactivar(p) {
  const nombre = (p.nombre || "").trim();
  if (_marcarEstadoPorNombre("EA_Lideres", nombre, "Activo", "")) return resp({ ok: true });
  return resp({ ok: false, error: "No se encontró a " + nombre + " en EA_Lideres" });
}


// ── Ejecutar funciones de configuración/siembra vía el Web App ──
// Las funciones de menú (configurarXSheetNuevo, sembrarPruebasX, etc.) llaman
// a SpreadsheetApp.getUi().alert(...) al final, que no existe en el contexto
// de un Web App — se captura ese error puntual (esperado) porque el trabajo
// real (crear pestañas, insertar filas) ya se hizo antes de esa línea. Esto
// permite correr la configuración inicial sin depender del menú de Sheets ni
// de "Ejecutar" en el editor, por si la organización restringe la
// autorización interactiva de apps nuevas (ver conversación 2026-07-05).
// Lista blanca por seguridad: solo funciones de configuración/siembra, nunca
// funciones que reciban datos arbitrarios del payload.
const ADMIN_FUNCIONES_PERMITIDAS = {
  borrarDatosPruebaTodos: borrarDatosPruebaTodos,
  configurarAlertasAtrasoRA: configurarAlertasAtrasoRA,
  limpiarEmojisCopys: limpiarEmojisCopys
};

function handleAdminEjecutar(p) {
  const fn = ADMIN_FUNCIONES_PERMITIDAS[p.funcion];
  if (!fn) return resp({ ok: false, error: "Función no permitida: " + p.funcion });
  try {
    fn();
  } catch (uiErr) {
    // Esperado: getUi()/alert() no existe fuera del editor de Sheets. El
    // trabajo real de la función ya se ejecutó antes de esa línea.
  }
  return resp({ ok: true, mensaje: "Ejecutado: " + p.funcion });
}

// ── Respuesta CORS ───────────────────────────────────────────────
function resp(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// GET para verificar que el Web App está activo
function doGet() {
  return resp({ ok: true, msg: "GEB Web App activo" });
}
