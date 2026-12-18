const SHEET_EQUIPOS = "Equipos";
const SHEET_SERVICIOS = "Servicios";
const SHEET_USUARIOS = "Usuarios";
const SHEET_PARTES_CATALOGO = "Partes_Catalogo";
const SHEET_EQUIPO_PARTES = "Equipo_Partes";

const EQUIPOS_HEADERS_DEFAULT = [
  "codigo", "id", "equipo", "caracteristicas", "ubicacion", "status",
  "fechaAdquisicion", "fechaUltimoMtto", "motivoUltimoServicio", "proximaActividad",
  "fechaProximaActividad", "observaciones", "prioridad", "reportadoPor"
];

const SERVICIOS_HEADERS_DEFAULT = [
  "idServicio", "codigo", "equipo", "motivoOSrvicio", "fechaServicio",
  "proximaActividad", "fechaProximaActividad", "observaciones", "usuario",
  "prioridad", "descripcion"
];

const USUARIOS_HEADERS_DEFAULT = [
  "usuario", "nombre", "pin", "rol", "activo", "correo", "empresa_id"
];

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (params.payload) {
      const parsed = JSON.parse(params.payload);
      return jsonResponse(procesarAccionPost(parsed));
    }
    return jsonResponse(obtenerEstadoCompleto());
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    let data = {};
    if (e && e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else if (e && e.parameter && e.parameter.payload) {
      data = JSON.parse(e.parameter.payload);
    }
    return jsonResponse(procesarAccionPost(data));
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0 && headers && headers.length > 0) {
    sh.appendRow(headers);
  }
  return sh;
}

function normalizarStatusEquipo_(valor, fallback) {
  const raw = String(valor || "").trim();
  if (!raw || /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(raw)) {
    return fallback || "OPERATIVO";
  }
  const s = raw.toUpperCase().replace(/\s+/g, "_");
  if (s.includes("FALLA")) return "PRESENTA_FALLA";
  if (s.includes("DESINC") || s.includes("BAJA")) return "DESINCORPORADO";
  if (s.includes("OPER")) return "OPERATIVO";
  return fallback || "OPERATIVO";
}

function formatearFechaDDMMYYYY(valor) {
  if (valor === null || valor === undefined || valor === "") return "";

  if (valor instanceof Date && !isNaN(valor.getTime())) {
    const dd = String(valor.getDate()).padStart(2, "0");
    const mm = String(valor.getMonth() + 1).padStart(2, "0");
    const yyyy = valor.getFullYear();
    return `${dd}-${mm}-${yyyy}`;
  }

  const s = String(valor).trim();
  if (!s) return "";

  const isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T\s].*)?$/);
  if (isoMatch) return `${isoMatch[3]}-${isoMatch[2]}-${isoMatch[1]}`;

  const dmyMatch = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmyMatch) {
    return `${dmyMatch[1].padStart(2, "0")}-${dmyMatch[2].padStart(2, "0")}-${dmyMatch[3]}`;
  }

  const mesesIngles = {
    jan: "01", feb: "02", mar: "03", apr: "04", may: "05", jun: "06",
    jul: "07", aug: "08", sep: "09", oct: "10", nov: "11", dec: "12"
  };
  const engMatch = s.match(/^(?:[a-z]{3}\s+)?([a-z]{3})\s+(\d{1,2})\s+(\d{4})/i);
  if (engMatch && mesesIngles[engMatch[1].toLowerCase()]) {
    return `${engMatch[2].padStart(2, "0")}-${mesesIngles[engMatch[1].toLowerCase()]}-${engMatch[3]}`;
  }

  return s;
}

function leerHojaComoObjetos(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const headers = values[0].map(h => String(h || "").trim());
  const camposFecha = new Set([
    "fechaAdquisicion",
    "fechaUltimoMtto",
    "fechaProximaActividad",
    "fechaServicio"
  ]);
  const out = [];

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (row.every(v => String(v || "").trim() === "")) continue;
    const obj = { _rowIndex: r + 1 };
    headers.forEach((h, c) => {
      if (!h) return;
      const val = row[c];
      if (val instanceof Date || camposFecha.has(h)) {
        obj[h] = formatearFechaDDMMYYYY(val);
      } else {
        obj[h] = val;
      }
    });
    if (Object.prototype.hasOwnProperty.call(obj, "status")) {
      obj.status = normalizarStatusEquipo_(obj.status, "OPERATIVO");
    }
    out.push(obj);
  }
  return out;
}

function obtenerEstadoCompleto() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const shEquipos = getOrCreateSheet(ss, SHEET_EQUIPOS, EQUIPOS_HEADERS_DEFAULT);
  const shServicios = getOrCreateSheet(ss, SHEET_SERVICIOS, SERVICIOS_HEADERS_DEFAULT);
  const shUsuarios = getOrCreateSheet(ss, SHEET_USUARIOS, USUARIOS_HEADERS_DEFAULT);

  const equipos = leerHojaComoObjetos(shEquipos);
  const servicios = leerHojaComoObjetos(shServicios);
  let usuarios = leerHojaComoObjetos(shUsuarios);

  if (usuarios.length === 0) {
    shUsuarios.appendRow(["admin", "Administrador", "1234", "ADMIN", "SI", "", ""]);
    usuarios = leerHojaComoObjetos(shUsuarios);
  }

  return { ok: true, equipos, servicios, usuarios };
}

function procesarAccionPost(data) {
  const payload = data || {};
  const action = String(payload.action || "").trim();

  if (action === "guardarServicio") {
    return guardarServicioYActualizarEquipo(payload.equipo, payload.servicio);
  }
  if (action === "editarServicio") {
    return editarRegistroServicio(payload.servicio);
  }
  if (action === "eliminarServicio") {
    return eliminarRegistroServicio(payload.idServicio, payload.codigo);
  }
  if (action === "guardarEquipo") {
    return upsertEquipo(payload.equipo, false);
  }
  if (action === "editarEquipo") {
    return upsertEquipo(payload.equipo, true);
  }
  if (action === "guardarUsuario") {
    return upsertUsuario(payload.usuarioObj);
  }
  if (action === "enviarResumenHistorialCorreo") {
    return manejarEnvioResumenHistorial(payload);
  }

  return { ok: false, error: "Acción no reconocida: " + action };
}

function upsertEquipo(eqData, soloActualizar) {
  if (!eqData || !eqData.codigo) {
    return { ok: false, error: "Código de equipo obligatorio" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getOrCreateSheet(ss, SHEET_EQUIPOS, EQUIPOS_HEADERS_DEFAULT);
  const filas = sh.getDataRange().getValues();
  const headersHoja = filas[0].map(h => String(h || "").trim());
  const codBuscado = String(eqData.codigo || "").trim().toLowerCase();

  let rowIdx = -1;
  for (let i = 1; i < filas.length; i++) {
    if (String(filas[i][0] || "").trim().toLowerCase() === codBuscado) {
      rowIdx = i + 1;
      break;
    }
  }

  if (soloActualizar && rowIdx === -1) {
    return { ok: false, error: "Equipo no encontrado para editar" };
  }

  const existente = rowIdx > 1 ? filas[rowIdx - 1] : [];
  const idxStatusActual = headersHoja.indexOf("status");
  const statusPrevio = idxStatusActual >= 0
    ? normalizarStatusEquipo_(existente[idxStatusActual], "OPERATIVO")
    : "OPERATIVO";

  const datosNormalizados = Object.assign({}, eqData);
  if (datosNormalizados.status !== undefined) {
    datosNormalizados.status = normalizarStatusEquipo_(datosNormalizados.status, statusPrevio);
  }

  const nuevaFila = headersHoja.map((h, idx) => {
    if (!h) return existente[idx] !== undefined ? existente[idx] : "";
    if (datosNormalizados[h] !== undefined && datosNormalizados[h] !== null) {
      return datosNormalizados[h];
    }
    return existente[idx] !== undefined ? existente[idx] : "";
  });

  if (rowIdx > 1) {
    sh.getRange(rowIdx, 1, 1, headersHoja.length).setValues([nuevaFila]);
    return { ok: true, message: "Equipo actualizado correctamente" };
  }
  sh.appendRow(nuevaFila);
  return { ok: true, message: "Equipo registrado correctamente" };
}

function guardarServicioYActualizarEquipo(equipoActualizado, servicio) {
  if (!servicio || !servicio.codigo) {
    return { ok: false, error: "Datos de servicio incompletos" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shSrv = getOrCreateSheet(ss, SHEET_SERVICIOS, SERVICIOS_HEADERS_DEFAULT);
  const headersSrv = shSrv.getRange(1, 1, 1, Math.max(shSrv.getLastColumn(), SERVICIOS_HEADERS_DEFAULT.length)).getValues()[0]
    .map((h, i) => String(h || "").trim() || SERVICIOS_HEADERS_DEFAULT[i] || "");

  const filaSrv = headersSrv.map(h =>
    servicio[h] !== undefined && servicio[h] !== null ? servicio[h] : ""
  );
  shSrv.appendRow(filaSrv);

  if (equipoActualizado && equipoActualizado.codigo) {
    const eqConEstado = Object.assign({}, equipoActualizado);
    const motivo = String(servicio.motivoOSrvicio || "").toLowerCase();
    if (motivo.includes("falla") && !eqConEstado.status) {
      eqConEstado.status = "PRESENTA_FALLA";
    }
    upsertEquipo(eqConEstado, false);
  }

  return { ok: true, message: "Servicio guardado y equipo actualizado" };
}

function editarRegistroServicio(srvEdit) {
  if (!srvEdit || !srvEdit.idServicio) {
    return { ok: false, error: "Falta idServicio para editar" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shSrv = getOrCreateSheet(ss, SHEET_SERVICIOS, SERVICIOS_HEADERS_DEFAULT);
  const values = shSrv.getDataRange().getValues();
  const headersSrv = values[0].map((h, i) => String(h || "").trim() || SERVICIOS_HEADERS_DEFAULT[i] || "");
  const idBuscado = String(srvEdit.idServicio).trim();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0] || "").trim() === idBuscado) {
      const actual = values[i];
      const actualizada = headersSrv.map((h, idx) =>
        srvEdit[h] !== undefined && srvEdit[h] !== null ? srvEdit[h] : actual[idx]
      );
      shSrv.getRange(i + 1, 1, 1, headersSrv.length).setValues([actualizada]);
      return { ok: true, message: "Registro de historial actualizado" };
    }
  }

  return { ok: false, error: "No se encontró el registro a editar" };
}

function eliminarRegistroServicio(idServicio) {
  if (!idServicio) {
    return { ok: false, error: "Falta idServicio para eliminar" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shSrv = ss.getSheetByName(SHEET_SERVICIOS);
  if (!shSrv || shSrv.getLastRow() < 2) {
    return { ok: false, error: "No hay registros para eliminar" };
  }

  const values = shSrv.getDataRange().getValues();
  const idBuscado = String(idServicio).trim();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0] || "").trim() === idBuscado) {
      shSrv.deleteRow(i + 1);
      return { ok: true, message: "Registro eliminado del historial" };
    }
  }

  return { ok: false, error: "No se encontró el registro a eliminar" };
}

function upsertUsuario(usrObj) {
  if (!usrObj || !usrObj.usuario || !usrObj.pin) {
    return { ok: false, error: "Usuario y PIN son obligatorios" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getOrCreateSheet(ss, SHEET_USUARIOS, USUARIOS_HEADERS_DEFAULT);
  const filas = sh.getDataRange().getValues();

  const rawHeaders = filas[0].map(h => String(h || "").trim());
  const headersNorm = rawHeaders.map(h => h.toLowerCase());
  const numCols = Math.max(rawHeaders.length, USUARIOS_HEADERS_DEFAULT.length);

  const loginBuscado = String(usrObj.usuario).trim().toLowerCase();
  let rowIdx = -1;
  for (let i = 1; i < filas.length; i++) {
    if (String(filas[i][0] || "").trim().toLowerCase() === loginBuscado) {
      rowIdx = i + 1;
      break;
    }
  }

  const existente = rowIdx > 1 ? filas[rowIdx - 1] : [];
  const nuevaFila = [];

  for (let c = 0; c < numCols; c++) {
    const colName = headersNorm[c] || USUARIOS_HEADERS_DEFAULT[c] || "";
    if (colName && Object.prototype.hasOwnProperty.call(usrObj, colName) && usrObj[colName] !== undefined && usrObj[colName] !== null) {
      nuevaFila.push(usrObj[colName]);
    } else if (existente[c] !== undefined) {
      nuevaFila.push(existente[c]);
    } else {
      nuevaFila.push("");
    }
  }

  if (rowIdx > 1) {
    sh.getRange(rowIdx, 1, 1, numCols).setValues([nuevaFila]);
    return { ok: true, message: "Usuario actualizado" };
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, numCols).setValues([nuevaFila]);
  return { ok: true, message: "Usuario creado" };
}

function manejarEnvioResumenHistorial(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaUsuarios = ss.getSheetByName(SHEET_USUARIOS);
  if (!hojaUsuarios) {
    return { ok: false, error: "No existe la hoja Usuarios" };
  }

  const filas = hojaUsuarios.getDataRange().getValues();
  const headers = filas[0].map(h => String(h || "").trim().toLowerCase());
  const idxUsuario = headers.indexOf("usuario");
  const idxNombre = headers.indexOf("nombre");
  const idxRol = headers.indexOf("rol");
  const idxCorreo = headers.indexOf("correo");
  const idxActivo = headers.indexOf("activo");

  const solicitanteKey = String(data.solicitadoPorUsuario || "").trim().toLowerCase();
  let correoSolicitante = "";
  const correosAdmins = [];

  for (let i = 1; i < filas.length; i++) {
    const fila = filas[i];
    const uLogin = idxUsuario >= 0 ? String(fila[idxUsuario] || "").trim().toLowerCase() : "";
    const uNombre = idxNombre >= 0 ? String(fila[idxNombre] || "").trim().toLowerCase() : "";
    const uRol = idxRol >= 0 ? String(fila[idxRol] || "").trim().toUpperCase() : "USER";
    const uCorreo = idxCorreo >= 0 ? String(fila[idxCorreo] || "").trim() : "";
    const uActivo = idxActivo >= 0 ? String(fila[idxActivo] || "SI").trim().toUpperCase() : "SI";

    if (!uCorreo || uActivo === "NO") continue;

    if (!correoSolicitante && (uLogin === solicitanteKey || uNombre === solicitanteKey)) {
      correoSolicitante = uCorreo;
    }

    if (uRol === "ADMIN") {
      correosAdmins.push(uCorreo);
    }
  }

  if (!correoSolicitante) {
    return { ok: false, error: "Tu usuario no tiene un correo registrado en la hoja Usuarios" };
  }

  const ccUnicos = [...new Set(correosAdmins)].filter(
    c => c.toLowerCase() !== correoSolicitante.toLowerCase()
  );

  const registros = Array.isArray(data.registros) ? data.registros : [];
  const lineasHistorial = registros.length
    ? registros.map((r, idx) => {
        const fechaSrv = formatearFechaDDMMYYYY(r.fechaServicio) || "Sin fecha";
        const fechaProx = formatearFechaDDMMYYYY(r.fechaProximaActividad);
        const desc = r.descripcion || r.observaciones || "Sin descripción";
        const prox = fechaProx ? `\n    Próximo: ${fechaProx}` : "";
        return `${idx + 1}. [${fechaSrv}] ${r.motivoOSrvicio || "Servicio"} — Por: ${r.usuario || "N/A"}\n    Detalle: ${desc}${prox}`;
      }).join("\n\n")
    : "No hay registros de historial para este equipo.";

  const asunto = `Resumen de Historial • ${data.codigo} - ${data.equipo || ""}`.trim();
  const cuerpo = [
    `Hola ${data.solicitadoPorNombre || data.solicitadoPorUsuario},`,
    ``,
    `Aquí tienes el resumen del historial solicitado para el equipo:`,
    `• Código: ${data.codigo}`,
    `• Equipo: ${data.equipo || "No especificado"}`,
    `• Ubicación: ${data.ubicacion || "No especificada"}`,
    `• Solicitado por: ${data.solicitadoPorNombre || data.solicitadoPorUsuario}`,
    ``,
    `--- HISTORIAL DE REGISTROS ---`,
    ``,
    lineasHistorial
  ].join("\n");

  const opcionesCorreo = {
    to: correoSolicitante,
    subject: asunto,
    body: cuerpo
  };
  if (ccUnicos.length > 0) {
    opcionesCorreo.cc = ccUnicos.join(",");
  }

  MailApp.sendEmail(opcionesCorreo);

  return {
    ok: true,
    message: ccUnicos.length > 0
      ? `Mensaje enviado a ${correoSolicitante} (con copia a ${ccUnicos.length} admin)`
      : `Mensaje enviado a ${correoSolicitante}`
  };
}
