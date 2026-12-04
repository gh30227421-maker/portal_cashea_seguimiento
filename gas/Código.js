/**
 * ============================================================================
 * 1. ENRUTADOR PRINCIPAL HTTP (WEB APP + API BOT PLAYWRIGHT)
 * ============================================================================
 */

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};

  if (params.accion) {
    try {
      validarSecretoOpcional(params.api_secret);

      if (params.accion === "obtener_filtros") {
        return responderJSON(apiObtenerFiltros());
      } else if (params.accion === "obtener_lote") {
        return responderJSON(apiObtenerLote(
          params.region,
          params.estatus,
          params.estado_hubspot,
          params.modo_lote,
          params.solo_fdz
        ));
      } else {
        return responderJSON({ status: "error", mensaje: "Acción GET no reconocida: " + params.accion });
      }
    } catch (err) {
      return responderJSON({ status: "error", mensaje: err.message });
    }
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('V.P.E. Banca Comercial | Gestión de Cartera')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return responderJSON({ status: "error", mensaje: "No se recibió payload JSON en POST." });
    }

    const payload = JSON.parse(e.postData.contents);
    validarSecretoOpcional(payload._apiSecret || payload.api_secret);

    // 1. Peticiones del Bot de Python (Contrato 100% intacto + cruce de desistidos)
    if (payload.accion === "reportar_resultados") {
      return responderJSON(apiReportarResultados(payload.resultados || []));
    }
    if (payload.accion === "desistir_por_cruce") {
      return responderJSON(apiDesistirPorCruce(payload.clientes || []));
    }

    // 2. Peticiones de la Web App (Proxy Vercel / RPC)
    if (payload.accion === "webapp_rpc") {
      const fn = payload.funcion;
      const args = payload.argumentos || [];
      let data = null;

      if (fn === "obtenerPaqueteInicial") data = obtenerPaqueteInicial(args[0]);
      else if (fn === "obtenerClientes") data = obtenerClientes(args[0], args[1]);
      else if (fn === "obtenerClientesAdmin") data = obtenerClientesAdmin(args[0], args[1]);
      else if (fn === "guardarCambios") data = guardarCambios(args[0], args[1]);
      else if (fn === "eliminarClienteFila") data = eliminarClienteFila(args[0], args[1], args[2], args[3], args[4]);
      else if (fn === "agregarNuevoCliente") data = agregarNuevoCliente(args[0], args[1], args[2]);
      else if (fn === "verificarPinAdmin") data = verificarPinAdmin(args[0]);
      else if (fn === "obtenerDatosExportacionCompleta") data = obtenerDatosExportacionCompleta(args[0]);
      else if (fn === "depurarClientesListos") data = depurarClientesListos(args[0], args[1], args[2]);
      else if (fn === "obtenerHistoricoBajasAdmin") data = obtenerHistoricoBajasAdmin(args[0], args[1]);
      else if (fn === "restaurarClienteDesdeBajas") data = restaurarClienteDesdeBajas(args[0], args[1], args[2], args[3], args[4]);
      else if (fn === "sanearBaseBajasYRezagados") data = sanearBaseBajasYRezagados(args[0], args[1]);
      else throw new Error("Función no reconocida: " + fn);

      return responderJSON({ status: "success", data: data });
    }

    return responderJSON({ status: "error", mensaje: "Acción POST no reconocida: " + payload.accion });
  } catch (err) {
    return responderJSON({ status: "error", mensaje: err.message });
  }
}

function responderJSON(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ============================================================================
 * 2. SEGURIDAD LIGERA, BASE DE DATOS Y ESTRUCTURA DE HOJAS
 * ============================================================================
 */

function obtenerPinAdminOficial() {
  const props = PropertiesService.getScriptProperties();
  let pin = props.getProperty("ADMIN_PIN");
  if (!pin) {
    pin = "2026";
    try {
      props.setProperty("ADMIN_PIN", pin);
    } catch (e) {}
  }
  return String(pin).trim();
}

function verificarPinAdmin(pinIngresado) {
  if (pinIngresado === undefined || pinIngresado === null) return false;
  return String(pinIngresado).trim() === obtenerPinAdminOficial();
}

function exigirPinAdmin(pinIngresado) {
  if (!verificarPinAdmin(pinIngresado)) {
    throw new Error("Acceso denegado: El PIN de supervisor es inválido o su sesión expiró.");
  }
}

function validarSecretoOpcional(secretoRecibido) {
  const props = PropertiesService.getScriptProperties();
  const secretoConfigurado = props.getProperty("GAS_API_SECRET");
  // Solo exige secreto si el administrador decide definir GAS_API_SECRET en Propiedades del Script
  if (secretoConfigurado && String(secretoRecibido || "").trim() !== String(secretoConfigurado).trim()) {
    throw new Error("Solicitud no autorizada (API Secret inválido).");
  }
}

function obtenerHojaBD() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("BD_ClientesCashea") || ss.getSheetByName("BD_Cashea") || ss.getActiveSheet();
  return sheet;
}

function asegurarColumnas(sheet) {
  if (sheet.getMaxColumns() < 15) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 15 - sheet.getMaxColumns());
  }
  const encabezados = sheet.getRange(1, 1, 1, 15).getValues()[0];
  if (String(encabezados[10] || "").trim() === "") sheet.getRange(1, 11).setValue("Estado en HubSpot");
  if (String(encabezados[11] || "").trim() === "") sheet.getRange(1, 12).setValue("Fecha de Actualización");
  if (String(encabezados[12] || "").trim() === "") sheet.getRange(1, 13).setValue("Fuera de Zona");
  if (String(encabezados[13] || "").trim() === "") sheet.getRange(1, 14).setValue("Fecha Gestión Agencia");
  if (String(encabezados[14] || "").trim() === "") sheet.getRange(1, 15).setValue("Gestionado Por");
}

function obtenerHojaBajas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetBajas = ss.getSheetByName("Historico_Bajas");
  if (!sheetBajas) {
    sheetBajas = ss.insertSheet("Historico_Bajas");
    sheetBajas.appendRow([
      "Nombre de la Empresa", "RIF", "Contacto", "Teléfono", "Email",
      "Agencia BNC", "Región BNC", "Estatus de Gestión", "Fecha Envío Planillas",
      "Comentarios u Observaciones", "Estado en HubSpot", "Fecha de Actualización",
      "Fuera de Zona", "Fecha Gestión Agencia", "Fecha de Baja / Archivo",
      "Gestionado / Archivado Por"
    ]);
  } else {
    if (sheetBajas.getMaxColumns() < 16) {
      sheetBajas.insertColumnsAfter(sheetBajas.getMaxColumns(), 16 - sheetBajas.getMaxColumns());
    }
    const encBajas = sheetBajas.getRange(1, 1, 1, 16).getValues()[0];
    if (String(encBajas[14] || "").trim() === "") sheetBajas.getRange(1, 15).setValue("Fecha de Baja / Archivo");
    if (String(encBajas[15] || "").trim() === "") sheetBajas.getRange(1, 16).setValue("Gestionado / Archivado Por");
  }
  return sheetBajas;
}

/**
 * Construye el arreglo estándar de 16 columnas para Historico_Bajas
 * respetando las 15 columnas históricas originales + columna 16 de trazabilidad de usuario.
 */
function construirFilaBaja(filaOrigen, marcaTiempoBaja, actorBaja) {
  const base14 = filaOrigen.slice(0, 14);
  while (base14.length < 14) base14.push("");

  const ultimoGestor = String(filaOrigen[14] || "").trim();
  const responsableBaja = String(actorBaja || "").trim();
  let trazaResponsable = ultimoGestor;

  if (ultimoGestor && responsableBaja && ultimoGestor.toLowerCase() !== responsableBaja.toLowerCase()) {
    trazaResponsable = `${ultimoGestor} (Archivado por: ${responsableBaja})`;
  } else if (!ultimoGestor && responsableBaja) {
    trazaResponsable = `Archivado por: ${responsableBaja}`;
  }

  return [...base14, marcaTiempoBaja, trazaResponsable];
}

/**
 * Construye un índice en memoria O(N) sobre la cartera activa para reubicar filas en O(1)
 * cuando las filas se desplazan por bajas/depuraciones concurrentes en el Portal o micro-lotes previos.
 */
function construirIndiceFilasActivas(datos) {
  const mapaPorRif = new Map();
  const mapaSinRifPorNombre = new Map();
  const mapaTodosPorNombre = new Map();

  const agregar = (mapa, clave, numFila) => {
    if (!clave) return;
    let lista = mapa.get(clave);
    if (!lista) {
      lista = [];
      mapa.set(clave, lista);
    }
    if (lista[lista.length - 1] !== numFila) {
      lista.push(numFila);
    }
  };

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const empresa = String(fila[0] || "").trim();
    const region = String(fila[6] || "").trim();
    if (esFilaEncabezadoOVacia(empresa, region)) continue;

    const numFila = i + 1;
    const rifNorm = limpiarRifCruce(fila[1]);
    const empExact = normalizarTextoComparacion(empresa);
    const empCruce = normalizarNombreEmpresaCruce(empresa);

    if (rifNorm) {
      agregar(mapaPorRif, rifNorm, numFila);
    } else {
      agregar(mapaSinRifPorNombre, empExact, numFila);
      if (empCruce && empCruce !== empExact) agregar(mapaSinRifPorNombre, empCruce, numFila);
    }

    agregar(mapaTodosPorNombre, empExact, numFila);
    if (empCruce && empCruce !== empExact) agregar(mapaTodosPorNombre, empCruce, numFila);
  }

  return {
    mapaPorRif: mapaPorRif,
    mapaSinRifPorNombre: mapaSinRifPorNombre,
    mapaTodosPorNombre: mapaTodosPorNombre
  };
}

/**
 * Localiza de forma segura el número de fila (1-indexed) de un cliente verificando RIF, Empresa y Razón Social.
 * Si las filas se desplazaron por depuraciones concurrentes, reubica la fila real en O(1) usando el índice en memoria
 * y jamás sobrescribe una fila que tenga un RIF distinto.
 */
function resolverFilaSegura(datos, numFilaSugerida, rifEsperado, empresaEsperada, razonSocialEsperada, indiceOpcional, filasUsadasSet) {
  const filaNum = Number(numFilaSugerida);
  const rifRaw = String(rifEsperado || "").trim();
  const empRaw = String(empresaEsperada || "").trim();
  const razonRaw = String(razonSocialEsperada || "").trim();
  const tieneIdentificador = Boolean(rifRaw || empRaw || razonRaw);

  // Compatibilidad con llamadas legadas que solo envían { fila }
  if (!tieneIdentificador) {
    return (filaNum > 1 && filaNum <= datos.length) ? filaNum : -1;
  }

  const rifNorm = limpiarRifCruce(rifRaw);
  const empExact = normalizarTextoComparacion(empRaw);
  const razonExact = normalizarTextoComparacion(razonRaw);
  const empCruce = normalizarNombreEmpresaCruce(empRaw);
  const razonCruce = normalizarNombreEmpresaCruce(razonRaw);

  const nombreCoincideConFila = (filaArr) => {
    const fExact = normalizarTextoComparacion(filaArr[0]);
    const fCruce = normalizarNombreEmpresaCruce(filaArr[0]);
    if (!fExact && !fCruce) return false;
    return (
      (empExact && fExact === empExact) ||
      (razonExact && fExact === razonExact) ||
      (empCruce && fCruce === empCruce) ||
      (razonCruce && fCruce === razonCruce)
    );
  };

  // 1. Verificación rápida O(1) en la fila sugerida
  if (filaNum > 1 && filaNum <= datos.length && (!filasUsadasSet || !filasUsadasSet.has(filaNum))) {
    const filaActual = datos[filaNum - 1];
    const empActual = String(filaActual[0] || "").trim();
    const regActual = String(filaActual[6] || "").trim();

    if (!esFilaEncabezadoOVacia(empActual, regActual)) {
      const rifFila = limpiarRifCruce(filaActual[1]);

      if (rifNorm && rifFila) {
        // Ambos tienen RIF válido: deben coincidir exactamente
        if (rifFila === rifNorm) {
          // Si no se envió nombre o el nombre coincide (o es RIF único), confirmar en O(1)
          if ((!empExact && !razonExact) || nombreCoincideConFila(filaActual)) {
            return filaNum;
          }
          const listaRif = indiceOpcional ? indiceOpcional.mapaPorRif.get(rifNorm) : null;
          if (!listaRif || listaRif.length <= 1) {
            return filaNum;
          }
        }
      } else if (nombreCoincideConFila(filaActual)) {
        // Al menos uno no tiene RIF válido, pero el nombre/razón social coincide exactamente
        return filaNum;
      }
    }
  }

  // 2. Reubicación automática en memoria mediante índice O(1)
  const indice = indiceOpcional || construirIndiceFilasActivas(datos);
  const candidatosSet = new Set();
  const agregarCandidatos = (lista) => {
    if (!lista) return;
    for (let k = 0; k < lista.length; k++) {
      candidatosSet.add(lista[k]);
    }
  };

  if (rifNorm) {
    // Prioridad 1: Índice exacto rif_norm -> filaActual
    agregarCandidatos(indice.mapaPorRif.get(rifNorm));

    // Prioridad 2: Solo si no apareció por RIF, buscar en filas SIN RIF cargado (jamás pisar otro RIF distinto)
    if (candidatosSet.size === 0) {
      if (empExact) agregarCandidatos(indice.mapaSinRifPorNombre.get(empExact));
      if (razonExact) agregarCandidatos(indice.mapaSinRifPorNombre.get(razonExact));
      if (empCruce) agregarCandidatos(indice.mapaSinRifPorNombre.get(empCruce));
      if (razonCruce) agregarCandidatos(indice.mapaSinRifPorNombre.get(razonCruce));
    }
  } else {
    // El cliente reportado no tiene RIF válido: buscar por empresa_norm / razon_social_norm
    if (empExact) agregarCandidatos(indice.mapaTodosPorNombre.get(empExact));
    if (razonExact) agregarCandidatos(indice.mapaTodosPorNombre.get(razonExact));
    if (empCruce) agregarCandidatos(indice.mapaTodosPorNombre.get(empCruce));
    if (razonCruce) agregarCandidatos(indice.mapaTodosPorNombre.get(razonCruce));
  }

  if (candidatosSet.size === 0) return -1;

  const candidatos = Array.from(candidatosSet);
  const disponibles = filasUsadasSet ? candidatos.filter(f => !filasUsadasSet.has(f)) : candidatos;
  const pool = disponibles.length > 0 ? disponibles : candidatos;

  if (pool.length === 1) return pool[0];

  // Desempate si hay múltiples sucursales con mismo RIF o nombre: priorizar nombre exacto y menor distancia a filaNum
  const conNombre = (empExact || razonExact)
    ? pool.filter(f => nombreCoincideConFila(datos[f - 1]))
    : [];
  const finales = conNombre.length > 0 ? conNombre : pool;

  if (filaNum > 1) {
    finales.sort((a, b) => Math.abs(a - filaNum) - Math.abs(b - filaNum));
  }
  return finales[0];
}

/**
 * Sanitiza valores antes de setValues() masivo para evitar que teléfonos con "+58..." o comentarios
 * iniciados en "-" / "=" generen "#ERROR!" de fórmula o pierdan ceros a la izquierda ("0412...").
 */
function sanitizarCeldaSetValues(val) {
  if (val === null || val === undefined) return "";
  if (val instanceof Date) return val;
  if (typeof val === "number" || typeof val === "boolean") return val;
  const s = String(val);
  if (!s) return "";
  if (/^[=+\-@]/.test(s) || /^0\d+$/.test(s)) {
    return "'" + s;
  }
  return s;
}

function normalizarAnchoMatriz(matriz, numCols) {
  const salida = new Array(matriz.length);
  for (let i = 0; i < matriz.length; i++) {
    const filaOrig = matriz[i] || [];
    const filaNueva = new Array(numCols);
    for (let c = 0; c < numCols; c++) {
      filaNueva[c] = (i === 0)
        ? (filaOrig[c] !== undefined && filaOrig[c] !== null ? filaOrig[c] : "")
        : sanitizarCeldaSetValues(filaOrig[c]);
    }
    salida[i] = filaNueva;
  }
  return salida;
}

/**
 * Reescribe una hoja completa de forma atómica y ultrarrápida (< 1s incluso con 6,000 filas),
 * rompiendo celdas combinadas si existieran y limpiando/recortando filas sobrantes al final.
 */
function escribirMatrizCompactaEnHoja(sheet, matrizLimpiada, numCols) {
  if (!matrizLimpiada || matrizLimpiada.length === 0) return;

  const totalFilasNuevas = matrizLimpiada.length;
  if (sheet.getMaxColumns() < numCols) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), numCols - sheet.getMaxColumns());
  }
  if (sheet.getMaxRows() < totalFilasNuevas) {
    sheet.insertRowsAfter(sheet.getMaxRows(), totalFilasNuevas - sheet.getMaxColumns() < 0 ? totalFilasNuevas - sheet.getMaxRows() : totalFilasNuevas - sheet.getMaxRows());
  }

  try {
    sheet.getDataRange().breakApart();
  } catch (e) {}

  const ultimaFilaAntes = sheet.getLastRow();
  const matrizSegura = normalizarAnchoMatriz(matrizLimpiada, numCols);
  sheet.getRange(1, 1, totalFilasNuevas, numCols).setValues(matrizSegura);

  if (ultimaFilaAntes > totalFilasNuevas) {
    sheet.getRange(
      totalFilasNuevas + 1,
      1,
      ultimaFilaAntes - totalFilasNuevas,
      sheet.getMaxColumns()
    ).clearContent();
  }

  const filasCongeladas = sheet.getFrozenRows() || 1;
  const minFilasDejar = Math.max(totalFilasNuevas, filasCongeladas + 1);
  const maxFilasActual = sheet.getMaxRows();
  if (maxFilasActual > minFilasDejar) {
    try {
      sheet.deleteRows(minFilasDejar + 1, maxFilasActual - minFilasDejar);
    } catch (e) {}
  }
}

/**
 * Genera la clave canónica de identidad de un cliente para evitar duplicados en Historico_Bajas.
 */
function claveIdentidadCliente(empresa, rif) {
  const rifNorm = limpiarRifCruce(rif);
  if (rifNorm) return "RIF:" + rifNorm;
  const empNorm = normalizarNombreEmpresaCruce(empresa) || normalizarTextoComparacion(empresa);
  return empNorm ? ("EMP:" + empNorm) : "";
}

/**
 * Fusiona dos registros de 16 columnas de Historico_Bajas del mismo cliente,
 * preservando datos no vacíos previos y actualizando la traza más reciente.
 */
function fusionarFilasBaja16(filaPrevia, filaNueva) {
  const prev = (filaPrevia || []).slice(0, 16);
  while (prev.length < 16) prev.push("");
  const nuev = (filaNueva || []).slice(0, 16);
  while (nuev.length < 16) nuev.push("");

  const resultado = new Array(16);
  for (let c = 0; c < 16; c++) {
    const valNuevo = String(nuev[c] !== undefined && nuev[c] !== null ? nuev[c] : "").trim();
    const valPrevio = String(prev[c] !== undefined && prev[c] !== null ? prev[c] : "").trim();

    if (c === 9) {
      // Preservar comentario previo si el nuevo es "CLIENTE DESISTIDO" y antes había observación de agencia
      if (valNuevo.toUpperCase() === "CLIENTE DESISTIDO" && valPrevio && !valPrevio.toUpperCase().includes("DESISTIDO")) {
        resultado[c] = `CLIENTE DESISTIDO | ${valPrevio}`;
      } else {
        resultado[c] = valNuevo ? nuev[c] : prev[c];
      }
    } else {
      resultado[c] = valNuevo ? nuev[c] : prev[c];
    }
  }
  return resultado;
}

/**
 * Guarda o actualiza registros en Historico_Bajas garantizando CERO duplicados por RIF / Empresa.
 */
function guardarEnHistoricoBajasSinDuplicar(sheetBajas, filasValoresBajas) {
  if (!filasValoresBajas || filasValoresBajas.length === 0) {
    return { insertados: 0, actualizadosExistentes: 0 };
  }

  const datosBajas = sheetBajas.getDataRange().getValues();
  const mapaIndicePorClave = new Map();

  for (let j = 1; j < datosBajas.length; j++) {
    const clave = claveIdentidadCliente(datosBajas[j][0], datosBajas[j][1]);
    if (clave && !mapaIndicePorClave.has(clave)) {
      mapaIndicePorClave.set(clave, j);
    }
  }

  const nuevasUnicas = [];
  let huboFusionEnExistentes = false;
  let actualizadosExistentes = 0;

  for (let k = 0; k < filasValoresBajas.length; k++) {
    const fila16 = filasValoresBajas[k].slice(0, 16);
    while (fila16.length < 16) fila16.push("");

    const clave = claveIdentidadCliente(fila16[0], fila16[1]);
    if (clave && mapaIndicePorClave.has(clave)) {
      const idx = mapaIndicePorClave.get(clave);
      if (idx < datosBajas.length) {
        datosBajas[idx] = fusionarFilasBaja16(datosBajas[idx], fila16);
        huboFusionEnExistentes = true;
      } else {
        const idxNueva = idx - datosBajas.length;
        nuevasUnicas[idxNueva] = fusionarFilasBaja16(nuevasUnicas[idxNueva], fila16);
      }
      actualizadosExistentes++;
    } else {
      if (clave) {
        mapaIndicePorClave.set(clave, datosBajas.length + nuevasUnicas.length);
      }
      nuevasUnicas.push(fila16);
    }
  }

  if (huboFusionEnExistentes) {
    const matrizTotal = datosBajas.concat(nuevasUnicas);
    escribirMatrizCompactaEnHoja(sheetBajas, matrizTotal, 16);
  } else if (nuevasUnicas.length > 0) {
    const ultimaFila = sheetBajas.getLastRow();
    const filaDestinoFin = ultimaFila + nuevasUnicas.length;
    if (sheetBajas.getMaxRows() < filaDestinoFin) {
      sheetBajas.insertRowsAfter(sheetBajas.getMaxRows(), filaDestinoFin - sheetBajas.getMaxRows());
    }
    const bloqueSeguro = nuevasUnicas.map(f => f.map(sanitizarCeldaSetValues));
    sheetBajas.getRange(ultimaFila + 1, 1, bloqueSeguro.length, 16).setValues(bloqueSeguro);
  }

  return {
    insertados: nuevasUnicas.length,
    actualizadosExistentes: actualizadosExistentes
  };
}

/**
 * Elimina filas de forma segura:
 * - Si son <= 3 filas (ej. papelera individual), intenta borrado puntual rápido descombinando celdas.
 * - Si son > 3 filas (ej. Depurar Casos Listos o Bot Desistidos sobre 5,600+ filas) o si Google Sheets
 *   rechaza deleteRows por celdas combinadas, compacta la matriz en memoria en < 1 segundo sin timeouts.
 */
function eliminarFilasEnBloquesDescendentes(sheet, listaFilas, datosPreleidosOpcional) {
  if (!listaFilas || listaFilas.length === 0) return;

  const unicasOrdenadas = Array.from(new Set(listaFilas.map(Number).filter(n => n > 1)))
    .sort((a, b) => b - a);

  if (unicasOrdenadas.length === 0) return;

  if (unicasOrdenadas.length <= 3) {
    try {
      const filasCongeladas = sheet.getFrozenRows() || 1;
      const maxFilasActual = sheet.getMaxRows();
      if (maxFilasActual - filasCongeladas - unicasOrdenadas.length < 1) {
        sheet.insertRowAfter(maxFilasActual);
      }

      let i = 0;
      while (i < unicasOrdenadas.length) {
        let finBloque = unicasOrdenadas[i];
        let inicioBloque = finBloque;
        while (i + 1 < unicasOrdenadas.length && unicasOrdenadas[i + 1] === inicioBloque - 1) {
          inicioBloque = unicasOrdenadas[i + 1];
          i++;
        }
        const cantidad = finBloque - inicioBloque + 1;
        try {
          sheet.getRange(inicioBloque, 1, cantidad, sheet.getMaxColumns()).breakApart();
        } catch (e) {}
        sheet.deleteRows(inicioBloque, cantidad);
        i++;
      }
      return;
    } catch (errDeletePuntual) {
      // Si falló por celdas combinadas adyacentes o filtros, caer al compactador atómico en memoria
    }
  }

  const datosBase = datosPreleidosOpcional || sheet.getDataRange().getValues();
  const numCols = Math.max(15, (datosBase[0] || []).length);
  const setEliminar = new Set(unicasOrdenadas);
  const matrizFiltrada = [];

  for (let r = 0; r < datosBase.length; r++) {
    if (r === 0 || !setEliminar.has(r + 1)) {
      matrizFiltrada.push(datosBase[r]);
    }
  }

  escribirMatrizCompactaEnHoja(sheet, matrizFiltrada, numCols);
}

/**
 * ============================================================================
 * 3. LÓGICA DE ENDPOINTS API PARA CONEXIÓN EN LÍNEA V2 (HUBSP-BOT)
 * ============================================================================
 */

const ESTATUS_CANONICOS = [
  "Lista",
  "Gestión de Contacto",
  "Faltan Recaudos",
  "No Procede",
  "Ilocalizable"
];

function normalizarClaveSinAcentos(valor) {
  return String(valor || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();
}

function esFilaSinGestion(estatusRaw) {
  const norm = normalizarClaveSinAcentos(estatusRaw);
  if (!norm || norm === "--" || norm === "-") return true;
  if (norm === "SIN GESTION" || norm === "SIN GESTIONAR" || norm === "POR ASIGNAR") return true;
  if (norm.includes("SELECCIONE")) return true;
  return false;
}

/**
 * Normaliza Estatus de Gestión ignorando mayúsculas/acentos a uno de los 5 nombres canónicos:
 * "Lista", "Gestión de Contacto", "Faltan Recaudos", "No Procede", "Ilocalizable".
 * Devuelve "" si está sin gestión o no corresponde a ninguno de los 5 estatus canónicos.
 */
function obtenerEstatusCanonico(estatusRaw) {
  if (esFilaSinGestion(estatusRaw)) return "";
  const mapeado = mapearEstatusHubspotAPortal(estatusRaw);
  return ESTATUS_CANONICOS.indexOf(mapeado) !== -1 ? mapeado : "";
}

function tieneFueraDeZonaActivo(valorFdz, comentarios) {
  if (valorFdz === true || valorFdz === 1) return true;
  const fdzNorm = normalizarClaveSinAcentos(valorFdz);
  if (fdzNorm === "SI" || fdzNorm === "TRUE" || fdzNorm === "1" || fdzNorm === "X") {
    return true;
  }
  if (/\[FUERA DE ZONA\]/i.test(String(comentarios || ""))) {
    return true;
  }
  return false;
}

function esEstadoHubspotCerrado(estadoHubspotRaw) {
  const est = normalizarClaveSinAcentos(estadoHubspotRaw);
  if (!est || est === "--" || est === "POR ACTUALIZAR" || est === "POR ASIGNAR" || est === "PENDIENTE") {
    return false;
  }
  if (
    est.includes("ACTUALIZADO") ||
    est.includes("AVANZADO") ||
    est.includes("SINCRONIZADO") ||
    est.includes("NO EXISTE") ||
    est.includes("DESISTIDO")
  ) {
    return true;
  }
  return false;
}

/**
 * Regla inteligente de "Pendiente de Sincronizar" (Conexión en Línea v2):
 * a) Tiene uno de los 5 estatus canónicos Y Estado en HubSpot NO está cerrado, O BIEN
 * b) Tiene Fuera de Zona activo (SI, SÍ, TRUE, 1, X o [FUERA DE ZONA] en comentarios).
 */
function esFilaPendienteSincronizar(estatusCanonico, estadoHubspotRaw, fdzActivo) {
  if (fdzActivo) return true;
  if (estatusCanonico && !esEstadoHubspotCerrado(estadoHubspotRaw)) return true;
  return false;
}

function crearMapaEstatusVacio() {
  return {
    "Lista": 0,
    "Gestión de Contacto": 0,
    "Faltan Recaudos": 0,
    "No Procede": 0,
    "Ilocalizable": 0
  };
}

function apiObtenerFiltros() {
  const sheet = obtenerHojaBD();
  const datos = sheet.getDataRange().getValues();
  const mapaRegiones = {};
  let totalPendientes = 0;

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const empresa = String(fila[0] || "").trim();
    const region = String(fila[6] || "").trim();

    if (esFilaEncabezadoOVacia(empresa, region)) continue;

    if (!mapaRegiones[region]) {
      mapaRegiones[region] = {
        nombre: region,
        pendientes: 0,
        fuera_de_zona: 0,
        sin_gestion: 0,
        auditoria_total: 0,
        por_estatus: crearMapaEstatusVacio()
      };
    }

    const regStats = mapaRegiones[region];
    const estatusRaw = String(fila[7] || "").trim();
    const comentarios = String(fila[9] || "");
    const estadoHubspot = fila[10];
    const fdzActivo = tieneFueraDeZonaActivo(fila[12], comentarios);
    const sinGestion = esFilaSinGestion(estatusRaw);
    const estatusCanonico = sinGestion ? "" : obtenerEstatusCanonico(estatusRaw);
    const esPendiente = esFilaPendienteSincronizar(estatusCanonico, estadoHubspot, fdzActivo);

    regStats.auditoria_total++;
    if (fdzActivo) regStats.fuera_de_zona++;
    if (sinGestion) regStats.sin_gestion++;

    if (esPendiente) {
      regStats.pendientes++;
      totalPendientes++;
      if (estatusCanonico && regStats.por_estatus[estatusCanonico] !== undefined) {
        regStats.por_estatus[estatusCanonico]++;
      }
    }
  }

  const listaRegiones = Object.keys(mapaRegiones)
    .sort()
    .map(nombre => mapaRegiones[nombre]);

  return {
    status: "success",
    total_pendientes: totalPendientes,
    regiones: listaRegiones
  };
}

function apiObtenerLote(regionFiltro, estatusFiltro, estadoHubspotFiltro, modoLoteParam, soloFdzParam) {
  const sheet = obtenerHojaBD();
  const datos = sheet.getDataRange().getValues();
  const clientes = [];
  const tz = Session.getScriptTimeZone() || "America/Caracas";

  const regBuscada = normalizarClaveSinAcentos(regionFiltro);
  const estNorm = normalizarClaveSinAcentos(estatusFiltro);
  const modoNorm = normalizarClaveSinAcentos(modoLoteParam).toLowerCase();
  const hubNorm = normalizarClaveSinAcentos(estadoHubspotFiltro);
  const fdzParamNorm = normalizarClaveSinAcentos(soloFdzParam);
  const soloFdz = (fdzParamNorm === "1" || fdzParamNorm === "TRUE" || fdzParamNorm === "SI");

  let modoEfectivo = "pendientes";
  if (modoNorm === "sin_gestion" || modoNorm === "sin gestion" || estNorm === "SIN_GESTION" || estNorm === "SIN GESTION") {
    modoEfectivo = "sin_gestion";
  } else if (
    modoNorm === "auditoria_completa" ||
    modoNorm === "auditoria completa" ||
    estNorm === "AUDITORIA_COMPLETA" ||
    estNorm === "AUDITORIA COMPLETA" ||
    (!modoNorm && hubNorm === "TODOS")
  ) {
    modoEfectivo = "auditoria_completa";
  }

  const esFiltroEstatusEspecial = (
    !estNorm ||
    estNorm === "TODOS" ||
    estNorm === "TODAS" ||
    estNorm === "SIN_GESTION" ||
    estNorm === "SIN GESTION" ||
    estNorm === "AUDITORIA_COMPLETA" ||
    estNorm === "AUDITORIA COMPLETA"
  );
  const estCanonicoBuscado = esFiltroEstatusEspecial ? "" : obtenerEstatusCanonico(estatusFiltro);

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const empresa = String(fila[0] || "").trim();
    const region = String(fila[6] || "").trim();

    if (esFilaEncabezadoOVacia(empresa, region)) continue;
    if (regBuscada && regBuscada !== "TODAS" && regBuscada !== "TODOS" && normalizarClaveSinAcentos(region) !== regBuscada) {
      continue;
    }

    const estatusRaw = String(fila[7] || "").trim();
    const comentarios = String(fila[9] || "").trim();
    const estadoHubspot = String(fila[10] || "").trim();
    const fdzActivo = tieneFueraDeZonaActivo(fila[12], comentarios);
    const sinGestion = esFilaSinGestion(estatusRaw);
    const estatusCanonico = sinGestion ? "" : obtenerEstatusCanonico(estatusRaw);

    if (soloFdz) {
      if (!fdzActivo) continue;
      if (!esFiltroEstatusEspecial && (!estCanonicoBuscado || estatusCanonico !== estCanonicoBuscado)) continue;
    } else if (modoEfectivo === "sin_gestion") {
      if (!sinGestion) continue;
    } else if (modoEfectivo === "auditoria_completa") {
      if (!esFiltroEstatusEspecial && (!estCanonicoBuscado || estatusCanonico !== estCanonicoBuscado)) continue;
    } else {
      // modoEfectivo === "pendientes" (por defecto): regla inteligente del punto 1
      if (!esFilaPendienteSincronizar(estatusCanonico, estadoHubspot, fdzActivo)) continue;
      if (!esFiltroEstatusEspecial && (!estCanonicoBuscado || estatusCanonico !== estCanonicoBuscado)) continue;
    }

    clientes.push({
      fila: i + 1,
      empresa: empresa,
      razon_social: empresa,
      rif: String(fila[1] || "").trim(),
      estatus: estatusCanonico || (sinGestion ? "" : estatusRaw),
      fecha: formatearFechaRapidaInput(fila[8], tz),
      comentarios: comentarios,
      region: region,
      agencia: String(fila[5] || "").trim(),
      fueraDeZona: fdzActivo ? "SI" : "",
      estado_hubspot: estadoHubspot
    });
  }

  return {
    status: "success",
    total: clientes.length,
    clientes: clientes
  };
}

/**
 * Mapea cualquier variante de estatus proveniente de HubSpot o de la hoja al nombre canónico exacto
 * que utiliza el Portal Web (Lista, Gestión de Contacto, Faltan Recaudos, No Procede, Ilocalizable).
 */
function mapearEstatusHubspotAPortal(estatusRaw) {
  const raw = String(estatusRaw || "").trim();
  if (!raw) return "";

  const norm = raw
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ")
    .trim();

  if (
    !norm ||
    norm === "--" ||
    norm === "-" ||
    norm === "sin gestion" ||
    norm === "sin gestionar" ||
    norm === "por asignar" ||
    norm.includes("seleccione")
  ) {
    return "";
  }

  if (
    norm === "listo" ||
    norm === "lista" ||
    norm === "listos" ||
    norm === "listas" ||
    norm.includes("cuenta abierta") ||
    norm.includes("aperturada") ||
    norm.includes("planilla enviada") ||
    norm.includes("completad") ||
    norm.includes("cerrado ganado")
  ) {
    return "Lista";
  }

  if (norm.includes("recaudo") || norm.includes("documentacion pendiente") || norm.includes("documento")) {
    return "Faltan Recaudos";
  }

  if (
    norm.includes("gestion") ||
    norm.includes("apertura") ||
    norm.includes("contactad") ||
    norm.includes("en contacto") ||
    norm.includes("en proceso") ||
    norm.includes("seguimiento")
  ) {
    return "Gestión de Contacto";
  }

  if (
    norm.includes("no procede") ||
    norm.includes("no califica") ||
    norm.includes("rechazad") ||
    norm.includes("descartad") ||
    norm.includes("cerrado perdido")
  ) {
    return "No Procede";
  }

  if (
    norm.includes("ilocalizable") ||
    norm.includes("no localizable") ||
    norm.includes("no contesta") ||
    norm.includes("numero errado")
  ) {
    return "Ilocalizable";
  }

  return raw;
}

/**
 * Valida y convierte fechas provenientes de HubSpot (ej: "20/11/2026" o "2026-11-20")
 * al formato estándar YYYY-MM-DD de la hoja y del portal web.
 */
function normalizarFechaHubspotASheets(fechaRaw, tz) {
  if (!fechaRaw) return "";
  if (fechaRaw instanceof Date && !isNaN(fechaRaw.getTime())) {
    return Utilities.formatDate(fechaRaw, tz, "yyyy-MM-dd");
  }
  const s = String(fechaRaw).trim();
  if (!s || s === "--") return "";

  const mYMD = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (mYMD) {
    const yyyy = Number(mYMD[1]);
    const mm = Number(mYMD[2]);
    const dd = Number(mYMD[3]);
    if (yyyy >= 2000 && mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${String(yyyy)}-${String(mm).padStart(2, "0")}-${String(dd).padStart(2, "0")}`;
    }
  }

  const mDMY = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (mDMY) {
    const dd = Number(mDMY[1]);
    const mm = Number(mDMY[2]);
    const yyyy = Number(mDMY[3]);
    if (yyyy >= 2000 && mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${String(yyyy)}-${String(mm).padStart(2, "0")}-${String(dd).padStart(2, "0")}`;
    }
  }

  return "";
}

function apiReportarResultados(resultados) {
  if (!Array.isArray(resultados) || resultados.length === 0) {
    return {
      status: "success",
      mensaje: "Sin resultados por procesar",
      actualizados: 0,
      sincronizados_hubspot: 0,
      bajas_ejecutadas: 0,
      no_encontrados: 0
    };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = obtenerHojaBD();
    asegurarColumnas(sheet);
    const datos = sheet.getDataRange().getValues();
    const indiceFilas = construirIndiceFilasActivas(datos);
    const filasUsadasLote = new Set();
    const tz = Session.getScriptTimeZone() || "America/Caracas";
    const marcaTiempo = obtenerMarcaTemporalActual();
    const filasParaBaja = [];
    const filasValoresBajas = [];
    let actualizadosReales = 0;
    let sincronizadosDesdeHubspot = 0;
    let noEncontrados = 0;

    resultados.forEach(item => {
      if (!item || typeof item !== "object") return;

      const filaReal = resolverFilaSegura(
        datos,
        item.fila,
        item.rif,
        item.empresa || item.nombre,
        item.razon_social,
        indiceFilas,
        filasUsadasLote
      );
      if (filaReal <= 1 || filaReal > datos.length) {
        noEncontrados++;
        return;
      }
      filasUsadasLote.add(filaReal);

      // 1. Manejo de desmarcar_fuera_de_zona (si el bot reubicó o validó zona en HubSpot)
      if (Boolean(item.desmarcar_fuera_de_zona)) {
        sheet.getRange(filaReal, 13).setValue("");
        datos[filaReal - 1][12] = "";

        const comConTag = String(datos[filaReal - 1][9] || "");
        if (/\[FUERA DE ZONA\]/i.test(comConTag)) {
          const comLimpioFdz = comConTag.replace(/\[FUERA DE ZONA\]\s*/gi, "").trim();
          sheet.getRange(filaReal, 10).setValue(comLimpioFdz);
          datos[filaReal - 1][9] = comLimpioFdz;
        }
      }

      // 2. Sincronización Bidireccional (HubSpot -> Google Sheets) cuando HubSpot está más avanzado
      if (Boolean(item.actualizar_en_sheets)) {
        // 2.1 Estatus: actualizar solo si estatus_hubspot_real trae texto no vacío (si viene "", conservar actual)
        const rawEstatusSync = (item.estatus_hubspot_real !== undefined)
          ? String(item.estatus_hubspot_real || "").trim()
          : String(item.estatus_final || "").trim();
        const estatusSync = rawEstatusSync ? mapearEstatusHubspotAPortal(rawEstatusSync) : "";
        if (estatusSync) {
          sheet.getRange(filaReal, 8).setValue(estatusSync);
          datos[filaReal - 1][7] = estatusSync;
        }

        // 2.2 Agencia y Región desde HubSpot (Col 6 y Col 7) cuando actualizar_agencia_en_sheets === true
        if (Boolean(item.actualizar_agencia_en_sheets)) {
          const agenciaHubspot = String(item.agencia_hubspot || "").trim();
          if (agenciaHubspot) {
            sheet.getRange(filaReal, 6).setValue(agenciaHubspot);
            datos[filaReal - 1][5] = agenciaHubspot;

            const regionHubspot = String(item.region_hubspot || "").trim();
            if (regionHubspot) {
              sheet.getRange(filaReal, 7).setValue(regionHubspot);
              datos[filaReal - 1][6] = regionHubspot;
            }
          }
        }

        // 2.3 Rellenar Fecha Envío Planillas (Col 9) solo si está vacía y HubSpot envía una fecha válida
        const valorFechaActual = datos[filaReal - 1][8];
        const textoFechaActual = formatearFechaRapidaInput(valorFechaActual, tz) || String(valorFechaActual || "").trim();
        const celdaFechaVacia = (!textoFechaActual || textoFechaActual === "--");
        const fechaHubspotNormalizada = normalizarFechaHubspotASheets(item.fecha_hubspot, tz);

        if (celdaFechaVacia && fechaHubspotNormalizada) {
          sheet.getRange(filaReal, 9).setValue(fechaHubspotNormalizada);
          datos[filaReal - 1][8] = fechaHubspotNormalizada;
        }

        // 2.4 Notas Banco / Comentarios (Col 10): escribir si está vacía o si forzar_nota_hubspot === true
        const notaHubspot = String(item.nota_hubspot || "").trim();
        const comentarioActual = String(datos[filaReal - 1][9] || "").trim();
        const comentarioVacio = (comentarioActual === "" || comentarioActual === "--");
        if (notaHubspot && (comentarioVacio || Boolean(item.forzar_nota_hubspot))) {
          sheet.getRange(filaReal, 10).setValue(sanitizarTextoComentarioSheets(notaHubspot));
          datos[filaReal - 1][9] = notaHubspot;
        }

        // Registrar estado del bot en Col 11 y marca de tiempo en Col 12
        const estadoSync = "SINCRONIZADO DESDE HUBSPOT";
        sheet.getRange(filaReal, 11, 1, 2).setValues([[estadoSync, marcaTiempo]]);
        datos[filaReal - 1][10] = estadoSync;
        datos[filaReal - 1][11] = marcaTiempo;

        // Si nadie había gestionado la fila aún en el portal, dejar constancia en Gestionado Por (Col 15)
        if (!String(datos[filaReal - 1][14] || "").trim()) {
          sheet.getRange(filaReal, 15).setValue("Sync HubSpot");
          datos[filaReal - 1][14] = "Sync HubSpot";
        }

        sincronizadosDesdeHubspot++;
        actualizadosReales++;
      } else {
        // 3. Flujo estándar existente (ACTUALIZADO, NO EXISTE CLIENTE, YA ESTABA AVANZADO, etc.)
        const estadoHubspot = String(item.estado_hubspot || "ACTUALIZADO").trim();
        const estatusFinal = item.estatus_final
          ? mapearEstatusHubspotAPortal(item.estatus_final)
          : obtenerEstatusCanonico(datos[filaReal - 1][7]);

        sheet.getRange(filaReal, 11, 1, 2).setValues([[estadoHubspot, marcaTiempo]]);
        datos[filaReal - 1][10] = estadoHubspot;
        datos[filaReal - 1][11] = marcaTiempo;

        if (estatusFinal && estatusFinal !== String(datos[filaReal - 1][7] || "").trim()) {
          sheet.getRange(filaReal, 8).setValue(estatusFinal);
          datos[filaReal - 1][7] = estatusFinal;
        }

        actualizadosReales++;
      }

      // 4. Evaluación de baja automática (es_baja, No Procede o Ilocalizable)
      const estatusCanonFila = obtenerEstatusCanonico(datos[filaReal - 1][7]);
      const estatusEval = (estatusCanonFila || String(datos[filaReal - 1][7] || "").trim()).toLowerCase();
      const requiereBaja = Boolean(item.es_baja) || estatusEval === "no procede" || estatusEval === "ilocalizable";

      if (requiereBaja && !filasParaBaja.includes(filaReal)) {
        filasParaBaja.push(filaReal);
        filasValoresBajas.push(construirFilaBaja(datos[filaReal - 1], marcaTiempo, "Bot HubSpot"));
      }
    });

    if (filasValoresBajas.length > 0) {
      const sheetBajas = obtenerHojaBajas();
      guardarEnHistoricoBajasSinDuplicar(sheetBajas, filasValoresBajas);
      eliminarFilasEnBloquesDescendentes(sheet, filasParaBaja, datos);
    }

    SpreadsheetApp.flush();

    return {
      status: "success",
      mensaje: "Filas actualizadas, sincronizaciones y bajas procesadas correctamente",
      actualizados: actualizadosReales,
      sincronizados_hubspot: sincronizadosDesdeHubspot,
      bajas_ejecutadas: filasParaBaja.length,
      no_encontrados: noEncontrados
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Normaliza un RIF dejando únicamente letra + dígitos en mayúsculas (ej. "J123456789").
 * Devuelve "" si está vacío o es un texto marcador ("S/R", "N/A", "000000", etc.).
 */
function limpiarRifCruce(rifRaw) {
  const alnum = String(rifRaw || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
  if (!alnum || !/\d{5,}/.test(alnum) || /^[A-Z]?0+$/.test(alnum)) {
    return "";
  }
  return alnum;
}

/**
 * Normaliza nombres comerciales / razones sociales eliminando acentos, puntuación
 * y sufijos/prefijos societarios comunes (C.A., S.A., S.R.L., F.P., R.L., etc.).
 */
function normalizarNombreEmpresaCruce(nombreRaw) {
  let txt = String(nombreRaw || "").trim();
  if (!txt) return "";

  txt = txt
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/['’´`"“”]/g, "")
    .replace(/[.,;:\-_/\\()[\]{}]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  const patronPrefijo = /^(?:COMPANIA ANONIMA|SOCIEDAD ANONIMA|FIRMA PERSONAL|S R L|SRL|C A|CA|S A|SA|R L|RL|F P|FP)\s+/;
  const patronSufijo = /\s+(?:COMPANIA ANONIMA|SOCIEDAD ANONIMA|FIRMA PERSONAL|S R L|SRL|C A|CA|S A|SA|R L|RL|F P|FP)$/;

  let previo = "";
  while (txt && txt !== previo) {
    previo = txt;
    txt = txt.replace(patronPrefijo, "").replace(patronSufijo, "").trim();
  }

  return txt.length >= 2 ? txt : "";
}

/**
 * Cruza un listado externo de clientes desistidos contra TODA la base activa en Google Sheets,
 * marca "CLIENTE DESISTIDO" en Comentarios y Estado HubSpot, y los traslada a Historico_Bajas.
 */
function apiDesistirPorCruce(clientesDesistidos) {
  if (!Array.isArray(clientesDesistidos) || clientesDesistidos.length === 0) {
    return {
      status: "success",
      total_bajas_portal: 0,
      ids_encontrados: [],
      mensaje: "0 clientes desistidos movidos a Historico_Bajas"
    };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = obtenerHojaBD();
    asegurarColumnas(sheet);
    const datos = sheet.getDataRange().getValues();
    const marcaTiempo = obtenerMarcaTemporalActual();

    // Índices en memoria O(N) sobre TODAS las filas activas (sin filtrar por estatus ni HubSpot)
    const mapaPorRif = new Map();
    const mapaSinRifPorNombre = new Map();
    const mapaTodosPorNombre = new Map();

    const agregarAMapaLista = (mapa, clave, obj) => {
      if (!clave) return;
      let arr = mapa.get(clave);
      if (!arr) {
        arr = [];
        mapa.set(clave, arr);
      }
      arr.push(obj);
    };

    for (let i = 1; i < datos.length; i++) {
      const fila = datos[i];
      const empresa = String(fila[0] || "").trim();
      const region = String(fila[6] || "").trim();
      if (esFilaEncabezadoOVacia(empresa, region)) continue;

      const rifNorm = limpiarRifCruce(fila[1]);
      const empNorm = normalizarNombreEmpresaCruce(empresa);

      const regHoja = {
        numFila: i + 1,
        fila: fila,
        rifNorm: rifNorm,
        empNorm: empNorm
      };

      if (rifNorm) {
        agregarAMapaLista(mapaPorRif, rifNorm, regHoja);
      } else if (empNorm) {
        agregarAMapaLista(mapaSinRifPorNombre, empNorm, regHoja);
      }

      if (empNorm) {
        agregarAMapaLista(mapaTodosPorNombre, empNorm, regHoja);
      }
    }

    const idsEncontrados = [];
    const idsEncontradosSet = new Set();
    const filasMarcadasSet = new Set();
    const filasParaBaja = [];
    const filasValoresBajas = [];

    clientesDesistidos.forEach(item => {
      if (!item || typeof item !== "object") return;

      const rifExcel = limpiarRifCruce(item.rif);
      const nomExcel = normalizarNombreEmpresaCruce(item.nombre);
      const razonExcel = normalizarNombreEmpresaCruce(item.razon_social);

      const coincidencias = [];
      const agregarCoincidencias = (lista) => {
        if (!lista) return;
        for (let k = 0; k < lista.length; k++) {
          coincidencias.push(lista[k]);
        }
      };

      if (rifExcel) {
        // Prioridad 1 (Infalible): Coincidencia exacta de RIF normalizado
        agregarCoincidencias(mapaPorRif.get(rifExcel));

        // Prioridad 2 (Respaldo SOLO contra filas de la hoja que NO tienen RIF cargado;
        // si una fila tiene un RIF distinto, jamás hace match aunque el nombre se parezca)
        if (nomExcel) agregarCoincidencias(mapaSinRifPorNombre.get(nomExcel));
        if (razonExcel && razonExcel !== nomExcel) agregarCoincidencias(mapaSinRifPorNombre.get(razonExcel));
      } else {
        // El registro del Excel no trae RIF válido: respaldo por nombre/razón social normalizada
        if (nomExcel) agregarCoincidencias(mapaTodosPorNombre.get(nomExcel));
        if (razonExcel && razonExcel !== nomExcel) agregarCoincidencias(mapaTodosPorNombre.get(razonExcel));
      }

      if (coincidencias.length > 0) {
        if (item.id_excel !== undefined && item.id_excel !== null && !idsEncontradosSet.has(item.id_excel)) {
          idsEncontradosSet.add(item.id_excel);
          idsEncontrados.push(item.id_excel);
        }

        coincidencias.forEach(reg => {
          if (!filasMarcadasSet.has(reg.numFila)) {
            filasMarcadasSet.add(reg.numFila);
            filasParaBaja.push(reg.numFila);

            // Actualizar Comentarios (Col 10) y Estado HubSpot (Col 11) antes de archivar en Historico_Bajas
            const filaMod = reg.fila.slice();
            while (filaMod.length < 15) filaMod.push("");
            filaMod[9] = "CLIENTE DESISTIDO";
            filaMod[10] = "CLIENTE DESISTIDO";
            filaMod[11] = marcaTiempo;

            filasValoresBajas.push(construirFilaBaja(filaMod, marcaTiempo, "Bot Desistidos"));
          }
        });
      }
    });

    if (filasValoresBajas.length > 0) {
      const sheetBajas = obtenerHojaBajas();
      guardarEnHistoricoBajasSinDuplicar(sheetBajas, filasValoresBajas);
      eliminarFilasEnBloquesDescendentes(sheet, filasParaBaja, datos);
      SpreadsheetApp.flush();
    }

    const totalBajas = filasParaBaja.length;
    return {
      status: "success",
      total_bajas_portal: totalBajas,
      ids_encontrados: idsEncontrados,
      mensaje: `${totalBajas} clientes desistidos movidos a Historico_Bajas`
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * 4. FUNCIONES DE LA WEB APP (PORTAL VERCEL)
 * ============================================================================
 */

function obtenerPaqueteInicial(sesionGuardada) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetAgencias = ss.getSheetByName("Agencias");
  const catalogo = {};
  const diccionarioMaestro = [];

  if (sheetAgencias) {
    const datosAg = sheetAgencias.getDataRange().getValues();
    for (let i = 1; i < datosAg.length; i++) {
      const cod = String(datosAg[i][0] || "").trim();
      const nombreAgencia = String(datosAg[i][1] || "").trim();
      const region = String(datosAg[i][2] || "").trim();

      if (cod || nombreAgencia) {
        diccionarioMaestro.push({ cod: cod, nombre: nombreAgencia, region: region });
      }
      if (region && nombreAgencia) {
        if (!catalogo[region]) catalogo[region] = [];
        if (!catalogo[region].includes(nombreAgencia)) catalogo[region].push(nombreAgencia);
      }
    }
  }

  if (Object.keys(catalogo).length === 0) {
    const sheet = obtenerHojaBD();
    const datos = sheet.getDataRange().getValues();
    for (let i = 1; i < datos.length; i++) {
      const empresa = String(datos[i][0] || "").trim();
      const region = String(datos[i][6] || "").trim();
      const agencia = String(datos[i][5] || "").trim();
      if (esFilaEncabezadoOVacia(empresa, region)) continue;
      if (!catalogo[region]) catalogo[region] = [];
      if (agencia && !catalogo[region].includes(agencia)) catalogo[region].push(agencia);
    }
  }

  for (const reg in catalogo) {
    catalogo[reg].sort();
  }

  let clientes = null;
  let requierePinAdmin = false;

  if (sesionGuardada && sesionGuardada.modo === "ADMIN" && Array.isArray(sesionGuardada.regiones)) {
    if (verificarPinAdmin(sesionGuardada.pin)) {
      clientes = obtenerClientesAdmin(sesionGuardada.regiones, sesionGuardada.pin);
    } else {
      requierePinAdmin = true;
    }
  } else if (sesionGuardada && sesionGuardada.modo === "AGENCIA" && sesionGuardada.region && sesionGuardada.agencia) {
    clientes = obtenerClientes(sesionGuardada.region, sesionGuardada.agencia);
  }

  return {
    catalogo: catalogo,
    catalogoMaestro: diccionarioMaestro,
    clientes: clientes,
    requierePinAdmin: requierePinAdmin
  };
}

function mapearFilaAClienteWeb(fila, numFila, tz) {
  return {
    numFila: numFila,
    empresa: String(fila[0] || "").trim(),
    rif: String(fila[1] || "").trim(),
    contacto: String(fila[2] || "").trim(),
    telefono: String(fila[3] || "").trim(),
    email: String(fila[4] || "").trim(),
    agencia: String(fila[5] || "").trim(),
    region: String(fila[6] || "").trim(),
    estatus: String(fila[7] || "").trim(),
    fechaEnvio: formatearFechaRapidaInput(fila[8], tz),
    comentarios: String(fila[9] || "").trim(),
    estadoHubspot: String(fila[10] || "").trim(),
    fechaActualizacion: formatearFechaRapidaTexto(fila[11], tz),
    fueraDeZona: String(fila[12] || "").trim(),
    fechaGestionAgencia: formatearFechaRapidaTexto(fila[13], tz),
    gestionadoPor: String(fila[14] || "").trim()
  };
}

function obtenerClientes(regionFiltro, agenciaFiltro) {
  const sheet = obtenerHojaBD();
  const datos = sheet.getDataRange().getValues();
  const resultado = [];
  const tz = Session.getScriptTimeZone() || "America/Caracas";

  const pedirTodasRegiones = !regionFiltro || regionFiltro === "TODAS";
  const pedirTodasAgencias = !agenciaFiltro || agenciaFiltro === "TODAS";

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const empresa = String(fila[0] || "").trim();
    const region = String(fila[6] || "").trim();
    if (!empresa || esFilaEncabezadoOVacia(empresa, region)) continue;

    if (!pedirTodasRegiones && region !== regionFiltro) continue;
    const agencia = String(fila[5] || "").trim();
    if (!pedirTodasAgencias && agencia !== agenciaFiltro) continue;

    resultado.push(mapearFilaAClienteWeb(fila, i + 1, tz));
  }

  return resultado;
}

function obtenerClientesAdmin(regionesSeleccionadas, pinAdmin) {
  exigirPinAdmin(pinAdmin);

  const sheet = obtenerHojaBD();
  const datos = sheet.getDataRange().getValues();
  const resultado = [];
  const tz = Session.getScriptTimeZone() || "America/Caracas";
  const todas = !regionesSeleccionadas || regionesSeleccionadas.includes("TODAS");
  const setRegiones = todas ? null : new Set(regionesSeleccionadas);

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const empresa = String(fila[0] || "").trim();
    const region = String(fila[6] || "").trim();
    if (!empresa || esFilaEncabezadoOVacia(empresa, region)) continue;

    if (todas || setRegiones.has(region)) {
      resultado.push(mapearFilaAClienteWeb(fila, i + 1, tz));
    }
  }

  return resultado;
}

function sanitizarTextoComentarioSheets(val) {
  if (val === null || val === undefined) return "";
  const s = String(val);
  if (!s) return "";
  if (/^[=+\-@]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function coincideFilaGuardadoRapido(filaActual, item) {
  if (!filaActual) return false;
  const empresa = String(filaActual[0] || "").trim();
  const region = String(filaActual[6] || "").trim();
  if (esFilaEncabezadoOVacia(empresa, region)) return false;

  const rifNorm = limpiarRifCruce(item.rif);
  const rifFila = limpiarRifCruce(filaActual[1]);
  const empExact = normalizarTextoComparacion(item.empresa);
  const razonExact = normalizarTextoComparacion(item.razon_social);
  const empCruce = normalizarNombreEmpresaCruce(item.empresa);
  const razonCruce = normalizarNombreEmpresaCruce(item.razon_social);

  const fExact = normalizarTextoComparacion(empresa);
  const fCruce = normalizarNombreEmpresaCruce(empresa);
  const nombreCoincide = Boolean(
    (empExact && fExact === empExact) ||
    (razonExact && fExact === razonExact) ||
    (empCruce && fCruce === empCruce) ||
    (razonCruce && fCruce === razonCruce)
  );

  if (rifNorm && rifFila) {
    if (rifFila !== rifNorm) return false;
    return (!empExact && !razonExact) ? true : nombreCoincide;
  }
  if (!rifNorm && !rifFila) {
    return nombreCoincide;
  }
  return false;
}

function guardarCambios(cambios, usuarioAccion) {
  if (!Array.isArray(cambios) || cambios.length === 0) {
    return { exito: true, mensaje: "No se recibieron cambios para procesar." };
  }

  const gestorLimpio = limpiarNombrePersona(usuarioAccion);
  if (!gestorLimpio) {
    throw new Error("Debe indicar su Nombre y Apellido para registrar quién realizó la actualización.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = obtenerHojaBD();
    asegurarColumnas(sheet);
    const marcaTiempoGestion = obtenerMarcaTemporalActual();

    let guardados = 0;
    let marcadosHubspot = 0;
    const noEncontrados = [];

    const construirBloqueRow = (filaActual, item) => {
      const nuevaAgencia = item.agencia !== undefined ? item.agencia : String(filaActual[5] || "");
      const nuevaRegion = item.region !== undefined ? item.region : String(filaActual[6] || "");
      const nuevoEstatus = item.estatus !== undefined ? item.estatus : String(filaActual[7] || "");
      const nuevaFechaEnvio = item.fechaEnvio !== undefined ? item.fechaEnvio : filaActual[8];
      const nuevosComentariosRaw = item.comentarios !== undefined ? item.comentarios : String(filaActual[9] || "");
      const nuevosComentarios = sanitizarTextoComentarioSheets(nuevosComentariosRaw);
      const nuevoFueraZona = item.fueraDeZona !== undefined ? item.fueraDeZona : String(filaActual[12] || "");

      const tieneEstatusValido = esEstatusGestionadoValido(nuevoEstatus);
      const estadoHubspotActual = String(filaActual[10] || "").trim();
      const nuevoEstadoHubspot = tieneEstatusValido ? "POR ACTUALIZAR" : estadoHubspotActual;
      const fechaActualizacionBot = filaActual[11] || "";

      return {
        tieneEstatusValido: tieneEstatusValido,
        valores: [[
          nuevaAgencia,
          nuevaRegion,
          nuevoEstatus,
          nuevaFechaEnvio,
          nuevosComentarios,
          nuevoEstadoHubspot,
          fechaActualizacionBot,
          nuevoFueraZona,
          marcaTiempoGestion,
          gestorLimpio
        ]]
      };
    };

    // Ruta rápida O(1) para lotes pequeños (típico de Modo Agencia): evita leer las 5,100+ filas completas
    let resolucionRapidaExitosa = false;
    const ultimaFilaHoja = sheet.getLastRow();
    const filasRapidasLeidas = [];

    if (cambios.length <= 8 && ultimaFilaHoja > 1) {
      let todosCoinciden = true;
      const filasVistas = new Set();

      for (let k = 0; k < cambios.length; k++) {
        const item = cambios[k];
        const numFila = Number(item && item.numFila);
        if (!item || numFila <= 1 || numFila > ultimaFilaHoja || filasVistas.has(numFila)) {
          todosCoinciden = false;
          break;
        }
        const filaActual = sheet.getRange(numFila, 1, 1, 15).getValues()[0];
        if (!coincideFilaGuardadoRapido(filaActual, item)) {
          todosCoinciden = false;
          break;
        }
        filasVistas.add(numFila);
        filasRapidasLeidas.push({ numFila: numFila, filaActual: filaActual, item: item });
      }

      if (todosCoinciden && filasRapidasLeidas.length === cambios.length) {
        for (let k = 0; k < filasRapidasLeidas.length; k++) {
          const reg = filasRapidasLeidas[k];
          const resBloque = construirBloqueRow(reg.filaActual, reg.item);
          if (resBloque.tieneEstatusValido) marcadosHubspot++;
          sheet.getRange(reg.numFila, 6, 1, 10).setValues(resBloque.valores);
          guardados++;
        }
        resolucionRapidaExitosa = true;
      }
    }

    // Respaldo completo con reubicación automática si hubo desfase de filas o lote > 8
    if (!resolucionRapidaExitosa) {
      const datos = sheet.getDataRange().getValues();
      let indiceFilas = null;
      const filasUsadasSave = new Set();

      cambios.forEach(item => {
        if (!item) return;

        // Intentar verificación directa en datos[item.numFila - 1] antes de construir todo el índice
        let filaReal = -1;
        const numSug = Number(item.numFila);
        if (numSug > 1 && numSug <= datos.length && !filasUsadasSave.has(numSug)) {
          if (coincideFilaGuardadoRapido(datos[numSug - 1], item)) {
            filaReal = numSug;
          }
        }

        if (filaReal === -1) {
          if (!indiceFilas) indiceFilas = construirIndiceFilasActivas(datos);
          filaReal = resolverFilaSegura(
            datos,
            item.numFila,
            item.rif,
            item.empresa,
            item.razon_social,
            indiceFilas,
            filasUsadasSave
          );
        }

        if (filaReal <= 1 || filaReal > datos.length) {
          noEncontrados.push(item.empresa || item.rif || ("Fila " + item.numFila));
          return;
        }
        filasUsadasSave.add(filaReal);

        const resBloque = construirBloqueRow(datos[filaReal - 1], item);
        if (resBloque.tieneEstatusValido) marcadosHubspot++;
        sheet.getRange(filaReal, 6, 1, 10).setValues(resBloque.valores);
        guardados++;
      });
    }

    SpreadsheetApp.flush();

    let msg = `Se guardaron ${guardados} registro(s) por ${gestorLimpio}`;
    if (marcadosHubspot > 0) {
      msg += ` (${marcadosHubspot} marcado(s) POR ACTUALIZAR en HubSpot).`;
    } else {
      msg += ".";
    }
    if (noEncontrados.length > 0) {
      msg += ` Nota: ${noEncontrados.length} registro(s) ya habían sido dados de baja previamente (${noEncontrados.join(", ")}).`;
    }

    return {
      exito: true,
      mensaje: msg,
      fechaGestion: marcaTiempoGestion,
      gestionadoPor: gestorLimpio,
      guardados: guardados
    };
  } catch (error) {
    throw new Error("Error al guardar: " + error.message);
  } finally {
    lock.releaseLock();
  }
}

function eliminarClienteFila(numFila, nombreEmpresa, rifEmpresa, usuarioAccion, pinAdmin) {
  exigirPinAdmin(pinAdmin);
  const responsable = limpiarNombrePersona(usuarioAccion) || "Supervisor";

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = obtenerHojaBD();
    asegurarColumnas(sheet);
    const datos = sheet.getDataRange().getValues();
    const filaReal = resolverFilaSegura(datos, numFila, rifEmpresa, nombreEmpresa);

    if (filaReal <= 1 || filaReal > datos.length) {
      throw new Error("El cliente \"" + (nombreEmpresa || "") + "\" ya no se encuentra en la cartera activa (posiblemente ya fue archivado).");
    }

    const marcaBaja = obtenerMarcaTemporalActual();
    const sheetBajas = obtenerHojaBajas();
    const filaArchivada = construirFilaBaja(datos[filaReal - 1], marcaBaja, responsable);

    guardarEnHistoricoBajasSinDuplicar(sheetBajas, [filaArchivada]);
    eliminarFilasEnBloquesDescendentes(sheet, [filaReal], datos);
    SpreadsheetApp.flush();

    return {
      exito: true,
      mensaje: `Cliente "${nombreEmpresa || ""}" movido al histórico de bajas por ${responsable}.`
    };
  } catch (error) {
    throw new Error(error.message);
  } finally {
    lock.releaseLock();
  }
}

function depurarClientesListos(regionesSeleccionadas, usuarioAccion, pinAdmin) {
  exigirPinAdmin(pinAdmin);
  const responsable = limpiarNombrePersona(usuarioAccion) || "Supervisor";

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = obtenerHojaBD();
    asegurarColumnas(sheet);
    const sheetBajas = obtenerHojaBajas();
    const datos = sheet.getDataRange().getValues();
    const tz = Session.getScriptTimeZone() || "America/Caracas";
    const marcaTiempoBaja = obtenerMarcaTemporalActual();

    const todas = !regionesSeleccionadas || regionesSeleccionadas.includes("TODAS");
    const setRegiones = todas ? null : new Set(regionesSeleccionadas);

    const filasParaArchivar = [];

    for (let i = 1; i < datos.length; i++) {
      const fila = datos[i];
      const empresa = String(fila[0] || "").trim();
      const region = String(fila[6] || "").trim();
      if (!empresa || esFilaEncabezadoOVacia(empresa, region)) continue;

      if (!todas && !setRegiones.has(region)) continue;

      const estatus = String(fila[7] || "").trim().toLowerCase();
      const fechaEnvioStr = formatearFechaRapidaInput(fila[8], tz);
      const estadoHubspot = String(fila[10] || "").trim().toUpperCase();

      const esLista = estatus.includes("lista");
      const tieneFechaEnvio = Boolean(fechaEnvioStr && fechaEnvioStr !== "--");
      const esHubspotValido = estadoHubspot !== "POR ACTUALIZAR" && (
        estadoHubspot.includes("ACTUALIZADO") ||
        estadoHubspot.includes("AVANZADO") ||
        estadoHubspot.includes("SINCRONIZADO")
      );

      if (esLista && tieneFechaEnvio && esHubspotValido) {
        filasParaArchivar.push({
          numFila: i + 1,
          valores: construirFilaBaja(fila, marcaTiempoBaja, responsable)
        });
      }
    }

    if (filasParaArchivar.length === 0) {
      return {
        exito: true,
        archivados: 0,
        mensaje: "No se encontraron clientes que cumplan los criterios (Estatus: Lista, con fecha de planillas y procesados en HubSpot como ACTUALIZADO, REASIGNADO o AVANZADO)."
      };
    }

    // 1. Guardar en Historico_Bajas sin duplicar (16 columnas)
    const filasValores = filasParaArchivar.map(item => item.valores);
    const resBajas = guardarEnHistoricoBajasSinDuplicar(sheetBajas, filasValores);

    // 2. Compactar hoja activa en bloque en < 1 segundo (inmune a celdas combinadas y timeouts)
    const indicesEliminar = filasParaArchivar.map(item => item.numFila);
    eliminarFilasEnBloquesDescendentes(sheet, indicesEliminar, datos);

    SpreadsheetApp.flush();

    return {
      exito: true,
      archivados: filasParaArchivar.length,
      nuevosEnHistorico: resBajas.insertados,
      actualizadosEnHistorico: resBajas.actualizadosExistentes,
      mensaje: `Se depuraron y archivaron exitosamente ${filasParaArchivar.length} cliente(s) en Historico_Bajas (Ejecutado por: ${responsable}).`
    };
  } catch (error) {
    throw new Error("Error al depurar clientes: " + error.message);
  } finally {
    lock.releaseLock();
  }
}

function clasificarMotivoBaja(estatusRaw, estadoHubspotRaw, comentariosRaw, actorRaw) {
  const est = normalizarClaveSinAcentos(estatusRaw);
  const hs = normalizarClaveSinAcentos(estadoHubspotRaw);
  const com = normalizarClaveSinAcentos(comentariosRaw);
  const act = normalizarClaveSinAcentos(actorRaw);

  if (hs.includes("DESISTIDO") || com.includes("DESISTIDO") || act.includes("DESISTIDO")) {
    return "DESISTIDO";
  }
  if (est.includes("LISTA") || est === "LISTO") {
    return "LISTA_COMPLETADA";
  }
  if (est.includes("NO PROCEDE")) {
    return "NO_PROCEDE";
  }
  if (est.includes("ILOCALIZABLE")) {
    return "ILOCALIZABLE";
  }
  return "BAJA_MANUAL";
}

/**
 * Devuelve todos los registros de Historico_Bajas filtrados por las regiones del Supervisor,
 * ordenados del más reciente al más antiguo para consulta, búsqueda y auditoría.
 */
function obtenerHistoricoBajasAdmin(regionesSeleccionadas, pinAdmin) {
  exigirPinAdmin(pinAdmin);

  const sheetBajas = obtenerHojaBajas();
  const datosBajas = sheetBajas.getDataRange().getValues();
  const tz = Session.getScriptTimeZone() || "America/Caracas";
  const todas = !regionesSeleccionadas || regionesSeleccionadas.includes("TODAS");
  const setRegiones = todas ? null : new Set(regionesSeleccionadas);
  const resultado = [];

  for (let j = datosBajas.length - 1; j >= 1; j--) {
    const fb = datosBajas[j];
    const empresa = String(fb[0] || "").trim();
    const region = String(fb[6] || "").trim();
    if (!empresa || esFilaEncabezadoOVacia(empresa, region)) continue;
    if (!todas && region && !setRegiones.has(region)) continue;

    const estatus = String(fb[7] || "").trim();
    const comentarios = String(fb[9] || "").trim();
    const estadoHubspot = String(fb[10] || "").trim();
    const gestionadoPor = String(fb[15] || "").trim();

    resultado.push({
      numFilaBaja: j + 1,
      empresa: empresa,
      rif: String(fb[1] || "").trim(),
      contacto: String(fb[2] || "").trim(),
      telefono: String(fb[3] || "").trim(),
      email: String(fb[4] || "").trim(),
      agencia: String(fb[5] || "").trim(),
      region: region,
      estatus: estatus,
      fechaEnvio: formatearFechaRapidaInput(fb[8], tz),
      comentarios: comentarios,
      estadoHubspot: estadoHubspot,
      fechaActualizacion: formatearFechaRapidaTexto(fb[11], tz),
      fueraDeZona: String(fb[12] || "").trim(),
      fechaGestionAgencia: formatearFechaRapidaTexto(fb[13], tz),
      fechaBaja: formatearFechaRapidaTexto(fb[14], tz),
      gestionadoPor: gestionadoPor,
      motivoBaja: clasificarMotivoBaja(estatus, estadoHubspot, comentarios, gestionadoPor)
    });
  }

  return resultado;
}

/**
 * Restaura un cliente desde Historico_Bajas de vuelta a BD_ClientesCashea (solo Supervisor),
 * evitando duplicarlo si ya existía en la cartera activa.
 */
function restaurarClienteDesdeBajas(numFilaBaja, rifCliente, nombreEmpresa, usuarioAccion, pinAdmin) {
  exigirPinAdmin(pinAdmin);
  const responsable = limpiarNombrePersona(usuarioAccion) || "Supervisor";

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheetActiva = obtenerHojaBD();
    asegurarColumnas(sheetActiva);
    const sheetBajas = obtenerHojaBajas();

    const datosBajas = sheetBajas.getDataRange().getValues();
    const filaRealBaja = resolverFilaSegura(datosBajas, numFilaBaja, rifCliente, nombreEmpresa);
    if (filaRealBaja <= 1 || filaRealBaja > datosBajas.length) {
      throw new Error(`El registro "${nombreEmpresa || rifCliente || ""}" ya no se encuentra en Historico_Bajas.`);
    }

    const fb = datosBajas[filaRealBaja - 1];
    const empresa = String(fb[0] || "").trim();
    const rif = String(fb[1] || "").trim();
    const claveRestaurar = claveIdentidadCliente(empresa, rif);
    const ahora = obtenerMarcaTemporalActual();

    const datosActivos = sheetActiva.getDataRange().getValues();
    let yaExisteEnActiva = false;
    for (let i = 1; i < datosActivos.length; i++) {
      if (claveRestaurar && claveIdentidadCliente(datosActivos[i][0], datosActivos[i][1]) === claveRestaurar) {
        yaExisteEnActiva = true;
        break;
      }
    }

    if (!yaExisteEnActiva) {
      const estatusOrig = String(fb[7] || "").trim();
      let comentarioRestaurado = String(fb[9] || "").trim();
      if (comentarioRestaurado.toUpperCase() === "CLIENTE DESISTIDO") {
        comentarioRestaurado = `Restaurado desde Histórico por ${responsable}`;
      } else if (comentarioRestaurado.toUpperCase().startsWith("CLIENTE DESISTIDO | ")) {
        comentarioRestaurado = comentarioRestaurado.substring("CLIENTE DESISTIDO | ".length).trim();
      }

      let estadoHsRestaurado = String(fb[10] || "").trim();
      if (estadoHsRestaurado.toUpperCase().includes("DESISTIDO")) {
        estadoHsRestaurado = esEstatusGestionadoValido(estatusOrig) ? "POR ACTUALIZAR" : "";
      }

      const filaActiva15 = [
        empresa,
        rif,
        fb[2] || "",
        fb[3] || "",
        fb[4] || "",
        fb[5] || "",
        fb[6] || "",
        estatusOrig,
        fb[8] || "",
        comentarioRestaurado,
        estadoHsRestaurado,
        fb[11] || "",
        fb[12] || "",
        ahora,
        responsable
      ].map(sanitizarCeldaSetValues);

      sheetActiva.appendRow(filaActiva15);
    }

    eliminarFilasEnBloquesDescendentes(sheetBajas, [filaRealBaja], datosBajas);
    SpreadsheetApp.flush();

    return {
      exito: true,
      yaEstabaActivo: yaExisteEnActiva,
      mensaje: yaExisteEnActiva
        ? `El cliente "${empresa}" ya se encontraba en la Cartera Activa; se retiró el registro sobrante del histórico.`
        : `Cliente "${empresa}" restaurado exitosamente a la Cartera Activa por ${responsable}.`
    };
  } catch (error) {
    throw new Error("Error al restaurar cliente: " + error.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Sanea de forma atómica ambas hojas:
 * 1) Elimina duplicados en Historico_Bajas conservando toda la información útil y la fecha más reciente.
 * 2) Retira de BD_ClientesCashea cualquier cliente que ya figure dado de baja en Historico_Bajas
 *    (como los Listos o Desistidos cuyo borrado previo se interrumpió) más cualquier Lista elegible.
 */
function sanearBaseBajasYRezagados(usuarioAccion, pinAdmin) {
  exigirPinAdmin(pinAdmin);
  const responsable = limpiarNombrePersona(usuarioAccion) || "Supervisor";

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheetActiva = obtenerHojaBD();
    asegurarColumnas(sheetActiva);
    const sheetBajas = obtenerHojaBajas();
    const tz = Session.getScriptTimeZone() || "America/Caracas";
    const marcaTiempo = obtenerMarcaTemporalActual();

    const datosBajas = sheetBajas.getDataRange().getValues();
    const encabezadoBajas = (datosBajas[0] && datosBajas[0].length >= 16)
      ? datosBajas[0].slice(0, 16)
      : [
          "Nombre de la Empresa", "RIF", "Contacto", "Teléfono", "Email",
          "Agencia BNC", "Región BNC", "Estatus de Gestión", "Fecha Envío Planillas",
          "Comentarios u Observaciones", "Estado en HubSpot", "Fecha de Actualización",
          "Fuera de Zona", "Fecha Gestión Agencia", "Fecha de Baja / Archivo",
          "Gestionado / Archivado Por"
        ];

    const mapaBajasUnicas = new Map();
    const listaBajasUnicas = [];
    let duplicadosBajasEliminados = 0;

    for (let j = 1; j < datosBajas.length; j++) {
      const fb = datosBajas[j];
      const emp = String(fb[0] || "").trim();
      const reg = String(fb[6] || "").trim();
      if (!emp || esFilaEncabezadoOVacia(emp, reg)) continue;

      const fila16 = fb.slice(0, 16);
      while (fila16.length < 16) fila16.push("");

      const clave = claveIdentidadCliente(emp, fila16[1]);
      if (clave && mapaBajasUnicas.has(clave)) {
        const idxUnico = mapaBajasUnicas.get(clave);
        listaBajasUnicas[idxUnico] = fusionarFilasBaja16(listaBajasUnicas[idxUnico], fila16);
        duplicadosBajasEliminados++;
      } else {
        if (clave) mapaBajasUnicas.set(clave, listaBajasUnicas.length);
        listaBajasUnicas.push(fila16);
      }
    }

    const datosActivos = sheetActiva.getDataRange().getValues();
    const filasActivasConservar = [datosActivos[0]];
    let rezagadosRetirados = 0;
    let nuevosListosArchivados = 0;

    for (let i = 1; i < datosActivos.length; i++) {
      const fila = datosActivos[i];
      const emp = String(fila[0] || "").trim();
      const reg = String(fila[6] || "").trim();
      if (!emp || esFilaEncabezadoOVacia(emp, reg)) continue;

      const clave = claveIdentidadCliente(emp, fila[1]);

      if (clave && mapaBajasUnicas.has(clave)) {
        // Ya estaba en Historico_Bajas (rezagado por corte previo de deleteRows): enriquecer datos vacíos sin pisar motivo de baja
        const idxBaja = mapaBajasUnicas.get(clave);
        const bajaExistente = listaBajasUnicas[idxBaja];
        const respaldoDesdeActiva = construirFilaBaja(
          fila,
          bajaExistente[14] || marcaTiempo,
          bajaExistente[15] || responsable
        );
        // Preservar prioridad de los campos de baja ya registrados en Historico_Bajas
        listaBajasUnicas[idxBaja] = fusionarFilasBaja16(respaldoDesdeActiva, bajaExistente);
        rezagadosRetirados++;
        continue;
      }

      const estatus = String(fila[7] || "").trim().toLowerCase();
      const fechaEnvioStr = formatearFechaRapidaInput(fila[8], tz);
      const estadoHubspot = String(fila[10] || "").trim().toUpperCase();
      const esLista = estatus.includes("lista");
      const tieneFechaEnvio = Boolean(fechaEnvioStr && fechaEnvioStr !== "--");
      const esHubspotValido = estadoHubspot !== "POR ACTUALIZAR" && (
        estadoHubspot.includes("ACTUALIZADO") ||
        estadoHubspot.includes("AVANZADO") ||
        estadoHubspot.includes("SINCRONIZADO")
      );

      if (esLista && tieneFechaEnvio && esHubspotValido) {
        const nuevaBaja16 = construirFilaBaja(fila, marcaTiempo, responsable);
        if (clave) mapaBajasUnicas.set(clave, listaBajasUnicas.length);
        listaBajasUnicas.push(nuevaBaja16);
        nuevosListosArchivados++;
        continue;
      }

      filasActivasConservar.push(fila);
    }

    escribirMatrizCompactaEnHoja(sheetBajas, [encabezadoBajas].concat(listaBajasUnicas), 16);
    escribirMatrizCompactaEnHoja(sheetActiva, filasActivasConservar, 15);
    SpreadsheetApp.flush();

    return {
      exito: true,
      duplicadosBajasEliminados: duplicadosBajasEliminados,
      rezagadosActivaRetirados: rezagadosRetirados,
      nuevosListosArchivados: nuevosListosArchivados,
      totalActivaFinal: filasActivasConservar.length - 1,
      totalBajasUnicasFinal: listaBajasUnicas.length,
      mensaje: `Saneamiento completado: ${duplicadosBajasEliminados} duplicado(s) eliminado(s) en Historico_Bajas (${listaBajasUnicas.length} únicos) y ${rezagadosRetirados + nuevosListosArchivados} registro(s) retirado(s) de Cartera Activa (${filasActivasConservar.length - 1} activos restantes).`
    };
  } catch (error) {
    throw new Error("Error al sanear las hojas: " + error.message);
  } finally {
    lock.releaseLock();
  }
}

function agregarNuevoCliente(nuevo, usuarioAccion, pinAdmin) {
  exigirPinAdmin(pinAdmin);
  const responsable = limpiarNombrePersona(usuarioAccion) || "Supervisor";

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = obtenerHojaBD();
    asegurarColumnas(sheet);
    const datos = sheet.getDataRange().getValues();

    const empresaLimpia = String(nuevo.empresa || "").trim();
    const rifLimpio = String(nuevo.rif || "").trim().toUpperCase();
    const regionLimpia = String(nuevo.region || "").trim();
    const agenciaLimpia = String(nuevo.agencia || "").trim();

    if (!empresaLimpia || !rifLimpio || !regionLimpia || !agenciaLimpia) {
      throw new Error("Empresa, RIF, Región y Agencia son obligatorios.");
    }

    // Validar RIF duplicado en la cartera activa
    const rifComparar = normalizarRifComparacion(rifLimpio);
    if (rifComparar.length >= 5) {
      for (let i = 1; i < datos.length; i++) {
        if (normalizarRifComparacion(datos[i][1]) === rifComparar) {
          const empExistente = String(datos[i][0] || "").trim();
          const agExistente = String(datos[i][5] || "").trim();
          throw new Error(`Ya existe un cliente activo con el RIF ${rifLimpio} ("${empExistente}" asignado a ${agExistente}).`);
        }
      }
    }

    const tieneEstatus = esEstatusGestionadoValido(nuevo.estatus);
    const ahora = obtenerMarcaTemporalActual();

    const nuevaFila = [
      empresaLimpia,
      rifLimpio,
      String(nuevo.contacto || "").trim(),
      String(nuevo.telefono || "").trim(),
      String(nuevo.email || "").trim(),
      agenciaLimpia,
      regionLimpia,
      String(nuevo.estatus || "").trim(),
      String(nuevo.fechaEnvio || "").trim(),
      String(nuevo.comentarios || "NUEVO REGISTRO").trim(),
      tieneEstatus ? "POR ACTUALIZAR" : "",
      "",
      "",
      ahora,
      responsable
    ];

    sheet.appendRow(nuevaFila);
    SpreadsheetApp.flush();

    return {
      exito: true,
      mensaje: `Cliente "${empresaLimpia}" registrado satisfactoriamente por ${responsable}.`
    };
  } catch (error) {
    throw new Error(error.message);
  } finally {
    lock.releaseLock();
  }
}

function obtenerDatosExportacionCompleta(pinAdmin) {
  exigirPinAdmin(pinAdmin);

  const tz = Session.getScriptTimeZone() || "America/Caracas";
  const sheet = obtenerHojaBD();
  asegurarColumnas(sheet);
  const datos = sheet.getDataRange().getValues();

  const activa = [[
    "Nombre de la Empresa",
    "RIF",
    "Contacto",
    "Teléfono",
    "Email",
    "Agencia BNC",
    "Región BNC",
    "Estatus de Gestión",
    "Fecha Envío Planillas",
    "Comentarios u Observaciones",
    "Estado en HubSpot",
    "Fecha de Actualización",
    "Fuera de Zona",
    "Fecha Gestión Agencia",
    "Gestionado Por"
  ]];

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const empresa = String(fila[0] || "").trim();
    const region = String(fila[6] || "").trim();
    if (esFilaEncabezadoOVacia(empresa, region)) continue;

    activa.push([
      empresa,
      String(fila[1] || "").trim(),
      String(fila[2] || "").trim(),
      String(fila[3] || "").trim(),
      String(fila[4] || "").trim(),
      String(fila[5] || "").trim(),
      region,
      String(fila[7] || "").trim(),
      formatearFechaRapidaInput(fila[8], tz),
      String(fila[9] || "").trim(),
      String(fila[10] || "").trim(),
      formatearFechaRapidaTexto(fila[11], tz),
      String(fila[12] || "").trim(),
      formatearFechaRapidaTexto(fila[13], tz),
      String(fila[14] || "").trim()
    ]);
  }

  // Exportar también Historico_Bajas como segunda hoja del libro Excel
  const sheetBajas = obtenerHojaBajas();
  const datosBajas = sheetBajas.getDataRange().getValues();
  const bajas = [[
    "Nombre de la Empresa",
    "RIF",
    "Contacto",
    "Teléfono",
    "Email",
    "Agencia BNC",
    "Región BNC",
    "Estatus de Gestión",
    "Fecha Envío Planillas",
    "Comentarios u Observaciones",
    "Estado en HubSpot",
    "Fecha de Actualización",
    "Fuera de Zona",
    "Fecha Gestión Agencia",
    "Fecha de Baja / Archivo",
    "Gestionado / Archivado Por"
  ]];

  for (let j = 1; j < datosBajas.length; j++) {
    const fb = datosBajas[j];
    const empB = String(fb[0] || "").trim();
    if (!empB) continue;

    bajas.push([
      empB,
      String(fb[1] || "").trim(),
      String(fb[2] || "").trim(),
      String(fb[3] || "").trim(),
      String(fb[4] || "").trim(),
      String(fb[5] || "").trim(),
      String(fb[6] || "").trim(),
      String(fb[7] || "").trim(),
      formatearFechaRapidaInput(fb[8], tz),
      String(fb[9] || "").trim(),
      String(fb[10] || "").trim(),
      formatearFechaRapidaTexto(fb[11], tz),
      String(fb[12] || "").trim(),
      formatearFechaRapidaTexto(fb[13], tz),
      formatearFechaRapidaTexto(fb[14], tz),
      String(fb[15] || "").trim()
    ]);
  }

  return {
    activa: activa,
    bajas: bajas
  };
}

/**
 * ============================================================================
 * 5. UTILIDADES RÁPIDAS EN MEMORIA
 * ============================================================================
 */

function limpiarNombrePersona(nombre) {
  return String(nombre || "")
    .replace(/[<>"]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function normalizarRifComparacion(rif) {
  return String(rif || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
}

function normalizarTextoComparacion(txt) {
  return String(txt || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/\s+/g, " ")
    .trim();
}

function esFilaEncabezadoOVacia(empresa, region) {
  if (!empresa) return true;
  const empLower = empresa.toLowerCase();
  if (empLower === "empresa" || empLower === "nombre de la empresa" || empLower.startsWith("columna")) return true;
  const regLower = String(region || "").toLowerCase();
  if (regLower === "region" || regLower === "región" || regLower === "region bnc" || regLower === "región bnc") return true;
  return false;
}

function esEstatusGestionadoValido(estatus) {
  return !esFilaSinGestion(estatus);
}

function obtenerMarcaTemporalActual() {
  const tz = Session.getScriptTimeZone() || "America/Caracas";
  return Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm");
}

function formatearFechaRapidaInput(valorFecha, tz) {
  if (!valorFecha) return "";
  if (typeof valorFecha === "string") {
    const s = valorFecha.trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    // Soportar fechas pegadas como DD/MM/YYYY o DD-MM-YYYY en el Excel
    const mDMY = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
    if (mDMY) {
      const dd = mDMY[1].padStart(2, "0");
      const mm = mDMY[2].padStart(2, "0");
      const yyyy = mDMY[3];
      return `${yyyy}-${mm}-${dd}`;
    }
    return "";
  }
  if (valorFecha instanceof Date && !isNaN(valorFecha.getTime())) {
    return Utilities.formatDate(valorFecha, tz, "yyyy-MM-dd");
  }
  return "";
}

function formatearFechaRapidaTexto(valor, tz) {
  if (!valor) return "";
  if (typeof valor === "string") return valor.trim();
  if (valor instanceof Date && !isNaN(valor.getTime())) {
    return Utilities.formatDate(valor, tz, "dd/MM/yyyy HH:mm");
  }
  return String(valor).trim();
}
