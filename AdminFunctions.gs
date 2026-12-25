/** 
 * ADMIN FUNCTIONS
 * Funciones exclusivas para administradores del sistema
 */

/* ============================================
   VERIFICACIÓN DE PERMISOS
   ============================================ */

// Interpreta casillas / textos de la hoja: TRUE, "true", "Si", "Sí", "yes"
function esValorVerdadero_(v) {
  if (v === true) return true;
  const t = String(v).toLowerCase().trim().replace('í', 'i');
  return t === 'true' || t === 'si' || t === 'yes';
}

// Columna "Permitido" de Disponibilidad: vacío o cualquier otro valor cuenta como bloqueado
function estaPermitido_(v) {
  return v === 1 || String(v).trim() === '1' || esValorVerdadero_(v);
}

// Ejecuta fn con el bloqueo global del script (mismo que usa crearNuevaReserva)
// Reentrante: si esta petición ya lo tiene, no lo vuelve a pedir ni lo suelta antes de tiempo.
let LOCK_TOMADO_ = false;
function conLockScript_(fn) {
  if (LOCK_TOMADO_) return fn();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return { success: false, error: "El sistema está ocupado. Inténtalo de nuevo en unos segundos." };
  }
  LOCK_TOMADO_ = true;
  try {
    return fn();
  } finally {
    LOCK_TOMADO_ = false;
    // Los cambios deben estar en la hoja antes de dejar pasar a la siguiente petición
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}

/**
 * Sustituye el contenido de una tabla (sin la cabecera) en UNA escritura, rellenando con vacíos
 * las filas sobrantes. Antes se borraba y luego se escribía: un fallo entre medias perdía los datos.
 */
function reescribirTabla_(sheet, filas, numCols) {
  const total = Math.max(sheet.getLastRow() - 1, filas.length);
  if (total < 1) return;
  const faltan = total + 1 - sheet.getMaxRows();
  if (faltan > 0) sheet.insertRowsAfter(sheet.getMaxRows(), faltan);
  const datos = filas.map(f => f.map(textoSeguro_));
  while (datos.length < total) datos.push(new Array(numCols).fill(''));
  sheet.getRange(2, 1, total, numCols).setValues(datos);
}

function isUserAdmin() {
  if (ADMIN_POR_ENLACE_FIRMADO_) return true; // solo durante una aprobación desde enlace firmado
  const email = emailActual_();
  const authResult = checkUserAuthorization_(email);
  return authResult.isAdmin || false;
}



/* ============================================
   CARGA DE DATOS ADMIN (V9 - FIX FINAL DEFINITIVO)
   ============================================ */

function getAdminData() {
  try {
    const email = emailActual_();
    const authResult = checkUserAuthorization_(email);

    if (!authResult || !authResult.isAdmin) {
      return { success: false, error: "No tienes permisos de administrador." };
    }

    // Migración de ID_Solicitud_Recurrente: solo hasta que se complete una vez
    // (antes se leía toda la hoja Reservas en cada apertura del panel)
    try {
      const props = PropertiesService.getScriptProperties();
      if (props.getProperty('MIGRACION_ID_SOL_REC_OK') !== 'true') {
        const resMig = conLockScript_(() => migrarIdSolicitudRecurrente_());
        if (resMig && resMig.success) props.setProperty('MIGRACION_ID_SOL_REC_OK', 'true');
      }
    } catch (migErr) {
      Logger.log('⚠️ Error en migración (no crítico): ' + migErr.message);
    }

    const ss = getDB();

    // 1. RECURSOS
    const sheetRec = ss.getSheetByName(SHEETS.RECURSOS);
    let recursos = [];
    if (sheetRec && sheetRec.getLastRow() > 1) {
      const data = sheetRec.getRange(2, 1, sheetRec.getLastRow()-1, 8).getValues();
      recursos = data.map(r => ({
        id_recurso: String(r[0]).trim(),
        nombre: String(r[1]).trim(),
        tipo: String(r[2]).trim(),
        icono: String(r[3]).trim(),
        ubicacion: String(r[4]).trim(),
        capacidad: r[5],
        descripcion: String(r[6]).trim(),
        estado: String(r[7]).trim(),
      }));
    }

    // 2. TRAMOS
    const sheetTramos = ss.getSheetByName(SHEETS.TRAMOS);
    let tramos = [];
    if (sheetTramos && sheetTramos.getLastRow() > 1) {
      const data = sheetTramos.getRange(2, 1, sheetTramos.getLastRow()-1, 4).getDisplayValues();
      tramos = data.map(r => ({
        id_tramo: String(r[0]).trim(),
        Nombre_Tramo: String(r[1]).trim(),
        hora_inicio: String(r[2]).trim(), 
        hora_fin: String(r[3]).trim()
      }));
    }

    // 4. USUARIOS
    const sheetUsers = ss.getSheetByName(SHEETS.USUARIOS);
    let usuarios = [];
    if (sheetUsers && sheetUsers.getLastRow() > 1) {
      const dataUsers = sheetUsers.getRange(2, 1, sheetUsers.getLastRow() - 1, 4).getValues();
      usuarios = dataUsers.map(row => ({
        Nombre: String(row[0]).trim(), 
        Email: String(row[1]).trim(), 
        Activo: esValorVerdadero_(row[2]), // Boolean('FALSE') era true y reactivaba usuarios
        Admin: esValorVerdadero_(row[3])
      }));
    }

    // 5. RESERVAS (con soporte para id_solicitud_recurrente)
    const sheetReservas = ss.getSheetByName(SHEETS.RESERVAS);
    let reservas = [];
    if (sheetReservas && sheetReservas.getLastRow() > 1) {
      // Leer todas las columnas dinámicamente
      const lastCol = sheetReservas.getLastColumn();
      const headers = sheetReservas.getRange(1, 1, 1, lastCol).getValues()[0];
      const headerMap = {};
      headers.forEach((h, i) => { headerMap[h.toString().toLowerCase().trim()] = i; });

      const tz = Session.getScriptTimeZone();
      const dataReservas = sheetReservas.getRange(2, 1, sheetReservas.getLastRow() - 1, lastCol).getValues();
      reservas = dataReservas.map(row => {
        let fechaStr = '';
        const fechaCol = headerMap['fecha'] !== undefined ? headerMap['fecha'] : 3;
        try { fechaStr = formatearFecha_(new Date(row[fechaCol]), tz, 'yyyy-MM-dd'); } catch (e) { fechaStr = String(row[fechaCol]); }

        // Obtener id_solicitud_recurrente si existe
        const idSolRecCol = headerMap['id_solicitud_recurrente'];
        const idSolicitudRecurrente = idSolRecCol !== undefined ? String(row[idSolRecCol] || '').trim() : '';

        return {
          ID_Reserva: String(row[headerMap['id_reserva'] || 0]),
          ID_Recurso: String(row[headerMap['id_recurso'] || 1]).trim(),
          Email_Usuario: String(row[headerMap['email_usuario'] || 2]).trim(),
          Fecha: fechaStr,
          Curso: String(row[headerMap['curso'] || 4]),
          ID_Tramo: String(row[headerMap['id_tramo'] || 5]).trim(),
          Cantidad: Number(row[headerMap['cantidad'] || 6] || 1),
          Estado: String(row[headerMap['estado'] || 7]),
          Notas: String(row[headerMap['notas'] || 8] || ''),
          ID_Solicitud_Recurrente: idSolicitudRecurrente
        };
      });
    }

    // 6. CURSOS
    const sheetCursos = ss.getSheetByName(SHEETS.CURSOS);
    let cursosData = { cursos: [], modoVisualizacion: 'botones' };
    if (sheetCursos) {
      const modoViz = sheetCursos.getRange('D1').getValue();
      cursosData.modoVisualizacion = /^lista(do)?$/i.test(String(modoViz).trim()) ? 'lista' : 'botones';
      try {
        const dataC = sheetCursos.getRange(2, 1, sheetCursos.getLastRow()-1, 2).getValues(); // ✅ Solo 2 columnas
        cursosData.cursos = dataC.map(r => ({ etapa: String(r[0]), curso: String(r[1]) })); // ✅ Simple
      } catch(e) { cursosData.cursos = []; }
    }

    // 7. CONFIGURACIÓN (NUEVO BLOQUE ⚙️)
    // Buscamos la hoja por nombre 'CONFIG' (o usa SHEETS.CONFIG si la definiste en constantes)
    const sheetConfig = ss.getSheetByName('CONFIG'); 
    let configData = [];
    
    if (sheetConfig && sheetConfig.getLastRow() > 1) {
      // Leemos todo el rango de datos
      const dataConfig = sheetConfig.getDataRange().getValues();
      
      // Iteramos desde la fila 1 (índice 1) para saltar la cabecera
      for (let i = 1; i < dataConfig.length; i++) {
        // Columna A (0) es la CLAVE, Columna B (1) es el VALOR
        if (dataConfig[i][0]) {
          configData.push({
            clave: String(dataConfig[i][0]).trim(),
            valor: dataConfig[i][1] // No usamos String() aquí para respetar Booleans y Numbers
          });
        }
      }
    }

    return {
      success: true,
      recursos: recursos, 
      tramos: tramos, 
      usuarios: usuarios, 
      reservas: reservas, 
      cursos: cursosData.cursos,
      modoVisualizacion: cursosData.modoVisualizacion,
      config: configData // <--- ¡AQUÍ ENVIAMOS LA CONFIGURACIÓN AL FRONTEND!
    };

  } catch (e) { return { success: false, error: "Error getAdminData: " + e.toString() }; }
}

/* ===========================================
   GUARDADO TOTAL CURSOS (V3 - REEMPLAZO)
   =========================================== */
function saveAllCursos(data) {
  try {
    if (!isUserAdmin()) throw new Error("Permiso denegado");
    
    const ss = getDB();
    const sheet = ss.getSheetByName(SHEETS.CURSOS);
    
    return conLockScript_(() => {
      sheet.getRange('D1').setValue(data.modoVisualizacion || 'botones');
      reescribirTabla_(sheet, (data.cursos || []).map(c => [c.etapa || '', c.curso || '']), 2);
      purgarCache();
      return { success: true };
    });
    
  } catch (e) { return { success: false, error: e.toString() }; }
}


/* ===========================================
   GUARDADO TOTAL RECURSOS (BATCH) 📦
   =========================================== */
function saveBatchRecursos(recursos) {
  try {
    if (!isUserAdmin()) throw new Error("Permiso denegado");
    
    const ss = getDB();
    const sheet = ss.getSheetByName(SHEETS.RECURSOS);
    
    const ids = (recursos || []).map(r => String(r.id_recurso || '').trim());
    if (ids.some(id => !id) || new Set(ids).size !== ids.length) throw new Error("Hay recursos sin ID o con el ID repetido.");

    // La caché se purga aún con el lock: quien espera para reservar ya lee los datos nuevos
    return conLockScript_(() => {
      reescribirTabla_(sheet, (recursos || []).map(r => [
        r.id_recurso,            // A
        r.nombre || '',          // B
        r.tipo || 'Sala',        // C
        r.icono || '',           // D
        r.ubicacion || '',       // E
        r.capacidad || 1,        // F
        r.descripcion || '',     // G
        r.estado || 'Activo',    // H
      ]), 8);
      purgarCache();
      return { success: true };
    });
    
  } catch (e) { 
    return { success: false, error: "Error al guardar recursos: " + e.toString() }; 
  }
}

/* ===========================================
   GUARDADO TRAMOS CON EFECTO CASCADA 🌊
   Actualiza referencias en Disponibilidad
   =========================================== */
function saveBatchTramos(listaTramos) {
  try {
    if (!isUserAdmin()) throw new Error("Permiso denegado");
    
    const ss = getDB();
    const sheetTramos = ss.getSheetByName(SHEETS.TRAMOS);
    
    const ids = (listaTramos || []).map(t => String(t.id_tramo || '').trim());
    if (ids.some(id => !id) || new Set(ids).size !== ids.length) throw new Error("Hay tramos sin ID o con el ID repetido.");

    return conLockScript_(() => {
      // Si un tramo guardado cambia de ID, se actualiza en todas las hojas que lo usan
      const cambios = {};
      listaTramos.forEach(t => {
        const nuevo = String(t.id_tramo).trim();
        if (t._originalId && String(t._originalId).trim() !== nuevo) cambios[String(t._originalId).trim()] = nuevo;
      });
      // Un ID "antiguo" que sigue en uso por otro tramo no es un cambio de nombre: no se le quitan sus reservas
      const sinCambio = new Set(listaTramos.filter(t => t._originalId && String(t._originalId).trim() === String(t.id_tramo).trim())
        .map(t => String(t.id_tramo).trim()));
      Object.keys(cambios).forEach(id => { if (sinCambio.has(id)) delete cambios[id]; });
      if (Object.keys(cambios).length) renombrarTramos_(ss, cambios);
      reescribirTabla_(sheetTramos, listaTramos.map(t => [
        t.id_tramo, t.Nombre_Tramo || t.nombre, t.hora_inicio, t.hora_fin
      ]), 4);
      purgarCache();
      return { success: true, message: "Tramos guardados y referencias actualizadas." };
    });
    
  } catch (e) { return { success: false, error: e.toString() }; }
}

// Sustituye IDs de tramo en Disponibilidad, Reservas y SolicitudesRecurrentes. cambios: { idViejo: idNuevo }
function renombrarTramos_(ss, cambios) {
  const nuevoId = id => {
    const k = String(id).trim();
    return Object.prototype.hasOwnProperty.call(cambios, k) ? cambios[k] : id;
  };
  const enColumna = (sheet, col, convertir) => {
    const filas = sheet ? sheet.getLastRow() - 1 : 0;
    if (filas < 1 || col < 1) return;
    const rango = sheet.getRange(2, col, filas, 1);
    const antes = rango.getValues();
    const despues = antes.map(([v]) => [convertir(v)]);
    if (despues.some((f, i) => f[0] !== antes[i][0])) rango.setValues(despues);
  };

  enColumna(ss.getSheetByName(SHEETS.DISPONIBILIDAD), 3, nuevoId);

  const reservas = ss.getSheetByName(SHEETS.RESERVAS);
  if (reservas && reservas.getLastColumn() > 0) {
    const cabeceras = reservas.getRange(1, 1, 1, reservas.getLastColumn()).getValues()[0]
      .map(h => String(h).trim().toLowerCase());
    enColumna(reservas, cabeceras.indexOf('id_tramo') + 1, nuevoId);
  }

  const solicitudes = getOrCreateSheetSolicitudesRecurrentes();
  // Varios tramos se guardan como "T001;T002"
  enColumna(solicitudes, COLS_SOLICITUDES.ID_TRAMO + 1, v =>
    String(v).includes(';') ? String(v).split(';').map(nuevoId).join(';') : nuevoId(v));
  // "L:T001,M:T002" -> se cambia la parte del tramo
  enColumna(solicitudes, COLS_SOLICITUDES.DIAS_SEMANA + 1, v => String(v).split(',').map(par => {
    const k = par.indexOf(':');
    return k === -1 ? par : par.slice(0, k + 1) + nuevoId(par.slice(k + 1));
  }).join(','));
}

/* ===========================================
   GUARDADO MASIVO DISPONIBILIDAD (RESPETANDO ESTRUCTURA)
   =========================================== */
function normalizarDia_(valor) {
  const d = String(valor).trim();
  if (d.includes("Miercoles")) return "Miércoles";
  return ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"].find(n => d.includes(n)) || d;
}

function saveBatchDisponibilidadSinLock_(cambios) {
  const sheet = getDB().getSheetByName(SHEETS.DISPONIBILIDAD);
  const numFilas = sheet.getLastRow() - 1;
  const data = numFilas > 0 ? sheet.getRange(2, 1, numFilas, 6).getValues() : [];
  const clave = (recurso, dia, tramo) => String(recurso).trim() + "|" + normalizarDia_(dia) + "|" + String(tramo).trim();

  const indice = {};
  data.forEach((f, i) => { indice[clave(f[0], f[1], f[2])] = i; });

  const nuevas = [];
  let modificada = false;
  cambios.forEach(c => {
    const i = indice[clave(c.id_recurso, c.dia_semana, c.id_tramo)];
    const razon = textoSeguro_(c.razon_bloqueo || "");
    if (i !== undefined) {
      data[i][4] = c.permitido;
      data[i][5] = razon;
      modificada = true;
    } else {
      // Columna D (hora) vacía: la hora se toma de Tramos
      nuevas.push([c.id_recurso, c.dia_semana, c.id_tramo, "", c.permitido, razon]);
    }
  });

  // Columnas E:F en una sola escritura (antes, dos por celda de la matriz)
  if (modificada) sheet.getRange(2, 5, numFilas, 2).setValues(data.map(f => [f[4], textoSeguro_(f[5])]));
  anadirFilas_(sheet, nuevas);
}

/* ===========================================
   DETECTAR CONFLICTOS CON RECURRENCIAS AL CAMBIAR DISPONIBILIDAD
   =========================================== */

/**
 * Detecta si los cambios de disponibilidad afectan a recurrencias aprobadas
 * @param {Array} cambios - Lista de cambios [{id_recurso, dia_semana, id_tramo, permitido, ...}]
 * @returns {Object} - {tieneConflictos: boolean, afectados: Array}
 */
function detectarConflictosDisponibilidad_(cambios) {
  try {
    // Filtrar solo los cambios que BLOQUEAN (de Sí a No)
    const bloqueos = cambios.filter(c =>
      c.permitido === 'No' || c.permitido === false || c.permitido === 'FALSE'
    );

    if (bloqueos.length === 0) {
      return { tieneConflictos: false, afectados: [] };
    }

    // Obtener recurrencias aprobadas
    const sheetRecurrentes = getOrCreateSheetSolicitudesRecurrentes();
    const data = sheetRecurrentes.getDataRange().getValues();

    if (data.length <= 1) {
      return { tieneConflictos: false, afectados: [] };
    }

    // Mapeo de días: nombre completo -> letra
    const diaALetra = {
      'Lunes': 'L', 'Martes': 'M', 'Miércoles': 'X', 'Miercoles': 'X',
      'Jueves': 'J', 'Viernes': 'V'
    };

    const afectados = [];
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);

    // Revisar cada recurrencia aprobada
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const estado = String(row[COLS_SOLICITUDES.ESTADO] || '').toLowerCase();

      if (estado !== 'aprobada') continue;

      const idRecurso = String(row[COLS_SOLICITUDES.ID_RECURSO] || '').trim();
      const diasSemana = String(row[COLS_SOLICITUDES.DIAS_SEMANA] || '');
      const emailUsuario = row[COLS_SOLICITUDES.EMAIL_USUARIO] || '';
      const nombreUsuario = row[COLS_SOLICITUDES.NOMBRE_USUARIO] || emailUsuario;
      const nombreRecurso = row[COLS_SOLICITUDES.NOMBRE_RECURSO] || idRecurso;
      const fechaFin = row[COLS_SOLICITUDES.FECHA_FIN];

      // Verificar que la recurrencia siga activa
      if (fechaFin) {
        const fechaFinDate = new Date(fechaFin);
        if (fechaFinDate < hoy) continue; // Ya terminó
      }

      // Parsear días:tramos del formato "L:T001,M:T002,X:T003"
      const tramosRecurrencia = [];
      diasSemana.split(',').forEach(entry => {
        // Formato antiguo ("L,M"): el tramo está en su propia columna
        const [dia, tramo = String(row[COLS_SOLICITUDES.ID_TRAMO] || '')] = entry.trim().split(':');
        if (dia && tramo) {
          tramosRecurrencia.push({ dia: dia.trim(), tramo: tramo.trim() });
        }
      });

      // Verificar cada bloqueo contra esta recurrencia
      for (const bloqueo of bloqueos) {
        if (String(bloqueo.id_recurso).trim() !== idRecurso) continue;

        const letraDia = diaALetra[bloqueo.dia_semana] || bloqueo.dia_semana;
        const idTramo = String(bloqueo.id_tramo).trim();

        // Buscar si este día:tramo está en la recurrencia
        const afectado = tramosRecurrencia.find(t =>
          t.dia === letraDia && t.tramo === idTramo
        );

        if (afectado) {
          afectados.push({
            id_solicitud: row[COLS_SOLICITUDES.ID_SOLICITUD],
            id_recurso: idRecurso,
            email_usuario: emailUsuario,
            nombre_usuario: nombreUsuario,
            nombre_recurso: nombreRecurso,
            dia_semana: bloqueo.dia_semana,
            id_tramo: idTramo,
            dia_letra: letraDia
          });
        }
      }
    }

    return {
      tieneConflictos: afectados.length > 0,
      afectados: afectados
    };

  } catch (e) {
    Logger.log('Error en detectarConflictosDisponibilidad: ' + e.message);
    return { tieneConflictos: false, afectados: [], error: e.message };
  }
}

/**
 * Guarda disponibilidad con opción de forzar (cancela recurrencias afectadas)
 * @param {Array} cambios - Lista de cambios de disponibilidad
 * @param {boolean} forzar - Si true, cancela los tramos afectados de las recurrencias
 * @returns {Object}
 */
function saveBatchDisponibilidadConValidacion(cambios, forzar = false) {
  try {
    if (!isUserAdmin()) throw new Error("Permiso denegado");

    // Comprobar, cancelar y guardar en un mismo bloqueo; los emails, después de soltarlo
    const res = conLockScript_(() => guardarDisponibilidadSinLock_(cambios, forzar));
    (res.avisos || []).forEach(enviarNotificacionCancelacionDisponibilidad_);
    delete res.avisos;
    return res;

  } catch (e) {
    Logger.log('Error en saveBatchDisponibilidadConValidacion: ' + e.message);
    return { success: false, error: e.message };
  }
}

function guardarDisponibilidadSinLock_(cambios, forzar) {
    const conflictos = detectarConflictosDisponibilidad_(cambios);
    // Sin poder comprobar las recurrencias no se guarda: quedarían reservas en un tramo bloqueado
    if (conflictos.error) return { success: false, error: conflictos.error };

    if (conflictos.tieneConflictos && !forzar) {
      // Hay conflictos y no se fuerza: devolver para confirmación
      return {
        success: false,
        requiereConfirmacion: true,
        afectados: conflictos.afectados
      };
    }

    let avisos = [];
    let eliminadas = []; // para que el panel actualice sus reservas sin volver a cargarlas
    if (conflictos.tieneConflictos) {
      const cancelaciones = procesarCancelacionesPorDisponibilidad_(conflictos.afectados);
      if (!cancelaciones.success) return cancelaciones;
      avisos = cancelaciones.avisos;
      const porId = {};
      conflictos.afectados.forEach(a => { (porId[a.id_solicitud] = porId[a.id_solicitud] || []).push(`${a.dia_letra}:${a.id_tramo}`); });
      eliminadas = Object.keys(porId).map(id => ({ id: id, tramos: porId[id] }));
    }

    saveBatchDisponibilidadSinLock_(cambios);
    purgarCache();
    return { success: true, avisos: avisos, eliminadas: eliminadas };
}

/**
 * Procesa las cancelaciones de tramos en recurrencias afectadas
 * @param {Array} afectados - Lista de tramos afectados
 * @returns {Object}
 */
function procesarCancelacionesPorDisponibilidad_(afectados) {
  try {
    const sheetRecurrentes = getOrCreateSheetSolicitudesRecurrentes();
    const data = sheetRecurrentes.getDataRange().getValues();

    // Agrupar afectados por solicitud
    const porSolicitud = {};
    afectados.forEach(a => {
      if (!porSolicitud[a.id_solicitud]) {
        porSolicitud[a.id_solicitud] = {
          email: a.email_usuario,
          nombre: a.nombre_usuario,
          recurso: a.nombre_recurso,
          tramosAfectados: []
        };
      }
      porSolicitud[a.id_solicitud].tramosAfectados.push({
        dia: a.dia_semana,
        dia_letra: a.dia_letra,
        tramo: a.id_tramo
      });
    });

    const avisos = [];
    // Procesar cada solicitud afectada
    for (let i = 1; i < data.length; i++) {
      const idSolicitud = data[i][COLS_SOLICITUDES.ID_SOLICITUD];

      if (!porSolicitud[idSolicitud]) continue;

      const diasActuales = String(data[i][COLS_SOLICITUDES.DIAS_SEMANA] || '');
      const tramosAfectados = porSolicitud[idSolicitud].tramosAfectados;

      // Eliminar los tramos afectados
      const tramosList = diasActuales.split(',').map(e => e.trim()).filter(e => e);
      const tramosRestantes = tramosList.filter(entry => {
        const [dia, tramo = String(data[i][COLS_SOLICITUDES.ID_TRAMO] || '')] = entry.split(':');
        // Mantener si NO está en los afectados
        return !tramosAfectados.some(t => t.dia_letra === dia && t.tramo === tramo);
      });

      const fila = i + 1;

      if (tramosRestantes.length === 0) {
        // Sin tramos restantes: marcar como cancelada
        sheetRecurrentes.getRange(fila, COLS_SOLICITUDES.ESTADO + 1).setValue('Cancelada');
        sheetRecurrentes.getRange(fila, COLS_SOLICITUDES.NOTAS_ADMIN + 1).setValue(
          'Cancelada automáticamente por cambio de disponibilidad del recurso'
        );
      } else {
        // Actualizar con los tramos restantes
        sheetRecurrentes.getRange(fila, COLS_SOLICITUDES.DIAS_SEMANA + 1).setValue(tramosRestantes.join(','));

        // Añadir nota
        const notaActual = data[i][COLS_SOLICITUDES.NOTAS_ADMIN] || '';
        const nuevaNota = notaActual + (notaActual ? '\n' : '') +
          `Tramos cancelados por disponibilidad: ${tramosAfectados.map(t => t.dia_letra + ':' + t.tramo).join(', ')}`;
        sheetRecurrentes.getRange(fila, COLS_SOLICITUDES.NOTAS_ADMIN + 1).setValue(nuevaNota);
      }

      avisos.push(porSolicitud[idSolicitud]);
    }

    // También cancelar las reservas individuales futuras de esos tramos
    cancelarReservasFuturasPorDisponibilidad_(afectados);

    return { success: true, avisos: avisos };

  } catch (e) {
    Logger.log('Error en procesarCancelacionesPorDisponibilidad_: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * Cancela reservas futuras individuales afectadas por cambio de disponibilidad
 */
function cancelarReservasFuturasPorDisponibilidad_(afectados) {
    const ss = getDB();
    const sheetReservas = ss.getSheetByName(SHEETS.RESERVAS);
    if (!sheetReservas) return;

    const data = sheetReservas.getDataRange().getValues();
    const headers = data[0].map(h => String(h).toLowerCase().trim());

    const colIdRecurso = headers.indexOf('id_recurso');
    const colFecha = headers.indexOf('fecha');
    const colIdTramo = headers.indexOf('id_tramo');
    const colEstado = headers.indexOf('estado');
    // La columna 'tipo_reserva' no existe en Reservas: se identifica la recurrencia por su ID
    const colIdSolRec = headers.indexOf('id_solicitud_recurrente');

    if (colIdRecurso < 0 || colFecha < 0 || colIdTramo < 0 || colEstado < 0 || colIdSolRec < 0) return;

    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);

    // Mapeo de día de semana JS a letra
    const jsToLetra = { 0: 'D', 1: 'L', 2: 'M', 3: 'X', 4: 'J', 5: 'V', 6: 'S' };

    const celdas = [];
    for (let i = data.length - 1; i >= 1; i--) {
      const row = data[i];
      const estado = String(row[colEstado] || '').toLowerCase().trim();

      // Aceptar tanto 'activa' como 'confirmada'
      if (estado !== 'activa' && estado !== 'confirmada') continue;

      const idSolRec = String(row[colIdSolRec] || '').trim();
      if (!idSolRec) continue; // Solo reservas generadas por una recurrencia

      const fechaReserva = new Date(row[colFecha]);
      if (isNaN(fechaReserva.getTime())) continue;
      if (fechaReserva < hoy) continue;

      const idRecurso = String(row[colIdRecurso]).trim();
      const idTramo = String(row[colIdTramo]).trim();
      const diaSemana = jsToLetra[fechaReserva.getDay()];

      // Verificar si está afectada (debe coincidir recurso, día Y tramo)
      const esAfectada = afectados.some(a =>
        String(a.id_solicitud || '').trim() === idSolRec &&
        String(a.id_recurso || '').trim() === idRecurso &&
        a.dia_letra === diaSemana &&
        String(a.id_tramo).trim() === idTramo
      );

      if (esAfectada) {
        celdas.push(sheetReservas.getRange(i + 1, colEstado + 1).getA1Notation());
      }
    }

    // Una sola llamada para todas las celdas
    if (celdas.length) sheetReservas.getRangeList(celdas).setValue('Cancelada');
}

/**
 * Envía notificación al usuario sobre cancelación por disponibilidad
 */
function enviarNotificacionCancelacionDisponibilidad_(info) {
  try {
    const email = info.email;
    const nombre = info.nombre || email;
    const recurso = info.recurso;
    const tramos = info.tramosAfectados;

    const tramosTexto = tramos.map(t => `${t.dia} (${obtenerNombresTramos_([t.tramo])[0]})`).join(', ');

    const asunto = `[Reservas] Cambio en tu reserva recurrente de ${recurso}`;

    const cuerpo = `
Hola ${nombre},

Te informamos que el administrador ha modificado la disponibilidad del recurso "${recurso}".

Como consecuencia, los siguientes tramos de tu reserva recurrente han sido cancelados:
${tramosTexto}

Las reservas futuras de esos tramos ya no están activas.

Si tienes alguna duda, contacta con el administrador.

Saludos,
Sistema de Reservas
    `.trim();

    MailApp.sendEmail({
      to: email,
      subject: asunto,
      body: cuerpo
    });

    Logger.log(`Email enviado a ${email} sobre cancelación de tramos`);

  } catch (e) {
    Logger.log('Error enviando email de cancelación: ' + e.message);
  }
}

/* ===========================================
   GUARDADO DE USUARIOS (Batch Save)
   =========================================== */
// emailsConocidos: los usuarios que el panel tenía cargados. Los que estén en la hoja y no ahí se han
// dado de alta mientras tanto (p. ej. aprobados por email) y se conservan.
function saveBatchUsuarios(usuariosList, emailsConocidos) {
  try {
    if (!isUserAdmin()) throw new Error("Permiso denegado");
    
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
    var ss = getDB();
    var sheet = ss.getSheetByName(SHEETS.USUARIOS);
    var lastRow = sheet.getLastRow();

    // Conservar la Especialidad (columna E) de cada usuario por su email:
    // antes solo se reescribían A-D y la columna E quedaba desplazada al borrar usuarios.
    var especialidadPorEmail = {};
    var conocidos = Array.isArray(emailsConocidos) ? emailsConocidos.map(function (e) { return String(e).toLowerCase().trim(); }) : null;
    var enviados = usuariosList.map(function (u) { return String(u.Email || u.Email_Usuario || '').toLowerCase().trim(); });
    var altasNuevas = [];
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 5).getValues().forEach(function (r) {
        var em = String(r[1]).toLowerCase().trim();
        if (em) especialidadPorEmail[em] = r[4];
        if (em && conocidos && conocidos.indexOf(em) === -1 && enviados.indexOf(em) === -1) altasNuevas.push(r);
      });
    }
    
    var dataToSave = [];
    
    for (var i = 0; i < usuariosList.length; i++) {
      var u = usuariosList[i];
      var email = String(u.Email || u.Email_Usuario || '').trim();
      
      dataToSave.push([
        u.Nombre || u.Nombre_Completo,          // Columna A: Nombre
        email,                                  // Columna B: Email
        esValorVerdadero_(u.Activo),            // Columna C: Activo
        esValorVerdadero_(u.Admin),             // Columna D: Admin
        especialidadPorEmail[email.toLowerCase()] || '' // Columna E: Especialidad
      ]);
    }
    
    dataToSave = dataToSave.concat(altasNuevas);
    if (!dataToSave.some(function (f) { return f[2] === true && f[3] === true; })) {
      throw new Error("Debe quedar al menos un administrador activo.");
    }
    reescribirTabla_(sheet, dataToSave, 5);
    purgarCache();
    } finally {
      lock.releaseLock();
    }
    
    return { success: true, message: "Usuarios actualizados correctamente" };
    
  } catch (e) {
    return { success: false, error: "Error: " + e.toString() };
  }
}

/* ==========================================================
   CANCELAR RESERVA (CON CRUCE DE DATOS Y NOMBRES REALES 🕵️‍♂️)
   ========================================================== */
function adminCancelarReserva(idReserva) {
  try {
    if (!isUserAdmin()) throw new Error("Permiso denegado");

    // Buscar y borrar la fila con el lock; el correo (lento) se envía después
    const res = conLockScript_(() => {
      const sheet = getDB().getSheetByName(SHEETS.RESERVAS);
      const data = sheet.getDataRange().getValues();
      const i = data.findIndex((f, n) => n > 0 && String(f[0]) === String(idReserva));
      if (i < 1) return { success: false, error: "Reserva no encontrada" };
      sheet.deleteRow(i + 1);
      return { success: true, fila: data[i] };
    });
    if (!res.success) return res;

    // Columnas: B=ID_Recurso, C=Email, D=Fecha, F=ID_Tramo
    const [, idRecurso, emailUsuario, fecha, , idTramo] = res.fila;
    const textos = describirReserva_(idRecurso, idTramo, fecha);
    const reservaInfo = {
      email: emailUsuario,
      usuario: getDatosEstaticos_().usuariosMap[String(emailUsuario).toLowerCase().trim()] || "Usuario",
      recurso: textos.recursoNombre,
      fecha: textos.fechaFormateada,
      tramo: textos.tramoNombre
    };

    // --- 4. ENVIAR CORREO ---
    if (reservaInfo && reservaInfo.email) {
      try {
        const asunto = `❌ Cancelación administrativa: ${reservaInfo.recurso} - ${reservaInfo.fecha}`;
        
        const cuerpoHtml = `
          <div style="font-family: Arial, sans-serif; color: #333; max-width: 600px; margin: 0 auto; border: 1px solid #eee; padding: 20px; border-radius: 8px;">
            <h2 style="color: #d32f2f; margin-top: 0;">Reserva Cancelada</h2>
            
            <p>Hola <strong>${escHtml_(reservaInfo.usuario)}</strong>,</p>
            
            <p>Te informamos que <b>un administrador ha cancelado tu reserva</b>.</p>
            
            <hr style="border: 0; border-top: 1px solid #eee; margin: 20px 0;">
            
            <p style="font-weight: bold; margin-bottom: 10px;">Detalles de la reserva eliminada:</p>
            <ul style="background-color: #fff1f0; padding: 15px 30px; border-radius: 5px; list-style-type: none; border: 1px solid #ffccc7;">
              <li style="margin-bottom: 8px;">📦 <strong>Recurso:</strong> ${escHtml_(reservaInfo.recurso)}</li>
              <li style="margin-bottom: 8px;">📅 <strong>Fecha:</strong> ${reservaInfo.fecha}</li>
              <li>⏰ <strong>Tramo:</strong> ${escHtml_(reservaInfo.tramo)}</li>
            </ul>
            
            <hr style="border: 0; border-top: 1px solid #eee; margin: 20px 0;">
            
            <p style="font-size: 0.85em; color: #777;">
              Si crees que se trata de un error, por favor ponte en contacto con la dirección del centro.
            </p>
          </div>
        `;

        MailApp.sendEmail({
          to: reservaInfo.email,
          subject: asunto,
          htmlBody: cuerpoHtml
        });
        
        Logger.log(`📧 Cancelación enviada a ${reservaInfo.usuario} (${reservaInfo.email})`);
        
      } catch (emailError) {
        Logger.log("⚠️ Error enviando email: " + emailError);
      }
    }

    return { success: true };

  } catch (e) {
    Logger.log("Error en adminCancelarReserva: " + e);
    return { success: false, error: e.toString() };
  }
}

/* ===========================================
   GUARDAR CONFIGURACIÓN (BACKEND ⚙️)
   =========================================== */
function saveBatchConfig(configList) {
  return conLockScript_(() => saveBatchConfigSinLock_(configList));
}

function saveBatchConfigSinLock_(configList) {
  try {
    if (!isUserAdmin()) throw new Error("Permiso denegado");
    
    const ss = getDB();
    let sheet = ss.getSheetByName('CONFIG');
    
    // Si no existe, la crea
    if (!sheet) {
      sheet = ss.insertSheet('CONFIG');
      sheet.appendRow(['CLAVE', 'VALOR', 'DESCRIPCION']); // Cabeceras
    }

    const data = sheet.getDataRange().getValues();
    
    // Mapa: Clave -> Número de Fila
    const keyRowMap = {};
    for (let i = 1; i < data.length; i++) {
      keyRowMap[String(data[i][0])] = i + 1;
    }

    configList.forEach(item => {
      const row = keyRowMap[item.clave];
      if (row) {
        // Actualizar columna B (Valor)
        sheet.getRange(row, 2).setValue(textoSeguro_(item.valor));
      } else {
        // Nueva fila
        sheet.appendRow([item.clave, textoSeguro_(item.valor), 'Auto-generado']);
      }
    });
    
    purgarCache();
    return { success: true };
    
  } catch (e) { return { success: false, error: e.toString() }; }
}

/* ============================================
   MIGRACIÓN: ID_Solicitud_Recurrente
   ============================================ */

/**
 * Migra las reservas recurrentes existentes para añadir el ID_Solicitud_Recurrente
 * basándose en el campo Notas que contiene "Reserva recurrente: [ID]"
 */
function migrarIdSolicitudRecurrente_() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(SHEETS.RESERVAS);
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, message: 'No hay reservas que migrar', migradas: 0 };
    }

    // Obtener headers
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const headerMap = {};
    headers.forEach((h, i) => {
      headerMap[h.toString().toLowerCase().trim()] = i;
    });

    // Verificar si existe la columna ID_Solicitud_Recurrente
    let colIdSolicitud = headerMap['id_solicitud_recurrente'];
    if (colIdSolicitud === undefined) {
      // Crear la columna
      const nuevaCol = lastCol + 1;
      sheet.getRange(1, nuevaCol).setValue('ID_Solicitud_Recurrente');
      colIdSolicitud = nuevaCol - 1; // índice 0-based
      Logger.log('✅ Columna ID_Solicitud_Recurrente creada');
    }

    const colNotas = headerMap['notas'];
    if (colNotas === undefined) {
      return { success: false, error: 'No se encontró la columna Notas' };
    }

    // Leer todos los datos
    const numFilas = sheet.getLastRow() - 1;
    const data = sheet.getRange(2, 1, numFilas, sheet.getLastColumn()).getValues();

    let migradas = 0;
    const updates = [];

    data.forEach((row, idx) => {
      const notas = String(row[colNotas] || '');
      const idSolicitudActual = String(row[colIdSolicitud] || '').trim();

      // Si ya tiene valor, saltar
      if (idSolicitudActual) return;

      // Buscar patrón "Reserva recurrente: XXXXX"
      const match = notas.match(/Reserva recurrente:\s*([A-Za-z0-9_-]+)/i);
      if (match && match[1]) {
        const idSolicitud = match[1].trim();
        updates.push({
          fila: idx + 2, // +2 porque empezamos en fila 2
          valor: idSolicitud
        });
        migradas++;
      }
    });

    // Aplicar actualizaciones
    if (updates.length > 0) {
      // Una sola escritura de la columna completa en vez de un setValue por fila
      const columna = data.map(r => [r[colIdSolicitud]]);
      updates.forEach(u => { columna[u.fila - 2][0] = u.valor; });
      sheet.getRange(2, colIdSolicitud + 1, columna.length, 1).setValues(columna);
    }

    Logger.log(`✅ Migración completada: ${migradas} reservas actualizadas`);
    return { success: true, message: `Migración completada`, migradas: migradas };

  } catch (error) {
    Logger.log('❌ Error en migración: ' + error.message);
    return { success: false, error: error.message };
  }
}

/* ============================================
   MATRIZ UNIFICADA: DISPONIBILIDAD + RECURRENCIAS
   ============================================ */

/**
 * Carga datos combinados de disponibilidad y recurrencias para un recurso.
 * Usado por la vista unificada en el admin-panel.
 * @param {string} idRecurso - ID del recurso
 * @returns {Object} { disponibilidad, recurrencias, solicitudesPendientes }
 */
function getDatosMatrizUnificada(idRecurso) {
  try {
    const email = emailActual_();
    const authResult = checkUserAuthorization_(email);

    if (!authResult || !authResult.isAdmin) {
      return { success: false, error: "No tienes permisos de administrador." };
    }

    if (!idRecurso) {
      return { success: false, error: "ID de recurso no especificado." };
    }

    const ss = getDB();
    const idRecursoNorm = String(idRecurso).trim().toLowerCase();
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);

    // 1. DISPONIBILIDAD del recurso
    const sheetDisp = ss.getSheetByName(SHEETS.DISPONIBILIDAD);
    let disponibilidad = [];
    if (sheetDisp && sheetDisp.getLastRow() > 1) {
      const data = sheetDisp.getRange(2, 1, sheetDisp.getLastRow() - 1, 6).getValues();
      disponibilidad = data
        .filter(row => String(row[0]).trim().toLowerCase() === idRecursoNorm)
        .map(row => {
          let diaRaw = String(row[1]).trim();
          let diaFinal = diaRaw;
          if (diaRaw.includes("Lunes")) diaFinal = "Lunes";
          else if (diaRaw.includes("Martes")) diaFinal = "Martes";
          else if (diaRaw.includes("Miércoles") || diaRaw.includes("Miercoles")) diaFinal = "Miércoles";
          else if (diaRaw.includes("Jueves")) diaFinal = "Jueves";
          else if (diaRaw.includes("Viernes")) diaFinal = "Viernes";

          const permFinal = estaPermitido_(row[4]) ? 'Si' : 'No';

          return {
            id_tramo: String(row[2]).trim(),
            dia_semana: diaFinal,
            permitido: permFinal,
            razon_bloqueo: String(row[5]).trim()
          };
        });
    }

    // 2. RECURRENCIAS APROBADAS ACTIVAS del recurso
    const sheetSol = getOrCreateSheetSolicitudesRecurrentes();
    let recurrencias = [];
    let solicitudesPendientes = [];

    if (sheetSol && sheetSol.getLastRow() > 1) {
      const data = sheetSol.getRange(2, 1, sheetSol.getLastRow() - 1, 16).getValues();

      // Obtener datos de usuarios para enriquecer con área
      const sheetUsers = ss.getSheetByName(SHEETS.USUARIOS);
      const usuariosMap = new Map();
      if (sheetUsers && sheetUsers.getLastRow() > 1) {
        const usersData = sheetUsers.getRange(2, 1, sheetUsers.getLastRow() - 1, 5).getValues();
        usersData.forEach(u => {
          // Usuarios: A=Nombre, B=Email, E=Especialidad
          usuariosMap.set(String(u[1]).trim().toLowerCase(), {
            nombre: String(u[0]).trim(),
            area: String(u[4]).trim() || ''
          });
        });
      }

      data.forEach(row => {
        const idRec = String(row[COLS_SOLICITUDES.ID_RECURSO] || '').trim().toLowerCase();
        if (idRec !== idRecursoNorm) return;

        const estado = String(row[COLS_SOLICITUDES.ESTADO] || '').toLowerCase();
        const fechaFin = row[COLS_SOLICITUDES.FECHA_FIN];
        const emailUsuario = String(row[COLS_SOLICITUDES.EMAIL_USUARIO] || '').trim().toLowerCase();
        const userData = usuariosMap.get(emailUsuario) || { nombre: '', area: '' };

        const solicitud = {
          id_solicitud: String(row[COLS_SOLICITUDES.ID_SOLICITUD] || ''),
          nombre_usuario: String(row[COLS_SOLICITUDES.NOMBRE_USUARIO] || '') || userData.nombre,
          email_usuario: String(row[COLS_SOLICITUDES.EMAIL_USUARIO] || ''),
          area_usuario: userData.area,
          dias_semana: String(row[COLS_SOLICITUDES.DIAS_SEMANA] || ''),
          id_tramo: String(row[COLS_SOLICITUDES.ID_TRAMO] || ''),
          nombre_tramo: String(row[COLS_SOLICITUDES.NOMBRE_TRAMO] || ''),
          fecha_inicio: row[COLS_SOLICITUDES.FECHA_INICIO] instanceof Date ? row[COLS_SOLICITUDES.FECHA_INICIO].toISOString() : '',
          fecha_fin: fechaFin instanceof Date ? fechaFin.toISOString() : '',
          motivo: String(row[COLS_SOLICITUDES.MOTIVO] || ''),
          estado: estado
        };

        // Solicitudes pendientes (para panel de aprobación)
        if (estado === 'pendiente') {
          solicitudesPendientes.push(solicitud);
        }

        // Recurrencias aprobadas y activas (fecha_fin >= hoy)
        if (estado === 'aprobada') {
          let fechaFinDate = fechaFin instanceof Date ? fechaFin : null;
          if (!fechaFinDate && fechaFin) {
            fechaFinDate = new Date(fechaFin);
          }

          // Solo incluir si está vigente
          if (fechaFinDate && fechaFinDate >= hoy) {
            recurrencias.push(solicitud);
          }
        }
      });
    }

    return {
      success: true,
      disponibilidad: disponibilidad,
      recurrencias: recurrencias,
      solicitudesPendientes: solicitudesPendientes
    };

  } catch (error) {
    Logger.log('Error en getDatosMatrizUnificada: ' + error.message);
    return { success: false, error: error.message };
  }
}

/* ============================================
   FIN DEL ARCHIVO AdminFunctions.gs
   ============================================ */