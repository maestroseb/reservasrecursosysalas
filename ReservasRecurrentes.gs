/* ============================================
   SISTEMA DE RESERVAS RECURRENTES - BACKEND
   ============================================ */

/**
 * Nombre de la hoja de solicitudes recurrentes
 */
const SHEET_SOLICITUDES_RECURRENTES = 'SolicitudesRecurrentes';

/**
 * Columnas de la hoja SolicitudesRecurrentes
 */
const COLS_SOLICITUDES = {
  ID_SOLICITUD: 0,
  ID_RECURSO: 1,
  NOMBRE_RECURSO: 2,
  EMAIL_USUARIO: 3,
  NOMBRE_USUARIO: 4,
  DIAS_SEMANA: 5,
  ID_TRAMO: 6,
  NOMBRE_TRAMO: 7,
  FECHA_INICIO: 8,
  FECHA_FIN: 9,
  MOTIVO: 10,
  ESTADO: 11,
  FECHA_SOLICITUD: 12,
  FECHA_RESOLUCION: 13,
  ADMIN_RESOLUTOR: 14,
  NOTAS_ADMIN: 15,
  CANTIDAD: 16   // v1.6.1: unidades por sesión (recursos agrupados, p. ej. carros de portátiles)
};

/**
 * Headers de la hoja SolicitudesRecurrentes
 */
const HEADERS_SOLICITUDES = [
  'ID_Solicitud',
  'ID_Recurso',
  'Nombre_Recurso',
  'Email_Usuario',
  'Nombre_Usuario',
  'Dias_Semana',
  'ID_Tramo',
  'Nombre_Tramo',
  'Fecha_Inicio',
  'Fecha_Fin',
  'Motivo',
  'Estado',
  'Fecha_Solicitud',
  'Fecha_Resolucion',
  'Admin_Resolutor',
  'Notas_Admin',
  'Cantidad'
];

/* ============================================
   GESTIÓN DE LA HOJA
   ============================================ */

/**
 * Obtiene o crea la hoja de solicitudes recurrentes
 */
function getOrCreateSheetSolicitudesRecurrentes() {
  const ss = getDB();
  let sheet = ss.getSheetByName(SHEET_SOLICITUDES_RECURRENTES);

  if (!sheet) {
    Logger.log('📝 Creando hoja SolicitudesRecurrentes...');
    sheet = ss.insertSheet(SHEET_SOLICITUDES_RECURRENTES);

    // Añadir headers
    sheet.getRange(1, 1, 1, HEADERS_SOLICITUDES.length).setValues([HEADERS_SOLICITUDES]);

    // Formato de headers
    const headerRange = sheet.getRange(1, 1, 1, HEADERS_SOLICITUDES.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#f3f4f6');

    // Congelar primera fila
    sheet.setFrozenRows(1);

    // Ajustar anchos de columna
    sheet.setColumnWidth(1, 120);  // ID
    sheet.setColumnWidth(3, 150);  // Nombre Recurso
    sheet.setColumnWidth(5, 150);  // Nombre Usuario
    sheet.setColumnWidth(11, 200); // Motivo

    Logger.log('✅ Hoja SolicitudesRecurrentes creada correctamente');
  } else if (PropertiesService.getScriptProperties().getProperty('COL_CANTIDAD_REC_OK') !== 'true') {
    // Instalaciones anteriores: añadir la cabecera "Cantidad" (una sola vez)
    const celda = sheet.getRange(1, COLS_SOLICITUDES.CANTIDAD + 1);
    if (!String(celda.getValue()).trim()) celda.setValue('Cantidad').setFontWeight('bold').setBackground('#f3f4f6');
    PropertiesService.getScriptProperties().setProperty('COL_CANTIDAD_REC_OK', 'true');
  }

  return sheet;
}

/**
 * Cantidad válida para un recurso: en los agrupados (carros...) entre 1 y su capacidad;
 * en el resto siempre 1.
 */
function esRecursoAgrupado_(recurso) {
  return !!recurso && String(recurso.tipo || '').toLowerCase() === 'agrupado';
}

function normalizarCantidadRecurrente_(recurso, cantidad) {
  if (!esRecursoAgrupado_(recurso)) return 1;
  const capacidad = parseInt(recurso.capacidad, 10) || 1;
  const n = parseInt(cantidad, 10) || 1;
  if (n < 1) return 1;
  if (n > capacidad) throw new Error(`La cantidad no puede superar la capacidad del recurso (${capacidad}).`);
  return n;
}

// Marca una solicitud como resuelta (estado, fecha, administrador y nota)
function resolverSolicitud_(sheet, fila, estado, resolutor, nota) {
  sheet.getRange(fila, COLS_SOLICITUDES.ESTADO + 1).setValue(estado);
  sheet.getRange(fila, COLS_SOLICITUDES.FECHA_RESOLUCION + 1, 1, 3).setValues([[new Date(), resolutor, textoSeguro_(nota || '')]]);
}

// Borra filas agrupando las contiguas: las de una recurrencia suelen estar juntas y así
// decenas de borrados se quedan en uno. "filas" debe venir de mayor a menor.
function borrarFilas_(sheet, filas) {
  let i = 0;
  while (i < filas.length) {
    let j = i;
    while (j + 1 < filas.length && filas[j + 1] === filas[j] - 1) j++;
    sheet.deleteRows(filas[j], j - i + 1);
    i = j + 1;
  }
}

const DIAS_LETRA_ = { L: 'Lunes', M: 'Martes', X: 'Miércoles', J: 'Jueves', V: 'Viernes', S: 'Sábado', D: 'Domingo' };

// "L:T001,L:T002,M:T001" (o el formato antiguo "L,M") -> "Lunes, Martes"
function diasLegibles_(dias) {
  const nombres = String(dias || '').split(',').map(x => x.split(':')[0].trim().toUpperCase())
    .filter(d => DIAS_LETRA_[d]).map(d => DIAS_LETRA_[d]);
  return [...new Set(nombres)].join(', ');
}

// Nombres de los tramos incluidos en "L:T001,M:T002"; en el formato antiguo, el nombre guardado
function tramosLegibles_(dias, nombreGuardado) {
  const ids = [...new Set(String(dias || '').split(',').map(x => (x.split(':')[1] || '').trim()).filter(Boolean))];
  return ids.length ? obtenerNombresTramos_(ids).join(', ') : String(nombreGuardado || '');
}

/* ============================================
   CREAR SOLICITUD (USUARIO)
   ============================================ */

/**
 * Crea una nueva solicitud de reserva recurrente
 * @param {Object} datos - Datos de la solicitud
 * Formatos aceptados:
 *   - Nuevo: { id_recurso, selecciones: [{dia, id_tramo}], fecha_fin, motivo }
 *   - Antiguo: { id_recurso, dias_semana: ['L','M'], id_tramo, fecha_fin, motivo }
 * @returns {Object} - Resultado de la operación
 */
function crearSolicitudRecurrente(datos) {
  try {
    Logger.log('📝 Creando solicitud recurrente: ' + JSON.stringify(datos));

    // Validaciones básicas
    if (!datos.id_recurso) throw new Error('Recurso no especificado');
    if (!datos.fecha_fin) throw new Error('Fecha fin no especificada');
    if (!datos.motivo || datos.motivo.trim().length < 10) throw new Error('El motivo debe tener al menos 10 caracteres');

    // Detectar formato y normalizar
    let seleccionesNormalizadas = [];

    if (datos.selecciones && Array.isArray(datos.selecciones) && datos.selecciones.length > 0) {
      // Formato nuevo: múltiples día-tramo
      seleccionesNormalizadas = datos.selecciones;
    } else if (datos.dias_semana && datos.id_tramo) {
      // Formato antiguo: un tramo para todos los días
      const dias = Array.isArray(datos.dias_semana) ? datos.dias_semana : datos.dias_semana.split(',');
      seleccionesNormalizadas = dias.map(d => ({ dia: d.trim(), id_tramo: datos.id_tramo }));
    } else {
      throw new Error('Selecciona al menos un tramo');
    }

    if (seleccionesNormalizadas.length === 0) {
      throw new Error('Selecciona al menos un tramo');
    }

    const userEmail = emailActual_();
    const auth = checkUserAuthorization_(userEmail);
    if (!auth.isAuthorized) throw new Error('No tienes acceso al sistema.');

    const { recursos, tramos } = getDatosEstaticos_();
    const recurso = recursos.find(r => String(r.id_recurso) === String(datos.id_recurso));
    if (!recurso) throw new Error('Recurso no encontrado');

    const tramosMap = {};
    tramos.forEach(t => { tramosMap[t.id_tramo] = t; });

    // Verificar que todos los tramos existen
    for (const sel of seleccionesNormalizadas) {
      if (!/^[LMXJVSD]$/.test(sel.dia)) throw new Error('Día no válido');
      if (!tramosMap[sel.id_tramo]) {
        throw new Error('Tramo no encontrado: ' + sel.id_tramo);
      }
    }

    const nombreUsuario = getDatosEstaticos_().usuariosMap[userEmail.toLowerCase()] || auth.userName || userEmail;

    // Generar ID único
    const idSolicitud = 'SOL-' + Utilities.getUuid().substring(0, 8).toUpperCase();

    // Formatear selecciones para almacenamiento: "L:T001,M:T001,X:T002"
    const seleccionesStr = seleccionesNormalizadas.map(s => `${s.dia}:${s.id_tramo}`).join(',');

    // Determinar tramo(s) para mostrar
    const tramosUnicos = [...new Set(seleccionesNormalizadas.map(s => s.id_tramo))];
    let tramoIdGuardar, tramoNombreGuardar;

    if (tramosUnicos.length === 1) {
      tramoIdGuardar = tramosUnicos[0];
      tramoNombreGuardar = tramosMap[tramosUnicos[0]].nombre_tramo;
    } else {
      tramoIdGuardar = tramosUnicos.join(';');
      tramoNombreGuardar = '(Múltiples tramos)';
    }

    // Fecha de inicio (hoy o la especificada)
    const fechaInicio = datos.fecha_inicio ? new Date(datos.fecha_inicio) : new Date();
    const fechaFin = new Date(datos.fecha_fin);
    if (!(fechaFin.getTime() >= new Date().setHours(0, 0, 0, 0))) throw new Error('La fecha de finalización ya ha pasado');

    // Crear fila
    const sheet = getOrCreateSheetSolicitudesRecurrentes();
    const nuevaFila = [
      idSolicitud,
      datos.id_recurso,
      recurso.nombre,
      userEmail,
      nombreUsuario,
      seleccionesStr,  // Ahora guarda "L:T001,M:T002" en lugar de "L,M"
      tramoIdGuardar,
      tramoNombreGuardar,
      fechaInicio,
      fechaFin,
      textoSeguro_(datos.motivo.trim()),
      'Pendiente',
      new Date(),
      '',
      '',
      '',
      normalizarCantidadRecurrente_(recurso, datos.cantidad)
    ];

    sheet.appendRow(nuevaFila);

    // Enviar email al admin
    enviarEmailNuevaSolicitudRecurrente_({
      id: idSolicitud,
      recurso: recurso.nombre,
      usuario: nombreUsuario,
      email: userEmail,
      dias: seleccionesStr,
      tramo: tramoNombreGuardar,
      fechaInicio: fechaInicio,
      fechaFin: fechaFin,
      motivo: datos.motivo,
      cantidad: nuevaFila[COLS_SOLICITUDES.CANTIDAD]
    });

    Logger.log('✅ Solicitud recurrente creada: ' + idSolicitud);

    return {
      success: true,
      id_solicitud: idSolicitud,
      message: 'Solicitud enviada correctamente. Recibirás un email cuando sea revisada.'
    };

  } catch (error) {
    Logger.log('❌ Error en crearSolicitudRecurrente: ' + error.message);
    return {
      success: false,
      error: error.message
    };
  }
}

/* ============================================
   OBTENER SOLICITUDES
   ============================================ */

/**
 * Obtiene todas las solicitudes recurrentes (para admin)
 * @param {string} filtroEstado - Opcional: 'Pendiente', 'Aprobada', 'Rechazada', 'todas'
 */
function getSolicitudesRecurrentes(filtroEstado) {
  try {
    if (!isUserAdmin()) return { success: false, error: 'No tienes permisos de administrador' };
    const sheet = getOrCreateSheetSolicitudesRecurrentes();
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, solicitudes: [] };
    }

    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS_SOLICITUDES.length).getValues();

    // Función auxiliar para serializar fechas
    const serializarFecha = (val) => {
      if (!val) return '';
      if (val instanceof Date) return val.toISOString();
      return String(val);
    };

    let solicitudes = data.map(row => ({
      id_solicitud: String(row[COLS_SOLICITUDES.ID_SOLICITUD] || ''),
      id_recurso: String(row[COLS_SOLICITUDES.ID_RECURSO] || ''),
      nombre_recurso: String(row[COLS_SOLICITUDES.NOMBRE_RECURSO] || ''),
      email_usuario: String(row[COLS_SOLICITUDES.EMAIL_USUARIO] || ''),
      nombre_usuario: String(row[COLS_SOLICITUDES.NOMBRE_USUARIO] || ''),
      dias_semana: String(row[COLS_SOLICITUDES.DIAS_SEMANA] || ''),
      id_tramo: String(row[COLS_SOLICITUDES.ID_TRAMO] || ''),
      nombre_tramo: String(row[COLS_SOLICITUDES.NOMBRE_TRAMO] || ''),
      fecha_inicio: serializarFecha(row[COLS_SOLICITUDES.FECHA_INICIO]),
      fecha_fin: serializarFecha(row[COLS_SOLICITUDES.FECHA_FIN]),
      motivo: String(row[COLS_SOLICITUDES.MOTIVO] || ''),
      estado: String(row[COLS_SOLICITUDES.ESTADO] || ''),
      fecha_solicitud: serializarFecha(row[COLS_SOLICITUDES.FECHA_SOLICITUD]),
      fecha_resolucion: serializarFecha(row[COLS_SOLICITUDES.FECHA_RESOLUCION]),
      admin_resolutor: String(row[COLS_SOLICITUDES.ADMIN_RESOLUTOR] || ''),
      notas_admin: String(row[COLS_SOLICITUDES.NOTAS_ADMIN] || ''),
      cantidad: parseInt(row[COLS_SOLICITUDES.CANTIDAD], 10) || 1
    })).filter(s => s.id_solicitud); // Filtrar filas vacías

    // Filtrar por estado si se especifica
    if (filtroEstado && filtroEstado !== 'todas') {
      solicitudes = solicitudes.filter(s =>
        s.estado.toLowerCase() === filtroEstado.toLowerCase()
      );
    }

    // Ordenar por fecha de solicitud (más recientes primero)
    solicitudes.sort((a, b) => new Date(b.fecha_solicitud) - new Date(a.fecha_solicitud));

    Logger.log('✅ getSolicitudesRecurrentes: Devolviendo ' + solicitudes.length + ' solicitudes');
    return { success: true, solicitudes: solicitudes };

  } catch (error) {
    Logger.log('❌ Error en getSolicitudesRecurrentes: ' + error.message);
    return { success: false, error: error.message };
  }
}

/* ============================================
   APROBAR / RECHAZAR SOLICITUD (ADMIN)
   ============================================ */

/**
 * Aprueba una solicitud y genera las reservas
 * @param {string} idSolicitud - ID de la solicitud
 * @param {string} notasAdmin - Notas opcionales del admin
 */
function aprobarSolicitudRecurrente(idSolicitud, notasAdmin) {
  const lote = aprobarLote_([idSolicitud], notasAdmin);
  return lote.success ? lote.resultados[0] : lote;
}

// Aprueba varias solicitudes en una sola llamada
function aprobarSolicitudesRecurrentes(ids) {
  const lote = aprobarLote_(Array.isArray(ids) ? ids : [], '');
  if (lote.success) lote.resultados.forEach((r, i) => { r.id_solicitud = ids[i]; });
  return lote;
}

// Todas con un solo bloqueo, una lectura de cada hoja y una escritura de Reservas.
// Cada solicitud tiene en cuenta los huecos que han ocupado las anteriores.
function aprobarLote_(ids, notasAdmin) {
  if (!isUserAdmin()) return { success: false, error: 'No tienes permisos de administrador' };
  const lote = conLockScript_(() => {
    try {
      const sheet = getOrCreateSheetSolicitudesRecurrentes();
      const ctx = { data: sheet.getDataRange().getValues(), reservas: getActiveReservations_(), filas: [], resueltas: [] };
      const resultados = ids.map(id => aprobarSolicitudSinLock_(id, notasAdmin, ctx));

      // Primero las reservas: si fallara, ninguna solicitud constaría como aprobada
      anadirFilas_(getDB().getSheetByName(SHEETS.RESERVAS), ctx.filas);
      const adminEmail = emailActual_();
      ctx.resueltas.forEach(fila => resolverSolicitud_(sheet, fila, 'Aprobada', adminEmail, notasAdmin));
      return { success: true, resultados: resultados };
    } catch (error) {
      Logger.log('❌ Error en aprobarLote_: ' + error.message);
      return { success: false, error: error.message };
    }
  });

  // Los emails, ya sin el bloqueo; si uno falla, los demás salen igualmente
  (lote.resultados || []).forEach(r => {
    if (!r.datosEmail) return;
    try {
      enviarEmailSolicitudAprobada_(r.datosEmail);
    } catch (e) {
      Logger.log('⚠️ Error enviando email de aprobación: ' + e.message);
    }
    delete r.datosEmail;
  });
  return lote;
}

// ctx: datos compartidos por el lote (ver aprobarLote_). No escribe: deja anotado lo que hay que guardar
function aprobarSolicitudSinLock_(idSolicitud, notasAdmin, ctx) {
  try {
    Logger.log('✅ Aprobando solicitud: ' + idSolicitud);
    const data = ctx.data;

    // Buscar la solicitud
    let filaIndex = -1;
    let solicitud = null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][COLS_SOLICITUDES.ID_SOLICITUD] === idSolicitud) {
        filaIndex = i + 1; // +1 porque getRange es 1-indexed
        solicitud = {
          id_solicitud: data[i][COLS_SOLICITUDES.ID_SOLICITUD],
          id_recurso: data[i][COLS_SOLICITUDES.ID_RECURSO],
          nombre_recurso: data[i][COLS_SOLICITUDES.NOMBRE_RECURSO],
          email_usuario: data[i][COLS_SOLICITUDES.EMAIL_USUARIO],
          nombre_usuario: data[i][COLS_SOLICITUDES.NOMBRE_USUARIO],
          dias_semana: data[i][COLS_SOLICITUDES.DIAS_SEMANA],
          id_tramo: data[i][COLS_SOLICITUDES.ID_TRAMO],
          nombre_tramo: data[i][COLS_SOLICITUDES.NOMBRE_TRAMO],
          fecha_inicio: data[i][COLS_SOLICITUDES.FECHA_INICIO],
          fecha_fin: data[i][COLS_SOLICITUDES.FECHA_FIN],
          motivo: data[i][COLS_SOLICITUDES.MOTIVO],
          estado: data[i][COLS_SOLICITUDES.ESTADO],
          cantidad: parseInt(data[i][COLS_SOLICITUDES.CANTIDAD], 10) || 1
        };
        break;
      }
    }

    if (!solicitud) throw new Error('Solicitud no encontrada');
    if (solicitud.estado !== 'Pendiente') throw new Error('Esta solicitud ya fue procesada');

    // Generar las reservas
    const resultado = generarReservasDesdeRecurrenteSinLock_(solicitud, ctx);

    if (!resultado.success) {
      throw new Error(resultado.error || 'Error al generar reservas');
    }

    if (resultado.reservasCreadas === 0) {
      const saltadas = resultado.fechasSaltadas || [];
      Logger.log('⚠️ 0 reservas generadas. Fechas saltadas: ' + JSON.stringify(saltadas));
      throw new Error(
        'No se pudo generar ninguna reserva. ' +
        (saltadas.length > 0
          ? `${saltadas.length} sesiones ya estaban ocupadas o bloqueadas en Disponibilidad. ` +
            'Revisa las reservas existentes y los bloqueos del recurso.'
          : 'Verifica que el rango de fechas incluya días futuros con los tramos seleccionados.')
      );
    }

    ctx.resueltas.push(filaIndex);
    data[filaIndex - 1][COLS_SOLICITUDES.ESTADO] = 'Aprobada'; // por si el id viniera repetido

    Logger.log(`✅ Solicitud ${idSolicitud} aprobada. ${resultado.reservasCreadas} reservas creadas.`);

    return {
      success: true,
      message: `Solicitud aprobada. Se han creado ${resultado.reservasCreadas} reservas.`,
      reservasCreadas: resultado.reservasCreadas,
      fechasSaltadas: resultado.fechasSaltadas,
      reservas: resultado.reservas || [],
      datosEmail: {
        email: solicitud.email_usuario,
        nombre: solicitud.nombre_usuario,
        recurso: solicitud.nombre_recurso,
        dias: solicitud.dias_semana,
        tramo: solicitud.nombre_tramo,
        fechaFin: solicitud.fecha_fin,
        reservasCreadas: resultado.reservasCreadas,
        fechasSaltadas: resultado.fechasSaltadas,
        notas: notasAdmin
      }
    };

  } catch (error) {
    Logger.log('❌ Error en aprobarSolicitudRecurrente: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Rechaza una solicitud
 * @param {string} idSolicitud - ID de la solicitud
 * @param {string} motivoRechazo - Motivo del rechazo
 */
function rechazarSolicitudRecurrente(idSolicitud, motivoRechazo) {
  // Con el mismo bloqueo que aprobar: si coinciden dos administradores, solo vale el primero
  const res = conLockScript_(() => rechazarSolicitudSinLock_(idSolicitud, motivoRechazo));
  if (res.datosEmail) {
    enviarEmailSolicitudRechazada_(res.datosEmail);
    delete res.datosEmail;
  }
  return res;
}

function rechazarSolicitudSinLock_(idSolicitud, motivoRechazo) {
  try {
    Logger.log('❌ Rechazando solicitud: ' + idSolicitud);

    if (!isUserAdmin()) {
      return { success: false, error: 'No tienes permisos de administrador' };
    }

    if (!motivoRechazo || motivoRechazo.trim().length < 5) {
      throw new Error('Indica un motivo para el rechazo');
    }

    const adminEmail = emailActual_();
    const sheet = getOrCreateSheetSolicitudesRecurrentes();
    const data = sheet.getDataRange().getValues();

    // Buscar la solicitud
    let filaIndex = -1;
    let solicitud = null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][COLS_SOLICITUDES.ID_SOLICITUD] === idSolicitud) {
        filaIndex = i + 1;
        solicitud = {
          email_usuario: data[i][COLS_SOLICITUDES.EMAIL_USUARIO],
          nombre_usuario: data[i][COLS_SOLICITUDES.NOMBRE_USUARIO],
          nombre_recurso: data[i][COLS_SOLICITUDES.NOMBRE_RECURSO],
          dias_semana: data[i][COLS_SOLICITUDES.DIAS_SEMANA],
          nombre_tramo: data[i][COLS_SOLICITUDES.NOMBRE_TRAMO],
          estado: data[i][COLS_SOLICITUDES.ESTADO]
        };
        break;
      }
    }

    if (!solicitud) throw new Error('Solicitud no encontrada');
    if (solicitud.estado !== 'Pendiente') throw new Error('Esta solicitud ya fue procesada');

    // Actualizar estado
    resolverSolicitud_(sheet, filaIndex, 'Rechazada', adminEmail, motivoRechazo);

    return {
      success: true,
      message: 'Solicitud rechazada',
      datosEmail: {
        email: solicitud.email_usuario,
        nombre: solicitud.nombre_usuario,
        recurso: solicitud.nombre_recurso,
        dias: solicitud.dias_semana,
        tramo: solicitud.nombre_tramo,
        motivo: motivoRechazo
      }
    };

  } catch (error) {
    Logger.log('❌ Error en rechazarSolicitudRecurrente: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Actualiza el motivo de una solicitud de recurrencia
 */
function actualizarMotivoRecurrencia(idSolicitud, motivo) {
  try {
    const adminEmail = emailActual_();
    if (!checkIfAdmin_(adminEmail)) {
      return { success: false, error: 'No tienes permisos para esta acción' };
    }

    const sheet = getOrCreateSheetSolicitudesRecurrentes();
    const data = sheet.getDataRange().getValues();

    // Buscar la solicitud
    for (let i = 1; i < data.length; i++) {
      if (data[i][COLS_SOLICITUDES.ID_SOLICITUD] === idSolicitud) {
        sheet.getRange(i + 1, COLS_SOLICITUDES.MOTIVO + 1).setValue(textoSeguro_(motivo || ''));
        return { success: true };
      }
    }

    return { success: false, error: 'Solicitud no encontrada' };

  } catch (error) {
    Logger.log('Error actualizando motivo: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Cancela una recurrencia aprobada (admin)
 * Cambia el estado a Cancelada y cancela todas las reservas futuras
 * @param {string} idSolicitud - ID de la solicitud
 */
function cancelarRecurrenciaAprobada(idSolicitud) {
  try {
    Logger.log('🚫 Cancelando recurrencia aprobada: ' + idSolicitud);

    const adminEmail = emailActual_();
    if (!checkIfAdmin_(adminEmail)) {
      throw new Error('No tienes permisos para esta acción');
    }

    // Una sola lectura, ya con el bloqueo: el estado no puede cambiar entre comprobarlo y guardarlo
    let solicitud = null;
    const resultCancelar = conLockScript_(() => {
      const sheet = getOrCreateSheetSolicitudesRecurrentes();
      const data = sheet.getDataRange().getValues();

      // Buscar la solicitud
      let filaIndex = -1;

      for (let i = 1; i < data.length; i++) {
        if (data[i][COLS_SOLICITUDES.ID_SOLICITUD] === idSolicitud) {
          filaIndex = i + 1;
          solicitud = {
            email_usuario: data[i][COLS_SOLICITUDES.EMAIL_USUARIO],
            nombre_usuario: data[i][COLS_SOLICITUDES.NOMBRE_USUARIO],
            nombre_recurso: data[i][COLS_SOLICITUDES.NOMBRE_RECURSO],
            dias_semana: data[i][COLS_SOLICITUDES.DIAS_SEMANA],
            nombre_tramo: data[i][COLS_SOLICITUDES.NOMBRE_TRAMO],
            fecha_inicio: data[i][COLS_SOLICITUDES.FECHA_INICIO],
            fecha_fin: data[i][COLS_SOLICITUDES.FECHA_FIN],
            estado: data[i][COLS_SOLICITUDES.ESTADO]
          };
          break;
        }
      }

      if (!solicitud) return { success: false, error: 'Solicitud no encontrada' };
      if (solicitud.estado !== 'Aprobada') return { success: false, error: 'Solo se pueden cancelar solicitudes aprobadas' };

      // Primero las reservas: si algo falla, la recurrencia sigue constando como aprobada
      const r = cancelarGrupoRecurrenteSinLock_(idSolicitud, true);
      if (r.success) resolverSolicitud_(sheet, filaIndex, 'Cancelada', adminEmail, 'Cancelada por administrador');
      return r;
    });
    if (!resultCancelar.success) throw new Error(resultCancelar.error);

    // Notificar al usuario
    try {
      enviarEmailCancelacionRecurrente_(solicitud, resultCancelar.canceladas || 0);
    } catch (e) {
      Logger.log('⚠️ Error enviando email de cancelación: ' + e.message);
    }

    return {
      success: true,
      message: `Recurrencia cancelada. ${resultCancelar.canceladas || 0} reservas futuras eliminadas.`,
      reservasCanceladas: resultCancelar.canceladas || 0
    };

  } catch (error) {
    Logger.log('❌ Error cancelando recurrencia: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Envía email notificando la cancelación/revocación de una recurrencia
 */
function enviarEmailCancelacionRecurrente_(solicitud, numReservas) {
  const tituloApp = getAppConfig().appName;
  const diasDisplay = diasLegibles_(solicitud.dias_semana);
  const tramosDisplay = tramosLegibles_(solicitud.dias_semana, solicitud.nombre_tramo);

  // Formatear fechas
  const formatFecha = (f) => {
    if (!f) return '';
    const fecha = new Date(f);
    return fecha.toLocaleDateString('es-ES', { day: 'numeric', month: 'long', year: 'numeric' });
  };

  const htmlBody = `
    <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
      <h2 style="color: #dc2626;">Reserva Recurrente Revocada</h2>
      <p>Hola ${escHtml_(solicitud.nombre_usuario || 'Usuario')},</p>
      <p>Tu reserva recurrente ha sido <strong>revocada</strong> por un administrador.</p>
      <p>Todas las reservas futuras asociadas han sido eliminadas.</p>
      <div style="background: #fef2f2; padding: 15px; border-radius: 8px; margin: 15px 0; border-left: 4px solid #dc2626;">
        <p style="margin: 5px 0;"><strong>Recurso:</strong> ${escHtml_(solicitud.nombre_recurso || '')}</p>
        <p style="margin: 5px 0;"><strong>Días:</strong> ${diasDisplay}</p>
        <p style="margin: 5px 0;"><strong>Tramos:</strong> ${escHtml_(tramosDisplay)}</p>
        <p style="margin: 5px 0;"><strong>Periodo:</strong> ${formatFecha(solicitud.fecha_inicio)} - ${formatFecha(solicitud.fecha_fin)}</p>
        <p style="margin: 5px 0;"><strong>Reservas eliminadas:</strong> ${numReservas}</p>
      </div>
      <p>Si tienes alguna duda, contacta con el administrador.</p>
      <hr style="border: none; border-top: 1px solid #e5e7eb; margin: 20px 0;">
      <p style="color: #6b7280; font-size: 12px;">${escHtml_(tituloApp)}</p>
    </div>
  `;

  const destinatario = solicitud.email_usuario;
  if (!destinatario) {
    Logger.log('❌ Error: No hay email de destinatario');
    throw new Error('No hay email de destinatario');
  }

  Logger.log('📧 Enviando email a: ' + destinatario);

  MailApp.sendEmail({
    to: destinatario,
    subject: `${tituloApp} - Reserva Recurrente Revocada`,
    htmlBody: htmlBody
  });

  Logger.log('📧 Email de revocación enviado correctamente a: ' + destinatario);
}

/**
 * Obtiene los nombres de tramos a partir de sus IDs
 */
function obtenerNombresTramos_(tramosIds) {
  const tramos = getDatosEstaticos_().tramos;
  return tramosIds.map(id => {
    const t = tramos.find(x => String(x.id_tramo).trim() === String(id).trim());
    return t ? t.nombre_tramo : id;
  });
}

/* ============================================
   GENERAR RESERVAS DESDE SOLICITUD APROBADA
   ============================================ */

/**
 * Genera las reservas individuales a partir de una solicitud aprobada
 * @param {Object} solicitud - Datos de la solicitud
 * Formatos soportados para dias_semana:
 *   - Nuevo: "L:T001,M:T002,X:T001" (cada día con su tramo)
 *   - Antiguo: "L,M,X" (todos los días con id_tramo de la solicitud)
 */
// Envoltorio con LockService: evita dobles reservas / filas desplazadas si coincide con otra escritura
function generarReservasDesdeRecurrente_(solicitud) {
  return conLockScript_(() => generarReservasDesdeRecurrenteSinLock_(solicitud));
}

// ctx (opcional, ver aprobarLote_): usa sus reservas ya leídas y le deja las filas en vez de escribirlas
function generarReservasDesdeRecurrenteSinLock_(solicitud, ctx) {
  try {
    const ss = getDB();
    const sheetReservas = ss.getSheetByName(SHEETS.RESERVAS);

    // --- VERIFICAR Y CREAR COLUMNA ID_Solicitud_Recurrente SI NO EXISTE ---
    const headersActuales = sheetReservas.getRange(1, 1, 1, sheetReservas.getLastColumn()).getValues()[0];
    const headersLower = headersActuales.map(h => h.toString().toLowerCase().trim());

    if (!headersLower.includes('id_solicitud_recurrente')) {
      // La columna no existe, crearla
      const nuevaCol = sheetReservas.getLastColumn() + 1;
      sheetReservas.getRange(1, nuevaCol).setValue('ID_Solicitud_Recurrente');
      Logger.log('✅ Columna ID_Solicitud_Recurrente creada en posición ' + nuevaCol);
    }

    // Mapeo de días: L=1, M=2, X=3, J=4, V=5, S=6, D=0
    const mapaDiasNum = { 'L': 1, 'M': 2, 'X': 3, 'J': 4, 'V': 5, 'S': 6, 'D': 0 };
    const mapaDiasLetra = { 1: 'L', 2: 'M', 3: 'X', 4: 'J', 5: 'V', 6: 'S', 0: 'D' };

    // Parsear días y tramos según el formato
    const diasSemanaStr = String(solicitud.dias_semana || '');
    let seleccionesMap = {}; // { 'L': ['T001', 'T002'], 'M': ['T003'], ... }

    if (diasSemanaStr.includes(':')) {
      // Formato nuevo: "L:T001,L:T002,M:T003"
      diasSemanaStr.split(',').forEach(item => {
        const [dia, tramo] = item.trim().split(':');
        if (dia && tramo) {
          const d = dia.toUpperCase();
          if (!seleccionesMap[d]) seleccionesMap[d] = [];
          seleccionesMap[d].push(tramo);
        }
      });
    } else {
      // Formato antiguo: "L,M,X" con un único tramo
      diasSemanaStr.split(',').forEach(dia => {
        const d = dia.trim().toUpperCase();
        if (d && mapaDiasNum[d] !== undefined) {
          seleccionesMap[d] = [solicitud.id_tramo];
        }
      });
    }

    const diasSeleccionados = Object.keys(seleccionesMap).map(d => mapaDiasNum[d]);

    const fechaInicio = new Date(solicitud.fecha_inicio);
    const fechaFin = new Date(solicitud.fecha_fin);

    // Obtener reservas existentes para verificar disponibilidad
    const ocupacion = {}; // "fecha|tramo" -> unidades ocupadas de este recurso
    (ctx ? ctx.reservas : getActiveReservations_()).forEach(r => {
      if (String(r.id_recurso) !== String(solicitud.id_recurso)) return;
      const k = r.fecha + '|' + String(r.id_tramo);
      ocupacion[k] = (ocupacion[k] || 0) + r.cantidad;
    });

    // Casillas bloqueadas en Disponibilidad ("1|T001" = lunes, T001)
    const bloqueadas = new Set(getBloqueos_()
      .filter(b => b.id_recurso.toLowerCase() === String(solicitud.id_recurso).trim().toLowerCase())
      .map(b => b.dia_semana + '|' + b.id_tramo));

    // Recursos agrupados (carros...): se comprueban las UNIDADES libres, no solo si hay alguna reserva
    // (los datos estáticos solo tienen los activos: uno en mantenimiento se busca en la hoja)
    const esEste = r => String(r.id_recurso).trim() === String(solicitud.id_recurso).trim();
    const { recursos, tramos } = getDatosEstaticos_();
    const recursoRec = recursos.find(esEste) || sheetToObjects(ss.getSheetByName(SHEETS.RECURSOS)).find(esEste);
    if (!recursoRec) throw new Error('El recurso ya no existe');
    const inicioTramo = {}; // id -> "HH:mm"
    tramos.forEach(t => { inicioTramo[String(t.id_tramo).trim()] = ('0' + String(t.hora_inicio || '')).slice(-5); });
    const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const agrupado = esRecursoAgrupado_(recursoRec);
    const capacidadRec = agrupado ? (parseInt(recursoRec.capacidad, 10) || 1) : 1;
    const cantidadRec = agrupado ? Math.max(1, parseInt(solicitud.cantidad, 10) || 1) : 1;

    // Obtener headers de la hoja de reservas para mapear columnas
    const headersReservas = sheetReservas.getRange(1, 1, 1, sheetReservas.getLastColumn()).getValues()[0];
    const headerMap = {};
    headersReservas.forEach((h, i) => {
      headerMap[h.toString().trim().toLowerCase()] = i;
    });

    let reservasCreadas = 0;
    let fechasSaltadas = [];
    const nuevasReservas = [];
    const reservasObjetos = [];

    Logger.log(`[generarReservas] Rango: ${Utilities.formatDate(fechaInicio, Session.getScriptTimeZone(), 'yyyy-MM-dd')} → ${Utilities.formatDate(fechaFin, Session.getScriptTimeZone(), 'yyyy-MM-dd')}`);
    Logger.log(`[generarReservas] seleccionesMap: ${JSON.stringify(seleccionesMap)}`);
    Logger.log(`[generarReservas] diasSeleccionados: ${JSON.stringify(diasSeleccionados)}`);

    // Iterar desde fecha inicio hasta fecha fin
    // (nunca antes de hoy: la solicitud puede aprobarse después de su fecha de inicio)
    let fechaActual = new Date(Math.max(fechaInicio.getTime(), Date.now()));
    fechaActual.setHours(0, 0, 0, 0);

    while (fechaActual <= fechaFin) {
      const diaSemana = fechaActual.getDay(); // 0=Domingo, 1=Lunes, etc.
      const diaLetra = mapaDiasLetra[diaSemana];

      if (diasSeleccionados.includes(diaSemana) && seleccionesMap[diaLetra]) {
        const fechaISO = Utilities.formatDate(fechaActual, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        const tramosParaEsteDia = seleccionesMap[diaLetra]; // Array de tramos

        for (const tramoActual of tramosParaEsteDia) {
          const inicio = inicioTramo[String(tramoActual).trim()];
          if (inicio === undefined) throw new Error('El tramo ' + tramoActual + ' ya no existe');
          if (inicio.length === 5 && fechaISO + ' ' + inicio < ahora) continue; // el de hoy ya ha empezado
          // Verificar si ya hay reservas para ese recurso/fecha/tramo
          const unidadesOcupadas = ocupacion[fechaISO + '|' + String(tramoActual)] || 0;
          const yaReservado = agrupado
            ? (unidadesOcupadas + cantidadRec > capacidadRec)
            : unidadesOcupadas > 0;

          if (bloqueadas.has((diaSemana || 7) + '|' + String(tramoActual).trim())) {
            fechasSaltadas.push(fechaISO + ' (' + tramoActual + ', bloqueado)');
          } else if (yaReservado) {
            fechasSaltadas.push(fechaISO + ' (' + tramoActual + ')');
          } else {
            // Generar ID único para la reserva
            const idReserva = 'RES-' + Utilities.getUuid().substring(0, 8).toUpperCase();

            // Fecha como mediodía UTC (consistente con crearNuevaReserva)
            // Evita desplazamientos de día por diferencias de timezone
            const fechaReserva = new Date(fechaISO + 'T12:00:00Z');

            // Crear fila de reserva
            const nuevaFila = new Array(headersReservas.length).fill('');

            if (headerMap['id_reserva'] !== undefined) nuevaFila[headerMap['id_reserva']] = idReserva;
            if (headerMap['id_recurso'] !== undefined) nuevaFila[headerMap['id_recurso']] = solicitud.id_recurso;
            if (headerMap['email_usuario'] !== undefined) nuevaFila[headerMap['email_usuario']] = solicitud.email_usuario;
            if (headerMap['fecha'] !== undefined) nuevaFila[headerMap['fecha']] = fechaReserva;
            if (headerMap['curso'] !== undefined) nuevaFila[headerMap['curso']] = '';
            if (headerMap['id_tramo'] !== undefined) nuevaFila[headerMap['id_tramo']] = tramoActual;
            if (headerMap['cantidad'] !== undefined) nuevaFila[headerMap['cantidad']] = cantidadRec;
            if (headerMap['estado'] !== undefined) nuevaFila[headerMap['estado']] = 'Confirmada';
            if (headerMap['notas'] !== undefined) nuevaFila[headerMap['notas']] = 'Reserva recurrente: ' + solicitud.id_solicitud;
            if (headerMap['timestamp'] !== undefined) nuevaFila[headerMap['timestamp']] = new Date();
            if (headerMap['id_solicitud_recurrente'] !== undefined) nuevaFila[headerMap['id_solicitud_recurrente']] = solicitud.id_solicitud;

            nuevasReservas.push(nuevaFila);
            // Objeto para devolver al frontend (mismo formato que getAdminData)
            reservasObjetos.push({
              ID_Reserva: idReserva,
              ID_Recurso: String(solicitud.id_recurso),
              Email_Usuario: String(solicitud.email_usuario),
              Fecha: fechaISO,
              Curso: '',
              ID_Tramo: String(tramoActual),
              Cantidad: cantidadRec,
              Estado: 'Confirmada',
              Notas: 'Reserva recurrente: ' + solicitud.id_solicitud,
              ID_Solicitud_Recurrente: String(solicitud.id_solicitud)
            });
            reservasCreadas++;
          }
        }
      }

      // Avanzar al siguiente día
      fechaActual.setDate(fechaActual.getDate() + 1);
    }

    // Insertar todas las reservas de una vez
    if (ctx) {
      ctx.filas.push(...nuevasReservas);
      reservasObjetos.forEach(r => ctx.reservas.push({ id_recurso: r.ID_Recurso, fecha: r.Fecha, id_tramo: r.ID_Tramo, cantidad: r.Cantidad }));
    } else {
      anadirFilas_(sheetReservas, nuevasReservas);
    }

    Logger.log(`✅ Generadas ${reservasCreadas} reservas. Saltadas: ${fechasSaltadas.length}`);

    return {
      success: true,
      reservasCreadas: reservasCreadas,
      fechasSaltadas: fechasSaltadas,
      reservas: reservasObjetos
    };

  } catch (error) {
    Logger.log('❌ Error en generarReservasDesdeRecurrente_: ' + error.message);
    return { success: false, error: error.message };
  }
}

/* ============================================
   CANCELAR RESERVAS RECURRENTES
   ============================================ */

/**
 * Elimina todas las reservas futuras de un grupo recurrente
 * @param {string} idSolicitud - ID de la solicitud recurrente
 */
// Envoltorio con LockService: evita dobles reservas / filas desplazadas si coincide con otra escritura
function cancelarGrupoRecurrente(idSolicitud) {
  return conLockScript_(() => cancelarGrupoRecurrenteSinLock_(idSolicitud));
}

// sinResolver: quien llama ya se encarga de marcar la solicitud como cancelada
function cancelarGrupoRecurrenteSinLock_(idSolicitud, sinResolver) {
  try {
    Logger.log('🗑️ Eliminando reservas del grupo recurrente: ' + idSolicitud);

    const userEmail = emailActual_();
    const auth = checkUserAuthorization_(userEmail);
    if (!auth.isAuthorized) throw new Error('No tienes acceso al sistema.');
    const esAdmin = auth.isAdmin;
    let fueraDePlazo = 0;
    const ss = getDB();
    const sheetReservas = ss.getSheetByName(SHEETS.RESERVAS);

    // Obtener headers
    const headers = sheetReservas.getRange(1, 1, 1, sheetReservas.getLastColumn()).getValues()[0];
    const colIdSolicitud = headers.findIndex(h => h.toString().toLowerCase().includes('id_solicitud_recurrente'));
    const colEmail = headers.findIndex(h => h.toString().toLowerCase().includes('email_usuario'));
    const colEstado = headers.findIndex(h => h.toString().toLowerCase() === 'estado');
    const colFecha = headers.findIndex(h => h.toString().toLowerCase() === 'fecha');
    const colTramo = headers.findIndex(h => h.toString().toLowerCase() === 'id_tramo');

    if (colIdSolicitud === -1) {
      throw new Error('La columna id_solicitud_recurrente no existe en la hoja de reservas');
    }

    const data = sheetReservas.getDataRange().getValues();
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);

    // Recolectar filas a eliminar (de abajo hacia arriba para no afectar índices)
    const filasAEliminar = [];

    for (let i = data.length - 1; i >= 1; i--) {
      const idSolReserva = data[i][colIdSolicitud];
      const emailReserva = data[i][colEmail];
      const estadoReserva = data[i][colEstado];
      const fechaReserva = new Date(data[i][colFecha]);

      const estadoNorm = String(estadoReserva || '').toLowerCase().trim();
      if (String(idSolReserva) === String(idSolicitud) &&
          estadoNorm === 'confirmada' &&
          fechaReserva >= hoy) {

        // Verificar que el usuario es el dueño o es admin
        if (String(emailReserva || '').toLowerCase() !== String(userEmail).toLowerCase() && !esAdmin) {
          continue; // Saltar reservas de otros usuarios si no es admin
        }

        // Mismo plazo que al cancelar una sola (horas_cancelacion)
        if (!esAdmin && motivoBloqueoCancelacion_(data[i][colFecha], data[i][colTramo])) {
          fueraDePlazo++;
          continue;
        }

        // Agregar fila a la lista de eliminación
        filasAEliminar.push(i + 1); // +1 porque los índices de Sheets son 1-based
      }
    }

    // Eliminar filas de abajo hacia arriba (ya están ordenadas así)
    borrarFilas_(sheetReservas, filasAEliminar);
    const eliminadas = filasAEliminar.length;

    // Si no, la recurrencia seguiría "Aprobada" y bloqueando su hueco para otras solicitudes
    if (eliminadas > 0 && !sinResolver) {
      const sheetSol = getOrCreateSheetSolicitudesRecurrentes();
      const dataSol = sheetSol.getDataRange().getValues();
      const i = dataSol.findIndex((f, n) => n > 0 && String(f[COLS_SOLICITUDES.ID_SOLICITUD]) === String(idSolicitud));
      if (i > 0 && dataSol[i][COLS_SOLICITUDES.ESTADO] === 'Aprobada' &&
          (esAdmin || String(dataSol[i][COLS_SOLICITUDES.EMAIL_USUARIO]).toLowerCase() === String(userEmail).toLowerCase())) {
        resolverSolicitud_(sheetSol, i + 1, 'Cancelada', userEmail, 'Cancelada desde Mis Reservas');
      }
    }

    Logger.log(`✅ Eliminadas ${eliminadas} reservas del grupo ${idSolicitud}`);

    return {
      success: true,
      message: `Se han eliminado ${eliminadas} reservas futuras` +
        (fueraDePlazo ? `. ${fueraDePlazo} se mantienen porque ya no están en plazo de cancelación` : ''),
      canceladas: eliminadas,
      mantenidas: fueraDePlazo
    };

  } catch (error) {
    Logger.log('❌ Error en cancelarGrupoRecurrente: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Elimina un tramo específico de una recurrencia aprobada
 * Si era el último tramo, cancela la recurrencia completa
 * @param {string} idSolicitud - ID de la solicitud recurrente
 * @param {string} diaLetra - Letra del día (L, M, X, J, V, S, D)
 * @param {string} idTramo - ID del tramo a eliminar
 */
// Envoltorio con LockService: evita dobles reservas / filas desplazadas si coincide con otra escritura
function eliminarTramoDeRecurrencia(idSolicitud, diaLetra, idTramo) {
  return conLockScript_(() => eliminarTramoDeRecurrenciaSinLock_(idSolicitud, diaLetra, idTramo));
}

function eliminarTramoDeRecurrenciaSinLock_(idSolicitud, diaLetra, idTramo) {
  try {
    Logger.log(`🔧 Eliminando tramo ${diaLetra}:${idTramo} de recurrencia ${idSolicitud}`);

    const adminEmail = emailActual_();
    if (!checkIfAdmin_(adminEmail)) {
      throw new Error('No tienes permisos para esta acción');
    }

    // 1. Buscar la solicitud
    const sheet = getOrCreateSheetSolicitudesRecurrentes();
    const data = sheet.getDataRange().getValues();

    let filaIndex = -1;
    let solicitud = null;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][COLS_SOLICITUDES.ID_SOLICITUD]) === String(idSolicitud)) {
        filaIndex = i + 1;
        solicitud = {
          dias_semana: String(data[i][COLS_SOLICITUDES.DIAS_SEMANA] || ''),
          estado: String(data[i][COLS_SOLICITUDES.ESTADO] || '')
        };
        break;
      }
    }

    if (!solicitud) throw new Error('Solicitud no encontrada');
    if (solicitud.estado !== 'Aprobada') throw new Error('Solo se pueden modificar solicitudes aprobadas');

    // 2. Parsear dias_semana y eliminar el par día:tramo
    const diasStr = solicitud.dias_semana;
    let items = [];

    if (diasStr.includes(':')) {
      items = diasStr.split(',').map(s => s.trim()).filter(s => s);
    } else {
      // Formato antiguo: convertir a formato nuevo para poder eliminar
      items = diasStr.split(',').map(d => {
        const dd = d.trim().toUpperCase();
        return dd ? `${dd}:${idTramo}` : '';
      }).filter(s => s);
    }

    const target = `${diaLetra.toUpperCase()}:${idTramo}`;
    const itemsNuevos = items.filter(item => item.toUpperCase() !== target.toUpperCase());

    if (itemsNuevos.length === items.length) {
      throw new Error(`El tramo ${diaLetra}:${idTramo} no existe en esta recurrencia`);
    }

    // 3. Eliminar reservas futuras de ese día+tramo específico
    const mapaDiasNum = { 'L': 1, 'M': 2, 'X': 3, 'J': 4, 'V': 5, 'S': 6, 'D': 0 };
    const diaSemanaNum = mapaDiasNum[diaLetra.toUpperCase()];

    const ss = getDB();
    const sheetReservas = ss.getSheetByName(SHEETS.RESERVAS);
    const headers = sheetReservas.getRange(1, 1, 1, sheetReservas.getLastColumn()).getValues()[0];
    const colIdSolicitud = headers.findIndex(h => h.toString().toLowerCase().includes('id_solicitud_recurrente'));
    const colIdTramo = headers.findIndex(h => h.toString().toLowerCase() === 'id_tramo');
    const colEstado = headers.findIndex(h => h.toString().toLowerCase() === 'estado');
    const colFecha = headers.findIndex(h => h.toString().toLowerCase() === 'fecha');

    const dataReservas = sheetReservas.getDataRange().getValues();
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);

    const filasAEliminar = [];
    for (let i = dataReservas.length - 1; i >= 1; i--) {
      const idSolReserva = String(dataReservas[i][colIdSolicitud] || '');
      const tramoReserva = String(dataReservas[i][colIdTramo] || '').trim();
      const estadoReserva = String(dataReservas[i][colEstado] || '').toLowerCase().trim();
      const fechaReserva = new Date(dataReservas[i][colFecha]);

      if (idSolReserva === String(idSolicitud) &&
          tramoReserva === String(idTramo) &&
          estadoReserva === 'confirmada' &&
          fechaReserva >= hoy &&
          fechaReserva.getDay() === diaSemanaNum) {
        filasAEliminar.push(i + 1);
      }
    }

    borrarFilas_(sheetReservas, filasAEliminar);

    Logger.log(`✅ Eliminadas ${filasAEliminar.length} reservas de ${diaLetra}:${idTramo}`);

    // 4. Actualizar o cancelar la recurrencia
    let recurrenciaCancelada = false;

    if (itemsNuevos.length === 0) {
      // No quedan tramos: cancelar la recurrencia completa
      resolverSolicitud_(sheet, filaIndex, 'Cancelada', adminEmail, 'Cancelada al eliminar último tramo');
      recurrenciaCancelada = true;
      Logger.log('🚫 Recurrencia cancelada: no quedan tramos');
    } else {
      // Actualizar dias_semana con los items restantes
      sheet.getRange(filaIndex, COLS_SOLICITUDES.DIAS_SEMANA + 1).setValue(itemsNuevos.join(','));
      Logger.log(`📝 dias_semana actualizado: ${itemsNuevos.join(',')}`);
    }

    return {
      success: true,
      message: recurrenciaCancelada
        ? 'Último tramo eliminado. Recurrencia cancelada.'
        : `Tramo eliminado. Quedan ${itemsNuevos.length} tramo(s).`,
      reservasEliminadas: filasAEliminar.length,
      recurrenciaCancelada: recurrenciaCancelada,
      diasSemanaActualizado: itemsNuevos.join(',')
    };

  } catch (error) {
    Logger.log('❌ Error en eliminarTramoDeRecurrencia: ' + error.message);
    return { success: false, error: error.message };
  }
}

/* ============================================
   CREAR RESERVA RECURRENTE DIRECTAMENTE (ADMIN)
   ============================================ */

/**
 * Crea una reserva recurrente directamente sin pasar por solicitud (solo admin)
 * @param {Object} datos - Datos de la reserva
 */
function crearRecurrenteDirecta(datos) {
  try {
    const adminEmail = emailActual_();

    // Verificar que es admin
    if (!checkIfAdmin_(adminEmail)) {
      throw new Error('No tienes permisos para esta acción');
    }

    Logger.log('📝 Admin creando reserva recurrente directa: ' + JSON.stringify(datos));

    // Crear una solicitud ya aprobada
    const ss = getDB();
    const recursos = sheetToObjects(ss.getSheetByName(SHEETS.RECURSOS));
    const recurso = recursos.find(r => String(r.id_recurso) === String(datos.id_recurso));
    if (!recurso) throw new Error('Recurso no encontrado');

    // Formato de dias_semana: "V:T001,V:T002,L:T001" (día:tramo)
    // Extraer el primer tramo para mostrar en la solicitud
    const diasStr = Array.isArray(datos.dias_semana) ? datos.dias_semana.join(',') : (datos.dias_semana || '');
    let primerTramoId = datos.id_tramo || '';

    // Si el formato incluye tramos (nuevo formato: "L:T001,M:T002")
    if (diasStr.includes(':')) primerTramoId = diasStr.split(',')[0].split(':')[1] || primerTramoId;
    const nombreTramo = tramosLegibles_(diasStr) || obtenerNombresTramos_([primerTramoId])[0];

    // Email del usuario beneficiario (puede ser otro usuario o el admin)
    const emailBeneficiario = datos.email_usuario || adminEmail;

    // Obtener nombre del beneficiario
    const nombreBeneficiario = getDatosEstaticos_().usuariosMap[emailBeneficiario.toLowerCase()] || emailBeneficiario;

    // Generar ID
    const idSolicitud = 'SOL-' + Utilities.getUuid().substring(0, 8).toUpperCase();

    const fechaInicio = datos.fecha_inicio ? new Date(datos.fecha_inicio) : new Date();
    const fechaFin = new Date(datos.fecha_fin);
    if (!(fechaFin.getTime() >= new Date().setHours(0, 0, 0, 0))) throw new Error('La fecha de finalización ya ha pasado');

    // Crear solicitud ya aprobada
    const sheet = getOrCreateSheetSolicitudesRecurrentes();
    const nuevaFila = [
      idSolicitud,
      datos.id_recurso,
      recurso.nombre,
      emailBeneficiario,
      nombreBeneficiario,
      diasStr,
      primerTramoId,
      nombreTramo,
      fechaInicio,
      fechaFin,
      textoSeguro_(datos.motivo || 'Creada directamente por administrador'),
      'Aprobada',
      new Date(),
      new Date(),
      adminEmail,
      textoSeguro_(datos.notas_admin || 'Creación directa'),
      normalizarCantidadRecurrente_(recurso, datos.cantidad)
    ];

    // Generar las reservas
    const solicitud = {
      id_solicitud: idSolicitud,
      id_recurso: datos.id_recurso,
      email_usuario: emailBeneficiario,
      dias_semana: diasStr,
      id_tramo: primerTramoId, // Se usa para formato antiguo, el nuevo usa dias_semana
      fecha_inicio: fechaInicio,
      fecha_fin: fechaFin,
      cantidad: nuevaFila[COLS_SOLICITUDES.CANTIDAD]
    };

    const resultado = generarReservasDesdeRecurrente_(solicitud);

    if (!resultado.success) {
      throw new Error(resultado.error);
    }
    if (resultado.reservasCreadas === 0) {
      throw new Error(resultado.fechasSaltadas.length
        ? 'No se ha creado ninguna reserva: todas las sesiones estaban ocupadas o bloqueadas.'
        : 'No se ha creado ninguna reserva: revisa las fechas y los tramos elegidos.');
    }

    // La recurrencia se registra solo si de verdad ha generado reservas
    sheet.appendRow(nuevaFila);


    Logger.log(`✅ Reserva recurrente directa creada: ${resultado.reservasCreadas} reservas`);

    return {
      success: true,
      id_solicitud: idSolicitud,
      reservasCreadas: resultado.reservasCreadas,
      fechasSaltadas: resultado.fechasSaltadas,
      reservas: resultado.reservas || [],
      message: `Reserva recurrente creada. ${resultado.reservasCreadas} reservas generadas.`
    };

  } catch (error) {
    Logger.log('❌ Error en crearRecurrenteDirecta: ' + error.message);
    return { success: false, error: error.message };
  }
}

/* ============================================
   OBTENER CONFLICTOS PARA NUEVA RECURRENCIA
   ============================================ */

/**
 * Obtiene los conflictos para un recurso específico:
 * - Recurrencias aprobadas existentes (día:tramo ocupados)
 * - Disponibilidad del recurso (día:tramo no permitidos)
 *
 * @param {string} idRecurso - ID del recurso
 * @returns {Object} { recurrenciasOcupadas: [{dia, tramo, usuario}], nodisponibles: [{dia, tramo}] }
 */
function getConflictosRecurrencia(idRecurso) {
  try {
    if (!checkUserAuthorization_(emailActual_()).isAuthorized) throw new Error('No tienes acceso al sistema.');
    const ss = getDB();
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);

    // 1. RECURRENCIAS APROBADAS ACTIVAS para este recurso
    const sheetSolicitudes = getOrCreateSheetSolicitudesRecurrentes();
    let recurrenciasOcupadas = [];

    if (sheetSolicitudes && sheetSolicitudes.getLastRow() > 1) {
      const solicitudes = sheetToObjects(sheetSolicitudes);

      // Filtrar solo aprobadas, del mismo recurso, y que no hayan terminado
      const activas = solicitudes.filter(sol => {
        if (String(sol.id_recurso) !== String(idRecurso)) return false;
        if ((sol.estado || '').toLowerCase() !== 'aprobada') return false;

        // Verificar que la fecha_fin sea >= hoy
        const fechaFin = sol.fecha_fin ? new Date(sol.fecha_fin) : null;
        if (fechaFin && fechaFin < hoy) return false;

        return true;
      });

      // Extraer día:tramo de cada recurrencia activa
      activas.forEach(sol => {
        const diasSemanaStr = sol.dias_semana || '';

        if (diasSemanaStr.includes(':')) {
          // Formato nuevo: "V:T001,L:T002"
          diasSemanaStr.split(',').forEach(item => {
            const [dia, tramo] = item.trim().split(':');
            if (dia && tramo) {
              recurrenciasOcupadas.push({
                dia: dia.toUpperCase(),
                tramo: tramo,
                usuario: sol.nombre_usuario || sol.email_usuario,
                idSolicitud: sol.id_solicitud,
                cantidad: parseInt(sol.cantidad, 10) || 1
              });
            }
          });
        } else {
          // Formato antiguo: "L,M,X" con un único tramo
          const tramo = sol.id_tramo;
          diasSemanaStr.split(',').forEach(d => {
            const dia = d.trim().toUpperCase();
            if (dia && tramo) {
              recurrenciasOcupadas.push({
                dia: dia,
                tramo: tramo,
                usuario: sol.nombre_usuario || sol.email_usuario,
                idSolicitud: sol.id_solicitud,
                cantidad: parseInt(sol.cantidad, 10) || 1
              });
            }
          });
        }
      });
    }

    // 2. DISPONIBILIDAD DEL RECURSO (qué día:tramo están bloqueados)
    const sheetDisp = ss.getSheetByName(SHEETS.DISPONIBILIDAD);
    let nodisponibles = [];

    if (sheetDisp && sheetDisp.getLastRow() > 1) {
      const disponibilidad = sheetToObjects(sheetDisp);

      // Mapeo de día de semana a letra
      const diasMap = {
        'lunes': 'L', 'martes': 'M', 'miércoles': 'X', 'miercoles': 'X',
        'jueves': 'J', 'viernes': 'V', 'sábado': 'S', 'sabado': 'S', 'domingo': 'D',
        'l': 'L', 'm': 'M', 'x': 'X', 'j': 'J', 'v': 'V', 's': 'S', 'd': 'D'
      };

      disponibilidad.forEach(d => {
        if (String(d.id_recurso) !== String(idRecurso)) return;

        const esBloqueado = !estaPermitido_(d.permitido);

        if (esBloqueado) {
          const diaRaw = String(d.dia_semana || '').toLowerCase().trim();
          const dia = diasMap[diaRaw.replace(/^\d+\s*/, '')] || diaRaw.toUpperCase().charAt(0);
          const tramo = d.id_tramo;

          if (dia && tramo) {
            nodisponibles.push({
              dia: dia,
              tramo: tramo,
              razon: d.razon_bloqueo || 'No disponible'
            });
          }
        }
      });
    }

    Logger.log(`📋 Conflictos para ${idRecurso}: ${recurrenciasOcupadas.length} recurrencias, ${nodisponibles.length} no disponibles`);

    return {
      success: true,
      recurrenciasOcupadas: recurrenciasOcupadas,
      nodisponibles: nodisponibles
    };

  } catch (error) {
    Logger.log('❌ Error en getConflictosRecurrencia: ' + error.message);
    return { success: false, error: error.message, recurrenciasOcupadas: [], nodisponibles: [] };
  }
}

/* ============================================
   EMAILS DE NOTIFICACIÓN
   ============================================ */

/**
 * Email al admin cuando hay nueva solicitud
 */
function enviarEmailNuevaSolicitudRecurrente_(datos) {
  try {
    const adminEmail = getConfigValue_('email_admin', '');
    if (!adminEmail) {
      Logger.log('⚠️ No hay email de admin configurado');
      return;
    }

    const diasLegibles = diasLegibles_(datos.dias);

    const fechaFinFormateada = Utilities.formatDate(new Date(datos.fechaFin), Session.getScriptTimeZone(), 'dd/MM/yyyy');

    // URL para aprobar directamente desde el email
    const urlApp = ScriptApp.getService().getUrl();
    const urlAprobar = `${urlApp}?action=aprobar_recurrente&id=${datos.id}&f=${firmarTexto_('rec|' + datos.id)}`;

    const asunto = `🔄 Nueva solicitud de reserva recurrente - ${datos.recurso}`;
    const cuerpo = `
      <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
        <h2 style="color: #f59e0b; margin-top: 0;">🔄 Nueva Solicitud de Reserva Recurrente</h2>

        <p><strong>${escHtml_(datos.usuario)}</strong> (${escHtml_(datos.email)}) ha solicitado una reserva recurrente:</p>

        <table style="width: 100%; border-collapse: collapse; margin: 20px 0;">
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Recurso</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${escHtml_(datos.recurso)}</td>
          </tr>
          <tr>
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Días</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${diasLegibles}</td>
          </tr>
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Tramo</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${escHtml_(tramosLegibles_(datos.dias, datos.tramo))}</td>
          </tr>
          <tr>
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Hasta</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${fechaFinFormateada}</td>
          </tr>
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Motivo</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${escHtml_(datos.motivo)}</td>
          </tr>
          ${datos.cantidad > 1 ? `<tr>
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Cantidad</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${datos.cantidad} unidades por sesión</td>
          </tr>` : ''}
        </table>

        <div style="text-align: center; margin: 25px 0;">
          <a href="${urlAprobar}" style="display: inline-block; padding: 12px 24px; background-color: #10b981; color: white; text-decoration: none; border-radius: 8px; font-weight: bold; margin-right: 10px;">✓ Aprobar Solicitud</a>
        </div>

        <p style="color: #6b7280; font-size: 0.9em;">O accede al panel de administración para más opciones (rechazar, añadir notas, etc.)</p>
      </div>
    `;

    MailApp.sendEmail({
      to: adminEmail,
      subject: asunto,
      htmlBody: cuerpo
    });

    Logger.log('📧 Email de nueva solicitud enviado a: ' + adminEmail);

  } catch (error) {
    Logger.log('❌ Error enviando email de solicitud: ' + error.message);
  }
}

/**
 * Email al usuario cuando se aprueba su solicitud
 */
function enviarEmailSolicitudAprobada_(datos) {
  try {
    const diasLegibles = diasLegibles_(datos.dias);

    const fechaFinFormateada = Utilities.formatDate(new Date(datos.fechaFin), Session.getScriptTimeZone(), 'dd/MM/yyyy');

    const asunto = `✅ Solicitud de reserva recurrente aprobada - ${datos.recurso}`;
    const cuerpo = `
      <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
        <h2 style="color: #10b981; margin-top: 0;">✅ Solicitud Aprobada</h2>

        <p>Hola ${escHtml_(datos.nombre)},</p>

        <p>Tu solicitud de reserva recurrente ha sido <strong style="color: #10b981;">aprobada</strong>.</p>

        <table style="width: 100%; border-collapse: collapse; margin: 20px 0;">
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Recurso</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${escHtml_(datos.recurso)}</td>
          </tr>
          <tr>
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Días</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${diasLegibles}</td>
          </tr>
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Tramo</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${escHtml_(tramosLegibles_(datos.dias, datos.tramo))}</td>
          </tr>
          <tr>
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Hasta</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${fechaFinFormateada}</td>
          </tr>
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Reservas creadas</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${datos.reservasCreadas}</td>
          </tr>
        </table>

        ${datos.fechasSaltadas && datos.fechasSaltadas.length > 0 ? `
          <p style="color: #f59e0b;">⚠️ Algunas sesiones ya estaban ocupadas o bloqueadas y se han saltado: ${datos.fechasSaltadas.join(', ')}</p>
        ` : ''}

        ${datos.notas ? `<p><strong>Notas del administrador:</strong> ${escHtml_(datos.notas)}</p>` : ''}

        <p style="color: #6b7280;">Puedes ver y gestionar tus reservas desde "Mis Reservas".</p>
      </div>
    `;

    MailApp.sendEmail({
      to: datos.email,
      subject: asunto,
      htmlBody: cuerpo
    });

    Logger.log('📧 Email de aprobación enviado a: ' + datos.email);

  } catch (error) {
    Logger.log('❌ Error enviando email de aprobación: ' + error.message);
  }
}

/**
 * Email al usuario cuando se rechaza su solicitud
 */
function enviarEmailSolicitudRechazada_(datos) {
  try {
    const asunto = `❌ Solicitud de reserva recurrente rechazada - ${datos.recurso}`;
    const cuerpo = `
      <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
        <h2 style="color: #ef4444; margin-top: 0;">❌ Solicitud Rechazada</h2>

        <p>Hola ${escHtml_(datos.nombre)},</p>

        <p>Lamentamos informarte que tu solicitud de reserva recurrente ha sido <strong style="color: #ef4444;">rechazada</strong>.</p>

        <table style="width: 100%; border-collapse: collapse; margin: 20px 0;">
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Recurso</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${escHtml_(datos.recurso)}</td>
          </tr>
          <tr>
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Días solicitados</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${diasLegibles_(datos.dias)}</td>
          </tr>
          <tr style="background: #f3f4f6;">
            <td style="padding: 10px; border: 1px solid #e5e7eb;"><strong>Tramo</strong></td>
            <td style="padding: 10px; border: 1px solid #e5e7eb;">${escHtml_(tramosLegibles_(datos.dias, datos.tramo))}</td>
          </tr>
        </table>

        <p><strong>Motivo del rechazo:</strong></p>
        <p style="background: #fef2f2; padding: 15px; border-radius: 8px; border-left: 4px solid #ef4444;">
          ${escHtml_(datos.motivo)}
        </p>

        <p style="color: #6b7280;">Si tienes dudas, contacta con el administrador.</p>
      </div>
    `;

    MailApp.sendEmail({
      to: datos.email,
      subject: asunto,
      htmlBody: cuerpo
    });

    Logger.log('📧 Email de rechazo enviado a: ' + datos.email);

  } catch (error) {
    Logger.log('❌ Error enviando email de rechazo: ' + error.message);
  }
}

/* ============================================
   UTILIDADES
   ============================================ */

/**
 * Verifica si un usuario es administrador
 */
function checkIfAdmin_(email) {
  // Misma regla que el resto de la app (respeta 'Activo'; antes un admin desactivado seguía pasando)
  if (!email) return false;
  return checkUserAuthorization_(email).isAdmin === true;
}
