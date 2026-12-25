/**
 * SISTEMA DE RESERVAS - CÓDIGO PRINCIPAL
 * Versión: ver APP_VERSION (historial en CHANGELOG.md)
 * 
 * Este archivo contiene las funciones principales del sistema.
 * Las funciones de administración están en AdminFunctions.gs
 * Las funciones de setup están en Setup.gs
 */

// Versión de la aplicación (se muestra al pie de la página)
const APP_VERSION = '1.7.0';

function getDB() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/* ============================================
   CONSTANTES
   ============================================ */

const SHEETS = {
  RECURSOS: "Recursos",
  TRAMOS: "Tramos",
  DISPONIBILIDAD: "Disponibilidad",
  RESERVAS: "Reservas",
  USUARIOS: "Usuarios",
  CURSOS: "Cursos",
  INCIDENCIAS: 'INCIDENCIAS',
  CONFIG: 'Config'
};

const CACHE_KEYS = {
  DISPONIBILIDAD: 'BLOQUEOS_V1',
  CONFIGURACION: "configuracion_v1"
};

const CACHE_TIMES = {
  DISPONIBILIDAD: 1800
};


/* ============================================
   MENÚ DINÁMICO Y ACTIVACIÓN DEL SISTEMA
   ============================================ */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const isInstalled = props.getProperty('SETUP_COMPLETED') === 'true';

  const menu = ui.createMenu('🗓️ Sistema de Reservas');

  if (!isInstalled) {
    // NO INSTALADO -> Mostrar instrucciones
    menu.addItem('🚀 Instrucciones de Instalación', 'mostrarInstruccionesSidebar');
    menu.addToUi();

    // Toast discreto
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'Haz clic en "🗓️ Sistema de Reservas" para ver cómo activar el sistema',
      '⚠️ Sistema sin activar',
      15
    );

  } else {
    // YA INSTALADO -> Menú normal
    menu.addItem('🔗 Ver URL de acceso', 'mostrarURLRapido');
    menu.addSeparator();
    menu.addItem('⚙️ Cambiar URL manualmente', 'cambiarURLManual');
    menu.addToUi();
  }
}

function mostrarInstruccionesSidebar() {
  const html = HtmlService.createTemplateFromFile('Sidebar').evaluate()
    .setTitle('🚀 Guía de Instalación')
    .setWidth(420);

  SpreadsheetApp.getUi().showSidebar(html);
}

function mostrarURLRapido() {
  const props = PropertiesService.getScriptProperties();
  const url = props.getProperty('WEB_APP_URL');

  if (!url) {
    SpreadsheetApp.getUi().alert(
      '⚠️ Sistema no activado',
      'Primero debes activar el sistema desde el menú.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  const fechaActivacion = props.getProperty('FECHA_ACTIVACION');
  const fecha = fechaActivacion ? new Date(fechaActivacion).toLocaleDateString('es-ES') : 'Desconocida';

  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head>
        <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap" rel="stylesheet">
        <script src="https://code.iconify.design/iconify-icon/1.0.7/iconify-icon.min.js"></script>
        <style>
          body { font-family: 'Inter', sans-serif; margin: 0; padding: 24px; background: #f9fafb; }
          .container { max-width: 600px; margin: 0 auto; background: white; border-radius: 16px; padding: 28px; box-shadow: 0 4px 6px rgba(0,0,0,0.1); }
          h3 { margin: 0 0 12px 0; color: #2563eb; font-size: 24px; display: flex; align-items: center; gap: 10px; }
          p { color: #6b7280; font-size: 15px; margin: 0 0 20px 0; }
          .url-box { background: #f3f4f6; padding: 14px; border-radius: 10px; border: 2px solid #e5e7eb; margin-bottom: 20px; word-break: break-all; font-family: monospace; font-size: 13px; color: #374151; cursor: pointer; line-height: 1.6; }
          .url-box:hover { background: #e5e7eb; }
          .button-group { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 20px; }
          .btn { padding: 14px 20px; border-radius: 10px; font-weight: 600; text-decoration: none; text-align: center; cursor: pointer; border: none; font-size: 15px; transition: all 0.2s; display: flex; align-items: center; justify-content: center; gap: 8px; }
          .btn-success { background: #10b981; color: white; }
          .btn-success:hover { background: #059669; }
          .btn-primary { background: #2563eb; color: white; }
          .btn-primary:hover { background: #1d4ed8; }
          .info { margin-top: 24px; padding: 16px; background: #f9fafb; border-radius: 10px; font-size: 14px; color: #6b7280; line-height: 1.6; }
          .info strong { color: #374151; }
        </style>
      </head>
      <body>
        <div class="container">
          <h3>
            <iconify-icon icon="mdi:link-variant" width="28"></iconify-icon>
            URL del Sistema de Reservas
          </h3>
          <p>Comparte este enlace con los usuarios:</p>
          
          <div class="url-box" onclick="copiarURL()" id="urlBox">
            ${url}
          </div>

          <div class="button-group">
            <button class="btn btn-success" onclick="copiarURL()" id="btnCopiar">
              <iconify-icon icon="mdi:content-copy" width="20"></iconify-icon>
              Copiar URL
            </button>
            
            <a href="${url}" target="_blank" class="btn btn-primary">
              <iconify-icon icon="mdi:open-in-new" width="20"></iconify-icon>
              Abrir Aplicación
            </a>
          </div>

          <div class="info">
            <strong>📅 Activado el:</strong> ${fecha}<br><br>
            <strong>💡 Nota:</strong> Si actualizas el código, recuerda crear una nueva versión desde el editor de Apps Script.
          </div>
        </div>

        <script>
          function copiarURL() {
            const url = "${url}";
            
            if (navigator.clipboard) {
              navigator.clipboard.writeText(url).then(() => {
                mostrarCopiado();
              }).catch(() => {
                copiarFallback(url);
              });
            } else {
              copiarFallback(url);
            }
          }
          
          function copiarFallback(url) {
            const textarea = document.createElement('textarea');
            textarea.value = url;
            textarea.style.position = 'fixed';
            textarea.style.opacity = '0';
            document.body.appendChild(textarea);
            textarea.select();
            
            try {
              document.execCommand('copy');
              mostrarCopiado();
            } catch(e) {
              alert('Por favor, copia manualmente la URL');
            }
            
            document.body.removeChild(textarea);
          }

          function mostrarCopiado() {
            const btn = document.getElementById('btnCopiar');
            const originalHTML = btn.innerHTML;
            
            btn.innerHTML = '<iconify-icon icon="mdi:check" width="20"></iconify-icon> ¡Copiado!';
            btn.style.background = '#059669';
            
            setTimeout(() => {
              btn.innerHTML = originalHTML;
              btn.style.background = '#10b981';
            }, 2000);
          }
        </script>
      </body>
    </html>
  `).setWidth(650).setHeight(400);

  SpreadsheetApp.getUi().showModalDialog(html, '🔗 URL de Acceso');
}

function cambiarURLManual() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const urlActual = props.getProperty('WEB_APP_URL') || 'No configurada';

  const prompt = ui.prompt(
    '⚙️ Cambiar URL',
    `URL actual:\n${urlActual}\n\nPega la nueva URL:`,
    ui.ButtonSet.OK_CANCEL
  );

  if (prompt.getSelectedButton() == ui.Button.OK) {
    const url = prompt.getResponseText().trim();

    if (url.includes('script.google.com') && url.includes('/exec')) {
      props.setProperty('WEB_APP_URL', url);
      props.setProperty('FECHA_ACTIVACION', new Date().toISOString());
      ui.alert('✅ URL actualizada correctamente.');
    } else {
      ui.alert('❌ URL inválida. Debe ser una URL de Apps Script que termine en /exec');
    }
  }
}


/* ============================================
   UTILIDADES GENERALES
   ============================================ */

function sheetToObjects(sheet) {
  if (!sheet) {
    Logger.log("Error en sheetToObjects: Se recibió una hoja nula.");
    return [];
  }
  const numRows = sheet.getLastRow();
  if (numRows < 2) {
    Logger.log(`Aviso en sheetToObjects: La hoja '${sheet.getName()}' tiene pocos datos.`);
    return [];
  }
  const numCols = sheet.getLastColumn();
  const data = sheet.getRange(1, 1, numRows, numCols).getValues();
  const headers = data.shift().map(h => h.toString().trim().toLowerCase());

  const ss = getDB();
  const spreadsheetTimezone = ss.getSpreadsheetTimeZone();

  return data.map(row => filaAObjeto_(row, headers, spreadsheetTimezone));
}

function filaAObjeto_(row, headers, tz) {
  const obj = {};
  headers.forEach((header, index) => {
    const value = row[index];
    if (value instanceof Date) {
      if (header === 'fecha') obj[header] = formatearFecha_(value, tz, "yyyy-MM-dd");
      else if (header === 'hora_inicio' || header === 'hora_fin') obj[header] = formatearFecha_(value, tz, "HH:mm");
      else obj[header] = value.toISOString();
    } else {
      obj[header] = value;
    }
  });
  return obj;
}

// Utilities.formatDate es una llamada lenta y las mismas fechas se repiten mucho: se memoriza por petición
const FORMATOS_FECHA_ = {};
function formatearFecha_(fecha, tz, formato) {
  const clave = formato + '|' + tz + '|' + fecha.getTime();
  if (FORMATOS_FECHA_[clave] === undefined) FORMATOS_FECHA_[clave] = Utilities.formatDate(fecha, tz, formato);
  return FORMATOS_FECHA_[clave];
}

// Memoria de la petición en curso (cada ejecución de Apps Script empieza vacía).
// Evita releer la misma hoja o caché varias veces; purgarCache() la vacía.
let MEMO_ = { auth: {}, estaticos: null, config: null };

// Un texto que empieza por "=" se guardaría como fórmula en la hoja: se fuerza a texto
function textoSeguro_(v) {
  return (typeof v === 'string' && v.charAt(0) === '=') ? "'" + v : v;
}

// Guarda en caché lo leído de la hoja solo si nadie ha purgado mientras se leía:
// si no, una lectura lenta volvería a dejar en caché los datos antiguos.
function versionCache_() {
  return CacheService.getScriptCache().get('VERSION_CACHE') || '';
}

function guardarEnCache_(clave, valor, segundos, version) {
  try {
    if (versionCache_() === version) CacheService.getScriptCache().put(clave, JSON.stringify(valor), segundos);
  } catch (e) {
    Logger.log('⚠️ No se pudo guardar en caché ' + clave + ': ' + e.message);
  }
}

/* ===========================================
   SISTEMA DE AUTORIZACIÓN (BLINDADO)
   =========================================== */
function checkUserAuthorization_(emailUser) {
  const clave = String(emailUser || '').toLowerCase().trim();
  if (!MEMO_.auth[clave]) MEMO_.auth[clave] = leerAutorizacion_(emailUser);
  return MEMO_.auth[clave];
}

function leerAutorizacion_(emailUser) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(SHEETS.USUARIOS);

    // Si no existe la hoja, pánico (nadie entra)
    if (!sheet) {
      console.error("ERROR CRÍTICO: No existe hoja Usuarios");
      return { isAuthorized: false, isAdmin: false, error: "Falta hoja Usuarios" };
    }

    // Sin email de sesión no se puede identificar a nadie (evita que una fila vacía "coincida")
    if (!emailUser || !String(emailUser).trim()) {
      return { isAuthorized: false, isAdmin: false, error: "EMAIL_NO_DISPONIBLE" };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return { isAuthorized: false, isAdmin: false }; // Hoja vacía

    const headers = data[0].map(h => h.toString().toLowerCase().trim());

    // 1. BUSCAR COLUMNA EMAIL (Flexible)
    // Buscamos 'email', 'email_usuario', 'correo', etc.
    let colEmail = headers.indexOf('email_usuario');
    if (colEmail === -1) colEmail = headers.indexOf('email'); // <--- AQUÍ ESTABA EL FALLO
    if (colEmail === -1) colEmail = headers.indexOf('correo');

    // 2. BUSCAR COLUMNA ADMIN (Flexible)
    let colAdmin = headers.indexOf('admin');
    if (colAdmin === -1) colAdmin = headers.indexOf('administrador');
    if (colAdmin === -1) colAdmin = headers.indexOf('rol'); // Por si acaso

    // 3. BUSCAR COLUMNA ACTIVO (Flexible)
    let colActivo = headers.indexOf('activo');

    // Si no encontramos la columna Email, no podemos validar nada
    if (colEmail === -1) {
      console.error("No se encuentra la columna Email en Usuarios");
      return { isAuthorized: false, isAdmin: false, error: "Columna Email no encontrada" };
    }

    // 4. BARRIDO DE USUARIOS
    // Normalizamos tu email para evitar problemas de mayúsculas/minúsculas
    const miEmail = emailUser.toLowerCase().trim();

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const userEmail = String(row[colEmail]).toLowerCase().trim();

      if (userEmail === miEmail) {
        // ¡TE ENCONTRÉ!

        // Verificar si estás activo (si no existe columna Activo, asumimos que sí)
        const valActivo = String(row[colActivo]).toLowerCase().trim().replace('í', 'i');
        const isActive = colActivo === -1 ? true : (row[colActivo] === true || valActivo === 'true' || valActivo === 'si');

        if (!isActive) {
          return { isAuthorized: false, isAdmin: false, error: "Usuario inactivo" };
        }

        // Verificar si eres Admin
        // Aceptamos: TRUE, true, "Si", "Yes", "Admin"
        let isAdmin = false;
        if (colAdmin !== -1) {
          const valAdmin = String(row[colAdmin]).toLowerCase().trim().replace('í', 'i');
          isAdmin = (valAdmin === 'true' || valAdmin === 'si' || valAdmin === 'yes' || valAdmin === 'admin');
        }

        // Recuperar nombre (opcional)
        const colNombre = headers.indexOf('nombre') > -1 ? headers.indexOf('nombre') : headers.indexOf('nombre_completo');
        const userName = colNombre > -1 ? row[colNombre] : userEmail;

        return {
          isAuthorized: true,
          isAdmin: isAdmin,
          userName: userName
        };
      }
    }

    // Si llegamos aquí, es que tu email no está en la lista
    return { isAuthorized: false, isAdmin: false, error: "Usuario no registrado" };

  } catch (e) {
    console.error("Error auth: " + e);
    return { isAuthorized: false, isAdmin: false, error: e.toString() };
  }
}

/* ============================================
   GESTIÓN DE CACHÉ
   ============================================ */

const CACHE_KEY_STATIC = "STATIC_DATA_V7"; // Clave única
const CACHE_TIME = 21600; // 6 Horas

/**
 * Datos estáticos (recursos, tramos, usuarios, cursos, config) desde caché o desde las hojas.
 * Separado de getStaticData para que reservar / purgar caché no relean también las reservas.
 */
function getDatosEstaticos_() {
  if (!MEMO_.estaticos) MEMO_.estaticos = leerDatosEstaticos_();
  return MEMO_.estaticos;
}

function leerDatosEstaticos_() {
  // 2. CACHÉ DE DATOS ESTÁTICOS
  const cache = CacheService.getScriptCache();
  const cachedJSON = cache.get(CACHE_KEY_STATIC);

  let recursos, tramos, usuariosMap, cursos, modoVisualizacionCursos, configuracion;  // ✅ MODIFICADO

  if (cachedJSON) {
    Logger.log("✅ Datos estáticos desde CACHÉ V6");
    const staticData = JSON.parse(cachedJSON);
    recursos = staticData.recursos;
    tramos = staticData.tramos;
    usuariosMap = staticData.usuariosMap;
    cursos = staticData.cursos;
    modoVisualizacionCursos = staticData.modoVisualizacionCursos;
    configuracion = staticData.configuracion || {};  // ✅ AÑADIDO
  } else {
    Logger.log("🔄 Generando datos estáticos desde Excel...");
    const version = versionCache_();
    const ss = getDB();

    // RECURSOS (solo activos)
    const sheetRecursos = ss.getSheetByName(SHEETS.RECURSOS);
    recursos = sheetToObjects(sheetRecursos)
      .filter(r => r.estado && r.estado.toLowerCase() === 'activo')
      .map(r => ({ ...r, id_recurso: String(r.id_recurso).trim() }));

    // TRAMOS (con normalización de campos)
    const sheetTramos = ss.getSheetByName(SHEETS.TRAMOS);
    const tramosRaw = sheetToObjects(sheetTramos);

    tramos = tramosRaw.map(t => {
      const nombreCampo = t.nombre_tramo || t.nombretramo || t['nombre tramo'] ||
        t.nombre || t.tramo || Object.values(t)[1] || 'Tramo sin nombre';

      const horainicioCampo = t.hora_inicio || t.horainicio || t['hora inicio'] ||
        t.hora_ini || t.inicio || '';

      const horafinCampo = t.hora_fin || t.horafin || t['hora fin'] ||
        t.hora_final || t.fin || '';

      return {
        id_tramo: String(t.id_tramo || t.idtramo || t.id || Object.values(t)[0]).trim(), // un ID "7" llega como número
        nombre_tramo: nombreCampo,
        hora_inicio: horainicioCampo,
        hora_fin: horafinCampo,
        activo: t.activo !== undefined ? t.activo : true
      };
    });

    // USUARIOS → MAPA (email → nombre)
    const sheetUsuarios = ss.getSheetByName(SHEETS.USUARIOS);
    const allUsuarios = sheetToObjects(sheetUsuarios);
    usuariosMap = {};
    allUsuarios.forEach(u => {
      if (u.email_usuario) {
        usuariosMap[u.email_usuario.toLowerCase()] = u.nombre_completo || u.email_usuario;
      }
    });

    // CURSOS + MODO VISUALIZACIÓN
    const sheetCursos = ss.getSheetByName(SHEETS.CURSOS);
    let cursosData = { cursos: [], modoVisualizacion: 'botones' };

    if (sheetCursos) {
      const modoViz = sheetCursos.getRange('D1').getValue();
      cursosData.modoVisualizacion = /^lista(do)?$/i.test(String(modoViz).trim()) ? 'lista' : 'botones';

      const allCursos = sheetToObjects(sheetCursos);
      cursosData.cursos = allCursos
        .map(c => ({ etapa: c.etapa || '', curso: c.curso || '' }))
        .filter(c => c.etapa && c.curso);
    }

    cursos = cursosData.cursos;
    modoVisualizacionCursos = cursosData.modoVisualizacion;

    // ✅ CONFIGURACIÓN (NUEVO)
    Logger.log("📋 Cargando configuración del sistema...");
    const sheetConfig = ss.getSheetByName(SHEETS.CONFIG);
    configuracion = {};
    
    if (sheetConfig) {
      const configData = sheetToObjects(sheetConfig);
      configData.forEach(item => {
        const clave = item.clave;
        let valor = item.valor;
        
        if (!clave) return;
        
        configuracion[clave] = parsearValorConfig_(valor);
      });
      Logger.log(`⚙️ Configuración cargada: ${Object.keys(configuracion).length} parámetros`);
    }

    // GUARDAR EN CACHÉ V6
    const dataToCache = {
      recursos,
      tramos,
      usuariosMap,
      cursos,
      modoVisualizacionCursos,
      configuracion  // ✅ AÑADIDO
    };

    guardarEnCache_(CACHE_KEY_STATIC, dataToCache, CACHE_TIME, version);
  }

  return { recursos, tramos, usuariosMap, cursos, modoVisualizacionCursos, configuracion };
}

/**
 * FUNCIÓN ÚNICA - TODO EN UNO
 * Devuelve: Datos estáticos + Reservas + Info del usuario
 */
function getStaticData() {
  Logger.log("🚀 getStaticData() - Función Única Fusionada");

  try {
    // 1. AUTORIZACIÓN (necesaria para el frontend)
    const email = emailActual_();
    const auth = checkUserAuthorization_(email);
    // Los no registrados (pantalla de registro) no deben poder leer reservas ni emails de otros
    if (!auth || !auth.isAuthorized) {
      throw new Error("No tienes acceso al sistema.");
    }
    const isAdmin = auth ? auth.isAdmin : false;
    const userName = auth ? auth.userName : email;

    // 2. DATOS ESTÁTICOS (caché)
    const { recursos, tramos, usuariosMap, cursos, modoVisualizacionCursos, configuracion } = getDatosEstaticos_();

    // 3. RESERVAS FRESCAS (SIEMPRE desde Excel)
    // (antes se leía la hoja Reservas dos veces: una para todas y otra para las mías)
    const objsReservas = leerReservasObjetos_();
    const reservas = getActiveReservations_(objsReservas, email);

    // 4. MIS RESERVAS ACTIVAS
    const misReservasActivas = getMyActiveReservationsData_(email, objsReservas);

    // 4b. MOTIVOS DE RECURRENCIAS (para mostrar en "Mis Reservas")
    const misRecurrencias = {};
    const idsSolicitudes = [...new Set(
      misReservasActivas
        .filter(r => r.id_solicitud_recurrente)
        .map(r => String(r.id_solicitud_recurrente))
    )];

    if (idsSolicitudes.length > 0) {
      try {
        const sheetSol = getDB().getSheetByName('SolicitudesRecurrentes');
        if (sheetSol && sheetSol.getLastRow() > 1) {
          const dataSol = sheetSol.getDataRange().getValues();
          for (let i = 1; i < dataSol.length; i++) {
            const idSol = String(dataSol[i][0] || '').trim();
            if (idsSolicitudes.includes(idSol)) {
              misRecurrencias[idSol] = {
                motivo: String(dataSol[i][10] || '').trim(),
                dias_semana: String(dataSol[i][5] || '').trim()
              };
            }
          }
        }
      } catch (e) {
        Logger.log('⚠️ Error cargando motivos recurrencias: ' + e.message);
      }
    }

    // 5. RESPUESTA COMPLETA
    return {
      success: true,
      userEmail: email,
      userName: userName,
      isAdmin: isAdmin,
      recursos: recursos,
      tramos: tramos,
      cursos: cursos,
      modoVisualizacionCursos: modoVisualizacionCursos,
      usuariosMap: usuariosMap,
      reservas: reservas,
      misReservasActivas: misReservasActivas,
      misRecurrencias: misRecurrencias,
      configuracion: configuracion,
      disponibilidad: getBloqueos_()
    };

  } catch (error) {
    Logger.log(`❌ Error en getStaticData: ${error.toString()}`);
    return { success: false, error: error.toString() };
  }
}


/* ============================================
   GESTIÓN DE RESERVAS
   ============================================ */

// Añade filas al final de la hoja en una sola escritura.
// A diferencia de getRange(getLastRow()+1, ...), amplía la hoja si ya no quedan filas libres
// (appendRow lo hacía solo; getRange fuera de rango lanza error).
function anadirFilas_(sheet, filas) {
  if (!filas || filas.length === 0) return;
  const inicio = sheet.getLastRow() + 1;
  const faltan = inicio + filas.length - 1 - sheet.getMaxRows();
  if (faltan > 0) sheet.insertRowsAfter(sheet.getMaxRows(), faltan);
  sheet.getRange(inicio, 1, filas.length, filas[0].length).setValues(filas);
}

// Reservas confirmadas de hoy en adelante, como objetos con todas las columnas.
// El histórico se descarta ANTES de convertir fechas: así el coste no crece con los cursos pasados.
function leerReservasObjetos_() {
  const sheet = getDB().getSheetByName(SHEETS.RESERVAS);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const headers = data.shift().map(h => h.toString().trim().toLowerCase());
  const colFecha = headers.indexOf('fecha');
  const colEstado = headers.indexOf('estado');
  if (colFecha === -1 || colEstado === -1) return [];

  const tz = getDB().getSpreadsheetTimeZone();
  const hoy = new Date();
  hoy.setHours(0, 0, 0, 0);
  const margen = hoy.getTime() - 48 * 3600 * 1000; // criba rápida; la comparación exacta va después

  const activas = [];
  data.forEach(row => {
    if (!row[colFecha] || String(row[colEstado]).toLowerCase().trim() !== 'confirmada') return;
    if (row[colFecha] instanceof Date && row[colFecha].getTime() < margen) return;
    const r = filaAObjeto_(row, headers, tz);
    r.id_tramo = String(r.id_tramo).trim();
    r.id_recurso = String(r.id_recurso).trim();
    if (new Date(r.fecha + "T12:00:00Z") >= hoy) activas.push(r);
  });
  return activas;
}

// reservasLeidas (opcional): resultado de leerReservasObjetos_() para no volver a leer la hoja
// soloNotasDe (opcional): email del destinatario; las notas de los demás no se envían
function getActiveReservations_(reservasLeidas, soloNotasDe) {
  const yo = soloNotasDe && String(soloNotasDe).toLowerCase();
  return (reservasLeidas || leerReservasObjetos_()).map(r => ({
    id_reserva: r.id_reserva,
    id_recurso: r.id_recurso,
    email_usuario: r.email_usuario,
    fecha: r.fecha,
    id_tramo: r.id_tramo,
    cantidad: parseInt(r.cantidad, 10) || 1,
    estado: r.estado,
    notas: (!yo || String(r.email_usuario).toLowerCase() === yo) ? (r.notas || '') : '',
    curso: r.curso || '',
    id_solicitud_recurrente: r.id_solicitud_recurrente || ''
  }));
}

function getMyActiveReservationsData_(userEmail, reservasLeidas) {
  const email = String(userEmail).toLowerCase();
  return reservasLeidas
    .filter(r => String(r.email_usuario || '').toLowerCase() === email)
    .sort((a, b) => new Date(a.fecha) - new Date(b.fecha));
}

/* ============================================
   ENDPOINTS PRINCIPALES (CON LOGS DE DIAGNÓSTICO 🕵️‍♂️)
   ============================================ */

/* ===========================================================================
   1. CONTROLADOR DE ACCESO (doGet)
   =========================================================================== */
// Favicon de la app (calendario, mismo estilo que la cabecera). Se sirve desde el repositorio público vía jsDelivr.
// Un centro puede cambiarlo por su propia URL de imagen .png.
const FAVICON_URL = 'https://cdn.jsdelivr.net/gh/maestroseb/reservasrecursosysalas@main/favicon.png';

function doGet(e) {
  const salida = doGetInterno_(e);
  // Todas las páginas (app, registro, instalación, cancelaciones...) con el mismo favicon
  try { if (salida && salida.setFaviconUrl) salida.setFaviconUrl(FAVICON_URL); } catch (err) { }
  return salida;
}

function doGetInterno_(e) {

  // --- FASE 0: DETECCIÓN DE INSTALACIÓN ---
  // Esta comprobación debe ir PRIMERO. Si no está instalado, no permitimos nada más.
  const props = PropertiesService.getScriptProperties();

  // Usamos la misma clave que definimos en Setup.gs ('SETUP_COMPLETED')
  const isInstalled = props.getProperty('SETUP_COMPLETED');

  // Si NO está instalado (o es distinto de 'true'), lanzamos el Instalador
  if (isInstalled !== 'true') {
    return HtmlService.createTemplateFromFile('ActivacionSistema') // Asegúrate de que el HTML se llama 'ActivacionSistema'
      .evaluate()
      .setTitle('🚀 Setup del Sistema')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  // --- FASE 1: ACCIONES DIRECTAS (Vienen de emails) ---
  // Solo llegamos aquí si el sistema YA está instalado.

  // 1.1. Cancelación de reservas
  if (e.parameter.action === "cancel" && e.parameter.id) {
    try {
      const reservaId = e.parameter.id;
      return handleEmailCancelation(reservaId, e.parameter.t);
    } catch (error) {
      Logger.log(error);
      return HtmlService.createHtmlOutput(
        `<h1>Error Grave</h1><p>Se ha producido un error al procesar la cancelación: ${error.message}</p>`
      );
    }
  }

  // 1.2. Aprobación de usuarios por Admin
  if (e.parameter.action === "approve" && e.parameter.email && e.parameter.nombre) {
    return handleAdminApproval(e.parameter.email, e.parameter.nombre, e.parameter.f);
  }

  // 1.3. Aprobación de solicitud recurrente desde email
  if (e.parameter.action === "aprobar_recurrente" && e.parameter.id) {
    return handleAprobarRecurrenteDesdeEmail(e.parameter.id, e.parameter.f);
  }

  // (LA ANTIGUA FASE 2 SE ELIMINA PORQUE ERA REDUNDANTE Y PROVOCABA ERROR)

  // --- FASE 2: AUTENTICACIÓN Y AUTORIZACIÓN ---

  // Obtener usuario actual: identidad de Google o, si no la hay, ticket de la pantalla de acceso con código
  let userEmail = Session.getActiveUser().getEmail();
  let tokenSesion = '';
  if (!userEmail && e.parameter.ticket) {
    const sesion = consumirTicket_(e.parameter.ticket);
    if (sesion) {
      userEmail = sesion.email;
      tokenSesion = sesion.token;
      TOKEN_PETICION_ = tokenSesion;
    }
  }

  Logger.log("--- DEBUG LOGIN ---");
  Logger.log("Email detectado: " + userEmail);

  // Verificar permisos
  const authResult = checkUserAuthorization_(userEmail);
  Logger.log("¿Está autorizado?: " + authResult.isAuthorized);

  // 🔐 Google no nos da el email (otro dominio, cuentas @gmail.com...) -> acceso con código por email
  if (!userEmail) {
    const acceso = HtmlService.createTemplateFromFile('acceso');
    acceso.appName = getAppConfig().appName || "Sistema de Reservas";
    acceso.salir = e.parameter.salir ? 'true' : 'false';
    return acceso.evaluate()
      .setTitle("Acceso - " + acceso.appName)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 🛑 Si NO está autorizado -> Pantalla de Registro
  if (!authResult.isAuthorized) {
    Logger.log(">> Usuario no autorizado. Mostrando Registro.");

    const template = HtmlService.createTemplateFromFile('registro');
    template.email = userEmail;
    template.sessionToken = tokenSesion; // vacío si entra con Google
    template.appUrl = ScriptApp.getService().getUrl();

    return template.evaluate()
      .setTitle("Solicitud de Registro")
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // --- FASE 3: CARGAR APLICACIÓN PRINCIPAL ---

  const appConfig = getAppConfig();

  const template = HtmlService.createTemplateFromFile('index');

  // Variables para HTML
  template.userNameForHtml = authResult.userName || userEmail;
  template.appName = appConfig.appName || "Sistema de Reservas";
  template.logoUrl = appConfig.logoUrl || "";
  template.appVersion = APP_VERSION;

  // Variables para Javascript (JSON stringified)
  template.userNameForJs = JSON.stringify(authResult.userName || userEmail);
  template.userEmailForJs = JSON.stringify(userEmail);
  template.isAdminForJs = authResult.isAdmin ? 'true' : 'false';
  template.sessionToken = tokenSesion; // solo con acceso por código (vacío si entra con Google)
  template.appUrl = ScriptApp.getService().getUrl();
  // Los datos viajan dentro de la propia página: se ahorra una llamada completa al servidor al abrir.
  // Se escapan < y los separadores de línea para poder incrustarlos en un <script>.
  const datos = getStaticData();
  template.datosInicialesJs = datos.success
    ? JSON.stringify(datos).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029')
    : 'null'; // el cliente los pedirá con getStaticData()

  return template.evaluate()
    .setTitle(appConfig.appName || "Sistema de Reservas")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============================================
   DISPONIBILIDAD + RESERVAS DE UN RECURSO
   ============================================ */

// Refresco en segundo plano al abrir un recurso: bloqueos y reservas al día
function cargarDisponibilidadRecurso() {
  try {
    if (!checkUserAuthorization_(emailActual_()).isAuthorized) {
      throw new Error("No tienes acceso al sistema.");
    }
    return { success: true, disponibilidad: getBloqueos_(), reservas: getActiveReservations_(null, emailActual_()) };
  } catch (e) {
    Logger.log(`Error en cargarDisponibilidadRecurso: ${e.message}`);
    return { success: false, error: e.message };
  }
}

/**
 * Tramos bloqueados de TODOS los recursos (caché 30 min). Lo que no aparece aquí está permitido.
 * Se envía con la carga inicial para que abrir un recurso sea instantáneo.
 */
function getBloqueos_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEYS.DISPONIBILIDAD);
  if (cached) return JSON.parse(cached);

  const version = versionCache_();
  const sheet = getDB().getSheetByName(SHEETS.DISPONIBILIDAD);
  const numFilas = sheet ? sheet.getLastRow() - 1 : 0;
  const data = numFilas > 0 ? sheet.getRange(2, 1, numFilas, 6).getValues() : [];

  const dias = [/lunes/i, /martes/i, /mi[eé]rcoles/i, /jueves/i, /viernes/i, /s[aá]bado/i, /domingo/i];
  const bloqueos = [];
  data.forEach(row => {
    const idRecurso = String(row[0]).trim();
    if (!idRecurso || estaPermitido_(row[4])) return;
    const dia = String(row[1]).trim();
    const n = dias.findIndex(re => re.test(dia));
    bloqueos.push({
      id_recurso: idRecurso,
      dia_semana: n === -1 ? dia : String(n + 1),
      id_tramo: String(row[2]).trim(),
      permitido: 'no',
      razon_bloqueo: String(row[5])
    });
  });

  guardarEnCache_(CACHE_KEYS.DISPONIBILIDAD, bloqueos, CACHE_TIMES.DISPONIBILIDAD, version);
  return bloqueos;
}

/* ============================================
   VALIDACIÓN DE DISPONIBILIDAD (LÓGICA PERMISIVA ✅)
   ============================================ */
function checkAvailability_(fechaISO, tramoId, cantidadPedida, recurso, reservasActivas, bloqueos) {
  const recursoId = String(recurso.id_recurso).trim();

  // 1. Bloqueos administrativos (Disponibilidad)
  const fecha = new Date(fechaISO + "T12:00:00Z");
  let diaSemanaJS = fecha.getDay();
  let diaSemanaGoogle = (diaSemanaJS === 0) ? 7 : diaSemanaJS;
  const diaSemanaStr = diaSemanaGoogle.toString();

  const bloqueoEncontrado = bloqueos.find(d => {
    const diaDisp = String(d.dia_semana).trim();
    const diaCoincide = diaDisp === diaSemanaStr || diaDisp.startsWith(diaSemanaStr + " ");
    return String(d.id_recurso) === recursoId && diaCoincide && String(d.id_tramo) === String(tramoId).trim();
  });

  if (bloqueoEncontrado) {
    throw new Error(bloqueoEncontrado.razon_bloqueo || "Tramo bloqueado por administración.");
  }

  // 2. Ocupación
  let cantidadReservada = 0;

  reservasActivas.forEach(r => {
    if (String(r.id_recurso).trim() === recursoId &&
      r.fecha === fechaISO &&
      String(r.id_tramo).trim() === String(tramoId).trim()) {
      cantidadReservada += (parseInt(r.cantidad, 10) || 1);
    }
  });

  const esAgrupado = recurso.tipo.toLowerCase() === 'agrupado';
  const capacidadTotal = parseInt(recurso.capacidad, 10) || 1;

  if (esAgrupado) {
    const disponibles = capacidadTotal - cantidadReservada;
    if (cantidadPedida > disponibles) {
      throw new Error(`Completo: Solo quedan ${disponibles} unidades.`);
    }
  } else {
    if (cantidadReservada > 0) {
      throw new Error("La sala ya está reservada en ese horario.");
    }
  }

  return true;
}

function crearNuevaReserva(reservaData) {
  return crearReservas_(reservaData, [reservaData && reservaData.tramoId]);
}

/**
 * MULTITRAMO: reserva varios tramos SEGUIDOS del mismo recurso y día en una sola operación.
 * Requiere Config: permitir_multitramo = TRUE y max_tramos_simultaneos >= nº de tramos.
 * Es "todo o nada": si un tramo falla, no se crea ninguna reserva.
 */
function crearReservasMultitramo(reservaData, tramoIds) {
  try {
    if (!Array.isArray(tramoIds) || tramoIds.length === 0) {
      throw new Error("No se han indicado tramos.");
    }
    const ids = tramoIds.map(t => String(t).trim());
    if (new Set(ids).size !== ids.length) throw new Error("Hay tramos repetidos.");

    if (ids.length > 1) {
      if (getConfigValue_('permitir_multitramo', false) !== true) {
        throw new Error("La reserva de varios tramos seguidos no está activada.");
      }
      const maxTramos = parseInt(getConfigValue_('max_tramos_simultaneos', 1), 10) || 1;
      if (ids.length > maxTramos) {
        throw new Error(`Solo puedes reservar hasta ${maxTramos} tramos seguidos.`);
      }
      // Deben ser consecutivos según el orden de la hoja Tramos
      const orden = getDatosEstaticos_().tramos.map(t => String(t.id_tramo).trim());
      const posiciones = ids.map(id => orden.indexOf(id));
      if (posiciones.some(p => p === -1)) throw new Error("Algún tramo no existe.");
      posiciones.sort((a, b) => a - b);
      for (let k = 1; k < posiciones.length; k++) {
        if (posiciones[k] !== posiciones[k - 1] + 1) throw new Error("Los tramos deben ser seguidos.");
      }
      // Guardamos en el orden del horario
      ids.splice(0, ids.length, ...posiciones.map(p => orden[p]));
    }
    return crearReservas_(reservaData, ids);
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/**
 * Núcleo común de reserva (1 o varios tramos). Todas las validaciones se hacen
 * antes de escribir nada y con el lock cogido; las filas se escriben de una vez.
 */
function crearReservas_(reservaData, tramoIds) {
  // Lo que no depende de Reservas se carga antes del bloqueo, para retenerlo el menor tiempo posible
  const email = emailActual_();
  const authResult = checkUserAuthorization_(email);
  if (!authResult.isAuthorized) {
    return { success: false, message: "Tu sesión ha caducado o ya no tienes permisos." };
  }
  // Deja la caché preparada para que dentro del bloqueo la lectura sea inmediata
  getDatosEstaticos_();
  getBloqueos_();
  getConfiguracion_();

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(15000);
  } catch (e) {
    return { success: false, message: "El sistema está ocupado. Por favor, intenta de nuevo en unos segundos." };
  }

  try {
    // Se vuelve a leer con el bloqueo: un administrador ha podido cambiar algo durante la espera
    MEMO_.estaticos = MEMO_.config = null;
    const staticData = getDatosEstaticos_();
    const bloqueos = getBloqueos_();

    const { recursoId, recursoNombre, fechaISO, tramoNombre, notas, curso } = reservaData;
    tramoIds = (tramoIds || []).map(t => String(t || '').trim()).filter(Boolean);
    if (tramoIds.length === 0) throw new Error("Debes seleccionar un tramo.");
    if (tramoIds.some(t => !staticData.tramos.some(x => String(x.id_tramo).trim() === t))) {
      throw new Error("El horario ha cambiado. Recarga la página y vuelve a elegir el tramo.");
    }

    // Cantidad: entero >= 1 (una cantidad negativa "liberaba" aforo en recursos agrupados)
    const cantidad = parseInt(reservaData.cantidad, 10) || 1;
    if (cantidad < 1) {
      throw new Error("La cantidad debe ser al menos 1.");
    }

    if (!curso || curso.trim() === '') {
      throw new Error("Debes seleccionar un curso para realizar la reserva.");
    }

    // exigir_motivo (Config): las notas pasan a ser obligatorias
    if (getConfigValue_('exigir_motivo', false) === true && !String(notas || '').trim()) {
      throw new Error("Indica en las notas para qué es la reserva.");
    }

    // ✅ VALIDACIONES DE CONFIGURACIÓN (una sola lectura de Reservas para todas)
    const reservasActivas = getActiveReservations_();
    validarModoMantenimiento();
    validarDiasVista(fechaISO);
    tramoIds.forEach(t => validarAntelacionMinima(fechaISO, t));
    validarLimiteReservas(email, reservasActivas, tramoIds.length); // cada tramo cuenta como una reserva

    const recurso = staticData.recursos.find(r => String(r.id_recurso) === String(recursoId));

    if (!recurso) {
      throw new Error("El recurso seleccionado no existe.");
    }

    tramoIds.forEach(t => {
      try {
        checkAvailability_(fechaISO, t, cantidad, recurso, reservasActivas, bloqueos);
      } catch (errDisp) {
        if (tramoIds.length === 1) throw errDisp;
        const tr = staticData.tramos.find(x => String(x.id_tramo).trim() === t);
        throw new Error(`${tr ? tr.nombre_tramo : t}: ${errDisp.message}`);
      }
    });

    const timestamp = new Date();
    const fechaReserva = new Date(fechaISO + "T12:00:00Z");

    const sheetReservas = getDB().getSheetByName(SHEETS.RESERVAS);
    const numCols = sheetReservas.getLastColumn();
    const headers = sheetReservas.getRange(1, 1, 1, numCols).getValues()[0];

    const headerMap = {};
    headers.forEach((h, i) => {
      headerMap[h.toString().trim().toLowerCase()] = i;
    });

    const filas = [];
    const nuevasReservas = [];
    const tramosTexto = [];

    tramoIds.forEach(tramoId => {
      const idReserva = Utilities.getUuid();
      const fila = new Array(numCols).fill("");
      if (headerMap['id_reserva'] !== undefined) fila[headerMap['id_reserva']] = idReserva;
      if (headerMap['id_recurso'] !== undefined) fila[headerMap['id_recurso']] = recursoId;
      if (headerMap['email_usuario'] !== undefined) fila[headerMap['email_usuario']] = email;
      if (headerMap['fecha'] !== undefined) fila[headerMap['fecha']] = fechaReserva;
      if (headerMap['id_tramo'] !== undefined) fila[headerMap['id_tramo']] = tramoId;
      if (headerMap['cantidad'] !== undefined) fila[headerMap['cantidad']] = cantidad;
      if (headerMap['estado'] !== undefined) fila[headerMap['estado']] = "Confirmada";
      if (headerMap['notas'] !== undefined) fila[headerMap['notas']] = textoSeguro_(notas);
      if (headerMap['curso'] !== undefined) fila[headerMap['curso']] = textoSeguro_(curso);
      if (headerMap['timestamp'] !== undefined) fila[headerMap['timestamp']] = timestamp;
      filas.push(fila);

      const tramo = staticData.tramos.find(t => String(t.id_tramo).trim() === tramoId) || null;
      let texto = tramoIds.length === 1 ? (tramoNombre || tramoId) : tramoId;
      if (tramo) {
        const nombreTramo = tramo.nombre_tramo || texto;
        texto = (tramo.hora_inicio && tramo.hora_fin)
          ? `${nombreTramo} (${tramo.hora_inicio} - ${tramo.hora_fin})`
          : nombreTramo;
      }
      tramosTexto.push(texto);

      nuevasReservas.push({
        id_reserva: idReserva,
        id_recurso: recursoId,
        email_usuario: email,
        fecha: fechaISO,
        id_tramo: tramoId,
        cantidad: cantidad,
        estado: 'Confirmada',
        notas: notas,
        curso: curso,
        timestamp_creacion: timestamp.toISOString()
      });
    });

    // Una sola escritura para todas las filas
    anadirFilas_(sheetReservas, filas);
    Logger.log(`[crearReservas_] ${filas.length} reserva(s) creada(s): ${nuevasReservas.map(r => r.id_reserva).join(', ')}`);

    const fechaFormateada = fechaReserva.toLocaleDateString('es-ES', {
      day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC'
    });

    // flush: los cambios deben estar en la hoja ANTES de soltar el lock; si no, otra reserva
    // simultánea podría leerla sin ellos y ocupar el mismo hueco. El email (lento) va después.
    SpreadsheetApp.flush();
    lock.releaseLock();

    sendConfirmationEmail_(email, authResult.userName, {
      idReserva: nuevasReservas[0].id_reserva,
      reservas: nuevasReservas.map((r, k) => ({ idReserva: r.id_reserva, tramo: tramosTexto[k] })),
      recursoNombre: recursoNombre,
      fechaFormateada: fechaFormateada,
      tramoNombre: tramosTexto.join(', '),
      curso: curso,
      cantidad: cantidad,
      notas: notas
    });

    return {
      success: true,
      message: nuevasReservas.length > 1
        ? `¡${nuevasReservas.length} tramos reservados! Se ha enviado un correo de confirmación.`
        : "¡Reserva confirmada! Se ha enviado un correo de confirmación.",
      nuevaReserva: nuevasReservas[0],
      nuevasReservas: nuevasReservas
    };

  } catch (error) {
    lock.releaseLock();
    Logger.log(`❌ Error en crearReservas_: ${error.message}`);
    return { success: false, message: error.message };  // ✅ Sin el prefijo "Error al crear la reserva:"
  }
}

/* ============================================
   EMAIL DE CONFIRMACIÓN DE RESERVA
   ============================================ */
// Escapa texto de usuario antes de insertarlo en HTML (emails y páginas)
function escHtml_(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function sendConfirmationEmail_(email, userName, details) {
  try {
    // Generar URL(s) de cancelación (dentro del try-catch para que un fallo aquí no impida el email)
    // Multitramo: un enlace por tramo, para poder cancelar solo uno de ellos
    const reservasEmail = (details.reservas && details.reservas.length) ? details.reservas
      : [{ idReserva: details.idReserva, tramo: details.tramoNombre }];
    let urlApp = '';
    try {
      urlApp = ScriptApp.getService().getUrl();
    } catch (urlError) {
      Logger.log(`⚠️ No se pudo obtener URL de la app: ${urlError.message}`);
    }
    const urlCancelar = id => {
      try { return `${urlApp}?action=cancel&id=${id}&t=${firmarIdReserva_(id)}`; }
      catch (e) { Logger.log('⚠️ No se pudo firmar el enlace: ' + e.message); return ''; }
    };
    const estiloBoton = 'padding: 10px 15px; background-color: #d9534f; color: white; text-decoration: none; border-radius: 5px; display: inline-block; margin: 4px 0;';

    const asunto = `Reserva Confirmada: ${details.recursoNombre} - ${details.fechaFormateada}`;

    // Bloque de cancelación: solo si tenemos URL
    let bloqueCancelacion = '';
    if (urlApp && reservasEmail.length === 1 && urlCancelar(reservasEmail[0].idReserva)) {
      bloqueCancelacion = `<p>Si necesitas cancelar la reserva, puedes hacerlo desde este enlace:</p>
         <p><a href="${urlCancelar(reservasEmail[0].idReserva)}" style="${estiloBoton}">Cancelar esta Reserva</a></p>`;
    } else if (urlApp) {
      bloqueCancelacion = `<p>Si necesitas cancelar algún tramo, puedes hacerlo desde estos enlaces:</p>` +
        reservasEmail.filter(r => urlCancelar(r.idReserva))
          .map(r => `<p><a href="${urlCancelar(r.idReserva)}" style="${estiloBoton}">Cancelar ${escHtml_(r.tramo)}</a></p>`).join('');
    }

    const cuerpoHtml = `
      <p>¡Hola ${escHtml_(userName)}!</p>
      <p>Tu reserva ha sido confirmada con éxito.</p>
      <hr>
      <ul>
        <li><strong>Recurso:</strong> ${escHtml_(details.recursoNombre)}</li>
        <li><strong>Fecha:</strong> ${details.fechaFormateada}</li>
        <li><strong>${reservasEmail.length > 1 ? 'Tramos' : 'Tramo'}:</strong> ${escHtml_(details.tramoNombre)}</li>
        <li><strong>Curso:</strong> ${escHtml_(details.curso)}</li>
        ${details.cantidad > 1 ? `<li><strong>Cantidad:</strong> ${details.cantidad}</li>` : ''}
        ${details.notas ? `<li><strong>Notas:</strong> ${escHtml_(details.notas)}</li>` : ''}
      </ul>
      <hr>
      ${bloqueCancelacion}
      <p style="font-size: 0.8em; color: #777;">Puedes gestionar tus reservas desde la propia aplicación.</p>
    `;

    const emailOptions = {
      to: email,
      subject: asunto,
      htmlBody: cuerpoHtml
    };

    // Añadir BCC solo si el admin lo tiene activado y hay email configurado
    const adminEmail = getConfigValue_('email_admin', '');
    const recibirCopia = getConfigValue_('admin_recibir_copia_reservas', false);
    if (adminEmail && recibirCopia === true) {
      emailOptions.bcc = adminEmail;
    }

    MailApp.sendEmail(emailOptions);
    Logger.log(`✅ Correo de confirmación enviado a ${email} para reserva ${details.idReserva}`);
  } catch (e) {
    Logger.log(`❌ Error al enviar correo de confirmación a ${email}: ${e.message}\nStack: ${e.stack}`);
  }
}

/* ============================================
   GESTIÓN DE RESERVAS DEL USUARIO
   ============================================ */

function cancelarReservaCliente(reservaId) {
  const userEmail = String(emailActual_()).toLowerCase().trim();
  const auth = checkUserAuthorization_(userEmail);
  if (!auth.isAuthorized) return { success: false, message: "Tu sesión ha caducado o ya no tienes permisos." };

  const res = cancelarReservaPorId_(reservaId, emailDueno => {
    if (emailDueno !== userEmail) return "No tienes permiso para cancelar esta reserva.";
    return null;
  }, auth.isAdmin);

  if (!res.success) return { success: false, message: res.message || res.error };
  if (res.yaCancelada) return { success: true, message: "Esta reserva ya había sido cancelada.", canceledId: reservaId };

  sendCancelationEmail_(userEmail, auth.userName, res.details);
  return { success: true, message: "Reserva cancelada con éxito.", canceledId: reservaId };
}

/**
 * Busca y cancela una reserva con el lock cogido (así un borrado de filas simultáneo no
 * puede hacer que se cancele otra). El email lo envía quien llama, ya sin el lock.
 * @param {function(string): (string|null)} comprobarPermiso - recibe el email del dueño; devuelve el error o null
 * @param {boolean} exentoTope - true si no se aplica horas_cancelacion (administradores)
 * @param {boolean} [soloConsulta] - true: hace todas las comprobaciones pero no cancela
 */
function cancelarReservaPorId_(reservaId, comprobarPermiso, exentoTope, soloConsulta) {
  return conLockScript_(() => {
    try {
      const sheet = getDB().getSheetByName(SHEETS.RESERVAS);
      if (!sheet) throw new Error("No se encuentra la hoja de Reservas.");

      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
        .map(h => String(h).trim().toLowerCase());
      const col = n => headers.indexOf(n);
      if (col('id_reserva') === -1 || col('estado') === -1 || col('email_usuario') === -1) {
        throw new Error("La hoja de 'Reservas' está mal configurada.");
      }

      const numFilas = sheet.getLastRow() - 1;
      const celda = numFilas < 1 ? null : sheet.getRange(2, col('id_reserva') + 1, numFilas)
        .createTextFinder(String(reservaId)).matchEntireCell(true).findNext();
      if (!celda) throw new Error("No se ha encontrado la reserva.");

      const fila = celda.getRow();
      const row = sheet.getRange(fila, 1, 1, headers.length).getValues()[0];
      const email = String(row[col('email_usuario')] || '').toLowerCase().trim();

      const sinPermiso = comprobarPermiso(email);
      if (sinPermiso) return { success: false, denegado: true, message: sinPermiso };

      const details = describirReserva_(row[col('id_recurso')], row[col('id_tramo')], row[col('fecha')]);
      if (String(row[col('estado')]).toLowerCase().trim() === 'cancelada') {
        return { success: true, yaCancelada: true, email, details };
      }

      const bloqueo = exentoTope ? null : motivoBloqueoCancelacion_(row[col('fecha')], row[col('id_tramo')]);
      if (bloqueo) return { success: false, message: bloqueo, details };

      if (soloConsulta) return { success: true, pendienteConfirmar: true, email, details };

      sheet.getRange(fila, col('estado') + 1).setValue("Cancelada");
      return { success: true, email, details };
    } catch (e) {
      Logger.log('❌ Error en cancelarReservaPorId_: ' + e.message);
      return { success: false, message: e.message };
    }
  });
}

// Textos legibles de una reserva para emails y páginas de confirmación
function describirReserva_(recursoId, tramoId, fecha) {
  const datos = getDatosEstaticos_();
  const recurso = datos.recursos.find(r => String(r.id_recurso).trim() === String(recursoId).trim());
  const tramo = datos.tramos.find(t => String(t.id_tramo).trim() === String(tramoId).trim());
  let tramoNombre = String(tramoId);
  if (tramo) {
    tramoNombre = (tramo.hora_inicio && tramo.hora_fin)
      ? `${tramo.nombre_tramo} (${tramo.hora_inicio} - ${tramo.hora_fin})` : tramo.nombre_tramo;
  }
  return {
    recursoNombre: recurso ? recurso.nombre : String(recursoId), // p. ej. recurso en mantenimiento
    fechaFormateada: new Date(fecha).toLocaleDateString('es-ES', {
      day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC'
    }),
    tramoNombre: tramoNombre
  };
}

/* ============================================
   CANCELACIÓN VÍA EMAIL
   ============================================ */

/* Firma HMAC para los enlaces de cancelación de los emails.
   Así el enlace funciona aunque Google no identifique al usuario (otras cuentas/dominios)
   y nadie puede cancelar reservas ajenas adivinando o copiando un ID. */
function getSecretoEnlaces_() {
  const props = PropertiesService.getScriptProperties();
  let secreto = props.getProperty('SECRETO_ENLACES');
  if (!secreto) {
    secreto = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('SECRETO_ENLACES', secreto);
  }
  return secreto;
}

function firmarIdReserva_(idReserva) {
  const firma = Utilities.computeHmacSha256Signature(String(idReserva), getSecretoEnlaces_());
  return Utilities.base64EncodeWebSafe(firma).replace(/=+$/, '').substring(0, 24);
}

function cancelarDesdeEnlace_(reservaId, firma, soloConsulta) {
  // 🛡️ Enlace firmado (emails nuevos) o bien el propio dueño / un admin (emails antiguos)
  const firmaValida = firma && firma === firmarIdReserva_(reservaId);
  const emailClic = String(emailActual_() || '').toLowerCase().trim();
  const esAdmin = !!emailClic && checkUserAuthorization_(emailClic).isAdmin;

  return cancelarReservaPorId_(reservaId, emailDueno =>
    (firmaValida || esAdmin || (emailClic && emailClic === emailDueno)) ? null
      : "Solo quien hizo la reserva o un administrador puede cancelarla. Hazlo desde la aplicación.",
    esAdmin, soloConsulta);
}

// Abrir el enlace solo muestra la reserva y un botón: los antivirus de correo visitan los enlaces
function handleEmailCancelation(reservaId, firma) {
  const res = cancelarDesdeEnlace_(reservaId, firma, true);

  let pagina;
  if (!res.success) {
    const titulo = res.denegado ? "Acceso denegado" : (res.details ? "No se puede cancelar" : "Error");
    pagina = buildHtmlCancelPage(titulo, escHtml_(res.message || res.error), res.details, '⚠️');
  } else if (res.yaCancelada) {
    pagina = buildHtmlCancelPage("Aviso", "Esta reserva ya había sido cancelada.", res.details, 'ℹ️');
  } else {
    pagina = paginaConfirmar_({
      titulo: "¿Cancelar esta reserva?", texto: "Pulsa el botón para confirmar la cancelación.", boton: "Sí, cancelar la reserva",
      color: '#dc2626', hecho: "Reserva Cancelada", funcion: 'confirmarCancelacionEmail', args: [reservaId, firma], details: res.details
    });
  }
  return HtmlService.createHtmlOutput(pagina);
}

// Página con un botón que ejecuta la acción. Abrir el enlace del email nunca actúa por sí solo.
// "funcion" devuelve { success, message }; repite todas las comprobaciones
function paginaConfirmar_(o) {
  const js = v => JSON.stringify(String(v || '')).replace(/</g, '\\u003c');
  return buildHtmlCancelPage(o.titulo, `
    <span id="texto">${escHtml_(o.texto)}</span><br><br>
    <button id="btn" onclick="confirmar()" style="padding:12px 24px;border:0;border-radius:10px;background:${o.color};color:#fff;font-size:1rem;font-weight:600;cursor:pointer">${escHtml_(o.boton)}</button>
    <script>
      function confirmar() {
        var btn = document.getElementById('btn'), texto = document.getElementById('texto');
        btn.disabled = true;
        btn.textContent = 'Un momento...';
        function fallo(m) {
          texto.textContent = m || 'No se ha podido completar. Inténtalo de nuevo.';
          btn.disabled = false;
          btn.textContent = 'Reintentar';
        }
        google.script.run
          .withSuccessHandler(function (r) {
            if (!r || !r.success) { fallo(r && r.message); return; }
            btn.remove();
            document.querySelector('.emoji').textContent = '✅';
            document.querySelector('h1').textContent = ${js(o.hecho)};
            texto.textContent = r.message || '';
          })
          .withFailureHandler(function (e) { fallo(e && e.message); })
          .${o.funcion}(${o.args.map(js).join(', ')});
      }
    </script>`, o.details, '❓');
}

// La llama el botón de la página anterior. Repite todas las comprobaciones
function confirmarCancelacionEmail(reservaId, firma) {
  const res = cancelarDesdeEnlace_(reservaId, firma, false);
  if (!res.success) return { success: false, message: res.message || res.error };
  if (!res.yaCancelada) sendCancelationEmail_(res.email, checkUserAuthorization_(res.email).userName, res.details);
  return { success: true, message: 'Tu reserva ha sido cancelada con éxito.' };
}

/* ============================================
   UTILIDADES DE EMAIL Y HTML
   ============================================ */

function sendCancelationEmail_(email, userName, details) {
  const asunto = `Cancelación Confirmada: ${details.recursoNombre} - ${details.fechaFormateada}`;
  const cuerpoHtml = `
    <p>¡Hola ${escHtml_(userName)}!</p>
    <p>Tu reserva ha sido <b>cancelada</b> con éxito.</p>
    <hr>
    <p>Detalles de la reserva cancelada:</p>
    <ul>
      <li><strong>Recurso:</strong> ${escHtml_(details.recursoNombre)}</li>
      <li><strong>Fecha:</strong> ${details.fechaFormateada}</li>
      <li><strong>Tramo:</strong> ${escHtml_(details.tramoNombre)}</li>
    </ul>
    <hr>
    <p style="font-size: 0.9em; color: #777;">Si has cancelado por error, deberás volver a realizar la reserva desde la aplicación.</p>
  `;

  try {
    MailApp.sendEmail({
      to: email,
      subject: asunto,
      htmlBody: cuerpoHtml
    });
    Logger.log(`Correo de cancelación enviado a ${email}.`);
  } catch (e) {
    Logger.log(`Error al enviar correo de cancelación a ${email}: ${e.message}`);
  }
}

function buildHtmlCancelPage(titulo, mensaje, details, icono) {
  let detailsHtml = '';
  if (details) {
    detailsHtml = `
      <hr style="margin: 20px 0; border: none; border-top: 1px solid #e5e7eb;">
      <ul style="text-align: left; list-style: none; padding-left: 0; margin: 0;">
        <li style="margin-bottom: 8px;"><strong>Recurso:</strong> ${escHtml_(details.recursoNombre)}</li>
        <li style="margin-bottom: 8px;"><strong>Fecha:</strong> ${escHtml_(details.fechaFormateada)}</li>
        <li style="margin-bottom: 8px;"><strong>Tramo:</strong> ${escHtml_(details.tramoNombre)}</li>
      </ul>
      <hr style="margin: 20px 0; border: none; border-top: 1px solid #e5e7eb;">
    `;
  }

  return `
    <!DOCTYPE html>
    <html lang="es">
    <head>
      <meta charset="UTF-8">
      <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
      <title>${titulo}</title>
      <style>
        * {
          margin: 0;
          padding: 0;
          box-sizing: border-box;
        }
        
        body { 
          font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Oxygen, Ubuntu, Cantarell, sans-serif;
          display: flex;
          align-items: center;
          justify-content: center;
          min-height: 100vh;
          background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
          padding: 16px;
        }
        
        .container {
          width: 100%;
          max-width: 500px;
          padding: 2rem;
          background: white;
          border-radius: 16px;
          box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
          text-align: center;
        }
        
        h1 { 
          color: #1f2937;
          font-size: 1.75rem;
          margin-bottom: 1rem;
          font-weight: 700;
        }
        
        p { 
          color: #4b5563;
          line-height: 1.6;
          font-size: 1rem;
          margin-bottom: 1rem;
        }
        
        hr {
          margin: 20px 0;
          border: none;
          border-top: 1px solid #e5e7eb;
        }
        
        ul {
          text-align: left;
          list-style: none;
          padding-left: 0;
          margin: 0;
        }
        
        li {
          margin-bottom: 8px;
          font-size: 0.95rem;
          color: #374151;
        }
        
        strong {
          color: #1f2937;
          font-weight: 600;
        }
        
        .emoji {
          font-size: 3rem;
          margin-bottom: 1rem;
          display: block;
        }
        
        @media (max-width: 480px) {
          .container {
            padding: 1.5rem;
          }
          
          h1 {
            font-size: 1.5rem;
          }
          
          p {
            font-size: 0.95rem;
          }
          
          li {
            font-size: 0.9rem;
          }
          
          .emoji {
            font-size: 2.5rem;
          }
        }
        
        @media (prefers-color-scheme: dark) {
          body {
            background: linear-gradient(135deg, #1e3a8a 0%, #7c3aed 100%);
          }
        }
      </style>
    </head>
    <body>
      <div class="container">
        <span class="emoji">${icono || '✅'}</span>
        <h1>${titulo}</h1>
        <p>${mensaje}</p>
        ${detailsHtml}
      </div>
    </body>
    </html>
  `;
}

/* ============================================
   APROBACIÓN DE SOLICITUD RECURRENTE DESDE EMAIL
   ============================================ */
function handleAprobarRecurrenteDesdeEmail(idSolicitud, firma) {
  try {
    // Enlace firmado enviado al admin: vale aunque entre con código (sin identidad de Google)
    if (firma && firma === firmarTexto_('rec|' + idSolicitud)) ADMIN_POR_ENLACE_FIRMADO_ = true;
    if (!isUserAdmin()) {
      return HtmlService.createHtmlOutput(buildHtmlCancelPage(
        "Acceso denegado",
        "Solo un administrador puede aprobar solicitudes.",
        null, '⚠️'
      ));
    }

    // Obtener datos de la solicitud
    const sheet = getOrCreateSheetSolicitudesRecurrentes();
    const data = sheet.getDataRange().getValues();

    let solicitud = null;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(idSolicitud).trim()) {
        solicitud = {
          id: data[i][0],
          recurso: data[i][2],
          usuario: data[i][4],
          email: data[i][3],
          dias: data[i][5],
          tramo: data[i][7],
          estado: data[i][11]
        };
        break;
      }
    }

    if (!solicitud) {
      return HtmlService.createHtmlOutput(buildHtmlCancelPage(
        "Solicitud no encontrada",
        "No se ha encontrado la solicitud de reserva recurrente.",
        null, '⚠️'
      ));
    }

    // Verificar que está pendiente
    if (solicitud.estado && solicitud.estado.toLowerCase() !== 'pendiente') {
      return HtmlService.createHtmlOutput(buildHtmlCancelPage(
        "Solicitud ya procesada",
        `Esta solicitud ya fue ${solicitud.estado.toLowerCase()}.`,
        null, '⚠️'
      ));
    }

    return HtmlService.createHtmlOutput(paginaConfirmar_({
      titulo: "¿Aprobar esta solicitud?",
      texto: `Reserva recurrente de ${solicitud.usuario}. Se crearán las reservas y se le avisará por email.`,
      boton: "Aprobar solicitud", color: '#059669', hecho: "Solicitud Aprobada",
      funcion: 'confirmarAprobacionRecurrente', args: [idSolicitud, firma],
      details: {
        recursoNombre: solicitud.recurso,
        fechaFormateada: diasLegibles_(solicitud.dias),
        tramoNombre: tramosLegibles_(solicitud.dias, solicitud.tramo)
      }
    }));

  } catch (error) {
    Logger.log('❌ Error en handleAprobarRecurrenteDesdeEmail: ' + error.message);
    return HtmlService.createHtmlOutput(buildHtmlCancelPage(
      "Error",
      "Ha ocurrido un error al procesar la aprobación: " + error.message,
        null, '⚠️'
    ));
  }
}


// Botón de la página anterior
function confirmarAprobacionRecurrente(idSolicitud, firma) {
  if (firma && firma === firmarTexto_('rec|' + idSolicitud)) ADMIN_POR_ENLACE_FIRMADO_ = true;
  const res = aprobarSolicitudRecurrente(idSolicitud, 'Aprobada desde email'); // comprueba que sea administrador
  return { success: res.success, message: res.success ? res.message : res.error };
}

/* ============================================
   NUEVAS FUNCIONES DE ALTA DE USUARIO 🚀
   ============================================ */


// 1. EL USUARIO ENVÍA LA SOLICITUD (CORREGIDO)
function procesarSolicitudRegistro(nombreSolicitante) {
  // Solo se admite el email de la sesión: un email tecleado no se puede verificar
  // y, tras aprobarlo, el usuario seguiría sin poder entrar (bucle de registro).
  const emailFinal = emailActual_();

  if (!emailFinal) {
    throw new Error("Tu sesión ha caducado. Vuelve a entrar en la aplicación.");
  }

  const scriptUrl = ScriptApp.getService().getUrl();
  const admins = getAdminsEmails_();
  if (admins.length === 0) {
    throw new Error("No hay administradores configurados. Contacta con el responsable del sistema.");
  }
  const emailAdmin = admins[0];

  // Enlace con los datos correctos
  // Enlace firmado: funciona aunque el admin entre con código (sin identidad de Google)
  const enlaceAprobar = `${scriptUrl}?action=approve&email=${encodeURIComponent(emailFinal)}&nombre=${encodeURIComponent(nombreSolicitante)}&f=${firmarTexto_('aprobar|' + String(emailFinal).toLowerCase() + '|' + nombreSolicitante)}`;

  const asunto = `🔔 Nueva Solicitud: ${nombreSolicitante}`;
  const cuerpo = `
    <div style="font-family: sans-serif; max-width: 500px; border: 1px solid #ddd; border-radius: 8px; overflow: hidden;">
      <div style="background-color: #2563EB; padding: 20px; color: white; text-align: center;">
        <h2 style="margin: 0;">Solicitud de Acceso</h2>
      </div>
      <div style="padding: 20px;">
        <p>Hola Admin,</p>
        <p>Un nuevo compañero quiere acceder al sistema:</p>
        <ul style="background: #f9f9f9; padding: 15px; border-radius: 5px; list-style: none;">
          <li>👤 <strong>Nombre:</strong> ${escHtml_(nombreSolicitante)}</li>
          <li>📧 <strong>Email:</strong> ${emailFinal}</li>
        </ul>
        <p>Haz clic abajo para darle acceso inmediato:</p>
        <div style="text-align: center; margin-top: 20px;">
          <a href="${enlaceAprobar}" style="background-color: #10B981; color: white; padding: 12px 24px; text-decoration: none; border-radius: 6px; font-weight: bold; display: inline-block;">
            ✅ Aprobar y Registrar
          </a>
        </div>
      </div>
    </div>
  `;

  MailApp.sendEmail({
    to: emailAdmin,
    subject: asunto,
    htmlBody: cuerpo
  });

  return { success: true };
}

// 2. EL ADMIN APRUEBA (CON LIMPIEZA DE CACHÉ Y EMAIL 📧✨)
function handleAdminApproval(emailNuevo, nombreNuevo, firma) {
  if (!puedeAprobarAlta_(emailNuevo, nombreNuevo, firma)) {
    return HtmlService.createHtmlOutput(buildHtmlCancelPage("Acceso denegado", "Solo un administrador puede aprobar solicitudes.", null, '⚠️'));
  }
  return HtmlService.createHtmlOutput(paginaConfirmar_({
    titulo: "¿Dar acceso a este usuario?", texto: `${nombreNuevo} (${emailNuevo})`, boton: "Aprobar y registrar",
    color: '#059669', hecho: "Usuario Registrado", funcion: 'confirmarAltaUsuario', args: [emailNuevo, nombreNuevo, firma]
  }));
}

// Enlace firmado por el servidor (email al admin) o bien quien hace clic es administrador
function puedeAprobarAlta_(email, nombre, firma) {
  const firmaValida = firma && firma === firmarTexto_('aprobar|' + String(email).toLowerCase() + '|' + nombre);
  return !!firmaValida || checkUserAuthorization_(emailActual_()).isAdmin === true;
}

// Botón de la página anterior
function confirmarAltaUsuario(emailNuevo, nombreNuevo, firma) {
  if (!puedeAprobarAlta_(emailNuevo, nombreNuevo, firma)) return { success: false, message: "Solo un administrador puede aprobar solicitudes." };

  // Con lock: dos clics en el enlace (o un guardado de usuarios a la vez) no duplican ni pisan la fila
  const alta = conLockScript_(() => {
    const sheet = getDB().getSheetByName(SHEETS.USUARIOS);
    const data = sheet.getDataRange().getValues();
    if (data.slice(1).some(row => String(row[1]).toLowerCase().trim() === emailNuevo.toLowerCase().trim())) {
      return { success: true, existia: true };
    }
    // Nombre, Email, Activo (TRUE), Admin (FALSE), Especialidad
    sheet.appendRow([textoSeguro_(nombreNuevo), emailNuevo, true, false, '']);
    purgarCache();
    return { success: true };
  });
  if (!alta.success) return { success: false, message: alta.error };

  if (!alta.existia) {
    // C. ENVIAR CORREO DE BIENVENIDA 📧
    try {
      const asunto = "🎉 ¡Acceso Concedido! - Sistema de Reservas";
      const cuerpo = `
        <div style="font-family: sans-serif; max-width: 500px; border: 1px solid #ddd; border-radius: 8px; overflow: hidden;">
          <div style="background-color: #10B981; padding: 20px; color: white; text-align: center;">
            <h2 style="margin: 0;">¡Bienvenido/a a bordo!</h2>
          </div>
          <div style="padding: 20px;">
            <p>Hola <strong>${escHtml_(nombreNuevo)}</strong>,</p>
            <p>Tu solicitud de acceso ha sido aprobada por el administrador.</p>
            <p>Ya puedes entrar y realizar reservas.</p>
            <div style="text-align: center; margin-top: 25px;">
              <a href="${ScriptApp.getService().getUrl()}" style="background-color: #2563EB; color: white; padding: 12px 24px; text-decoration: none; border-radius: 6px; font-weight: bold;">
                🔗 Entrar al Sistema
              </a>
            </div>
          </div>
        </div>
      `;

      MailApp.sendEmail({
        to: emailNuevo,
        subject: asunto,
        htmlBody: cuerpo
      });

    } catch (e) {
      console.log("No se pudo enviar email de bienvenida: " + e.message);
    }
  }

  return {
    success: true,
    message: `${nombreNuevo} (${emailNuevo}) ` + (alta.existia ? 'ya estaba dado de alta.' : 'ya tiene acceso. Se le ha enviado un correo de aviso.')
  };
}

// Helper para buscar emails de admins
function getAdminsEmails_() {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(SHEETS.USUARIOS);
    const data = sheet.getDataRange().getValues();
    // Asumimos Col B=Email, Col D=Admin
    // Filtramos filas donde Col D es true/si/yes
    // Mismos valores que acepta checkUserAuthorization_ (TRUE, Sí, yes, admin)
    const admins = data.filter((row, i) => i > 0 && row[1] &&
        (esValorVerdadero_(row[3]) || String(row[3]).toLowerCase().trim() === 'admin'))
      .map(row => row[1]);
    return admins;
  } catch (e) { return []; }
}

/* ============================================
   GESTIÓN DE CONFIGURACIÓN
   ============================================ */

/**
 * Obtiene toda la configuración del sistema
 * @returns {Object} Objeto con todas las configuraciones
 */
function getConfiguracion_() {
  if (!MEMO_.config) MEMO_.config = leerConfiguracion_();
  return MEMO_.config;
}

function leerConfiguracion_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEYS.CONFIGURACION);
  
  if (cached) {
    Logger.log("✅ Configuración desde caché");
    return JSON.parse(cached);
  }
  
  Logger.log("🔄 Cargando configuración desde Excel...");
  const version = versionCache_();
  const sheet = getDB().getSheetByName(SHEETS.CONFIG);
  
  if (!sheet) {
    Logger.log("⚠️ Hoja Config no encontrada");
    return {};
  }
  
  const data = sheet.getDataRange().getValues();
  const config = {};
  
  // Parsear la tabla (columnas: CLAVE, VALOR, DESCRIPCION)
  for (let i = 1; i < data.length; i++) {
    const clave = data[i][0];
    let valor = data[i][1];
    
    if (!clave) continue;
    
    config[clave] = parsearValorConfig_(valor);
  }
  
  // Cachear por 5 minutos
  guardarEnCache_(CACHE_KEYS.CONFIGURACION, config, 300, version);
  
  return config;
}

/**
 * Convierte un valor de la hoja Config a su tipo JS.
 * Antes los booleanos reales (casillas) acababan como Number(true) = 1 y
 * las comprobaciones "=== true" nunca se cumplían.
 */
function parsearValorConfig_(valor) {
  if (typeof valor === 'boolean' || typeof valor === 'number') return valor;
  if (valor instanceof Date) return valor;
  const txt = String(valor).trim();
  if (/^(true|false)$/i.test(txt)) return txt.toLowerCase() === 'true';
  if (txt !== '' && !isNaN(txt)) return Number(txt);
  return valor;
}

/**
 * Obtiene un valor específico de configuración
 * @param {string} clave - La clave del parámetro a obtener
 * @param {*} valorPorDefecto - Valor por defecto si no se encuentra
 * @returns {*} El valor configurado o el valor por defecto
 */
function getConfigValue_(clave, valorPorDefecto = null) {
  const config = getConfiguracion_();
  return config[clave] !== undefined && config[clave] !== '' ? config[clave] : valorPorDefecto;
}

/* ============================================
   VALIDACIONES DE LÍMITES
   ============================================ */

/**
 * Valida que el sistema no esté en modo mantenimiento
 * @throws {Error} Si el sistema está en mantenimiento
 */
function validarModoMantenimiento() {
  const modoMantenimiento = getConfigValue_('modo_mantenimiento', false);
  
  if (modoMantenimiento === true) {
    throw new Error("El sistema está en mantenimiento. Inténtalo más tarde.");
  }
  
  Logger.log("✅ Sistema operativo (no en mantenimiento)");
  return true;
}

/**
 * Valida que la fecha no exceda el límite de días a futuro
 * @param {string} fechaISO - Fecha en formato YYYY-MM-DD
 * @throws {Error} Si la fecha excede el límite configurado
 */
function validarDiasVista(fechaISO) {
  const diasMaximo = getConfigValue_('dias_vista_maximo', 5);
  
  const hoy = new Date();
  hoy.setHours(0, 0, 0, 0);
  
  const fechaReserva = new Date(fechaISO + "T00:00:00Z");
  fechaReserva.setHours(0, 0, 0, 0);
  
  const diferenciaMs = fechaReserva - hoy;
  const diasDiferencia = Math.round(diferenciaMs / (1000 * 60 * 60 * 24));
  
  if (diasDiferencia > diasMaximo) {
    throw new Error(`No puedes reservar con más de ${diasMaximo} días de antelación.`);
  }
  
  Logger.log(`✅ Fecha válida: ${diasDiferencia} días de antelación (máx: ${diasMaximo})`);
  return true;
}

/**
 * Valida que haya suficiente antelación antes del tramo
 * @param {string} fechaISO - Fecha en formato YYYY-MM-DD
 * @param {string} tramoId - ID del tramo horario
 * @throws {Error} Si no hay suficiente antelación
 */
function validarAntelacionMinima(fechaISO, tramoId) {
  const minutosMinimos = getConfigValue_('minutos_antelacion', 30);
  
  // Obtener el tramo para conocer su hora de inicio
  const staticData = getDatosEstaticos_();
  const tramo = staticData.tramos.find(t => String(t.id_tramo) === String(tramoId));
  
  if (!tramo || !tramo.hora_inicio) {
    // Si no hay hora, solo validar que no sea una fecha pasada
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);
    const fechaReserva = new Date(fechaISO + "T00:00:00Z");
    fechaReserva.setHours(0, 0, 0, 0);
    
    if (fechaReserva < hoy) {
      throw new Error("No puedes reservar en fechas pasadas.");
    }
    
    Logger.log("⚠️ Tramo sin hora de inicio, solo validando fecha no pasada");
    return true;
  }
  
  // Construir la fecha/hora exacta del inicio del tramo
  // Hora local del centro (zona del script). Antes se usaba UTC: desfase de 1-2 h.
  const [horas, minutos] = String(tramo.hora_inicio).split(':').map(Number);
  const hhmm = ('0' + horas).slice(-2) + ':' + ('0' + (minutos || 0)).slice(-2);
  const fechaHoraTramo = Utilities.parseDate(fechaISO + ' ' + hhmm, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  
  // Obtener la hora actual
  const ahora = new Date();
  
  // Calcular diferencia en minutos
  const diferenciaMs = fechaHoraTramo - ahora;
  const diferenciaMinutos = Math.floor(diferenciaMs / (1000 * 60));
  
  if (diferenciaMinutos < minutosMinimos) {
    throw new Error(`Debes reservar con al menos ${minutosMinimos} minutos de antelación.`);
  }
  
  Logger.log(`✅ Antelación válida: ${diferenciaMinutos} minutos (mín: ${minutosMinimos})`);
  return true;
}

/**
 * horas_cancelacion (Config): antelación mínima para que un usuario cancele.
 * Devuelve el mensaje de error si NO se puede cancelar, o null si sí.
 * Los administradores quedan exentos (se comprueba fuera).
 */
function motivoBloqueoCancelacion_(fechaValor, tramoId) {
  const horas = Math.max(0, parseFloat(getConfigValue_('horas_cancelacion', 0)) || 0);

  const tramo = getDatosEstaticos_().tramos.find(t => String(t.id_tramo).trim() === String(tramoId).trim());
  if (!tramo || !tramo.hora_inicio) return null;

  const tz = Session.getScriptTimeZone();
  const fechaISO = fechaValor instanceof Date
    ? Utilities.formatDate(fechaValor, tz, 'yyyy-MM-dd')
    : String(fechaValor).substring(0, 10);
  const [h, m] = String(tramo.hora_inicio).split(':').map(Number);
  if (isNaN(h)) return null;
  const hhmm = ('0' + h).slice(-2) + ':' + ('0' + (m || 0)).slice(-2);
  const inicio = Utilities.parseDate(fechaISO + ' ' + hhmm, tz, 'yyyy-MM-dd HH:mm');

  if (inicio.getTime() < Date.now()) return 'Esta reserva ya ha comenzado o ha pasado: no se puede cancelar.';
  if (inicio.getTime() - Date.now() < horas * 3600 * 1000) {
    return `Solo se puede cancelar con al menos ${horas} ${horas === 1 ? 'hora' : 'horas'} de antelación. Si necesitas anularla, contacta con un administrador.`;
  }
  return null;
}

/**
 * Valida que el usuario no exceda el límite de reservas activas
 * @param {string} email - Email del usuario
 * @throws {Error} Si el usuario excede el límite de reservas
 */
function validarLimiteReservas(email, reservasActivasPrevias, nuevas) {
  const limiteReservas = getConfigValue_('limite_reservas', 3);

  const reservasActivas = reservasActivasPrevias || getActiveReservations_();
  const emailNorm = String(email).toLowerCase().trim();
  // Solo contar reservas manuales (excluir las generadas por recurrencias)
  const reservasUsuario = reservasActivas.filter(r =>
    String(r.email_usuario).toLowerCase().trim() === emailNorm && !r.id_solicitud_recurrente
  );

  if (reservasUsuario.length + (nuevas || 1) > limiteReservas) {
    if (nuevas > 1 && reservasUsuario.length < limiteReservas) {
      throw new Error(`Con ${nuevas} tramos superarías tu límite de ${limiteReservas} reservas activas (tienes ${reservasUsuario.length}).`);
    }
    throw new Error(`Has alcanzado el límite de ${limiteReservas} reservas activas. Cancela alguna para continuar.`);
  }

  Logger.log(`✅ Límite de reservas: ${reservasUsuario.length}/${limiteReservas}`);
  return true;
}

/* ============================================
   FUNCIÓN AUXILIAR PARA LEER LA CONFIG RÁPIDO Y ACTUALIZAR
   ============================================ */
function getAppConfig() {
  // Usa la configuración cacheada (antes se leía la hoja Config en cada carga de página)
  const cfg = getConfiguracion_();
  return {
    appName: cfg.nombre_centro ? String(cfg.nombre_centro) : "Sistema de Reservas",
    logoUrl: cfg.url_logo ? convertirUrlLogoParaMostrar(String(cfg.url_logo)) : ""
  };
}

/* ============================================
   FUNCIÓN AUXILIAR PARA INCLUIR ARCHIVOS HTML
   ============================================ */

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ============================================
   UTILIDADES DE MANTENIMIENTO
   ============================================ */

function purgarCache() {
  // Los cambios pendientes deben estar en la hoja antes de reconstruir la caché
  SpreadsheetApp.flush();
  MEMO_ = { auth: {}, estaticos: null, config: null };
  CacheService.getScriptCache().put('VERSION_CACHE', Utilities.getUuid(), 21600);
  CacheService.getScriptCache().removeAll([CACHE_KEY_STATIC, CACHE_KEYS.CONFIGURACION, CACHE_KEYS.DISPONIBILIDAD]);

  // Reconstruir ya la caché estática: así la paga quien guarda, no el siguiente usuario que abre la app
  try {
    getDatosEstaticos_();
  } catch (e) {
    Logger.log('⚠️ No se pudo regenerar la caché estática: ' + e.message);
  }

}

/* ============================================
   FUNCIONES PARA MANEJO DE IMÁGENES DE DRIVE
   ============================================ */

/**
 * Extrae el ID de archivo de una URL de Google Drive
 * Soporta varios formatos:
 * - https://drive.google.com/file/d/ID/view
 * - https://drive.google.com/open?id=ID
 * - https://drive.google.com/uc?id=ID
 * @param {string} url - URL de Google Drive
 * @returns {string|null} - ID del archivo o null si no es URL de Drive
 */
function extraerIdDeDriveUrl(url) {
  if (!url || typeof url !== 'string') return null;

  // Patrón 1: /file/d/ID/
  let match = url.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  // Patrón 2: ?id=ID o &id=ID
  match = url.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  // Patrón 3: /d/ID/ (formato corto)
  match = url.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  return null;
}

/**
 * Convierte una URL de Google Drive al formato de imagen pública
 * @param {string} url - URL original (puede ser de Drive o URL directa)
 * @returns {string} - URL convertida para mostrar imagen
 */
function convertirUrlLogoParaMostrar(url) {
  if (!url || typeof url !== 'string') return '';

  // Si ya es una URL de lh3.googleusercontent.com, devolverla tal cual
  if (url.includes('lh3.googleusercontent.com')) return url;

  // Intentar extraer ID de Drive
  const driveId = extraerIdDeDriveUrl(url);
  if (driveId) {
    return 'https://lh3.googleusercontent.com/d/' + driveId;
  }

  // Si no es de Drive, devolver la URL original
  return url;
}

/**
 * Intenta hacer pública una imagen de Google Drive
 * @param {string} url - URL de Google Drive
 * @returns {Object} - { success: boolean, message: string, convertedUrl: string }
 */
function procesarUrlLogoDrive(url) {
  try {
    if (!isUserAdmin()) {
      return { success: false, message: 'No tienes permisos de administrador', convertedUrl: '' };
    }
    if (!url || typeof url !== 'string') {
      return { success: false, message: 'URL vacía', convertedUrl: '' };
    }

    const driveId = extraerIdDeDriveUrl(url);

    // Si no es URL de Drive, simplemente devolver éxito con la URL original
    if (!driveId) {
      return {
        success: true,
        message: 'URL directa (no es de Drive)',
        convertedUrl: url,
        isDrive: false
      };
    }

    const convertedUrl = 'https://lh3.googleusercontent.com/d/' + driveId;

    // Intentar hacer el archivo público
    try {
      const file = DriveApp.getFileById(driveId);

      // Verificar si ya tiene acceso público
      const access = file.getSharingAccess();

      if (access !== DriveApp.Access.ANYONE && access !== DriveApp.Access.ANYONE_WITH_LINK) {
        // Hacer el archivo público (solo lectura)
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        Logger.log('✅ Permisos actualizados para imagen: ' + driveId);

        return {
          success: true,
          message: 'Imagen de Drive configurada como pública correctamente',
          convertedUrl: convertedUrl,
          isDrive: true,
          permissionsChanged: true
        };
      } else {
        return {
          success: true,
          message: 'La imagen de Drive ya era pública',
          convertedUrl: convertedUrl,
          isDrive: true,
          permissionsChanged: false
        };
      }
    } catch (permError) {
      // No tiene permisos para modificar el archivo
      Logger.log('⚠️ No se pudieron cambiar permisos: ' + permError.message);
      return {
        success: true,
        message: 'URL de Drive detectada, pero no se pudieron cambiar los permisos automáticamente. Asegúrate de que la imagen sea pública.',
        convertedUrl: convertedUrl,
        isDrive: true,
        permissionsChanged: false,
        warning: true
      };
    }

  } catch (error) {
    Logger.log('❌ Error procesando URL de logo: ' + error.message);
    return {
      success: false,
      message: 'Error: ' + error.message,
      convertedUrl: url
    };
  }
}

