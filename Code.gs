/**
 * SGMP 2026 — Sistema de Gestión de Mantenciones Preventivas
 * Apps Script backend para la hoja de cálculo del Hospital Hernán Henríquez Aravena
 *
 * Versión: 1
 * Última actualización: 2026
 */

// =========================================================================
// CONFIGURACIÓN
// =========================================================================

const HOJAS = {
  PMP:                  'PMP_2026',
  REGISTRO:             'Registro_MP-2026',
  EVENTOS:              'Eventos',
  PENDIENTES:           'Pendientes',
  PENDIENTES_ACCIONES:  'Pendientes_Acciones',
  ASIGNACIONES:         'Asignaciones_Mensuales'
};

const MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];

const COL_BASE_PMP = [
  'ID', 'N° Carpeta', 'N° Inventario', 'Equipo', 'Servicio', 'Unidad', 'Ubicación',
  'Procedencia', 'Marca', 'Modelo', 'Serie', 'Año de Instalación', 'Vida Útil Residual',
  'Clasificación', 'ENU/Baja', 'Frecuencia MP'
];

const HEADERS = {
  PMP: [
    ...COL_BASE_PMP,
    ...MESES,
    'Familia', 'Estado actual', 'Override manual'
  ],
  REGISTRO: [
    ...COL_BASE_PMP,
    ...MESES.flatMap(m => [m + '_P', m + '_R']),
    'Familia'
  ],
  EVENTOS: [
    'id', 'fecha', 'tipo', 'n_inventario', 'equipo', 'ejecutor',
    'resultado', 'estado', 'n_envio', 'empresa', 'folio', 'observacion'
  ],
  PENDIENTES: [
    'id', 'estado', 'prioridad', 'tipo', 'titulo', 'n_inventario', 'equipo',
    'responsable', 'fecha_creacion', 'fecha_limite', 'descripcion',
    'n_acciones', 'n_adjuntos', 'ultimo_avance'
  ],
  PENDIENTES_ACCIONES: [
    'pendiente_id', 'titulo', 'equipo', 'fecha_accion', 'autor', 'accion'
  ],
  ASIGNACIONES: [
    'mes', 'id_equipo', 'n_inventario', 'equipo', 'responsable'
  ]
};

// =========================================================================
// MENÚ Y APERTURA DE LA APP
// =========================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🛠 SGMP 2026')
    .addItem('Abrir aplicación', 'abrirApp')
    .addSeparator()
    .addItem('Crear/Reiniciar todas las hojas', 'crearHojasNecesarias')
    .addItem('Limpiar todas las hojas', 'limpiarTodasLasHojas')
    .addToUi();
}

function abrirApp() {
  crearHojasNecesarias(false);

  const html = HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SGMP 2026 — Hospital HHA')
    .setWidth(1400)
    .setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'SGMP 2026');
}

// =========================================================================
// CREACIÓN DE HOJAS
// =========================================================================

function crearHojasNecesarias(mostrarToast) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.entries(HOJAS).forEach(([clave, nombre]) => {
    let sheet = ss.getSheetByName(nombre);
    if (!sheet) {
      sheet = ss.insertSheet(nombre);
    }
    const headerRow = HEADERS[clave];
    if (!headerRow) return;

    sheet.getRange(1, 1, 1, headerRow.length).setValues([headerRow]);

    sheet.getRange(1, 1, 1, headerRow.length)
      .setFontWeight('bold')
      .setBackground('#161b22')
      .setFontColor('#e6edf3')
      .setHorizontalAlignment('left');

    sheet.setFrozenRows(1);

    if (clave === 'PMP') {
      sheet.setColumnWidth(1, 50);
      sheet.setColumnWidth(2, 80);
      sheet.setColumnWidth(3, 110);
      sheet.setColumnWidth(4, 220);
      sheet.setColumnWidth(5, 160);
    }
    if (clave === 'REGISTRO') {
      sheet.setColumnWidth(1, 50);
      sheet.setColumnWidth(3, 110);
      sheet.setColumnWidth(4, 220);
    }
  });

  const ordenDeseado = [
    HOJAS.PMP, HOJAS.REGISTRO, HOJAS.EVENTOS,
    HOJAS.PENDIENTES, HOJAS.PENDIENTES_ACCIONES, HOJAS.ASIGNACIONES
  ];
  ordenDeseado.forEach((nombre, idx) => {
    const sh = ss.getSheetByName(nombre);
    if (sh) {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(idx + 1);
    }
  });
  const pmpSh = ss.getSheetByName(HOJAS.PMP);
  if (pmpSh) ss.setActiveSheet(pmpSh);

  if (mostrarToast !== false) {
    ss.toast('Hojas creadas/verificadas: ' + Object.values(HOJAS).join(', '), 'SGMP 2026', 5);
  }
}

function limpiarTodasLasHojas() {
  const ui = SpreadsheetApp.getUi();
  const respuesta = ui.alert(
    'Confirmar limpieza',
    '¿Eliminar TODOS los datos de las 6 hojas? Los encabezados se mantienen.',
    ui.ButtonSet.OK_CANCEL
  );
  if (respuesta !== ui.Button.OK) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.values(HOJAS).forEach(nombre => {
    const sh = ss.getSheetByName(nombre);
    if (!sh) return;
    const lastRow = sh.getLastRow();
    if (lastRow > 1) {
      sh.getRange(2, 1, lastRow - 1, sh.getMaxColumns()).clearContent();
    }
  });
  ss.toast('Todas las hojas limpiadas (excepto encabezados).', 'SGMP 2026', 5);
}

// =========================================================================
// API PARA LA APP HTML
// =========================================================================

function sincronizarTodo(payload) {
  try {
    if (!payload || typeof payload !== 'object') {
      return { ok: false, mensaje: 'Payload inválido o vacío.' };
    }

    crearHojasNecesarias(false);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const conteos = {};

    if (Array.isArray(payload.pmp)) {
      const sh = ss.getSheetByName(HOJAS.PMP);
      limpiarDatos(sh);
      if (payload.pmp.length > 0) {
        const headers = HEADERS.PMP;
        const filas = payload.pmp.map(eq => headers.map(h => mapearCampoPMP(eq, h)));
        sh.getRange(2, 1, filas.length, headers.length).setValues(filas);
      }
      conteos.pmp = payload.pmp.length;
    }

    if (Array.isArray(payload.registro)) {
      const sh = ss.getSheetByName(HOJAS.REGISTRO);
      limpiarDatos(sh);
      if (payload.registro.length > 0) {
        const headers = HEADERS.REGISTRO;
        const filas = payload.registro.map(r => headers.map(h => mapearCampoRegistro(r, h)));
        sh.getRange(2, 1, filas.length, headers.length).setValues(filas);
      }
      conteos.registro = payload.registro.length;
    }

    if (Array.isArray(payload.eventos)) {
      const sh = ss.getSheetByName(HOJAS.EVENTOS);
      limpiarDatos(sh);
      if (payload.eventos.length > 0) {
        const headers = HEADERS.EVENTOS;
        const filas = payload.eventos.map(e => [
          e.id, e.date, e.type, e.equipInv, e.equipName, e.ejecutor,
          e.resultado, e.estado, e.nenvio, e.empresa, e.folio, e.obs
        ]);
        sh.getRange(2, 1, filas.length, headers.length).setValues(filas);
      }
      conteos.eventos = payload.eventos.length;
    }

    if (Array.isArray(payload.pendientes)) {
      const sh = ss.getSheetByName(HOJAS.PENDIENTES);
      limpiarDatos(sh);
      if (payload.pendientes.length > 0) {
        const filas = payload.pendientes.map(p => {
          const ultimoAvance = (p.actions && p.actions.length)
            ? `${p.actions[0].date} · ${p.actions[0].author}: ${p.actions[0].text}`
            : '';
          return [
            p.id, p.status, p.prio, p.tipo, p.titulo, p.equipInv, p.equipName,
            p.resp, p.created, p.due, p.desc,
            (p.actions||[]).length, (p.attachmentIds||[]).length, ultimoAvance
          ];
        });
        sh.getRange(2, 1, filas.length, HEADERS.PENDIENTES.length).setValues(filas);
      }
      conteos.pendientes = payload.pendientes.length;
    }

    const sh = ss.getSheetByName(HOJAS.PENDIENTES_ACCIONES);
    limpiarDatos(sh);
    let allAcciones = [];
    if (Array.isArray(payload.pendientes)) {
      payload.pendientes.forEach(p => {
        (p.actions || []).forEach(a => {
          allAcciones.push([p.id, p.titulo, p.equipName, a.date, a.author, a.text]);
        });
      });
    }
    if (allAcciones.length > 0) {
      sh.getRange(2, 1, allAcciones.length, HEADERS.PENDIENTES_ACCIONES.length).setValues(allAcciones);
    }
    conteos.pendientes_acciones = allAcciones.length;

    const shA = ss.getSheetByName(HOJAS.ASIGNACIONES);
    limpiarDatos(shA);
    let asigFilas = [];
    if (payload.asignacionesMensuales && typeof payload.asignacionesMensuales === 'object') {
      Object.entries(payload.asignacionesMensuales).forEach(([mes, asigsDelMes]) => {
        Object.entries(asigsDelMes).forEach(([idEquipo, responsable]) => {
          const eq = (payload.pmp || []).find(e => String(e['ID']) === String(idEquipo));
          asigFilas.push([
            mes, idEquipo,
            eq ? eq['N° Inventario'] : '',
            eq ? eq['Equipo'] : '',
            responsable
          ]);
        });
      });
    }
    if (asigFilas.length > 0) {
      shA.getRange(2, 1, asigFilas.length, HEADERS.ASIGNACIONES.length).setValues(asigFilas);
    }
    conteos.asignaciones = asigFilas.length;

    return {
      ok: true,
      mensaje: 'Sincronización completada.',
      conteos: conteos,
      timestamp: new Date().toISOString()
    };

  } catch (err) {
    return {
      ok: false,
      mensaje: 'Error: ' + err.message,
      stack: err.stack
    };
  }
}

function cargarTodo() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const resultado = {
      pmp: [],
      registro: [],
      eventos: [],
      pendientes: [],
      asignacionesMensuales: {}
    };

    let sh = ss.getSheetByName(HOJAS.PMP);
    if (sh && sh.getLastRow() > 1) {
      const headers = HEADERS.PMP;
      const data = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
      resultado.pmp = data.map(row => {
        const obj = { isHeader: false };
        headers.forEach((h, i) => obj[h] = row[i] != null ? String(row[i]) : '');
        obj.isSlot = !obj['N° Inventario'] || obj['N° Inventario'] === '0';
        obj.family = obj['Familia'] || 'Otros';
        return obj;
      });
    }

    sh = ss.getSheetByName(HOJAS.REGISTRO);
    if (sh && sh.getLastRow() > 1) {
      const headers = HEADERS.REGISTRO;
      const data = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
      resultado.registro = data.map(row => {
        const obj = { isHeader: false };
        headers.forEach((h, i) => obj[h] = row[i] != null ? String(row[i]) : '');
        return obj;
      });
    }

    sh = ss.getSheetByName(HOJAS.EVENTOS);
    if (sh && sh.getLastRow() > 1) {
      const data = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.EVENTOS.length).getValues();
      resultado.eventos = data.map(row => ({
        id: Number(row[0]) || Date.now(),
        date: String(row[1] || ''),
        type: String(row[2] || ''),
        equipInv: String(row[3] || ''),
        equipName: String(row[4] || ''),
        ejecutor: String(row[5] || ''),
        resultado: String(row[6] || ''),
        estado: String(row[7] || ''),
        nenvio: String(row[8] || ''),
        empresa: String(row[9] || ''),
        folio: String(row[10] || ''),
        obs: String(row[11] || '')
      }));
    }

    sh = ss.getSheetByName(HOJAS.PENDIENTES);
    if (sh && sh.getLastRow() > 1) {
      const data = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.PENDIENTES.length).getValues();
      resultado.pendientes = data.map(row => ({
        id: Number(row[0]) || Date.now(),
        status: String(row[1] || ''),
        prio: String(row[2] || ''),
        tipo: String(row[3] || ''),
        titulo: String(row[4] || ''),
        equipInv: String(row[5] || ''),
        equipName: String(row[6] || ''),
        resp: String(row[7] || ''),
        created: String(row[8] || ''),
        due: String(row[9] || ''),
        desc: String(row[10] || ''),
        actions: [],
        attachmentIds: []
      }));
    }

    sh = ss.getSheetByName(HOJAS.PENDIENTES_ACCIONES);
    if (sh && sh.getLastRow() > 1) {
      const data = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.PENDIENTES_ACCIONES.length).getValues();
      const porPend = {};
      data.forEach(row => {
        const pid = Number(row[0]);
        if (!porPend[pid]) porPend[pid] = [];
        porPend[pid].push({
          date: String(row[3] || ''),
          author: String(row[4] || ''),
          text: String(row[5] || '')
        });
      });
      resultado.pendientes.forEach(p => {
        if (porPend[p.id]) p.actions = porPend[p.id];
      });
    }

    sh = ss.getSheetByName(HOJAS.ASIGNACIONES);
    if (sh && sh.getLastRow() > 1) {
      const data = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.ASIGNACIONES.length).getValues();
      data.forEach(row => {
        const mes = String(row[0] || '');
        const id = String(row[1] || '');
        const resp = String(row[4] || '');
        if (!mes || !id) return;
        if (!resultado.asignacionesMensuales[mes]) resultado.asignacionesMensuales[mes] = {};
        resultado.asignacionesMensuales[mes][id] = resp;
      });
    }

    return { ok: true, datos: resultado, timestamp: new Date().toISOString() };

  } catch (err) {
    return { ok: false, mensaje: 'Error: ' + err.message, stack: err.stack };
  }
}

function obtenerConteosActuales() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const conteos = {};
  Object.entries(HOJAS).forEach(([clave, nombre]) => {
    const sh = ss.getSheetByName(nombre);
    conteos[clave] = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
  });
  return conteos;
}

// =========================================================================
// HELPERS INTERNOS
// =========================================================================

function limpiarDatos(sheet) {
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow > 1 && lastCol > 0) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }
}

function mapearCampoPMP(eq, header) {
  if (COL_BASE_PMP.includes(header)) return eq[header] || '';
  if (MESES.includes(header)) return eq[header] || '';
  if (header === 'Familia') return eq.family || '';
  if (header === 'Estado actual') {
    return eq._estadoCalculado || '';
  }
  if (header === 'Override manual') {
    return eq._estadoOverride ? `Sí (${eq._estadoOverrideFecha || ''})` : '';
  }
  return '';
}

function mapearCampoRegistro(r, header) {
  if (COL_BASE_PMP.includes(header)) return r[header] || '';
  if (header.endsWith('_P') || header.endsWith('_R')) return r[header] || '';
  if (header === 'Familia') return r.family || '';
  return '';
}

function aplicarValidacionResponsable(rango) {
  const tecnicos = [
    'Carlos Bahamondes Seguel', 'Cristián Beltrán Oviedo', 'Cristina Rozas Urrutia',
    'Daniel Díaz Neira', 'Ignacio Berner Bergara', 'Macarena Toledo',
    'Marco Ulloa', 'Matías Soazo Garrido', 'Personal externo',
    'Ricardo Matus Aroca', 'Tito Millapán Riquelme'
  ];
  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(tecnicos, true)
    .setAllowInvalid(false)
    .setHelpText('Seleccione un técnico de la lista oficial.')
    .build();
  rango.setDataValidation(regla);
}
