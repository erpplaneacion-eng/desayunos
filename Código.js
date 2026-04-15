const SPREADSHEET_ID = '1j9B_DDsb2p4zGn2Xq6CBJ69n01s3TwHwimFQxGNbr9o';
const SHEET_PERSONAL = 'PERSONAL';
const SHEET_DESAYUNOS = 'desayunos';
const COMPANY = {
  nombre: 'CHVS',
  lema: 'Bienestar, integracion y mejora continua',
  firma: 'Liderazgo que inspira crecimiento profesional, personal y espiritual.'
};
const ATTENDANCE_OPTIONS = [
  'Si, asistire a la actividad',
  'No podre asistir'
];

const MENUS = {
  huevos: [
    'Rancheros (salchicha, ma\u00edz y queso)',
    'Pericos (tomate y cebolla)',
    'Jam\u00f3n y queso',
    'Ma\u00edz y queso',
    'Cacerola al gusto',
    'Omelette'
  ],
  panaderia: [
    'Pandebono',
    'Pandeyuca',
    'Almoj\u00e1bana',
    'Croissant de queso',
    'Croissant de jam\u00f3n y queso',
    'Bu\u00f1uelo'
  ],
  bebidas: [
    'Chocolate leche 9 oz',
    'Chocolate agua 9 oz',
    'Capuccino 9 oz',
    'Avena',
    'Milo frio',
    'Jugo Naranja',
    'Jugo de Mora',
    'Jugo de Mango',
    'Jugo de mandarina'
  ]
};

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;

  try {
    let result;
    if (action === 'save') {
      const payload = {
        nombre:      e.parameter.nombre      || '',
        asistencia:  e.parameter.asistencia  || '',
        huevos:      e.parameter.huevos      || '',
        panaderia:   e.parameter.panaderia   || '',
        bebida:      e.parameter.bebida      || '',
        observaciones: e.parameter.observaciones || ''
      };
      result = saveBreakfastRegistration(payload);
    } else {
      result = getFormData();
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getFormData() {
  const personal = getPersonalNames_();
  return {
    personal: personal,
    menus: MENUS,
    company: COMPANY,
    attendanceOptions: ATTENDANCE_OPTIONS,
    mesActual: getCurrentEventMonth_(),
    tituloActividad: 'Desayuno de Integracion y Crecimiento',
    descripcionActividad: 'Un espacio para fortalecer las relaciones, la convivencia entre lideres y la mejora continua, impulsando el crecimiento profesional, personal y espiritual.'
  };
}

function saveBreakfastRegistration(payload) {
  validatePayload_(payload);

  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = getOrCreateSheet_(spreadsheet, SHEET_DESAYUNOS);
  const headers = ensureBreakfastHeaders_(sheet);
  const record = buildRecord_(payload, headers);

  const data = sheet.getDataRange().getValues();
  const currentMonth = getCurrentEventMonth_();
  const existingRowIndex = findExistingRegistrationRow_(data, payload.nombre, currentMonth, headers);

  if (existingRowIndex > 0) {
    sheet.getRange(existingRowIndex, 1, 1, headers.length).setValues([record]);
    return {
      ok: true,
      action: 'updated',
      message: 'Tu registro ya exist\u00eda para este mes. Lo actualizamos correctamente.'
    };
  }

  sheet.appendRow(record);
  return {
    ok: true,
    action: 'created',
    message: 'Tu desayuno qued\u00f3 registrado correctamente.'
  };
}

function validatePayload_(payload) {
  if (!payload) {
    throw new Error('No se recibieron datos del formulario.');
  }

  const requiredFields = ['nombre', 'asistencia', 'huevos', 'panaderia', 'bebida'];
  requiredFields.forEach(function(field) {
    if (!payload[field] || String(payload[field]).trim() === '') {
      throw new Error('El campo "' + field + '" es obligatorio.');
    }
  });

  const validNames = getPersonalNames_();
  if (validNames.indexOf(payload.nombre) === -1) {
    throw new Error('El nombre seleccionado no existe en la pesta\u00f1a PERSONAL.');
  }

  if (MENUS.huevos.indexOf(payload.huevos) === -1) {
    throw new Error('La opcion de huevos no es valida.');
  }

  if (MENUS.panaderia.indexOf(payload.panaderia) === -1) {
    throw new Error('La opcion de panaderia no es valida.');
  }

  if (MENUS.bebidas.indexOf(payload.bebida) === -1) {
    throw new Error('La opcion de bebida no es valida.');
  }

  if (ATTENDANCE_OPTIONS.indexOf(payload.asistencia) === -1) {
    throw new Error('La confirmacion de asistencia no es valida.');
  }
}

function getPersonalNames_() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = spreadsheet.getSheetByName(SHEET_PERSONAL);

  if (!sheet) {
    throw new Error('No existe la pesta\u00f1a "' + SHEET_PERSONAL + '".');
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return [];
  }

  const headerRow = values[0].map(function(value) {
    return normalizeHeader_(value);
  });
  const nameColumnIndex = headerRow.indexOf('NOMBRE');

  if (nameColumnIndex === -1) {
    throw new Error('La pesta\u00f1a PERSONAL debe tener una columna llamada NOMBRE.');
  }

  return values.slice(1)
    .map(function(row) {
      return String(row[nameColumnIndex] || '').trim();
    })
    .filter(function(name) {
      return name !== '';
    })
    .sort(function(a, b) {
      return a.localeCompare(b, 'es', { sensitivity: 'base' });
    });
}

function getOrCreateSheet_(spreadsheet, sheetName) {
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  return sheet;
}

function ensureBreakfastHeaders_(sheet) {
  const expectedHeaders = [
    'TIMESTAMP',
    'MES_EVENTO',
    'NOMBRE',
    'ASISTENCIA_ACTIVIDAD',
    'HUEVOS',
    'PANADERIA',
    'BEBIDA',
    'OBSERVACIONES'
  ];

  const lastColumn = Math.max(sheet.getLastColumn(), expectedHeaders.length);
  const firstRow = lastColumn > 0 ? sheet.getRange(1, 1, 1, lastColumn).getValues()[0] : [];
  const normalized = firstRow.map(normalizeHeader_);
  const hasAllHeaders = expectedHeaders.every(function(header, index) {
    return normalized[index] === header;
  });

  if (!hasAllHeaders) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.setFrozenRows(1);
  }

  return expectedHeaders;
}

function buildRecord_(payload, headers) {
  const now = new Date();
  const mesActual = getCurrentEventMonth_();
  const valuesByHeader = {
    TIMESTAMP: Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
    MES_EVENTO: mesActual,
    NOMBRE: String(payload.nombre).trim(),
    ASISTENCIA_ACTIVIDAD: String(payload.asistencia).trim(),
    HUEVOS: String(payload.huevos).trim(),
    PANADERIA: String(payload.panaderia).trim(),
    BEBIDA: String(payload.bebida).trim(),
    OBSERVACIONES: String(payload.observaciones || '').trim()
  };

  return headers.map(function(header) {
    return valuesByHeader[header] || '';
  });
}

function findExistingRegistrationRow_(data, nombre, mesActual, headers) {
  if (data.length < 2) {
    return -1;
  }

  const nameIndex = headers.indexOf('NOMBRE');
  const monthIndex = headers.indexOf('MES_EVENTO');
  const normalizedNombre = normalizeText_(nombre);
  const normalizedMes = normalizeText_(mesActual);

  for (let i = 1; i < data.length; i += 1) {
    const row = data[i];
    if (
      normalizeText_(row[nameIndex]) === normalizedNombre &&
      normalizeText_(row[monthIndex]) === normalizedMes
    ) {
      return i + 1;
    }
  }

  return -1;
}

function getCurrentEventMonth_() {
  const meses = [
    'Enero',
    'Febrero',
    'Marzo',
    'Abril',
    'Mayo',
    'Junio',
    'Julio',
    'Agosto',
    'Septiembre',
    'Octubre',
    'Noviembre',
    'Diciembre'
  ];
  const now = new Date();
  return meses[now.getMonth()] + ' ' + now.getFullYear();
}

function normalizeHeader_(value) {
  return normalizeText_(value).toUpperCase();
}

function normalizeText_(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
}
