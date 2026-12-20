/**
 * MOTOR HN — API inicial de solo lectura
 * Plataforma: Google Apps Script
 *
 * Configuración de hojas:
 * 1. Vehículos: gid 382852765
 * 2. Servicios: gid 1504182605
 * 3. Publicidad: gid 1896578438
 *
 * Esta primera versión SOLO verifica conexión y consulta datos.
 * No publica, edita ni elimina registros.
 */

const MOTOR_HN_CONFIG = Object.freeze({
  SPREADSHEET_ID: '12-WGsFJjhQUCBc0QoYqaiKR-HTHvyukCUY45G10z1a8',
  SHEETS: Object.freeze({
    VEHICULOS: 382852765,
    SERVICIOS: 1504182605,
    PUBLICIDAD: 1896578438
  }),
  ANUNCIO_INTERMEDIO_SEGUNDOS: 10,
  VIGENCIA_VEHICULO_DIAS: 30
});

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action || 'health').toLowerCase();

  try {
    let result;

    switch (action) {
      case 'health':
        result = getHealth_();
        break;
      case 'vehicles':
        result = getVehicles_();
        break;
      case 'services':
        result = getServices_();
        break;
      case 'ads':
        result = getAds_();
        break;
      default:
        return jsonOutput_({
          ok: false,
          error: 'Acción no reconocida.',
          allowed: ['health', 'vehicles', 'services', 'ads']
        });
    }

    return jsonOutput_({ ok: true, data: result });
  } catch (error) {
    console.error(error && error.stack ? error.stack : error);
    return jsonOutput_({
      ok: false,
      error: 'No se pudo completar la consulta.',
      detail: String(error && error.message ? error.message : error)
    });
  }
}

function getHealth_() {
  const ss = SpreadsheetApp.openById(MOTOR_HN_CONFIG.SPREADSHEET_ID);
  const checks = {};

  Object.keys(MOTOR_HN_CONFIG.SHEETS).forEach(function(key) {
    const gid = MOTOR_HN_CONFIG.SHEETS[key];
    const sheet = findSheetByGid_(ss, gid);
    checks[key] = {
      found: Boolean(sheet),
      sheetName: sheet ? sheet.getName() : null,
      gid: gid
    };
  });

  return {
    project: 'MOTOR HN',
    status: Object.keys(checks).every(function(key) { return checks[key].found; })
      ? 'connected'
      : 'missing_sheets',
    checkedAt: new Date().toISOString(),
    sheets: checks,
    adDurationSeconds: MOTOR_HN_CONFIG.ANUNCIO_INTERMEDIO_SEGUNDOS
  };
}

function getVehicles_() {
  const rows = readSheetObjects_(MOTOR_HN_CONFIG.SHEETS.VEHICULOS);
  const now = new Date();

  return rows
    .filter(function(row) {
      const status = normalize_(row.ESTADO);
      if (status && status !== 'DISPONIBLE') return false;

      const expiry = parseDate_(row.FECHA_VENCIMIENTO);
      if (expiry && expiry.getTime() <= now.getTime()) return false;

      return true;
    })
    .sort(function(a, b) {
      return dateValue_(b.FECHA_PUBLICACION) - dateValue_(a.FECHA_PUBLICACION);
    })
    .slice(0, 4)
    .map(function(row) {
      return pickPublicFields_(row, [
        'ID_PUBLICACION', 'TIPO_VEHICULO', 'MARCA', 'MODELO', 'AÑO',
        'PRECIO_HNL', 'DESCRIPCION', 'FOTO_FRONTAL_URL', 'FOTO_TRASERA_URL',
        'FOTO_LATERAL_IZQUIERDA_URL', 'FOTO_LATERAL_DERECHA_URL',
        'FOTO_PRINCIPAL_URL', 'DEPARTAMENTO', 'MUNICIPIO', 'WHATSAPP',
        'FECHA_PUBLICACION', 'FECHA_VENCIMIENTO', 'ESTADO'
      ]);
    });
}

function getServices_() {
  return readSheetObjects_(MOTOR_HN_CONFIG.SHEETS.SERVICIOS)
    .filter(function(row) {
      const status = normalize_(row.ESTADO);
      return !status || status === 'ACTIVO';
    })
    .map(function(row) {
      return pickPublicFields_(row, [
        'ID_SERVICIO', 'TIPO_SERVICIO', 'NOMBRE_COMERCIAL', 'DESCRIPCION',
        'ESPECIALIDADES', 'DEPARTAMENTO', 'MUNICIPIO', 'DIRECCION_REFERENCIA',
        'TELEFONO', 'WHATSAPP', 'HORARIOS', 'COBERTURA', 'FOTO_LOGO_URL',
        'FOTOS_ADICIONALES_URLS', 'URL_DESTINO', 'ESTADO'
      ]);
    });
}

function getAds_() {
  return readSheetObjects_(MOTOR_HN_CONFIG.SHEETS.PUBLICIDAD)
    .filter(function(row) {
      return normalize_(row.ESTADO) === 'ACTIVO';
    })
    .map(function(row) {
      return pickPublicFields_(row, [
        'ID_ANUNCIO', 'TIPO_ESPACIO', 'NOMBRE_ANUNCIO', 'CLIENTE',
        'FORMATO', 'URL_IMAGEN_VIDEO', 'TEXTO_ANUNCIO', 'URL_DESTINO',
        'FECHA_INICIO', 'FECHA_FINAL', 'MODALIDAD_PAQUETE', 'PRECIO_HNL',
        'IMPRESIONES_CONTRATADAS', 'IMPRESIONES_VALIDAS', 'CLICS',
        'POSICION_BOTONERA', 'ESTADO'
      ]);
    });
}

function readSheetObjects_(gid) {
  const ss = SpreadsheetApp.openById(MOTOR_HN_CONFIG.SPREADSHEET_ID);
  const sheet = findSheetByGid_(ss, gid);

  if (!sheet) {
    throw new Error('No se encontró una pestaña con gid ' + gid);
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0].map(function(value) {
    return String(value).trim();
  });

  return values.slice(1)
    .filter(function(row) {
      return row.some(function(value) { return value !== '' && value !== null; });
    })
    .map(function(row) {
      const object = {};
      headers.forEach(function(header, index) {
        if (header) object[header] = normalizeCell_(row[index]);
      });
      return object;
    });
}

function findSheetByGid_(spreadsheet, gid) {
  const sheets = spreadsheet.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === Number(gid)) return sheets[i];
  }
  return null;
}

function pickPublicFields_(source, allowedFields) {
  const result = {};
  allowedFields.forEach(function(field) {
    if (Object.prototype.hasOwnProperty.call(source, field)) {
      result[field] = source[field];
    }
  });
  return result;
}

function normalizeCell_(value) {
  if (value instanceof Date) return value.toISOString();
  return value;
}

function normalize_(value) {
  return String(value == null ? '' : value).trim().toUpperCase();
}

function parseDate_(value) {
  if (!value) return null;
  const date = value instanceof Date ? value : new Date(value);
  return isNaN(date.getTime()) ? null : date;
}

function dateValue_(value) {
  const date = parseDate_(value);
  return date ? date.getTime() : 0;
}

function jsonOutput_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Ejecutar manualmente desde el editor de Apps Script para probar
 * permisos y acceso a las tres pestañas antes de implementar el despliegue.
 */
function testConnection() {
  const result = getHealth_();
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}
