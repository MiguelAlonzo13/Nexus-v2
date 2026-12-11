function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return jsonResponse_({ status: 'error', message: 'Abre el script desde Google Sheets (Extensiones > Apps Script).' });
    }

    const recordatorios = leerHoja_(ss, 'Recordatorios');
    const notas = leerHoja_(ss, 'Notas');
    const memoria = leerHoja_(ss, 'Memoria');

    return jsonResponse_({
      status: 'ok',
      recordatorios: recordatorios,
      notas: notas,
      memoria: memoria,
      reminders: recordatorios,
      notes: notas,
      memory: memoria
    });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return jsonResponse_({ status: 'error', message: 'Hoja no vinculada.' });
    }

    const body = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(body);

    if (Array.isArray(data.recordatorios) || Array.isArray(data.reminders)) {
      reemplazarHoja_(ss, 'Recordatorios', data.recordatorios || data.reminders);
    }
    if (Array.isArray(data.notas) || Array.isArray(data.notes)) {
      reemplazarHoja_(ss, 'Notas', data.notas || data.notes);
    }
    if (Array.isArray(data.memoria) || Array.isArray(data.memory)) {
      reemplazarHoja_(ss, 'Memoria', data.memoria || data.memory);
    }

    return jsonResponse_({ status: 'ok' });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

function probarScript() {
  const res = doGet();
  Logger.log(res.getContent());
}

function obtenerOCrearHoja_(ss, nombre) {
  let hoja = ss.getSheetByName(nombre);
  if (!hoja) {
    hoja = ss.insertSheet(nombre);
    hoja.appendRow(['Fecha', 'Contenido']);
  }
  return hoja;
}

function leerHoja_(ss, nombre) {
  const hoja = obtenerOCrearHoja_(ss, nombre);
  const filas = hoja.getDataRange().getValues();
  if (filas.length <= 1) return [];
  return filas.slice(1)
    .filter(f => f[1] !== '' && f[1] !== null && f[1] !== undefined)
    .map(f => String(f[1]));
}

function reemplazarHoja_(ss, nombre, items) {
  const hoja = obtenerOCrearHoja_(ss, nombre);
  hoja.clearContents();
  hoja.appendRow(['Fecha', 'Contenido']);
  const ahora = new Date().toISOString();
  items.forEach(item => {
    const valor = (typeof item === 'string') ? item : (item.text || item.texto || item.content || '');
    if (valor) hoja.appendRow([ahora, String(valor)]);
  });
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
