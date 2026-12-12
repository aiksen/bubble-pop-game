/**
 * Bubble Pop! · Ranking en Google Sheets
 *
 * Pega este código en Extensiones > Apps Script de tu planilla
 * y publícalo como "Aplicación web" (acceso: Cualquier persona).
 * Cada partida terminada agrega una fila en la hoja "Puntajes".
 */

const HOJA = 'Puntajes';
const MAX_PUNTAJE = 5000000;   // puntajes más altos se consideran trampa
const ESPERA_SEGUNDOS = 5;     // un mismo nombre no puede enviar más de 1 puntaje cada 5 s

function hoja_() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = libro.getSheetByName(HOJA);
  if (!hoja) hoja = libro.insertSheet(HOJA);
  if (hoja.getLastRow() === 0) {
    hoja.appendRow(['Fecha', 'Nombre', 'Puntaje', 'Modo', 'Nivel', 'Combo máx.', 'Burbujas']);
    hoja.getRange(1, 1, 1, 7).setFontWeight('bold');
    hoja.setFrozenRows(1);
  }
  return hoja;
}

function respuesta_(datos) {
  return ContentService.createTextOutput(JSON.stringify(datos))
    .setMimeType(ContentService.MimeType.JSON);
}

function entero_(valor, min, max) {
  const n = Math.floor(Number(valor));
  if (!isFinite(n) || n < min || n > max) return null;
  return n;
}

function limpiarNombre_(valor) {
  return String(valor || '')
    .replace(/[\u0000-\u001f<>]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[=+\-@'"]+/, '')   // evita que la planilla lo lea como fórmula
    .trim()
    .slice(0, 16);
}

// El juego envía aquí el resultado de cada partida
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const nombre = limpiarNombre_(d.name);
    const modo = d.mode === 'timeattack' ? 'Contrarreloj' : (d.mode === 'normal' ? 'Normal' : null);
    const puntaje = entero_(d.score, 1, MAX_PUNTAJE);
    const nivel = entero_(d.level, 1, 999);
    const combo = entero_(d.combo, 1, 999) || 1;
    const burbujas = entero_(d.popped, 0, 1000000) || 0;

    if (!nombre || !modo || puntaje === null || nivel === null) {
      return respuesta_({ ok: false, error: 'datos' });
    }

    // Filtro anti-spam
    const cache = CacheService.getScriptCache();
    const clave = 'n_' + Utilities.base64EncodeWebSafe(nombre.toLowerCase());
    if (cache.get(clave)) return respuesta_({ ok: false, error: 'espera' });
    cache.put(clave, '1', ESPERA_SEGUNDOS);

    const candado = LockService.getScriptLock();
    candado.waitLock(10000);
    try {
      hoja_().appendRow([new Date(), nombre, puntaje, modo, nivel, combo, burbujas]);
    } finally {
      candado.releaseLock();
    }
    return respuesta_({ ok: true });
  } catch (err) {
    return respuesta_({ ok: false, error: 'error' });
  }
}

// El botón "Rankings" del juego lee de aquí: el mejor puntaje de cada jugador, por modo
function doGet(e) {
  const top = entero_(e && e.parameter && e.parameter.top, 1, 100) || 20;
  const hoja = hoja_();
  const filas = hoja.getLastRow() - 1;
  const mejores = { normal: {}, timeattack: {} };

  if (filas > 0) {
    hoja.getRange(2, 1, filas, 4).getValues().forEach(function (f) {
      const nombre = String(f[1] || '').trim();
      const puntaje = Number(f[2]) || 0;
      if (!nombre || puntaje <= 0) return;
      const modo = f[3] === 'Contrarreloj' ? 'timeattack' : 'normal';
      const clave = nombre.toLowerCase();
      const actual = mejores[modo][clave];
      if (!actual || puntaje > actual.score) {
        mejores[modo][clave] = {
          name: nombre,
          score: puntaje,
          date: f[0] instanceof Date ? f[0].toISOString() : String(f[0])
        };
      }
    });
  }

  const salida = {};
  ['normal', 'timeattack'].forEach(function (modo) {
    salida[modo] = Object.keys(mejores[modo])
      .map(function (k) { return mejores[modo][k]; })
      .sort(function (a, b) { return b.score - a.score; })
      .slice(0, top);
  });
  return respuesta_(salida);
}
