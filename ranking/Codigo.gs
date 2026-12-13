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

/* Filtro de groserías (el mismo que usa el juego) e insultos para el nombre del jugador.
   Antes de comparar, el texto se normaliza: mayúsculas, acentos, números o
   símbolos en vez de letras (p3n3, @), letras repetidas (peeene), espacios
   o puntos intercalados (p.e.n.e) y letras que suenan igual (k/c, v/b, z/s, w/hu). */
const BadNames = (() => {
    // Se bloquean aunque estén dentro de otra palabra ("elpene", "pico123")
    const INSIDE = [
        // Español (con chilenismos)
        'pene', 'vagina', 'pichula', 'pico', 'tula', 'cojon', 'clitoris', 'semen', 'teton', 'tetona', 'tetas',
        'poronga', 'verga', 'polla', 'pija', 'chocho', 'conchetu', 'conchesu', 'conchadesu', 'conchatu',
        'chucha', 'chuchetu', 'ctumare', 'tumadre', 'tumare', 'putamadre', 'puta', 'puto', 'prostitut',
        'perra', 'zorra', 'maraco', 'maricon', 'marica', 'culiao', 'culiado', 'culiar', 'culear', 'qliao',
        'culo', 'ojete', 'mierda', 'cagon', 'cagar', 'cagada', 'follar', 'joder', 'jodete', 'carajo', 'cabron',
        'pendejo', 'pendeja', 'malparid', 'gonorrea', 'mamon', 'mamahuevo', 'mamaguevo', 'chupalo', 'chupala',
        'chupame', 'pajero', 'pajera', 'sacowea', 'weon', 'aweonao', 'ahueonao', 'huevon', 'guevon', 'hueon',
        'gueon', 'webon', 'imbecil', 'idiota', 'estupid', 'tarado', 'tarada', 'retrasad', 'subnormal', 'mongol',
        'baboso', 'babosa', 'tonto', 'tonta', 'nazi', 'hitler', 'violador', 'porno', 'sexo', 'sexy', 'sexual',
        'orgasm', 'masturb',
        // Inglés
        'fuck', 'fuk', 'shit', 'bitch', 'cunt', 'pussy', 'penis', 'asshole', 'bastard', 'nigga', 'nigger',
        'faggot', 'retard', 'whore', 'slut', 'dildo', 'boobs', 'cocksuck', 'motherf', 'wanker', 'kkk'
    ];
    // Solo se bloquean como palabra suelta o como nombre completo
    const WHOLE = [
        'wn', 'wea', 'ctm', 'csm', 'hdp', 'ql', 'qlo', 'poto', 'raja', 'paja', 'cola', 'pito', 'orto', 'maraca',
        'concha', 'teta', 'ano', 'caca', 'coño', 'bobo', 'boba', 'mrd', 'ptm', 'dick', 'cock', 'cum', 'fag',
        'rape', 'ass', 'tit', 'tits', 'sex', 'wtf', 'stfu', 'gtfo', 'fu'
    ];
    // Palabras normales que contienen alguna de las de arriba (no se bloquean)
    const ALLOWED = [
        'penelop', 'epico', 'tipico', 'tropico', 'topico', 'picolo', 'picor', 'pijama', 'computa', 'computo',
        'diputa', 'diputo', 'imputa', 'reputa', 'disputa', 'disputo', 'tulio', 'tulip', 'espatula', 'capitula',
        'escula', 'masculo', 'calculo', 'vergara', 'bergamo', 'berganza', 'maricarmen', 'maricruz', 'maricel',
        'mongolia', 'nigeria'
    ];

    function base(raw, digitsAsLetters) {
        let s = String(raw || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
        if (digitsAsLetters) {
            const leet = { '0': 'o', '1': 'i', '2': 'z', '3': 'e', '4': 'a', '5': 's', '6': 'g', '7': 't', '8': 'b', '9': 'g',
                '@': 'a', '$': 's', '!': 'i', '|': 'i', '€': 'e', '¡': 'i' };
            return s.replace(/[0-9@$!|€¡]/g, c => leet[c]);
        }
        return s.replace(/[0-9]/g, ' ');
    }

    // Une letras que suenan igual: ph->f, h muda, k/q->c, z->s, v->b, y->i, x->cs, ge/gi->je/ji, w->gu
    function sound(w) {
        return w
            .replace(/ph/g, 'f')
            .replace(/([cs])h/g, '$1\u0001')
            .replace(/h/g, '')
            .replace(/\u0001/g, 'h')
            .replace(/qu(?=[ei])/g, 'c')
            .replace(/[kq]/g, 'c')
            .replace(/z/g, 's')
            .replace(/v/g, 'b')
            .replace(/y/g, 'i')
            .replace(/x/g, 'cs')
            .replace(/g(?=[ei])/g, 'j')
            .replace(/w/g, 'gu');
    }

    // "peeeene" -> "peene" y "pene"
    const shorten = w => [w, w.replace(/(.)\1{2,}/g, '$1$1'), w.replace(/(.)\1+/g, '$1')];
    const prep = w => sound(base(w, false).replace(/[^a-z]/g, ''));
    const inside = [...new Set(INSIDE.map(prep))];
    const whole = new Set(WHOLE.map(prep));
    const allowed = [...new Set(ALLOWED.map(prep))].sort((a, b) => b.length - a.length);

    function hasBadPart(text) {
        let rest = text;
        allowed.forEach(a => { rest = rest.split(a).join('|'); });
        return inside.some(w => rest.includes(w));
    }

    // true si el nombre tiene una grosería o insulto
    function check(raw) {
        for (const digitsAsLetters of [true, false]) {
            const text = base(raw, digitsAsLetters);
            const compact = sound(text.replace(/[^a-z]/g, ''));
            const words = text.split(/[^a-z]+/).filter(Boolean).map(sound);
            for (const w of [compact, ...words]) {
                for (const v of shorten(w)) {
                    if (whole.has(v) || hasBadPart(v)) return true;
                }
            }
        }
        return false;
    }

    return { check };
})();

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
    if (BadNames.check(nombre)) return respuesta_({ ok: false, error: 'nombre' });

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
  const top = entero_(e && e.parameter && e.parameter.top, 1, 100) || 10;
  const hoja = hoja_();
  const filas = hoja.getLastRow() - 1;
  const mejores = { normal: {}, timeattack: {} };

  if (filas > 0) {
    hoja.getRange(2, 1, filas, 4).getValues().forEach(function (f) {
      const nombre = String(f[1] || '').trim();
      const puntaje = Number(f[2]) || 0;
      if (!nombre || puntaje <= 0 || BadNames.check(nombre)) return;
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
