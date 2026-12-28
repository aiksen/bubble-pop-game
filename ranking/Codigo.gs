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
    // Se bloquean aunque estén pegadas a otras letras de la misma palabra ("elpene", "pichula123")
    const INSIDE = [
        // Español (con chilenismos)
        'pene', 'vagina', 'pichula', 'cojon', 'clitoris', 'teton', 'tetona', 'tetas',
        'poronga', 'chocho', 'conchetu', 'conchesu', 'conchadesu', 'conchatu',
        'chucha', 'chuchetu', 'ctumare', 'tumadre', 'tumare', 'putamadre', 'puta', 'prostitut',
        'maricon', 'culiao', 'culiado', 'culiar', 'culear', 'qliao',
        'culo', 'ojete', 'mierda', 'cagar', 'cagada', 'follar', 'jodete', 'cabron',
        'pendejo', 'pendeja', 'malparid', 'gonorrea', 'mamahuevo', 'mamaguevo', 'chupalo', 'chupala',
        'chupame', 'pajero', 'pajera', 'sacowea', 'weon', 'aweonao', 'ahueonao', 'huevon', 'guevon', 'hueon',
        'gueon', 'webon', 'imbecil', 'idiota', 'estupid', 'retrasad', 'subnormal',
        'hitler', 'violador', 'porno', 'orgasm', 'masturb',
        // Inglés
        'fuck', 'bitch', 'pussy', 'asshole', 'nigga', 'nigger',
        'faggot', 'whore', 'dildo', 'boobs', 'cocksuck', 'motherf', 'wanker'
    ];
    // Se bloquean solo como palabra completa (también en plural): dentro de otra
    // palabra aparecen en nombres reales (Caputo, Vergara, Zorrilla, Ignazio, Semenov)
    const WHOLE = [
        'puto', 'putito', 'putita', 'polla', 'verga', 'pija', 'perra', 'zorra', 'marica', 'maraco', 'maraca', 'mamon', 'cagon',
        'joder', 'carajo', 'semen', 'sexo', 'sexy', 'sexual', 'mongol', 'mongolico', 'tarado', 'tarada', 'tula',
        'baboso', 'babosa', 'tonto', 'tonta', 'nazi', 'neonazi', 'bobo', 'boba',
        'wn', 'wea', 'ctm', 'csm', 'hdp', 'ql', 'qlo', 'poto', 'paja', 'orto', 'teta', 'ano', 'caca', 'mrd', 'ptm',
        'fuking', 'coño', 'shit', 'bullshit', 'cunt', 'penis', 'bastard', 'retard', 'retarded', 'slut', 'kkk',
        'cum', 'fag', 'rape', 'rapist', 'ass', 'tit', 'sex', 'wtf', 'stfu', 'gtfo'
    ];
    // También son nombres o apellidos (Marco Pico, Ana Concha, Dick Turner): se bloquean
    // solo si no hay un nombre al lado ("pico", "el pico", "chupa el pico")
    const ALONE = ['pico', 'concha', 'raja', 'cola', 'pito', 'dick', 'cock', 'fuk'];
    const FILLER = ['el', 'la', 'los', 'las', 'un', 'una', 'mi', 'tu', 'su', 'de', 'come', 'chupa', 'big', 'my', 'the', 'suck'];
    // Palabras y nombres normales que contienen alguna de INSIDE (no se bloquean)
    const ALLOWED = [
        'penelop', 'penezic', 'openheimer', 'oppenheimer', 'computa', 'diputa', 'imputa', 'reputa', 'disputa',
        'masculo', 'calculo', 'mccullo', 'mcculo', 'mculo', 'mikulov', 'kuleskov'
    ];
    // Nombres reales que suenan como una grosería: se aceptan escritos exactamente así
    const REAL_NAMES = new Set(['marika', 'hanno', 'anno', 'gun', 'kloss', 'cloos', 'phuc', 'tuula', 'tulla', 'fucci', 'dildora', 'jankovitch', 'pennestri']);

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
    const insideSet = new Set(inside);
    const alone = new Set(ALONE.map(prep));
    const filler = new Set(FILLER.map(prep));
    // Insultos de varias palabras: se buscan también con el nombre todo junto
    const phrases = ['conchetu', 'conchatu', 'conchesu', 'conchadesu', 'conchadetu', 'chuchetu', 'tumadre', 'putamadre', 'mamahuevo', 'motherf', 'cocksuck'].map(prep);

    function hasBadPart(text) {
        let rest = text;
        allowed.forEach(a => { rest = rest.split(a).join('|'); });
        return inside.some(w => rest.includes(w));
    }

    const singular = w => w.replace(/s$/, '');
    const isWhole = w => whole.has(w) || whole.has(singular(w));
    const isBadWord = w => shorten(w).some(v => isWhole(v) || hasBadPart(v));

    // true si el nombre tiene una grosería o insulto.
    // Cada palabra se revisa por separado, para no juntar por accidente el final
    // de un nombre con el comienzo del apellido ("Ana Silva", "Mari Cabrera").
    function check(raw) {
        for (const digitsAsLetters of [true, false]) {
            const words = base(raw, digitsAsLetters).split(/[^a-z]+/).filter(w => w && !REAL_NAMES.has(w));
            const sounds = words.map(sound);
            if (sounds.some(isBadWord)) return true;

            // Palabra escrita con separaciones: "p.e.n.e", "p u t a", "pu-ta"
            const pieces = words.map(w => w.length <= 2 ? w : '|').join('').split('|').filter(Boolean);
            if (pieces.some(p => isBadWord(sound(p)))) return true;
            const joined = sound(words.join(''));
            if (shorten(joined).some(v => isWhole(v) || insideSet.has(v) || phrases.some(p => v.includes(p)))) return true;

            const rest = sounds.filter(w => !filler.has(w));
            if (rest.length && rest.every(w => shorten(w).some(v => alone.has(v) || alone.has(singular(v))))) return true;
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
