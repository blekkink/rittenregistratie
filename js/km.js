// Kilometerstand herkennen uit getypte of ingesproken tekst, plus spraakherkenning.
//
// parseKm('123.456')                                   -> 123456
// parseKm('honderddrieëntwintigduizend vierhonderdzesenvijftig') -> 123456
// parseKm('een twee drie vier vijf zes')               -> 123456
// parseKm('kilometerstand 123 456 km')                 -> 123456

const WORDS = {
  nul: 0, een: 1, twee: 2, drie: 3, vier: 4, vijf: 5, zes: 6, zeven: 7, acht: 8, negen: 9,
  tien: 10, elf: 11, twaalf: 12, dertien: 13, veertien: 14, vijftien: 15, zestien: 16,
  zeventien: 17, achttien: 18, negentien: 19, twintig: 20, dertig: 30, veertig: 40,
  vijftig: 50, zestig: 60, zeventig: 70, tachtig: 80, negentig: 90,
  honderd: 100, duizend: 1000, miljoen: 1000000,
};
const KEYS = [...Object.keys(WORDS), 'en'].sort((a, b) => b.length - a.length);

/** Splitst een woord als 'vijfentwintigduizend' in getal-tokens; null als het geen getalwoord is. */
function tokenizeWord(word, i = 0) {
  if (i === word.length) return [];
  for (const key of KEYS) {
    if (word.startsWith(key, i)) {
      const rest = tokenizeWord(word, i + key.length);
      if (rest) return [key === 'en' ? { conj: true } : { v: WORDS[key] }, ...rest];
    }
  }
  return null;
}

function evaluate(tokens) {
  let total = 0;
  let current = 0;
  let seen = false;
  for (const t of tokens) {
    if (t.conj) continue;
    seen = true;
    const word = t.digits == null;
    if (word && t.v === 100) current = (current || 1) * 100;
    else if (word && t.v === 1000) {
      total += (current || 1) * 1000;
      current = 0;
    } else if (word && t.v === 1000000) {
      total = (total + (current || 1)) * 1000000;
      current = 0;
    } else current += t.v;
  }
  return seen ? total + current : null;
}

function parseDigitGroup(raw) {
  let g = raw.replace(/[.,]+$/, ''); // leestekens aan het eind
  g = g.replace(/[.,]\d{1,2}$/, ''); // decimalen (bijv. ',5') weglaten
  const digits = g.replace(/[.,]/g, '');
  return /^\d+$/.test(digits) ? { v: parseInt(digits, 10), digits } : null;
}

/** Zet getypte of ingesproken tekst om naar een hele kilometerstand, of null. */
export function parseKm(input) {
  if (input == null) return null;
  if (typeof input === 'number') return Number.isFinite(input) && input >= 0 ? Math.round(input) : null;
  let s = String(input).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  s = s.replace(/\bkomma\b[\s\S]*$/, ' ');
  const parts = s.match(/\d[\d.,]*|[a-z]+/g) || [];
  const tokens = [];
  for (const part of parts) {
    if (/^\d/.test(part)) {
      const g = parseDigitGroup(part);
      if (g) tokens.push(g);
    } else {
      const t = tokenizeWord(part);
      if (t && t.some((x) => !x.conj)) tokens.push(...t);
    }
  }
  const nums = tokens.filter((t) => !t.conj);
  if (!nums.length) return null;
  const groups = nums.filter((t) => t.digits != null);
  const hasMultiplier = nums.some((t) => t.digits == null && t.v >= 100);
  let value;
  if (groups.length && !hasMultiplier) {
    // Cijfers (eventueel in groepjes, '123 456'); losse woorden als 'een' negeren.
    value = parseInt(groups.map((g) => g.digits).join(''), 10);
  } else if (!groups.length && nums.length >= 2 && nums.length === tokens.length && nums.every((t) => t.v <= 9)) {
    // Cijfer voor cijfer uitgesproken: 'een twee drie vier vijf zes'.
    value = parseInt(nums.map((t) => t.v).join(''), 10);
  } else {
    value = evaluate(tokens);
  }
  return Number.isFinite(value) && value >= 0 && value <= 9999999 ? value : null;
}

/** Kiest uit de alternatieven van de spraakherkenning het eerste getal dat in het verwachte bereik valt. */
export function pickBest(alternatives, range) {
  const parsed = (alternatives || []).map((text) => ({ text, value: parseKm(text) })).filter((p) => p.value != null);
  if (!parsed.length) return null;
  if (range) {
    const fit = parsed.find((p) => p.value >= range[0] && p.value <= range[1]);
    if (fit) return fit;
  }
  return parsed[0];
}

export function speechSupported() {
  return typeof window !== 'undefined' && !!(window.SpeechRecognition || window.webkitSpeechRecognition);
}

function speechError(code, message) {
  const e = new Error(message || code);
  e.code = code;
  return e;
}

/**
 * Luistert één keer naar de gebruiker (Nederlands). Geeft { promise, stop }.
 * De promise levert een lijst alternatieve transcripties (beste eerst).
 * Moet direct vanuit een tik worden gestart (eis van Safari).
 */
export function listen({ lang = 'nl-NL', onInterim, maxMs = 10000 } = {}) {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) return { promise: Promise.reject(speechError('unsupported')), stop() {} };
  const rec = new SR();
  rec.lang = lang;
  rec.continuous = false;
  rec.interimResults = true;
  rec.maxAlternatives = 5;
  let alternatives = [];
  let settled = false;
  let timer = null;
  let resolveFn;
  let rejectFn;
  const promise = new Promise((res, rej) => {
    resolveFn = res;
    rejectFn = rej;
  });
  const finish = (error) => {
    if (settled) return;
    settled = true;
    clearTimeout(timer);
    try {
      rec.stop();
    } catch (_) {
      /* al gestopt */
    }
    if (alternatives.length && alternatives[0]) resolveFn(alternatives);
    else rejectFn(error || speechError('no-speech'));
  };
  rec.onresult = (event) => {
    let prefix = '';
    for (let i = 0; i < event.results.length - 1; i++) prefix += `${event.results[i][0].transcript} `;
    const last = event.results[event.results.length - 1];
    const list = [];
    for (let j = 0; j < last.length; j++) list.push(`${prefix}${last[j].transcript}`.trim());
    alternatives = list;
    if (onInterim) onInterim(list[0] || '');
    if (last.isFinal) finish();
  };
  rec.onerror = (event) => finish(speechError(event.error || 'error'));
  rec.onend = () => finish();
  timer = setTimeout(() => {
    try {
      rec.stop();
    } catch (_) {
      /* negeren */
    }
    setTimeout(() => finish(), 1200);
  }, maxMs);
  try {
    rec.start();
  } catch (e) {
    finish(speechError('start-failed', e.message));
  }
  return {
    promise,
    stop() {
      try {
        rec.stop();
      } catch (_) {
        /* negeren */
      }
    },
  };
}
