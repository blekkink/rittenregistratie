// Rittenregistratie – hoofdscherm, ritformulier, instellingen, export en herstel.

import * as db from './db.js';
import { locate, reverseGeocode, matchPlace } from './geo.js';
import { parseKm, listen, speechSupported, pickBest } from './km.js';
import { buildWorkbook, parseWorkbook, exportFileName, XLSX_MIME } from './excel.js';
import { TYPES, TYPE_LABELS, sortTrips, annotate, emptyTotals, addToTotals, shortAddress, tripDistance } from './model.js';
import {
  $, $$, uid, fmtKm, fmtTime, dayLabel, isoDate, hhmm, dateFromInputs, fmtDuration, relativeTime, escapeHtml, sleep, capitalize,
} from './util.js';

export const APP_VERSION = '1.1.0';

const state = {
  trips: [],
  settings: { plate: '', model: '', driver: '', defaultType: 'zakelijk' },
  places: [],
  lastExport: null,
  listLimit: 30,
};

let form = null; // het geopende ritformulier
let speech = null; // lopende spraakherkenning
let speechBroken = false; // spraakherkenning in de app werkt niet: gebruik dicteren via het toetsenbord
let startJob = null; // vertreklocatie die na 'Rit starten' op de achtergrond wordt bepaald
let starting = false; // voorkomt dat een dubbele tik twee ritten start

// Alleen GPS-posities uit de eerste anderhalve minuut na vertrek tellen als vertreklocatie. Gaat de app
// tussendoor naar de achtergrond, dan levert iOS de positie anders pas bij terugkomst: op de bestemming.
const START_FIX_WINDOW = 90 * 1000;

// ---------------------------------------------------------------- gegevens

const activeTrip = () => state.trips.find((t) => t.status === 'active') || null;
const doneTrips = () => sortTrips(state.trips.filter((t) => t.status === 'done' && t.end));

/** Laatste afgeronde rit die vóór `beforeIso` begon (zonder de rit `excludeId`). */
function previousTrip(beforeIso, excludeId) {
  let prev = null;
  for (const t of doneTrips()) {
    if (t.id === excludeId) continue;
    if (beforeIso && t.start.time >= beforeIso) break;
    prev = t;
  }
  return prev;
}

/** Eindstand van de laatste afgeronde rit vóór nu, of null als die (nog) niet bekend is. */
function lastKnownKm() {
  const prev = previousTrip(new Date().toISOString());
  return prev && Number.isFinite(prev.end.km) ? prev.end.km : null;
}

// Eerst het geheugen bijwerken en dan pas de database: zo werkt wat intussen op de achtergrond loopt
// (vertreklocatie, adressen opzoeken) altijd met de nieuwste versie van een rit.
async function saveTrip(trip) {
  const i = state.trips.findIndex((t) => t.id === trip.id);
  const previous = i >= 0 ? state.trips[i] : null;
  if (i >= 0) state.trips[i] = trip;
  else state.trips.push(trip);
  try {
    await db.putTrip(trip);
  } catch (e) {
    const j = state.trips.indexOf(trip);
    if (j >= 0) {
      if (previous) state.trips[j] = previous;
      else state.trips.splice(j, 1);
    }
    throw e;
  }
}

async function removeTrip(id) {
  const trip = state.trips.find((t) => t.id === id);
  state.trips = state.trips.filter((t) => t.id !== id);
  try {
    await db.deleteTrip(id);
  } catch (e) {
    if (trip && !state.trips.some((t) => t.id === id)) state.trips.push(trip);
    throw e;
  }
}

const newPoint = (time, km = null) => ({ time, address: '', km, lat: null, lon: null, acc: null, place: null, addrPending: false });
const round6 = (x) => Math.round(x * 1e6) / 1e6;

// ---------------------------------------------------------------- algemeen

function show(view) {
  for (const v of $$('.view')) v.hidden = v.id !== `view-${view}`;
  window.scrollTo(0, 0);
}

let toastTimer = null;
function toast(message, ms = 3200) {
  const el = $('#toast');
  el.textContent = message;
  el.hidden = false;
  requestAnimationFrame(() => el.classList.add('show'));
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    el.classList.remove('show');
    setTimeout(() => (el.hidden = true), 250);
  }, ms);
}

// ---------------------------------------------------------------- hoofdscherm

function renderHome() {
  const s = state.settings;
  $('#car-label').textContent = [s.plate, s.model].filter(Boolean).join(' · ') || 'Tik rechtsboven om je auto in te stellen';

  const a = activeTrip();
  $('#card-idle').hidden = !!a;
  $('#card-active').hidden = !a;
  if (a) {
    $('#active-start-time').textContent = `${dayLabel(a.start.time)}, ${fmtTime(a.start.time)}`;
    $('#active-start-addr').textContent = startAddressText(a);
    $('#active-start-km').textContent = `${fmtKm(a.start.km)} km`;
    $('#active-type').textContent = TYPE_LABELS[a.type] + (a.purpose ? ` · ${a.purpose}` : '');
    renderActiveDuration();
  } else {
    const km = lastKnownKm();
    $('#idle-info').textContent = km != null ? `Geen rit actief · laatste stand ${fmtKm(km)} km` : 'Geen rit actief';
  }
  renderInstallHint();
  renderStats();
  renderExportInfo();
  renderList();
}

function renderActiveDuration() {
  const a = activeTrip();
  if (a) $('#active-duration').textContent = fmtDuration((Date.now() - new Date(a.start.time)) / 60000);
}

/** Tekst voor het vertrekadres van een rit, ook terwijl de locatie nog wordt bepaald. */
function startAddressText(trip, unknown = 'onbekend – tik op Wijzigen om het in te vullen') {
  const p = trip.start;
  if (p.address) return p.address;
  if (startJob && startJob.id === trip.id) return startJob.best ? `locatie bepalen… (± ${startJob.best.acc} m)` : 'locatie bepalen…';
  if (p.addrPending) return 'adres wordt opgezocht…';
  return unknown;
}

function renderActiveStart() {
  const a = activeTrip();
  if (a) $('#active-start-addr').textContent = startAddressText(a);
}

function renderInstallHint() {
  const standalone = window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
  const ios = /iphone|ipad|ipod/i.test(navigator.userAgent);
  let dismissed = false;
  try {
    dismissed = localStorage.getItem('installHintDismissed') === '1';
  } catch (_) {
    /* geen opslag */
  }
  $('#install-hint').hidden = standalone || !ios || dismissed;
}

function renderStats() {
  const now = new Date();
  const month = emptyTotals();
  const year = emptyTotals();
  for (const t of doneTrips()) {
    const d = new Date(t.start.time);
    if (d.getFullYear() !== now.getFullYear()) continue;
    addToTotals(year, t);
    if (d.getMonth() === now.getMonth()) addToTotals(month, t);
  }
  const monthName = capitalize(now.toLocaleDateString('nl-NL', { month: 'long' }));
  $('#stats').innerHTML = `
    <div class="stats-head">
      <span>${escapeHtml(monthName)}</span>
      <span>${month.count} ${month.count === 1 ? 'rit' : 'ritten'} · <b>${fmtKm(month.total)} km</b></span>
    </div>
    <div class="stats-grid">
      <div class="stat"><span class="stat-label">Zakelijk</span><span class="stat-value">${fmtKm(month.zakelijk)}</span></div>
      <div class="stat"><span class="stat-label">Woon-werk</span><span class="stat-value">${fmtKm(month.woonwerk)}</span></div>
      <div class="stat"><span class="stat-label">Privé</span><span class="stat-value">${fmtKm(month.prive)}</span></div>
    </div>
    <div class="year-line">
      <span>Privé in ${now.getFullYear()}: <b>${fmtKm(year.prive)} km</b> <span class="muted">(grens bijtelling: 500 km)</span></span>
      <span class="bar" aria-hidden="true"><span class="${year.prive > 500 ? 'over' : ''}" style="width:${Math.min(100, year.prive / 5)}%"></span></span>
    </div>`;
}

function renderExportInfo() {
  const done = doneTrips();
  const last = state.lastExport;
  let text;
  if (!done.length) text = 'Nog geen ritten om te exporteren.';
  else if (!last) text = `${done.length} ${done.length === 1 ? 'rit' : 'ritten'}, nog niet geëxporteerd.`;
  else {
    const changed = done.filter((t) => (t.updatedAt || '') > last.at).length;
    text = `Laatste export ${relativeTime(last.at)}. ${
      changed ? `${changed} ${changed === 1 ? 'rit' : 'ritten'} nieuw of gewijzigd sindsdien.` : 'Alle ritten staan erin.'
    }`;
  }
  $('#export-info').textContent = text;
  $('#btn-export').disabled = !done.length;
}

function renderList() {
  const all = annotate(doneTrips()).reverse();
  const listEl = $('#trip-list');
  if (!all.length) {
    listEl.innerHTML = '<p class="empty">Nog geen ritten. Tik op <b>Rit starten</b> zodra je vertrekt.</p>';
    $('#btn-more').hidden = true;
    return;
  }
  let html = '';
  let lastDay = '';
  for (const t of all.slice(0, state.listLimit)) {
    const day = dayLabel(t.start.time);
    if (day !== lastDay) {
      html += `<h3 class="day">${escapeHtml(day)}</h3>`;
      lastDay = day;
    }
    html += `<button type="button" class="trip" data-id="${escapeHtml(t.id)}">
      <span class="trip-time">${fmtTime(t.start.time)}<small>${fmtTime(t.end.time)}</small></span>
      <span class="trip-main">
        <span class="trip-route">${escapeHtml(shortAddress(t.start))} <span class="arrow">→</span> ${escapeHtml(shortAddress(t.end))}</span>
        <span class="trip-meta"><span class="tag tag-${escapeHtml(t.type)}">${TYPE_LABELS[t.type] || ''}</span>${
          t.purpose ? `<span class="purpose">${escapeHtml(t.purpose)}</span>` : ''
        }</span>
        ${t.issues.length ? `<span class="trip-warn">⚠︎ ${escapeHtml(t.issues.join(' · '))}</span>` : ''}
      </span>
      <span class="trip-km">${fmtKm(tripDistance(t))}<small>km</small></span>
    </button>`;
  }
  listEl.innerHTML = html;
  $('#btn-more').hidden = all.length <= state.listLimit;
}

// ---------------------------------------------------------------- ritformulier

const MODES = {
  start: { title: 'Rit starten', submit: 'Rit starten', btn: 'go' },
  stop: { title: 'Rit beëindigen', submit: 'Rit opslaan', btn: 'stop' },
  edit: { title: 'Rit wijzigen', submit: 'Wijzigingen opslaan', btn: 'primary' },
  'edit-active': { title: 'Lopende rit wijzigen', submit: 'Wijzigingen opslaan', btn: 'primary' },
  add: { title: 'Rit achteraf toevoegen', submit: 'Rit toevoegen', btn: 'primary' },
};

/**
 * Rit starten met één tik: de beginstand is de eindstand van de vorige rit, de vertrektijd is nu en de
 * vertreklocatie wordt op de achtergrond bepaald. Alleen als er nog geen beginstand bekend is (de
 * allereerste rit) verschijnt het formulier.
 */
async function onStartClick() {
  if (starting || activeTrip()) return;
  const km = lastKnownKm();
  if (km == null) {
    openStart();
    return;
  }
  starting = true;
  const nowIso = new Date().toISOString();
  const trip = {
    id: uid(), status: 'active', type: state.settings.defaultType || 'zakelijk', purpose: '', route: '', source: 'live',
    start: newPoint(nowIso, km), end: null, createdAt: nowIso, updatedAt: nowIso,
  };
  try {
    await saveTrip(trip);
  } catch (e) {
    toast(`Starten is mislukt: ${e.message}`);
    return;
  } finally {
    starting = false;
  }
  trackStartLocation(trip);
  renderHome();
  toast(`Rit gestart met beginstand ${fmtKm(km)} km. Goede reis!`);
}

/** Bepaalt op de achtergrond de vertreklocatie van een net gestarte rit en zoekt het adres op. */
function trackStartLocation(trip) {
  cancelStartLocation();
  const t0 = new Date(trip.start.time).getTime();
  const job = { id: trip.id, ctrl: new AbortController(), best: null, cancelled: false };
  startJob = job;
  const usable = (p) => !!p && p.time - t0 <= START_FIX_WINDOW;
  locate({
    signal: job.ctrl.signal,
    onProgress: (p) => {
      if (job.cancelled || !usable(p)) return;
      job.best = p;
      renderActiveStart();
    },
  })
    .then((p) => ({ fix: usable(p) ? p : job.best, error: null }))
    .catch((e) => ({ fix: job.best, error: e }))
    .then(async ({ fix, error }) => {
      if (startJob === job) startJob = null;
      if (job.cancelled) return;
      if (fix) await applyStartFix(job.id, fix);
      else if (error && !job.ctrl.signal.aborted) toast(`Vertreklocatie niet gevonden. ${error.message}`, 6000);
      renderActiveStart();
      syncFormStart(state.trips.find((t) => t.id === job.id));
    })
    .catch((e) => console.error(e));
}

/** Stopt het bepalen van de vertreklocatie zonder iets op te slaan (rit geannuleerd of gewist). */
function cancelStartLocation() {
  if (!startJob) return;
  startJob.cancelled = true;
  startJob.ctrl.abort();
  startJob = null;
}

/** De app gaat naar de achtergrond (iOS pauzeert hem dan): rond af met de beste positie tot nu toe. */
function finishStartLocationNow() {
  if (startJob) startJob.ctrl.abort();
}

/** Legt de gevonden vertreklocatie vast, tenzij de rit intussen is geannuleerd of het adres zelf is ingevuld. */
async function applyStartFix(id, fix) {
  const cur = state.trips.find((t) => t.id === id);
  if (!cur || cur.start.lat != null || cur.start.address) return;
  const t = structuredClone(cur);
  const p = t.start;
  p.lat = round6(fix.lat);
  p.lon = round6(fix.lon);
  p.acc = fix.acc;
  const match = matchPlace(fix.lat, fix.lon, state.places);
  p.address = match ? match.place.address : '';
  p.place = match ? match.place.name : null;
  p.addrPending = !match;
  t.updatedAt = new Date().toISOString();
  await saveTrip(t);
  syncFormStart(t);
  if (!form) renderHome();
  if (p.addrPending) resolvePendingAddresses();
}

/** Neemt een later gevonden vertreklocatie of -adres over in een geopend formulier van dezelfde rit. */
function syncFormStart(trip) {
  if (!form || !trip || form.trip.id !== trip.id) return;
  if (form.mode === 'stop') {
    form.trip.start = structuredClone(trip.start); // het vertrek wordt hier niet bewerkt
    renderStopSummary();
    return;
  }
  if (!form.hasStart) return;
  const addrEl = $('#f-start-addr');
  if (addrEl.dataset.userEdited || addrEl.value.trim()) return; // zelf ingevuld: niet overschrijven
  const p = trip.start;
  if (p.lat != null) {
    Object.assign(form.trip.start, { lat: p.lat, lon: p.lon, acc: p.acc, place: p.place, address: p.address, addrPending: p.addrPending });
  }
  addrEl.value = p.address || '';
  if (p.address) setStatus('start', 'ok', p.place ? `★ ${p.place}` : `Vertrekadres gevonden${p.acc != null ? ` (GPS ± ${p.acc} m)` : ''}`);
  else if (p.addrPending) setStatus('start', 'loading', 'Adres opzoeken…');
  else if (!(startJob && startJob.id === trip.id)) setStatus('start', 'error', 'Vertreklocatie niet gevonden. Vul het adres zelf in of kies een vaste locatie.');
}

/** Formulier voor een rit waarvan de beginstand nog niet bekend is (de allereerste rit). */
function openStart() {
  const nowIso = new Date().toISOString();
  form = {
    mode: 'start',
    trip: {
      id: uid(), status: 'active', type: state.settings.defaultType || 'zakelijk', purpose: '', route: '', source: 'live',
      start: newPoint(nowIso), end: null,
    },
  };
  openForm();
  setHeard(
    'start',
    doneTrips().length
      ? 'De eindstand van je vorige rit is niet bekend. Vul de kilometerstand in.'
      : 'Eerste rit: vul de kilometerstand één keer in. Daarna neemt de app hem bij elke rit over van de vorige.',
    'info'
  );
  captureLocation('start');
}

function openStop() {
  const a = activeTrip();
  if (!a) return;
  form = { mode: 'stop', trip: structuredClone(a) };
  form.trip.end = newPoint(new Date().toISOString());
  openForm();
  captureLocation('end');
}

function openEdit(id) {
  const t = state.trips.find((x) => x.id === id);
  if (!t) return;
  form = { mode: t.status === 'active' ? 'edit-active' : 'edit', trip: structuredClone(t) };
  openForm();
}

function openAdd() {
  const end = new Date();
  const start = new Date(end.getTime() - 30 * 60000);
  const prev = previousTrip(start.toISOString());
  form = {
    mode: 'add',
    trip: {
      id: uid(), status: 'done', type: state.settings.defaultType || 'zakelijk', purpose: '', route: '', source: 'manual',
      start: newPoint(start.toISOString(), prev ? prev.end.km : null), end: newPoint(end.toISOString()),
    },
  };
  openForm();
}

function openForm() {
  const { mode, trip } = form;
  const m = MODES[mode];
  form.editing = mode === 'edit' || mode === 'add' || mode === 'edit-active';
  form.hasStart = mode !== 'stop';
  form.hasEnd = mode === 'stop' || mode === 'edit' || mode === 'add';

  $('#trip-title').textContent = m.title;
  renderStopSummary();
  $('#f-when').hidden = !form.editing;
  $('#f-end-time-wrap').hidden = !form.hasEnd;
  if (form.editing) {
    $('#f-date').value = isoDate(trip.start.time);
    $('#f-start-time').value = hhmm(trip.start.time);
    $('#f-end-time').value = trip.end ? hhmm(trip.end.time) : '';
  }
  $('#f-start').hidden = !form.hasStart;
  $('#f-end').hidden = !form.hasEnd;
  for (const which of ['start', 'end']) {
    const p = trip[which];
    const addr = $(`#f-${which}-addr`);
    addr.value = p ? p.address || '' : '';
    delete addr.dataset.userEdited;
    const km = $(`#f-${which}-km`);
    km.value = p && p.km != null ? String(p.km) : '';
    km.setAttribute('inputmode', 'numeric');
    delete km.dataset.dictation;
    setStatus(which, p && p.place ? 'ok' : '', p && p.place ? `★ ${p.place}` : '');
    setHeard(which, '');
  }
  if (form.hasStart && startJob && startJob.id === trip.id && !trip.start.address) {
    setStatus('start', 'loading', 'Vertreklocatie wordt nog bepaald…');
  }
  setType(trip.type);
  $('#f-purpose').value = trip.purpose || '';
  $('#f-route').value = trip.route || '';
  $('#f-more').open = !!trip.route;
  $('#f-delete').hidden = mode !== 'edit';
  const submit = $('#f-submit');
  submit.textContent = m.submit;
  submit.className = `btn big ${m.btn}`;
  renderPlaceSelects();
  renderPurposeList();
  hideError();
  updateKmHints();
  show('trip');
}

function renderStopSummary() {
  const summary = $('#f-summary');
  summary.hidden = !form || form.mode !== 'stop';
  if (summary.hidden) return;
  const { start } = form.trip;
  summary.innerHTML = `<span class="muted">Vertrokken</span> <b>${escapeHtml(dayLabel(start.time).toLowerCase())} om ${fmtTime(start.time)}</b><br>
    ${escapeHtml(startAddressText(form.trip, 'adres onbekend'))}<br>
    <span class="muted">Beginstand</span> <b>${fmtKm(start.km)} km</b>`;
}

function closeForm() {
  if (speech) speech.stop();
  form = null;
  renderHome();
  show('home');
}

function setStatus(which, kind, text) {
  const el = $(`#f-${which}-status`);
  el.className = `loc-status ${kind || ''}`;
  el.textContent = text || '';
  el.hidden = !text;
}

function setHeard(which, text, kind = '') {
  const el = $(`#f-${which}-heard`);
  el.textContent = text || '';
  el.className = `heard ${kind}`;
  el.hidden = !text;
}

function setType(type) {
  if (!form) return;
  form.type = TYPES.includes(type) ? type : 'zakelijk';
  for (const b of $$('#f-type button')) b.setAttribute('aria-pressed', String(b.dataset.type === form.type));
}

function startIsoFromInputs() {
  const d = $('#f-date').value;
  const t = $('#f-start-time').value;
  return d && t ? dateFromInputs(d, t).toISOString() : null;
}

function updateKmHints() {
  if (!form) return;
  const { trip } = form;
  let hint = '';
  if (form.hasStart) {
    const ref = (form.editing && startIsoFromInputs()) || trip.start.time;
    const prev = previousTrip(ref, trip.id);
    if (prev) {
      hint = `Vorige eindstand: ${fmtKm(prev.end.km)} km`;
      const v = parseKm($('#f-start-km').value);
      if (v != null && v !== prev.end.km) {
        const gap = v - prev.end.km;
        hint += gap > 0 ? ` · ${fmtKm(gap)} km niet geregistreerd` : ` · ${fmtKm(-gap)} km lager!`;
      }
    }
  }
  const hintEl = $('#f-start-hint');
  hintEl.textContent = hint;
  hintEl.hidden = !hint;

  let text = '';
  let warn = false;
  if (form.hasEnd) {
    const s = form.hasStart ? parseKm($('#f-start-km').value) : trip.start.km;
    const e = parseKm($('#f-end-km').value);
    if (s != null && e != null) {
      if (e >= s) text = `Afstand: ${fmtKm(e - s)} km`;
      else {
        text = `Eindstand is lager dan de beginstand (${fmtKm(s)} km)`;
        warn = true;
      }
    }
  }
  const dist = $('#f-distance');
  dist.textContent = text;
  dist.hidden = !text;
  dist.classList.toggle('warn', warn);
}

/** Bepaalt de GPS-positie voor vertrek ('start') of aankomst ('end') en zoekt het adres op. */
async function captureLocation(which) {
  const f = form;
  if (!f) return;
  const seq = (f.locSeq = (f.locSeq || 0) + 1);
  const current = () => form === f && f.locSeq === seq;
  setStatus(which, 'loading', 'Locatie bepalen…');
  let pos;
  try {
    pos = await locate({
      onProgress: (p) => {
        if (current()) setStatus(which, 'loading', `Locatie bepalen… ± ${p.acc} m`);
      },
    });
  } catch (e) {
    if (current()) setStatus(which, 'error', `${e.message} Vul het adres zelf in of kies een vaste locatie.`);
    return;
  }
  if (!current()) return;
  const point = f.trip[which];
  point.lat = round6(pos.lat);
  point.lon = round6(pos.lon);
  point.acc = pos.acc;
  const addrEl = $(`#f-${which}-addr`);

  const match = matchPlace(pos.lat, pos.lon, state.places);
  if (match) {
    if (!addrEl.dataset.userEdited) {
      addrEl.value = match.place.address;
      point.place = match.place.name;
    }
    setStatus(which, 'ok', `★ ${match.place.name} (${Math.round(match.distance)} m van het opgeslagen punt)`);
    return;
  }

  setStatus(which, 'loading', `Adres opzoeken… (GPS ± ${pos.acc} m)`);
  try {
    const res = await reverseGeocode(pos.lat, pos.lon);
    if (!current()) return;
    if (!addrEl.dataset.userEdited) {
      addrEl.value = res.address;
      point.place = null;
    }
    const far = res.distance != null && res.distance > 75 ? ` · dichtstbijzijnde adres op ${res.distance} m` : '';
    setStatus(which, 'ok', `GPS ± ${pos.acc} m · ${res.source}${far}`);
  } catch (_) {
    if (!current()) return;
    setStatus(which, 'warn', 'Adres opzoeken lukt nu niet (geen internet?). De GPS-positie is bewaard; het adres wordt later automatisch ingevuld.');
  }
}

function renderPlaceSelects() {
  const options = state.places.map((p) => `<option value="${escapeHtml(p.id)}">${escapeHtml(p.name)}</option>`).join('');
  for (const sel of $$('select[data-places]')) {
    sel.innerHTML = `<option value="">Vaste locatie…</option>${options}<option value="__add">＋ Adres bewaren…</option>`;
    sel.value = '';
  }
}

function renderPurposeList() {
  const seen = new Set();
  const items = [];
  for (const t of sortTrips(state.trips).reverse()) {
    const p = (t.purpose || '').trim();
    if (p && !seen.has(p.toLowerCase())) {
      seen.add(p.toLowerCase());
      items.push(p);
      if (items.length >= 15) break;
    }
  }
  $('#purpose-list').innerHTML = items.map((p) => `<option value="${escapeHtml(p)}"></option>`).join('');
}

async function onPlaceSelect(sel) {
  const which = sel.dataset.places;
  const value = sel.value;
  sel.value = '';
  if (!value || !form) return;
  const point = form.trip[which];
  const addrEl = $(`#f-${which}-addr`);
  if (value === '__add') {
    const address = addrEl.value.trim();
    if (!address) {
      toast('Vul eerst een adres in.');
      return;
    }
    const name = (window.prompt('Naam voor deze vaste locatie (bijv. Thuis of Kantoor):', point.place || '') || '').trim();
    if (!name) return;
    state.places.push({ id: uid(), name, address, lat: point.lat, lon: point.lon });
    await db.setKV('places', state.places);
    point.place = name;
    renderPlaceSelects();
    setStatus(which, 'ok', `★ ${name} bewaard${point.lat == null ? ' (zonder GPS-punt: alleen handmatig te kiezen)' : ''}`);
    return;
  }
  const place = state.places.find((p) => p.id === value);
  if (!place) return;
  addrEl.value = place.address;
  addrEl.dataset.userEdited = '1';
  point.place = place.name;
  if (point.lat == null && Number.isFinite(place.lat)) {
    point.lat = place.lat;
    point.lon = place.lon;
    point.acc = null;
  }
  setStatus(which, 'ok', `★ ${place.name}`);
}

// ---------------------------------------------------------------- spraak

function expectedRange(which) {
  if (!form) return null;
  if (which === 'end') {
    const s = form.hasStart ? parseKm($('#f-start-km').value) : form.trip.start.km;
    return s != null ? [s, s + 2500] : null;
  }
  const prev = previousTrip((form.editing && startIsoFromInputs()) || form.trip.start.time, form.trip.id);
  return prev ? [prev.end.km - 100, prev.end.km + 10000] : null;
}

function useKeyboardDictation(input, which, focusNow, code) {
  input.setAttribute('inputmode', 'text');
  input.dataset.dictation = '1';
  if (focusNow) {
    setHeard(which, 'Tik op de microfoon 🎤 op het toetsenbord en spreek de kilometerstand in.', 'info');
    input.blur();
    input.focus();
  } else {
    setHeard(
      which,
      `Spraakherkenning in de app werkt hier niet${code ? ` (${code})` : ''}. Tik op het invoerveld en gebruik de microfoon 🎤 op het toetsenbord.`,
      'info'
    );
  }
}

function onMic(which, button) {
  const input = $(`#f-${which}-km`);
  if (speech) {
    speech.stop();
    return;
  }
  if (speechBroken || !speechSupported()) {
    useKeyboardDictation(input, which, true);
    return;
  }
  button.classList.add('listening');
  button.setAttribute('aria-label', 'Stop met luisteren');
  setHeard(which, 'Luisteren… zeg de kilometerstand', 'live');
  const session = listen({ onInterim: (text) => setHeard(which, `“${text}”`, 'live') });
  speech = session;
  session.promise
    .then((alternatives) => {
      const best = pickBest(alternatives, expectedRange(which));
      if (best) {
        input.value = String(best.value);
        setHeard(which, `Gehoord: “${best.text}” → ${fmtKm(best.value)} km`, 'ok');
        updateKmHints();
      } else {
        setHeard(which, `Geen getal herkend in “${alternatives[0]}”. Probeer opnieuw of typ de stand.`, 'warn');
      }
    })
    .catch((e) => {
      const code = e && e.code;
      if (code === 'no-speech' || code === 'aborted') {
        setHeard(which, 'Niets gehoord. Tik nogmaals op de microfoon en spreek de stand in.', 'warn');
        return;
      }
      if (['not-allowed', 'service-not-allowed', 'unsupported', 'start-failed', 'audio-capture'].includes(code)) speechBroken = true;
      useKeyboardDictation(input, which, false, code);
    })
    .finally(() => {
      speech = null;
      button.classList.remove('listening');
      button.setAttribute('aria-label', 'Kilometerstand inspreken');
    });
}

// ---------------------------------------------------------------- opslaan

function showError(message) {
  const el = $('#f-error');
  el.textContent = message;
  el.hidden = false;
  el.scrollIntoView({ block: 'center', behavior: 'smooth' });
}

function hideError() {
  $('#f-error').hidden = true;
}

function readKm(id, label) {
  const raw = $(id).value.trim();
  if (!raw) return { error: `Vul de kilometerstand bij ${label} in.` };
  const v = parseKm(raw);
  return v == null ? { error: `“${raw}” is geen geldige kilometerstand.` } : { value: v };
}

async function onSubmit(event) {
  event.preventDefault();
  if (!form) return;
  const { mode } = form;
  const t = structuredClone(form.trip);
  hideError();
  const clean = (s) => s.replace(/\s*\n+\s*/g, ', ').trim();
  t.type = form.type;
  t.purpose = $('#f-purpose').value.trim();
  t.route = $('#f-route').value.trim();
  if (mode === 'stop') {
    // Het vertrek wordt hier niet bewerkt: neem de nieuwste versie (het adres kan intussen zijn gevonden).
    const cur = state.trips.find((x) => x.id === t.id);
    if (cur) t.start = structuredClone(cur.start);
  }

  if (form.hasStart) {
    t.start.address = clean($('#f-start-addr').value);
    const km = readKm('#f-start-km', 'vertrek');
    if (km.error) return showError(km.error);
    t.start.km = km.value;
  }
  if (form.hasEnd) {
    t.end.address = clean($('#f-end-addr').value);
    const km = readKm('#f-end-km', 'aankomst');
    if (km.error) return showError(km.error);
    t.end.km = km.value;
  }
  if (form.editing) {
    const d = $('#f-date').value;
    const st = $('#f-start-time').value;
    if (!d || !st) return showError('Vul de datum en de vertrektijd in.');
    const start = dateFromInputs(d, st);
    t.start.time = start.toISOString();
    if (form.hasEnd) {
      const et = $('#f-end-time').value;
      if (!et) return showError('Vul de aankomsttijd in.');
      let end = dateFromInputs(d, et);
      if (end < start) end = new Date(end.getTime() + 86400000); // rit over middernacht
      t.end.time = end.toISOString();
    }
  }
  if (form.hasEnd) {
    if (t.end.km < t.start.km) return showError(`De eindstand (${fmtKm(t.end.km)}) is lager dan de beginstand (${fmtKm(t.start.km)}).`);
    const dist = t.end.km - t.start.km;
    if (dist > 1500 && !window.confirm(`Deze rit is ${fmtKm(dist)} km lang. Klopt dat?`)) return;
  }
  if (mode === 'start') {
    const prev = previousTrip(t.start.time, t.id);
    if (prev && t.start.km < prev.end.km && !window.confirm(`De beginstand (${fmtKm(t.start.km)}) is lager dan de vorige eindstand (${fmtKm(prev.end.km)}). Toch starten?`)) return;
  }
  for (const p of [t.start, t.end]) if (p) p.addrPending = !p.address && p.lat != null;
  if (mode === 'stop') t.status = 'done';
  const nowIso = new Date().toISOString();
  t.updatedAt = nowIso;
  t.createdAt = t.createdAt || nowIso;
  try {
    await saveTrip(t);
  } catch (e) {
    return showError(`Opslaan is mislukt: ${e.message}`);
  }
  const messages = {
    start: 'Rit gestart. Goede reis!',
    stop: `Rit opgeslagen: ${fmtKm(tripDistance(t))} km`,
    edit: 'Rit bijgewerkt',
    'edit-active': 'Rit bijgewerkt',
    add: 'Rit toegevoegd',
  };
  closeForm();
  toast(messages[mode]);
  if (t.start.addrPending || (t.end && t.end.addrPending)) resolvePendingAddresses();
}

async function onDelete() {
  if (!form || !window.confirm('Deze rit definitief verwijderen?')) return;
  await removeTrip(form.trip.id);
  closeForm();
  toast('Rit verwijderd');
}

async function onCancelActive() {
  const a = activeTrip();
  if (!a || !window.confirm('Lopende rit annuleren? Deze rit wordt niet bewaard.')) return;
  if (startJob && startJob.id === a.id) cancelStartLocation();
  await removeTrip(a.id);
  renderHome();
  toast('Rit geannuleerd');
}

/** Vult adressen aan die nog niet opgezocht konden worden (net gestart, of zonder internet). */
let resolving = false;
let resolveAgain = false;
async function resolvePendingAddresses() {
  if (!navigator.onLine) return;
  if (resolving) {
    resolveAgain = true; // er is iets bijgekomen: na de lopende ronde nog een keer
    return;
  }
  resolving = true;
  let changedAny = false;
  try {
    do {
      resolveAgain = false;
      const jobs = [];
      for (const t of state.trips) {
        for (const k of ['start', 'end']) {
          const p = t[k];
          if (p && p.addrPending && !p.address && p.lat != null) jobs.push({ id: t.id, k, lat: p.lat, lon: p.lon });
        }
      }
      for (const [i, job] of jobs.entries()) {
        if (i > 0) await sleep(1100); // netjes blijven tegenover de gratis adresdiensten
        let res = null;
        try {
          res = await reverseGeocode(job.lat, job.lon);
        } catch (_) {
          /* later opnieuw proberen */
        }
        // Werk de actuele versie van de rit bij: die kan intussen zijn gewijzigd (bijv. beëindigd).
        const cur = state.trips.find((t) => t.id === job.id);
        const p = cur && cur[job.k];
        if (!res || !p || !p.addrPending || p.address || p.lat !== job.lat || p.lon !== job.lon) continue;
        const t = structuredClone(cur);
        t[job.k].address = res.address;
        t[job.k].addrPending = false;
        t.updatedAt = new Date().toISOString();
        await saveTrip(t);
        if (job.k === 'start') syncFormStart(t);
        changedAny = true;
      }
    } while (resolveAgain && navigator.onLine);
  } finally {
    resolving = false;
    if (changedAny && !form) renderHome();
  }
}

// ---------------------------------------------------------------- Excel

function downloadFile(file) {
  const url = URL.createObjectURL(file);
  const a = document.createElement('a');
  a.href = url;
  a.download = file.name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function onExport() {
  const done = doneTrips();
  if (!done.length) {
    toast('Er zijn nog geen ritten om te exporteren.');
    return;
  }
  let bytes;
  try {
    bytes = buildWorkbook({ trips: done, settings: state.settings, places: state.places, now: new Date() });
  } catch (e) {
    console.error(e);
    toast(`Excel maken is mislukt: ${e.message}`);
    return;
  }
  const name = exportFileName(state.settings);
  const file = new File([bytes], name, { type: XLSX_MIME });
  const markExported = () => {
    state.lastExport = { at: new Date().toISOString(), count: done.length };
    db.setKV('lastExport', state.lastExport).catch(() => {});
    renderExportInfo();
  };
  let canShare = false;
  try {
    canShare = !!(navigator.canShare && navigator.share && navigator.canShare({ files: [file] }));
  } catch (_) {
    canShare = false;
  }
  if (canShare) {
    // Synchroon vanuit de tik: iOS toont direct het deelmenu (Bewaar in Bestanden → OneDrive, Mail, Excel …).
    navigator
      .share({ files: [file], title: name })
      .then(() => {
        markExported();
        toast('Excel-bestand opgeslagen of gedeeld');
      })
      .catch((e) => {
        if (e && e.name === 'AbortError') return;
        downloadFile(file);
        markExported();
      });
    return;
  }
  downloadFile(file);
  markExported();
  toast('Excel-bestand gedownload');
}

function sameMinute(a, b) {
  return Math.abs(new Date(a) - new Date(b)) < 60000;
}

/** Past een geïmporteerde rit toe op de bestaande; null als er (op Excel-precisie) niets verschilt. */
function mergeImported(local, imp) {
  const differs =
    local.type !== imp.type ||
    (local.purpose || '') !== imp.purpose ||
    (local.route || '') !== imp.route ||
    local.start.km !== imp.start.km ||
    local.end.km !== imp.end.km ||
    (local.start.address || '') !== imp.start.address ||
    (local.end.address || '') !== imp.end.address ||
    !sameMinute(local.start.time, imp.start.time) ||
    !sameMinute(local.end.time, imp.end.time);
  if (!differs) return null;
  const merged = structuredClone(local);
  Object.assign(merged, { type: imp.type, purpose: imp.purpose, route: imp.route, updatedAt: new Date().toISOString() });
  for (const k of ['start', 'end']) {
    if (!sameMinute(local[k].time, imp[k].time)) merged[k].time = imp[k].time;
    if ((local[k].address || '') !== imp[k].address) {
      merged[k].address = imp[k].address;
      merged[k].place = null;
      merged[k].addrPending = false;
    }
    merged[k].km = imp[k].km;
  }
  return merged;
}

async function onImport(event) {
  const input = event.target;
  const file = input.files && input.files[0];
  input.value = '';
  if (!file) return;
  let result;
  try {
    result = await parseWorkbook(await file.arrayBuffer());
  } catch (e) {
    window.alert(`Dit bestand kon niet worden gelezen.\n\n${e.message}`);
    return;
  }
  const { trips, settings, places, warnings } = result;
  const byId = new Map(state.trips.map((t) => [t.id, t]));
  const signature = (t) => `${isoDate(t.start.time)}|${t.start.km}|${t.end ? t.end.km : ''}`;
  const known = new Set(state.trips.filter((t) => t.status === 'done').map(signature));
  const toSave = [];
  let added = 0;
  let changed = 0;
  let same = 0;
  for (const t of trips) {
    const existing = byId.get(t.id);
    if (existing) {
      if (existing.status === 'active') continue;
      const merged = mergeImported(existing, t);
      if (merged) {
        toSave.push(merged);
        changed++;
      } else same++;
    } else if (known.has(signature(t))) same++;
    else {
      toSave.push(t);
      added++;
    }
  }
  const newPlaces = places.filter((p) => !state.places.some((q) => q.name.toLowerCase() === p.name.toLowerCase()));
  const adoptSettings = !state.settings.plate && !!settings.plate;
  if (!toSave.length && !newPlaces.length && !adoptSettings) {
    window.alert(`Niets bij te werken: alle ${trips.length} ritten uit dit bestand staan al in de app.`);
    return;
  }
  const lines = [`In het bestand staan ${trips.length} ritten:`, `• ${added} nieuw`, `• ${changed} gewijzigd`, `• ${same} al aanwezig`];
  if (newPlaces.length) lines.push(`• ${newPlaces.length} vaste locatie(s)`);
  if (adoptSettings) lines.push(`• voertuig ${settings.plate}`);
  if (warnings.length) lines.push('', ...warnings.slice(0, 5));
  if (!window.confirm(`${lines.join('\n')}\n\nBijwerken in deze app?`)) return;

  await db.putTrips(toSave);
  for (const t of toSave) {
    const i = state.trips.findIndex((x) => x.id === t.id);
    if (i >= 0) state.trips[i] = t;
    else state.trips.push(t);
  }
  if (newPlaces.length) {
    state.places.push(...newPlaces);
    await db.setKV('places', state.places);
  }
  if (adoptSettings) {
    Object.assign(state.settings, settings);
    await db.setKV('settings', state.settings);
    fillSettings();
  }
  renderPlacesList();
  renderHome();
  toast(`${added + changed} ${added + changed === 1 ? 'rit' : 'ritten'} bijgewerkt vanuit Excel`);
}

// ---------------------------------------------------------------- instellingen

function fillSettings() {
  $('#s-plate').value = state.settings.plate || '';
  $('#s-model').value = state.settings.model || '';
  $('#s-driver').value = state.settings.driver || '';
  $('#s-type').value = state.settings.defaultType || 'zakelijk';
}

function saveSettingsFromForm() {
  state.settings.plate = $('#s-plate').value.trim().toUpperCase();
  state.settings.model = $('#s-model').value.trim();
  state.settings.driver = $('#s-driver').value.trim();
  state.settings.defaultType = $('#s-type').value;
  db.setKV('settings', state.settings).catch(() => {});
}

function renderPlacesList() {
  const ul = $('#places-list');
  if (!state.places.length) {
    ul.innerHTML = '<li class="muted">Nog geen vaste locaties.</li>';
    return;
  }
  ul.innerHTML = state.places
    .map(
      (p) => `<li><div><b>${escapeHtml(p.name)}</b><br><span class="muted">${escapeHtml(p.address)}</span></div>
        <button type="button" class="text-btn danger" data-del-place="${escapeHtml(p.id)}">Verwijder</button></li>`
    )
    .join('');
}

async function onWipe() {
  if (!state.trips.length) {
    toast('Er zijn geen ritten om te wissen.');
    return;
  }
  if (!window.confirm(`Alle ${state.trips.length} ritten van deze telefoon wissen? Maak eerst een Excel-export als je ze wilt bewaren.`)) return;
  if (!window.confirm('Weet je het zeker? Dit kan niet ongedaan worden gemaakt.')) return;
  cancelStartLocation();
  state.trips = [];
  state.lastExport = null;
  await db.clearTrips();
  await db.setKV('lastExport', null);
  renderHome();
  toast('Alle ritten zijn gewist');
}

// ---------------------------------------------------------------- opstarten

function bindEvents() {
  $('#btn-start').addEventListener('click', onStartClick);
  $('#btn-stop').addEventListener('click', openStop);
  $('#btn-add').addEventListener('click', openAdd);
  $('#btn-edit-active').addEventListener('click', () => {
    const a = activeTrip();
    if (a) openEdit(a.id);
  });
  $('#btn-cancel-active').addEventListener('click', onCancelActive);
  $('#btn-export').addEventListener('click', onExport);
  $('#btn-more').addEventListener('click', () => {
    state.listLimit += 30;
    renderList();
  });
  $('#trip-list').addEventListener('click', (e) => {
    const b = e.target.closest('.trip');
    if (b) openEdit(b.dataset.id);
  });
  $('#btn-reload').addEventListener('click', () => window.location.reload());
  $('#install-dismiss').addEventListener('click', () => {
    try {
      localStorage.setItem('installHintDismissed', '1');
    } catch (_) {
      /* negeren */
    }
    renderInstallHint();
  });

  // instellingen
  $('#btn-settings').addEventListener('click', () => {
    fillSettings();
    renderPlacesList();
    show('settings');
  });
  $('#settings-back').addEventListener('click', () => {
    saveSettingsFromForm();
    renderHome();
    show('home');
  });
  $('#settings-form').addEventListener('input', saveSettingsFromForm);
  $('#settings-form').addEventListener('change', saveSettingsFromForm);
  $('#settings-form').addEventListener('submit', (e) => e.preventDefault());
  $('#places-list').addEventListener('click', async (e) => {
    const b = e.target.closest('[data-del-place]');
    if (!b) return;
    const place = state.places.find((p) => p.id === b.dataset.delPlace);
    if (!place || !window.confirm(`Vaste locatie “${place.name}” verwijderen?`)) return;
    state.places = state.places.filter((p) => p.id !== place.id);
    await db.setKV('places', state.places);
    renderPlacesList();
  });
  $('#s-import').addEventListener('change', onImport);
  $('#s-wipe').addEventListener('click', onWipe);

  // ritformulier
  $('#trip-cancel').addEventListener('click', closeForm);
  $('#trip-form').addEventListener('submit', onSubmit);
  $('#f-delete').addEventListener('click', onDelete);
  $('#f-type').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-type]');
    if (b) setType(b.dataset.type);
  });
  for (const which of ['start', 'end']) {
    const addr = $(`#f-${which}-addr`);
    addr.addEventListener('input', () => {
      addr.dataset.userEdited = '1';
      if (form && form.trip[which]) form.trip[which].place = null;
    });
    const km = $(`#f-${which}-km`);
    km.addEventListener('input', updateKmHints);
    km.addEventListener('blur', () => {
      if (km.dataset.dictation) {
        delete km.dataset.dictation;
        km.setAttribute('inputmode', 'numeric');
      }
      const v = parseKm(km.value);
      if (km.value.trim() && v != null && String(v) !== km.value) km.value = String(v);
      updateKmHints();
    });
  }
  $('#trip-form').addEventListener('click', (e) => {
    const loc = e.target.closest('[data-locate]');
    if (loc) {
      delete $(`#f-${loc.dataset.locate}-addr`).dataset.userEdited;
      captureLocation(loc.dataset.locate);
    }
    const mic = e.target.closest('[data-mic]');
    if (mic) onMic(mic.dataset.mic, mic);
  });
  for (const sel of $$('select[data-places]')) sel.addEventListener('change', () => onPlaceSelect(sel));
  for (const id of ['#f-date', '#f-start-time']) $(id).addEventListener('change', updateKmHints);
}

function registerServiceWorker() {
  if (!('serviceWorker' in navigator)) return;
  const local = ['localhost', '127.0.0.1'].includes(window.location.hostname);
  if (local && !/[?&]sw=1/.test(window.location.search)) return; // tijdens ontwikkelen geen cache
  const hadController = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js').catch((e) => console.warn('Service worker niet geregistreerd', e));
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (hadController) $('#update-banner').hidden = false;
  });
}

async function init() {
  try {
    const [trips, settings, places, lastExport] = await Promise.all([
      db.getAllTrips(),
      db.getKV('settings'),
      db.getKV('places'),
      db.getKV('lastExport'),
    ]);
    state.trips = trips;
    Object.assign(state.settings, settings || {});
    state.places = Array.isArray(places) ? places : [];
    state.lastExport = lastExport || null;
  } catch (e) {
    console.error(e);
    $('#app').innerHTML = `<div class="fatal"><h1>Opslag niet beschikbaar</h1>
      <p>Deze browser staat het bewaren van gegevens niet toe (privémodus?). Open de app in Safari, niet in een privévenster.</p>
      <p class="muted">${escapeHtml(e.message)}</p></div>`;
    return;
  }
  bindEvents();
  $('#app-version').textContent = APP_VERSION;
  renderHome();
  show('home');
  registerServiceWorker();
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  setInterval(renderActiveDuration, 30000);
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) {
      finishStartLocationNow();
      return;
    }
    if (!form) renderHome();
    resolvePendingAddresses();
  });
  window.addEventListener('online', resolvePendingAddresses);
  resolvePendingAddresses();
}

init();
