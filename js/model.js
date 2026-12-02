// Rit-model: soorten ritten, sorteren, controles en totalen.
//
// Een rit ziet er zo uit:
// {
//   id, status: 'active' | 'done', type: 'zakelijk' | 'woonwerk' | 'prive',
//   purpose, route, source: 'live' | 'manual' | 'import', createdAt, updatedAt,
//   start: { time (ISO), address, km, lat, lon, acc, place, addrPending },
//   end:   { ...zelfde velden } | null (zolang de rit loopt)
// }

import { fmtKm } from './util.js';

export const TYPES = ['zakelijk', 'woonwerk', 'prive'];
export const TYPE_LABELS = { zakelijk: 'Zakelijk', woonwerk: 'Woon-werk', prive: 'Privé' };

export function typeFromLabel(label) {
  const n = String(label ?? '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z]/g, '');
  if (n.startsWith('priv')) return 'prive';
  if (n.startsWith('woon')) return 'woonwerk';
  return 'zakelijk';
}

export function byStartTime(a, b) {
  return a.start.time < b.start.time ? -1 : a.start.time > b.start.time ? 1 : 0;
}

export const sortTrips = (trips) => [...trips].sort(byStartTime);

export function tripDistance(t) {
  return t && t.end && Number.isFinite(t.end.km) && Number.isFinite(t.start.km) ? t.end.km - t.start.km : null;
}

/**
 * Voegt per rit een lijst `issues` toe: sluit de beginstand aan op de vorige eindstand,
 * is de eindstand niet lager dan de beginstand, zijn de adressen ingevuld?
 * Verwacht ritten gesorteerd op vertrektijd.
 */
export function annotate(sorted) {
  let prev = null;
  return sorted.map((t) => {
    const issues = [];
    const dist = tripDistance(t);
    if (dist != null && dist < 0) issues.push('eindstand lager dan beginstand');
    if (prev && prev.end && Number.isFinite(prev.end.km) && Number.isFinite(t.start.km)) {
      const gap = t.start.km - prev.end.km;
      if (gap > 0) issues.push(`${fmtKm(gap)} km niet geregistreerd sinds vorige rit`);
      else if (gap < 0) issues.push(`beginstand ${fmtKm(-gap)} km lager dan vorige eindstand`);
    }
    for (const [p, label] of [[t.start, 'vertrekadres'], [t.end, 'aankomstadres']]) {
      if (p && !p.address) issues.push(p.addrPending ? `${label} wordt nog opgezocht` : `${label} ontbreekt`);
    }
    prev = t;
    return { ...t, issues };
  });
}

export const emptyTotals = () => ({ zakelijk: 0, woonwerk: 0, prive: 0, total: 0, count: 0 });

export function addToTotals(totals, t) {
  const km = Math.max(0, tripDistance(t) ?? 0);
  const type = TYPE_LABELS[t.type] ? t.type : 'zakelijk';
  totals[type] += km;
  totals.total += km;
  totals.count += 1;
  return totals;
}

/** Totalen per jaar ('2026') en per maand ('2026-11'), in volgorde van de ritten. */
export function groupTotals(trips) {
  const years = new Map();
  const months = new Map();
  for (const t of trips) {
    if (!t.end) continue;
    const d = new Date(t.start.time);
    const y = String(d.getFullYear());
    const m = `${y}-${String(d.getMonth() + 1).padStart(2, '0')}`;
    if (!years.has(y)) years.set(y, emptyTotals());
    if (!months.has(m)) months.set(m, emptyTotals());
    addToTotals(years.get(y), t);
    addToTotals(months.get(m), t);
  }
  return { years, months };
}

/** Korte weergave van een adres voor de lijst: 'Straat 1, Plaats' of '★ Thuis'. */
export function shortAddress(point) {
  if (!point) return '';
  if (point.place) return `★ ${point.place}`;
  const a = String(point.address || '').trim();
  if (!a) return point.addrPending ? 'adres volgt…' : 'onbekend adres';
  const parts = a.split(',').map((s) => s.trim()).filter(Boolean);
  if (parts.length < 2) return a;
  const m = parts[1].match(/^\d{4}\s?[A-Z]{2}\s+(.+)$/i);
  return `${parts[0]}, ${m ? m[1] : parts[1]}`;
}
