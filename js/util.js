// Kleine hulpfuncties voor opmaak, datums en de DOM.

export const $ = (sel, root = document) => root.querySelector(sel);
export const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

export function uid() {
  return 'r' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
}

const kmFormat = new Intl.NumberFormat('nl-NL', { maximumFractionDigits: 0 });

export function fmtKm(n) {
  return n == null || !Number.isFinite(n) ? '–' : kmFormat.format(n);
}

export const pad2 = (n) => String(n).padStart(2, '0');

export function fmtTime(value) {
  const d = new Date(value);
  return `${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
}

export function fmtDate(value) {
  const d = new Date(value);
  return `${d.getDate()}-${d.getMonth() + 1}-${d.getFullYear()}`;
}

export function fmtDateTime(value) {
  return `${fmtDate(value)} ${fmtTime(value)}`;
}

export function startOfDay(value) {
  const d = new Date(value);
  d.setHours(0, 0, 0, 0);
  return d;
}

const dayFormat = new Intl.DateTimeFormat('nl-NL', { weekday: 'long', day: 'numeric', month: 'long' });
const dayFormatYear = new Intl.DateTimeFormat('nl-NL', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });

/** 'Vandaag', 'Gisteren' of bijv. 'Maandag 30 november'. */
export function dayLabel(value, now = new Date()) {
  const d = startOfDay(value);
  const today = startOfDay(now);
  const diff = Math.round((today - d) / 86400000);
  if (diff === 0) return 'Vandaag';
  if (diff === 1) return 'Gisteren';
  const s = (d.getFullYear() === today.getFullYear() ? dayFormat : dayFormatYear).format(d);
  return s.charAt(0).toUpperCase() + s.slice(1);
}

/** Waarde voor <input type="date"> (lokale tijd). */
export function isoDate(value) {
  const d = new Date(value);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

/** Waarde voor <input type="time"> (lokale tijd). */
export const hhmm = fmtTime;

export function dateFromInputs(dateStr, timeStr) {
  const [y, m, d] = String(dateStr).split('-').map(Number);
  const [hh, mm] = String(timeStr || '00:00').split(':').map(Number);
  return new Date(y, m - 1, d, hh || 0, mm || 0, 0, 0);
}

export function fmtDuration(minutes) {
  const m = Math.max(0, Math.round(minutes));
  if (m < 60) return `${m} min`;
  return `${Math.floor(m / 60)} u ${pad2(m % 60)} min`;
}

export function relativeTime(value, now = new Date()) {
  const min = Math.round((now - new Date(value)) / 60000);
  if (min < 1) return 'zojuist';
  if (min < 60) return `${min} min geleden`;
  const h = Math.round(min / 60);
  if (h < 24) return `${h} uur geleden`;
  const days = Math.round(h / 24);
  if (days === 1) return 'gisteren';
  if (days < 30) return `${days} dagen geleden`;
  return `op ${fmtDate(value)}`;
}

export function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

export const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

export const capitalize = (s) => (s ? s.charAt(0).toUpperCase() + s.slice(1) : s);
