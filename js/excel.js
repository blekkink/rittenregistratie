// Excel-bestand van de rittenregistratie: opbouwen (export) en teruglezen (herstellen).
//
// Tabbladen:
//   Ritten          één regel per rit (datum, tijden, adressen, km-standen, afstand, soort, ...)
//   Overzicht       voertuiggegevens + totalen per jaar en per maand (formules op tabblad Ritten)
//   Vaste locaties  opgeslagen adressen zoals Thuis of Kantoor

import { buildXlsx, readXlsx, toSerial, fromSerial } from './xlsx.js';
import { TYPE_LABELS, typeFromLabel, annotate, sortTrips, groupTotals, tripDistance } from './model.js';
import { parseKm } from './km.js';
import { uid, fmtDate, fmtDateTime } from './util.js';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export function exportFileName(settings = {}) {
  const plate = String(settings.plate || '')
    .replace(/[^0-9A-Za-z-]+/g, '')
    .toUpperCase();
  return `Rittenregistratie${plate ? ` ${plate}` : ''}.xlsx`;
}

const HEADERS = [
  'Datum', 'Vertrektijd', 'Aankomsttijd', 'Vertrekadres', 'Aankomstadres', 'Beginstand km', 'Eindstand km',
  'Afstand km', 'Soort rit', 'Doel / omschrijving', 'Afwijkende route', 'Controle', 'Vertrek GPS', 'Aankomst GPS', 'Rit-ID',
];
const WIDTHS = [11.5, 11, 12.5, 40, 40, 13.5, 13, 11, 11, 32, 26, 36, 21, 21, 18];

const TEAL = '0F766E';
const S = {
  head: { bold: true, color: 'FFFFFF', fill: TEAL, border: 'thin', align: 'center', valign: 'center', wrap: true },
  date: { numFmt: 'dd-mm-yyyy', border: 'thin', align: 'left' },
  time: { numFmt: 'hh:mm', border: 'thin', align: 'center' },
  text: { border: 'thin' },
  km: { numFmt: '#,##0', border: 'thin' },
  dist: { numFmt: '#,##0', border: 'thin', bold: true },
  warn: { border: 'thin', color: 'B45309' },
  gps: { border: 'thin', color: '6B7280', size: 9 },
  total: { bold: true, border: 'top' },
  totalKm: { bold: true, numFmt: '#,##0', border: 'top' },
  title: { bold: true, size: 16, color: TEAL },
  subtitle: { bold: true, size: 12, color: TEAL },
  label: { bold: true },
  left: { align: 'left' },
  dateTime: { numFmt: 'dd-mm-yyyy hh:mm', align: 'left' },
  month: { numFmt: 'mmmm yyyy', border: 'thin', align: 'left' },
  year: { numFmt: '0', border: 'thin', align: 'left' },
  count: { numFmt: '0', border: 'thin' },
  sum: { numFmt: '#,##0', border: 'thin' },
  sumBold: { numFmt: '#,##0', border: 'thin', bold: true },
  note: { italic: true, color: '6B7280' },
  coord: { numFmt: '0.00000', border: 'thin' },
};

const timeOfDay = (d) => (d.getHours() * 60 + d.getMinutes()) / 1440;
const gpsText = (p) => (p && Number.isFinite(p.lat) && Number.isFinite(p.lon) ? `${p.lat.toFixed(5)}, ${p.lon.toFixed(5)}` : '');
const hf = (s) => String(s || '').replace(/&/g, '&&');

function totalsRow(label, rangeFormula, tot, rowNumber, withLimit) {
  const row = [
    label,
    { f: `COUNTIFS(${rangeFormula})`, v: tot.count, s: S.count },
    { f: `SUMIFS(Ritten!$H:$H,Ritten!$I:$I,"Zakelijk",${rangeFormula})`, v: tot.zakelijk, s: S.sum },
    { f: `SUMIFS(Ritten!$H:$H,Ritten!$I:$I,"Woon-werk",${rangeFormula})`, v: tot.woonwerk, s: S.sum },
    { f: `SUMIFS(Ritten!$H:$H,Ritten!$I:$I,"Privé",${rangeFormula})`, v: tot.prive, s: S.sum },
    { f: `SUM(C${rowNumber}:E${rowNumber})`, v: tot.total, s: S.sumBold },
  ];
  if (withLimit) {
    row.push({
      f: `IF(E${rowNumber}<=500,"binnen de grens","boven de grens")`,
      v: tot.prive <= 500 ? 'binnen de grens' : 'boven de grens',
      s: S.text,
    });
  }
  return row;
}

/** Bouwt het volledige Excel-bestand (Uint8Array) met alle afgeronde ritten. */
export function buildWorkbook({ trips, settings = {}, places = [], now = new Date() }) {
  const list = annotate(sortTrips(trips.filter((t) => t.status === 'done' && t.end)));
  const plate = settings.plate || '';
  const model = settings.model || '';
  const driver = settings.driver || '';

  // ---- Ritten
  const rows = [HEADERS.map((h) => ({ v: h, s: S.head }))];
  list.forEach((t, i) => {
    const r = i + 2;
    const start = new Date(t.start.time);
    const end = new Date(t.end.time);
    rows.push([
      { v: Math.floor(toSerial(start)), s: S.date },
      { v: timeOfDay(start), s: S.time },
      { v: timeOfDay(end), s: S.time },
      { v: t.start.address || '', s: S.text },
      { v: t.end.address || '', s: S.text },
      { v: t.start.km, s: S.km },
      { v: t.end.km, s: S.km },
      { f: `G${r}-F${r}`, v: tripDistance(t), s: S.dist },
      { v: TYPE_LABELS[t.type] || TYPE_LABELS.zakelijk, s: S.text },
      { v: t.purpose || '', s: S.text },
      { v: t.route || '', s: S.text },
      { v: t.issues.join('; '), s: S.warn },
      { v: gpsText(t.start), s: S.gps },
      { v: gpsText(t.end), s: S.gps },
      { v: t.id, s: S.gps },
    ]);
  });
  const lastRow = list.length + 1;
  if (list.length) {
    const total = Array.from({ length: 12 }, () => ({ v: '', s: S.total }));
    total[0] = { v: 'Totaal (zichtbare ritten)', s: S.total };
    total[7] = { f: `SUBTOTAL(109,H2:H${lastRow})`, v: list.reduce((sum, t) => sum + (tripDistance(t) || 0), 0), s: S.totalKm };
    rows.push(total);
  }
  const ritten = {
    name: 'Ritten',
    rows,
    cols: WIDTHS.map((width, i) => ({ width, hidden: i === HEADERS.length - 1 })),
    freezeRows: 1,
    autoFilter: `A1:O${lastRow}`,
    printArea: `A1:L${list.length ? lastRow + 1 : 1}`,
    printTitleRows: [1, 1],
    landscape: true,
    fitToWidth: true,
    header: `&L&BRittenregistratie&B&C${hf([plate, model].filter(Boolean).join(' - '))}&R${hf(driver)}`.slice(0, 250),
    footer: `&LGemaakt op ${fmtDateTime(now)}&RPagina &P van &N`,
  };

  // ---- Overzicht
  const { years, months } = groupTotals(list);
  const ov = [];
  ov[0] = [{ v: 'Rittenregistratie', s: S.title }];
  ov[2] = [{ v: 'Kenteken', s: S.label }, plate];
  ov[3] = [{ v: 'Merk en type', s: S.label }, model];
  ov[4] = [{ v: 'Bestuurder', s: S.label }, driver];
  ov[5] = [{ v: 'Periode', s: S.label }, list.length ? `${fmtDate(list[0].start.time)} t/m ${fmtDate(list[list.length - 1].start.time)}` : ''];
  ov[6] = [{ v: 'Aantal ritten', s: S.label }, { v: list.length, s: S.left }];
  ov[7] = [{ v: 'Gemaakt op', s: S.label }, { v: toSerial(now), s: S.dateTime }];
  let r = 9;
  ov[r++] = [{ v: 'Per jaar', s: S.subtitle }];
  const head = ['Jaar', 'Ritten', 'Zakelijk km', 'Woon-werk km', 'Privé km', 'Totaal km', 'Privé t.o.v. 500 km'];
  ov[r++] = head.map((h) => ({ v: h, s: S.head }));
  for (const [y, tot] of years) {
    const Y = Number(y);
    const range = `Ritten!$A:$A,">="&DATE(${Y},1,1),Ritten!$A:$A,"<"&DATE(${Y + 1},1,1)`;
    ov[r] = totalsRow({ v: Y, s: S.year }, range, tot, r + 1, true);
    r++;
  }
  r++;
  ov[r++] = [{ v: 'Per maand', s: S.subtitle }];
  ov[r++] = head.slice(0, 6).map((h, i) => ({ v: i === 0 ? 'Maand' : h, s: S.head }));
  for (const [key, tot] of months) {
    const [Y, M] = key.split('-').map(Number);
    const range = `Ritten!$A:$A,">="&DATE(${Y},${M},1),Ritten!$A:$A,"<"&DATE(${Y},${M + 1},1)`;
    ov[r] = totalsRow({ v: toSerial(new Date(Y, M - 1, 1)), s: S.month }, range, tot, r + 1, false);
    r++;
  }
  r++;
  ov[r] = [{ v: 'De totalen rekenen met het tabblad Ritten. Wijzig ritten bij voorkeur in de app en exporteer opnieuw.', s: S.note }];
  const overzicht = {
    name: 'Overzicht',
    rows: ov,
    cols: [{ width: 18 }, { width: 17 }, { width: 13 }, { width: 14 }, { width: 11 }, { width: 11 }, { width: 20 }],
  };

  // ---- Vaste locaties
  const pl = [['Naam', 'Adres', 'Breedtegraad', 'Lengtegraad'].map((h) => ({ v: h, s: S.head }))];
  for (const p of places) {
    pl.push([
      { v: p.name, s: S.text },
      { v: p.address, s: S.text },
      { v: Number.isFinite(p.lat) ? p.lat : '', s: S.coord },
      { v: Number.isFinite(p.lon) ? p.lon : '', s: S.coord },
    ]);
  }
  const locaties = {
    name: 'Vaste locaties',
    rows: pl,
    cols: [{ width: 22 }, { width: 46 }, { width: 14 }, { width: 14 }],
    freezeRows: 1,
  };

  return buildXlsx({ sheets: [ritten, overzicht, locaties], title: 'Rittenregistratie', creator: 'Rittenregistratie-app', created: now });
}

// ---------------------------------------------------------------- teruglezen

const norm = (s) =>
  String(s ?? '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9]/g, '');
const str = (v) => (v == null ? '' : String(v).trim());

function parseDateCell(v) {
  if (typeof v === 'number' && v > 0) return fromSerial(Math.floor(v));
  const s = str(v);
  let m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
  if (m) return { y: +m[3], m: +m[2], d: +m[1] };
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return { y: +m[1], m: +m[2], d: +m[3] };
  return null;
}

function parseTimeCell(v) {
  if (typeof v === 'number' && v >= 0) {
    const t = fromSerial(v - Math.floor(v));
    return { h: t.h % 24, min: t.min };
  }
  const m = str(v).match(/^(\d{1,2})[:.](\d{2})/);
  return m ? { h: +m[1], min: +m[2] } : null;
}

function parseCoord(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(str(v).replace(',', '.'));
  return Number.isFinite(n) ? n : null;
}

function parseGps(v) {
  const m = str(v).match(/(-?\d+(?:\.\d+)?)\s*[,;]\s*(-?\d+(?:\.\d+)?)/);
  return m ? { lat: parseFloat(m[1]), lon: parseFloat(m[2]) } : { lat: null, lon: null };
}

/** Leest een eerder geëxporteerd (en eventueel in Excel bewerkt) bestand terug. */
export async function parseWorkbook(buffer) {
  const sheets = await readXlsx(buffer);
  const ritten = sheets.find((s) => norm(s.name) === 'ritten') || sheets[0];
  if (!ritten) throw new Error('Er staat geen werkblad in dit bestand.');

  let headerRow = -1;
  for (let i = 0; i < Math.min(10, ritten.rows.length); i++) {
    if ((ritten.rows[i] || []).some((v) => norm(v) === 'datum')) {
      headerRow = i;
      break;
    }
  }
  if (headerRow < 0) throw new Error('Kolom “Datum” niet gevonden op het tabblad Ritten.');
  const col = {};
  (ritten.rows[headerRow] || []).forEach((v, i) => {
    const k = norm(v);
    if (k && !(k in col)) col[k] = i;
  });
  const get = (row, ...keys) => {
    for (const k of keys) if (k in col) return row[col[k]];
    return null;
  };

  const nowIso = new Date().toISOString();
  const trips = [];
  const warnings = [];
  for (let i = headerRow + 1; i < ritten.rows.length; i++) {
    const row = ritten.rows[i];
    if (!row) continue;
    const date = parseDateCell(get(row, 'datum'));
    if (!date) continue; // lege regel of totaalregel
    const startKm = parseKm(get(row, 'beginstandkm', 'beginstand'));
    const endKm = parseKm(get(row, 'eindstandkm', 'eindstand'));
    if (startKm == null || endKm == null) {
      warnings.push(`Regel ${i + 1}: kilometerstand ontbreekt, overgeslagen.`);
      continue;
    }
    const st = parseTimeCell(get(row, 'vertrektijd', 'vertrek')) || { h: 0, min: 0 };
    const et = parseTimeCell(get(row, 'aankomsttijd', 'aankomst')) || st;
    const start = new Date(date.y, date.m - 1, date.d, st.h, st.min);
    let end = new Date(date.y, date.m - 1, date.d, et.h, et.min);
    if (end < start) end = new Date(end.getTime() + 86400000);
    const id = str(get(row, 'ritid', 'id'));
    trips.push({
      id: id || uid(),
      status: 'done',
      type: typeFromLabel(get(row, 'soortrit', 'soort')),
      purpose: str(get(row, 'doelomschrijving', 'doel', 'omschrijving')),
      route: str(get(row, 'afwijkenderoute', 'route')),
      source: 'import',
      createdAt: nowIso,
      updatedAt: nowIso,
      start: { time: start.toISOString(), address: str(get(row, 'vertrekadres')), km: startKm, ...parseGps(get(row, 'vertrekgps')), acc: null, place: null, addrPending: false },
      end: { time: end.toISOString(), address: str(get(row, 'aankomstadres')), km: endKm, ...parseGps(get(row, 'aankomstgps')), acc: null, place: null, addrPending: false },
    });
  }

  const settings = {};
  const ov = sheets.find((s) => norm(s.name) === 'overzicht');
  if (ov) {
    for (const row of ov.rows) {
      if (!row) continue;
      const k = norm(row[0]);
      if (k === 'kenteken') settings.plate = str(row[1]);
      else if (k === 'merkentype') settings.model = str(row[1]);
      else if (k === 'bestuurder') settings.driver = str(row[1]);
    }
  }

  const places = [];
  const pl = sheets.find((s) => norm(s.name) === 'vastelocaties');
  if (pl) {
    for (let i = 1; i < pl.rows.length; i++) {
      const row = pl.rows[i];
      if (!row || !str(row[0]) || !str(row[1])) continue;
      places.push({ id: uid(), name: str(row[0]), address: str(row[1]), lat: parseCoord(row[2]), lon: parseCoord(row[3]) });
    }
  }
  return { trips, settings, places, warnings };
}
