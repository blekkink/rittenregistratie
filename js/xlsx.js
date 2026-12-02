// Minimale XLSX-schrijver en -lezer (Office Open XML SpreadsheetML), zonder externe bibliotheken.
//
// Schrijven: buildXlsx({ sheets: [{ name, rows, cols, freezeRows, autoFilter, printArea,
//   printTitleRows, landscape, fitToWidth, header, footer }] }) -> Uint8Array
// Een cel is een waarde of { v, s, f }: v = waarde (getal/tekst), s = stijl-object, f = formule.
//
// Lezen: readXlsx(arrayBuffer) -> [{ name, rows: [[waarde, ...], ...] }]

import { zipStore, unzip } from './zip.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export function xmlEscape(value) {
  return String(value)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function colName(index) {
  let n = index + 1;
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function colIndex(ref) {
  const letters = /^[A-Z]+/i.exec(ref);
  if (!letters) return -1;
  let n = 0;
  for (const ch of letters[0].toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

/** Lokale datum/tijd -> Excel-serienummer (zonder tijdzoneverschuiving). */
export function toSerial(value) {
  const d = new Date(value);
  return (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) - EXCEL_EPOCH) / 86400000;
}

/** Excel-serienummer -> { y, m, d, h, min } (afgerond op minuten). */
export function fromSerial(serial) {
  const totalMinutes = Math.round(serial * 1440);
  const days = Math.floor(totalMinutes / 1440);
  const minutes = totalMinutes - days * 1440;
  const d = new Date(EXCEL_EPOCH + days * 86400000);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), h: Math.floor(minutes / 60), min: minutes % 60 };
}

// ---------------------------------------------------------------- stijlen

const BUILTIN_FORMATS = { General: 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, 'h:mm': 20 };

class StyleBook {
  constructor() {
    this.fonts = ['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'];
    this.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    this.borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
    this.numFmts = [];
    this.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    this.cache = new Map();
  }

  static add(list, xml) {
    let i = list.indexOf(xml);
    if (i < 0) {
      list.push(xml);
      i = list.length - 1;
    }
    return i;
  }

  numFmtId(code) {
    if (!code) return 0;
    if (code in BUILTIN_FORMATS) return BUILTIN_FORMATS[code];
    let f = this.numFmts.find((x) => x.code === code);
    if (!f) {
      f = { id: 164 + this.numFmts.length, code };
      this.numFmts.push(f);
    }
    return f.id;
  }

  /** stijl: { bold, italic, size, color, fill, numFmt, border: 'thin'|'top', align, valign, wrap } */
  id(style) {
    if (!style) return 0;
    const key = JSON.stringify(style);
    if (this.cache.has(key)) return this.cache.get(key);

    const font =
      '<font>' +
      (style.bold ? '<b/>' : '') +
      (style.italic ? '<i/>' : '') +
      `<sz val="${style.size || 11}"/>` +
      (style.color ? `<color rgb="FF${style.color}"/>` : '') +
      '<name val="Calibri"/><family val="2"/></font>';
    const fontId = StyleBook.add(this.fonts, font);

    const fillId = style.fill
      ? StyleBook.add(this.fills, `<fill><patternFill patternType="solid"><fgColor rgb="FF${style.fill}"/><bgColor indexed="64"/></patternFill></fill>`)
      : 0;

    let borderId = 0;
    if (style.border) {
      const all = style.border === 'thin';
      const kind = all ? 'thin' : 'medium';
      const color = all ? 'D5DBD9' : '0F766E';
      const side = (name, on) => (on ? `<${name} style="${kind}"><color rgb="FF${color}"/></${name}>` : `<${name}/>`);
      borderId = StyleBook.add(this.borders, `<border>${side('left', all)}${side('right', all)}${side('top', true)}${side('bottom', all)}<diagonal/></border>`);
    }

    const numFmtId = this.numFmtId(style.numFmt);
    const align =
      style.align || style.valign || style.wrap
        ? `<alignment${style.align ? ` horizontal="${style.align}"` : ''}${style.valign ? ` vertical="${style.valign}"` : ''}${style.wrap ? ' wrapText="1"' : ''}/>`
        : '';
    const xf =
      `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"` +
      (numFmtId ? ' applyNumberFormat="1"' : '') +
      (fontId ? ' applyFont="1"' : '') +
      (fillId ? ' applyFill="1"' : '') +
      (borderId ? ' applyBorder="1"' : '') +
      (align ? ` applyAlignment="1">${align}</xf>` : '/>');
    const id = StyleBook.add(this.xfs, xf);
    this.cache.set(key, id);
    return id;
  }

  xml() {
    const numFmts = this.numFmts.length
      ? `<numFmts count="${this.numFmts.length}">${this.numFmts.map((f) => `<numFmt numFmtId="${f.id}" formatCode="${xmlEscape(f.code)}"/>`).join('')}</numFmts>`
      : '';
    return (
      XML_DECL +
      `<styleSheet xmlns="${NS_MAIN}">${numFmts}` +
      `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>` +
      `<fills count="${this.fills.length}">${this.fills.join('')}</fills>` +
      `<borders count="${this.borders.length}">${this.borders.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
      '</styleSheet>'
    );
  }
}

// ---------------------------------------------------------------- schrijven

function cellXml(ref, cell, styles) {
  const c = cell !== null && typeof cell === 'object' ? cell : { v: cell };
  const s = styles.id(c.s);
  const sa = s ? ` s="${s}"` : '';
  if (c.f != null) {
    const isText = typeof c.v === 'string';
    const cached = c.v == null ? '' : `<v>${xmlEscape(isText ? c.v : Number.isFinite(c.v) ? c.v : 0)}</v>`;
    return `<c r="${ref}"${sa}${isText ? ' t="str"' : ''}><f>${xmlEscape(c.f)}</f>${cached}</c>`;
  }
  if (typeof c.v === 'number') {
    if (Number.isFinite(c.v)) return `<c r="${ref}"${sa}><v>${c.v}</v></c>`;
    return s ? `<c r="${ref}"${sa}/>` : '';
  }
  if (typeof c.v === 'boolean') return `<c r="${ref}"${sa} t="b"><v>${c.v ? 1 : 0}</v></c>`;
  if (c.v != null && c.v !== '') {
    const text = String(c.v).slice(0, 32767);
    const keep = /^\s|\s$|\n/.test(text) ? ' xml:space="preserve"' : '';
    return `<c r="${ref}"${sa} t="inlineStr"><is><t${keep}>${xmlEscape(text)}</t></is></c>`;
  }
  return s ? `<c r="${ref}"${sa}/>` : '';
}

function sheetXml(sheet, styles, index) {
  let maxCol = 0;
  let maxRow = 0;
  const rowsXml = [];
  (sheet.rows || []).forEach((row, ri) => {
    if (!row) return;
    const r = ri + 1;
    let xml = '';
    row.forEach((cell, ci) => {
      if (cell == null) return;
      const c = cellXml(colName(ci) + r, cell, styles);
      if (!c) return;
      xml += c;
      maxCol = Math.max(maxCol, ci + 1);
    });
    if (!xml) return;
    maxRow = r;
    rowsXml.push(`<row r="${r}">${xml}</row>`);
  });

  const dim = maxRow ? `A1:${colName(Math.max(0, maxCol - 1))}${maxRow}` : 'A1';
  const sheetPr = sheet.fitToWidth ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : '';
  let pane = '';
  if (sheet.freezeRows) {
    const top = `A${sheet.freezeRows + 1}`;
    pane = `<pane ySplit="${sheet.freezeRows}" topLeftCell="${top}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="${top}" sqref="${top}"/>`;
  }
  const views = `<sheetViews><sheetView workbookViewId="0"${index === 0 ? ' tabSelected="1"' : ''}>${pane}</sheetView></sheetViews>`;
  const cols = (sheet.cols || [])
    .map((c, i) => (c ? `<col min="${i + 1}" max="${i + 1}" width="${c.width || 10}"${c.hidden ? ' hidden="1"' : ''} customWidth="1"/>` : ''))
    .join('');
  const autoFilter = sheet.autoFilter ? `<autoFilter ref="${sheet.autoFilter}"/>` : '';
  const margins = '<pageMargins left="0.4" right="0.4" top="0.7" bottom="0.7" header="0.3" footer="0.3"/>';
  const setup = `<pageSetup paperSize="9" orientation="${sheet.landscape ? 'landscape' : 'portrait'}"${sheet.fitToWidth ? ' fitToWidth="1" fitToHeight="0"' : ''}/>`;
  const headerFooter =
    sheet.header || sheet.footer
      ? `<headerFooter>${sheet.header ? `<oddHeader>${xmlEscape(sheet.header)}</oddHeader>` : ''}${sheet.footer ? `<oddFooter>${xmlEscape(sheet.footer)}</oddFooter>` : ''}</headerFooter>`
      : '';
  return (
    XML_DECL +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">${sheetPr}<dimension ref="${dim}"/>${views}<sheetFormatPr defaultRowHeight="15"/>` +
    (cols ? `<cols>${cols}</cols>` : '') +
    `<sheetData>${rowsXml.join('')}</sheetData>` +
    autoFilter +
    margins +
    setup +
    headerFooter +
    '</worksheet>'
  );
}

const quoteSheet = (name) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
const absRange = (ref) =>
  ref
    .split(':')
    .map((p) => p.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2'))
    .join(':');

export function buildXlsx({ sheets, title = '', creator = '', created = new Date() }) {
  const styles = new StyleBook();
  const enc = new TextEncoder();
  const files = [];
  const add = (name, text) => files.push({ name, data: enc.encode(text) });

  // Eerst de werkbladen opbouwen: daarbij worden alle stijlen geregistreerd.
  const sheetXmls = sheets.map((s, i) => sheetXml(s, styles, i));

  add(
    '[Content_Types].xml',
    XML_DECL +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheets
        .map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
        .join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '</Types>'
  );
  add(
    '_rels/.rels',
    XML_DECL +
      `<Relationships xmlns="${NS_PKG_REL}">` +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '</Relationships>'
  );
  const iso = new Date(created).toISOString().replace(/\.\d{3}Z$/, 'Z');
  add(
    'docProps/core.xml',
    XML_DECL +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      `<dc:title>${xmlEscape(title)}</dc:title><dc:creator>${xmlEscape(creator)}</dc:creator>` +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${iso}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${iso}</dcterms:modified>` +
      '</cp:coreProperties>'
  );

  const names = [];
  sheets.forEach((s, i) => {
    const q = quoteSheet(s.name);
    if (s.autoFilter) names.push(`<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${xmlEscape(`${q}!${absRange(s.autoFilter)}`)}</definedName>`);
    if (s.printArea) names.push(`<definedName name="_xlnm.Print_Area" localSheetId="${i}">${xmlEscape(`${q}!${absRange(s.printArea)}`)}</definedName>`);
    if (s.printTitleRows) names.push(`<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${xmlEscape(`${q}!$${s.printTitleRows[0]}:$${s.printTitleRows[1]}`)}</definedName>`);
  });
  add(
    'xl/workbook.xml',
    XML_DECL +
      `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
      '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="16000" activeTab="0"/></bookViews>' +
      `<sheets>${sheets.map((s, i) => `<sheet name="${xmlEscape(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>` +
      (names.length ? `<definedNames>${names.join('')}</definedNames>` : '') +
      '<calcPr calcId="191029" fullCalcOnLoad="1"/>' +
      '</workbook>'
  );
  add(
    'xl/_rels/workbook.xml.rels',
    XML_DECL +
      `<Relationships xmlns="${NS_PKG_REL}">` +
      sheets
        .map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`)
        .join('') +
      `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      '</Relationships>'
  );
  sheetXmls.forEach((xml, i) => add(`xl/worksheets/sheet${i + 1}.xml`, xml));
  add('xl/styles.xml', styles.xml());
  return zipStore(files, created);
}

// ---------------------------------------------------------------- lezen

const byTag = (node, name) => Array.from(node.getElementsByTagNameNS('*', name));
const childrenNamed = (node, name) => Array.from(node.childNodes).filter((n) => n.nodeType === 1 && n.localName === name);

function parseXml(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('Het Excel-bestand bevat ongeldige gegevens.');
  return doc;
}

export async function readXlsx(buffer) {
  const zip = unzip(buffer);
  const wbText = await zip.text('xl/workbook.xml');
  if (!wbText) throw new Error('Dit is geen Excel-werkmap (.xlsx).');
  const wb = parseXml(wbText);

  const rels = {};
  const relText = await zip.text('xl/_rels/workbook.xml.rels');
  if (relText) for (const r of byTag(parseXml(relText), 'Relationship')) rels[r.getAttribute('Id')] = r.getAttribute('Target');

  const shared = [];
  const sstText = await zip.text('xl/sharedStrings.xml');
  if (sstText) {
    for (const si of byTag(parseXml(sstText), 'si')) {
      shared.push(
        byTag(si, 't')
          .filter((t) => t.parentNode.localName !== 'rPh')
          .map((t) => t.textContent)
          .join('')
      );
    }
  }

  const sheets = [];
  for (const s of byTag(wb, 'sheet')) {
    const idAttr = s.getAttributeNS(NS_REL, 'id') || (Array.from(s.attributes).find((a) => a.localName === 'id') || {}).value;
    const target = rels[idAttr];
    if (!target) continue;
    const path = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`;
    const text = await zip.text(path);
    if (!text) continue;
    const doc = parseXml(text);
    const rows = [];
    let rowIndex = -1;
    for (const row of byTag(doc, 'row')) {
      const rAttr = row.getAttribute('r');
      rowIndex = rAttr ? parseInt(rAttr, 10) - 1 : rowIndex + 1;
      const values = [];
      let ci = -1;
      for (const c of childrenNamed(row, 'c')) {
        const ref = c.getAttribute('r');
        ci = ref ? colIndex(ref) : ci + 1;
        const type = c.getAttribute('t');
        const v = childrenNamed(c, 'v')[0];
        let value = null;
        if (type === 's') value = v ? shared[parseInt(v.textContent, 10)] ?? null : null;
        else if (type === 'inlineStr') value = byTag(c, 't').map((t) => t.textContent).join('');
        else if (type === 'str') value = v ? v.textContent : null;
        else if (type === 'b') value = v ? v.textContent === '1' : null;
        else if (type === 'e') value = null;
        else if (v && v.textContent !== '') {
          const n = Number(v.textContent);
          value = Number.isFinite(n) ? n : v.textContent;
        }
        values[ci] = value;
      }
      rows[rowIndex] = values;
    }
    sheets.push({ name: s.getAttribute('name'), rows });
  }
  return sheets;
}
