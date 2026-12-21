// Writes leads into a copy of the original Blikopener workbook WITHOUT rebuilding it:
// only cell values in "Leads registreren" change, so fonts, colours, borders, column widths,
// dropdown lists, print settings and metadata stay exactly as in the original.
// The "Planning (app)" tab is (re)written using the original's own header/cell styles.
import JSZip from 'jszip';
import {
  FIELDS, SHEET_LEADS, SHEET_PLANNING, FIRST_ROW, HEADER_ROW, PLAN_COLUMNS, MISSING_COLOR,
  colToIndex, indexToCol, isoToSerial,
} from './columns.js';

const MISSING_ARGB = 'FF' + MISSING_COLOR.replace('#', '').toUpperCase();

/**
 * Style helper: makes "orange" copies of existing cell styles (same font, border, number format,
 * only the fill changes) and recognises them again, so a re-imported export does not stay orange.
 */
async function missingStyles(zip) {
  const path = 'xl/styles.xml';
  const doc = parse(await zip.file(path).async('string'));
  const fills = doc.getElementsByTagNameNS(NS, 'fills')[0];
  const xfsEl = doc.getElementsByTagNameNS(NS, 'cellXfs')[0];
  const xfs = () => [...xfsEl.getElementsByTagNameNS(NS, 'xf')];
  const fillList = [...fills.getElementsByTagNameNS(NS, 'fill')];
  // existing orange fill (from an earlier export) or a new one
  let fillId = fillList.findIndex((f) => f.getElementsByTagNameNS(NS, 'fgColor')[0]?.getAttribute('rgb')?.toUpperCase() === MISSING_ARGB);
  if (fillId < 0) {
    const f = doc.createElementNS(NS, 'fill');
    const pf = doc.createElementNS(NS, 'patternFill'); pf.setAttribute('patternType', 'solid');
    const fg = doc.createElementNS(NS, 'fgColor'); fg.setAttribute('rgb', MISSING_ARGB);
    const bg = doc.createElementNS(NS, 'bgColor'); bg.setAttribute('indexed', '64');
    pf.appendChild(fg); pf.appendChild(bg); f.appendChild(pf); fills.appendChild(f);
    fillId = fillList.length;
    fills.setAttribute('count', String(fillId + 1));
  }
  const cache = new Map();
  let changed = false;
  return {
    isMissing: (s) => xfs()[+s || 0]?.getAttribute('fillId') === String(fillId),
    orange(s) {
      const key = String(+s || 0);
      if (cache.has(key)) return cache.get(key);
      const base = xfs()[+key] || xfs()[0];
      const xf = base.cloneNode(true);
      xf.setAttribute('fillId', String(fillId)); xf.setAttribute('applyFill', '1');
      xfsEl.appendChild(xf);
      const idx = String(xfs().length - 1);
      xfsEl.setAttribute('count', String(xfs().length));
      cache.set(key, idx); changed = true;
      return idx;
    },
    save() { if (changed || fills.getAttribute('count')) put(zip, path, serialize(doc)); },
  };
}

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WS_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const WS_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';

const parse = (s) => new DOMParser().parseFromString(s, 'application/xml');
const serialize = (d) => new XMLSerializer().serializeToString(d);
const escXml = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const colOf = (ref) => ref.replace(/\d+/g, '');
// write a part without adding separate folder entries to the zip (Excel does not expect them)
const put = (zip, path, data) => zip.file(path, data, { createFolders: false });

async function sheetPaths(zip) {
  const wb = parse(await zip.file('xl/workbook.xml').async('string'));
  const rels = parse(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
  const target = {};
  for (const r of rels.getElementsByTagNameNS(NS_PKG_REL, 'Relationship')) target[r.getAttribute('Id')] = r.getAttribute('Target');
  const out = {};
  for (const s of wb.getElementsByTagNameNS(NS, 'sheet')) {
    const t = target[s.getAttributeNS(NS_R, 'id')];
    out[s.getAttribute('name')] = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
  }
  return { wb, rels, paths: out };
}

function rowsByNumber(sheetData) {
  const m = new Map();
  for (const r of sheetData.getElementsByTagNameNS(NS, 'row')) m.set(+r.getAttribute('r'), r);
  return m;
}

function getRow(doc, sheetData, rows, n) {
  if (rows.has(n)) return rows.get(n);
  const row = doc.createElementNS(NS, 'row');
  row.setAttribute('r', String(n));
  const next = [...rows.keys()].filter((k) => k > n).sort((a, b) => a - b)[0];
  sheetData.insertBefore(row, next ? rows.get(next) : null);
  rows.set(n, row);
  return row;
}

function getCell(doc, row, col, fallbackStyle) {
  const ref = col + row.getAttribute('r');
  const idx = colToIndex(col);
  let before = null;
  for (const c of row.getElementsByTagNameNS(NS, 'c')) {
    const ci = colToIndex(colOf(c.getAttribute('r')));
    if (ci === idx) return c;
    if (ci > idx) { before = c; break; }
  }
  const c = doc.createElementNS(NS, 'c');
  c.setAttribute('r', ref);
  if (fallbackStyle) c.setAttribute('s', fallbackStyle);
  row.insertBefore(c, before);
  return c;
}

function setCell(doc, c, value, kind) {
  while (c.firstChild) c.removeChild(c.firstChild);
  c.removeAttribute('t');
  if (value === '' || value === null || value === undefined) return;
  if (kind === 'number') {
    const v = doc.createElementNS(NS, 'v'); v.textContent = String(value); c.appendChild(v);
  } else {
    c.setAttribute('t', 'inlineStr');
    const is = doc.createElementNS(NS, 'is');
    const t = doc.createElementNS(NS, 't');
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    t.textContent = String(value);
    is.appendChild(t); c.appendChild(is);
  }
}

function cellText(c) {
  if (!c) return '';
  return [...c.getElementsByTagNameNS(NS, 't')].map((t) => t.textContent).join('') || c.getElementsByTagNameNS(NS, 'v')[0]?.textContent || '';
}

function valueFor(field, v) {
  if (v === '' || v === null || v === undefined) return ['', 'text'];
  if (field.type === 'date') return /^\d{4}-\d{2}-\d{2}$/.test(v) ? [isoToSerial(v), 'number'] : [v, 'text'];
  if (field.key === 'postcode' && /^\d{4,5}$/.test(v)) return [Number(v), 'number'];
  return [v, 'text'];
}

/**
 * @param templateBuffer the original workbook (or the blank template)
 * @param leads          one entry per row 11..102 ({row, label, fields, plan, empty})
 * @param opts.markMissing colour empty cells of filled-in leads orange (default true)
 * @param opts.relabel   overwrite the "Lead n" labels in column A (used for a per-year export)
 */
export async function patchWorkbook(templateBuffer, leads, { markMissing = true, relabel = false } = {}) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const { wb, rels, paths } = await sheetPaths(zip);
  const leadsPath = paths[SHEET_LEADS];
  if (!leadsPath) throw new Error(`Tabblad "${SHEET_LEADS}" niet gevonden in het sjabloon.`);

  /* ---- Leads registreren: only values change ---- */
  const doc = parse(await zip.file(leadsPath).async('string'));
  const sheetData = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
  const rows = rowsByNumber(sheetData);
  // default style per column: taken from the empty row just above the data (row 10)
  const styleRow = rows.get(FIRST_ROW - 1) || rows.get(FIRST_ROW);
  const defaultStyle = {};
  if (styleRow) for (const c of styleRow.getElementsByTagNameNS(NS, 'c')) defaultStyle[colOf(c.getAttribute('r'))] = c.getAttribute('s');
  const headerStyle = [...(rows.get(HEADER_ROW)?.getElementsByTagNameNS(NS, 'c') || [])].find((c) => c.getAttribute('r') === `B${HEADER_ROW}`)?.getAttribute('s');

  const st = await missingStyles(zip);
  for (const lead of leads) {
    if (lead.empty && !rows.has(lead.row)) continue;
    const row = getRow(doc, sheetData, rows, lead.row);
    const a = getCell(doc, row, 'A', defaultStyle.B);
    if (relabel || !cellText(a).trim()) setCell(doc, a, lead.label, 'text');
    for (const f of FIELDS) {
      const [v, kind] = valueFor(f, lead.fields[f.key]);
      const c = getCell(doc, row, f.col, defaultStyle[f.col]);
      setCell(doc, c, v, kind);
      // orange = still to fill in; back to the column's normal style once filled
      const cur = c.getAttribute('s');
      const wasMissing = st.isMissing(cur);
      const base = wasMissing ? defaultStyle[f.col] : (cur || defaultStyle[f.col]);
      if (markMissing && !lead.empty && v === '') c.setAttribute('s', st.orange(base));
      else if (wasMissing) { if (defaultStyle[f.col]) c.setAttribute('s', defaultStyle[f.col]); else c.removeAttribute('s'); }
    }
  }
  st.save();
  // Keep clickable e-mail links only where they still match the cell; drop stale ones.
  const linksEl = doc.getElementsByTagNameNS(NS, 'hyperlinks')[0];
  if (linksEl) {
    const relPath = leadsPath.replace(/([^/]+)$/, '_rels/$1.rels');
    const relDoc = zip.file(relPath) ? parse(await zip.file(relPath).async('string')) : null;
    const relTarget = {};
    if (relDoc) for (const r of relDoc.getElementsByTagNameNS(NS_PKG_REL, 'Relationship')) relTarget[r.getAttribute('Id')] = r.getAttribute('Target');
    const byRef = new Map(leads.map((l) => [l.row, l]));
    for (const h of [...linksEl.getElementsByTagNameNS(NS, 'hyperlink')]) {
      const ref = h.getAttribute('ref');
      const lead = byRef.get(+ref.replace(/\D+/g, ''));
      const field = FIELDS.find((f) => f.col === colOf(ref));
      if (!lead || !field) continue;
      const target = relTarget[h.getAttributeNS(NS_R, 'id')] || '';
      const value = String(lead.fields[field.key] || '');
      if (!value || !target.toLowerCase().includes(value.toLowerCase())) linksEl.removeChild(h);
    }
    if (!linksEl.getElementsByTagNameNS(NS, 'hyperlink').length) linksEl.parentNode.removeChild(linksEl);
  }
  put(zip, leadsPath, serialize(doc));

  /* ---- Planning (app): styled like the original ---- */
  const dataStyle = defaultStyle.B || '0';
  const dateStyle = defaultStyle.M || dataStyle;
  const keys = PLAN_COLUMNS.map(([k]) => k);
  const widths = { lead: 10, status: 16, soort: 15, gevraagdeData: 34, datum: 14, start: 10, eind: 10, locatie: 24, deelnemers: 30, samenvatting: 44, eventId: 18, mailId: 18, bijgewerkt: 18 };
  const cell = (ref, s, v, kind) => (v === '' || v === undefined || v === null
    ? `<c r="${ref}" s="${s}"/>`
    : kind === 'number' ? `<c r="${ref}" s="${s}"><v>${v}</v></c>`
      : `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${escXml(v)}</t></is></c>`);
  const planRows = [`<row r="1" ht="36" customHeight="1">${PLAN_COLUMNS.map(([, l], i) => cell(`${indexToCol(i)}1`, headerStyle || dataStyle, l, 'text')).join('')}</row>`];
  leads.filter((l) => !l.empty).forEach((l, n) => {
    const r = n + 2;
    planRows.push(`<row r="${r}">${keys.map((k, i) => {
      const ref = `${indexToCol(i)}${r}`;
      if (k === 'lead') return cell(ref, dataStyle, l.label, 'text');
      if (k === 'datum') return l.plan.datum ? cell(ref, dateStyle, isoToSerial(l.plan.datum), 'number') : cell(ref, dateStyle, '');
      return cell(ref, dataStyle, l.plan[k] || '', 'text');
    }).join('')}</row>`);
  });
  const planXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS}" xmlns:r="${NS_R}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="14.45"/><cols>${keys.map((k, i) => `<col min="${i + 1}" max="${i + 1}" width="${widths[k] || 16}" customWidth="1"/>`).join('')}</cols><sheetData>${planRows.join('')}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;

  if (paths[SHEET_PLANNING]) {
    put(zip, paths[SHEET_PLANNING], planXml);
  } else {
    let n = 1; while (zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
    const part = `xl/worksheets/sheet${n}.xml`;
    put(zip, part, planXml);
    // relationship
    const relEls = [...rels.getElementsByTagNameNS(NS_PKG_REL, 'Relationship')];
    let rid = 1; const ids = new Set(relEls.map((r) => r.getAttribute('Id')));
    while (ids.has(`rId${rid}`)) rid++;
    const rel = rels.createElementNS(NS_PKG_REL, 'Relationship');
    rel.setAttribute('Id', `rId${rid}`); rel.setAttribute('Type', WS_TYPE); rel.setAttribute('Target', `worksheets/sheet${n}.xml`);
    rels.documentElement.appendChild(rel);
    put(zip, 'xl/_rels/workbook.xml.rels', serialize(rels));
    // workbook sheet entry
    const sheetsEl = wb.getElementsByTagNameNS(NS, 'sheets')[0];
    const sheetIds = [...wb.getElementsByTagNameNS(NS, 'sheet')].map((s) => +s.getAttribute('sheetId'));
    const sh = wb.createElementNS(NS, 'sheet');
    sh.setAttribute('name', SHEET_PLANNING); sh.setAttribute('sheetId', String(Math.max(0, ...sheetIds) + 1));
    sh.setAttributeNS(NS_R, 'r:id', `rId${rid}`);
    sheetsEl.appendChild(sh);
    put(zip, 'xl/workbook.xml', serialize(wb));
    // content type
    const ct = parse(await zip.file('[Content_Types].xml').async('string'));
    const ov = ct.createElementNS(ct.documentElement.namespaceURI, 'Override');
    ov.setAttribute('PartName', `/${part}`); ov.setAttribute('ContentType', WS_CT);
    ct.documentElement.appendChild(ov);
    put(zip, '[Content_Types].xml', serialize(ct));
  }

  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
