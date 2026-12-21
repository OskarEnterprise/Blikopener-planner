// Two storage backends with the same interface:
//  - ExcelOnlineBackend: the real Excel on OneDrive/SharePoint via Microsoft Graph
//  - LocalBackend: browser storage, with import/export of the .xlsx (demo or no-IT fallback)
const loadExcelJS = async () => (await import('exceljs')).default;
import { graph, shareIdFromUrl } from './graph.js';
import {
  FIELDS, SHEET_LEADS, SHEET_PLANNING, FIRST_ROW, LAST_ROW, PLAN_COLUMNS,
  colToIndex, indexToCol, serialToIso, isoToSerial,
} from './columns.js';
import { demoLeads } from './demo.js';

const FILE_SCOPES = ['Files.ReadWrite.All'];
const PLAN_KEYS = PLAN_COLUMNS.map(([k]) => k);
const LAST_PLAN_COL = indexToCol(PLAN_KEYS.length - 1);

export function emptyPlan(label) {
  return Object.fromEntries(PLAN_KEYS.map((k) => [k, k === 'lead' ? label : k === 'status' ? 'Nieuw' : '']));
}

function rowToFields(rowValues) {
  // rowValues is A..AQ
  const fields = {};
  for (const f of FIELDS) {
    const v = rowValues[colToIndex(f.col)];
    fields[f.key] = f.type === 'date' ? serialToIso(v) : (v === null || v === undefined ? '' : String(v).trim());
  }
  return fields;
}

function isEmptyLead(fields) {
  return !fields.organisatie && !fields.vraag && !fields.email && !fields.voornaam;
}

function textCell(v) {
  // keep leading zeros / + of phone and VAT numbers
  const s = String(v ?? '');
  return /^[+0]\d[\d .]*$/.test(s.trim()) ? "'" + s : s;
}

function fieldsToRow(fields) {
  // returns values + numberFormat for B..AQ
  const values = []; const formats = [];
  for (let i = colToIndex('B'); i <= colToIndex('AQ'); i++) {
    const f = FIELDS.find((x) => colToIndex(x.col) === i);
    const v = f ? fields[f.key] ?? '' : null;
    if (f?.type === 'date') { values.push(v ? isoToSerial(v) : ''); formats.push(v ? 'dd/mm/yyyy' : null); }
    else if (f?.type === 'text') { values.push(textCell(v)); formats.push(null); }
    else { values.push(v); formats.push(null); }
  }
  return { values, formats };
}

/* ---------------------------------------------------------------- Excel online */
export class ExcelOnlineBackend {
  constructor(settings) { this.settings = settings; this.wb = null; this.planRows = new Map(); }
  get name() { return 'Excel (OneDrive/SharePoint)'; }

  async resolve() {
    if (this.wb) return this.wb;
    if (!this.settings.excelUrl) throw new Error('Stel eerst de link naar het Excel-bestand in (Instellingen).');
    const item = await graph(`/shares/${shareIdFromUrl(this.settings.excelUrl)}/driveItem?$select=id,name,parentReference,webUrl`, { scopes: FILE_SCOPES });
    this.fileName = item.name; this.webUrl = item.webUrl;
    this.wb = `/drives/${item.parentReference.driveId}/items/${item.id}/workbook`;
    return this.wb;
  }
  ws(name) { return `${this.wb}/worksheets('${encodeURIComponent(name)}')`; }

  async ensurePlanningSheet() {
    const list = await graph(`${this.wb}/worksheets?$select=name`, { scopes: FILE_SCOPES });
    if (!list.value.some((w) => w.name === SHEET_PLANNING)) {
      await graph(`${this.wb}/worksheets/add`, { method: 'POST', body: { name: SHEET_PLANNING }, scopes: FILE_SCOPES });
      await graph(`${this.ws(SHEET_PLANNING)}/range(address='A1:${LAST_PLAN_COL}1')`, {
        method: 'PATCH', scopes: FILE_SCOPES, body: { values: [PLAN_COLUMNS.map(([, label]) => label)] },
      });
      await graph(`${this.ws(SHEET_PLANNING)}/range(address='A1:${LAST_PLAN_COL}1')/format/font`, {
        method: 'PATCH', scopes: FILE_SCOPES, body: { bold: true },
      });
    }
  }

  async load() {
    await this.resolve();
    await this.ensurePlanningSheet();
    const leadsRange = await graph(`${this.ws(SHEET_LEADS)}/range(address='A${FIRST_ROW}:AQ${LAST_ROW}')?$select=values`, { scopes: FILE_SCOPES });
    const planRange = await graph(`${this.ws(SHEET_PLANNING)}/range(address='A2:${LAST_PLAN_COL}300')?$select=values`, { scopes: FILE_SCOPES });
    const plans = new Map(); this.planRows.clear();
    planRange.values.forEach((r, i) => {
      if (!r[0]) return;
      const p = Object.fromEntries(PLAN_KEYS.map((k, j) => [k, k === 'datum' ? serialToIso(r[j]) : String(r[j] ?? '')]));
      plans.set(String(r[0]).trim(), p); this.planRows.set(String(r[0]).trim(), i + 2);
    });
    this.nextPlanRow = 2 + planRange.values.findIndex((r) => !r[0]);
    if (this.nextPlanRow < 2) this.nextPlanRow = 2 + planRange.values.length;
    return leadsRange.values.map((r, i) => {
      const row = FIRST_ROW + i;
      const label = String(r[0] || `Lead ${i + 1}`).trim();
      const fields = rowToFields(r);
      return { row, label, fields, plan: plans.get(label) || emptyPlan(label), empty: isEmptyLead(fields) };
    });
  }

  async saveLead(lead) {
    await this.resolve();
    const { values, formats } = fieldsToRow(lead.fields);
    await graph(`${this.ws(SHEET_LEADS)}/range(address='B${lead.row}:AQ${lead.row}')`, {
      method: 'PATCH', scopes: FILE_SCOPES, body: { values: [values], numberFormat: [formats] },
    });
    await this.savePlan(lead);
  }

  async savePlan(lead) {
    await this.resolve();
    const p = { ...lead.plan, lead: lead.label, bijgewerkt: new Date().toLocaleString('nl-BE') };
    let r = this.planRows.get(lead.label);
    if (!r) { r = this.nextPlanRow++; this.planRows.set(lead.label, r); }
    const values = PLAN_KEYS.map((k) => (k === 'datum' && p[k] ? isoToSerial(p[k]) : textCell(p[k] ?? '')));
    const formats = PLAN_KEYS.map((k) => (k === 'datum' && p[k] ? 'dd/mm/yyyy' : null));
    await graph(`${this.ws(SHEET_PLANNING)}/range(address='A${r}:${LAST_PLAN_COL}${r}')`, {
      method: 'PATCH', scopes: FILE_SCOPES, body: { values: [values], numberFormat: [formats] },
    });
  }
}

/* ---------------------------------------------------------------- Local (browser) */
const LOCAL_KEY = 'blikopener.local.v1';
const TEMPLATE_KEY = 'blikopener.template.v1';

function blankLeads() {
  return Array.from({ length: LAST_ROW - FIRST_ROW + 1 }, (_, i) => {
    const label = `Lead ${i + 1}`;
    return { row: FIRST_ROW + i, label, fields: Object.fromEntries(FIELDS.map((f) => [f.key, ''])), plan: emptyPlan(label), empty: true };
  });
}

export class LocalBackend {
  constructor({ demo = false } = {}) { this.demo = demo; }
  get name() { return this.demo ? 'Demo (voorbeelddata in deze browser)' : 'Lokaal (deze browser)'; }

  async load() {
    const raw = localStorage.getItem(LOCAL_KEY);
    if (raw) return JSON.parse(raw);
    const leads = blankLeads();
    if (this.demo) demoLeads().forEach((d, i) => Object.assign(leads[i], d, { empty: false }));
    this.persist(leads);
    return leads;
  }
  persist(leads) { localStorage.setItem(LOCAL_KEY, JSON.stringify(leads)); }
  async saveLead(lead, all) { lead.empty = isEmptyLead(lead.fields); this.persist(all); }
  async savePlan(lead, all) { lead.plan.bijgewerkt = new Date().toLocaleString('nl-BE'); this.persist(all); }
  reset() { localStorage.removeItem(LOCAL_KEY); localStorage.removeItem(TEMPLATE_KEY); }

  // Import the real Excel file: keeps a copy as template for export.
  async importXlsx(file) {
    const buf = await file.arrayBuffer();
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const ws = wb.getWorksheet(SHEET_LEADS);
    if (!ws) throw new Error(`Tabblad "${SHEET_LEADS}" niet gevonden in dit bestand.`);
    const leads = blankLeads();
    for (const lead of leads) {
      const r = ws.getRow(lead.row);
      const vals = [];
      for (let c = 1; c <= colToIndex('AQ') + 1; c++) {
        let v = r.getCell(c).value;
        if (v && typeof v === 'object' && !(v instanceof Date)) v = v.result ?? v.text ?? v.richText?.map((t) => t.text).join('') ?? '';
        vals.push(v);
      }
      lead.label = String(vals[0] || lead.label).trim();
      lead.fields = rowToFields(vals);
      lead.empty = isEmptyLead(lead.fields);
      lead.plan = emptyPlan(lead.label);
    }
    const pws = wb.getWorksheet(SHEET_PLANNING);
    if (pws) pws.eachRow((row, n) => {
      if (n === 1) return;
      const p = Object.fromEntries(PLAN_KEYS.map((k, j) => {
        let v = row.getCell(j + 1).value;
        if (v && typeof v === 'object' && !(v instanceof Date)) v = v.result ?? v.text ?? '';
        return [k, k === 'datum' ? serialToIso(v) : String(v ?? '')];
      }));
      const lead = leads.find((l) => l.label === p.lead);
      if (lead) lead.plan = p;
    });
    localStorage.setItem(TEMPLATE_KEY, arrayBufferToBase64(buf));
    this.persist(leads);
    return leads;
  }

  async exportXlsx(leads) {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const tpl = localStorage.getItem(TEMPLATE_KEY);
    let ws;
    if (tpl) { await wb.xlsx.load(base64ToArrayBuffer(tpl)); ws = wb.getWorksheet(SHEET_LEADS); }
    if (!ws) {
      ws = wb.addWorksheet(SHEET_LEADS);
      FIELDS.forEach((f) => { ws.getCell(`${f.col}9`).value = f.label; });
    }
    for (const lead of leads) {
      const r = ws.getRow(lead.row);
      if (!r.getCell(1).value) r.getCell(1).value = lead.label;
      for (const f of FIELDS) {
        const v = lead.fields[f.key];
        const cell = r.getCell(colToIndex(f.col) + 1);
        if (f.type === 'date' && v && /^\d{4}-\d{2}-\d{2}$/.test(v)) { cell.value = new Date(v + 'T00:00:00Z'); cell.numFmt = 'dd/mm/yyyy'; }
        else if (/^\d+$/.test(v) && f.key === 'postcode') cell.value = Number(v);
        else cell.value = v || null;
      }
    }
    let pws = wb.getWorksheet(SHEET_PLANNING);
    if (pws) wb.removeWorksheet(pws.id);
    pws = wb.addWorksheet(SHEET_PLANNING);
    pws.addRow(PLAN_COLUMNS.map(([, l]) => l)).font = { bold: true };
    leads.filter((l) => !l.empty).forEach((l) => {
      const row = pws.addRow(PLAN_KEYS.map((k) => (k === 'lead' ? l.label : k === 'datum' && l.plan.datum ? new Date(l.plan.datum + 'T00:00:00Z') : l.plan[k] || '')));
      row.getCell(PLAN_KEYS.indexOf('datum') + 1).numFmt = 'dd/mm/yyyy';
    });
    const out = await wb.xlsx.writeBuffer();
    const blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `BLIKOPENER_export_${new Date().toISOString().slice(0, 10)}.xlsx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }
}

function arrayBufferToBase64(buf) {
  let s = ''; const bytes = new Uint8Array(buf);
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
}
function base64ToArrayBuffer(b64) {
  const s = atob(b64); const bytes = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) bytes[i] = s.charCodeAt(i);
  return bytes.buffer;
}
