import '@fontsource/poppins/400.css';
import '@fontsource/poppins/600.css';
import '@fontsource/poppins/800.css';
import './style.css';
import { loadSettings, saveSettings, isMicrosoftMode, DEFAULTS } from './settings.js';
import { initAuth, getAccount, login, logout, isPersonalAddress, getMailAccount, connectMailbox, disconnectMailbox } from './auth.js';
import { ExcelOnlineBackend, LocalBackend } from './backends.js';
import { SECTIONS, FIELDS, LISTS, STATUSES, FIELD_BY_KEY, FIRST_ROW, LAST_ROW, fmtDate, periodsFor, inPeriod } from './columns.js';
import { listMails } from './mail.js';
import { extract, improveWithClaude } from './ai.js';
import { suggestionsFor, IMPROVABLE } from './suggest.js';
import { smartCheck } from './classify.js';
import { makeStaff } from './people.js';
import { pushToCalendar, removeFromCalendar } from './calendar.js';
import { requireLogin, logout as hubLogout } from './gate.js';

const HUB_URL = import.meta.env.VITE_HUB_URL || '/';
import { emptyPlan, isEmptyLead } from './backends.js';

/* ------------------------------------------------------------------ state */
const state = {
  settings: loadSettings(),
  backend: null,
  demo: false,
  leads: [],
  mails: [],
  selectedMail: null,
  draft: null,          // AI result being reviewed
  view: location.hash.slice(1) || 'inbox',
  month: (() => { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), 1); })(),
  filter: { q: '', status: '' },
  excel: { mode: 'tabel', q: '', period: '', onlyMissing: false, lead: '' },
  busy: '',
};

const $ = (sel, el = document) => el.querySelector(sel);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const app = $('#app');

function toast(msg, kind = 'ok') {
  const t = document.createElement('div');
  t.className = `toast ${kind}`; t.textContent = msg;
  document.body.append(t);
  setTimeout(() => t.remove(), kind === 'err' ? 9000 : 4000);
}

async function busy(label, fn) {
  state.busy = label; render();
  try { return await fn(); }
  catch (e) { console.error(e); toast(e.message || String(e), 'err'); }
  finally { state.busy = ''; render(); }
}

/** Who works at The Enterprise / Howest: settings list, earlier contactpersons, the signed-in user and the team mailbox. */
function staffContext() {
  const s = state.settings;
  const names = []; const emails = [];
  for (const line of String(s.teamMembers || '').split(/\n|;/)) {
    const t = line.trim(); if (!t) continue;
    const em = t.match(/[\w.+'-]+@[\w-]+(?:\.[\w-]+)+/)?.[0];
    if (em) emails.push(em);
    const nm = t.replace(/<[^>]*>/, '').replace(/[\w.+'-]+@[\w-]+(?:\.[\w-]+)+/, '').replace(/[,()]/g, ' ').trim();
    if (nm) names.push(nm);
  }
  for (const l of state.leads) {
    for (const n of String(l.fields?.contactHogeschool || '').split(/,|;|\/|&|\sen\s/)) if (n.trim()) names.push(n.trim());
  }
  const acc = getAccount();
  if (acc?.username) emails.push(acc.username);
  if (acc?.name) names.push(acc.name);
  if (s.mailbox) emails.push(s.mailbox);
  const mailAcc = getMailAccount(); if (mailAcc?.username) emails.push(mailAcc.username);
  const domains = String(s.staffDomains || 'howest.be').split(/[,;\s]+/).filter(Boolean);
  return makeStaff({ names, emails, domains });
}

const activeLeads = () => state.leads.filter((l) => !l.empty);
const IGNORED_KEY = 'blikopener.ignoredMails';
const ignoredMails = () => new Set(JSON.parse(localStorage.getItem(IGNORED_KEY) || '[]'));
function setIgnored(id, on) {
  const set = ignoredMails(); on ? set.add(id) : set.delete(id);
  localStorage.setItem(IGNORED_KEY, JSON.stringify([...set]));
}
const processedMailIds = () => new Set([...state.leads.map((l) => l.plan.mailId).filter(Boolean), ...ignoredMails()]);

/* ------------------------------------------------------------------ boot */
async function boot() {
  // same login as the Enterprise HUB (one sign-in for all apps on this site)
  await requireLogin(app, {
    hubUrl: HUB_URL, logo: `${import.meta.env.BASE_URL}logo.svg`,
    title: 'Blikopener planner', subtitle: 'Meld je aan met de login van de Enterprise HUB.',
  });
  const s = state.settings;
  if (isMicrosoftMode(s)) {
    try { await initAuth(s); } catch (e) { toast('Aanmelden mislukt: ' + e.message, 'err'); }
    if (getAccount()) {
      state.backend = new ExcelOnlineBackend(s);
      if (s.excelUrl) await busy('Excel laden…', async () => { state.leads = await state.backend.load(); });
    }
  } else {
    state.demo = !localStorage.getItem('blikopener.local.imported');
    state.backend = new LocalBackend({ demo: state.demo });
    state.leads = await state.backend.load();
  }
  if (state.view === 'inbox') loadMails();
  render();
}

async function loadMails() {
  if (!state.backend || (isMicrosoftMode(state.settings) && !getAccount())) return;
  await busy('E-mails ophalen…', async () => { state.mails = await listMails(state.settings, !isMicrosoftMode(state.settings)); });
}

window.addEventListener('hashchange', () => {
  state.view = location.hash.slice(1) || 'inbox';
  if (state.view === 'inbox' && !state.mails.length) loadMails();
  render();
});

/* ------------------------------------------------------------------ helpers */
function parseRequested(str) {
  // "19/02/2027 09:00-12:00; 26/02/2027" -> [{iso, time}]
  return String(str || '').split(';').map((part) => {
    const m = part.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})(.*)/);
    if (!m) return null;
    return { iso: `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`, rest: m[4].trim() };
  }).filter(Boolean);
}
function requestedToString(list) {
  return (list || []).filter((d) => d.datum).map((d) => `${fmtDate(d.datum)}${d.start ? ' ' + d.start + (d.eind ? '-' + d.eind : '') : ''}${d.opmerking ? ' (' + d.opmerking + ')' : ''}`).join('; ');
}
const statusClass = (s) => 'st-' + String(s || 'Nieuw').toLowerCase().replace(/\s+/g, '-');

function nextEmptyLead() { return state.leads.find((l) => l.empty); }

/* ------------------------------------------------------------------ render */
function render() {
  const s = state.settings;
  const ms = isMicrosoftMode(s);
  const acc = getAccount();
  const modeLabel = ms ? (acc ? acc.username : 'Niet aangemeld') : state.demo ? 'Demo-modus' : 'Lokale modus';
  app.innerHTML = `
  <header class="top">
    <a class="brand" href="#inbox"><img src="${import.meta.env.BASE_URL}logo.svg" alt="The Enterprise"><span>Blikopener<br><b>planner</b></span></a>
    <nav>
      ${[['inbox', 'Inbox'], ['aanvragen', 'Aanvragen'], ['excel', 'Excel'], ['planning', 'Planning'], ['instellingen', 'Instellingen']]
        .map(([k, l]) => `<a href="#${k}" class="${state.view === k ? 'active' : ''}">${l}</a>`).join('')}
    </nav>
    <div class="who">
      <a class="hub-link" href="${HUB_URL}" title="Terug naar de Enterprise HUB">▦ HUB</a>
      <span class="badge ${ms ? '' : 'demo'}">${esc(modeLabel)}</span>
      <button class="ghost small" data-act="hub-logout" title="Afmelden bij de Enterprise HUB">Afmelden</button>
      ${ms ? (acc ? '<button class="ghost small" data-act="logout">Microsoft afmelden</button>' : '<button data-act="login">Aanmelden met Howest-account</button>') : ''}
    </div>
    <div class="wave" aria-hidden="true"></div>
  </header>
  ${state.busy ? `<div class="busy"><span class="spinner"></span>${esc(state.busy)}</div>` : ''}
  <main>${ms && !acc ? viewLogin() : ms && !s.excelUrl && state.view !== 'instellingen' ? viewNeedExcel() : views[state.view]?.() || ''}</main>
  <dialog id="leadDialog"></dialog>`;
  document.querySelectorAll('main .assist').forEach(refreshAssist);
  fitAll(); document.fonts?.ready.then(() => fitAll()); // re-measure once the web font is in
}

function viewLogin() {
  return `<section class="hero">
    <h1>Welkom</h1>
    <p>Meld je aan met je Howest Microsoft-account om e-mails, het Excel-bestand en de Teams-agenda te gebruiken.</p>
    <button data-act="login">Aanmelden met Howest-account</button>
  </section>`;
}
function viewNeedExcel() {
  return `<section class="hero">
    <h1>Nog één stap</h1>
    <p>Plak in <a href="#instellingen">Instellingen</a> de deellink naar het Blikopener-Excel op OneDrive/SharePoint/Teams.</p>
  </section>`;
}

/* ---------- Inbox */
function viewInbox() {
  const done = processedMailIds();
  const m = state.selectedMail;
  const open = state.mails.filter((x) => !done.has(x.id)).length;
  return `
  <div class="cols">
    <section class="panel list">
      <div class="panel-head">
        <h2>Inbox <small>${open} nieuw</small></h2>
        <div class="row">
          <button class="ghost" data-act="refresh-mails" title="Vernieuwen">↻</button>
          <button class="ghost" data-act="paste-mail">Plak e-mail</button>
          <button data-act="process-all" ${open ? '' : 'disabled'}>Alles verwerken</button>
        </div>
      </div>
      ${mailboxHint()}
      <ul class="mails">
        ${state.mails.map((x) => `
          <li class="${m?.id === x.id ? 'sel' : ''} ${done.has(x.id) ? 'done' : ''}" data-mail="${esc(x.id)}">
            <div class="subj">${esc(x.subject || '(geen onderwerp)')}</div>
            <div class="meta">${esc(x.from)} · ${new Date(x.received).toLocaleDateString('nl-BE')}</div>
            ${ignoredMails().has(x.id) ? '<span class="pill">genegeerd</span>' : done.has(x.id) ? `<span class="pill ok">verwerkt → ${esc(state.leads.find((l) => l.plan.mailId === x.id)?.label)}</span>` : ''}
          </li>`).join('') || '<li class="empty">Geen e-mails gevonden.</li>'}
      </ul>
    </section>
    <section class="panel detail">
      ${state.draft ? viewDraft() : m ? `
        <div class="panel-head"><h2>${esc(m.subject)}</h2>
          <div class="row">
            ${ignoredMails().has(m.id)
              ? '<button class="ghost" data-act="unignore-mail" title="Terug als nieuwe e-mail tonen">Niet meer negeren</button>'
              : '<button class="ghost" data-act="ignore-mail" title="Geen aanvraag: niet meer meetellen en overslaan bij Alles verwerken">Negeer</button>'}
            <button data-act="analyse">Analyseer &amp; vul in</button>
          </div></div>
        <div class="meta">${esc(m.from)} · ${new Date(m.received).toLocaleString('nl-BE')}</div>
        <pre class="mailbody">${esc(m.body)}</pre>` : `
${viewPaste()}`}
    </section>
  </div>`;
}

/** Paste a mail straight into the detail panel, then analyse it in the same place. */
function viewPaste() {
  return `
    <div class="panel-head"><h2>Plak een e-mail</h2>
      <div class="row"><button data-act="analyse-paste">Analyseer &amp; vul in</button></div></div>
    <p class="hint">Kies links een e-mail, of plak hieronder de volledige tekst van een e-mail of doorgestuurde mail (met afzender, datum en handtekening als dat kan). Daarna vul je hier meteen alles in.</p>
    <textarea id="pasteBody" class="pastebox" placeholder="Van: …&#10;Verzonden: …&#10;Onderwerp: …&#10;&#10;Beste, …">${esc(state.paste || '')}</textarea>`;
}

const DRAFT_FIELDS = FIELDS.map((f) => f.key); // every Excel column B..AQ

const CLR = '<button type="button" class="clear" data-act="clear-field" title="Leegmaken" aria-label="Leegmaken">✕</button>';

function fieldInput(f, value, name = f.key, extra = '', rows = 3, grow = false) {
  const v = value ?? '';
  const miss = String(v).trim() ? '' : ' missing';
  const attrs = `${name ? `name="${name}"` : ''} ${extra} aria-label="${esc(f.label)}"`;
  if (f.type === 'list') {
    const opts = LISTS[f.list];
    return `<span class="field sel${miss}"><select ${attrs}><option value=""></option>${opts.map((o) => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('')}${v && !opts.includes(v) ? `<option selected>${esc(v)}</option>` : ''}</select>${CLR}</span>`;
  }
  if (f.type === 'date') return `<span class="field${miss}"><input type="date" ${attrs} value="${esc(v)}">${CLR}</span>`;
  if (f.type === 'long' || (grow && f.type === 'text')) return `<span class="field${miss}"><textarea ${attrs} rows="${rows}"${grow ? ' class="grow"' : ''}>${esc(v)}</textarea>${CLR}</span>`;
  return `<span class="field${miss}"><input ${attrs} value="${esc(v)}">${CLR}</span>`;
}

/** All Excel columns grouped in the coloured rubrics of the original sheet. */
function rubricsHtml(values, inputFn = (f, v) => fieldInput(f, v), { uitleg = {} } = {}) {
  let band = '';
  return SECTIONS.map((sec) => {
    const miss = sec.fields.filter((f) => !String(values[f.key] ?? '').trim()).length;
    const head = sec.band !== band ? `<h4 class="band">${esc((band = sec.band))}</h4>` : '';
    return `${head}<section class="rubric" style="--sec:${sec.color}">
      <header><span>${esc(sec.title)}</span><span class="cnt ${miss ? 'warn' : 'ok'}">${miss ? `${miss} leeg` : '✓ volledig'}</span></header>
      <div class="grid">${sec.fields.map((f) => `<label class="${f.type === 'long' ? 'wide' : ''}">${esc(f.label)}${f.req ? ' *' : ''}${inputFn(f, values[f.key])}${uitleg[f.key] ? `<span class="why">↳ ${esc(uitleg[f.key])}</span>` : ''}${f.key === 'vraag' ? '<span class="smart"></span>' : ''}<span class="sugg" data-sugg="${f.key}"></span></label>`).join('')}</div>
    </section>`;
  }).join('');
}

/** Orange when empty, and keep the "x leeg" counter of the rubric up to date. */
function markField(el) {
  const empty = !String(el.value ?? '').trim();
  el.closest('.field')?.classList.toggle('missing', empty);
  el.closest('td')?.classList.toggle('missing', empty);
  const rub = el.closest('.rubric');
  if (rub) {
    const n = rub.querySelectorAll('.field.missing').length;
    const c = rub.querySelector('.cnt');
    c.textContent = n ? `${n} leeg` : '✓ volledig'; c.className = `cnt ${n ? 'warn' : 'ok'}`;
  }
}
/** Any input wrapped with a clear (✕) button. */
const withClear = (input) => `<span class="field">${input}${CLR}</span>`;

/** Requested dates: a text field plus one chip per date, each with its own ✕. */
function datesInput(value) {
  return `<input name="plan.gevraagdeData" class="dates-input" value="${esc(value)}" placeholder="dd/mm/jjjj uu:mm-uu:mm; …">
    <span class="chips">${dateChips(value)}</span>`;
}
function dateChips(value) {
  return String(value || '').split(';').map((x) => x.trim()).filter(Boolean)
    .map((x, i) => `<span class="chip">${esc(x)}<button type="button" data-act="remove-date" data-i="${i}" title="Verwijder deze datum" aria-label="Verwijder ${esc(x)}">✕</button></span>`).join('');
}

function mailboxHint() {
  const s = state.settings;
  if (!isMicrosoftMode(s)) return '<p class="hint">Voorbeeldmails (demo). Koppel Microsoft 365 in Instellingen.</p>';
  if (isPersonalAddress(s.mailbox)) {
    const acc = getMailAccount();
    return acc
      ? `<p class="hint">Map <b>${esc(s.mailFolder)}</b> in <b>${esc(acc.username)}</b> · <a href="#inbox" data-act="disconnect-mailbox">ontkoppel</a></p>`
      : `<div class="connect"><p>Verbind de aanvragen-mailbox <b>${esc(s.mailbox)}</b> (eenmalig per browser).</p>
         <button data-act="connect-mailbox">Verbind ${esc(s.mailbox)}</button></div>`;
  }
  return `<p class="hint">Map <b>${esc(s.mailFolder)}</b> in ${esc(s.mailbox || 'je eigen mailbox')}</p>`;
}

function viewDraft() {
  const d = state.draft;
  const target = nextEmptyLead();
  return `
  <form id="draftForm" class="draft assist">
    <div class="panel-head"><h2>Controleer &amp; bewaar</h2><span class="pill">gelezen door ${esc(d._engine)}</span></div>
    <div class="plan-box">
      <label>Soort<select name="plan.soort">${['Workshop', 'Samenwerking', 'Advies', 'Rondleiding', 'Event', 'Andere'].map((o) => `<option ${o === d.soort ? 'selected' : ''}>${o}</option>`).join('')}</select></label>
      <label class="wide">Samenvatting (agenda)${withClear(`<input name="plan.samenvatting" value="${esc(d.samenvatting)}">`)}</label>
      <label class="wide">Gevraagde data${datesInput(requestedToString(d.gevraagdeData))}</label>
      <label>Locatie${withClear(`<input name="plan.locatie" value="${esc(d.locatie)}">`)}</label>
      <label>Aantal deelnemers${withClear(`<input name="plan.aantal" value="${esc(d.aantalDeelnemers)}">`)}</label>
    </div>
    <p class="hint"><span class="swatch"></span> Oranje = geen info gevonden in de mail. <b>↳</b> = waarom de app dit zo invulde. <b>💡</b> = voorstel voor een betere invulling. De rest kan je later aanvullen in de tab <b>Excel</b>.</p>
    ${rubricsHtml(d, undefined, { uitleg: d._uitleg || {} })}
    <div class="row end">
      <button type="button" class="ghost" data-act="cancel-draft">Annuleren</button>
      <select name="targetLead">
        <option value="">Nieuwe lead${target ? ` (${esc(target.label)}, rij ${target.row})` : ''}</option>
        ${activeLeads().map((l) => `<option value="${esc(l.label)}">Aanvullen: ${esc(l.label)} – ${esc(l.fields.organisatie)}</option>`).join('')}
      </select>
      <button type="submit">Opslaan in Excel</button>
    </div>
  </form>`;
}

/* ---------- Aanvragen (table) */
function viewAanvragen() {
  const q = state.filter.q.toLowerCase();
  const rows = activeLeads().filter((l) => (!state.filter.status || l.plan.status === state.filter.status)
    && (!q || JSON.stringify(l.fields).toLowerCase().includes(q)));
  return `
  <section class="panel">
    <div class="panel-head">
      <h2>Aanvragen <small>${rows.length}</small></h2>
      <div class="row">
        <input type="search" id="q" placeholder="Zoeken…" value="${esc(state.filter.q)}">
        <select id="statusFilter"><option value="">Alle statussen</option>${STATUSES.map((s) => `<option ${s === state.filter.status ? 'selected' : ''}>${s}</option>`).join('')}</select>
        <button data-act="new-lead">+ Nieuwe lead</button>
      </div>
    </div>
    <div class="table-wrap"><table>
      <thead><tr><th>Lead</th><th>Organisatie</th><th>Vraag</th><th>Contact</th><th>Status</th><th>Gevraagd</th><th>Afgesproken</th><th>Agenda</th></tr></thead>
      <tbody>${rows.map((l) => `
        <tr data-lead="${esc(l.label)}">
          <td>${esc(l.label)}<div class="meta" title="Ingevulde Excel-kolommen">${filledCount(l)}/${FIELDS.length}</div></td>
          <td><b>${esc(l.fields.organisatie)}</b><div class="meta">${esc(l.fields.stad)}</div></td>
          <td class="clip">${esc(l.fields.vraag)}</td>
          <td>${esc([l.fields.voornaam, l.fields.achternaam].join(' '))}<div class="meta">${esc(l.fields.contactHogeschool)}</div></td>
          <td><span class="status ${statusClass(l.plan.status)}">${esc(l.plan.status || 'Nieuw')}</span></td>
          <td class="meta">${esc(l.plan.gevraagdeData)}</td>
          <td>${fmtDate(l.plan.datum)} ${esc(l.plan.start)}</td>
          <td>${l.plan.eventId ? '<span class="pill ok">✓ in agenda</span>' : ''}</td>
        </tr>`).join('') || '<tr><td colspan="8" class="empty">Nog geen aanvragen.</td></tr>'}
      </tbody>
    </table></div>
  </section>`;
}

/* ---------- Planning (calendar) */
function viewPlanning() {
  const first = state.month;
  const startOffset = (first.getDay() + 6) % 7; // Monday first
  const gridStart = new Date(first); gridStart.setDate(1 - startOffset);
  const todayIso = new Date().toISOString().slice(0, 10);
  const events = {};
  const add = (iso, item) => { (events[iso] ||= []).push(item); };
  for (const l of activeLeads()) {
    if (l.plan.datum) add(l.plan.datum, { l, kind: 'agreed' });
    else for (const r of parseRequested(l.plan.gevraagdeData)) add(r.iso, { l, kind: 'requested', rest: r.rest });
  }
  const days = Array.from({ length: 42 }, (_, i) => { const d = new Date(gridStart); d.setDate(gridStart.getDate() + i); return d; });
  const isoOf = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const toPush = activeLeads().filter((l) => l.plan.status === 'Bevestigd' && l.plan.datum && !l.plan.eventId);
  const upcoming = activeLeads().filter((l) => l.plan.datum && l.plan.datum >= todayIso && l.plan.status !== 'Geannuleerd')
    .sort((a, b) => (a.plan.datum + a.plan.start).localeCompare(b.plan.datum + b.plan.start));
  const open = activeLeads().filter((l) => !l.plan.datum && !['Afgerond', 'Geannuleerd'].includes(l.plan.status));

  return `
  <div class="cols planning">
    <section class="panel">
      <div class="panel-head">
        <h2>${first.toLocaleDateString('nl-BE', { month: 'long', year: 'numeric' })}</h2>
        <div class="row">
          <button class="ghost" data-act="month" data-d="-1">‹</button>
          <button class="ghost" data-act="month" data-d="0">Vandaag</button>
          <button class="ghost" data-act="month" data-d="1">›</button>
          <button class="push" data-act="push-all" ${toPush.length ? '' : 'disabled'}>Alles naar Teams-agenda (${toPush.length})</button>
        </div>
      </div>
      <div class="legend"><span class="ev agreed">Afgesproken</span><span class="ev requested">Gevraagd (nog niet bevestigd)</span><span class="ev pushed">In Teams-agenda</span></div>
      <div class="cal">
        ${['ma', 'di', 'wo', 'do', 'vr', 'za', 'zo'].map((d) => `<div class="dow">${d}</div>`).join('')}
        ${days.map((d) => { const iso = isoOf(d); return `
          <div class="day ${d.getMonth() !== first.getMonth() ? 'out' : ''} ${iso === todayIso ? 'today' : ''}">
            <div class="num">${d.getDate()}</div>
            ${(events[iso] || []).map((e) => `<button class="ev ${e.kind} ${e.l.plan.eventId ? 'pushed' : ''} ${statusClass(e.l.plan.status)}" data-lead="${esc(e.l.label)}" title="${esc(e.l.fields.vraag)}">
              ${e.kind === 'agreed' && e.l.plan.start ? `<b>${esc(e.l.plan.start)}</b> ` : ''}${esc(e.l.fields.organisatie || e.l.label)}</button>`).join('')}
          </div>`; }).join('')}
      </div>
    </section>
    <aside class="panel side">
      <h3>Komende afspraken</h3>
      <ul class="agenda">${upcoming.map((l) => `<li data-lead="${esc(l.label)}"><span class="date">${fmtDate(l.plan.datum)}<br><small>${esc(l.plan.start)}${l.plan.eind ? '–' + esc(l.plan.eind) : ''}</small></span>
        <span><b>${esc(l.fields.organisatie)}</b><br><small>${esc(l.plan.soort)} · <span class="status ${statusClass(l.plan.status)}">${esc(l.plan.status)}</span> ${l.plan.eventId ? '✓' : ''}</small></span></li>`).join('') || '<li class="empty">Niets gepland.</li>'}</ul>
      <h3>Nog geen datum</h3>
      <ul class="agenda">${open.map((l) => `<li data-lead="${esc(l.label)}"><span class="date">–</span><span><b>${esc(l.fields.organisatie || l.label)}</b><br><small>${esc(l.plan.gevraagdeData || 'geen data gevraagd')}</small></span></li>`).join('') || '<li class="empty">Alles is ingepland.</li>'}</ul>
    </aside>
  </div>`;
}

/* ---------- Instellingen */
function viewInstellingen() {
  const s = state.settings;
  const ms = isMicrosoftMode(s);
  return `
  <form id="settingsForm" class="panel settings">
    <h2>Instellingen</h2>
    <fieldset>
      <legend>1 · Microsoft 365 (Howest-account)</legend>
      <p class="hint">Laat leeg voor demo/lokale modus. Hoe je deze waarden krijgt staat in de README (app-registratie in Microsoft Entra).</p>
      <label>Application (client) ID<input name="clientId" value="${esc(s.clientId)}" placeholder="00000000-0000-0000-0000-000000000000"></label>
      <label>Directory (tenant) ID<input name="tenantId" value="${esc(s.tenantId)}" placeholder="organizations"></label>
    </fieldset>
    <fieldset>
      <legend>2 · E-mail</legend>
      <label>Aanvragen-mailbox<input name="mailbox" value="${esc(s.mailbox)}" placeholder="blikopener.leads@outlook.com, een Howest gedeelde mailbox, of leeg = je eigen mailbox"></label>
      <label>Map<input name="mailFolder" value="${esc(s.mailFolder)}" placeholder="Inbox of bv. Blikopener"></label>
    </fieldset>
    <fieldset>
      <legend>3 · Excel</legend>
      <label class="wide">Deellink naar het Excel-bestand (OneDrive / SharePoint / Teams-bestanden)<input name="excelUrl" value="${esc(s.excelUrl)}" placeholder="https://howest-my.sharepoint.com/:x:/…"></label>
      <p class="hint">De app schrijft in tabblad “Leads registreren” en maakt een extra tabblad “Planning (app)” voor status, data en agenda-koppeling.</p>
    </fieldset>
    <fieldset>
      <legend>4 · Teams-agenda</legend>
      <label>Agenda<select name="calendarTarget">
        <option value="me" ${s.calendarTarget === 'me' ? 'selected' : ''}>Mijn agenda (+ collega’s uitnodigen)</option>
        <option value="shared" ${s.calendarTarget === 'shared' ? 'selected' : ''}>Agenda van gedeelde mailbox</option>
        <option value="group" ${s.calendarTarget === 'group' ? 'selected' : ''}>Agenda van Teams-team (Microsoft 365-groep)</option>
      </select></label>
      <label>Adres gedeelde mailbox of groeps-ID<input name="calendarId" value="${esc(s.calendarId)}"></label>
      <label class="wide">Collega’s altijd uitnodigen (e-mails, ; gescheiden)<input name="defaultAttendees" value="${esc(s.defaultAttendees)}"></label>
      <label class="check"><input type="checkbox" name="onlineMeeting" ${s.onlineMeeting ? 'checked' : ''}> Maak er een Teams-vergadering van (met link)</label>
    </fieldset>
    <fieldset>
      <legend>5 · Wie werkt bij The Enterprise / Howest?</legend>
      <p class="hint">Zo weet de app wie de <b>aanvrager</b> is en wie <b>contactpersoon binnen de hogeschool</b>. Iedereen met een adres op deze domeinen, de aanvragen-mailbox, jijzelf en de namen die al in de kolom “Contactpersoon binnen de hogeschool” staan, worden automatisch als collega herkend. Vul hier aan met collega’s die vaak doorsturen.</p>
      <label>E-maildomeinen van collega’s<input name="staffDomains" value="${esc(s.staffDomains)}" placeholder="howest.be"></label>
      <label class="wide">Collega’s (één naam of e-mailadres per regel)<textarea name="teamMembers" rows="5" placeholder="Voornaam Achternaam&#10;voornaam.achternaam@howest.be">${esc(s.teamMembers)}</textarea></label>
    </fieldset>
    <fieldset>
      <legend>6 · AI (Claude)</legend>
      <p class="hint">Met een API-sleutel leest Claude de e-mails en vult de velden in. Zonder sleutel gebruikt de app eenvoudige regels. De sleutel blijft enkel in deze browser.</p>
      <label>Anthropic API-sleutel<input type="password" name="anthropicKey" value="${esc(s.anthropicKey)}" placeholder="sk-ant-…" autocomplete="off"></label>
      <label>Model<input name="model" value="${esc(s.model)}"></label>
    </fieldset>
    <div class="row end"><button type="submit">Bewaren</button></div>
  </form>
  ${ms ? '' : `
  <section class="panel settings">
    <h2>Zonder Microsoft-koppeling</h2>
    <p class="hint">${state.demo ? 'Je ziet nu fictieve voorbeelddata.' : 'Je werkt op een geïmporteerd Excel-bestand in deze browser.'} Importeer het echte Excel, verwerk mails en exporteer het weer.</p>
    <div class="row">
      <label class="file">Importeer Excel<input type="file" id="importFile" accept=".xlsx"></label>
      <button class="ghost" data-act="export">Exporteer naar Excel</button>
      <button class="ghost danger" data-act="reset-local">Wis lokale data</button>
    </div>
  </section>`}`;
}

/* ---------- Excel: the whole sheet in the app (table or per lead, by coloured rubric) */
const filledCount = (l) => FIELDS.filter((f) => String(l.fields[f.key] ?? '').trim()).length;
const periodList = () => periodsFor(activeLeads().map((l) => l.fields.datumContact));
const currentPeriod = () => periodList().find((p) => p.id === state.excel.period) || null;
function excelLeads() {
  const p = currentPeriod(); const q = state.excel.q.toLowerCase();
  return activeLeads().filter((l) => inPeriod(l.fields.datumContact, p)
    && (!q || `${l.label} ${JSON.stringify(l.fields)}`.toLowerCase().includes(q))
    && (!state.excel.onlyMissing || filledCount(l) < FIELDS.length));
}
const cellInput = (l, f, rows = 1, grow = false) => fieldInput(f, l.fields[f.key], '', `data-cell="${esc(l.label)}" data-key="${f.key}"`, rows, grow);

/** Let a textarea grow downwards until all of its text is visible. */
function fitHeight(el) { el.style.height = 'auto'; el.style.height = el.scrollHeight + 2 + 'px'; }
const fitAll = (root = document) => root.querySelectorAll('textarea.grow').forEach(fitHeight);

function viewExcel() {
  const leads = excelLeads();
  const total = leads.length * FIELDS.length;
  const filled = leads.reduce((n, l) => n + filledCount(l), 0);
  const p = currentPeriod();
  const noDate = p ? activeLeads().filter((l) => !l.fields.datumContact).length : 0;
  return `
  <section class="panel excel">
    <div class="panel-head">
      <h2>Excel <small>${leads.length} lead(s) · ${total ? Math.round((filled / total) * 100) : 0}% ingevuld</small></h2>
      <div class="row">
        <div class="seg" role="group" aria-label="Weergave">
          <button class="${state.excel.mode === 'tabel' ? 'on' : ''}" data-act="excel-mode" data-mode="tabel">Tabel</button>
          <button class="${state.excel.mode === 'rubriek' ? 'on' : ''}" data-act="excel-mode" data-mode="rubriek">Per lead</button>
        </div>
        <input type="search" id="excelQ" placeholder="Zoeken…" value="${esc(state.excel.q)}">
        <select id="excelPeriod" aria-label="Periode"><option value="">Alle jaren</option>${periodList().map((x) => `<option value="${x.id}" ${x.id === state.excel.period ? 'selected' : ''}>${esc(x.label)}</option>`).join('')}</select>
        <label class="check"><input type="checkbox" id="excelMissing" ${state.excel.onlyMissing ? 'checked' : ''}> Enkel onvolledige</label>
        <button data-act="export-period" title="Het Blikopener-Excel met de originele opmaak, lege cellen oranje">⬇ ${p ? 'Tussentijds Excel' : 'Excel'} downloaden</button>
      </div>
    </div>
    <p class="hint"><span class="swatch"></span> Oranje = nog geen info. Klik in een cel om aan te vullen; elke wijziging wordt meteen bewaard. <span id="saveState"></span>${noDate ? ` · ${noDate} lead(s) zonder “Datum contact” vallen buiten deze periode.` : ''}</p>
    ${state.excel.mode === 'tabel' ? excelTable(leads) : excelRubrics(leads)}
  </section>`;
}

function excelTable(leads) {
  return `<div class="xl-wrap"><table class="xl">
    <thead>
      <tr class="sec"><th class="stick" rowspan="2">Lead</th>${SECTIONS.map((sec) => `<th colspan="${sec.fields.length}" style="background:${sec.color}">${esc(sec.title)}</th>`).join('')}</tr>
      <tr class="lab">${FIELDS.map((f) => `<th style="background:${f.color}" title="${esc(f.label)} (kolom ${f.col})">${esc(f.label)}${f.req ? ' *' : ''}</th>`).join('')}</tr>
    </thead>
    <tbody>${leads.map((l) => `<tr>
      <th class="stick"><button class="linkish" data-act="excel-open" data-label="${esc(l.label)}" title="Open per rubriek">${esc(l.label)}</button><small class="fill">${filledCount(l)}/${FIELDS.length}</small><div class="meta">${esc(l.fields.organisatie || '')}</div></th>
      ${FIELDS.map((f) => `<td class="t-${f.type}${String(l.fields[f.key] ?? '').trim() ? '' : ' missing'}">${cellInput(l, f, 1, true)}</td>`).join('')}
    </tr>`).join('') || `<tr><td colspan="${FIELDS.length + 1}" class="empty">Geen leads voor deze selectie.</td></tr>`}</tbody>
  </table></div>`;
}

function excelRubrics(leads) {
  const cur = leads.find((l) => l.label === state.excel.lead) || leads[0];
  if (!cur) return '<p class="empty">Geen leads voor deze selectie.</p>';
  return `<div class="rub-layout">
    <aside class="rub-list">${leads.map((l) => {
      const n = filledCount(l);
      return `<button class="${l === cur ? 'on' : ''}" data-act="excel-open" data-label="${esc(l.label)}">
        <b>${esc(l.label)}</b> <span>${esc(l.fields.organisatie || '–')}</span>
        <span class="bar"><i style="width:${(n / FIELDS.length) * 100}%"></i></span><small>${FIELDS.length - n ? `${FIELDS.length - n} leeg` : '✓ volledig'}</small></button>`;
    }).join('')}</aside>
    <div class="rub-main assist" data-current="${esc(cur.label)}">
      <div class="panel-head"><h3>${esc(cur.label)} · ${esc(cur.fields.organisatie || 'zonder organisatie')} <small class="fill">${filledCount(cur)}/${FIELDS.length}</small></h3>
        <div class="row"><button class="ghost" data-lead="${esc(cur.label)}">Planning &amp; agenda</button><button data-act="excel-next">Volgende onvolledige →</button></div></div>
      ${rubricsHtml(cur.fields, (f) => cellInput(cur, f, 3))}
    </div>
  </div>`;
}

// autosave of a cell in the Excel tab
const saveTimers = {};
function cellChanged(el) {
  const lead = state.leads.find((l) => l.label === el.dataset.cell);
  if (!lead) return;
  lead.fields[el.dataset.key] = String(el.value ?? '').trim();
  const n = filledCount(lead);
  const row = el.closest('tr');
  row?.querySelector('.fill') && (row.querySelector('.fill').textContent = `${n}/${FIELDS.length}`);
  const ss = $('#saveState'); if (ss) ss.textContent = '· bewaren…';
  clearTimeout(saveTimers[lead.label]);
  saveTimers[lead.label] = setTimeout(async () => {
    try {
      await state.backend.saveLead(lead, state.leads);
      lead.empty = isEmptyLead(lead.fields);
      const s2 = $('#saveState'); if (s2) s2.textContent = `· ✓ bewaard om ${new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' })}`;
    } catch (err) { toast(`${lead.label} bewaren mislukt: ${err.message}`, 'err'); }
  }, 500);
}

/** Download the Blikopener Excel: all leads, or only the leads of the chosen (work)year, renumbered from Lead 1. */
async function exportPeriod() {
  const p = currentPeriod();
  const today = new Date().toISOString().slice(0, 10);
  if (!p) return state.backend.exportXlsx(state.leads, { fileName: `BLIKOPENER_export_${today}.xlsx` });
  const sel = activeLeads().filter((l) => inPeriod(l.fields.datumContact, p))
    .sort((a, b) => String(a.fields.datumContact).localeCompare(String(b.fields.datumContact)));
  if (!sel.length) throw new Error('Geen leads in deze periode.');
  const slots = Array.from({ length: LAST_ROW - FIRST_ROW + 1 }, (_, i) => {
    const label = `Lead ${i + 1}`; const src = sel[i];
    return src ? { ...src, row: FIRST_ROW + i, label, plan: { ...src.plan, lead: label } }
      : { row: FIRST_ROW + i, label, fields: Object.fromEntries(FIELDS.map((f) => [f.key, ''])), plan: emptyPlan(label), empty: true };
  });
  const name = p.id.startsWith('w') ? `${p.from.slice(0, 4)}-${p.to.slice(0, 4)}` : p.from.slice(0, 4);
  await state.backend.exportXlsx(slots, { relabel: true, fileName: `${name}_BLIKOPENER_tussentijds_${today}.xlsx` });
  toast(`${sel.length} lead(s) uit ${p.label} gedownload.`);
}

/* ---------- Redenering: suggestions while filling in */
const dismissed = new Set();
const suggMap = new Map();
let suggSeq = 0;

function ctxValues(container) {
  const v = { plan: {} };
  const cur = container.dataset.current && state.leads.find((l) => l.label === container.dataset.current);
  if (cur) Object.assign(v, cur.fields, { plan: { ...cur.plan } });
  for (const el of container.querySelectorAll('input, select, textarea')) {
    const k = el.dataset.key || el.name;
    if (!k) continue;
    if (k.startsWith('plan.')) v.plan[k.slice(5)] = el.value;
    else if (FIELD_BY_KEY[k]) v[k] = el.value;
  }
  return v;
}
const inputFor = (container, key) => container.querySelector(`[data-key="${key}"], [name="${key}"]`);

function refreshAssist(container) {
  if (!container) return;
  const v = ctxValues(container);
  const list = suggestionsFor(v).filter((x) => !dismissed.has(`${x.key}|${x.value || x.reason}`));
  const byKey = {};
  for (const x of list) (byKey[x.key] ||= []).push(x);
  const ai = Boolean(state.settings.anthropicKey);
  for (const box of container.querySelectorAll('.sugg')) {
    const key = box.dataset.sugg;
    const items = (byKey[key] || []).map((x) => {
      const id = String(++suggSeq); suggMap.set(id, x);
      return x.kind === 'voorstel'
        ? `<span class="sugg-item"><span class="ico">💡</span><span class="txt"><b>${x.smart ? 'SMART-voorstel' : 'Voorstel'}:</b> ${esc(x.value)}<span class="reason">Waarom: ${esc(x.reason)}</span></span>
            <span class="acts"><button type="button" data-act="sugg-use" data-id="${id}">Gebruik</button><button type="button" class="ghost" data-act="sugg-skip" data-id="${id}" title="Negeer dit voorstel">✕</button></span></span>`
        : `<span class="sugg-item warn"><span class="ico">⚠</span><span class="txt">${esc(x.reason)}</span><span class="acts"><button type="button" class="ghost" data-act="sugg-skip" data-id="${id}" title="Verbergen">✕</button></span></span>`;
    });
    if (ai && IMPROVABLE.has(key) && (String(v[key] ?? '').trim() || key === 'vraag')) {
      items.push(`<button type="button" class="ghost mini" data-act="improve" data-key="${key}">✨ Verbeter met Claude</button>`);
    }
    box.innerHTML = items.join('');
  }
  const sm = container.querySelector('.smart');
  if (sm) sm.innerHTML = smartCheck(v.vraag).map((c) => `<span class="sm ${c.ok ? 'ok' : ''}" title="${esc(c.name)}: ${esc(c.hint)}${c.ok ? ' ✓' : ' – ontbreekt'}">${c.letter}<i>${esc(c.name)}</i></span>`).join('');
}

function applyValue(container, key, value) {
  const el = inputFor(container, key);
  if (!el) return;
  if (el.tagName === 'SELECT' && ![...el.options].some((o) => o.value === value)) el.add(new Option(value, value));
  el.value = value;
  el.dispatchEvent(new Event('input', { bubbles: true }));
  el.dispatchEvent(new Event('change', { bubbles: true }));
}

async function improveField(btn) {
  const container = btn.closest('.assist'); const key = btn.dataset.key;
  btn.disabled = true; btn.textContent = '✨ Claude denkt na…';
  try {
    const r = await improveWithClaude(key, ctxValues(container), state.settings);
    const id = String(++suggSeq); suggMap.set(id, { key, value: r.voorstel, kind: 'voorstel' });
    btn.closest('.sugg').insertAdjacentHTML('afterbegin', `<span class="sugg-item ai"><span class="ico">✨</span><span class="txt"><b>Voorstel van Claude:</b> ${esc(r.voorstel)}<span class="reason">Waarom: ${esc(r.redenering)}</span>${r.ontbreekt?.length ? `<span class="reason">Vraag na bij de aanvrager: ${r.ontbreekt.map(esc).join(' · ')}</span>` : ''}</span>
      <span class="acts"><button type="button" data-act="sugg-use" data-id="${id}">Gebruik</button><button type="button" class="ghost" data-act="sugg-skip" data-id="${id}">✕</button></span></span>`);
    btn.remove();
  } catch (err) {
    toast(err.message || String(err), 'err'); btn.disabled = false; btn.textContent = '✨ Verbeter met Claude';
  }
}

const views = { inbox: viewInbox, aanvragen: viewAanvragen, excel: viewExcel, planning: viewPlanning, instellingen: viewInstellingen };

/* ------------------------------------------------------------------ lead dialog */
function openLead(label) {
  const lead = label ? state.leads.find((l) => l.label === label) : nextEmptyLead();
  if (!lead) { toast('Geen lege rij meer in het Excel (max. rij 102).', 'err'); return; }
  const dlg = $('#leadDialog');
  const p = lead.plan;
  dlg.innerHTML = `
  <form method="dialog" id="leadForm" class="assist" data-label="${esc(lead.label)}" data-current="${esc(lead.label)}">
    <div class="panel-head"><h2>${esc(lead.label)} <small>rij ${lead.row}</small></h2><button value="cancel" class="ghost" formnovalidate>✕</button></div>
    <div class="plan-box">
      <label>Status<select name="plan.status">${STATUSES.map((s) => `<option ${s === p.status ? 'selected' : ''}>${s}</option>`).join('')}</select></label>
      <label>Soort<select name="plan.soort">${['', 'Workshop', 'Samenwerking', 'Advies', 'Rondleiding', 'Event', 'Andere'].map((o) => `<option ${o === p.soort ? 'selected' : ''}>${o}</option>`).join('')}</select></label>
      <label class="wide">Gevraagde data${datesInput(p.gevraagdeData)}</label>
      <label>Afgesproken datum${withClear(`<input type="date" name="plan.datum" value="${esc(p.datum)}">`)}</label>
      <label>Van${withClear(`<input type="time" name="plan.start" value="${esc(p.start)}">`)}</label>
      <label>Tot${withClear(`<input type="time" name="plan.eind" value="${esc(p.eind)}">`)}</label>
      <label>Locatie${withClear(`<input name="plan.locatie" value="${esc(p.locatie)}">`)}</label>
      <label class="wide">Collega’s uitnodigen${withClear(`<input name="plan.deelnemers" value="${esc(p.deelnemers)}" placeholder="naam@howest.be; …">`)}</label>
      <label class="wide">Samenvatting${withClear(`<input name="plan.samenvatting" value="${esc(p.samenvatting)}">`)}</label>
    </div>
    ${rubricsHtml(lead.fields)}
    <div class="row end sticky">
      ${lead.empty ? '' : '<button type="button" class="ghost danger left" data-act="delete-lead">Verwijder aanvraag</button>'}
      ${p.eventId ? `<span class="pill ok">✓ staat in de Teams-agenda</span><button type="button" class="ghost" data-act="remove-event" title="Afspraak uit de Teams-agenda halen">Uit agenda</button>` : ''}
      <button type="button" class="push" data-act="push-one">${p.eventId ? 'Agenda bijwerken' : 'Zet in Teams-agenda'}</button>
      <button type="submit" value="save">Opslaan</button>
    </div>
  </form>`;
  dlg.showModal();
  refreshAssist(dlg.querySelector('.assist'));
}

function readForm(form, lead) {
  const fd = new FormData(form);
  for (const [k, v] of fd.entries()) {
    if (k.startsWith('plan.')) lead.plan[k.slice(5)] = String(v).trim();
    else if (k in FIELD_BY_KEY) lead.fields[k] = String(v).trim();
  }
  if (!lead.plan.status) lead.plan.status = 'Nieuw';
}

async function saveLead(lead) {
  await state.backend.saveLead(lead, state.leads);
  lead.empty = false;
}

async function pushLead(lead) {
  const id = await pushToCalendar(lead, state.settings, !isMicrosoftMode(state.settings));
  lead.plan.eventId = id;
  await state.backend.savePlan(lead, state.leads);
}

/* ------------------------------------------------------------------ events */
document.addEventListener('click', async (e) => {
  const act = e.target.closest('[data-act]')?.dataset.act;
  const mailEl = e.target.closest('[data-mail]');
  const leadEl = e.target.closest('[data-lead]');

  if (mailEl) { state.selectedMail = state.mails.find((m) => m.id === mailEl.dataset.mail); state.draft = null; render(); return; }
  if (leadEl && !act) { openLead(leadEl.dataset.lead); return; }

  switch (act) {
    case 'login': return login();
    case 'logout': return logout();
    case 'hub-logout': hubLogout(); location.reload(); return;
    case 'refresh-mails': return loadMails();
    case 'connect-mailbox':
      try { await connectMailbox(state.settings.mailbox); } catch (err) { toast('Verbinden mislukt: ' + err.message, 'err'); return; }
      return loadMails();
    case 'disconnect-mailbox':
      e.preventDefault(); disconnectMailbox(); state.mails = []; render(); return;
    case 'paste-mail':
      state.selectedMail = null; state.draft = null; render(); $('#pasteBody')?.focus(); return;
    case 'analyse-paste': {
      const body = ($('#pasteBody')?.value || '').trim();
      if (!body) { toast('Plak eerst de tekst van een e-mail.', 'err'); $('#pasteBody')?.focus(); return; }
      const from = body.match(/^(?:Van|From):\s*(.*)$/im)?.[1]?.trim() || '';
      const m = { id: 'manual-' + Date.now(), subject: body.match(/^(?:Onderwerp|Subject):\s*(.*)$/im)?.[1]?.trim() || 'Geplakte e-mail', from, received: new Date().toISOString(), body };
      state.mails.unshift(m); state.selectedMail = m; state.paste = '';
      return busy('E-mail analyseren…', async () => { state.draft = await extract(m, state.settings, staffContext()); });
    }
    case 'analyse':
      return busy('E-mail analyseren…', async () => { state.draft = await extract(state.selectedMail, state.settings, staffContext()); });
    case 'cancel-draft': state.draft = null; render(); return;
    case 'sugg-use': {
      const x = suggMap.get(e.target.closest('[data-id]').dataset.id); const c = e.target.closest('.assist');
      applyValue(c, x.key, x.value); refreshAssist(c); return;
    }
    case 'sugg-skip': {
      const x = suggMap.get(e.target.closest('[data-id]').dataset.id);
      if (x) dismissed.add(`${x.key}|${x.value || x.reason}`);
      e.target.closest('.sugg-item').remove(); return;
    }
    case 'improve': return improveField(e.target.closest('[data-act]'));
    case 'excel-mode': state.excel.mode = e.target.closest('[data-mode]').dataset.mode; render(); return;
    case 'excel-open': state.excel.lead = e.target.closest('[data-label]').dataset.label; state.excel.mode = 'rubriek'; render(); window.scrollTo(0, 0); return;
    case 'excel-next': {
      const list = excelLeads(); const i = list.findIndex((l) => l.label === $('.rub-main')?.dataset.current);
      const next = [...list.slice(i + 1), ...list.slice(0, i + 1)].find((l) => filledCount(l) < FIELDS.length && l.label !== list[i]?.label);
      if (!next) { toast('Alle leads in deze selectie zijn volledig ingevuld.'); return; }
      state.excel.lead = next.label; render(); window.scrollTo(0, 0); return;
    }
    case 'export-period': return busy('Excel maken…', exportPeriod);
    case 'ignore-mail': case 'unignore-mail':
      setIgnored(state.selectedMail.id, act === 'ignore-mail'); state.draft = null; render(); return;
    case 'clear-field': {
      const el = e.target.closest('.field')?.querySelector('input, select, textarea');
      if (el) { el.value = ''; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); el.focus(); }
      return;
    }
    case 'remove-date': {
      const label = e.target.closest('label');
      const input = label.querySelector('.dates-input');
      const parts = input.value.split(';').map((x) => x.trim()).filter(Boolean);
      parts.splice(+e.target.closest('[data-i]').dataset.i, 1);
      input.value = parts.join('; ');
      label.querySelector('.chips').innerHTML = dateChips(input.value);
      return;
    }
    case 'delete-lead': {
      const form = $('#leadForm'); const lead = state.leads.find((l) => l.label === form.dataset.label);
      const who = [lead.fields.organisatie, [lead.fields.voornaam, lead.fields.achternaam].join(' ').trim()].filter(Boolean).join(' – ');
      if (!confirm(`${lead.label}${who ? ` (${who})` : ''} volledig verwijderen?\n\nAlle gegevens van deze rij in het Excel worden leeggemaakt${lead.plan.eventId ? ' en de afspraak wordt uit de Teams-agenda gehaald' : ''}. Dit kan je niet ongedaan maken.`)) return;
      $('#leadDialog').close();
      return busy('Aanvraag verwijderen…', async () => {
        await removeFromCalendar(lead, state.settings, !isMicrosoftMode(state.settings));
        for (const k of Object.keys(lead.fields)) lead.fields[k] = '';
        lead.plan = emptyPlan(lead.label);
        await state.backend.saveLead(lead, state.leads);
        lead.empty = true;
        toast(`${lead.label} is verwijderd.`);
      });
    }
    case 'remove-event': {
      const form = $('#leadForm'); const lead = state.leads.find((l) => l.label === form.dataset.label);
      if (!confirm('De afspraak uit de Teams-agenda halen? De aanvraag zelf blijft bewaard.')) return;
      readForm(form, lead);
      $('#leadDialog').close();
      return busy('Uit de agenda halen…', async () => {
        await removeFromCalendar(lead, state.settings, !isMicrosoftMode(state.settings));
        lead.plan.eventId = '';
        await saveLead(lead);
        toast(`De afspraak van ${lead.label} is uit de agenda gehaald.`);
      });
    }
    case 'process-all': {
      const done = processedMailIds();
      const todo = state.mails.filter((m) => !done.has(m.id));
      if (!confirm(`${todo.length} nieuwe e-mail(s) automatisch verwerken en als nieuwe leads in het Excel zetten? Je kan ze nadien nog aanpassen bij Aanvragen.`)) return;
      return busy('Alle e-mails verwerken…', async () => {
        let n = 0;
        for (const m of todo) {
          state.busy = `E-mail ${++n}/${todo.length} verwerken…`; render();
          const d = await extract(m, state.settings, staffContext());
          const lead = nextEmptyLead();
          if (!lead) throw new Error('Geen lege rij meer in het Excel.');
          applyDraft(lead, d, m);
          await saveLead(lead);
        }
        toast(`${todo.length} e-mail(s) verwerkt.`);
      });
    }
    case 'new-lead': return openLead(null);
    case 'month': {
      const d = +e.target.dataset.d;
      state.month = d === 0 ? new Date(new Date().getFullYear(), new Date().getMonth(), 1) : new Date(state.month.getFullYear(), state.month.getMonth() + d, 1);
      render(); return;
    }
    case 'push-all': {
      const list = activeLeads().filter((l) => l.plan.status === 'Bevestigd' && l.plan.datum && !l.plan.eventId);
      return busy('Naar Teams-agenda sturen…', async () => {
        let ok = 0;
        for (const l of list) { try { await pushLead(l); ok++; } catch (err) { toast(`${l.label}: ${err.message}`, 'err'); } }
        toast(`${ok} afspraak/afspraken in de Teams-agenda gezet.`);
      });
    }
    case 'push-one': {
      const form = $('#leadForm'); const lead = state.leads.find((l) => l.label === form.dataset.label);
      readForm(form, lead);
      if (!lead.plan.datum) { toast('Vul eerst een afgesproken datum in.', 'err'); return; }
      $('#leadDialog').close();
      return busy('Naar Teams-agenda sturen…', async () => {
        if (lead.plan.status === 'Nieuw' || lead.plan.status === 'Datum voorgesteld') lead.plan.status = 'Bevestigd';
        await saveLead(lead); await pushLead(lead);
        toast(`${lead.label} staat in de Teams-agenda.`);
      });
    }
    case 'export': return busy('Excel maken…', () => state.backend.exportXlsx(state.leads));
    case 'reset-local':
      if (!confirm('Alle lokale data in deze browser wissen?')) return;
      state.backend.reset(); localStorage.removeItem('blikopener.local.imported'); location.reload(); return;
    default:
  }
});

function applyDraft(lead, d, mail) {
  for (const k of DRAFT_FIELDS) if (d[k] !== undefined && d[k] !== '') lead.fields[k] = d[k];
  if (!lead.fields.blikopenerLead) lead.fields.blikopenerLead = 'ja';
  lead.plan = {
    ...lead.plan,
    status: lead.plan.status && lead.plan.status !== 'Nieuw' ? lead.plan.status : (d.gevraagdeData?.length ? 'Datum voorgesteld' : 'Nieuw'),
    soort: d.soort || lead.plan.soort,
    samenvatting: d.samenvatting || lead.plan.samenvatting,
    gevraagdeData: requestedToString(d.gevraagdeData) || lead.plan.gevraagdeData,
    locatie: d.locatie || lead.plan.locatie,
    mailId: mail?.id || lead.plan.mailId,
  };
}

document.addEventListener('submit', async (e) => {
  e.preventDefault();
  const form = e.target;
  if (form.id === 'settingsForm') {
    const fd = new FormData(form);
    const s = { ...DEFAULTS, ...state.settings };
    for (const k of Object.keys(DEFAULTS)) if (fd.has(k)) s[k] = String(fd.get(k)).trim();
    s.onlineMeeting = fd.has('onlineMeeting');
    if (!s.tenantId) s.tenantId = 'organizations';
    saveSettings(s);
    toast('Instellingen bewaard.');
    setTimeout(() => location.reload(), 600);
    return;
  }
  if (form.id === 'draftForm') {
    const fd = new FormData(form);
    const targetLabel = fd.get('targetLead');
    const lead = targetLabel ? state.leads.find((l) => l.label === targetLabel) : nextEmptyLead();
    if (!lead) { toast('Geen lege rij meer in het Excel.', 'err'); return; }
    const d = {};
    for (const k of DRAFT_FIELDS) d[k] = String(fd.get(k) ?? '').trim();
    d.soort = fd.get('plan.soort'); d.samenvatting = fd.get('plan.samenvatting'); d.locatie = fd.get('plan.locatie');
    const reqStr = String(fd.get('plan.gevraagdeData') || '');
    applyDraft(lead, d, state.selectedMail);
    lead.plan.gevraagdeData = reqStr;
    if (reqStr && lead.plan.status === 'Nieuw') lead.plan.status = 'Datum voorgesteld';
    const aantal = String(fd.get('plan.aantal') || '');
    if (aantal && !lead.fields.opmerkingVraag.includes(aantal)) lead.fields.opmerkingVraag = [lead.fields.opmerkingVraag, `Aantal deelnemers: ${aantal}`].filter(Boolean).join(' · ');
    await busy('Opslaan in Excel…', async () => {
      await saveLead(lead);
      state.draft = null;
      toast(`Opgeslagen als ${lead.label} (rij ${lead.row}).`);
    });
    return;
  }
  if (form.id === 'leadForm') {
    const lead = state.leads.find((l) => l.label === form.dataset.label);
    if (e.submitter?.value === 'cancel') { $('#leadDialog').close(); return; }
    readForm(form, lead);
    $('#leadDialog').close();
    await busy('Opslaan in Excel…', async () => {
      await saveLead(lead);
      // keep an existing Teams event in sync
      if (lead.plan.eventId && lead.plan.datum) await pushLead(lead);
      toast(`${lead.label} opgeslagen.`);
    });
  }
});

document.addEventListener('input', (e) => {
  if (e.target.closest?.('.field')) markField(e.target);
  if (e.target.classList?.contains('grow')) fitHeight(e.target);
  if (e.target.id === 'pasteBody') state.paste = e.target.value;
  const ac = e.target.closest?.('.assist');
  if (ac) { clearTimeout(ac._t); ac._t = setTimeout(() => refreshAssist(ac), 350); }
  if (e.target.id === 'excelQ') { state.excel.q = e.target.value; const pos = e.target.selectionStart; render(); const q = $('#excelQ'); q.focus(); q.setSelectionRange(pos, pos); }
  if (e.target.classList?.contains('dates-input')) e.target.closest('label').querySelector('.chips').innerHTML = dateChips(e.target.value);
  if (e.target.id === 'q') { state.filter.q = e.target.value; const pos = e.target.selectionStart; render(); const q = $('#q'); q.focus(); q.setSelectionRange(pos, pos); }
});
document.addEventListener('change', async (e) => {
  if (e.target.closest?.('.field')) markField(e.target);
  if (e.target.dataset?.cell) cellChanged(e.target);
  if (e.target.closest?.('.assist')) refreshAssist(e.target.closest('.assist'));
  if (e.target.id === 'excelPeriod') { state.excel.period = e.target.value; render(); }
  if (e.target.id === 'excelMissing') { state.excel.onlyMissing = e.target.checked; render(); }
  if (e.target.id === 'statusFilter') { state.filter.status = e.target.value; render(); }
  if (e.target.id === 'importFile' && e.target.files[0]) {
    const file = e.target.files[0];
    await busy('Excel importeren…', async () => {
      const b = new LocalBackend();
      state.leads = await b.importXlsx(file);
      state.backend = b; state.demo = false;
      localStorage.setItem('blikopener.local.imported', '1');
      toast(`${activeLeads().length} leads geïmporteerd.`);
    });
  }
});

boot();
