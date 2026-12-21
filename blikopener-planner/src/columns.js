// Mapping of the "Leads registreren" sheet in 2026_BLIKOPENER_vanaf_15.9.26.xlsx.
// Row 9 holds the headers, row 10 is empty, leads live in rows 11..102, column A holds the "Lead n" label.

export const SHEET_LEADS = 'Leads registreren';
export const SHEET_PLANNING = 'Planning (app)';
export const HEADER_ROW = 9;
export const FIRST_ROW = 11;
export const LAST_ROW = 102;

export const LISTS = {
  oorsprong: [
    'Rechtstreeks: Andere', 'Rechtstreeks: Contactformulier', 'Rechtstreeks: Email',
    'Rechtstreeks: Netwerkevent', 'Rechtstreeks: Sociale media', 'Rechtstreeks: Telefonisch',
    'Rechstreeks: Uit samenwerking', 'Onrechtstreeks: Doorverwijzing', 'Onrechtstreeks: VHLORA',
  ],
  janee: ['ja', 'nee'],
  doelgroep: ['Gesubsidieerd onderwijs', 'intermediaire organisaties', 'kennisinstelling', 'Onderneming', 'Overheid', 'Particulieren', 'Social profit'],
  termijn: ['3 maanden', '6 maanden', '12 maanden', '24 maanden', '36 maanden', 'Onbepaald'],
  verwachting: [
    'Andere verwachting', 'Behoud Tewerkstelling', 'Beter bereik particuliere gebruikers', 'Beter bereik professionele klanten',
    'Gelijke kansen', 'Ontwikkeling nieuw product, proces of dienst', 'Productiviteit neemt toe',
    'Professionalisering medewerkers Account', 'Professionalisering particuliere gebruikers',
    'Verbeterde behoeftebeantwoording particuliere klanten', 'Verbetering bestaand proces, product of dienst',
    'Verkoop neemt toe', 'Werkdruk medewerkers vermindert', 'Werven personeel',
  ],
  thema: [
    'cultuur en creatieve industrie', 'energie en milieu', 'maatschappij en welzijn', 'ondernemerschap en bedrijfsvoering',
    'onderwijs en leren', 'technologie en productie', 'transport en mobiliteit', 'zorg en preventie',
  ],
  advies: ["Advies geleverd 'on the shelf'", 'Advies geleverd na grondige analyse van max 4 uren'],
  samenwerking: [
    'Andere vorm van samenwerking', 'Contractonderwijs- een navorming op maat van de werkveldpartner',
    "Contractopdracht adviesverlening/consultancy over inhoudelijke thema's", 'Contractopdracht ontwikkeling of onderzoek',
    'Doorverwijzing', 'Participatie aan advies/gebruiksraad van een gesubsidieerd project', 'Participeert aan navorming',
    'Partner in een gesubsidieerd project (collectief O&O)', 'Samenwerking met studenten', 'Voldoende inhoudelijk advies gegeven',
  ],
};

// key, column letter, label, type (text|date|list|long), list name, required
const C = (key, col, label, type = 'text', list = null, req = false) => ({ key, col, label, type, list, req });

export const SECTIONS = [
  { title: 'Info bedrijf / organisatie', color: '#D9F2D0', band: 'Intro', fields: [
    C('organisatie', 'B', 'Bedrijf / organisatie', 'text', null, true),
    C('btw', 'C', 'BTW-nummer (BE0000.000.000)', 'text', null, true),
    C('straat', 'D', 'Straat en huisnummer', 'text', null, true),
    C('postcode', 'E', 'Postcode', 'text', null, true),
    C('stad', 'F', 'Stad / gemeente', 'text', null, true),
    C('land', 'G', 'Land', 'text', null, true),
    C('voornaam', 'H', 'Voornaam contactpersoon', 'text', null, true),
    C('achternaam', 'I', 'Achternaam contactpersoon', 'text', null, true),
    C('email', 'J', 'E-mailadres', 'text', null, true),
    C('telefoon', 'K', 'Telefoonnummer'),
  ]},
  { title: 'Oorsprong lead', color: '#CAEEFB', band: 'Intro', fields: [
    C('oorsprong', 'L', 'Hoe? Type en subtype', 'list', 'oorsprong'),
    C('datumContact', 'M', 'Datum contact', 'date', null, true),
    C('vanWie', 'N', 'Van wie? (naam, e-mail, organisatie)'),
    C('opmerkingOorsprong', 'O', 'Open opmerking', 'long'),
  ]},
  { title: 'Contactpersoon binnen de hogeschool', color: '#FBE3D6', band: 'Intro', fields: [
    C('contactHogeschool', 'P', 'Contactpersoon binnen de hogeschool', 'text', null, true),
    C('blikopenerLead', 'Q', 'Blikopener lead?', 'list', 'janee', true),
  ]},
  { title: 'Vraag', color: '#F2CFEE', band: 'Vraag', fields: [
    C('intake', 'R', 'Intakegesprek heeft plaatsgevonden', 'list', 'janee', true),
    C('vraag', 'S', 'De concrete vraag of idee (SMART)', 'long', null, true),
    C('datumIntake', 'T', 'Datum afsluiting intake', 'date', null, true),
  ]},
  { title: 'Welke doelgroep heeft hier baat bij?', color: '#DCEAF7', band: 'Vraag', fields: [
    C('doelgroep', 'U', 'Doelgroep type', 'list', 'doelgroep'),
    C('termijn', 'V', 'Termijn implementatie', 'list', 'termijn'),
  ]},
  { title: 'Doelstellingen', color: '#C2F1C8', band: 'Vraag', fields: [
    C('verwachting', 'W', 'Verwachtingen resultaten', 'list', 'verwachting', true),
    C('thema', 'X', 'Blikopener thema', 'list', 'thema', true),
    C('opmerkingVraag', 'Y', 'Open opmerking', 'long'),
  ]},
  { title: 'Advies', color: '#FBE3D6', band: 'Vervolgstappen', fields: [
    C('advies', 'Z', 'Advies heeft plaatsgevonden', 'list', 'janee', true),
    C('soortAdvies', 'AA', 'Soort advies', 'list', 'advies'),
    C('adviesBeschrijving', 'AB', 'Korte beschrijving advies', 'long'),
    C('datumAdvies', 'AC', 'Datum afsluiting advies', 'date'),
  ]},
  { title: 'Externe doorverwijzing', color: '#F2CFEE', band: 'Vervolgstappen', fields: [
    C('extern', 'AD', 'Externe doorverwijzing heeft plaatsgevonden', 'list', 'janee', true),
    C('externOrg', 'AE', 'Naam bedrijf/organisatie (naam, adres, btw)'),
    C('externContact', 'AF', 'Contactpersoon (naam en e-mail)'),
    C('externWaarom', 'AG', 'Waarom doorverwijzen', 'long'),
    C('datumExtern', 'AH', 'Datum afsluiting externe doorverwijzing', 'date'),
  ]},
  { title: 'Samenwerking met de hogeschool', color: '#DCEAF7', band: 'Vervolgstappen', fields: [
    C('afgehandeld', 'AI', 'Contact is afgehandeld', 'list', 'janee', true),
    C('typeSamenwerking', 'AJ', 'Type', 'list', 'samenwerking'),
    C('datumAfsluiting', 'AK', 'Datum afsluiting lead', 'date'),
    C('opmerkingSamenwerking', 'AL', 'Open opmerkingen', 'long'),
  ]},
  { title: 'Interne doorverwijzing', color: '#FBE3D6', band: 'Vervolgstappen', fields: [
    C('intern', 'AM', 'Interne doorverwijzing heeft plaatsgevonden', 'list', 'janee', true),
    C('kennisgroep', 'AN', 'Kennisgroepen (Howest onderzoeksgroep)'),
    C('internContact', 'AO', 'Contactpersoon interne doorverwijzing'),
    C('internWaarom', 'AP', 'Waarom doorverwijzen naar deze collega', 'long'),
    C('datumIntern', 'AQ', 'Datum afsluiting interne doorverwijzing', 'date'),
  ]},
];

export const FIELDS = SECTIONS.flatMap((s) => s.fields.map((f) => Object.assign(f, { section: s.title, color: s.color })));
// colour used for cells that still need information (app + exported Excel)
export const MISSING_COLOR = '#FFBF75';

/** "Lead" period helpers: werkjaar = 15 September .. 14 September (as in 2026_BLIKOPENER_vanaf_15.9.26). */
export function periodsFor(isoDates) {
  const out = new Map();
  for (const iso of isoDates) {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) continue;
    const y = +m[1]; const md = +m[2] * 100 + +m[3];
    const wy = md >= 915 ? y : y - 1;
    out.set(`w${wy}`, { id: `w${wy}`, label: `Werkjaar ${wy}–${wy + 1} (vanaf 15/09/${wy})`, from: `${wy}-09-15`, to: `${wy + 1}-09-14`, sort: wy * 10 + 1 });
    out.set(`k${y}`, { id: `k${y}`, label: `Kalenderjaar ${y}`, from: `${y}-01-01`, to: `${y}-12-31`, sort: y * 10 });
  }
  return [...out.values()].sort((a, b) => b.sort - a.sort);
}
export const inPeriod = (iso, p) => !p || (Boolean(iso) && iso >= p.from && iso <= p.to);
export const FIELD_BY_KEY = Object.fromEntries(FIELDS.map((f) => [f.key, f]));

// Planning sheet (added by the app, the official sheet stays untouched)
export const PLAN_COLUMNS = [
  ['lead', 'Lead'], ['status', 'Status'], ['soort', 'Soort aanvraag'], ['gevraagdeData', 'Gevraagde data'],
  ['datum', 'Afgesproken datum'], ['start', 'Starttijd'], ['eind', 'Eindtijd'], ['locatie', 'Locatie'],
  ['deelnemers', 'Collega’s (e-mails, ; gescheiden)'], ['samenvatting', 'Samenvatting'], ['eventId', 'Teams-agenda ID'],
  ['mailId', 'Bron-mail ID'], ['bijgewerkt', 'Laatst bijgewerkt'],
];
export const STATUSES = ['Nieuw', 'In behandeling', 'Datum voorgesteld', 'Bevestigd', 'Afgerond', 'Geannuleerd'];

export function colToIndex(col) {
  let n = 0;
  for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1; // 0-based
}
export function indexToCol(i) {
  let s = '';
  i += 1;
  while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
  return s;
}

// Excel serial <-> ISO date (yyyy-mm-dd)
export function serialToIso(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'number') {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return d.toISOString().slice(0, 10);
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return s;
}
export function isoToSerial(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return iso || '';
  return Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 + 25569;
}
export function fmtDate(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : (iso || '');
}
