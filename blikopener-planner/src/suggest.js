// "Redenering": while you fill in a lead, the app checks the fields and proposes better values,
// always with the reason. Rule-based (works without API key); Claude can rewrite free-text fields.
import { FIELD_BY_KEY } from './columns.js';
import { soortFrom, doelgroepFrom, themaFrom, verwachtingFrom, termijnFrom, smartCheck } from './classify.js';

const t = (v) => String(v ?? '').trim();
const fmt = (iso) => { const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? `${m[3]}/${m[2]}/${m[1]}` : iso; };
const isoDates = (s) => [...String(s || '').matchAll(/(\d{1,2})\/(\d{1,2})\/(\d{4})/g)].map((m) => `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`);

const DOEL = {
  'Professionalisering particuliere gebruikers': 'de deelnemers nieuwe kennis en vaardigheden laten opdoen',
  'Ontwikkeling nieuw product, proces of dienst': 'een nieuw product, proces of dienst ontwikkelen',
  'Verbetering bestaand proces, product of dienst': 'een bestaand proces, product of dienst verbeteren',
  'Professionalisering medewerkers Account': 'de eigen medewerkers professionaliseren',
  'Gelijke kansen': 'gelijke kansen bevorderen',
  'Werven personeel': 'nieuw personeel werven',
  'Verkoop neemt toe': 'de verkoop laten toenemen',
  'Werkdruk medewerkers vermindert': 'de werkdruk van medewerkers verminderen',
  'Beter bereik particuliere gebruikers': 'particuliere gebruikers beter bereiken',
  'Beter bereik professionele klanten': 'professionele klanten beter bereiken',
  'Productiviteit neemt toe': 'de productiviteit verhogen',
  'Behoud Tewerkstelling': 'tewerkstelling behouden',
  'Verbeterde behoeftebeantwoording particuliere klanten': 'beter inspelen op de noden van particuliere klanten',
};

/** Build a SMART formulation of "De concrete vraag" from everything that is known about the lead. */
export function smartProposal(v) {
  const p = v.plan || {};
  const text = [v.vraag, v.opmerkingVraag, p.samenvatting].filter(Boolean).join(' ');
  const org = t(v.organisatie) || [v.voornaam, v.achternaam].map(t).filter(Boolean).join(' ') || 'De aanvrager';
  const soort = (p.soort && p.soort !== 'Andere' ? p.soort : soortFrom(text).value || 'samenwerking').toLowerCase();
  const onderwerp = text.match(/\b(?:rond|over|rond het thema)\s+([^.,;:()]{3,40}?)(?=[.,;:()]|\s+(?:voor|op|met|in|bij|te|en)\b|$)/i)?.[1]
    || text.match(/\b(?:workshop|sessie|rondleiding|traject)\s+([A-Z][\w-]*(?:\s+[A-Z][\w-]*)*)/)?.[1]
    || text.match(/\bworkshop\s+([a-z][\w-]+(?:\s+[a-z][\w-]+)?)\s+(?:boeken|volgen|voor|op|in|aanvragen)\b/)?.[1] || '';
  const aantalM = text.match(/(\d{1,4})\s*(leerlingen|deelnemers|studenten|personen|medewerkers|mensen|jongeren|kinderen)/i);
  const aantal = aantalM ? `${aantalM[1]} ${aantalM[2].toLowerCase()}` : t(p.aantal) ? `${t(p.aantal)} deelnemers` : '';
  const groep = text.match(/(\d+\s*(?:ste|de|e)\s+(?:jaar|graad|middelbaar|leerjaar)[^.,;()]{0,25})/i)?.[1]?.trim() || '';
  const doel = DOEL[v.verwachting] || (t(v.verwachting) ? t(v.verwachting).toLowerCase() : '')
    || text.match(/\bom\s+([^.]{5,80}?\s+te\s+\w+)/i)?.[0] || '';
  const waar = t(p.locatie) || text.match(/(op (?:de |jullie )?campus[^.,;]*|bij jullie[^.,;]*|op (?:onze |de )?school|online|bij ons[^.,;]*)/i)?.[1] || '';
  const uren = p.start && p.eind ? (() => { const [a, b] = [p.start, p.eind].map((x) => x.split(':').map(Number)); const h = (b[0] * 60 + b[1] - a[0] * 60 - a[1]) / 60; return h > 0 ? `${String(h).replace('.', ',')} uur (${p.start}–${p.eind})` : ''; })()
    : text.match(/(\d{1,2})[u:h](\d{2})?\s*(?:tot|-|–)\s*(\d{1,2})[u:h](\d{2})?/) ? `${text.match(/\d{1,2}[u:h]\d{0,2}\s*(?:tot|-|–)\s*\d{1,2}[u:h]\d{0,2}/)[0]}` : '';
  const wanneer = p.datum ? `${fmt(p.datum)}${p.start ? ` om ${p.start}` : ''} (afgesproken)`
    : t(p.gevraagdeData) ? `voorkeur ${p.gevraagdeData}`
    : t(v.termijn) ? `binnen ${v.termijn}` : '';

  const zinnen = [
    `${org} vraagt een ${soort}${onderwerp ? ` rond ${onderwerp}` : ''}${aantal ? ` voor ${aantal}` : ''}${groep ? ` (${groep})` : ''}.`,
    doel ? `Doel: ${doel.replace(/\.$/, '')}.` : '',
    waar || uren ? `Waar en hoe: ${[waar, uren].filter(Boolean).join(', ')}.` : '',
    wanneer ? `Wanneer: ${wanneer}.` : '',
  ].filter(Boolean);
  const missing = [
    !onderwerp && 'het onderwerp', !aantal && 'het aantal deelnemers', !doel && 'het doel (waarom?)',
    !waar && 'de locatie', !wanneer && 'de timing',
  ].filter(Boolean);
  const text2 = zinnen.join(' ');
  return { text: text2, missing, checks: smartCheck(text2) };
}

// Belgian VAT number: BE0 + 9 digits, last two = 97 - (first 8 mod 97)
function vatOk(v) {
  const d = String(v).replace(/\D/g, '').replace(/^(\d{9})$/, '0$1');
  if (d.length !== 10) return null;
  return 97 - (Number(d.slice(0, 8)) % 97) === Number(d.slice(8));
}

const FOLLOW_UPS = [
  ['intake', ['datumIntake'], 'Intakegesprek'],
  ['advies', ['soortAdvies', 'adviesBeschrijving', 'datumAdvies'], 'Advies'],
  ['extern', ['externOrg', 'externContact', 'externWaarom', 'datumExtern'], 'Externe doorverwijzing'],
  ['afgehandeld', ['typeSamenwerking', 'datumAfsluiting'], 'Contact is afgehandeld'],
  ['intern', ['kennisgroep', 'internContact', 'internWaarom', 'datumIntern'], 'Interne doorverwijzing'],
];

/**
 * Suggestions for one lead.
 * @returns {{key, value?, reason, kind: 'voorstel'|'let-op'}[]}
 */
export function suggestionsFor(v) {
  const out = [];
  const p = v.plan || {};
  const ctx = [v.organisatie, v.vraag, v.opmerkingVraag, p.samenvatting, p.soort].filter(Boolean).join(' ');
  const propose = (key, res, onlyIfEmpty = true) => {
    if (!res?.value || res.value === v[key]) return;
    if (onlyIfEmpty && t(v[key])) return;
    out.push({ key, value: res.value, reason: res.reason, kind: 'voorstel' });
  };

  // De concrete vraag: SMART
  const checks = smartCheck(v.vraag);
  const missingLetters = checks.filter((c) => !c.ok);
  if (t(v.vraag) || t(v.organisatie)) {
    if (missingLetters.length) {
      const sp = smartProposal(v);
      if (sp.text && sp.text !== t(v.vraag)) {
        out.push({
          key: 'vraag', value: sp.text, kind: 'voorstel', smart: true,
          reason: `Nog niet SMART: ${missingLetters.map((c) => `${c.name} (${c.hint})`).join(', ')}. Dit voorstel combineert de ingevulde gegevens.${sp.missing.length ? ` Vraag nog na bij de aanvrager: ${sp.missing.join(', ')}.` : ''}`,
        });
      }
    }
  }
  // list columns from the content of the question
  propose('doelgroep', doelgroepFrom(`${v.organisatie} ${ctx}`));
  propose('thema', themaFrom(ctx));
  propose('verwachting', verwachtingFrom(ctx));
  propose('termijn', termijnFrom(ctx, [p.datum, ...isoDates(p.gevraagdeData)].filter(Boolean), v.datumContact));
  if (!t(v.land) && (/^\d{4}$/.test(t(v.postcode)) || /^(\+32|0032|0)/.test(t(v.telefoon).replace(/\s/g, '')) || /\.be$/i.test(t(v.email)))) {
    out.push({ key: 'land', value: 'België', reason: 'Belgische postcode, telefoonnummer of .be-adres', kind: 'voorstel' });
  }
  if (!t(v.vanWie) && (t(v.voornaam) || t(v.email))) {
    out.push({ key: 'vanWie', value: [`${t(v.voornaam)} ${t(v.achternaam)}`.trim(), t(v.email), t(v.organisatie)].filter(Boolean).join(', '), reason: 'samengesteld uit naam, e-mail en organisatie van de aanvrager', kind: 'voorstel' });
  }
  if (!t(v.blikopenerLead) && t(v.vraag)) out.push({ key: 'blikopenerLead', value: 'ja', reason: 'er is een concrete vraag naar Blikopener', kind: 'voorstel' });

  // BTW-nummer: format + checksum
  if (t(v.btw)) {
    const digits = t(v.btw).replace(/\D/g, '').replace(/^(\d{9})$/, '0$1');
    const nice = digits.length === 10 ? `BE${digits.slice(0, 4)}.${digits.slice(4, 7)}.${digits.slice(7)}` : '';
    if (nice && nice !== t(v.btw)) out.push({ key: 'btw', value: nice, reason: 'zelfde nummer in het formaat van het Excel (BE0000.000.000)', kind: 'voorstel' });
    const ok = vatOk(v.btw);
    if (ok === false) out.push({ key: 'btw', reason: 'De controlecijfers van dit btw-nummer kloppen niet. Controleer het nummer (bv. in de KBO).', kind: 'let-op' });
    if (ok === null) out.push({ key: 'btw', reason: 'Een Belgisch btw-nummer heeft 10 cijfers (BE0000.000.000).', kind: 'let-op' });
  }
  if (t(v.email) && !/^[\w.+'-]+@[\w-]+(\.[\w-]+)+$/.test(t(v.email))) out.push({ key: 'email', reason: 'Dit lijkt geen geldig e-mailadres.', kind: 'let-op' });
  if (t(v.postcode) && !/^\d{4}$/.test(t(v.postcode)) && (!t(v.land) || /belgi/i.test(v.land))) out.push({ key: 'postcode', reason: 'Een Belgische postcode heeft 4 cijfers.', kind: 'let-op' });
  if (!t(v.contactHogeschool)) out.push({ key: 'contactHogeschool', reason: 'Verplicht: wie bij The Enterprise / Howest volgt deze lead op?', kind: 'let-op' });

  // follow-up steps: ja/nee must match the details ("Verplichte velden indien ja geantwoord")
  for (const [flag, deps, label] of FOLLOW_UPS) {
    const filledDeps = deps.filter((k) => t(v[k]));
    if (t(v[flag]) !== 'ja' && filledDeps.length) {
      out.push({ key: flag, value: 'ja', reason: `${FIELD_BY_KEY[filledDeps[0]].label} is ingevuld, dus “${label}” heeft plaatsgevonden`, kind: 'voorstel' });
    }
    if (t(v[flag]) === 'ja') {
      for (const k of deps.filter((d) => !t(v[d]))) out.push({ key: k, reason: `Verplicht omdat “${label}” op ja staat.`, kind: 'let-op' });
    }
  }
  return out;
}

/** Fields that Claude can rewrite (free text). */
export const IMPROVABLE = new Set(['vraag', 'opmerkingOorsprong', 'opmerkingVraag', 'adviesBeschrijving', 'externWaarom', 'opmerkingSamenwerking', 'internWaarom']);
