// Rule-based classifiers for the Excel list columns. Each returns { value, reason } so the app can
// show WHY it proposes something ("redenering"), both when reading a mail and while you type.

const hit = (re, text) => (String(text || '').match(re) || [])[0];
const r = (value, reason) => ({ value, reason: value ? reason : '' });

export function soortFrom(text) {
  let w;
  if ((w = hit(/workshop|atelier|sessie|\bles\b|lessen/i, text))) return r('Workshop', `het woord “${w}”`);
  if ((w = hit(/rondleiding|bezoek|tour\b/i, text))) return r('Rondleiding', `het woord “${w}”`);
  if ((w = hit(/advies|feedback|expertise/i, text))) return r('Advies', `het woord “${w}”`);
  if ((w = hit(/event|beurs|hackathon|evenement|conferentie|lezing/i, text))) return r('Event', `het woord “${w}”`);
  if ((w = hit(/samenwerk|partner|project|traject|opdracht|onderzoek/i, text))) return r('Samenwerking', `het woord “${w}”`);
  return r('', '');
}

export function doelgroepFrom(text) {
  const rules = [
    ['Gesubsidieerd onderwijs', /school|atheneum|lyceum|college|instituut|leerling|klas\b|klassen|leerkracht|onderwijs/i, 'het gaat om een school of leerlingen'],
    ['kennisinstelling', /universiteit|hogeschool|kenniscentrum|onderzoeksinstelling/i, 'de aanvrager is een kennisinstelling'],
    ['Overheid', /\bstad\b|gemeente|provincie|overheid|ministerie|ocmw|\bcpas\b/i, 'de aanvrager is een overheid'],
    ['Social profit', /\bvzw\b|v\.z\.w|vereniging|jeugdhuis|jeugdcentrum|youth cent|buurtwerk|welzijnsorganisatie|\bngo\b/i, 'de aanvrager is een vzw / social-profitorganisatie'],
    ['Onderneming', /\b(bv|nv|bvba|srl|cvba|kmo|bedrijf|onderneming|firma|start-?up)\b/i, 'de aanvrager is een bedrijf'],
    ['intermediaire organisaties', /intermediair|federatie|kamer van koophandel|\bvoka\b|\bunizo\b|sectororganisatie/i, 'de aanvrager is een intermediaire organisatie'],
    ['Particulieren', /\bals (ouder|particulier|burger)\b/i, 'de aanvrager is een particulier'],
  ];
  for (const [value, re, why] of rules) { const w = hit(re, text); if (w) return r(value, `${why} (“${w}”)`); }
  return r('', '');
}

const THEMES = [
  ['onderwijs en leren', /onderwijs|leerling|school|\bklas|leren|lessen|\bstem\b|opleiding|didacti/gi],
  ['technologie en productie', /technolog|digitaal|\bai\b|artificial|robot|\b3d\b|prototyp|productie|software|\bapp\b|maker|elektronica|programmer|coding/gi],
  ['energie en milieu', /energie|circulair|duurza|milieu|klimaat|afval|recycl|biodiversiteit|natuur|biotopia/gi],
  ['zorg en preventie', /\bzorg|gezondheid|preventie|ziekenhuis|patiënt|welbevinden|mentaal/gi],
  ['cultuur en creatieve industrie', /cultuur|kunst|design|ontwerp|creati|muziek|\bfilm|\bgame|media|fotografie/gi],
  ['ondernemerschap en bedrijfsvoering', /ondernem|startup|start-up|business|marketing|verkoop|bedrijfsvoering|strategie|innovatie/gi],
  ['transport en mobiliteit', /mobiliteit|transport|fiets|logistiek|verkeer/gi],
  ['maatschappij en welzijn', /maatschappij|welzijn|buurt|jongeren|inclusie|armoede|samenleving|vrijwillig/gi],
];
export function themaFrom(text) {
  const scored = THEMES.map(([t, re]) => [t, [...new Set((String(text || '').match(re) || []).map((x) => x.toLowerCase()))]])
    .map(([t, words]) => [t, words]).sort((a, b) => b[1].length - a[1].length);
  const [t, words] = scored[0];
  return words.length ? r(t, `meeste trefwoorden voor dit thema: ${words.slice(0, 4).map((w) => `“${w}”`).join(', ')}`) : r('', '');
}

export function verwachtingFrom(text) {
  const rules = [
    ['Werven personeel', /werven|rekrut|vacature|personeel aantrekken/i],
    ['Professionalisering medewerkers Account', /(medewerkers|personeel|team).{0,40}(opleid|bijscholen|professionali|vorming|leren)|opleid.{0,40}(medewerkers|personeel)/i],
    ['Ontwikkeling nieuw product, proces of dienst', /nieuw(e)? (product|dienst|proces|concept|app)|ontwikkel|prototyp/i],
    ['Verbetering bestaand proces, product of dienst', /verbeter|optimali|efficiënt|herwerk/i],
    ['Verkoop neemt toe', /verkoop|omzet|klanten winnen/i],
    ['Werkdruk medewerkers vermindert', /werkdruk|tijdswinst/i],
    ['Gelijke kansen', /gelijke kansen|kansarm|kwetsba|inclusie|diversiteit/i],
    ['Professionalisering particuliere gebruikers', /leerling|jongeren|cursist|particulier|bewoners|burgers|deelnemers/i],
  ];
  for (const [value, re] of rules) { const w = hit(re, text); if (w) return r(value, `de vraag spreekt over “${w}”`); }
  return r('', '');
}

/** termijn from explicit wording ("komende 6 maanden") or from the last requested date. */
export function termijnFrom(text, dates = [], contactIso = '') {
  let months = null; let why = '';
  const m = String(text || '').match(/(\d{1,2})\s*maanden|(\d)\s*jaar/i);
  if (m) { months = m[1] ? +m[1] : +m[2] * 12; why = `de mail vermeldt “${m[0]}”`; }
  else if (dates.length) {
    const last = [...dates].sort().pop();
    const from = contactIso ? new Date(contactIso) : new Date();
    months = (new Date(last) - from) / (30.4 * 86400000);
    why = `de laatste gevraagde datum (${last.split('-').reverse().join('/')}) ligt ±${Math.max(0, Math.round(months))} maand(en) na het eerste contact`;
  }
  if (months === null) return r('', '');
  const v = months <= 3 ? '3 maanden' : months <= 6 ? '6 maanden' : months <= 12 ? '12 maanden' : months <= 24 ? '24 maanden' : '36 maanden';
  return r(v, why);
}

export function oorsprongFrom(text, { phoneByColleague = false, requesterText = text } = {}) {
  let w;
  if ((w = hit(/contactformulier|webformulier|via (de|onze) website/i, text))) return r('Rechtstreeks: Contactformulier', `“${w}”`);
  if (phoneByColleague) return r('Rechtstreeks: Telefonisch', 'een collega noteerde een telefoongesprek');
  if ((w = hit(/vhlora/i, text))) return r('Onrechtstreeks: VHLORA', `“${w}”`);
  if ((w = hit(/doorverwezen|verwees (me|ons)|aangeraden door|tip van/i, requesterText))) return r('Onrechtstreeks: Doorverwijzing', `de aanvrager schrijft “${w}”`);
  if ((w = hit(/beurs|netwerkevent|netwerkmoment|ontmoet(en|ing) op/i, requesterText))) return r('Rechtstreeks: Netwerkevent', `“${w}”`);
  if ((w = hit(/linkedin|instagram|facebook|sociale media/i, requesterText))) return r('Rechtstreeks: Sociale media', `“${w}”`);
  return r('Rechtstreeks: Email', 'de aanvraag kwam binnen per e-mail');
}

/* ---------------------------------------------------------------- SMART */
export const SMART = [
  ['S', 'Specifiek', 'wie vraagt wat?', (t) => /\b(workshop|samenwerk|advies|rondleiding|traject|opleiding|project|sessie|lessen?|begeleiding|coaching|bezoek|onderzoek|hackathon|event)/i.test(t) && /[A-Z][a-z]|school|leerling|medewerker|bedrijf|vzw|organisatie|jongeren|studenten|klas/i.test(t)],
  ['M', 'Meetbaar', 'hoeveel? (deelnemers, sessies, uren)', (t) => /\d+\s*(leerlingen|deelnemers|personen|studenten|medewerkers|klassen|groepen|sessies|uur|uren|dagen|jongeren|mensen)|\baantal\b/i.test(t)],
  ['A', 'Acceptabel', 'waarom / welk doel?', (t) => /\b(om\s+\w+|zodat|doel|met als doel|willen leren|kennismaken|ontdekken|inspireren|ervaren|leren)\b/i.test(t)],
  ['R', 'Realistisch', 'waar en hoe? (locatie, duur, vorm)', (t) => /campus|op school|bij ons|bij jullie|online|locatie|the enterprise|\bin [A-Z]\w+|\d+\s*(u\b|uur|uren|dag|dagen)|voormiddag|namiddag|halve dag|hele dag/i.test(t)],
  ['T', 'Tijdsgebonden', 'wanneer? (datum, periode)', (t) => /\d{1,2}[/.-]\d{1,2}|\b\d{1,2}\s+(januari|februari|maart|april|mei|juni|juli|augustus|september|oktober|november|december)|week van|semester|trimester|maanden|\b20\d{2}\b|voor de (zomer|kerst|paasvakantie)|tegen\s|uiterlijk/i.test(t)],
];
export const smartCheck = (text) => SMART.map(([letter, name, hint, test]) => ({ letter, name, hint, ok: test(String(text || '')) }));
