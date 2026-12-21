// Who is who in an e-mail: Howest / The Enterprise colleagues vs. the external requester.
//
// A colleague is anyone with an address on a staff domain (howest.be by default), the team
// mailbox, the signed-in user, or a name from the team list (Instellingen) or from the
// "Contactpersoon binnen de hogeschool" column of earlier leads. Names are compared loosely,
// so "Michiel Van de Casteele", "Vandecasteele Michiel" and "michiel.vandecasteele@…" match.

const EMAIL_RE = /[\w.+'-]+@[\w-]+(?:\.[\w-]+)+/;

export const normName = (s) => String(s || '').toLowerCase()
  .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .replace(/[^a-z]/g, '');

// "michiel.vandecasteele@howest.be" -> "Michiel Vandecasteele" (only for first.last style addresses)
export function nameFromEmail(email) {
  const local = String(email || '').split('@')[0];
  if (!/^[a-z]+([._-][a-z]+)+$/i.test(local)) return '';
  return local.split(/[._-]/).map((p) => p.charAt(0).toUpperCase() + p.slice(1).toLowerCase()).join(' ');
}

// "Jan Peeters <jan@x.be>", "jan@x.be", "Jan Peeters [mailto:jan@x.be]", "'Jan' <jan@x.be>"
export function parsePerson(raw) {
  const s = String(raw || '').trim();
  const email = (s.match(EMAIL_RE) || [''])[0].toLowerCase();
  let name = s.replace(/<[^>]*>|\[mailto:[^\]]*\]|\([^)]*@[^)]*\)/g, '').replace(EMAIL_RE, '')
    .replace(/["'“”]/g, '').replace(/\s+/g, ' ').trim().replace(/[,;:]$/, '');
  if (/^(namens|on behalf of)\b/i.test(name)) name = '';
  // "Achternaam, Voornaam" -> "Voornaam Achternaam"
  const comma = name.match(/^([^,]+),\s*([^,]+)$/);
  if (comma) name = `${comma[2]} ${comma[1]}`;
  if (!name && email) name = nameFromEmail(email);
  return { name, email };
}

export const parsePeople = (raw) => String(raw || '').split(/;|,(?=[^>]*(?:<|$))/).map(parsePerson).filter((p) => p.name || p.email);

/**
 * Build the staff matcher.
 * @param {object} o
 * @param {string[]} o.names   colleague names (team list + earlier leads)
 * @param {string[]} o.emails  colleague / team mailbox addresses
 * @param {string[]} o.domains staff e-mail domains, e.g. ['howest.be']
 */
export function makeStaff({ names = [], emails = [], domains = ['howest.be'] } = {}) {
  const nameSet = new Set();
  const surnames = new Map(); // surname -> count, to recognise "Michiel" + "Van de Casteele" written apart
  for (const n of names) {
    const parts = String(n).split(/\s+/).filter(Boolean);
    if (parts.length < 2) continue;
    nameSet.add(normName(n));
    // also "Achternaam Voornaam"
    nameSet.add(normName([...parts.slice(1), parts[0]].join(' ')));
  }
  const emailSet = new Set(emails.map((e) => String(e).toLowerCase().trim()).filter(Boolean));
  const doms = domains.map((d) => String(d).toLowerCase().trim().replace(/^@/, '')).filter(Boolean);
  const isStaffEmail = (e) => {
    const em = String(e || '').toLowerCase();
    if (!em) return false;
    if (emailSet.has(em)) return true;
    const dom = em.split('@')[1] || '';
    return doms.some((d) => dom === d || dom.endsWith('.' + d));
  };
  const isStaffName = (n) => Boolean(n) && nameSet.has(normName(n));
  return {
    isStaff: (p) => isStaffEmail(p.email) || isStaffName(p.name) || (p.email && isStaffName(nameFromEmail(p.email))),
    isStaffEmail,
    isStaffName,
    names: [...new Set(names.filter((n) => String(n).trim().split(/\s+/).length >= 2))],
    domains: doms,
    emails: [...emailSet],
  };
}

/* ---------- split a mail into its messages (forwards / replies) ---------- */
const HDR = {
  from: /^\s*\*?(van|from|de|afzender)\s*\*?\s*:\s*(.*)$/i,
  to: /^\s*\*?(aan|to|à|naar)\s*\*?\s*:\s*(.*)$/i,
  cc: /^\s*\*?(cc)\s*\*?\s*:\s*(.*)$/i,
  date: /^\s*\*?(datum|date|verzonden|sent|envoyé|gesendet)\s*\*?\s*:\s*(.*)$/i,
  subject: /^\s*\*?(onderwerp|subject|objet|betreff)\s*\*?\s*:\s*(.*)$/i,
};
// "Op ma 12 okt. 2026 om 10:02 schreef Jan Peeters <jan@x.be>:"  /  "On Mon, ... Jan <jan@x.be> wrote:"
const QUOTE_RE = /^\s*(?:op|on|le|am)\s.+?\s(?:schreef|wrote|a écrit|schrieb)\s*(.*?)\s*:?\s*$/i;

/**
 * @returns {{from:{name,email}, to:object[], cc:object[], date:string, subject:string, text:string}[]}
 * newest message first (as it appears in the mail), the original request last.
 */
export function splitMessages(mail) {
  const lines = String(mail.body || '').replace(/\r/g, '').split('\n').map((l) => l.replace(/^(>\s?)+/, ''));
  const msgs = [];
  let cur = {
    from: parsePerson(mail.from || ''),
    to: [...(mail.to || []).map(parsePerson)],
    cc: [...(mail.cc || []).map(parsePerson)],
    date: mail.received || '', subject: mail.subject || '', lines: [],
  };
  const push = () => { msgs.push({ ...cur, text: cur.lines.join('\n').trim() }); };
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const q = line.match(QUOTE_RE);
    if (q && (EMAIL_RE.test(line) || /schreef|wrote/i.test(line))) {
      push();
      cur = { from: parsePerson(q[1] || ''), to: [], cc: [], date: line.trim(), subject: '', lines: [] };
      continue;
    }
    const f = line.match(HDR.from);
    if (f) {
      // a header block starts: from + following header lines
      push();
      cur = { from: parsePerson(f[2]), to: [], cc: [], date: '', subject: '', lines: [] };
      while (i + 1 < lines.length) {
        const nx = lines[i + 1];
        let m;
        if ((m = nx.match(HDR.to))) cur.to = parsePeople(m[2]);
        else if ((m = nx.match(HDR.cc))) cur.cc = parsePeople(m[2]);
        else if ((m = nx.match(HDR.date))) cur.date = m[2].trim();
        else if ((m = nx.match(HDR.subject))) cur.subject = m[2].trim();
        else if (/^\s*$/.test(nx) && !cur.subject && !cur.date) { /* blank inside header */ }
        else break;
        i++;
      }
      continue;
    }
    if (/^-{2,}\s*(doorgestuurd bericht|forwarded message|original message|oorspronkelijk bericht)/i.test(line.trim())
        || /^_{5,}$/.test(line.trim())) continue;
    cur.lines.push(line);
  }
  push();
  // drop empty separators (e.g. the forwarder wrote nothing above the forward)
  return msgs.filter((m, i) => m.text || i === 0 || m.from.email || m.from.name);
}

/** Find requester and colleague(s) in a mail. */
export function analysePeople(mail, staff) {
  const msgs = splitMessages(mail);
  const all = [];
  for (const m of msgs) {
    if (m.from.name || m.from.email) all.push({ ...m.from, role: 'from', msg: m });
    for (const p of [...m.to, ...m.cc]) all.push({ ...p, role: 'to', msg: m });
  }
  const external = (p) => !staff.isStaff(p) && !/^(no-?reply|noreply)/i.test(p.email);
  // requester: sender of the OLDEST message that was written by someone external
  const extSenders = msgs.filter((m) => (m.from.email || m.from.name) && external(m.from));
  let requesterMsg = extSenders[extSenders.length - 1] || null;
  let requester = requesterMsg ? requesterMsg.from : null;
  // staff wrote first (e.g. we contacted them): the external recipient is the requester
  if (!requester) {
    const p = all.find((x) => x.role === 'to' && external(x));
    if (p) { requester = { name: p.name, email: p.email }; requesterMsg = null; }
  }
  // colleague handling it: the staff member who forwarded / answered most recently, else any staff recipient
  const staffSender = msgs.find((m) => staff.isStaff(m.from) && (m.from.name || m.from.email));
  const staffAny = staffSender ? staffSender.from : all.find((p) => staff.isStaff(p) && !staff.emails.includes(p.email));
  let colleague = staffAny && !staff.emails.includes(staffAny.email) ? staffAny : null;
  if (!colleague && staffAny) colleague = all.find((p) => staff.isStaff(p) && !staff.emails.includes(p.email)) || null;
  // colleague name: prefer the spelling from the team list
  if (colleague) {
    const known = staff.names.find((n) => normName(n) === normName(colleague.name) || normName(n) === normName(nameFromEmail(colleague.email)));
    colleague = { ...colleague, name: known || colleague.name || nameFromEmail(colleague.email) };
  }
  return { msgs, requester, requesterMsg, colleague };
}

const CLOSING_RE = /^(met )?(vriendelijke |hartelijke |beste )?(groet(en)?|mvg|vg|kind regards|best regards|regards|cheers|alvast bedankt)\b/i;

/** Signature part of a message: from the closing line or the sender's name near the end. */
export function signatureOf(msg) {
  const lines = msg.text.split('\n');
  const first = normName((msg.from.name || '').split(/\s+/)[0]);
  const full = normName(msg.from.name);
  let idx = -1;
  for (let i = lines.length - 1; i >= Math.max(0, lines.length - 12); i--) {
    const l = lines[i].trim(); const n = normName(l);
    if (CLOSING_RE.test(l) || (full && n.startsWith(full)) || (first && n === first)) { idx = i; break; }
  }
  return (idx >= 0 ? lines.slice(idx) : lines.slice(-4)).join('\n');
}

/** Signatures of the messages written by colleagues: their phone numbers / addresses are not the requester's. */
export function staffSignatures(msgs, staff) {
  return msgs.filter((m) => staff.isStaff(m.from)).map(signatureOf).join('\n');
}

/** Text of the messages written by colleagues (their signatures must not feed the requester's details). */
export function staffText(msgs, staff) {
  return msgs.filter((m) => staff.isStaff(m.from)).map((m) => m.text).join('\n');
}
