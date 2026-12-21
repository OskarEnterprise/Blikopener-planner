// Pushes a lead to the Teams/Outlook calendar via Microsoft Graph.
// Targets: own calendar, a shared mailbox calendar, or a Microsoft 365 group (Teams team) calendar.
import { graph } from './graph.js';
import { fmtDate } from './columns.js';

function target(settings) {
  if (settings.calendarTarget === 'shared' && settings.calendarId) return { path: `/users/${encodeURIComponent(settings.calendarId)}/events`, scopes: ['Calendars.ReadWrite.Shared'] };
  if (settings.calendarTarget === 'group' && settings.calendarId) return { path: `/groups/${settings.calendarId}/events`, scopes: ['Group.ReadWrite.All'] };
  return { path: '/me/events', scopes: ['Calendars.ReadWrite'] };
}

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

export function buildEvent(lead, settings) {
  const p = lead.plan; const f = lead.fields;
  const nextDay = (iso) => { const d = new Date(iso + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + 1); return d.toISOString().slice(0, 10); };
  const allDay = !p.start;
  const tz = 'Romance Standard Time'; // Brussels
  const attendees = [settings.defaultAttendees, p.deelnemers].join(';').split(/[;,\s]+/).filter((a) => a.includes('@'))
    .map((address) => ({ emailAddress: { address }, type: 'required' }));
  const ev = {
    subject: `Blikopener – ${p.soort || 'Aanvraag'}: ${f.organisatie || lead.label}`,
    body: {
      contentType: 'HTML',
      content: `<p><b>${esc(p.samenvatting || f.vraag)}</b></p>
<p>${esc(f.vraag)}</p>
<p>Contact: ${esc([f.voornaam, f.achternaam].join(' '))} ${f.email ? '– ' + esc(f.email) : ''} ${f.telefoon ? '– ' + esc(f.telefoon) : ''}<br>
Contactpersoon Howest: ${esc(f.contactHogeschool)}<br>
Excel: ${esc(lead.label)} (rij ${lead.row}) · status ${esc(p.status)} · datum ${fmtDate(p.datum)}</p>`,
    },
    start: { dateTime: `${p.datum}T${allDay ? '00:00' : p.start}:00`, timeZone: tz },
    end: { dateTime: allDay ? `${nextDay(p.datum)}T00:00:00` : `${p.datum}T${p.eind || p.start}:00`, timeZone: tz },
    isAllDay: allDay,
    location: { displayName: p.locatie || '' },
    categories: ['Blikopener'],
    attendees,
  };
  if (settings.onlineMeeting) { ev.isOnlineMeeting = true; ev.onlineMeetingProvider = 'teamsForBusiness'; }
  return ev;
}

export async function pushToCalendar(lead, settings, demo) {
  if (!lead.plan.datum) throw new Error(`${lead.label}: geen afgesproken datum.`);
  if (demo) return lead.plan.eventId || `demo-${Date.now()}`;
  const t = target(settings);
  const ev = buildEvent(lead, settings);
  if (lead.plan.eventId) {
    try {
      await graph(`${t.path}/${lead.plan.eventId}`, { method: 'PATCH', body: ev, scopes: t.scopes });
      return lead.plan.eventId;
    } catch (e) {
      if (!/\(404\)/.test(e.message)) throw e; // deleted in Outlook: create a new one
    }
  }
  const created = await graph(t.path, { method: 'POST', body: ev, scopes: t.scopes });
  return created.id;
}

/** Remove the lead's event from the calendar (no error if it was already deleted in Outlook/Teams). */
export async function removeFromCalendar(lead, settings, demo) {
  if (!lead.plan.eventId || demo || String(lead.plan.eventId).startsWith('demo-')) return;
  const t = target(settings);
  try {
    await graph(`${t.path}/${lead.plan.eventId}`, { method: 'DELETE', scopes: t.scopes });
  } catch (e) {
    if (!/\((404|410)\)/.test(e.message)) throw e;
  }
}
