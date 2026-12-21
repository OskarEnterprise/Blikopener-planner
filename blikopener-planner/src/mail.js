import { graph } from './graph.js';
import { isPersonalAddress, getMailAccount } from './auth.js';
import { demoMails } from './demo.js';

const WELL_KNOWN = ['inbox', 'archive', 'drafts', 'sentitems', 'deleteditems', 'junkemail'];

export async function listMails(settings, demo) {
  if (demo) return demoMails();
  // personal Outlook.com mailbox: its own sign-in, read as /me
  const personal = isPersonalAddress(settings.mailbox);
  if (personal && !getMailAccount()) return [];
  const shared = Boolean(settings.mailbox) && !personal;
  const scopes = [shared ? 'Mail.Read.Shared' : 'Mail.Read'];
  const account = personal ? 'mailbox' : 'work';
  const root = shared ? `/users/${encodeURIComponent(settings.mailbox)}` : '/me';
  let folder = (settings.mailFolder || 'Inbox').trim();
  if (!WELL_KNOWN.includes(folder.toLowerCase())) {
    const res = await graph(`${root}/mailFolders?$filter=displayName eq '${folder.replace(/'/g, "''")}'&$select=id`, { scopes, account });
    if (!res.value.length) throw new Error(`Map "${folder}" niet gevonden in ${settings.mailbox || 'je mailbox'}.`);
    folder = res.value[0].id;
  }
  const res = await graph(
    `${root}/mailFolders/${folder}/messages?$top=50&$orderby=receivedDateTime desc&$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,body`,
    { scopes, account, headers: { Prefer: 'outlook.body-content-type="text"' } },
  );
  return res.value.map((m) => ({
    id: m.id,
    subject: m.subject,
    from: m.from ? `${m.from.emailAddress.name} <${m.from.emailAddress.address}>` : '',
    to: (m.toRecipients || []).map((r) => `${r.emailAddress.name || ''} <${r.emailAddress.address}>`),
    cc: (m.ccRecipients || []).map((r) => `${r.emailAddress.name || ''} <${r.emailAddress.address}>`),
    received: m.receivedDateTime,
    body: m.body?.content || '',
  }));
}
