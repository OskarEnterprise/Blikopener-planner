// Settings live in the browser (localStorage). Build-time defaults can be set with
// VITE_* variables (see README) so colleagues don't have to type the IDs.
const KEY = 'blikopener.settings.v1';
const env = import.meta.env;

export const DEFAULTS = {
  clientId: env.VITE_MS_CLIENT_ID || '',
  tenantId: env.VITE_MS_TENANT_ID || 'organizations',
  mailbox: env.VITE_MAILBOX || 'blikopener.leads@outlook.com', // Outlook.com address, Howest shared mailbox, or empty = own mailbox
  mailFolder: env.VITE_MAIL_FOLDER || 'Inbox',
  excelUrl: env.VITE_EXCEL_URL || '',         // OneDrive / SharePoint share link to the Excel
  calendarTarget: env.VITE_CALENDAR_TARGET || 'me', // me | shared | group
  calendarId: env.VITE_CALENDAR_ID || '',     // shared mailbox address or Microsoft 365 group id
  defaultAttendees: '',
  onlineMeeting: false,
  teamMembers: env.VITE_TEAM_MEMBERS || '',   // colleagues of The Enterprise / Howest: one name or e-mail per line
  staffDomains: env.VITE_STAFF_DOMAINS || 'howest.be',
  anthropicKey: '',
  model: 'claude-opus-5-5',
};

export function loadSettings() {
  try { return { ...DEFAULTS, ...JSON.parse(localStorage.getItem(KEY) || '{}') }; }
  catch { return { ...DEFAULTS }; }
}
export function saveSettings(s) { localStorage.setItem(KEY, JSON.stringify(s)); }
export function isMicrosoftMode(s) { return Boolean(s.clientId); }
