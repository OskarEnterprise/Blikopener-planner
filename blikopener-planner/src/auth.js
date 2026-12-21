import { PublicClientApplication, InteractionRequiredAuthError } from '@azure/msal-browser';

// Two accounts can be signed in:
//  - the Howest work account (Excel, Teams calendar, Howest mailboxes)
//  - optionally a personal Outlook.com mailbox (e.g. blikopener.leads@outlook.com) used only to read requests
const MAILBOX_KEY = 'blikopener.mailboxAccount';
const CONSUMERS = 'https://login.microsoftonline.com/consumers';

let msal = null;
let account = null;
let mailAccount = null;
let workAuthority = '';

export const isPersonalAddress = (addr) => /@(outlook|hotmail|live|msn)\.[a-z.]+$/i.test(String(addr || '').trim());

export async function initAuth(settings) {
  if (!settings.clientId) return null;
  workAuthority = `https://login.microsoftonline.com/${settings.tenantId || 'organizations'}`;
  msal = new PublicClientApplication({
    auth: {
      clientId: settings.clientId,
      authority: workAuthority,
      redirectUri: new URL('redirect.html', window.location.href).href,
      postLogoutRedirectUri: window.location.origin + window.location.pathname,
    },
    cache: { cacheLocation: 'localStorage' },
  });
  await msal.initialize();
  const res = await msal.handleRedirectPromise();
  const mailId = localStorage.getItem(MAILBOX_KEY);
  mailAccount = mailId ? msal.getAllAccounts().find((a) => a.homeAccountId === mailId) || null : null;
  account = res?.account || msal.getAllAccounts().find((a) => a.homeAccountId !== mailId) || null;
  if (account) msal.setActiveAccount(account);
  return account;
}

export const getAccount = () => account;
export const getMailAccount = () => mailAccount;

export async function login() {
  await msal.loginRedirect({ scopes: ['User.Read'], prompt: 'select_account', redirectStartPage: window.location.href });
}
export async function logout() {
  await msal.logoutRedirect({ account });
}

// Sign in to the personal Outlook.com mailbox in a popup (needs an app registration
// that allows "personal Microsoft accounts").
export async function connectMailbox(address) {
  const r = await msal.loginPopup({ scopes: ['Mail.Read'], authority: CONSUMERS, loginHint: address, prompt: 'select_account' });
  mailAccount = r.account;
  localStorage.setItem(MAILBOX_KEY, r.account.homeAccountId);
  if (account) msal.setActiveAccount(account);
  return mailAccount;
}
export function disconnectMailbox() {
  localStorage.removeItem(MAILBOX_KEY);
  mailAccount = null;
}

// Incremental consent: each call asks only for the scopes it needs.
export async function getToken(scopes, which = 'work') {
  const acc = which === 'mailbox' ? mailAccount : account;
  const authority = which === 'mailbox' ? CONSUMERS : workAuthority;
  if (!msal || !acc) throw new Error(which === 'mailbox' ? 'Mailbox niet verbonden' : 'Niet aangemeld');
  try {
    return (await msal.acquireTokenSilent({ scopes, account: acc, authority })).accessToken;
  } catch (e) {
    if (e instanceof InteractionRequiredAuthError) {
      return (await msal.acquireTokenPopup({ scopes, account: acc, authority, loginHint: acc.username })).accessToken;
    }
    throw e;
  }
}
