import { getToken } from './auth.js';

const BASE = 'https://graph.microsoft.com/v1.0';

export async function graph(path, { method = 'GET', body, scopes = ['User.Read'], headers = {}, account = 'work' } = {}) {
  const token = await getToken(scopes, account);
  const res = await fetch(path.startsWith('http') ? path : BASE + path, {
    method,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(body ? { 'Content-Type': 'application/json' } : {}),
      ...headers,
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  if (res.status === 204) return null;
  const data = await res.json().catch(() => null);
  if (!res.ok) {
    const msg = data?.error?.message || res.statusText;
    throw new Error(`Microsoft Graph (${res.status}): ${msg}`);
  }
  return data;
}

// Turn a OneDrive/SharePoint sharing link into a driveItem reference.
export function shareIdFromUrl(url) {
  const b64 = btoa(unescape(encodeURIComponent(url.trim())))
    .replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  return 'u!' + b64;
}
