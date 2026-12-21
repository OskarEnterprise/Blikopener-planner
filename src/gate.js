// The Enterprise HUB – shared login (also used by the apps on the same site).
// The password itself is NOT in this file: only a salted PBKDF2 hash. Change it in hub-config.json
// (use wachtwoord.html to make a new hash).
//
// Note: this site is static (GitHub Pages). The login keeps casual visitors out; it is not a
// security boundary for confidential data, because the files themselves stay publicly reachable.

export const SESSION_KEY = 'enterprise.hub.session';
export const BUILTIN = {
  user: 'The Enterprise',
  salt: 'the-enterprise-hub:v1',
  iterations: 600000,
  hash: '3fa141b725176054bb7db5bd3736faf2489b3b396081161f8cc7354d9e364d6d',
};

const norm = (s) => String(s || '').trim().replace(/\s+/g, ' ').toLowerCase();
const hex = (buf) => [...new Uint8Array(buf)].map((b) => b.toString(16).padStart(2, '0')).join('');

export async function pbkdf2(password, salt, iterations) {
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: new TextEncoder().encode(salt), iterations }, key, 256);
  return hex(bits);
}

/** hub-config.json of the HUB (same site) wins over the built-in values, so the password lives in one place. */
export async function loadConfig(hubUrl = '/') {
  try {
    const res = await fetch(new URL('hub-config.json', new URL(hubUrl, location.href)), { cache: 'no-store' });
    if (res.ok) { const c = await res.json(); if (c.hash && c.salt) return { ...BUILTIN, ...c }; }
  } catch { /* offline or no HUB yet */ }
  return BUILTIN;
}

export function currentSession(cfg = BUILTIN) {
  try {
    const s = JSON.parse(localStorage.getItem(SESSION_KEY) || 'null');
    return s && s.exp > Date.now() && s.tag === cfg.hash.slice(0, 16) ? s : null;
  } catch { return null; }
}

export async function login(user, password, remember, cfg = BUILTIN) {
  const ok = norm(user) === norm(cfg.user) && (await pbkdf2(password, cfg.salt, cfg.iterations)) === cfg.hash;
  if (!ok) { await new Promise((r) => setTimeout(r, 800)); return false; }
  const exp = Date.now() + (remember ? 30 * 24 : 12) * 3600 * 1000;
  localStorage.setItem(SESSION_KEY, JSON.stringify({ user: cfg.user, exp, tag: cfg.hash.slice(0, 16) }));
  return true;
}

export function logout() { localStorage.removeItem(SESSION_KEY); }

/** Login card (same look in the HUB and in the apps). */
export function loginHtml({ logo = 'logo.svg', title = 'Enterprise HUB', subtitle = 'Meld je aan om de apps van The Enterprise te openen.' } = {}) {
  return `
  <form class="hub-login" autocomplete="on">
    <img src="${logo}" alt="The Enterprise" class="hub-login-logo">
    <h1>${title}</h1>
    <p>${subtitle}</p>
    <label>Gebruikersnaam<input name="user" autocomplete="username" required></label>
    <label>Wachtwoord<input name="password" type="password" autocomplete="current-password" required></label>
    <label class="hub-check"><input type="checkbox" name="remember" checked> Aangemeld blijven op dit toestel (30 dagen)</label>
    <p class="hub-err" role="alert" hidden>Gebruikersnaam of wachtwoord klopt niet.</p>
    <button type="submit">Aanmelden</button>
  </form>`;
}

/** Show the login card in `root` until the user is signed in; resolves when signed in. */
export async function requireLogin(root, opts = {}) {
  const cfg = await loadConfig(opts.hubUrl);
  if (currentSession(cfg)) return cfg;
  root.innerHTML = `<div class="hub-gate">${loginHtml(opts)}</div>`;
  const form = root.querySelector('.hub-login');
  form.user.focus();
  return new Promise((resolve) => {
    form.addEventListener('submit', async (e) => {
      e.preventDefault();
      const btn = form.querySelector('button'); btn.disabled = true; btn.textContent = 'Controleren…';
      const ok = await login(form.user.value, form.password.value, form.remember.checked, cfg);
      btn.disabled = false; btn.textContent = 'Aanmelden';
      if (ok) resolve(cfg);
      else { form.querySelector('.hub-err').hidden = false; form.password.value = ''; form.password.focus(); }
    });
  });
}
