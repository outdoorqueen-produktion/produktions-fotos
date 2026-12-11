// Anmeldung mit Microsoft (Entra ID), OAuth 2.0 Authorization Code Flow mit PKCE.
// Keine externe Bibliothek nötig. Die App-Registrierung muss als "Single-Page-Anwendung" eingerichtet sein.
(function () {
  const C = window.APP_CONFIG;
  const AUTHORITY = 'https://login.microsoftonline.com/' + C.tenantId + '/oauth2/v2.0';
  const SCOPES = 'openid profile offline_access User.Read Sites.ReadWrite.All';
  const REDIRECT = location.origin + location.pathname.replace(/index\.html$/, '');
  const KEY = 'pfa_tokens';

  const b64url = buf => btoa(String.fromCharCode(...new Uint8Array(buf)))
    .replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  const rnd = n => b64url(crypto.getRandomValues(new Uint8Array(n)));

  function load() { try { return JSON.parse(localStorage.getItem(KEY)) || null; } catch (e) { return null; } }
  function save(t) { try { localStorage.setItem(KEY, JSON.stringify(t)); } catch (e) {} }

  function parseJwt(t) {
    try {
      const p = t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      return JSON.parse(decodeURIComponent(escape(atob(p))));
    } catch (e) { return {}; }
  }

  async function tokenRequest(params) {
    const body = new URLSearchParams(Object.assign({ client_id: C.clientId, scope: SCOPES }, params));
    const r = await fetch(AUTHORITY + '/token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body
    });
    const j = await r.json();
    if (!r.ok) throw new Error(j.error_description || j.error || ('Anmeldung fehlgeschlagen (' + r.status + ')'));
    const old = load() || {};
    const t = {
      access: j.access_token,
      refresh: j.refresh_token || old.refresh,
      exp: Date.now() + (j.expires_in - 120) * 1000,
      user: j.id_token ? parseJwt(j.id_token) : old.user
    };
    save(t);
    return t;
  }

  async function login(selectAccount) {
    const verifier = rnd(48);
    const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
    const state = rnd(16);
    sessionStorage.setItem('pfa_pkce', JSON.stringify({ verifier, state }));
    const q = new URLSearchParams({
      client_id: C.clientId, response_type: 'code', redirect_uri: REDIRECT, scope: SCOPES,
      code_challenge: challenge, code_challenge_method: 'S256', state, response_mode: 'query'
    });
    if (selectAccount) q.set('prompt', 'select_account');
    location.assign(AUTHORITY + '/authorize?' + q);
  }

  // Wird beim Start aufgerufen: verarbeitet die Rückkehr von der Microsoft-Anmeldung.
  async function handleRedirect() {
    const u = new URL(location.href);
    const code = u.searchParams.get('code');
    const err = u.searchParams.get('error_description') || u.searchParams.get('error');
    if (!code && !err) return null;
    history.replaceState(null, '', REDIRECT);
    if (err) throw new Error(err);
    let p = {};
    try { p = JSON.parse(sessionStorage.getItem('pfa_pkce')) || {}; } catch (e) {}
    sessionStorage.removeItem('pfa_pkce');
    if (p.state !== u.searchParams.get('state')) throw new Error('Anmeldung ungültig, bitte erneut anmelden.');
    return tokenRequest({ grant_type: 'authorization_code', code, redirect_uri: REDIRECT, code_verifier: p.verifier });
  }

  // Liefert ein gültiges Zugriffstoken; erneuert es bei Bedarf, sonst neue Anmeldung.
  async function getToken() {
    const t = load();
    if (t && t.access && t.exp > Date.now()) return t.access;
    if (t && t.refresh) {
      try { return (await tokenRequest({ grant_type: 'refresh_token', refresh_token: t.refresh })).access; }
      catch (e) { /* abgelaufen, neu anmelden */ }
    }
    await login(false);
    return new Promise(() => {}); // Seite wird umgeleitet
  }

  function user() { const t = load(); return t && t.user ? t.user : null; }
  function isSignedIn() { const t = load(); return !!(t && (t.refresh || t.exp > Date.now())); }

  function logout() {
    try { localStorage.removeItem(KEY); } catch (e) {}
    location.assign(AUTHORITY + '/logout?post_logout_redirect_uri=' + encodeURIComponent(REDIRECT));
  }

  window.Auth = { login, handleRedirect, getToken, user, isSignedIn, logout };
})();
