// Hochladen nach SharePoint über Microsoft Graph.
(function () {
  const C = window.APP_CONFIG;
  const BASE = 'https://graph.microsoft.com/v1.0';
  const DKEY = 'pfa_drive_' + C.sharepointHost + C.sitePath + '/' + C.library;

  async function g(path, opts) {
    opts = opts || {};
    const token = await Auth.getToken();
    const r = await fetch(path.startsWith('http') ? path : BASE + path, {
      method: opts.method || 'GET',
      headers: Object.assign({ Authorization: 'Bearer ' + token }, opts.headers || {}),
      body: opts.body
    });
    if (r.status === 204) return null;
    const j = await r.json().catch(() => ({}));
    if (!r.ok) {
      const e = new Error((j.error && j.error.message) || ('Fehler ' + r.status));
      e.status = r.status;
      throw e;
    }
    return j;
  }

  // Ermittelt die Dokumentbibliothek einmal und merkt sie sich.
  async function driveId() {
    try { const d = localStorage.getItem(DKEY); if (d) return d; } catch (e) {}
    const sp = (C.sitePath || '').replace(/\/$/, '');
    const site = await g('/sites/' + C.sharepointHost + (sp ? ':' + sp : '') + '?$select=id');
    const res = await g('/sites/' + site.id + '/drives?$select=id,name,webUrl');
    const want = C.library.toLowerCase();
    const d = res.value.find(x => x.name.toLowerCase() === want ||
      decodeURIComponent(x.webUrl).toLowerCase().endsWith('/' + want));
    if (!d) throw new Error('Bibliothek "' + C.library + '" wurde auf der Website nicht gefunden.');
    try { localStorage.setItem(DKEY, d.id); } catch (e) {}
    return d.id;
  }

  const safe = s => String(s).replace(/["*:<>?/\\|#%]/g, '-').trim();

  // Lädt ein Foto hoch und setzt die Spalten. Gibt {item, metaOk} zurück.
  async function upload(order, step, blob, filename, note) {
    const d = await driveId();
    const path = encodeURIComponent(safe(order)) + '/' + encodeURIComponent(safe(filename));
    let item;
    try {
      item = await g('/drives/' + d + '/root:/' + path + ':/content?@microsoft.graph.conflictBehavior=rename',
        { method: 'PUT', headers: { 'Content-Type': 'image/jpeg' }, body: blob });
    } catch (e) {
      if (e.status === 404) { try { localStorage.removeItem(DKEY); } catch (x) {} }
      throw e;
    }
    const fields = {};
    fields[C.columns.order] = order;
    fields[C.columns.step] = step.name;
    if (note) fields[C.columns.note] = note;
    let metaOk = true;
    try {
      await g('/drives/' + d + '/items/' + item.id + '/listItem/fields',
        { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(fields) });
    } catch (e) { metaOk = false; console.warn('Spalten nicht gesetzt:', e.message); }
    return { item, metaOk };
  }

  async function folderUrl(order) {
    try {
      const d = await driveId();
      const f = await g('/drives/' + d + '/root:/' + encodeURIComponent(safe(order)) + '?$select=webUrl');
      return f.webUrl;
    } catch (e) { return null; }
  }

  window.Graph = { upload, folderUrl, driveId };
})();
