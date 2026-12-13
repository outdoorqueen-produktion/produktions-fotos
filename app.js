// Produktions-Fotos: Laufzettel scannen → Schritt wählen → Fotos → SharePoint
{
const C = window.APP_CONFIG;
const DEMO = new URLSearchParams(location.search).has('demo');
const $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

// ---- Demo-Modus: ohne Anmeldung und ohne Hochladen, zum Ausprobieren ----
if (DEMO) {
  $('demoBar').hidden = false; document.body.classList.add('demo-on');
  window.Auth = { handleRedirect: async () => null, isSignedIn: () => true, user: () => ({ name: 'Demo Benutzer' }), login() {}, logout() { location.reload(); }, getToken: async () => 'demo' };
  window.Graph = {
    upload: (o, s, b, f) => new Promise(r => setTimeout(() => r({ item: { name: f }, metaOk: true }), 700)),
    folderUrl: async () => null,
    recentPhotos: async () => {
      // Beispieldaten für die Übersicht
      const h = n => new Date(Date.now() - n * 36e5), S = ['Kleinteile', 'Gesägt', 'Verpackt', 'Versandbereit'];
      return [[48, 4, 70], [52, 3, 5], [57, 2, 3], [61, 1, 1], [63, 2, 26], [44, 4, 30], [66, 1, 0.5]]
        .flatMap(([n, k, a]) => S.slice(0, k).map((st, i) => ({ o: 'AB26-000' + n, step: st, at: h(a + (k - i) * 3) })));
    }
  };
}

// ---- Zustand ----
let order = null, step = null, photos = [], hist = [], busy = false;
let scanner = null, scanning = false;

const TITLES = { login: 'Produktions-Fotos', list: 'Übersicht', scan: 'Laufzettel scannen', order: 'Schritt wählen', shot: 'Fotos', done: 'Fertig' };

function show(v, push) {
  const cur = document.querySelector('.view.on');
  const prev = cur ? cur.id.slice(2) : null;
  if (push && prev && prev !== v) hist.push(prev);
  document.querySelectorAll('.view').forEach(e => e.classList.toggle('on', e.id === 'v-' + v));
  $('ttl').textContent = TITLES[v];
  $('back').hidden = !(v === 'order' || v === 'shot') || busy;
  document.body.classList.toggle('notabs', !(v === 'scan' || v === 'list'));
  document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('on', b.dataset.t === v));
  if (v === 'list') loadOverview(false);
  if (v === 'scan') startScanner(); else stopScanner();
  window.scrollTo(0, 0);
}
function toast(t) { const e = $('toast'); e.textContent = t; e.classList.add('on'); clearTimeout(e._t); e._t = setTimeout(() => e.classList.remove('on'), 2400); }

// ---- Zuletzt bearbeitet (nur auf diesem Gerät) ----
function recent() { try { return JSON.parse(localStorage.getItem('pfa_recent')) || []; } catch (e) { return []; } }
function remember(o, k) {
  const today = new Date().toDateString();
  let r = recent().filter(x => x.day === today);
  let e = r.find(x => x.o === o);
  if (!e) { e = { o, day: today, steps: [] }; }
  r = [e].concat(r.filter(x => x !== e)).slice(0, 8);
  if (k && !e.steps.includes(k)) e.steps.push(k);
  try { localStorage.setItem('pfa_recent', JSON.stringify(r)); } catch (x) {}
}
function doneSteps(o) { const today = new Date().toDateString(); const e = recent().find(x => x.o === o && x.day === today); return e ? e.steps : []; }
function renderRecent() {
  const today = new Date().toDateString();
  const r = recent().filter(x => x.day === today && isValid(x.o));
  $('recentWrap').hidden = !r.length;
  $('recent').innerHTML = r.map(x => {
    const s = C.steps.filter(st => x.steps.includes(st.key)).map(st => st.name).join(', ');
    return `<button class="chip" data-o="${esc(x.o)}">${esc(x.o)}<small>${esc(s || 'noch kein Foto')}</small></button>`;
  }).join('');
}

// ---- Auftragsnummer prüfen: NUR das Format aus config.js wird akzeptiert ----
const VALID = new RegExp('^(?:' + C.orderPattern + ')$');
const isValid = o => VALID.test(String(o || ''));
function normalize(raw) {
  const s = String(raw || '').trim().replace(/^\*+|\*+$/g, '').toUpperCase();
  const m = s.match(new RegExp(C.orderPattern));
  return m && isValid(m[0]) ? m[0] : null;
}

// ---- Eintippen: "AB" steht fest davor, nur Ziffern, Bindestrich automatisch ----
function manualDigits() { return $('manual').value.replace(/\D/g, '').slice(0, 7); }
function formatManual() {
  const d = manualDigits();
  $('manual').value = d.length > 2 ? d.slice(0, 2) + '-' + d.slice(2) : d;
  $('go').disabled = d.length !== 7;
}
function manualOrder() { const d = manualDigits(); return d.length === 7 ? normalize('AB' + d.slice(0, 2) + '-' + d.slice(2)) : null; }

// ---- Texterkennung ----
let ocrBusy = false;
async function ocrRead(src, crop) {
  if (ocrBusy) return;
  ocrBusy = true;
  const b = $('ocrBtn'); b.disabled = true; b.textContent = 'Wird gelesen …';
  try {
    const found = (await OCR.read(src, crop)).filter(isValid);
    if (!found.length) { toast('Keine Auftragsnummer erkannt. Näher ran, gerade halten, gutes Licht.'); return; }
    if (navigator.vibrate) navigator.vibrate(60);
    showOcr(found);
  } catch (e) {
    toast((e && e.message) || 'Texterkennung fehlgeschlagen. Bitte Nummer eintippen.');
  } finally {
    ocrBusy = false; b.disabled = false; b.textContent = 'Nummer lesen';
  }
}
function showOcr(found) {
  $('ocrLbl').textContent = found.length > 1 ? 'Mehrere Nummern erkannt – welche ist richtig?' : 'Erkannte Auftragsnummer – stimmt sie?';
  $('ocrOpts').innerHTML = found.map(o => `<h2 class="ono">${esc(o)}</h2><button class="big save" data-o="${esc(o)}">${found.length > 1 ? 'Diese' : 'Ja, stimmt'}</button>`).join('');
  $('ocrBox').hidden = false;
}
function hideOcr() { $('ocrBox').hidden = true; }
function scanVideo() { const v = document.querySelector('#reader video'); return v && v.videoWidth ? v : null; }

// ---- Barcode-Scanner ----

async function startScanner() {
  renderRecent();
  if (scanning) return;
  if (window.OCR) OCR.preload();
  if (!window.Html5Qrcode) { camFailed('Scanner nicht geladen.'); return; }
  try {
    if (!scanner) {
      const F = window.Html5QrcodeSupportedFormats;
      scanner = new Html5Qrcode('reader', {
        verbose: false,
        formatsToSupport: [F.CODE_128, F.CODE_39, F.CODE_93, F.EAN_13, F.EAN_8, F.ITF, F.QR_CODE, F.DATA_MATRIX],
        experimentalFeatures: { useBarCodeDetectorIfSupported: true }
      });
    }
    scanning = true;
    await scanner.start({ facingMode: 'environment' },
      { fps: 10, videoConstraints: { facingMode: 'environment', width: { ideal: 1920 }, height: { ideal: 1080 } } },
      txt => {
        const o = normalize(txt);
        if (!o) { toast('Ungültige Nummer – nur AB-Auftragsnummern (z. B. AB26-00050).'); return; }
        if (navigator.vibrate) navigator.vibrate(80);
        openOrder(o);
      }, () => {});
    $('camHint').textContent = 'Auftragsnummer (AB26-…) oder Barcode in den Rahmen halten.';
    $('ocrBtn').hidden = false; $('ocrPhoto').hidden = true;
  } catch (e) {
    scanning = false;
    camFailed('Kamera nicht verfügbar (' + (e.message || e) + ').');
  }
}
// Ohne Live-Kamera: Laufzettel als Foto aufnehmen und daraus lesen
function camFailed(msg) {
  $('camHint').textContent = msg + ' Laufzettel fotografieren oder Nummer eintippen.';
  $('ocrBtn').hidden = true; $('ocrPhoto').hidden = false;
}
async function stopScanner() {
  if (!scanner || !scanning) return;
  scanning = false;
  try { await scanner.stop(); } catch (e) {}
}

// ---- Übersicht: welche Aufträge sind wie weit (aus SharePoint, alle Geräte) ----
const OV_DAYS = 14;
let ov = null, ovLoading = null, ovFilter = 'open';
const stepKey = name => (C.steps.find(s => s.name === name) || {}).key;
function ovOrders() {
  const m = new Map();
  for (const r of (ov && ov.rows) || []) {
    if (!isValid(r.o)) continue;
    let e = m.get(r.o);
    if (!e) m.set(r.o, e = { o: r.o, steps: new Set(), last: r.at, n: 0 });
    const k = stepKey(r.step); if (k) e.steps.add(k);
    if (r.at > e.last) e.last = r.at;
    e.n++;
  }
  return [...m.values()];
}
function ovSteps(o) { const e = ovOrders().find(x => x.o === o); return e ? [...e.steps] : []; }
function ago(d) {
  const min = Math.round((Date.now() - d) / 6e4);
  if (min < 60) return 'vor ' + Math.max(1, min) + ' Min.';
  const h = Math.round(min / 60); if (h < 24) return 'vor ' + h + ' Std.';
  const t = Math.round(h / 24); return 'vor ' + t + (t > 1 ? ' Tagen' : ' Tag');
}
async function loadOverview(force) {
  if (ov && !force && Date.now() - ov.loaded < 60e3) { renderOverview(); return; }
  if (!ovLoading) {
    $('lInfo').textContent = 'Wird geladen …';
    ovLoading = Graph.recentPhotos(OV_DAYS)
      .then(rows => { ov = { rows, loaded: Date.now() }; })
      .catch(e => { toast('Übersicht konnte nicht geladen werden: ' + (e.message || e)); })
      .finally(() => { ovLoading = null; renderOverview(); });
  }
  return ovLoading;
}
function renderOverview() {
  const lastKey = C.steps[C.steps.length - 1].key;
  const q = $('lSearch').value.replace(/\D/g, '');
  let os = ovOrders().sort((a, b) => b.last - a.last);
  if (ovFilter === 'open') os = os.filter(e => !e.steps.has(lastKey));
  if (ovFilter === 'done') os = os.filter(e => e.steps.has(lastKey));
  if (q) os = os.filter(e => e.o.replace(/\D/g, '').includes(q));
  $('lInfo').textContent = ov ? 'Letzte ' + OV_DAYS + ' Tage · Stand ' + new Date(ov.loaded).toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' }) : 'Nicht geladen';
  $('list').innerHTML = os.length ? os.map(e => `<button class="ord" data-o="${esc(e.o)}">
      <div class="t"><b>${esc(e.o)}</b><span>${e.steps.size}/${C.steps.length} · ${ago(e.last)}</span></div>
      <div class="pills">${C.steps.map(s => `<span class="pill ${e.steps.has(s.key) ? 'ok' : ''}">${e.steps.has(s.key) ? '✓ ' : ''}${esc(s.short || s.name)}</span>`).join('')}</div>
    </button>`).join('')
    : `<div class="lempty">${ov ? 'Keine Aufträge gefunden.' : ''}</div>`;
}

// ---- Auftrag und Schritt ----
function openOrder(o) {
  if (!isValid(o)) { toast('Ungültige Nummer – nur AB-Auftragsnummern (z. B. AB26-00050).'); return; }
  hideOcr();
  order = o; $('manual').value = ''; $('go').disabled = true;
  remember(o);
  $('oNo').textContent = o;
  const d = [...new Set(doneSteps(o).concat(ovSteps(o)))];
  $('steps').innerHTML = C.steps.map((s, i) => `<button class="step ${d.includes(s.key) ? 'done' : ''}" data-k="${s.key}">
      <span><b>${esc(s.name)}</b><small>${esc(s.hint)}${d.includes(s.key) ? ' · schon fotografiert' : ''}</small></span>
      <span class="n">${d.includes(s.key) ? '✓' : i + 1}</span></button>`).join('');
  show('order', true);
  Auth.getToken().catch(() => {}); // Anmeldung rechtzeitig erneuern
}

function stamp(d) {
  const p = n => String(n).padStart(2, '0');
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds());
}

// ---- Fotos ----
function compress(file) {
  return new Promise((res, rej) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const max = C.maxImageSize, k = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
      const w = Math.round(img.naturalWidth * k), h = Math.round(img.naturalHeight * k);
      const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
      cv.getContext('2d').drawImage(img, 0, 0, w, h);
      URL.revokeObjectURL(url);
      cv.toBlob(b => b ? res(b) : rej(new Error('Foto konnte nicht verarbeitet werden')), 'image/jpeg', C.jpegQuality);
    };
    img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('Foto konnte nicht gelesen werden')); };
    img.src = url;
  });
}

async function addFiles(list) {
  for (const f of list) {
    try {
      const blob = await compress(f);
      photos.push({ blob, url: URL.createObjectURL(blob), at: new Date(), done: false });
    } catch (e) { toast(e.message); }
  }
  renderShot();
}

function renderShot() {
  $('sStep').textContent = step.name;
  $('sFor').textContent = 'Auftrag ' + order;
  $('prev').innerHTML = photos.length
    ? `<div class="prev">${photos.map((p, i) => `<figure><img src="${p.url}" alt="Foto ${i + 1}">${p.done ? '<span class="ok">✓ hochgeladen</span>' : busy ? '' : `<button class="x" data-i="${i}" aria-label="Foto entfernen">×</button>`}</figure>`).join('')}</div>`
    : '<div class="empty">Noch kein Foto. Mach eins oder mehrere.</div>';
  $('camLbl').textContent = photos.length ? 'Weiteres Foto aufnehmen' : 'Foto aufnehmen';
  const open = photos.filter(p => !p.done).length;
  $('save').disabled = !open || busy;
  $('save').textContent = busy ? 'Wird hochgeladen …' : open ? `${open} Foto${open > 1 ? 's' : ''} hochladen` : 'Hochladen';
}

async function uploadAll() {
  if (busy) return;
  if (!isValid(order)) { toast('Ungültige Auftragsnummer. Bitte neu scannen.'); return; }
  busy = true; $('back').hidden = true; renderShot();
  const st = $('status'); st.classList.remove('bad');
  const note = $('note').value.trim();
  const todo = photos.filter(p => !p.done);
  let n = 0, metaWarn = false;
  try {
    for (const p of todo) {
      n++;
      st.textContent = `Foto ${n} von ${todo.length} wird hochgeladen …`;
      const idx = photos.indexOf(p) + 1;
      const name = `${order}_${step.file}_${stamp(p.at)}_${idx}.jpg`;
      const r = await Graph.upload(order, step, p.blob, name, note);
      if (!r.metaOk) metaWarn = true;
      p.done = true; renderShot();
    }
    remember(order, step.key);
    if (ov) ov.rows.push({ o: order, step: step.name, at: new Date() });
    const cnt = photos.length;
    $('dTxt').textContent = `${cnt} Foto${cnt > 1 ? 's' : ''} bei ${order} · ${step.name}` + (metaWarn ? ' (Hinweis: Spalten konnten nicht gesetzt werden)' : '');
    $('dLink').hidden = true;
    Graph.folderUrl(order).then(u => { if (u) { $('dLink').href = u; $('dLink').hidden = false; } });
    photos.forEach(p => URL.revokeObjectURL(p.url)); photos = [];
    st.textContent = '';
    busy = false;
    hist = [];
    show('done', false);
  } catch (e) {
    busy = false;
    st.classList.add('bad');
    st.textContent = 'Hochladen fehlgeschlagen: ' + (e.message || e) + '. Bitte erneut versuchen. Bereits hochgeladene Fotos werden nicht doppelt gesendet.';
    $('back').hidden = false;
    renderShot();
  }
}

// ---- Ereignisse ----
$('loginBtn').addEventListener('click', () => Auth.login(true));
$('who').addEventListener('click', () => {
  const u = Auth.user() || {};
  $('who').textContent = 'Abmelden?';
  clearTimeout($('who')._t);
  if ($('who').dataset.armed) { Auth.logout(); return; }
  $('who').dataset.armed = '1';
  $('who')._t = setTimeout(() => { delete $('who').dataset.armed; $('who').textContent = u.name || u.preferred_username || 'Konto'; }, 3000);
});
$('go').addEventListener('click', () => { const o = manualOrder(); if (o) openOrder(o); else toast('Bitte 7 Ziffern eingeben, z. B. 26-00050.'); });
$('manual').addEventListener('input', formatManual);
$('manual').addEventListener('keydown', e => { if (e.key === 'Enter') $('go').click(); });
$('ocrBtn').addEventListener('click', () => {
  const v = scanVideo();
  if (!v) { camFailed('Kamera nicht bereit.'); return; }
  // Gelben Rahmen auf dem Bildschirm in Video-Koordinaten umrechnen (Video füllt die Box, "cover")
  const box = document.querySelector('.readerbox').getBoundingClientRect();
  const fr = document.querySelector('.frame').getBoundingClientRect();
  const vw = v.videoWidth, vh = v.videoHeight, k = Math.max(box.width / vw, box.height / vh);
  const ox = (vw - box.width / k) / 2, oy = (vh - box.height / k) / 2;
  const pad = 0.15; // etwas Rand um den Rahmen mitnehmen
  const fx = fr.left - box.left - fr.width * pad / 2, fy = fr.top - box.top - fr.height * pad;
  const crop = { x: (ox + fx / k) / vw, y: (oy + fy / k) / vh, w: fr.width * (1 + pad) / k / vw, h: fr.height * (1 + 2 * pad) / k / vh };
  crop.x = Math.max(0, crop.x); crop.y = Math.max(0, crop.y);
  crop.w = Math.min(1 - crop.x, crop.w); crop.h = Math.min(1 - crop.y, crop.h);
  ocrRead(v, crop);
});
$('ocrFile').addEventListener('change', e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  const url = URL.createObjectURL(f), img = new Image();
  img.onload = () => { ocrRead(img).finally(() => URL.revokeObjectURL(url)); };
  img.onerror = () => { URL.revokeObjectURL(url); toast('Foto konnte nicht gelesen werden'); };
  img.src = url;
});
$('ocrOpts').addEventListener('click', e => { const b = e.target.closest('[data-o]'); if (b) openOrder(b.dataset.o); });
$('ocrAgain').addEventListener('click', hideOcr);
$('tabs').addEventListener('click', e => { const b = e.target.closest('[data-t]'); if (b) { hist = []; show(b.dataset.t, false); } });
$('lRefresh').addEventListener('click', () => loadOverview(true));
$('lFilter').addEventListener('click', e => {
  const b = e.target.closest('[data-f]'); if (!b) return;
  ovFilter = b.dataset.f;
  $('lFilter').querySelectorAll('button').forEach(x => x.classList.toggle('on', x === b));
  renderOverview();
});
$('lSearch').addEventListener('input', renderOverview);
$('list').addEventListener('click', e => { const b = e.target.closest('[data-o]'); if (b) { openOrder(b.dataset.o); hist = ['list']; } });
$('recent').addEventListener('click', e => { const b = e.target.closest('[data-o]'); if (b) openOrder(b.dataset.o); });
$('wrong').addEventListener('click', () => { hist = []; show('scan', false); });
$('steps').addEventListener('click', e => {
  const b = e.target.closest('.step'); if (!b) return;
  step = C.steps.find(s => s.key === b.dataset.k);
  photos = []; $('note').value = ''; $('status').textContent = '';
  renderShot(); show('shot', true);
});
$('file').addEventListener('change', e => { addFiles([...e.target.files]); e.target.value = ''; });
$('gallery').addEventListener('change', e => { addFiles([...e.target.files]); e.target.value = ''; });
$('prev').addEventListener('click', e => {
  const b = e.target.closest('.x'); if (!b || busy) return;
  const p = photos.splice(+b.dataset.i, 1)[0]; URL.revokeObjectURL(p.url); renderShot();
});
$('save').addEventListener('click', uploadAll);
$('again').addEventListener('click', () => { openOrder(order); hist = ['scan']; });
$('next').addEventListener('click', () => { order = null; hist = []; show('scan', false); });
// Beim Start der Übersicht im Hintergrund laden, damit Schritte schon markiert sind
$('back').addEventListener('click', () => {
  if (busy) return;
  if (photos.some(p => !p.done) && $('v-shot').classList.contains('on')) {
    if ($('back').dataset.armed) { delete $('back').dataset.armed; }
    else { $('back').dataset.armed = '1'; toast('Fotos noch nicht hochgeladen. Nochmal „Zurück“ tippen, um sie zu verwerfen.'); setTimeout(() => delete $('back').dataset.armed, 3000); return; }
    photos.forEach(p => URL.revokeObjectURL(p.url)); photos = [];
  }
  const p = hist.pop() || 'scan';
  show(p, false);
});
window.addEventListener('beforeunload', e => { if (photos.some(p => !p.done)) { e.preventDefault(); e.returnValue = ''; } });

// ---- Start ----
$('ver').textContent = 'Version ' + (C.appVersion || '?') + (DEMO ? ' · Demo' : '');
(async () => {
  try {
    await Auth.handleRedirect();
  } catch (e) { $('loginErr').textContent = e.message; }
  if (Auth.isSignedIn()) {
    const u = Auth.user() || {};
    $('who').textContent = u.name || u.preferred_username || 'Konto';
    $('who').hidden = false;
    show('scan', false);
    loadOverview(false);
  } else {
    document.body.classList.add('notabs');
    show('login', false);
  }
})();
}
