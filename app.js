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
    folderUrl: async () => null
  };
}

// ---- Zustand ----
let order = null, step = null, photos = [], hist = [], busy = false;
let scanner = null, scanning = false;

const TITLES = { login: 'Produktions-Fotos', scan: 'Laufzettel scannen', order: 'Schritt wählen', shot: 'Fotos', done: 'Fertig' };

function show(v, push) {
  const cur = document.querySelector('.view.on');
  const prev = cur ? cur.id.slice(2) : null;
  if (push && prev && prev !== v) hist.push(prev);
  document.querySelectorAll('.view').forEach(e => e.classList.toggle('on', e.id === 'v-' + v));
  $('ttl').textContent = TITLES[v];
  $('back').hidden = !(v === 'order' || v === 'shot') || busy;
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
  const r = recent().filter(x => x.day === today);
  $('recentWrap').hidden = !r.length;
  $('recent').innerHTML = r.map(x => {
    const s = C.steps.filter(st => x.steps.includes(st.key)).map(st => st.name).join(', ');
    return `<button class="chip" data-o="${esc(x.o)}">${esc(x.o)}<small>${esc(s || 'noch kein Foto')}</small></button>`;
  }).join('');
}

// ---- Barcode-Scanner ----
function normalize(raw) {
  let s = String(raw || '').trim().replace(/^\*+|\*+$/g, '').toUpperCase();
  if (C.orderPattern) {
    const m = s.match(new RegExp(C.orderPattern, 'i'));
    if (!m) return null;
    s = (m[1] || m[0]).toUpperCase();
  }
  return s.length >= 3 ? s : null;
}

async function startScanner() {
  renderRecent();
  if (scanning) return;
  if (!window.Html5Qrcode) { $('camHint').textContent = 'Scanner nicht geladen. Bitte Nummer eintippen.'; return; }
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
      { fps: 10, qrbox: (w, h) => ({ width: Math.floor(w * 0.85), height: Math.floor(Math.min(h, w) * 0.45) }) },
      txt => {
        const o = normalize(txt);
        if (!o) { toast('Barcode erkannt, aber keine gültige Auftragsnummer: ' + txt); return; }
        if (navigator.vibrate) navigator.vibrate(80);
        openOrder(o);
      }, () => {});
    $('camHint').textContent = 'Barcode auf dem Laufzettel in den Rahmen halten.';
  } catch (e) {
    scanning = false;
    $('camHint').textContent = 'Kamera nicht verfügbar (' + (e.message || e) + '). Bitte Nummer eintippen oder Kamera-Zugriff erlauben.';
  }
}
async function stopScanner() {
  if (!scanner || !scanning) return;
  scanning = false;
  try { await scanner.stop(); } catch (e) {}
}

// ---- Auftrag und Schritt ----
function openOrder(o) {
  order = o; $('manual').value = '';
  remember(o);
  $('oNo').textContent = o;
  const d = doneSteps(o);
  $('steps').innerHTML = C.steps.map((s, i) => `<button class="step ${d.includes(s.key) ? 'done' : ''}" data-k="${s.key}">
      <span><b>${esc(s.name)}</b><small>${esc(s.hint)}${d.includes(s.key) ? ' · heute schon fotografiert' : ''}</small></span>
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
$('go').addEventListener('click', () => { const o = normalize($('manual').value); if (o) openOrder(o); else toast('Bitte eine Auftragsnummer eingeben.'); });
$('manual').addEventListener('keydown', e => { if (e.key === 'Enter') $('go').click(); });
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
(async () => {
  try {
    await Auth.handleRedirect();
  } catch (e) { $('loginErr').textContent = e.message; }
  if (Auth.isSignedIn()) {
    const u = Auth.user() || {};
    $('who').textContent = u.name || u.preferred_username || 'Konto';
    $('who').hidden = false;
    show('scan', false);
  } else {
    show('login', false);
  }
})();
}
