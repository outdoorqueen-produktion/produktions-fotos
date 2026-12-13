// Texterkennung der Auftragsnummer (Format AB26-00050) mit Tesseract.js.
// Läuft komplett auf dem Handy, es werden keine Bilder an Dritte gesendet.
// Nur die Programmdateien und Sprachdaten werden einmalig vom CDN geladen.
(function () {
  const LIB = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
  let worker = null, loading = null;

  function loadScript(src) {
    return new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = src; s.onload = res;
      s.onerror = () => rej(new Error('Texterkennung konnte nicht geladen werden'));
      document.head.appendChild(s);
    });
  }

  function getWorker() {
    if (worker) return Promise.resolve(worker);
    if (!loading) {
      loading = (async () => {
        if (!window.Tesseract) await loadScript(LIB);
        const w = await Tesseract.createWorker('eng', 1);
        // Nur die Zeichen, die in einer Auftragsnummer vorkommen können.
        await w.setParameters({ tessedit_char_whitelist: 'AB0123456789-', tessedit_pageseg_mode: '11' });
        worker = w;
        return w;
      })().catch(e => { loading = null; throw e; });
    }
    return loading;
  }

  // Sucht Auftragsnummern im erkannten Text. "B" wird manchmal als "8" gelesen,
  // der Bindestrich geht manchmal verloren – beides wird korrigiert.
  function extract(text) {
    const out = [];
    for (const line of String(text || '').toUpperCase().split(/\n/)) {
      const s = line.replace(/\s+/g, '');
      const re = /A[B8](\d{2})-?(\d{5})(?!\d)/g;
      let m;
      while ((m = re.exec(s))) {
        const o = 'AB' + m[1] + '-' + m[2];
        if (!out.includes(o)) out.push(o);
      }
    }
    return out;
  }

  // Bildausschnitt vorbereiten: zuschneiden, skalieren, Graustufen, Kontrast strecken.
  function prep(src, crop) {
    const sw = src.videoWidth || src.naturalWidth || src.width;
    const sh = src.videoHeight || src.naturalHeight || src.height;
    const c = crop || { x: 0, y: 0, w: 1, h: 1 };
    const cx = Math.round(sw * c.x), cy = Math.round(sh * c.y);
    const cw = Math.round(sw * c.w), ch = Math.round(sh * c.h);
    let k = Math.min(1600 / Math.max(cw, ch), 3);
    if (cw * k < 1000) k = 1000 / cw;
    const w = Math.round(cw * k), h = Math.round(ch * k);
    const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
    const ctx = cv.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(src, cx, cy, cw, ch, 0, 0, w, h);
    const img = ctx.getImageData(0, 0, w, h), d = img.data;
    const hist = new Uint32Array(256);
    for (let i = 0; i < d.length; i += 4) {
      const g = (d[i] * 77 + d[i + 1] * 150 + d[i + 2] * 29) >> 8;
      d[i] = g; hist[g]++;
    }
    // 2 % dunkelste → schwarz, 2 % hellste → weiß
    const n = w * h; let lo = 0, hi = 255, acc = 0;
    for (; lo < 255; lo++) { acc += hist[lo]; if (acc > n * 0.02) break; }
    acc = 0;
    for (; hi > 0; hi--) { acc += hist[hi]; if (acc > n * 0.02) break; }
    const span = Math.max(1, hi - lo);
    for (let i = 0; i < d.length; i += 4) {
      const v = Math.max(0, Math.min(255, ((d[i] - lo) * 255) / span));
      d[i] = d[i + 1] = d[i + 2] = v;
    }
    ctx.putImageData(img, 0, 0);
    return cv;
  }

  // Liefert eine Liste gefundener Auftragsnummern (leer = nichts erkannt).
  async function read(src, crop) {
    const w = await getWorker();
    const cv = prep(src, crop);
    let r = await w.recognize(cv);
    let found = extract(r.data.text);
    if (!found.length) {
      // Zweiter Versuch: als Textblock statt verstreuter Text
      await w.setParameters({ tessedit_pageseg_mode: '6' });
      r = await w.recognize(cv);
      found = extract(r.data.text);
      await w.setParameters({ tessedit_pageseg_mode: '11' });
    }
    return found;
  }

  window.OCR = { read, extract, preload: () => getWorker().catch(() => {}) };
})();
