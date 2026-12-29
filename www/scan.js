/* Pindai dokumen milik Alethra: kamera -> potong 4 sudut -> tinjau -> PDF. window.DocScan.open(onDone), .back() */
(function(){
'use strict';
const MAX = 2200;
const CSS = `#dscan{position:fixed;inset:0;z-index:1500;background:#141414;color:#fff;display:flex;flex-direction:column;padding:var(--sat,0px) 0 var(--sab,0px);font:14px system-ui,sans-serif}
#dscan .h{display:flex;align-items:center;gap:12px;padding:10px 12px;min-height:40px}#dscan .h b{flex:1;font-size:16px}
#dscan button{background:#2c2c2c;color:#fff;border:0;border-radius:12px;padding:10px 14px;font:inherit}
#dscan button.main{background:#c4262e}#dscan button.on{outline:2px solid #ff6b72}#dscan button:disabled{opacity:.4}
#dscan .v{flex:1;min-height:0;position:relative;display:flex;align-items:center;justify-content:center;overflow:hidden}
#dscan video{width:100%;height:100%;object-fit:contain}
#dscan .live{position:absolute;inset:0;width:100%;height:100%;pointer-events:none}
#dscan .hint{position:absolute;left:50%;top:10px;transform:translateX(-50%);white-space:nowrap;background:rgba(0,0,0,.6);padding:6px 12px;border-radius:20px;font-size:13px}
#dscan .b{display:flex;gap:10px;justify-content:center;align-items:center;flex-wrap:wrap;padding:14px 12px}
#dscan .shut{width:68px;height:68px;border-radius:50%;background:#fff;border:5px solid #c4262e;padding:0}
#dscan .crop{position:relative;touch-action:none}#dscan .crop canvas{display:block;width:100%;height:100%}
#dscan .crop svg{position:absolute;inset:0;width:100%;height:100%;overflow:visible}
#dscan .pv canvas,#dscan .pv{max-width:100%;max-height:100%}#dscan .pv{display:flex;align-items:center;justify-content:center;width:92%;height:96%}
html.dscan-cam,html.dscan-cam body{background:transparent!important}html.dscan-cam body>*:not(#dscan){visibility:hidden!important}
html.dscan-cam #dscan{background:transparent}html.dscan-cam #dscan .h,html.dscan-cam #dscan .b{background:#141414}
#dscan .strip{flex:none;display:flex;gap:8px;overflow-x:auto;padding:8px 12px}#dscan .strip button{flex:none;min-width:44px;height:44px;border:2px solid transparent;outline:0}
#dscan .strip button.on{border-color:#ff6b72}#dscan .strip .add{border:2px dashed #555;background:none}
#dscan .b.f-review{flex-direction:column;flex-wrap:nowrap;align-items:stretch;gap:10px;padding:10px 12px 12px;border-top:1px solid #2c2c2c}
#dscan .f-review>div{display:grid;gap:8px;width:100%;max-width:420px;margin:0 auto}
#dscan .f-review button{min-width:0;min-height:44px;padding:8px 4px;white-space:nowrap}
#dscan .f-review>.seg{display:flex;justify-content:safe center;gap:8px;overflow-x:auto;scrollbar-width:none;width:auto;max-width:none;margin:0 -12px;padding:0 12px}
#dscan .f-review .seg button{flex:none;min-height:40px;padding:8px 16px;border-radius:8px;border:2px solid transparent;font-size:13px;outline:0}#dscan .f-review .seg button.on{border-color:#ff6b72;font-weight:600}
#dscan .amt{position:absolute;right:8px;top:50%;transform:translateY(-50%);width:44px;height:min(260px,calc(100% - 16px));}
#dscan .amt output{position:absolute;top:12px;left:0;right:0;text-align:center;font-size:12px;font-weight:700;text-shadow:0 0 3px #000,0 0 3px #000,0 0 2px #000}
#dscan .amt input{position:absolute;left:50%;top:calc(50% + 12px);height:44px;margin:0;transform:translate(-50%,-50%) rotate(-90deg);touch-action:none;accent-color:#fff;filter:drop-shadow(0 0 2px rgba(0,0,0,.6))}
#dscan .act{grid-template-columns:52px 52px minmax(0,1fr)}#dscan .act button{display:flex;align-items:center;justify-content:center}#dscan .act .main{font-weight:600}`;
let root, stream, pages = [], cur = 0, step = '', done, shot, quad, busy = false;
let auto = true, timer = 0, live = null, run = 0;

/* cari sudut dokumen pada gambar/video; hasil dalam koordinat sumber */
const small = document.createElement('canvas');
function detect(src, w, h){
  if (!window.EdgeDetect) return null;
  const k = 320 / Math.max(w, h); small.width = Math.round(w*k); small.height = Math.round(h*k);
  const x = small.getContext('2d', { willReadFrequently:true }); x.drawImage(src, 0, 0, small.width, small.height);
  const q = window.EdgeDetect.find(x.getImageData(0, 0, small.width, small.height).data, small.width, small.height);
  return q && q.map(p => [p[0] * w/small.width, p[1] * h/small.height]);
}
/* deteksi bingkai video di worker; bila WebView tidak mendukung, kembali ke utas utama */
let worker = null, fails = 0, noWorker = typeof Worker !== 'function' || typeof OffscreenCanvas !== 'function';
function dropWorker(){ if (worker) worker.terminate(); worker = null; }
async function detectLive(v, w, h){
  if (v === nf) return nf.quad;
  if (!noWorker) try {
    const k = 320 / Math.max(w, h);
    const bmp = await createImageBitmap(v, { resizeWidth:Math.round(w*k), resizeHeight:Math.round(h*k), resizeQuality:'low' });
    const sw = bmp.width, sh = bmp.height;
    worker = worker || new Worker('edge-worker.js');
    const q = await new Promise((ok, no) => {
      const t = setTimeout(() => no(new Error('worker diam')), 3000);
      worker.onmessage = e => { clearTimeout(t); ok(e.data); };
      worker.onerror = e => { clearTimeout(t); no(e); };
      worker.postMessage(bmp, [bmp]);
    });
    fails = 0;
    return q && q.map(p => [p[0] * w/sw, p[1] * h/sh]);
  } catch(e){
    console.warn(e); dropWorker();
    if (++fails < 4) return null; /* bingkai pertama bisa belum siap: coba lagi dulu */
    noWorker = true;
  }
  return detect(v, w, h);
}
/* deteksi berulang selama layar kamera; jepret sendiri bila dokumen diam ~1,2 detik */
function watch(v){
  clearTimeout(timer); live = null;
  let miss = 0, since = 0, ref = null; const start = Date.now();
  const id = ++run, alive = () => id === run && root && step === 'cam' && (v === nf || v.isConnected);
  const tick = async () => {
    if (!alive()) return;
    if (v === nf){ try { await grabFrame(); } catch(e){ console.warn(e); } if (!alive() || busy) return; }
    const w = v.videoWidth, h = v.videoHeight;
    if (w){
      const tol = Math.max(w, h) * .025, far = (a, b) => Math.max(...a.map((p, i) => Math.hypot(p[0]-b[i][0], p[1]-b[i][1])));
      let q = null; try { q = await detectLive(v, w, h); } catch(e){ console.warn(e); }
      if (!alive() || busy) return;
      if (q){
        miss = 0;
        if (!ref || far(q, ref) > tol){ ref = q; since = Date.now(); }
        live = live && far(q, live) < tol*3 ? q.map((p, i) => [live[i][0]*.4 + p[0]*.6, live[i][1]*.4 + p[1]*.6]) : q;
      } else if (++miss > (v === nf ? 6 : 3)){ live = ref = null; }
      const held = ref && !miss ? Date.now() - since : 0;
      const svg = root.querySelector('.live'); svg.setAttribute('viewBox', `0 0 ${w} ${h}`);
      svg.innerHTML = live ? `<polygon points="${live.map(p => p.join(',')).join(' ')}" fill="rgba(46,160,255,.25)" stroke="#2ea0ff" stroke-width="3" vector-effect="non-scaling-stroke"/>` : '';
      root.querySelector('.hint').textContent = !live ? 'Arahkan ke dokumen, latar harus kontras' : auto ? 'Dokumen terdeteksi, tahan diam' : 'Dokumen terdeteksi';
      if (auto && held > 1200 && Date.now() - start > 2000) return act('shoot');
    }
    timer = setTimeout(tick, v === nf ? 30 : 120);
  };
  tick();
}

const el = (html) => { const d = document.createElement('div'); d.innerHTML = html; return d.firstElementChild; };
const toast = m => (window.OfficeNative && window.OfficeNative.toast || alert)(m);
function canvas(w, h){ const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h)); return c; }
function shrink(src, w, h){ const k = Math.min(1, MAX / Math.max(w, h)), c = canvas(w * k, h * k); c.getContext('2d').drawImage(src, 0, 0, c.width, c.height); return c; }
function stop(){ run++; clearTimeout(timer);
  if (native){ native = false; document.documentElement.classList.remove('dscan-cam'); cxPlugin.stop().catch(e => console.warn(e)); } if (stream) stream.getTracks().forEach(t => t.stop()); stream = null; }
function screen(name, title, body, foot){
  step = name;
  root.innerHTML = `<div class="h"><button data-k="back" aria-label="Kembali">&#8592;</button><b>${title}</b></div>${body}<div class="b f-${name}">${foot}</div>`;
}

/* ---------- CameraX (APK): pratinjau asli di belakang WebView; kamera web jadi cadangan ---------- */
let native = false, cxFailed = false, cxPlugin = null;
const nf = document.createElement('canvas'); /* bingkai analisis terakhir */
function camerax(){
  const C = window.Capacitor;
  if (cxFailed || !C || !C.isNativePlatform || !C.isNativePlatform() || !C.isPluginAvailable('AlethraCamera')) return null;
  return cxPlugin || (cxPlugin = C.registerPlugin('AlethraCamera'));
}
async function grabFrame(){
  const f = await cxPlugin.frame(), q = f.quad; /* deteksi sudah dikerjakan di Java */
  nf.videoWidth = f.width; nf.videoHeight = f.height;
  nf.quad = q ? [0,1,2,3].map(i => [q[i*2], q[i*2+1]]) : null;
}
async function cameraNative(cx){
  native = true; nf.videoWidth = 0;
  document.documentElement.classList.add('dscan-cam');
  const r = root.querySelector('.v').getBoundingClientRect(), d = window.devicePixelRatio || 1, mine = run;
  try {
    const info = await cx.start({ x:Math.round(r.left*d), y:Math.round(r.top*d), width:Math.round(r.width*d), height:Math.round(r.height*d) });
    if (mine !== run || !root || step !== 'cam') return;
    root.querySelector('.shut').disabled = false;
    root.querySelector('[data-k=torch]').disabled = !info.torch;
    watch(nf);
  } catch(e){
    console.warn(e);
    if (mine !== run || !root || step !== 'cam') return;
    cxFailed = true; camera(); /* pakai kamera web */
  }
}
async function shootNative(){
  const q = live, w0 = nf.videoWidth, h0 = nf.videoHeight;
  busy = true; run++; clearTimeout(timer);
  try {
    root.querySelector('.shut').disabled = true;
    root.querySelector('.hint').textContent = 'Mengambil gambar, tahan diam…';
    const { path } = await cxPlugin.capture();
    const blob = await (await fetch(window.Capacitor.convertFileSrc(path) + '?t=' + Date.now())).blob();
    const b = await createImageBitmap(blob, { imageOrientation:'from-image' }), img = shrink(b, b.width, b.height); b.close();
    if (!root || step !== 'cam') return;
    const r = img.width / w0, same = w0 && Math.abs(img.width / img.height - w0 / h0) < .03;
    crop(img, same && q ? q.map(p => [p[0]*r, p[1]*r]) : null);
  } catch(e){ toast('Gagal memotret: ' + ((e && e.message) || e)); if (root && step === 'cam') camera(); }
  finally { busy = false; }
}

/* ---------- 1. kamera ---------- */
async function camera(){
  stop();
  screen('cam', 'Pindai Dokumen' + (pages.length ? ` (${pages.length} halaman)` : ''),
    `<div class="v">${camerax() ? '' : '<video autoplay playsinline muted></video>'}<svg class="live"></svg><div class="hint">Membuka kamera…</div></div>`,
    '<button data-k="gallery">Galeri</button><button class="shut" data-k="shoot" aria-label="Jepret" disabled></button><button data-k="torch" disabled>Lampu</button>' +
    `<button data-k="auto"${auto ? ' class="on"' : ''}>Otomatis</button>`);
  const cx = camerax(); if (cx) return cameraNative(cx);
  try {
    const s = await navigator.mediaDevices.getUserMedia({ audio:false, video:{ facingMode:'environment', width:{ ideal:1280 }, height:{ ideal:960 }, frameRate:{ ideal:30 } } });
    if (!root || step !== 'cam'){ s.getTracks().forEach(t => t.stop()); return; }
    stop(); stream = s;
    const v = root.querySelector('video'); v.srcObject = s;
    v.onloadedmetadata = () => { const b = root && root.querySelector('.shut'); if (b) b.disabled = false; watch(v); };
    const cap = s.getVideoTracks()[0].getCapabilities ? s.getVideoTracks()[0].getCapabilities() : {};
    if (cap.torch) root.querySelector('[data-k=torch]').disabled = false;
  } catch(e){ toast('Kamera tidak bisa dibuka. Izinkan akses kamera, atau pilih dari Galeri.'); }
}
function gallery(){
  const i = document.createElement('input'); i.type = 'file'; i.accept = 'image/*';
  i.onchange = async () => {
    if (!i.files[0] || !root) return;
    try { const b = await createImageBitmap(i.files[0], { imageOrientation:'from-image' }); crop(shrink(b, b.width, b.height)); b.close(); }
    catch(e){ toast('Gambar tidak bisa dibaca'); }
  };
  i.click();
}

/* ---------- 2. potong 4 sudut ---------- */
function crop(img, fallback){
  stop(); shot = img;
  const w = img.width, h = img.height;
  let found = null; try { found = detect(img, w, h); } catch(e){ console.warn(e); }
  if (!found && fallback) found = fallback;
  quad = found || [[w*.05,h*.05],[w*.95,h*.05],[w*.95,h*.95],[w*.05,h*.95]];
  screen('crop', found ? 'Periksa sudut, lalu Pakai' : 'Potong: geser keempat sudut', '<div class="v"><div class="crop"></div></div>',
    '<button data-k="retake">Ulangi</button><button data-k="full">Seluruh gambar</button><button class="main" data-k="use">Pakai</button>');
  const box = root.querySelector('.crop'), v = root.querySelector('.v');
  const k = Math.min((v.clientWidth - 36) / w, (v.clientHeight - 36) / h);
  box.style.width = w * k + 'px'; box.style.height = h * k + 'px';
  box.appendChild(img);
  box.insertAdjacentHTML('beforeend', `<svg viewBox="0 0 ${w} ${h}"></svg>`);
  const svg = box.querySelector('svg');
  const draw = () => { svg.innerHTML = `<polygon points="${quad.map(p => p.join(',')).join(' ')}" fill="rgba(196,38,46,.15)" stroke="#ff4d55" stroke-width="${2/k}"/>` +
    quad.map(p => `<circle cx="${p[0]}" cy="${p[1]}" r="${11/k}" fill="#fff" stroke="#c4262e" stroke-width="${3/k}"/>`).join(''); };
  let drag = -1;
  const pos = e => { const r = box.getBoundingClientRect(); return [Math.max(0, Math.min(w, (e.clientX - r.left) / k)), Math.max(0, Math.min(h, (e.clientY - r.top) / k))]; };
  box.onpointerdown = e => { const p = pos(e); let best = 40 / k; drag = -1; quad.forEach((q, i) => { const d = Math.hypot(q[0]-p[0], q[1]-p[1]); if (d < best){ best = d; drag = i; } }); if (drag >= 0) box.setPointerCapture(e.pointerId); };
  box.onpointermove = e => { if (drag >= 0){ quad[drag] = pos(e); draw(); } };
  box.onpointerup = box.onpointercancel = () => { drag = -1; };
  box.redraw = draw; draw();
}
/* luruskan perspektif: homografi persegi tujuan -> segi empat sumber */
function warp(src, q){
  const d = (a, b) => Math.hypot(a[0]-b[0], a[1]-b[1]);
  let W = Math.max(d(q[0],q[1]), d(q[3],q[2])), H = Math.max(d(q[0],q[3]), d(q[1],q[2]));
  const out = canvas(W, H); W = out.width; H = out.height;
  const [[x0,y0],[x1,y1],[x2,y2],[x3,y3]] = q;
  const dx1 = x1-x2, dx2 = x3-x2, dx3 = x0-x1+x2-x3, dy1 = y1-y2, dy2 = y3-y2, dy3 = y0-y1+y2-y3;
  const den = dx1*dy2 - dx2*dy1;
  const g = den ? (dx3*dy2 - dx2*dy3) / den : 0, hh = den ? (dx1*dy3 - dx3*dy1) / den : 0;
  const a = x1-x0+g*x1, b = x3-x0+hh*x3, c = y1-y0+g*y1, e = y3-y0+hh*y3;
  const s = src.getContext('2d').getImageData(0, 0, src.width, src.height).data, sw = src.width, sh = src.height;
  const ctx = out.getContext('2d'), id = ctx.createImageData(W, H), o = id.data;
  for (let y = 0, t = 0; y < H; y++) for (let x = 0; x < W; x++, t += 4){
    const u = (x + .5) / W, v = (y + .5) / H, z = g*u + hh*v + 1;
    const X = Math.max(0, Math.min(sw - 1.001, (a*u + b*v + x0) / z)), Y = Math.max(0, Math.min(sh - 1.001, (c*u + e*v + y0) / z));
    const ix = X | 0, iy = Y | 0, fx = X - ix, fy = Y - iy, p = (iy*sw + ix) * 4, r = p + sw*4;
    for (let j = 0; j < 3; j++) o[t+j] = (s[p+j]*(1-fx) + s[p+4+j]*fx)*(1-fy) + (s[r+j]*(1-fx) + s[r+4+j]*fx)*fy;
    o[t+3] = 255;
  }
  ctx.putImageData(id, 0, 0);
  return out;
}

/* ---------- 3. tinjau ---------- */
/* rata-rata terang di sekitar tiap piksel (citra integral) */
function localMean(gr, W, H){
  const sum = new Float64Array((W+1)*(H+1)), r = Math.max(8, Math.round(W/32));
  for (let y = 0; y < H; y++){ let row = 0; for (let i = 0; i < W; i++){ row += gr[y*W+i]; sum[(y+1)*(W+1)+i+1] = sum[y*(W+1)+i+1] + row; } }
  return i => { const X = i % W, Y = (i / W) | 0, l = Math.max(0, X-r), t = Math.max(0, Y-r), rr = Math.min(W, X+r+1), b = Math.min(H, Y+r+1);
    return (sum[b*(W+1)+rr] - sum[t*(W+1)+rr] - sum[b*(W+1)+l] + sum[t*(W+1)+l]) / ((rr-l)*(b-t)); };
}
/* halaman yang sudah diputar, belum difilter */
function rotated(pg){
  const s = pg.img, side = pg.rot % 180 !== 0, c = canvas(side ? s.height : s.width, side ? s.width : s.height), x = c.getContext('2d');
  x.translate(c.width/2, c.height/2); x.rotate(pg.rot * Math.PI/180); x.drawImage(s, -s.width/2, -s.height/2);
  return c;
}
function filtered(pg){
  const c = rotated(pg), x = c.getContext('2d');
  const W = c.width, H = c.height, id = x.getImageData(0, 0, W, H), p = id.data; /* p menjepit sendiri ke 0..255 */
  if (pg.f === 'bright'){
    for (let i = 0; i < p.length; i += 4) for (let j = 0; j < 3; j++) p[i+j] = (p[i+j] - 128) * 1.15 + 148;
  } else if (pg.f === 'sepia'){
    for (let i = 0; i < p.length; i += 4){
      const R = p[i], G = p[i+1], B = p[i+2];
      p[i] = R*.393 + G*.769 + B*.189; p[i+1] = R*.349 + G*.686 + B*.168; p[i+2] = R*.272 + G*.534 + B*.131;
    }
  } else {
    const gr = new Uint8Array(W*H);
    for (let i = 0; i < gr.length; i++) gr[i] = p[i*4]*.299 + p[i*4+1]*.587 + p[i*4+2]*.114;
    if (pg.f === 'gray') for (let i = 0; i < gr.length; i++) p[i*4] = p[i*4+1] = p[i*4+2] = gr[i];
    else {
      const mean = localMean(gr, W, H);
      for (let i = 0; i < gr.length; i++){
        const m = mean(i);
        if (pg.f === 'bw') p[i*4] = p[i*4+1] = p[i*4+2] = gr[i] < m*.87 ? 0 : 255; /* ambang adaptif agar bayangan tidak menghitam */
        else { const k = 265 / Math.max(80, m); for (let j = 0; j < 3; j++) p[i*4+j] = (p[i*4+j]*k - 128) * 1.2 + 128; } /* dokumen: kertas diputihkan, warna tinta tetap */
      }
    }
  }
  x.putImageData(id, 0, 0);
  return c;
}
/* campur asli + hasil filter sesuai intensitas; out boleh kanvas pratinjau yang sudah ada */
function mix(base, fx, amt, out){
  const x = out.getContext('2d');
  x.globalAlpha = 1; x.drawImage(base, 0, 0);
  x.globalAlpha = amt / 100; x.drawImage(fx, 0, 0); x.globalAlpha = 1;
  return out;
}
function render(pg){
  if (pg.f === 'color') return rotated(pg);
  const base = rotated(pg);
  return mix(base, filtered(pg), pg.amt ?? 100, canvas(base.width, base.height));
}
function review(){
  stop();
  if (!pages.length) return camera();
  cur = Math.max(0, Math.min(pages.length - 1, cur));
  const f = pages[cur].f, fb = (k, t) => `<button data-k="f:${k}" aria-pressed="${f === k}"${f === k ? ' class="on"' : ''}>${t}</button>`;
  const sx = root.querySelector('.seg')?.scrollLeft || 0;
  screen('review', `Tinjau: halaman ${cur+1} dari ${pages.length}`,
    `<div class="v"><div class="pv"></div>${f === 'color' ? '' : `<div class="amt"><output>${pages[cur].amt ?? 100}%</output><input id="dscan-amt" type="range" min="0" max="100" value="${pages[cur].amt ?? 100}" aria-label="Intensitas"></div>`}</div><div class="strip">${pages.map((_, i) => `<button data-k="p:${i}"${i === cur ? ' class="on"' : ''}>${i+1}</button>`).join('')}<button class="add" data-k="add">+ Halaman</button></div>`,
    '<div class="seg">' + fb('color','Original') + fb('bright','Cerah') + fb('doc','Dokumen') + fb('gray','Abu-abu') + fb('bw','Hitam-putih') + fb('sepia','Sepia') + '</div>' +
    '<div class="act"><button data-k="rot" aria-label="Putar" title="Putar"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12a9 9 0 1 1-2.6-6.4L21 8M21 3v5h-5"/></svg></button><button data-k="del" aria-label="Hapus" title="Hapus"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5"/></svg></button><button class="main" data-k="save">Simpan PDF</button></div>');
  const pg = pages[cur], pv = root.querySelector('.pv'), slider = root.querySelector('#dscan-amt');
  if (!slider) pv.appendChild(rotated(pg));
  else {
    /* simpan kedua lapisan agar geseran tidak menghitung ulang filter */
    const base = rotated(pg), fx = filtered(pg), view = mix(base, fx, pg.amt ?? 100, canvas(base.width, base.height));
    pv.appendChild(view);
    slider.style.width = Math.max(40, slider.parentNode.clientHeight - 48) + 'px'; /* panjang lintasan = tinggi kotak */
    slider.oninput = () => { pg.amt = +slider.value; root.querySelector('.amt output').textContent = pg.amt + '%'; mix(base, fx, pg.amt, view); };
  }
  root.querySelector('.seg').scrollLeft = sx;
}

/* ---------- 4. simpan ---------- */
async function save(){
  if (!window.PDFLib) await new Promise((ok, no) => { const s = document.createElement('script'); s.src = 'lib/pdf-lib.min.js'; s.onload = ok; s.onerror = no; document.head.appendChild(s); });
  const doc = await window.PDFLib.PDFDocument.create();
  for (const pg of pages){
    const c = render(pg), img = await doc.embedJpg(c.toDataURL('image/jpeg', .85));
    const W = c.width > c.height ? 841.89 : 595.28, H = W * c.height / c.width;
    doc.addPage([W, H]).drawImage(img, { x:0, y:0, width:W, height:H });
  }
  const data = await doc.saveAsBase64();
  if (await done(data) !== false) close();
}

/* pratinjau ringan, jepretan tajam: resolusi dinaikkan hanya saat menjepret */
async function shoot(){
  if (native) return nf.videoWidth ? shootNative() : undefined;
  const v = root.querySelector('video'); if (!v || !v.videoWidth || !stream) return;
  const w0 = v.videoWidth, h0 = v.videoHeight, q = live;
  busy = true; run++; clearTimeout(timer);
  try {
    root.querySelector('.shut').disabled = true;
    root.querySelector('.hint').textContent = 'Mengambil gambar, tahan diam…';
    try {
      const track = stream.getVideoTracks()[0], torch = root.querySelector('[data-k=torch]').classList.contains('on');
      const hi = { width:{ ideal:2560 }, height:{ ideal:1920 } };
      if (torch) hi.advanced = [{ torch:true }];
      await Promise.race([track.applyConstraints(hi), new Promise(ok => setTimeout(ok, 1200))]);
      for (let i = 0; i < 16 && v.videoWidth === w0; i++) await new Promise(ok => setTimeout(ok, 50));
      if (v.videoWidth !== w0) await new Promise(ok => setTimeout(ok, 350)); /* beri waktu fokus dan cahaya menyesuaikan */
    } catch(e){ console.warn(e); }
    if (!root || step !== 'cam' || !v.videoWidth) return;
    const img = shrink(v, v.videoWidth, v.videoHeight), r = img.width / w0;
    const same = Math.abs(img.width / img.height - w0 / h0) < .02;
    crop(img, same && q ? q.map(p => [p[0]*r, p[1]*r]) : null);
  } finally { busy = false; }
}

async function act(k){
  if (busy) return;
  if (k === 'back') return back();
  if (k === 'gallery') return gallery();
  if (k === 'retake') return camera();
  if (k === 'add') return camera();
  if (k === 'shoot') return shoot();
  if (k === 'auto'){ auto = !auto; root.querySelector('[data-k=auto]').classList.toggle('on', auto); return; }
  if (k === 'torch'){
    const b = root.querySelector('[data-k=torch]'), on = !b.classList.contains('on');
    try { if (native) await cxPlugin.torch({ on }); else await stream.getVideoTracks()[0].applyConstraints({ advanced:[{ torch:on }] }); b.classList.toggle('on', on); } catch(e){ toast('Lampu tidak tersedia'); }
    return;
  }
  if (k === 'full'){ const w = shot.width, h = shot.height; quad = [[0,0],[w,0],[w,h],[0,h]]; root.querySelector('.crop').redraw(); return; }
  if (k[0] === 'p' && k[1] === ':'){ cur = +k.slice(2); return review(); }
  if (k[0] === 'f' && k[1] === ':'){ if (pages[cur].f !== k.slice(2)){ pages[cur].f = k.slice(2); pages[cur].amt = 100; } return review(); }
  if (k === 'rot'){ pages[cur].rot = (pages[cur].rot + 90) % 360; return review(); }
  if (k === 'del'){ pages.splice(cur, 1); return review(); }
  busy = true;
  try {
    if (k === 'use'){ pages.push({ img:warp(shot, quad), rot:0, f:'color' }); cur = pages.length - 1; review(); }
    else if (k === 'save') await save();
  } catch(e){ toast('Gagal: ' + ((e && e.message) || e)); }
  finally { busy = false; }
}

function close(){ stop(); dropWorker(); if (root) root.remove(); root = null; pages = []; shot = null; document.removeEventListener('visibilitychange', vis); }
function vis(){ if (step !== 'cam' || !root) return; if (document.hidden) stop(); else camera(); }
/* tombol Kembali: true bila ditangani */
function back(){
  if (!root) return false;
  if (busy) return true;
  if (step === 'crop') camera();
  else if (step === 'cam' && pages.length) review();
  else if (!pages.length || confirm(`Buang ${pages.length} halaman pindaian?`)) close();
  return true;
}
function open(onDone){
  if (root) return;
  done = onDone; pages = []; cur = 0;
  if (!document.getElementById('dscan-css')){ const s = el(`<style id="dscan-css">${CSS}</style>`); document.head.appendChild(s); }
  root = el('<div id="dscan"></div>');
  root.onclick = e => { const b = e.target.closest('[data-k]'); if (b && !b.disabled) act(b.dataset.k); };
  document.body.appendChild(root);
  document.addEventListener('visibilitychange', vis);
  camera();
}
window.DocScan = { open, back };
})();
