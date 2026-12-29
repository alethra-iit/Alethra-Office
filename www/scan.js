/* Pindai dokumen milik Alethra: layar native (ScanActivity: Camera2, deteksi tepi, potong) -> tinjau -> PDF.
   window.DocScan.open(onPdf, onImages), .back() */
(function(){
'use strict';
const CSS = `#dscan{position:fixed;inset:0;z-index:1500;background:#141414;color:#fff;display:flex;flex-direction:column;padding:var(--sat,0px) 0 var(--sab,0px);font:14px system-ui,sans-serif}
#dscan .h{display:flex;align-items:center;gap:12px;padding:10px 12px;min-height:40px}#dscan .h b{flex:1;font-size:16px}
#dscan .h button{display:flex;align-items:center;justify-content:center;width:44px;height:44px;padding:0;background:none}
#dscan button{background:#2c2c2c;color:#fff;border:0;border-radius:12px;padding:10px 14px;font:inherit}
#dscan button.main{background:#c4262e}#dscan button.on{outline:2px solid #ff6b72}#dscan button:disabled{opacity:.4}
#dscan .v{flex:1;min-height:0;position:relative;display:flex;align-items:center;justify-content:center;overflow:hidden}
#dscan .pv canvas,#dscan .pv{max-width:100%;max-height:100%}#dscan .pv{display:flex;align-items:center;justify-content:center;width:92%;height:96%}
#dscan .strip{flex:none;display:flex;gap:8px;overflow-x:auto;padding:8px 12px}#dscan .strip button{flex:none;min-width:44px;height:44px;border:2px solid transparent;outline:0}
#dscan .strip button.on{border-color:#ff6b72}#dscan .strip .add{border:2px dashed #555;background:none}
#dscan .b.f-review{display:flex;flex-direction:column;flex-wrap:nowrap;align-items:stretch;gap:10px;padding:10px 12px 12px;border-top:1px solid #2c2c2c}
#dscan .f-review>div{display:grid;gap:8px;width:100%;max-width:420px;margin:0 auto}
#dscan .f-review button{min-width:0;min-height:44px;padding:8px 4px;white-space:nowrap}
#dscan .f-review>.dseg{display:flex;justify-content:safe center;gap:8px;overflow-x:auto;scrollbar-width:none;width:auto;max-width:none;margin:0 -12px;padding:0 12px}
#dscan .f-review .dseg button{background:#34476b;flex:none;min-height:40px;padding:8px 16px;border-radius:8px;border:2px solid transparent;font-size:13px;outline:0}#dscan .f-review .dseg button.on{border-color:#ff6b72;font-weight:600}
#dscan .amt{position:absolute;right:8px;top:50%;transform:translateY(-50%);width:44px;height:min(260px,calc(100% - 16px));}
#dscan .amt output{position:absolute;top:12px;left:0;right:0;text-align:center;font-size:12px;font-weight:700;text-shadow:0 0 3px #000,0 0 3px #000,0 0 2px #000}
#dscan .amt input{position:absolute;left:50%;top:calc(50% + 12px);height:44px;margin:0;transform:translate(-50%,-50%) rotate(-90deg);touch-action:none;accent-color:#fff;filter:drop-shadow(0 0 2px rgba(0,0,0,.6))}
#dscan .dask{position:absolute;inset:0;z-index:2;background:rgba(0,0,0,.6);display:flex;align-items:center;justify-content:center;padding:24px}
#dscan .dask>div{width:100%;max-width:320px;background:#232323;border-radius:20px;padding:20px}
#dscan .dask b{display:block;font-size:18px}#dscan .dask p{margin:8px 0 20px;color:#bdbdbd;line-height:1.45}
#dscan .dask nav{display:flex;gap:8px}#dscan .dask button{flex:1;min-height:44px;font-weight:600}
#dscan .act{grid-template-columns:52px 52px 52px minmax(0,1fr)}#dscan .act button{display:flex;align-items:center;justify-content:center}#dscan .act .main{font-weight:600}#dscan .h [data-k=name]{width:auto;min-width:56px;gap:4px;padding:0 4px}
#dscan .dask input{box-sizing:border-box;width:100%;margin:12px 0 20px;padding:12px;border:1px solid #555;border-radius:10px;background:#141414;color:#fff;font:inherit;font-size:16px}`;
let root, pages = [], cur = 0, step = '', done, doneImg, name = '', busy = false;

const el = (html) => { const d = document.createElement('div'); d.innerHTML = html; return d.firstElementChild; };
const toast = m => (window.OfficeNative && window.OfficeNative.toast || alert)(m);
function canvas(w, h){ const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h)); return c; }
function screen(kind, title, body, foot, tool = ''){
  step = kind;
  root.innerHTML = `<div class="h"><button data-k="back" aria-label="Kembali"><svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M15 5 8 12l7 7"/></svg></button><b>${title}</b>${tool}</div>${body}<div class="b f-${kind}">${foot}</div>`;
}

/* ---------- 1. kamera dan potong sudut: layar native ---------- */
function blank(msg){
  screen('cam', 'Pindai Dokumen', `<div class="v">${msg}</div>`, '');
}
async function camera(){
  const mine = root;
  blank('Membuka pemindai…');
  busy = true;
  let r = null;
  try {
    r = await window.OfficeNative.DocScan.capture({ pages:pages.length });
    if (r && r.data){
      const img = new Image();
      img.src = 'data:image/jpeg;base64,' + r.data;
      await img.decode();
      if (root !== mine) return;
      const c = canvas(img.naturalWidth, img.naturalHeight);
      c.getContext('2d').drawImage(img, 0, 0);
      pages.push({ img:c, rot:0, f:'color' }); cur = pages.length - 1;
    }
  } catch(e){ toast((e && e.message) || 'Pemindai tidak bisa dibuka'); }
  finally { busy = false; }
  if (root !== mine) return;
  if (pages.length) review(); else close();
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
  if (!pages.length) return camera();
  cur = Math.max(0, Math.min(pages.length - 1, cur));
  const f = pages[cur].f, fb = (k, t) => `<button data-k="f:${k}" aria-pressed="${f === k}"${f === k ? ' class="on"' : ''}>${t}</button>`;
  const sx = root.querySelector('.dseg')?.scrollLeft || 0;
  screen('review', `Tinjau: halaman ${cur+1} dari ${pages.length}`,
    `<div class="v"><div class="pv"></div>${f === 'color' ? '' : `<div class="amt"><output>${pages[cur].amt ?? 100}%</output><input id="dscan-amt" type="range" min="0" max="100" value="${pages[cur].amt ?? 100}" aria-label="Intensitas"></div>`}</div><div class="strip">${pages.map((_, i) => `<button data-k="p:${i}"${i === cur ? ' class="on"' : ''}>${i+1}</button>`).join('')}<button class="add" data-k="add">+ Halaman</button></div>`,
    '<div class="dseg">' + fb('color','Original') + fb('bright','Cerah') + fb('doc','Dokumen') + fb('gray','Abu-abu') + fb('bw','Hitam-putih') + fb('sepia','Sepia') + '</div>' +
    '<div class="act"><button data-k="rot" aria-label="Putar" title="Putar"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="10" width="11" height="11" rx="2"/><path d="M11 4h2a6 6 0 0 1 6 6v4M16 11.5l3 3 3-3"/></svg></button><button data-k="del" aria-label="Hapus" title="Hapus"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5"/></svg></button><button data-k="img" aria-label="Simpan gambar" title="Simpan gambar"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 11V6a3 3 0 0 0-3-3H6a3 3 0 0 0-3 3v12a3 3 0 0 0 3 3h5M3 17l5-5 4 4M18 13v8M14.5 17.5L18 21l3.5-3.5"/><circle cx="14.5" cy="8.5" r="1.5"/></svg></button><button class="main" data-k="save">Simpan PDF</button></div>',
    '<button data-k="name" aria-label="Ubah nama" title="Ubah nama"><svg viewBox="0 0 36 24" width="36" height="24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M19 5H2v14h17M19 5h6M19 19h14v-6M19 2.5v19M17 2.5h4M17 21.5h4M5 15.5L8 8.5l3 7M6.1 13h3.8M13 8.5v7M22.5 16.5l1-3.5 8-8 2.5 2.5-8 8z"/><circle cx="14.8" cy="13.6" r="1.9"/></svg></button>');
  const pg = pages[cur], pv = root.querySelector('.pv'), slider = root.querySelector('#dscan-amt');
  if (!slider) pv.appendChild(rotated(pg));
  else {
    /* simpan kedua lapisan agar geseran tidak menghitung ulang filter */
    const base = rotated(pg), fx = filtered(pg), view = mix(base, fx, pg.amt ?? 100, canvas(base.width, base.height));
    pv.appendChild(view);
    slider.style.width = Math.max(40, slider.parentNode.clientHeight - 48) + 'px'; /* panjang lintasan = tinggi kotak */
    slider.oninput = () => { pg.amt = +slider.value; root.querySelector('.amt output').textContent = pg.amt + '%'; mix(base, fx, pg.amt, view); };
  }
  root.querySelector('.dseg').scrollLeft = sx;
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
  if (await done(data, name) !== false) close();
}
async function saveImages(){
  const images = pages.map(pg => render(pg).toDataURL('image/jpeg', .92).split(',')[1]);
  if (await doneImg(images, name) !== false) close();
}

/* ---------- ubah nama sebelum disimpan ---------- */
function defaultName(){
  const d = new Date(), p = n => String(n).padStart(2, '0');
  return `Pindaian ${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}.${p(d.getMinutes())}`;
}
function askName(){
  root.appendChild(el(`<div class="dask" role="dialog" aria-modal="true" aria-labelledby="dask-t"><div><b id="dask-t">Ubah nama</b><input type="text" aria-label="Nama berkas" autocomplete="off" spellcheck="false"><nav><button data-k="no">Batal</button><button class="main" data-k="name-ok">Simpan nama</button></nav></div></div>`));
  const i = root.querySelector('.dask input');
  i.value = name;
  i.onkeydown = e => { if (e.key === 'Enter') setName(); };
  i.focus(); i.select();
}
function setName(){
  const v = root.querySelector('.dask input').value.replace(/[\\/:*?"<>|]+/g, '').replace(/\.(pdf|jpe?g)$/i, '').replace(/^[.\s]+|\s+$/g, '');
  if (v) name = v;
  root.querySelector('.dask').remove();
}

function ask(){
  root.appendChild(el(`<div class="dask" role="alertdialog" aria-modal="true" aria-labelledby="dask-t"><div><b id="dask-t">Buang pindaian?</b><p>${pages.length} halaman yang belum disimpan akan dihapus.</p><nav><button data-k="no">Batal</button><button class="main" data-k="yes">Buang</button></nav></div></div>`));
}
async function act(k){
  if (busy) return;
  if (k === 'no') return root.querySelector('.dask').remove();
  if (k === 'yes') return close();
  if (k === 'name') return askName();
  if (k === 'name-ok') return setName();
  if (k === 'back') return back();
  if (k === 'add') return camera();
  if (k[0] === 'p' && k[1] === ':'){ cur = +k.slice(2); return review(); }
  if (k[0] === 'f' && k[1] === ':'){ if (pages[cur].f !== k.slice(2)){ pages[cur].f = k.slice(2); pages[cur].amt = 100; } return review(); }
  if (k === 'rot'){ pages[cur].rot = (pages[cur].rot + 90) % 360; return review(); }
  if (k === 'del'){ pages.splice(cur, 1); return review(); }
  busy = true;
  try {
    if (k === 'save') await save();
    if (k === 'img') await saveImages();
  } catch(e){ toast('Gagal: ' + ((e && e.message) || e)); }
  finally { busy = false; }
}

function close(){ if (root) root.remove(); root = null; pages = []; }
/* tombol Kembali: true bila ditangani */
function back(){
  if (!root) return false;
  if (busy) return true;
  const d = root.querySelector('.dask');
  if (d) d.remove(); /* Kembali saat dialog terbuka = Batal */
  else if (step === 'cam' && pages.length) review();
  else if (pages.length) ask();
  else close();
  return true;
}
function open(onPdf, onImages){
  if (root) return;
  if (!window.OfficeNative || !window.OfficeNative.DocScan){ alert('Pemindai hanya tersedia di aplikasi Android'); return; }
  done = onPdf; doneImg = onImages; name = defaultName(); pages = []; cur = 0;
  if (!document.getElementById('dscan-css')){ const s = el(`<style id="dscan-css">${CSS}</style>`); document.head.appendChild(s); }
  root = el('<div id="dscan"></div>');
  root.onclick = e => { const b = e.target.closest('[data-k]'); if (b && !b.disabled) act(b.dataset.k); };
  document.body.appendChild(root);
  camera();
}
window.DocScan = { open, back };
})();
