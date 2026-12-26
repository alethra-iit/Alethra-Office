/* Alethra Office - pratinjau isi berkas untuk tampilan "Daftar pratinjau".
   Dimuat bertahap: hanya baris yang terlihat, satu per satu, dan disimpan di memori. */
(function(){
'use strict';
const MAX = 10 * 1048576;            /* berkas lebih besar dari ini hanya menampilkan ikon */
const cache = new Map();             /* kunci berkas -> simpul pratinjau, atau null bila gagal */
let io = null, queue = [], busy = false;

const keyOf = f => f.path + '|' + f.mtime + '|' + f.size;
const libs = {};
function lib(src){
  return libs[src] || (libs[src] = new Promise((ok, err) => {
    const s = document.createElement('script'); s.src = src; s.onload = ok;
    s.onerror = () => { delete libs[src]; s.remove(); err(new Error(src)); };
    document.head.appendChild(s);
  }));
}
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const img = src => { const i = el('img', 'pv-img'); i.alt = ''; i.src = src; return i; };
const xml = async (zip, name) => { const z = zip.file(name); return z ? new DOMParser().parseFromString(await z.async('string'), 'application/xml') : null; };
const tags = (node, name) => [...node.getElementsByTagName('*')].filter(e => e.localName === name);
const textOf = node => tags(node, 't').map(t => t.textContent).join('');

async function pdf(file){
  if (!window.pdfjsLib) await lib('lib/pdf.min.js');
  const P = window.pdfjsLib;
  if (!P.GlobalWorkerOptions.workerSrc) P.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';
  const task = P.getDocument({ data:new Uint8Array(await file.arrayBuffer()), isEvalSupported:false });
  try {
    const page = await (await task.promise).getPage(1);
    const vp = page.getViewport({ scale:360 / page.getViewport({ scale:1 }).width });
    const c = el('canvas'); c.width = Math.round(vp.width); c.height = Math.round(vp.height);
    await page.render({ canvasContext:c.getContext('2d'), viewport:vp }).promise;
    return img(c.toDataURL('image/jpeg', .85));
  } finally { task.destroy(); }
}

async function docx(zip){
  const d = await xml(zip, 'word/document.xml'); if (!d) return null;
  const box = el('div', 'pv-doc');
  for (const p of tags(d, 'p')){
    const t = textOf(p); if (!t.trim()) continue;
    const style = tags(p, 'pStyle')[0];
    const head = style && /^(heading|title|judul)/i.test(style.getAttribute('w:val') || '');
    box.appendChild(el('p', head ? 'h' : '', t.slice(0, 300)));
    if (box.childElementCount >= 24) break;
  }
  return box;
}

async function xlsx(zip){
  const names = Object.keys(zip.files).filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))
    .sort((a, b) => a.match(/\d+/)[0] - b.match(/\d+/)[0]);
  if (!names.length) return null;
  const sst = await xml(zip, 'xl/sharedStrings.xml');
  const strings = sst ? tags(sst, 'si').map(textOf) : [];
  const sheet = await xml(zip, names[0]);
  const ROWS = 14, COLS = 4;
  const grid = Array.from({ length:ROWS }, () => Array(COLS).fill(''));
  for (const c of tags(sheet, 'c')){
    const m = /^([A-Z]+)(\d+)$/.exec(c.getAttribute('r') || ''); if (!m) continue;
    const col = [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1, row = +m[2] - 1;
    if (row >= ROWS || col >= COLS) continue;
    const type = c.getAttribute('t'), v = tags(c, 'v')[0];
    grid[row][col] = type === 's' ? (strings[v ? +v.textContent : -1] || '') : type === 'inlineStr' ? textOf(c) : v ? v.textContent : '';
  }
  const table = el('table', 'pv-xls');
  for (const r of grid){ const tr = table.insertRow(); for (const v of r) tr.insertCell().textContent = v.slice(0, 40); }
  return table;
}

async function pptx(zip){
  const d = await xml(zip, 'ppt/slides/slide1.xml');
  const slide = el('div', 'pv-slide');
  for (const p of d ? tags(d, 'p') : []){
    const t = textOf(p); if (!t.trim()) continue;
    slide.appendChild(el('p', '', t.slice(0, 120)));
    if (slide.childElementCount >= 7) break;
  }
  if (slide.childElementCount) return slide;
  /* slide tanpa teks: pakai gambar mini bawaan berkas bila ada */
  const thumb = zip.file('docProps/thumbnail.jpeg');
  return thumb ? img('data:image/jpeg;base64,' + await thumb.async('base64')) : null;
}

async function build(f, read){
  if (f.size > MAX) return null;
  const file = await read(f);
  if (f.type === 'pdf') return pdf(file);
  if (!window.JSZip) await lib('lib/jszip.min.js');
  const zip = await window.JSZip.loadAsync(await file.arrayBuffer());
  return ({ word:docx, excel:xlsx, ppt:pptx })[f.type](zip);
}

function show(box, node){
  if (!node) return;                 /* tetap tampilkan ikon jenis berkas */
  box.querySelector('.pv-c').replaceChildren(node.cloneNode(true));
  box.classList.add('ok');
}

async function pump(read){
  if (busy) return;
  busy = true;
  while (queue.length){
    const { box, f } = queue.shift();
    if (!box.isConnected) continue;
    const k = keyOf(f);
    if (!cache.has(k)){
      let node = null;
      try { node = await build(f, read); } catch(e){ console.warn('pratinjau:', f.name, e); }
      cache.set(k, node);
      if (cache.size > 200) cache.delete(cache.keys().next().value);
    }
    show(box, cache.get(k));
  }
  busy = false;
}

/* dipanggil setiap kali daftar digambar ulang */
function watch(list, find, read){
  if (io) io.disconnect();
  queue = [];
  const boxes = list.querySelectorAll('.pv');
  if (!boxes.length) return;
  io = new IntersectionObserver(entries => {
    for (const e of entries){
      if (!e.isIntersecting) continue;
      io.unobserve(e.target);
      const f = find(e.target.closest('.row').dataset.p);
      if (!f) continue;
      if (cache.has(keyOf(f))) show(e.target, cache.get(keyOf(f)));
      else queue.push({ box:e.target, f });
    }
    pump(read);
  }, { root:list, rootMargin:'200px 0px' });
  boxes.forEach(b => io.observe(b));
}

window.Previews = { watch };
})();
