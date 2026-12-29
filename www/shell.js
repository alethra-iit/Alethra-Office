/* Shell aplikasi: Beranda + tab Word / Excel / PPoint / PDF dengan daftar berkas perangkat.
   Editor tiap format (word/excel/ppt/pdf) dimuat saat berkas dibuka atau dibuat baru. */
(function(){
'use strict';

const N = window.OfficeNative || { isNative:false, paths:{}, toast:function(){} };
const Files = N.Files;
const $ = (s, r) => (r || document).querySelector(s);
const toast = m => N.toast(m);
window.Apps = window.Apps || {};

/* ------------------------------------------------------------------ data dasar */
const FM = {
  word:  { id:'word',  nav:'Word',   name:'Word',       c:'#2b579a', l:'W',   accept:'.docx,.html,.htm,.txt' },
  excel: { id:'excel', nav:'Excel',  name:'Excel',      c:'#217346', l:'X',   accept:'.xlsx,.csv' },
  ppt:   { id:'ppt',   nav:'PPoint', name:'PowerPoint', c:'#d24726', l:'P',   accept:'.pptx' },
  pdf:   { id:'pdf',   nav:'PDF',    name:'PDF',        c:'#c4262e', l:'PDF', accept:'.pdf' }
};
const TYPE_BY_EXT = { docx:'word', xlsx:'excel', pptx:'ppt', pdf:'pdf' };
const MIME = {
  docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf:'application/pdf'
};
const TYPE_LABEL = { docx:'Dokumen Word (.docx)', xlsx:'Lembar kerja Excel (.xlsx)', pptx:'Presentasi PowerPoint (.pptx)', pdf:'Dokumen PDF (.pdf)' };
const KEYS = { files:'ofc.files.v1', favs:'ofc.favs.v1', recents:'ofc.recents.v1', sort:'ofc.sort.v1', updauto:'ofc.updauto.v1', updlast:'ofc.updlast.v1', updskip:'ofc.updskip.v1', view:'ofc.view.v1', toolbar:'ofc.toolbar.v1' };
const PAGE = 300;

const LS = {
  get(k, d){ try{ const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); }catch(e){ return d; } },
  set(k, v){ try{ localStorage.setItem(k, JSON.stringify(v)); }catch(e){} }
};

/* ------------------------------------------------------------------ ikon */
const svg = (body, vb) => `<svg viewBox="${vb || '0 0 24 24'}" xmlns="http://www.w3.org/2000/svg">${body}</svg>`;
const S1 = 'fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"';
const IC = {
  home: svg('<path d="M12 3.2 2.8 11.4h2.6V20h5.1v-5.6h3V20h5.1v-8.6h2.6z" fill="currentColor"/>'),
  word: svg('<rect x="9.5" y="3.5" width="11" height="17" rx="1.6" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M13 8.5h5M13 12h5M13 15.5h5" stroke="currentColor" stroke-width="1.5"/><rect x="2.5" y="7" width="10" height="10" rx="1.4" fill="currentColor"/><text x="7.5" y="14.6" font-size="7.6" font-weight="800" fill="#fff" text-anchor="middle" font-family="Arial,sans-serif">W</text>'),
  excel: svg('<rect x="9.5" y="3.5" width="11" height="17" rx="1.6" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M13 8.5h5M13 12h5M13 15.5h5" stroke="currentColor" stroke-width="1.5"/><rect x="2.5" y="7" width="10" height="10" rx="1.4" fill="currentColor"/><text x="7.5" y="14.6" font-size="7.6" font-weight="800" fill="#fff" text-anchor="middle" font-family="Arial,sans-serif">X</text>'),
  ppt: svg('<circle cx="14.5" cy="12" r="7.3" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M14.5 4.7v7.3h7.3" fill="none" stroke="currentColor" stroke-width="1.6"/><rect x="2.5" y="7" width="10" height="10" rx="1.4" fill="currentColor"/><text x="7.5" y="14.6" font-size="7.6" font-weight="800" fill="#fff" text-anchor="middle" font-family="Arial,sans-serif">P</text>'),
  pdf: svg('<path d="M6.2 20.4c3.4-1.2 6.6-6 7.6-12.4.5-3.2-1.9-3.4-2.1-1-.4 4.7 2.9 8.9 8 8.9 2.2 0 2.1-2-.2-2-3.4 0-9 .9-12.7 7.1-.8 1.2.1 1.9 1 1.4z" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"/>'),
  search: svg(`<circle cx="10.5" cy="10.5" r="6.3" ${S1}/><path d="m15.4 15.4 5 5" ${S1}/>`),
  sort: svg(`<path d="M5.5 5v14M2.5 16l3 3 3-3M11 19V5M8 8l3-3 3 3" ${S1} stroke-width="1.8"/><path d="M14 12.5h3.4v3.4H14zM18.8 12.5h3.4v3.4h-3.4zM14 17.3h3.4v3.4H14zM18.8 17.3h3.4v3.4h-3.4z" fill="currentColor"/>`),
  back: svg(`<path d="M15 5 8 12l7 7" ${S1} stroke-width="2.2"/>`),
  plus: svg(`<path d="M12 5v14M5 12h14" ${S1} stroke-width="2.4"/>`),
  folder: svg(`<path d="M3.5 7.5a1.5 1.5 0 0 1 1.5-1.5h4l2 2.2h8A1.5 1.5 0 0 1 20.5 9.7V17A1.5 1.5 0 0 1 19 18.5H5A1.5 1.5 0 0 1 3.5 17z" ${S1}/>`),
  appicon: svg('<rect x="2" y="2" width="9.6" height="9.6" rx="2" fill="#2b579a"/><text x="6.8" y="9.3" font-size="7.2" font-weight="800" fill="#fff" text-anchor="middle" font-family="Arial,sans-serif">W</text><rect x="12.4" y="2" width="9.6" height="9.6" rx="2" fill="#217346"/><text x="17.2" y="9.3" font-size="7.2" font-weight="800" fill="#fff" text-anchor="middle" font-family="Arial,sans-serif">X</text><rect x="2" y="12.4" width="9.6" height="9.6" rx="2" fill="#d24726"/><text x="6.8" y="19.9" font-size="7.2" font-weight="800" fill="#fff" text-anchor="middle" font-family="Arial,sans-serif">P</text><rect x="12.4" y="12.4" width="9.6" height="9.6" rx="2" fill="#c4262e"/><text x="17.2" y="19.9" font-size="7.2" font-weight="800" fill="#fff" text-anchor="middle" font-family="Arial,sans-serif">F</text>'),
  docs: svg(`<path d="M9 3h7.5L21 7.5V16a1 1 0 0 1-1 1H9a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1zM16 3.5V8h4.500M11 10.500h3.5M11 13.500h6.5M8 7H5a1 1 0 0 0-1 1v12a1 1 0 0 0 1 1h10a1 1 0 0 0 1-1v-.5" ${S1} stroke-width="2"/>`),
  history: svg(`<path d="M3.700 13.500A8.500 8.500 0 1 0 5.200 7.200M4.100 4.500v4.200h4.200M12.200 7.500v4.800l3.300 2" ${S1} stroke-width="2"/>`),
  star: svg(`<path d="m12 3 2.700 5.800 6.300.7-4.700 4.400 1.3 6.3-5.6-3.200-5.6 3.200 1.3-6.3L3 9.500l6.3-.7z" ${S1} stroke-width="2"/>`),
  storage: svg(`<path d="M2.500 6a1.500 1.500 0 0 1 1.5-1.500h4.5c.6 0 1 .3 1.300.8l.9 1.700H20a1.500 1.500 0 0 1 1.5 1.500v10a1.500 1.500 0 0 1-1.5 1.500H4a1.500 1.500 0 0 1-1.500-1.500zM2.500 7h8.200" ${S1}/><path transform="translate(-1.200 -1.800) scale(1.1)" d="M9 17.500a2.200 2.200 0 0 1-.3-4.400 3.400 3.400 0 0 1 6.6 0 2.200 2.200 0 0 1-.3 4.400zM12 12.300v3.200M10.600 14.300l1.4 1.400 1.4-1.400" ${S1} stroke-width="1.150"/>`, `1.5 2 21 20`),
  lock: svg(`<rect x="5" y="10.500" width="14" height="10" rx="2" ${S1} stroke-width="2.6"/><path d="M8 10.500V7.500a4 4 0 0 1 8 0v3M12 14.500v2" ${S1} stroke-width="2.6"/>`),
  dots: svg('<circle cx="12" cy="5.2" r="2" fill="currentColor"/><circle cx="12" cy="12" r="2" fill="currentColor"/><circle cx="12" cy="18.8" r="2" fill="currentColor"/>'),
  inbox: svg('<g fill="none" stroke="currentColor" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"><path d="M70 40V28L54 12H21a5 5 0 0 0-5 5v62a5 5 0 0 0 5 5h22"/><path d="M53 13v16h16M28 40h22M28 52h12M74 74l12 12"/><circle cx="62" cy="62" r="16"/></g>', '0 0 96 96'),
  openwith: svg(`<path d="M11 4.5H5.5a1 1 0 0 0-1 1v13a1 1 0 0 0 1 1h13a1 1 0 0 0 1-1V13M14.5 4.5h5v5M19.5 4.5l-8 8" ${S1}/>`),
  rename: svg(`<path d="M12 7H3.5v10H12M17 7h3.5v10H17M14.5 4.5v15M12 3.5c1.5 0 2.5.4 2.5 1.5 0-1.100 1-1.500 2.5-1.5M12 20.500c1.500 0 2.500-.4 2.500-1.500 0 1.100 1 1.500 2.500 1.500" ${S1}/>`),
  starplus: svg(`<path d="m12 3.5 2.4 5 5.4.7-4 3.8 1 5.4L12 15.7 7.2 18.4l1-5.4-4-3.8 5.4-.7z" ${S1}/><path d="M19 15v6M16 18h6" ${S1}/>`),
  linkplus: svg(`<path d="m10.5 7 2-2a4.2 4.2 0 0 1 6 6l-2 2M13.5 17l-2 2a4.200 4.200 0 0 1-6-6l2-2M9 15l6-6M18.5 15.5v6M15.500 18.500h6" ${S1}/>`),
  share: svg(`<circle cx="6" cy="12" r="3" ${S1}/><circle cx="17" cy="6.2" r="3" ${S1}/><circle cx="17" cy="17.8" r="3" ${S1}/><path d="m8.7 10.6 5.6-3M8.7 13.4l5.6 3" ${S1}/>`),
  bt: svg(`<path d="m6.5 7.5 11 9-5.5 4.5V3l5.5 4.5-11 9" ${S1} stroke-width="2"/>`),
  drive: svg(`<path d="M12.500 19.500H5.500L2.800 15 9.500 3.800h5L21 14.500M12 8.500 8 15h6M18.500 15.500v6M15.500 18.500h6" ${S1}/>`),
  trash: svg(`<path d="M3.500 7h17M8.500 7V3.500h7V7M5.500 7v13.500h13V7M10 11v5.500M14 11v5.500" ${S1}/>`),
  copy: svg(`<rect x="8.5" y="8.5" width="11.5" height="11.5" rx="1.6" ${S1}/><path d="M15.5 5.5V4.8A1.3 1.3 0 0 0 14.2 3.5H4.8A1.3 1.3 0 0 0 3.5 4.8v9.4a1.3 1.3 0 0 0 1.3 1.3h.7" ${S1}/>`),
  info: svg(`<rect x="4.500" y="3.500" width="15" height="17" rx="1.500" ${S1}/><path d="M12 11v5.500M12 7.500v.1" ${S1} stroke-width="2.200"/>`),
  close: svg(`<path d="M6 6l12 12M18 6 6 18" ${S1}/>`),
  mic: svg(`<rect x="9" y="3" width="6" height="11" rx="3" ${S1}/><path d="M5.5 11a6.5 6.5 0 0 0 13 0M12 17.500V21M8.500 21h7" ${S1}/>`),
  check: svg('<path d="m5 12.5 4.5 4.5L19 7.5" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>')
};

/* ------------------------------------------------------------------ util */
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c]));
const extOf = n => { const i = String(n).lastIndexOf('.'); return i >= 0 ? String(n).slice(i + 1).toLowerCase() : ''; };
const dirOf = p => p.slice(0, p.lastIndexOf('/'));
const shortPath = p => String(p || '').replace(/^\/storage\/emulated\/0\/?/, '') || '/';
const nf = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 1 });
function fmtSize(b){
  if (b < 1024) return b + ' B';
  if (b < 1048576) return nf.format(b / 1024) + ' KB';
  if (b < 1073741824) return nf.format(b / 1048576) + ' MB';
  return nf.format(b / 1073741824) + ' GB';
}
const fmtDate = ms => new Date(ms).toLocaleDateString('id-ID', { day:'2-digit', month:'2-digit', year:'numeric' });
const fmtDateTime = ms => new Date(ms).toLocaleString('id-ID', { dateStyle:'long', timeStyle:'short' });
const norm = o => ({ path:o.path, name:o.name, size:+o.size || 0, mtime:+o.mtime || 0, type:TYPE_BY_EXT[o.ext || extOf(o.name)] || null, locked:!!o.locked });

/* ------------------------------------------------------------------ state */
const S = {
  tab:'home', sub:'all', q:'', search:false, folder:null, limit:PAGE,
  sort: LS.get(KEYS.sort, 'date-desc'),
  view: LS.get(KEYS.view, 'list'),
  files: [], favs: new Set(LS.get(KEYS.favs, [])), recents: LS.get(KEYS.recents, {}),
  access: null, scanning:false, inEditor:false, page:null, sel:null /* Set path saat mode pilih */
};
let byPath = new Map();
const indexFiles = () => { byPath = new Map(S.files.map(f => [f.path, f])); };
const saveFavs = () => LS.set(KEYS.favs, [...S.favs]);
const saveRecents = () => LS.set(KEYS.recents, S.recents);
function noteRecent(p){
  S.recents[p] = Date.now();
  const keys = Object.keys(S.recents).sort((a, b) => S.recents[b] - S.recents[a]);
  keys.slice(60).forEach(k => delete S.recents[k]);
  saveRecents();
}

const SORTS = {
  'name-asc':  (a, b) => a.name.localeCompare(b.name, 'id', { sensitivity:'base', numeric:true }),
  'name-desc': (a, b) => b.name.localeCompare(a.name, 'id', { sensitivity:'base', numeric:true }),
  'date-desc': (a, b) => b.mtime - a.mtime,
  'date-asc':  (a, b) => a.mtime - b.mtime,
  'size-desc': (a, b) => b.size - a.size,
  'size-asc':  (a, b) => a.size - b.size
};
const SORT_LABEL = {
  'date-desc':'Terbaru dulu', 'date-asc':'Terlama dulu', 'name-asc':'Nama (A-Z)',
  'name-desc':'Nama (Z-A)', 'size-desc':'Ukuran terbesar', 'size-asc':'Ukuran terkecil'
};

function visible(){
  let a;
  if (S.tab === 'home'){
    if (S.sub === 'recent') a = Object.keys(S.recents).sort((x, y) => S.recents[y] - S.recents[x]).map(p => byPath.get(p)).filter(Boolean);
    else if (S.sub === 'fav') a = [...S.favs].map(p => byPath.get(p)).filter(Boolean);
    else a = S.files.slice();
  } else a = S.files.filter(f => f.type === S.tab);
  if (S.folder) a = a.filter(f => dirOf(f.path) === S.folder);
  const q = S.q.trim().toLowerCase();
  if (q) a = a.filter(f => f.name.toLowerCase().includes(q));
  if (!(S.tab === 'home' && S.sub === 'recent')) a.sort(SORTS[S.sort] || SORTS['date-desc']);
  return a;
}

const VIEW_LABEL = { list:'Daftar', cards:'Daftar kotak', grid2:'Kotak 2 kolom', grid3:'Kotak 3 kolom', preview:'Daftar pratinjau', preview2:'Pratinjau 2 kolom', preview3:'Pratinjau 3 kolom' };

/* ------------------------------------------------------------------ render */
const hdr = $('#hdr'), list = $('#list'), bnav = $('#bnav'), scanbar = $('#scanbar');
const shell = $('#shell'), app = $('#app'), layer = $('#layer'), picker = $('#picker');

/* pilihan tampilan toolbar Beranda (diatur di menu Tentang); bawaan: b */
const TOOLBARS = {
  a:['Dua kelompok', 'Ikon tab dan tombol aksi dipisah garis'],
  b:['Kapsul', 'Tiga tab dalam satu wadah'],
  c:['Dua baris', 'Tab berlabel; daftar berkas sedikit turun'],
  d:['Satu menu pilihan', 'Paling ringkas; pindah tab dua kali ketuk']
};
const toolbarStyle = () => { const v = LS.get(KEYS.toolbar, 'b'); return TOOLBARS[v] ? v : 'b'; };
const SUBS = [['all','docs','Semua dokumen','Semua'], ['recent','history','Terbaru','Terbaru'], ['fav','star','Favorit','Favorit']];

/* gambar mini tiap susunan untuk menu Tentang (hanya hiasan, tidak bisa diketuk) */
function toolbarPreview(k){
  const i = (ic, on) => `<i class="pi${on ? ' on' : ''}">${IC[ic]}</i>`;
  const tabs = i('docs', true) + i('history') + i('star');
  const right = '<i class="psp"></i>' + i('search') + i('sort') + i('appicon');
  const body = k === 'a' ? tabs + '<i class="psp"></i><i class="pln"></i>' + i('search') + i('sort') + i('appicon')
    : k === 'b' ? `<span class="pseg">${tabs}</span>` + right
    : k === 'c' ? '<span class="prow"><b>Alethra Office</b>' + right + '</span><span class="prow">' +
        SUBS.map(x => [x[1], x[3]]).map(([ic, label], n) => `<span class="pchip${n ? '' : ' on'}">${IC[ic]}${label}</span>`).join('') + '</span>'
    : `<span class="pdd">${IC.docs}Semua dokumen ▾</span>` + right;
  return `<span class="pvw pvw-${k}" aria-hidden="true">${body}</span>`;
}

function toolbarMenu(){
  const cur = toolbarStyle();
  layer.innerHTML = '<div class="dim" data-x="1"></div><div class="sheet tb-sheet" role="dialog" aria-label="Tampilan toolbar Beranda">' +
    '<div class="s-t">Tampilan toolbar Beranda</div>' +
    Object.entries(TOOLBARS).map(([k, [name, desc]]) =>
      `<button class="ab-opt${cur === k ? ' on' : ''}" data-hsv="${k}" aria-pressed="${cur === k}">` +
      `<span class="tx"><b>${name}</b><small>${desc}</small></span>${IC.check}${toolbarPreview(k)}</button>`).join('') + '</div>';
}

function viewMenu(){
  const items = SUBS.map(([k, ic, label]) => ({ k, ic, label, on:S.sub === k }));
  layer.innerHTML = '<div class="dim clear" data-x="1"></div><div class="vmenu" role="menu">' +
    items.map((it, i) => `<button class="si${it.on ? ' on' : ''}" role="menuitem" data-i="${i}">${IC[it.ic]}<span class="sl">${it.label}</span></button>`).join('') + '</div>';
  layer.querySelector('.vmenu').style.top = hdr.getBoundingClientRect().bottom - 4 + 'px';
  layer._pick = i => {
    closeLayer();
    S.sub = items[i].k; S.limit = PAGE; render();
  };
}

function renderHeader(){
  delete hdr.dataset.hs;
  if (S.sel){
    hdr.innerHTML = `<button class="ib" data-a="sel-close" aria-label="Batal pilih">${IC.back}</button>` +
      `<h2 class="ptitle" id="selcount">${S.sel.size} dipilih</h2><div class="sp"></div>` +
      `<button class="pill" data-a="sel-all">${IC.check}<span>Semua</span></button>`;
    return;
  }
  if (S.page === 'about'){
    hdr.innerHTML = `<button class="ib" data-a="about-close" aria-label="Kembali">${IC.back}</button><h2 class="ptitle">Tentang</h2>` +
      `<button class="ib" data-a="toolbar-menu" aria-label="Tampilan toolbar Beranda" aria-haspopup="dialog">${svIc(SV_ICON.grid2)}</button>` +
      `<button class="ib${S.folder ? ' flt' : ''}" data-a="folder" aria-label="Lokasi penyimpanan" aria-haspopup="dialog">${IC.storage}</button>`;
    return;
  }
  if (S.search){
    hdr.innerHTML = `<button class="ib" data-a="search-close" aria-label="Kembali">${IC.back}</button>` +
      `<div class="sbox"><input id="q" type="search" placeholder="Cari berkas" value="${esc(S.q)}" autocomplete="off" enterkeyhint="search">` +
      `<button class="clr" data-a="q-clear" aria-label="Hapus teks pencarian">${IC.trash}</button>` +
      `<button class="mic${micOn ? ' on' : ''}" data-a="mic" aria-label="Cari dengan suara" aria-pressed="${micOn}">${IC.mic}</button></div>`;
    return;
  }
  const find = `<button class="ib" data-a="search" aria-label="Cari">${IC.search}</button>` +
    `<button class="ib" data-a="sort" aria-label="Urutkan dan tampilan">${IC.sort}</button>`;
  if (S.tab !== 'home'){
    hdr.innerHTML = `<div class="hl" style="--c:${FM[S.tab].c}">` +
      `<button class="pill fill" data-a="new">${IC.plus}<span>Baru</span></button>` +
      `<button class="pill" data-a="open">${IC.folder}<span>Buka</span></button></div>` +
      '<div class="sp"></div>' + find;
    return;
  }
  /* Beranda: susunan mengikuti pilihan di menu Tentang */
  const style = hdr.dataset.hs = toolbarStyle();
  const about = `<button class="ib lg" data-a="about" aria-label="${updBadge() ? 'Tentang (pembaruan tersedia)' : 'Tentang'}">${IC.appicon}${updBadge() ? '<span class="updtag">Perbarui<i aria-hidden="true">*</i></span>' : ''}</button>`;
  const tabs = labels => SUBS.map(([k, ic, label, short]) =>
      `<button class="st${S.sub === k ? ' on' : ''}" data-sub="${k}" aria-label="${label}">${IC[ic]}${labels ? `<span>${short}</span>` : ''}</button>`).join('');
  const right = '<div class="sp"></div>' + find + about;
  if (style === 'a') hdr.innerHTML = tabs() + '<div class="sp"></div><i class="vline"></i>' + find + about;
  else if (style === 'b') hdr.innerHTML = '<div class="seg">' + tabs() + '</div>' + right;
  else if (style === 'c') hdr.innerHTML = '<div class="hr"><b class="htitle">Alethra Office</b>' + right + '</div>' +
    '<div class="chips">' + tabs(true) + '</div>';
  else {
    const cur = SUBS.find(x => x[0] === S.sub) || SUBS[0];
    hdr.innerHTML = `<button class="vdd${S.folder ? ' flt' : ''}" data-a="viewmenu" aria-haspopup="menu">${IC[cur[1]]}<span class="vdl">${SUBS.map(x => `<span${x === cur ? '' : ' aria-hidden="true"'}>${x[2]}</span>`).join('')}</span><i>▾</i></button>` + right;
  }
}

function renderNav(){
  bnav.hidden = !!S.page;
  /* tombol pindai melayang: hanya di tab PDF beranda */
  const fab = S.tab === 'pdf' && !S.page && !S.sel && !S.search;
  $('#scanfab').hidden = !fab;
  list.classList.toggle('hasfab', fab);
  if (S.page) return;
  if (S.sel){
    const b = (a, ic, label) => `<button class="ni" data-a="${a}"${S.sel.size ? '' : ' disabled'}><span class="pb">${IC[ic]}</span><span>${label}</span></button>`;
    bnav.innerHTML = b('sel-share', 'share', 'Bagikan') + b('sel-move', 'folder', 'Pindahkan') + b('sel-copy', 'copy', 'Salin') +
      b('sel-fav', 'starplus', 'Favorit') + b('sel-del', 'trash', 'Hapus');
    return;
  }
  const items = [['home', 'Beranda', IC.home, '#e0390b']].concat(
    Object.values(FM).map(f => [f.id, f.nav, IC[f.id], f.c]));
  bnav.innerHTML = items.map(([id, label, icon, c]) =>
    `<button class="ni${S.tab === id ? ' on' : ''}" data-tab="${id}" style="--c:${c}"><span class="pb">${icon}</span><span>${label}</span></button>`).join('');
}

function row(f){
  const m = FM[f.type];
  const icon = `<div class="fi${f.type === 'pdf' ? ' pdf' : ''}" style="background:${m.c}">${m.l}${f.locked ? `<span class="lk" role="img" aria-label="Terkunci">${IC.lock}</span>` : ''}</div>`;
  return `<div class="row${S.sel && S.sel.has(f.path) ? ' sel' : ''}" data-p="${esc(f.path)}">` + (S.view.startsWith('preview') ? `<div class="pv"><div class="pv-c"></div>${icon}</div>` : icon) +
    `<div class="fb"><div class="fn">${esc(f.name)}</div><div class="fm"><span>${fmtSize(f.size)}</span><i> | </i><span>${fmtDate(f.mtime)}</span></div></div>` +
    `<button class="dots" data-m="${esc(f.path)}" aria-label="Menu">${IC.dots}</button></div>`;
}

function empty(msg, btn){
  return `<div class="empty">${IC.inbox}${msg ? `<p>${msg}</p>` : ''}${btn || ''}</div>`;
}

function renderList(){
  if (S.page === 'about'){ renderAbout(); return; }
  let html;
  if (!N.isNative){
    html = empty('Daftar berkas tidak tersedia. Gunakan tombol Baru / Buka.');
  } else if (S.access === false){
    html = empty('Izinkan akses ke semua berkas agar dokumen di perangkat Anda tampil di sini.',
      '<button class="btn" data-a="grant">Izinkan akses</button>');
  } else {
    const a = visible();
    if (!a.length){
      html = empty(S.q ? 'Tidak ada berkas yang cocok.' : (S.scanning ? 'Memindai berkas…' : (S.tab === 'home' && S.sub !== 'all' ? '' : 'Belum ada berkas.')));
    } else {
      html = a.slice(0, S.limit).map(row).join('') +
        (a.length > S.limit ? `<button class="more" data-a="more">Tampilkan lebih banyak (${a.length - S.limit})</button>` : '');
    }
  }
  list.dataset.view = VIEW_LABEL[S.view] ? S.view : 'list';
  list.innerHTML = html;
  list.classList.toggle('selecting', !!S.sel);
  /* warna pilihan ikut tab; Beranda memakai warna utama aplikasi */
  const sc = S.tab === 'home' ? '#e0390b' : FM[S.tab].c;
  list.style.setProperty('--sel', sc);
  list.style.setProperty('--selbg', sc + '17');   /* warna sama, tembus pandang */
  window.Previews.watch(list, p => byPath.get(p), fileFromEntry);
  fitNames();
}

/* Nama yang tidak muat dipotong di tengah: awal nama, "…", lalu akhir nama + ekstensi tetap terbaca. */
function fitNames(){
  list.querySelectorAll('.row .fn').forEach(el => {
    const full = el.dataset.full || el.textContent;
    el.textContent = full;
    if (!el.clientHeight || el.scrollHeight <= el.clientHeight + 1) return;
    el.dataset.full = el.title = full;
    const c = Array.from(full), dot = c.lastIndexOf('.');
    const tail = c.slice(Math.max(0, (dot > 0 ? dot : c.length) - 6)).join('');
    let lo = 0, hi = c.length - Array.from(tail).length;
    while (lo < hi){
      const mid = (lo + hi + 1) >> 1;
      el.textContent = c.slice(0, mid).join('').trimEnd() + '…' + tail;
      if (el.scrollHeight <= el.clientHeight + 1) lo = mid; else hi = mid - 1;
    }
    el.textContent = c.slice(0, lo).join('').trimEnd() + '…' + tail;
  });
}
/* hitung ulang bila lebar daftar berubah (putar layar, kembali dari editor) */
let fitWidth = 0;
if (window.ResizeObserver) new ResizeObserver(() => {
  if (list.clientWidth && list.clientWidth !== fitWidth){ fitWidth = list.clientWidth; fitNames(); }
}).observe(list);

function renderScan(){ scanbar.hidden = !S.scanning || !!S.page; }
function render(){ renderHeader(); renderList(); renderNav(); renderScan(); }

/* ------------------------------------------------------------------ cari dengan suara */
let micOn = false, micHooked = false;
function micMark(on){
  micOn = on;
  const b = $('.mic');
  if (b){ b.classList.toggle('on', on); b.setAttribute('aria-pressed', on); }
}
function micStop(){
  if (!micOn) return;
  micMark(false);
  N.Stt.stop().catch(() => {});
}
function micEvent(e){
  if (!micOn) return;
  if (e.type === 'end'){ micMark(false); if (e.error) toast(e.error); return; }
  const i = $('#q'); if (!i) return;
  i.value = S.q = e.text; S.limit = PAGE; renderList();
}
async function micStart(){
  if (!N.Stt){ toast('Pencarian suara hanya tersedia di aplikasi Android'); return; }
  micMark(true);
  const i = $('#q'); if (i) i.blur();   /* tutup keyboard agar hasil terlihat */
  try {
    if (!micHooked){ micHooked = true; await N.Stt.addListener('stt', micEvent); }
    await N.Stt.start();
    if (!micOn) await N.Stt.stop();
  } catch(e){ micMark(false); toast((e && e.message) || 'Gagal memulai mikrofon'); }
}

/* ------------------------------------------------------------------ navigasi */
function setTab(t){
  micStop(); S.page = null; S.sel = null;
  S.tab = t; S.q = ''; S.search = false; S.folder = null; S.limit = PAGE;
  render(); list.scrollTop = 0;
}
function closeSearch(){ micStop(); S.search = false; S.q = ''; S.limit = PAGE; renderHeader(); renderList(); }

function act(a){
  switch (a){
    case 'sel-close': endSelect(); break;
    case 'sel-all': selectAll(); break;
    case 'sel-share': shareSelected(); break;
    case 'sel-move': pickTarget(false); break;
    case 'sel-copy': pickTarget(true); break;
    case 'sel-fav': favSelected(); break;
    case 'sel-del': deleteSelected(); break;
    case 'new': start(S.tab, null); break;
    case 'open': pickFile(S.tab); break;
    case 'search': S.search = true; renderHeader(); { const i = $('#q'); if (i) i.focus(); } break;
    case 'search-close': closeSearch(); break;
    case 'mic': micOn ? micStop() : micStart(); break;
    case 'q-clear': { micStop(); const i = $('#q'); i.value = S.q = ''; S.limit = PAGE; renderList(); i.focus(); } break;
    case 'sort': sortSheet(); break;
    case 'about': openAbout(); break;
    case 'about-close': closeAbout(); break;
    case 'upd-check': updCheck(true); break;
    case 'upd-dl': updDownload(); break;
    case 'upd-cancel': if (N.Updater) N.Updater.cancel().catch(() => {}); break;
    case 'upd-install': updInstall(); break;
    case 'upd-perm': N.Updater.openInstallSettings().catch(e => toast(e.message || 'Pengaturan tidak tersedia')); break;
    case 'upd-skip':
      if (U.rel){ LS.set(KEYS.updskip, U.rel.tag); U.phase = 'skipped'; renderHeader(); renderAbout(); }
      break;
    case 'upd-auto': LS.set(KEYS.updauto, !LS.get(KEYS.updauto, true)); renderAbout(); break;
    case 'folder': folderSheet(); break;
    case 'viewmenu': viewMenu(); break;
    case 'toolbar-menu': toolbarMenu(); break;
    case 'more': S.limit += PAGE; renderList(); break;
    case 'grant':
      N.Files.requestAccess().then(() => toast("Aktifkan 'Izinkan akses semua berkas', lalu kembali ke aplikasi")).catch(e => toast(e.message || 'Gagal'));
      break;
  }
}

shell.addEventListener('click', e => {
  const t = e.target.closest('[data-a],[data-tab],[data-sub],[data-m],.row');
  if (!t) return;
  if (S.sel){
    if (t.classList.contains('row')) return toggleSelect(t);
    if (t.dataset.sub) S.sel = null;   /* pindah subtab = keluar dari mode pilih */
  }
  if (t.dataset.m) return menu(t.dataset.m);
  if (t.dataset.tab) return setTab(t.dataset.tab);
  if (t.dataset.sub){ S.sub = t.dataset.sub; S.limit = PAGE; render(); return; }
  if (t.dataset.a) return act(t.dataset.a);
  if (t.classList.contains('row')){ const f = byPath.get(t.dataset.p); if (f) openEntry(f); }
});
shell.addEventListener('input', e => {
  if (e.target.id === 'q'){ micStop(); S.q = e.target.value; S.limit = PAGE; renderList(); }
});

/* ------------------------------------------------------------------ sheet & dialog */
function closeLayer(){ layer.innerHTML = ''; layer._pick = null; layer._ok = null; }

function sheet(title, items, onPick, cls, head){
  const btn = (it, i) => `<button class="${it.tile ? 'si tile' : 'si'}" data-i="${i}">${it.icon || ''}<span class="sl"><span>${esc(it.label)}</span>${it.sub ? `<small>${esc(it.sub)}</small>` : ''}</span>${it.check ? `<span class="ck">${IC.check}</span>` : ''}</button>`;
  const tiles = items.map((it, i) => it.tile ? btn(it, i) : '').join('');
  layer.innerHTML = `<div class="dim" data-x="1"></div><div class="sheet${cls ? ' ' + cls : ''}">` + (head || '') +
    (title ? `<div class="s-t">${esc(title)}</div>` : '') +
    (tiles ? `<div class="s-tiles">${tiles}</div>` : '') +
    items.map((it, i) => it.tile ? '' : (it.sep ? '<hr class="s-sep">' : '') + btn(it, i)).join('') +
    '</div>';
  layer._pick = i => { closeLayer(); onPick(items[i]); };
}

function dialog(o){
  layer.innerHTML = '<div class="dim" data-x="1"></div><div class="dlg">' +
    `<h3>${esc(o.title)}</h3><div class="dlg-b">${o.html || ''}</div><div class="dlg-a">` +
    (o.cancel === null ? '' : `<button class="tb" data-d="c">${o.cancel || 'Batal'}</button>`) +
    `<button class="tb pri" data-d="ok">${o.ok || 'OK'}</button></div></div>`;
  layer._ok = o.onOk || (() => {});
  const inp = layer.querySelector('input');
  if (inp){ inp.focus(); inp.select(); }
}

async function runOk(){
  const el = layer.querySelector('.dlg'), fn = layer._ok;
  let r;
  try { r = await fn(el); } catch(e){ r = false; }
  if (r !== false) closeLayer();
}

layer.addEventListener('click', e => {
  if (e.target.dataset.x) return closeLayer();
  const svh = e.target.closest('.svh');
  if (svh){ svTab = svh.dataset.svh; return sortSheet(); }
  const hs = e.target.closest('[data-hsv]');
  if (hs){ LS.set(KEYS.toolbar, hs.dataset.hsv); closeLayer(); toast('Toolbar Beranda: ' + TOOLBARS[hs.dataset.hsv][0]); return; }
  const sv = e.target.closest('.sv');
  if (sv) return pickSortView(sv);
  const si = e.target.closest('.si');
  if (si && layer._pick) return layer._pick(+si.dataset.i);
  const d = e.target.closest('[data-d]');
  if (d) return d.dataset.d === 'ok' ? runOk() : closeLayer();
});
layer.addEventListener('keydown', e => { if (e.key === 'Enter' && layer._ok && e.target.tagName === 'INPUT') runOk(); });

/* ikon popup urutkan & tampilan (garis, mengikuti warna teks) */
const svIc = d => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${d}"/></svg>`;
const box = (x, y, w, h) => `M${x} ${y}h${w}v${h}h-${w}z`;
const clock = 'M2.5 12a7 7 0 1 0 14 0a7 7 0 1 0-14 0M9.5 8v4l2.5 2';
const down = 'M20 5v14M17 16l3 3 3-3', up = 'M20 19V5M17 8l3-3 3 3';
const az = 'M3 11l3.5-8 3.5 8M4.3 8h4.4';
const SV_ICON = {
  'date-desc': clock + down, 'date-asc': clock + up,
  'name-asc': az + 'M3 14h7l-7 7h7' + down, 'name-desc': 'M3 3h7l-7 7h7M3 21l3.5-8 3.5 8M4.3 18h4.4' + up,
  'size-desc': 'M3 6h12M3 12h8M3 18h4' + down, 'size-asc': 'M3 6h4M3 12h8M3 18h12' + up,
  list: 'M9 6h12M9 12h12M9 18h12M4 6h.01M4 12h.01M4 18h.01',
  cards: box(3,4,18,6) + box(3,14,18,6),
  grid2: box(3,3,7,7) + box(14,3,7,7) + box(3,14,7,7) + box(14,14,7,7),
  grid3: [3,10,17].map(y => [3,10,17].map(x => box(x,y,4,4)).join('')).join(''),
  preview: box(3,3,7,7) + box(3,14,7,7) + 'M13 5h8M13 8h5M13 16h8M13 19h5',
  preview2: box(3,3,7,12) + box(14,3,7,12) + 'M3 19h7M14 19h7',
  preview3: box(2,4,5,11) + box(9.5,4,5,11) + box(17,4,5,11) + 'M2 19h5M9.5 19h5M17 19h5'
};

/* ikon judul: panah naik-turun dan kotak (tombol pojok kanan atas menggabungkan keduanya) */
const SV_TAB_ICON = {
  sort: svIc('M7 4v16M3 16l4 4 4-4M17 20V4M13 8l4-4 4 4'),
  view: svg('<path d="M13.5 11h3v3h-3zM18.5 11h3v3h-3zM13.5 16h3v3h-3zM18.5 16h3v3h-3z" fill="currentColor"/>', '11.5 9 12 12')
};

/* popup urutkan & tampilan: dua judul di atas, hanya opsi judul terpilih yang tampil. */
let svTab = 'sort';
function sortSheet(){
  const tabs = { sort:'Urutkan berdasarkan', view:'Tampilan daftar berkas' };
  const head = Object.keys(tabs).map(k =>
    `<button class="svh${svTab === k ? ' on' : ''}" role="tab" aria-selected="${svTab === k}" data-svh="${k}">${SV_TAB_ICON[k]}<span>${tabs[k]}</span></button>`).join('');
  const panel = (labels, kind) => `<div class="sv-p${svTab === kind ? ' on' : ''}" role="tabpanel">` +
    Object.keys(labels).map(k => {
      const on = S[kind] === k;
      return `<button class="sv${on ? ' on' : ''}" data-${kind}="${k}" aria-pressed="${on}">${svIc(SV_ICON[k])}<span>${labels[k]}</span>${on ? IC.check : ''}</button>`;
    }).join('') + '</div>';
  const html = `<div class="sv-tabs" role="tablist">${head}</div><div class="sv-body">${panel(SORT_LABEL, 'sort')}${panel(VIEW_LABEL, 'view')}</div>`;
  /* bila popup sudah terbuka, ganti isinya saja agar animasi muncul tidak terulang */
  const open = layer.querySelector('.sheet.sv-sheet');
  if (open) open.innerHTML = html;
  else layer.innerHTML = `<div class="dim" data-x="1"></div><div class="sheet sv-sheet">${html}</div>`;
}
function pickSortView(b){
  const kind = b.dataset.sort ? 'sort' : 'view';
  S[kind] = b.dataset[kind]; LS.set(KEYS[kind], S[kind]); S.limit = PAGE;
  renderList(); list.scrollTop = 0; sortSheet();
}

function folderSheet(){
  /* jumlah berkas mengikuti tab yang sedang dibuka */
  const files = S.tab === 'home' ? S.files : S.files.filter(f => f.type === S.tab);
  const cnt = new Map();
  files.forEach(f => { const d = dirOf(f.path); cnt.set(d, (cnt.get(d) || 0) + 1); });
  const dirs = [...cnt.entries()].sort((a, b) => b[1] - a[1]).slice(0, 40);
  const color = S.tab === 'home' ? '#e0390b' : FM[S.tab].c;
  const item = (dir, icon, name, sub, count) => {
    const on = S.folder === dir;
    return `<button class="loc${on ? ' on' : ''}" data-i="${items.push(dir) - 1}" aria-pressed="${on}">` +
      `<span class="loc-ic">${icon}</span><span class="loc-tx"><b>${esc(name)}</b><small>${esc(sub)}</small></span>` +
      `<span class="loc-n">${count}</span></button>`;
  };
  const items = [];
  const name = d => d === '/storage/emulated/0' ? 'Penyimpanan internal' : (d.split('/').pop() || '/');
  const html = item(null, IC.storage, 'Semua lokasi', `${dirs.length} folder`, files.length) +
    dirs.map(([d, c]) => item(d, IC.folder, name(d), shortPath(d), c)).join('');
  layer.innerHTML = `<div class="dim" data-x="1"></div><div class="sheet loc-sheet" style="--sel:${color};--selbg:${color}17">` +
    `<div class="loc-hd"><i></i><h3>Lokasi penyimpanan</h3></div><div class="loc-body">${html}</div></div>`;
  layer._pick = null;
  layer.querySelector('.loc-body').addEventListener('click', e => {
    const b = e.target.closest('.loc');
    if (!b) return;
    closeLayer();
    S.folder = items[+b.dataset.i]; S.limit = PAGE; S.page = null; render(); list.scrollTop = 0;
    toast(S.folder ? 'Menampilkan folder: ' + name(S.folder) : 'Menampilkan semua lokasi');
  });
}

/* ------------------------------------------------------------------ Tentang (halaman) + pembaruan */
/* Pembaruan lewat GitHub Releases (plugin native Updater), sama seperti Alethra Browser:
   periksa rilis terbaru -> unduh APK -> periksa ukuran/checksum/tanda tangan -> pemasang Android. */
const U = {
  loaded:false, enabled:false, version:'', build:0, metered:false,
  phase:'idle',      /* idle | checking | uptodate | norelease | available | skipped | downloading | installing | started | needperm | badsig | error | unsupported */
  rel:null, err:'', errAct:'upd-check', done:0, total:0
};

const skippedTag = () => LS.get(KEYS.updskip, '');
function updBadge(){ return !!(U.rel && U.rel.available && U.rel.tag !== skippedTag() && U.phase !== 'uptodate'); }
/* nama versi baru dalam format yang sama dengan versi terpasang (mis. 1.0.12 -> 1.0.13) */
function latestName(r){
  if (/\d+$/.test(U.version)) return U.version.replace(/\d+$/, String(r.latestBuild));
  return r.latest || r.tag;
}

async function updInit(){
  if (U.loaded) return;
  if (!N.isNative || !N.Updater){ U.loaded = true; U.phase = 'unsupported'; return; }
  try {
    const i = await N.Updater.info();
    U.enabled = !!i.enabled; U.version = i.version || ''; U.build = +i.build || 0; U.metered = !!i.metered;
    N.Updater.cleanup().catch(() => {});
  } catch(e){ U.phase = 'unsupported'; }
  U.loaded = true;
}

/* manual = true: selalu beri kabar hasilnya dan abaikan "Lewati versi ini" */
async function updCheck(manual){
  if (!N.isNative || !N.Updater) return;
  if (U.phase === 'checking' || U.phase === 'downloading') return;
  await updInit();
  if (!U.enabled){ U.phase = 'unsupported'; if (S.page === 'about') renderAbout(); return; }
  const prevTag = U.rel && U.rel.tag;
  U.phase = 'checking'; U.err = '';
  if (S.page === 'about') renderAbout();
  try {
    const r = await N.Updater.check();
    LS.set(KEYS.updlast, Date.now());
    U.rel = r.available ? r : null;
    if (r.available){
      U.phase = (!manual && r.tag === skippedTag()) ? 'skipped' : 'available';
      if (U.phase === 'available' && !manual && r.tag !== prevTag) toast('Pembaruan tersedia: ' + latestName(r) + '. Buka Tentang untuk memperbarui.');
    } else U.phase = r.norelease ? 'norelease' : 'uptodate';
  } catch(e){
    U.phase = 'error'; U.errAct = 'upd-check'; U.err = (e && e.message) || 'Gagal memeriksa';
    if (!manual) U.phase = 'idle';   /* cek otomatis diam-diam: jangan tampilkan galat */
  }
  if (!S.search) renderHeader();   /* jangan ganggu kotak pencarian yang sedang diketik */
  if (S.page === 'about') renderAbout();
}

/* Cek otomatis: setiap aplikasi dibuka, saat kembali ke aplikasi, dan saat internet tersambung lagi.
   minGap = jeda minimal sejak cek berhasil terakhir (batas GitHub: 60 permintaan per jam per IP). */
async function updAutoCheck(minGap){
  if (!N.isNative || !N.Updater) return;
  await updInit();
  if (!U.enabled || !LS.get(KEYS.updauto, true)) return;
  /* jangan menimpa proses unduh/pasang yang sedang berjalan */
  if (['downloading', 'installing', 'started', 'needperm', 'badsig', 'error'].includes(U.phase)) return;
  if (minGap && Date.now() - LS.get(KEYS.updlast, 0) < minGap) return;
  updCheck(false);
}
const UPD_GAP = 30 * 60 * 1000;
document.addEventListener('visibilitychange', () => { if (!document.hidden) updAutoCheck(UPD_GAP); });
window.addEventListener('online', () => updAutoCheck(U.rel ? UPD_GAP : 0));

async function updDownload(){
  if (!U.rel || U.phase === 'downloading') return;
  U.phase = 'downloading'; U.done = 0; U.total = U.rel.size || 0; U.err = '';
  renderAbout();
  try {
    const r = await N.Updater.download();
    if (r && r.cancelled){ U.phase = 'available'; toast('Unduhan dibatalkan'); renderAbout(); return; }
    U.rel.downloaded = true;
    await updInstall();
  } catch(e){
    U.phase = 'error'; U.errAct = 'upd-dl'; U.err = (e && e.message) || 'Gagal mengunduh';
    renderAbout();
  }
}

async function updInstall(){
  if (!U.rel) return;
  U.phase = 'installing'; renderAbout();
  try {
    const r = await N.Updater.install();
    U.phase = r.status === 'started' ? 'started' : (r.status === 'badsig' ? 'badsig' : 'needperm');
  } catch(e){
    U.phase = 'error'; U.errAct = 'upd-install'; U.err = (e && e.message) || 'Tidak bisa memulai pemasangan';
  }
  renderAbout();
}

if (N.Updater && N.Updater.addListener){
  try {
    N.Updater.addListener('progress', e => {
      U.done = +e.done || 0; U.total = +e.total || U.total;
      if (S.page !== 'about' || U.phase !== 'downloading') return;
      const bar = $('#upbar'), txt = $('#uptxt');
      if (bar) bar.style.width = (U.total ? Math.min(100, U.done / U.total * 100) : 0) + '%';
      if (txt) txt.textContent = dlText();
    });
  } catch(e){}
}
function dlText(){
  return U.total ? `Mengunduh ${fmtSize(U.done)} dari ${fmtSize(U.total)} (${Math.min(100, Math.floor(U.done / U.total * 100))}%)` : `Mengunduh ${fmtSize(U.done)}…`;
}

async function openAbout(){
  micStop(); S.page = 'about'; S.search = false; S.q = '';
  render(); list.scrollTop = 0;
  if (!U.loaded){ await updInit(); if (S.page === 'about') renderAbout(); }
}
function closeAbout(){ S.page = null; render(); }

function updCard(){
  const ic = (cls, body) => `<svg class="${cls}" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">${body}</svg>`;
  const okI = ic('ab-ok', `<circle cx="12" cy="12" r="9.2" ${S1}/><path d="m7.8 12.4 3 3 5.4-5.8" ${S1} stroke-width="2.2"/>`);
  const upI = ic('ab-warn', `<circle cx="12" cy="12" r="9.2" ${S1}/><path d="M12 16.5V8M8.2 11.6 12 7.8l3.8 3.8" ${S1} stroke-width="2.2"/>`);
  const erI = ic('ab-warn', `<circle cx="12" cy="12" r="9.2" ${S1}/><path d="M12 7.5v5.5" ${S1} stroke-width="2.2"/><circle cx="12" cy="16.4" r="1.1" fill="currentColor"/>`);
  const st = (icon, t, sub) => `<div class="ab-st">${icon}<div><div class="tt">${t}</div>${sub ? `<div class="ss">${sub}</div>` : ''}</div></div>`;
  const btn = (a, label, cls) => `<button class="ab-btn${cls ? ' ' + cls : ''}" data-a="${a}">${label}</button>`;
  const last = LS.get(KEYS.updlast, 0);
  const lastTxt = last ? 'Terakhir diperiksa: ' + esc(fmtDateTime(last)) : '';
  const r = U.rel;
  switch (U.phase){
    case 'unsupported':
      return st(erI, 'Pembaruan tidak tersedia', N.isNative ? 'Alamat repositori GitHub tidak diketahui di build ini.' : 'Pembaruan hanya tersedia di aplikasi Android.');
    case 'checking':
      return `<div class="ab-st"><div class="ab-spin"></div><div><div class="tt">Memeriksa pembaruan…</div></div></div>`;
    case 'uptodate':
      return st(okI, 'Alethra Office sudah versi terbaru', lastTxt) + `<div class="ab-acts">${btn('upd-check', 'Periksa lagi', 'ghost')}</div>`;
    case 'norelease':
      return st(erI, 'Rilis tidak ditemukan', 'Pastikan repositori GitHub bersifat publik dan sudah punya Release berisi berkas .apk.') +
        `<div class="ab-acts">${btn('upd-check', 'Coba lagi', 'ghost')}</div>`;
    case 'skipped':
      return st(okI, 'Tidak ada pembaruan yang ditampilkan', `Versi ${esc(latestName(r))} dilewati. ${lastTxt}`) +
        `<div class="ab-acts">${btn('upd-check', 'Periksa pembaruan', 'ghost')}</div>`;
    case 'available': {
      const notes = String(r.notes || '').trim().slice(0, 600);
      return st(upI, 'Pembaruan tersedia: ' + esc(latestName(r)),
          `Versi terpasang: ${esc(U.version)}` + (r.size > 0 ? ` · Ukuran ±${fmtSize(r.size)}` : '') +
          (U.metered ? '<br>Kamu sedang memakai data seluler. Disarankan memakai Wi-Fi.' : '')) +
        (notes ? `<div class="ab-notes">${esc(notes)}</div>` : '') +
        `<div class="ab-acts">${btn('upd-dl', r.downloaded ? 'Pasang sekarang' : 'Unduh & pasang', 'fill')}${btn('upd-skip', 'Lewati versi ini', 'ghost')}</div>`;
    }
    case 'downloading': {
      const pct = U.total ? Math.min(100, U.done / U.total * 100) : 0;
      return `<div class="ab-st"><div class="ab-spin"></div><div><div class="tt">Mengunduh pembaruan ${esc(latestName(r))}</div><div class="ss" id="uptxt">${esc(dlText())}</div></div></div>` +
        `<div class="ab-bar${U.total ? '' : ' ind'}"><i id="upbar" style="width:${pct}%"></i></div>` +
        `<div class="ab-acts">${btn('upd-cancel', 'Batal', 'ghost')}</div>`;
    }
    case 'installing':
      return `<div class="ab-st"><div class="ab-spin"></div><div><div class="tt">Menyiapkan pemasangan…</div></div></div>`;
    case 'started':
      return st(upI, 'Pemasangan dimulai', 'Ikuti petunjuk Android untuk menyelesaikan pembaruan. Jika layar pemasang tidak muncul, ketuk Pasang sekarang.') +
        `<div class="ab-acts">${btn('upd-install', 'Pasang sekarang', 'fill')}</div>`;
    case 'needperm':
      return st(erI, 'Izinkan pemasangan', 'Android perlu izin "Pasang aplikasi tidak dikenal" untuk Alethra Office supaya pembaruan bisa dipasang. Setelah mengizinkan, kembali ke sini; berkas yang sudah diunduh tidak diunduh ulang.') +
        `<div class="ab-acts">${btn('upd-perm', 'Buka pengaturan', 'fill')}${btn('upd-install', 'Pasang sekarang', 'ghost')}</div>`;
    case 'badsig':
      return st(erI, 'Pembaruan dibatalkan', 'Tanda tangan APK ini tidak sama dengan aplikasi yang terpasang, jadi tidak dipasang demi keamanan. Berkas unduhan sudah dihapus.') +
        `<div class="ab-acts">${btn('upd-check', 'Periksa lagi', 'ghost')}</div>`;
    case 'error':
      return st(erI, 'Gagal', esc(U.err)) +
        `<div class="ab-acts">${btn(U.errAct, 'Coba lagi', 'fill')}</div>`;
    default:
      return st(upI, 'Versi ' + esc(U.version || '-'), 'Ketuk untuk memeriksa apakah ada versi yang lebih baru di GitHub Releases.') +
        `<div class="ab-acts">${btn('upd-check', 'Periksa pembaruan', 'fill')}</div>`;
  }
}

function renderAbout(){
  const auto = LS.get(KEYS.updauto, true);
  const canUpd = N.isNative && !!N.Updater;
  list.dataset.view = 'about'; /* lepas tata letak grid milik Beranda */
  list.innerHTML = '<div class="ab">' +
    `<div class="ab-hero">${IC.appicon}<h1>Alethra Office</h1>` +
      `<p>${U.version ? 'Versi ' + esc(U.version) + (U.build ? ' (build ' + U.build + ')' : '') : ''}</p></div>` +
    `<section class="ab-card"><h2>Pembaruan</h2>${updCard()}</section>` +
    (canUpd && U.enabled ?
      `<section class="ab-card"><button class="ab-sw" data-a="upd-auto"><span class="tx"><div class="tt">Periksa pembaruan otomatis</div>` +
      `<div class="ss">Cek versi baru di GitHub Releases saat aplikasi dibuka atau dilanjutkan. Hanya mengirim satu permintaan ke api.github.com.</div></span>` +
      `<span class="tgl${auto ? ' on' : ''}"></span></button></section>` : '') +
    '<section class="ab-card"><h2>Tentang aplikasi</h2>' +
      '<p>Word, Excel, PowerPoint, dan PDF yang berjalan sepenuhnya <b>offline</b> di perangkat Anda.</p>' +
      '<p class="mut">Pembaruan diunduh dari GitHub Releases, diperiksa ukuran, checksum, dan tanda tangannya sebelum dipasang.</p></section>' +
    '</div>';
}

/* ------------------------------------------------------------------ menu berkas */
function menu(p){
  const f = byPath.get(p); if (!f) return;
  const fav = S.favs.has(p);
  const items = [
    { k:'with',  icon:IC.openwith, label:'Buka dengan...', tile:true },
    { k:'share', icon:IC.share,    label:'Bagikan', tile:true },
    { k:'fav',   icon:IC.starplus, label:fav ? 'Hapus dari Favorit' : 'Tambahkan ke Favorit', tile:true },
    { k:'select',icon:IC.check,    label:'Pilih beberapa' },
    { k:'rename',icon:IC.rename,   label:'Ubah Nama' },
    { k:'short', icon:IC.linkplus, label:'Buat jalan pintas' },
    { k:'bt',    icon:IC.bt,       label:'Bagikan melalui Bluetooth' },
    { k:'drive', icon:IC.drive,    label:'Simpan ke Google Drive' },
    { k:'del',   icon:IC.trash,    label:'Hapus' },
    { k:'info',  icon:IC.info,     label:'Detail', sep:true }
  ];
  const m = FM[f.type];
  const head = '<div class="s-head"><i class="s-grip"></i>' +
    `<div class="fi${f.type === 'pdf' ? ' pdf' : ''}" style="background:${m.c}">${m.l}</div>` +
    `<div class="s-file"><div class="s-name">${esc(f.name)}</div><div class="s-meta">${esc(extOf(f.name).toUpperCase())} · ${fmtSize(f.size)}</div></div>` +
    `<button class="s-x" data-x="1" aria-label="Tutup">${IC.close}</button></div>`;
  sheet('', items, it => doMenu(it.k, f), 'fm-sheet', head);

  /* geser kepala popup ke bawah untuk menutup */
  const el = layer.querySelector('.fm-sheet'), hd = el.querySelector('.s-head');
  let y0 = null, dy = 0;
  hd.addEventListener('touchstart', e => { y0 = e.touches[0].clientY; dy = 0; }, { passive:true });
  hd.addEventListener('touchmove', e => {
    if (y0 === null) return;
    dy = Math.max(0, e.touches[0].clientY - y0);
    el.style.transform = `translateY(${dy}px)`;
  }, { passive:true });
  const end = () => { y0 = null; if (dy > 70) closeLayer(); else el.style.transform = ''; };
  hd.addEventListener('touchend', end);
  hd.addEventListener('touchcancel', end);
}

function dropEntry(p){
  S.files = S.files.filter(f => f.path !== p);
  S.favs.delete(p); delete S.recents[p];
  delete N.paths[p.split('/').pop().toLowerCase()];
  indexFiles(); saveFavs(); saveRecents(); LS.set(KEYS.files, S.files); renderList();
}

function movePath(oldP, newP, newName){
  const f = byPath.get(oldP); if (!f) return;
  delete N.paths[f.name.toLowerCase()];
  f.path = newP; f.name = newName;
  if (S.favs.delete(oldP)) S.favs.add(newP);
  if (S.recents[oldP]){ S.recents[newP] = S.recents[oldP]; delete S.recents[oldP]; }
  indexFiles(); saveFavs(); saveRecents(); LS.set(KEYS.files, S.files); renderList();
}

/* ------------------------------------------------------------------ pilih banyak */
let selBusy = false;
function startSelect(p){ S.sel = new Set([p]); render(); }
function endSelect(){ S.sel = null; render(); }
function updateSelect(){ renderHeader(); renderNav(); }
function toggleSelect(el){
  const p = el.dataset.p;
  if (!S.sel.delete(p)) S.sel.add(p);
  el.classList.toggle('sel', S.sel.has(p));
  updateSelect();
}
function selectAll(){
  const all = visible().map(f => f.path);
  S.sel = new Set(all.every(p => S.sel.has(p)) ? [] : all);
  list.querySelectorAll('.row').forEach(el => el.classList.toggle('sel', S.sel.has(el.dataset.p)));
  updateSelect();
}
const selFiles = () => [...S.sel].map(p => byPath.get(p)).filter(Boolean);

list.addEventListener('contextmenu', e => {
  const r = e.target.closest('.row');
  if (!r) return;
  e.preventDefault();
  if (S.sel) return;
  startSelect(r.dataset.p);
  if (navigator.vibrate) navigator.vibrate(25);
});

/* ------------------------------------------------------------------ geser layar untuk pindah menu */
/* geser ke kiri = menu di kanannya, geser ke kanan = menu di kirinya (urutan sama dengan nav bawah) */
let swipe = null;
list.addEventListener('touchstart', e => {
  const t = e.touches[0];
  swipe = e.touches.length === 1 && !S.sel && !S.page && !S.search ? { x:t.clientX, y:t.clientY, at:Date.now() } : null;
}, { passive:true });
list.addEventListener('touchcancel', () => { swipe = null; }, { passive:true });
list.addEventListener('touchend', e => {
  const s = swipe; swipe = null;
  if (!s || S.sel) return;
  const t = e.changedTouches[0], dx = t.clientX - s.x, dy = t.clientY - s.y;
  /* harus cukup jauh, cepat, dan jelas mendatar agar tidak terpicu saat menggulir */
  if (Math.abs(dx) < 60 || Math.abs(dx) < Math.abs(dy) * 1.5 || Date.now() - s.at > 600) return;
  const tabs = ['home', ...Object.keys(FM)], next = tabs[tabs.indexOf(S.tab) + (dx < 0 ? 1 : -1)];
  if (!next) return;
  if (e.cancelable) e.preventDefault();   /* jangan sampai berkas ikut terbuka */
  setTab(next);
  list.animate([{ transform:`translateX(${dx < 0 ? 40 : -40}px)`, opacity:.3 }, { transform:'none', opacity:1 }], { duration:180, easing:'ease-out' });
});

/* jalankan fn satu per satu; yang gagal tetap terpilih */
async function eachSelected(verb, fn){
  if (selBusy) return;
  selBusy = true;
  let ok = 0; const failed = [];
  for (const f of selFiles()){
    try { await fn(f); ok++; } catch(e){ failed.push(f.path); }
  }
  selBusy = false;
  S.sel = failed.length ? new Set(failed.filter(p => byPath.has(p))) : null;
  indexFiles(); saveFavs(); saveRecents(); LS.set(KEYS.files, S.files); render();
  toast(failed.length ? `${ok} berkas ${verb}, ${failed.length} gagal` : `${ok} berkas ${verb}`);
}

function deleteSelected(){
  const n = S.sel.size;
  dialog({
    title:`Hapus ${n} berkas?`, ok:'Hapus',
    html:'<p class="mut">Berkas akan dihapus permanen dari perangkat.</p>',
    onOk: () => {
      eachSelected('dihapus', async f => {
        await Files.delete({ path:f.path });
        S.files = S.files.filter(x => x.path !== f.path);
        S.favs.delete(f.path); delete S.recents[f.path];
        delete N.paths[f.name.toLowerCase()];
      });
    }
  });
}

async function shareSelected(){
  const a = selFiles(); if (!a.length) return;
  try { await Files.shareMany({ paths:a.map(f => f.path) }); }
  catch(e){ toast(e.message || 'Gagal membagikan berkas'); }
}

function favSelected(){
  const a = selFiles();
  const remove = a.every(f => S.favs.has(f.path));
  a.forEach(f => remove ? S.favs.delete(f.path) : S.favs.add(f.path));
  saveFavs(); S.sel = null; render();
  toast(`${a.length} berkas ${remove ? 'dihapus dari' : 'ditambahkan ke'} Favorit`);
}

function transferSelected(dir, copy){
  return eachSelected(copy ? 'disalin' : 'dipindahkan', async f => {
    if (!copy && dirOf(f.path) === dir) return;
    const r = await Files.transfer({ path:f.path, dir, copy });
    if (copy){
      const n = Object.assign({}, f, { path:r.path, name:r.name });
      S.files.push(n); byPath.set(n.path, n);
    } else {
      delete N.paths[f.name.toLowerCase()];
      if (S.favs.delete(f.path)) S.favs.add(r.path);
      if (S.recents[f.path]){ S.recents[r.path] = S.recents[f.path]; delete S.recents[f.path]; }
      f.path = r.path; f.name = r.name;
    }
  });
}

function pickTarget(copy){
  const verb = copy ? 'Salin' : 'Pindahkan';
  const dirs = [...new Set(S.files.map(f => dirOf(f.path)))].sort((a, b) => a.localeCompare(b));
  const items = [{ dir:null, icon:IC.plus, label:'Folder baru di Documents' }].concat(
    dirs.map(d => ({ dir:d, icon:IC.folder, label:d.split('/').pop() || '/', sub:shortPath(d) })));
  sheet(`${verb} ${S.sel.size} berkas ke`, items, it => {
    if (it.dir){ transferSelected(it.dir, copy); return; }
    dialog({
      title:'Folder baru', ok:verb,
      html:'<input class="inp" maxlength="80" autocomplete="off" placeholder="Nama folder">',
      onOk: el => {
        const v = el.querySelector('input').value.replace(/[\\/:*?"<>|]/g, '_').trim();
        if (!v || v === '.' || v === '..') return false;
        transferSelected('/storage/emulated/0/Documents/' + v, copy);
      }
    });
  });
}

/* daftar folder berisi dokumen, untuk pilihan "Simpan di" */
N.docDirs = () => [...new Set(S.files.map(f => dirOf(f.path)))].sort((a, b) => a.localeCompare(b));

async function doMenu(k, f){
  const mime = MIME[extOf(f.name)] || '*/*';
  try {
    switch (k){
      case 'select': startSelect(f.path); break;
      case 'with': await Files.openWith({ path:f.path, mime }); break;
      case 'share': await Files.share({ path:f.path, mime }); break;
      case 'bt': {
        const r = await Files.share({ path:f.path, mime, pkg:'com.android.bluetooth' });
        if (r && r.fallback) toast('Bluetooth tidak ditemukan, pilih aplikasi dari daftar');
        break;
      }
      case 'drive': {
        const r = await Files.share({ path:f.path, mime, pkg:'com.google.android.apps.docs' });
        if (r && r.fallback) toast('Google Drive belum terpasang, pilih aplikasi lain');
        break;
      }
      case 'fav':
        if (S.favs.has(f.path)){ S.favs.delete(f.path); toast('Dihapus dari Favorit'); }
        else { S.favs.add(f.path); toast('Ditambahkan ke Favorit'); }
        saveFavs(); renderList();
        break;
      case 'short': {
        const r = await Files.pinShortcut({ path:f.path, name:f.name });
        toast(r && r.supported ? 'Konfirmasi penambahan jalan pintas di layar utama' : 'Peluncur layar tidak mendukung jalan pintas');
        break;
      }
      case 'rename': {
        const ext = extOf(f.name), base = f.name.slice(0, f.name.length - ext.length - 1);
        dialog({
          title:'Ubah Nama', ok:'Ubah',
          html:`<input class="inp" value="${esc(base)}" maxlength="150" autocomplete="off">`,
          onOk: async el => {
            const v = el.querySelector('input').value.replace(/[\\/:*?"<>|]/g, '_').trim();
            if (!v) return false;
            const nn = v + '.' + ext;
            if (nn === f.name) return;
            try {
              const r = await Files.rename({ path:f.path, newName:nn });
              movePath(f.path, r.path, r.name);
              toast('Nama diubah');
            } catch(e){ toast(e.message || 'Gagal mengubah nama'); return false; }
          }
        });
        break;
      }
      case 'del':
        dialog({
          title:'Hapus berkas?', ok:'Hapus',
          html:`<p>${esc(f.name)}</p><p class="mut">Berkas akan dihapus permanen dari perangkat.</p>`,
          onOk: async () => {
            try { await Files.delete({ path:f.path }); dropEntry(f.path); toast('Berkas dihapus'); }
            catch(e){ toast(e.message || 'Gagal menghapus'); return false; }
          }
        });
        break;
      case 'info':
        dialog({
          title:'Detail', ok:'Tutup', cancel:null,
          html:'<table class="dt">' +
            `<tr><td>Nama</td><td>${esc(f.name)}</td></tr>` +
            `<tr><td>Jenis</td><td>${esc(TYPE_LABEL[extOf(f.name)] || extOf(f.name))}</td></tr>` +
            `<tr><td>Lokasi</td><td>${esc(shortPath(dirOf(f.path)))}</td></tr>` +
            `<tr><td>Ukuran</td><td>${fmtSize(f.size)} (${f.size.toLocaleString('id-ID')} byte)</td></tr>` +
            `<tr><td>Diubah</td><td>${esc(fmtDateTime(f.mtime))}</td></tr></table>`
        });
        break;
    }
  } catch(e){ toast((e && e.message) || 'Terjadi kesalahan'); }
}

/* ------------------------------------------------------------------ editor */
const loaded = {};
function loadModule(id){
  if (window.Apps[id]) return Promise.resolve();
  return loaded[id] || (loaded[id] = new Promise((ok, err) => {
    const s = document.createElement('script');
    s.src = id + '/' + id + '.js'; s.onload = ok;
    s.onerror = () => { delete loaded[id]; err(new Error('Gagal memuat ' + s.src)); };
    document.head.appendChild(s);
  }));
}

/* ---------- berkas terbuka (Word, Excel, PowerPoint). PDF punya daftar sendiri. ---------- */
const DOCS = [];
const appName = d => (d.host.querySelector('.qat .fn')?.textContent || 'Dokumen').replace(/ - (Word|Excel|PowerPoint)/, '');
function showDoc(d){
  for (const h of [...app.children]) h.hidden = h !== d.host;
  S.page = null; S.inEditor = true; shell.hidden = true; app.hidden = false;
  document.title = appName(d); history.replaceState(null, '', '#' + d.id);
  window.dispatchEvent(new Event('resize'));
}
function listDocs(cur){
  const menu = cur.host.querySelector('.menu'); if (!menu) return;
  menu.querySelector('.ofl')?.remove();
  const box = document.createElement('div'); box.className = 'ofl';
  box.innerHTML = '<hr><div class="lbl">Open files</div>';
  for (const d of DOCS.filter(x => x.id === cur.id)){
    const row = document.createElement('div'); row.className = d === cur ? 'of on' : 'of';
    const nm = document.createElement('button'); nm.className = 'ofn'; nm.textContent = appName(d);
    const x = document.createElement('button'); x.className = 'ofx'; x.textContent = '×'; x.setAttribute('aria-label', 'Tutup');
    nm.onclick = e => { e.stopPropagation(); menu.hidden = true; showDoc(d); };
    x.onclick = e => { e.stopPropagation(); closeDoc(d, cur); };
    row.append(nm, x); box.appendChild(row);
  }
  menu.appendChild(box);
}
/* ---------- popup "Tutup berkas?" (dipakai Word, Excel, PowerPoint, PDF) ---------- */
const CLOSE_LOOK = { word:['#2b579a','W'], excel:['#217346','X'], ppt:['#d24726','P'], pdf:['#b30b00','PDF'] };
let closeAsk = null;   /* fungsi pembatal popup yang sedang terbuka */
/* dirty: true = ada perubahan, false = tidak ada, undefined = tidak diketahui */
function askClose({ type, name, dirty }){
  if (closeAsk) return Promise.resolve(false);
  const [color, letter] = CLOSE_LOOK[type], prev = document.activeElement;
  const box = document.createElement('div'); box.className = 'cdlg'; box.style.setProperty('--c', color);
  box.innerHTML = '<div class="cdlg-card" role="alertdialog" aria-modal="true" aria-labelledby="cdlg-t" aria-describedby="cdlg-m">' +
    `<div class="cdlg-ic">${letter}</div><h2 id="cdlg-t">Tutup berkas?</h2><div class="cdlg-n"></div><p id="cdlg-m"></p>` +
    '<div class="cdlg-btns"><button class="no">Batal</button><button class="yes">Tutup</button></div></div>';
  box.querySelector('.cdlg-n').textContent = name;
  box.querySelector('p').textContent = dirty === false ? 'Tidak ada perubahan yang belum disimpan.' : 'Perubahan yang belum disimpan akan hilang.';
  document.body.appendChild(box);
  return new Promise(res => {
    const done = v => { closeAsk = null; box.remove(); if (!v && prev && prev.isConnected) prev.focus(); res(v); };
    closeAsk = () => done(false);
    box.onclick = e => { if (e.target === box || e.target.closest('.no')) done(false); else if (e.target.closest('.yes')) done(true); };
    box.onkeydown = e => {
      e.stopPropagation();
      if (e.key === 'Escape') done(false);
      else if (e.key === 'Tab'){ e.preventDefault(); box.querySelector(document.activeElement.matches('.no') ? '.yes' : '.no').focus(); }
    };
    box.querySelector('.no').focus();
  });
}
window.askClose = askClose;
/* dipakai menu Tampilan > Pindah Jendela: dokumen terbuka dari satu jenis editor */
window.OfficeDocs = { list: (id, host) => DOCS.filter(d => d.id === id).map(d => ({ name: appName(d), on: d.host === host, show: () => showDoc(d) })) };
async function closeDoc(d, cur){
  if (!await askClose({ type:d.id, name:appName(d) }) || !DOCS.includes(d)) return;
  DOCS.splice(DOCS.indexOf(d), 1); d.host.remove();
  if (d !== cur) return listDocs(cur);
  const next = DOCS.filter(x => x.id === d.id).pop();
  if (next){ showDoc(next); listDocs(next); } else goHome();
}
function addDoc(id, host){
  const used = new Set(DOCS.filter(x => x.id === id).map(x => +(x.host.dataset.slot || 0)));
  let slot = 0; while (used.has(slot)) slot++;
  if (slot) host.dataset.slot = slot;
  const d = { id, host }; DOCS.push(d);
  host.addEventListener('click', e => {
    if (e.target.closest('[data-a=menu]')) setTimeout(() => listDocs(d));
    /* "Buka…" menambah dokumen baru, tidak menimpa yang sedang dibuka */
    else if (e.target.closest('.menu [data-a=open]')){ e.stopPropagation(); e.preventDefault(); host.querySelector('.menu').hidden = true; pickFile(id); }
  }, true);
  return d;
}

async function start(id, file){
  try { await loadModule(id); }
  catch(e){ Loader.fail(e.message); return toast(e.message); }
  S.page = null; S.inEditor = true; shell.hidden = true; app.hidden = false;
  for (const h of [...app.children]){ if (DOCS.some(d => d.host === h)) h.hidden = true; else h.remove(); }
  /* Tiap editor dipasang di wadah baru. Editor memasang listener di elemen root-nya;
     bila root dipakai ulang (#app), listener menumpuk tiap kali dokumen dibuka dan satu ketukan
     diproses berkali-kali (ribbon terbuka lalu langsung menutup, tombol catatan terbalik dua kali). */
  const host = document.createElement('div'); host.style.height = '100%'; app.appendChild(host);
  if (id !== 'pdf') addDoc(id, host);
  window.Apps[id].mount(host, { file, onHome:goHome });
  history.replaceState(null, '', '#' + id);
}

/* Edit Data di Excel: editor Excel dibuka sementara di atas Word, dokumen Word tetap utuh.
   done(baris) dipanggil dengan isi A1:G13 Lembar1. Batal tidak memanggil apa pun. */
window.editInExcel = async function(csv, done){
  try { await loadModule('excel'); }
  catch(e){ return toast(e.message); }
  const prev = [...app.children].find(h => !h.hidden);
  const host = document.createElement('div');
  host.style.cssText = 'height:100%;display:flex;flex-direction:column';
  host.innerHTML = '<div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:6px 8px;background:#217346;color:#fff;font:13px sans-serif">' +
    '<span style="flex:1;min-width:140px">Data bagan (A1:G13)</span>' +
    '<button data-x="ok" style="border:0;border-radius:4px;padding:8px 12px;background:#fff;color:#217346;font-weight:700">Perbarui bagan</button>' +
    '<button data-x="no" style="border:1px solid #fff;border-radius:4px;padding:8px 12px;background:none;color:#fff">Batal</button></div>' +
    '<div style="flex:1;min-height:0"></div>';
  if (prev) prev.hidden = true;
  app.appendChild(host);
  const back = () => { host.remove(); if (prev){ prev.hidden = false; history.replaceState(null, '', '#word'); window.dispatchEvent(new Event('resize')); } };
  window.Apps.excel.mount(host.lastChild, { file:new File([csv], 'Data bagan.csv', { type:'text/csv' }), onHome:back });
  const xl = window.__xl;
  history.replaceState(null, '', '#excel');
  window.dispatchEvent(new Event('resize'));
  host.firstChild.onclick = e => {
    const b = e.target.closest('[data-x]'); if (!b) return;
    if (b.dataset.x === 'no') return back();
    if (xl.commitEdit() === false) return;
    const sh = xl.wb().sheets[0];
    const rows = Array.from({ length:13 }, (_, r) => Array.from({ length:7 }, (_, c) => { const v = xl.cellVal(sh, r, c); return v == null || typeof v === 'object' ? '' : String(v); }));
    back(); done(rows);
  };
};

function goHome(){
  app.hidden = true; shell.hidden = false;
  for (const h of [...app.children]) if (!DOCS.some(d => d.host === h)) h.remove();
  S.inEditor = false;
  document.title = 'Alethra Office';
  history.replaceState(null, '', location.pathname);
  render(); rescan();
}

function pickFile(id){
  picker.accept = FM[id].accept;
  picker.onchange = () => { const f = picker.files[0]; picker.value = ''; if (f) start(id, f); };
  picker.click();
}

function b64File(b64, name, mime){
  const bin = atob(b64), u = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
  return new File([u], name, { type:mime || '' });
}

async function fileFromEntry(f){
  const mime = MIME[extOf(f.name)] || '';
  try {
    const r = await fetch(window.Capacitor.convertFileSrc(f.path));
    if (!r.ok) throw new Error('http ' + r.status);
    const b = await r.blob();
    if (!b.size && f.size) throw new Error('kosong');
    return new File([b], f.name, { type:mime, lastModified:f.mtime || Date.now() });
  } catch(e){
    const d = await Files.readFile({ uri:f.path });
    return b64File(d.data, f.name, mime);
  }
}

async function openEntry(f){
  try {
    const id = (micStop(), Loader.begin(f.name, f.type));
    const file = await fileFromEntry(f);
    N.paths[f.name.toLowerCase()] = f.path;
    noteRecent(f.path);
    if (!Loader.alive(id)) return;
    await start(f.type, file);
  } catch(e){ Loader.fail((e && e.message) || String(e)); }
}

/* dibuka dari aplikasi lain / jalan pintas */
const typeFromMime = m => { const k = Object.keys(MIME).find(x => MIME[x] === m); return k ? TYPE_BY_EXT[k] : null; };
async function handleLaunch(r){
  let name = r.name || 'berkas';
  let ext = extOf(name);
  if (!TYPE_BY_EXT[ext] && r.mime){
    const k = Object.keys(MIME).find(x => MIME[x] === r.mime);
    if (k){ ext = k; name += '.' + k; }
  }
  const type = TYPE_BY_EXT[ext] || typeFromMime(r.mime);
  if (!type) return toast('Jenis berkas tidak didukung');
  try {
    const id = Loader.begin(name, type);
    let file;
    if (r.path){
      const f = byPath.get(r.path) || { path:r.path, name, size:0, mtime:0, type };
      file = await fileFromEntry(f);
      N.paths[name.toLowerCase()] = r.path;
      noteRecent(r.path);
    } else {
      const c = await Files.copyToCache({ uri:r.uri, name });
      const res = await fetch(window.Capacitor.convertFileSrc(c.path));
      if (!res.ok) throw new Error('Gagal membaca salinan berkas (' + res.status + ')');
      file = new File([await res.blob()], name, { type:MIME[ext] || '' });
    }
    if (!Loader.alive(id)) return;
    await start(type, file);
  } catch(e){ Loader.fail((e && e.message) || String(e)); }
}
async function checkLaunch(){
  if (!Files) return;
  try { const r = await Files.getLaunch(); if (r && (r.path || r.uri)) handleLaunch(r); } catch(e){}
}

/* ------------------------------------------------------------------ pindai berkas */
let scanning = false;
async function rescan(){
  if (!N.isNative || scanning) return;
  scanning = true;
  const snap = () => JSON.stringify([S.access === false, S.files]), before = snap();
  try {
    S.access = await N.checkAccess();
    if (!S.access){ S.files = []; indexFiles(); render(); return; }
    S.scanning = true; renderScan(); if (!S.files.length) renderList();
    const r = await Files.list();
    S.files = (r.files || []).map(norm).filter(f => f.type);
    indexFiles(); LS.set(KEYS.files, S.files);
  } catch(e){
    if (e && e.code !== 'no_access') toast('Gagal memindai berkas');
  } finally {
    scanning = false; S.scanning = false;
    // Gambar ulang hanya bila ada perubahan, supaya beranda tidak berkedip
    if (!S.inEditor){ if (!S.files.length || snap() !== before) render(); else renderScan(); }
  }
}

/* ------------------------------------------------------------------ pindai dokumen jadi PDF */
async function savePdfScan(data, base){
  const d = new Date(), p = n => String(n).padStart(2, '0');
  const name = `${base || `Pindaian ${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}.${p(d.getMinutes())}`}.pdf`;
  if (!N.isNative){ /* versi web: unduh */
    const a = document.createElement('a'); a.href = 'data:application/pdf;base64,' + data; a.download = name; a.click();
    setTab('pdf');
    return true;
  }
  if (!await N.checkAccess()){
    await Files.requestAccess();
    toast("Aktifkan 'Izinkan akses semua berkas', lalu ketuk Simpan PDF lagi");
    return false;   /* halaman pindaian tetap ada */
  }
  const saved = await Files.writeFile({ name, data });
  window.dispatchEvent(new CustomEvent('office:saved', { detail: saved }));
  setTab('pdf'); /* kembali ke menu PDF tanpa membuka berkasnya */
  return true;
}
/* hasil pindaian sebagai gambar JPEG ke galeri, satu berkas per halaman */
async function saveScanImages(images, base){
  const names = images.map((_, i) => `${base}${images.length > 1 ? ` - ${i + 1}` : ''}.jpg`);
  if (!N.isNative){ /* versi web: unduh */
    images.forEach((data, i) => { const a = document.createElement('a'); a.href = 'data:image/jpeg;base64,' + data; a.download = names[i]; a.click(); });
  } else {
    try {
      for (let i = 0; i < images.length; i++) await N.FileSaver.saveImage({ name:names[i], data:images[i] });
    } catch(e){
      if (!e || e.code !== 'PERMISSION') throw e; /* hanya Android 9 ke bawah */
      await Files.requestAccess();
      toast('Izinkan akses penyimpanan, lalu ketuk Simpan gambar lagi');
      return false;
    }
  }
  setTab('pdf');
  toast('File scan disimpan di galeri');
  return true;
}
/* pilih pemindai: Google (bila didukung) atau bawaan Alethra */
let scanBusy = false, scanDl = false;
const scanBuiltin = () => window.DocScan.open(savePdfScan, saveScanImages);
async function scanGoogle(){
  if (!await N.checkAccess()){   /* minta dulu, agar hasil pindaian tidak hilang */
    await Files.requestAccess();
    toast("Aktifkan 'Izinkan akses semua berkas', lalu ketuk pindai lagi");
    return;
  }
  const r = await N.Scan.scan();
  if (r && !r.cancelled) await savePdfScan(r.data);
}
async function downloadScan(){
  scanDl = true;
  let h, shown = 0;
  toast('Mengunduh pemindai Google…');
  try {
    h = await N.Scan.addListener('scanProgress', e => { if (e.percent >= shown + 25){ shown = e.percent; toast(`Mengunduh pemindai Google… ${e.percent}%`); } });
    await N.Scan.download();
    toast('Pemindai Google siap. Ketuk ikon pindai untuk memakainya.');
  } catch(e){ toast((e && e.message) || 'Unduhan gagal'); }
  finally { if (h) h.remove(); scanDl = false; }
}
async function chooseScanner(){
  if (scanBusy) return;
  scanBusy = true;
  try {
    let state = 'none';   /* none = tidak didukung, missing = perlu diunduh, ready */
    if (N.Scan) try { state = (await N.Scan.status()).installed ? 'ready' : 'missing'; } catch(e){}
    const note = { ready:'Layar dan pemindaian dari Google', missing:scanDl ? 'Sedang diunduh…' : 'Belum terpasang. Ketuk untuk mengunduh (perlu internet)', none:'Tidak didukung di perangkat ini' }[state];
    const box = document.createElement('div'); box.id = 'scanpick';
    box.innerHTML = `<div><b>Pindai dengan</b><button data-s="own">Alethra<small>Deteksi tepi otomatis bawaan Alethra</small></button>` +
      `<button data-s="google"${state === 'none' || scanDl ? ' disabled' : ''}>${state === 'missing' && !scanDl ? 'Unduh pemindai Google' : 'Google'}<small>${note}</small></button></div>`;
    box.onclick = async e => {
      const b = e.target.closest('button');
      if (!b && e.target !== box) return;
      box.remove();
      if (!b) return;
      try {
        if (b.dataset.s === 'own') scanBuiltin();
        else if (state === 'missing') await downloadScan();
        else await scanGoogle();
      } catch(err){ toast((err && err.message) || 'Gagal memindai'); }
    };
    document.body.appendChild(box);
  } finally { scanBusy = false; }
}
$('#scanfab').addEventListener('click', () => { if (!$('#scanpick')) chooseScanner(); });

window.addEventListener('office:saved', e => {
  const d = e.detail || {};
  if (!d.path) return;
  const ex = byPath.get(d.path);
  if (ex){ ex.size = +d.size || ex.size; ex.mtime = +d.mtime || Date.now(); ex.locked = false; }
  else { const o = norm(d); if (o.type) S.files.push(o); }
  indexFiles(); noteRecent(d.path); LS.set(KEYS.files, S.files);
});

/* ------------------------------------------------------------------ tombol Back & siklus hidup */
if (N.App && N.App.addListener){
  N.App.addListener('backButton', () => {
    if (window.DocScan && window.DocScan.back()) return;
    if ($('#scanpick')){ $('#scanpick').remove(); return; }
    if (S.sel && !S.inEditor && !layer.innerHTML){ endSelect(); return; }
    const cd = document.querySelector('.cdlg');
    if (cd){ cd.dispatchEvent(new Event('fpback')); return; }
    if (closeAsk){ closeAsk(); return; }
    const fp = document.querySelector('[data-fpick]');
    if (fp){ fp.dispatchEvent(new Event('fpback')); return; }
    const show = document.querySelector('.pp .show');
    if (show){ show.dispatchEvent(new Event('endshow')); return; }
    if (layer.innerHTML){ closeLayer(); return; }
    if (S.page){ closeAbout(); return; }
    const pen = S.inEditor && document.querySelector('#app > div:not([hidden]) .pd.penmode');
    if (pen){ pen.dispatchEvent(new Event('penstop')); return; }
    if (S.inEditor){ toast('Tekan X untuk kembali ke menu utama'); return; }
    if (S.search){ closeSearch(); return; }
    if (S.tab !== 'home'){ setTab('home'); return; }
    N.App.exitApp();
  });
  N.App.addListener('resume', () => { if (!S.inEditor) rescan(); checkLaunch(); if (U.phase === 'needperm' && U.rel) updInstall(); });
}
if (Files && Files.addListener){ try { Files.addListener('launch', () => checkLaunch()); } catch(e){} }

/* ------------------------------------------------------------------ mulai */
if (N.isNative){
  S.files = LS.get(KEYS.files, []).filter(f => f && f.path && f.type);
  indexFiles();
}
render();
if (N.isNative){ rescan(); checkLaunch(); updAutoCheck(0); }
const h0 = location.hash.slice(1);
if (FM[h0] && !N.isNative) start(h0, null);

})();

/* Satu kartu "Membuka berkas" untuk semua editor */
window.Loader = (() => {
  const COLOR = { word:'#2b579a', excel:'#217346', ppt:'#d24726', pdf:'#b30b00' };
  let el = null, timer = 0, id = 0, busy = false, failed = false;
  const q = s => el.querySelector(s);
  const close = () => { clearTimeout(timer); if (el) el.remove(); el = null; busy = false; };
  function build(name, type){
    const c = COLOR[type] || '#555';
    el = document.createElement('div');
    el.setAttribute('role', 'dialog');
    el.style.cssText = 'position:fixed;inset:0;z-index:2147483000;background:#0005;display:flex;align-items:center;justify-content:center;font:14px system-ui,sans-serif';
    el.innerHTML = `<style>@keyframes ld{from{margin-left:-40%}to{margin-left:100%}}</style><div style="width:min(85vw,340px);box-sizing:border-box;background:#fff;color:#222;border-radius:14px;padding:18px;box-shadow:0 8px 30px #0005"><b class="t" style="font-size:16px">Membuka berkas…</b><div class="n" style="margin-top:4px;color:#666;white-space:nowrap;overflow:hidden;text-overflow:ellipsis"></div><div class="b" style="height:8px;border-radius:4px;background:#e5e5e5;overflow:hidden;margin-top:14px"><i style="display:block;height:100%;width:40%;background:${c};animation:ld 1.1s linear infinite"></i></div><div class="s" style="margin-top:8px;color:#666;overflow-wrap:anywhere">Mohon tunggu</div><div style="text-align:right;margin-top:10px"><button style="border:0;background:none;color:${c};font:600 14px system-ui;padding:8px 4px">Batal</button></div></div>`;
    q('.n').textContent = name;
    q('button').onclick = () => { const stop = !failed; id++; close(); if (stop) goHome(); };
  }
  function begin(name, type){
    if (busy) return id;
    close(); busy = true; failed = false; build(name, type);
    timer = setTimeout(() => el && document.body.appendChild(el), 400);
    return ++id;
  }
  function progress(i, n, unit){
    if (!el) return;
    const bar = q('.b i'), pct = Math.round(i / n * 100);
    bar.style.animation = 'none'; bar.style.width = pct + '%';
    q('.s').textContent = `Memuat ${unit} ${i} dari ${n} (${pct}%)`;
  }
  function fail(msg){
    if (!el) return;
    failed = true; busy = false; clearTimeout(timer);
    q('.t').textContent = 'Gagal membuka berkas'; q('.s').textContent = msg;
    q('.b').style.display = 'none'; q('button').textContent = 'Tutup';
    document.body.appendChild(el);
  }
  async function run(name, type, fn){
    const mine = begin(name, type);
    try { await fn(); } catch(e){ if (mine === id) fail((e && e.message) || String(e)); return; }
    if (mine === id && !failed) requestAnimationFrame(() => requestAnimationFrame(() => { if (mine === id) close(); }));
  }
  return { begin, progress, fail, run, hide: close, alive: n => n === id };
})();
