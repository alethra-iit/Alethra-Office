/* Tab Tampilan Word: menu "Pindah Jendela" dan "Makro" (gaya Word 2013).
   Makro di sini bukan VBA: yang direkam adalah perintah pita, pilihan font/ukuran/warna, dan ketikan,
   lalu dijalankan ulang berurutan. Disimpan di perangkat, tidak ikut ke dalam berkas .docx. */
window.WordMacro = function (ctx) {
  const { root, wd, page, exec, acts, sels, CMDS, setSel, openWP, closeWP, toast, getName } = ctx;
  const KEY = 'wd.macros', UNTITLED = 'Dokumen1.docx';
  const esc = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  /* pintasan wajib memakai Ctrl/Alt atau tombol F agar tidak mengganggu mengetik */
  const combo = e => {
    if (['Control', 'Alt', 'Shift', 'Meta', 'AltGraph', 'Tab', 'Escape'].includes(e.key)) return '';
    const k = /^(Key|Digit)/.test(e.code) ? e.code.replace(/^(Key|Digit)/, '') : e.key === ' ' ? 'Space' : e.key.length === 1 ? e.key.toUpperCase() : e.key;
    if (!(e.ctrlKey || e.metaKey || e.altKey || /^F\d+$/.test(k))) return '';
    return [(e.ctrlKey || e.metaKey) && 'Ctrl', e.altKey && 'Alt', e.shiftKey && 'Shift', k].filter(Boolean).join('+');
  };

  /* ---------- penyimpanan ---------- */
  /* selalu dibaca ulang: beberapa dokumen bisa terbuka dan berbagi penyimpanan ini */
  let db = { normal: [], docs: {} };
  const load = () => { try { const v = JSON.parse(localStorage.getItem(KEY)); if (v && Array.isArray(v.normal)) db = { normal: v.normal, docs: v.docs || {} }; } catch (e) {} return db; };
  const save = () => { try { localStorage.setItem(KEY, JSON.stringify(db)); } catch (e) { toast('Makro tidak bisa disimpan di perangkat'); } };
  /* dokumen yang belum diberi nama menyimpan makronya di memori sampai disimpan */
  let mem = [];
  const untitled = () => getName() === UNTITLED;
  const docList = () => (untitled() ? mem : load().docs[getName()] || []);
  const listOf = where => (where === 'normal' ? load().normal : docList());
  const setList = (where, list) => {
    if (where !== 'normal' && untitled()) mem = list;
    else {
      load();
      if (where === 'normal') db.normal = list;
      else if (list.length) db.docs[getName()] = list; else delete db.docs[getName()];
      save();
    }
    drawButtons();
  };
  const all = () => [...docList().map(m => [m, 'doc']), ...db.normal.map(m => [m, 'normal'])];
  const docTitle = () => getName().replace(/\.docx$/i, '');

  /* ---------- perintah yang bisa direkam ---------- */
  const EXTRA = ['grow', 'shrink', 'style', 'pagebreak', 'blankpage', 'marks', 'ruler', 'vgrid', 'vnav', 'vsplit', 'vw', 'zoom',
    'keepnext', 'brkbefore', 'ctxsp', 'pdist', 'cshd', 'cbdr', 'copy', 'cut', 'paste', 'fwd', 'bwd'];
  const canRec = k => CMDS.has(k) || (EXTRA.includes(k) && !!acts[k]);
  /* tombol yang hanya membuka menu/panel/dialog: tidak direkam dan tidak perlu diberi tahu */
  const QUIET = ['macros', 'winsw', 'mrun', 'menu', 'panduan', 'options', 'save', 'home'];
  const SEL_SKIP = ['cpart', 'sfill', 'sline', 'slw'];
  const titleOf = k => {
    const b = root.querySelector(`.ribbon [data-a="${k}"],.qat [data-a="${k}"],.ribbon [data-dd="${k}"],.ribbon [data-cp="${k}"]`);
    if (!b) return k;
    if (k.startsWith('style:')) return 'Gaya ' + (b.querySelector('small') || b).textContent;
    return (b.title || b.textContent || k).replace(/\s*\(Ctrl[^)]*\)/, '').trim();
  };
  const label = s => s[0] === 'a' ? titleOf(s[1])
    : s[0] === 's' ? `${titleOf(s[1])}: ${s[2]}`
    : s[0] === 't' ? `Ketik "${s[1]}"`
    : { p: 'Enter (paragraf baru)', br: 'Baris baru', d: 'Hapus mundur', fd: 'Hapus maju' }[s[0]] || s[0];

  /* ---------- perekaman ---------- */
  let rec = null, playing = false, step = null;
  const push = s => {
    const last = rec.steps[rec.steps.length - 1];
    if (s[0] === 't' && last && last[0] === 't') last[1] += s[1];
    /* pemilih warna mengirim banyak peristiwa: simpan yang terakhir saja */
    else if (s[0] === 's' && last && last[0] === 's' && last[1] === s[1]) last[2] = s[2];
    else rec.steps.push(s);
  };
  const active = () => rec && !rec.paused && !playing;
  const recCmd = full => {
    if (!active()) return;
    const k = full.split(':')[0];
    if (canRec(k)) push(['a', full]);
    else if (!QUIET.includes(k)) toast('Perintah ini tidak ikut direkam');
  };
  const recSel = (n, v) => { if (active() && !SEL_SKIP.includes(n)) push(['s', n, v]); };

  page.addEventListener('beforeinput', e => {
    if (!active()) return;
    const t = e.inputType;
    if (t === 'insertText' || t === 'insertReplacementText') { const d = e.data || (e.dataTransfer && e.dataTransfer.getData('text/plain')); if (d) push(['t', d]); }
    else if (t === 'insertParagraph') push(['p']);
    else if (t === 'insertLineBreak') push(['br']);
    else if (t === 'deleteContentBackward' || t === 'deleteContentForward') {
      const last = rec.steps[rec.steps.length - 1];
      if (t === 'deleteContentBackward' && last && last[0] === 't') { last[1] = last[1].slice(0, -1); if (!last[1]) rec.steps.pop(); }
      else push([t === 'deleteContentBackward' ? 'd' : 'fd']);
    } else {
      const c = { formatBold: 'bold', formatItalic: 'italic', formatUnderline: 'underline', historyUndo: 'undo', historyRedo: 'redo' }[t];
      if (c) push(['a', c]);
    }
  });
  /* keyboard Android mengetik lewat komposisi: ambil hasil akhirnya */
  page.addEventListener('compositionend', e => { if (active() && e.data) push(['t', e.data]); });

  /* ---------- menjalankan ---------- */
  const locked = () => !page.isContentEditable;
  function play(s) {
    if (s[0] === 'a') { const [k, v] = s[1].split(':'); if (CMDS.has(k)) exec(k); else if (acts[k]) acts[k](v); }
    else if (s[0] === 's') { if (sels[s[1]]) { setSel(s[1], s[2]); const el = root.querySelector(`input[data-s="${s[1]}"]`); if (el) el.value = s[2]; sels[s[1]](s[2]); } }
    else if (s[0] === 't') exec('insertText', s[1]);
    else exec({ p: 'insertParagraph', br: 'insertLineBreak', d: 'delete', fd: 'forwardDelete' }[s[0]]);
  }
  function safePlay(s) { playing = true; try { play(s); return true; } catch (e) { toast('Langkah gagal: ' + label(s)); return false; } finally { playing = false; } }
  function run(m) {
    if (rec) return toast('Hentikan perekaman dahulu');
    if (locked()) return toast('Dokumen sedang dalam mode baca');
    if (!m.steps.length) return toast('Makro ini belum berisi langkah');
    for (const s of m.steps) if (!safePlay(s)) return;
    toast('Makro dijalankan: ' + m.name);
  }

  /* ---------- bilah kecil saat merekam / melangkah ---------- */
  let pill = null;
  function drawPill() {
    if (pill) { pill.remove(); pill = null; }
    if (!rec && !step) return;
    pill = document.createElement('div'); pill.className = 'mcpill';
    pill.innerHTML = rec
      ? `<i class="${rec.paused ? 'off' : ''}"></i><span>${rec.paused ? 'Dijeda' : 'Merekam'}: ${esc(rec.name)}</span><button data-x="pause">${rec.paused ? 'Lanjutkan' : 'Jeda'}</button><button data-x="stop">Berhenti</button>`
      : `<span>Langkah ${step.i + 1}/${step.m.steps.length}: ${esc(label(step.m.steps[step.i]))}</span><button data-x="next">Langkah</button><button data-x="rest">Sisanya</button><button data-x="end">Batal</button>`;
    /* jangan memindahkan kursor dari dokumen */
    pill.addEventListener('pointerdown', e => e.preventDefault());
    pill.addEventListener('click', e => {
      const x = e.target.closest('[data-x]'); if (!x) return; e.stopPropagation();
      const k = x.dataset.x;
      if (k === 'pause') pauseRec();
      else if (k === 'stop') stopRec();
      else {
        if (k === 'next') { if (!safePlay(step.m.steps[step.i]) || ++step.i >= step.m.steps.length) step = null; }
        else { if (k === 'rest') step.m.steps.slice(step.i).every(safePlay); step = null; }
        drawPill();
      }
    });
    wd.appendChild(pill);
  }
  const pauseRec = () => { if (!rec) return; rec.paused = !rec.paused; drawPill(); };
  function stopRec() {
    if (!rec) return;
    const { name, desc, steps, key, btn, where } = rec; rec = null; drawPill();
    if (!steps.length) return toast('Tidak ada perintah yang terekam');
    /* satu pintasan hanya untuk satu makro */
    if (key) for (const w of ['normal', 'doc']) if (listOf(w).some(m => m.key === key)) setList(w, listOf(w).map(m => (m.key === key ? { ...m, key: '' } : m)));
    setList(where, [...listOf(where).filter(m => m.name.toLowerCase() !== name.toLowerCase()), { name, desc, steps, key, btn }]);
    toast(`Makro tersimpan: ${name} (${steps.length} langkah)`);
  }

  /* tombol makro di grup Makro, dan pintasan papan tombol */
  function drawButtons() {
    const g = root.querySelector('[data-pane=view] [data-a=macros]'); if (!g) return;
    root.querySelectorAll('.mcbtn').forEach(x => x.remove());
    const list = all().filter(([m], i, a) => m.btn && a.findIndex(([x]) => x.name === m.name) === i); if (!list.length) return;
    const box = document.createElement('div'); box.className = 'rows mcbtn';
    box.innerHTML = list.slice(0, 3).map(([m]) => `<button class="b rw" title="Jalankan makro ${esc(m.name)}" data-a="mrun:${esc(m.name)}"><em>▶</em><span class="lbl">${esc(m.name)}</span></button>`).join('');
    g.after(box);
  }
  wd.addEventListener('keydown', e => {
    if (!e.target.closest('.page')) return;
    const kc = combo(e); if (!kc) return;
    const hit = all().find(([m]) => m.key === kc); if (!hit) return;
    e.preventDefault(); e.stopPropagation(); run(hit[0]);
  }, true);

  /* ---------- kerangka dialog gaya Windows ---------- */
  function win(title, html, cls) {
    closeWP(); window.kbHide && window.kbHide();
    const d = document.createElement('div'); d.className = 'ov mcov';
    d.innerHTML = `<div class="mcd ${cls || ''}" role="dialog" aria-label="${title}"><header><b>${title}</b><button type="button" class="mch" aria-label="Bantuan">?</button><button type="button" class="mcx" aria-label="Tutup">✕</button></header><div class="mcb">${html}</div></div>`;
    wd.appendChild(d);
    d.querySelector('.mcx').onclick = () => d.remove();
    d.querySelector('.mch').onclick = () => toast('Makro merekam perintah pita dan ketikan, lalu menjalankannya ulang. Kode VBA tidak didukung.');
    d.addEventListener('keydown', e => { if (e.key === 'Escape') { e.stopPropagation(); d.remove(); } });
    return d;
  }
  /* kotak pilihan dengan daftar turun seperti di Word */
  function combobox(box, options, value, onChange) {
    let v = value;
    const text = () => (options.find(o => o[0] === v) || options[0])[1];
    box.innerHTML = '<button type="button" class="mcsel" aria-haspopup="listbox"><span></span><i>⌄</i></button><div class="mclist" role="listbox" hidden></div>';
    const b = box.firstChild, l = box.lastChild;
    const paint = () => { b.firstChild.textContent = text(); l.innerHTML = options.map(o => `<div role="option" data-v="${o[0]}" class="${o[0] === v ? 'on' : ''}">${esc(o[1])}</div>`).join(''); };
    b.onclick = () => { l.hidden = !l.hidden; if (!l.hidden) l.scrollIntoView({ block: 'nearest' }); };
    l.onclick = e => { const o = e.target.closest('[data-v]'); if (!o) return; v = o.dataset.v; l.hidden = true; paint(); onChange && onChange(v); };
    box.closest('.mcd').addEventListener('click', e => { if (!box.contains(e.target)) l.hidden = true; });
    paint();
    return () => v;
  }
  const badName = n => !/^\p{L}[\p{L}\p{N}_]{0,79}$/u.test(n);
  const nextName = () => { let i = 1; while (all().some(([m]) => m.name === 'Makro' + i)) i++; return 'Makro' + i; };
  function ask(text, yes, onYes) {
    const d = win('Alethra Office', `<p>${esc(text)}</p><div class="mcf"><button type="button" class="pri">${yes}</button><button type="button" class="no">Batal</button></div>`, 'mcs');
    d.querySelector('.no').onclick = () => d.remove();
    d.querySelector('.pri').onclick = () => { d.remove(); onYes(); };
  }

  /* ---------- Rekam Makro ---------- */
  function recordDlg(preset) {
    if (rec) return toast('Perekaman sedang berjalan');
    if (locked()) return toast('Dokumen sedang dalam mode baca');
    let key = '', btn = false;
    const HAMMER = '<svg viewBox="0 0 32 32" width="30" height="30" fill="none" stroke="#222" stroke-width="1.4"><rect x="3" y="22" width="24" height="6" fill="#ddd"/><path d="M7 25h3M13 25h3M19 25h3"/><path d="M11 9l5-5 9 6-2 3-5-2-2 2z" fill="#888"/><path d="M15 12l-9 8 2 2 9-8" fill="#c98a4b"/></svg>',
      KEYS = '<svg viewBox="0 0 32 32" width="30" height="30" fill="none" stroke="#222" stroke-width="1.4"><rect x="2" y="9" width="28" height="15" rx="2" fill="#fff"/><path d="M6 13h2M11 13h2M16 13h2M21 13h2M25 13h1M6 17h2M11 17h2M16 17h2M21 17h2M25 17h1M9 21h14"/></svg>';
    const d = win('Rekam Makro', `<label for="mcn"><u>N</u>ama makro:</label><input id="mcn" class="mcn" type="text" autocomplete="off" spellcheck="false">
      <div class="mcg"><span>Tetapkan makro ke</span></div>
      <div class="mcas"><div><button type="button" class="big tb" aria-pressed="false" aria-label="Tombol">${HAMMER}</button><span><u>T</u>ombol</span></div>
        <div><button type="button" class="big kb" aria-pressed="false" aria-label="Papan tombol">${KEYS}</button><span><u>P</u>apan tombol<small></small></span></div></div>
      <label><u>S</u>impan makro di:</label><div class="mccb"></div>
      <label for="mcds">Des<u>k</u>ripsi:</label><textarea id="mcds" rows="3"></textarea>
      <div class="mcf"><button type="button" class="pri">OK</button><button type="button" class="no">Batal</button></div>`, 'mcr');
    const q = s => d.querySelector(s), nm = q('.mcn');
    nm.value = preset || nextName();
    const where = combobox(q('.mccb'), [['normal', 'Semua Dokumen (Normal.dotm)'], ['doc', docTitle() + ' (dokumen)']], 'normal');
    q('.tb').onclick = () => { btn = !btn; q('.tb').setAttribute('aria-pressed', btn); if (btn) toast('Tombol makro akan muncul di grup Makro, tab Tampilan'); };
    q('.kb').onclick = () => keyDlg(key, k => { key = k; q('.kb').setAttribute('aria-pressed', !!k); q('.mcas small').textContent = k; });
    q('.no').onclick = () => d.remove();
    q('.pri').onclick = () => {
      const name = nm.value.trim(), w = where();
      if (badName(name)) return toast('Nama makro harus diawali huruf, tanpa spasi atau tanda baca');
      const go = () => { d.remove(); rec = { name, desc: q('#mcds').value.trim(), where: w, key, btn, steps: [], paused: false }; step = null; drawPill(); toast('Perekaman dimulai'); };
      if (listOf(w).some(m => m.name.toLowerCase() === name.toLowerCase())) ask(`Ganti makro "${name}" yang sudah ada?`, 'Ganti', go); else go();
    };
    nm.focus(); nm.select();
  }
  function keyDlg(current, done) {
    let nk = current;
    const d = win('Sesuaikan Papan Tombol', `<label for="mck">Tekan tombol pintasan baru:</label><input id="mck" class="mck" type="text" inputmode="none" autocomplete="off">
      <small>Pakai Ctrl, Alt, atau tombol F (perlu keyboard fisik). Contoh: Alt+M</small>
      <div class="mcf"><button type="button" class="pri">Tetapkan</button><button type="button" class="rm">Hapus</button><button type="button" class="no">Batal</button></div>`, 'mcs');
    const i = d.querySelector('.mck'); i.value = nk;
    i.addEventListener('keydown', e => {
      if (e.key === 'Tab' || e.key === 'Escape') return; e.preventDefault(); e.stopPropagation();
      const c = combo(e); if (c) { nk = c; i.value = c; }
    });
    i.addEventListener('input', () => { i.value = nk; });
    d.querySelector('.pri').onclick = () => { d.remove(); done(nk); };
    d.querySelector('.rm').onclick = () => { d.remove(); done(''); };
    d.querySelector('.no').onclick = () => d.remove();
    i.focus();
  }

  /* ---------- Lihat Makro ---------- */
  const builtin = () => [...CMDS, ...EXTRA.filter(k => acts[k] && !['style', 'vw', 'zoom'].includes(k))]
    .map(k => ({ name: titleOf(k), desc: 'Perintah bawaan Word.', steps: [['a', k]] }))
    .filter((m, i) => m.name !== m.steps[0][1]).sort((a, b) => a.name.localeCompare(b.name));
  function viewDlg(scope) {
    const d = win('Makro', `<label for="mcn"><u>N</u>ama makro:</label>
      <div class="mcv"><div class="mcl2"><input id="mcn" class="mcn" type="text" autocomplete="off" spellcheck="false"><div class="mcit" role="listbox"></div>
          <div class="mcin"><label>M<u>a</u>kro di:</label><div class="mccb"></div></div></div>
        <div class="mcbs"><button type="button" data-x="run"><u>J</u>alankan</button><button type="button" data-x="step">Per <u>L</u>angkah</button><button type="button" data-x="edit"><u>E</u>dit</button><button type="button" data-x="new"><u>B</u>uat</button><button type="button" data-x="del"><u>H</u>apus</button><button type="button" data-x="org">Pen<u>g</u>elola...</button></div></div>
      <label for="mcds">Deskri<u>p</u>si:</label><textarea id="mcds" rows="3" readonly></textarea>
      <div class="mcf"><button type="button" class="no">Batal</button></div>`, 'mcm');
    const q = s => d.querySelector(s), nm = q('.mcn');
    let items = [], cur = null;
    const where = combobox(q('.mccb'), [['all', 'Semua templat dan dokumen aktif'], ['normal', 'Normal.dotm (templat global)'], ['cmd', 'Perintah Word'], ['doc', docTitle() + ' (dokumen)']], scope || 'all', () => { nm.value = ''; fill(); });
    function fill() {
      const s = where();
      items = s === 'cmd' ? builtin().map(m => [m, 'cmd']) : all().filter(x => s === 'all' || x[1] === s).sort((a, b) => a[0].name.localeCompare(b[0].name));
      q('.mcit').innerHTML = items.map(([m], i) => `<div role="option" data-i="${i}">${esc(m.name)}</div>`).join('');
      sync();
    }
    function sync() {
      const v = nm.value.trim().toLowerCase();
      cur = items.find(([m]) => m.name.toLowerCase() === v) || null;
      q('.mcit').querySelectorAll('[data-i]').forEach(x => x.classList.toggle('on', items[+x.dataset.i] === cur));
      q('#mcds').value = cur ? cur[0].desc || '' : '';
      const own = !!cur && cur[1] !== 'cmd';
      q('[data-x=run]').disabled = !cur;
      q('[data-x=step]').disabled = q('[data-x=edit]').disabled = q('[data-x=del]').disabled = !own;
      q('[data-x=new]').disabled = where() === 'cmd' || badName(nm.value.trim()) && !!nm.value.trim();
    }
    nm.addEventListener('input', sync);
    q('.mcit').onclick = e => { const x = e.target.closest('[data-i]'); if (!x) return; nm.value = items[+x.dataset.i][0].name; sync(); };
    q('.mcit').ondblclick = () => cur && q('[data-x=run]').click();
    q('.no').onclick = () => d.remove();
    q('.mcbs').onclick = e => {
      const b = e.target.closest('[data-x]'); if (!b || b.disabled) return;
      const k = b.dataset.x;
      if (k === 'run') { d.remove(); run(cur[0]); }
      else if (k === 'step') {
        if (rec) return toast('Hentikan perekaman dahulu');
        if (locked()) return toast('Dokumen sedang dalam mode baca');
        if (!cur[0].steps.length) return toast('Makro ini belum berisi langkah');
        d.remove(); step = { m: cur[0], i: 0 }; drawPill();
      }
      else if (k === 'edit') { d.remove(); editDlg(cur[0], cur[1]); }
      else if (k === 'new') { const n = nm.value.trim(); d.remove(); recordDlg(n); }
      else if (k === 'del') { const [m, w] = cur; ask(`Hapus makro "${m.name}"?`, 'Hapus', () => { setList(w, listOf(w).filter(x => x.name !== m.name)); nm.value = ''; fill(); }); }
      else { d.remove(); orgDlg(); }
    };
    fill();
  }

  /* ---------- Edit: daftar langkah ---------- */
  function editDlg(m, where) {
    const steps = m.steps.map(s => [...s]);
    const d = win('Edit Makro: ' + esc(m.name), `<div class="mcst"></div><label for="mcds">Deskripsi:</label><textarea id="mcds" rows="2"></textarea>
      <div class="mcf"><button type="button" class="pri">Simpan</button><button type="button" class="no">Batal</button></div>`, 'mcm');
    const q = s => d.querySelector(s);
    q('#mcds').value = m.desc || '';
    const draw = () => {
      q('.mcst').innerHTML = steps.map((s, i) => `<div><em>${i + 1}</em>${s[0] === 't' ? `<input type="text" data-t="${i}" value="${esc(s[1])}" aria-label="Teks ketikan">` : `<span>${esc(label(s))}</span>`}<button type="button" data-up="${i}" aria-label="Naikkan"${i ? '' : ' disabled'}>↑</button><button type="button" data-rm="${i}" aria-label="Hapus langkah">✕</button></div>`).join('') || '<p>Tidak ada langkah.</p>';
    };
    q('.mcst').addEventListener('input', e => { const t = e.target.dataset.t; if (t !== undefined) steps[+t][1] = e.target.value; });
    q('.mcst').addEventListener('click', e => {
      const x = e.target.closest('button'); if (!x) return;
      if (x.dataset.rm !== undefined) steps.splice(+x.dataset.rm, 1);
      else { const i = +x.dataset.up; steps.splice(i - 1, 2, steps[i], steps[i - 1]); }
      draw();
    });
    q('.no').onclick = () => { d.remove(); viewDlg(); };
    q('.pri').onclick = () => { const edited = { ...m, steps, desc: q('#mcds').value.trim() }; setList(where, listOf(where).map(x => (x.name === m.name ? edited : x))); d.remove(); toast('Makro disimpan'); };
    draw();
  }

  /* ---------- Pengelola: salin makro antara dokumen dan Normal.dotm ---------- */
  function orgDlg() {
    const pane = (w, t) => `<div class="mco" data-w="${w}"><b>${esc(t)}</b><div class="mcit">${listOf(w).map((m, i) => `<div data-i="${i}">${esc(m.name)}</div>`).join('')}</div></div>`;
    const d = win('Pengelola', `<div class="mcog">${pane('doc', docTitle())}${pane('normal', 'Normal.dotm')}</div>
      <div class="mcf"><button type="button" class="cp" disabled>Salin</button><button type="button" class="rm" disabled>Hapus</button><button type="button" class="no">Tutup</button></div>`, 'mcm');
    let sel = null;
    d.querySelector('.mcog').onclick = e => {
      const x = e.target.closest('[data-i]'); if (!x) return;
      sel = [x.closest('[data-w]').dataset.w, +x.dataset.i];
      d.querySelectorAll('[data-i]').forEach(y => y.classList.toggle('on', y === x));
      d.querySelector('.cp').disabled = d.querySelector('.rm').disabled = false;
    };
    d.querySelector('.cp').onclick = () => {
      const [w, i] = sel, m = listOf(w)[i], to = w === 'doc' ? 'normal' : 'doc';
      const go = () => { setList(to, [...listOf(to).filter(x => x.name !== m.name), { ...m, steps: m.steps.map(s => [...s]) }]); d.remove(); orgDlg(); };
      if (listOf(to).some(x => x.name === m.name)) ask(`Ganti makro "${m.name}" di tujuan?`, 'Ganti', go); else go();
    };
    d.querySelector('.rm').onclick = () => { const [w, i] = sel, m = listOf(w)[i]; ask(`Hapus makro "${m.name}"?`, 'Hapus', () => { setList(w, listOf(w).filter(x => x.name !== m.name)); d.remove(); orgDlg(); }); };
    d.querySelector('.no').onclick = () => d.remove();
  }

  /* ---------- menu turun ---------- */
  const IC = {
    view: '<svg viewBox="0 0 24 24" width="20" height="20"><rect x="3" y="3" width="16" height="17" fill="#fff" stroke="#737373"/><path d="M3 6.5h16M6 10h9M6 13h6" stroke="#737373" fill="none"/><path d="M13 14h6a1.5 1.5 0 010 3v3a2 2 0 01-2 2h-6a2 2 0 010-4h2z" fill="#fff" stroke="#e78b3c" stroke-width="1.5"/></svg>',
    rec: '<svg viewBox="0 0 24 24" width="20" height="20"><rect x="4" y="4" width="17" height="17" fill="#fff" stroke="#737373"/><path d="M4 9.500h17M4 15h17M12.500 4v17" stroke="#737373" fill="none"/><circle cx="6.500" cy="6.500" r="5" fill="#d9483b"/></svg>',
    stop: '<svg viewBox="0 0 24 24" width="20" height="20"><rect x="5" y="5" width="14" height="14" fill="#2b579a"/></svg>',
    pause: '<svg viewBox="0 0 24 24" width="20" height="20" fill="currentColor"><path d="M5 7h3v10H5zM10 7h3v10h-3z"/><circle cx="18" cy="12" r="3.500"/></svg>'
  };
  const item = (k, ic, html, off) => `<div class="mi${off ? ' dis' : ''}" data-b="${k}"${off ? ' aria-disabled="true"' : ''}><i>${ic}</i><span>${html}</span></div>`;
  function menu(anchor, html, pick) {
    openWP(anchor, `<div class="bmenu mcmenu">${html}</div>`, e => {
      const x = e.target.closest('[data-b]'); if (!x || x.classList.contains('dis')) return;
      e.stopPropagation(); closeWP(); pick(x.dataset.b);
    });
  }
  const acting = {
    macros(anchor) {
      menu(anchor, item('view', IC.view, '<u>L</u>ihat Makro') +
        (rec ? item('stop', IC.stop, '<u>H</u>entikan Perekaman') : item('rec', IC.rec, '<u>R</u>ekam Makro...')) +
        item('pause', IC.pause, rec && rec.paused ? 'Lanj<u>u</u>tkan Perekam' : '<u>J</u>eda Perekaman', !rec),
      k => ({ view: () => viewDlg(), rec: () => recordDlg(), stop: stopRec, pause: pauseRec })[k]());
    },
    winsw(anchor) {
      const docs = (window.OfficeDocs && window.OfficeDocs.list('word', root)) || [];
      if (!docs.length) docs.push({ name: docTitle(), on: true });
      menu(anchor, docs.map((x, i) => item(i, x.on ? '✓' : '', `<u>${i + 1}</u> ${esc(x.name)}`)).join(''),
        i => { const x = docs[+i]; if (!x.on) x.show(); });
    },
    mrun(name) { const hit = all().find(([m]) => m.name === name); if (hit) run(hit[0]); }
  };

  const renamed = e => {
    if (!root.isConnected) return removeEventListener('office:renamed', renamed);
    const { from, to } = e.detail || {};
    if (!from || !to || to !== getName()) return;
    load();
    const moved = from === UNTITLED ? mem : db.docs[from];
    if (!moved || !moved.length) return;
    db.docs[to] = moved; if (from === UNTITLED) mem = []; else delete db.docs[from];
    save(); drawButtons();
  };
  addEventListener('office:renamed', renamed);
  /* Dokumen baru di jendela yang sama mulai tanpa makro dokumen */
  const forgetUntitled = () => { mem = []; drawButtons(); };

  return { ...acting, recCmd, recSel, forgetUntitled, drawButtons };
};

window.WordMacroCSS = `
.wd .wpop .mcmenu{min-width:200px}.wd .wpop .mcmenu u{text-underline-offset:2px}.wd .wpop .mcmenu .mi i{font-style:normal}
.wd .mcov{z-index:45;padding:8px;box-sizing:border-box}
.wd .mcd{width:min(560px,100%);max-height:100%;display:flex;flex-direction:column;background:#f0f0f0;color:#111;border:1px solid #a8a8a8;border-radius:8px;box-shadow:0 10px 34px rgba(0,0,0,.35);overflow:hidden;font:13px "Segoe UI",Roboto,sans-serif}
.wd .mcd.mcr{width:min(500px,100%)}.wd .mcd.mcs{width:min(360px,100%)}
.wd .mcd header{display:flex;align-items:center;background:#eef3fa;padding-left:12px;min-height:38px;flex:none}
.wd .mcd header b{flex:1;font-weight:400;font-size:14px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.wd .mcd header button{width:42px;height:38px;border:0;background:none;color:inherit;font-size:15px;cursor:pointer}
.wd .mcd header .mcx:hover{background:#c42b1c;color:#fff}
.wd .mcb{display:flex;flex-direction:column;gap:5px;padding:10px 10px 12px;overflow:auto;min-height:0}
.wd .mcb>*{flex:none}.wd .mcb p{margin:4px 0 6px}
.wd .mcd input[type=text],.wd .mcd textarea{box-sizing:border-box;width:100%;min-width:0;border:1px solid #999;border-radius:2px;background:#fff;color:#111;font:inherit;padding:4px 5px}
.wd .mcd input[type=text]{height:28px}.wd .mcd textarea{resize:none}
.wd .mcd input:focus,.wd .mcd textarea:focus{outline:0;border-bottom:2px solid var(--blue)}
.wd .mcd button{font:inherit;cursor:pointer}
.wd .mcf button,.wd .mcbs button{min-height:30px;border:1px solid #c4c4c4;border-radius:4px;background:#fdfdfd;color:#111;padding:0 8px}
.wd .mcf button.pri{border:1px solid #0067c0;box-shadow:0 0 0 1px #0067c0 inset}
.wd .mcd button:disabled{color:#a0a0a0;background:#f4f4f4;cursor:default}
.wd .mcf{display:flex;justify-content:flex-end;gap:8px;margin-top:8px}.wd .mcf button{min-width:88px}
.wd .mcv{display:grid;grid-template-columns:minmax(0,1fr) 112px;gap:12px}
.wd .mcl2{display:flex;flex-direction:column;min-width:0}
.wd .mcbs{display:flex;flex-direction:column;gap:9px}
.wd .mcit{height:min(190px,28vh);min-height:90px;overflow:auto;background:#fff;border:1px solid #999;border-top:0}
.wd .mcit div{padding:3px 6px;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.wd .mcit div.on,.wd .mclist div.on,.wd .mclist div:hover{background:#0078d4;color:#fff}
.wd .mcin{display:flex;align-items:flex-start;gap:6px;margin-top:8px}.wd .mcin label{line-height:28px;flex:none}.wd .mcin .mccb{flex:1;min-width:0}
.wd .mcsel{display:flex;align-items:center;width:100%;height:28px;border:1px solid #999;border-radius:2px;background:#fff;color:#111;padding:0 5px;text-align:left}
.wd .mcsel span{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.wd .mcsel i{font-style:normal;line-height:1;margin-top:-6px}
.wd .mccb{position:relative}.wd .mclist{position:absolute;left:0;right:0;z-index:3;box-shadow:0 4px 10px rgba(0,0,0,.2);background:#fff;border:1px solid var(--blue);max-height:120px;overflow:auto}
.wd .mclist div{padding:2px 5px;line-height:20px;cursor:pointer}
.wd .mcg{display:flex;align-items:center;gap:8px;margin-top:4px}.wd .mcg::after{content:'';flex:1;border-top:1px solid #ccc}
.wd .mcas{display:grid;grid-template-columns:1fr 1fr;gap:8px}
.wd .mcas>div{display:flex;align-items:center;justify-content:center;gap:10px}
.wd .mcas .big{width:64px;height:52px;flex:none;border:1px solid #c4c4c4;border-radius:4px;background:#fdfdfd}
.wd .mcas .big[aria-pressed=true]{background:#cde6f7;border-color:#0067c0}
.wd .mcas small{display:block;color:var(--blue)}
.wd .mcst{max-height:40vh;overflow:auto;background:#fff;border:1px solid #999}
.wd .mcst>div{display:flex;align-items:center;gap:6px;padding:3px 6px;border-bottom:1px solid #eee}
.wd .mcst em{width:20px;flex:none;color:#888;font-style:normal}.wd .mcst span,.wd .mcst input{flex:1;min-width:0}
.wd .mcst button{flex:none;width:30px;height:28px;border:1px solid #c4c4c4;border-radius:4px;background:#fdfdfd}
.wd .mcog{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:8px}.wd .mco b{display:block;margin-bottom:3px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.wd .mco .mcit{border-top:1px solid #999}
.wd .mcpill{position:absolute;left:50%;bottom:34px;transform:translateX(-50%);z-index:25;display:flex;align-items:center;gap:8px;max-width:calc(100% - 16px);box-sizing:border-box;background:#fff;color:#111;border:1px solid #aaa;border-radius:20px;box-shadow:0 3px 12px rgba(0,0,0,.3);padding:5px 8px 5px 12px;font-size:12px;white-space:nowrap}
.wd .mcpill span{overflow:hidden;text-overflow:ellipsis}.wd .mcpill i{width:10px;height:10px;flex:none;border-radius:50%;background:#d9483b}.wd .mcpill i.off{background:#aaa}
.wd .mcpill button{height:28px;border:1px solid #bbb;border-radius:14px;background:#f3f3f3;color:#111;padding:0 10px;cursor:pointer}
@media print{.wd .mcov,.wd .mcpill{display:none!important}}
`;
