/* Jembatan WebView Android <-> aplikasi.
   - Menyediakan window.OfficeNative (plugin native Files / FileSaver / App) untuk shell.js.
   - <a download href="blob:..."> tidak jalan di WebView, jadi disimpan lewat plugin native:
       * berkas yang dibuka dari daftar  -> ditimpa di lokasi aslinya
       * berkas baru                     -> disimpan di folder Documents/Alethra, bisa dipilih lain (lalu disimpan ulang ke berkas yang sama)
       * tanpa izin akses berkas         -> MediaStore (folder Download)
   - window.print() diarahkan ke dialog cetak Android (bisa "Simpan sebagai PDF").
   Di browser biasa (bukan Android) berkas ini hanya menyiapkan objek kosong. */
(function(){
  const C = window.Capacitor;
  const N = window.OfficeNative = { isNative:false, access:false, paths:{}, toast:function(m){ console.log(m); } };

  /* --- Pengaman: jangan menimpa berkas asli yang isinya tidak bisa disimpan utuh --- */
  N.copyName = function(name, ext){
    const out = String(name || 'Dokumen').replace(/\.[A-Za-z0-9]{1,5}$/, '') + ' (salinan).' + ext;
    /* lupakan lokasi lama agar simpan pertama bertanya nama dan membuat berkas baru */
    delete N.paths[out.toLowerCase()];
    if (N.named) delete N.named[out.toLowerCase()];
    return out;
  };
  /* daftar isi yang akan hilang saat disimpan ulang; [] = tidak terdeteksi */
  N.lossy = async function(buf, kind, JSZip){
    try{
      const zip = await JSZip.loadAsync(buf), files = Object.keys(zip.files), found = [];
      const has = re => files.some(f => re.test(f));
      const text = async re => (await Promise.all(files.filter(f => re.test(f)).map(f => zip.file(f).async('string')))).join('');
      const check = (xml, list) => list.forEach(([label, re]) => { if (re.test(xml)) found.push(label); });
      if (kind === 'docx'){
        check(await text(/^word\/document\.xml$/), [
          ['format huruf', /<w:(color|sz|rFonts|u|highlight)[ \/>]/], ['perataan/indentasi', /<w:(jc|ind)[ \/>]/],
          ['pemisah halaman', /w:type="page"|<w:pageBreakBefore/], ['warna sel', /<w:shd[ \/>]/],
          ['perubahan terlacak', /<w:(ins|del) /], ['kotak teks/bentuk', /<w:txbxContent|<wps:wsp/],
          ['daftar isi/bidang', /<w:(fldChar|fldSimple)[ \/>]/], ['bagian ganda', /<w:sectPr[\s\S]*<w:sectPr/]]);
        /* format yang datang dari styles.xml: hanya gaya yang benar-benar dipakai (beserta induknya) dan bawaan dokumen */
        const sx = await text(/^word\/styles\.xml$/);
        if (sx){
          const used = await text(/^word\/(document|header\d*|footer\d*|footnotes|endnotes|numbering)\.xml$/);
          const fmt = /<w:(color|sz|rFonts|u|highlight|b|i|caps|smallCaps|strike|dstrike|vertAlign|jc|ind|spacing|shd|numPr|pBdr|tblBorders|pageBreakBefore)[ \/>]/;
          const styles = {}, todo = [...used.matchAll(/<w:(?:pStyle|rStyle|tblStyle) [^>]*w:val="([^"]*)"/g)].map(m => m[1]);
          for (const [xml] of sx.matchAll(/<w:style\b[^>]*?(?:\/>|>[\s\S]*?<\/w:style>)/g)){
            const head = xml.slice(0, xml.indexOf('>') + 1), id = (/w:styleId="([^"]*)"/.exec(head) || [])[1];
            styles[id] = xml;
            if (/w:default="(1|true|on)"/.test(head)) todo.push(id);
          }
          const seen = new Set();
          let hit = fmt.test((/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/.exec(sx) || [''])[0]);
          while (!hit && todo.length){
            const id = todo.pop(), xml = styles[id];
            if (!xml || seen.has(id)) continue;
            seen.add(id); hit = fmt.test(xml);
            const up = /<w:basedOn [^>]*w:val="([^"]*)"/.exec(xml);
            if (up) todo.push(up[1]);
          }
          if (hit) found.push('format dari style');
        }
        if (has(/^word\/(comments|footnotes|endnotes)\.xml$/) && /<w:(commentReference|footnoteReference|endnoteReference)/.test(await text(/^word\/document\.xml$/))) found.push('komentar/catatan kaki');
        if (has(/^word\/charts\//)) found.push('bagan');
      } else if (kind === 'pptx'){
        const slides = await text(/^ppt\/slides\/[^/]+\.xml$/);
        check(slides, [
          ['bagan', /drawingml\/2006\/chart(ex)?"|\/chartex"/], ['kemampuan edit SmartArt (tampilannya menjadi bentuk biasa)', /drawingml\/2006\/diagram"/],
          ['objek tersemat', /presentationml\/2006\/ole"/], ['video/audio', /<a:(videoFile|audioFile|wavAudioFile)\b|<p14:media\b/],
          
          ['rumus/tinta/objek versi baru', /<mc:Choice\b(?:(?!<\/mc:Choice>)[\s\S])*?<(p:sp|p:pic|p:graphicFrame|p:grpSp|p:contentPart|a14:m)\b|<p:contentPart\b/],
          ['tautan', /<a:hlink(Click|Hover)\b/], ['potongan gambar', /<a:srcRect\b[^>]*\b[lrtb]="-?[1-9]/],
          ['gradasi pada teks/garis/sel', /<a:(rPr|defRPr|tcPr|ln)\b[^>]*[^/]>(?:(?!<\/a:\1>)[\s\S])*?<a:(gradFill|pattFill|blipFill)\b/],
          ['efek', /<a:(glow|reflection|softEdge|innerShdw|sp3d|scene3d)\b/],
          ['gambar tertaut', /<a:blip\b[^>]*\br:link=/]]);
        /* tabel buatan aplikasi terbaca utuh; yang ditandai hanya fitur tabel yang tidak ikut ditulis ulang */
        const tables = slides.match(/<a:tbl>[\s\S]*?<\/a:tbl>/g) || [];
        /* gaya tabel diratakan saat dibuka; hanya yang definisinya tidak ada yang ditandai */
        const defs = await text(/^ppt\/tableStyles\.xml$/);
        const known = id => (window.PptxIO && window.PptxIO.builtinStyle && window.PptxIO.builtinStyle(id)) ||
          new RegExp('<a:tblStyle\\b[^>]*styleId="' + id.replace(/[{}]/g, '\\$&') + '"[^>]*[^/]>').test(defs);
        if (tables.some(t => { const m = /<a:tableStyleId>([^<]+)</.exec(t); return m && !known(m[1].trim()); })) found.push('gaya tabel');
        if (tables.some(t => /<a:ln(TlToBr|BlToTr)\b[^>]*>(?!\s*<a:noFill)/.test(t))) found.push('garis diagonal tabel');
        const shapes = (window.PptxIO && window.PptxIO.SHAPE_IN) || {};
        const others = (slides.match(/<p:(pic|cxnSp)>[\s\S]*?<\/p:\1>/g) || []).join('');
        if (/<a:custGeom\b/.test(others) || [...others.matchAll(/<a:prstGeom\b[^>]*\bprst="([^"]+)"/g)].some(m => !shapes[m[1]])) found.push('bentuk khusus');
        /* hiasan di master/layout (logo, garis, latar gambar) tidak ikut ditulis ulang */
        const design = await text(/^ppt\/(slideMasters|slideLayouts)\/[^/]+\.xml$/);
        const extra = (design.match(/<p:(sp|pic|graphicFrame|cxnSp)>[\s\S]*?<\/p:\1>/g) || []).some(x => !/<p:ph\b/.test(x));
        if (extra || /<p:bgPr>(?:(?!<\/p:bgPr>)[\s\S])*?<a:(blipFill|gradFill|pattFill)\b/.test(design)) found.push('struktur master/layout (hiasannya disalin ke tiap slide)');
        if (has(/^ppt\/comments\//)) found.push('komentar');
        if (has(/vbaProject\.bin$/)) found.push('makro');
      } else {
        if (has(/^xl\/charts\//)) found.push('bagan');
        if (has(/^xl\/pivotTables\//)) found.push('tabel pivot');
        if (has(/^xl\/tables\//)) found.push('tabel terformat');
        if (has(/vbaProject\.bin$/)) found.push('makro');
        if (has(/^xl\/(slicers|externalLinks)\//)) found.push('slicer/tautan eksternal');
        /* yang diratakan atau tidak ditulis ulang oleh pembaca/penulis .xlsx aplikasi ini */
        if (has(/^xl\/threadedComments\//)) found.push('komentar berutas');
        check(await text(/^xl\/(sharedStrings\.xml|worksheets\/[^/]+\.xml)$/), [['format campuran dalam sel', /<(?:\w+:)?(si|is)>\s*<(?:\w+:)?r>/]]);
        check(await text(/^xl\/worksheets\/[^/]+\.xml$/), [['header/footer cetak', /<(?:\w+:)?(odd|even|first)(Header|Footer)>[^<]/]]);
        check(await text(/^xl\/styles\.xml$/), [
          ['garis diagonal', /<(?:\w+:)?diagonal\b[^>]*\bstyle=/],
          ['isian pola/gradasi', /<(?:\w+:)?gradientFill\b|patternType="(?!none"|solid"|gray125")/],
          ['teks susut otomatis', /shrinkToFit="(1|true)"/]]);
        check(await text(/^xl\/drawings\/[^/]+\.xml$/), [['bentuk/kotak teks', /<(xdr:)?(sp|grpSp|cxnSp)[ >]/]]);
        check(await text(/^xl\/worksheets\/[^/]+\.xml$/), [['sparkline', /sparklineGroup/], ['rumus array dinamis', /<f[^>]*>[^<]*\b(FILTER|SORT|UNIQUE)\(/], ['pemformatan bersyarat lanjutan', /x14:conditionalFormatting/]]);
      }
      return found;
    }catch(e){ return ['isi yang tidak bisa diperiksa']; }
  };

  if (!C || !C.isNativePlatform || !C.isNativePlatform()) return;

  const reg = n => (C.registerPlugin ? C.registerPlugin(n) : (C.Plugins && C.Plugins[n]));
  const FileSaver = reg('FileSaver'), Files = reg('Files'), App = reg('App'), Updater = reg('Updater');
  if (!FileSaver || !Files) return;
  N.isNative = true; N.FileSaver = FileSaver; N.Files = Files; N.App = App; N.Updater = Updater; N.Tts = reg('Tts'); N.Stt = reg('Stt'); N.Screen = reg('Screen'); N.Clip = reg('Clip'); N.Ocr = reg('Ocr'); N.Scan = reg('Scan'); N.DocScan = reg('DocScan');

  function toast(msg){
    let t = document.getElementById('nb-toast');
    if (!t){
      t = document.createElement('div'); t.id = 'nb-toast';
      t.style.cssText = 'position:fixed;left:50%;bottom:calc(88px + var(--sab,0px));transform:translateX(-50%);max-width:88%;background:#323130;color:#fff;padding:10px 16px;border-radius:6px;font:13px system-ui,sans-serif;z-index:2147483647;box-shadow:0 2px 8px #0005;display:none;text-align:center';
      document.body.appendChild(t);
    }
    t.textContent = msg; t.style.display = 'block';
    clearTimeout(t._h); t._h = setTimeout(() => t.style.display = 'none', 3500);
  }
  N.toast = toast;

  N.checkAccess = async function(){
    try { const r = await Files.checkAccess(); N.access = !!(r && r.granted); }
    catch(e){ N.access = false; }
    return N.access;
  };
  N.checkAccess();
  if (App && App.addListener) App.addListener('resume', () => N.checkAccess());

  function blobToBase64(blob){
    return new Promise((ok, err) => {
      const r = new FileReader();
      r.onload = () => ok(String(r.result).split(',')[1] || '');
      r.onerror = () => err(r.error);
      r.readAsDataURL(blob);
    });
  }
  const shortPath = p => String(p || '').replace(/^\/storage\/emulated\/0\//, '');

  N.named = {};      /* nama berkas yang sudah dikonfirmasi pengguna / sudah punya lokasi */
  N.forceAs = false; /* true = tombol "Simpan Sebagai..." ditekan: minta nama baru */

  const ROOT = '/storage/emulated/0', DEF_DIR = ROOT + '/Documents/Alethra';
  N.saveDir = DEF_DIR;   /* folder tujuan berkas baru / "Simpan Sebagai..." */

  /* penjelajah folder: ketuk untuk masuk, lalu "Pilih folder ini". Mengembalikan path atau null. */
  function pickFolder(start){
    return new Promise(ok => {
      let cur = start, seq = 0;
      const bg = document.createElement('div');
      bg.dataset.fpick = '1';
      bg.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:2147483647;display:flex;align-items:center;justify-content:center;padding:16px;font:14px system-ui,sans-serif';
      const btn = 'font:inherit;padding:8px 12px;border-radius:6px;border:1px solid #999;background:#f3f3f3;color:#222;cursor:pointer';
      const row = 'display:block;width:100%;text-align:left;font:inherit;padding:12px 8px;border:0;border-bottom:1px solid #eee;background:#fff;color:#222;cursor:pointer;overflow-wrap:anywhere';
      bg.innerHTML = '<div style="background:#fff;color:#222;border-radius:10px;padding:14px;width:min(92vw,380px);max-height:100%;display:flex;flex-direction:column;box-sizing:border-box">' +
        '<div style="font-weight:600;font-size:16px">Pilih folder</div>' +
        '<div data-path style="font-size:12px;color:#666;margin:4px 0 8px;overflow-wrap:anywhere"></div>' +
        '<div data-list style="height:45vh;min-height:80px;overflow:auto;border:1px solid #ccc;border-radius:6px"></div>' +
        '<div style="display:flex;flex-wrap:wrap;justify-content:flex-end;gap:8px;margin-top:12px"><button data-n style="' + btn + ';margin-right:auto">+ Folder baru</button><button data-c style="' + btn + '">Batal</button><button data-o style="' + btn + ';background:#2b579a;border-color:#2b579a;color:#fff">Pilih folder ini</button></div></div>';
      const list = bg.querySelector('[data-list]');
      const add = (text, fn) => { const b = document.createElement('button'); b.type = 'button'; b.style.cssText = row; b.textContent = text; b.onclick = fn; list.appendChild(b); };
      const note = text => { const d = document.createElement('div'); d.style.cssText = 'padding:12px 8px;color:#666'; d.textContent = text; list.appendChild(d); };
      const up = () => { cur = cur.slice(0, cur.lastIndexOf('/')); show(); };
      async function show(){
        const my = ++seq;
        bg.querySelector('[data-path]').textContent = cur === ROOT ? 'Penyimpanan internal' : 'Penyimpanan internal/' + shortPath(cur);
        list.textContent = '';
        let dirs = [], err = '';
        try { dirs = (await Files.listDirs({ path:cur })).dirs || []; }
        catch(e){ err = 'Gagal membaca folder: ' + (e && e.message || e); }
        if (my !== seq) return;
        if (cur.startsWith(ROOT + '/')) add('\u2B06 Naik satu tingkat', up);
        dirs.forEach(n => add('\uD83D\uDCC1 ' + n, () => { cur = cur + '/' + n; show(); }));
        if (err || !dirs.length) note(err || 'Tidak ada subfolder');
      }
      const done = v => { seq++; bg.remove(); ok(v); };
      bg.querySelector('[data-n]').onclick = () => {
        const v = (window.prompt('Nama folder baru') || '').replace(/[\\/:*?"<>|]+/g, '').trim();
        if (!v || v.startsWith('.')) return;
        cur = cur + '/' + v; show(); /* dibuat di disk saat berkas disimpan */
      };
      bg.querySelector('[data-c]').onclick = () => done(null);
      bg.querySelector('[data-o]').onclick = () => done(cur);
      bg.addEventListener('fpback', () => { if (cur.startsWith(ROOT + '/')) up(); else done(null); });
      document.body.appendChild(bg);
      show();
    });
  }

  /* dialog nama berkas (muncul saat simpan pertama dan saat "Simpan Sebagai...") */
  function askName(name, from){
    /* berkas yang dibuka: bawaan = folder asalnya; berkas baru: Documents/Alethra */
    const first = from ? from.slice(0, from.lastIndexOf('/')) : DEF_DIR;
    return new Promise(ok => {
      const m = /(\.[A-Za-z0-9]{1,5})$/.exec(name || ''), ext = m ? m[1] : '';
      const base = String(name || 'Dokumen').replace(/\.[A-Za-z0-9]{1,5}$/, '');
      const bg = document.createElement('div');
      bg.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:2147483646;display:flex;align-items:center;justify-content:center;padding:16px;font:14px system-ui,sans-serif';
      const btn = 'font:inherit;padding:8px 16px;border-radius:6px;border:1px solid #999;background:#f3f3f3;color:#222;cursor:pointer';
      bg.innerHTML = '<div style="background:#fff;color:#222;border-radius:10px;padding:18px;width:min(92vw,380px);box-shadow:0 8px 30px rgba(0,0,0,.35)">' +
        '<div style="font-weight:600;font-size:16px;margin-bottom:10px">Simpan sebagai</div>' +
        '<div style="display:flex;align-items:center;gap:6px"><input type="text" autocomplete="off" spellcheck="false" style="flex:1;min-width:0;font:inherit;padding:8px;border:1px solid #999;border-radius:6px;background:#fff;color:#222"><span style="color:#555"></span></div>' +
        (N.access ? '<div style="font-size:12px;color:#666;margin:12px 0 4px">Simpan di</div>' +
          '<button type="button" data-dir style="' + btn + ';width:100%;text-align:left;overflow-wrap:anywhere"></button>'
          : '<div style="font-size:12px;color:#666;margin-top:8px">Disimpan di folder Download</div>') +
        '<div style="display:flex;justify-content:flex-end;gap:8px;margin-top:14px"><button data-c style="' + btn + '">Batal</button><button data-o style="' + btn + ';background:#2b579a;border-color:#2b579a;color:#fff">Simpan</button></div></div>';
      const inp = bg.querySelector('input');
      inp.value = base; bg.querySelector('span').textContent = ext;
      const sel = bg.querySelector('[data-dir]');
      let dir = first;
      const showDir = () => { sel.textContent = '\uD83D\uDCC1 ' + (dir === ROOT ? 'Penyimpanan internal' : shortPath(dir)) + '  \u203A'; };
      if (sel){
        showDir();
        sel.onclick = async () => { const d = await pickFolder(dir); if (d){ dir = d; showDir(); } };
      }
      const done = v => { bg.remove(); ok(v); };
      const go = () => {
        let v = inp.value.replace(/[\\/:*?"<>|]+/g, '').trim();
        if (!v){ inp.focus(); return; }
        if (ext && v.toLowerCase().endsWith(ext.toLowerCase())) v = v.slice(0, -ext.length);
        if (sel) N.saveDir = dir;
        done(v + ext);
      };
      bg.querySelector('[data-c]').onclick = () => done(null);
      bg.querySelector('[data-o]').onclick = go;
      bg.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target === inp){ e.preventDefault(); go(); } else if (e.key === 'Escape'){ e.preventDefault(); done(null); } });
      bg.addEventListener('mousedown', e => { if (e.target === bg) done(null); });
      document.body.appendChild(bg);
      inp.focus(); inp.select();
    });
  }
  N.askName = askName;

  async function saveFromHref(href, name){
    try{
      /* ambil isinya dulu: pemanggil mencabut URL blob sesaat setelah klik, sementara dialog nama bisa lama */
      const blob = await (await fetch(href)).blob();
      const key = String(name || '').toLowerCase();
      const ask = N.forceAs || !(N.paths[key] || N.named[key]);
      const asNew = N.forceAs;
      N.forceAs = false;
      let outName = name || 'berkas';
      if (ask){
        const n = await askName(outName, N.paths[key]);
        if (!n){ toast('Penyimpanan dibatalkan'); return; }
        outName = n;
      }
      const data = await blobToBase64(blob);
      let finalName = outName;
      if (await N.checkAccess()){
        const res = await Files.writeFile({ name: outName, data, path: asNew || (ask && outName !== name) ? '' : (N.paths[key] || ''), dir: ask ? N.saveDir : DEF_DIR });
        finalName = res.name || outName;
        N.paths[key] = res.path; N.paths[finalName.toLowerCase()] = res.path;
        toast('Tersimpan: ' + shortPath(res.path));
        window.dispatchEvent(new CustomEvent('office:saved', { detail: res }));
      } else {
        const res = await FileSaver.save({ name: outName, mime: blob.type || 'application/octet-stream', data });
        finalName = (res && res.name) || outName;
        toast('Tersimpan di Download: ' + finalName);
      }
      N.named[key] = true; N.named[finalName.toLowerCase()] = true;
      window.dispatchEvent(new CustomEvent('office:done', { detail: name }));
      if (finalName !== name) window.dispatchEvent(new CustomEvent('office:renamed', { detail: { from: name, to: finalName } }));
    }catch(e){ toast('Gagal menyimpan: ' + (e && e.message || e)); }
  }
  /* tombol bertanda data-saveas ("Simpan Sebagai...") memaksa dialog nama */
  document.addEventListener('click', e => {
    if (e.target.closest && e.target.closest('[data-saveas]')) N.forceAs = true;
  }, true);

  /* 1) a.click() lewat skrip (pola yang dipakai semua modul) */
  const origClick = HTMLAnchorElement.prototype.click;
  HTMLAnchorElement.prototype.click = function(){
    if (this.hasAttribute('download') && /^(blob:|data:)/.test(this.href)){
      saveFromHref(this.href, this.getAttribute('download')); return;
    }
    return origClick.apply(this, arguments);
  };

  /* 2) klik asli pengguna pada tautan unduhan */
  document.addEventListener('click', e => {
    const a = e.target.closest && e.target.closest('a[download]');
    if (a && /^(blob:|data:)/.test(a.href)){ e.preventDefault(); saveFromHref(a.href, a.getAttribute('download')); }
  }, true);

  /* 3) cetak */
  window.print = function(){
    FileSaver.print({ title: document.title || 'Dokumen' }).catch(e => toast('Gagal mencetak: ' + (e && e.message || e)));
  };
})();
