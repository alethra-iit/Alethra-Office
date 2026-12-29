/* Cari, Ganti, Pergi Ke: panel Navigasi (tab Judul & Hasil) dan popup Cari dan Ganti (bisa digeser & diminimize). */
window.WordFindNav=({root,page,desk,toast,dlg,fonts,focus,stats,acts,movePane,popMenu,heads,pageStep,viewMarks,refit,openSelPane,icons})=>{
  const $=s=>root.querySelector(s),wd=$('.wd'),nav=$('.vnav');
  const X='<svg viewBox="0 0 12 12" width="12" height="12" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M2 2l8 8M10 2l-8 8"/></svg>';
  const reading=()=>wd.classList.contains('reading');
  let found=null,foundQ='',navQ='',pop=null;
  const HL=window.CSS&&CSS.highlights;

  const E_=window.WordFindEngine;
  const matches=q=>q?E_.find([page],q,{}):[];
  const paint=(list)=>{if(!HL)return;HL.delete('wdfind');HL.delete('wdall');
    if(list&&list.length)HL.set('wdall',new Highlight(...list));
    if(found){const h=new Highlight(found);h.priority=1;HL.set('wdfind',h);}};
  function clear(){found=null;paint();}
  const same=(a,b)=>a&&b&&a.compareBoundaryPoints(Range.START_TO_START,b)===0;
  const selectRange=r=>{const s=getSelection();s.removeAllRanges();s.addRange(r.cloneRange());};
  /* gulung dokumen ke sasaran, menghindari popup yang menutupinya */
  function reveal(rect){
    const d=desk.getBoundingClientRect();let y=d.top+d.height/2;
    const p=pop&&pop.el.isConnected&&!pop.el.classList.contains('mini')&&pop.el.getBoundingClientRect();
    if(p&&p.top<y+20&&p.bottom>y-20)y=p.top-d.top>d.bottom-p.bottom?(d.top+p.top)/2:(p.bottom+d.bottom)/2;
    desk.scrollTop+=rect.top+rect.height/2-y;
    if(rect.left<d.left||rect.right>d.right)desk.scrollLeft+=rect.left-d.left-24;
  }
  function show(r,list){
    found=r;paint(list);if(!HL)selectRange(r);
    reveal(r.getBoundingClientRect());
  }

  /* ===== panel Navigasi ===== */
  nav.innerHTML=`<div class="vnh"><b>Navigasi</b><button type="button" data-n="x" title="Tutup" aria-label="Tutup panel Navigasi">${X}</button></div>
    <div class="vns"><input type="search" placeholder="Cari di dokumen" aria-label="Cari di dokumen" enterkeyhint="search"></div>
    <div class="vnt" role="tablist"><button type="button" role="tab" data-t="h">JUDUL</button><button type="button" role="tab" data-t="r">HASIL</button></div>
    <div class="vnb vnh-list"></div>
    <div class="vnb vnr" hidden><div class="vnc"><span></span><button type="button" data-n="-1" aria-label="Hasil sebelumnya">▲</button><button type="button" data-n="1" aria-label="Hasil berikutnya">▼</button></div><div class="vnl"></div></div>`;
  const q=nav.querySelector('input'),hl=nav.querySelector('.vnh-list'),res=nav.querySelector('.vnr'),cnt=res.querySelector('.vnc span'),rl=res.querySelector('.vnl');
  let tab='h';
  function setTab(t){tab=t;nav.querySelectorAll('[data-t]').forEach(b=>{b.classList.toggle('on',b.dataset.t===t);b.setAttribute('aria-selected',b.dataset.t===t);});hl.hidden=t!=='h';res.hidden=t!=='r';fill();}
  function fill(){
    if(nav.hidden)return;
    if(tab==='h'){
      const list=heads(),y=hl.scrollTop;hl.textContent='';
      if(!list.length)hl.innerHTML='<p>Belum ada judul. Beri gaya Judul (Heading) pada teks agar muncul di sini.</p>';
      list.forEach(h=>{const b=document.createElement('button');b.type='button';b.textContent=h.textContent.trim();b.style.paddingLeft=(8+(+h.tagName[1]-1)*12)+'px';
        b.onclick=()=>{desk.scrollTop+=h.getBoundingClientRect().top-desk.getBoundingClientRect().top-12;};hl.appendChild(b);});
      hl.scrollTop=y;return;
    }
    const list=matches(navQ),y=rl.scrollTop;rl.textContent='';
    res.querySelector('.vnc').hidden=!navQ;
    if(!navQ){rl.innerHTML='<p>Ketik teks pada kotak di atas untuk mencarinya di dokumen.</p>';if(!pop)paint();return;}
    if(found&&!list.some(r=>same(r,found)))found=null;
    const cur=list.findIndex(r=>same(r,found));
    cnt.textContent=!list.length?'Tidak ditemukan':cur<0?`${list.length} hasil`:`Hasil ${cur+1} dari ${list.length}`;
    list.slice(0,500).forEach((r,i)=>{const b=document.createElement('button'),m=document.createElement('strong');b.type='button';if(i===cur)b.className='on';
      m.textContent=r.ctx[1];b.append(r.ctx[0],m,r.ctx[2]);b.onclick=()=>{show(r,list);fill();};rl.appendChild(b);});
    rl.scrollTop=y;paint(list);
  }
  function step(dir){const list=matches(navQ);if(!list.length)return;let i=list.findIndex(r=>same(r,found));
    i=i<0?(dir>0?0:list.length-1):(i+dir+list.length)%list.length;show(list[i],list);fill();rl.children[i]?.scrollIntoView({block:'nearest'});}
  function setNav(open){
    /* di ponsel zoom dibiarkan, agar halaman tidak mengecil sampai tak terbaca saat panel dibuka */
    if(nav.hidden!==!open){nav.hidden=!open;viewMarks();refit(open);}
    if(!open){found=null;paint();}else fill();
  }
  let qt=0;
  q.addEventListener('input',()=>{clearTimeout(qt);qt=setTimeout(()=>{navQ=q.value;found=null;if(tab!=='r')setTab('r');else fill();},150);});
  q.addEventListener('keydown',e=>{if(e.key!=='Enter')return;e.preventDefault();clearTimeout(qt);if(navQ!==q.value){navQ=q.value;found=null;}if(tab!=='r')setTab('r');step(e.shiftKey?-1:1);});
  nav.addEventListener('click',e=>{e.stopPropagation();const t=e.target.closest('[data-t]'),n=e.target.closest('[data-n]');
    if(t)setTab(t.dataset.t);else if(n){if(n.dataset.n==='x')setNav(false);else step(+n.dataset.n);}});
  function openNav(t){
    setNav(true);setTab(t);
    if(t==='r'){const s=getSelection(),txt=s.rangeCount&&page.contains(s.anchorNode)?s.toString().trim():'';
      if(txt&&!txt.includes('\n')&&txt.length<80){q.value=navQ=txt;fill();}q.focus();q.select();}
  }

  /* ===== Pergi Ke ===== */
  const all=sel=>()=>[...page.querySelectorAll(sel)].filter(e=>!e.closest('.pgap')&&!e.closest('.hf'));
  function lines(){
    const out=[],r=document.createRange(),w=document.createTreeWalker(page,NodeFilter.SHOW_TEXT);
    for(let n;n=w.nextNode();){if(!n.data.trim()||n.parentElement.closest('.pgap'))continue;r.selectNodeContents(n);
      for(const c of r.getClientRects()){const last=out[out.length-1];if(!last||c.top>last.top+last.height/2||c.bottom<last.top)out.push(c);}}
    return out.map(c=>({getBoundingClientRect:()=>c}));
  }
  const KIND=[['page','Halaman','nomor halaman'],['section','Bagian','nomor bagian',all('.sbrk')],['line','Baris','nomor baris',lines],
    ['bookmark','Markah','nama markah',all('[id^="bm-"]')],['comment','Komentar','nomor komentar',all('.kmt')],['fn','Catatan Kaki','nomor catatan kaki',all('sup.fn')],
    ['en','Catatan Akhir','nomor catatan akhir',all('sup.en')],['field','Bidang','nomor bidang',all('.dt[data-fmt],.dprop,.cite,[data-instr]')],
    ['table','Tabel','nomor tabel',all('table')],['graphic','Gambar','nomor gambar',all('img,.wshape,.wchart')],['eq','Persamaan','nomor persamaan',all('.eq')],['head','Judul','nomor judul',heads]];
  const pos={};
  /* dir: +1 berikutnya, -1 sebelumnya; teks "5", "+4", "-2", atau nama markah */
  function goTo(kind,text,dir){
    const K=KIND.find(k=>k[0]===kind),v=text.trim(),rel=/^[+-]\d+$/.test(v),num=/^\d+$/.test(v);
    if(kind==='page'){
      const [h,count]=pageStep(),d=desk.getBoundingClientRect(),top=page.getBoundingClientRect().top;
      const cur=Math.max(0,Math.min(count-1,Math.floor((d.top+d.height/3-top)/h)));
      if(v&&!rel&&!num)return toast('Masukkan nomor halaman');
      const i=Math.max(0,Math.min(count-1,v?(rel?cur+ +v:+v-1):cur+dir));
      desk.scrollTop+=top+i*h-d.top-8;return;
    }
    const list=K[3]();
    if(!list.length)return toast(K[1]+' tidak ditemukan di dokumen');
    let i;
    if(v){
      if(kind==='bookmark'&&!rel&&!num)i=list.findIndex(e=>e.id.slice(3).toLowerCase()===v.toLowerCase());
      else if(rel)i=(pos[kind]??-1)+ +v;else if(num)i=+v-1;else i=-1;
      if(i<0||i>=list.length)return toast(K[1]+' tidak ditemukan');
    }else i=pos[kind]===undefined?(dir>0?0:list.length-1):(pos[kind]+dir+list.length)%list.length;
    pos[kind]=i;const el=list[i];
    if(el.nodeType){const r=document.createRange();r.selectNode(el);selectRange(r);}
    reveal(el.getBoundingClientRect());
  }

  /* ===== popup Cari dan Ganti ===== */
  const TABS=[['find','Car<u>i</u>'],['replace','Gan<u>t</u>i'],['go','<u>P</u>ergi Ke']];
  const OPT=[[['cs','Cocokkan huru<u>f</u> besar/kecil'],['whole','Hanya kata <u>u</u>tuh'],['wild','Gunakan wildcar<u>d</u>'],['sounds','Terdengar sepe<u>r</u>ti (Inggris)'],['forms','Semua <u>b</u>entuk kata (Inggris)']],
    [['prefix','Cocokkan awala<u>n</u>'],['suffix','Cocokkan akhira<u>n</u>'],['width','Samakan lebar setengah/penu<u>h</u>'],['punct','Abaikan tanda bac<u>a</u>'],['space','Abaikan s<u>p</u>asi']]];
  const SP_FIND=[['^p','Tanda Paragraf'],['^t','Karakter Tab'],['^?','Karakter Apa Saja'],['^#','Angka Apa Saja'],['^$','Huruf Apa Saja'],['^^','Karakter Tanda Sisipan'],['^%','§ Karakter Bagian'],['^v','¶ Karakter Paragraf'],['^n','Pemisah Kolom'],['^i','Elipsis'],['^j','Elipsis Lebar Penuh'],['^+','Garis Em'],['^q','Spasi 1/4 Em'],['^=','Garis En'],['^x','Jeda Opsional Tanpa Lebar'],['^z','Bukan Jeda Tanpa Lebar'],['^e','Tanda Catatan Akhir'],['^d','Bidang'],['^f','Tanda Catatan Kaki'],['^g','Grafik'],['^l','Pemisah Baris Manual'],['^m','Pemisah Halaman Manual'],['^~','Tanda Hubung Takterpisah'],['^s','Spasi Takterpisah'],['^-','Tanda Hubung Opsional'],['^b','Pemisah Bagian'],['^w','Spasi Kosong']];
  const SP_REP=[['^p','Tanda Paragraf'],['^t','Karakter Tab'],['^^','Karakter Tanda Sisipan'],['^%','§ Karakter Bagian'],['^v','¶ Karakter Paragraf'],['^c','Isi Papan Klip'],['^n','Pemisah Kolom'],['^+','Garis Em'],['^=','Garis En'],['^&','Teks yang Dicari'],['^l','Pemisah Baris Manual'],['^m','Pemisah Halaman Manual'],['^~','Tanda Hubung Takterpisah'],['^s','Spasi Takterpisah'],['^-','Tanda Hubung Opsional']];
  /* disimpan selama editor terbuka, seperti Word */
  const opt={},fmt={find:{},rep:{}};let dir='all',more=false,scope='main',menu=null;
  const read={list:[]};
  const closeMenu=()=>{if(menu){menu.remove();menu=null;}};
  document.addEventListener('pointerdown',e=>{if(menu&&!menu.contains(e.target)&&!(menu._o&&menu._o.contains(e.target)))closeMenu();},true);
  function dropdown(btn,items,pick){
    if(menu&&menu._o===btn)return closeMenu();closeMenu();
    const m=menu=document.createElement('div');m.className='frm';m.setAttribute('role','menu');m._o=btn;
    items.forEach(([k,label,off])=>{const b=document.createElement('button');b.type='button';b.setAttribute('role','menuitem');b.innerHTML=label;b.disabled=!!off;
      b.onclick=e=>{e.stopPropagation();closeMenu();pick(k);};m.appendChild(b);});
    wd.appendChild(m);
    const h=wd.getBoundingClientRect(),r=btn.getBoundingClientRect(),below=h.bottom-r.bottom-6,above=r.top-h.top-6,up=below<Math.min(m.scrollHeight,200)&&above>below;
    m.style.maxHeight=Math.min(up?above:below,h.height*.66)+'px';
    m.style.left=Math.max(4,Math.min(h.width-m.offsetWidth-4,r.left-h.left))+'px';
    m.style.top=(up?r.top-h.top-m.offsetHeight:r.bottom-h.top)+'px';
  }
  const scopeRoots=()=>scope==='hf'?[...root.querySelectorAll('.wsheet .hf,.wsheet .hfl>*')].filter(e=>e.textContent.trim()):[page];
  const describe=f=>[f.font,f.size&&f.size+' pt',f.bold!==undefined&&(f.bold?'Tebal':'Tidak Tebal'),f.italic!==undefined&&(f.italic?'Miring':'Tidak Miring'),
    f.under!==undefined&&(f.under?'Garis Bawah':'Tanpa Garis Bawah'),f.color&&'Warna '+f.color,f.hl!==undefined&&(f.hl?'Sorot':'Tanpa Sorot'),
    f.align&&{left:'Rata Kiri',center:'Tengah',right:'Rata Kanan',justify:'Rata Kiri-Kanan'}[f.align],f.lh&&'Spasi '+f.lh,f.style&&(f.style==='p'?'Gaya Normal':'Gaya Judul '+f.style[1])].filter(Boolean).join(', ');
  function fmtDlg(kind,f,done){
    const sel=(k,label,list,cur)=>`<label>${label}<select data-k="${k}"><option value="">(apa saja)</option>${list.map(([v,t])=>`<option value="${v}"${String(cur)===String(v)?' selected':''}>${t}</option>`).join('')}</select></label>`;
    const yn=(k,label)=>sel(k,label,[[1,'Ya'],[0,'Tidak']],f[k]===undefined?'':+f[k]);
    const body=kind==='font'?sel('font','Font',fonts.map(x=>[x,x]),f.font)+sel('size','Ukuran',[8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72].map(x=>[x,x]),f.size)+yn('bold','Tebal')+yn('italic','Miring')+yn('under','Garis bawah')
        +sel('color','Warna',[['#000000','Hitam'],['#ff0000','Merah'],['#0070c0','Biru'],['#00b050','Hijau'],['#ffc000','Jingga'],['#7030a0','Ungu'],['#ffffff','Putih']],f.color)
      :kind==='para'?sel('align','Perataan',[['left','Kiri'],['center','Tengah'],['right','Kanan'],['justify','Kiri-Kanan']],f.align)+sel('lh','Spasi baris',[[1,'1'],[1.15,'1,15'],[1.5,'1,5'],[2,'2']],f.lh)
      :sel('style','Gaya',[['p','Normal'],['h1','Judul 1'],['h2','Judul 2'],['h3','Judul 3']],f.style);
    const box=dlg({font:'Cari Font',para:'Cari Paragraf',style:'Cari Gaya'}[kind],`<div class="frfmt">${body}</div>`,d=>{
      d.querySelectorAll('[data-k]').forEach(x=>{const k=x.dataset.k,v=x.value;if(v==='')delete f[k];else f[k]=['bold','italic','under'].includes(k)?v==='1':['size','lh'].includes(k)?+v:v;});done();});
    box.style.zIndex=1003; /* di atas popup Cari dan Ganti */
  }
  function openPop(start){
    if(start==='replace'&&reading())start='find';
    const selText=(()=>{const s=getSelection(),t=s.rangeCount&&page.contains(s.anchorNode)?s.toString():'';return t.includes('\n')||t.length>80?'':t;})();
    closeMenu();scope='main';
    const p=movePane('wfr','Cari dan Ganti',.12),el=p.el;pop=p;
    const opts=`<div class="fro"><fieldset><legend>Opsi Pencarian</legend><label class="frd"><span>Ca<u>r</u>i:</span><select class="frdir"><option value="all">Semua</option><option value="down">Ke bawah</option><option value="up">Ke atas</option></select></label>
      <div class="frc">${OPT.map(col=>`<div>${col.map(o=>`<label><input type="checkbox" data-o="${o[0]}"><span>${o[1]}</span></label>`).join('')}</div>`).join('')}</div></fieldset>`;
    const foot=name=>`<fieldset><legend>${name}</legend><div class="frx"><button type="button" data-f="fmt">F<u>o</u>rmat ▾</button><button type="button" data-f="special">Khu<u>s</u>us ▾</button><button type="button" data-f="nofmt">Tanpa Pemformatan</button></div></fieldset></div>`;
    const row=(cls,label)=>`<label class="frr"><span>${label}</span><input type="text" class="${cls}" autocomplete="off"></label><p class="frk" data-for="${cls}"></p>`;
    const moreB='<button type="button" data-f="more" class="frmore"></button>';
    el.insertAdjacentHTML('beforeend',`<div class="frt" role="tablist">${TABS.map(t=>`<button type="button" role="tab" data-t="${t[0]}"${t[0]==='replace'&&reading()?' hidden':''}>${t[1]}</button>`).join('')}</div>
      <div class="frb">
        <div data-p="find">${row('frq','C<u>a</u>ri apa:')}<p class="frn" aria-live="polite"></p>
          <div class="frf">${moreB}<button type="button" data-f="read">Sorotan <u>B</u>aca ▾</button><button type="button" data-f="in">Cari <u>d</u>i ▾</button><button type="button" data-f="next" class="pri">Cari <u>B</u>erikutnya</button><button type="button" data-f="close">Batal</button></div>${opts}${foot('Cari')}</div>
        <div data-p="replace">${row('frq','Cari apa:')}${row('frw','Ganti den<u>g</u>an:')}<p class="frn" aria-live="polite"></p>
          <div class="frf">${moreB}<button type="button" data-f="rep"><u>G</u>anti</button><button type="button" data-f="repall">Ganti <u>S</u>emua</button><button type="button" data-f="next" class="pri">Cari Berikutnya</button><button type="button" data-f="close">Batal</button></div>${opts}${foot('Ganti')}</div>
        <div data-p="go"><div class="frg"><div><span>Per<u>g</u>i ke apa:</span><select size="6" aria-label="Pergi ke apa">${KIND.map(k=>`<option value="${k[0]}">${k[1]}</option>`).join('')}</select></div>
          <div><label><span class="frl"></span><input type="text" class="frv" autocomplete="off" list="frbm"></label><datalist id="frbm"></datalist><p>Ketik + dan – untuk berpindah dari posisi sekarang. Contoh: +4 akan maju empat item.</p></div></div>
          <div class="frf"><button type="button" data-f="prev">Sebelumny<u>a</u></button><button type="button" data-f="go" class="pri">Berikutnya</button><button type="button" data-f="close">Tutup</button></div></div>
      </div>`);
    /* tombol diam di bawah; hanya isi di atasnya yang digulir */
    el.querySelectorAll('[data-p]').forEach(p=>{const isi=document.createElement('div');isi.className='frs';isi.append(...[...p.children].filter(x=>!x.classList.contains('frf')));p.prepend(isi);});
    const E=s=>el.querySelector(s),EA=s=>[...el.querySelectorAll(s)],fq=EA('.frq'),rw=E('.frw'),kind=E('select[size]'),val=E('.frv');
    let cur='find',field=fq[0];
    const note=t=>EA('.frn').forEach(x=>x.textContent=t);
    const term=()=>fq[0].value;
    const side=()=>cur==='replace'&&field===rw?'rep':'find';
    const keep=()=>{const h=wd.clientHeight;if(el.offsetTop+el.offsetHeight>h-4)el.style.top=Math.max(0,h-el.offsetHeight-4)+'px';el.style.maxHeight=(h-el.offsetTop-4)+'px';};
    function sync(){
      EA('.fro').forEach(x=>x.hidden=!more);EA('.frmore').forEach(b=>b.innerHTML=more?'&lt;&lt; <u>L</u>ebih Sedikit':'<u>L</u>ainnya &gt;&gt;');
      EA('.frdir').forEach(x=>x.value=dir);
      EA('[data-o]').forEach(c=>{const k=c.dataset.o;c.checked=!!opt[k];c.disabled=(!!opt.wild&&['cs','whole','sounds','forms','prefix','suffix','punct','space'].includes(k));});
      EA('.frk').forEach(x=>{const d=describe(fmt[x.dataset.for==='frw'?'rep':'find']);x.textContent=d?'Format: '+d:'';x.hidden=!d;});
      EA('[data-f=nofmt]').forEach(b=>b.disabled=!E_.has(fmt[side()]));
    }
    const changed=()=>{found=null;foundQ='';paint();note('');sync();};
    const setT=t=>{cur=t;closeMenu();field=E(`[data-p="${t}"] .frq`)||field;EA('[data-t]').forEach(b=>{b.classList.toggle('on',b.dataset.t===t);b.setAttribute('aria-selected',b.dataset.t===t);});
      EA('[data-p]').forEach(x=>x.classList.toggle('off',x.dataset.p!==t));if(t==='replace')scope='main';sync();
      const f=t==='go'?(matchMedia('(pointer:coarse)').matches?null:val):E(`[data-p="${t}"] .frq`);f&&f.focus({preventScroll:true});};
    function list(){
      try{const o=opt.wild?{wild:true,width:opt.width}:opt;return E_.has(fmt.find)||term()?scopeRoots().length?E_.find(scopeRoots(),term(),o,fmt.find):[]:[];}
      catch(e){note(e.message);toast(e.message);return null;}
    }
    function findNext(){
      if(!term()&&!E_.has(fmt.find))return false;const l=list();if(!l)return false;
      if(!l.length){found=null;paint();note('Tidak ditemukan');toast('Tidak ditemukan');return false;}
      const s=getSelection(),from=found&&found.startContainer.isConnected?found:(s.rangeCount&&page.contains(s.anchorNode)&&scope==='main'?s.getRangeAt(0):null);
      const again=found&&from===found,at=x=>x.compareBoundaryPoints(Range.START_TO_START,from);
      let r;
      if(dir==='up'){r=from?[...l].reverse().find(x=>at(x)<0):l[l.length-1];if(!r)r=l[l.length-1];}
      else{r=from?l.find(x=>again?at(x)>0:at(x)>=0):l[0];if(!r){if(dir==='down'&&from){note('Sudah sampai akhir dokumen');toast('Sudah sampai akhir dokumen');}r=l[0];}}
      foundQ=term();show(r);note(`${l.indexOf(r)+1} dari ${l.length}`);return true;
    }
    const clip=async()=>{if(!rw.value.includes('^c'))return'';try{return await navigator.clipboard.readText();}catch{toast('Papan klip tidak bisa dibaca');return null;}};
    const simple=p=>p.length<=1&&typeof(p[0]??'')==='string'&&!/\t/.test(p[0]??'');
    const changedDoc=()=>{page.dispatchEvent(new Event('input',{bubbles:true}));stats();};
    async function replaceOne(){
      const c=await clip();if(c===null)return;
      const l=list();if(!l)return;
      const hit=found&&l.find(x=>same(x,found)&&x.compareBoundaryPoints(Range.END_TO_END,found)===0);
      if(!hit)return void findNext();
      const parts=E_.parts(rw.value,hit,c,opt);let done;
      focus();
      if(simple(parts)&&!E_.has(fmt.rep)&&!hit.toString().includes('\n')&&hit.startContainer.nodeType===3&&parts.length){
        selectRange(hit);document.execCommand('insertText',false,parts[0]);done=getSelection().getRangeAt(0).cloneRange();
      }else{done=rw.value||!E_.has(fmt.rep)?E_.replace(hit,parts,page):hit;E_.format(done,fmt.rep,page);done.collapse(false);changedDoc();}
      /* lanjut mencari setelah teks pengganti agar tidak mengganti hasil ganti */
      found=null;const n=list()||[],r=n.find(x=>x.compareBoundaryPoints(Range.START_TO_START,done)>=0)||n[0];
      if(r){show(r);note(`${n.indexOf(r)+1} dari ${n.length}`);}else{paint();note('Tidak ada lagi yang cocok');}
      stats();
    }
    async function replaceAll(){
      const c=await clip();if(c===null)return;
      const l=list();if(!l)return;
      for(let i=l.length-1;i>=0;i--){const r=l[i];if(!r.startContainer.isConnected)continue;
        /* hanya format: teks dibiarkan */
        const done=!rw.value&&E_.has(fmt.rep)?r:E_.replace(r,E_.parts(rw.value,r,c,opt),page);E_.format(done,fmt.rep,page);}
      if(l.length)changedDoc();
      found=null;paint();note(l.length+' penggantian dibuat');toast(l.length+' penggantian dibuat');
    }
    const goLabel=()=>{E('[data-f=go]').textContent=val.value.trim()&&!/^[+-]/.test(val.value.trim())?'Pergi Ke':'Berikutnya';};
    const goKind=()=>{const k=KIND.find(x=>x[0]===kind.value);E('.frl').textContent=`Masukkan ${k[2]}:`;val.value='';goLabel();
      E('datalist').textContent='';if(k[0]==='bookmark')k[3]().forEach(e=>{const o=document.createElement('option');o.value=e.id.slice(3);E('datalist').appendChild(o);});};
    const readAll=()=>{const l=list();if(!l)return;read.list=l;if(HL){HL.delete('wdread');if(l.length)HL.set('wdread',new Highlight(...l));}note(l.length+' item disorot');};
    const readClear=()=>{read.list=[];HL&&HL.delete('wdread');note('');};
    function findIn(v){
      scope=v;found=null;paint();
      if(!term()&&!E_.has(fmt.find))return note(v==='hf'?'Mencari di header dan footer':'Mencari di dokumen utama');
      const l=list();if(!l)return;paint(l);if(l[0])reveal(l[0].getBoundingClientRect());
      note(`${l.length} item ditemukan di ${v==='hf'?'header dan footer':'dokumen utama'}`);
    }
    function insert(code){
      const i=field,a=i.selectionStart??i.value.length,b=i.selectionEnd??a;i.setRangeText(code,a,b,'end');i.dispatchEvent(new Event('input',{bubbles:true}));i.focus({preventScroll:true});
    }
    el.addEventListener('click',e=>{
      if(e.target.closest('[data-x]')){clear();closeMenu();pop=null;return;}
      const t=e.target.closest('[data-t]'),f=e.target.closest('[data-f]');
      if(t)return setT(t.dataset.t);
      if(!f)return;const a=f.dataset.f;
      if(a==='close'){clear();closeMenu();pop=null;el.parentElement.remove();}
      else if(a==='next')findNext();else if(a==='rep')replaceOne();else if(a==='repall')replaceAll();
      else if(a==='more'){more=!more;closeMenu();el.style.maxHeight='';sync();keep();}
      else if(a==='read')dropdown(f,[['all','<u>S</u>orot Semua',!term()&&!E_.has(fmt.find)],['off','<u>H</u>apus Sorotan',!read.list.length]],v=>v==='all'?readAll():readClear());
      else if(a==='in')dropdown(f,[['main','<u>D</u>okumen Utama'],['hf','H<u>e</u>ader dan Footer',!root.querySelector('.wsheet .hf,.wsheet .hfl>*')]],findIn);
      else if(a==='special')dropdown(f,side()==='rep'?SP_REP:SP_FIND,insert);
      else if(a==='nofmt'){fmt[side()]={};changed();}
      else if(a==='fmt'){const s=side(),k=fmt[s];
        dropdown(f,[['font','<u>F</u>ont…'],['para','<u>P</u>aragraf…'],['tabs','<u>T</u>ab…',true],['lang','<u>B</u>ahasa…',true],['frame','B<u>i</u>ngkai…',true],['style','<u>G</u>aya…'],['hl',(k.hl?'✓ ':'')+'<u>S</u>orot']],
          v=>{if(v==='hl'){if(k.hl===undefined)k.hl=true;else if(k.hl)k.hl=false;else delete k.hl;changed();}else fmtDlg(v,k,changed);});}
      else goTo(kind.value,a==='prev'?'':val.value,a==='prev'?-1:1);
    });
    el.addEventListener('change',e=>{const c=e.target;
      if(c.dataset.o){opt[c.dataset.o]=c.checked;changed();}else if(c.classList.contains('frdir')){dir=c.value;sync();}});
    el.addEventListener('focusin',e=>{if(e.target.matches('.frq,.frw')){field=e.target;sync();}});
    fq.forEach(i=>i.addEventListener('input',()=>{fq.forEach(o=>{if(o!==i)o.value=i.value;});found=null;paint();note('');}));
    el.addEventListener('keydown',e=>{e.stopPropagation();
      if(e.key==='Escape'){if(menu)return closeMenu();clear();pop=null;el.parentElement.remove();return;}
      if(e.key!=='Enter'||e.target.closest('button,[type=checkbox]'))return;e.preventDefault();if(cur==='go')goTo(kind.value,val.value,1);else findNext();});
    el.querySelector('.cfh').addEventListener('click',closeMenu);
    kind.addEventListener('change',goKind);val.addEventListener('input',goLabel);
    kind.value='page';goKind();fq.forEach(i=>i.value=selText);
    p.show();setT(start);
  }

  /* ===== dropdown Cari dan Pilih semua ===== */
  /* Pilih Objek: hanya objek yang bisa dipilih, teks tidak bisa diblok; aktif sampai menunya diketuk lagi.
     Halaman tetap contenteditable agar objek terpilih masih bisa dipotong/dihapus dan ribbon tidak jadi abu-abu. */
  const selOn=()=>wd.classList.contains('selobj'),sheet=page.closest('.wsheet')||page;
  /* rentang yang tepat membungkus objek terpilih */
  const isObj=r=>r.startContainer===r.endContainer&&r.endOffset===r.startOffset+1&&!!r.startContainer.childNodes[r.startOffset]?.classList?.contains('sel');
  const dropText=()=>{const s=getSelection();if(s.rangeCount&&sheet.contains(s.anchorNode)&&!isObj(s.getRangeAt(0)))s.removeAllRanges();};
  const stop=e=>{if(selOn())e.preventDefault();};
  sheet.addEventListener('selectstart',stop,true);
  sheet.addEventListener('mousedown',e=>{if(!e.target.closest('img'))stop(e);},true);
  sheet.addEventListener('dblclick',e=>{if(selOn()){e.preventDefault();e.stopPropagation();}},true);
  sheet.addEventListener('beforeinput',e=>{const s=getSelection();
    if(selOn()&&!(e.inputType.startsWith('delete')&&s.rangeCount&&isObj(s.getRangeAt(0))))e.preventDefault();},true);
  document.addEventListener('selectionchange',function sc(){if(!root.isConnected)return document.removeEventListener('selectionchange',sc);if(selOn())dropText();});
  function pickObj(on){if(on===selOn())return;wd.classList.toggle('selobj',on);
    if(on){page.setAttribute('inputmode','none');dropText();window.kbHide&&window.kbHide();toast('Ketuk objek untuk memilih. Ketuk Pilih Objek lagi untuk selesai.');}
    else page.removeAttribute('inputmode');}
  root.addEventListener('keydown',e=>{if((e.ctrlKey||e.metaKey)&&!e.altKey&&e.key.toLowerCase()==='g'){e.preventDefault();openPop('go');}});

  Object.assign(acts,{
    find(){openNav('r');},
    replace(){openPop('replace');},
    goto(){openPop('go');},
    findm(){popMenu([['nav','<u>C</u>ari','🔍'],['adv','Pencarian <u>L</u>anjutan…','🔍'],['go','<u>P</u>ergi Ke…','→']],v=>v==='nav'?openNav('r'):openPop(v==='adv'?'find':'go'));},
    selm(){const on=selOn();popMenu([['all','Pilih <u>S</u>emua',icons.selall,on?'dis':''],['obj','Pilih <u>O</u>bjek',icons.cur,on?'lit':''],
        ['sim','Pilih Semua <u>T</u>eks dengan Pemformatan Serupa (Tidak Ada Data)',''],['pane','<u>P</u>anel Pilihan…',icons.selpn]],
      v=>{if(v==='all'){focus();document.execCommand('selectAll');}else if(v==='obj')pickObj(!selOn());else if(v==='pane')openSelPane();else toast('Tidak ada data pemformatan serupa');});},
    vnav(){if(nav.hidden)openNav('h');else setNav(false);}
  });
  return{refresh:fill,openNav,openPop,clear(){pickObj(false);clear();q.value=navQ='';fill();}};
};
window.WordFindCSS=`
.wd .vnav{width:min(260px,55vw);flex:none;display:flex;flex-direction:column;overflow:hidden;padding:0;border-right:1px solid #ccc;background:#f8f8f8;color:#222;font-size:13px}
.wd .vnav[hidden],.wd .vnav [hidden]{display:none}
.wd .vnav .vnh{display:flex;align-items:center;padding:8px 8px 4px 12px}.wd .vnav .vnh b{flex:1;padding:0;color:#2b579a;font-size:18px;font-weight:300}
.wd .vnav button{border:0;background:none;color:inherit;font:inherit;cursor:pointer}
.wd .vnav .vnh button{width:30px;height:30px;display:flex;align-items:center;justify-content:center;padding:0}
.wd .vnav .vns{padding:0 10px}.wd .vnav .vns input{box-sizing:border-box;width:100%;height:32px;border:1px solid #ababab;background:#fff;color:#000;padding:0 8px;font-size:16px}
.wd .vnav .vnt{display:flex;gap:4px;padding:6px 10px 0;border-bottom:1px solid #ddd}.wd .vnav .vnt button{padding:6px 8px;border-bottom:2px solid transparent}.wd .vnav .vnt button.on{color:#2b579a;font-weight:700;border-bottom-color:#2b579a}
.wd .vnav .vnb{flex:1;min-height:0;overflow:auto;overscroll-behavior:contain;padding:4px}.wd .vnav .vnr{display:flex;flex-direction:column;overflow:hidden}
.wd .vnav .vnl{flex:1;min-height:0;overflow:auto;overscroll-behavior:contain}
.wd .vnav p{margin:8px;color:#666}
.wd .vnav .vnh-list button,.wd .vnav .vnl button{display:block;width:100%;text-align:left;padding:7px 8px;overflow-wrap:anywhere}
.wd .vnav .vnl button{border-bottom:1px solid #e4e4e4}
.wd .vnav .vnh-list button:hover,.wd .vnav .vnl button:hover,.wd .vnav .vnl button.on{background:#cde6f7}
.wd .vnav .vnc{display:flex;align-items:center;gap:2px;padding:2px 8px;color:#555}.wd .vnav .vnc span{flex:1}.wd .vnav .vnc button{width:28px;height:26px;font-size:10px}
::highlight(wdall){background:#fff2a8;color:#000}
.wd .fxov.movov:has(>.cfp.wfr),.wd .fxmin:has(>.cfp.wfr){pointer-events:none;background:none}
.wd .cfp.wfr{pointer-events:auto;width:min(640px,calc(100% - 12px));max-width:none;box-sizing:border-box;font-size:13px}
.wd .cfp.wfr .frt{display:flex;gap:0;padding:4px 10px 0;border-bottom:1px solid #d0d0d0}
.wd .cfp.wfr .frt button{min-width:76px;height:30px;padding:0 12px;border:1px solid #d0d0d0;border-bottom:0;background:#f0f0f0;color:#222;margin:0}
.wd .cfp.wfr .frt button.on{background:#fff;position:relative;top:1px;height:31px}
.wd .cfp.wfr .frt button[hidden]{display:none}
.wd .cfp.wfr .frb{display:grid;grid-template-rows:minmax(0,1fr);background:#fff;color:#222;overflow:hidden;max-height:66vh;min-height:0;flex:0 1 auto;padding:10px 12px}
.wd .cfp.wfr .frb>div{grid-area:1/1;display:flex;flex-direction:column;gap:8px;min-width:0;min-height:0}
.wfr .frs{flex:1 1 auto;min-height:0;overflow:auto;overscroll-behavior:contain;display:flex;flex-direction:column;gap:8px}
.wfr .frs>*{flex:none}.wd .cfp.wfr .frb>div.off{visibility:hidden}
.wd .cfp.wfr input[type=text],.wd .cfp.wfr select{box-sizing:border-box;width:100%;min-width:0;border:1px solid #ababab;background:#fff;color:#000;font-size:16px}
.wd .cfp.wfr input[type=text]{height:30px;padding:0 6px}
.wd .cfp.wfr .frr{display:flex;align-items:center;gap:8px}.wd .cfp.wfr .frr span{flex:none;width:96px}.wd .cfp.wfr .frr input{flex:1}
.wd .cfp.wfr p{margin:0}.wd .cfp.wfr .frn{min-height:16px;color:#555}
.wd .cfp.wfr .frg{display:grid;grid-template-columns:minmax(0,2fr) minmax(0,3fr);gap:12px}.wd .cfp.wfr .frg>div{display:flex;flex-direction:column;gap:4px;min-width:0}
.wd .cfp.wfr .frg label{display:flex;flex-direction:column;gap:4px;align-items:stretch}.wd .cfp.wfr .frg select{height:122px;font-size:13px}.wd .cfp.wfr .frg option{padding:1px 4px}
.wd .cfp.wfr .frf{display:flex;flex-wrap:wrap;justify-content:flex-end;gap:6px;margin-top:auto;padding-top:6px}
.wd .cfp.wfr .frf button{min-width:96px;height:30px;margin:0;padding:0 10px;border:1px solid #ababab;background:#f5f5f5;color:#111;border-radius:3px}
.wd .cfp.wfr .frf .frmore{margin-right:auto}
.wd .cfp.wfr [hidden]{display:none}
.wd .cfp.wfr .frk{font-size:12px;color:#555;margin:-4px 0 0 104px}
.wd .cfp.wfr .fro{display:flex;flex-direction:column;gap:8px}
.wd .cfp.wfr fieldset{border:0;border-top:1px solid #d0d0d0;margin:0;padding:4px 0 0;min-width:0}.wd .cfp.wfr legend{padding:0 6px 0 0}
.wd .cfp.wfr .frd{display:flex;flex-direction:row;align-items:center;gap:8px;margin-bottom:6px}.wd .cfp.wfr .frd select{width:120px;height:30px;font-size:14px}
.wd .cfp.wfr .frc{display:flex;flex-wrap:wrap;gap:0 16px}.wd .cfp.wfr .frc>div{flex:1 1 210px}
.wd .cfp.wfr .frc label{display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:8px;min-height:25px;text-align:left}.wd .cfp.wfr .frc input{width:16px;height:16px;flex:none;margin:0}
.wd .cfp.wfr .frc input:disabled+span{opacity:.45}
.wd .cfp.wfr .frx{display:flex;flex-wrap:wrap;gap:8px}
.wd .cfp.wfr .frx button{height:30px;min-width:96px;margin:0;padding:0 10px;border:1px solid #ababab;background:#f5f5f5;color:#111;border-radius:3px}
.wd .cfp.wfr button:disabled{opacity:.45}
.wd .frm{position:absolute;z-index:1002;overflow:auto;overscroll-behavior:contain;min-width:190px;padding:3px 0;background:#fff;color:#222;border:1px solid #aaa;box-shadow:0 4px 14px #0004;font-size:13px}
.wd .frm button{display:block;width:100%;border:0;background:none;color:inherit;font:inherit;text-align:left;padding:6px 16px 6px 28px;cursor:pointer;white-space:nowrap}
.wd .frm button:hover{background:#cde6f7}.wd .frm button:disabled{color:#999;background:none}
.wd .frfmt label{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:6px}.wd .frfmt select{width:160px}
::highlight(wdread){background:#ffff00;color:#000}
.wd .cfp.wfr .frf button.pri{border-color:#0067c0;box-shadow:inset 0 0 0 1px #0067c0}
.wd .spl{display:flex;align-items:stretch}.wd .spl>.b:first-child{flex:1}.wd .spl>.spa{min-width:18px;padding:0 3px;justify-content:center;font-size:10px}
.wd.selobj .wsheet,.wd.selobj .wsheet *{cursor:default;-webkit-user-select:none!important;user-select:none!important;-webkit-touch-callout:none}
.wd.selobj .wsheet img{cursor:move}
.wd.selobj .b[data-a=selm]{background:#cde6f7;border-color:#92c0e0}
`;
