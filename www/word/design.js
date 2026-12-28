/* Menu tab Desain: tema, gaya, warna, font, spasi, efek, watermark, warna halaman */
(function(){
const C8=s=>s.split(' ').map(x=>'#'+x);
/* [nama, dk2 lt2 a1..a6] */
const COL=`Office|44546a e7e6e6 5b9bd5 ed7d31 a5a5a5 ffc000 4472c4 70ad47
Office 2007 - 2010|1f497d eeece1 4f81bd c0504d 9bbb59 8064a2 4bacc6 f79646
Grayscale|000000 f8f8f8 dddddd b2b2b2 969696 808080 5f5f5f 4d4d4d
Blue Warm|242852 accbf9 4a66ac 629dd1 297fd5 7f8fa9 5aa2ae 9d90a0
Blue|17406d dbeff9 0f6fc6 009dd9 0bd0d9 10cf9b 7cca62 a5c249
Blue II|335b74 dfe3e5 1cade4 2683c6 27ced7 42ba97 3e8853 62a39f
Blue Green|373545 cedbe6 3494ba 58b6c0 75bda7 7a8c8e 84acb6 2683c6
Green|455f51 e3ded1 549e39 8ab833 c0cf3a 029676 4ab5c4 0989b1
Green Yellow|455f51 e2dfcc 99cb38 63a537 37a76f 44c1a3 4eb3cf 51c3f9
Yellow|39302a e5dedb ffca08 f8931d ce8d3e ec7016 e64823 9c6a6a
Yellow Orange|4e3b30 fbeec9 f0a22e a5644e b58b80 c3986d a19574 c17529
Orange|637052 ccddea e48312 bd582c 865640 9b8357 c2bc80 94a088
Orange Red|696464 e9e5dc d34817 9b2d1f a28e6a 956251 918485 855d5d
Red Orange|505046 eeece1 e84c22 ffbd47 b64926 ff8427 cc9900 b22600
Red|323232 e5c243 a5300f d55816 e19825 b19c7d 7f5f52 b27d49
Red Violet|454551 d8d9dc e32d91 c830cc 4ea6dc 4775e7 8971e1 d54773
Violet|373545 dcd8dc ad84c6 8784c7 5d739a 6997af 84acb6 6f8183
Violet II|632e62 eae5eb 92278f 9b57d3 755dd9 665eb8 45a5ed 5982db
Median|775f55 ebddc3 94b6d2 dd8047 a5ab81 d8b25c 7ba79d 968c8c
Paper|444d26 fefac9 a5b592 f3a447 e7bc29 d092a7 9c85c0 809ec2
Marquee|5e5e5e dddddd 418ab3 a6b727 f69200 838383 fec306 df5327
Slipstream|212745 b4dcfa 4e67c8 5eccf3 a7ea52 5dceaf ff8021 f14124
Aspect|323232 e3ded1 f07f09 9f2936 1b587c 4e8542 604878 c19859`.split('\n').map(l=>{const[n,c]=l.split('|'),a=C8(c);return{n,c:['#000000','#ffffff',...a,'#0563c1','#954f72']};});
const F=(n,h,b)=>({n,h,b:b||h});
const FNT=[F('Office','Calibri Light','Calibri'),F('Office 2007 - 2010','Cambria','Calibri'),F('Calibri','Calibri'),F('Arial','Arial'),F('Corbel','Corbel'),F('Candara','Candara'),F('Franklin Gothic','Franklin Gothic Medium','Franklin Gothic Book'),F('Century Gothic','Century Gothic'),F('Palatino Linotype','Palatino Linotype'),F('Tw Cen MT-Rockwell','Tw Cen MT','Rockwell'),F('Times New Roman-Arial','Times New Roman','Arial'),F('Constantia-Franklin Gothic','Constantia','Franklin Gothic Book'),F('Consolas-Verdana','Consolas','Verdana'),F('Arial Black-Arial','Arial Black','Arial'),F('Garamond-TrebuchetMS','Garamond','Trebuchet MS'),F('Gill Sans MT','Gill Sans MT'),F('TrebuchetMS','Trebuchet MS'),F('Cambria','Cambria'),F('Georgia','Georgia'),F('Verdana','Verdana'),F('Courier New','Courier New'),F('Segoe UI','Segoe UI'),F('Tahoma','Tahoma')];
/* [nama, indeks warna, indeks font] */
const THM=[['Office',0,0],['Facet',7,16],['Integral',5,9],['Ion',6,7],['Ion Boardroom',15,7],['Organic',11,14],['Retrospect',11,2],['Slice',4,7],['Wisp',12,7],['Banded',5,4],['Basis',8,4],['Berlin',13,16],['Circuit',3,9],['Dividend',15,15],['Frame',20,4],['Mesh',22,7],['Metropolitan',5,0],['Parallax',6,4],['Vapor Trail',21,7],['View',19,7]];
const PS=[['none','Tanpa Spasi Paragraf',0,1],['compact','Kompak',4,1],['tight','Rapat',6,1.15],['open','Terbuka',10,1.15],['relaxed','Longgar',6,1.5],['double','Ganda',8,2]];
const FX=['Office','Office 2007 - 2010','Subtle Solids','Banded Edge','Smokey Glass','Glow Edge','Grunge Texture','Frosted Glass','Top Shadow','Inset','Milk Glass','Riblet','Reflection','Extreme Shadow','Glossy'];
const FXF=['','drop-shadow(1px 1px 1px #0006)','saturate(.9)','contrast(1.2) drop-shadow(0 0 1px #000a)','opacity(.85) drop-shadow(0 2px 3px #0005)','drop-shadow(0 0 5px #5b9bd5)','contrast(1.35) saturate(.75)','brightness(1.1) opacity(.85)','drop-shadow(0 -3px 4px #0008)','brightness(.9) contrast(1.15)','brightness(1.25) opacity(.8)','drop-shadow(2px 2px 0 #0005)','drop-shadow(0 6px 2px #0003)','drop-shadow(6px 6px 6px #000a)','brightness(1.12) saturate(1.3)'];
const dark=(h,k)=>'#'+[1,3,5].map(i=>Math.round(parseInt(h.substr(i,2),16)*k).toString(16).padStart(2,'0')).join('');
const e=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');

window.WordDesignMenu=function(x){
  const{D,apply,open,close,dlg,dlgTetap,store,paper,root,toast,sets,card,border}=x;
  const colors=()=>[...COL,...store.get('dcol',[])],fonts=()=>[...FNT,...store.get('dfont',[])];
  const item=(k,t,ic)=>`<div class="mi" data-k="${k}">${ic?`<i class="dmi">${ic}</i>`:''}<span>${t}</span></div>`;
  const head=t=>`<div class="dmh">${t}</div>`,grid=(n,w,h)=>`<div class="dmg" style="grid-template-columns:repeat(${n},minmax(0,${w}px))">${h}</div>`;
  const menu=(a,html,fn)=>open(a,`<div class="dm">${html}</div>`,ev=>{const t=ev.target.closest('[data-k]');if(!t)return;close();fn(...t.dataset.k.split(':'));});
  const setColor=c=>apply({clr:c,hc:dark(c[4],.8)}),setFont=f=>apply({h:f.h,b:f.b});
  const fx=i=>{apply({efx:i});};
  const thumb=(t,i)=>{const c=COL[t[1]]||COL[0],f=FNT[t[2]];return `<button class="dmt" data-k="t:${i}"><span class="tp"><b style="font-family:'${f.h}',sans-serif;color:${c.c[2]}">Aa</b><span class="sw8">${c.c.slice(4,10).map(v=>`<i style="background:${v}"></i>`).join('')}</span><em style="background:${c.c[i%4+2]}"></em></span><small>${t[0]}</small></button>`;};
  const useTheme=(c,f,ex)=>apply({clr:c,hc:dark(c[4],.8),h:f.h,b:f.b,...ex});
  const wmSet=(t,diag)=>{delete paper.dataset.wm;paper.classList.remove('wmpic');['--wmf','--wmc','--wmo','--wmi','--wmk','--wmfl'].forEach(v=>paper.style.removeProperty(v));paper.classList.toggle('wm',!!t);if(!t)return;const s=paper.style;s.setProperty('--wmt',JSON.stringify(t));s.setProperty('--wmr',diag?'-45deg':'0deg');s.setProperty('--wms',Math.round(Math.min(140,760/(t.length*.6)))+'px');};
  const colorDlg=()=>{const cur=D.clr||COL[0].c,L=['Teks/Latar - Gelap 1','Teks/Latar - Terang 1','Teks/Latar - Gelap 2','Teks/Latar - Terang 2','Aksen 1','Aksen 2','Aksen 3','Aksen 4','Aksen 5','Aksen 6','Hyperlink','Hyperlink yang Diikuti'];
    const d=dlgTetap('Buat Warna Tema Baru',`<div class="dmd"><fieldset><legend>Warna tema</legend>${L.map((l,i)=>`<label class="cr">${l}<input type="color" data-i="${i}" value="${cur[i]}"></label>`).join('')}</fieldset><fieldset><legend>Contoh</legend><div class="smp"></div></fieldset></div><label>Nama: <input type="text" class="nm" value="Kustom ${store.get('dcol',[]).length+1}"></label><button type="button" class="rs">Atur Ulang</button>`,
      d=>{const n=d.querySelector('.nm').value.trim()||'Kustom',c=get();store.set('dcol',[...store.get('dcol',[]).filter(v=>v.n!==n),{n,c}]);setColor(c);},'Simpan');
    const inp=[...d.querySelectorAll('[data-i]')],get=()=>inp.map(i=>i.value);
    const draw=()=>{const c=get(),side=(bg,fg)=>`<div style="background:${bg};color:${fg}"><b>Teks</b><span class="sh" style="background:${c[4]}"></span><span class="br">${c.slice(4,10).map((v,i)=>`<i style="background:${v};height:${[14,28,40,32,24,12][i]}px"></i>`).join('')}</span><u style="color:${c[10]}">Hyperlink</u><u style="color:${c[11]}">Hyperlink</u></div>`;
      d.querySelector('.smp').innerHTML=side(c[2],c[1])+side(c[3],c[0]);};
    inp.forEach(i=>i.oninput=draw);d.querySelector('.rs').onclick=()=>{inp.forEach((i,k)=>i.value=cur[k]);draw();};draw();};
  const fontDlg=()=>{const list=[...new Set(FNT.flatMap(f=>[f.h,f.b]))].sort(),asian=['','SimSun','Microsoft YaHei','MS Mincho','Malgun Gothic'];
    const sel=(c,l,v)=>`<select class="${c}">${l.map(o=>`<option${o===v?' selected':''}>${o}</option>`).join('')}</select>`;
    const d=dlgTetap('Buat Font Tema Baru',`<fieldset><legend>Teks Latin</legend><div class="dmd"><div><label>Font judul (Latin): ${sel('fh',list,D.h)}</label><label>Font isi (Latin): ${sel('fb',list,D.b)}</label></div><div class="smf l"><h4>Judul</h4><p>Teks isi teks isi teks isi. Teks isi teks isi.</p></div></div></fieldset><fieldset><legend>Teks Asia Timur</legend><div class="dmd"><div><label>Font judul (Asia): ${sel('ah',asian,D.ah)}</label><label>Font isi (Asia): ${sel('ab',asian,D.ab)}</label></div><div class="smf a"><h4>标题</h4><p>正文文本正文文本。正文文本正文文本。</p></div></div></fieldset><label>Nama: <input type="text" class="nm" value="Kustom ${store.get('dfont',[]).length+1}"></label>`,
      d=>{const v=c=>d.querySelector('.'+c).value,n=v('nm').trim()||'Kustom',f={n,h:v('fh'),b:v('fb')};store.set('dfont',[...store.get('dfont',[]).filter(o=>o.n!==n),f]);apply({h:f.h,b:f.b,ah:v('ah'),ab:v('ab')});},'Simpan');
    const draw=()=>{const v=c=>d.querySelector('.'+c).value;[['.l','fh','fb'],['.a','ah','ab']].forEach(([s,h,b])=>{d.querySelector(s+' h4').style.fontFamily=v(h);d.querySelector(s+' p').style.fontFamily=v(b);});};
    d.querySelectorAll('select').forEach(s=>s.onchange=draw);draw();};
  /* ===== Kelola Gaya (Spasi Paragraf Kustom) ===== */
  const manage=()=>{
    const {sty,sched}=x,page=paper.querySelector('.page'),clone=o=>JSON.parse(JSON.stringify(o));
    const M=clone(D.mg||store.get('mgs',null)||{def:{},sty:{},list:{},limit:0});
    const L=i=>M.list[i]||(M.list[i]={pri:i?10:1,show:1,ok:1});sty.forEach((_,i)=>L(i));
    const F=['+Body',...new Set(FNT.flatMap(f=>[f.h,f.b]))],AS=['+Body Asian','SimSun','Microsoft YaHei','MS Mincho','Malgun Gothic'];
    const opt=(l,v)=>l.map(o=>{const[k,n]=Array.isArray(o)?o:[o,o];return `<option value="${e(k)}"${String(k)===String(v)?' selected':''}>${e(n)}</option>`;}).join('');
    const sel=(k,t,l,v)=>`<label>${t}<select data-f="${k}">${opt(l,v)}</select></label>`;
    const num=(k,t,v,st=1,min=0)=>`<label>${t}<input type="number" data-f="${k}" value="${v}" step="${st}" min="${min}"></label>`;
    const bt=(a,t,off)=>`<button type="button" data-m="${a}"${off?' disabled':''}>${t}</button>`;
    const o=M.def,lh=+D.lh,lk=[1,1.5,2].includes(lh)?lh:'m';
    const top=`<div class="mr">${sel('sort','Urutan',[['rec','Sesuai rekomendasi'],['abc','Abjad']],'rec')}<label class="ck"><input type="checkbox" data-f="only">Hanya gaya yang direkomendasikan</label></div>`;
    const tabs=['Edit','Rekomendasi','Batasi','Atur Default'];
    const d=dlg('Kelola Gaya',`<div class="mtabs">${tabs.map((t,i)=>`<button type="button" data-tb="${i}">${t}</button>`).join('')}</div>
<div data-pg="0">${top}<span>Pilih gaya untuk diedit</span><div class="ml"></div><span class="pvt"></span><div class="mr"><div class="pv"></div>${bt('mod','Ubah…')}${bt('del','Hapus')}</div><div class="ds"></div><div class="mr">${bt('new','Gaya Baru…')}</div></div>
<div data-pg="1">${top}<span>Pilih gaya, lalu atur apakah direkomendasikan dan urutannya</span><div class="ml"></div><div class="mr">${bt('all','Pilih Semua')}${bt('built','Pilih Bawaan')}</div><span>Prioritas urutan rekomendasi</span><div class="mr">${bt('up','Naikkan')}${bt('down','Turunkan')}${bt('last','Jadikan Terakhir')}${bt('val','Beri Nilai…')}</div><span>Tampilan gaya</span><div class="mr">${bt('show','Tampilkan')}${bt('used','Sembunyikan sampai dipakai')}${bt('hide','Sembunyikan')}</div></div>
<div data-pg="2">${top}<span>Pilih gaya untuk diatur ketersediaannya</span><div class="ml"></div><div class="mr">${bt('vis','Pilih Terlihat')}${bt('built','Pilih Bawaan')}${bt('all','Pilih Semua')}</div><span>Ketersediaan gaya terpilih</span><div class="mr">${bt('permit','Izinkan')}${bt('restrict','Batasi')}</div><label class="ck"><input type="checkbox" data-f="limit"${M.limit?' checked':''}>Batasi pemformatan ke gaya yang diizinkan</label><label class="ck off"><input type="checkbox" disabled>Izinkan AutoFormat menimpa pemformatan</label>${[['nothm','Blokir pergantian Tema atau Skema'],['noss','Blokir pergantian kumpulan gaya']].map(([k,t])=>`<label class="ck"><input type="checkbox" data-f="${k}"${M[k]?' checked':''}>${t}</label>`).join('')}</div>
<div data-pg="3"><div class="mr">${sel('font','Font teks Latin',F,o.font||'+Body')}${num('size','Ukuran',o.size||11,.5,1)}</div><div class="mr">${sel('asian','Font teks Asia',AS,o.asian||'+Body Asian')}<label>Warna font<input type="color" data-f="color" value="${o.color||'#000000'}"></label></div>
<h4>Posisi Paragraf</h4><div class="mr">${num('left','Kiri (cm)',o.left||0,.1)}${sel('sp','Khusus',[['','(tidak ada)'],['first','Baris pertama'],['hang','Menggantung']],o.sp||'')}${num('by','Sebesar (cm)',o.by||1.27,.1)}</div><div class="mr">${num('right','Kanan (cm)',o.right||0,.1)}${sel('align','Perataan',[['left','Kiri'],['center','Tengah'],['right','Kanan'],['justify','Rata kiri-kanan']],o.align||'left')}</div>
<h4>Spasi Paragraf</h4><div class="mr">${num('before','Sebelum (pt)',o.before||0)}${sel('ln','Spasi baris',[[1,'Tunggal'],[1.5,'1,5 baris'],[2,'Ganda'],['m','Kelipatan']],lk)}${num('at','Sebesar',lh,.05,.8)}</div><div class="mr">${num('after','Sesudah (pt)',D.ps)}</div></div>
<div class="mr"><label class="ck"><input type="radio" name="scope" checked>Hanya di dokumen ini</label><label class="ck"><input type="radio" name="scope" data-f="tpl">Dokumen baru dari templat ini</label></div><div class="mr">${bt('imp','Impor')}${bt('exp','Ekspor')}</div>`,()=>ok(),'OK');
    d.querySelector('.dg').classList.add('mst','tetap');
    const q=s=>d.querySelector(s),f=k=>q(`[data-f="${k}"]`);
    let tab=3,pick=new Set([0]),sort='rec',only=false;
    const order=()=>sty.map((_,i)=>i).filter(i=>!only||L(i).show===1).sort((a,b)=>sort==='abc'?sty[a][0].localeCompare(sty[b][0]):L(a).pri-L(b).pri||a-b);
    const css=i=>{const c=M.sty[i]||{};return (c.font?`font-family:'${c.font}';`:'')+(c.size?`font-size:${c.size}pt;`:'')+(c.color?`color:${c.color};`:'')+(c.bold?'font-weight:700;':'');};
    const draw=()=>{
      d.querySelectorAll('[data-pg]').forEach(g=>g.hidden=+g.dataset.pg!==tab);d.querySelectorAll('[data-tb]').forEach(b=>b.classList.toggle('on',+b.dataset.tb===tab));
      d.querySelectorAll('[data-f=sort]').forEach(x=>x.value=sort);d.querySelectorAll('[data-f=only]').forEach(x=>x.checked=only);
      const l=q(`[data-pg="${tab}"] .ml`);if(!l)return;const y=l.scrollTop;
      l.innerHTML=order().map(i=>{const r=L(i);return `<div data-i="${i}" class="${pick.has(i)?'on':''}${r.show!==1||(tab===2&&!r.ok)?' dim':''}">${tab===1?`<b>${r.pri}</b>`:tab===0?`<b>${sty[i][1]==='i'?'a':'¶'}</b>`:''}${sty[i][0]}${r.show===2?' (Sembunyi sampai dipakai)':r.show===0?' (Disembunyikan)':''}${tab===2&&!r.ok?' (Dibatasi)':''}</div>`;}).join('');l.scrollTop=y;
      if(tab===0){const i=[...pick][0]??0,c=M.sty[i]||{};q('.pvt').textContent='Pratinjau '+sty[i][0];q('.pv').textContent=c.font||'+Body';q('.pv').style.cssText=css(i);
        q('.ds').textContent=`Font: ${c.font||'+Body ('+D.b+')'}, ${c.size||f('size').value} pt. Spasi baris: ${f('at').value}. Sesudah: ${f('after').value} pt.`;}
    };
    /* judul & tombol diam, isi maks. 66% tinggi layar */
    const dlgT=(...a)=>{const d=dlg(...a);d.querySelector('.dg').classList.add('tetap');return d;};
    const edit=(title,i)=>{const c=i===null?{}:M.sty[i]||{},own=store.get('mystyles',[]);
      dlgT(title,(i===null?`<label>Nama gaya <input type="text" class="nm" value="Gaya ${own.length+1}"></label>`:'')+`<label>Font <select class="a">${opt(F,c.font||'+Body')}</select></label><label>Ukuran (pt) <input type="number" class="b" min="1" value="${c.size||''}"></label><label>Warna <input type="color" class="c" value="${c.color||'#000000'}"></label><label>Tebal <input type="checkbox" class="t"${c.bold?' checked':''}></label>`,v=>{const g=k=>v.querySelector(k),n={font:g('.a').value==='+Body'?'':g('.a').value,size:+g('.b').value||0,color:g('.c').value==='#000000'?'':g('.c').value,bold:g('.t').checked};
        if(i!==null)M.sty[i]=n;else{M.sty.tmp=n;store.set('mystyles',[...own,{name:g('.nm').value.trim()||'Gaya '+(own.length+1),css:css('tmp')}]);delete M.sty.tmp;toast('Gaya tersimpan di galeri Gaya');}draw();});};
    const act=a=>{const P=[...pick],all=order();
      if(a==='all'||a==='built')pick=new Set(all);
      else if(a==='vis')pick=new Set(all.filter(i=>L(i).show===1));
      else if(a==='up'||a==='down')P.forEach(i=>L(i).pri=Math.max(1,L(i).pri+(a==='up'?-1:1)));
      else if(a==='last')P.forEach(i=>L(i).pri=100);
      else if(a==='val'){const v=parseInt(prompt('Nilai prioritas (1-100)',L(P[0]||0).pri),10);if(v)P.forEach(i=>L(i).pri=Math.min(100,Math.max(1,v)));}
      else if(a==='show'||a==='used'||a==='hide')P.forEach(i=>L(i).show=a==='show'?1:a==='used'?2:0);
      else if(a==='permit'||a==='restrict')P.forEach(i=>L(i).ok=a==='permit'?1:0);
      else if(a==='mod')edit('Ubah Gaya',P[0]??0);
      else if(a==='new')edit('Buat Gaya Baru',null);
      else if(a==='del'){const own=store.get('mystyles',[]);if(!own.length)return toast('Gaya bawaan tidak bisa dihapus, dan belum ada gaya buatan sendiri');
        dlgT('Hapus Gaya',`<label>Gaya buatan sendiri<select class="a">${own.map((s,i)=>`<option value="${i}">${e(s.name)}</option>`).join('')}</select></label>`,v=>{store.set('mystyles',own.filter((_,i)=>i!==+v.querySelector('.a').value));toast('Gaya dihapus');},'Hapus');}
      else if(a==='exp'){const u=document.createElement('a');u.href=URL.createObjectURL(new Blob([JSON.stringify(M)],{type:'application/json'}));u.download='kelola-gaya.json';u.click();}
      else if(a==='imp'){const n=document.createElement('input');n.type='file';n.accept='.json';n.onchange=()=>n.files[0].text().then(t=>{const v=JSON.parse(t);if(!v.def||!v.sty||!v.list)throw 0;d.remove();D.mg=v;manage();}).catch(()=>toast('Berkas tidak valid'));n.click();}
      draw();};
    d.addEventListener('click',ev=>{const t=ev.target,m=t.closest('[data-m]'),b=t.closest('[data-tb]'),r=t.closest('[data-i]');
      if(m)act(m.dataset.m);else if(b){tab=+b.dataset.tb;draw();}else if(r){const i=+r.dataset.i;if(tab===0)pick=new Set([i]);else pick.has(i)?pick.delete(i):pick.add(i);draw();}});
    d.addEventListener('change',ev=>{const t=ev.target,k=t.dataset.f;if(k==='sort')sort=t.value;else if(k==='only')only=t.checked;else if(k==='ln'&&t.value!=='m')f('at').value=t.value;else if(k==='at')f('ln').value='m';draw();});
    const ok=()=>{const v=k=>f(k).value,n=k=>+v(k)||0;
      M.def={font:v('font')==='+Body'?'':v('font'),asian:v('asian')==='+Body Asian'?'':v('asian'),size:n('size')===11?0:n('size'),color:v('color')==='#000000'?'':v('color'),left:n('left'),right:n('right'),sp:v('sp'),by:n('by'),align:v('align')==='left'?'':v('align'),before:n('before')};
      M.limit=f('limit').checked?1:0;M.nothm=f('nothm').checked?1:0;M.noss=f('noss').checked?1:0;D.mg=M;store.set('mgs',M);const ps=Math.max(0,n('after')),lh=n('at')||1;apply({ps,lh});style(M);
      if(f('tpl').checked){store.set('mgtpl',{M,ps,lh,css:root.querySelector('style.mgcss').textContent});toast('Dipakai juga untuk dokumen baru');}
      page.dispatchEvent(new Event('input',{bubbles:true}));sched();};
    draw();
  };
  const style=M=>{const {sty}=x,o=M.def;let el=root.querySelector('style.mgcss');if(!el){el=document.createElement('style');el.className='mgcss';root.appendChild(el);}
    const fam=[o.font,o.asian].filter(Boolean).map(v=>`'${v}'`);if(o.asian&&!o.font)fam.unshift('var(--bf)');
    let c=(fam.length?`font-family:${fam};`:'')+(o.size?`font-size:${o.size}pt;`:'')+(o.color?`color:${o.color};`:'')+(o.left?`margin-left:${o.left}cm;`:'')+(o.right?`margin-right:${o.right}cm;`:'')+(o.align?`text-align:${o.align};`:'')+(o.before?`margin-top:${o.before}pt;`:'')+(o.sp==='first'?`text-indent:${o.by}cm;`:o.sp==='hang'?`text-indent:-${o.by}cm;padding-left:${o.by}cm;`:'');
    let out=c?`.wd .page p:not(.s-nosp){${c}}`:'';
    for(const[i,v]of Object.entries(M.sty)){const s=sty[i];if(!s)continue;const k=s[2]?'.'+s[2]:s[1]==='p'?'p:not([class])':s[1]==='i'?'i:not([class])':s[1];
      const r=(v.font?`font-family:'${v.font}';`:'')+(v.size?`font-size:${v.size}pt;`:'')+(v.color?`color:${v.color};`:'')+(v.bold?'font-weight:700;':'');if(r)out+=`.wd .page ${k}{${r}}`;}
    el.textContent=out;
    root.classList.toggle('nothm',!!M.nothm);root.classList.toggle('noss',!!M.noss);
    /* galeri Gaya di Beranda mengikuti urutan, tampil/sembunyi, dan pembatasan */
    root.querySelectorAll('.gal [data-a^="style:"]').forEach(b=>{const r=M.list[b.dataset.a.split(':')[1]];if(!r)return;b.style.order=r.pri;const s=sty[b.dataset.a.split(':')[1]],used=s&&paper.querySelector('.page '+(s[2]?'.'+s[2]:s[1]));b.style.display=r.show===1||(r.show===2&&used)?'':'none';b.disabled=!!(M.limit&&!r.ok);b.style.opacity=b.disabled?.35:'';});
  };
  /* ===== Efek Isian: gradasi, tekstur, pola, gambar (diulang per halaman) ===== */
  const fillDlg=()=>{
    const cv=(n,fn)=>{const c=document.createElement('canvas');c.width=c.height=n;const g=c.getContext('2d');fn(g,n);return c.toDataURL();};
    let seed=1;const rnd=()=>(seed=(seed*16807)%2147483647)/2147483647;
    /* tekstur dibuat sendiri: [nama, warna dasar, warna corak, jenis] */
    const TX=[['Papirus','#f2dc9c','#d9b866','w'],['Kanvas','#e9e1d0','#c4b79c','w'],['Denim','#5d82c0','#2f4f8f','w'],['Anyaman','#c9a96a','#80622f','w'],['Tetesan air','#bfe6ee','#ffffff','d'],['Kertas kusut','#b98f63','#7d5a38','b'],['Kertas fosil','#e6c59a','#a9754a','b'],['Kertas daur ulang','#c4b7a6','#6e6258','n'],['Marmer hijau','#1f5137','#5c9373','b'],['Marmer putih','#ececec','#b4b4b4','b'],['Marmer cokelat','#4a2a14','#946136','b'],['Granit','#c9c9c9','#4d4d4d','n'],['Kertas koran','#efefef','#b9b9b9','n'],['Perkamen halus','#e3dccd','#b3a78f','n'],['Kertas buket','#fdf0d5','#f3d9a6','b'],['Perkamen','#f1ddb3','#d6b878','b']];
    const tex=i=>{const[,a,b,k]=TX[i];seed=i*97+11;return cv(96,(g,n)=>{g.fillStyle=a;g.fillRect(0,0,n,n);g.fillStyle=g.strokeStyle=b;
      if(k==='w')for(let y=0;y<n;y+=4)for(let x=0;x<n;x+=4){g.globalAlpha=.25+rnd()*.6;(x+y)%8?g.fillRect(x,y+1,4,2):g.fillRect(x+1,y,2,4);}
      else for(let t=0,m=k==='n'?2600:k==='d'?45:130;t<m;t++){const x=rnd()*n,y=rnd()*n,r=k==='n'?1:k==='d'?2+rnd()*5:3+rnd()*12;g.globalAlpha=k==='b'?.12+rnd()*.2:.3+rnd()*.6;g.beginPath();g.ellipse(x,y,r,k==='b'?r*.5:r,rnd()*3,0,7);k==='d'?g.stroke():g.fill();}});};
    /* 48 pola 8x8 */
    const B=[0,32,8,40,48,16,56,24,12,44,4,36,60,28,52,20,3,35,11,43,51,19,59,27,15,47,7,39,63,31,55,23];
    const dens=[3,6,10,13,16,20,26,32,38,44,51,58].map(d=>(x,y)=>B[(y%4)*8+x]<d);
    const PT=[...dens,
      (x,y)=>(x-y+8)%4<1,(x,y)=>(x+y)%4<1,(x,y)=>(x-y+8)%4<2,(x,y)=>(x+y)%4<2,(x,y)=>(x-y+8)%8<3,(x,y)=>(x+y)%8<3,
      (x,y)=>x%4<1,(x,y)=>y%4<1,(x,y)=>x%2<1,(x,y)=>y%2<1,(x,y)=>x%4<2,(x,y)=>y%4<2,
      (x,y)=>(x-y+8)%4<1&&y<4,(x,y)=>(x+y)%4<1&&y<4,(x,y)=>y%4<1&&x<4,(x,y)=>x%4<1&&y<4,(x,y)=>(x*3+y*5)%11<2,(x,y)=>(x*5+y*3)%7<3,
      (x,y)=>(y+[0,1,2,3,3,2,1,0][x])%4<1,(x,y)=>(y+[0,1,0,1,0,1,0,1][x])%4<1,(x,y)=>x===y||(x+y===7&&x<4),(x,y)=>y%4===0||x===(y<4?0:4),(x,y)=>(x+y)%8===0||(x-y+8)%8===0,(x,y)=>x%4===0&&y%2===0||y%4===0&&x%2===0,
      (x,y)=>x%8===0&&y%2===0||y%8===0&&x%2===0,(x,y)=>x===0||y===0,(x,y)=>x%4===0||y%4===0,(x,y)=>(x<4)!==(y<4),(x,y)=>(x%4<2)!==(y%4<2),(x,y)=>Math.abs(x-3.5)+Math.abs(y-3.5)<4];
    const pat=(i,fg,bg)=>cv(8,g=>{for(let y=0;y<8;y++)for(let x=0;x<8;x++){g.fillStyle=PT[i](x,y)?fg:bg;g.fillRect(x,y,1,1);}});
    const PRE={'Matahari Terbenam':['#000082','#ff8200','#ffd000'],'Awal Malam':['#000000','#000040','#400040'],'Laut':['#03d4a8','#21d6e0','#0087e6'],'Emas':['#e6dcac','#e6b800','#c7a300'],'Perak':['#ffffff','#b2b2b2','#e6e6e6'],'Pelangi':['#ff0000','#ffff00','#00b050','#0070c0']};
    const S={tab:0,mode:'one',c1:'#5b9bd5',c2:'#ffffff',pre:'Emas',dark:80,from:0,to:0,dir:'180deg',va:0,tx:-1,pt:-1,fg:'#000000',bg:'#ffffff',pic:'',pn:'',lock:1};
    const T='var(--pgT,1072px)';
    const rgba=(h,t)=>`rgba(${[1,3,5].map(i=>parseInt(h.substr(i,2),16))},${1-t/100})`;
    const grad=v=>{let c=S.mode==='pre'?[...PRE[S.pre]]:[S.c1,S.mode==='two'?S.c2:S.dark>=50?tint(S.c1,(S.dark-50)/50):dark(S.c1,S.dark/50)];
      const n=c.length;c=c.map((h,i)=>rgba(h,S.from+(S.to-S.from)*i/(n-1)));
      if(v===1)c.reverse();else if(v===2)c=[...c,...c.slice(0,-1).reverse()];else if(v===3)c=[...[...c].reverse(),...c.slice(1)];
      return S.dir==='center'?`radial-gradient(circle,${c})`:S.dir==='corner'?`radial-gradient(circle at top left,${c})`:`linear-gradient(${S.dir},${c})`;};
    const tint=(h,t)=>'#'+[1,3,5].map(i=>{const v=parseInt(h.substr(i,2),16);return Math.round(v+(255-v)*t).toString(16).padStart(2,'0');}).join('');
    const value=()=>S.tab===0?`${grad(S.va)} 0 0 / 100% ${T}`:S.tab===1?(S.tx<0?'':`url(${tex(S.tx)})`):S.tab===2?(S.pt<0?'':`url(${pat(S.pt,S.fg,S.bg)})`):S.pic?`url(${S.pic}) top center / ${S.lock?'auto':'100%'} ${T}`:'';
    const rad=(k,l)=>`<div class="fr"><b>${l[0]}</b>${l[1].map(([v,n])=>`<label class="ck"><input type="radio" name="${k}" value="${v}"${String(S[k])===String(v)?' checked':''}>${n}</label>`).join('')}</div>`;
    const inp=(k,t,type)=>`<label data-w="${k}">${t}<input type="${type}" data-f="${k}" value="${S[k]}"${type==='range'?' min="0" max="100"':''}></label>`;
    const d=dlg('Efek Isian',`<div class="mtabs">${['Gradasi','Tekstur','Pola','Gambar'].map((t,i)=>`<button type="button" data-tb="${i}">${t}</button>`).join('')}</div>
<div data-pg="0">${rad('mode',['Warna',[['one','Satu warna'],['two','Dua warna'],['pre','Preset']]])}<div class="mr">${inp('c1','Warna 1','color')}${inp('c2','Warna 2','color')}${inp('dark','Gelap ↔ Terang','range')}<label data-w="pre">Preset<select data-f="pre">${Object.keys(PRE).map(n=>`<option${n===S.pre?' selected':''}>${n}</option>`).join('')}</select></label></div><div class="mr">${inp('from','Transparansi dari (%)','range')}${inp('to','sampai (%)','range')}</div><div class="mr">${rad('dir',['Gaya arsiran',[['180deg','Horizontal'],['90deg','Vertikal'],['45deg','Diagonal naik'],['135deg','Diagonal turun'],['corner','Dari sudut'],['center','Dari tengah']]])}<div class="fr"><b>Varian</b><div class="vg">${[0,1,2,3].map(i=>`<button type="button" data-va="${i}"></button>`).join('')}</div></div></div></div>
<div data-pg="1"><div class="tg">${TX.map((t,i)=>`<button type="button" data-tx="${i}" title="${t[0]}" style="background-image:url(${tex(i)})"></button>`).join('')}</div><span class="nm2"></span><div class="mr"><button type="button" data-file="tx">Tekstur Lain…</button></div></div>
<div data-pg="2"><div class="pg8">${PT.map((_,i)=>`<button type="button" data-pt="${i}" title="Pola ${i+1}"></button>`).join('')}</div><span class="nm2"></span><div class="mr">${inp('fg','Latar depan','color')}${inp('bg','Latar belakang','color')}</div></div>
<div data-pg="3"><div class="pic"></div><span class="nm2"></span><div class="mr"><button type="button" data-file="pic">Pilih Gambar…</button><label class="ck"><input type="checkbox" data-f="lock" checked>Kunci rasio aspek gambar</label></div></div>
<div class="mr"><label class="ck off"><input type="checkbox" disabled>Putar efek isian mengikuti bentuk</label><div class="smpw">Contoh:<div class="smpf"></div></div></div>`,()=>{const v=value();if(!v)return false;paper.style.background=v;paper.querySelector('.page').dispatchEvent(new Event('input',{bubbles:true}));},'OK');
    d.querySelector('.dg').classList.add('mst','fx','tetap');
    const q=a=>d.querySelector(a),all=a=>d.querySelectorAll(a);let custom='';
    const draw=()=>{all('[data-pg]').forEach(g=>g.hidden=+g.dataset.pg!==S.tab);all('[data-tb]').forEach(b=>b.classList.toggle('on',+b.dataset.tb===S.tab));
      const vis={c1:S.mode!=='pre',c2:S.mode==='two',dark:S.mode==='one',pre:S.mode==='pre'};for(const k in vis)q(`[data-w=${k}]`).style.display=vis[k]?'':'none';
      all('[data-va]').forEach(b=>{b.style.background=grad(+b.dataset.va);b.classList.toggle('on',+b.dataset.va===S.va);});
      all('[data-pt]').forEach(b=>{const i=+b.dataset.pt;b.style.backgroundImage=`url(${pat(i,S.fg,S.bg)})`;b.classList.toggle('on',i===S.pt);});
      all('[data-tx]').forEach(b=>b.classList.toggle('on',+b.dataset.tx===S.tx));
      q('[data-pg="1"] .nm2').textContent=S.tx>=0?TX[S.tx][0]:custom;q('[data-pg="2"] .nm2').textContent=S.pt>=0?'Pola '+(S.pt+1):'';q('[data-pg="3"] .nm2').textContent=S.pn;q('.pic').style.backgroundImage=S.pic?`url(${S.pic})`:'';
      const v=S.tab===1&&S.tx<0&&custom?`url(${S.cu})`:value();q('.smpf').style.cssText=v?`--pgT:80px;background:${v}`:'';q('.ok').disabled=!v;};
    d.addEventListener('click',ev=>{const t=ev.target.closest('[data-tb],[data-va],[data-tx],[data-pt],[data-file]');if(!t)return;const k=t.dataset;
      if(k.file){const n=document.createElement('input');n.type='file';n.accept='image/*';n.onchange=()=>{const file=n.files[0];if(!file)return;const r=new FileReader();r.onload=()=>{if(k.file==='pic'){S.pic=r.result;S.pn=file.name;}else{S.cu=r.result;custom=file.name;S.tx=-1;}draw();};r.readAsDataURL(file);};return n.click();}
      for(const[a,b]of[['tb','tab'],['va','va'],['tx','tx'],['pt','pt']])if(k[a]!==undefined)S[b]=+k[a];draw();});
    d.addEventListener('input',ev=>{const t=ev.target,k=t.dataset.f||t.name;if(!k)return;S[k]=t.type==='checkbox'?+t.checked:t.type==='range'?+t.value:t.value;draw();});
    /* tekstur dari berkas dipakai saat OK */
    q('.ok').addEventListener('click',()=>{if(S.tab===1&&S.tx<0&&S.cu){paper.style.background=`url(${S.cu})`;d.remove();}},true);
    draw();
  };
  /* ===== Watermark Tercetak (kustom) ===== */
  const wmDlg=sel=>{
    let old=null;try{old=JSON.parse(paper.dataset.wm||'null');}catch{}
    const S=old||{mode:paper.classList.contains('wm')?'text':'none',pic:'',scale:'auto',wash:1,lang:'id',text:'RAHASIA',font:'Calibri',size:'auto',color:'#c0c0c0',semi:1,diag:1};
    if(sel){S.mode='text';S.text=sel;}
    const TXT={id:['RAHASIA','JANGAN DISALIN','DRAF','CONTOH','SEGERA','PENTING','ASLI','PRIBADI'],en:['CONFIDENTIAL','DO NOT COPY','DRAFT','SAMPLE','ASAP','URGENT','ORIGINAL','PERSONAL']};
    const opt=(l,v)=>l.map(o=>{const[k,n]=Array.isArray(o)?o:[o,o];return `<option value="${e(k)}"${String(k)===String(v)?' selected':''}>${e(n)}</option>`;}).join('');
    const radio=(n,v,t)=>`<label class="ck"><input type="radio" name="${n}" value="${v}"${String(S[n])===String(v)?' checked':''}>${t}</label>`;
    const chk=(k,t)=>`<label class="ck"><input type="checkbox" data-f="${k}"${S[k]?' checked':''}>${t}</label>`;
    const row=(t,h)=>`<div class="wr"><span>${t}</span>${h}</div>`;
    const d=dlg('Watermark Tercetak',`${radio('mode','none','Tanpa watermark')}${radio('mode','pic','Watermark gambar')}
<div class="wg" data-g="pic">${row('',`<button type="button" class="sp2">Pilih Gambar…</button>`)}${row('Skala:',`<select data-f="scale">${opt([['auto','Otomatis'],[50,'50%'],[100,'100%'],[150,'150%'],[200,'200%'],[500,'500%']],S.scale)}</select>${chk('wash','Washout (pudarkan)')}`)}</div>
${radio('mode','text','Watermark teks')}
<div class="wg" data-g="text">${row('Bahasa:',`<select data-f="lang">${opt([['id','Indonesia'],['en','English (United States)']],S.lang)}</select>`)}${row('Teks:',`<input type="text" class="nm" data-f="text" list="wmlist" maxlength="40" value="${e(S.text)}"><datalist id="wmlist"></datalist>`)}${row('Font:',`<select data-f="font">${opt([...new Set(FNT.flatMap(f=>[f.h,f.b]))].sort(),S.font)}</select>`)}${row('Ukuran:',`<select data-f="size">${opt([['auto','Otomatis'],36,48,60,72,96,120,144],S.size)}</select>`)}${row('Warna:',`<input type="color" data-f="color" value="${S.color}">${chk('semi','Semitransparan')}`)}${row('Tata letak:',radio('diag',1,'Diagonal')+radio('diag',0,'Horizontal'))}</div>
<button type="button" class="ap">Terapkan</button>`,()=>put(),'OK');
    d.querySelector('.dg').classList.add('mst','wmd');
    const q=a=>d.querySelector(a),ready=()=>S.mode==='none'||(S.mode==='pic'?!!S.pic:!!S.text.trim());
    const draw=()=>{d.querySelectorAll('[data-g]').forEach(g=>g.querySelectorAll('input,select,button').forEach(x=>x.disabled=g.dataset.g!==S.mode));
      q('#wmlist').innerHTML=TXT[S.lang].map(t=>`<option value="${t}">`).join('');q('.ok').disabled=q('.ap').disabled=!ready();};
    const put=()=>{if(!ready())return false;
      if(S.mode==='none'){wmSet('');return;}
      const st=paper.style,v=(k,x)=>st.setProperty(k,x);
      wmSet(S.mode==='text'?S.text.trim():' ',+S.diag);
      if(S.mode==='text'){v('--wmf',`'${S.font}'`);v('--wmc',S.color);v('--wmo',S.semi?'.35':'1');if(S.size!=='auto')v('--wms',S.size*96/72+'px');}
      else{v('--wmi',`url(${S.pic})`);v('--wmk',S.scale==='auto'?'contain':(S.nw*S.scale/100)+'px');v('--wmfl',S.wash?'brightness(1.6) opacity(.3)':'none');paper.classList.add('wmpic');}
      paper.dataset.wm=JSON.stringify(S);
      /* gambar ulang lapisan watermark */
      paper.classList.toggle('wm-r');};
    q('.sp2').onclick=()=>{const n=document.createElement('input');n.type='file';n.accept='image/*';n.onchange=()=>{const f=n.files[0];if(!f)return;const r=new FileReader();r.onload=()=>{const im=new Image();im.onload=()=>{S.pic=r.result;S.nw=im.naturalWidth;q('.sp2').textContent=f.name;draw();};im.src=r.result;};r.readAsDataURL(f);};n.click();};
    q('.ap').onclick=put;
    d.addEventListener('input',ev=>{const t=ev.target,k=t.dataset.f||t.name;if(!k)return;S[k]=t.type==='checkbox'?+t.checked:t.value;draw();});
    draw();
  };
  const M={
    thm(a){const mine=store.get('dthm',[]);menu(a,head('Office')+grid(4,84,THM.map(thumb).join(''))+(mine.length?head('Kustom')+mine.map((m,i)=>item('m:'+i,e(m.n))).join(''):'')+'<hr>'+item('reset','Atur Ulang ke Tema dari Templat')+item('browse','Telusuri Tema…')+item('save','Simpan Tema Saat Ini…'),(k,i)=>{
      if(k==='t'){const t=THM[i];useTheme((COL[t[1]]||COL[0]).c,FNT[t[2]],{efx:0});}
      else if(k==='m')apply(mine[i].d);
      else if(k==='reset')useTheme(COL[0].c,FNT[0],{efx:0,ss:0,ps:8,lh:1.08});
      else if(k==='save')dlgTetap('Simpan Tema Saat Ini',`<label>Nama: <input type="text" class="nm" value="Tema Saya"></label>`,d=>{const n=d.querySelector('.nm').value.trim()||'Tema Saya',v={...D};store.set('dthm',[...mine.filter(m=>m.n!==n),{n,d:v}]);const u=document.createElement('a');u.href=URL.createObjectURL(new Blob([JSON.stringify(v)],{type:'application/json'}));u.download=n+'.json';u.click();},'Simpan');
      else{const f=document.createElement('input');f.type='file';f.accept='.json';f.onchange=()=>f.files[0].text().then(t=>{const v=JSON.parse(t);if(!v.h||!v.hc)throw 0;apply(v);}).catch(()=>toast('Berkas tema tidak valid'));f.click();}});},
    style(a){const mine=store.get('dss',[]),cur=+D.ss||0;menu(a,head('Dokumen Ini')+grid(1,78,card(sets[cur],cur))+head('Bawaan')+grid(Math.max(3,Math.min(8,Math.floor(root.clientWidth/90))),78,sets.map((x,i)=>i?card(x,i):'').join(''))+(mine.length?head('Kustom')+mine.map((m,i)=>item('m:'+i,e(m.n))).join(''):'')+'<hr>'+item('reset','Atur Ulang ke Kumpulan Gaya Default')+item('save','Simpan sebagai Kumpulan Gaya Baru…'),(k,i)=>{
      if(k==='ss')apply({ss:+i});else if(k==='m')apply(mine[i].d);else if(k==='reset')apply({ss:0,ps:8,lh:1.08});
      else dlgTetap('Simpan Kumpulan Gaya',`<label>Nama: <input type="text" class="nm" value="Gaya Saya"></label>`,d=>{const n=d.querySelector('.nm').value.trim()||'Gaya Saya',{ss,ps,lh}=D;store.set('dss',[...mine.filter(m=>m.n!==n),{n,d:{ss,ps,lh}}]);},'Simpan');});},
    col(a){const l=colors();menu(a,head('Office')+l.map((s,i)=>item('c:'+i,e(s.n),`<span class="sw8">${s.c.slice(2,10).map(v=>`<i style="background:${v}"></i>`).join('')}</span>`)).join('')+'<hr>'+item('cus','Sesuaikan Warna…'),(k,i)=>k==='c'?setColor(l[i].c):colorDlg());},
    font(a){const l=fonts();menu(a,head('Office')+l.map((f,i)=>`<div class="mi df" data-k="f:${i}"><i style="font-family:'${f.b}',sans-serif"><b style="font-family:'${f.h}',sans-serif;font-weight:400">A</b>a</i><span><strong>${e(f.n)}</strong><br><big style="font-family:'${f.h}',sans-serif">${f.h}</big><br><small style="font-family:'${f.b}',sans-serif">${f.b}</small></span></div>`).join('')+'<hr>'+item('cus','Sesuaikan Font…'),(k,i)=>k==='f'?setFont(l[i]):fontDlg());},
    ps(a){const ic=(g,arrow)=>`<svg viewBox="0 0 24 24" width="30" height="30" fill="none"><rect x="1" y="1" width="22" height="22" stroke="#666"/><path d="${Array.from({length:Math.floor(16/g)+1},(_,i)=>`M4 ${4+i*g}h16`).join('')}" stroke="#777"/>${arrow?'<path d="M10 7h4v7h3l-5 6-5-6h3z" fill="#2b79c2"/>':''}</svg>`;
      menu(a,head('Kumpulan Gaya')+item('def',sets[+D.ss||0].n,ic(4))+head('Bawaan')+PS.map((p,i)=>item('p:'+i,p[1],ic([2,2.5,3,4,5,8][i],i))).join('')+'<hr>'+item('cus','Spasi Paragraf Kustom…'),(k,i)=>{
        if(k==='def')apply({ps:8,lh:1.08});else if(k==='p')apply({ps:PS[i][2],lh:PS[i][3]});
        else manage();});},
    fx(a){const pv=i=>`<svg viewBox="0 0 48 40" width="52" height="43" style="filter:${FXF[i]||'none'}"><circle cx="18" cy="20" r="15" fill="#fff" stroke="#5b9bd5"/><path d="M14 14h18V8l13 12-13 12v-6H14z" fill="#5b9bd5" stroke="#41719c"/></svg>`;
      menu(a,head('Office')+grid(4,70,FX.map((n,i)=>`<button class="dmt${i===(+D.efx||0)?' on':''}" data-k="x:${i}" title="${n}">${pv(i)}<small>${n}</small></button>`).join('')),(k,i)=>fx(+i));},
    wm(a){const g=(t,ws)=>head(t)+grid(3,100,ws.flatMap(w=>[1,0].map((d,j)=>`<button class="dmt" data-k="w:${w}:${d}"><span class="wp"><b class="${d?'dg45':''}">${w}</b></span><small>${w} ${j+1}</small></button>`)).join(''));
      menu(a,g('Rahasia',['CONFIDENTIAL','DO NOT COPY'])+g('Penting',['ASAP','URGENT'])+'<hr><div class="mi off"><span>Watermark Lain dari Office.com (perlu internet)</span></div>'+item('cus','Watermark Kustom…')+item('rm','Hapus Watermark')+item('save','Simpan Pilihan ke Galeri Watermark…'),(k,w,d)=>{
        if(k==='w')return wmSet(w,+d);if(k==='rm')return wmSet('');
        const sel=String(getSelection()).trim().slice(0,30);if(k==='save'&&!sel)return toast('Pilih teks terlebih dahulu');wmDlg(sel);});},
    pc(a){const c=D.clr||COL[0].c,base=[c[1],c[0],c[3],c[2],...c.slice(4,10)],tint=(h,t)=>t<0?dark(h,1+t):'#'+[1,3,5].map(i=>{const v=parseInt(h.substr(i,2),16);return Math.round(v+(255-v)*t).toString(16).padStart(2,'0');}).join('');
      const set=v=>paper.style.background=v;
      /* gradasi per kolom seperti Word: putih menggelap, hitam memudar */
      const step=[[-.05,-.15,-.25,-.35,-.5],[.5,.35,.25,.15,.05],[-.1,-.25,-.5,-.75,-.9]],ACC=[.8,.6,.4,-.25,-.5];
      const opt=(k,t,box,ic)=>`<div class="mi" data-k="${k}"><i class="bx${box||''}">${ic||''}</i><span>${t}</span></div>`;
      const bg=paper.style.background;
      menu(a,'<div class="pgc">'+window.WordPal({theme:base,attr:v=>`data-k="c:${v}"`,none:{attr:'data-k="no"',on:!bg}})+'<hr>'+window.WordPalMore('data-k="more"')+opt('fill','Efek Isian…')+'</div>',(k,v)=>{
        if(k==='c')set(v);else if(k==='no')set('');
        else if(k==='more'){const i=document.createElement('input');i.type='color';i.value='#'+(getComputedStyle(document.querySelector('.wd .paper')).backgroundColor.match(/\d+/g)||[255,255,255]).slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join('');i.oninput=()=>set(i.value);window.WordColorDlg(i);}
        else fillDlg();});}
  };
  return{show:(k,a)=>M[k](a),filter:i=>FXF[i]||''};
};
})();
