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
const FNT=[F('Office','Calibri Light','Calibri'),F('Office 2007 - 2010','Cambria','Calibri'),F('Calibri','Calibri'),F('Arial','Arial'),F('Corbel','Corbel'),F('Candara','Candara'),F('Franklin Gothic','Franklin Gothic Medium','Franklin Gothic Book'),F('Century Gothic','Century Gothic'),F('Palatino Linotype','Palatino Linotype'),F('Tw Cen MT-Rockwell','Tw Cen MT','Rockwell'),F('Times New Roman-Arial','Times New Roman','Arial'),F('Constantia-Franklin Gothic','Constantia','Franklin Gothic Book'),F('Consolas-Verdana','Consolas','Verdana'),F('Arial Black-Arial','Arial Black','Arial'),F('Garamond-TrebuchetMS','Garamond','Trebuchet MS'),F('Gill Sans MT','Gill Sans MT'),F('TrebuchetMS','Trebuchet MS')];
/* [nama, indeks warna, indeks font] */
const THM=[['Office',0,0],['Facet',7,16],['Integral',5,9],['Ion',6,7],['Ion Boardroom',15,7],['Organic',11,14],['Retrospect',11,2],['Slice',4,7],['Wisp',12,7],['Banded',5,4],['Basis',8,4],['Berlin',13,16],['Circuit',3,9],['Dividend',15,15],['Frame',20,4],['Mesh',22,7],['Metropolitan',5,0],['Parallax',6,4],['Vapor Trail',21,7],['View',19,7]];
const PS=[['none','Tanpa Spasi Paragraf',0,1],['compact','Kompak',4,1],['tight','Rapat',6,1.15],['open','Terbuka',10,1.15],['relaxed','Longgar',6,1.5],['double','Ganda',8,2]];
const FX=['Office','Office 2007 - 2010','Subtle Solids','Banded Edge','Smokey Glass','Glow Edge','Grunge Texture','Frosted Glass','Top Shadow','Inset','Milk Glass','Riblet','Reflection','Extreme Shadow','Glossy'];
const FXF=['','drop-shadow(1px 1px 1px #0006)','saturate(.9)','contrast(1.2) drop-shadow(0 0 1px #000a)','opacity(.85) drop-shadow(0 2px 3px #0005)','drop-shadow(0 0 5px #5b9bd5)','contrast(1.35) saturate(.75)','brightness(1.1) opacity(.85)','drop-shadow(0 -3px 4px #0008)','brightness(.9) contrast(1.15)','brightness(1.25) opacity(.8)','drop-shadow(2px 2px 0 #0005)','drop-shadow(0 6px 2px #0003)','drop-shadow(6px 6px 6px #000a)','brightness(1.12) saturate(1.3)'];
const dark=(h,k)=>'#'+[1,3,5].map(i=>Math.round(parseInt(h.substr(i,2),16)*k).toString(16).padStart(2,'0')).join('');
const e=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');

window.WordDesignMenu=function(x){
  const{D,apply,open,close,dlg,store,paper,root,toast,sets,card,border}=x;
  const colors=()=>[...COL,...store.get('dcol',[])],fonts=()=>[...FNT,...store.get('dfont',[])];
  const item=(k,t,ic)=>`<div class="mi" data-k="${k}">${ic?`<i class="dmi">${ic}</i>`:''}<span>${t}</span></div>`;
  const head=t=>`<div class="dmh">${t}</div>`,grid=(n,w,h)=>`<div class="dmg" style="grid-template-columns:repeat(${n},minmax(0,${w}px))">${h}</div>`;
  const menu=(a,html,fn)=>open(a,`<div class="dm">${html}</div>`,ev=>{const t=ev.target.closest('[data-k]');if(!t)return;close();fn(...t.dataset.k.split(':'));});
  const setColor=c=>apply({clr:c,hc:dark(c[4],.8)}),setFont=f=>apply({h:f.h,b:f.b});
  const fx=i=>{apply({efx:i});};
  const thumb=(t,i)=>{const c=COL[t[1]]||COL[0],f=FNT[t[2]];return `<button class="dmt" data-k="t:${i}"><span class="tp"><b style="font-family:'${f.h}',sans-serif;color:${c.c[2]}">Aa</b><span class="sw8">${c.c.slice(4,10).map(v=>`<i style="background:${v}"></i>`).join('')}</span><em style="background:${c.c[i%4+2]}"></em></span><small>${t[0]}</small></button>`;};
  const useTheme=(c,f,ex)=>apply({clr:c,hc:dark(c[4],.8),h:f.h,b:f.b,...ex});
  const wmSet=(t,diag)=>{paper.classList.toggle('wm',!!t);if(!t)return;const s=paper.style;s.setProperty('--wmt',JSON.stringify(t));s.setProperty('--wmr',diag?'-45deg':'0deg');s.setProperty('--wms',Math.round(Math.min(140,760/(t.length*.6)))+'px');};
  const colorDlg=()=>{const cur=D.clr||COL[0].c,L=['Teks/Latar - Gelap 1','Teks/Latar - Terang 1','Teks/Latar - Gelap 2','Teks/Latar - Terang 2','Aksen 1','Aksen 2','Aksen 3','Aksen 4','Aksen 5','Aksen 6','Hyperlink','Hyperlink yang Diikuti'];
    const d=dlg('Buat Warna Tema Baru',`<div class="dmd"><fieldset><legend>Warna tema</legend>${L.map((l,i)=>`<label class="cr">${l}<input type="color" data-i="${i}" value="${cur[i]}"></label>`).join('')}</fieldset><fieldset><legend>Contoh</legend><div class="smp"></div></fieldset></div><label>Nama: <input type="text" class="nm" value="Kustom ${store.get('dcol',[]).length+1}"></label><button type="button" class="rs">Atur Ulang</button>`,
      d=>{const n=d.querySelector('.nm').value.trim()||'Kustom',c=get();store.set('dcol',[...store.get('dcol',[]).filter(v=>v.n!==n),{n,c}]);setColor(c);},'Simpan');
    const inp=[...d.querySelectorAll('[data-i]')],get=()=>inp.map(i=>i.value);
    const draw=()=>{const c=get(),side=(bg,fg)=>`<div style="background:${bg};color:${fg}"><b>Teks</b><span class="sh" style="background:${c[4]}"></span><span class="br">${c.slice(4,10).map((v,i)=>`<i style="background:${v};height:${[14,28,40,32,24,12][i]}px"></i>`).join('')}</span><u style="color:${c[10]}">Hyperlink</u><u style="color:${c[11]}">Hyperlink</u></div>`;
      d.querySelector('.smp').innerHTML=side(c[2],c[1])+side(c[3],c[0]);};
    inp.forEach(i=>i.oninput=draw);d.querySelector('.rs').onclick=()=>{inp.forEach((i,k)=>i.value=cur[k]);draw();};draw();};
  const fontDlg=()=>{const list=[...new Set(FNT.flatMap(f=>[f.h,f.b]))].sort(),asian=['','SimSun','Microsoft YaHei','MS Mincho','Malgun Gothic'];
    const sel=(c,l,v)=>`<select class="${c}">${l.map(o=>`<option${o===v?' selected':''}>${o}</option>`).join('')}</select>`;
    const d=dlg('Buat Font Tema Baru',`<fieldset><legend>Teks Latin</legend><div class="dmd"><div><label>Font judul (Latin): ${sel('fh',list,D.h)}</label><label>Font isi (Latin): ${sel('fb',list,D.b)}</label></div><div class="smf l"><h4>Judul</h4><p>Teks isi teks isi teks isi. Teks isi teks isi.</p></div></div></fieldset><fieldset><legend>Teks Asia Timur</legend><div class="dmd"><div><label>Font judul (Asia): ${sel('ah',asian,D.ah)}</label><label>Font isi (Asia): ${sel('ab',asian,D.ab)}</label></div><div class="smf a"><h4>标题</h4><p>正文文本正文文本。正文文本正文文本。</p></div></div></fieldset><label>Nama: <input type="text" class="nm" value="Kustom ${store.get('dfont',[]).length+1}"></label>`,
      d=>{const v=c=>d.querySelector('.'+c).value,n=v('nm').trim()||'Kustom',f={n,h:v('fh'),b:v('fb')};store.set('dfont',[...store.get('dfont',[]).filter(o=>o.n!==n),f]);apply({h:f.h,b:f.b,ah:v('ah'),ab:v('ab')});},'Simpan');
    const draw=()=>{const v=c=>d.querySelector('.'+c).value;[['.l','fh','fb'],['.a','ah','ab']].forEach(([s,h,b])=>{d.querySelector(s+' h4').style.fontFamily=v(h);d.querySelector(s+' p').style.fontFamily=v(b);});};
    d.querySelectorAll('select').forEach(s=>s.onchange=draw);draw();};
  const M={
    thm(a){const mine=store.get('dthm',[]);menu(a,head('Office')+grid(4,84,THM.map(thumb).join(''))+(mine.length?head('Kustom')+mine.map((m,i)=>item('m:'+i,e(m.n))).join(''):'')+'<hr>'+item('reset','Atur Ulang ke Tema dari Templat')+item('browse','Telusuri Tema…')+item('save','Simpan Tema Saat Ini…'),(k,i)=>{
      if(k==='t'){const t=THM[i];useTheme((COL[t[1]]||COL[0]).c,FNT[t[2]],{efx:0});}
      else if(k==='m')apply(mine[i].d);
      else if(k==='reset')useTheme(COL[0].c,FNT[0],{efx:0,ss:0,ps:8,lh:1.08});
      else if(k==='save')dlg('Simpan Tema Saat Ini',`<label>Nama: <input type="text" class="nm" value="Tema Saya"></label>`,d=>{const n=d.querySelector('.nm').value.trim()||'Tema Saya',v={...D};store.set('dthm',[...mine.filter(m=>m.n!==n),{n,d:v}]);const u=document.createElement('a');u.href=URL.createObjectURL(new Blob([JSON.stringify(v)],{type:'application/json'}));u.download=n+'.json';u.click();},'Simpan');
      else{const f=document.createElement('input');f.type='file';f.accept='.json';f.onchange=()=>f.files[0].text().then(t=>{const v=JSON.parse(t);if(!v.h||!v.hc)throw 0;apply(v);}).catch(()=>toast('Berkas tema tidak valid'));f.click();}});},
    style(a){const mine=store.get('dss',[]),cur=+D.ss||0;menu(a,head('Dokumen Ini')+grid(1,78,card(sets[cur],cur))+head('Bawaan')+grid(Math.max(3,Math.min(8,Math.floor(root.clientWidth/90))),78,sets.map(card).join(''))+(mine.length?head('Kustom')+mine.map((m,i)=>item('m:'+i,e(m.n))).join(''):'')+'<hr>'+item('reset','Atur Ulang ke Kumpulan Gaya Default')+item('save','Simpan sebagai Kumpulan Gaya Baru…'),(k,i)=>{
      if(k==='ss')apply({ss:+i});else if(k==='m')apply(mine[i].d);else if(k==='reset')apply({ss:0,ps:8,lh:1.08});
      else dlg('Simpan Kumpulan Gaya',`<label>Nama: <input type="text" class="nm" value="Gaya Saya"></label>`,d=>{const n=d.querySelector('.nm').value.trim()||'Gaya Saya',{ss,ps,lh}=D;store.set('dss',[...mine.filter(m=>m.n!==n),{n,d:{ss,ps,lh}}]);},'Simpan');});},
    col(a){const l=colors();menu(a,head('Office')+l.map((s,i)=>item('c:'+i,e(s.n),`<span class="sw8">${s.c.slice(2,10).map(v=>`<i style="background:${v}"></i>`).join('')}</span>`)).join('')+'<hr>'+item('cus','Sesuaikan Warna…'),(k,i)=>k==='c'?setColor(l[i].c):colorDlg());},
    font(a){const l=fonts();menu(a,head('Office')+l.map((f,i)=>`<div class="mi df" data-k="f:${i}"><i style="font-family:'${f.b}',sans-serif"><b style="font-family:'${f.h}',sans-serif;font-weight:400">A</b>a</i><span><strong>${e(f.n)}</strong><br><big style="font-family:'${f.h}',sans-serif">${f.h}</big><br><small style="font-family:'${f.b}',sans-serif">${f.b}</small></span></div>`).join('')+'<hr>'+item('cus','Sesuaikan Font…'),(k,i)=>k==='f'?setFont(l[i]):fontDlg());},
    ps(a){const ic=(g,arrow)=>`<svg viewBox="0 0 24 24" width="30" height="30" fill="none"><rect x="1" y="1" width="22" height="22" stroke="#666"/><path d="${Array.from({length:Math.floor(16/g)+1},(_,i)=>`M4 ${4+i*g}h16`).join('')}" stroke="#777"/>${arrow?'<path d="M10 7h4v7h3l-5 6-5-6h3z" fill="#2b79c2"/>':''}</svg>`;
      menu(a,head('Kumpulan Gaya')+item('def',sets[+D.ss||0].n,ic(4))+head('Bawaan')+PS.map((p,i)=>item('p:'+i,p[1],ic([2,2.5,3,4,5,8][i],i))).join('')+'<hr>'+item('cus','Spasi Paragraf Kustom…'),(k,i)=>{
        if(k==='def')apply({ps:8,lh:1.08});else if(k==='p')apply({ps:PS[i][2],lh:PS[i][3]});
        else dlg('Spasi Paragraf Kustom',`<label>Sesudah paragraf (pt): <input type="number" class="a" min="0" max="100" value="${D.ps}"></label><label>Spasi baris: <input type="number" class="l" min="0.8" max="4" step="0.05" value="${D.lh}"></label>`,d=>apply({ps:Math.max(0,+d.querySelector('.a').value||0),lh:+d.querySelector('.l').value||1}));});},
    fx(a){const pv=i=>`<svg viewBox="0 0 48 40" width="52" height="43" style="filter:${FXF[i]||'none'}"><circle cx="18" cy="20" r="15" fill="#fff" stroke="#5b9bd5"/><path d="M14 14h18V8l13 12-13 12v-6H14z" fill="#5b9bd5" stroke="#41719c"/></svg>`;
      menu(a,head('Office')+grid(4,70,FX.map((n,i)=>`<button class="dmt${i===(+D.efx||0)?' on':''}" data-k="x:${i}" title="${n}">${pv(i)}<small>${n}</small></button>`).join('')),(k,i)=>fx(+i));},
    wm(a){const g=(t,ws)=>head(t)+grid(3,100,ws.flatMap(w=>[1,0].map((d,j)=>`<button class="dmt" data-k="w:${w}:${d}"><span class="wp"><b class="${d?'dg45':''}">${w}</b></span><small>${w} ${j+1}</small></button>`)).join(''));
      menu(a,g('Rahasia',['CONFIDENTIAL','DO NOT COPY'])+g('Penting',['ASAP','URGENT'])+'<hr><div class="mi off"><span>Watermark Lain dari Office.com (perlu internet)</span></div>'+item('cus','Watermark Kustom…')+item('rm','Hapus Watermark')+item('save','Simpan Pilihan ke Galeri Watermark…'),(k,w,d)=>{
        if(k==='w')return wmSet(w,+d);if(k==='rm')return wmSet('');
        const sel=String(getSelection()).trim().slice(0,30);if(k==='save'&&!sel)return toast('Pilih teks terlebih dahulu');
        dlg('Watermark Kustom',`<label>Teks: <input type="text" class="t" maxlength="30" value="${e(sel||'RAHASIA')}"></label><label>Tata letak: <select class="d"><option value="1">Diagonal</option><option value="0">Horizontal</option></select></label>`,v=>wmSet(v.querySelector('.t').value.trim(),+v.querySelector('.d').value));});},
    pc(a){const c=D.clr||COL[0].c,base=[c[1],c[0],c[3],c[2],...c.slice(4,10)],tint=(h,t)=>t<0?dark(h,1+t):'#'+[1,3,5].map(i=>{const v=parseInt(h.substr(i,2),16);return Math.round(v+(255-v)*t).toString(16).padStart(2,'0');}).join('');
      const row=l=>`<div class="pr">${l.map(v=>`<button class="sw" data-k="c:${v}" style="background:${v}" title="${v}"></button>`).join('')}</div>`,set=v=>paper.style.background=v;
      menu(a,head('Warna Tema')+[0,.8,.6,.4,-.25,-.5].map(t=>row(base.map(v=>tint(v,t)))).join('')+head('Warna Standar')+row(C8('c00000 ff0000 ffc000 ffff00 92d050 00b050 00b0f0 0070c0 002060 7030a0'))+item('no','Tanpa Warna')+item('more','Warna Lainnya…')+item('fill','Efek Isian…'),(k,v)=>{
        if(k==='c')set(v);else if(k==='no')set('');
        else if(k==='more'){const i=document.createElement('input');i.type='color';i.oninput=()=>set(i.value);i.click();}
        else dlg('Efek Isian',`<label>Warna 1: <input type="color" class="a" value="#ffffff"></label><label>Warna 2: <input type="color" class="b" value="${c[4]}"></label><label>Arah: <select class="g"><option value="180deg">Horizontal</option><option value="90deg">Vertikal</option><option value="135deg">Diagonal</option></select></label>`,d=>{const q=s=>d.querySelector(s).value;set(`linear-gradient(${q('.g')},${q('.a')},${q('.b')})`);});});}
  };
  return{show:(k,a)=>M[k](a),filter:i=>FXF[i]||''};
};
})();
