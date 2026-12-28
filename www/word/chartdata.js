/* Data bagan: jendela lembar melayang (Edit Data) dan dialog Pilih Sumber Data */
(function(root){
/* ikon kecil bergaya Word untuk jendela data bagan */
const cdi=(d,c,sz)=>`<svg viewBox="0 0 24 24" width="${sz||16}" height="${sz||16}" fill="none" stroke="${c||'#2b579a'}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" style="vertical-align:-3px"><path d="${d}"/></svg>`;
const CDI={undo:cdi('M9 5 4 10l5 5M4 10h9q7 0 7 8','',20),redo:cdi('M15 5l5 5-5 5M20 10h-9q-7 0-7 8','',20),swap:cdi('M4 8h15m-4-4 4 4-4 4M20 16H5m4-4-4 4 4 4'),add:cdi('M12 5v14M5 12h14','#217346'),edit:cdi('M4 20l1-4L16 5l3 3L8 19z'),del:cdi('M6 6l12 12M18 6 6 18','#c0392b'),up:cdi('M6 15l6-6 6 6'),down:cdi('M6 9l6 6 6-6')};
const MS=6,MC=12,L='ABCDEFG';
const q=(e,s)=>e.querySelector(s),$$=(e,s)=>[...e.querySelectorAll(s)];
const escH=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/"/g,'&quot;');
const parse=d=>d.split('\n').filter(l=>l.trim()).map(l=>l.split(/[;,\t]/).map(x=>x.trim()));
const clean=s=>String(s==null?'':s).replace(/[;,\t\n]/g,' ').trim();
const num=s=>String(s).trim().replace(',','.').replace(/[;,\t\n]/g,'');
const show=(v,r,c)=>r&&c?String(v).replace('.',','):v;
/* matriks -> teks, baris dan kolom kosong di ujung dibuang */
function text(M){
  let h=1,w=2;M.forEach((r,i)=>r.forEach((v,j)=>{if(String(v||'').trim()){h=Math.max(h,i+1);w=Math.max(w,j+1);}}));
  return Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>i&&j?num((M[i]||[])[j]||''):clean((M[i]||[])[j])).join(', ')).join('\n');
}
const transpose=M=>Array.from({length:Math.max(...M.map(r=>r.length))},(_,j)=>M.map(r=>r[j]||''));
function swapped(c){
  const M=parse(c.d);
  if(M.length-1>MS||Math.max(...M.map(r=>r.length))-1>MC)return null;
  const n={...c,d:text(transpose(M)),hs:c.hc,hc:c.hs};delete n.sc;delete n.ser;return n;
}

let win=null,last=null; /* ukuran dan posisi terakhir */
const close=()=>{if(win){win.flush();win.el.remove();win=null;}};

/* host: elemen .wd, img: bagan, apply(img,c): gambar ulang, ok(c): data bisa digambar */
/* buka data di editor Excel aplikasi, lalu gambar ulang bagan dari hasilnya */
function excel(img,apply,ok,toast){
  close();
  if(!root.editInExcel)return toast('Editor Excel tidak tersedia');
  const M=parse(JSON.parse(img.dataset.chart).d);
  root.editInExcel(M.map(r=>r.map(clean).join(',')).join('\n'),rows=>{
    if(!img.isConnected)return;
    const c=JSON.parse(img.dataset.chart),d=text(rows);if(d===c.d)return;c.d=d;
    if(!ok(c))return toast('Bagan tidak diubah: isi minimal satu angka lebih dari 0');
    apply(img,c);});
}

function open(host,img,apply,ok,toExcel){
  close();
  const M=Array.from({length:MC+1},()=>Array(MS+1).fill(''));
  const load=d=>{const R=parse(d);M.forEach((r,i)=>r.forEach((_,j)=>r[j]=(R[i]||[])[j]||''));};
  load(JSON.parse(img.dataset.chart).d);
  const el=document.createElement('div');el.className='cdw';el.setAttribute('role','dialog');el.setAttribute('aria-label','Data bagan');
  if(!document.getElementById('cd-hist-css')){const st=document.createElement('style');st.id='cd-hist-css';st.textContent='.cdw [data-w]:disabled{opacity:.35;filter:grayscale(1);cursor:default}';document.head.appendChild(st);}
  el.innerHTML=`<div class="cdh"><span class="cdi"><svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M3 4h5v17H3z" fill="#41719c"/><path d="M9.5 8h5v13h-5z" fill="#e8b04a"/><path d="M16 11h5v10h-5z" fill="#8d8d8d"/></svg></span><button data-w="save" title="Simpan" aria-label="Simpan"><svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M4 4h13l3 3v13H4z M8 4v5h8V4 M7 20v-7h10v7" fill="none" stroke="currentColor" stroke-width="1.6"/></svg></button><button data-w="undo" title="Urungkan">${CDI.undo}</button><button data-w="redo" title="Ulangi">${CDI.redo}</button><button data-w="excel" title="Edit data di Excel" aria-label="Edit data di Excel"><svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M7 3h15v16H7z M7 8h15 M7 13h15 M12 3v16 M17 3v16" fill="#fff" stroke="#666"/><rect x="2" y="10" width="12" height="12" fill="#217346"/><path d="M5 13l6 6M11 13l-6 6" stroke="#fff" stroke-width="2"/></svg></button><span class="cdt">Bagan di Word</span><button data-w="x" title="Tutup">✕</button></div>
  <div class="cds"><table><tr><th></th>${[...L].map(l=>`<th>${l}</th>`).join('')}</tr>${M.map((r,i)=>`<tr><th>${i+1}</th>${r.map((_,j)=>`<td><input data-r="${i}" data-c="${j}" aria-label="${L[j]}${i+1}" autocomplete="off"${i&&j?' inputmode="decimal"':''}></td>`).join('')}</tr>`).join('')}</table></div><div class="cdm" hidden>Isi minimal satu angka lebih dari 0 agar bagan diperbarui.</div>`;
  host.appendChild(el);
  const inp=(i,j)=>q(el,`input[data-r="${i}"][data-c="${j}"]`);
  const paint=()=>{const R=text(M).split('\n'),h=R.length,w=R[0].split(',').length;
    $$(el,'input').forEach(x=>{const i=+x.dataset.r,j=+x.dataset.c;if(x!==document.activeElement)x.value=show(M[i][j],i,j);
      x.parentNode.className=i<h&&j<w?(!i&&j?'cs':i&&!j?'cc':i&&j?'cv':''):'';});};
  let timer=0;const hist=[text(M)];let at=0;
  const marks=()=>{q(el,'[data-w=undo]').disabled=!timer&&at===0;q(el,'[data-w=redo]').disabled=!!timer||at>=hist.length-1;};
  const push=()=>{if(!timer)return;clearTimeout(timer);timer=0;
    if(!img.isConnected)return;
    const c=JSON.parse(img.dataset.chart),d=text(M);if(d===c.d)return;c.d=d;
    const good=ok(c);q(el,'.cdm').hidden=good;if(!good)return;
    hist.splice(++at,hist.length,d);apply(img,c);marks();};
  const later=()=>{clearTimeout(timer);timer=setTimeout(()=>{if(!img.isConnected)return close();push();marks();},350);paint();marks();};
  const step=n=>{push();if(!hist[at+n]||!img.isConnected)return;at+=n;load(hist[at]);const c=JSON.parse(img.dataset.chart);c.d=hist[at];apply(img,c);document.activeElement.blur();paint();marks();};
  el.addEventListener('input',e=>{const x=e.target;M[+x.dataset.r][+x.dataset.c]=x.value;later();});
  el.addEventListener('focusin',e=>{if(e.target.tagName==='INPUT')e.target.select();});
  el.addEventListener('focusout',()=>setTimeout(paint,0));
  el.addEventListener('keydown',e=>{e.stopPropagation();const x=e.target;if(x.tagName!=='INPUT')return;
    const d={Enter:[1,0],ArrowDown:[1,0],ArrowUp:[-1,0]}[e.key];if(!d)return;e.preventDefault();const n=inp(+x.dataset.r+d[0],+x.dataset.c+d[1]);if(n)n.focus();});
  /* tempel blok sel dari Excel */
  el.addEventListener('paste',e=>{e.stopPropagation();const x=e.target,t=(e.clipboardData||{getData:()=>''}).getData('text');if(x.tagName!=='INPUT'||!/[\t\n]/.test(t))return;e.preventDefault();
    t.replace(/\r/g,'').replace(/\n$/,'').split('\n').forEach((line,i)=>line.split('\t').forEach((v,j)=>{const r=+x.dataset.r+i,c=+x.dataset.c+j;if(M[r]&&c<=MS){M[r][c]=v;inp(r,c).value=v;}}));later();});
  el.addEventListener('click',e=>{e.stopPropagation();const b=e.target.closest('[data-w]');if(!b)return;const w=b.dataset.w;if(w==='x')close();else if(w==='excel'){push();toExcel();}else if(w==='save'){push();setTimeout(()=>{const s=host.querySelector('[data-a=save]');if(s)s.click();},400);}else step(w==='undo'?-1:1);});
  /* geser jendela lewat judulnya */
  const head=q(el,'.cdh');
  head.addEventListener('pointerdown',e=>{if(e.target.closest('button'))return;e.preventDefault();head.setPointerCapture(e.pointerId);
    const dx=e.clientX-el.offsetLeft,dy=e.clientY-el.offsetTop,W=host.clientWidth,H=host.clientHeight;
    const move=m=>{el.style.left=Math.max(60-el.offsetWidth,Math.min(W-60,m.clientX-dx))+'px';el.style.top=Math.max(0,Math.min(H-36,m.clientY-dy))+'px';};
    const up=()=>{head.removeEventListener('pointermove',move);head.removeEventListener('pointerup',up);head.removeEventListener('pointercancel',up);};
    head.addEventListener('pointermove',move);head.addEventListener('pointerup',up);head.addEventListener('pointercancel',up);});
  /* ubah ukuran dari semua sisi dan sudut */
  const box=(x,y,w,h)=>{Object.assign(el.style,{left:x+'px',top:y+'px'});if(w){el.style.width=w+'px';el.style.height=h+'px';el.classList.add('sized');}};
  const keep=()=>{last={x:el.offsetLeft,y:el.offsetTop,w:el.classList.contains('sized')?el.offsetWidth:0,h:el.offsetHeight};};
  ['n','s','e','w','ne','nw','se','sw'].forEach(dir=>{const z=document.createElement('i');z.className='cdz '+dir;el.appendChild(z);
    z.addEventListener('pointerdown',e=>{e.preventDefault();e.stopPropagation();z.setPointerCapture(e.pointerId);
      const x0=e.clientX,y0=e.clientY,L=el.offsetLeft,T=el.offsetTop,R=L+el.offsetWidth,B=T+el.offsetHeight,W=host.clientWidth,H=host.clientHeight;
      const lim=(v,a,b)=>Math.max(a,Math.min(b,v)),mw=Math.min(240,W),mh=Math.min(130,H);
      const move=m=>{const dx=m.clientX-x0,dy=m.clientY-y0;let l=L,t=T,r=R,b=B;
        if(dir.includes('w'))l=lim(L+dx,Math.min(0,L),R-mw);if(dir.includes('e'))r=lim(R+dx,L+mw,Math.max(W,R));
        if(dir.includes('n'))t=lim(T+dy,0,B-mh);if(dir.includes('s'))b=lim(B+dy,T+mh,Math.max(H,B));
        box(l,t,r-l,b-t);};
      const up=()=>{z.removeEventListener('pointermove',move);z.removeEventListener('pointerup',up);z.removeEventListener('pointercancel',up);keep();};
      z.addEventListener('pointermove',move);z.addEventListener('pointerup',up);z.addEventListener('pointercancel',up);});});
  head.addEventListener('pointerup',keep);
  paint();marks();
  if(last&&last.w)box(0,0,Math.min(last.w,host.clientWidth),Math.min(last.h,host.clientHeight));
  const at0=last?[Math.min(last.x,host.clientWidth-60),Math.min(last.y,host.clientHeight-36)]:[Math.max(4,(host.clientWidth-el.offsetWidth)/2),Math.max(4,host.clientHeight-el.offsetHeight-28)];
  box(at0[0],at0[1]);
  win={el,flush:push};
}

/* dialog Pilih Sumber Data, seperti Word */
function select(img,apply,ok,dlg,toast){
  close();
  const c=JSON.parse(img.dataset.chart);let M=parse(c.d),hs=new Set(c.hs),hc=new Set(c.hc),si=0,shape=false;
  const fit=()=>{const w=Math.max(2,...M.map(r=>r.length));M.forEach(r=>{while(r.length<w)r.push('');});};fit();
  const ns=()=>M[0].length-1,nc=()=>M.length-1;
  const d=dlg('Pilih Sumber Data',`<div class="sds"><label class="sdr">Rentang data bagan: <input readonly></label>
   <button data-s="swap" class="sdw">${CDI.swap} Tukar Baris/Kolom</button>
   <div class="sdc"><div><p>Entri Legenda (Seri)</p><div class="sdb"><button data-s="add">${CDI.add} Tambah</button><button data-s="edit">${CDI.edit} Edit</button><button data-s="del">${CDI.del} Hapus</button><button data-s="up" title="Naikkan">${CDI.up}</button><button data-s="down" title="Turunkan">${CDI.down}</button></div><div class="sdl se"></div></div>
   <div><p>Label Sumbu Horizontal (Kategori)</p><div class="sdb"><button data-s="cat">${CDI.edit} Edit</button></div><div class="sdl ca"></div></div></div>
   <button disabled title="Belum tersedia">Sel Tersembunyi dan Kosong</button></div>`,()=>{
    const n={...c,d:text(M),hs:[...hs],hc:[...hc]};if(shape){delete n.sc;delete n.ser;}
    if(!ok(n)){toast('Pilih minimal satu seri dan kategori yang berisi angka');return false;}
    if(img.isConnected)apply(img,n);});
  q(d,'.dg').classList.add('sdg','tetap');
  const list=(sel,names,hidden,key,cur)=>{q(d,sel).innerHTML=names.map((n,i)=>`<div class="sdi${i===cur?' cur':''}" data-${key}="${i}"><input type="checkbox"${hidden.has(i)?'':' checked'} aria-label="Tampilkan ${escH(n)}"><span>${escH(n)}</span></div>`).join('');};
  const draw=()=>{si=Math.max(0,Math.min(si,ns()-1));
    q(d,'.sdr input').value=`=Sheet1!$A$1:$${L[ns()]||'?'}$${M.length}`;
    list('.se',M[0].slice(1),hs,'i',si);list('.ca',M.slice(1).map(r=>r[0]),hc,'k',-1);
    q(d,'[data-s=up]').disabled=si<=0;q(d,'[data-s=down]').disabled=si>=ns()-1;q(d,'[data-s=del]').disabled=ns()<=1;q(d,'[data-s=add]').disabled=ns()>=MS;};
  /* pindah seri beserta tanda sembunyinya */
  const order=o=>{M=M.map(r=>[r[0],...o.map(i=>r[i+1])]);hs=new Set(o.map((v,i)=>hs.has(v)?i:-1).filter(i=>i>=0));shape=true;};
  const series=add=>{const j=add?ns()+1:si+1;
    const s=dlg(add?'Tambah Seri':'Edit Seri',`<label class="snl">Nama seri <input type="text" class="sn" value="${escH(add?'Seri '+j:M[0][j])}"></label><p>Nilai, satu baris per kategori</p><textarea class="sv" rows="${Math.min(8,Math.max(3,nc()))}">${escH(M.slice(1).map(r=>add?'':show(r[j],1,1)).join('\n'))}</textarea>`,()=>{
      const v=q(s,'.sv').value.split('\n');M.forEach((r,i)=>r[j]=i?num(v[i-1]||''):clean(q(s,'.sn').value));if(add){si=j-1;shape=true;}draw();});q(s,'.dg').classList.add('tetap');};
  d.addEventListener('click',e=>{const b=e.target.closest('[data-s]'),it=e.target.closest('.sdi');
    if(it){const box=e.target.tagName==='INPUT';if(it.dataset.i!==undefined){si=+it.dataset.i;if(box)hs[e.target.checked?'delete':'add'](si);}else if(box)hc[e.target.checked?'delete':'add'](+it.dataset.k);draw();return;}
    if(!b)return;const a=b.dataset.s,o=[...Array(ns()).keys()];
    if(a==='swap'){if(nc()>MS||ns()>MC)return toast(`Tidak bisa ditukar: paling banyak ${MS} seri`);M=transpose(M);[hs,hc]=[hc,hs];si=0;shape=true;}
    else if(a==='add')return series(true);else if(a==='edit')return series(false);
    else if(a==='del'){o.splice(si,1);order(o);}
    else if(a==='up'||a==='down'){const t=si+(a==='up'?-1:1);[o[si],o[t]]=[o[t],o[si]];order(o);si=t;}
    else if(a==='cat'){const s=dlg('Label Sumbu',`<p>Satu label per baris, paling banyak ${MC}</p><textarea class="sv" rows="6">${escH(M.slice(1).map(r=>r[0]).join('\n'))}</textarea>`,()=>{
      const v=q(s,'.sv').value.replace(/\n+$/,'').split('\n').slice(0,MC);if(v.length!==nc())shape=true;
      M=[M[0],...v.map((n,i)=>{const r=M[i+1]?M[i+1].slice():Array(M[0].length).fill('');r[0]=clean(n);return r;})];draw();});q(s,'.dg').classList.add('tetap');return;}
    draw();});
  draw();
}
root.WordChartData={open,select,close,swapped,excel,text};
})(window);
