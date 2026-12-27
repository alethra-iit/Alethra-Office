/* Panel Format (Format Pilihan): popup, tampilannya sama dengan Format Bentuk */
(function(){
let el,A,tab=0,top=0,open={0:1};
const I=b=>`<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true">${b}</svg>`;
const FXIC=I('<path d="M12 3l8 6-3 10H7L4 9z"/>');
const IC={fill:I('<path d="M11 4l8 8-7 7-8-8zM4 22h16"/>'),
fx:FXIC,size:I('<path d="M7 7h14v14H7zM3 3h14M3 3v14M10 14h8M14 10v8"/>'),
bar:I('<path d="M4 21v-9h3v9z M10.5 21V4h3v17z M17 21v-13h3v13z"/>'),
tf:I('<path d="M6 16l6-13 6 13M8.5 11h7"/><path d="M4 21h16" stroke-width="3"/>'),tfx:FXIC,
box:I('<path d="M3 4h18v16H3zM7 9h10M7 13h10M7 17h6"/>')};
const NAMA={ca:'Area Bagan',pa:'Area Plot',tt:'Judul Bagan',lg:'Legenda',ax:'Sumbu',ay:'Sumbu',gl:'Garis Kisi'};
const C=(k,l)=>[k,l,'color'],N=(k,l,st)=>[k,l,'number',st||1],S=(k,l,o)=>[k,l,'select',o],K=(k,l)=>[k,l,'check'];
const DASH=[['','Utuh'],['sysDot','Titik-titik'],['sysDash','Putus pendek'],['dash','Putus-putus'],['dashDot','Garis titik'],['lgDash','Putus panjang']];
const SH=[['','Tanpa'],['br','Kanan bawah'],['b','Bawah'],['bl','Kiri bawah'],['ctr','Di sekeliling'],['tr','Kanan atas']];
function sections(p){
  const axis=p==='ax'||p==='ay',line=[S('line0','Jenis garis',[['','Otomatis'],['none','Tanpa garis'],['solid','Garis utuh']]),C('line','Warna'),N('lt','Transparansi (%)',5),N('lw','Lebar (pt)',.25),S('dash','Jenis putus',DASH)];
  const fill=[S('fill0','Jenis isi',[['','Otomatis'],['none','Tanpa isi'],['solid','Isi solid'],['grad','Isi gradien']]),C('fill','Warna')];
  const fx=[['BAYANGAN',[S('sh','Preset',SH)]],['CAHAYA',[C('glc','Warna'),N('gls','Ukuran (pt)')]]];
  if(top)return tab===0?[['ISI TEKS',[C('tc','Warna')]],['GARIS LUAR TEKS',[C('to','Warna'),K('nto','Tanpa garis')]]]:tab===1?fx:[['KOTAK TEKS',[S('rot','Arah teks',[['0','Horizontal'],['90','Putar 90°'],['270','Putar 270°']]),N('rot','Sudut kustom (°)',5)]]];
  const t=[[p==='gl'?null:['ISI',fill],['GARIS',line]],fx,[['PERATAAN',[S('rot','Arah teks',[['0','Horizontal'],['90','Putar 90°'],['270','Putar 270°']]),N('rot','Sudut kustom (°)',5)]]]];
  if(tab<3)return t[tab].filter(Boolean);
  return[['OPSI SUMBU',p==='ax'?[K('rev','Kategori dalam urutan terbalik')]:[N('max','Batas maksimum'),N('unit','Satuan mayor')]],
    ['TANDA CENTANG',[S('tick','Jenis mayor',[['','Tidak ada'],['in','Dalam'],['out','Luar'],['cross','Silang']])]],
    ['LABEL',[S('pos','Posisi label',[['','Di samping sumbu'],['none','Tidak ada']])]],
    ...(p==='ay'?[['ANGKA',[S('fmt','Kategori',[['','Umum'],['0','Angka'],['0.00','Angka 2 desimal'],['#,##0','Pemisah ribuan'],['%','Persentase']])]]]:[])];
}
function draw(){
  const p=A.part(),axis=p==='ax'||p==='ay',texty=axis||p==='tt'||p==='lg';
  if(!texty)top=0;
  const tabs=top?['tf','tfx','box']:axis?['fill','fx','size','bar']:['fill','fx'];
  if(tab>=tabs.length)tab=0;
  const nm=/^\d+$/.test(p)?'Seri Data':NAMA[p],v=A.get();
  const row=([k,l,type,o])=>{const x=v[k]??'';if(type==='select')return `<label class="cfr"><span>${l}</span><select data-k="${k}">${o.map(([a,b])=>`<option value="${a}"${a===String(x)?' selected':''}>${b}</option>`).join('')}</select></label>`;
    return `<label class="cfr"><span>${l}</span>${type==='check'?`<input type="checkbox" data-k="${k}"${x?' checked':''}>`:`<input type="${type}" data-k="${k}" value="${type==='color'?(/^#\w{6}$/.test(x)?x:'#595959'):x}"${type==='number'?` step="${o}"`:''}>`}</label>`;};
  const fxOk=axis||p==='ca';
  const sc=el.querySelector('.cfb'),y=sc?sc.scrollTop:0;
  el.innerHTML=`<div class="cfh"><h3>Format ${nm}</h3><button data-x aria-label="Tutup">✕</button></div>
  <div class="cft"><button data-top="0" class="${top?'':'on'}">OPSI ${(axis?'SUMBU':nm.toUpperCase())}</button>${texty?`<button data-top="1" class="${top?'on':''}">OPSI TEKS</button>`:''}</div>
  <div class="cfi">${tabs.map((t,i)=>`<button data-tab="${i}" class="${i===tab?'on':''}">${IC[t]}</button>`).join('')}</div>
  <div class="cfb">${tab===1&&!fxOk?'<p>Efek hanya tersedia untuk Area Bagan dan sumbu.</p>':sections(p).map(([t,r],i)=>`<details data-i="${i}"${open[i]?' open':''}><summary>${t}</summary>${r.map(row).join('')}</details>`).join('')}</div>
  <div class="fxft"><button data-ok>OK</button></div>`;
  el.querySelector('.cfb').scrollTop=y;
  el.querySelectorAll('details').forEach(d=>d.ontoggle=()=>open[d.dataset.i]=d.open);
}
function show(api){
  A=api;close();tab=0;top=0;open={0:1};
  el=document.createElement('div');el.className='cfp pop';el.setAttribute('role','dialog');
  A.host.appendChild(el);draw();
  const H=A.host.clientHeight;place((A.host.clientWidth-el.offsetWidth)/2,H*.2);
  /* popup bisa digeser lewat judulnya */
  el.addEventListener('pointerdown',e=>{if(!e.target.closest('.cfh')||e.target.closest('button'))return;e.preventDefault();el.setPointerCapture(e.pointerId);
    const dx=e.clientX-el.offsetLeft,dy=e.clientY-el.offsetTop,move=m=>place(m.clientX-dx,m.clientY-dy),up=()=>['pointermove','pointerup','pointercancel'].forEach((n,i)=>el.removeEventListener(n,i?up:move));
    el.addEventListener('pointermove',move);el.addEventListener('pointerup',up);el.addEventListener('pointercancel',up);});
  el.addEventListener('click',e=>{e.stopPropagation();const b=e.target.closest('button');if(!b)return;if('x' in b.dataset||'ok' in b.dataset)return close();
    if(b.dataset.top){top=+b.dataset.top;tab=0;}else if(b.dataset.tab)tab=+b.dataset.tab;open={0:1};draw();});
  el.addEventListener('change',e=>{const x=e.target,k=x.dataset.k;if(!k)return;e.stopPropagation();A.set(k,x.type==='checkbox'?(x.checked?1:''):x.value,top);draw();});
}
/* tinggi mengikuti sisa ruang di bawahnya */
function place(x,y){const H=A.host.clientHeight,W=A.host.clientWidth;x=Math.max(0,Math.min(W-el.offsetWidth,x));y=Math.max(0,Math.min(H-160,y));Object.assign(el.style,{left:x+'px',top:y+'px',height:Math.min(H-y-8,H*.76)+'px'});}
function close(){if(el){el.remove();el=null;}}
window.ChartPane={show,close,refresh(){if(el&&el.isConnected){tab=0;draw();}}};
const st=document.createElement('style');st.textContent=`.wd .cfp{position:absolute;right:0;bottom:24px;width:300px;background:#f6f6f6;border-left:1px solid #ccc;z-index:25;display:flex;flex-direction:column;font-size:13px;color:#333}
.wd .cfp.pop{right:auto;bottom:auto;width:calc(100% - 16px);max-width:380px;border:1px solid #888;border-radius:10px;box-shadow:0 4px 24px #0006;z-index:35}
.wd .cfp button{border:0;background:none;cursor:pointer}.wd .cfh{display:flex;align-items:center;padding:8px 12px 0}.wd .cfh h3{flex:1;margin:0;font-weight:400;font-size:19px;color:#2b579a}
.wd .cfi{display:flex;gap:4px;padding:4px 8px}.wd .cft{display:flex;gap:14px;padding:4px 14px}.wd .cfp .cft button{padding:4px 0}.wd .cft .on{color:#2b579a;font-weight:700}.wd .cfi button{width:38px;height:34px;font-size:17px}.wd .cfi .on{border-bottom:3px solid #2b579a}
.wd .cfb{overflow:auto;padding:0 12px 12px;border-top:1px solid #ddd}.wd .cfb summary{font-weight:700;padding:8px 0;cursor:pointer}
.wd .cfr{display:flex;justify-content:space-between;align-items:center;gap:8px;min-height:34px;padding-left:14px}.wd .pop .cfh{cursor:move;touch-action:none}.wd .pop .cfh::before{content:'';position:absolute;top:5px;left:calc(50% - 20px);width:40px;height:4px;border-radius:2px;background:#bbb}
.wd .cfr input[type=number]{width:130px;height:28px;box-sizing:border-box}`;
document.head.appendChild(st);
})();
