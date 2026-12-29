/* Popup Paragraf dan Tab seperti Microsoft Word, serta tata letak tab stop di halaman.
   Mengekspos window.WordPara.
   Tab stop disimpan sebagai teks "posisiCm,perataan,pengisi" dipisah spasi, mis. "2.5,left,0 15,right,1". */
(function(root){
'use strict';
const CM=96/2.54,DEF=1.27;
const num=v=>parseFloat(String(v).replace(',','.'));
const r2=v=>+(+v).toFixed(2);
const parseTabs=s=>String(s||'').split(' ').filter(Boolean).map(x=>{const[p,a,l]=x.split(',');return{p:+p,a:a||'left',l:+l||0};}).filter(t=>isFinite(t.p)).sort((a,b)=>a.p-b.p);
const fmtTabs=list=>[...list].sort((a,b)=>a.p-b.p).map(t=>`${r2(t.p)},${t.a},${t.l}`).join(' ');
const TAB='<span class="wtab" contenteditable="false">\u200b</span>';
const LEAD=['','.','-','_','\u00b7'];
const BLOCK='p,h1,h2,h3,h4,h5,h6,li,blockquote,td,th,div';

/* ---------- tata letak tab ---------- */
function layout(page,styleTabs){
  if(!page.offsetWidth)return;
  const tabs=[...page.querySelectorAll('.wtab')],blocks=new Map();
  for(const t of tabs){const b=t.parentElement.closest(BLOCK)||page;if(!blocks.has(b))blocks.set(b,[]);blocks.get(b).push(t);}
  page.querySelectorAll('[data-bar]').forEach(b=>{if(!b.dataset.tabs&&!blocks.has(b)){b.removeAttribute('data-bar');b.style.backgroundImage=b.style.backgroundSize=b.style.backgroundPosition=b.style.backgroundRepeat='';}});
  const all=new Set([...blocks.keys(),...page.querySelectorAll('[data-tabs]')]);
  const k=page.getBoundingClientRect().width/page.offsetWidth||1;
  for(const b of all){
    const list=parseTabs(b.dataset.tabs||(styleTabs&&styleTabs(b))),cs=getComputedStyle(b),ml=parseFloat(cs.marginLeft)||0;
    bars(b,list.filter(t=>t.a==='bar'),ml);
    const mine=blocks.get(b)||[];
    mine.forEach(t=>{t.style.width='0px';t.removeAttribute('data-l');});
    const stops=list.filter(t=>t.a!=='bar');
    let used=0,prevY=null;
    mine.forEach((t,i)=>{
      const origin=b.getBoundingClientRect().left/k-(b===page?-(parseFloat(cs.paddingLeft)||0):ml);
      const x=t.getBoundingClientRect().left/k-origin;
      const y=t.getBoundingClientRect().top;if(prevY!==null&&Math.abs(y-prevY)>2)used=0;prevY=y;   /* baris baru */
      /* tab stop yang sudah dipakai di baris ini tidak dipakai lagi */
      let s=stops.find(q=>q.p*CM>x+.5&&q.p>used);
      /* inden gantung juga berperan sebagai tab stop, seperti Word */
      if((parseFloat(cs.textIndent)||0)<0&&x<ml-.5&&(!s||s.p*CM>ml))s={p:ml/CM,a:'left',l:0};
      if(!s){const last=stops.length?stops[stops.length-1].p:0;let p=(Math.floor((x+.5)/(DEF*CM))+1)*DEF;if(p<last)p=last;s={p,a:'left',l:0};}
      used=s.p;
      let w=s.p*CM-x;
      if(s.a!=='left'){
        const g=document.createRange();g.setStartAfter(t);
        if(mine[i+1])g.setEndBefore(mine[i+1]);else g.setEnd(b,b.childNodes.length);
        const br=[...b.querySelectorAll('br')].find(e=>g.intersectsNode(e));if(br)g.setEndBefore(br);
        const width=r=>r.getBoundingClientRect().width/k;
        if(s.a==='right')w-=width(g)+.6;
        else if(s.a==='center')w-=width(g)/2;
        else w-=decimalWidth(g,width);
      }
      t.style.width=Math.max(0,w)+'px';
      if(s.l)t.dataset.l=s.l;
    });
  }
}
/* lebar teks sampai tanda desimal (koma atau titik terakhir di dalam angka) */
function decimalWidth(g,width){
  const m=/^\D*[\d.,]+/.exec(g.toString());if(!m)return width(g);
  const sep=Math.max(m[0].lastIndexOf(','),m[0].lastIndexOf('.')),stop=sep<0?m[0].length:sep;
  const w=document.createTreeWalker(g.commonAncestorContainer,NodeFilter.SHOW_TEXT);let n,len=0;
  while((n=w.nextNode())){
    if(!g.intersectsNode(n))continue;
    const from=n===g.startContainer?g.startOffset:0,l=n.length-from;
    if(len+l>=stop){const r=g.cloneRange();r.setEnd(n,from+stop-len);return width(r);}
    len+=l;
  }
  return width(g);
}
function bars(b,list,ml){
  if(!list.length){if(b.dataset.bar){b.removeAttribute('data-bar');b.style.backgroundImage=b.style.backgroundSize=b.style.backgroundPosition=b.style.backgroundRepeat='';}return;}
  b.dataset.bar='1';
  b.style.backgroundImage=list.map(()=>'linear-gradient(currentColor,currentColor)').join(',');
  b.style.backgroundSize=list.map(()=>'1px 100%').join(',');
  b.style.backgroundPosition=list.map(t=>`${t.p*CM-ml}px 0`).join(',');
  b.style.backgroundRepeat='no-repeat';
}
/* &emsp; lama (tab versi sebelumnya) dijadikan tab sungguhan agar mengikuti tab stop */
function emspToTab(b){
  const w=document.createTreeWalker(b,NodeFilter.SHOW_TEXT),hit=[];let n;
  while((n=w.nextNode()))if(n.data.includes('\u2003')&&!n.parentElement.closest('.wtab'))hit.push(n);
  for(const t of hit){
    const f=document.createDocumentFragment();
    t.data.split('\u2003').forEach((s,i)=>{if(i){const x=document.createElement('template');x.innerHTML=TAB;f.appendChild(x.content);}if(s)f.appendChild(document.createTextNode(s));});
    t.replaceWith(f);
  }
}

/* disisipkan lewat Range: insertHTML membuang class span dan melempar span non-editable ke luar paragraf */
function insertTab(){
  const g=getSelection();if(!g.rangeCount)return;
  const r=g.getRangeAt(0);r.deleteContents();
  const x=document.createElement('template');x.innerHTML=TAB;const t=x.content.firstChild;r.insertNode(t);
  /* <br> pengisi paragraf kosong tidak diperlukan lagi */
  if(t.nextSibling&&t.nextSibling.nodeName==='#text'&&!t.nextSibling.length)t.nextSibling.remove();
  r.setStartAfter(t);r.collapse(true);g.removeAllRanges();g.addRange(r);
}

/* ---------- popup Tab ---------- */
function tabsDlg(dlg,str,done){
  let list=parseTabs(str),sel=null,cleared=[];
  const cm=p=>String(r2(p)).replace('.',',')+' cm';
  const rad=(n,v,t,on)=>`<label><input type="radio" name="wt-${n}" value="${v}"${on?' checked':''}>${t}</label>`;
  const d=dlg('Tab',`<div class="tbt"><div><label class="tbp">Posisi tab stop:<input type="text" inputmode="decimal" autocomplete="off"></label><div class="tbl" role="listbox" aria-label="Daftar tab stop"></div></div><div class="tbc">Tab stop yang akan dihapus:<div></div></div></div>
<b>Perataan</b><div class="tbg">${[['left','Kiri'],['center','Tengah'],['right','Kanan'],['decimal','Desimal'],['bar','Batang']].map(([v,t],i)=>rad('a',v,t,!i)).join('')}</div>
<b>Pengisi</b><div class="tbg">${['1 Tidak ada','2 .......','3 -------','4 ___','5 \u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7'].map((t,i)=>rad('l',i,t,!i)).join('')}</div>
<div class="tbb"><button type="button" data-t="set">Atur</button><button type="button" data-t="clear">Hapus</button><button type="button" data-t="all">Hapus Semua</button></div>`,
    ()=>{const p=num(inp.value);if(inp.value.trim()&&isFinite(p))set();done(fmtTabs(list));});
  const dg=d.querySelector('.dg');dg.classList.add('mst','tabd','tetap');d.style.zIndex=1001;
  const q=s=>d.querySelector(s),inp=q('.tbp input'),val=n=>q(`[name=wt-${n}]:checked`).value,check=(n,v)=>{q(`[name=wt-${n}][value="${v}"]`).checked=true;};
  const okBtn=q('.ok'),x=q('.x');x.before(okBtn);
  const find=()=>{const p=num(inp.value);return list.find(t=>Math.abs(t.p-p)<.005);};
  const draw=()=>{
    q('.tbl').innerHTML=list.map(t=>`<div role="option" data-p="${t.p}" class="${t===sel?'on':''}">${cm(t.p)}</div>`).join('');
    q('.tbc div').textContent=cleared.join(', ');
    q('[data-t=set]').disabled=!isFinite(num(inp.value));q('[data-t=clear]').disabled=!find();
  };
  function set(){
    const p=num(inp.value);if(!isFinite(p)||p<0||p>55.87)return false;
    list=list.filter(t=>Math.abs(t.p-p)>=.005);sel={p:r2(p),a:val('a'),l:+val('l')};list.push(sel);list.sort((a,b)=>a.p-b.p);
    cleared=cleared.filter(c=>c!==cm(p));return true;
  }
  const pick=t=>{sel=t;if(t){inp.value=String(t.p).replace('.',',');check('a',t.a);check('l',t.l);}};
  inp.addEventListener('input',()=>{const t=find();sel=t||null;if(t){check('a',t.a);check('l',t.l);}draw();});
  d.addEventListener('click',e=>{
    const o=e.target.closest('[data-p]');if(o){pick(list.find(t=>t.p===+o.dataset.p));return draw();}
    const b=e.target.closest('[data-t]');if(!b)return;
    if(b.dataset.t==='set'){if(set()){inp.value='';sel=null;}}
    else if(b.dataset.t==='clear'){const t=find();if(t){cleared.push(cm(t.p));list=list.filter(y=>y!==t);inp.value='';sel=null;}}
    else{cleared=list.length?['Semua']:cleared;list=[];inp.value='';sel=null;}
    draw();
  });
  draw();
}

/* ---------- popup Bingkai ---------- */
/* disimpan sebagai kunci datar pada gaya: fr (ada bingkai), frwrap, frwr/frw (lebar), frhr/frh (tinggi),
   frx/frxr/frxs (posisi mendatar, relatif, jarak), fry/fryr/frys (tegak); posisi = kata atau angka cm */
const FRAME={frwrap:'around',frwr:'auto',frw:'',frhr:'auto',frh:'',frx:'left',frxr:'column',frxs:0,fry:0,fryr:'paragraph',frys:0,frlock:false};
const XPOS=[['left','Kiri'],['right','Kanan'],['center','Tengah'],['inside','Dalam'],['outside','Luar']];
const YPOS=[['top','Atas'],['bottom','Bawah'],['center','Tengah'],['inside','Dalam'],['outside','Luar']];
function frameDlg(dlg,cur,done){
  const v={...FRAME};for(const k in FRAME)if(cur[k]!==undefined)v[k]=cur[k];
  const cm=x=>x===''||x===undefined?'':String(r2(x)).replace('.',',')+' cm';
  const show=(x,list)=>(list.find(p=>p[0]===x)||[])[1]||cm(x);
  const opt=(l,c)=>l.map(([a,t])=>`<option value="${a}"${a===c?' selected':''}>${t}</option>`).join('');
  const S=(k,t,l)=>`<label><span>${t}</span><select data-f="${k}">${opt(l,v[k])}</select></label>`;
  const N=(k,t)=>`<label><span>${t}</span><span class="fsp"><input type="text" inputmode="decimal" data-f="${k}" value="${cm(v[k])}" aria-label="${t.replace(':','')}"><span><button type="button" data-step="${k}" data-d="1" aria-label="Tambah">▲</button><button type="button" data-step="${k}" data-d="-1" aria-label="Kurangi">▼</button></span></span></label>`;
  const P=(k,list)=>`<label><span>Posisi:</span><span class="cbx"><input type="text" data-f="${k}" value="${show(v[k],list)}" aria-label="Posisi"><button type="button" data-list="${k}" aria-label="Pilihan posisi">▾</button></span></label>`;
  const icon=wrap=>{let g='';for(let i=0;i<10;i++){const y=8+i*5;g+=wrap&&y>16&&y<42?`<path d="M8 ${y}h14M44 ${y}h14"/>`:!wrap&&y>16&&y<42?'':`<path d="M8 ${y}h50"/>`;}
    return `<svg viewBox="0 0 66 60" width="66" height="60" fill="none" stroke="#555" aria-hidden="true">${g}<rect x="25" y="20" width="16" height="16" stroke="#111" stroke-width="1.6"/></svg>`;};
  const d=dlg('Bingkai',`<b>Bungkus teks</b><div class="frw">${[['none','Tidak ada'],['around','Sekeliling']].map(([k,t])=>`<button type="button" data-wrap="${k}">${icon(k==='around')}<span>${t}</span></button>`).join('')}</div>
<b>Ukuran</b><div class="fr2">${S('frwr','Lebar:',[['auto','Otomatis'],['exact','Persis']])}${N('frw','Sebesar:')}${S('frhr','Tinggi:',[['auto','Otomatis'],['atLeast','Minimal'],['exact','Persis']])}${N('frh','Sebesar:')}</div>
<b>Mendatar</b><div class="fr2">${P('frx',XPOS)}${S('frxr','Relatif ke:',[['margin','Margin'],['page','Halaman'],['column','Kolom']])}<i></i>${N('frxs','Jarak dari teks:')}</div>
<b>Tegak</b><div class="fr2">${P('fry',YPOS)}${S('fryr','Relatif ke:',[['margin','Margin'],['page','Halaman'],['paragraph','Paragraf']])}<i></i>${N('frys','Jarak dari teks:')}</div>
<label class="ck"><input type="checkbox" data-f="move">Pindahkan bersama teks</label><label class="ck"><input type="checkbox" data-f="frlock"${v.frlock?' checked':''}>Kunci jangkar</label>`,
    ()=>{done({fr:true,...v});});
  d.querySelector('.dg').classList.add('mst','frd','tetap');d.style.zIndex=1001;
  const q=k=>d.querySelector(`[data-f=${k}]`);let menu=null;
  const shut=()=>{if(menu){menu.remove();menu=null;}};
  const read=s=>{const x=parseFloat(String(s).replace(',','.'));return isFinite(x)?Math.max(-55,Math.min(55,r2(x))):null;};
  const sync=()=>{d.querySelectorAll('[data-wrap]').forEach(b=>b.classList.toggle('on',b.dataset.wrap===v.frwrap));q('move').checked=v.fryr==='paragraph';q('fryr').value=v.fryr;};
  const put=(k,x)=>{v[k]=x;q(k).value=k==='frx'?show(x,XPOS):k==='fry'?show(x,YPOS):cm(x);};
  /* mengisi "Sebesar" memilih ukuran pasti; memilih ukuran pasti mengisi angka awal */
  const size=(rule,at,kind)=>{if(kind==='rule'){if(v[rule]==='auto')put(at,'');else if(v[at]==='')put(at,rule==='frwr'?4:1);}else if(v[at]!==''&&v[rule]==='auto'){v[rule]=rule==='frwr'?'exact':'atLeast';q(rule).value=v[rule];}};
  d.addEventListener('input',e=>{const t=e.target,k=t.dataset.f;if(!k)return;
    if(k==='move'){v.fryr=t.checked?'paragraph':'page';sync();}
    else if(k==='frlock')v.frlock=t.checked;
    else if(t.tagName==='SELECT'){v[k]=t.value;if(k==='frwr')size('frwr','frw','rule');if(k==='frhr')size('frhr','frh','rule');sync();}
    else if(k==='frx'||k==='fry'){const hit=(k==='frx'?XPOS:YPOS).find(p=>p[1].toLowerCase()===t.value.trim().toLowerCase()),n=read(t.value);if(hit)v[k]=hit[0];else if(n!==null)v[k]=n;}
    else{const n=read(t.value);if(k==='frw'||k==='frh'){v[k]=t.value.trim()===''?'':n===null?v[k]:Math.max(0,n);size(k==='frw'?'frwr':'frhr',k,'at');}else if(n!==null)v[k]=Math.max(0,n);}});
  /* rapikan tulisan setelah selesai mengetik */
  d.addEventListener('change',e=>{const k=e.target.dataset.f;if(e.target.type==='text')put(k,v[k]);});
  d.addEventListener('click',e=>{const t=e.target.closest('button');
    if(!t||!t.dataset.pick)shut();if(!t)return;const k=t.dataset;
    if(k.wrap){v.frwrap=k.wrap;sync();}
    else if(k.step){put(k.step,Math.max(0,r2((+v[k.step]||0)+k.d*.1)));if(k.step==='frw')size('frwr','frw','at');if(k.step==='frh')size('frhr','frh','at');}
    else if(k.list){const list=k.list==='frx'?XPOS:YPOS;menu=document.createElement('div');menu.className='cbm';menu.innerHTML=list.map(([a,n])=>`<button type="button" data-pick="${a}" data-k="${k.list}" class="${v[k.list]===a?'on':''}">${n}</button>`).join('');t.closest('.cbx').appendChild(menu);menu.scrollIntoView({block:'nearest'});}
    else if(k.pick){put(k.k,k.pick);shut();}});
  const bar=d.querySelector('.dbt'),rm=document.createElement('button');rm.type='button';rm.textContent='Hapus Bingkai';rm.className='frhapus';
  rm.onclick=()=>{d.remove();done({fr:false});};
  bar.prepend(rm);bar.querySelector('.x').before(bar.querySelector('.ok'));
  sync();
}
/* tampilan bingkai di layar (perkiraan CSS): hasil {css, clear} */
function frameCss(o){
  if(!o.fr)return null;
  const v={...FRAME};for(const k in FRAME)if(o[k]!==undefined)v[k]=o[k];
  const around=v.frwrap==='around',x=v.frx,side=x==='right'||x==='outside'?'right':'left',num=typeof x==='number'?x:0,gap=+v.frxs||0,vg=around?+v.frys||0:0,y=typeof v.fry==='number'?v.fry:0;
  const edge=v.frxr==='page'?(side==='right'?'var(--fmr,0px)':'var(--fml,0px)'):'0px';
  const own=`calc(${num}cm - ${edge})`,r=['box-sizing:border-box',v.frwr==='exact'&&v.frw!==''?`width:${v.frw}cm`:'width:fit-content','max-width:100%'];
  if(v.frhr!=='auto'&&v.frh!=='')r.push(v.frhr==='exact'?`height:${v.frh}cm;overflow:hidden`:`min-height:${v.frh}cm`);
  let ml,mr;
  if(x==='center'){ml=mr='auto';}
  else if(side==='right'){mr=own;ml=around?gap+'cm':'auto';}
  else{ml=own;mr=around?gap+'cm':'auto';}
  r.push(around&&x!=='center'?`float:${side}`:'float:none',`margin:${y+vg}cm ${mr} ${vg}cm ${ml}`);
  /* paragraf berurutan dalam satu bingkai ditumpuk, bukan berjajar */
  return{css:r.join(';'),clear:around&&x!=='center'?'clear:'+side:''};
}

/* ---------- popup Paragraf ---------- */
const DEFV={align:'left',olvl:'',left:0,right:0,first:0,mirror:false,adjr:true,before:0,after:8,lh:1.08,lhr:null,lhpt:12,ctx:false,snap:true,
  widow:true,keep:false,klines:false,brk:false,noln:false,nohyph:false,twrap:'',kinsoku:true,wbreak:false,hang:true,topp:false,asde:true,asdn:true,talign:'',tabs:''};
/* o={dlg,values,ok(perubahan),setDefault(perubahan),options()} */
function paraDlg(o){
  const v={...DEFV};for(const k in o.values)if(o.values[k]!==undefined&&o.values[k]!=='')v[k]=o.values[k];
  let tabs=v.tabs||'';
  const opt=(l,c)=>l.map(([a,t])=>`<option value="${a}"${String(a)===String(c)?' selected':''}>${t}</option>`).join('');
  const S=(k,t,l,c,cls='')=>`<label class="${cls}"><span>${t}</span><select data-p="${k}">${opt(l,c)}</select></label>`;
  const N=(k,t,c,step,min,cls='')=>`<label class="${cls}"><span>${t}</span><span class="fsp"><input data-p="${k}" type="number" inputmode="decimal" step="${step}" min="${min}" value="${c}" aria-label="${t}"><span><button type="button" data-fs="1">\u25b2</button><button type="button" data-fs="-1">\u25bc</button></span></span></label>`;
  const C=(k,t,dis)=>`<label class="ck"><input type="checkbox" data-p="${k}"${v[k]?' checked':''}${dis?' disabled':''}>${t}</label>`;
  const H=t=>`<b>${t}</b>`;
  const f=+v.first||0,lm=v.lhr||({1:'1',1.5:'1.5',2:'2'}[v.lh]||'m'),at=v.lhr?v.lhpt:lm==='m'?v.lh:'';
  const names=['Indentasi dan Spasi','Baris dan Halaman','Tipografi Asia'];
  const d=o.dlg('Paragraf',`<div class="mtabs">${names.map((t,j)=>`<button type="button" data-tab="${j}">${t}</button>`).join('')}</div>
<div data-pane="0">${H('Umum')}<div class="pgl">${S('align','Perataan:',[['left','Kiri'],['center','Tengah'],['right','Kanan'],['justify','Rata kiri-kanan']],v.align)}${S('olvl','Tingkat kerangka:',[['','Teks Isi'],...[1,2,3,4,5,6,7,8,9].map(n=>[n,'Tingkat '+n])],v.olvl)}</div>
${H('Indentasi')}<div class="pg3">${N('left','Kiri (cm):',r2(v.left),.1,-27)}${S('spec','Khusus:',[['','(tidak ada)'],['f','Baris pertama'],['h','Menggantung']],f>0?'f':f<0?'h':'','mid')}${N('by','Sebesar:',f?r2(Math.abs(f)):'',.1,0)}${N('right','Kanan (cm):',r2(v.right),.1,-27)}</div>
${C('mirror','Inden cermin')}${C('adjr','Sesuaikan inden kanan otomatis bila kisi dokumen ditentukan')}
${H('Spasi')}<div class="pg3">${N('before','Sebelum (pt):',r2(v.before),6,0)}${S('lm','Spasi baris:',[['1','Tunggal'],['1.5','1,5 baris'],['2','Ganda'],['atLeast','Minimal'],['exact','Persis'],['m','Kelipatan']],lm,'mid')}${N('at','Pada:',at===''?'':r2(at),.1,0)}${N('after','Sesudah (pt):',r2(v.after),6,0)}</div>
${C('ctx','Jangan tambah spasi antar paragraf bergaya sama')}${C('snap','Paskan ke kisi bila kisi dokumen ditentukan')}</div>
<div data-pane="1">${H('Penomoran halaman')}${C('widow','Kontrol baris janda/yatim')}${C('keep','Satukan dengan berikutnya')}${C('klines','Jaga baris tetap bersama')}${C('brk','Ganti halaman sebelumnya')}
${H('Pengecualian format')}${C('noln','Sembunyikan nomor baris')}${C('nohyph','Jangan beri tanda hubung',true)}
${H('Opsi kotak teks')}<div class="pgl">${S('twrap','Bungkus rapat:',[['','Tidak ada'],['allLines','Semua'],['firstAndLastLine','Baris pertama dan terakhir'],['firstLineOnly','Hanya baris pertama'],['lastLineOnly','Hanya baris terakhir']],v.twrap)}</div></div>
<div data-pane="2">${H('Ganti baris')}${C('kinsoku','Gunakan aturan Asia untuk karakter awal dan akhir')}${C('wbreak','Teks Latin boleh terpotong di tengah kata')}${C('hang','Izinkan tanda baca menggantung')}
${H('Jarak karakter')}${C('topp','Mampatkan tanda baca di awal baris')}${C('asde','Sesuaikan otomatis jarak teks Asia dan Latin')}${C('asdn','Sesuaikan otomatis jarak teks Asia dan angka')}
<div class="pgl">${S('talign','Perataan teks:',[['','Otomatis'],['top','Atas'],['center','Tengah'],['baseline','Garis dasar'],['bottom','Bawah']],v.talign)}</div><button type="button" class="popt">Opsi\u2026</button></div>
<b>Pratinjau</b><div class="ppv"><div><p>${'Paragraf Sebelumnya '.repeat(7)}</p><div class="s">${'Teks Contoh '.repeat(16)}</div><p>${'Paragraf Berikutnya '.repeat(7)}</p></div></div>`,
    ()=>{o.ok(changes());});
  d.querySelector('.dg').classList.add('mst','pdg','tetap');
  const q=k=>d.querySelector(`[data-p=${k}]`),val=t=>t.type==='checkbox'?t.checked:t.value;
  const init={};d.querySelectorAll('[data-p]').forEach(t=>init[t.dataset.p]=val(t));
  const tabs0=tabs;
  /* hanya kolom yang diubah yang ditulis, agar warisan gaya tetap jalan */
  function changes(){
    const n={},ch=k=>val(q(k))!==init[k];
    d.querySelectorAll('[data-p]').forEach(t=>{const k=t.dataset.p;if(['spec','by','lm','at'].includes(k)||!ch(k))return;
      if(t.type==='number'){if(isFinite(num(t.value)))n[k]=num(t.value);}else n[k]=val(t);});
    if(ch('spec')||ch('by')){const s=q('spec').value,b=Math.abs(num(q('by').value))||1.27;n.first=s==='f'?b:s==='h'?-b:0;}
    if(ch('lm')||ch('at')){const m=q('lm').value,a=num(q('at').value),r=m==='atLeast'||m==='exact';
      Object.assign(n,{lh:r?null:m==='m'?a||1.08:+m,lhr:r?m:null,lhpt:r?a||12:null});}
    if(tabs!==tabs0)n.tabs=tabs;
    return n;
  }
  const preview=()=>{
    const s=q('spec').value,b=Math.abs(num(q('by').value))||1.27,m=q('lm').value,a=num(q('at').value),z=.55,px=cm=>(num(cm)||0)*CM*z/2;
    q('by').disabled=!s;q('at').disabled=!['m','atLeast','exact'].includes(m);
    q('by').closest('.fsp').querySelectorAll('button').forEach(x=>x.disabled=q('by').disabled);
    q('at').closest('.fsp').querySelectorAll('button').forEach(x=>x.disabled=q('at').disabled);
    const lh=m==='atLeast'||m==='exact'?((a||12)*z)+'pt':(m==='m'?a||1.08:+m)*1.22;
    d.querySelector('.ppv .s').style.cssText=`text-align:${q('align').value};margin:${(num(q('before').value)||0)*z}pt ${px(q('right').value)}px ${(num(q('after').value)||0)*z}pt ${px(q('left').value)+(s==='h'?px(b):0)}px;text-indent:${s==='f'?px(b):s==='h'?-px(b):0}px;line-height:${lh}`;
  };
  let tab=0;
  const draw=()=>{d.querySelectorAll('[data-tab]').forEach(b=>b.classList.toggle('on',+b.dataset.tab===tab));d.querySelectorAll('[data-pane]').forEach(p=>p.hidden=+p.dataset.pane!==tab);preview();};
  d.addEventListener('click',e=>{
    const b=e.target.closest('[data-tab]');if(b){tab=+b.dataset.tab;return draw();}
    if(e.target.closest('.popt'))o.options();
    else if(e.target.closest('[data-fs]'))preview();
  });
  d.addEventListener('input',e=>{
    /* mengisi "Sebesar" atau "Pada" langsung memilih jenisnya */
    if(e.target.dataset.p==='lm'&&q('lm').value==='m'&&!q('at').value)q('at').value=1.08;
    if(e.target.dataset.p==='spec'&&q('spec').value&&!q('by').value)q('by').value=1.27;
    preview();});
  d.addEventListener('change',preview);
  /* susunan tombol seperti Word: Tab... | Atur sebagai Default | OK | Batal */
  const bar=d.querySelector('.dbt'),mk=(t,fn)=>{const b=document.createElement('button');b.type='button';b.textContent=t;b.onclick=fn;return b;};
  const tb=mk('Tab\u2026',()=>tabsDlg(o.dlg,tabs,s=>{tabs=s;}));tb.className='ptab';
  bar.prepend(tb,mk('Atur sebagai Default',()=>o.setDefault(changes())));
  bar.querySelector('.x').before(bar.querySelector('.ok'));
  draw();
  return d;
}

/* ---------- properti paragraf langsung pada blok dokumen ---------- */
/* nilai yang tidak punya padanan atribut lain disimpan di data-pp (JSON) */
const PPK=['mirror','adjr','snap','ctx','widow','klines','noln','nohyph','twrap','kinsoku','wbreak','hang','topp','asde','asdn','talign','lhr'];
const getPP=b=>{try{return JSON.parse(b.dataset.pp||'{}');}catch{return{};}};
function paintPP(b){
  const p=getPP(b),s=b.style;
  if(p.widow!==undefined)s.widows=s.orphans=p.widow?2:1;
  s.breakInside=p.klines?'avoid':'';
  s.wordBreak=p.wbreak?'break-all':'';
  s.lineBreak=p.kinsoku===false?'anywhere':'';
  s.setProperty('text-autospace',p.asde===false&&p.asdn===false?'no-autospace':'');
  b.toggleAttribute('data-ctx',!!p.ctx);b.toggleAttribute('data-noln',!!p.noln);
}
/* jarak baris "kelipatan" versi Word: 1 baris = tinggi baris font, bukan ukuran font seperti CSS (sama dengan SINGLE di docx-read.js) */
const SINGLE={arial:1.15,'times new roman':1.15,cambria:1.17,verdana:1.22,georgia:1.14,'courier new':1.13};
const single=font=>SINGLE[String(font||'').split(',')[0].replace(/["']/g,'').trim().toLowerCase()]||1.22;
/* data-line menyimpan nilai Word (240 = tunggal) agar tersimpan apa adanya */
function setLH(b,m){
  const v=String(+(m*single(getComputedStyle(b).fontFamily)).toFixed(3));
  b.style.lineHeight=v;b.dataset.line=Math.round(m*240);b.dataset.lh=v;
}
function values(b,defLh){
  const c=getComputedStyle(b),p=getPP(b),px=v=>parseFloat(v)||0,pt=v=>r2(px(v)*.75),cm=v=>r2(px(v)/CM),inl=b.style.lineHeight;
  const al={center:'center',right:'right',end:'right',justify:'justify'}[c.textAlign]||'left';
  return{...p,align:al,olvl:+b.dataset.olvl||(/^H\d$/.test(b.tagName)?+b.tagName[1]:''),left:cm(c.marginLeft),right:cm(c.marginRight),first:cm(c.textIndent),
    before:pt(c.marginTop),after:pt(c.marginBottom),
    lh:p.lhr?null:b.dataset.line&&inl===b.dataset.lh?r2(b.dataset.line/240):/^[\d.]+$/.test(inl)?+inl:defLh,
    lhr:p.lhr||null,lhpt:p.lhr?pt(c.lineHeight):12,
    keep:b.dataset.kn==='1'||(/^H\d$/.test(b.tagName)&&b.dataset.kn!=='0'),
    tabs:b.dataset.tabs||''};
}
function apply(blocks,n){
  for(const b of blocks){
    const s=b.style,p=getPP(b);
    if('align'in n){s.textAlign=n.align;s.textAlignLast='';b.removeAttribute('align');}
    if('olvl'in n&&b.tagName==='P'){if(n.olvl)b.dataset.olvl=n.olvl;else delete b.dataset.olvl;}
    if('left'in n){s.marginLeft=n.left+'cm';s.paddingLeft='';}
    if('right'in n){s.marginRight=n.right+'cm';s.paddingRight='';}
    if('first'in n)s.textIndent=n.first+'cm';
    if('before'in n)s.marginTop=n.before+'pt';
    if('after'in n)s.marginBottom=n.after+'pt';
    if('lh'in n){delete b.dataset.line;delete b.dataset.lh;if(n.lhr)s.lineHeight=n.lhr==='exact'?n.lhpt+'pt':`max(1.2em,${n.lhpt}pt)`;else if(n.lh)setLH(b,+n.lh);else s.lineHeight='';
      if(n.lhr){p.lhr=n.lhr;p.lhpt=n.lhpt;}else{delete p.lhr;delete p.lhpt;}}
    if('keep'in n)b.dataset.kn=n.keep?'1':'0';
    for(const k of PPK)if(k!=='lhr'&&k in n)p[k]=n[k];
    if(Object.keys(p).length)b.dataset.pp=JSON.stringify(p);
    paintPP(b);
    if('tabs'in n){if(n.tabs){b.dataset.tabs=n.tabs;emspToTab(b);}else delete b.dataset.tabs;}
  }
}

root.WordPara={frameDlg,frameCss,FRAME,insertTab,parseTabs,fmtTabs,layout,tabsDlg,paraDlg,values,apply,single,setLH,TAB,LEAD,DEFV};
})(window);
