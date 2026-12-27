/* Popup "Warna" (tab Standar & Kustom) seperti Word, pengganti pemilih warna bawaan HP.
   WordColorDlg(input): nilai awal dari input.value; OK mengisi input lalu memicu 'input' dan 'change'. */
(function(){
'use strict';
/* sarang lebah 127 warna */
const ROWS=['036 369 36c 039 009 00c 006','066 069 09c 06c 03c 00f 33f 339','699 099 3cc 0cf 09f 06f 36f 33c 669',
 '396 0c9 0fc 0ff 3cf 39f 69f 66f 60f 60c','393 0c6 0f9 6fc 6ff 6cf 9cf 99f 96f 93f 90f','060 0c0 0f0 6f9 9fc cff ccf c9f c6f c3f c0f 90c',
 '030 093 3c3 6f6 9f9 cfc fff fcf f9f f6f f0f c0c 606','360 090 6f3 9f6 cf9 ffc fcc f9c f6c f3c c09 939','330 690 9f3 cf6 ff9 fc9 f99 f69 f39 c39 909',
 '663 9c0 cf3 ff6 fc6 f96 f66 f06 c69 936','996 cc0 ff0 fc0 f93 f60 f55 c06 603','963 c90 f90 c60 f30 f00 c00 903','630 960 c30 930 900 800 933']
 .map(r=>r.split(' ').map(c=>'#'+[...c].map(x=>x+x).join('')));
const GRAYS=['f8f8f8','eaeaea','dddddd','c0c0c0','b2b2b2','969696','808080','777777','5f5f5f','4d4d4d','333333','292929','1c1c1c','111111','080808'].map(c=>'#'+c);

const hex=a=>'#'+a.map(v=>Math.round(v).toString(16).padStart(2,'0')).join('');
const rgb=h=>[1,3,5].map(i=>parseInt(h.substr(i,2),16));
const toHsl=([r,g,b])=>{r/=255;g/=255;b/=255;const x=Math.max(r,g,b),n=Math.min(r,g,b),d=x-n,l=(x+n)/2;if(!d)return[null,0,l];
  const s=d/(1-Math.abs(2*l-1)),h=x===r?((g-b)/d+6)%6:x===g?(b-r)/d+2:(r-g)/d+4;return[h/6,s,l];};
const toRgb=(h,s,l)=>{const a=s*Math.min(l,1-l);return[0,8,4].map(n=>{const k=(n+h*12)%12;return 255*(l-a*Math.max(-1,Math.min(k-3,9-k,1)));});};

/* segi enam lancip ke atas, pusat (x,y), jari-jari r */
const poly=(x,y,r,c,extra='')=>`<polygon points="${[0,1,2,3,4,5].map(i=>{const a=Math.PI/3*i-Math.PI/2;return(x+r*Math.cos(a)).toFixed(2)+','+(y+r*Math.sin(a)).toFixed(2);}).join(' ')}" fill="${c}" ${extra}/>`;
function comb(){
  const W=16,R=W/Math.sqrt(3),cells=[];
  ROWS.forEach((row,j)=>row.forEach((c,i)=>cells.push([(13-row.length)*W/2+i*W+W/2,R+j*R*1.5,R,c])));
  const gy=R+13*R*1.5+12;
  GRAYS.forEach((c,i)=>cells.push([42+i*W/2+W/2,gy-R*.75+(i%2)*R*1.5,R,c]));
  cells.push([17,gy,R*1.9,'#ffffff'],[191,gy,R*1.9,'#000000']);
  return{cells,svg:`<svg viewBox="-2 -2 212 ${Math.ceil(gy+R*1.9+4)}" role="listbox" aria-label="Warna standar">${cells.map(([x,y,r,c])=>poly(x,y,r+.25,c,`data-c="${c}"`)).join('')}<g class="cd-sel"></g></svg>`};
}

const CSS=`.cdlg{position:fixed;inset:0;z-index:1000;display:flex;align-items:center;justify-content:center;background:rgba(0,0,0,.3);font-size:13px;color:#111;user-select:none;-webkit-user-select:none}
.cdlg *{box-sizing:border-box;margin:0}
.cdlg .cd-box{width:min(404px,97vw);max-height:94%;display:flex;flex-direction:column;overflow:hidden;background:#f0f0f0;border:1px solid #999;border-radius:8px;box-shadow:0 8px 28px rgba(0,0,0,.4)}
.cdlg .cd-hd{flex:none;display:flex;align-items:center;background:#f3f6fb;padding:4px 4px 4px 12px;font-size:14px}
.cdlg .cd-hd span{flex:1}.cdlg .cd-hd button{width:40px;height:34px;border:0;background:none;font-size:18px;color:#111;cursor:pointer}
.cdlg .cd-bd{display:flex;gap:10px;padding:8px 10px 12px;flex:0 1 auto;min-height:0;max-height:66vh;overflow:auto;overscroll-behavior:contain}
.cdlg .cd-ft{flex:none;display:flex;justify-content:flex-end;gap:8px;padding:10px;border-top:1px solid #ccc}
.cdlg .cd-lf{flex:1;min-width:0;display:grid;grid-template-columns:minmax(0,1fr);grid-template-rows:auto 1fr}
.cdlg .cd-tabs{display:flex;gap:2px;padding-left:2px;position:sticky;top:-8px;z-index:2;background:#f0f0f0;padding-top:8px;margin-top:-8px}
.cdlg .cd-lf{align-self:flex-start;min-height:100%}.cdlg .cd-rt{align-self:stretch}
.cdlg .cd-tabs button{height:32px;padding:0 14px;border:1px solid #ddd;border-bottom:0;background:#eee;color:#111;font-size:13px;cursor:pointer}
.cdlg .cd-tabs button.on{background:#fff;font-weight:600}
.cdlg .cd-pn{grid-area:2/1;min-height:332px;background:#fff;border:1px solid #ddd;padding:8px}
.cdlg .cd-pn[hidden]{display:block!important;visibility:hidden}
.cdlg .cd-pn>p{padding-bottom:6px}
.cdlg svg polygon[data-c="#ffffff"]{stroke:#ddd}.cdlg svg{display:block;width:100%;height:auto}.cdlg svg polygon{cursor:pointer}.cdlg svg .cd-sel polygon{pointer-events:none;fill:none}
.cdlg .cd-sp{display:flex;gap:10px;height:150px;margin-bottom:8px}
.cdlg .cd-sq,.cdlg .cd-lm{position:relative;touch-action:none;cursor:crosshair}
.cdlg .cd-sq{flex:1;background:linear-gradient(transparent,#808080),linear-gradient(90deg,#f00,#ff0,#0f0,#0ff,#00f,#f0f,#f00)}
.cdlg .cd-sq i{position:absolute;width:10px;height:10px;margin:-5px;border:2px solid #fff;box-shadow:0 0 2px #000;border-radius:50%;pointer-events:none}
.cdlg .cd-lmw{position:relative;width:28px;touch-action:none}
.cdlg .cd-lm{width:14px;height:100%}
.cdlg .cd-lmw b{position:absolute;right:0;margin-top:-6px;border:6px solid transparent;border-left:0;border-right:9px solid #000;pointer-events:none}
.cdlg .cd-f{display:flex;align-items:center;gap:4px;margin-top:5px}
.cdlg .cd-f>span{width:54px;flex:none;font-size:12px}
.cdlg .cd-f select,.cdlg .cd-f input{height:30px;border:1px solid #bbb;background:#fff;color:#111;font-size:14px;padding:0 6px;min-width:0;user-select:text;-webkit-user-select:text}
.cdlg .cd-f select{flex:1}.cdlg .cd-f input{flex:1;width:0;min-width:34px;padding:0;text-align:center;-moz-appearance:textfield;appearance:textfield}.cdlg .cd-f input::-webkit-inner-spin-button{-webkit-appearance:none}
.cdlg .cd-f button{width:28px;flex:none;height:30px;border:1px solid #bbb;background:#f7f7f7;color:#111;font-size:16px;cursor:pointer}
.cdlg .cd-rt{width:92px;flex:none;display:flex;flex-direction:column;gap:8px;align-items:stretch;text-align:center}
.cdlg .cd-ft>button{width:92px;height:34px;border:1px solid #bbb;border-radius:4px;background:#fdfdfd;color:#111;font-size:13px;cursor:pointer}
.cdlg .cd-ft .cd-ok{border:2px solid #2b579a}
.cdlg .cd-pv{margin-top:auto}.cdlg .cd-pv div{width:66px;height:66px;margin:4px auto;border:1px solid #555;display:flex;flex-direction:column}
.cdlg .cd-pv i{flex:1}`;

let box=null;
window.WordColorDlg=function(input){
  if(box)return;
  if(!document.getElementById('cdlgcss')){const s=document.createElement('style');s.id='cdlgcss';s.textContent=CSS;document.head.appendChild(s);}
  /* simpan blok teks: mengetik angka di popup memindahkan fokus dari dokumen */
  const sel=getSelection(),range=sel.rangeCount?sel.getRangeAt(0).cloneRange():null,prev=document.activeElement;
  document.body.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true}));   /* tutup menu yang membuka popup */
  if(prev&&prev.blur)prev.blur();
  const start=/^#[0-9a-f]{6}$/i.test(input.value)?input.value.toLowerCase():'#000000';
  let col=rgb(start),hsl=toHsl(col),model='RGB';hsl[0]=hsl[0]??0;
  const C=comb();
  box=document.createElement('div');box.className='cdlg';
  box.innerHTML=`<div class="cd-box" role="dialog" aria-modal="true" aria-label="Warna">
<div class="cd-hd"><span>Warna</span><button type="button" data-x="help" aria-label="Bantuan">?</button><button type="button" data-x="no" aria-label="Tutup">✕</button></div>
<div class="cd-bd"><div class="cd-lf"><div class="cd-tabs"><button type="button" class="on" data-t="0">Standar</button><button type="button" data-t="1">Kustom</button></div>
<div class="cd-pn" data-p="0"><p>Warna:</p>${C.svg}</div>
<div class="cd-pn" data-p="1" hidden><p>Warna:</p><div class="cd-sp"><div class="cd-sq"><i></i></div><div class="cd-lmw"><div class="cd-lm"></div><b></b></div></div>
<label class="cd-f"><span>Model warna:</span><select><option>RGB</option><option>HSL</option></select></label>
${[0,1,2].map(i=>`<div class="cd-f"><span></span><input type="number" inputmode="numeric" min="0" max="255" data-n="${i}"><button type="button" data-s="${i}:-1" aria-label="Kurangi">−</button><button type="button" data-s="${i}:1" aria-label="Tambah">+</button></div>`).join('')}</div></div>
<div class="cd-rt"><div class="cd-pv">Baru<div><i class="cd-new"></i><i style="background:${start}"></i></div>Saat ini</div></div></div><div class="cd-ft"><button type="button" class="cd-ok" data-x="ok">OK</button><button type="button" data-x="no">Batal</button></div></div>`;
  const q=s=>box.querySelector(s),all=s=>box.querySelectorAll(s),num=all('[data-n]');
  const vals=()=>model==='RGB'?col.map(Math.round):hsl.map(v=>Math.round(v*255));
  const paint=skip=>{
    const h=hex(col);q('.cd-new').style.background=h;
    all('.cd-f>span').forEach((s,i)=>{if(i)s.textContent=(model==='RGB'?['Merah:','Hijau:','Biru:']:['Hue:','Saturasi:','Terang:'])[i-1];});
    vals().forEach((v,i)=>{if(num[i]!==skip)num[i].value=v;});
    q('.cd-sq i').style.cssText=`left:${hsl[0]*100}%;top:${(1-hsl[1])*100}%`;
    q('.cd-lm').style.background=`linear-gradient(#fff,${hex(toRgb(hsl[0],hsl[1],.5))},#000)`;
    q('.cd-lmw b').style.top=(1-hsl[2])*100+'%';
    const hit=C.cells.find(c=>c[3]===h);
    q('.cd-sel').innerHTML=hit?poly(hit[0],hit[1],hit[2]+1,'none','stroke="#000" stroke-width="3.5"')+poly(hit[0],hit[1],hit[2]+1,'none','stroke="#fff" stroke-width="1.6"'):'';
  };
  const setRgb=a=>{col=a;const n=toHsl(a);hsl=[n[0]??hsl[0],n[1],n[2]];};
  const setHsl=a=>{hsl=a;col=toRgb(...a).map(Math.round);};
  const setVal=(i,v,skip)=>{v=Math.max(0,Math.min(255,Math.round(v)||0));
    if(model==='RGB'){const a=col.slice();a[i]=v;setRgb(a);}else{const a=hsl.slice();a[i]=v/255;setHsl(a);}paint(skip);};
  const drag=(el,fn)=>{const at=e=>{const r=el.getBoundingClientRect(),c=v=>Math.max(0,Math.min(1,v));fn(c((e.clientX-r.left)/r.width),c((e.clientY-r.top)/r.height));paint();};
    el.addEventListener('pointerdown',e=>{el.setPointerCapture(e.pointerId);at(e);});
    el.addEventListener('pointermove',e=>{if(el.hasPointerCapture(e.pointerId))at(e);});};
  /* di tengah terang-gelap: warna putih/hitam akan tetap putih/hitam walau spektrum digeser */
  drag(q('.cd-sq'),(x,y)=>setHsl([x,1-y,hsl[2]<.02||hsl[2]>.98?.5:hsl[2]]));
  drag(q('.cd-lmw'),(x,y)=>setHsl([hsl[0],hsl[1],1-y]));
  const close=ok=>{
    box.remove();box=null;
    if(prev&&prev.isConnected&&prev.focus)prev.focus({preventScroll:true});
    if(range&&range.startContainer.isConnected&&!/^(INPUT|TEXTAREA)$/.test(prev?.tagName)){sel.removeAllRanges();sel.addRange(range);}
    if(ok){input.value=hex(col);input.dispatchEvent(new Event('input',{bubbles:true}));input.dispatchEvent(new Event('change',{bubbles:true}));}
  };
  /* balon bantuan, sama dengan tombol ? pada dialog lain (gaya .sg-tip di word.js) */
  const helpPop=btn=>{
    const h=document.createElement('div');h.className='sg-tip';
    h.innerHTML='<div role="alertdialog" aria-label="Bantuan"><header><b>Bantuan</b><button type="button" aria-label="Tutup bantuan">✕</button></header><p></p></div>';
    h.querySelector('p').textContent='Standar: ketuk salah satu warna. Kustom: geser pada spektrum dan penggeser terang-gelap, atau isi angkanya. Lalu ketuk OK.';
    h.onclick=e=>{e.stopPropagation();if(e.target===h||e.target.closest('button'))h.remove();};
    box.appendChild(h);
    const o=h.getBoundingClientRect(),b=btn.getBoundingClientRect(),c=h.firstChild,
      x=b.left+b.width/2-o.left,y=b.bottom-o.top+4,w=c.offsetWidth,left=Math.max(8,Math.min(x-w+36,o.width-w-8));
    c.style.left=left+'px';c.style.top=y+'px';c.style.maxHeight=(o.height-y-8)+'px';c.style.setProperty('--ax',(x-left)+'px');
  };
  box.addEventListener('fpback',()=>close(false));
  box.addEventListener('mousedown',e=>{if(!e.target.closest('input,select'))e.preventDefault();});
  box.addEventListener('click',e=>{
    e.stopPropagation();
    const t=e.target.closest('[data-c],[data-t],[data-x],[data-s]');if(!t)return;const d=t.dataset;
    if(d.c){setRgb(rgb(d.c));paint();}
    else if(d.t){all('[data-t]').forEach(b=>b.classList.toggle('on',b===t));all('[data-p]').forEach(p=>p.hidden=p.dataset.p!==d.t);}
    else if(d.s){const[i,s]=d.s.split(':').map(Number);setVal(i,vals()[i]+s);}
    else if(d.x==='help')helpPop(t);
    else close(d.x==='ok');
  });
  box.addEventListener('input',e=>{e.stopPropagation();const t=e.target;if(t.dataset.n!==undefined&&t.value!=='')setVal(+t.dataset.n,+t.value,t);});
  box.addEventListener('change',e=>{e.stopPropagation();const t=e.target;if(t.tagName==='SELECT'){model=t.value;}paint();});
  box.addEventListener('keydown',e=>{e.stopPropagation();if(e.key==='Escape')close(false);if(e.key==='Enter'&&e.target.matches('input'))close(true);});
  (document.querySelector('.wd')||document.body).appendChild(box);paint();
};
})();
