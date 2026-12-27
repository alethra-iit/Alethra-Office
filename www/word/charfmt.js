/* Grup Font: Panduan Fonetik (ruby), Batas Karakter, Pengarsiran Karakter, Karakter Terlampir.
   Mengekspos window.WordChar = {CSS kelas, html, dialog, rubyXML, encXML, parseEq}. */
(function(root){
'use strict';
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const STYLE={cbdr:'border:1px solid currentColor',cshd:'background-color:#d9d9d9'};
const SYM={circle:'○',square:'□',triangle:'△',diamond:'◇'};
const PATH={circle:"<circle cx='50' cy='50' r='46'/>",square:"<rect x='5' y='5' width='90' height='90'/>",
  triangle:"<path d='M50 5L97 92H3z'/>",diamond:"<path d='M50 3L97 50 50 97 3 50z'/>"};
const mask=k=>`url("data:image/svg+xml,${encodeURIComponent(`<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100' fill='none' stroke='black' stroke-width='6'>${PATH[k]}</svg>`)}")`;

if(root.document){
  const st=root.document.createElement('style');
  st.textContent=`.enc{display:inline-block;position:relative;width:1.25em;height:1.25em;line-height:1.25em;text-align:center;vertical-align:middle;text-indent:0;white-space:nowrap}
.enc>span{font-size:.65em}.enc[data-st=enlarge]{width:1.7em;height:1.7em;line-height:1.7em}.enc[data-st=enlarge]>span{font-size:1em}
.enc[data-enc=triangle]>span{position:relative;top:.18em;font-size:.55em}.enc[data-st=enlarge][data-enc=triangle]>span{font-size:.75em}
.enc::before{content:"";position:absolute;inset:0;background:currentColor;-webkit-print-color-adjust:exact;print-color-adjust:exact}
${Object.keys(PATH).map(k=>`.enc[data-enc=${k}]::before{-webkit-mask:${mask(k)} center/100% 100% no-repeat;mask:${mask(k)} center/100% 100% no-repeat}`).join('')}
.cshd{-webkit-print-color-adjust:exact;print-color-adjust:exact}
ruby>rt{line-height:1;-webkit-user-select:none;user-select:none}
.chdlg{position:absolute;inset:0;z-index:60;background:rgba(0,0,0,.25);display:flex;align-items:center;justify-content:center;padding:8px}
.chbox{background:#fff;color:#222;border:1px solid #2b579a;box-shadow:0 6px 24px rgba(0,0,0,.3);width:340px;max-width:100%;max-height:94%;display:flex;flex-direction:column;overflow:hidden;padding:12px;font:13px "Segoe UI",system-ui,sans-serif;white-space:normal}
.chbox h4{margin:0 0 10px;font-size:14px;font-weight:600;display:flex;justify-content:space-between;align-items:center}
.chbox h4 button{border:0;background:none;font-size:20px;line-height:1;cursor:pointer;color:#444;padding:0 2px}
.chbox.wide{width:520px}
.chbox>h4,.chbox>.act{flex:none}.chbox>.chb{flex:0 1 auto;min-height:0;max-height:66vh;overflow:auto;overscroll-behavior:contain}
.chbox .pg{display:flex;gap:10px}.chbox .pg>div:first-child{flex:1;min-width:0}
.chbox .side{display:flex;flex-direction:column;gap:6px;padding-top:20px}
.chbox .side button{height:28px;border:1px solid #bbb;background:#f3f3f3;font:inherit;color:#222;cursor:pointer;padding:0 8px;white-space:nowrap}.chbox .side button:disabled{opacity:.45;cursor:default}
.chbox .hd,.chbox .rw{display:grid;grid-template-columns:2fr 3fr}
.chbox .chtb{height:132px;overflow-y:auto;border:1px solid #bbb}
.chbox .rw input{font-weight:400;border-radius:0;width:100%;height:26px;border:0;border-bottom:1px solid #ccc;border-right:1px solid #ccc;padding:0 6px;font:inherit;background:#fff;color:#222}
.chbox .fm{display:grid;grid-template-columns:3fr 2fr;column-gap:12px}.chbox .fm label>b{width:64px}
.chbox .prv{height:84px;border:1px solid #888;overflow:auto;padding:6px 24px;font-size:28px;display:flex;align-items:center;white-space:pre}
.chbox .two{display:grid;grid-template-columns:1fr 1fr;gap:12px}.chbox .two input{width:100%;height:28px;border:1px solid #bbb;padding:0 6px;font:inherit;background:#fff;color:#222}
.chbox select[size]{width:100%;height:88px;border:1px solid #bbb;font:inherit;background:#fff;color:#222;padding:0}
@media(max-width:480px){.chbox .pg{flex-direction:column}.chbox .side{flex-direction:row;flex-wrap:wrap;padding:0}.chbox .fm{grid-template-columns:1fr}}
.chbox label{display:flex;align-items:center;gap:8px;margin:6px 0}.chbox label>b{font-weight:400;width:92px;flex:none;overflow-wrap:anywhere}
.chbox input:not([type=radio]),.chbox select{flex:1;min-width:0;height:30px;border:1px solid #bbb;padding:0 6px;font:inherit;background:#fff;color:#222}
.chbox div.opt{display:flex;gap:6px;margin:4px 0 10px;width:auto;height:auto;align-self:stretch;place-items:normal;color:inherit;cursor:auto}.chbox .opt label{flex:1 1 0;min-width:0;overflow-wrap:anywhere;flex-direction:column;gap:4px;border:1px solid #ccc;padding:6px 2px;margin:0;text-align:center;cursor:pointer;font-size:12px}
.chbox .opt label:has(:checked){border-color:#2b579a;background:#dce8f7}.chbox .opt input{position:absolute;opacity:0}
.chbox .opt .pv{font-size:22px;width:100%;height:40px;display:flex;align-items:center;justify-content:center}
.chbox .act{display:flex;justify-content:flex-end;gap:6px;margin-top:12px}.chbox .act button{min-width:72px;height:30px;border:1px solid #bbb;background:#f3f3f3;cursor:pointer;font:inherit;color:#222}
.chbox .act button[data-ok]{background:#2b579a;border-color:#2b579a;color:#fff}.chbox .act button[data-clear]{margin-right:auto}`;
  root.document.head.appendChild(st);
}

const encHTML=(ch,shape,mode)=>`<span class="enc" data-enc="${shape}" data-st="${mode}" contenteditable="false"><span>${esc(ch)}</span></span>`;
/* perataan ruby: [nilai, label, CSS, nilai OOXML] */
const RAL=[['center','Tengah','center','center'],['010','0-1-0','space-between','distributeLetter'],['121','1-2-1','space-around','distributeSpace'],['left','Kiri','start','left'],['right','Kanan','start','right']];
const rubyHTML=(base,text,al,pt,font,off)=>{const a=RAL.find(x=>x[0]===al)||RAL[2];font=String(font||'').replace(/[^\w .-]/g,'');off=+off||0;
  return `<ruby contenteditable="false" data-al="${a[0]}"${off?` data-off="${off}"`:''} style="ruby-align:${a[2]}">${base}<rt style="font-size:${pt}pt${font?`;font-family:'${font}'`:''}${off?`;position:relative;bottom:${off}pt`:''}${a[0]==='right'?';text-align:right':''}">${esc(text)}</rt></ruby>`;};

/* dialog kecil di dalam editor */
function dialog(host,title,body,ok,clear){
  const d=document.createElement('div');d.className='chdlg';
  d.innerHTML=`<div class="chbox" role="dialog" aria-label="${title}"><h4>${title}<button data-no aria-label="Tutup">×</button></h4><div class="chb">${body}</div><div class="act">${clear?'<button data-clear>Hapus</button>':''}<button data-no>Batal</button><button data-ok>OK</button></div></div>`;
  const close=()=>d.remove();
  d.addEventListener('click',e=>{const t=e.target.closest('button');if(e.target===d||(t&&t.hasAttribute('data-no')))return close();
    if(t&&t.hasAttribute('data-ok')){ok(d);close();}else if(t&&t.hasAttribute('data-clear')){clear();close();}});
  d.addEventListener('keydown',e=>{e.stopPropagation();if(e.key==='Escape')close();else if(e.key==='Enter'&&e.target.tagName==='INPUT'){e.preventDefault();ok(d);close();}});
  host.appendChild(d);return d;
}

/* ---------- .docx (OOXML) ---------- */
const xq=s=>esc(s);
const wt=s=>`<w:t xml:space="preserve">${xq(s)}</w:t>`;
/* rPr: isi asli, dengan ukuran/posisi diganti */
const rpr=(pr,sz,pos)=>{let x=pr.replace(/^<w:rPr>|<\/w:rPr>$/g,'');
  if(sz)x=x.replace(/<w:sz(Cs)? [^>]*\/>/g,'');if(pos)x=x.replace(/<w:position [^>]*\/>/g,'');
  return `<w:rPr>${x}${pos?`<w:position w:val="${pos}"/>`:''}${sz?`<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`:''}</w:rPr>`;};
function rubyXML(pr,o){
  const hps=Math.max(8,Math.round(o.pt*2)),sz=o.sz||22;
  const lid=/[\u3040-\u30ff]/.test(o.text)?'ja-JP':/[\u3400-\u9fff]/.test(o.base)?'zh-CN':'id-ID';
  const al=(RAL.find(x=>x[0]===o.al)||RAL[2])[3];
  const f=o.font?`<w:rFonts w:ascii="${xq(o.font)}" w:hAnsi="${xq(o.font)}" w:eastAsia="${xq(o.font)}"/>`:'';
  const rtPr=rpr(pr,hps).replace(f?/<w:rFonts [^>]*\/>/g:/$^/,'').replace('<w:rPr>','<w:rPr>'+f);
  return `<w:r>${pr}<w:ruby><w:rubyPr><w:rubyAlign w:val="${al}"/><w:hps w:val="${hps}"/><w:hpsRaise w:val="${Math.max(0,sz-2+Math.round((o.off||0)*2))}"/><w:hpsBaseText w:val="${sz}"/><w:lid w:val="${lid}"/></w:rubyPr><w:rt><w:r>${rtPr}${wt(o.text)}</w:r></w:rt><w:rubyBase><w:r>${pr}${wt(o.base)}</w:r></w:rubyBase></w:ruby></w:r>`;
}
/* sama seperti Word: field EQ \o\ac(○,A) */
function encXML(pr,o){
  const sz=o.sz||22,big=o.mode==='enlarge';
  const symSz=big?Math.round(sz*1.5):sz,chSz=big?sz:Math.round(sz*.65);
  const f=t=>`<w:r>${pr}<w:fldChar w:fldCharType="${t}"/></w:r>`;
  const i=(t,p)=>`<w:r>${p||pr}<w:instrText xml:space="preserve">${xq(t)}</w:instrText></w:r>`;
  return f('begin')+i(' eq \\o\\ac(')+i(SYM[o.shape],rpr(pr,symSz,big?-4:0))+i(',')+
    i(o.ch,rpr(pr,chSz,big?0:Math.round(sz*.12)))+i(')')+f('end');
}
function parseEq(instr){
  const m=/^\s*eq\s+\\o(?:\\ac)?\s*\(\s*([○□△◇])\s*[,;]\s*([^)]+?)\s*\)\s*$/i.exec(instr||'');
  return m?{shape:Object.keys(SYM).find(k=>SYM[k]===m[1]),ch:m[2]}:null;
}
root.WordChar={STYLE,SYM,RAL,esc,encHTML,rubyHTML,dialog,rubyXML,encXML,parseEq};
})(typeof window!=='undefined'?window:globalThis);
