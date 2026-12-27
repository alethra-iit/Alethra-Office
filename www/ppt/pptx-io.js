/* Baca/tulis .pptx untuk editor PowerPoint.
   - write(data,PptxGenJS,JSZip): model slide -> berkas .pptx sungguhan (teks, bentuk, gambar, catatan, bagian, latar).
   - read(buf,JSZip): berkas .pptx -> model slide (placeholder, teks berformat, bentuk, garis, gambar, grup, catatan, bagian, latar).
   Mengekspos window.PptxIO. Model: lihat mk()/mkSlide() di ppt.js. Kanvas 1280x720 px = 13,333x7,5 inci (96 dpi). */
(function(root){
'use strict';
let W=1280;const H=720,EMU_PX=9525;
const NS_R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const SHAPE_OUT={rect:'rect',round:'roundRect',oval:'ellipse',tri:'triangle',rtri:'rtTriangle',diamond:'diamond',pent:'pentagon',hex:'hexagon',star:'star5',
  rarrow:'rightArrow',larrow:'leftArrow',uarrow:'upArrow',darrow:'downArrow',chevron:'chevron',plus:'mathPlus'};
const SHAPE_IN={rect:'rect',roundRect:'round',round1Rect:'round',round2SameRect:'round',round2DiagRect:'round',snip1Rect:'rect',snip2SameRect:'rect',snip2DiagRect:'rect',
  ellipse:'oval',triangle:'tri',rtTriangle:'rtri',diamond:'diamond',pentagon:'pent',hexagon:'hex',star5:'star',rightArrow:'rarrow',leftArrow:'larrow',upArrow:'uarrow',
  downArrow:'darrow',chevron:'chevron',mathPlus:'plus',plus:'plus',line:'line',straightConnector1:'line',flowChartProcess:'rect',flowChartAlternateProcess:'round',
  flowChartDecision:'diamond',flowChartTerminator:'round',homePlate:'chevron',textBox:'rect'};
const MIME={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',bmp:'image/bmp',svg:'image/svg+xml',webp:'image/webp'};
const esc=t=>String(t).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const num=(v,d)=>{const n=parseFloat(v);return isNaN(n)?d:n;};

/* ---------- warna ---------- */
const hex6=c=>{
  if(!c)return null;c=String(c).trim().toLowerCase();
  let m=/^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?\s*\)$/.exec(c);
  if(m){if(m[4]!==undefined&&+m[4]===0)return null;return[m[1],m[2],m[3]].map(x=>Math.min(255,+x).toString(16).padStart(2,'0')).join('').toUpperCase();}
  m=/^#([0-9a-f]{3})$/.exec(c);if(m)return m[1].split('').map(x=>x+x).join('').toUpperCase();
  m=/^#([0-9a-f]{6})$/.exec(c);if(m)return m[1].toUpperCase();
  return({black:'000000',white:'FFFFFF',red:'FF0000',blue:'0000FF',green:'008000',yellow:'FFFF00',gray:'808080',grey:'808080',orange:'FFA500',purple:'800080'})[c]||null;
};
const rgb=h=>[0,2,4].map(i=>parseInt(h.slice(i,i+2),16));
const toHex=a=>a.map(v=>Math.max(0,Math.min(255,Math.round(v))).toString(16).padStart(2,'0')).join('').toUpperCase();
function lumShift(h,mod,off){   // lumMod/lumOff pada HSL
  let [r,g,b]=rgb(h).map(v=>v/255);const mx=Math.max(r,g,b),mn=Math.min(r,g,b);let l=(mx+mn)/2,s=0,hh=0;
  if(mx!==mn){const d=mx-mn;s=l>.5?d/(2-mx-mn):d/(mx+mn);hh=mx===r?(g-b)/d+(g<b?6:0):mx===g?(b-r)/d+2:(r-g)/d+4;hh/=6;}
  l=Math.max(0,Math.min(1,l*mod+off));
  const f=(p,q,t)=>{if(t<0)t+=1;if(t>1)t-=1;return t<1/6?p+(q-p)*6*t:t<1/2?q:t<2/3?p+(q-p)*(2/3-t)*6:p;};
  if(!s)return toHex([l*255,l*255,l*255]);
  const q=l<.5?l*(1+s):l+s-l*s,p=2*l-q;return toHex([f(p,q,hh+1/3)*255,f(p,q,hh)*255,f(p,q,hh-1/3)*255]);
}

/* ======================================================================
   TULIS: model -> .pptx
   ====================================================================== */
function parseParas(html,o){
  const D={font:o.ts.font||'Calibri',size:+o.ts.size||18,color:hex6(o.ts.color)||'000000',align:o.ts.align||'left'};
  const box=document.createElement('div');box.innerHTML=html||'';
  const paras=[];let cur=null;
  const flush=()=>{if(cur&&cur.runs.length)paras.push(cur);cur=null;};
  const fmtOf=el=>{
    const t=el.tagName.toLowerCase(),f={},s=el.style||{};
    if(t==='b'||t==='strong')f.bold=1;if(t==='i'||t==='em')f.italic=1;if(t==='u')f.underline=1;if(t==='s'||t==='strike'||t==='del')f.strike=1;
    if(t==='sup')f.base=1;if(t==='sub')f.base=-1;if(t==='mark')f.hl='FFFF00';
    if(t==='a'&&/^https?:\/\//i.test(el.getAttribute('href')||''))f.link=el.getAttribute('href');
    if(t==='font'){if(el.getAttribute('face'))f.font=el.getAttribute('face');const c=hex6(el.getAttribute('color'));if(c)f.color=c;}
    if(s.fontWeight)f.bold=s.fontWeight==='bold'||+s.fontWeight>=600?1:0;
    if(s.fontStyle)f.italic=s.fontStyle==='italic'?1:0;
    const td=(s.textDecorationLine||s.textDecoration||'');if(/underline/.test(td))f.underline=1;if(/line-through/.test(td))f.strike=1;
    if(s.fontFamily)f.font=s.fontFamily.split(',')[0].replace(/["']/g,'').trim();
    if(s.fontSize){const m=/^([\d.]+)(pt|px)$/.exec(s.fontSize);if(m)f.size=m[2]==='pt'?+m[1]:+m[1]*.75;}
    if(s.color){const c=hex6(s.color);if(c)f.color=c;}
    if(s.letterSpacing){const m=/^(-?[\d.]+)px$/.exec(s.letterSpacing);if(m)f.spc=+m[1]*.75;}
    if(s.backgroundColor){const c=hex6(s.backgroundColor);if(c)f.hl=c;else if(s.backgroundColor==='transparent'||/,\s*0\)$/.test(s.backgroundColor))f.hl=null;}
    if(s.verticalAlign==='super')f.base=1;else if(s.verticalAlign==='sub')f.base=-1;
    if(s.textTransform)f.cap=s.textTransform==='uppercase'?'all':null;
    if(/small-caps/.test(s.fontVariantCaps||s.fontVariant||''))f.cap='small';
    return f;
  };
  const BLOCK=/^(div|p|li|h[1-6]|blockquote|pre)$/,LIST=/^(ul|ol)$/;
  function walk(node,fmt,pc){
    node.childNodes.forEach(n=>{
      if(n.nodeType===3){
        const t=n.data.replace(/\u00a0/g,' ').replace(/[\r\n]+/g,' ');if(!t)return;
        if(!cur)cur={runs:[],bul:pc.bul,lvl:pc.lvl,align:pc.align};cur.runs.push({t,f:fmt});return;}
      if(n.nodeType!==1)return;
      const tag=n.tagName.toLowerCase();
      if(tag==='br'){flush();return;}
      if(tag==='img'||tag==='script'||tag==='style')return;
      if(LIST.test(tag)){flush();walk(n,fmt,{bul:tag==='ul'?'b':'n',lvl:pc.ld||0,ld:(pc.ld||0)+1,align:pc.align});flush();return;}
      if(BLOCK.test(tag)){
        flush();const k=paras.length,al=(n.style&&n.style.textAlign)||n.getAttribute('align')||pc.align;
        const pc2=Object.assign({},pc,{align:al&&al!=='start'?al:pc.align});
        walk(n,Object.assign({},fmt,fmtOf(n)),pc2);flush();
        if(paras.length===k)paras.push({runs:[],bul:pc2.bul,lvl:pc2.lvl,align:pc2.align});
        return;}
      walk(n,Object.assign({},fmt,fmtOf(n)),pc);
    });
  }
  walk(box,{},{bul:null,lvl:0,ld:0,align:null});flush();
  return{D,paras};
}

function textItems(o){
  const {D,paras}=parseParas(o.html,o),lh=+o.ts.lh||1.1,items=[];
  const AL={left:'left',center:'center',right:'right',justify:'justify',start:'left',end:'right'};
  const list=paras.length?paras:[{runs:[],bul:null,lvl:0,align:null}];
  list.forEach(p=>{
    const po={align:AL[p.align||D.align]||'left',lineSpacingMultiple:lh};
    if(p.bul)po.indentLevel=Math.min(8,p.lvl||0);
    const runs=p.runs.length?p.runs:[{t:'',f:{}}];
    runs.forEach((r,i)=>{
      const f=r.f,op=Object.assign({},po,{fontFace:f.font||D.font,fontSize:Math.max(1,+(f.size||D.size).toFixed(1)),color:f.color||D.color,breakLine:i===runs.length-1});
      if(p.bul)op.bullet=p.bul==='n'?{type:'number'}:true;
      if(f.link)op.hyperlink={url:f.link};if(f.bold)op.bold=true;if(f.italic)op.italic=true;if(f.underline)op.underline={style:'sng'};if(f.strike)op.strike='sngStrike';if(f.spc)op.charSpacing=f.spc;
      if(f.hl)op.highlight=f.hl;if(f.base>0)op.superscript=true;else if(f.base<0)op.subscript=true;
      if(f.cap)op.lang='x-cap-'+f.cap;   // PptxGenJS tidak punya opsi huruf kapital: ditandai, diganti di fixup()
      items.push({text:r.t,options:op});
    });
  });
  return{items,D};
}

const hasText=h=>{const d=document.createElement('div');d.innerHTML=h||'';return!!d.textContent.trim();};
const inch=px=>px/96;

/* gaya tabel bawaan PowerPoint yang paling umum, dipakai bila berkas tidak menyertakan definisinya */
const MEDIUM2={'{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}':1,'{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}':2,'{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}':3,
  '{00A15C55-8517-42AA-B614-E9B94910E393}':4,'{7DF18680-E054-41AD-8BC1-D1AEF772440D}':5,'{93296810-A885-4BE3-A3E7-6D5998CD1D1A}':6};
const GRID='{5940675A-B579-460E-94D1-54222C63F5DA}',PLAIN='{2D5ABB26-0587-4C30-8999-92F81FD0307C}';
function builtinStyle(id){
  id=String(id).toUpperCase();
  if(!MEDIUM2[id]&&id!==GRID&&id!==PLAIN)return null;
  const clr=(n,t)=>`<a:schemeClr val="${n}">${t?`<a:tint val="${t}"/>`:''}</a:schemeClr>`,fill=c=>`<a:fill><a:solidFill>${c}</a:solidFill></a:fill>`;
  const ln=(side,c,w)=>`<a:${side}><a:ln w="${w||12700}"><a:solidFill>${c}</a:solidFill></a:ln></a:${side}>`;
  const bdr=(c,w)=>['left','right','top','bottom','insideH','insideV'].map(s=>ln(s,c,w)).join('');
  const part=(n,tx,b,f)=>`<a:${n}>${tx||''}<a:tcStyle><a:tcBdr>${b||''}</a:tcBdr>${f||''}</a:tcStyle></a:${n}>`;
  let body='';
  if(MEDIUM2[id]){const acc='accent'+MEDIUM2[id],head=`<a:tcTxStyle b="on">${clr('lt1')}</a:tcTxStyle>`;
    body=part('wholeTbl',`<a:tcTxStyle>${clr('dk1')}</a:tcTxStyle>`,bdr(clr('lt1')),fill(clr(acc,20000)))+
      part('band1H','','',fill(clr(acc,40000)))+part('band1V','','',fill(clr(acc,40000)))+
      part('lastCol',head,'',fill(clr(acc)))+part('firstCol',head,'',fill(clr(acc)))+
      part('lastRow',head,ln('top',clr('lt1'),38100),fill(clr(acc)))+part('firstRow',head,ln('bottom',clr('lt1'),38100),fill(clr(acc)));}
  else if(id===GRID)body=part('wholeTbl','',bdr(clr('dk1')));
  return `<a:tblStyle xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" styleId="${id}">${body}</a:tblStyle>`;
}

/* ---------- isian gradasi/pola/gambar ----------
   Model: gf={t:'g'|'p'|'i', base, ...}. base = nilai o.fill / s.bg saat dibuka; begitu pengguna mengganti warna, gf diabaikan. */
const clrXML=(h,a)=>`<a:srgbClr val="${hex6(h)||'000000'}">${a<1?`<a:alpha val="${Math.round(a*100000)}"/>`:''}</a:srgbClr>`;
function fillXML(gf,rid){
  if(gf.t==='g')return '<a:gradFill rotWithShape="1"><a:gsLst>'+gf.stops.map(s=>`<a:gs pos="${Math.round(s[0]*100000)}">${clrXML(s[1],s[2])}</a:gs>`).join('')+'</a:gsLst>'+
    (gf.path?`<a:path path="${gf.path}"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>`:`<a:lin ang="${Math.round(gf.ang*60000)}" scaled="0"/>`)+'</a:gradFill>';
  if(gf.t==='p')return `<a:pattFill prst="${gf.prst}"><a:fgClr>${clrXML(gf.fg,1)}</a:fgClr><a:bgClr>${clrXML(gf.bg,1)}</a:bgClr></a:pattFill>`;
  return `<a:blipFill rotWithShape="1"><a:blip r:embed="${rid}"/>${gf.tile?'<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>':'<a:stretch><a:fillRect/></a:stretch>'}</a:blipFill>`;
}
/* kira-kira tampilan pola */
const pattKind=p=>/^(pct|dot|sm|lg|shingle|sphere|weave|plaid|divot|trellis|wave|zigZag)/.test(p)&&!/Check|Grid|Confetti/.test(p)?'dot':/Cross|Grid|Check|Confetti|diagCross|openDmnd|solidDmnd/.test(p)?(/diag|Dmnd/i.test(p)?'x':'grid'):/UpDiag/i.test(p)?'up':/DnDiag/i.test(p)?'dn':/Vert|vert/.test(p)?'v':'h';
const PATT={h:'M0 4H8',v:'M4 0V8',up:'M0 8L8 0M-2 2L2 -2M6 10L10 6',dn:'M0 0L8 8M6 -2L10 2M-2 6L2 10',grid:'M0 4H8M4 0V8',x:'M0 0L8 8M0 8L8 0',dot:'M3 4h2'};
const alphaClr=(h,a)=>a<1?`rgba(${rgb(hex6(h)).join(',')},${a})`:h;
function cssFill(gf){
  if(gf.t==='g'){const st=gf.stops.map(s=>alphaClr(s[1],s[2])+' '+Math.round(s[0]*100)+'%').join(',');
    return gf.path?`radial-gradient(circle,${st})`:`linear-gradient(${Math.round(gf.ang+90)}deg,${st})`;}
  if(gf.t==='i')return gf.tile?`url(${gf.src}) repeat`:`url(${gf.src}) center / 100% 100% no-repeat`;
  const k=pattKind(gf.prst),deg={h:0,v:90,up:135,dn:45,grid:0,x:45,dot:45}[k];
  return `repeating-linear-gradient(${deg}deg,${gf.bg} 0 5px,${gf.fg} 5px 7px)`;
}
let defN=0;
function svgFill(gf){   // -> {defs, paint}
  const id='gf'+(++defN);let d='';
  if(gf.t==='g'){const st=gf.stops.map(s=>`<stop offset="${s[0]}" stop-color="${s[1]}" stop-opacity="${s[2]}"/>`).join('');
    if(gf.path)d=`<radialGradient id="${id}" cx=".5" cy=".5" r=".707">${st}</radialGradient>`;
    else{const a=gf.ang*Math.PI/180,x=Math.cos(a)/2,y=Math.sin(a)/2;d=`<linearGradient id="${id}" x1="${.5-x}" y1="${.5-y}" x2="${.5+x}" y2="${.5+y}">${st}</linearGradient>`;}}
  else if(gf.t==='p')d=`<pattern id="${id}" width="8" height="8" patternUnits="userSpaceOnUse"><rect width="8" height="8" fill="${gf.bg}"/><path d="${PATT[pattKind(gf.prst)]}" stroke="${gf.fg}" stroke-width="1.5" fill="none"/></pattern>`;
  else d=`<pattern id="${id}" width="1" height="1" patternContentUnits="objectBoundingBox"><image href="${gf.src}" width="1" height="1" preserveAspectRatio="none"/></pattern>`;
  return{defs:'<defs>'+d+'</defs>',paint:'url(#'+id+')'};
}
/* ---------- bentuk khusus: hanya untuk tampilan; XML asli disimpan apa adanya ---------- */
const poly=s=>({d:'M'+s+'Z',w:100,h:100});
const OVAL='M50 0C77.6 0 100 22.4 100 50C100 77.6 77.6 100 50 100C22.4 100 0 77.6 0 50C0 22.4 22.4 0 50 0Z';
const PRE={
  parallelogram:poly('25 0L100 0L75 100L0 100'),trapezoid:poly('25 0L75 0L100 100L0 100'),heptagon:poly('50 0L90 20L100 63L72 100L28 100L0 63L10 20'),
  octagon:poly('29 0L71 0L100 29L100 71L71 100L29 100L0 71L0 29'),plaque:{d:'M15 0H85Q85 15 100 15V85Q85 85 85 100H15Q15 85 0 85V15Q15 15 15 0Z',w:100,h:100},
  star4:poly('50 0L62 38L100 50L62 62L50 100L38 62L0 50L38 38'),star6:poly('50 0L65 25L100 25L80 50L100 75L65 75L50 100L35 75L0 75L20 50L0 25L35 25'),
  wedgeRectCallout:poly('0 0L100 0L100 100L42 100L29 125L17 100L0 100'),wedgeRoundRectCallout:poly('0 0L100 0L100 100L42 100L29 125L17 100L0 100'),
  cloud:{d:'M20 80C0 85-5 55 12 48C0 25 25 8 40 20C48 -4 80 0 80 22C100 15 112 48 92 58C108 80 80 100 65 85C55 105 25 102 20 80Z',w:100,h:100},
  flowChartDocument:{d:'M0 0H100V85C75 65 45 115 0 92Z',w:100,h:100},flowChartPreparation:poly('20 0L80 0L100 50L80 100L20 100L0 50'),flowChartInputOutput:poly('20 0L100 0L80 100L0 100'),flowChartConnector:{d:OVAL,w:100,h:100},
  can:{d:'M0 12C0 -4 100 -4 100 12V88C100 104 0 104 0 88ZM0 12C0 28 100 28 100 12',w:100,h:100},
  notchedRightArrow:poly('0 25L60 25L60 0L100 50L60 100L60 75L0 75L15 50'),leftRightArrow:poly('0 50L25 0L25 25L75 25L75 0L100 50L75 100L75 75L25 75L25 100'),
  leftBrace:{d:'M100 0C50 0 50 8 50 20V35C50 45 40 50 0 50C40 50 50 55 50 65V80C50 92 50 100 100 100',w:100,h:100,fill:0},
  rightBrace:{d:'M0 0C50 0 50 8 50 20V35C50 45 60 50 100 50C60 50 50 55 50 65V80C50 92 50 100 0 100',w:100,h:100,fill:0},
  leftBracket:{d:'M100 0C0 0 0 0 0 20V80C0 100 0 100 100 100',w:100,h:100,fill:0},rightBracket:{d:'M0 0C100 0 100 0 100 20V80C100 100 100 100 0 100',w:100,h:100,fill:0}
};
function custPaths(cg,W0,H0){   // a:custGeom berkoordinat angka -> path SVG; null bila memakai rumus
  const out=[],els=e=>[...e.children];
  for(const p of cg.getElementsByTagNameNS('*','path')){
    const w=+p.getAttribute('w')||W0,h=+p.getAttribute('h')||H0;let d='',x=0,y=0,bad=false;
    const n=v=>{const r=Number(v);if(!isFinite(r))bad=true;return r;};
    for(const c of els(p)){
      const pts=els(c).map(q=>[n(q.getAttribute('x')),n(q.getAttribute('y'))]),L={moveTo:'M',lnTo:'L',cubicBezTo:'C',quadBezTo:'Q'}[c.localName];
      if(L){d+=L+pts.map(q=>q.join(' ')).join(' ');if(pts.length)[x,y]=pts[pts.length-1];}
      else if(c.localName==='close')d+='Z';
      else if(c.localName==='arcTo'){
        const rx=n(c.getAttribute('wR')),ry=n(c.getAttribute('hR')),st=n(c.getAttribute('stAng'))/60000*Math.PI/180,sw=n(c.getAttribute('swAng'))/60000*Math.PI/180;
        const par=a=>Math.atan2(rx*Math.sin(a),ry*Math.cos(a)),cx=x-rx*Math.cos(par(st)),cy=y-ry*Math.sin(par(st));
        for(let k=1;k<=4;k++){const t=par(st+sw*k/4);x=cx+rx*Math.cos(t);y=cy+ry*Math.sin(t);d+=`A${rx} ${ry} 0 0 ${sw>0?1:0} ${x} ${y}`;}
      }
    }
    if(bad||!d)return null;
    out.push({d,w,h,fill:p.getAttribute('fill')==='none'?0:1,stroke:p.getAttribute('stroke')==='0'||p.getAttribute('stroke')==='false'?0:1});
  }
  return out.length?out:null;
}

/* ---------- animasi ----------
   o.an = {t,o,x,start,dur,delay} (sama dengan tab ANIMASI). s.tm = XML p:timing asli + tanda keadaan saat dibuka:
   selama animasi tidak diubah, XML asli ditulis kembali (efek penekanan, jalur gerak, per paragraf tetap utuh). */
const AN_IN={1:'appear',10:'fade',2:'fly',42:'float',47:'float',16:'split',22:'wipe',6:'shape',8:'shape',21:'wheel',14:'bars',31:'grow',23:'grow',53:'grow'};
const AN_ID={appear:1,fade:10,fly:2,float:42,split:16,wipe:22,shape:6,wheel:21,bars:14,grow:31};
const DIRS={b:4,l:8,t:1,r:2};
const WIPE={b:'down',l:'left',t:'up',r:'right'};
function anSub(t,o){
  if(t==='fly'||t==='wipe')return DIRS[o]||4;if(t==='split')return o==='h'?42:37;if(t==='bars')return o==='v'?5:10;
  if(t==='shape')return 16;if(t==='wheel')return 1;return 0;
}
function anDir(t,id,sub){
  if(t==='fly'||t==='wipe')return Object.keys(DIRS).find(k=>DIRS[k]===sub)||'b';if(t==='float')return id===47?'d':'u';
  if(t==='split')return sub===42||sub===26?'h':'v';if(t==='shape')return id===8?'d':'c';if(t==='bars')return sub===5?'v':'h';return '';
}
const paraCount=o=>parseParas(o.html,Object.assign({},o,{ts:o.ts||{}})).paras.length;
/* daftar objek beranimasi menurut urutan main: s.ao (id editor) atau s.order (id asli, sebelum dipasang di editor) */
function anOrder(s){
  const have=s.objs.filter(o=>!o.media&&o.an&&o.an.t&&o.an.t!=='none');
  const ord=(s.ao||s.order||[]).map(k=>have.find(o=>(s.ao?o.id:o.sid)===k)).filter(Boolean);
  return[...ord,...have.filter(o=>!ord.includes(o))];
}
/* tanda keadaan: daftar animasi berurutan + keberadaan (dan jumlah paragraf) semua target XML asli */
function anSig(s,targets,para){
  return JSON.stringify([anOrder(s).map(o=>[String(o.sid),o.an.t,o.an.o||'',o.an.x?1:0,o.an.start,+o.an.dur,+o.an.delay||0]),
    targets.map(t=>{const m=s.objs.filter(o=>String(o.sid)===t);return[m.length,para.includes(t)&&m[0]?paraCount(m[0]):0];})]);
}
function timingXML(items,sps){   // items: [{spid,an}] berurutan
  let id=2;const cTn=()=>++id;
  const tgt=s=>`<p:tgtEl><p:spTgt spid="${s}"/></p:tgtEl>`;
  const beh=(s,dur,attr)=>`<p:cBhvr><p:cTn id="${cTn()}" dur="${dur}" fill="hold"/>${tgt(s)}${attr?`<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst>`:''}</p:cBhvr>`;
  const vis=(s,v,at)=>`<p:set><p:cBhvr><p:cTn id="${cTn()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${at}"/></p:stCondLst></p:cTn>${tgt(s)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${v}"/></p:to></p:set>`;
  const eff=(s,D,out,filter)=>`<p:animEffect transition="${out?'out':'in'}" filter="${filter}">${beh(s,D)}</p:animEffect>`;
  const prop=(s,D,attr,a,b)=>`<p:anim calcmode="lin" valueType="num">${beh(s,D,attr)}<p:tavLst><p:tav tm="0"><p:val><p:strVal val="${a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${b}"/></p:val></p:tav></p:tavLst></p:anim>`;
  const effect=(it,node)=>{
    const a=it.an,s=it.spid,D=Math.round((+a.dur>0?+a.dur:.5)*1000),out=!!a.x,t=AN_ID[a.t]?a.t:'fade',d=a.o||'';
    const me=cTn();let body='';
    const move=(attr,off,base)=>prop(s,D,attr,out?base:off,out?off:base);
    if(t==='fade')body=eff(s,D,out,'fade');
    else if(t==='wipe')body=eff(s,D,out,`wipe(${WIPE[d]||'down'})`);
    else if(t==='split')body=eff(s,D,out,`barn(${out?'in':'out'}${d==='h'?'Horizontal':'Vertical'})`);
    else if(t==='shape')body=eff(s,D,out,`${d==='d'?'diamond':'circle'}(${out?'out':'in'})`);
    else if(t==='wheel')body=eff(s,D,out,'wheel(1)');
    else if(t==='bars')body=eff(s,D,out,`randombar(${d==='v'?'vertical':'horizontal'})`);
    else if(t==='fly'){const off={b:['#ppt_x','1+#ppt_h/2'],t:['#ppt_x','0-#ppt_h/2'],l:['0-#ppt_w/2','#ppt_y'],r:['1+#ppt_w/2','#ppt_y']}[d||'b'];
      body=move('ppt_x',off[0],'#ppt_x')+move('ppt_y',off[1],'#ppt_y');}
    else if(t==='float')body=eff(s,D,out,'fade')+move('ppt_x','#ppt_x','#ppt_x')+move('ppt_y',d==='d'?'#ppt_y-.1':'#ppt_y+.1','#ppt_y');
    else if(t==='grow')body=move('ppt_w','0','#ppt_w')+move('ppt_h','0','#ppt_h')+eff(s,D,out,'fade');
    const inner=(out?'':vis(s,'visible',0))+body+(out?vis(s,'hidden',t==='appear'?0:D-1):'');
    return `<p:par><p:cTn id="${me}" presetID="${t==='shape'&&d==='d'?8:t==='float'&&d==='d'?47:AN_ID[t]}" presetClass="${out?'exit':'entr'}" presetSubtype="${anSub(t,d)}" fill="hold"${sps.has(s)?' grpId="0"':''} nodeType="${node}">`+
      `<p:stCondLst><p:cond delay="${Math.round((+a.delay||0)*1000)}"/></p:stCondLst><p:childTnLst>${inner}</p:childTnLst></p:cTn></p:par>`;
  };
  /* langkah (klik) -> kelompok "setelah sebelumnya" -> efek */
  const steps=[];let st=null,end=0;
  items.forEach(it=>{const a=it.an,len=((+a.dur>0?+a.dur:.5)+(+a.delay||0))*1000;
    if(!st||a.start==='click'){st={click:a.start==='click',groups:[]};steps.push(st);end=0;}
    if(!st.groups.length||a.start==='after'){st.groups.push({at:Math.round(end),list:[]});}
    const g=st.groups[st.groups.length-1];g.list.push(it);end=Math.max(end,g.at+len);});
  const wait=d=>`<p:stCondLst><p:cond delay="${d}"/></p:stCondLst>`;
  const body=steps.map((s,i)=>{const me=cTn();
    const start=s.click?wait('indefinite'):`<p:stCondLst><p:cond delay="indefinite"/>${i===0?'<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>':''}</p:stCondLst>`;
    const groups=s.groups.map((g,k)=>{const gid=cTn();
      return `<p:par><p:cTn id="${gid}" fill="hold">${wait(g.at)}<p:childTnLst>`+g.list.map((it,j)=>effect(it,j?'withEffect':k?'afterEffect':s.click?'clickEffect':'afterEffect')).join('')+'</p:childTnLst></p:cTn></p:par>';}).join('');
    return `<p:par><p:cTn id="${me}" fill="hold">${start}<p:childTnLst>${groups}</p:childTnLst></p:cTn></p:par>`;}).join('');
  const bld=[...new Set(items.map(i=>i.spid))].filter(s=>sps.has(s)).map(s=>`<p:bldP spid="${s}" grpId="0" animBg="1"/>`).join('');
  const nav=e=>`<p:cond evt="${e}" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>`;
  return '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek">'+
    `<p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${body}</p:childTnLst></p:cTn><p:prevCondLst>${nav('onPrev')}</p:prevCondLst><p:nextCondLst>${nav('onNext')}</p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>`+
    (bld?`<p:bldLst>${bld}</p:bldLst>`:'')+'</p:timing>';
}
/* dijalankan setelah PptxGenJS: beri id unik, cocokkan penanda zzan-N, sisipkan p:timing */
function applyAnim(x,plan){
  let n=1;const ids={};
  x=x.replace(/<p:cNvPr id="\d+" name="([^"]*)"/g,(m,name)=>{const id=n++,k=/ zzan-(\d+)$/.exec(name);if(k){ids[k[1]]=id;name=name.slice(0,k.index);}return `<p:cNvPr id="${id}" name="${name}"`;});
  if(!plan)return x;
  let xml;
  if(plan.raw){const map={};plan.raw.map.forEach(([sid,i])=>map[sid]=ids[i]);
    if(plan.raw.map.every(([sid])=>map[sid]))xml=plan.raw.xml.replace(/\bspid="(\d+)"/g,(m,a)=>`spid="${map[a]||a}"`);}
  if(!xml){
    const items=plan.items.filter(i=>ids[i.i]).map(i=>({spid:ids[i.i],an:i.an}));if(!items.length)return x;
    const sps=new Set();(x.match(/<p:sp>[\s\S]*?<\/p:sp>/g)||[]).forEach(sp=>{const m=/<p:cNvPr id="(\d+)"/.exec(sp);if(m&&/<p:txBody>/.test(sp))sps.add(+m[1]);});
    xml=timingXML(items,sps);
  }
  return x.replace(/<\/p:sld>\s*$/,()=>xml+'</p:sld>');
}

/* sel tabel: gaya sel + isi (paragraf, baris baru, format per huruf) */
function cellOut(c,o){
  const st=c.style,color=hex6(st.color)||hex6(o.ts.color)||'000000';
  const bold=st.fontWeight==='bold'||+st.fontWeight>=600;
  const{items}=textItems({html:c.innerHTML,ts:Object.assign({},o.ts,{color:'#'+color,align:st.textAlign||o.ts.align})});
  if(bold)items.forEach(i=>i.options.bold=true);
  items[items.length-1].options.breakLine=false;
  /* sel kosong tanpa run kehilangan warna/tebal: simpan lewat satu spasi (pembaca mengembalikannya jadi kosong) */
  if(items.length===1&&!items[0].text&&(bold||color!=='000000'))items[0].text=' ';
  const side=k=>{const w=st['border'+k+'Width'],s=st['border'+k+'Style'];
    if(s==='none'||(w!==''&&parseFloat(w)===0))return{type:'none'};
    return{type:/dashed|dotted/.test(s)?'dash':'solid',pt:w?parseFloat(w)||1:1,color:hex6(st['border'+k+'Color'])||'FFFFFF'};};
  const op={fontFace:o.ts.font||'Calibri',fontSize:+o.ts.size||18,color,bold,
    valign:{middle:'middle',bottom:'bottom'}[st.verticalAlign]||'top',
    border:['Top','Right','Bottom','Left'].map(side)};
  if(c.colSpan>1)op.colspan=c.colSpan;if(c.rowSpan>1)op.rowspan=c.rowSpan;
  const bg=hex6(st.backgroundColor||st.background);if(bg)op.fill={color:bg};
  return{text:items,options:op};
}

async function write(data,PptxGenJS,JSZip,type){
  const px=new PptxGenJS();W=(data.slides.find(s=>s.cw)||{}).cw||1280;px.defineLayout({name:'DECK',width:W/96,height:H/96});px.layout='DECK';px.title=(data.name||'Presentasi').replace(/\.pptx$/i,'');
  const slides=data.slides,secs=slides.some(s=>s.sec!=null);
  const secOf=[];
  if(secs){const first=slides[0].sec!=null?slides[0].sec:'Bagian Default';let cur=first;
    slides.forEach((s,i)=>{if(i===0||s.sec!=null){cur=s.sec!=null?s.sec:first;px.addSection({title:cur});}secOf[i]=cur;});}
  const cols=[];                                   // per slide: daftar [indeks p:sp -> jumlah kolom]
  const geoms=[],fills=[],plans=[];let nfill=0;
  const mark=(si,gf)=>{const c='FE'+(0xD000+(++nfill)).toString(16).toUpperCase();(fills[si]=fills[si]||[]).push({c,gf});return c;};
  let nph=0;
  slides.forEach((s,si)=>{
    const sl=secs?px.addSlide({sectionTitle:secOf[si]}):px.addSlide(),spCols=[];let spIdx=0;
    if(s.bgf&&s.bgf.base===s.bg)sl.background={color:mark(si,s.bgf)};
    else if(s.bg){const c=hex6(s.bg);if(c)sl.background={color:c};}
    /* rencana animasi slide ini; tag(o) = penanda nama agar id bentuk hasil bisa ditemukan */
    const anims=anOrder(s);
    const raw=s.tm&&anSig(s,s.tm.targets,s.tm.para)===s.tm.sig?s.tm:null;
    const need=new Set(anims);if(raw)raw.targets.forEach(t=>s.objs.filter(o=>String(o.sid)===t).forEach(o=>need.add(o)));
    const tagOf=o=>need.has(o)?' zzan-'+s.objs.indexOf(o):'';
    if(anims.length||raw)plans[si]={items:anims.map(o=>({i:s.objs.indexOf(o),an:o.an})),
      raw:raw&&{xml:raw.xml,map:raw.targets.map(t=>[t,s.objs.findIndex(o=>String(o.sid)===t)])}};
    s.objs.forEach(o=>{
      const tag=tagOf(o),named=n=>tag?(n||'Objek')+tag:n;
      const line=o.shape==='line'||o.shape==='arrow',rot=o.rot||0,common={rotate:rot||undefined,flipH:o.fh?true:undefined,flipV:o.fv?true:undefined};
      if(o.media)return;
      if(/<table/i.test(o.html||'')){                       // tabel (sisipan dari menu SISIPKAN)
        const d=document.createElement('div');d.innerHTML=o.html;const tb=d.querySelector('table');
        if(tb&&tb.rows.length){
          const rows=[...tb.rows].map(r=>[...r.cells].map(c=>cellOut(c,o)));
          /* lebar kisi: sel gabungan memakai beberapa kolom/baris */
          const used=[];let nc=0;
          [...tb.rows].forEach((r,i)=>{used[i]=used[i]||[];let j=0;[...r.cells].forEach(c=>{while(used[i][j])j++;
            for(let a=0;a<c.rowSpan;a++){used[i+a]=used[i+a]||[];for(let b=0;b<c.colSpan;b++)used[i+a][j+b]=1;}j+=c.colSpan;nc=Math.max(nc,j);});});
          rows.forEach((r,i)=>{for(let j=0;j<nc;j++)if(!used[i][j])r.push({text:'',options:{}});});
          /* ukuran kolom/baris: pakai proporsi tersimpan bila lengkap, jika tidak bagi rata */
          const share=(list,n,total)=>{const v=list.map(e=>parseFloat(e.style[total.k])||0),s=v.reduce((a,b)=>a+b,0);
            return v.length===n&&v.every(x=>x>0)?v.map(x=>total.v*x/s):Array(n).fill(total.v/n);};
          sl.addTable(rows,{objectName:named(),x:inch(o.x),y:inch(o.y),w:inch(o.w),h:inch(o.h),colW:share([...tb.querySelectorAll('col')],nc,{k:'width',v:inch(o.w)}),rowH:share([...tb.rows],rows.length,{k:'height',v:inch(o.h)})});}
        return;}
      if(o.img){
        if(!/^data:/.test(o.img))return;                    // gambar dari URL (tanpa data) dilewati
        sl.addImage(Object.assign({objectName:named(),data:o.img.replace(/^data:/,''),x:inch(o.x),y:inch(o.y),w:inch(o.w),h:inch(o.h),transparency:(o.op!=null&&o.op<100)?100-o.op:undefined},common));return;}
      if(line){
        const st=hex6(o.stroke)||'5B9BD5',lo={color:st,width:+o.sw||2.25};
        if(o.shape==='arrow')lo.endArrowType='triangle';if(o.dash)lo.dashType=o.dash==='2 4'?'sysDot':'dash';
        sl.addShape('line',Object.assign({objectName:named(),x:inch(o.x),y:inch(o.y+o.h/2),w:inch(o.w),h:0,line:lo},common));spIdx++;return;}
      const ph=o.k==='ph',boxy=!!(o.fill||o.stroke||o.k==='sh');
      let name;if(ph){nph++;name=(o.role==='title'?'Title ':o.role==='sub'?'Subtitle ':'Content Placeholder ')+nph;}
      const {items}=textItems(o);
      const opts=Object.assign({x:inch(o.x),y:inch(o.y),w:inch(o.w),h:inch(o.h),margin:[7.2,7.2,3.6,3.6],
        valign:{t:'top',m:'middle',b:'bottom'}[o.anchor]||'top',wrap:true},common);
      if(named(name))opts.objectName=named(name);
      if(boxy){opts.shape=SHAPE_OUT[o.shape]||'rect';
        if(o.gf&&o.gf.base===o.fill)opts.fill={color:mark(si,o.gf)};
        else if(o.fill)opts.fill={color:hex6(o.fill)||'FFFFFF',transparency:(o.fop!=null&&o.fop<100)?100-o.fop:undefined};
        opts.line=o.stroke?{color:hex6(o.stroke)||'000000',width:+o.sw||1,dashType:o.dash?(o.dash==='2 4'?'sysDot':'dash'):'solid'}:{type:'none'};}
      else if(ph)opts.line={type:'none'};
      else opts.isTextBox=true;
      if(o.vert&&o.vert!=='h')opts.vert={v90:'vert',v270:'vert270',st:'wordArtVert'}[o.vert];
      if(o.fx==='shadow')opts.shadow={type:'outer',blur:4,offset:3,angle:45,color:'000000',opacity:.45};
      if(!hasText(o.html)&&!ph&&!boxy)return;
      sl.addText(items,opts);
      if(o.shape==='custom'&&o.geom)(geoms[si]=geoms[si]||[])[spIdx]=o.geom.xml;
      if(o.cols>1)spCols[spIdx]=o.cols;
      spIdx++;
    });
    if(s.notes){const d=document.createElement('div');d.innerHTML=String(s.notes).replace(/<\/(div|p|li)>|<br\s*\/?>/gi,'\n');sl.addNotes(d.textContent.replace(/\n+$/,''));}
    cols.push(spCols);
  });
  const buf=await px.write({outputType:'uint8array'});
  return fixup(buf,cols,JSZip,type,slides.map(s=>s.tr),slides.map(s=>!!s.hid),geoms,fills,plans);
}

/* perbaikan paska-proses: pptxgenjs menulis <a:pPr> sebelum tiap run (tidak valid) + kolom teks */
function trXML(t){
  if(!t)return'';const adv=(t.click===0?' advClick="0"':'')+(t.afterOn?' advTm="'+Math.round((+t.after||0)*1000)+'"':'');
  const spd=t.dur<=.75?'fast':t.dur<=1.5?'med':'slow',d=t.o||'';
  const M={cut:'<p:cut/>',fade:'<p:fade'+(d==='k'?' thruBlk="1"':'')+'/>',push:'<p:push dir="'+(d||'l')+'"/>',wipe:'<p:wipe dir="'+(d||'l')+'"/>',
    split:'<p:split orient="'+(/^h/.test(d)?'horz':'vert')+'" dir="'+(/i$/.test(d)?'in':'out')+'"/>',reveal:'<p:pull dir="'+(d||'l')+'"/>',uncover:'<p:pull dir="'+(d||'l')+'"/>',
    bars:'<p:randomBar dir="'+(d==='h'?'horz':'vert')+'"/>',shape:d==='d'?'<p:diamond/>':'<p:circle/>',cover:'<p:cover dir="'+(d||'l')+'"/>',
    flash:'<p:fade thruBlk="1"/>',fall:'<p:cover dir="d"/>',zoom:'<p:zoom dir="'+(d==='o'?'out':'in')+'"/>'};
  const c=M[t.t]||'';if(!c&&!adv)return'';
  return '<p:transition spd="'+spd+'"'+adv+'>'+c+'</p:transition>';
}
async function fixup(buf,cols,JSZip,type,trs,hids,geoms,fills,plans){
  const z=await JSZip.loadAsync(buf);
  for(let i=0;i<cols.length;i++){
    const p='ppt/slides/slide'+(i+1)+'.xml',f=z.file(p);if(!f)continue;
    let x=await f.async('string'),k=0;
    x=x.replace(/<p:sp>[\s\S]*?<\/p:sp>/g,sp=>{const c=cols[i][k++];return c?sp.replace(/<a:bodyPr /,'<a:bodyPr numCol="'+c+'" spcCol="228600" '):sp;});
    if(geoms[i]){let g=0;x=x.replace(/<p:sp>[\s\S]*?<\/p:sp>/g,sp=>{const xml=geoms[i][g++];return xml?sp.replace(/<a:prstGeom\b[^>]*?(?:\/>|>[\s\S]*?<\/a:prstGeom>)/,()=>xml):sp;});}
    for(const [n,m] of (fills[i]||[]).entries()){
      let rid='';
      if(m.gf.t==='i'){
        const d=/^data:image\/([a-z+]+);base64,(.*)$/.exec(m.gf.src);if(!d)continue;
        const ext={jpeg:'jpg','svg+xml':'svg'}[d[1]]||d[1],name=`fill-${i+1}-${n}.${ext}`,rp=`ppt/slides/_rels/slide${i+1}.xml.rels`;rid='rIdFill'+n;
        z.file('ppt/media/'+name,d[2],{base64:true});
        z.file(rp,(await z.file(rp).async('string')).replace('</Relationships>',`<Relationship Id="${rid}" Type="${NS_R}/image" Target="../media/${name}"/></Relationships>`));
        const ct=await z.file('[Content_Types].xml').async('string');
        if(!ct.includes(`Extension="${ext}"`))z.file('[Content_Types].xml',ct.replace('<Default ',`<Default Extension="${ext}" ContentType="image/${d[1]}"/><Default `));
      }
      x=x.replace(new RegExp(`<a:solidFill><a:srgbClr val="${m.c}"(?:/>|>(?:(?!</a:srgbClr>).)*</a:srgbClr>)</a:solidFill>`),()=>fillXML(m.gf,rid));
    }
    x=x.replace(/<a:p>[\s\S]*?<\/a:p>/g,para=>{let seen=false;return para.replace(/<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g,m=>seen?'':(seen=true,m));});
    if(hids&&hids[i])x=x.replace(/<p:sld\b([^>]*)>/,(m,a)=>/\sshow=/.test(a)?m:'<p:sld'+a+' show="0">');
    const tx=trXML(trs&&trs[i]);if(tx)x=x.replace(/<\/p:sld>\s*$/,tx+'</p:sld>');
    x=applyAnim(x,plans[i]);
    x=x.replace(/lang="x-cap-(all|small)"(?: altLang="en-US")?/g,'lang="en-US" cap="$1"');
    z.file(p,x);
  }
  /* catatan pembicara: pptxgenjs menaruh semua baris dalam satu <a:t>; pecah jadi paragraf sungguhan */
  for(const n of Object.keys(z.files).filter(n=>/^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(n))){
    const x=(await z.file(n).async('string')).replace(/<a:p><a:r>(<a:rPr[^>]*\/>)<a:t>([^<]*[\r\n][^<]*)<\/a:t><\/a:r>(?:<a:endParaRPr[^>]*\/>)?<\/a:p>/,
      (m,rpr,t)=>t.split(/\r?\n/).map(l=>'<a:p><a:r>'+rpr+'<a:t>'+l+'</a:t></a:r></a:p>').join(''));
    z.file(n,x);}
  const seen=new Map(),same=[];
  for(const n of Object.keys(z.files).filter(n=>/^ppt\/media\/./.test(n))){
    const k=n.split('.').pop()+':'+await z.file(n).async('base64');if(seen.has(k))same.push([n,seen.get(k)]);else seen.set(k,n);}
  if(same.length){
    for(const r of Object.keys(z.files).filter(n=>/\.rels$/.test(n))){
      let x=await z.file(r).async('string');same.forEach(([a,b])=>{x=x.split('../media/'+a.slice(10)+'"').join('../media/'+b.slice(10)+'"');});z.file(r,x);}
    same.forEach(([a])=>z.remove(a));
    let ct=await z.file('[Content_Types].xml').async('string');
    same.forEach(([a])=>{ct=ct.replace(new RegExp('<Override PartName="/'+a.replace(/\./g,'\\.')+'"[^>]*/>'),'');});z.file('[Content_Types].xml',ct);
  }
  return z.generateAsync({type:type||'blob',mimeType:'application/vnd.openxmlformats-officedocument.presentationml.presentation',compression:'DEFLATE'});
}

/* ======================================================================
   BACA: .pptx -> model
   ====================================================================== */
async function read(buf,JSZip,onProgress){
  const zip=await JSZip.loadAsync(buf),DP=new DOMParser(),warn={chart:0,media:0,other:0,anim:0,smart:0};
  const cache={};
  const parse=async p=>{if(p in cache)return cache[p];const f=zip.file(p);let d=null;
    if(f){d=DP.parseFromString(await f.async('string'),'application/xml');if(d.getElementsByTagName('parsererror').length)d=null;}return cache[p]=d;};
  const kids=(e,n)=>e?[...e.childNodes].filter(c=>c.nodeType===1&&c.localName===n):[];
  const kid=(e,n)=>kids(e,n)[0]||null;
  const path=(e,...ns)=>ns.reduce((x,n)=>x&&kid(x,n),e);
  const at=(e,n)=>e?e.getAttribute(n):null;
  const resolve=(base,t)=>{if(t[0]==='/')return t.slice(1);const parts=base.split('/').slice(0,-1);t.split('/').forEach(s=>{if(s==='..')parts.pop();else if(s&&s!=='.')parts.push(s);});return parts.join('/');};
  const relsOf=async part=>{const i=part.lastIndexOf('/'),rp=part.slice(0,i+1)+'_rels/'+part.slice(i+1)+'.rels',d=await parse(rp),m={};
    if(d)[...d.getElementsByTagName('Relationship')].forEach(r=>{m[r.getAttribute('Id')]={type:r.getAttribute('Type')||'',target:resolve(part,r.getAttribute('Target')||'')};});return m;};
  const rid=(e,n)=>e&&(e.getAttributeNS(NS_R,n)||e.getAttribute('r:'+n));

  const styleDoc=await parse('ppt/tableStyles.xml');
  const tableStyle=id=>{
    const own=styleDoc&&[...styleDoc.getElementsByTagNameNS('*','tblStyle')].find(e=>e.getAttribute('styleId')===id);
    if(own&&own.childElementCount)return own;
    const x=builtinStyle(id);return x?DP.parseFromString(x,'application/xml').documentElement:null;
  };
  const pres=await parse('ppt/presentation.xml');if(!pres)throw new Error('presentation.xml tidak ditemukan — bukan berkas .pptx yang valid');
  const prels=await relsOf('ppt/presentation.xml');
  const sz=path(pres.documentElement,'sldSz'),cx0=num(at(sz,'cx'),12192000),cy0=num(at(sz,'cy'),6858000);
  W=Math.round(H*cx0/cy0);   // kanvas mengikuti rasio berkas
  const K=Math.min(W/cx0,H/cy0),offX=(W-cx0*K)/2,offY=(H-cy0*K)/2,FS=K*EMU_PX;   // FS: skala ukuran font
  const defTextStyle=path(pres.documentElement,'defaultTextStyle');

  /* tema + peta warna dari master pertama yang dipakai */
  const themes={};
  async function themeOf(master){
    const mr=await relsOf(master),t=Object.values(mr).find(r=>/\/theme$/.test(r.type));if(!t)return{clr:{},major:'Calibri Light',minor:'Calibri'};
    if(themes[t.target])return themes[t.target];
    const d=await parse(t.target),th={clr:{},major:'Calibri Light',minor:'Calibri'};
    if(d){const cs=d.getElementsByTagNameNS('*','clrScheme')[0];
      if(cs)[...cs.childNodes].filter(n=>n.nodeType===1).forEach(n=>{const c=n.firstElementChild;if(c){let v=(c.localName==='sysClr'?at(c,'lastClr')||({window:'FFFFFF',windowText:'000000'})[at(c,'val')]:at(c,'val'))||'000000';th.clr[n.localName]=/^[0-9a-fA-F]{6}$/.test(v)?v.toUpperCase():'000000';}});
      const mj=d.getElementsByTagNameNS('*','majorFont')[0],mn=d.getElementsByTagNameNS('*','minorFont')[0];
      if(mj&&kid(mj,'latin'))th.major=at(kid(mj,'latin'),'typeface');if(mn&&kid(mn,'latin'))th.minor=at(kid(mn,'latin'),'typeface');}
    return themes[t.target]=th;
  }

  /* konteks per slide: layout, master, tema */
  const ctxCache={};
  async function ctxFor(slidePath){
    const sr=await relsOf(slidePath),lp=Object.values(sr).find(r=>/\/slideLayout$/.test(r.type));
    const layoutP=lp&&lp.target,layout=layoutP?await parse(layoutP):null;
    let masterP=null,master=null;if(layoutP){const lr=await relsOf(layoutP),mp=Object.values(lr).find(r=>/\/slideMaster$/.test(r.type));if(mp){masterP=mp.target;master=await parse(masterP);}}
    const key=layoutP||slidePath;if(ctxCache[key])return Object.assign({sr},ctxCache[key]);
    const th=masterP?await themeOf(masterP):{clr:{},major:'Calibri Light',minor:'Calibri'};
    const cm=master&&path(master.documentElement,'clrMap'),map={bg1:'lt1',tx1:'dk1',bg2:'lt2',tx2:'dk2'};
    if(cm)['bg1','tx1','bg2','tx2'].forEach(k=>{if(at(cm,k))map[k]=at(cm,k);});
    const c={layout,master,th,map,layoutP,masterP};ctxCache[key]=c;return Object.assign({sr},c);
  }
  const mkColor=C=>{
    const sch=n=>{n=C.map[n]||n;return C.th.clr[n]||null;};
    return function color(holder){
      if(!holder)return null;
      const el=[...holder.childNodes].find(n=>n.nodeType===1&&/^(srgbClr|schemeClr|sysClr|prstClr)$/.test(n.localName));if(!el)return null;
      let h=el.localName==='srgbClr'?at(el,'val'):el.localName==='schemeClr'?sch(at(el,'val')):el.localName==='sysClr'?at(el,'lastClr')||(at(el,'val')==='window'?'FFFFFF':'000000'):hex6(at(el,'val'));
      if(!h||!/^[0-9a-fA-F]{6}$/.test(h))return null;h=h.toUpperCase();
      const lm=kid(el,'lumMod'),lo=kid(el,'lumOff'),sh=kid(el,'shade'),ti=kid(el,'tint');
      if(lm||lo)h=lumShift(h,lm?num(at(lm,'val'),100000)/100000:1,lo?num(at(lo,'val'),0)/100000:0);
      if(sh)h=toHex(rgb(h).map(v=>v*num(at(sh,'val'),100000)/100000));
      if(ti){const t=num(at(ti,'val'),100000)/100000;h=toHex(rgb(h).map(v=>v*t+255*(1-t)));}
      return '#'+h;
    };
  };
  const fillOf=(spPr,color)=>{   // -> '#rrggbb' | '' (tanpa isian) | null (tidak ditentukan)
    if(!spPr)return null;if(kid(spPr,'noFill'))return '';
    const s=kid(spPr,'solidFill');if(s)return color(s)||null;
    const g=kid(spPr,'gradFill');if(g){const gs=path(g,'gsLst','gs');return gs?color(gs)||null:null;}
    return null;
  };

  const urls={};   // satu salinan base64 per media
  const b64=async(f,m)=>urls[f.name]||(urls[f.name]='data:'+m+';base64,'+await f.async('base64'));
  const dataURL=async p=>{const m=MIME[p.split('.').pop().toLowerCase()],f=zip.file(p);return m&&f?b64(f,m):null;};
  /* isian gradasi/pola/gambar di dalam holder (spPr atau bgPr); rels = relasi bagian pemiliknya */
  async function richFill(holder,color,rels){
    if(!holder)return null;
    const g=kid(holder,'gradFill');
    if(g){const stops=kids(kid(g,'gsLst'),'gs').map(s=>{const c=s.firstElementChild,al=c&&kid(c,'alpha');return[num(at(s,'pos'),0)/100000,color(s),al?num(at(al,'val'),100000)/100000:1];}).filter(s=>s[1]).sort((a,b)=>a[0]-b[0]);
      if(!stops.length)return null;const pa=kid(g,'path');
      return{t:'g',stops,ang:num(at(kid(g,'lin'),'ang'),0)/60000,path:pa?at(pa,'path')||'circle':''};}
    const p=kid(holder,'pattFill');
    if(p)return{t:'p',prst:at(p,'prst')||'pct50',fg:color(kid(p,'fgClr'))||'#000000',bg:color(kid(p,'bgClr'))||'#ffffff'};
    const b=kid(holder,'blipFill');
    if(b){const id=rid(kid(b,'blip'),'embed'),r=id&&rels[id],src=r&&await dataURL(r.target);
      if(!src){warn.media++;return null;}return{t:'i',src,tile:kid(b,'tile')?1:0};}
    return null;
  }
  const gfColor=gf=>gf.t==='g'?gf.stops[0][1]:gf.t==='p'?gf.fg:'#cccccc';

  /* urutan slide, id, bagian */
  const slideRefs=kids(path(pres.documentElement,'sldIdLst'),'sldId').map(s=>({id:at(s,'id'),part:prels[rid(s,'id')]&&prels[rid(s,'id')].target})).filter(s=>s.part);
  if(!slideRefs.length)throw new Error('Berkas tidak berisi slide');
  const sectionOf={};
  [...pres.getElementsByTagNameNS('*','section')].forEach(sec=>{const ids=[...sec.getElementsByTagNameNS('*','sldId')].map(e=>at(e,'id'));
    const first=ids.map(id=>slideRefs.findIndex(s=>s.id===id)).filter(i=>i>=0).sort((a,b)=>a-b)[0];if(first!==undefined)sectionOf[first]=at(sec,'name')||'Bagian';});

  const out=[];
  for(let si=0;si<slideRefs.length;si++){
    if(onProgress){onProgress(si+1,slideRefs.length);await new Promise(r=>setTimeout(r));}
    const part=slideRefs[si].part,doc=await parse(part);if(!doc){out.push({layout:'blank',objs:[],notes:''});continue;}
    const C=await ctxFor(part),color=mkColor(C),sld=doc.documentElement;
    const tree=path(sld,'cSld','spTree'),objs=[],roles=[],groups={};let deco=false;

    /* latar slide: slide -> layout -> master */
    const bgOf=d=>{const bg=d&&path(d.documentElement,'cSld','bg');if(!bg)return null;
      const pr=kid(bg,'bgPr');if(pr)return fillOf(pr,color);const rf=kid(bg,'bgRef');return rf?color(rf):null;};
    let bg=bgOf(doc);if(bg==null)bg=bgOf(C.layout);if(bg==null)bg=bgOf(C.master);
    let bgf=null;
    for(const [d,pp] of [[doc,part],[C.layout,C.layoutP],[C.master,C.masterP]]){
      const n=d&&path(d.documentElement,'cSld','bg');if(!n)continue;
      bgf=await richFill(kid(n,'bgPr'),color,await relsOf(pp));break;}
    if(bgf){bg=cssFill(bgf);bgf.base=bg;}

    /* pencarian placeholder di layout/master */
    const phKey=sp=>{const ph=path(sp,'nvSpPr','nvPr','ph');return ph?{type:at(ph,'type')||'obj',idx:at(ph,'idx')}:null;};
    const norm=t=>t==='ctrTitle'?'title':(t==='subTitle'||t==='obj')?'body':t;
    const findPh=(d,k)=>{const t=d&&path(d.documentElement,'cSld','spTree');if(!t||!k)return null;
      const all=kids(t,'sp').map(sp=>({sp,k:phKey(sp)})).filter(x=>x.k);
      return(k.idx&&all.find(x=>x.k.idx===k.idx))||all.find(x=>norm(x.k.type)===norm(k.type))||null;};

    /* gaya teks bertingkat */
    const rInfo=d=>{const r={};if(!d)return r;
      if(at(d,'sz'))r.sz=+at(d,'sz')/100;if(at(d,'b')!=null)r.b=at(d,'b')==='1'||at(d,'b')==='true';if(at(d,'i')!=null)r.i=at(d,'i')==='1'||at(d,'i')==='true';
      if(at(d,'u'))r.u=at(d,'u')!=='none';if(at(d,'strike'))r.s=at(d,'strike')!=='noStrike';if(at(d,'spc'))r.spc=+at(d,'spc')/100;
      const sf=kid(d,'solidFill');if(sf){const c=color(sf);if(c)r.color=c;}
      const hl=kid(d,'highlight');if(hl){const c=color(hl);if(c)r.hl=c;}
      if(at(d,'baseline')!=null)r.base=Math.sign(parseInt(at(d,'baseline'),10)||0);
      if(at(d,'cap'))r.cap=at(d,'cap');
      const lat=kid(d,'latin');if(lat&&at(lat,'typeface')){const f=at(lat,'typeface');r.font=f==='+mj-lt'?C.th.major:f==='+mn-lt'?C.th.minor:f;}
      return r;};
    const pInfo=p=>{const r={};if(!p)return r;if(at(p,'algn'))r.algn={l:'left',ctr:'center',r:'right',just:'justify'}[at(p,'algn')];
      const ls=path(p,'lnSpc','spcPct');if(ls)r.lh=num(at(ls,'val'),100000)/100000;
      if(kid(p,'buNone'))r.bu='none';else if(kid(p,'buAutoNum'))r.bu='num';else if(kid(p,'buChar')){r.bu='char';r.ch=at(kid(p,'buChar'),'char');const bf=kid(p,'buFont');r.chf=bf?at(bf,'typeface'):'';}
      const sb=path(p,'spcBef','spcPts'),sp=path(p,'spcBef','spcPct');if(sb){r.sb=num(at(sb,'val'),0)/100;r.sbp=0;}else if(sp){r.sbp=num(at(sp,'val'),0)/100000;r.sb=0;}
      Object.assign(r,rInfo(kid(p,'defRPr')));return r;};
    const lvlOf=(srcs,l)=>srcs.reduce((a,ls)=>Object.assign(a,pInfo(ls&&kid(ls,'lvl'+(l+1)+'pPr'))),{});

    function readParas(tb,srcs,dflt,fontRefClr){
      const paras=[];
      for(const p of kids(tb,'p')){
        const pPr=kid(p,'pPr'),lvl=Math.min(8,num(at(pPr,'lvl'),0)),base=Object.assign({},dflt,lvlOf(srcs,lvl)),runs=[];
        if(fontRefClr&&!lvlOf([tb&&kid(tb,'lstStyle')],lvl).color)base.color=fontRefClr;
        Object.assign(base,pInfo(pPr));
        for(const c of [...p.childNodes].filter(n=>n.nodeType===1)){
          if(c.localName==='br'){runs.push({br:1});continue;}
          if(c.localName!=='r'&&c.localName!=='fld')continue;
          let t=kid(c,'t');if(!t)continue;
          if(c.localName==='fld'&&at(c,'type')==='slidenum')t={textContent:String(si+1)};
          const ri=Object.assign({},base,rInfo(kid(c,'rPr')));delete ri.algn;
          runs.push({text:t.textContent,f:ri});
        }
        const bu=base.bu==='num'?'n':base.bu==='char'?'b':null;
        paras.push({runs,base,lvl,bu,wrap:at(kid(tb,'bodyPr'),'wrap')});
      }
      return paras;
    }
    function parasHTML(paras,ts,dflt,fsc){
      const runHTML=r=>{
        if(r.br)return '<br>';
        let s=esc(r.text),st='';const f=r.f;
        const size=Math.round((f.sz||dflt.sz)*FS*fsc*10)/10;
        if(f.font&&f.font!==ts.font)st+=`font-family:'${f.font}';`;
        if(size!==ts.size)st+=`font-size:${size}pt;`;
        if(f.color&&f.color.toLowerCase()!==ts.color.toLowerCase())st+=`color:${f.color};`;
        if(f.spc)st+=`letter-spacing:${(f.spc/.75).toFixed(1)}px;`;
        if(f.hl)st+=`background-color:${f.hl};`;
        if(f.cap==='all')st+='text-transform:uppercase;';else if(f.cap==='small')st+='font-variant:small-caps;';
        if(st)s=`<span style="${st}">${s}</span>`;
        if(f.base>0)s=`<sup>${s}</sup>`;else if(f.base<0)s=`<sub>${s}</sub>`;
        if(f.b)s=`<b>${s}</b>`;if(f.i)s=`<i>${s}</i>`;if(f.u)s=`<u>${s}</u>`;if(f.s)s=`<s>${s}</s>`;
        return s;};
      let html='',stack=[];
      const closeTo=n=>{while(stack.length>n)html+='</'+stack.pop()+'>';};
      for(const p of paras){
        const inner=p.runs.map(runHTML).join('')||'<br>',bs=p.base,empty=!p.runs.some(r=>r.text&&r.text.trim());
        let st=bs.algn&&bs.algn!==ts.align?`text-align:${bs.algn};`:'';
        const gap=(bs.sb||(bs.sbp||0)*(bs.sz||dflt.sz)*1.2)*FS*fsc;if(gap)st+=`margin-top:${Math.round(gap*10)/10}pt;`;
        if(p.runs.some(r=>r.text&&r.text.includes('\t')))st+=`white-space:${p.runs.reduce((n,r)=>n+(r.text||"").length,0)<60?"pre":"pre-wrap"};tab-size:${Math.round(914400*K)}px;`;
        else if(p.wrap==='none')st+='white-space:nowrap;';
        if(p.bu){const tag=p.bu==='n'?'ol':'ul',want=p.lvl+1;
          closeTo(Math.min(stack.length,want));
          if(stack.length===want&&stack[want-1]!==tag)closeTo(want-1);
          while(stack.length<want){html+='<'+tag+'>';stack.push(tag);}
          if(empty)st+='list-style-type:none;';
          else if(p.bu==='b'&&bs.ch){const wd=/wingdings/i.test(bs.chf||''),c=wd?({'§':'▪','Ø':'➢','ü':'✓','q':'❑','v':'❖'}[bs.ch]||'▪'):bs.ch;st+=`list-style-type:'${esc(c).replace(/'/g,'')}  ';`;}
          html+=`<li${st?` style="${st}"`:''}>${inner}</li>`;}
        else{closeTo(0);html+=`<div${st?` style="${st}"`:''}>${inner}</div>`;}
      }
      closeTo(0);
      return html;
    }
    /* tabel -> objek teks berisi <table> (bentuk yang sama dengan menu SISIPKAN). Sel gabungan diratakan. */
    function table(el,tbl,T){
      const xf=path(el,'xfrm'),b=box(xf,T);if(!b)return;
      const trs=kids(tbl,'tr');if(!trs.length)return;
      const sum=(list,n)=>list.reduce((a,e)=>a+num(at(e,n),0),0);
      const w=sum(kids(kid(tbl,'tblGrid'),'gridCol'),'w')*T.sx*K||b.w,h=sum(trs,'h')*T.sy*K||b.h;
      const dflt={sz:18,color:'#'+(C.th.clr[C.map.tx1]||'000000'),font:C.th.minor};
      const grid=kids(kid(tbl,'tblGrid'),'gridCol').map(g=>num(at(g,'w'),0)),nr=trs.length,nc=grid.length;
      const tp=kid(tbl,'tblPr'),sid=(kid(tp,'tableStyleId')||{}).textContent,st0=sid?tableStyle(sid.trim()):null,on=n=>at(tp,n)==='1'||at(tp,n)==='true';
      /* gaya tabel diratakan menjadi format per sel */
      function styleAt(i,j,rs,cs){
        const r={fill:null,color:null,b:false,bd:{}};if(!st0)return r;
        const fr=on('firstRow')&&i===0,lr=on('lastRow')&&i+rs===nr,fc=on('firstCol')&&j===0,lc=on('lastCol')&&j+cs===nc;
        const bh=on('bandRow')&&!fr&&!lr&&(i-(on('firstRow')?1:0))%2===0,bv=on('bandCol')&&!fc&&!lc&&(j-(on('firstCol')?1:0))%2===0;
        [['wholeTbl',1],['band1V',bv],['band1H',bh],['lastCol',lc],['firstCol',fc],['lastRow',lr],['firstRow',fr]].forEach(([part,use])=>{
          const p=use&&kid(st0,part);if(!p)return;
          const tx=kid(p,'tcTxStyle');if(tx){const c=color(tx);if(c)r.color=c;if(at(tx,'b')==='on')r.b=true;}
          const tcs=kid(p,'tcStyle'),f=kid(tcs,'fill');if(f){const v=fillOf(f,color);if(v!=null)r.fill=v;}
          const bdr=kid(tcs,'tcBdr'),whole=part==='wholeTbl',row=/Row|band1H/.test(part);
          /* sisi dalam memakai insideH/insideV, sisi luar bagian memakai left/right/top/bottom */
          const edge={L:(whole||row)&&j>0?'insideV':'left',R:(whole||row)&&j+cs<nc?'insideV':'right',
                      T:whole&&i>0?'insideH':'top',B:whole&&i+rs<nr?'insideH':'bottom'};
          for(const k in edge){const ln=path(bdr,edge[k],'ln');if(ln)r.bd[k]=ln;}
        });
        return r;
      }
      const rows=trs.map((tr,i)=>{let j=0;return kids(tr,'tc').map(tc=>{
        const col=j++;if(at(tc,'hMerge')||at(tc,'vMerge'))return null;
        const cs=num(at(tc,'gridSpan'),1),rs=num(at(tc,'rowSpan'),1),sty=styleAt(i,col,rs,cs);
        return{tc,cs,rs,sty,paras:readParas(kid(tc,'txBody'),[defTextStyle,path(tc,'txBody','lstStyle')],sty.b?Object.assign({},dflt,{b:true}):dflt,sty.color)};
      }).filter(Boolean);});
      const allParas=rows.flat().flatMap(c=>c.paras),r0=allParas.flatMap(p=>p.runs).find(r=>r.text);
      const end=tbl.getElementsByTagNameNS('*','endParaRPr')[0],f0=r0?r0.f:dflt;
      const size=sz=>Math.round(sz*FS*10)/10;
      const ts={font:f0.font||dflt.font,size:size((r0?f0.sz:end&&num(at(end,'sz'),0)/100)||dflt.sz),color:dflt.color,align:'left',
        lh:Math.round(((allParas[0]&&allParas[0].base.lh)||1)*100)/100};
      const pct=(v,s)=>Math.round(v/s*10000)/100;
      const gs=grid.reduce((a,b)=>a+b,0)||1,hs=sum(trs,'h')||1,rowH=trs.map(t=>pct(num(at(t,'h'),0),hs));
      const cg='<colgroup>'+grid.map(v=>`<col style="width:${pct(v,gs)}%">`).join('')+'</colgroup>';
      const body=rows.map((row,i)=>`<tr style="height:${rowH[i]}%">`+row.map(({tc,paras,cs,rs,sty})=>{
        const pr=kid(tc,'tcPr'),runs=paras.flatMap(p=>p.runs).filter(r=>r.text);
        const fc=(runs[0]&&runs[0].f.color)||sty.color||dflt.color,bold=runs.length>0&&runs.every(r=>r.f.b);
        const al=(paras[0]&&paras[0].base.algn)||'left';
        if(bold)runs.forEach(r=>r.f=Object.assign({},r.f,{b:false}));
        let st='',bg=fillOf(pr,color);if(bg==null)bg=sty.fill;st+=`background:${bg||'transparent'};`;
        st+=`color:${fc};`;if(bold)st+='font-weight:700;';
        if(al!=='left')st+=`text-align:${al};`;
        const va={ctr:'middle',b:'bottom'}[at(pr,'anchor')];if(va)st+=`vertical-align:${va};`;
        for(const [k,css] of [['T','top'],['R','right'],['B','bottom'],['L','left']]){
          const ln=kid(pr,'ln'+k)||sty.bd[k];
          if(!ln){st+=`border-${css}:0;`;continue;}
          const px=num(at(ln,'w'),12700)/12700;
          if(kid(ln,'noFill')||px<.1)st+=`border-${css}:0;`;
          else st+=`border-${css}:${Math.round(px*100)/100}px ${/dash|dot/i.test(at(kid(ln,'prstDash'),'val')||'')?'dashed':'solid'} ${color(kid(ln,'solidFill'))||'#000000'};`;}
        const span=(cs>1?` colspan="${cs}"`:'')+(rs>1?` rowspan="${rs}"`:'');
        if(paras.length===1&&paras[0].runs.length===1&&paras[0].runs[0].text===' ')paras[0].runs=[];
        let html=parasHTML(paras,Object.assign({},ts,{color:fc,align:al}),dflt,1);
        const one=/^<div>((?:(?!<\/?div)[\s\S])*)<\/div>$/.exec(html);if(one)html=one[1];
        return `<td${span} style="${st}">${html||'<br>'}</td>`;
      }).join('')+'</tr>').join('');
      objs.push({sid:at(path(el,'nvGraphicFramePr','cNvPr'),'id'),k:'tb',x:Math.round(b.x),y:Math.round(b.y),w:Math.round(w),h:Math.round(h),html:'<table data-sz="1">'+cg+'<tbody>'+body+'</tbody></table>',ts});
    }
    async function shapes(parent,T){
      for(const el of [...parent.childNodes].filter(n=>n.nodeType===1)){
        const ln=el.localName;
        if(ln==='grpSp'){
          const gid=at(path(el,'nvGrpSpPr','cNvPr'),'id'),from=objs.length;
          const gx=path(el,'grpSpPr','xfrm');
          if(gx){const off=kid(gx,'off'),ext=kid(gx,'ext'),co=kid(gx,'chOff'),ce=kid(gx,'chExt');
            const sx=num(at(ext,'cx'),1)/(num(at(ce,'cx'),1)||1),sy=num(at(ext,'cy'),1)/(num(at(ce,'cy'),1)||1);
            const T2={sx:T.sx*sx,sy:T.sy*sy,tx:T.tx+(num(at(off,'x'),0)-num(at(co,'x'),0)*sx)*T.sx,ty:T.ty+(num(at(off,'y'),0)-num(at(co,'y'),0)*sy)*T.sy};
            await shapes(el,T2);
            const gr=num(at(gx,'rot'),0)/60000;
            if(gr){const cx=(T.tx+(num(at(off,'x'),0)+num(at(ext,'cx'),0)/2)*T.sx)*K+offX,cy=(T.ty+(num(at(off,'y'),0)+num(at(ext,'cy'),0)/2)*T.sy)*K+offY,c=Math.cos(gr*Math.PI/180),n=Math.sin(gr*Math.PI/180);
              objs.slice(from).forEach(o=>{const dx=o.x+o.w/2-cx,dy=o.y+o.h/2-cy;o.x=Math.round(cx+dx*c-dy*n-o.w/2);o.y=Math.round(cy+dx*n+dy*c-o.h/2);o.rot=(((o.rot||0)+gr)%360+360)%360;});}
          }else await shapes(el,T);
          groups[gid]=objs.slice(from);
          continue;}
        if(ln==='graphicFrame'){const u=el.getElementsByTagNameNS('*','graphicData')[0],uri=u?at(u,'uri')||'':'';
          const tbl=u&&kid(u,'tbl');if(tbl)table(el,tbl,T);else if(/diagram/.test(uri))await smartArt(el,u,T);else if(/chart/.test(uri))warn.chart++;else warn.other++;continue;}
        if(deco&&path(el,el.localName==='pic'?'nvPicPr':'nvSpPr','nvPr','ph'))continue;   // placeholder master/layout bukan hiasan
        if(ln==='pic'){await pic(el,T);continue;}
        if(ln==='sp'||ln==='cxnSp')await shape(el,T);
      }
    }
    /* SmartArt: PowerPoint menyimpan hasil gambarnya sebagai bentuk biasa (diagramDrawing) */
    async function smartArt(el,gd,T){
      const rel=kid(gd,'relIds'),dm=rid(rel,'dm'),data=dm&&C.sr[dm]?await parse(C.sr[dm].target):null;
      const ext=data&&data.getElementsByTagNameNS('*','dataModelExt')[0];
      let dr=ext&&C.sr[at(ext,'relId')];
      if(!dr){const all=Object.values(C.sr).filter(r=>/diagramDrawing$/.test(r.type));if(all.length===1)dr=all[0];}
      const d=dr&&await parse(dr.target),tree=d&&kid(d.documentElement,'spTree'),off=path(el,'xfrm','off');
      if(!tree||!off||!kids(tree,'sp').length){warn.smart++;return;}
      const from=objs.length,keep=C.sr;C.sr=await relsOf(dr.target);
      await shapes(tree,{sx:T.sx,sy:T.sy,tx:T.tx+num(at(off,'x'),0)*T.sx,ty:T.ty+num(at(off,'y'),0)*T.sy});
      C.sr=keep;
      const made=objs.slice(from);made.forEach(o=>{delete o.sid;delete o.role;if(o.k==='ph')o.k='sh';});
      groups[at(path(el,'nvGraphicFramePr','cNvPr'),'id')]=made;
    }
    const box=(xf,T,inh)=>{
      let e=xf;if(!e&&inh)e=inh;if(!e)return null;
      const off=kid(e,'off'),ext=kid(e,'ext');if(!off||!ext)return null;
      const x=(T.tx+num(at(off,'x'),0)*T.sx)*K+offX,y=(T.ty+num(at(off,'y'),0)*T.sy)*K+offY,w=num(at(ext,'cx'),0)*T.sx*K,h=num(at(ext,'cy'),0)*T.sy*K;
      return{x,y,w,h,rot:num(at(e,'rot'),0)/60000,fh:at(e,'flipH')==='1'?1:0,fv:at(e,'flipV')==='1'?1:0};
    };
    async function pic(el,T){
      const sid=at(path(el,'nvPicPr','cNvPr'),'id');
      const bl=path(el,'blipFill','blip'),id=rid(bl,'embed'),r=id&&C.sr[id];if(!r)return;
      const ext=r.target.split('.').pop().toLowerCase(),mime=MIME[ext],f=zip.file(r.target);
      if(!mime||!f){warn.media++;return;}
      const b=box(path(el,'spPr','xfrm'),T);if(!b)return;
      objs.push({sid,k:'sh',shape:'rect',x:Math.round(b.x),y:Math.round(b.y),w:Math.round(b.w),h:Math.round(b.h),rot:b.rot,fh:b.fh,fv:b.fv,img:await b64(f,mime),html:''});
    }
    async function shape(el,T){
      const nv=path(el,'nvSpPr')||path(el,'nvCxnSpPr'),cNv=kid(nv,'cNvPr'),nme=at(cNv,'name')||'';
      const spPr=kid(el,'spPr'),style=kid(el,'style'),ph=path(nv,'nvPr','ph'),k=ph?{type:at(ph,'type')||'obj',idx:at(ph,'idx')}:null;
      const lay=k&&findPh(C.layout,k),mas=k&&findPh(C.master,k);
      let role=null;
      if(k){const t=k.type;role=(t==='title'||t==='ctrTitle')?'title':t==='subTitle'?'sub':(t==='body'||t==='obj')?'body':null;}
      else if(/^Title\b/.test(nme))role='title';else if(/^Subtitle\b/.test(nme))role='sub';else if(/^Content Placeholder\b/.test(nme))role='body';
      const b=box(path(spPr,'xfrm'),T,null)||(k&&(box(lay&&path(lay.sp,'spPr','xfrm'),{sx:1,sy:1,tx:0,ty:0})||box(mas&&path(mas.sp,'spPr','xfrm'),{sx:1,sy:1,tx:0,ty:0})));
      if(!b)return;
      const prst=at(path(spPr,'prstGeom'),'prst')||'rect';
      /* garis & konektor */
      if(el.localName==='cxnSp'||prst==='line'||prst==='straightConnector1'){
        const ln0=kid(spPr,'ln'),lc=ln0&&kid(ln0,'solidFill');let stroke=lc?color(lc):null;
        if(!stroke&&style){const lr=kid(style,'lnRef');stroke=color(lr);}
        const cx=b.w,cy=b.h,vx=b.fh?-cx:cx,vy=b.fv?-cy:cy,L=Math.hypot(cx,cy);
        let ang=Math.atan2(vy,vx)*180/Math.PI+b.rot;
        const tail=ln0&&kid(ln0,'tailEnd'),head=ln0&&kid(ln0,'headEnd'),isA=e=>e&&at(e,'type')&&at(e,'type')!=='none';
        if(isA(head)&&!isA(tail))ang+=180;
        const ccx=b.x+cx/2,ccy=b.y+cy/2,len=Math.max(L,1);
        objs.push({sid:at(cNv,'id'),k:'sh',shape:(isA(tail)||isA(head))?'arrow':'line',x:Math.round(ccx-len/2),y:Math.round(ccy-12),w:Math.round(len),h:24,rot:((Math.round(ang)%360)+360)%360,
          stroke:stroke||'#000000',sw:ln0&&at(ln0,'w')?Math.max(.5,num(at(ln0,'w'),12700)/12700):1,html:''});
        return;}
      /* isian & garis tepi */
      let fill=fillOf(spPr,color),stroke='',sw=1,dash='';
      let gf=await richFill(spPr,color,C.sr);if(gf){fill=gfColor(gf);gf.base=fill;}
      const sol=kid(spPr,'solidFill'),al=sol&&sol.firstElementChild&&kid(sol.firstElementChild,'alpha');
      if(!gf&&al&&fill){const a=num(at(al,'val'),100000)/100000;gf={t:'g',stops:[[0,fill,a],[1,fill,a]],ang:0,path:'',base:fill};}
      /* geometri yang tidak dikenal editor */
      let geom=null;const cg=kid(spPr,'custGeom'),pg=kid(spPr,'prstGeom');
      const lib=root.ShapeCat&&root.ShapeCat.kinds[prst],own=lib&&prst!=='line'&&!Object.values(SHAPE_OUT).includes(prst);
      if(cg||(pg&&(!SHAPE_IN[prst]||own))){
        const ser=new XMLSerializer().serializeToString(cg||pg).replace(/ xmlns:\w+="[^"]*"/g,''),ext=path(spPr,'xfrm','ext');
        geom={xml:ser,paths:cg?custPaths(cg,num(at(ext,'cx'),1),num(at(ext,'cy'),1)):PRE[prst]?[Object.assign({fill:1,stroke:1},PRE[prst])]:own?[{d:lib,w:100,h:100,fill:root.ShapeCat.open.includes(prst)?0:1,stroke:1}]:null};
      }
      const ln0=kid(spPr,'ln');
      if(ln0){if(kid(ln0,'noFill'))stroke='';else{const lc=kid(ln0,'solidFill');stroke=lc?color(lc)||'':'';
        if(!stroke&&style)stroke=color(kid(style,'lnRef'))||'';
        if(at(ln0,'w'))sw=Math.max(.5,num(at(ln0,'w'),12700)/12700);
        const pd=at(kid(ln0,'prstDash'),'val');dash=/dot|sysDot/.test(pd||'')&&!/dash/i.test(pd||'')?'2 4':(pd&&pd!=='solid')?'8 5':'';}}
      else if(style&&!role){const lr=kid(style,'lnRef');if(lr&&at(lr,'idx')!=='0')stroke=color(lr)||'';}
      if(fill==null){fill='';if(style&&!role){const fr=kid(style,'fillRef');if(fr&&at(fr,'idx')!=='0'&&at(fr,'idx')!=='1000')fill=color(fr)||'';}}
      const eff=kid(spPr,'effectLst'),fx=eff&&kid(eff,'outerShdw')?'shadow':'';
      /* teks */
      const tb=kid(el,'txBody'),bp=kid(tb,'bodyPr'),bpL=lay&&path(lay.sp,'txBody','bodyPr'),bpM=mas&&path(mas.sp,'txBody','bodyPr');
      const bAttr=n=>at(bp,n)||at(bpL,n)||at(bpM,n);
      const anchor={t:'t',ctr:'m',b:'b'}[bAttr('anchor')]||'t';
      const vert={vert:'v90',vert270:'v270',wordArtVert:'st',eaVert:'v90'}[at(bp,'vert')]||'h';
      const cols=Math.max(1,Math.min(3,num(at(bp,'numCol'),1)));
      const fsc=num(at(path(bp,'normAutofit'),'fontScale'),100000)/100000;
      const ptype=k?(norm(k.type)==='title'?'title':norm(k.type)==='body'?'body':'other'):'other';
      const styleEl=C.master&&path(C.master.documentElement,'txStyles',ptype==='title'?'titleStyle':ptype==='body'?'bodyStyle':'otherStyle');
      const srcs=[k?styleEl:defTextStyle,mas&&path(mas.sp,'txBody','lstStyle'),lay&&path(lay.sp,'txBody','lstStyle'),tb&&kid(tb,'lstStyle')];
      const dflt={sz:ptype==='title'?44:18,color:'#'+(C.th.clr[C.map.tx1]||'000000'),font:C.th.minor};
      const fontRefClr=!k&&style?color(kid(style,'fontRef')):null;   // teks bentuk berbasis style (mis. putih di atas biru)
      const paras=readParas(tb,srcs,dflt,fontRefClr);
      const anyText=paras.some(p=>p.runs.some(r=>r.text&&r.text.trim()));
      if(!anyText&&!role&&!fill&&!stroke)return;     // bentuk kosong tak kasatmata
      const first=paras.map(p=>p.runs.find(r=>r.text))[paras.findIndex(p=>p.runs.some(r=>r.text))]||{f:paras[0]?paras[0].base:dflt};
      const f0=first.f||dflt,ts={font:f0.font||dflt.font,size:Math.round((f0.sz||dflt.sz)*FS*fsc*10)/10,color:f0.color||dflt.color,align:(paras[0]&&paras[0].base.algn)||'left',lh:Math.round(((paras[0]&&paras[0].base.lh)||1)*100)/100};
      const html=parasHTML(paras,ts,dflt,fsc);
      const isTx=!geom&&!role&&!fill&&!stroke&&(prst==='rect'||prst==='textBox'),shp=SHAPE_IN[prst]||'rect';
      const o={sid:at(cNv,'id'),srcParas:kids(tb,'p').length,k:role?'ph':isTx?'tb':'sh',shape:shp==='line'?'rect':shp,x:Math.round(b.x),y:Math.round(b.y),w:Math.round(b.w),h:Math.round(b.h),rot:b.rot,fh:b.fh,fv:b.fv,
        fill:fill||'',stroke:stroke||'',sw,dash,fx,anchor,vert,cols,html:anyText?html:'',ts};
      if(gf)o.gf=gf;
      if(geom){o.shape='custom';o.geom=geom;}
      if(role){o.role=role;if(role==='body')o.bul=1;roles.push(role);}
      objs.push(o);
    }
    /* hiasan master lalu layout (logo, garis, kotak teks) disalin ke slide, di belakang isinya */
    const shown=d=>!d||!/^(0|false)$/.test(at(d.documentElement,'showMasterSp')||'');
    const layers=[];if(shown(doc)){if(shown(C.layout))layers.push([C.master,C.masterP]);layers.push([C.layout,C.layoutP]);}
    for(const [d,pp] of layers){
      const t=d&&path(d.documentElement,'cSld','spTree');if(!t)continue;
      const keep=C.sr;C.sr=await relsOf(pp);deco=true;await shapes(t,{sx:1,sy:1,tx:0,ty:0});deco=false;C.sr=keep;
    }
    objs.forEach(o=>{delete o.sid;delete o.srcParas;delete o.role;if(o.k==='ph')o.k='sh';});   // id master bisa bentrok dengan id slide
    roles.length=0;Object.keys(groups).forEach(k=>delete groups[k]);
    await shapes(tree,{sx:1,sy:1,tx:0,ty:0});

    /* notes */
    let notes='';const nr=Object.values(C.sr).find(r=>/\/notesSlide$/.test(r.type));
    if(nr){const nd=await parse(nr.target);if(nd){const t=path(nd.documentElement,'cSld','spTree');
      const body=kids(t,'sp').find(sp=>{const ph=path(sp,'nvSpPr','nvPr','ph');return ph&&at(ph,'type')==='body';});
      if(body){const ls=kids(path(body,'txBody'),'p').map(p=>[...p.getElementsByTagNameNS('*','t')].map(t=>t.textContent).join(''));
        if(ls.some(x=>x.trim()))notes=ls.map(x=>'<div>'+(esc(x)||'<br>')+'</div>').join('');}}}

    /* layout */
    const lt=C.layout&&at(C.layout.documentElement,'type'),LMAP={title:'title',obj:'content',tx:'content',secHead:'section',twoObj:'two',twoTxTwoObj:'two',titleOnly:'tonly',blank:'blank',objOnly:'content'};
    let layout=LMAP[lt];
    if(!layout){const nb=roles.filter(r=>r==='body').length;layout=roles.includes('title')?(roles.includes('sub')?'title':nb>=2?'two':nb===1?'content':'tonly'):(nb?'content':'blank');}
    let tr=null;const trn=doc.documentElement.getElementsByTagNameNS('*','transition')[0];
    if(trn){
      const ch=[...trn.children].find(c=>c.localName!=='sndAc'),nm=ch?ch.localName:'',dr=(ch&&ch.getAttribute('dir'))||'',orient=(ch&&ch.getAttribute('orient'))||'';
      const R={cut:['cut',''],fade:['fade',ch&&ch.getAttribute('thruBlk')==='1'?'k':'s'],push:['push',dr||'l'],wipe:['wipe',dr||'l'],split:['split',(orient==='horz'?'h':'v')+(dr==='in'?'i':'o')],
        pull:['uncover',dr||'l'],cover:['cover',dr||'l'],randomBar:['bars',orient==='horz'?'h':'v'],circle:['shape','c'],diamond:['shape','d'],zoom:['zoom',dr==='out'?'o':'i'],flash:['flash',''],reveal:['reveal','l']};
      const m=R[nm]||(nm?['fade','s']:['none','']),advT=trn.getAttribute('advTm'),da=[...trn.attributes].find(a=>a.localName==='dur'),spd=trn.getAttribute('spd');
      tr={t:m[0],o:m[1],dur:da?(+da.value||1000)/1000:({fast:.5,med:1,slow:1.5}[spd]||1),snd:'',click:trn.getAttribute('advClick')==='0'?0:1,afterOn:advT!==null?1:0,after:advT!==null?(+advT)/1000:0};
      if(tr.t==='none'&&tr.click&&!tr.afterOn)tr=null;
    }
    /* animasi */
    const anim={};const tmEl=kid(sld,'timing');
    if(tmEl){
      const all=e=>[...e.getElementsByTagNameNS('*','*')],order=[],found=[];let rich=0,group=0;
      for(const c of all(tmEl)){
        if(c.localName!=='cTn'||!/^(click|with|after)Effect$/.test(at(c,'nodeType')||''))continue;
        const cls=at(c,'presetClass'),pid=+at(c,'presetID'),sub=+at(c,'presetSubtype')||0,tg=c.getElementsByTagNameNS('*','spTgt')[0];if(!tg)continue;
        if(cls!=='entr'&&cls!=='exit'){rich++;continue;}
        if(tg.getElementsByTagNameNS('*','pRg').length||!AN_IN[pid])rich++;
        const sid=at(tg,'spid'),members=groups[sid];if(members)group++;
        let dur=0;all(c).forEach(e=>{if(e.localName==='cTn'){const d=+at(e,'dur');if(d>1)dur=Math.max(dur,d);}});
        const cond=path(c,'stCondLst','cond'),t=AN_IN[pid]||'fade';
        const an={t,o:anDir(t,pid,sub),x:cls==='exit'?1:0,start:{clickEffect:'click',withEffect:'with',afterEffect:'after'}[at(c,'nodeType')],dur:(dur||500)/1000,delay:(+at(cond,'delay')||0)/1000};
        (members||objs.filter(o=>o.sid===sid)).forEach((o,k)=>{if(o.an)return;   // satu animasi per objek di editor
          o.an=k?Object.assign({},an,{start:'with'}):an;order.push(o.sid);});
      }
      const targets=[...new Set(all(tmEl).filter(e=>e.localName==='spTgt').map(e=>at(e,'spid')))];
      const para=[...new Set(all(tmEl).filter(e=>e.localName==='pRg').map(e=>{let p=e;while(p&&p.localName!=='spTgt')p=p.parentNode;return p&&at(p,'spid');}))];
      const xml=new XMLSerializer().serializeToString(tmEl).replace(/ xmlns:(p|a|r)="[^"]*"/g,'');
      /* XML asli hanya aman dipakai bila semua targetnya ikut tersimpan dan tidak merujuk berkas lain */
      const safe=!/\br:\w+=|<mc:|p14:|xmlns|<p:(video|audio|cmd)\b/.test(xml)&&targets.every(t=>{const m=objs.filter(o=>o.sid===t);
        return m.length===1&&(!para.includes(t)||paraCount(m[0])===m[0].srcParas);});
      if(order.length)anim.order=order;
      if(safe&&targets.length){anim.tm={xml,targets,para};anim.tm.sig=anSig({objs,order},targets,para);}
      else if(rich||/interactiveSeq|sndTgt/.test(xml))warn.anim++;
    }
    objs.forEach(o=>delete o.srcParas);
    const s={layout,objs,notes,cw:W};if(anim.tm)s.tm=anim.tm;if(anim.order)s.order=anim.order;if(doc.documentElement.getAttribute('show')==='0')s.hid=1;if(tr)s.tr=tr;if(bg&&bg.toLowerCase()!=='#ffffff')s.bg=bg;if(bgf)s.bgf=bgf;if(sectionOf[si]!=null)s.sec=sectionOf[si];
    out.push(s);
  }
  return{slides:out,warn};
}

root.PptxIO={write,read,SHAPE_IN,svgFill,builtinStyle};
})(typeof window!=='undefined'?window:globalThis);
