/* Baca/tulis .docx untuk editor Word.
   - toBlob(ctx): isi halaman -> dokumen Word sungguhan (library `docx`), lengkap dengan header/footer, nomor halaman, ukuran/margin/kolom.
   - readDocx(buf,JSZip): ambil header, footer, dan tata letak halaman asli dari berkas .docx.
   Mengekspos window.WordDocx. */
(function(root){
'use strict';
const TW=15;                                   // 1 px = 15 twip
const PAPER={a4:[11906,16838],letter:[12240,15840],legal:[12240,20160],tabloid:[15840,24480],ledger:[24480,15840],statement:[7920,12240],executive:[10440,15120],a3:[16838,23811],a5:[8391,11906],b4:[14570,20636],b5:[10319,14570],note:[12240,15840],envc5:[9184,12983],envc3:[18369,25965],envc4:[12983,18369],envc6:[6463,9184],a6:[5953,8391],lettersmall:[12240,15840],screen:[9360,7455],a4small:[11900,16838],a7:[4195,5936],a8:[2959,4195],a9:[2098,2959],a10:[1457,2098],isob3:[20018,28335],isob4:[14179,20018],isob5:[9978,14179],isob6:[7075,9978],jisb3:[20636,29197],jisb6:[7257,10318],archb:[17280,25920],archa:[12960,17280],flsa:[12240,18720],flse:[12240,18720],pa4:[11900,15840],pscustom:[12240,15840]};
const W_NS='http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/* ---------- util ---------- */
const len=v=>{                                 // CSS length -> px
  if(!v)return null;const m=/^(-?[\d.]+)(px|pt|cm|mm|in|em)?$/.exec(String(v).trim());if(!m)return null;
  const n=+m[1],u=m[2]||'px';return u==='px'?n:u==='pt'?n/.75:u==='cm'?n*37.795:u==='mm'?n*3.7795:u==='in'?n*96:u==='em'?n*16:null;
};
const hex=c=>{
  if(!c)return null;c=String(c).trim().toLowerCase();
  let m=/^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?\s*\)$/.exec(c);
  if(m){if(m[4]!==undefined&&+m[4]===0)return null;return[m[1],m[2],m[3]].map(x=>(+x).toString(16).padStart(2,'0')).join('').toUpperCase();}
  m=/^#([0-9a-f]{3})$/.exec(c);if(m)return m[1].split('').map(x=>x+x).join('').toUpperCase();
  m=/^#([0-9a-f]{6})$/.exec(c);if(m)return m[1].toUpperCase();
  const N={black:'000000',white:'FFFFFF',red:'FF0000',blue:'0000FF',green:'008000',yellow:'FFFF00',gray:'808080',grey:'808080'};
  return N[c]||null;
};
const FONT_SIZES=[8,10,12,14,18,24,36];        // <font size=1..7>
const b64=s=>{const bin=atob(s),u=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);return u;};
const imgSize=u=>{                             // ukuran asli gambar dari header berkas
  try{
    if(u[0]===0x89&&u[1]===0x50)return[(u[16]<<24|u[17]<<16|u[18]<<8|u[19])>>>0,(u[20]<<24|u[21]<<16|u[22]<<8|u[23])>>>0];
    if(u[0]===0x47&&u[1]===0x49)return[u[6]|u[7]<<8,u[8]|u[9]<<8];
    if(u[0]===0xFF&&u[1]===0xD8){let i=2;while(i<u.length){if(u[i]!==0xFF){i++;continue;}const t=u[i+1];
      if(t>=0xC0&&t<=0xCF&&t!==0xC4&&t!==0xC8&&t!==0xCC)return[u[i+7]<<8|u[i+8],u[i+5]<<8|u[i+6]];i+=2+(u[i+2]<<8|u[i+3]);}}
    if(u[0]===0x42&&u[1]===0x4D)return[u[18]|u[19]<<8|u[20]<<16,Math.abs(u[22]|u[23]<<8|u[24]<<16)];
  }catch(e){}
  return null;
};

/* ======================================================================
   TULIS: isi halaman -> .docx
   ====================================================================== */
async function toBlob(c){
  const X=root.docx;if(!X)throw new Error('library docx belum dimuat');
  const {page,cfg,D}=c;
  const dts=[];                                  // tanggal otomatis (field DATE)
  const eqs=[];                                  // OMML asli tiap rumus (data-omml)
  const cms=[];                                  // komentar asli Word
  const chs=[];                                  // ruby & karakter terlampir
  const doc0=page.ownerDocument;
  const paper=cfg.size==='custom'?[Math.round(cfg.cw*TW),Math.round(cfg.ch*TW)]:PAPER[cfg.size]||PAPER.a4;
  const gut=Math.round((cfg.gut||0)*TW),mTw=cfg.m.map((v,i)=>Math.round(v*TW)-(i===(cfg.gutPos==='t'?0:3)?gut:0));                    // atas, kanan, bawah, kiri
  const pageW=cfg.land?paper[1]:paper[0];
  const contentW=Math.max(1440,pageW-mTw[1]-mTw[3]);           // lebar isi (twip), dipakai untuk tab & tabel
  const colCount=cfg.cols>1?cfg.cols:1;
  const colSpace=Math.round((cfg.gap??47.24)*TW);
  const colf=colCount>1&&cfg.colf&&cfg.colf.length===colCount?cfg.colf:null;
  const bodyW=colCount>1?Math.floor((contentW-colSpace*(colCount-1))*(colf?Math.min(...colf):1/colCount)):contentW;
  const listCfg=[];
  const st={ol:0,pendingBreak:false,rtl:c.rtl};
  const shadows=[],shps=[];
  let tabW=bodyW;

  /* --- konteks run --- */
  /* kumpulan gaya (tab Desain) -> properti docx */
  const SSX=D.sset,ssCol=k=>k==='hc'?(hex(D.hc)||'2F5496'):k==='k'?'000000':k==='g'?'595959':k==='w'?'FFFFFF':k;
  const ssTint=()=>ssCol('hc').match(/../g).map(v=>Math.round(255-(255-parseInt(v,16))*.16).toString(16).padStart(2,'0')).join('');
  const ssRun=o=>o?{size:o.z*2,bold:!!o.b,italics:!!o.i,allCaps:!!o.caps,color:ssCol(o.c)}:{};
  const CLS={
    's-title':{size:56,font:D.h,...ssRun(SSX&&SSX.t)},'s-sub':{color:'5A5A5A',spacing:15,...ssRun(SSX&&SSX.s)},'s-em1':{italics:true,color:'404040'},'s-em2':{italics:true},
    's-em3':{italics:true,bold:true,color:(hex(D.hc)||'2F5496')},'s-strong':{bold:true},
    's-quote':{italics:true,color:'404040',...(SSX?{italics:!!SSX.q.i,bold:!!SSX.q.b,color:ssCol(SSX.q.c)}:{})},'s-iq':{italics:true,color:(hex(D.hc)||'2F5496')},'s-ref1':{smallCaps:true,color:'5A5A5A'},'s-ref2':{smallCaps:true,bold:true,color:(hex(D.hc)||'2F5496')},'s-book':{italics:true,bold:true,spacing:5}
  };
  const fxs=[];
  /* gaya bernama Word yang dipakai dokumen ini (word/wstyles.js) */
  const WS=root.WordStyles,used=new Set(),WL=WS?Object.values(WS.M):[];
  const byCls=(el,t)=>el&&el.classList&&WL.find(s=>s.t===t&&el.classList.contains(s.cls));
  const use=s=>{used.add(s);return s.id;};
  function ctxFor(el,c0){
    const n={...c0},s=el.style||{},t=el.tagName;
    if(t==='B'||t==='STRONG')n.bold=true;
    if(/^(I|EM|CITE|DFN)$/.test(t))n.italics=true;
    if(t==='U'||t==='INS')n.underline=true;
    if(/^(S|STRIKE|DEL)$/.test(t))n.strike=true;
    if(t==='SUB'){n.sub=true;n.sup=false;}
    if(t==='SUP'){n.sup=true;n.sub=false;}
    if(/^(CODE|KBD|TT|SAMP)$/.test(t))n.font='Courier New';
    if(t==='MARK')n.shade='FFFF00';
    if(t==='A'&&el.getAttribute('href')){n.color='0563C1';n.underline=true;}
    if(t==='FONT'){
      if(el.getAttribute('face'))n.font=el.getAttribute('face').split(',')[0].replace(/["']/g,'').trim();
      const col=hex(el.getAttribute('color'));if(col)n.color=col;
      const sz=FONT_SIZES[(+el.getAttribute('size')||0)-1];if(sz)n.size=sz*2;
    }
    el.classList&&[...el.classList].forEach(k=>{if(CLS[k]&&!(c.styles&&c.styles[k]))Object.assign(n,CLS[k]);});
    const cs=byCls(el,'a');if(cs)n.rs=use(cs);
    const fw=s.fontWeight;if(fw)n.bold=fw==='bold'||fw==='bolder'||+fw>=600;
    const fs=s.fontStyle;if(fs)n.italics=fs==='italic'||fs==='oblique';
    const td=(s.textDecorationLine||s.textDecoration||'');
    if(td){if(/underline/.test(td))n.underline=true;if(/line-through/.test(td))n.strike=true;if(td==='none')n.underline=n.strike=false;}
    if(s.fontFamily)n.font=s.fontFamily.split(',')[0].replace(/["']/g,'').trim();
    const fz=len(s.fontSize);if(fz)n.size=Math.max(2,Math.round(fz*.75*2));
    const col=hex(s.color);if(col)n.color=col;
    const bg=hex(s.backgroundColor||(/^(#|rgb)/i.test(s.background||'')?s.background:''));if(bg)n.shade=bg;
    if(s.verticalAlign==='super'){n.sup=true;n.sub=false;}else if(s.verticalAlign==='sub'){n.sub=true;n.sup=false;}
    if(s.letterSpacing){const ls=len(s.letterSpacing);if(ls)n.spacing=Math.round(ls*.75*20);}
    if(el.classList&&el.classList.contains('tfx')&&root.WordFx){
      const d={};root.WordFx.KEYS.forEach(k=>{if(el.dataset[k])d[k]=el.dataset[k];});
      const x=root.WordFx.xml(d);if(x){let i=fxs.indexOf(x);if(i<0)i=fxs.push(x)-1;n.fx=i;}
    }
    if(el.classList&&el.classList.contains('cbdr'))n.bdr=true;
    if(el.classList&&el.classList.contains('cshd')){n.pct=true;if(n.shade==='D9D9D9')delete n.shade;}
    return n;
  }
  const runOpts=c0=>({
    style:c0.fx===undefined?c0.rs:'ALFX'+c0.fx,   /* penanda, diganti efek w14 setelah dokumen dibuat */
    bold:c0.bold||undefined,italics:c0.italics||undefined,
    underline:c0.underline?{type:X.UnderlineType.SINGLE}:undefined,strike:c0.strike||undefined,allCaps:c0.allCaps||undefined,
    subScript:c0.sub||undefined,superScript:c0.sup||undefined,font:c0.font,size:c0.size,color:c0.color,
    characterSpacing:c0.spacing,shading:c0.pct?{type:'pct15',fill:c0.shade||'FFFFFF',color:'auto'}:c0.shade?{type:X.ShadingType.CLEAR,fill:c0.shade,color:'auto'}:undefined,
    border:c0.bdr?{style:X.BorderStyle.SINGLE,size:4,space:0,color:'auto'}:undefined
  });
  const mkRun=(text,c0,extra)=>new X.TextRun({text,...runOpts(c0),...extra});

  const tights=[],diags=[];
  /* --- gambar --- */
  function imageRun(img,c0){
    const sk=img.dataset.shape,bm=sk&&/^(?:tex|img):data:image\/(png|jpe?g);base64,(.*)$/s.exec(img.dataset.fill||''),m=sk?bm||['','png','iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==']:/^data:image\/(png|jpe?g|gif|bmp);base64,(.*)$/is.exec(img.getAttribute('src')||'');
    if(!m)return null;
    const data=b64(m[2].replace(/\s/g,'')),type=m[1].toLowerCase().replace('jpeg','jpg'),nat=imgSize(data)||[img.naturalWidth||200,img.naturalHeight||100];
    const s=img.style;let w=len(s.width)||len(img.getAttribute('width')),h=len(s.height)||len(img.getAttribute('height'));
    if(w&&!h)h=w*nat[1]/nat[0];else if(h&&!w)w=h*nat[0]/nat[1];else if(!w&&!h){w=nat[0];h=nat[1];}
    const maxW=Math.floor(bodyW/TW);if(w>maxW){h=h*maxW/w;w=maxW;}
    const tr={width:Math.max(1,Math.round(w)),height:Math.max(1,Math.round(h))};
    const rot=((+img.dataset.r||0)%360+360)%360;if(rot)tr.rotation=rot;
    const fx=+img.dataset.fx<0,fy=+img.dataset.fy<0;if(fx||fy)tr.flip={horizontal:fx||undefined,vertical:fy||undefined};
    const o={type,data,transformation:tr,altText:{name:'Gambar',title:img.getAttribute('alt')||'Gambar',description:img.getAttribute('alt')||'Gambar'}};
    if(s.float==='left'||s.float==='right'){
      o.floating={horizontalPosition:{relative:X.HorizontalPositionRelativeFrom.MARGIN,align:s.float==='left'?X.HorizontalPositionAlign.LEFT:X.HorizontalPositionAlign.RIGHT},
        verticalPosition:{relative:X.VerticalPositionRelativeFrom.PARAGRAPH,offset:0},
        wrap:{type:X.TextWrappingType.SQUARE,side:X.TextWrappingSide.BOTH_SIDES},
        margins:{left:s.float==='right'?114300:0,right:s.float==='left'?114300:0,top:0,bottom:76200}};
    }
    const wr=img.dataset.wrap,free=wr==='front'||wr==='behind';
    let ox=0,oy=0;
    if(free){let b=img;while(b.parentElement&&!b.parentElement.classList.contains('page'))b=b.parentElement;
      const pg=b.parentElement,p=pg&&parseFloat(getComputedStyle(pg).paddingLeft)||0;ox=img.offsetLeft-p;oy=b===img?0:img.offsetTop-b.offsetTop;}
    /* wrap pembungkus: simpan letak mendatar (dari margin) dan turun dari paragraf jangkar */
    if(!free&&['sq','tight','through','tb'].includes(wr)){const px=v=>parseFloat(v)||0;
      ox=wr==='tb'&&img.dataset.tbx?+img.dataset.tbx:s.float==='right'?Math.max(0,bodyW/TW-px(s.marginRight)-tr.width):px(s.marginLeft);oy=px(s.marginTop);}
    if(free||['sq','tight','through','tb'].includes(wr)||img.dataset.posv){
      const V={t:'TOP',m:'CENTER',b:'BOTTOM'}[img.dataset.posv],H={l:'LEFT',c:'CENTER',r:'RIGHT'}[img.dataset.posh]||(s.float==='right'?'RIGHT':'LEFT');
      o.floating={horizontalPosition:free||!img.dataset.posh?{relative:X.HorizontalPositionRelativeFrom.MARGIN,offset:Math.round(ox*9525)}:{relative:X.HorizontalPositionRelativeFrom.MARGIN,align:X.HorizontalPositionAlign[H]},
        verticalPosition:V?{relative:X.VerticalPositionRelativeFrom.MARGIN,align:X.VerticalPositionAlign[V]}:{relative:X.VerticalPositionRelativeFrom.PARAGRAPH,offset:Math.round(oy*9525)},
        behindDocument:wr==='behind',margins:o.floating&&o.floating.margins,wrap:{type:free?X.TextWrappingType.NONE:wr==='tb'?X.TextWrappingType.TOP_AND_BOTTOM:X.TextWrappingType.SQUARE}};}
    if(sk&&img.dataset.atitle)o.altText.title=img.dataset.atitle;
    if(img.dataset.grp)o.altText.title='algrp:'+img.dataset.grp;
    if(wr==='tight'||wr==='through')tights.push([o.altText.name=sk?'ALSHAPE'+shps.length:'ALPIC'+tights.length,wr]);
    if(sk){o.altText.name='ALSHAPE'+shps.length;
      shps.push({...img.dataset,k:sk,cx:tr.width*9525,cy:tr.height*9525,fill:img.dataset.fill,line:img.dataset.line,rot,fx,fy,lw:+img.dataset.lw||2,op:img.dataset.op,lop:img.dataset.lop,cmpd:img.dataset.cmpd,cap:img.dataset.cap,join:img.dataset.join,ah:img.dataset.ah,at:img.dataset.at,ahs:img.dataset.ahs,ats:img.dataset.ats,sh:img.dataset.sh,gl:img.dataset.gl,rf:img.dataset.rf,se:img.dataset.se,bv:img.dataset.bv,r3:img.dataset.r3,cvid:img.dataset.cvid,cv:img.dataset.cv,cx2:img.dataset.cx,cy2:img.dataset.cy,canvas:img.dataset.canvas,tb:img.dataset.tb,txt:img.dataset.txt,ts:img.dataset.ts,tc:img.dataset.tc,to:img.dataset.to,tfx:img.dataset.tfx,tdir:img.dataset.tdir,tal:img.dataset.tal,tow:img.dataset.tow,tod:img.dataset.tod,tsh:img.dataset.tsh,trf:img.dataset.trf,tgl:img.dataset.tgl,tbv:img.dataset.tbv,tr3:img.dataset.tr3,twp:img.dataset.twp,dash:img.dataset.dash});}
    return new X.ImageRun(o);
  }
  /* bentuk asli Word (wps). Garis/panah memakai custGeom agar tetap mendatar di tengah kotak */
  function shapeXML(p,rid){
    const col=(v,t)=>`<a:srgbClr val="${v.slice(1)}">${+t?`<a:alpha val="${Math.round((100-t)*1000)}"/>`:''}</a:srgbClr>`,
      clr=(v,t)=>`<a:solidFill>${col(v,t)}</a:solidFill>`,S=root.WordShape,flat=S.flat.includes(p.k),open=S.open.includes(p.k);
    const paint=(f,id,t)=>{
      if(/^(tex|img):/.test(f))return `<a:blipFill xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:blip r:embed="${id}">${+t?`<a:alphaModFix amt="${Math.round((100-t)*1000)}"/>`:''}</a:blip>${f[0]==='t'?'<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>':'<a:stretch><a:fillRect/></a:stretch>'}</a:blipFill>`;
      if(f.startsWith('pat|')){const[,n,fg,bg]=f.split('|');return `<a:pattFill prst="${n}"><a:fgClr>${col(fg,t)}</a:fgClr><a:bgClr>${col(bg,t)}</a:bgClr></a:pattFill>`;}
      if(f[0]!=='g')return clr(f,t);
      const a=f.split('|'),gs=(c,pos)=>`<a:gs pos="${pos}">${col(c,t)}</a:gs>`,x=a[2]*1000,y=a[3]*1000;
      return `<a:gradFill><a:gsLst>${gs(a[a.length-2],0)}${gs(a[a.length-1],100000)}</a:gsLst>${a[1]==='r'?`<a:path path="circle"><a:fillToRect l="${x}" t="${y}" r="${1e5-x}" b="${1e5-y}"/></a:path>`:`<a:lin ang="${a[2]*60000}" scaled="1"/>`}</a:gradFill>`;};
    const effects=p=>{
      const E=n=>Math.round(n*9525),PT=n=>Math.round(n*12700),deg=n=>Math.round((((+n||0)%360)+360)%360*60000),pc=n=>Math.round(n*1000),
        g=(p.gl||'').split('|'),sd=S.shadowOf(p),rf=S.reflOf(p),r=S.rot3(p),rgb=(c,a)=>`<a:srgbClr val="${c.slice(1)}"><a:alpha val="${pc(a)}"/></a:srgbClr>`;
      const at=sd&&`blurRad="${E(sd.blur)}" dist="${E(sd.dist)}" dir="${deg(sd.ang)}"`,sc=sd&&rgb(sd.color,100-sd.t);
      const list=(g[1]?`<a:glow rad="${E(g[1])}">${rgb(g[0],100-(p.glt?+p.glt:40))}</a:glow>`:'')+
        (sd?sd.inner?`<a:innerShdw ${at}>${sc}</a:innerShdw>`:`<a:outerShdw ${at}${sd.size!==100?` sx="${pc(sd.size)}" sy="${pc(sd.size)}"`:''} algn="${sd.size!==100?'ctr':'tl'}" rotWithShape="0">${sc}</a:outerShdw>`:'')+
        (rf?`<a:reflection blurRad="${PT(rf.b)}" stA="${pc(100-rf.t)}" endPos="${pc(rf.s)}" dist="${PT(rf.d)}" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>`:'')+
        (p.se?`<a:softEdge rad="${E(p.se)}"/>`:'');
      const bevel=(n,prst,w,h)=>prst||+w||+h?`<a:${n} w="${PT(+(w||6))}" h="${PT(+(h||6))}" prst="${prst||'circle'}"/>`:'';
      const inner=bevel('bevelT',p.bv,p.bw,p.bh)+bevel('bevelB',p.bbv,p.bbw,p.bbh)+
        (+p.dps?`<a:extrusionClr><a:srgbClr val="${(p.dpc||'#41719c').slice(1)}"/></a:extrusionClr>`:'')+(+p.cts?`<a:contourClr><a:srgbClr val="${(p.ctc||'#000000').slice(1)}"/></a:contourClr>`:'');
      const attrs=(+p.dfg?` z="${PT(p.dfg)}"`:'')+(+p.dps?` extrusionH="${PT(p.dps)}"`:'')+(+p.cts?` contourW="${PT(p.cts)}"`:'')+(p.mat?` prstMaterial="${p.mat}"`:'');
      const d3=r.own||p.r3||inner||attrs||p.lit||+p.lita;
      return (list?`<a:effectLst>${list}</a:effectLst>`:'')+(d3?`<a:scene3d><a:camera prst="${p.r3||(r.p?'perspectiveFront':'orthographicFront')}"${r.own&&r.p?` fov="${deg(r.p)}"`:''}>${r.own?`<a:rot lat="${deg(r.y)}" lon="${deg(r.x)}" rev="${deg(r.z)}"/>`:''}</a:camera><a:lightRig rig="${p.lit||'threePt'}" dir="t">${+p.lita?`<a:rot lat="0" lon="0" rev="${deg(p.lita)}"/>`:''}</a:lightRig></a:scene3d>`:'')+
        (inner||attrs?`<a:sp3d${attrs}>${inner}</a:sp3d>`:'');};
    const textBox=p=>{if((!p.txt&&!p.tb)||open)return '<wps:bodyPr/>';
      const x=t=>t.replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c])),half=Math.round((+p.ts||14)*1.5);
      /* paragraf & run berformat di dalam kotak teks */
      const paras=p=>{let r;try{r=JSON.parse(p.txr);if(r.map(a=>a[0]).join('')!==p.txt)r=0;}catch{r=0;}
        const hex=c=>(/#[0-9a-f]{6}/i.exec(c||'')||['#ffffff'])[0].slice(1),out=[[]];
        let P=[];try{P=JSON.parse(p.txp)||[];}catch{}
        (r||[[p.txt||'',{}]]).forEach(([t,f])=>t.split('\n').forEach((l,i)=>{if(i)out.push([]);if(l)out[out.length-1].push(`<w:r><w:rPr>${f.ff?`<w:rFonts w:ascii="${x(f.ff).replace(/"/g,'')}" w:hAnsi="${x(f.ff).replace(/"/g,'')}"/>`:''}${f.b?'<w:b/>':''}${f.i?'<w:i/>':''}${f.s?'<w:strike/>':''}<w:color w:val="${hex(f.c||p.tc)}"/><w:sz w:val="${f.fs?Math.round(f.fs*1.5):half}"/>${f.u?'<w:u w:val="single"/>':''}${f.h?`<w:shd w:val="clear" w:fill="${hex(f.h)}"/>`:''}${f.v?`<w:vertAlign w:val="${f.v==='sub'?'subscript':'superscript'}"/>`:''}</w:rPr><w:t xml:space="preserve">${x(l)}</w:t></w:r>`);}));
        let id=0,used;return out.map((l,i)=>{const a=P[i]||{};let np='';
          if(!a.l)id=0;else{if(!id){used={};tbLists.push(used);id=9000+tbLists.length;}used[+a.lv||0]=a;np=`<w:numPr><w:ilvl w:val="${+a.lv||0}"/><w:numId w:val="${id}"/></w:numPr>`;}
          const tw=v=>Math.round((+v||0)*15),sp=a.lh||a.sb||a.sa?`<w:spacing w:before="${tw(a.sb)}" w:after="${tw(a.sa)}" w:line="${Math.round(240*(a.lh||1))}" w:lineRule="auto"/>`:'';
          return`<w:p><w:pPr>${np}${sp}<w:jc w:val="${{l:'left',r:'right'}[a.al||p.tha]||'center'}"/></w:pPr>${l.join('')}</w:p>`;}).join('');};
      return `<wps:txbx><w:txbxContent>${paras(p)}</w:txbxContent></wps:txbx><wps:bodyPr wrap="${+p.nowrap?'none':'square'}"${['ml','mt','mr','mb'].map((k,i)=>p[k]?` ${['lIns','tIns','rIns','bIns'][i]}="${Math.round(p[k]*360000)}"`:'').join('')}${+p.norot?' upright="1"':''}${p.tdir==='90'?' vert="vert"':p.tdir==='270'||p.tdir==='ea270'?' vert="vert270"':p.tdir==='ea'?' vert="eaVert"':''} anchor="${p.tal==='t'?'t':p.tal==='b'?'b':'ctr'}">${/^text\w+$/.test(p.twp||'')?`<a:prstTxWarp prst="${p.twp}"><a:avLst/></a:prstTxWarp>`:''}${+p.fit?'<a:spAutoFit/>':''}${+p.ktf?'<a:flatTx/>':''}</wps:bodyPr>`;};
    const lineXML=p=>{const[ah,at]=S.arrowOf(p.k,p),
        head=(n,v,z)=>{const s=+z||5,L=['sm','med','lg'];return v&&v!=='none'?`<a:${n} type="${v}"${z?` w="${L[Math.floor((s-1)/3)]}" len="${L[(s-1)%3]}"`:''}/>`:'';};
      return `<a:ln w="${Math.round(p.lw*9525)}"${p.cap?` cap="${p.cap}"`:''}${p.cmpd?` cmpd="${p.cmpd}"`:''}>${p.line==='none'?'<a:noFill/>':p.line[0]==='g'?paint(p.line,'',p.lop):clr(p.line,p.lop)}${p.dash?`<a:prstDash val="${p.dash}"/>`:''}${p.join?`<a:${p.join}/>`:''}${open?head('headEnd',ah,p.ahs)+head('tailEnd',at,p.ats):''}</a:ln>`;};
    const geom=flat?'<a:custGeom><a:avLst/><a:pathLst><a:path w="100" h="100" fill="none"><a:moveTo><a:pt x="0" y="50"/></a:moveTo><a:lnTo><a:pt x="100" y="50"/></a:lnTo></a:path></a:pathLst></a:custGeom>':`<a:prstGeom prst="${p.k}"><a:avLst/></a:prstGeom>`;
    return `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm${p.rot?` rot="${p.rot*60000}"`:''}${p.fx?' flipH="1"':''}${p.fy?' flipV="1"':''}><a:off x="0" y="0"/><a:ext cx="${p.cx}" cy="${p.cy}"/></a:xfrm>${geom}${open||p.fill==='none'?'<a:noFill/>':paint(p.fill,rid,p.op)}${lineXML(p)}${effects(p)}</wps:spPr>${textBox(p)}</wps:wsp></a:graphicData></a:graphic>`;
  }
  /* bayangan CSS (x y blur warna) -> <a:outerShdw>; library docx tidak mendukungnya, jadi disisipkan sesudah dibuat */
  function shadowXML(v){
    if(!v||v==='none')return '';
    const col=/rgba?\(([^)]+)\)|#[0-9a-f]{3,6}/i.exec(v);let rgb='000000',al=1;
    if(col){if(col[1]){const p=col[1].split(/[\s,/]+/).filter(Boolean);rgb=p.slice(0,3).map(n=>(+n).toString(16).padStart(2,'0')).join('').toUpperCase();if(p[3]!==undefined)al=+p[3];}else rgb=hex(col[0])||rgb;}
    const[x=0,y=0,blur=0]=v.replace(col?col[0]:'','').trim().split(/\s+/).map(n=>len(n)||0);
    const dir=Math.round(((Math.atan2(y,x)*180/Math.PI+360)%360)*60000);
    return `<a:effectLst><a:outerShdw blurRad="${Math.round(blur*9525)}" dist="${Math.round(Math.hypot(x,y)*9525)}" dir="${dir}" algn="tl" rotWithShape="0"><a:srgbClr val="${rgb}"><a:alpha val="${Math.round(al*1e5)}"/></a:srgbClr></a:outerShdw></a:effectLst>`;
  }
  const imgAlign=img=>{const s=img.style;
    if(s.marginLeft==='auto'&&s.marginRight==='auto')return X.AlignmentType.CENTER;
    if(s.marginLeft==='auto')return X.AlignmentType.RIGHT;return null;};

  /* --- inline --- */
  const hidden=n=>{const s=n.style;return n.classList.contains('pgap')||/^(SCRIPT|STYLE)$/.test(n.tagName)||(s&&(s.display==='none'||s.visibility==='hidden'));};
  function inline(nodes,c0,ps){                   // ps = state paragraf {tabRight}
    const out=[];
    const walk=(list,cx)=>{
      for(const n of list){
        if(n.nodeType===3){
          const t=n.nodeValue.replace(/[ \t\r\n]+/g,' ').replace(/​/g,'');
          if(t)out.push(mkRun(t,cx));continue;
        }
        if(n.nodeType!==1||hidden(n))continue;
        const t=n.tagName;
        if(n.classList.contains('eq')&&n.getAttribute('data-omml')){   // rumus: sisipkan token, OMML asli dipulihkan setelah dokumen dibuat
          out.push(new X.TextRun({text:'@@ALEQ'+eqs.length+'@@'}));eqs.push(n.getAttribute('data-omml'));continue;}
        if(n.classList.contains('dt')&&n.getAttribute('data-fmt')){   // token; dibungkus <w:fldSimple> setelah dokumen dibuat
          out.push(mkRun('@@ALDT'+dts.length+'@@',ctxFor(n,cx)));dts.push({fmt:n.getAttribute('data-fmt'),lang:n.getAttribute('data-lang')==='en'?'en-US':'id-ID',text:n.textContent});continue;}
        if(t==='RUBY'||n.classList.contains('enc')){
          let cc=ctxFor(n,cx),e=n;while((e=[...e.children].find(k=>k.tagName!=='RT'&&k.tagName!=='RP'))&&t==='RUBY')cc=ctxFor(e,cc);
          const rt=t==='RUBY'&&n.querySelector('rt'),base=t==='RUBY'?[...n.childNodes].filter(k=>k.nodeName!=='RT'&&k.nodeName!=='RP').map(k=>k.textContent).join(''):n.textContent;
          out.push(mkRun('@@ALCH'+chs.length+'@@',cc));
          chs.push(t==='RUBY'?{ruby:true,base,text:rt?rt.textContent:'',al:n.dataset.al,off:+n.dataset.off||0,font:rt&&rt.style.fontFamily.replace(/["']/g,''),pt:rt&&parseFloat(rt.style.fontSize)||5,sz:cc.size}:{ch:base,shape:n.dataset.enc||'circle',mode:n.dataset.st,sz:cc.size});
          continue;}
        if(n.classList.contains('wtab')){out.push(new X.TextRun({children:[new X.Tab()],...runOpts(ctxFor(n,cx))}));continue;}
        if(t==='BR'){out.push(new X.TextRun(n.classList.contains('twb')?'\uE000TWB':{break:1}));continue;}
        if(n.classList.contains('kmt')){const id=cms.length,d=n.dataset;
          cms.push({id,author:d.a||'Penulis',date:new Date(+d.t||Date.now()),children:[d.c||'',...(d.r?[d.r]:[])].join('\n').split('\n').map(x=>new X.Paragraph({children:[new X.TextRun(x)]}))});
          out.push(new X.CommentRangeStart(id));walk(n.childNodes,cx);out.push(new X.CommentRangeEnd(id),new X.TextRun({children:[new X.CommentReference(id)]}));continue;}
        if(t==='IMG'){const r=imageRun(n,cx);if(r)out.push(r);else if(n.getAttribute('alt'))out.push(mkRun(n.getAttribute('alt'),cx));continue;}
        if(n.classList.contains('pn')&&n.classList.contains('rm')){out.push(new X.SimpleField('PAGE \\* ROMAN','I'));continue;}
        if(n.classList.contains('pn')){out.push(new X.TextRun({children:[X.PageNumber.CURRENT],...runOpts(ctxFor(n,cx))}));continue;}
        if(n.classList.contains('pt')){out.push(new X.TextRun({children:[X.PageNumber.TOTAL_PAGES],...runOpts(ctxFor(n,cx))}));continue;}
        const nc=ctxFor(n,cx);
        if(n.style&&n.style.float==='right'){                 // nomor halaman di daftar isi -> tab rata kanan
          ps.tabRight=true;out.push(new X.TextRun({children:[new X.Tab()]}));walk(n.childNodes,nc);continue;
        }
        if(t==='A'&&/^https?:|^mailto:/i.test(n.getAttribute('href')||'')){
          const sub=[];const keep=out.splice(0,out.length);walk(n.childNodes,nc);sub.push(...out.splice(0,out.length));out.push(...keep);
          if(sub.length)out.push(new X.ExternalHyperlink({link:n.getAttribute('href'),children:sub}));continue;
        }
        walk(n.childNodes,nc);
      }
    };
    // buang <br> penutup (placeholder browser)
    let list=[...nodes];while(list.length&&list[list.length-1].nodeType===1&&list[list.length-1].tagName==='BR')list.pop();
    while(list.length&&list[list.length-1].nodeType===3&&!list[list.length-1].nodeValue.trim()&&list.length>1)list.pop();
    walk(list,c0);return out;
  }

  /* --- paragraf --- */
  const pps=[];
  const ppOf=el=>{try{return JSON.parse(el.dataset.pp||'{}');}catch{return{};}};
  const ppXML=p=>{const r={},on=(k,n)=>{if(p[k]!==undefined)r[n]=p[k]?`<w:${n}/>`:`<w:${n} w:val="0"/>`;};
    for(const[k,n]of[['klines','keepLines'],['widow','widowControl'],['noln','suppressLineNumbers'],['nohyph','suppressAutoHyphens'],['ctx','contextualSpacing'],['mirror','mirrorIndents'],['kinsoku','kinsoku'],['hang','overflowPunct'],['topp','topLinePunct'],['asde','autoSpaceDE'],['asdn','autoSpaceDN'],['adjr','adjustRightInd'],['snap','snapToGrid']])on(k,n);
    if(p.wbreak!==undefined)r.wordWrap=`<w:wordWrap w:val="${p.wbreak?0:1}"/>`;
    if(/^(top|center|baseline|bottom)$/.test(p.talign))r.textAlignment=`<w:textAlignment w:val="${p.talign}"/>`;
    if(/^(allLines|firstAndLastLine|firstLineOnly|lastLineOnly)$/.test(p.twrap))r.textboxTightWrap=`<w:textboxTightWrap w:val="${p.twrap}"/>`;
    return r;};
  const PORDER='pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' ');
  const ppFix=x=>{
    for(let i=0;i<pps.length;i++){
      const at=x.indexOf(`@@ALPP${i}@@`);if(at<0)continue;
      const a=Math.max(x.lastIndexOf('<w:p>',at),x.lastIndexOf('<w:p ',at)),b=x.indexOf('</w:p>',at)+6;
      let p=x.slice(a,b);
      p=p.replace(new RegExp(`<w:r>(?:(?!</w:r>)[\\s\\S])*?@@ALPP${i}@@(?:(?!</w:r>)[\\s\\S])*?</w:r>`),'');
      const m=/<w:pPr>([\s\S]*?)<\/w:pPr>|<w:pPr\/>/.exec(p),have={};
      for(const t of (m&&m[1]||'').matchAll(/<w:([A-Za-z]+)(?:\s[^>]*?)?(?:\/>|>[\s\S]*?<\/w:\1>)/g))have[t[1]]=t[0];
      Object.assign(have,pps[i]);
      const pPr=`<w:pPr>${PORDER.map(n=>have[n]||'').join('')}</w:pPr>`;
      p=m?p.replace(m[0],()=>pPr):p.replace(/^<w:p(?: [^>]*)?>/,h=>h+pPr);
      x=x.slice(0,a)+p+x.slice(b);
    }
    return x;};
  const AL={left:X.AlignmentType.LEFT,center:X.AlignmentType.CENTER,right:X.AlignmentType.RIGHT,justify:X.AlignmentType.BOTH,start:X.AlignmentType.LEFT,end:X.AlignmentType.RIGHT};
  function pProps(el,o){
    if(!el||!el.style)return o;
    const s=el.style;
    const al=AL[s.textAlign||el.getAttribute&&el.getAttribute('align')];if(al&&!o.alignment)o.alignment=s.textAlignLast==='justify'?X.AlignmentType.DISTRIBUTE:al;
    const boxed={};   /* sisi berbingkai: padding menjadi jarak batas dari teks (w:space), bukan inden */
    ['top','bottom','left','right'].forEach(d=>{const D0=d[0].toUpperCase()+d.slice(1),k={solid:'SINGLE',dotted:'DOTTED',dashed:'DASHED',double:'DOUBLE'}[s['border'+D0+'Style']],w=len(s['border'+D0+'Width']);
      if(k&&w!==0){boxed[d]=1;o.border={...o.border,[d]:{style:X.BorderStyle[k],size:w?Math.max(2,Math.min(96,Math.round(w*TW/20*8))):6,color:hex(s['border'+D0+'Color'])||'000000',space:Math.min(31,Math.round((len(s['padding'+D0])||0)*TW/20))}};}});
    const sp={...(o.spacing||{})};
    const mt=len(s.marginTop),mb=len(s.marginBottom);
    if(mt!==null)sp.before=Math.round(mt*TW);if(mb!==null)sp.after=Math.round(mb*TW);
    const lh=s.lineHeight;if(lh&&el.dataset.line&&lh===el.dataset.lh){sp.line=+el.dataset.line;sp.lineRule=X.LineRuleType.AUTO;}else if(lh){if(/^[\d.]+$/.test(lh)){sp.line=Math.round(+lh*240);sp.lineRule=X.LineRuleType.AUTO;}
      else{const px=len(lh);if(px){sp.line=Math.round(px*TW);sp.lineRule=X.LineRuleType.AT_LEAST;}}}
    if(el.classList.contains('s-nosp')){if(sp.after===undefined)sp.after=0;sp.line=240;sp.lineRule=X.LineRuleType.AUTO;}
    const so=D.sset&&(el.classList.contains('s-title')?D.sset.t:el.classList.contains('s-sub')?D.sset.s:null);
    if(so){if(so.al&&!o.alignment)o.alignment=AL[so.al];
      const bd=k=>({style:X.BorderStyle.SINGLE,size:6,color:ssCol(k),space:4});
      if(so.tb)o.border={...o.border,top:bd(so.tb),bottom:bd(so.tb)};if(so.bb)o.border={...o.border,bottom:bd(so.bb)};}
    if(el.classList.contains('s-title')){if(sp.after===undefined)sp.after=160;sp.line=240;sp.lineRule=X.LineRuleType.AUTO;}
    const q=el.classList.contains('s-quote'),iq=el.classList.contains('s-iq');
    if(q||iq){if(!o.alignment)o.alignment=q&&D.sset?AL[D.sset.q.al||'left']:X.AlignmentType.CENTER;o.indent={left:iq?960:720,right:iq?960:720};sp.before=iq?360:200;sp.after=iq?360:160;}
    if(iq){const bd={style:X.BorderStyle.SINGLE,size:6,color:hex(D.hc)||'2F5496',space:8};o.border={top:bd,bottom:bd};}
    if(el.classList.contains('s-list'))o.indent={left:720};
    if(Object.keys(sp).length)o.spacing=sp;
    if(el.dataset.kn==='1')o.keepNext=true;
    if(el.dataset.tabs){const own=el.dataset.tabs.split(' ').map(x=>{const[p,a,l]=x.split(',');return{type:a==='bar'?X.TabStopType.BAR:X.TabStopType[String(a).toUpperCase()]||X.TabStopType.LEFT,position:Math.round(p*1440/2.54),...(+l&&{leader:[null,X.LeaderType.DOT,X.LeaderType.HYPHEN,X.LeaderType.UNDERSCORE,X.LeaderType.MIDDLE_DOT][l]})};});
      o.tabStops=own;}
    const pp=ppOf(el);if(pp.lhr==='exact'&&sp.line){sp.lineRule=X.LineRuleType.EXACT;o.spacing=sp;}
    const ind={...(o.indent||{})};
    const L=(len(s.marginLeft)||0)+(boxed.left?0:len(s.paddingLeft)||0),R=(len(s.marginRight)||0)+(boxed.right?0:len(s.paddingRight)||0);
    if(L)ind.left=(ind.left||0)+Math.round(L*TW);if(R)ind.right=(ind.right||0)+Math.round(R*TW);
    const ti=len(s.textIndent);if(ti){if(ti<0){ind.hanging=Math.round(-ti*TW);}else ind.firstLine=Math.round(ti*TW);}
    if(Object.keys(ind).length)o.indent=ind;
    const bg=hex(s.backgroundColor||(/^(#|rgb)/i.test(s.background||'')?s.background:''));
    if(bg)o.shading={type:X.ShadingType.CLEAR,fill:bg,color:'auto'};
    if(el.tagName==='BLOCKQUOTE'){o.indent={left:720,right:720,...(o.indent||{})};o.spacing={before:160,after:160,...(o.spacing||{})};}
    return o;
  }
  function makePara(nodes,c0,el,extra){
    nodes=[...nodes];
    const ps={tabRight:false};
    const ctx=el?ctxFor(el,c0):c0;
    if(el&&el.tagName==='BLOCKQUOTE'){ctx.italics=true;if(!ctx.color)ctx.color='404040';}
    let runs=inline(nodes,ctx,ps);
    const o={children:runs,...extra};
    if(el&&el.tagName==='P'&&+el.dataset.olvl)o.outlineLevel=el.dataset.olvl-1;
    if(st.rtl)o.bidirectional=true;
    if(st.pendingBreak){o.pageBreakBefore=true;st.pendingBreak=false;}
    if(ps.tabRight)o.tabStops=[{type:X.TabStopType.RIGHT,position:tabW,leader:X.LeaderType.DOT}];
    pProps(el,o);
    /* butir daftar yang sengaja diberi jarak tetap berjarak walau gaya daftar memakai contextualSpacing */
    if(el&&el.tagName==='LI'&&!el.hasAttribute('data-ctx')&&(len(el.style.marginTop)>0||len(el.style.marginBottom)>0))o.contextualSpacing=false;
    /* di sel tabel editor tidak memberi jarak bawah pada teks selain <p>/judul, jadi simpan 0 */
    if(st.cell&&!(el&&/^(P|H[1-6])$/.test(el.tagName)))o.spacing={after:0,...o.spacing};
    /* properti paragraf yang tidak dikenal pustaka docx: ditandai token, dimasukkan ke pPr setelah dokumen dibuat */
    if(el&&el.dataset&&el.dataset.pp){const x=ppXML(ppOf(el));if(Object.keys(x).length){o.children=[new X.TextRun('@@ALPP'+pps.length+'@@'),...o.children];pps.push(x);}}
    /* gaya yang diubah: paragraf merujuk ke definisinya di styles.xml */
    if(el&&c.styles){const k=Object.keys(c.styles).find(k=>el.classList.contains(k));
      if(k){o.style=c.styles[k];if(k!=='s-nosp'){delete o.alignment;delete o.spacing;delete o.indent;delete o.border;}}}
    if(el&&WS&&!o.style){
      let s=byCls(el,'p')||WS.M[WS.feature(el)];
      if(s&&!/^TOC/.test(s.name)||s&&!el.closest('.toc')){o.style=use(s);if(s.f.olvl)o.outlineLevel=s.f.olvl-1;}
    }
    // gambar tunggal dengan margin auto -> rata paragraf
    const real=nodes.filter(n=>!(n.nodeType===3&&!n.nodeValue.trim()));
    if(real.length===1&&real[0].tagName==='IMG'&&!o.alignment){const a=imgAlign(real[0]);if(a)o.alignment=a;}
    return new X.Paragraph(o);
  }
  function flexPara(el,c0){                       // baris beberapa kolom (header/footer "Tiga kolom")
    const kids=[...el.children].filter(k=>!hidden(k)),ps={tabRight:false},runs=[];
    kids.forEach((k,i)=>{if(i)runs.push(new X.TextRun({children:[new X.Tab()]}));runs.push(...inline([k],c0,ps));});
    const o={children:runs};
    if(kids.length===3)o.tabStops=[{type:X.TabStopType.CENTER,position:Math.round(tabW/2)},{type:X.TabStopType.RIGHT,position:tabW}];
    else if(kids.length===2)o.tabStops=[{type:X.TabStopType.RIGHT,position:tabW}];
    const ld=X.LeaderType[[,,'DOT','HYPHEN','UNDERSCORE','MIDDLE_DOT'][el.dataset.ld]];
    if(ld&&o.tabStops)o.tabStops[el.dataset.ta==='c'?0:o.tabStops.length-1].leader=ld;
    if(st.rtl)o.bidirectional=true;
    return new X.Paragraph(o);
  }

  /* --- blok --- */
  const BLOCK=/^(P|H[1-6]|UL|OL|TABLE|DIV|BLOCKQUOTE|HR|PRE|SECTION|ARTICLE|FIGURE|CENTER|HEADER|FOOTER|MAIN|ASIDE|NAV)$/;
  const hasBlock=n=>[...n.children].some(k=>BLOCK.test(k.tagName));
  const tocs=[],tocBrk=[],bms=[],seqs=[],tocIds=new Set([...c.page.querySelectorAll('.toc:not([data-manual]) a[href^="#"],.tof a[href^="#"]')].map(a=>a.getAttribute('href').slice(1)));
  const HEAD={H1:X.HeadingLevel.HEADING_1,H2:X.HeadingLevel.HEADING_2,H3:X.HeadingLevel.HEADING_3,H4:X.HeadingLevel.HEADING_4,H5:X.HeadingLevel.HEADING_5,H6:X.HeadingLevel.HEADING_6};
  function blocks(node,c0){
    const out=[];let inl=[];
    const flush=()=>{if(inl.some(n=>n.nodeType===1||n.nodeValue.trim()))out.push(makePara(inl,c0,null));inl=[];};
    for(const n of node.childNodes){
      if(n.nodeType===3){inl.push(n);continue;}
      if(n.nodeType!==1||hidden(n))continue;
      if(BLOCK.test(n.tagName)){flush();out.push(...blockEl(n,c0));}else inl.push(n);
    }
    flush();return out;
  }
  function blockEl(n,c0){
    const t=n.tagName;
    if(t==='UL'||t==='OL'){const L=root.WordList,spec=L&&n.dataset.ls&&L.parse(n.dataset.ls);return spec?listLS(n,c0,spec):list(n,c0,0,t==='OL'?++st.ol:0);}
    if(t==='TABLE')return [table(n,c0)];
    if(t==='HR')return [new X.Paragraph({border:{bottom:{style:X.BorderStyle.SINGLE,size:6,color:'808080',space:1}},spacing:{after:120}})];
    if((n.classList.contains('toc')&&!n.dataset.manual)||n.classList.contains('tof')){
      /* pemisah halaman yang tertunda harus jatuh tepat sebelum daftar isi */
      const i=tocs.push(n)-1;tocBrk[i]=!!st.pendingBreak;st.pendingBreak=false;
      return [new X.Paragraph({children:[new X.TextRun('@@ALTOC'+i+'@@')]})];}
    if(n.classList.contains('sec'))return [new X.Paragraph({children:[new X.TextRun('\uE000SEC:'+n.dataset.sec)]})];
    if(n.classList.contains('pb')){st.pendingBreak=true;return [];}
    if(n.classList.contains('cb'))return [new X.Paragraph({children:[new X.ColumnBreak()]})];
    if(t==='PRE'){
      return n.textContent.replace(/\n$/,'').split('\n').map(l=>new X.Paragraph({spacing:{after:0},children:[new X.TextRun({text:l,font:'Courier New',size:20})]}));
    }
    if(t==='DIV'&&n.style.display==='flex')return [flexPara(n,c0)];
    if(/^H[1-6]$/.test(t)){
      if(!n.id||!tocIds.has(n.id))return [makePara(n.childNodes,c0,n,{heading:HEAD[t]})];
      /* judul yang dirujuk daftar isi: tandai untuk diberi bookmark */
      const mk=n.ownerDocument.createTextNode('@@ALBM'+(bms.push(n.id)-1)+'@@');n.insertBefore(mk,n.firstChild);
      const p=makePara(n.childNodes,c0,n,{heading:HEAD[t]});mk.remove();return [p];
    }
    if(t==='P'&&n.classList.contains('cap')&&!hasBlock(n)){
      /* keterangan: nomornya jadi field SEQ agar Word (dan Alethra) bisa memperbarui */
      const b=n.querySelector(':scope>b'),m=b&&/^(.*[\s\-.:—–])?([^\s\-.:—–]+)$/.exec(b.textContent),lama=b&&b.textContent;
      const mk=tocIds.has(n.id)&&n.ownerDocument.createTextNode('@@ALBM'+(bms.push(n.id)-1)+'@@');if(mk)n.insertBefore(mk,n.firstChild);
      if(m)b.textContent='@@ALSQ'+(seqs.push({pre:m[1]||'',no:m[2],label:n.dataset.l||'Gambar',f:n.dataset.f})-1)+'@@';
      const p=makePara(n.childNodes,c0,n,{});if(m)b.textContent=lama;if(mk)mk.remove();return [p];
    }
    if((t==='P'||t==='BLOCKQUOTE'||t==='DIV'||t==='CENTER')&&!hasBlock(n)){
      const extra={};if(t==='CENTER')extra.alignment=X.AlignmentType.CENTER;
      return [makePara(n.childNodes,c0,n,extra)];
    }
    return blocks(n,ctxFor(n,c0));
  }

  /* --- daftar --- */
  const bullets=['•','o','▪'];
  function list(el,c0,lvl,inst){
    const ordered=el.tagName==='OL',out=[],level=Math.min(lvl,8);
    const numbering=()=>({reference:ordered?'ol':'ul',level,...(ordered?{instance:inst}:{})});
    for(const li of el.children){
      if(/^(UL|OL)$/.test(li.tagName)){out.push(...list(li,c0,lvl+1,li.tagName==='OL'?++st.ol:0));continue;}   /* hasil tombol indentasi */
      if(li.tagName!=='LI'||hidden(li))continue;
      const lc=ctxFor(li,c0);let group=[],first=true,any=false;
      const flush=()=>{
        if(group.some(n=>n.nodeType===1||n.nodeValue.trim())){
          out.push(makePara(group,lc,li,first?{numbering:numbering()}:{style:'ListParagraph',indent:{left:720+360*level}}));first=false;any=true;
        }
        group=[];
      };
      for(const n of li.childNodes){
        if(n.nodeType===1&&/^(UL|OL)$/.test(n.tagName)){flush();out.push(...list(n,lc,lvl+1,n.tagName==='OL'?++st.ol:0));any=true;}
        else if(n.nodeType===1&&/^(P|DIV)$/.test(n.tagName)&&!hidden(n)){flush();group=[...n.childNodes];flush();}
        else group.push(n);
      }
      flush();
      if(!any)out.push(makePara([],lc,li,{numbering:numbering()}));
    }
    return out;
  }

  /* daftar berformat (data-ls): tiap daftar punya definisi penomoran sendiri; data-start memulai definisi baru */
  function listLS(el,c0,spec){
    const out=[],carry=st.carry||(st.carry=root.WordList.carry()),refs=st.refs||(st.refs=new Map());
    const count=carry.from(el),sig=JSON.stringify(spec.map(l=>[l[0],l[1]]));
    let ref=el.dataset.cont&&refs.get(sig)||null;   /* daftar lanjutan memakai numId yang sama */
    const define=()=>{
      const start=Array.from({length:9},(_,i)=>count[i]??1);ref='ls'+listCfg.length;
      listCfg.push({reference:ref,levels:spec.map(([format,text,lg],i)=>({level:i,format,text,start:start[i],isLegalNumberingStyle:!!lg,alignment:X.AlignmentType.LEFT,
        style:{paragraph:{indent:{left:720+360*i,hanging:360}}}}))});
    };
    root.WordList.items(el,(li,d)=>{
      if(hidden(li))return;
      const jump=!!li.dataset.start;
      count[d]=jump?+li.dataset.start:(count[d]??0)+1;count.length=d+1;
      if(!ref||jump)define();
      let lc=c0;const up=[];for(let a=li;a&&a!==el;a=a.parentElement)up.unshift(a);up.forEach(a=>{lc=ctxFor(a,lc);});
      let group=[],first=true;
      const flush=()=>{
        if(group.some(n=>n.nodeType===1||n.nodeValue.trim())){
          out.push(makePara(group,lc,li,first?{numbering:{reference:ref,level:d}}:{style:'ListParagraph',indent:{left:720+360*d}}));first=false;}
        group=[];
      };
      for(const n of li.childNodes){
        if(n.nodeType===1&&/^(UL|OL)$/.test(n.tagName))flush();
        else if(n.nodeType===1&&/^(P|DIV)$/.test(n.tagName)&&!hidden(n)){flush();group=[...n.childNodes];flush();}
        else group.push(n);
      }
      flush();
      if(first)out.push(makePara([],lc,li,{numbering:{reference:ref,level:d}}));
    });
    carry.to(el,count);if(ref)refs.set(sig,ref);
    return out;
  }

  /* --- tabel --- */
  const BD={style:X.BorderStyle.SINGLE,size:4,color:'000000'};
  /* garis tepi sel dibaca dari gaya yang tampil (jenis, tebal, warna) */
  function cellBorders(cl){
    if(!cl.isConnected)return{top:BD,bottom:BD,left:BD,right:BD};
    const cs=getComputedStyle(cl),one=s=>{
      const bs=root.WordBorders&&root.WordBorders.read(cl,s);   /* gelombang, tebal-tipis, 3D, dst. */
      if(bs)return{style:bs[0],size:Math.max(2,Math.min(96,Math.round((+bs[1]||1)*6))),color:hex(bs[2])||'000000'};
      const st=cs['border'+s+'Style'],w=parseFloat(cs['border'+s+'Width'])||0;
      if(st==='none'||st==='hidden'||w<=0)return{style:X.BorderStyle.NONE,size:0,color:'auto'};
      const ty={dashed:X.BorderStyle.DASHED,dotted:X.BorderStyle.DOTTED,double:X.BorderStyle.DOUBLE}[st]||X.BorderStyle.SINGLE;
      return{style:ty,size:Math.max(2,Math.min(96,Math.round(w*6))),color:hex(cs['border'+s+'Color'])||'000000'};};
    return{top:one('Top'),bottom:one('Bottom'),left:one('Left'),right:one('Right')};
  }
  function table(el,c0){
    const rows=[...el.rows].filter(r=>!r.classList.contains('pgap'));if(!rows.length)return new X.Paragraph({});
    const grid=rows.map(r=>[...r.cells]);
    const ncols=Math.max(1,...grid.map(r=>r.reduce((a,cl)=>a+(cl.colSpan||1),0)));
    let widths=null;
    for(const r of grid){if(r.length===ncols&&r.every(cl=>(cl.rowSpan||1)===1)){const w=r.map(cl=>cl.getBoundingClientRect?cl.getBoundingClientRect().width:0);
      if(w.every(x=>x>0)){widths=w.map(x=>Math.round(x*TW));break;}}}
    if(!widths)widths=Array(ncols).fill(Math.floor(bodyW/ncols));
    const sum=widths.reduce((a,b)=>a+b,0);if(sum>bodyW)widths=widths.map(w=>Math.floor(w*bodyW/sum));
    let occ=Array(ncols).fill(0);
    const trs=rows.map(r=>{
      let ci=0;
      const row=new X.TableRow({
      tableHeader:r.parentNode&&r.parentNode.tagName==='THEAD'||rows.indexOf(r)<(+el.dataset.rep||0)||undefined,cantSplit:true,
      children:[...r.cells].map(cl=>{
        while(ci<ncols&&occ[ci]>0)ci++;
        const span=Math.max(1,cl.colSpan||1),cw=widths.slice(ci,ci+span).reduce((x,y)=>x+y,0);
        for(let k=0;k<span&&ci+k<ncols;k++)occ[ci+k]=Math.max(1,cl.rowSpan||1);
        ci+=span;
        const cc=ctxFor(cl,cl.tagName==='TH'?{...c0,bold:true}:c0);
        st.cell=(st.cell||0)+1;let ch=blocks(cl,cc);st.cell--;
        if(!ch.length||ch[ch.length-1]instanceof X.Table)ch.push(new X.Paragraph({spacing:{after:0}}));
        const dg=['d','u'].map(k=>{const v=cl.getAttribute&&cl.getAttribute('data-dg'+k);if(!v)return'';const[st,w,col]=v.split('|');
          return `<w:${k==='d'?'tl2br':'tr2bl'} w:val="${st==='solid'?'single':st}" w:sz="${Math.max(2,Math.min(96,Math.round((+w||1)*6)))}" w:space="0" w:color="${hex(col)||'000000'}"/>`;}).join('');
        if(dg)ch=[new X.Paragraph({children:[new X.TextRun(`@@ALDG${diags.push(dg)-1}@@`)]}),...ch];
        // tinggi paragraf di sel: tanpa jarak bawah bawaan agar sel tidak terlalu tinggi
        const bg=hex(cl.style.backgroundColor||(/^(#|rgb)/i.test(cl.style.background||'')?cl.style.background:''));
        const o={children:ch,width:{size:cw,type:X.WidthType.DXA},columnSpan:cl.colSpan>1?cl.colSpan:undefined,rowSpan:cl.rowSpan>1?cl.rowSpan:undefined,
          shading:bg?{type:X.ShadingType.CLEAR,fill:bg,color:'auto'}:undefined,
          verticalAlign:cl.style.verticalAlign==='middle'?X.VerticalAlign.CENTER:cl.style.verticalAlign==='bottom'?X.VerticalAlign.BOTTOM:X.VerticalAlign.TOP,
          borders:cellBorders(cl)};
        if(cl.style.paddingLeft){const tw=k=>Math.max(0,Math.round((len(cl.style['padding'+k])||0)*TW));
          o.margins={marginUnitType:X.WidthType.DXA,top:tw('Top'),bottom:tw('Bottom'),left:tw('Left'),right:tw('Right')};}
        return new X.TableCell(o);
      })
    });
      occ=occ.map(v=>Math.max(0,v-1));
      return row;
    });
    const o={rows:trs,columnWidths:widths,width:{size:widths.reduce((a,b)=>a+b,0),type:X.WidthType.DXA},layout:X.TableLayoutType.FIXED};
    if(el.dataset.free&&el.style.marginLeft!=='auto'){
      const xs={l:'LEFT',c:'CENTER',r:'RIGHT'}[el.dataset.xs],gap=Math.round((+(el.dataset.td??12))*TW);
      o.float={horizontalAnchor:X.TableAnchorType.MARGIN,verticalAnchor:X.TableAnchorType.TEXT,...(xs?{relativeHorizontalPosition:X.RelativeHorizontalPosition[xs]}:{absoluteHorizontalPosition:Math.round((+(el.dataset.tx??len(el.style.marginLeft))||0)*TW)}),absoluteVerticalPosition:Math.max(1,Math.round((len(el.style.marginTop)||0)*TW)),leftFromText:gap,rightFromText:gap,bottomFromText:120};
    }else if(el.style.marginLeft==='auto'&&el.style.marginRight==='auto')o.alignment=X.AlignmentType.CENTER;
    else if(el.style.marginLeft==='auto')o.alignment=X.AlignmentType.RIGHT;
    else{const ind=len(el.style.marginLeft);if(ind>0)o.indent={size:Math.round(ind*TW),type:X.WidthType.DXA};}
    return new X.Table(o);
  }

  /* --- header / footer --- */
  function hf(html,Cls){
    if(!html)return undefined;
    const box=doc0.createElement('div');box.innerHTML=html;
    if(!box.textContent.replace(/[#\s ]/g,'')&&!box.querySelector('img,.pn,.pt'))return undefined;
    tabW=contentW;const ch=blocks(box,{size:20,color:'555555'});tabW=bodyW;
    st.pendingBreak=false;
    return ch.length?new Cls({children:ch}):undefined;
  }

  /* --- isi dokumen --- */
  const body=blocks(page,{});
  const bodyShadows=shadows.slice();
  st.pendingBreak=false;
  if(!body.length)body.push(new X.Paragraph({}));
  const header=hf(c.hdr,X.Header),footer=hf(c.ftr,X.Footer);

  /* --- gaya, penomoran, bagian --- */
  const hc=hex(D.hc)||'2F5496',ps=Math.round((+D.ps||0)*20),line=Math.round((+D.lh||1)*240);
  const lvls=(ordered)=>Array.from({length:9},(_,i)=>({
    level:i,format:ordered?[X.LevelFormat.DECIMAL,X.LevelFormat.LOWER_LETTER,X.LevelFormat.LOWER_ROMAN][i%3]:X.LevelFormat.BULLET,
    text:ordered?`%${i+1}.`:bullets[i%3],alignment:X.AlignmentType.LEFT,
    style:{paragraph:{indent:{left:720+360*i,hanging:360}},...(ordered?{}:{run:{font:i%3===1?'Courier New':undefined}})}
  }));
  const hs=(size,color,before,x)=>{const run={font:D.h,size,color},paragraph={spacing:{before,after:0},keepNext:true,keepLines:true};
    if(x){Object.assign(run,ssRun(x));if(x.al)paragraph.alignment=AL[x.al];
      const bd=k=>({style:X.BorderStyle.SINGLE,size:6,color:ssCol(k),space:1});
      if(x.bb)paragraph.border={bottom:bd(x.bb)};if(x.tb)paragraph.border={top:bd(x.tb),bottom:bd(x.tb)};
      if(x.bg)paragraph.shading={type:X.ShadingType.CLEAR,color:'auto',fill:x.bg==='tint'?ssTint():ssCol(x.bg)};}
    return{run,paragraph};};
  const pageProps={
    size:{width:paper[0],height:paper[1],orientation:cfg.land?X.PageOrientation.LANDSCAPE:X.PageOrientation.PORTRAIT},
    margin:{top:mTw[0],right:mTw[1],bottom:mTw[2],left:mTw[3],header:cfg.hfd?Math.round(cfg.hfd[0]*TW):709,footer:cfg.hfd?Math.round(cfg.hfd[1]*TW):709,gutter:gut}
  };
  if(c.border&&c.border.style){
    const bs=({solid:'SINGLE',double:'DOUBLE',dashed:'DASHED',groove:'THREE_D_ENGRAVE'})[c.border.style]||'SINGLE';
    const b={style:X.BorderStyle[bs],size:Math.max(2,Math.round((c.border.w||1)*6)),color:hex(c.border.color)||'2B579A'},sp=k=>({...b,space:Math.min(31,Math.round(c.border.pt?c.border.pt[k]:24))});
    pageProps.borders={pageBorders:{display:X.PageBorderDisplay.ALL_PAGES,offsetFrom:X.PageBorderOffsetFrom.PAGE},
      pageBorderTop:sp('t'),pageBorderRight:sp('r'),pageBorderBottom:sp('b'),pageBorderLeft:sp('l')};
  }
  const props={page:pageProps};
  if(cfg.va)props.verticalAlign=cfg.va;if(cfg.sect)props.type=cfg.sect;
  if(colCount>1){
    props.column={count:colCount,space:colSpace,equalWidth:!colf,separate:!!cfg.sep};
    if(colf)props.column.children=colf.map((k,i)=>new X.Column({width:Math.floor((contentW-colSpace*(colCount-1))*k),space:i<colCount-1?colSpace:0}));
  }
  if(c.lineNumbers){const L=cfg.lnum||{};
    props.lineNumbers={countBy:1,restart:X.LineNumberRestartFormat[{page:'NEW_PAGE',sect:'NEW_SECTION'}[c.lineNumbers]||'CONTINUOUS'],distance:Math.round((L.from??0.2)*567),...(L.start>1&&{start:L.start-1})};
  }
  const section={properties:props,children:body};
  const x=c.hfx||{},hs1={},fs1={};
  const put=(o,k,p)=>{if(p)o[k]=p;};
  put(hs1,'default',header);put(fs1,'default',footer);
  if(x.t){props.titlePage=true;put(hs1,'first',hf(x.h1,X.Header));put(fs1,'first',hf(x.f1,X.Footer));}
  if(x.e){put(hs1,'even',hf(x.h2,X.Header));put(fs1,'even',hf(x.f2,X.Footer));}
  section.headers=hs1;section.footers=fs1;
  /* header/footer milik section 2 dst.: dibuat lewat section bantu, referensinya dipindahkan oleh brkSave.
     Yang tertaut tidak diberi referensi, sehingga Word mewarisinya dari section sebelumnya. */
  const marks=[...c.page.querySelectorAll('.sec[data-sec]')],bantu=[];
  if(marks.some(m=>Object.keys(m.dataset).some(k=>/^hf[hf][12]?$/.test(k))))marks.forEach(m=>{
    const h={},f={},own=(k,o,type,Cls)=>{const html=m.dataset['hf'+k];if(html!==undefined)o[type]=hf(html,Cls)||new Cls({children:[new X.Paragraph({})]});};
    own('h',h,'default',X.Header);own('f',f,'default',X.Footer);
    if(x.t){own('h1',h,'first',X.Header);own('f1',f,'first',X.Footer);}
    if(x.e){own('h2',h,'even',X.Header);own('f2',f,'even',X.Footer);}
    bantu.push({properties:{page:pageProps},headers:h,footers:f,children:[new X.Paragraph({})]});
  });

  const docOpts={
    creator:'Office Web',title:(c.name||'Dokumen').replace(/\.docx$/i,''),
    styles:{default:{
      listParagraph:{paragraph:{contextualSpacing:true}},
      document:{run:{font:D.b,size:SSX?SSX.b[2]*2:22},paragraph:{spacing:{after:ps,line,lineRule:X.LineRuleType.AUTO},...(SSX&&SSX.b[3]?{alignment:AL[SSX.b[3]]}:{})}},
      heading1:hs(32,hc,240,SSX&&SSX.h1),heading2:hs(26,hc,40,SSX&&SSX.h2),heading3:hs(24,'1F3763',40,SSX&&SSX.h3)
    }},
    numbering:{config:[{reference:'ul',levels:lvls(false)},{reference:'ol',levels:lvls(true)},...listCfg]},
    sections:[section,...bantu],
    evenAndOddHeaderAndFooters:!!x.e
  };
  const hy=cfg.hyph;if(hy)docOpts.hyphenation={autoHyphenation:!!hy.auto,doNotHyphenateCaps:!hy.caps,hyphenationZone:Math.round((hy.zone||0.63)*567),...(hy.limit&&{consecutiveHyphenLimit:hy.limit})};
  const pc=hex(c.pageColor);if(pc)docOpts.background={color:pc};
  if(cms.length)docOpts.comments={children:cms};
  if(WS)for(const s of WL.filter(s=>s.t==='n'&&s.multi>=0))if([...c.page.querySelectorAll('li')].some(li=>WS.listMatch(li,s.name)))used.add(s);
  let blob=await X.Packer.toBlob(new X.Document(docOpts));
  if(used.size&&(c.JSZip||root.JSZip)){const J=c.JSZip||root.JSZip,z=await J.loadAsync(await blob.arrayBuffer());await WS.save(z,used);
    blob=await z.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',compression:'DEFLATE'});}
  const tbLists=[];
  if(!seqs.length&&!tocs.length&&!dts.length&&!diags.length&&!eqs.length&&!shps.length&&!tights.length&&!fxs.length&&!chs.length&&!bodyShadows.some(Boolean)&&!pps.length&&!cfg.typo&&!c.page.textContent.includes('\u00ad'))return blob;
  /* pulihkan rumus: ganti run token dengan <m:oMath>/<m:oMathPara> asli di document.xml */
  const JS=c.JSZip||root.JSZip;if(!JS)return blob;
  const zip=await JS.loadAsync(await blob.arrayBuffer());
  const f=zip.file('word/document.xml');if(!f)return blob;
  let k=0;
  const xml=(await f.async('string')).replace(/<\/pic:spPr>/g,()=>(bodyShadows[k++]||'')+'</pic:spPr>').replace(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?@@ALEQ(\d+)@@(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g,
    (m,i)=>eqs[+i]?eqs[+i].replace(/^<\?xml[^>]*\?>\s*/,''):m);
  /* garis diagonal: paragraf penanda dibuang, garisnya dimasukkan ke tcBorders sel tersebut */
  let dx=xml;
  diags.forEach((dg,i)=>{const at=dx.indexOf(`@@ALDG${i}@@`);if(at<0)return;
    const a=Math.max(dx.lastIndexOf('<w:p>',at),dx.lastIndexOf('<w:p ',at)),b=dx.indexOf('</w:p>',at)+6,head=dx.slice(0,a),end=head.lastIndexOf('</w:tcBorders>');
    dx=(end<0?head:head.slice(0,end)+dg+head.slice(end))+dx.slice(b);});
  /* tanggal otomatis: run token -> field DATE (badan, header, dan footer) */
  const xq=t=>String(t).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  const dtFields=x=>x.replace(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?@@ALDT(\d+)@@(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g,(m,i)=>{
    const t=dts[+i];if(!t)return m;const lang=`<w:lang w:val="${t.lang}"/>`,pr=(m.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)||['<w:rPr></w:rPr>'])[0].replace('</w:rPr>',lang+'</w:rPr>');
    return `<w:fldSimple w:instr="${xq(` DATE \\@ "${t.fmt.replace('am/pm','AM/PM')}" `)}"><w:r>${pr}<w:t xml:space="preserve">${xq(t.text)}</w:t></w:r></w:fldSimple>`;});
  if(dts.length)for(const g of zip.file(/^word\/(header|footer)\d*\.xml$/))zip.file(g.name,dtFields(await g.async('string')));
  dx=dtFields(dx);
  const seqId=l=>String(l).replace(/\s+/g,'_').replace(/["\\]/g,'');
  dx=dx.replace(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?@@ALSQ(\d+)@@(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g,(m,i)=>{
    const q=seqs[+i],pr=(m.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)||[''])[0],run=t=>`<w:r>${pr}<w:t xml:space="preserve">${xq(t)}</w:t></w:r>`;
    const fmt={a:'alphabetic',A:'ALPHABETIC',i:'roman',I:'Roman'}[q.f]||'ARABIC';
    return (q.pre?run(q.pre):'')+`<w:fldSimple w:instr="${xq(` SEQ ${seqId(q.label)} \\* ${fmt} `)}">${run(q.no)}</w:fldSimple>`;});
  const chFix=x=>x.replace(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?@@ALCH(\d+)@@(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g,(m,i)=>{
    const o=chs[+i];if(!o)return m;const pr=(m.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)||['<w:rPr></w:rPr>'])[0];
    return o.ruby?root.WordChar.rubyXML(pr,o):root.WordChar.encXML(pr,o);});
  if(chs.length)for(const g of zip.file(/^word\/(header|footer)\d*\.xml$/))zip.file(g.name,chFix(await g.async('string')));
  dx=ppFix(chFix(dx));
  if(tocs.length){
    /* daftar isi ditulis sebagai field TOC asli, sehingga Word (dan Alethra) bisa memperbaruinya */
    const bmName=id=>id.startsWith('_Toc')?id:'_Toc_'+id;
    dx=dx.replace(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?@@ALBM(\d+)@@(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g,
      (m,i)=>`<w:bookmarkStart w:id="${9000+ +i}" w:name="${xq(bmName(bms[+i]))}"/><w:bookmarkEnd w:id="${9000+ +i}"/>`);
    const sec=dx.slice(dx.lastIndexOf('<w:sectPr')),num=re=>+(re.exec(sec)||[])[1]||0;
    const width=(num(/<w:pgSz [^>]*w:w="(\d+)"/)||11906)-(num(/<w:pgMar [^>]*w:left="(\d+)"/)||1440)-(num(/<w:pgMar [^>]*w:right="(\d+)"/)||1440);
    const used=new Set();
    const fc=t=>`<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`,it=t=>`<w:r><w:instrText xml:space="preserve"> ${xq(t)} </w:instrText></w:r>`;
    const tocXML=(el,n)=>{
      let o={};try{o=JSON.parse(el.dataset.o);}catch(e){}
      const brk=tocBrk[n]?'<w:pageBreakBefore/>':'';
      const gbr=el.classList.contains('tof');if(gbr)o={label:el.dataset.l||'Gambar',...o};
      const ps=[...el.querySelectorAll(':scope>p')],tp=ps[0],title=ps[0]&&ps[0].firstElementChild&&ps[0].firstElementChild.tagName==='B'&&!ps[0].classList.contains('tl')?ps.shift().textContent:'';
      const lvls=Object.keys(o.map||{1:1,2:2,3:3}).map(Number),leader={dashed:'hyphen',solid:'underscore',none:'none'}[o.leader]||'dot';
      const rows=ps.map((p,i)=>{
        const lv=Math.min(9,Math.round((parseFloat(p.style.marginLeft)||0)/20)+1);if(!gbr)used.add(lv);
        const last=p.lastElementChild,no=p.classList.contains('tl')&&last&&last.tagName==='SPAN'?last.textContent:'';
        const a=p.querySelector('a[href^="#"]'),name=a&&bmName(a.getAttribute('href').slice(1));
        const copy=p.cloneNode(true);if(no)copy.lastElementChild.remove();
        const f=(p.style.fontFamily||'').split(',')[0].replace(/["']/g,'').trim(),pt=parseFloat(p.style.fontSize);
        const rpr='<w:rPr>'+(f?`<w:rFonts w:ascii="${xq(f)}" w:hAnsi="${xq(f)}" w:cs="${xq(f)}"/>`:'')+(p.style.fontWeight==='700'?'<w:b/>':'')+(p.style.fontStyle==='italic'?'<w:i/>':'')+
          '<w:noProof/>'+(pt?`<w:sz w:val="${Math.round(pt*2)}"/><w:szCs w:val="${Math.round(pt*2)}"/>`:'')+'</w:rPr>';
        const run=x=>`<w:r>${rpr}${x}</w:r>`;
        let body=run(`<w:t xml:space="preserve">${xq(copy.textContent.trim())}</w:t>`);
        if(no)body+=run('<w:tab/>')+(name?fc('begin')+it(`PAGEREF ${name} \\h`)+fc('separate'):'')+run(`<w:t>${xq(no)}</w:t>`)+(name?fc('end'):'');
        return `<w:p><w:pPr><w:pStyle w:val="${gbr?'TableofFigures':'TOC'+lv}"/>${gbr&&!i?brk:''}<w:tabs><w:tab w:val="right" w:leader="${leader}" w:pos="${width}"/></w:tabs></w:pPr>`+
          (i?'':fc('begin')+it(gbr?`TOC${o.link===false?'':' \\h'} \\z${o.nums===false?' \\n':''} \\${o.incl===false?'a':'c'} "${seqId(o.label)}"`
            :`TOC \\o "${Math.min(...lvls)}-${Math.max(...lvls)}"${o.link===false?'':' \\h'} \\z \\u`)+fc('separate'))+
          (name?`<w:hyperlink w:anchor="${xq(name)}" w:history="1">${body}</w:hyperlink>`:body)+'</w:p>';
      }).join('');
      if(!rows)return brk?`<w:p><w:pPr>${brk}</w:pPr></w:p>`:'';
      if(gbr)return rows+`<w:p>${fc('end')}</w:p>`;
      /* tampilan judul daftar isi (rata, font, ukuran, warna) ikut disimpan */
      let thead='';
      if(title){const s=tp.style,jc={center:'center',right:'right'}[s.textAlign],f=(s.fontFamily||'').split(',')[0].replace(/["']/g,'').trim(),pt=parseFloat(s.fontSize);
        const c=(s.color.match(/\d+/g)||[]).slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join('').toUpperCase();
        thead=`<w:p><w:pPr><w:pStyle w:val="TOCHeading"/>${brk}${jc?`<w:jc w:val="${jc}"/>`:''}</w:pPr><w:r><w:rPr>${f?`<w:rFonts w:ascii="${xq(f)}" w:hAnsi="${xq(f)}" w:cs="${xq(f)}"/>`:''}<w:b/>${c?`<w:color w:val="${c}"/>`:''}${pt?`<w:sz w:val="${Math.round(pt*2)}"/>`:''}</w:rPr><w:t xml:space="preserve">${xq(title)}</w:t></w:r></w:p>`;}
      return `<w:sdt><w:sdtPr><w:id w:val="${700100+n}"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>`+
        thead+(title||!brk?rows:rows.replace('<w:pStyle w:val="TOC'+[...used][0]+'"/>',m=>m+brk))+`<w:p>${fc('end')}</w:p></w:sdtContent></w:sdt>`;};
    dx=dx.replace(/<w:p(?: [^>]*)?>(?:(?!<\/w:p>)[\s\S])*?@@ALTOC(\d+)@@(?:(?!<\/w:p>)[\s\S])*?<\/w:p>/g,(m,i)=>tocXML(tocs[+i],+i));
    const sf=zip.file('word/styles.xml');
    if(sf){let y=await sf.async('string'),add='';
      const style=(id,name,ppr,rpr)=>{if(!y.includes(`w:styleId="${id}"`))add+=`<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr>${ppr}</w:pPr><w:rPr>${rpr}</w:rPr></w:style>`;};
      if(tocs.some(t=>t.classList.contains('tof')))style('TableofFigures','table of figures','<w:spacing w:after="0"/>','');
      style('TOCHeading','TOC Heading','<w:keepNext/>','<w:b/><w:sz w:val="28"/>');
      used.forEach(l=>style('TOC'+l,'toc '+l,`<w:spacing w:after="100"/><w:ind w:left="${(l-1)*220}"/>`,''));
      zip.file('word/styles.xml',y.replace('</w:styles>',()=>add+'</w:styles>'));}
  }
  dx=dx.replace(/(<w:t(?: [^>]*)?>)([^<]*\u00ad[^<]*)(<\/w:t>)/g,(m,a,t,b)=>a+t.replace(/\u00ad/g,'</w:t><w:softHyphen/><w:t xml:space="preserve">')+b);
  /* Opsi > Tipografi: word/settings.xml */
  const ty=cfg.typo,sf=ty&&zip.file('word/settings.xml');
  if(sf){const lang=/^(zh-CN|zh-TW|ja-JP|ko-KR)$/.test(ty.lang)?ty.lang:'zh-CN';
    let y=(await sf.async('string')).replace(/<w:(noPunctuationKerning|characterSpacingControl|strictFirstAndLastChars|noLineBreaksAfter|noLineBreaksBefore)\b[^>]*\/>/g,'');
    const add=(ty.kern==='latin'?'<w:noPunctuationKerning/>':'')+`<w:characterSpacingControl w:val="${ty.comp==='punct'?'compressPunctuation':'doNotCompress'}"/>`+
      (ty.level==='strict'?'<w:strictFirstAndLastChars/>':'')+(ty.level==='custom'?`<w:noLineBreaksAfter w:lang="${lang}" w:val="${xq(ty.end||'')}"/><w:noLineBreaksBefore w:lang="${lang}" w:val="${xq(ty.start||'')}"/>`:'');
    y=y.includes('<w:compat')?y.replace(/<w:compat\b/,h=>add+h):y.replace('</w:settings>',()=>add+'</w:settings>');
    zip.file('word/settings.xml',y);}
  zip.file('word/document.xml',dx.replace(/<wp:anchor[\s\S]*?<\/wp:anchor>/g,d=>{const t=tights.find(t=>d.includes(`name="${t[0]}"`));if(!t)return d;const n=t[1]==='tight'?'wp:wrapTight':'wp:wrapThrough';
    return d.replace(/<wp:wrapSquare[^>]*\/>/,`<${n} wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></${n}>`);}).replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g,d=>{
    const m=/name="ALSHAPE(\d+)"/.exec(d);if(!m)return d;
    const p=shps[+m[1]];
    /* pengaturan teks disimpan di descr agar terbaca lagi utuh */
    const ta=p.txt||p.tb||p.canvas||p.cv?[p.txt,p.ts,p.tc,p.to,p.tfx,p.tdir,p.tal,p.tow,p.tod,p.tsh,p.trf,p.tgl,p.tbv,p.tr3,p.twp,p.tb,p.canvas,p.cvid,p.cv,p.cx2,p.cy2,p.txr,p.tha,p.txp]:null,ex={};
    'sh rf se sdc sdt sds sdb sda sdd rft rfs rfb rfd glt bw bh bbv bbw bbh dpc dps ctc cts mat lit lita rx ry rz rp ktf dfg norot fit ml mr mt mb nowrap atitle adesc tct tot tocap tojn tsh trf tgl tbv tr3 tsdc tsdt tsds tsdb tsda tsdd trft trfs trfb trfd tglt tse tbw tbh tbbv tbbw tbbh tdpc tdps tctc tcts tmat tlit tlita trx try trz trp tktf tdfg'.split(' ').forEach(k=>{if(p[k])ex[k]=p[k];});
    if(ta&&p.adesc)ex.a=ta;
    else if(ta)d=d.replace(/(<wp:docPr[^>]*?) descr="[^"]*"/,(a,h)=>`${h} descr="altext:${encodeURIComponent(JSON.stringify(ta))}"`);
    const more=Object.keys(ex).length?'|'+encodeURIComponent(JSON.stringify(ex)):'';
    return d.replace(m[0],`name="Bentuk:${p.k}${more}"`).replace(/<a:graphic[ >][\s\S]*<\/a:graphic>/,()=>shapeXML(p,(/r:embed="([^"]+)"/.exec(d)||[])[1]));
  }));
  if(fxs.length){
    /* efek teks: penanda rStyle diganti elemen w14 di akhir rPr (badan, header, footer) */
    for(const name of Object.keys(zip.files).filter(n=>/^word\/(document|header\d*|footer\d*)\.xml$/.test(n))){
      let x=await zip.file(name).async('string');
      if(!x.includes('w:val="ALFX'))continue;
      x=x.replace(/<w:rPr>((?:(?!<\/w:rPr>)[\s\S])*?)<\/w:rPr>/g,(m,in_)=>{
        const k=/<w:rStyle w:val="ALFX(\d+)"\/>/.exec(in_);return k?`<w:rPr>${in_.replace(k[0],'')}${fxs[+k[1]]}</w:rPr>`:m;});
      x=x.replace(/<w:(document|hdr|ftr)( [^>]*)?>/,(m,tag,at='')=>{
        if(!/xmlns:w14=/.test(at))at+=' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
        if(!/xmlns:mc=/.test(at))at+=' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
        const ig=/mc:Ignorable="([^"]*)"/.exec(at);
        if(!ig)at+=' mc:Ignorable="w14"';else if(!/\bw14\b/.test(ig[1]))at=at.replace(ig[0],`mc:Ignorable="${ig[1]} w14"`);
        return `<w:${tag}${at}>`;});
      zip.file(name,x);
    }
  }
  /* daftar di kotak teks: daftar otomatis Word di numbering.xml */
  const nf=tbLists.length&&zip.file('word/numbering.xml');
  if(nf){
    let abs='',nums='';
    tbLists.forEach((used,i)=>{const id=9001+i,base=Object.values(used)[0];
      abs+=`<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${Array.from({length:9},(_,lv)=>{const[f,t]=window.WordTxList(used[lv]||base,lv);
        return`<w:lvl w:ilvl="${lv}"><w:start w:val="1"/><w:numFmt w:val="${f}"/><w:lvlText w:val="${t}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${360*(lv+1)}" w:hanging="360"/></w:pPr></w:lvl>`;}).join('')}</w:abstractNum>`;
      nums+=`<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`;});
    let x=await nf.async('string');const at=x.search(/<w:num[ >]/);
    x=at<0?x.replace('</w:numbering>',abs+nums+'</w:numbering>'):(x.slice(0,at)+abs+x.slice(at)).replace('</w:numbering>',nums+'</w:numbering>');
    zip.file('word/numbering.xml',x);
  }
  return zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',compression:'DEFLATE'});
}

/* ======================================================================
   BACA: .docx -> header, footer, tata letak halaman
   ====================================================================== */
async function readDocx(buf,JSZip,DP){
  DP=DP||root.DOMParser;
  const zip=await JSZip.loadAsync(buf);
  const parse=async p=>{const f=zip.file(p);return f?new DP().parseFromString(await f.async('string'),'application/xml'):null;};
  const kids=(el,name)=>[...el.childNodes].filter(n=>n.nodeType===1&&n.localName===name);
  const kid=(el,name)=>kids(el,name)[0]||null;
  const wa=(el,a)=>el?el.getAttributeNS(W_NS,a)||el.getAttribute('w:'+a):null;
  const rels=async part=>{
    const d=await parse(part);const m={};
    if(d)[...d.getElementsByTagName('Relationship')].forEach(r=>{m[r.getAttribute('Id')]=r.getAttribute('Target');});
    return m;
  };
  const resolve=(base,target)=>{   // base: 'word/header1.xml'
    if(target.startsWith('/'))return target.slice(1);
    const parts=base.split('/').slice(0,-1);
    for(const seg of target.split('/')){if(seg==='..')parts.pop();else if(seg!=='.')parts.push(seg);}
    return parts.join('/');
  };
  const res={hdr:'',ftr:'',hf:{},size:null,land:false,m:null,cols:1};
  const doc=await parse('word/document.xml');if(!doc)return res;
  const bodyEl=doc.getElementsByTagNameNS(W_NS,'body')[0];if(!bodyEl)return res;
  const sect=kid(bodyEl,'sectPr')||[...doc.getElementsByTagNameNS(W_NS,'sectPr')].pop();
  if(!sect)return res;

  /* tata letak halaman */
  const pgSz=kid(sect,'pgSz'),pgMar=kid(sect,'pgMar'),cols=kid(sect,'cols');
  if(pgSz){
    const w=+wa(pgSz,'w'),h=+wa(pgSz,'h');
    if(w&&h){
      const pw=Math.min(w,h),ph=Math.max(w,h);let best=null,bd=1e9;
      for(const k in PAPER){const d=Math.abs(PAPER[k][0]-pw)+Math.abs(PAPER[k][1]-ph);if(d<bd){bd=d;best=k;}}
      res.size=best;if(bd>200){res.size='custom';res.cw=Math.round(pw/TW);res.ch=Math.round(ph/TW);}
     res.land=wa(pgSz,'orient')==='landscape'||w>h;
    }
  }
  if(pgMar){const g=a=>Math.round(Math.abs(+wa(pgMar,a)||0)/TW);res.m=[g('top'),g('right'),g('bottom'),g('left')];res.gut=g('gutter');res.hfd=[g('header'),g('footer')];}
  const lnt=kid(sect,'lnNumType');
  if(lnt&&+wa(lnt,'countBy')>0){const d=wa(lnt,'distance');
    res.ln={newPage:'page',newSection:'sect',continuous:'1'}[wa(lnt,'restart')||'newPage'];
    res.lnum={start:(+wa(lnt,'start')||0)+1,from:d?+d/567:0.2};}
  if(cols&&+wa(cols,'num')>1){
    res.cols=Math.min(4,+wa(cols,'num'));
    const kol=kids(cols,'col'),sp=wa(cols,'space')||(kol[0]&&wa(kol[0],'space'));
    res.gap=sp!=null&&sp!==''?+sp/TW:47.24;res.sep=/^(1|true|on)$/.test(wa(cols,'sep')||'');
    const lb=kol.map(k=>+wa(k,'w')),sum=lb.reduce((a,b)=>a+b,0);
    if(/^(0|false|off)$/.test(wa(cols,'equalWidth')||'')&&lb.length===res.cols&&sum>0)res.colf=lb.map(v=>v/sum);
  }
  /* dokumen ber-section: jenis awal section diambil dari section pertama */
  const va=kid(sect,'vAlign'),ty=kid(doc.getElementsByTagNameNS(W_NS,'sectPr')[0]||sect,'type');if(va)res.va=wa(va,'val');if(ty)res.sect=wa(ty,'val');
  const td=kid(sect,'textDirection'),tv=td?wa(td,'val'):'';if(/^(tbRl|rl)/.test(tv))res.tdir='ea';else if(/^(lrTbV|tbV)/.test(tv))res.tdir='ea270';

  /* header & footer (tipe "default") */
  const docRels=await rels('word/_rels/document.xml.rels');
  const esc=t=>t.replace(/[&<>]/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[ch]));
  const MIME={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',bmp:'image/bmp'};
  async function partHTML(refEl){
    if(!refEl)return '';
    const rid=refEl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||refEl.getAttribute('r:id');
    const target=docRels[rid];if(!target)return '';
    const path=resolve('word/document.xml',target),xml=await parse(path);if(!xml)return '';
    const prels=await rels(path.replace(/([^/]+)$/,'_rels/$1.rels'));
    const imgs={};
    for(const id in prels){
      const ext=(prels[id].split('.').pop()||'').toLowerCase();
      if(MIME[ext]){const f=zip.file(resolve(path,prels[id]));if(f)imgs[id]='data:'+MIME[ext]+';base64,'+await f.async('base64');}
    }
    const on=v=>v!==null&&v!=='0'&&v!=='false'&&v!=='none';
    const rpr=run=>{
      const p=kid(run,'rPr');if(!p)return {tags:[],css:[]};const tags=[],css=[];
      const b=kid(p,'b'),i=kid(p,'i'),u=kid(p,'u'),s=kid(p,'strike'),col=kid(p,'color'),sz=kid(p,'sz'),f=kid(p,'rFonts'),va=kid(p,'vertAlign');
      if(b&&on(wa(b,'val')??'1'))tags.push('b');if(i&&on(wa(i,'val')??'1'))tags.push('i');
      if(u&&on(wa(u,'val')))tags.push('u');if(s&&on(wa(s,'val')??'1'))tags.push('s');
      if(col&&/^[0-9a-f]{6}$/i.test(wa(col,'val')||''))css.push('color:#'+wa(col,'val'));
      if(sz&&+wa(sz,'val'))css.push('font-size:'+(+wa(sz,'val')/2)+'pt');
      if(f&&(wa(f,'ascii')))css.push(`font-family:'${wa(f,'ascii').replace(/['"]/g,'')}'`);
      if(va&&wa(va,'val')==='superscript')tags.push('sup');if(va&&wa(va,'val')==='subscript')tags.push('sub');
      return {tags,css};
    };
    const wrap=(html,run)=>{
      if(!html)return html;const {tags,css}=rpr(run);
      if(css.length)html=`<span style="${css.join(';')}">${html}</span>`;
      tags.forEach(t=>{html=`<${t}>${html}</${t}>`;});return html;
    };
    const FLD=(instr,run)=>{
      const tg=root.WordRead&&root.WordRead.dateField(instr,run);if(tg)return wrap(tg,run);
      if(/\bPAGE\b/i.test(instr)&&!/NUMPAGES|SECTIONPAGES/i.test(instr))return wrap('<span class="pn" contenteditable="false">#</span>',run);
      if(/NUMPAGES|SECTIONPAGES/i.test(instr))return wrap('<span class="pt" contenteditable="false">#</span>',run);
      return null;
    };
    function para(p){
      const segs=[''];let fld=null;
      const add=h=>{segs[segs.length-1]+=h;};
      const walk=el=>{
        for(const n of el.childNodes){
          if(n.nodeType!==1)continue;
          const ln=n.localName;
          if(ln==='r'){
            for(const c of n.childNodes){
              if(c.nodeType!==1)continue;const cn=c.localName;
              if(cn==='fldChar'){
                const ty=wa(c,'fldCharType');
                if(ty==='begin')fld={instr:'',skip:false,phase:'instr',run:n};
                else if(ty==='separate'&&fld){fld.phase='result';const h=FLD(fld.instr,fld.run);if(h){add(h);fld.skip=true;}}
                else if(ty==='end')fld=null;
              }else if(cn==='instrText'){if(fld)fld.instr+=c.textContent;}
              else if(fld&&(fld.phase==='instr'||fld.skip)){continue;}
              else if(cn==='t')add(wrap(esc(c.textContent).replace(/ {2}/g,' \u00a0'),n));
              else if(cn==='tab')segs.push('');
              else if(cn==='br'&&wa(c,'type')!=='page')add('<br>');
              else if(cn==='drawing'||cn==='pict'){
                const blip=c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main','blip')[0];
                const ext=c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing','extent')[0];
                const rid=blip&&(blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','embed')||blip.getAttribute('r:embed'));
                if(rid&&imgs[rid]){const wpx=ext?Math.round(+ext.getAttribute('cx')/9525):0,hpx=ext?Math.round(+ext.getAttribute('cy')/9525):0;
                  add(`<img src="${imgs[rid]}"${wpx?` style="width:${wpx}px;height:${hpx}px"`:''}>`);}
              }
            }
          }else if(ln==='fldSimple'){
            const h=FLD(wa(n,'instr')||'',n.getElementsByTagNameNS(W_NS,'r')[0]||n);
            if(h)add(h);else walk(n);
          }else if(/^(hyperlink|sdt|sdtContent|smartTag|ins|customXml)$/.test(ln))walk(n);
        }
      };
      walk(p);
      const pPr=kid(p,'pPr'),jc=pPr&&kid(pPr,'jc'),al=jc?({center:'center',right:'right',end:'right',both:'justify'})[wa(jc,'val')]:null;
      const isEmpty=h=>!h.replace(/<[^>]*>/g,'').trim()&&!/<img|class="p[nt]"/.test(h);
      if(segs.length===1){
        if(isEmpty(segs[0]))return '<div><br></div>';
        return `<div${al?` style="text-align:${al}"`:''}>${segs[0]}</div>`;
      }
      if(segs.every(isEmpty))return '<div><br></div>';
      if(segs.length===2&&isEmpty(segs[0]))return `<div style="text-align:center">${segs[1]}</div>`;
      if(segs.length===2||segs.length===3){
        const a=segs.length===2?['left','right']:['left','center','right'];
        const lt=[...p.getElementsByTagNameNS(W_NS,'tab')].find(t=>/^(dot|hyphen|underscore|middleDot)$/.test(wa(t,'leader')||'')),
          ld=lt?` data-ld="${{dot:2,hyphen:3,underscore:4,middleDot:5}[wa(lt,'leader')]}" data-ta="${wa(lt,'val')==='center'?'c':'r'}"`:'';
        return `<div${ld} style="display:flex">${segs.map((s,i)=>`<span style="flex:1;text-align:${a[i]}">${s}</span>`).join('')}</div>`;
      }
      return `<div>${segs.join('&emsp;')}</div>`;
    }
    const lines=[...xml.getElementsByTagNameNS(W_NS,'p')].filter(p=>{for(let a=p.parentNode;a;a=a.parentNode)if(a.localName==='txbxContent')return false;return true;}).map(para);
    while(lines.length&&lines[lines.length-1]==='<div><br></div>')lines.pop();
    while(lines.length&&lines[0]==='<div><br></div>')lines.shift();
    return lines.join('');
  }
  const semua=[...doc.getElementsByTagNameNS(W_NS,'sectPr')].filter(e=>e.parentNode.localName!=='sectPrChange');
  const pick=(name,type='default',sp=semua[0]||sect)=>kids(sp,name).find(r=>(wa(r,'type')||'default')===type);
  res.hdr=await partHTML(pick('headerReference'));
  res.ftr=await partHTML(pick('footerReference'));
  res.secs=[];
  for(const sp of semua.slice(1)){const own={};
    for(const[v,type]of[['','default'],['1','first'],['2','even']])for(const[t,name]of[['h','headerReference'],['f','footerReference']]){
      const ref=pick(name,type,sp);if(ref)own[t+v]=await partHTML(ref);}
    res.secs.push(own);}
  /* halaman pertama (titlePg di sectPr) dan genap (evenAndOddHeaders di settings.xml) */
  const flag=el=>!!el&&!/^(0|false|off)$/.test(wa(el,'val')||'');
  const set=await parse('word/settings.xml');
  const one=n=>set&&set.getElementsByTagNameNS(W_NS,n)[0],csc=one('characterSpacingControl'),before=one('noLineBreaksBefore'),afterB=one('noLineBreaksAfter'),
    tp={lang:(before&&wa(before,'lang'))||'zh-CN',level:before||afterB?'custom':flag(one('strictFirstAndLastChars'))?'strict':'std',kern:flag(one('noPunctuationKerning'))?'latin':'both',comp:csc&&/^compressPunctuation/.test(wa(csc,'val'))?'punct':'none'};
  if(before)tp.start=wa(before,'val');if(afterB)tp.end=wa(afterB,'val');
  const hz=one('hyphenationZone'),hl=one('consecutiveHyphenLimit');
  res.hyph=one('autoHyphenation')||one('doNotHyphenateCaps')||hz||hl?{auto:flag(one('autoHyphenation')),caps:!flag(one('doNotHyphenateCaps')),zone:hz?+(wa(hz,'val')/567).toFixed(2):0.63,limit:hl?+wa(hl,'val'):0}:null;
  res.typo=tp.level!=='std'||tp.comp!=='none'||tp.kern!=='both'?tp:null;
  res.hf.t=flag(kid(sect,'titlePg'));res.hf.e=flag(set&&set.getElementsByTagNameNS(W_NS,'evenAndOddHeaders')[0]);
  for(const [on,v,type] of [[res.hf.t,'1','first'],[res.hf.e,'2','even']])if(on){
    res.hf['h'+v]=await partHTML(pick('headerReference',type));res.hf['f'+v]=await partHTML(pick('footerReference',type));
  }
  return res;
}

root.WordDocx={toBlob,readDocx};
})(typeof window!=='undefined'?window:globalThis);
