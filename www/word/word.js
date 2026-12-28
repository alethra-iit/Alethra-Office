/* Word editor (gaya Word 2013). Mengekspos Apps.word.mount(root,{file,onHome}) */
(function(){
const CDN={
  mammoth:'lib/mammoth.browser.min.js',
  docx:'lib/docx.iife.js',
  jszip:'lib/jszip.min.js',
  xlsx:'lib/xlsx.full.min.js',
  textfx:'word/textfx.js',
  lists:'word/lists.js',
  docxio:'word/docx-io.js',docxread:'word/docx-read.js',clean:'word/sanitize.js',
  omml:'word/omml.js',
  eqedit:'word/eqedit.js'
};
const libs={};
/* katalog bentuk dipakai bersama Word, Excel, PowerPoint (word/shapes.js) */
const{SHP,SCAT,FLAT,OPEN,circ,star}=window.ShapeCat;
const DASH={sysDot:'2 3',sysDash:'6 3',dash:'8 5',dashDot:'8 4 2 4',lgDash:'18 7',lgDashDot:'18 6 3 6',lgDashDotDot:'18 5 3 5 3 5'},SHAD={br:['Kanan bawah',3,3],b:['Bawah',0,4],bl:['Kiri bawah',-3,3],r:['Kanan',4,0],ctr:['Di sekeliling',0,0,6],l:['Kiri',-4,0],tr:['Kanan atas',3,-3],t:['Atas',0,-4],tl:['Kiri atas',-3,-3],
  intl:['Dalam kiri atas',5,5],int:['Dalam atas',0,6],intr:['Dalam kanan atas',-5,5],inl:['Dalam kiri',6,0],inc:['Dalam tengah',0,0],inr:['Dalam kanan',-6,0],inbl:['Dalam kiri bawah',5,-5],inb:['Dalam bawah',0,-6],inbr:['Dalam kanan bawah',-5,-5],
  psul:['Perspektif kiri atas',-12,6,4],psur:['Perspektif kanan atas',12,6,4],psb:['Perspektif bawah',0,22,4],psll:['Perspektif kiri bawah',-10,13,6],pslr:['Perspektif kanan bawah',10,13,6]};
/* bevel: [nama, kelembutan, tinggi]; rotasi 3-D: [nama, transform CSS] */
const BEV={circle:['Lingkaran',4,6],relaxedInset:['Lekuk santai',7,7],cross:['Silang',1,6],coolSlant:['Miring',2.5,9],angle:['Sudut',1.5,4],softRound:['Bulat lembut',6,4],convex:['Cembung',5,10],slope:['Landai',3,3],divot:['Cekung',2,-5],riblet:['Rusuk',1.2,8],hardEdge:['Tepi tegas',.6,3],artDeco:['Art deco',.8,9]},
  R3D=Object.fromEntries([['isometricLeftDown','Isometrik kiri bawah',20,40],['isometricRightUp','Isometrik kanan atas',20,-40],['isometricTopUp','Isometrik atas',50,0,-30],['isometricBottomDown','Isometrik bawah',-50,0,30],['isometricOffAxis1Left','Sumbu 1 kiri',0,55],['isometricOffAxis1Right','Sumbu 1 kanan',10,25],['isometricOffAxis1Top','Sumbu 1 atas',60,0,-15],['isometricOffAxis2Left','Sumbu 2 kiri',10,-25],['isometricOffAxis2Right','Sumbu 2 kanan',0,-55],['isometricOffAxis2Top','Sumbu 2 atas',60,0,15],
    ['perspectiveFront','Depan',0,0,0,1],['perspectiveLeft','Kiri',0,20,0,1],['perspectiveRight','Kanan',0,-20,0,1],['perspectiveBelow','Bawah',20,0,0,1],['perspectiveAbove','Atas',-20,0,0,1],['perspectiveRelaxedModerately','Santai sedang',35,0,0,1],['perspectiveRelaxed','Santai',50,0,0,1],['perspectiveContrastingRightFacing','Kontras kanan',5,-40,3,1],['perspectiveContrastingLeftFacing','Kontras kiri',5,40,-3,1],['perspectiveHeroicExtremeRightFacing','Heroik kanan',8,-35,-4,1],['perspectiveHeroicExtremeLeftFacing','Heroik kiri',8,35,4,1],
    ['obliqueTopLeft','Oblik kiri atas',0,0,0,0,8],['obliqueTopRight','Oblik kanan atas',0,0,0,0,-8],['obliqueBottomLeft','Oblik kiri bawah',0,0,0,0,-8],['obliqueBottomRight','Oblik kanan bawah',0,0,0,0,8]]
    .map(([k,n,x,y,z,p,sk])=>[k,[n,`${p?'perspective(300px) ':''}rotateX(${x}deg) rotateY(${y}deg) rotateZ(${z||0}deg)${sk?` skewX(${sk}deg)`:''}`]]));
/* nilai efek: preset + penyesuaian dari panel Format Bentuk (satuan pt; offset dalam px) */
const has=v=>v!=null&&v!=='',num0=(v,def)=>has(v)?+v:def,
  rgbA=(c,a)=>`rgba(${[1,3,5].map(i=>parseInt(c.substr(i,2),16)).join(',')},${+a.toFixed(2)})`;
const shadowOf=d=>{const ov=['sdc','sdt','sds','sdb','sda','sdd'].some(k=>has(d[k])),key=SHAD[d.sh]?d.sh:ov?'br':'',h=SHAD[key];
  if(!h)return null;
  const a0=(Math.atan2(h[2],h[1])*180/Math.PI+360)%360,ang=num0(d.sda,a0),dist=num0(d.sdd,Math.hypot(h[1],h[2])*.75)/.75,r=ang*Math.PI/180;
  return{key,inner:/^in/.test(key),x:+(dist*Math.cos(r)).toFixed(2),y:+(dist*Math.sin(r)).toFixed(2),ang,dist,
    blur:num0(d.sdb,(h[3]||(/^in/.test(key)?8:3))*.75)/.75,color:d.sdc||'#000000',t:num0(d.sdt,55),size:num0(d.sds,100)};};
const reflOf=d=>{const ov=['rft','rfs','rfb','rfd'].some(k=>has(d[k])),n=+d.rf||(ov?2:0);
  return n?{t:num0(d.rft,55),s:num0(d.rfs,[35,55,80][(n-1)%3]),b:num0(d.rfb,.5),d:num0(d.rfd,[0,3,6][Math.floor((n-1)/3)])}:null;};
const rot3=d=>{const t=(R3D[d.r3]||[])[1]||'',q=n=>+((new RegExp(n+'\\((-?[\\d.]+)').exec(t)||[])[1])||0;
  return{own:['rx','ry','rz','rp'].some(k=>has(d[k])),x:num0(d.rx,q('rotateY')),y:num0(d.ry,q('rotateX')),z:num0(d.rz,q('rotateZ')),p:num0(d.rp,/^perspective/.test(d.r3||'')?45:0),css:t};};
const rot3Css=d=>{const r=rot3(d);if(!r.own)return r.css;if(!r.x&&!r.y&&!r.z)return '';
  return `${r.p>0?`perspective(${Math.round(100/Math.tan(r.p*Math.PI/360))}px) `:''}rotateX(${r.y}deg) rotateY(${r.x}deg) rotateZ(${r.z}deg)`;};
const fxCss=d=>{const sd=shadowOf(d),rf=reflOf(d),g=(d.gl||'').split('|'),r3=rot3Css(d),
    gc=has(d.glt)&&g[0]?rgbA(g[0],1-d.glt/100):g[0],
    /* kedalaman 3-D hanya terlihat saat bentuk diputar */
    deep=r3&&+d.dps?Array(Math.min(12,Math.ceil(d.dps/.75))).fill(`drop-shadow(1px 1px 0 ${d.dpc||'#41719c'})`).join(' '):'';
  return{filter:[deep,g[1]?`drop-shadow(0 0 ${g[1]/2}px ${gc}) drop-shadow(0 0 ${g[1]/2}px ${gc})`:'',
      sd&&!sd.inner?`drop-shadow(${sd.x}px ${sd.y}px ${+(sd.blur+Math.max(0,sd.size-100)/10).toFixed(2)}px ${rgbA(sd.color,1-sd.t/100)})`:''].join(' ').replace(/\s+/g,' ').trim(),
    reflect:rf?`below ${+(rf.d/.75).toFixed(1)}px linear-gradient(transparent ${100-rf.s}%,rgba(0,0,0,${+(1-rf.t/100).toFixed(2)}))`:'',
    transform:[d.ptf||'',r3,+d.r||+d.fx<0||+d.fy<0?`rotate(${+d.r||0}deg) scale(${+d.fx||1},${+d.fy||1})`:''].join(' ').trim()};};
const fxApply=o=>{const c=fxCss(o.dataset);o.style.filter=c.filter;o.style.webkitBoxReflect=c.reflect;o.style.transform=c.transform;};
/* efek teks gaya: data sama dengan teks bentuk (awalan t), diterjemahkan ke CSS */
const txFilter=body=>{let h=0;for(const c of body)h=(h*31+c.charCodeAt(0))|0;const id='stx'+(h>>>0).toString(36);
  if(!document.getElementById(id)){const d=document.createElement('div');d.style.cssText='position:absolute;width:0;height:0;overflow:hidden';
    d.innerHTML=`<svg width="0" height="0"><filter id="${id}" x="-20%" y="-20%" width="140%" height="140%" color-interpolation-filters="sRGB">${body}</filter></svg>`;document.body.appendChild(d);}
  return `url(#${id})`;};
const txCss=o=>{const d=o.fx,r=[],v=Object.fromEntries(Object.keys(d).filter(k=>k[0]==='t').map(k=>[k.slice(1),d[k]]));
  const grad=x=>x&&x[0]==='g'?x.split('|'):null,g=!o.color&&o.fill0!=='none'&&grad(d.tc),lg=!o.outline&&grad(d.to);
  if(g){const a=1-(+d.tct||0)/100,c=g.slice(-2).map(x=>rgbA(x,a)).join(',');
    r.push(`background-image:linear-gradient(${+g[2]+90}deg,${c})`,'-webkit-background-clip:text','background-clip:text','-webkit-text-fill-color:transparent');}
  if(lg)r.push(`-webkit-text-stroke:${+((+d.tow||1)*.75).toFixed(2)}pt ${rgbA(lg[3],1-(+d.tot||0)/100)}`);
  if(o.shadow===false)v.sh='';
  const sd=shadowOf(v),f=fxCss(v),list=[],se=+v.se||0,b=BEV[v.bv]||((has(v.bw)||has(v.bh))&&BEV.circle);
  if(b){const soft=b[1]*num0(v.bw,6)/6,high=b[2]*num0(v.bh,6)/6,mt={matte:[.6,6],plastic:[1.4,30],metal:[1.8,20],dkEdge:[.7,10],softEdge:[.7,5],flat:[.15,1],clear:[1.6,40]}[v.mat]||[1,10];
    list.push(txFilter(`<feGaussianBlur in="SourceAlpha" stdDeviation="${soft/4}"/><feSpecularLighting surfaceScale="${high/2}" specularConstant="${mt[0]}" specularExponent="${mt[1]}" lighting-color="#fff"><feDistantLight azimuth="${(225+num0(v.lita,0))%360}" elevation="40"/></feSpecularLighting><feComposite in2="SourceAlpha" operator="in"/><feComposite in="SourceGraphic" operator="arithmetic" k2="1" k3=".8"/>`));}
  if(sd&&sd.inner)list.push(txFilter(`<feFlood flood-color="${sd.color}" flood-opacity="${1-sd.t/100}"/><feComposite in2="SourceAlpha" operator="out"/><feOffset dx="${sd.x/4}" dy="${sd.y/4}"/><feGaussianBlur stdDeviation="${sd.blur/8}"/><feComposite in2="SourceAlpha" operator="in" result="s"/><feMerge><feMergeNode in="SourceGraphic"/><feMergeNode in="s"/></feMerge>`));
  if(se)list.push(txFilter(`<feMorphology in="SourceAlpha" operator="erode" radius="${se/6}"/><feGaussianBlur stdDeviation="${se/4}" result="m"/><feComposite in="SourceGraphic" in2="m" operator="in"/>`));
  if(+v.cts){const w=+(v.cts/.75).toFixed(2),c=v.ctc||'#000000';[[w,0],[-w,0],[0,w],[0,-w]].forEach(([x,y])=>list.push(`drop-shadow(${x}px ${y}px 0 ${c})`));}
  if(+v.dps)for(let n=Math.min(12,Math.ceil(v.dps/.75));n>0;n--)list.push(`drop-shadow(1px 1px 0 ${v.dpc||'#41719c'})`);
  if(f.filter)list.push(f.filter);
  if(list.length)r.push('filter:'+list.join(' '));
  if(f.reflect)r.push('-webkit-box-reflect:'+f.reflect);
  return r.join(';');};
/* isi: '#warna' | 'none' | 'g|l|sudut|c1|c2' | 'g|r|x|y|c1|c2' | 'tex:dataURL' | 'img:dataURL' */
const fillDefs=f=>{
  if(/^(tex|img):/.test(f)){const t=f[0]==='t',w=t?50:100,h=t?80:100;
    return[`<defs><pattern id="f" patternUnits="userSpaceOnUse" width="${w}" height="${h}"><image href="${f.slice(4)}" width="${w}" height="${h}" preserveAspectRatio="none"/></pattern></defs>`,'url(#f)'];}
  if(f[0]==='g'){const a=f.split('|'),stop=`<stop offset="0" stop-color="${a[a.length-2]}"/><stop offset="1" stop-color="${a[a.length-1]}"/>`;
    if(a[1]==='r')return[`<defs><radialGradient id="f" cx="${a[2]}%" cy="${a[3]}%" r="${a[2]==='50'?71:120}%">${stop}</radialGradient></defs>`,'url(#f)'];
    const r=a[2]*Math.PI/180,x=Math.cos(r)/2,y=Math.sin(r)/2;
    return[`<defs><linearGradient id="f" x1="${.5-x}" y1="${.5-y}" x2="${.5+x}" y2="${.5+y}">${stop}</linearGradient></defs>`,'url(#f)'];}
  return['',f];
};
/* isi pola: 'pat|prst|depan|belakang' (ubin 8x8); nama = preset OOXML */
const PATS={pct10:'M1 1h1v1H1zM5 5h1v1H5z',pct25:'M0 0h2v2H0zM4 4h2v2H4z',pct50:'M0 0h2v2H0zM4 0h2v2H4zM2 2h2v2H2zM6 2h2v2H6zM0 4h2v2H0zM4 4h2v2H4zM2 6h2v2H2zM6 6h2v2H6z',
  ltHorz:'M0 0h8v1H0z',dkHorz:'M0 0h8v4H0z',ltVert:'M0 0h1v8H0z',dkVert:'M0 0h4v8H0z',smGrid:'M0 0h8v1H0zM0 1h1v7H0z',
  ltDnDiag:'M0 0h2L8 6v2zM0 6v2h2z',ltUpDiag:'M8 0H6L0 6v2zM8 6v2H6z',smCheck:'M0 0h4v4H0zM4 4h4v4H4z',diagCross:'M0 0h1L8 7v1H7L0 1zM7 0h1v1L1 8H0V7z'};
/* bentuk terbuka: ujung awal & akhir [x,y,arah keluar] untuk mata panah */
const ENDS={line:[[0,50,180],[100,50,0]],arrow:[[0,50,180],[100,50,0]],doubleArrow:[[0,50,180],[100,50,0]],bentConnector3:[[0,0,180],[100,100,0]],curvedConnector3:[[0,0,180],[100,100,0]],
  leftBracket:[[100,0,0],[100,100,0]],rightBracket:[[0,0,180],[0,100,180]],leftBrace:[[100,0,0],[100,100,0]],rightBrace:[[0,0,180],[0,100,180]],arc:[[50,0,180],[100,50,90]]};
/* mata panah bawaan bentuk panah, dipakai bila belum diubah */
const arrowOf=(k,d)=>[d.ah??(k==='doubleArrow'?'triangle':''),d.at??(k==='arrow'||k==='doubleArrow'?'triangle':'')];
const needsSize=d=>!!(d.txt||(d.fill||'').startsWith('pat|')||d.ah!=null||d.at!=null);
const headSvg=(type,size,[x,y,a],sx,sy,color,lw,op)=>{
  if(!type||type==='none')return '';
  const n=+size||5,w=Math.max(lw,2)*[2,3,5][Math.floor((n-1)/3)],l=Math.max(lw,2)*[2,3,5][(n-1)%3],
    p={triangle:`M0 0L${-l} ${-w/2}V${w/2}Z`,stealth:`M0 0L${-l} ${-w/2}L${-l*.6} 0L${-l} ${w/2}Z`,arrow:`M${-l} ${-w/2}L0 0L${-l} ${w/2}`,diamond:`M${l/2} 0L0 ${w/2}L${-l/2} 0L0 ${-w/2}Z`,oval:`M${-l/2} 0a${l/2} ${w/2} 0 1 0 ${l} 0a${l/2} ${w/2} 0 1 0 ${-l} 0Z`}[type];
  return `<path d="${p}" transform="translate(${x} ${y}) scale(${1/sx} ${1/sy}) rotate(${a})" ${type==='arrow'?`fill="none" stroke="${color}" stroke-width="${lw}"`:`fill="${color}"`} opacity="${op}"/>`;};
const shapeSrc=(k,fill,line,lw=2,dash='',d={})=>{const sx=(+d.w||160)/104,sy=(+d.h||100)/104;
  let defs='',paint=fill,ef='';
  if(fill.startsWith('pat|')){const[,n,fg,bg]=fill.split('|');paint='url(#f)';
    defs=`<defs><pattern id="f" patternUnits="userSpaceOnUse" width="8" height="8" patternTransform="scale(${1/sx} ${1/sy})"><rect width="8" height="8" fill="${bg}"/><path d="${PATS[n]||PATS.pct50}" fill="${fg}"/></pattern></defs>`;}
  else[defs,paint]=fillDefs(fill);
  let stroke=line;
  if(line[0]==='g'){const a=line.split('|'),r=a[2]*Math.PI/180,x=Math.cos(r)*50,y=Math.sin(r)*50;stroke='url(#s)';
    defs+=`<linearGradient id="s" gradientUnits="userSpaceOnUse" x1="${50-x}" y1="${50-y}" x2="${50+x}" y2="${50+y}"><stop offset="0" stop-color="${a[3]}"/><stop offset="1" stop-color="${a[4]}"/></linearGradient>`;}
  const fo=1-(+d.op||0)/100,so=1-(+d.lop||0)/100,open=OPEN.includes(k),D=SHP[k];
  let geo=D;const[ah,at]=arrowOf(k,d);
  if(ENDS[k]&&(d.ah!=null||d.at!=null)&&(k==='arrow'||k==='doubleArrow'))geo=SHP.line;
  const b0=BEV[d.bv]||((has(d.bw)||has(d.bh))&&BEV.circle),bv=b0&&[b0[0],b0[1]*num0(d.bw,6)/6,b0[2]*num0(d.bh,6)/6],se=+d.se||0,
    mt={matte:[.35,6],warmMatte:[.55,8],plastic:[1.2,30],metal:[1.6,20],dkEdge:[.6,10],softEdge:[.6,5],flat:[.1,1],clear:[1.4,40]}[d.mat]||[.9,12];
  const sdw=shadowOf(d),ih=sdw&&sdw.inner&&[0,sdw.x,sdw.y];
  if(bv||se||ih){ef=' filter="url(#e)"';
    defs+=`<filter id="e" x="-10%" y="-10%" width="120%" height="120%" color-interpolation-filters="sRGB">${bv?`<feGaussianBlur in="SourceAlpha" stdDeviation="${bv[1]}"/><feSpecularLighting surfaceScale="${bv[2]}" specularConstant="${mt[0]}" specularExponent="${mt[1]}" lighting-color="#fff"><feDistantLight azimuth="${(225+num0(d.lita,0))%360}" elevation="40"/></feSpecularLighting><feComposite in2="SourceAlpha" operator="in"/><feComposite in="SourceGraphic" operator="arithmetic" k2="1" k3=".45" result="b"/>`:''}${ih?`<feFlood flood-color="${sdw.color}" flood-opacity="${has(d.sdt)?1-sdw.t/100:.7}"/><feComposite in2="SourceAlpha" operator="out"/><feOffset dx="${ih[1]}" dy="${ih[2]}"/><feGaussianBlur stdDeviation="${sdw.blur/2}"/><feComposite in2="SourceAlpha" operator="in" result="i"/><feMerge result="b"><feMergeNode in="${bv?'b':'SourceGraphic'}"/><feMergeNode in="i"/></feMerge>`:''}${se?`<feMorphology in="SourceAlpha" operator="erode" radius="${se/2}"/><feGaussianBlur stdDeviation="${se/2}" result="m"/><feComposite in="${bv||ih?'b':'SourceGraphic'}" in2="m" operator="in"/>`:''}</filter>`;}
  const pen=(w,c,extra='')=>`<path d="${geo}" fill="none" stroke="${c}" stroke-width="${w}" stroke-linecap="${{rnd:'round',sq:'square'}[d.cap]||'butt'}" stroke-linejoin="${d.join||'miter'}" stroke-dasharray="${DASH[dash]||''}" vector-effect="non-scaling-stroke"${extra}/>`;
  /* garis majemuk: celah dibuat dengan mask (putih = terlihat) */
  let cm=d.cmpd||'',mask='';
  if(cm&&line!=='none'){if(open&&cm!=='tri')cm='dbl';
    const box='maskUnits="userSpaceOnUse" x="-50" y="-50" width="200" height="200"',all='x="-50" y="-50" width="200" height="200"',
      body=cm==='dbl'?pen(lw,'#fff')+pen(lw/3,'#000'):cm==='tri'?pen(lw,'#fff')+pen(lw*.6,'#000')+pen(lw*.2,'#fff'):
        cm==='thickThin'?pen(lw,'#fff')+pen(lw*.5,'#000',' clip-path="url(#in)"'):
        pen(lw,'#fff')+pen(lw*.5,'#000')+`<g clip-path="url(#in)">${pen(lw,'#fff')}</g>`;
    defs+=`<clipPath id="in"><path d="${geo}"/></clipPath><mask id="cm" ${box}><rect ${all} fill="#000"/>${body}</mask>`;mask=' mask="url(#cm)"';}
  const rim=+d.cts&&!open?pen((line==='none'?0:+lw)+d.cts/.75*2,d.ctc||'#000000'):'';
  const path=`${rim}<g${ef}><path d="${geo}" fill="${open?'none':paint}" fill-opacity="${fo}" fill-rule="evenodd" stroke="none"/>${line==='none'?'':`<g${mask} opacity="${so}">${pen(lw,stroke)}</g>`}</g>`,
    hc=line[0]==='g'?line.split('|')[3]:line,
    heads=ENDS[k]&&line!=='none'&&(d.ah!=null||d.at!=null)?headSvg(ah,d.ahs,ENDS[k][0],sx,sy,hc,+lw,so)+headSvg(at,d.ats,ENDS[k][1],sx,sy,hc,+lw,so):'';
  const out=`<svg xmlns="http://www.w3.org/2000/svg" width="160" height="100" viewBox="-2 -2 104 104" preserveAspectRatio="none" overflow="visible">${defs}${path}${heads}</svg>`;
  const svg=d.txt&&!open?textSvg(out,d):out;
  return 'data:image/svg+xml;base64,'+btoa(unescape(encodeURIComponent(svg)));};
/* Transform: [nama, atas(t), bawah(t)] dalam satuan tinggi kotak; busur/lingkaran diatur terpisah */
const PI=Math.PI,sn=t=>Math.sin(PI*t),tri=t=>1-Math.abs(2*t-1),wv=(t,n)=>Math.sin(2*PI*n*t)*.18,
  PATHS={textArchUp:'Busur atas',textArchDown:'Busur bawah',textCircle:'Lingkaran',textButton:'Tombol'},
  WARP=Object.fromEntries([['Plain',t=>0,t=>1],['Stop',t=>.3-.3*Math.min(1,tri(t)*2.5),t=>.7+.3*Math.min(1,tri(t)*2.5)],['Triangle',t=>.6-.6*tri(t),t=>1],['TriangleInverted',t=>0,t=>.4+.6*tri(t)],
    ['Chevron',t=>.35-.35*tri(t),t=>1-.35*tri(t)],['ChevronInverted',t=>.35*tri(t),t=>.65+.35*tri(t)],['RingInside',t=>.35-.35*sn(t),t=>.6+.4*sn(t)],['RingOutside',t=>.4-.4*sn(t),t=>1-.35*sn(t)],
    ['ArchUpPour',t=>.5-.5*sn(t),t=>1-.5*sn(t)],['ArchDownPour',t=>.5*sn(t),t=>.5+.5*sn(t)],['CirclePour',t=>.45-.45*Math.sqrt(sn(t)),t=>1-.4*Math.sqrt(sn(t))],['ButtonPour',t=>.3-.3*sn(t),t=>.7+.3*sn(t)],
    ['CurveUp',t=>.45*(1-t*t),t=>1-.3*t*t],['CurveDown',t=>.45*t*(2-t),t=>.7+.3*t],['CanUp',t=>.25-.25*sn(t),t=>1-.25*sn(t)],['CanDown',t=>.25*sn(t),t=>.75+.25*sn(t)],
    ['Wave1',t=>.18+wv(t,1),t=>.82+wv(t,1)],['Wave2',t=>.18-wv(t,1),t=>.82-wv(t,1)],['DoubleWave1',t=>.18+wv(t,2),t=>.82+wv(t,2)],['Wave4',t=>.18-wv(t,2),t=>.82-wv(t,2)],
    ['Inflate',t=>.25-.25*sn(t),t=>.75+.25*sn(t)],['Deflate',t=>.28*sn(t),t=>1-.28*sn(t)],['InflateBottom',t=>0,t=>.65+.35*sn(t)],['DeflateBottom',t=>0,t=>1-.4*sn(t)],
    ['InflateTop',t=>.35-.35*sn(t),t=>1],['DeflateTop',t=>.4*sn(t),t=>1],['DeflateInflate',t=>.3*sn(t),t=>.7+.3*sn(t)],['DeflateInflateDeflate',t=>.2*sn(t),t=>1-.2*sn(t)],
    ['FadeRight',t=>.35*t,t=>1-.35*t],['FadeLeft',t=>.35-.35*t,t=>.65+.35*t],['FadeUp',t=>0,t=>1],['FadeDown',t=>.2,t=>.8],['SlantUp',t=>.45-.45*t,t=>1-.45*t],['SlantDown',t=>.45*t,t=>.55+.45*t],
    ['CascadeUp',t=>.6-.6*t,t=>1],['CascadeDown',t=>.6*t,t=>1]].map(([n,a,b],i)=>['text'+n,[n.replace(/([a-z])([A-Z0-9])/g,'$1 $2'),a,b]]));
const xml=t=>t.replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
/* teks dalam bentuk: digambar dalam ukuran piksel supaya huruf tidak ikut gepeng */
const PXC=96/2.54,MARGIN={ml:.25,mr:.25,mt:.13,mb:.13},margins=d=>Object.fromEntries(Object.entries(MARGIN).map(([k,v])=>[k,num0(d[k],v)*PXC]));
const wrapLines=(m,d,bw)=>{if(+d.nowrap)return d.txt.split('\n');const lines=[];d.txt.split('\n').forEach(p=>{let l='';p.split(' ').forEach(w=>{const t=l?l+' '+w:w;if(l&&m.measureText(t).width>bw){lines.push(l);l=w;}else l=t;});lines.push(l);});return lines;};
/* tinggi bentuk yang pas dengan teksnya */
const textHeight=(d,W)=>{const fs=+d.ts||14,M=margins(d),m=document.createElement('canvas').getContext('2d');m.font=fs+'px Calibri,Carlito,sans-serif';
  return Math.ceil(wrapLines(m,d,W-M.ml-M.mr).length*fs*1.2+M.mt+M.mb);};
const textSvg=(shape,d)=>{
  const W=+d.w||160,H=+d.h||100,fs=+d.ts||14,vert=d.tdir==='ea',rot=d.tdir==='ea270'?270:+d.tdir||0,M=margins(d),side=rot===90||rot===270||vert,bw=(side?H:W)-M.ml-M.mr,bh=side?W:H,cx=W/2+(M.ml-M.mr)/2,cy=H/2,m=document.createElement('canvas').getContext('2d');
  m.font=fs+'px Calibri,Carlito,sans-serif';
  let defs='',body='',top=cy-fs/2,bot=cy+fs/2;
  const wp=WARP[d.twp];
  if(wp||PATHS[d.twp]){
    const txt=d.txt.replace(/\n/g,' '),ch=[...txt],tw=Math.max(1,m.measureText(txt).width);let x=0;
    ch.forEach(c=>{const cw=m.measureText(c).width,t=(x+cw/2)/tw;x+=cw;let tf;
      if(wp){const k=bw/tw,y0=cy-bh/2+6,h=bh-12,a=y0+wp[1](t)*h,b=y0+wp[2](t)*h,fade=d.twp==='textFadeUp'?.55+.45*Math.abs(2*t-1):1;
        tf=`translate(${cx-bw/2+t*bw} ${(a+b)/2}) scale(${k} ${(b-a)/(fs*.72)*fade})`;}
      else{const rx=bw/2-fs/2,ry=bh/2-fs/2,round=d.twp==='textCircle'||d.twp==='textButton',down=d.twp==='textArchDown',
          a=round?-PI+2*PI*t:down?PI-PI*t:-PI+PI*t,deg=Math.atan2(rx*Math.sin(a),ry*Math.cos(a))*180/PI+(down?-90:90);
        tf=`translate(${cx+rx*Math.cos(a)} ${cy+ry*Math.sin(a)}) rotate(${deg})`;}
      body+=`<text transform="${tf}" y="${fs*.36}" text-anchor="middle">${xml(c)}</text>`;});
    top=cy-bh/2+6;bot=cy+bh/2-6;
  }else{
    const lines=wrapLines(m,d,bw);
    const lh=fs*1.2,th=lines.length*lh,y0=d.tal==='t'?cy-bh/2+M.mt:d.tal==='b'?cy+bh/2-th-M.mb:cy-th/2+(M.mt-M.mb)/2;top=y0;bot=y0+th;
    if(vert){const x0=d.tal==='t'?W-6-fs/2:d.tal==='b'?6+th-fs/2:cx+th/2-fs/2;body=lines.map((l,i)=>`<text x="${x0-i*lh}" y="${cy}" writing-mode="vertical-rl" text-anchor="middle">${xml(l)}</text>`).join('');}else
    body=lines.map((l,i)=>`<text x="${cx}" y="${y0+i*lh+fs*.9}" text-anchor="middle">${d.tdir==='ea270'?xml(l).replace(/[\u3000-\u9fff\uac00-\ud7af]+/g,'<tspan rotate="90">$&</tspan>'):xml(l)}</text>`).join('');
  }
  let fill=d.tc||'#ffffff';
  const gm=/^(lin|rad)\|([^|]*)\|(.+)$/.exec(fill);
  if(gm){  /* format gradasi WordFx: titik = #warna@posisi@transparansi@kecerahan */
    const stops=gm[3].split(',').map(x=>x.split('@')).sort((a,b)=>a[1]-b[1]).map(([c,p,t,b])=>`<stop offset="${p/100}" stop-color="${+b?mixC(c,b>0?'#ffffff':'#000000',Math.abs(b)/100):c}" stop-opacity="${1-(+t||0)/100}"/>`).join('');
    if(gm[1]==='rad'){const[x,y]=gm[2].split(' ');defs+=`<radialGradient id="tf" cx="${x}%" cy="${y}%" r="${x==='50'?71:141}%">${stops}</radialGradient>`;}
    else{const a=(+gm[2]-90)*PI/180,x=Math.cos(a),y=Math.sin(a),k=(Math.abs(x)+Math.abs(y))/2;
      defs+=`<linearGradient id="tf" x1="${.5-x*k}" y1="${.5-y*k}" x2="${.5+x*k}" y2="${.5+y*k}">${stops}</linearGradient>`;}
    fill='url(#tf)';
  }else if(fill[0]==='g'){const[df,p]=fillDefs(fill);defs+=df.replace(/<\/?defs>/g,'').replace('id="f"','id="tf" gradientUnits="userSpaceOnUse"'.replace(' gradientUnits="userSpaceOnUse"',''));fill=p.replace('#f','#tf');}
  const v=Object.fromEntries(['sh','rf','gl','bv','r3',...'sdc sdt sds sdb sda sdd rft rfs rfb rfd glt se bw bh bbv bbw bbh dpc dps ctc cts mat lit lita rx ry rz rp ktf dfg'.split(' ')].map(k=>[k,d['t'+k]]));
  const sdw=shadowOf(v),rf=reflOf(v),r=rot3(v),ow=+d.tow||fs/28,gl=(v.gl||'').split('|'),se=+v.se||0,ih=sdw&&sdw.inner,
    b0=BEV[v.bv]||((has(v.bw)||has(v.bh))&&BEV.circle),bv=b0&&[b0[0],b0[1]*num0(v.bw,6)/6,b0[2]*num0(v.bh,6)/6],
    mt={matte:[.6,6],warmMatte:[.8,8],plastic:[1.4,30],metal:[1.8,20],dkEdge:[.7,10],softEdge:[.7,5],flat:[.15,1],clear:[1.6,40]}[v.mat]||[1,10];
  let stroke=d.to;
  if(stroke&&stroke[0]==='g'){const a=stroke.split('|'),g=a[2]*PI/180,x=Math.cos(g)/2,y=Math.sin(g)/2;stroke='url(#ts)';
    defs+=`<linearGradient id="ts" gradientUnits="userSpaceOnUse" x1="${cx-x*W}" y1="${cy-y*H}" x2="${cx+x*W}" y2="${cy+y*H}"><stop offset="0" stop-color="${a[3]}"/><stop offset="1" stop-color="${a[4]}"/></linearGradient>`;}
  if(se)defs+=`<filter id="tse" x="-20%" y="-20%" width="140%" height="140%"><feMorphology in="SourceAlpha" operator="erode" radius="${se/6}"/><feGaussianBlur stdDeviation="${se/4}" result="m"/><feComposite in="SourceGraphic" in2="m" operator="in"/></filter>`;
  if(bv||ih)defs+=`<filter id="tx" x="-20%" y="-20%" width="140%" height="140%" color-interpolation-filters="sRGB">${bv?`<feGaussianBlur in="SourceAlpha" stdDeviation="${bv[1]/4}"/><feSpecularLighting surfaceScale="${bv[2]/2}" specularConstant="${mt[0]}" specularExponent="${mt[1]}" lighting-color="#fff"><feDistantLight azimuth="${(225+num0(v.lita,0))%360}" elevation="40"/></feSpecularLighting><feComposite in2="SourceAlpha" operator="in"/><feComposite in="SourceGraphic" operator="arithmetic" k2="1" k3=".8" result="b"/>`:''}${ih?`<feFlood flood-color="${sdw.color}" flood-opacity="${has(v.sdt)?1-sdw.t/100:.8}"/><feComposite in2="SourceAlpha" operator="out"/><feOffset dx="${sdw.x/4}" dy="${sdw.y/4}"/><feGaussianBlur stdDeviation="1"/><feComposite in2="SourceAlpha" operator="in" result="i"/><feMerge><feMergeNode in="${bv?'b':'SourceGraphic'}"/><feMergeNode in="i"/></feMerge>`:''}</filter>`;
  const font=`font-family="Calibri,Carlito,sans-serif" font-size="${fs}"`,
    line=d.to?` stroke="${stroke}" stroke-width="${ow}" stroke-opacity="${1-(+d.tot||0)/100}" stroke-linecap="${{rnd:'round',sq:'square'}[d.tocap]||'butt'}" stroke-linejoin="${d.tojn||'miter'}" stroke-dasharray="${(DASH[d.tod]||'').split(' ').filter(Boolean).map(n=>n*Math.max(.5,ow/3)).join(' ')}"`:'',
    rim=+v.cts?`<g ${font} fill="none" stroke="${v.ctc||'#000000'}" stroke-width="${(d.to?ow:0)+v.cts/.75}" stroke-linejoin="round">${body}</g>`:'';
  let paint=`${rim}<g ${font} fill="${fill}" fill-opacity="${1-(+d.tct||0)/100}"${line}${bv||ih?' filter="url(#tx)"':''}>${body}</g>`;
  if(se)paint=`<g filter="url(#tse)">${paint}</g>`;
  let mirror='';
  if(rf){const o=rf.d/.75,end=rf.s/70,base=bot-fs*.25;
    defs+=`<linearGradient id="rg" gradientUnits="userSpaceOnUse" x1="0" y1="${base+o}" x2="0" y2="${base+o+fs*end}"><stop stop-color="#fff" stop-opacity="${1-rf.t/100}"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></linearGradient><mask id="rm" maskUnits="userSpaceOnUse" x="0" y="0" width="${W}" height="${H*2}"><rect width="${W}" height="${H*2}" fill="url(#rg)"/></mask>`;
    mirror=`<g mask="url(#rm)" style="filter:blur(${rf.b/1.5}px)"><g transform="translate(0 ${2*base+o}) scale(1 -1)">${paint}</g></g>`;}
  const gc=has(v.glt)&&gl[0]?rgbA(gl[0],1-v.glt/100):gl[0],c3=rot3Css(v),
    deep=c3&&+v.dps?Array(Math.min(8,Math.ceil(v.dps/1.5))).fill(`drop-shadow(1px 1px 0 ${v.dpc||'#41719c'})`).join(' '):'',
    fx=[deep,gl[1]?`drop-shadow(0 0 ${gl[1]/4}px ${gc}) drop-shadow(0 0 ${gl[1]/4}px ${gc})`:'',sdw&&!ih?`drop-shadow(${sdw.x/2}px ${sdw.y/2}px ${(sdw.blur+Math.max(0,sdw.size-100)/10)/2}px ${rgbA(sdw.color,1-sdw.t/100)})`:''].filter(Boolean).join(' ');
  /* rotasi 3-D diproyeksikan ke 2-D karena SVG tidak mendukung 3-D */
  let r3='';
  if(c3){const x=r.y*PI/180,y=r.x*PI/180,skew=+((/skewX\((-?\d+)/.exec(r.css)||[])[1])||0;
    r3=` translate(${cx} ${cy}) rotate(${r.z}) matrix(${Math.cos(y)} ${Math.sin(x)*Math.sin(y)} 0 ${Math.cos(x)} 0 0) skewX(${r.own?0:skew}) translate(${-cx} ${-cy})`;}
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">`+shape.replace(/width="160" height="100"/,`width="${W}" height="${H}"`)+
    `<defs>${defs}</defs><g transform="rotate(${rot-(+d.norot?+d.r||0:0)} ${W/2} ${cy})${r3}"><g style="filter:${fx}">${paint}</g>${mirror}</g></svg>`;};
const textImg=d=>'data:image/svg+xml;base64,'+btoa(unescape(encodeURIComponent(textSvg('',d))));
/* gaya WordArt: warna isi, garis tepi, efek */
const WART=[['#000000','','shadow'],['#5b9bd5','','shadow'],['#f8cbad','#ed7d31',''],['#ffffff','#5b9bd5','shadow'],['#ffc000','','shadow'],
  ['#a5a5a5','','reflect'],['#1f4e79','#ffffff','shadow'],['#ed7d31','','shadow'],['#ffffff','#ed7d31','glow'],['#70ad47','#385723',''],
  ['#404040','','reflect'],['#deebf7','#2e75b6',''],['#c00000','','shadow'],['#7030a0','#ffffff','glow'],['#ffffff','#000000','shadow']];
/* memilih preset menghapus penyesuaian lama efek itu */
const OVR={sh:['sdc','sdt','sds','sdb','sda','sdd'],rf:['rft','rfs','rfb','rfd'],gl:['glt'],bv:['bw','bh'],r3:['rx','ry','rz','rp']};
for(const k in {...OVR})OVR['t'+k]=OVR[k].map(x=>'t'+x);
const shapeMerge=(o,p)=>{for(const k in OVR)if(k in p&&p[k]!==o.dataset[k]&&!OVR[k].some(x=>x in p))OVR[k].forEach(x=>delete o.dataset[x]);
  Object.assign(o.dataset,p);};
const shapeSet=(o,p)=>{shapeMerge(o,p);const d=o.dataset;if(+d.norot)d.nr=d.r||'0';
  if(+d.fit&&d.txt)o.style.height=textHeight(d,parseFloat(o.style.width)||o.offsetWidth||160)+'px';
  if(needsSize(d)){d.w=parseFloat(o.style.width)||o.offsetWidth||160;d.h=parseFloat(o.style.height)||o.offsetHeight||100;}o.src=shapeSrc(d.shape,d.fill,d.line,d.lw||2,d.dash,d);fxApply(o);};
const shapeHTML=(k,fill,line,extra='',css='')=>`<img src="${shapeSrc(k,fill,line)}" data-shape="${k}" data-fill="${fill}" data-line="${line}" data-lw="2" alt="Bentuk"${extra} style="${css}">`;
const mixC=(a,b,t)=>'#'+[1,3,5].map(i=>Math.round(parseInt(a.substr(i,2),16)*(1-t)+parseInt(b.substr(i,2),16)*t).toString(16).padStart(2,'0')).join('');
/* 24 tekstur dibuat sendiri di kanvas (tanpa berkas tambahan) */
let TEXC;
const textures=()=>TEXC||(TEXC=[['Papirus','w','#e8cc87'],['Kanvas','w','#dfd5bd'],['Denim','w','#5578b5'],['Goni','w','#b89a62'],['Tetes air','d','#a9dbe4'],['Kertas remas','c','#b59468'],['Batu fosil','m','#d9b98c'],['Pasir','s','#a89c8e'],
  ['Marmer hijau','m','#1f5232'],['Marmer putih','m','#dcdcde'],['Marmer cokelat','m','#4e3019'],['Granit','s','#aaaaac'],['Kertas koran','s','#e6e6e4'],['Kertas daur ulang','s','#ddd5c4'],['Perkamen','m','#f8eccd'],['Alat tulis','m','#ecd9b0'],
  ['Tisu biru','f','#d5e4f5'],['Tisu merah muda','f','#e3bcc0'],['Anyaman ungu','f','#3d0f6e'],['Buket','m','#c5d0f0'],['Gabus','s','#c08445'],['Walnut','k','#49301c'],['Ek','k','#c28c54'],['Kayu sedang','k','#96622c']].map(([n,type,col],q)=>{
  const S=96,c=document.createElement('canvas');c.width=c.height=S;const x=c.getContext('2d');let z=q*97+13;const R=()=>(z=(z*16807)%2147483647)/2147483647;
  x.fillStyle=col;x.fillRect(0,0,S,S);
  const tone=a=>R()<.5?`rgba(0,0,0,${a*R()})`:`rgba(255,255,255,${a*R()*1.4})`,dot=(r,a)=>{x.fillStyle=tone(a);x.beginPath();x.arc(R()*S,R()*S,r*R()+.4,0,7);x.fill();};
  const line=(w,a,x1,y1,x2,y2)=>{x.strokeStyle=tone(a);x.lineWidth=w;x.beginPath();x.moveTo(x1,y1);x.bezierCurveTo(x1+(x2-x1)/3,y1+R()*8-4,x2-(x2-x1)/3,y2+R()*8-4,x2,y2);x.stroke();};
  if(type==='w')for(let i=0;i<S;i+=3){line(1.6,.35,0,i,S,i);x.strokeStyle=tone(.3);x.beginPath();x.moveTo(i,0);x.lineTo(i,S);x.stroke();}
  if(type==='s')for(let i=0;i<2600;i++)dot(1.3,.45);
  if(type==='m'){for(let i=0;i<70;i++)dot(14,.12);for(let i=0;i<22;i++){const a=R()*S,b=R()*S;line(R()*1.5,.3,a,b,a+R()*40-20,b+R()*40-20);}}
  if(type==='c')for(let i=0;i<45;i++){x.fillStyle=tone(.25);x.beginPath();const a=R()*S,b=R()*S;x.moveTo(a,b);x.lineTo(a+R()*34-17,b+R()*34-17);x.lineTo(a+R()*34-17,b+R()*34-17);x.fill();}
  if(type==='f')for(let i=0;i<500;i++){const a=R()*S,b=R()*S;line(1,.22,a,b,a+R()*16-8,b+R()*16-8);}
  if(type==='k')for(let i=0;i<60;i++){const b=R()*S;line(R()*2.5+.5,.3,0,b,S,b);}
  if(type==='d')for(let i=0;i<28;i++){const a=R()*S,b=R()*S,r=3+R()*8,g=x.createRadialGradient(a-r/3,b-r/3,1,a,b,r);g.addColorStop(0,'#fff');g.addColorStop(.5,'rgba(170,220,230,.5)');g.addColorStop(1,'rgba(40,110,130,.6)');x.fillStyle=g;x.beginPath();x.arc(a,b,r,0,7);x.fill();}
  return[n,c.toDataURL('image/jpeg',.82)];}));
window.WordShape={shadowOf,reflOf,rot3,arrowOf,apply:fxApply,fill:fillDefs,css:fxCss,shadows:SHAD,kinds:SHP,flat:FLAT,open:OPEN,html:shapeHTML,set:shapeSet};
/* gaya cepat: baris = warna, kolom = garis saja / isi penuh / isi muda */
const SSTY=[['#ffffff','#70ad47'],['#000000','#000000'],['#5b9bd5','#41719c'],
  ...[['#000000','#000000','#d9d9d9'],['#5b9bd5','#41719c','#deebf7'],['#ed7d31','#ae5a21','#fbe5d6'],['#a5a5a5','#787878','#ededed'],['#ffc000','#bc8c00','#fff2cc'],['#70ad47','#507e32','#e2f0d9']].flatMap(([c,d,l])=>[['#ffffff',c],[c,d],[l,c]])];
const swatch=(i,a)=>{const[f,l]=SSTY[i],dark=/^#(000000|5b9bd5|ed7d31|70ad47|a5a5a5)$/.test(f);
  return `<button class="b" title="Gaya ${i+1}" ${a} style="padding:3px;min-width:0;width:auto;height:auto;flex:none"><span style="display:grid;place-items:center;width:42px;height:42px;border-radius:8px;background:${f};border:1.5px solid ${l};color:${dark?'#fff':'#000'};font-size:13px">Abc</span></button>`;};
const swRow=o=>[0,1,2].map(j=>swatch(o+j,`data-a="ssty:${o+j}"`)).join('');
/* ===== 24 jenis garis tepi seperti Word. 'solid' & 'dotted' memakai CSS biasa; sisanya digambar SVG di atas
   border transparan, datanya di data-bt/bb/bl/br = "jenis|tebal|warna" (kunci = nilai w:val di .docx). ===== */
const BSTYLES=(()=>{
  const list=[['none','No Border'],['solid','Garis tunggal'],['dotted','Titik-titik'],['dashSmallGap','Putus rapat'],['dashed','Putus renggang'],['dotDash','Garis titik'],['dotDotDash','Garis titik titik'],
    ['double','Ganda'],['triple','Tiga garis'],['thinThickSmallGap','Tipis tebal, celah kecil'],['thickThinSmallGap','Tebal tipis, celah kecil'],['thinThickThinSmallGap','Tipis tebal tipis, celah kecil'],
    ['thinThickMediumGap','Tipis tebal, celah sedang'],['thickThinMediumGap','Tebal tipis, celah sedang'],['thinThickThinMediumGap','Tipis tebal tipis, celah sedang'],
    ['thinThickLargeGap','Tipis tebal, celah besar'],['thickThinLargeGap','Tebal tipis, celah besar'],['thinThickThinLargeGap','Tipis tebal tipis, celah besar'],
    ['wave','Gelombang'],['doubleWave','Gelombang ganda'],['dashDotStroked','Arsir miring'],['threeDEmboss','Timbul 3D'],['threeDEngrave','Cekung 3D'],['outset','Outset'],['inset','Inset']];
  /* lapisan dari atas ke bawah: garis, celah, garis, ... (kelipatan tebal pena) */
  const BANDS={double:[1,1,1],triple:[1,1,1,1,1],thinThickSmallGap:[1,1,3],thickThinSmallGap:[3,1,1],thinThickThinSmallGap:[1,1,3,1,1],
    thinThickMediumGap:[1,2,3],thickThinMediumGap:[3,2,1],thinThickThinMediumGap:[1,2,3,2,1],thinThickLargeGap:[1,3,2],thickThinLargeGap:[2,3,1],thinThickThinLargeGap:[1,3,2,3,1]};
  const DASH={dashSmallGap:[4,1],dashed:[4,4],dotDash:[7,3,2,3],dotDotDash:[7,2,2,2,2,2]};
  const custom=k=>!!(BANDS[k]||DASH[k]||/^(wave|doubleWave|dashDotStroked|threeD|outset|inset)/.test(k));
  /* gambar satu periode garis: {w: panjang, h: tebal, b: isi SVG} */
  function tile(k,pen,color){
    const t=Math.max(1,+pen||1),R=(x,y,w,h,o)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${color}"${o?` opacity="${o}"`:''}/>`;
    if(BANDS[k]){let y=0,b='';BANDS[k].forEach((v,i)=>{if(!(i%2))b+=R(0,y,8,v*t);y+=v*t;});return{w:8,h:y,b};}
    if(DASH[k]){let x=0,b='';DASH[k].forEach((v,i)=>{if(!(i%2))b+=R(x,0,v*t,t);x+=v*t;});return{w:x,h:t,b};}
    if(k==='wave'||k==='doubleWave'){const p=(dy)=>`<path d="M-1 ${3*t+dy}L${3*t} ${dy+t/2}L${7*t} ${3*t+dy}" fill="none" stroke="${color}" stroke-width="${t*.8}"/>`;
      return k==='wave'?{w:6*t,h:4*t,b:p(0)}:{w:6*t,h:7*t,b:p(0)+p(3*t)};}
    if(k==='dashDotStroked')return{w:5*t,h:4*t,b:`<path d="M0 ${4*t}L${2.5*t} 0h${2*t}L${2*t} ${4*t}z M${5*t} ${4*t}L${7.5*t} 0h-${3*t}z" fill="${color}"/>`};
    if(k==='threeDEmboss')return{w:8,h:4*t,b:R(0,0,8,3*t,.45)+R(0,3*t,8,t)};
    if(k==='threeDEngrave')return{w:8,h:4*t,b:R(0,0,8,t)+R(0,t,8,3*t,.45)};
    if(k==='outset')return{w:8,h:t,b:R(0,0,8,t,.35)};
    if(k==='inset')return{w:8,h:t,b:R(0,0,8,t,.6)};
    return{w:8,h:t,b:R(0,0,8,t)};
  }
  const url=(T,vert)=>`url("data:image/svg+xml,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="${vert?T.h:T.w}" height="${vert?T.w:T.h}">${vert?`<g transform="matrix(0 1 1 0 0 0)">${T.b}</g>`:T.b}</svg>`)}")`;
  function preview(k){
    if(k==='none')return'<span style="font-size:12px">No Border</span>';
    const L=84,T=tile(k==='dotted'?'solid':k,1,'#000');let b='';
    if(k==='dotted')b=`<path d="M0 .5h${L}" stroke="#000" stroke-dasharray="1 1.5"/>`;
    else for(let x=0;x<L;x+=T.w)b+=`<g transform="translate(${x} 0)">${T.b}</g>`;
    return`<svg width="${L}" height="${T.h}" viewBox="0 0 ${L} ${T.h}" style="display:block;overflow:hidden">${b}</svg>`;
  }
  /* sisi sel (Top/Bottom/...) yang benar-benar memakai gaya gambar; null bila border sudah diganti */
  const read=(c,s)=>{const v=c.getAttribute('data-b'+s[0].toLowerCase());return v&&c.style['border'+s+'Color']==='transparent'?v.split('|'):null;};
  return{list,custom,tile,url,preview,read};
})();
window.WordBorders=BSTYLES;
const BWEIGHTS=[['0.34','¼ pt'],['0.67','½ pt'],['1','¾ pt'],['1.33','1 pt'],['2','1½ pt'],['3','2¼ pt'],['4','3 pt'],['6','4½ pt'],['8','6 pt']];
const lineSvg=(h,color,len,dbl)=>`<svg width="${len}" height="10" viewBox="0 0 ${len} 10" style="display:block">${(dbl?[3.5,6.5]:[Math.round(h)%2?5.5:5]).map(y=>`<path d="M0 ${y}h${len}" stroke="${color}" stroke-width="${h}"/>`).join('')}</svg>`;
const weightPreview=v=>{const o=BWEIGHTS.find(x=>x[0]===String(v))||BWEIGHTS[2];return`<span style="display:flex;align-items:center;gap:5px"><span style="width:30px;text-align:right;white-space:nowrap">${o[1]}</span>${lineSvg(+o[0],'#000',42)}</span>`;};

const arrow=(a,t,g)=>`<button class="b" title="${t}" data-a="${a}" style="min-width:18px;width:18px;height:19px;padding:0;border:1px solid #c6c6c6;font-size:8px;line-height:1">${g}</button>`;
function lib(n,test){
  if(test()) return Promise.resolve();
  return libs[n]||(libs[n]=new Promise((ok,err)=>{const s=document.createElement('script');s.src=CDN[n];s.onload=ok;s.onerror=()=>err(new Error('Gagal memuat '+n));document.head.appendChild(s);}));
}

const EFX=['','drop-shadow(1px 1px 1px #0006)','saturate(.9)','contrast(1.2) drop-shadow(0 0 1px #000a)','opacity(.85) drop-shadow(0 2px 3px #0005)','drop-shadow(0 0 5px #5b9bd5)','contrast(1.35) saturate(.75)','brightness(1.1) opacity(.85)','drop-shadow(0 -3px 4px #0008)','brightness(.9) contrast(1.15)','brightness(1.25) opacity(.8)','drop-shadow(2px 2px 0 #0005)','drop-shadow(0 6px 2px #0003)','drop-shadow(6px 6px 6px #000a)','brightness(1.12) saturate(1.3)'];
/* galeri gaya dokumen (tab Desain). t=Judul, s=Subjudul, h1-h3=Judul 1-3, q=Kutipan.
   z=ukuran pt, b/i/caps, al=rata, c=warna (hc=tema, k=hitam, g=abu, w=putih), bb=garis bawah, tb=garis atas+bawah, bg=arsir.
   b = teks isi & daftar: [spasi sesudah pt, spasi baris, ukuran pt, rata]. Indeks 0 = bawaan dokumen (tidak tampil di galeri). */
const E=(z,o)=>({z,c:'hc',...o}),K=(z,o)=>E(z,{c:'k',...o});
const SS=(n,b,t,s,h1,h2,h3,q)=>({n,b,t,s,h1,h2,h3,q});
const SSETS=[
 {n:'Office',b:[8,1.08,11]},
 SS('Basic (Elegant)',[6,1.15,11],E(26,{al:'center',caps:1}),E(12,{al:'center',c:'g'}),E(16,{al:'center',caps:1}),E(13,{caps:1}),E(12,{}),{al:'center',i:1,c:'g'}),
 SS('Basic (Stylish)',[8,1.15,11],E(30,{b:1,bb:'hc'}),E(13,{i:1}),E(16,{b:1,bb:'hc'}),E(13,{b:1}),E(12,{i:1}),{i:1,c:'hc'}),
 SS('Black and White (Classic)',[6,1.15,11,'justify'],K(26,{al:'center',b:1,tb:'k'}),K(12,{al:'center'}),K(15,{b:1,bb:'k'}),K(13,{b:1}),K(12,{b:1,i:1}),{al:'center',i:1,c:'k'}),
 SS('Minimalist',[8,1.2,10.5],E(24,{c:'k'}),E(11,{c:'g'}),E(14,{c:'k'}),E(12,{c:'g'}),E(11,{c:'g'}),{c:'g'}),
 SS('Default (Black and White)',[8,1.08,11],K(28,{}),E(11,{c:'g'}),K(16,{}),K(13,{}),K(12,{}),{al:'center',i:1,c:'g'}),
 SS('Distinctive',[8,1.15,11],E(30,{b:1,caps:1,tb:'hc'}),E(13,{caps:1,c:'g'}),E(14,{b:1,caps:1,c:'w',bg:'hc'}),E(13,{b:1,bb:'hc'}),E(12,{b:1}),{b:1,i:1,c:'hc'}),
 SS('Elegant',[6,1.2,11],E(28,{al:'center',caps:1,bb:'hc'}),E(12,{al:'center',i:1,c:'g'}),E(15,{al:'center',caps:1}),E(13,{al:'center',i:1}),E(12,{i:1}),{al:'center',i:1,c:'g'}),
 SS('Fancy',[8,1.15,11],E(32,{al:'center',b:1,i:1}),E(14,{al:'center',i:1}),E(18,{b:1,i:1,bb:'hc'}),E(14,{b:1,i:1}),E(12,{i:1}),{al:'center',i:1,c:'hc'}),
 SS('Formal',[6,1.5,11,'justify'],K(24,{al:'center',b:1,caps:1}),K(12,{al:'center'}),K(14,{b:1,caps:1}),K(12,{b:1}),K(11,{b:1,i:1}),{i:1,c:'k'}),
 SS('Manuscript',[0,2,12],K(16,{al:'center',b:1,caps:1}),K(12,{al:'center'}),K(12,{al:'center',b:1}),K(12,{b:1}),K(12,{b:1,i:1}),{c:'k'}),
 SS('Modern',[10,1.15,11],E(32,{}),E(12,{caps:1,c:'g'}),E(16,{b:1,caps:1}),E(12,{caps:1,c:'g'}),E(12,{b:1,c:'g'}),{c:'hc'}),
 SS('Newsprint',[4,1.05,10,'justify'],K(34,{al:'center',b:1,caps:1,tb:'k'}),K(11,{al:'center',i:1}),K(15,{b:1,caps:1,bb:'k'}),K(12,{b:1}),K(10,{b:1,i:1}),{al:'center',i:1,c:'k'}),
 SS('Perspective',[8,1.15,11],E(30,{al:'right',b:1}),E(13,{al:'right',i:1,c:'g'}),E(16,{b:1,bb:'hc'}),E(13,{b:1,c:'g'}),E(12,{b:1,i:1}),{al:'right',i:1,c:'hc'}),
 SS('Simple',[6,1.15,11],E(24,{c:'k'}),E(12,{c:'g'}),E(14,{b:1}),E(12,{b:1}),E(11,{b:1}),{i:1,c:'g'}),
 SS('Thatch',[8,1.2,11],E(28,{caps:1,b:1,bb:'hc'}),E(12,{c:'g'}),E(14,{b:1,bg:'tint'}),E(13,{b:1,bb:'hc'}),E(12,{b:1}),{i:1,c:'g'}),
 SS('Traditional',[6,1.15,12,'justify'],K(24,{al:'center',bb:'k'}),K(13,{al:'center',i:1}),E(14,{b:1}),E(13,{b:1}),E(12,{b:1,i:1}),{i:1,c:'k'}),
 SS('Word 2010',[10,1.15,11],E(26,{bb:'hc'}),E(12,{i:1}),E(14,{b:1}),E(13,{b:1}),E(11,{b:1}),{i:1,c:'k'})];
const SSC={hc:'var(--hc,#2f5496)',k:'#000',g:'#595959',w:'#fff',tint:'color-mix(in srgb,var(--hc,#2f5496) 16%,#fff)'};
const ssCss=o=>{if(!o)return'';let c='';
  if('b' in o||o.z)c+=`font-weight:${o.b?700:400};`;if(o.z)c+=`font-style:${o.i?'italic':'normal'};text-transform:${o.caps?'uppercase':'none'};`;else if(o.i!==undefined)c+='font-style:italic;';
  if(o.al)c+=`text-align:${o.al};`;if(o.c)c+=`color:${SSC[o.c]};`;
  if(o.bb)c+=`border-bottom:1px solid ${SSC[o.bb]};`;if(o.tb)c+=`border-top:1px solid ${SSC[o.tb]};border-bottom:1px solid ${SSC[o.tb]};padding:4px 0;`;
  if(o.bg)c+=`background:${SSC[o.bg]};padding:1px 4px;`;return c;};
const ssRules=SSETS.map((x,i)=>{if(!i)return'';const p=`.wd .page.ss${i}`,r=(sel,o)=>`${sel}{${ssCss(o)}${o.z?`font-size:${o.z}pt;`:''}}`;
  return r(`${p} .s-title`,x.t)+r(`${p} .s-sub`,x.s)+r(`${p} h1`,x.h1)+r(`${p} h2`,x.h2)+r(`${p} h3`,x.h3)+r(`${p} p.s-quote,${p} blockquote`,x.q);}).join('\n');
/* teks isi tiap kumpulan gaya: [spasi sesudah pt, spasi baris, ukuran pt, rata] */
const SSB=SSETS.map(x=>x.b);
const ssBody=SSB.map(([ps,lh,sz,al],i)=>{const f=`font-size:${sz}pt;${al?`text-align:${al};`:''}`;
  return `.wd .page.ss${i} p:not([class]),.wd .page.ss${i} li{${f}}.wd:not(.psu) .ssc.k${i}{--ps:${ps}pt;--lh:${lh}}.wd .ssc.k${i} .ssp{font-size:${(sz*.57).toFixed(1)}px;${al?`text-align:${al};`:''}}`;}).join('\n');
const ssCard=(x,i)=>{const t=x.t||{},h=x.h1||{};return `<button class="ssc k${i}" data-a="ss:${i}" title="${x.n}" aria-label="Gaya dokumen ${x.n}"><span class="sst" style="${ssCss(t)}${t.z?`font-size:${Math.min(17,Math.max(10,t.z*.55))}px;`:''}">Judul</span><span class="ssh" style="${ssCss(h)}">Judul 1</span><span class="ssp">Teks isi dokumen Anda tampil seperti ini dengan font dan spasi terpilih.</span><span class="ssn">${x.n}</span></button>`;};
/* galeri: semua preset kecuali bawaan (indeks 0) */
const ssCards=f=>SSETS.map((x,i)=>i?f(x,i):'').join('');
const CSS=`
.wd{--blue:#2b579a;--ln:#d4d4d4;--hf:"Calibri Light",Carlito,Calibri,sans-serif;--bf:Calibri,Carlito,"Segoe UI",sans-serif;height:100%;display:flex;flex-direction:column;font:12px "Segoe UI",system-ui,sans-serif;color:#444;background:#fff;position:relative}
.wd *{box-sizing:border-box}
.wd button,.wd select,.wd input{font:inherit;color:inherit}
.wd [hidden]{display:none!important}
.wd em{font-style:normal}
.wd .qat{height:26px;display:flex;align-items:center;justify-content:flex-start;position:relative;padding:0 4px 0 6px;font-size:13px}
.wd .qat .l{position:static;flex:none;display:flex;gap:0;align-items:center}
.wd .qat .fn{flex:1;min-width:0;max-width:none;margin:0 8px 0 4px;overflow-x:auto;overflow-y:hidden;white-space:nowrap;text-overflow:clip;text-align:center;scrollbar-width:none;touch-action:pan-x;-webkit-overflow-scrolling:touch;cursor:grab}
.wd .qat .fn::-webkit-scrollbar{display:none}
.wd .qat .w{background:var(--blue);color:#fff;font-weight:700;width:18px;height:16px;display:grid;place-items:center;font-size:11px;margin-right:2px}
.wd .qat button{background:none;border:0;cursor:pointer;width:22px;height:22px;color:#555}
.wd .qat button:hover{background:#e1e1e1}
.wd .tabs{display:flex;height:26px;border-bottom:1px solid var(--ln);background:#fff}
.wd .tab{background:none;border:1px solid transparent;border-bottom:0;padding:0 14px;cursor:pointer;height:26px;font-size:12px}
.wd .tab:hover{color:var(--blue)}
.wd .tab.on{border-color:var(--ln);background:#fff;color:var(--blue);height:26px}
.wd .tab.file{background:var(--blue);color:#fff;padding:0 22px;margin-right:6px;border:0}
.wd .b.tfxb{display:inline-flex;align-items:center;gap:1px}.wd .tfxb em{display:inline-flex;align-items:center;font-style:normal}.wd .tfxi{font:700 16px Calibri,Carlito,sans-serif;color:#fff;-webkit-text-stroke:1px #2b579a;text-shadow:0 0 4px #5b9bd5}.wd .tfxb .ar{font-style:normal;font-size:8px;margin-left:2px}
.wd .ribbon{height:88px;background:#fff;border-bottom:1px solid var(--ln);display:flex;padding:3px 4px 2px;overflow-x:auto;overflow-y:hidden;scrollbar-width:thin;white-space:nowrap;flex:none}
.wd .grp{display:flex;flex-direction:column;border-right:1px solid #e3e3e3;padding:0 6px}
.wd .gb{flex:none;height:64px;margin-bottom:3px;display:flex;gap:4px;align-items:center}
.wd .gn{text-align:center;font-size:11px;color:#666;height:15px;line-height:15px}
.wd .rows{display:flex;flex-direction:column;gap:2px}
.wd .page .toc p.tl,.wd .page .tof p.tl,.wd .tcd .box p.tl{display:flex;align-items:baseline;gap:4px}.wd p.tl i{flex:1;min-width:8px}
.wd .wpop.tcm{width:min(486px,calc(100% - 8px));padding:0;font-size:14px}.wd .tcm .pl{background:#eee;font-weight:700;padding:7px 9px}.wd .tcm button{display:block;width:100%;border:0;background:none;margin:0;padding:6px 10px;text-align:left;font:inherit;color:#333}.wd .tcm button:hover{background:#d5e1f2}.wd .tcm button:disabled{color:#aaa}
.wd .tcm .tpv{display:block;width:100%;box-sizing:border-box;padding:12px 4px 4px;font-size:11px}.wd .tcm .tpv em{display:block;font-style:normal;color:#2e74b5;font-size:15px}.wd .tcm .tpv span{display:flex;align-items:baseline;line-height:19px}.wd .tcm .tpv i{flex:1;border-bottom:1px dotted;margin:0 2px}.wd .tcm .c i{display:inline-block;width:28px;height:18px;vertical-align:-4px;color:#2b579a}.wd .tcm .c:disabled i{color:#aaa}.wd .tcm s{float:right;text-decoration:none}.wd .tcm u{display:block;text-decoration:none;color:#999;border:1px solid #ccc;padding:6px;margin-top:4px;text-align:center}
.wd .tcd{display:flex;flex-direction:column;gap:8px}.wd .tcd .tctabs{position:sticky;top:0;z-index:2;background:#fff;flex:none;display:flex;overflow-x:auto;border-bottom:1px solid #ccc}.wd .tcd .tctabs button{flex:none;border:0;background:#eee;padding:6px 10px}.wd .tcd .tctabs .on{background:#fff;border:1px solid #ccc;border-bottom:0}.wd .tcd .two{display:flex;flex-wrap:wrap;gap:14px}.wd .tcd .two>div{flex:1 1 220px;display:flex;flex-direction:column;gap:6px}
.wd .kcd label:not(.ck){display:flex;flex-direction:column;align-items:stretch;gap:4px}.wd .kcd label.ln{flex-direction:row;align-items:center;justify-content:flex-start;gap:8px}.wd .kcd label.ln select{flex:1;min-width:0}.wd .kcd label.sub{padding-left:22px}.wd .kcd input[type=text],.wd .kcd select{height:32px;min-width:0}.wd .kcd .kbt{display:flex;gap:6px}.wd .kcd .kbt button{flex:1;min-width:0;min-height:32px}.wd .kcd select:disabled,.wd .kcd .kbt button:disabled{opacity:.5}.wd .kcd input[type=text]{width:100%!important;box-sizing:border-box}.wd .ov .dbt button:disabled{opacity:.45}
.wd .page .idx{column-gap:36px}.wd .page .idx :where(p){margin:0}.wd .page .idx :where(p.s-idx1){margin-left:0.39cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx2){margin-left:0.78cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx3){margin-left:1.17cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx4){margin-left:1.56cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx5){margin-left:1.95cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx6){margin-left:2.34cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx7){margin-left:2.73cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx8){margin-left:3.12cm;text-indent:-.39cm}.wd .page .idx :where(p.s-idx9){margin-left:3.51cm;text-indent:-.39cm}.wd .page .idx p.tl,.wd .ixd .box p.tl{display:flex;align-items:baseline;gap:4px}.wd .ixd .box.pc{height:170px;overflow:auto}.wd .ixd .box.pc p{white-space:normal;margin-top:0;margin-bottom:4px}.wd .ixd .ln{justify-content:flex-start;gap:8px}.wd .ixd input.cols{width:64px;height:32px}.wd .ixd .bt{display:flex;flex-wrap:wrap;gap:6px}
.wd .mct{display:grid;grid-template-columns:minmax(0,1fr) 96px;gap:10px;align-items:start}.wd .mct .ki,.wd .mct .ka{display:flex;flex-direction:column;gap:8px;min-width:0}.wd .mct .ki>label:not(.ln){display:flex;flex-direction:column;align-items:stretch;gap:4px}.wd .mct .ki>label.ln{justify-content:flex-start;gap:8px}.wd .mct .ln select{flex:1;min-width:0;height:32px}.wd .mct textarea,.wd .mct input,.wd .mct .ds{width:100%!important;text-align:left;border:1px solid #888;background:#fff;box-sizing:border-box;font:inherit;resize:none}.wd .mct input{height:32px}.wd .mct .ka{padding-top:20px}.wd .mct .ka button{height:auto;min-height:40px;line-height:1.2;padding:4px}.wd .mct .ka button:disabled{opacity:.45}.wd .tak select,.wd .tak input{width:100%!important;box-sizing:border-box}.wd .tak input{height:32px}
.wd .page .toa :where(p.s-toa){margin:0 0 6pt .5cm;text-indent:-.5cm}.wd .page p.s-toah{margin:6pt 0 4pt;font-weight:700;font-size:12pt}.wd .toad .box p.s-toah{margin:0 0 8px;font-weight:700;font-size:16px}.wd .toad .box p.s-toa{margin-left:18px}.wd .page .toa p.tl,.wd .toad .box p.tl{display:flex;align-items:last baseline;gap:4px}.wd p.tl>*{text-indent:0}.wd .page .idx p.tl>span:first-child,.wd .ixd .box p.tl>span:first-child{padding-left:.39cm;text-indent:-.39cm}.wd .page .toa p.tl>span:first-child,.wd .toad .box p.tl>span:first-child{padding-left:.5cm;text-indent:-.5cm}.wd .toad select.cat{width:100%;font-size:14px}.wd .toad label.kl{display:flex;flex-direction:column;align-items:stretch;gap:4px}
.wd .ntl{text-align:left;display:flex;flex-direction:column;align-items:stretch;gap:4px}.wd .ntl textarea{width:100%;box-sizing:border-box;font:inherit;resize:none}.wd .wpop.ddl{font-size:15px}.wd .wpop.ddl .mi{white-space:nowrap}
.wd .tfd .box p{margin:0 0 8px;white-space:nowrap}.wd .tfd .box a{color:#0563c1;text-decoration:underline}.wd .tfd .box.pr{height:auto;min-height:44px;display:flex;justify-content:space-between;align-items:center}.wd .tfd .box.ds{height:auto;font-size:12px}.wd .tfd>label:not(.ln):not(.ck){display:flex;flex-direction:column;align-items:stretch;gap:4px}.wd .tfd .ln select.gy{width:190px}.wd .tfd .ln span.ck{display:flex;align-items:center;gap:6px}.wd .tfd .ln span.ck input{width:16px;height:16px;margin:0}.wd .tfd select:disabled,.wd .tfd input:disabled,.wd .tfd .bt button:disabled{opacity:.5}
.wd .xrd select:not([size]),.wd .xrd input.xst{height:32px}.wd .xrd select.ls{height:170px;width:100%;font-size:14px}.wd .xrd .ln.rs{justify-content:flex-start}.wd .xrd .ln input.xst{width:56px}.wd .xrd input:disabled+*,.wd .xrd select:disabled{opacity:.5}
.wd .ov.xed{pointer-events:none}.wd .ov.xed .dg{pointer-events:auto}.wd .xen .xg{display:grid;grid-template-columns:auto minmax(0,1fr) auto minmax(0,1fr);align-items:center;gap:6px 8px}.wd .xen .xg input{width:100%}.wd .xen>label.ln{padding-left:22px}.wd .xen input[type=text],.wd .xen select{height:32px;min-width:0;box-sizing:border-box}.wd .xen .xr1{display:flex;gap:8px;align-items:center}.wd .xen .xf{flex:1;font-style:italic}.wd .xen input[type=radio]{width:16px;height:16px;margin:0}.wd .xen :disabled{opacity:.5}
.wd .tcd .box{border:1px solid #888;height:120px;overflow:auto;padding:6px;font-size:14px}.wd .tcd .box.pr{height:44px}.wd .tcd label.ck{display:flex;flex-direction:row;justify-content:flex-start;align-items:center;gap:6px}.wd .tcd label.ck input{width:16px;height:16px;margin:0}.wd .tcd .ln{display:flex;flex-direction:row;justify-content:space-between;align-items:center;gap:8px}.wd .tcd .ln input,.wd .tcd .ln select{width:150px}.wd .tcd .ln.gy{justify-content:flex-start}.wd .tcd .gy span{flex:none;width:18px}.wd .tcd .gy input{margin-left:auto}.wd .tcd .bt{display:flex;justify-content:flex-end;gap:8px}.wd .tcd .bt button{padding:4px 14px}
.wd .rows.rf{align-items:flex-start;justify-content:flex-start;align-self:flex-start;gap:0}.wd .rows.rf .b.rw{justify-content:flex-start;height:21px}.wd .rows.rf .row{height:22px;align-items:center}.wd .rows.rf .row select,.wd .rows.rf .row .gdd{height:20px!important;min-height:0}
.wd .rows.rf .row:has([data-s=cstyle]){align-self:stretch;justify-content:flex-start;gap:5px;padding:0 0 0 6px}.wd .rows.rf .row:has([data-s=cstyle]) .ri{width:16px}
.wd [data-pane=home] .b:is([data-a=pshade],[data-a=pbord]) em{display:flex;align-items:center}.wd .gn{position:relative}.wd .gn .lch{position:absolute;right:-5px;bottom:0;width:15px;height:15px;min-width:0;padding:0;border:0;background:none;color:#666;display:grid;place-items:center;cursor:pointer}
.wd .tdm{display:flex;flex-direction:column;gap:2px;min-width:250px;max-height:70vh;overflow-y:auto;padding:4px}
.wd .tdm button{width:100%;display:flex;align-items:center;gap:12px;padding:4px 8px 4px 4px;border:1px solid transparent;background:none;text-align:left;cursor:pointer;color:#222;flex:none}.wd .tdm button.on{background:#dce8f7;border-color:#9dbbe3}.wd .tdm button:disabled{opacity:.4;cursor:default}
.wd .tdm hr{width:100%;border:0;border-top:1px solid #ddd;margin:2px 0}.wd .tdm em{display:grid;place-items:center;width:40px;font-style:normal}
.wd .tdd{display:flex;gap:10px}.wd .tdd fieldset{border:1px solid #ccc;padding:8px;margin:0;display:flex;flex-direction:column;align-items:center;gap:8px}.wd .tdd fieldset>div{display:flex;gap:8px}
.wd .tdd button{border:1px solid #888;background:#fff;padding:4px;cursor:pointer;color:#111}.wd .tdd button.on{border:2px solid #000;outline:1px dotted #000;outline-offset:-5px}.wd .tdd button:disabled{opacity:.4;cursor:default}
.wd .tdd button.h{width:160px;height:36px}.wd .tdd button.s{width:44px;height:84px;display:grid;place-items:center}.wd .tdd button.v{width:56px}
.wd .tdd .v span{writing-mode:vertical-rl}.wd .tdd .r90 span,.wd .tdd .r270 span{writing-mode:vertical-rl;text-orientation:sideways}.wd .tdd .r270 span{transform:rotate(180deg)}
.wd .tdp{width:130px;height:150px;border:1px solid #000;background:#fff;color:#111;padding:8px;overflow:hidden;white-space:normal;word-break:break-all;line-height:1.5}.wd .tdp>div{width:100%;height:100%}
.wd .tdp .tea{writing-mode:vertical-rl}.wd .tdp .t90,.wd .tdp .t270{writing-mode:vertical-rl;text-orientation:sideways}.wd .tdp .t270{transform:rotate(180deg)}
.wd span.ea270{display:inline-block;transform:rotate(-90deg)}
.wd .pcol{align-self:flex-start;padding:0 4px}.wd .pcol>b{font-size:11px;line-height:14px;font-weight:400;color:#444;text-align:left}.wd .pcol .nl{justify-content:flex-start;gap:4px}.wd .pcol .nlt{min-width:48px;text-align:left}.wd .pnb{display:flex;align-items:stretch;height:22px;border:1px solid #ababab;background:#fff}.wd .pnb:focus-within{border-color:#2b579a}.wd .pnb input{width:58px;min-width:0;height:auto;border:0;outline:0;padding:0 4px;background:transparent;font-family:inherit;font-size:12px;color:#222}.wd .pnsp{display:flex;flex-direction:column;width:15px}.wd .pnsp button{flex:1;min-height:0;display:grid;place-items:center;padding:0;border:0;background:none;color:#555;cursor:pointer;touch-action:manipulation}.wd .pnsp button:hover{background:#d5e1f2}.wd .pnb:has(input:disabled){opacity:.38;pointer-events:none}@media (pointer:coarse){.wd .pnb{height:28px}.wd .pnb input{font-size:16px}.wd .pnsp{width:24px}}
/* jendela data bagan dan dialog Pilih Sumber Data */
.wd .cdw{position:absolute;z-index:25;width:min(640px,calc(100% - 8px));background:#fff;border:2px solid #217346;box-shadow:0 6px 22px rgba(0,0,0,.3);font-size:13px;color:#222}
.wd .cdh{display:flex;align-items:center;gap:4px;padding:3px 4px 3px 10px;cursor:move;touch-action:none}
.wd .cdt{flex:1;text-align:center;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0}
.wd .cdi{display:flex;flex:none;margin-right:4px}.wd .cdh button{flex:none;display:grid;place-items:center;color:#444}
.wd .cdw{display:flex;flex-direction:column;box-sizing:border-box}
.wd .cdw.sized .cds{flex:1;min-height:0;max-height:none}
.wd .cdz{position:absolute;z-index:2;touch-action:none}
.wd .cdz.n,.wd .cdz.s{left:10px;right:10px;height:8px;cursor:ns-resize}
.wd .cdz.e,.wd .cdz.w{top:10px;bottom:10px;width:8px;cursor:ew-resize}
.wd .cdz.n{top:-5px}.wd .cdz.s{bottom:-5px}.wd .cdz.e{right:-5px}.wd .cdz.w{left:-5px}
.wd .cdz.ne,.wd .cdz.nw,.wd .cdz.se,.wd .cdz.sw{width:14px;height:14px}
.wd .cdz.ne{top:-6px;right:-6px;cursor:nesw-resize}.wd .cdz.sw{bottom:-6px;left:-6px;cursor:nesw-resize}
.wd .cdz.nw{top:-6px;left:-6px;cursor:nwse-resize}.wd .cdz.se{bottom:-6px;right:-6px;cursor:nwse-resize}
.wd .cdz.se::after{content:'';position:absolute;right:5px;bottom:5px;width:9px;height:9px;border-right:3px solid #217346;border-bottom:3px solid #217346}
@media(pointer:coarse){.wd .cdz.n,.wd .cdz.s{height:18px}.wd .cdz.e,.wd .cdz.w{width:18px}.wd .cdz.n{top:-10px}.wd .cdz.s{bottom:-10px}.wd .cdz.e{right:-10px}.wd .cdz.w{left:-10px}
 .wd .cdz.ne,.wd .cdz.nw,.wd .cdz.se,.wd .cdz.sw{width:30px;height:30px}.wd .cdz.ne{top:-12px;right:-8px}.wd .cdz.nw{top:-12px;left:-8px}.wd .cdz.se{bottom:-12px;right:-8px}.wd .cdz.sw{bottom:-12px;left:-8px}
 .wd .cdz.se::after{right:10px;bottom:14px}.wd .cdh{padding-top:8px}.wd .cdh button{position:relative;z-index:3}}
.wd .cdh button{border:0;background:none;width:30px;height:30px;font-size:17px;cursor:pointer}
.wd .cds{max-height:min(200px,32vh);overflow:auto;border-top:1px solid #ccc}
.wd .cds table{border-collapse:collapse;table-layout:fixed;width:100%;min-width:560px}
.wd .cds th{background:#f0f0f0;border:1px solid #d4d4d4;font-weight:400;height:22px;width:32px}
.wd .cds th ~ th{width:auto}
.wd .cds td{border:1px solid #d4d4d4;padding:0}
.wd .cds td input{width:100%;box-sizing:border-box;border:0;background:none;padding:3px 4px;font:inherit;outline-offset:-2px}
.wd .cds td input:focus{outline:2px solid #217346}
.wd .cds td input[inputmode=decimal]{text-align:right}
.wd .cds td.cs{background:#fdecec;border-color:#e8a0a0}.wd .cds td.cc{background:#f1ebfa;border-color:#b9a3dc}.wd .cds td.cv{background:#eaf1fd;border-color:#a9c3ee}
.wd .cdm{padding:4px 10px;color:#a33}
.wd .sdb button{padding:5px 6px}
.wd .dg.csrc{width:min(640px,96%);min-width:0;box-sizing:border-box}.wd .dg.csrc.enm{width:min(440px,94%)}.wd .dg.csrc.phn{width:min(430px,94%)}.wd .csrc .db input:not([type=checkbox]),.wd .csrc .db select{width:100%;min-width:0;box-sizing:border-box;margin:0}.wd .csrc .r{display:grid;grid-template-columns:104px minmax(0,1fr);gap:8px;align-items:center;margin:5px 0}.wd .csrc .r>span{text-align:right}.wd .csrc .top{display:flex;flex-wrap:wrap;column-gap:16px}.wd .csrc .top .r{flex:1 1 250px}.wd .csrc fieldset{border:1px solid #ccc;margin:8px 0;padding:4px 8px;min-width:0}.wd .csrc .au{display:flex;gap:8px;align-items:center;min-width:0}.wd .csrc .au>input{flex:1}.wd .csrc .au:has(.cn){flex-wrap:wrap}.wd .csrc .au>input.cn{flex:1 1 140px}.wd .csrc .db button{flex:none;width:auto;min-width:72px}.wd .csrc .ck{display:flex;gap:6px;align-items:center;flex:none}.wd .csrc .db input[type=checkbox]{width:18px;height:18px;flex:none;margin:0}.wd .csrc .tg{margin-top:8px}.wd .csrc .tg input{display:block;max-width:180px}.wd .csrc .rt{text-align:right;margin:4px 0}.wd .csrc .nm2{display:flex;gap:8px;margin-top:4px}.wd .csrc .nm2 select{flex:1;height:auto}.wd .csrc .nm2>div{display:flex;flex-direction:column;gap:6px}.wd .csrc .db button:disabled{opacity:.45}
.wd .wpop .mi.cst>span{display:flex;flex-direction:column;line-height:1.4}.wd .wpop .mi.cst{padding-top:4px;padding-bottom:4px}.wd .wpop .mi.cst b{margin:0;color:inherit}.wd .tcm .tpv.bpv i{border:0;margin:0}.wd .tcm .tpv.bpv span{display:block;line-height:1.35;margin:5px 0;white-space:normal}
.wd .dg.smgr{width:min(760px,96%);min-width:0;box-sizing:border-box}.wd .smgr .sm-sr{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:10px}.wd .smgr .sm-sr input{flex:1 1 180px;min-width:0}.wd .smgr .sm-sr select{flex:1 1 200px;min-width:0}.wd .smgr .sm-cols{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:10px}.wd .smgr .sm-col{flex:1 1 220px;min-width:0;display:flex;flex-direction:column}.wd .smgr .sm-hd{display:flex;justify-content:space-between;align-items:flex-end;gap:6px;min-height:36px;margin-bottom:4px}.wd .smgr .sm-mid{flex:0 0 96px;display:flex;flex-direction:column;justify-content:center;gap:6px}.wd .smgr .sm-lb{height:130px;overflow:auto;border:1px solid #ababab;background:#fff}.wd .smgr .sm-lb>div{display:flex;gap:6px;padding:4px 6px;cursor:pointer}.wd .smgr .sm-lb>div.on{background:#cde6f7}.wd .smgr .sm-lb i{flex:none;width:12px;font-style:normal}.wd .smgr .sm-lg{margin-top:4px}.wd .smgr .sm-lg span{display:inline-block;width:18px}.wd .smgr .sm-pv{min-height:80px;border:1px solid #ababab;background:#fff;padding:4px 8px;margin-top:4px;overflow-wrap:anywhere}.wd .smgr .sm-pv p{margin:4px 0}.wd .smgr .db button:disabled{opacity:.45}
@media(max-width:520px){.wd .smgr .sm-col{flex-basis:100%}.wd .smgr .sm-mid{flex:1 0 100%;flex-direction:row}.wd .smgr .sm-mid button{flex:1;min-width:0}.wd .smgr .sm-lb{height:90px}}
.wd .dg.sdg{width:min(660px,96%);min-width:0;max-height:94%;overflow:auto}
.wd .sds button{border:1px solid #bbb;border-radius:4px;background:#fff;padding:5px 9px;cursor:pointer;font-size:13px}
.wd .sds button:disabled{opacity:.4;cursor:default}
.wd .sdr{display:flex;gap:8px;align-items:center}.wd .sdr input{flex:1;min-width:0}
.wd .sds .sdw{display:block;margin:10px auto}
/* Pilih Sumber Data: ikon di kiri teks */
.wd .dg.sdg .sds button{display:inline-flex;align-items:center;justify-content:center;gap:5px;white-space:nowrap}
.wd .dg.sdg .sds button svg{flex:none;margin:0}
.wd .dg.sdg .sds .sdb button{padding:0 7px;gap:4px}
.wd .dg.sdg .sds .sdw{display:flex;width:max-content;margin:10px auto}
.wd .sdc{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:10px}.wd .sdc>div{flex:1 1 240px;min-width:0}.wd .sdc p{margin:0 0 4px}
.wd .sdb{display:flex;flex-wrap:wrap;gap:3px;border:1px solid #bbb;padding:3px}
.wd .sdl{height:170px;overflow:auto;border:1px solid #bbb;border-top:0}
.wd .sdi{display:flex;align-items:center;gap:10px;padding:4px 8px;cursor:pointer}.wd .sdi.cur{background:#e0e0e0}
.wd .db textarea.sv{width:100%;box-sizing:border-box}
.wd .chgal{display:flex;gap:2px;align-items:center}
.wd .chsv{display:grid;gap:2px}
.wd .chsv .b,.wd .chsall .b{width:62px;height:46px;min-width:0;padding:2px;border:1px solid #c6c6c6}
.wd .chgal img,.wd .chsall img{width:100%;height:100%;display:block;pointer-events:none}
.wd .chsv .b.cur,.wd .chsall .b.cur{border:2px solid #2b579a;background:#c5d8f0;padding:1px}
.wd .chsn{display:flex;flex-direction:column}
.wd .chsn .b{width:22px;min-width:0!important;height:20px!important;padding:0;border:1px solid #c6c6c6;font-size:9px;line-height:1}
.wd .chsall{display:grid;grid-template-columns:repeat(8,62px);gap:4px;padding:6px}
@media(max-width:560px){.wd .chsall{grid-template-columns:repeat(4,62px)}}
.wd .row{display:flex;gap:2px;align-items:center;height:26px}
.wd .rows.fnt{width:max-content}.wd .rows.fnt .row{justify-content:space-between}
.wd .b{min-width:24px;height:24px;border:1px solid transparent;background:none;display:inline-flex;align-items:center;justify-content:center;gap:5px;padding:0 4px;cursor:pointer}
.wd .b:hover{background:#e6e6e6;border-color:#cfcfcf}
.wd .b.on{background:#cde6f7;border-color:#92c0e0}
.wd .dg .gfc{justify-content:flex-start;gap:4px}.wd .dg .gfc .b{flex:none;height:30px;margin:0}.wd .dg .gfc .gdd{justify-content:space-between;padding:0 6px;background:#fff;border-color:#ababab}.wd .dg .gfc .gfont{width:180px;flex:0 1 180px!important;min-width:0!important}.wd .dg .gfc .gsize,.wd .dg .gfc .gclr{min-width:0!important;flex:none!important}.wd .dg .mr.gfc{display:flex!important;flex-wrap:nowrap!important}.wd .dg .gfc .gfont .v{overflow:hidden;white-space:nowrap;text-overflow:ellipsis}.wd .dg .gfc .gsize{width:64px}.wd .dg .gfc .gclr{width:40px;gap:2px}.wd .dg .gfc .b.on{background:#cde6f7;border-color:#92c0e0}.wd .dg .gfc .glh{margin-left:4px;flex:none!important;width:auto!important;min-width:44px!important;gap:4px;padding:0 6px}.wd .dg .gfc .glh .v:empty{display:none}.wd .dg .gfc .gclr>span{display:grid;place-items:center}.wd .dg .gfc .ar{font-style:normal;font-size:8px;color:#666}
.wd .dg .mr.gfc:has(.gscr){flex-wrap:nowrap}.wd .dg .gfc:has(.gscr) .gfont{width:auto;flex:1 1 0!important;font-size:12px;padding:0 4px}.wd .dg .gfc:has(.gscr) .gsize{width:48px;padding:0 4px}.wd .dg .gfc:has(.gscr) .gclr{width:40px;padding:0 2px}.wd .dg .gfc:has(.gscr) .gfont .v{font-size:12px!important}.wd .dg .gfc .gscr{flex:none;width:72px;height:30px;margin:0;padding:0 2px;border:1px solid #ababab;background:#fff;color:#000;font-size:12px}.wd .dg.fd [data-pane="1"]>.fdl,.wd .dg.fd [data-pane="1"] .fdr>.fdl:first-child:not(:only-child),.wd .dg.fd [data-pane="1"] .fdr>.fdl:only-child{display:grid;grid-template-columns:7.6em minmax(0,1fr);align-items:center;gap:6px;margin:0}.wd .dg.fd [data-pane="1"] .fdr{display:grid;grid-template-columns:minmax(0,1fr) 8.2em;align-items:center;gap:6px}.wd .dg.fd [data-pane="1"] .fdr>:only-child{grid-column:1/-1}.wd .dg.fd [data-pane="1"] .fdr>.fdl+.fdl{display:grid;grid-template-columns:auto minmax(0,1fr);align-items:center;gap:6px;margin:0;white-space:nowrap}.wd .dg.fd [data-pane="1"] select,.wd .dg.fd [data-pane="1"] input[type=number]{width:100%;min-width:0;box-sizing:border-box;margin:0}.wd .dg.fd [data-pane="1"] .fdr>.fdc{margin:0;min-width:0}.wd .dg.fd [data-pane="1"] .fdr:has([data-f=kpt]){grid-template-columns:7.6em minmax(0,1fr);gap:6px}.wd .dg.fd [data-pane="1"] .fdr>.fdc+.fdl{display:flex;flex-direction:row;align-items:center;gap:8px;margin:0;white-space:nowrap}.wd .dg.fd [data-pane="1"] [data-f=kpt]{width:5em!important;flex:none}.wd .dg.fd [data-pane="0"] .fdl{gap:2px;margin:0;line-height:16px}.wd .dg.fd [data-pane="0"] select:not([size]),.wd .dg.fd [data-pane="0"] input[type=text],.wd .dg.fd [data-pane="0"] input[type=number],.wd .dg.fd [data-pane="0"] .fdcol>*{height:28px;margin:0;box-sizing:border-box}.wd .dg.fd [data-pane="0"] .top input{width:100%}.wd .dg.fd [data-pane="0"] .top select[size]{height:66px;margin:0;box-sizing:border-box}.wd .dg.fd [data-pane="0"] .top>div{display:flex;flex-direction:column;gap:22px}.wd .dg .fdclr,.wd .cfp .fdclr{display:flex;align-items:center;gap:6px;width:100%;height:28px;margin:0;padding:0 6px;box-sizing:border-box;background:#fff;border:1px solid #ababab}.wd .dg .fdclr i,.wd .cfp .fdclr i{flex:1;height:14px;border:1px solid #888}.wd .dg .fdclr i[hidden],.wd .cfp .fdclr i[hidden]{display:none}.wd .dg .fdclr span:not(:empty),.wd .cfp .fdclr span:not(:empty){flex:1;text-align:center}.wd .dg .fdclr b,.wd .cfp .fdclr b{font-weight:400;font-size:10px}.wd .dg .fdclr:disabled,.wd .cfp .fdclr:disabled{opacity:.45}.wd .dg .db label:has(>[data-k=shadow]){display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:8px}.wd .dg [data-k=shadow]{width:18px;height:18px;margin:0;flex:none;order:-1}.wd .fxov{position:absolute;inset:0;z-index:1000}.wd:has(.fxov) .wpop{z-index:1002}.wd .cfp .fxpv{margin:0 12px 6px;padding:8px;background:#fff;border:1px solid #999;text-align:center;overflow:hidden;min-height:62px;box-sizing:border-box;flex:none}.wd .cfp .fxpv span{display:inline-block;white-space:nowrap}.wd .cfp .cfb{flex:1;min-height:0}.wd .cfp .fxft{display:flex;justify-content:flex-end;padding:8px 12px;border-top:1px solid #ddd}.wd .cfp .fxft button{min-width:90px;min-height:32px;border:1px solid #2b579a;background:#2b579a;color:#fff}.wd .cfp .cfr>span:first-child{flex:none;width:7.6em;text-align:left}.wd .cfp .cfr.rd{justify-content:flex-start}.wd .cfp .cfr.rd span{width:auto}.wd .cfp .cfr input[type=range]{flex:1;min-width:0;margin:0}.wd .cfp .cfr input[type=range]+input{width:66px;flex:none;margin:0}.wd .cfp .cfr select{width:150px;height:28px;margin:0}.wd .cfp .cfr .fdclr{width:80px;height:28px;border:1px solid #999;background:#fff}.wd .dg .gfc.biu{justify-content:flex-start;flex-wrap:nowrap;gap:2px}.wd .dg.fd{width:min(560px,96%);min-width:0;max-width:96%}.wd .dg.fd .db{max-height:none;overflow:visible;gap:6px}
.wd .fdtabs{display:flex;gap:2px;border-bottom:1px solid #ccc}.wd .dg .fdtabs button{border-bottom:0;background:#eee}.wd .dg .fdtabs button.on{background:#fff;color:var(--blue);font-weight:600}
.wd .fd [data-pane]{display:flex;flex-direction:column;gap:6px}.wd .fd h4{margin:4px 0 0;font-size:12px;font-weight:600;border-bottom:1px solid #ddd;padding-bottom:2px}
.wd .fxg{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:6px 10px;align-items:end}.wd .fxg.top{grid-template-columns:2fr 1.2fr 1fr;align-items:start}.wd .fxg.two{grid-template-columns:1fr 1fr;gap:4px 10px}
.wd .db .fdl{display:flex;flex-direction:column;align-items:stretch;justify-content:flex-start;gap:2px;min-width:0}.wd .fdl select,.wd .fdl input{width:100%;min-width:0;box-sizing:border-box}
.wd .fd label{text-align:left}.wd .db label.fdc{display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:6px}.wd .db label.fdc input{width:18px;height:18px;flex:none;margin:0}.wd .fdw{display:grid;grid-template-columns:48px minmax(0,1fr) auto 84px;gap:6px;align-items:center;margin:6px 0}.wd .fdw.k{grid-template-columns:auto 84px 1fr}.wd .fdw select{width:100%;min-width:0}.wd .fsp{display:flex;min-width:0}.wd .fsp input{flex:1;width:100%;min-width:0;appearance:textfield;-moz-appearance:textfield}.wd .fsp input::-webkit-inner-spin-button{-webkit-appearance:none}.wd .fsp>span{display:flex;flex-direction:column}.wd .dg .fsp button{height:50%!important;min-height:0;width:22px;padding:0;font-size:8px;line-height:1;border:1px solid #bbb;background:#f3f3f3;color:#222}.wd .fdr{display:grid;grid-template-columns:1fr 1fr;gap:10px;align-items:end}
.wd .fdcol{display:flex;gap:2px}.wd .db .fdcol input{flex:1;padding:0 2px}.wd .db .fdcol button{padding:0 4px;font-size:11px}.wd .db .fdcol button[aria-pressed=true]{background:#cde6f7;border-color:#92c0e0}
.wd .fdpv{display:flex;align-items:center;justify-content:center;gap:12px;border:1px solid #999;height:64px;flex:none;overflow:hidden}.wd .fdpv i{width:80px;flex:0 1 80px;border-bottom:1px solid #000}.wd .fdpv span{white-space:nowrap}
@media(max-width:520px){.wd .fxg,.wd .fxg.top{grid-template-columns:1fr 1fr}.wd .fxg.top>div{grid-column:1/-1}}
.wd .dg .gsep{flex:none;width:1px;height:22px;margin:0 4px;background:#ccc}.wd .dg .biu .b{flex:0 1 32px;min-width:26px;height:30px;padding:0}.wd .dg .biu .b.on{background:#cde6f7;border-color:#92c0e0}
.wd .b.big{flex-direction:column;height:62px;min-width:48px;gap:3px;font-size:11px}
.wd .b.big em{font-size:24px;line-height:1.1}
.wd .b.rw{height:20px;width:auto;min-width:26px;justify-content:center}
.wd select{height:23px;border:1px solid #ababab;background:#fff}
.wd .clr{position:relative;min-width:32px;height:24px;display:inline-flex;gap:1px;align-items:center;justify-content:center;padding:0 2px;cursor:pointer}
.wd .clr:hover{background:#e6e6e6}
.wd .clr span{padding:0 3px;line-height:1.1}
.wd .clr input{position:absolute;left:0;bottom:0;width:0;height:0;opacity:0;pointer-events:none;border:0;padding:0}
.wd .ddw{display:inline-flex}
.wd .dd{gap:1px;padding:0 3px}
.wd .dd em{display:grid;place-items:center}.wd .ic{display:block}
.wd .dd.vl{justify-content:space-between;padding:0 6px;border-color:#ababab;background:#fff;height:23px}
.wd .dd.vl .v{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.wd .dd .ar,.wd .clr .ar{font-style:normal;font-size:8px;color:#666}
.wd .nl small{color:#777;font-size:10px}.wd .nl input{width:46px}.wd .ri{display:grid;place-items:center;width:24px;color:#444}
.wd .wpop{position:absolute;z-index:40;background:#fff;border:1px solid #bbb;box-shadow:0 2px 8px rgba(0,0,0,.28);padding:2px 0;min-width:140px;overflow-y:auto;font-size:12px}
.wd .wpflex{display:flex;flex-direction:column;min-height:0;overflow:hidden!important}
.wd .wpflex>.wpflex{flex:0 1 auto;max-height:none!important}
.wd .wpbd{flex:0 1000 auto;min-height:44px;overflow-y:auto;overscroll-behavior:contain}
.wd .wpbd>[style*="max-height"]{max-height:none!important;overflow:visible!important}
.wd .wpop>[style*="max-height"]:not(.wpflex):not(.wpop){max-height:none!important;overflow:visible!important}
.wd .wpop:has(.wphd),.wd .wpop>[style*="max-height"]:has(.wphd){padding-top:0!important}
.wd .wpop .wphd{position:sticky;top:0;z-index:2}
.wd .wpft{flex:0 1 auto;min-height:0;overflow-y:auto;background:#fff}
.wd .fly>.wpbd,.wd .fly>.wpft{flex-shrink:1000;overflow-x:hidden}.wd .fly>.wpft{flex-shrink:1}
.wd .wpop .fly>.fcm.wpbd,.wd .wpop .fly>.fcm.wpft{width:auto}.wd .wpop .fly>.fcm.wpbd{padding-bottom:0}.wd .wpop .fly>.fcm.wpft{padding-top:0}
.wd .wpop.wpsub{display:flex;flex-direction:column;overflow:hidden!important}
.wd .wpop.fgm.wpsub{padding:0}.wd .fgm>.wpbd,.wd .fgm>.wpft{padding:0 6px}.wd .fgm>.wpft{padding-bottom:4px}
.wd .wpop .mi{display:flex;align-items:center;gap:10px;padding:6px 14px 6px 12px;cursor:pointer;white-space:nowrap}
.wd .wpop .mi:hover{background:#e6eefb}.wd .wpop .mi .ck{flex:none;width:20px;height:20px;display:grid;place-items:center;font-style:normal;color:#555}.wd .wpop .mi .ck.on{background:#d5e1f2;border:1px solid #9dbbe3}.wd .wpop .mi.cur{background:#dce8f7;font-weight:600}.wd .wpop .mi b{margin-left:auto;color:var(--blue)}
.wd .wpop .pal{padding:6px}.wd .wpop .pr{display:flex;gap:3px;margin-bottom:3px}
.wd .wpop .sw{width:20px;height:20px;border:1px solid #bbb;padding:0;cursor:pointer}
.wd .wpop .fcm{width:max-content;padding-top:0}.wd .fcm .pl:first-child{margin-top:0}.wd .fcm hr{width:100%}.wd .wpop .fcm hr+.mi,.wd .fcm hr+.fit.nc{border-top:0;margin-top:0}.wd .wpop .fcm.wpflex{padding-left:0;padding-right:0}.wd .fcm>.wpbd,.wd .fcm>.wpft{padding-left:6px;padding-right:6px}.wd .fcm .pr{gap:4px}.wd .fcm .sw{flex:none;min-width:0;margin:0}.wd .fcm .tn{margin:5px 0}.wd .fcm .tn .pr{margin:0}.wd .fcm .tn .sw{border-width:0 1px}.wd .fcm .tn .pr:first-child .sw{border-top-width:1px}.wd .fcm .tn .pr:last-child .sw{border-bottom-width:1px}
.wd .fcm .pl{background:#f0f0f0;color:#333;font-weight:700;padding:4px 6px;margin:4px -6px}
.wd .fcm .fit{display:flex;align-items:center;gap:10px;width:100%;margin:0;padding:6px 4px;border:0;background:none;color:inherit;font:inherit;text-align:left;cursor:pointer}.wd .fcm .fit:hover{background:#e6eefb}.wd .fcm .fit .sw{display:block}.wd .fcm .fit b{margin-left:auto}.wd .fcm .mi{padding-left:4px;padding-right:4px}
.wd .fcm .sw.on{outline:2px solid #e8a33d;outline-offset:0;position:relative}
.wd .fcm .fit.nc{border-top:1px solid #ddd;border-radius:0;margin-top:3px}.wd .fcm .fit.nc .sw{background:#fff;border:1px solid #9dc3f0}.wd .fcm .fit.on{background:#e6eefb}.wd .fcm .fit.on .sw{border-color:#5b9bd5;box-shadow:inset 0 0 0 2px #dce9f9}.wd .fcm .mi{border-top:1px solid #ddd}
.wd .wpop.fgm{position:fixed;z-index:41;width:max-content;padding:0 6px 4px;overflow:visible}.wd .fgm .pl{background:#f0f0f0;color:#333;font-weight:700;padding:5px 8px;margin:0 -6px 4px}.wd .fgm .fit{display:flex;align-items:center;gap:10px;width:100%;margin:0;padding:7px 4px;border:0;border-top:1px solid #ddd;border-radius:0;background:none;color:inherit;font:inherit;cursor:pointer}.wd .fgm .fit:hover{background:#e6eefb}.wd .fgm .sw{display:block}
.wd .fgm .fgr{display:grid;grid-template-columns:repeat(5,44px);gap:3px;margin-bottom:4px}.wd .fgm .fgr button,.wd .gdir button{width:44px;height:44px;min-width:0;margin:0;padding:3px;border:2px solid transparent;background:none;cursor:pointer}.wd .fgm .fgr i,.wd .gdir i{display:block;width:100%;height:100%;border-radius:6px;border:1px solid #b8c4d6;box-sizing:border-box}.wd .fgm .fgr button:hover,.wd .fgm .fgr .on,.wd .cfp .gdir .on{border-color:#a9c4ee;background:#c5d8f0}
.wd:has(.grp) .wpop{z-index:1001}.wd .gdir{display:flex;flex-wrap:wrap;gap:3px;padding-left:14px}.wd .grp .cfr select{width:130px;height:28px}.wd .gbt button{width:34px;height:30px;border:1px solid #999;background:#fff;font-size:18px}.wd .gbt button:disabled{opacity:.4}
.wd .gbar{position:relative;height:38px;margin:4px 12px 8px 26px}.wd .gtrk{height:16px;border:1px solid #888}.wd .cfp .gstp{position:absolute;top:14px;width:18px;height:22px;margin-left:-9px;padding:0;background:var(--c);border:1px solid #444;border-radius:8px 8px 3px 3px;touch-action:none}.wd .cfp .gstp.on{outline:2px solid #2b579a;outline-offset:1px}
.wd .galnav{display:flex;flex-direction:column;align-self:flex-start;height:64px}.wd .galnav .b{flex:1;min-width:24px;width:24px;height:auto;min-height:0;padding:0;font-size:9px;border:1px solid var(--ln)}
.wd .gal{display:grid;grid-template-columns:repeat(auto-fill,86px);grid-auto-rows:100%;gap:2px;flex:none;box-sizing:border-box;width:clamp(268px,calc(100vw - 920px),600px);height:64px;border:1px solid var(--ln);padding:2px;overflow:hidden}
.wd .sty{flex:none;width:86px;height:58px;background:none;border:1px solid transparent;cursor:pointer;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;gap:4px;overflow:hidden}
.wd .sty:hover{border-color:#f5c35d;background:#fdf1c9}
.wd .sty span{font:11pt Calibri,Carlito,sans-serif;white-space:nowrap}
.wd .sty small{font-size:11px;color:#555;white-space:nowrap}
.wd .rbar{height:20px;background:#fff;border-bottom:1px solid var(--ln);display:flex;justify-content:center;overflow:hidden;flex:none}
.wd .ruler{position:relative;height:20px;flex:none;font-size:9px;color:#555;user-select:none}
.wd .ruler .rs{position:absolute;top:4px;height:12px;background:#dfe3e8}
.wd .ruler .mid{position:absolute;top:4px;height:12px;background:#fff;border:1px solid #cfd4da}
.wd .ruler .tk{position:absolute;top:8px;width:1px;height:4px;background:#888}
.wd .ruler b{position:absolute;top:3px;transform:translateX(-50%);font-weight:400}
.wd .ruler .mk{position:absolute;top:12px;width:0;height:0;border:5px solid transparent;border-bottom:7px solid #777;cursor:ew-resize}
.wd .desk{flex:1;overflow:auto;padding:12px 0 24px;background:linear-gradient(#f8f8f8,#ececec)}
.wd .wsheet{width:max-content;min-width:100%;display:flex;justify-content:center}
.wd .paper{position:relative;background:#fff;border:1px solid #ababab;flex:none}
.wd .page{overflow-x:clip}
.wd .paper.bd{outline-offset:-24px}
.wd .wml{position:absolute;inset:0;overflow:hidden;pointer-events:none}
.wd .wml i{position:absolute;left:0;right:0;display:grid;place-content:center;font:normal 700 var(--wms,110px) var(--wmf,Calibri),Calibri,sans-serif;color:var(--wmc,#000);white-space:nowrap}
.wd .wml i::after{content:var(--wmt,"DRAF");opacity:var(--wmo,.08);transform:rotate(var(--wmr,-45deg))}
.wd .cm{position:absolute;width:30px;height:30px;border:0 solid #bbb;pointer-events:none}
.wd .cm.a{left:calc(var(--ml) - 30px);top:calc(var(--mt) - 30px);border-width:0 1px 1px 0}
.wd .cm.b{left:calc(100% - var(--mr));top:calc(var(--mt) - 30px);border-width:0 0 1px 1px}
.wd .cm.c{left:calc(var(--ml) - 30px);top:calc(100% - var(--mb));border-width:1px 1px 0 0}
.wd .cm.d{left:calc(100% - var(--mr));top:calc(100% - var(--mb));border-width:1px 0 0 1px}
.wd .page{--hc:#2f5496;outline:none;font:11pt/var(--lh,1.08) var(--bf);color:#000;word-wrap:break-word}
.wd .page.col{background-image:repeating-linear-gradient(to bottom,transparent 0,transparent calc(var(--ph) - 2px),#c9c9c9 calc(var(--ph) - 2px),#c9c9c9 var(--ph))}
.wd .pgap{user-select:none;pointer-events:none;display:flow-root}
.wd .page tr.pgap{display:table-row}.wd .page tr.pgap:not(.pghd)>td{border:0;padding:0;min-width:0}
.wd .hfl{position:absolute;inset:0;pointer-events:none}
.wd .hf{position:absolute;pointer-events:auto;font:10pt/1.2 var(--bf);color:#555;outline:none;overflow:hidden;min-height:18px;cursor:text;word-wrap:break-word}
.wd .hf:hover{outline:1px dashed #9ab}
.wd .hf:focus{outline:1px dashed #2b579a;background:rgba(43,87,154,.06);color:#000}
.wd .hf:empty:not(:focus):hover::before{content:attr(data-ph);color:#999}
/* ===== Responsif: tablet & ponsel ===== */
.wd .tabs{overflow-x:auto;scrollbar-width:none}.wd .tabs::-webkit-scrollbar{display:none}
.wd .tab{flex:none;white-space:nowrap}
.wd .ribbon{-webkit-overflow-scrolling:touch}

.wd.rc .ribbon{display:none}
.wd .dg{min-width:min(340px,92vw)}.wd .db input,.wd .db select{max-width:100%}
.wd .toast{max-width:calc(100% - 32px)}
@media (pointer:coarse){
 .wd .qat{height:36px}.wd .qat button{width:28px;height:32px;font-size:16px}
 .wd .tabs{height:36px}.wd .tab{height:36px;padding:0 16px;font-size:13px}.wd .tab.on{height:36px}
 .wd .ribbon{height:106px}.wd .gb{height:80px}.wd .gn{height:16px;line-height:16px}
 .wd .row{height:36px}.wd .b{min-width:34px;height:34px}.wd .b.rw{height:24px;min-width:34px}.wd .rows{gap:3px}
 .wd .b.big{height:78px;min-width:56px}
 .wd select{height:34px;font-size:16px}.wd .clr{min-width:40px;height:34px}.wd .dd.vl{height:34px}.wd .wpop .mi{padding:11px 18px 11px 14px;font-size:15px}.wd .wpop .sw{width:28px;height:28px}
 .wd .gal{height:84px}.wd .galnav{height:84px}.wd .sty{height:78px}
 .wd.wd .status{height:30px}.wd.wd .status button{width:28px;height:28px;font-size:16px}
 .wd.wd .menu{top:72px;bottom:30px}.wd .menu button{padding:16px 24px}
 .wd .find input[type=text],.wd .db input,.wd .db select,.wd input[type=number]{font-size:16px;height:34px}
 .wd .find button,.wd .dbt button,.wd .db button{height:34px;padding:0 14px}
}
@media (max-width:900px){
 .wd .rbar{display:none}
}
@media (max-width:700px){

 .wd .menu{width:min(260px,86vw)}
 .wd.wd .status .s{gap:10px}.wd.wd .status{font-size:10px;white-space:nowrap}.wd.wd .status .s{white-space:nowrap;flex:none}.wd.wd .status .s:first-child>span:nth-child(n+2){display:none}.wd .zr{width:56px!important;vertical-align:middle}.wd.wd .status button{width:26px}.wd.wd .status .zv{display:inline-block;min-width:28px;text-align:right}
 .wd.wd .find{left:8px;right:8px;grid-template-columns:auto 1fr}
 .wd.wd .find input[type=text]{width:100%;min-width:0}
 .wd .find .fb{flex-wrap:wrap}
 .wd .sp{right:8px;top:80px;width:min(220px,80vw)}
 .wd .desk{padding:8px 0 16px}
}
@media (max-height:500px){.wd .desk{padding:6px 0 12px}}
@media print{.wd .hf{outline:none!important;background:none!important;color:#555!important}.wd .hf:empty::before{content:none!important}.wd .pgap,.wd .pgap div{background:none!important}.wd .wsheet{zoom:1!important}}
.wd .page p{margin:0 0 var(--ps,8pt)}
.wd .page h1,.wd .g1{font:400 16pt var(--hf);color:var(--hc);margin:12pt 0 0}
.wd .page h2,.wd .g2{font:400 13pt var(--hf);color:var(--hc);margin:2pt 0 0}
.wd .page h3{font:400 12pt var(--hf);color:#1f3763;margin:2pt 0 0}
.wd .s-title{font:28pt/1 var(--hf);margin:0 0 8pt}
.wd .s-sub{color:#5a5a5a;letter-spacing:.75pt}
.wd .page p.s-quote,.wd .s-quote{font-style:italic;color:#404040;text-align:center;margin:10pt 36pt 8pt}
.wd .page p.s-iq,.wd .s-iq{font-style:italic;color:var(--hc,#2f5496);text-align:center;border:solid var(--hc,#2f5496);border-width:1px 0;padding:8pt 0;margin:18pt 48pt}
.wd .s-ref1{font-variant:small-caps;color:#5a5a5a}.wd .s-ref2{font-variant:small-caps;font-weight:700;color:var(--hc,#2f5496)}.wd .s-book{font-style:italic;font-weight:700;letter-spacing:.25pt}
.wd .page p.s-list{margin-left:36pt}
.wd .page p.s-tof{margin:0}
.wd .sty .s-quote,.wd .sty .s-iq{margin:0;padding:0}
.wd .s-em1{font-style:italic;color:#404040}.wd .s-em2{font-style:italic}
.wd .s-em3{font-style:italic;font-weight:700;color:var(--hc,#2f5496)}.wd .s-strong{font-weight:700}
.wd .page p.s-nosp{margin:0}
.wd .sty .s-title{font-size:20pt}.wd .sty .g1,.wd .sty .g2{margin:0}.wd .sty>:first-child{margin-top:auto;margin-bottom:auto}.wd .sty small{flex:none;padding-bottom:4px}
.wd .page table{border-collapse:collapse;margin:0 0 8pt}
.wd .page td,.wd .page th{border:1px solid #000;padding:2pt 5.4pt;min-width:60px;vertical-align:top}
.wd .page img{max-width:100%}
.wd .page ul,.wd .page ol{margin-top:0;margin-bottom:0}
.wd .page li[data-mk]::marker{content:attr(data-mk) "  "}.wd .page li[data-in]{list-style-position:inside}
.wd .lsb{display:inline-flex}.wd .ribbon .lsb .b.lsa{min-width:11px;width:11px;padding:0;font-size:8px}
.wd .page .eq{display:inline-block;vertical-align:middle;user-select:all;-webkit-user-select:all}
.wd .page .eq.eqd{display:block;text-align:center;margin:6pt 0}
@font-face{font-family:'AlMath';src:url(lib/latinmodern-math.otf) format('opentype')}
.wd .page .eq math{font-family:'AlMath',"Cambria Math","STIX Two Math","Noto Sans Math","Latin Modern Math",math;font-size:1.1em;color:inherit}
.wd .page blockquote{margin:8pt 36pt;font-style:italic;color:#404040}
.wd .page .fnote{font-size:9pt;margin:0}
.wd .page.marks p::after,.wd .page.marks h1::after,.wd .page.marks h2::after,.wd .page.marks h3::after,.wd .page.marks li::after{content:"¶";color:#2b579a;font-size:10pt}
::highlight(wdfind){background:#ffd54a;color:#000}
.wd .find .fw{display:flex;align-items:center;gap:6px;min-width:0}
.wd.wd .find .fw input{flex:0 0 70%;width:70%;min-width:0}
.wd .find .fcnt,.wd .find .fsp{flex:1;min-width:0;text-align:center;color:#555;white-space:nowrap;font-variant-numeric:tabular-nums}
.wd .find{position:absolute;right:24px;top:52px;z-index:9;background:#fff;border:1px solid #aaa;box-shadow:0 6px 18px rgba(0,0,0,.3);padding:10px;display:grid;grid-template-columns:auto 170px;gap:6px;align-items:center}
@media (pointer:coarse){.wd.wd .find{top:72px}}
.wd .find input[type=text]{height:24px;border:1px solid #aaa;padding:0 4px}
.wd .find .fb{grid-column:1/3;display:flex;gap:4px;justify-content:flex-end}
.wd .find button{height:24px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer;padding:0 8px}
.wd .status{background:var(--blue);color:#fff;height:22px;display:flex;align-items:center;justify-content:space-between;padding:0 8px;font-size:11px;text-transform:uppercase;flex:none}
.wd .status .s{display:flex;gap:18px;align-items:center}
.wd .status button{background:none;border:0;color:#fff;cursor:pointer;width:20px;height:20px;font-size:13px;text-transform:none}
.wd .status button.on{background:rgba(255,255,255,.25)}
.wd .status input{width:130px}
.wd.reading .status{background:#f3f3f3;color:var(--blue);border-top:1px solid #c6c6c6}
.wd.wd.reading .status .s:first-child{gap:10px}
.wd.reading .status button{color:var(--blue)}
.wd.reading .status button.on{background:var(--blue);color:#fff}
.wd .tab.rd,.wd .ribbon.rtools{display:none}
.wd.reading .tab.rd{display:block}
.wd.reading .tab[data-tab]:not(.rd),.wd.reading .ribbon:not(.rtools){display:none!important}
.wd.reading:not(.rc) .ribbon.rtools:not([hidden]){display:flex}
.wd.reading .find>span:nth-of-type(3),.wd.reading .find>span:nth-of-type(4),.wd.reading .find [data-a=frep],.wd.reading .find [data-a=frall]{display:none}
.wd.reading.rt-sepia .paper{filter:sepia(.5)}
.wd.reading.rt-dark .paper{filter:invert(.9) hue-rotate(180deg)}
.wd.reading.rt-dark .page img{filter:invert(1) hue-rotate(180deg)}
::highlight(wdtts){background:#b9e3ff;color:#000}
.wd .menu{position:absolute;z-index:10;top:52px;left:0;bottom:22px;width:260px;background:#2b579a;color:#fff;padding:8px 0}
.wd .menu button{display:block;width:100%;background:none;border:0;color:#fff;text-align:left;padding:12px 24px;cursor:pointer;font-size:14px}
.wd .menu button:hover{background:rgba(255,255,255,.18)}
.wd .menu hr{border:0;border-top:1px solid rgba(255,255,255,.3);margin:6px 0}
.wd .toast{position:absolute;right:16px;bottom:36px;background:#323130;color:#fff;padding:8px 14px;z-index:20;max-width:360px}
.wd .pntbar{position:absolute;left:50%;transform:translateX(-50%);display:flex;align-items:center;gap:8px;background:#fff;border:1px solid #2b579a;border-radius:8px;box-shadow:0 2px 10px rgba(0,0,0,.25);padding:3px 6px;z-index:21;white-space:nowrap}
.wd .pntbar button{min-height:28px;padding:0 12px;border:1px solid #2b579a;border-radius:6px;background:#fff;color:#2b579a;font:inherit}
.wd .pntbar button[data-p=ok]{background:#2b579a;color:#fff}
/* seleksi teks hanya di lembar kerja dan kolom isian */
.wd{-webkit-user-select:none;user-select:none;-webkit-touch-callout:none}
.wd .page,.wd input,.wd textarea,.wd [contenteditable=""],.wd [contenteditable="true"],.wd [contenteditable="plaintext-only"]{-webkit-user-select:text;user-select:text;-webkit-touch-callout:default}
.wd .wopt section[hidden]{display:none}
.wd.wd .wopt .db{grid-template-columns:minmax(0,1fr);align-content:start}.wd.wd .wopt nav{flex-direction:row;border-right:0;border-bottom:2px solid #2b579a;position:sticky;top:0;background:#fff;z-index:1}
/* tab Opsi Word digeser kiri/kanan bila layar tidak cukup */
.wd.wd .wopt nav{flex-wrap:nowrap;min-width:0;overflow-x:auto;overflow-y:hidden;touch-action:pan-x;overscroll-behavior-x:contain;scrollbar-width:none}.wd.wd .wopt nav::-webkit-scrollbar{display:none}.wd.wd .db .wopt-tab{flex:none;white-space:nowrap}
.wd .db .wopt-tab{height:36px;padding:0 18px;text-align:center;background:none;border-radius:6px 6px 0 0;color:#2b579a}.wd.wd .db .wopt-tab.on{background:#2b579a;color:#fff}
.wd .dg ul.tlist{margin:2px 0 6px;padding-left:40px;line-height:1.5}
.wd .page a{color:#0563c1}
.wd .page .toc a,.wd .page .tof a,.wd .page .bib a{color:inherit;text-decoration:none}
.wd .clr.big .lbl{font-size:11px;text-align:center}
.wd .ssgal{display:grid;grid-template-columns:repeat(4,70px);grid-auto-rows:62px;height:64px;overflow:hidden;scroll-behavior:smooth;border:1px solid var(--ln);background:#fff;align-self:flex-start}
.wd .ssc{display:flex;flex-direction:column;align-items:stretch;gap:2px;padding:3px 5px;border:2px solid transparent;background:#fff;text-align:left;overflow:hidden;cursor:pointer;color:#222}
.wd .ssc.on{border-color:#98c6ea}
.wd .ssc .sst{font:15px/1.15 var(--hf);--hc:#2f5496}
.wd .ssc .ssh{font:9px/1.3 var(--hf);color:#2f5496;--hc:#2f5496}
.wd .ssc i{flex:1;min-height:10px;background:repeating-linear-gradient(#999 0 1px,transparent 1px 4px)}
@media (min-width:900px){.wd .ssgal{grid-template-columns:repeat(7,70px)}}
@media (min-width:1500px){.wd .ssgal{grid-template-columns:repeat(14,70px)}}
@media (pointer:coarse){.wd .ssgal{height:84px;grid-auto-rows:82px}}
/* menu tab Desain */
.wd .page a{color:var(--hl,#0563c1)}.wd .page.efx :is(img[data-shape],img[data-chart]){filter:var(--efx)}
.wd .dm{max-width:min(94vw,760px)}.wd .dm .dmh{background:#eee;font-weight:700;padding:5px 10px}
.wd .dm .pgc{width:max-content}.wd .dm .pgc .dmh{padding:6px 10px}.wd .dm .pgc .pr{display:flex;gap:3px;justify-content:center;margin:6px 0}.wd .dm .pgc .pr .sw{width:20px;height:20px;min-width:0;margin:0;padding:0;border:1px solid #bbb}.wd .dm .pgc .tn{margin:6px 0}.wd .dm .pgc .tn .pr{margin:0}.wd .dm .pgc .tn .sw{border-width:0 1px}.wd .dm .pgc .tn .pr:first-child .sw{border-top-width:1px}.wd .dm .pgc .tn .pr:last-child .sw{border-bottom-width:1px}.wd .dm .pgc .mi{display:flex;align-items:center;justify-content:flex-start;gap:12px;padding:5px 8px;border-top:1px solid #eee}.wd .dm .pgc .bx{width:24px;height:24px;flex:none;display:grid;place-items:center}.wd .dm .pgc .bx .ic{width:18px;height:18px}.wd .dm .pgc .bx.e{border:1px solid transparent}.wd .dm .pgc .bx.on{background:#e5f1fb;border-color:#7fb0dd}.wd .dm hr{border:0;border-top:1px solid #ddd;margin:3px 0}
.wd .dmg{display:grid;gap:5px;padding:6px}.wd .dmt{border:2px solid transparent;background:none;padding:2px;display:flex;flex-direction:column;align-items:center;gap:2px;min-width:0;cursor:pointer}.wd .dmt.on,.wd .dmt:hover{border-color:#98c6ea;background:#e6eefb}
.wd .dmt small{font-size:11px;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.wd .tp{position:relative;width:64px;height:52px;border:1px solid #666;background:#fff;display:block;text-align:left;overflow:hidden}.wd .tp b{font-weight:400;font-size:21px;margin-left:6px}.wd .tp .sw8{position:absolute;left:5px;bottom:6px}.wd .tp em{position:absolute;right:0;top:0;bottom:0;width:8px}
.wd .sw8{display:flex;gap:1px}.wd .sw8 i{width:6px;height:8px}.wd .dm .mi .sw8 i{width:13px;height:14px}.wd .dmi{font-style:normal;display:flex}
.wd .dm .df>i{font-style:normal;font-size:19px;width:46px;height:46px;border:1px solid #44546a;display:grid;place-content:center;grid-auto-flow:column;flex:none}.wd .df big{font-size:16px}.wd .dm .mi.off{opacity:.45;cursor:default}
.wd .wp{width:100%;aspect-ratio:3/4;border:1px solid #333;display:grid;place-items:center;overflow:hidden;background:#fff}.wd .wp b{color:#d5d5d5;font-size:12px;white-space:nowrap}.wd .wp .dg45{transform:rotate(-45deg)}
.wd .dmd{display:flex;gap:10px;flex-wrap:wrap}.wd .dmd>*{flex:1;min-width:200px}.wd .cr{display:flex;justify-content:space-between;align-items:center;gap:10px;margin:2px 0}
.wd .smp{display:flex}.wd .smp>div{flex:1;display:flex;flex-direction:column;align-items:center;gap:8px;padding:10px 4px}.wd .smp .sh{width:40px;height:28px}.wd .smp .br{display:flex;align-items:flex-end;gap:1px;height:42px}.wd .smp .br i{width:11px}
.wd .smf{border:1px solid #999;padding:6px 10px;max-width:260px}.wd .smf h4{margin:0;font-weight:400;font-size:20px}.wd .smf p{margin:4px 0}
.wd .dg{max-height:94%;overflow:auto}
.wd .ssc .sst,.wd .ssc .ssh{flex:none;padding-top:0!important;padding-bottom:0!important}
.wd .ssc .ssn{flex:none;font:8px/1.2 "Segoe UI",sans-serif;color:#666;text-align:center;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.wd .dg .nm{width:100%;box-sizing:border-box}.wd .dm .ssc{height:72px}
/* tata letak tab Desain */
.wd [data-pane=design] .b.big,.wd [data-pane=design] .clr.big{height:64px;justify-content:flex-start;padding:2px 5px 0;gap:2px}
.wd [data-pane=design] .b.big em,.wd [data-pane=design] .clr.big>span:first-child{height:32px;display:grid;place-items:center;border:0!important;padding:0}
.wd [data-pane=design] .b.big .ic,.wd [data-pane=design] .clr.big .ic{width:30px;height:30px}
.wd [data-pane=design] .b.big[data-a="dm:thm"] .ic{width:32px;height:32px}
.wd [data-pane=design] .big .lbl{font-size:12px;line-height:14px;text-align:center}
.wd [data-pane=design] .b.dd.big .lbl .ar{display:block;margin:0}
.wd [data-pane=design] .clr.big .lbl .ar{margin-left:3px}
.wd [data-pane=design] .rows{height:64px;justify-content:space-around;align-items:flex-start}
.wd [data-pane=design] .rows .b .ic{width:20px;height:20px}
.wd [data-pane=design] .rows .b{font-size:12px}
.wd [data-pane=design] .ssgal,.wd [data-pane=design] .galnav{height:64px}
.wd [data-pane=design] .ssgal{grid-auto-rows:62px}
@media (pointer:coarse){.wd [data-pane=design] .b.big,.wd [data-pane=design] .clr.big,.wd [data-pane=design] .rows,.wd [data-pane=design] .ssgal,.wd [data-pane=design] .galnav{height:80px}.wd [data-pane=design] .ssgal{grid-auto-rows:78px}.wd [data-pane=design] .rows .b{height:26px}}
.wd .page.fx1 :is(h1,h2,h3){text-shadow:1px 1px 2px rgba(0,0,0,.3)}
.wd .page.fx2 :is(h1,h2){border-bottom:1px solid var(--hc)}
${ssRules}
${ssBody}
.wd .page :is(td,th){--bit:none;--bib:none;--bil:none;--bir:none;--bwt:0px;--bwb:0px;--bwl:0px;--bwr:0px}
.wd .page :is(td,th):is([data-bt],[data-bb],[data-bl],[data-br]){position:relative}
.wd .page :is(td,th):is([data-bt],[data-bb],[data-bl],[data-br])::after{content:"";position:absolute;z-index:1;pointer-events:none;top:calc(-1*var(--bwt));bottom:calc(-1*var(--bwb));left:calc(-1*var(--bwl));right:calc(-1*var(--bwr));-webkit-print-color-adjust:exact;print-color-adjust:exact;background:var(--bit) left top repeat-x,var(--bib) left bottom repeat-x,var(--bil) left top repeat-y,var(--bir) right top repeat-y}
.wd .wpop .bsl{width:120px}
.wd .wpop .bsl .mi{display:flex;justify-content:center;align-items:center;min-height:30px;padding:2px 8px;border:3px solid transparent}
.wd .wpop .bsl .mi.cur{border-color:#c5d5ee}
.wd .wpop .bsl.bwl{width:110px}
.wd .wpop .bgal{width:min(420px,calc(100vw - 12px))}
.wd .wpop .bgal .hd{background:#f0f0f0;font-weight:700;padding:6px 10px}
.wd .wpop .bgal .gr{display:grid;grid-template-columns:repeat(7,1fr);padding:2px}
.wd .wpop .bgal .gr button{display:flex;justify-content:center;align-items:center;height:40px;min-width:0;padding:0;border:2px solid transparent;background:none;cursor:pointer;overflow:hidden}
.wd .wpop .bgal .gr button:hover,.wd .wpop .bgal .gr button.cur{background:#c5d8f0}
.wd .wpop .bgal .gr svg{max-width:100%}
.wd .wpop .bgal .mi{display:flex;align-items:center;justify-content:flex-start;gap:8px;border-top:1px solid #ddd;padding:6px 10px}
.wd .wpop .bgal .mi svg{width:18px;height:18px}
.wd .al9{display:grid;grid-template-columns:repeat(3,23px);grid-auto-rows:20px;gap:1px;align-content:start;margin-right:4px}
.wd .al9 .b{width:23px;height:20px;min-width:0;min-height:0;padding:0}
.wd .pstbtn{display:flex;flex-direction:column;align-items:stretch}.wd .pstbtn .b.big{flex:1;min-height:0;height:auto}.wd .pstbtn [data-a=pastemenu]{flex:none;height:18px;font-size:10px;padding:0}.wd .pstm{width:250px}.wd .pstm .hd{background:#f0f0f0;font-weight:700;padding:6px 10px}.wd .pstm .ics{display:flex;flex-wrap:wrap;gap:4px;padding:6px 10px 6px 30px}.wd .pstm .ics button{width:36px;height:36px;padding:4px;border:1px solid transparent;background:none;cursor:pointer}.wd .pstm .ics button:hover,.wd .pstm .ics button.on{background:#cde6f7;border-color:#7fb0dd}.wd .pstm .mi{padding:7px 10px 7px 30px;border-top:1px solid #ddd}.wd .pstm hr{display:none}
.wd .opt{align-self:center;flex:none;display:grid;place-items:center;width:28px;height:24px;margin-right:6px;padding:0;border:0;background:none;color:var(--blue);cursor:pointer}
.wd .dg.wopt{width:min(640px,96%);min-width:0;max-width:96%;box-sizing:border-box}.wd .wopt .db{display:grid;grid-template-columns:130px minmax(0,1fr);gap:10px;max-height:65vh}.wd .wopt nav{border-right:1px solid #ddd;display:flex;flex-direction:column}.wd .db .wopt-tab{height:32px;border:0;text-align:left;background:#c5d8f0}.wd .wopt section{display:flex;flex-direction:column;gap:10px;min-width:0}.wd .wopt h4{margin:0;padding:5px 8px;background:#eee}.wd .wopt .db label.sl{flex-direction:column;align-items:stretch;gap:3px}.wd .wopt .db label.ck{justify-content:flex-start;gap:8px}.wd .wopt .db label.ck input{width:18px;height:18px;flex:none;margin:0}
@media(max-width:560px){.wd .wopt .db{grid-template-columns:minmax(0,1fr)}.wd .wopt nav{border-right:0;border-bottom:1px solid #ddd}}
.wd .dg.pspec{width:min(480px,96%);min-width:0;max-width:96%;box-sizing:border-box}.wd .pspec .as{display:grid;grid-template-columns:auto minmax(0,1fr);gap:12px;align-items:start}.wd .db .pspec-r{justify-content:flex-start;gap:6px}.wd .db .pspec-r input{width:16px;height:16px;margin:0}.wd .pspec .db select{height:auto;width:100%}.wd .pspec .res{border-top:1px solid #ddd;padding-top:8px;min-height:48px}
.wd .ptag{position:absolute;right:12px;bottom:34px;z-index:20;height:30px;padding:0 10px;border:1px solid #999;border-radius:4px;background:#fff;box-shadow:0 2px 8px rgba(0,0,0,.25);cursor:pointer}
.wd .page .csel{box-shadow:inset 0 0 0 999px rgba(43,87,154,.22)}
.wd .page.blksel,.wd .page.blksel *{user-select:none!important;-webkit-user-select:none!important;-webkit-touch-callout:none}
.wd .page.erasing,.wd .page.erasing *{cursor:cell!important;user-select:none}
.wd .wpop .bmenu{min-width:220px}
.wd .wpop .bmenu .mi{display:flex;align-items:center;justify-content:flex-start;gap:10px;padding:3px 10px 3px 6px;white-space:nowrap}
.wd .wpop .bmenu i{display:grid;place-items:center;width:24px;height:24px;border:1px solid transparent;flex:none}
.wd .wpop .bmenu .lit i{background:#cde6f7;border-color:#7fb0dd}
.wd .wpop .bmenu .dis{opacity:.4;pointer-events:none}
.wd .page td[data-dgd],.wd .page td[data-dgu],.wd .page th[data-dgd],.wd .page th[data-dgu]{-webkit-print-color-adjust:exact;print-color-adjust:exact;background-image:linear-gradient(to top right,transparent calc(50% - var(--dgdw,0px)),var(--dgd,transparent) 0 calc(50% + var(--dgdw,0px)),transparent 0),linear-gradient(to bottom right,transparent calc(50% - var(--dguw,0px)),var(--dgu,transparent) 0 calc(50% + var(--dguw,0px)),transparent 0)!important}
.wd .tgl-layer{position:absolute;left:0;top:0;pointer-events:none;z-index:2}
.wd .tgl-layer i{position:absolute;box-sizing:border-box;border:dashed #8aa9d6}
.wd.reading .tgl-layer{display:none}
.wd .page.drawtbl,.wd .page.drawtbl *{cursor:crosshair!important;touch-action:none;user-select:none}
.wd .page.ln{counter-reset:ln var(--lns,0)}
.wd .page.ln :is(p,h1,h2,h3,li){position:relative;counter-increment:ln}
.wd .page.ln :is(p,h1,h2,h3,li)::before{content:counter(ln);position:absolute;left:calc(-26px - var(--lnd,8px));width:26px;text-align:right;font:9pt Calibri,sans-serif;color:#777}
.wd .page{position:relative;isolation:isolate}.wd .page img.msel{outline:2px dashed #2b579a}
.wd .page.grid{background-image:linear-gradient(#0002 1px,transparent 1px),linear-gradient(90deg,#0002 1px,transparent 1px);background-size:var(--grid,19px) var(--gridy,var(--grid,19px))}
.wd .page img.sel,.wd .page img.msel{touch-action:none}.wd .page img.sel::selection,.wd .page hr.sel::selection{background:transparent}.wd .page img{-webkit-user-drag:none}.wd .page img{cursor:move}
.wd .page img.sel,.wd .page table.sel,.wd .page hr.sel{outline:2px solid #2b579a}
/* ===== Tab kontekstual (Format Tabel / Gambar / Garis) + gagang objek ===== */
.wd .tab.ctx{color:#9c4a00;background:#fff1e0;border-color:#f0c79a;font-weight:600}
.wd .tab.ctx.on{background:#fff;color:#9c4a00;border-bottom:2px solid #fff}
.wd .ribbon.cx{background:#fffaf3}
.wd .ribbon .na{opacity:.38;filter:grayscale(1);cursor:default;pointer-events:none}.wd .stym button:disabled{opacity:.4;cursor:default}.wd .ribbon.cx button:disabled{opacity:.38;filter:grayscale(1);cursor:default;background:none;border-color:transparent}
.wd .tso em{display:none!important}
.wd .tso .b::before{content:"";width:13px;height:13px;flex:none;box-sizing:border-box;border:1px solid #777;background:#fff;margin-right:5px}
.wd .tso .b.on::before{border-color:#2b579a;background:#fff url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 12'%3E%3Cpath d='M2 6l3 3 5-6' fill='none' stroke='%232b579a' stroke-width='2'/%3E%3C/svg%3E") center/11px no-repeat}
/* ukuran ikon tambahan */
.wd .ic.car,.wd .b .ic.car{width:9px;height:9px;display:inline-block;flex:none}
.wd .b[data-a=lsp] em{display:flex;align-items:center;gap:1px}
.wd .wpop .mi span>.ic{display:inline-block;width:18px;height:18px;vertical-align:-4px;margin-right:8px}
.wd .spi button .ic,.wd .bl button .ic,.wd .sli button .ic{width:16px;height:16px}
.wd [data-h=mv] .ic{width:14px;height:14px;margin:auto}
.wd .tso .b.on{background:transparent;border-color:transparent}
.wd .rows.pen{gap:0;padding:0;margin:0}
.wd .rows.pen .row,.wd .rows.pen .b,.wd .rows.pen .clr{height:19px!important;min-height:0!important;margin-top:0;margin-bottom:0;padding-top:0;padding-bottom:0}
.wd .hnd{position:absolute;pointer-events:none;z-index:6}
.wd .hnd i{position:absolute;pointer-events:auto;touch-action:none;background:#fff;border:2px solid #2b579a;width:12px;height:12px;border-radius:50%;margin:-6px 0 0 -6px;font-style:normal}
.wd .hnd i[data-h=e]{left:100%;top:50%;cursor:ew-resize}
.wd .hnd i[data-h=s]{left:50%;top:100%;cursor:ns-resize}
.wd .hnd i[data-h=se]{left:100%;top:100%;cursor:nwse-resize}
.wd .hnd i[data-h=mv]{left:0;top:-26px;margin:0;width:24px;height:24px;border-radius:4px;display:grid;place-items:center;font-size:15px;line-height:1;cursor:move;color:#2b579a}
.wd .hnd.nomv i[data-h=mv],.wd .hnd.hr i[data-h=s],.wd .hnd.hr i[data-h=se]{display:none}
.wd .dropl{position:absolute;z-index:7;background:#2b579a;pointer-events:none}
@media (pointer:coarse){.wd .hnd i{width:20px;height:20px;margin:-10px 0 0 -10px}.wd .hnd i[data-h=mv]{width:32px;height:32px;top:-38px;margin:0;font-size:20px}}
@media print{.wd .hnd,.wd .dropl{display:none!important}}
.wd .page.marks [data-kn="1"]{box-shadow:-6px 0 0 -3px #2b579a}
.wd .page.marks .xe::after{content:" XE";color:#2b579a;font-size:8pt}
.wd .page.marks .ta::after{content:" TA";color:#7030a0;font-size:8pt}
.wd .page .xe,.wd .page .ta{border-bottom:1px dotted #999}
.wd input[type=number]{height:23px;border:1px solid #ababab;width:58px}
.wd .nl{display:flex;align-items:center;gap:3px}
.wd .ov{position:absolute;inset:0;background:rgba(0,0,0,.25);z-index:30;display:grid;place-items:center}
.wd .dg{background:#fff;border:1px solid #888;box-shadow:0 4px 18px rgba(0,0,0,.3);padding:14px 16px;min-width:340px;max-width:92%}
.wd .dg h3{margin:0 0 10px;font-size:14px;font-weight:600;color:var(--blue)}
.wd .dg.zipdg{width:min(430px,94%);min-width:0}.wd .dg.zipdg .db label{display:flex;justify-content:flex-start;text-align:left;align-items:flex-start;gap:8px;padding:2px 0 2px 14px;cursor:pointer}
.wd .zipdg .db input{flex:none;width:16px;height:16px;margin:1px 0 0;padding:0}
.wd .zipdg .dbt .ok{order:-1}
.wd .dg.zipdg .db label>span{flex:1;margin:0;text-align:left}
.wd .zipdg .zh{display:flex;align-items:center;gap:8px}.wd .zipdg .zh::after{content:"";flex:1;border-top:1px solid #ddd}
.wd .sdg{width:min(540px,94%);min-width:0;max-width:94%;max-height:94%;overflow:auto;font-size:13px}
.wd .sdg .sh,.wd .sdg .sf{display:flex;align-items:center;gap:8px}.wd .sdg .sh h3{flex:1;margin:0}.wd .sdg .cl{border:0;background:none;font-size:22px;cursor:pointer}
.wd .sdg fieldset{border:0;border-top:1px solid #ddd;margin:10px 0 0;padding:4px 0 0;min-width:0}.wd .sdg legend{padding:0 8px 0 0}
.wd .sdg .sk{display:flex;flex-wrap:wrap;align-items:center;gap:8px 14px}.wd .sdg .by{flex:1 1 150px;min-width:0}
.wd .sdg select,.wd .sdg input[type=text]{height:30px;border:1px solid #aaa;background:#fff}.wd .sdg .oth{width:44px;text-align:center}
.wd .sdg label{display:flex;align-items:center;gap:6px;min-height:28px}.wd .sdg .sr{display:flex;flex-wrap:wrap;column-gap:14px}
.wd .sdg .so{display:flex;align-items:center;gap:8px}.wd .sdg .lang{width:100%}
.wd .sdg :disabled,.wd .sdg .dis{opacity:.5}
.wd .sdg .sf{margin-top:14px}.wd .sdg .sf span{flex:1}.wd .sdg .sf button{height:32px;min-width:76px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer}.wd .sdg .sf .ok{background:var(--blue);color:#fff;border-color:var(--blue)}
.wd .db{display:flex;flex-direction:column;gap:8px;max-height:60vh;overflow:auto}
.wd .db input,.wd .db select{height:26px;border:1px solid #aaa;padding:0 4px}
.wd .db select[size]{height:auto}
.wd .dbt{display:flex;gap:6px;justify-content:flex-end;margin-top:12px}
.wd .dbt button,.wd .db button{height:26px;border:1px solid #aaa;background:#f3f3f3;padding:0 12px;cursor:pointer}
.wd .dbt .ok{background:var(--blue);color:#fff;border-color:var(--blue)}
/* popup Paragraf: empat tombol satu baris, sejajar dan sama tinggi seperti Word */
.wd .dg .dbt:has(>.ptab){display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.6fr) minmax(0,1fr) minmax(0,1fr);gap:8px;align-items:stretch}.wd .dg .dbt:has(>.ptab)>button{width:100%;min-width:0;height:auto;min-height:30px;margin:0;padding:2px 4px;box-sizing:border-box;line-height:1.2;white-space:normal}
.wd .dg.sgd{display:grid;grid-template-columns:1fr auto auto;width:min(400px,94%);min-width:0;max-width:94%;max-height:94%;overflow:auto;padding:0;border-radius:8px}
.wd .sgd h3{margin:0;padding:12px 14px;font-weight:400;font-size:15px;color:inherit;background:#f3f6fb}
.wd .sgd .sg-help,.wd .sgd .sg-x{border:0;background:#f3f6fb;width:44px;font-size:18px;cursor:pointer}
.wd .sg-tip{position:absolute;inset:0;z-index:5}
.wd .sg-tip>div{position:absolute;box-sizing:border-box;width:min(280px,calc(100% - 16px));background:#fffbe6;color:#111;border:1px solid #e5d58a;border-radius:8px;box-shadow:0 8px 28px rgba(0,0,0,.4)}
.wd .sg-tip>div::before{content:'';position:absolute;top:-6px;left:calc(var(--ax) - 5px);width:10px;height:10px;background:#fffbe6;border:solid #e5d58a;border-width:1px 0 0 1px;transform:rotate(45deg)}
.wd .sg-tip header{display:flex;align-items:center;padding:4px 4px 0 14px;font-size:14px}
.wd .sg-tip header b{flex:1}.wd .sg-tip header button{width:40px;height:34px;border:0;background:none;color:#111;font-size:16px;cursor:pointer}
.wd .sg-tip p{overflow:auto;margin:0;padding:4px 14px 14px;font-size:13px;line-height:1.45}
.wd .sgd .db,.wd .sgd .dbt{grid-column:1/-1}
.wd .sgd .db{max-height:none;padding:12px 10px 0;gap:8px;font-size:13px}
.wd .sgd .db label{display:flex;flex-direction:column;align-items:stretch;justify-content:flex-start;gap:3px}
.wd .sgd .db input[type=text],.wd .sgd .db input[type=email],.wd .sgd textarea{box-sizing:border-box;width:100%;border:1px solid #aaa;background:#fff;padding:3px 4px;font:inherit}
.wd .sgd textarea{resize:none;height:4em}
.wd .sgd .db label.sg-ck{flex-direction:row;align-items:center;gap:8px;min-height:26px}
.wd .sgd .db .sg-ck input{flex:none;width:16px;height:16px;margin:0;accent-color:var(--blue)}
.wd .sgd .dbt{justify-content:center;gap:12px;padding:0 10px 14px}
.wd .sgd .dbt button{min-width:88px;border-radius:4px}
.wd .sgd .dbt .ok{background:#fff;color:inherit;border:2px solid var(--blue)}
.wd .wpop.objtip{position:absolute;width:250px;max-width:92vw;padding:10px 12px;white-space:normal;pointer-events:none}
.wd .objtip b{display:block;margin-bottom:6px}.wd .objtip p{margin:0;color:#555;line-height:1.4}
.wd .obd .ob-tabs{display:flex;gap:2px;border-bottom:1px solid #aaa}
.wd .sgd .db .ob-tabs button{border-bottom:0;background:#eee;height:30px}
.wd .sgd .db .ob-tabs button[aria-selected=true]{background:#fff;font-weight:600}
.wd .obd .ob-new,.wd .obd .ob-file{min-height:170px;display:flex;flex-direction:column;gap:4px}
.wd .obd [hidden]{display:none}
.wd .obd .ob-list{flex:1;border:1px solid #888;padding:2px}
.wd .obd .ob-list div{padding:3px 4px;cursor:default;user-select:none}
.wd .obd .ob-list div[aria-selected=true]{background:#0078d7;color:#fff}
.wd .obd .ob-row{display:flex;gap:6px}.wd .sgd.obd .ob-row input{flex:1;min-width:0}
.wd .obd p{margin:6px 0;color:#555}
.wd .eqgal .eqprev{text-align:left;white-space:nowrap}.wd .eqgal math{math-style:normal;font-size:11pt}
.wd .wpop .eqoff{opacity:.4;pointer-events:none}
.wd .symq{display:grid;grid-template-columns:repeat(5,40px);padding:4px 6px}
.wd .symq button,.wd .symg button{border:1px solid transparent;background:none;width:40px;height:36px;min-width:0;padding:0;font-size:17px;font-family:Cambria,"Segoe UI Symbol",serif;cursor:pointer}
.wd .symq button:hover,.wd .symg button:hover{background:#cde6f7;border-color:#7fb0dd}
.wd .symall{max-height:50vh;overflow:auto}.wd .symg{display:grid;grid-template-columns:repeat(auto-fill,minmax(34px,1fr));margin:2px 0 8px}
.wd .symg button{width:auto;height:34px}
.wd .sgd.numd{width:min(320px,94%)}
.wd .sgd.rnd .dbt{justify-content:flex-end;gap:10px;padding:16px 16px 14px}.wd .sgd.rnd .dbt button{min-width:100px}.wd .sgd.rnd .db{padding:14px 16px 0}
.wd .numd .num-list{height:min(132px,30vh);flex:none;overflow:auto;border:1px solid #888;padding:2px}
.wd .numd .num-list div{padding:0 3px;line-height:21px;white-space:nowrap;cursor:default;user-select:none}
.wd .numd .num-list div[aria-selected=true]{background:#0078d7;color:#fff}
@media(max-width:900px){.wd .numd .num-list{height:30vh}.wd .numd .num-list div{line-height:30px}}
@media(max-width:900px){.wd .sgd .db textarea{height:6em;font-size:16px}}
.wd .dg.sgd.dtd{width:min(660px,94%)}
.wd .sgd.dtd .db{flex-direction:row;flex-wrap:wrap;align-items:stretch;gap:14px}
.wd .dtd .dt-l{flex:3 1 260px;display:flex;flex-direction:column;gap:3px;min-width:0}
.wd .dtd .dt-list{height:min(340px,38vh);overflow:auto;border:1px solid #888;background:#fff;padding:2px}
.wd .dtd .dt-list div{padding:0 3px;line-height:20px;white-space:nowrap;cursor:default;user-select:none}
.wd .dtd .dt-list div[aria-selected=true]{background:#0078d7;color:#fff}
.wd .dtd .dt-r{flex:1 1 170px;display:flex;flex-direction:column;justify-content:space-between;gap:10px}
.wd .dtd .dt-r select{width:100%}
.wd .sgd.dtd .dbt{justify-content:flex-end;gap:8px;padding:14px 10px}
.wd .sgd.dtd .dbt .dt-def{margin-right:auto}
@media(max-width:900px){.wd .dtd .dt-list{height:30vh}.wd .dtd .dt-list div{line-height:30px}}
/* pola Ubah Gaya untuk popup tanpa .db: Urutkan Teks, editor persamaan */
.wd .dg.sdg:has(>.popb),.wd .dg.eqdg{display:flex;flex-direction:column;max-height:94%;overflow:hidden}
.wd .dg>.popb{flex:0 1 auto;min-height:0;max-height:66vh;overflow:auto;overscroll-behavior:contain}
.wd .dg>.sh,.wd .dg>.sf,.wd .dg.eqdg>h3,.wd .dg.eqdg>.dbt{flex:none}
.wd .dg.eqdg>.popb{height:66vh}
.wd .dg.eqdg>.popb>.eqtabs{position:sticky;top:0;z-index:5;flex:none;background:#fff}
/* pola Ubah Gaya: judul & tombol diam, hanya isi yang digulir (maks. 66% tinggi layar) */
.wd .dg.tetap{display:flex;flex-direction:column;max-height:94%;overflow:hidden}
.wd .dg.tetap>h3,.wd .dg.tetap>.dbt{flex:none}
.wd .dg.tetap>.db{flex:0 1 auto;min-height:0;max-height:66vh;overflow:auto;overscroll-behavior:contain}
.wd .dg.tetap:not(.dtd)>.db>*{flex:none}
.wd .dg.sgd.tetap{display:grid;grid-template-rows:auto minmax(0,1fr) auto}
.wd .dg.sgd.dtd.tetap>.db{align-content:flex-start}
.wd .dg.tetap .symall{max-height:none;overflow:visible}
.wd .dg.tetap>.db>:is(.mtabs,.fdtabs,.ob-tabs){position:sticky;top:0;z-index:5;background:#fff}
.wd .dg.tetap>.db:has(>.mtabs){height:66vh}
.wd .dg.tetap.wopt>.db{height:75vh!important;max-height:75vh}
.wd .dg.tetap.pdn>.db{height:75vh;max-height:75vh;overflow:hidden}
.wd .dg.tetap.pdn:not(.dtd)>.db>.pg-list{flex:1 1 0;min-height:0;max-height:none}
.wd .dg.fx .db .fr{flex-wrap:wrap;row-gap:4px}
.wd .dg.tetap.sart>.db{height:66vh;display:flex;flex-direction:column}
.wd .dg.tetap.sart>.db>.sa{flex:1 1 0;min-height:0;max-height:none}
.wd .dg.tetap.bgn>.db{height:66vh;display:flex;flex-direction:column}
.wd .dg.tetap.bgn>.db>.bgw{flex:1 1 0;min-height:0}
/* HP: kategori bagan di atas, dua baris, lanjut ke kanan dan bisa digeser */
@media (max-width:600px),(pointer:coarse) and (max-height:500px){.wd .dg.bgn .bgw{flex-direction:column;width:100%!important}.wd .dg.bgn .bgw>.cl{display:grid;grid-auto-flow:column;grid-template-rows:repeat(2,34px);grid-auto-columns:max-content;gap:2px 4px;width:auto!important;min-width:0;overflow-x:auto!important;overflow-y:hidden!important;border-right:0!important;border-bottom:1px solid #ddd;padding-bottom:4px;touch-action:pan-x;overscroll-behavior-x:contain}.wd .dg.bgn .bgw>.cl>div{white-space:nowrap;padding:3px 8px 3px 4px!important}.wd .dg.bgn .bgw>.cl+div{min-height:0}}
@media(max-width:640px){.wd .dg.sart .sa>.sac{position:sticky;top:0;z-index:2;background:#fff}}
.wd .dg.sgd.bbo{width:min(720px,94%)}
.wd .dg.sgd.bbo.tetap>.db{flex-direction:row;flex-wrap:wrap;align-content:flex-start;gap:12px}
.wd .dg.sgd.bbo.tetap>.db>*{flex:1 1 270px;min-width:0;display:flex;flex-direction:column;gap:4px}
.wd .bb-list{height:min(200px,26vh);min-height:96px;overflow:auto;border:1px solid #888;background:#fff}
.wd .bb-list table{border-collapse:collapse;min-width:100%;white-space:nowrap;cursor:default;user-select:none}
.wd .bb-list th{position:sticky;top:0;background:#fff;font-weight:400;text-align:left;border-right:1px solid #ddd;border-bottom:1px solid #ddd}
.wd .bb-list th,.wd .bb-list td{padding:5px 8px;max-width:150px;overflow:hidden;text-overflow:ellipsis}
.wd .bb-list tr[aria-selected=true]{background:#0078d7;color:#fff}
.wd .bb-act{display:flex;gap:6px;margin-top:4px}.wd .db .bb-act button{flex:1;padding:0 4px}.wd .db .bb-act button:disabled{opacity:.45}
.wd .bb-pv{height:min(176px,22vh);min-height:110px;overflow:auto;border:1px solid #888;background:#fff;padding:14px}
.wd .bb-page{zoom:.6;min-height:100%;box-sizing:border-box;border:1px solid #ccc;padding:18px;color:#000;font:11pt/1.3 Calibri,Carlito,sans-serif;overflow-wrap:anywhere;pointer-events:none}
.wd .bb-page img{max-width:100%}.wd .bb-ds{color:#666}
.wd .sgd.bbm .db label{display:grid;grid-template-columns:5.8em minmax(0,1fr);align-items:center;gap:8px}
/* galeri AutoText / Bagian Cepat, dialog Bidang dan Rumus */
.wd .wpop .mi>svg.ic{flex:none}.wd .qp-it{padding:4px 8px;cursor:pointer}.wd .qp-it:hover{background:#e6eefb}.wd .qp-it>b{display:block;color:#555}
.wd .wpop:has(.qpp){display:flex;flex-direction:column;overflow:hidden;padding:0}
.wd .qpp{display:flex;flex-direction:column;min-height:0}
.wd .qpb{flex:0 1000 auto;min-height:0;max-height:66vh;overflow:auto;overscroll-behavior:contain}
.wd .qpf{flex:0 1 auto;min-height:32px;overflow:auto;border-top:1px solid #ddd}.wd .qpb:empty{display:none}.wd .qpb:empty+.qpf{border-top:0}
.wd .qp-pv{height:80px;overflow:hidden;border:1px solid #000;background:#fff;pointer-events:none}.wd .qp-pv>div{zoom:.7;padding:4px;color:#000;font:11pt/1.3 Calibri,Carlito,sans-serif}.wd .qp-pv img{max-width:100%}
.wd .fl-list{height:min(220px,26vh);min-height:90px;overflow:auto;border:1px solid #888;background:#fff;padding:2px}
.wd .fl-list div{padding:3px 4px;cursor:default;user-select:none}.wd .fl-list div[aria-selected=true]{background:#0078d7;color:#fff}
.wd .fl-p,.wd .fl-c{display:flex;flex-direction:column;gap:6px}.wd .fl-p[hidden],.wd .fl-c[hidden]{display:none}
.wd .fld .db select,.wd .fld .db input{box-sizing:border-box;width:100%}.wd .fld .db select[size]{height:auto}
.wd .dg.sgd.bbo.fld.tetap>.db>.fl-ds{flex-basis:100%}.wd .fl-ds span{display:block;padding-left:14px}
.wd .sgd.fld .dbt{justify-content:flex-end;gap:8px}.wd .sgd.fld .dbt button{min-width:0}.wd .sgd.fld .dbt .fl-opt{margin-right:auto}.wd .sgd.fld .dbt .fl-opt[hidden]{display:block;visibility:hidden}.wd .dg.sgd.bbo.fld.tetap>.db>.fl-mf{flex-basis:100%;flex-direction:row;align-items:center;gap:8px}.wd .sgd.fld .db .fl-mf input{width:auto}
.wd .sgd .dbt .ok:disabled{opacity:.45}
.wd .sgd.bbm .db :is(input,select,textarea){box-sizing:border-box;width:100%;min-width:0;margin:0}.wd .sgd.bbm textarea{height:4.5em}
.wd .play{display:grid;grid-template-columns:repeat(5,56px);gap:4px;padding:6px}.wd .play button{height:52px;padding:0;border:1px solid transparent;background:none;display:grid;place-items:center;cursor:pointer}.wd .play button:hover{border-color:#7fb0dd;background:#cde6f7}
.wd .pstg{display:flex;border:1px solid #ccc;background:#fff}
.wd .pstv{display:grid;grid-template-columns:repeat(9,42px);grid-auto-rows:56px;height:56px;overflow:hidden}
.wd .pstn{display:flex;flex-direction:column;border-left:1px solid #ccc}
.wd .pstn button{flex:1;min-height:0;width:20px;padding:0;border-bottom:1px solid #ddd;font-size:11px;line-height:1}
.wd .pstall{display:grid;grid-template-columns:repeat(9,54px);grid-auto-rows:54px;padding:4px}
@media (max-width:540px){.wd .pstall{grid-template-columns:repeat(6,52px)}}
.wd .pst{width:100%;height:100%;display:grid;place-items:center;padding:0}.wd .pst span{display:block;width:32px;height:26px;overflow:hidden}
.wd .pst span svg{display:block;width:100%;height:100%}
.wd .fdg{width:min(498px,94%);background:#f0f0f0;color:#1a1a1a;border:1px solid #999;border-radius:8px;box-shadow:0 8px 28px rgba(0,0,0,.3);font-size:14px}
.wd .ov:has(.fdg){overflow:auto;align-items:safe center}
.wd .ov:has(.fdg.tetap){grid-template-rows:100%;align-items:center}
.wd .fdg.tetap{display:flex;flex-direction:column;max-height:94%;overflow:hidden}
.wd .fdg.tetap>.fhd{flex:none}.wd .fdg.tetap>.fbd{flex:0 1 auto;min-height:0;max-height:66vh;overflow:auto;overscroll-behavior:contain}
.wd .fdg.tetap>.fbt{flex:none;margin:0;padding:10px 18px;border-top:1px solid #ddd}
.wd .fhd{border-radius:8px 8px 0 0;display:flex;align-items:center;background:#eef2fa;padding:4px 6px 4px 18px}
.wd .fhd span{flex:1;font-size:15px}
.wd .fhd button{width:40px;height:36px;border:0;background:none;color:inherit;font-size:18px;cursor:pointer}
.wd .fbd{display:grid;grid-template-columns:1fr 1fr;gap:10px 14px;padding:14px 18px 16px}
.wd .fbd label{display:flex;flex-direction:column;gap:3px;min-width:0}
.wd .fbd .fw,.wd .fbd .fhelp,.wd .fbd .fbt{grid-column:1/-1}
.wd .fbd .fhelp{margin:0;color:#555;font-size:13px}
.wd .fbd input,.wd .fbd select{box-sizing:border-box;width:100%;height:30px;border:1px solid #bbb;border-radius:3px;background:#fff;color:inherit;padding:0 6px;font:inherit}
.wd .fbd .off{color:#999}.wd .fbd select:disabled{background:#ccc}
.wd .fcb{display:flex;position:relative}
.wd .fbd .fcb input{padding-right:34px}
.wd .fbd .fcb .nfb{position:absolute;right:1px;top:1px;width:30px;height:28px;border:1px solid transparent;border-radius:2px;background:none;padding:0;cursor:pointer}
.wd .fbd .fcb .nfb.on{background:#cce4f7;border-color:#0067c0}
.wd .fcb::after{content:"";position:absolute;right:13px;top:11px;width:5px;height:5px;border:solid #555;border-width:0 1.5px 1.5px 0;transform:rotate(45deg);pointer-events:none}
.wd .nfl{position:absolute;left:0;right:0;top:100%;z-index:2;max-height:104px;overflow-y:scroll;background:#fff;border:1px solid #777;box-shadow:0 3px 8px rgba(0,0,0,.2)}
.wd .nfl[hidden]{display:none}
.wd .nfl>span{display:block;height:17px;line-height:17px;padding:0 4px;white-space:nowrap;overflow:hidden;cursor:default}
.wd .nfl>span[aria-selected=true]{background:#0078d7;color:#fff}
.wd .nfl::-webkit-scrollbar{width:17px;background:#f1f1f1}
.wd .nfl::-webkit-scrollbar-thumb{background:#8a8a8a;border:5px solid #f1f1f1;border-left-width:5px;border-radius:9px}
.wd .nfl::-webkit-scrollbar-button:single-button{height:17px;background:#f1f1f1 center/9px no-repeat}
.wd .nfl::-webkit-scrollbar-button:single-button:vertical:decrement{background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'%3E%3Cpath d='M5 2l5 6H0z' fill='%23666'/%3E%3C/svg%3E")}
.wd .nfl::-webkit-scrollbar-button:single-button:vertical:increment{background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'%3E%3Cpath d='M0 2h10L5 8z' fill='%23666'/%3E%3C/svg%3E")}
.wd .fbt{display:flex;justify-content:flex-end;gap:14px;margin-top:8px}
.wd .fbt button{width:112px;height:32px;border:1px solid #bbb;border-radius:5px;background:#fff;color:inherit;font:inherit;cursor:pointer}
.wd .fbt button:disabled{background:#f3f3f3;color:#aaa;cursor:default}
@media (max-width:600px){.wd .fbd input,.wd .fbd select{font-size:16px;height:36px}.wd .fbd .fcb .nfb{height:34px}.wd .fcb::after{top:14px}.wd .nfl{max-height:180px}.wd .nfl>span{height:30px;line-height:30px;font-size:16px}.wd .fbt button{height:38px}}
.wd .sli{display:flex;justify-content:space-between;gap:8px;align-items:center;border-bottom:1px solid #eee;padding:3px 0}
.wd .sp{position:absolute;right:24px;top:150px;z-index:5;width:220px;background:#fff;border:1px solid #aaa;box-shadow:0 2px 8px rgba(0,0,0,.25);padding:8px}
.wd .spi{display:flex;justify-content:space-between;align-items:center;padding:3px 6px;cursor:pointer}
.wd .spi:hover{background:#e6f1fb}.wd .spi.on{background:#cde6f7}
.wd .spi button{background:none;border:0;cursor:pointer}
@media print{.wd .page .csel{box-shadow:none}.wd .tgl-layer{display:none}body *{visibility:hidden}.wd .paper,.wd .paper *{visibility:visible}.wd .cm{display:none}.wd .paper{position:absolute;left:0;top:0;border:0;zoom:1!important}}
/* ===== Label teks di ribbon, ikon SVG, popup tabel ===== */
.wd .b .lbl{display:block;font-size:11px;line-height:1.15;white-space:nowrap;text-align:center}
.wd .b .lbl .ar{margin-left:2px}
.wd .b.big{justify-content:flex-start;padding:3px 5px 0}
.wd .b.big em{display:grid;place-items:center;height:30px;font-size:inherit}
.wd .b.big .ic{width:28px;height:28px}
.wd .b.rw,.wd .b.sm{justify-content:flex-start;gap:5px;padding:0 6px;height:20px}
.wd .b.rw .ic,.wd .b.sm .ic{width:16px;height:16px}
.wd .b.rw em,.wd .b.sm em{display:grid;place-items:center}
.wd .rows>.ddw{display:flex}.wd .rows>.ddw>.b{flex:1}
.wd .clr .lbl2{font-size:11px;padding:0 3px;white-space:nowrap}
.wd .clr.big{flex-direction:column;justify-content:flex-start;height:62px;min-width:48px;gap:3px;padding:3px 5px 0}
.wd .clr.big>span:first-child{display:grid;place-items:center;padding:0 2px 1px}
.wd .clr.big .ic{width:26px;height:26px}
.wd .rows>.clr{justify-content:flex-start;height:20px;gap:4px;padding:0 6px}
.wd .rows>.clr .ic{width:16px;height:16px}
.wd .nlt{font-size:11px;color:#444;white-space:nowrap}
.wd .qat .ic{width:16px;height:16px;display:block;margin:auto}
.wd .hlp{margin-left:auto;margin-right:8px;align-self:center;flex:none;width:22px;height:22px;padding:0;border:1.5px solid var(--blue);border-radius:50%;background:none;color:var(--blue);font-weight:700;cursor:pointer}
.wd .qat button.hlp-hp{display:none;flex:none;width:22px;height:22px;margin:0 2px;font-size:13px;border:1.5px solid var(--blue);color:var(--blue)}
@media(max-width:700px){.wd .tabs .hlp{display:none}.wd .qat button.hlp-hp{display:block}}
.wd .qat button.opt{display:none;width:28px;color:var(--blue)}
@media(max-width:700px){.wd .tabs .opt{display:none}.wd .qat button.opt{display:grid}}
.wd .db .cari{flex:none;height:32px;padding:0 8px}.wd .pg-list{max-height:55vh;overflow:auto}
.wd .pg-row{display:flex;gap:10px;align-items:flex-start;padding:6px 0;border-bottom:1px solid #8883;font-size:13px}
.wd .pg-row i{flex:none;width:32px;display:flex;justify-content:center}.wd .pg-row svg{width:24px;height:24px}.wd .pg-row[hidden]{display:none}
.wd .menu button{display:flex;align-items:center;gap:12px}
.wd .menu .ic{width:20px;height:20px;flex:none}
.wd .status .ic{width:15px;height:15px;display:block;margin:auto}
.wd .tbg{padding:6px 8px 4px}
.wd .tbg .lb{margin:0 0 5px;text-align:center;color:#555;min-height:16px}
.wd .tbg .gr{display:grid;grid-template-columns:repeat(10,18px);gap:2px}
.wd .tbg .gr i{width:18px;height:18px;border:1px solid #aaa;background:#fff;display:block}
.wd .tbg .gr i.on{background:#cde6f7;border-color:#2b579a}
.wd .wpop hr{border:0;border-top:1px solid #ddd;margin:3px 0}
.wd .db label{display:flex;justify-content:space-between;align-items:center;gap:12px}
.wd .db label input[type=text]{width:72px}
.wd .db label.snl input[type=text]{flex:1;min-width:0;width:auto}
.wd .dg.mst{width:min(540px,96%);min-width:0}.wd .mst .db{max-height:66vh}.wd .mst [data-pg]{display:flex;flex-direction:column;gap:8px}.wd .mst [data-pg][hidden]{display:none}
.wd .mst .mtabs{display:flex;border-bottom:1px solid #bbb;flex:none;overflow-x:auto;scrollbar-width:none}.wd .dg.mst .db .mtabs button{flex:none;white-space:nowrap}.wd .db .mtabs button{border-color:transparent;background:none;padding:0 10px}.wd .db .mtabs button.on{border-color:#bbb #bbb #fff;background:#fff;font-weight:600}
.wd .mst .mr{display:flex;flex-wrap:wrap;gap:8px;align-items:flex-end;flex:none}.wd .mst .db label{flex-direction:column;align-items:stretch;gap:2px;flex:1;min-width:110px}.wd .mst .db label.ck{flex-direction:row;align-items:center;justify-content:flex-start;gap:6px;flex:none}.wd .mst .off{color:#999}
.wd .mst .db label input[type=number],.wd .mst .db label input[type=color],.wd .mst .db label select{width:100%;box-sizing:border-box}.wd .mst h4{margin:4px 0 0;font-size:12px;font-weight:600;border-bottom:1px solid #ddd}
.wd .mst .ml{flex:none;height:150px;overflow:auto;border:1px solid #888}.wd .mst .ml div{padding:1px 8px;cursor:pointer}.wd .mst .ml b{display:inline-block;width:28px;font-weight:400}.wd .mst .ml .dim{color:#888}.wd .mst .ml .on{background:#0078d4;color:#fff}
.wd .mst .pv{flex:1;border:1px solid #aaa;padding:4px 8px;font-size:16px;overflow:hidden}.wd .mst .ds{border:1px solid #aaa;padding:4px 8px;font-size:12px;min-height:32px}
.wd .mst.fx [data-pg]{min-height:290px}.wd .fx .fr{display:flex;flex-direction:column;gap:3px;flex:1}.wd .fx [data-pg="0"]>.fr{flex:none;flex-direction:row;gap:12px;align-items:center}
.wd .fx .vg{display:grid;grid-template-columns:1fr 1fr;gap:3px}.wd .db .vg button{height:56px}.wd .fx .tg{display:grid;grid-template-columns:repeat(4,1fr);gap:3px}.wd .db .tg button{height:56px}
.wd .fx .pg8{display:grid;grid-template-columns:repeat(8,1fr);gap:3px}.wd .db .pg8 button{height:30px;padding:0;image-rendering:pixelated}.wd .db :is(.vg,.tg,.pg8) button.on{outline:3px solid #0078d4}
.wd .fx .pic{height:200px;border:1px solid #888;background:center/contain no-repeat}.wd .fx .nm2{display:block;min-height:22px;border:1px solid #888;padding:2px 6px}.wd .fx .smpw{margin-left:auto}.wd .fx .smpf{width:90px;height:80px;border:1px solid #666}.wd .db button:disabled{opacity:.45}
.wd .paper.wmpic .wml i::after{content:"";opacity:1;width:70%;height:60%;place-self:center;transform:none;background:var(--wmi) center/var(--wmk,contain) no-repeat;filter:var(--wmfl,none)}.wd .paper.wmpic .wml i{place-content:stretch}
.wd .dg.mst.wmd{width:min(440px,96%)}.wd .wmd .wg{display:flex;flex-direction:column;gap:6px;padding-left:20px;flex:none}.wd .wmd .wr{display:flex;align-items:center;gap:8px}.wd .wmd .wr>span{width:76px;flex:none}.wd .wmd .wr>select,.wd .wmd .wr>input[type=text]{flex:1;min-width:0}.wd .wmd .wr>input[type=color]{width:120px}.wd .wmd .wr .ck{min-width:0}.wd .wmd .ap{align-self:flex-start;flex:none}
.wd .pbl{position:absolute;inset:0;overflow:hidden;pointer-events:none}.wd .pbl i{position:absolute;box-sizing:border-box}
.wd .dg.bsd .db label{flex:none}.wd .dg.bsd .sds{flex-wrap:wrap}.wd .dg.bsd .db .sds button{padding:0 6px}
.wd .dg.mst.bsd{width:min(620px,96%)}.wd .bsd .bsg{display:flex;flex-wrap:wrap;gap:12px}.wd .bsd .c{flex:1;min-width:150px;display:flex;flex-direction:column;gap:5px}.wd .bsd .c[hidden],.wd .bsd .sds[hidden],.wd .bsd label[hidden]{display:none}.wd .bsd .c.bd1:first-child{flex:0 0 130px;min-width:130px}.wd .dg.bsd .db button.set{display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:10px;height:auto;margin:0;padding:4px;flex:none}.wd .bsd button.set svg{flex:none}@media (max-width:600px){.wd .bsd .c.bd1:first-child{flex:0 0 116px;min-width:116px}.wd .bsd .c.bd1:first-child+.c{flex:1 1 150px;min-width:0}.wd .bsd .c:last-child{flex:0 0 100%}.wd .dg.bsd .db button.set{gap:6px;padding:3px;font-size:12px}.wd .bsd button.set svg{width:30px;height:30px}.wd .dg.bsd .bsl{height:104px}}
.wd .bsd .sh{gap:8px}.wd .bsd .sh .grp{border-bottom:1px solid #ddd;padding-bottom:2px}.wd .bsd .shr{display:flex;align-items:center;gap:8px;padding-left:12px}.wd .bsd .shr>span{width:46px;flex:none}
.wd .dg.bsd .db button.wdd{display:flex;align-items:center;justify-content:space-between;gap:6px;flex:1;min-width:0;max-width:170px;height:28px;margin:0;padding:0 0 0 8px;background:#fff;border:1px solid #adadad}.wd .bsd .wdd>span{flex:1;display:flex;align-items:center;justify-content:center;gap:8px;white-space:nowrap;overflow:hidden}.wd .bsd .wdd em{font-style:normal;border-left:1px solid #ddd;padding:0 6px;line-height:26px}
.wd .bsd .shsw{display:inline-block;width:18px;height:18px;flex:none;border:1px solid #555}.wd .bsd .fl .shsw{width:60px}
.wd .shpop{box-sizing:border-box;position:absolute;z-index:5;background:#fff;border:1px solid #bbb;box-shadow:0 3px 10px #0004;overflow:auto;width:208px;padding:4px 0;font-size:12px}.wd .shpop .shsw{display:inline-block;width:18px;height:18px;flex:none;border:1px solid #555}.wd .shpop .it{box-sizing:border-box;display:flex;align-items:center;gap:8px;width:100%;min-height:30px;padding:3px 10px;border:0;background:none;text-align:left}.wd .shpop .it.on{background:#cde6f7}.wd .shpop small{display:block;padding:4px 10px;background:#f1f1f1}.wd .shpop .pr{display:flex;gap:2px;justify-content:center;margin:2px 0}.wd .shpop .pr button{width:17px;height:17px;padding:0;border:1px solid #bbb}.wd .shpop .tn{margin:5px 0}.wd .shpop .tn .pr{margin:0}.wd .shpop .more .ic{width:18px;height:18px;flex:none}.wd .shpop .more{position:relative;border-top:1px solid #ddd;border-radius:0}
.shpop .nc{border-top:1px solid #ddd;margin-top:3px}.shpop .nc .shsw{background:#fff;border-color:#9dc3f0}.shpop .nc.on .shsw{border-color:#5b9bd5;box-shadow:inset 0 0 0 2px #dce9f9}.wd .shpop small{font-weight:600}.wd .shpop .pr button.on{outline:2px solid #e8a33d}
.wd .bsd .apl{display:flex;align-items:center;gap:8px}.wd .dg.bsd .db .apl label{display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:8px;flex:1;min-width:0;margin:0;white-space:nowrap}.wd .dg.bsd .db .apl select{flex:1;width:0;min-width:0;height:28px;margin:0}.wd .dg.bsd .db .apl button{flex:none;width:auto;height:28px;margin:0;padding:0 12px}
.wd .dg.bsd .db .fw{display:flex;flex-direction:column;align-items:stretch;gap:3px}.wd .dg.bsd .db .fw :is(select,.wdd){box-sizing:border-box;flex:none;width:100%;max-width:none;height:30px;margin:0}
.wd .bsd .bsl{height:150px;overflow:auto;border:1px solid #888}.wd .db .bsl button{display:block;width:100%;height:28px;background:#fff;border:1px solid transparent;padding:0 8px}.wd .bsl i{display:block;height:0}.wd .db .bsd button.on,.wd .bsd .db button.on{border-color:#0078d4;background:#cde6f7}.wd .db .mtabs button.on{background:#fff}
.wd .art{white-space:nowrap;overflow:hidden;letter-spacing:2px}.wd .dg.bsd .db .fw[hidden]{display:none}.wd .dg.bsd .db .apl button[hidden]{display:none}
.wd .bsd .pv{display:grid;grid-template-columns:auto minmax(0,1fr);gap:6px;align-items:stretch;flex:none;align-self:stretch;width:auto;height:auto}.wd .bsd .sdv{grid-area:1/1;display:flex;flex-direction:column;justify-content:space-between;padding:8px 0}.wd .bsd .sdv[hidden],.wd .bsd .sdh[hidden]{display:none}
.wd .bsd .bsp{grid-area:1/2;justify-self:center;position:relative;box-sizing:border-box;width:100%;background:#fff;border:1px solid #ddd;padding:14px 18px}.wd .bsd .sdh{grid-area:2/2;display:flex;justify-content:center;gap:48px}
.wd .dg.bsd .db .pv button{width:28px;height:28px;padding:0;margin:0;display:grid;place-items:center;background:#fff;border:1px solid #ccc;border-radius:3px}.wd .dg.bsd .db .pv button.on{border-color:#0078d4;background:#cde6f7}
.wd .bsd .bx{box-sizing:border-box;display:flex;flex-direction:column;gap:3px;padding:3px}.wd .bsd .bx i{display:block;height:3px;background:#aaa}.wd .bsd .bx i:first-child{margin-left:33%}.wd .bsd .bx i:last-child{width:66%}
.wd .bsd .bsp s{position:absolute;width:8px;height:8px;border:0 dotted #222}.wd .bsd .bsp s:nth-of-type(1){top:5px;left:9px;border-width:0 1px 1px 0}.wd .bsd .bsp s:nth-of-type(2){top:5px;right:9px;border-width:0 0 1px 1px}.wd .bsd .bsp s:nth-of-type(3){bottom:5px;left:9px;border-width:1px 1px 0 0}.wd .bsd .bsp s:nth-of-type(4){bottom:5px;right:9px;border-width:1px 0 0 1px}
.wd .bsd .bsp.pg{padding:4px}.wd .bsd .bsp.pg .bx{padding:10px 14px}.wd .bsd .bsp.pg s{display:none}
.wd .wn{width:44px;flex:none;text-align:right;white-space:nowrap}.wd .wln{display:block;flex:1;min-width:0;height:0}.wd .dg.bsd .db .wdd>.wn{flex:none;justify-content:flex-end}.wd .bsd .wdd .wln{margin-right:6px}
.wd .ssc .sst{--hc:inherit;font-family:var(--hf);filter:var(--efx,none)}.wd .ssc .ssh{--hc:inherit;font-family:var(--hf);color:var(--hc,#2f5496);filter:var(--efx,none)}
.wd .ssc .ssp{flex:1;min-height:0;overflow:hidden;white-space:normal;font:6px/var(--lh,1.08) var(--bf);color:#000;margin-top:calc(var(--ps,8pt) / 4)}
.wd .stym{position:fixed;z-index:10000;background:#fff;border:1px solid #aaa;box-shadow:0 4px 12px #0003;display:flex;flex-direction:column;min-width:230px}.wd .stym button{border:0;background:none;text-align:left;padding:8px 14px}.wd .stym button:hover{background:#cde6f7}.wd .styg{color:#444;padding:2px 0;max-width:calc(100vw - 8px)}.wd .styg button{display:flex;align-items:center;gap:10px;padding:7px 14px 7px 8px;font-size:13px;color:inherit}.wd .styg em{width:20px;flex:none;display:grid;place-items:center}.wd .styg hr{margin:2px 0 2px 38px;border:0;border-top:1px solid #ddd}
.wd .dg.mst.pdg{width:min(470px,96%)}.wd .dg.pdg .db{gap:4px}.wd .pdg [data-pane]{display:flex;flex:none;flex-direction:column;gap:4px}.wd .pdg [data-pane][hidden]{display:none}.wd .pdg .db>b,.wd .pdg .mtabs{flex:none}.wd .pdg .mtabs button{font-size:12px;padding:4px 7px}
.wd .dg.pdg .db>b,.wd .pdg [data-pane]>b{border-bottom:1px solid #ddd;margin-top:2px}.wd .pdg .pgl{display:flex;flex-direction:column;gap:4px}.wd .pdg .pg3{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.35fr) minmax(0,.9fr);gap:4px 8px;align-items:end}
.wd .pdg .pg3>label:nth-child(4){grid-column:1}.wd .pdg .pg3>label:nth-child(3){grid-column:3}
.wd .dg.pdg .db .pg3 label{display:flex;flex-direction:column;align-items:stretch;gap:1px;min-width:0;flex:none;font-size:12px}
.wd .dg.pdg .db .pgl label{display:grid;grid-template-columns:118px minmax(0,1fr);align-items:center;gap:6px;min-width:0;flex:none}
.wd .dg.pdg .db label :is(select,input[type=number]){box-sizing:border-box;width:100%;min-width:0;height:28px;margin:0}.wd .pdg .fsp{height:28px}
.wd .dg.pdg .db label.ck{display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:6px;flex:none;text-align:left}.wd .dg.pdg .db input[type=checkbox]{margin:2px 0;width:16px;height:16px;flex:none}.wd .dg.pdg .db label.ck:has(:disabled){color:#999}
.wd .dg.pdg .db .popt{align-self:flex-start;flex:none;margin:2px 0}.wd .pdg .ppv{flex:none;height:74px;overflow:hidden;border:1px solid #888;padding:4px 8px}.wd .pdg .ppv>div{font:5.5pt/1.3 Calibri,Carlito,sans-serif}.wd .pdg .ppv p{margin:0;color:#aaa}.wd .dg.pdg .dbt{flex-wrap:wrap}.wd .dg.pdg .dbt .ptab{margin-right:auto}
.wd .dg.mst.frd{width:min(400px,96%)}.wd .frd .db{display:flex;flex-direction:column;gap:6px}.wd .frd .db>*{flex:none}.wd .frd .db>b{border-bottom:1px solid #ddd}
.wd .frd .frw{display:flex;justify-content:space-around}.wd .dg.frd .db .frw button{height:auto;display:flex;flex-direction:column;align-items:center;gap:3px;padding:4px;background:none;border:1px solid transparent}.wd .frd .frw svg{background:#fff;border:1px solid #999;padding:1px}.wd .dg.frd .db .frw button.on svg{border:2px solid #0078d4;padding:0}
.wd .frd .fr2{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:4px 10px;align-items:end}.wd .dg.frd .db .fr2 label{display:flex;flex-direction:column;align-items:stretch;gap:1px;min-width:0;flex:none;font-size:12px}
.wd .dg.frd .db .fr2 :is(select,input){box-sizing:border-box;width:100%;min-width:0;height:28px;margin:0}.wd .frd .fsp{height:28px}.wd .frd .cbx{display:flex;position:relative}.wd .dg.frd .db .cbx>button{flex:none;width:26px;height:28px;padding:0;margin:0}
.wd .frd .cbm{position:absolute;left:0;right:0;top:28px;z-index:6;background:#fff;border:1px solid #888;box-shadow:0 3px 8px #0004;display:flex;flex-direction:column}.wd .dg.frd .db .cbm button{border:0;background:#fff;text-align:left;height:30px;flex:none;margin:0}.wd .dg.frd .db .cbm button.on{background:#0078d4;color:#fff}
.wd .dg.frd .db label.ck{display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:6px;flex:none}.wd .dg.frd .db label.ck input{width:16px;height:16px;margin:0;flex:none}.wd .dg.frd .dbt .frm{margin-right:auto}
.wd .dg.mst.bso{width:min(330px,96%)}.wd .bso .db{display:flex;flex-direction:column;gap:8px}.wd .bso .db>*{flex:none}.wd .bso .db>b{border-bottom:1px solid #ddd}.wd .bso .bsog{display:grid;grid-template-columns:1fr 1fr;gap:6px 12px}
.wd .dg.bso .db label{display:grid;grid-template-columns:52px minmax(0,1fr);align-items:center;gap:4px;min-width:0;flex:none}.wd .dg.bso .db label input{box-sizing:border-box;height:28px;margin:0;width:100%}.wd .bso .fsp{height:28px}.wd .bso .bsopv{display:flex;justify-content:center;padding:6px 0}.wd .bso .bsopv svg{flex:none}
.wd .dg.mst.tabd{width:min(380px,96%)}.wd .tabd .db{display:flex;flex-direction:column;gap:6px}.wd .tabd .db>*{flex:none}.wd .tabd .db>b{border-bottom:1px solid #ddd}.wd .tabd .tbt{display:flex;gap:10px}.wd .tabd .tbt>div{flex:1;min-width:0}.wd .dg.tabd .db label.tbp{display:flex;flex-direction:column;align-items:stretch;gap:2px}.wd .dg.tabd .db label.tbp input{box-sizing:border-box;width:100%;height:28px}
.wd .tabd .tbl{height:92px;overflow:auto;border:1px solid #888;margin-top:3px}.wd .tabd .tbl div{padding:3px 8px;cursor:pointer}.wd .tabd .tbl .on{background:#0078d4;color:#fff}.wd .tabd .tbg{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:4px}
.wd .dg.tabd .db .tbg label{display:flex;flex-direction:row;align-items:center;justify-content:flex-start;gap:5px;min-width:0;flex:none}.wd .tabd .tbg input{width:16px;height:16px;margin:0;flex:none}.wd .tabd .tbb{display:flex;gap:6px;margin-top:4px}.wd .dg.tabd .db .tbb button{flex:1;height:30px;padding:0}.wd .tabd button:disabled{opacity:.45}
.wd .wopt .yr{display:flex;flex-direction:column;gap:4px;padding-left:4px}.wd .wopt .yc{display:flex;flex-direction:column;gap:4px;padding-left:24px}.wd .wopt .db .yc label{display:flex;flex-direction:column;align-items:stretch;gap:2px}.wd.wd .wopt .db .yc input{box-sizing:border-box;width:100%;min-width:0;height:28px}
.wd .dg.mst.pdg .db .mtabs button{font-size:12px;padding:0 6px}
.wd .nmd .lsg{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;align-content:start;border:1px solid #888;padding:6px;min-height:200px}.wd .nmd .lsg.b{grid-template-columns:repeat(5,1fr)}.wd .dg.nmd .db .lsg button{height:76px;margin:0;padding:4px 6px;background:#fff;border:1px solid #bbb;display:flex;flex-direction:column;justify-content:space-evenly;align-items:stretch;text-align:center}.wd .dg.nmd .db .lsg.b button{height:48px;justify-content:center}.wd .dg.nmd .db .lsg button.on{border:2px solid #2b579a;background:#cde6f7}.wd .nmd big{font-size:20px}
.wd .nmd .lsg span,.wd .nmd .lpv span{display:flex;align-items:center;gap:4px}.wd .nmd em{font-style:normal;min-width:20px;text-align:left}.wd .nmd .lsg i{flex:1;border-top:2px solid #aaa}.wd .nmd .lpv{display:flex;flex-direction:column;gap:12px;border:1px solid #888;padding:14px 16px 14px 32px}.wd .nmd .lpv i{flex:1;border-top:4px solid #000}
.wd .nmd .pr2{display:flex;gap:8px}.wd .nmd .pr2 button{flex:1}.wd .nmd .gnf{display:flex;gap:8px;align-items:flex-end;flex:none}.wd .dg.nmd .db .gnf label{flex:1;min-width:0;margin:0}.wd .nmd .gnf select{width:100%;height:30px;margin:0;box-sizing:border-box}.wd .dg.nmd .db .gnf .mkf{height:30px;margin:0;flex:none;min-width:96px}.wd .dg.nmd .db .gnf .mkf{width:96px;padding:0}.wd .dg.nmd .db .gnf label:last-child:not(:first-child){flex:0 0 96px}.wd .dg.nmd .db .gnf input{width:100%;height:30px;margin:0;box-sizing:border-box}.wd .syd .syl,.wd .syd .syr{display:grid;grid-template-columns:repeat(auto-fill,minmax(34px,1fr));grid-auto-rows:34px;border-top:1px solid #999;border-left:1px solid #999;overflow-y:auto;flex:none}.wd .syd .syl{height:171px}.wd .syd .syr{max-height:69px}.wd .dg.syd .db .syl button,.wd .dg.syd .db .syr button{height:34px;min-width:0;padding:0;margin:0;border:0;border-right:1px solid #999;border-bottom:1px solid #999;background:#fff;color:#000;font-size:19px;font-family:inherit}.wd .dg.syd .db .syl button.on{background:#0f6cbd;color:#fff}.wd .syd .syn{font-weight:400;min-height:1.3em}.wd .syd .pr2 label{flex:1;min-width:0}.wd .syd .pr2 input,.wd .syd .pr2 select{width:100%;min-width:0;box-sizing:border-box}
.wd .dg.kdg .db{gap:5px}.wd .kdg .db>*{flex:none}.wd .kdg .db>b{border-bottom:1px solid #ddd}.wd .kdg .pr2{display:flex;gap:8px;align-items:flex-start}.wd .dg.kdg .db label{display:flex;flex-direction:column;align-items:stretch;gap:2px;flex:1;min-width:0}.wd .kdg :is(select,input){box-sizing:border-box;width:100%;min-width:0}.wd .kdg input,.wd .kdg .sv{height:28px}.wd .kdg p{margin:0;font-size:12px;max-height:54px;overflow:auto}.wd .kdg .kb{display:flex;gap:6px}.wd .dg.kdg .db .kb button{flex:1;height:30px;padding:0;margin:0}
.wd .page .wtab{display:inline-block;width:2em;white-space:nowrap;overflow:clip;text-indent:0;user-select:text}.wd .page .wtab::before{content:''}
.wd .page .wtab[data-l="1"]::before{content:'............................................................................................................................................................................................................................................................................................................'}.wd .page .wtab[data-l="2"]::before{content:'------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------'}.wd .page .wtab[data-l="3"]::before{content:'________________________________________________________________________________________________________________________________________________________________________________________________________'}.wd .page .wtab[data-l="4"]::before{content:'\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7\\b7'}
.wd.wd .paper .page [data-ctx]+[data-ctx]{margin-top:0!important}.wd.wd .paper .page [data-ctx]:has(+[data-ctx]){margin-bottom:0!important}.wd .page.ln [data-noln]{counter-increment:none}.wd .page.ln [data-noln]::before{display:none}.wd .page.ln [data-lnr]{counter-set:ln calc(var(--lns,0) + 1)}
.wd .dg.mst.sm{width:min(440px,96%)}.wd .sm .db label{flex:none}.wd .sm .mr label{flex:1}
.wd .dg.mst.sm .db label input[data-k=name]{width:100%;box-sizing:border-box}
.wd .dg.mst.sm .db .pv{flex:none;align-self:stretch;width:auto;max-width:none;height:90px;box-sizing:border-box;overflow:hidden}
.wd .gal .sty.on{border:1px solid #2b579a;box-shadow:inset 0 0 0 2px #a9c6ea}
.wd.nothm :is([data-a="dm:thm"],[data-a="dm:col"],[data-a="dm:font"]),.wd.noss [data-pane=design] :is(.ssgal,.galnav){pointer-events:none;opacity:.4}
.wd .page.efx :is(h1,h2,.s-title){filter:var(--efx)}
.wd .db label input.nm{flex:1;min-width:0;width:auto}
@media (pointer:coarse){
 .wd .b.big .ic,.wd .clr.big .ic{width:30px;height:30px}
 .wd .b.big em{height:32px}
 .wd .b.rw,.wd .b.sm,.wd .rows>.clr{height:24px}
 .wd .clr.big{height:78px}
 .wd .qat .ic{width:18px;height:18px}
 .wd .tbg .gr{grid-template-columns:repeat(10,26px)}.wd .tbg .gr i{width:26px;height:26px}
}
.wd .vrow{flex:1;display:flex;min-height:0}.wd .vcol{flex:1;display:flex;flex-direction:column;min-width:0;min-height:0}
.wd .vnav{width:min(220px,42vw);flex:none;overflow:auto;border-right:1px solid #ccc;background:#f8f8f8;color:#222;padding:8px 4px;font-size:13px}
.wd .vnav b{display:block;padding:0 8px 8px;color:#2b579a;font-size:15px}.wd .vnav p{padding:0 8px;color:#666}
.wd .vnav button{display:block;width:100%;border:0;background:none;color:inherit;font:inherit;text-align:left;padding:7px 8px;cursor:pointer}.wd .vnav button:hover{background:#cde6f7}
.wd .vsplit{flex:1;min-height:0;overflow:auto;border-top:4px solid #2b579a;padding:12px 0;background:#ececec}
.wd .ribbon .b.voff{opacity:.38;filter:grayscale(1);cursor:default;pointer-events:none}
.wd .b.vck.on{background:none;border-color:transparent}.wd .b.vck .vbox{width:13px;height:13px;border:1px solid #777;background:#fff;color:#222;font:700 12px/13px Arial,sans-serif;font-style:normal;text-align:center}
.wd .b.vck.on .vbox::after{content:"✓"}
.wd.vgrid .page{background-image:linear-gradient(to bottom,transparent 17px,#c8c8c8 17px);background-size:100% 18px;background-origin:content-box;background-clip:content-box}
.wd.vw-web .wsheet,.wd.vw-outline .wsheet{width:100%}
.wd.vw-web .paper,.wd.vw-outline .paper{width:100%;border:0;outline:0}
.wd.vw-web .page,.wd.vw-outline .page{width:auto!important;min-height:100%!important;padding:16px!important;column-count:auto!important}
.wd.vw-web .desk,.wd.vw-outline .desk{padding:0;background:#fff}
.wd.vw-draft .page{padding-top:12px!important;padding-bottom:12px!important;column-count:auto!important}
.wd.vw-web .hfl,.wd.vw-outline .hfl,.wd.vw-draft .hfl,.wd.vw-web .rbar,.wd.vw-outline .rbar{display:none!important}
.wd.vw-outline .page :is(h1,h2,h3,h4,h5,h6,p){position:relative;margin-left:0!important;margin-right:0!important;text-indent:0!important;text-align:left!important}
.wd.vw-outline .page > :is(h1,h2,h3,h4,h5,h6)::before{content:"+";position:absolute;left:var(--ox,2px);top:calc(.6em - 6px);width:12px;height:12px;border:1px solid #777;border-radius:50%;color:#555;font:700 11px/11px Arial,sans-serif;text-align:center}
.wd.vw-outline .page > p::before{content:"";position:absolute;left:var(--ox,90px);top:calc(.6em - 2px);width:4px;height:4px;border:1px solid #888;border-radius:50%}
.wd.vw-outline .page > h2{--ox:24px}.wd.vw-outline .page > h3{--ox:46px}.wd.vw-outline .page > :is(h4,h5,h6){--ox:68px}
.wd.vw-outline .page > p[data-olvl="7"]{--ox:112px}.wd.vw-outline .page > p[data-olvl="8"]{--ox:134px}.wd.vw-outline .page > p[data-olvl="9"]{--ox:156px}
.wd.vw-outline .page > h1{padding-left:22px!important}.wd.vw-outline .page > h2{padding-left:44px!important}.wd.vw-outline .page > h3{padding-left:66px!important}.wd.vw-outline .page > :is(h4,h5,h6){padding-left:88px!important}
.wd.vw-outline .page > p{padding-left:110px!important}
.wd .rows.otl{justify-content:center;border-right:1px solid #ddd;padding-right:6px}.wd .rows.otl .b .ic,.wd .rows.osh .vck .vbox{flex:none}
.wd .rows.otl .b .ic{width:18px;height:18px}
.wd .rows.osh{gap:1px;font-size:12px}.wd .rows.osh .row{height:22px;gap:4px}.wd .rows.osh .dd{height:21px}
.wd.vw-outline.onofmt .page *{font:11pt/1.3 Calibri,Carlito,sans-serif!important;color:#000!important;background:none!important}
.wd.vw-outline.ofirst .page>p{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.wd.vw-outline .page>p[data-olvl="7"]{padding-left:132px!important}.wd.vw-outline .page>p[data-olvl="8"]{padding-left:154px!important}.wd.vw-outline .page>p[data-olvl="9"]{padding-left:176px!important}
@media print{.wd .vnav,.wd .vsplit{display:none!important}.wd.vgrid .page{background-image:none}}
`;

const FONTS=['Arial','Arial Black','Calibri','Calibri Light','Cambria','Candara','Century Gothic','Consolas','Constantia','Corbel','Courier New','Franklin Gothic Book','Franklin Gothic Medium','Garamond','Georgia','Gill Sans MT','Palatino Linotype','Rockwell','Segoe UI','Tahoma','Times New Roman','Trebuchet MS','Tw Cen MT','Verdana'];
const SIZES=[8,9,10,11,12,14,16,18,20,24,28,36,48,72];
/* ukuran kertas: [nama, lebar cm, tinggi cm], urutan sama dengan menu Size di Word */
const PSIZE={letter:['Letter',21.59,27.94],tabloid:['Tabloid',27.94,43.18],ledger:['Ledger',43.18,27.94],legal:['Legal',21.59,35.56],statement:['Statement',13.97,21.59],executive:['Executive',18.41,26.67],a3:['A3',29.7,42],a4:['A4',21,29.7],a5:['A5',14.8,21],note:['Note',21.59,27.94],envc5:['Envelope C5',16.2,22.9],envc3:['Envelope C3',32.4,45.8],envc4:['Envelope C4',22.9,32.4],envc6:['Envelope C6',11.4,16.2],a6:['A6',10.5,14.8],lettersmall:['LetterSmall',21.59,27.94],screen:['Screen',16.51,13.15],a4small:['A4Small',20.99,29.7],a7:['A7',7.4,10.47],a8:['A8',5.22,7.4],a9:['A9',3.7,5.22],a10:['A10',2.57,3.7],isob3:['ISO B3',35.31,49.98],isob4:['ISO B4',25.01,35.31],isob5:['ISO B5',17.6,25.01],isob6:['ISO B6',12.48,17.6],jisb3:['JIS B3',36.4,51.5],b4:['JIS B4',25.71,36.4],b5:['JIS B5',18.2,25.71],jisb6:['JIS B6',12.8,18.2],archb:['ARCHB',30.48,45.72],archa:['ARCHA',22.86,30.48],flsa:['FLSA',21.59,33.02],flse:['FLSE',21.59,33.02],pa4:['PA4',20.99,27.94],pscustom:['PostScript Custom Page Size',21.59,27.94]};
const SZ=Object.fromEntries(Object.entries(PSIZE).map(([k,[,w,h]])=>[k,[Math.round(w*96/2.54),Math.round(h*96/2.54)]]));
const PGN=Object.fromEntries(Object.entries(PSIZE).map(([k,[n]])=>[k,n]));
const MG={normal:[96,96,96,96],narrow:[48,48,48,48],moderate:[96,72,96,72],wide:[96,192,96,192],mirror:[96,96,96,120],office:[96,120,96,120]};
const MGN={last:'Pengaturan Kustom Terakhir',normal:'Normal',narrow:'Sempit',moderate:'Sedang',wide:'Lebar',mirror:'Cermin',office:'Default Office 2003'};
const STATE=['bold','italic','underline','strikeThrough','subscript','superscript','insertUnorderedList','insertOrderedList','justifyLeft','justifyCenter','justifyRight','justifyFull'];
const CMDS=new Set([...STATE,'outdent','indent','undo','redo','removeFormat','insertHorizontalRule','selectAll']);
const STY=[['Normal','p',''],['Tanpa Spasi','p','s-nosp'],['Judul 1','h1',''],['Judul 2','h2',''],['Judul','p','s-title'],['Subjudul','p','s-sub'],
  ['Penekanan Halus','i','s-em1'],['Penekanan','i','s-em2'],['Penekanan Kuat','i','s-em3'],['Tebal','i','s-strong'],
  ['Kutipan','p','s-quote'],['Kutipan Intens','p','s-iq'],['Referensi Halus','i','s-ref1'],['Referensi Intens','i','s-ref2'],['Judul Buku','i','s-book'],['Daftar Paragraf','p','s-list'],
  /* gaya khusus entri Tabel Gambar: tidak tampil di galeri (kolom ke-4) */
  ['Daftar Gambar','p','s-tof',1],
  /* gaya entri indeks Index 1-9 (popup Indeks > Ubah), tidak tampil di galeri */
  ...[1,2,3,4,5,6,7,8,9].map(i=>['Index '+i,'p','s-idx'+i,1]),
  /* gaya Daftar Kutipan (popup Daftar Kutipan > Ubah) */
  ['Table of Authorities','p','s-toa',1],['TOA Heading','p','s-toah',1]];
const styBtn=(s,a)=>`<button class="sty" ${a}><span class="${s[2]||(s[1]==='h1'?'g1':s[1]==='h2'?'g2':'')}">AaBbCcDd</span><small>${s[0]}</small></button>`;
const TABS=[['home','BERANDA'],['insert','SISIPKAN'],['design','DESAIN'],['layout','TATA LETAK'],['ref','REFERENSI'],['review','TINJAU'],['view','TAMPILAN']];

const esc=t=>t.replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
const ICS=b=>`<svg class="ic" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round">${b}</svg>`;
const ICT=(t,fs)=>`<text x="12" y="16.5" font-size="${fs||13}" font-weight="700" text-anchor="middle" fill="currentColor" stroke="none" font-family="Arial,sans-serif">${t}</text>`;
const ICPG='<rect x="4.5" y="3" width="15" height="18" rx="1.5"/>';
/* ikon tab Referensi ala Word 2016 */
const RI=(()=>{const V=(n,b)=>`<svg class="ic" width="${n}" height="${n}" viewBox="0 0 ${n} ${n}" fill="none" stroke="none">${b}</svg>`,
  G='#737373',BL='#4479b4',RD='#d65532',GR='#6fa58f',GO='#efc776',
  p=(d,c=G,w=1,f='none')=>`<path d="${d}" fill="${f}" stroke="${c}" stroke-width="${w}"/>`,
  r=(x,y,w,h,f)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}"/>`,
  T=(t,x,y,fs,c)=>`<text x="${x}" y="${y}" font-size="${fs}" fill="${c}" stroke="none" font-family="Carlito,Calibri,Arial">${t}</text>`,
  doc=(x,y,w,h,k,f='#fff')=>p(`M${x} ${y}h${w-k}l${k} ${k}v${h-k}h-${w}z`,G,1,f)+p(`M${x+w-k} ${y}v${k}h${k}`),
  plus=(x,y,a,w)=>p(`M${x} ${y+a/2}h${a}M${x+a/2} ${y}v${a}`,GR,w),
  bang=r(12.2,1,2.3,9.5,RD)+r(12.2,12.3,2.3,2.4,RD),
  upd=V(16,doc(1.5,1.5,9,13,3)+bang),
  lst=V(16,doc(2.5,1.5,11,13,3)+p('M4.5 5h4M4.5 7.5h5M4.5 10h5M4.5 12.5h5M10.5 7.5h1M10.5 10h1M10.5 12.5h1'));
  return{
    toc:V(32,doc(6.5,2.5,19,27,6)+r(9,6,9,2.4,BL)+p('M9 12h9M9 16h10M9 20h9M9 24h10M9 27h5M21 12h2M21 16h2M21 20h2M21 24h2M21 27h2',BL,1.3)),
    addtxt:V(16,doc(3.5,2.5,11,13,3)+p('M6 8h1M8 8h4M6 13h1M8 13h4',G)+p('M6 10.5h1M8 10.5h4',BL)+r(0,0,7,6,'#fff')+plus(.5,0,5.5,1.5)),
    upd,
    fn:V(32,T('AB',2,23,19,G)+T('1',24,13,14,RD)),
    en:V(16,p('M1 11V1h10M3 13V3h10v2')+p('M5 5h9.5v1M5 5v9.5h1')+r(6,7,10,9,'#fff')+p('M8 8H6.5v7H8M13 8h1.5v7H13',BL)+r(10,9,1.4,1.4,BL)+r(10,11.3,1.4,3,BL)),
    nextfn:V(16,T('AB',0,9.5,9,'#555')+T('1',11.5,6,7,RD)+p('M7 12.5h7M11.5 9.5l3 3-3 3',BL,1.8)),
    notes:V(16,p('M2.5 1.5h11v13h-11zM2.5 8h11')+p('M4.5 10.5h1M6.5 10.5h5M4.5 12.5h1M6.5 12.5h5')),
    cite:V(32,doc(4.5,2.5,19,26,7)+T('(–)',7,18,11,RD)+p('M17 20l5 5 8-11',BL,3.4)),
    src:V(16,p('M3.5 5V1.5h6l2 2V5M2 8V4.5h7.5l1.5 1.5v2')+p('M1 9.5h10v5H1zM3 12h4',G,1,'#fff')+p('M12.5 9l2.5-2.5v5L12.5 14z',G,1,G)),
    style:V(16,p('M1.5 2.5Q4.5 1 7.5 3q3-2 6-.5V12Q10.500 11 7.500 12.500q-3-1.500-6-.500z',BL,1,'#fff')+p('M7.5 3v9M3 5h3M3 7h3M3 9h3M9 5h3')+doc(8.5,7.500,7,8,2)+p('M10 11h4M10 13h4',BL)),
    bib:V(16,r(1,2,3,11,G)+r(5,1,3,12,GO)+r(9,3,2.500,6,GO)+p('M1 5h3M1 10h3M5 4h3M5 9h3','#fff')+doc(8.500,7.500,7,8,2.500)),
    cap:V(32,doc(6.5,2.5,19,27,7)+p('M10 11.5h12v11H10z',G,1,'#fff')+`<circle cx="19" cy="14.5" r="1.800" fill="#e8a33d"/>`+p('M11 21l4-6 3 4 1.500-1.500L21 21z',BL,.5,BL)+p('M10 26h3M15 26h7',RD,1.6)),
    tof:lst,idx:lst,
    xref:V(16,p('M1.500 1.500h9v9h-9z')+r(3,5,5,1.800,RD)+p('M7.500 4.500h8v11h-8z',G,1,'#fff')+p('M11.500 6.500v5M9.500 9.500l2 2 2-2',G,1.2)+r(9.500,13,4,1.500,RD)),
    mark:V(32,doc(8.5,6.5,19,24,7)+r(12,21,13,2.800,RD)+r(3,1,12,12,'#fff')+plus(3,1,11,3.4)),
    markta:V(32,p('M10 7h18v21q0 2.500-3 2.500H8q-3 0-3-3V26h5z',G,1.2,'#fff')+p('M27 7h4v4h-3',G,1,G)+p('M5 26h15q0 4.500 3 4.500H8q-3 0-3-4.500z',G,1,G)+r(13,17,12,3,RD)+r(3,1,12,12,'#fff')+plus(3,1,11,3.4)),
    toa:V(16,p('M1.500 1.500h10v11h-10z')+p('M3.500 4h6M3.500 6.500h5M3.500 9h3')+r(7,7,9,9,'#fff')+p('M8.500 8.500h6v6q0 1-1 1H7.500v-2h1z',G,1,'#fff')+p('M7.500 13.500h4v2h-4z',G,1,G)+r(10,10.500,3,1.500,RD))
  };})();
const DDI={
 case:ICS(ICT('Aa')),
 lh:ICS('<path d="M7 5v14M4 8l3-3 3 3M4 16l3 3 3-3M14 7h7M14 12h7M14 17h7"/>'),
 sym:ICS(ICT('Ω',15)),
 eqg:ICS(ICT('Σ',15)),
 hdrs:ICS(ICPG+'<path d="M4.5 8h15M8 5.6h8"/>'),
 ftrs:ICS(ICPG+'<path d="M4.5 16h15M8 18.4h8"/>'),
 pnum:ICS(ICPG+'<path d="M8.5 8h7M8.5 11h5"/><text x="12" y="19" font-size="5.5" font-weight="700" text-anchor="middle" fill="currentColor" stroke="none" font-family="Arial,sans-serif">#</text>'),
 thm:ICS('<path d="M12 3a9 9 0 1 0 0 18c1.6 0 2.1-1.1 1.5-2.1-.6-1 0-2 1.4-2H17a4 4 0 0 0 4-4c0-5-4-9.9-9-9.9z"/><circle cx="7.6" cy="11.2" r="1" fill="currentColor"/><circle cx="10.5" cy="7.2" r="1" fill="currentColor"/><circle cx="15" cy="7.6" r="1" fill="currentColor"/>'),
 hcol:ICS('<rect x="3" y="3" width="8" height="8" rx="1.5" fill="#4472c4" stroke="none"/><rect x="13" y="3" width="8" height="8" rx="1.5" fill="#ed7d31" stroke="none"/><rect x="3" y="13" width="8" height="8" rx="1.5" fill="#70ad47" stroke="none"/><rect x="13" y="13" width="8" height="8" rx="1.5" fill="#ffc000" stroke="none"/>'),
 fpair:ICS('<text x="2" y="18" font-size="16" font-weight="700" fill="currentColor" stroke="none" font-family="Georgia,serif">A</text><text x="13" y="18" font-size="12" fill="currentColor" stroke="none" font-family="Arial,sans-serif">a</text>'),
 pspace:ICS('<path d="M5 4h14M5 20h14M12 7v10M9 10l3-3 3 3M9 14l3 3 3-3"/>'),
 fx:ICS('<path d="M10 3l1.8 5.2L17 10l-5.2 1.8L10 17l-1.8-5.2L3 10l5.2-1.8zM18 15l.8 2.2L21 18l-2.2.8L18 21l-.8-2.2L15 18l2.2-.8z"/>'),
 wmk:ICS(ICPG+'<text x="12" y="14" font-size="6.5" font-weight="700" text-anchor="middle" fill="currentColor" stroke="none" font-family="Arial,sans-serif" transform="rotate(-35 12 12)">ABC</text>'),
 bsty:ICS('<rect x="3.5" y="3.5" width="17" height="17"/><rect x="7.5" y="7.5" width="9" height="9" stroke-dasharray="2 1.6"/>'),
 bw:ICS('<path d="M4 6h16" stroke-width="1"/><path d="M4 11.5h16" stroke-width="2.2"/><path d="M4 18h16" stroke-width="3.8"/>'),
 margin:ICS(ICPG+'<rect x="7.5" y="6.5" width="9" height="11" stroke-dasharray="2 1.6"/>'),
 orient:ICS('<rect x="3" y="4" width="8" height="12" rx="1"/><rect x="12" y="10" width="9" height="6" rx="1"/>'),
 pgsize:ICS('<path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4"/>'),
 cols:ICS(ICPG+'<path d="M12 6v12M7.5 8.5h2.5M7.5 11.5h2.5M7.5 14.5h2.5M14 8.5h2.5M14 11.5h2.5M14 14.5h2.5"/>'),
 dir:ICS('<path d="M10 4a4 4 0 0 0 0 8V4M14 4v8M10 4h8"/><path d="M5 17h13M15 14l3 3-3 3"/>'),
 brk:ICS('<path d="M5 3h14v7H5zM5 14h14v7H5z"/><path d="M2 12h2M8 12h2M14 12h2M20 12h2"/>'),
 ln:ICS('<path d="M4 6h2M4 12h2M4 18h2M9 6h11M9 12h11M9 18h11"/>'),
 hyph:ICS(ICT('a-b',11)),
 pos:ICS('<rect x="3" y="3" width="18" height="18" rx="1.5"/><rect x="5.5" y="5.5" width="7" height="6" fill="currentColor" stroke="none"/><path d="M14.5 7h4M14.5 10h4M5.5 14.5h13M5.5 17.5h13"/>'),
 wrap:ICS('<rect x="4" y="8" width="7" height="7" fill="currentColor" stroke="none"/><path d="M4 4.5h16M4 19.5h16M13.5 8.5h6.5M13.5 11.5h6.5M13.5 14.5h6.5"/>'),
 algn:ICS('<path d="M4 3v18"/><rect x="7" y="6" width="12" height="4"/><rect x="7" y="14" width="7" height="4"/>'),
 rot:ICS('<path d="M20 12a8 8 0 1 1-3-6.2"/><path d="M20 4v5h-5"/>'),
 addtxt:RI.addtxt
};
/* ===== Ikon SVG gaya Word 2013 (garis abu-abu + aksen biru Word) ===== */
const WB='#2b579a';
const ICX=(x,y,fs,t,o)=>{o=o||{};return `<text x="${x}" y="${y}" font-size="${fs}"${o.w?` font-weight="${o.w}"`:''}${o.i?' font-style="italic"':''} text-anchor="middle" fill="${o.f||'currentColor'}" stroke="none" font-family="${o.ff||'Arial,sans-serif'}">${t}</text>`;};
/* ikon bergaya Word pengganti simbol/emoji di pita dan menu */
const XI=(()=>{const B='#2b579a',G='#666',I=b=>ICS(`<g stroke="${G}" stroke-width="1.4">${b}</g>`),
  p=(d,c,w)=>`<path d="${d}"${c?` stroke="${c}"`:''}${w?` stroke-width="${w}"`:''}/>`,
  f=(d,c)=>`<path d="${d}" fill="${c||B}" stroke="none"/>`,
  r=(x,y,w,h,fl,st)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${fl||'#fff'}" stroke="${st||G}"/>`,
  t=(x,y,fs,v,c)=>ICX(x,y,fs,v,{f:c||G,w:700}),
  car=d=>`<svg class="ic car" width="9" height="9" viewBox="0 0 10 10" fill="currentColor" aria-hidden="true"><path d="${d}"/></svg>`,
  disk=p('M4 4h13l3 3v13H4z',B)+p('M8 4v5h7V4M7 20v-6h10v6',B),
  trash=p('M5 7h14M9 7V4h6v3M7 7l1 13h8l1-13M10 10v7M14 10v7'),
  pen=r(3,4,14,16)+f('M10 17l1-4 8-8 3 3-8 8z','#e3a21a');
return{
  up:car('M1 7.5l4-5 4 5z'),dn:car('M1 2.500l4 5 4-5z'),more:car('M1 1h8v1.6H1zM1 4.500l4 5 4-5z'),
  asian:I(t(8,11,11,'A',B)+t(17,21,10,'文')+p('M13 5h7m-2-2 2 2-2 2M11 19H4m2-2-2 2 2 2',B)),
  sort:I(t(7,10,10,'A',B)+t(7,21,10,'Z')+p('M17 4v15m-3.500-3.500L17 19l3.500-3.500',B,1.6)),
  dist:I(p('M3 4v16M21 4v16',B)+p('M6 6h12M6 10h12M6 14h12M6 18h12')),
  lsp:I(p('M11 6h10M11 10h10M11 14h10M11 18h10')+p('M5 5v14M2.500 7.500 5 5l2.500 2.500M2.500 16.500 5 19l2.500-2.500',B,1.6)),
  tdir:I(t(8,15,14,'A')+p('M18 4v15m-3-3 3 3 3-3',B,1.6)),
  talign:I(r(3,3,18,18)+p('M7 9h10M9 12h6M7 15h10')+p('M12 4v3M12 20v-3',B)),
  tedit:I(pen+p('M6 8h7M6 11h5M6 14h3')),
  lstyle:I(p('M3 5h18',G,1)+p('M3 10h18',G,2.4)+p('M3 15h3m2 0h3m2 0h3m2 0h3',B,1.8)+p('M3 20h2m3 0h1m3 0h2m3 0h1m2 0h1',G,1.6)),
  totext:I(r(2,4,9,16)+p('M2 12h9M6.500 4v16')+p('M12 12h4m-2-2 2 2-2 2',B,1.6)+p('M18 7h4M18 11h4M18 15h4M18 19h3')),
  fx:I(`<text x="12" y="17.500" font-size="17" font-style="italic" text-anchor="middle" fill="${B}" stroke="none" font-family="Cambria,Georgia,serif">fx</text>`),
  draw:I(r(3,3,14,14)+p('M3 10h14M10 3v14')+f('M13 21l1-3.500 6-6 2.500 2.500-6 6z','#e3a21a')),
  conv:I(p('M3 5h8M3 9h8M3 13h6')+r(12,12,9,9)+p('M16.500 12v9M12 16.500h9')+p('M14 4q5 0 5 5m-2-2 2 2 2-2',B)),
  sheet:I(r(3,4,18,16)+f('M3 4h18v4H3z','#217346')+p('M3 12h18M3 16h18M9 8v12M15 8v12')),
  quick:I(r(3,4,18,16)+f('M3 4h18v4H3z')+p('M3 12h18M3 16h18M12 8v12')),
  pi:I(r(3,3,18,18)+t(12,17,14,'π',B)),
  omega:I(t(12,18,18,'Ω',B)),
  hr:I(p('M3 12h18',B,2)+p('M5 6h14M5 18h14')),
  edit:I(pen),
  del:I(p('M6 6l12 12M18 6 6 18','#c0392b',2.2)),
  save:I(disk),
  trash:I(trash),
  back:I(p('M20 12H5m6-6-6 6 6 6',B,1.8)),
  tbox:I(r(3,5,18,14,'#fff',B)+t(8.500,14,9,'A')+p('M13 10h5M13 13h5M6 16h12')),
  tboxv:I(r(5,3,14,18,'#fff',B)+t(9,10,8,'A')+p('M13 6v12M16 6v12')),
  colors:I(r(3,3,8,8,'#c0392b','none')+r(13,3,8,8,'#e8b04a','none')+r(3,13,8,8,'#3c8d5a','none')+r(13,13,8,8,'#2b79c2','none')),
  recent:I('<circle cx="12" cy="12" r="8.500" fill="#fff"/>'+p('M12 7v5l3.500 2',B,1.6)),
  templ:I(r(5,3,14,18)+p('M8 7h8')+f('M8 17v-4h2v4zM11 17v-7h2v7zM14 17v-5h2v5z')),
  eye:I(p('M2 12q10-11 20 0-10 11-20 0z')+'<circle cx="12" cy="12" r="3" fill="#2b579a" stroke="none"/>'),
  eyeoff:I(p('M2 12q10-11 20 0-10 11-20 0z')+p('M4 20 20 4','#c0392b',1.8)),
  reply:I(p('M10 6l-6 6 6 6M4 12h10q6 0 6 7',B,1.8)),
  move:I(p('M12 3v18M3 12h18M9 6l3-3 3 3M9 18l3 3 3-3M6 9l-3 3 3 3M18 9l3 3-3 3',B,1.6)),
  noshape:I(p('M12 3l9 7-3.500 11h-11L3 10z'))
};})();
const mic=(i,t)=>`${XI[i]}<span>${t}</span>`;
const WM={
 mnew:ICS(ICPG+'<path d="M12 9v6M9 12h6"/>'),
 mopen:ICS('<path d="M3.5 7h6l2 2h9v10h-17z"/>'),
 msave:ICS('<path d="M4.5 4.5h12l3 3v12h-15z"/><rect x="7.5" y="4.5" width="7" height="5"/><rect x="7.5" y="13.5" width="9" height="6"/>'),
 mprint:ICS('<rect x="6.5" y="3.5" width="11" height="5"/><rect x="3.5" y="8.5" width="17" height="8" rx="1"/><rect x="6.5" y="14" width="11" height="6.5"/>'),
 mback:ICS('<path d="M20 12H5M10 6l-6 6 6 6"/>'),
 edit:ICS('<rect x="5" y="3.5" width="14" height="17"/><path d="M8 8h8M8 12h8M8 16h5"/>'),
 read:ICS('<path d="M3 6c3-1 6-1 9 1.5 3-2.5 6-2.5 9-1.5v12c-3-1-6-1-9 1.5C9 17 6 17 3 18z"/><path d="M12 7.5v12"/>')
};
const WI={
 paste:ICS('<rect x="4.5" y="5" width="11" height="14.5" rx="1.2"/><rect x="7.5" y="3" width="5" height="3.6" rx=".8" fill="#fff"/><rect x="10.5" y="9.5" width="9.5" height="11.5" rx="1" fill="#fff" stroke="'+WB+'"/><path d="M12.8 13.5h5M12.8 16.5h5" stroke="'+WB+'"/>'),
 cut:ICS('<circle cx="7" cy="17.5" r="2.6"/><circle cx="17" cy="17.5" r="2.6"/><path d="M8.7 15.4L16 3.5M15.3 15.4L8 3.5"/>'),
 copy:ICS('<rect x="8.5" y="8.5" width="11.5" height="12" rx="1" fill="#fff"/><path d="M15.5 8.5v-4a1 1 0 0 0-1-1h-9.5a1 1 0 0 0-1 1v11a1 1 0 0 0 1 1h3.5"/>'),
 painter:ICS('<rect x="4" y="3.5" width="12" height="5" rx="1" fill="#ffd966" stroke="#8a6d00"/><path d="M16 6h3.2v5.5H11V14"/><rect x="9" y="14" width="4" height="7" rx="1.2" fill="#fff"/>'),
 grow:ICS('<path d="M3 19L8.5 5l5.5 14M5 14.5h7"/><path d="M18 11V4M15.2 6.8L18 4l2.8 2.8" stroke="'+WB+'"/>'),
 shrink:ICS('<path d="M3 19L8 7l5 12M4.8 15h6.4"/><path d="M18 4v7M15.2 8.2L18 11l2.8-2.8" stroke="'+WB+'"/>'),
 clear:ICS('<path d="M3 19L8 6l5 13M5 14.5h6"/><path d="M12.5 20.5h8M13 20.5l-2.8-2.8a1.4 1.4 0 0 1 0-2l5.5-5.5a1.4 1.4 0 0 1 2 0l3 3a1.4 1.4 0 0 1 0 2l-5.2 5.3" stroke="#c0455e" fill="#f9d3da"/>'),
 bold:ICS(ICX(12,18,18,'B',{w:700})),
 italic:ICS(ICX(12,18,18,'I',{i:1,ff:'Georgia,serif'})),
 underline:ICS(ICX(12,16.5,16,'U',{w:700})+'<path d="M6 21h12"/>'),
 strike:ICS(ICX(12,16,11,'abc')+'<path d="M3.5 12.5h17" stroke="'+WB+'"/>'),
 sub:ICS(ICX(7,15,12,'x',{w:700})+ICX(17,21,9,'2',{w:700,f:WB})),
 sup:ICS(ICX(7,19,12,'x',{w:700})+ICX(17,10,9,'2',{w:700,f:WB})),
 hilite:ICS(ICX(8.5,19,14,'ab')+'<g transform="translate(6.6 -.6) scale(.76)" stroke-width="1.2"><path d="M17.8 2.2l4 4-9 9-4-4z" fill="#8c8c8c" stroke="#666"/><path d="M8.800 11.200l4 4-3.2 1.4-2.2-2.2z" fill="#fff" stroke="#555"/><path d="M7.4 14.4l2.2 2.2-3.7.8z" fill="#444" stroke="none"/></g>'),
 phon:ICS(ICX(12,9,10,'abc',{f:'#555'})+ICX(12,22,15,'A',{w:700,i:1,f:'#5b7fa6'})),
 cbord:ICS('<rect x="3.5" y="3.5" width="17" height="17" stroke="#2b579a"/>'+ICX(12,17.5,15,'A',{w:700})),
 cshade:ICS('<rect x="3" y="3" width="18" height="18" fill="#a6a6a6" stroke="none"/>'+ICX(12,18,17,'A',{w:700,f:'#222'})),
 encl:ICS('<circle cx="12" cy="12" r="10" stroke="#777" stroke-width="1.3"/>'+ICX(12,16.3,12,'字',{f:'#555'})),
 fcolor:ICS(ICX(12,17,18,'A',{w:700})),
 ul:ICS('<circle cx="5" cy="6.5" r="1.5" fill="currentColor" stroke="none"/><circle cx="5" cy="12" r="1.5" fill="currentColor" stroke="none"/><circle cx="5" cy="17.5" r="1.5" fill="currentColor" stroke="none"/><path d="M10 6.5h10M10 12h10M10 17.5h10"/>'),
 ml:ICS(ICX(4,8.8,6.5,'1',{w:700,f:WB})+ICX(8,14.3,6.5,'a',{w:700,f:WB})+ICX(12,19.8,6.5,'i',{w:700,f:WB})+'<path d="M8 6.5h12M12 12h8M16 17.5h4"/>'),
 ol:ICS(ICX(5,8.8,6.5,'1',{w:700,f:WB})+ICX(5,14.3,6.5,'2',{w:700,f:WB})+ICX(5,19.8,6.5,'3',{w:700,f:WB})+'<path d="M10 6.5h10M10 12h10M10 17.5h10"/>'),
 outd:ICS('<path d="M4 4.5h16M11 9.5h9M11 14.5h9M4 19.5h16"/><path d="M8 9.2L4.2 12 8 14.8z" fill="'+WB+'" stroke="'+WB+'"/>'),
 ind:ICS('<path d="M4 4.5h16M11 9.5h9M11 14.5h9M4 19.5h16"/><path d="M4 9.2L7.8 12 4 14.8z" fill="'+WB+'" stroke="'+WB+'"/>'),
 marks:ICS(ICX(12,19,19,'¶',{f:WB})),
 shade:ICS('<path d="M4.5 11.5l6.5-6.5 7 7-6.5 6.5z" fill="#fff"/><path d="M19.8 14.6c1.2 1.6 1.7 2.5 1.7 3.2a1.7 1.7 0 0 1-3.4 0c0-.7.5-1.6 1.7-3.2z" fill="'+WB+'" stroke="none"/>'),
 find:ICS('<circle cx="10" cy="10" r="5.8"/><path d="M14.5 14.5l6 6" stroke-width="2.2"/>'),
 repl:ICS('<path d="M4 7h11M12 4l3 3-3 3" stroke="'+WB+'"/><path d="M20 17H9M12 14l-3 3 3 3"/>'),
 sall:ICS('<rect x="3.5" y="3.5" width="12" height="12" stroke-dasharray="2.4 1.8"/><path d="M11 11l9 3-4 1.5L14 20z" fill="#fff" stroke="'+WB+'"/>'),
 eq:ICS(ICT('π',17)),
 eqedit:ICS('<path d="M4.5 19.5l1-4 10.5-10.5 3 3L8.5 18.5z"/><path d="M14 7l3 3" stroke="'+WB+'"/>'),
 pgbrk:ICS('<path d="M6 3h12v7H6zM6 14h12v7H6z"/><path d="M2.5 12h3M9 12h2M13 12h2M18.5 12h3" stroke="'+WB+'"/>'),
 table:ICS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/><rect x="3.5" y="5" width="17" height="4.5" fill="#bcd0ec"/><path d="M3.5 9.5h17M3.5 14.2h17M9.2 5v14M14.8 5v14"/><rect x="3.5" y="5" width="17" height="14" stroke="'+WB+'"/>'),
 shapes:ICS('<rect x="3.5" y="3.5" width="10" height="10" fill="#dbe6f6"/><circle cx="15" cy="15" r="5.5" fill="#fff"/>'),
 image:ICS('<rect x="3.5" y="4.5" width="17" height="15" rx="1" fill="#fff"/><circle cx="9" cy="9.5" r="1.8" fill="#f2b01e" stroke="none"/><path d="M3.5 17l5-5 4 4 3-3 5 5" stroke="#2b8a3e"/>'),
 link:ICS('<path d="M10 14a3.5 3.5 0 0 0 5 0l3.5-3.5a3.5 3.5 0 0 0-5-5L12 7" stroke="'+WB+'"/><path d="M14 10a3.5 3.5 0 0 0-5 0L5.5 13.5a3.5 3.5 0 0 0 5 5L12 17" stroke="'+WB+'"/>'),
 hr:ICS('<path d="M4 12h16" stroke-width="2.4"/><path d="M4 6.5h16M4 17.5h16" stroke-dasharray="2 2" stroke-width="1.2"/>'),
 date:ICS('<rect x="3.5" y="5" width="14" height="14" rx="1.2" fill="#fff"/><path d="M3.5 9h14M7.5 3.5v3M13.5 3.5v3"/><circle cx="17" cy="17" r="4.5" fill="#fff" stroke="'+WB+'"/><path d="M17 14.5V17l1.8 1.2" stroke="'+WB+'"/>'),
 toc:ICS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M8 7.5h8" stroke="'+WB+'" stroke-width="2.2"/><path d="M8 11.5h8M8 15h8M8 18h5"/>'),
 fn:ICS(ICX(8,17,12,'ab',{w:700})+ICX(17.5,10.5,9,'1',{w:700,f:WB})),
 en:ICS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M8 7.5h8M8 11h8"/><path d="M8 17h8" stroke="'+WB+'"/>'),
 nfn:ICS(ICX(8,15,12,'ab',{w:700})+ICX(17,9,9,'1',{w:700,f:WB})+'<path d="M17 14v6M14.5 17.5L17 20l2.5-2.5" stroke="'+WB+'"/>'),
 snotes:ICS('<path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"/><circle cx="12" cy="12" r="2.8" stroke="'+WB+'"/>'),
 cite:ICS('<path d="M6 7h5v5c0 3-1.8 5-4.5 6M14 7h5v5c0 3-1.8 5-4.5 6" stroke="'+WB+'"/>'),
 src:ICS('<rect x="4" y="4" width="4.5" height="16" rx=".8"/><rect x="9.5" y="6" width="4.5" height="14" rx=".8" stroke="'+WB+'"/><path d="M15.5 7l4.2 1.1-3.3 12.4-4.2-1.1z"/>'),
 bib:ICS('<path d="M12 6.5C10 5 7 4.5 4 5v13c3-.5 6 0 8 1.5 2-1.5 5-2 8-1.5V5c-3-.5-6 0-8 1.5zM12 6.5v13"/>'),
 cap:ICS('<rect x="3.5" y="4" width="17" height="11" rx="1" fill="#fff"/><path d="M3.5 13l4.5-4.5 3.5 3.5 3-3 6 6"/><circle cx="16.5" cy="7.8" r="1.4" fill="#f2b01e" stroke="none"/><path d="M6 19h12" stroke="'+WB+'" stroke-width="2"/>'),
 tof:ICS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><rect x="7" y="6" width="5" height="4" stroke="'+WB+'"/><path d="M14 7h3M14 9.5h3M7 13.5h10M7 17h10"/>'),
 xref:ICS('<path d="M4 6h9M4 11h6M4 16h9"/><path d="M14.5 13.5l5.5 5.5M20 14v5h-5" stroke="'+WB+'"/>'),
 mxe:ICS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M8 8h8M8 12h4"/><path d="M15.5 14.5v6M12.5 17.5h6" stroke="'+WB+'" stroke-width="2"/>'),
 idx:ICS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M8 7.5h3M13 7.5h3M8 11.5h3M13 11.5h3M8 15.5h3M13 15.5h3" /><path d="M12 5v14" stroke="'+WB+'"/>'),
 mta:ICS('<path d="M12 4v15M7 20h10M5 7h14"/><path d="M5 7l-2.5 6a3 3 0 0 0 5 0zM19 7l-2.5 6a3 3 0 0 0 5 0z"/>'),
 toa:ICS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M8 7.5h8M8 11.5h8M8 15.5h5" /><path d="M16 14v5M13.5 16.5h5" stroke="'+WB+'"/>'),
 upd:ICS('<path d="M19.5 12a7.5 7.5 0 1 1-2.5-5.6" stroke="'+WB+'"/><path d="M19.5 4.5v4.5h-4.5" stroke="'+WB+'"/>'),
 spell:ICS(ICX(9,11,9,'ABC',{w:700})+'<path d="M5.5 16.5l4 4 10-10" stroke="'+WB+'" stroke-width="2.2"/>'),
 wc:ICS(ICX(11,10,8.5,'ABC',{w:700})+ICX(11,19,8.5,'123',{w:700,f:WB})),
 read:WM.read,
 ruler:ICS('<rect x="2.5" y="8" width="19" height="8" fill="#fff"/><path d="M6 8v3.5M9.5 8v5M13 8v3.5M16.5 8v5"/>'),
 zin:ICS('<circle cx="10" cy="10" r="6"/><path d="M14.5 14.5l6 6" stroke-width="2.2"/><path d="M7.3 10h5.4M10 7.3v5.4" stroke="'+WB+'"/>'),
 zout:ICS('<circle cx="10" cy="10" r="6"/><path d="M14.5 14.5l6 6" stroke-width="2.2"/><path d="M7.3 10h5.4" stroke="'+WB+'"/>'),
 kn:ICS('<rect x="5" y="3.5" width="14" height="7" fill="#fff"/><rect x="5" y="13.5" width="14" height="7" fill="#fff"/><path d="M12 10.5v3" stroke="'+WB+'" stroke-width="2.4"/>'),
 cs:ICS('<path d="M5 6h14M5 10h14M5 14h14M5 18h14"/><path d="M2 8v8" stroke="'+WB+'" stroke-width="2"/>'),
 z100:ICS('<circle cx="10" cy="10" r="6"/><path d="M14.5 14.5l6 6" stroke-width="2.2"/>'+ICX(10,12.2,6,'1:1',{w:700,f:WB})),
 zfit:ICS('<path d="M4 8V4h4M20 8V4h-4M4 16v4h4M20 16v4h-4"/><path d="M8 12h8M10 10l-2 2 2 2M14 10l2 2-2 2" stroke="'+WB+'"/>'),
 save:ICS('<path d="M4.5 4.5h12l3 3v12h-15z"/><rect x="7.5" y="4.5" width="7" height="5"/><rect x="7.5" y="13.5" width="9" height="6" stroke="'+WB+'"/>'),
 undo:ICS('<path d="M9 6L4.5 10.5 9 15"/><path d="M4.5 10.5H15a5 5 0 0 1 0 10h-3"/>'),
 redo:ICS('<path d="M15 6l4.5 4.5L15 15"/><path d="M19.5 10.5H9a5 5 0 0 0 0 10h3"/>'),
 selp:ICS('<rect x="3.5" y="4" width="11" height="8" fill="#fff"/><rect x="9.5" y="11" width="11" height="8" fill="#cfe0f5" stroke="'+WB+'"/>'),
 fwd:ICS('<rect x="3.5" y="9.5" width="11" height="11" fill="#fff"/><rect x="9.5" y="3.5" width="11" height="11" fill="#cfe0f5" stroke="'+WB+'"/>'),
 bwd:ICS('<rect x="9.5" y="3.5" width="11" height="11" fill="#fff"/><rect x="3.5" y="9.5" width="11" height="11" fill="#cfe0f5" stroke="'+WB+'"/>'),
 bsq:ICS('<rect x="4.5" y="4.5" width="15" height="15"/>'),
 chk:ICS('<path d="M5 12.5l4.5 4.5L19 7" stroke="'+WB+'" stroke-width="2"/>')
};
/* gaya sitasi seperti Word: [nama, edisi] */
const CSTY=[['APA','Edisi Keenam'],['Chicago','Edisi Kelima Belas'],['GB7714','2005'],['GOST - Urut Nama','2003'],['GOST - Urut Judul','2003'],['Harvard - Anglia','2008'],['IEEE','2006'],['ISO 690 - Elemen Pertama dan Tanggal','1987'],['ISO 690 - Referensi Numerik','1987'],['MLA','Edisi Ketujuh'],['SIST02','2003'],['Turabian','Edisi Keenam']];
const VALDD=new Set(['cpart','font','size','cstyle','tbs','tbw','oll','oshow']);
/* ikon tab Desain, meniru pita Desain Word 2013 */
const DSI=(()=>{const F='font-family="Calibri,Carlito,sans-serif" stroke="none" text-anchor="middle"',
  r=(x,y,w,h,fill,st,sw)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${fill}" stroke="${st||'none'}" stroke-width="${sw||1}"/>`,
  page=(fill)=>`<path d="M4.5 1.500h11l4 4v17h-15z" fill="${fill||'#fff'}" stroke="#777" stroke-width="1"/><path d="M15.5 1.500v4h4" fill="#fff" stroke="#777" stroke-width="1"/>`;
return{
  thm:ICS(r(.5,.5,23,23,'#fff','#44546a')+'<path d="M16 2.500h5.500v19H19V7z" fill="#44546a" stroke="none"/><path d="M2.5 2.500H16L19.500 6v15.500h-17z" fill="#fff" stroke="#8496b0" stroke-width=".8"/>'+
    `<text x="11" y="15" font-size="13" fill="#2f3f5c" ${F}>Aa</text>`+['#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'].map((c,i)=>r(3.3+i*2.8,17.5,2.2,2.6,c)).join('')),
  hcol:ICS(r(1.5,1.5,10.5,10.5,'#44546a')+r(12,1.5,10.5,10.5,'#e7e6e6')+r(1.5,12,10.5,10.5,'#5b9bd5')+r(12,12,10.5,10.5,'#ed7d31')+r(1.5,1.5,21,21,'none','#8a8a8a',.8)),
  fpair:ICS(r(1.5,1.5,21,21,'#fff','#44546a')+`<text x="12" y="18.500" font-size="19" fill="#111" ${F}>A</text>`),
  pspace:ICS('<path d="M2 3h11M2 8h9M2 13h8M2 18h7M2 22h9" stroke="#666" stroke-width="1.4"/><path d="M14 15l7-9 2 1.6-6 9.400z" fill="#777" stroke="none"/><path d="M13.5 15.500l3.500 2.500q-2 5-7 3.500 3-1.500 3.500-6z" fill="#2b79c2" stroke="none"/>'),
  fx:ICS(r(1.5,1.5,21,21,'#fff','#44546a')+'<circle cx="12" cy="12" r="8" fill="#9dbfe6" stroke="#5b9bd5" stroke-width="1.2"/>'),
  setdef:ICS('<circle cx="12" cy="12" r="10" fill="#6aa590" stroke="none"/><path d="M7 12.500l3.500 3.500 6.500-7" stroke="#fff" stroke-width="2.6"/>'),
  wmk:ICS(page()+`<text x="12" y="17" font-size="14" font-weight="700" fill="#f0b8a8" transform="rotate(-30 12 12)" ${F}>A</text>`),
  pagecolor:ICS(page('#bdd3ea')+'<path d="M3 13l6-6 6 6-6 6z" fill="#fff" stroke="#555" stroke-width="1.1"/><path d="M9 7v5M7.500 8.500V5.500q1.500-2 3 0" stroke="#555" stroke-width="1"/><path d="M15 12.500q3.500 1 2.500 7-2.500-2-2.500-7z" fill="#2b79c2" stroke="none"/>'),
  pborders:ICS(page()+r(6.8,6,10.4,14,'none','#e8b85a',1.8))};})();
const SETDEF=DSI.setdef;
Object.assign(DDI,{thm:DSI.thm,hcol:DSI.hcol,fpair:DSI.fpair,pspace:DSI.pspace,fx:DSI.fx,wmk:DSI.wmk});
const WPAL=[['#000000','#434343','#666666','#999999','#b7b7b7','#cccccc','#d9d9d9','#efefef','#f3f3f3','#ffffff'],['#980000','#ff0000','#ff9900','#ffff00','#00ff00','#00ffff','#4a86e8','#0000ff','#9900ff','#ff00ff'],['#e6b8af','#f4cccc','#fce5cd','#fff2cc','#d9ead3','#d0e0e3','#c9daf8','#cfe2f3','#d9d2e9','#ead1dc'],['#dd7e6b','#ea9999','#f9cb9c','#ffe599','#b6d7a8','#a2c4c9','#a4c2f4','#9fc5e8','#b4a7d6','#d5a6bd'],['#a61c00','#cc0000','#e69138','#f1c232','#6aa84f','#45818e','#3c78d8','#3d85c6','#674ea7','#a64d79']];
/* Menu warna seperti Word: [Otomatis] - Warna Tema - Warna Standar - [Tanpa Warna] - [Warna lainnya].
   attr(warna) = atribut tombol warna; auto/none = {label,attr,on}; more = HTML baris "Warna lainnya" */
window.WordPal=({attr,auto,none,more='',theme,cur=''})=>{
  const TH=theme||'ffffff 000000 e7e6e6 44546a 5b9bd5 ed7d31 a5a5a5 ffc000 4472c4 70ad47'.split(' ').map(c=>'#'+c);
  const STD='c00000 ff0000 ffc000 ffff00 92d050 00b050 00b0f0 0070c0 002060 7030a0'.split(' ').map(c=>'#'+c);
  const L=[.8,.6,.4,-.25,-.5],steps=[[-.05,-.15,-.25,-.35,-.5],[.5,.35,.25,.15,.05],[-.1,-.25,-.5,-.75,-.9]];
  const tint=(c,t)=>'#'+[1,3,5].map(i=>{const v=parseInt(c.substr(i,2),16);return Math.round(t>0?v+(255-v)*t:v*(1+t)).toString(16).padStart(2,'0');}).join('');
  const sel=String(cur).toLowerCase();
  const row=a=>`<div class="pr">${a.map(c=>`<button type="button" class="sw${c.toLowerCase()===sel?' on':''}" ${attr(c)} style="background:${c}" title="${c}" aria-label="${c}"></button>`).join('')}</div>`;
  return `<div class="pal fcm">${auto?`<button type="button" class="fit${auto.on?' on':''}" ${auto.attr}><i class="sw" style="background:#000"></i>${auto.label||'Otomatis'}</button>`:''}
<div class="pl">Warna Tema</div>${row(TH)}<div class="tn">${[0,1,2,3,4].map(n=>row(TH.map((c,x)=>tint(c,(steps[x]||L)[n])))).join('')}</div>
<div class="pl">Warna Standar</div>${row(STD)}${none||more?'<hr>':''}${none?`<button type="button" class="fit nc${none.on?' on':''}" ${none.attr}><i class="sw"></i>${none.label||'Tanpa Warna'}</button>`:''}${more}</div>`;
};
/* baris "Warna lainnya": tombol biasa, atau label berisi input warna */
/* menu Cahaya (Efek Teks dan Efek Bentuk/Gambar), seperti Word: variasi - Warna Cahaya Lainnya ▶ - Opsi Cahaya… */
const GLOWMORE=ic=>`<div class="mi" data-sub2="glc"><span>${ic} Warna Cahaya Lainnya</span><b style="color:#444;font-size:9px;margin-left:auto">▶</b></div>`,
  GLOWPAL=()=>window.WordPal({attr:c=>`data-glc="${c}"`,more:window.WordPalMore('','<input type="color" data-glcin value="#5b9bd5" hidden>')});
window.WordPalMore=(attr,input)=>input?`<label class="mi"><span>${window.WordMoreIc} Warna lainnya…</span>${input}</label>`:`<div class="mi" ${attr}><span>${window.WordMoreIc} Warna lainnya…</span></div>`;
const PIC={shade:()=>WI.shade+'<small>▾</small>',
  bord:()=>ICS('<path d="M4 4h16v16H4zM12 4v16M4 12h16" stroke-dasharray="1.5 2.2"/>')+'<small>▾</small>'};
const B=(ic,tip,a,m,lab)=>`<button class="b ${m||''}" title="${tip}" data-a="${a}"><em>${ic}</em>${m==='big'||m==='rw'?`<span class="lbl">${lab||tip}</span>`:''}</button>`;
/* S(nama,opsi,lebar,tooltip,reset,label,mode): label tampil di samping ikon (kecil) atau di bawah ikon (mode 'big') */
const S=(n,o,w,tip,r,lab,m)=>{const op=o.map(x=>Array.isArray(x)?`<option value="${x[0]}">${x[1]}</option>`:`<option>${x}</option>`).join(''),v=VALDD.has(n);
  const cls=v?' vl':m==='big'?' big':lab?' sm':'';
  const inner=v?'<span class="v"></span><i class="ar">▾</i>':m==='big'?`<em>${DDI[n]||''}</em><span class="lbl">${lab||''}<i class="ar">▾</i></span>`:`<em>${DDI[n]||''}</em>${lab?`<span class="lbl">${lab}</span>`:''}<i class="ar">▾</i>`;
  return `<span class="ddw"><select data-s="${n}" title="${tip||''}"${r?' data-r':''} hidden>${op}</select><button class="b dd${cls}" data-dd="${n}" title="${tip||''}"${v?` style="width:${w}px"`:''}>${inner}</button></span>`;};
const C=(n,v,t,ic,lab)=>`<span class="clr" data-cp="${n}" title="${t}"><span style="border-bottom:3px solid ${v}">${ic}</span><input type="color" data-s="${n}" value="${v}">${lab?`<span class="lbl2">${lab}</span>`:''}<i class="ar">▾</i></span>`;
const CB=(n,v,t,ic,lab)=>`<span class="clr big" data-cp="${n}" title="${t}"><span style="border-bottom:3px solid ${v}">${ic}</span><input type="color" data-s="${n}" value="${v}"><span class="lbl">${lab}<i class="ar">▾</i></span></span>`;
const waBtn=n=>{const[f,o,x]=WART[n];
  return `<button class="b" title="Gaya WordArt ${n+1}" data-a="wa:${n}" style="width:48px;height:48px;min-width:0;padding:0;flex:none;background:#fff;font:36px Calibri,Carlito,sans-serif;color:${f};-webkit-text-stroke:${o?'1.5px '+o:'0'};text-shadow:${x==='glow'?'0 0 6px '+f:x==='shadow'?'2px 2px 3px #0005':x?'0 8px 2px #0002':'none'}">A</button>`;};
const waRow=o=>[0,1,2].map(j=>waBtn(o+j)).join('');
/* grup Susun (bentuk & gambar) */
/* ikon grup Susun ala Word 2013 */
const SI=(()=>{const I=b=>ICS(`<g stroke-width="1.3" stroke="#666">${b}</g>`);
  const sq=(x,y,f,c,w=11)=>`<rect x="${x}" y="${y}" width="${w}" height="${w}" fill="${f}" stroke="${c}"/>`;
  const gold=(x,y,w)=>sq(x,y,'#f6cd7c','#d9a441',w),white=(x,y,w)=>sq(x,y,'#fff','#8a8a8a',w);
  const lines=d=>`<path d="${d}" stroke="#666"/>`;
  const pic=(x,y,w,h)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#fff" stroke="#2b579a"/><path d="M${x+1} ${y+h-1}l${w/3} -${h/2} ${w/4} ${h/4} ${w/6} -${h/6} ${w/5} ${h*.42}z" fill="#2b579a" stroke="none"/>`;
  return{
    pos:I('<rect x="4" y="2" width="16" height="20" fill="#fff"/>'+pic(6,4,7,7)+lines('M15 5h3M15 8h3M15 11h3M6 14h12M6 17h12M6 20h8')),
    wrap:I(lines('M3 3h18M3 7h4M17 7h4M3 11h3M18 11h3M3 15h4M17 15h4M3 19h18')+'<path d="M7 16c-3-6 2-11 6-9 5 0 5 6 3 9z" fill="#cfe2f3" stroke="#2b579a"/>'),
    fwd:I(white(2,2)+white(11,11)+gold(6,6,12)),
    bwd:I(gold(6,6,12)+white(2,2)+white(11,11)),
    pane:I(white(3,3,13)+'<path d="M11 9l10 9h-5l-3 4z" fill="#fff" stroke="#222"/>'),
    algn:I('<path d="M4 2v20" stroke="#222"/><rect x="6" y="5" width="9" height="5" fill="#9dc3e6" stroke="#2b579a"/><rect x="6" y="14" width="15" height="5" fill="#9dc3e6" stroke="#2b579a"/>'),
    grp:I('<rect x="3" y="3" width="18" height="18" stroke-dasharray="2 3"/>'+gold(6,6,8)+'<rect x="11" y="11" width="7" height="7" fill="#9dc3e6" stroke="#2b579a"/>'),
    rot:I('<path d="M3 21h9V9z" fill="#fff"/><path d="M14 21h8L14 10z" fill="#9dc3e6" stroke="#2b579a"/><path d="M8 6c3-4 8-4 10 0M18 2v4h-4" stroke="#2b579a"/>')
  };})();
/* ikon grup Ukuran gambar ala Word 2013 */
const UI=(()=>{const I=b=>ICS(`<g stroke-width="1.3">${b}</g>`);
  const box=(x,y,w,h)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#fff" stroke="#777"/>`;
  return{
    crop:I('<rect x="2" y="2" width="14" height="13" fill="#fff" stroke="#8a8a8a"/><path d="M3.5 13l4-6 3 4 2-2 2.5 4z" fill="#2b579a" stroke="none"/><circle cx="12" cy="6" r="1.6" fill="#f0b64a" stroke="none"/><path d="M12 9v13h-1M12 9v10h11M9 12h11v10" stroke="#fff" stroke-width="3.6"/><path d="M12 9v11h11M9 12h11v11" stroke="#444" stroke-width="1.8"/>'),
    h:I('<path d="M5 3v18M2 6l3-3 3 3M2 18l3 3 3-3" stroke="#2b579a"/>'+box(11,4,10,16)),
    w:I('<path d="M3 5h18M6 2L3 5l3 3M18 2l3 3-3 3" stroke="#2b579a"/>'+box(4,11,16,10))
  };})();
/* tombol kecil di pojok judul grup yang membuka dialog, seperti Word */
const LCH=(a,tip)=>`<button class="lch" data-a="${a}" title="${tip}" aria-label="${tip}"><svg width="9" height="9" viewBox="0 0 9 9" fill="none" stroke="currentColor"><path d="M.5 6V.5H6M3 3l5 5M8.5 4v4.5H4"/></svg></button>`;
const ARR=()=>G('Susun',B(SI.pos,'Posisi objek','ar:pos','big','Posisi<br>▾')+B(SI.wrap,'Bungkus teks','ar:wrap','big','Bungkus<br>Teks ▾')+
  `<div class="rows">${B(SI.fwd,'Bawa maju','amenu:f','rw','Bawa Maju ▾')}${B(SI.bwd,'Kirim mundur','amenu:b','rw','Kirim Mundur ▾')}${B(SI.pane,'Panel pilihan','selpane','rw','Panel Pilihan')}</div>`+
  `<div class="rows">${B(SI.algn,'Ratakan objek','ar:algn','rw','Ratakan ▾')}${B(SI.grp,'Grupkan objek','ar:grp','rw','Grup ▾')}${B(SI.rot,'Putar objek','ar:rot','rw','Putar ▾')}</div>`);
const G=(n,h)=>`<div class="grp"><div class="gb">${h}</div><div class="gn">${n}</div></div>`;
/* dua baris selebar baris terpanjang; ikon terakhir tiap baris lurus atas-bawah */
const R2F=(a,b)=>R2(a,b).replace('class="rows"','class="rows fnt"');
const R2=(a,b)=>`<div class="rows"><div class="row">${a}</div><div class="row">${b}</div></div>`;
const AL=t=>{const w=[14,9,14,9],x=i=>t==='L'||t==='J'?0:t==='C'?(14-w[i])/2:14-w[i];if(t==='J')w.fill(14);return `<svg width="16" height="14">${w.map((v,i)=>`<rect x="${1+x(i)}" y="${1+i*3.5}" width="${v}" height="1.6" fill="#444"/>`).join('')}</svg>`;};

/* isian grup Paragraf (tab Tata Letak) seperti Word: satuan di dalam kotak, panah naik/turun */
const pnUnit=t=>(t.match(/\((\w+)\)/)||[])[1]||'';
const pnNum=v=>parseFloat(String(v).replace(',','.'));
const PN=(n,v,t,st,l,lab,min)=>`<label class="nl" title="${t}">${l}<span class="nlt">${lab}</span><span class="pnb"><input type="text" inputmode="decimal" autocomplete="off" data-s="${n}" data-u="${pnUnit(t)}" data-step="${st}"${min===undefined?'':` data-min="${min}"`} value="${v} ${pnUnit(t)}" aria-label="${t}"><span class="pnsp">${[[1,'Naikkan','M0 4 3.500 0 7 4z'],[-1,'Turunkan','M0 0 3.500 4 7 0z']].map(([d,a,p])=>`<button type="button" tabindex="-1" data-d="${d}" aria-label="${a} ${t}"><svg width="7" height="4" viewBox="0 0 7 4"><path d="${p}" fill="currentColor"/></svg></button>`).join('')}</span></span></label>`;
const N=(n,v,t,st,l,lab)=>`<label class="nl" title="${t}">${l}${lab?`<span class="nlt">${lab}</span>`:''}<input type="number" data-s="${n}" value="${v}" step="${st}"><small>${(t.match(/\((\w+)\)/)||[])[1]||''}</small></label>`;
/* ikon tab Sisipkan ala Word 2013 */
const IN=(()=>{const I=b=>ICS(`<g stroke-width="1.2" stroke="#777">${b}</g>`),BL='#2b79c2',T=(t,x,y,fs,c,f)=>`<text x="${x}" y="${y}" font-size="${fs}" text-anchor="middle" fill="${c||BL}" stroke="none" font-family="${f||'Arial'}">${t}</text>`,
  doc='<path d="M5 2.5h10l4 4v15H5z" fill="#fff"/><path d="M15 2.5v4h4"/>',box=(x,y,w,h,f,c)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f||'#fff'}"${c?` stroke="${c}"`:''}/>`;
  return{
  cover:I(doc+box(7,8,10,7,BL,BL)+'<path d="M8 17.5h8M8 19.5h5"/>'),blank:I(doc),
  brk:I('<path d="M6 2v7h12V2M6 22v-7h12v7" fill="#fff"/><path d="M2 12h20" stroke="#2b79c2" stroke-dasharray="3 2"/>'),
  table:I(box(2.5,4,19,16)+'<path d="M2.5 8h19M2.5 12h19M2.5 16h19M9 4v16M15 4v16"/>'),
  pic:I(box(2.5,3,17,13)+`<path d="M4 14l4-6 3 4 2-2 4 4z" fill="${BL}" stroke="none"/>`+box(12,14,10,7,BL,'#fff')+'<path d="M15 22.5h4"/>'),
  shapes:I('<circle cx="8.5" cy="15.5" r="6" fill="#fff"/>'+box(3,3,9,9)+'<path d="M16 5l6 6-6 6-6-6z" fill="#cfe2f3" stroke="#2b79c2"/>'),
  smart:I('<path d="M2 4h13l5 5-5 5H2l4-5z" fill="#5a9e8a" stroke="none"/>'+box(8,13,13,8)+'<path d="M11 16h7M11 18.5h5"/>'),
  chart:I(box(3,9,4.5,12,BL,BL)+box(9.7,3,4.5,18,'#e3a53a','#e3a53a')+box(16.4,12,4.5,9,'#888','#888')),
  video:I(box(3,4,18,16)+'<path d="M7 4v16M17 4v16M3 8h4M3 12h4M3 16h4M17 8h4M17 12h4M17 16h4"/><path d="M10 9l5 3-5 3z" fill="#2b79c2" stroke="none"/>'),
  link:I('<circle cx="12" cy="10" r="8" fill="#fff"/><path d="M4 10h16M12 2c-5 4-5 12 0 16 5-4 5-12 0-16"/><path d="M8 17h5a2.5 2.5 0 0 1 0 5H8a2.5 2.5 0 0 1 0-5zM12 19.500h5" stroke="#2b79c2" stroke-width="2" fill="none"/>'),
  book:I(doc+`<path d="M10 6l9 6-9 6z" fill="${BL}" stroke="none"/>`),
  xref:I(doc+'<path d="M8 8h7M8 17h7"/><path d="M10 10.500h6v4h-4m2-2.500-2.500 2.500 2.500 2.500" stroke="#c0392b" stroke-width="1.6"/>'),
  comment:I('<path d="M4 6h17v11h-9l-4 4v-4H4z" fill="#fff"/><path d="M5 1v8M1 5h8M2.300 2.300l5.400 5.400M7.700 2.300L2.300 7.700" stroke="#e3a53a" stroke-width="1.4"/>'),
  tbox:I(box(2.5,3,19,18)+T('A',8,13,10)+'<path d="M13 8h6M13 11h6M5 15h14M5 18h14"/>'),
  quick:I(doc+box(8,8,8,4,'#e3a53a','#e3a53a')+box(8,13,3.500,5)+box(12.500,13,3.500,5)),
  wart:I(T('A',12,19,21,BL,'Georgia')),drop:I(T('A',7,16,17,'#777','Georgia')+'<path d="M14 6h8M14 10h8M14 14h8M3 19h19"/>'),
  sign:I(doc+'<path d="M7 17h10M8 14c2-6 3 3 5-1l2 1"/><path d="M14 11l6-7 2 2-6 7-3 1z" fill="#2b79c2" stroke="none"/>'),
  date:I(box(3,5,18,16)+box(3,5,18,4,BL,BL)+'<path d="M7 3v4M17 3v4M7 13h2M11 13h2M15 13h2M7 17h2M11 17h2"/>'),
  obj:I(box(8,3,13,13)+box(3,9,12,12,'#cfe2f3','#2b79c2')),
  tfile:I(doc+'<path d="M8 9h8M8 12h8M8 15h8M8 18h5"/>'),
  num:I(box(3,4,18,16)+T('#',12,17,13))
  };})();
const INDD={hdrs:ICS('<g stroke="#777" stroke-width="1.2"><path d="M5 2.500h14v19H5z" fill="#fff"/><path d="M7 5h10v3.500H7z" fill="#e3a53a" stroke="none"/></g>'),
  ftrs:ICS('<g stroke="#777" stroke-width="1.2"><path d="M5 2.500h14v19H5z" fill="#fff"/><path d="M7 16h10v3.500H7z" fill="#e3a53a" stroke="none"/></g>'),
  pnum:ICS('<g stroke="#777" stroke-width="1.2"><path d="M5 2.500h14v19H5z" fill="#fff"/></g><text x="12" y="17" font-size="12" text-anchor="middle" fill="#2b79c2" stroke="none">#</text>'),
  eqg:ICS('<text x="12" y="19" font-size="24" text-anchor="middle" fill="#2b79c2" stroke="none" font-family="Georgia,serif">π</text>'),
  sym:ICS('<text x="12" y="19" font-size="21" text-anchor="middle" fill="#2b79c2" stroke="none" font-family="Georgia,serif">Ω</text>')};
Object.assign(DDI,INDD);
const CMI=(()=>{const I=b=>ICS(`<g stroke-width="1.2" stroke="#777">${b}</g>`);return{add:I('<path d="M4 6h17v10l-4 4H4z" fill="#fff"/><path d="M21 16h-4v4"/><path d="M6 2v9M1.5 6.5h9M3 3.5l6 6M9 3.5l-6 6" stroke="#e3a21a"/>'),
  del:I('<path d="M4 6h17v10l-4 4H4z" fill="#fff"/><path d="M21 16h-4v4"/><path d="M2 2l9 9M11 2l-9 9" stroke="#8a4f7d" stroke-width="2.4"/>'),
  prev:I('<path d="M4 6h17v10l-4 4H4z" fill="#fff"/><path d="M21 16h-4v4"/><path d="M13 7H3M7 3L3 7l4 4" stroke="#2b579a" stroke-width="2.4"/>'),
  next:I('<path d="M4 6h17v10l-4 4H4z" fill="#fff"/><path d="M21 16h-4v4"/><path d="M2 7h10M8 3l4 4-4 4" stroke="#2b579a" stroke-width="2.4"/>'),
  show:I('<path d="M4 3h16v18H4z" fill="#fff"/><path d="M7 7h4M7 11h4M7 15h4M7 18h10"/><path d="M13 6h5v4h-5zM13 12h5v4h-5z" fill="#2b7cd3" stroke="#2b579a"/>')};})();
/* ikon tab Tampilan ala Word 2013 */
const VI=(()=>{const G='#737373',BL='#4a7ebb',OR='#e78b3c',
 I=b=>ICS(`<g stroke="${G}" stroke-width="1.2" stroke-linecap="butt" stroke-linejoin="miter">${b}</g>`),
 R=(x,y,w,h,f='#fff',c=G)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}" stroke="${c}"/>`,
 F=(x,y,w,h,f)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}" stroke="none"/>`,
 P=(d,c=G,f='none',w=1)=>`<path d="${d}" stroke="${c}" fill="${f}" stroke-width="${w}"/>`,
 win=(x,y,w,h,bar)=>R(x,y,w,h)+F(x-.6,y-.6,w+1.2,3.2,bar),
 book=(x,y)=>R(x,y,9,12)+P(`M${x+2} ${y+3.5}h5M${x+2} ${y+6}h5M${x+2} ${y+8.500}h5`),
 sheet=(x,y,w,h,n)=>R(x,y,w,h)+P(Array.from({length:n},(_,k)=>`M${x+2} ${y+2.500+k*(h-5)/(n-1)}h${w-4}`).join(''));
 return{
  read:I(P('M1.500 4.500v16h9.500l1 1 1-1h9.500v-16',BL,'none',1.6)+P('M3 4c3-1.500 7-1.500 9 0 2-1.500 6-1.500 9 0v15c-3-1-7-1-9 0-2-1-6-1-9 0z',G,'#fff')+P('M12 4v15M5 7h5M5 9.500h5M5 12h5M5 14.500h5M14 14h5M14 16.500h5')+F(14,7,5.500,5,'#e8f0fa')+P('M14 12l2-3 1.500 2 1-1 1 2z','none',BL)+F(17.500,7.500,1.500,1.500,OR)),
  print:I(sheet(4,2,16,20,7)),
  web:I(R(2,3,19,17)+P('M4.500 6.500h6M4.500 9h6M4.500 11.500h6M4.500 14h5M4.500 16.500h5')+R(12.500,5.500,6,6)+`<circle cx="17" cy="17" r="5.500" fill="#fff" stroke="${BL}"/>`+P('M11.500 17h11M17 11.500c-3.500 3-3.500 8 0 11 3.500-3 3.500-8 0-11M12.800 14h8.400M12.800 20h8.400',BL,'none',.9)),
  outline:I(R(2.5,4,19,16)+P('M5.500 8h2M9.500 8h8M9 12h2M13 12h5.500M9 16h2M13 16h5.500')),
  draft:I(R(2.5,4,19,16)+P('M6 8h12M6 12h12M6 16h12')),
  zoom:I(`<circle cx="9.500" cy="9.500" r="7" fill="none" stroke="#808080" stroke-width="2.600"/>`+P('M14.500 14.500l7.500 7.500','#808080','none',3.800)),
  z100:I(P('M4 17.500V1.500h9l4 4v3M13 1.500v4h4',G)+P('M17 2h5v20H4v-4',G,'none',.8).replace('fill="none"','fill="none" stroke-dasharray="1.500 1.500"')+P('M11 10.500h9M16.500 7l4 3.500-4 3.500',BL,'none',2.200)+F(10,15.500,13,8,BL)+'<text x="16.500" y="21.800" font-size="6.500" font-weight="700" text-anchor="middle" fill="#fff" stroke="none" font-family="Arial,sans-serif">100</text>'),
  one:I(sheet(5,2.5,14,19,6)),
  multi:I(sheet(1.500,4,9.500,16,5)+sheet(13,4,9.500,16,5)),
  width:I(sheet(7,4,10,16,5)+P('M5.500 8.500L1 12l4.500 3.500zM18.500 8.500L23 12l-4.500 3.500z','none',BL)),
  neww:I(win(10,2,12,9,G)+win(2,7,13,10,G)+win(10,15,12,8,BL)),
  arr:I(win(4,2,16,9,BL)+win(4,13,16,9,BL)),
  split:I(win(3,3,18,18,BL)+`<path d="M3 12.500h18" stroke="${BL}" stroke-dasharray="1.500 1.500"/>`),
  side:I(P('M2 4h6l3 3v13H2zM13 4h6l3 3v13h-9zM8 4v3h3M19 4v3h3')),
  sync:I(P('M2 4h7l3 3v13H2z')+P('M5 9h4M5 12h4M5 15h4')+R(11,6,4,12)+P('M20 4v16M17.500 7L20 4l2.500 3M17.500 17l2.500 3 2.500-3')),
  reset:I(R(1.500,4,9,16)+R(13.500,4,9,16)+P('M3 12h6M6.500 9.500L9 12l-2.500 2.500M21 12h-6M17.500 9.500L15 12l2.500 2.500')),
  sw:I(win(2,2,9,7,G)+win(13,2,9,7,G)+win(2,13,9,7,G)+win(9,8,11,9,BL)),
  macro:I(win(2,2,17,17,G)+P('M5 8.500h4M11 8.500h5M5 11.500h4M11 11.500h5M5 14.500h4M11 14.500h3')+P('M14.500 12h7a1.500 1.500 0 010 3H20v5a2 2 0 01-2 2h-7a2 2 0 010-4h3.500zM11 18h6',OR,'#fff',1.800))
 };})();
/* ikon tab Kerangka (Outlining) */
const OI=(()=>{const T='#5a9e86',BL='#3f6fb5',G='#666',
 I=b=>ICS(`<g stroke-linecap="butt" stroke-linejoin="miter">${b}</g>`),
 arr=(d,c=T)=>`<path d="${d}" fill="none" stroke="${c}" stroke-width="2.600"/>`,
 tri=d=>`<path d="${d}" fill="${G}" stroke="none"/>`,
 page=c=>`<path d="M5 2.500h10l4 4v15H5zM15 2.500v4h4" fill="#fff" stroke="${c}" stroke-width="1.200"/>`;
 return{
  top:I(arr('M12 5l-7 7 7 7M20 5l-7 7 7 7M6 12h16')),
  pro:I(arr('M11 5l-7 7 7 7M5 12h16')),
  dem:I(arr('M13 5l7 7-7 7M19 12H3')),
  body:I(arr('M4 5l7 7-7 7M12 5l7 7-7 7M18 12H2')),
  up:I(tri('M12 7l7 9H5z')),down:I(tri('M12 17l7-9H5z')),
  exp:I(arr('M4 12h16M12 4v16',BL).replace('2.600','3.600')),
  col:I(arr('M4 12h16',BL).replace('2.600','3.600')),
  show:I(page(G)+`<path d="M8 7h5M8 10h8M8 13h8M8 16h8M8 19h8" stroke="${BL}" stroke-width="1.200"/>`),
  subs:I(page('#8a7f94')+'<path d="M5 12h14M12 5v4M10 7.500l2 2 2-2M12 19v-4M10 16.500l2-2 2 2" fill="none" stroke="#8a7f94" stroke-width="1.200"/>'),
  close:I('<rect x="2" y="2" width="20" height="20" fill="#d9604a" stroke="none"/><path d="M7 7l10 10M17 7L7 17" stroke="#fff" stroke-width="2.800"/>')
 };})();
const OLV=[1,2,3,4,5,6,7,8,9].map(n=>[n,'Tingkat '+n]);
/* kotak centang dan tombol yang belum didukung (abu-abu, posisinya tetap seperti Word) */
const VX=(h,c)=>h.replace('class="b ','class="b '+c+' ');   /* B() hanya memberi label bila modenya persis 'big'/'rw' */
const VCK=(lab,a)=>VX(B('<i class="vbox"></i>',lab,a,'rw'),'vck');
const VNA=(ic,tip,lab,off)=>{const h=lab?B(ic,tip,'vna','big',lab):B(ic,tip,'vna','rw');return off?VX(h,'voff'):h;};
/* ikon tab Tata Letak ala Word 2013 */
const TLI=(()=>{const BL='#2b79c2',I=b=>ICS(`<g stroke="#555" stroke-width="1.2" stroke-linecap="butt" stroke-linejoin="miter">${b}</g>`),
  p=(d,c,w)=>`<path d="${d}" fill="none"${c?` stroke="${c}"`:''}${w?` stroke-width="${w}"`:''}/>`,
  r=(x,y,w,h,c)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#fff"${c?` stroke="${c}"`:''}/>`,
  f=(d,c=BL)=>`<path d="${d}" fill="${c}" stroke="none"/>`,
  t=(x,y,fs,v,c=BL)=>`<text x="${x}" y="${y}" font-size="${fs}" font-weight="700" text-anchor="middle" fill="${c}" stroke="none" font-family="Arial,sans-serif">${v}</text>`,
  ln=y=>p(`M11 ${y}h11`),ind=d=>I(p('M3 4h18M12 9h9M12 14h9M3 20h18')+p(d,BL,2));
return{
  dir:I(p('M3 2v18M7.500 2v18M12 14v6')+p('M1 18l2 3 2-3M5.500 18l2 3 2-3M10 18l2 3 2-3')+t(17,13,15,'A')),
  margin:I(r(4,2,16,20)+p('M7.500 2v20M16.500 2v20M4 5.500h16M4 18.500h16',BL,1)),
  orient:I(r(2.500,3,10,14)+r(8,11,14,10)+p('M15 3.500c3 0 4.500 1.500 4.500 4.500',BL,1.6)+f('M16.800 6.500h5.400l-2.700 3.500z')),
  pgsize:I(r(8,8,13,14)+p('M8 3.500h13M3.500 8v14',BL)+f('M7 3.500l3.500-2.500v5zM22 3.500L18.500 1v5zM3.500 7L1 10.500h5zM3.500 23L1 19.500h5z')),
  cols:I(r(3,2,18,20)+p('M5.500 6h5M5.500 9h5M5.500 12h5M5.500 15h5M5.500 18h5M13.500 6h5M13.500 9h5M13.500 12h5M13.500 15h5M13.500 18h5',BL)),
  brk:I(p('M5 1.500v7h14v-7M5 22.500v-7h14v7')+p('M2 12h20',BL,1.6).replace('fill="none"','fill="none" stroke-dasharray="3 2"')),
  ln:I(t(5,7.500,8,'1','#444')+t(5,15,8,'2','#444')+t(5,22.500,8,'3','#444')+ln(5)+ln(12.500)+ln(20)),
  hyph:I(t(8,10,11,'a-','#444')+t(14,21,12,'bc','#444')),
  indl:ind('M2 11.500h8M6.500 8l3.500 3.500L6.500 15'),
  indr:I(p('M3 4h18M3 9h9M3 14h9M3 20h18')+p('M22 11.500h-8M17.500 8L14 11.500l3.500 3.500',BL,2)),
  spb:I(p('M12 4h10M12 9h10M12 15h10M12 20h10')+p('M6 21V4M2.500 7.500L6 3.500l3.500 4',BL,2)),
  spa:I(p('M12 4h10M12 9h10M12 15h10M12 20h10')+p('M6 3v17M2.500 16.500L6 20.500l3.500-4',BL,2))};})();
Object.assign(DDI,Object.fromEntries(['dir','margin','orient','pgsize','cols','brk','ln','hyph'].map(k=>[k,TLI[k]])));
/* Arah Teks: pilihan, ikon menu, dan contoh teks di dialog. Nilai sama dengan data-tdir kotak teks */
const TDIR=[['0','Horizontal'],['ea','Vertikal'],['90','Putar semua teks 90°'],['270','Putar semua teks 270°'],['ea270','Putar karakter Asia 270°']];
const tdAsia=t=>t.replace(/[文字]/g,c=>`<span class="ea270">${c}</span>`);
const tdIcon=v=>{const tx=(x,y,t,x2='')=>`<text x="${x}" y="${y}" font-size="10" text-anchor="middle" fill="currentColor"${x2}>${t}</text>`,
  two=tr=>`<g${tr}>${tx(20,15,'文字')}${tx(20,26,'ABC')}</g>`,
  body=v==='ea'?`<g style="writing-mode:vertical-rl">${tx(29,17,'文字',' style="writing-mode:vertical-rl"')}${tx(18,17,'ABC',' style="writing-mode:vertical-rl"')}</g><path d="M9 8v19m-3-4 3 4 3-4" fill="none" stroke="#2b79c2" stroke-width="1.6"/>`
    :v==='90'?two(' transform="rotate(90 20 18)"'):v==='270'?two(' transform="rotate(-90 20 18)"')
    :v==='ea270'?['文','字'].map((c,i)=>tx(15+i*10,15,c,` transform="rotate(-90 ${15+i*10} 11.500)"`)).join('')+tx(20,28,'ABC'):two('');
  return `<svg width="40" height="36" viewBox="0 0 40 36" style="flex:none"><rect x=".5" y=".5" width="39" height="35" fill="#fff" stroke="#999"/>${body}</svg>`;};
/* ikon tab Tinjau, meniru pita Review Word 2013 */
const RVI=(()=>{const L='#2b79c2',R='#c8452c',p=(d,c='#666',w=1.4,f='none')=>`<path d="${d}" stroke="${c}" stroke-width="${w}" fill="${f}"/>`,
  t=(x,y,z,x2,c='#444')=>`<text x="${x}" y="${y}" font-size="${z}" fill="${c}" stroke="none" font-family="sans-serif">${x2}</text>`,
  page=p('M5 2h10l4 4v16H5zM15 2v4h4','#666',1.2,'#fff');
  return Object.fromEntries(Object.entries({
  define:p('M4 3h16v18H4z',L,1,L)+p('M7 18h13','#fff')+p('M14.500 10a3.500 3.500 0 1 1-7 0 3.500 3.500 0 0 1 7 0zM13.500 12.500L16.500 15.500','#fff'),
  thes:p('M2 5q5-2 10 1 5-3 10-1v14q-5-2-10 1-5-3-10-1zM12 6v14','#555',1.2,'#fff')+p('M4.500 9h5M4.500 12h5M4.500 15h5M14.500 9h5M14.500 12h5M14.500 15h5',L,1),
  trans:t(1,12,12,'a')+t(8,22,15,'あ')+p('M10 4q8-3 9 6m-3-3 3 3 2-4',L),
  lang:p('M2 9a7 7 0 1 0 14 0 7 7 0 1 0-14 0M2 9h14M9 2q-6 7 0 14 6-7 0-14','#777',1.1)+t(7,23,10,'A字',L),
  ime:p('M3 9h18v11H3zM6 12h1M10 12h1M14 12h1M18 12h0M7 17h10M12 9V4'),
  track:page+p('M8 8h8M8 11h6',L,1)+p('M10 19l1-4 9-9 3 3-9 9z',L,1,'#fff'),
  doc:page+p('M8 9h8M8 13h8M8 17h5',R,1.2),markup:page+p('M2 9h9M2 13h9',L,1.6),pane:page+p('M11 6v16M7 9h2M7 13h2',L,1.4),
  accept:page+p('M7 13l4 4 7-8',L,2.6),reject:page+p('M8 9l9 10M17 9l-9 10',R,2.4),
  prev:page+p('M14 13H3l4-4m-4 4 4 4',L,2),next:page+p('M2 13h11l-4-4m4 4-4 4',L,2),
  compare:p('M3 2h12v15H3z','#666',1.2,'#fff')+p('M9 7h12v15H9z',L,1.2,'#fff')+p('M12 11h6M12 14h6M12 17h6',L,1),
  block:p('M8 7a4 4 0 1 0 8 0 4 4 0 1 0-8 0M4 22q0-10 8-10t8 10','#888',1,'#bbb')+p('M13 17a5 5 0 1 0 10 0 5 5 0 1 0-10 0M14.500 13.500l7 7','#666',1.6,'#fff'),
  lock:page+p('M13 14v-2a3 3 0 0 1 6 0v2','#8a6d1d',1.6)+p('M11 14h10v8H11z','#8a6d1d',1,'#e9c45a')
  }).map(([k,v])=>[k,ICS(v)]));})();
Object.assign(DDI,{rvtrans:RVI.trans,rvlang:RVI.lang});
const RIB={
home:
 G('Papan klip',`<span class="pstbtn">${B(WI.paste,'Tempel','paste','big')}<button class="b" data-a="pastemenu" title="Opsi tempel" aria-label="Opsi tempel">▾</button></span>`+`<div class="rows">${B(WI.cut,'Potong','cut','rw')}${B(WI.copy,'Salin','copy','rw')}${B(WI.painter,'Kuas Format','painter','rw')}</div>`)+
 G('Font'+LCH('fontdlg','Font'),R2F(
  S('font',FONTS,128,'Font')+S('size',SIZES,48,'Ukuran font')+B(WI.grow,'Perbesar font','grow')+B(WI.shrink,'Perkecil font','shrink')+
  S('case',[['','Aa'],['upper','HURUF BESAR'],['lower','huruf kecil'],['title','Kapital Tiap Kata']],50,'Ubah huruf besar/kecil',1)+B(WI.clear,'Hapus semua format','removeFormat')+B(WI.phon,'Panduan Fonetik','phonetic')+B(WI.cbord,'Batas Karakter','cbdr'),
  B(WI.bold,'Tebal (Ctrl+B)','bold')+B(WI.italic,'Miring (Ctrl+I)','italic')+B(WI.underline,'Garis bawah (Ctrl+U)','underline')+B(WI.strike,'Coret','strikeThrough')+
  B(WI.sub,'Subskrip','subscript')+B(WI.sup,'Superskrip','superscript')+B('<b class="tfxi">A</b><i class="ar">▾</i>','Efek teks','txfx','tfxb')+C('hilite','#ffff00','Warna sorot teks',WI.hilite)+C('color','#ff0000','Warna font',WI.fcolor)+B(WI.cshade,'Pengarsiran Karakter','cshd')+B(WI.encl,'Karakter Terlampir','enclose')))+
 G('Paragraf'+LCH('pardlg','Paragraf'),R2(
  `<span class="lsb">${B(WI.ul,'Poin','insertUnorderedList')+B(XI.dn,'Pustaka poin','lsul','lsa')}</span><span class="lsb">${B(WI.ol,'Penomoran','insertOrderedList')+B(XI.dn,'Pustaka penomoran','lsol','lsa')}</span><span class="lsb">${B(WI.ml,'Daftar bertingkat','lsml')+B(XI.dn,'Pustaka daftar bertingkat','lsml','lsa')}</span>`+B(WI.outd,'Kurangi indentasi','outdent')+B(WI.ind,'Tambah indentasi','indent')+B(XI.asian,'Tata letak Asia','asian')+B(XI.sort,'Urutkan','psort')+B(WI.marks,'Tampilkan/sembunyikan ¶','marks'),
  B(AL('L'),'Rata kiri (Ctrl+L)','justifyLeft')+B(AL('C'),'Tengah (Ctrl+E)','justifyCenter')+B(AL('R'),'Rata kanan (Ctrl+R)','justifyRight')+B(AL('J'),'Rata kiri-kanan (Ctrl+J)','justifyFull')+
  B(XI.dist,'Rata terdistribusi','pdist')+B(XI.lsp+XI.dn,'Spasi baris dan paragraf','lsp')+B(PIC.shade(),'Pengarsiran','pshade')+B(PIC.bord(),'Garis tepi','pbord')))+
 G('Gaya',`<div class="gal">${STY.map((s,i)=>s[3]?'':styBtn(s,`data-a="style:${i}"`)).join('')}</div>`+`<div class="galnav">${[['stynav:-1','Gaya sebelumnya',XI.up],['stynav:1','<span>Gaya paragraf<br>berikutnya</span>',XI.dn],['stymore','Semua gaya, buat gaya, hapus format',XI.more]].map(([a,t,i])=>`<button class="b" data-a="${a}" title="${t}" aria-label="${t}">${i}</button>`).join('')}</div>`)+
 G('Penyuntingan',`<div class="rows">${B(WI.find,'Cari','find','rw')}${B(WI.repl,'Ganti','replace','rw')}${B(WI.sall,'Pilih semua','selectAll','rw')}</div>`),
insert:
 G('Halaman',B(IN.cover,'Halaman sampul','cover','big','Halaman<br>Sampul ▾')+B(IN.blank,'Halaman kosong','blankpage','big','Halaman<br>Kosong')+B(IN.brk,'Pemisah halaman','pagebreak','big','Pemisah<br>Halaman'))+
 G('Tabel',B(IN.table,'Tabel','table','big','Tabel<br>▾'))+
 G('Ilustrasi',B(IN.pic,'Gambar','image','big')+B(IN.shapes,'Bentuk','shapes','big','Bentuk<br>▾')+B(IN.smart,'SmartArt','smartart','big')+B(IN.chart,'Bagan','chart','big'))+
 G('Media',B(IN.video,'Tautan video online','video','big','Video<br>Online'))+
 G('Tautan',B(IN.link,'Hyperlink','link','big')+B(IN.book,'Penanda','bookmark','big','Penanda')+B(IN.xref,'Referensi silang','xref','big','Referensi<br>Silang'))+
 G('Komentar',B(CMI.add,'Komentar','comment','big'))+
 G('Header & Footer',B(INDD.hdrs,'Header','hdrm','big','Header<br>▾')+B(INDD.ftrs,'Footer','ftrm','big','Footer<br>▾')+B(INDD.pnum,'Nomor halaman','pnm','big','Nomor<br>Halaman ▾'))+
 G('Teks',B(IN.tbox,'Kotak teks','textbox','big','Kotak<br>Teks ▾')+B(IN.quick,'Bagian cepat','quick','big','Bagian<br>Cepat ▾')+B(IN.wart,'WordArt','wordart','big','WordArt<br>▾')+B(IN.drop,'Drop cap','dropcap','big','Drop<br>Cap ▾')+
  `<div class="rows">${B(IN.sign,'Baris tanda tangan','signline','rw','Tanda Tangan ▾')}${B(IN.date,'Tanggal & waktu','date','rw','Tanggal & Waktu')}${B(IN.obj,'Objek','object','rw','Objek ▾')}</div>`)+
 G('Simbol',B(DDI.eqg,'Persamaan','eqg','big','Persamaan<br>▾')+B(DDI.sym,'Simbol','sym','big','Simbol<br>▾')+B(IN.num,'Nomor','number','big')),
design:
 G('Pemformatan dokumen',
  B(DSI.thm,'Tema','dm:thm','big','Tema<br>▾')+
  `<div class="ssgal">${ssCards(ssCard)}</div><div class="galnav">${[['ssnav:-1','Gaya sebelumnya',XI.up],['ssnav:1','<span>Gaya paragraf<br>berikutnya</span>',XI.dn],['dm:style','Semua gaya dokumen',XI.more]].map(([a,t,i])=>`<button class="b" data-a="${a}" title="${t}" aria-label="${t}">${i}</button>`).join('')}</div>`+
  B(DSI.hcol,'Warna','dm:col','big','Warna<br>▾')+B(DSI.fpair,'Font','dm:font','big','Font<br>▾')+
  `<div class="rows">${B(DSI.pspace,'Spasi paragraf','dm:ps','rw','Spasi Paragraf ▾')}${B(DSI.fx,'Efek','dm:fx','rw','Efek ▾')}${B(SETDEF,'Atur sebagai default','setdef','rw','Atur sebagai Default')}</div>`)+
 G('Latar halaman',
  B(DSI.wmk,'Watermark','dm:wm','big','Watermark<br>▾')+B(DSI.pagecolor,'Warna halaman','dm:pc','big','Warna<br>Halaman ▾')+
  B(DSI.pborders,'Batas halaman','pborders','big','Batas<br>Halaman')+
  '<span hidden><select data-s="bsty"><option value=""></option><option value="solid">Garis</option><option value="double">Ganda</option><option value="dashed">Putus-putus</option><option value="groove">Alur</option></select><input type="hidden" data-s="bw" value="1"><input type="color" data-s="bcol" value="#2b579a"></span>'),
layout:
 G('Penataan Halaman'+LCH('pgdlg','Penataan Halaman'),
  B(TLI.dir,'Arah teks','tdmenu','big','Arah<br>Teks ▾')+
  S('margin',[['normal','Margin: Normal'],['narrow','Margin: Sempit'],['moderate','Margin: Sedang'],['wide','Margin: Lebar'],['mirror','Margin: Cermin'],['office','Margin: Office 2003'],['last','Margin: Kustom terakhir'],['custom','Margin Khusus…']],120,'Margin',0,'Margin','big')+
  S('orient',[['p','Tegak'],['l','Mendatar']],80,'Orientasi',0,'Orientasi','big')+
  S('pgsize',[...Object.keys(PGN).map(k=>[k,PGN[k]]),['custom','Khusus']],70,'Ukuran kertas',0,'Ukuran','big')+
  S('cols',[['1','Satu'],['2','Dua'],['3','Tiga'],['left','Kiri'],['right','Kanan']],90,'Kolom',0,'Kolom','big')+
  `<div class="rows">${
   S('brk',[['','Pemisah…'],['p','Halaman'],['c','Kolom'],['w','Bungkus Teks'],['nextPage','Halaman Berikutnya'],['continuous','Berkesinambungan'],['evenPage','Halaman Genap'],['oddPage','Halaman Ganjil']],90,'Pemisah',1,'Pemisah')+
   S('ln',[['','Tidak Ada'],['1','Berkesinambungan'],['page','Mulai Ulang Tiap Halaman'],['sect','Mulai Ulang Tiap Section']],130,'Nomor baris',0,'Nomor Baris')+
   S('hyph',[['','Tanpa tanda hubung'],['1','Hubung otomatis']],120,'Pemenggalan kata',0,'Pemenggalan')}</div>`)+
 G('Paragraf'+LCH('pardlg','Paragraf'),
  `<div class="rows pcol"><b>Indentasi</b>${PN('indl',0,'Indentasi kiri (cm)',.5,TLI.indl,'Kiri:')}${PN('indr',0,'Indentasi kanan (cm)',.5,TLI.indr,'Kanan:')}</div>`+
  `<div class="rows pcol"><b>Spasi</b>${PN('spb',0,'Spasi sebelum (pt)',6,TLI.spb,'Sebelum:',0)}${PN('spa',8,'Spasi sesudah (pt)',6,TLI.spa,'Sesudah:',0)}</div>`)+
 ARR(),
ref:
 G('Daftar isi',B(RI.toc,'Daftar isi','tocmenu','big','Daftar<br>Isi ▾')+`<div class="rows rf">${S('addtxt',[['p','Jangan Tampilkan di Daftar Isi'],['h1','Level 1'],['h2','Level 2'],['h3','Level 3']],96,'Tambah Teks',1,'Tambah Teks')}${B(RI.upd,'Perbarui Tabel','tocup','rw')}</div>`)+
 G('Catatan kaki'+LCH('fndlg','Catatan kaki dan catatan akhir'),B(RI.fn,'Sisipkan catatan kaki','footnote','big','Sisipkan<br>Catatan Kaki')+`<div class="rows rf">${B(RI.en,'Sisipkan catatan akhir','endnote','rw','Sisipkan Catatan Akhir')}${B(RI.nextfn,'Catatan kaki berikutnya','nextfn','rw','Catatan Berikutnya ▾')}${B(RI.notes,'Tampilkan catatan','shownotes','rw','Tampilkan Catatan')}</div>`)+
 G('Kutipan & Daftar Pustaka',B(RI.cite,'Sisipkan kutipan','cite','big','Sisipkan<br>Kutipan')+`<div class="rows rf">${B(RI.src,'Kelola sumber','sources','rw','Kelola Sumber')}<div class="row" style="height:22px"><em class="ri" title="Gaya sitasi">${RI.style}</em><span class="nlt">Gaya:</span>${S('cstyle',CSTY.map(x=>x[0]),70,'Gaya sitasi')}</div>${B(RI.bib,'Daftar pustaka','bib','rw','Daftar Pustaka')}</div>`)+
 G('Keterangan',B(RI.cap,'Sisipkan keterangan','caption','big','Sisipkan<br>Keterangan')+`<div class="rows rf">${B(RI.tof,'Sisipkan tabel gambar','tof','rw','Tabel Gambar')}${B(RI.upd,'Perbarui tabel','capup','rw','Perbarui Tabel')}${B(RI.xref,'Referensi silang','xref','rw','Referensi Silang')}</div>`)+
 G('Indeks',B(RI.mark,'Tandai entri','markxe','big','Tandai<br>Entri')+`<div class="rows rf">${B(RI.idx,'Sisipkan indeks','idx','rw','Sisipkan Indeks')}${B(RI.upd,'Perbarui indeks','idxup','rw','Perbarui Indeks')}</div>`)+
 G('Daftar kutipan hukum',B(RI.markta,'Tandai kutipan','markta','big','Tandai<br>Kutipan')+`<div class="rows rf">${B(RI.toa,'Sisipkan daftar kutipan','toa','rw','Sisipkan Daftar')}${B(RI.upd,'Perbarui tabel','toaup','rw','Perbarui Tabel')}</div>`),

review:
 G('Pemeriksaan',B(WI.spell,'Ejaan','spell','big')+B(RVI.define,'Definisi kata','rvdefine','big','Definisi')+B(RVI.thes,'Tesaurus','rvthes','big','Tesaurus')+B(WI.wc,'Hitung kata','wordcount','big','Hitung<br>Kata'))+
 G('Bahasa',S('rvtrans',[['','Terjemahkan…'],['id','Ke Indonesia'],['en','Ke Inggris'],['ar','Ke Arab'],['ja','Ke Jepang']],90,'Terjemahkan',1,'Terjemahkan','big')+
  S('rvlang',[['','Bahasa…'],['id','Indonesia'],['en-US','Inggris (AS)'],['en-GB','Inggris (Inggris)'],['ar','Arab'],['ja','Jepang']],80,'Bahasa pemeriksaan',1,'Bahasa','big')+
  `<div class="rows rf">${VNA(RVI.ime,'Perbarui Kamus IME','',1)}</div>`)+
 G('Komentar',B(CMI.add,'Komentar baru','comment','big','Komentar<br>Baru')+B(CMI.del,'Hapus komentar','cmdel','big','Hapus ▾')+B(CMI.prev,'Komentar sebelumnya','cmprev','big','Sebelum-<br>nya')+B(CMI.next,'Komentar berikutnya','cmnext','big','Beri-<br>kutnya')+B(CMI.show,'Tampilkan atau sembunyikan komentar','cmshow','big','Tampilkan<br>Komentar'))+
 G('Pelacakan',VNA(RVI.track,'Lacak Perubahan','Lacak<br>Perubahan ▾',1)+`<div class="rows rf">${VNA(RVI.doc,'Markup Sederhana ▾','',1)}${VNA(RVI.markup,'Tampilkan Markup ▾','',1)}${VNA(RVI.pane,'Panel Peninjauan ▾','',1)}</div>`)+
 G('Perubahan',VNA(RVI.accept,'Terima','Terima<br>▾',1)+VNA(RVI.reject,'Tolak','Tolak<br>▾',1)+`<div class="rows rf">${VNA(RVI.prev,'Sebelumnya','',1)}${VNA(RVI.next,'Berikutnya','',1)}</div>`)+
 G('Bandingkan',VNA(RVI.compare,'Bandingkan','Bandingkan<br>▾',1))+
 G('Proteksi',VNA(RVI.block,'Blokir Penulis','Blokir<br>Penulis ▾',1)+B(RVI.lock,'Batasi pengeditan (mode baca)','read','big','Batasi<br>Pengeditan')),
outl:
 G('Alat Kerangka',`<div class="rows otl"><div class="row">${B(OI.top,'Naikkan ke Judul 1','otop')}${B(OI.pro,'Naikkan tingkat','opro')}${S('oll',[...OLV,[10,'Teks Isi']],104,'Tingkat kerangka')}${B(OI.dem,'Turunkan tingkat','odem')}${B(OI.body,'Turunkan ke Teks Isi','obody')}</div><div class="row">${B(OI.up,'Pindah ke atas','oup')}${B(OI.down,'Pindah ke bawah','odown')}${B(OI.exp,'Perluas','oexp')}${B(OI.col,'Ciutkan','ocol')}</div></div>`+
  `<div class="rows osh"><div class="row"><span>Tampilkan Tingkat:</span>${S('oshow',[...OLV,[0,'Semua Tingkat']],104,'Tampilkan tingkat')}</div>${VCK('Tampilkan Format Teks','ofmt')}${VCK('Tampilkan Baris Pertama Saja','ofirst')}</div>`)+
 G('Dokumen Master',VNA(OI.show,'Tampilkan Dokumen','Tampilkan<br>Dokumen')+VNA(OI.subs,'Ciutkan Subdokumen','Ciutkan<br>Subdokumen',1))+
 G('Tutup',B(OI.close,'Tutup tampilan kerangka','oclose','big','Tutup Tampilan<br>Kerangka')),
view:
 G('Tampilan',B(VI.read,'Mode baca','read','big','Mode<br>Baca')+VX(B(VI.print,'Tata letak cetak','vw:print','big','Tata Letak<br>Cetak'),'on')+B(VI.web,'Tata letak web','vw:web','big','Tata Letak<br>Web')+
  `<div class="rows">${B(VI.outline,'Kerangka','vw:outline','rw')}${B(VI.draft,'Draf','vw:draft','rw')}</div>`)+
 G('Perlihatkan',`<div class="rows">${VCK('Penggaris','ruler')}${VCK('Garis Kisi','vgrid')}${VCK('Panel Navigasi','vnav')}</div>`)+
 G('Zoom',B(VI.zoom,'Zoom','zoomdlg','big')+B(VI.z100,'100%','zoom:100','big')+
  `<div class="rows">${B(VI.one,'Satu halaman','zoom:page','rw','Satu Halaman')}${VNA(VI.multi,'Beberapa Halaman')}${B(VI.width,'Lebar halaman','zoom:fit','rw','Lebar Halaman')}</div>`)+
 G('Jendela',VNA(VI.neww,'Jendela Baru','Jendela<br>Baru')+VNA(VI.arr,'Susun Semua','Susun<br>Semua')+B(VI.split,'Pisahkan','vsplit','big')+
  `<div class="rows">${VNA(VI.side,'Tampilkan Berdampingan','',1)}${VNA(VI.sync,'Gulir Sinkron','',1)}${VNA(VI.reset,'Atur Ulang Posisi Jendela','',1)}</div>`+B(VI.sw,'Pindah Jendela','winsw','big','Pindah<br>Jendela ▾'))+
 G('Makro',B(VI.macro,'Makro','macros','big','Makro<br>▾'))
};

/* tab Hapus Latar Belakang: hanya tampil selama modenya aktif */
{const pena='<path d="M13 21l1.2-4.2 6-6 3 3-6 6z" fill="#8a8a8a" stroke="#fff" stroke-width=".8"/>',
  bulat=(c,d)=>`<circle cx="10.5" cy="10.5" r="9" fill="${c}" stroke="none"/><path d="${d}" stroke="#fff" stroke-width="3.2" stroke-linecap="butt"/>`,plus='M5.500 10.500h10M10.500 5.500v10';
 RIB.bgr=
  G('Perbaiki',B(ICS(bulat('#5fa384',plus)+pena),'Tandai area yang dipertahankan','bgrkeep','big','Tandai Area<br>Dipertahankan')+
   B(ICS(bulat('#d9603f','M5.500 10.500h10')+pena),'Tandai area yang dihapus','bgrremove','big','Tandai Area<br>Dihapus')+
   B(ICS(bulat('#8a8a8a',plus)+'<path d="M13 13l9 9M22 13l-9 9" stroke="#d9603f" stroke-width="2.6"/>'),'Hapus tanda','bgrdel','big','Hapus<br>Tanda'))+
  G('Tutup',B(ICS('<path d="M6 6h12l-1.5 16h-9zM4 6h16M9 6V3h6v3" fill="#fff" stroke="#777" stroke-width="1.4"/><path d="M9.500 13l2.500-3 2.500 3M15 14.500l-1.500 3h-3M9.500 17.500L9 14.500" stroke="#5fa384" stroke-width="1.3"/>'),'Buang semua perubahan','bgrdiscard','big','Buang Semua<br>Perubahan')+
   B(ICS('<path d="M3 13l6 6L21 5" stroke="#5fa384" stroke-width="3.6" stroke-linecap="butt"/>'),'Simpan perubahan','bgrok','big','Simpan<br>Perubahan'));}

/* ===== Ribbon kontekstual: muncul saat tabel / gambar / garis dipilih ===== */
/* tab Alat (mode baca): ikon + label, gaya sama dengan pita lain */
const RT={
 prev:ICS('<path d="M6 5v14M19 5l-9 7 9 7z"/>'),
 next:ICS('<path d="M18 5v14M5 5l9 7-9 7z"/>'),
 play:ICS('<path d="M3 9v6h4l5 4V5L7 9zM15.5 9a4 4 0 010 6M18 6.5a8 8 0 010 11"/>'),
 pause:ICS('<path d="M8 5v14M16 5v14" stroke-width="3"/>'),
 stop:ICS('<rect x="6" y="6" width="12" height="12" rx="1.5"/>'),
 speed:ICS('<path d="M4 18a9 9 0 1116 0"/><path d="M12 14l4-5"/><circle cx="12" cy="14" r="1.6"/>'),
 zin:ICS('<circle cx="10" cy="10" r="6"/><path d="M14.5 14.5l6 6M7 10h6M10 7v6"/>'),
 zout:ICS('<circle cx="10" cy="10" r="6"/><path d="M14.5 14.5l6 6M7 10h6"/>'),
 light:ICS('<circle cx="12" cy="12" r="4"/><path d="M12 2v3M12 19v3M2 12h3M19 12h3M5 5l2 2M17 17l2 2M19 5l-2 2M7 17l-2 2"/>'),
 sepia:ICS('<rect x="5" y="3" width="14" height="18" rx="1.5" fill="#f1e2c3"/><path d="M8 8h8M8 12h8M8 16h5"/>'),
 dark:ICS('<path d="M20 14.5A8.5 8.5 0 019.5 4a8.5 8.5 0 1010.5 10.5z"/>'),
 count:ICS('<path d="M9 4L7 20M17 4l-2 16M4 9h17M3 15h17"/>'),
 edit:ICS('<path d="M4 20l1-4L16 5l3 3L8 19zM14 7l3 3"/>')
};
const rtools=()=>{const b=(ic,a,lab)=>B(ic,lab,a,'big');return(
 G('Bacakan',b(RT.prev,'tprev','Sebelum')+b(RT.play,'tplay','Bacakan')+b(RT.stop,'tstop','Stop')+b(RT.next,'tnext','Berikut')+b(RT.speed,'tspeed','1×'))+
 G('Tampilan',b(RT.zout,'zoomd:-10','Perkecil')+b(RT.zin,'zoomd:10','Perbesar')+b(RT.light,'rtheme:','Terang')+b(RT.sepia,'rtheme:sepia','Sepia')+b(RT.dark,'rtheme:dark','Gelap'))+
 G('Lainnya',b(WI.find,'find','Cari')+b(RT.count,'wordcount','Hitung<br>Kata')+b(RT.edit,'edit','Kembali<br>Edit')));};
/* Galeri gaya tabel: kategori (p=polos, g=kisi, l=daftar) . varian 0-6 . warna 0-6 */
function tsCell(k,v,n,r,c,R,C,o){
  const M=['#000000','#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'][n],L=['#cccccc','#deeaf6','#fbe4d5','#ededed','#fff2cc','#d9e2f3','#e2efd9'][n];
  const hd=o.hdr&&r===0,fc=o.fc&&c===0,odd=o.band&&(r-(o.hdr?1:0))%2===0&&!hd,x={t:'',b:'',l:'',r:'',bg:'',fg:'',bold:hd||fc};
  const ln='1px solid '+(k==='p'?(v===0?'#000000':'#bfbfbf'):M),all=()=>{x.t=x.b=x.l=x.r=ln;},hz=()=>{x.t=x.b=ln;},box=()=>{if(r===0)x.t=ln;if(r===R-1)x.b=ln;if(c===0)x.l=ln;if(c===C-1)x.r=ln;};
  if(k==='p'){
    if(v<3){all();if(v===2&&odd)x.bg='#f2f2f2';}
    else if(v===3)hz();
    else{if(odd)x.bg='#f2f2f2';if(hd)x.b=ln;if(v!==5&&fc)x.r=ln;if(v===4)x.bold=hd;}
  }else if(k==='g'){
    if(v!==2&&v!==6)all();else{if(!hd&&!fc)all();}
    if(v===1||v===2){if(odd)x.bg=L;if(hd)x.b='2px solid '+M;}
    else if(v===3){if(odd)x.bg=L;if(hd){x.bg=M;x.fg='#ffffff';}}
    else if(v===4){x.bg=odd?L:'';if(hd||fc){x.bg=M;x.fg='#ffffff';}}
    else if(v>=5){if(odd)x.bg=L;}
    else if(hd)x.b='2px solid '+M;
  }else{
    if(v===0){if(odd)x.bg=L;}
    else if(v===1){hz();if(odd)x.bg=L;}
    else if(v===2){box();x.b=ln;if(hd){x.bg=M;x.fg='#ffffff';}}
    else if(v===3){box();x.b=ln;if(odd)x.bg=L;if(hd){x.bg=M;x.fg='#ffffff';}}
    else if(v===4){x.bg=M;x.fg='#ffffff';if(hd)x.b='2px solid #ffffff';if(fc)x.r='1px solid #ffffff';}
    else{if(odd)x.bg=L;if(hd)x.b=ln;if(v===5){if(r===0)x.t=ln;if(r===R-1)x.b=ln;}else if(fc)x.r=ln;}
  }
  return x;
}
function tsThumb(k,v,n){
  let h='';for(let r=0;r<5;r++)for(let c=0;c<5;c++){const x=tsCell(k,v,n,r,c,5,5,{hdr:1,fc:1,band:1}),X=c*12+1,Y=r*8+1;
    if(x.bg)h+=`<rect x="${X}" y="${Y}" width="12" height="8" fill="${x.bg}"/>`;
    h+=`<path d="M${X+3} ${Y+4}h6" stroke="${x.fg||'#222'}"/>`;
    for(const[d,path]of[['t',`M${X} ${Y}h12`],['b',`M${X} ${Y+8}h12`],['l',`M${X} ${Y}v8`],['r',`M${X+12} ${Y}v8`]])if(x[d])h+=`<path d="${path}" stroke="${x[d].split(' ')[2]}"/>`;}
  return `<button data-a="tgal:${k}.${v}.${n}" style="padding:2px;margin:1px;min-width:0;border:1px solid #ddd;background:#fff;flex:1 1 0"><svg style="display:block;width:100%;max-width:50px;height:auto;margin:auto" viewBox="0 0 62 42" fill="none">${h}</svg></button>`;
}
const TSROWS=[[0,1,2,3,4,5,6].map(v=>['p',v,0]),...['g','l'].flatMap(k=>[0,1,2,3,4,5,6].map(v=>[0,1,2,3,4,5,6].map(n=>[k,v,n])))];
const tsRow=i=>TSROWS[i].map(x=>tsThumb(...x).replace('flex:1 1 0','flex:0 0 56px')).join('');
const tsInline=()=>{const btn=(a,tip,ic)=>`<button class="b" data-a="${a}" title="${tip}" style="height:19px!important;min-height:0;width:24px;min-width:0;margin:0;padding:0;border:1px solid #c6c6c6;font-size:9px;line-height:1">${ic}</button>`;
  return `<div class="tgin" style="display:flex;align-items:center;background:#fff;border:1px solid #c6c6c6"><span class="tgr" style="display:flex">${tsRow(0)}</span><span style="display:flex;flex-direction:column">${btn('tgrow:-1','Baris sebelumnya',XI.up)}${btn('tgrow:1','Baris berikutnya',XI.dn)}${btn('tgmore','Semua gaya tabel',XI.more)}</span></div>`;};
const PICI=x=>ICS('<rect x="3" y="4" width="18" height="16" fill="#cfe2f3" stroke="#555"/><path d="M4 19l5-7 4 5 3-3 4 5z" fill="#6aa58a" stroke="none"/>'+x);
/* 28 gaya gambar, urutan seperti Word: [nama, css] */
const SH='box-shadow:2px 3px 6px #0007',RF='-webkit-box-reflect:below 1px linear-gradient(transparent 65%,#0006)',PV=d=>`transform:perspective(300px) ${d}`,SOFT='-webkit-mask-image:linear-gradient(90deg,transparent,#000 12%,#000 88%,transparent),linear-gradient(transparent,#000 12%,#000 88%,transparent);-webkit-mask-composite:source-in';
const PST=[
 ['Bingkai sederhana, putih','border:4px solid #fff;box-shadow:0 0 5px #0008'],['Bingkai matte bevel, putih','border:3px solid #fff;outline:1px solid #aaa;box-shadow:0 0 4px #0004'],
 ['Bingkai logam','border:5px solid #ccc;outline:1px solid #999;'+SH],['Persegi berbayang',SH],['Persegi membulat, pantulan','border-radius:8%;'+RF],['Persegi tepi lembut',SOFT],
 ['Bingkai ganda, hitam','border:6px double #000'],['Matte tebal, hitam','border:6px solid #000'],['Bingkai sederhana, hitam','border:2px solid #000;'+SH],
 ['Oval bevel, hitam','border-radius:50%;border:2px solid #000;box-shadow:0 8px 6px -3px #0006'],['Bingkai majemuk, hitam','border:5px double #000;outline:1px solid #000'],['Bingkai sedang, hitam','border:3px solid #000;'+SH],
 ['Persegi bayangan tengah','box-shadow:0 0 9px 2px #0007'],['Sudut diagonal membulat, putih','border:3px solid #fff;border-radius:22% 0;'+SH],['Sudut diagonal terpotong, putih','border:3px solid #fff;clip-path:polygon(18% 0,100% 0,100% 82%,82% 100%,0 100%,0 18%)'],
 ['Bingkai sedang, putih','border:3px solid #fff;'+SH],['Diputar, putih','border:4px solid #fff;rotate:-6deg;'+SH],['Bayangan perspektif, putih','border:3px solid #fff;box-shadow:-9px 8px 7px -5px #0006'],
 ['Perspektif santai, putih','border:3px solid #fff;'+SH+';'+PV('rotateX(25deg)')],['Oval tepi lembut','border-radius:50%;-webkit-mask-image:radial-gradient(closest-side,#000 65%,transparent)'],['Persegi bevel','border-radius:12%;box-shadow:inset 0 0 6px 2px #fff8'],
 ['Perspektif bevel','border-radius:12%;'+SH+';'+PV('rotateY(-18deg)')],['Perspektif pantulan, kanan',PV('rotateY(-28deg)')+';'+RF],['Perspektif bevel kiri, putih','border:3px solid #fff;'+SH+';'+PV('rotateY(28deg)')],
 ['Bevel pantulan, hitam','border:3px solid #555;border-radius:9%;'+RF],['Bevel pantulan, putih','border:3px solid #fff;border-radius:12%;outline:1px solid #bbb;'+RF],['Persegi membulat logam','border:4px solid #bbb;border-radius:18%;'+SH],['Oval logam','border:4px solid #bbb;border-radius:50%;'+SH]];
const PSP2=['border','outline','box-shadow','border-radius','-webkit-box-reflect','clip-path','-webkit-mask-image','-webkit-mask-composite','rotate','transform'];
const PTHUMB='<svg viewBox="0 0 30 24" preserveAspectRatio="none"><rect width="30" height="24" fill="#4f81bd"/><path d="M5 13a4 4 0 0 1 4-4 6 6 0 0 1 11-1 4 4 0 0 1 4 6H7z" fill="#fff"/><path d="M0 20l8-6 6 4 7-5 9 6v5H0z" fill="#76a797"/><path d="M0 21h30v3H0z" fill="#fff"/></svg>';
const pstBtn=([n,st],i)=>`<button class="b pst" data-a="pstyle:${i}" title="${n}"><span style="${st}">${PTHUMB}</span></button>`;
const CTX=[['tbl','DESAIN'],['tbll','LAYOUT'],['pic','FORMAT GAMBAR'],['hr','FORMAT GARIS'],['shp','FORMAT'],['cdes','DESAIN BAGAN'],['cfmt','FORMAT BAGAN']];
Object.assign(DDI,{
 tsty:ICS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/><rect x="3.5" y="5" width="17" height="4.5" fill="#4472c4"/><path d="M3.5 9.5h17M3.5 14.2h17M9.2 5v14M14.8 5v14"/>'),
 tcal:ICS('<rect x="3.5" y="4.5" width="17" height="15" fill="#fff"/><path d="M7 9h10M9 12h6M7 15h10" stroke="'+WB+'"/>'),
 tbd:ICS('<rect x="4.5" y="4.5" width="15" height="15" stroke-dasharray="2 2"/><path d="M4.5 4.5h15" stroke="'+WB+'" stroke-width="2.4"/>'),
 tbs:ICS('<path d="M3.5 7h17"/><path d="M3.5 12h17" stroke-dasharray="3 2"/><path d="M3.5 17h17" stroke-dasharray="1 2.4"/>'),
 tfit:ICS('<rect x="4.5" y="6" width="15" height="12" fill="#fff"/><path d="M2.5 12h4M17.5 12h4M4.5 12l2-1.6M4.5 12l2 1.6M19.5 12l-2-1.6M19.5 12l-2 1.6" stroke="'+WB+'"/>')
});
window.WordMoreIc=XI.colors;
const CXI={
 above:ICS('<rect x="4" y="10" width="16" height="9" fill="#fff"/><path d="M4 14.5h16M10 10v9M15 10v9"/><path d="M12 3.5v4.5M9.8 5.7L12 3.5l2.2 2.2" stroke="'+WB+'"/>'),
 below:ICS('<rect x="4" y="5" width="16" height="9" fill="#fff"/><path d="M4 9.5h16M10 5v9M15 5v9"/><path d="M12 20.5V16M9.8 18.3L12 20.5l2.2-2.2" stroke="'+WB+'"/>'),
 left:ICS('<rect x="10" y="4" width="10" height="16" fill="#fff"/><path d="M15 4v16M10 9.3h10M10 14.7h10"/><path d="M3.5 12H8M5.7 9.8L3.5 12l2.2 2.2" stroke="'+WB+'"/>'),
 right:ICS('<rect x="4" y="4" width="10" height="16" fill="#fff"/><path d="M9 4v16M4 9.3h10M4 14.7h10"/><path d="M20.5 12H16M18.3 9.8l2.2 2.2-2.2 2.2" stroke="'+WB+'"/>'),
 drow:ICS('<rect x="4" y="5" width="16" height="14" fill="#fff"/><path d="M4 9.7h16M4 14.3h16M10 5v14M15 5v14"/><path d="M4 9.7h16v4.6H4z" fill="#f4b6b6" stroke="#c0392b"/>'),
 dcol:ICS('<rect x="4" y="5" width="16" height="14" fill="#fff"/><path d="M4 9.7h16M4 14.3h16M9.3 5v14M14.7 5v14"/><path d="M9.3 5h5.4v14H9.3z" fill="#f4b6b6" stroke="#c0392b"/>'),
 dtbl:ICS('<rect x="4" y="5" width="16" height="14" fill="#f4b6b6" stroke="#c0392b"/><path d="M4 9.7h16M4 14.3h16M9.3 5v14M14.7 5v14" stroke="#c0392b"/><path d="M8 8l8 8M16 8l-8 8" stroke="#7a1f14" stroke-width="2"/>'),
 merge:ICS('<rect x="3.5" y="6" width="17" height="12" fill="#fff"/><path d="M12 6v3M12 15v3" stroke-dasharray="1.6 1.6"/><path d="M7 12h10M7 12l2.2-2M7 12l2.2 2M17 12l-2.2-2M17 12l-2.2 2" stroke="'+WB+'"/>'),
 split:ICS('<rect x="3.5" y="6" width="17" height="12" fill="#fff"/><path d="M12 6v12"/><path d="M4.5 12h5M4.5 12l2-1.8M4.5 12l2 1.8M19.5 12h-5M19.5 12l-2-1.8M19.5 12l-2 1.8" stroke="'+WB+'"/>'),
 drows:ICS('<rect x="4" y="3.5" width="16" height="17" fill="#fff"/><path d="M4 9.2h16M4 14.8h16" stroke="'+WB+'"/>'),
 dcols:ICS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/><path d="M9.2 5v14M14.8 5v14" stroke="'+WB+'"/>'),
 up:ICS('<path d="M12 19V6M6.5 11.5L12 6l5.5 5.5" stroke="'+WB+'" stroke-width="2"/><path d="M5 20h14"/>'),
 down:ICS('<path d="M12 5v13M6.5 12.5L12 18l5.5-5.5" stroke="'+WB+'" stroke-width="2"/><path d="M5 4h14"/>'),
 lock:ICS('<rect x="5.5" y="11" width="13" height="9" rx="1.2" fill="#fff"/><path d="M8.5 11V8a3.5 3.5 0 0 1 7 0v3"/>'),
 reset:ICS('<path d="M5 12a7 7 0 1 0 2.2-5.1M5 4.5v4h4" stroke="'+WB+'"/>'),
 fitw:ICS('<rect x="7" y="6" width="10" height="12" fill="#fff"/><path d="M2.5 12H6M21.5 12H18M2.5 12l2-1.6M2.5 12l2 1.6M21.5 12l-2-1.6M21.5 12l-2 1.6" stroke="'+WB+'"/>'),
 shadow:ICS('<rect x="4.5" y="4.5" width="11" height="11" fill="#fff"/><path d="M17.5 7.5v10h-10M19.5 9.5v10h-10" stroke="#999"/>'),
 alt:ICS('<rect x="3.5" y="4.5" width="17" height="15" rx="1" fill="#fff"/><path d="M7 15l2.2-6 2.2 6M7.8 13h2.8M14 9v6M14 9.5h2.4a1.6 1.6 0 0 1 0 3.2H14" stroke="'+WB+'"/>'),
 del:ICS('<path d="M5.5 7h13M10 7V4.5h4V7M7 7l.8 12.5h8.4L17 7M10.5 10.5v6M13.5 10.5v6"/>'),
 hdr:ICS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/><rect x="3.5" y="5" width="17" height="4.7" fill="#bcd0ec"/><path d="M3.5 9.7h17M3.5 14.3h17M9.2 5v14M14.8 5v14"/>'),
 band:ICS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/><path d="M3.5 9.7h17v4.6h-17z" fill="#d9e2f3"/><path d="M3.5 9.7h17M3.5 14.3h17"/>'),
 fcol:ICS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/><rect x="3.5" y="5" width="5.7" height="14" fill="#bcd0ec"/><path d="M3.5 9.7h17M3.5 14.3h17M9.2 5v14"/>'),
 w:ICS('<path d="M4 6v12M20 6v12M4 12h16M4 12l2.4-2M4 12l2.4 2M20 12l-2.4-2M20 12l-2.4 2" stroke="'+WB+'"/>'),
 h:ICS('<path d="M6 4h12M6 20h12M12 4v16M12 4l-2 2.4M12 4l2 2.4M12 20l-2-2.4M12 20l2-2.4" stroke="'+WB+'"/>'),
 ind:ICS('<path d="M4 4v16M8 12h12M8 12l2.4-2M8 12l2.4 2" stroke="'+WB+'"/>'),
 pen:ICS('<path d="M5 19l1-4L16.5 4.5l3 3L9 18z" fill="#fff"/><path d="M5 19l4-1" stroke="'+WB+'"/>'),
 rad:ICS('<path d="M4.5 19.5V10a5.5 5.5 0 0 1 5.5-5.5h9.5" stroke="'+WB+'"/>')
};
const TL={
 select:ICS('<path d="M7 3.5l11 10.5h-6.5L8 20z" fill="#fff"/>'),
 grid:ICS('<path d="M3.5 4.5h17v15h-17zM3.5 12h17M12 4.5v15" stroke="#2b579a" stroke-dasharray="2.5 1.8"/>'),
 props:ICS('<rect x="3.5" y="4.5" width="17" height="15" fill="#fff"/><path d="M3.5 9h17" /><path d="M6.5 12.5h3v3h-3zM12 14h6" stroke="#2b579a"/>'),
 draw:ICS('<path d="M3.5 6.5h12v13h-12zM3.5 13h12M9.5 6.5v13" /><path d="M11 13l8-9 2.5 2.5-8 8-3.5 1z" fill="#fff" stroke="#2b579a"/>'),
 eraser:ICS('<path d="M4 15l9-10 7 6-7.500 8.500H9z" fill="#fff"/><path d="M9.500 9l7 6-3.500 4.500H9L4 15z" fill="#f4a6b0" stroke="#b0475a"/>'),
 stable:ICS('<path d="M4 4h16v6H4zM4 14h16v6H4zM12 4v6M12 14v6"/><path d="M2.500 12h19" stroke="#2b579a" stroke-dasharray="2 1.500"/>'),
 fit:ICS('<rect x="3.5" y="9" width="17" height="11" fill="#fff"/><path d="M3.5 14.500h17M12 9v11"/><path d="M4 4.500h16M4 4.500l2.500-2M4 4.500l2.500 2M20 4.500l-2.500-2M20 4.500l-2.500 2" stroke="#2b579a"/>'),
 tdir:ICS('<path d="M3.5 18l4-12 4 12M5 14h5" /><path d="M15 6h6M15 12h6M15 18h6M13.5 6h.1" stroke="#2b579a"/>'),
 margin:ICS('<rect x="3.5" y="3.5" width="17" height="17" fill="#fff"/><rect x="7.500" y="7.500" width="9" height="9" stroke="#2b579a" stroke-dasharray="2 1.500"/>')
};
const al9Icon=(v,h)=>{const y={t:3,m:6.5,b:10}[v],x=n=>({l:3,c:(18-n)/2,r:15-n})[h];return`<svg width="18" height="16" viewBox="0 0 18 16" fill="none"><rect x="1.500" y="1.500" width="15" height="13" stroke="#777"/><path d="M${x(9)} ${y+.5}h9M${x(6)} ${y+3}h6" stroke="#2b579a" stroke-width="1.300"/></svg>`;};
/* Gaya Bentuk + Gaya WordArt: dipakai tab format bentuk dan bagan */
/* ikon Isi / Garis Luar / Efek Bentuk ala Word 2013 */
const SHIC={
  fill:ICS('<path d="M10.5 3.5l7.5 7-7 6-7-6.5z" fill="#fff" stroke="#666" stroke-width="1.4"/><path d="M8 6V3.5a2 2 0 0 1 4 0V9" stroke="#666" stroke-width="1.3"/><path d="M19 10.5c1.3 2 2.5 3.6 2.5 4.8a2 2 0 0 1-4 0c0-1.200.500-2.800 1.500-4.800z" fill="#2b79c2" stroke="none"/><path d="M2 18.500h20v4.500H2z" fill="#ed7d31" stroke="none"/>'),
  line:ICS('<path d="M5 15.500l1.500-4.500 9-9 3.500 3.500-9 9z" fill="#fff" stroke="#666" stroke-width="1.4"/><path d="M13.500 4l3.500 3.500" stroke="#666" stroke-width="1.4"/><path d="M5 15.500l1-3 2 2z" fill="#444" stroke="none"/><path d="M2 18.500h20v4.500H2z" fill="#2b79c2" stroke="none"/>'),
  fx:ICS('<path d="M2.500 14v3.500c0 1 .800 1.500 1.800 1.500h10c1 0 1.700-.400 2.200-1.200l5-7.800V7z" fill="#9a9a9a" stroke="#666" stroke-width="1.2"/><path d="M9 5h11c1.500 0 2 1 1.300 2.200l-4.800 7.300c-.500.800-1.200 1-2.200 1H4c-1.500 0-2-1-1.200-2.200l4.400-7.300C7.700 5.200 8.200 5 9 5z" fill="#fff" stroke="#666" stroke-width="1.4"/>')
};
const SHSTY=()=>
  G('Gaya Bentuk',`<div class="sgal" style="display:flex;border:1px solid #c6c6c6;padding:2px">${swRow(0)}</div><div style="display:flex;flex-direction:column;margin-right:6px">${arrow('sstyp:-3','Gaya sebelumnya',XI.up)}${arrow('sstyp:3','<span>Gaya paragraf<br>berikutnya</span>',XI.dn)}${arrow('sstym','Semua gaya',XI.more)}</div>`+
   `<div class="rows">${B(SHIC.fill,'Isi bentuk','smenu:fill','rw','Isi Bentuk ▾')}${B(SHIC.line,'Garis luar bentuk','smenu:line','rw','Garis Luar ▾')}${B(SHIC.fx,'Efek bentuk','smenu:sh','rw','Efek Bentuk ▾')}</div>`)+
  G('Gaya WordArt',`<div class="wagal" style="display:flex;border:1px solid #c6c6c6;padding:2px">${waRow(0)}</div><div style="display:flex;flex-direction:column;margin-right:6px">${arrow('wap:-3','Gaya sebelumnya',XI.up)}${arrow('wap:3','<span>Gaya paragraf<br>berikutnya</span>',XI.dn)}${arrow('wam','Semua gaya WordArt',XI.more)}</div>`+
    `<div class="rows">${B('<b style="border-bottom:3px solid #c00000">A</b>','Isi teks','smenu:tfill','rw','Isi Teks ▾')}${B('<b style="-webkit-text-stroke:1px #2b579a;color:#fff">A</b>','Garis luar teks','smenu:toline','rw','Garis Teks ▾')}${B('<b style="text-shadow:0 0 4px #5b9bd5">A</b>','Efek teks','smenu:tfx','rw','Efek Teks ▾')}</div>`);
const CXH={
 cdes:
  G('Tata Letak Bagan',B(ICS('<g stroke="none"><rect x="3" y="9" width="5" height="12" fill="#9a9a9a"/><rect x="8.5" y="2" width="5" height="19" fill="#e8b04a"/><rect x="14" y="7" width="5" height="14" fill="#2e75b6"/><path d="M15.5 13h3v3.5H22v3h-3.5V23h-3v-3.5H12v-3h3.5z" fill="#5e9c76" stroke="#fff" stroke-width="1"/></g>'),'Tambah elemen bagan','chadd','big','Tambah<br>Elemen ▾')+B(ICS('<g stroke="#555" stroke-width="1" fill="#fff"><rect x="2" y="2" width="20" height="20"/><path d="M7 5.5h10" stroke="#999" stroke-width="2"/><path d="M5 18v-6h2.5v6M7.5 18V9H10v9M11 18v-4h2.5v4M4 18h11"/><path d="M16.5 10h3.5v7h-3.5z"/><path d="M17.5 12h1.5M17.5 14.5h1.5"/></g>'),'Tata letak cepat','chlay','big','Tata Letak<br>Cepat ▾'))+
  G('Gaya Bagan',B(ICS('<g stroke="none"><circle cx="7" cy="7" r="4.5" fill="#f0b64c"/><circle cx="17" cy="7" r="4.5" fill="#6fa584"/><circle cx="7" cy="17" r="4.5" fill="#e8792b"/><circle cx="17" cy="17" r="4.5" fill="#4472c4"/></g>'),'Ubah warna','chcol','big','Ubah<br>Warna ▾')+'<div class="chgal"></div>')+
  G('Data',B(ICS('<g stroke-width="1"><rect x="2.5" y="3.5" width="17" height="15" fill="#fff" stroke="#777"/><path d="M2.5 8.5h17M2.5 13.5h17M8 3.5v15M14 3.5v15" stroke="#999" fill="none"/><rect x="8" y="8.5" width="6" height="5" fill="none" stroke="#e0872a" stroke-width="1.6"/><path d="M11 22h6a5 5 0 0 0 5-5v-5" fill="none" stroke="#2e75b6" stroke-width="1.8"/><path d="M13.5 19.5L11 22l2.5 2M19.5 14.5L22 12l2 2.500" fill="none" stroke="#2e75b6" stroke-width="1.8"/></g>'),'Tukar baris/kolom','chswap','big','Tukar Baris/<br>Kolom')+B(ICS('<g stroke-width="1"><rect x="2.5" y="3.5" width="17" height="15" fill="#fff" stroke="#777"/><path d="M2.5 8.5h17M2.5 13.5h17M8 3.5v15M14 3.5v15" stroke="#999" fill="none"/><rect x="10" y="11" width="13" height="12" fill="#fff" stroke="#555"/><path d="M12 21v-4h2.5v4zM15.500 21v-8H18v8zM19 21v-6h2.500v6z" fill="#2e75b6"/></g>'),'Pilih data','chpick','big','Pilih<br>Data')+B(ICS('<g stroke-width="1"><rect x="2.5" y="3.5" width="17" height="15" fill="#fff" stroke="#777"/><path d="M2.5 8.5h17M2.5 13.5h17M8 3.5v15M14 3.5v15" stroke="#999" fill="none"/><path d="M11 21.5l1-4.500 8.500-8.500 3.500 3.500-8.500 8.500z" fill="#2e75b6" stroke="#fff"/></g>'),'Edit data','chedit','big','Edit<br>Data ▾')+`<button class="b big" disabled style="opacity:.4" title="Data tersimpan di dalam bagan, tidak ada sumber luar"><em>${ICS('<g stroke-width="1"><path d="M3 21V11h3.500v10zM8 21V4h3.500v17zM13 21v-6h3v6z" fill="#aaa"/><path d="M22 16a5 5 0 1 1-1.800-3.800M20.500 8.500v4h-4" fill="none" stroke="#999" stroke-width="1.800"/></g>')}</em><span class="lbl">Segarkan<br>Data</span></button>`)+
  G('Tipe',B(IN.chart,'Ubah tipe bagan','chtype','big','Ubah Tipe<br>Bagan')),
 cfmt:
  G('Pilihan Saat Ini',`<div class="rows">${S('cpart',[['ca','Area Bagan']],120,'Elemen bagan',0)}${B(CXI.pen,'Format pilihan: warna isi','chfmt','rw','Format Pilihan')}${B(CXI.del,'Atur ulang agar cocok dengan gaya','chreset','rw','Atur Ulang Gaya')}</div>`)+
  G('Sisipkan Bentuk',B(WI.shapes,'Sisipkan bentuk','shapes','big','Bentuk ▾')+'<button class="b big" disabled style="opacity:.4" title="Tidak berlaku untuk bagan"><em>'+XI.noshape+'</em><span class="lbl">Ubah<br>Bentuk</span></button>')+
  SHSTY()+
  ARR()+
  G('Ukuran',R2(N('iw',0,'Lebar bagan (px)','5',UI.w,'Lebar'),N('ih',0,'Tinggi bagan (px)','5',UI.h,'Tinggi'))),
 shp:
  G('Sisipkan Bentuk',B(WI.shapes,'Sisipkan bentuk','shapes','big','Bentuk ▾')+B(IN.tbox,'Kotak teks','tbdraw','big','Kotak<br>Teks ▾'))+
  SHSTY()+
  G('Teks',`<div class="rows">${B(XI.tdir,'Arah teks','tmenu:tdir','rw','Arah Teks ▾')}${B(XI.talign,'Ratakan teks','tmenu:tal','rw','Ratakan Teks ▾')}${B(XI.tedit,'Tambah atau edit teks','tedit','rw','Edit Teks')}</div>`)+
  ARR()+
  G('Ukuran',R2(N('iw',0,'Lebar bentuk (px)','5',UI.w,'Lebar'),N('ih',0,'Tinggi bentuk (px)','5',UI.h,'Tinggi')))+
  G('Hapus',B(CXI.del,'Hapus bentuk','delobj','big','Hapus')),
 tbl:
  G('Opsi Gaya Tabel',`<div class="tso" style="display:flex">`+`<div class="rows">${B(CXI.hdr,'Baris judul (tebal)','thead','rw','Baris Judul')}${B(CXI.band,'Baris belang','tband','rw','Baris Belang')}${B(CXI.fcol,'Kolom pertama (tebal)','tfc','rw','Kolom Pertama')}</div>`+
   `<div class="rows">${B(CXI.hdr,'Baris total (tebal, baris terakhir)','tlr','rw','Baris Total')}${B(CXI.fcol,'Kolom terakhir (tebal)','tlc','rw','Kolom Terakhir')}${B(CXI.band,'Kolom belang','tvband','rw','Kolom Belang')}</div>`+
   `<div class="rows">${B(CXI.hdr,'Ulangi baris judul di setiap halaman','trep','rw','Ulangi Judul')}</div>`+'</div>')+
  G('Gaya Tabel',tsInline()+B(PIC.shade(),'Pengarsiran','pshade','big'))+
  G('Garis Tepi',B(XI.lstyle,'Gaya garis siap pakai','tpreset','big','Gaya<br>Garis')+
   `<div class="rows pen"><div class="row">${S('tbs',BSTYLES.list,104,'Jenis garis',0)}</div><div class="row">${S('tbw',BWEIGHTS,104,'Tebal garis',0)}</div><div class="row">${C('tbc','#000000','Warna pena',CXI.pen,'Warna Pena')}</div></div>`+
   B(PIC.bord(),'Garis tepi','pbord','big','Garis<br>Tepi ▾')+B(CXI.pen,'Kuas garis tepi: ketuk sel untuk memberi garis','tpaint','big','Kuas<br>Garis')),
 tbll:
  G('Tabel',B(TL.select,'Pilih sel, kolom, baris, atau tabel','tselm','big','Pilih ▾')+B(TL.grid,'Tampilkan garis kisi','tgrid','big','Garis<br>Kisi')+B(TL.props,'Properti tabel','tprops','big','Properti'))+
  G('Gambar',B(TL.draw,'Gambar tabel','tdraw','big','Gambar<br>Tabel')+B(TL.eraser,'Penghapus garis: ketuk garis untuk menghapusnya','terase','big','Penghapus'))+
  G('Baris & Kolom',B(CXI.dtbl,'Hapus sel, kolom, baris, atau tabel','tdelm','big','Hapus ▾')+B(CXI.above,'Sisipkan baris di atas','tins:above','big','Sisip<br>Atas')+B(CXI.below,'Sisipkan baris di bawah','tins:below','big','Sisip<br>Bawah')+B(CXI.left,'Sisipkan kolom di kiri','tins:left','big','Sisip<br>Kiri')+B(CXI.right,'Sisipkan kolom di kanan','tins:right','big','Sisip<br>Kanan'))+
  G('Gabung',B(CXI.merge,'Gabungkan sel (pilih beberapa sel, atau gabung dengan sel di kanan)','tmerge','big','Gabung<br>Sel')+B(CXI.split,'Pisahkan sel','tsplit','big','Pisahkan<br>Sel')+B(TL.stable,'Pisahkan tabel di baris ini','tsplitt','big','Pisahkan<br>Tabel'))+
  G('Ukuran Sel',B(TL.fit,'Sesuaikan ukuran otomatis','tfitm','big','Sesuaikan<br>Otomatis ▾')+
   `<div class="rows"><div class="row">${N('trh',0,'Tinggi baris (cm)','0.1',UI.h,'Tinggi')}</div><div class="row">${N('tcw',0,'Lebar kolom (cm)','0.1',UI.w,'Lebar')}</div></div>`+
   `<div class="rows">${B(CXI.drows,'Distribusikan tinggi baris','tdistr:r','rw','Samakan Baris')}${B(CXI.dcols,'Distribusikan lebar kolom','tdistr:c','rw','Samakan Kolom')}</div>`)+
  G('Perataan',`<div class="al9">${['t','m','b'].map(v=>['l','c','r'].map(h=>`<button class="b" data-a="tal9:${v}${h}" title="Rata ${{t:'atas',m:'tengah',b:'bawah'}[v]} ${{l:'kiri',c:'tengah',r:'kanan'}[h]}">${al9Icon(v,h)}</button>`).join('')).join('')}</div>`+
   B(TL.tdir,'Putar arah teks sel','tdir','big','Arah<br>Teks')+B(TL.margin,'Margin sel','tmargin','big','Margin<br>Sel'))+
  G('Data',B(XI.sort,'Urutkan baris menurut kolom ini','tsort','big','Urutkan')+B(CXI.hdr,'Ulangi baris judul di setiap halaman','trep','big','Ulangi Baris<br>Judul')+B(XI.totext,'Konversi tabel ke teks','ttext','big','Konversi<br>ke Teks')+B(XI.fx,'Rumus: jumlah, rata-rata, dan lainnya','tformula','big','Rumus')),
 pic:
  G('Sesuaikan',B(PICI('<path d="M4 4l16 16" stroke="#8e44ad" stroke-width="2"/>'),'Hapus latar belakang','prmbg','big','Hapus Latar<br>Belakang')+B(ICS('<circle cx="12" cy="12" r="5" fill="#f5c55a" stroke="#e3a21a"/><path d="M12 2v3M12 19v3M2 12h3M19 12h3M5 5l2 2M17 17l2 2M19 5l-2 2M7 17l-2 2" stroke="#e3a21a" stroke-width="1.8"/>'),'Kecerahan dan kontras','pcor','big','Koreksi ▾')+B(PICI('<circle cx="17" cy="7" r="3" fill="#e67e22"/>'),'Warna gambar','pcol','big','Warna ▾')+B(PICI('<path d="M4 9h16M4 13h16M9 4v16" stroke="#2b579a" stroke-dasharray="2 2"/>'),'Efek artistik','part','big','Efek<br>Artistik ▾')+
   `<div class="rows">${B(PICI(''),'Kompres gambar','pzip','rw','Kompres Gambar')}${B(PICI('<path d="M5 8h9l-3-3M19 17h-9l3 3" stroke="#217346"/>'),'Ganti gambar','pchg','rw','Ganti Gambar')}${B(CXI.reset,'Atur ulang gambar','preset','rw','Atur Ulang Gambar')}</div>`)+
  G('Gaya Gambar',`<div class="pstg"><div class="pstv">${PST.map((x,i)=>pstBtn(x,i)).join('')}</div><div class="pstn"><button class="b" data-a="pscroll:-1" title="Baris sebelumnya">${XI.up}</button><button class="b" data-a="pscroll:1" title="Baris berikutnya">${XI.dn}</button><button class="b" data-a="pmore" title="Semua gaya gambar">${XI.more}</button></div></div>`+
   `<div class="rows">${B(CXI.pen,'Garis tepi gambar','smenu:line','rw','Garis Tepi ▾')}${B(CXI.shadow,'Efek gambar','smenu:sh','rw','Efek Gambar ▾')}${B(PICI('<path d="M4 22h16" stroke="#333"/>'),'Tata letak gambar','play','rw','Tata Letak Gambar ▾')}</div>`)+
  ARR()+
  G('Ukuran',B(UI.crop,'Pangkas gambar','pcrop','big','Pangkas<br>▾')+R2(N('ihc',0,'Tinggi gambar (cm)','0.1',UI.h,'Tinggi'),N('iwc',0,'Lebar gambar (cm)','0.1',UI.w,'Lebar')))+
  G('Lainnya',`<div class="rows">${B(CXI.lock,'Kunci rasio aspek','ilock','rw','Kunci Rasio')}${B(CXI.alt,'Teks alternatif','ialt','rw','Teks Alt')}${B(CXI.del,'Hapus gambar','delobj','rw','Hapus Gambar')}</div>`),
 hr:
  G('Garis',`<div class="rows"><div class="row">${N('hrw',1,'Tebal garis (px)','1',CXI.pen,'Tebal')}</div><div class="row">${N('hrp',100,'Lebar garis (%)','5',CXI.w,'Lebar')}</div></div>`+
   `<div class="rows">${C('hrc','#808080','Warna garis',CXI.pen,'Warna')}</div>`)+
  G('Susun',S('algn',[['','Rata'],['l','Kiri'],['c','Tengah'],['r','Kanan']],70,'Ratakan garis',1,'Ratakan','big')+B(CXI.del,'Hapus garis','delobj','big','Hapus<br>Garis'))
};

/* ---------- panduan menu (tombol ?) ---------- */
const PANDUAN={
 tselm:'Pilih sel, kolom, baris, atau seluruh tabel.',tgrid:'Tampilkan atau sembunyikan garis bantu pada sisi tanpa garis.',tprops:'Lebar, perataan, posisi, baris, kolom, dan sel.',tdraw:'Gambar tabel atau bagi sel dengan menyeret.',terase:'Hapus garis; sel di kedua sisinya digabung.',tdelm:'Hapus sel, kolom, baris, atau tabel.',tfitm:'Sesuaikan ukuran tabel otomatis.',tal9:'Ratakan teks di dalam sel.',tmargin:'Atur jarak teks ke tepi sel.',tformula:'Hitung jumlah, rata-rata, dan lainnya.',
 save:'Simpan dokumen sebagai .docx.',undo:'Batalkan perubahan terakhir.',redo:'Ulangi perubahan yang dibatalkan.',
 paste:'Tempel isi papan klip.',pastemenu:'Pilih cara menempel.',cut:'Potong teks terpilih.',copy:'Salin teks terpilih.',painter:'Salin format teks, lalu pilih teks lain untuk menerapkannya.',
 font:'Ganti jenis huruf.',size:'Ganti ukuran huruf.',grow:'Perbesar huruf satu tingkat.',shrink:'Perkecil huruf satu tingkat.',txfx:'Gaya, garis tepi, bayangan, pantulan, dan cahaya untuk teks.',case:'Ubah ke huruf besar, kecil, atau kapital tiap kata.',removeFormat:'Hapus format pada teks terpilih.',
 bold:'Tebalkan teks.',italic:'Miringkan teks.',underline:'Garis bawahi teks.',strikeThrough:'Coret teks.',subscript:'Teks kecil di bawah baris, mis. H₂O.',superscript:'Teks kecil di atas baris, mis. m².',hilite:'Beri stabilo pada teks.',phonetic:'Tambahkan teks ruby kecil di atas kata untuk memperjelas pelafalan.',cbdr:'Beri garis tepi pada karakter atau kalimat.',cshd:'Arsir latar belakang teks terpilih.',enclose:'Tegaskan karakter dengan lingkaran atau kotak di sekelilingnya.',color:'Ganti warna huruf.',
 insertUnorderedList:'Buat daftar berpoin.',insertOrderedList:'Buat daftar bernomor.',outdent:'Geser paragraf ke kiri.',indent:'Geser paragraf ke kanan.',marks:'Tampilkan atau sembunyikan tanda paragraf.',
 justifyLeft:'Ratakan teks ke kiri.',justifyCenter:'Letakkan teks di tengah.',justifyRight:'Ratakan teks ke kanan.',justifyFull:'Ratakan teks kiri dan kanan.',pdist:'Ratakan kiri-kanan termasuk baris terakhir.',asian:'Atur skala dan tata letak karakter.',psort:'Urutkan teks atau baris tabel.',lsp:'Atur jarak baris dan paragraf.',pshade:'Beri warna latar paragraf.',pbord:'Atur garis tepi.',lh:'Atur jarak antar baris.',shade:'Beri warna latar paragraf.',
 style:'Terapkan gaya siap pakai: Normal, Judul, Subjudul, Penekanan, dan lainnya.',find:'Cari teks di dokumen.',replace:'Cari teks lalu ganti dengan teks lain.',selectAll:'Pilih seluruh isi dokumen.',
 pagebreak:'Mulai halaman baru di posisi kursor.',table:'Sisipkan tabel. Pilih jumlah kolom dan baris.',image:'Sisipkan gambar dari perangkat.',link:'Jadikan teks terpilih sebagai tautan.',
 eq:'Tulis rumus baru.',eqedit:'Ubah rumus yang dipilih.',eqalign:'Blok beberapa baris rumus lalu ratakan pada tanda =.',eqg:'Sisipkan rumus siap pakai.',insertHorizontalRule:'Sisipkan garis pemisah mendatar.',sym:'Sisipkan simbol khusus.',date:'Sisipkan tanggal dan jam sekarang.',
 hdrs:'Atur teks di bagian atas setiap halaman.',ftrs:'Atur teks di bagian bawah setiap halaman.',pnum:'Tambah atau hapus nomor halaman.',
 thm:'Ganti tema dokumen.',hcol:'Ganti warna judul.',fpair:'Ganti pasangan huruf judul dan isi.',pspace:'Atur jarak antar paragraf seluruh dokumen.',fx:'Beri efek pada judul.',setdef:'Simpan format desain ini sebagai default.',
 dm:'Buka pilihan desain dokumen.',ss:'Ubah tampilan judul seluruh dokumen.',pborders:'Beri garis tepi pada halaman.',wmk:'Tambah tulisan samar di latar halaman.',pagecolor:'Ganti warna kertas.',bsty:'Beri garis tepi pada halaman.',bw:'Atur tebal garis tepi halaman.',bcol:'Ganti warna garis tepi halaman.',
 margin:'Atur jarak tepi halaman.',orient:'Halaman tegak atau mendatar.',pgsize:'Pilih ukuran kertas.',cols:'Bagi teks menjadi beberapa kolom.',dir:'Atur arah tulisan.',pgdlg:'Atur margin, orientasi, ukuran kertas, dan kolom.',pardlg:'Atur indentasi, spasi, dan alur paragraf.',brk:'Sisipkan pemisah halaman atau kolom.',ln:'Tampilkan nomor di setiap baris.',hyph:'Penggal kata panjang di ujung baris.',
 indl:'Jarak paragraf dari tepi kiri.',indr:'Jarak paragraf dari tepi kanan.',spb:'Jarak sebelum paragraf.',spa:'Jarak sesudah paragraf.',keepnext:'Jaga paragraf tetap sehalaman dengan paragraf berikutnya.',brkbefore:'Mulai paragraf ini di halaman baru.',ctxsp:'Rapatkan paragraf yang sejenis.',
 pos:'Atur posisi gambar atau tabel terpilih.',wrap:'Atur cara teks mengelilingi objek.',fwd:'Bawa objek ke depan.',bwd:'Kirim objek ke belakang.',selpane:'Lihat daftar objek, pilih atau sembunyikan.',algn:'Ratakan ke kiri, tengah, atau kanan.',rot:'Putar atau balik objek.',
 toc:'Buat daftar isi dari judul.',tocmenu:'Buat atau hapus daftar isi.',fndlg:'Catatan kaki dan catatan akhir.',addtxt:'Tentukan level judul untuk daftar isi.',tocup:'Perbarui daftar isi setelah dokumen berubah.',footnote:'Tambah catatan di bawah halaman.',endnote:'Tambah catatan di akhir dokumen.',nextfn:'Lompat ke catatan kaki berikutnya.',shownotes:'Lompat ke bagian catatan.',
 cite:'Sisipkan kutipan dari sumber.',sources:'Tambah atau ubah daftar sumber.',cstyle:'Pilih gaya sitasi: APA, MLA, Chicago, atau IEEE.',bib:'Buat daftar pustaka dari sumber.',caption:'Beri keterangan pada gambar atau tabel.',tof:'Buat daftar gambar.',capup:'Perbarui nomor dan daftar keterangan.',xref:'Rujuk judul atau keterangan lain di dokumen.',
 markxe:'Tandai kata untuk masuk indeks.',idx:'Buat indeks dari kata yang ditandai.',idxup:'Perbarui indeks.',markta:'Tandai kutipan hukum.',toa:'Buat daftar kutipan hukum.',toaup:'Perbarui daftar kutipan hukum.',
 spell:'Nyalakan atau matikan pemeriksa ejaan.',wordcount:'Hitung kata, karakter, dan paragraf.',read:'Pindah antara mode baca dan mode edit.',ruler:'Tampilkan atau sembunyikan penggaris.',vw:'Ganti cara dokumen ditampilkan.',vgrid:'Tampilkan atau sembunyikan garis kisi halaman.',vnav:'Daftar judul dokumen; ketuk untuk melompat.',zoomdlg:'Pilih besar tampilan.',vsplit:'Bagi layar: panel bawah menampilkan bagian lain dokumen (hanya baca).',vna:'Belum didukung di Android.',bgrkeep:'Gores bagian yang harus tetap ada.',bgrremove:'Gores bagian latar yang harus hilang.',bgrdel:'Ketuk tanda untuk menghapusnya.',bgrok:'Terapkan penghapusan latar.',bgrdiscard:'Batalkan dan kembali ke gambar semula.',winsw:'Daftar jendela dokumen yang sedang terbuka.',macros:'Lihat, rekam, dan jalankan makro.',mrun:'Jalankan makro ini.',otop:'Jadikan Judul 1.',opro:'Naikkan satu tingkat.',odem:'Turunkan satu tingkat.',obody:'Jadikan teks isi.',oup:'Pindahkan ke atas.',odown:'Pindahkan ke bawah.',oexp:'Tampilkan isi di bawah judul.',ocol:'Sembunyikan isi di bawah judul.',oll:'Tingkat paragraf di kursor.',oshow:'Batasi tingkat yang tampil.',ofmt:'Tampilkan atau sembunyikan format teks.',ofirst:'Tampilkan baris pertama tiap paragraf.',oclose:'Kembali ke tata letak cetak.',zoom:'Atur besar tampilan dokumen.',
 tins:'Sisipkan baris atau kolom.',tdel:'Hapus baris, kolom, atau tabel.',tmerge:'Gabungkan beberapa sel.',tsplit:'Pisahkan sel.',trh:'Atur tinggi baris.',tcw:'Atur lebar kolom.',tw:'Atur lebar tabel.',tfit:'Sesuaikan ukuran tabel otomatis.',tdistr:'Samakan tinggi baris atau lebar kolom.',tcal:'Atur perataan teks di dalam sel.',tmove:'Pindahkan tabel naik atau turun.',tind:'Geser tabel dari tepi kiri.',tsty:'Pilih gaya tabel siap pakai.',
 thead:'Tebalkan baris judul.',tband:'Warnai baris berselang-seling.',tfc:'Tebalkan kolom pertama.',tlr:'Tebalkan baris total.',tlc:'Tebalkan kolom terakhir.',tvband:'Warnai kolom berselang-seling.',trep:'Ulangi baris judul di setiap halaman.',
 tbd:'Pilih sisi yang diberi garis tepi.',tbs:'Pilih jenis garis.',tbw:'Atur tebal garis.',tbc:'Ganti warna garis.',tsh:'Beri warna latar sel.',tshn:'Hapus warna latar sel.',
 iw:'Atur lebar gambar.',ih:'Atur tinggi gambar.',ilock:'Jaga perbandingan lebar dan tinggi.',ireset:'Kembalikan ukuran asli.',ifitw:'Lebarkan gambar selebar halaman.',isc:'Perbesar atau perkecil dalam persen.',ibw:'Atur tebal garis tepi gambar.',irad:'Bulatkan sudut gambar.',ibc:'Ganti warna garis tepi gambar.',ishadow:'Beri atau hapus bayangan.',ialt:'Tulis deskripsi gambar.',ishp:'Pilih arah bayangan.',delobj:'Hapus objek terpilih.',
 hrw:'Atur tebal garis.',hrp:'Atur panjang garis.',hrc:'Ganti warna garis.',
 tprev:'Bacakan bagian sebelumnya.',tplay:'Bacakan isi dokumen.',tstop:'Hentikan pembacaan.',tnext:'Lompat ke bagian berikutnya.',tspeed:'Ganti kecepatan baca.',zoomd:'Perbesar atau perkecil tampilan.',rtheme:'Ganti warna latar mode baca.',edit:'Kembali ke mode edit.'};

function mount(root,opts={}){
  if(!document.getElementById('wd-css')){const s=document.createElement('style');s.id='wd-css';s.textContent=CSS;document.head.appendChild(s);}
  let bgr=null,mac=null,name='Dokumen1.docx',zoom=100,lastRange=null,painting=null,autoFit=true;
  const cfg={size:'a4',land:false,tdir:'',m:[...MG.normal],cols:1};
  try{Object.assign(cfg,JSON.parse(localStorage.getItem('wd.pgdef'))||{});}catch(e){}
  root.innerHTML=`<div class="wd">
    <div class="qat"><div class="l"><span class="w">W</span><button data-a="save" title="Simpan (Ctrl+S)">${WI.save}</button><button data-a="undo" title="Urungkan (Ctrl+Z)">${WI.undo}</button><button data-a="redo" title="Ulangi (Ctrl+Y)">${WI.redo}</button></div><span class="fn"></span><button class="hlp hlp-hp" data-a="panduan" title="Panduan menu" aria-label="Panduan menu"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true" style="display:block;margin:auto"><path d="M8.5 8.500a3.5 3.5 0 1 1 5 3.150c-1 .5-1.5 1.1-1.5 2.1v1.100"/><path d="M12 17.400v1.700"/></svg></button><button class="opt" data-a="options" title="Opsi" aria-label="Opsi"><svg viewBox="0 0 24 24" width="21" height="21" fill="none" stroke="currentColor" aria-hidden="true"><circle cx="12" cy="12" r="4.2" stroke-width="1.55"/><g stroke-width="2.25"><path d="M12 5v2.4" transform="rotate(0 12 12)"/><path d="M12 5v2.4" transform="rotate(45 12 12)"/><path d="M12 5v2.4" transform="rotate(90 12 12)"/><path d="M12 5v2.4" transform="rotate(135 12 12)"/><path d="M12 5v2.4" transform="rotate(180 12 12)"/><path d="M12 5v2.4" transform="rotate(225 12 12)"/><path d="M12 5v2.4" transform="rotate(270 12 12)"/><path d="M12 5v2.4" transform="rotate(315 12 12)"/></g></svg></button><button class="xhome xhome-hp" data-a="home" title="Kembali ke menu utama" aria-label="Kembali ke menu utama"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M5 5l14 14M19 5L5 19"/></svg></button></div>
    <div class="tabs"><button class="tab file" data-a="menu">BERKAS</button><button class="tab rd" data-tab="rtools">ALAT</button><button class="tab" data-tab="bgr" hidden>HAPUS LATAR BELAKANG</button><button class="tab" data-tab="outl" hidden>KERANGKA</button>${TABS.map((t,i)=>`<button class="tab${i?'':' on'}" data-tab="${t[0]}">${t[1]}</button>`).join('')}${CTX.map(t=>`<button class="tab ctx" data-tab="${t[0]}" hidden>${t[1]}</button>`).join('')}<button class="hlp" data-a="panduan" title="Panduan menu" aria-label="Panduan menu"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true" style="display:block;margin:auto"><path d="M8.5 8.500a3.5 3.5 0 1 1 5 3.150c-1 .5-1.5 1.1-1.5 2.1v1.100"/><path d="M12 17.400v1.700"/></svg></button><button class="opt" data-a="options" title="Opsi" aria-label="Opsi"><svg viewBox="0 0 24 24" width="21" height="21" fill="none" stroke="currentColor" aria-hidden="true"><circle cx="12" cy="12" r="4.2" stroke-width="1.55"/><g stroke-width="2.25"><path d="M12 5v2.4" transform="rotate(0 12 12)"/><path d="M12 5v2.4" transform="rotate(45 12 12)"/><path d="M12 5v2.4" transform="rotate(90 12 12)"/><path d="M12 5v2.4" transform="rotate(135 12 12)"/><path d="M12 5v2.4" transform="rotate(180 12 12)"/><path d="M12 5v2.4" transform="rotate(225 12 12)"/><path d="M12 5v2.4" transform="rotate(270 12 12)"/><path d="M12 5v2.4" transform="rotate(315 12 12)"/></g></svg></button><button class="xhome" data-a="home" title="Kembali ke menu utama" aria-label="Kembali ke menu utama"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M5 5l14 14M19 5L5 19"/></svg></button></div>
    <div class="ribbon" data-pane="bgr" hidden>${RIB.bgr}</div>
    ${TABS.map((t,i)=>`<div class="ribbon" data-pane="${t[0]}"${i?' hidden':''}>${RIB[t[0]]}</div>`).join('')}${CTX.map(t=>`<div class="ribbon cx" data-pane="${t[0]}" hidden>${CXH[t[0]]}</div>`).join('')}
    <div class="ribbon" data-pane="outl" hidden>${RIB.outl}</div>
    <div class="ribbon rtools" data-pane="rtools" hidden>${rtools()}</div>
    <div class="rbar"><div class="ruler"></div></div>
    <div class="vrow"><div class="vnav" hidden></div><div class="vcol"><div class="desk"><div class="wsheet"><div class="paper"><div class="hfl"></div>
      <div class="page" contenteditable="true" spellcheck="true"></div></div></div></div>
    <div class="vsplit" hidden></div></div></div>
    <div class="find" hidden><span>Cari:</span><span class="fw"><input type="text" class="f1"><span class="fcnt"></span></span><span>Ganti:</span><span class="fw"><input type="text" class="f2"><span class="fsp"></span></span>
      <div class="fb"><button data-a="fnext">Berikutnya</button><button data-a="frep">Ganti</button><button data-a="frall">Ganti semua</button><button data-a="fclose">Tutup</button></div></div>
    <div class="sp" hidden></div>
    <div class="status"><div class="s"><span class="pg">Halaman 1 dari 1</span><span class="wc">0 kata</span><span>Bahasa Indonesia</span></div>
      <div class="s"><button class="on" data-a="edit" data-m="edit" title="Mode edit (tata letak cetak)">${WM.edit}</button><button data-a="read" data-m="read" title="Mode baca">${WM.read}</button>
      <span><button data-a="zoomd:-10">−</button><input type="range" min="20" max="200" value="100" class="zr"><button data-a="zoomd:10">+</button> <span class="zv">100%</span></span></div></div>
    <div class="menu" hidden>
      <button data-a="new">${WM.mnew}<span>Dokumen kosong baru</span></button><button data-a="open">${WM.mopen}<span>Buka…</span></button>
      <button data-a="save">${WM.msave}<span>Simpan</span></button><button data-a="save" data-saveas="1">${WM.msave}<span>Simpan Sebagai…</span></button><button data-a="print">${WM.mprint}<span>Cetak / simpan PDF</span></button></div>
    <input type="file" class="fin" accept=".docx,.html,.htm,.txt" hidden><input type="file" class="img" accept="image/*" hidden>
  </div>`;

  const $=s=>root.querySelector(s),$$=s=>[...root.querySelectorAll(s)];
  const page=$('.page'),paper=$('.paper'),ruler=$('.ruler'),sheet=$('.wsheet'),menu=$('.menu'),fin=$('.fin'),fd=$('.find');
  const toast=m=>{const t=document.createElement('div');t.className='toast';t.textContent=m;$('.wd').appendChild(t);setTimeout(()=>t.remove(),3000);};
  const setName=n=>{name=n;$('.fn').textContent=n.replace(/\.docx$/i,'')+' - Word';document.title=$('.fn').textContent;};
  window.addEventListener('office:renamed',function f(e){if(!root.isConnected){removeEventListener('office:renamed',f);return;}const d=e.detail||{};if(d.from===name)setName(d.to);});
  const dims=()=>{const[w,h]=SZ[cfg.size]||[cfg.cw,cfg.ch];return cfg.land?[h,w]:[w,h];};

  /* seleksi & perintah */
  document.addEventListener('selectionchange',function sc(){
    if(!root.isConnected){document.removeEventListener('selectionchange',sc);return;}
    const s=getSelection(); if(s.rangeCount&&page.contains(s.anchorNode)){lastRange=s.getRangeAt(0).cloneRange();if(onObj(lastRange))lastRange.collapse(false);}
  });
  /* seleksi yang isinya hanya objek terpilih (gambar/bentuk/garis) */
  function onObj(r){return !!selObj&&selObj.tagName!=='TABLE'&&!r.collapsed&&r.intersectsNode(selObj)&&!r.toString().trim();}
  /* panel Format Bentuk; diisi di bagian gaya, dipakai juga oleh menu efek bentuk */
  let shpPane;
  function focus(){
    const s=getSelection();if(s.rangeCount&&root.querySelector('.hfl').contains(s.anchorNode))return;
    const inside=s.rangeCount&&page.contains(s.anchorNode);
    page.focus({preventScroll:true});
    if(!inside&&lastRange){s.removeAllRanges();s.addRange(lastRange);}
    /* perintah sisip tidak boleh menimpa objek terpilih */
    if(s.rangeCount&&onObj(s.getRangeAt(0)))s.collapseToEnd();
  }
  /* efek teks mengubah DOM langsung, jadi punya riwayat urungkan sendiri di samping riwayat bawaan */
  const fxU=[],fxR=[];
  /* posisi kursor dicatat sebagai [simpul teks ke-n, offset] agar tetap ada setelah innerHTML dipulihkan */
  const texts=()=>{const w=document.createTreeWalker(page,NodeFilter.SHOW_TEXT),a=[];let n;while((n=w.nextNode()))a.push(n);return a;};
  const caretGet=()=>{const s=getSelection();if(!s.rangeCount||!page.contains(s.anchorNode))return null;const t=texts(),i=t.indexOf(s.anchorNode),j=t.indexOf(s.focusNode);return i<0||j<0?null:[i,s.anchorOffset,j,s.focusOffset];};
  const caretSet=c=>{if(!c)return;const t=texts();if(t[c[0]]&&t[c[2]]&&c[1]<=t[c[0]].length&&c[3]<=t[c[2]].length){getSelection().setBaseAndExtent(t[c[0]],c[1],t[c[2]],c[3]);lastRange=getSelection().getRangeAt(0).cloneRange();}};
  const fxStep=c=>{const from=c==='undo'?fxU:fxR,to=c==='undo'?fxR:fxU,s=from[from.length-1];
    if(!s||page.innerHTML!==(c==='undo'?s.after:s.before))return false;
    from.pop();to.push(s);page.innerHTML=c==='undo'?s.before:s.after;caretSet(c==='undo'?s.cb:s.ca);page.dispatchEvent(new Event('input',{bubbles:true}));return true;};
  /* Blok sel (.csel) tidak punya seleksi teks, jadi perintah format dijalankan per sel */
  const marked=()=>[...page.querySelectorAll('.csel')];
  const selCell=c=>{const r=document.createRange();r.selectNodeContents(c);const s=getSelection();s.removeAllRanges();s.addRange(r);};
  const TOGGLE=['bold','italic','underline','strikeThrough','subscript','superscript','insertUnorderedList','insertOrderedList'];
  const NOT_CELL=['undo','redo','selectAll','cut','copy','insertHorizontalRule','insertHTML'];
  function eachCell(fn){const cs=marked().filter(c=>c.textContent.trim());if(!cs.length)return;page.focus({preventScroll:true});cs.forEach(c=>{selCell(c);fn(c);});getSelection().removeAllRanges();}
  /* Salin/Potong: blok sel tidak punya seleksi teks, jadi isi papan klip disusun sendiri */
  function clip(cut){
    const cs=marked();if(!cs.length)return exec(cut?'cut':'copy');
    const rows=new Map();cs.forEach(c=>{const tr=c.parentElement;if(!rows.has(tr))rows.set(tr,[]);rows.get(tr).push(c);});
    const R=[...rows.values()],text=R.map(r=>r.map(c=>c.innerText.trim()).join('\t')).join('\n');
    const html='<table><tbody>'+R.map(r=>'<tr>'+r.map(c=>c.outerHTML.replace(/ class="csel"/,'')).join('')+'</tr>').join('')+'</tbody></table>';
    const put=e=>{e.preventDefault();e.clipboardData.setData('text/plain',text);e.clipboardData.setData('text/html',html);};
    document.addEventListener('copy',put,{once:true,capture:true});noteCopy(text);
    const ok=document.execCommand('copy');document.removeEventListener('copy',put,true);
    if(!ok)return toast('Gagal menyalin');
    if(cut){cs.forEach(c=>c.innerHTML='<br>');page.dispatchEvent(new Event('input',{bubbles:true}));stats();}
  }
  /* Tempel potongan tabel ke dalam tabel: isi masuk sel per sel seperti Word, bukan jadi tabel di dalam sel */
  function pasteCells(h,mode){
    const src=tableSrc(h);if(!src)return false;
    const cs=mode==='rows'?[]:marked();
    let n=pasteTarget();if(!n)return false;
    const t=n.closest('table'),R=[...src.rows].map(tr=>[...tr.cells]);if(!R.length)return false;
    if(mode==='rows'){
      const at=n.parentElement;let first=null;
      R.forEach(()=>{const tr=at.cloneNode(true);[...tr.cells].forEach(c=>{c.innerHTML='<br>';c.rowSpan=1;c.classList.remove('csel');});at.before(tr);first=first||tr;});
      n=first.cells[0];
    }
    let{g,pos}=tgrid(t);const p=pos.get(n);
    let H=R.length,W=Math.max(...R.map(r=>r.length));
    /* sel tujuan yang diblok lebih luas dari sumber: isi diulang sampai penuh */
    if(cs.length>1){const P=cs.map(c=>pos.get(c));H=Math.max(...P.map(q=>q.r))-p.r+1;W=Math.max(...P.map(q=>q.c))-p.c+1;}
    while(g.length<p.r+H){const tr=t.rows[t.rows.length-1].cloneNode(true);[...tr.cells].forEach(c=>{c.innerHTML='<br>';c.classList.remove('csel');});t.rows[t.rows.length-1].after(tr);({g,pos}=tgrid(t));}
    const done=new Set();
    for(let i=0;i<H;i++)for(let j=0;j<W;j++){
      const from=R[i%R.length][j%R[i%R.length].length],to=g[p.r+i]&&g[p.r+i][p.c+j];
      if(!from||!to||done.has(to))continue;done.add(to);
      to.innerHTML=from.innerHTML||'<br>';
      if(mode==='merge'||mode==='text')continue;
      /* warna, garis, dan perataan ikut; lebar sel tujuan dipertahankan */
      const w=to.style.width;to.style.cssText=from.style.cssText;to.style.width=w;
      for(const k of ['data-bt','data-bb','data-bl','data-br']){const v=from.getAttribute(k);if(v)to.setAttribute(k,v);else to.removeAttribute(k);}
    }
    t.querySelectorAll('.csel').forEach(c=>c.classList.remove('csel'));
    drawStyles();page.dispatchEvent(new Event('input',{bubbles:true}));refresh();stats();return true;
  }
  const PASTE_MODES=[['src','Pertahankan Format Sumber','<path d="M13 20l7-9 2 2-7 8h-2z" fill="#2b579a" stroke="none"/>'],['merge','Gabungkan Format','<path d="M11 15h9M17 12l3 3-3 3" stroke="#2b579a" stroke-width="2"/>'],['text','Hanya Teks','<text x="16" y="21" font-size="13" font-weight="700" text-anchor="middle" fill="#222" stroke="none">A</text>']];
  const pasteIcon=p=>`<svg viewBox="0 0 24 24" width="26" height="26" fill="none" stroke="#555" stroke-width="1.4"><rect x="3" y="4" width="13" height="16" rx="1" fill="#f6d488" stroke="#b98a2e"/><rect x="6.500" y="2.500" width="6" height="3.500" fill="#fff"/><rect x="9" y="9" width="13" height="13" fill="#fff"/>${p}</svg>`;
  /* ===== Opsi > Lanjutan > Potong, salin, dan tempel ===== */
  const POPT={same:'src',between:'src',other:'src',pic:'in',bullets:true,button:true};
  const popt=()=>Object.assign({},POPT,store.get('popt',{}));
  /* asal isi papan klip dikenali dari salinan terakhir yang dibuat di editor ini */
  let docId=Date.now();
  const norm=t=>String(t||'').replace(/\s+/g,'');
  const noteCopy=t=>{if(norm(t))store.set('lastcopy',{t:norm(t),id:docId});};
  const srcOf=d=>{const l=store.get('lastcopy',null);return l&&d.text&&norm(d.text)===l.t?(l.id===docId?'same':'between'):'other';};
  const modeFor=d=>d.image?'src':popt()[srcOf(d)];
  ['copy','cut'].forEach(k=>page.addEventListener(k,()=>noteCopy(String(getSelection()))));
  /* Opsi > Lanjutan > Layar sentuh */
  const touchOn=()=>store.get('touch',true)!==false;
  /* Opsi > Simpan */
  const SOPT={fmt:'docx',auto:true,every:0,keep:false};
  const sopt=()=>Object.assign({},SOPT,store.get('sopt',{}));
  const prOpt=()=>Object.assign({draw:true,bg:false},store.get('prn',{}));
  /* Opsi > Tipografi: bawaan Word untuk karakter yang tidak boleh di awal / akhir baris */
  const TYPO={lang:'zh-CN',level:'std',kern:'both',comp:'none'};
  const KINSOKU={'zh-CN':['Mandarin (RRT)','!%),.:;>?]}¢¨°·ˇˉ―‖’”…‰′″›℃∶、。〃々〉》」』】〕〗〞︶︺︾﹀﹄﹘﹚﹜！＂％＇），．：；？］｀｜｝～￠','$([{£¥·‘“〈《「『【〔〖〝﹙﹛＄（．［｛￡￥'],
    'zh-TW':['Mandarin (Taiwan)','!),.:;?]}¢·–—’”•‥…‧℃、。〃々〉》」』】〕〞︰︱︳︴︶︸︺︼︾﹀﹂﹄﹏﹐﹒﹔﹕﹖﹗﹚﹜﹞！），．：；？｜｝､','([{£¥‘“‵〈《「『【〔〝︵︷︹︻︽︿﹁﹃﹙﹛﹝（｛'],
    'ja-JP':['Jepang','!%),.:;?]}¢°’”‰′″℃、。々〉》」』】〕゛゜ゝゞ・ヽヾ！％），．：；？］｝｡｣､･ﾞﾟ￠','$([{£¥‘“〈《「『【〔＄（［｛｢￡￥'],
    'ko-KR':['Korea','!%),.:;?]}¢°’”′″℃〉》」』】〕！％），．：；？］｝￠','$([{£¥‘“〈《「『【〔＄（［｛￦￡￥']};
  function optionsDlg(tab){
    const v=sopt(),opt=(cur,list)=>list.map(([x,l])=>`<option value="${x}"${x===cur?' selected':''}>${l}</option>`).join(''),
      sck=(k,l)=>`<label class="ck"><input type="checkbox" data-t="${k}"${v[k]?' checked':''}>${l}</label>`;
    const o=popt(),sel=(k,label,list)=>`<label class="sl">${label}<select data-o="${k}">${list.map(([v,l])=>`<option value="${v}"${v===o[k]?' selected':''}>${l}${v===POPT[k]?' (Default)':''}</option>`).join('')}</select></label>`,
      modes=PASTE_MODES.map(m=>[m[0],m[1]]),ck=(k,l)=>`<label class="ck"><input type="checkbox" data-o="${k}"${o[k]?' checked':''}>${l}</label>`;
    const T={...TYPO,...cfg.typo},rad=(k,list)=>`<div class="yr">${list.map(([x,l])=>`<label class="ck"><input type="radio" name="wy-${k}" data-y="${k}" value="${x}"${T[k]===x?' checked':''}>${l}</label>`).join('')}</div>`;
    let typo0='';const typo=()=>{const y=k=>box.querySelector(`[data-y=${k}]`),r=k=>box.querySelector(`[data-y=${k}]:checked`).value,level=r('level');
      return{lang:y('lang').value,level,kern:r('kern'),comp:r('comp'),...(level==='custom'&&{start:y('start').value,end:y('end').value})};};
    const box=dlg('Opsi Word',`<nav><button class="wopt-tab" data-pg="disp">Tampilan</button><button class="wopt-tab" data-pg="save">Simpan</button><button class="wopt-tab" data-pg="typo">Tipografi</button><button class="wopt-tab" data-pg="adv">Lanjutan</button></nav>`+
      `<section data-sec="disp" hidden><h4>Opsi pencetakan</h4>`+[['draw','Cetak gambar yang dibuat di Word'],['bg','Cetak warna dan gambar latar belakang'],['prop','Cetak properti dokumen'],['hid','Cetak teks tersembunyi'],['fld','Perbarui bidang sebelum mencetak'],['link','Perbarui data tertaut sebelum mencetak']].map(([k,l],i)=>`<label class="ck"><input type="checkbox" ${i<2?`data-pr="${k}"${prOpt()[k]?' checked':''}`:'disabled'}>${l}${i<2?'':' (belum tersedia)'}</label>`).join('')+`</section>`+
      `<section data-sec="save"><h4>Simpan dokumen</h4><label class="sl">Simpan berkas dalam format:<select data-t="fmt">${opt(v.fmt,[['docx','Dokumen Word (.docx) (Default)'],['html','Halaman Web (.html)'],['txt','Teks Biasa (.txt)']])}</select></label>`+
      sck('auto','Simpan draf pemulihan otomatis')+`<label class="sl">Selang penyimpanan draf:<select data-t="every">${opt(String(v.every),[['0','Segera setelah berubah (Default)'],['1','Tiap 1 menit'],['5','Tiap 5 menit'],['10','Tiap 10 menit']])}</select></label>`+
      sck('keep','Pertahankan draf terakhir jika ditutup tanpa menyimpan')+
      `<small>Lokasi: di Android, berkas baru masuk Documents/Alethra (tanpa izin akses berkas: Download). Di browser, masuk folder Unduhan.</small></section>`+
      `<section data-sec="typo" hidden><h4>Pengaturan ganti baris untuk bahasa Asia Timur</h4>`+
      `<label class="sl">Opsi Tipografi Asia untuk:<select><option>${attr(name.replace(/\.docx$/i,''))}</option></select></label>`+
      `<label class="sl">Pengaturan karakter awal dan akhir untuk:<select data-y="lang">${opt(T.lang,Object.entries(KINSOKU).map(([k,x])=>[k,x[0]]))}</select></label>`+
      rad('level',[['std','Standar'],['strict','Ketat'],['custom','Kustom']])+
      `<div class="yc"><label>Tidak boleh memulai baris<input type="text" data-y="start"></label><label>Tidak boleh mengakhiri baris<input type="text" data-y="end"></label><small></small></div>`+
      `<b>Kerning</b>`+rad('kern',[['latin','Hanya teks Latin'],['both','Teks Latin dan tanda baca']])+
      `<b>Kontrol jarak karakter</b>`+rad('comp',[['none','Jangan mampatkan'],['punct','Mampatkan tanda baca saja']])+
      `<small>Daftar karakter dan kerning tersimpan di berkas .docx dan berlaku saat dibuka di Microsoft Word.</small></section>`+
      `<section data-sec="adv" hidden><h4>Potong, salin, dan tempel</h4>`+
      sel('same','Menempel di dalam dokumen yang sama:',modes)+sel('between','Menempel antar dokumen:',modes)+sel('other','Menempel dari program lain:',modes)+
      sel('pic','Sisipkan/tempel gambar sebagai:',[['in','Sebaris dengan teks'],['sq','Persegi'],['tight','Rapat'],['tb','Atas dan Bawah'],['behind','Di Belakang Teks'],['front','Di Depan Teks']])+
      ck('bullets','Pertahankan poin dan nomor saat memakai Hanya Teks')+ck('button','Tampilkan tombol Opsi Tempel setelah menempel')+`<h4>Layar sentuh</h4><label class="ck"><input type="checkbox" data-t="touch"${touchOn()?' checked':''}>Aktifkan fitur layar sentuh</label><ul class="tlist"><li>Kuas Format: bilah Terapkan dan Batal</li><li>Tabel: tahan jari lalu geser untuk memblok sel</li><li>Gambar/bentuk: tahan jari pada objek kedua untuk memilih beberapa sekaligus</li></ul></section>`,()=>{
        store.set('prn',Object.fromEntries([...box.querySelectorAll('[data-pr]')].map(e=>[e.dataset.pr,e.checked])));
        store.set('touch',box.querySelector('[data-t=touch]').checked);painterOff();
        const t=k=>box.querySelector(`[data-t=${k}]`);
        store.set('sopt',{fmt:t('fmt').value,auto:t('auto').checked,every:+t('every').value,keep:t('keep').checked});lastDraft=0;check(true);
        const n={};box.querySelectorAll('[data-o]').forEach(e=>n[e.dataset.o]=e.type==='checkbox'?e.checked:e.value);
        store.set('popt',n);store.set('dwrapP',n.pic);toast('Pengaturan disimpan');
        const y=typo();if(JSON.stringify(y)!==typo0){cfg.typo=y;apply();pdirty();}
      });
    box.querySelector('.dg').classList.add('wopt','tetap');
    const page1=k=>{box.querySelectorAll('[data-sec]').forEach(x=>x.hidden=x.dataset.sec!==k);box.querySelectorAll('[data-pg]').forEach(x=>x.classList.toggle('on',x.dataset.pg===k));};
    box.querySelectorAll('[data-pg]').forEach(x=>x.onclick=()=>{page1(x.dataset.pg);x.scrollIntoView({inline:'nearest',block:'nearest'});});page1(tab==='disp'||tab==='typo'?tab:'save');
    const nav=box.querySelector('.wopt nav');requestAnimationFrame(()=>{nav.scrollLeft=0;nav.querySelector('.on').scrollIntoView({inline:'nearest',block:'nearest'});});
    nav.addEventListener('wheel',e=>{if(nav.scrollWidth>nav.clientWidth&&Math.abs(e.deltaY)>Math.abs(e.deltaX)){e.preventDefault();nav.scrollLeft+=e.deltaY;}},{passive:false});
    const y=k=>box.querySelector(`[data-y=${k}]`),custom=box.querySelector('[data-y=level][value=custom]'),strict=box.querySelector('[data-y=level][value=strict]');
    const chars=fill=>{const lang=y('lang').value,own=custom.checked;strict.disabled=lang!=='ja-JP';if(strict.disabled&&strict.checked)box.querySelector('[data-y=level][value=std]').checked=true;
      const set=KINSOKU[lang];['start','end'].forEach((k,i)=>{const e=y(k);if(fill||!own)e.value=own&&T.lang===lang&&T[k]!==undefined?T[k]:set[i+1];e.disabled=!own;});
      box.querySelector('.yc small').textContent=own?'Karakter pemisah baris disesuaikan':'Tidak ada penyesuaian karakter pemisah baris';};
    chars(true);typo0=JSON.stringify(typo());y('lang').onchange=()=>chars(true);box.querySelectorAll('[data-y=level]').forEach(e=>e.onchange=()=>chars(e.value==='custom'));
    if(tab==='typo')box.style.zIndex=1001;
    /* posisi gambar bisa juga diubah dari Format Gambar; tampilkan nilai yang sedang berlaku */
    box.querySelector('[data-o=pic]').value=store.get('dwrapP','in');
  }
  function pasteSpecial(d){
    const list=[];
    if(d.image){const k=(d.image.match(/^data:image\/([a-z]+)/i)||[])[1];list.push(['src',`Gambar (${(k||'PNG').toUpperCase()})`,'Menyisipkan isi papan klip sebagai gambar.']);}
    if(d.html)list.push(['src','Teks Berformat (HTML)','Menyisipkan isi papan klip beserta formatnya.']);
    if(d.text&&!d.image)list.push(['text','Teks Tanpa Format','Menyisipkan isi papan klip sebagai teks saja.']);
    const from={same:'Dokumen ini',between:'Dokumen lain',other:'Program lain'}[srcOf(d)];
    const box=dlg('Tempel Spesial',`<div class="pspec"><div>Sumber: ${from}</div><div class="as"><label class="pspec-r"><input type="radio" checked>Tempel:</label><div>Sebagai:<select size="6">${list.map((x,i)=>`<option value="${i}"${i?'':' selected'}>${x[1]}</option>`).join('')}</select></div></div><div class="res"></div></div>`,
      ()=>pasteNow(d,list[+box.querySelector('select').value][0]));
    box.querySelector('.dg').classList.add('pspec','tetap');
    const q=box.querySelector('select'),show=()=>box.querySelector('.res').textContent='Hasil: '+list[+q.value][2];q.onchange=show;show();
  }
  /* tombol "Tempel ▾" yang muncul setelah menempel: ganti cara tempel tanpa mengulang */
  let ptag=null;
  const dropTag=()=>{if(ptag){ptag.remove();ptag=null;}};
  page.addEventListener('pointerdown',dropTag);page.addEventListener('beforeinput',dropTag);
  function pasteNow(d,mode){
    dropTag();focus();
    const before=page.innerHTML,sl=getSelection();
    /* kursor dicatat sebagai jalur simpul, supaya tetap tepat walau berada di paragraf atau sel kosong */
    const path=n=>{const a=[];for(;n&&n!==page;n=n.parentNode)a.unshift([...n.parentNode.childNodes].indexOf(n));return a;};
    const caret=sl.rangeCount&&page.contains(sl.anchorNode)?[path(sl.anchorNode),sl.anchorOffset,path(sl.focusNode),sl.focusOffset]:null;
    const back=()=>{if(!caret)return;const at=a=>a.reduce((n,i)=>n&&n.childNodes[i],page),x=at(caret[0]),y=at(caret[2]);if(x&&y){getSelection().setBaseAndExtent(x,caret[1],y,caret[3]);lastRange=getSelection().getRangeAt(0).cloneRange();}};
    doPaste(d,mode);
    if(!popt().button||d.image||page.innerHTML===before)return;
    let after=page.innerHTML;
    setTimeout(()=>{after=page.innerHTML;},0);
    ptag=$('.wd').appendChild(document.createElement('button'));ptag.className='ptag';ptag.textContent='📋 Opsi Tempel ▾';
    ptag.onclick=()=>{
      openWP(ptag,`<div class="pstm"><div class="hd wphd">Opsi Tempel:</div><div class="ics">${PASTE_MODES.map(([m,l,p])=>`<button data-b="${m}" title="${l}" aria-label="${l}"${m===mode?' class="on"':''}>${pasteIcon(p)}</button>`).join('')}</div></div>`,
        e=>{const x=e.target.closest('[data-b]');if(!x)return;closeWP();
          if(page.innerHTML!==after){dropTag();return toast('Dokumen sudah berubah');}
          pick(null);page.innerHTML=before;back();pasteNow(d,x.dataset.b);});
    };
  }
  /* Hanya Teks dengan poin/nomor tetap */
  function listText(h){
    const box=document.createElement('div');box.innerHTML=h;
    if(!box.querySelector('ul,ol'))return'';
    const walk=n=>[...n.children].map(e=>{const t=e.tagName;
      if(t==='UL'||t==='OL')return `<${t.toLowerCase()}>${walk(e)}</${t.toLowerCase()}>`;
      if(t==='LI'){const own=[...e.childNodes].filter(c=>!/^(UL|OL)$/.test(c.nodeName)).map(c=>c.textContent).join('');return `<li>${esc(own)}${walk({children:[...e.children].filter(c=>/^(UL|OL)$/.test(c.nodeName))})}</li>`;}
      return e.querySelector('ul,ol,p')?walk(e):e.textContent.trim()?`<p>${esc(e.textContent)}</p>`:'';}).join('');
    return walk(box);
  }
  async function readClip(){
    const d={};
    try{const N=window.OfficeNative;
      if(N&&N.Clip)Object.assign(d,await N.Clip.read());
      else if(navigator.clipboard.read){for(const it of await navigator.clipboard.read()){for(const[k,t]of[['html','text/html'],['text','text/plain']])if(it.types.includes(t))d[k]=await(await it.getType(t)).text();}}
      else d.text=await navigator.clipboard.readText();
      if(d.html)await lib('clean',()=>window.WordClean);
    }catch(e){toast('Papan klip tidak bisa dibaca');return null;}
    if(!d.html&&!d.text&&!d.image){toast('Papan klip kosong');return null;}
    return d;
  }
  /* tabel di papan klip, hanya bila tidak ada teks lain di sekitarnya */
  function tableSrc(h){
    const box=document.createElement('div');box.innerHTML=h;const t=box.querySelector('table');
    return t&&![...box.childNodes].some(n=>n!==t&&n.textContent.trim())?t:null;
  }
  function pasteTarget(){
    let n=marked()[0];
    if(!n){const s=getSelection(),r=s.rangeCount&&page.contains(s.anchorNode)?s.getRangeAt(0):lastRange,a=r&&r.startContainer;n=a&&(a.nodeType===3?a.parentElement:a).closest('td,th');}
    return n&&page.contains(n)?n:null;
  }
  /* Gabungkan Format: tebal/miring/garis bawah dan susunan tetap, font/warna/ukuran ikut tujuan */
  function plainStyle(h){
    const box=document.createElement('div');box.innerHTML=h;
    box.querySelectorAll('*').forEach(e=>['style','class','color','face','size','bgcolor','data-bt','data-bb','data-bl','data-br'].forEach(a=>e.removeAttribute(a)));
    return box.innerHTML;
  }
  function doPaste(d,mode){
    let h=d.image?`<img src="${esc(d.image)}" style="max-width:100%">`:d.html?window.WordClean(d.html):'';
    const table=!d.image&&h&&tableSrc(h);
    if(mode==='merge')h=plainStyle(h);
    if(table&&mode==='text')table.querySelectorAll('td,th').forEach(c=>c.textContent=c.textContent);   /* buang tebal/miring juga */
    if(table&&mode!=='nest'&&pasteCells(mode==='text'?plainStyle(table.outerHTML):h,mode))return;
    if(mode==='text')h=popt().bullets&&h?listText(h):'';
    if(!h&&!d.text)return toast('Tidak ada teks di papan klip');
    if(d.image)h=h.replace('<img ','<img data-new="1" ');
    const c=marked()[0];   /* sel diblok: isi sel pertama diganti */
    if(c){page.focus({preventScroll:true});const r=document.createRange();r.selectNodeContents(c);const s=getSelection();s.removeAllRanges();s.addRange(r);marked().forEach(x=>x.classList.remove('csel'));}
    else focus();
    document.execCommand(h?'insertHTML':'insertText',false,h||d.text);
    const o=page.querySelector('img[data-new]'),w=store.get('dwrapP','in');
    if(o){o.removeAttribute('data-new');if(w!=='in')o.decode().catch(()=>{}).then(()=>{setWrap(o,w);shapeDone();});}
    refresh();stats();
  }
  const exec=(c,v=null)=>{
    if(marked().length&&!NOT_CELL.includes(c)){
      let allOn=false;
      /* seperti Word: kalau belum semua sel tebal/miring, terapkan ke semua; kalau sudah semua, lepas */
      if(TOGGLE.includes(c)){allOn=true;eachCell(()=>{if(!document.queryCommandState(c))allOn=false;});}
      eachCell(()=>{if(c==='removeFormat')return clearAll();if(TOGGLE.includes(c)&&!allOn&&document.queryCommandState(c))return;document.execCommand(c,false,v);});
      page.dispatchEvent(new Event('input',{bubbles:true}));refresh();stats();return;
    }
    if(c==='removeFormat')return clearAll();focus();if(!((c==='undo'||c==='redo')&&fxStep(c))){document.execCommand(c,false,v);}refresh();stats();};
  const curSize=()=>{const s=getSelection(),m=page.querySelector('.csel');let n=m?document.createTreeWalker(m,NodeFilter.SHOW_TEXT).nextNode()||m:s.anchorNode;if(!n||!page.contains(n))return 11;n=n.nodeType===3?n.parentElement:n;return Math.round(parseFloat(getComputedStyle(n).fontSize)*.75);};
  function setSize(pt){
    const seven=()=>{document.execCommand('styleWithCSS',false,false);document.execCommand('fontSize',false,7);document.execCommand('styleWithCSS',false,true);};
    if(marked().length)eachCell(seven);else{focus();seven();}
    page.querySelectorAll('font[size="7"]').forEach(el=>{const s=document.createElement('span');s.style.fontSize=pt+'pt';s.innerHTML=el.innerHTML;el.replaceWith(s);});
    refresh();
  }
  /* ===== Efek teks untuk teks biasa (di luar bentuk) ===== */
  const fxData=el=>Object.fromEntries(window.WordFx.KEYS.filter(k=>el.dataset[k]).map(k=>[k,el.dataset[k]]));
  const FXCSS=['-webkit-text-stroke','text-shadow','display','-webkit-box-reflect','background-image','background-clip','-webkit-background-clip','-webkit-text-fill-color'];
  function fxPaint(el,d){
    FXCSS.forEach(p=>el.style.removeProperty(p));
    window.WordFx.KEYS.forEach(k=>{if(d[k])el.dataset[k]=d[k];else delete el.dataset[k];});
    for(const[p,v]of Object.entries(window.WordFx.style(d)))el.style.setProperty(p,v);
    el.classList.toggle('tfx',Object.keys(d).length>0);
    if(!el.className)el.removeAttribute('class');
    if(!el.getAttribute('style'))el.removeAttribute('style');
  }
  /* teks terpilih (atau kata di posisi kursor) dipecah menjadi simpul teks utuh */
  function fxNodes(){
    const cs=marked();
    if(cs.length)return cs.flatMap(c=>{const w=document.createTreeWalker(c,NodeFilter.SHOW_TEXT),a=[];let n;while((n=w.nextNode()))if(n.data.trim()&&!n.parentElement.closest('[contenteditable="false"],.eq'))a.push(n);return a;});
    focus();const s=getSelection();if(!s.rangeCount||!page.contains(s.anchorNode))return[];
    const r=s.getRangeAt(0).cloneRange();
    if(r.collapsed){
      const n=r.startContainer;if(n.nodeType!==3)return[];
      const t=n.data;let a=r.startOffset,b=a;
      while(a>0&&!/\s/.test(t[a-1]))a--;while(b<t.length&&!/\s/.test(t[b]))b++;
      if(a===b)return[];r.setStart(n,a);r.setEnd(n,b);
    }
    const w=document.createTreeWalker(page,NodeFilter.SHOW_TEXT),all=[];let n;
    while((n=w.nextNode()))if(r.intersectsNode(n)&&!n.parentElement.closest('[contenteditable="false"],.eq'))all.push(n);
    const out=[];
    for(let t of all){
      const a=t===r.startContainer?r.startOffset:0,b=t===r.endContainer?r.endOffset:t.length;
      if(b<=a||!t.data.slice(a,b).trim())continue;
      if(b<t.length)t.splitText(b);if(a>0)t=t.splitText(a);
      out.push(t);
    }
    return out;
  }
  /* span efek berisi banyak simpul dipecah agar tiap simpul bisa diatur sendiri */
  function fxIsolate(t){
    const p=t.parentElement;
    if(!p.classList.contains('tfx'))return null;
    if(p.childNodes.length===1)return p;
    let mine=null;
    for(const c of[...p.childNodes]){const q=p.cloneNode(false);q.removeAttribute('id');q.appendChild(c);p.before(q);if(c===t)mine=q;}
    p.remove();
    return mine||fxIsolate(t);
  }
  /* patch: kunci data efek dan/atau color; nilai kosong = hapus */
  function fxApplyText(patch){
    const cb=(focus(),caretGet()),before=page.innerHTML,nodes=fxNodes();
    if(!nodes.length)return toast('Blok teks dulu (atau letakkan kursor di dalam kata)');
    const made=[];
    for(const t of nodes){
      let el=fxIsolate(t);
      const d={...(el?fxData(el):{})};
      for(const k of window.WordFx.KEYS)if(k in patch){if(patch[k])d[k]=String(patch[k]);else delete d[k];}
      /* pantulan butuh satu kotak per kata supaya baris tetap bisa membungkus */
      const parts=d.trf?t.data.split(/(\s+)/).filter(Boolean):[t.data];
      let cur=t;
      if(parts.length>1&&el){   /* span lama menjadi pembungkus polos, kata-katanya dibuat span sendiri */
        const keep=el.getAttribute('style');fxPaint(el,{});if(!el.getAttribute('style')&&keep)el.setAttribute('style','');el=null;
      }
      for(let i=0;i<parts.length;i++){
        if(i<parts.length-1)cur.splitText(parts[i].length);
        const next=i<parts.length-1?cur.nextSibling:null;
        if(/\S/.test(cur.data)){
          let sp=el&&parts.length===1?el:null;
          if(!sp){if(!Object.keys(d).length&&!('color' in patch)){made.push(cur);cur=next;continue;}
            sp=document.createElement('span');cur.before(sp);sp.appendChild(cur);}
          if('color' in patch)sp.style.color=patch.color;
          fxPaint(sp,d);
          if(!sp.attributes.length){const c=sp.firstChild;sp.replaceWith(c);made.push(c);}else made.push(sp);
        }else made.push(cur);
        cur=next;
      }
    }
    const s=getSelection(),r=document.createRange();r.setStartBefore(made[0]);r.setEndAfter(made[made.length-1]);s.removeAllRanges();s.addRange(r);lastRange=r.cloneRange();
    fxU.push({before,after:page.innerHTML,cb,ca:caretGet()});if(fxU.length>30)fxU.shift();fxR.length=0;
    page.dispatchEvent(new Event('input',{bubbles:true}));refresh();
    return made;
  }
  function fxClear(){
    const s=getSelection();if(!s.rangeCount)return;const r=s.getRangeAt(0);
    page.querySelectorAll('[data-to],[data-tsh],[data-trf],[data-tgl],[data-tgr]').forEach(el=>{if(r.intersectsNode(el)&&window.WordFx)fxPaint(el,{});});
  }
  /* ===== Fonetik, batas & arsiran karakter, karakter terlampir (mengubah DOM, masuk riwayat urungkan fxU) ===== */
  const snap=()=>({cb:(focus(),caretGet()),before:page.innerHTML});
  function commit(h){
    if(page.innerHTML===h.before)return;
    fxU.push({before:h.before,after:page.innerHTML,cb:h.cb,ca:caretGet()});if(fxU.length>30)fxU.shift();fxR.length=0;
    page.dispatchEvent(new Event('input',{bubbles:true}));refresh();
  }
  const selectNodes=a=>{if(!a.length)return;const r=document.createRange();r.setStartBefore(a[0]);r.setEndAfter(a[a.length-1]);const s=getSelection();s.removeAllRanges();s.addRange(r);lastRange=r.cloneRange();};
  /* keluarkan satu simpul dari pembungkus kelas k; sisanya tetap terbungkus */
  function unwrapFrom(node,k){
    let w;
    while((w=node.parentElement.closest('.'+k))&&page.contains(w)){
      const r=document.createRange();
      r.setStartBefore(w.firstChild);r.setEndBefore(node);const a=r.extractContents();
      if(a.textContent){const c=w.cloneNode(false);c.appendChild(a);w.before(c);}
      r.setStartAfter(node);r.setEndAfter(w.lastChild);const z=r.extractContents();
      if(z.textContent){const c=w.cloneNode(false);c.appendChild(z);w.after(c);}
      w.replaceWith(...w.childNodes);
    }
  }
  function charToggle(k){
    const h=snap(),nodes=fxNodes();
    if(!nodes.length)return toast('Blok teks dulu (atau letakkan kursor di dalam kata)');
    if(nodes.every(t=>t.parentElement.closest('.'+k)))nodes.forEach(t=>unwrapFrom(t,k));
    else{
      let box=null;
      for(const t of nodes){
        if(t.parentElement.closest('.'+k)){box=null;continue;}
        if(box&&box.nextSibling===t){box.appendChild(t);continue;}
        box=document.createElement('span');box.className=k;box.style.cssText=window.WordChar.STYLE[k];t.before(box);box.appendChild(t);
      }
    }
    selectNodes(nodes);commit(h);if(marked().length)getSelection().removeAllRanges();
  }
  const hit=sel=>{const s=getSelection();if(!s.rangeCount||!page.contains(s.anchorNode))return null;const r=s.getRangeAt(0);
    return[...page.querySelectorAll(sel)].find(e=>r.intersectsNode(e)&&(!r.collapsed||e.contains(r.startContainer)))||null;};
  /* kursor harus bisa diletakkan setelah objek di akhir baris */
  const tail=el=>{if(!el.nextSibling)el.after(document.createTextNode('\u200b'));};
  const baseOf=ru=>[...ru.childNodes].filter(n=>n.nodeName!=='RT'&&n.nodeName!=='RP');
  function clearAll(){
    const h=snap(),s=getSelection();
    document.execCommand('removeFormat');fxClear();
    if(s.rangeCount&&!s.isCollapsed&&page.contains(s.anchorNode)){
      const r=s.getRangeAt(0).cloneRange();
      page.querySelectorAll('ruby,.enc').forEach(e=>{if(r.intersectsNode(e))e.replaceWith(...(e.nodeName==='RUBY'?baseOf(e):[document.createTextNode(e.textContent)]));});
      if(page.querySelector('.cbdr,.cshd')){const nodes=fxNodes();nodes.forEach(t=>{unwrapFrom(t,'cbdr');unwrapFrom(t,'cshd');});selectNodes(nodes);}
    }
    commit(h);refresh();stats();
  }
  function phoneticDlg(){
    const C=window.WordChar,h=snap(),sel=getSelection();
    if(!sel.rangeCount||!page.contains(sel.anchorNode))return toast('Blok kata yang akan diberi ejaan dulu');
    const one=sel.isCollapsed&&hit('ruby'),found=[];
    const textOf=r=>{const f=r.cloneContents();f.querySelectorAll('rt,rp').forEach(e=>e.remove());return f.textContent.replace(/\u200b/g,'');};
    const item=r=>{const ru=r.startContainer.childNodes[r.startOffset],rt=ru&&ru.nodeName==='RUBY'&&r.endOffset===r.startOffset+1&&ru.querySelector('rt');return{r,text:textOf(r),ruby:rt?rt.textContent:'',el:rt?ru:null};};
    const addRuby=e=>{const r=document.createRange();r.selectNode(e);found.push(item(r));};
    if(one)addRuby(one);
    else{
      const sr=sel.getRangeAt(0).cloneRange();
      page.querySelectorAll('ruby').forEach(e=>{if(!sr.collapsed&&sr.intersectsNode(e))addRuby(e);});
      for(const t of fxNodes())for(const m of t.data.matchAll(/[^\s\u200b]+/g)){const r=document.createRange();r.setStart(t,m.index);r.setEnd(t,m.index+m[0].length);found.push(item(r));}
      found.sort((a,b)=>a.r.compareBoundaryPoints(Range.START_TO_START,b.r));
    }
    if(!found.length)return toast('Blok kata yang akan diberi ejaan dulu');
    /* Mono: satu baris per huruf. Grup: satu baris per paragraf */
    const mono=()=>found.flatMap(x=>{
      if(x.el){const c=[...x.text];return c.length>1&&!x.ruby?c.map((ch,i)=>({...x,text:ch,part:i})):[x];}
      let at=x.r.startOffset;return[...x.text].map(ch=>{const r=document.createRange();r.setStart(x.r.startContainer,at);at+=ch.length;r.setEnd(x.r.startContainer,at);return item(r);});});
    const blockOf=n=>(n.nodeType===1?n:n.parentElement).closest('p,li,td,th,h1,h2,h3,h4,h5,h6,blockquote,div');
    const group=list=>{const out=[];for(const x of list){const p=out[out.length-1];
      if(p&&blockOf(p.r.startContainer)===blockOf(x.r.startContainer)){const r=p.r.cloneRange();r.setEnd(x.r.endContainer,x.r.endOffset);out[out.length-1]={r,text:textOf(r),ruby:p.ruby+x.ruby,el:null,grouped:true};}
      else out.push({...x});}return out;};
    const had=found.some(x=>x.el);
    let items=had?found.map(x=>({...x})):mono();
    if(items.length>200)return toast('Pilihan terlalu panjang');
    const first=found.find(x=>x.el),ort=first&&first.el.querySelector('rt');
    const al=first?first.el.dataset.al:'121',off=first?+first.el.dataset.off||0:0;
    const size=ort?parseFloat(ort.style.fontSize)||5:Math.max(4,Math.round(curSize()/2));
    const cur=(document.queryCommandValue('fontName')||'Calibri').replace(/["']/g,'').split(',')[0];
    const font=ort?ort.style.fontFamily.replace(/["']/g,'')||cur:cur;
    const opt=(list,v)=>list.map(([a,n])=>`<option value="${a}"${a===v?' selected':''}>${n}</option>`).join('');
    const body=`<div class="pg"><div><div class="hd"><span>Teks dasar:</span><span>Teks ruby:</span></div><div class="chtb"></div></div>
      <div class="side"><button data-act="group">Grup</button><button data-act="mono">Mono</button><button data-act="clear">Hapus Bacaan</button><button disabled title="Belum tersedia: butuh kamus pelafalan">Bacaan Default</button></div></div>
      <div class="fm"><label><b>Perataan:</b><select data-al>${opt(C.RAL,al)}</select></label><label><b>Offset:</b><input data-off type="number" min="0" max="50" value="${off}">pt</label>
      <label><b>Font:</b><select data-font>${opt([...new Set([font,...FONTS])].map(f=>[f,f]),font)}</select></label><label><b>Ukuran:</b><input data-pt type="number" min="4" max="36" step=".5" value="${size}">pt</label></div>
      <div>Pratinjau</div><div class="prv"></div>`;
    let d;
    const q=k=>d.querySelector(k);
    const opts=()=>[q('[data-al]').value,+q('[data-pt]').value||size,q('[data-font]').value,+q('[data-off]').value||0];
    const vals=()=>[...d.querySelectorAll('.chtb input[data-i]')].map(e=>e.value.trim());
    const preview=()=>{const v=vals(),o=opts();/* spasi di antara baris ikut ditampilkan */
      const gap=i=>{if(!i)return'';const p=items[i-1],x=items[i];if(p.el&&p.el===x.el)return'';const r=p.r.cloneRange();r.setStart(p.r.endContainer,p.r.endOffset);r.setEnd(x.r.startContainer,x.r.startOffset);return C.esc(textOf(r));};
      q('.prv').innerHTML='<span>'+items.map((x,i)=>gap(i)+(v[i]?C.rubyHTML(C.esc(x.text),v[i],...o):C.esc(x.text))).join('')+'</span>';};
    const rows=()=>{q('.chtb').innerHTML=items.map((x,i)=>`<div class="rw"><input value="${C.esc(x.text)}" readonly tabindex="-1" aria-label="Teks dasar ${i+1}"><input data-i="${i}" value="${C.esc(x.ruby)}" aria-label="Teks ruby ${i+1}" autocomplete="off"></div>`).join('');preview();};
    d=C.dialog(root.querySelector('.wd')||root,'Panduan Fonetik',body,()=>{
      const v=vals(),o=opts(),made=[],kept=[];
      for(let i=items.length-1;i>=0;i--){
        const x=items[i];
        /* huruf yang tidak diberi bacaan dibiarkan apa adanya */
        if(x.part!==undefined){
          if(x.part)continue;
          const group=items.map((y,j)=>y.el===x.el?j:-1).filter(j=>j>=0);
          if(!group.some(j=>v[j])){kept.push(x.r);continue;}
          const base=baseOf(x.el),tpl=base[0]&&base[0].nodeType===1?base[0]:null,frag=document.createDocumentFragment();
          for(const j of group){let n=document.createTextNode(items[j].text);if(tpl){const c=tpl.cloneNode(false);c.append(n);n=c;}
            if(v[j]){const t=document.createElement('template');t.innerHTML=C.rubyHTML('',v[j],...o);const ru=t.content.firstChild;ru.prepend(n);n=ru;}frag.append(n);made.push(n);}
          x.el.replaceWith(frag);continue;}
        if(!v[i]&&!x.el&&!x.grouped){kept.push(x.r);continue;}
        const frag=x.r.extractContents();frag.querySelectorAll('ruby').forEach(ru=>ru.replaceWith(...baseOf(ru)));
        let nodes=[...frag.childNodes];
        if(v[i]){const t=document.createElement('template');t.innerHTML=C.rubyHTML('',v[i],...o);const ru=t.content.firstChild;ru.prepend(frag);x.r.insertNode(ru);tail(ru);nodes=[ru];}
        else x.r.insertNode(frag);
        made.unshift(...nodes);
      }
      /* sorot lagi seluruh teks yang tadi dipilih, termasuk huruf yang tidak diubah */
      for(const n of made)if(n.isConnected){const r=document.createRange();r.selectNode(n);kept.push(r);}
      focus();
      if(kept.length){const a=kept.reduce((p,r)=>r.compareBoundaryPoints(Range.START_TO_START,p)<0?r:p),z=kept.reduce((p,r)=>r.compareBoundaryPoints(Range.END_TO_END,p)>0?r:p),r=document.createRange();
        r.setStart(a.startContainer,a.startOffset);r.setEnd(z.endContainer,z.endOffset);const s=getSelection();s.removeAllRanges();s.addRange(r);lastRange=r.cloneRange();}
      commit(h);
    });
    q('.chbox').classList.add('wide');
    d.addEventListener('click',e=>{const a=e.target.dataset&&e.target.dataset.act;if(!a)return;
      if(a==='clear')d.querySelectorAll('.chtb input[data-i]').forEach(i=>i.value='');
      else{items=a==='group'?group(found):mono();return rows();}
      preview();});
    d.addEventListener('input',e=>{if(e.target.dataset.i!==undefined)items[+e.target.dataset.i].ruby=e.target.value;preview();});
    rows();q('.chtb input[data-i]').focus();
  }
  function encloseDlg(){
    const C=window.WordChar,h=snap(),old=hit('.enc'),s=getSelection();
    if(!s.rangeCount||!page.contains(s.anchorNode))return toast('Letakkan kursor di dokumen dulu');
    const r=s.getRangeAt(0).cloneRange();
    let text=old?old.textContent:'';
    if(!old&&!r.collapsed){
      /* seperti Word: yang dilingkari satu karakter, atau dua huruf/angka Latin pertama */
      const w=document.createTreeWalker(page,NodeFilter.SHOW_TEXT);let n;
      while((n=w.nextNode())){
        if(!r.intersectsNode(n)||n.parentElement.closest('[contenteditable="false"],.eq'))continue;
        const a=n===r.startContainer?r.startOffset:0,part=n.data.slice(a,n===r.endContainer?r.endOffset:n.length);
        if(!part.trim())continue;
        const lead=part.length-part.trimStart().length,m=/^([!-~]{1,2}|[\s\S])/u.exec(part.trimStart());
        text=m[0];r.setStart(n,a+lead);r.setEnd(n,a+lead+text.length);break;
      }
    }
    const shape=old?old.dataset.enc:'circle',mode=old?old.dataset.st:'shrink';
    let recent=[];try{recent=JSON.parse(localStorage.getItem('wd-enc'))||[];}catch{}
    const list=[...new Set([text,...recent,'1','A','a'].filter(Boolean))].slice(0,12);
    const pv=(v,label,html)=>`<label><input type="radio" name="st" value="${v}"${v===mode?' checked':''}><span class="pv">${html}</span>${label}</label>`;
    const body=`<div>Gaya</div><div class="opt">${pv('none','Tanpa','1')}${pv('shrink','Perkecil teks',C.encHTML('1','circle','shrink'))}${pv('enlarge','Perbesar simbol',C.encHTML('1','circle','enlarge'))}</div>
      <div>Penutup</div><div class="two"><div>Teks:<input data-ch maxlength="2" value="${C.esc(text)}" autocomplete="off"><select data-list size="4" aria-label="Daftar teks">${list.map(t=>`<option>${C.esc(t)}</option>`).join('')}</select></div>
      <div>Penutup:<select data-sh size="6" style="height:116px;font-size:16px" aria-label="Bentuk penutup">${Object.keys(C.SYM).map(k=>`<option value="${k}"${k===shape?' selected':''}>${C.SYM[k]}</option>`).join('')}</select></div></div>`;
    const d=C.dialog(root.querySelector('.wd')||root,'Karakter Terlampir',body,d=>{
      const st=d.querySelector('[name=st]:checked').value,ch=d.querySelector('[data-ch]').value.trim();
      if(st==='none'){if(old){const t=document.createTextNode(old.textContent);old.replaceWith(t);selectNodes([t]);commit(h);}return;}
      if(!ch)return toast('Isi karakternya dulu');
      try{localStorage.setItem('wd-enc',JSON.stringify([...new Set([ch,...recent])].slice(0,8)));}catch{}
      const t=document.createElement('template');t.innerHTML=C.encHTML(ch,d.querySelector('[data-sh]').value,st);
      const n=t.content.firstChild;
      focus();
      if(old)old.replaceWith(n);else{r.deleteContents();r.insertNode(n);}
      tail(n);const c=document.createRange();c.setStartAfter(n);s.removeAllRanges();s.addRange(c);lastRange=c.cloneRange();commit(h);
    });
    d.querySelector('[data-list]').addEventListener('change',e=>d.querySelector('[data-ch]').value=e.target.value);
    d.querySelector('[data-ch]').focus();
  }
  page.addEventListener('click',e=>{const o=e.target.closest('ruby,.enc');if(!o||!page.contains(o))return;const r=document.createRange();r.selectNode(o);const s=getSelection();s.removeAllRanges();s.addRange(r);lastRange=r.cloneRange();});
  async function fxMenu(){
    const btn=$('[data-a=txfx]');
    if(wp&&wp._o===btn){closeWP();return;}
    await lib('textfx',()=>window.WordFx);
    const css=o=>Object.entries(o).map(([k,v])=>k+':'+v).join(';').replace(/"/g,'&quot;');
    const tile=(d,colr='#cfe0fb',attr='',title='',size=28)=>`<button ${attr} title="${title}" style="width:42px;height:44px;min-width:0;margin:0;padding:0;border:0;background:#fff;overflow:hidden;font:${size}px Calibri,Carlito,sans-serif"><span style="display:inline-block;line-height:1.1;color:${colr};${css(window.WordFx.style({to:'#7f9fd6',...d}))}">A</span></button>`;
    const head=t=>`<div style="background:#f0f0f0;font-weight:700;padding:4px 8px">${t}</div>`,
      gal=(n,c)=>`<div style="display:grid;grid-template-columns:repeat(${n},42px);gap:4px;padding:4px 8px">${c.join('')}</div>`,
      set=p=>`data-fx="${encodeURIComponent(JSON.stringify(p))}"`,
      none=(t,k)=>head(t)+gal(1,[tile({},'#cfe0fb',set({[k]:''}),t)]),
      item=(t,p)=>`<div class="mi" ${set(p)}><span>${t}</span></div>`,
      pick=k=>`<label class="mi"><span>${XI.colors} Warna lainnya…</span><input type="color" data-fxc="${k}" value="#5b9bd5" hidden></label>`,
      sub=(k,t,ic)=>`<div class="mi" data-sub="${k}"><span style="width:16px;text-align:center;font-weight:700;${ic}">A</span><span>${t}</span><b style="color:#444;font-size:9px;margin-left:auto">▶</b></div>`,
      off=(t,ic)=>`<div class="mi" style="opacity:.4;pointer-events:none"><span style="width:16px;text-align:center">${ic}</span><span>${t}</span></div>`;
    const PRE=WART.map(([tc,to,x])=>({color:tc,to,tow:to?'1':'',tod:'',tsh:x==='shadow'?'br':'',tgl:x==='glow'?tc+'|8':'',trf:x==='reflect'?'1':''}));
    const TH=['#ffffff','#000000','#e7e6e6','#44546a','#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'],
      tint=[1,2,3,4,5].flatMap(r=>TH.map((c,i)=>{const t=i===0?-[.05,.15,.25,.35,.5][r-1]:i===1?[.5,.35,.25,.15,.05][r-1]:i===2?-[.1,.25,.5,.75,.9][r-1]:[.8,.6,.4,-.25,-.5][r-1];return mixC(c,t>0?'#ffffff':'#000000',Math.abs(t));})),
      sw=cs=>`<div style="display:grid;grid-template-columns:repeat(10,18px);gap:2px;padding:4px 8px">${cs.map(c=>`<button ${set({to:c})} title="${c}" style="box-sizing:border-box;width:18px;height:18px;min-width:0;min-height:0;margin:0;padding:0;border:1px solid #bbb;background:${c}"></button>`).join('')}</div>`;
    const shG=(t,keys)=>head(t)+gal(3,keys.map(k=>tile({to:'',tsh:k},'#8faadc',set({tsh:k}),window.WordShape.shadows[k][0]))),
      SHK=Object.keys(window.WordShape.shadows),GC=['#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'];
    const subs={
      to:WordPal({attr:c=>set({to:c}),auto:{attr:set({to:'#000000'})},none:{label:'Tanpa Garis',attr:set({to:'',tow:'',tod:''})},more:pick('to')})+`<div class="mi" data-sub2="tow"><span>Tebal</span><b style="color:#444;font-size:9px;margin-left:auto">▶</b></div>`,
      tsh:none('Tanpa Bayangan','tsh')+shG('Luar',SHK.filter(k=>!/^(in|ps)/.test(k)))+shG('Dalam',SHK.filter(k=>/^in/.test(k)))+shG('Perspektif',SHK.filter(k=>/^ps/.test(k))),
      trf:none('Tanpa Pantulan','trf')+head('Variasi Pantulan')+gal(3,[1,2,3,4,5,6,7,8,9].map(v=>tile({to:'',trf:v},'#8faadc',set({trf:v}),'Pantulan '+v,22))),
      tgl:none('Tanpa Cahaya','tgl')+head('Variasi Cahaya')+gal(6,[5,8,11,18].flatMap(n=>GC.map(c=>tile({tgl:c+'|'+n*.6},'#ffffff',set({tgl:c+'|'+n}),n+' pt'))))+GLOWMORE(XI.colors)+'<div class="mi" data-gopt>Opsi Cahaya…</div>',
      glc:GLOWPAL(),
      tow:[['¼',.25],['½',.5],['¾',.75],['1',1],['1½',1.5],['2¼',2.25],['3',3],['4½',4.5],['6',6]].map(([n,v])=>`<div class="mi" ${set({tow:v})}><span style="width:40px">${n} pt</span><svg width="100" height="10"><path d="M0 5h100" stroke="currentColor" stroke-width="${v*4/3}"/></svg></div>`).join('')
    };
    const html=gal(5,PRE.map((p,i)=>tile(p,p.color,set(p),'Gaya teks '+(i+1),36)))+'<hr class="wpkaki">'+
      sub('to','Garis Luar','border-bottom:3px solid #000')+sub('tsh','Bayangan','text-shadow:2px 2px 2px #0006')+sub('trf','Pantulan','-webkit-box-reflect:below -4px linear-gradient(transparent 40%,#0006)')+sub('tgl','Cahaya','text-shadow:0 0 5px #5b9bd5')+
      off('Gaya Angka','123')+off('Ligatur','fi')+off('Set Gaya','abc');
    const run=p=>{const q={...p};
      /* memilih garis tanpa warna sebelumnya: tebal saja memakai garis hitam */
      if(q.tow&&!('to' in q)){const n=getSelection().anchorNode,e=n&&(n.nodeType===3?n.parentElement:n).closest('.tfx[data-to]');if(!e)q.to='#000000';}
      closeWP();fxApplyText(q);};
    /* warna dan ukuran cahaya pada teks terpilih; ukuran dipertahankan saat hanya warnanya diganti */
    const glowNow=()=>{const n=getSelection().anchorNode,e=n&&(n.nodeType===3?n.parentElement:n).closest('.tfx[data-tgl]');return((e&&e.dataset.tgl)||'').split('|');};
    const glowColor=c=>run({tgl:c+'|'+(glowNow()[1]||8)});
    const fly=(host,key,anchor)=>{
      const old=host.querySelector(':scope>.fly');if(old){const same=old.dataset.k===key;old.remove();if(same)return;}
      const f=document.createElement('div');f.className='wpop fly';f.dataset.k=key;f.innerHTML=subs[key];
      f.style.cssText=`position:fixed;min-width:130px;max-height:${barTop()-8}px;overflow-y:auto;overflow-x:hidden`;host.appendChild(f);rapikanSub(f);
      const r=anchor.getBoundingClientRect(),w=f.offsetWidth,h=f.offsetHeight;
      f.style.left=(r.right+w<=innerWidth?r.right:r.left-w>=0?r.left-w:Math.max(0,innerWidth-w-4))+'px';f.style.top=Math.max(4,Math.min(r.top,barTop()-h-4))+'px';
    };
    openWP(btn,`<div style="width:max-content;min-width:230px">${html}</div>`,e=>{
      const a=e.target.closest('[data-sub]');if(a){fly(wp,a.dataset.sub,a);return;}
      const b=e.target.closest('[data-sub2]');if(b){fly(b.closest('.fly'),b.dataset.sub2,b);return;}
      const g=e.target.closest('[data-glc]');if(g){glowColor(g.dataset.glc);return;}
      if(e.target.closest('[data-gopt]')){const[c,n]=glowNow(),v=parseFloat(String(prompt('Ukuran cahaya (pt)',n||'8')||'').replace(',','.'));if(v>0)run({tgl:(c||'#5b9bd5')+'|'+Math.min(v,50)});return;}
      const t=e.target.closest('[data-fx]');if(t)run(JSON.parse(decodeURIComponent(t.dataset.fx)));});
    if(!wp)return;
    wp._o=btn;
    wp.addEventListener('change',e=>{if(e.target.matches('[data-glcin]'))return glowColor(e.target.value);const k=e.target.dataset.fxc;if(k)run({[k]:e.target.value});});
  }
  /* ===== Daftar: poin, penomoran, bertingkat ===== */
  const liAt=()=>{const s=getSelection();let n=s.rangeCount&&s.anchorNode;if(!n||!page.contains(n))return null;n=n.nodeType===3?n.parentElement:n;const li=n.closest('li');return li&&page.contains(li)?li:null;};
  const rootOf=li=>{let l=li.parentElement;while(l.parentElement.closest('ul,ol')&&page.contains(l.parentElement.closest('ul,ol')))l=l.parentElement.closest('ul,ol');return l;};
  const depthOf=li=>{let d=-1;for(let n=li.parentElement;n&&n!==page;n=n.parentElement)if(window.WordList.isList(n))d++;return Math.max(0,Math.min(d,8));};
  const specOf=l=>(l.dataset.ls&&window.WordList.parse(l.dataset.ls))||window.WordList.BASE[l.tagName.toLowerCase()].map(x=>x.slice());
  const keepSel=fn=>{const s=getSelection(),a=[s.anchorNode,s.anchorOffset,s.focusNode,s.focusOffset];fn();if(a[0]&&a[0].isConnected&&a[2].isConnected)try{s.setBaseAndExtent(...a);}catch{}};
  const retag=(l,tag)=>{if(l.tagName===tag)return l;const n=document.createElement(tag);for(const a of l.attributes)n.setAttribute(a.name,a.value);n.style.listStyleType='';
    keepSel(()=>{while(l.firstChild)n.appendChild(l.firstChild);l.replaceWith(n);});return n;};
  /* satu langkah urungkan untuk seluruh perubahan daftar */
  function lsStep(fn){
    focus();const before=page.innerHTML,cb=caretGet();if(fn()===false)return;
    window.WordList.renumber(page);fxU.push({before,after:page.innerHTML,cb,ca:caretGet()});if(fxU.length>30)fxU.shift();fxR.length=0;
    page.dispatchEvent(new Event('input',{bubbles:true}));refresh();
  }
  function lsRemove(){lsStep(()=>{if(!liAt())return false;for(let i=0;i<9&&liAt();i++)document.execCommand(liAt().parentElement.tagName==='OL'?'insertOrderedList':'insertUnorderedList');});}
  /* whole=true: ganti seluruh 9 level (daftar bertingkat); selain itu hanya level di posisi kursor */
  function lsApply(levels,whole){
    lsStep(()=>{
      const ordered=levels[0][0]!=='bullet';
      if(!liAt())document.execCommand(ordered?'insertOrderedList':'insertUnorderedList');
      let li=liAt();if(!li){toast('Letakkan kursor di paragraf dulu');return false;}
      const d=depthOf(li);let l=rootOf(li),spec=specOf(l);
      if(whole){spec=levels.map(x=>x.slice());}
      else{const[f,t]=levels[0];spec[d]=[f,f==='bullet'?t:t.replace('%1','%'+(d+1))];}
      const own=li.parentElement,tag=spec[whole?0:d][0]==='bullet'?'UL':'OL';
      if(whole){l=retag(l,tag);l.querySelectorAll('ul,ol').forEach(x=>retag(x,spec[Math.min(8,depthOf(x.querySelector('li')||li))][0]==='bullet'?'UL':'OL'));}
      else{const r=own===l;const n=retag(own,tag);n.style.listStyleType='';if(r)l=n;}
      l=rootOf(liAt()||li);l.dataset.ls=JSON.stringify(spec);l.style.listStyleType='';l.querySelectorAll('ul,ol').forEach(x=>x.style.listStyleType='');
    });
  }
  function lsLevel(n){const li=liAt();if(!li)return;const d=n-depthOf(li);for(let i=0;i<Math.abs(d);i++)exec(d>0?'indent':'outdent');}
  const LSF=[['decimal','1, 2, 3'],['decimalZero','01, 02, 03'],['upperRoman','I, II, III'],['lowerRoman','i, ii, iii'],['upperLetter','A, B, C'],['lowerLetter','a, b, c'],['bullet','Poin'],['none','(tanpa)']];
  const fmtSel=(v,cls,list)=>`<select class="${cls}">${list.map(([k,t])=>`<option value="${k}"${k===v?' selected':''}>${t}</option>`).join('')}</select>`;
  const lsSaved=k=>{const a=store.get(k,[]);return Array.isArray(a)?a:[];};
  function lsDefine(kind){
    if(kind==='ul'){
      const d=dlgTetap('Poin Baru','<label>Karakter poin <input type="text" maxlength="2" class="lc" value="★" style="width:60px"></label><div style="display:flex;flex-wrap:wrap;gap:4px">'+['★','◆','▶','→','♣','♥','☐','☑','–','✱','☛','⬤'].map(c=>`<button type="button" data-ch="${c}" style="width:32px;height:32px">${c}</button>`).join('')+'</div>',()=>{
        const c=d.querySelector('.lc').value.trim();if(!c){toast('Isi karakternya');return false;}
        store.set('lsbul',[...new Set([c,...lsSaved('lsbul')])].slice(0,7));lsApply([['bullet',c]]);});
      d.addEventListener('click',e=>{const b=e.target.closest('[data-ch]');if(b)d.querySelector('.lc').value=b.dataset.ch;});
    }else if(kind==='ol'){
      const d=dlgTetap('Format Nomor Baru',`<label>Gaya nomor ${fmtSel('decimal','lf',LSF.slice(0,6))}</label><label>Teks sebelum <input type="text" class="lp" maxlength="20" style="width:100px"></label><label>Teks sesudah <input type="text" class="ls" maxlength="10" value="." style="width:60px"></label>`,()=>{
        const v=[d.querySelector('.lf').value,d.querySelector('.lp').value.replace(/%/g,'')+'%1'+d.querySelector('.ls').value.replace(/%/g,'')];
        store.set('lsnum',[v,...lsSaved('lsnum').filter(x=>x.join()!==v.join())].slice(0,5));lsApply([v]);});
    }else{
      const li=liAt(),cur=li?specOf(rootOf(li)):window.WordList.MULTI[0],style=kind==='style';
      const d=dlg(style?'Gaya Daftar Baru':'Daftar Bertingkat Baru',(style?'<label>Nama gaya <input type="text" class="ln" maxlength="30" value="Gaya Daftar 1" style="flex:1;width:auto;min-width:0"></label>':'')+
        '<div style="font-size:12px;color:#666">%1 = nomor level 1, %2 = nomor level 2, dan seterusnya.</div><div>'+
        cur.map((l,i)=>`<div style="display:flex;gap:4px;align-items:center;margin:3px 0"><span style="width:50px">Level ${i+1}</span>${fmtSel(l[0],'lf',LSF)}<input type="text" class="lt" maxlength="40" value="${attr(l[1])}" style="flex:1;min-width:60px"></div>`).join('')+'</div>',()=>{
        const t=[...d.querySelectorAll('.lt')],spec=[...d.querySelectorAll('.lf')].map((f,i)=>[f.value,f.value==='bullet'?(/%/.test(t[i].value)||!t[i].value?'●':t[i].value):t[i].value,...(cur[i][2]?[1]:[])]);
        if(style){const n=d.querySelector('.ln').value.trim()||'Gaya Daftar';store.set('lsstyle',[{n,s:spec},...lsSaved('lsstyle').filter(x=>x.n!==n)].slice(0,9));}
        lsApply(spec,true);});
      d.querySelector('.dg').classList.add('tetap');
    }
  }
  function lsValue(){
    const li=liAt();if(!li)return;
    const d=dlgTetap('Atur Nilai Penomoran',`<label>Mulai dari <input type="number" min="1" max="9999" class="lv" value="${+li.dataset.start||1}" style="width:80px"></label><label><input type="checkbox" class="lcont"> Lanjutkan dari daftar sebelumnya</label>`,()=>{
      lsStep(()=>{
        const l=rootOf(li),k=depthOf(li);if(!l.dataset.ls)l.dataset.ls=JSON.stringify(specOf(l));l.querySelectorAll('ul,ol').forEach(x=>x.style.listStyleType='');l.style.listStyleType='';
        let v=Math.max(1,Math.min(9999,+d.querySelector('.lv').value||1));
        if(d.querySelector('.lcont').checked){
          const all=[...page.querySelectorAll('ul,ol')].filter(x=>!x.parentElement.closest('ul,ol')),prev=all.slice(0,all.indexOf(l)).reverse().find(x=>x.tagName===l.tagName);
          if(prev){let c=[];window.WordList.items(prev,(x,dp)=>{c[dp]=x.dataset.start?+x.dataset.start:(c[dp]??0)+1;c.length=dp+1;});v=(c[k]??0)+1;}
        }
        li.dataset.start=v;
      });});
  }
  function lsMenu(kind){
    const btn=curAnchor;
    if(wp&&wp._o===btn){closeWP();return;}
    if(!window.WordList)return lib('lists',()=>window.WordList).then(()=>lsMenu(kind));
    const L=window.WordList,li=liAt(),cur=li?specOf(rootOf(li)):null,dp=li?depthOf(li):0;
    const acts2=[],add=v=>`data-ls="${acts2.push(v)-1}"`;
    const bar='<i style="flex:1;border-top:2px solid #aaa;margin-left:3px"></i>';
    const tile=(inner,fn,w=64,h=64,on=false,title='')=>`<button ${add(fn)} title="${title}" style="box-sizing:border-box;width:${w}px;height:${h}px;min-width:0;margin:0;padding:3px 5px;border:${on?'3px solid #a8c6ee':'1px solid #ababab'};background:#fff;color:#000;font:13px Calibri,Carlito,sans-serif;display:flex;flex-direction:column;justify-content:center;overflow:hidden;white-space:nowrap">${inner}</button>`;
    const none=(w,h)=>tile('<span style="align-self:center;font-size:15px">Tanpa</span>',lsRemove,w,h,!li,'Tanpa daftar');
    const lines=(spec,w,h,fn,name)=>{const head=spec.some(l=>/[A-Za-z]{3}/.test(l[1])&&l[0]!=='bullet');
      const rows=[0,1,2].map(i=>{const chap=spec[1][0]==='none',m=chap&&i?'':L.marker(spec,i,[1,1,1]);
        return `<span style="display:flex;align-items:center;margin:4px 0;padding-left:${head||spec===L.MULTI[4]?0:i*9}px"><b style="font-weight:400">${esc(m)}</b>${head||spec===L.MULTI[4]||spec===L.MULTI[5]?`<span style="color:#888;margin-left:3px">Judul ${i+1}</span>`:bar}</span>`;}).join('');
      return tile(rows,fn,w,h,!!cur&&JSON.stringify(cur)===JSON.stringify(spec),name);};
    const gal=(n,w,c)=>`<div style="display:grid;grid-template-columns:repeat(${n},${w}px);gap:8px;padding:8px">${c.join('')}</div>`;
    const head=t=>`<div style="background:#f0f0f0;font-weight:700;padding:5px 8px">${t}</div>`;
    const item=(t,fn,ok=true)=>ok?`<div class="mi" ${add(fn)}><span>${t}</span></div>`:`<div class="mi" style="opacity:.4;pointer-events:none"><span>${t}</span></div>`;
    const levels=li?`<div class="mi" data-lv="1"><span>Ubah Level Daftar</span><b style="margin-left:auto;font-size:9px">▶</b></div>`:item('Ubah Level Daftar',null,false);
    let html;
    if(kind==='ul'){
      const all=[...L.BULLETS,...lsSaved('lsbul').filter(c=>!L.BULLETS.includes(c))];
      html=head('Pustaka Poin')+gal(6,48,[none(48,48),...all.map(c=>tile(`<span style="align-self:center;font-size:24px">${esc(c)}</span>`,()=>lsApply([['bullet',c]]),48,48,!!cur&&cur[dp][1]===c,'Poin '+c))])+'<hr>'+levels+item('Tentukan Poin Baru…',()=>lsDefine('ul'));
    }else if(kind==='ol'){
      const all=[...L.NUMS.map(([f,s])=>[f,'%1'+s]),...lsSaved('lsnum')];
      html=head('Pustaka Penomoran')+gal(3,82,[none(82,92),...all.map(([f,t])=>tile([1,2,3].map(n=>`<span style="display:flex;align-items:center;margin:4px 0">${esc(t.replace('%1',L.num(f,n)))}${bar}</span>`).join(''),()=>lsApply([[f,t]]),82,92,!!cur&&cur[dp][0]===f&&cur[dp][1]===t.replace('%1','%'+(dp+1))))])+
        '<hr>'+levels+item('Tentukan Format Nomor Baru…',()=>lsDefine('ol'))+item('Atur Nilai Penomoran…',lsValue,!!li&&cur[dp][0]!=='bullet');
    }else{
      const names=['1) a) i)','1. 1.1. 1.1.1.','Poin ❖ ➢ ■','Article / Section','1 1.1 1.1.1','I. A. 1.','Chapter'],mine=lsSaved('lsstyle').filter(x=>L.parse(JSON.stringify(x.s)));
      html=(cur?head('Daftar Saat Ini')+gal(3,94,[lines(cur,94,94,()=>{},'Daftar saat ini')]):'')+
        head('Pustaka Daftar')+gal(3,94,[none(94,94),...L.MULTI.map((s,i)=>lines(s,94,94,()=>lsApply(s,true),names[i]))])+
        (mine.length?head('Gaya Daftar')+gal(3,94,mine.map(x=>lines(x.s,94,94,()=>lsApply(x.s,true),x.n))):'')+
        '<hr>'+levels+item('Tentukan Daftar Bertingkat Baru…',()=>lsDefine('ml'))+item('Tentukan Gaya Daftar Baru…',()=>lsDefine('style'));
    }
    openWP(btn,`<div style="max-height:65vh;overflow-y:auto;overflow-x:hidden;width:max-content">${html}</div>`,e=>{
      const lv=e.target.closest('[data-lv]');
      if(lv){const old=wp.querySelector('.fly');if(old){old.remove();return;}
        const f=document.createElement('div');f.className='wpop fly';f.style.cssText=`position:fixed;min-width:130px;max-height:${barTop()-8}px;overflow-y:auto`;
        f.innerHTML=Array.from({length:9},(_,i)=>`<div class="mi${i===dp?' cur':''}" data-n="${i}"><span style="padding-left:${i*8}px">Level ${i+1}</span></div>`).join('');wp.appendChild(f);
        const r=lv.getBoundingClientRect(),w=f.offsetWidth,h=f.offsetHeight;f.style.left=(r.right+w<=innerWidth?r.right:Math.max(0,r.left-w))+'px';f.style.top=Math.max(4,Math.min(r.top,barTop()-h-4))+'px';return;}
      const n=e.target.closest('[data-n]');if(n){closeWP();lsLevel(+n.dataset.n);return;}
      const t=e.target.closest('[data-ls]');if(t){closeWP();acts2[+t.dataset.ls]();}});
    if(wp)wp._o=btn;
  }
  function blocks(){
    const cs=marked();
    if(cs.length)return cs.flatMap(c=>{const b=[...c.querySelectorAll('p,h1,h2,h3,li,blockquote')];return b.length?b:[c];});
    focus();const s=getSelection();if(!s.rangeCount)return[];
    let bl=[...page.querySelectorAll('p,h1,h2,h3,li,blockquote')].filter(el=>s.containsNode(el,true)&&!el.classList.contains('pgap'));
    if(!bl.length){let n=s.anchorNode;n=n.nodeType===3?n.parentElement:n;const e=n.closest('p,h1,h2,h3,li,blockquote');if(e&&page.contains(e))bl=[e];}
    return bl;
  }
  function refresh(){
    STATE.forEach(c=>{const b=root.querySelector(`[data-a="${c}"]`);if(b)b.classList.toggle('on',document.queryCommandState(c));});
    const f=(document.queryCommandValue('fontName')||'').replace(/["']/g,'');
    if(FONTS.includes(f)){$('[data-s=font]').value=f;ddSync('font');}
    const sz=curSize();if(SIZES.includes(sz)){$('[data-s=size]').value=sz;ddSync('size');}
    syncNums();ctxCaret();
    const an=getSelection().anchorNode,ae=an&&page.contains(an)&&(an.nodeType===3?an.parentElement:an);
    for(const k of ['cbdr','cshd']){const b=root.querySelector(`[data-a="${k}"]`);if(b)b.classList.toggle('on',!!(ae&&ae.closest('.'+k)));}
  }
  function stats(){
    if(window.WordList)window.WordList.renumber(page);
    let t=page.innerText;page.querySelectorAll('tr.pghd').forEach(r=>t=t.replace(r.innerText,''));t=t.trim();const h=dims()[1];
    $('.wc').textContent=(t?t.split(/\s+/).length:0)+' kata';
    $('.pg').textContent='Halaman 1 dari '+(cfg.cols>1?Math.max(1,Math.ceil(page.offsetHeight/h)):pgCount);
    if(!paging)sched();
  }

  /* tata letak halaman & penggaris */
  function drawRuler(){
    const[w]=dims(),[,mr,,ml]=cfg.m,u=37.795/2;
    let h=`<div class="rs" style="left:0;width:${ml}px"></div><div class="rs" style="right:0;width:${mr}px"></div><div class="mid" style="left:${ml}px;width:${w-ml-mr}px"></div>`;
    for(let i=-Math.ceil(ml/u);i<=Math.ceil((w-ml)/u);i++){const x=ml+i*u;if(x<0||x>w)continue;
      h+=i%2?`<i class="tk" style="left:${x}px"></i>`:(i?`<b style="left:${x}px">${Math.abs(i/2)}</b>`:`<b style="left:${x}px">0</b>`);}
    ruler.innerHTML=h+`<div class="mk" data-side="l" style="left:${ml-5}px"></div><div class="mk" data-side="r" style="left:${w-mr-5}px"></div>`;
    ruler.style.width=w+'px';
  }
  function fitMargin(){
    /* margin yang tadi diperkecil kembali seperti semula di kertas yang lebih besar */
    const k0=cfg.keep;if(k0&&k0.cut.every((v,i)=>v===cfg.m[i])){cfg.m=[...k0.m];cfg.gut=k0.gut;setSel('margin',Object.keys(MG).find(k=>MG[k].every((v,i)=>Math.abs(v-cfg.m[i])<1))||'custom');}
    cfg.keep=null;
    const[w,h]=dims(),m=[...cfg.m];let cut=false;
    [[0,2,h],[3,1,w]].forEach(([a,b,len])=>{const sum=m[a]+m[b];if(len-sum<48){const k=Math.max(0,len*.8<48?len-48:len*.2)/sum;m[a]*=k;m[b]*=k;cut=true;}});
    if(cut){cfg.keep={m:cfg.m,gut:cfg.gut||0,cut:m};cfg.m=[...m];cfg.gut=0;setSel('margin','custom');toast('Margin diperkecil agar muat di kertas ini');}
  }
  function apply(){
    const[w,h]=dims(),[mt,mr,mb,ml]=cfg.m;
    Object.assign(page.style,{width:w+'px',minHeight:h+'px',padding:`${mt}px ${mr}px ${mb}px ${ml}px`,columnCount:cfg.cols>1?cfg.cols:'auto',columnGap:(cfg.gap??47.24)+'px',columnRule:cfg.sep&&cfg.cols>1?'1px solid #000':''});
    /* vertikal: tinggi kertas tetap, baris bertambah ke kiri sehingga halaman melebar */
    const tv=cfg.tdir==='ea';page.classList.toggle('tv',tv);
    Object.assign(page.style,{writingMode:tv?'vertical-rl':'',height:tv?h+'px':'',minWidth:tv?w+'px':''});if(tv)page.style.width='max-content';
    page.style.setProperty('--ph',h+'px');page.classList.toggle('col',cfg.cols>1);
    page.style.setProperty('--fml',ml+'px');page.style.setProperty('--fmr',mr+'px');
    const ty=cfg.typo;page.style.lineBreak=ty&&ty.level==='strict'?'strict':'';page.style.setProperty('text-spacing-trim',ty&&ty.comp==='punct'?'trim-both':'');
    [['--mt',mt],['--mr',mr],['--mb',mb],['--ml',ml]].forEach(([k,v])=>paper.style.setProperty(k,v+'px'));
    const va=cfg.va&&cfg.va!=='top'&&!tv&&cfg.cols<2?cfg.va:'';
    Object.assign(page.style,{display:va?'flex':'',flexDirection:va?'column':'',justifyContent:{center:'center',bottom:'flex-end',both:'space-between'}[va]||''});
    const gr=cfg.grid&&cfg.grid!=='n';
    if(gr||page.dataset.dgrid){page.style.lineHeight=gr?(cfg.lp||18)+'pt':'';page.style.letterSpacing=gr&&cfg.grid!=='l'?((cfg.cp||11)-11)+'pt':'';page.dataset.dgrid=gr?'1':'';}
    const L=cfg.lnum||{};page.style.setProperty('--lns',(L.start||1)-1);page.style.setProperty('--lnd',(L.from??0.2)*37.795+'px');
    drawRuler();if(autoFit)fit();stats();
  }
  ruler.addEventListener('mousedown',e=>{
    const mk=e.target.closest('.mk');if(!mk)return;e.preventDefault();
    const side=mk.dataset.side,left=ruler.getBoundingClientRect().left;
    const mv=ev=>{const x=(ev.clientX-left)/(zoom/100),[w]=dims();
      if(side==='l')cfg.m[3]=Math.round(Math.max(0,Math.min(x,w-cfg.m[1]-120)));else cfg.m[1]=Math.round(Math.max(0,Math.min(w-x,w-cfg.m[3]-120)));apply();};
    addEventListener('mousemove',mv);addEventListener('mouseup',()=>removeEventListener('mousemove',mv),{once:true});
  });
  const desk=$('.desk');
  /* sesuaikan lebar halaman dengan layar (ponsel/tablet); tidak pernah memperbesar lewat 100% */
  function fit(){
    const avail=desk.clientWidth-12;if(avail<=0)return;
    if(vmode==='web'||vmode==='outline'){if(zoom!==100)setZoom(100);return;}
    const v=Math.max(20,Math.min(100,Math.floor(avail/(dims()[0]+2)*100)));
    if(v!==zoom)setZoom(v);
  }
  function setMode(edit){
    const wd=$('.wd'),was=wd.classList.contains('reading');
    applyMode(edit);
    if(was===!edit)return;
    if(edit){stopSpeech();showTab('home',smallScr());}else showTab('rtools',false);
  }
  /* ===== text to speech (mode baca) ===== */
  let ttsRun=0,ttsAt=0,ttsOn=false,ttsRate=1;
  const readable=()=>{const q='p,h1,h2,h3,h4,h5,h6,li,td,th,blockquote,pre';
    return [...page.querySelectorAll(q)].filter(el=>!el.closest('.pgap')&&!el.querySelector(q)&&el.textContent.trim());};
  const engine=()=>window.OfficeNative&&window.OfficeNative.Tts;
  function say(text,rate){
    const t=engine();if(t)return t.speak({text,rate});
    if(!window.speechSynthesis)return Promise.reject(new Error('Perangkat ini tidak mendukung text to speech'));
    return new Promise((ok,no)=>{const u=new SpeechSynthesisUtterance(text);u.lang='id-ID';u.rate=rate;u.onend=()=>ok();u.onerror=e=>no(new Error('Gagal membacakan teks: '+e.error));speechSynthesis.speak(u);});
  }
  function hush(){ttsRun++;const t=engine();if(t)t.stop();else if(window.speechSynthesis)speechSynthesis.cancel();}
  function ttsUi(on){ttsOn=on;const b=$('.rtools [data-a=tplay]');b.querySelector('em').innerHTML=on?RT.pause:RT.play;b.querySelector('.lbl').textContent=on?'Jeda':'Bacakan';}
  function stopSpeech(){if(ttsOn)hush();ttsUi(false);ttsAt=0;if(window.CSS&&window.CSS.highlights)window.CSS.highlights.delete('wdtts');}
  function ttsMark(el){
    if(window.CSS&&window.CSS.highlights){const r=document.createRange();r.selectNodeContents(el);window.CSS.highlights.set('wdtts',new window.Highlight(r));}
    const desk=$('.desk'),r=el.getBoundingClientRect(),d=desk.getBoundingClientRect();
    if(r.top<d.top||r.bottom>d.bottom)desk.scrollTop+=r.top-d.top-24;
  }
  async function speakFrom(i){
    hush();const run=ttsRun,list=readable();ttsUi(true);
    for(;i<list.length;i++){
      ttsAt=i;ttsMark(list[i]);
      /* mesin suara Android membatasi panjang teks per ucapan */
      for(const part of list[i].textContent.match(/[\s\S]{1,1500}(?:\s|$)|[\s\S]{1,1500}/g)){
        try{await say(part,ttsRate);}catch(e){if(run===ttsRun){ttsUi(false);toast(e.message||'Gagal membacakan teks');}return;}
        if(run!==ttsRun||!page.isConnected)return;
      }
    }
    stopSpeech();
  }
  function firstVisible(){const top=$('.desk').getBoundingClientRect().top;return Math.max(0,readable().findIndex(el=>el.getBoundingClientRect().bottom>top+4));}
  function skip(d){const n=readable().length;if(!n)return;const i=Math.max(0,Math.min(n-1,(ttsAt||firstVisible())+d));if(ttsOn)speakFrom(i);else{ttsAt=i;ttsMark(readable()[i]);}}
  function applyMode(edit){page.contentEditable=edit?'true':'false';$('.wd').classList.toggle('reading',!edit);$$('.status [data-m]').forEach(b=>b.classList.toggle('on',(b.dataset.m==='edit')===edit));$$('.b[data-a="read"]').forEach(b=>b.classList.toggle('on',!edit));}
  function setZoom(v){zoom=v;sheet.style.zoom=ruler.style.zoom=v/100;$('.zr').value=v;$('.zv').textContent=v+'%';place();}

  /* berkas */
  const setContent=h=>{docId=Date.now();page.innerHTML=(h&&window.WordClean(h))||'<p><br></p>';dtRefresh(page);pick(null);stats();};
  function openFile(file){return Loader.run(file.name,'word',()=>openRaw(file));}
  async function openRaw(file){
    const ext=file.name.split('.').pop().toLowerCase();
    try{
      await lib('clean',()=>window.WordClean);
      hdr=ftr='';cfg.hf={};cfg.tdir='';cfg.typo=null;cfg.hyph=null;hyphApply();
      if(ext==='docx'){
        const buf=await file.arrayBuffer();
        await lib('mammoth',()=>window.mammoth);
        let mbuf=buf,maths=[];
        try{  /* Mammoth membuang rumus Word (OMML): ganti dulu dengan token, lalu pulihkan sebagai MathML */
          await lib('jszip',()=>window.JSZip);await lib('omml',()=>window.WordMath);
          const pr=await WordMath.prepare(buf,window.JSZip);mbuf=pr.buf;maths=pr.maths;
        }catch(e){mbuf=buf;maths=[];toast('Rumus tidak terbaca: '+e.message);}
        let html;
        try{await lib('jszip',()=>window.JSZip);await lib('textfx',()=>window.WordFx);await lib('lists',()=>window.WordList);await lib('docxread',()=>window.WordRead);html=await WordRead.read(mbuf,window.JSZip);}
        catch(e){html=(await mammoth.convertToHtml({arrayBuffer:mbuf})).value;toast('Format asli tidak terbaca: '+e.message);}
        if(maths.length)html=window.WordMath.inject(html,maths);
        setContent(html);
        STYX.reset();try{  /* header, footer, dan tata letak halaman asli dibaca terpisah dari isi */
          await lib('jszip',()=>window.JSZip);await lib('docxio',()=>window.WordDocx);
          const r=await WordDocx.readDocx(buf,window.JSZip);await STYX.load(buf);
          hdr=r.hdr;ftr=r.ftr;cfg.hf=r.hf;
          if(r.size){cfg.size=r.size;cfg.land=r.land;}
          Object.assign(cfg,{va:'',sect:'',grid:'n',hfd:null,lnum:null});cfg.va=r.va;cfg.sect=r.sect;cfg.hfd=r.hfd;cfg.gut=r.gut||0;cfg.gutPos='l';if(r.m){cfg.m=r.m;cfg.m[3]+=cfg.gut;}if(r.size==='custom'){cfg.cw=r.cw;cfg.ch=r.ch;}
          cfg.lnum=r.lnum||null;acts.ln(r.ln||'');setSel('ln',r.ln||'');cfg.cols=r.cols||1;cfg.gap=r.gap;cfg.sep=r.sep;cfg.colf=r.colf;setSel('cols',colKey());cfg.tdir=r.tdir||'';cfg.typo=r.typo;cfg.hyph=r.hyph||null;hyphApply();
        }catch(e){toast('Header/footer asli tidak terbaca: '+e.message);}
        apply();
      }
      else if(ext==='txt'){setContent((await file.text()).split(/\n/).map(l=>'<p>'+(esc(l)||'<br>')+'</p>').join(''));}
      else setContent(new DOMParser().parseFromString(await file.text(),'text/html').body.innerHTML);   /* dibersihkan di setContent */
      setName(file.name.replace(/\.(html?|txt)$/i,'.docx'));
      if(ext==='docx'){
        await lib('jszip',()=>window.JSZip).catch(()=>{});
        const lost=await OfficeNative.lossy(await file.arrayBuffer(),'docx',window.JSZip);
        if(lost.length){setName(OfficeNative.copyName(file.name,'docx'));toast('Disimpan sebagai salinan agar asli aman. Belum didukung: '+lost.join(', '));}
      }
    }catch(e){setName(OfficeNative.copyName(file.name,'docx'));Loader.fail(e.message);}
  }
  /* ===== penanda perubahan, konfirmasi, draf otomatis ===== */
  let saved=null,dirty=false,pending=null,timer=0,off=true,queue=Promise.resolve();   /* off: draf belum boleh ditulis */
  const sig=()=>[cleanHTML().replace(/ class="(sel)?"| sel(?=")/g,''),hdr,ftr,JSON.stringify(cfg),paper.style.background].join('\u0001');
  const idb=(mode,fn)=>new Promise((ok,no)=>{const o=indexedDB.open('alethra-word',1);
    o.onupgradeneeded=()=>o.result.createObjectStore('d');o.onerror=()=>no(o.error);
    o.onsuccess=()=>{const db=o.result,t=db.transaction('d',mode),r=fn(t.objectStore('d'));
      t.oncomplete=()=>{db.close();ok(r.result);};t.onerror=t.onabort=()=>{db.close();no(t.error);};};});
  let warned=false;
  const DK='draft'+(root.dataset.slot||''); /* tiap dokumen terbuka punya draf sendiri */
  const draft=(mode,fn)=>queue=queue.then(()=>idb(mode,fn)).catch(()=>{if(!warned){warned=true;toast('Draf otomatis tidak bisa disimpan');}});
  let lastDraft=0,dtimer=0;
  function check(force){
    clearTimeout(timer);timer=0;clearTimeout(dtimer);if(off||saved===null)return;
    const now=sig();dirty=now!==saved;$('.fn').classList.toggle('dirty',dirty);
    const o=sopt();
    if(!dirty||(!o.auto&&!(o.keep&&force==='keep'))){draft('readwrite',s=>s.delete(DK));return;}
    if(!o.auto&&force!=='keep')return;
    const wait=lastDraft+o.every*60000-Date.now();
    if(!force&&wait>0){dtimer=setTimeout(check,wait);return;}
    lastDraft=Date.now();
    const d={name,html:cleanHTML(),hdr,ftr,cfg:JSON.parse(JSON.stringify(cfg)),bg:paper.style.background,at:Date.now()};draft('readwrite',s=>s.put(d,DK));
  }
  const mark=()=>{saved=sig();off=false;dirty=false;$('.fn').classList.remove('dirty');};
  /* pola Ubah Gaya; tombol terakhir adalah tombol utama */
  function ask(msg,buttons,title){
    const m=document.createElement('div');m.className='ov';m.style.zIndex=999;
    m.innerHTML='<div class="dg tetap" role="alertdialog"><h3></h3><div class="db"></div><div class="dbt" style="flex-wrap:wrap"></div></div>';
    m.querySelector('h3').textContent=title||'Simpan perubahan?';m.querySelector('.db').textContent=msg;m.querySelector('.db').style.cssText='white-space:pre-line;overflow-wrap:anywhere;line-height:1.6';
    const row=m.querySelector('.dbt');
    buttons.forEach(([label,fn],i)=>{const b=document.createElement('button');b.textContent=label;if(i===buttons.length-1)b.className='ok';b.onclick=()=>{m.remove();if(fn)fn();};row.appendChild(b);});
    $('.wd').appendChild(m);
  }
  function guard(next){
    check();if(!dirty)return next();
    ask('Perubahan pada dokumen ini belum disimpan.',[['Batal'],['Buang perubahan',()=>{if(sopt().keep)check('keep');next(true);}],['Simpan dulu',saveDocx]]);
  }
  const savedNow=()=>{if(pending!==null){saved=pending;pending=null;check();}};
  async function begin(){
    mark();off=true;
    const d=await idb('readonly',s=>s.get(DK)).catch(()=>null);
    const go=async()=>{if(opts.file)await openFile(opts.file);mark();focus();};
    if(!d)return go();
    Loader.hide();ask(`Ada draf belum disimpan:\n${d.name}\n${new Date(d.at).toLocaleString('id-ID')}`,[
      ['Buang draf',()=>{draft('readwrite',s=>s.delete(DK));go();}],
      ['Pulihkan',async()=>{await lib('clean',()=>window.WordClean);setName(d.name);hdr=WordClean(d.hdr);ftr=WordClean(d.ftr);Object.assign(cfg,d.cfg);for(const k of ['h1','f1','h2','f2'])if(cfg.hf&&cfg.hf[k])cfg.hf[k]=WordClean(cfg.hf[k]);paper.style.background=d.bg;setContent(d.html);apply();saved='';off=false;check();}]],'Pulihkan draf?');
  }
  const alive=()=>{if(root.isConnected)return true;check();off=true;
    removeEventListener('office:done',gDone);removeEventListener('pagehide',flush);removeEventListener('beforeunload',unload);document.removeEventListener('visibilitychange',flush);mo.disconnect();return false;};
  const gDone=()=>{if(alive())savedNow();},flush=()=>{if(alive())check(true);},unload=e=>{if(alive()){check();if(dirty){e.preventDefault();e.returnValue='';}}};
  const mo=new MutationObserver(()=>{if(!timer)timer=setTimeout(check,1500);});
  mo.observe($('.wd'),{subtree:true,childList:true,characterData:true,attributes:true});
  addEventListener('office:done',gDone);addEventListener('pagehide',flush);addEventListener('beforeunload',unload);document.addEventListener('visibilitychange',flush);
  const watch=setInterval(()=>{if(!alive())clearInterval(watch);},1000);
  const st0=document.createElement('style');st0.textContent='.wd .fn.dirty::before{content:"\\25CF  "}';root.appendChild(st0);

  function saveOther(fmt){
    const esc=t=>t.replace(/&/g,'&amp;').replace(/</g,'&lt;'),base=name.replace(/\.[A-Za-z0-9]{1,5}$/,'');
    const data=fmt==='txt'?page.innerText:`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(base)}</title></head><body>${cleanHTML()}</body></html>`;
    const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data],{type:fmt==='txt'?'text/plain':'text/html'}));
    a.download=base+'.'+fmt;pending=null;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000);toast('Disalin ke '+a.download);
  }
  /* arah teks dokumen disimpan sebagai w:textDirection di sectPr terakhir */
  async function tdSave(blob,v){
    const z=await window.JSZip.loadAsync(blob),f='word/document.xml',x=await z.file(f).async('string');
    const i=x.lastIndexOf('<w:sectPr'),j=x.indexOf('</w:sectPr>',i);if(i<0||j<0)return blob;
    const sec=x.slice(i,j).replace(/<w:textDirection[^>]*\/>/,''),m=sec.search(/<w:(bidi|rtlGutter|docGrid|printerSettings|sectPrChange)\b/),k=m<0?sec.length:m;
    z.file(f,x.slice(0,i)+sec.slice(0,k)+`<w:textDirection w:val="${v==='ea'?'tbRl':'lrTbV'}"/>`+sec.slice(k)+x.slice(j));
    return z.generateAsync({type:'blob',mimeType:blob.type});
  }
  /* penanda sementara dari docx-io diganti pemisah section (sectPr) dan pemisah bungkus teks asli */
  async function brkSave(blob){
    const z=await window.JSZip.loadAsync(blob),f='word/document.xml';let x=await z.file(f).async('string');
    x=x.replace(/<w:t(?: [^>]*)?>\uE000TWB<\/w:t>/g,'<w:br w:type="textWrapping" w:clear="all"/>');
    const last=(x.match(/<w:sectPr[ >](?:(?!<w:sectPr[ >])[\s\S])*?<\/w:sectPr>(?=\s*<\/w:body>)/)||[])[0];
    const types=[cfg.sect||'nextPage'];
    const re=/<w:p(?: [^>]*[^\/>])?>(?:(?!<\/w:p>|<w:p[ >\/])[\s\S])*?\uE000SEC:(\w+)(?:(?!<\/w:p>)[\s\S])*<\/w:p>/g;
    x.replace(re,(m,t)=>(types.push(t),m));
    if(last&&types.length>1){
      const sp=i=>{let s=last.replace(/<w:type [^>]*\/>/,'').replace('<w:pgSz',`<w:type w:val="${types[i]}"/><w:pgSz`);if(i)s=s.replace(/<w:titlePg[^>]*\/>/,'');return s;};
      let i=0;x=x.replace(re,()=>`<w:p><w:pPr>${sp(i++)}</w:pPr></w:p>`);
      x=x.replace(last,()=>sp(types.length-1));
    }
    z.file(f,x);return z.generateAsync({type:'blob',mimeType:blob.type});
  }
  async function saveDocx(){
    try{
      if(sopt().fmt!=='docx'){pick(null);if(eqc)eqc.hide();return saveOther(sopt().fmt);}
      pick(null);if(eqc)eqc.hide();await lib('docx',()=>window.docx);await lib('jszip',()=>window.JSZip);await lib('textfx',()=>window.WordFx);await lib('lists',()=>window.WordList);await lib('docxio',()=>window.WordDocx);
      if(page.querySelector('li[data-mk],.tfx,.eq[data-omml],img[data-shape],img[data-wrap=tight],img[data-wrap=through]'))await lib('jszip',()=>window.JSZip);   /* perlu untuk menyimpan rumus */
      dtRefresh(page);const bs=$('[data-s=bsty]').value,snap=sig();
      let blob=await WordDocx.toBlob({styles:STYX.classes(),JSZip:window.JSZip,page,name,cfg,D,hdr,ftr,hfx:cfg.hf,rtl:page.dir==='rtl',lineNumbers:page.classList.contains('ln')&&(page.dataset.lnm||'1'),
        border:bs?{style:bs,w:+$('[data-s=bw]').value,color:$('[data-s=bcol]').value,pt:(()=>{try{return JSON.parse(paper.dataset.pb).pt;}catch{return null;}})()}:null,pageColor:paper.style.background});blob=await STYX.save(blob);
      if(cfg.tdir)blob=await tdSave(blob,cfg.tdir);
      if(page.querySelector('.sec,.twb'))blob=await brkSave(blob);
      const a=document.createElement('a');a.href=URL.createObjectURL(blob);
      a.download=/\.docx$/i.test(name)?name:name+'.docx';pending=snap;a.click();if(!(window.OfficeNative&&OfficeNative.isNative))savedNow();setTimeout(()=>URL.revokeObjectURL(a.href),1000);toast('Tersimpan: '+a.download);
    }catch(e){toast('Gagal menyimpan: '+e.message);}
  }

  /* cari & ganti */
  const f1=$('.f1'),f2=$('.f2');
  /* layar sentuh: pilih hasil pencarian tanpa memunculkan keyboard; ketuk teks untuk mengetik lagi */
  const noKb=el=>{if(!matchMedia('(pointer:coarse)').matches)return;el.setAttribute('inputmode','none');el.addEventListener('pointerdown',()=>el.removeAttribute('inputmode'),{once:true});};
  let found=null,foundQ='';
  function matches(q){
    const w=document.createTreeWalker(page,NodeFilter.SHOW_TEXT),segs=[];let text='',blk=null,n;
    while((n=w.nextNode())){
      if(n.parentElement.closest('.pgap'))continue;
      const b=n.parentElement.closest('p,div,li,td,th,h1,h2,h3,h4,h5,h6,blockquote,pre');
      if(blk&&b!==blk)text+='\n';
      blk=b;segs.push([n,text.length]);text+=n.data;
    }
    const low=text.replace(/\u00a0/g,' ').toLowerCase(),key=q.toLowerCase(),out=[];
    const at=(pos,isEnd)=>{let i=segs.length-1;while(i>0&&(isEnd?segs[i][1]>=pos:segs[i][1]>pos))i--;return[segs[i][0],pos-segs[i][1]];};
    for(let i=low.indexOf(key);i>=0;i=low.indexOf(key,i+key.length)){
      const r=document.createRange();r.setStart(...at(i));r.setEnd(...at(i+key.length,true));out.push(r);
    }
    return out;
  }
  function clearFind(){found=null;if(window.CSS&&window.CSS.highlights)window.CSS.highlights.delete('wdfind');}
  function showCount(list){const q=f1.value,l=q?list||matches(q):[];
    $('.fcnt').textContent=q?(found?l.findIndex(r=>r.compareBoundaryPoints(Range.START_TO_START,found)===0)+1:0)+'/'+l.length:'';}
  function selectFound(){const s=getSelection();s.removeAllRanges();s.addRange(found.cloneRange());}
  function findNext(){const q=f1.value;if(!q)return;
    const list=matches(q);
    if(!list.length){clearFind();showCount(list);toast('Tidak ditemukan');return;}
    const sel=getSelection();
    const from=found&&page.contains(found.startContainer)?found:(sel.rangeCount&&page.contains(sel.anchorNode)?sel.getRangeAt(0):null);
    const same=q===foundQ&&from===found;
    found=(from&&list.find(r=>{const c=r.compareBoundaryPoints(Range.START_TO_START,from);return same?c>0:c>=0;}))||list[0];
    foundQ=q;showCount(list);
    if(window.CSS&&window.CSS.highlights)window.CSS.highlights.set('wdfind',new Highlight(found));else selectFound();
    /* gulung area dokumen ke hasil, di bawah panel Cari */
    const desk=$('.desk'),r=found.getBoundingClientRect(),d=desk.getBoundingClientRect(),pb=fd.getBoundingClientRect().bottom;
    const y=Math.min(d.bottom-30,Math.max(d.top+d.height/2,pb+30));
    desk.scrollTop+=r.top+r.height/2-y;
    if(r.left<d.left||r.right>d.right)desk.scrollLeft+=r.left-d.left-24;
  }
  function replaceAll(){const t=f1.value;if(!t)return;let c=0;const re=new RegExp(t.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'gi'),w=document.createTreeWalker(page,NodeFilter.SHOW_TEXT);
    for(let n;n=w.nextNode();)n.nodeValue=n.nodeValue.replace(re,()=>{c++;return f2.value;});toast(c+' penggantian dibuat');stats();}


/* ===== Paginasi: tiap halaman terpisah, ukuran sama ===== */
const tRows=t=>[...t.rows].filter(r=>!r.classList.contains('pgap'));
let PG_GAP=16;let pgCount=1,paging=false,pgT=0;let vmode='print';
const cleanHTML=()=>{const c=page.cloneNode(true);c.querySelectorAll('.pgap').forEach(x=>x.remove());c.querySelectorAll('.msel').forEach(x=>x.classList.remove('msel'));
  /* lebar tab dan garis Batang dihitung ulang saat ditampilkan, tidak disimpan */
  c.querySelectorAll('.wtab').forEach(x=>{x.removeAttribute('style');x.removeAttribute('data-l');});c.querySelectorAll('[data-bar]').forEach(x=>{x.removeAttribute('data-bar');x.style.backgroundImage=x.style.backgroundSize=x.style.backgroundPosition=x.style.backgroundRepeat='';});
  return c.innerHTML;};
function sched(){clearTimeout(pgT);pgT=setTimeout(paginate,120);}
function paginate(){
  if(!root.isConnected)return;
  paging=true;
  page.querySelectorAll('.pgap').forEach(x=>x.remove());
  WordPara.layout(page,STYX.tabsOf);
  if(vmode!=='print'){page.style.minHeight='';paging=false;place();return;}
  const h=dims()[1],mt=cfg.m[0],mr=cfg.m[1],mb=cfg.m[2],ml=cfg.m[3],G=PG_GAP,T=h+G,ch=h-mt-mb;
  if(cfg.tdir==='ea'){page.style.minHeight=h+'px';pgCount=1;paging=false;renderHF(1,0);place();return;}
  if(cfg.cols>1){page.style.minHeight=h+'px';pgCount=Math.max(1,Math.ceil(page.offsetHeight/h));paging=false;lnMarks();renderHF(pgCount,0);return;}
  const sc=()=>page.offsetHeight?page.getBoundingClientRect().height/page.offsetHeight:1;
  const Y=el=>(el.getBoundingClientRect().top-page.getBoundingClientRect().top)/sc(),H=el=>el.getBoundingClientRect().height/sc();
  const units=[];[...page.children].forEach(c=>{if(/^(UL|OL)$/.test(c.tagName))units.push(...c.children);else units.push(c);});
  /* tabel lanjut ke halaman berikutnya per baris (seperti Word); baris header diulang tidak dilakukan.
     Baris yang tersambung sel gabungan (rowspan) pindah bersama. */
  const splitTable=t=>{
    const rows=[...t.rows],groups=[];let end=0;
    rows.forEach((r,i)=>{if(i>=end)groups.push([]);groups[groups.length-1].push(r);
      end=Math.max(end,i+1,...[...r.cells].map(c=>i+(c.rowSpan||rows.length-i)));});
    /* baris judul + baris isi pertama tidak dipisah; judul disalin ke atas tiap halaman lanjutan */
    let n=Math.min(+t.dataset.rep||0,rows.length),head=[];
    if(n){while(n&&groups.length&&n>0){const g=groups.shift();head.push(...g);n-=g.length;}
      if(groups.length)groups[0].unshift(...head);else groups.push([...head]);}
    const hh0=head.length?Y(head[head.length-1])+H(head[head.length-1])-Y(head[0]):0;
    const cols=Math.max(1,...rows.map(r=>[...r.cells].reduce((a,c)=>a+c.colSpan,0)));
    for(const[gi,g] of groups.entries()){
      const top=Y(g[0]),bot=Y(g[g.length-1])+H(g[g.length-1]),k=Math.floor(top/T);
      if(bot<=k*T+h-mb+.5||bot-top>ch||top<=k*T+mt+2)continue;
      const sp=document.createElement('tr'),td=document.createElement('td');
      sp.className='pgap';sp.contentEditable='false';td.colSpan=cols;sp.appendChild(td);g[0].before(sp);
      const hh=(k+1)*T+mt-Y(g[0]),a=Math.max(0,k*T+h-Y(sp));
      if(hh<=0){sp.remove();continue;}
      /* celah antarhalaman selebar kertas, digambar oleh div di dalam sel */
      const left=(td.getBoundingClientRect().left-page.getBoundingClientRect().left)/sc();
      td.style.cssText=`height:${hh}px`;
      td.innerHTML=`<div style="position:relative;height:${hh}px"><div style="position:absolute;top:0;height:${hh}px;left:${-left}px;width:${page.offsetWidth}px;`+
        `background:linear-gradient(to bottom,#fff ${a}px,#aaa ${a}px,#aaa ${a+1}px,#ececec ${a+1}px,#ececec ${a+G-1}px,#aaa ${a+G-1}px,#aaa ${a+G}px,#fff ${a+G}px)"></div></div>`;
      if(gi&&head.length&&hh0<ch/2)for(const r of head){
        const c=r.cloneNode(true);c.className=(c.className+' pgap pghd').trim();c.contentEditable='false';
        c.removeAttribute('id');c.querySelectorAll('[id]').forEach(x=>x.removeAttribute('id'));c.querySelectorAll('.sel').forEach(x=>x.classList.remove('sel'));
        g[0].before(c);}
    }
  };
  /* celah sampai awal halaman berikutnya, disisipkan sebelum el */
  const gapBefore=(el,k)=>{
    const sp=document.createElement(el.parentNode===page?'div':'li');
    sp.className='pgap';sp.contentEditable='false';sp.style.display='flow-root';el.before(sp);
    const y0=Y(sp),hh=(k+1)*T+mt-Y(el),a=Math.max(0,k*T+h-y0);
    if(hh>0)sp.style.cssText=`display:flow-root;height:${hh}px;`+(sp.tagName==='DIV'?`margin:0 -${mr}px 0 -${ml}px;`:'list-style:none;')+
      `background:linear-gradient(to bottom,transparent ${a}px,#aaa ${a}px,#aaa ${a+1}px,#ececec ${a+1}px,#ececec ${a+G-1}px,#aaa ${a+G-1}px,#aaa ${a+G}px,transparent ${a+G}px)`;
    else sp.remove();
  };
  const keeps=el=>el.dataset.kn==='1'||(/^H[1-6]$/.test(el.tagName)&&el.dataset.kn!=='0');
  /* tinggi yang harus ikut satu halaman dengan el: rantai "jaga dengan berikutnya" + awal blok sesudahnya */
  const chainBottom=i=>{
    let j=i;while(j+1<units.length&&keeps(units[j]))j++;
    const x=units[j];if(j===i||x.classList.contains('pb'))return 0;
    if(x.tagName==='TABLE'){const r=x.rows[Math.min(1,x.rows.length-1)];return r?Y(r)+H(r):0;}
    const line=parseFloat(getComputedStyle(x).lineHeight)||20;return Y(x)+Math.min(H(x),line*2);
  };
  let lastBot=mt,brk=false;
  for(const[i,el] of units.entries()){
    if(el.classList.contains('pb')){brk=el.dataset.sec||true;continue;}
    if(brk){const jenis=brk;brk=false;let k=Math.floor(Math.max(0,lastBot-1)/T);
        if(jenis==='evenPage'&&k%2||jenis==='oddPage'&&!(k%2))k++;
      if(Y(el)<(k+1)*T+mt)gapBefore(el,k);}
    const ht=H(el);if(!ht)continue;
    if(keeps(el)){const k=Math.floor(Y(el)/T),end=chainBottom(i);
      if(end>k*T+h-mb&&end-Y(el)<=ch&&Y(el)>k*T+mt+2){gapBefore(el,k);}}
    if(el.tagName==='TABLE'&&(ht>ch||Y(el)+ht>Math.floor(Y(el)/T)*T+h-mb)){splitTable(el);lastBot=Math.max(lastBot,Y(el)+H(el));continue;}
    const top=Y(el),k=Math.floor(top/T);
    if(top+ht>k*T+h-mb&&ht<=ch&&top>k*T+mt+2)gapBefore(el,k);
    lastBot=Math.max(lastBot,Y(el)+ht);
  }
  if(brk){const k=Math.floor(Math.max(0,lastBot-1)/T);lastBot=(k+1)*T+mt;}   /* pemisah halaman di akhir dokumen */
  pgCount=Math.max(1,Math.ceil((lastBot+mb+G)/T));
  page.style.minHeight=(pgCount*T-G)+'px';
  paging=false;lnMarks();renderHF(pgCount,G);
  $('.pg').textContent='Halaman 1 dari '+pgCount;place();
}
page.addEventListener('load',sched,true);
if(document.fonts&&document.fonts.ready)document.fonts.ready.then(sched);

/* Cetak: susun ulang tanpa celah antarhalaman supaya tiap halaman pas dengan kertas, lengkap dengan header/footer */
function printDoc(){
  if(vmode!=='print')acts.vw('print');
  const[w,h]=dims();let st=document.getElementById('wd-print');
  if(!st){st=document.createElement('style');st.id='wd-print';document.head.appendChild(st);}
  st.textContent=`@page{size:${w}px ${h}px;margin:0}@media print{.wd .page .pb{page-break-after:auto!important;break-after:auto!important}}`;   /* pemisah sudah diwakili celah paginasi */
  const po=Object.assign({draw:true,bg:false},store.get('prn',{}));
  st.textContent+=`@media print{${po.draw?'':'.wd .page img[data-shape]{visibility:hidden!important}'}${po.bg?'.wd .paper,.wd .paper *{-webkit-print-color-adjust:exact;print-color-adjust:exact}':'.wd .paper,.wd .paper .page{background:#fff!important}.wd .paper .wml{display:none!important}'}}`;
  PG_GAP=0;paginate();
  const done=()=>{removeEventListener('afterprint',done);PG_GAP=16;paginate();};
  addEventListener('afterprint',done);
  window.print();
}

/* ===== Header, Footer, Nomor Halaman, tanda sudut tiap halaman ===== */
let hdr='',ftr='';
/* varian: cfg.hf = {t: halaman pertama beda, e: ganjil/genap beda, h1,f1: pertama, h2,f2: genap} */
const hfVar=k=>{const x=cfg.hf||{};return x.t&&k===0?'1':x.e&&k%2===1?'2':'';};
const hfGet=(t,v)=>v?(cfg.hf[t+v]||''):t==='h'?hdr:ftr;
const hfPut=(t,v,html)=>{if(v)cfg.hf[t+v]=html;else if(t==='h')hdr=html;else ftr=html;};
const pnRoman=n=>{let r='';for(const[v,c]of[[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']])while(n>=v){r+=c;n-=v;}return r;};
const pnHTML=(html,k,n)=>{const t=document.createElement('div');t.innerHTML=html;t.querySelectorAll('.pn').forEach(x=>x.textContent=x.classList.contains('rm')?pnRoman(k+1):k+1);t.querySelectorAll('.pt').forEach(x=>x.textContent=n);return t.innerHTML;};
/* ===== Ubah Gaya: preset per gaya, ikut tersimpan di .docx ===== */
function styMod(){
  const PART='word/alethra-styles.json',wd=$('.wd')||$('.paper').closest('.wd');let M={};
  /* properti gaya induk ("Gaya berdasarkan") diwarisi; seen mencegah lingkaran */
  const eff=(i,o=M[i]||{},seen=[+i])=>{const b=o.base;if(b===undefined||b===''||seen.includes(+b))return o;const{name,next,key,hide,auto,base,...p}=eff(+b,M[b]||{},[...seen,+b]);return{...p,...o};};
  const ASIAN=['SimSun','Microsoft YaHei','PMingLiU','MS Mincho','MS Gothic','Malgun Gothic','Noto Sans CJK SC'];
  /* font Latin bawaan gaya (tanpa CSS gaya yang diubah), agar mengganti font Asia saja tidak ikut mengubah font Latin */
  const latin=i=>{const sh=wd.querySelector('style.stycss')?.sheet,x=document.createElement(STY[i][1]);x.className=STY[i][2];if(sh)sh.disabled=true;$('.page').appendChild(x);
    const f=getComputedStyle(x).fontFamily.split(',')[0].replace(/["']/g,'').trim();x.remove();if(sh)sh.disabled=false;return f;};
  const full=(i,o)=>{const e=eff(i,o);return e.asian&&!e.font?{...e,font:latin(i)}:e;};
  const sel=i=>{const[,k,c]=STY[i];return c?'.'+c:k==='p'?'p:not([class])':k==='i'?'i:not([class])':k;};
  const css=(o,chr)=>{const r=[],a=(k,v)=>{if(v!==undefined&&v!==''&&v!==false&&v!==null)r.push(k+':'+v);};
    a('font-family',(o.font||o.asian)&&`'${o.font||'Calibri'}'${o.asian?`,'${o.asian}'`:''}`);a('font-size',o.size&&o.size+'pt');if(o.b!==undefined)a('font-weight',o.b?700:400);if(o.i!==undefined)a('font-style',o.i?'italic':'normal');
    const deco=[o.u&&'underline',(o.strike||o.dstrike)&&'line-through'].filter(Boolean).join(' ');
    a('text-decoration',deco||((o.u===false||o.strike===false||o.dstrike===false)?'none':''));
    if(deco){a('text-decoration-style',o.dstrike?'double':{double:'double',dotted:'dotted',dash:'dashed',wave:'wavy'}[o.ustyle]);if(o.ustyle==='thick')a('text-decoration-thickness','.14em');a('text-decoration-color',o.ucolor);}
    a('color',o.color?rgba(o.color,o.tt):o.fill0==='none'?'transparent':undefined);a('text-align',o.align);a('line-height',o.lhr?(o.lhr==='exact'?o.lhpt+'pt':`max(1.2em,${o.lhpt}pt)`):o.lh);
    if(o.widow!==undefined){a('widows',o.widow?2:1);a('orphans',o.widow?2:1);}a('break-inside',o.klines&&'avoid');a('hyphens',o.nohyph&&'none');a('word-break',o.wbreak&&'break-all');a('line-break',o.kinsoku===false&&'anywhere');a('hanging-punctuation',o.hang===false&&'none');a('vertical-align',o.talign);if(o.asde===false&&o.asdn===false)a('text-autospace','no-autospace');
    a('margin-top',o.before>=0?o.before+'pt':'');a('margin-bottom',o.after>=0?o.after+'pt':'');a('margin-left',o.left&&o.left+'cm');a('margin-right',o.right&&o.right+'cm');a('text-indent',o.first&&o.first+'cm');
    if(o.caps!==undefined)a('text-transform',o.caps?'uppercase':'none');if(o.small!==undefined)a('font-variant-caps',o.small?'small-caps':'normal');a('letter-spacing',o.sp!==undefined&&o.sp!==''?o.sp+'pt':'');
    if(o.emph){const m={dot:'filled dot',comma:'filled sesame',circle:'open circle',underDot:'filled dot'}[o.emph]||'none';a('-webkit-text-emphasis',m);a('text-emphasis',m);if(o.emph==='underDot'){a('-webkit-text-emphasis-position','under right');a('text-emphasis-position','under right');}}
    if(o.va||o.pos){const up=o.va==='super'?'.35em':o.va==='sub'?'-.2em':'0pt';a('position','relative');a('top',`calc(0pt - ${up} - ${+o.pos||0}pt)`);if(o.va)a('font-size',o.size?+(o.size*.65).toFixed(1)+'pt':'.65em');}
    if(o.kern!==undefined&&o.kern!=='')a('font-kerning',+o.kern?'normal':'none');
    a('font-variant-ligatures',{none:'no-common-ligatures no-discretionary-ligatures no-historical-ligatures',standard:'common-ligatures',standardContextual:'common-ligatures contextual',historical:'historical-ligatures',all:'common-ligatures discretionary-ligatures historical-ligatures contextual'}[o.lig]);
    a('font-variant-numeric',[{tabular:'tabular-nums',proportional:'proportional-nums'}[o.nsp],{lining:'lining-nums',oldStyle:'oldstyle-nums'}[o.nform]].filter(Boolean).join(' ')||((o.nsp||o.nform)?'normal':''));
    const feat=[+o.sset&&`"ss${String(o.sset).padStart(2,'0')}" 1`,o.calt!==undefined&&`"calt" ${o.calt?1:0}`].filter(Boolean).join(',');a('font-feature-settings',feat);
    /* skala huruf hanya bisa diterapkan pada kotak paragraf */
    if(o.scale&&o.scale!==100&&!chr){a('transform',`scaleX(${o.scale/100})`);a('transform-origin','left top');a('width',+(1e4/o.scale).toFixed(2)+'%');}
    a('-webkit-text-stroke',o.outline&&(o.ow?o.ow+'pt ':'.6px ')+rgba(o.outline,o.ot));a('text-shadow',o.fx?'none':[shadowCss(o),o.glow&&o.gls!==0&&`0 0 ${o.gls?o.gls+'pt':'6px'} ${rgba(o.glow,o.glt)}`].filter(Boolean).join(',')||((o.shadow===false||o.glow==='')?'none':''));
    if(o.rf)a('-webkit-box-reflect',`below ${o.rfd||0}pt linear-gradient(transparent ${100-(o.rfs??55)}%,rgba(0,0,0,${+(1-(o.rft??50)/100).toFixed(2)}))`);
    if(o.list){a('display','list-item');a('list-style-type',lsType(o));a('list-style-position','inside');if(o.list==='bullet'&&b64(o.limg))a('list-style-image',`url("data:image/png;base64,${o.limg}")`);}
    if(o.bxset){r.push(o.bxset==='none'?'border-style:none;box-shadow:none':bsCss(boxOf(o))+`padding:${padCss(padOf(o))}`);}
    else if(o.bs){a('border-'+(o.side||'top'),`${o.bw||1}pt ${o.bs} ${o.bc||'#000'}`);if(o.side==='all')r.push(`border:${o.bw||1}pt ${o.bs} ${o.bc||'#000'}`);a('padding','2px 4px');}
    a('background-color',o.bg);if(o.fx){const t=txCss(o);if(t)r.push(t);}a('break-after',o.keep&&'avoid');a('break-before',o.brk&&'page');return r.join(';');};
  const frameRule=i=>{const f=STY[i][1]!=='i'&&WordPara.frameCss(eff(i,M[i]||{}));if(!f)return '';const q=`.wd.wd .paper .page ${sel(i)}:not([data-nofr])`;
    return `${q}{${f.css}}`+(f.clear?`.wd.wd .paper .page ${sel(i)}+${sel(i)}{${f.clear}}`:'');};
  const paint=()=>{let el=wd.querySelector('style.stycss');if(!el){el=document.createElement('style');el.className='stycss';wd.appendChild(el);}
    el.textContent=Object.entries(M).map(([i,o])=>STY[i]?`.wd.wd .paper .page ${sel(i)}{${css(full(i,o),STY[i][1]==='i')}}${eff(i,o).hidden?`.wd.wd .paper .page:not(.marks) ${sel(i)}{display:none}.wd.wd .paper .page.marks ${sel(i)}{opacity:.55}`:''}${eff(i,o).ctx?`.wd.wd .paper .page ${sel(i)}+${sel(i)}{margin-top:0}.wd.wd .paper .page ${sel(i)}:has(+${sel(i)}){margin-bottom:0}`:''}${mkCss(eff(i,o))?`.wd.wd .paper .page ${sel(i)}::marker{${mkCss(eff(i,o))}}`:''}${alCss(`.wd.wd .paper .page ${sel(i)}`,eff(i,o),i)}${frameRule(i)}`:'').join('');
    wd.querySelectorAll('.gal [data-a^="style:"]').forEach(b=>{const i=b.dataset.a.split(':')[1],o=M[i]||{};b.hidden=!!o.hide;b.querySelector('small').textContent=o.name||STY[i][0];
      b.querySelector('span').style.cssText=css({font:o.font,b:o.b,i:o.i,u:o.u,color:o.color,caps:o.caps,shadow:o.shadow,outline:o.outline,fill0:o.fill0,fx:o.fx},true);});
    $('.page').dispatchEvent(new Event('input',{bubbles:true}));};
  const F=(k,t,type,v,l)=>`<label>${t}${l?`<select data-k="${k}">${l.map(([x,n])=>`<option value="${x}"${String(x)===String(v??'')?' selected':''}>${n}</option>`).join('')}</select>`:`<input data-k="${k}" type="${type}"${type==='checkbox'?(v?' checked':''):` value="${v??(type==='color'?'#000000':'')}"`}${type==='number'?' step="any"':''}>`}</label>`;
  /* hanya kolom yang diubah pengguna yang ditulis */
  const watch=(d,o,after)=>d.addEventListener('input',e=>{const t=e.target,k=t.dataset.k;if(!k)return;o[k]=t.type==='checkbox'?t.checked:t.type==='number'?(t.value===''?'':+t.value):t.value;after&&after();});
  const sub=(title,o,html,done)=>{const n={...o},d=dlg(title,html(n),()=>{Object.assign(o,n);done();},'OK');d.querySelector('.dg').classList.add('mst','sm');watch(d,n);};
  /* kotak pilihan warna seperti Word; v kosong = none (Otomatis / Tanpa warna) */
  const clrPick=(b,cur,start,none,done)=>{const set=v=>{closeWP();done(v);};
    const top=none==='Otomatis',o={label:none,attr:'data-v=""',on:!cur};
    openWP(b,WordPal({attr:c=>`data-v="${c}"`,cur,auto:top?o:null,none:top?null:o,more:WordPalMore('data-more="1"')}),e=>{
      const t=e.target.closest('[data-v],[data-more]');if(!t)return;if(t.dataset.v!==undefined)return set(t.dataset.v);
      closeWP();const inp=document.createElement('input');inp.type='color';inp.value=cur||start;inp.oninput=()=>set(inp.value);WordColorDlg(inp);});};
  /* ===== Format > Font: tab Font dan Lanjutan seperti Word ===== */
  /* st = gaya pemilik: dialog dipakai untuk nomor/butirnya, o hanya berisi format penanda */
  const fontDlg=(i,o,done,st)=>{
    const E=v=>st?{...eff(i,st),...v}:eff(i,v),F=v=>st?{...full(i,st),...v}:full(i,v);
    const chr=STY[i][1]==='i',probe=v=>{const x=document.createElement(STY[i][1]);x.className=STY[i][2];x.style.cssText=css(F(v),chr);$('.page').appendChild(x);const c=getComputedStyle(x),r={c,font:c.fontFamily.split(',')[0].replace(/["']/g,''),size:Math.round(parseFloat(c.fontSize)*1.5)/2,b:+c.fontWeight>=600,i:c.fontStyle==='italic',u:c.textDecorationLine.includes('underline'),strike:c.textDecorationLine.includes('line-through'),caps:c.textTransform==='uppercase',small:c.fontVariantCaps==='small-caps',color:'#'+(c.color.match(/\d+/g)||[0,0,0]).slice(0,3).map(n=>(+n).toString(16).padStart(2,'0')).join('')};
      const keep={};for(const k of ['color','textDecoration','textTransform','fontVariantCaps','letterSpacing','fontFamily','fontSize','fontWeight','fontStyle','textDecorationStyle','textDecorationColor','textEmphasis','textEmphasisPosition','fontKerning','fontVariantLigatures','fontVariantNumeric','fontFeatureSettings','webkitTextStroke','textShadow','webkitBoxReflect','backgroundColor'])keep[k]=c[k];r.keep=keep;x.remove();return r;};
    const n={...o},now=probe(o),e=E(o),val=(k,d)=>e[k]??d;
    const opt=(list,v)=>list.map(([a,t])=>`<option value="${a}"${String(a)===String(v)?' selected':''}>${t}</option>`).join('');
    const sel=(k,t,list,v,extra='')=>`<label class="fdl">${t}<select data-f="${k}" ${extra}>${opt(list,v)}</select></label>`;
    const fsp=(k,v,min,step)=>`<span class="fsp"><input data-f="${k}" type="number" inputmode="decimal" min="${min}" step="${step}" value="${v}" aria-label="${k==='kpt'?'Ukuran minimum kerning':'Sebesar (pt)'}"><span><button type="button" data-fs="1">▲</button><button type="button" data-fs="-1">▼</button></span></span>`;
    const chk=(k,t,v)=>`<label class="fdc"><input type="checkbox" data-f="${k}"${v?' checked':''}>${t}</label>`;
    const fonts=[...(st?[['','(sama dengan teks)']]:[]),...[...new Set([now.font,...FONTS])].map(f=>[f,f])];
    const asian=[['','+Body Asian'],...ASIAN.map(f=>[f,f])];
    const style=(val('b',now.b)?2:0)+(val('i',now.i)?1:0),size=val('size',now.size);
    const sp=+e.sp||0,pos=+e.pos||0;
    const color=(k,t)=>`<div class="fdl">${t}<button type="button" class="fdclr" data-clr="${k}" aria-label="${t}" aria-haspopup="menu"><i></i><span></span><b>▾</b></button></div>`;
    const body=`<div class="fdtabs" role="tablist"><button type="button" role="tab" data-pg="0" class="on">Font</button><button type="button" role="tab" data-pg="1">Lanjutan</button></div>
<div data-pane="0"><h4>Teks Latin</h4><div class="fxg top"><div>${sel('asian','Font teks Asia:',asian,e.asian||'')}${sel('font','Font:',fonts,st?o.font||'':val('font',now.font))}</div>
<label class="fdl">Gaya font:<input data-f="stylen" type="text" readonly tabindex="-1"><select data-f="style" size="3" aria-label="Daftar gaya font">${opt([[0,'Biasa'],[1,'Miring'],[2,'Tebal'],[3,'Tebal Miring']],style)}</select></label>
<label class="fdl">Ukuran:<input data-f="size" type="number" min="1" max="400" step=".5" value="${size}"><select data-f="sizel" size="3" aria-label="Daftar ukuran">${opt(SIZES.map(v=>[v,v]),size)}</select></label></div>
<h4>Semua teks</h4><div class="fxg">${color('color','Warna font:')}
${sel('ustyle','Gaya garis bawah:',[['','(tanpa)'],['single','Tunggal'],['double','Ganda'],['thick','Tebal'],['dotted','Titik-titik'],['dash','Putus-putus'],['wave','Gelombang']],val('u',now.u)?e.ustyle||'single':'')}
${color('ucolor','Warna garis bawah:')}
${sel('emph','Tanda penekanan:',[['','(tanpa)'],['dot','Titik'],['comma','Koma'],['circle','Lingkaran'],['underDot','Titik bawah']],e.emph||'')}</div>
<h4>Efek</h4><div class="fxg two">${chk('strike','Coret',val('strike',now.strike))}${chk('small','Kapital kecil',val('small',now.small))}${chk('dstrike','Coret ganda',e.dstrike)}${chk('caps','Huruf kapital semua',val('caps',now.caps))}${chk('super','Superskrip',e.va==='super')}${chk('hidden','Tersembunyi',e.hidden)}${chk('sub','Subskrip',e.va==='sub')}</div></div>
<div data-pane="1" hidden><h4>Spasi Karakter</h4>
<div class="fdr">${sel('scale','Skala:',[200,150,100,90,80,66,50,33].map(v=>[v,v+'%']),e.scale||100,chr?'disabled title="Tidak tersedia untuk gaya karakter"':'')}</div>
<div class="fdw"><span>Spasi:</span><select data-f="spm">${opt([['0','Normal'],['1','Diperlebar'],['-1','Dipersempit']],Math.sign(sp))}</select><span>Sebesar:</span>${fsp('spv',Math.abs(sp)||'',0,.1)}</div>
<div class="fdw"><span>Posisi:</span><select data-f="posm">${opt([['0','Normal'],['1','Dinaikkan'],['-1','Diturunkan']],Math.sign(pos))}</select><span>Sebesar:</span>${fsp('posv',Math.abs(pos)||'',0,.5)}</div>
<div class="fdw k">${chk('kon','Kerning untuk font',+e.kern>0)}${fsp('kpt',+e.kern||'',1,.5)}<span>pt ke atas</span></div>
<h4>Fitur OpenType</h4>
${sel('lig','Ligatur:',[['','(bawaan)'],['none','Tanpa'],['standard','Standar saja'],['standardContextual','Standar dan kontekstual'],['historical','Historis'],['all','Semua']],e.lig||'')}
${sel('nsp','Spasi angka:',[['','Default'],['proportional','Proporsional'],['tabular','Tabular']],e.nsp||'')}
${sel('nform','Bentuk angka:',[['','Default'],['lining','Sejajar'],['oldStyle','Gaya lama']],e.nform||'')}
${sel('sset','Set gaya:',[['','Default'],...Array.from({length:20},(_,k)=>[k+1,k+1])],e.sset||'')}
${chk('calt','Gunakan Alternatif Kontekstual',e.calt)}</div>
<h4>Pratinjau</h4><div class="fdpv"><i></i><span></span><i></i></div>`;
    const d=dlg('Font',body,()=>{for(const k in o)delete o[k];Object.assign(o,n);done();},'OK');
    d.querySelector('.dg').classList.add('fd','tetap');
    const q=k=>d.querySelector(`[data-f="${k}"]`);
    const paintClr=()=>d.querySelectorAll('[data-clr]').forEach(x=>{const k=x.dataset.clr,c=n[k],sw=x.querySelector('i');sw.hidden=!c;sw.style.background=c||'';x.querySelector('span').textContent=c?'':'Otomatis';
      if(k==='ucolor')x.disabled=!(E(n).u??now.u);});
    const paintPv=()=>{paintClr();q('stylen').value=q('style').selectedOptions[0]?.text||'';const r=probe(n),el=d.querySelector('.fdpv span');el.textContent='Teks Contoh';el.style.cssText='';Object.assign(el.style,r.keep);
      const v=E(n);if(v.pos||v.va){el.style.position='relative';el.style.top=r.c.top||css(v,chr).match(/top:([^;]+)/)?.[1]||'';}
      el.style.transform=v.scale&&v.scale!==100&&!chr?`scaleX(${v.scale/100})`:'';el.style.opacity=v.hidden?.35:'';};
    d.addEventListener('input',ev=>{const t=ev.target,k=t.dataset.f;if(!k)return;const v=t.type==='checkbox'?t.checked:t.value;
      if(k==='style'){n.i=!!(v&1);n.b=!!(v&2);}
      else if(k==='size'||k==='sizel'){if(+v){n.size=+v;if(k==='sizel')q('size').value=v;}}
      else if(k==='ustyle'){n.u=!!v;if(v)n.ustyle=v;else delete n.ustyle;}
      else if(k==='super'||k==='sub'){const other=q(k==='super'?'sub':'super');if(v){other.checked=false;n.va=k;}else n.va='';}
      else if(k==='strike'||k==='dstrike'){n[k]=v;if(v){const other=k==='strike'?'dstrike':'strike';q(other).checked=false;n[other]=false;}}
      else if(k==='spm'||k==='spv'){if(k==='spv'&&q('spm').value==='0'&&+v)q('spm').value='1';const m=+q('spm').value;if(m&&!+q('spv').value)q('spv').value=1;n.sp=m*Math.abs(+q('spv').value||0);}
      else if(k==='posm'||k==='posv'){if(k==='posv'&&q('posm').value==='0'&&+v)q('posm').value='1';const m=+q('posm').value;if(m&&!+q('posv').value)q('posv').value=3;n.pos=m*Math.abs(+q('posv').value||0);}
      else if(k==='kon'||k==='kpt'){if(k==='kpt'&&+v)q('kon').checked=true;if(q('kon').checked&&!+q('kpt').value)q('kpt').value=8;n.kern=q('kon').checked?+q('kpt').value:0;}
      else if(k==='scale')n.scale=+v;
      else if(st&&k==='font'&&!v)delete n.font;
      else n[k]=v;
      if(st&&(k==='size'||k==='sizel')&&!v)delete n.size;
      paintPv();});
    d.addEventListener('click',ev=>{const b=ev.target.closest('[data-pg],[data-clr]');if(!b)return;
      if(b.dataset.pg!==undefined){d.querySelectorAll('[data-pg]').forEach(x=>x.classList.toggle('on',x===b));d.querySelectorAll('[data-pane]').forEach(x=>x.hidden=x.dataset.pane!==b.dataset.pg);return;}
      /* Otomatis (nilai kosong): kembali mengikuti gaya induk */
      const k=b.dataset.clr;clrPick(b,n[k],now.color,'Otomatis',v=>{if(v)n[k]=v;else delete n[k];paintPv();});});
    const def=document.createElement('button');def.type='button';def.textContent='Atur sebagai Default';def.style.marginRight='auto';if(!st)d.querySelector('.dbt').prepend(def);
    /* ::marker hanya mendukung font, ukuran, tebal, miring, warna, dan kapital */
    else{['asian','ustyle','emph','strike','dstrike','super','sub','hidden'].forEach(k=>{q(k).disabled=true;q(k).closest('label').style.opacity=.45;});
      const t=d.querySelector('[data-pg="1"]');t.disabled=true;t.style.opacity=.4;}
    def.onclick=()=>{store.set('stytpl',{...store.get('stytpl',{}),[i]:{...store.get('stytpl',{})[i],...n}});toast('Font ini menjadi default untuk dokumen baru');};
    paintPv();
  };
  /* ===== Format Efek Teks: panel yang sama bentuknya dengan Format Pilihan (bagan) ===== */
  const rgba=(c,t)=>+t&&/^#[0-9a-f]{6}$/i.test(c)?`rgba(${[1,3,5].map(p=>parseInt(c.slice(p,p+2),16)).join(',')},${+(1-t/100).toFixed(2)})`:c;
  const shadowCss=o=>{if(!o.shadow)return '';if(['shc','sht','shb','sha','shd'].every(k=>o[k]===undefined))return '2px 2px 3px #0007';
    const a=(o.sha??45)*Math.PI/180,d=o.shd??2.1,px=v=>+v.toFixed(2)+'pt';
    return `${px(d*Math.cos(a))} ${px(d*Math.sin(a))} ${o.shb??2.25}pt ${rgba(o.shc||'#000000',o.sht??53)}`;};
      /* Format Bentuk: panel "Opsi …" bentuk dan teksnya, gaya sama dengan Format Efek Teks */
      shpPane=(sh,isText,kind,sty)=>{
        if(!document.getElementById('cfshpcss')){const st=document.createElement('style');st.id='cfshpcss';st.textContent=`.wd .cfp .cfrad label{display:flex;align-items:center;gap:8px;padding:5px 2px}.wd .cfp .cfrad input{width:17px;height:17px;margin:0;flex:none}
.wd .cfp details hr{border:0;border-top:1px solid #ddd;margin:6px 0}.wd .cfp .cfclr{display:flex;align-items:center;gap:6px;padding:4px 6px;border:1px solid #ababab;background:#fff}.wd .cfp .cfclr i{width:22px;height:14px;border:1px solid #888}
.wd .cfp .cfpal{display:flex;justify-content:flex-end}.wd .cfp .cfpal .pal{background:#fff;border:1px solid #ababab;box-shadow:0 2px 8px #0003}
.wd .cfp .cfpal .pal{padding:4px;width:max-content}.wd .cfp .cfpal .fit{display:flex;align-items:center;gap:8px}.wd .cfp .cfpal .fit svg{width:18px;height:18px;flex:none}.wd .cfp .cfpal .pr{display:flex;gap:3px}.wd .cfp .cfpal .tn .pr{gap:3px}.wd .cfp .cfpal button.sw{width:19px;height:19px;min-width:0;padding:0;margin:0;flex:none;border:1px solid #999}.wd .cfp .cfpal button.sw.on{outline:2px solid #e8742c}
.wd .cfp .cfpre i{width:20px;height:20px;background:#d6d6d6;border:1px solid #999;border-radius:3px}
.wd .cfp .cfgal{display:grid;grid-template-columns:repeat(6,40px);gap:6px;justify-content:end;max-height:200px;overflow:auto;padding:8px;background:#fff;border:1px solid #ababab}.wd .cfp .cfgal button{width:40px;height:40px;padding:8px;border:1px solid transparent}.wd .cfp .cfgal button.on{border-color:#e8742c}.wd .cfp .cfgal i{display:block;width:22px;height:22px;background:#d6d6d6;border:1px solid #999;border-radius:3px}
.wd .cfp .cfck{display:flex;align-items:center;gap:8px;padding:5px 2px}.wd .cfp .cfta{display:block;padding:4px 2px}.wd .cfp .cfta input,.wd .cfp .cfta textarea{display:block;width:100%;box-sizing:border-box;margin-top:4px;border:1px solid #ababab;padding:5px;font:inherit}.wd .cfp .cfbtn:disabled{opacity:.4}
.wd .cfp .cftr{display:flex;align-items:center;gap:4px}.wd .cfp .cftr input[type=range]{width:96px}.wd .cfp .cftr input[type=number]{width:52px}
.wd .cfp .cfsw{display:grid;grid-template-columns:repeat(6,36px);gap:4px;margin:6px 0}.wd .cfp .cfsw button{width:36px;height:36px;padding:0;border:1px solid #999;background-size:cover}.wd .cfp .cfsw button.on{outline:2px solid #2b579a}.wd .cfp .cfsw svg{width:100%;height:100%}
.wd .cfp .cfbtn{border:1px solid #ababab;background:#fff;padding:4px 12px}.wd .cfp select:disabled{opacity:.45}`;document.head.appendChild(st);}
        const CH=!!sh.dataset.chart,d=CH?{}:sh.dataset,old={...sh.dataset},css=sh.style.cssText,src=sh.getAttribute('src'),alt0=sh.alt;
        let top=isText?1:0,tab=sty?0:1,open={[kind]:1};
        const ov=document.createElement('div'),el=document.createElement('div');ov.className='fxov';el.className='cfp pop';el.setAttribute('role','dialog');el.setAttribute('aria-label',sty?'Format Efek Teks':'Format Bentuk');ov.appendChild(el);$('.wd').appendChild(ov);
        /* bagan: nilai dibaca dari elemen terpilih (isi/garis/teks) dan dari gambarnya (efek) */
        const load=()=>{if(!CH)return;const a=chartState(),t=chartState(true),r=sh.dataset;
          Object.assign(d,{fill:a.fill,line:a.line,lw:a.lw,dash:a.dash,tc:t.fill,to:t.line==='none'?'':t.line,tow:t.lw,tsh:t.sh,tgl:t.gl,sh:r.sh,gl:r.gl,rf:r.rf,se:r.se,bv:r.bv,r3:r.r3});};
        const row=(l,h)=>`<div class="cfr"><span>${l}</span>${h}</div>`,
          pick=(k,l,list,v)=>row(l,`<select data-k="${k}">${list.map(([a,t])=>`<option value="${a}"${String(a)===String(v??'')?' selected':''}>${t}</option>`).join('')}</select>`),
          num=(k,l,v,min,max,step)=>row(l,`<input type="number" data-k="${k}" min="${min}" max="${max}" step="${step}" value="${v}">`),
          clr=(k,l,v)=>row(l,`<input type="color" data-k="${k}" value="${/^#[0-9a-f]{6}$/i.test(v)?v:'#5b9bd5'}">`),
          names=(src,none)=>[['',none],...Object.keys(src).map(v=>[v,src[v][0]])],
          pt=px=>+(px*.75).toFixed(2),PX=v=>v>0?+(v*4/3).toFixed(3):'';
        const refl=k=>{const n=+d[k]||0;return pick(k+'S','Ukuran',[['','Tanpa'],[1,'Kecil'],[2,'Sedang'],[3,'Penuh']],n?(n-1)%3+1:'')+pick(k+'D','Jarak',[[0,'Menempel'],[1,'3 pt'],[2,'6 pt']],n?Math.floor((n-1)/3):0);};
        const effects=t=>{const K=t?{sh:'tsh',rf:'trf',gl:'tgl',bv:'tbv',r3:'tr3'}:{sh:'sh',rf:'rf',gl:'gl',bv:'bv',r3:'r3'},g=(d[K.gl]||'').split('|');
          return[['sh','BAYANGAN',pick(K.sh,'Preset',names(SHAD,'Tanpa'),d[K.sh])],['rf','PANTULAN',refl(K.rf)],
            ['gl','CAHAYA',clr(K.gl+'C','Warna',g[0])+num(K.gl+'N','Ukuran (pt)',g[1]||0,0,50,1)],
            ...(t?[]:[['se','TEPI LEMBUT',num('se','Ukuran (pt)',d.se?pt(d.se):0,0,100,.5)]]),
            ['bv','FORMAT 3-D',pick(K.bv,'Bevel atas',names(BEV,'Tanpa'),d[K.bv])],['r3','ROTASI 3-D',pick(K.r3,'Preset',names(R3D,'Tanpa Rotasi'),d[K.r3])]].filter(x=>!(CH&&t)||x[0]==='sh'||x[0]==='gl');};
        /* Opsi Bentuk › Isi dan garis: susunan seperti panel Format Shape di Word */
        let pal='';
        const radios=(k,list,v)=>`<div class="cfrad" role="radiogroup">${list.map(([a,t])=>`<label><input type="radio" name="cf-${k}" data-k="${k}" value="${a}"${a===v?' checked':''}><span>${t}</span></label>`).join('')}</div>`,
          clrBtn=(k,l,v)=>row(l,`<button type="button" class="cfclr" data-pal="${k}" aria-label="${l}" aria-expanded="${pal===k}"><i style="background:${v}"></i>▾</button>`)+
            (pal===k?`<div class="cfpal">${window.WordPal({attr:c=>`data-c="${c}"`,cur:v,more:'<button type="button" class="fit" data-more-c>'+window.WordMoreIc+' Warna Lainnya…</button>'})}</div>`:''),
          trn=(k,v)=>row('Transparansi',`<span class="cftr"><input type="range" data-k="${k}" min="0" max="100" value="${v}" aria-label="Transparansi"><input type="number" data-k="${k}" min="0" max="100" value="${v}" aria-label="Transparansi (%)">%</span>`),
          off=(on,h)=>on?h:h.replace('<select','<select disabled');
        const fillType=f=>f==='none'?'none':/^(tex|img):/.test(f)?'pic':f.startsWith('pat|')?'pat':f[0]==='g'?'grad':'solid';
        /* Opsi Teks › Efek memakai panel yang sama dengan bentuk, datanya berawalan 't' */
        const onText=()=>!CH&&top&&tab===1,
          V=()=>onText()?Object.fromEntries(Object.keys(d).filter(k=>k[0]==='t').map(k=>[k.slice(1),d[k]])):d,
          T=p=>onText()?Object.fromEntries(Object.entries(p).map(([k,x])=>['t'+k,x])):p,
          hexes=x=>String(x||'').match(/#[0-9a-f]{6}/gi)||[];
        const colorOf=k=>{
          if(/^t(fill|g1|g2)$/.test(k)){const c=hexes(d.tc);return(k==='tg2'?c[c.length-1]:c[0])||'#000000';}
          if(/^t(line|l1|l2)$/.test(k)){const c=hexes(d.to);return(k==='tl2'?c[c.length-1]:c[0])||'#000000';}
          const d2=V();if(/^(sdc|dpc|ctc)$/.test(k))return d2[k]||(k==='dpc'?'#41719c':'#000000');
          if(k==='glc')return(d2.gl||'').split('|')[0]||'#5b9bd5';
          const f=(d.fill||'').split('|'),l=(d.line||'').split('|');
          return({fill:f[0][0]==='#'?f[0]:'#5b9bd5',g1:f[3],g2:f[4],pfg:f[2],pbg:f[3],line:l[0][0]==='#'?l[0]:'#41719c',l1:l[3],l2:l[4]})[k]||'#5b9bd5';};
        const textGrad=(a,c1,c2)=>['g','l',a,c1,c2].join('|');
        const colorPatch=(k,c)=>{
          if(k==='tfill')return{tc:c};if(k==='tline')return{to:c};
          if(k==='tg1'||k==='tg2')return{tc:textGrad(90,k==='tg1'?c:colorOf('tg1'),k==='tg2'?c:colorOf('tg2'))};
          if(k==='tl1'||k==='tl2')return{to:textGrad(90,k==='tl1'?c:colorOf('tl1'),k==='tl2'?c:colorOf('tl2'))};
          const d=V();const f=(d.fill||'').split('|'),l=(d.line||'').split('|');
          if(k==='fill'||k==='line')return{[k]:c};
          if(k==='sdc')return{sdc:c,sh:d.sh||'br'};
          if(k==='dpc'||k==='ctc')return{[k]:c};
          if(k==='glc')return{gl:c+'|'+((d.gl||'').split('|')[1]||8),glt:d.glt||'40'};
          if(k==='g1'||k==='g2'){f[k==='g1'?3:4]=c;return{fill:f.join('|')};}
          if(k==='pfg'||k==='pbg'){f[k==='pfg'?2:3]=c;return{fill:f.join('|')};}
          l[k==='l1'?3:4]=c;return{line:l.join('|')};};
        const fillLine=()=>{
          const f=d.fill||'none',g=f.split('|'),ft=fillType(f),closed=!window.WordShape.open.includes(d.shape);
          const L=d.line||'none',lg=L.split('|'),lt=L==='none'?'none':L[0]==='g'?'grad':'solid';
          let F=radios('fillT',[['none','Tanpa isi'],['solid','Isi solid'],['grad','Isi gradasi'],['pic','Isi gambar atau tekstur'],['pat','Isi pola']],ft)+(ft==='none'?'':'<hr>');
          if(ft==='solid')F+=clrBtn('fill','Warna',colorOf('fill'));
          if(ft==='grad')F+=pick('gt','Jenis',[['l','Linear'],['r','Radial']],g[1])+clrBtn('g1','Warna 1',colorOf('g1'))+clrBtn('g2','Warna 2',colorOf('g2'))+(g[1]==='l'?num('ga','Sudut (°)',g[2],0,359,1):'');
          if(ft==='pic')F+=row('Sisipkan gambar dari','<button type="button" class="cfbtn" data-file>Berkas…</button>')+`<div class="cfsw" aria-label="Tekstur">${textures().map(([n,u],i)=>`<button type="button" data-tx="${i}" title="${n}" aria-label="${n}" class="${f==='tex:'+u?'on':''}" style="background-image:url(${u})"></button>`).join('')}</div>`;
          if(ft==='pat')F+=`<div class="cfsw">${Object.keys(PATS).map(n=>`<button type="button" data-pt="${n}" title="${n}" aria-label="Pola ${n}" class="${g[1]===n?'on':''}"><svg viewBox="0 0 16 16"><path d="${PATS[n]}"/><path d="${PATS[n]}" transform="translate(8 0)"/><path d="${PATS[n]}" transform="translate(0 8)"/><path d="${PATS[n]}" transform="translate(8 8)"/></svg></button>`).join('')}</div>`+clrBtn('pfg','Latar depan',colorOf('pfg'))+clrBtn('pbg','Latar belakang',colorOf('pbg'));
          if(ft!=='none')F+=trn('op',+d.op||0);
          let N=radios('lineT',[['none','Tanpa garis'],['solid','Garis solid'],['grad','Garis gradasi']],lt);
          if(lt!=='none'){
            const[ah,at]=window.WordShape.arrowOf(d.shape,d),ends=window.WordShape.open.includes(d.shape)&&!/Pair$/.test(d.shape),
              AT=[['none','Tanpa panah'],['triangle','Panah'],['arrow','Panah terbuka'],['stealth','Panah lancip'],['diamond','Belah ketupat'],['oval','Oval']],
              AS=[1,2,3,4,5,6,7,8,9].map(n=>[String(n),'Ukuran '+n]);
            N+='<hr>'+(lt==='solid'?clrBtn('line','Warna',colorOf('line')):clrBtn('l1','Warna 1',colorOf('l1'))+clrBtn('l2','Warna 2',colorOf('l2'))+num('la','Sudut (°)',lg[2],0,359,1))+
              trn('lop',+d.lop||0)+num('lwPt','Lebar (pt)',pt(+d.lw||2),.25,100,.25)+
              pick('cmpd','Jenis majemuk',[['','Tunggal'],['dbl','Ganda'],['thickThin','Tebal tipis'],['thinThick','Tipis tebal'],['tri','Rangkap tiga']],d.cmpd)+
              pick('dash','Jenis putus',[['','Utuh'],['sysDot','Titik bulat'],['sysDash','Titik persegi'],['dash','Putus-putus'],['dashDot','Garis titik'],['lgDash','Putus panjang'],['lgDashDot','Panjang titik'],['lgDashDotDot','Panjang titik titik']],d.dash)+
              pick('cap','Jenis ujung',[['','Datar'],['sq','Persegi'],['rnd','Bulat']],d.cap)+
              pick('join','Jenis sambungan',[['round','Bulat'],['bevel','Serong'],['','Siku (miter)']],d.join)+
              off(ends,pick('ah','Jenis panah awal',AT,ah||'none'))+off(ends,pick('ahs','Ukuran panah awal',AS,d.ahs||'5'))+
              off(ends,pick('at','Jenis panah akhir',AT,at||'none'))+off(ends,pick('ats','Ukuran panah akhir',AS,d.ats||'5'));}
          return[...(closed?[['fill','ISI',F]]:[]),['line','GARIS',N]];};
        /* tab Efek dan Tata Letak & Properti, susunan seperti Word */
        const textFill=()=>{
          const dtc=sty?'#000000':'#ffffff',tc=d.tc||dtc,ft=tc==='none'?'none':tc[0]==='#'?'solid':'grad',to=d.to||'',lt=!to||to==='none'?'none':to[0]==='#'?'solid':'grad';
          let F=radios('tFill',[['none','Tanpa isi'],['solid','Isi solid'],['grad','Isi gradasi']],ft);
          if(ft!=='none')F+='<hr>'+(ft==='solid'?clrBtn('tfill','Warna',tc):clrBtn('tg1','Warna 1',colorOf('tg1'))+clrBtn('tg2','Warna 2',colorOf('tg2')))+trn('tct',+d.tct||0);
          let N=radios('tLine',[['none','Tanpa garis'],['solid','Garis solid'],['grad','Garis gradasi']],lt);
          if(lt!=='none')N+='<hr>'+(lt==='solid'?clrBtn('tline','Warna',to):clrBtn('tl1','Warna 1',colorOf('tl1'))+clrBtn('tl2','Warna 2',colorOf('tl2')))+trn('tot',+d.tot||0)+
            num('towPt','Lebar (pt)',pt(+d.tow||1),.25,20,.25)+
            pick('tod','Jenis putus',[['','Utuh'],['sysDot','Titik bulat'],['sysDash','Titik persegi'],['dash','Putus-putus'],['dashDot','Garis titik'],['lgDash','Putus panjang']],d.tod)+
            pick('tocap','Jenis ujung',[['','Datar'],['sq','Persegi'],['rnd','Bulat']],d.tocap)+pick('tojn','Jenis sambungan',[['round','Bulat'],['bevel','Serong'],['','Siku (miter)']],d.tojn);
          return[['fill','ISI TEKS',F],['line','GARIS LUAR TEKS',N]];};
        const R=v=>+(+v||0).toFixed(2),
          sld=(k,l,v,min,max,step=1,unit='')=>row(l,`<span class="cftr"><input type="range" data-k="${k}" min="${min}" max="${max}" step="${step}" value="${v}" aria-label="${l}"><input type="number" data-k="${k}" min="${min}" max="${max}" step="${step}" value="${v}" aria-label="${l} (angka)">${unit}</span>`),
          spin=(k,l,v,min,max,step,unit)=>row(l,`<span class="cftr"><input type="number" data-k="${k}" min="${min}" max="${max}" step="${step}" value="${v}">${unit}</span>`),
          chk=(k,l,on)=>`<label class="cfck"><input type="checkbox" data-k="${k}"${on?' checked':''}><span>${l}</span></label>`,
          /* tombol preset berikon + galeri */
          gal=(k,l,list,cur)=>{const now=list.find(x=>x[0]===cur)||list[0],ic=x=>`<i style="${x[2]||''}"></i>`;
            return row(l,`<button type="button" class="cfclr cfpre" data-pal="${k}" aria-label="${l}: ${now[1]}" title="${now[1]}" aria-expanded="${pal===k}">${ic(now)}▾</button>`)+
              (pal===k?`<div class="cfgal">${list.map(x=>`<button type="button" data-gk="${k}" data-gv="${x[0]}" title="${x[1]}" aria-label="${x[1]}" class="${x[0]===now[0]?'on':''}">${ic(x)}</button>`).join('')}</div>`:'');},
          look=o=>{const c=fxCss(o);return `filter:${c.filter};-webkit-box-reflect:${c.reflect};transform:${c.transform}`;},
          MATS=[['','Matte hangat','#8a8a8a'],['matte','Matte','#9a9a9a'],['plastic','Plastik','linear-gradient(135deg,#fff,#777)'],['metal','Logam','linear-gradient(135deg,#eee,#555,#ccc)'],['dkEdge','Tepi gelap','radial-gradient(#bbb,#333)'],['softEdge','Tepi lembut','radial-gradient(#999,#ddd)'],['flat','Datar','#aaa'],['clear','Bening','linear-gradient(135deg,#fff,#ccd)']],
          LITS=[['','Tiga titik'],['balanced','Seimbang'],['harsh','Keras'],['soft','Lembut'],['flood','Sorot'],['contrasting','Kontras'],['morning','Pagi'],['sunrise','Fajar'],['sunset','Senja'],['chilly','Sejuk'],['freezing','Beku'],['flat','Datar'],['twoPt','Dua titik'],['glow','Cahaya'],['brightRoom','Ruang terang']];
        const fxSec=()=>{
          const d=V(),sd=shadowOf(d),rf=reflOf(d),g=(d.gl||'').split('|'),r=rot3(d),bvCss=v=>v?`box-shadow:inset ${BEV[v][2]/2}px ${BEV[v][2]/2}px ${BEV[v][1]}px #fff,inset -${BEV[v][2]/2}px -${BEV[v][2]/2}px ${BEV[v][1]}px #0008`:'',
            bvList=[['','Tanpa Bevel',''],...Object.keys(BEV).map(v=>[v,BEV[v][0],bvCss(v)])];
          const bevel=(k,wk,hk,l)=>gal(k,l,bvList,d[k]||'')+spin(wk,'Lebar',R(num0(d[wk],d[k]?6:0)),0,100,.5,'pt')+spin(hk,'Tinggi',R(num0(d[hk],d[k]?6:0)),0,100,.5,'pt');
          const rotRow=(k,l,v,a,b,off)=>row(l,`<span class="cftr"><input type="number" data-k="${k}" value="${R(v)}" step="1"${off?' disabled':''}>°<button type="button" class="cfbtn" data-step="${k}:-${k==='rp'?5:10}" aria-label="${l} kurangi"${off?' disabled':''}>${a}</button><button type="button" class="cfbtn" data-step="${k}:${k==='rp'?5:10}" aria-label="${l} tambah"${off?' disabled':''}>${b}</button></span>`);
          return[
            ['sh','BAYANGAN',gal('sh','Preset',[['','Tanpa Bayangan',''],...Object.keys(SHAD).map(v=>[v,SHAD[v][0],look({sh:v})])],d.sh||'')+clrBtn('sdc','Warna',colorOf('sdc'))+
              sld('sdt','Transparansi',sd?R(sd.t):0,0,100,1,'%')+sld('sds','Ukuran',sd?R(sd.size):0,0,200,1,'%')+sld('sdb','Kabur',sd?R(sd.blur*.75):0,0,100,.5,'pt')+
              sld('sda','Sudut',sd?Math.round(sd.ang):0,0,359,1,'°')+sld('sdd','Jarak',sd?R(sd.dist*.75):0,0,200,.5,'pt')],
            ['rf','PANTULAN',gal('rf','Preset',[['','Tanpa Pantulan',''],...[1,2,3,4,5,6,7,8,9].map(n=>[String(n),'Pantulan '+n,look({rf:n})])],d.rf||'')+
              sld('rft','Transparansi',rf?R(rf.t):0,0,100,1,'%')+sld('rfs','Ukuran',rf?R(rf.s):0,0,100,1,'%')+sld('rfb','Kabur',rf?R(rf.b):0,0,100,.5,'pt')+sld('rfd','Jarak',rf?R(rf.d):0,0,100,.5,'pt')],
            ['gl','CAHAYA',gal('gl','Preset',[['','Tanpa Cahaya',''],...['#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'].flatMap(c=>[5,8,11,18].map(n=>[c+'|'+n,'Cahaya '+n,look({gl:c+'|'+n})]))],d.gl||'')+clrBtn('glc','Warna',colorOf('glc'))+
              sld('gln','Ukuran',R((+g[1]||0)*.75),0,150,.5,'pt')+sld('glt','Transparansi',g[1]?R(num0(d.glt,0)):0,0,100,1,'%')],
            ['se','TEPI LEMBUT',gal('se','Preset',[['','Tanpa Tepi Lembut',''],...[1,2.5,5,10,25,50].map(n=>[String(+(n/.75).toFixed(2)),n+' poin',`box-shadow:inset 0 0 ${Math.min(n,10)}px #fff`])],d.se||'')+sld('sen','Ukuran',R((+d.se||0)*.75),0,100,.5,'pt')],
            ['bv','FORMAT 3-D',bevel('bv','bw','bh','Bevel atas')+bevel('bbv','bbw','bbh','Bevel bawah')+
              clrBtn('dpc','Kedalaman',colorOf('dpc'))+spin('dps','Ukuran',R(d.dps),0,200,.5,'pt')+clrBtn('ctc','Kontur',colorOf('ctc'))+spin('cts','Ukuran',R(d.cts),0,100,.5,'pt')+
              gal('mat','Material',MATS.map(([v,n,c])=>[v,n,'background:'+c]),d.mat||'')+pick('lit','Pencahayaan',LITS,d.lit)+spin('lita','Sudut',R(d.lita),0,359,1,'°')+
              '<div class="cfr"><button type="button" class="cfbtn" data-reset="3d">Atur Ulang</button></div>'],
            ...(sty?[]:[['r3','ROTASI 3-D',gal('r3','Preset',[['','Tanpa Rotasi',''],...Object.keys(R3D).map(v=>[v,R3D[v][0],'transform:'+R3D[v][1]])],d.r3||'')+
              rotRow('rx','Rotasi X',r.x,'⇠','⇢')+rotRow('ry','Rotasi Y',r.y,'⇡','⇣')+rotRow('rz','Rotasi Z',r.z,'↺','↻')+rotRow('rp','Perspektif',r.p,'▲','▼',!r.p)+
              chk('ktf','Biarkan teks tetap datar',+d.ktf)+spin('dfg','Jarak dari dasar',R(d.dfg),-500,500,1,'pt')+'<div class="cfr"><button type="button" class="cfbtn" data-reset="r3">Atur Ulang</button></div>']])];};
        const layoutSec=()=>{
          const cm=k=>spin(k,{ml:'Margin kiri',mr:'Margin kanan',mt:'Margin atas',mb:'Margin bawah'}[k],num0(d[k],MARGIN[k]),0,10,.01,'cm'),
            box=['box','KOTAK TEKS',pick('tal','Perataan vertikal',[['t','Atas'],['m','Tengah'],['b','Bawah']],d.tal||'m')+
              pick('tdir','Arah teks',[['0','Horizontal'],['ea','Vertikal'],['90','Putar 90°'],['270','Putar 270°'],['ea270','Karakter Asia 270°']],d.tdir||'0')+
              chk('norot','Jangan putar teks',+d.norot)+chk('fit','Ubah ukuran bentuk agar pas dengan teks',+d.fit)+cm('ml')+cm('mr')+cm('mt')+cm('mb')+chk('wrapt','Bungkus teks dalam bentuk',!+d.nowrap)],
            alt=top?null:['alt','TEKS ALTERNATIF',`<label class="cfta"><span>Judul</span><input type="text" data-k="atitle" value="${xml(d.atitle||'')}"></label><label class="cfta"><span>Deskripsi</span><textarea rows="5" data-k="adesc">${xml(d.adesc||'')}</textarea></label>`];
          return(window.WordShape.open.includes(d.shape)?[alt]:[box,alt]).filter(Boolean);};
        /* satu nilai dari panel -> data bentuk */
        const fxChange=(k,v)=>{
          const d=V();
          const base=(key,def)=>d[key]?{}:{[key]:def};
          if(/^sd/.test(k))return{...base('sh','br'),[k]:v};
          if(/^rf[tsbd]$/.test(k))return{...base('rf','2'),[k]:v};
          if(k==='gln'||k==='glt'){const g=(d.gl||'').split('|'),n=k==='gln'?+(v/.75).toFixed(2):+g[1]||8;
            return{gl:n>0?(g[0]||'#5b9bd5')+'|'+n:'',glt:k==='glt'?v:d.glt||'40'};}
          if(k==='sen')return{se:+v>0?String(+(v/.75).toFixed(2)):''};
          if(/^r[xyzp]$/.test(k)){const r=rot3(d);return{rx:String(r.x),ry:String(r.y),rz:String(r.z),rp:String(r.p),[k]:String(v)};}
          if(k==='wrapt')return{nowrap:v?'':'1'};
          return{[k]:v};};
        const sections=()=>{
          if(tab===1)return !CH?fxSec():effects(top);
          if(!CH&&tab===2)return layoutSec();
          if(!CH&&top)return textFill();
          if(top&&tab===0)return[['fill','ISI TEKS',pick('tcT','Jenis',[['none','Tanpa isi'],['solid','Isi solid']],d.tc==='none'?'none':'solid')+(d.tc==='none'?'':clr('tc','Warna',d.tc||'#000000'))],
            ['line','GARIS LUAR TEKS',pick('toT','Jenis',[['','Tanpa garis'],['solid','Garis solid']],d.to?'solid':'')+(d.to?clr('to','Warna',d.to)+num('tow','Lebar (pt)',d.tow||.75,.25,6,.25):'')]];
          if(top)return[['box','KOTAK TEKS',pick('tal','Perataan vertikal',[['t','Atas'],['m','Tengah'],['b','Bawah']],d.tal||'m')+
            pick('tdir','Arah teks',[['0','Horizontal'],['ea','Vertikal'],['90','Putar 90°'],['270','Putar 270°'],['ea270','Karakter Asia 270°']],d.tdir||'0')]];
          if(tab===2)return[['size','UKURAN',num('wCm','Lebar (cm)',+((parseFloat(sh.style.width)||sh.offsetWidth)/PXCM).toFixed(2),.1,50,.1)+num('hCm','Tinggi (cm)',+((parseFloat(sh.style.height)||sh.offsetHeight)/PXCM).toFixed(2),.1,50,.1)+(CH?'':num('r','Putaran (°)',+d.r||0,0,359,1))]];
          if(!CH)return fillLine();
          const f=d.fill||'none',g=f.split('|'),ft=f==='none'?'none':g[0]==='g'&&g[1]==='l'?'grad':f[0]==='#'?'solid':'keep';
          return[['fill','ISI',pick('fillT','Jenis',[['none','Tanpa isi'],['solid','Isi solid'],['grad','Isi gradasi'],...(ft==='keep'?[['keep','Isi saat ini']]:[])],ft)+
              (ft==='solid'?clr('fill','Warna',f):ft==='grad'?clr('g1','Warna 1',g[3])+clr('g2','Warna 2',g[4])+num('ga','Sudut (°)',g[2],0,359,1):'')],
            ['line','GARIS',pick('lineT','Jenis',[['none','Tanpa garis'],['solid','Garis solid']],d.line==='none'?'none':'solid')+
              (d.line==='none'?'':clr('line','Warna',d.line)+num('lwPt','Lebar (pt)',pt(+d.lw||2),.25,100,.25)+pick('dash','Jenis putus',[['','Utuh'],['sysDot','Titik-titik'],['sysDash','Putus pendek'],['dash','Putus-putus'],['dashDot','Garis titik'],['lgDash','Putus panjang'],['lgDashDot','Panjang titik']],d.dash))]];};
        const IC=b=>`<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.6">${b}</svg>`,
          FX='<path d="M12 3l8 6-3 10H7L4 9z"/>',
          TABS=()=>(top?[['Isi dan garis luar teks','<path d="M6 16l6-13 6 13M8.5 11h7"/><path d="M4 21h16" stroke-width="3"/>'],['Efek teks','<path d="M4 20l8-17 8 17h-4l-1.5-4h-5L8 20z"/>'],['Kotak teks','<path d="M3 4h18v16H3zM7 9h10M7 13h10M7 17h6"/>']]
            :[['Isi dan garis','<path d="M11 4l8 8-7 7-8-8zM4 22h16"/>'],['Efek',FX],[CH?'Ukuran':'Tata letak dan properti','<path d="M7 7h14v14H7zM3 3h14M3 3v14M10 14h8M14 10v8"/>']]).slice(0,sty||CH&&top?2:3);
        const draw=()=>{load();const y=el.querySelector('.cfb')?.scrollTop||0;
          el.innerHTML=`<div class="cfh"><h3>Format ${sty?'Efek Teks':CH?'Bagan':'Bentuk'}</h3><button type="button" data-x aria-label="Batal">✕</button></div>
${sty?'':`<div style="display:flex;gap:14px;padding:4px 14px">${[CH?'OPSI BAGAN':'OPSI BENTUK','OPSI TEKS'].map((t,i)=>`<button type="button" data-top="${i}" style="padding:4px 0;${i===top?'color:#2b579a;font-weight:700':''}">${t}</button>`).join('')}</div>`}
<div class="cfi">${TABS().map(([t,p],i)=>`<button type="button" data-tab="${i}" class="${i===tab?'on':''}" title="${t}" aria-label="${t}">${IC(p)}</button>`).join('')}</div>
${sty?'<div class="fxpv"><span>Teks Contoh</span></div>':''}<div class="cfb">${sections().map(([k,t,h])=>`<details data-s="${k}"${open[k]?' open':''}><summary>${t}</summary>${h}</details>`).join('')}</div>
<div class="fxft"><button type="button" data-ok>OK</button></div>`;
          el.querySelectorAll('details').forEach(x=>x.ontoggle=()=>open[x.dataset.s]=x.open);el.querySelector('.cfb').scrollTop=y;if(sty)sty.pv(el.querySelector('.fxpv span'));};
        const apply=p=>{
          if(sty){shapeMerge(sh,p);return sty.change();}
          if(!CH){shapeSet(sh,p);return shapeDone();}
          const keys=Object.keys(p);if(!keys.length)return shapeDone();
          if(/^(tc|to|tow|tod|tsh|tgl)$/.test(keys[0]))chartText(p);else if(/^(fill|line|lw|dash)$/.test(keys[0]))chartShape(p);else acts.picSet(sh,p);};
        el.addEventListener('input',e=>e.stopPropagation());
        const setAlt=()=>{sh.alt=d.adesc||'Bentuk';};
        el.addEventListener('change',e=>{e.stopPropagation();const k=e.target.dataset.k,v=e.target.value,f=(d.fill||'').split('|');
          if(!CH&&top&&tab===0&&k){const n=Math.max(0,Math.min(100,+v||0));
            apply(k==='tFill'?{tc:v==='none'?'none':v==='solid'?colorOf('tfill'):textGrad(90,colorOf('tfill'),'#5b9bd5')}
              :k==='tLine'?{to:v==='none'?'':v==='solid'?colorOf('tline'):textGrad(90,colorOf('tline'),'#5b9bd5')}
              :k==='towPt'?{tow:String(PX(+v)||1)}:k==='tct'||k==='tot'?{[k]:String(n)}:{[k]:v});draw();return;}
          if(!CH&&tab>0&&k){apply(T(fxChange(k,e.target.type==='checkbox'?(e.target.checked?(k==='wrapt'?true:'1'):''):v)));setAlt();
            if(!/^a(title|desc)$/.test(k))draw();return;}
if(!k||v==='')  {if(!/^(sh|rf|gl|bv|r3|t|dash)/.test(k||''))return;}
          const hex=x=>/^#[0-9a-f]{6}$/i.test(x)?x:'#5b9bd5',grad=(a,c1,c2)=>['g','l',a,c1,c2].join('|');
          let p={[k]:v},m;
          if(!CH&&!top&&tab===0){
            const base=hex(f[3]&&f[0]==='g'?f[3]:f[0]),ln=(d.line||'').split('|'),lc=hex(ln[0]==='g'?ln[3]:ln[0]);
            if(k==='fillT'){if(v==='pic'){apply({fill:'tex:'+textures()[0][1]});}else apply({fill:v==='none'?'none':v==='solid'?base:v==='grad'?grad(90,base,'#ffffff'):'pat|pct50|'+base+'|#ffffff'});return draw();}
            if(k==='gt'){apply({fill:(v==='r'?['g','r',50,50,f[f.length-2],f[f.length-1]]:['g','l',90,f[f.length-2],f[f.length-1]]).join('|')});return draw();}
            if(k==='ga'){apply({fill:grad(+v||0,f[3],f[4])});return draw();}
            if(k==='lineT'){apply({line:v==='none'?'none':v==='solid'?lc:grad(90,lc,'#ffffff')});return draw();}
            if(k==='la'){apply({line:grad(+v||0,ln[3],ln[4])});return draw();}
            if(k==='op'||k==='lop'){apply({[k]:String(Math.max(0,Math.min(100,+v||0)))});return draw();}
            if(k==='ah'||k==='at'||k==='ahs'||k==='ats'){const[ah,at]=window.WordShape.arrowOf(d.shape,d);apply({ah:ah||'none',at:at||'none',[k]:v});return draw();}
          }
          if(k==='fillT')p=v==='keep'?{}:{fill:v==='none'?'none':v==='solid'?hex(f[3]||f[0]):grad(90,hex(f[0]),'#ffffff')};
          else if(k==='g1'||k==='g2'||k==='ga')p={fill:grad(k==='ga'?+v:f[2],k==='g1'?v:f[3],k==='g2'?v:f[4])};
          else if(k==='lineT')p={line:v==='none'?'none':'#41719c'};
          else if(k==='lwPt')p={lw:PX(+v)||2};
          else if(k==='se')p={se:PX(+v)};
          else if(k==='tcT')p={tc:v==='none'?'none':'#000000'};
          else if(k==='toT')p={to:v?'#000000':''};
          else if((m=/^(t?gl)([CN])$/.exec(k))){const g=(d[m[1]]||'').split('|'),c=m[2]==='C'?v:g[0]||'#5b9bd5',n=m[2]==='N'?+v:+g[1]||8;p={[m[1]]:n>0?c+'|'+Math.min(n,50):''};}
          else if((m=/^(t?rf)[SD]$/.exec(k))){const z=el.querySelector(`[data-k="${m[1]}S"]`).value;p={[m[1]]:z?String(el.querySelector(`[data-k="${m[1]}D"]`).value*3+ +z):''};}
          else if(k==='wCm'||k==='hCm'){if(+v>0)sh.style[k==='wCm'?'width':'height']=(+v*PXCM)+'px';p={};}
          apply(p);draw();});
        el.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;
          if('x' in b.dataset){if(sty){closeWP();ov.remove();return sty.cancel();}for(const k in sh.dataset)delete sh.dataset[k];Object.assign(sh.dataset,old);sh.style.cssText=css;sh.src=src;sh.alt=alt0;ov.remove();shapeDone();return;}
          if('ok' in b.dataset){ov.remove();return;}
          if(b.dataset.gk){const k=b.dataset.gk;pal='';apply(T(k==='gl'?{gl:b.dataset.gv,glt:b.dataset.gv?'40':''}:{[k]:b.dataset.gv}));return draw();}
          if(b.dataset.step){const[k,n]=b.dataset.step.split(':'),r=rot3(V()),now={rx:r.x,ry:r.y,rz:r.z,rp:r.p}[k]+ +n;
            apply(T(fxChange(k,k==='rp'?Math.max(5,Math.min(120,now)):((now%360)+360)%360)));return draw();}
          if(b.dataset.reset){const keys=b.dataset.reset==='r3'?['r3','rx','ry','rz','rp','ktf','dfg']:['bv','bw','bh','bbv','bbw','bbh','dpc','dps','ctc','cts','mat','lit','lita'];
            apply(T(Object.fromEntries(keys.map(k=>[k,'']))));return draw();}
          if(b.dataset.pal){pal=pal===b.dataset.pal?'':b.dataset.pal;return draw();}
          if(b.dataset.c){const k=pal;pal='';apply(T(colorPatch(k,b.dataset.c)));return draw();}
          if('moreC' in b.dataset){const k=pal,i=document.createElement('input');i.type='color';i.value=colorOf(k);pal='';draw();
            i.onchange=()=>{apply(T(colorPatch(k,i.value)));draw();};window.WordColorDlg(i);return;}
          if(b.dataset.tx){apply({fill:'tex:'+textures()[+b.dataset.tx][1]});return draw();}
          if(b.dataset.pt){const g=d.fill.split('|');apply({fill:['pat',b.dataset.pt,g[2],g[3]].join('|')});return draw();}
          if('file' in b.dataset){const i=document.createElement('input');i.type='file';i.accept='image/png,image/jpeg';
            i.onchange=()=>{const file=i.files[0];if(!file)return;const r=new FileReader();r.onload=()=>{apply({fill:'img:'+r.result});draw();};r.readAsDataURL(file);};i.click();return;}
          if(b.dataset.top){top=+b.dataset.top;tab=0;pal='';open={fill:1,line:!CH};draw();}
          else if(b.dataset.tab){tab=+b.dataset.tab;pal='';open={[tab===0?'fill':tab===2?(top||!CH?'box':'size'):'sh']:1,line:!CH&&tab===0,rf:!CH&&tab===1,alt:!CH&&!top&&tab===2};draw();}});
        /* panel bisa digeser lewat judulnya */
        el.addEventListener('pointerdown',e=>{if(!e.target.closest('.cfh')||e.target.closest('button'))return;e.preventDefault();el.setPointerCapture(e.pointerId);
          const dx=e.clientX-el.offsetLeft,dy=e.clientY-el.offsetTop;
          el.onpointermove=m=>{el.style.left=Math.max(0,Math.min(ov.clientWidth-el.offsetWidth,m.clientX-dx))+'px';el.style.top=Math.max(0,Math.min(ov.clientHeight-80,m.clientY-dy))+'px';};
          el.onpointerup=el.onpointercancel=()=>{el.onpointermove=null;};});
        if(kind==='pre')open={bv:1};
        if(!CH&&tab===1&&kind==='sh')open={sh:1,rf:1};
        if(!CH&&tab===0)open={fill:1,line:1};
        draw();
        const W=$('.wd').clientWidth,H=$('.wd').clientHeight;el.style.left=Math.max(0,(W-el.offsetWidth)/2)+'px';el.style.top=(H*.2)+'px';el.style.height=(H*.76)+'px';
      };
  const fxPane=(i,o,done)=>{
    const old={...o},e=eff(i,o),x={...e.fx},d=wd.querySelectorAll('.dg.mst'),dg=d[d.length-1],px=pt=>String(+(pt*4/3).toFixed(3));
    if(e.color){x.tc=e.color;x.tct=String(e.tt||0);}else if(e.fill0==='none')x.tc='none';
    if(e.outline){x.to=e.outline;x.tot=String(e.ot||0);x.tow=px(e.ow||.6);}else if(e.outline==='')x.to='';
    /* gaya lama (sebelum panel ini): ubah ke data panel */
    if(!e.fx){
      if(e.shadow)Object.assign(x,{tsh:'br',tsdc:e.shc||'#000000',tsdt:e.sht??53,tsdb:e.shb??2.25,tsda:e.sha??45,tsdd:e.shd??2.1});
      if(e.rf)Object.assign(x,{trf:'2',trft:e.rft??50,trfs:e.rfs??55,trfd:e.rfd??0});
      if(e.glow)Object.assign(x,{tgl:e.glow+'|'+px(e.gls??4.5),tglt:String(e.glt||0)});}
    const sh=document.createElement('img');Object.assign(sh.dataset,x);
    const commit=()=>{const f={...sh.dataset};for(const k in o)delete o[k];Object.assign(o,old);
      for(const k of ['color','tt','fill0','outline','ot','ow','shadow','shc','sht','shb','sha','shd','rf','rft','rfs','rfd','glow','gls','glt'])delete o[k];
      if(f.tc==='none')o.fill0='none';else if(f.tc&&f.tc[0]==='#'){o.color=f.tc;o.tt=+f.tct||0;delete f.tc;delete f.tct;}
      if(f.to&&f.to[0]==='#'){o.outline=f.to;o.ot=+f.tot||0;o.ow=+((+f.tow||1)*.75).toFixed(2);delete f.to;delete f.tow;delete f.tot;}else if(e.outline!==undefined||f.to)o.outline='';
      if(f.tsh)o.shadow=true;else if(e.shadow!==undefined)o.shadow=false;
      o.fx=f;done();};
    const pv=t=>{if(t)t.style.cssText=dg.querySelector('.pv .smp').style.cssText+';margin:0;text-indent:0';};
    shpPane(sh,true,'',{change:commit,pv,cancel:()=>{for(const k in o)delete o[k];Object.assign(o,old);done();}});
  };
  /* ===== Format > Paragraf dan Format > Tab untuk gaya (popupnya di paragraph.js) ===== */
  /* nilai yang sedang berlaku pada gaya: bawaan dokumen ditimpa pengaturan gaya */
  const paraVal=(i,o)=>{const x=document.createElement(STY[i][1]);x.className=STY[i][2];x.setAttribute('data-nofr','');$('.page').appendChild(x);
    const v=WordPara.values(x,D.lh||1.08);x.remove();if(!x.className)v.olvl='';return{...v,...eff(i,o)};};
  const paraDlg=(i,o,done)=>WordPara.paraDlg({dlg,values:paraVal(i,o),options:()=>optionsDlg('typo'),
    ok:n=>{Object.assign(o,n);for(const k of ['lh','lhr','lhpt'])if(o[k]===null)delete o[k];done();},
    setDefault:n=>setDefault(i,{...o,...n})});
  const tabsDlg=(i,o,done)=>WordPara.tabsDlg(dlg,eff(i,o).tabs,v=>{o.tabs=v;done();});
  const frameDlg=(i,o,done)=>WordPara.frameDlg(dlg,eff(i,o),v=>{for(const k of ['fr',...Object.keys(WordPara.FRAME)])delete o[k];
    Object.assign(o,v);done();});
  const setDefault=(i,n)=>{const all={...store.get('stytpl',{})},x={...all[i],...n};for(const k of ['lh','lhr','lhpt'])if(x[k]===null)delete x[k];
    all[i]=x;store.set('stytpl',all);toast('Menjadi default untuk dokumen baru');};
  /* ===== Format > Penomoran: pustaka nomor & butir seperti Word ===== */
  const NT={decimal:'1','upper-roman':'I','lower-roman':'i','upper-alpha':'A','lower-alpha':'a'},NK=['list','lpre','lsuf','lbul','limg','lfont','lsize','lb','li','lcolor','lcaps','lsmall','lalign'];
  const alOK=o=>o.lalign==='center'||o.lalign==='right';
  const alSel=c=>`<label>Perataan<select data-f="lalign">${[['','Kiri'],['center','Tengah'],['right','Kanan']].map(([k,t])=>`<option value="${k}"${k===(c.lalign||'')?' selected':''}>${t}</option>`).join('')}</select></label>`;
  /* ::marker tidak bisa diratakan: untuk tengah/kanan nomor digambar di kotak selebar tetap */
  const alCss=(q,o,i)=>{if(!o.list||!alOK(o))return '';const t=x=>`'${String(x).replace(/['\\]/g,'')}'`;
    const body=o.list==='bullet'?(b64(o.limg)?`url("data:image/png;base64,${o.limg}")`:t(o.lbul||'●')):NT[o.list]?`${t(o.lpre||'')} counter(als${+i},${o.list}) ${t(o.lsuf??'.')}`:`counter(als${+i},${o.list})`;
    /* penghitung sendiri: Chrome tidak membuka penghitung list-item untuk elemen selain li */
    return `${q}{list-style:none;counter-increment:als${+i}}${q}::before{content:${body};display:inline-block;min-width:2.2em;margin-right:.35em;text-align:${o.lalign};text-indent:0;${mkCss(o)}}`;};
  const MK={font:'lfont',size:'lsize',b:'lb',i:'li',color:'lcolor',caps:'lcaps',small:'lsmall'};
  const mkCss=o=>[o.lfont&&`font-family:'${o.lfont}'`,+o.lsize&&`font-size:${+o.lsize}pt`,o.lb!==undefined&&`font-weight:${o.lb?700:400}`,o.li!==undefined&&`font-style:${o.li?'italic':'normal'}`,o.lcolor&&`color:${o.lcolor}`,o.lcaps!==undefined&&`text-transform:${o.lcaps?'uppercase':'none'}`,o.lsmall!==undefined&&`font-variant-caps:${o.lsmall?'small-caps':'normal'}`].filter(Boolean).join(';');
  const OLDB={disc:'●',circle:'○',square:'■'},b64=s=>/^[A-Za-z0-9+/=]+$/.test(s||'');
  /* nomor berawalan/berakhiran khusus memakai @counter-style */
  const lsType=o=>{if(o.list==='bullet')return `'${o.lbul||'●'} '`;if(!NT[o.list])return o.list;
    const p=o.lpre||'',s=o.lsuf??'.',n='als-'+o.list+[...p+'|'+s].map(c=>'-'+c.codePointAt(0).toString(16)).join('');
    let el=wd.querySelector('style.lsx');if(!el){el=document.createElement('style');el.className='lsx';wd.appendChild(el);}
    if(!el.textContent.includes(n+'{'))el.textContent+=`@counter-style ${n}{system:extends ${o.list};prefix:"${p}";suffix:"${s} "}`;return n;};
  const lsSample=(c,k)=>c.list==='bullet'?(b64(c.limg)?`<img src="data:image/png;base64,${c.limg}" width="10" height="10" alt="">`:esc(c.lbul||'●'))
    :esc((c.lpre||'')+({decimal:['1','2','3'],'upper-roman':['I','II','III'],'lower-roman':['i','ii','iii'],'upper-alpha':['A','B','C'],'lower-alpha':['a','b','c']}[c.list]?.[k]||'')+(c.lsuf??'.'));
  const lsRows=c=>[0,1,2].map(k=>`<span><em style="${esc(mkCss({...c,lsize:c.lsize&&Math.min(c.lsize,24)})+(alOK(c)?`;min-width:36px;text-align:${c.lalign}`:''))}">${lsSample(c,k)}</em><i></i></span>`).join('');
  const lsKey=c=>!c.list?'':[c.list,c.list==='bullet'?c.lbul+(c.limg||''):(c.lpre||'')+'|'+(c.lsuf??'.')].join();
  const numDlg=(i,o,done)=>{
    const e=eff(i,o);let c={};NK.forEach(k=>{if(e[k]!==undefined)c[k]=e[k];});
    if(OLDB[c.list])c={list:'bullet',lbul:OLDB[c.list]};
    const nums=[['decimal','.'],['decimal',')'],['upper-roman','.'],['upper-alpha','.'],['lower-alpha',')'],['lower-alpha','.'],['lower-roman','.']].map(([list,lsuf])=>({list,lsuf}));
    const buls=['●','○','■','✚','❖','➢','✓'].map(lbul=>({list:'bullet',lbul}));
    let tab=c.list==='bullet'?1:0,L=[];
    const d=dlg('Penomoran dan Butir','<div class="mtabs"><button type="button" data-tab="0">Penomoran</button><button type="button" data-tab="1">Butir</button></div><b class="lh"></b><div class="lsg"></div><button type="button" class="def"></button>',()=>{
      NK.forEach(k=>delete o[k]);Object.assign(o,c.list?c:{list:''});done();},'OK');
    d.querySelector('.dg').classList.add('mst','sm','nmd','tetap');
    const draw=()=>{const base=tab?buls:nums;L=[{},...base];
      if(c.list&&(c.list==='bullet')===!!tab&&!base.some(x=>lsKey(x)===lsKey(c)))L.push(c);
      d.querySelectorAll('[data-tab]').forEach(b=>b.classList.toggle('on',+b.dataset.tab===tab));
      d.querySelector('.lh').textContent=tab?'Pustaka Butir':'Pustaka Penomoran';
      d.querySelector('.def').textContent=tab?'Tentukan Butir Baru…':'Tentukan Format Nomor Baru…';
      d.querySelector('.lsg').className='lsg'+(tab?' b':'');
      d.querySelector('.lsg').innerHTML=L.map((x,n)=>`<button type="button" data-n="${n}" class="${lsKey(x)===lsKey(c)?'on':''}">${!x.list?'Tanpa':tab?`<big style="${esc(mkCss({...x,lsize:0}))}">${lsSample(x,0)}</big>`:lsRows(x)}</button>`).join('');};
    d.addEventListener('click',ev=>{const t=ev.target.closest('button');if(!t)return;
      if(t.dataset.tab){tab=+t.dataset.tab;draw();}else if(t.dataset.n){const x=L[+t.dataset.n];c={...x};draw();}
      else if(t.classList.contains('def'))(tab?newBul:newNum)(i,o,c,n=>{c=n;draw();});});
    draw();
  };
  const fontBtn='<button type="button" class="mkf">Font…</button>';
  /* popup Font yang sama dengan Ubah Gaya > Format > Font, hasilnya hanya untuk nomor/butir */
  const mkFont=(i,o,c,draw)=>{const m={};for(const k in MK)if(c[MK[k]]!==undefined)m[k]=c[MK[k]];
    const{list,...st}=o;
    fontDlg(i,m,()=>{for(const k in MK){delete c[MK[k]];if(m[k]!==undefined&&m[k]!=='')c[MK[k]]=m[k];}draw();},st);};
  const pvBox='<b>Pratinjau</b><div class="lpv"></div>';
  const newNum=(i,o,cur,done)=>{
    const c=NT[cur.list]?{...cur}:{list:'decimal',lsuf:'.'};
    const fmt=()=>(c.lpre||'')+NT[c.list]+(c.lsuf??'.');
    const d=dlg('Tentukan Format Nomor Baru',`<div class="gnf"><label>Gaya nomor<select data-f="list">${[['decimal','1, 2, 3, …'],['upper-roman','I, II, III, …'],['lower-roman','i, ii, iii, …'],['upper-alpha','A, B, C, …'],['lower-alpha','a, b, c, …']].map(([k,t])=>`<option value="${k}"${k===c.list?' selected':''}>${t}</option>`).join('')}</select></label>${fontBtn}</div><div class="gnf"><label>Format nomor<input type="text" data-f="fmt" maxlength="24" value="${attr(fmt())}"></label>${alSel(c)}</div>${pvBox}`,()=>done(c),'OK');
    d.querySelector('.dg').classList.add('mst','sm','nmd','tetap');
    const draw=()=>d.querySelector('.lpv').innerHTML=lsRows(c);
    d.addEventListener('input',ev=>{const t=ev.target,k=t.dataset.f;
      if(k==='list'){c.list=t.value;d.querySelector('[data-f=fmt]').value=fmt();}
      else if(k==='lalign')c.lalign=t.value;
      else if(k==='fmt'){const s=t.value.replace(/[{}<>;"'\\]/g,''),n=s.indexOf(NT[c.list]);c.lpre=n<0?s:s.slice(0,n);c.lsuf=n<0?'':s.slice(n+1);}
      draw();});
    d.querySelector('.mkf').onclick=()=>mkFont(i,o,c,draw);
    draw();
  };
  /* ===== Butir > Simbol: dialog seperti Word. Font Symbol tidak ada di Android, jadi kodenya dipetakan ke Unicode ===== */
  const SYMF=[[32,' !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼'],[160,'€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪ 〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭']];
  const span=(a,b)=>Array.from({length:b-a+1},(_,k)=>a+k);
  const UNIC=[...span(33,126),...span(161,255),...span(0x2010,0x2027),...span(0x2190,0x21FF),...span(0x2200,0x22FF),...span(0x25A0,0x25FF),...span(0x2600,0x266F),...span(0x2701,0x27BF)];
  const bulOK=ch=>!/[\s{}<>;"'\\\u00ad]/.test(ch);
  const symDlg=(cur,done)=>{
    let font='Symbol',ch=!cur||cur==='●'?'•':cur,base=10,L=[];
    const rec=store.get('symrec',[...'€£¥©®™±≠≤≥÷×∞µαβ']).filter(bulOK);
    const symList=()=>SYMF.flatMap(([a,t])=>[...t].map((c,k)=>[a+k,c])).filter(x=>bulOK(x[1]));
    const d=dlg('Simbol',`<label>Font:<select class="syf">${['Symbol','(teks biasa)',...FONTS].map(f=>`<option>${f}</option>`).join('')}</select></label><div class="syl" role="listbox"></div><span>Simbol yang baru dipakai:</span><div class="syr">${rec.slice(0,16).map(c=>`<button type="button" data-r="${c}">${c}</button>`).join('')}</div><b class="syn"></b><div class="pr2"><label>Kode karakter:<input type="text" class="syc" autocomplete="off"></label><label>dari:<select class="syb"></select></label></div>`,()=>{
      if(!ch)return false;store.set('symrec',[ch,...rec.filter(x=>x!==ch)].slice(0,16));done(ch,['Symbol','(teks biasa)'].includes(font)?'':font);},'OK');
    d.querySelector('.dg').classList.add('mst','sm','nmd','syd');
    const q=c=>d.querySelector('.'+c),list=q('syl');
    const code=()=>{const x=L.find(y=>y[1]===ch);return x?x[0]:null;};
    const show=skip=>{const n=code();list.querySelectorAll('button').forEach(b=>b.classList.toggle('on',b.textContent===ch));
      if(!skip)q('syc').value=n===null?'':n.toString(base).toUpperCase();
      q('syn').textContent=n===null?'':font==='Symbol'?`Symbol: ${n}`:`U+${ch.codePointAt(0).toString(16).toUpperCase().padStart(4,'0')}`;};
    const fill=()=>{const sym=font==='Symbol';base=sym?10:16;L=sym?symList():UNIC.map(n=>[n,String.fromCharCode(n)]).filter(x=>bulOK(x[1]));
      q('syb').innerHTML=sym?'<option value="10">Symbol (desimal)</option>':'<option value="16">Unicode (heks)</option><option value="10">Unicode (desimal)</option>';
      list.style.fontFamily=sym||font==='(teks biasa)'?'':`'${font}'`;
      list.innerHTML=L.map(x=>`<button type="button" role="option" title="${x[0].toString(base).toUpperCase()}">${x[1]}</button>`).join('');
      show();list.querySelector('.on')?.scrollIntoView({block:'nearest'});};
    q('syf').onchange=e=>{font=e.target.value;fill();};
    q('syb').onchange=e=>{base=+e.target.value;show();};
    q('syc').oninput=e=>{const n=parseInt(e.target.value,base),x=L.find(y=>y[0]===n);ch=x?x[1]:'';show(true);list.querySelector('.on')?.scrollIntoView({block:'nearest'});};
    d.addEventListener('click',e=>{const b=e.target.closest('.syl button,.syr button');if(!b)return;ch=b.textContent;show();});
    fill();
  };
  const newBul=(i,o,cur,done)=>{
    let c=cur.list==='bullet'?{...cur}:{list:'bullet',lbul:'●'};
    const d=dlg('Tentukan Butir Baru',`<div class="pr2"><button type="button" class="sym">Simbol…</button><button type="button" class="pic">Gambar…</button><button type="button" class="mkf">Font…</button></div><input type="file" accept="image/*" hidden>${alSel(c)}${pvBox}`,()=>done(c),'OK');
    d.querySelector('.dg').classList.add('mst','sm','nmd','tetap');
    const q=s=>d.querySelector(s),draw=()=>q('.lpv').innerHTML=lsRows(c);
    d.addEventListener('click',ev=>{const t=ev.target.closest('button');if(!t)return;
      if(t.classList.contains('sym'))symDlg(c.lbul,(ch,f)=>{c.lbul=ch;delete c.limg;if(f)c.lfont=f;draw();});else if(t.classList.contains('pic'))q('input[type=file]').click();});
    q('.mkf').onclick=()=>mkFont(i,o,c,draw);
    q('[data-f=lalign]').onchange=ev=>{c.lalign=ev.target.value;draw();};
    /* gambar dikecilkan jadi ikon 16px agar ringan disimpan */
    q('input[type=file]').onchange=ev=>{const f=ev.target.files[0];if(!f)return;const im=new Image(),u=URL.createObjectURL(f);
      im.onload=()=>{const v=document.createElement('canvas');v.width=v.height=16;v.getContext('2d').drawImage(im,0,0,16,16);c.limg=v.toDataURL('image/png').split(',')[1];URL.revokeObjectURL(u);draw();};
      im.onerror=()=>{URL.revokeObjectURL(u);alert('Gambar tidak bisa dibuka');};im.src=u;};
    draw();
  };
  /* ===== Format > Tombol pintasan: Sesuaikan Keyboard seperti Word ===== */
  const keysOf=x=>x&&x.keys!==undefined?String(x.keys).split('|').filter(Boolean):x&&x.key?['Alt+'+x.key.toUpperCase()]:[];
  const combo=e=>{if(['Control','Alt','Shift','Meta','AltGraph','Tab','Escape'].includes(e.key))return'';
    const k=/^(Key|Digit)/.test(e.code)?e.code.replace(/^(Key|Digit)/,''):e.key===' '?'Space':e.key.length===1?e.key.toUpperCase():e.key;
    /* wajib Ctrl/Alt atau tombol F agar tidak mengganggu mengetik */
    if(!(e.ctrlKey||e.metaKey||e.altKey||/^F\d+$/.test(k))||/[{}<>;"'\\|]/.test(k))return'';
    return [(e.ctrlKey||e.metaKey)&&'Ctrl',e.altKey&&'Alt',e.shiftKey&&'Shift',k].filter(Boolean).join('+');};
  const styName=j=>M[j]?.name||STY[j][0];
  const keyDlg=(i,o,desc)=>{
    let nk='';
    const d=dlg('Sesuaikan Keyboard',`<b>Tentukan perintah</b><div class="pr2"><label>Kategori<select size="3" disabled><option>Gaya</option></select></label><label>Perintah<select size="3"><option selected>${esc(o.name||STY[i][0])}</option></select></label></div>
<b>Tentukan urutan tombol</b><div class="pr2"><label>Tombol saat ini<select size="3" class="cur"></select></label><label>Tekan tombol pintasan baru<input type="text" class="nk" inputmode="none" autocomplete="off"><small></small></label></div>
<label>Simpan perubahan di<select class="sv"><option value="t">Templat (dokumen baru)</option><option value="d" selected>Dokumen ini</option></select></label><b>Deskripsi</b><p>${esc(desc||'')}</p>
<div class="kb"><button type="button" data-k="add">Tetapkan</button><button type="button" data-k="del">Hapus</button><button type="button" data-k="reset">Reset Semua…</button></div>`,()=>{},'Tutup');
    d.querySelector('.dg').classList.add('mst','sm','kdg','tetap');d.querySelector('.x').hidden=true;
    const q=s=>d.querySelector(s);
    /* tulis ke gaya, dan ke templat bila dipilih */
    const save=(j,list)=>{const v=list.join('|');M[j]={...M[j],keys:v};delete M[j].key;if(+j===+i){o.keys=v;delete o.key;}
      if(q('.sv').value==='t'){const t=store.get('stytpl',{});t[j]={...t[j],keys:v};delete t[j].key;store.set('stytpl',t);}};
    const owner=()=>STY.findIndex((_,j)=>keysOf(+j===+i?o:M[j]).includes(nk));
    const draw=()=>{const cur=q('.cur'),sel=cur.value;cur.innerHTML=keysOf(o).map(k=>`<option${k===sel?' selected':''}>${esc(k)}</option>`).join('');
      const w=nk?owner():-1;q('small').textContent=!nk?'Pakai Ctrl, Alt, atau tombol F':w<0?'Belum dipakai':'Dipakai oleh: '+styName(w);
      q('[data-k=add]').disabled=!nk||w===+i;q('[data-k=del]').disabled=!cur.value;};
    q('.nk').addEventListener('keydown',e=>{if(e.key==='Tab'||e.key==='Escape')return;e.preventDefault();e.stopPropagation();
      if(e.key==='Backspace'||e.key==='Delete')nk='';else{const c=combo(e);if(!c)return;nk=c;}e.target.value=nk;draw();});
    /* ketikan keyboard layar tidak membawa Ctrl/Alt: buang */
    q('.nk').addEventListener('input',e=>e.target.value=nk);
    q('.cur').addEventListener('change',draw);
    d.addEventListener('click',ev=>{const k=ev.target.closest('[data-k]')?.dataset.k;if(!k)return;
      if(k==='add'){const w=owner();if(w>=0)save(w,keysOf(M[w]).filter(x=>x!==nk));save(i,[...keysOf(o),nk]);nk='';q('.nk').value='';}
      else if(k==='del')save(i,keysOf(o).filter(x=>x!==q('.cur').value));
      else if(confirm('Hapus semua tombol pintasan gaya?'))STY.forEach((_,j)=>{if(keysOf(+j===+i?o:M[j]).length)save(j,[]);});
      draw();});
    draw();
  };
  const modify=i=>{const o={...M[i]},fonts=[['','(bawaan)'],...FONTS.map(f=>[f,f])];
    const all=STY.map((x,j)=>[j,x[0]]);
    const d=dlg('Ubah Gaya',`${F('name','Nama','text',o.name||STY[i][0])}<label>Tipe gaya<input type="text" disabled style="width:100%;box-sizing:border-box" value="${STY[i][1]==='i'?'Karakter':'Paragraf'}"></label>${F('base','Gaya berdasarkan','',o.base,[['','(tanpa gaya)'],...all.filter(x=>x[0]!==i)])}${F('next','<span>Gaya paragraf<br>berikutnya</span>','',o.next,[['','(bawaan)'],...STY.map((x,j)=>[j,x[0]])])}
<div class="mr gfc"><button type="button" class="b gdd gfont" data-g="font" title="Font" aria-label="Font"><span class="v"></span><i class="ar">▾</i></button><button type="button" class="b gdd gsize" data-g="size" title="Ukuran font" aria-label="Ukuran font"><span class="v"></span><i class="ar">▾</i></button><button type="button" class="b gclr" data-g="color" title="Warna font" aria-label="Warna font"><span>${WI.fcolor}</span><i class="ar">▾</i></button><select class="gscr" title="Jenis teks" aria-label="Jenis teks"><option value="all">Semua</option><option value="latin" selected>Latin</option><option value="asian">Asia</option></select></div>
<div class="mr gfc biu">${[['b',WI.bold,'Tebal'],['i',WI.italic,'Miring'],['u',WI.underline,'Garis bawah']].map(([k,ic,t])=>`<button type="button" class="b" data-t="${k}" title="${t}" aria-label="${t}">${ic}</button>`).join('')}<i class="gsep"></i>${[['left','L','Rata kiri'],['center','C','Tengah'],['right','R','Rata kanan'],['justify','J','Rata kiri-kanan']].map(([v,k,t])=>`<button type="button" class="b gal1" data-al="${v}" title="${t}" aria-label="${t}">${AL(k)}</button>`).join('')}<button type="button" class="b glh" title="Spasi baris" aria-label="Spasi baris">${XI.lsp}<span class="v"></span><i class="ar">▾</i></button></div>
<div class="mr gfc">${[['gap',6,ICS('<path d="M11 6h10M11 10h10M11 14h10M11 18h10M5 4v16M2.5 7L5 4l2.5 3M2.5 17L5 20l2.5-3" stroke="#2b579a"/>'),'Tambah spasi paragraf'],['gap',-6,ICS('<path d="M11 6h10M11 10h10M11 14h10M11 18h10M5 3v7M2.5 7.5L5 10l2.5-2.5M5 21v-7M2.5 16.5L5 14l2.5 2.5" stroke="#2b579a"/>'),'Kurangi spasi paragraf'],['left',-1.27,WI.outd,'Kurangi inden'],['left',1.27,WI.ind,'Tambah inden']].map(([k,v,t,n])=>`<button type="button" class="b" data-st="${k}" data-v="${v}" title="${n}" aria-label="${n}">${t}</button>`).join('')}</div>
<div class="pv" style="height:150px;min-height:150px;flex:none;overflow:hidden;padding:6px 8px;text-align:left"><div style="zoom:.55;font:11pt/1.2 Calibri,Carlito,sans-serif"><div style="color:#aaa;text-align:justify;margin-bottom:8pt">${'Paragraf Sebelumnya '.repeat(8)}</div><div class="smp">${'Teks Contoh '.repeat(12)}</div><div style="color:#aaa;text-align:justify;margin-top:8pt">${'Paragraf Berikutnya '.repeat(30)}</div></div></div><div class="ds"></div>

<div class="mr"><label class="ck"><input type="checkbox" class="gal0"${o.hide?'':' checked'}>Tambahkan ke galeri Gaya</label><label class="ck"><input type="checkbox" data-k="auto"${o.auto?' checked':''}>Perbarui otomatis</label></div>
<div class="mr"><label class="ck"><input type="radio" name="styscope" checked>Hanya di dokumen ini</label><label class="ck"><input type="radio" name="styscope" class="tpl">Dokumen baru dari templat ini</label></div>`,v=>{o.hide=!v.querySelector('.gal0').checked;M[i]=o;if(v.querySelector('.tpl').checked)store.set('stytpl',{...store.get('stytpl',{}),[i]:o});paint();},'OK');
    d.querySelector('.dg').classList.add('mst','sm');
    /* Nama s.d. Gaya berikutnya: label di samping, kolom selebar label terpanjang */
    [...d.querySelectorAll('.db > label')].slice(0,4).forEach(l=>{l.style.cssText='display:grid;grid-template-columns:9.6em minmax(0,1fr);align-items:center;gap:8px;flex:none';l.lastElementChild.style.cssText='width:100%;box-sizing:border-box;min-width:0';});
    /* Format: tombol menu ke atas di kiri, sebaris dengan Batal dan OK */
    const fm=document.createElement('button');fm.type='button';fm.className='stfm';fm.textContent='Format ▴';fm.setAttribute('aria-haspopup','menu');fm.style.marginRight='auto';d.querySelector('.dbt').prepend(fm);
    const show=()=>{const sh=wd.querySelector('style.stycss')?.sheet;if(sh)sh.disabled=true;const x=document.createElement(STY[i][1]);x.className=STY[i][2];x.style.cssText=css(full(i,o),STY[i][1]==='i');$('.page').appendChild(x);
      const c=getComputedStyle(x),pv=d.querySelector('.pv .smp');
      ['fontFamily','fontSize','fontWeight','fontStyle','textDecoration','color','textAlign','lineHeight','textTransform','fontVariant','letterSpacing','webkitTextStroke','textShadow','webkitBoxReflect','backgroundColor','marginTop','marginBottom','marginLeft','marginRight','transform','transformOrigin','listStyleType','listStylePosition','listStyleImage','textIndent','fontVariantCaps','fontVariantLigatures','fontVariantNumeric','fontFeatureSettings','fontKerning','textDecorationStyle','textDecorationColor','textEmphasis','textEmphasisPosition','position','top','filter','backgroundImage','backgroundClip','webkitBackgroundClip','webkitTextFillColor'].forEach(k=>pv.style[k]=k==='webkitBoxReflect'&&c[k]==='none'?'':c[k]);/* Chrome menolak 'none' di sini */
      /* nomor/butir, format penanda, perataan, dan skala huruf ikut ke pratinjau */
      const le=eff(i,o);pv.style.display=le.list?'list-item':'block';pv.style.width=x.style.width;
      let ms=d.querySelector('style.pvm');if(!ms){ms=document.createElement('style');ms.className='pvm';d.appendChild(ms);}
      ms.textContent=le.list?(mkCss(le)?`.wd .dg .pv .smp.smp::marker{${mkCss(le)}}`:'')+alCss('.wd .dg .pv .smp.smp',le,i):'';
      /* rata tengah/kanan memakai ::before: penanda bawaan harus mati agar tidak dobel */
      if(le.list&&alOK(le)){pv.style.listStyleType='none';pv.style.listStyleImage='none';}
      pv.style.borderImage=c.borderImageSource==='none'?'':c.borderImage;pv.style.boxShadow=c.boxShadow;pv.style.padding=c.padding;
      ['borderTop','borderRight','borderBottom','borderLeft'].forEach(k=>pv.style[k]=c[k+'Style']==='none'?'':c[k]);
      const pt=v=>Math.round(parseFloat(v)*7.5)/10,e=eff(i,o);
      pv.textContent=(e.asian||d.querySelector('.gscr').value!=='latin'?'Teks Contoh 样本文字 ':'Teks Contoh ').repeat(e.asian?8:12);
      d.querySelector('.ds').textContent=[`Font: ${c.fontFamily.split(',')[0].replace(/["']/g,'')}, ${pt(c.fontSize)} pt`,e.asian&&`Font Asia: ${e.asian}`,+c.fontWeight>=600&&'Tebal',c.fontStyle==='italic'&&'Miring',`Warna: #${c.color.match(/\d+/g).slice(0,3).map(v=>(+v).toString(16).padStart(2,"0")).join("")}`,`Perataan: ${{center:'Tengah',right:'Kanan',end:'Kanan',justify:'Rata kiri-kanan'}[c.textAlign]||'Kiri'}`,e.lh&&`Spasi baris: ${e.lh}`,`Sebelum: ${pt(c.marginTop)} pt`].filter(Boolean).join(', ');x.remove();if(sh)sh.disabled=false;
    };
    /* mulai dari nilai yang sedang tampil, bukan 0; "gap" = sebelum dan sesudah sekaligus */
    d.querySelectorAll('[data-st]').forEach(n=>n.onclick=()=>{const x=document.createElement(STY[i][1]);x.className=STY[i][2];x.style.cssText=css(eff(i,o));$('.page').appendChild(x);
      const c=getComputedStyle(x),gap=n.dataset.st==='gap',cur={before:parseFloat(c.marginTop)*.75,after:parseFloat(c.marginBottom)*.75,left:parseFloat(c.marginLeft)*2.54/96};x.remove();
      (gap?['before','after']:['left']).forEach(k=>o[k]=Math.max(0,Math.round(((o[k]??cur[k])+ +n.dataset.v)*100)/100));show();});
    watch(d,o,show);show();
    /* tombol B I U: sorotan awal mengikuti tampilan gaya saat ini; hanya yang diklik yang disimpan */
    const[,tag,cls]=STY[i],x=document.createElement(tag);x.className=cls;$('.page').appendChild(x);
    const cs=getComputedStyle(x),now={b:+cs.fontWeight>=600,i:cs.fontStyle==='italic',u:cs.textDecorationLine.includes('underline'),font:cs.fontFamily.split(',')[0].replace(/["']/g,''),size:Math.round(parseFloat(cs.fontSize)*1.5)/2,align:cs.textAlign,color:'#'+(cs.color.match(/\d+/g)||[0,0,0]).slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join('')};x.remove();
    /* font, ukuran, warna: dropdown & palet seperti di Beranda */
    const nowAl={start:'left',end:'right'}[now.align]||now.align;
    const scr=d.querySelector('.gscr');
    const fontVal=()=>{const l=o.font||now.font,a=eff(i,o).asian;return scr.value==='latin'?l:scr.value==='asian'?a||'(bawaan)':a===l?l:a?'(campuran)':l;};
    const paintG=()=>d.querySelectorAll('[data-g]').forEach(btn=>{const k=btn.dataset.g,v=k==='font'?fontVal():o[k]||now[k];
      if(k==='color')btn.querySelector('span').style.borderBottom=`3px solid ${v}`;else btn.querySelector('.v').textContent=v;});
    const setG=(k,v)=>{const keys=k!=='font'?[k]:scr.value==='all'?['font','asian']:[scr.value==='asian'?'asian':'font'];
      keys.forEach(x=>{if(v)o[x]=x==='size'?+v:v;else delete o[x];});closeWP();paintG();show();};
    scr.onchange=()=>{closeWP();paintG();show();};
    d.querySelectorAll('[data-g]').forEach(btn=>btn.onclick=()=>{const k=btn.dataset.g,def='<div class="mi" data-v=""><span>(bawaan)</span></div>';
      if(k==='color'){openWP(btn,WordPal({attr:c=>`data-v="${c}"`,cur:o.color||'',auto:{label:'(bawaan)',attr:'data-v=""',on:!o.color},more:WordPalMore('data-more="1"')}),e=>{
          const t=e.target.closest('[data-v],[data-more]');if(!t)return;if(t.dataset.v!==undefined)return setG(k,t.dataset.v);
          closeWP();const inp=document.createElement('input');inp.type='color';inp.value=o.color||now.color;inp.oninput=()=>setG(k,inp.value);WordColorDlg(inp);});return;}
      const list=k!=='font'?SIZES:scr.value==='latin'?FONTS:scr.value==='asian'?ASIAN:[...new Set([...FONTS,...ASIAN])],cur=k==='font'?fontVal():o[k]||now[k];
      openWP(btn,def+list.map(v=>`<div class="mi${String(v)===String(cur)?' cur':''}" data-v="${v}"${k==='font'?` style="font-family:'${v}'"`:''}><span>${v}</span></div>`).join(''),e=>{const t=e.target.closest('[data-v]');if(t)setG(k,t.dataset.v);});});
    paintG();
    /* perataan & spasi baris: ikon Beranda dengan sorotan */
    const lhBtn=d.querySelector('.glh'),paintP=()=>{d.querySelectorAll('[data-al]').forEach(btn=>{const on=btn.dataset.al===(o.align||nowAl);btn.classList.toggle('on',on);btn.setAttribute('aria-pressed',on);});
      lhBtn.querySelector('.v').textContent=o.lh?String(o.lh).replace('.',','):'';};
    d.querySelectorAll('[data-al]').forEach(btn=>btn.onclick=()=>{if(o.align===btn.dataset.al)delete o.align;else o.align=btn.dataset.al;paintP();show();});
    lhBtn.onclick=()=>openWP(lhBtn,[['','(bawaan)'],[1,'1'],[1.15,'1,15'],[1.5,'1,5'],[2,'2']].map(([v,t])=>`<div class="mi${String(o.lh||'')===String(v)?' cur':''}" data-v="${v}"><span>${t}</span></div>`).join(''),e=>{
      const t=e.target.closest('[data-v]');if(!t)return;delete o.lhr;delete o.lhpt;if(t.dataset.v)o.lh=+t.dataset.v;else delete o.lh;closeWP();paintP();show();});
    paintP();d.querySelector('.glh').addEventListener('click',()=>show());
    /* gaya karakter: perataan, spasi, dan inden tidak berlaku */
    if(STY[i][1]==='i')d.querySelectorAll('[data-al],.glh,[data-st]').forEach(b=>{b.disabled=true;b.style.opacity=.4;b.classList.remove('on');});
    d.querySelectorAll('[data-t]').forEach(btn=>{const k=btn.dataset.t,paintBtn=()=>{const on=!!(o[k]??now[k]);btn.classList.toggle('on',on);btn.setAttribute('aria-pressed',on);};
      btn.onclick=()=>{o[k]=!(o[k]??now[k]);paintBtn();show();};paintBtn();});
    const pick=k=>{
      const P={
}[k];
      if(k==='font')return fontDlg(i,o,()=>{paintG();paintP();d.querySelectorAll('[data-t]').forEach(b=>{const on=!!(o[b.dataset.t]??now[b.dataset.t]);b.classList.toggle('on',on);b.setAttribute('aria-pressed',on);});show();});
      if(k==='para')return paraDlg(i,o,()=>{paintG();paintP();show();});
      if(k==='tab')return tabsDlg(i,o,show);
      if(k==='frame')return frameDlg(i,o,show);
      if(k==='num')return numDlg(i,o,show);
      if(k==='key')return keyDlg(i,o,d.querySelector('.ds').textContent);
      if(k==='fx')return fxPane(i,o,()=>{paintG();show();});
      if(k==='border')return bsDlg(null,{o,done:show});
      if(P)sub(P[0],o,P[1],show);};
    fm.onclick=()=>{wd.querySelector('.stym')?.remove();const m=document.createElement('div');m.className='stym';m.setAttribute('role','menu');
      m.innerHTML=[['font','Font…'],['para','Paragraf…'],['tab','Tab…'],['border','Batas…'],['frame','Bingkai…'],['num','Penomoran…'],['key','Tombol pintasan…'],['fx','Efek Teks…']].map(([k,t])=>`<button type="button" role="menuitem" data-k="${k}"${STY[i][1]==='i'&&(k==='para'||k==='tab'||k==='frame'||k==='num')?' disabled':''}>${t}</button>`).join('');
      wd.appendChild(m);const r=fm.getBoundingClientRect();m.style.cssText=`left:${r.left}px;top:${r.top-m.offsetHeight-2}px;z-index:999;width:max-content;min-width:0`;
      m.onclick=e=>{const k=e.target.dataset.k;if(k){m.remove();pick(k);}};
      setTimeout(()=>document.addEventListener('pointerdown',e=>{if(!m.contains(e.target))m.remove();},{once:true,capture:true}));};};
  /* klik kanan / tahan pada galeri */
  /* peramban hanya bisa memblok satu rentang: paragraf bergaya sama yang berurutan diblok sekaligus */
  const selectStyle=list=>{let n=1;while(n<list.length&&list[n-1].nextElementSibling===list[n])n++;
    page.focus({preventScroll:true});const r=document.createRange(),g=getSelection();r.setStart(list[0],0);r.setEnd(list[n-1],list[n-1].childNodes.length);g.removeAllRanges();g.addRange(r);list[0].scrollIntoView({block:'nearest'});
    if(n<list.length)toast(`Terblok ${n} dari ${list.length} paragraf; sisanya terpisah dan tidak bisa diblok sekaligus`);};
  const qatGallery=()=>{const q=wd.querySelector('.qat .l');if(!q||q.querySelector('.qgal'))return;
    q.insertAdjacentHTML('beforeend','<button class="qgal" data-a="stymore" title="Galeri gaya" aria-label="Galeri gaya"><b>A</b>▾</button>');};
  setTimeout(()=>{if(store.get('qgal'))qatGallery();});
  /* popup Ganti Nama Gaya seperti Word: judul dengan ? dan ✕, kotak nama terblok, OK dan Batal */
  const renameDlg=(i,nm)=>{
    const d=dlg('Ganti Nama Gaya','<label>Ketik nama baru untuk gaya ini<input type="text" class="rn" maxlength="30" autocomplete="off"></label>',x=>{
      const v=x.querySelector('.rn').value.trim();if(!v){toast('Nama gaya tidak boleh kosong');return false;}M[i]={...M[i],name:v};paint();},'OK');
    winDlg(d,'Ketik nama baru untuk gaya yang dipilih, lalu tekan OK. Tekan Batal untuk tetap memakai nama lama.');
    d.querySelector('.dg').classList.add('rnd');
    const n=d.querySelector('.rn');n.value=nm;n.focus();n.select();
    n.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();d.querySelector('.ok').click();}});
  };
  wd.addEventListener('contextmenu',e=>{const b=e.target.closest('.gal [data-a^="style:"]');if(!b)return;e.preventDefault();e.stopPropagation();
    const i=+b.dataset.a.split(':')[1],nm=(M[i]||{}).name||STY[i][0];wd.querySelector('.stym')?.remove();
    /* susunan menu seperti Word; "Pulihkan" hanya muncul bila ada gaya yang sudah diubah */
    const found=[...page.querySelectorAll(sel(i))].filter(x=>x.textContent.trim()),ic='<svg width="18" height="18" viewBox="0 0 18 18" fill="none"><path d="M1 15 6 3h1.500l3 7M3 11h6" stroke="#555" stroke-width="1.6"/><path d="m8 16 1-3 6-7 2 2-6 7z" fill="#fff" stroke="#2b579a" stroke-width="1.2"/></svg>';
    const it=(j,t,x='',off)=>`<button type="button" role="menuitem" data-j="${j}"${off?' disabled':''}><em>${x}</em><span>${t}</span></button>`;
    const m=document.createElement('div');m.className='stym styg';m.setAttribute('role','menu');
    m.innerHTML=it(0,`Perbarui ${esc(nm)} agar Sesuai Pilihan`)+it(1,'Ubah…',ic)+'<hr>'+it(5,`Pilih Semua: (${found.length?found.length+' paragraf':'Tidak Ada Data'})`,'',!found.length)+'<hr>'+it(2,'Ganti Nama…')+it(3,'Hapus dari Galeri Gaya')+(Object.keys(M).length?it(4,'Pulihkan Semua Bawaan'):'')+'<hr>'+it(6,'Tambahkan Galeri ke Bilah Alat Akses Cepat','',!!wd.querySelector('.qat .qgal'));
    wd.appendChild(m);const blk=curBlock();
    m.style.cssText=`left:${Math.max(4,Math.min(e.clientX,innerWidth-m.offsetWidth-4))}px;top:${Math.max(4,Math.min(e.clientY,innerHeight-m.offsetHeight-4))}px`;
    m.onmousedown=ev=>ev.preventDefault();
    m.onclick=ev=>{const j=ev.target.closest('[data-j]')?.dataset.j;if(j===undefined)return;m.remove();
      if(j==='5')return selectStyle(found);
      if(j==='6'){store.set('qgal',true);qatGallery();return toast('Galeri gaya ditambahkan ke Bilah Alat Akses Cepat');}
      if(j==='0'){if(!blk)return toast('Letakkan kursor di paragraf dulu');const c=getComputedStyle(blk.querySelector('span,font')||blk);
        M[i]={...M[i],font:c.fontFamily.split(',')[0].replace(/["']/g,''),size:Math.round(parseFloat(c.fontSize)*7.5)/10,b:+c.fontWeight>=600,i:c.fontStyle==='italic',u:c.textDecorationLine.includes('underline'),color:'#'+c.color.match(/\d+/g).slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join(''),align:getComputedStyle(blk).textAlign.replace('start','left')};paint();}
      else if(j==='1')modify(i);else if(j==='2')renameDlg(i,nm);
      else{if(j==='3')M[i]={...M[i],hide:true};else M={};paint();}};
    setTimeout(()=>document.addEventListener('pointerdown',ev=>{if(!m.contains(ev.target))m.remove();},{once:true,capture:true}));},true);
  /* klik kanan / tahan lama pada galeri kumpulan gaya (tab Desain) */
  wd.addEventListener('contextmenu',e=>{const b=e.target.closest('.ssc');if(!b)return;e.preventDefault();e.stopPropagation();
    const i=+b.className.match(/\bk(\d+)/)[1];wd.querySelector('.stym')?.remove();
    const x=document.createElement('div');x.className='stym';x.innerHTML=[`Terapkan ${SSETS[i].n}`,'Atur sebagai Default','Atur Ulang ke Kumpulan Gaya Default'].map((t,j)=>`<button type="button" data-j="${j}">${t}</button>`).join('');
    wd.appendChild(x);x.style.left=Math.max(4,Math.min(e.clientX,innerWidth-x.offsetWidth-4))+'px';x.style.top=Math.max(4,Math.min(e.clientY,innerHeight-x.offsetHeight-4))+'px';
    x.onclick=ev=>{const j=ev.target.dataset.j;if(j===undefined)return;x.remove();closeWP();
      if($('.wd').classList.contains('noss'))return toast('Pergantian kumpulan gaya diblokir');
      applyDesign(j==='2'?{ss:0,ps:8,lh:1.08}:{ss:i});if(j==='1'){store.set('design',D);toast('Format disimpan sebagai default');}};
    setTimeout(()=>document.addEventListener('pointerdown',ev=>{if(!x.contains(ev.target))x.remove();},{once:true,capture:true}));},true);
  /* Perbarui otomatis: perataan & spasi paragraf ikut menjadi bagian gaya */
  wd.addEventListener('input',e=>{if(!e.target.closest('.page'))return;const b=curBlock();if(!b)return;const h=Object.entries(M).find(([i,o])=>o.auto&&STY[i]&&b.matches(sel(i)));if(!h)return;
    const[i,o]=h,al=b.style.textAlign,lh=+b.style.lineHeight;if(!al&&!lh)return;M[i]={...o,...(al&&{align:al}),...(lh&&{lh})};b.style.textAlign=b.style.lineHeight='';paint();});
  /* gaya paragraf berikutnya dan tombol pintasan */
  wd.addEventListener('keydown',e=>{if(!e.target.closest('.page'))return;
    const kc=combo(e);if(kc){const h=Object.entries(M).find(([j,x])=>STY[j]&&keysOf(x).includes(kc));if(h){e.preventDefault();e.stopPropagation();acts.style(+h[0]);return;}}
    if(e.altKey)return;
    if(e.key!=='Enter'||e.shiftKey)return;const b=curBlock();if(!b)return;const h=Object.entries(M).find(([i,o])=>o.next!==undefined&&o.next!==''&&b.matches(sel(i)));if(h)setTimeout(()=>acts.style(+h[1].next));},true);
  const VARS=['--wmt','--wmr','--wms','--wmf','--wmc','--wmo','--wmi','--wmk','--wmfl','background'];
  const getP=()=>{const P=$('.paper'),v={};VARS.forEach(k=>{const x=P.style.getPropertyValue(k);if(x)v[k]=x;});
    const c=['wm','wmpic'].filter(k=>P.classList.contains(k));return c.length||v.background||P.dataset.pb?{c,v,wm:P.dataset.wm,pb:P.dataset.pb}:null;};
  const setP=o=>{const P=$('.paper');VARS.forEach(k=>P.style.removeProperty(k));P.classList.remove('wm','wmpic');delete P.dataset.wm;delete P.dataset.pb;
    if(o){for(const k of VARS){const x=o.v&&o.v[k];/* hanya gambar tertanam, tanpa alamat luar */if(x&&!/url\((?!\s*["']?data:)/i.test(x))P.style.setProperty(k,x);}
      (o.c||[]).forEach(k=>{if(k==='wm'||k==='wmpic')P.classList.add(k);});if(o.wm)P.dataset.wm=o.wm;
      if(o.pb)try{P.dataset.pb=JSON.stringify(JSON.parse(o.pb),(k,x)=>typeof x==='string'?x.replace(/[<>"\\;{}]/g,''):x);}catch{}}
    P.classList.toggle('wm-r');renderWM();};
  /* tulis gaya yang diubah ke word/styles.xml agar terbaca Microsoft Word */
  const WID={0:['Normal','Normal'],1:['NoSpacing','No Spacing'],2:['Heading1','heading 1'],3:['Heading2','heading 2'],4:['Title','Title'],5:['Subtitle','Subtitle'],10:['Quote','Quote'],11:['IntenseQuote','Intense Quote'],15:['ListParagraph','List Paragraph'],16:['TableofFigures','table of figures']};
  STY.forEach((x,i)=>{const m=/^s-idx(\d)$/.exec(x[2]);if(m)WID[i]=['Index'+m[1],'index '+m[1]];
    if(x[2]==='s-toa')WID[i]=['TableofAuthorities','table of authorities'];if(x[2]==='s-toah')WID[i]=['TOAHeading','toa heading'];});
  const writeStyles=async z=>{const f=z.file('word/styles.xml');if(!f)return;
    const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',X=new DOMParser().parseFromString(await f.async('string'),'application/xml');
    const el=(n,a={})=>{const x=X.createElementNS(W,'w:'+n);for(const k in a)x.setAttributeNS(W,'w:'+k,a[k]);return x;};
    const get=(p,n)=>[...p.children].find(x=>x.localName===n);
    const set=(p,n,a)=>{get(p,n)?.remove();const x=el(n,a);p.appendChild(x);return x;};
    const sort=(p,order)=>order.split(' ').forEach(n=>[...p.children].filter(x=>x.localName===n).forEach(x=>p.appendChild(x)));
    const tw=v=>Math.round(v*567),hx=v=>v.replace('#','').toUpperCase(),has=v=>v!==undefined&&v!=='';
    if(![...X.getElementsByTagNameNS(W,'style')].some(x=>x.getAttributeNS(W,'styleId')==='Normal')){const n=el('style',{type:'paragraph',default:'1',styleId:'Normal'});set(n,'name',{val:'Normal'});set(n,'qFormat');X.documentElement.appendChild(n);}
    let x14=false;
    for(const[i,o]of Object.entries(M)){if(!WID[i])continue;const[id,nm]=WID[i];
      let s=[...X.getElementsByTagNameNS(W,'style')].find(x=>x.getAttributeNS(W,'styleId')===id);
      if(!s){s=el('style',{type:'paragraph',styleId:id});if(id==='Normal')s.setAttributeNS(W,'w:default','1');X.documentElement.appendChild(s);}
      set(s,'name',{val:o.name||nm});
      const base=has(o.base)?WID[o.base]?.[0]:id==='Normal'?null:'Normal';get(s,'basedOn')?.remove();if(base)set(s,'basedOn',{val:base});
      if(has(o.next)&&WID[o.next])set(s,'next',{val:WID[o.next][0]});
      get(s,'autoRedefine')?.remove();if(o.auto)set(s,'autoRedefine');get(s,'qFormat')?.remove();if(!o.hide)set(s,'qFormat');
      const P=get(s,'pPr')||s.appendChild(el('pPr')),R=get(s,'rPr')||s.appendChild(el('rPr'));
      if(o.keep)set(P,'keepNext');if(o.brk)set(P,'pageBreakBefore');
      for(const[k,n]of[['klines','keepLines'],['widow','widowControl'],['noln','suppressLineNumbers'],['nohyph','suppressAutoHyphens'],['ctx','contextualSpacing'],['mirror','mirrorIndents'],['kinsoku','kinsoku'],['hang','overflowPunct'],['topp','topLinePunct'],['asde','autoSpaceDE'],['asdn','autoSpaceDN'],['adjr','adjustRightInd'],['snap','snapToGrid']])if(o[k]!==undefined)set(P,n,o[k]?{}:{val:'0'});
      if(o.wbreak!==undefined)set(P,'wordWrap',{val:o.wbreak?'0':'1'});
      if(o.twrap)set(P,'textboxTightWrap',{val:o.twrap});
      if(o.fr!==undefined){get(P,'framePr')?.remove();if(o.fr){const v={...WordPara.FRAME,...o},a={wrap:v.frwrap==='around'?'around':'notBeside',hAnchor:v.frxr==='column'?'text':v.frxr,vAnchor:v.fryr==='paragraph'?'text':v.fryr,hSpace:tw(+v.frxs||0),vSpace:tw(+v.frys||0)};
        if(typeof v.frx==='number')a.x=tw(v.frx);else a.xAlign=v.frx;if(typeof v.fry==='number')a.y=tw(v.fry);else a.yAlign=v.fry;
        if(v.frwr==='exact'&&v.frw!=='')a.w=tw(v.frw);if(v.frhr!=='auto'&&v.frh!==''){a.h=tw(v.frh);a.hRule=v.frhr;}if(v.frlock)a.anchorLock='1';
        set(P,'framePr',a);}}
      if(o.tabs!==undefined){get(P,'tabs')?.remove();const list=WordPara.parseTabs(o.tabs);
        if(list.length){const x=P.appendChild(el('tabs'));for(const t of list){const y=el('tab',{val:t.a,pos:tw(t.p),...(t.l&&{leader:['none','dot','hyphen','underscore','middleDot'][t.l]})});x.appendChild(y);}}}
      if(o.talign)set(P,'textAlignment',{val:o.talign});if(o.olvl)set(P,'outlineLvl',{val:o.olvl-1});
      if(o.bxset){get(P,'pBdr')?.remove();if(!o.bg)get(P,'shd')?.remove();
        const b=boxOf(o),V={solid:'single',dotted:'dotted',dashed:'dashed',dashdot:'dotDash',double:'double',triple:'triple',wavy:'wave',dwavy:'doubleWave',thick:'thick',stripe:'dashDotStroked',groove:'threeDEngrave',ridge:'threeDEmboss'};
        if(b.set!=='none'){const x=P.appendChild(el('pBdr'));for(const[k,n]of[['t','top'],['l','left'],['b','bottom'],['r','right']])if(b.sides.includes(k))set(x,n,{val:V[b.style]||'single',sz:Math.max(2,Math.min(96,Math.round(b.w*8))),space:Math.min(31,Math.round(padOf(o)[k])),color:hx(b.color),...(b.set==='shadow'&&{shadow:'1'})});}}
      if(o.bg)set(P,'shd',{val:'clear',color:'auto',fill:hx(o.bg)});
      if(has(o.lh)||has(o.before)||has(o.after)){const x=get(P,'spacing')||P.appendChild(el('spacing')),a=(k,v)=>x.setAttributeNS(W,'w:'+k,v);
        if(has(o.lh)){a('line',Math.round(o.lh*240));a('lineRule','auto');}if(has(o.before))a('before',Math.round(o.before*20));if(has(o.after))a('after',Math.round(o.after*20));}
      if(has(o.left)||has(o.right)||has(o.first))set(P,'ind',{left:tw(o.left||0),right:tw(o.right||0),...(o.first<0?{hanging:tw(-o.first)}:{firstLine:tw(o.first||0)})});
      const xi=/^Index(\d)$/.exec(id);if(xi&&!has(o.left)&&!has(o.first))set(P,'ind',{left:tw(xi[1]*.39),hanging:tw(.39)});
      if(id==='TableofAuthorities'&&!has(o.left)&&!has(o.first))set(P,'ind',{left:tw(.5),hanging:tw(.5)});
      if(id==='TOAHeading'){if(o.b===undefined)set(R,'b');if(!o.size)set(R,'sz',{val:24});if(!has(o.before))(get(P,'spacing')||P.appendChild(el('spacing'))).setAttributeNS(W,'w:before','120');}
      if(o.lhr){const x=get(P,'spacing')||P.appendChild(el('spacing'));x.setAttributeNS(W,'w:line',Math.round(o.lhpt*20));x.setAttributeNS(W,'w:lineRule',o.lhr);}
      if(o.align)set(P,'jc',{val:o.align==='justify'?'both':o.align});
      if(o.font||o.asian){const rf=get(R,'rFonts')||R.appendChild(el('rFonts')),fa={};if(o.font)Object.assign(fa,{ascii:o.font,hAnsi:o.font,cs:o.font});if(o.asian)fa.eastAsia=o.asian;
        for(const k in fa){rf.removeAttributeNS(W,k==='cs'?'cstheme':k+'Theme');rf.setAttributeNS(W,'w:'+k,fa[k]);}}
      for(const[k,n]of[['b','b'],['i','i'],['caps','caps'],['small','smallCaps'],['strike','strike']])if(o[k]!==undefined)set(R,n,o[k]?{}:{val:'0'});
      if(o.u!==undefined)set(R,'u',{val:o.u?o.ustyle||'single':'none',...(o.ucolor&&{color:hx(o.ucolor)})});
      if(o.dstrike!==undefined)set(R,'dstrike',o.dstrike?{}:{val:'0'});
      if(o.hidden!==undefined)set(R,'vanish',o.hidden?{}:{val:'0'});
      if(o.va!==undefined)set(R,'vertAlign',{val:{super:'superscript',sub:'subscript'}[o.va]||'baseline'});
      if(o.emph!==undefined)set(R,'em',{val:o.emph||'none'});
      if(o.scale)set(R,'w',{val:o.scale});
      if(has(o.kern))set(R,'kern',{val:Math.round(o.kern*2)});
      if(has(o.pos))set(R,'position',{val:Math.round(o.pos*2)});
      /* fitur OpenType memakai elemen Word 2010 (w14) */
      const W14='http://schemas.microsoft.com/office/word/2010/wordml',w14=(n,val)=>{const x=X.createElementNS(W14,'w14:'+n);if(val!==undefined)x.setAttributeNS(W14,'w14:val',val);R.appendChild(x);x14=true;return x;};
      [...R.children].filter(x=>x.namespaceURI===W14&&/^(ligatures|numForm|numSpacing|stylisticSets|cntxtAlts)$/.test(x.localName)).forEach(x=>x.remove());
      if(o.color)set(R,'color',{val:hx(o.color)});
      if(o.size){set(R,'sz',{val:Math.round(o.size*2)});set(R,'szCs',{val:Math.round(o.size*2)});}
      if(has(o.sp))set(R,'spacing',{val:Math.round(o.sp*20)});
      sort(P,'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl');
      sort(R,'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike vanish color spacing w kern position sz szCs u vertAlign em lang');
      if(o.lig)w14('ligatures',o.lig);if(o.nform)w14('numForm',o.nform);if(o.nsp)w14('numSpacing',o.nsp);
      if(+o.sset){const x=w14('stylisticSets'),y=X.createElementNS(W14,'w14:styleSet');y.setAttributeNS(W14,'w14:id',o.sset);x.appendChild(y);}
      if(o.calt!==undefined)w14('cntxtAlts',o.calt?'1':'0');
      sort(s,'name aliases basedOn next link autoRedefine uiPriority semiHidden unhideWhenUsed qFormat pPr rPr');}
    if(x14){const root=X.documentElement,MC='http://schemas.openxmlformats.org/markup-compatibility/2006',ns='http://www.w3.org/2000/xmlns/';
      root.setAttributeNS(ns,'xmlns:w14','http://schemas.microsoft.com/office/word/2010/wordml');root.setAttributeNS(ns,'xmlns:mc',MC);
      const ig=root.getAttributeNS(MC,'Ignorable')||'';if(!/\bw14\b/.test(ig))root.setAttributeNS(MC,'mc:Ignorable',(ig+' w14').trim());}
    z.file('word/styles.xml',new XMLSerializer().serializeToString(X));};
  return{
    tabsOf(el){for(const[i,o]of Object.entries(M))if(STY[i]&&STY[i][1]!=='i'&&el.matches(sel(i))){const t=eff(i,o).tabs;if(t)return t;}return '';},
    /* "Atur sebagai Default" dari popup Paragraf dokumen: gaya Normal dokumen ini dan dokumen baru */
    paraDefault(n){n={...n};delete n.brk;delete n.olvl;   /* hanya berlaku per paragraf */
      M[0]={...M[0],...n};for(const k of ['lh','lhr','lhpt'])if(M[0][k]===null)delete M[0][k];setDefault(0,n);paint();},
    /* tombol Ubah di popup Gaya Tabel Gambar: popup Ubah Gaya yang sama dengan galeri Beranda */
    ubah(cls,done){modify(STY.findIndex(x=>x[2]===cls));[...wd.querySelectorAll('.ov')].pop().querySelector('.ok').addEventListener('click',()=>setTimeout(done));},
    /* popup Font untuk teks terblok: hanya properti yang diubah yang dikembalikan */
    pickFont(seed,done){const o={...seed},old=css(seed,true).split(';');fontDlg(0,o,()=>done(css(o,true).split(';').filter(x=>x&&!old.includes(x)).join(';')));},
    normal(){const o={...M[0]};fontDlg(0,o,()=>{M[0]=o;paint();});},
    classes(){const r={};for(const i in M)if(WID[i]&&STY[i][2])r[STY[i][2]]=WID[i][0];return r;},
    reset(){M=structuredClone(store.get('stytpl',{}));setP(null);paint();},
    async load(buf){const z=await window.JSZip.loadAsync(buf),f=z.file(PART);const{_p,...rest}=f?JSON.parse(await f.async('string')):{};M=rest;
      /* buang karakter yang bisa keluar dari aturan CSS */
      for(const o of Object.values(M))for(const k in o)if(typeof o[k]==='string')o[k]=o[k].replace(/[{}<>;"'\\]/g,'');setP(_p);paint();},
    async save(blob){const _p=getP();if(!_p&&!Object.keys(M).length)return blob;const z=await window.JSZip.loadAsync(await blob.arrayBuffer()),t='[Content_Types].xml';let x=await z.file(t).async('string');
      if(!/Extension="json"/.test(x))z.file(t,x.replace('</Types>','<Default Extension="json" ContentType="application/json"/></Types>'));
      await writeStyles(z);
      z.file(PART,JSON.stringify(_p?{...M,_p}:M));return z.generateAsync({type:'blob',mimeType:blob.type,compression:'DEFLATE'});}
  };
}
/* ===== Batas dan Arsiran ===== */
const BART=['🍎','🌲','🌴','🌸','🎈','🖊️','❤️','⭐','🌟','🍀','🎁','✂️','◆','■','●','✿','❄️','🦋'];
const svgUrl=h=>`url("data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="36" height="36">'+h+'</svg>')}")`;
const edge9=(seg,c)=>svgUrl([[12,0,0],[36,12,90],[24,36,180],[0,24,270],[0,0,0],[24,0,0],[0,24,0],[24,24,0]].map(([x,y,r])=>`<g transform="translate(${x} ${y}) rotate(${r})" fill="${c}" stroke="${c}">${seg}</g>`).join(''));
const BST={solid:'',dotted:'',dashed:'',dashdot:'<path d="M0 6h6M8 6h2" stroke-width="3"/>',double:'',triple:'<path d="M0 2h12M0 6h12M0 10h12"/>',wavy:'<path d="M0 6Q3 1 6 6T12 6" fill="none" stroke-width="1.5"/>',dwavy:'<path d="M0 4Q3 0 6 4T12 4M0 9Q3 5 6 9T12 9" fill="none"/>',thick:'<path d="M0 0h12v6H0zM0 9h12v1H0z" stroke="none"/>',stripe:'<path d="M0 10L6 2h4L4 10z" stroke="none"/>',groove:'',ridge:''};
/* gaya CSS satu kotak bingkai: o={set,style,color,w(pt),art,sides} */
function bsCss(o){
  if(o.set==='none')return '';
  const px=Math.max(1,o.w*96/72),on=k=>o.sides.includes(k),W=v=>['t','r','b','l'].map(k=>on(k)?v+'px':'0').join(' ');
  let c;
  if(o.art)c=`border-style:solid;border-width:${W(Math.max(16,px*4))};border-image:${svgUrl([0,1,2,3,5,6,7,8].map(i=>`<text x="${i%3*12+6}" y="${(i/3|0)*12+10}" font-size="10" text-anchor="middle" fill="${o.color}">${o.art}</text>`).join(''))} 12 round;`;
  else if(BST[o.style])c=`border-style:solid;border-width:${W(Math.max(8,px*3))};border-image:${edge9(BST[o.style],o.color)} 12 round;`;
  else c=`border-style:${o.style};border-color:${o.color};border-width:${W(o.style==='double'||o.style==='groove'||o.style==='ridge'?Math.max(3,px*3):px)};`;
  if(o.set==='shadow')c+=`box-shadow:${px+2}px ${px+2}px 0 ${o.color};`;
  if(o.set==='3d')c+=`box-shadow:inset 0 0 0 1px #fff,${px}px ${px}px ${px}px #0006;`;
  return c;
}
/* bingkai milik gaya disimpan sebagai kunci datar (ikut disaring saat .docx dibuka) */
const boxOf=o=>({set:o.bxset,style:o.bxst||'solid',color:o.bxc||'#000000',w:+o.bxw||.5,art:'',sides:o.bxsd??'trbl'});
/* st={o,done}: dipakai Ubah Gaya (hasil masuk ke gaya), tanpa st: diterapkan ke dokumen */
/* ikon Setelan: halaman kecil berisi baris teks, bingkainya sesuai jenis */
function setIco(k){
  const F='<path d="M12 12h16M12 16h16M12 20h16M12 24h16M12 28h11" stroke="#999" stroke-width="1.5"/>';
  const box=(x,w)=>`<rect x="${x}" y="${x}" width="${w}" height="${w}" stroke="#111" stroke-width="2"/>`;
  const B={none:'',box:box(6,28),shadow:box(6,27)+'<path d="M35 9v26H9" stroke="#111" stroke-width="3"/>',
    '3d':box(4,32)+'<rect x="8" y="8" width="24" height="24" stroke="#111" stroke-width="1"/>',
    custom:'<path d="M6 6h28M34 6v28" stroke="#111" stroke-width="2"/><path d="M6 34h28" stroke="#111" stroke-width="2" stroke-dasharray="3 3"/><path d="M6 6l3 4-3 4 3 4-3 4 3 4-3 4 3 4" stroke="#111" stroke-width="1.3"/>'};
  return `<svg viewBox="0 0 40 40" width="40" height="40" fill="none" aria-hidden="true"><rect x=".5" y=".5" width="39" height="39" fill="#fff" stroke="#bbb"/>${F}${B[k]}</svg>`;
}
/* jarak batas dari teks per sisi (pt), bawaan Word: atas/bawah 1, kiri/kanan 4; bxpad = berkas versi lama (px) */
const PADW={t:1,b:1,l:4,r:4};
const padOf=o=>{if(o.bxpt){const[t,b,l,r]=String(o.bxpt).split(',').map(Number);return{t,b,l,r};}
  if(o.bxpad!==undefined){const v=+(o.bxpad*.75).toFixed(1);return{t:v,b:v,l:v,r:v};}return{...PADW};};
const padCss=p=>`${p.t}pt ${p.r}pt ${p.b}pt ${p.l}pt`;
/* popup "Opsi Batas dan Arsiran": jarak Atas/Bawah/Kiri/Kanan dengan pratinjau */
function bsOpsi(val,sides,page,done){
  const n={...val},pt=v=>String(v).replace('.',',')+' pt';
  const box=(k,t)=>`<label><span>${t}</span><span class="fsp"><input type="text" inputmode="decimal" data-k="${k}" value="${pt(n[k])}" aria-label="${t.replace(':','')}"><span><button type="button" data-bs="${k}" data-d="1" aria-label="Tambah">▲</button><button type="button" data-bs="${k}" data-d="-1" aria-label="Kurangi">▼</button></span></span></label>`;
  const d=dlg('Opsi Batas dan Arsiran',`<b>${page?'Dari tepi halaman':'Dari teks'}</b><div class="bsog">${box('t','Atas:')}${box('l','Kiri:')}${box('b','Bawah:')}${box('r','Kanan:')}</div><b>Pratinjau</b><div class="bsopv"></div>`,()=>{done(n);});
  d.querySelector('.dg').classList.add('mst','bso','tetap');d.style.zIndex=1001;
  const paint=()=>{const k=1.4,L=28,R=166,T=28,B=127;let g='';
    for(const[x,y,a,b]of[[L,T,-1,-1],[R,T,1,-1],[L,B,-1,1],[R,B,1,1]])g+=`<path d="M${x+a*14} ${y}H${x}V${y+b*14}" stroke="#555" fill="none"/>`;
    for(let i=0;i<12;i++){const y=T+1+i*8,x=i?L:L+46,w=i===11?92:R-x;g+=`<path d="M${x} ${y+2}h${w}" stroke="#a6a6a6" stroke-width="4"/>`;}
    /* garis batas pada sisi yang aktif, bergeser sesuai jarak (halaman: makin besar makin ke dalam) */
    const off=v=>page?18-Math.min(v,31)*k/2:-2-Math.min(v,31)*k/2,y0=T+off(n.t),y1=B-off(n.b),x0=L+off(n.l),x1=R-off(n.r);
    const ln={t:`M${x0} ${y0}H${x1}`,b:`M${x0} ${y1}H${x1}`,l:`M${x0} ${y0}V${y1}`,r:`M${x1} ${y0}V${y1}`};
    for(const s of sides)g+=`<path d="${ln[s]}" stroke="#000" fill="none"/>`;
    d.querySelector('.bsopv').innerHTML=`<svg viewBox="0 0 194 155" width="194" height="155" aria-hidden="true"><rect width="194" height="155" fill="#fff"/>${g}</svg>`;};
  const read=v=>{const x=parseFloat(String(v).replace(',','.'));return isFinite(x)?Math.max(0,Math.min(31,+x.toFixed(1))):null;};
  d.addEventListener('input',e=>{const k=e.target.dataset.k;if(!k)return;const v=read(e.target.value);if(v!==null){n[k]=v;paint();}});
  d.addEventListener('change',e=>{const k=e.target.dataset.k;if(k)e.target.value=pt(n[k]);});
  d.addEventListener('click',e=>{const b=e.target.closest('[data-bs]');if(!b)return;const k=b.dataset.bs;n[k]=read(n[k]+ +b.dataset.d);d.querySelector(`[data-k=${k}]`).value=pt(n[k]);paint();});
  const ok=d.querySelector('.ok');d.querySelector('.x').before(ok);
  paint();
}
function bsDlg(bl,st){
  const paper=$('.paper');let pb=null;try{pb=JSON.parse(paper.dataset.pb||'null');}catch{}
  const base=()=>({set:'none',style:'solid',color:'#000000',w:.5,art:'',sides:'trbl'});
  const P=base(),G=pb||{...base(),to:'all'},S={fill:'',pat:0,pc:'',pad:{...PADW}};let tab=1;
  /* dokumen lama menyimpan satu jarak halaman dalam px */
  if(!G.pt){const v=G.gap!==undefined?Math.min(31,+(G.gap*.75).toFixed(1)):24;G.pt={t:v,b:v,l:v,r:v};}
  /* paragraf yang sudah berbingkai: popup Opsi menampilkan jarak yang sedang dipakai */
  if(!st&&bl[0]&&bl[0].style.borderStyle){const c=bl[0].style;for(const[k,n]of[['t','Top'],['b','Bottom'],['l','Left'],['r','Right']]){const v=c['padding'+n];if(v)S.pad[k]=+(parseFloat(v)*(v.endsWith('px')?.75:1)).toFixed(1);}}
  if(st){const o=st.o;tab=0;
    if(o.bxset)Object.assign(P,boxOf(o));
    else if(o.bs)Object.assign(P,{set:o.side&&o.side!=='all'?'custom':'box',style:o.bs,color:o.bc||'#000000',w:+o.bw||1,sides:{top:'t',bottom:'b',left:'l'}[o.side]||'trbl'});
    Object.assign(S,{fill:o.shf??o.bg??'',pat:+o.shp||0,pc:o.shpc||'',pad:padOf(o)});}
  const cur=()=>tab?G:P;
  const shade=()=>{if(!S.pat)return S.fill;const f=S.fill||'#ffffff';return '#'+[1,3,5].map(i=>Math.round(parseInt(f.substr(i,2),16)*(1-S.pat/100)+parseInt((S.pc||'#000000').substr(i,2),16)*S.pat/100).toString(16).padStart(2,'0')).join('');};
  const opt=(l,v)=>l.map(([k,n])=>`<option value="${k}"${String(k)===String(v)?' selected':''}>${n}</option>`).join('');
  /* tombol sisi: ikon kotak titik-titik dengan sisi terkait dipertegas, seperti Word */
  const sdBtn=(k,n)=>`<button type="button" data-sd="${k}" title="${n}" aria-label="${n}"><svg viewBox="0 0 16 16" width="18" height="18" fill="none" stroke="#555"><path d="M2 2h12v12H2zM8 2v12M2 8h12" stroke-dasharray="1 2" stroke="#888"/><path d="${{t:'M2 2h12',b:'M2 14h12',l:'M2 2v12',r:'M14 2v12'}[k]}" stroke="#000" stroke-width="1.6"/></svg></button>`;
  const d=dlg('Batas dan Arsiran',`<div class="mtabs">${['Batas','Batas Halaman','Arsiran'].map((t,i)=>`<button type="button" data-tb="${i}">${t}</button>`).join('')}</div><div class="bsg">
<div class="c bd1"><b>Setelan</b>${[['none','Tanpa'],['box','Kotak'],['shadow','Bayangan'],['3d','3-D'],['custom','Kustom']].map(([k,n])=>`<button type="button" data-set="${k}" class="set">${setIco(k)}<span>${n}</span></button>`).join('')}</div>
<div class="c bd1"><b>Gaya</b><div class="bsl">${Object.keys(BST).map(k=>`<button type="button" data-st="${k}" title="${k}"><i style="${bsCss({...base(),set:'box',style:k,w:1.5,sides:'t'})}"></i></button>`).join('')}</div><div class="fw"><span>Warna:</span><button type="button" class="wdd" data-pop="color" aria-haspopup="true"></button></div><div class="fw"><span>Lebar:</span><button type="button" class="wdd" data-pop="w" aria-haspopup="true"></button></div><div class="fw" data-art><span>Seni:</span><button type="button" class="wdd" data-pop="art" aria-haspopup="true"></button></div></div>
<div class="c sh"><b class="grp">Isian</b><div class="shr fl"><button type="button" class="wdd" data-pop="fill" aria-haspopup="true"></button></div><b class="grp">Pola</b><div class="shr"><span>Gaya:</span><button type="button" class="wdd" data-pop="pat" aria-haspopup="true"></button></div><div class="shr"><span>Warna:</span><button type="button" class="wdd" data-pop="pc" aria-haspopup="true"></button></div></div>
<div class="c"><b>Pratinjau</b><div class="pv"><div class="sdv bd1">${sdBtn('t','Atas')}${sdBtn('b','Bawah')}</div><div class="bsp">${'<s></s>'.repeat(4)}<div class="bx">${'<i></i>'.repeat(9)}</div></div><div class="sdh bd1">${sdBtn('l','Kiri')}${sdBtn('r','Kanan')}</div></div><div class="apl"><label>Terapkan ke<select data-f="to"></select></label><button type="button" class="opsi">Opsi…</button></div></div></div>`,()=>{
    if(st){const o=st.o;for(const k of ['bs','side','bw','bc','bg','shf','shp','shpc','bxset','bxst','bxc','bxw','bxsd','bxpad','bxpt'])delete o[k];
      /* 'none' hanya ditulis bila memang menghapus bingkai */
      Object.assign(o,{bxset:P.set,bxst:P.style,bxc:P.color,bxw:P.w,bxsd:P.sides,bxpt:[S.pad.t,S.pad.b,S.pad.l,S.pad.r].join(',')});if(shade())Object.assign(o,{bg:shade(),shf:S.fill,shp:S.pat,shpc:S.pc});st.done();return;}
    if(tab===1){paper.dataset.pb=JSON.stringify(G);paper.classList.remove('bd');paper.style.outline='';
      /* nilai untuk ekspor .docx */
      const put=(n,v)=>{const e=$(`[data-s=${n}]`);if(!e)return;if(e.tagName==='SELECT'&&![...e.options].some(o=>o.value===String(v)))e.add(new Option(v,v));e.value=v;};
      put('bsty',G.set==='none'?'':['dotted','dashed','double'].includes(G.style)?G.style:'solid');put('bw',Math.max(1,Math.round(G.w*96/72)));put('bcol',G.color);renderWM();sched();}
    else bl.forEach(b=>{if(tab===0){b.style.border='';b.style.borderImage='';b.style.boxShadow='';b.style.cssText+=';'+bsCss(P)+(P.set==='none'?'':`padding:${padCss(S.pad)};`);}else b.style.background=shade();});
    page.dispatchEvent(new Event('input',{bubbles:true}));},'OK');
  d.querySelector('.dg').classList.add('mst','bsd','tetap');
  if(st){const t=d.querySelector('[data-tb="1"]');t.disabled=true;t.style.opacity=.4;t.title='Batas halaman tidak berlaku untuk gaya';}
  const q=a=>d.querySelector(a),all=a=>d.querySelectorAll(a);
  /* Isian & Pola: dropdown seperti Word */
  const sw=c=>`<i class="shsw" style="background:${c}"></i>`;
  const patBg=p=>`color-mix(in srgb,#000 ${p}%,#fff)`,patName=p=>p===0?'Bersih':p===100?'Solid (100%)':String(p).replace('.',',')+'%';
  /* '' = Otomatis (hitam) */
  const val=k=>k!=='color'?S[k]:cur().auto!==false&&cur().color==='#000000'?'':cur().color;
  const setC=(k,c)=>{if(k!=='color'){S[k]=c;return;}const o=cur();o.color=c||'#000000';o.auto=!c;if(o.set==='none')o.set='box';};
  /* Lebar: angka + contoh garis sesuai gaya terpilih, seperti Word */
  const WL=[[.25,'¼ pt'],[.5,'½ pt'],[.75,'¾ pt'],[1,'1 pt'],[1.5,'1½ pt'],[2.25,'2¼ pt'],[3,'3 pt'],[4.5,'4½ pt'],[6,'6 pt']];
  const wRow=(w,t)=>`<span class="wn">${t}</span><i class="wln" style="${bsCss({...base(),set:'box',style:cur().style,w,sides:'t'})}"></i>`;
  const artRow=a=>a?`<span class="art">${a.repeat(8)}</span>`:'(tidak ada)';
  const paintSh=()=>{const put=(k,h)=>q(`[data-pop=${k}]`).innerHTML=`<span>${h}</span><em>▾</em>`;
    put('fill',S.fill?sw(S.fill):'Tanpa Warna');put('pat',sw(patBg(S.pat))+patName(S.pat));
    put('pc',S.pc?sw(S.pc):'Otomatis');const c=val('color');put('color',c?sw(c):'Otomatis');q('[data-pop=art]').innerHTML=`<span>${artRow(cur().art)}</span><em>▾</em>`;const w=cur().w;q('[data-pop=w]').innerHTML=`${wRow(w,WL.find(x=>x[0]===w)?.[1]||w+' pt')}<em>▾</em>`;q('[data-pop=pc]').disabled=!S.pat;};
  let pop=null;const shut=()=>{if(pop){pop.remove();pop=null;}};
  const openSh=btn=>{const k=btn.dataset.pop,same=pop&&pop.dataset.k===k;shut();if(same)return;
    pop=document.createElement('div');pop.className='shpop';pop.dataset.k=k;
    if(k==='pat')pop.innerHTML=[0,100,5,10,12.5,15,20,25,30,35,37.5,40,45,50,55,60,62.5,65,70,75,80,85,87.5,90,95].map(p=>`<button type="button" class="it${p===S.pat?' on':''}" data-p="${p}">${sw(patBg(p))}${patName(p)}</button>`).join('');
    else if(k==='w'){pop.style.width=btn.offsetWidth+'px';pop.innerHTML=WL.map(([w,t])=>`<button type="button" class="it${w===cur().w?' on':''}" data-w="${w}">${wRow(w,t)}</button>`).join('');}
    else if(k==='art'){pop.style.width=btn.offsetWidth+'px';pop.innerHTML=['',...BART].map(a=>`<button type="button" class="it${a===cur().art?' on':''}" data-art-v="${a}">${artRow(a)}</button>`).join('');}
    else{const theme='ffffff 000000 e7e6e6 44546a 5b9bd5 ed7d31 a5a5a5 ffc000 4472c4 70ad47'.split(' ').map(c=>'#'+c);
      const tint=(c,t)=>'#'+[1,3,5].map(i=>{const v=parseInt(c.substr(i,2),16);return Math.round(t>0?v+(255-v)*t:v*(1+t)).toString(16).padStart(2,'0');}).join('');
      /* gradasi per kolom sama dengan Word: putih menggelap, hitam memudar */
      const L=[.8,.6,.4,-.25,-.5],steps=[[-.05,-.15,-.25,-.35,-.5],[.5,.35,.25,.15,.05],[-.1,-.25,-.5,-.75,-.9]];
      const row=a=>`<div class="pr">${a.map(c=>`<button type="button" data-c="${c}" style="background:${c}" title="${c}" class="${c===val(k)?'on':''}"></button>`).join('')}</div>`;
      const nc=`<button type="button" class="it nc${val(k)?'':' on'}" data-c=""><span class="shsw"></span>Tanpa Warna</button>`;
      pop.innerHTML=`${k==='fill'?'':`<button type="button" class="it${val(k)?'':' on'}" data-c="">${sw('#000')}Otomatis</button>`}<small>Warna Tema</small>${row(theme)}<div class="tn">${[0,1,2,3,4].map(n=>row(theme.map((c,x)=>tint(c,(steps[x]||L)[n])))).join('')}</div><small>Warna Standar</small>${row('#c00000 #ff0000 #ffc000 #ffff00 #92d050 #00b050 #00b0f0 #0070c0 #002060 #7030a0'.split(' '))}${k==='fill'?nc:''}<label class="it more">${XI.colors}Warna lainnya…<input type="color" data-more="${k}" value="${val(k)||'#000000'}" hidden></label>`;}
    d.appendChild(pop);
    const host=d.getBoundingClientRect(),r=btn.getBoundingClientRect(),h=Math.min(pop.scrollHeight+2,k==='pat'||k==='art'?260:320);
    const up=r.bottom+h>host.bottom-4&&r.top-h>host.top;
    pop.style.left=Math.max(4,Math.min(r.left-host.left,host.width-pop.offsetWidth-4))+'px';
    pop.style.top=(up?r.top-host.top-h:r.bottom-host.top)+'px';
    pop.style.maxHeight=(up?h:Math.max(120,host.bottom-r.bottom-4))+'px';
    pop.querySelector('.it.on')?.scrollIntoView({block:'nearest'});};
  const draw=()=>{const o=cur();all('[data-tb]').forEach(b=>b.classList.toggle('on',+b.dataset.tb===tab));all('.bd1').forEach(x=>x.hidden=tab===2);q('.sh').hidden=tab!==2;q('.opsi').hidden=tab===2;q('[data-art]').hidden=tab!==1;q('.bsl').style.height=tab===1?'76px':'';
    all('[data-set]').forEach(b=>b.classList.toggle('on',b.dataset.set===o.set));all('[data-st]').forEach(b=>b.classList.toggle('on',b.dataset.st===o.style));all('[data-sd]').forEach(b=>b.classList.toggle('on',o.set!=='none'&&o.sides.includes(b.dataset.sd)));
    paintSh();
    q('[data-f=to]').innerHTML=tab===1?opt([['all','Seluruh dokumen'],['first','Halaman pertama saja'],['rest','Semua kecuali halaman pertama']],G.to):'<option>Paragraf</option>';
    q('.bsp').classList.toggle('pg',tab===1);q('.bsp .bx').style.cssText=bsCss(o)+(tab===2&&shade()?`;background-color:${shade()}`:'');};
  d.addEventListener('click',ev=>{const t=ev.target.closest('button');if(!t){const l=ev.target.closest('.shpop .more'),i=l&&l.querySelector('input');if(i){if(ev.target!==i){ev.preventDefault();WordColorDlg(i);}return;}if(!ev.target.closest('.shpop'))shut();return;}const k=t.dataset,o=cur();
    if(k.pop){openSh(t);return;}
    if(pop&&k.c!==undefined){setC(pop.dataset.k,k.c);shut();draw();return;}
    if(pop&&k.p!==undefined){S.pat=+k.p;shut();draw();return;}
    if(pop&&k.w!==undefined){o.w=+k.w;if(o.set==='none')o.set='box';shut();draw();return;}
    if(pop&&k.artV!==undefined){o.art=k.artV;if(k.artV&&o.set==='none')o.set='box';shut();draw();return;}
    shut();
    if(k.tb)tab=+k.tb;else if(k.set){o.set=k.set;o.sides='trbl';}else if(k.st){o.style=k.st;o.art='';if(o.set==='none')o.set='box';}
    else if(k.sd){const has=o.set!=='none'&&o.sides.includes(k.sd);o.sides=o.set==='none'?k.sd:has?o.sides.replace(k.sd,''):o.sides+k.sd;o.set=o.sides?'custom':'none';}
    else if(t.classList.contains('opsi')){const pg=tab===1;bsOpsi(pg?G.pt:S.pad,o.set==='none'?'':o.sides,pg,n=>{if(pg){G.pt=n;delete G.gap;}else S.pad=n;draw();});return;}
    else return;draw();});
  d.addEventListener('input',ev=>{const t=ev.target,k=t.dataset.f;if(t.dataset.more){setC(t.dataset.more,t.value);shut();draw();return;}if(!k)return;
    {const o=cur();o[k]=k==='w'?+t.value:t.value;if(k!=='to'&&o.set==='none')o.set='box';}draw();});
  draw();
}
function renderPB(n,G){
  const paper=$('.paper');let L=$('.pbl'),o=null;try{o=JSON.parse(paper.dataset.pb||'null');}catch{}
  if(!o||o.set==='none'){if(L)L.remove();return;}
  if(!L){L=document.createElement('div');L.className='pbl';paper.appendChild(L);}
  const h=dims()[1],css=bsCss(o).replace(/"/g,'&quot;'),g=Object.fromEntries(['t','b','l','r'].map(k=>[k,o.pt?o.pt[k]*96/72:o.gap??32]));
  L.innerHTML=Array.from({length:n},(_,k)=>(o.to==='first'&&k)||(o.to==='rest'&&!k)?'':`<i style="top:${k*(h+G)+g.t}px;left:${g.l}px;right:${g.r}px;height:${h-g.t-g.b}px;${css}"></i>`).join('');
}
/* watermark: satu lapisan per halaman */
let wmN=1,wmG=0;
function renderWM(n=wmN,G=wmG){
  wmN=n;wmG=G;renderPB(n,G);const paper=$('.paper');paper.style.setProperty('--pgT',(dims()[1]+G)+'px');let L=$('.wml');
  if(!paper.classList.contains('wm')){if(L)L.remove();return;}
  if(!L){L=document.createElement('div');L.className='wml';paper.appendChild(L);}
  const h=dims()[1];L.innerHTML=Array.from({length:n},(_,k)=>`<i style="top:${k*(h+G)}px;height:${h}px"></i>`).join('');
}
new MutationObserver(()=>renderWM()).observe($('.paper'),{attributes:true,attributeFilter:['class']});
const STYX=styMod();
/* tandai gaya paragraf/teks di posisi kursor pada galeri Beranda */
const styMark=()=>{const pg=$('.page');if(!pg||!pg.isConnected)return;
  let n=getSelection().anchorNode;const root=pg.closest('.wd');
  if(n&&!pg.contains(n)){if(root.querySelector('.gal [data-a^="style:"].on'))return;n=null;}
  if(n&&n.nodeType!==1)n=n.parentElement;
  let ch=n&&n.closest('span[class^="s-"]'),i=ch?STY.findIndex(x=>x[1]==='i'&&ch.classList.contains(x[2])):-1;
  if(i<0){const b=n&&n.closest('h1,h2,p,li'),k=b?b.tagName.toLowerCase():'p';
    i=STY.findIndex(x=>x[1]===(k==='li'?'p':k)&&x[2]&&b&&b.classList.contains(x[2]));
    if(i<0)i=STY.findIndex(x=>x[1]===(k==='li'?'p':k)&&!x[2]);}
  root.querySelectorAll('.gal [data-a^="style:"]').forEach(b=>b.classList.toggle('on',+b.dataset.a.split(':')[1]===i));};
document.addEventListener('selectionchange',styMark);$('.page').addEventListener('input',styMark);
$('.paper').closest('.wd').addEventListener('click',()=>setTimeout(styMark));setTimeout(styMark);
function renderHF(n,G){
  renderWM(n,G);
  const L=$('.hfl');if(!L||L.contains(document.activeElement))return;
  const[w,h]=dims(),[mt,mr,mb,ml]=cfg.m;let o='';
  const cm=(x,y,bw)=>`<i class="ctb" style="left:${x}px;top:${y}px;border-width:${bw}"></i>`;
  for(let k=0;k<n;k++){
    const v=hfVar(k),b=k*(h+G),bx=`left:${ml}px;width:${Math.max(40,w-ml-mr)}px;`;
    o+=cm(ml-30,b+mt-30,'0 1px 1px 0')+cm(w-mr,b+mt-30,'0 0 1px 1px')+cm(ml-30,b+h-mb,'1px 1px 0 0')+cm(w-mr,b+h-mb,'1px 0 0 1px');
    o+=`<div class="hf" data-t="h" data-v="${v}" data-k="${k}" contenteditable="true" data-ph="${['Header','Header hal. pertama','Header hal. genap'][+v]}" style="${bx}top:${b+(cfg.hfd?cfg.hfd[0]:47)}px;max-height:${Math.max(20,mt-44)}px">${pnHTML(hfGet('h',v),k,n)}</div>`;
    o+=`<div class="hf" data-t="f" data-v="${v}" data-k="${k}" contenteditable="true" data-ph="${['Footer','Footer hal. pertama','Footer hal. genap'][+v]}" style="${bx}top:${b+h-(cfg.hfd?cfg.hfd[1]:47)-18}px;max-height:${Math.max(20,mb-20)}px">${pnHTML(hfGet('f',v),k,n)}</div>`;
  }
  L.innerHTML=o;
}
$('.hfl').addEventListener('input',e=>{
  const el=e.target.closest('.hf');if(!el)return;
  const c=el.cloneNode(true);c.querySelectorAll('.pn,.pt').forEach(x=>x.textContent='#');
  const html=c.innerHTML==='<br>'?'':c.innerHTML;hfPut(el.dataset.t,el.dataset.v,html);
  $('.hfl').querySelectorAll(`.hf[data-t="${el.dataset.t}"][data-v="${el.dataset.v}"]`).forEach(o=>{if(o!==el)o.innerHTML=pnHTML(html,+o.dataset.k,pgCount);});
});
const HFT={blank:'<div><br></div>',title:()=>`<div style="text-align:center">${esc(name.replace(/\.docx$/i,''))}</div>`,three:'<div style="display:flex;justify-content:space-between"><span>[Kiri]</span><span>[Tengah]</span><span>[Kanan]</span></div>'};
const redoHF=()=>renderHF(pgCount,cfg.cols>1?0:PG_GAP);
function setHF(t,v){
  if(!v)return;const html=v==='rm'?'':typeof HFT[v]==='function'?HFT[v]():HFT[v];
  hfPut(t,'',html);if(v==='rm'){if(cfg.hf){delete cfg.hf[t+'1'];delete cfg.hf[t+'2'];}}else if(cfg.hf&&cfg.hf.e)hfPut(t,'2',html);redoHF();
  const el=$(`.hf[data-t="${t}"]`);if(el&&html){el.scrollIntoView({block:'center'});el.focus();}
}
const PNM={bc:['f','center'],br:['f','right'],bl:['f','left'],tr:['h','right'],pc:['f','center',1]};
function pageNum(v){
  if(!v)return;
  const strip=html=>{const d=document.createElement('div');d.innerHTML=html;[...d.children].forEach(c=>{if(c.querySelector('.pn')||c.classList.contains('pn'))c.remove();});return d.innerHTML;};
  if(v==='rm'){hdr=strip(hdr);ftr=strip(ftr);for(const k of ['h1','f1','h2','f2'])if(cfg.hf&&cfg.hf[k])cfg.hf[k]=strip(cfg.hf[k]);}
  else{const[t,al,tot]=PNM[v],pn='<span class="pn" contenteditable="false">#</span>',
    row=`<div style="text-align:${al}">${tot?`Halaman ${pn} dari <span class="pt" contenteditable="false">#</span>`:pn}</div>`;
    hfPut(t,'',strip(hfGet(t,''))+row);if(cfg.hf&&cfg.hf.e)hfPut(t,'2',strip(hfGet(t,'2'))+row);}
  redoHF();
}

/* ===== Desain, Tata Letak, Referensi ===== */
const store={get(k,d){try{const v=localStorage.getItem('wd.'+k);return v===null?d:JSON.parse(v);}catch{return d;}},set(k,v){try{localStorage.setItem('wd.'+k,JSON.stringify(v));}catch{}}};
const D={h:'Calibri Light',b:'Calibri',hc:'#2f5496',lh:1.08,ps:8,fx:''};
const THM={'':['Calibri Light','Calibri','#2f5496',1.08],ion:['Trebuchet MS','Verdana','#c55a11',1.15],facet:['Trebuchet MS','Trebuchet MS','#385723',1.15],retro:['Georgia','Georgia','#7030a0',1.2],serif:['Times New Roman','Times New Roman','#000000',1.15],mono:['Courier New','Courier New','#7f7f7f',1.1]};
const PSP={'':[8,1.08],none:[0,1],compact:[4,1],tight:[6,1.15],open:[10,1.3],relaxed:[8,1.5],double:[8,2]};
const TAC0=['Kasus','Undang-Undang','Otoritas Lain','Aturan','Risalah','Peraturan','Ketentuan Konstitusi','8','9','10','11','12','13','14','15','16'];
const tacList=()=>{const a=store.get('tac',null);return Array.isArray(a)&&a.length===16?a:TAC0.slice();};
const CAPL=['Gambar','Tabel','Persamaan'];
let selObj=null,cstyle=store.get('cs','APA');const src=store.get('src',[]);
let dmenu=null;
const setSel=(n,v)=>{const s=$(`[data-s=${n}]`);if(s){s.value=v;if(s.selectedIndex<0)s.selectedIndex=0;ddSync(n);}};
const roman=n=>{let r='';for(const[v,s]of[[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']])while(n>=v){r+=s;n-=v;}return r;};
const tid=e=>{if(!e.id)e.id=(e.classList.contains('cap')?'cap':'h')+Math.random().toString(36).slice(2,8);return e.id;};
const pageOf=el=>{const r=el.getBoundingClientRect(),p=page.getBoundingClientRect(),k=page.offsetHeight?p.height/page.offsetHeight:1;return Math.max(1,Math.floor((r.top-p.top)/k/(dims()[1]+(cfg.cols>1?0:PG_GAP)))+1);};
const attr=t=>esc(t).replace(/"/g,'&quot;');

/* popup bertab: tinggi isi = tab tertinggi, paling tinggi 66% layar (batasnya dari CSS max-height) */
function samaTab(ov){
  const strip=ov.querySelector('.dg>.db>:is(.mtabs,.fdtabs,.ob-tabs,nav),.dg>.popb>.eqtabs');if(!strip)return;
  const b=strip.parentElement;
  const ukur=()=>{
    const tabs=[...strip.querySelectorAll('button')],on=tabs.find(t=>t.classList.contains('on')||t.getAttribute('aria-selected')==='true')||tabs[0],y=b.scrollTop;
    let h=0;
    b.style.boxSizing='border-box';b.style.flex='none';b.style.maxHeight='none';
    for(const t of tabs){t.click();b.style.height='auto';h=Math.max(h,b.offsetHeight);}
    on.click();
    b.style.flex=b.style.maxHeight='';b.style.height=h+'px';b.scrollTop=y;
  };
  ukur();
  const ulang=()=>{if(ov.isConnected)ukur();else removeEventListener('resize',ulang);};
  addEventListener('resize',ulang);
}
window.WordSamaTab=samaTab;
/* tombol naik-turun pada kotak angka popup Font */
document.addEventListener('click',ev=>{const b=ev.target.closest&&ev.target.closest('[data-fs]');if(!b)return;const e=b.closest('.fsp').querySelector('input'),st=+e.step,min=+e.min;
  e.value=+Math.max(min,e.value===''&&e.dataset.f==='kpt'?8:(+e.value||0)+b.dataset.fs*st).toFixed(2);['input','change'].forEach(t=>e.dispatchEvent(new Event(t,{bubbles:true})));});
function dlg(title,body,ok,okText){
  const d=document.createElement('div');d.className='ov';
  d.innerHTML=`<div class="dg tetap"><h3>${title}</h3><div class="db">${body}</div><div class="dbt"><button class="x">Batal</button><button class="ok">${okText||'OK'}</button></div></div>`;
  $('.wd').appendChild(d);d.querySelector('.x').onclick=()=>d.remove();
  d.querySelector('.ok').onclick=()=>{if(ok(d)!==false)d.remove();};
  queueMicrotask(()=>samaTab(d));return d;
}
/* dialog tanpa tab berpola Ubah Gaya: judul & tombol diam, isi maks. 66% tinggi layar */
function dlgTetap(...a){const d=dlg(...a);d.querySelector('.dg').classList.add('tetap');return d;}

/* ===== tanggal & waktu: format memakai pola field Word, agar sama di layar dan di .docx ===== */
const DT_NAMA={id:[['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'],['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember']],
  en:[['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'],['January','February','March','April','May','June','July','August','September','October','November','December']]};
const DT_FMT={
  id:['dd/MM/yyyy','dddd, dd MMMM yyyy','d MMMM yyyy','dd/MM/yy','yyyy-MM-dd','d-MMM-yy','dd.MM.yyyy','d MMM yy','d/M/yyyy','MMMM yy','MMM-yy','dd/MM/yyyy HH:mm','dd/MM/yyyy HH:mm:ss','h:mm am/pm','h:mm:ss am/pm','HH:mm','HH:mm:ss'],
  en:['M/d/yyyy','dddd, MMMM d, yyyy','MMMM d, yyyy','M/d/yy','yyyy-MM-dd','d-MMM-yy','M.d.yyyy','MMM. d, yy','d MMMM yyyy','MMMM yy','MMM-yy','M/d/yyyy h:mm am/pm','M/d/yyyy h:mm:ss am/pm','h:mm am/pm','h:mm:ss am/pm','HH:mm','HH:mm:ss']};
function dtText(fmt,lang,full,now){
  const t=now||new Date(),[hari,bln]=DT_NAMA[lang]||DT_NAMA.id,p=n=>String(n).padStart(2,'0'),D=t.getDate(),M=t.getMonth(),Y=t.getFullYear(),H=t.getHours();
  const v={dddd:hari[t.getDay()],ddd:hari[t.getDay()].slice(0,3),dd:p(D),d:D,MMMM:bln[M],MMM:bln[M].slice(0,3),MM:p(M+1),M:M+1,yyyy:Y,yy:p(Y%100),HH:p(H),H,hh:p(H%12||12),h:H%12||12,mm:p(t.getMinutes()),m:t.getMinutes(),ss:p(t.getSeconds()),s:t.getSeconds(),'am/pm':H<12?'AM':'PM'};
  const out=fmt.replace(/am\/pm|dddd|ddd|dd|d|MMMM|MMM|MM|M|yyyy|yy|HH|H|hh|h|mm|m|ss|s/gi,k=>v[k]??v[k.toLowerCase()]??k);
  return full?out.replace(/[!-~]/g,c=>String.fromCharCode(c.charCodeAt(0)+0xFEE0)).replace(/ /g,'\u3000'):out;
}
window.WordDt=dtText;
/* tanggal "perbarui otomatis" diisi ulang dengan waktu sekarang */
function dtRefresh(el){el.querySelectorAll('.dt[data-fmt]').forEach(x=>{const t=dtText(x.dataset.fmt,x.dataset.lang,x.dataset.full==='1');if(x.textContent!==t)x.textContent=t;});}

/* Desain */
function applyDesign(d){
  /* memilih kumpulan gaya memakai spasinya sendiri; menu Spasi Paragraf menimpanya */
  if('ss' in d&&!('ps' in d)){const b=SSB[d.ss]||SSB[0];d={...d,ps:b[0],lh:b[1]};D.psu=false;}
  else if('ps' in d)D.psu=!('ss' in d||'h' in d);
  $('.wd').classList.toggle('psu',!!D.psu);
  Object.assign(D,d);const w=$('.wd');
  w.style.setProperty('--hf',`"${D.h}",Carlito,sans-serif`);w.style.setProperty('--bf',`"${D.b}",Carlito,"Segoe UI",sans-serif`);
  page.style.setProperty('--hc',D.hc);page.style.setProperty('--lh',D.lh);page.style.setProperty('--ps',D.ps+'pt');
  const ss=SSETS[D.ss]?+D.ss:0;D.sset=ss?SSETS[ss]:null;
  SSETS.forEach((_,i)=>page.classList.toggle('ss'+i,i===ss&&i>0));$$('.ssc').forEach(c=>c.classList.toggle('on',c.dataset.a==='ss:'+ss));
  [['hc',D.hc],['a2',D.clr?D.clr[5]:'#ed7d31'],['a6',D.clr?D.clr[9]:'#70ad47'],['lh',D.lh],['ps',D.ps+'pt'],['efx',EFX[D.efx]||'none']].forEach(([k,v])=>{w.style.setProperty('--'+k,v);if(k==='a2'||k==='a6')page.style.setProperty('--'+k,v);});page.style.setProperty('--hl',D.clr?D.clr[10]:'#0563c1');page.style.setProperty('--efx',EFX[D.efx]||'none');
  page.classList.toggle('efx',!!+D.efx);page.classList.toggle('fx1',D.fx==='fx1');page.classList.toggle('fx2',D.fx==='fx2');
  setSel('hcol',D.hc);setSel('fpair',D.h+'|'+D.b);setSel('fx',D.fx);
  const pk=Object.keys(PSP).find(k=>PSP[k][0]===+D.ps&&PSP[k][1]===+D.lh);setSel('pspace',pk===undefined?'':pk);
}
function border(){
  const s=$('[data-s=bsty]').value,w=+$('[data-s=bw]').value,c=$('[data-s=bcol]').value;
  paper.classList.toggle('bd',!!s);paper.style.outline=s?`${s==='double'&&w<3?3:w}px ${s} ${c}`:'';
}

/* Tata letak */
function curBlock(){
  const s=getSelection();let n=s.anchorNode;if(!n||!page.contains(n))return null;
  n=n.nodeType===3?n.parentElement:n;const e=n.closest('p,h1,h2,h3,li,blockquote');return e&&page.contains(e)?e:null;
}
function syncNums(){
  const n=curBlock();if(!n)return;const c=getComputedStyle(n);
  const m={indl:c.marginLeft,indr:c.marginRight,spb:c.marginTop,spa:c.marginBottom};
  for(const k in m){const i=$(`[data-s=${k}]`);if(i&&document.activeElement!==i)i.value=(k[0]==='i'?+(parseFloat(m[k])/37.795).toFixed(1):Math.round(parseFloat(m[k])*.75))+' '+i.dataset.u;}
}
function pick(t,force){if(selObj)selObj.classList.remove('sel');selObj=t;if(t)t.classList.add('sel');
  /* objek terpilih: sembunyikan kursor teks; di dalam sel tabel kursor tetap tampil */
  page.style.caretColor=t&&!(t.tagName==='TABLE'&&t.contains(getSelection().anchorNode))?'transparent':'';
  /* pindahkan seleksi ke objek, supaya tombol Hapus di keyboard menghapus objek itu */
  if(t&&t.tagName!=='TABLE'&&page.contains(t)&&page.isContentEditable){page.focus({preventScroll:true});const r=document.createRange();r.selectNode(t);const g=getSelection();g.removeAllRanges();g.addRange(r);}
  if(!$('.sp').hidden)drawSP();ctxSync(force);}
const need=()=>selObj||(toast('Pilih gambar atau tabel terlebih dahulu'),null);
const objs=()=>[...page.querySelectorAll('img,table,hr')].filter(o=>!o.closest('.pgap'));
function drawSP(){
  const c={IMG:0,TABLE:0,HR:0},nm={IMG:'Gambar',TABLE:'Tabel',HR:'Garis'};
  $('.sp').innerHTML='<b>Panel Seleksi</b>'+(objs().map((o,i)=>`<div class="spi${o===selObj?' on':''}" data-i="${i}"><span>${nm[o.tagName]} ${++c[o.tagName]}</span><button data-v="${i}" title="Tampilkan/sembunyikan">${o.style.visibility==='hidden'?XI.eyeoff:XI.eye}</button></div>`).join('')||'<div><i>Tidak ada objek</i></div>');
}
function selpane(){const p=$('.sp');p.hidden=!p.hidden;if(!p.hidden)drawSP();}
function z(d){const o=need();if(!o)return;if(o.tagName==='IMG'&&(o.dataset.wrap||'in')==='in'&&!o.style.float&&o.style.position!=='absolute')return toast('Tidak tersedia untuk Sebaris dengan Teks');if(o.style.position!=='absolute')o.style.position='relative';let v=Math.max(0,(+o.style.zIndex||0)+d);if(o.dataset.wrap==='behind')v=Math.min(-1,(+o.style.zIndex||-1)+d);else if(o.dataset.wrap==='front')v=Math.max(1,v);o.style.zIndex=v;toast('Urutan tumpukan: '+v);}
$('.sp').addEventListener('click',e=>{
  const os=objs(),b=e.target.closest('button[data-v]');
  if(b){const o=os[+b.dataset.v];o.style.visibility=o.style.visibility==='hidden'?'':'hidden';drawSP();return;}
  const r=e.target.closest('.spi');if(r){const o=os[+r.dataset.i];pick(o);o.scrollIntoView({block:'center'});}
});
page.addEventListener('click',e=>{
  const a=e.target.closest('a[href^="#"]');
  if(a){e.preventDefault();const t=page.querySelector('#'+CSS.escape(a.getAttribute('href').slice(1)));if(t)t.scrollIntoView({block:'center'});return;}
  const o=e.target.closest('img,table,hr');pick(o&&page.contains(o)?o:null);
});

/* Daftar isi, catatan, keterangan, indeks */
const TOC0={title:'Daftar Isi',nums:true,right:true,leader:'dotted',link:true,fmt:'',map:{1:1,2:2,3:3},st:{}};
const TOCF={'':['',''],klasik:['text-transform:uppercase','font-weight:700'],khas:['color:#1f4e79','font-weight:700'],mewah:['font-variant:small-caps','font-style:italic'],modern:['color:#2e74b5','font-weight:700'],formal:['font-family:Times New Roman,serif','text-transform:uppercase'],sederhana:['','']};
const tocLine=(o,lv,text,no,href)=>{const x=o.st[lv]||{},[all,top]=TOCF[o.fmt]||TOCF[''];
  const css=`margin:0 0 5pt ${(lv-1)*20}px;${all};${lv===1?top:''};${x.size?`font-size:${x.size}pt;`:''}${x.b?'font-weight:700;':''}${x.i?'font-style:italic;':''}${x.color?`color:${x.color};`:''}`;
  const t=href&&o.link?`<a href="${href}">${text}</a>`:text;
  if(!o.nums)return `<p style="${css}">${t}</p>`;
  if(!o.right)return `<p style="${css}">${t} ${no}</p>`;
  return `<p class="tl" style="${css}">${t}<i style="border-bottom:${o.leader==='none'?'0':'1px '+o.leader}"></i><span style="float:right">${no}</span></p>`;};
const tocHTML=(o=TOC0)=>{const rows=[...page.querySelectorAll('h1,h2,h3,h4,h5,h6')].map(h=>[h,+o.map[h.tagName[1]]]).filter(x=>x[1]);
  return `<p><b>${o.title}</b></p>`+(rows.length?rows.map(([h,l])=>tocLine(o,l,esc(h.textContent),pageOf(h),'#'+tid(h))).join(''):'<p><i>Belum ada judul</i></p>');};
const tocOpt=t=>{try{return {...TOC0,...JSON.parse(t.dataset.o)};}catch(e){return TOC0;}};
function tocPut(o,manual){
  const body=manual?`<p><b>${o.title}</b></p>`+[1,2,3].map(l=>tocLine(o,l,`Ketik judul bab (tingkat ${l})`,l)).join(''):tocHTML(o);
  const old=!manual&&page.querySelector('.toc:not([data-manual])');
  if(old){old.dataset.o=JSON.stringify(o);old.innerHTML=body;page.dispatchEvent(new Event('input',{bubbles:true}));return;}
  focus();exec('insertHTML',`<div class="toc"${manual?' data-manual="1"':''} data-o="${attr(JSON.stringify(o))}">${body}</div><p><br></p>`);
}
/* format nomor keterangan (Penomoran…); Gandakan bait = angka lebar penuh */
const capSeri=(t,n)=>t[n-1]||String(n);
const capHan=(n,d,u)=>n>99?String(n):n<10?d[n]:(n<20?'':d[n/10|0])+u+(n%10?d[n%10]:'');
const CAPF=[['1','1, 2, 3, …',n=>String(n)],['fw','Gandakan bait …',n=>String(n).replace(/\d/g,c=>String.fromCharCode(c.charCodeAt(0)+0xFEE0))],
  ['a','a, b, c, …',n=>huruf(n,97)],['A','A, B, C, …',n=>huruf(n,65)],['i','i, ii, iii, …',n=>capRom(n)],['I','I, II, III, …',n=>capRom(n).toUpperCase()],
  ['lt','壹, 貳, 參 …',n=>capHan(n,'零壹貳參肆伍陸柒捌玖','拾')],['ht','一, 二, 三 (繁)…',n=>capHan(n,'〇一二三四五六七八九','十')],['hs','一, 二, 三 (简)…',n=>capHan(n,'〇一二三四五六七八九','十')],
  ['ls','壹, 贰, 叁 …',n=>capHan(n,'零壹贰叁肆伍陆柒捌玖','拾')],['tg','甲, 乙, 丙 …',n=>capSeri('甲乙丙丁戊己庚辛壬癸',n)],['dz','子, 丑, 寅 …',n=>capSeri('子丑寅卯辰巳午未申酉戌亥',n)]];
const huruf=(n,a)=>String.fromCharCode(a+(n-1)%26).repeat(Math.ceil(n/26));
const capRom=n=>{let r='';for(const[v,c]of[[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']])while(n>=v){r+=c;n-=v;}return r;};
/* nomor semua keterangan; el = daftar judul & keterangan berurutan */
function capNomor(el){
  const h=[0,0,0,0,0,0,0],c={},out=[];
  el.forEach(p=>{
    if(!p.classList.contains('cap')){const l=+p.tagName[1];h[l]++;h.fill(0,l+1);return;}
    const{l,f,ch,sep,x}=p.dataset,bab=ch?h[+ch]:0,k=c[l]&&c[l].bab===bab?c[l]:(c[l]={bab,n:0});
    const no=(bab?bab+(sep||'-'):'')+(CAPF.find(y=>y[0]===f)||CAPF[0])[2](++k.n);
    out.push([p,x?no:l+' '+no]);
  });
  return out;
}
const capEls=()=>[...page.querySelectorAll('h1,h2,h3,h4,h5,h6,p.cap')];
function renum(){
  capNomor(capEls()).forEach(([p,t])=>{tid(p);const b=p.querySelector('b');if(b&&b.textContent!==t)b.textContent=t;});
  xrUpd();
}
/* Tabel Gambar */
const TOF0={label:'Gambar',nums:true,right:true,leader:'dotted',link:true,fmt:'',incl:true,pakai:false,gaya:'ens'};
const TOFF={'':'',klasik:'text-transform:uppercase',khas:'font-weight:700;font-style:italic',tengah:'text-align:center;justify-content:center',formal:'font-variant:small-caps',sederhana:'font-family:Arial,sans-serif'};
/* pilihan "Gaya" di Opsi: teks catatan akhir, catatan kaki, atau Normal */
const TOFG={ens:['Teks Catatan Akhir','.ens p.fnote'],fns:['Teks Catatan Kaki','.fns p.fnote'],normal:['Normal','p:not([class])']};
const tofOpt=t=>{let o={};try{o=JSON.parse(t.dataset.o)||{};}catch(e){}return{...TOF0,label:t.dataset.l??TOF0.label,...o};};
const tofLine=(o,text,no,href)=>{
  const t=href&&o.link?`<a href="${href}">${text}</a>`:text,css=TOFF[o.fmt]||'';
  if(!o.nums)return `<p class="s-tof" style="${css}">${t}</p>`;
  if(!o.right)return `<p class="s-tof" style="${css}">${t} ${no}</p>`;
  return `<p class="s-tof tl" style="${css}">${t}<i style="border-bottom:${o.leader==='none'?'0':'1px '+o.leader}"></i><span>${no}</span></p>`;};
const tofHTML=o=>{
  const g=TOFG[o.gaya]||TOFG.ens;
  const els=[...page.querySelectorAll(o.pakai?g[1]:'p.cap')].filter(p=>!p.closest('.tof,.toc')&&p.textContent.trim()&&(o.pakai||p.dataset.l===o.label));
  return els.map(p=>{let t=p.textContent;
    if(!o.pakai&&!o.incl){const b=p.querySelector('b');if(b)t=t.replace(b.textContent,'').replace(/^[\s:.\-–—]+/,'')||t;}
    return tofLine(o,esc(t),pageOf(p),'#'+tid(p));}).join('')||'<p class="s-tof"><i>Tidak ada entri tabel gambar.</i></p>';};
/* Indeks: entri = span.xe (data-xe entri utama, data-sub, data-yomi/ysub = kolom Judul, dipakai untuk urutan, data-xref, data-range, data-b, data-i) */
const IDX0={type:'indent',cols:2,lang:'en-US',right:false,leader:'dotted',fmt:''};
const IDXLANG=[['zh-CN','Mandarin (Tiongkok)'],['zh-TW','Mandarin (Taiwan)'],['en-US','Inggris (Amerika Serikat)'],['id','Indonesia']];
/* Format: judul huruf tiap kelompok ('' = tanpa judul) */
const IDXFMT=[['','Dari templat',''],['klasik','Klasik','font-weight:700'],['khas','Khas','font-weight:700;text-align:center;border:2px double currentColor'],
  ['modern','Modern','font-weight:700;border-top:2px solid currentColor'],['butir','Berbutir','font-weight:700'],['formal','Formal','font-weight:700;text-align:center'],['sederhana','Sederhana','']];
const idxOpt=t=>{try{return{...IDX0,...JSON.parse(t.dataset.o)};}catch(e){return{...IDX0};}};
const idxNode=(map,k,y)=>{if(!map.has(k))map.set(k,{y:'',hal:new Map(),lihat:new Set(),sub:new Map()});const n=map.get(k);if(y)n.y=y;return n;};
const idxData=()=>{
  const m=new Map();
  page.querySelectorAll('.xe').forEach(x=>{
    const d=x.dataset;let n=idxNode(m,d.xe,d.yomi);if(d.sub)n=idxNode(n.sub,d.sub,d.ysub);
    if(d.xref){n.lihat.add(d.xref);return;}
    let a=pageOf(x),z=a;const bm=d.range&&page.querySelector('#'+CSS.escape(d.range));
    if(bm){const q=pageOf(bm);z=Math.max(a,q);a=Math.min(a,q);}
    const k=a===z?String(a):a+'–'+z,f=n.hal.get(k)||{a};if(d.b)f.b=1;if(d.i)f.i=1;n.hal.set(k,f);
  });
  return m;
};
/* contoh untuk Pratinjau Cetak */
const idxContoh=()=>{
  const m=new Map(),isi=(n,h)=>n.hal.set(String(h),{a:h});
  isi(idxNode(m,'Aristoteles'),2);idxNode(m,'Sabuk asteroid').lihat.add('Lihat Jupiter');
  const s=idxNode(m,'Atmosfer').sub,e=idxNode(s,'Bumi').sub;
  [['eksosfer',4],['ionosfer',3],['mesosfer',4],['stratosfer',4],['termosfer',4],['troposfer',4]].forEach(([k,h])=>isi(idxNode(e,k),h));
  isi(idxNode(idxNode(m,'Jupiter').sub,'atmosfer'),5);
  return m;
};
/* kanan: posisi tab rata kanan (cm) untuk ekspor .docx */
const idxRender=(o,m,kanan)=>{
  const custom=STYX.classes(),head=(IDXFMT.find(f=>f[0]===o.fmt)||IDXFMT[0])[2];
  const urut=map=>[...map].sort((a,b)=>(a[1].y||a[0]).localeCompare(b[1].y||b[0],o.lang));
  const halaman=n=>[...n.hal].sort((a,b)=>a[1].a-b[1].a).map(([t,f])=>{if(f.i)t=`<i>${t}</i>`;return f.b?`<b>${t}</b>`:t;}).join(', ');
  const lihat=n=>[...n.lihat].map(t=>{const x=/^(Lihat juga|Lihat)\s+(.*)$/i.exec(t);return x?`<i>${esc(x[1])}</i> ${esc(x[2])}`:esc(t);}).join('; ');
  const teks=(k,n)=>esc(k)+(n.hal.size&&!o.right?', '+halaman(n):'')+(n.lihat.size?'. '+lihat(n):'');
  const par=(lv,isi,hal)=>{
    const c='s-idx'+(lv+1),tl=o.right&&hal,
      ind=custom[c]?'':`margin:0 0 0 ${(lv+1)*.39}cm;text-indent:-.39cm`,
      code={dotted:1,dashed:2,solid:3}[o.leader]||0;
    return `<p class="${c}${tl?' tl':''}" style="${ind}"${tl&&kanan?` data-tabs="${kanan},right,${code}"`:''}>${tl?`<span>${isi}</span><i class="wtab" style="border-bottom:${o.leader==='none'?'0':'1px '+o.leader}"></i><span>${hal}</span>`:isi}</p>`;};
  const pohon=(k,n,lv)=>par(lv,teks(k,n),halaman(n))+urut(n.sub).map(([sk,sn])=>pohon(sk,sn,Math.min(lv+1,8))).join('');
  /* Run-in: subentri disambung sebaris dengan entri utama */
  const sebaris=(k,n)=>{const t=(k2,n2)=>esc(k2)+(n2.hal.size?', '+halaman(n2):'')+(n2.lihat.size?'. '+lihat(n2):'')+(n2.sub.size?': '+urut(n2.sub).map(([a,b])=>t(a,b)).join('; '):'');return par(0,t(k,n),'');};
  let L='',h='';
  urut(m).forEach(([k,n])=>{const l=(n.y||k)[0].toUpperCase();
    if(l!==L){L=l;if(o.fmt&&o.fmt!=='sederhana')h+=`<p class="ih" style="break-after:avoid;margin:8pt 0 2pt;${head}">${o.fmt==='butir'?'• ':''}${esc(l)}</p>`;}
    h+=o.type==='run'?sebaris(k,n):pohon(k,n,0);});
  return h;
};
/* lebar satu kolom dalam cm */
const idxLebar=cols=>{const c=getComputedStyle(page),w=page.clientWidth-parseFloat(c.paddingLeft)-parseFloat(c.paddingRight);return +(((w-36*(cols-1))/cols)*2.54/96).toFixed(2);};
const idxHTML=(o=IDX0)=>idxRender(o,idxData(),idxLebar(o.cols))||'<p><i>Belum ada entri yang ditandai</i></p>';
const idxPasang=(x,o)=>{x.dataset.o=JSON.stringify(o);x.style.columnCount=o.cols;x.innerHTML=idxHTML(o);};
const TOA0={cat:'',passim:true,keep:true,leader:'dotted',fmt:''};
/* Format: gaya judul kategori */
const TOAFMT=[['','Dari templat',''],['klasik','Klasik','text-transform:uppercase'],['khas','Khas','font-variant:small-caps;border-bottom:1px solid currentColor'],
  ['formal','Formal','text-transform:uppercase;text-align:center'],['sederhana','Sederhana','font-weight:400;text-decoration:underline']];
const toaOpt=t=>{try{return{...TOA0,...JSON.parse(t.dataset.o)};}catch(e){return{...TOA0};}};
/* kategori -> kutipan panjang -> {halaman, format asli} */
const toaData=()=>{
  const m=new Map();
  page.querySelectorAll('.ta').forEach(x=>{const d=x.dataset;if(!m.has(d.cat))m.set(d.cat,new Map());const g=m.get(d.cat);
    if(!g.has(d.ta))g.set(d.ta,{hal:new Set(),html:d.html||''});const n=g.get(d.ta);n.hal.add(pageOf(x));if(d.html)n.html=d.html;});
  return m;
};
/* format asli hanya boleh berisi tag huruf tanpa atribut */
const toaAman=h=>esc(h).replace(/&lt;(\/?)(b|i|u|sup|sub)&gt;/g,'<$1$2>').replace(/&amp;(amp|lt|gt);/g,'&$1;');
const toaContoh=cat=>new Map([[cat,new Map([['Baldwin v. Alberti,\n58 Wn. 2d 243 (1961)',{hal:new Set([5,6]),html:'<i>Baldwin v. Alberti</i>,\n58 Wn. 2d 243 (1961)'}],
  ['Dravo Corp. v. Metro. Seattle,\n79 Wn. 2d 214 (1971)',{hal:new Set([2,3,5,7,9]),html:'<i>Dravo Corp. v. Metro. Seattle</i>,\n79 Wn. 2d 214 (1971)'}]])]]);
const toaRender=(o,m,kanan)=>{
  const custom=STYX.classes(),head=(TOAFMT.find(f=>f[0]===o.fmt)||TOAFMT[0])[2],code={dotted:1,dashed:2,solid:3}[o.leader]||0;
  const urutan=[...new Set([...tacList(),...m.keys()])].filter(c=>m.has(c)&&(!o.cat||c===o.cat));
  return urutan.map(c=>`<p class="s-toah" style="break-after:avoid;${head}">${esc(c)}</p>`+[...m.get(c)].sort((a,b)=>a[0].localeCompare(b[0],'id')).map(([t,n])=>{
    const isi=(o.keep&&n.html?toaAman(n.html):esc(t)).replace(/\n/g,'<br>'),hal=o.passim&&n.hal.size>=5?'passim':[...n.hal].sort((a,b)=>a-b).join(', ');
    return `<p class="s-toa tl" style="${custom['s-toa']?'':'margin:0 0 6pt .5cm;text-indent:-.5cm'}"${kanan?` data-tabs="${kanan},right,${code}"`:''}><span>${isi}</span><i class="wtab" style="border-bottom:${o.leader==='none'?'0':'1px '+o.leader}"></i><span>${hal}</span></p>`;}).join('')).join('');
};
const toaHTML=(o=TOA0)=>toaRender(o,toaData(),idxLebar(1))||'<p><i>Belum ada kutipan yang ditandai</i></p>';
const toaPasang=(x,o)=>{x.dataset.o=JSON.stringify(o);x.innerHTML=toaHTML(o);};
function updAll(){
  renum();
  page.querySelectorAll('.toc:not([data-manual])').forEach(t=>t.innerHTML=tocHTML(tocOpt(t)));
  page.querySelectorAll('.tof').forEach(t=>t.innerHTML=tofHTML(tofOpt(t)));
  page.querySelectorAll('.idx').forEach(t=>idxPasang(t,idxOpt(t)));
  page.querySelectorAll('.toa').forEach(t=>toaPasang(t,toaOpt(t)));
  refreshCites();toast('Tabel diperbarui');
}
function note(k){
  const back=holdCiteSel(),judul=k==='fn'?'Catatan Kaki':'Catatan Akhir';
  const d=dlgTetap('Sisipkan '+judul,`<label class="ntl">Teks ${judul.toLowerCase()}:<textarea class="nt" rows="4"></textarea></label>`,x=>{
    const t=x.querySelector('.nt').value.trim();if(!t){toast('Isi teks catatan');return false;}
    x.remove();back();noteSisip(k,t);page.dispatchEvent(new Event('input',{bubbles:true}));return false;
  },'Sisipkan');
  d.querySelector('.nt').focus();
}
function noteSisip(k,t){
  const n=page.querySelectorAll('sup.'+k).length+1,lab=k==='fn'?n:roman(n);
  /* disisipkan lewat Range: insertHTML mengubah <sup class> menjadi <span> biasa */
  const g=getSelection(),r=g.rangeCount&&page.contains(g.anchorNode)?g.getRangeAt(0):null,sp=document.createElement('sup');sp.className=k;sp.textContent=lab;
  if(r){r.collapse(false);r.insertNode(sp);r.setStartAfter(sp);r.collapse(true);g.removeAllRanges();g.addRange(r);}else page.appendChild(sp);
  let box=page.querySelector('.'+k+'s');
  if(!box){box=document.createElement('div');box.className=k+'s';box.innerHTML='<hr>'+(k==='en'?'<p class="fnote"><b>Catatan Akhir</b></p>':'');
    const en=page.querySelector('.ens');if(k==='fn'&&en)en.before(box);else page.appendChild(box);}
  box.insertAdjacentHTML('beforeend',`<p class="fnote"><sup>${lab}</sup> ${esc(t)}</p>`);
}
const TOCIC=(()=>{const V=b=>`<svg viewBox="0 0 16 16" width="18" height="18" fill="none">${b}</svg>`,
  p=(d,c='#737373',w=1,f='none')=>`<path d="${d}" fill="${f}" stroke="${c}" stroke-width="${w}"/>`,
  doc=c=>p('M2.5 1.5h8l3 3v10h-11z',c,1,'#fff')+p('M10.5 1.5v3h3',c),
  head=c=>p('M4.5 4h4',c,2),ln=c=>p('M4.5 7h4M4.5 9.5h3M4.5 12h4M10 7h1M10 9.5h1M10 12h1',c);
  return{
    more:V(p('M1.5 1.5h12v11h-12z')+p('M3 3.500h9M4 5v6M6.500 5v6','#aaa',1.5)+`<circle cx="11" cy="11" r="4.300" fill="#fff" stroke="#4479b4"/>`+p('M6.700 11h8.600M11 6.700q-4 4.300 0 8.600q4-4.300 0-8.600','#4479b4',.8)+p('M5.500 11.500q1 3 6-.500M9 10.500l3-.200-.500 3','#e8622c',1.3)),
    custom:V(doc('#737373')+head('#4479b4')+ln('#4479b4')),
    del:V(doc('#737373')+head('#4479b4')+ln('#4479b4')+p('M8 8h8v8H8z','none',0,'#fff')+p('M9 9l6 6M15 9l-6 6','#d65532',2)),
    save:V(doc('#aaa')+head('#aaa')+ln('#aaa')+p('M7.500 7.500h7.500l.500.500v7.500h-8z','#aaa',1,'#aaa')+p('M9.500 8h4v3h-4zM9.500 13h4v2.500h-4z','none',0,'#fff'))
  };})();
function tocmenu(){
  const pv=(t,n)=>`<span class="tpv"><em>${t}</em>${[1,2,3].map(l=>`<span style="padding-left:${(l-1)*10}px">${n?`Ketik judul bab (tingkat ${l})`:'Judul '+l}<i></i>${n?l:1}</span>`).join('')}</span>`;
  openWP(curAnchor,`<div class="pl">Bawaan</div>`+[['a1','Tabel Otomatis 1','Isi'],['a2','Tabel Otomatis 2','Daftar Isi'],['man','Tabel Manual','Daftar Isi',1]].map(([k,n,t,m])=>`<button type="button" class="g" data-t="${k}"><b>${n}</b>${pv(t,m)}</button>`).join('')+
    '<hr>'+[['more','Daftar Isi Lainnya dari Office.com <s>▸</s>'],['custom','Daftar Isi Kustom…'],['del','Hapus Daftar Isi'],['save','Simpan Pilihan ke Galeri Daftar Isi…']].map(([k,n])=>`<button type="button" class="c" data-t="${k}"${k==='save'?' disabled':''}><i>${TOCIC[k]}</i>${n}</button>`).join(''),e=>{
    const b=e.target.closest('[data-t]');if(!b||b.disabled)return;const k=b.dataset.t;
    if(k==='more'){if(!b.querySelector('u'))b.insertAdjacentHTML('beforeend','<u>Tidak ada konten online</u>');return;}
    closeWP();
    if(k==='custom')return tocDlg();
    if(k==='del'){const t=page.querySelectorAll('.toc');if(!t.length)return toast('Belum ada daftar isi');t.forEach(x=>x.remove());return page.dispatchEvent(new Event('input',{bubbles:true}));}
    tocPut({...TOC0,title:k==='a1'?'Isi':'Daftar Isi'},k==='man');
  });
  const w=$('.wd .wpop');if(w)w.classList.add('tcm');
}
function tocDlg(){
  const cur=page.querySelector('.toc:not([data-manual])'),o=JSON.parse(JSON.stringify(cur?tocOpt(cur):TOC0));
  const ck=(k,t,v)=>`<label class="ck"><input type="checkbox" class="${k}"${v?' checked':''}>${t}</label>`,opt=(l,v)=>l.map(([a,t])=>`<option value="${a}"${a===v?' selected':''}>${t}</option>`).join('');
  const d=dlg('Daftar Isi',`<div class="tcd"><div class="tctabs">${['Indeks','Daftar Isi','Tabel Gambar','Daftar Kutipan'].map((t,i)=>`<button type="button"${i===1?' class="on"':''}>${t}</button>`).join('')}</div>
<div class="two"><div>Pratinjau Cetak<div class="box pc"></div>${ck('nums','Tampilkan nomor halaman',o.nums)}${ck('right','Ratakan kanan nomor halaman',o.right)}
<label class="ln">Pengisi tab:<select class="leader">${opt([['none','(tidak ada)'],['dotted','.......'],['dashed','-------'],['solid','_______']],o.leader)}</select></label></div>
<div>Pratinjau Web<div class="box wb"></div>${ck('link','Gunakan hyperlink, bukan nomor halaman',o.link)}</div></div>
<b>Umum</b><label class="ln">Format:<select class="fmt">${opt([['','Dari templat'],['klasik','Klasik'],['khas','Khas'],['mewah','Mewah'],['modern','Modern'],['formal','Formal'],['sederhana','Sederhana']],o.fmt)}</select></label>
<label class="ln">Tampilkan tingkat:<input type="number" class="lv" min="1" max="9" value="${Math.max(1,...Object.values(o.map).map(Number))}"></label>
<div class="bt"><button type="button" class="op">Opsi…</button><button type="button" class="md">Ubah…</button></div></div>`,()=>{read();tocPut(o);});
  const q=x=>d.querySelector(x),read=()=>{['nums','right','link'].forEach(k=>o[k]=q('.'+k).checked);o.leader=q('.leader').value;o.fmt=q('.fmt').value;};
  const draw=()=>{read();const n=Object.values(o.map).map(Number),max=Math.max(1,...n),l=Array.from({length:Math.min(max,9)},(_,i)=>i+1);
    q('.pc').innerHTML=l.map(i=>tocLine({...o,link:false},i,'Judul '+i,i*2-1)).join('');
    q('.wb').innerHTML=l.map(i=>`<p style="margin:0 0 8px ${(i-1)*18}px;color:#0563c1;text-decoration:underline">Judul ${i}</p>`).join('');};
  q('.tcd').addEventListener('change',e=>{if(e.target.classList.contains('lv')){const n=Math.min(9,Math.max(1,+e.target.value||3));e.target.value=n;o.map={};for(let i=1;i<=Math.min(n,6);i++)o.map[i]=i;}draw();});
  q('.op').onclick=()=>tocOptDlg(o,()=>{q('.lv').value=Math.max(1,...Object.values(o.map).map(Number));draw();});
  q('.md').onclick=()=>tocStyleDlg(o,draw);draw();tabRef(d,1);
}
function tocOptDlg(o,done){
  const rows=m=>[1,2,3,4,5,6].map(i=>`<div class="ln gy"><span>${m[i]?'✓':''}</span>Judul ${i}<input type="number" min="1" max="9" data-h="${i}" value="${m[i]||''}"></div>`).join('');
  const d=dlg('Opsi Daftar Isi',`<div class="tcd">Susun daftar isi dari:<label class="ck"><input type="checkbox" checked disabled>Gaya</label><div class="ln"><b>Gaya tersedia</b><b>Tingkat:</b></div><div class="rw">${rows(o.map)}</div>
<label class="ck"><input type="checkbox" checked disabled>Tingkat kerangka</label><label class="ck"><input type="checkbox" disabled>Bidang entri tabel</label></div>`,x=>{
    const m={};x.querySelectorAll('[data-h]').forEach(i=>{const v=parseInt(i.value);if(v>=1&&v<=9)m[i.dataset.h]=v;});
    if(!Object.keys(m).length){toast('Isi minimal satu tingkat');return false;}o.map=m;done();});
  const r=document.createElement('button');r.textContent='Reset';r.style.marginRight='auto';d.querySelector('.dbt').prepend(r);
  r.onclick=()=>d.querySelector('.rw').innerHTML=rows(TOC0.map);
}
function tocStyleDlg(o,done){
  const st=JSON.parse(JSON.stringify(o.st));let n=1;
  const d=dlg('Gaya',`<div class="tcd">Pilih gaya untuk entri indeks atau tabel Anda<select class="ls" size="7">${[1,2,3,4,5,6,7,8,9].map(i=>`<option value="${i}"${i===1?' selected':''}>¶ TOC ${i}</option>`).join('')}</select>
<div class="bt"><button type="button" disabled>Baru…</button><button type="button" disabled>Hapus</button></div>Pratinjau<div class="box pr"></div><div class="ds"></div><div class="bt"><button type="button" class="md">Ubah…</button></div></div>`,()=>{o.st=st;done();});
  const q=x=>d.querySelector(x),draw=()=>{const x=st[n]||{};q('.ds').innerHTML=`Spasi sesudah: 5 pt, ukuran: ${x.size||11} pt${x.b?', tebal':''}${x.i?', miring':''}<br>Berdasarkan: Normal<br>Gaya berikutnya: Normal`;q('.pr').innerHTML=tocLine({...o,st,nums:false},1,'+Isi '+(x.size||11)+' pt',1).replace('<p ',`<p data-n="${n}" `);const p=q('.pr p');p.style.cssText+=`;font-weight:${x.b?700:400};font-style:${x.i?'italic':'normal'};color:${x.color||'#000'};font-size:${x.size||11}pt;margin:0`;};
  q('.ls').onchange=e=>{n=+e.target.value;draw();};
  q('.md').onclick=()=>{const x=st[n]||{};dlg('Ubah Gaya TOC '+n,`<div class="tcd"><label class="ln">Ukuran (pt):<input type="number" class="s" min="6" max="72" value="${x.size||11}"></label><label class="ck"><input type="checkbox" class="tbl"${x.b?' checked':''}>Tebal</label><label class="ck"><input type="checkbox" class="i"${x.i?' checked':''}>Miring</label><label class="ln">Warna:<input type="color" class="c" value="${x.color||'#000000'}"></label></div>`,m=>{
    const v=c=>m.querySelector(c);st[n]={size:Math.min(72,Math.max(6,+v('.s').value||11)),b:v('.tbl').checked,i:v('.i').checked,color:v('.c').value};draw();});};
  draw();
}
function fndlg(){
  const d=dlg('Catatan Kaki dan Catatan Akhir',`<label><input type="radio" name="fnk" value="fn" checked> Catatan kaki</label><label><input type="radio" name="fnk" value="en"> Catatan akhir</label>`,
    x=>{const k=x.querySelector('[name=fnk]:checked').value;setTimeout(()=>note(k));},'Sisipkan');
}
function nextfn(){
  pickMenu([['fn',1,'Catatan Kaki Berikutnya'],['fn',-1,'Catatan Kaki Sebelumnya'],['en',1,'Catatan Akhir Berikutnya'],['en',-1,'Catatan Akhir Sebelumnya']].map(([k,d,l],i)=>({l,k,d,ic:i?'<svg class="ic" width="16" height="16"></svg>':RI.nextfn})),o=>gotofn(o.k,o.d));
}
function gotofn(k,dir){
  const all=[...page.querySelectorAll('sup.'+k)];if(!all.length)return toast('Belum ada catatan');
  const s=getSelection();if(dir<0)all.reverse();const nx=(lastRange&&all.find(x=>lastRange.comparePoint(x,0)*dir>0&&!lastRange.intersectsNode(x)))||all[0];
  nx.scrollIntoView({block:'center'});const r=document.createRange();r.selectNode(nx);s.removeAllRanges();s.addRange(r);
}
function shownotes(){const b=page.querySelector('.fns')||page.querySelector('.ens');b?b.scrollIntoView({block:'center'}):toast('Belum ada catatan');}
/* label buatan sendiri & penomoran per label disimpan di perangkat */
const capStore=()=>{let o;try{o=JSON.parse(localStorage.getItem('wordCaption'));}catch(e){}return{baru:o&&o.baru||[],no:o&&o.no||{}};};
const capSimpan=o=>{try{localStorage.setItem('wordCaption',JSON.stringify(o));}catch(e){}};
const capLabels=()=>[...new Set([...CAPL,...capStore().baru,...[...page.querySelectorAll('p.cap')].map(p=>p.dataset.l)])];
/* sisipkan sebagai blok sendiri sesudah blok tempat kursor */
function sisipBlok(p){
  focus();const sel=getSelection();let n=sel.rangeCount&&page.contains(sel.anchorNode)?sel.anchorNode:null;
  let blk=n&&(n.nodeType===1?n:n.parentElement).closest('p,h1,h2,h3,h4,h5,h6,ul,ol,blockquote,pre');
  if(!blk||!page.contains(blk)){blk=n;while(blk&&blk!==page&&blk.parentNode!==page)blk=blk.parentNode;}
  if(!blk||blk===page)page.appendChild(p);else if(blk.nodeName==='P'&&!blk.textContent.trim()&&!blk.querySelector('img,table,hr,.eq'))blk.replaceWith(p);else blk.after(p);
  const r=document.createRange();r.selectNodeContents(p);r.collapse(false);sel.removeAllRanges();sel.addRange(r);
}
function caption(){
  const at=lastRange&&lastRange.startContainer,el=at&&(at.nodeType===1?at:at.parentElement),tbl=el&&el.closest('table');
  const obj=selObj&&page.contains(selObj)&&selObj.tagName!=='HR'?selObj:tbl&&page.contains(tbl)?tbl:null;
  const st=capStore(),isTbl=obj&&obj.tagName==='TABLE';
  let lab=isTbl?'Tabel':'Gambar',ekor='';
  const d=dlg('Keterangan',`<div class="tcd kcd"><label>Keterangan:<input type="text" class="kt"></label><b>Opsi</b>
<label class="ln">Label:<select class="kl"></select></label>
<label class="ln">Posisi:<select class="kp"${obj?'':' disabled'}><option value="a"${isTbl?' selected':''}>Di atas item yang dipilih</option><option value="b"${isTbl?'':' selected'}>Di bawah item yang dipilih</option></select></label>
<label class="ck"><input type="checkbox" class="kx">Kecualikan label dari keterangan</label>
<div class="kbt"><button type="button" class="kn">Label Baru…</button><button type="button" class="kh">Hapus Label</button><button type="button" class="ko">Penomoran…</button></div></div>`,()=>{
    const no=st.no[lab]||{},p=document.createElement('p');p.className='cap';p.style.cssText='font-size:9pt;color:#44546a;font-style:italic';
    capData(p,no);p.innerHTML='<b></b>'+esc(ekor);
    if(obj){const t=obj.tagName==='TABLE'?obj:obj.closest('p')||obj;t.insertAdjacentElement(q('.kp').value==='a'?'beforebegin':'afterend',p);}
    else sisipBlok(p);
    page.querySelectorAll('p.cap').forEach(x=>{if(x.dataset.l===lab){const ex=x.dataset.x;capData(x,no);if(ex)x.dataset.x=ex;else delete x.dataset.x;}});
    renum();page.dispatchEvent(new Event('input',{bubbles:true}));
  });
  d.querySelector('.ok').textContent='OK';
  const q=x=>d.querySelector(x),auto=document.createElement('button');
  auto.type='button';auto.textContent='KeteranganOtomatis…';auto.disabled=true;auto.style.marginRight='auto';q('.dbt').prepend(auto);
  function capData(p,no){
    p.dataset.l=lab;
    for(const[k,v]of[['f',no.f&&no.f!=='1'?no.f:''],['ch',no.ch||''],['sep',no.ch?no.sep:''],['x',q('.kx').checked?'1':'']])v?p.dataset[k]=v:delete p.dataset[k];
  }
  /* nomor yang akan didapat keterangan baru di posisi sisip */
  const pratinjau=()=>{
    const p=document.createElement('p');p.className='cap';capData(p,st.no[lab]||{});
    const els=capEls();let i=els.length;
    const ref=obj||(lastRange&&page.contains(lastRange.startContainer)?lastRange:null);
    if(ref)i=els.findIndex(e=>ref===obj?obj.compareDocumentPosition(e)&4&&!obj.contains(e):ref.comparePoint(e,0)>0);
    if(i<0)i=els.length;
    els.splice(i,0,p);return capNomor(els).find(x=>x[0]===p)[1];
  };
  let awal='';
  const gambar=()=>{awal=pratinjau();q('.kt').value=awal+ekor;q('.kh').disabled=CAPL.includes(lab)||!st.baru.includes(lab);};
  const isi=()=>{const l=capLabels();if(!l.includes(lab))l.push(lab);q('.kl').innerHTML=l.map(x=>`<option${x===lab?' selected':''}>${esc(x)}</option>`).join('');gambar();};
  q('.kt').oninput=e=>{const v=e.target.value;if(v.startsWith(awal))ekor=v.slice(awal.length);else e.target.value=awal+ekor;};
  q('.kl').onchange=e=>{lab=e.target.value;gambar();};
  q('.kx').onchange=gambar;
  q('.kn').onclick=()=>{const m=dlg('Label Baru','<div class="tcd kcd"><label>Label:<input type="text" class="kb" maxlength="40"></label></div>',x=>{
    const v=x.querySelector('.kb').value.trim();if(!v){toast('Isi nama label');return false;}
    if(!capLabels().includes(v)){st.baru.push(v);capSimpan(st);}lab=v;isi();});m.querySelector('.kb').focus();};
  q('.kh').onclick=()=>{st.baru=st.baru.filter(x=>x!==lab);delete st.no[lab];capSimpan(st);
    if(page.querySelector(`p.cap[data-l="${CSS.escape(lab)}"]`))toast('Label masih dipakai di dokumen');else lab='Gambar';isi();};
  q('.ko').onclick=()=>{
    const no=st.no[lab]||{},opt=(l,v)=>l.map(([a,t])=>`<option value="${a}"${a===v?' selected':''}>${t}</option>`).join('');
    const m=dlg('Penomoran Keterangan',`<div class="tcd kcd"><label class="ln">Format:<select class="nf">${opt(CAPF,no.f||'1')}</select></label>
<label class="ck"><input type="checkbox" class="nc"${no.ch?' checked':''}>Sertakan nomor bab</label>
<label class="ln sub">Bab diawali gaya:<select class="ng">${opt([1,2,3,4,5,6].map(i=>[String(i),'Judul '+i]),no.ch||'1')}</select></label>
<label class="ln sub">Gunakan pemisah:<select class="ns">${opt([['-','-  (tanda hubung)'],['.','.  (titik)'],[':',':  (titik dua)'],['—','—  (em-dash)'],['–','–  (en-dash)']],no.sep||'-')}</select></label>
<div>Contoh: Gambar II-1, Tabel 1-A</div></div>`,x=>{
      const v=c=>x.querySelector(c);st.no[lab]={f:v('.nf').value,ch:v('.nc').checked?v('.ng').value:'',sep:v('.ns').value};capSimpan(st);gambar();});
    const v=c=>m.querySelector(c),on=()=>v('.ng').disabled=v('.ns').disabled=!v('.nc').checked;v('.nc').onchange=on;on();
  };
  isi();
}
function tof(){
  renum();
  const at=lastRange&&lastRange.startContainer,el=at&&(at.nodeType===1?at:at.parentElement),lama=el&&page.contains(el)&&el.closest('.tof');
  const o=lama?tofOpt(lama):{...TOF0};
  const ck=(k,t,v)=>`<label class="ck"><input type="checkbox" class="${k}"${v?' checked':''}>${t}</label>`,opt=(l,v)=>l.map(([a,t])=>`<option value="${esc(a).replace(/"/g,'&quot;')}"${a===v?' selected':''}>${esc(t)}</option>`).join('');
  const d=dlg('Tabel Gambar',`<div class="tcd tfd"><div class="tctabs">${['Indeks','Daftar Isi','Tabel Gambar','Daftar Kutipan'].map((t,i)=>`<button type="button"${i===2?' class="on"':''}>${t}</button>`).join('')}</div>
<div class="two"><div>Pratinjau Cetak<div class="box pc"></div>${ck('nums','Tampilkan nomor halaman',o.nums)}${ck('right','Ratakan kanan nomor halaman',o.right)}
<label class="ln">Pengisi tab:<select class="leader">${opt([['none','(tidak ada)'],['dotted','.......'],['dashed','-------'],['solid','_______']],o.leader)}</select></label></div>
<div>Pratinjau Web<div class="box wb"></div>${ck('link','Gunakan hyperlink, bukan nomor halaman',o.link)}</div></div>
<b>Umum</b><label class="ln">Format:<select class="fmt">${opt([['','Dari templat'],['klasik','Klasik'],['khas','Khas'],['tengah','Di Tengah'],['formal','Formal'],['sederhana','Sederhana']],o.fmt)}</select></label>
<label class="ln">Label keterangan:<select class="lb">${opt([['','(tidak ada)'],...capLabels().map(l=>[l,l])],o.label)}</select></label>
${ck('incl','Sertakan label dan nomor',o.incl)}
<div class="bt"><button type="button" class="op">Opsi…</button><button type="button" class="md">Ubah…</button></div></div>`,()=>{
    read();const x=document.createElement('div');x.className='tof';x.dataset.l=o.label;x.dataset.o=JSON.stringify(o);x.innerHTML=tofHTML(o);
    if(lama&&lama.isConnected)lama.replaceWith(x);
    else{sisipBlok(x);if(!x.nextElementSibling)x.insertAdjacentHTML('afterend','<p><br></p>');}
    page.dispatchEvent(new Event('input',{bubbles:true}));
  });
  const q=x=>d.querySelector(x),read=()=>{['nums','right','link','incl'].forEach(k=>o[k]=q('.'+k).checked);o.leader=q('.leader').value;o.fmt=q('.fmt').value;o.label=q('.lb').value;};
  const draw=()=>{
    read();q('.right').disabled=!o.nums;q('.leader').disabled=!o.nums||!o.right;
    const teks=i=>(o.incl&&o.label?esc(o.label)+' '+i+': ':'')+'Teks';
    q('.pc').innerHTML=[1,2,3,4].map(i=>tofLine({...o,link:false},teks(i),i*2-1)).join('');
    q('.wb').innerHTML=[1,2,3,4].map(i=>tofLine({...o,nums:o.nums&&!o.link},teks(i),i*2-1,'#')).join('');
    const c=tofLook();d.querySelectorAll('.box p').forEach(p=>{for(const k of ['fontFamily','fontSize','fontWeight','fontStyle','color'])if(!(k==='fontWeight'&&o.fmt==='khas')&&!(k==='fontStyle'&&o.fmt==='khas')&&!(k==='fontFamily'&&o.fmt==='sederhana'))p.style[k]=c[k];});
  };
  q('.tfd').addEventListener('change',draw);
  d.querySelectorAll('.box').forEach(b=>b.addEventListener('click',e=>e.preventDefault()));
  q('.op').onclick=()=>tofOptDlg(o,draw);
  q('.md').onclick=()=>tofStyleDlg(draw);
  draw();tabRef(d,2);
}
/* tampilan gaya "Daftar Gambar" yang sedang berlaku */
function tofLook(){
  const x=document.createElement('p');x.className='s-tof';page.appendChild(x);const c=getComputedStyle(x),o={};
  for(const k of ['fontFamily','fontSize','fontWeight','fontStyle','color','marginTop','marginBottom'])o[k]=c[k];x.remove();return o;
}
function tofOptDlg(o,done){
  const d=dlg('Opsi Tabel Gambar',`<div class="tcd tfd">Susun tabel gambar dari:<label class="ln"><span class="ck"><input type="checkbox" class="pk"${o.pakai?' checked':''}> Gaya:</span><select class="gy">${Object.entries(TOFG).map(([k,[n]])=>`<option value="${k}"${k===o.gaya?' selected':''}>${n}</option>`).join('')}</select></label>
<label class="ck"><input type="checkbox" disabled>Bidang entri tabel</label><label class="ln">Pengidentifikasi tabel:<select disabled><option>F</option></select></label></div>`,x=>{o.pakai=x.querySelector('.pk').checked;o.gaya=x.querySelector('.gy').value;done();});
  d.querySelector('.gy').onchange=()=>d.querySelector('.pk').checked=true;
}
function tofStyleDlg(done){
  const d=dlg('Gaya',`<div class="tcd tfd">Pilih gaya yang sesuai untuk entri indeks atau tabel Anda<label>Gaya:<select class="ls" size="6"><option selected>¶ Daftar Gambar</option></select></label>
<div class="bt"><button type="button" disabled>Baru…</button><button type="button" disabled>Hapus</button></div>Pratinjau<div class="box pr"><span></span><small></small></div><div class="bt"><button type="button" class="md">Ubah…</button></div><div class="box ds"></div></div>`,()=>{});
  const q=x=>d.querySelector(x),draw=()=>{
    const c=tofLook(),pt=v=>Math.round(parseFloat(v)*7.5)/10,s=q('.pr span');
    for(const k of ['fontFamily','fontSize','fontWeight','fontStyle','color'])s.style[k]=c[k];
    s.textContent='+Isi';q('.pr small').textContent=pt(c.fontSize)+' pt';
    q('.ds').innerHTML=`Font: ${esc(c.fontFamily.split(',')[0].replace(/["']/g,''))}, ${pt(c.fontSize)} pt<br>Spasi sebelum: ${pt(c.marginTop)} pt, sesudah: ${pt(c.marginBottom)} pt<br>Berdasarkan: Normal<br>Gaya berikutnya: Normal`;
  };
  q('.md').onclick=()=>STYX.ubah('s-tof',()=>{draw();done();});
  draw();
}
/* Referensi Silang */
const XRK={page:'Nomor halaman',ab:'Di atas/di bawah',pnum:'Nomor paragraf',pno:'Nomor paragraf (tanpa konteks)',pfull:'Nomor paragraf (konteks penuh)',ptext:'Teks paragraf',
  htext:'Teks judul',hnum:'Nomor judul',hno:'Nomor judul (tanpa konteks)',hfull:'Nomor judul (konteks penuh)',btext:'Teks penanda',
  fnum:'Nomor catatan kaki',ffmt:'Nomor catatan kaki (terformat)',enum:'Nomor catatan akhir',efmt:'Nomor catatan akhir (terformat)',
  cfull:'Seluruh keterangan',clab:'Hanya label dan nomor',ctext:'Hanya teks keterangan'};
const xrPilihan=j=>({num:['page','pnum','pno','pfull','ptext','ab'],h:['htext','page','hnum','hno','hfull','ab'],bm:['btext','page','pnum','pno','pfull','ab'],
  fn:['fnum','page','ab','ffmt'],en:['enum','page','ab','efmt']})[j]||['cfull','clab','ctext','page','ab'];
/* nomor tiap butir daftar bernomor: rantai penanda dari tingkat teratas sampai butir itu */
function xrNomor(){
  const W=window.WordList,map=new Map();
  page.querySelectorAll('ol,ul').forEach(l=>{
    if(l.parentElement.closest('ol,ul'))return;
    const spec=(l.dataset.ls&&W.parse(l.dataset.ls))||W.BASE[l.tagName.toLowerCase()],count=[],chain=[];
    W.items(l,(li,d)=>{
      count[d]=li.dataset.start?+li.dataset.start:(count[d]??((d===0&&l.start)||1)-1)+1;count.length=d+1;
      const teks=spec[d][0]==='bullet'?'':W.marker(spec,d,count);
      chain[d]={teks,list:li.parentElement,legal:(spec[d][1].match(/%/g)||[]).length>d};chain.length=d+1;
      if(teks)map.set(li,chain.slice());
    });
  });
  return map;
}
const xrPolos=t=>t.replace(/[.)\]:]+$/,'');
function xrAngka(el,k,ref,sep){
  const li=el.closest('li'),c=li&&xrNomor().get(li);if(!c)return '';
  const last=c[c.length-1];
  if(k==='pno'||k==='hno')return xrPolos(last.teks);
  if((k==='pnum'||k==='hnum')&&ref&&last.list.contains(ref))return xrPolos(last.teks);
  if(last.legal&&!sep)return xrPolos(last.teks);
  return c.filter(x=>x.teks).map(x=>xrPolos(last.legal?x.teks.split('.').filter(Boolean).pop():x.teks)).join(sep||'.');
}
const xrBlok=el=>el.id.startsWith('bm-')?el.closest('p,li,h1,h2,h3,h4,h5,h6,td,div')||el:el;
/* teks sebuah referensi; ref = simpul tempat referensi berada (penentu di atas/di bawah & konteks) */
function xrTeks(t,o,ref){
  const k=o.k,posisi=()=>ref&&t.compareDocumentPosition(ref)&Node.DOCUMENT_POSITION_PRECEDING?'di bawah':'di atas';
  const blok=xrBlok(t),teks=()=>{const c=blok.cloneNode(true);c.querySelectorAll('ol,ul,sup.fn,sup.en').forEach(x=>x.remove());return c.textContent.replace(/\u200b/g,'').trim();};
  let r;
  if(k==='ab')return posisi();
  if(k==='page')r=String(pageOf(t));
  else if(/^[ph](num|no|full)$/.test(k))r=xrAngka(t,k,ref,o.sep);
  else if(k==='fnum'||k==='enum'||k==='ffmt'||k==='efmt')r=t.textContent;
  else if(k==='clab')r=t.querySelector('b').textContent;
  else if(k==='ctext')r=t.textContent.replace(t.querySelector('b').textContent,'').replace(/^[\s:.\-–—]+/,'');
  else r=teks();
  return r&&o.ab?r+' '+posisi():r;
}
const xrHTML=(teks,k)=>k==='ffmt'||k==='efmt'?`<sup>${esc(teks)}</sup>`:esc(teks);
function xrUpd(){
  page.querySelectorAll('.xr[data-t]').forEach(a=>{
    const t=page.querySelector('#'+CSS.escape(a.dataset.t));let o;try{o=JSON.parse(a.dataset.o);}catch(e){}
    if(!o){if(t)a.textContent=t.classList.contains('cap')?t.querySelector('b').textContent:t.textContent;return;}
    const h=t?xrHTML(xrTeks(t,o,a),o.k):'Galat! Sumber referensi tidak ditemukan.';if(a.innerHTML!==h)a.innerHTML=h;
  });
}
function xrDaftar(j){
  const luar=s=>[...page.querySelectorAll(s)].filter(e=>!e.closest('.toc,.tof,.fns,.ens'));
  const pendek=t=>t.replace(/\u200b/g,'').trim().slice(0,70);
  if(j==='num'){const n=xrNomor();return[...n.keys()].map(li=>{const c=li.cloneNode(true);c.querySelectorAll('ol,ul').forEach(x=>x.remove());return[li,n.get(li).at(-1).teks+' '+pendek(c.textContent)];});}
  if(j==='h')return luar('h1,h2,h3,h4,h5,h6').filter(e=>pendek(e.textContent)).map(e=>[e,'\u00a0\u00a0'.repeat(e.tagName[1]-1)+pendek(e.textContent)]);
  if(j==='bm')return luar('[id^="bm-"]').map(e=>[e,e.id.slice(3)]);
  if(j==='fn'||j==='en')return luar('sup.'+j).map(e=>{const box=page.querySelector('.'+j+'s'),n=box&&[...box.querySelectorAll('p.fnote')].find(p=>p.querySelector('sup')?.textContent===e.textContent);
    return[e,e.textContent+' '+pendek(n?n.textContent.replace(e.textContent,''):'')];});
  return luar('p.cap').filter(p=>p.dataset.l===j.slice(2)).map(e=>[e,pendek(e.textContent)]);
}
function xref(){
  renum();
  const jenis=[['num','Item bernomor'],['h','Judul'],['bm','Penanda'],['fn','Catatan kaki'],['en','Catatan akhir'],
    ...[...new Set(['Persamaan','Gambar','Tabel',...capLabels()])].map(l=>['c:'+l,l])];
  const d=dlg('Referensi Silang',`<div class="tcd tfd xrd"><label>Tipe referensi:<select class="rt">${jenis.map(([k,n])=>`<option value="${attr(k)}">${esc(n)}</option>`).join('')}</select></label>
<label>Sisipkan referensi ke:<select class="rk"></select></label>
<label class="ck"><input type="checkbox" class="hl" checked>Sisipkan sebagai hyperlink</label><label class="ck"><input type="checkbox" class="ab">Sertakan di atas/di bawah</label>
<div class="ln rs"><label class="ck"><input type="checkbox" class="xsp">Pisahkan nomor dengan</label><input type="text" class="xst" maxlength="3"></div>
<label><span class="jd"></span><select class="ls" size="8"></select></label></div>`,()=>{
    const e=items[+q('.ls').value]?.[0];if(!e)return false;
    const k=q('.rk').value,o={k,ab:q('.ab').checked&&k!=='ab',sep:q('.xsp').checked&&!q('.xsp').disabled?q('.xst').value:''};
    focus();const g=getSelection(),ref=g.rangeCount?g.anchorNode:null,teks=xrTeks(e,o,ref);
    if(!teks){toast('Item ini tidak bernomor');return false;}
    const id=tid(e),tag=q('.hl').checked?'a':'span';
    exec('insertHTML',`<${tag} class="xr"${tag==='a'?` href="#${attr(id)}"`:''} data-t="${attr(id)}" data-o="${attr(JSON.stringify(o))}">${xrHTML(teks,k)}</${tag}>&nbsp;`);
    q('.dbt .x').textContent='Tutup';return false;   /* seperti Word: dialog tetap terbuka */
  },'Sisipkan');
  const q=x=>d.querySelector(x);let items=[];
  const atur=()=>{
    const k=q('.rk').value,full=k==='pfull'||k==='hfull';
    q('.ab').disabled=k==='ab';q('.xsp').disabled=!full;q('.xst').disabled=!full||!q('.xsp').checked;
    q('.ok').disabled=q('.ls').selectedIndex<0;
  };
  const isi=()=>{
    const j=q('.rt').value;items=xrDaftar(j);
    q('.rk').innerHTML=xrPilihan(j).map(k=>`<option value="${k}">${XRK[k]}</option>`).join('');
    if(j==='num'||j==='bm')q('.rk').value=j==='num'?'pnum':'btext';
    q('.jd').textContent='Untuk '+(j.startsWith('c:')?'keterangan':q('.rt').selectedOptions[0].text.toLowerCase())+' yang mana:';
    q('.ls').innerHTML=items.map(([,t],i)=>`<option value="${i}">${esc(t)}</option>`).join('');q('.ls').selectedIndex=-1;atur();
  };
  q('.rt').onchange=isi;q('.rk').onchange=atur;q('.xsp').onchange=atur;q('.ls').onchange=atur;
  isi();
}
/* penanda entri: titik tak terlihat tepat sesudah teks, seperti bidang XE */
function xeSisip(range,data){
  const m=document.createElement('span');m.className='xe';m.contentEditable='false';m.textContent='\u200b';Object.assign(m.dataset,data);
  const r=range.cloneRange();r.collapse(false);r.insertNode(m);return m;
}
/* Tandai Semua: kemunculan pertama di tiap paragraf, peka huruf besar/kecil */
function xeSemua(teks,data){
  let n=0;
  page.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,td,th').forEach(b=>{
    if(b.closest('.toc,.tof,.idx,.toa,.bib,.fns,.ens'))return;
    const w=document.createTreeWalker(b,NodeFilter.SHOW_TEXT),a=[];let all='',t;
    while((t=w.nextNode()))if(t.parentElement.closest('p,h1,h2,h3,h4,h5,h6,li,td,th')===b){a.push([t,all.length]);all+=t.data;}
    const i=all.indexOf(teks);if(i<0)return;
    if([...b.querySelectorAll('.xe')].some(x=>x.dataset.xe===data.xe&&(x.dataset.sub||'')===(data.sub||'')))return;
    const end=i+teks.length,[node,awal]=a.filter(x=>x[1]<end).pop(),r=document.createRange();r.setStart(node,end-awal);xeSisip(r,data);n++;
  });
  return n;
}
function markxe(){
  const lama=$('.ov.xed');if(lama)return;
  const pilih=()=>lastRange&&page.contains(lastRange.startContainer)?lastRange.toString().replace(/\u200b/g,'').trim():'';
  const bms=[...page.querySelectorAll('[id^="bm-"]')];
  const d=dlg('Tandai Entri Indeks',`<div class="tcd tfd xen"><b>Indeks</b>
<div class="xg"><span>Entri utama:</span><input type="text" class="x1"><span>Judul:</span><input type="text" class="y1"><span>Subentri:</span><input type="text" class="x2"><span>Judul:</span><input type="text" class="y2"></div>
<b>Opsi</b><div class="xr1"><label class="ck"><input type="radio" name="xo" value="ref">Referensi silang:</label><input type="text" class="xf" value="Lihat "></div>
<label class="ck"><input type="radio" name="xo" value="cur" checked>Halaman saat ini</label>
<label class="ck"><input type="radio" name="xo" value="range">Rentang halaman</label>
<label class="ln">Penanda:<select class="xbm">${bms.map(e=>`<option value="${attr(e.id)}">${esc(e.id.slice(3))}</option>`).join('')}</select></label>
<b>Format nomor halaman</b><label class="ck"><input type="checkbox" class="xfb">Tebal</label><label class="ck"><input type="checkbox" class="xfi">Miring</label>
<small>Kotak dialog ini tetap terbuka agar Anda dapat menandai beberapa entri indeks.</small></div>`,()=>{tandai(false);return false;},'Tandai');
  d.classList.add('xed');
  const q=x=>d.querySelector(x),mode=()=>q('[name=xo]:checked').value;
  const semua=document.createElement('button');semua.type='button';semua.textContent='Tandai Semua';q('.ok').before(semua);
  let terakhir=pilih();q('.x1').value=terakhir;
  const atur=()=>{const m=mode(),ada=!!q('.x1').value.trim();q('.xf').disabled=m!=='ref';q('.xbm').disabled=m!=='range'||!bms.length;
    q('.ok').disabled=!ada||(m==='range'&&!bms.length);semua.disabled=!ada||!pilih()||m==='range';};
  function tandai(semuanya){
    const m=mode(),data={xe:q('.x1').value.trim()};
    for(const[k,c]of[['sub','.x2'],['yomi','.y1'],['ysub','.y2']]){const v=q(c).value.trim();if(v)data[k]=v;}
    if(m==='ref'){const v=q('.xf').value.trim();if(!v||/^lihat$/i.test(v))return toast('Isi tujuan referensi silang');data.xref=v;}
    if(m==='range')data.range=q('.xbm').value;
    if(q('.xfb').checked)data.b='1';if(q('.xfi').checked)data.i='1';
    if(semuanya){const n=xeSemua(pilih(),data);toast(n?n+' entri ditandai':'Tidak ada entri baru');}
    else{focus();const g=getSelection();if(!g.rangeCount||!page.contains(g.anchorNode))return toast('Letakkan kursor di dokumen dulu');
      const el=xeSisip(g.getRangeAt(0),data),r=document.createRange();r.setStartAfter(el);g.removeAllRanges();g.addRange(r);lastRange=r.cloneRange();toast('Entri ditandai');}
    page.dispatchEvent(new Event('input',{bubbles:true}));q('.dbt .x').textContent='Tutup';atur();
  }
  semua.onclick=()=>tandai(true);
  d.addEventListener('input',atur);d.addEventListener('change',atur);
  /* dialog tidak menghalangi dokumen: teks yang baru dipilih mengisi Entri utama */
  const ikut=()=>{if(!d.isConnected)return document.removeEventListener('selectionchange',ikut);
    const g=getSelection();if(!g.rangeCount||!page.contains(g.anchorNode))return;
    setTimeout(()=>{const t=pilih();if(t&&t!==terakhir){terakhir=t;q('.x1').value=t;}atur();});};
  document.addEventListener('selectionchange',ikut);
  atur();
}
/* tab popup Referensi: tab diam, bisa berpindah, tinggi isi = tab tertinggi (dibatasi CSS 66%) */
let tabUkur=false;
function tabRef(d,i){
  const buka=[idx,tocDlg,tof,toa];
  d.querySelectorAll('.tctabs button').forEach((t,j)=>t.onclick=()=>{if(j!==i){d.remove();buka[j]();}});
  if(tabUkur)return;
  const ukur=()=>{
    if(!d.isConnected)return removeEventListener('resize',ukur);
    tabUkur=true;let h=0;
    try{buka.forEach((f,j)=>{
      let x=d;if(j!==i){f();x=[...d.parentElement.querySelectorAll(':scope>.ov')].pop();}
      const y=x.querySelector('.db'),gulir=y.scrollTop;y.style.cssText='flex:none;max-height:none;height:auto';h=Math.max(h,y.offsetHeight);
      y.style.cssText='';y.scrollTop=gulir;if(x!==d)x.remove();
    });}finally{tabUkur=false;}
    d.querySelector('.db').style.height=h+'px';
  };
  queueMicrotask(ukur);addEventListener('resize',ukur);
}
/* popup Indeks seperti Word: Referensi > Sisipkan Indeks */
function idx(){
  renum();
  const at=lastRange&&lastRange.startContainer,el=at&&(at.nodeType===1?at:at.parentElement),lama=el&&page.contains(el)&&el.closest('.idx');
  const o=lama?idxOpt(lama):{...IDX0};
  const opt=(l,v)=>l.map(([a,t])=>`<option value="${a}"${a===v?' selected':''}>${t}</option>`).join('');
  const d=dlg('Indeks',`<div class="tcd tfd ixd"><div class="tctabs">${['Indeks','Daftar Isi','Tabel Gambar','Daftar Kutipan'].map((t,i)=>`<button type="button"${i===0?' class="on"':''}>${t}</button>`).join('')}</div>
<div class="two"><div>Pratinjau Cetak<div class="box pc"></div><label class="ck"><input type="checkbox" class="right"${o.right?' checked':''}>Ratakan kanan nomor halaman</label>
<label class="ln">Pengisi tab:<select class="leader">${opt([['none','(tidak ada)'],['dotted','.......'],['dashed','-------'],['solid','_______']],o.leader)}</select></label>
<label class="ln">Format:<select class="fmt">${opt(IDXFMT,o.fmt)}</select></label></div>
<div><div class="ln ty">Tipe:<label class="ck"><input type="radio" name="ixt" value="indent"${o.type==='indent'?' checked':''}>Berinden</label><label class="ck"><input type="radio" name="ixt" value="run"${o.type==='run'?' checked':''}>Sebaris</label></div>
<label class="ln">Kolom:<input type="number" class="cols" min="1" max="4" value="${o.cols}"></label>
<label class="ln">Bahasa:<select class="lang">${opt(IDXLANG,o.lang)}</select></label></div></div>
<div class="bt"><button type="button" class="mk">Tandai Entri…</button><button type="button" class="am">Tandai Otomatis…</button><button type="button" class="md">Ubah…</button></div><input type="file" class="amf" accept=".docx" hidden></div>`,()=>{
    read();const x=document.createElement('div');x.className='idx';
    if(lama&&lama.isConnected)lama.replaceWith(x);
    else{sisipBlok(x);if(!x.nextElementSibling)x.insertAdjacentHTML('afterend','<p><br></p>');}
    idxPasang(x,o);page.dispatchEvent(new Event('input',{bubbles:true}));
  });
  const q=x=>d.querySelector(x),read=()=>{o.right=q('.right').checked;o.leader=q('.leader').value;o.fmt=q('.fmt').value;o.lang=q('.lang').value;
    o.type=q('[name=ixt]:checked').value;o.cols=Math.min(4,Math.max(1,parseInt(q('.cols').value)||2));};
  const draw=()=>{read();q('.right').disabled=o.type==='run';if(o.type==='run')o.right=false;q('.leader').disabled=!o.right;q('.pc').innerHTML=idxRender(o,idxContoh());};
  q('.ixd').addEventListener('change',e=>{if(e.target.classList.contains('amf'))return;draw();if(e.target.classList.contains('cols'))e.target.value=o.cols;});
  q('.mk').onclick=()=>{d.remove();markxe();};
  q('.am').onclick=()=>q('.amf').click();
  q('.amf').onchange=async e=>{const f=e.target.files[0];if(!f)return;
    try{const n=await idxOtomatis(f);toast(n?n+' entri ditandai':'Tidak ada entri baru');if(n){page.dispatchEvent(new Event('input',{bubbles:true}));d.remove();}}
    catch(err){toast('Berkas konkordansi tidak dapat dibaca');}
    e.target.value='';};
  tabRef(d,0);
  q('.md').onclick=()=>idxStyleDlg(()=>{draw();page.querySelectorAll('.idx').forEach(t=>idxPasang(t,idxOpt(t)));});
  draw();
}
/* Tandai Otomatis: berkas konkordansi berupa tabel dua kolom (teks dicari | entri, "Utama:Sub") */
async function idxOtomatis(file){
  const z=await window.JSZip.loadAsync(await file.arrayBuffer()),X=new DOMParser().parseFromString(await z.file('word/document.xml').async('string'),'application/xml');
  const all=(e,n)=>[...e.getElementsByTagNameNS('*',n)];let n=0;
  for(const tr of all(X,'tr')){
    const[cari,entri]=all(tr,'tc').map(c=>all(c,'t').map(t=>t.textContent).join('').trim());if(!cari)continue;
    const[xe,sub]=(entri||cari).split(':').map(v=>v.trim());n+=xeSemua(cari,sub?{xe,sub}:{xe});
  }
  return n;
}
function idxStyleDlg(done){
  let n=1;
  const d=dlg('Gaya',`<div class="tcd tfd">Pilih gaya yang sesuai untuk entri indeks atau tabel Anda<label>Gaya:<select class="ls" size="7">${[1,2,3,4,5,6,7,8,9].map(i=>`<option value="${i}"${i===1?' selected':''}>¶ Index ${i}</option>`).join('')}</select></label>
<div class="bt"><button type="button" disabled>Baru…</button><button type="button" disabled>Hapus</button></div>Pratinjau<div class="box pr"><span></span><small></small></div><div class="bt"><button type="button" class="md">Ubah…</button></div><div class="box ds"></div></div>`,()=>{done();});
  const q=x=>d.querySelector(x),draw=()=>{
    const w=document.createElement('div');w.className='idx';const x=document.createElement('p');x.className='s-idx'+n;w.appendChild(x);page.appendChild(w);const c=getComputedStyle(x),pt=v=>Math.round(parseFloat(v)*7.5)/10,cm=v=>+(parseFloat(v)*2.54/96).toFixed(2);
    const custom=STYX.classes()[x.className],kiri=custom?cm(c.marginLeft):+((n-1)*.39).toFixed(2),gantung=custom?Math.max(0,-cm(c.textIndent)):.39;
    const s=q('.pr span');for(const k of ['fontFamily','fontSize','fontWeight','fontStyle','color'])s.style[k]=c[k];
    s.textContent='+Isi';q('.pr small').textContent=pt(c.fontSize)+' pt';
    q('.ds').innerHTML=`Inden: Kiri ${kiri} cm, Menggantung ${gantung} cm<br>Font: ${esc(c.fontFamily.split(',')[0].replace(/["']/g,''))}, ${pt(c.fontSize)} pt<br>Berdasarkan: Normal<br>Gaya berikutnya: Normal`;
    w.remove();
  };
  q('.ls').onchange=e=>{n=+e.target.value;draw();};
  q('.md').onclick=()=>STYX.ubah('s-idx'+n,()=>{draw();done();});
  draw();
}
/* popup Tandai Kutipan seperti Word (Mark Citation) */
const TABLOK='p,h1,h2,h3,h4,h5,h6,li,td,th';
/* teks tiap blok dokumen beserta simpul teksnya, di luar daftar otomatis */
const taBlok=()=>[...page.querySelectorAll(TABLOK)].filter(b=>!b.closest('.toc,.tof,.idx,.toa,.bib,.fns,.ens')).map(b=>{
  const w=document.createTreeWalker(b,NodeFilter.SHOW_TEXT),a=[];let all='',t;
  while((t=w.nextNode()))if(t.parentElement.closest(TABLOK)===b){a.push([t,all.length]);all+=t.data;}
  return{b,a,all};});
/* posisi karakter ke-i pada blok; akhir=true untuk ujung rentang */
const taTitik=(x,i,akhir)=>{const[n,m]=x.a.filter(v=>akhir?v[1]<i:v[1]<=i).pop();return[n,i-m];};
function taSisip(range,data){
  const m=document.createElement('span');m.className='ta';m.contentEditable='false';m.textContent='\u200b';Object.assign(m.dataset,data);
  const r=range.cloneRange();r.collapse(false);r.insertNode(m);return m;
}
/* Tandai Semua: kemunculan pertama (kutipan panjang atau pendek) di tiap paragraf */
function taSemua(cari,data){
  let n=0;
  taBlok().forEach(x=>{
    if([...x.b.querySelectorAll('.ta')].some(t=>t.dataset.ta===data.ta))return;
    for(const c of cari){const i=c?x.all.indexOf(c):-1;if(i<0)continue;
      const r=document.createRange();r.setStart(...taTitik(x,i+c.length,true));taSisip(r,data);n++;break;}
  });
  return n;
}
/* Kutipan Berikutnya: cari pola kutipan hukum sesudah kursor, berputar ke awal dokumen */
function taBerikut(){
  const RE=/\bvs?\.\s|§|\bIn re\b|\bEx parte\b|\bUndang-Undang\b|\bUU\b|\bPasal\b|\bPeraturan\b|\bPutusan\b|\bPerpres\b|\bPP\s+(?=Nomor|No\.)/g;
  const ref=lastRange&&page.contains(lastRange.endContainer)?lastRange:null;let awal=null;
  for(const x of taBlok())for(const m of x.all.matchAll(RE)){
    const r=document.createRange();r.setStart(...taTitik(x,m.index));r.setEnd(...taTitik(x,m.index+m[0].trimEnd().length,true));
    if(!ref||r.compareBoundaryPoints(Range.START_TO_START,ref)>0&&r.compareBoundaryPoints(Range.END_TO_START,ref)>=0)return r;
    awal=awal||r;
  }
  return awal;
}
/* huruf tebal/miring/garis bawah dari teks terpilih, untuk "Pertahankan format asli" */
function taFormat(range){
  let h='';const root=range.commonAncestorContainer,w=document.createTreeWalker(root.nodeType===3?root.parentNode:root,NodeFilter.SHOW_TEXT);let t;
  while((t=w.nextNode())){
    if(!range.intersectsNode(t))continue;
    let v=t.data.slice(t===range.startContainer?range.startOffset:0,t===range.endContainer?range.endOffset:t.data.length).replace(/\u200b/g,'');if(!v)continue;
    v=esc(v);const p=t.parentElement,c=getComputedStyle(p);
    if(c.fontStyle==='italic')v=`<i>${v}</i>`;if(+c.fontWeight>=600&&!p.closest('h1,h2,h3,h4,h5,h6'))v=`<b>${v}</b>`;if(p.closest('u'))v=`<u>${v}</u>`;
    h+=v;
  }
  return h.trim();
}
/* popup Edit Kategori */
function taKategori(done){
  const L=tacList(),lama=L.slice();let i=0;
  const d=dlg('Edit Kategori',`<div class="tcd tfd tak"><label>Kategori:<select class="kl" size="8"></select></label><label>Ganti dengan:<input type="text" class="kg" maxlength="40"></label></div>`,()=>{
    store.set('tac',L);
    const baru=new Map(lama.map((v,j)=>[v,L[j]]));
    page.querySelectorAll('.ta').forEach(x=>{const v=baru.get(x.dataset.cat);if(v)x.dataset.cat=v;});
    page.dispatchEvent(new Event('input',{bubbles:true}));done(L);
  });
  const q=x=>d.querySelector(x),draw=()=>{q('.kl').innerHTML=L.map((v,j)=>`<option value="${j}"${j===i?' selected':''}>${esc(v)}</option>`).join('');q('.kg').value=L[i];};
  const ganti=document.createElement('button');ganti.type='button';ganti.textContent='Ganti';ganti.style.marginRight='auto';q('.dbt').prepend(ganti);
  q('.kl').onchange=e=>{i=+e.target.value;q('.kg').value=L[i];};
  ganti.onclick=()=>{const v=q('.kg').value.trim();if(!v)return toast('Isi nama kategori');if(L.some((x,j)=>j!==i&&x===v))return toast('Nama kategori sudah dipakai');L[i]=v;draw();};
  draw();
}
function markta(){
  if($('.ov.xed'))return;
  const pilih=()=>lastRange&&page.contains(lastRange.startContainer)?lastRange.toString().replace(/\u200b/g,'').trim():'';
  const d=dlg('Tandai Kutipan',`<div class="tcd mct"><div class="ki"><label>Teks terpilih:<textarea class="mtx" rows="3"></textarea></label>
<label class="ln">Kategori:<select class="kt"></select></label>
<label>Kutipan pendek:<input type="text" class="sc"></label><select class="ds" size="4" aria-label="Daftar kutipan pendek"></select>
<label>Kutipan panjang:<textarea class="lc" rows="2"></textarea></label></div>
<div class="ka"><button type="button" class="nx">Kutipan Berikutnya</button><button type="button" class="mk">Tandai</button><button type="button" class="ma">Tandai Semua</button><button type="button" class="kg">Kategori…</button></div></div>`,()=>{});
  d.classList.add('xed');d.querySelector('.ok').hidden=true;
  const q=x=>d.querySelector(x);let terakhir='',asli=['',''];
  const kategori=(L,v)=>{q('.kt').innerHTML=L.map(x=>`<option${x===v?' selected':''}>${esc(x)}</option>`).join('');};
  const daftar=()=>{const m=new Map();page.querySelectorAll('.ta').forEach(x=>m.set(x.dataset.short||x.dataset.ta,x.dataset));return m;};
  const isiDaftar=()=>{q('.ds').innerHTML=[...daftar().keys()].map(k=>`<option value="${attr(k)}">${esc(k)}</option>`).join('');q('.ds').selectedIndex=-1;};
  const atur=()=>{const ada=!!q('.lc').value.trim();q('.mk').disabled=!ada;q('.ma').disabled=!ada||!q('.mtx').value.trim();};
  const ambil=()=>{const t=pilih();if(t&&t!==terakhir){terakhir=t;asli=[t,taFormat(lastRange)];q('.mtx').value=q('.sc').value=q('.lc').value=t;}atur();};
  const data=()=>{const ta=q('.lc').value.trim(),short=q('.sc').value.trim();return{ta,short:short||ta,cat:q('.kt').value,...(ta===asli[0]&&asli[1]&&{html:asli[1]})};};
  const selesai=()=>{isiDaftar();page.dispatchEvent(new Event('input',{bubbles:true}));q('.dbt .x').textContent='Tutup';};
  q('.mk').onclick=()=>{focus();const g=getSelection();if(!g.rangeCount||!page.contains(g.anchorNode))return toast('Letakkan kursor di dokumen dulu');
    const el=taSisip(g.getRangeAt(0),data()),r=document.createRange();r.setStartAfter(el);g.removeAllRanges();g.addRange(r);lastRange=r.cloneRange();selesai();toast('Kutipan ditandai');};
  q('.ma').onclick=()=>{const x=data(),n=taSemua([q('.mtx').value.trim(),x.short],x);selesai();toast(n?n+' kutipan ditandai':'Tidak ada kutipan baru');};
  q('.nx').onclick=()=>{const r=taBerikut();if(!r)return toast('Kutipan tidak ditemukan');
    page.focus();const g=getSelection();g.removeAllRanges();g.addRange(r);lastRange=r.cloneRange();r.startContainer.parentElement.scrollIntoView({block:'start'});terakhir='';ambil();};
  q('.kg').onclick=()=>{const j=q('.kt').selectedIndex;taKategori(L=>{kategori(L,L[j]);isiDaftar();});};
  q('.ds').onchange=e=>{const x=daftar().get(e.target.value);if(!x)return;q('.sc').value=x.short||x.ta;q('.lc').value=x.ta;kategori(tacList(),x.cat);atur();};
  d.addEventListener('input',atur);
  /* dialog tidak menghalangi dokumen: teks yang baru dipilih mengisi kotak */
  const ikut=()=>{if(!d.isConnected)return document.removeEventListener('selectionchange',ikut);
    const g=getSelection();if(g.rangeCount&&page.contains(g.anchorNode))setTimeout(ambil);};
  document.addEventListener('selectionchange',ikut);
  kategori(tacList(),tacList()[0]);isiDaftar();ambil();
}
/* popup Daftar Kutipan seperti Word (Table of Authorities) */
function toa(){
  renum();
  const at=lastRange&&lastRange.startContainer,el=at&&(at.nodeType===1?at:at.parentElement),lama=el&&page.contains(el)&&el.closest('.toa');
  const o=lama?toaOpt(lama):{...TOA0};
  const opt=(l,v)=>l.map(([a,t])=>`<option value="${attr(a)}"${a===v?' selected':''}>${esc(t)}</option>`).join('');
  const d=dlg('Daftar Kutipan',`<div class="tcd tfd ixd toad"><div class="tctabs">${['Indeks','Daftar Isi','Tabel Gambar','Daftar Kutipan'].map((t,i)=>`<button type="button"${i===3?' class="on"':''}>${t}</button>`).join('')}</div>
<div class="two"><div>Pratinjau Cetak<div class="box pc"></div><label class="ck"><input type="checkbox" class="ps"${o.passim?' checked':''}>Gunakan passim</label><label class="ck"><input type="checkbox" class="kp"${o.keep?' checked':''}>Pertahankan format asli</label>
<label class="ln">Pengisi tab:<select class="leader">${opt([['none','(tidak ada)'],['dotted','.......'],['dashed','-------'],['solid','_______']],o.leader)}</select></label>
<label class="ln">Format:<select class="fmt">${opt(TOAFMT,o.fmt)}</select></label></div>
<div><label class="kl">Kategori:<select class="cat" size="7">${opt([['','Semua'],...tacList().map(c=>[c,c])],o.cat)}</select></label></div></div>
<div class="bt"><button type="button" class="mk">Tandai Kutipan…</button><button type="button" class="md">Ubah…</button></div></div>`,()=>{
    read();const x=document.createElement('div');x.className='toa';
    if(lama&&lama.isConnected)lama.replaceWith(x);
    else{sisipBlok(x);if(!x.nextElementSibling)x.insertAdjacentHTML('afterend','<p><br></p>');}
    toaPasang(x,o);page.dispatchEvent(new Event('input',{bubbles:true}));
  });
  const q=x=>d.querySelector(x),read=()=>{o.passim=q('.ps').checked;o.keep=q('.kp').checked;o.leader=q('.leader').value;o.fmt=q('.fmt').value;o.cat=q('.cat').value;};
  const draw=()=>{read();q('.pc').innerHTML=toaRender(o,toaContoh(o.cat||tacList()[0]));};
  q('.toad').addEventListener('change',draw);
  q('.mk').onclick=()=>{d.remove();markta();};
  tabRef(d,3);
  q('.md').onclick=()=>toaStyleDlg(()=>{draw();page.querySelectorAll('.toa').forEach(t=>toaPasang(t,toaOpt(t)));});
  draw();
}
function toaStyleDlg(done){
  let cls='s-toa';
  const d=dlg('Gaya',`<div class="tcd tfd">Pilih gaya yang sesuai untuk entri indeks atau tabel Anda<label>Gaya:<select class="ls" size="4"><option value="s-toa" selected>¶ Table of Authorities</option><option value="s-toah">¶ TOA Heading</option></select></label>
<div class="bt"><button type="button" disabled>Baru…</button><button type="button" disabled>Hapus</button></div>Pratinjau<div class="box pr"><span></span><small></small></div><div class="bt"><button type="button" class="md">Ubah…</button></div><div class="box ds"></div></div>`,()=>{done();});
  const q=x=>d.querySelector(x),draw=()=>{
    const w=document.createElement('div');w.className='toa';const x=document.createElement('p');x.className=cls;w.appendChild(x);page.appendChild(w);
    const c=getComputedStyle(x),pt=v=>Math.round(parseFloat(v)*7.5)/10,s=q('.pr span');
    for(const k of ['fontFamily','fontSize','fontWeight','fontStyle','color'])s.style[k]=c[k];
    s.textContent=cls==='s-toah'?'+Judul':'+Isi';q('.pr small').textContent=pt(c.fontSize)+' pt';
    q('.ds').innerHTML=`Font: ${esc(c.fontFamily.split(',')[0].replace(/["']/g,''))}, ${pt(c.fontSize)} pt${+c.fontWeight>=600?', Tebal':''}<br>Spasi sebelum: ${pt(c.marginTop)} pt, sesudah: ${pt(c.marginBottom)} pt<br>Berdasarkan: Normal<br>Gaya berikutnya: Normal`;
    w.remove();
  };
  q('.ls').onchange=e=>{cls=e.target.value;draw();};
  q('.md').onclick=()=>STYX.ubah(cls,()=>{draw();done();});
  draw();
}

/* Kutipan & daftar pustaka */
const A=s=>s.author||'Anonim',last=a=>a.includes(',')?a.split(',')[0].trim():a.trim().split(/\s+/).pop();
const numbered=()=>/^(IEEE|GB7714|GOST|SIST02|ISO 690 - Ref)/.test(cstyle);
const people=s=>s.corp||!s.author?[[A(s),'']]:s.author.split(';').map(n=>n.trim()).filter(Boolean).map(n=>{if(n.includes(',')){const[l,...f]=n.split(',');return[l.trim(),f.join(',').trim()];}const w=n.split(/\s+/),l=w.pop();return[l,w.join(' ')];});
const init=f=>f.split(/\s+/).filter(Boolean).map(w=>w[0].toUpperCase()+'.').join(' ');
const who=s=>{const p=people(s).map(x=>x[0]);return p.length>2?p[0]+' dkk.':p.join(cstyle==='APA'?' & ':' dan ');};
const names=s=>{const ini=/^(APA|Harvard|IEEE|GB|SIST)/.test(cstyle),up=/^(ISO|GB)/.test(cstyle);
  const all=people(s).map(([l,f])=>{if(up)l=l.toUpperCase();if(ini)f=init(f);return !f?l:cstyle==='IEEE'?f+' '+l:cstyle==='GB7714'?l+' '+f.replace(/\./g,''):l+', '+f;});
  return all.length<2?all[0]:all.slice(0,-1).join('; ')+(cstyle==='APA'?', & ':' dan ')+all[all.length-1];};
/* sumber yang tampil di daftar pustaka, urutannya sesuai gaya */
const bibList=(list=src)=>{const l=list.filter(s=>!s.ph),by=k=>l.sort((x,y)=>k(x).localeCompare(k(y),'id'));
  return cstyle==='GOST - Urut Judul'?by(s=>s.title||''):numbered()&&!cstyle.startsWith('GOST')?l:by(A);};
const citeNum=s=>bibList().indexOf(s)+1;
const fmtCite=s=>s.ph?`(${s.tag})`:numbered()?(/^(IEEE|GB|GOST)/.test(cstyle)?`[${citeNum(s)}]`:`(${citeNum(s)})`):
  cstyle==='MLA'?`(${who(s)})`:/^(Chicago|Turabian)/.test(cstyle)?`(${who(s)} ${s.year||'t.t.'})`:`(${who(s)}, ${s.year||'t.t.'})`;
function bibEntry(s,n){
  const a=esc(names(s)),y=esc(s.year||'t.t.'),t=esc(s.title||''),i=t&&`<i>${t}</i>`,c=esc(s.box||s.jour||s.per||s.conf||s.site||''),p=esc([s.city,s.pub].filter(Boolean).join(': ')),extra=esc([s.pages,s.url].filter(Boolean).join(', '));
  const join=(arr,sep='. ')=>arr.filter(Boolean).map(x=>x.replace(/\.$/,'')).join(sep)+'.';
  const tail=(...x)=>x.filter(Boolean).join(', ');
  switch(cstyle){
    case 'APA':return join([a,`(${y})`,i,tail(c,p,extra)]);
    case 'Chicago':return join([a,y,i,tail(c,p,extra)]);
    case 'Harvard - Anglia':return join([tail(a,y),i,tail(c,p,extra)]);
    case 'IEEE':return `[${n}] `+join([a,i,c,p,extra,y],', ');
    case 'ISO 690 - Elemen Pertama dan Tanggal':return join([tail(a,y),i,tail(c,p,extra)]);
    case 'ISO 690 - Referensi Numerik':return `${n}. `+join([a,i,c,tail(p,y,extra)]);
    case 'GB7714':return `[${n}] `+join([a,t&&t+({jour:'[J]',per:'[J]',conf:'[C]',rep:'[R]',web:'[EB/OL]',webdoc:'[EB/OL]'}[s.type]||'[M]'),c,tail(p,y,extra)]);
    case 'SIST02':return join([a,t,c,tail(esc(s.city||''),esc(s.pub||''),y,extra)]);
    default:return cstyle.startsWith('GOST')?join([a,t,c,p&&p+', '+y||y,extra],'. – '):join([a,i,c,tail(p,y,extra)]);
  }
}
const bibHTML=title=>{const l=bibList();return (title?`<p><b>${esc(title)}</b></p>`:'')+(l.length?l.map((s,i)=>`<p style="padding-left:36px;text-indent:-36px">${bibEntry(s,i+1)}</p>`).join(''):'<p><i>Belum ada sumber</i></p>');};
function refreshCites(){
  page.querySelectorAll('.cite').forEach(c=>{const s=src.find(x=>x.id===c.dataset.src);if(s)c.textContent=fmtCite(s);});
  page.querySelectorAll('.bib').forEach(b=>{const h=b.querySelector(':scope>p>b');b.innerHTML=bibHTML(h&&h.textContent);});
}
/* jenis sumber dan bidang daftar pustakanya, seperti Word */
const SF={title:'Judul',year:'Tahun',month:'Bulan',day:'Hari',city:'Kota',pub:'Penerbit',box:'Judul Buku',jour:'Nama Jurnal',per:'Judul Berkala',conf:'Nama Publikasi Konferensi',site:'Nama Situs Web',pages:'Halaman',url:'URL',vol:'Volume',issue:'Nomor',ed:'Edisi',editor:'Editor',note:'Keterangan'};
const SRCTY=[['book','Buku','title year city pub'],['sect','Bagian Buku','title box year pages city pub'],['jour','Artikel Jurnal','title jour year pages'],['per','Artikel dalam Berkala','title per year month day pages'],['conf','Prosiding Konferensi','title conf year pages city pub'],['rep','Laporan','title year pub city'],
  ['web','Situs Web','title site year month day url'],['webdoc','Dokumen dari Situs Web','title site year month day url'],['elec','Sumber Elektronik','title year month day city pub'],['art','Karya Seni','title year city pub'],['sound','Rekaman Suara','title year city pub'],['perf','Pertunjukan','title year month day city'],['film','Film','title year city pub'],['intv','Wawancara','title year month day city'],['pat','Paten','title year month day'],['case','Kasus Hukum','title year month day city'],['misc','Lain-lain','title year month day city pub']];
const SLANG=['Default','Mandarin (Tiongkok)','Mandarin (Taiwan)','Inggris (Amerika Serikat)','Indonesia'];
const phName=()=>{let n=1;while(src.some(s=>s.tag==='Placeholder'+n))n++;return 'Placeholder'+n;};
function holdCiteSel(){const g=getSelection(),r=g.rangeCount&&page.contains(g.anchorNode)?g.getRangeAt(0).cloneRange():null;return()=>{page.focus();if(r){g.removeAllRanges();g.addRange(r);}};}
function putCite(x,back){back&&back();exec('insertHTML',`<span class="cite" data-src="${x.id}">${fmtCite(x)}</span>&nbsp;`);}
/* popup Edit Nama: daftar pengarang (Belakang, Depan Tengah) */
function nameDlg(val,done){
  const list=val.split(';').map(x=>x.trim()).filter(Boolean);let cur=-1;
  const d=dlg('Edit Nama',`<b>Tambah nama</b>${[['l','Belakang:'],['f','Depan:'],['m','Tengah:']].map(([k,n])=>`<div class="r"><span>${n}</span><input class="${k}" aria-label="${n}"></div>`).join('')}<div class="rt"><button type="button" class="add" disabled>Tambah</button></div><b>Nama</b><div class="nm2"><select size="5" aria-label="Nama"></select><div><button type="button" class="up">Naik</button><button type="button" class="dn">Turun</button><button type="button" class="rm">Hapus</button></div></div>`,
    ()=>{if(!q('.add').disabled)add();done(list.join('; '));});
  d.querySelector('.dg').classList.add('csrc','enm');
  const q=s=>d.querySelector(s),box=q('select');
  const draw=()=>{box.innerHTML=list.map(n=>`<option>${esc(n)}</option>`).join('');box.selectedIndex=cur;
    q('.up').disabled=cur<1;q('.dn').disabled=cur<0||cur>=list.length-1;q('.rm').disabled=cur<0;q('.add').disabled=!['.l','.f','.m'].some(k=>q(k).value.trim());};
  const add=()=>{const[l,f,m]=['.l','.f','.m'].map(k=>q(k).value.trim().replace(/;/g,'')),r=[f,m].filter(Boolean).join(' '),n=l&&r?l+', '+r:l||r;if(n){list.push(n);cur=list.length-1;}['.l','.f','.m'].forEach(k=>q(k).value='');draw();q('.l').focus();};
  const move=k=>{[list[cur],list[cur+k]]=[list[cur+k],list[cur]];cur+=k;draw();};
  q('.db').oninput=e=>{if(e.target!==box)draw();};
  q('.add').onclick=add;box.onchange=()=>{cur=box.selectedIndex;draw();};
  q('.up').onclick=()=>move(-1);q('.dn').onclick=()=>move(1);q('.rm').onclick=()=>{list.splice(cur,1);cur=Math.min(cur,list.length-1);draw();};
  draw();
}
/* popup Buat Sumber / Edit Sumber */
function srcDlg(old,done){
  const v={type:'book',lang:'Default',...old};let tagUbah=!!(old&&old.tag);
  const d=dlg(old?'Edit Sumber':'Buat Sumber',`<div class="top"><div class="r"><span>Jenis Sumber</span><select class="ty">${SRCTY.map(([k,n])=>`<option value="${k}">${n}</option>`).join('')}</select></div><div class="r"><span>Bahasa</span><select class="lg">${SLANG.map(n=>`<option>${n}</option>`).join('')}</select></div></div><fieldset><legend></legend><div class="r"><span>Pengarang</span><div class="au"><input data-k="author" aria-label="Pengarang"><button type="button" class="ed">Edit</button></div></div><div class="r"><span></span><div class="au"><span class="ck"><input type="checkbox" class="corp" aria-label="Pengarang Lembaga"> Pengarang Lembaga</span><input class="cn" aria-label="Nama lembaga"></div></div><div class="fl"></div></fieldset><div class="ck"><input type="checkbox" class="all" aria-label="Tampilkan semua bidang"> Tampilkan Semua Bidang Daftar Pustaka</div><div class="tg">Nama tag<input class="tag" aria-label="Nama tag"></div>`,()=>{
    read();v.corp=q('.corp').checked;v.author=(v.corp?q('.cn'):q('[data-k=author]')).value.trim();v.tag=q('.tag').value.trim()||phName();
    if(!v.author&&!v.title){toast('Isi pengarang atau judul');return false;}
    delete v.ph;let x=old;if(x){delete x.ph;delete x.corp;Object.assign(x,v);}else{x={...v,id:'s'+Date.now().toString(36)};src.push(x);}
    upsert(master,x);saveSrc();done&&done(x);
  });
  d.querySelector('.dg').classList.add('csrc');
  const q=s=>d.querySelector(s),read=()=>d.querySelectorAll('[data-k]').forEach(i=>v[i.dataset.k]=i.value.trim());
  const fields=()=>{const base=SRCTY.find(t=>t[0]===v.type)[2].split(' '),ks=q('.all').checked?[...new Set([...base,...Object.keys(SF)])]:base;
    q('.fl').innerHTML=ks.map(k=>`<div class="r"><span>${SF[k]}</span><input data-k="${k}" value="${attr(v[k]||'')}" aria-label="${SF[k]}"></div>`).join('');};
  const corp=()=>{const on=q('.corp').checked;q('.cn').disabled=!on;q('[data-k=author]').disabled=q('.ed').disabled=on;};
  const autoTag=()=>{if(tagUbah)return;const a=(q('.corp').checked?q('.cn'):q('[data-k=author]')).value.trim(),y=(q('[data-k=year]')||{}).value||'';q('.tag').value=a?a.replace(/[^\p{L}\p{N}]/gu,'').slice(0,3)+y.slice(-2):phName();};
  q('legend').textContent='Bidang Daftar Pustaka untuk '+cstyle;
  q('.ty').value=v.type;q('.lg').value=v.lang;q('.corp').checked=!!v.corp;q(v.corp?'.cn':'[data-k=author]').value=v.author||'';q('.tag').value=v.tag||phName();
  fields();corp();
  q('.ty').onchange=e=>{read();v.type=e.target.value;fields();};q('.lg').onchange=e=>v.lang=e.target.value;
  q('.all').onchange=()=>{read();fields();};q('.corp').onchange=()=>{corp();autoTag();};
  q('.db').addEventListener('input',e=>{if(e.target.matches('.tag'))tagUbah=true;else autoTag();});
  q('.ed').onclick=()=>nameDlg(q('[data-k=author]').value,n=>{q('[data-k=author]').value=n;autoTag();});
}
/* popup Nama Placeholder */
function phDlg(){
  const back=holdCiteSel(),d=dlg('Nama Placeholder',`<p>Ketik nama tag sumber. Informasi lain dapat ditambahkan nanti dengan mengetuk Edit di Kelola Sumber.</p><input class="tag" aria-label="Nama tag">`,()=>{
    const tag=q.value.trim();if(!tag)return false;
    let x=src.find(s=>s.tag===tag);if(!x){x={id:'s'+Date.now().toString(36),tag,ph:true};src.push(x);saveSrc();}
    d.remove();putCite(x,back);
  });
  d.querySelector('.dg').classList.add('csrc','phn');
  const q=d.querySelector('.tag');q.value=phName();q.focus();q.select();
}
const srcLabel=s=>s.ph?s.tag:`${A(s)} (${s.year||'t.t.'}) — ${s.title||''}`;
/* Daftar Utama (semua dokumen) dan Daftar Saat Ini (src) */
const master=store.get('srcm',[]);
const saveSrc=()=>{store.set('src',src);store.set('srcm',master);};
const upsert=(list,x)=>{const i=list.findIndex(s=>s.id===x.id);if(i<0)list.push({...x});else list[i]={...x};};
/* membaca berkas Sources.xml milik Word */
function readSources(xml){
  const all=(e,n)=>[...e.getElementsByTagNameNS('*',n)],txt=(e,n)=>{const x=[...e.children].find(c=>c.localName===n);return x?x.textContent.trim():'';};
  const TY={Book:'book',BookSection:'sect',JournalArticle:'jour',ArticleInAPeriodical:'per',ConferenceProceedings:'conf',Report:'rep',InternetSite:'web',DocumentFromInternetSite:'webdoc',ElectronicSource:'elec',Art:'art',SoundRecording:'sound',Performance:'perf',Film:'film',Interview:'intv',Patent:'pat',Case:'case'};
  return all(new DOMParser().parseFromString(xml,'text/xml'),'Source').map((e,i)=>{
    const corp=all(e,'Corporate')[0],au=all(e,'Person').map(p=>[txt(p,'Last'),[txt(p,'First'),txt(p,'Middle')].filter(Boolean).join(' ')].filter(Boolean).join(', ')).join('; ');
    const x={id:'s'+Date.now().toString(36)+i,type:TY[txt(e,'SourceType')]||'misc',tag:txt(e,'Tag'),author:corp?corp.textContent.trim():au,corp:!!corp};
    for(const[k,n]of Object.entries({title:'Title',year:'Year',month:'Month',day:'Day',city:'City',pub:'Publisher',box:'BookTitle',jour:'JournalName',per:'PeriodicalTitle',conf:'ConferenceName',site:'InternetSiteTitle',pages:'Pages',url:'URL',vol:'Volume',issue:'Issue',ed:'Edition'}))x[k]=txt(e,n);
    return x;});
}
function sources(){
  src.forEach(s=>{if(!s.ph&&!master.some(m=>m.id===s.id))master.push({...s});});
  let pick=null; /* [daftar, id] */
  const SORT=[['author','Urutkan menurut Pengarang'],['tag','Urutkan menurut Tag'],['title','Urutkan menurut Judul'],['year','Urutkan menurut Tahun']];
  const d=dlg('Kelola Sumber',`<div class="sm-sr"><span>Cari:</span><input class="sm-find" aria-label="Cari"><select class="sm-sort" aria-label="Urutkan">${SORT.map(([k,n])=>`<option value="${k}">${n}</option>`).join('')}</select></div>
<div class="sm-cols"><div class="sm-col"><div class="sm-hd"><span>Sumber tersedia di:<br>Daftar Utama</span><button class="sm-browse">Telusuri…</button></div><div class="sm-lb" data-l="m" role="listbox" aria-label="Daftar Utama"></div></div>
<div class="sm-mid"><button class="sm-copy">Salin -&gt;</button><button class="sm-del">Hapus</button><button class="sm-edit">Edit…</button><button class="sm-new">Baru…</button></div>
<div class="sm-col"><div class="sm-hd"><span>Daftar Saat Ini</span></div><div class="sm-lb" data-l="c" role="listbox" aria-label="Daftar Saat Ini"></div><div class="sm-lg"><span>✓</span> sumber yang dikutip<br><span>?</span> sumber placeholder</div></div></div>
<div>Pratinjau (${esc(cstyle)}):</div><div class="sm-pv"></div><input type="file" accept=".xml,text/xml" hidden>`,()=>{refreshCites();},'Tutup');
  d.querySelector('.dg').classList.add('smgr');d.querySelector('.x').hidden=true;
  const q=s=>d.querySelector(s),lists={m:master,c:src};
  const cited=id=>!!page.querySelector(`.cite[data-src="${id}"]`);
  const sel=()=>pick&&lists[pick[0]].find(s=>s.id===pick[1]);
  const draw=()=>{
    const f=q('.sm-find').value.trim().toLowerCase(),k=q('.sm-sort').value;
    for(const L of['m','c']){
      const l=lists[L].filter(s=>!f||[s.author,s.title,s.year,s.tag].join(' ').toLowerCase().includes(f)).sort((x,y)=>String(x[k]||'').localeCompare(String(y[k]||''),'id'));
      q(`[data-l=${L}]`).innerHTML=l.map(s=>`<div role="option" data-id="${s.id}" class="${pick&&pick[0]===L&&pick[1]===s.id?'on':''}"><i>${L==='c'?(s.ph?'?':cited(s.id)?'✓':''):''}</i><span>${esc(k==='tag'?(s.tag||'')+' — '+(s.title||''):srcLabel(s))}</span></div>`).join('');
    }
    const s=sel();if(!s)pick=null;
    q('.sm-copy').disabled=!s||!!s.ph;q('.sm-copy').textContent=pick&&pick[0]==='c'?'<- Salin':'Salin ->';
    q('.sm-edit').disabled=!s;q('.sm-del').disabled=!s||(pick[0]==='c'&&cited(s.id));
    q('.sm-pv').innerHTML=!s?'':s.ph?esc(s.tag):`<p><b>Kutipan:</b> ${esc(fmtCite(src.find(x=>x.id===s.id)||s))}</p><p><b>Entri Daftar Pustaka:</b><br>${bibEntry(s,citeNum(src.find(x=>x.id===s.id))||1)}</p>`;
  };
  q('.sm-find').oninput=draw;q('.sm-sort').onchange=draw;
  q('.sm-cols').onclick=e=>{const r=e.target.closest('[data-id]');if(r){pick=[r.parentNode.dataset.l,r.dataset.id];draw();}};
  q('.sm-copy').onclick=()=>{upsert(lists[pick[0]==='m'?'c':'m'],sel());saveSrc();draw();};
  q('.sm-del').onclick=()=>{const l=lists[pick[0]];l.splice(l.indexOf(sel()),1);pick=null;saveSrc();draw();};
  q('.sm-new').onclick=()=>srcDlg(null,x=>{upsert(master,x);saveSrc();pick=['c',x.id];draw();});
  q('.sm-edit').onclick=()=>{const L=pick[0];srcDlg(sel(),x=>{for(const l of[master,src])if(l.some(s=>s.id===x.id))upsert(l,x);saveSrc();pick=[L,x.id];draw();refreshCites();});};
  const file=q('input[type=file]');
  q('.sm-browse').onclick=()=>file.click();
  file.onchange=async()=>{const f=file.files[0];if(!f)return;const l=readSources(await f.text());file.value='';
    if(!l.length)return toast('Tidak ada sumber di berkas ini');
    l.forEach(x=>{if(!master.some(m=>m.tag===x.tag&&m.title===x.title))master.push(x);});saveSrc();draw();toast(l.length+' sumber dibaca');};
  draw();
}
function cite(){
  const ic=b=>`<svg class="ic" width="16" height="16" viewBox="0 0 16 16" fill="none">${b}</svg>`,
    NEW=ic('<path d="M1.5 2.5h12v11h-12z" stroke="#737373" fill="#fff"/><path d="M6.5 6h5M6.5 8.5h5M6.5 11h5" stroke="#4479b4"/><path d="M4 1v8M0 5h8M1.200 2.200l5.600 5.600M6.800 2.200L1.200 7.800" stroke="#e8a33d" stroke-width="1.300"/>'),
    PH=ic('<path d="M1.5 2.5h9v11h-9z" stroke="#737373" fill="#fff"/><path d="M3.500 5h5M3.500 7.500h3M3.500 10h3" stroke="#737373"/><path d="M9 7.500q0-2.500 2.500-2.500t2.500 2.300q0 1.400-1.300 2.200t-1.200 2M11.500 13v2" stroke="#4479b4" stroke-width="1.700"/>');
  pickMenu([...src.map(x=>({l:srcLabel(x).slice(0,70),x})),{l:'Tambah Sumber Baru…',ic:NEW,k:'new',sep:src.length>0},{l:'Tambah Placeholder Baru…',ic:PH,k:'ph'}],o=>{
    if(o.k==='ph')return phDlg();
    if(o.k==='new'){const back=holdCiteSel();return srcDlg(null,x=>setTimeout(()=>putCite(x,back)));}
    putCite(o.x);
  });
}
function bibPut(title){exec('insertHTML',`<div class="bib">${bibHTML(title)}</div><p><br></p>`);}
function bib(){
  const contoh=[['Chen, Jacky','2003','Kutipan dan Referensi','New York','Contoso Press'],['Haas, Jonathan','2005','Membuat Publikasi Resmi','Boston','Proseware'],['Kramer, James David','2006','Cara Menulis Daftar Pustaka','Chicago','Adventure Works Press']].map(([author,year,title,city,pub])=>({author,year,title,city,pub}));
  const T=['Daftar Pustaka','Referensi','Karya yang Dikutip'],pv=t=>`<span class="tpv bpv"><em>${t}</em>${contoh.map((s,i)=>`<span>${bibEntry(s,i+1)}</span>`).join('')}</span>`;
  openWP(curAnchor,`<div class="pl">Bawaan</div>`+T.map((t,i)=>`<button type="button" class="g" data-t="${i}"><b>${t}</b>${pv(t)}</button>`).join('')+
    `<hr><button type="button" class="c" data-t="ins"><i>${RI.bib}</i>Sisipkan Daftar Pustaka</button><button type="button" class="c" disabled><i>${TOCIC.save}</i>Simpan Pilihan ke Galeri Daftar Pustaka…</button>`,e=>{
    const b=e.target.closest('[data-t]');if(!b)return;closeWP();bibPut(b.dataset.t==='ins'?'':T[+b.dataset.t]);
  });
  const w=$('.wd .wpop');if(w)w.classList.add('tcm');
}


  /* aksi */
  const showFind=()=>{fd.hidden=false;showCount();f1.focus();f1.select();};
  /* tabel: grid pemilih + dialog (sama seperti PowerPoint) */
  function insertTable(r,c){
    r=Math.max(1,Math.min(100,r|0));c=Math.max(1,Math.min(20,c|0));
    const before=new Set(page.querySelectorAll('table'));
    exec('insertHTML','<table style="width:100%;table-layout:fixed">'+('<tr>'+'<td><br></td>'.repeat(c)+'</tr>').repeat(r)+'</table><p><br></p>');
    const t=[...page.querySelectorAll('table')].find(x=>!before.has(x)),td=t&&t.querySelector('td');
    if(td){const rg=document.createRange();rg.selectNodeContents(td);rg.collapse(true);const g=getSelection();g.removeAllRanges();g.addRange(rg);}
    if(t)pick(t,true);
  }
  function tablePicker(){
    const a=curAnchor;if(!a)return;let g='';
    for(let i=0;i<80;i++)g+=`<i data-r="${Math.floor(i/10)+1}" data-c="${i%10+1}"></i>`;
    openWP(a,`<div class="tbg"><div class="lb">Sisipkan Tabel</div><div class="gr">${g}</div></div><hr><div class="mi" data-tb="dlg"><span>${WI.table.replace('class="ic"','class="ic"')} Sisipkan Tabel…</span></div>${[['draw',XI.draw+' Gambar Tabel'],['conv',XI.conv+' Konversi Teks ke Tabel…'],['xls',XI.sheet+' Lembar Kerja Excel'],['quick',XI.quick+' Tabel Cepat ▸']].map(([k,t])=>`<div class="mi" data-tx="${k}"><span>${t}</span></div>`).join('')}`,e=>{
      const x=e.target.closest('[data-tx]');if(x){const k=x.dataset.tx;closeWP();if(k==='draw')acts.tdraw();else if(k==='conv')textToTable();else if(k==='xls')xlsTable();else{curAnchor=a;quickTables();}return;}
      const i=e.target.closest('i[data-r]');if(i){closeWP();insertTable(+i.dataset.r,+i.dataset.c);return;}
      if(e.target.closest('[data-tb]')){closeWP();tableDlg();}});
    if(!wp||wp._o!==a)return;
    const cells=[...wp.querySelectorAll('i[data-r]')],lb=wp.querySelector('.lb');
    const hov=e=>{const i=e.target.closest('i[data-r]');if(!i)return;const r=+i.dataset.r,c=+i.dataset.c;
      cells.forEach(x=>x.classList.toggle('on',+x.dataset.r<=r&&+x.dataset.c<=c));lb.textContent=c+' x '+r+' Tabel';};
    wp.addEventListener('mouseover',hov);wp.addEventListener('pointerdown',hov);
  }
  function tableDlg(){
    const d=dlgTetap('Sisipkan Tabel','<label>Jumlah kolom (1–20): <input type="text" inputmode="numeric" class="tc" value="5"></label><label>Jumlah baris (1–100): <input type="text" inputmode="numeric" class="tr" value="4"></label>',d=>{
      const c=parseInt(d.querySelector('.tc').value,10),r=parseInt(d.querySelector('.tr').value,10);
      if(!(c>=1&&r>=1)){toast('Masukkan angka yang valid');return false;}insertTable(r,c);});
    d.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();d.querySelector('.ok').click();}else if(e.key==='Escape')d.remove();});
    const f=d.querySelector('.tc');f.focus();f.select();
  }
  /* ===== rumus: sisip / edit (word/eqedit.js dimuat saat pertama dipakai) ===== */
  let eqc=null;
  const eqLoad=async()=>{
    if(!eqc){
      await lib('omml',()=>window.WordMath);await lib('eqedit',()=>window.WordEq);
      eqc=window.WordEq.attach({host:$('.wd'),page,focus,refresh,stats,toast});
    }
    return eqc;
  };
  const eqFail=e=>toast('Editor rumus gagal dimuat: '+e.message);
  function panduan(){
    const cur=$$('[data-pane]').find(p=>!p.hidden),tab=cur?cur.dataset.pane:'home',rows=[],seen=new Set();
    const add=(box,pane)=>box.querySelectorAll('button[data-a],button[data-dd],[data-cp],label.nl input[data-s]').forEach(b=>{
      const full=b.dataset.a||b.dataset.dd||b.dataset.cp||b.dataset.s,k=full.split(':')[0],txt=PANDUAN[k];
      /* tombol sejenis (mis. 10 gaya, 3 tingkat zoom) cukup satu baris */
      const id=['style','zoom','zoomd','rtheme','ss'].includes(k)?k:full;
      if(!txt||seen.has(pane+id))return;seen.add(pane+id);
      const host=b.closest('label.nl,[data-cp]')||b,svg=host.querySelector('svg');
      const nm=k==='style'?'Gaya':k==='ss'?'Gaya dokumen':k==='zoom'||k==='zoomd'?'Zoom':k==='rtheme'?'Tema baca':(b.title||host.title||b.textContent.trim()).replace(/<br>/g,' ');
      rows.push(`<div class="pg-row" data-p="${pane}"${pane===tab?'':' hidden'}><i>${svg?svg.outerHTML:''}</i><div><b>${esc(nm)}</b><br>${txt}</div></div>`);});
    $$('[data-pane]').forEach(p=>add(p,p.dataset.pane));add($('.qat'),tab);
    const d=dlg('Panduan menu','<input type="text" class="cari" placeholder="Cari menu di semua tab…"><div class="pg-list">'+rows.join('')+'</div>',()=>true,'Tutup');
    d.querySelector('.x').hidden=true;d.querySelector('.dg').classList.add('tetap','pdn');
    d.querySelector('.cari').addEventListener('input',e=>{const q=e.target.value.trim().toLowerCase(),shown=new Set();
      d.querySelectorAll('.pg-row').forEach(r=>{const t=r.textContent;r.hidden=q?!t.toLowerCase().includes(q)||shown.has(t):r.dataset.p!==tab;if(q&&!r.hidden)shown.add(t);});});
  }
  /* --- grup Paragraf: urutkan, spasi, arsiran, garis tepi, tata letak Asia --- */
  const pdirty=()=>{sched();page.dispatchEvent(new Event('input',{bubbles:true}));};
  const each=fn=>{const bl=blocks();if(!bl.length)return toast('Letakkan kursor di paragraf dulu');bl.forEach(fn);pdirty();};
  const menuOf=list=>pickMenu(list.map(([l,f,ic,sep])=>({l,f,ic,sep})),o=>o.f());
  const SO={sep:'tab',other:'-',cs:false,lang:'id-ID'};
  function sortDlg(){
    focus();const s=getSelection();if(!s.rangeCount)return toast('Letakkan kursor di dokumen dulu');
    let n=s.anchorNode;n=n.nodeType===3?n.parentElement:n;
    const cell=n.closest('td,th'),tb=cell&&page.contains(cell)?cell.closest('table'):null;
    let items;
    if(tb){
      if(allCells(tb).some(c=>c.rowSpan>1))return toast('Tidak bisa mengurutkan sel gabungan');
      items=tRows(tb);
    }else{
      let bl=blocks();
      if(s.isCollapsed&&bl[0]){const p=bl[0].parentNode;bl=[...p.children].filter(e=>e.matches('p,h1,h2,h3,li,blockquote')&&!e.classList.contains('pgap'));}
      items=bl.filter(b=>b.parentNode===bl[0].parentNode&&b.textContent.replace(/\u200b/g,'').trim());
    }
    if(items.length<2)return toast('Minimal 2 baris untuk diurutkan');
    const sep=()=>SO.sep==='tab'?'\t':SO.sep==='semi'?';':(SO.other||'-');
    const fields=r=>tb?[...r.cells].map(c=>c.textContent):r.textContent.split(sep());
    const ncol=()=>Math.max(...items.map(r=>fields(r).length));
    const radios=(name,a,b,on)=>`<div class="sr"><label><input type="radio" name="${name}" value="0"${on?'':' checked'}> ${a}</label><label><input type="radio" name="${name}" value="1"${on?' checked':''}> ${b}</label></div>`;
    const key=(i,t)=>`<fieldset data-k="${i}"><legend>${t}</legend><div class="sk"><select class="by" aria-label="${t}"></select><label class="ty">Jenis: <select class="type"><option value="t">Teks</option><option value="n">Angka</option><option value="d">Tanggal</option></select></label>${radios('sdir'+i,'Naik','Turun')}</div></fieldset>`;
    const hasHdr=!!(tb&&(tb.dataset.hdr||items[0].querySelector('th')));
    const open=(title,body,ok,extra)=>{
      const d=document.createElement('div');d.className='ov';
      d.innerHTML=`<div class="dg sdg" role="dialog" aria-label="${title}"><div class="sh"><h3>${title}</h3><button class="cl" aria-label="Tutup">×</button></div><div class="popb">${body}</div><div class="sf">${extra||''}<span></span><button class="ok">OK</button><button class="x">Batal</button></div></div>`;
      $('.wd').appendChild(d);d.querySelector('.x').onclick=d.querySelector('.cl').onclick=()=>d.remove();
      d.querySelector('.ok').onclick=()=>{ok(d);d.remove();};return d;
    };
    const d=open('Urutkan Teks',key(0,'Urutkan menurut')+key(1,'Lalu menurut')+key(2,'Lalu menurut')+`<fieldset><legend>Daftar saya memiliki</legend>${radios('shdr','Tanpa baris judul','Baris judul',hasHdr)}</fieldset>`,apply,'<button class="op">Opsi…</button>');
    const q=x=>d.querySelector(x),sets=[...d.querySelectorAll('[data-k]')],hdr=()=>q('[name=shdr]:checked').value==='1';
    function fill(){
      const c=ncol(),head=hdr()?fields(items[0]):[];
      const cols=Array.from({length:tb||c>1?c:0},(_,i)=>[i,(head[i]||'').trim().slice(0,30)||(tb?'Kolom ':'Bidang ')+(i+1)]);
      sets.forEach((f,k)=>{
        const by=f.querySelector('.by'),old=by.value;
        const list=k?[['','(tidak ada)'],...cols]:tb?cols:[['p','Paragraf'],...cols];
        by.innerHTML=list.map(([v,l])=>`<option value="${v}">${esc(l)}</option>`).join('');
        if(list.some(o=>String(o[0])===old))by.value=old;
      });
      state();
    }
    function state(){
      let off=false;
      sets.forEach((f,k)=>{
        const by=f.querySelector('.by');
        if(k){const p=sets[k-1].querySelector('.by').value;off=off||p===''||p==='p';}
        by.disabled=off;if(off)by.value='';
        f.querySelectorAll('.type,input').forEach(e=>e.disabled=off||(k>0&&by.value===''));
      });
    }
    d.addEventListener('change',e=>{if(e.target.name==='shdr')fill();else state();});
    q('.op').onclick=()=>{
      const r=(v,l)=>`<label><input type="radio" name="ssep" value="${v}"${SO.sep===v?' checked':''}> ${l}</label>`;
      open('Opsi Pengurutan',`<fieldset${tb?' disabled':''}><legend>Pisahkan bidang pada</legend>${r('tab','Tab')}${r('semi','Titik koma')}<div class="so">${r('other','Lainnya:')}<input type="text" class="oth" maxlength="1" value="${attr(SO.other)}"></div></fieldset><fieldset><legend>Opsi pengurutan</legend><label class="dis"><input type="checkbox" disabled> Urutkan kolom saja</label><label><input type="checkbox" class="cs"${SO.cs?' checked':''}> Peka huruf besar/kecil</label></fieldset><fieldset><legend>Bahasa pengurutan</legend><select class="lang"><option value="id-ID">Indonesia</option><option value="en-US">English (United States)</option></select></fieldset>`,o=>{
        SO.sep=o.querySelector('[name=ssep]:checked').value;SO.other=o.querySelector('.oth').value||'-';SO.cs=o.querySelector('.cs').checked;SO.lang=o.querySelector('.lang').value;fill();
      }).querySelector('.lang').value=SO.lang;
    };
    fill();
    function num(v){
      v=v.replace(SO.lang==='id-ID'?/\./g:/,/g,'').replace(',','.');
      const m=v.match(/-?\d+(\.\d+)?/);return m?+m[0]:-Infinity;
    }
    function date(v){
      v=v.trim();let m=v.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
      if(m){const us=SO.lang==='en-US';return new Date(m[3].length<3?2000+ +m[3]:+m[3],(us?m[1]:m[2])-1,us?m[2]:m[1]).getTime();}
      const bln=['januari','februari','maret','april','mei','juni','juli','agustus','september','oktober','november','desember'];
      m=v.toLowerCase().match(/^(\d{1,2})\s+([a-z]+)\s+(\d{4})$/);
      if(m){const i=bln.findIndex(b=>b.startsWith(m[2]));if(i>=0)return new Date(+m[3],i,+m[1]).getTime();}
      const t=Date.parse(v);return isNaN(t)?-Infinity:t;
    }
    function apply(){
      const keys=sets.map(f=>({by:f.querySelector('.by').value,type:f.querySelector('.type').value,dir:f.querySelector('input:checked').value==='1'?-1:1})).filter(k=>k.by!=='');
      const col=new Intl.Collator(SO.lang,SO.cs?{sensitivity:'variant',caseFirst:'upper'}:{sensitivity:'base'});
      const val=(r,k)=>(k.by==='p'?r.textContent:fields(r)[+k.by]||'').replace(/\u200b/g,'').trim();
      const rows=items.slice(hdr()?1:0),slots=rows.map(r=>{const m=document.createComment('');r.before(m);return m;});
      [...rows].sort((a,b)=>{
        for(const k of keys){
          const x=val(a,k),y=val(b,k),f=k.type==='n'?num:k.type==='d'?date:null;
          const c=f?(f(x)>f(y)?1:f(x)<f(y)?-1:0):col.compare(x,y);
          if(c)return c*k.dir;
        }
        return 0;
      }).forEach((r,i)=>slots[i].replaceWith(r));
      if(tb&&hdr())tb.dataset.hdr='1';
      pdirty();
    }
  }
  const PSIDES=['Top','Right','Bottom','Left'],PLINE='1px solid #000';
  function shadeCells(){
    focus();const marked=[...page.querySelectorAll('.csel')];if(marked.length)return marked;
    const s=getSelection();if(!s.rangeCount)return[];
    let c=[...page.querySelectorAll('td,th')].filter(x=>s.containsNode(x,true)&&!x.querySelector('table'));
    if(!c.length){let n=s.anchorNode;n=n.nodeType===3?n.parentElement:n;const x=n.closest('td,th');if(x&&page.contains(x))c=[x];}
    return c;
  }
  function shadeMenu(){
    const set=c=>{const t=shadeCells();if(!t.length)return each(b=>b.style.background=c);t.forEach(x=>x.style.background=c);pdirty();};
    const x=shadeCells()[0]||blocks()[0],bg=x?x.style.backgroundColor:'',m=bg.match(/[\d.]+/g),none=!bg||bg==='transparent'||(m&&m.length>3&&!+m[3]);
    const hex=!none&&m?'#'+m.slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join(''):'';
    openWP(curAnchor,WordPal({attr:c=>`data-c="${c}"`,cur:hex,none:{attr:'data-c=""',on:none},more:WordPalMore('','<input type="color" hidden>')}),e=>{
      const b=e.target.closest('[data-c]');if(b){closeWP();set(b.dataset.c);}});
    const i=wp&&wp.querySelector('input[type=color]');if(i)i.onchange=()=>{closeWP();set(i.value);};
  }
  function wrapSel(make){
    focus();const s=getSelection();if(!s.rangeCount||s.isCollapsed)return toast('Blok teksnya dulu');
    const r=s.getRangeAt(0),t=r.toString();if(t.includes('\n')||r.cloneContents().querySelector('p,li,h1,h2,h3,table'))return toast('Blok teks dalam satu paragraf saja');
    const html=make(t);if(html){exec('insertHTML',html);pdirty();}
  }
  const ib='display:inline-block;vertical-align:middle;';
  const stack=(a,b,size)=>`<span contenteditable="false" style="${ib}text-align:center;font-size:${size};line-height:1.05">${esc(a)}<br>${esc(b)}</span>&#8203;`;
  const halves=t=>{const a=[...t],n=Math.ceil(a.length/2);return[a.slice(0,n).join(''),a.slice(n).join('')];};
  function scale(p){wrapSel(t=>{
    if(p===100)return esc(t);
    const m=document.createElement('span');m.textContent=t;m.style.whiteSpace='pre';getSelection().anchorNode.parentElement.appendChild(m);const w=m.offsetWidth;m.remove();
    return `<span style="display:inline-block;white-space:pre;transform:scaleX(${p/100});transform-origin:left;margin-right:${Math.round(w*(p/100-1))}px">${esc(t)}</span>&#8203;`;});}
  const AI=b=>`<svg viewBox="0 0 24 24" width="22" height="22" style="flex:none" aria-hidden="true" fill="none" stroke="#444" stroke-width="1.5" font-family="Calibri,Carlito,sans-serif">${b}</svg>`;
  const AT=(x,y,z,t)=>`<text x="${x}" y="${y}" font-size="${z}" text-anchor="middle" fill="#444" stroke="none">${t}</text>`;
  const AARR='<path d="M5 5h14M8 2L5 5l3 3M16 2l3 3-3 3" stroke="#2b579a"/>';
  const AIC={hv:AI(AT(12,9,10,'123')+AT(12,21,10,'4')),
    comb:AI(AT(12,11,12,'ab')+AT(12,21,12,'cd')),
    two:AI('<path d="M6 4C3 8 3 16 6 20M18 4c3 4 3 12 0 16"/>'+AT(12,11,10,'ab')+AT(12,19,10,'cd')),
    fit:AI(AARR+'<path d="M4 12h16M4 16h16M4 20h16"/>'),
    scale:AI(AARR+AT(12,22,17,'A'))};
  const asianMenu=()=>{const a=curAnchor;menuOf([
    ['Horizontal dalam Vertikal',()=>wrapSel(t=>`<span style="${ib}writing-mode:vertical-rl;transform:rotate(180deg)">${esc(t)}</span>&#8203;`),AIC.hv],
    ['Gabungkan Karakter (maks. 6)',()=>wrapSel(t=>[...t].length>6?void toast('Maksimal 6 karakter'):stack(...halves(t),'.5em')),AIC.comb],
    ['Dua Baris dalam Satu',()=>wrapSel(t=>stack(...halves(t),'.55em')),AIC.two],
    ['Paskan Teks…',()=>wrapSel(t=>{const cm=parseFloat((prompt('Lebar teks (cm)','5')||'').replace(',','.'));if(!(cm>0))return;
      return `<span style="display:inline-block;width:${cm}cm;text-align:justify;text-align-last:justify;text-justify:inter-character">${esc(t)}</span>&#8203;`;}),AIC.fit],
    ['Skala Karakter ▶',()=>{curAnchor=a;menuOf([200,150,100,90,80,66,50,33].map(p=>[p+'%',()=>scale(p)]));},AIC.scale]
  ]);};
  const paraActs={
    asian:asianMenu,pshade:shadeMenu,
    psort(){sortDlg();},
    pdist(){each(b=>{b.style.textAlign='justify';b.style.textAlignLast='justify';});},
    lsp(){const has=k=>{const b=blocks()[0];return b&&parseFloat(getComputedStyle(b)[k])>0;},sp=(k,l)=>{const on=has(k);return[(on?'Hapus':'Tambah')+' Spasi '+l+' Paragraf',()=>each(b=>b.style[k]=on?'0pt':'12pt')];};
      menuOf([...['1','1.15','1.5','2','2.5','3'].map(v=>[(v.includes('.')?v:v+'.0').replace('.',','),()=>each(b=>b.style.lineHeight=v)]),[...sp('marginTop','Sebelum'),'',1],sp('marginBottom','Sesudah')]);}
  };
  const acts={
    ...paraActs,
    griddlg(){
      const n=(k,l,v,off)=>`<label>${l}<input data-g="${k}" type="number" step="0.01" min="0.1" value="${v}"${off?' disabled':''}></label>`,c=(k,l,v,off)=>`<label class="ck"><input data-g="${k}" type="checkbox"${v?' checked':''}${off?' disabled':''}>${l}</label>`,x=store.get('gcm',.32);
      const d=dlgTetap('Kisi dan Panduan',`<style>.gg h4{margin:10px 0 4px;border-bottom:1px solid #ddd}.gg label{display:flex;gap:8px;align-items:center;justify-content:space-between}.gg label.ck{justify-content:flex-start!important}.gg input[type=number]{width:90px}</style><div class="gg"><h4>Panduan perataan</h4>${c('gd','Tampilkan panduan perataan',guides)}${c('','Panduan halaman',1,1)}${c('','Panduan margin',1,1)}${c('','Panduan paragraf',1,1)}
<h4>Penempelan objek</h4>${c('','Tempelkan objek ke objek lain',0,1)}<h4>Setelan kisi</h4>${n('x','Jarak mendatar (cm):',x)}${n('y','Jarak vertikal (cm):',store.get('gcmy',x))}
<h4>Titik asal kisi</h4>${c('','Gunakan margin',1,1)}<h4>Tampilkan kisi</h4>${c('show','Tampilkan garis kisi di layar',page.classList.contains('grid'))}${n('','Vertikal setiap:',1,1)}${n('','Mendatar setiap:',1,1)}${c('','Tempelkan ke kisi saat garis tidak tampil',0,1)}<button data-def>Jadikan Default</button></div>`,save);
      const g=k=>d.querySelector(`[data-g=${k}]`);
      function save(){const a=Math.max(.1,+g('x').value||.32),b=Math.max(.1,+g('y').value||a);store.set('gcm',a);store.set('gcmy',b);guides=g('gd').checked;page.style.setProperty('--grid',a*37.795+'px');page.style.setProperty('--gridy',b*37.795+'px');page.classList.toggle('grid',g('show').checked);}
      d.querySelector('[data-def]').onclick=()=>{save();store.set('gdef',{guides,show:g('show').checked});toast('Setelan kisi dijadikan default');};
    },
    pgdlg(tab){
      const gridDlg=()=>acts.griddlg();
      const f=v=>(v/37.795).toFixed(2).replace('.',',')+' cm',num=t=>Math.max(0,parseFloat(String(t).replace(',','.'))||0)*37.795;
      const gut=cfg.gut||0,gp=cfg.gutPos||'l',base=[...cfg.m];base[gp==='t'?0:3]-=gut;
      const inp=(k,l,v)=>`<label>${l}<input data-k="${k}" inputmode="decimal" value="${f(v)}" data-v="${v}"></label>`;
      const spn=(k,l,v)=>`<label>${l}<span class="pgspin"><input data-k="${k}" inputmode="decimal" value="${v?f(v):'0 cm'}" data-v="${v}"><span><button type="button" data-sp="${k}" data-d="1">▲</button><button type="button" data-sp="${k}" data-d="-1">▼</button></span></span></label>`;
      const gsp=(k,v,min,step)=>`<span class="pgspin"><input data-k="${k}" inputmode="decimal" value="${v}"><span><button type="button" data-gs="${k}" data-d="${step}" data-min="${min}">▲</button><button type="button" data-gs="${k}" data-d="${-step}" data-min="${min}">▼</button></span></span>`;
      const sel=(k,l,o,c)=>`<label>${l}<select data-k="${k}">${o.map(([v,n,x])=>`<option value="${v}"${v===c?' selected':''}${x?' disabled':''}>${n}</option>`).join('')}</select></label>`;
      const apl=sel('apply','Terapkan ke:',[['all','Seluruh dokumen'],['fwd','Dari titik ini (belum tersedia)',1]],'all');
      const tepat=k=>PSIZE[k]&&PSIZE[k].slice(1).map(v=>v*37.795);   /* tanpa pembulatan piksel: A4 tampil 21 cm */
      const[cw,ch]=tepat(cfg.size)||[cfg.cw,cfg.ch];
      const hfd=cfg.hfd||[47.24,47.24],rad=(k,v,n,c)=>`<label class="rd"><input type="radio" name="pg-${k}" value="${v}"${c?' checked':''}>${n}</label>`;
      const d=dlgTetap('Penataan Halaman',`<style>.pgs .cl{display:grid;grid-template-columns:70px 66px 36px 36px 76px;gap:4px;align-items:center}.pgs .cl .pgspin input{width:100%;min-width:0}.pgs input:disabled,.pgs button:disabled{color:#999!important;background:#f3f3f3}.pgs .dp{margin:6px 0 0 auto;width:max-content}.pgs .tf{display:grid;grid-template-columns:70px 1fr;gap:6px;align-items:start}.pgs .tf>div{display:flex;flex-direction:column;gap:4px}.pgs .tf .pgspin input{width:60px}.pgs label.rd,.pgs label.ck{justify-content:flex-start}.pgs input[type=radio],.pgs input[type=checkbox]{width:auto}.pgs{padding-bottom:6px}.pgs .edge{display:flex;justify-content:space-between;align-items:center;margin-top:6px}.pgs .edge>div{display:flex;flex-direction:column;gap:6px}.pgs .edge label{gap:8px}.pgs .edge .pgspin input{width:88px}.pgs .wh{display:grid;grid-template-columns:60px 140px;gap:6px;align-items:center;margin-top:6px}.pgs .pgspin{display:flex}.pgs .pgspin input{width:118px}.pgs .pgspin>span{display:flex;flex-direction:column}.pgs .pgspin button{height:50%!important;min-height:0;width:22px;padding:0;font-size:8px;line-height:1;border:1px solid #bbb;background:#f3f3f3;color:#222}.pgs .src{display:grid;grid-template-columns:1fr 1fr;gap:12px}.pgs .src select{display:block;width:100%!important;height:130px;margin-top:4px}.pgs nav{display:flex;border-bottom:1px solid #ccc}.pgs nav button{padding:7px 12px;background:none;border:0;color:#222}.pgs nav button.on{border-bottom:2px solid #2b579a}.pgs h4{margin:10px 0 6px;border-bottom:1px solid #ddd}.pgs .g{display:grid;grid-template-columns:1fr 1fr;gap:6px 12px}.pgs label{display:flex;justify-content:space-between;align-items:center;gap:6px}.pgs input,.pgs select{width:110px;min-width:0}.pgs .wide{width:200px}.pgs .or{display:flex;gap:16px}.pgs .or>div{display:flex;flex-direction:column;align-items:center;gap:4px}.pgs .or button{height:56px!important;width:70px;padding:0;display:flex;align-items:center;justify-content:center;background:#fff;border:1px solid #bbb}.pgs .or button.on{border:2px solid #2b579a}.pgs .g .pgspin input{width:88px}.pgs .pv{width:80px;margin:6px auto;border:1px solid #222;background:#fff;box-sizing:border-box}.pgs .pv div{height:100%;background:repeating-linear-gradient(#555 0 1px,transparent 1px 5px)}.pgs .b{display:flex;gap:8px;margin-top:8px}.pgs .ar{display:flex;align-items:center;gap:6px;margin-top:8px}.pgs .ar>label{flex:1;min-width:0;white-space:nowrap}.pgs .ar>label select{flex:1;width:auto}.pgs .ar .b{margin:0;gap:6px}.pgs .ar button,.pgs .b button{height:auto!important;min-height:30px;line-height:1.3;white-space:nowrap}.pgs .ar button{padding:4px;font-size:11px}.pgs .ar>label{gap:4px;font-size:11px}.pgs .ar>label select{min-width:122px;font-size:11px}.pgs .ar{gap:4px!important}.pgs .ar .b{gap:4px!important}</style><div class="pgs"><nav><button data-tb="m">Margin</button><button data-tb="p">Kertas</button><button data-tb="l">Tata Letak</button><button data-tb="g">Kisi Dokumen</button></nav>
<section data-s2="m"><h4>Margin</h4><div class="g">${spn('m0','Atas:',base[0])}${spn('m2','Bawah:',base[2])}${spn('m3','Kiri:',base[3])}${spn('m1','Kanan:',base[1])}${spn('gut','Gutter:',gut)}${sel('gp','Posisi gutter:',[['l','Kiri'],['t','Atas']],gp)}</div>
<h4>Orientasi</h4><div class="or"><div><button type="button" data-or="p" aria-label="Tegak"><svg viewBox="0 0 40 40" width="40" height="40"><path d="M7 3h19l7 7v27h-26z M26 3v7h7" fill="#fff" stroke="#222" stroke-width="1.6"/><text x="20" y="28" text-anchor="middle" font-family="serif" font-weight="700" font-size="18" fill="#222">A</text></svg></button><span>Tegak</span></div><div><button type="button" data-or="l" aria-label="Mendatar"><svg viewBox="0 0 40 40" width="40" height="40"><path d="M3 8h27l7 7v19h-34z M30 8v7h7" fill="#fff" stroke="#222" stroke-width="1.6"/><text x="20" y="28" text-anchor="middle" font-family="serif" font-weight="700" font-size="18" fill="#222">A</text></svg></button><span>Mendatar</span></div></div>
<h4>Halaman</h4>${sel('multi','Beberapa halaman:',[['n','Normal'],['mm','Margin cermin (belum tersedia)',1],['2','2 halaman per lembar (belum tersedia)',1],['bf','Lipatan buku (belum tersedia)',1],['rbf','Lipatan buku terbalik (belum tersedia)',1]],'n')}</section>
<section data-s2="p"><h4>Ukuran kertas:</h4><select class="wide" data-k="size">${[...Object.keys(SZ).map(k=>[k,PGN[k]]),['custom','Ukuran khusus']].map(([v,n])=>`<option value="${v}"${v===cfg.size?' selected':''}>${n}</option>`).join('')}</select><div class="wh">${['w','h'].map((k,i)=>`<span>${i?'Tinggi:':'Lebar:'}</span><span class="pgspin">${inp(k,'',i?ch:cw).replace(/<\/?label>/g,'')}<span><button type="button" data-sp="${k}" data-d="1">▲</button><button type="button" data-sp="${k}" data-d="-1">▼</button></span></span>`).join('')}</div>
<h4>Sumber kertas</h4><div class="src">${['Halaman pertama:','Halaman lain:'].map(t=>`<div>${t}<select size="6"><option selected>Baki default</option></select></div>`).join('')}</div></section>
<section data-s2="l"><h4>Section</h4>${sel('sect','Awal section:',[['continuous','Berkesinambungan'],['nextColumn','Kolom baru'],['nextPage','Halaman baru'],['evenPage','Halaman genap'],['oddPage','Halaman ganjil']],cfg.sect||'nextPage')}<label class="ck"><input type="checkbox" disabled>Sembunyikan catatan akhir</label>
<h4>Header dan footer</h4><label class="ck"><input type="checkbox" data-k="hfe"${(cfg.hf||{}).e?' checked':''}>Ganjil dan genap berbeda</label><label class="ck"><input type="checkbox" data-k="hft"${(cfg.hf||{}).t?' checked':''}>Halaman pertama berbeda</label><div class="edge"><span>Dari tepi:</span><div>${spn('hd','Header:',hfd[0])}${spn('fd','Footer:',hfd[1])}</div></div>
<h4>Halaman</h4>${sel('va','Perataan vertikal:',[['top','Atas'],['center','Tengah'],['both','Rata atas-bawah'],['bottom','Bawah']],cfg.va||'top')}</section>
<section data-s2="g"><h4>Aliran teks</h4><div class="tf"><span>Arah:</span><div>${rad('dir','h','Mendatar',cfg.tdir!=='ea')}${rad('dir','v','Vertikal',cfg.tdir==='ea')}</div><span>Kolom:</span>${gsp('cols',cfg.cols,1,1)}</div>
<h4>Kisi</h4><div class="g">${[['n','Tanpa kisi'],['lc','Kisi baris dan karakter'],['l','Hanya kisi baris'],['s','Teks menempel ke kisi karakter']].map(([v,n])=>rad('grid',v,n,(cfg.grid||'n')===v)).join('')}</div>
<h4>Karakter</h4><div class="cl"><span>Per baris:</span>${gsp('cpl','',1,1)}<small data-r="cpl"></small><span>Jarak:</span>${gsp('cp',(cfg.cp||11)+' pt',6,.5)}</div><label class="ck dp"><input type="checkbox" disabled>Gunakan jarak default</label>
<h4>Baris</h4><div class="cl"><span>Per halaman:</span>${gsp('lpp','',1,1)}<small data-r="lpp"></small><span>Jarak:</span>${gsp('lp',(cfg.lp||18)+' pt',8,.5)}</div>
</section>
<h4>Pratinjau</h4><div class="pv"><div></div></div><div class="ar">${apl}<div class="b" data-only="l"><button data-b="ln">Nomor Baris…</button><button data-b="brd">Batas…</button></div><div class="b" data-only="g"><button data-b="grd">Kisi Gambar…</button><button data-b="font">Atur Font…</button></div><button data-b="print" data-only="p">Opsi Cetak…</button></div></div>`,save);
      /* Jadikan Default sebaris dengan Batal/OK, di kiri bawah */
      const bar=d.querySelector('.dbt'),def=bar.querySelector('.x').cloneNode();def.className='';def.dataset.b='def';def.textContent='Jadikan Default';
      def.style.cssText='margin-right:auto';bar.style.display='flex';bar.prepend(def);
      def.style.cssText+=';padding:6px 12px;border:1px solid #bbb;background:#f3f3f3;color:#222';
      const q=k=>d.querySelector(`[data-k=${k}]`),val=k=>{const e=q(k);return e.value===e.defaultValue?+e.dataset.v:num(e.value);};
      let land=cfg.land;
      const pv=()=>{const p=d.querySelector('.pv'),w=val('w'),h=val('h'),W=land?h:w,H=land?w:h,k=80/(W||1),m=[0,1,2,3].map(i=>val('m'+i));m[q('gp').value==='t'?0:3]+=val('gut');p.style.height=H*k+'px';p.style.padding=m.map(v=>v*k+'px').join(' ');d.querySelectorAll('[data-or]').forEach(b=>b.classList.toggle('on',(b.dataset.or==='l')===land));};
      const show=t=>{d.querySelectorAll('[data-s2]').forEach(x=>x.hidden=x.dataset.s2!==t);d.querySelectorAll('[data-only]').forEach(x=>x.style.display=x.dataset.only===t?'':'none');d.querySelectorAll('[data-tb]').forEach(x=>x.classList.toggle('on',x.dataset.tb===t));};
      d.querySelectorAll('[data-tb]').forEach(x=>x.onclick=()=>show(x.dataset.tb));
      d.querySelectorAll('[data-or]').forEach(x=>x.onclick=()=>{land=x.dataset.or==='l';pv();});
      q('size').onchange=()=>{const z=tepat(q('size').value);if(z)['w','h'].forEach((k,i)=>{const e=q(k);e.value=e.defaultValue=f(z[i]);e.dataset.v=z[i];});pv();};
      ['w','h'].forEach(k=>q(k).oninput=()=>{q('size').value='custom';pv();});
      d.querySelectorAll('[data-sp]').forEach(b=>b.onclick=()=>{const e=q(b.dataset.sp);e.value=f(Math.max('wh'.includes(b.dataset.sp)?96:0,val(b.dataset.sp)+b.dataset.d*3.7795));e.dispatchEvent(new Event('input'));e.dispatchEvent(new Event('change'));});
      d.querySelectorAll('input,[data-k=gp]').forEach(e=>e.addEventListener('change',pv));
      function save(){
        const m=[0,1,2,3].map(i=>val('m'+i)),g=val('gut'),p=q('gp').value;m[p==='t'?0:3]+=g;
        const size=q('size').value,w=val('w'),h=val('h'),W=land?h:w,H=land?w:h;
        if(W<96||H<96||W-m[1]-m[3]<48||H-m[0]-m[2]<48){toast('Margin terlalu besar untuk ukuran kertas ini');return false;}
        Object.assign(cfg,{m,gut:g,gutPos:p,land,size,cw:w,ch:h});
        Object.assign(cfg,{sect:q('sect').value,va:q('va').value,grid:rv('grid'),cp:parseFloat(q('cp').value)||11,lp:parseFloat(q('lp').value)||18,tdir:rv('dir')==='v'?'ea':cfg.tdir==='ea'?'':cfg.tdir,cols:Math.min(3,Math.max(1,Math.round(+q('cols').value)||1))});
        const hv=['hd','fd'].map(val);cfg.hfd=hv;
        cfg.hf=cfg.hf||{};cfg.hf.e=q('hfe').checked;cfg.hf.t=q('hft').checked;apply();redoHF();
        setSel('orient',land?'l':'p');setSel('pgsize',size);setSel('cols',colKey());
        const pre=Object.keys(MG).find(k=>MG[k].every((v,i)=>Math.abs(v-m[i])<1));if(!pre)store.set('lastm',m);setSel('margin',pre||'custom');
      }
      d.querySelector('[data-b=def]').onclick=()=>{if(save()===false)return;const{m,gut,gutPos,land,size,cw,ch,cols,gap,sep,colf,sect,va,grid,cp,lp,hfd}=cfg;store.set('pgdef',{m,gut,gutPos,land,size,cw,ch,cols,gap,sep,colf,sect,va,grid,cp,lp,hfd});toast('Disimpan sebagai default dokumen baru');d.remove();};
      d.querySelector('[data-b=print]').onclick=()=>{if(save()===false)return;d.remove();optionsDlg('disp');};
      const rv=k=>d.querySelector(`[name=pg-${k}]:checked`).value;
      const grd=()=>{const g=rv('grid'),w=(land?val('h'):val('w'))-val('m1')-val('m3'),h=(land?val('w'):val('h'))-val('m0')-val('m2');
        [['cpl','cp',w,g==='lc'||g==='s'],['lpp','lp',h,g!=='n']].forEach(([n,p,len,on])=>{q(n).disabled=q(p).disabled=!on;d.querySelectorAll(`[data-gs=${n}],[data-gs=${p}]`).forEach(b=>b.disabled=!on);q(n).value=Math.floor(len*.75/(parseFloat(q(p).value)||1));d.querySelector(`[data-r=${n}]`).textContent=`(1-${Math.round(len*.75/(n==='cpl'?10:15))})`;});};
      d.querySelectorAll('[name=pg-grid]').forEach(e=>e.onchange=grd);['cp','lp'].forEach(k=>q(k).onchange=grd);
      ['cpl','lpp'].forEach(n=>q(n).onchange=()=>{const c=n==='cpl',len=c?(land?val('h'):val('w'))-val('m1')-val('m3'):(land?val('w'):val('h'))-val('m0')-val('m2');q(c?'cp':'lp').value=(len*.75/(+q(n).value||1)).toFixed(1)+' pt';});
      d.querySelectorAll('[data-gs]').forEach(b=>b.onclick=()=>{const k=b.dataset.gs,e=q(k);let v=Math.max(+b.dataset.min,(parseFloat(e.value)||0)+ +b.dataset.d);if(k==='cols')v=Math.min(3,v);e.value=v+(k==='cp'||k==='lp'?' pt':'');e.dispatchEvent(new Event('change'));});
      const on=(k,fn)=>d.querySelector(`[data-b=${k}]`).onclick=fn;
      on('ln',()=>{const L=cfg.lnum||{},a=page.classList.contains('ln');
        const x=dlg('Nomor Baris',`<div class="pgs"><label class="ck"><input type="checkbox" class="a"${a?' checked':''}>Tambahkan nomor baris</label><label>Mulai dari:<input class="s" type="number" min="1" value="${L.start||1}"></label><label>Dari teks (cm):<input class="f" type="number" step="0.1" min="0" value="${L.from??0.2}"></label><label>Hitung per:<input disabled value="1"></label>${[['page','Mulai ulang tiap halaman'],['sect','Mulai ulang tiap section'],['1','Berkesinambungan']].map(([v,n])=>`<label class="rd"><input type="radio" name="ln-m" value="${v}"${v===((a&&page.dataset.lnm)||'1')?' checked':''}>${n}</label>`).join('')}</div>`,()=>{
          cfg.lnum={start:Math.max(1,+x.querySelector('.s').value||1),from:Math.max(0,+x.querySelector('.f').value||0)};
          const v=x.querySelector('.a').checked?x.querySelector('[name=ln-m]:checked').value:'';acts.ln(v);setSel('ln',v);apply();});});
      on('brd',()=>bsDlg(blocks()));
      on('font',()=>STYX.normal());
      on('grd',()=>gridDlg());
      show(['p','l','g'].includes(tab)?tab:'m');pv();grd();
    },
    fontdlg(){
      const g=getSelection();if(!g.rangeCount||g.isCollapsed||!page.contains(g.anchorNode))return toast('Blok teksnya dulu');
      const r=g.getRangeAt(0).cloneRange(),el=r.startContainer.nodeType===3?r.startContainer.parentElement:r.startContainer,c=getComputedStyle(el);
      STYX.pickFont({font:c.fontFamily.split(',')[0].replace(/["']/g,''),size:Math.round(parseFloat(c.fontSize)*1.5)/2,b:+c.fontWeight>=600,i:c.fontStyle==='italic',
        color:'#'+c.color.match(/\d+/g).slice(0,3).map(n=>(+n).toString(16).padStart(2,'0')).join('')},st=>{
        if(!st)return;page.focus({preventScroll:true});g.removeAllRanges();g.addRange(r);
        document.execCommand('styleWithCSS',false,false);exec('fontName','pilihfont');
        page.querySelectorAll('font[face=pilihfont]').forEach(f=>{const x=document.createElement('span');x.style.cssText=st.replace(/&quot;/g,'"');x.append(...f.childNodes);f.replaceWith(x);});
        pdirty();});
    },
    pardlg(){
      const bl=blocks();if(!bl.length)return toast('Letakkan kursor di paragraf dulu');
      const top=()=>{let b=bl[0];while(b.parentElement!==page)b=b.parentElement;return b;};
      const prevPb=()=>{let p=top().previousElementSibling;while(p&&p.classList.contains('pgap'))p=p.previousElementSibling;return p&&p.classList.contains('pb')&&!p.dataset.sec?p:null;};
      const val=WordPara.values(bl[0],D.lh||1.08);val.tabs=val.tabs||STYX.tabsOf(bl[0]);val.brk=!!prevPb();
      WordPara.paraDlg({dlg,values:val,options:()=>optionsDlg('typo'),
        ok:n=>{if(!Object.keys(n).length)return;
          WordPara.apply(bl.filter(b=>b.isConnected),n);
          if('brk'in n&&n.brk!==!!prevPb()){if(n.brk&&top().previousElementSibling){const d=document.createElement('div');d.className='pb';d.style.pageBreakAfter='always';d.contentEditable='false';top().before(d);}else if(!n.brk&&prevPb())prevPb().remove();}
          pdirty();syncNums();},
        setDefault:n=>STYX.paraDefault(n)});
    },
    panduan,
    menu(){menu.hidden=!menu.hidden;},
    eq(){eqLoad().then(c=>c.openNew()).catch(eqFail);},
    eqedit(){eqLoad().then(c=>c.editCurrent()).catch(eqFail);},
    eqalign(){eqLoad().then(c=>c.align()).catch(eqFail);},
    new(){guard(()=>{setName('Dokumen1.docx');mac.forgetUntitled();hdr=ftr='';cfg.hf={};cfg.typo=null;cfg.hyph=null;hyphApply();Object.assign(cfg,{va:'',sect:'',grid:'n',hfd:null,lnum:null,cols:1,gap:null,sep:false,colf:null});Object.assign(cfg,store.get('pgdef',{}));setSel('cols',colKey());acts.ln('');setSel('ln','');setContent('');apply();STYX.reset();mark();focus();});},
    open(){guard(()=>fin.click());},save:saveDocx,print(){dtRefresh(page);pick(null);if(eqc)eqc.hide();printDoc();},home(){guard(()=>{stopSpeech();off=true;if(!sopt().keep)draft('readwrite',s=>s.delete(DK));opts.onHome&&opts.onHome();});},
    async paste(){const d=await readClip();if(d)pasteNow(d,modeFor(d));},
    options(){optionsDlg();},
    async pastemenu(){
      const anchor=curAnchor;window.kbHide&&window.kbHide();const d=await readClip();if(!d)return;
      const tb=!d.image&&d.html&&tableSrc(window.WordClean(d.html)),def=modeFor(d);
      const list=[...PASTE_MODES];
      if(tb&&pasteTarget())list.push(['rows','Sisipkan sebagai Baris Baru','<path d="M3 15h18v6H3zM9 15v6M15 15v6M12 3v8M8 7h8" stroke="#2b579a"/>'],['nest','Tabel di Dalam Sel','<path d="M3 3h18v18H3zM8 8h8v8H8zM12 8v8M8 12h8"/>']);
      openWP(anchor,`<div class="pstm"><div class="hd wphd">Opsi Tempel:</div><div class="ics">${list.map(([m,l,p])=>`<button data-b="${m}" title="${l}" aria-label="${l}"${m===def?' class="on"':''}>${pasteIcon(p)}</button>`).join('')}</div><hr class="wpkaki"><div class="mi" data-b="special">Tempel Spesial…</div><div class="mi" data-b="setdef">Atur Tempel Default…</div></div>`,
        e=>{const x=e.target.closest('[data-b]');if(!x)return;closeWP();const m=x.dataset.b;
          if(m==='special')pasteSpecial(d);else if(m==='setdef')optionsDlg();else pasteNow(d,m);});
    },
    cut(){clip(true);},copy(){clip(false);},
    painter(){if(painting){painterOff();toast('Kuas format dibatalkan');return;}const an=getSelection().anchorNode,fe=an&&page.contains(an)&&(an.nodeType===3?an.parentElement:an).closest('.tfx');painting={fx:fe&&window.WordFx?fxData(fe):null,bold:document.queryCommandState('bold'),italic:document.queryCommandState('italic'),underline:document.queryCommandState('underline'),
      font:(document.queryCommandValue('fontName')||'Calibri').replace(/["']/g,''),size:curSize(),color:document.queryCommandValue('foreColor')};painterOn();},
    grow(){const n=SIZES.find(s=>s>curSize());if(n)setSize(n);},
    shrink(){const n=[...SIZES].reverse().find(s=>s<curSize());if(n)setSize(n);},
    marks(){page.classList.toggle('marks');},
    keepnext(){const bl=blocks();if(!bl.length)return;const on=bl[0].dataset.kn!=='1'&&!(/^H[1-6]$/.test(bl[0].tagName)&&bl[0].dataset.kn!=='0');
      bl.forEach(b=>b.dataset.kn=on?'1':'0');sched();toast(on?'Dijaga bersama paragraf berikutnya':'Tidak lagi dijaga');},
    brkbefore(){let b=blocks()[0];if(!b)return;while(b.parentElement!==page)b=b.parentElement;
      let p=b.previousElementSibling;while(p&&p.classList.contains('pgap'))p=p.previousElementSibling;
      if(p&&p.classList.contains('pb')){p.remove();toast('Pemisah halaman dihapus');}
      else{const d=document.createElement('div');d.className='pb';d.style.pageBreakAfter='always';d.contentEditable='false';b.before(d);toast('Dimulai di halaman baru');}
      sched();},
    ctxsp(){const bl=blocks();if(!bl.length)return;
      const all=bl.length>1?bl:[bl[0],bl[0].nextElementSibling].filter(x=>x&&!x.classList.contains('pgap'));
      all.forEach((b,i)=>{if(i)b.style.marginTop='0pt';if(i<all.length-1)b.style.marginBottom='0pt';});sched();},
    stynav(d){const g=$$('.gal')[0];if(!g||!g.children[0])return;const h=g.children[0].offsetHeight+2;g.scrollBy({top:d*h,behavior:'smooth'});},
    stymore(){
      const own=store.get('mystyles',[]);
      openWP(curAnchor,`<div style="width:min(520px,92vw);max-height:65vh;overflow:auto"><div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(86px,1fr))">${STY.map((s,i)=>s[3]?'':styBtn(s,`data-v="s${i}"`)).join('')}${own.map((s,i)=>`<button class="sty" data-v="m${i}"><span style="${attr(s.css)}">AaBbCcDd</span><small>${esc(s.name)}</small></button>`).join('')}</div><hr style="border:0;border-top:1px solid #ddd"><div class="mi" data-v="new"><span>Buat Gaya…</span></div><div class="mi" data-v="clear"><span>Hapus Pemformatan</span></div><div class="mi" data-v="apply"><span>Terapkan Gaya…</span></div></div>`,e=>{
        const t=e.target.closest('[data-v]');if(!t)return;closeWP();const v=t.dataset.v;
        if(v[0]==='s')return acts.style(+v.slice(1));if(v[0]==='m')return acts.mystyle(own[+v.slice(1)]);
        if(v==='clear'){focus();exec('removeFormat');exec('formatBlock','P');blocks().forEach(b=>{b.className='';b.removeAttribute('style');});return page.dispatchEvent(new Event('input',{bubbles:true}));}
        if(v==='new'){const b=curBlock();if(!b)return toast('Letakkan kursor di paragraf contoh dulu');let n=getSelection().anchorNode;n=n.nodeType===3?n.parentElement:n;const c=getComputedStyle(n);
          const css=`font-family:${c.fontFamily.replace(/"/g,"'")};font-size:${c.fontSize};color:${c.color};font-weight:${c.fontWeight};font-style:${c.fontStyle};text-decoration:${c.textDecorationLine};text-align:${getComputedStyle(b).textAlign}`;
          const d=dlgTetap('Buat Gaya Baru',`<label>Nama gaya <input type="text" value="Gaya ${own.length+1}"></label>`,()=>{store.set('mystyles',[...own,{name:d.querySelector('input').value.trim()||'Gaya '+(own.length+1),css}]);toast('Gaya disimpan');});return;}
        const all=[...STY.map((s,i)=>['s'+i,s[0]]),...own.map((s,i)=>['m'+i,s.name])];
        const d=dlgTetap('Terapkan Gaya',`<select size="10">${all.map(([k,n])=>`<option value="${k}">${esc(n)}</option>`).join('')}</select>`,()=>{const k=d.querySelector('select').value;if(!k)return false;k[0]==='s'?acts.style(+k.slice(1)):acts.mystyle(own[+k.slice(1)]);},'Terapkan');
      });},
    mystyle(s){focus();blocks().forEach(b=>{b.className='';b.style.cssText+=';'+s.css;b.querySelectorAll('span,font').forEach(x=>['fontFamily','fontSize','color','fontWeight','fontStyle'].forEach(p=>x.style[p]=''));});page.dispatchEvent(new Event('input',{bubbles:true}));},
    style(i){const[,k,c]=STY[i];focus();
      if(k==='i'){const t=getSelection().toString();if(!t)return toast('Blok teks dulu untuk gaya ini');exec('insertHTML',`<span class="${c}">${esc(t)}</span>`);return;}
      exec('formatBlock',k==='p'?'P':k.toUpperCase());blocks().forEach(b=>{b.className=c;
        /* seperti Word: format langsung yang menutupi >50% paragraf dilepas agar gaya terlihat */
        const half=b.textContent.length/2;
        [b,...b.querySelectorAll('span,font,li')].forEach(el=>{if(el.textContent.length<=half||/(^| )(dt|eq)( |$)/.test(el.className))return;
          ['font-size','font-family','color','line-height'].forEach(p=>el.style.removeProperty(p));
          if(el.tagName==='FONT')['size','face','color'].forEach(a=>el.removeAttribute(a));
          if(!el.getAttribute('style'))el.removeAttribute('style');});});},
    find:showFind,replace:showFind,fnext:findNext,fclose(){fd.hidden=true;clearFind();},
    frep(){if(found&&page.contains(found.startContainer)){focus();selectFound();}const s=getSelection();if(s.toString().toLowerCase()===f1.value.toLowerCase()&&page.contains(s.anchorNode)){focus();document.execCommand('insertText',false,f2.value);}findNext();},
    frall(){replaceAll();clearFind();showCount();},
    pagebreak(){exec('insertHTML','<div class="pb" style="page-break-after:always;border-top:1px dashed #999;text-align:center;color:#999;font-size:9pt" contenteditable="false">Pemisah halaman</div><p><br></p>');},
    table:tablePicker,
    image(){$('.img').click();},
    shapes(){
      openWP(curAnchor,`<div style="width:min(330px,90vw);padding:4px">${SCAT.map(([n,ks])=>`<div style="background:#f0f0f0;font-weight:700;padding:4px">${n}</div>`+(n==='Bentuk Dasar'?[['h','Kotak Teks Kosong',XI.tbox],['v','Kotak Teks Vertikal Kosong',XI.tboxv]].map(([v,t,ic])=>`<button data-tbx="${v}" title="${t}" aria-label="${t}" style="border:0;background:none;width:30px;height:30px;padding:5px;cursor:pointer">${ic}</button>`).join(''):'')+ks.map(k=>`<button data-shp="${k}" title="${k}" style="border:0;background:none;width:30px;height:30px;padding:5px;cursor:pointer"><svg viewBox="-4 -4 108 108" width="20" height="20"><path d="${SHP[k]}" fill="none" stroke="#444" stroke-width="6"/></svg></button>`).join('')).join('')}<hr><button data-canvas="1" style="display:flex;align-items:center;gap:10px;width:100%;text-align:left;border:0;background:none;padding:8px 6px;cursor:pointer"><svg viewBox="6 9 22 22" width="22" height="22" fill="none" stroke="#4a7fb5" stroke-linejoin="round" style="flex:none"><path d="M9.5 20.5h-2v-10h11v5" stroke-width="1.2"/><path d="M14.9 18.5A5.4 5.4 0 1 1 17.5 27.2" stroke-width="1.2"/><path d="M8 29l4-11.5h.8L17 29M9.6 25.5h6" stroke-width="1.7"/></svg><span>Kanvas Gambar Baru</span></button></div>`,e=>{
        if(e.target.closest('[data-canvas]')){closeWP();const w=Math.min(560,page.clientWidth-parseFloat(getComputedStyle(page).paddingLeft)-parseFloat(getComputedStyle(page).paddingRight));return addShape({fill:'none',line:'#7f7f7f',lw:1,dash:'dash',canvas:'1'},Math.round(w),280,'in');}
        const tx=e.target.closest('[data-tbx]');
        if(tx){const v=tx.dataset.tbx==='v';closeWP();addShape({fill:'#ffffff',line:'#000000',lw:1,tc:'#000000',ts:14,txt:'',tb:'1',tdir:v?'90':'0'},v?90:220,v?220:90,'front')!=='cv'&&acts.tedit();}
        const t=e.target.closest('[data-shp]');if(!t)return;closeWP();const k=t.dataset.shp;
        const cv=canvasOf(selObj);
        if(cv)return cvInsert(cv,k,{fill:OPEN.includes(k)?'none':'#5b9bd5',line:'#41719c'},FLAT.includes(k)?160:120,FLAT.includes(k)?24:100);
        exec('insertHTML',shapeHTML(k,OPEN.includes(k)?'none':'#5b9bd5','#41719c',' data-new="1"',`width:${FLAT.includes(k)?160:120}px;height:${FLAT.includes(k)?24:100}px`));
        const o=page.querySelector('img[data-new]');if(o){delete o.dataset.new;pick(o,true);setWrap(o,store.get("dwrapS","front"));shapeDone();o.onload=()=>{o.onload=null;ctxFill(true);place();};}
      });
    },
    ssty(v){const o=selObj;if(chartSel()){const[fill,line]=SSTY[v];return chartShape({fill,line});}if(o&&o.dataset.shape){const[fill,line]=SSTY[v];shapeSet(o,{fill,line});shapeDone();}},
    sstyp(v){styOff=(styOff+ +v+SSTY.length)%SSTY.length;curAnchor.closest('.grp').querySelector('.sgal').innerHTML=swRow(styOff);},
    sstym(){
      /* popup menempel di kiri bawah galeri, kolomnya sejajar dengan 3 kotak */
      const btn=curAnchor,g=btn.closest('.grp').querySelector('.sgal');
      if(wp&&wp._o===btn){closeWP();return;}
      openWP(g,`<div class="sgm" style="display:grid;grid-template-columns:repeat(3,auto);justify-content:space-between;row-gap:2px;max-height:60vh;overflow:auto">${SSTY.map((_,i)=>swatch(i,`data-ss="${i}"`)).join('')}</div>`,e=>{
        const t=e.target.closest('[data-ss]');if(t){closeWP();acts.ssty(t.dataset.ss);}});
      if(!wp)return;
      wp._o=btn;   /* ketuk tombol ▼ lagi = tutup */
      const cs=getComputedStyle(g),m=wp.querySelector('.sgm');
      wp.style.boxSizing='border-box';wp.style.width=g.offsetWidth+'px';wp.style.minWidth='0';
      m.style.padding=`0 ${cs.paddingRight} 0 ${cs.paddingLeft}`;
      wp.style.left=Math.max(0,g.getBoundingClientRect().left-$('.wd').getBoundingClientRect().left)+'px';
    },
    txfx(){fxMenu();},
    phonetic(){phoneticDlg();},cbdr(){charToggle('cbdr');},cshd(){charToggle('cshd');},enclose(){encloseDlg();},
    lsul(){lsMenu('ul');},lsol(){lsMenu('ol');},lsml(){lsMenu('ml');},
    wa(i){const[tc,to,tfx]=WART[+i];if(chartSel())return chartText({tc,to,tsh:tfx==='shadow'?'br':'',tgl:tfx==='glow'?tc+'|8':''});textSet({tc,to,tsh:tfx==='shadow'?'br':'',tgl:tfx==='glow'?tc+'|8':'',trf:tfx==='reflect'?'1':''});},
    wap(v){waOff=(waOff+ +v+WART.length)%WART.length;curAnchor.closest('.grp').querySelector('.wagal').innerHTML=waRow(waOff);},
    wam(){
      const btn=curAnchor,g=btn.closest('.grp').querySelector('.wagal');
      if(wp&&wp._o===btn){closeWP();return;}
      openWP(g,`<div style="display:grid;grid-template-columns:repeat(3,48px);justify-content:space-between;gap:2px 0;padding:0 2px">${WART.map((_,n)=>waBtn(n).replace('data-a="wa:','data-w="')).join('')}</div>`,e=>{const t=e.target.closest('[data-w]');if(t){closeWP();acts.wa(t.dataset.w);}});
      if(!wp)return;
      wp._o=btn;wp.style.boxSizing='border-box';wp.style.width=g.offsetWidth+'px';wp.style.minWidth='0';
      wp.style.left=Math.max(0,g.getBoundingClientRect().left-$('.wd').getBoundingClientRect().left)+'px';
    },
    tmenu(k){
      if(!textOk())return;
      const colors=['#000000','#ffffff','#404040','#7f7f7f','#c00000','#ff0000','#ffc000','#ffff00','#92d050','#00b050','#00b0f0','#0070c0','#002060','#7030a0','#5b9bd5','#ed7d31'],
        LIST={tdir:[['0','Horizontal'],['ea','Vertikal'],['90','Putar semua teks 90°'],['270','Putar semua teks 270°'],['ea270','Putar karakter Asia 270°']],tal:[['t','Atas'],['m','Tengah'],['b','Bawah']],tfx:[['','Tanpa efek'],['shadow','Bayangan'],['glow','Cahaya'],['reflect','Pantulan']]}[k];
      const html=LIST?LIST.map(([v,t])=>`<div class="mi" data-v="${v}"><span>${t}</span></div>`).join(''):
        WordPal({attr:c=>`data-v="${c}"`,none:k==='to'?{label:'Tanpa Garis',attr:'data-v=""'}:null});
      openWP(curAnchor,html,e=>{const t=e.target.closest('[data-v]');if(t){closeWP();textSet({[k]:t.dataset.v});}});
    },
    tedit(){
      if(!textOk())return;
      const o=selObj,d=dlgTetap('Teks dalam bentuk','<textarea rows="4" style="width:100%;box-sizing:border-box"></textarea><label>Ukuran huruf (px) <input type="number" min="6" max="96" style="width:64px"></label>',()=>{
        const t=d.querySelector('textarea').value.replace(/\s+$/,'');shapeSet(o,{txt:t,ts:Math.min(96,Math.max(6,+d.querySelector('input').value||14))});watchSize(o);shapeDone();return true;},'Simpan');
      d.querySelector('textarea').value=o.dataset.txt||'';d.querySelector('input').value=o.dataset.ts||14;
    },
    amenu(k){
      if(!selObj)return toast('Pilih bentuk atau gambar dulu');
      const M={f:[['fwd','Bawa Maju'],['front','Bawa ke Depan'],['wf','Di Depan Teks']],b:[['bwd','Kirim Mundur'],['back','Kirim ke Belakang'],['wb','Di Belakang Teks']],a:[['l','Rata Kiri'],['c','Rata Tengah'],['r','Rata Kanan']],r:[['cw','Kanan 90°'],['ccw','Kiri 90°'],['fv','Balik vertikal'],['fh','Balik horizontal']]}[k];
      openWP(curAnchor,M.filter(([v])=>!(cvChild(selObj)&&(v==='wf'||v==='wb'))).map(([v,t])=>`<div class="mi" data-v="${v}"><span>${t}</span></div>`).join(''),e=>{const t=e.target.closest('[data-v]');if(!t)return;closeWP();const v=t.dataset.v,o=selObj;
        if(cvChild(o)&&['fwd','bwd','front','back'].includes(v))return cvOrder(o,v);
        if(cvChild(o)&&k==='a')return cvAlign(o,v);
        if(v==='wf'||v==='wb'){if(o.tagName!=='IMG')return toast('Pilih bentuk atau gambar dulu');setWrap(o,v==='wf'?'front':'behind');return shapeDone();}
        if(o.tagName==='IMG'&&['fwd','bwd','front','back'].includes(v)&&!isFloat(o))return needFloat();
        if(v==='fwd')acts.fwd();else if(v==='bwd')acts.bwd();
        else if(v==='front'||v==='back'){if(o.style.position!=='absolute')o.style.position='relative';o.style.zIndex=o.dataset.wrap==='behind'?(v==='front'?-1:-2):v==='back'&&o.dataset.wrap==='front'?1:v==='front'?Math.max(0,...[...page.querySelectorAll('img,table')].map(x=>+x.style.zIndex||0))+1:0;toast(v==='front'?'Dibawa ke depan':'Dikirim ke belakang');}
        else (k==='a'?sels.algn:sels.rot)(v);
        shapeDone();});
    },
    snone(v){const o=selObj;if(o&&o.dataset.shape){shapeSet(o,{[v]:'none'});shapeDone();}},
    async smenu(m){
      let o=selObj;const ch=!!chartSel();
      if(!o||o.tagName!=='IMG'||(!ch&&!o.dataset.shape&&!/^(line|sh)$/.test(m)))return;
      const fxSet=(t,p)=>ch&&(txt||m!=='sh')?(txt?chartText(p):chartShape(p)):t.dataset.shape?shapeSet(t,p):acts.picSet(t,p);
      const txt=m[0]==='t',real=o,KEY={fill:'tc',line:'to',lw:'tow',dash:'tod',sh:'tsh',rf:'trf',gl:'tgl',bv:'tbv',r3:'tr3',twp:'twp'};
      if(ch&&m!=='sh'){o={dataset:chartState(txt)};if(txt)m={tfill:'fill',toline:'line',tfx:'sh'}[m];}
      else if(txt){if(!textOk())return;if(!real.dataset.txt)return acts.tedit();
        o={dataset:Object.fromEntries(Object.entries(KEY).map(([a,b])=>[a,real.dataset[b]||'']))};o.dataset.shape=1;m={tfill:'fill',toline:'line',tfx:'sh'}[m];}
      const item=(p,v,t)=>`<div class="mi" data-p="${p}" data-v="${v}"><span>${t}</span></div>`,
        cell=(p,v,c,w)=>`<button data-p="${p}" data-v="${v}" title="${v}" style="box-sizing:border-box;width:${w}px;height:${w}px;min-width:0;min-height:0;margin:0;padding:0;border:1px solid #bbb;background:${c}"></button>`,
        grid=cs=>`<div style="display:grid;grid-template-columns:repeat(10,18px);gap:2px;padding:4px 8px">${cs.map(v=>cell(m,v,v,18)).join('')}</div>`,
        head=t=>`<div style="background:#f0f0f0;font-weight:700;padding:4px 8px">${t}</div>`;
      /* gradien mengikuti warna isi sekarang */
      const f0=o.dataset.fill||'',first=/^(?:lin|rad)\|[^|]*\|(#[0-9a-f]{6})/i.exec(f0),
        base=/^#/.test(f0)?f0:first?first[1]:o.dataset.base||'#5b9bd5';
      const VAR=[['l',45],['l',90],['l',135],['l',225],['l',315],['l',0],['r',50,50],['l',180],['r',0,0],['r',100,0],['r',0,100],['l',270],['r',100,100]],
        css=a=>a[1]==='r'?`radial-gradient(circle at ${a[2]}% ${a[3]}%,${a[4]},${a[5]})`:`linear-gradient(${+a[2]+90}deg,${a[3]},${a[4]})`,
        vars=(c1,c2)=>`<div style="display:grid;grid-template-columns:repeat(5,34px);gap:5px;padding:6px 8px">${VAR.map(v=>{const g=['g',...v,c1,c2];return cell('fill',g.join('|'),css(g),34);}).join('')}</div>`;
      /* garis contoh; t = tebal (px), d = pola putus */
      const ln=(t,d='')=>`<svg width="110" height="12" style="flex:none"><line x1="0" y1="6" x2="110" y2="6" stroke="currentColor" stroke-width="${t}" stroke-dasharray="${d}"/></svg>`,
        ico={grad:'<defs><linearGradient id="gi" x2="1" y2="1"><stop stop-color="#fff"/><stop offset="1" stop-color="#555"/></linearGradient></defs><rect x="1" y="1" width="14" height="14" fill="url(#gi)" stroke="#555"/>',
          tex:'<rect x="1" y="1" width="14" height="14" fill="none" stroke="currentColor"/><path d="M4 4h2v2H4zM9 5h2v2H9zM6 9h2v2H6zM11 10h2v2h-2z"/>',
          lw:[1,2,3.5].map((t,i)=>`<rect y="${[1,5,10][i]}" width="16" height="${t}"/>`).join(''),
          dash:'<path d="M0 3h16M0 8h16M0 13h16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-dasharray="5 2"/>'},
        sub=(k,t)=>`<div class="mi" data-sub="${k}"><svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor">${ico[k]}</svg><span>${t}</span><b style="color:#444;font-size:9px">▶</b></div>`,
        row=(p,v,body,label)=>`<div class="mi${String(o.dataset[p]||(p==='lw'?2:''))===String(v)?' cur':''}" data-p="${p}" data-v="${v}" title="${label}">${body}</div>`,
        subs={lw:[['¼',.25],['½',.5],['¾',.75],['1',1],['1½',1.5],['2¼',2.25],['3',3],['4½',4.5],['6',6]].map(([n,pt])=>{const px=+(pt*4/3).toFixed(3);
            return row('lw',px,`<span style="width:40px;text-align:right">${n} pt</span>${ln(px)}`,n+' pt');}).join('')+'<hr class="wpkaki"><div class="mi" data-more="1">Garis Lainnya…</div>',
          grad:head('Tanpa Gradien')+`<div style="padding:6px 8px">${cell('fill',base,base,34)}</div>`+head('Variasi Terang')+vars(mixC(base,'#ffffff',.35),mixC(base,'#ffffff',.8))+head('Variasi Gelap')+vars(mixC(base,'#000000',.5),base),
          get tex(){return `<div style="display:grid;grid-template-columns:repeat(4,44px);gap:6px;padding:6px 8px">${textures().map(([n,u],i)=>`<button data-tex="${i}" title="${n}" style="width:44px;height:44px;min-width:0;padding:0;margin:0;border:1px solid #ccc;background:url(${u}) center/cover"></button>`).join('')}</div><hr class="wpkaki"><div class="mi" data-pic="tex">Tekstur Lainnya…</div>`;},
          dash:[['','Utuh'],['sysDot','Titik-titik'],['sysDash','Putus pendek'],['dash','Putus-putus'],['dashDot','Garis titik'],['lgDash','Putus panjang'],['lgDashDot','Panjang titik'],['lgDashDotDot','Panjang dua titik']]
            .map(([v,t])=>row('dash',v,ln(2.5,DASH[v]||''),t)).join('')};
      /* submenu muncul di kanan butirnya; pindah ke kiri bila layar tidak cukup */
      const flyout=b=>{
        const old=wp.querySelector('.fly');if(old){const same=old.dataset.k===b.dataset.sub;old.remove();if(same){b.classList.remove('cur');return;}}
        const f=document.createElement('div');f.className='wpop fly'+(txt&&b.dataset.sub==='grad'?' fgm':'');f.dataset.k=b.dataset.sub;f.innerHTML=subs[f.dataset.k];
        f.style.cssText=`position:fixed;min-width:130px;max-height:${barTop()-8}px;overflow-y:auto;overflow-x:hidden`;wp.appendChild(f);rapikanSub(f);
        wp.querySelectorAll('[data-sub]').forEach(x=>x.classList.toggle('cur',x===b));
        const r=b.getBoundingClientRect(),w=f.offsetWidth,h=f.offsetHeight;
        f.style.left=(r.right+w<=innerWidth?r.right:Math.max(0,r.left-w))+'px';f.style.top=Math.max(4,Math.min(r.top,barTop()-h-4))+'px';
      };
      const TH=['#ffffff','#000000','#e7e6e6','#44546a','#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'],
        tint=[1,2,3,4,5].flatMap(r=>TH.map((c,i)=>{const t=i===0?-[.05,.15,.25,.35,.5][r-1]:i===1?[.5,.35,.25,.15,.05][r-1]:i===2?-[.1,.25,.5,.75,.9][r-1]:[.8,.6,.4,-.25,-.5][r-1];return mixC(c,t>0?'#ffffff':'#000000',Math.abs(t));}));
      const colors=head('Warna Tema')+grid(TH)+grid(tint)+
        head('Warna Standar')+grid(['#c00000','#ff0000','#ffc000','#ffff00','#92d050','#00b050','#00b0f0','#0070c0','#002060','#7030a0']);
      /* menu Efek Bentuk: tiap jenis membuka galeri ke kanan */
      const aTile=d=>textImg({txt:'A',ts:30,w:36,h:36,tc:'#cfe0fb',to:'#7f9fd6',...d});
      const G1='background:#d4d4d4;border:1px solid #999;border-radius:5px',B1='background:linear-gradient(135deg,#fff,#cfe0fb);border:1px solid #7f9fd6;border-radius:5px',
        box=(css,attr,title,base=B1)=>{const q=/data-p="(sh|rf|gl)" data-v="([^"]*)"/.exec(attr);
          if(txt&&q)return `<button ${attr} title="${title}" style="width:46px;height:46px;min-width:0;margin:0;padding:2px;border:0;background:url(${aTile({[KEY[q[1]]]:q[2]})}) center/contain no-repeat"></button>`;
          return `<button ${attr} title="${title}" style="box-sizing:border-box;width:46px;height:46px;min-width:0;margin:0;padding:9px;border:0;background:none"><span style="display:block;width:100%;height:100%;box-sizing:border-box;${base};${css}"></span></button>`;},
        gal=(n,cells)=>`<div style="display:grid;grid-template-columns:repeat(${n},46px);gap:4px;padding:4px 8px">${cells.join('')}</div>`,
        none=(t,attr,base)=>head(t)+gal(1,[box('',attr,t,base)]),
        fx=d=>{const c=fxCss(d),h=/^in/.test(d.sh)&&SHAD[d.sh];return `filter:${c.filter};-webkit-box-reflect:${c.reflect};transform:${c.transform};`+(h?`box-shadow:inset ${h[1]}px ${h[2]}px 5px #0009${d.sh==='inc'?',inset 0 0 9px #000b':''}`:'');},
        bevCss=v=>{const[,bl,ht]=BEV[v],k=ht/2;return `box-shadow:inset ${k}px ${k}px ${bl}px #fff,inset ${-k}px ${-k}px ${bl}px #0008`;},
        opt=(k,v,t,css,base)=>box(css,`data-p="${k}" data-v="${v}"`,t,base),
        shG=(t,f)=>head(t)+gal(3,Object.keys(SHAD).filter(f).map(v=>opt('sh',v,SHAD[v][0],fx({sh:v})))),
        r3G=(t,re)=>head(t)+gal(4,Object.keys(R3D).filter(v=>re.test(v)).map(v=>opt('r3',v,R3D[v][0],`transform:${R3D[v][1]};box-shadow:3px 3px 0 #888`,G1))),
        more=(k,t)=>`<div class="mi" data-ask="${k}">${t}</div>`,
        kaki=(k,t)=>'<hr class="wpkaki">'+more(k,t),
        PRE=[{sh:'br',bv:'circle'},{sh:'br',bv:'relaxedInset'},{bv:'hardEdge',rf:'1'},{sh:'br',se:'2'},
          {sh:'bl',bv:'angle'},{bv:'softRound'},{sh:'br',bv:'coolSlant'},{se:'3',bv:'circle'},
          {sh:'b',bv:'slope',r3:'perspectiveContrastingRightFacing'},{sh:'b',bv:'circle',r3:'isometricTopUp'},{sh:'b',bv:'softRound',r3:'perspectiveRelaxed'},{sh:'br',bv:'artDeco'}],NOFX={sh:'',gl:'',rf:'',se:'',bv:'',r3:''},
        GC=['#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'];
      Object.assign(subs,{
        pre:none('Tanpa Preset','data-pre="-1"',G1)+head('Preset')+gal(4,PRE.map((d,i)=>box(`${fx({...d,r3:''})};${d.bv?bevCss(d.bv):''};${d.r3?'transform:'+R3D[d.r3][1]:''}`,`data-pre="${i}"`,'Preset '+(i+1),G1)))+kaki('pre','Opsi 3-D…'),
        sh:none('Tanpa Bayangan','data-p="sh" data-v=""')+shG('Luar',v=>!/^(in|ps)/.test(v))+shG('Dalam',v=>/^in/.test(v))+shG('Perspektif',v=>/^ps/.test(v))+kaki('sh','Opsi Bayangan…'),
        rf:none('Tanpa Pantulan','data-p="rf" data-v=""')+head('Variasi Pantulan')+gal(3,[1,2,3,4,5,6,7,8,9].map(v=>opt('rf',v,'Pantulan '+v,fx({rf:v}))))+kaki('rf','Opsi Pantulan…'),
        gl:none('Tanpa Cahaya','data-p="gl" data-v=""')+head('Variasi Cahaya')+gal(6,[5,8,11,18].flatMap(n=>GC.map(c=>opt('gl',c+'|'+n,n+' pt',fx({gl:c+'|'+n})))))+
          GLOWMORE(XI.colors)+more('gl','Opsi Cahaya…'),
        glc:GLOWPAL(),
        se:[0,1,2.5,5,10,25,50].map(n=>{const v=n?+(n*4/3).toFixed(2):'';return `<div class="mi${String(o.dataset.se||'')===String(v)?' cur':''}" data-p="se" data-v="${v}"><span style="width:26px;height:26px;${B1};filter:blur(${Math.min(n/6,5)}px)"></span><span>${n?n+' Point':'Tanpa Tepi Lembut'}</span></div>`;}).join('')+'<hr class="wpkaki">'+more('se','Opsi Tepi Lembut…'),
        bv:none('Tanpa Bevel','data-p="bv" data-v=""',G1)+head('Bevel')+gal(4,Object.keys(BEV).map(v=>opt('bv',v,BEV[v][0],bevCss(v),G1)))+kaki('bv','Opsi 3-D…'),
        r3:none('Tanpa Rotasi','data-p="r3" data-v=""',G1)+r3G('Paralel',/^isometric/)+r3G('Perspektif',/^perspective/)+r3G('Oblik',/^oblique/)+kaki('r3','Opsi Rotasi 3-D…')});
      if(txt){
        subs.grad='';  /* diisi saat dibuka, setelah textfx dimuat */
        const tw=(k,t)=>`<button data-p="twp" data-v="${k}" title="${t}" style="width:54px;height:40px;min-width:0;margin:0;padding:0;border:0;background:url(${textImg({txt:'abcde',ts:14,w:54,h:40,tc:'#333333',twp:k})}) center no-repeat"></button>`;
        Object.defineProperty(subs,'twp',{get:()=>head('Tanpa Transform')+gal(1,[tw('','abcde')])+head('Ikuti Jalur')+`<div style="display:grid;grid-template-columns:repeat(4,54px);gap:4px;padding:4px 8px">${Object.entries(PATHS).map(([k,t])=>tw(k,t)).join('')}</div>`+
          head('Lengkung')+`<div style="display:grid;grid-template-columns:repeat(4,54px);gap:4px;padding:4px 8px">${Object.keys(WARP).map(k=>tw(k,WARP[k][0])).join('')}</div>`});
      }
      const FXM=[['pre','Preset','box-shadow:2px 3px 4px #0006'],['sh','Bayangan','box-shadow:3px 3px 2px #0005'],['rf','Pantulan','-webkit-box-reflect:below 1px linear-gradient(transparent 50%,#0007)'],['gl','Cahaya','box-shadow:0 0 5px 2px #5b9bd5'],['se','Tepi Lembut','filter:blur(1px)'],['bv','Bevel','box-shadow:inset -3px -3px 3px #0006'],['r3','Rotasi 3-D','transform:perspective(40px) rotateY(30deg)']];
      const FX2=txt&&ch?FXM.filter(f=>/^(sh|gl)$/.test(f[0])):txt?[...FXM.filter(f=>!/pre|se/.test(f[0])),['twp','Transform','']]:FXM;
      const PICIC='<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor"><rect x="1.5" y="2.5" width="13" height="11"/><path d="M2 12l4-4 3 3 2-2 3 3"/><circle cx="11" cy="6" r="1.2"/></svg>';
      /* Panah: aktif hanya untuk bentuk garis, selain itu abu-abu seperti Word */
      const kind=!ch&&!txt&&real.dataset.shape,isFlat=FLAT.includes(kind),
        AIC='<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.3"><path d="M1 4h12M10 1.5L13.500 4 10 6.500M15 11H3M6 8.500L2.500 11 6 13.500"/></svg>',
        arrows=!kind?'':`<div class="mi"${isFlat?' data-sub="ar"':' aria-disabled="true" style="opacity:.4"'}>${AIC}<span>Panah</span><b style="color:#444;font-size:9px">▶</b></div>`;
      subs.ar=[['line','Tanpa panah','M4 6H106'],['arrow','Panah di ujung','M4 6H106M98 2L106 6L98 10'],['doubleArrow','Panah di kedua ujung','M4 6H106M98 2L106 6L98 10M12 2L4 6L12 10']]
        .map(([k,t,d])=>`<div class="mi${kind===k?' cur':''}" data-ar="${k}" title="${t}"><svg width="110" height="12" fill="none" stroke="currentColor" stroke-width="1.5"><path d="${d}"/></svg></div>`).join('');
      const html=m==='sh'?FX2.map(([k,t,c])=>`<div class="mi" data-sub="${k}" style="padding-top:9px;padding-bottom:9px"><span style="width:18px;height:18px;border:1px solid #777;border-radius:3px;background:#fff;${c}"></span><span>${t}</span><b style="color:#444;font-size:9px">▶</b></div>`).join('')
        :WordPal({attr:c=>`data-p="${m}" data-v="${c}"`,cur:o.dataset[m]||'',auto:txt?{attr:`data-p="${m}" data-v="#000000"`}:null,
          none:{label:m==='fill'?'Tanpa Isi':'Tanpa Garis',attr:`data-p="${m}" data-v="none"`,on:o.dataset[m]==='none'},
          more:WordPalMore('',`<input type="color" value="${/^#/.test(o.dataset[m])?o.dataset[m]:'#5b9bd5'}" hidden>`)+
          (m==='line'?sub('lw','Tebal')+sub('dash','Garis Putus')+arrows:txt?sub('grad','Gradasi'):`<div class="mi" data-pic="img">${PICIC}<span>Gambar…</span></div>`+sub('grad','Gradasi')+sub('tex','Tekstur'))});
      const set=(p,v)=>{closeWP();fxSet(real,txt?{[KEY[p]]:v==='none'?(p==='line'?'':'none'):v}:p==='fill'?{fill:v,base}:{[p]:v});shapeDone();};
      /* gambar dikecilkan agar dokumen tetap ringan */
      const pick1=kind=>{const i=document.createElement('input');i.type='file';i.accept='image/*';i.onchange=()=>{const file=i.files[0];if(!file)return;
        const u=URL.createObjectURL(file),im=new Image();im.onload=()=>{const k=Math.min(1,(kind==='tex'?256:1200)/Math.max(im.width,im.height)),c=document.createElement('canvas');
          c.width=Math.max(1,Math.round(im.width*k));c.height=Math.max(1,Math.round(im.height*k));const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);x.drawImage(im,0,0,c.width,c.height);
          URL.revokeObjectURL(u);set('fill',kind+':'+c.toDataURL('image/jpeg',.85));};
        im.onerror=()=>alert('Gambar tidak bisa dibuka');im.src=u;};i.click();};
      if(txt)await lib('textfx',()=>window.WordFx);
      /* dialog "Opsi …" di kaki tiap galeri efek; pilihannya sama dengan variasi yang bisa disimpan */
      const fxDlg=k=>{
        const sel=(cls,label,list,cur)=>`<label>${label}<select class="${cls}">${list.map(([v,t])=>`<option value="${v}"${String(v)===String(cur||'')?' selected':''}>${t}</option>`).join('')}</select></label>`,
          names=(src,none)=>[['',none],...Object.keys(src).map(v=>[v,src[v][0]])],
          bevel=()=>sel('fbv','Bevel',names(BEV,'Tanpa Bevel'),o.dataset.bv),rot=()=>sel('fr3','Rotasi',names(R3D,'Tanpa Rotasi'),o.dataset.r3),
          n=+o.dataset.rf||0,
          [title,body]={pre:['Opsi 3-D',()=>bevel()+rot()],bv:['Opsi 3-D',bevel],r3:['Opsi Rotasi 3-D',rot],
            sh:['Opsi Bayangan',()=>sel('fsh','Jenis',names(SHAD,'Tanpa Bayangan'),o.dataset.sh)],
            rf:['Opsi Pantulan',()=>sel('frs','Ukuran',[['','Tanpa Pantulan'],[1,'Kecil'],[2,'Sedang'],[3,'Penuh']],n?(n-1)%3+1:'')+
              sel('frd','Jarak',[[0,'Menempel'],[1,'3 pt'],[2,'6 pt']],n?Math.floor((n-1)/3):0)]}[k];
        const d=dlg(title,body(),()=>{
          const v=c=>d.querySelector('.'+c).value;
          if(k==='pre'){fxSet(o,{bv:v('fbv'),r3:v('fr3')});shapeDone();}
          else if(k==='rf')set('rf',v('frs')?String(+v('frd')*3+ +v('frs')):'');
          else set(k,v('f'+k));});
      };
      const glowColor=c=>set('gl',c+'|'+((o.dataset.gl||'').split('|')[1]||8));
      /* submenu kedua: palet warna di samping menu Cahaya */
      const flyout2=b=>{const host=b.closest('.fly'),old=host.querySelector(':scope>.fly');if(old){old.remove();b.classList.remove('cur');return;}
        const f=document.createElement('div');f.className='wpop fly';f.innerHTML=subs[b.dataset.sub2];f.style.cssText=`position:fixed;min-width:130px;max-height:${barTop()-8}px;overflow-y:auto;overflow-x:hidden`;host.appendChild(f);rapikanSub(f);b.classList.add('cur');
        const r=b.getBoundingClientRect(),w=f.offsetWidth,h=f.offsetHeight;
        f.style.left=(r.right+w<=innerWidth?r.right:r.left-w>=0?r.left-w:Math.max(0,innerWidth-w-4))+'px';f.style.top=Math.max(4,Math.min(r.top,barTop()-h-4))+'px';};
      openWP(curAnchor,`<div style="max-height:60vh;overflow-y:auto;overflow-x:hidden;width:max-content;min-width:214px">${html}</div>`,e=>{
        const s2=e.target.closest('[data-sub2]');if(s2){flyout2(s2);return;}
        const g=e.target.closest('[data-glc]');if(g){glowColor(g.dataset.glc);return;}
        const b=e.target.closest('[data-sub]');if(b){if(txt&&b.dataset.sub==='grad')subs.grad=gradSub(gradBase(base),/^(lin|rad|g)\|/.test(f0),!ch);flyout(b);return;}
        const ar=e.target.closest('[data-ar]');if(ar){closeWP();shapeSet(real,{shape:ar.dataset.ar});shapeDone();return;}
        if(e.target.closest('[data-gx]')){closeWP();gradPane(gradBase(base),real);return;}
        const gv=e.target.closest('[data-g]');if(gv){let v=gv.dataset.g||base;
          if(ch&&gv.dataset.g){const g=WordFx.gradParse(v),c=g.stops.map(x=>x.c);v=g.type==='rad'?['g','r',g.x,g.y,...c].join('|'):['g','l',(g.deg+270)%360,...c].join('|');}
          set('fill',v);return;}
        const pr=e.target.closest('[data-pre]');if(pr){closeWP();fxSet(o,{...NOFX,...PRE[+pr.dataset.pre]});shapeDone();return;}
        const pc=e.target.closest('[data-pic]');if(pc){closeWP();pick1(pc.dataset.pic);return;}
        const tx=e.target.closest('[data-tex]');if(tx){set('fill','tex:'+textures()[+tx.dataset.tex][1]);return;}
        const ak=e.target.closest('[data-ask]');
        if(ak&&(ch||real.dataset.shape)){closeWP();shpPane(real,txt,ak.dataset.ask);return;}
        if(ak&&!/^(gl|se)$/.test(ak.dataset.ask)){closeWP();fxDlg(ak.dataset.ask);return;}
        if(ak){const gl=ak.dataset.ask==='gl',v=parseFloat(String(prompt(gl?'Ukuran cahaya (pt)':'Ukuran tepi lembut (pt)','5')||'').replace(',','.'));
          if(v>0)set(ak.dataset.ask,gl?((o.dataset.gl||'').split('|')[0]||'#5b9bd5')+'|'+Math.min(v,50):+(Math.min(v,100)*4/3).toFixed(2));return;}
        if(e.target.closest('[data-more]')){const v=parseFloat(String(prompt('Tebal garis (pt)','1')||'').replace(',','.'));if(v>0)set('lw',+(Math.min(v,100)*4/3).toFixed(3));return;}
        const t=e.target.closest('[data-p]');if(t)set(t.dataset.p,t.dataset.v);});
      if(wp)wp.addEventListener('change',e=>{if(e.target.matches('[data-glcin]'))glowColor(e.target.value);});
      const inp=wp&&m!=='sh'&&wp.querySelector('input[type=color]');if(inp)inp.onchange=()=>set(m,inp.value);
    },
    link(){const u=prompt('Alamat tautan (URL)','https://');if(u)exec('createLink',u);},
    toc(){if(!page.querySelector('h1,h2,h3'))return toast('Belum ada Judul 1/2/3 di dokumen');exec('insertHTML',`<div class="toc">${tocHTML()}</div><p><br></p>`);},
    tocup:updAll,capup:updAll,idxup:updAll,toaup:updAll,
    tocmenu,fndlg,footnote(){note('fn');},endnote(){note('en');},nextfn,shownotes,
    cite,sources,bib,caption,tof,xref,markxe,idx,markta,toa,selpane,
    fwd(){cvChild(selObj)?cvOrder(selObj,'fwd'):z(1);},bwd(){cvChild(selObj)?cvOrder(selObj,'bwd'):z(-1);},
    ss(v){applyDesign({ss:+v});},
    dm(v){if(!dmenu)dmenu=window.WordDesignMenu({D,sty:STY,sched,apply:applyDesign,open:openWP,close:closeWP,dlg,dlgTetap,store,paper,root:$('.wd'),toast,sets:SSETS,card:(x,i)=>ssCard(x,i).replace('data-a="ss:','data-k="ss:')});dmenu.show(v,curAnchor);},
    ssnav(d){const g=$('.ssgal');g.scrollTop+=+d*g.clientHeight;},
    ssmore(){openWP(curAnchor,`<div style="display:grid;grid-template-columns:repeat(${window.innerWidth<600?3:5},80px);grid-auto-rows:74px;gap:4px;padding:6px">${ssCards(ssCard)}</div>`,e=>{const c=e.target.closest('.ssc');if(!c)return;closeWP();applyDesign({ss:+c.dataset.a.split(':')[1]});});},
    pborders(){bsDlg(blocks());},
    setdef(){store.set('design',D);toast('Format disimpan sebagai default');},
    rvdefine(){rvWeb('arti kata ');},rvthes(){rvWeb('sinonim ');},
    spell(){page.spellcheck=!page.spellcheck;toast('Pemeriksa ejaan '+(page.spellcheck?'aktif':'nonaktif'));},
    wordcount(){const t=page.innerText;toast(`${t.trim()?t.trim().split(/\s+/).length:0} kata · ${t.replace(/\n/g,'').length} karakter · ${page.querySelectorAll('p,h1,h2,h3,li').length} paragraf`);},
    tspeed(){const R=[1,1.25,1.5,2,.75];ttsRate=R[(R.indexOf(ttsRate)+1)%R.length];$('.rtools [data-a=tspeed] .lbl').textContent=String(ttsRate).replace('.',',')+'×';if(ttsOn)speakFrom(ttsAt);},
    tplay(){if(ttsOn){hush();ttsUi(false);}else{if(!readable().length)return toast('Tidak ada teks untuk dibacakan');speakFrom(ttsAt||firstVisible());}},
    tstop:stopSpeech,tprev(){skip(-1);},tnext(){skip(1);},
    rtheme(v){const c=$('.wd').classList;c.remove('rt-sepia','rt-dark');if(v)c.add('rt-'+v);$$('.rtools [data-a^=rtheme]').forEach(x=>x.classList.toggle('on',x.dataset.a==='rtheme:'+(v||'')));},
    read(){const e=page.isContentEditable;setMode(!e);toast(e?'Mode baca':'Mode edit');},edit(){if(!page.isContentEditable){setMode(true);toast('Mode edit');}},
    ruler(){const r=$('.rbar');r.style.display=getComputedStyle(r).display==='none'?'flex':'none';viewMarks();},
    zoom(v){if(v==='page'){autoFit=false;const[w,h]=dims();setZoom(Math.max(20,Math.min(200,Math.floor(Math.min((desk.clientWidth-12)/(w+2),(desk.clientHeight-24)/(h+2))*100))));desk.scrollTop=0;}else if(v==='fit'){autoFit=true;fit();}else{autoFit=false;setZoom(+v);}},zoomd(d){autoFit=false;setZoom(Math.min(200,Math.max(20,zoom+ +d)));}
  };
  /* ===== tab Sisipkan: perintah tambahan ===== */
  const insMenu=rows=>openWP(curAnchor,`<div class="bmenu">${rows.map(([t],i)=>`<div class="mi" data-i="${i}"><span>${esc(t)}</span></div>`).join('')}</div>`,
    e=>{const m=e.target.closest('[data-i]');if(!m)return;closeWP();rows[+m.dataset.i][1]();});
  const put=h=>exec('insertHTML',h);
  /* ===== Sisipkan › Objek ===== */
  const chooseFile=(accept,fn)=>{const i=document.createElement('input');i.type='file';i.accept=accept;
    i.onchange=async()=>{const f=i.files[0];if(!f)return;try{await fn(f,f.name.split('.').pop().toLowerCase());}catch(e){toast('Berkas tidak bisa disisipkan: '+e.message);}};i.click();};
  async function fileHTML(f,ext){
    await lib('clean',()=>window.WordClean);
    if(ext==='txt')return (await f.text()).split(/\r?\n/).map(l=>`<p>${esc(l)||'<br>'}</p>`).join('');
    if(ext==='html'||ext==='htm')return window.WordClean(new DOMParser().parseFromString(await f.text(),'text/html').body.innerHTML);
    if(ext==='docx'){
      let buf=await f.arrayBuffer(),maths=[];
      await lib('jszip',()=>window.JSZip);await lib('textfx',()=>window.WordFx);await lib('lists',()=>window.WordList);await lib('docxread',()=>window.WordRead);
      try{await lib('omml',()=>window.WordMath);const pr=await WordMath.prepare(buf,window.JSZip);buf=pr.buf;maths=pr.maths;}catch(e){maths=[];toast('Rumus tidak terbaca: '+e.message);}
      let h=await WordRead.read(buf,window.JSZip);
      if(maths.length)h=window.WordMath.inject(h,maths);
      return window.WordClean(h);
    }
    if(ext==='xlsx'||ext==='xls'||ext==='csv'){   /* lembar pertama saja, sebagai tabel */
      await lib('xlsx',()=>window.XLSX);
      const wb=ext==='csv'?XLSX.read(await f.text(),{type:'string',raw:true}):XLSX.read(await f.arrayBuffer(),{type:'array'}),
        rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:false,defval:''}),cols=Math.max(0,...rows.map(r=>r.length));
      if(!cols)throw new Error('lembar kerja kosong');
      if(rows.length*cols>5000)throw new Error('lembar kerja terlalu besar (lebih dari 5.000 sel)');
      return `<table style="width:100%">${rows.map(r=>`<tr>${Array.from({length:cols},(_,c)=>`<td style="border:1px solid #000;padding:2px 6px">${esc(String(r[c]??''))||'<br>'}</td>`).join('')}</tr>`).join('')}</table><p><br></p>`;
    }
    throw new Error('jenis berkas .'+ext+' belum didukung');
  }
  const putFile=h=>{put(h);window.WordList&&window.WordList.renumber(page);dtRefresh(page);stats();};
  function textFromFile(){
    const box=selObj&&selObj.dataset.shape&&!window.WordShape.open.includes(selObj.dataset.shape)?selObj:null;
    chooseFile('.docx,.txt,.html,.htm',async(f,ext)=>{
      const h=await fileHTML(f,ext);
      if(!box||!box.isConnected)return putFile(h);
      /* kotak teks hanya menyimpan teks polos */
      const d=document.createElement('div');d.innerHTML=h;
      d.querySelectorAll('br').forEach(x=>x.replaceWith('\n'));d.querySelectorAll('p,div,h1,h2,h3,h4,li,tr').forEach(x=>x.append('\n'));
      const t=d.textContent.replace(/\n{3,}/g,'\n\n').trim();
      if(!t)return toast('Berkas tidak berisi teks');
      shapeSet(box,{txt:(box.dataset.txt?box.dataset.txt+'\n':'')+t});watchSize(box);pick(box,true);shapeDone();});
  }
  function objDlg(){
    let tab='new',sel=0,file=null;
    const NEW=[['Bagan Excel',()=>acts.chart()],['Lembar Kerja Excel (tabel kosong)',()=>xlsTable()]];
    const d=dlg('Objek',`<div class="ob-tabs" role="tablist"><button role="tab" data-t="new">Buat Baru</button><button role="tab" data-t="file">Buat dari Berkas</button></div>
      <div class="ob-new"><span>Jenis objek:</span><div class="ob-list" role="listbox">${NEW.map((x,i)=>`<div role="option" data-i="${i}">${x[0]}</div>`).join('')}</div></div>
      <div class="ob-file"><span>Nama berkas:</span><div class="ob-row"><input type="text" class="ob-name" readonly placeholder="Belum ada berkas"><button class="ob-browse">Telusuri…</button></div>
      <p>Isi berkas disisipkan ke dokumen: Word, teks, lembar Excel (lembar pertama), atau gambar. Tidak tertaut ke berkas asalnya.</p></div>`,()=>{
      if(tab==='new'){setTimeout(NEW[sel][1]);return;}
      if(!file){toast('Pilih berkasnya dulu');return false;}
      const f=file,ext=f.name.split('.').pop().toLowerCase();
      if(/^(png|jpe?g|gif|bmp|webp)$/.test(ext)){const r=new FileReader();r.onload=()=>putFile(`<img src="${r.result}" data-wrap="in">`);r.readAsDataURL(f);}
      else fileHTML(f,ext).then(putFile).catch(e=>toast('Berkas tidak bisa disisipkan: '+e.message));});
    const q=c=>d.querySelector('.'+c),
      draw=()=>{d.querySelectorAll('[data-t]').forEach(x=>x.setAttribute('aria-selected',x.dataset.t===tab));q('ob-new').hidden=tab!=='new';q('ob-file').hidden=tab!=='file';
        d.querySelectorAll('.ob-list [data-i]').forEach(x=>x.setAttribute('aria-selected',+x.dataset.i===sel));};
    winDlg(d,'Buat objek baru, atau sisipkan isi dari berkas yang sudah ada.');
    d.querySelector('.dg').classList.add('obd','tetap');
    d.querySelector('.db').addEventListener('click',e=>{
      const t=e.target.closest('[data-t]'),o=e.target.closest('[data-i]');
      if(t){tab=t.dataset.t;draw();}else if(o){sel=+o.dataset.i;draw();}
      else if(e.target.closest('.ob-browse'))chooseFile('.docx,.txt,.html,.htm,.xlsx,.xls,.csv,image/*',f=>{file=f;q('ob-name').value=f.name;});});
    q('ob-list').ondblclick=e=>{if(e.target.closest('[data-i]'))d.querySelector('.ok').click();};
    draw();
  }
  /* bantuan tombol ? pada dialog: popup di atas lapisan dialog, warnanya sama dengan bantuan di Warna Lainnya */
  const helpPop=(d,text)=>{
    const h=document.createElement('div');h.className='sg-tip';
    h.innerHTML='<div role="alertdialog" aria-label="Bantuan"><header><b>Bantuan</b><button aria-label="Tutup bantuan">✕</button></header><p></p></div>';
    h.querySelector('p').textContent=text;
    h.onclick=e=>{e.stopPropagation();if(e.target===h||e.target.closest('button'))h.remove();};
    d.appendChild(h);
    /* tepat di bawah tombol ?, panah menunjuk ke tengah tombol */
    const o=h.getBoundingClientRect(),b=d.querySelector('.sg-help').getBoundingClientRect(),c=h.firstChild,
      x=b.left+b.width/2-o.left,y=b.bottom-o.top+4,w=c.offsetWidth,left=Math.max(8,Math.min(x-w+36,o.width-w-8));
    c.style.left=left+'px';c.style.top=y+'px';c.style.maxHeight=(o.height-y-8)+'px';c.style.setProperty('--ax',(x-left)+'px');
  };
  /* dialog bergaya jendela: judul dengan ? dan ✕, tombol OK sebelum Batal, Esc menutup */
  const winDlg=(d,help)=>{
    const g=d.querySelector('.dg');g.classList.add('sgd');
    g.querySelector('h3').insertAdjacentHTML('afterend','<button class="sg-help" title="Bantuan" aria-label="Bantuan">?</button><button class="sg-x" title="Tutup" aria-label="Tutup">✕</button>');
    g.querySelector('.dbt').insertBefore(g.querySelector('.ok'),g.querySelector('.dbt .x'));
    g.querySelector('.sg-x').onclick=()=>d.remove();
    g.querySelector('.sg-help').onclick=()=>helpPop(d,help);
    d.addEventListener('keydown',e=>{if(e.key==='Escape')d.remove();});
  };
  const form=(title,body,ok)=>dlg(title,body,d=>ok(k=>d.querySelector('.'+k).value),'Sisipkan');
  const addShape=(data,w,h,wrap)=>{
    const cv=!data.canvas&&canvasOf(selObj);if(cv){cvInsert(cv,'rect',data,w,h);return 'cv';}
    put(shapeHTML('rect',data.fill,data.line,' data-new="1"',`width:${w}px;height:${h}px`));
    const o=page.querySelector('img[data-new]');if(!o)return;delete o.dataset.new;shapeSet(o,data);pick(o,true);setWrap(o,wrap||'in');watchSize(o);shapeDone();};
  /* digambar ke PNG: gambar SVG tidak ikut tersimpan ke .docx */
  const svgImg=(w,h,body)=>{const im=new Image();im.onload=()=>{const c=document.createElement('canvas');c.width=w*2;c.height=h*2;c.getContext('2d').drawImage(im,0,0,w*2,h*2);
    put(`<p><img src="${c.toDataURL('image/png')}" data-wrap="in" style="width:${w}px;height:${h}px"></p><p><br></p>`);};
    im.src='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Arial,sans-serif" font-size="13">${body}</svg>`);};
  const PAL=['#4472c4','#ed7d31','#a5a5a5','#ffc000','#5b9bd5','#70ad47'];
  const DATE=()=>new Date().toLocaleDateString('id-ID',{day:'numeric',month:'long',year:'numeric'});
  const roman2=n=>{let r='';for(const[v,c]of[[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']])while(n>=v){r+=c;n-=v;}return r;};
  Object.assign(acts,{
    blankpage(){acts.pagebreak();acts.pagebreak();},
    smartart(){
      /* semua tata letak digambar pada kanvas 480x320; t(i) = label, kosong untuk ikon galeri */
      const R=(x,y,w,h,i,t,c,rx=6)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${rx}" fill="${c(i)}"/>`+X(x+w/2,y+h/2,w,t);
      const X=(x,y,w,t,col='#fff')=>{if(t==='')return`<path d="M${x-w/6} ${y}h${w/3}" stroke="${col}" stroke-width="5"/>`;
        const fs=Math.max(8,Math.min(16,(w-8)*1.8/t.length));return`<text x="${x}" y="${y+fs/3}" text-anchor="middle" font-size="${fs}" fill="${col}">${esc(t.slice(0,Math.floor(w*1.8/fs)))}</text>`;};
      const O=(x,y,r,i,t,c)=>`<circle cx="${x}" cy="${y}" r="${r}" fill="${c(i)}"/>`+X(x,y,r*1.7,t);
      const P=(pts,i,c)=>`<polygon points="${pts}" fill="${c(i)}" stroke="#fff" stroke-width="2"/>`;
      const A=(x1,y1,x2,y2)=>{const a=Math.atan2(y2-y1,x2-x1),q=d=>`${x2-11*Math.cos(a+d)},${y2-11*Math.sin(a+d)}`;return`<path d="M${x1} ${y1}L${x2} ${y2}" stroke="#999" stroke-width="3"/><polygon points="${x2},${y2} ${q(.5)} ${q(-.5)}" fill="#999"/>`;};
      const E=(L,f)=>L.map(f).join(''),ang=(i,n)=>i/n*2*Math.PI-Math.PI/2,pt=(i,n,r)=>[240+r*Math.cos(ang(i,n)),160+r*Math.sin(ang(i,n))];
      const ring=(L,c,arrow,shape)=>E(L,(t,i)=>{const n=L.length,[x,y]=pt(i,n,115),[a,b]=pt(i+.33,n,118),[d,e]=pt(i+.67,n,118);return(arrow&&n>1?A(a,b,d,e):'')+(shape==='o'?O(x,y,42,i,t,c):R(x-55,y-24,110,48,i,t,c));});
      const grid=(L,c,cols,hex)=>{const n=L.length,rows=Math.ceil(n/cols),w=460/cols,h=Math.min(120,300/rows),y0=(320-rows*h)/2;return E(L,(t,i)=>{const inRow=Math.min(cols,n-Math.floor(i/cols)*cols),x=240-inRow*w/2+(i%cols)*w,y=y0+Math.floor(i/cols)*h;
        if(!hex)return R(x+5,y+5,w-10,h-10,i,t,c,2);const cx=x+w/2,cy=y+h/2,r=Math.min(w,h)/2-4;return P([0,1,2,3,4,5].map(k=>`${cx+r*1.12*Math.cos(k*Math.PI/3)},${cy+r*Math.sin(k*Math.PI/3)}`).join(' '),i,c)+X(cx,cy,r*1.7,t);});};
      const tree=(L,c,side)=>{const [top,...k]=L,n=k.length||1;if(side){const h=300/n;return R(15,135,130,50,0,top,c)+E(k,(t,i)=>`<path d="M145 160H190V${10+h*i+h/2}H235" fill="none" stroke="#999" stroke-width="3"/>`+R(235,14+h*i,220,h-8,i+1,t,c));}
        const w=470/n;return R(170,50,140,60,0,top,c)+E(k,(t,i)=>`<path d="M240 110V160H${5+w*i+w/2}V210" fill="none" stroke="#999" stroke-width="3"/>`+R(9+w*i,210,w-8,60,i+1,t,c));};
      const pyr=(L,c,inv)=>{const n=L.length,h=300/n;return E(L,(t,i)=>{const k=inv?n-i:i,m=inv?k-1:i+1,a=k*200/n,b=m*200/n,y=10+i*h;return P(`${240-a},${y} ${240+a},${y} ${240+b},${y+h} ${240-b},${y+h}`,i,c)+X(240,y+h*(inv?.45:.6),Math.max(a+b,90),t,t===''||a+b>80?'#fff':'#333');});};
      /* [kategori, nama, keterangan, gambar] */
      const LY=[
        ['Daftar','Blok Dasar','Kumpulan informasi yang tidak berurutan.',(L,c)=>grid(L,c,L.length>4?3:2)],
        ['Daftar','Segi Enam','Gagasan setara dalam susunan sarang lebah.',(L,c)=>grid(L,c,3,true)],
        ['Daftar','Bilah Bertumpuk','Daftar ke bawah, cocok untuk teks panjang.',(L,c)=>{const h=300/L.length;return E(L,(t,i)=>R(20,14+i*h,440,h-8,i,t,c));}],
        ['Daftar','Daftar Bernomor','Butir berurutan dengan nomor di samping.',(L,c)=>{const h=300/L.length,r=Math.min(24,h/2-4);return E(L,(t,i)=>O(40,10+i*h+h/2,r,i,t===''?'':String(i+1),c)+R(80,14+i*h,380,h-8,i,t,c));}],
        ['Proses','Alur Dasar','Langkah berurutan dari kiri ke kanan.',(L,c)=>{const n=L.length,w=(460-(n-1)*24)/n;return E(L,(t,i)=>R(10+i*(w+24),125,w,70,i,t,c)+(i<n-1?A(12+i*(w+24)+w,160,8+(i+1)*(w+24),160):''));}],
        ['Proses','Chevron','Tahapan yang saling menyambung.',(L,c)=>{const w=450/L.length;return E(L,(t,i)=>{const x=5+i*w;return P(`${x},125 ${x+w},125 ${x+w+20},160 ${x+w},195 ${x},195 ${x+20},160`,i,c)+X(x+w/2+10,160,w-20,t);});}],
        ['Proses','Anak Tangga','Kemajuan yang meningkat bertahap.',(L,c)=>{const n=L.length,w=460/n;return E(L,(t,i)=>{const h=(i+1)*290/n;return R(10+i*w,310-h,w-6,h,i,t,c,3);});}],
        ['Proses','Alur Menurun','Langkah berurutan dari atas ke bawah.',(L,c)=>{const n=L.length,h=(300-(n-1)*18)/n;return E(L,(t,i)=>R(110,10+i*(h+18),260,h,i,t,c)+(i<n-1?A(240,10+i*(h+18)+h,240,10+(i+1)*(h+18)):''));}],
        ['Siklus','Siklus Kotak','Tahapan yang berulang.',(L,c)=>ring(L,c,true)],
        ['Siklus','Siklus Lingkaran','Proses berkelanjutan tanpa awal dan akhir.',(L,c)=>ring(L,c,true,'o')],
        ['Siklus','Radial','Butir pertama sebagai pusat.',(L,c)=>{const[m,...k]=L,n=k.length;return E(k,(t,i)=>{const[x,y]=pt(i,n,118);return`<path d="M240 160L${x} ${y}" stroke="#bbb" stroke-width="4"/>`+O(x,y,38,i+1,t,c);})+O(240,160,55,0,m,c);}],
        ['Hierarki','Bagan Organisasi','Butir pertama atasan, sisanya bawahan.',(L,c)=>tree(L,c)],
        ['Hierarki','Hierarki Mendatar','Struktur dari kiri ke kanan.',(L,c)=>tree(L,c,true)],
        ['Hubungan','Target','Lapisan dari luar ke inti.',(L,c)=>{const n=L.length,s=150/n;return E(L,(t,i)=>{const r=150-i*s;return`<circle cx="240" cy="${310-r}" r="${r}" fill="${c(i)}" stroke="#fff" stroke-width="2"/>`+X(240,310-2*r+s,90,t);});}],
        ['Hubungan','Venn','Bagian yang saling beririsan.',(L,c)=>E(L,(t,i)=>{const[x,y]=pt(i,L.length,70),[a,b]=pt(i,L.length,100);return`<circle cx="${x}" cy="${y}" r="80" fill="${c(i)}" fill-opacity=".7"/>`+X(a,b,90,t);})],
        ['Hubungan','Mengerucut','Beberapa faktor menuju hasil terakhir.',(L,c)=>{const k=L.slice(0,-1),h=300/(k.length||1);return E(k,(t,i)=>R(15,14+i*h,170,h-8,i,t,c)+A(190,10+i*h+h/2,315,160))+O(390,160,70,k.length,L[L.length-1],c);}],
        ['Matriks','Matriks Kisi','Empat kuadran atau lebih.',(L,c)=>grid(L,c,2)],
        ['Matriks','Matriks Berjudul','Butir pertama sebagai judul di tengah.',(L,c)=>{const[m,...k]=L;return grid(k,i=>c(i+1),2)+R(170,135,140,50,0,m,c);}],
        ['Piramida','Piramida','Dari puncak ke dasar.',(L,c)=>pyr(L,c)],
        ['Piramida','Piramida Terbalik','Dari luas ke sempit.',(L,c)=>pyr(L,c,true)]];
      const col=i=>PAL[i%PAL.length],grey=()=>'#b5b5b5',svg=(b,w)=>`<svg viewBox="0 0 480 320" width="${w}" font-family="Arial,sans-serif">${b}</svg>`;
      const cats=['Semua',...new Set(LY.map(l=>l[0]))];let cur=0;
      const d=dlg('Pilih Grafik SmartArt',`<style>.sa{display:grid;grid-template-columns:120px 1fr 220px;gap:8px;width:min(760px,86vw);max-height:58vh}.sa>div{overflow:auto;min-height:0;border:1px solid #ddd;padding:4px}.sa button{border:2px solid transparent;background:none;margin:0;padding:4px;min-width:0;cursor:pointer;color:inherit}.sa button.on{background:#c5d5f0;border-color:#8aa8dc}.sac button{display:block;width:100%;text-align:left}.sag{display:grid;grid-template-columns:repeat(auto-fill,minmax(76px,1fr));gap:4px;align-content:start}.sag svg,.sap svg{width:100%;height:auto}.sa .sag{grid-template-columns:repeat(3,1fr);grid-auto-rows:max-content;gap:6px}.sa .sag button{height:auto;line-height:0;border:1px solid #ddd;padding:3px}.sa .sag button.on{border:2px solid #2b579a}.sa .sag button[hidden]{display:none}.sa .sag svg{display:block;aspect-ratio:3/2}.wd .sa label{display:block}.wd .sa .v{display:block;width:100%;box-sizing:border-box;margin-top:4px}@media(max-width:640px){.sa{display:flex;flex-direction:column;overflow:auto;gap:8px}.sa>div{flex:none;overflow:visible}.sa>.sac{display:flex;gap:6px;overflow-x:auto;border:0;padding:0 0 4px}.sa .sac button{flex:none;width:auto;white-space:nowrap;padding:7px 14px;border:1px solid #bbb;border-radius:0}.sa .sac button.on{background:#c5d5f0;border-color:#2b579a}.sa>.sag{grid-template-columns:repeat(3,1fr);grid-auto-rows:max-content;gap:6px;max-height:23vh;overflow:auto}.sa .sag button{height:auto;line-height:0;border:1px solid #ddd;padding:3px}.sa .sag button.on{border:2px solid #2b579a}.sa .sag button[hidden]{display:none}.sag svg{display:block;aspect-ratio:3/2}.sap svg{display:block;max-height:17vh;margin:auto}.sa .sad{margin:2px 0 8px}.wd .sa label{display:block}.wd .sa .v{display:block;width:100%;box-sizing:border-box;margin-top:4px}}</style>
        <div class="sa"><div class="sac">${cats.map((k,i)=>`<button data-k="${k}" class="${i?'':'on'}">${k}</button>`).join('')}</div>
        <div class="sag">${LY.map((l,i)=>`<button data-l="${i}" title="${l[1]}">${svg(l[3](['','','','',''],grey),72)}</button>`).join('')}</div>
        <div><div class="sap"></div><b class="san"></b><p class="sad"></p><label>Isi (satu baris satu butir, maks. 6)<textarea class="v" rows="5" style="width:100%">Butir 1\nButir 2\nButir 3\nButir 4\nButir 5</textarea></label></div></div>`,
        w=>{const L=items();if(!L.length){toast('Isi minimal satu butir');return false;}svgImg(480,320,LY[cur][3](L,col));});
      d.querySelector('.dg').style.maxWidth='96vw';d.querySelector('.dg').classList.add('tetap','sart');
      const items=()=>d.querySelector('.v').value.split('\n').map(x=>x.trim()).filter(Boolean).slice(0,6);
      const show=()=>{const l=LY[cur],L=items();d.querySelector('.sap').innerHTML=svg(L.length?l[3](L,col):'',200);d.querySelector('.san').textContent=l[1];d.querySelector('.sad').textContent=l[2];
        d.querySelectorAll('[data-l]').forEach(b=>b.classList.toggle('on',+b.dataset.l===cur));};
      d.querySelector('.v').oninput=show;
      d.querySelector('.sa').onclick=e=>{const b=e.target.closest('button');if(!b)return;
        if(b.dataset.l){cur=+b.dataset.l;return show();}
        const k=b.dataset.k;d.querySelectorAll('[data-k]').forEach(x=>x.classList.toggle('on',x===b));
        d.querySelectorAll('[data-l]').forEach(x=>x.hidden=k!=='Semua'&&LY[+x.dataset.l][0]!==k);
        if(k!=='Semua'&&LY[cur][0]!==k){cur=LY.findIndex(l=>l[0]===k);show();}};
      show();},
    video(){const u=prompt('Alamat video (URL)','https://');if(u&&!/^https?:\/\/.+/i.test(u))return toast('Alamat harus diawali http:// atau https://');if(u)put(`<a href="${attr(u)}">▶ Video: ${esc(u)}</a>&nbsp;`);},
    bookmark(){const all=[...page.querySelectorAll('[id^="bm-"]')];
      insMenu([['+ Tambah penanda di sini',()=>{const n=(prompt('Nama penanda')||'').trim().replace(/[^\w-]+/g,'-');if(!n)return;focus();const g=getSelection();if(!g.rangeCount)return;const r=g.getRangeAt(0).cloneRange();r.collapse(true);const m=document.createElement('span');m.id='bm-'+n;m.textContent='\u200b';r.insertNode(m);toast('Penanda ditambahkan');shapeDone();}],...all.map(e=>['Ke: '+e.id.slice(3),()=>e.scrollIntoView({block:'center'})])]);},
    comment(){addComment();},
    textbox(){textGallery();},
    wordart(){
      /* galeri 5x3 dengan 15 gaya yang sama seperti Efek Teks di Beranda */
      const g=getSelection(),sel=g.rangeCount&&page.contains(g.anchorNode)?g.toString().trim():'';
      openWP(curAnchor,`<div style="display:grid;grid-template-columns:repeat(5,48px);gap:8px;padding:8px">${WART.map((_,n)=>waBtn(n).replace('data-a="wa:','data-w="')).join('')}</div>`,e=>{
        const t=e.target.closest('[data-w]');if(!t)return;closeWP();const[tc,to,fx]=WART[+t.dataset.w];
        if(sel){focus();document.execCommand('delete');}
        const txt=sel||'Teks Anda';
        addShape({fill:'none',line:'none',tc,to,tsh:fx==='shadow'?'br':'',tgl:fx==='glow'?tc+'|8':'',txt,ts:40},Math.min(560,Math.max(260,txt.length*22)),80,'front');
        if(!sel)acts.tedit();});},
    dropcap(){const b=curBlock();if(!b)return toast('Letakkan kursor di paragraf dulu');
      const set=size=>()=>{const old=b.querySelector('[data-dc]');if(old)old.replaceWith(old.textContent);b.normalize();
        if(size){const w=document.createTreeWalker(b,NodeFilter.SHOW_TEXT);let n;while((n=w.nextNode())&&!n.textContent.trim());if(!n)return toast('Paragraf masih kosong');
          const i=n.textContent.search(/\S/),r=document.createRange();r.setStart(n,i);r.setEnd(n,i+1);const sp=document.createElement('span');sp.dataset.dc='1';sp.style.cssText=`float:left;font-size:${size}pt;line-height:.85;padding-right:4px`;r.surroundContents(sp);}shapeDone();};
      insMenu([['Tidak ada',set(0)],['Turun 2 baris',set(30)],['Turun 3 baris',set(44)]]);},
    quick(){const a=curAnchor,g=getSelection();let html='';
      if(g.rangeCount&&!g.isCollapsed&&page.contains(g.anchorNode)){const d=document.createElement('div');d.append(g.getRangeAt(0).cloneContents());html=d.innerHTML;}
      /* data lama berupa teks biasa */
      const all=()=>store.get('qp',[]).map(x=>typeof x==='string'?{n:x.slice(0,30),h:esc(x).replace(/\n/g,'<br>'),k:'qp'}:x);
      const ins=async it=>{await lib('clean',()=>window.WordClean);const h=window.WordClean(it.h),brk='<div class="pb" style="page-break-after:always;border-top:1px dashed #999;text-align:center;color:#999;font-size:9pt" contenteditable="false">Pemisah halaman</div>';
        if(it.o!=='p'&&it.o!=='pg')return put(h);
        /* paragraf dipecah dulu agar blok tidak menyatu dengan teks sebelum dan sesudahnya */
        exec('insertParagraph');if(it.o==='pg')return put(`${brk}<div>${h}</div>${brk}<p><br></p>`);put(h);exec('insertParagraph');};
      const bbForm=(title,it,done)=>{const cats=[...new Set(['Umum',...all().map(x=>x.c).filter(Boolean)])],opt=(l,v)=>l.map(([a,t])=>`<option value="${attr(a)}"${a===v?' selected':''}>${esc(t)}</option>`).join('');
        const m=dlg(title,`<label>Nama:<input type="text" class="bm-n" value="${attr(it.n)}"></label><label>Galeri:<select class="bm-k">${opt(Object.entries(GLR),it.k)}</select></label>
<label>Kategori:<select class="bm-c">${opt([...cats.map(c=>[c,c]),['+','Buat kategori baru…']],it.c||'Umum')}</select></label><label>Deskripsi:<textarea class="bm-d" rows="3">${esc(it.d||'')}</textarea></label>
<label>Simpan di:<select><option>Building Blocks.dotx</option></select></label><label>Opsi:<select class="bm-o">${opt(Object.entries(OPS),it.o||'c')}</select></label>`,()=>{
          const v=c=>m.querySelector('.'+c).value,n=v('bm-n').trim();if(!n)return false;
          done({n,k:v('bm-k'),c:v('bm-c'),d:v('bm-d').trim(),o:v('bm-o')});});
        winDlg(m,'Atur nama, galeri, kategori, deskripsi, dan cara blok disisipkan.');m.querySelector('.dg').classList.add('bbm','tetap');
        const nm=m.querySelector('.bm-n'),ok=m.querySelector('.ok'),cek=()=>{ok.disabled=!nm.value.trim();};nm.oninput=cek;cek();
        const c=m.querySelector('.bm-c');let last=c.value;c.onchange=()=>{if(c.value!=='+'){last=c.value;return;}const n=(prompt('Nama kategori baru')||'').trim().slice(0,30);
          if(!n){c.value=last;return;}c.add(new Option(n,n),c.options[c.length-1]);c.value=last=n;};};
      const save=k=>()=>{if(!html.trim())return toast('Blok teks dulu');const t=document.createElement('div');t.innerHTML=html;
        bbForm('Buat Blok Penyusun Baru',{n:(t.textContent.trim()||'Bagian').slice(0,30),k},nx=>{store.set('qp',[...all(),{...nx,h:html}]);toast('Disimpan');});};
      /* Properti Dokumen: kunci lama (instansi, kata) dipertahankan agar isian tersimpan tetap terbaca */
      const PROPS=[['abstrak','Abstrak'],['penulis','Penulis'],['kategori','Kategori'],['komentar','Komentar'],['instansi','Perusahaan'],['alamat','Alamat Perusahaan'],['email','Email Perusahaan'],['faks','Faks Perusahaan'],['telepon','Telepon Perusahaan'],['kata','Kata Kunci'],['manajer','Manajer'],['terbit','Tanggal Terbit'],['status','Status'],['subjek','Subjek'],['judul','Judul']];
      const propVal=k=>store.get('docprops',{})[k]||(k==='judul'?name.replace(/\.docx$/i,''):'');
      const prop=([key,label])=>[label,()=>{const d=dlg(label,`<label>Isi: <input type="text" class="pv nm" value="${attr(propVal(key))}"></label>`,
          d=>{const v=d.querySelector('.pv').value.trim();store.set('docprops',{...store.get('docprops',{}),[key]:v});put(esc(v||`[${label}]`));},'Sisipkan');
        winDlg(d,'Isi nilai properti, lalu tekan Sisipkan.');d.querySelector('.dg').classList.add('tetap');}];
      const fieldDlg=()=>{
        /* posisi kursor dicatat sebelum dialog mengambil fokus */
        const tb=tblNow(),cell=tb&&curCell(),blk=curBlock(),hal=blk?pageOf(blk):1,jml=page.lastElementChild?pageOf(page.lastElementChild):1,
          kata=(page.innerText.match(/\S+/g)||[]).length,huruf=page.innerText.replace(/\s/g,'').length;
        const CAT={t:'Tanggal dan Waktu',o:'Otomasi Dokumen',d:'Informasi Dokumen',r:'Persamaan dan Rumus',i:'Indeks dan Tabel',l:'Tautan dan Referensi',m:'Gabung Surat',n:'Penomoran',u:'Informasi Pengguna'};
        /* [nama, kategori, jenis pilihan, keterangan, sintaks] */
        const F=[['=','r','f','Menghitung hasil sebuah rumus','= Rumus [\\# "Format angka"]'],['Author','d','v','Nama penulis dokumen','AUTHOR ["NamaBaru"]'],['Comments','d','v','Komentar pada properti dokumen','COMMENTS ["TeksBaru"]'],
          ['Date','t','t','Tanggal hari ini, diperbarui otomatis','DATE [\\@ "Format"]'],['DocProperty','d','p','Nilai salah satu properti dokumen','DOCPROPERTY Nama'],['FileName','d','-','Nama berkas dokumen','FILENAME'],
          ['Fill-in','m','x','Menyisipkan teks isian Anda','FILLIN "Teks"'],['Keywords','d','v','Kata kunci dokumen','KEYWORDS ["TeksBaru"]'],['NumChars','d','n','Jumlah karakter tanpa spasi','NUMCHARS [\\* Format]'],
          ['NumPages','d','n','Jumlah halaman dokumen','NUMPAGES [\\* Format]'],['NumWords','d','n','Jumlah kata dokumen','NUMWORDS [\\* Format]'],['Page','n','n','Nomor halaman saat ini','PAGE [\\* Format]'],
          ['Quote','l','x','Menyisipkan teks yang dikutip','QUOTE "Teks"'],['Subject','d','v','Subjek dokumen','SUBJECT ["TeksBaru"]'],['Symbol','r','s','Menyisipkan karakter menurut kodenya','SYMBOL Kode'],
          ['Time','t','t','Waktu saat ini, diperbarui otomatis','TIME [\\@ "Format"]'],['Title','d','v','Judul dokumen','TITLE ["TeksBaru"]'],['UserName','u','v','Nama pengguna','USERNAME ["NamaBaru"]'],
          ['AddressBlock','m','-','Menyisipkan penampung blok alamat','ADDRESSBLOCK'],['GreetingLine','m','-','Menyisipkan penampung baris salam','GREETINGLINE'],['MergeField','m','x','Menyisipkan penampung bidang gabung','MERGEFIELD Nama'],
          ['AutoText','l','a','Menyisipkan entri AutoText','AUTOTEXT Nama'],['AutoTextList','l','a','Memilih dari daftar AutoText','AUTOTEXTLIST Nama'],['Hyperlink','l','x','Menyisipkan tautan','HYPERLINK "Alamat"'],['IncludePicture','l','x','Menyisipkan gambar dari alamat','INCLUDEPICTURE "Alamat"'],['PageRef','l','b','Nomor halaman sebuah penanda','PAGEREF Penanda'],
          ['Compare','o','e','Membandingkan dua nilai (hasil 1 atau 0)','COMPARE 5 > 3'],['If','o','e','Memilih teks menurut syarat','IF 5 > 3 "Ya" "Tidak"'],['UserAddress','u','v','Alamat pengguna','USERADDRESS ["AlamatBaru"]'],['UserInitials','u','v','Inisial pengguna','USERINITIALS ["InisialBaru"]'],
          /* tidak didukung: tetap terdaftar seperti Word, tetapi OK dimatikan */
          ...Object.entries({t:'CreateDate EditTime PrintDate SaveDate',o:'DocVariable GoToButton MacroButton Print Private',d:'Info LastSavedBy Template',r:'Advance Eq',i:'Index RD TA TC TOA TOC XE',l:'Bibliography Citation IncludeText Link NoteRef Ref StyleRef',m:'Ask Database MergeRec MergeSeq Next NextIf Set SkipIf',n:'AutoNum AutoNumLgl AutoNumOut BarCode BidiOutline DisplayBarcode ListNum MergeBarcode RevNum Section SectionPages Seq'}).flatMap(([k,v])=>v.split(' ').map(n=>[n,k,'0','Belum didukung di aplikasi ini',n.toUpperCase()]))];
        F.sort((a,b)=>a[0]==='='?-1:b[0]==='='?1:a[0].localeCompare(b[0]));
        const atx=()=>all().filter(x=>x.k==='at'),bms=()=>[...page.querySelectorAll('[id^="bm-"]')];
        const KEY={AUTHOR:'penulis',COMMENTS:'komentar',KEYWORDS:'kata',SUBJECT:'subjek',TITLE:'judul',USERNAME:'pengguna',USERADDRESS:'alamatpengguna',USERINITIALS:'inisial'};
        const huruf26=(n,a)=>n<1?String(n):String.fromCharCode(a+(n-1)%26).repeat(Math.ceil(n/26));
        const NF={Arabic:n=>String(n),alphabetic:n=>huruf26(n,97),ALPHABETIC:n=>huruf26(n,65),roman:n=>roman(n),ROMAN:n=>roman(n).toUpperCase()};
        const nilai=(src,fmt)=>{if(!cell&&/ABOVE|BELOW|LEFT|RIGHT|\b[A-Z]\d+\b/i.test(src))throw new Error('Rujukan sel hanya bisa dipakai di dalam tabel');
          const v=fmtNum(calc(tb,cell,src),fmt);if(v===null)throw new Error('Format angka tidak dikenali');return v;};
        /* kode bidang -> disisipkan ke dokumen; false bila kodenya salah */
        const run=code=>{const m=code.trim().match(/^(=|[A-Za-z-]+)\s*([\s\S]*)$/),nm=m?m[1].toUpperCase():'',rest=m?m[2]:'',
            sw=c=>rest.match(new RegExp('\\\\'+c+'\\s*(?:"([^"]*)"|(\\S+))'))?.slice(1).find(x=>x!==undefined),arg=rest.replace(/\\[#@*]\s*(?:"[^"]*"|\S+)/g,'').trim().replace(/^"([\s\S]*)"$/,'$1');
          const num=n=>(NF[sw('\\*')]||NF.Arabic)(n);
          try{
            if(nm==='=')put(esc(nilai('='+arg,sw('#')||'')));
            else if(nm==='DATE'||nm==='TIME'){const f=sw('@')||(nm==='DATE'?'dd/MM/yyyy':'HH:mm');put(`<span class="dt" data-new="1" data-fmt="${attr(f)}" data-lang="id">${esc(dtText(f,'id'))}</span>\u200B`);
              const x=page.querySelector('.dt[data-new]');if(x){delete x.dataset.new;x.contentEditable='false';}}
            else if(nm==='ADDRESSBLOCK'||nm==='GREETINGLINE')put(esc(`«${F.find(x=>x[0].toUpperCase()===nm)[0]}»`));
            else if(nm==='MERGEFIELD'){if(!arg)throw new Error('Isi nama bidangnya dulu');put(esc(`«${arg}»`));}
            else if(nm==='AUTOTEXT'||nm==='AUTOTEXTLIST'){const x=atx().find(y=>y.n===arg);if(!x)throw new Error('Entri AutoText tidak ditemukan');ins(x);}
            else if(nm==='HYPERLINK'||nm==='INCLUDEPICTURE'){if(!/^https?:\/\/\S+$/i.test(arg))throw new Error('Alamat harus diawali http:// atau https://');put(nm==='HYPERLINK'?`<a href="${attr(arg)}">${esc(arg)}</a>&nbsp;`:`<img src="${attr(arg)}" style="max-width:100%">`);}
            else if(nm==='PAGEREF'){const x=bms().find(y=>y.id==='bm-'+arg);if(!x)throw new Error('Penanda tidak ditemukan');put(esc(num(pageOf(x.parentElement))));}
            else if(nm==='IF'||nm==='COMPARE'){const c=rest.replace(/\\\*\s*MERGEFORMAT/i,'').match(/^\s*("[^"]*"|[^\s<>=]+)\s*(<>|<=|>=|=|<|>)\s*("[^"]*"|\S+)\s*([\s\S]*)$/);if(!c)throw new Error('Tulis syaratnya, misalnya 5 > 3');
              const u=v=>v.replace(/^"|"$/g,''),x=u(c[1]),y=u(c[3]),angka=x.trim()&&y.trim()&&!isNaN(x)&&!isNaN(y),a=angka?+x:x,b=angka?+y:y,ok={'=':a===b,'<>':a!==b,'<':a<b,'>':a>b,'<=':a<=b,'>=':a>=b}[c[2]];
              const t=(c[4].match(/"[^"]*"|\S+/g)||[]).map(u);put(esc(nm==='COMPARE'?(ok?'1':'0'):(t[ok?0:1]||'')));}
            else if(KEY[nm]){if(arg)store.set('docprops',{...store.get('docprops',{}),[KEY[nm]]:arg});const v=arg||propVal(KEY[nm]);if(!v)throw new Error('Isi nilainya dulu');put(esc(v));}
            else if(nm==='DOCPROPERTY'){const x=PROPS.find(y=>y[1].toLowerCase()===arg.toLowerCase());if(!x)throw new Error('Properti tidak dikenali');put(esc(propVal(x[0])||`[${x[1]}]`));}
            else if(nm==='FILENAME')put(esc(name));
            else if(nm==='PAGE')put(esc(num(hal)));else if(nm==='NUMPAGES')put(esc(num(jml)));else if(nm==='NUMWORDS')put(esc(num(kata)));else if(nm==='NUMCHARS')put(esc(num(huruf)));
            else if(nm==='QUOTE'||nm==='FILLIN'){if(!arg)throw new Error('Isi teksnya dulu');put(esc(arg));}
            else if(nm==='SYMBOL'){const n=Number(arg);if(!(n>31&&n<=0x10FFFF))throw new Error('Kode karakter tidak valid');put(esc(String.fromCodePoint(n)));}
            else throw new Error(F.some(x=>x[0].toUpperCase()===nm)?'Bidang ini belum didukung':'Kode bidang tidak dikenali');
          }catch(e){toast(e.message);return false;}
          return true;};
        const d=dlg('Bidang',`<div class="fl-l"><label>Kategori:<select class="fl-cat"><option value="">(Semua)</option>${Object.entries(CAT).map(([k,t])=>`<option value="${k}">${t}</option>`).join('')}</select></label>
<span>Nama bidang:</span><div class="fl-list" role="listbox"></div></div><div class="fl-r"><b class="fl-h"></b><div class="fl-p"></div><div class="fl-c" hidden><label>Kode bidang:<input type="text" class="fl-code" autocomplete="off" spellcheck="false"></label><small></small></div></div>
<label class="sg-ck fl-mf"><input type="checkbox" class="fl-keep" checked><span>Pertahankan pemformatan saat memperbarui</span></label>
<div class="fl-ds">Keterangan:<span></span></div>`,()=>run(q('fl-code').value+(q('fl-keep').checked&&!/^=/.test(q('fl-code').value)?' \\* MERGEFORMAT':'')));
        const q=c=>d.querySelector('.'+c);let cur=F[0],codes=false;
        const quote=v=>v?` "${v.replace(/"/g,'”')}"`:'';
        /* pilihan di panel kanan selalu diterjemahkan ke kode bidang */
        const sync=()=>{const[n,,k]=cur,v=q('fl-v')?.value||'';
          q('fl-code').value=k==='f'?'= ':k==='t'?`${n.toUpperCase()} \\@ "${v}"`:k==='n'?`${n.toUpperCase()} \\* ${v}`:k==='p'?`DOCPROPERTY "${v}"`:k==='s'?`SYMBOL ${v}`:k==='e'?`${n.toUpperCase()} ${v}`:k==='a'||k==='b'?`${n.toUpperCase()} "${v}"`:n.toUpperCase().replace('-','')+quote(v);};
        const show=()=>{const[n,,k,ds,syn]=cur,opt=a=>a.map(([v,t])=>`<option value="${attr(v)}">${esc(t)}</option>`).join('');
          q('fl-p').innerHTML=k==='f'?'<span>Ketuk tombol di bawah untuk mengatur rumus</span><button type="button" class="fl-f">Rumus…</button>'
            :k==='t'?`<label>Format:<select class="fl-v" size="5">${opt(DT_FMT.id.filter(f=>n==='Time'?!/[dMy]/.test(f):/[dMy]/.test(f)).map(f=>[f,dtText(f,'id')]))}</select></label>`
            :k==='n'?`<label>Format:<select class="fl-v">${opt([['Arabic','1, 2, 3, …'],['alphabetic','a, b, c, …'],['ALPHABETIC','A, B, C, …'],['roman','i, ii, iii, …'],['ROMAN','I, II, III, …']])}</select></label>`
            :k==='p'?`<label>Properti:<select class="fl-v" size="5">${opt(PROPS.map(x=>[x[1],x[1]]))}</select></label>`
            :k==='-'?'<span>Bidang ini tidak punya pilihan.</span>'
            :k==='0'?'<span>Bidang ini belum didukung di aplikasi ini.</span>'
            :k==='a'||k==='b'?`<label>${k==='a'?'Entri AutoText:':'Penanda:'}<select class="fl-v" size="5">${opt(k==='a'?atx().map(x=>[x.n,x.n]):bms().map(x=>[x.id.slice(3),x.id.slice(3)]))}</select></label>`
            :k==='e'?`<label>Syarat:<input type="text" class="fl-v" value="${attr(syn.replace(/^\S+ /,''))}"></label>`
            :`<label>${k==='s'?'Kode karakter:':k==='x'?'Teks:':'Nilai baru (boleh kosong):'}<input type="text" class="fl-v"${k==='s'?' inputmode="numeric" placeholder="169"':''} value="${k==='v'?attr(propVal(KEY[n.toUpperCase()])):''}"></label>`;
          const sel=q('fl-p').querySelector('select');if(sel&&sel.selectedIndex<0)sel.selectedIndex=0;
          q('ok').disabled=k==='0';q('fl-opt').disabled=k==='f'||k==='-'||k==='0';d.querySelector('.fl-ds span').textContent=ds;d.querySelector('.fl-c small').textContent=syn;sync();};
        const choose=n=>{cur=F.find(x=>x[0]===n);q('fl-list').querySelectorAll('[data-fn]').forEach(x=>x.setAttribute('aria-selected',x.dataset.fn===n));show();};
        const list=()=>{const c=q('fl-cat').value,L=F.filter(x=>!c||x[1]===c);q('fl-list').innerHTML=L.map(x=>`<div role="option" data-fn="${x[0]}">${x[0]==='='?'= (Formula)':x[0]}</div>`).join('');choose(L.some(x=>x===cur)?cur[0]:L[0][0]);};
        const toggle=()=>{codes=!codes;q('fl-p').hidden=codes;q('fl-c').hidden=!codes;q('fl-h').textContent=codes?'Properti bidang lanjutan':'Properti bidang';q('fl-opt').hidden=!codes;q('fl-kb').textContent=codes?'Sembunyikan Kode':'Kode Bidang';};
        winDlg(d,'Pilih bidang, atur pilihannya, lalu tekan OK. Tanggal dan waktu diperbarui otomatis; bidang lain disisipkan sebagai teks hasilnya.');
        d.querySelector('.dg').classList.add('bbo','fld','tetap');
        d.querySelector('.dbt').insertAdjacentHTML('afterbegin','<button type="button" class="fl-kb">Kode Bidang</button><button type="button" class="fl-opt" hidden>Opsi…</button>');q('fl-opt').onclick=toggle;
        q('fl-h').textContent='Properti bidang';q('fl-kb').onclick=toggle;q('fl-cat').onchange=list;
        q('fl-p').oninput=q('fl-p').onchange=sync;
        q('fl-list').onclick=e=>{const x=e.target.closest('[data-fn]');if(x)choose(x.dataset.fn);};
        /* Rumus…: sama dengan dialog Formula di Word, OK langsung menyisipkan */
        q('fl-p').onclick=e=>{if(!e.target.closest('.fl-f'))return;
          const opt=a=>'<option value=""></option>'+a.map(x=>`<option>${x}</option>`).join('');
          const f=dlg('Rumus',`<label>Rumus:<input type="text" class="rm-x" value="=" autocomplete="off" autocapitalize="characters" spellcheck="false"></label><label>Format angka:<select class="rm-n">${opt(NUMF)}</select></label>
<label>Tempel fungsi:<select class="rm-f">${opt(Object.keys(FN))}</select></label><label>Tempel markah:<select disabled></select></label>`,()=>{
            if(!run(`= ${x.value.replace(/^\s*=/,'')}${num.value?` \\# "${num.value}"`:''}`))return false;d.remove();});
          winDlg(f,'Tulis rumus diawali =, misalnya =2500*4 atau, di dalam tabel, =SUM(ABOVE).');f.querySelector('.dg').classList.add('tetap');
          const x=f.querySelector('.rm-x'),num=f.querySelector('.rm-n'),ok=f.querySelector('.ok'),cek=()=>{ok.disabled=!x.value.replace(/[=\s]/g,'');};
          x.oninput=cek;cek();
          f.querySelector('.rm-f').onchange=ev=>{const n=ev.target.value;ev.target.value='';if(!n)return;x.value=(x.value||'=')+n+(FN[n][0]?'()':'');cek();x.focus();const at=x.value.length-(FN[n][0]?1:0);x.setSelectionRange(at,at);};};
        list();};
      /* Pengatur Blok Penyusun: daftar, pratinjau, dan Edit Properti seperti Word */
      const GLR={at:'AutoText',qp:'Bagian Cepat'},OPS={c:'Sisipkan isi saja',p:'Sisipkan isi dalam paragrafnya sendiri',pg:'Sisipkan isi di halamannya sendiri'};
      const organize=async()=>{await lib('clean',()=>window.WordClean);
        const d=dlg('Pengatur Blok Penyusun',`<div class="bb-l"><span>Blok penyusun:</span><div class="bb-list"><table><thead><tr><th>Nama</th><th>Galeri</th><th>Kategori</th><th>Templat</th><th>Perilaku</th></tr></thead><tbody></tbody></table></div>
<div class="bb-act"><button type="button" data-q="edit">Edit Properti…</button><button type="button" data-q="del">Hapus</button><button type="button" data-q="ins">Sisipkan</button></div></div>
<div class="bb-r"><span>Ketuk blok penyusun untuk melihat pratinjaunya</span><div class="bb-pv"><div class="bb-page"></div></div><span class="bb-nm"></span><small class="bb-ds"></small></div>`,()=>{});
        winDlg(d,'Pilih blok di daftar, lalu sisipkan, ubah propertinya, atau hapus.');
        d.querySelector('.dg').classList.add('bbo','tetap');d.querySelector('.ok').remove();d.querySelector('.dbt .x').textContent='Tutup';
        const q=c=>d.querySelector('.'+c),body=d.querySelector('tbody');let L,sel=0;
        const choose=i=>{sel=i;const it=L[i];[...body.rows].forEach((r,n)=>r.setAttribute('aria-selected',n===i));
          q('bb-page').innerHTML=it?window.WordClean(it.h):'';q('bb-nm').textContent=it?it.n:'';q('bb-ds').textContent=it?.d||'';
          d.querySelectorAll('[data-q]').forEach(b=>b.disabled=!it);};
        const draw=pick=>{L=all().sort((a,b)=>GLR[a.k].localeCompare(GLR[b.k])||a.n.localeCompare(b.n));
          body.innerHTML=L.map((x,i)=>`<tr data-r="${i}">${[x.n,GLR[x.k],x.c||'Umum','Normal',OPS[x.o||'c']].map(v=>`<td>${esc(v)}</td>`).join('')}</tr>`).join('')||'<tr><td colspan="5">Belum ada blok tersimpan.</td></tr>';
          const j=pick?L.findIndex(x=>x.n===pick.n&&x.h===pick.h&&x.k===pick.k):-1;choose(j<0?Math.max(0,Math.min(sel,L.length-1)):j);};
        const same=(x,it)=>x.n===it.n&&x.h===it.h&&x.k===it.k;
        const edit=it=>bbForm('Ubah Blok Penyusun',it,nx=>{store.set('qp',all().map(x=>same(x,it)?{...it,...nx}:x));draw({...it,...nx});});
        d.querySelector('.db').addEventListener('click',e=>{const r=e.target.closest('[data-r]'),t=e.target.closest('[data-q]');
          if(r)return choose(+r.dataset.r);if(!t)return;const it=L[sel];if(!it)return;
          if(t.dataset.q==='ins'){d.remove();ins(it);}else if(t.dataset.q==='edit')edit(it);
          else if(confirm(`Hapus blok penyusun "${it.n}"?`)){store.set('qp',all().filter(x=>!same(x,it)));draw();}});
        body.ondblclick=e=>{if(e.target.closest('[data-r]')){const it=L[sel];d.remove();ins(it);}};
        draw();};
      const panel=(list,foot,onPick,w='min(340px,92vw)')=>{if(!curAnchor)return;openWP(curAnchor,`<div class="qpp" style="width:${w};max-width:92vw"><div class="qpb">${list}</div><div class="qpf">${foot}</div></div>`,e=>{const x=e.target.closest('[data-g],[data-c]');if(x)onPick(x.dataset.g,x.dataset.c);});};
      const galeri=async(k,foot)=>{await lib('clean',()=>window.WordClean);curAnchor=a;
        const L=all().filter(x=>x.k===k),cats=[...new Set(L.map(x=>x.c||'Umum'))];
        const list=cats.map(c=>GH(esc(c))+L.map((x,i)=>(x.c||'Umum')!==c?'':`<div class="qp-it" data-g="${i}"><b>${esc(x.n)}</b><div class="qp-pv"><div>${window.WordClean(x.h)}</div></div></div>`).join('')).join('');
        panel(list||'<div class="qp-it">Belum ada AutoText tersimpan.</div>',foot,(g,c)=>{if(c==='save'&&!html.trim())return;closeWP();if(c==='save')save(k)();else if(g!==undefined)ins(L[+g]);});};
      const saveRow=(k,t)=>`<div class="mi${html.trim()?'':' eqoff'}" data-c="save">${ICS('<path d="M5 3h12l3 3v15H5zM8 3v6h8V3M8 21v-7h9v7"/>')}<span>${t}</span></div>`;
      const autotext=()=>galeri('at',saveRow('at','Simpan Pilihan ke Galeri AutoText'));
      const IC={at:'<path d="M4 6h10M4 11h8M4 16h6M17 4v16M15 4h4M15 20h4"/>',dp:'<path d="M5 3h10l4 4v14H5zM8 13h8"/>',fl:'<rect x="3" y="8" width="18" height="8"/><path d="M7 12h10"/>',bb:'<path d="M6 3h13v18H6zM3 7h3M3 12h3M3 17h3M10 8h5"/>',sv:'<path d="M5 3h12l3 3v15H5zM8 3v6h8V3M8 21v-7h9v7"/>'};
      const MENU=[['at','AutoText',true,()=>autotext()],['dp','Properti Dokumen',true,()=>panel(PROPS.map((x,i)=>`<div class="mi" data-g="${i}"><span>${x[1]}</span></div>`).join(''),`<div class="mi" data-c="back"><span>‹ Kembali</span></div>`,(g,c)=>{closeWP();curAnchor=a;if(c)utama();else prop(PROPS[+g])[1]();})],['fl','Bidang…',false,()=>{closeWP();fieldDlg();}],
        ['bb','Pengatur Blok Penyusun…',false,()=>{closeWP();organize();}],['sv','Simpan Pilihan ke Galeri Bagian Cepat…',false,()=>{closeWP();save('qp')();}]];
      const row=([k,t,sub],i)=>`<div class="mi${k==='sv'&&!html.trim()?' eqoff':''}" data-c="${i}">${ICS(IC[k])}<span>${t}</span>${sub?'<b>▸</b>':''}</div>`;
      const utama=async()=>{const qp=all().filter(x=>x.k==='qp');if(qp.length)await lib('clean',()=>window.WordClean);curAnchor=a;
        const list=qp.map((x,i)=>`<div class="qp-it" data-g="${i}"><b>${esc(x.n)}</b><div class="qp-pv"><div>${window.WordClean(x.h)}</div></div></div>`).join('');
        panel(list?GH('Umum')+list:'',MENU.map((m,i)=>(m[0]==='bb'?'<hr>':'')+row(m,i)).join(''),(g,c)=>{if(g!==undefined){closeWP();return ins(qp[+g]);}
          const m=MENU[+c];if(!m||(m[0]==='sv'&&!html.trim()))return;if(m[2]){closeWP();curAnchor=a;}m[3]();},'max-content');};
      utama();},

    date(){
      const def=store.get('datedef',{l:'id',i:0}),now=new Date();
      let lang=DT_FMT[def.l]?def.l:'id',sel=DT_FMT[lang][def.i]?def.i:0;
      const d=dlg('Tanggal dan Waktu',`<div class="dt-l"><span>Format yang tersedia:</span><div class="dt-list" role="listbox" tabindex="0"></div></div>
        <div class="dt-r"><label>Bahasa:<select class="dt-lang"><option value="id">Indonesia</option><option value="en">Inggris (Amerika Serikat)</option></select></label>
        <div class="dt-opt"><label class="sg-ck"><input type="checkbox" class="dt-full"><span>Gunakan karakter lebar penuh</span></label><label class="sg-ck"><input type="checkbox" class="dt-auto"><span>Perbarui secara otomatis</span></label></div></div>`,()=>{
        const f=DT_FMT[lang][sel],full=q('dt-full').checked,t=esc(dtText(f,lang,full));
        /* spasi lebar-nol sesudahnya supaya kursor bisa diletakkan setelah tanggal */
        if(!q('dt-auto').checked)return put(t);
        /* contenteditable dipasang sesudah disisipkan: bila ikut di insertHTML, span terlempar ke luar paragraf */
        put(`<span class="dt" data-new="1" data-fmt="${attr(f)}" data-lang="${lang}"${full?' data-full="1"':''}>${t}</span>\u200B`);
        const x=page.querySelector('.dt[data-new]');if(x){delete x.dataset.new;x.contentEditable='false';}});
      const q=c=>d.querySelector('.'+c),list=q('dt-list'),
        draw=()=>{list.innerHTML=DT_FMT[lang].map((f,i)=>`<div role="option" data-i="${i}" aria-selected="${i===sel}">${esc(dtText(f,lang,q('dt-full').checked,now))}</div>`).join('');list.children[sel].scrollIntoView({block:'nearest'});},
        choose=i=>{sel=Math.max(0,Math.min(DT_FMT[lang].length-1,i));[...list.children].forEach((x,n)=>x.setAttribute('aria-selected',n===sel));list.children[sel].scrollIntoView({block:'nearest'});};
      winDlg(d,'Pilih format tanggal atau waktu, lalu tekan OK untuk menyisipkannya.');
      d.querySelector('.dg').classList.add('dtd','tetap');
      d.querySelector('.dbt').insertAdjacentHTML('afterbegin','<button class="dt-def">Jadikan Default</button>');
      q('dt-lang').value=lang;q('dt-lang').onchange=e=>{lang=e.target.value;draw();};
      q('dt-full').onchange=draw;
      q('dt-def').onclick=()=>{store.set('datedef',{l:lang,i:sel});toast('Format tanggal disimpan sebagai default');};
      list.onclick=e=>{const o=e.target.closest('[data-i]');if(o)choose(+o.dataset.i);};
      list.ondblclick=e=>{if(e.target.closest('[data-i]'))d.querySelector('.ok').click();};
      d.addEventListener('keydown',e=>{
        if(e.target===list&&(e.key==='ArrowDown'||e.key==='ArrowUp')){e.preventDefault();choose(sel+(e.key==='ArrowDown'?1:-1));}
        else if(e.target===list&&e.key==='Enter'){e.preventDefault();d.querySelector('.ok').click();}});
      draw();list.focus();},
    signline(){
      const inp=(c,l,t)=>`<label>${l}<input type="${t||'text'}" class="${c}"></label>`,
        chk=(c,l,on)=>`<label class="sg-ck"><input type="checkbox" class="${c}"${on?' checked':''}><span>${l}</span></label>`;
      const d=dlg('Pengaturan Tanda Tangan',`${inp('sg-sn','Saran penanda tangan (misalnya, Budi Santoso):')}${inp('sg-st','Jabatan penanda tangan (misalnya, Manajer):')}${inp('sg-se','Alamat email penanda tangan:','email')}
        <label>Petunjuk untuk penanda tangan:<textarea class="sg-si" rows="2">Sebelum menandatangani dokumen ini, pastikan isi yang Anda tandatangani sudah benar.</textarea></label>
        ${chk('sg-sc','Izinkan penanda tangan menambahkan komentar di dialog Tanda Tangan')}${chk('sg-sd','Tampilkan tanggal tanda tangan di baris tanda tangan',true)}`,d=>{
        const q=c=>d.querySelector('.'+c),v=c=>q(c).value.trim();
        /* petunjuk dan izin komentar disimpan sebagai atribut, tidak ikut tercetak */
        put(`<p><br></p><p data-sign="1" data-petunjuk="${attr(v('sg-si'))}" data-komentar="${q('sg-sc').checked?1:0}" title="${attr(v('sg-si'))}">✕<br>______________________________<br>${esc(v('sg-sn')||'[Nama penanda tangan]')}${v('sg-st')?'<br>'+esc(v('sg-st')):''}${v('sg-se')?'<br>'+esc(v('sg-se')):''}${q('sg-sd').checked?'<br>Tanggal: ________________':''}</p><p><br></p>`);});
      winDlg(d,'Isi data penanda tangan, lalu tekan OK untuk menyisipkan baris tanda tangan.');
      d.querySelector('.dg').classList.add('tetap');
      d.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.tagName==='INPUT'){e.preventDefault();d.querySelector('.ok').click();}});
      d.querySelector('.sg-sn').focus();},
    object(){
      const M=[['obj',IN.obj,'Objek…','Objek','Sisipkan objek ke dalam dokumen, misalnya isi dokumen Word lain atau bagan.'],
        ['text',IN.tfile,'Teks dari Berkas…','Sisipkan Teks dari Berkas','Sisipkan teks dari berkas ke dokumen Anda.<br><br>Jika kotak teks sedang dipilih, teks ditambahkan ke kotak itu; jika tidak, teks disisipkan di posisi kursor.']];
      const a=curAnchor;
      openWP(a,`<div class="bmenu objm">${M.map(x=>`<div class="mi" data-o="${x[0]}"><i>${x[1]}</i><span>${x[2]}</span></div>`).join('')}</div>`,e=>{
        const m=e.target.closest('[data-o]');if(!m)return;closeWP();m.dataset.o==='obj'?objDlg():textFromFile();});
      if(!wp)return;
      /* kartu keterangan di bawah menu saat pilihan disorot */
      const menu=wp,tip=document.createElement('div');tip.className='wpop objtip';tip.hidden=true;
      menu.querySelectorAll('[data-o]').forEach(el=>{
        el.onpointerenter=ev=>{if(ev.pointerType==='touch')return;const x=M.find(y=>y[0]===el.dataset.o),host=$('.wd');
          tip.innerHTML=`<b>${x[3]}</b><p>${x[4]}</p>`;tip.hidden=false;host.appendChild(tip);   /* di luar menu agar tidak terpotong */
          const h=host.getBoundingClientRect(),r=menu.getBoundingClientRect();
          tip.style.left=Math.max(4,Math.min(r.left-h.left+40,h.width-tip.offsetWidth-4))+'px';tip.style.top=(r.bottom-h.top+4)+'px';};
        el.onpointerleave=()=>tip.remove();
        el.addEventListener('click',()=>tip.remove());});
    },
  });
  /* ===== komentar: penanda di teks, balon di margin kanan ===== */
  const cmLayer=document.createElement('div');cmLayer.className='cmts';sheet.appendChild(cmLayer);
  if(!document.getElementById('cmcss')){const st=document.createElement('style');st.id='cmcss';st.textContent=`.wd .wsheet{position:relative}.wd .page .kmt{background:#fbe4e9}.wd .page.nocm .kmt{background:none}
    .cmts{position:absolute;left:0;top:0;width:0;height:0;font:9pt Calibri,Carlito,sans-serif;color:#000;text-align:left;z-index:5}
    .cmts .ln{position:absolute;height:1px;background:#b4002f;pointer-events:none}
    .cmts .wkb{position:absolute;width:230px;box-sizing:border-box;background:#fff;border:1px solid #b4002f;padding:5px 6px;display:flex;gap:6px}
    .cmts .av{width:26px;height:26px;flex:none;background:#b4002f;color:#fff;font-weight:700;display:flex;align-items:center;justify-content:center}
    .cmts .bd{flex:1;min-width:0}.cmts textarea{width:100%;box-sizing:border-box;border:0;outline:0;resize:none;font:inherit;padding:0;background:#fff;color:#000}
    .cmts button{border:0;background:none;padding:0 3px;min-width:0;cursor:pointer;color:#555;float:right}.cmts small{color:#666;margin-left:5px}
    @media(max-width:900px){.cmts .ln{display:none}.cmts .wkb{position:fixed;left:8px!important;right:8px;bottom:8px;top:auto!important;width:auto;display:none}.cmts .wkb.on{display:flex}}
    @media print{.cmts{display:none}.wd .page .kmt{background:none}}`;document.head.appendChild(st);}
  let cmOn='',cmHide=false;
  $$('[data-a="cmshow"]').forEach(b=>b.classList.add('on'));
  const cmShow=on=>{cmHide=!on;$$('[data-a="cmshow"]').forEach(b=>b.classList.toggle('on',on));page.classList.toggle('nocm',!on);if(cmLayer.contains(document.activeElement))document.activeElement.blur();drawComments();};
  const cmStep=d=>{const L=[...page.querySelectorAll('.kmt')];if(!L.length)return toast('Belum ada komentar');
    const i=L.findIndex(m=>m.dataset.id===cmOn),m=L[i<0?(d>0?0:L.length-1):(i+d+L.length)%L.length];cmOn=m.dataset.id;if(cmHide)cmShow(true);m.scrollIntoView({block:'center'});drawComments(cmOn);};
  const cmRemove=all=>{const L=[...page.querySelectorAll('.kmt')].filter(m=>all||m.dataset.id===cmOn);if(!L.length)return toast(all?'Belum ada komentar':'Pilih komentarnya dulu');
    if(cmLayer.contains(document.activeElement))document.activeElement.blur();L.forEach(m=>m.replaceWith(...m.childNodes));cmOn='';cmDirty();drawComments();};
  Object.assign(acts,{cmshow(){cmShow(cmHide);},cmprev(){cmStep(-1);},cmnext(){cmStep(1);},cmdel(){insMenu([['Hapus komentar ini',()=>cmRemove()],['Hapus semua komentar',()=>cmRemove(true)]]);}});
  const ago=t=>{const m=Math.floor((Date.now()-t)/60000);return m<1?'Baru saja':m<60?m+' menit lalu':m<1440?Math.floor(m/60)+' jam lalu':new Date(+t).toLocaleDateString('id-ID');};
  const cmDirty=()=>page.dispatchEvent(new Event('input',{bubbles:true}));
  function drawComments(focusId){
    if(cmLayer.contains(document.activeElement)&&!focusId)return;
    cmLayer.textContent='';const marks=cmHide?[]:[...page.querySelectorAll('.kmt')],z=zoom/100,base=cmLayer.getBoundingClientRect();
    sheet.style.marginRight=marks.length&&innerWidth>900?'250px':'';
    let low=0;const left=(page.getBoundingClientRect().right-base.left)/z+8;
    for(const m of marks){const r=m.getBoundingClientRect(),y=(r.bottom-base.top)/z,x=(r.right-base.left)/z,top=Math.max(y-20,low),id=m.dataset.id;
      const bl=document.createElement('div');bl.className='wkb'+(id===cmOn?' on':'');bl.style.cssText=`left:${left}px;top:${top}px`;
      bl.innerHTML=`<div class="av">${esc((m.dataset.a||'P')[0].toUpperCase())}</div><div class="bd"><button data-x="del" title="Hapus komentar">${XI.del}</button><button data-x="rep" title="Balas">${XI.reply}</button><b>${esc(m.dataset.a||'Penulis')}</b><small>${ago(m.dataset.t)}</small></div>`;
      const bd=bl.querySelector('.bd'),area=(val,save,hint)=>{const t=document.createElement('textarea');t.rows=Math.max(1,val.split('\n').length);t.value=val;t.placeholder=hint;
        t.oninput=()=>{t.style.height='auto';t.style.height=t.scrollHeight+'px';save(t.value);cmDirty();};bd.appendChild(t);return t;};
      const main=area(m.dataset.c||'',v=>m.dataset.c=v,'Tulis komentar…');
      if('r' in m.dataset){const t=area(m.dataset.r,v=>m.dataset.r=v,'Balasan…');t.style.cssText='border-top:1px solid #ddd;padding-left:8px';if(focusId===id+'r')setTimeout(()=>t.focus());}
      bl.onclick=e=>{const b=e.target.closest('[data-x]');if(!b){cmOn=id;return;}
        if(b.dataset.x==='del'){m.replaceWith(...m.childNodes);document.activeElement.blur();cmDirty();drawComments();}
        else{if(!('r' in m.dataset))m.dataset.r='';cmOn=id;drawComments(id+'r');}};
      const ln=document.createElement('div');ln.className='ln';ln.style.cssText=`left:${x}px;top:${y}px;width:${Math.max(0,left-x)}px`;
      cmLayer.append(ln,bl);low=top+bl.offsetHeight+6;
      if(focusId===id)setTimeout(()=>main.focus());}
  }
  function addComment(){if(cmHide)cmShow(true);focus();const g=getSelection();if(!g.rangeCount||!page.contains(g.anchorNode))return toast('Letakkan kursor di dokumen dulu');
    const r=g.getRangeAt(0),m=document.createElement('span');cmOn='c'+Date.now().toString(36);
    Object.assign(m.dataset,{id:cmOn,a:'Penulis',t:Date.now(),c:''});m.className='kmt';
    const el=n=>(n.nodeType===1?n:n.parentElement).closest('p,div,li,td,h1,h2,h3,h4');
    if(el(r.startContainer)!==el(r.endContainer))r.collapse(false);
    if(r.collapsed)m.textContent='\u200b';else m.append(r.extractContents());
    r.insertNode(m);if(!page.contains(m))return;cmDirty();drawComments(cmOn);}
  let cmT;const cmSched=()=>{clearTimeout(cmT);cmT=setTimeout(drawComments,200);};
  new MutationObserver(cmSched).observe(page,{childList:true,subtree:true,characterData:true});
  addEventListener('resize',cmSched);
  page.addEventListener('click',e=>{const m=e.target.closest('.kmt');cmOn=m?m.dataset.id:'';drawComments();});
  /* ===== galeri ala Word 2013: sampul, tabel cepat, header/footer, nomor halaman, bagan ===== */
  const BLU='#5b9bd5',ORG='#ed7d31',NAVY='#44546a';
  const docName=()=>esc(name.replace(/\.docx$/i,'')),today=()=>new Date().toLocaleDateString('id-ID',{day:'numeric',month:'long',year:'numeric'});
  const PN='<span class="pn" contenteditable="false">#</span>',PT='<span class="pt" contenteditable="false">#</span>';
  /* tabel tanpa garis: dipakai agar warna dan kolom ikut tersimpan ke .docx */
  const cell=(h,css='',w='')=>`<td style="border:none;min-width:0;padding:2pt 5pt;${w?`width:${w};`:''}${css}">${h||'<br>'}</td>`;
  const tb=(rows,css='')=>`<table style="width:100%;table-layout:fixed;border-collapse:collapse;${css}">${rows.map(r=>`<tr>${r}</tr>`).join('')}</table>`;
  const P=(t,css='')=>`<div style="${css}">${t}</div>`;
  const fill=c=>`background-color:${c};color:#ffffff;`;
  const R='text-align:right;',C='text-align:center;';
  /* [nama, isi]. Header = daftar footer yang sama, garis atas/bawah dibalik mengikuti posisinya */
  const HD=()=>FT().map(([n,h])=>[n,h.replace(/border-(top|bottom):/g,(m,d)=>`border-${d==='top'?'bottom':'top'}:`)]);
  const FT=()=>{const T=docName(),D=today(),A='[Nama Penulis]';return[
    ['Kosong',P('[Ketik di sini]')],['Kosong (Tiga Kolom)',tb([cell('[Ketik di sini]')+cell('[Ketik di sini]',C)+cell('[Ketik di sini]',R)])],
    ['Austin',tb([cell('hlm. '+PN,'border:1px solid #888;color:#1f4e79;')])],['Banded',P(PN,C+'color:#1f4e79;font-weight:bold;')],
    ['Facet (Genap)',P(`${A} | [Instansi]`,'color:#888888;')],['Facet (Ganjil)',P(`<span style="color:${BLU}">${T.toUpperCase()}</span> | [Subjudul]`,R+'color:#888888;')],
    ['Filigree',tb([cell('❦',`border-top:1px solid #999;color:${BLU};`+C)])],['Grid',P(`H a l a m a n ${PN} | ${PT}`,R+'font-weight:bold;color:#1f4e79;')],
    ['Integral',tb([cell(A.toUpperCase(),R+'font-weight:bold;','88%')+cell(PN,fill(ORG)+C,'12%')])],
    ['Ion (Gelap)',tb([cell(T.toUpperCase(),fill(BLU))+cell(A.toUpperCase(),fill(BLU)+R)])],['Ion (Terang)',tb([cell(T.toUpperCase(),'color:#1f4e79;')+cell(A.toUpperCase(),R+'color:#1f4e79;')])],
    ['Motion (Genap)',tb([cell(D,'border-left:6px double #70ad47;font-weight:bold;')])],['Motion (Ganjil)',tb([cell(D,R+'border-right:6px double #70ad47;font-weight:bold;')])],
    ['Retrospect',tb([cell(A.toUpperCase(),`border-top:4px solid ${BLU};`)+cell(PN,R+`border-top:4px solid ${BLU};`)])],
    ['Semaphore',P(`Halaman ${PN} dari ${PT}`,C+'color:#1f4e79;')],['Sideline',tb([cell(PN,`border-left:3px solid ${BLU};color:#1f4e79;`)])],
    ['Slice',P(A,R)],['ViewMaster (Mendatar)',tb([cell(D,R+'border-top:1px solid #000;color:#888888;','88%')+cell(PN,fill('#000000')+C,'12%')])],
    ['ViewMaster (Tegak)',tb([cell('','','88%')+cell(D,R+'color:#888888;','12%'),cell('','','88%')+cell(PN,fill('#000000')+C,'12%')])],['Whisp',P('hlm. '+PN,R+'color:#1f4e79;font-weight:bold;')]];};
  const GH=t=>`<div style="background:#f0f0f0;font-weight:700;padding:4px 8px;color:#555">${t}</div>`;
  const tile=(i,label,html,h=52)=>`<div data-g="${i}" style="cursor:pointer;padding:3px 8px"><b style="color:#555">${label}</b><div style="height:${h}px;overflow:hidden;border:1px solid #000;background:#fff;padding:8px 14px;box-sizing:border-box;pointer-events:none;font:8pt Calibri,Carlito,sans-serif;color:#555">${html.replace(/>#</g,'>1<')}</div></div>`;
  const cmd=(k,t)=>`<div class="mi" data-c="${k}"><span>${t}</span></div>`;
  /* popup: daftar bergulir + perintah tetap di bawah */
  const gal=(list,foot,onPick,w=320)=>{const a=curAnchor;if(!a)return;
    openWP(a,`<div style="width:min(${w}px,92vw)">${list?`<div style="max-height:52vh;overflow:auto">${list}</div>`:''}${foot}</div>`,e=>{const t=e.target.closest('[data-g],[data-c]');if(t)onPick(t.dataset.g,t.dataset.c,t);});};
  const sub=(fn)=>{const a=curAnchor;closeWP();curAnchor=a;fn();};
  /* ===== Sisipkan › Simbol: Persamaan, Simbol, Nomor ===== */
  const EQ_BAWAAN=[['circ','Luas Lingkaran'],['binom','Teorema Binomial'],['ekspansi','Ekspansi Jumlah'],['fourier','Deret Fourier'],['pyth','Teorema Pythagoras'],['abc','Rumus Kuadrat'],['taylor','Ekspansi Taylor'],['trig','Identitas Trigonometri 1'],['trig2','Identitas Trigonometri 2']];
  const eqPrev=tex=>{try{const W=window.WordMath;if(!W.supported())return esc(tex);
    return W.toMathML(new DOMParser().parseFromString(window.WordEq.tex2omml(tex),'application/xml').documentElement,false);}catch{return esc(tex);}};
  function eqChosen(){
    let q=page.querySelector('.eq.eqsel');const g=getSelection();
    if(!q&&g.rangeCount&&page.contains(g.anchorNode)){const r=g.getRangeAt(0),n=g.anchorNode.nodeType===3?g.anchorNode.parentElement:g.anchorNode;
      q=n.closest('.eq')||(g.isCollapsed?null:[...page.querySelectorAll('.eq')].find(x=>r.intersectsNode(x)));}
    return q;
  }
  function eqGallery(more){
    const a=curAnchor;
    eqLoad().then(c=>{
      curAnchor=a;
      const G=window.WordEq.GALLERY,by=k=>G.find(x=>x[0]===k),chosen=eqChosen(),mine=store.get('eqmine',[]),items=[];
      const card=(label,tex)=>tile(items.push(tex)-1,esc(label),`<div class="eqprev">${eqPrev(tex)}</div>`,64);
      let list='',foot='';
      if(more){
        let cat='';
        G.filter(x=>!EQ_BAWAAN.some(b=>b[0]===x[0])).forEach(x=>{if(x[3]!==cat){cat=x[3];list+=GH(cat);}list+=card(x[1],x[2]);});
        foot=cmd('back','◂ Kembali ke Bawaan');
      }else{
        list=GH('Bawaan')+EQ_BAWAAN.map(([k,t])=>card(t,by(k)[2])).join('')+(mine.length?GH('Umum')+mine.map(x=>card(x.n,x.t)).join(''):'');
        foot=cmd('more','Persamaan Lainnya ▸')+cmd('new',XI.pi+' Sisipkan Persamaan Baru')+cmd('edit',XI.edit+' Edit Persamaan Terpilih')+cmd('align','Rata Tanda =')+
          `<div class="mi${chosen?'':' eqoff'}" data-c="save"><span>Simpan Pilihan ke Galeri Persamaan…</span></div>`+(mine.length?cmd('clear','Kosongkan Galeri Umum'):'');
      }
      gal(`<div class="eqgal">${list}</div>`,'<hr>'+foot,(i,k)=>{
        if(k==='more'||k==='back')return sub(()=>eqGallery(k==='more'));
        if(k==='save'&&!chosen)return;
        closeWP();
        if(k==='new')acts.eq();else if(k==='edit')acts.eqedit();else if(k==='align')acts.eqalign();
        else if(k==='clear'){store.set('eqmine',[]);toast('Galeri Umum dikosongkan');}
        else if(k==='save'){
          let tex;try{tex=window.WordEq.omml2tex(new DOMParser().parseFromString(chosen.getAttribute('data-omml'),'application/xml').documentElement,{}).tex;}
          catch(e){return toast('Persamaan tidak bisa disimpan: '+e.message);}
          const sd=dlg('Simpan ke Galeri Persamaan',`<label>Nama: <input type="text" class="qn nm" value="Persamaan ${mine.length+1}"></label>`,
            d=>{store.set('eqmine',[...mine,{n:d.querySelector('.qn').value.trim()||'Persamaan',t:tex}]);toast('Disimpan');},'Simpan');
          sd.querySelector('.dg').classList.add('tetap');
        }else c.insertTex(items[+i],true);
      },380);
    }).catch(eqFail);
  }

  const SYM_UTAMA=['€','£','¥','©','®','™','±','≠','≤','≥','÷','×','∞','µ','α','β','π','Ω','∑','☺'];
  const SYM_LAIN=[['Mata uang dan tanda',['€','£','¥','¢','$','₩','©','®','™','°','§','¶','†','‡','•','…','‰','✓','✗','★','☆','☺','☹','♥']],
    ['Matematika',['±','∓','×','÷','≠','≈','≡','≤','≥','∞','√','∛','∑','∏','∫','∂','∇','∆','∈','∉','⊂','⊃','∪','∩','∀','∃','∅','∠','⊥','∥','∝','∴','½','⅓','¼','¾','²','³','µ','‱']],
    ['Huruf Yunani',[...'αβγδεζηθικλμνξπρστυφχψωΓΔΘΛΞΠΣΦΨΩ']],
    ['Panah',['←','→','↑','↓','↔','↕','⇐','⇒','⇑','⇓','⇔','➔']]];
  const symBtn=x=>`<button data-sym="${x}" title="${x}">${x}</button>`;
  const putSym=x=>exec('insertText',x);
  function symMore(){
    const d=dlg('Simbol',`<div class="symall">${SYM_LAIN.map(([t,l])=>`<b>${t}</b><div class="symg">${l.map(symBtn).join('')}</div>`).join('')}</div>`,()=>{});
    winDlg(d,'Ketuk simbol untuk menyisipkannya.');
    d.querySelector('.dg').classList.add('symd','tetap');d.querySelector('.ok').remove();d.querySelector('.dbt .x').textContent='Tutup';
    d.querySelector('.symall').onclick=e=>{const t=e.target.closest('[data-sym]');if(t)putSym(t.dataset.sym);};
  }

  /* jenis nomor: [label, batas atas, pengubah] */
  const cnNum=(n,dg,un,pendek)=>{let out='',nol=false;
    for(let i=3;i>=0;i--){const v=Math.floor(n/10**i)%10;if(!v){if(out)nol=true;continue;}
      if(nol){out+='零';nol=false;}out+=(pendek&&i===1&&v===1&&!out?'':dg[v-1])+(i?un[i-1]:'');}
    return out;};
  const abjad=n=>{let a='';for(let x=n;x>0;x=Math.floor((x-1)/26))a=String.fromCharCode(65+(x-1)%26)+a;return a;};
  const BATANG='甲乙丙丁戊己庚辛壬癸',CABANG='子丑寅卯辰巳午未申酉戌亥',HANZI='一二三四五六七八九';
  const NUMT=[['1, 2, 3, …',999999999,String],['A, B, C, …',18278,abjad],['a, b, c, …',18278,n=>abjad(n).toLowerCase()],
    ['I, II, III, …',3999,roman2],['i, ii, iii, …',3999,n=>roman2(n).toLowerCase()],
    ['甲, 乙, 丙 …',10,n=>BATANG[n-1]],['子, 丑, 寅 …',12,n=>CABANG[n-1]],
    ['①, ②, ③ …',50,n=>String.fromCharCode(n<=20?0x245F+n:n<=35?0x323C+n:0x328D+n)],
    ['㈠, ㈡, ㈢ …',10,n=>String.fromCharCode(0x321F+n)],
    ['壹, 貳, 參 …',9999,n=>cnNum(n,'壹貳參肆伍陸柒捌玖',['拾','佰','仟'])],
    ['一, 二, 三 (繁)…',9999,n=>cnNum(n,HANZI,['十','百','千'],true)],
    ['甲子, 乙丑, 丙寅 …',60,n=>BATANG[(n-1)%10]+CABANG[(n-1)%12]],
    ['Byte ganda …',999999999,n=>String(n).replace(/\d/g,c=>String.fromCharCode(c.charCodeAt(0)+0xFEE0))],
    ['1.000, 2.000 … (pemisah ribuan)',999999999,n=>n.toLocaleString('id-ID')],
    ['Gunakan Penomoran Default',999999999,String]];
  function numDlg(){
    let sel=0;
    const d=dlg('Nomor',`<label>Nomor<input type="text" class="num-n" inputmode="numeric" autocomplete="off"></label><span>Jenis nomor</span>
      <div class="num-list" role="listbox" tabindex="0">${NUMT.map((x,i)=>`<div role="option" data-i="${i}" aria-selected="${!i}">${x[0]}</div>`).join('')}</div>`,()=>{
      const t=q('num-n').value.trim(),n=+t,[,max,f]=NUMT[sel];
      if(!/^\d+$/.test(t)||n<1||n>max){toast(`Masukkan angka 1 sampai ${max.toLocaleString('id-ID')}`);return false;}
      put(esc(f(n)));});
    const q=c=>d.querySelector('.'+c),list=q('num-list'),
      choose=i=>{sel=Math.max(0,Math.min(NUMT.length-1,i));[...list.children].forEach((x,k)=>x.setAttribute('aria-selected',k===sel));list.children[sel].scrollIntoView({block:'nearest'});};
    winDlg(d,'Ketik angka, pilih jenis nomor, lalu tekan OK.');
    d.querySelector('.dg').classList.add('numd','tetap');
    list.onclick=e=>{const o=e.target.closest('[data-i]');if(o)choose(+o.dataset.i);};
    list.ondblclick=e=>{if(e.target.closest('[data-i]'))d.querySelector('.ok').click();};
    d.addEventListener('keydown',e=>{
      if(e.target===list&&(e.key==='ArrowDown'||e.key==='ArrowUp')){e.preventDefault();choose(sel+(e.key==='ArrowDown'?1:-1));}
      else if(e.key==='Enter'&&(e.target===list||e.target.tagName==='INPUT')){e.preventDefault();d.querySelector('.ok').click();}});
    q('num-n').focus();
  }
  Object.assign(acts,{
    eqg(){eqGallery(false);},
    sym(){
      openWP(curAnchor,`<div class="symq">${SYM_UTAMA.map(symBtn).join('')}</div><hr><div class="mi" data-c="more"><span>${XI.omega} Simbol Lainnya…</span></div><div class="mi" data-c="hr"><span>${XI.hr} Garis Horizontal</span></div>`,e=>{
        const t=e.target.closest('[data-sym],[data-c]');if(!t)return;closeWP();
        if(t.dataset.sym)putSym(t.dataset.sym);else if(t.dataset.c==='more')symMore();else exec('insertHorizontalRule');});
    },
    number:numDlg
  });
  /* header/footer tidak digambar ulang selama masih difokus: lepas fokus dulu */
  const leaveHF=()=>{const e=document.activeElement;if(e&&e.closest&&e.closest('.hf')){e.blur();getSelection().removeAllRanges();}};
  const hfGallery=t=>{const L=t==='h'?HD():FT(),nm=t==='h'?'Header':'Footer';
    gal(GH('Bawaan')+L.map(([n,h],i)=>tile(i,n,h)).join(''),'<hr>'+cmd('edit',XI.edit+' Edit '+nm)+cmd('rm',XI.del+' Hapus '+nm),(g,c)=>{closeWP();
      if(c==='edit'){const el=$(`.hf[data-t="${t}"]`);if(el){el.scrollIntoView({block:'center'});el.focus();}return;}
      leaveHF();if(c==='rm')return setHF(t,'rm');
      HFT.pick=L[+g][1];setHF(t,'pick');page.dispatchEvent(new Event('input',{bubbles:true}));});};
  /* [kelompok, nama, isi]; untuk bagian bawah, garis atas/bawah dibalik */
  const PNL=pos=>{const RM='<span class="pn rm" contenteditable="false">#</span>',AL=['text-align:left;',C,R],B=t=>`<b>${t}</b>`,
    line='border-bottom:1px solid #bbb;',blk=(i,w,css)=>tb([[0,1,2].map(k=>k===i?cell(B(PN),C+css,w+'%'):cell('','',(100-w)/2+'%')).join('')]),
    out=[],add=(g,n,h)=>out.push([g,n,h]),tri=(g,n,h,css='')=>AL.forEach((a,i)=>add(g,`${n} ${i+1}`,P(h,a+css)));
    tri('Sederhana','Angka Polos',PN);
    add('Halaman X','Bilah Aksen 1',tb([cell(`${B(PN)} | H a l a m a n`,line+'color:#777777;')]));
    add('Halaman X','Bilah Aksen 2',tb([cell(`H a l a m a n | ${B(PN)}`,R+line+'color:#777777;')]));
    tri('Halaman X dari Y','Angka Tebal',`Halaman ${B(PN)} dari ${B(PT)}`);
    add('Angka Berhias','Kurung 1',P(`[${PN}]`,C));
    add('Angka Berhias','Kurung 2',tb([cell('','',"42%")+cell(`{ ${PN} }`,C+'border-bottom:2px solid #888;','16%')+cell('','','42%')]));
    add('Angka Berhias','Titik-titik',P('• • •',C+'color:#2e75b6;line-height:.6;')+P(PN,C));
    add('Angka Berhias','Miring Besar 1',P(`<i>${PN}:</i>`,'font-size:22pt;color:#999999;'));
    add('Angka Berhias','Miring Besar 2',P(`<i>${PN}:</i>`,R+'font-size:22pt;color:#999999;'));
    tri('Angka Berhias','Romawi',RM,'color:#2e75b6;');
    add('Angka Berhias','Tilde',P(`~ ${PN} ~`,C));
    add('Angka Berhias','Garis Tegak',tb([cell(PN,R+'border-right:4px solid #9dc3e6;','8%')+cell('','','92%')]));
    add('Angka Berhias','Garis Tepi Kiri',tb([cell(B(PN),C+'border-top:4px solid #5b3f7a;color:#a07c10;','8%')+cell('','',"92%")]));
    add('Angka Berhias','Garis Tepi Kanan',tb([cell('','',"92%")+cell(B(PN),C+'border-top:4px solid #5b3f7a;color:#a07c10;','8%')]));
    add('Angka Berhias','Sangat Besar',P(PN,R+'font-size:32pt;color:#7f7f7f;'));
    add('Dengan Bentuk','Blok Bulat',blk(1,8,fill('#3a5f8a')));
    ['Blok Kiri','Blok Tengah','Blok Kanan'].forEach((n,i)=>add('Dengan Bentuk',n,blk(i,12,'background-color:#e8c07d;')));
    const list=[...out,...pnMine(pos).map(h=>['Tersimpan','Nomor Saya',h])];
    if(pos==='h')return list;
    const res=list.map(([g,n,h])=>[g,n,g==='Tersimpan'?h:h.replace(/border-(top|bottom):/g,(m,d)=>`border-${d==='top'?'bottom':'top'}:`)]);
    /* tambahan khusus bagian bawah, disisipkan di akhir kelompoknya */
    const put=(g,n,h)=>{let i=res.length;while(i&&res[i-1][0]!==g)i--;res.splice(i||res.length,0,[g,n,h]);},
      /* kotak kecil di kiri (0), tengah (1), atau kanan (2) */
      at=(i,w,css,h=B(PN))=>{const rest=100-w,l=[0,rest/2,rest][i];return tb([(l?cell('','',l+'%'):'')+cell(h,C+css,w+'%')+(rest-l?cell('','',(rest-l)+'%'):'')]);},
      two=(g,n,f)=>{put(g,n+' 1',f(0));put(g,n+' 2',f(2));},box='border:1px solid #999;';
    put('Halaman X','Bilah Aksen 3',P(`Halaman | ${PN}`));put('Halaman X','Bilah Aksen 4',P(`Halaman | ${PN}`,R));
    two('Halaman X','Hlm.',i=>P(`hlm. ${PN}`,AL[i]));
    const A='Angka Berhias';
    two(A,'Besar',i=>P(PN,AL[i]+'font-size:18pt;'));
    AL.forEach((x,i)=>put(A,'Besar Berwarna '+(i+1),P(PN,x+'font-size:18pt;color:#2e75b6;')));
    two(A,'Tab',i=>at(i,12,box+'border-bottom:none;'));
    put(A,'Garis Tebal',tb([cell(B(PN),C+'border-top:5px solid #000;')]));
    put(A,'Garis Tipis',tb([cell(PN,C+'border-top:1px solid #aaa;')]));
    put(A,'Tiga Garis',at(2,8,'border-left:5px double #5b9bd5;',PN));
    two(A,'Garis Atas',i=>at(i,8,'border-top:2px solid #999;color:#a0522d;'));
    two(A,'Dua Bilah',i=>at(i,8,'border-top:3px solid #999;border-bottom:5px solid #999;'));
    const S='Dengan Bentuk';
    put(S,'Panah Kiri',P(`▷ ${B(PN)}`,'font-size:14pt;color:#2e75b6;'));put(S,'Panah Kanan',P(`${B(PN)} ◁`,R+'font-size:14pt;color:#2e75b6;'));
    two(S,'Kotak Miring',i=>at(i,8,fill('#943634'),`<i>${PN}</i>`));
    put(S,'Sudut Terlipat',at(2,9,box+'border-right:3px solid #999;border-bottom:3px solid #999;'));
    AL.forEach((x,i)=>put(S,'Mozaik '+(i+1),P(`❖ ${PN} ❖`,x+'color:#777777;')));
    AL.forEach((x,i)=>put(S,'Lingkar Garis '+(i+1),P(`( ${PN} )`,x+'font-size:16pt;color:#5b9bd5;')));
    put(S,'Oval',P(`⊂ ${PN} ⊃`,C+'font-size:14pt;color:#777777;'));
    put(S,'Pita',at(1,30,fill('#2e75b6'),`≺ ${B(PN)} ≻`));
    put(S,'Gulungan',P(`§ ${PN} §`,C+'font-size:14pt;color:#888888;'));
    AL.forEach((x,i)=>put(S,'Persegi '+(i+1),at(i,8,box)));
    two(S,'Tumpukan Halaman',i=>at(i,10,'border:4px double #777;'));
    put(S,'Bintang',P(`✶ ${PN} ✶`,C+'color:#777777;'));
    two(S,'Segitiga',i=>P(i?`${B(PN)} ◢`:`◣ ${B(PN)}`,AL[i]+'font-size:22pt;color:#9dc3e6;'));
    return res;};
  const pnKey=pos=>'alethra.pagenum.'+pos,pnMine=pos=>{try{return JSON.parse(localStorage.getItem(pnKey(pos)))||[];}catch(e){return[];}};
  const pnSave=pos=>{const h=hfGet(pos,''),d=document.createElement('div');d.innerHTML=h;if(!d.querySelector('.pn'))return toast('Sisipkan nomor halaman dulu');
    try{localStorage.setItem(pnKey(pos),JSON.stringify([...pnMine(pos),h]));toast('Disimpan ke galeri');}catch(e){toast('Gagal menyimpan');}};
  const addPN=(t,row)=>{leaveHF();const clean=h=>{const d=document.createElement('div');d.innerHTML=h;[...d.children].forEach(c=>{if(c.querySelector('.pn')||c.classList.contains('pn'))c.remove();});return d.innerHTML;};
    hfPut(t,'',clean(hfGet(t,''))+row);if(cfg.hf&&cfg.hf.e)hfPut(t,'2',clean(hfGet(t,'2'))+row);redoHF();page.dispatchEvent(new Event('input',{bubbles:true}));
    const el=$(`.hf[data-t="${t}"]`);if(el)el.scrollIntoView({block:'center'});};
  const pnMenu=()=>gal('',cmd('h','Bagian Atas Halaman ▸')+cmd('f','Bagian Bawah Halaman ▸')+cmd('cur','Posisi Saat Ini')+'<hr>'+cmd('rm',XI.del+' Hapus Nomor Halaman'),(g,c)=>{
    if(c==='rm'){closeWP();return pageNum('rm');}
    if(c==='cur'){closeWP();const b=curBlock();return exec('insertText',String(b?pageOf(b):1));}
    sub(()=>gal(PNL(c).map(([g,n,h],i,L)=>(i&&L[i-1][0]===g?'':GH(g))+tile(i,n,h)).join(''),'<hr>'+cmd('save',XI.save+' Simpan Nomor Halaman Saat Ini')+cmd('back',XI.back+' Kembali'),(g2,c2)=>{if(c2==='save'){closeWP();return pnSave(c);}if(c2)return sub(pnMenu);closeWP();addPN(c,PNL(c)[+g2][2]);}));},260);
  /* --- halaman sampul --- */
  const BRK='<div class="pb" style="page-break-after:always;border-top:1px dashed #999;text-align:center;color:#999;font-size:9pt" contenteditable="false">Pemisah halaman</div>';
  const COV=()=>{const T=docName(),Y=new Date().getFullYear(),S='[Subjudul dokumen]',A='[Nama Penulis]',h=(n,css='')=>`height:${n}px;${css}`,
    big=(t,css='')=>`<p style="font-size:30pt;${css}">${t}</p>`,sm=(t,css='')=>`<p style="${css}">${t}</p>`,row=(x,n,css)=>cell(x,h(n,css));
    return[
    ['Austin',tb([row('',60,'background-color:#deeaf6;')+row(sm('[Ringkasan dokumen]'),60,fill(NAVY)),row('',760,'background-color:#deeaf6;vertical-align:middle;')+row(big(T,'color:#1f4e79')+sm(S)+sm(A,'margin-top:120pt'),760,'vertical-align:middle;')])],
    ['Banded',tb([row('',90,fill(BLU)),row(big(T.toUpperCase(),C+`color:${BLU}`),230,C+'vertical-align:middle;'),row(sm(A,C)+sm(Y,C),500,fill(BLU)+'vertical-align:bottom;')])],
    ['Facet',tb([row('',110,fill(BLU)),row(big(T,R+'color:#1f4e79')+sm(S,R),430,'vertical-align:bottom;'),row(sm('<b>Abstrak</b>',R)+sm('[Ringkasan dokumen]',R),180,''),row(sm(A,R),110,'vertical-align:bottom;')])],
    ['Filigree',tb([row(sm('❦ ─── ❦',C+`color:${BLU};font-size:20pt`)+big(T.toUpperCase(),C+'color:#1f4e79')+sm(S,C)+sm('❧',C+`color:${BLU};font-size:20pt`),560,'vertical-align:middle;'),row(sm(A,C)+sm(Y,C),250,'vertical-align:bottom;')])],
    ['Grid',tb([cell(big(T.toUpperCase(),C)+sm('[Ringkasan dokumen]',C),h(840,fill(BLU)+'vertical-align:middle;'),'68%')+cell(sm(S,C),h(840,fill(NAVY)+'vertical-align:middle;'),'32%')])],
    ['Integral',tb([row(sm(`<span style="display:inline-block;width:100%;height:220px;background-color:#8a9a5b">&nbsp;</span>`),300,'vertical-align:bottom;'),row(big(T.toUpperCase())+sm(S),260,''),row(sm('<b style="color:#ed7d31">Abstrak</b>')+sm('[Ringkasan dokumen]')+sm(A),260,`border-left:3px solid ${ORG};vertical-align:bottom;`)])],
    /* desain tambahan: blok = sel tabel berwarna, supaya warnanya ikut ke .docx */
    ...(()=>{const W='color:#ffffff;',
      v=(c,fg='')=>`background-color:${c};${fg}vertical-align:middle;`,
      title=(css='')=>big(T,css)+sm(S,css),who=(css='',gap='')=>sm(A,css+gap)+sm(Y,css),
      stack=(...r)=>tb(r.map(([x,n,css])=>row(x,n,css||''))),
      side=(a,b,w)=>tb([cell(a[0],h(840,a[1]),w+'%')+cell(b[0],h(840,b[1]),(100-w)+'%')]);
      return[
      ['Samudra',stack(['',520,v('#0f4c5c')],[title('color:#0f4c5c;'),220,v('#ffffff')],[who(W),90,v('#e36414',W)])],
      ['Lembayung',stack([title(C+W),600,v('#3c1053',W)],['',12,v('#f2a900')],[who(C),220,'vertical-align:bottom;'])],
      ['Rimba',side(['',v('#2d6a4f')],[title('color:#1b4332;')+who('','margin-top:200pt'),'vertical-align:middle;'],12)],
      ['Senja',stack([who(R),150],[title(R+'color:#9d0208;'),480,'vertical-align:bottom;'],['',40,v('#f48c06')],['',40,v('#dc2f02')],['',40,v('#9d0208')])],
      ['Arang',stack([title(W),650,v('#212529',W)],[who('color:#adb5bd;'),180,v('#212529')])],
      ['Kertas',stack([big(T,C+'font-family:Georgia,serif;')+sm('—',C)+sm(S,C+'font-style:italic;'),600,'vertical-align:middle;'],[who(C),220,'vertical-align:bottom;'])],
      ['Lajur Kanan',side([title('color:#1d3557;')+who('','margin-top:240pt'),'vertical-align:middle;'],[sm(Y,C+'font-size:26pt;'+W),v('#1d3557',W)],72)],
      ['Terakota',stack([sm(Y,'font-size:18pt;'),120,v('#f4e3d7')],[title(W),380,v('#bc6c4a',W)],[sm(A),320,v('#f4e3d7')])],
      ['Cakrawala',stack(['',60,v('#023e8a')],['',40,v('#0077b6')],['',25,v('#48cae4')],[title(C+'color:#023e8a;'),470,'vertical-align:middle;'],[who(C),200,'vertical-align:bottom;'])],
      ['Bingkai',tb([cell(title(C)+who(C,'margin-top:220pt'),h(830,'border:6px double #6c584c;vertical-align:middle;'))])]];})()];};
  /* --- sampul buatan pengguna (tersimpan di perangkat) --- */
  const CKEY='alethra.covers',mine=()=>{try{return JSON.parse(localStorage.getItem(CKEY))||[];}catch(e){return[];}},
    keep=L=>{try{localStorage.setItem(CKEY,JSON.stringify(L));return true;}catch(e){toast('Gagal menyimpan: penyimpanan penuh');return false;}};
  const saveCover=()=>{let html='';const s=getSelection();
    if(s.rangeCount&&!s.isCollapsed&&page.contains(s.anchorNode)){const d=document.createElement('div');d.append(s.getRangeAt(0).cloneContents());html=d.innerHTML;}
    else{const c=page.querySelector('.cvr');if(c)html=c.innerHTML;}
    const d=document.createElement('div');d.innerHTML=html;d.querySelectorAll('.pb').forEach(x=>x.remove());html=d.innerHTML;
    if(!html.trim())return toast('Blok isi sampul dulu');
    dlgTetap('Simpan ke Galeri Sampul','<label>Nama: <input type="text" class="cn" value="Sampul Saya"></label>',w=>{
      if(keep([...mine(),[w.querySelector('.cn').value.trim()||'Sampul Saya',html]]))toast('Sampul disimpan');},'Simpan');};
  const coverGallery=()=>{const M=mine(),L=[...COV(),...M.map(([n,h])=>[esc(n),h])];
    gal(GH('Bawaan')+`<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:8px;padding:6px 8px">${L.map(([n,h],i)=>`<div data-g="${i}" style="cursor:pointer;text-align:center"><div style="aspect-ratio:21/29;overflow:hidden;border:1px solid #000;background:#fff;pointer-events:none"><div style="width:600px;zoom:.155;text-align:left;font:11pt Calibri,Carlito,sans-serif">${h}</div></div>${n}</div>`).join('')}</div>`,
    '<hr>'+cmd('rm',XI.del+' Hapus Halaman Sampul Saat Ini')+cmd('save',XI.save+' Simpan Pilihan ke Galeri Sampul…')+(M.length?cmd('clear',XI.trash+' Kosongkan Sampul Tersimpan'):''),(g,c)=>{closeWP();
      if(c==='save')return saveCover();
      if(c==='clear'){if(keep([]))toast('Sampul tersimpan dihapus');return;}const old=page.querySelector('.cvr');
      if(c==='rm'){if(!old)return toast('Belum ada halaman sampul');old.remove();}
      else{if(old)old.remove();page.insertAdjacentHTML('afterbegin',`<div class="cvr">${L[+g][1]}${BRK}</div>`);page.scrollIntoView({block:'start'});}
      stats();page.dispatchEvent(new Event('input',{bubbles:true}));},360);};
  /* ===== galeri kotak teks ===== */
  const TBK='alethra.textboxes',tbMine=()=>{try{return JSON.parse(localStorage.getItem(TBK))||[];}catch(e){return[];}};
  let TBL;
  const tbList=()=>{if(TBL)return TBL;
    /* latar berhias digambar ke PNG supaya ikut tersimpan ke .docx; rects: [x,y,w,h,warna] dalam pecahan */
    const bg=(w,h,rects)=>{const c=document.createElement('canvas');c.width=w;c.height=h;const x=c.getContext('2d');rects.forEach(([a,b,d,e,col])=>{x.fillStyle=col;x.fillRect(a*w,b*h,d*w,e*h);});return'img:'+c.toDataURL('image/png');};
    const Q='[Ketik kutipan atau pokok gagasan di sini]',SB='[Judul Bilah Samping]\n\nGunakan bilah samping untuk catatan penting yang melengkapi isi dokumen.';
    const out=[['Kotak Sederhana',220,90,{fill:'#ffffff',line:'#000000',tc:'#000000',txt:Q,ts:12}]];
    const TH=[['Biru','#2e75b6','#deebf7'],['Zamrud','#1e7f5c','#dcf1e8'],['Marun','#8e2f3c','#f6e0e3']];
    for(const[n,c,l]of TH){const q=(st,fill,line,tc)=>out.push([`Kutipan ${st} ${n}`,260,100,{fill,line,tc,txt:Q,ts:13}]);
      q('Garis Ganda',bg(520,200,[[0,0,1,.04,c],[0,.96,1,.04,c]]),'none',c);
      q('Tepi Kiri',bg(520,200,[[0,0,1,1,l],[0,0,.03,1,c]]),'none','#222222');
      q('Penuh',c,c,'#ffffff');
      q('Lembut',l,'none',c);
      q('Berbingkai','#ffffff',c,c);
      q('Sudut',bg(520,200,[[0,0,.2,.05,c],[0,0,.02,.3,c],[.8,.95,.2,.05,c],[.98,.7,.02,.3,c]]),'none','#222222');}
    for(const[n,c,l]of TH){const q=(st,fill,tc,line='none')=>out.push([`Samping ${st} ${n}`,190,520,{fill,line,tc,txt:SB,ts:12,tal:'t'}]);
      q('Penuh',c,'#ffffff');
      q('Kepala',bg(380,1040,[[0,0,1,1,l],[0,0,1,.025,c]]),'#222222');
      q('Lajur',bg(380,1040,[[0,0,1,1,l],[0,0,.05,1,c]]),'#222222');
      q('Kaki',bg(380,1040,[[0,.96,1,.04,c]]),c);
      q('Garis',bg(380,1040,[[0,0,.012,1,c]]),'#222222');
      q('Bingkai','#ffffff',c,c);}
    return TBL=out;};
  const tbInsert=([,w,h,d])=>{if(addShape({...d},w,h,'front')!=='cv')acts.tedit();};
  const TB_POLOS={fill:'#ffffff',line:'#000000',tc:'#000000',txt:'Ketik teks di sini',ts:14};
  /* tab Format: seperti Word, hanya dua pilihan (tanpa galeri) */
  acts.tbdraw=()=>popMenu([['h','<u>G</u>ambar Kotak Teks',XI.tbox],['v','Gambar Kotak Teks <u>V</u>ertikal',XI.tboxv]],k=>
    tbInsert(k==='v'?['',90,220,{...TB_POLOS,tdir:'ea270'}]:['',220,90,TB_POLOS]));
  const textGallery=()=>{const M=tbMine(),L=[...tbList(),...M];
    const thumb=([n,w,h,d],i)=>`<div data-g="${i}" style="cursor:pointer;text-align:center;font-size:8pt"><div style="aspect-ratio:21/29;border:1px solid #000;background:#fff;display:flex;align-items:center;justify-content:${h>w?'flex-end':'center'};padding:4px;box-sizing:border-box;pointer-events:none;overflow:hidden"><img alt="" src="${shapeSrc('rect',d.fill,d.line,2,'',{...d,w,h})}" style="${h>w?'height:100%':'width:80%'};max-width:100%"></div>${esc(n)}</div>`;
    gal(GH('Bawaan')+`<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:8px;padding:6px 8px">${L.map(thumb).join('')}</div>`,
      '<hr>'+cmd('draw',XI.tbox+' Kotak Teks Kosong')+cmd('vert',XI.tboxv+' Kotak Teks Vertikal')+cmd('save',XI.save+' Simpan Pilihan ke Galeri Kotak Teks')+(M.length?cmd('clear',XI.trash+' Kosongkan yang Tersimpan'):''),
      (g,c)=>{closeWP();
        const plain=TB_POLOS;
        if(c==='draw')return tbInsert(['',220,90,plain]);
        if(c==='vert')return tbInsert(['',90,220,{...plain,tdir:'ea270'}]);
        if(c==='clear'){try{localStorage.removeItem(TBK);}catch(e){}return toast('Kotak teks tersimpan dihapus');}
        if(c==='save'){const o=page.querySelector('img.sel[data-shape]');if(!o||!o.dataset.txt)return toast('Pilih kotak teksnya dulu');
          const d={...o.dataset};delete d.w;delete d.h;
          try{localStorage.setItem(TBK,JSON.stringify([...tbMine(),['Tersimpan '+(tbMine().length+1),parseFloat(o.style.width)||220,parseFloat(o.style.height)||90,d]]));toast('Disimpan ke galeri');}catch(e){toast('Gagal menyimpan');}return;}
        tbInsert(L[+g]);},360);};
  /* --- tabel cepat --- */
  const grid=(rows,o={})=>tb(rows.map((r,i)=>r.map((v,k)=>cell(String(v),(o.css?o.css(i,k):''))).join('')),o.w?`width:${o.w};`:'');
  const cal=style=>{const d=new Date(),y=d.getFullYear(),m=d.getMonth(),first=(new Date(y,m,1).getDay()+6)%7,len=new Date(y,m+1,0).getDate(),mon=d.toLocaleDateString('id-ID',{month:'long'});
    const rows=[['S','S','R','K','J','S','M']];let r=Array(first).fill('');for(let i=1;i<=len;i++){r.push(i);if(r.length===7){rows.push(r);r=[];}}if(r.length)rows.push(r.concat(Array(7-r.length).fill('')));
    const css=[(i)=>(i===0?'border-bottom:3px solid #000;font-weight:bold;':'')+R,(i,k)=>C+(i===0?`color:#2e75b6;`:'')+(k?'border-left:1px solid #bdd7ee;':''),(i,k)=>R+(i===0?'color:#2e75b6;':`border-top:1px solid #999;border-right:2px solid ${k>4?'#2e75b6':'#999'};height:36px;`),(i)=>C+fill('#1f4e79')+(i===0?'font-weight:bold;':'')][style];
    return P(`<b>${mon} ${y}</b>`,`font-size:18pt;${[ '',C+'color:#2e75b6;',R+'color:#2e75b6;','color:#1f4e79;'][style]}`)+grid(rows,{css});};
  const sub2=dark=>P('Pendaftaran perguruan tinggi','font-weight:bold;')+grid([['Perguruan','Mahasiswa baru','Lulusan','Perubahan'],['','<i>Sarjana</i>','',''],['Universitas Cedar',110,103,'+7'],['Akademi Elm',223,214,'+9'],['Institut Maple',197,120,'+77']],
    {css:i=>i===0?'font-weight:bold;'+(dark?fill('#4472c4')+'border-bottom:2px solid #000;':'color:#2e75b6;border-top:1px solid #5b9bd5;border-bottom:1px solid #5b9bd5;'):dark?'':'color:#2e75b6;'});
  const QT=()=>[['Kalender 1',cal(0)],['Kalender 2',cal(1)],['Kalender 3',cal(2)],['Kalender 4',cal(3)],
    ['Tabel Ganda',P('<b>Alfabet Yunani</b>')+grid([['Nama','Besar','Kecil','Nama','Besar','Kecil'],['Alpha','Α','α','Nu','Ν','ν'],['Beta','Β','β','Xi','Ξ','ξ'],['Gamma','Γ','γ','Omicron','Ο','ο'],['Delta','Δ','δ','Pi','Π','π']],{css:i=>i?'':'border-bottom:1px solid #000;font-weight:bold;'})],
    ['Matriks',grid([['Kota','Titik A','Titik B','Titik C','Titik D','Titik E'],['Titik A','—','','','',''],['Titik B',87,'—','','',''],['Titik C',64,56,'—','',''],['Titik D',37,32,91,'—',''],['Titik E',93,35,54,43,'—']],{css:(i,k)=>i===0?'border-bottom:3px solid #5b9bd5;':(k?`border-left:1px solid ${BLU};`:'')+(k&&i%2?'background-color:#deeaf6;':'')})],
    ['Daftar Tabel',grid([['BARANG','JUMLAH'],['Buku',1],['Majalah',3],['Buku catatan',1],['Pulpen',3],['Pensil',2],['Stabilo','2 warna'],['Gunting','1 buah']],{w:'50%',css:(i,k)=>i?(k?'':'border-right:1px solid #bbb;'):fill('#a5a5a5')+'font-weight:bold;'})],
    ['Dengan Subjudul 1',sub2(false)],['Dengan Subjudul 2',sub2(true)]];
  const quickTables=()=>{const L=QT();gal(GH('Bawaan')+L.map(([n,h],i)=>tile(i,n,h,110)).join(''),'<hr>'+cmd('back',XI.back+' Kembali'),(g,c)=>{if(c)return sub(tablePicker);closeWP();exec('insertHTML',L[+g][1]+'<p><br></p>');});};
  const textToTable=()=>{focus();const txt=getSelection().toString();if(!txt.trim())return toast('Blok teks dulu');
    const lines=txt.split('\n').filter(l=>l.trim()),sep=lines.some(l=>l.includes('\t'))?'\t':lines.some(l=>l.includes(';'))?';':',',rows=lines.map(l=>l.split(sep)),n=Math.max(...rows.map(r=>r.length));
    exec('insertHTML',`<table style="width:100%;table-layout:fixed">${rows.map(r=>`<tr>${Array.from({length:n},(_,i)=>`<td>${esc((r[i]||'').trim())||'<br>'}</td>`).join('')}</tr>`).join('')}</table><p><br></p>`);};
  const xlsTable=()=>exec('insertHTML',`<table style="width:100%;table-layout:fixed">${Array.from({length:8},(_,r)=>`<tr>${['','A','B','C','D','E'].map((h,c)=>r===0?`<td style="background-color:#e7e6e6;text-align:center">${h||'<br>'}</td>`:c===0?`<td style="background-color:#e7e6e6;text-align:center">${r}</td>`:'<td><br></td>').join('')}</tr>`).join('')}</table><p><br></p>`);
  /* --- dialog Sisipkan Bagan --- */
  const{CT,CPAL,svg:chartSVG,serDef,rowsOf}=window.WordChart;
  const CDEF=' , Seri 1, Seri 2, Seri 3\nKategori 1, 4.3, 2.4, 2\nKategori 2, 2.5, 4.4, 2\nKategori 3, 3.5, 1.8, 3\nKategori 4, 4.5, 2.8, 5';
  const CNAMA={Terbaru:'recent',Templat:'templ',Kolom:'col',Garis:'line',Lingkaran:'pie',Batang:'bar',Area:'area','X Y (Sebar)':'xy',Saham:'stock:hlc',Permukaan:'surf3',Radar:'radar',Kombinasi:'combo'};
  const mini=(t,w,h,gray)=>(chartSVG(t,t.startsWith('stock')?'x,a,b,c,d,e\n1,3,4,2,3,3\n2,4,5,3,4,4\n3,2,4,1,3,2':'x,a,b,c\n1,4,2,3\n2,2,4,3\n3,3,2,5',gray?{pal:['#777','#bbb','#555','#999','#ddd'],title:0,legend:0,axis:0,grid:0}:{})||'').replace('width="480" height="300"',`width="${w}" height="${h}"`).replace(/stroke-width="[\d.]+"/g,m=>gray?'stroke-width="8"':m).replace(/r="4"/g,gray?'r="11"':'r="4"');
  const allT=()=>Object.values(CT).flat(),catOf=t=>Object.keys(CT).find(k=>CT[k].some(x=>x[0]===t));
  function chartDlg(old){
    const cur=old&&old.dataset&&old.dataset.chart?JSON.parse(old.dataset.chart):null;
    let type=cur?cur.t:'col',cat=catOf(type),ser=cur&&cur.ser;
    const conf=()=>{const c={...(cur||{}),t:type,d:q('.cv').value};delete c.ser;if(cat==='Kombinasi'&&ser)c.ser=ser;return c;};
    const d=dlg(cur?'Ubah Tipe Bagan':'Sisipkan Bagan',`<div class="bgw" style="display:flex;gap:8px;width:min(680px,88vw)"><div class="cl" style="width:112px;flex:none;overflow:auto;border-right:1px solid #ddd;font-size:13px"></div><div style="flex:1;min-width:0;overflow:auto"><div class="cs" style="display:flex;flex-wrap:wrap;gap:2px;border-bottom:1px solid #ccc;padding-bottom:6px"></div><h3 class="cn" style="margin:8px 0;font-weight:400"></h3><div class="cp" style="border:3px solid #c5d9f1;max-width:440px"></div><div class="ctb"></div><textarea class="cv" hidden></textarea></div></div>`,()=>{
      const c=conf(),svg=chartSVG(c.t,c.d,c);if(!svg||svg.includes('data-kurang')){toast('Data bagan belum sesuai');return false;}
      store.set('chrec',[type,...store.get('chrec',[]).filter(x=>x!==type)].slice(0,6));
      if(cur){chartDraw(old,c);return;}
      window.WordChartData.close();
      chartImg(c,url=>{exec('insertHTML',`<p><img data-baru="1" src="${url}" data-wrap="in" data-chart="${JSON.stringify(c).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;')}" style="width:480px;height:300px"></p><p><br></p>`);
        const n=page.querySelector('img[data-baru]');if(n){n.removeAttribute('data-baru');pick(n,true);dataWin(n);}});});
    const q=s=>d.querySelector(s);q('.dg').classList.add('tetap','bgn');q('.dg').style.maxWidth='96vw';q('.cv').value=cur?cur.d:CDEF;
    const preview=()=>{const c=conf();q('.cp').innerHTML=(chartSVG(type,c.d,c)||'Data belum benar').replace('width="480" height="300"','width="100%" height="auto"');};
    const series=()=>{q('.cp').style.maxWidth=cat==='Kombinasi'?'300px':'440px';if(cat!=='Kombinasi'){q('.ctb').innerHTML='';return;}const names=rowsOf(q('.cv').value)[0].slice(1,7);if(!ser||ser.length!==names.length)ser=serDef(type,names.length);
      q('.ctb').innerHTML='<p style="margin:8px 0 2px">Pilih tipe bagan dan sumbu untuk seri data:</p><table style="width:100%;font-size:13px"><tr><th align="left">Nama Seri</th><th align="left">Tipe Bagan</th><th>Sumbu Sekunder</th></tr>'+names.map((n,i)=>`<tr><td><span style="color:${CPAL[i]}">■</span> ${esc(n)}</td><td><select data-ct="${i}">${[['col','Kolom Berkelompok'],['col:s','Kolom Bertumpuk'],['line','Garis'],['line:m','Garis dengan Penanda'],['area','Area'],['area:s','Area Bertumpuk']].map(([v,l])=>`<option value="${v}"${ser[i].t===v?' selected':''}>${l}</option>`).join('')}</select></td><td align="center"><input type="checkbox" data-ax="${i}"${ser[i].ax?' checked':''}></td></tr>`).join('')+'</table>';};
    const draw=()=>{q('.cl').innerHTML=Object.entries(CNAMA).map(([c,ic])=>`<div data-cat="${c}" style="display:flex;align-items:center;gap:5px;padding:5px 3px;cursor:pointer;${c===cat?'background:#c5d9f1':''}"><span style="width:22px;flex:none;text-align:center">${XI[ic]||mini(ic,22,15,1)}</span>${c}</div>`).join('');
      const list=cat==='Terbaru'?store.get('chrec',[]).map(t=>allT().find(x=>x[0]===t)).filter(Boolean):CT[cat]||[];
      if(list.length&&!list.some(x=>x[0]===type))type=list[0][0];
      q('.cs').innerHTML=list.map(([t,n])=>`<button data-ty="${t}" title="${n}" style="width:58px;height:46px;padding:2px;border:0;background:${t===type?'#c5d9f1':'#fff'}">${mini(t,54,40,1)}</button>`).join('')||(cat==='Templat'?'Belum ada templat tersimpan.':'Belum ada bagan yang baru dipakai.');
      q('.cn').textContent=list.length?allT().find(x=>x[0]===type)[1]:'';series();preview();};
    d.addEventListener('click',e=>{const c=e.target.closest('[data-cat]'),t=e.target.closest('[data-ty]');if(c){cat=c.dataset.cat;ser=null;if(CT[cat])type=CT[cat][0][0];draw();}else if(t){type=t.dataset.ty;ser=null;draw();}});
    d.addEventListener('change',e=>{const s=e.target.dataset;if(s.ct!==undefined){ser[+s.ct].t=e.target.value;preview();}else if(s.ax!==undefined){ser[+s.ax].ax=e.target.checked?1:0;preview();}});
    q('.cv').addEventListener('input',()=>{series();preview();});draw();
  }
  /* ===== Alat Bagan: tab Desain & Format ===== */
  function chartImg(c,cb){const im=new Image();im.onload=()=>{const v=document.createElement('canvas');v.width=960;v.height=600;const x=v.getContext('2d');x.drawImage(im,0,0,960,600);cb(v.toDataURL('image/png'));};
    im.src='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(chartSVG(c.t,c.d,c));}
  function chartDraw(o,c){o.dataset.chart=JSON.stringify(c);chartImg(c,u=>{const d=o.dataset;delete d.org;o.src=u;
    if(d.bv||d.se||/^in/.test(d.sh||''))o.decode().catch(()=>{}).then(()=>acts.picSet(o,{}));else done(1);});}
  const chartSel=()=>selObj&&selObj.dataset.chart?selObj:null;
  const chartOk=c=>{const s=chartSVG(c.t,c.d,c);return!!s&&!s.includes('data-kurang');};
  const dataXl=o=>window.WordChartData.excel(o,chartDraw,chartOk,toast);
  const dataWin=o=>window.WordChartData.open($('.wd'),o,chartDraw,chartOk,()=>dataXl(o));
  const chartMod=f=>{const o=chartSel();if(!o)return toast('Pilih bagan dulu');const c=JSON.parse(o.dataset.chart);f(c,o);chartDraw(o,c);};
  const chartRows=t=>t.split('\n').filter(l=>l.trim()).map(l=>l.split(/[;,\t]/).map(x=>x.trim()));
  const chartMenu=list=>pickMenu(list.map(([l,p])=>({l,p})),i=>chartMod(c=>Object.assign(c,typeof i.p==='function'?i.p(c):i.p)));
  /* elemen terpilih: ca=area bagan, pa=area plot, tt=judul/teks, lg=legenda, angka=seri */
  const chartPart=()=>{const e=$('[data-s=cpart]');return e?e.value:'ca';};
  const EL=/^(ax|ay|gl)$/;
  const paneGet=()=>{const c=JSON.parse(chartSel().dataset.chart),p=chartPart(),d=chartSel().dataset;
    if(EL.test(p)){const e=c[p]||{},g=(e.gl||'').split('|');return{...e,line0:e.line==='none'?'none':e.line?'solid':'',fill0:!e.fill?'':e.fill==='none'?'none':e.fill[0]==='g'?'grad':'solid',lw:e.lw?+(e.lw*.75).toFixed(2):'',glc:g[0],gls:g[1]?g[1]*.75:'',nto:!e.to};}
    const s=chartState(),g=(p==='ca'?d.gl||'':'').split('|');
    return{fill:s.fill,line:s.line,lw:s.lw?+(s.lw*.75).toFixed(2):'',dash:s.dash,fill0:s.fill[0]==='g'?'grad':'',line0:s.line==='none'?'':'solid',tc:c.tf,to:c.to,nto:!c.to,rot:0,sh:p==='ca'?d.sh:'',glc:g[0],gls:g[1]?g[1]*.75:''};};
  function paneSet(k,v){const p=chartPart(),o=chartSel(),now=paneGet();
    const col=/^#\w{6}$/.test(now.fill||'')?now.fill:'#5b9bd5';
    if(k==='fill0')return chartShape({fill:v==='none'?'none':v==='solid'?col:v==='grad'?`g|l|90|${col}|#ffffff`:''});
    if(k==='line0')return chartShape({line:v==='none'?'none':v==='solid'?'#595959':''});
    if(k==='lw')v=v>0?+(v*4/3).toFixed(2):'';
    if(k==='fill'||k==='line'||k==='lw'||k==='dash')return chartShape({[k]:v});
    if(k==='glc'||k==='gls'){const c=k==='glc'?v:now.glc||'#5b9bd5',s=k==='gls'?v:now.gls||8;k='gl';v=s>0?c+'|'+(s*4/3).toFixed(1):'';}
    if(p==='ca'&&(k==='sh'||k==='gl'))return acts.picSet(o,{[k]:v});
    if(k==='nto'){k='to';v=v?'':'#595959';}
    if(EL.test(p))return chartMod(c=>{c[p]={...c[p],[k]:v};});
    if(k==='tc'||k==='to')chartText({[k]:v});}
  /* nilai bentuk elemen terpilih, dibaca menu Isi/Garis */
  function chartState(txt){const c=JSON.parse(chartSel().dataset.chart),p=chartPart();
    if(!txt&&EL.test(p)){const e=c[p]||{};return{shape:1,fill:e.fill||'#ffffff',line:e.line||'none',lw:e.lw||'',dash:e.dash||''};}
    if(txt)return{shape:1,fill:c.tf||'#555555',line:c.to||'none',lw:c.tow||'',dash:c.tod||'',sh:c.tsh||'',gl:c.tgl||''};
    const n=/^\d+$/.test(p),ln=(c.ln||{})[p]||{};
    return{shape:1,fill:(n?(c.sc||[])[p]:p==='pa'?c.pa:p==='ca'?c.ca:c.tf)||(n?window.WordChart.CPAL[p]:'#ffffff'),
      line:(n?(c.sl||[])[p]:p==='pa'?c.pl:p==='ca'?c.cl:c.to)||'none',lw:ln.w||'',dash:ln.d||''};}
  /* Gaya Bentuk: kena pada elemen yang dipilih di Pilihan Saat Ini */
  function chartShape(ch){chartMod(c=>{const p=chartPart(),n=/^\d+$/.test(p),text=p==='tt'||p==='lg';
    if(EL.test(p)){c[p]={...c[p],...ch};return;}
    if('fill' in ch){const v=ch.fill;if(n){c.sc=c.sc||[];c.sc[+p]=v==='none'?'transparent':v;}else c[text?'tf':p]=v==='none'?(p==='ca'?'transparent':''):v;}
    if('line' in ch){const v=ch.line==='none'?'':ch.line;if(n){c.sl=c.sl||[];c.sl[+p]=v;}else c[text?'to':p==='pa'?'pl':'cl']=v;}
    if('lw' in ch||'dash' in ch){c.ln=c.ln||{};const l=c.ln[p]={...c.ln[p]};if('lw' in ch)l.w=ch.lw;if('dash' in ch)l.d=ch.dash;
      if(n){c.sl=c.sl||[];if(!c.sl[+p])c.sl[+p]='#000000';}else if(!text){const k=p==='pa'?'pl':'cl';if(!c[k])c[k]='#000000';}}});}
  /* Gaya WordArt: kena pada semua teks bagan */
  function chartText(ch){const K={tc:'tf',to:'to',tow:'tow',tod:'tod',tsh:'tsh',tgl:'tgl'};
    chartMod(c=>{delete c.te;for(const k in ch)if(K[k])c[K[k]]=ch[k];});}
  const CHPAL=(()=>{const P=x=>x.split(' ').map(c=>'#'+c),
      mono=['41719c 4e84b6 5893cb 7ba9da a4c1e4 c5d5ec','ab5820 c56628 e1772f f0946a f4b29b f8cdc0','767676 8d8d8d a5a5a5 b6b6b6 c9c9c9 dadada','bc8c00 daa300 f3b700 ffc85a ffd595 ffe2bd','30528f 3961aa 426dbf 6d89cc 9daed9 c0c9e6','507e32 5f933c 6da945 8bb971 aeca9f c9dbc1'].map(P);
    return[CPAL,...['5b9bd5 a5a5a5 4472c4 255e91 636363 264478','ed7d31 ffc000 70ad47 9e480e 997300 43682b','70ad47 4472c4 ffc000 43682b 264478 997300'].map(P),
      ...mono,P('636363 b4b4b4 8d8d8d 222222 dadada ababab'),...mono.map(r=>[...r].reverse())];})();
  const CHST=[{},{lbl:1,grid:0,gC:1,legend:'t',up:1},{fx:'stripe',legend:'t',up:1},{ca:'grad',bold:1},{fx:'soft'},{fx:'grad',bold:1},{pa:'hatch',bold:1},{ca:'#2b2b2b',tf:'#f2f2f2',fx:'grad',bold:1},
    {fx:'fade',grid:0},{fx:'line',legend:'t',bold:1},{fx:'grad',legend:'t',up:1,gHm:1},{ca:'#404040',tf:'#f2f2f2',fx:'line',legend:'t',bold:1},{fx:'alpha',grid:0},{fx:'shadow',legend:'t',bold:1}];
  const chStyle=(c,i)=>{['lbl','grid','gC','gHm','gCm','gVm','ca','pa','cl','pl','tf','to','te','ax','ay','gl','sc','sl','ln','tsh','tgl','tow','tod','fx','up','bold','legend'].forEach(k=>delete c[k]);Object.assign(c,CHST[i]);c.st=i;};
  /* galeri Gaya Bagan: satu baris di pita + naik, turun, semua gaya */
  let chRow=0;const chThumbs=[],chPer=()=>window.innerWidth>=900?8:4;
  const chThumb=i=>chThumbs[i]||(chThumbs[i]='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(chartSVG('col','x,a,b,c\n1,4,2,2\n2,2,4,2\n3,3,2,3',CHST[i])));
  const chBtn=(i,attr,cur)=>`<button class="b${i===cur?' cur':''}" ${attr} title="Gaya ${i+1}" aria-label="Gaya bagan ${i+1}"><img src="${chThumb(i)}" alt=""></button>`;
  const chCur=()=>{const o=chartSel();return o?JSON.parse(o.dataset.chart).st||0:0;};
  function chRender(){const g=$('.chgal');if(!g)return;const n=chPer(),rows=Math.ceil(CHST.length/n),cur=chCur();chRow=Math.max(0,Math.min(chRow,rows-1));
    const nav=(a,t,ic,off)=>`<button class="b" data-a="${a}" title="${t}" aria-label="${t}"${off?' disabled':''}>${ic}</button>`;
    g.innerHTML=`<div class="chsv" style="grid-template-columns:repeat(${n},62px)">${CHST.map((_,i)=>i).slice(chRow*n,(chRow+1)*n).map(i=>chBtn(i,`data-a="chst:${i}"`,cur)).join('')}</div><div class="chsn">${nav('chsnav:-1','Baris sebelumnya',XI.up,!chRow)}${nav('chsnav:1','Baris berikutnya',XI.dn,chRow>=rows-1)}${nav('chsmore','Semua gaya',XI.more)}</div>`;}
  const elIc=(k,off)=>{const G='#6d6d6d',O='#e0872a',r=(x,y,w,h,f='#fff',c=G)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}" stroke="${c}" stroke-width="1"/>`,p=(d,c=G,w=1,x='')=>`<path d="${d}" fill="none" stroke="${c}" stroke-width="${w}" ${x}/>`,
      bars=(y=20,d=0)=>r(6+d,y-9,3.5,9)+r(10.5+d,y-13,3.5,13,'#bdbdbd')+r(15+d,y-7,3.5,7),dot=(x,y)=>`<circle cx="${x}" cy="${y}" r="1.4" fill="${G}" stroke="none"/>`;
    const P={axes:bars(19,1)+p('M4 3V20.5H22',O,1.8),
      atitle:bars(17,2)+p('M5 3V18H22')+r(1,7,2.5,8,O,O)+r(9,20,9,2.5,O,O),
      title:r(5,2,14,4,O,O)+bars(21)+p('M3 21.5H21'),
      labels:bars(21)+r(5,8,5,3,O,O)+r(10,3,5,3,O,O)+r(15,10,5,3,O,O),
      dtable:bars(11)+r(3,13,18,9)+r(3,13,18,3,O,O)+p('M3 19H21M9 13V22M15 13V22'),
      errbar:bars(21)+p('M7.8 8V16M6 8H9.6M6 16H9.6M12.2 4V12M10.4 4H14M10.4 12H14M16.8 10V18M15 10H18.6M15 18H18.6',O,1.4),
      grid:p('M3 5H22M3 10H22M3 15H22M3 20H22',O,1.3)+bars(20),
      legend:r(2,3,20,18)+bars(18,-2)+r(17.5,8,2.5,2.5,O,O)+r(17.5,13,2.5,2.5,G),
      lines:p('M3 3V21H21')+p('M5 14L10 8L14 13L20 5',G,1.3)+p('M5 18L10 14L14 17L20 11',O,1.3),
      trend:p('M3 3V21H21')+dot(7,18)+dot(9,13)+dot(12,15)+dot(14,9)+dot(18,10)+dot(19,5)+p('M5 19L21 4',O,1.4,'stroke-dasharray="3 2"'),
      updown:p('M3 4L8 9L16 9L21 4M3 20L8 15L16 15L21 20')+r(6,9,4,6)+r(14,9,4,6,'#bdbdbd')};
    return`<span style="display:inline-block;width:22px;height:22px;flex:none;opacity:${off?.4:1}">${ICS(P[k])}</span>`;};
  /* 11 tata letak cepat ala Word */
  const QL=[{title:1,legend:'r',grid:1},{title:1,legend:'t',lbl:'oe',axV:0},{title:1,legend:'b',grid:1},{legend:'b',lbl:'oe',grid:1},{title:1,dt:1,atV:1,grid:1},{title:1,legend:'r',atV:1,grid:1},
    {legend:'r',atH:1,atV:1,grid:1,gHm:1},{title:1,atH:1,atV:1,gap:0},{title:1,legend:'r',atH:1,atV:1,grid:1},{title:1,legend:'r',lbl:'oe'},{legend:'r',grid:1}];
  const qlIc=l=>{const R=(x,y,w,h,f='#fff')=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}" stroke="#666" stroke-width=".8"/>`,H=(y,x=4,w=0,c='#bbb')=>`<path d="M${x} ${y}h${w}" stroke="${c}" stroke-width=".8"/>`;
    let b=R(.5,.5,47,47),top=l.title?12:5,bot=43,x0=l.atV?10:5,x1=l.legend==='r'?36:44;
    if(l.title)b+=`<rect x="14" y="4" width="20" height="3.5" fill="#aaa"/>`;
    if(l.legend==='t'){b+=R(13,top-2,22,5)+H(top+.5,16,16,'#555');top+=6;}
    if(l.legend==='b'){b+=R(13,39,22,5)+H(41.5,16,16,'#555');bot=36;}
    if(l.legend==='r')b+=R(38,17,7,14)+[20,24,28].map(y=>H(y,39.5,4,'#555')).join('');
    if(l.atH){bot-=5;b+=`<rect x="18" y="${bot+2}" width="12" height="3" fill="#888"/>`;}
    if(l.atV)b+=`<rect x="4" y="${(top+bot)/2-6}" width="3" height="12" fill="#888"/>`;
    if(l.dt)bot-=12;
    if(l.grid)for(let i=0;i<4;i++){const y=top+(bot-top)*i/4;b+=H(y,x0,x1-x0);if(l.gHm)b+=H(y+(bot-top)/8,x0,x1-x0,'#ddd');}
    b+=H(bot,x0,x1-x0,'#666');const w=(x1-x0)/2;
    [[.6,.85,.4],[.45,.3,.7]].forEach((g,i)=>g.forEach((v,j)=>{const bw=l.gap===0?w/3:w/4.5,h=(bot-top)*v,x=x0+w*i+(l.gap===0?0:w/6)+bw*j;b+=R(x,bot-h,bw,h,['#fff','#bbb','#ddd'][j]);if(l.lbl&&j===1)b+=`<rect x="${x-.5}" y="${bot-h-3.5}" width="${bw+1}" height="2" fill="#555"/>`;}));
    if(l.dt)for(let i=0;i<=3;i++)b+=H(bot+2+i*3.5,5,x1-5,'#666')+(i<3?[5,15,25,x1].map(x=>`<path d="M${x} ${bot+2}v10.5" stroke="#666" stroke-width=".6"/>`).join(''):'');
    return`<svg viewBox="0 0 48 48" width="50" height="50">${b}</svg>`;};
  const chartActs={
    chadd(){const o=chartSel();if(!o)return toast('Pilih bagan dulu');const c=JSON.parse(o.dataset.chart),[k,m]=c.t.split(':'),kk=k.replace(/3$/,''),
      cart=!['pie','radar','surf','surfc','stock'].includes(kk),H=kk==='bar',isLine=kk==='line'&&k!=='line3',ax=x=>c[x]===undefined?c.axis!==0:!!c[x];
      const tog=(key,val)=>({[key]:val?0:1}),ask=(key,t,def)=>()=>{const v=prompt(t,c[key]||def);return v===null?{}:{[key]:v};};
      const gv=H?'gC':'grid',gh=H?'grid':'gC',gridOn=x=>x==='grid'?c.grid!==0:!!c[x];
      const pick1=(key,list,cur)=>list.map(([l,v])=>[l,{[key]:v},cur===v]);
      const M=[['Sumbu','axes',cart&&[['Horizontal Utama',tog('axH',ax('axH')),ax('axH')],['Vertikal Utama',tog('axV',ax('axV')),ax('axV')]]],
       ['Judul Sumbu','atitle',cart&&[['Horizontal Utama',tog('atH',c.atH),!!c.atH],['Vertikal Utama',tog('atV',c.atV),!!c.atV],['Ubah teks horizontal…',()=>({atH:1,...ask('atHt','Judul sumbu horizontal','Judul Sumbu')()})],['Ubah teks vertikal…',()=>({atV:1,...ask('atVt','Judul sumbu vertikal','Judul Sumbu')()})]]],
       ['Judul Bagan','title',[...pick1('title',[['Tidak Ada',0],['Di Atas Bagan',1],['Hamparan di Tengah','ov']],c.title===undefined?1:c.title),['Ubah teks judul…',ask('tt','Judul bagan','Judul Bagan')]]],
       ['Label Data','labels',pick1('lbl',[['Tidak Ada',0],['Tengah','c'],['Ujung Dalam','ie'],['Dasar Dalam','ib'],['Ujung Luar','oe'],['Info Data','co']],c.lbl||0)],
       ['Tabel Data','dtable',cart&&!H&&pick1('dt',[['Tidak Ada',0],['Dengan Kunci Legenda',1],['Tanpa Kunci Legenda',2]],c.dt||0)],
       ['Bar Kesalahan','errbar',cart&&pick1('err',[['Tidak Ada',0],['Kesalahan Standar','se'],['Persentase (5%)','pct'],['Simpangan Baku','sd']],c.err||0)],
       ['Garis Kisi','grid',cart&&[['Utama Horizontal',gh,'Horizontal'],['Utama Vertikal',gv,'Vertikal'],['Minor Horizontal',H?'gCm':'gHm'],['Minor Vertikal',H?'gVm':'gCm']].map(([l,key])=>[l,tog(key,gridOn(key)),gridOn(key)])],
       ['Legenda','legend',pick1('legend',[['Tidak Ada',0],['Kanan','r'],['Atas','t'],['Kiri','l'],['Bawah','b']],c.legend===0?0:typeof c.legend==='string'?c.legend:'b')],
       ['Garis','lines',(isLine||kk==='area')&&[['Tidak Ada',{drop:0,hl:0},!c.drop&&!c.hl],['Garis Jatuh',tog('drop',c.drop),!!c.drop],...(isLine?[['Garis Tinggi-Rendah',tog('hl',c.hl),!!c.hl]]:[])]],
       ['Garis Tren','trend',cart&&kk!=='area'&&!/^[sp]/.test(m||'')&&pick1('tr',[['Tidak Ada',0],['Linear','lin'],['Eksponensial','exp'],['Perkiraan Linear','fc'],['Rata-rata Bergerak','ma']],c.tr||0).map(x=>{const p=+chartPart();x[1].trS=p>=0?p:0;return x;})],
       ['Bar Naik/Turun','updown',isLine&&pick1('ud',[['Tidak Ada',0],['Bar Naik/Turun',1]],c.ud||0)]];
      const main=()=>pickMenu(M.map(([l,ic,sub])=>({l:l+' ▸',ic:elIc(ic,!sub),sub})),i=>{if(!i.sub){toast('Tidak tersedia untuk tipe bagan ini');return;}
        pickMenu([{l:'‹ Kembali',back:1},...i.sub.map(([l,p,on])=>({l:(on?'✓ ':'  ')+l,p}))],j=>j.back?main():chartMod(c=>Object.assign(c,typeof j.p==='function'?j.p(c):j.p)));});
      main();},
    chlay(){if(!chartSel())return toast('Pilih bagan dulu');
      openWP(curAnchor,`<div style="display:grid;grid-template-columns:repeat(3,58px);gap:8px 10px;padding:10px">${QL.map((l,i)=>`<button class="b" data-ql="${i}" title="Tata Letak ${i+1}" aria-label="Tata Letak ${i+1}" style="width:58px;height:58px;padding:3px;border:1px solid transparent">${qlIc(l)}</button>`).join('')}</div>`,e=>{
        const b=e.target.closest('[data-ql]');if(!b)return;closeWP();const l=QL[+b.dataset.ql];
        chartMod(c=>{['axis','axH','axV','atH','atV','dt','gC','gHm','gCm','gVm','gap'].forEach(k=>delete c[k]);Object.assign(c,{title:0,legend:0,grid:0,lbl:0},l);});});},
    chcol(){const o=chartSel();if(!o)return toast('Pilih bagan dulu');const cur=String(JSON.parse(o.dataset.chart).pal||CPAL);
      const head=t=>`<div style="padding:6px 8px;background:#eee;font-weight:700;color:#555">${t}</div>`,
        row=i=>`<button class="b" data-pal="${i}" title="${i<4?'Berwarna '+(i+1):'Monokromatik '+(i-3)}" style="display:flex;gap:4px;width:auto;height:auto;margin:2px 4px;padding:3px;border:2px solid ${String(CHPAL[i])===cur?'#8aa8dc':'transparent'}">${CHPAL[i].map(c=>`<span style="width:30px;height:30px;background:${c}"></span>`).join('')}</button>`;
      openWP(curAnchor,head('Berwarna')+[0,1,2,3].map(row).join('')+head('Monokromatik')+CHPAL.slice(4).map((_,i)=>row(i+4)).join(''),e=>{
        const b=e.target.closest('[data-pal]');if(!b)return;closeWP();chartMod(c=>{c.pal=CHPAL[+b.dataset.pal];delete c.sc;});});},
    chst(i){chartMod(c=>chStyle(c,+i));chRender();},
    chsnav(d){chRow+=+d;chRender();},
    chsmore(){if(!chartSel())return toast('Pilih bagan dulu');const cur=chCur();
      openWP($('.chgal'),`<div class="chsall">${CHST.map((_,i)=>chBtn(i,`data-chs="${i}"`,cur)).join('')}</div>`,e=>{
        const b=e.target.closest('[data-chs]');if(!b)return;closeWP();const i=+b.dataset.chs;chartMod(c=>chStyle(c,i));chRow=Math.floor(i/chPer());chRender();});},
    chswap(){const o=chartSel();if(!o)return toast('Pilih bagan dulu');const n=window.WordChartData.swapped(JSON.parse(o.dataset.chart));
      if(!n||!chartOk(n))return toast('Data ini tidak bisa ditukar (paling banyak 6 seri)');window.WordChartData.close();chartDraw(o,n);},
    chdata(){const o=chartSel();if(!o)return toast('Pilih bagan dulu');dataWin(o);},
    chpick(){const o=chartSel();if(!o)return toast('Pilih bagan dulu');window.WordChartData.select(o,chartDraw,chartOk,dlg,toast);},
    chedit(){const o=chartSel();if(!o)return toast('Pilih bagan dulu');
      pickMenu([{l:'Edit Data',ic:'<svg viewBox="0 0 24 24" width="20" height="20"><path d="M2.5 3.5h17v15h-17z M2.5 8.5h17 M2.5 13.5h17 M8 3.5v15 M14 3.5v15" fill="none" stroke="#777"/><path d="M11 21.5l1-4.500 8.500-8.500 3.500 3.500-8.500 8.500z" fill="#2e75b6" stroke="#fff"/></svg>',f:dataWin},{l:'Edit Data di Excel',ic:'<svg viewBox="0 0 24 24" width="20" height="20"><path d="M2.5 3.5h17v15h-17z M2.5 8.5h17 M2.5 13.5h17 M8 3.5v15 M14 3.5v15" fill="none" stroke="#777"/><rect x="10" y="11" width="13" height="12" fill="#217346"/><path d="M13 14l7 6M20 14l-7 6" stroke="#fff" stroke-width="2"/></svg>',f:dataXl}],i=>i.f(o));},
    chtype(){const o=chartSel();if(!o)return toast('Pilih bagan dulu');chartDlg(o);},
    chfmt(){const a=$('[data-cp=cfill]');if(a)a.click();},
    chreset(){chartMod(c=>chStyle(c,c.st||0));}
  };
  function chartParts(o){const e=$('[data-s=cpart]');if(!e)return;const c=JSON.parse(o.dataset.chart),r=chartRows(c.d),names=/^pie/.test(c.t)?r.slice(1).map(x=>x[0]):r[0].slice(1,7),keep=e.value;
    e.innerHTML=[['ca','Area Bagan'],['pa','Area Plot'],['tt','Judul Bagan'],['lg','Legenda'],['ax','Sumbu Horizontal (Kategori)'],['ay','Sumbu Vertikal (Nilai)'],['gl','Garis Kisi Mayor'],...names.map((n,i)=>[i,'Seri "'+n+'"'])].map(([v,n])=>`<option value="${v}">${esc(n)}</option>`).join('');
    e.value=keep;if(e.selectedIndex<0)e.selectedIndex=0;ddSync('cpart');}
  Object.assign(acts,chartActs);
  acts.chfmt=()=>{if(!chartSel())return toast('Pilih bagan dulu');window.WordChartData.close();window.ChartPane.show({host:$('.wd'),part:chartPart,get:paneGet,set:paneSet});};
  Object.assign(acts,{cover:coverGallery,chart:chartDlg,hdrm(){hfGallery('h');},ftrm(){hfGallery('f');},pnm:pnMenu});
  const caseOf=(t,m)=>m==='upper'?t.toUpperCase():m==='lower'?t.toLowerCase():t.toLowerCase().replace(/(^|\s)\S/g,c=>c.toUpperCase());
  let styOff=0,waOff=0;
  const textOk=()=>{const o=selObj,ok=o&&o.dataset.shape&&!window.WordShape.open.includes(o.dataset.shape);if(!ok)toast('Bentuk ini tidak mendukung teks');return ok;};
  const textSet=p=>{if(!textOk())return;if(!selObj.dataset.txt){acts.tedit();Object.assign(selObj.dataset,p);return;}shapeSet(selObj,p);shapeDone();};
  /* gambar ulang teks saat ukuran bentuk diubah */
  const sizeObs=new MutationObserver(list=>list.forEach(({target:o})=>{if(+o.dataset.norot&&(o.dataset.r||'0')!==o.dataset.nr)return shapeSet(o,{});if(needsSize(o.dataset)&&(parseFloat(o.style.width)!==+o.dataset.w||parseFloat(o.style.height)!==+o.dataset.h)&&parseFloat(o.style.width))shapeSet(o,{});}));
  const watchSize=o=>sizeObs.observe(o,{attributes:true,attributeFilter:['style']});
  const shapeDone=()=>{page.dispatchEvent(new Event('input',{bubbles:true}));place();};
  const shapeProp=(k,v)=>{const o=selObj;if(o&&o.dataset.shape&&v!==''){shapeSet(o,{[k]:v});shapeDone();}};
  const sels={
    cpart:()=>window.ChartPane.refresh(),
    sfill:v=>shapeProp('fill',v),sline:v=>shapeProp('line',v),slw:v=>shapeProp('lw',v),
    font:v=>exec('fontName',v),size:v=>setSize(v),color:v=>{focus();dropGradient();exec('foreColor',v);},hilite:v=>exec('hiliteColor',v),
    case(v){
      if(v&&marked().length){marked().forEach(c=>{const w=document.createTreeWalker(c,NodeFilter.SHOW_TEXT);let n;while((n=w.nextNode()))if(n.data.trim())n.data=caseOf(n.data,v);});page.dispatchEvent(new Event('input',{bubbles:true}));return;}
      focus();const t=getSelection().toString();if(t&&v)exec('insertText',caseOf(t,v));},
    lh(v){if(v)blocks().forEach(b=>b.style.lineHeight=v);},
    shade(v){blocks().forEach(b=>b.style.background=v);},
    thm(v){const t=THM[v];applyDesign({h:t[0],b:t[1],hc:t[2],lh:t[3],ps:8});},
    hcol:v=>applyDesign({hc:v}),fpair(v){const[h,b]=v.split('|');applyDesign({h,b});},
    pspace(v){const p=PSP[v];applyDesign({ps:p[0],lh:p[1]});},fx:v=>applyDesign({fx:v}),
    pagecolor:v=>paper.style.background=v,
    wmk(v){if(v==='*')v=prompt('Teks watermark','RAHASIA')||'';paper.classList.toggle('wm',!!v);
      if(v){paper.style.setProperty('--wmt',JSON.stringify(v));paper.style.setProperty('--wms',Math.round(Math.min(140,760/(v.length*.6)))+'px');}},
    bsty:border,bw:border,bcol:border,
    dir:v=>{page.dir=v;},ln(v){page.classList.toggle('ln',!!v);page.dataset.lnm=v;lnMarks();},hyph(v){cfg.hyph={...HY,...cfg.hyph,auto:!!v};hyphApply();},
    brk(v){if(v==='p')acts.pagebreak();else if(v==='c')exec('insertHTML','<div class="cb" style="break-after:column;border-top:1px dashed #999;font-size:9pt;color:#999;text-align:center" contenteditable="false">Pemisah kolom</div><p><br></p>');
      else if(v==='w')exec('insertHTML','<br class="twb" style="clear:both">\u200b');
      else if(SECN[v])exec('insertHTML',`<div class="${v==='continuous'?'sec':'sec pb'}" data-sec="${v}" style="${v==='continuous'?'':'page-break-after:always;'}border-top:3px double #999;text-align:center;color:#999;font-size:9pt" contenteditable="false">Pemisah section (${SECN[v]})</div><p><br></p>`);},
    rvtrans(v){if(!v)return;const t=(String(getSelection()).trim()||page.innerText.trim()).slice(0,1500);if(!t)return toast('Tidak ada teks untuk diterjemahkan');
      window.open('https://translate.google.com/?sl=auto&tl='+v+'&text='+encodeURIComponent(t),'_blank');},
    rvlang(v){if(!v)return;page.lang=v;const on=page.spellcheck;page.spellcheck=false;page.spellcheck=on;toast('Bahasa pemeriksaan diubah');},
    indl:v=>blocks().forEach(b=>b.style.marginLeft=(pnNum(v)||0)+'cm'),indr:v=>blocks().forEach(b=>b.style.marginRight=(pnNum(v)||0)+'cm'),
    spb:v=>blocks().forEach(b=>b.style.marginTop=(pnNum(v)||0)+'pt'),spa:v=>blocks().forEach(b=>b.style.marginBottom=(pnNum(v)||0)+'pt'),
    pos(v){const o=need();if(!o||!v)return;const st=o.style;
      if(cvChild(o))return toast('Tidak tersedia untuk bentuk di dalam kanvas');
      if(o.tagName==='IMG'){if(v==='i')setWrap(o,'in');else{if(!isFloat(o))setWrap(o,'sq');sels.algn(v);}return shapeDone();}st.float='';st.margin='';if(o.tagName==='IMG')st.display='';
      if(v==='l'){st.float='left';st.margin='0 12px 8px 0';}else if(v==='r'){st.float='right';st.margin='0 0 8px 12px';}else if(v==='c'){if(o.tagName==='IMG')st.display='block';st.margin='0 auto';}},
    wrap(v){const o=need();if(!o||!v)return;const st=o.style;
      if(cvChild(o))return toast('Tidak tersedia untuk bentuk di dalam kanvas');
      if(o.tagName==='IMG'){setWrap(o,v);return shapeDone();}
      if(v==='in'){st.float='';st.margin='';st.clear='';if(o.tagName==='IMG')st.display='';}
      else if(v==='sq'){if(!st.float||st.float==='none'){st.float='left';st.margin='0 12px 8px 0';}}
      else{st.float='none';st.clear='both';st.margin='8px 0';if(o.tagName==='IMG')st.display='block';}},
    algn(v){if(!v)return;const o=selObj;if(cvChild(o))return cvAlign(o,v);if(!o)return exec(v==='c'?'justifyCenter':v==='r'?'justifyRight':'justifyLeft');
      if(o.tagName==='IMG'){if(!isFloat(o)){const b=o.parentElement;if(b!==page)b.style.textAlign=v==='l'?'left':v==='r'?'right':'center';return;}const r=rc(o),A=area(o,'margin');unpos(o);return moveBy(o,(v==='l'?A.x0:v==='c'?(A.x0+A.x1-r.w)/2:A.x1-r.w)-r.x,0);}
      if(o.tagName==='TABLE'&&o.dataset.free){alignTable(o,v);return done(1);}
      const st=o.style;st.float='';if(o.tagName==='IMG')st.display='block';st.marginLeft=v==='l'?'0':'auto';st.marginRight=v==='r'?'0':'auto';},
    rot(v){if(!v)return;const o=need();if(!o)return;const d=o.dataset;let r=+d.r||0,fx=+d.fx||1,fy=+d.fy||1;
      if(v==='cw')r+=90;else if(v==='ccw')r-=90;else if(v==='fh')fx*=-1;else fy*=-1;
      Object.assign(d,{r,fx,fy});o.style.transform=fxCss(d).transform;if(d.shape)fxApply(o);},
    hdrs:v=>setHF('h',v),ftrs:v=>setHF('f',v),pnum:pageNum,
    addtxt(v){if(v){exec('formatBlock',v==='p'?'P':v.toUpperCase());blocks().forEach(b=>b.className='');}},
    cstyle(v){cstyle=v;store.set('cs',v);refreshCites();},
    margin(v){const m=v==='last'?store.get('lastm',null)||MG.normal:MG[v];if(!m)return acts.pgdlg();cfg.m=[...m];cfg.gut=0;apply();},orient(v){cfg.land=v==='l';apply();},pgsize(v){cfg.size=v;fitMargin();apply();},cols(v){const f={left:[.29,.71],right:[.71,.29]}[v];cfg.cols=f?2:+v;cfg.colf=f?[...f]:null;apply();colInfo();}
  };

  /* ===== Susun: Posisi, Bungkus Teks, Ratakan, Putar, Grup, Arah Teks ===== */
  const multi=new Set();let multiOn=false,guides=store.get('gdef',{}).guides!==false;
  if(store.get('gdef',{}).show)page.classList.add('grid');
  ['x','y'].forEach((k,i)=>{const v=store.get(i?'gcmy':'gcm');if(v)page.style.setProperty(i?'--gridy':'--grid',v*37.795+'px');});
  const isImg=o=>o&&o.tagName==='IMG',isAbs=o=>o.style.position==='absolute';
  const members=()=>{const s=new Set(multi);if(selObj)s.add(selObj);
    [...s].forEach(o=>{if(o.dataset.grp)page.querySelectorAll(`[data-grp="${o.dataset.grp}"]`).forEach(x=>s.add(x));});
    return[...s].filter(o=>page.contains(o));};
  const msMark=()=>{page.querySelectorAll('.msel').forEach(o=>o.classList.remove('msel'));const m=members();if(m.length>1)m.forEach(o=>o.classList.add('msel'));};
  const kz=()=>(paper.getBoundingClientRect().width/paper.offsetWidth)||1;
  const rc=o=>{const a=o.getBoundingClientRect(),p=paper.getBoundingClientRect(),k=kz();return{x:(a.left-p.left)/k,y:(a.top-p.top)/k,w:a.width/k,h:a.height/k};};
  /* Seperti Word: Sebaris mengikuti teks; wrap lain bisa digeser bebas tanpa mengganti wrap */
  const wrapOf=o=>o.dataset.wrap||(isAbs(o)?'front':o.style.float?'sq':'in');
  const isFloat=o=>wrapOf(o)!=='in';
  const colW=()=>{const c=getComputedStyle(page);return page.clientWidth-parseFloat(c.paddingLeft)-parseFloat(c.paddingRight);};
  /* X dari tepi kiri margin, Y dari atas paragraf jangkar; teks tetap mengisi ruang di atas objek */
  const floatAt=(o,X,Y)=>{const s=o.style,w=o.offsetWidth,cw=colW(),wr=wrapOf(o);
    X=Math.round(Math.max(0,Math.min(X,cw-w)));Y=Math.round(Math.max(0,Y));
    const rest=Math.max(0,cw-w-X),right=wr!=='tb'&&X+w/2>cw/2;
    s.display='';s.clear='';s.float=right?'right':'left';
    s.margin=wr==='tb'?`${Y}px ${rest}px 8px ${X}px`:right?`${Y}px ${rest}px 8px 12px`:`${Y}px 12px 8px ${X}px`;
    if(wr==='tb')o.dataset.tbx=X;
    if(wr==='sq'||wr==='tb')s.shapeOutside=Y>0?`inset(${Y}px 0 0 0) margin-box`:'';};
  /* jangkar pindah ke paragraf di bawah titik lepas, seperti jangkar Word */
  const dropFloat=(o,x,y)=>{const A=area(o,'margin');
    const bl=[...page.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li')].filter(b=>!b.closest('table,.pgap'));
    o.remove();const at=bl.filter(b=>rc(b).y<=y+4).pop()||bl[0];
    if(at)at.prepend(o);else page.prepend(o);
    floatAt(o,x-A.x0,y-(at?rc(at).y:A.y0));};
  const moveBy=(o,dx,dy)=>{if(isAbs(o))return nudge(o,dx,dy);const r=rc(o);dropFloat(o,r.x+dx,r.y+dy);};
  const unpos=o=>{delete o.dataset.posv;delete o.dataset.posh;};
  const nudge=(o,dx,dy)=>{const s=o.style,[a,b]=o.dataset.fix?['left','top']:['marginLeft','marginTop'];s[a]=(parseFloat(s[a])||0)+dx+'px';s[b]=(parseFloat(s[b])||0)+dy+'px';};
  /* jadikan objek mengambang tanpa mengubah letaknya di layar */
  const lift=o=>{if(isAbs(o))return;const r=rc(o),s=o.style;s.float=s.clear=s.shapeOutside='';s.position='absolute';s.margin='0';s.zIndex=5;o.dataset.wrap='front';
    if(o.dataset.fix){s.left=o.offsetLeft+'px';s.top=o.offsetTop+'px';}const n=rc(o);nudge(o,r.x-n.x,r.y-n.y);};
  const setWrap=(o,v)=>{const s=o.style,r=rc(o);
    if(v==='front'||v==='behind'){lift(o);s.zIndex=v==='front'?5:-1;o.dataset.wrap=v;return;}
    ['position','left','top','margin','float','clear','zIndex','display','shapeOutside','shapeMargin'].forEach(p=>s[p]='');
    o.dataset.wrap=v;delete o.dataset.posv;delete o.dataset.posh;delete o.dataset.fix;delete o.dataset.tbx;if(v==='in')delete o.dataset.grp;
    if(v!=='in')floatAt(o,r.x-area(o,'margin').x0,0);
    fixWrap();};
  /* beberapa objek Atas dan Bawah dalam satu paragraf harus sejajar, bukan bertumpuk */
  const fixTb=()=>{const g=new Map();page.querySelectorAll('img[data-wrap=tb][data-tbx]').forEach(o=>{const k=o.closest('p,h1,h2,h3,h4,h5,h6,li,div');g.has(k)?g.get(k).push(o):g.set(k,[o]);});
    const cw=colW();if(cw<=0)return;
    g.forEach(os=>{let prev=0;const px=v=>parseFloat(v)||0,low=Math.max(...os.map(o=>px(o.style.marginTop)+o.offsetHeight));
      os.forEach((o,i)=>{const s=o.style,x=+o.dataset.tbx,w=o.offsetWidth,last=i===os.length-1;if(!w)return;
        const ml=Math.round(x-prev)+'px',mr=(last?Math.max(0,Math.round(cw-x-w)):0)+'px',mb=Math.round(8+(last?low-px(s.marginTop)-o.offsetHeight:0))+'px';
        if(s.marginLeft!==ml)s.marginLeft=ml;if(s.marginRight!==mr)s.marginRight=mr;if(s.marginBottom!==mb)s.marginBottom=mb;prev=x+w;});});};
  /* sanitize membuang url(), jadi shape-outside dipasang ulang dari data-wrap */
  const fixWrap=()=>{fixTb();page.querySelectorAll('img[data-wrap=tight],img[data-wrap=through]').forEach(o=>{const u=`url("${o.getAttribute('src')}")`,m=o.dataset.wrap==='tight'?'8px':'2px';
    if(o.style.shapeOutside!==u)o.style.shapeOutside=u;if(o.style.shapeMargin!==m)o.style.shapeMargin=m;});};
  page.addEventListener('load',fixTb,true);
  new MutationObserver(fixWrap).observe(page,{childList:true,subtree:true,attributes:true,attributeFilter:['src']});
  const area=(o,to)=>{const[W,H]=dims(),m=to==='page'?[0,0,0,0]:cfg.m,y=(pageOf(o)-1)*(H+(cfg.cols>1?0:PG_GAP));return{x0:m[3],x1:W-m[1],y0:y+m[0],y1:y+H-m[2]};};
  let alignTo='margin';
  const needFloat=()=>toast('Tidak tersedia untuk Sebaris dengan Teks: ubah Bungkus Teks dulu');
  const align=v=>{const os=members();if(!os.length)return;
    if(os.length===1&&os[0].dataset.canvas&&!isFloat(os[0]))setWrap(os[0],'tb');if(!os.every(isFloat))return needFloat();
    os.forEach(unpos);const R=os.map(rc);
    let A=area(os[0],alignTo);
    if(alignTo==='sel'&&os.length>1)A={x0:Math.min(...R.map(r=>r.x)),x1:Math.max(...R.map(r=>r.x+r.w)),y0:Math.min(...R.map(r=>r.y)),y1:Math.max(...R.map(r=>r.y+r.h))};
    if(v==='dh'||v==='dv'){const p=v==='dh'?'x':'y',q=v==='dh'?'w':'h';if(os.length<3)return toast('Pilih minimal 3 objek');
      const ix=os.map((_,i)=>i).sort((a,b)=>R[a][p]-R[b][p]),first=R[ix[0]][p],last=R[ix[ix.length-1]],gap=(last[p]+last[q]-first-R.reduce((n,r)=>n+r[q],0))/(os.length-1);
      let at=first;ix.forEach(i=>{moveBy(os[i],p==='x'?at-R[i].x:0,p==='y'?at-R[i].y:0);at+=R[i][q]+gap;});return;}
    os.forEach((o,i)=>{const r=R[i];moveBy(o,v==='l'?A.x0-r.x:v==='c'?(A.x0+A.x1-r.w)/2-r.x:v==='r'?A.x1-r.w-r.x:0,v==='t'?A.y0-r.y:v==='m'?(A.y0+A.y1-r.h)/2-r.y:v==='b'?A.y1-r.h-r.y:0);});};
  /* Posisi 3x3: pindahkan jangkar ke paragraf atas/tengah/bawah halaman, lalu bungkus */
  const position=(o,v,h)=>{const r0=rc(o),A=area(o,'margin');setWrap(o,'sq');
    const x=h==='l'?A.x0:h==='c'?(A.x0+A.x1-r0.w)/2:A.x1-r0.w,y=v==='t'?A.y0:v==='m'?(A.y0+A.y1-r0.h)/2:A.y1-r0.h;
    dropFloat(o,x,y);o.dataset.posv=v;o.dataset.posh=h;};
  const rotate=v=>members().forEach(o=>{const d=o.dataset;let r=+d.r||0,fx=+d.fx||1,fy=+d.fy||1;
    if(v==='cw')r+=90;else if(v==='ccw')r+=270;else if(v==='fh')fx*=-1;else if(v==='fv')fy*=-1;else r=+v;
    Object.assign(d,{r:r%360,fx,fy});if(d.shape)fxApply(o);else o.style.transform=fxCss(d).transform;});
  const layoutDlg=()=>{const o=selObj;if(!isFloat(o))return needFloat();const r=rc(o),A=area(o,'margin'),cm=v=>(v/37.795).toFixed(2);
    const d=dlgTetap('Opsi Tata Letak',`<label>Jarak dari margin kiri (cm) <input class="x1" type="number" step="0.1" value="${cm(r.x-A.x0)}"></label><label>Jarak dari margin atas (cm) <input class="y1" type="number" step="0.1" value="${cm(r.y-A.y0)}"></label><label><input type="checkbox" class="f1"${o.dataset.fix?' checked':''}> Kunci posisi di halaman</label>`,()=>{
      if(isAbs(o))fixPos(o,d.querySelector('.f1').checked);unpos(o);const n=rc(o);moveBy(o,A.x0+d.querySelector('.x1').value*37.795-n.x,A.y0+d.querySelector('.y1').value*37.795-n.y);shapeDone();});};
  const fixPos=(o,on)=>{if(!!o.dataset.fix===on)return;const abs=isAbs(o),r=rc(o);if(on)o.dataset.fix='1';else delete o.dataset.fix;
    if(abs){const s=o.style;s.left=s.top='';s.margin='0';if(on){s.left=o.offsetLeft+'px';s.top=o.offsetTop+'px';}const n=rc(o);nudge(o,r.x-n.x,r.y-n.y);}};
  const gridOn=()=>page.classList.contains('grid');
  const arMenu=(rows,fn)=>openWP(curAnchor,`<div style="max-height:60vh;overflow-y:auto">${rows.map(x=>x==='-'?'<hr style="margin:3px 0;border:0;border-top:1px solid #ddd">':
      `<div class="mi" data-v="${x[0]}"${x[3]?' style="opacity:.4;pointer-events:none"':''}><span style="width:14px">${x[2]?'✓':''}</span><span>${x[1]}</span></div>`).join('')}</div>`,
    e=>{const t=e.target.closest('[data-v]');if(!t)return;closeWP();fn(t.dataset.v);msMark();});
  /* kotak teks terpilih diputar sendiri; selain itu seluruh dokumen */
  const tdBox=()=>selObj&&selObj.dataset.shape&&selObj.dataset.txt?selObj:null;
  const tdNow=()=>tdBox()?tdBox().dataset.tdir||'0':cfg.tdir||'0';
  const tdOff=v=>!tdBox()&&(v==='90'||v==='270');
  const tdSet=v=>{if(tdBox())return shapeProp('tdir',v);
    cfg.tdir=v==='0'?'':v;apply();tdMarks();sched();pdirty();};
  acts.tdmenu=()=>{const now=tdNow();
    openWP(curAnchor,`<div class="tdm">${TDIR.map(([v,n])=>`<button type="button" data-v="${v}" class="${v===now?'on':''}"${tdOff(v)?' disabled':''}>${tdIcon(v)}<span>${n}</span></button>`).join('')}<hr><button type="button" data-v="opt"><em>${TLI.dir}</em><span>Opsi Arah Teks…</span></button></div>`,
      e=>{const t=e.target.closest('[data-v]');if(!t||t.disabled)return;closeWP();if(t.dataset.v==='opt')tdDialog();else tdSet(t.dataset.v);});};
  const tdDialog=()=>{const box=tdBox();let v=tdNow();
    const long='文字abc'.repeat(5)+'↦';
    const ob=(k,cls)=>`<button type="button" class="${cls}" data-v="${k}" title="${TDIR.find(x=>x[0]===k)[1]}"${tdOff(k)?' disabled':''}><span>${k==='ea270'?tdAsia('文字')+'abc':k==='ea'?'文字abc<br>文字↦':'文字abc'}</span></button>`;
    const d=dlgTetap('Arah Teks - '+(box?'Kotak Teks':'Dokumen Utama'),
      `<div class="tdd"><fieldset><legend>Orientasi</legend>${ob('0','h')}<div>${ob('270','s r270')}${ob('ea','s v')}${ob('90','s r90')}</div>${ob('ea270','h')}</fieldset><fieldset><legend>Pratinjau</legend><div class="tdp"><div></div></div></fieldset></div>`+
      `<label>Terapkan ke: <select>${box?'<option>Kotak teks terpilih</option>':'<option>Seluruh dokumen</option><option disabled>Mulai dari titik ini (belum tersedia)</option>'}</select></label>`,()=>tdSet(v));
    const paint=()=>{d.querySelectorAll('.tdd button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
      const pv=d.querySelector('.tdp>div');pv.className=v==='0'?'':'t'+v;pv.innerHTML=v==='ea270'?tdAsia(long):long;};
    d.querySelector('.tdd').addEventListener('click',e=>{const t=e.target.closest('button[data-v]');if(t&&!t.disabled){v=t.dataset.v;paint();}});
    paint();};
  /* karakter Asia diputar satu per satu; bungkusnya dilepas lagi bila pilihan lain dipakai */
  function tdMarks(){
    page.querySelectorAll('span.ea270').forEach(x=>x.replaceWith(...x.childNodes));page.normalize();
    if(cfg.tdir!=='ea270')return;
    const re=/[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff]/,w=document.createTreeWalker(page,NodeFilter.SHOW_TEXT),list=[];
    for(let n;(n=w.nextNode());)if(re.test(n.data)&&!n.parentElement.closest('.pgap,[contenteditable=false]'))list.push(n);
    for(const n of list){const f=document.createDocumentFragment();
      for(const c of n.data){if(re.test(c)){const x=document.createElement('span');x.className='ea270';x.textContent=c;f.append(x);}else f.append(c);}
      n.replaceWith(f);}
  }
  acts.ar=k=>{const o=selObj;if(!isImg(o))return toast('Pilih bentuk atau gambar dulu');const w=wrapOf(o),run=f=>v=>{f(v);shapeDone();};
    if(cvChild(o)&&['pos','wrap','algn'].includes(k))return cvArrange(o,k);
    if(k==='pos'){const cell=(v,h)=>`<button data-v="${v+h}" title="${{t:'Atas',m:'Tengah',b:'Bawah'}[v]} ${{l:'kiri',c:'tengah',r:'kanan'}[h]}" style="width:44px;height:52px;border:1px solid #bbb;background:#fff;position:relative;padding:0"><i style="position:absolute;width:14px;height:12px;background:#5b9bd5;${v==='t'?'top:5px':v==='b'?'bottom:5px':'top:20px'};${h==='l'?'left:5px':h==='r'?'right:5px':'left:15px'}"></i></button>`;
      return openWP(curAnchor,`<div style="padding:0 6px 6px"><div style="background:#f0f0f0;font-weight:700;padding:5px 8px;margin:0 -6px">Sebaris dengan Teks</div><div class="mi" data-v="in"><span>Sebaris</span></div><div style="background:#f0f0f0;font-weight:700;padding:5px 8px;margin:0 -6px">Dengan Pembungkusan Teks</div><div style="display:grid;grid-template-columns:repeat(3,44px);gap:6px;margin:6px 0">${['t','m','b'].map(v=>['l','c','r'].map(h=>cell(v,h)).join('')).join('')}</div><hr class="wpkaki"><div class="mi" data-v="more"><span>Opsi Tata Letak Lainnya…</span></div></div>`,
        e=>{const t=e.target.closest('[data-v]');if(!t)return;closeWP();const v=t.dataset.v;if(v==='more')return layoutDlg();if(v==='in')setWrap(o,'in');else position(o,v[0],v[1]);shapeDone();});}
    if(k==='wrap')return arMenu([...[['in','Sebaris dengan Teks'],['sq','Persegi'],['tight','Rapat'],['through','Tembus'],['tb','Atas dan Bawah'],['behind','Di Belakang Teks'],['front','Di Depan Teks']].map(x=>[...x,w===x[0]]),'-',
      ['move','Pindah Bersama Teks',!o.dataset.fix,!isAbs(o)],['fix','Kunci Posisi di Halaman',!!o.dataset.fix,!isAbs(o)],'-',['more','Opsi Tata Letak Lainnya…',0,!isFloat(o)],['def','Jadikan Tata Letak Default']],v=>{
        if(v==='more')return layoutDlg();if(v==='def'){store.set(o.dataset.shape?'dwrapS':'dwrapP',w);return toast('Tata letak default disimpan');}
        if(v==='move'||v==='fix'){if(v==='fix')lift(o);fixPos(o,v==='fix');}else members().forEach(x=>setWrap(x,v));shapeDone();});
    if(k==='algn'){const n=members().length;return arMenu([['l','Rata Kiri'],['c','Rata Tengah'],['r','Rata Kanan'],'-',['t','Rata Atas'],['m','Rata Tengah Vertikal'],['b','Rata Bawah'],'-',['dh','Distribusikan Horizontal',0,n<3],['dv','Distribusikan Vertikal',0,n<3],'-',
      ['page','Ratakan ke Halaman',alignTo==='page'],['margin','Ratakan ke Margin',alignTo==='margin'],['sel','Ratakan Objek Terpilih',alignTo==='sel',n<2],'-',['guide','Gunakan Panduan Perataan',guides],['grid','Tampilkan Garis Kisi',gridOn()],['gset','Pengaturan Kisi…']],v=>{
        if(v==='page'||v==='margin'||v==='sel'){alignTo=v;return;}if(v==='guide'){guides=!guides;return;}if(v==='grid')return page.classList.toggle('grid');
        if(v==='gset'){acts.griddlg();return;}
        run(align)(v);});}
    if(k==='rot')return arMenu([['cw','Putar Kanan 90°'],['ccw','Putar Kiri 90°'],['fv','Balik Vertikal'],['fh','Balik Horizontal'],'-',['more','Opsi Rotasi Lainnya…']],v=>{
      if(v!=='more')return run(rotate)(v);const d=dlgTetap('Rotasi',`<label>Sudut (derajat) <input type="number" value="${+o.dataset.r||0}"></label>`,()=>run(rotate)(((+d.querySelector('input').value||0)%360+360)%360));});
    const m=members(),g=m.some(x=>x.dataset.grp);
    arMenu([['group','Grupkan',0,m.length<2],['ungroup','Pisahkan Grup',0,!g],'-',['multi','Pilih Beberapa Objek',multiOn]],v=>{
      if(v==='multi'){multiOn=!multiOn;if(!multiOn)multi.clear();else{multi.add(o);toast('Ketuk objek lain untuk menambah pilihan');}return;}
      if(v==='group'&&!m.every(isFloat))return needFloat();
      if(v==='group'){const id='g'+Date.now().toString(36);m.forEach(x=>x.dataset.grp=id);}else m.forEach(x=>delete x.dataset.grp);
      multi.clear();multiOn=false;shapeDone();});};
  /* seperti Word: tombol yang tidak berlaku untuk objek terpilih jadi abu-abu */
  /* di luar tab objek: gambar/bentuk/bagan terpilih -> perintah teks mati; teks diedit -> perintah atur objek mati */
  const NA_TEXT=('font size color hilite grow shrink case removeFormat phonetic cbdr bold italic underline strikeThrough subscript superscript txfx cshd enclose painter '+
      'insertUnorderedList lsul insertOrderedList lsol lsml asian psort style stynav stymore dropcap footnote endnote cite markxe markta').split(' '),
    NA_PARA='outdent indent justifyLeft justifyCenter justifyRight justifyFull pdist lsp pshade pbord indl indr spb spa keepnext brkbefore ctxsp pardlg'.split(' '),
    NA_OBJ='pos wrap fwd bwd algn rot'.split(' ');
  const naMain=o=>{
    const img=!!o&&isImg(o),no=new Set([...(img?NA_TEXT:NA_OBJ),...(img&&isFloat(o)?NA_PARA:[])]);
    root.querySelectorAll('.ribbon:not(.cx) :is(button[data-a],button[data-dd],[data-cp],input[data-s])').forEach(b=>{
      const full=b.dataset.a||b.dataset.dd||b.dataset.cp||b.dataset.s,k=full.split(':')[0];
      /* tab Tata Letak: seperti Word, Posisi/Bungkus/Maju/Mundur/Grup mati selama tidak ada objek terpilih */
      const na=no.has(k)||(!img&&!!b.closest('[data-pane=layout]')&&['ar:pos','ar:wrap','ar:grp','amenu:f','amenu:b'].includes(full));
      if(na===b.classList.contains('na'))return;   /* hanya sentuh yang berubah, status mati lain tidak ditimpa */
      b.classList.toggle('na',na);if('disabled' in b)b.disabled=na;});
  };
  const avail=()=>{
    const o=selObj&&page.contains(selObj)?selObj:null;naMain(o);if(!o)return;
    const off=(sel,no)=>root.querySelectorAll(`.ribbon.cx ${sel},.ribbon[data-pane=layout] ${sel}`).forEach(b=>b.disabled=!!no);
    const A=a=>`[data-a="${a}"]`;
    if(isImg(o)){
      const inline=!isFloat(o),grouped=members().some(x=>x.dataset.grp);
      /* kanvas gambar: hanya perintah yang berlaku, seperti tab Format Word */
      const cv=!!o.dataset.canvas;
      for(const a of ['amenu:f','amenu:b'])off(A(a),inline||cv);
      const kid=cvChild(o);
      off(A('ar:algn'),inline&&!cv);
      off(A('ar:grp'),cv||kid||(inline&&!grouped));
      const line=!!o.dataset.shape&&window.WordShape.open.includes(o.dataset.shape);
      for(const a of ['smenu:fill','smenu:tfill','smenu:toline','smenu:tfx','tmenu:tdir','tmenu:tal','tedit','wam'])off(A(a),line||(cv&&a!=='smenu:fill'));
      off('[data-a^="wap:"]',line||cv);off('.wagal button',line||cv);
      off('[data-a^="sstyp:"]',cv);off(A('sstym'),cv);
      root.querySelectorAll('.ribbon.cx :is(.sgal,.wagal)').forEach(g=>g.classList.toggle('na',cv));
    }else if(o.tagName==='TABLE'){
      const c=curCell();if(!c)return;
      off(A('tmerge'),selCells(o).length<2&&!c.nextElementSibling);
      off(A('tsplitt'),tRows(o).indexOf(c.parentElement)<1||allCells(o).some(x=>x.rowSpan>1));
      off(A('tsort'),tRows(o).length-(o.dataset.hdr?1:0)<2||allCells(o).some(x=>x.rowSpan>1));
    }
  };
  let avq=0;const availSoon=()=>{if(!avq)avq=requestAnimationFrame(()=>{avq=0;if(root.isConnected)avail();});};
  for(const ev of ['click','pointerup','keyup','selectionchange'])document.addEventListener(ev,availSoon,true);
  availSoon();
  /* seret: depan/belakang langsung pindah, pembungkus dipratinjau lalu ditaruh saat dilepas, sebaris pindah di dalam teks */
  const dragSet=o=>{const m=members(),os=m.includes(o)?m:[o];return os.length>1&&!os.every(isFloat)?null:os;};
  let prev=[];
  const dragMove=(o,ev,dx,dy,last)=>{if(!isFloat(o))return dragTo(o,ev);
    const os=members(),ax=dx-last.x,ay=dy-last.y;last.x=dx;last.y=dy;
    if(!prev.length)prev=os.filter(x=>!isAbs(x)).map(x=>({o:x,r:rc(x),t:x.style.transform}));
    prev.forEach(p=>p.o.style.transform=`translate(${dx}px,${dy}px) ${p.t}`);
    os.filter(isAbs).forEach(x=>nudge(x,ax,ay));os.forEach(unpos);
    dropl.hidden=true;if(guides){const r=rc(o),A=area(o,'margin'),cx=(A.x0+A.x1)/2;
      if(Math.abs(r.x+r.w/2-cx)<5){Object.assign(dropl.style,{left:cx+'px',top:A.y0+'px',width:'1px',height:A.y1-A.y0+'px'});dropl.hidden=false;}}
    place();};
  const dragEnd=(o,ev,dx,dy)=>{
    if(!isFloat(o)){if(ev&&ev.type==='pointerup')dropTo(o,ev);}
    else{const ps=prev;prev=[];ps.forEach(p=>p.o.style.transform=p.t);
      if(ev&&ev.type==='pointerup')ps.forEach(p=>dropFloat(p.o,p.r.x+dx,p.r.y+dy));
      if(gridOn()){const g=store.get('gcm',.5)*37.795,r=rc(o),ax=Math.round(r.x/g)*g-r.x,gy=store.get('gcmy',store.get('gcm',.5))*37.795,ay=Math.round(r.y/gy)*gy-r.y;members().forEach(x=>moveBy(x,ax,ay));}}
    dropl.hidden=true;place();};
  /* ===== isi kanvas gambar: bentuk menempel pada kanvas, ikut bergerak, dan tidak bisa keluar ===== */
  const canvasOf=o=>!o||!isImg(o)?null:o.dataset.canvas?o:o.dataset.cv?page.querySelector(`img[data-cvid="${o.dataset.cv}"]`):null;
  const cvKids=c=>c.dataset.cvid?[...page.querySelectorAll(`img[data-cv="${c.dataset.cvid}"]`)]:[];
  const cvSeen=new WeakMap();
  const cvFit=(o,c,adopt)=>{const W=c.offsetWidth,H=c.offsetHeight;if(!W||!H)return;
    if(parseFloat(o.style.width)>W)o.style.width=W+'px';if(parseFloat(o.style.height)>H)o.style.height=H+'px';
    const C=rc(c),r=rc(o),w=o.offsetWidth,h=o.offsetHeight;
    const x=clamp(adopt?r.x-C.x:+o.dataset.cx||0,0,Math.max(0,W-w)),y=clamp(adopt?r.y-C.y:+o.dataset.cy||0,0,Math.max(0,H-h));
    if(adopt){o.dataset.cx=Math.round(x);o.dataset.cy=Math.round(y);}
    const dx=C.x+x-r.x,dy=C.y+y-r.y;if(Math.abs(dx)>.5||Math.abs(dy)>.5)nudge(o,dx,dy);};
  /* dirty = bentuk yang baru diubah pengguna; kalau kanvasnya diam, posisi baru itu yang disimpan */
  const cvSync=dirty=>page.querySelectorAll('img[data-canvas][data-cvid]').forEach(c=>{if(!c.offsetWidth)return;
    const C=rc(c),key=[C.x,C.y,C.w,C.h].map(Math.round).join(),still=cvSeen.get(c)===key;cvSeen.set(c,key);
    let prev=c;cvKids(c).forEach(o=>{if(o.parentNode!==c.parentNode)prev.after(o);prev=o;cvFit(o,c,still&&!!dirty&&dirty.has(o));});});
  new MutationObserver(l=>{cvSync(new Set(l.filter(m=>m.type==='attributes').map(m=>m.target)));if(canvasOf(selObj))place();}).observe(page,{childList:true,subtree:true,attributes:true,attributeFilter:['style']});
  page.addEventListener('input',()=>cvSync());page.addEventListener('load',()=>cvSync(),true);
  /* taruh bentuk baru di dalam kanvas pada kotak (x,y,w,h) */
  const cvPut=(c,k,data,x,y,w,h)=>{if(!c.dataset.cvid)c.dataset.cvid='k'+Date.now().toString(36);
    const t=document.createElement('div');t.innerHTML=shapeHTML(k,data.fill,data.line,'',`width:${Math.round(w)}px;height:${Math.round(h)}px`);
    const o=t.firstChild,ks=cvKids(c);(ks[ks.length-1]||c).after(o);shapeSet(o,data);
    Object.assign(o.dataset,{cv:c.dataset.cvid,cx:Math.round(x),cy:Math.round(y)});
    lift(o);cvFit(o,c);pick(o,true);watchSize(o);shapeDone();
    if(data.txt!==undefined)acts.tedit();};
  /* bentuk di dalam kanvas (seperti Word): posisi & bungkus teks mati; urutan dan perataan berlaku di dalam kanvas */
  const cvChild=o=>!!(o&&o.dataset&&o.dataset.cv&&canvasOf(o));
  const cvOrder=(o,v)=>{const ks=cvKids(canvasOf(o)),i=ks.indexOf(o),n=ks.length-1;
    if(v==='front'&&i<n)ks[n].after(o);else if(v==='fwd'&&i<n)ks[i+1].after(o);else if(v==='back'&&i>0)ks[0].before(o);else if(v==='bwd'&&i>0)ks[i-1].before(o);
    pick(o,true);shapeDone();};
  const cvAlign=(o,v)=>{const c=canvasOf(o),X=c.offsetWidth-o.offsetWidth,Y=c.offsetHeight-o.offsetHeight,x={l:0,c:X/2,r:X}[v],y={t:0,m:Y/2,b:Y}[v];
    if(x!==undefined)o.dataset.cx=Math.round(x);if(y!==undefined)o.dataset.cy=Math.round(y);cvFit(o,c);shapeDone();};
  const cvLayout=o=>{const cm=v=>(v/37.795).toFixed(2);
    const d=dlgTetap('Opsi Tata Letak',`<label>Jarak dari kiri kanvas (cm) <input class="x1" type="number" step="0.1" value="${cm(+o.dataset.cx||0)}"></label><label>Jarak dari atas kanvas (cm) <input class="y1" type="number" step="0.1" value="${cm(+o.dataset.cy||0)}"></label>`,()=>{
      o.dataset.cx=Math.round(d.querySelector('.x1').value*37.795)||0;o.dataset.cy=Math.round(d.querySelector('.y1').value*37.795)||0;cvFit(o,canvasOf(o));shapeDone();});};
  const cvArrange=(o,k)=>{
    if(k==='pos'||k==='wrap'){
      const off='opacity:.4;pointer-events:none',more='<div class="mi" data-v="more"><span>Opsi Tata Letak Lainnya…</span></div>';
      const thumb='<i style="display:inline-block;width:44px;height:52px;border:1px solid #bbb;background:#fff"></i>';
      const body=k==='pos'?`<div style="background:#f0f0f0;font-weight:700;padding:5px 8px">Sebaris dengan Teks</div><div style="${off}"><div>${thumb}</div></div><div style="background:#f0f0f0;font-weight:700;padding:5px 8px">Dengan Pembungkusan Teks</div><div style="${off}"><div style="display:grid;grid-template-columns:repeat(3,44px);gap:6px;margin:6px 0">${thumb.repeat(9)}</div></div>`:
        ['Sebaris dengan Teks','Persegi','Rapat','Tembus','Atas dan Bawah','Di Belakang Teks','Di Depan Teks','Pindah Bersama Teks','Kunci Posisi di Halaman'].map(t=>`<div class="mi" style="${off}"><span>${t}</span></div>`).join('');
      return openWP(curAnchor,`<div style="padding:6px;max-height:60vh;overflow:auto">${body}<hr class="wpkaki">${more}<div class="mi" style="${off}"><span>Jadikan Tata Letak Default</span></div></div>`,e=>{if(e.target.closest('[data-v="more"]')){closeWP();cvLayout(o);}});}
    return arMenu([['l','Rata Kiri'],['c','Rata Tengah'],['r','Rata Kanan'],'-',['t','Rata Atas'],['m','Rata Tengah Vertikal'],['b','Rata Bawah']],v=>cvAlign(o,v));};
  let cvCancel=null;
  /* HP: bentuk langsung muncul di kanvas. PC (mouse): seret di dalam kanvas untuk menggambar */
  const cvInsert=(c,k,data,w,h)=>{if(cvCancel)cvCancel();
    const W=c.offsetWidth,H=c.offsetHeight;w=Math.min(w,W);h=Math.min(h,H);
    if(!matchMedia('(pointer:fine)').matches){const n=cvKids(c).length%6*14;return cvPut(c,k,data,(W-w)/2+n,(H-h)/2+n,w,h);}
    toast('Seret di dalam kanvas untuk menggambar (Esc untuk batal)');page.style.cursor='crosshair';
    const stop=()=>{document.removeEventListener('pointerdown',down,true);document.removeEventListener('keydown',key,true);page.style.cursor='';cvCancel=null;};
    const key=e=>{if(e.key==='Escape'){e.preventDefault();stop();}};
    const down=e=>{const b=c.getBoundingClientRect();if(e.button>0||e.clientX<b.left||e.clientX>b.right||e.clientY<b.top||e.clientY>b.bottom)return stop();
      e.preventDefault();e.stopPropagation();stop();eatClick=true;
      const box=document.createElement('div');box.style.cssText='position:fixed;border:1px dashed #2b579a;pointer-events:none;z-index:9999';document.body.appendChild(box);
      const at=ev=>{const q=c.getBoundingClientRect();return[clamp(ev.clientX,q.left,q.right),clamp(ev.clientY,q.top,q.bottom)];},[sx,sy]=at(e);
      const mv=ev=>{const[x,y]=at(ev);Object.assign(box.style,{left:Math.min(sx,x)+'px',top:Math.min(sy,y)+'px',width:Math.abs(x-sx)+'px',height:Math.abs(y-sy)+'px'});};
      const up=ev=>{document.removeEventListener('pointermove',mv);document.removeEventListener('pointerup',up);box.remove();
        const[x,y]=at(ev),q=c.getBoundingClientRect(),z=kz();let l=(Math.min(sx,x)-q.left)/z,t=(Math.min(sy,y)-q.top)/z,bw=Math.abs(x-sx)/z,bh=Math.abs(y-sy)/z;
        if(bw<8&&bh<8){bw=w;bh=h;}
        cvPut(c,k,data,l,t,Math.max(bw,16),Math.max(bh,16));};
      document.addEventListener('pointermove',mv);document.addEventListener('pointerup',up);};
    document.addEventListener('pointerdown',down,true);document.addEventListener('keydown',key,true);cvCancel=stop;};
  let eatClick=false;
  page.addEventListener('pointerdown',e=>{const o=e.target;eatClick=false;
    if(!isImg(o)||e.button>0||e.ctrlKey||e.shiftKey||page.getAttribute('contenteditable')==='false')return;
    const touch=e.pointerType==='touch',chosen=o.classList.contains('sel')||o.classList.contains('msel');
    if(!touch)e.preventDefault();
    const st={x:e.clientX,y:e.clientY},last={x:0,y:0};let moved=false,d={x:0,y:0};
    /* sentuh: tahan objek kedua untuk menambahkannya ke pilihan */
    const hold=touch&&touchOn()&&!chosen&&isImg(selObj)?setTimeout(()=>{multi.add(selObj);multi.add(o);eatClick=true;msMark();toast(members().length+' objek dipilih');},500):0;
    const mv=ev=>{const k=kz(),dx=(ev.clientX-st.x)/k,dy=(ev.clientY-st.y)/k;
      if(!moved){if(Math.hypot(ev.clientX-st.x,ev.clientY-st.y)<(touch?8:4))return;clearTimeout(hold);
        if(multiOn||(touch&&!chosen)||!dragSet(o))return end();
        moved=true;if(!members().includes(o)){multi.clear();pick(o,true);msMark();}}
      d={x:dx,y:dy};dragMove(o,ev,dx,dy,last);};
    const end=ev=>{clearTimeout(hold);document.removeEventListener('pointermove',mv);document.removeEventListener('pointerup',end);document.removeEventListener('pointercancel',end);
      if(!moved)return;eatClick=true;dragEnd(o,ev,d.x,d.y);done();};
    document.addEventListener('pointermove',mv);document.addEventListener('pointerup',end);document.addEventListener('pointercancel',end);});
  paper.addEventListener('click',e=>{if(eatClick){eatClick=false;e.stopPropagation();e.preventDefault();}},true);
  page.addEventListener('dragstart',e=>{if(isImg(e.target))e.preventDefault();});
  page.addEventListener('contextmenu',e=>{if(isImg(e.target))e.preventDefault();});
  paper.addEventListener('click',e=>{if(e.defaultPrevented)return;const t=e.target;if(!isImg(t)||!page.contains(t))return void(multiOn||(multi.clear(),setTimeout(msMark)));
    if(multiOn||e.ctrlKey||e.shiftKey){e.stopPropagation();e.preventDefault();if(selObj&&isImg(selObj))multi.add(selObj);multi.has(t)&&t!==selObj?multi.delete(t):multi.add(t);if(!selObj)pick(t);}else multi.clear();setTimeout(msMark);},true);
  /* event */
  page.addEventListener('dblclick',e=>{const o=e.target;if(o.dataset&&o.dataset.shape&&!o.dataset.canvas&&page.isContentEditable){pick(o,true);acts.tedit();}});
  page.addEventListener('pointerdown',e=>{if(e.target.dataset&&e.target.dataset.txt)watchSize(e.target);},true);
  /* ===== Tab kontekstual, gagang ubah ukuran/geser, dan perintah tabel / gambar / garis ===== */
  var sv0=null,PXCM=37.795,hnd=null,ctxKind=null,ctxWasRc=false,lastCell=null,imgLock=true,bcfg={w:1,c:'#000000',s:'solid'};
  const bodyW=()=>{const[w]=dims();return w-cfg.m[1]-cfg.m[3];};
  const clamp=(v,a,b)=>Math.max(a,Math.min(b,v));
  const lastFill={},sv=(n,v,f)=>$$(`[data-s=${n}]`).forEach(i=>{if(f||document.activeElement!==i){i.value=v;lastFill[n]=String(i.value);}});
  sv0=sv;const cmv=v=>+(v/PXCM).toFixed(2);
  const smallScr=()=>matchMedia('(max-width:700px),(max-height:500px)').matches;
  const cellOf=n=>{if(!n)return null;n=n.nodeType===3?n.parentElement:n;const c=n&&n.closest&&n.closest('td,th');return c&&page.contains(c)?c:null;};
  const done=(keep)=>{stats();place();ctxFill(true);if(!keep)sched();};

  function showTab(id,collapse){
    const wd=$('.wd');
    $$('.tab[data-tab]').forEach(x=>x.classList.toggle('on',!collapse&&x.dataset.tab===id));
    $$('[data-pane]').forEach(p=>p.hidden=p.dataset.pane!==id);
    wd.classList.toggle('rc',!!collapse);
    const t=$(`.tab[data-tab=${id}]`),bar=$('.tabs');if(t&&bar&&!collapse)bar.scrollTo({left:Math.max(0,t.offsetLeft-60),behavior:'smooth'});
  }
  function ctxSync(force){
    if($('.wd').classList.contains('reading'))return;
    const kind=!selObj?null:selObj.tagName==='TABLE'?'tbl':selObj.tagName==='IMG'?(selObj.dataset.shape?'shp':selObj.dataset.chart?'cdes':'pic'):'hr';
    $$('.tab.ctx').forEach(t=>t.hidden=t.dataset.tab!==kind&&!(kind==='tbl'&&t.dataset.tab==='tbll')&&!(kind==='cdes'&&t.dataset.tab==='cfmt'));
    const wd=$('.wd'),act=$('.tab.on');
    if(kind!=='cdes')window.ChartPane.close();
    if(kind&&kind!==ctxKind){
      if(kind!=='tbl'||force){ctxWasRc=wd.classList.contains('rc');showTab(kind,false);}
      else{const t=$(`.tab[data-tab=${kind}]`),bar=$('.tabs');if(t&&bar)bar.scrollTo({left:Math.max(0,t.offsetLeft-60),behavior:'smooth'});}
    }else if(!kind&&((act&&act.classList.contains('ctx'))||$$('[data-pane]:not([hidden])').some(p=>p.classList.contains('cx')))){
      showTab('home',ctxWasRc||(smallScr()&&false));ctxWasRc=false;
    }
    ctxKind=kind;
    if(hnd)hnd.className='hnd'+(kind==='hr'?' hr':'')+(selObj&&selObj.tagName==='IMG'?' nomv0':'');
    ctxFill();place();
  }
  function ctxFill(f){
    const o=selObj;if(!o||!page.contains(o))return;const sv=(n,v)=>sv0(n,v,f);
    if(o.tagName==='IMG'){
      if(o.dataset.shape){const d=o.dataset;if(/^#/.test(d.fill))sv('sfill',d.fill);if(d.line!=='none')sv('sline',d.line);sv('slw',+d.lw||2);}
      sv('iwc',(o.offsetWidth/PXCM).toFixed(2));sv('ihc',(o.offsetHeight/PXCM).toFixed(2));sv('iw',Math.round(o.offsetWidth));sv('ih',Math.round(o.offsetHeight));
      sv('isc',o.naturalWidth?Math.round(o.offsetWidth/o.naturalWidth*100):100);
      if(o.dataset.chart){chartParts(o);chRender();}
      sv('ibw',parseFloat(o.style.borderWidth)||0);sv('irad',parseFloat(o.style.borderRadius)||0);
      $$('[data-a=ilock]').forEach(b=>b.classList.toggle('on',imgLock));$$('[data-a=ishadow]').forEach(b=>b.classList.toggle('on',!!o.style.boxShadow));
    }else if(o.tagName==='TABLE'){
      ddSync('tbs');ddSync('tbw');sv('tw',cmv(o.offsetWidth));sv('tind',cmv(parseFloat(o.style.marginLeft)||0));
      const c=curCell();if(c){sv('trh',cmv(c.parentElement.offsetHeight));sv('tcw',cmv(c.offsetWidth));
        const cs=getComputedStyle(c.querySelector('p,h1,h2,h3,li,div')||c),va=getComputedStyle(c).verticalAlign,k=(va==='middle'?'m':va==='bottom'?'b':'t')+(cs.textAlign==='center'?'c':/right|end/.test(cs.textAlign)?'r':'l');
        $$('[data-a^=tal9]').forEach(b=>b.classList.toggle('on',b.dataset.a==='tal9:'+k));}
      $$('[data-a=thead]').forEach(b=>b.classList.toggle('on',!!o.dataset.hdr));
      $$('[data-a=tband]').forEach(b=>b.classList.toggle('on',!!o.dataset.band));
      $$('[data-a=tfc]').forEach(b=>b.classList.toggle('on',!!o.dataset.fc));
      for(const[a,k]of[['tlr','lr'],['tlc','lc'],['tvband','vband']])$$(`[data-a=${a}]`).forEach(b=>b.classList.toggle('on',!!o.dataset[k]));
      $$('[data-a=trep]').forEach(b=>b.classList.toggle('on',!!+o.dataset.rep));
    }else if(o.tagName==='HR'){
      sv('hrw',parseFloat(o.style.borderTopWidth)||parseFloat(o.style.height)||1);
      sv('hrp',Math.round(o.offsetWidth/Math.max(1,o.parentElement.clientWidth)*100));
    }
  }

  /* --- sel / grid tabel --- */
  function curCell(){
    const t=selObj&&selObj.tagName==='TABLE'?selObj:null;if(!t)return null;
    const s=getSelection();let c=s.rangeCount&&page.contains(s.anchorNode)?cellOf(s.anchorNode):null;
    if(!c&&lastRange)c=cellOf(lastRange.startContainer);
    if(!c&&lastCell&&t.contains(lastCell))c=lastCell;
    if(c&&c.closest('table')!==t)c=c.closest('table')&&t.contains(c)?[...t.querySelectorAll('td,th')].find(x=>x.contains(c)&&x.closest('table')===t):null;
    return c&&t.contains(c)?c:(tRows(t)[0]&&tRows(t)[0].cells[0])||null;
  }
  function selCells(t){
    const marked=allCells(t).filter(c=>c.classList.contains('csel'));if(marked.length)return marked;
    const out=new Set(),s=getSelection(),r=(s.rangeCount&&page.contains(s.anchorNode)&&!s.isCollapsed)?s.getRangeAt(0):(lastRange&&!lastRange.collapsed?lastRange:null);
    if(r){allCells(t).forEach(c=>{if(r.intersectsNode(c))out.add(c);});}
    if(out.size<2){out.clear();const c=curCell();if(c)out.add(c);}
    return[...out];
  }
  const allCells=t=>[...t.querySelectorAll('td,th')].filter(c=>c.closest('table')===t&&!c.closest('.pgap'));
  const cellsOrAll=t=>{const c=selCells(t);return c.length>1?c:allCells(t);};
  function tgrid(t){
    const g=[],pos=new Map();
    [...t.rows].forEach((tr,r)=>{g[r]=g[r]||[];let c=0;
      [...tr.cells].forEach(cl=>{while(g[r][c])c++;pos.set(cl,{r,c});
        for(let a=0;a<cl.rowSpan;a++)for(let b=0;b<cl.colSpan;b++){if(r+a<tRows(t).length)(g[r+a]=g[r+a]||[])[c+b]=cl;}
        c+=cl.colSpan;});});
    return{g,pos,W:Math.max(0,...g.map(x=>x.length)),H:g.length};
  }
  function newCell(ref){
    const c=document.createElement(ref&&ref.tagName==='TH'?'th':'td');
    if(ref){c.style.cssText=ref.style.cssText;c.style.background='';c.style.backgroundColor='';c.style.height='';c.style.width='';}
    if(ref)['t','b','l','r'].forEach(k=>{const v=ref.getAttribute('data-b'+k);if(v)c.setAttribute('data-b'+k,v);});
    c.innerHTML='<br>';return c;
  }
  const insertAt=(row,nc,col,pos)=>{const ref=[...row.cells].find(c=>pos.has(c)&&pos.get(c).c>col);row.insertBefore(nc,ref||null);};
  const delTable=()=>{const t=selObj;if(!t)return;const nx=t.nextElementSibling;t.remove();pick(null);if(nx&&nx.tagName==='P'&&!nx.textContent.trim()&&!nx.nextElementSibling&&!page.querySelector('table')&&false)nx.remove();stats();};

  function insRow(below){
    const t=selObj,cell=curCell();if(!t||!cell)return;
    const{g,pos,W}=tgrid(t),p=pos.get(cell),k=below?p.r+cell.rowSpan:p.r;
    const tr=document.createElement('tr'),seen=new Set(),refRow=g[Math.min(k,g.length-1)]||[];
    for(let c=0;c<W;c++){
      const up=k>0&&k<g.length?g[k][c]:null;
      if(up&&pos.get(up).r<k){if(!seen.has(up)){up.rowSpan++;seen.add(up);}continue;}
      const ref=refRow[c]||cell,nc=newCell(ref);
      if(ref.colSpan>1&&pos.get(ref).c===c){nc.colSpan=ref.colSpan;c+=ref.colSpan-1;}
      tr.appendChild(nc);
    }
    const before=tRows(t)[k];
    if(before)before.parentNode.insertBefore(tr,before);else tRows(t)[tRows(t).length-1].parentNode.appendChild(tr);
    done();
  }
  function insCol(right){
    const t=selObj,cell=curCell();if(!t||!cell)return;
    const{g,pos,W}=tgrid(t),p=pos.get(cell),k=right?p.c+cell.colSpan:p.c,seen=new Set();
    allCells(t).forEach(c=>c.style.width='');t.style.tableLayout='';
    for(let r=0;r<tRows(t).length;r++){
      const at=k<W?g[r][k]:null;
      if(at&&k>0&&pos.get(at).c<k){if(!seen.has(at)){at.colSpan++;seen.add(at);}continue;}
      const ref=(k>0?g[r][k-1]:null)||at||cell,nc=newCell(ref);nc.colSpan=1;nc.rowSpan=1;
      insertAt(tRows(t)[r],nc,k-1,pos);
    }
    done();
  }
  function delRow(){
    const t=selObj,cell=curCell();if(!t||!cell)return;
    if(tRows(t).length<2)return delTable();
    const{g,pos,W}=tgrid(t),r=pos.get(cell).r,tr=tRows(t)[r],seen=new Set();
    for(let c=0;c<W;c++){
      const cl=g[r][c];if(!cl||seen.has(cl))continue;seen.add(cl);const p=pos.get(cl);
      if(p.r<r)cl.rowSpan--;
      else if(cl.rowSpan>1){const nx=tRows(t)[r+1];cl.rowSpan--;if(nx)insertAt(nx,cl,p.c,pos);}
    }
    tr.remove();done();
  }
  function delCol(){
    const t=selObj,cell=curCell();if(!t||!cell)return;
    const{g,pos,W}=tgrid(t);if(W<2)return delTable();
    const c=pos.get(cell).c,seen=new Set();
    allCells(t).forEach(x=>x.style.width='');
    for(let r=0;r<tRows(t).length;r++){const cl=g[r][c];if(!cl||seen.has(cl))continue;seen.add(cl);if(cl.colSpan>1)cl.colSpan--;else cl.remove();}
    done();
  }
  function merge(){
    const t=selObj;if(!t)return;let cs=selCells(t);const{g,pos}=tgrid(t);
    if(cs.length<2){
      const c=cs[0];if(!c)return;const p=pos.get(c),rt=(g[p.r]||[])[p.c+c.colSpan];
      if(rt&&pos.get(rt).r===p.r&&rt.rowSpan===c.rowSpan)cs=[c,rt];
      else{const bt=(g[p.r+c.rowSpan]||[])[p.c];if(bt&&bt.colSpan===c.colSpan&&pos.get(bt).c===p.c)cs=[c,bt];else return toast('Tidak ada sel di sebelahnya untuk digabung');}
    }
    const set=new Set(cs);let r0,r1,c0,c1,again=true;
    const box=()=>{r0=c0=1e9;r1=c1=-1;set.forEach(c=>{const p=pos.get(c);r0=Math.min(r0,p.r);c0=Math.min(c0,p.c);r1=Math.max(r1,p.r+c.rowSpan-1);c1=Math.max(c1,p.c+c.colSpan-1);});};
    while(again){again=false;box();for(let r=r0;r<=r1;r++)for(let c=c0;c<=c1;c++){const x=(g[r]||[])[c];if(x&&!set.has(x)){set.add(x);again=true;}}}
    const keep=g[r0][c0],rest=[...set].filter(c=>c!==keep).sort((a,b)=>(pos.get(a).r-pos.get(b).r)||(pos.get(a).c-pos.get(b).c));
    rest.forEach(c=>{const has=c.textContent.trim()||c.querySelector('img,table');if(has){if(keep.textContent.trim()||keep.querySelector('img,table'))keep.insertAdjacentHTML('beforeend','<br>');keep.innerHTML=keep.innerHTML.replace(/^<br>$/,'')+c.innerHTML;}c.remove();});
    keep.rowSpan=r1-r0+1;keep.colSpan=c1-c0+1;keep.style.width='';
    const rg=document.createRange();rg.selectNodeContents(keep);rg.collapse(true);const s=getSelection();s.removeAllRanges();s.addRange(rg);lastCell=keep;
    done();
  }
  function split(){
    const t=selObj,cell=curCell();if(!t||!cell)return;
    const{pos}=tgrid(t),p=pos.get(cell);
    if(cell.colSpan>1||cell.rowSpan>1){
      const cs=cell.colSpan,rs=cell.rowSpan;cell.colSpan=1;cell.rowSpan=1;
      for(let a=0;a<rs;a++){const row=tRows(t)[p.r+a];if(!row)continue;for(let b=(a?0:1);b<cs;b++)insertAt(row,newCell(cell),p.c+b-(a?0:0),pos);}
      return done();
    }
    dlgTetap('Pisahkan Sel','<label>Jumlah kolom: <input type="text" inputmode="numeric" class="sn" value="2"></label><label>Jumlah baris: <input type="text" inputmode="numeric" class="sm" value="1"></label>',d=>{
      const n=clamp(parseInt(d.querySelector('.sn').value)||1,1,12),m=clamp(parseInt(d.querySelector('.sm').value)||1,1,12);
      if(n<2&&m<2)return;
      splitCell(t,cell,n,m);
    },'Pisahkan');
  }
  function splitCell(t,cell,n,m){
      let G=tgrid(t),pp=G.pos.get(cell);
      if(n>1){
        const seen=new Set([cell]);for(let r=0;r<G.H;r++){const x=G.g[r][pp.c];if(x&&!seen.has(x)){seen.add(x);x.colSpan+=n-1;}}
        for(let i=1;i<n;i++){const nc=newCell(cell);cell.after(nc);}
      }
      if(m>1){
        G=tgrid(t);pp=G.pos.get(cell);const mine=new Set([cell]);
        for(let i=1;i<n;i++){const x=G.g[pp.r][pp.c+i];if(x)mine.add(x);}
        const seen=new Set();G.g[pp.r].forEach(x=>{if(x&&!mine.has(x)&&!seen.has(x)){seen.add(x);x.rowSpan+=m-1;}});
        let after=tRows(t)[pp.r];
        for(let j=1;j<m;j++){const tr=document.createElement('tr');for(let i=0;i<n;i++)tr.appendChild(newCell(cell));after.after(tr);after=tr;}
      }
      done();
  }
  function freezeCols(t){
    const{g,pos,W}=tgrid(t),w=Array(W).fill(0);
    allCells(t).forEach(c=>{if(c.colSpan===1){const i=pos.get(c).c;w[i]=Math.max(w[i],c.offsetWidth);}});
    const known=w.filter(x=>x>0),avg=known.length?known.reduce((a,b)=>a+b,0)/known.length:t.offsetWidth/Math.max(1,W);
    for(let i=0;i<W;i++)if(!w[i])w[i]=avg;
    allCells(t).forEach(c=>{c.style.width=c.colSpan===1?w[pos.get(c).c]+'px':'';});
    t.style.tableLayout='fixed';t.style.width=w.reduce((a,b)=>a+b,0)+'px';
    return{w,pos,W};
  }
  function setColW(t,c,px){
    const f=freezeCols(t),old=f.w[c];f.w[c]=clamp(px,24,Math.max(24,bodyW()-(f.w.reduce((a,b)=>a+b,0)-old)));
    allCells(t).forEach(x=>{if(x.colSpan===1&&f.pos.get(x).c===c)x.style.width=f.w[c]+'px';});
    t.style.width=f.w.reduce((a,b)=>a+b,0)+'px';
  }
  function setTblW(t,px){
    const f=freezeCols(t),sum=f.w.reduce((a,b)=>a+b,0);px=clamp(px,24*f.W,bodyW());const k=px/sum;
    allCells(t).forEach(x=>{if(x.colSpan===1)x.style.width=f.w[f.pos.get(x).c]*k+'px';});
    t.style.width=px+'px';
  }
  const SIDES=['Top','Right','Bottom','Left'],OPP={Top:'Bottom',Bottom:'Top',Left:'Right',Right:'Left'};
  function nbrs(g,pos,c,s){
    const p=pos.get(c),out=new Set();
    if(s==='Top')for(let b=0;b<c.colSpan;b++)out.add((g[p.r-1]||[])[p.c+b]);
    else if(s==='Bottom')for(let b=0;b<c.colSpan;b++)out.add((g[p.r+c.rowSpan]||[])[p.c+b]);
    else for(let a=0;a<c.rowSpan;a++)out.add((g[p.r+a]||[])[s==='Left'?p.c-1:p.c+c.colSpan]);
    out.delete(undefined);out.delete(c);return[...out];
  }
  const setSide=(c,s,on)=>{
    const a='data-b'+s[0].toLowerCase(),k=bcfg.s;
    if(!on||k==='none'){c.style['border'+s]='none';c.removeAttribute(a);}
    else if(BSTYLES.custom(k)){c.style['border'+s]=`${BSTYLES.tile(k,bcfg.w,'#000').h}px solid transparent`;c.setAttribute(a,`${k}|${bcfg.w}|${bcfg.c}`);}
    else{c.style['border'+s]=`${bcfg.w}px ${k} ${bcfg.c}`;c.removeAttribute(a);}
  };
  function applyBorders(t,mode,cells){
    const{g,pos}=tgrid(t),set=new Set(cells),line=mode!=='none';
    sideHits(g,pos,set,mode,cells).forEach(([c,s,nb])=>{setSide(c,s,line);nb.forEach(n=>setSide(n,OPP[s],line));});
    if(mode==='none')cells.forEach(c=>{setDiag(c,'d',false);setDiag(c,'u',false);});
  }
  function sideHits(g,pos,set,mode,cells){
    const out=[];
    cells.forEach(c=>SIDES.forEach(s=>{
      const nb=nbrs(g,pos,c,s),outer=!nb.length||nb.some(n=>!set.has(n)),h=s==='Top'||s==='Bottom';
      if(mode==='all'||mode==='none'||(mode==='out'&&outer)||(mode==='in'&&!outer)||(mode==='inh'&&!outer&&h)||(mode==='inv'&&!outer&&!h)||(outer&&mode===s.toLowerCase()))out.push([c,s,nb]);
    }));
    return out;
  }
  /* garis diagonal: data-dgd / data-dgu = "jenis|tebal|warna" (dipakai ekspor .docx), --dg* untuk tampilan */
  function setDiag(c,k,on){
    const a='data-dg'+k,v='--dg'+k;
    if(on&&bcfg.s!=='none'){c.setAttribute(a,`${bcfg.s}|${bcfg.w}|${bcfg.c}`);c.style.setProperty(v,bcfg.c);c.style.setProperty(v+'w',Math.max(.6,bcfg.w/2)+'px');}
    else{c.removeAttribute(a);c.style.removeProperty(v);c.style.removeProperty(v+'w');}
  }
  function restyleBorders(t){   /* ubah warna/tebal/jenis pada garis yang sudah ada */
    cellsOrAll(t).forEach(c=>{const cs=getComputedStyle(c);SIDES.forEach(s=>{if(cs['border'+s+'Style']!=='none'&&parseFloat(cs['border'+s+'Width'])>0)setSide(c,s,true);});});
  }
  const STYLES={
    grid:{b:['#000000'],hd:0,band:0},plain:{b:null,hd:0,band:0},out:{b:['#000000'],outer:1,hd:0,band:0},hz:{b:['#7f7f7f'],hz:1,hd:1,band:0},
    blue:{b:['#8eaadb'],hd:'#4472c4',band:'#d9e2f3'},gray:{b:['#a6a6a6'],hd:'#d9d9d9',hdc:'#000000',band:'#f2f2f2'},
    ls1:{b:['#4f81bd'],hz:1,hd:1,band:'#d3dfee',light:1},
    green:{b:['#a9d18e'],hd:'#70ad47',band:'#e2efd9'},orange:{b:['#f4b183'],hd:'#ed7d31',band:'#fbe5d6'}
  };
  function tableStyle(t,k){
    const d=STYLES[k];if(!d)return;
    allCells(t).forEach(c=>{c.style.border='';c.style.background='';c.style.color='';c.style.fontWeight='';});
    ['hdr','band','bandc','fc','lc','lr','vband'].forEach(k=>delete t.dataset[k]);
    if(d.b){bcfg.c=d.b[0];bcfg.w=1;bcfg.s='solid';sv('tbw',1);const ci=$('[data-s=tbc]');if(ci){ci.value=bcfg.c;ci.previousElementSibling.style.borderBottomColor=bcfg.c;}
      if(d.outer)applyBorders(t,'out',allCells(t));else if(d.hz){applyBorders(t,'top',allCells(t));applyBorders(t,'bottom',allCells(t));}else applyBorders(t,'all',allCells(t));
      if(d.hz){allCells(t).forEach(c=>{c.style.borderLeft='none';c.style.borderRight='none';});}
      if(d.light){allCells(t).forEach(c=>c.style.border='none');[...t.rows[0].cells].forEach(c=>{c.style.borderTop=c.style.borderBottom='1.3px solid '+d.b[0];});[...t.rows[t.rows.length-1].cells].forEach(c=>c.style.borderBottom='1.3px solid '+d.b[0]);}}
    else applyBorders(t,'none',allCells(t));
    if(d.hd){t.dataset.hdr='1';[...t.rows[0].cells].forEach(c=>{c.style.fontWeight='700';if(typeof d.hd==='string'){c.style.background=d.hd;c.style.color=d.hdc||'#ffffff';}});}
    if(d.band){t.dataset.band='1';t.dataset.bandc=d.band;[...t.rows].forEach((r,i)=>{if(i>0&&i%2===1)[...r.cells].forEach(c=>c.style.background=d.band);});}
    done(1);
  }
  function setCellAlign(t,v){
    const[vv,hh]=[{t:'top',m:'middle',b:'bottom'}[v[0]],{l:'left',c:'center',r:'right'}[v[1]]];
    selCells(t).forEach(c=>{c.style.verticalAlign=vv;c.style.textAlign=hh;c.querySelectorAll('p,h1,h2,h3,li,div').forEach(b=>b.style.textAlign=hh);});
  }
  function moveBlock(o,dir){
    let b=o;while(b.parentNode&&b.parentNode!==page)b=b.parentNode;
    let n=dir==='up'?b.previousElementSibling:b.nextElementSibling;
    while(n&&n.classList.contains('pgap'))n=dir==='up'?n.previousElementSibling:n.nextElementSibling;
    if(!n)return toast(dir==='up'?'Sudah di paling atas':'Sudah di paling bawah');
    if(dir==='up')n.before(b);else n.after(b);b.scrollIntoView({block:'nearest'});done();
  }

  /* --- gagang ubah ukuran & geser --- */
  hnd=document.createElement('div');hnd.className='hnd';hnd.hidden=true;
  hnd.innerHTML='<i data-h="mv" title="Seret untuk memindahkan">'+XI.move+'</i><i data-h="e" title="Ubah lebar"></i><i data-h="s" title="Ubah tinggi"></i><i data-h="se" title="Ubah ukuran"></i>';
  paper.appendChild(hnd);
  const dropl=document.createElement('div');dropl.className='dropl';dropl.hidden=true;paper.appendChild(dropl);
  function place(){
    if(!hnd)return;
    if(!selObj||!page.contains(selObj)||page.getAttribute('contenteditable')==='false'){hnd.hidden=true;return;}
    const pr=paper.getBoundingClientRect(),k=(pr.width/paper.offsetWidth)||1,r=selObj.getBoundingClientRect();
    if(!r.width&&!r.height){hnd.hidden=true;return;}
    Object.assign(hnd.style,{left:(r.left-pr.left)/k-1+'px',top:(r.top-pr.top)/k-1+'px',width:r.width/k+'px',height:r.height/k+'px'});
    hnd.hidden=false;
  }
  hnd.addEventListener('pointerdown',e=>{
    const g=e.target.closest('[data-h]'),o=selObj;if(!g||!o)return;e.preventDefault();e.stopPropagation();
    const kind=g.dataset.h,pr=paper.getBoundingClientRect(),k=(pr.width/paper.offsetWidth)||1;
    const st={x:e.clientX,y:e.clientY,w:o.offsetWidth,h:o.offsetHeight};
    let tf=null,rows=null;const last={x:0,y:0};
    if(o.tagName==='TABLE'&&kind!=='mv'){tf=freezeCols(o);rows=[...o.rows].map(r=>r.offsetHeight);}
    const ratio=st.h/Math.max(1,st.w);
    const r0=o.tagName==='TABLE'&&kind==='mv'?rc(o):null;
    let md=null;
    const mv=ev=>{
      if(r0){o.style.transform=`translate(${(ev.clientX-st.x)/k}px,${(ev.clientY-st.y)/k}px)`;place();return;}
      const dx=(ev.clientX-st.x)/k,dy=(ev.clientY-st.y)/k;
      if(kind==='mv'){if(o.tagName==='IMG'){if(!dragSet(o))return;md={x:dx,y:dy};dragMove(o,ev,dx,dy,last);}else dragTo(o,ev);return;}
      if(o.tagName==='IMG'){
        let w=st.w,h=st.h;
        if(kind==='e'||kind==='se')w=st.w+dx;if(kind==='s'||kind==='se')h=st.h+dy;
        if(imgLock){if(kind==='s')w=h/ratio;else h=w*ratio;}
        w=clamp(w,16,bodyW());if(imgLock)h=w*ratio;h=Math.max(16,h);
        o.style.width=Math.round(w)+'px';o.style.height=Math.round(h)+'px';
      }else if(o.tagName==='TABLE'){
        if(kind!=='s'){const sum=tf.w.reduce((a,b)=>a+b,0),px=clamp(sum+dx,24*tf.W,bodyW()),f=px/sum;
          allCells(o).forEach(x=>{if(x.colSpan===1)x.style.width=tf.w[tf.pos.get(x).c]*f+'px';});o.style.width=px+'px';}
        if(kind!=='e'){const f=Math.max(.2,(st.h+dy)/st.h);[...o.rows].forEach((r,i)=>r.style.height=Math.max(14,rows[i]*f)+'px');}
      }else if(o.tagName==='HR'){o.style.width=clamp(st.w+dx,20,bodyW())+'px';}
      place();ctxFill();
    };
    const up=ev=>{
      document.removeEventListener('pointermove',mv);document.removeEventListener('pointerup',up);document.removeEventListener('pointercancel',up);
      if(r0){o.style.transform='';if(ev.type==='pointerup'&&(ev.clientX!==st.x||ev.clientY!==st.y))dropTable(o,r0.x+(ev.clientX-st.x)/k,r0.y+(ev.clientY-st.y)/k);}
      else if(kind==='mv'){if(o.tagName==='IMG'){if(md)dragEnd(o,ev,md.x,md.y);}else dropTo(o,ev);}dropl.hidden=true;done();
    };
    document.addEventListener('pointermove',mv);document.addEventListener('pointerup',up);document.addEventListener('pointercancel',up);
  });
  function dropSpot(o,ev){
    hnd.style.visibility='hidden';const el=document.elementFromPoint(ev.clientX,ev.clientY);hnd.style.visibility='';
    if(!el||!page.contains(el))return null;
    if(o.tagName==='IMG'){
      const r=document.caretRangeFromPoint?document.caretRangeFromPoint(ev.clientX,ev.clientY):null;
      if(!r||!page.contains(r.startContainer)||o.contains(r.startContainer))return null;return{range:r};
    }
    let b=el.closest('.page > *');if(!b||b===o||o.contains(b)||b.classList.contains('pgap'))return null;
    const rc=b.getBoundingClientRect();return{block:b,after:ev.clientY>rc.top+rc.height/2,rc};
  }
  function dragTo(o,ev){
    const s=dropSpot(o,ev);if(!s){dropl.hidden=true;return;}
    const pr=paper.getBoundingClientRect(),k=(pr.width/paper.offsetWidth)||1;dropl.hidden=false;
    if(s.range){const rc=s.range.getClientRects()[0]||s.range.getBoundingClientRect();Object.assign(dropl.style,{left:(rc.left-pr.left)/k+'px',top:(rc.top-pr.top)/k+'px',width:'2px',height:Math.max(12,rc.height/k)+'px'});}
    else{const y=(s.after?s.rc.bottom:s.rc.top)-pr.top;Object.assign(dropl.style,{left:(s.rc.left-pr.left)/k+'px',top:y/k-1+'px',width:s.rc.width/k+'px',height:'3px'});}
  }
  /* tabel bebas: jangkar di paragraf terdekat di atasnya, sisanya lewat margin; teks mengalir di sampingnya */
  /* tabel mengambang: X dari margin kiri, Y dari jangkar; teks mengisi atas dan sisi yang kosong */
  function placeTable(t,X,Y){
    const s=t.style,cw=colW(),tw=t.offsetWidth,td=+(t.dataset.td??12);
    X=Math.round(clamp(X,0,Math.max(0,cw-tw)));Y=Math.max(0,Math.round(Y));
    const wrap=cw-tw>60,right=wrap&&X+tw/2>cw/2,rest=Math.max(0,cw-tw-X);
    s.clear='';s.float=wrap?(right?'right':'left'):'';
    s.margin=right?`${Y}px ${rest}px 8px ${td}px`:`${Y}px ${td}px 8px ${X}px`;
    s.shapeOutside=wrap&&Y>0?`inset(${Y}px 0 0 0) margin-box`:'';
    t.dataset.free='1';t.dataset.tx=X;}
  const tableX=(t,h)=>{const r=colW()-t.offsetWidth;return h==='c'?r/2:h==='r'?r:0;};
  const alignTable=(t,h)=>{t.dataset.xs=h;placeTable(t,tableX(t,h),parseFloat(t.style.marginTop)||0);};
  const unfloatTable=t=>{['free','tx','xs','td'].forEach(k=>delete t.dataset[k]);t.style.float=t.style.margin=t.style.shapeOutside='';};
  /* jangkar di blok terdekat di atas titik lepas */
  function dropTable(t,x,y){
    const A=area(t,'margin');
    const bl=[...page.children].filter(b=>b!==t&&!b.classList.contains('pgap'));
    const td=t.dataset.td;unfloatTable(t);if(td!==undefined)t.dataset.td=td;t.remove();
    const at=bl.filter(b=>rc(b).y<=y+4).pop();
    if(at)at.before(t);else page.prepend(t);
    placeTable(t,x-A.x0,0);placeTable(t,x-A.x0,y-rc(t).y);pick(t);
  }
  function dropTo(o,ev){
    const s=dropSpot(o,ev);if(!s)return;
    if(s.range)s.range.insertNode(o);else if(s.after)s.block.after(o);else s.block.before(o);
    pick(o);
  }

  /* tebal sel: teks hasil impor membawa font-weight sendiri, jadi ikut diubah */
  const boldCells=(cells,on)=>cells.forEach(c=>{c.style.fontWeight=on?'700':'';c.querySelectorAll('p,h1,h2,h3,li,span').forEach(x=>x.style.fontWeight=on?'700':'400');});
  /* --- perintah (dipasang ke acts / sels) --- */
  const need2=()=>selObj;
  Object.assign(acts,{
    tins(v){if(v==='above')insRow(0);else if(v==='below')insRow(1);else if(v==='left')insCol(0);else insCol(1);},
    tdel(v){if(v==='row')delRow();else if(v==='col')delCol();else delTable();},
    tmerge:merge,tsplit:split,
    tdistr(v){const t=selObj;if(!t)return;
      if(v==='r'){const hs=[...t.rows].map(r=>r.offsetHeight),a=hs.reduce((x,y)=>x+y,0)/hs.length;[...t.rows].forEach(r=>r.style.height=a+'px');}
      else{const f=freezeCols(t),a=f.w.reduce((x,y)=>x+y,0)/f.W;allCells(t).forEach(c=>{c.style.width=c.colSpan===1?a+'px':'';});}
      done();},
    tmove(v){if(selObj)moveBlock(selObj,v);},
    /* Ulangi Baris Judul (seperti Word): baris pertama, atau beberapa baris teratas yang diseleksi */
    trep(){const t=selObj;if(!t)return;
      if(+t.dataset.rep){delete t.dataset.rep;toast('Baris judul tidak diulang');}
      else{const rs=tRows(t),sel=new Set(selCells(t).map(c=>rs.indexOf(c.parentElement)));let n=1;
        if(sel.has(0))while(sel.has(n))n++;
        t.dataset.rep=n;toast(n>1?n+' baris judul diulang di setiap halaman':'Baris judul diulang di setiap halaman');}
      done(1);sched();},
    thead(){const t=selObj;if(!t)return;t.dataset.hdr=t.dataset.hdr?'':'1';boldCells([...t.rows[0].cells],t.dataset.hdr);done(1);},
    tband(){const t=selObj;if(!t)return;t.dataset.band=t.dataset.band?'':'1';
      const col=t.dataset.bandc||'#f2f2f2';t.dataset.bandc=col;
      [...t.rows].filter(r=>!r.classList.contains('pgap')).forEach((r,i)=>{if(i>0&&i%2===1)[...r.cells].forEach(c=>{c.style.background=t.dataset.band?col:'';});});done(1);},
    tvband(){const t=selObj;if(!t)return;t.dataset.vband=t.dataset.vband?'':'1';const{pos}=tgrid(t);
      allCells(t).forEach(c=>{const p=pos.get(c);if(p&&p.c%2===1&&c.parentElement!==t.rows[0])c.style.background=t.dataset.vband?(t.dataset.bandc||'#f2f2f2'):'';});done(1);},
    tfc(){const t=selObj;if(!t)return;t.dataset.fc=t.dataset.fc?'':'1';boldCells(tRows(t).map(r=>r.cells[0]).filter(Boolean),t.dataset.fc);done(1);},
    tlc(){const t=selObj;if(!t)return;t.dataset.lc=t.dataset.lc?'':'1';boldCells(tRows(t).map(r=>r.cells[r.cells.length-1]).filter(Boolean),t.dataset.lc);done(1);},
    tlr(){const t=selObj;if(!t)return;const rs=tRows(t),r=rs[rs.length-1];if(!r)return;t.dataset.lr=t.dataset.lr?'':'1';boldCells([...r.cells],t.dataset.lr);done(1);},
    tshn(){const t=selObj;if(t)selCells(t).forEach(c=>c.style.background='');},
    ilock(){imgLock=!imgLock;ctxFill();toast(imgLock?'Rasio aspek dikunci':'Rasio aspek dibuka');},
    ireset(){const o=selObj;if(!o)return;o.style.width=o.style.height='';o.removeAttribute('width');o.removeAttribute('height');done(1);setTimeout(()=>{place();ctxFill(true);},60);},
    ifitw(){const o=selObj;if(!o)return;const r=o.offsetHeight/Math.max(1,o.offsetWidth),w=bodyW();o.style.width=w+'px';o.style.height=Math.round(w*r)+'px';done(1);},
    ishadow(){const o=selObj;if(!o)return;o.style.boxShadow=o.style.boxShadow?'':'3px 3px 8px rgba(0,0,0,.4)';ctxFill();},
    ialt(){const o=selObj;if(!o)return;dlg('Teks Alternatif','<label>Deskripsi gambar: <input type="text" class="alt" value="'+(o.getAttribute('alt')||'').replace(/"/g,'&quot;')+'"></label>',d=>{o.setAttribute('alt',d.querySelector('.alt').value);toast('Teks alternatif disimpan');}).querySelector('.dg').classList.add('tetap');},
    delobj(){const o=selObj;if(!o)return;pick(null);if(o.dataset&&o.dataset.canvas)cvKids(o).forEach(x=>x.remove());o.remove();stats();}
  });
  Object.assign(acts,{
    tsort(){const t=selObj,c=curCell();if(!t||!c)return;if(allCells(t).some(c=>c.rowSpan>1))return toast('Tidak bisa mengurutkan sel gabungan');
      const i=c.cellIndex,rs=tRows(t).slice(t.dataset.hdr?1:0);if(rs.length<2)return;
      const par=rs[0].parentNode,end=rs[rs.length-1].nextSibling,txt=r=>(r.cells[i]||{}).innerText||'';
      rs.sort((a,b)=>txt(a).trim().localeCompare(txt(b).trim(),'id',{numeric:true})).forEach(r=>par.insertBefore(r,end));done(1);},
    ttext(){const t=selObj;if(!t)return;const f=document.createDocumentFragment();
      tRows(t).forEach(r=>{const p=document.createElement('p');p.textContent=[...r.cells].map(c=>c.innerText.trim()).join('\t');p.style.whiteSpace='pre-wrap';f.appendChild(p);});
      pick(null);t.replaceWith(f);stats();sched();},
    tsplitt(){const t=selObj,c=curCell();if(!t||!c)return;const rs=tRows(t),i=rs.indexOf(c.parentElement);
      if(i<1)return toast('Letakkan kursor di baris kedua atau di bawahnya');if(allCells(t).some(c=>c.rowSpan>1))return toast('Tidak bisa memisahkan sel gabungan');
      const n=t.cloneNode(false),body=n.appendChild(document.createElement('tbody')),gap=document.createElement('p');gap.innerHTML='<br>';
      rs.slice(i).forEach(r=>body.appendChild(r));t.after(gap,n);done(1);sched();},
    tdir(){const t=selObj;if(!t)return;selCells(t).forEach(c=>{const v=c.style.writingMode;c.style.writingMode=!v?'vertical-rl':v==='vertical-rl'?'sideways-lr':'';});done(1);}
  });
  function applyTS(t){
    const[k,v,n]=t.dataset.ts.split('.'),{pos}=tgrid(t),cells=allCells(t),R=tRows(t).length,C=Math.max(...cells.map(c=>pos.get(c).c+c.colSpan));
    cells.forEach(el=>{const p=pos.get(el),x=tsCell(k,+v,+n,p.r,p.c,R,C,t.dataset),s=el.style;
      s.borderTop=x.t||'none';s.borderBottom=x.b||'none';s.borderLeft=x.l||'none';s.borderRight=x.r||'none';s.background=x.bg;s.color=x.fg;s.fontWeight=x.bold?'bold':'';});
  }
  Object.assign(acts,{
    tgal(id){closeWP();const t=selObj;if(!t)return;if(!t.dataset.ts){t.dataset.hdr=t.dataset.fc=t.dataset.band='1';}t.dataset.ts=id;applyTS(t);done(1);ctxFill();},
    tgclear(){closeWP();const t=selObj;if(!t)return;delete t.dataset.ts;allCells(t).forEach(c=>{['border','background','color','fontWeight'].forEach(k=>c.style[k]='');setDiag(c,'d',false);setDiag(c,'u',false);});done(1);},
    tgmore(){const head=x=>`<div style="background:#f0f0f0;font-weight:700;padding:5px 8px">${x}</div>`,row=a=>`<div style="display:flex">${a.join('')}</div>`,N=[0,1,2,3,4,5,6];
      openWP(curAnchor.closest('.tgin'),`<div style="width:min(400px,calc(100vw - 14px))">${head('Tabel Polos')}${row(N.map(v=>tsThumb('p',v,0)))}${[['g','Tabel Kisi'],['l','Tabel Daftar']].map(([k,l])=>head(l)+N.map(v=>row(N.map(n=>tsThumb(k,v,n)))).join('')).join('')}<hr class="wpkaki"><div class="mi" data-a="tgclear"><span>Hapus Gaya</span></div></div>`,()=>{});}
  });
  let tsAt=0;
  acts.tgrow=v=>{tsAt=Math.max(0,Math.min(TSROWS.length-1,tsAt+ +v));closeWP();$('.tgr').innerHTML=tsRow(tsAt);};
  /* opsi (baris judul, belang, dst.) menggambar ulang gaya yang sedang dipakai */
  ['thead','tband','tfc'].forEach(k=>{const f=acts[k];acts[k]=v=>{f(v);const t=selObj;if(t&&t.dataset.ts){applyTS(t);done(1);}};});
  let painter=false,sampling=false;
  function setPainter(v){const was=painter;painter=v;$$('[data-a=tpaint]').forEach(b=>b.classList.toggle('on',v));if(v)toast('Ketuk sel untuk memberi garis. Tekan Kuas Garis untuk selesai');else if(was)toast('Kuas garis mati');}
  function setPen(k,w,c){
    w=BWEIGHTS.reduce((a,o)=>Math.abs(o[0]-w)<Math.abs(a-w)?+o[0]:a,1);
    [k,String(w),c].forEach((v,i)=>{const n=['tbs','tbw','tbc'][i],e=$(`[data-s=${n}]`);if(!e)return;e.value=v;ddSync(n);if(i===2)e.previousElementSibling.style.borderBottomColor=v;});
    Object.assign(bcfg,{s:k,w,c});
  }
  /* Border Sampler: ambil jenis, tebal, warna dari sisi sel terdekat dengan titik ketukan */
  page.addEventListener('click',e=>{
    const c=sampling&&e.target.closest('td,th');if(!c)return;sampling=false;
    const r=c.getBoundingClientRect(),d={Top:e.clientY-r.top,Bottom:r.bottom-e.clientY,Left:e.clientX-r.left,Right:r.right-e.clientX};
    const sides=SIDES.filter(x=>vis(c,x)).sort((x,y)=>d[x]-d[y]);
    if(!sides.length)return toast('Sel ini tidak bergaris');
    const x=sides[0],own=BSTYLES.read(c,x);
    if(own)setPen(own[0],+own[1],own[2]);
    else{const cs=getComputedStyle(c),st=cs['border'+x+'Style'];
      const hex='#'+(cs['border'+x+'Color'].match(/\d+/g)||[0,0,0]).slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join('');
      setPen(st,parseFloat(c.style['border'+x+'Width'])||parseFloat(cs['border'+x+'Width'])||1,hex);}
    setPainter(true);
  });
  Object.assign(acts,{
    tpreset(){
      const grays=['#000000','#7f7f7f','#8c8c8c','#999999','#a6a6a6','#666666','#848484'],theme=['#000000','#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'],
        names=['hitam','biru muda','oranye','abu-abu','emas','biru','hijau'];
      const L=[...grays.map((c,i)=>['solid','0.67',c,'Tunggal ½ pt '+(i?'abu-abu':'hitam')]),...theme.map((c,i)=>['solid','2',c,'Tunggal 1½ pt '+names[i]]),...theme.map((c,i)=>['double','0.67',c,'Ganda ½ pt '+names[i]])];
      openWP(curAnchor,`<div class="bgal"><div class="hd wphd">Theme Borders</div><div class="gr">${L.map(([k,w,c,t],i)=>`<button data-g="${i}" title="${t}"${bcfg.s===k&&bcfg.w===+w&&bcfg.c.toLowerCase()===c?' class="cur"':''}>${lineSvg(k==='double'?1:Math.max(1,+w),c,44,k==='double')}</button>`).join('')}</div><hr class="wpkaki"><div class="mi" data-g="pick"><span>${CXI.pen}</span><span>Border Sampler</span></div></div>`,e=>{
        const g=e.target.closest('[data-g]');if(!g)return;closeWP();
        if(g.dataset.g==='pick'){sampling=true;setPainter(false);toast('Ketuk garis pada tabel untuk mengambil gayanya');return;}
        const[k,w,c]=L[+g.dataset.g];setPen(k,w,c);setPainter(true);});
    },
    tpaint(){sampling=false;erasing=false;markErase();if(drawing)setDrawing(false);setPainter(!painter);}
  });
  /* ===== menu Garis Tepi (dipakai bersama tab BERANDA dan DESAIN tabel) ===== */
  const BM=(()=>{
    const dot='stroke="#999" stroke-width="1" stroke-dasharray="1.5 1.8"',on='stroke="#333" stroke-width="1.6"';
    const box=sides=>{const L={t:'M2 2.5h14',b:'M2 15.5h14',l:'M2.5 2v14',r:'M15.5 2v14',h:'M2 9h14',v:'M9 2v14',d:'M3 3l12 12',u:'M3 15L15 3'};
      return `<svg viewBox="0 0 18 18" width="18" height="18" fill="none">${[...'tblrhv'].filter(k=>!sides.includes(k)).map(k=>`<path d="${L[k]}" ${dot}/>`).join('')}${[...sides].map(k=>`<path d="${L[k]}" ${on}/>`).join('')}</svg>`;};
    const svg=b=>`<svg viewBox="0 0 18 18" width="18" height="18" fill="none" stroke="#555" stroke-width="1.2">${b}</svg>`;
    return[['bottom','Garis Bawah',box('b')],['top','Garis Atas',box('t')],['left','Garis Kiri',box('l')],['right','Garis Kanan',box('r')],'-',
      ['none','Tanpa Garis',box('')],['all','Semua Garis',box('tblrhv')],['out','Garis Luar',box('tblr')],['in','Garis Dalam',box('hv')],'-',
      ['inh','Garis Dalam Horizontal',box('h')],['inv','Garis Dalam Vertikal',box('v')],['dgd','Garis Diagonal Turun',box('d')],['dgu','Garis Diagonal Naik',box('u')],'-',
      ['hr','Garis Horizontal',svg('<path d="M2 9h14" stroke-width="2"/><path d="M5 4h8M5 14h8" stroke="#2b579a"/>')],
      ['draw','Gambar Tabel',svg('<path d="M2.5 4.500h10v11h-10zM2.5 10h10M7.5 4.500v11"/><path d="M9 10l6-7 2 2-6 6-2.500.500z" fill="#fff" stroke="#2b579a"/>')],
      ['grid','Tampilkan Garis Kisi',svg('<path d="M2.5 2.500h13v13h-13zM2.5 9h13M9 2.500v13" stroke="#2b579a" stroke-dasharray="2 1.500"/>')],
      ['dlg','Batas dan Pengarsiran…',svg('<path d="M2.5 2.500h13v13h-13z"/><path d="M3 12l9-9M6 15l9-9" stroke="#2b579a"/>')]];
  })();
  /* sel yang dituju: sel terseleksi / sel tempat kursor; kosong = kursor di paragraf biasa */
  function bTarget(){
    focus();const marked=[...page.querySelectorAll('.csel')];if(marked.length)return{t:marked[0].closest('table'),cells:marked};
    const s=getSelection(),r=s.rangeCount&&page.contains(s.anchorNode)?s.getRangeAt(0):lastRange,c=r&&cellOf(r.startContainer);
    if(c){const t=c.closest('table');let cs=r.collapsed?[]:allCells(t).filter(x=>r.intersectsNode(x));if(cs.length<2)cs=[c];return{t,cells:cs};}
    if(selObj&&selObj.tagName==='TABLE'&&page.contains(selObj))return{t:selObj,cells:allCells(selObj)};
    return{t:null,cells:[],els:blocks()};
  }
  const vis=(e,s)=>{const c=getComputedStyle(e),st=c['border'+s+'Style'];return st!=='none'&&st!=='hidden'&&parseFloat(c['border'+s+'Width'])>0;};
  /* pasangan [elemen, sisi] paragraf yang kena suatu mode */
  function paraHits(els,mode){
    const R=els.map(e=>e.getBoundingClientRect()),top=Math.min(...R.map(r=>r.top)),bot=Math.max(...R.map(r=>r.bottom)),out=[];
    els.forEach((e,i)=>{const edge={Top:R[i].top-top<2,Bottom:bot-R[i].bottom<2,Left:true,Right:true};
      SIDES.forEach(s=>{const h=s==='Top'||s==='Bottom';
        if(mode==='all'||mode==='none'||mode===s.toLowerCase()||(mode==='out'&&edge[s])||(mode==='in'&&!edge[s])||(mode==='inh'&&h&&!edge[s]))out.push([e,s]);});});
    return out;
  }
  function bState(tg,mode){
    if(mode==='dgd'||mode==='dgu')return!!tg.cells.length&&tg.cells.every(c=>c.hasAttribute('data-'+mode));
    if(tg.t){const{g,pos}=tgrid(tg.t),set=new Set(tg.cells);
      if(mode==='none')return!sideHits(g,pos,set,'all',tg.cells).some(([c,s,nb])=>vis(c,s)||nb.some(n=>vis(n,OPP[s])));
      const h=sideHits(g,pos,set,mode,tg.cells);return!!h.length&&h.every(([c,s,nb])=>vis(c,s)||nb.some(n=>vis(n,OPP[s])));}
    if(mode==='none')return!!tg.els.length&&!paraHits(tg.els,'all').some(([e,s])=>vis(e,s));
    const h=paraHits(tg.els,mode);return!!h.length&&h.every(([e,s])=>vis(e,s));
  }
  function bApply(mode){
    const tg=bTarget(),diag=mode==='dgd'||mode==='dgu';
    if(!tg.t&&!tg.els.length)return toast('Letakkan kursor di paragraf atau sel dulu');
    if(diag&&!tg.t)return toast('Garis diagonal hanya untuk sel tabel');
    const off=mode!=='none'&&bState(tg,mode);   /* diketuk lagi = hapus, seperti Word */
    if(diag)tg.cells.forEach(c=>setDiag(c,mode[2],!off));
    else if(tg.t){
      if(off){const{g,pos}=tgrid(tg.t);sideHits(g,pos,new Set(tg.cells),mode,tg.cells).forEach(([c,s,nb])=>{setSide(c,s,false);nb.forEach(n=>setSide(n,OPP[s],false));});}
      else applyBorders(tg.t,mode,tg.cells);
    }else{
      const h=paraHits(tg.els,mode);if(!h.length)return toast('Blok minimal 2 paragraf untuk garis dalam');
      h.forEach(([e,s])=>e.style['border'+s]=off||mode==='none'?'':PLINE);
    }
    pdirty();
  }
  acts.pbord=()=>{
    const tg=bTarget(),any=tg.t||tg.els.length;
    const act={draw:drawing,grid:gridShow};
    openWP(curAnchor,`<div class="bmenu">${BM.map(x=>{if(x==='-')return'<hr>';const[m,l,ic]=x;
      const lit=m==='grid'||m==='draw'?act[m]:m!=='hr'&&m!=='dlg'&&m!=='none'&&any&&bState(tg,m);
      const dis=!tg.t&&(m==='dgd'||m==='dgu'||m==='inv');
      return `<div class="mi${lit?' lit':''}${dis?' dis':''}" data-b="${m}"><i>${ic}</i><span>${l}</span></div>`;}).join('')}</div>`,e=>{
      const b=e.target.closest('[data-b]');if(!b)return;closeWP();const m=b.dataset.b;
      if(m==='hr'){focus();exec('insertHorizontalRule');pdirty();}
      else if(m==='draw')setDrawing(!drawing);
      else if(m==='grid')toggleGrid();
      else if(m==='dlg')bDialog();
      else bApply(m);
    });
  };
  function bDialog(){
    const tg=bTarget(),sel=(k,o,v)=>`<select class="${k}">${o.map(([a,b])=>`<option value="${a}"${String(a)===String(v)?' selected':''}>${b}</option>`).join('')}</select>`;
    const d=dlgTetap('Batas dan Pengarsiran',
      `<label>Pengaturan garis ${sel('bset',[['','Jangan ubah'],['none','Tanpa'],['box','Kotak'],['all','Semua'],['in','Dalam saja']],'')}</label>`+
      `<label>Jenis ${sel('bs',BSTYLES.list,bcfg.s)}</label>`+
      `<label>Warna <input type="color" class="bc" value="${bcfg.c}"></label>`+
      `<label>Tebal ${sel('bw',BWEIGHTS,bcfg.w)}</label>`+
      `<label>Pengarsiran ${sel('sm',[['','Jangan ubah'],['none','Tanpa warna'],['fill','Warna isi']],'')} <input type="color" class="sc" value="#d9e2f3"></label>`+
      `<p style="margin:4px 0;color:#666">Diterapkan ke: ${sel('to',tg.t?[['cell','Sel'],['table','Tabel']]:[['para','Paragraf']],'')}</p>`,()=>{
      const q=k=>d.querySelector('.'+k).value,set=q('bset'),sm=q('sm');
      const to=q('to'),x=to==='table'?{t:tg.t,cells:allCells(tg.t)}:tg;
      if(!x.t&&!x.els.length)return toast('Letakkan kursor di paragraf atau sel dulu');
      Object.assign(bcfg,{s:q('bs'),w:+q('bw'),c:q('bc')});
      ['tbs','tbw','tbc'].forEach((n,i)=>{const e=$(`[data-s=${n}]`);if(e){e.value=[bcfg.s,bcfg.w,bcfg.c][i];ddSync(n);if(n==='tbc')e.previousElementSibling.style.borderBottomColor=bcfg.c;}});
      const els=x.t?x.cells:x.els,k=bcfg.s,line=k==='none'?'':`${/thin|thick|double|triple/i.test(k)?Math.max(3,bcfg.w):bcfg.w}px ${/thin|thick|double|triple/i.test(k)?'double':/dash/i.test(k)?'dashed':k==='dotted'?k:'solid'} ${bcfg.c}`;   /* paragraf: padanan CSS terdekat */
      if(set){
        if(x.t){if(set==='all'||set==='in')applyBorders(x.t,set,x.cells);else{applyBorders(x.t,'none',x.cells);if(set==='box')applyBorders(x.t,'out',x.cells);}}
        else{if(set==='none'||set==='box')paraHits(els,'all').forEach(([e,s])=>e.style['border'+s]='');
          if(set!=='none')paraHits(els,set==='box'?'out':set).forEach(([e,s])=>e.style['border'+s]=line);}
      }
      if(sm)els.forEach(e=>e.style.background=sm==='fill'?q('sc'):'');
      pdirty();
    });
  }

  /* --- gambar jenis garis: satu aturan CSS per kombinasi sisi+jenis+tebal+warna --- */
  const bsCSS=$('.wd').appendChild(document.createElement('style')),bsSeen=new Set();
  function drawStyles(){
    page.querySelectorAll('[data-bt],[data-bb],[data-bl],[data-br]').forEach(c=>SIDES.forEach(s=>{
      const k=s[0].toLowerCase(),v=c.getAttribute('data-b'+k);if(!v)return;
      if(c.style['border'+s+'Color']!=='transparent'){c.removeAttribute('data-b'+k);return;}   /* border sudah diganti gaya tabel dll. */
      if(bsSeen.has(k+v))return;bsSeen.add(k+v);
      const[st,w,col]=v.split('|');if(!BSTYLES.custom(st)||!/^#[0-9a-f]{3,8}$/i.test(col))return;
      const T=BSTYLES.tile(st,w,col);
      bsCSS.sheet.insertRule(`.wd .page :is(td,th)[data-b${k}="${window.CSS.escape(v)}"]{--bi${k}:${BSTYLES.url(T,k==='l'||k==='r')};--bw${k}:${T.h}px}`,bsCSS.sheet.cssRules.length);
    }));
  }
  new MutationObserver(drawStyles).observe(page,{subtree:true,childList:true,attributes:true,attributeFilter:['style','data-bt','data-bb','data-bl','data-br']});

  /* --- garis kisi: garis bantu pada sisi sel yang tanpa garis (hanya di layar) --- */
  let gridShow=store.get('tgrid',true),gridTimer=0;
  const gridLayer=paper.appendChild(document.createElement('div'));gridLayer.className='tgl-layer';
  function drawGridlines(){
    let h='';
    if(gridShow){const P=paper.getBoundingClientRect(),z=P.width/paper.offsetWidth||1;
      page.querySelectorAll('table').forEach(t=>{const{g,pos}=tgrid(t);allCells(t).forEach(c=>{
        const off=SIDES.filter(s=>!vis(c,s)&&!nbrs(g,pos,c,s).some(n=>vis(n,OPP[s])));if(!off.length)return;
        const r=c.getBoundingClientRect();
        h+=`<i style="left:${(r.left-P.left)/z-paper.clientLeft}px;top:${(r.top-P.top)/z-paper.clientTop}px;width:${r.width/z}px;height:${r.height/z}px;border-width:${SIDES.map(s=>off.includes(s)?'1px':'0').join(' ')}"></i>`;});});}
    gridLayer.innerHTML=h;
  }
  const gridLater=()=>{clearTimeout(gridTimer);gridTimer=setTimeout(drawGridlines,120);};
  new MutationObserver(gridLater).observe(page,{subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:['style','class','colspan','rowspan']});
  new ResizeObserver(gridLater).observe(page);
  gridLater();

  /* --- Gambar Tabel: seret di halaman = tabel baru; seret di dalam sel = bagi sel --- */
  let drawing=false,drag=null;
  function setDrawing(v){
    drawing=v;page.classList.toggle('drawtbl',v);$$('[data-a=tdraw]').forEach(b=>b.classList.toggle('on',v));if(v){erasing=false;markErase();setPainter(false);sampling=false;}if(!v&&drag){drag.box.remove();drag=null;}
    toast(v?'Seret untuk menggambar tabel; di dalam sel untuk membaginya. Pilih lagi untuk selesai':'Gambar Tabel selesai');
  }
  page.addEventListener('pointerdown',e=>{
    if(!drawing||e.button>0)return;e.preventDefault();e.stopPropagation();
    const box=document.body.appendChild(document.createElement('div'));box.style.cssText='position:fixed;z-index:999;border:1.5px dashed #2b579a;pointer-events:none';
    drag={x:e.clientX,y:e.clientY,cell:cellOf(e.target),box};try{page.setPointerCapture(e.pointerId);}catch{}
  },true);
  page.addEventListener('pointermove',e=>{if(!drag)return;e.preventDefault();
    Object.assign(drag.box.style,{left:Math.min(drag.x,e.clientX)+'px',top:Math.min(drag.y,e.clientY)+'px',width:Math.abs(e.clientX-drag.x)+'px',height:Math.abs(e.clientY-drag.y)+'px'});});
  page.addEventListener('pointercancel',()=>{if(drag){drag.box.remove();drag=null;}});
  page.addEventListener('pointerup',e=>{
    if(!drag)return;const{x,y,cell,box}=drag;box.remove();drag=null;
    const dx=Math.abs(e.clientX-x),dy=Math.abs(e.clientY-y),P=page.getBoundingClientRect(),z=P.width/page.offsetWidth||1;
    if(cell){
      if(Math.max(dx,dy)<12)return;const t=cell.closest('table');pick(t);lastCell=cell;
      if(cell.colSpan>1||cell.rowSpan>1)return toast('Pisahkan dulu sel gabungan ini');
      splitCell(t,cell,dy>dx?2:1,dy>dx?1:2);return;
    }
    if(dx/z<30||dy/z<12)return;
    const t=document.createElement('table'),cs=getComputedStyle(page),left=Math.max(0,(Math.min(x,e.clientX)-P.left)/z-parseFloat(cs.paddingLeft));
    const w=Math.min(dx/z,bodyW()),ml=Math.min(left,bodyW()-w);
    t.style.cssText=`width:${w}px;table-layout:fixed;margin-left:${ml}px`;
    t.innerHTML=`<tbody><tr style="height:${dy/z}px"><td><br></td></tr></tbody>`;
    const top=Math.min(y,e.clientY),next=[...page.children].find(k=>!k.classList.contains('pgap')&&k.getBoundingClientRect().bottom>top);
    if(next)next.before(t);else page.appendChild(t);
    if(!t.nextElementSibling){const p=document.createElement('p');p.innerHTML='<br>';t.after(p);}
    pick(t);stats();sched();
  });
  /* ===== tab LAYOUT tabel ===== */
  const toggleGrid=()=>{gridShow=!gridShow;store.set('tgrid',gridShow);drawGridlines();$$('[data-a=tgrid]').forEach(b=>b.classList.toggle('on',gridShow));};
  $$('[data-a=tgrid]').forEach(b=>b.classList.toggle('on',gridShow));
  const clearMarks=()=>page.querySelectorAll('.csel').forEach(c=>c.classList.remove('csel'));
  page.addEventListener('pointerdown',clearMarks,true);page.addEventListener('keydown',clearMarks,true);
  /* blok sel dengan seret (mouse) atau tekan-tahan lalu geser (sentuh); ketuk tepi atas/kiri = kolom/baris */
  let blk=null,blkHeld=false;
  const blkRange=(t,a,z)=>{const{pos}=tgrid(t),box=c=>{const p=pos.get(c);return[p.r,p.c,p.r+c.rowSpan,p.c+c.colSpan];},A=box(a),Z=box(z),
      r0=Math.min(A[0],Z[0]),c0=Math.min(A[1],Z[1]),r1=Math.max(A[2],Z[2]),c1=Math.max(A[3],Z[3]);
    clearMarks();allCells(t).forEach(c=>{const q=box(c);if(q[0]<r1&&q[2]>r0&&q[1]<c1&&q[3]>c0)c.classList.add('csel');});getSelection().removeAllRanges();};
  /* sentuh: aktifkan blok sel dan matikan seleksi teks bawaan HP */
  const blkHold=()=>{if(!blk||blk.on)return;clearTimeout(blk.timer);blk.on=true;page.classList.add('blksel');blkRange(blk.t,blk.a,blk.a);navigator.vibrate&&navigator.vibrate(20);};
  const blkEnd=()=>{if(!blk)return;clearTimeout(blk.timer);const k=blk;blk=null;blkHeld=k.on&&k.touch;page.classList.remove('blksel');
    if(k.on){pick(k.t);const g=document.createRange();g.selectNodeContents(k.a);g.collapse(true);lastRange=g;lastCell=k.a;}};
  page.addEventListener('pointerdown',e=>{
    const c=e.target.closest&&e.target.closest('td,th');if(!c||!page.contains(c)||e.defaultPrevented||erasing||drawing||e.button>0||e.target.tagName==='IMG')return;
    const t=c.closest('table'),q=c.getBoundingClientRect(),touch=e.pointerType==='touch'&&touchOn(),m=touch?14:7,{pos}=tgrid(t),p=pos.get(c);
    /* zona tepi maksimal 1/4 sel, supaya sel kecil di layar HP tetap bisa diblok */
    const col=p.r===0&&e.clientY-q.top<Math.min(m,q.height/4),row=!col&&p.c===0&&e.clientX-q.left<Math.min(m,q.width/4);
    if(col||row){e.preventDefault();pick(t);setCaret(c);selectPart(col?'col':'row');getSelection().removeAllRanges();return;}
    if(e.pointerType==='touch'&&!touchOn())return;
    blkHeld=false;blk={t,a:c,x:e.clientX,y:e.clientY,on:false,touch};
    if(touch)blk.timer=setTimeout(blkHold,300); /* harus lebih cepat dari tekan-lama Android (±400 ms) */
  });
  document.addEventListener('pointermove',e=>{
    if(!blk)return;
    if(blk.touch&&!blk.on){if(Math.hypot(e.clientX-blk.x,e.clientY-blk.y)>10){clearTimeout(blk.timer);blk=null;}return;}
    const z=document.elementFromPoint(e.clientX,e.clientY),c=z&&z.closest('td,th');
    if(!c||c.closest('table')!==blk.t||(!blk.on&&c===blk.a))return;
    blk.on=true;e.preventDefault();blkRange(blk.t,blk.a,c);
  });
  document.addEventListener('pointerup',blkEnd);document.addEventListener('pointercancel',blkEnd);
  /* saat memblok, halaman tidak ikut bergulir dan menu bawaan HP tidak muncul */
  page.addEventListener('touchmove',e=>{if(blk&&blk.on)e.preventDefault();},{passive:false});
  page.addEventListener('contextmenu',e=>{if(blk&&(blk.on||blk.touch)){e.preventDefault();blkHold();}});
  page.addEventListener('selectstart',e=>{if(blk&&blk.on)e.preventDefault();});
  page.addEventListener('touchend',e=>{if(blkHeld){blkHeld=false;if(e.cancelable)e.preventDefault();}},{passive:false});
  const setCaret=c=>{const r=document.createRange();r.selectNodeContents(c);r.collapse(true);const g=getSelection();g.removeAllRanges();g.addRange(r);lastRange=r.cloneRange();lastCell=c;};
  const tblNow=()=>selObj&&selObj.tagName==='TABLE'&&page.contains(selObj)?selObj:null;
  const GRID='<path d="M4 9.3h16M4 14.7h16M9.3 4v16M14.7 4v16" stroke="#666"/><rect x="4" y="4" width="16" height="16" fill="none" stroke="#555"/>';
  const hi=(x,y,w,h)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#9dc3e6" stroke="none"/>`;
  const tblIc=(back,front='')=>ICS('<rect x="4" y="4" width="16" height="16" fill="#fff" stroke="none"/>'+back+GRID+front);
  const XR='<path d="M11.5 11.5l10 10M21.5 11.5l-10 10" stroke="#fff" stroke-width="4.5"/><path d="M12 12l9 9M21 12l-9 9" stroke="#c0392b" stroke-width="2.4"/>';
  const MI={
    scell:tblIc(hi(9.3,9.3,5.4,5.4)),scol:tblIc(hi(9.3,4,5.4,16)),srow:tblIc(hi(4,9.3,16,5.4)),stbl:tblIc(hi(4,4,16,16)),
    xcell:tblIc(hi(4,4,5.4,5.4)+hi(9.3,9.3,5.4,5.4),XR),xcol:tblIc(hi(9.3,4,5.4,16),XR),xrow:tblIc(hi(4,9.3,16,5.4),XR),xtbl:tblIc(hi(4,4,16,16),XR),
    fcnt:tblIc('','<path d="M5 12h14M5 12l2.5-2.3M5 12l2.5 2.3M19 12l-2.5-2.3M19 12l-2.5 2.3" stroke="#2b579a" stroke-width="1.8"/>'),
    fwin:tblIc('','<rect x="3" y="2.5" width="18" height="9" fill="#fff" stroke="none"/><text x="12" y="10" font-size="10" font-weight="700" text-anchor="middle" fill="#333" stroke="none">%</text>'),
    ffix:tblIc(hi(9.3,4,5.4,16),'<path d="M9.3 2.5v4M14.7 2.5v4M9.3 4.5h5.4" stroke="#2b579a" stroke-width="1.8"/>')
  };
  const popMenu=(rows,fn)=>openWP(curAnchor,`<div class="bmenu">${rows.map(([k,l,ic])=>`<div class="mi" data-b="${k}"><i>${ic||''}</i><span>${l}</span></div>`).join('')}</div>`,
    e=>{const m=e.target.closest('[data-b]');if(!m)return;closeWP();fn(m.dataset.b);});

  let erasing=false;
  const markErase=()=>{page.classList.toggle('erasing',erasing);$$('[data-a=terase]').forEach(b=>b.classList.toggle('on',erasing));};
  page.addEventListener('click',e=>{
    const c=erasing&&e.target.closest('td,th');if(!c)return;
    const t=c.closest('table'),r=c.getBoundingClientRect(),d={Top:e.clientY-r.top,Bottom:r.bottom-e.clientY,Left:e.clientX-r.left,Right:r.right-e.clientX};
    const side=SIDES.reduce((a,b)=>d[b]<d[a]?b:a);if(d[side]>16)return toast('Ketuk tepat di dekat garis yang mau dihapus');
    const{g,pos}=tgrid(t),nb=nbrs(g,pos,c,side);pick(t);
    if(!nb.length){c.style['border'+side]='none';c.removeAttribute('data-b'+side[0].toLowerCase());done();return;}
    [c,...nb].forEach(x=>x.classList.add('csel'));merge();clearMarks();
  });

  function selectPart(k){
    const t=tblNow(),c=t&&curCell();if(!c)return;clearMarks();
    const{pos}=tgrid(t),p=pos.get(c),all=allCells(t);
    const cells=k==='cell'?[c]:k==='tbl'?all:all.filter(x=>{const q=pos.get(x),a=k==='row'?'r':'c',n=k==='row'?'rowSpan':'colSpan';return q[a]<p[a]+c[n]&&q[a]+x[n]>p[a];});
    setCaret(c);cells.forEach(x=>x.classList.add('csel'));
  }
  /* hapus semua baris / kolom yang terpilih (dari belakang agar indeks tidak bergeser) */
  function delLines(kind){
    const t=tblNow();if(!t||!curCell())return;
    const{g,pos,W}=tgrid(t),row=kind==='row',idx=new Set();
    selCells(t).forEach(c=>{const p=pos.get(c);for(let i=0;i<(row?c.rowSpan:1);i++)idx.add(row?p.r+i:p.c);if(!row)for(let i=1;i<c.colSpan;i++)idx.add(p.c+i);});
    if(idx.size>=(row?tRows(t).length:W))return delTable();
    clearMarks();
    [...idx].sort((a,b)=>b-a).forEach(i=>{const G=tgrid(t),x=row?(G.g[i]||[]).find(Boolean):G.g.map(r=>r[i]).find(Boolean);if(!x)return;setCaret(x);lastRange=getSelection().getRangeAt(0).cloneRange();row?delRow():delCol();});
  }
  /* hapus isi sel lalu geser sel lain (kisi tabel tetap utuh) */
  function shiftCells(dir){
    const t=tblNow();if(!t||!curCell())return;
    if(allCells(t).some(c=>c.rowSpan>1||c.colSpan>1))return toast('Pisahkan sel gabungan dulu');
    const{g,pos}=tgrid(t),sel=new Set(selCells(t));
    const lines=dir==='left'?tRows(t).map(r=>[...r.cells]):g[0].map((_,c)=>g.map(r=>r[c]).filter(Boolean));
    lines.forEach(line=>{if(!line.some(c=>sel.has(c)))return;const keep=line.filter(c=>!sel.has(c)).map(c=>c.innerHTML);line.forEach((c,i)=>c.innerHTML=i<keep.length?keep[i]:'<br>');});
    clearMarks();done();
  }

  const PX=PXCM,cm2=v=>+(v/PX).toFixed(2);
  function propsDlg(){
    const t=tblNow(),c=t&&curCell();if(!c)return;
    const s=t.style,al=s.marginLeft==='auto'?(s.marginRight==='auto'?'c':'r'):'l';
    const v0={tw:cm2(t.offsetWidth),al,ind:cm2(parseFloat(s.marginLeft)||0),wr:t.dataset.free||s.float?'a':'in',
      hp:t.dataset.xs||'n',hr:'margin',hx:cm2(+(t.dataset.tx??parseFloat(s.marginLeft))||0),hy:cm2(parseFloat(s.marginTop)||0),td:cm2(+(t.dataset.td??12)),
      trh:cm2(c.parentElement.offsetHeight),tcw:cm2(c.offsetWidth),va:c.style.verticalAlign||'top'};
    const num=(k,l)=>`<label>${l} <input type="number" step="0.1" min="0" class="${k}" value="${v0[k]}" style="width:80px"></label>`;
    const sel=(k,l,o)=>`<label>${l} <select class="${k}">${o.map(([a,b])=>`<option value="${a}"${a===v0[k]?' selected':''}>${b}</option>`).join('')}</select></label>`;
    const d=dlg('Properti Tabel',`<div><b>Tabel</b>${num('tw','Lebar (cm)')}${sel('al','Perataan',[['l','Kiri'],['c','Tengah'],['r','Kanan']])}${num('ind','Indentasi kiri (cm)')}${sel('wr','Bungkus teks',[['in','Tidak ada'],['a','Sekitar']])}
      <b>Posisi (bila teks di sekitar)</b>${sel('hp','Posisi mendatar',[['n','Sesuai jarak'],['l','Kiri'],['c','Tengah'],['r','Kanan']])}${num('hx','Jarak mendatar (cm)')}${sel('hr','Diukur dari',[['margin','Margin'],['page','Halaman']])}${num('hy','Turun dari paragraf (cm)')}${num('td','Jarak ke teks (cm)')}
      <p style="margin:6px 0"><button type="button" class="up">${XI.up} Naikkan tabel</button> <button type="button" class="dn">${XI.dn} Turunkan tabel</button></p>
      <b>Baris</b>${num('trh','Tinggi (cm)')}<label><input type="checkbox" class="rep"${+t.dataset.rep?' checked':''}> Ulangi sebagai baris judul</label>
      <b>Kolom</b>${num('tcw','Lebar (cm)')}<b>Sel</b>${sel('va','Rata vertikal',[['top','Atas'],['middle','Tengah'],['bottom','Bawah']])}</div>`,()=>{
      const q=k=>d.querySelector('.'+k).value,ch=k=>String(q(k))!==String(v0[k]);
      if(ch('tw'))sels.tw(q('tw'));
      if(q('wr')==='in'){if(v0.wr!=='in')unfloatTable(t);if(ch('al'))sels.algn(q('al'));if(ch('ind'))sels.tind(q('ind'));}
      else if(['wr','hp','hx','hr','hy','td','al','ind'].some(ch)){
        const px=k=>(parseFloat(q(k))||0)*PXCM;t.dataset.td=Math.round(px('td'));
        let h=ch('hp')?q('hp'):ch('al')?q('al'):ch('hx')||ch('ind')?'n':v0.hp;
        const x=h!=='n'?tableX(t,h):ch('ind')?px('ind'):px('hx')-(q('hr')==='page'&&ch('hx')?cfg.m[3]:0);
        if(h==='n')delete t.dataset.xs;else t.dataset.xs=h;placeTable(t,x,px('hy'));}
      if(ch('trh'))sels.trh(q('trh'));if(ch('tcw'))sels.tcw(q('tcw'));
      if(ch('va'))selCells(t).forEach(x=>x.style.verticalAlign=q('va'));
      if(d.querySelector('.rep').checked!==!!+t.dataset.rep)acts.trep();
      done();
    });
    d.querySelector('.dg').classList.add('tetap');d.querySelector('.up').onclick=()=>moveBlock(t,'up');d.querySelector('.dn').onclick=()=>moveBlock(t,'down');
  }
  function marginDlg(){
    const t=tblNow(),c=t&&curCell();if(!c)return;const cs=getComputedStyle(c);
    const f=(k,l,side)=>`<label>${l} (cm) <input type="number" step="0.01" min="0" class="${k}" value="${cm2(parseFloat(cs['padding'+side])||0)}" style="width:80px"></label>`;
    const d=dlgTetap('Margin Sel',f('mt','Atas','Top')+f('mb','Bawah','Bottom')+f('ml','Kiri','Left')+f('mr','Kanan','Right')+'<p style="margin:4px 0;color:#666">Berlaku untuk semua sel di tabel ini.</p>',()=>{
      const v=k=>+(clamp(+d.querySelector('.'+k).value||0,0,5)*PX).toFixed(1);
      allCells(t).forEach(x=>x.style.padding=`${v('mt')}px ${v('mr')}px ${v('mb')}px ${v('ml')}px`);done();});
  }

  /* --- Rumus (hasil ditulis sebagai angka di sel) --- */
  const numOf=el=>{let x=el.innerText.replace(/rp|\s|%/gi,'');if(!/^-?[\d.,]*\d$/.test(x))return null;
    if(/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(x))x=x.replace(/\./g,'').replace(',','.');
    else if(/^-?\d{1,3}(,\d{3})+\.\d+$|^-?\d{1,3}(,\d{3}){2,}$/.test(x))x=x.replace(/,/g,'');
    else x=x.replace(',','.');
    const n=Number(x);return isFinite(n)?n:null;};
  /* fungsi yang sama dengan daftar "Paste function" di Word: [jumlah argumen (-1 = bebas), hitung] */
  const FN={ABS:[1,Math.abs],AND:[2,(a,b)=>+!!(a&&b)],AVERAGE:[-1,(...a)=>a.reduce((x,y)=>x+y,0)/a.length],COUNT:[-1,(...a)=>a.length],
    DEFINED:[1,()=>1],FALSE:[0,()=>0],IF:[3,(a,b,c)=>a?b:c],INT:[1,Math.trunc],MAX:[-1,(...a)=>Math.max(...a)],MIN:[-1,(...a)=>Math.min(...a)],
    MOD:[2,(a,b)=>a%b],NOT:[1,a=>+!a],OR:[2,(a,b)=>+!!(a||b)],PRODUCT:[-1,(...a)=>a.reduce((x,y)=>x*y,1)],
    ROUND:[2,(a,b)=>{const m=10**b;return Math.sign(a)*Math.round(Math.abs(a)*m+1e-9)/m;}],SIGN:[1,Math.sign],SUM:[-1,(...a)=>a.reduce((x,y)=>x+y,0)],TRUE:[0,()=>1]};
  const DIRS={ABOVE:[-1,0],BELOW:[1,0],LEFT:[0,-1],RIGHT:[0,1]};
  function operands(t,c,arg){
    const{g,pos}=tgrid(t),p=pos.get(c),step=DIRS[arg];
    if(step){const out=[],seen=new Set([c]);
      for(let r=p.r+step[0],k=p.c+step[1];g[r]&&g[r][k];r+=step[0],k+=step[1]){const x=g[r][k];if(seen.has(x))continue;seen.add(x);const n=numOf(x);
        if(n===null){if(out.length)break;}else out.push(n);}
      return out;}
    const m=/^([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(arg);if(!m)return[];
    const c0=m[1].charCodeAt(0)-65,r0=m[2]-1,c1=m[3]?m[3].charCodeAt(0)-65:c0,r1=m[4]?m[4]-1:r0,set=new Set();
    for(let r=Math.min(r0,r1);r<=Math.max(r0,r1);r++)for(let k=Math.min(c0,c1);k<=Math.max(c0,c1);k++){const x=g[r]&&g[r][k];if(x&&x!==c)set.add(x);}
    return[...set].map(numOf).filter(n=>n!==null);
  }
  /* "=SUM(ABOVE)*11%", "=IF(A1>=75;1;0)", "=(B2+C2)/2". Koma di antara angka = desimal; pemisah argumen ; atau , */
  function calc(t,c,src){
    const bad=()=>{throw new Error('Rumus tidak dikenali');};
    const re=/\s*(\d{1,3}(?:\.\d{3})+(?:,\d+)?(?!\d)|\d+(?:[.,]\d+)?|[A-Z]+\d*|<=|>=|<>|[-+*\/^%=<>():;,])/y;
    const q=src.trim().replace(/^=/,'').toUpperCase().trim(),tk=[];let i=0;
    while(re.lastIndex<q.length){const m=re.exec(q);if(!m)bad();tk.push(m[1]);}
    const peek=()=>tk[i],eat=x=>tk[i]===x&&(i++,true),want=x=>{if(!eat(x))bad();};
    const isRef=x=>/^[A-Z]\d+$/.test(x||'');
    const bin=(next,ops)=>()=>{let v=next();while(Object.hasOwn(ops,peek())){const f=ops[tk[i++]];v=f(v,next());}return v;};
    const primary=()=>{
      const x=tk[i++];if(x===undefined)bad();
      if(x==='('){const v=expr();want(')');return v;}
      if(/^\d/.test(x))return +(/^\d{1,3}(\.\d{3})+(,|$)/.test(x)?x.replace(/\./g,''):x).replace(',','.');
      if(isRef(x))return operands(t,c,x)[0]||0;
      if(!Object.hasOwn(FN,x))bad();
      const[n,f]=FN[x],args=[];
      if(eat('(')){if(!eat(')')){do args.push(...arg(n<0));while(eat(';')||eat(','));want(')');}}else if(n)bad();
      if(n>=0&&args.length!==n)throw new Error(`${x} memerlukan ${n} argumen`);
      if(n<0&&!args.length&&x!=='SUM'&&x!=='COUNT')throw new Error('Tidak ada angka untuk dihitung');
      return f(...args);
    };
    /* di dalam fungsi berargumen bebas, ABOVE/LEFT/… dan rentang A1:B3 menjadi daftar angka */
    const arg=list=>{
      const x=peek();
      if(list&&Object.hasOwn(DIRS,x)){i++;return operands(t,c,x);}
      if(list&&isRef(x)){
        if(tk[i+1]===':'){const y=tk[i+2];if(!isRef(y))bad();i+=3;return operands(t,c,x+':'+y);}
        if([';',',',')'].includes(tk[i+1])){i++;return operands(t,c,x);}
      }
      return[expr()];
    };
    const unary=()=>eat('-')?-unary():eat('+')?unary():power();
    const post=()=>{let v=primary();while(eat('%'))v/=100;return v;};
    const power=bin(post,{'^':(a,b)=>a**b});
    const term=bin(unary,{'*':(a,b)=>a*b,'/':(a,b)=>a/b});
    const sum=bin(term,{'+':(a,b)=>a+b,'-':(a,b)=>a-b});
    const expr=bin(sum,{'=':(a,b)=>+(a===b),'<>':(a,b)=>+(a!==b),'<':(a,b)=>+(a<b),'>':(a,b)=>+(a>b),'<=':(a,b)=>+(a<=b),'>=':(a,b)=>+(a>=b)});
    const v=expr();if(i<tk.length)bad();
    if(!isFinite(v))throw new Error('Hasil tidak terhingga (pembagian dengan nol?)');
    return v;
  }
  /* format angka bergaya Word dengan pemisah Indonesia: #.##0,00 ; bagian kedua untuk angka negatif */
  const NUMF=['#.##0','#.##0,00','0','0%','0,00','0,00%','Rp#.##0,00;(Rp#.##0,00)'];
  function fmtNum(n,f){
    const id=(v,min,max)=>v.toLocaleString('id-ID',{minimumFractionDigits:min,maximumFractionDigits:max,useGrouping:!f||/[#0]\.[#0]/.test(f)});
    if(!f)return id(n,0,4);
    const part=f.split(';'),neg=n<0&&part[1],m=/[#0][#0.]*(,[#0]+)?/.exec(neg?part[1]:part[0]);
    if(!m)return null;
    const dec=m[1]?m[1].length-1:0,min=m[1]?(m[1].match(/0/g)||[]).length:0;
    const num=id(Math.abs(n),min,dec),sign=n<0&&!neg&&/[1-9]/.test(num)?'-':'';
    return sign+m.input.slice(0,m.index)+num+m.input.slice(m.index+m[0].length);
  }
  function formulaDlg(){
    const t=tblNow(),c=t&&curCell();if(!c)return;
    const def=operands(t,c,'ABOVE').length?'=SUM(ABOVE)':operands(t,c,'LEFT').length?'=SUM(LEFT)':'=';
    const opt=a=>'<option value="" hidden></option>'+a.map(x=>`<option>${x}</option>`).join('');
    const d=document.createElement('div');d.className='ov';
    d.innerHTML=`<div class="fdg tetap" role="dialog" aria-modal="true" aria-label="Rumus">
      <div class="fhd"><span>Rumus</span><button type="button" class="hp" aria-label="Bantuan">?</button><button type="button" class="x" aria-label="Tutup">✕</button></div>
      <div class="fbd">
        <p class="fhelp" hidden>Tulis rumus yang diawali =, misalnya =SUM(ABOVE), =AVERAGE(LEFT), =A1*B1 atau =IF(A1&gt;=75;1;0). Kolom sel dinamai A, B, C… dan baris 1, 2, 3…</p>
        <label class="fw"><span><u>R</u>umus:</span><input type="text" class="fx" autocomplete="off" autocapitalize="characters" spellcheck="false" accesskey="r"></label>
        <label class="fw"><span><u>F</u>ormat angka:</span><span class="fcb"><input type="text" class="nf" autocomplete="off" spellcheck="false" accesskey="f"><button type="button" class="nfb" aria-label="Pilih format angka"></button><span class="nfl" role="listbox" hidden>${NUMF.map(x=>`<span role="option">${x}</span>`).join('')}</span></span></label>
        <label><span><u>T</u>empel fungsi:</span><select class="fn" accesskey="t">${opt(Object.keys(FN))}</select></label>
        <label class="off"><span>Tempel <u>m</u>arkah:</span><select disabled></select></label>
      </div><div class="fbt"><button type="button" class="ok">OK</button><button type="button" class="no">Batal</button></div></div>`;
    $('.wd').appendChild(d);
    const q=k=>d.querySelector(k),fx=q('.fx'),nf=q('.nf'),ok=q('.ok');
    const sync=()=>{ok.disabled=!fx.value.replace(/[=\s]/g,'');};
    const close=()=>d.remove();
    fx.value=def;sync();fx.oninput=sync;
    q('.x').onclick=q('.no').onclick=close;
    q('.hp').onclick=()=>{q('.fhelp').hidden=!q('.fhelp').hidden;};
    const list=q('.nfl'),btn=q('.nfb'),items=[...list.children];let cur=0;
    const mark=(i,scroll)=>{cur=clamp(i,0,items.length-1);items.forEach((o,k)=>o.setAttribute('aria-selected',k===cur));if(scroll)items[cur].scrollIntoView({block:'nearest'});};
    const show=v=>{list.hidden=!v;btn.classList.toggle('on',v);if(v){mark(Math.max(0,NUMF.indexOf(nf.value)),true);list.scrollIntoView({block:'nearest'});}};
    const choose=i=>{nf.value=NUMF[i];show(false);};
    btn.onclick=e=>{e.preventDefault();show(list.hidden);};
    list.onclick=e=>{e.preventDefault();const i=items.indexOf(e.target);if(i>=0)choose(i);};
    list.onpointerover=e=>{const i=items.indexOf(e.target);if(i>=0)mark(i);};
    d.addEventListener('pointerdown',e=>{if(!e.target.closest('.fcb'))show(false);});
    d.addEventListener('focusin',e=>{if(!e.target.closest('.fcb'))show(false);});
    nf.parentElement.addEventListener('keydown',e=>{
      const open=!list.hidden;
      if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();if(open)mark(cur+(e.key==='ArrowDown'?1:-1),true);else show(true);}
      else if(open&&(e.key==='Enter'||e.key==='Escape')){e.preventDefault();e.stopPropagation();e.key==='Enter'?choose(cur):show(false);}
    });
    q('.fn').onchange=e=>{
      const name=e.target.value;e.target.value='';
      if(!fx.value.trim())fx.value='=';
      const a=fx.selectionStart||fx.value.length,z=Math.max(a,fx.selectionEnd),call=name+(FN[name][0]?'()':'');
      fx.value=fx.value.slice(0,a)+call+fx.value.slice(z);sync();
      fx.focus();const at=a+call.length-(FN[name][0]?1:0);fx.setSelectionRange(at,at);
    };
    ok.onclick=()=>{
      let out;
      try{out=fmtNum(calc(t,c,fx.value),nf.value.trim());}catch(e){return toast(e.message);}
      if(out===null)return toast('Format angka tidak dikenali');
      const p=c.querySelector('p');(p&&c.children.length===1?p:c).textContent=out;close();done();pdirty();
    };
    d.addEventListener('keydown',e=>{
      if(e.key==='Escape')close();
      else if(e.key==='Enter'&&e.target.tagName==='INPUT'){e.preventDefault();ok.click();}
    });
    fx.focus();fx.setSelectionRange(fx.value.length,fx.value.length);
  }

  Object.assign(acts,{
    tselm(){popMenu([['cell','Pilih Se<u>l</u>',MI.scell],['col','Pilih <u>K</u>olom',MI.scol],['row','Pilih <u>B</u>aris',MI.srow],['tbl','Pilih <u>T</u>abel',MI.stbl]],selectPart);},
    tgrid:toggleGrid,tprops:propsDlg,tmargin:marginDlg,tformula:formulaDlg,
    tdraw(){setDrawing(!drawing);},
    terase(){const v=!erasing;if(v&&drawing)setDrawing(false);erasing=v;if(v){setPainter(false);sampling=false;}markErase();toast(v?'Ketuk garis untuk menghapusnya. Tekan Penghapus lagi untuk selesai':'Penghapus mati');},
    tdelm(){popMenu([['cells','Hapus Se<u>l</u>…',MI.xcell],['col','Hapus <u>K</u>olom',MI.xcol],['row','Hapus <u>B</u>aris',MI.xrow],['tbl','Hapus <u>T</u>abel',MI.xtbl]],k=>{
      if(k==='tbl')return delTable();if(k!=='cells')return delLines(k);
      const d=dlgTetap('Hapus Sel','<label>Pilihan <select class="dm"><option value="left">Geser sel ke kiri</option><option value="up">Geser sel ke atas</option><option value="row">Hapus seluruh baris</option><option value="col">Hapus seluruh kolom</option></select></label>',()=>{
        const m=d.querySelector('.dm').value;m==='row'||m==='col'?delLines(m):shiftCells(m);});});},
    tfitm(){popMenu([['cnt','Sesuaikan <u>I</u>si',MI.fcnt],['win','Sesuaikan <u>J</u>endela',MI.fwin],['fix','Lebar Kolom <u>T</u>etap',MI.ffix]],v=>sels.tfit(v));},
    tal9(v){const t=tblNow();if(!t)return;setCellAlign(t,v);done();ctxFill();}
  });

  /* ===== Format gambar: perubahan piksel dipanggang ke src agar ikut tersimpan ke .docx ===== */
  const picNow=()=>selObj&&selObj.tagName==='IMG'?selObj:need()&&null;
  const picDone=()=>{done();pdirty();};
  const loadImg=u=>new Promise((ok,no)=>{const i=new Image();i.onload=()=>ok(i);i.onerror=no;i.src=u;});
  /* galeri ala Microsoft Word; nilai disimpan di data-sh2 (tajam), bc, sat, tone, rc, art */
  const SHARP=[-2,-1,0,1,2],LV=[-40,-20,0,20,40],SAT=[0,.33,.66,1,2,3,4],TONE=[-30,-20,-10,0,10,20,30];
  const tint=h=>`grayscale(1) sepia(1) hue-rotate(${h}deg) saturate(2)`;
  const HUE=[175,-20,null,15,185,60],RC=['','grayscale(1)','grayscale(1) sepia(.25)','grayscale(1) brightness(1.7) opacity(.5)','bw25','bw50','bw75',
    'grayscale(1) brightness(.55)',...HUE.map(h=>(h===null?'grayscale(1)':tint(h))+' brightness(.6)'),
    'grayscale(1) brightness(1.4) contrast(.7)',...HUE.map(h=>(h===null?'grayscale(1)':tint(h))+' brightness(1.35) contrast(.8)')];
  const ART=[['','Tanpa efek'],['blur(1px)','Lembut'],['grayscale(1) contrast(2.5)','Sketsa arang'],['grayscale(1) brightness(1.5) contrast(2)','Sketsa pensil'],['blur(3px)','Buram'],['blur(7px)','Sangat buram'],['px','Mosaik'],['invert(1)','Negatif'],['contrast(2) saturate(2)','Poster'],['brightness(1.2) saturate(.6) blur(1px)','Pastel'],['edge','Tepi bercahaya']];
  const look=d=>{const[b,c]=(d.bc||'0,0').split(',').map(Number),t=+d.tone||0,r=RC[d.rc|0],a=ART[d.art|0][0];
    return [b?`brightness(${1+b/100})`:'',c?`contrast(${1+c/100})`:'',d.sat!==undefined&&d.sat!=='1'?`saturate(${d.sat})`:'',
      t>0?`sepia(${t/100})`:t<0?`hue-rotate(${t/3}deg) saturate(.95)`:'',r.startsWith('bw')?'':r,+d.sh2<0?`blur(${-d.sh2}px)`:'',a==='px'||a==='edge'?'':a].filter(Boolean).join(' ');};
  const needsPix=d=>+d.sh2>0||(RC[d.rc|0]||'').startsWith('bw')||['px','edge'].includes(ART[d.art|0][0]);
  function pixFx(x,c,d){
    const W=c.width,H=c.height,a=ART[d.art|0][0],r=RC[d.rc|0]||'';
    if(a==='px'){const t=document.createElement('canvas');t.width=Math.max(1,W/12|0);t.height=Math.max(1,H/12|0);t.getContext('2d').drawImage(c,0,0,t.width,t.height);
      x.filter='none';x.imageSmoothingEnabled=false;x.clearRect(0,0,W,H);x.drawImage(t,0,0,W,H);}
    const k=+d.sh2>0?d.sh2*.5:0,bw=r.startsWith('bw')?+r.slice(2)*2.55:null;
    if(!k&&bw===null&&a!=='edge')return;
    const im=x.getImageData(0,0,W,H),p=im.data,q=p.slice();
    for(let n=0;n<p.length;n+=4){
      const up=n>=W*4?n-W*4:n,dn=n<p.length-W*4?n+W*4:n,l=n%(W*4)?n-4:n,rt=(n+4)%(W*4)?n+4:n;
      for(let j=0;j<3;j++){const m=4*q[n+j]-q[up+j]-q[dn+j]-q[l+j]-q[rt+j];
        if(a==='edge')p[n+j]=Math.abs(m)*3;else if(k)p[n+j]=q[n+j]+k*m;}
      if(bw!==null)p[n]=p[n+1]=p[n+2]=.3*p[n]+.59*p[n+1]+.11*p[n+2]>bw?255:0;
    }
    x.putImageData(im,0,0);
  }
  function gallery(groups){
    const o=picNow();if(!o)return;const src=o.dataset.base||o.dataset.org||o.getAttribute('src');
    openWP(curAnchor,`<div style="max-height:60vh;overflow:auto;max-width:92vw;padding:6px">${groups.map(([title,cols,items])=>
      `<div style="background:#f0f0f0;font-weight:700;padding:5px 8px;margin:0 -6px 5px">${title}</div><div style="display:grid;grid-template-columns:repeat(${cols},48px);gap:5px">${items.map(([set,css,tip])=>
      `<button type="button" title="${tip}" aria-label="${tip}" data-g="${encodeURIComponent(JSON.stringify(set))}" style="padding:2px;height:60px;border:2px solid ${Object.keys(set).every(k=>(o.dataset[k]||({bc:'0,0',sat:'1'}[k]||'0'))===String(set[k]))?'#2b579a':'transparent'};background:none"><img src="${src}" alt="" style="width:100%;height:100%;object-fit:cover;filter:${css||'none'}"></button>`).join('')}</div>`).join('')}</div>`,
      e=>{const m=e.target.closest('[data-g]');if(!m)return;closeWP();Object.assign(o.dataset,JSON.parse(decodeURIComponent(m.dataset.g)));picRender(o);});
  }
  /* gambar ulang dari data-base; edit(ctx,canvas) mengubah dasar itu sendiri */
  async function picRender(o,edit){
    try{
      if(!o.dataset.org)o.dataset.org=o.getAttribute('src');
      let base=o.dataset.base||o.dataset.org;
      const draw=async(u,f,fn)=>{const i=await loadImg(u),c=document.createElement('canvas');c.width=i.naturalWidth;c.height=i.naturalHeight;const x=c.getContext('2d');
        x.filter=f||'none';x.drawImage(i,0,0);if(fn)fn(x,c);return c;};
      if(edit){const c=await draw(base,'',edit);base=o.dataset.base=c.toDataURL('image/png');delete o.dataset.bgsrc;delete o.dataset.bgm;}
      const d=o.dataset,flt=look(d),pix=needsPix(d),deep=d.bv||d.se||/^in/.test(d.sh||'');
      o.src=d.cs||flt||pix||deep?(await draw(base,flt,(x,c)=>{if(pix)pixFx(x,c,d);if(d.cs)maskShape(x,c,d.cs);if(deep)edgeFx(x,c,d,c.width/(o.offsetWidth||c.width));})).toDataURL('image/png'):base;
      await o.decode().catch(()=>{});picDone();
    }catch{toast('Gambar ini tidak bisa diolah');}
  }
  /* Kompres Gambar ala Word: resolusi target (ppi) dihitung dari ukuran tampil (96 px = 1 inci).
     Hasil hanya dipakai bila lebih kecil, jadi berkas tidak pernah membengkak. */
  async function zipUrl(url,o){
    const i=await loadImg(url),c=document.createElement('canvas');
    /* o = {w,h,ppi}; tanpa o ukuran piksel tetap */
    const k=o?Math.min(1,Math.max(o.w*o.ppi/96/i.naturalWidth,o.h*o.ppi/96/i.naturalHeight)):1;
    c.width=Math.max(1,Math.round(i.naturalWidth*k));c.height=Math.max(1,Math.round(i.naturalHeight*k));
    const x=c.getContext('2d');x.imageSmoothingQuality='high';x.drawImage(i,0,0,c.width,c.height);
    let out=c.toDataURL('image/png');
    const px=x.getImageData(0,0,c.width,c.height).data;let solid=true;
    for(let n=3;n<px.length;n+=4)if(px[n]<255){solid=false;break;}
    if(solid){const j=c.toDataURL('image/jpeg',.85);
      /* sumber PNG (tangkapan layar, teks) baru dijadikan JPEG bila jauh lebih kecil */
      if(j.length<out.length*(/^data:image\/jpe?g/i.test(url)?1:.5))out=j;}
    return out.length<url.length?out:url;
  }
  async function zipPic(o,ppi,buang){
    const d=o.dataset,src=o.getAttribute('src')||'';
    if(!/^data:image\/(png|jpe?g|bmp|webp);/i.test(src))return;
    await o.decode().catch(()=>{});
    const cs=getComputedStyle(o),w=parseFloat(cs.width),h=parseFloat(cs.height);if(!w||!h)return;
    const raw=d.base||d.org||src,clean=await zipUrl(raw,{w,h,ppi});
    if(clean===raw&&!buang)return;
    /* kunci ukuran tampil agar gambar tidak ikut mengecil di halaman */
    if(!o.style.width&&!o.getAttribute('width'))o.style.width=cs.width;
    if(buang){d.org=clean;delete d.base;delete d.bgsrc;delete d.bgm;}
    else{if(!d.org)d.org=src;d.base=clean;}
    await picRender(o);
    const now=o.getAttribute('src');
    if(now!==clean){o.src=await zipUrl(now);await o.decode().catch(()=>{});}
  }
  function zipDlg(o){
    const opt=(v,t,on)=>`<label><input type="radio" name="zppi" value="${v}"${on?' checked':''}><span>${t}</span></label>`;
    const d=dlg('Kompres Gambar',`<div class="zh">Opsi kompresi:</div>
      <label><input type="checkbox" class="zone" checked><span><u>T</u>erapkan hanya ke gambar ini</span></label>
      <label><input type="checkbox" class="zdel" checked><span><u>H</u>apus area gambar yang dipangkas</span></label>
      <div class="zh">Output target:</div>
      ${opt(220,'<u>C</u>etak (220 ppi): kualitas sangat baik di sebagian besar printer dan layar')}
      ${opt(150,'<u>L</u>ayar (150 ppi): bagus untuk halaman Web dan proyektor')}
      ${opt(96,'<u>E</u>mail (96 ppi): meminimalkan ukuran dokumen untuk dibagikan')}
      ${opt(220,'<u>G</u>unakan resolusi dokumen',1)}`,()=>{
        const ppi=+d.querySelector('[name=zppi]:checked').value,buang=d.querySelector('.zdel').checked;
        const list=d.querySelector('.zone').checked?[o]:[...page.querySelectorAll('img:not([data-shape]):not([data-chart])')];
        (async()=>{
          const size=()=>list.reduce((n,i)=>n+(i.getAttribute('src')||'').length*.75,0),fmt=n=>n<1048576?Math.ceil(n/1024)+' KB':(n/1048576).toFixed(1).replace('.',',')+' MB';
          const before=size();let gagal=0;
          for(const i of list)try{await zipPic(i,ppi,buang);}catch{gagal++;}
          picDone();
          const after=size();
          toast(gagal?`${gagal} gambar tidak bisa dikompres`:after<before?`Gambar dikompres: ${fmt(before)} → ${fmt(after)}`:'Ukuran gambar sudah optimal');
        })();
      });
    d.querySelector('.dg').classList.add('zipdg');
  }
  /* bayangan dari bingkai di luar kanvas jatuh ke tepi dalam gambar */
  function edgeFx(x,c,d,k){
    const W=c.width,H=c.height,far=W+H;
    const inner=(dx,dy,blur,color,op)=>{x.save();x.filter='none';x.globalCompositeOperation=op||'source-atop';x.shadowColor=color;x.shadowBlur=blur*k;x.shadowOffsetX=dx*k+far*2;x.shadowOffsetY=dy*k;
      x.beginPath();x.rect(-far*3,-far,far*1.5+W,H+far*2);x.rect(-far*2,0,W,H);x.fill('evenodd');x.restore();};
    if(d.bv){const[,bl,ht]=BEV[d.bv],n=ht*1.2;inner(n,n,bl,'rgba(255,255,255,.85)');inner(-n,-n,bl,'rgba(0,0,0,.55)');}
    if(/^in/.test(d.sh||'')&&SHAD[d.sh]){const[,a,b]=SHAD[d.sh];inner(a,b,a||b?6:12,'rgba(0,0,0,.65)');}
    if(d.se){inner(0,0,+d.se*2,'#000','destination-out');inner(0,0,+d.se,'#000','destination-out');}
  }
  /* Tata Letak Gambar: tiap huruf = satu sel tabel. P gambar persegi, O bulat, H segi enam,
     T teks berlatar, t teks polos, . kosong. Huruf teks yang sama berurutan digabung. */
  const PLY=[['Daftar Aksen Gambar','TTO/TTO/TTO'],['Aksen Melingkar','O.t/OOt/O.t'],['Blok Gambar Berjudul','PP/Tt/PP/Tt'],['Gambar Bertumpuk','PP./.PP/.tt'],['Kisi Gambar Utama','PPP/PPO/TTT'],
    ['Blok Keterangan Berbingkai','P.P/T.t/.P./.T.'],['Keterangan Menumpuk','P./.T/P./.t'],['Daftar Keterangan Gambar','PP/Tt/P./T.'],['Gambar Berkeping','P.P/tP./..t'],['Keterangan Bergelombang','PP/.T/PP/.t'],
    ['Keterangan Gelembung','PT.P/.t..'],['Kisi Gambar','PP/PP/tT'],['Gambar Berselang','.P/PP/T.'],['Daftar Pita Gambar','PTT/Ptt/PTT'],['Blok Berselang','PTT/ttP/PTT'],
    ['Proses Aksen Naik','..O/.OT/OT.'],['Lingkaran Zig-zag','Ot./.TO/Ot.'],['Daftar Kolom Gambar','PPP/TtT/...'],['Tabel Gambar','TTT/PPP/ttt'],['Fokus Gambar','T../.PP/.PP'],
    ['Kluster Segi Enam','.HT/HTH/TH.'],['Jaringan Gelembung','.tO/OOt/.Ot'],['Hierarki Lingkaran','..O../.O.O./O.O.O/t.T.t'],['Blok Wadah','TTT/PPP/TtT'],['Proses Berkesinambungan','OOO/TtT/ttt'],
    ['Daftar Gambar Mendatar','PTTT/PTTT/PTTT'],['Daftar Lingkaran Mendatar','OTTT/OTTT/OTTT'],['Lingkaran Berlabel','O.O/T.t/.O./.T.'],['Daftar Kartu Tegak','PPP/TtT/TtT'],['Proses Gambar','P.P.P/TtTtT']];
  const lyThumb=sp=>{const R=sp.split('/'),W=Math.max(...R.map(r=>r.length)),cw=40/W,ch=40/R.length,u=Math.min(cw,ch)-2;
    return `<svg viewBox="0 0 40 40" width="40" height="40" fill="#fff" stroke="#777">${R.map((r,y)=>(r.match(/T+|t+|./g)||[]).reduce((q,m)=>{const x=q.x,cx=x*cw+cw/2,cy=y*ch+ch/2,k=m[0];
      q.x+=m.length;
      if(k==='P')q.h+=`<rect x="${cx-u/2}" y="${cy-u/2}" width="${u}" height="${u}"/>`;
      else if(k==='O')q.h+=`<circle cx="${cx}" cy="${cy}" r="${u/2}"/>`;
      else if(k==='H')q.h+=`<path d="M${cx-u/2} ${cy}l${u/4} ${-u*.43}h${u/2}l${u/4} ${u*.43}l${-u/4} ${u*.43}h${-u/2}z"/>`;
      else if(k!=='.')q.h+=`<rect x="${x*cw+1}" y="${cy-Math.min(ch,9)/3}" width="${m.length*cw-2}" height="${Math.min(ch,9)/1.5}" fill="${k==='T'?'#ccc':'#fff'}"/>`;
      return q;},{x:0,h:''}).h).join('')}</svg>`;};
  /* potong tengah jadi persegi lalu beri bentuk; hasilnya PNG sehingga ikut tersimpan */
  async function shapePic(src,k){
    const c=document.createElement('canvas'),x=c.getContext('2d');let i=null,S=240;
    if(src){i=await loadImg(src);S=Math.min(i.naturalWidth,i.naturalHeight);}
    c.width=c.height=S;x.beginPath();
    if(k==='O')x.arc(S/2,S/2,S/2,0,7);
    else if(k==='H')[[0,.5],[.25,.07],[.75,.07],[1,.5],[.75,.93],[.25,.93]].forEach(([a,b],n)=>x[n?'lineTo':'moveTo'](a*S,b*S));
    else x.rect(0,0,S,S);
    x.clip();
    if(i)x.drawImage(i,(i.naturalWidth-S)/2,(i.naturalHeight-S)/2,S,S,0,0,S,S);
    else{x.fillStyle='#d9e2f3';x.fillRect(0,0,S,S);x.fillStyle='#8ea9db';x.beginPath();x.moveTo(S*.15,S*.75);x.lineTo(S*.4,S*.42);x.lineTo(S*.55,S*.6);x.lineTo(S*.68,S*.48);x.lineTo(S*.85,S*.75);x.fill();}
    return c.toDataURL('image/png');
  }
  async function applyLayout(o,sp){
    try{
      const R=sp.split('/'),W=Math.max(...R.map(r=>r.length)),size=Math.floor(Math.min(130,bodyW()/W-10));
      let first=true,html='';
      for(const r of R){html+='<tr>';
        for(const m of r.match(/T+|t+|./g)){const k=m[0],span=m.length>1?` colspan="${m.length}"`:'';
          let body='<br>',bg='';
          if('POH'.includes(k)){const u=await shapePic(first?o.getAttribute('src'):'',k);first=false;body=`<img src="${u}" style="width:${size}px;height:${size}px">`;}
          else if(k!=='.'){body='[Teks]';if(k==='T')bg='background-color:#d9e2f3;';}
          html+=`<td${span} style="border:none;text-align:center;vertical-align:middle;${bg}">${body}</td>`;}
        html+='</tr>';}
      const t=document.createElement('table');t.style.cssText='width:100%;table-layout:fixed';t.innerHTML=`<tbody>${html}</tbody>`;
      const h=o.closest('p,div,li,h1,h2,h3');
      if(!h||h===page||!page.contains(h))o.replaceWith(t);else{h.after(t);o.remove();if(!h.textContent.trim()&&!h.querySelector('img,table'))h.remove();}
      if(!t.nextElementSibling){const q=document.createElement('p');q.innerHTML='<br>';t.after(q);}
      pick(null);stats();pdirty();
    }catch{toast('Tata letak tidak bisa diterapkan');}
  }
  /* potong tengah ke rasio w:h; fit=true menambah ruang kosong, bukan memotong */
  const toRatio=(o,r,fit)=>picRender(o,(x,c)=>{const t=document.createElement('canvas');t.width=c.width;t.height=c.height;t.getContext('2d').drawImage(c,0,0);
    const wide=t.width/t.height>r,keepW=wide===!!fit,W=keepW?t.width:Math.round(t.height*r),H=keepW?Math.round(t.width/r):t.height;
    c.width=W;c.height=H;x.drawImage(t,(W-t.width)/2,(H-t.height)/2);});
  /* bentuk diambil dari pustaka Sisipkan > Bentuk (SHP, kotak 100x100) */
  function maskShape(x,c,k){
    if(!SHP[k])return;const path=new Path2D();path.addPath(new Path2D(SHP[k]),new DOMMatrix().scale(c.width/100,c.height/100));
    x.save();x.filter='none';x.globalCompositeOperation='destination-in';x.fill(path,'evenodd');x.restore();
  }
  function shapeGallery(o){
    openWP(curAnchor,`<div style="max-height:60vh;overflow:auto;width:300px;max-width:92vw;padding:6px">${SCAT.map(([n,keys])=>[n,keys.filter(k=>!OPEN.includes(k))]).filter(c=>c[1].length).map(([n,keys])=>
      `<div style="background:#f0f0f0;font-weight:700;padding:5px 8px;margin:0 -6px 4px">${n}</div><div style="display:flex;flex-wrap:wrap;gap:3px">${keys.map(k=>
      `<button type="button" data-cs="${k}" title="${k}" aria-label="${k}" style="width:26px;height:26px;padding:3px;background:none;border:1px solid ${o.dataset.cs===k?'#2b579a':'transparent'}"><svg width="18" height="18" viewBox="-4 -4 108 108" fill="none" stroke="currentColor" stroke-width="7"><path d="${SHP[k]}"/></svg></button>`).join('')}</div>`).join('')}</div>`,
      e=>{const m=e.target.closest('[data-cs]');if(!m)return;closeWP();o.dataset.cs=m.dataset.cs;picRender(o);});
  }
  const CRI={crop:ICS('<path d="M7 2v15h15M2 7h15v15" stroke-width="2.4"/>'),
    shape:ICS('<path d="M9 3l7 7-7 7-7-7z" fill="#fff" stroke="#2b579a"/><circle cx="15.5" cy="15.5" r="6"/>'),
    ratio:'',
    fill:PICI(''),
    fit:ICS('<rect x="3" y="3" width="18" height="18" stroke-dasharray="3 2"/><rect x="6" y="7" width="12" height="10" fill="#cfe2f3" stroke="#555"/><path d="M7 16l3-5 3 4 2-2 2 3z" fill="#6aa58a" stroke="none"/>')};
  const RATIOS=[['Persegi',['1:1']],['Potret',['2:3','3:4','3:5','4:5']],['Lanskap',['3:2','4:3','5:3','5:4','16:9','16:10']]];
  function ratioMenu(o){
    openWP(curAnchor,`<div class="bmenu" style="max-height:60vh;overflow:auto">${RATIOS.map(([n,l])=>`<div style="font-weight:700;padding:6px 10px;background:#f0f0f0">${n}</div>${l.map(v=>`<div class="mi" data-r="${v}"><i></i><span>${v}</span></div>`).join('')}`).join('')}</div>`,
      e=>{const m=e.target.closest('[data-r]');if(!m)return;closeWP();const[w,h]=m.dataset.r.split(':');if(cropEnd)cropEnd(false);cropStart(o,w/h);});
  }
  /* mode pangkas ala Word: tarik pegangan hitam; ketuk di luar / Enter = terapkan, Esc = batal */
  let cropEnd=null;
  function cropStart(o,ratio){
    if(cropEnd)return cropEnd(true);
    const el=(css,p)=>{const d=document.createElement('div');d.style.cssText=css;p.appendChild(d);return d;};
    const ov=el('position:fixed;z-index:9999;touch-action:none',document.body),clip=el('position:absolute;inset:0;overflow:hidden',ov);
    const shade=el('position:absolute;box-shadow:0 0 0 9999px rgba(40,40,40,.7);cursor:move',clip),box=el('position:absolute;pointer-events:none',ov);
    let l=0,t=0,r=1,b=1;
    /* rasio dipilih: bingkai awal terbesar dengan rasio itu, di tengah gambar */
    if(ratio){const q=o.offsetWidth/o.offsetHeight;if(q>ratio){l=(1-ratio/q)/2;r=1-l;}else{t=(1-q/ratio)/2;b=1-t;}}
    const draw=()=>{for(const e of [shade,box])Object.assign(e.style,{left:l*100+'%',top:t*100+'%',width:(r-l)*100+'%',height:(b-t)*100+'%'});};
    const place=()=>{const q=o.getBoundingClientRect();Object.assign(ov.style,{left:q.left+'px',top:q.top+'px',width:q.width+'px',height:q.height+'px'});};
    const drag=(node,h)=>node.addEventListener('pointerdown',e=>{e.preventDefault();e.stopPropagation();node.setPointerCapture(e.pointerId);
      const q=ov.getBoundingClientRect(),x0=e.clientX,y0=e.clientY,s=[l,t,r,b],cl=(v,a,z)=>Math.min(z,Math.max(a,v));
      node.onpointermove=ev=>{const dx=(ev.clientX-x0)/q.width,dy=(ev.clientY-y0)/q.height;
        if(!h){const mx=cl(dx,-s[0],1-s[2]),my=cl(dy,-s[1],1-s[3]);l=s[0]+mx;r=s[2]+mx;t=s[1]+my;b=s[3]+my;}
        else{if(h.includes('w'))l=cl(s[0]+dx,0,r-.05);if(h.includes('e'))r=cl(s[2]+dx,l+.05,1);if(h.includes('n'))t=cl(s[1]+dy,0,b-.05);if(h.includes('s'))b=cl(s[3]+dy,t+.05,1);}
        draw();};
      node.onpointerup=node.onpointercancel=()=>{node.onpointermove=null;};});
    drag(shade,'');
    /* 4 sudut berbentuk L dan 4 garis tengah; area sentuh 28px */
    for(const h of ['nw','n','ne','e','se','s','sw','w']){
      const X=h.includes('w')?0:h.includes('e')?100:50,Y=h.includes('n')?0:h.includes('s')?100:50;
      const k=el(`position:absolute;left:${X}%;top:${Y}%;width:28px;height:28px;transform:translate(${-X}%,${-Y}%);pointer-events:auto;touch-action:none;cursor:${h}-resize`,box);
      const bar=css=>el('position:absolute;background:#000;outline:1px solid #fff;'+css,k);
      if(h.length===2){const v=h[0]==='n'?'top:0':'bottom:0',u=h[1]==='w'?'left:0':'right:0';bar(`${v};${u};width:18px;height:5px`);bar(`${v};${u};width:5px;height:18px`);}
      else if(h==='n'||h==='s')bar(`${h==='n'?'top':'bottom'}:0;left:3px;width:22px;height:5px`);
      else bar(`${h==='w'?'left':'right'}:0;top:3px;width:5px;height:22px`);
      drag(k,h);
    }
    const out=e=>{if(!ov.contains(e.target))cropEnd(true);},key=e=>{if(e.key==='Enter'||e.key==='Escape'){e.preventDefault();e.stopPropagation();cropEnd(e.key==='Enter');}};
    cropEnd=ok=>{cropEnd=null;ov.remove();document.removeEventListener('pointerdown',out,true);document.removeEventListener('keydown',key,true);
      window.removeEventListener('scroll',place,true);window.removeEventListener('resize',place);
      if(!ok||!o.isConnected||(!l&&!t&&r===1&&b===1))return;
      o.style.width=Math.round(o.offsetWidth*(r-l))+'px';autoH(o);o.removeAttribute('width');
      picRender(o,(x,c)=>{const p=document.createElement('canvas');p.width=c.width;p.height=c.height;p.getContext('2d').drawImage(c,0,0);
        const W=Math.max(1,Math.round(p.width*(r-l))),H=Math.max(1,Math.round(p.height*(b-t)));c.width=W;c.height=H;x.drawImage(p,p.width*l,p.height*t,W,H,0,0,W,H);});};
    place();draw();
    document.addEventListener('pointerdown',out,true);document.addEventListener('keydown',key,true);
    window.addEventListener('scroll',place,true);window.addEventListener('resize',place);
    toast('Tarik pegangan hitam, lalu ketuk di luar gambar');
  }
  const autoH=o=>{o.style.height='auto';o.removeAttribute('height');};
  function cropMenu(){
    const o=picNow();if(!o)return;const at=curAnchor;
    popMenu([['crop','Pangkas',CRI.crop],['shape','Pangkas ke Bentuk ▸',CRI.shape],['ratio','Rasio Aspek ▸',CRI.ratio],['fill','Isi',CRI.fill],['fit','Pas',CRI.fit]],k=>{
      curAnchor=at;
      if(k==='crop')acts.pcropfree();else if(k==='shape')shapeGallery(o);else if(k==='ratio')ratioMenu(o);
      else toRatio(o,o.offsetWidth/o.offsetHeight,k==='fit');});
  }
  function resetPic(o,size){
    if(o.dataset.org)o.src=o.dataset.org;['org','base','bgsrc','bgm','sh2','bc','sat','tone','rc','art','cs','line','lw','dash','sh','gl','rf','se','bv','r3','ptf'].forEach(k=>delete o.dataset[k]);
    const w=o.style.width||(o.getAttribute('width')?o.getAttribute('width')+'px':'');o.style.cssText='';o.removeAttribute('height');
    if(size)o.removeAttribute('width');else{o.style.width=w;o.style.height='auto';}
    o.decode().catch(()=>{}).then(picDone);
  }
  const picList=(rows)=>{const o=picNow();if(o)popMenu(rows.map((r,i)=>[i,r[0]]),i=>{rows[i][1](o);picDone();});};
  Object.assign(acts,{
    prmbg(){const o=picNow();if(o&&bgr)bgr.enter(o);},
    bgrkeep(){bgr.tool('keep');},bgrremove(){bgr.tool('remove');},bgrdel(){bgr.tool('del');},bgrok(){bgr.keep();},bgrdiscard(){bgr.discard();},
    pcor(){const set=(k,v)=>({[k]:String(v)});gallery([['Pertajam / Perlunak',5,SHARP.map(v=>[set('sh2',v),v<0?`blur(${-v*.6}px)`:`contrast(${1+v*.12})`,`Ketajaman ${v*25}%`])],
      ['Kecerahan / Kontras',5,LV.flatMap(c=>LV.map(b=>[set('bc',b+','+c),`brightness(${1+b/100}) contrast(${1+c/100})`,`Kecerahan ${b}%, kontras ${c}%`]))]]);},
    pcol(){gallery([['Saturasi Warna',7,SAT.map(v=>[{sat:String(v)},`saturate(${v})`,`Saturasi ${Math.round(v*100)}%`])],
      ['Nada Warna',7,TONE.map(v=>[{tone:String(v)},look({tone:v}),`Nada ${v>0?'hangat':v<0?'dingin':'asli'} ${Math.abs(v)}`])],
      ['Warnai Ulang',7,RC.map((v,n)=>[{rc:String(n)},v.startsWith('bw')?`grayscale(1) contrast(20) brightness(${1.5-v.slice(2)/100})`:v,n?`Warnai ulang ${n}`:'Tanpa pewarnaan'])]]);},
    part(){gallery([['Efek Artistik',5,ART.map((v,n)=>[{art:String(n)},v[0]==='px'?'blur(2px)':v[0]==='edge'?'invert(1)':v[0],v[1]])]]);},
    pzip(){const o=picNow();if(o)zipDlg(o);},
    pchg(){const o=picNow();if(!o)return;const f=document.createElement('input');f.type='file';f.accept='image/*';
      f.onchange=()=>{const r=new FileReader();r.onload=()=>{['org','base','bgsrc','bgm','sh2','bc','sat','tone','rc','art','cs'].forEach(k=>delete o.dataset[k]);o.style.height='auto';o.removeAttribute('height');o.src=r.result;o.decode().catch(()=>{}).then(()=>picRender(o));};if(f.files[0])r.readAsDataURL(f.files[0]);};f.click();},
    preset(){const o=picNow();if(!o)return;popMenu([['p','Atur Ulang Gambar'],['s','Atur Ulang Gambar & Ukuran']],k=>resetPic(o,k==='s'));},
    pstyle(i){const o=picNow();if(!o)return;PSP2.forEach(k=>o.style.removeProperty(k));o.style.removeProperty('filter');
      const d=o.dataset,was=d.bv||d.se||/^in/.test(d.sh||'');['line','lw','dash','sh','gl','rf','se','bv','r3','ptf'].forEach(k=>delete d[k]);
      const tf=/(?:^|;)transform:([^;]+)/.exec(PST[i][1]);if(tf)d.ptf=tf[1];
      o.style.cssText+=';'+PST[i][1];o.style.transform=fxCss(d).transform;if(was)picRender(o);else picDone();},
    pscroll(n){const v=$('.pstv');v.scrollTop+=n*56;},
    pmore(){openWP($('.pstg'),`<div class="pstall">${PST.map(pstBtn).join('')}</div>`,e=>{const b=e.target.closest('[data-a]');if(!b)return;e.stopPropagation();closeWP();acts.pstyle(+b.dataset.a.split(':')[1]);});},
    picSet(o,ch){const d=o.dataset,bake=()=>(d.bv||d.se||/^in/.test(d.sh||''))?'1':'',was=bake();
      for(const k in ch){if(ch[k])d[k]=ch[k];else delete d[k];}
      if(('lw' in ch||'dash' in ch)&&(!d.line||d.line==='none'))d.line='#000000';
      if('line' in ch||'lw' in ch||'dash' in ch)o.style.border=d.line&&d.line!=='none'?`${+d.lw||2}px ${!d.dash?'solid':d.dash==='sysDot'?'dotted':'dashed'} ${d.line}`:'';
      if(['sh','gl','rf','r3'].some(k=>k in ch)){o.style.boxShadow='';fxApply(o);}
      if(was||bake())picRender(o);else picDone();},
    play(){const o=picNow();if(!o)return;openWP(curAnchor,`<div class="play">${PLY.map((x,i)=>`<button data-l="${i}" title="${x[0]}">${lyThumb(x[1])}</button>`).join('')}</div>`,
      e=>{const b=e.target.closest('[data-l]');if(!b)return;closeWP();applyLayout(o,PLY[+b.dataset.l][1]);});},
    pcrop(){cropMenu();},
    pcropfree(){const o=picNow();if(o)cropStart(o);},
  });
  Object.assign(sels,{iwc(v){sels.iw(v*PXCM);},ihc(v){sels.ih(v*PXCM);}});

  page.addEventListener('click',e=>{const c=painter&&e.target.closest('td,th');if(!c)return;SIDES.forEach(s=>setSide(c,s,true));sched();page.dispatchEvent(new Event('input',{bubbles:true}));});
  Object.assign(sels,{
    tw(v){const t=selObj;if(t&&+v>0){setTblW(t,+v*PXCM);done(1);}},
    trh(v){const t=selObj,c=curCell();if(!t||!c)return;c.parentElement.style.height=+v>0?(+v*PXCM)+'px':'';done(1);},
    tcw(v){const t=selObj,c=curCell();if(!t||!c||!(+v>0))return;const{pos}=tgrid(t);setColW(t,pos.get(c).c,+v*PXCM);done(1);},
    tind(v){const t=selObj;if(!t)return;if(t.dataset.free){delete t.dataset.xs;placeTable(t,(+v||0)*PXCM,parseFloat(t.style.marginTop)||0);return done(1);}t.style.float='';t.style.marginLeft=(+v||0)*PXCM+'px';t.style.marginRight='';done(1);},
    tfit(v){const t=selObj;if(!v||!t)return;
      if(v==='win'){allCells(t).forEach(c=>c.style.width='');t.style.tableLayout='fixed';t.style.width='100%';t.style.marginLeft=t.style.marginRight='';}
      else if(v==='cnt'){allCells(t).forEach(c=>c.style.width='');t.style.tableLayout='';t.style.width='auto';}
      else freezeCols(t);
      done(1);},
    tsty(v){if(v&&selObj)tableStyle(selObj,v);},
    ishp(v){const o=selObj;if(!v||!o)return;o.style.boxShadow={none:'',br:'10.4px 10.4px 30.7px rgba(51,51,51,.65)',bl:'-6px 6px 14px rgba(0,0,0,.4)',all:'0px 0px 18px rgba(0,0,0,.4)',hard:'6px 6px 0px rgba(0,0,0,.35)'}[v];ctxFill();},
    tcal(v){if(v&&selObj)setCellAlign(selObj,v);},
    tbd(v){if(v&&selObj){applyBorders(selObj,v,cellsOrAll(selObj));done(1);}},
    tbs(v){bcfg.s=v;},
    tbw(v){bcfg.w=+v||1;},
    tbc(v){bcfg.c=v;},
    tsh(v){const t=selObj;if(t)selCells(t).forEach(c=>c.style.background=v);},
    iw(v){const o=selObj;if(!o||!(+v>0))return;const r=o.offsetHeight/Math.max(1,o.offsetWidth),w=clamp(+v,10,bodyW());o.style.width=w+'px';o.style.height=Math.round((imgLock?w*r:o.offsetHeight))+'px';done(1);},
    ih(v){const o=selObj;if(!o||!(+v>0))return;const r=o.offsetWidth/Math.max(1,o.offsetHeight),h=Math.max(10,+v);let w=imgLock?h*r:o.offsetWidth;
      if(w>bodyW()){w=bodyW();} o.style.height=(imgLock&&w!==h*r?Math.round(w/r):Math.round(h))+'px';o.style.width=Math.round(w)+'px';done(1);},
    isc(v){const o=selObj;if(!o||!(+v>0)||!o.naturalWidth)return;const w=clamp(o.naturalWidth*(+v)/100,10,bodyW());o.style.width=Math.round(w)+'px';o.style.height=Math.round(w*o.naturalHeight/o.naturalWidth)+'px';done(1);},
    ibw(v){const o=selObj;if(!o)return;o.style.border=+v>0?`${+v}px solid ${$('[data-s=ibc]').value}`:'';place();},
    ibc(v){const o=selObj;if(!o)return;if(parseFloat(o.style.borderWidth)>0)o.style.borderColor=v;else{o.style.border=`1px solid ${v}`;sv('ibw',1);}place();},
    irad(v){const o=selObj;if(o)o.style.borderRadius=(+v||0)+'px';},
    hrw(v){const o=selObj;if(!o)return;o.style.border='0';o.style.borderTop=`${clamp(+v||1,1,20)}px solid ${$('[data-s=hrc]').value}`;o.style.height='0';place();},
    hrc(v){const o=selObj;if(!o)return;o.style.border='0';o.style.borderTop=`${parseFloat(o.style.borderTopWidth)||1}px solid ${v}`;o.style.height='0';},
    hrp(v){const o=selObj;if(o){o.style.width=clamp(+v||100,5,100)+'%';place();}}
  });
  ['iwc','ihc','iw','ih','isc','tw','tind','trh','tcw','hrw','hrp'].forEach(n=>{const f=sels[n];sels[n]=v=>{if(String(v)===lastFill[n])return;f(v);};});
  function ctxCaret(){
    if(selObj&&!page.contains(selObj)){pick(null);return;}
    const s=getSelection();if(!s.rangeCount||!page.contains(s.anchorNode))return;
    const ct=cellOf(s.anchorNode);if(ct)lastCell=ct;
    const t=ct&&ct.closest('table');
    if(t){if(selObj!==t&&!(selObj&&selObj.tagName!=='TABLE'))pick(t);else ctxFill();}
    else if(selObj&&selObj.tagName==='TABLE')pick(null);
  }
  page.addEventListener('keyup',ctxCaret);
  page.addEventListener('input',()=>{if(selObj&&!page.contains(selObj))pick(null);});
  page.addEventListener('mouseup',()=>setTimeout(()=>{const s=getSelection();const ct=s.rangeCount&&page.contains(s.anchorNode)?cellOf(s.anchorNode):null;if(ct){lastCell=ct;ctxFill();}},0));
  page.addEventListener('scroll',place);desk.addEventListener('scroll',()=>{});
  new ResizeObserver(()=>place()).observe(page);

  /* ===== dropdown langsung di ribbon (pengganti popup <select> / pemilih warna bawaan) ===== */
  let wp=null,curAnchor=null;
  const barTop=()=>{const b=$('.status');return b&&b.getClientRects().length?b.getBoundingClientRect().top:innerHeight;};
  const closeWP=()=>{if(wp){wp.remove();wp=null;}};
  const ddSync=n=>{const sl=$(`[data-s=${n}]`),v=root.querySelector(`.dd[data-dd=${n}] .v`);if(sl&&v){const o=sl.options[sl.selectedIndex];if(n==='tbs'&&o)v.innerHTML=BSTYLES.preview(o.value);else if(n==='tbw'&&o)v.innerHTML=weightPreview(o.value);else v.textContent=o?o.text:'';}};
  const lekatkanJudul=el=>el.querySelectorAll('div').forEach(x=>{if(x.classList.contains('dmh')||x.classList.contains('pl')||(x.style.fontWeight==='700'&&x.style.background))x.classList.add('wphd');});
  /* submenu samping: aturan sama dengan dropdown utama (menu bawah diam, judul bagian menempel) */
  function rapikanSub(f){
    lekatkanJudul(f);
    const pal=f.querySelector(':scope>.pal'),isi=pal?[...pal.children,...[...f.children].filter(x=>x!==pal)]:[...f.children];
    let n=isi.map(x=>x.tagName).lastIndexOf('HR');
    if(n<0)n=isi.findIndex(x=>x.matches('[data-sub2],[data-gx]'));
    if(n<1)return;
    const bd=document.createElement('div'),ft=document.createElement('div'),gaya=pal?' '+pal.className:'';
    bd.className='wpbd'+gaya;ft.className='wpft'+gaya;bd.append(...isi.slice(0,n));ft.append(...isi.slice(n));
    f.replaceChildren(bd,ft);f.classList.add('wpsub');
  }
  function openWP(anchor,html,onPick){
    if(wp&&wp._o===anchor){closeWP();return;}
    closeWP();window.kbHide&&window.kbHide();
    const host=$('.wd'),el=document.createElement('div');el.className='wpop';el.innerHTML=html;el._o=anchor;host.appendChild(el);
    const hr=host.getBoundingClientRect(),ar=anchor.getBoundingClientRect(),w=el.offsetWidth;
    let L=ar.left-hr.left;const T=ar.bottom-hr.top+1;
    if(L+w>hr.width-4)L=hr.width-w-4;L=Math.max(4,L);
    el.style.left=L+'px';
    /* tinggi mengikuti sisa layar, dihitung ulang saat keyboard muncul/tertutup */
    /* menu setelah garis pemisah terakhir diam di bawah, daftar di atasnya digulir */
    let c=el;const jalur=[el];
    while(c.children.length===1&&c.firstElementChild.tagName==='DIV'&&!c.firstElementChild.classList.contains('mi'))jalur.push(c=c.firstElementChild);
    const garis=[...c.children].filter(x=>x.tagName==='HR').pop();
    if(garis&&garis.previousElementSibling){
      const isi=[...c.children],n=isi.indexOf(garis);
      if(isi.length-n<=6||garis.className==='wpkaki'){
        const bd=document.createElement('div'),ft=document.createElement('div');bd.className='wpbd';ft.className='wpft';
        bd.append(...isi.slice(0,n));ft.append(...isi.slice(n));c.append(bd,ft);jalur.forEach(x=>x.classList.add('wpflex'));
      }
    }
    /* judul bagian (Office, Bawaan, …) menempel di atas selama isinya digulir */
    lekatkanJudul(el);
    let top=T;const vv=window.visualViewport;
    const fit=()=>{
      if(!el.isConnected){ro.disconnect();vv&&vv.removeEventListener('resize',fit);return;}
      /* batas bawah dropdown = tepi atas bilah status biru (kalau tampil), bukan tepi layar */
      const sb=host.querySelector('.status'),st=sb&&sb.getClientRects().length?sb.getBoundingClientRect().top:Infinity;
      const h=host.getBoundingClientRect(),bawah=Math.min(h.bottom,st,vv?vv.offsetTop+vv.height:Infinity)-h.top;
      if(anchor.isConnected){const r=anchor.getBoundingClientRect();if(r.height)top=r.bottom-h.top+1;}
      /* dengan menu bawah: sisakan ruang daftar 180px di atasnya, kalau sempit dropdown digeser ke atas */
      const bd=el.querySelector('.wpbd,.qpb'),ft=el.querySelector('.wpft,.qpf');
      const min=ft?Math.min(180,bd.scrollHeight)+ft.scrollHeight+6:Math.min(160,el.scrollHeight+2),t=Math.max(4,Math.min(top,bawah-6-min));
      el.style.top=t+'px';el.style.maxHeight=Math.max(0,bawah-t-6)+'px';
    };
    const ro=new ResizeObserver(fit);ro.observe(host);vv&&vv.addEventListener('resize',fit);fit();
    el.addEventListener('click',onPick);wp=el;
    /* baris "Warna lainnya": label tidak membuka input selagi ada teks terblok, jadi diklik langsung */
    el.addEventListener('click',e=>{const l=e.target.closest('label'),i=l&&l.querySelector('input[type=color][hidden]');if(i&&e.target!==i){e.preventDefault();WordColorDlg(i);}});
  }
  /* pilihan di popup Referensi: dropdown tanpa judul, keyboard ditutup, blok teks tetap */
  const DDS='.ov .dg:is(:has(.tcd),.mst,.csrc,.smgr) select:not([size])';
  const ddSel=e=>e.target.closest&&e.target.closest(DDS);
  $('.wd').addEventListener('mousedown',e=>{if(ddSel(e))e.preventDefault();},true);
  $('.wd').addEventListener('click',e=>{
    const sl=ddSel(e);if(!sl||sl.disabled)return;e.preventDefault();e.stopPropagation();
    const ae=document.activeElement;if(ae&&ae.closest('.ov'))ae.blur();
    let h='';[...sl.children].forEach(c=>{const baris=o=>`<div class="mi${o.selected&&!sl.hasAttribute('data-r')?' cur':''}${o.disabled?' eqoff':''}" data-i="${o.index}"><span>${esc(o.text)}</span></div>`;
      h+=c.tagName==='OPTGROUP'?`<div class="pl">${esc(c.label)}</div>`+[...c.children].map(baris).join(''):baris(c);});
    openWP(sl,h,ev=>{const m=ev.target.closest('.mi');if(!m)return;ev.stopPropagation();closeWP();
      sl.selectedIndex=+m.dataset.i;sl.dispatchEvent(new Event('input',{bubbles:true}));sl.dispatchEvent(new Event('change',{bubbles:true}));});
    if(wp){wp.classList.add('ddl');const host=$('.wd').getBoundingClientRect();wp.style.minWidth=Math.min(host.width-8,sl.getBoundingClientRect().width)+'px';
      const r=wp.getBoundingClientRect();if(r.right>host.right-4)wp.style.left=Math.max(4,host.width-r.width-4)+'px';
      wp.querySelector('.mi.cur')?.scrollIntoView({block:'nearest'});}
  },true);
  function pickMenu(items,cb){
    const a=curAnchor;if(!a)return;
    openWP(a,items.map((o,i)=>`${o.sep?'<hr>':''}<div class="mi" data-i="${i}">${o.ic||''}<span>${esc(o.l)}</span></div>`).join(''),e=>{const m=e.target.closest('.mi');if(!m)return;closeWP();cb(items[+m.dataset.i]);});
  }
  /* Tata Letak > Margin: galeri bergambar seperti Word */
  function marginMenu(btn,sl){
    if(!document.getElementById('mgmcss')){const st=document.createElement('style');st.id='mgmcss';st.textContent=`.wd .wpop.mgm{width:360px;max-width:calc(100% - 8px);padding:0;font-size:14px;color:#333}
.wd .mgm button{display:flex;align-items:center;gap:12px;width:100%;box-sizing:border-box;border:0;background:none;padding:6px 8px 6px 4px;text-align:left;font:inherit;color:inherit;cursor:pointer}.wd .mgm button:hover{background:#e6eefb}
.wd .mgm .mgi{flex:none;width:66px;height:66px;display:grid;place-items:center;border:1px solid transparent}.wd .mgm .on .mgi{background:#dbe7f7;border-color:#9dbbe3}
.wd .mgm .mgt{flex:1;min-width:0;display:grid;grid-template-columns:3.6em 1fr 4.4em 4.3em;gap:1px 4px;white-space:nowrap}.wd .mgm .mgt b{grid-column:1/-1}
.wd .mgm .mgc{border-top:1px solid #ddd;padding:10px 8px 10px 38px}`;document.head.appendChild(st);}
    /* garis biru digambar sesuai perbandingan margin pada kertas A4 (794 x 1123 px) */
    const page=(m,x,w)=>{const t=4+m[0]*52/1123,b=56-m[2]*52/1123,l=x+m[3]*w/794,r=x+w-m[1]*w/794;
      return `<rect x="${x}" y="4" width="${w}" height="52" fill="#fff" stroke="#666"/><path d="M${x} ${t}h${w}M${x} ${b}h${w}M${l} 4v52M${r} 4v52" stroke="#4a86c8" fill="none"/>`;};
    const icon=(k,m)=>`<svg width="60" height="60" viewBox="0 0 60 60" aria-hidden="true">${k==='mirror'?page([m[0],m[3],m[2],m[1]],1,29)+page(m,30,29):page(m,10,40)}${k==='last'?'<path d="M30 20l3 7h7l-5.500 4.500 2 7.500-6.500-4.500-6.500 4.500 2-7.500-5.500-4.500h7z" fill="#e8b96a"/>':''}</svg>`;
    const cm=px=>(px/37.795).toFixed(2).replace('.',',')+' cm',saved=store.get('lastm',null),last=saved||MG.normal,
      same=m=>m.every((v,i)=>Math.abs(v-cfg.m[i])<1),keys=['last',...Object.keys(MG)],
      active=Object.keys(MG).find(k=>same(MG[k]))||(saved&&same(saved)?'last':'');
    const item=k=>{const m=k==='last'?last:MG[k],mi=k==='mirror';
      return `<button type="button" data-mg="${k}" class="${k===active?'on':''}" aria-pressed="${k===active}"><span class="mgi">${icon(k,m)}</span><span class="mgt"><b>${MGN[k]}</b><span>Atas:</span><span>${cm(m[0])}</span><span>Bawah:</span><span>${cm(m[2])}</span><span>${mi?'Dalam':'Kiri'}:</span><span>${cm(m[3])}</span><span>${mi?'Luar':'Kanan'}:</span><span>${cm(m[1])}</span></span></button>`;};
    openWP(btn,keys.map(item).join('')+'<hr><button type="button" class="mgc" data-mg="custom">Margin Khusus…</button>',e=>{const b=e.target.closest('[data-mg]');if(!b)return;
      closeWP();sl.value=b.dataset.mg;sl.dispatchEvent(new Event('change',{bubbles:true}));});
    if(wp){wp.classList.add('mgm');const h=$('.wd').getBoundingClientRect(),r=wp.getBoundingClientRect();if(r.right>h.right-4)wp.style.left=Math.max(4,h.width-r.width-4)+'px';}
  }
  /* Tata Letak > Orientasi: ikon halaman seperti Word */
  function orientMenu(btn,sl){
    if(!document.getElementById('ormcss')){const st=document.createElement('style');st.id='ormcss';st.textContent=`.wd .wpop.orm{width:max-content;min-width:0;padding:4px 3px;font-size:14px;color:#333}
.wd .orm button{display:flex;align-items:center;gap:12px;width:100%;box-sizing:border-box;border:0;background:none;padding:2px 10px 2px 3px;text-align:left;font:inherit;color:inherit;cursor:pointer}.wd .orm button:hover{background:#e6eefb}
.wd .orm i{flex:none;width:48px;height:48px;display:grid;place-items:center;border:1px solid transparent}.wd .orm .on i{background:#dbe7f7;border-color:#9dbbe3}`;document.head.appendChild(st);}
    const icon=(w,h,n)=>{const x=(40-w)/2,y=(40-h)/2;
      return `<svg width="40" height="40" viewBox="0 0 40 40" aria-hidden="true"><path d="M${x+.5} ${y+.5}h${w-8}l7 7v${h-8}h${1-w}z" fill="#fff" stroke="#666"/><path d="M${x+w-7.500} ${y+.5}v7h7" fill="none" stroke="#666"/><path d="${Array.from({length:n},(_,k)=>`M${x+5} ${y+10+k*4}h${w-10}`).join('')}" stroke="#777"/></svg>`;};
    openWP(btn,[['p','Potret',icon(26,34,6)],['l','Lanskap',icon(34,26,4)]].map(([v,t,ic])=>`<button type="button" data-or="${v}" class="${sl.value===v?'on':''}" aria-pressed="${sl.value===v}"><i>${ic}</i><span>${t}</span></button>`).join(''),e=>{
      const b=e.target.closest('[data-or]');if(!b)return;closeWP();sl.value=b.dataset.or;sl.dispatchEvent(new Event('change',{bubbles:true}));});
    if(wp)wp.classList.add('orm');
  }
  /* Tata Letak > Ukuran: daftar kertas seperti Word */
  function sizeMenu(btn,sl){
    if(!document.getElementById('pszcss')){const st=document.createElement('style');st.id='pszcss';st.textContent=`.wd .wpop.psz{width:290px;max-width:calc(100% - 8px);padding:0;font-size:14px;color:#444}
.wd .psz button{display:flex;align-items:center;gap:12px;width:100%;box-sizing:border-box;border:0;background:none;padding:4px 8px 4px 3px;text-align:left;font:inherit;color:inherit;cursor:pointer}.wd .psz button:hover{background:#e6eefb}
.wd .psz i{flex:none;width:48px;height:44px;display:grid;place-items:center;border:1px solid transparent}.wd .psz .on i{background:#dbe7f7;border-color:#9dbbe3}.wd .psz span{display:flex;flex-direction:column;line-height:1.5}
.wd .psz hr{margin:0;border:0;border-top:1px solid #ddd}.wd .psz button.more{padding:10px 8px 10px 38px;margin:0}.wd .wpop.psz .wpft{padding:0}`;document.head.appendChild(st);}
    const ICO=['letter','tabloid','legal','executive','a3','a4','a5'],cm=v=>String(v).replace('.',',')+' cm';
    const icon=(w,h)=>{const k=36/43.18,a=w*k,b=h*k;return `<svg width="40" height="40" viewBox="0 0 40 40" aria-hidden="true"><rect x="${(40-a)/2}" y="${(40-b)/2}" width="${a}" height="${b}" fill="#fff" stroke="#777"/></svg>`;};
    const item=([k,[n,w,h]])=>`<button type="button" data-ps="${k}" class="${k===cfg.size?'on':''}" aria-pressed="${k===cfg.size}"><i>${ICO.includes(k)?icon(w,h):''}</i><span><b>${n}</b>${cm(w)} x ${cm(h)}</span></button>`;
    openWP(btn,Object.entries(PSIZE).map(item).join('')+'<hr><button type="button" class="more" data-ps="more">Ukuran Kertas Lainnya…</button>',e=>{
      const b=e.target.closest('[data-ps]');if(!b)return;closeWP();
      if(b.dataset.ps==='more')return acts.pgdlg('p');
      sl.value=b.dataset.ps;sl.dispatchEvent(new Event('change',{bubbles:true}));});
    if(wp){wp.classList.add('psz');const h=$('.wd').getBoundingClientRect(),r=wp.getBoundingClientRect();if(r.right>h.right-4)wp.style.left=Math.max(4,h.width-r.width-4)+'px';
      const on=wp.querySelector('.on');if(on)on.scrollIntoView({block:'nearest'});}
  }
  /* Tata Letak > Kolom: galeri dan dialog seperti Word */
  const unequal=()=>cfg.colf&&cfg.colf.length===cfg.cols?cfg.colf:null;
  function colKey(){const f=unequal();return !f?String(cfg.cols):cfg.cols===2?(f[0]<f[1]?'left':'right'):'';}
  function colInfo(){if(unequal())toast('Di layar kolom tampil sama lebar; lebar berbeda tersimpan di .docx');}
  const COLP=[['1','Satu',[1]],['2','Dua',[1,1]],['3','Tiga',[1,1,1]],['left','Kiri',[.29,.71]],['right','Kanan',[.71,.29]]];
  const colIcon=(f,w=26,h=34)=>{const g=f.length>1?3:0,u=(w-6-g*(f.length-1))/f.reduce((a,b)=>a+b,0);let x=3,d='';
    f.forEach(k=>{for(let y=5;y<h-3;y+=3)d+=`M${x} ${y}h${k*u}`;x+=k*u+g;});
    return `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" aria-hidden="true"><rect x=".5" y=".5" width="${w-1}" height="${h-1}" fill="#fff" stroke="#666"/><path d="${d}" stroke="#333"/></svg>`;};
  function colCss(){if(document.getElementById('colcss'))return;const st=document.createElement('style');st.id='colcss';st.textContent=`.wd .wpop.clm{width:200px;padding:0;font-size:14px;color:#444}
.wd .clm button{display:flex;align-items:center;gap:14px;width:100%;box-sizing:border-box;border:0;background:none;padding:2px 8px 2px 4px;text-align:left;font:inherit;color:inherit;cursor:pointer}.wd .clm button:hover{background:#e6eefb}
.wd .clm i{flex:none;width:46px;height:46px;display:grid;place-items:center;border:1px solid transparent}.wd .clm .on i{background:#dbe7f7;border-color:#9dbbe3}.wd .clm hr{margin:0;border:0;border-top:1px solid #ddd}.wd .clm button.more{padding:8px;margin:0}.wd .wpop.clm .wpft{padding:0}
.cdl{font-size:13px;width:520px;max-width:100%}.wd .cdl .ps button{height:auto;min-height:64px;margin:0}.cdl .ps{display:flex;justify-content:space-between;gap:4px}.cdl .ps button{display:flex;flex-direction:column;align-items:center;gap:3px;border:0;background:none;padding:2px;font:inherit;color:inherit}.cdl .ps svg{box-sizing:content-box;padding:3px;border:2px solid transparent}.cdl .ps .on svg{border-color:#2b579a}
.wd .cdl label{display:flex;align-items:center;justify-content:flex-start;gap:8px;margin:8px 0}.wd .cdl .ps svg{width:34px;height:40px;flex:none}.cdl input[type=number],.cdl input[inputmode]{width:82px;min-width:0}.cdl input[type=checkbox]{width:auto}.cdl .two{display:flex;flex-wrap:wrap;gap:12px}.cdl .tb{font-weight:400;display:grid;grid-template-columns:34px 1fr 1fr;gap:4px;align-items:center}.cdl .tb input{width:100%!important;box-sizing:border-box}.cdl input:disabled{background:#f3f3f3;color:#999}.cdl .pv{width:80px;height:110px;box-sizing:border-box;border:1px solid #222;background:#fff;padding:10px;display:flex;margin:4px auto}.cdl .pv i{background:repeating-linear-gradient(#222 0 1px,transparent 1px 3px)}`;document.head.appendChild(st);}
  function colMenu(btn,sl){
    colCss();const cur=colKey();
    openWP(btn,COLP.map(([v,n,f])=>`<button type="button" data-col="${v}" class="${v===cur?'on':''}" aria-pressed="${v===cur}"><i>${colIcon(f)}</i><span>${n}</span></button>`).join('')+'<hr><button type="button" class="more" data-col="more">Kolom Lainnya…</button>',e=>{
      const b=e.target.closest('[data-col]');if(!b)return;closeWP();if(b.dataset.col==='more')return colDlg();
      sl.value=b.dataset.col;sl.dispatchEvent(new Event('change',{bubbles:true}));});
    if(wp)wp.classList.add('clm');
  }
  function colDlg(){
    colCss();const C=dims()[0]-cfg.m[1]-cfg.m[3],MIN=48,cm=v=>(v/37.795).toFixed(2).replace('.',',')+' cm';
    const num=t=>Math.max(0,parseFloat(String(t).replace(',','.'))||0)*37.795;
    let n=cfg.cols,gap=cfg.gap??47.24,sep=!!cfg.sep,f=unequal()?[...unequal()]:null;
    const usable=()=>C-gap*(n-1),widths=()=>(f||Array(n).fill(1/n)).map(k=>k*usable());
    const d=dlgTetap('Kolom',`<div class="cdl"><b>Prasetel</b><div class="ps">${COLP.map(([v,t,p])=>`<button type="button" data-p="${v}">${colIcon(p,34,40)}<span>${t}</span></button>`).join('')}</div>
<label>Jumlah kolom:<input type="number" data-c="n" min="1" max="3"></label><label><input type="checkbox" data-c="sep">Garis pemisah</label>
<div class="two"><div style="flex:1 1 180px"><b>Lebar dan jarak</b><div class="tb"><span>Kol #</span><span>Lebar:</span><span>Jarak:</span>${[0,1,2].map(i=>`<span>${i+1}:</span><input inputmode="decimal" data-w="${i}"><input inputmode="decimal" data-s="${i}">`).join('')}</div><label><input type="checkbox" data-c="eq">Lebar kolom sama</label></div>
<div style="flex:0 0 90px"><b>Pratinjau</b><div class="pv"></div></div></div>
<label>Terapkan ke:<select data-c="to"><option>Seluruh dokumen</option><option disabled>Dari titik ini (belum tersedia)</option></select></label><label style="color:#999"><input type="checkbox" disabled>Mulai kolom baru</label></div>`,()=>{
      if(n>1&&widths().some(w=>w<MIN-.5)){toast('Kolom terlalu sempit untuk halaman ini');return false;}
      Object.assign(cfg,{cols:n,gap,sep:n>1&&sep,colf:f});apply();redoHF();setSel('cols',colKey());colInfo();});
    const q=k=>d.querySelector(`[data-c=${k}]`),all=s=>d.querySelectorAll(s);
    const draw=()=>{const w=widths(),key=!f?String(n):n===2&&Math.abs(Math.min(...f)-.29)<.02?(f[0]<f[1]?'left':'right'):'';
      all('[data-p]').forEach(b=>b.classList.toggle('on',b.dataset.p===key));
      q('n').value=n;q('sep').checked=sep&&n>1;q('eq').checked=!f;q('sep').disabled=q('eq').disabled=n<2;
      all('[data-w]').forEach(e=>{const i=+e.dataset.w;e.disabled=i>=n||n<2||(!f&&i>0);e.value=i<n&&(f||!i)?cm(w[i]):'';});
      all('[data-s]').forEach(e=>{const i=+e.dataset.s;e.disabled=i>=n-1||(!f&&i>0);e.value=i<n-1&&(f||!i)?cm(gap):'';});
      const p=d.querySelector('.pv');p.style.gap=(n>1?gap*60/C:0)+'px';p.innerHTML=w.map((x,i)=>`<i style="flex:${x} 1 0;${sep&&i?'border-left:1px solid #222;':''}"></i>`).join('');};
    const setN=v=>{n=Math.min(3,Math.max(1,Math.round(v)||1));f=null;if(usable()<n*MIN)gap=Math.max(0,(C-n*MIN)/(n-1));draw();};
    all('[data-p]').forEach(b=>b.onclick=()=>{const v=b.dataset.p,u={left:[.29,.71],right:[.71,.29]}[v];setN(u?2:+v);f=u?[...u]:null;draw();});
    q('n').onchange=()=>setN(+q('n').value);q('sep').onchange=()=>{sep=q('sep').checked;draw();};
    q('eq').onchange=()=>{f=q('eq').checked?null:Array(n).fill(1/n);draw();};
    all('[data-w]').forEach(e=>e.onchange=()=>{const i=+e.dataset.w,x=Math.max(MIN,Math.min(num(e.value),f?C-gap*(n-1)-MIN*(n-1):(C)/n));
      if(f){const k=x/usable();f=f.map((_,j)=>j===i?k:(1-k)/(n-1));}else gap=Math.max(0,(C-n*x)/(n-1));draw();});
    all('[data-s]').forEach(e=>e.onchange=()=>{gap=Math.min(num(e.value),Math.max(0,(C-n*MIN)/(n-1)));draw();});
    draw();
  }
  /* Tata Letak > Pemisah: daftar bergambar seperti Word */
  const SECN={nextPage:'halaman berikutnya',continuous:'berkesinambungan',evenPage:'halaman genap',oddPage:'halaman ganjil'};
  function brkMenu(btn,sl){
    if(!document.getElementById('brkcss')){const st=document.createElement('style');st.id='brkcss';st.textContent=`.wd .wpop.bkm{width:380px;max-width:calc(100% - 8px);padding:0;font-size:13px;color:#444}
.wd .bkm .hd{background:#eee;font-weight:700;padding:7px 9px}.wd .bkm button{display:flex;align-items:flex-start;gap:14px;width:100%;box-sizing:border-box;margin:0;border:0;background:none;padding:5px 8px;text-align:left;font:inherit;color:inherit;cursor:pointer}.wd .bkm button:hover{background:#e6eefb}
.wd .bkm svg{width:46px;height:46px;flex:none}.wd .bkm span{flex:1;min-width:0;line-height:1.35;white-space:normal}.wd .bkm b{display:block}`;document.head.appendChild(st);}
    const O='#d9822b',G='#666';
    const ln=(x,y,w,n,c)=>`<path d="${Array.from({length:n},(_,i)=>`M${x} ${y+i*3}h${w}`).join('')}" stroke="${c}"/>`;
    const sheet='<path d="M9.5 3.5h22l6 6v33h-28z" fill="#fff" stroke="#666"/>',box=(y,h)=>`<rect x="9.5" y="${y}" width="28" height="${h}" fill="#fff" stroke="#666"/>`;
    const mark='<path d="M1 19l6 4-6 4z" fill="#2b79c2"/>',num=(a,b)=>box(5,15)+box(27,15)+`<text x="23" y="16" font-size="11" font-weight="700" text-anchor="middle" fill="#444">${a}</text><text x="17" y="39" font-size="11" font-weight="700" text-anchor="middle" fill="${O}">${b}</text>`+ln(23,32,11,3,O);
    const IC={p:mark+'<path d="M9.5 3v15.500h28V3M9.5 43V27.500h22l6 6V43" fill="#fff" stroke="#666"/>',
      c:sheet+ln(13,10,9,10,G)+ln(25,13,9,9,O)+`<path d="M23.500 9v31" stroke="${O}"/>`,
      w:sheet+ln(13,11,20,3,G)+ln(13,32,20,3,G)+ln(13,22,7,3,O)+`<rect x="23" y="21" width="10" height="8" fill="none" stroke="${O}"/>`,
      nextPage:mark+box(4,16)+box(26,17)+ln(14,9,19,3,G)+ln(14,32,19,3,O),
      continuous:sheet+ln(13,10,20,5,G)+ln(13,28,20,4,O),
      evenPage:num(2,4),oddPage:num(1,3)};
    const item=([k,t,d])=>`<button type="button" data-bk="${k}"><svg viewBox="0 0 46 46" aria-hidden="true">${IC[k]}</svg><span><b>${t}</b>${d}</span></button>`;
    openWP(btn,'<div class="hd wphd">Pemisah Halaman</div>'+[['p','Halaman','Menandai titik akhir satu halaman dan awal halaman berikutnya.'],['c','Kolom','Teks sesudah pemisah kolom dimulai di kolom berikutnya.'],['w','Bungkus Teks','Memisahkan teks di sekitar objek pada halaman web, misalnya keterangan dari teks isi.']].map(item).join('')+
      '<div class="hd wphd">Pemisah Section</div>'+[['nextPage','Halaman Berikutnya','Sisipkan pemisah section dan mulai section baru di halaman berikutnya.'],['continuous','Berkesinambungan','Sisipkan pemisah section dan mulai section baru di halaman yang sama.'],['evenPage','Halaman Genap','Sisipkan pemisah section dan mulai section baru di halaman genap berikutnya.'],['oddPage','Halaman Ganjil','Sisipkan pemisah section dan mulai section baru di halaman ganjil berikutnya.']].map(item).join(''),e=>{
      const b=e.target.closest('[data-bk]');if(!b)return;closeWP();sl.value=b.dataset.bk;sl.dispatchEvent(new Event('change',{bubbles:true}));});
    if(wp){wp.classList.add('bkm');const h=$('.wd').getBoundingClientRect(),r=wp.getBoundingClientRect();if(r.right>h.right-4)wp.style.left=Math.max(4,h.width-r.width-4)+'px';}
  }
  /* tandai paragraf tempat nomor baris mulai dari awal (tiap halaman atau tiap section) */
  function lnMarks(){
    const mode=page.classList.contains('ln')?page.dataset.lnm:'';let last=0,baru=false;
    page.querySelectorAll('.sec,p,h1,h2,h3,li').forEach(el=>{
      if(el.classList.contains('sec')){baru=true;return;}
      let on=false;
      if(!el.hasAttribute('data-noln')){
        if(mode==='page'){const n=pageOf(el);on=n!==last;last=n;}else if(mode==='sect'){on=baru;baru=false;}}
      if(el.hasAttribute('data-lnr')!==on)el.toggleAttribute('data-lnr',on);
    });
  }
  /* Tata Letak > Nomor Baris: menu seperti Word */
  function lnMenu(btn,sl){
    if(!document.getElementById('lnmcss')){const st=document.createElement('style');st.id='lnmcss';st.textContent=`.wd .wpop.lnm{width:max-content;max-width:calc(100% - 8px);padding:0;font-size:14px;color:#444}
.wd .lnm button{display:flex;align-items:center;gap:8px;width:100%;box-sizing:border-box;margin:0;border:0;background:none;padding:7px 14px 7px 8px;text-align:left;font:inherit;color:inherit;cursor:pointer}.wd .lnm button:hover{background:#e6eefb}
.wd .lnm i{width:18px;flex:none;font-style:normal}.wd .lnm hr{margin:0;border:0;border-top:1px solid #ddd}.wd .wpop.lnm .wpft{padding:0}`;document.head.appendChild(st);}
    const bl=blocks(),sup=bl.length>0&&bl.every(b=>b.hasAttribute('data-noln')),cur=page.classList.contains('ln')?page.dataset.lnm||'1':'';
    const item=(k,t,on)=>`<button type="button" data-lm="${k}" aria-pressed="${!!on}"><i>${on?'✓':''}</i>${t}</button>`;
    openWP(btn,[['','Tidak Ada'],['1','Berkesinambungan'],['page','Mulai Ulang Tiap Halaman'],['sect','Mulai Ulang Tiap Section']].map(([k,t])=>item(k,t,k===cur)).join('')+item('sup','Sembunyikan untuk Paragraf Ini',sup)+'<hr>'+item('opt','Opsi Penomoran Baris…'),e=>{
      const b=e.target.closest('[data-lm]');if(!b)return;const k=b.dataset.lm;closeWP();
      if(k==='opt')return acts.pgdlg('l');
      if(k==='sup'){const t=blocks();if(!t.length)return toast('Letakkan kursor di paragraf dulu');WordPara.apply(t,{noln:!sup});page.dispatchEvent(new Event('input',{bubbles:true}));lnMarks();return;}
      sl.value=k;sl.dispatchEvent(new Event('change',{bubbles:true}));});
    if(wp){wp.classList.add('lnm');const h=$('.wd').getBoundingClientRect(),r=wp.getBoundingClientRect();if(r.right>h.right-4)wp.style.left=Math.max(4,h.width-r.width-4)+'px';}
  }
  /* Tata Letak > Pemenggalan: menu, dialog opsi, dan pemenggalan manual seperti Word */
  const HY={auto:false,caps:true,zone:0.63,limit:0};
  function hyphApply(){
    const h={...HY,...cfg.hyph};page.lang='id';page.style.hyphens=page.style.webkitHyphens=h.auto?'auto':'manual';
    page.style.setProperty('-webkit-hyphenate-limit-lines',h.limit||'no-limit');setSel('hyph',h.auto?'1':'');
  }
  function hyphSet(o){cfg.hyph={...HY,...cfg.hyph,...o};hyphApply();apply();pdirty();}
  function hyphMenu(btn){
    if(!document.getElementById('hycss')){const st=document.createElement('style');st.id='hycss';st.textContent=`.wd .wpop.hym{width:max-content;padding:4px 0;font-size:14px;color:#444}
.wd .hym button{display:flex;gap:8px;width:100%;margin:0;border:0;background:none;padding:7px 18px 7px 8px;font:inherit;color:inherit;text-align:left}.wd .hym button:hover{background:#e6eefb}.wd .hym i{width:18px;font-style:normal}
.wd .hyd label{display:flex;justify-content:flex-start;align-items:center;gap:8px;margin:8px 0}.wd .hyd input[type=checkbox]{flex:none;width:18px;height:18px;margin:0}.wd .hyd input[type=text]{flex:none;width:120px!important;margin:0 0 0 auto}
.wd .hyd .hysp{display:flex;flex-direction:column;margin-left:-8px}.wd .hyd .hysp .st{width:26px;height:17px;min-width:0;padding:0;margin:0;font-size:8px;line-height:1}
.wd .hyh{display:flex;justify-content:space-between;align-items:center}.wd .hyh span{display:flex;gap:18px;color:#444;font-weight:400;cursor:pointer}.wd .hyd .off{opacity:.45}`;document.head.appendChild(st);}
    const a=!!(cfg.hyph&&cfg.hyph.auto),item=(k,t,on)=>`<button type="button" data-hy="${k}" aria-pressed="${!!on}"><i>${on?'✓':''}</i><span>${t}</span></button>`;
    openWP(btn,item('none','<u>T</u>idak Ada',!a)+item('auto','<u>O</u>tomatis',a)+item('man','<u>M</u>anual')+'<hr>'+item('opt','Opsi Pemenggalan Kata…'),e=>{
      const b=e.target.closest('[data-hy]');if(!b)return;const k=b.dataset.hy;closeWP();
      if(k==='opt')return hyphDlg();if(k==='man'){hyphSet({auto:false});return hyphManual();}hyphSet({auto:k==='auto'});});
    if(wp)wp.classList.add('hym');
  }
  function hyphDlg(){
    const h={...HY,...cfg.hyph},ck=(c,on,t)=>`<label><input type="checkbox" class="${c}"${on?' checked':''}>${t}</label>`;
    const d=dlg('<div class="hyh">Pemenggalan Kata<span><b data-h="q">?</b><b data-h="x">✕</b></span></div>',`<div class="hyd">${ck('a',h.auto,'Penggal kata dokumen secara otomatis')}${ck('c',h.caps,'Penggal kata dalam HURUF BESAR')}
<label class="off">Zona pemenggalan:<input type="text" value="${h.zone} cm" disabled></label>
<label>Batasi tanda hubung berurutan:<input type="text" class="l" inputmode="numeric" value="${h.limit||'Tanpa batas'}"><span class="hysp"><button type="button" class="st" data-d="1">▲</button><button type="button" class="st" data-d="-1">▼</button></span></label></div>`,()=>hyphSet(read()));
    const q=s=>d.querySelector(s),num=()=>Math.max(0,parseInt(q('.l').value)||0);
    const read=()=>({auto:q('.a').checked,caps:q('.c').checked,limit:num()});
    d.querySelectorAll('.st').forEach(b=>b.onclick=e=>{e.preventDefault();q('.l').value=Math.max(0,num()+ +b.dataset.d)||'Tanpa batas';});
    q('[data-h=x]').onclick=()=>d.remove();q('[data-h=q]').onclick=()=>toast('Pemenggalan memecah kata panjang di ujung baris dengan tanda hubung');
    const m=document.createElement('button');m.textContent='Manual…';m.style.marginRight='auto';q('.dbt').prepend(m);
    m.onclick=()=>{hyphSet({...read(),auto:false});d.remove();hyphManual();};
  }
  /* usulkan suku kata (aturan dasar bahasa Indonesia) */
  function suku(w){
    const s=w.replace(/(ng|ny|sy|kh)/gi,m=>m[0]+'\u0001'),re=/([aiueo])(?=[^aiueo\u0001]\u0001?[aiueo])|([aiueo]\u0001?[^aiueo\u0001]\u0001?)(?=[^aiueo\u0001]\u0001?[aiueo])/gi;
    const p=s.replace(re,'$&-').replace(/\u0001/g,(m,i)=>'\u0002').split('-');let n=0;
    return p.map(x=>{const t=w.substr(n,x.length);n+=x.length;return t;}).join('-');
  }
  function hyphManual(){
    const list=[],tw=document.createTreeWalker(page,NodeFilter.SHOW_TEXT);let t;
    while((t=tw.nextNode()))if(!t.parentElement.closest('[contenteditable=false]'))list.push(t);
    let i=0,re=/[A-Za-z\u00ad]{5,}/g,lastTop=null,lastBlock=null;const caps=({...HY,...cfg.hyph}).caps;
    const next=()=>{
      for(;i<list.length;i++,re.lastIndex=0){
        const n=list[i],bl=n.parentElement.closest('p,li,h1,h2,h3,td,div');let m;
        const words=/[^\s]+/g;words.lastIndex=re.lastIndex;
        while((m=words.exec(n.data))){
          re.lastIndex=words.lastIndex;const r=document.createRange();r.setStart(n,m.index);r.setEnd(n,m.index+1);
          const top=r.getBoundingClientRect().top,wrapped=bl===lastBlock&&top>lastTop+4;lastTop=top;lastBlock=bl;
          const x=/[A-Za-z]{5,}/.exec(m[0]);
          if(!wrapped||!x||m[0].includes('\u00ad')||(!caps&&x[0]===x[0].toUpperCase()))continue;
          const sug=suku(x[0]);if(sug.includes('-'))return ask(n,m.index+x.index,x[0],sug);
        }
      }
      toast('Pemenggalan manual selesai');
    };
    const ask=(n,at,word,sug)=>{
      let ok=false;
      const d=dlg('Pemenggalan Manual',`<label>Penggal di:<input type="text" class="w" value="${sug}" style="width:220px!important;max-width:100%"></label>`,x=>{
        const parts=x.querySelector('.w').value.split('-');
        if(parts.join('')!==word){toast('Hanya tanda hubung yang boleh diubah');return false;}
        let p=at;parts.slice(0,-1).forEach(s=>{p+=s.length;n.insertData(p,'\u00ad');p++;});
        re.lastIndex=p+parts[parts.length-1].length;ok=true;page.dispatchEvent(new Event('input',{bubbles:true}));setTimeout(next);},'Ya');
      const no=document.createElement('button');no.textContent='Tidak';d.querySelector('.ok').after(no);
      no.onclick=()=>{d.remove();setTimeout(next);};
    };
    next();
  }
  function openDD(btn){
    const n=btn.dataset.dd,sl=$(`[data-s=${n}]`);if(!sl)return;
    if(n==='tbw'){
      openWP(btn,`<div class="bsl bwl">${[...sl.options].map((o,i)=>`<div class="mi${i===sl.selectedIndex?' cur':''}" data-i="${i}">${weightPreview(o.value)}</div>`).join('')}</div>`,e=>{
        const m=e.target.closest('.mi');if(!m)return;sl.selectedIndex=+m.dataset.i;closeWP();sl.dispatchEvent(new Event('change',{bubbles:true}));ddSync(n);});
      return;
    }
    if(n==='tbs'){
      openWP(btn,`<div class="bsl">${[...sl.options].map((o,i)=>`<div class="mi${i===sl.selectedIndex?' cur':''}" data-i="${i}" title="${o.text}"><span>${BSTYLES.preview(o.value)}</span></div>`).join('')}</div>`,e=>{
        const m=e.target.closest('.mi');if(!m)return;sl.selectedIndex=+m.dataset.i;closeWP();sl.dispatchEvent(new Event('change',{bubbles:true}));ddSync(n);});
      const c=wp&&wp.querySelector('.cur');if(c)c.scrollIntoView({block:'nearest'});return;
    }
    if(n==='margin')return marginMenu(btn,sl);
    if(n==='cstyle'){
      openWP(btn,CSTY.map(([k,ed],i)=>`<div class="mi cst${k===cstyle?' cur':''}" data-i="${i}"><span><b>${k}</b>${ed}</span></div>`).join(''),e=>{
        const m=e.target.closest('.mi');if(!m)return;sl.selectedIndex=+m.dataset.i;closeWP();sl.dispatchEvent(new Event('change',{bubbles:true}));ddSync(n);});
      const c=wp&&wp.querySelector('.cur');if(c)c.scrollIntoView({block:'nearest'});return;
    }
    if(n==='addtxt'){
      /* seperti Word: tanda centang pada tingkat paragraf di kursor */
      const t=((blocks()[0]||{}).tagName||'').toLowerCase(),cur=/^h[1-3]$/.test(t)?t:/^h\d$/.test(t)?'':'p';
      openWP(btn,[...sl.options].map((o,i)=>`<div class="mi" data-i="${i}"><i class="ck${o.value===cur?' on':''}">${o.value===cur?'✓':''}</i><span>${o.text}</span></div>`).join(''),e=>{
        const m=e.target.closest('.mi');if(!m)return;sl.selectedIndex=+m.dataset.i;closeWP();sl.dispatchEvent(new Event('change',{bubbles:true}));});
      return;
    }
    if(n==='orient')return orientMenu(btn,sl);
    if(n==='pgsize')return sizeMenu(btn,sl);
    if(n==='cols')return colMenu(btn,sl);
    if(n==='brk')return brkMenu(btn,sl);
    if(n==='ln')return lnMenu(btn,sl);
    if(n==='hyph')return hyphMenu(btn);
    const rs=sl.hasAttribute('data-r'),cur=sl.selectedIndex,isF=n==='font';
    const html=[...sl.options].map((o,i)=>rs&&i===0?'':`<div class="mi${!rs&&i===cur?' cur':''}" data-i="${i}"${isF?` style="font-family:'${o.text}'"`:''}><span>${esc(o.text)}</span>${!rs&&i===cur?'<b>✓</b>':''}</div>`).join('');
    openWP(btn,html,e=>{const m=e.target.closest('.mi');if(!m)return;
      sl.selectedIndex=+m.dataset.i;closeWP();sl.dispatchEvent(new Event('change',{bubbles:true}));ddSync(n);});
  }
  /* warna font Beranda: susunan menu seperti Word (Otomatis, Tema, Standar, Lainnya, Gradasi) */
  const fTint=(c,t)=>'#'+[1,3,5].map(i=>{const v=parseInt(c.substr(i,2),16);return Math.round(t>0?v+(255-v)*t:v*(1+t)).toString(16).padStart(2,'0');}).join('');
  /* warna teks di kursor (#rrggbb), dipakai sebagai dasar gradasi */
  const curColor=d=>{const m=String(document.queryCommandValue('foreColor')).match(/\d+/g);return m&&m.length>2?'#'+m.slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join(''):d;};
  function fontColorMenu(el,inp){
    const cur=curColor(inp.value),base=gradBase(cur);
    const has=!!selGradient();
    const gm='<button type="button" class="fit" data-gm="1" aria-expanded="false"><i class="sw" style="background:linear-gradient(135deg,#fff,#666)"></i>Gradasi<b>▸</b></button>';
    const html=WordPal({attr:c=>`data-c="${c}"`,auto:{attr:'data-c="#000000"'},more:WordPalMore('data-m="1"')+gm});
    /* submenu di samping baris "Gradasi"; di layar sempit menumpang di tepi kanan */
    const flyout=async b=>{
      const old=wp.querySelector('.fgm');
      if(old){old.remove();b.setAttribute('aria-expanded','false');return;}
      await lib('textfx',()=>window.WordFx);if(!wp||!wp.contains(b)||wp.querySelector('.fgm'))return;
      const f=document.createElement('div');f.className='wpop fgm';f.innerHTML=gradSub(base,has);wp.appendChild(f);rapikanSub(f);b.setAttribute('aria-expanded','true');
      const vh=barTop();f.style.maxHeight=(vh-8)+'px';f.style.overflowY='auto';
      const m=wp.getBoundingClientRect(),r=b.getBoundingClientRect(),w=f.offsetWidth,h=f.offsetHeight,vw=document.documentElement.clientWidth;
      f.style.left=Math.max(4,m.right+w<=vw-4?m.right:m.left-w>=4?m.left-w:vw-w-4)+'px';
      const side=m.right+w<=vw-4||m.left-w>=4;
      f.style.top=Math.max(4,Math.min(side?r.top:r.bottom,vh-h-4))+'px';
    };
    openWP(el,html,async e=>{const b=e.target.closest('[data-c],[data-m],[data-g],[data-gm],[data-gx]');if(!b)return;
      if(b.dataset.gm)return flyout(b);
      closeWP();
      if(b.dataset.gx){await lib('textfx',()=>window.WordFx);gradPane(cur);}
      else if(b.dataset.g!==undefined){await lib('textfx',()=>window.WordFx);fxApplyText({tgr:b.dataset.g});}
      else if(b.dataset.c){inp.value=b.dataset.c;inp.dispatchEvent(new Event('input',{bubbles:true}));}else WordColorDlg(inp);});
  }
  /* isi submenu "Gradasi": dipakai warna font Beranda dan Isi Teks; full = baris "Gradasi lainnya" */
  function gradSub(base,has,full=true){
    const end=fTint(base,.7);
    return `<div class="pl">Tanpa Gradasi</div><div class="fgr"><button type="button" data-g="" class="${has?'':'on'}" title="Tanpa Gradasi" aria-label="Tanpa Gradasi"><i style="background:${base}"></i></button></div>
<div class="pl">Variasi</div><div class="fgr">${FVAR.map(([type,a,x,y],n)=>{const g={type,deg:a,x,y,stops:[{c:base,p:0,t:0,b:0},{c:end,p:100,t:0,b:0}]};return `<button type="button" data-g="${WordFx.gradStr(g)}" title="Variasi ${n+1}" aria-label="Variasi ${n+1}"><i style="background:${WordFx.gradCss(g)}"></i></button>`;}).join('')}</div>`+
      (full?'<button type="button" class="fit more" data-gx="1"><i class="sw" style="background:linear-gradient(135deg,#fff,#666)"></i>Gradasi lainnya…</button>':'');
  }
  /* dasar gradasi: hitam/gelap diganti abu agar variasinya terlihat (sama seperti Word) */
  const gradBase=c=>Math.max(...[1,3,5].map(i=>parseInt(c.substr(i,2),16)))<48?'#999999':c;
  /* variasi gradasi seperti Word: [jenis, sudut CSS, pusat x, pusat y] */
  const FVAR=[['lin',135],['lin',180],['lin',225],['rad',0,100,100],['rad',0,0,100],['lin',90],['rad',0,50,50],['lin',270],['rad',0,100,0],['rad',0,0,0],['lin',45],['lin',0],['lin',315]];
  /* gradasi pertama di dalam blok / di kursor */
  function selGradient(){
    const s=getSelection();if(!s.rangeCount||!page.contains(s.anchorNode))return '';const r=s.getRangeAt(0);
    const x=[...page.querySelectorAll('[data-tgr]')].find(x=>r.intersectsNode(x));return x?x.dataset.tgr:'';
  }
  /* ===== Gradasi lainnya: panel Format Efek Teks untuk isi teks ===== */
  function gradPane(color,sh){
    const G=window.WordFx,was=sh?sh.dataset.tc:selGradient(),ST=(c,p)=>({c,p,t:0,b:0});
    const PRE=[['Terang',[ST(color,0),ST(fTint(color,.75),100)]],['Gelap',[ST(fTint(color,.45),0),ST(fTint(color,-.5),100)]],
      ['Pelangi',[ST('#ff0000',0),ST('#ffc000',25),ST('#00b050',50),ST('#0070c0',75),ST('#7030a0',100)]],
      ['Emas',[ST('#bf8f00',0),ST('#ffe699',50),ST('#bf8f00',100)]],['Perak',[ST('#7f7f7f',0),ST('#f2f2f2',50),ST('#7f7f7f',100)]],['Senja',[ST('#7030a0',0),ST('#ff0000',50),ST('#ffc000',100)]]];
    const g=G.gradParse(was)||{type:'lin',deg:180,x:50,y:50,stops:PRE[0][1].map(s=>({...s}))};
    let mode='grad',sel=0,solid=color;
    const made=sh?[]:(focus(),fxApplyText({tgr:G.gradStr(g)}));if(!made)return;
    const entry=sh?null:fxU[fxU.length-1],spans=made.filter(n=>n.nodeType===1),sm=getSelection().rangeCount?getSelection().getRangeAt(0).cloneRange():null;
    const ov=document.createElement('div'),el=document.createElement('div');ov.className='fxov';el.className='cfp pop grp';el.setAttribute('role','dialog');el.setAttribute('aria-label','Format Efek Teks');ov.appendChild(el);$('.wd').appendChild(ov);
    const num=(k,l,v,min,max)=>`<div class="cfr"><span>${l}</span><input type="range" data-n="${k}" min="${min}" max="${max}" value="${v}" aria-label="${l}"><input type="number" data-n="${k}" min="${min}" max="${max}" value="${v}" aria-label="${l}"></div>`;
    const clr=(k,l,v)=>`<div class="cfr"><span>${l}</span><button type="button" class="fdclr" data-clr="${k}" aria-label="${l}"><i style="background:${v}"></i><span></span><b>▾</b></button></div>`;
    const opt=(list,v)=>list.map(([a,t])=>`<option value="${a}"${String(a)===String(v)?' selected':''}>${t}</option>`).join('');
    const dirs=()=>g.type==='lin'?[135,180,225,90,270,45,0,315].map(a=>['lin',a,50,50]):[[100,100],[0,100],[50,50],[100,0],[0,0]].map(([x,y])=>['rad',0,x,y]);
    /* palet warna: sama susunannya dengan panel efek teks di Gaya */
    const pick=(b,cur,done)=>{const set=v=>{closeWP();done(v);};
      openWP(b,WordPal({attr:c=>`data-v="${c}"`,cur,auto:{attr:'data-v="#000000"'},more:WordPalMore('data-more="1"')}),e=>{
        const t=e.target.closest('[data-v],[data-more]');if(!t)return;if(t.dataset.v)return set(t.dataset.v);
        closeWP();const inp=document.createElement('input');inp.type='color';inp.value=cur;inp.oninput=()=>set(inp.value);WordColorDlg(inp);});};
    /* terapkan ke teks terpilih dan contoh */
    const paint=()=>{
      if(sh)shapeSet(sh,{tc:mode==='grad'?G.gradStr(g):solid});
      for(const s of spans){const d=fxData(s);if(mode==='grad')d.tgr=G.gradStr(g);else{delete d.tgr;s.style.color=solid;}fxPaint(s,d);}
      const pv=el.querySelector('.fxpv span'),s=spans[0],big=';font-size:28px;margin:0;text-indent:0;display:inline-block';
      if(pv&&s)pv.style.cssText=s.style.cssText+big;
      else if(pv&&sh){pv.style.cssText='';Object.entries(mode==='grad'?G.style({tgr:G.gradStr(g)}):{color:solid}).forEach(([k,v])=>pv.style.setProperty(k,v));pv.style.cssText+=big;}
      const tr=el.querySelector('.gtrk');if(tr)tr.style.background=G.gradCss({...g,type:'lin',deg:90});
      el.querySelectorAll('.gstp').forEach(h=>{const t=g.stops[+h.dataset.i];h.style.left=t.p+'%';h.style.setProperty('--c',t.c);h.classList.toggle('on',+h.dataset.i===sel);});
    };
    const draw=()=>{const y=el.querySelector('.cfb')?.scrollTop||0,s=g.stops[sel];
      const preset=PRE.findIndex(([,l])=>G.gradStr({...g,stops:l})===G.gradStr(g));
      el.innerHTML=`<div class="cfh"><h3>Format Efek Teks</h3><button type="button" data-x aria-label="Batal">✕</button></div>
<div class="cfi"><button type="button" class="on" title="Isi teks" aria-label="Isi teks"><svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M6 16l6-13 6 13 M8.5 11h7"/><path d="M4 21h16" stroke-width="3"/></svg></button></div>
<div class="fxpv"><span>Teks Contoh</span></div><div class="cfb"><details open><summary>ISI TEKS</summary>
${[['solid','Isi solid'],['grad','Isi gradasi']].map(([v,t])=>`<label class="cfr rd"><input type="radio" name="gr-fill" data-r value="${v}"${v===mode?' checked':''}><span>${t}</span></label>`).join('')}
${mode==='solid'?clr('solid','Warna',solid):`<div class="cfr"><span>Preset</span><select data-p="pre">${preset<0?'<option value="-1" selected hidden>Kustom</option>':''}${opt(PRE.map(([t],i)=>[i,t]),preset)}</select></div>
<div class="cfr"><span>Jenis</span><select data-p="type">${opt([['lin','Linear'],['rad','Radial']],g.type)}</select></div>
<div class="cfr"><span>Arah</span></div><div class="gdir">${dirs().map(([type,a,x,yy],n)=>{const on=type==='lin'?g.deg===a:g.x===x&&g.y===yy;return `<button type="button" data-d="${a} ${x} ${yy}" class="${on?'on':''}" aria-label="Arah ${n+1}" aria-pressed="${on}"><i style="background:${G.gradCss({type,deg:a,x,y:yy,stops:[ST('#555555',0),ST('#eeeeee',100)]})}"></i></button>`;}).join('')}</div>
${g.type==='lin'?num('deg','Sudut (°)',(g.deg+270)%360,0,359):''}
<div class="cfr"><span>Titik gradasi</span><span class="gbt"><button type="button" data-add title="Tambah titik gradasi" aria-label="Tambah titik gradasi">+</button><button type="button" data-del title="Hapus titik gradasi" aria-label="Hapus titik gradasi"${g.stops.length<3?' disabled':''}>−</button></span></div>
<div class="gbar"><div class="gtrk"></div>${g.stops.map((_,i)=>`<button type="button" class="gstp" data-i="${i}" aria-label="Titik ${i+1}"></button>`).join('')}</div>
${clr('stop','Warna',s.c)}${num('p','Posisi (%)',s.p,0,100)}${num('t','Transparansi (%)',s.t,0,100)}${num('b','Kecerahan (%)',s.b,-100,100)}`}
</details></div><div class="fxft"><button type="button" data-ok>OK</button></div>`;
      el.querySelector('.cfb').scrollTop=y;paint();};
    const end=ok=>{closeWP();ov.remove();
      if(sh){if(!ok)shapeSet(sh,{tc:was||'#ffffff'});shapeDone();return;}
      if(ok)entry.after=page.innerHTML;else{page.innerHTML=entry.before;fxU.pop();}
      focus();if(ok&&sm){const s=getSelection();s.removeAllRanges();s.addRange(sm);}else caretSet(entry.cb);
      page.dispatchEvent(new Event('input',{bubbles:true}));refresh();};
    el.addEventListener('input',e=>{e.stopPropagation();const k=e.target.dataset.n;if(!k||e.target.value==='')return;
      const v=Math.max(+e.target.min,Math.min(+e.target.max,Math.round(+e.target.value)));
      if(k==='deg')g.deg=(v+90)%360;else g.stops[sel][k]=v;
      el.querySelectorAll(`[data-n="${k}"]`).forEach(x=>{if(x!==e.target)x.value=v;});paint();});
    el.addEventListener('change',e=>{const t=e.target;e.stopPropagation();
      if('r' in t.dataset)mode=t.value;
      else if(t.dataset.p==='pre'){g.stops=PRE[+t.value][1].map(s=>({...s}));sel=0;}
      else if(t.dataset.p==='type'){g.type=t.value;g.x=g.y=50;g.deg=180;}
      else return;
      draw();});
    el.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;
      if('x' in b.dataset)return end(false);if('ok' in b.dataset)return end(true);
      if(b.dataset.d){[g.deg,g.x,g.y]=b.dataset.d.split(' ').map(Number);return draw();}
      if('add' in b.dataset){const l=[...g.stops].sort((a,c)=>a.p-c.p),cur=g.stops[sel],i=l.indexOf(cur),nx=l[i+1]||l[i-1];
        g.stops.push({...cur,p:Math.round((cur.p+nx.p)/2)});sel=g.stops.length-1;return draw();}
      if('del' in b.dataset){if(g.stops.length>2){g.stops.splice(sel,1);sel=0;draw();}return;}
      const k=b.dataset.clr;if(k)pick(b,k==='solid'?solid:g.stops[sel].c,c=>{if(k==='solid')solid=c;else g.stops[sel].c=c;draw();});});
    /* geser titik gradasi dan judul panel */
    const place=(x,y)=>{const wd=$('.wd'),W=wd.clientWidth,H=wd.clientHeight;el.style.left=Math.max(0,Math.min(W-el.offsetWidth,x))+'px';el.style.top=Math.max(0,Math.min(H-200,y))+'px';el.style.height=(H-parseFloat(el.style.top)-8)+'px';};
    el.addEventListener('pointerdown',e=>{
      const h=e.target.closest('.gstp'),t=e.target.closest('.cfh');if(!h&&(!t||e.target.closest('button')))return;
      e.preventDefault();el.setPointerCapture(e.pointerId);
      let move;
      if(h){sel=+h.dataset.i;const bar=el.querySelector('.gtrk').getBoundingClientRect(),x0=e.clientX;let moved=false;
        move=m=>{if(!moved&&Math.abs(m.clientX-x0)<4)return;moved=true;g.stops[sel].p=Math.max(0,Math.min(100,Math.round((m.clientX-bar.left)/bar.width*100)));paint();};}
      else{const dx=e.clientX-el.offsetLeft,dy=e.clientY-el.offsetTop;move=m=>place(m.clientX-dx,m.clientY-dy);}
      const up=()=>{el.removeEventListener('pointermove',move);el.removeEventListener('pointerup',up);el.removeEventListener('pointercancel',up);if(h)draw();};
      el.addEventListener('pointermove',move);el.addEventListener('pointerup',up);el.addEventListener('pointercancel',up);});
    draw();const wd=$('.wd');place((wd.clientWidth-el.offsetWidth)/2,wd.clientHeight*.22);
  }
  /* warna polos menggantikan gradasi pada teks yang diblok */
  function dropGradient(){
    const s=getSelection();if(!s.rangeCount||s.isCollapsed)return;const r=s.getRangeAt(0);
    if([...page.querySelectorAll('[data-tgr]')].some(x=>r.intersectsNode(x)))fxApplyText({tgr:''});
  }
  function openCP(el){
    const inp=el.querySelector('input'),k=el.dataset.cp;
    if(k==='color')return fontColorMenu(el,inp);
    const hl=k==='hilite';
    const html=WordPal({attr:c=>`data-c="${c}"`,cur:k==='tbc'&&inp.value!=='#000000'?inp.value:'',auto:hl?null:{attr:'data-c="#000000"',on:k==='tbc'&&inp.value==='#000000'},none:hl?{attr:'data-none="1"'}:null,more:WordPalMore('data-m="1"')});
    openWP(el,html,e=>{const b=e.target.closest('[data-c],[data-m],[data-none]');if(!b)return;closeWP();
      if(b.dataset.none)exec('hiliteColor','transparent');
      else if(b.dataset.c){inp.value=b.dataset.c;inp.dispatchEvent(new Event('input',{bubbles:true}));}else WordColorDlg(inp);});
  }
  root.addEventListener('click',e=>{const d=e.target.closest('.dd'),c=e.target.closest('.clr');if(d)openDD(d);else if(c&&!e.target.closest('input'))openCP(c);});
  const wpDown=e=>{if(!root.isConnected){document.removeEventListener('pointerdown',wpDown,true);return;}
    if(!wp||wp.contains(e.target)||(wp._o&&wp._o.contains(e.target)))return;closeWP();};
  document.addEventListener('pointerdown',wpDown,true);
  $$('.ribbon').forEach(r=>r.addEventListener('scroll',closeWP,{passive:true}));
  root.addEventListener('mousedown',e=>{if(e.target.closest('.b,.sty,.tab,.status button,.clr,.wpop'))e.preventDefault();});
  /* sentuhan di baris tab langsung menutup menu Berkas, walau jari sedikit bergeser (tanpa event click) */
  let menuClosedAt=0;
  root.addEventListener('pointerdown',e=>{if(!menu.hidden&&e.target.closest('.tabs')&&!e.target.closest('[data-a=menu]')){menu.hidden=true;menuClosedAt=Date.now();}},true);
  root.addEventListener('click',e=>{
    const fileOpen=!menu.hidden||Date.now()-menuClosedAt<700;if(!e.target.closest('.menu,[data-a=menu]'))menu.hidden=true;  /* klik di luar menu Berkas = tutup */
    const t=e.target.closest('[data-a],[data-tab]');if(!t)return;
    if(t.dataset.tab){
      if(!t.classList.contains('tab'))return;  /* tab di dalam dialog diurus dialognya sendiri */
      const small=matchMedia('(max-width:700px),(max-height:500px)').matches,wd=$('.wd');
      if(small&&!fileOpen&&t.classList.contains('on')&&!wd.classList.contains('rc')){wd.classList.add('rc');t.classList.remove('on');return;}  /* ketuk tab aktif = ciutkan pita */
      wd.classList.remove('rc');
      $$('.tab[data-tab]').forEach(x=>x.classList.toggle('on',x===t));$$('[data-pane]').forEach(p=>p.hidden=p.dataset.pane!==t.dataset.tab);return;}
    const[k,v]=t.dataset.a.split(':');curAnchor=t;
    {const ae=document.activeElement;if(ae&&ae.matches&&ae.matches('.ribbon input')&&k!=='menu')ae.blur();}
    if(mac)mac.recCmd(t.dataset.a);
    if(bgr&&bgr.before(k)){menu.hidden=true;return;}
    if(CMDS.has(k)){if(k.startsWith('justify'))blocks().forEach(b=>b.style.textAlignLast='');exec(k);}else if(acts[k])acts[k](v);
    if(k!=='menu')menu.hidden=true;
  });
  const rvWeb=q=>{const w=String(getSelection()).trim().slice(0,80);if(!w)return toast('Blok kata terlebih dahulu');window.open('https://www.google.com/search?q='+encodeURIComponent(q+w),'_blank');};
  const onSel=e=>{const s=e.target.dataset&&e.target.dataset.s;if(!s||(e.type==='input'&&(e.target.tagName==='SELECT'||e.target.type==='number')))return;
    if(mac)mac.recSel(s,e.target.value);
    sels[s](e.target.value);if(e.target.tagName==='SELECT'&&e.target.hasAttribute('data-r'))e.target.selectedIndex=0;
    if(e.target.type==='color')e.target.previousElementSibling.style.borderBottomColor=e.target.value;};
  root.addEventListener('change',onSel);root.addEventListener('input',onSel);
  /* grup Paragraf: nilai diterapkan saat selesai diketik (change) atau lewat panah */
  const pnSet=(i,n)=>{if(i.dataset.min!==undefined)n=Math.max(+i.dataset.min,n);i.value=+n.toFixed(2)+' '+i.dataset.u;};
  const pnStep=(i,d)=>{if(i.disabled)return;pnSet(i,(pnNum(i.value)||0)+d*i.dataset.step);i.dispatchEvent(new Event('change',{bubbles:true}));};
  $$('.pnb input').forEach(i=>{
    let last=i.value;
    i.addEventListener('focus',()=>{last=i.value;i.select();});
    i.addEventListener('input',e=>e.stopPropagation());
    i.addEventListener('change',()=>{const n=pnNum(i.value);if(isNaN(n))i.value=last;else{pnSet(i,n);last=i.value;}});
    i.addEventListener('keydown',e=>{const d={ArrowUp:1,ArrowDown:-1}[e.key];if(d){e.preventDefault();pnStep(i,d);}else if(e.key==='Enter')i.blur();});
  });
  $$('.pnsp button').forEach(b=>{
    b.addEventListener('mousedown',e=>e.preventDefault());
    b.addEventListener('click',e=>{e.preventDefault();pnStep(b.closest('.pnb').querySelector('input'),+b.dataset.d);});
  });
  $('.desk').addEventListener('mousedown',()=>menu.hidden=true);
  $('.zr').oninput=e=>{autoFit=false;setZoom(+e.target.value);};
  if(window.ResizeObserver){let rt=0;new ResizeObserver(()=>{clearTimeout(rt);rt=setTimeout(()=>{if(!root.isConnected)return;if(autoFit)fit();},80);}).observe(desk);}
  fin.onchange=()=>{if(fin.files[0])openFile(fin.files[0]).then(()=>{mark();check();});fin.value='';};
  $('.img').onchange=e=>{const f=e.target.files[0];if(!f)return;const r=new FileReader();r.onload=()=>{exec('insertHTML',`<img src="${r.result}" data-wrap="in" data-new="1">`);
    const o=page.querySelector('img[data-new]');if(!o)return;delete o.dataset.new;
    const dw=store.get('dwrapP','in');if(dw!=='in')o.decode().catch(()=>{}).then(()=>{setWrap(o,dw);shapeDone();});};r.readAsDataURL(f);e.target.value='';};
  page.addEventListener('click',e=>{if(e.target.closest&&e.target.closest('.eq'))eqLoad().then(c=>c.tap(e)).catch(eqFail);});
  page.addEventListener('input',stats);
  page.addEventListener('keyup',refresh);
  /* ===== Kuas format: mouse = terapkan saat tombol dilepas; sentuh = terapkan lewat bilah ===== */
  let ptr='mouse',pbar=null,prange=null;
  root.addEventListener('pointerdown',e=>{ptr=e.pointerType||'mouse';},true);
  const painterMark=v=>$$('[data-a=painter]').forEach(b=>b.classList.toggle('on',v));
  function painterOff(){painting=null;prange=null;pbar?.remove();pbar=null;painterMark(false);}
  /* tepat di bawah pita yang sedang tampil (atau baris tab kalau pita diciutkan) */
  function painterPos(){if(!pbar)return;const r=$$('.ribbon').find(x=>x.offsetHeight)||$('.tabs');pbar.style.top=(r.offsetTop+r.offsetHeight)+'px';}
  root.addEventListener('click',()=>setTimeout(painterPos));addEventListener('resize',painterPos);
  function painterOn(){
    painterMark(true);prange=null;
    if(ptr==='mouse'||!touchOn()){toast('Pilih teks untuk menerapkan format');return;}
    pbar=document.createElement('div');pbar.className='pntbar';
    pbar.innerHTML='<span>Blok teks tujuan</span><button type="button" data-p="ok">Terapkan</button><button type="button" data-p="x">Batal</button>';
    pbar.addEventListener('mousedown',e=>e.preventDefault());
    pbar.addEventListener('click',e=>{const k=e.target.dataset.p;if(k==='x')painterOff();else if(k==='ok')painterApply();});
    $('.wd').appendChild(pbar);painterPos();
  }
  /* simpan seleksi terakhir, jaga-jaga kalau ketukan pada bilah menghilangkan blok */
  const painterSel=()=>{if(!root.isConnected){document.removeEventListener('selectionchange',painterSel);return;}
    if(!painting)return;const s=getSelection();if(s.rangeCount&&page.contains(s.anchorNode))prange=s.isCollapsed?null:s.getRangeAt(0).cloneRange();};
  document.addEventListener('selectionchange',painterSel);
  function painterApply(){
    const p=painting;if(!p)return;const s=getSelection();
    if((s.isCollapsed||!page.contains(s.anchorNode))&&prange){s.removeAllRanges();s.addRange(prange);}
    if(s.isCollapsed||!page.contains(s.anchorNode)){toast('Blok dulu teks tujuannya');return;}
    painterOff();
    ['bold','italic','underline'].forEach(c=>{if(document.queryCommandState(c)!==p[c])exec(c);});
    exec('fontName',p.font);setSize(p.size);if(p.color)exec('foreColor',p.color);if(p.fx)fxApplyText({to:'',tow:'',tod:'',tsh:'',trf:'',tgl:'',tgr:'',...p.fx});
  }
  page.addEventListener('mouseup',()=>{refresh();if(painting&&(ptr==='mouse'||!touchOn())&&!getSelection().isCollapsed)painterApply();});
  root.addEventListener('keydown',e=>{if(e.key==='Escape'&&painting)painterOff();});
  page.addEventListener('keydown',e=>{if(e.key==='Tab'){e.preventDefault();if(liAt()){exec(e.shiftKey?'outdent':'indent');}else{WordPara.insertTab();WordPara.layout(page,STYX.tabsOf);page.dispatchEvent(new Event('input',{bubbles:true}));}}});
  /* hapus tab secara manual: bawaan Chrome ikut membuang paragraf yang jadi kosong */
  page.addEventListener('beforeinput',e=>{if(e.inputType!=='deleteContentBackward')return;const g=getSelection();if(!g.isCollapsed||!g.rangeCount)return;
    let n=g.anchorNode,i=g.anchorOffset;
    if(n.nodeType===3){if(i>0)return;while(n!==page&&!n.previousSibling)n=n.parentNode;n=n.previousSibling;}else n=n.childNodes[i-1];
    while(n&&n.nodeType===3&&!n.length)n=n.previousSibling;
    if(!n||n.nodeType!==1||!n.classList.contains('wtab'))return;
    e.preventDefault();const b=n.parentElement.closest('p,h1,h2,h3,li,blockquote,td,div'),r=document.createRange();r.setStartBefore(n);r.collapse(true);n.remove();
    if(b&&b!==page&&!b.textContent&&!b.querySelector('br,img,.wtab')){b.appendChild(document.createElement('br'));r.setStart(b,0);r.collapse(true);}
    g.removeAllRanges();g.addRange(r);page.dispatchEvent(new Event('input',{bubbles:true}));});
  let tabRaf=0;page.addEventListener('input',()=>{cancelAnimationFrame(tabRaf);tabRaf=requestAnimationFrame(()=>WordPara.layout(page,STYX.tabsOf));});
  lib('lists',()=>window.WordList).then(stats);
  root.addEventListener('keydown',e=>{
    if(e.altKey&&!e.ctrlKey&&!e.metaKey&&(e.key==='='||e.key==='+')){e.preventDefault();acts.eq();return;}
    if(!(e.ctrlKey||e.metaKey))return;const k=e.key.toLowerCase();
    if(k==='s'){e.preventDefault();saveDocx();}else if(k==='f'||k==='h'){e.preventDefault();showFind();}});
  f1.addEventListener('input',()=>{clearFind();showCount();});
  f1.addEventListener('keydown',e=>{if(e.key==='Enter')findNext();});

  /* ===== tab Tampilan ===== */
  const viewMarks=()=>{const on=(a,v)=>$$(`.ribbon [data-a="${a}"]`).forEach(b=>b.classList.toggle('on',v));
    on('ofmt',!$('.wd').classList.contains('onofmt'));on('ofirst',$('.wd').classList.contains('ofirst'));
    on('ruler',getComputedStyle($('.rbar')).display!=='none');on('vgrid',$('.wd').classList.contains('vgrid'));
    on('vnav',!$('.vnav').hidden);on('vsplit',!$('.vsplit').hidden);['print','web','outline','draft'].forEach(m=>on('vw:'+m,m===vmode));};
  const heads=()=>[...page.querySelectorAll('h1,h2,h3,h4,h5,h6')].filter(h=>!h.closest('.pgap')&&h.textContent.trim());
  function navFill(){
    const n=$('.vnav');if(n.hidden)return;const list=heads();
    n.innerHTML='<b>Navigasi</b>'+(list.length?'':'<p>Belum ada judul. Beri gaya Judul (Heading) pada teks agar muncul di sini.</p>');
    list.forEach(h=>{const b=document.createElement('button');b.type='button';b.textContent=h.textContent.trim();b.style.paddingLeft=(8+(+h.tagName[1]-1)*12)+'px';
      b.onclick=()=>{desk.scrollTop+=h.getBoundingClientRect().top-desk.getBoundingClientRect().top-12;};n.appendChild(b);});
  }
  function splitFill(){
    const sp=$('.vsplit');if(sp.hidden)return;const y=sp.scrollTop,x=sp.scrollLeft,c=sheet.cloneNode(true);
    c.querySelectorAll('[contenteditable]').forEach(e=>e.removeAttribute('contenteditable'));c.querySelectorAll('[id]').forEach(e=>e.removeAttribute('id'));
    c.querySelectorAll('.csel,.msel,.sel').forEach(e=>e.classList.remove('csel','msel','sel'));c.inert=true;
    sp.replaceChildren(c);sp.scrollTop=y;sp.scrollLeft=x;
  }
  let viewT=0;const viewWatch=new MutationObserver(()=>{clearTimeout(viewT);viewT=setTimeout(()=>{navFill();olApply();splitFill();},300);});
  viewWatch.observe(sheet,{subtree:true,childList:true,characterData:true,attributes:true});
  Object.assign(acts,{
    vw(m){vmode=m;const wd=$('.wd');['web','outline','draft'].forEach(k=>wd.classList.toggle('vw-'+k,k===m));autoFit=true;sched();setTimeout(()=>{fit();splitFill();},160);olTab(m==='outline');viewMarks();},
    vgrid(){$('.wd').classList.toggle('vgrid');viewMarks();},
    vnav(){$('.vnav').hidden=!$('.vnav').hidden;navFill();viewMarks();if(autoFit)setTimeout(fit,0);},
    vsplit(){const sp=$('.vsplit');sp.hidden=!sp.hidden;if(sp.hidden)sp.replaceChildren();else splitFill();viewMarks();},
    vna(){toast('Menu ini belum didukung di Android');},
    zoomdlg(){popMenu([['200','200%'],['150','150%'],['100','100%'],['75','75%'],['50','50%'],['fit','Lebar halaman'],['page','Satu halaman']],v=>acts.zoom(v));}
  });
  root.addEventListener('click',e=>{if(e.target.closest('.tab[data-tab=view]')){viewMarks();if(mac)mac.drawButtons();}});

  /* mode Hapus Latar Belakang (word/bgremove.js) */
  if(!document.getElementById('wd-bgr-css')){const s=document.createElement('style');s.id='wd-bgr-css';s.textContent=window.WordBgrCSS;document.head.appendChild(s);}
  bgr=window.WordBgRemove({root,wd:$('.wd'),page,paper,desk,toast,showTab,look,render:o=>picRender(o),done:picDone,getSel:()=>selObj});

  /* menu Pindah Jendela & Makro (word/macros.js) */
  if(!document.getElementById('wd-mac-css')){const s=document.createElement('style');s.id='wd-mac-css';s.textContent=window.WordMacroCSS;document.head.appendChild(s);}
  mac=window.WordMacro({root,wd:$('.wd'),page,exec,acts,sels,CMDS,setSel,openWP,closeWP,toast,getName:()=>name});
  Object.assign(acts,{macros(){mac.macros(curAnchor);},winsw(){mac.winsw(curAnchor);},mrun(n){mac.mrun(n);}});
  mac.drawButtons();

  /* ===== tab Kerangka ===== */
  const olHidden=document.createElement('style');$('.wd').appendChild(olHidden);
  const olShut=new WeakSet(),olOpen=new WeakSet();let olShow=0;
  const lvOf=e=>/^H[1-6]$/.test(e.tagName)?+e.tagName[1]:e.tagName==='P'&&+e.dataset.olvl||10;
  const olKids=()=>[...page.children].filter(e=>!e.classList.contains('pgap'));
  function olApply(){
    if(vmode!=='outline'){olHidden.textContent='';return;}
    const all=[...page.children],up=[],hide=[];
    all.forEach((e,i)=>{const l=lvOf(e);while(up.length&&up[up.length-1][0]>=l)up.pop();
      const shut=up.some(u=>olShut.has(u[1])),open=up.some(u=>olOpen.has(u[1]));
      if(shut||(olShow&&l>olShow&&!open))hide.push(`.wd.vw-outline .page>:nth-child(${i+1})`);
      if(l<10)up.push([l,e]);});
    const css=hide.length?hide.join(',')+'{display:none!important}':'';
    if(olHidden.textContent!==css)olHidden.textContent=css;
  }
  /* blok tingkat atas yang terkena kursor / blok teks */
  function olSel(){
    focus();const s=getSelection();if(!s.rangeCount||!page.contains(s.anchorNode))return[];
    const r=s.getRangeAt(0),top=n=>{while(n&&n.parentNode!==page)n=n.parentNode;return n;};
    const k=olKids(),a=k.indexOf(top(r.startContainer)),b=k.indexOf(top(r.endContainer));
    return a<0?[]:k.slice(a,Math.max(a,b)+1);
  }
  function olSync(){
    if(vmode!=='outline')return;const s=getSelection();let n=s.anchorNode;if(!n||!page.contains(n))return;
    while(n&&n.parentNode!==page)n=n.parentNode;const sl=$('[data-s=oll]');
    if(n&&n.nodeType===1){sl.value=lvOf(n);ddSync('oll');}
  }
  function olEdit(fn){
    const cb=(focus(),caretGet()),before=page.innerHTML;if(fn()===false)return;
    if(window.WordList)window.WordList.renumber(page);
    fxU.push({before,after:page.innerHTML,cb,ca:caretGet()});if(fxU.length>30)fxU.shift();fxR.length=0;
    stats();olApply();olSync();page.dispatchEvent(new Event('input',{bubbles:true}));
  }
  function olSet(target){
    const list=olSel();if(!list.length)return toast('Letakkan kursor pada paragraf dulu');
    if(!list.some(e=>/^(P|H[1-6])$/.test(e.tagName)))return toast('Tabel dan daftar tidak bisa diberi tingkat kerangka');
    olEdit(()=>{const s=getSelection(),an=s.anchorNode,ao=s.anchorOffset;let last=null,caret=null;
      list.forEach(e=>{if(!/^(P|H[1-6])$/.test(e.tagName))return;
        let l=target(lvOf(e),e);l=Math.max(1,Math.min(10,l));
        const x=document.createElement(l<=6?'h'+l:'p');
        [...e.attributes].forEach(a=>x.setAttribute(a.name,a.value));x.classList.remove('s-title','s-sub','s-nosp');delete x.dataset.olvl;
        if(l>6&&l<10)x.dataset.olvl=l;if(!x.className)x.removeAttribute('class');
        /* seperti gaya Judul di Word: ukuran, font, warna langsung dilepas */
        if(l<10)[x,...e.querySelectorAll('span,font')].forEach(el=>{['font-size','font-family','color','line-height'].forEach(q=>el.style.removeProperty(q));
          if(el.tagName==='FONT')['size','face','color'].forEach(q=>el.removeAttribute(q));if(!el.getAttribute('style'))el.removeAttribute('style');});
        while(e.firstChild)x.appendChild(e.firstChild);if(an===e)caret=x;e.replaceWith(x);last=x;});
      if(!last)return false;
      if(an&&an.isConnected&&page.contains(an))s.collapse(an,ao);else s.collapse(caret||last,0);
      lastRange=s.getRangeAt(0).cloneRange();});
  }
  /* geser: judul yang sedang diciutkan membawa isinya */
  function olMove(dir){
    const list=olSel();if(!list.length)return toast('Letakkan kursor pada paragraf dulu');
    const k=olKids(),shown=e=>getComputedStyle(e).display!=='none';
    let a=k.indexOf(list[0]),b=k.indexOf(list[list.length-1]);
    while(b+1<k.length&&!shown(k[b+1]))b++;
    let c=a-1;while(c>=0&&!shown(k[c]))c--;let d=b+1;
    if(dir<0?c<0:d>=k.length)return;
    if(dir>0){while(d+1<k.length&&!shown(k[d+1]))d++;}
    olEdit(()=>{const s=getSelection(),an=s.anchorNode,ao=s.anchorOffset,block=k.slice(a,b+1);
      if(dir<0)k[c].before(...block);else k[d].after(...block);
      if(an&&an.isConnected)s.collapse(an,ao);});
  }
  function olFold(open){
    const k=olKids(),list=olSel();if(!list.length)return toast('Letakkan kursor pada judul dulu');
    let i=k.indexOf(list[0]);while(i>=0&&lvOf(k[i])>9)i--;
    if(i<0)return toast('Belum ada judul di atas kursor');
    const h=k[i];if(open){olShut.delete(h);olOpen.add(h);}else{olOpen.delete(h);olShut.add(h);
      const s=getSelection();s.collapse(h,h.childNodes.length);lastRange=s.getRangeAt(0).cloneRange();}
    olApply();splitFill();
  }
  function olTab(on){
    const t=$('.tab[data-tab=outl]'),was=t.classList.contains('on');t.hidden=!on;
    if(on){showTab('outl',false);$('[data-s=oshow]').value=olShow||'';ddSync('oshow');}
    else if(was)showTab('view',false);
    olApply();olSync();
  }
  Object.assign(acts,{
    otop(){olSet(()=>1);},
    obody(){olSet(()=>10);},
    opro(){olSet((l,e)=>{if(l<10)return l-1;let p=e.previousElementSibling;while(p&&lvOf(p)>9)p=p.previousElementSibling;return p?lvOf(p):1;});},
    odem(){olSet((l,e)=>{if(l<10)return Math.min(9,l+1);let p=e.previousElementSibling;while(p&&lvOf(p)>9)p=p.previousElementSibling;return p?Math.min(9,lvOf(p)+1):1;});},
    oup(){olMove(-1);},odown(){olMove(1);},oexp(){olFold(true);},ocol(){olFold(false);},
    ofmt(){$('.wd').classList.toggle('onofmt');viewMarks();},
    ofirst(){$('.wd').classList.toggle('ofirst');viewMarks();},
    oclose(){acts.vw('print');showTab('view',false);}
  });
  Object.assign(sels,{
    oll(v){olSet(()=>+v);},
    oshow(v){olShow=+v;olKids().forEach(e=>{olShut.delete(e);olOpen.delete(e);});ddSync('oshow');olApply();splitFill();}
  });
  const olCaret=()=>{if(!root.isConnected){document.removeEventListener('selectionchange',olCaret);return;}olSync();};
  document.addEventListener('selectionchange',olCaret);
  $('[data-s=oll]').value=10;ddSync('oll');$('[data-s=oshow]').value='';ddSync('oshow');

  document.execCommand('styleWithCSS',false,true);
  $('[data-s=tbs]').value='solid';$('[data-s=tbw]').value='1';$('[data-s=font]').value='Calibri';$('[data-s=size]').value=11;$('[data-s=cstyle]').value=cstyle;$$('.dd.vl').forEach(b=>ddSync(b.dataset.dd));
  if(matchMedia('(max-width:700px),(max-height:500px)').matches){$('.wd').classList.add('rc');$$('.tab[data-tab]').forEach(x=>x.classList.remove('on'));}
  setName(opts.file?opts.file.name:'Dokumen1.docx');
  setContent('');apply();STYX.reset();
  applyDesign(store.get('design',{}));setSel('cstyle',cstyle);
  const tpl=!opts.file&&store.get('mgtpl',null);
  if(tpl){const el=document.createElement('style');el.className='mgcss';el.textContent=tpl.css;$('.wd').appendChild(el);applyDesign({ps:tpl.ps,lh:tpl.lh});D.mg=tpl.M;['nothm','noss'].forEach(k=>$('.wd').classList.toggle(k,!!tpl.M[k]));}
  begin();
}

window.Apps=window.Apps||{};
Apps.word={mount};
})();
