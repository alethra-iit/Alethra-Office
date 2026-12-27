/* Efek teks untuk teks biasa (di luar bentuk). Data disimpan di <span class="tfx" data-t*>; CSS diturunkan dari data.
   Mengekspos window.WordFx = {KEYS, style, xml, read}. */
(function(root){
'use strict';
/* to=warna garis, tow=tebal (pt), tod=putus-putus, tsh=bayangan, trf=pantulan 1-9, tgl=cahaya "#warna|pt", tgr=gradasi isi "lin|sudut CSS|titik" atau "rad|x y|titik"; titik = "#warna@posisi@transparansi@kecerahan,..." */
const KEYS=['to','tow','tod','tsh','trf','tgl','tgr'];
/* bayangan: [x,y,blur] dalam em */
const S=.07,SH={br:[S,S,.08],b:[0,S,.08],bl:[-S,S,.08],r:[S,0,.08],ctr:[0,0,.18],l:[-S,0,.08],tr:[S,-S,.08],t:[0,-S,.08],tl:[-S,-S,.08],
  intl:[S,S],int:[0,S],intr:[-S,S],inl:[S,0],inc:[0,0],inr:[-S,0],inbl:[S,-S],inb:[0,-S],inbr:[-S,-S],
  psul:[-.3,-.12,.1],psur:[.3,-.12,.1],psb:[0,.55,.12],psll:[-.22,.3,.14],pslr:[.22,.3,.14]};
const RF_END=[35,55,90],RF_DIST=[0,4,8];
const rf=v=>({dist:RF_DIST[Math.floor((v-1)/3)],end:RF_END[(v-1)%3]});
const hexOk=v=>/^#[0-9a-f]{6}$/i.test(v||'');
/* gradasi: {type:'lin'|'rad', deg, x, y, stops:[{c,p,t,b}]}; format lama "#a|#b|sudut" tetap terbaca */
function gradParse(v){
  let[type,dir,list]=(v||'').split('|');
  if(type&&type[0]==='#'){list=`${type}@0,${dir}@100`;dir=list&&(v.split('|')[2]||0);type='lin';}
  if(type!=='lin'&&type!=='rad')return null;
  const stops=(list||'').split(',').map(s=>{const[c,p,t,b]=s.split('@');return{c,p:+p||0,t:+t||0,b:+b||0};}).filter(s=>hexOk(s.c));
  if(stops.length<2)return null;
  const[x,y]=type==='rad'?String(dir).split(' ').map(Number):[50,50];
  return{type,deg:type==='lin'?+dir||0:0,x,y,stops};
}
const gradStr=g=>`${g.type}|${g.type==='lin'?g.deg:g.x+' '+g.y}|${g.stops.map(s=>[s.c,s.p,s.t,s.b].join('@')).join(',')}`;
/* warna titik setelah kecerahan (-100..100) */
const shade=s=>'#'+[1,3,5].map(i=>{const v=parseInt(s.c.substr(i,2),16),k=s.b/100;return Math.round(k>0?v+(255-v)*k:v*(1+k)).toString(16).padStart(2,'0');}).join('');
const rgbaStop=s=>`rgba(${[1,3,5].map(i=>parseInt(shade(s).substr(i,2),16)).join(',')},${+(1-s.t/100).toFixed(2)})`;
const sorted=g=>[...g.stops].sort((a,b)=>a.p-b.p);
const stopCss=g=>sorted(g).map(s=>`${rgbaStop(s)} ${s.p}%`).join(',');
const gradCss=g=>g.type==='rad'?`radial-gradient(circle farthest-corner at ${g.x}% ${g.y}%,${stopCss(g)})`:`linear-gradient(${g.deg}deg,${stopCss(g)})`;

/* deklarasi CSS untuk data efek */
function style(d){
  const s={};
  if(hexOk(d.to))s['-webkit-text-stroke']=`${+(+d.tow||.75)}pt ${d.to}`;
  const sh=[],g=(d.tgl||'').split('|');
  if(hexOk(g[0])&&+g[1]){const b=+(g[1]*.7).toFixed(1);sh.push(`0 0 ${b}pt ${g[0]}`,`0 0 ${b}pt ${g[0]}`,`0 0 ${+(b/2).toFixed(1)}pt ${g[0]}`);}
  const h=SH[d.tsh];
  if(h&&/^in/.test(d.tsh)){
    /* bayangan dalam: gradasi gelap yang dipotong mengikuti huruf; lapisan "none" menjaga warna sorot tetap penuh */
    const a=h[0]||h[1]?Math.round(Math.atan2(h[0],-h[1])*180/Math.PI):null,dark='rgba(0,0,0,.6)';
    s['background-image']=(a===null?`radial-gradient(closest-side,transparent 30%,${dark})`:`linear-gradient(${a}deg,${dark},transparent 60%)`)+',linear-gradient(currentColor,currentColor),none';
    s['background-clip']=s['-webkit-background-clip']='text,text,border-box';
    s['-webkit-text-fill-color']='transparent';
  }else if(h)sh.push(`${h[0]}em ${h[1]}em ${h[2]}em rgba(0,0,0,.45)`);
  const gr=gradParse(d.tgr);
  if(gr){
    const g2=gradCss(gr);
    if(s['background-image'])s['background-image']=s['background-image'].replace('linear-gradient(currentColor,currentColor)',g2);
    else{s['background-image']=g2+',none';s['background-clip']=s['-webkit-background-clip']='text,border-box';s['-webkit-text-fill-color']='transparent';}
  }
  if(sh.length)s['text-shadow']=sh.join(', ');
  if(+d.trf){const r=rf(+d.trf);
    s.display='inline-block';   /* pantulan hanya bisa pada kotak, jadi teks dipecah per kata */
    s['-webkit-box-reflect']=`below ${+(r.dist*.5-3).toFixed(1)}px linear-gradient(transparent ${100-r.end}%,rgba(0,0,0,.45))`;}
  return s;
}

/* ---------- simpan: elemen Word 2010 (w14) untuk <w:rPr> ---------- */
const PERSP={psul:[13500000,100000,23000,20],psur:[18900000,100000,23000,-20],psb:[5400000,-30000,0,0],psll:[8100000,-23000,13,0],pslr:[2700000,-23000,-13,0]};
const col=(c,alpha)=>`<w14:srgbClr w14:val="${c.replace('#','')}">${alpha?`<w14:alpha w14:val="${alpha}"/>`:''}</w14:srgbClr>`;
const at=o=>Object.entries(o).map(([k,v])=>`w14:${k}="${v}"`).join(' ');
const dirOf=(x,y)=>Math.round(((Math.atan2(y,x)*180/Math.PI+360)%360)*60000);
function xml(d){
  let out='';const g=(d.tgl||'').split('|');
  if(hexOk(g[0])&&+g[1])out+=`<w14:glow w14:rad="${Math.round(g[1]*12700)}">${col(g[0],60000)}</w14:glow>`;
  const h=SH[d.tsh];
  if(h){
    const inner=/^in/.test(d.tsh),p=PERSP[d.tsh];
    let a={blurRad:50800,dist:38100,dir:dirOf(h[0],h[1]),sx:100000,sy:100000,kx:0,ky:0,algn:'ctr'};
    if(inner)a={...a,blurRad:63500,dist:d.tsh==='inc'?0:50800,sx:0,sy:0,algn:'none'};
    else if(p)a={...a,blurRad:76200,dist:d.tsh==='psb'?0:12700,dir:p[0],sy:p[1],kx:p[2]*60000,sx:100000,algn:'b'};
    else if(d.tsh==='ctr')a={...a,blurRad:63500,dist:0,sx:102000,sy:102000};
    out+=`<w14:shadow ${at(a)}>${col('#000000',inner?50000:60000)}</w14:shadow>`;
  }
  if(+d.trf){const r=rf(+d.trf);
    out+=`<w14:reflection ${at({blurRad:6350,stA:55000,stPos:0,endA:300,endPos:r.end*1000,dist:r.dist*12700,dir:5400000,fadeDir:5400000,sx:100000,sy:-100000,kx:0,ky:0,algn:'bl'})}/>`;}
  if(hexOk(d.to))out+=`<w14:textOutline w14:w="${Math.round((+d.tow||.75)*12700)}" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill>${col(d.to)}</w14:solidFill><w14:prstDash w14:val="${/^\w+$/.test(d.tod||'')?d.tod:'solid'}"/><w14:round/></w14:textOutline>`;
  const gr=gradParse(d.tgr);
  if(gr){
    const gs=sorted(gr).map(s=>`<w14:gs w14:pos="${Math.round(s.p*1000)}">${col(shade(s),s.t?Math.round(s.t*1000):0)}</w14:gs>`).join('');
    const dir=gr.type==='rad'?`<w14:path w14:path="circle"><w14:fillToRect ${at({l:gr.x*1000,t:gr.y*1000,r:(100-gr.x)*1000,b:(100-gr.y)*1000})}/></w14:path>`:`<w14:lin w14:ang="${(gr.deg+270)%360*60000}" w14:scaled="0"/>`;
    out+=`<w14:textFill><w14:gradFill><w14:gsLst>${gs}</w14:gsLst>${dir}</w14:gradFill></w14:textFill>`;
  }
  return out;
}

/* ---------- buka: satu elemen w14 di rPr -> data efek ---------- */
const THEME={dk1:'#000000',tx1:'#000000',lt1:'#ffffff',bg1:'#ffffff',dk2:'#44546a',tx2:'#44546a',lt2:'#e7e6e6',bg2:'#e7e6e6',accent1:'#4472c4',accent2:'#ed7d31',accent3:'#a5a5a5',accent4:'#ffc000',accent5:'#5b9bd5',accent6:'#70ad47'};
function read(e,o){
  const g=(el,n)=>el.getAttribute('w14:'+n)??el.getAttribute(n),num=n=>+g(e,n)||0;
  const color=()=>{const s=e.getElementsByTagName('w14:srgbClr')[0],t=e.getElementsByTagName('w14:schemeClr')[0];
    return s?'#'+g(s,'val'):t?THEME[g(t,'val')]:null;};
  const n=e.localName;
  if(n==='textFill'){
    const stops=[...e.getElementsByTagName('w14:gs')].map(x=>{const s=x.getElementsByTagName('w14:srgbClr')[0],t=x.getElementsByTagName('w14:schemeClr')[0],a=x.getElementsByTagName('w14:alpha')[0];
      return{c:s?'#'+g(s,'val'):t?THEME[g(t,'val')]:null,p:(+g(x,'pos')||0)/1000,t:a?(+g(a,'val')||0)/1000:0,b:0};}).filter(s=>s.c);
    const l=e.getElementsByTagName('w14:lin')[0],f=e.getElementsByTagName('w14:fillToRect')[0],rad=e.getElementsByTagName('w14:path')[0];
    if(stops.length>1)o.tgr=gradStr({type:rad?'rad':'lin',deg:((l?+g(l,'ang')/60000:0)+90)%360,x:f?(+g(f,'l')||0)/1000:50,y:f?(+g(f,'t')||0)/1000:50,stops});else delete o.tgr;
  }
  else if(n==='glow'){const c=color();if(c&&num('rad'))o.tgl=c+'|'+ +(num('rad')/12700).toFixed(1);}
  else if(n==='textOutline'){const c=color();
    if(c&&!e.getElementsByTagName('w14:noFill').length){o.to=c;o.tow=String(+((num('w')||9525)/12700).toFixed(2));
      const p=e.getElementsByTagName('w14:prstDash')[0];if(p&&g(p,'val')!=='solid')o.tod=g(p,'val');}}
  else if(n==='reflection'){const d=num('dist')/12700,end=num('endPos')/1000;
    o.trf=String((d>=6?6:d>=2?3:0)+(end>=72?3:end>=45?2:1));}
  else if(n==='shadow'){
    const a=num('dir')/60000*Math.PI/180,sx=g(e,'sx'),sy=g(e,'sy'),inner=sx!==null&&+sx===0&&sy!==null&&+sy===0,
      persp=!inner&&(num('kx')!==0||(sy!==null&&+sy!==100000&&+sy!==102000));
    const x=num('dist')?Math.cos(a):0,y=num('dist')?Math.sin(a):0;
    if(persp){o.tsh=num('kx')>0?(num('sy')<0?'psll':'psul'):num('kx')<0?(num('sy')<0?'pslr':'psur'):'psb';
      if(Math.abs(num('kx'))<60000&&num('kx'))o.tsh=num('kx')>0?'psll':'pslr';
      return;}
    const unit=v=>{const l=Math.hypot(v[0],v[1])||1;return[v[0]/l,v[1]/l];};
    o.tsh=Object.keys(SH).filter(k=>!/^ps/.test(k)&&/^in/.test(k)===inner).map(k=>{const u=unit(SH[k]);return[Math.hypot(u[0]-x,u[1]-y),k];}).sort((p,q)=>p[0]-q[0])[0][1];
  }
}
root.WordFx={KEYS,style,xml,read,gradParse,gradStr,gradCss};
})(typeof window!=='undefined'?window:globalThis);
