/* Penggambar bagan (SVG) dan daftar subtipe */
(function(root){
const CPAL=['#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'];
const L=s=>s.split(';').map(x=>x.split('='));
const CT={
 Kolom:L('col=Kolom Berkelompok;col:s=Kolom Bertumpuk;col:p=Kolom 100% Bertumpuk;col3=Kolom Berkelompok 3-D;col3:s=Kolom Bertumpuk 3-D;col3:p=Kolom 100% Bertumpuk 3-D;col3:z=Kolom 3-D'),
 Garis:L('line=Garis;line:s=Garis Bertumpuk;line:p=Garis 100% Bertumpuk;line:m=Garis dengan Penanda;line:sm=Garis Bertumpuk dengan Penanda;line:pm=Garis 100% Bertumpuk dengan Penanda;line3=Garis 3-D'),
 Lingkaran:L('pie=Lingkaran;pie3=Lingkaran 3-D;pie:pp=Lingkaran dari Lingkaran;pie:bp=Batang dari Lingkaran;pie:d=Donat'),
 Batang:L('bar=Batang Berkelompok;bar:s=Batang Bertumpuk;bar:p=Batang 100% Bertumpuk;bar3=Batang Berkelompok 3-D;bar3:s=Batang Bertumpuk 3-D;bar3:p=Batang 100% Bertumpuk 3-D'),
 Area:L('area=Area;area:s=Area Bertumpuk;area:p=Area 100% Bertumpuk;area3=Area 3-D;area3:s=Area Bertumpuk 3-D;area3:p=Area 100% Bertumpuk 3-D'),
 'X Y (Sebar)':L('xy=Sebar;xy:sm=Sebar dengan Garis Halus dan Penanda;xy:s=Sebar dengan Garis Halus;xy:l=Sebar dengan Garis Lurus dan Penanda;xy:ln=Sebar dengan Garis Lurus;xy:b=Gelembung;xy:b3=Gelembung 3-D'),
 Saham:L('stock:hlc=Tinggi-Rendah-Tutup;stock:ohlc=Buka-Tinggi-Rendah-Tutup;stock:vhlc=Volume-Tinggi-Rendah-Tutup;stock:vohlc=Volume-Buka-Tinggi-Rendah-Tutup'),
 Permukaan:L('surf3=Permukaan 3-D;surf3:w=Permukaan 3-D Rangka;surfc=Kontur;surfc:w=Kontur Rangka'),
 Radar:L('radar=Radar;radar:m=Radar dengan Penanda;radar:f=Radar Terisi'),
 Kombinasi:L('combo=Kolom Berkelompok - Garis;combo:2=Kolom - Garis pada Sumbu Sekunder;combo:ac=Area Bertumpuk - Kolom Berkelompok;combo:x=Kombinasi Kustom')};
const rowsOf=t=>t.split('\n').map(l=>l.split(/[;,\t]/).map(x=>x.trim())).filter(r=>r.length>1);
const serDef=(t,n)=>Array.from({length:n},(_,i)=>({t:t==='combo:ac'?(i?'col':'area:s'):(i===n-1&&n>1?'line':'col'),ax:t==='combo:2'&&i===n-1&&n>1?1:0}));
const nice=m=>{const r=m/5||1,g=Math.pow(10,Math.floor(Math.log10(r))),s=[1,2,5,10].find(x=>x*g>=r)*g;return[Math.ceil(m/s-1e-9)*s||s,s];};
const dark=(c,f=.75)=>/^#\w{6}$/.test(c)?'#'+[1,3,5].map(i=>Math.round(parseInt(c.substr(i,2),16)*f).toString(16).padStart(2,'0')).join(''):c;
function svg(type,text,o={}){
 const rows=rowsOf(text);if(rows.length<2)return null;
 if(o.hs&&o.hs.length||o.hc&&o.hc.length){const hs=o.hs||[],hc=o.hc||[],keep=[0,1,2,3,4,5].filter(i=>!hs.includes(i)),pl=o.pal||CPAL;
  o={...o,sc:keep.map(i=>(o.sc&&o.sc[i])||pl[i%pl.length]),sl:o.sl&&keep.map(i=>o.sl[i]),ln:o.ln&&{...o.ln,...Object.fromEntries(keep.map((v,i)=>[i,o.ln[v]]))},ser:o.ser&&keep.map(i=>o.ser[i]).filter(Boolean)};
  for(let i=rows.length-1;i>0;i--)if(hc.includes(i-1))rows.splice(i,1);
  rows.forEach((r,i)=>rows[i]=r.filter((_,j)=>!j||!hs.includes(j-1)));if(rows.length<2)return null;}
 const head=rows[0].slice(1,7),data=(o.ax&&o.ax.rev)?rows.slice(1,13).reverse():rows.slice(1,13),cats=data.map(r=>r[0].slice(0,12)),S=head.map((_,s)=>data.map(r=>Math.max(0,parseFloat(r[s+1])||0))),n=cats.length,ns=S.length;
 if(!S.some(a=>a.some(v=>v>0)))return null;
 let[k,m='']=type.split(':');const d3=/3$/.test(k)||m==='b3';k=k.replace(/3$/,'');
 const defs={},solid={},W=root.WordShape;
 /* isi gradien, tekstur, atau gambar menjadi url(#..); garis tipis memakai warna polos */
 const fillRef=(v,id)=>{if(!/^(g\||tex:|img:)/.test(v||''))return v;
  if(v[0]==='g'){defs[id]=W.fill(v)[0].replace(/<\/?defs>/g,'').replace('id="f"',`id="${id}"`);solid[`url(#${id})`]=v.split('|').slice(-2)[0];}
  else{const img=v[0]==='i';defs[id]=`<pattern id="${id}" ${img?'patternContentUnits="objectBoundingBox" width="1" height="1"':'patternUnits="userSpaceOnUse" width="80" height="80"'}><image href="${v.slice(4)}" width="${img?1:80}" height="${img?1:80}" preserveAspectRatio="none"/></pattern>`;solid[`url(#${id})`]=CPAL[0];}
  return`url(#${id})`;};
 const stroke=(k,c,w=2)=>{if(!c)return'';const l=(o.ln||{})[k]||{},z=+l.w||w;return` stroke="${solid[c]||c}" stroke-width="${z}"${l.d&&W?` stroke-dasharray="${({sysDot:'2 3',sysDash:'6 3',dash:'8 5',dashDot:'8 4 2 4',lgDash:'18 7',lgDashDot:'18 6 3 6',lgDashDotDot:'18 5 3 5 3 5'})[l.d]}"`:''}`;};
 const tf=fillRef(o.tf,'ftx'),h=W&&W.css&&(o.tsh||o.tgl)?W.css({sh:o.tsh,gl:o.tgl}).filter:o.te?'drop-shadow(1px 1px 1px #0008)':'';
 const pal=o.pal||CPAL,col=i=>fillRef(o.sc&&o.sc[i],'fs'+i)||pal[i%pal.length],on=x=>o[x]!==0,E=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;');
 const X=o.ax||{},Y1=o.ay||{},G=o.gl||{};
 const efx=e=>W&&W.css&&(e.sh||e.gl)?W.css({sh:e.sh,gl:e.gl}).filter:'';
 const tx=(x,y,t,a='middle',z=11,e)=>e?`<text x="${x}" y="${y}" text-anchor="${+e.rot?'end':a}" font-size="${z}" fill="${e.tc||tf||'#555'}"${e.to?` stroke="${e.to}" stroke-width=".5"`:''}${+e.rot?` transform="rotate(${-e.rot} ${x} ${y})"`:''}${efx(e)?` style="filter:${efx(e)}"`:''}>${E(t)}</text>`:`<text x="${x}" y="${y}" text-anchor="${a}" font-size="${z}" fill="${tf||'#555'}"${o.to?` stroke="${o.to}" stroke-width="${o.tow?o.tow/2:.4}"${o.tod?' stroke-dasharray="3 2"':''}`:''}${h?` style="filter:${h}"`:''}>${E(t)}</text>`;
 const poly=(p,f,x='')=>`<polygon points="${p.join(' ')}" fill="${f}" ${x}/>`,line=(p,c,w=2)=>`<polyline points="${p.join(' ')}" fill="none" stroke="${solid[c]||c}" stroke-width="${w}"/>`,dot=(p,c,r=4)=>{const[x,y]=p.split(',');return`<circle cx="${x}" cy="${y}" r="${r}" fill="${c}"/>`;};
 const ref=(id,x)=>{defs[id]=x;return`url(#${id})`;};
 const grad=(id,c,a,z,za=1)=>ref(id,`<linearGradient id="${id}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${a}"/><stop offset="1" stop-color="${z}" stop-opacity="${za}"/></linearGradient>`);
 const paint=c=>{const k=String(c).replace(/\W/g,''),f=/^url/.test(c)?'':o.fx;
  if(f==='stripe')return`fill="${ref('st'+k,`<pattern id="st${k}" width="6" height="4" patternUnits="userSpaceOnUse"><rect width="6" height="2.6" fill="${c}"/></pattern>`)}"`;
  if(f==='grad'||f==='shadow')return`fill="${grad('gr'+k,c,c,dark(c,.7))}"`;
  if(f==='fade')return`fill="${grad('fd'+k,c,c,c,.1)}"`;
  if(f==='line')return`fill="none" stroke="${c}" stroke-width="2"`;
  if(f==='soft')return`fill="${c}" fill-opacity=".45" stroke="${c}" stroke-width="2"`;
  if(f==='alpha')return`fill="${c}" fill-opacity=".65"`;
  return`fill="${c}"`;};
 const bgf=v=>v==='grad'?grad('bgg','','#ffffff','#bdbdbd'):v==='hatch'?ref('htc','<pattern id="htc" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><line x1="0" y1="0" x2="0" y2="8" stroke="#d4d4d4" stroke-width="2"/></pattern>'):v;
 const ttl=y=>{const t=o.tt||'Judul Bagan';return tx(240,y,o.up?t.toUpperCase():t,'middle',15).replace('<text ',o.bold?'<text font-weight="bold" ':'<text ');};
 const lp=o.legend===0?0:(typeof o.legend==='string'?o.legend:'b'),lab=(x,y,v)=>o.lbl?tx(x,y,Math.round(v*10)/10,'middle',9):'';
 let b=`<rect x="1" y="1" width="478" height="298" fill="${bgf(fillRef(o.ca,'fca')||'#fff')}"${stroke('ca',o.cl)}/>`+(o.pa||o.pl?`<rect x="45" y="34" width="420" height="213" fill="${bgf(fillRef(o.pa,'fpa')||'none')}"${stroke('pa',o.pl)}/>`:'')+(on('title')&&o.title!=='ov'?ttl(20):''),legend=head;
 const ln=(p,e,c,w=1)=>e.line==='none'?'':`<polyline points="${p.join(' ')}" fill="none" stroke="${e.line||c}" stroke-width="${e.lw||w}" stroke-opacity="${1-(e.lt||0)/100}"${e.dash?` stroke-dasharray="${({sysDot:'2 3',sysDash:'6 3',dash:'8 5',dashDot:'8 4 2 4',lgDash:'18 7'})[e.dash]}"`:''}${efx(e)?` style="filter:${efx(e)}"`:''}/>`;
 const num=v=>Y1.fmt==='0.00'?v.toFixed(2):Y1.fmt==='0'?Math.round(v):Y1.fmt==='#,##0'?Math.round(v).toLocaleString('id'):Y1.fmt==='%'?Math.round(v*100)+'%':v;
 const end=()=>{if(lp){const N=Math.max(legend.length,1),w=440/N;legend.forEach((t,i)=>{const side=lp==='r'||lp==='l',x=side?(lp==='r'?398:8):24+w*i,y=side?150-N*8+i*16:lp==='t'?30:279;
   b+=`<rect x="${x}" y="${y}" width="9" height="9" fill="${col(i)}"/>`+tx(x+13,y+8,t.slice(0,side?10:Math.max(3,Math.floor(w/8))),'start');});}
  if(o.title==='ov')b+=ttl(52);
  return`<svg xmlns="http://www.w3.org/2000/svg" width="480" height="300" viewBox="0 0 480 300" font-family="Arial,sans-serif"><defs>${Object.values(defs).join('')}</defs>${b}</svg>`;};
 if(k==='pie'){
  legend=cats;const ry=d3?.55:1;
  const pie=(V,cols,cx,r,hole)=>{const sum=V.reduce((a,v)=>a+v,0)||1;let a=-Math.PI/2;const sl=V.map((v,i)=>{const z=a+Math.min(v/sum,.9999)*2*Math.PI,q=[a,z,v,cols[i]];a=z;return q;});
   for(const dy of d3?[18,0]:[0])sl.forEach(([a,z,v,c])=>{if(!v)return;const p=q=>`${cx+r*Math.cos(q)} ${150+dy+r*ry*Math.sin(q)}`;b+=`<path d="M${cx} ${150+dy}L${p(a)}A${r} ${r*ry} 0 ${z-a>Math.PI?1:0} 1 ${p(z)}Z" fill="${dy?dark(c):c}"${stroke(0,o.sl&&o.sl[0],1.5)||' stroke="#fff"'}/>`;if(!dy)b+=lab(cx+r*.75*Math.cos((a+z)/2),154+r*ry*.75*Math.sin((a+z)/2),v);});
   if(hole)b+=`<circle cx="${cx}" cy="150" r="${r*.52}" fill="${bgf(o.ca||'#fff')}"/>`;};
  const V=S[0],C=V.map((_,i)=>col(i));
  if((m==='pp'||m==='bp')&&n>2){const c=n-2,rest=V.slice(c),sum=rest.reduce((a,v)=>a+v,0);
   b+=line(['150,62','360,95'],'#aaa',1)+line(['150,238','360,205'],'#aaa',1);pie([...V.slice(0,c),sum],[...C.slice(0,c),'#888'],140,88);
   if(m==='pp')pie(rest,C.slice(c),360,56);else{let y=95;rest.forEach((v,i)=>{const h=v/(sum||1)*110;b+=`<rect x="335" y="${y}" width="50" height="${h}" fill="${C[c+i]}"/>`+lab(360,y+h/2+4,v);y+=h;});}}
  else pie(V,C,240,105,m==='d');
  return end();}
 if(k==='radar'){const[max]=nice(Math.max(...S.flat())),pt=(i,v)=>{const q=i/n*2*Math.PI-Math.PI/2,r=v/max*100;return`${240+r*Math.cos(q)},${150+r*Math.sin(q)}`;};
  [.2,.4,.6,.8,1].forEach(f=>b+=poly(cats.map((_,i)=>pt(i,max*f)),'none','stroke="#ddd"'));
  cats.forEach((c,i)=>{const[x,y]=pt(i,max*1.17).split(',');b+=tx(+x,+y,c);});
  S.forEach((a,s)=>{const p=a.map((v,i)=>pt(i,v));b+=poly(p,m==='f'?col(s):'none',`stroke="${col(s)}" stroke-width="2" fill-opacity=".4"`);if(m==='m')b+=p.map(q=>dot(q,col(s),3)).join('');});
  return end();}
 if(k==='surf'){const[max,st]=nice(Math.max(...S.flat())),flat=type.startsWith('surfc'),wire=m==='w';
  const P=(i,s,v)=>flat?`${60+390*i/Math.max(n-1,1)},${240-190*s/Math.max(ns-1,1)}`:`${60+290*i/Math.max(n-1,1)+110*s/Math.max(ns-1,1)},${245-70*s/Math.max(ns-1,1)-130*v/max}`;
  for(let s=ns-2;s>=0;s--)for(let i=0;i<n-1;i++){const q=[[i,s],[i+1,s],[i+1,s+1],[i,s+1]],avg=q.reduce((a,[x,y])=>a+S[y][x],0)/4;
   b+=poly(q.map(([x,y])=>P(x,y,S[y][x])),wire?'none':CPAL[Math.min(5,Math.floor(avg/st))],`stroke="${wire?'#555':'#fff'}"`);}
  cats.forEach((c,i)=>b+=tx(60+(flat?390:290)*i/Math.max(n-1,1),260,c));
  legend=Array.from({length:Math.min(6,Math.round(max/st))},(_,i)=>`${+(i*st).toFixed(2)}-${+((i+1)*st).toFixed(2)}`);return end();}
 const stock=k==='stock',vol=stock&&m[0]==='v',need=stock?m.length:0;
 if(stock&&ns<need){b+=tx(240,140,`Butuh ${need} seri data, urut:`)+tx(240,160,{hlc:'Tinggi, Rendah, Tutup',ohlc:'Buka, Tinggi, Rendah, Tutup',vhlc:'Volume, Tinggi, Rendah, Tutup',vohlc:'Volume, Buka, Tinggi, Rendah, Tutup'}[m]);return end().replace('<svg ','<svg data-kurang="1" ');}
 const H=k==='bar',stack=m==='s'||m==='sm'||m==='p'||m==='pm',pct=m==='p'||m==='pm';
 const ser=k==='combo'?(o.ser&&o.ser.length===ns?o.ser:serDef(type,ns)):S.map(()=>({t:k==='col'||H?'col':k,ax:0}));
 const tot=cats.map((_,i)=>S.reduce((a,x)=>a+x[i],0)||1),V=S.map(a=>a.map((v,i)=>pct?v/tot[i]*100:v));
 const sumMax=ids=>Math.max(0,...cats.map((_,i)=>ids.reduce((a,s)=>a+V[s][i],0)));
 const axMax=x=>{const ids=ser.map((_,i)=>i).filter(i=>(ser[i].ax||0)===x&&!(vol&&i===0)),st=ids.filter(i=>stack||/:s/.test(ser[i].t));
  return pct?[100,20]:nice((o.err?1.15:1)*Math.max(st.length?sumMax(st):0,...ids.flatMap(i=>V[i])));};
 const A=[axMax(0),axMax(1)].map((a,i)=>{if(i||pct)return a;const m=+Y1.max>=a[0]?+Y1.max:a[0],u=+Y1.unit>0&&m/Y1.unit<=50?+Y1.unit:0;return u?[Math.ceil(m/u)*u,u]:+Y1.max>=a[0]?[m,m/5]:a;}),two=ser.some(s=>s.ax),dt=!H&&o.dt,x0=Math.max(dt?80:0,(H?80:45)+(lp==='l'?75:0)+(o.atV?14:0)),x1=(two||vol?440:465)-(lp==='r'?75:0),y0=lp==='t'?46:36,y1=245-(o.atH?12:0)-(dt?13*(ns+1)-6:0),step=(H?y1-y0:x1-x0)/n,Y=(v,x=0)=>y1-v/A[x][0]*(y1-y0),cx=i=>x0+step*(i+.5);
 const ax=k=>o[k]===undefined?on('axis'):o[k];
 if(o.gC||o.gCm)for(let i=0,d=o.gCm?.5:1;i<=n;i+=d){const c=i%1?'#f0f0f0':'#ddd';if(i%1===0?o.gC:o.gCm){const u=(H?y0:x0)+step*i;b+=line(H?[`${x0},${u}`,`${x1},${u}`]:[`${u},${y0}`,`${u},${y1}`],c,1);}}
 for(let v=0,[max,st]=A[0];v<=max+1e-9;v+=st){const t=+v.toFixed(2);
  if(H){const x=x0+(x1-x0)*v/max;if(on('grid'))b+=ln([`${x},${y0}`,`${x},${y1}`],G,'#ddd');if(o.gVm&&v<max)for(let j=1;j<5;j++){const u=x+(x1-x0)*st/max*j/5;b+=line([`${u},${y0}`,`${u},${y1}`],'#f0f0f0',1);}if(ax('axH')&&Y1.pos!=='none')b+=tx(x,y1+14,num(t),'middle',11,Y1);}
  else{const y=Y(v);if(on('grid'))b+=ln([`${x0},${y}`,`${x1},${y}`],G,'#ddd');if(o.gHm&&v<max)for(let j=1;j<5;j++){const u=Y(v+st*j/5);b+=line([`${x0},${u}`,`${x1},${u}`],'#f0f0f0',1);}if(ax('axV')&&Y1.pos!=='none')b+=tx(x0-6,y+4,num(t),'end',11,Y1);}}
 if(two&&on('axis'))for(let v=0;v<=A[1][0]+1e-9;v+=A[1][1])b+=tx(x1+6,Y(v,1)+4,+v.toFixed(2),'start');
 if((ax(H?'axV':'axH')||dt)&&X.pos!=='none')cats.forEach((c,i)=>b+=H?tx(x0-6,y0+step*(i+.5)+4,c,'end',11,X):tx(cx(i),y1+14,c,'middle',11,X));
 if(o.atH)b+=tx((x0+x1)/2,dt?y1+13*(ns+1)+18:y1+28,o.atHt||'Judul Sumbu');
 if(o.atV){const x=(lp==='l'?88:13),y=(y0+y1)/2;b+=`<g transform="rotate(-90 ${x} ${y})">${tx(x,y,o.atVt||'Judul Sumbu')}</g>`;}
 if(dt){for(let r=0;r<=ns;r++){const y=y1+19+13*r;b+=line([`${r?8:x0},${y}`,`${x1},${y}`],'#bbb',1);}
  for(let i=0;i<=n;i++)b+=line([`${x0+step*i},${y1}`,`${x0+step*i},${y1+19+13*ns}`],'#bbb',1);
  S.forEach((a,r)=>{const y=y1+29+13*r;if(o.dt===1)b+=`<rect x="10" y="${y-8}" width="8" height="8" fill="${col(r)}"/>`;b+=tx(22,y,head[r].slice(0,9),'start',10);a.forEach((v,i)=>b+=tx(cx(i),y,v,'middle',10));});}
 const lbl2=(x,y,v)=>(o.lbl==='co'?`<rect x="${x-13}" y="${y-10}" width="26" height="13" fill="#fff" stroke="#888"/>`:'')+lab(x,y,v),marks=[],shift=[];
 const box=(x,y,w,h,c,s)=>(o.fx==='shadow'?`<rect x="${x+3}" y="${y+3}" width="${w}" height="${Math.max(0,h-3)}" fill="#000" fill-opacity=".2"/>`:'')+`<rect x="${x}" y="${y}" width="${w}" height="${h}" ${paint(c)}${stroke(s,o.sl&&o.sl[s],1.5)}/>`+(d3&&h>0&&w>0?poly([`${x},${y}`,`${x+8},${y-6}`,`${x+w+8},${y-6}`,`${x+w},${y}`],dark(c,.9))+poly([`${x+w},${y}`,`${x+w+8},${y-6}`,`${x+w+8},${y+h-6}`,`${x+w},${y+h}`],dark(c)):'');
 if(stock){const off=vol?1:0,o4=need-off===4,vm=vol?nice(Math.max(...S[0]))[0]:0;
  cats.forEach((_,i)=>{const x=cx(i),v=S.slice(off,need).map(a=>a[i]),[op,hi,lo,cl]=o4?v:[null,...v];
   if(vol)b+=box(x-step*.2,y1-S[0][i]/vm*90,step*.4,S[0][i]/vm*90,col(0));
   b+=line([`${x},${Y(hi)}`,`${x},${Y(lo)}`],'#333',1.5);
   if(o4)b+=`<rect x="${x-6}" y="${Y(Math.max(op,cl))}" width="12" height="${Math.abs(Y(op)-Y(cl))||1}" fill="${cl>=op?'#fff':'#333'}" stroke="#333"/>`;else b+=line([`${x},${Y(cl)}`,`${x+7},${Y(cl)}`],'#333',2);});
  return end();}
 if(m==='z'){S.map((_,s)=>s).reverse().forEach(s=>V[s].forEach((v,i)=>b+=box(x0+step*i+step*.1+s*12,Y(v)-s*9,step*.4,v/A[0][0]*(y1-y0),col(s),s)));return end();}
 const bars=ser.map((s,i)=>i).filter(i=>ser[i].t==='col'),base=Array(n).fill(0),abase=[Array(n).fill(0),Array(n).fill(0)];
 const order=ser.map((_,i)=>i).sort((a,c)=>(ser[c].t.startsWith('area')-ser[a].t.startsWith('area'))||a-c);
 order.forEach(s=>{const q=ser[s],c=col(s),ax=q.ax||0,max=A[ax][0],a=V[s];
  if(q.t.startsWith('col')){const st=stack||q.t==='col:s',j=Math.max(0,bars.indexOf(s)),nb=st?1:bars.length||1,gp=o.gap===0?1:.7,th=step*gp/nb;
   a.forEach((v,i)=>{const at=step*i+step*(1-gp)/2+(st?0:th*j),len=v/max*(H?x1-x0:y1-y0),from=st?base[i]/max*(H?x1-x0:y1-y0):0;
    b+=H?box(x0+from,y0+at,len,th,c,s):box(x0+at,y1-from-len,th,len,c,s);
    const p=o.lbl===1||o.lbl===undefined?(st?'c':'oe'):o.lbl,e=from+len,q=p==='c'?from+len/2:p==='ib'?from+10:p==='ie'?e-9:e+(H?11:7);
    b+=H?lbl2(x0+q,y0+at+th/2+3,v):lbl2(x0+at+th/2,y1-q+3,v);(marks[s]=marks[s]||[])[i]=v;shift[s]=step*(1-gp)/2+th*(st?0:j)+th/2-step/2;if(st)base[i]+=v;});return;}
  const isA=q.t.startsWith('area'),st=stack||q.t==='area:s',low=st?abase[ax].slice():Array(n).fill(0),top=a.map((v,i)=>v+low[i]);
  const p=top.map((v,i)=>`${k==='xy'?cx(i):cx(i)},${Y(v,ax)}`),up=z=>{const[x,y]=z.split(',');return`${+x+14},${+y-10}`;};
  if(isA){const under=low.map((v,i)=>`${cx(i)},${Y(v,ax)}`).reverse(),sh=p.concat(under);if(d3)b+=poly(sh.map(up),dark(c));b+=poly(sh,c,`fill-opacity="${st||d3?1:.75}"${stroke(s,o.sl&&o.sl[s],1.5)}`);}
  else if(k==='xy'&&(m==='b'||m==='b3')){a.forEach((v,i)=>b+=dot(p[i],c,4+v*2.2).replace('/>',` fill-opacity="${d3?.95:.6}"${d3?` stroke="${dark(c)}" stroke-width="3"`:''}/>`));}
  else{if(d3)p.slice(1).forEach((z,i)=>b+=poly([p[i],z,up(z),up(p[i])],dark(c,.9)));
   if(k==='xy'&&(m==='s'||m==='sm')){const P=p.map(z=>z.split(',').map(Number));let d=`M${P[0]}`;for(let i=0;i<n-1;i++){const[a0,a1,a2,a3]=[P[i-1]||P[i],P[i],P[i+1],P[i+2]||P[i+1]];d+=`C${a1[0]+(a2[0]-a0[0])/6},${a1[1]+(a2[1]-a0[1])/6} ${a2[0]-(a3[0]-a1[0])/6},${a2[1]-(a3[1]-a1[1])/6} ${a2}`;}b+=`<path d="${d}" fill="none" stroke="${c}" stroke-width="2"/>`;}
   else if(!(k==='xy'&&!m))b+=o.sl&&o.sl[s]?`<polyline points="${p.join(' ')}" fill="none"${stroke(s,o.sl[s],2.5)}/>`:line(p,c,2.5);
   if((k==='xy'&&(m===''||m==='sm'||m==='l'))||m==='m'||m==='sm'&&k==='line'||m==='pm')b+=p.map(z=>dot(z,c)).join('');}
  a.forEach((v,i)=>{const p=o.lbl;b+=lbl2(cx(i),Y(top[i],ax)+(p==='c'?4:p==='ib'?15:-7),v);if(st)abase[ax][i]+=v;});marks[s]=top;});
 const at=(i,v,q=0)=>H?[x0+v/A[q][0]*(x1-x0),y0+step*(i+.5)]:[cx(i),Y(v,q)],seg=(p,q,c,w=1,d='')=>`<line x1="${p[0]}" y1="${p[1]}" x2="${q[0]}" y2="${q[1]}" stroke="${c}" stroke-width="${w}" stroke-dasharray="${d}"/>`;
 const ls=ser.map((_,i)=>i).filter(i=>ser[i].t.startsWith('line'));
 if(o.drop&&marks.length)cats.forEach((_,i)=>b+=seg(at(i,Math.max(...marks.map(a=>a[i]))),at(i,0),'#777',1,'3 3'));
 if(o.hl&&ls.length>1)cats.forEach((_,i)=>{const v=ls.map(s=>marks[s][i]);b+=seg(at(i,Math.max(...v)),at(i,Math.min(...v)),'#555');});
 if(o.ud&&ls.length>1)cats.forEach((_,i)=>{const p=marks[ls[0]][i],q=marks[ls[ls.length-1]][i];b+=`<rect x="${cx(i)-7}" y="${Y(Math.max(p,q))}" width="14" height="${Math.abs(Y(p)-Y(q))}" fill="${q>=p?'#fff':'#444'}" stroke="#333"/>`;});
 if(o.err)marks.forEach((a,s)=>{const mean=a.reduce((x,y)=>x+y,0)/n,sd=Math.sqrt(a.reduce((x,y)=>x+(y-mean)**2,0)/Math.max(n-1,1));a.forEach((v,i)=>{const m=o.err==='sd'?mean:v,d=o.err==='pct'?v*.05:o.err==='sd'?sd:sd/Math.sqrt(n),p=at(i,m-d,ser[s].ax),q=at(i,m+d,ser[s].ax);const u=shift[s]||0;if(H){p[1]+=u;q[1]+=u;}else{p[0]+=u;q[0]+=u;}b+=seg(p,q,'#222')+[p,q].map(([x,y])=>H?seg([x,y-4],[x,y+4],'#222'):seg([x-4,y],[x+4,y],'#222')).join('');});});
 const tr=o.tr&&marks[o.trS||0];
 if(tr){const c=col(o.trS||0),q=ser[o.trS||0].ax;
  if(o.tr==='ma')for(let i=2;i<n;i++)b+=seg(at(i-1,(tr[i-2]+tr[i-1])/2,q),at(i,(tr[i-1]+tr[i])/2,q),c,2,'4 3');
  else{const ex=o.tr==='exp',v=tr.map(v=>ex?Math.log(Math.max(v,.01)):v),mx=(n-1)/2,my=v.reduce((a,x)=>a+x,0)/n,k1=v.reduce((a,y,i)=>a+(i-mx)*(y-my),0)/(v.reduce((a,_,i)=>a+(i-mx)**2,0)||1),F=i=>{const y=my+k1*(i-mx);return ex?Math.exp(y):y;},end=n-1+(o.tr==='fc'?.45:0);
   for(let j=0;j<20;j++){const i=end*j/20,z=end*(j+1)/20,P=(t)=>{const p=at(t,F(t),q);return p;};b+=seg(P(i),P(z),c,2,'4 3');}}}
  [[X,!H,n],[Y1,H,Math.round(A[0][0]/A[0][1])]].forEach(([e,hz,k])=>{
  if(e.fill&&e.fill!=='none')b+=`<rect x="${hz?x0:x0-30}" y="${hz?y1+2:y0}" width="${hz?x1-x0:28}" height="${hz?16:y1-y0}" fill="${fillRef(e.fill,hz?'fxh':'fxv')}" fill-opacity=".4"/>`;
  if(e.line||e.lw||e.dash||e.tick)b+=ln(hz?[`${x0},${y1}`,`${x1},${y1}`]:[`${x0},${y0}`,`${x0},${y1}`],e,'#bfbfbf');
  if(e.tick){const a=e.tick==='out'?0:-4,z=e.tick==='in'?0:4;for(let i=0;i<=k;i++){const u=(hz?x0:y0)+(hz?x1-x0:y1-y0)*i/k;b+=ln(hz?[`${u},${y1+a}`,`${u},${y1+z}`]:[`${x0-z},${u}`,`${x0-a},${u}`],{...e,line:e.line==='none'?'':e.line,dash:''},'#888');}}});
 return end();}
root.WordChart={CT,CPAL,svg,serDef,rowsOf};
})(window);
