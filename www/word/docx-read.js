/* Pembaca isi .docx -> HTML dengan format dipertahankan. Mengekspos window.WordRead. */
(function(root){
'use strict';
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const kids=(e,n)=>e?[...e.childNodes].filter(x=>x.nodeType===1&&(!n||x.localName===n)):[];
const kid=(e,n)=>kids(e,n)[0]||null;
const at=(e,a)=>e?(e.getAttribute('w:'+a)??e.getAttribute('r:'+a)??e.getAttribute(a)):null;
const val=(e,n,a)=>at(kid(e,n),a||'val');
/* field DATE (tanggal "perbarui otomatis") -> span yang diisi ulang saat dokumen dibuka; pola di luar dukungan tetap jadi teks biasa */
function dateField(instr,r){
  const m=/^\s*DATE\b[\s\S]*?\\@\s*"([^"]+)"/i.exec(instr||'');
  if(!m||!/^(?:am\/pm|[dMyHhms\/\-., :])+$/i.test(m[1]))return null;
  const l=val(kid(r,'rPr'),'lang')||'',lang=/^en/i.test(l)?'en':'id',f=m[1].replace(/am\/pm/i,'am/pm');
  return `<span class="dt" contenteditable="false" data-fmt="${esc(f)}" data-lang="${lang}">${esc(root.WordDt?root.WordDt(f,lang):f)}</span>`;
}
const HL={yellow:'ffff00',green:'00ff00',cyan:'00ffff',magenta:'ff00ff',blue:'0000ff',red:'ff0000',darkBlue:'000080',darkCyan:'008080',darkGreen:'008000',darkMagenta:'800080',darkRed:'800000',darkYellow:'808000',darkGray:'808080',lightGray:'c0c0c0',black:'000000',white:'ffffff'};
const hex=v=>/^[0-9a-f]{6}$/i.test(v||'')?'#'+v:null;
const pt=tw=>+(tw/20).toFixed(2)+'pt';

/* properti XML -> objek datar; yang belakangan menimpa */
function rProps(p,o,fonts){
  for(const e of kids(p)){
    if(e.prefix==='w14'){if(root.WordFx){o.fx={...o.fx};root.WordFx.read(e,o.fx);}continue;}   /* w14:shadow ≠ w:shadow */
    const n=e.localName,v=at(e,'val'),on=!/^(0|false|off|none)$/.test(v||'');
    if({b:1,i:1,strike:1,dstrike:1,caps:1,smallCaps:1,vanish:1}[n])o[n]=on;
    else if(n==='u')o.u=on?v||'single':false;
    else if(n==='color')o.color=hex(v);
    else if(n==='sz')o.sz=v/2;
    else if(n==='highlight')o.hl=HL[v]?'#'+HL[v]:null;
    else if(n==='shd'){o.pct=/^pct/.test(v||'');o.shd=o.pct&&/^(ffffff|auto)$/i.test(at(e,'fill')||'auto')?null:hex(at(e,'fill'));}
    else if(n==='bdr')o.bdr=on&&v!=='nil';
    else if(n==='vertAlign')o.va=v;
    else if(n==='spacing')o.ls=v/20;
    else if(n==='rFonts'){const f=at(e,'ascii')||fonts[(at(e,'asciiTheme')||'').slice(0,5)];if(f)o.font=f;}
  }
  return o;
}
const PFLAG={mirrorIndents:'mirror',adjustRightInd:'adjr',snapToGrid:'snap',widowControl:'widow',keepLines:'klines',suppressLineNumbers:'noln',suppressAutoHyphens:'nohyph',kinsoku:'kinsoku',wordWrap:'wordwrap',overflowPunct:'hang',topLinePunct:'topp',autoSpaceDE:'asde',autoSpaceDN:'asdn'};
/* properti yang hanya dicatat bila berbeda dari bawaan Word */
function ppData(o){
  const p={},def={mirror:false,adjr:true,snap:true,widow:true,klines:false,noln:false,nohyph:false,kinsoku:true,hang:true,topp:false,asde:true,asdn:true};
  for(const k in def)if(o[k]!==undefined&&o[k]!==def[k])p[k]=o[k];
  if(o.wordwrap===false)p.wbreak=true;if(o.cs)p.ctx=true;
  if(/^(top|center|baseline|bottom)$/.test(o.talign))p.talign=o.talign;
  if(/^(allLines|firstAndLastLine|firstLineOnly|lastLineOnly)$/.test(o.twrap))p.twrap=o.twrap;
  if(o.lineRule==='exact'){p.lhr='exact';p.lhpt=+o.line/20;}
  return p;
}
function pProps(p,o){
  for(const e of kids(p)){
    const n=e.localName;
    if(n==='jc')o.jc={center:'center',right:'right',end:'right',both:'justify',distribute:'justify'}[at(e,'val')]||'left';
    else if(n==='spacing'||n==='ind')for(const a of e.attributes)o[a.localName||a.name.split(':').pop()]=a.value;
    else if(n==='shd')o.shd=hex(at(e,'fill'));
    else if(n==='pageBreakBefore')o.brk=!/^(0|false)$/.test(at(e,'val')||'');
    else if(n==='keepNext')o.kn=!/^(0|false|off)$/.test(at(e,'val')||'');
    else if(n==='contextualSpacing')o.cs=!/^(0|false|off)$/.test(at(e,'val')||'');
    else if(n==='outlineLvl')o.lvl=+at(e,'val');
    else if(n==='tabs'){const list=[...(o.tabs||[])];
      for(const t of kids(e)){const v=at(t,'val'),cm=+(+at(t,'pos')/1440*2.54).toFixed(2),i=list.findIndex(x=>Math.abs(x.p-cm)<.02);if(i>=0)list.splice(i,1);
        const a={left:'left',start:'left',num:'left',center:'center',right:'right',end:'right',decimal:'decimal',bar:'bar'}[v];
        if(a&&cm>=0)list.push({p:cm,a,l:{dot:1,hyphen:2,underscore:3,heavy:3,middleDot:4}[at(t,'leader')]||0});}
      o.tabs=list.sort((x,y)=>x.p-y.p);}
    else if(PFLAG[n])o[PFLAG[n]]=!/^(0|false|off)$/.test(at(e,'val')||'');
    else if(n==='textAlignment')o.talign=at(e,'val');
    else if(n==='textboxTightWrap')o.twrap=at(e,'val');
    else if(n==='numPr'){const i=val(e,'numId'),l=val(e,'ilvl');if(i!==null)o.num=i;if(l!==null)o.ilvl=+l;}
  }
  return o;
}
function rCss(o){
  const c=[],d=[];
  c.push('font-weight:'+(o.b?700:400));if(o.i)c.push('font-style:italic');
  if(o.u)d.push('underline');if(o.strike||o.dstrike)d.push('line-through');
  if(d.length)c.push('text-decoration:'+d.join(' '));
  if(o.font)c.push(`font-family:'${o.font.replace(/['"<>;]/g,'')}'`);
  if(o.sz)c.push('font-size:'+o.sz+'pt');
  if(o.color)c.push('color:'+o.color);
  if(o.hl||o.shd)c.push('background-color:'+(o.hl||o.shd));
  if(o.caps)c.push('text-transform:uppercase');if(o.smallCaps)c.push('font-variant:small-caps');
  if(o.ls)c.push('letter-spacing:'+o.ls+'pt');
  if(o.va==='superscript'||o.va==='subscript')c.push('vertical-align:'+(o.va==='subscript'?'sub':'super'));
  return c.join(';');
}
/* tinggi "1 baris" Word per font; CSS line-height 1.0 jauh lebih rapat daripada Word */
const SINGLE={arial:1.15,'times new roman':1.15,cambria:1.17,verdana:1.22,georgia:1.14,'courier new':1.13};
const lineOf=(o,font)=>(o.lineRule||'auto')==='auto'?+((o.line||240)/240*(SINGLE[String(font||'').toLowerCase()]||1.22)).toFixed(3):null;
function pCss(o,inList,font){
  const c=['margin-top:'+pt(+o.before||0),'margin-bottom:'+pt(+o.after||0)];
  if(o.jc)c.push('text-align:'+o.jc);
  const lh=lineOf(o,font);if(lh!==null)c.push('line-height:'+lh);else if(o.line)c.push('line-height:'+pt(+o.line));
  if(!inList){
    const l=+(o.left??o.start)||0,r=+(o.right??o.end)||0,f=o.hanging?-o.hanging:+o.firstLine||0;
    if(l)c.push('margin-left:'+pt(l));if(r)c.push('margin-right:'+pt(r));if(f)c.push('text-indent:'+pt(f));
  }
  if(o.shd)c.push('background-color:'+o.shd);
  return c.join(';');
}

async function read(buf,JSZip,DP){
  const zip=await JSZip.loadAsync(buf),P=new (DP||root.DOMParser)();
  const xml=async p=>{const f=zip.file(p);return f?P.parseFromString(await f.async('string'),'application/xml').documentElement:null;};
  const doc=await xml('word/document.xml');if(!doc)throw new Error('document.xml tidak ada');
  const rels={},imgs={};
  for(const r of kids(await xml('word/_rels/document.xml.rels'))){
    const id=r.getAttribute('Id'),t=r.getAttribute('Target');rels[id]=t;
    const m=/\.(png|jpe?g|gif|bmp|webp|svg)$/i.exec(t),f=m&&zip.file(t[0]==='/'?t.slice(1):'word/'+t);
    if(f)imgs[id]=`data:image/${m[1].toLowerCase().replace('jpg','jpeg').replace('svg','svg+xml')};base64,`+await f.async('base64');
  }
  const fonts={},theme=await xml('word/theme/theme1.xml');
  if(theme)for(const k of ['major','minor']){const e=theme.getElementsByTagName('a:'+k+'Font')[0],l=e&&kid(e,'latin');if(l)fonts[k]=l.getAttribute('typeface');}
  /* gaya: bawaan dokumen -> rantai basedOn -> langsung */
  const styles={},sx=await xml('word/styles.xml'),dd=kid(sx,'docDefaults');let defP='';
  for(const s of kids(sx,'style')){const id=at(s,'styleId');styles[id]=s;if(at(s,'type')==='paragraph'&&at(s,'default')==='1')defP=id;}
  const chain=id=>{const a=[];for(let s=styles[id];s&&!a.includes(s);s=styles[val(s,'basedOn')])a.unshift(s);return a;};
  const baseR=rProps(kid(kid(dd,'rPrDefault'),'rPr'),{sz:10},fonts),baseP=pProps(kid(kid(dd,'pPrDefault'),'pPr'),{});
  /* penomoran */
  const nx=await xml('word/numbering.xml'),abs={},nums={};
  for(const a of kids(nx,'abstractNum'))abs[at(a,'abstractNumId')]=a;
  for(const n of kids(nx,'num'))nums[at(n,'numId')]=abs[val(n,'abstractNumId')];
  const level=(num,i)=>kids(nums[num],'lvl').find(l=>+at(l,'ilvl')===i);
  const count={},seen=new Set();

  const sect=kid(kid(doc,'body'),'sectPr'),mar=kid(sect,'pgMar'),tw=(e,a,d)=>{const v=+at(e,a);return (isFinite(v)&&at(e,a)?v:d)/15;};
  const marL=tw(mar,'left',1440),colW=tw(kid(sect,'pgSz'),'w',11906)-marL-tw(mar,'right',1440);
  function run(r,base,st){
    const p=kid(r,'rPr');let o={...base};
    for(const s of chain(val(p,'rStyle')))rProps(kid(s,'rPr'),o,fonts);
    rProps(p,o,fonts);if(o.vanish)return '';
    const rn=styles[val(p,'rStyle')],ws=rn&&root.WordStyles&&root.WordStyles.byWord(val(rn,'name')),sc=ws&&ws.t==='a'?`class="${ws.cls}" `:'';
    let h='';const flush=()=>{if(!h)return;
      const fx=o.fx&&Object.keys(o.fx).length?o.fx:null;st.mark=st.out.length;
      if(!fx)st.out+=`<span ${sc}style="${rCss(o)}">${h}</span>`;
      else{
        const data=Object.entries(fx).map(([k,v])=>` data-${k}="${esc(v)}"`).join(''),
          css=rCss(o)+';'+Object.entries(root.WordFx.style(fx)).map(([k,v])=>k+':'+v).join(';'),
          span=x=>`<span class="tfx"${data} style="${esc(css)}">${x}</span>`;
        /* pantulan: satu kotak per kata */
        st.out+=+fx.trf&&!/</.test(h)?h.split(/([ \u00a0]+)/).filter(Boolean).map(w=>/^[ \u00a0]+$/.test(w)?`<span style="${rCss(o)}">${w}</span>`:span(w)).join(''):span(h);
      }
      const W=root.WordChar;
      if(W)for(const[k,f]of[['cshd',o.pct],['cbdr',o.bdr]])if(f){
        /* bungkus run terakhir; penanda dipakai untuk menyatukan run yang bersebelahan */
        const from=st.mark;st.out=st.out.slice(0,from)+`<span class="${k}" style="${W.STYLE[k]}">${st.out.slice(from)}</span><!--/${k}-->`;}
      h='';};
    const item=c=>{
      const n=c.localName;
      if(n==='fldChar'){const t=at(c,'fldCharType');
        if(t==='begin'){st.fld=true;st.instr='';st.date=false;}
        else if(t==='separate'){st.fld=false;const d=dateField(st.instr,r);if(d){h+=d;st.date=true;}st.instr='';}
        else{const q=st.fld&&root.WordChar&&root.WordChar.parseEq(st.instr);
          if(q)h+=root.WordChar.encHTML(q.ch,q.shape,st.encSz>(o.sz||0)*1.2?'enlarge':'shrink');
          st.encSz=0;st.instr='';st.fld=false;st.date=false;}}
      else if(n==='instrText'){st.instr=(st.instr||'')+c.textContent;if(/[○□△◇]/.test(c.textContent))st.encSz=o.sz;}
      else if(st.fld||st.date)return;
      else if(n==='t'){h+=esc(c.textContent).replace(/ {2}/g,' \u00a0');
        /* ukuran teks terkecil di paragraf, untuk menentukan tinggi baris */
        if(c.textContent&&!o.va&&o.sz&&!(st.min&&st.min.sz<=o.sz))st.min={sz:o.sz,font:o.font};}
      else if(n==='ruby'&&root.WordChar){
        const rp=kid(c,'rubyPr'),txt=e=>kids(e,'r').map(x=>x.textContent).join(''),al=val(rp,'rubyAlign')||'center';
        const base=kids(kid(c,'rubyBase'),'r').map(x=>`<span style="${rCss(rProps(kid(x,'rPr'),{...o},fonts))}">${esc(x.textContent)}</span>`).join('');
        h+=root.WordChar.rubyHTML(base,txt(kid(c,'rt')),(root.WordChar.RAL.find(x=>x[3]===al)||['center'])[0],(+val(rp,'hps')||10)/2,
          at(kid(kid(kid(kid(c,'rt'),'r'),'rPr'),'rFonts'),'ascii'),Math.max(0,(+val(rp,'hpsRaise')-((o.sz||11)*2-2))/2)||0);}
      else if(n==='dtSpan')h+=st.dtHtml;
      else if(n==='tab')h+='<span class="wtab" contenteditable="false">\u200b</span>';
      else if(n==='noBreakHyphen')h+='\u2011';
      else if(n==='softHyphen')h+='\u00ad';
      else if(n==='br'){const t=at(c,'type');if(t==='page')st.after+='<div class="pb" style="page-break-after:always" contenteditable="false"></div>';
        else if(t==='column')st.after+='<div class="cb" style="break-after:column" contenteditable="false"></div>';else h+=at(c,'clear')==='all'?'<br class="twb" style="clear:both">':'<br>';}
      else if(n==='footnoteReference'||n==='endnoteReference'){const k=n[0]+at(c,'id');st.notes.push(k);h+=`<sup>${st.notes.length}</sup>`;}
      else if(n==='AlternateContent')kids(kid(c,'Choice')||kid(c,'Fallback')).forEach(item);
      else if(n==='drawing'||n==='pict'){
        const tag=x=>c.getElementsByTagName(x)[0],b=tag('a:blip'),v=tag('v:imagedata'),x=tag('wp:extent');
        const src=imgs[b?at(b,'embed'):v&&at(v,'id')];
        const css=x?[`width:${Math.round(x.getAttribute('cx')/9525)}px`,`height:${Math.round(x.getAttribute('cy')/9525)}px`]:[];
        let shapeAt=-1;const sh=tag('a:outerShdw'),ours=/^Bentuk:/.test(tag('wp:docPr')&&tag('wp:docPr').getAttribute('name')||''),sp=(ours||!tag('w:txbxContent'))&&tag('wps:spPr'),S=window.WordShape;
        if(sp&&S){
          const nm=tag('wp:docPr'),mk=nm&&/^Bentuk:(\w+)(?:\|(.*))?$/.exec(nm.getAttribute('name')||''),pg=tag('a:prstGeom'),k=mk?mk[1]:pg&&pg.getAttribute('prst');
          if(S.kinds[k]){
            const col=(el,def)=>{if(!el)return def;if(kid(el,'noFill'))return 'none';const f=kid(el,'solidFill'),v=f&&kids(f)[0]&&kids(f)[0].getAttribute('val');return /^[0-9a-f]{6}$/i.test(v||'')?'#'+v:def;};
            const gf=kid(sp,'gradFill'),bf=kid(sp,'blipFill');let fill=S.open.includes(k)?'none':col(sp,'#4472c4');
            if(gf){const st=[...gf.getElementsByTagName('a:srgbClr')].map(e=>'#'+e.getAttribute('val')),lin=kid(gf,'lin'),r=gf.getElementsByTagName('a:fillToRect')[0],n=a=>(+r.getAttribute(a)||0)/1000;
              if(st.length>1&&st.every(c=>/^#[0-9a-f]{6}$/i.test(c)))fill=['g',...(r?['r',n('l'),n('t')]:['l',Math.round(((lin&&+lin.getAttribute('ang'))||0)/60000)]),st[0],st[st.length-1]].join('|');}
            if(bf){const bl=bf.getElementsByTagName('a:blip')[0],u=bl&&imgs[at(bl,'embed')];if(/^data:image\/(png|jpe?g);base64,[A-Za-z0-9+\/=]+$/.test(u||''))fill=(kid(bf,'tile')?'tex:':'img:')+u;}
            const extra={},alpha=el=>{const a=el&&el.getElementsByTagName('a:alpha')[0];return a?String(Math.round(100-a.getAttribute('val')/1000)):'';};
            const pf=kid(sp,'pattFill');
            if(pf){const c=n=>{const e=kid(pf,n),v=e&&kids(e)[0]&&kids(e)[0].getAttribute('val');return /^[0-9a-f]{6}$/i.test(v||'')?'#'+v:n==='fgClr'?'#000000':'#ffffff';},pr=pf.getAttribute('prst');
              if(/^\w+$/.test(pr||'')){fill=['pat',pr,c('fgClr'),c('bgClr')].join('|');extra.op=alpha(pf);}}
            else extra.op=alpha(kid(sp,'solidFill')||gf);
            let line=col(kid(sp,'ln'),'#2f528f');
            const L=kid(sp,'ln');
            if(L){const lg=kid(L,'gradFill');extra.lop=alpha(kid(L,'solidFill')||lg);
              if(lg){const st=[...lg.getElementsByTagName('a:srgbClr')].map(e=>'#'+e.getAttribute('val')),lin=kid(lg,'lin');
                if(st.length>1&&st.every(c=>/^#[0-9a-f]{6}$/i.test(c)))line=['g','l',Math.round(((lin&&+lin.getAttribute('ang'))||0)/60000),st[0],st[st.length-1]].join('|');}
              const cp=L.getAttribute('cap'),cm=L.getAttribute('cmpd');
              if(cp==='rnd'||cp==='sq')extra.cap=cp;
              if(/^(dbl|thickThin|thinThick|tri)$/.test(cm||''))extra.cmpd=cm;
              if(kid(L,'round'))extra.join='round';else if(kid(L,'bevel'))extra.join='bevel';
              if(S.open.includes(k)){const end=n=>{const e=kid(L,n),t=e&&e.getAttribute('type'),I={sm:0,med:1,lg:2};
                    return[/^(triangle|stealth|arrow|diamond|oval)$/.test(t||'')?t:'none',e&&(e.getAttribute('w')||e.getAttribute('len'))?String((I[e.getAttribute('w')]??1)*3+(I[e.getAttribute('len')]??1)+1):''];},
                  [h,hs]=end('headEnd'),[t,ts]=end('tailEnd'),[dh,dt]=S.arrowOf(k,{});
                /* panah bawaan bentuk tidak perlu dicatat */
                if(h!==(dh||'none')||t!==(dt||'none')||(hs&&hs!=='5')||(ts&&ts!=='5'))Object.assign(extra,{ah:h,at:t,ahs:hs,ats:ts});}}
            for(const n in extra)if(extra[n]==='')delete extra[n];
            const xf=kid(sp,'xfrm'),at2=n=>xf&&xf.getAttribute(n);
            const rot=Math.round((+at2('rot')||0)/60000);
            const ln=kid(sp,'ln'),lw=ln&&+ln.getAttribute('w')?Math.round(+ln.getAttribute('w')/9525):2;
            let x=`${rot?` data-r="${rot}"`:''}${at2('flipH')==='1'?' data-fx="-1"':''}${at2('flipV')==='1'?' data-fy="-1"':''}`;
            const t=document.createElement('div');t.innerHTML=S.html(k,fill,line,x,css.filter(v=>!v.startsWith('box-shadow')).join(';'));
            const im=t.firstChild;const pd=ln&&kid(ln,'prstDash');const q=n=>sp.getElementsByTagName('a:'+n)[0],num=(e,a)=>Math.round((+e.getAttribute(a)||0)/9525*10)/10,fx={};
            /* bayangan: cari pilihan yang arah & jaraknya paling dekat */
            const inn=q('innerShdw'),sd=inn||sh;
            if(sd){const d=(+sd.getAttribute('dist')||0)/9525,a=(+sd.getAttribute('dir')||0)/60000*Math.PI/180,x=d*Math.cos(a),y=d*Math.sin(a);
              fx.sh=Object.entries(S.shadows).filter(([k])=>/^in/.test(k)===!!inn).map(([k,v])=>[Math.hypot(v[1]-x,v[2]-y),k]).sort((m,n)=>m[0]-n[0])[0][1];}
            const gl=q('glow'),gc=gl&&gl.getElementsByTagName('a:srgbClr')[0],rf=q('reflection'),se=q('softEdge'),bv=q('bevelT'),cam=q('camera');
            if(gc&&/^[0-9a-f]{6}$/i.test(gc.getAttribute('val')))fx.gl='#'+gc.getAttribute('val')+'|'+num(gl,'rad');
            if(rf){const d=num(rf,'dist'),e=+rf.getAttribute('endPos')||0;fx.rf=String((d>=8?6:d>=4?3:0)+(e>=70000?3:e>=45000?2:1));}
            if(se)fx.se=String(num(se,'rad'));
            if(bv&&/^\w+$/.test(bv.getAttribute('prst')||''))fx.bv=bv.getAttribute('prst');
            if(cam&&/^(isometric|perspective|oblique)\w+$/.test(cam.getAttribute('prst')))fx.r3=cam.getAttribute('prst');
            const ds=(nm&&nm.getAttribute('descr')||'');
            let ex={},ta=null;
            try{if(mk&&mk[2])ex=JSON.parse(decodeURIComponent(mk[2]));if(ds.startsWith('altext:'))ta=JSON.parse(decodeURIComponent(ds.slice(7)));}catch{}
            if(Array.isArray(ex.a))ta=ex.a;
            if(Array.isArray(ta))ta.forEach((v,i)=>{if(v!=null)fx[['txt','ts','tc','to','tfx','tdir','tal','tow','tod','tsh','trf','tgl','tbv','tr3','twp','tb','canvas','cvid','cv','cx','cy','txr','tha','txp'][i]]=String(v);});
            /* penyesuaian efek dan tata letak; hanya nilai berbentuk angka, warna, atau nama */
            for(const n of 'sh rf se sdc sdt sds sdb sda sdd rft rfs rfb rfd glt bw bh bbv bbw bbh dpc dps ctc cts mat lit lita rx ry rz rp ktf dfg norot fit ml mr mt mb nowrap tct tot tocap tojn tsh trf tgl tbv tr3 tsdc tsdt tsds tsdb tsda tsdd trft trfs trfb trfd tglt tse tbw tbh tbbv tbbw tbbh tdpc tdps tctc tcts tmat tlit tlita trx try trz trp tktf tdfg'.split(' '))
              if(typeof ex[n]==='string'&&/^(#[0-9a-fA-F]{6}|-?\d+(\.\d+)?|[A-Za-z]+)$/.test(ex[n]))fx[n]=ex[n];
            for(const n of ['atitle','adesc'])if(typeof ex[n]==='string')fx[n]=ex[n];
            if(fx.adesc)im.alt=fx.adesc;
            shapeAt=h.length;S.set(im,{lw,dash:pd?pd.getAttribute('val'):'',...extra,...fx});h+=im.outerHTML;
          }
        }
        if(sh){const px=a=>(+sh.getAttribute(a)||0)/9525,d=px('dist'),ang=(+sh.getAttribute('dir')||0)/60000*Math.PI/180;
          const clr=kids(sh)[0],al=clr&&kid(clr,'alpha'),rgb=clr&&/^[0-9a-f]{6}$/i.test(clr.getAttribute('val')||'')?clr.getAttribute('val'):'000000';
          css.push(`box-shadow:${(d*Math.cos(ang)).toFixed(1)}px ${(d*Math.sin(ang)).toFixed(1)}px ${px('blurRad').toFixed(1)}px rgba(${[0,2,4].map(i=>parseInt(rgb.slice(i,i+2),16)).join(',')},${al?+al.getAttribute('val')/1e5:1})`);}
        const an=tag('wp:anchor'),ti=tag('wp:docPr')&&tag('wp:docPr').getAttribute('title')||'',g=/^algrp:(\w+)$/.exec(ti);
        const lay=[];if(an){const has=n=>tag('wp:wrap'+n),wr=has('None')?(an.getAttribute('behindDoc')==='1'?'behind':'front'):has('Tight')?'tight':has('Through')?'through':has('TopAndBottom')?'tb':has('Square')?'sq':'';
          const off=n=>{const p=tag('wp:position'+n),v=p&&p.getElementsByTagName('wp:posOffset')[0];return v?Math.round(v.textContent/9525):0;},al=n=>{const p=tag('wp:position'+n),v=p&&p.getElementsByTagName('wp:align')[0];return v?v.textContent:'';};
          /* posisi mendatar diukur dari tepi kiri margin */
          const rel=n=>{const p=tag('wp:position'+n);return p?p.getAttribute('relativeFrom'):'';},w=x?Math.round(x.getAttribute('cx')/9525):0,
            X=al('H')==='center'?(colW-w)/2:al('H')==='right'?colW-w:al('H')==='left'?0:off('H')-(rel('H')==='page'?marL:0),
            Y=/^(paragraph|line)$/.test(rel('V'))?off('V'):0;
          if(wr){lay.push(['data-wrap',wr]);
            if(wr==='front'||wr==='behind')css.push('position:absolute',`margin:${Math.round(Y||off('V'))}px 0 0 ${Math.round(X)}px`,`z-index:${wr==='front'?5:-1}`);
            else{const l=Math.round(Math.max(0,Math.min(X,colW-w))),rest=Math.max(0,Math.round(colW-w-l)),t=Math.max(0,Math.round(Y)),right=wr!=='tb'&&l+w/2>colW/2;
              css.push(`float:${right?'right':'left'}`,wr==='tb'?`margin:${t}px ${rest}px 8px ${l}px`:right?`margin:${t}px ${rest}px 8px 12px`:`margin:${t}px 12px 8px ${l}px`);
              if(wr==='tb')lay.push(['data-tbx',l]);
              if(t>0&&(wr==='sq'||wr==='tb'))css.push(`shape-outside:inset(${t}px 0 0 0) margin-box`);}}
          const v={top:'t',center:'m',bottom:'b'}[al('V')],hz={left:'l',center:'c',right:'r'}[al('H')];if(v&&hz)lay.push(['data-posv',v],['data-posh',hz]);}
        if(g)lay.push(['data-grp',g[1]]);
        const put=html=>{const t=document.createElement('div');t.innerHTML=html;const im=t.firstChild;lay.forEach(a=>im.setAttribute(...a));if(css.length)im.style.cssText+=';'+css.join(';');return t.innerHTML;};
        if(sp&&S&&shapeAt>=0&&(lay.length))h=h.slice(0,shapeAt)+put(h.slice(shapeAt));
        if(src&&!sp&&lay.length){h+=put(`<img src="${src}">`);}else if(src&&!sp)h+=`<img src="${src}"${css.length?` style="${css.join(';')}"`:''}>`;
        const box=tag('w:txbxContent');if(box&&!ours)st.after+=blocks(box,st);
      }
    };
    kids(r).forEach(item);flush();
  }
  function inline(el,base,st){
    for(const n of kids(el)){
      const t=n.localName;
      if(t==='r')run(n,base,st);
      else if(t==='hyperlink'){
        const u=rels[at(n,'id')],ok=/^(https?:|mailto:)/i.test(u||'');
        if(ok)st.out+=`<a href="${esc(u)}">`;inline(n,base,st);if(ok)st.out+='</a>';
      }else if(t==='fldSimple'&&dateField(n.getAttribute('w:instr'),null)){
        const q=n.getElementsByTagName('w:r')[0],d=dateField(n.getAttribute('w:instr'),q),pr=kid(q,'rPr');
        const x=n.ownerDocument.createElementNS(n.namespaceURI,'w:r');if(pr)x.appendChild(pr.cloneNode(true));
        x.appendChild(n.ownerDocument.createElementNS(n.namespaceURI,'w:dtSpan'));st.dtHtml=d;run(x,base,st);
      }else if(/^(ins|moveTo|sdt|sdtContent|smartTag|customXml|fldSimple)$/.test(t))inline(n,base,st);
    }
  }
  /* teks sebelum+sampai hasil field SEQ (nomor) dan sisanya */
  function capInfo(p){
    let text='',instr='',end=-1,simple=null,phase=0;
    for(const e of p.getElementsByTagName('*')){
      const n=e.localName;
      if(n==='fldSimple'&&end<0&&/^\s*SEQ\s/.test(at(e,'instr')||'')){instr=at(e,'instr');simple=e;}
      else if(n==='fldChar'&&end<0){const t=at(e,'fldCharType');if(t==='begin'){phase=1;instr='';}else if(t==='separate')phase=2;else{if(/^\s*SEQ\s/.test(instr))end=text.length;phase=0;}}
      else if(n==='instrText'&&phase===1)instr+=e.textContent;
      else if((n==='t'||n==='tab')&&e.parentNode.localName==='r'){text+=n==='tab'?' ':e.textContent;
        if(simple){let a=e;while(a&&a!==simple)a=a.parentNode;if(a)end=text.length;}}
    }
    const m=/^\s*SEQ\s+"?([^\s"\\]+)/.exec(instr);if(!m||end<0)return null;
    const f=/\\\*\s*(alphabetic|ALPHABETIC|roman|Roman|ROMAN)\b/.exec(instr);
    return {label:m[1].replace(/_/g,' '),awal:text.slice(0,end),sisa:text.slice(end),f:f?{alphabetic:'a',ALPHABETIC:'A',roman:'i',Roman:'I',ROMAN:'I'}[f[1]]:''};
  }
  function para(p,ctx){
    const pr=kid(p,'pPr'),id=val(pr,'pStyle')||defP,cs=chain(id);
    const own=pProps(pr,{}),styled={...baseP},r={...baseR};
    for(const s of ctx.tbl||[])pProps(kid(s,'pPr'),styled),rProps(kid(s,'rPr'),r,fonts);
    for(const s of ctx.cond||[])pProps(kid(s,'pPr'),styled),rProps(kid(s,'rPr'),r,fonts);
    for(const s of cs)pProps(kid(s,'pPr'),styled),rProps(kid(s,'rPr'),r,fonts);
    const num=own.num??styled.num,ilvl=own.ilvl??styled.ilvl??0,lv=num&&num!=='0'?level(num,ilvl):null;
    const o={...styled,...(lv?pProps(kid(lv,'pPr'),{}):{}),...own};
    const st={out:'',after:'',fld:false,notes:ctx.notes};
    inline(p,r,st);
    st.out=st.out.replace(/<\/span><!--\/cbdr--><span class="cbdr"[^>]*>/g,'').replace(/<\/span><!--\/cshd--><span class="cshd"[^>]*>/g,'').replace(/<!--\/c(bdr|shd)-->/g,'');
    const name=(val(cs[cs.length-1],'name')||'').toLowerCase();
    const h=/^heading ([1-6])/.exec(name),tag=h?'h'+h[1]:o.lvl<6?'h'+(o.lvl+1):'p';
    const bm=tag[0]==='h'&&[...p.getElementsByTagName('w:bookmarkStart')].map(e=>at(e,'name')).find(x=>/^_Toc\w+$/.test(x||''));
    const ws=root.WordStyles&&root.WordStyles.byWord(name),sc=ws&&ws.t==='p'&&tag==='p'?ws.cls:'';
    const cls=(bm?` id="${bm}"`:'')+(sc?` class="${sc}"`:'');
    /* pemisah section: jenisnya tercatat di sectPr section berikutnya */
    const sp=kid(kid(p,'pPr'),'sectPr');
    if(sp){const all=[...p.ownerDocument.getElementsByTagNameNS(p.namespaceURI,'sectPr')].filter(e=>e.parentNode.localName!=='sectPrChange');
      const v=val(all[all.indexOf(sp)+1],'type'),t=/^(continuous|evenPage|oddPage)$/.test(v)?v:'nextPage';
      const n={nextPage:'halaman berikutnya',continuous:'berkesinambungan',evenPage:'halaman genap',oddPage:'halaman ganjil'}[t];
      st.after+=`<div class="${t==='continuous'?'sec':'sec pb'}" data-sec="${t}" style="${t==='continuous'?'':'page-break-after:always;'}border-top:3px double #999;text-align:center;color:#999;font-size:9pt" contenteditable="false">Pemisah section (${n})</div>`;}
    /* paragraf kosong: tingginya mengikuti format tanda paragraf */
    if(!st.out){const m=kid(pr,'rPr');if(m)rProps(m,r,fonts);}
    /* "Jangan tambah spasi antar paragraf bergaya sama" */
    if(o.cs){const same=x=>x&&x.localName==='p'&&(val(kid(x,'pPr'),'pStyle')||defP)===id;
      if(same(p.previousElementSibling))o.before=0;if(same(p.nextElementSibling))o.after=0;}
    /* batas paragraf yang diatur langsung pada paragraf, beserta jaraknya dari teks (pt) */
    let bdr='';
    for(const e of kids(kid(pr,'pBdr'))){const side=e.localName==='start'?'left':e.localName==='end'?'right':e.localName,v=at(e,'val');
      if(!/^(top|bottom|left|right)$/.test(side)||v==='nil'||v==='none')continue;
      const line={dotted:'dotted',dashed:'dashed',double:'double'}[v]||'solid',w=Math.max(line==='double'?2.25:.75,(+at(e,'sz')||4)/8);
      bdr+=`;border-${side}:${w}pt ${line} ${hex(at(e,'color'))||'#000000'};padding-${side}:${+at(e,'space')||0}pt`;}
    /* Di Word tinggi baris mengikuti teks di baris itu, bukan font gaya paragraf. Di CSS font paragraf jadi tinggi minimum tiap baris,
       jadi pakai font teks terkecil; teks yang lebih besar tetap meninggikan barisnya sendiri. */
    /* simbol bullet/nomor di Word mengikuti ukuran tanda paragraf (atau level daftar), bukan ukuran teks */
    const mks=lv&&rProps(kid(lv,'rPr'),rProps(kid(pr,'rPr'),{...r},fonts),fonts).sz;
    if(st.min){r.sz=st.min.sz;r.font=st.min.font;}
    const css=pCss(o,!!lv,r.font)+';'+rCss(r)+bdr+(mks&&mks!==r.sz?';--mks:'+mks+'pt':'');
    const lh=lineOf(o,r.font);
    const data=(lh!==null?` data-line="${o.line||240}" data-lh="${lh}"`:'')+(o.kn?' data-kn="1"':'')+(tag==='p'&&o.lvl>=6&&o.lvl<9?` data-olvl="${o.lvl+1}"`:'');
    const pp=ppData(o),extra=(Object.keys(pp).length?` data-pp="${JSON.stringify(pp).replace(/"/g,'&quot;')}"`:'')+(pp.ctx?' data-ctx=""':'')+(pp.noln?' data-noln=""':'')+
      (o.tabs&&o.tabs.length?` data-tabs="${o.tabs.map(t=>`${t.p},${t.a},${t.l}`).join(' ')}"`:'');
    const body=st.out||'<br>';
    /* keterangan Word: paragraf berfield SEQ menjadi p.cap */
    const q=!lv&&tag==='p'&&!/<(img|table|div|math)\b/.test(st.out)&&capInfo(p);
    if(q){const id=[...p.getElementsByTagName('w:bookmarkStart')].map(e=>at(e,'name')).find(x=>/^_Toc\w+$/.test(x||''));
      const x=(o.brk?'<div class="pb" style="page-break-after:always" contenteditable="false"></div>':''),ch=/(\d+)([-.:—–])\S+$/.exec(q.awal);
      return {html:x+`<p class="cap"${id?` id="${id}"`:''} data-l="${esc(q.label).replace(/"/g,'&quot;')}"${q.f?` data-f="${q.f}"`:''}${ch?` data-ch="1" data-sep="${ch[2]}"`:''}${q.awal.startsWith(q.label)?'':' data-x="1"'} style="${css}"><b>${esc(q.awal)}</b>${esc(q.sisa)}</p>`+st.after};}
    const brk=o.brk?'<div class="pb" style="page-break-after:always" contenteditable="false"></div>':'';
    if(lv){
      const fmt=val(lv,'numFmt'),ol=fmt!=='bullet'&&fmt!=='none';
      const type={lowerLetter:'lower-alpha',upperLetter:'upper-alpha',lowerRoman:'lower-roman',upperRoman:'upper-roman'}[fmt]||(ol?'decimal':'disc');
      const k=num+':'+ilvl,n=count[k]=(count[k]??(+val(lv,'start')||1)-1)+1;
      for(const x in count)if(x.startsWith(num+':')&&+x.split(':')[1]>ilvl)delete count[x];
      const left=+(pProps(kid(lv,'pPr'),{}).left??0)||360*(ilvl+1);
      const L=root.WordList,spec=L&&JSON.stringify(Array.from({length:9},(_,i)=>{const d=level(num,i);
        return d?L.fromWord(val(d,'numFmt')||'decimal',val(d,'lvlText')||'',!!kid(d,'isLgl')):L.BASE[ol?'ol':'ul'][i];}));
      return {spec,left,li:`<li${sc?` class="${sc}"`:''}${data}${extra} style="${css}">${body}`,ilvl,tag:ol?'ol':'ul',num,n,type,pre:brk,after:st.after};
    }
    return {html:brk+(st.after&&!st.out?'':`<${tag}${cls}${data}${extra} style="${css}">${body}</${tag}>`)+st.after};
  }
  function table(t,ctx){
    const tp=kid(t,'tblPr'),ts=chain(val(tp,'tblStyle'));
    const bd={};for(const s of [...ts.map(s=>kid(s,'tblPr')),tp])for(const e of kids(kid(s,'tblBorders')))bd[e.localName]=e;
    const border=e=>{const v=at(e,'val');if(e&&root.WordBorders&&root.WordBorders.custom(v))return `${root.WordBorders.tile(v,(+at(e,'sz')||4)/6,'#000').h}px solid transparent`;return !e||v==='nil'||v==='none'?'none':`${Math.max(1,(+at(e,'sz')||4)/6).toFixed(1)}px ${{dotted:'dotted'}[v]||'solid'} ${hex(at(e,'color'))||'#000'}`;};
    const grid=kids(kid(t,'tblGrid'),'gridCol').map(g=>+at(g,'w'));
    const rows=kids(t,'tr').map(tr=>{let col=0;return kids(tr,'tc').map(tc=>{
      const p=kid(tc,'tcPr'),span=+val(p,'gridSpan')||1,vm=kid(p,'vMerge');
      const c={tc,p,col,span,rs:1,cont:vm&&at(vm,'val')!=='restart'};col+=span;return c;});});
    rows.forEach((row,i)=>row.forEach(c=>{if(!c.cont)for(let j=i+1;j<rows.length&&rows[j].some(d=>d.col===c.col&&d.cont);j++)c.rs++;}));
    /* opsi gaya tabel (tblLook): baris judul/total, kolom pertama/terakhir, belang */
    const lk=kid(tp,'tblLook'),bits=parseInt(at(lk,'val')||'04A0',16);
    const flag=(a,bit)=>{const v=at(lk,a);return v!==null&&v!==undefined?!/^(0|false|off)$/.test(v):!!(bits&bit);};
    const look={fr:flag('firstRow',32),lr:flag('lastRow',64),fc:flag('firstColumn',128),lc:flag('lastColumn',256),hb:!flag('noHBand',512),vb:!flag('noVBand',1024)};
    const conds={};for(const s of ts)for(const e of kids(s,'tblStylePr'))(conds[at(e,'type')]=conds[at(e,'type')]||[]).push(e);
    const rowBand=+val(kid(ts[ts.length-1],'tblPr'),'tblStyleRowBandSize')||1,colBand=+val(kid(ts[ts.length-1],'tblPr'),'tblStyleColBandSize')||1;
    const condFor=(i,c)=>{                       // urutan = prioritas naik
      const a=[],firstR=look.fr&&i===0,lastR=look.lr&&i===rows.length-1,firstC=look.fc&&c.col===0,lastC=look.lc&&c.col+c.span>=grid.length;
      if(look.vb&&!firstC&&!lastC)a.push(Math.floor((c.col-(look.fc?1:0))/colBand)%2?'band2Vert':'band1Vert');
      if(look.hb&&!firstR&&!lastR)a.push(Math.floor((i-(look.fr?1:0))/rowBand)%2?'band2Horz':'band1Horz');
      if(firstC)a.push('firstCol');if(lastC)a.push('lastCol');if(firstR)a.push('firstRow');if(lastR)a.push('lastRow');
      return a;
    };
    let bandFill=null;
    const html=rows.map((row,i)=>'<tr>'+row.filter(c=>!c.cont).map(c=>{
      const own=kid(c.p,'tcBorders'),w=grid.slice(c.col,c.col+c.span).reduce((a,b)=>a+b,0);
      const types=condFor(i,c),cond=types.flatMap(k=>conds[k]||[]);
      const cb={};let cfill=null;
      for(const k of types)for(const e of conds[k]||[]){
        const tcp=kid(e,'tcPr'),sh=hex(val(tcp,'shd','fill'));if(sh){cfill=sh;if(k==='band1Horz')bandFill=sh;}
        const row_=/Row|Horz/.test(k),b={};for(const x of kids(kid(tcp,'tcBorders')))b[x.localName]=x;
        /* tepi dalam wilayah bersyarat memakai insideH / insideV */
        const set=(side,x)=>{if(x)cb[side]=x;};
        set('top',row_?b.top:b.top||b.insideH);set('bottom',row_?b.bottom:b.bottom||b.insideH);
        set('left',row_?(c.col?b.insideV:b.left):b.left);set('right',row_?(c.col+c.span<grid.length?b.insideV:b.right):b.right);
      }
      const fill=kid(c.p,'shd')?hex(val(c.p,'shd','fill')):cfill||hex(val(kid(ts[ts.length-1],'tcPr'),'shd','fill'));
      const edge={top:i?'insideH':'top',bottom:i+c.rs<rows.length?'insideH':'bottom',left:c.col?'insideV':'left',right:c.col+c.span<grid.length?'insideV':'right'};
      let dgb='';
      const css=Object.keys(edge).map(s=>{const e=kid(own,s)||cb[s]||bd[edge[s]],v=at(e,'val');
        if(e&&root.WordBorders&&root.WordBorders.custom(v))dgb+=` data-b${s[0]}="${v}|${Math.max(.34,+((+at(e,'sz')||4)/6).toFixed(2))}|${hex(at(e,'color'))||'#000000'}"`;
        return `border-${s}:${border(e)}`;});
      /* margin sel Word: atas/bawah 0, kiri/kanan 108 twip bila tidak ditentukan */
      const mar=side=>{for(const e of [kid(c.p,'tcMar'),kid(tp,'tblCellMar'),...ts.map(s=>kid(kid(s,'tblPr'),'tblCellMar')).reverse()]){const m=kid(e,side)||kid(e,side==='left'?'start':side==='right'?'end':side);if(m)return +at(m,'w')||0;}return side==='left'||side==='right'?108:0;};
      let dga=dgb;
      for(const[k,tag]of[['d','tl2br'],['u','tr2bl']]){const e=kid(own,tag),v=border(e);if(v==='none')continue;
        const t=at(e,'val'),px=Math.max(.34,+((+at(e,'sz')||4)/6).toFixed(2)),col=hex(at(e,'color'))||'#000000';dga+=` data-dg${k}="${t==='single'?'solid':t}|${px}|${col}"`;css.push(`--dg${k}:${col}`,`--dg${k}w:${Math.max(.6,px/2)}px`);}
      css.push('padding:'+['top','right','bottom','left'].map(x=>pt(mar(x))).join(' '));
      if(w)css.push('width:'+pt(w));if(fill)css.push('background-color:'+fill);
      const va=val(c.p,'vAlign');if(va)css.push('vertical-align:'+(va==='center'?'middle':va));
      return `<td${c.span>1?` colspan="${c.span}"`:''}${c.rs>1?` rowspan="${c.rs}"`:''}${dga} style="${css.join(';')}">${blocks(c.tc,{...ctx,tbl:ts,cond})}</td>`;
    }).join('')+'</tr>').join('');
    const trs=kids(t,'tr');let rep=0;while(rep<trs.length){const h=kid(kid(trs[rep],'trPr'),'tblHeader');if(!h||/^(0|false|off)$/.test(at(h,'val')||''))break;rep++;}
    const flags=ts.length?(look.fr?' data-hdr="1"':'')+(look.hb&&bandFill?` data-band="1" data-bandc="${bandFill}"`:'')+(look.fc?' data-fc="1"':'')+(look.lr?' data-lr="1"':'')+(look.lc?' data-lc="1"':''):'';
    const fp=kid(tp,'tblpPr');let fl='';if(fp){
      const px=a=>Math.round((+at(fp,a)||0)/15),tw=Math.round(kids(kid(t,'tblGrid'),'gridCol').reduce((n,g)=>n+(+at(g,'w')||0),0)/15),
        spec=at(fp,'tblpXSpec'),xs={left:'l',inside:'l',center:'c',right:'r',outside:'r'}[spec],rest=Math.max(0,colW-tw),
        X=Math.round(Math.max(0,Math.min(rest,xs?(xs==='c'?rest/2:xs==='r'?rest:0):px('tblpX')-(at(fp,'horzAnchor')==='page'?marL:0)))),
        Y=at(fp,'vertAnchor')==='text'?Math.max(0,px('tblpY')):0,td=at(fp,'rightFromText')||at(fp,'leftFromText')?Math.max(px('rightFromText'),px('leftFromText')):12,
        wrap=!tw||rest>60,right=wrap&&X+tw/2>colW/2;
      fl=` data-free="1" data-tx="${X}" data-td="${td}"${xs?` data-xs="${xs}"`:''} style="${wrap?`float:${right?'right':'left'};`:''}margin:${right?`${Y}px ${Math.round(rest-X)}px 8px ${td}px`:`${Y}px ${td}px 8px ${X}px`}${wrap&&Y>0?`;shape-outside:inset(${Y}px 0 0 0) margin-box`:''}"`;}
    return `<table${rep?` data-rep="${rep}"`:''}${flags}${fl}><tbody>${html}</tbody></table>`;
  }
  /* Daftar isi (field TOC, boleh melintasi banyak paragraf) dijadikan blok .toc agar bisa diperbarui.
     Tabel gambar (\c, \a) tidak ikut. */
  const tocAt=new Map(),tocSkip=new Set();
  {const ps=[...kid(doc,'body').getElementsByTagNameNS(kid(doc,'body').namespaceURI,'p')],stack=[];
    ps.forEach((p,i)=>{for(const e of p.getElementsByTagName('*')){
      const n=e.localName;
      if(n==='fldChar'){const t=at(e,'fldCharType');
        if(t==='begin')stack.push({instr:'',i,open:true});
        else if(t==='separate'){if(stack.length)stack[stack.length-1].open=false;}
        else{const f=stack.pop();
          if(f&&/^\s*TOC\b/.test(f.instr)){
            const list=ps.slice(f.i,i+1),first=list[0];
            /* paragraf penutup field yang juga berisi teks biasa, atau pemisah section: biarkan apa adanya */
            if(list.every(x=>x.parentNode===first.parentNode&&!x.getElementsByTagName('w:sectPr').length)){
              let prev=first.previousElementSibling;while(prev&&/^bookmark/.test(prev.localName))prev=prev.previousElementSibling;
              const head=prev&&prev.localName==='p'&&styleName(prev)==='toc heading'?prev:null;
              const start=head||first;
              tocAt.set(start,{list,head,instr:f.instr});list.forEach(x=>tocSkip.add(x));tocSkip.delete(start);
            }}}}
      else if(n==='instrText'&&stack.length&&stack[stack.length-1].open)stack[stack.length-1].instr+=e.textContent;
    }});}
  function styleName(p){const cs=chain(val(kid(p,'pPr'),'pStyle')||defP);return (val(cs[cs.length-1],'name')||'').toLowerCase();}
  function tocBlock({list,head,instr}){
    const gbr=/\\([ac])\s*"?([^"\\]+?)"?\s*(?:\\|$)/.exec(instr);if(gbr)head=null;
    const range=/\\o\s*"?(\d)-(\d)/.exec(instr),o={title:head?head.textContent.trim():'',nums:false,right:true,leader:'dotted',link:/\\h\b/.test(instr),fmt:'',map:{},st:{}};
    for(let l=range?+range[1]:1;l<=(range?+range[2]:3);l++)o.map[l]=l;
    const rows=[];let brk='';
    if(head)o.titleCss=((/ style="([^"]*)"/.exec(para(head,{notes:[]}).html||'')||[])[1]||'').replace(/&quot;/g,"'");
    for(const p of list){
      const parts=[''];let run=null,anchor='';
      for(const e of p.getElementsByTagName('*')){
        const n=e.localName,inRun=e.parentNode.localName==='r';
        if(n==='hyperlink')anchor=anchor||at(e,'anchor')||'';
        else if(inRun&&n==='t'){parts[parts.length-1]+=e.textContent;run=run||e.parentNode;}
        else if(inRun&&n==='tab')parts.push('');
        else if(inRun&&n==='br'&&at(e,'type')==='page')brk='<div class="pb" style="page-break-after:always" contenteditable="false"></div>';
      }
      if(!parts.join('').trim())continue;
      const no=parts.length>1?parts.pop().trim():'',text=parts.join(' ').trim(),m=/^toc ([1-9])/.exec(styleName(p)),lv=m?+m[1]:1;
      if(no)o.nums=true;
      if(!o.st[lv]){
        const r={...baseR};for(const s of chain(val(kid(p,'pPr'),'pStyle')||defP))rProps(kid(s,'rPr'),r,fonts);
        rProps(kid(run,'rPr'),r,fonts);const css=rCss(r),get=k=>{const x=new RegExp('(?:^|;)\\s*'+k+':\\s*([^;]+)').exec(css);return x?x[1].trim():'';};
        o.st[lv]={size:parseFloat(get('font-size'))||0,b:/bold|[6-9]00/.test(get('font-weight')),i:get('font-style')==='italic',font:get('font-family').replace(/"/g,"'")};
        const tab=[...p.getElementsByTagName('w:tab')].find(t=>at(t,'leader'));
        if(tab)o.leader={hyphen:'dashed',underscore:'solid',none:'none'}[at(tab,'leader')]||'dotted';
        else if(!rows.length)o.leader='none';
      }
      rows.push({lv,text,no,anchor});
    }
    if(gbr){
      const label=gbr[2].trim().replace(/_/g,' '),t={label,nums:!/\\n\b/.test(instr),right:true,leader:o.leader,link:o.link,fmt:'',incl:gbr[1]==='c',pakai:false,gaya:'ens'};
      const gl=({text,no,anchor})=>{const h=anchor&&t.link?`<a href="#${esc(anchor)}">${esc(text)}</a>`:esc(text);
        return no&&t.nums?`<p class="s-tof tl">${h}<i style="border-bottom:${t.leader==='none'?'0':'1px '+t.leader}"></i><span>${esc(no)}</span></p>`:`<p class="s-tof">${h}</p>`;};
      return `<div class="tof" data-l="${esc(label).replace(/"/g,'&quot;')}" data-o="${esc(JSON.stringify(t)).replace(/"/g,'&quot;')}">${rows.map(gl).join('')}</div>${brk}`;
    }
    const line=({lv,text,no,anchor})=>{const x=o.st[lv]||{};
      const css=`margin:0 0 5pt ${(lv-1)*20}px;${x.font?`font-family:${x.font};`:''}${x.size?`font-size:${x.size}pt;`:''}${x.b?'font-weight:700;':''}${x.i?'font-style:italic;':''}`;
      const t=anchor&&o.link?`<a href="#${esc(anchor)}">${esc(text)}</a>`:esc(text);
      if(!no)return `<p style="${css}">${t}</p>`;
      return `<p class="tl" style="${css}">${t}<i style="border-bottom:${o.leader==='none'?'0':'1px '+o.leader}"></i><span style="float:right">${esc(no)}</span></p>`;};
    return `<div class="toc" data-o="${esc(JSON.stringify(o)).replace(/"/g,'&quot;')}">${o.title?`<p${o.titleCss?` style="${o.titleCss}"`:''}><b>${esc(o.title)}</b></p>`:''}${rows.map(line).join('')}</div>${brk}`;
  }
  function blocks(el,ctx){
    let out='';const open=[];
    const close=d=>{while(open.length>d)out+=`</li></${open.pop().tag}>`;};
    const walk=e=>{for(const n of kids(e)){
      const t=n.localName;
      if(tocSkip.has(n))continue;
      if(tocAt.has(n)){close(0);out+=tocBlock(tocAt.get(n));continue;}
      if(t==='p'){
        const x=para(n,ctx);
        if(!x.li){close(0);out+=x.html;continue;}
        if(x.pre){close(0);out+=x.pre;}
        close(x.ilvl+1);
        const top=open[x.ilvl];
        /* daftar induk baru yang tidak mulai dari 1: nomor awal ditaruh di butir pertama */
        const fresh=!open.length||(!x.ilvl&&(top.tag!==x.tag||top.num!==x.num));
        const cont=fresh&&x.tag==='ol'&&x.n>1&&seen.has(x.num);   /* numId yang sama muncul lagi: lanjutan */
        if(x.tag==='ol')seen.add(x.num);
        if(fresh&&!cont&&x.tag==='ol'&&x.n>1)x.li=x.li.replace('<li','<li data-start="'+x.n+'"');
        if(top&&(top.tag!==x.tag||top.num!==x.num))close(x.ilvl);
        if(open.length===x.ilvl+1)out+='</li>';
        while(open.length<=x.ilvl){
          out+=`<${x.tag}${x.tag==='ol'?` start="${x.n}"`:''} ${!open.length&&x.spec?` data-ls="${esc(x.spec)}"`:''}${!open.length&&cont?' data-cont="1"':''} style="${x.spec?'':'list-style-type:'+x.type+';'}padding-left:${pt(Math.max(180,x.left-(open.length?open[open.length-1].left:0)))}">`;
          open.push({tag:x.tag,num:x.num,left:x.left});if(open.length<=x.ilvl)out+='<li>';
        }
        out+=x.li;
        if(x.after){close(0);out+=x.after;}
      }else if(t==='tbl'){close(0);out+=table(n,ctx);}
      else if(/^(sdt|sdtContent|customXml|ins)$/.test(t))walk(n);
    }};
    walk(el);close(0);return out;
  }
  const notes=[];
  let html=blocks(kid(doc,'body'),{notes});
  if(notes.length){
    const files={f:await xml('word/footnotes.xml'),e:await xml('word/endnotes.xml')};
    html+='<hr>'+notes.map((k,i)=>{const n=kids(files[k[0]]).find(x=>at(x,'id')===k.slice(1));
      return `<p style="font-size:9pt">${i+1}. ${esc(n?kids(n,'p').map(p=>p.textContent).join(' '):'')}</p>`;}).join('');
  }
  return html;
}
root.WordRead={read,dateField};
})(typeof window!=='undefined'?window:globalThis);
