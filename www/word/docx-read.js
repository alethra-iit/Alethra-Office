/* Pembaca isi .docx -> HTML dengan format dipertahankan. Mengekspos window.WordRead. */
(function(root){
'use strict';
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const kids=(e,n)=>e?[...e.childNodes].filter(x=>x.nodeType===1&&(!n||x.localName===n)):[];
const kid=(e,n)=>kids(e,n)[0]||null;
const at=(e,a)=>e?(e.getAttribute('w:'+a)??e.getAttribute('r:'+a)??e.getAttribute(a)):null;
const val=(e,n,a)=>at(kid(e,n),a||'val');
const HL={yellow:'ffff00',green:'00ff00',cyan:'00ffff',magenta:'ff00ff',blue:'0000ff',red:'ff0000',darkBlue:'000080',darkCyan:'008080',darkGreen:'008000',darkMagenta:'800080',darkRed:'800000',darkYellow:'808000',darkGray:'808080',lightGray:'c0c0c0',black:'000000',white:'ffffff'};
const hex=v=>/^[0-9a-f]{6}$/i.test(v||'')?'#'+v:null;
const pt=tw=>+(tw/20).toFixed(2)+'pt';

/* properti XML -> objek datar; yang belakangan menimpa */
function rProps(p,o,fonts){
  for(const e of kids(p)){
    const n=e.localName,v=at(e,'val'),on=!/^(0|false|off|none)$/.test(v||'');
    if({b:1,i:1,strike:1,dstrike:1,caps:1,smallCaps:1,vanish:1}[n])o[n]=on;
    else if(n==='u')o.u=on?v||'single':false;
    else if(n==='color')o.color=hex(v);
    else if(n==='sz')o.sz=v/2;
    else if(n==='highlight')o.hl=HL[v]?'#'+HL[v]:null;
    else if(n==='shd')o.shd=hex(at(e,'fill'));
    else if(n==='vertAlign')o.va=v;
    else if(n==='spacing')o.ls=v/20;
    else if(n==='rFonts'){const f=at(e,'ascii')||fonts[(at(e,'asciiTheme')||'').slice(0,5)];if(f)o.font=f;}
  }
  return o;
}
function pProps(p,o){
  for(const e of kids(p)){
    const n=e.localName;
    if(n==='jc')o.jc={center:'center',right:'right',end:'right',both:'justify',distribute:'justify'}[at(e,'val')]||'left';
    else if(n==='spacing'||n==='ind')for(const a of e.attributes)o[a.localName||a.name.split(':').pop()]=a.value;
    else if(n==='shd')o.shd=hex(at(e,'fill'));
    else if(n==='pageBreakBefore')o.brk=!/^(0|false)$/.test(at(e,'val')||'');
    else if(n==='outlineLvl')o.lvl=+at(e,'val');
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
function pCss(o,inList){
  const c=['margin-top:'+pt(+o.before||0),'margin-bottom:'+pt(+o.after||0)];
  if(o.jc)c.push('text-align:'+o.jc);
  if(o.line)c.push('line-height:'+((o.lineRule||'auto')==='auto'?+(o.line/240).toFixed(3):pt(+o.line)));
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
  const count={};

  function run(r,base,st){
    const p=kid(r,'rPr');let o={...base};
    for(const s of chain(val(p,'rStyle')))rProps(kid(s,'rPr'),o,fonts);
    rProps(p,o,fonts);if(o.vanish)return '';
    let h='';const flush=()=>{if(h){st.out+=`<span style="${rCss(o)}">${h}</span>`;h='';}};
    const item=c=>{
      const n=c.localName;
      if(n==='fldChar'){const t=at(c,'fldCharType');st.fld=t==='begin';}
      else if(st.fld)return;
      else if(n==='t')h+=esc(c.textContent).replace(/ {2}/g,' \u00a0');
      else if(n==='tab')h+='&emsp;';
      else if(n==='noBreakHyphen')h+='\u2011';
      else if(n==='br'){const t=at(c,'type');if(t==='page')st.after+='<div class="pb" style="page-break-after:always" contenteditable="false"></div>';
        else if(t==='column')st.after+='<div class="cb" style="break-after:column" contenteditable="false"></div>';else h+='<br>';}
      else if(n==='footnoteReference'||n==='endnoteReference'){const k=n[0]+at(c,'id');st.notes.push(k);h+=`<sup>${st.notes.length}</sup>`;}
      else if(n==='AlternateContent')kids(kid(c,'Choice')||kid(c,'Fallback')).forEach(item);
      else if(n==='drawing'||n==='pict'){
        const tag=x=>c.getElementsByTagName(x)[0],b=tag('a:blip'),v=tag('v:imagedata'),x=tag('wp:extent');
        const src=imgs[b?at(b,'embed'):v&&at(v,'id')];
        if(src)h+=`<img src="${src}"${x?` style="width:${Math.round(x.getAttribute('cx')/9525)}px;height:${Math.round(x.getAttribute('cy')/9525)}px"`:''}>`;
        const box=tag('w:txbxContent');if(box)st.after+=blocks(box,st);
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
      }else if(/^(ins|moveTo|sdt|sdtContent|smartTag|customXml|fldSimple)$/.test(t))inline(n,base,st);
    }
  }
  function para(p,ctx){
    const pr=kid(p,'pPr'),id=val(pr,'pStyle')||defP,cs=chain(id);
    const own=pProps(pr,{}),styled={...baseP},r={...baseR};
    for(const s of ctx.tbl||[])pProps(kid(s,'pPr'),styled),rProps(kid(s,'rPr'),r,fonts);
    for(const s of cs)pProps(kid(s,'pPr'),styled),rProps(kid(s,'rPr'),r,fonts);
    const num=own.num??styled.num,ilvl=own.ilvl??styled.ilvl??0,lv=num&&num!=='0'?level(num,ilvl):null;
    const o={...styled,...(lv?pProps(kid(lv,'pPr'),{}):{}),...own};
    const st={out:'',after:'',fld:false,notes:ctx.notes};
    inline(p,r,st);
    const name=(val(cs[cs.length-1],'name')||'').toLowerCase();
    const h=/^heading ([1-6])/.exec(name),tag=h?'h'+h[1]:o.lvl<6?'h'+(o.lvl+1):'p';
    const cls=name==='title'?' class="s-title"':'';
    const css=pCss(o,!!lv)+';'+rCss(r);
    const body=st.out||'<br>';
    const brk=o.brk?'<div class="pb" style="page-break-after:always" contenteditable="false"></div>':'';
    if(lv){
      const fmt=val(lv,'numFmt'),ol=fmt!=='bullet'&&fmt!=='none';
      const type={lowerLetter:'lower-alpha',upperLetter:'upper-alpha',lowerRoman:'lower-roman',upperRoman:'upper-roman'}[fmt]||(ol?'decimal':'disc');
      const k=num+':'+ilvl,n=count[k]=(count[k]??(+val(lv,'start')||1)-1)+1;
      for(const x in count)if(x.startsWith(num+':')&&+x.split(':')[1]>ilvl)delete count[x];
      return {li:`<li style="${css}">${body}`,ilvl,tag:ol?'ol':'ul',num,n,type,pre:brk,after:st.after};
    }
    return {html:brk+(st.after&&!st.out?'':`<${tag}${cls} style="${css}">${body}</${tag}>`)+st.after};
  }
  function table(t,ctx){
    const tp=kid(t,'tblPr'),ts=chain(val(tp,'tblStyle'));
    const bd={};for(const s of [...ts.map(s=>kid(s,'tblPr')),tp])for(const e of kids(kid(s,'tblBorders')))bd[e.localName]=e;
    const border=e=>{const v=at(e,'val');return !e||v==='nil'||v==='none'?'none':`${Math.max(1,(+at(e,'sz')||4)/6).toFixed(1)}px ${{dashed:'dashed',dotted:'dotted',double:'double'}[v]||'solid'} ${hex(at(e,'color'))||'#000'}`;};
    const grid=kids(kid(t,'tblGrid'),'gridCol').map(g=>+at(g,'w'));
    const rows=kids(t,'tr').map(tr=>{let col=0;return kids(tr,'tc').map(tc=>{
      const p=kid(tc,'tcPr'),span=+val(p,'gridSpan')||1,vm=kid(p,'vMerge');
      const c={tc,p,col,span,rs:1,cont:vm&&at(vm,'val')!=='restart'};col+=span;return c;});});
    rows.forEach((row,i)=>row.forEach(c=>{if(!c.cont)for(let j=i+1;j<rows.length&&rows[j].some(d=>d.col===c.col&&d.cont);j++)c.rs++;}));
    const html=rows.map((row,i)=>'<tr>'+row.filter(c=>!c.cont).map(c=>{
      const own=kid(c.p,'tcBorders'),w=grid.slice(c.col,c.col+c.span).reduce((a,b)=>a+b,0),fill=hex(val(c.p,'shd','fill'));
      const edge={top:i?'insideH':'top',bottom:i+c.rs<rows.length?'insideH':'bottom',left:c.col?'insideV':'left',right:c.col+c.span<grid.length?'insideV':'right'};
      const css=Object.keys(edge).map(s=>`border-${s}:${border(kid(own,s)||bd[edge[s]])}`);
      if(w)css.push('width:'+pt(w));if(fill)css.push('background-color:'+fill);
      const va=val(c.p,'vAlign');if(va)css.push('vertical-align:'+(va==='center'?'middle':va));
      return `<td${c.span>1?` colspan="${c.span}"`:''}${c.rs>1?` rowspan="${c.rs}"`:''} style="${css.join(';')}">${blocks(c.tc,{...ctx,tbl:ts})}</td>`;
    }).join('')+'</tr>').join('');
    const trs=kids(t,'tr');let rep=0;while(rep<trs.length){const h=kid(kid(trs[rep],'trPr'),'tblHeader');if(!h||/^(0|false|off)$/.test(at(h,'val')||''))break;rep++;}
    return `<table${rep?` data-rep="${rep}"`:''}><tbody>${html}</tbody></table>`;
  }
  function blocks(el,ctx){
    let out='';const open=[];
    const close=d=>{while(open.length>d)out+=`</li></${open.pop().tag}>`;};
    const walk=e=>{for(const n of kids(e)){
      const t=n.localName;
      if(t==='p'){
        const x=para(n,ctx);
        if(!x.li){close(0);out+=x.html;continue;}
        if(x.pre){close(0);out+=x.pre;}
        close(x.ilvl+1);
        const top=open[x.ilvl];
        if(top&&(top.tag!==x.tag||top.num!==x.num))close(x.ilvl);
        if(open.length===x.ilvl+1)out+='</li>';
        while(open.length<=x.ilvl){
          out+=`<${x.tag}${x.tag==='ol'?` start="${x.n}"`:''} style="list-style-type:${x.type}">`;
          open.push({tag:x.tag,num:x.num});if(open.length<=x.ilvl)out+='<li>';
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
root.WordRead={read};
})(typeof window!=='undefined'?window:globalThis);
