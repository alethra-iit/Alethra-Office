/* Mesin Cari/Ganti: opsi pencarian, karakter khusus (^p, ^t, …), wildcard, dan kriteria pemformatan. */
window.WordFindEngine=(()=>{
const BLOCK='p,div,li,td,th,h1,h2,h3,h4,h5,h6,blockquote,pre';
const FIELD='.dt[data-fmt],.dprop,.cite,[data-instr]';
const ATOM=[['.pb','\f'],['.cb','\u000E'],['.wtab','\t'],['img,.wshape,.wchart','\u0001'],['sup.fn','\u0002'],['sup.en','\u0003']];
const escRe=s=>s.replace(/[.*+?^${}()|[\]\\\/-]/g,m=>m==='-'||m==='/'?m:'\\'+m);
/* teks dokumen + posisi DOM tiap karakter */
function model(roots){
  let text='';const A=[],B=[];
  const push=(c,sn,so,en,eo)=>{text+=c;A.push([sn,so]);B.push([en,eo]);};
  const idx=n=>Array.prototype.indexOf.call(n.parentNode.childNodes,n);
  roots.forEach((root,ri)=>{
    let blk=null,last=null;if(ri&&text)push('\n',last||root,0,root,0);
    const atom=el=>ATOM.find(a=>el.matches(a[0]));
    const w=document.createTreeWalker(root,NodeFilter.SHOW_ELEMENT|NodeFilter.SHOW_TEXT,{acceptNode(n){
      if(n.nodeType===3)return n.parentElement!==root&&atom(n.parentElement)?NodeFilter.FILTER_REJECT:NodeFilter.FILTER_ACCEPT;
      if(n.matches('.pgap'))return NodeFilter.FILTER_REJECT;
      if(n.parentElement!==root&&atom(n.parentElement))return NodeFilter.FILTER_REJECT;
      return atom(n)||(n.tagName==='BR'&&n.nextSibling)?NodeFilter.FILTER_ACCEPT:NodeFilter.FILTER_SKIP;}});
    for(let n;n=w.nextNode();){
      const a=n.nodeType===1&&atom(n),b=(n.nodeType===3?n.parentElement:n.parentElement).closest(BLOCK);
      if(n.nodeType===3&&!n.data.length)continue;
      const i=idx(n),p=n.parentNode;
      if(blk&&b!==blk&&last)push('\n',last[0],last[1],n.nodeType===3?n:p,n.nodeType===3?0:i);
      blk=b;
      if(n.nodeType===3){for(let k=0;k<n.data.length;k++)push(n.data[k],n,k,n,k+1);last=[n,n.data.length];}
      else{push(a?a[1]:'\u000B',p,i,p,i+1);last=[p,i+1];}
    }
  });
  return{text,A,B};
}
const CODE={p:'\\n',t:'\\t','?':'[^\\n]','#':'\\d',$:'\\p{L}','^':'\\^','%':'§',v:'¶',n:'\\x0E',i:'…',j:'⋯','+':'—',q:'\u2005','=':'–',x:'\u200C',z:'\u200D',
  e:'\\x03',f:'\\x02',g:'\\x01',l:'\\x0B',m:'\\f','~':'\u2011',s:'\\xA0','-':'\\xAD',b:'(?!)',d:'(?!)',w:'[ \\t\\xA0]+'};
function plain(q){let s='';for(let i=0;i<q.length;i++){
  if(q[i]==='^'&&CODE[q[i+1]]!==undefined){s+=CODE[q[++i]];continue;}
  s+=q[i]===' '?'[ \\xA0]':escRe(q[i]);}return s;}
function wild(q){let s='';for(let i=0;i<q.length;i++){const c=q[i];
  if(c==='\\'){s+=escRe(q[++i]||'\\');continue;}
  if(c==='^'){const k=q[i+1];if(q.substr(i+1,2)==='13'){s+='\\n';i+=2;continue;}if(CODE[k]!==undefined){s+=CODE[k];i++;continue;}s+='\\^';continue;}
  if(c==='['){const j=q.indexOf(']',i+1);if(j<0)throw new Error('Kurung [ tidak ditutup');let b=q.slice(i+1,j);const not=b[0]==='!';if(not)b=b.slice(1);s+='['+(not?'^':'')+b.replace(/[\\^]/g,'\\$&')+']';i=j;continue;}
  s+=c==='?'?'[^\\n]':c==='*'?'[^\\n]*?':c==='@'?'+':c==='<'?'(?<![\\p{L}\\p{N}])(?=[\\p{L}\\p{N}])':c==='>'?'(?<=[\\p{L}\\p{N}])(?![\\p{L}\\p{N}])':'(){}'.includes(c)||(c===','&&/\{\d*$/.test(s))?c:c===' '?'[ \\xA0]':escRe(c);}
  return s;}
function soundex(w){const c={b:1,f:1,p:1,v:1,c:2,g:2,j:2,k:2,q:2,s:2,x:2,z:2,d:3,t:3,l:4,m:5,n:5,r:6};w=w.toLowerCase();
  let out=w[0]||'',prev=c[w[0]];for(const ch of w.slice(1)){const d=c[ch];if(d&&d!==prev)out+=d;if(ch!=='h'&&ch!=='w')prev=d;}return(out+'000').slice(0,4);}
/* bentuk kata bahasa Inggris sederhana (akhiran beraturan) */
function forms(w){const s=w.toLowerCase().replace(/(ing|ed|es|s)$/,'');const base=s.length>1?s:w,d=escRe(base.slice(-1)),y=base.endsWith('y');
  return `(?:${escRe(w)}|${escRe(y?base.slice(0,-1):base.replace(/e$/,''))}(?:${y?'y|ys|ies|ied|ying':`e?|e?s|e?d|${d}?ing|${d}?ed`}))`;}
/* cari q pada model: hasil [{s,e,groups}] dalam indeks teks */
function search(m,q,o){
  const out=[];if(!q)return out;
  let t='';const map=[];
  for(let i=0;i<m.text.length;i++){let c=m.text[i];
    if(o.width)c=c.normalize('NFKC')[0]||c;
    if(o.punct&&/\p{P}/u.test(c))continue;
    if(o.space&&/[ \t\xA0]/.test(c))continue;
    t+=c;map.push(i);}
  if(o.width)q=q.normalize('NFKC');
  let src,flags='gu'+(o.cs||o.wild?'':'i');
  const word=/^[\p{L}\p{N}']+$/u.test(q),L='(?<![\\p{L}\\p{N}])',R='(?![\\p{L}\\p{N}])';
  if(o.wild)src=wild(q);
  else if(o.sounds&&word)src=L+'[\\p{L}]+'+R;
  else{
    let s=q;if(o.punct)s=s.replace(/(?<!\^)\p{P}/gu,x=>x==='^'?x:'');if(o.space)s=s.replace(/ /g,'');
    if(!s)return out;
    src=o.forms&&word?L+forms(s)+R:plain(s);
    if(!(o.forms&&word)){if(o.whole||o.prefix)src=L+src;if(o.whole||o.suffix)src=src+R;}
  }
  let re;try{re=new RegExp(src,flags);}catch(e){throw new Error('Pola pencarian tidak valid');}
  const code=o.sounds&&word&&!o.wild?soundex(q):null;
  for(let h;h=re.exec(t);){
    if(!h[0].length){re.lastIndex++;continue;}
    if(code&&soundex(h[0])!==code)continue;
    out.push({s:map[h.index],e:map[h.index+h[0].length-1]+1,groups:h.slice(0)});
  }
  return out;
}
function range(m,s,e){const r=document.createRange();r.setStart(...m.A[s]);r.setEnd(...m.B[e-1]);
  r.ctx=[m.text.slice(Math.max(0,s-30),s).split('\n').pop(),m.text.slice(s,e),m.text.slice(e,e+40).split('\n')[0]].map(x=>x.replace(/[\x00-\x1f]/g,' '));return r;}

/* ===== kriteria pemformatan ===== */
const rgb=c=>{const x=document.createElement('i');x.style.color=c;document.body.appendChild(x);const v=getComputedStyle(x).color;x.remove();return v;};
function underlined(el,root){for(;el&&el!==root;el=el.parentElement)if(getComputedStyle(el).textDecorationLine.includes('underline'))return true;return false;}
function highlighted(el){for(;el&&!el.matches(BLOCK+',.page');el=el.parentElement){const b=getComputedStyle(el).backgroundColor;if(b!=='rgba(0, 0, 0, 0)'&&b!=='transparent')return true;}return false;}
function test(node,f,root){
  const el=node.nodeType===3?node.parentElement:node,c=getComputedStyle(el),blk=el.closest(BLOCK)||el,b=getComputedStyle(blk);
  if(f.font&&!c.fontFamily.toLowerCase().replace(/["']/g,'').startsWith(f.font.toLowerCase()))return false;
  if(f.size&&Math.abs(parseFloat(c.fontSize)*.75-f.size)>.3)return false;
  if(f.bold!==undefined&&(+c.fontWeight>=600)!==f.bold)return false;
  if(f.italic!==undefined&&(c.fontStyle==='italic')!==f.italic)return false;
  if(f.under!==undefined&&underlined(el,root)!==f.under)return false;
  if(f.color&&c.color!==rgb(f.color))return false;
  if(f.hl!==undefined&&highlighted(el)!==f.hl)return false;
  if(f.align){const a=b.textAlign==='start'?'left':b.textAlign==='end'?'right':b.textAlign;if(a!==f.align)return false;}
  if(f.lh&&Math.abs(parseFloat(b.lineHeight)/parseFloat(b.fontSize)/1.2-f.lh)>.08)return false;
  if(f.style&&blk.tagName.toLowerCase()!==f.style)return false;
  return true;
}
function textNodes(r){
  const c=r.commonAncestorContainer;if(c.nodeType===3)return[c];
  const w=document.createTreeWalker(c,NodeFilter.SHOW_TEXT),out=[];
  for(let n;n=w.nextNode();)if(n.data.length&&r.intersectsNode(n)&&!(n===r.startContainer&&r.startOffset>=n.length)&&!(n===r.endContainer&&!r.endOffset)&&!n.parentElement.closest('.pgap'))out.push(n);
  return out;
}
const has=f=>!!f&&Object.keys(f).length>0;
function find(roots,q,o,f){
  const m=model(roots);
  if(q==='^d'){return roots.flatMap(x=>[...x.querySelectorAll(FIELD)]).map(el=>{const r=document.createRange();r.selectNode(el);r.ctx=['',el.textContent,''];return r;});}
  let hits;
  if(!q&&has(f)){ /* tanpa teks: rentetan teks berformat sama */
    hits=[];let s=-1;
    for(let i=0;i<=m.text.length;i++){const ok=i<m.text.length&&m.text[i]!=='\n'&&m.A[i][0].nodeType===3&&test(m.A[i][0],f,roots[0]);
      if(ok&&s<0)s=i;if(!ok&&s>=0){hits.push({s,e:i});s=-1;}}
  }else hits=search(m,q,o);
  return hits.map(h=>{const r=range(m,h.s,h.e);r.groups=h.groups;return r;}).filter(r=>!has(f)||!q||textNodes(r).every(n=>test(n,f,roots[0])));
}

/* ===== ganti ===== */
const RC={t:'\t','^':'^','%':'§',v:'¶','+':'—','=':'–',i:'…',j:'⋯',q:'\u2005',x:'\u200C',z:'\u200D','~':'\u2011',s:'\u00a0','-':'\u00ad'};
/* hasil: potongan teks dan penanda {p}, {br}, {pb}, {cb} */
function parts(rep,r,clip,o){
  const out=[];let s='';const flush=()=>{if(s)out.push(s);s='';};
  for(let i=0;i<rep.length;i++){const c=rep[i],k=rep[i+1];
    if(o.wild&&c==='\\'&&/\d/.test(k||'')){s+=(r.groups&&r.groups[+k])||'';i++;continue;}
    if(c!=='^'){s+=c;continue;}
    const brk={p:'p',l:'br',m:'pb',n:'cb'}[k];
    if(brk){flush();out.push({brk});i++;}else if(k==='&'){s+=r.toString();i++;}else if(k==='c'){s+=clip;i++;}else if(RC[k]!==undefined){s+=RC[k];i++;}else s+=c;
  }
  flush();return out;
}
function brkNode(k){
  if(k==='br')return document.createElement('br');
  const d=document.createElement('div');d.className=k;d.contentEditable='false';
  d.style.cssText=(k==='pb'?'page-break-after:always;':'break-after:column;')+'border-top:1px dashed #999;text-align:center;color:#999;font-size:9pt';
  d.textContent=k==='pb'?'Pemisah halaman':'Pemisah kolom';return d;
}
/* ganti isi rentang; mengembalikan rentang yang baru disisipkan */
function replace(r,list,page){
  const blockOf=n=>{const b=(n.nodeType===3?n.parentElement:n).closest(BLOCK);return b&&b!==page&&page.contains(b)?b:null;};
  const a=blockOf(r.startContainer),z=blockOf(r.endContainer);
  r.deleteContents();
  if(a&&z&&a!==z&&a.isConnected&&z.isConnected){ /* tanda paragraf ikut terhapus: gabungkan */
    const last=a.lastChild;if(last&&last.nodeName==='BR')last.remove();
    r.setStart(a,a.childNodes.length);r.collapse(true);
    while(z.firstChild)a.appendChild(z.firstChild);const par=z.parentElement;z.remove();if(/^(UL|OL)$/.test(par.tagName)&&!par.children.length)par.remove();
  }
  const start=r.cloneRange();start.collapse(true);let sn=start.startContainer,so=start.startOffset;
  const cur=r.cloneRange();cur.collapse(true);
  for(const x of list){
    if(typeof x==='string'){const n=document.createTextNode(x);cur.insertNode(n);cur.setStartAfter(n);}
    else if(x.brk==='br'){const n=brkNode('br');cur.insertNode(n);cur.setStartAfter(n);}
    else{const b=blockOf(cur.startContainer);
      if(!b||/^(TD|TH)$/.test(b.tagName)){const n=brkNode('br');cur.insertNode(n);cur.setStartAfter(n);}
      else{const tail=document.createRange();tail.setStart(cur.startContainer,cur.startOffset);tail.setEnd(b,b.childNodes.length);
        const nb=b.cloneNode(false);nb.removeAttribute('id');nb.appendChild(tail.extractContents());b.after(nb);
        [b,nb].forEach(e=>{if(!e.textContent&&!e.querySelector('br,img'))e.appendChild(document.createElement('br'));});
        if(x.brk!=='p')b.after(brkNode(x.brk));cur.setStart(nb,0);}
    }
    cur.collapse(true);
  }
  const out=document.createRange();out.setStart(sn,Math.min(so,sn.nodeType===3?sn.length:sn.childNodes.length));out.setEnd(cur.startContainer,cur.startOffset);return out;
}
/* terapkan kriteria pemformatan "Ganti dengan" */
function format(r,f,page){
  if(!has(f))return;
  let nodes=textNodes(r);
  if(!nodes.length)return;
  const s=r.startContainer,so=r.startOffset,e=r.endContainer,eo=r.endOffset;
  nodes=nodes.map(n=>{let a=n===s?so:0,b=n===e?eo:n.length;if(b<n.length)n.splitText(b);return a?n.splitText(a):n;});
  const blocks=new Set();
  nodes.forEach(n=>{
    const sp=document.createElement('span'),st=sp.style;
    if(f.font)st.fontFamily=f.font;if(f.size)st.fontSize=f.size+'pt';
    if(f.bold!==undefined)st.fontWeight=f.bold?'bold':'normal';if(f.italic!==undefined)st.fontStyle=f.italic?'italic':'normal';
    if(f.under!==undefined)st.textDecoration=f.under?'underline':'none';if(f.color)st.color=f.color;
    if(f.hl!==undefined)st.backgroundColor=f.hl?'#ffff00':'transparent';
    if(st.cssText){n.before(sp);sp.appendChild(n);}
    const b=n.parentElement.closest(BLOCK);if(b&&b!==page&&page.contains(b))blocks.add(b);
  });
  blocks.forEach(b=>{if(f.align)b.style.textAlign=f.align;if(f.lh){b.dataset.lh=f.lh;b.style.lineHeight=1.2*f.lh;}
    if(f.style&&/^(P|H[1-6]|DIV)$/.test(b.tagName)&&b.tagName.toLowerCase()!==f.style){const n=document.createElement(f.style);while(b.firstChild)n.appendChild(b.firstChild);if(b.style.textAlign)n.style.textAlign=b.style.textAlign;b.replaceWith(n);}});
}
return{find,parts,replace,format,has};
})();
