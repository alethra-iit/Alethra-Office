/* Format daftar (poin, nomor, bertingkat). Daftar induk menyimpan data-ls = 9 level [format, teks, legal];
   penanda tiap butir dihitung ke data-mk. Mengekspos window.WordList. */
(function(root){
'use strict';
const nine=a=>Array.from({length:9},(_,i)=>a[i%a.length].slice());
/* teks level memakai %1..%9 seperti Word; a: daftar [format, akhiran] berulang tiap level */
const seq=a=>Array.from({length:9},(_,i)=>{const[f,p='',s='.']=a[i%a.length];return[f,p+'%'+(i+1)+s];});
const legal=dot=>Array.from({length:9},(_,i)=>['decimal',Array.from({length:i+1},(_,j)=>'%'+(j+1)).join('.')+(dot?'.':'')]);
const bul=c=>['bullet',c];
const BULLETS=['●','○','■','✚','❖','➢','✓'];
const NUMS=[['decimal','.'],['decimal',')'],['upperRoman','.'],['upperLetter','.'],['lowerLetter',')'],['lowerLetter','.'],['lowerRoman','.']];
const BASE={ul:nine([bul('●'),bul('○'),bul('■')]),ol:seq([['decimal'],['lowerLetter'],['lowerRoman']])};
const MULTI=[
  seq([['decimal','',')'],['lowerLetter','',')'],['lowerRoman','',')']]),
  legal(true),
  nine([bul('❖'),bul('➢'),bul('■')]),
  [['upperRoman','Article %1.'],['decimalZero','Section %1.%2',1],['lowerLetter','(%3)'],['lowerRoman','(%4)'],['decimal','%5)'],['lowerLetter','%6)'],['lowerRoman','%7)'],['lowerLetter','%8.'],['lowerRoman','%9.']],
  legal(false),
  seq([['upperRoman'],['upperLetter'],['decimal'],['lowerLetter','',')'],['decimal','(',')'],['lowerLetter','(',')'],['lowerRoman','(',')']]),
  [['decimal','Chapter %1'],...Array.from({length:8},()=>['none',''])]
];
const roman=n=>{let s='';[[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']].forEach(([v,r])=>{while(n>=v){s+=r;n-=v;}});return s;};
const alpha=n=>n<1?'':String.fromCharCode(97+(n-1)%26).repeat(Math.floor((n-1)/26)+1);
const num=(f,n)=>f==='lowerLetter'?alpha(n):f==='upperLetter'?alpha(n).toUpperCase():f==='lowerRoman'?roman(n):f==='upperRoman'?roman(n).toUpperCase():f==='decimalZero'?String(n).padStart(2,'0'):String(n);
const marker=(spec,i,count)=>{const[f,t,lg]=spec[i];if(f==='bullet')return t;
  return t.replace(/%([1-9])/g,(_,d)=>{const j=+d-1,g=spec[j][0];return num(lg&&g!=='decimalZero'?'decimal':g,count[j]??1);});};
const wordy=spec=>spec.some(l=>l[0]!=='bullet'&&/[A-Za-z]{3}/.test(l[1]));
const parse=s=>{try{const a=JSON.parse(s);return Array.isArray(a)&&a.length===9&&a.every(l=>Array.isArray(l)&&typeof l[0]==='string'&&typeof l[1]==='string')?a:null;}catch{return null;}};
const isList=n=>/^(UL|OL)$/.test(n.tagName);
/* semua butir sebuah daftar induk berurutan, termasuk sub-daftar di dalam <li> maupun di sampingnya */
function items(list,fn,depth=0){
  for(const c of list.children){
    if(isList(c))items(c,fn,depth+1);
    else if(c.tagName==='LI'){fn(c,Math.min(depth,8));for(const s of c.children)if(isList(s))items(s,fn,depth+1);}
  }
}
/* sambungan nomor seperti Word: daftar ber-data-cont meneruskan daftar sebelumnya.
   "1" = hanya yang formatnya sama (otomatis), "any" = daftar bernomor apa pun (dipilih pengguna) */
const tops=page=>[...page.querySelectorAll('ol')].filter(l=>!l.parentElement.closest('ul,ol'));
const specOf=l=>(l.dataset.ls&&parse(l.dataset.ls))||BASE.ol;
const key=l=>JSON.stringify(specOf(l).map(x=>[x[0],x[1]]));
function carry(){
  const same=new Map();let last=[];
  return{from:l=>[...((l.dataset.cont&&(same.get(key(l))||(l.dataset.cont==='any'&&last)))||[])],
    to:(l,count)=>{if(l.tagName!=='OL')return;last=[...count];same.set(key(l),last);}};
}
/* sebelum mengubah: catat daftar yang ada; sesudahnya: sambungkan daftar yang baru muncul */
function snapshot(page){
  const lists=tops(page);
  return{lists:new Set(lists),heads:new Set(lists.map(l=>l.querySelector('li'))),lis:new Set(page.querySelectorAll('li'))};
}
function link(page,old){
  const all=tops(page);let n=0;
  all.forEach((l,i)=>{
    const head=l.querySelector('li');
    if(!head||old.heads.has(head)||(old.lists.has(l)&&!old.lis.has(head)))return;
    const prev=all.slice(0,i).reverse().find(p=>key(p)===key(l));if(!prev)return;
    for(const x of[prev,l]){if(!x.dataset.ls)x.dataset.ls=JSON.stringify(specOf(x));x.style.listStyleType='';}
    l.dataset.cont='1';n++;
  });
  if(n)renumber(page);
}
const set=(el,k,v)=>{if(v===null){if(el.hasAttribute(k))el.removeAttribute(k);}else if(el.getAttribute(k)!==v)el.setAttribute(k,v);};
function renumber(page){
  const c=carry();
  page.querySelectorAll('ul,ol').forEach(l=>{
    if(l.parentElement.closest('ul,ol'))return;
    const spec=l.dataset.ls&&parse(l.dataset.ls),count=c.from(l);
    items(l,(li,d)=>{
      const x=spec&&spec[d][3]||{};count[d]=li.dataset.start?+li.dataset.start:(count[d]??(x.start??1)-1)+1;count.length=d+1;
      if(!spec){set(li,'data-mk',null);set(li,'data-in',null);return;}
      set(li,'data-mk',marker(spec,d,count)+({space:' ',none:''}[x.sfx]??''));
      const st=li.style,p=(k,v)=>v?st.setProperty(k,v):st.removeProperty(k);
      for(const k of['font-family','font-size','font-weight','font-style','color'])p('--mk-'+k,(x.css||'').split(';').find(r=>r.startsWith(k+':'))?.slice(k.length+1));
      p('--mkc',/^[A-Za-z0-9+/=]+$/.test(x.img||'')?`url(data:image/png;base64,${x.img})`:x.sfx&&x.sfx!=='tab'?'attr(data-mk)':'');
      if(x.ind!=null)li.parentElement.style.paddingLeft=Math.max(0,x.ind-(d?spec[d-1][3]?.ind??0:0))+'cm';set(li,'data-in',wordy(spec)?'1':null);
    });
    c.to(l,count);
  });
}
/* dari elemen <w:lvl> (dipakai pembaca docx) */
const SYM={'\uf0b7':'●','\uf0a7':'■','\uf0d8':'➢','\uf0fc':'✓','\uf076':'❖','o':'○','•':'●','▪':'■'};
const fromWord=(fmt,text,lg)=>fmt==='bullet'?['bullet',SYM[text]||(/[\ue000-\uf8ff]/.test(text)?'●':text||'●')]
  :[/^(decimal|decimalZero|lowerLetter|upperLetter|lowerRoman|upperRoman|none)$/.test(fmt)?fmt:'decimal',text,...(lg?[1]:[])];
root.WordList={BULLETS,NUMS,BASE,MULTI,num,marker,parse,items,renumber,fromWord,isList,carry,snapshot,link};
})(typeof window!=='undefined'?window:globalThis);
