/* Katalog gaya bawaan Word untuk Cari dan Ganti + simpan/buka .docx. Mengekspos window.WordStyles.
   Satu definisi dipakai untuk CSS editor, pencarian, dan word/styles.xml. */
(function(root){
'use strict';
const M={};
/* t: p=paragraf, a=karakter; ukuran pt; l=inden kiri, r=kanan, h=gantung, fi=baris pertama, bf/af=spasi */
const add=(name,t,cls,id,wname,f)=>{M[name]={name,t,cls,id,wname:wname||name,f:f||{}};};
const P=(name,cls,id,f,wname)=>add(name,'p',cls,id,wname,f),C=(name,cls,id,f,wname)=>add(name,'a',cls,id,wname,f);
const MONO='Courier New',BLUE='2F5496',DBLUE='1F3763';

/* gaya yang sudah dikenal aplikasi: hanya perlu nama Word-nya saat disimpan (tanpa CSS baru) */
const lama=(name,t,cls,id,f,wname)=>{add(name,t,cls,id,wname,f);M[name].lama=1;};
lama('No Spacing','p','s-nosp','NoSpacing',{af:0});
lama('Title','p','s-title','Title',{sz:28});
lama('Subtitle','p','s-sub','Subtitle',{color:'5A5A5A'});
lama('Quote','p','s-quote','Quote',{i:1,color:'404040',al:'center'});
lama('Intense Quote','p','s-iq','IntenseQuote',{i:1,color:BLUE,al:'center'});
lama('List Paragraph','p','s-list','ListParagraph',{l:36});
lama('Table of Figures','p','s-tof','TableofFigures',{af:0},'table of figures');
lama('Table of Authorities','p','s-toa','TableofAuthorities',{l:14,h:14},'table of authorities');
lama('TOA Heading','p','s-toah','TOAHeading',{b:1,sz:12,bf:6},'toa heading');
for(let i=1;i<=9;i++)lama('Index '+i,'p','s-idx'+i,'Index'+i,{l:11*i,h:11,af:0},'index '+i);
lama('Subtle Emphasis','a','s-em1','SubtleEmphasis',{i:1,color:'404040'});
lama('Emphasis','a','s-em2','Emphasis',{i:1});
lama('Intense Emphasis','a','s-em3','IntenseEmphasis',{i:1,b:1,color:BLUE});
lama('Strong','a','s-strong','Strong',{b:1});
lama('Subtle Reference','a','s-ref1','SubtleReference',{small:1,color:'5A5A5A'});
lama('Intense Reference','a','s-ref2','IntenseReference',{small:1,b:1,color:BLUE});
lama('Book Title','a','s-book','BookTitle',{i:1,b:1});

/* Heading 1-6 memakai <h1>..<h6>; 7-9 paragraf bertingkat kerangka */
const HF=[{sz:16,color:BLUE},{sz:13,color:BLUE},{sz:12,color:DBLUE},{sz:11,color:BLUE,i:1},{sz:11,color:BLUE},{sz:11,color:DBLUE},{sz:11,color:DBLUE,i:1},{sz:10.5,color:'272727'},{sz:10.5,color:'272727',i:1}];
for(let i=7;i<=9;i++){P('Heading '+i,'s-h'+i,'Heading'+i,{...HF[i-1],bf:2,af:0,olvl:i},'heading '+i);}

P('Caption','s-caption','Caption',{sz:9,i:1,color:'44546A',af:10},'caption');
P('Bibliography','s-biblio','Bibliography',{l:36,h:36});
for(let i=1;i<=9;i++)P('TOC '+i,'s-toc'+i,'TOC'+i,{l:11*(i-1),af:5},'toc '+i);
P('TOC Heading','s-toch','TOCHeading',{sz:16,color:BLUE,bf:12,af:0});

P('Balloon Text','s-balloon','BalloonText',{font:'Segoe UI',sz:9,af:0});
P('Block Text','s-block','BlockText',{i:1,color:BLUE,l:57.5,r:57.5});
P('Body Text','s-body','BodyText',{af:6});
P('Body Text 2','s-body2','BodyText2',{af:6,lh:2});
P('Body Text 3','s-body3','BodyText3',{sz:8,af:6});
P('Body Text First Indent','s-bodyf','BodyTextFirstIndent',{fi:10.5,af:0});
P('Body Text First Indent 2','s-bodyf2','BodyTextFirstIndent2',{l:18,fi:18,af:0});
P('Body Text Indent','s-bodyi','BodyTextIndent',{l:18,af:6});
P('Body Text Indent 2','s-bodyi2','BodyTextIndent2',{l:18,af:6,lh:2});
P('Body Text Indent 3','s-bodyi3','BodyTextIndent3',{l:18,sz:8,af:6});
P('Closing','s-closing','Closing',{l:216,af:0});
P('Comment Subject','s-csubj','CommentSubject',{b:1,sz:10},'annotation subject');
P('Comment Text','s-ctext','CommentText',{sz:10},'annotation text');
P('Date','s-date','Date',{});
P('Document Map','s-docmap','DocumentMap',{font:'Segoe UI',sz:8,af:0});
P('E-mail Signature','s-esign','E-mailSignature',{af:0});
P('Endnote Text','s-entext','EndnoteText',{sz:10,af:0},'endnote text');
P('Envelope Address','s-envadr','EnvelopeAddress',{sz:12,l:144,af:0},'envelope address');
P('Envelope Return','s-envret','EnvelopeReturn',{sz:10,af:0},'envelope return');
P('Footer','s-footer','Footer',{af:0},'footer');
P('Footnote Text','s-fntext','FootnoteText',{sz:10,af:0},'footnote text');
P('Header','s-header','Header',{af:0},'header');
P('HTML Address','s-hadr','HTMLAddress',{i:1,af:0});
P('HTML Preformatted','s-hpre','HTMLPreformatted',{font:MONO,sz:10,af:0});
P('Index Heading','s-idxh','IndexHeading',{b:1},'index heading');
for(let i=1;i<=5;i++){const n=i>1?' '+i:'',s=i>1?String(i):'';
  P('List'+n,'s-lst'+i,'List'+s,{l:18*i,h:18});
  P('List Bullet'+n,'s-lbul'+i,'ListBullet'+s,{l:18*i,h:18,num:['bullet',['•','○','■','•','○'][i-1]]});
  P('List Continue'+n,'s-lcon'+i,'ListContinue'+s,{l:18*i,af:6});
  P('List Number'+n,'s-lnum'+i,'ListNumber'+s,{l:18*i,h:18,num:['decimal','%1.']});}
P('Macro Text','s-macro','MacroText',{font:MONO,sz:10,af:0},'macro');
P('Message Header','s-msgh','MessageHeader',{sz:12,l:54,h:54,bg:'CCCCCC',box:1,af:0});
P('Normal (Web)','s-web','NormalWeb',{font:'Times New Roman',sz:12});
P('Normal Indent','s-nind','NormalIndent',{l:36});
P('Note Heading','s-noteh','NoteHeading',{af:0});
P('Plain Text','s-plain','PlainText',{font:'Consolas',sz:10.5,af:0});
P('Salutation','s-salut','Salutation',{});
P('Signature','s-sign','Signature',{l:216,af:0});

/* versi karakter dari gaya tertaut */
for(let i=1;i<=9;i++)C('Heading '+i+' Char','sc-h'+i,'Heading'+i+'Char',HF[i-1]);
C('Title Char','sc-title','TitleChar',{sz:28});
C('Subtitle Char','sc-sub','SubtitleChar',{color:'5A5A5A'});
C('Quote Char','sc-quote','QuoteChar',{i:1,color:'404040'});
C('Intense Quote Char','sc-iq','IntenseQuoteChar',{i:1,color:BLUE});
['Balloon Text','Body Text','Body Text 2','Body Text 3','Comment Subject','Comment Text','Footer','Header'].forEach(n=>{
  const p=M[n],f={};for(const k of['font','sz','b','i','color'])if(p.f[k])f[k]=p.f[k];
  C(n+' Char','sc-'+p.cls.slice(2),p.id+'Char',f);});
C('Comment Reference','sc-cref','CommentReference',{sz:8},'annotation reference');
C('Endnote Reference','sc-enref','EndnoteReference',{va:'super'},'endnote reference');
C('Footnote Reference','sc-fnref','FootnoteReference',{va:'super'},'footnote reference');
C('FollowedHyperlink','sc-followed','FollowedHyperlink',{u:1,color:'954F72'});
C('Hyperlink','sc-link','Hyperlink',{u:1,color:'0563C1'});
C('Line Number','sc-lineno','LineNumber',{},'line number');
C('Page Number','sc-pageno','PageNumber',{},'page number');
C('HTML Acronym','sc-hacr','HTMLAcronym',{});
C('HTML Cite','sc-hcite','HTMLCite',{i:1});
C('HTML Code','sc-hcode','HTMLCode',{font:MONO,sz:10});
C('HTML Definition','sc-hdfn','HTMLDefinition',{i:1});
C('HTML Keyboard','sc-hkbd','HTMLKeyboard',{font:MONO,sz:10});
C('HTML Sample','sc-hsamp','HTMLSample',{font:MONO,sz:12});
C('HTML Typewriter','sc-htt','HTMLTypewriter',{font:MONO,sz:10});
C('HTML Variable','sc-hvar','HTMLVariable',{i:1});

/* gaya daftar: indeks ke WordList.MULTI (-1 = tanpa daftar) */
const LISTS={'1 / 1.1 / 1.1.1':[1,'111111'],'1 / a / i':[0,'1ai'],'Article / Section':[3,'ArticleSection'],'No List':[-1,'NoList']};
for(const n in LISTS)M[n]={name:n,t:'n',multi:LISTS[n][0],id:LISTS[n][1],wname:n==='1 / 1.1 / 1.1.1'?'Outline List 2':n==='1 / a / i'?'Outline List 1':n==='Article / Section'?'Outline List 3':'No List',f:{}};
M['Default Paragraph Font']={name:'Default Paragraph Font',t:'d',f:{}};

const all=Object.values(M);
const CHARS=all.filter(s=>s.t==='a').map(s=>s.cls),CHARSEL=CHARS.map(c=>'.'+c).join(',');

const css=()=>{let o='';for(const s of all){if(s.lama||!s.cls)continue;const f=s.f,d=[];
  if(f.font)d.push(`font-family:'${f.font}'`);if(f.sz)d.push(`font-size:${f.sz}pt`);if(f.b)d.push('font-weight:700');if(f.i)d.push('font-style:italic');
  if(f.u)d.push('text-decoration:underline');if(f.color)d.push('color:#'+f.color);if(f.va)d.push('vertical-align:'+f.va,'font-size:.7em');
  if(f.l)d.push(`margin-left:${f.l}pt`);if(f.r)d.push(`margin-right:${f.r}pt`);if(f.h)d.push(`text-indent:-${f.h}pt`);if(f.fi)d.push(`text-indent:${f.fi}pt`);
  if(f.bf!==undefined)d.push(`margin-top:${f.bf}pt`);if(f.af!==undefined)d.push(`margin-bottom:${f.af}pt`);if(f.lh)d.push('line-height:'+f.lh*1.15);
  if(f.bg)d.push('background:#'+f.bg);if(f.box)d.push('border:1px solid #000');
  o+=`.wd .page ${s.t==='p'?'p':''}.${s.cls}{${d.join(';')}}\n`;
  if(f.num){const p=`.wd .page p.${s.cls}`;
    if(f.num[0]==='bullet')o+=`${p}::before{content:'${f.num[1]}';display:inline-block;width:${f.h}pt;text-indent:0}\n`;
    else o+=`${p}{counter-increment:${s.cls}}${p}::before{content:counter(${s.cls}) '.';display:inline-block;width:${f.h}pt;text-indent:0}\n`;}
}
  const n=all.filter(s=>s.f.num&&s.f.num[0]==='decimal').map(s=>s.cls+' 0').join(' ');
  return o+`.wd .page{counter-reset:${n}}\n`;};

/* paragraf buatan fitur (Keterangan, Daftar Isi, Daftar Pustaka) -> nama gaya */
function feature(b){
  if(!b||b.tagName!=='P'||/(^| )s-/.test(b.className))return '';
  if(b.classList.contains('cap'))return 'Caption';
  const p=b.parentElement;if(!p)return '';
  const title=b===p.firstElementChild&&b.firstElementChild&&b.firstElementChild.tagName==='B'&&!b.classList.contains('tl');
  if(p.classList.contains('toc'))return title?'TOC Heading':'TOC '+Math.min(9,Math.round((parseFloat(b.style.marginLeft)||0)/20)+1);
  if(p.classList.contains('bib')&&!title)return 'Bibliography';
  return '';
}
const charOf=(el,page)=>{for(;el&&el!==page&&!/^(P|H[1-6]|LI|TD|TH|DIV)$/.test(el.tagName);el=el.parentElement)if(CHARS.some(c=>el.classList.contains(c)))return el;return null;};
/* gaya daftar */
const specKey=s=>JSON.stringify(s.slice(0,3).map(x=>[x[0],x[1]]));
function listMatch(el,name){
  const li=el.closest('li');if(M[name].multi<0)return !li;
  if(!li)return false;let l=li.parentElement;while(l.parentElement&&l.parentElement.closest('ul,ol'))l=l.parentElement.closest('ul,ol');
  const L=root.WordList,spec=L&&l.dataset.ls&&L.parse(l.dataset.ls);
  return !!spec&&specKey(spec)===specKey(L.MULTI[M[name].multi]);
}
function listApply(blocks,name){
  const L=root.WordList,m=M[name].multi;
  if(m<0){const lists=new Set();
    blocks.forEach(b=>{if(b.tagName!=='LI')return;let top=b.closest('ul,ol');while(top.parentElement.closest('ul,ol'))top=top.parentElement.closest('ul,ol');lists.add(top);});
    const sel=new Set(blocks);
    lists.forEach(top=>{const out=document.createDocumentFragment();let keep=null;
      [...top.querySelectorAll('li')].forEach(li=>{const sub=[...li.children].filter(c=>/^(UL|OL)$/.test(c.tagName));sub.forEach(s=>s.remove());
        if(sel.has(li)){keep=null;const p=document.createElement('p');p.append(...li.childNodes);out.append(p);}
        else{if(!keep){keep=top.cloneNode(false);out.append(keep);}keep.append(li);}});
      top.replaceWith(out);});
    return;}
  if(!L)return;const spec=JSON.stringify(L.MULTI[m]);let cur=null;
  blocks.forEach(b=>{
    if(b.tagName==='LI'){let l=b.parentElement;while(l.parentElement.closest('ul,ol'))l=l.parentElement.closest('ul,ol');l.dataset.ls=spec;l.style.listStyleType='';return;}
    if(!/^(P|H[1-6])$/.test(b.tagName)||b.closest('.toc,.tof,.idx,.toa,.bib,td,th'))return;
    if(!cur||cur.nextElementSibling!==b){cur=document.createElement('ol');cur.dataset.ls=spec;b.before(cur);}
    const li=document.createElement('li');li.append(...b.childNodes);cur.append(li);b.remove();});
}
/* nama gaya di styles.xml (huruf kecil) -> gaya */
const byWord=n=>{n=String(n||'').toLowerCase();return all.find(s=>(s.t==='p'||s.t==='a')&&(s.wname.toLowerCase()===n||s.name.toLowerCase()===n));};

/* ---- word/styles.xml ---- */
const tw=v=>Math.round(v*20);
function styleXML(s,numId){
  const f=s.f;
  if(s.t==='n')return `<w:style w:type="numbering" w:styleId="${s.id}"><w:name w:val="${s.wname}"/>${numId?`<w:pPr><w:numPr><w:numId w:val="${numId}"/></w:numPr></w:pPr>`:''}</w:style>`;
  let p='';
  if(numId)p+=`<w:numPr><w:numId w:val="${numId}"/></w:numPr>`;
  if(f.box)p+='<w:pBdr>'+['top','left','bottom','right'].map(k=>`<w:${k} w:val="single" w:sz="6" w:space="1" w:color="000000"/>`).join('')+'</w:pBdr>';
  if(f.bg)p+=`<w:shd w:val="clear" w:color="auto" w:fill="${f.bg}"/>`;
  if(f.bf!==undefined||f.af!==undefined||f.lh)p+=`<w:spacing${f.bf!==undefined?` w:before="${tw(f.bf)}"`:''}${f.af!==undefined?` w:after="${tw(f.af)}"`:''}${f.lh?` w:line="${f.lh*240}" w:lineRule="auto"`:''}/>`;
  if(f.l||f.r||f.h||f.fi)p+=`<w:ind${f.l?` w:left="${tw(f.l)}"`:''}${f.r?` w:right="${tw(f.r)}"`:''}${f.h?` w:hanging="${tw(f.h)}"`:''}${f.fi?` w:firstLine="${tw(f.fi)}"`:''}/>`;
  if(f.al)p+=`<w:jc w:val="${f.al}"/>`;
  if(f.olvl)p+=`<w:outlineLvl w:val="${f.olvl-1}"/>`;
  const r=(f.font?`<w:rFonts w:ascii="${f.font}" w:hAnsi="${f.font}" w:cs="${f.font}"/>`:'')+(f.b?'<w:b/>':'')+(f.i?'<w:i/>':'')+(f.small?'<w:smallCaps/>':'')+
    (f.color?`<w:color w:val="${f.color}"/>`:'')+(f.sz?`<w:sz w:val="${f.sz*2}"/><w:szCs w:val="${f.sz*2}"/>`:'')+(f.u?'<w:u w:val="single"/>':'')+(f.va?'<w:vertAlign w:val="superscript"/>':'');
  return `<w:style w:type="${s.t==='p'?'paragraph':'character'}" w:styleId="${s.id}"><w:name w:val="${s.wname}"/>`+
    (s.t==='p'?'<w:basedOn w:val="Normal"/><w:next w:val="Normal"/>':'')+`<w:qFormat/>${p?`<w:pPr>${p}</w:pPr>`:''}${r?`<w:rPr>${r}</w:rPr>`:''}</w:style>`;
}
/* lengkapi styles.xml & numbering.xml hasil simpan dengan definisi gaya yang dipakai */
async function save(zip,used){
  const sf=zip.file('word/styles.xml'),nf=zip.file('word/numbering.xml');if(!sf||!used.size)return;
  let y=await sf.async('string'),x=nf?await nf.async('string'):'',out='',abs='',nums='',id=9100;
  for(const s of used){
    let numId=0;
    if(s.f.num&&x){numId=++id;const[fmt,text]=s.f.num;
      abs+=`<w:abstractNum w:abstractNumId="${numId}"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:pStyle w:val="${s.id}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${tw(s.f.l)}" w:hanging="${tw(s.f.h)}"/></w:pPr></w:lvl></w:abstractNum>`;
      nums+=`<w:num w:numId="${numId}"><w:abstractNumId w:val="${numId}"/></w:num>`;}
    if(s.t==='n'&&s.multi>=0&&x&&root.WordList){
      const want=root.WordList.MULTI[s.multi].slice(0,3).map(l=>l[1]);
      const hit=(x.match(/<w:abstractNum [\s\S]*?<\/w:abstractNum>/g)||[]).find(a=>{const t=[...a.matchAll(/<w:lvlText w:val="([^"]*)"/g)].map(m=>m[1]);return want.every((w,i)=>t[i]===w);});
      if(hit){const aid=/w:abstractNumId="(\d+)"/.exec(hit)[1],n=new RegExp(`<w:num w:numId="(\\d+)"[^>]*>\\s*<w:abstractNumId w:val="${aid}"/>`).exec(x);
        numId=n?+n[1]:0;x=x.replace(hit,()=>hit.replace('<w:lvl ',`<w:styleLink w:val="${s.id}"/><w:lvl `));}
    }
    /* pustaka docx punya "Strong" bergaya paragraf; gaya bawaan yang jenisnya beda diganti */
    const re=new RegExp(`<w:style [^>]*w:styleId="${s.id}"[^>]*>[\\s\\S]*?</w:style>`),old=re.exec(y),
      type=s.t==='n'?'numbering':s.t==='p'?'paragraph':'character';
    if(old&&!old[0].slice(0,old[0].indexOf('>')).includes(`w:type="${type}"`))y=y.replace(re,'');
    if(!y.includes(`w:styleId="${s.id}"`))out+=styleXML(s,numId);
  }
  zip.file('word/styles.xml',y.replace('</w:styles>',()=>out+'</w:styles>'));
  if(nf){const at=x.search(/<w:num[ >]/);
    x=at<0?x.replace('</w:numbering>',()=>abs+nums+'</w:numbering>'):(x.slice(0,at)+abs+x.slice(at)).replace('</w:numbering>',()=>nums+'</w:numbering>');
    zip.file('word/numbering.xml',x);}
}
root.WordStyles={M,CHARSEL,css,feature,charOf,listMatch,listApply,byWord,styleXML,save};
})(typeof window!=='undefined'?window:globalThis);
