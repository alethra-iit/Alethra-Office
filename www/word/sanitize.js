/* Pembersih HTML: hanya elemen/atribut yang dipakai editor yang lolos. Mengekspos window.WordClean(html). */
(function(root){
'use strict';
const TAGS=new Set('p div span b i u s strong em sup sub br hr a img table tbody thead tfoot tr td th colgroup col caption ul ol li h1 h2 h3 h4 h5 h6 blockquote pre code font center mark small big ins del strike figure figcaption section article header footer main aside nav kbd tt samp cite dfn dl dt dd ruby rt rp'.split(' '));
const DROP=/^(script|style|iframe|frame|object|embed|applet|svg|template|noscript|form|input|button|select|textarea|link|meta|base|title|head|audio|video|mglyph|malignmark|annotation|annotation-xml)$/;
const ATTR=/^(class|style|id|contenteditable|title|alt|width|height|colspan|rowspan|start|type|value|align|valign|face|size|color|dir|lang|spellcheck|data-[\w-]+)$/;
const MATH='http://www.w3.org/1998/Math/MathML';
const css=v=>v.split(';').filter(d=>d.includes(':')&&!/url\s*\(|expression|@import|image-set|\\|\/\*|position\s*:\s*fixed/i.test(d)).join(';');
function clean(node){
  for(const n of [...node.childNodes]){
    if(n.nodeType===3)continue;
    if(n.nodeType!==1){n.remove();continue;}
    const t=n.localName.toLowerCase(),math=n.namespaceURI===MATH;
    if(DROP.test(t)){n.remove();continue;}
    clean(n);
    if(!math&&!TAGS.has(t)){n.replaceWith(...n.childNodes);continue;}
    for(const a of [...n.attributes]){
      const k=a.name.toLowerCase(),v=a.value;
      let ok=ATTR.test(k)||(math&&!/^on|:|^(href|src|actiontype)$/.test(k));
      if(t==='a'&&k==='href')ok=/^(https?:|mailto:|#)/i.test(v.trim());
      if(t==='img'&&k==='src')ok=/^data:image\/(png|jpe?g|gif|bmp|webp|svg\+xml)[;,]/i.test(v);
      if(!ok)n.removeAttribute(a.name);
      else if(k==='style')n.setAttribute('style',css(v));
    }
  }
}
root.WordClean=html=>{const d=new DOMParser().parseFromString('<body>'+String(html||''),'text/html');clean(d.body);return d.body.innerHTML;};
})(window);
