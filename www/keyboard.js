/* Keyboard HP hanya muncul saat mengetuk tempat mengetik (Word, Excel, PowerPoint, PDF).
   Ketukan di ribbon/menu/objek memasang inputmode="none" sehingga fokus dari kode tidak memunculkan keyboard. */
(function(){
'use strict';
if(!matchMedia('(pointer:coarse)').matches)return;
const FIELD='input:not([type=button]):not([type=submit]):not([type=reset]):not([type=checkbox]):not([type=radio]):not([type=range]):not([type=color]):not([type=file]),textarea,[contenteditable=""],[contenteditable="true"],[contenteditable="plaintext-only"]';
const EDITORS='.wd,.xl,.pp,.pd';
const SHEET='.vp,.stg,.holder,.pgs,.hfctx';           /* lembar kerja: ketuk dua kali di sini boleh mulai mengetik */
const inEditor=()=>[...document.querySelectorAll(EDITORS)].some(e=>e.getClientRects().length);
let allow=true;
/* keyboard dianggap terbuka jika tinggi layar menyusut dibanding tinggi terbesar pada lebar yang sama */
const tall={},vh=()=>window.visualViewport?visualViewport.height*visualViewport.scale:innerHeight;
const kbOpen=()=>{const w=innerWidth,h=vh();tall[w]=Math.max(tall[w]||0,h,0);return tall[w]-h>150;};
kbOpen();addEventListener('resize',kbOpen);window.visualViewport&&visualViewport.addEventListener('resize',kbOpen);
const mute=el=>{if(el.dataset.kbm!==undefined)return;el.dataset.kbm=el.getAttribute('inputmode')??'-';el.setAttribute('inputmode','none');};
const unmute=el=>{const v=el.dataset.kbm;if(v===undefined)return;delete el.dataset.kbm;v==='-'?el.removeAttribute('inputmode'):el.setAttribute('inputmode',v);};
const onDown=e=>{
  const t=e.target.nodeType===1?e.target:e.target.parentElement;if(!t)return;
  if(!inEditor()){allow=true;return;}
  let f=t.closest(FIELD);
  if(!f){const l=t.closest('label');if(l&&l.control&&l.control.matches(FIELD))f=l.control;}
  if(f&&f!==t&&t.matches('img,hr,svg,video'))f=null;            /* gambar/bentuk di dalam dokumen bukan tempat mengetik */
  if(f){allow=true;unmute(f);return;}
  allow=!!t.closest(SHEET)&&!t.matches('img');
  if(allow)document.querySelectorAll('[data-kbm]').forEach(x=>{if(x!==document.activeElement)unmute(x);});
  else if(!kbOpen())document.querySelectorAll(FIELD).forEach(mute);   /* sedang mengetik: keyboard dibiarkan */
};
document.addEventListener('pointerdown',onDown,true);
const focus=HTMLElement.prototype.focus;
/* tutup keyboard tanpa kehilangan kursor atau teks yang diblok (dipakai saat dropdown dibuka) */
window.kbHide=()=>{
  const el=document.activeElement;if(!el||!el.matches(FIELD)||!kbOpen())return;
  const s=getSelection(),r=el.isContentEditable&&s.rangeCount?s.getRangeAt(0).cloneRange():null;
  allow=false;mute(el);el.blur();focus.call(el,{preventScroll:true});
  if(r){s.removeAllRanges();s.addRange(r);}
};
HTMLElement.prototype.focus=function(o){
  if(this.matches(FIELD)){if(allow)unmute(this);else if(inEditor()&&!kbOpen())mute(this);}
  return focus.call(this,o);
};
document.addEventListener('focusin',e=>{const t=e.target;if(!allow&&t.matches&&t.matches(FIELD)&&inEditor()&&!kbOpen())mute(t);},true);
})();
