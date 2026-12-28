/* Minimize / maximize untuk semua popup Word yang bisa digeser. */
(()=>{
const svg=d=>`<svg viewBox="0 0 12 12" width="12" height="12" fill="none" stroke="currentColor" stroke-width="1.3" aria-hidden="true"><path d="${d}"/></svg>`;
const MIN=svg('M1.5 9.5h9'),MAX=svg('M1.5 1.5h9v9h-9zM1.5 3.5h9');
const clamp=(el,x,y)=>{const h=el.offsetParent;if(!h)return;el.style.left=Math.max(0,Math.min(h.clientWidth-el.offsetWidth,x))+'px';el.style.top=Math.max(0,Math.min(h.clientHeight-el.offsetHeight,y))+'px';};
function label(b,mini){const t=mini?'Maximize':'Minimize';b.innerHTML=mini?MAX:MIN;b.title=t;b.setAttribute('aria-label',t);}
function toggle(el,b){
  const mini=!el.classList.contains('mini'),ov=el.closest('.fxov,.fxmin');
  if(mini){
    el._css=el.style.cssText;
    const n=document.querySelectorAll('.wd .mini').length;
    el.classList.add('mini');
    /* Format Efek Teks bisa membatalkan seluruh perubahan, jadi dokumennya tetap terkunci */
    if(ov&&!el.classList.contains('grp'))ov.classList.replace('fxov','fxmin');
    clamp(el,8,el.offsetParent.clientHeight-(n+1)*(el.offsetHeight+6)-24);
  }else{
    el.classList.remove('mini');
    if(ov)ov.classList.replace('fxmin','fxov');
    el.style.cssText=el._css;
    clamp(el,el.offsetLeft,el.offsetTop);
  }
  label(b,mini);
}
function drag(e){
  const el=e.currentTarget;
  if(!el.classList.contains('mini')||e.target.closest('button'))return;
  e.preventDefault();e.stopPropagation();el.setPointerCapture(e.pointerId);
  const dx=e.clientX-el.offsetLeft,dy=e.clientY-el.offsetTop,move=m=>clamp(el,m.clientX-dx,m.clientY-dy);
  const up=()=>{el.removeEventListener('pointermove',move);el.removeEventListener('lostpointercapture',up);};
  el.addEventListener('pointermove',move);el.addEventListener('lostpointercapture',up);
}
function attach(head){
  if(head.querySelector('[data-min]'))return;
  const el=head.parentElement,close=head.querySelector('[data-x],[data-w="x"]')||head.querySelector('button:last-of-type');
  const b=document.createElement('button');b.type='button';b.dataset.min='';label(b,el.classList.contains('mini'));
  b.addEventListener('click',e=>{e.stopPropagation();toggle(el,b);});
  b.addEventListener('pointerup',e=>e.stopPropagation());
  if(head.classList.contains('cdh')&&!head.querySelector('.pmt')){
    const t=document.createElement('span');t.className='pmt';t.textContent=el.getAttribute('aria-label')||'Data grafik';head.prepend(t);
  }
  close?close.before(b):head.append(b);
  if(!el._pm){el._pm=1;el.addEventListener('pointerdown',drag,true);}
}
const scan=()=>document.querySelectorAll('.wd .cfp.pop>.cfh,.wd .cdh').forEach(attach);
new MutationObserver(scan).observe(document.body,{childList:true,subtree:true});
const st=document.createElement('style');st.textContent=`
.wd .cfh [data-min],.wd .cdh [data-min]{display:flex;align-items:center;justify-content:center;width:30px;height:30px;padding:0;border:0;background:none;color:inherit;cursor:pointer;flex:none}
.wd .cdh .pmt{display:none}
.wd .fxmin{position:static}
.wd .mini{position:absolute;z-index:1001;pointer-events:auto;width:230px!important;height:auto!important;min-width:0!important;min-height:0!important;max-height:none!important;overflow:hidden;background:#f6f6f6;color:#333;border:1px solid #888;border-top:3px solid #2b579a;border-radius:6px;box-shadow:0 3px 12px #0005}
.wd .mini>:not(.cfh):not(.cdh){display:none!important}
.wd .mini>.cfh,.wd .mini>.cdh{display:flex;align-items:center;padding:2px 4px 2px 10px;margin:0;cursor:move;touch-action:none;user-select:none}
.wd .mini>.cfh h3,.wd .mini>.cdh .pmt{display:block;flex:1;min-width:0;margin:0;font-size:14px;font-weight:400;color:#2b579a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.wd .mini>.cdh>:not(.pmt):not([data-min]):not([data-w="x"]){display:none!important}`;
document.head.appendChild(st);
})();
