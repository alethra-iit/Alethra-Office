/* Semua dialog: Batal di kiri, OK di kanan (bila satu baris), dan OK berwarna biru Word. */
(()=>{
const st=document.createElement('style');
st.textContent=`button.okbiru{background:#2b579a!important;border-color:#2b579a!important;color:#fff!important}button.okbiru:disabled{opacity:.45}`;
document.head.appendChild(st);
const teks=b=>b.textContent.trim().toLowerCase();
function rapikan(){
  for(const ok of document.querySelectorAll('button')){
    if(!/^(ok|oke)$/.test(teks(ok)))continue;
    ok.classList.add('okbiru');
    const batal=[...ok.parentElement.children].find(b=>b.tagName==='BUTTON'&&teks(b)==='batal');
    if(!batal)continue;
    const a=ok.getBoundingClientRect(),b=batal.getBoundingClientRect();
    if(!a.width||!b.width)continue;                      /* belum tampil: diperiksa lagi nanti */
    if(Math.abs((a.top+a.bottom)-(b.top+b.bottom))>a.height)continue; /* tidak satu baris */
    if(a.left>b.left)continue;                           /* sudah sesuai */
    const tanda=document.createComment('');ok.replaceWith(tanda);batal.replaceWith(ok);tanda.replaceWith(batal);
    /* urutan diatur CSS (order / row-reverse) */
    if(ok.getBoundingClientRect().left<batal.getBoundingClientRect().left){batal.style.order='1';ok.style.order='2';}
  }
}
let antre=0;
new MutationObserver(()=>{if(!antre)antre=requestAnimationFrame(()=>{antre=0;rapikan();});})
  .observe(document.body,{childList:true,subtree:true,attributes:true,attributeFilter:['class','hidden','open']});
rapikan();
})();
