/* Tombol ? (bantuan) dan ✕ (tutup) di pojok kanan atas popup editor Word, Excel, dan PowerPoint. */
(function(){
'use strict';
const BANTU=[
  [/Butir Baru|Poin Baru/,'Pilih karakter poin lewat Simbol, pakai gambar lewat Gambar, atau atur tampilannya lewat Font. Pratinjau menunjukkan hasilnya sebelum OK.'],
  [/Format Nomor/,'Pilih gaya nomor, lalu tambahkan teks sebelum atau sesudah nomornya di kotak format, misalnya "1)" atau "Bab 1.".'],
  [/Daftar Bertingkat/,'Klik level 1–9 yang ingin diubah, lalu atur format, gaya nomor, dan inden. "Lainnya" membuka opsi lanjutan.'],
  [/Gaya Daftar/,'Beri nama gaya, pilih level, lalu atur font, penomoran, dan inden level itu. Gaya tersimpan di galeri daftar.'],
  [/Ubah Gaya/,'Ubah nama, dasar gaya, dan pemformatannya. Semua teks yang memakai gaya ini ikut berubah. Menu Format membuka pengaturan rinci.'],
  [/Batasi Pengeditan/,'1. Batasi gaya yang boleh dipakai. 2. Pilih jenis pengeditan yang diizinkan; untuk pengecualian, blok teks dulu sebelum membuka popup ini. 3. Mulai terapkan perlindungan.'],
  [/Pembatasan Pemformatan/,'Centang gaya yang tetap boleh dipakai. Gaya lain dan tombol format langsung akan ditolak selama perlindungan aktif.'],
  [/Terapkan Perlindungan/,'Kata sandi boleh dikosongkan. Jika diisi, kata sandi diminta saat menghentikan perlindungan. Dokumen tidak dienkripsi.'],
  [/Buka Proteksi/,'Masukkan kata sandi yang dibuat saat perlindungan diterapkan.'],
  [/^Simbol/,'Pilih font, ketuk simbol yang diinginkan atau ketik kode karakternya, lalu OK.'],
  [/^Font/,'Atur jenis, gaya, ukuran, warna, dan efek huruf. Tab Lanjutan berisi skala dan spasi karakter.']];
const bersih=s=>String(s||'').trim().replace(/\s+/g,' ');
const esc=s=>s.replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
/* popup tanpa teks khusus: bantuan disusun dari isian dan tombol yang ada di popup itu */
/* teks yang berpoin (1. 2. 3. atau Standar:/Kustom:) ditulis satu poin per baris */
function susun(teks){
  return teks.split(/\s+(?=\d\.\s|(?:Standar|Kustom):|Lalu ketuk)/).map(b=>{
    const n=b.match(/^(\d\.)\s+([\s\S]*)$/);
    return n?`<div style="display:flex;gap:6px;margin-bottom:6px"><span style="flex:none;min-width:14px">${n[1]}</span><span style="flex:1">${esc(n[2])}</span></div>`:`<p style="margin:0 0 6px">${esc(b)}</p>`;
  }).join('');
}
function isiBantuan(box,judul){
  const t=BANTU.find(b=>b[0].test(judul));if(t)return susun(t[1]);
  const ambil=q=>[...new Set([...box.querySelectorAll(q)].filter(x=>!x.closest('[data-pb]')).map(x=>{const c=x.cloneNode(true);c.querySelectorAll('select,input,textarea').forEach(y=>y.remove());return bersih(c.textContent||x.title).replace(/[:▾▴]+$/,'');}).filter(v=>v.length>1&&v.length<60))].slice(0,14);
  const isian=ambil('label'),semua=[...box.querySelectorAll('button')].filter(x=>!x.closest('[data-pb]')).map(x=>bersih(x.textContent)),tombol=ambil('button').filter(v=>!/^(OK|Batal|Tutup)$/.test(v));
  const akhir=[semua.includes('OK')&&'OK menerapkan',(semua.includes('Batal')?'Batal atau ✕':'✕')+' menutup tanpa perubahan'].filter(Boolean).join(', ')+'.';
  const daftar=(j,a)=>a.length?`<b>${j}</b><ul>${a.map(v=>`<li>${esc(v)}</li>`).join('')}</ul>`:'';
  return `${daftar('Pengaturan yang tersedia',isian)}${daftar('Tombol',tombol)}<p>${akhir}</p>`;
}
/* Satu-satunya tampilan bantuan: kartu di tengah, judul biru, ✕ di pojok kanan atas, latar kuning. */
function kartu(host,judul,isi){
  const o=document.createElement('div');o.dataset.pb='help';
  o.style.cssText='position:fixed;inset:0;z-index:2147483000;background:rgba(0,0,0,.35);display:flex;align-items:center;justify-content:center';
  o.innerHTML=`<div role="alertdialog" aria-label="Bantuan" style="box-sizing:border-box;background:#fffbe6;color:#111;border:1px solid #e5d58a;width:min(360px,92vw);max-height:94%;display:flex;flex-direction:column;padding:6px 6px 14px 16px;font-size:13px;line-height:1.45;text-align:left;box-shadow:0 8px 28px rgba(0,0,0,.4)"><div style="display:flex;align-items:flex-start;gap:8px"><span aria-hidden="true" style="box-sizing:border-box;flex:none;width:17px;height:17px;margin-top:10px;border:1.5px solid #2b579a;color:#2b579a;font-size:11px;font-weight:700;line-height:14px;text-align:center">?</span><b style="flex:1;color:#2b579a;font-size:14px;padding-top:9px">Bantuan${judul?': '+esc(judul):''}</b><button type="button" aria-label="Tutup bantuan" style="all:unset;cursor:pointer;flex:none;width:40px;height:36px;text-align:center;font-size:17px;color:#111">✕</button></div><div style="overflow:auto;max-height:66vh;min-height:0;margin-top:4px;padding-right:10px;text-align:justify">${isi}</div></div>`;
  o.addEventListener('click',e=>{e.stopPropagation();if(e.target===o||e.target.closest('button'))o.remove();});
  host.appendChild(o);
}
const bantuan=(box,judul)=>kartu(box.closest('.wd')||document.body,judul,isiBantuan(box,judul));
/* dipakai popup Word yang membawa teks bantuannya sendiri; judul diambil dari kepala popup */
window.PopupBantuan=(btn,teks)=>{
  const Q='h3,h2,.hyh,header>b,.fhd>span,.cd-hd>span';
  let el=btn,h=null;
  while(el&&!h){h=el.matches('h3,h2,.hyh')?el:el.querySelector(Q);el=el.parentElement;}
  const c=h?.cloneNode(true);c?.querySelectorAll('button,[data-h],[data-pb]').forEach(x=>x.remove());
  kartu(btn.closest('.wd')||document.body,bersih(c?.textContent),susun(teks));
};
function tutup(box){
  const b=[...box.querySelectorAll('button')].filter(x=>!x.closest('[data-pb]'));
  const k=b.find(x=>x.matches('.x,.cx')||/^(Batal|Tutup|Cancel)$/.test(bersih(x.textContent)))||(b.length===1&&bersih(b[0].textContent)==='OK'&&b[0]);
  if(k)return k.click();
  const dim=box.parentElement?.querySelector(':scope>[data-x]');
  if(dim)return dim.click();
  (box.closest('.ov,.dlgbg')||box).remove();
}
/* popup sudah punya tombol sendiri? dikenali dari labelnya, atau dari tanda ? / ✕ di kepala popup */
function sendiri(box,label,tanda){
  return [...box.querySelectorAll('[aria-label],button,b,[role=button]')].some(x=>!x.closest('[data-pb]')&&
    (x.getAttribute('aria-label')===label||(tanda.test(bersih(x.textContent))&&x.closest('h3,h2,header,.hyh,[data-h]'))));
}
function pasang(box){
  /* ? dan ✕ hanya untuk popup di editor Word, Excel, dan PowerPoint */
  if(!box.closest('.wd,.xl,.pp'))return;
  const adaT=sendiri(box,'Tutup',/^[✕×]$/),adaB=sendiri(box,'Bantuan',/^\?$/);
  /* tombol tambahan yang ternyata dobel dengan milik popup dibuang */
  box.querySelectorAll('span[data-pb]>button').forEach(x=>{if(x.getAttribute('aria-label')==='Tutup'?adaT:adaB)x.remove();});
  if(box.querySelector('[data-pb]')||(adaT&&adaB))return;
  let h=box.querySelector('h3,h2');
  const judul=bersih(h?.textContent||box.getAttribute('aria-label')||'Pesan');
  if(!h){if(!box.childElementCount)return;h=document.createElement('h3');h.style.margin='0 0 8px';box.prepend(h);}
  const s=document.createElement('span');s.dataset.pb='1';s.style.cssText='float:right;display:inline-flex;gap:2px;margin:-4px -6px 0 8px';
  for(const[t,label,fn]of[['?','Bantuan',()=>bantuan(box,judul)],['✕','Tutup',()=>tutup(box)]]){
    if(label==='Bantuan'?adaB:adaT)continue;
    const b=document.createElement('button');b.type='button';b.textContent=t;b.setAttribute('aria-label',label);
    b.style.cssText='all:unset;cursor:pointer;width:30px;height:28px;text-align:center;font-size:16px;color:#444';
    b.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();fn();});s.appendChild(b);
  }
  h.appendChild(s);
}
const pindai=()=>document.querySelectorAll('.dg,.dlg,.sheet').forEach(pasang);
new MutationObserver(pindai).observe(document.documentElement,{childList:true,subtree:true});
})();
