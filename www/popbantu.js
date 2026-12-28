/* Tombol ? (bantuan) dan ✕ (tutup) di pojok kanan atas semua popup. */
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
function isiBantuan(box,judul){
  const t=BANTU.find(b=>b[0].test(judul));if(t)return `<p>${esc(t[1])}</p>`;
  const ambil=q=>[...new Set([...box.querySelectorAll(q)].filter(x=>!x.closest('[data-pb]')).map(x=>{const c=x.cloneNode(true);c.querySelectorAll('select,input,textarea').forEach(y=>y.remove());return bersih(c.textContent||x.title).replace(/[:▾▴]+$/,'');}).filter(v=>v.length>1&&v.length<60))].slice(0,14);
  const isian=ambil('label'),tombol=ambil('button').filter(v=>!/^(OK|Batal|Tutup)$/.test(v));
  const daftar=(j,a)=>a.length?`<b>${j}</b><ul>${a.map(v=>`<li>${esc(v)}</li>`).join('')}</ul>`:'';
  return `<p>Popup "${esc(judul)}".</p>${daftar('Pengaturan yang tersedia',isian)}${daftar('Tombol',tombol)}<p>OK menerapkan, Batal atau ✕ menutup tanpa perubahan.</p>`;
}
function bantuan(box,judul){
  const o=document.createElement('div');o.dataset.pb='help';
  o.style.cssText='position:fixed;inset:0;z-index:2147483000;background:rgba(0,0,0,.35);display:flex;align-items:center;justify-content:center';
  o.innerHTML=`<div role="dialog" style="background:#fff;color:#222;width:min(360px,92vw);max-height:94%;display:flex;flex-direction:column;padding:14px 16px;font-size:13px;box-shadow:0 4px 18px rgba(0,0,0,.3)"><b style="color:#2b579a;font-size:14px">Bantuan: ${esc(judul)}</b><div style="overflow:auto;max-height:66vh;min-height:0;margin:8px 0">${isiBantuan(box,judul)}</div><button type="button" style="align-self:flex-end;padding:6px 16px">Tutup</button></div>`;
  o.addEventListener('click',e=>{e.stopPropagation();if(e.target===o||e.target.closest('button'))o.remove();});
  (box.closest('.wd')||document.body).appendChild(o);
}
function tutup(box){
  const b=[...box.querySelectorAll('button')].filter(x=>!x.closest('[data-pb]'));
  const k=b.find(x=>x.matches('.x,.cx')||/^(Batal|Tutup|Cancel)$/.test(bersih(x.textContent)))||(b.length===1&&bersih(b[0].textContent)==='OK'&&b[0]);
  if(k)return k.click();
  const dim=box.parentElement?.querySelector(':scope>[data-x]');
  if(dim)return dim.click();
  (box.closest('.ov,.dlgbg')||box).remove();
}
function pasang(box){
  if(box.querySelector('[data-pb]'))return;
  const adaT=box.querySelector('[aria-label="Tutup"]'),adaB=box.querySelector('[aria-label="Bantuan"]');
  if(adaT&&adaB)return;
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
