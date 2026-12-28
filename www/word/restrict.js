/* Panel "Batasi Pengeditan" seperti Word. Perlindungan berlaku selama dokumen terbuka. */
(function(){
'use strict';
const TYPES=[['tc','Perubahan terlacak'],['cm','Komentar'],['form','Mengisi formulir'],['ro','Tidak ada perubahan (Hanya baca)']];
let S,C,pane,last;
const fresh=()=>({fmt:false,allow:null,noTheme:false,noSet:false,edit:false,type:'ro',users:['Semua Orang'],on:false,pw:''});
const h=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const perm=()=>[...C.page.querySelectorAll('[data-perm]')];
const mine=(el,u)=>(el.getAttribute('data-perm')||'').split('|').includes(u);
const picked=()=>{if(!last||!C.page.contains(last.commonAncestorContainer))return[];
  const q='p,h1,h2,h3,h4,li,td,blockquote,div';return[...C.page.querySelectorAll(q)].filter(el=>!el.querySelector(q)&&last.intersectsNode(el));};

function lock(){
  const ro=S.on&&S.edit&&S.type!=='tc';
  C.page.contentEditable=ro?'false':'true';
  C.wd.querySelectorAll('.hf').forEach(x=>x.contentEditable=ro?'false':'true');
  perm().forEach(x=>{if(ro)x.contentEditable='true';else x.removeAttribute('contenteditable');});
}
/* tombol pita yang ditolak selama perlindungan aktif */
function guard(e){
  if(!S.on||!e.target.closest)return;
  const b=e.target.closest('[data-a],[data-s]');if(!b||b.closest('.ov'))return;
  const a=b.dataset.a||b.dataset.s;
  if(a==='restrict')return;
  let no=false;
  if(S.fmt){
    const st=/^style:(\d+)/.exec(a);
    no=/^(bold|italic|underline|strikeThrough|subscript|superscript|font|size|fontdlg|grow|shrink)$|clr|color/i.test(a)||(st&&S.allow&&!S.allow.includes(+st[1]))||(S.noTheme&&/^dm:(theme|col|font)/.test(a))||(S.noSet&&/^dm:(set|sset)/.test(a));
  }
  if(S.edit){
    if(S.type==='tc')no=no||/^tc(acc|rej|menu)/.test(a);
    else{
      const n=last&&last.commonAncestorContainer,el=n&&(n.nodeType===1?n:n.parentElement);
      const free=el&&el.closest('[data-perm]');
      if(!free&&b.closest('.ribbon')&&!(S.type==='cm'&&/^(comment$|cm)/.test(a))&&!/^(read|print|find|zoom|tab|tcview|tcshow|save|new|open)/i.test(a))no=true;
    }
  }
  if(no){e.preventDefault();e.stopImmediatePropagation();C.toast('Dibatasi oleh perlindungan dokumen');}
}
function settings(){
  const names=C.styles,on=S.allow||names.map((_,i)=>i);
  const ck=(c,t,v,off)=>`<label class="ck"><input type="checkbox" class="${c}"${v?' checked':''}${off?' disabled':''}>${t}</label>`;
  const d=C.dlg('Pembatasan Pemformatan',`<h4>Gaya</h4>${ck('f','Batasi pemformatan ke pilihan gaya',S.fmt)}<small>Gaya yang tidak dicentang dan pemformatan langsung tidak dapat dipakai.</small><span>Gaya yang dicentang diizinkan:</span><div class="ls" style="height:170px;flex:none;overflow:auto;border:1px solid #888">${names.map((n,i)=>`<label class="ck"><input type="checkbox" value="${i}"${on.includes(i)?' checked':''}>${h(n)}</label>`).join('')}</div>
    <div class="mr"><button type="button" data-p="all">Semua</button><button type="button" data-p="min">Minimum Disarankan</button><button type="button" data-p="none">Tidak Ada</button></div><h4>Pemformatan</h4>${ck('',"Izinkan FormatOtomatis mengabaikan pembatasan",false,true)}${ck('t','Blokir pergantian Tema atau Skema',S.noTheme)}${ck('s','Blokir pergantian Set Gaya Cepat',S.noSet)}`,()=>{
      S.fmt=d.querySelector('.f').checked;S.allow=[...d.querySelectorAll('.ls input:checked')].map(x=>+x.value);S.noTheme=d.querySelector('.t').checked;S.noSet=d.querySelector('.s').checked;draw();},'OK');
  d.querySelector('.dg').classList.add('mst','sm','tetap');
  const sync=()=>d.querySelectorAll('.ls input,[data-p]').forEach(x=>x.disabled=!d.querySelector('.f').checked);
  d.querySelector('.f').onchange=sync;sync();
  d.addEventListener('click',e=>{const p=e.target.dataset.p;if(p)d.querySelectorAll('.ls input').forEach(x=>x.checked=p==='all'||(p==='min'&&+x.value<4));});
}
function start(){
  const d=C.dlg('Mulai Terapkan Perlindungan',`<h4>Metode perlindungan</h4><label class="ck"><input type="radio" checked>Kata sandi</label><small>(Dokumen tidak dienkripsi. Pengguna yang berniat buruk dapat mengubah berkas dan menghapus kata sandi.)</small><label>Masukkan kata sandi baru (opsional):<input type="password" class="p1"></label><label>Masukkan ulang untuk konfirmasi:<input type="password" class="p2"></label><label class="ck"><input type="radio" disabled>Autentikasi pengguna</label><small>(Memerlukan layanan Akses Terbatas, belum tersedia.)</small>`,()=>{
    const v=d.querySelector('.p1').value;if(v!==d.querySelector('.p2').value){C.toast('Konfirmasi kata sandi tidak sama');return false;}
    S.pw=v;S.on=true;if(S.edit&&S.type==='tc')C.track(true);lock();draw();},'OK');
  d.querySelector('.dg').classList.add('mst','sm');
}
function stop(){
  const end=()=>{S.on=false;if(S.edit&&S.type==='tc')C.track(false);lock();draw();};
  if(!S.pw)return end();
  const d=C.dlg('Buka Proteksi Dokumen','<label>Kata sandi:<input type="password" class="p1"></label>',()=>{if(d.querySelector('.p1').value!==S.pw){C.toast('Kata sandi salah');return false;}end();},'OK');
}
const close=()=>pane?.closest('.ov')?.remove();
function draw(){
  if(!pane)return;
  const sec=t=>`<div style="font-weight:700;border-bottom:1px solid #bbb;margin:14px 0 6px">${t}</div>`;
  const link=(a,t)=>`<div data-r="${a}" style="color:#2b579a;cursor:pointer;margin:8px 0">${t}</div>`;
  const ck=(a,t,v)=>`<label class="ck"><input type="checkbox" data-r="${a}"${v?' checked':''}>${t}</label>`;
  const btn=(a,t,ok)=>`<button type="button" data-r="${a}"${ok?'':' disabled'} style="padding:7px 12px;margin:6px 0">${t}</button>`;
  const sel=picked();
  pane.innerHTML=(S.on
    ?`<p>Dokumen ini dilindungi dari perubahan yang tidak diinginkan.</p><p>${S.edit?'Jenis yang diizinkan: '+TYPES.find(t=>t[0]===S.type)[1]:'Pemformatan dibatasi.'}</p>${perm().length?link('next','Temukan wilayah berikutnya yang dapat saya edit')+link('show','Tampilkan semua wilayah yang dapat saya edit'):''}${btn('stop','Hentikan Proteksi',true)}`
    :sec('1. Pembatasan pemformatan')+ck('fmt','Batasi pemformatan ke pilihan gaya',S.fmt)+link('set','Pengaturan…')+sec('2. Pembatasan pengeditan')+ck('edit','Izinkan hanya jenis pengeditan ini dalam dokumen:',S.edit)+
    `<select data-r="type" style="width:100%;margin-top:6px;height:30px"${S.edit?'':' disabled'}>${TYPES.map(([k,t])=>`<option value="${k}"${k===S.type?' selected':''}>${t}</option>`).join('')}</select>`+
    (S.edit&&(S.type==='ro'||S.type==='cm')?sec('Pengecualian (opsional)')+`<div>Blok bagian dokumen, lalu pilih siapa yang boleh mengeditnya dengan bebas.</div><div>Grup:</div><div style="border:1px solid #999;padding:4px">${S.users.map((u,i)=>`<div style="display:flex;align-items:center;gap:8px"><input type="checkbox" data-r="u" data-i="${i}"${sel.length&&sel.every(x=>mine(x,u))?' checked':''}><span style="flex:1">${h(u)}</span><button type="button" data-r="um" data-i="${i}">▾</button></div>`).join('')}</div>${link('more','👥 Pengguna lainnya…')}`:'')+
    sec('3. Mulai penerapan')+'<div>Siap menerapkan pengaturan ini? (Anda dapat menonaktifkannya nanti)</div>'+btn('go','Ya, Mulai Terapkan Perlindungan',S.fmt||S.edit))+sec('Lihat juga')+link('irm','Batasi izin…');
}
const show=list=>list.forEach(x=>{x.style.outline='2px solid #e8b800';setTimeout(()=>x.style.outline='',2500);});
let cur=0;
function next(list){if(!list.length)return C.toast('Tidak ada wilayah');const x=list[cur++%list.length];x.scrollIntoView({block:'center'});show([x]);}
function act(e){
  const t=e.target.closest('[data-r]');if(!t)return;const r=t.dataset.r,u=S.users[+t.dataset.i];
  if(e.type==='change'){
    if(r==='fmt')S.fmt=t.checked;else if(r==='edit')S.edit=t.checked;else if(r==='type')S.type=t.value;
    else if(r==='u'){const sel=picked();if(!sel.length){C.toast('Blok bagian dokumen dulu');}
      sel.forEach(x=>{const a=(x.getAttribute('data-perm')||'').split('|').filter(v=>v&&v!==u);if(t.checked)a.push(u);if(a.length)x.setAttribute('data-perm',a.join('|'));else x.removeAttribute('data-perm');});}
    return draw();
  }
  if(r==='set')settings();else if(r==='go')start();else if(r==='stop')stop();
  else if(r==='irm')C.toast('Manajemen hak (IRM) belum tersedia');
  else if(r==='next'){close();next(perm());}else if(r==='show'){close();show(perm());}
  else if(r==='more'){const d=C.dlg('Tambah Pengguna','<label>Nama atau email (pisahkan dengan ;):<input type="text" class="n"></label>',()=>{S.users=[...new Set([...S.users,...d.querySelector('.n').value.split(';').map(v=>v.trim().replace(/\|/g,'')).filter(Boolean)])];draw();},'OK');}
  else if(r==='um'){const own=()=>perm().filter(x=>mine(x,u));
    C.menu(t,[['Temukan wilayah berikutnya yang dapat diedit pengguna ini',()=>{close();next(own());}],['Tampilkan semua wilayah yang dapat diedit pengguna ini',()=>{close();show(own());}],['Hapus semua izin pengeditan pengguna ini',()=>{own().forEach(x=>{const a=x.getAttribute('data-perm').split('|').filter(v=>v!==u);if(a.length)x.setAttribute('data-perm',a.join('|'));else x.removeAttribute('data-perm');});draw();}]]);}
}
window.Restrict={
  open(ctx){
    if(!C||C.page!==ctx.page){C=ctx;S=fresh();ctx.wd.addEventListener('click',guard,true);ctx.wd.addEventListener('change',guard,true);
      document.addEventListener('selectionchange',()=>{const s=getSelection();if(s.rangeCount&&C.page.contains(s.anchorNode)){last=s.getRangeAt(0).cloneRange();}});}
    const g=getSelection();last=g.rangeCount&&C.page.contains(g.anchorNode)?g.getRangeAt(0).cloneRange():null;cur=0;
    /* pola Ubah Gaya: judul & tombol diam, isi digulir maks. 66% tinggi layar */
    const d=C.dlg('Batasi Pengeditan','',()=>{},'Tutup');d.querySelector('.dg').classList.add('mst','sm');d.querySelector('.x').remove();
    pane=d.querySelector('.db');
    pane.addEventListener('click',e=>{if(!e.target.matches('input,select'))act(e);});pane.addEventListener('change',act);
    draw();
  },
  reset(){if(!C)return;S=fresh();lock();close();}
};
})();
