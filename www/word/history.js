/* Riwayat Urungkan/Ulangi milik Word.
   Riwayat bawaan browser hanya mengenal ketikan dan execCommand; perubahan yang langsung menyentuh DOM
   (gambar, bentuk, tabel, gaya, desain, tata letak, header/footer) memutusnya. Di sini setiap langkah adalah
   potret keadaan dokumen, sehingga semua fitur ikut tercatat tanpa perlu kait khusus.
   o.read()        -> objek berisi teks saja (keadaan dokumen)
   o.write(state, caret) memulihkan potret
   o.caret() / o.busy() / o.changed(bisaUrung, bisaUlang) */
(function(root){
'use strict';
const MAX=100,BUDGET=30e6,IDLE=600,LONGEST=4000;
root.WordHistory=function(o){
  /* gambar (data URI) disimpan sekali saja, potret hanya menyimpan nomornya */
  const ids=new Map(),blobs=[];
  const pack=s=>s.replace(/data:[^"\s]{200,}/g,u=>{let i=ids.get(u);if(i===undefined){i=blobs.push(u)-1;ids.set(u,i);}return '\u0002'+i+'\u0002';});
  const unpack=s=>s.replace(/\u0002(\d+)\u0002/g,(_,i)=>blobs[+i]);
  const take=()=>{const st=o.read(),p={};for(const k in st)p[k]=pack(st[k]);return{p,key:Object.values(p).join('\u0001')};};
  let cur=null,undos=[],redos=[],timer=0,since=0,acted=false,pending=false,hold=false;

  const notify=()=>o.changed(!!cur&&(undos.length>0||pending),!!cur&&redos.length>0&&!pending);
  const trim=()=>{let size=0,i=undos.length;while(i>0&&(size+=undos[i-1].key.length)<BUDGET)i--;
    undos.splice(0,Math.max(i,undos.length-MAX));};
  function commit(){
    clearTimeout(timer);timer=0;since=0;pending=false;
    if(!cur||hold)return notify();
    const n=take();
    if(n.key!==cur.key){
      n.end=o.caret();n.at=n.end;
      /* perubahan tanpa tindakan pengguna (paginasi, gambar selesai dimuat) menyatu dengan langkah terakhir */
      if(acted){undos.push(cur);redos=[];cur=n;trim();acted=false;}
      else{n.at=cur.at;n.end=cur.end;cur=n;}
    }
    notify();
  }
  function fire(){if(o.busy()&&Date.now()-since<60000){timer=setTimeout(fire,200);return;}commit();}
  /* typed: perubahan dari mengetik/perintah, sehingga tombol Urungkan boleh langsung aktif */
  function touch(typed){
    if(!cur||hold)return;
    if(typed&&acted){if(!pending){pending=true;notify();}}
    if(!since)since=Date.now();
    else if(timer&&Date.now()-since>LONGEST&&!o.busy())return;
    clearTimeout(timer);timer=setTimeout(fire,IDLE);
  }
  function step(from,to,redo){
    if(o.busy(true))return false;
    if(timer||pending)commit();
    if(!from().length)return false;
    const prev=cur;to().push(prev);cur=from().pop();
    hold=true;
    try{const st={};for(const k in cur.p)st[k]=unpack(cur.p[k]);o.write(st,redo?cur.end:cur.at);}
    finally{hold=false;}
    /* pakai hasil pemulihan sebagai patokan, agar beda penulisan HTML tidak dianggap perubahan baru */
    const n=take();n.at=cur.at;n.end=cur.end;cur=n;acted=false;notify();return true;
  }
  return{
    touch,
    /* dipanggil saat pengguna melakukan sesuatu */
    act(){acted=true;},
    /* tutup langkah yang masih terbuka, mis. sebelum menekan tombol perintah */
    flush(){if(timer&&!o.busy())commit();},
    /* posisi kursor terakhir sebelum perubahan berikutnya */
    caretMoved(){if(cur&&!timer&&!pending&&!hold){const c=o.caret();if(c)cur.at=c;}},
    undo:()=>step(()=>undos,()=>redos,false),
    redo:()=>step(()=>redos,()=>undos,true),
    /* dokumen baru dibuka: riwayat mulai dari nol */
    reset(){clearTimeout(timer);timer=0;since=0;pending=false;acted=false;undos=[];redos=[];ids.clear();blobs.length=0;cur=take();cur.at=cur.end=o.caret();notify();},
    refresh:notify
  };
};
})(window);
