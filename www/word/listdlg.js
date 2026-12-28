/* Popup "Tentukan Daftar Bertingkat Baru" dan "Tentukan Gaya Daftar Baru" seperti Word. */
(function(){
'use strict';
const NS=[['decimal','1, 2, 3, …'],['upperRoman','I, II, III, …'],['lowerRoman','i, ii, iii, …'],['upperLetter','A, B, C, …'],['lowerLetter','a, b, c, …'],['decimalZero','01, 02, 03, …'],['bullet','Poin'],['none','(tanpa)']];
const opt=(a,v)=>a.map(([k,t])=>`<option value="${k}"${String(k)===String(v)?' selected':''}>${t}</option>`).join('');
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const sel=(n,c,a,v,off)=>`<label>${n}<select class="${c}"${off?' disabled':''}>${opt(a,v)}</select></label>`;
const num=(n,c,v,step=1,off)=>`<label>${n}<input type="number" class="${c}" value="${v}" min="0" step="${step}"${off?' disabled':''}></label>`;
const btn=(c,t,title='')=>`<button type="button" class="${c}" title="${title}">${t}</button>`;
const lv9=Array.from({length:9},(_,i)=>[i,i+1]);

function open(o,style){
  const spec=o.spec,ex=i=>spec[i][3]||(spec[i][3]={});
  spec.forEach((l,i)=>{spec[i]=[l[0],l[1],l[2],{...l[3]}];const x=ex(i);x.ind??=+((i+1)*.63).toFixed(2);x.start??=1;x.lf={...x.lf};});
  let L=0;
  const preview='<div class="ldpv" style="border:1px solid #999;background:#fff;color:#000;padding:6px;overflow:hidden"></div>';
  const U=o.ui,W=U.WI;
  const ib=(c,t,title,off)=>`<button type="button" class="b ${c}" title="${title}" aria-label="${title}"${off?' disabled style="opacity:.4"':''}>${t}</button>`;
  const dd=(c,title)=>ib('gdd '+c,'<span class="v"></span><i class="ar">▾</i>',title);
  const body=style
    ?`<h4>Properti</h4><label class="row">Nama<input type="text" class="nm" maxlength="30" value="Gaya1"></label><label class="row">Tipe gaya<input type="text" value="Daftar" disabled style="width:100%;box-sizing:border-box"></label>
      <h4>Pemformatan</h4><label class="row">Mulai dari<input type="number" class="st" min="1"></label><label class="row">Terapkan ke<select class="lv">${opt(lv9.map(([i])=>[i,'Level '+(i+1)]),0)}</select></label>
      <div class="mr gfc">${dd('gfont','Font')}${dd('gsize','Ukuran font')}${ib('gclr',`<span>${W.fcolor}</span><i class="ar">▾</i>`,'Warna font')}<select class="gscr" disabled><option>Latin</option></select></div>
      <div class="mr gfc biu">${ib('xb',W.bold,'Tebal')}${ib('xi',W.italic,'Miring')}${ib('xu',W.underline,'Garis bawah',true)}</div>
      <div class="mr gfc biu">${ib('on',W.ol,'Penomoran')}${ib('bl',W.ul,'Poin')}<select class="ns" style="flex:1;min-width:0;height:30px">${opt(NS,'')}</select>${ib('sy','Ω','Simbol')}${ib('pi','🖼','Gambar')}${ib('out',W.outd,'Kurangi inden')}${ib('in',W.ind,'Tambah inden')}</div><input type="file" class="file" accept="image/png" hidden>
      ${preview}<div class="ds"></div>
      <div class="mr"><label class="ck"><input type="radio" name="sc" checked>Hanya di dokumen ini</label><label class="ck"><input type="radio" name="sc" disabled>Dokumen baru dari templat ini</label></div>`
    :`<div>Klik level untuk diubah:</div><div style="display:flex;gap:6px"><select class="lv" size="9" style="width:44px">${opt(lv9,0)}</select><div style="flex:1;min-width:0;display:flex;flex-direction:column">${preview}</div></div>
      <h4>Format nomor</h4><div class="pr">${'<label>Masukkan format nomor<input type="text" class="tx" maxlength="40" style="width:100%;box-sizing:border-box"></label>'}${btn('fn','Font…')}</div>
      <div class="pr">${sel('Gaya nomor level ini','ns',NS)}${sel('Sertakan nomor level dari','inc',[])}</div>
      <h4>Posisi</h4><div class="pr">${sel('Perataan nomor','',[[0,'Kiri']],0,true)}${num('Rata pada (cm)','',0,.1,true)}</div><div class="pr">${num('Inden teks pada (cm)','ind',0,.1)}${btn('all','Atur untuk Semua Level…')}</div>
      <div class="mx" hidden><h4>Lainnya</h4><div class="pr">${sel('Terapkan perubahan ke','',[[0,'Seluruh daftar']],0,true)}${sel('Tautkan level ke gaya','',[[0,'(tanpa gaya)']],0,true)}</div><div class="pr">${sel('Level yang tampil di galeri','',[[0,'Level 1']],0,true)}<label>Nama daftar ListNum<input disabled></label></div>
      <div class="pr">${num('Mulai dari','st',1)}${sel('Ikuti nomor dengan','sf',[['tab','Karakter tab'],['space','Spasi'],['none','Tidak ada']])}</div><label class="ck"><input type="checkbox" disabled>Mulai ulang daftar setelah</label><label class="ck"><input type="checkbox" class="lg">Penomoran gaya legal</label></div>`;
  const d=o.dlg(style?'Tentukan Gaya Daftar Baru':'Tentukan Daftar Bertingkat Baru',body,()=>{
    if(style)o.save(d.querySelector('.nm').value.trim()||'Gaya1',spec);o.apply(spec);},'OK');
  const q=c=>d.querySelector('.'+c);
  if(!style){
    d.querySelector('.dg').classList.add('mst','sm');
    const m=document.createElement('button');m.type='button';m.className='mo';m.textContent='Lainnya >>';m.style.marginRight='auto';d.querySelector('.dbt').prepend(m);
  }
  if(style){
    d.querySelector('.dg').classList.add('mst','sm');
    const fm=document.createElement('button');fm.type='button';fm.className='stfm';fm.textContent='Format ▴';fm.style.marginRight='auto';d.querySelector('.dbt').prepend(fm);
  }
  d.querySelectorAll('.ck').forEach(l=>l.style.justifyContent='flex-start');
  d.querySelectorAll('.pr').forEach(r=>{r.style.cssText='display:flex;gap:8px;align-items:flex-end;flex:none';[...r.children].forEach(c=>c.style.cssText=c.tagName==='LABEL'?'display:flex;flex-direction:column;gap:2px;flex:1;min-width:0':'flex:1;min-width:0;height:32px');});
  d.querySelectorAll('.db label:not(.ck):not(.pr>label)').forEach(l=>l.style.cssText=style?'display:grid;grid-template-columns:9.6em minmax(0,1fr);align-items:center;gap:8px;flex:none':'display:flex;justify-content:space-between;align-items:center;gap:8px');
  d.querySelectorAll('.ldr').forEach(r=>r.style.cssText='display:flex;gap:4px;align-items:center;flex-wrap:wrap');
  const draw=()=>{
    const c=[1,1,1,1,1,1,1,1,1];
    q('ldpv').innerHTML=spec.map((l,i)=>`<div style="display:flex;gap:4px;align-items:center;font-size:11px;margin:3px 0 3px ${i*11}px"><span style="white-space:nowrap;${esc(l[3].css||'')}">${esc(window.WordList.marker(spec,i,c))}</span><i style="flex:1;border-top:3px solid ${i===L?'#000':'#aaa'}"></i></div>`).join('');
    const[f,t,lg,x]=spec[L];
    q('ns').value=f;if(q('st'))q('st').value=x.start;
    if(style){q('ds').textContent=`Level: ${L+1} + Gaya: ${NS.find(n=>n[0]===f)?.[1]} + Mulai: ${x.start} + Inden pada: ${x.ind} cm`;q('gfont').firstChild.textContent=x.lf.lfont||'(bawaan)';q('gsize').firstChild.textContent=x.lf.lsize||11;
      for(const[c,on]of[['xb',x.lf.lb],['xi',x.lf.li],['on',f!=='bullet'],['bl',f==='bullet']])q(c).classList.toggle('on',!!on);return;}
    q('tx').value=t;q('ind').value=x.ind;q('lg').checked=!!lg;q('sf').value=x.sfx||'tab';
    q('inc').innerHTML='<option value="">—</option>'+opt(lv9.slice(0,L).map(([i])=>[i,'Level '+(i+1)]),'');q('inc').disabled=!L;
  };
  const font=()=>{const x=ex(L);o.font(0,{},x.lf,()=>{x.css=o.mkCss(x.lf);draw();});};
  const kind=f=>{const l=spec[L];l[1]=f==='bullet'?'●':f==='none'?'':l[0]==='bullet'||l[0]==='none'?'%'+(L+1)+'.':l[1];l[0]=f;delete l[3].img;};
  d.addEventListener('input',e=>{const t=e.target,l=spec[L],x=ex(L),k=t.className,v=t.value;
    if(k==='lv')L=+v;else if(k==='ns')kind(v);else if(k==='tx')l[1]=v;else if(k==='ind')x.ind=+v||0;else if(k==='st')x.start=Math.max(1,+v||1);
    else if(k==='lg')l[2]=t.checked?1:0;else if(k==='sf')x.sfx=v;else if(k==='cl'){x.lf.lcolor=v;x.css=o.mkCss(x.lf);}
    else if(k==='inc'&&v!=='')l[1]='%'+(+v+1)+'.'+l[1];else return;
    draw();});
  const set=(k,v)=>{U.closeWP();const x=ex(L);if(v===''||v===null)delete x.lf[k];else x.lf[k]=v;x.css=o.mkCss(x.lf);draw();};
  if(style){q('file').onchange=e=>{const r=new FileReader();r.onload=()=>{kind('bullet');ex(L).img=r.result.split(',')[1];draw();};if(e.target.files[0])r.readAsDataURL(e.target.files[0]);};}
  d.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;const k=['gfont','gsize','gclr','stfm','xb','xi','on','bl','sy','pi','out','in','fn','mo','all'].find(c=>b.classList.contains(c)),x=ex(L);
    if(k==='fn')return font();
    if(k==='gclr')return U.openWP(b,U.WordPal({attr:c=>`data-v="${c}"`,cur:x.lf.lcolor||'',auto:{label:'(bawaan)',attr:'data-v=""',on:!x.lf.lcolor}}),ev=>{const t=ev.target.closest('[data-v]');if(t)set('lcolor',t.dataset.v);});
    if(k==='gfont'||k==='gsize'){const key=k==='gfont'?'lfont':'lsize';return U.openWP(b,['',...(k==='gfont'?U.FONTS:U.SIZES)].map(v=>`<div class="mi" data-v="${v}"><span>${v||'(bawaan)'}</span></div>`).join(''),ev=>{const t=ev.target.closest('[data-v]');if(t)set(key,t.dataset.v);});}
    if(k==='stfm')return U.openWP(b,'<div class="mi" data-f="font"><span>Font…</span></div><div class="mi" data-f="num"><span>Penomoran…</span></div>',ev=>{const t=ev.target.closest('[data-f]');if(!t)return;U.closeWP();
      if(t.dataset.f==='font')font();else open({...o,spec:spec.slice(),apply:s=>{s.forEach((l,i)=>spec[i]=l);draw();}},false);});
    if(k==='pi')return q('file').click();
    if(k==='mo'){const m=q('mx');m.hidden=!m.hidden;q('mo').textContent=m.hidden?'Lainnya >>':'<< Ringkas';return;}
    if(k==='all'){const a=o.dlg('Atur untuk Semua Level',num('Posisi nomor/poin level pertama (cm)','',0,.1,true)+num('Posisi teks level pertama (cm)','a1',spec[0][3].ind,.1)+num('Inden tambahan tiap level (cm)','a2',.63,.1),()=>{
      spec.forEach((l,i)=>l[3].ind=+(+a.querySelector('.a1').value+i*a.querySelector('.a2').value).toFixed(2));draw();},'OK');return;}
    if(k==='xb'||k==='xi'){const p=k==='xb'?'lb':'li';x.lf[p]=!x.lf[p];x.css=o.mkCss(x.lf);}
    else if(k==='on')kind('decimal');else if(k==='bl')kind('bullet');
    else if(k==='sy')return o.symbol(spec[L][0]==='bullet'?spec[L][1]:'●',ch=>{kind('bullet');spec[L][1]=ch;draw();});
    else if(k==='in'||k==='out')x.ind=Math.max(0,+(x.ind+(k==='in'?.63:-.63)).toFixed(2));else return;
    draw();});
  if(!style)q('ldpv').style.cssText+=';flex:1;display:flex;flex-direction:column;justify-content:space-evenly';
  draw();
}
window.ListDlg={multi:o=>open(o,false),style:o=>open(o,true)};
})();
