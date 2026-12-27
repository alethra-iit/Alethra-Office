/* PowerPoint editor (gaya PowerPoint 2013) — Apps.ppt.mount(root,{file,onHome})
   Tahap 1: tab BERANDA (Papan klip, Slide, Font, Paragraf, Gambar, Penyuntingan) + panel slide + kanvas slide.
   Buka/Simpan .pptx: lihat pptx-io.js (window.PptxIO). */
(function(){
let W=1280;const H=720;
const CDN={
  jszip:'lib/jszip.min.js',
  pptx:'lib/pptxgen.bundle.js',
  pptxio:'ppt/pptx-io.js'
};
const LOCAL={jszip:'lib/jszip.min.js',pptx:'lib/pptxgen.bundle.js'};
const libs={};
function lib(n,test){
  if(test()) return Promise.resolve();
  return libs[n]||(libs[n]=new Promise((ok,err)=>{
    const urls=[].concat(LOCAL[n]||[],CDN[n]);let i=0;
    const next=()=>{if(i>=urls.length){delete libs[n];return err(new Error('Gagal memuat '+n+' (cek koneksi internet / pemblokir iklan)'));}
      const s=document.createElement('script');s.src=urls[i++];s.onload=ok;s.onerror=()=>{s.remove();next();};document.head.appendChild(s);};
    next();}));
}
const CSS=`
.pp{--acc:#d24726;--ln:#d4d4d4;height:100%;display:flex;flex-direction:column;font:12px "Segoe UI",system-ui,sans-serif;color:#444;background:#fff;position:relative;user-select:none;-webkit-user-select:none}
.pp *{box-sizing:border-box}
.pp button,.pp select,.pp input{font:inherit;color:inherit}
.pp [hidden]{display:none!important}
.pp em{font-style:normal}
.pp .tx,.pp .notes,.pp input[type=text],.pp input[type=number]{user-select:text;-webkit-user-select:text}
.pp .qat{height:26px;display:flex;align-items:center;justify-content:flex-start;position:relative;padding:0 4px 0 6px;font-size:13px}
.pp .qat .l{position:static;flex:none;display:flex;gap:0;align-items:center}
.pp .qat .fn{flex:1;min-width:0;max-width:none;margin:0 8px 0 4px;overflow-x:auto;overflow-y:hidden;white-space:nowrap;text-overflow:clip;text-align:center;scrollbar-width:none;touch-action:pan-x;-webkit-overflow-scrolling:touch;cursor:grab}
.pp .qat .fn::-webkit-scrollbar{display:none}
.pp .qat .w{background:var(--acc);color:#fff;font-weight:700;width:18px;height:16px;display:grid;place-items:center;font-size:11px;margin-right:2px}
.pp .qat button{background:none;border:0;cursor:pointer;width:22px;height:22px;color:#555}
.pp .qat button:hover{background:#e1e1e1}

.pp .tabs{display:flex;height:26px;border-bottom:1px solid var(--ln);background:#fff;overflow-x:auto;scrollbar-width:none}
.pp .tabs::-webkit-scrollbar{display:none}
.pp .tab{flex:none;white-space:nowrap;background:none;border:1px solid transparent;border-bottom:0;padding:0 14px;cursor:pointer;height:26px;font-size:12px}
.pp .tab:hover{color:var(--acc)}
.pp .tab.on{border-color:var(--ln);background:#fff;color:var(--acc);height:27px}
.pp .tab.file{background:var(--acc);color:#fff;padding:0 22px;margin-right:6px;border:0}
.pp .ribbon{height:98px;background:#fff;border-bottom:1px solid var(--ln);display:flex;padding:3px 4px;overflow-x:auto;white-space:nowrap;flex:none;-webkit-overflow-scrolling:touch}
.pp .soon{color:#888;padding:30px 16px;font-size:13px}
.pp .grp{display:flex;flex-direction:column;border-right:1px solid #e3e3e3;padding:0 6px}
.pp .gb{flex:1;display:flex;gap:4px;align-items:flex-start}
.pp .gn{text-align:center;font-size:11px;color:#666;height:16px}
.pp .rows{display:flex;flex-direction:column;gap:1px}
.pp .row{display:flex;gap:2px;align-items:center;height:24px}
.pp .b{min-width:22px;height:22px;border:1px solid transparent;background:none;display:inline-flex;align-items:center;justify-content:center;gap:5px;padding:0 4px;cursor:pointer}
.pp .b:hover{background:#fdeee8;border-color:#e8b5a3}
.pp .b.on{background:#f9d3c5;border-color:#e39b83}
.pp .b.rw{width:100%;justify-content:flex-start}
.pp .b.big{flex-direction:column;height:68px;min-width:48px;gap:3px;font-size:11px}
.pp .b.big em{font-size:24px;line-height:1.1}
.pp .sp1{display:flex;flex-direction:column;align-items:center}
.pp .sp1 .b.big{height:46px;min-width:52px;justify-content:center}
.pp .sp1 .b.sm{height:22px;font-size:11px;padding:0 4px}
.pp select{height:22px;border:1px solid #ababab;background:#fff}
.pp input[type=number]{height:22px;border:1px solid #ababab;width:58px}
.pp .clr{position:relative;width:26px;height:22px;display:grid;place-items:center;cursor:pointer}
.pp .clr:hover{background:#fdeee8}
.pp .clr span{padding:0 3px;line-height:1.1}
.pp .clr input{position:absolute;left:0;bottom:0;width:0;height:0;opacity:0;pointer-events:none;border:0;padding:0}
.pp .ddw{display:inline-flex}.pp .ddw select,.pp .ddw input[type=checkbox]{display:none}
.pp .dd.vl{justify-content:space-between;padding:0 6px;border-color:#ababab;background:#fff;height:22px;min-width:0}
.pp .dd.vl .v{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pp .dd.vl .car{font-style:normal;font-size:8px;color:#666}
.pp .pm.pal{padding:6px;min-width:0}.pp .pm .pr{display:flex;gap:3px;margin-bottom:3px}
.pp .pm .sw{width:20px;height:20px;border:1px solid #bbb;cursor:pointer;display:inline-block}.pp .pm .sw:hover{outline:2px solid #c43e1c;outline-offset:1px}
.pp .pm .mo{padding:6px 4px 2px;cursor:pointer;white-space:nowrap}.pp .pm .mo:hover{background:#fbe3da}
.pp .clr.lb{width:112px;display:flex;align-items:center;justify-content:flex-start;gap:5px;padding:0 4px}
.pp .shg{display:grid;grid-template-columns:repeat(6,24px);grid-auto-rows:22px;border:1px solid var(--ln);width:150px;height:70px;overflow:hidden;padding:1px}
.pp .shg .b{min-width:0;width:24px;height:22px;padding:0}
.pp .main{flex:1;display:flex;min-height:0}
.pp .thumbs{width:192px;flex:none;overflow:auto;background:linear-gradient(#fbfbfb,#efefef);border-right:1px solid #ddd;padding:10px 8px 10px 4px;outline:none}
.pp .th{display:flex;gap:4px;margin-bottom:10px;cursor:pointer}
.pp .th .n{width:20px;text-align:right;color:#777;font-size:12px;padding-top:2px;flex:none}
.pp .th.on .n{color:var(--acc)}
.pp .tv{position:relative;overflow:hidden;background:#fff;border:1px solid #bbb;flex:none}
.pp .th.on .tv,.pp .th2.on .tv{outline:2px solid var(--acc);outline-offset:-1px}
.pp .th.dr .tv{box-shadow:0 -3px 0 var(--acc)}
.pp .sec{display:flex;gap:4px;font-weight:600;margin:4px 0 8px 4px;cursor:pointer;color:#555}
.pp .ws{flex:1;display:flex;flex-direction:column;min-width:0;min-height:0}
.pp .desk{flex:1;overflow:auto;padding:24px;display:flex;background:linear-gradient(#fafafa,#efefef)}
.pp .holder{margin:auto;position:relative;flex:none}
.pp .slide{position:absolute;left:0;top:0;width:${W}px;height:${H}px;background:#fff;transform-origin:0 0;box-shadow:0 0 0 1px #cfcfcf,0 2px 10px rgba(0,0,0,.12);outline:none}
.pp .slide.draw{cursor:crosshair}.pp .slide.paint{cursor:copy}
.pp .notes{height:72px;flex:none;border-top:1px solid #ddd;background:#fff;padding:6px 12px;overflow:auto;outline:none;font-size:13px}
.pp .notes:empty::before{content:attr(data-ph);color:#999}
.pp .sorter{flex:1;overflow:auto;padding:16px;display:flex;flex-wrap:wrap;gap:18px;align-content:flex-start;background:#f2f2f2}
.pp .th2{display:flex;flex-direction:column;align-items:center;gap:4px;cursor:pointer}
.pp .sc{position:absolute;left:0;top:0;width:${W}px;height:${H}px;transform-origin:0 0}
.pp .ob>img.pic,.pp-print .ob>img.pic{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;-webkit-user-drag:none}
.pp .ob{position:absolute;display:flex;flex-direction:column}
.pp .ob>svg.bg{position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none}
.pp .tx{position:relative;width:100%;outline:none;padding:4.8px 9.6px;word-wrap:break-word;overflow-wrap:anywhere;flex:none;max-height:none}
.pp .tx ul,.pp .tx ol{margin:0;padding-left:.9em}
.pp .tx ul ul,.pp .tx ol ol,.pp .tx ul ol,.pp .tx ol ul{padding-left:1.1em}
.pp .tx li{margin:.1em 0}
.pp .tx div,.pp .tx p{margin:0}
.pp .stg .tx:empty::before{content:attr(data-ph)}
.pp .stg .tx:focus:empty::before{content:""}
.pp .stg .ob.ph:not(.sel){outline:1px dotted #8b8b8b}
.pp .stg .ob.sh .tx{pointer-events:none}
.pp .stg .ob.sh.edt .tx{pointer-events:auto}
.pp .stg .ob.sel{outline:calc(1px*var(--inv)) solid #8a8a8a}
.pp .hd{position:absolute;width:calc(10px*var(--inv));height:calc(10px*var(--inv));background:#fff;border:calc(1px*var(--inv)) solid #666;border-radius:50%;transform:translate(-50%,-50%);z-index:3}
.pp .ed{position:absolute;cursor:move;z-index:2}
.pp .ed.t{left:0;right:0;top:calc(-6px*var(--inv));height:calc(12px*var(--inv))}
.pp .ed.b{left:0;right:0;bottom:calc(-6px*var(--inv));height:calc(12px*var(--inv))}
.pp .ed.l{top:0;bottom:0;left:calc(-6px*var(--inv));width:calc(12px*var(--inv))}
.pp .ed.r{top:0;bottom:0;right:calc(-6px*var(--inv));width:calc(12px*var(--inv))}
.pp .mq{position:absolute;border:calc(1px*var(--inv)) dashed #4a7ec8;background:rgba(74,126,200,.12);z-index:5;pointer-events:none}
.pp .find .fw{display:flex;align-items:center;gap:6px;min-width:0}
.pp.pp .find .fw input{flex:0 0 70%;width:70%;min-width:0}
.pp .find .fcnt,.pp .find .fsp{flex:1;min-width:0;text-align:center;color:#555;white-space:nowrap;font-variant-numeric:tabular-nums}
.pp .find{position:absolute;right:24px;top:52px;z-index:9;background:#fff;border:1px solid #aaa;box-shadow:0 6px 18px rgba(0,0,0,.3);padding:10px;display:grid;grid-template-columns:auto 170px;gap:6px;align-items:center}
@media (pointer:coarse){.pp.pp .find{top:72px}}
.pp .find input{height:24px;border:1px solid #aaa;padding:0 4px}
.pp .find .fb{grid-column:1/3;display:flex;gap:4px;justify-content:flex-end}
.pp .find button{height:24px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer;padding:0 8px}
.pp .status{position:relative;z-index:8;background:var(--acc);color:#fff;height:22px;display:flex;align-items:center;justify-content:space-between;padding:0 8px;font-size:11px;text-transform:uppercase;flex:none}
.pp .status .s{display:flex;gap:16px;align-items:center}
.pp .status button{background:none;border:0;color:#fff;cursor:pointer;min-width:20px;height:20px;font-size:12px;text-transform:uppercase;padding:0 4px}
.pp .status button.on{background:rgba(255,255,255,.25)}
.pp .status input{width:130px}
.pp .status .snx{display:none}
.pp .menu{position:absolute;z-index:10;top:52px;left:0;bottom:22px;width:260px;background:var(--acc);color:#fff;padding:8px 0}
.pp .menu button{display:block;width:100%;background:none;border:0;color:#fff;text-align:left;padding:12px 24px;cursor:pointer;font-size:14px}
.pp .menu button:hover{background:rgba(255,255,255,.18)}
.pp .menu hr{border:0;border-top:1px solid rgba(255,255,255,.3);margin:6px 0}
.pp .toast{position:absolute;right:16px;bottom:36px;background:#323130;color:#fff;padding:8px 14px;z-index:60;max-width:min(360px,calc(100% - 32px))}
.pp .pm{position:absolute;z-index:40;background:#fff;border:1px solid #aaa;box-shadow:0 2px 8px rgba(0,0,0,.25);min-width:170px;padding:2px 0;max-height:70vh;overflow:auto}
.pp .pm button{display:flex;align-items:center;gap:8px;width:100%;background:none;border:0;text-align:left;padding:5px 12px;cursor:pointer;white-space:nowrap}
.pp .pm button:hover{background:#fbe3da}
.pp .pm hr{border:0;border-top:1px solid #ddd;margin:3px 0}
.pp .pm.grid{display:grid;grid-template-columns:repeat(3,96px);gap:2px;padding:6px;min-width:0}
.pp .pm.grid button{flex-direction:column;padding:6px 2px;font-size:11px;text-align:center;gap:3px;line-height:1.1;white-space:normal}
.pp .pm.qs{grid-template-columns:repeat(4,56px)}
.pp .pm.qs button{padding:4px}
.pp .sw{display:block;width:44px;height:26px;border-radius:2px}
.pp .show{position:fixed;inset:0;z-index:100;background:#000;display:grid;place-items:center;outline:none}
.pp .sv{position:relative;overflow:hidden;background:#fff}
.pp.rc .ribbon{display:none}
@media (pointer:coarse){
 .pp .qat{height:36px}.pp .qat button{width:28px;height:32px;font-size:16px}
 .pp .tabs{height:36px}.pp .tab{height:36px;padding:0 16px;font-size:13px}.pp .tab.on{height:37px}
 .pp .ribbon{height:148px}.pp .row{height:36px}.pp .b{min-width:34px;height:34px}.pp .b.rw{height:34px}
 .pp select{height:34px;font-size:16px}.pp .dd.vl{height:34px}.pp .pm .sw{width:28px;height:28px}.pp .clr{height:34px;width:36px}.pp .clr.lb{width:120px}
 .pp .shg{grid-template-columns:repeat(6,34px);grid-auto-rows:34px;width:210px;height:106px}.pp .shg .b{width:34px;height:34px}
 .pp .status{height:30px}.pp .menu{top:72px;bottom:30px;overflow:auto}.pp .menu button{padding:16px 24px}
}
@media (max-width:700px){
 .pp .main{flex-direction:column}
 .pp .thumbs{width:auto;height:86px;display:flex;gap:8px;overflow-x:auto;border-right:0;border-bottom:1px solid #ddd;padding:6px}
 .pp .th{margin:0;flex:none}.pp .th .n{display:none}.pp .sec{display:none}
 .pp .desk{padding:10px}.pp .status .s>span:nth-child(2),.pp .status .zr{display:none}
 .pp .status{padding:0 4px;font-size:10px}.pp .status .s{gap:2px;white-space:nowrap;flex:none}
 .pp .status button{min-width:26px;padding:0 2px;font-size:15px}.pp .status .bt,.pp .status .snw+.snw{display:none}.pp .status .snx{display:inline}
 .pp .status .zv{display:inline-block;min-width:30px;text-align:right}
 .pp .find{left:8px;right:8px;grid-template-columns:auto 1fr}
}
@media print{
 body>*:not(.pp-print){display:none!important}
 .pp-print{display:block!important}
 .pp-print .pg{position:relative;width:${W}px;height:${H}px;overflow:hidden;page-break-after:always;break-after:page;-webkit-print-color-adjust:exact;print-color-adjust:exact}
 @page{size:${W}px ${H}px;margin:0}
}
.pp-print{display:none}
.pp-print .ob{position:absolute;display:flex;flex-direction:column}
.pp-print .ob>svg.bg{position:absolute;inset:0;width:100%;height:100%;overflow:visible}
.pp-print .tx{width:100%;padding:4.8px 9.6px;overflow-wrap:anywhere}
.pp-print .tx ul,.pp-print .tx ol{margin:0;padding-left:.9em}.pp-print .tx div,.pp-print .tx p{margin:0}
.pp .b:disabled{opacity:.38;pointer-events:none}
.pp .b.big em svg{display:block}
.pp .ibig{flex-direction:column;height:68px;min-width:50px;gap:2px;font-size:11px;line-height:1.1;white-space:normal;text-align:center;padding:2px 3px}
.pp .ibig em{font-size:26px;line-height:1.1}
.pp .ibig span{display:block}
.pp .xi{display:block;width:20px;height:20px;flex:none}
.pp .b.big .xi,.pp .ibig .xi{width:28px;height:28px}
.pp .b.big em,.pp .ibig em{display:flex;justify-content:center;align-items:center;line-height:1}
.pp .b.rw .xi,.pp .b.sm .xi{width:16px;height:16px}
.pp .b.rw em{display:inline-flex;align-items:center}
.pp .clr .xi{width:16px;height:16px}
.pp .qat .xi{width:16px;height:16px;margin:auto}
.pp .menu button{display:flex;align-items:center;gap:12px}.pp .menu .xi{width:20px;height:20px}
.pp .pm .xi{width:18px;height:18px}
.pp .status .xi{width:15px;height:15px;margin:auto}
.pp .ai .xi{width:14px;height:14px}
.pp .shg .b .xi{width:16px;height:16px}
.pp .b:disabled .xi{opacity:.9}
@media (pointer:coarse){.pp .b.big .xi,.pp .ibig .xi{width:30px;height:30px}.pp .b.rw .xi{width:18px;height:18px}.pp .qat .xi{width:18px;height:18px}}
.pp .ob.tbl .tx{flex:1 1 auto;height:100%}
.pp .ob.tbl .tx table{height:100%}
.pp .tx table,.pp-print .tx table{border-collapse:collapse;width:100%;table-layout:fixed;font-size:inherit}
.pp .tx td,.pp-print .tx td{border:1px solid #fff;padding:4px 8px;vertical-align:top;height:40px;overflow-wrap:anywhere}
.pp .tx table[data-sz] td,.pp-print .tx table[data-sz] td{height:auto}
.pp .tx a,.pp-print .tx a{color:#0563c1;text-decoration:underline}
.pp .ob[data-lk]{cursor:pointer}
.pp .stg .ob[data-lk]{cursor:default}
.pp .med{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;background:#222;color:#fff;font-size:15px;gap:10px;overflow:hidden}
.pp .med video,.pp .med iframe{width:100%;height:100%;border:0;background:#000}
.pp .med audio{width:100%}
.pp .med.au{background:#eef1f5;color:#333}
.pp .med em{font-size:34px}
.pp .stg .ob.mdo .med{pointer-events:none}
.pp .cm{position:absolute;width:26px;height:26px;background:#ffc000;border:1px solid #b88a00;border-radius:3px 3px 3px 0;display:grid;place-items:center;font-size:13px;cursor:pointer;z-index:6;transform:scale(var(--inv));transform-origin:0 0}
.pp .pm.sg{display:grid;grid-template-columns:repeat(8,34px);gap:1px;padding:4px;min-width:0;max-height:60%;overflow:auto}
.pp .pm.sg .sgh{grid-column:1/-1;background:#f0f0f0;color:#222;font-weight:700;padding:4px}
.pp .pm.sg button{flex-direction:column;justify-content:center;padding:0;height:30px;width:34px}
.pp .pm.sg button span{display:none}
.pp .pm.wa{grid-template-columns:repeat(4,64px);gap:3px;padding:6px;min-width:0}
.pp .pm.wa button{padding:6px 0;justify-content:center;font-size:30px;line-height:1.1;font-weight:700;height:50px}
.pp .pm.wa button span{display:none}
.pp .tbg{padding:6px}
.pp .tbg .gr{display:grid;grid-template-columns:repeat(10,18px);gap:2px}
.pp .tbg .gr i{width:18px;height:18px;border:1px solid #aaa;background:#fff;display:block}
.pp .tbg .gr i.on{background:#fbe3da;border-color:var(--acc)}
.pp .tbg .lb{margin:4px 0;text-align:center;color:#555;min-height:16px}
.pp .tbg hr{border:0;border-top:1px solid #ddd;margin:4px 0}
.pp .tbg button{display:block;width:100%;text-align:left;background:none;border:0;padding:4px 6px;cursor:pointer}
.pp .tbg button:hover{background:#fbe3da}
.pp .dlgbg{position:absolute;inset:0;z-index:70;background:rgba(0,0,0,.25);display:grid;place-items:center}
.pp .dlg{background:#fff;border:1px solid #888;box-shadow:0 6px 24px rgba(0,0,0,.35);padding:14px 16px;min-width:300px;max-width:min(520px,calc(100% - 24px));max-height:calc(100% - 24px);overflow:auto;font-size:13px;user-select:text;-webkit-user-select:text}
.pp .dlg h3{margin:0 0 10px;font-size:15px;font-weight:600;color:var(--acc)}
.pp .dlg label{display:flex;gap:6px;align-items:center;margin:5px 0}
.pp .dlg input[type=text]{height:26px;border:1px solid #aaa;padding:0 6px;flex:1;min-width:0}
.pp .dlg select{height:26px;width:100%}
.pp .dlg .bt{display:flex;gap:6px;justify-content:flex-end;margin-top:12px;flex-wrap:wrap}
.pp .dlg .bt button{height:28px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer;padding:0 12px}
.pp .dlg .bt button.pri{background:var(--acc);border-color:var(--acc);color:#fff}
.pp .dlg .sy{display:grid;grid-template-columns:repeat(10,1fr);gap:2px;margin-top:8px}
.pp .dlg .sy button{height:32px;font-size:18px;border:1px solid #ddd;background:#fff;cursor:pointer;padding:0}
.pp .dlg .sy button:hover{background:#fbe3da;border-color:var(--acc)}
.pp .dlg .dl{border:1px solid #ccc;max-height:200px;overflow:auto}
.pp .dlg .dl label{margin:0;padding:5px 8px}
.pp .dlg .dl label:hover{background:#fbe3da}
.pp .hlp{margin-left:auto;margin-right:8px;align-self:center;flex:none;width:22px;height:22px;padding:0;border:1.5px solid var(--acc);border-radius:50%;background:none;color:var(--acc);font-weight:700;cursor:pointer}
.pp .qat button.hlp-hp{display:none;flex:none;width:22px;height:22px;margin:0 2px;font-size:13px;border:1.5px solid var(--acc);border-radius:50%;background:none;color:var(--acc)}
@media(max-width:700px){.pp .tabs .hlp{display:none}.pp .qat button.hlp-hp{display:block}}
.pp .dlg .cari{width:100%;box-sizing:border-box;height:32px}.pp .pg-list{max-height:55vh;overflow:auto}
.pp .pg-row{display:flex;gap:10px;align-items:flex-start;padding:6px 0;border-bottom:1px solid #8883;font-size:13px;text-align:left}
.pp .pg-row i{flex:none;width:32px;display:flex;justify-content:center}.pp .pg-row svg{width:24px;height:24px}.pp .pg-row[hidden]{display:none}
.pp .tgal{display:flex;gap:4px;width:600px;overflow-x:auto;scrollbar-width:none;padding:2px}
.pp .tgal::-webkit-scrollbar{display:none}
.pp .vgal{display:flex;gap:4px;padding:2px}
.pp .tt{flex:none;position:relative;width:106px;height:70px;border:1px solid #bbb;background:#fff;padding:0;cursor:pointer;overflow:hidden}
.pp .tt:hover{border-color:var(--acc)}.pp .tt.on{outline:2px solid #e8b5a3;outline-offset:1px;border-color:var(--acc)}
.pp .tb{position:absolute;inset:0;display:block}
.pp .tb>i.d{position:absolute;display:block}
.pp .tb>b{position:absolute;left:10px;top:12px;font-size:24px;font-weight:400;line-height:1}
.pp .tb>.sws{position:absolute;left:8px;bottom:6px;display:flex;gap:2px}
.pp .tb>.sws i{display:block;width:11px;height:5px}
.pp .tbx{display:block;position:relative;width:88px;height:56px;border:1px solid #bbb}
.pp .pm.thm{grid-template-columns:repeat(4,100px)}
.pp .trg{width:640px}
.pp .trb{flex:none;width:76px;height:66px;border:1px solid transparent;background:none;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:3px;font-size:11px;cursor:pointer;padding:2px;white-space:normal;text-align:center}
.pp .trb:hover{background:#fdeee8;border-color:#e8b5a3}.pp .trb.on{background:#f9d3c5;border-color:#e39b83}
.pp .tmw .row{gap:4px}.pp .tmw label{display:flex;align-items:center;gap:4px}.pp .tmw input[type=number]{width:62px}
.pp .trm{color:var(--acc);font-size:10px;font-style:normal}
.pp .trb:disabled{opacity:.45;filter:grayscale(1);pointer-events:none}
.pp .apane{width:230px;flex:none;border-left:1px solid #ddd;background:#fafafa;display:flex;flex-direction:column;font-size:12px}
.pp .apane .ah{display:flex;justify-content:space-between;align-items:center;padding:6px 8px;border-bottom:1px solid #ddd;font-weight:600}
.pp .apane .ah button{height:24px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer;padding:0 8px}
.pp .apane .apl{flex:1;overflow:auto}
.pp .apane .ai{display:flex;gap:6px;align-items:center;padding:5px 8px;cursor:pointer;border-bottom:1px solid #eee}
.pp .apane .ai.on{background:#f9d3c5}.pp .apane .ai i{font-style:normal;color:#555;width:14px}
.pp .apane .ai b{font-weight:400;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;flex:1}
.pp .apane .ai em{color:#3d7a3d}.pp .apane .am{padding:10px;color:#888}
.pp .anb{display:none;position:absolute;min-width:22px;height:20px;padding:0 4px;border:1px solid #888;background:#fff;color:#444;font-size:12px;line-height:18px;text-align:center;z-index:6;pointer-events:none;transform:scale(var(--inv));transform-origin:0 0}
.pp.ant .anb,.pp.apo .anb{display:block}
.pp .th.hid .tv,.pp .th2.hid .tv{opacity:.4}
.pp .th.hid .n,.pp .th2.hid .n{text-decoration:line-through}
.pp .show{display:grid;place-items:center}
.pp .show.win{inset:6vh 8vw;border:1px solid #777;box-shadow:0 8px 40px rgba(0,0,0,.6)}
.pp .showbk{position:fixed;inset:0;z-index:99;background:rgba(0,0,0,.5)}
.pp .shh{display:grid;place-items:center;width:100%;height:100%;min-width:0;min-height:0;overflow:hidden}
.pp .show.pv{grid-template-columns:minmax(0,1fr) 300px;place-items:stretch}
.pp .pvs{background:#1f1f1f;color:#eee;padding:10px;display:flex;flex-direction:column;gap:8px;min-height:0;overflow:hidden;font-size:13px}
.pp .pvn{position:relative;width:100%;aspect-ratio:16/9;background:#fff;overflow:hidden;flex:none;display:grid;place-items:center;color:#555}
.pp .pvx{flex:1;min-height:0;overflow:auto;background:#2b2b2b;padding:8px;font-size:15px;line-height:1.35;user-select:text;-webkit-user-select:text}
.pp .pvi{display:flex;justify-content:space-between;gap:8px;flex:none}
.pp .shtb,.pp .shrec{position:absolute;display:flex;gap:2px;align-items:center;background:rgba(30,30,30,.85);color:#fff;padding:3px 6px;border-radius:4px;z-index:3;font-size:14px}
.pp .shtb{left:10px;bottom:10px;opacity:0;pointer-events:none;transition:opacity .2s}
.pp .show.mv .shtb{opacity:1;pointer-events:auto}
.pp .shrec{top:10px;left:50%;transform:translateX(-50%);gap:8px}
.pp .shtb button,.pp .shrec button{background:none;border:0;color:#fff;font-size:15px;min-width:28px;height:26px;cursor:pointer;border-radius:3px}
.pp .show.nat .shtb button,.pp .show.nat .shrec button{min-width:40px;height:40px;font-size:18px}
.pp .shtb button:hover,.pp .shrec button:hover,.pp .shtb button.on{background:rgba(255,255,255,.25)}
.pp .shrec .rt,.pp .shrec .rtt{font-variant-numeric:tabular-nums;min-width:38px;text-align:center}
.pp .shrec .rtt{color:#bbb}
.pp .rdot{color:#e33;animation:pprd 1s infinite}
@keyframes pprd{50%{opacity:.2}}
.pp .shink{position:absolute;pointer-events:none;z-index:2}
.pp .show.tpen .shink{pointer-events:auto;cursor:crosshair}
.pp .shlz{position:absolute;width:20px;height:20px;margin:-10px 0 0 -10px;border-radius:50%;background:radial-gradient(#f00 25%,rgba(255,0,0,.4) 55%,transparent 70%);pointer-events:none;display:none;z-index:4}
.pp .show.tlaser .shlz{display:block}
.pp .show.tlaser,.pp .show:not(.mv):not(.tpen){cursor:none}
.pp .shcv{position:absolute;inset:0;z-index:5}
.pp .dlg fieldset{border:1px solid #ccc;margin:6px 0;padding:2px 10px 4px}
.pp .dlg legend{padding:0 4px;color:#666}
.pp .dlg input[type=number]{width:60px;height:24px;border:1px solid #aaa}
.pp .dlg select[multiple]{height:150px}
.pp .dlg .cs2{display:grid;grid-template-columns:1fr auto 1fr;gap:8px;align-items:center;margin:8px 0}
.pp .dlg .cs2 .cb{display:flex;flex-direction:column;gap:4px}
.pp .dlg .cs2 button{height:26px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer;padding:0 8px}
.pp .shsel{height:22px;width:150px}
.pp .gn{position:relative}
.pp .gn .gl{position:absolute;right:-2px;bottom:0;width:14px;height:14px;line-height:10px;font-size:11px;border:0;background:none;color:#666;cursor:pointer;padding:0}
.pp .gn .gl:hover{color:#b7472a}
.pp .b.big svg{display:block}
.pp .vview{flex:1;overflow:auto;background:#f2f2f2;padding:14px 24px}
.pp .vview[hidden]{display:none}
.pp .olr{display:flex;gap:12px;background:#fff;border:1px solid #ddd;margin:0 auto 10px;max-width:900px;padding:8px 12px}
.pp .oln{width:28px;color:#b7472a;font-weight:600;cursor:pointer;padding-top:4px;flex:none}
.pp .olc{flex:1;min-width:0}
.pp .olt{font-size:18px;font-weight:600;outline:none;padding:3px 4px}
.pp .olt.dim{color:#aaa;font-weight:400}
.pp .olb{font-size:14px;outline:none;padding:3px 4px 3px 22px;white-space:pre-wrap}
.pp .olt:empty::before,.pp .olb:empty::before{content:attr(data-ph);color:#aaa}
.pp .olt:focus,.pp .olb:focus{background:#fdf6f2}
.pp .npg{display:flex;flex-direction:column;align-items:center;gap:8px;background:#fff;border:1px solid #ddd;margin:0 auto 14px;max-width:720px;padding:14px}
.pp .npn{align-self:flex-start;color:#888;font-size:12px}
.pp .npth{pointer-events:none;display:flex}.pp .npth .n{display:none}
.pp .npx{align-self:stretch;min-height:90px;border-top:1px solid #ddd;padding:8px;font-size:13px;outline:none;user-select:text;-webkit-user-select:text}
.pp .npx:empty::before{content:attr(data-ph);color:#999}
.pp .olt,.pp .olb{user-select:text;-webkit-user-select:text}
.pp .rl{position:absolute;background:#fff;border:1px solid #bbb;overflow:hidden;pointer-events:none;z-index:7}
.pp .rlh{left:0;top:-20px;height:18px}.pp .rlv{left:-20px;top:0;width:18px}
.pp .gridov{position:absolute;inset:0;pointer-events:none;z-index:4;background-image:linear-gradient(to right,rgba(0,0,0,.2) 1px,transparent 1px),linear-gradient(to bottom,rgba(0,0,0,.2) 1px,transparent 1px)}
.pp .gd{position:absolute;z-index:8}
.pp .gd::after{content:'';position:absolute;border:0 dashed #d24726}
.pp .gx{top:0;bottom:0;width:9px;cursor:ew-resize}.pp .gx::after{left:4px;top:0;bottom:0;border-left-width:1px}
.pp .gy{left:0;right:0;height:9px;cursor:ns-resize}.pp .gy::after{top:4px;left:0;right:0;border-top-width:1px}
.pp.vw-gray .stg,.pp.vw-gray .thumbs .tv,.pp.vw-gray .sorter .tv,.pp.vw-gray .vview .tv{filter:grayscale(1)}
.pp.vw-bw .stg,.pp.vw-bw .thumbs .tv,.pp.vw-bw .sorter .tv,.pp.vw-bw .vview .tv{filter:grayscale(1) contrast(20)}
.pp .main{position:relative}
.pp .cpane{width:250px;flex:none;border-left:1px solid #ddd;background:#fafafa;display:flex;flex-direction:column;font-size:12px}
.pp .cpane[hidden]{display:none}
.pp .cpane .ah{display:flex;justify-content:space-between;align-items:center;padding:6px 8px;border-bottom:1px solid #ddd;font-weight:600}
.pp .cpane .ah button{height:24px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer;padding:0 8px}
.pp .cpl{flex:1;overflow:auto}
.pp .cpl .am{padding:10px;color:#777}
.pp .cpl .ci,.pp .cpl .ri{padding:7px 9px;border-bottom:1px solid #eee;cursor:pointer}
.pp .cpl .ci.on,.pp .cpl .ri.on{background:#fdeee8;box-shadow:inset 3px 0 #b7472a}
.pp .cpl .cmeta{display:flex;justify-content:space-between;gap:6px}
.pp .cpl .cmeta span,.pp .cpl small{color:#888}
.pp .cpl .ri del{color:#b22222}.pp .cpl .ri ins{color:#2e7d32;text-decoration:none}
.pp .cpl .rb{display:flex;gap:6px;margin-top:5px}
.pp .cpl .rb button{height:22px;border:1px solid #aaa;background:#f3f3f3;cursor:pointer;padding:0 8px}
.pp .cm.on{background:#ff9f1c;outline:calc(2px*var(--inv)) solid #b35f00}
.pp.hidecm .stg .cm{display:none}
.pp .stg .ob.rvch{outline:calc(2px*var(--inv)) dashed #e08a00}
.pp .stg .ob.rvhl{outline:calc(3px*var(--inv)) solid #d35400}
.pp .dlg textarea{font:inherit;border:1px solid #aaa;padding:4px;resize:vertical;box-sizing:border-box}
@media (max-width:700px){.pp .cpane{position:absolute;right:0;top:0;bottom:0;z-index:20;width:80%;box-shadow:-2px 0 6px rgba(0,0,0,.2)}}
`;

const FONTS=['Calibri','Calibri Light','Arial','Times New Roman','Cambria','Georgia','Verdana','Courier New','Segoe UI','Tahoma','Trebuchet MS'];
const SIZES=[8,9,10,11,12,14,16,18,20,24,28,32,36,40,44,48,54,60,72,96];
const TABS=[['home','BERANDA'],['insert','SISIPKAN'],['design','DESAIN'],['trans','TRANSISI'],['anim','ANIMASI'],['show','SLIDE SHOW'],['review','TINJAU'],['view','TAMPILAN']];
const LAY=[['title','Slide Judul'],['content','Judul dan Konten'],['section','Header Bagian'],['two','Dua Konten'],['tonly','Hanya Judul'],['blank','Kosong']];
const LI={title:[[6,4,24,7],[10,13,16,4]],content:[[3,2,30,4],[3,8,30,11]],section:[[4,6,28,6],[4,14,28,3]],two:[[3,2,30,4],[3,8,14,11],[19,8,14,11]],tonly:[[3,2,30,5]],blank:[]};
const SHAPES=[['tb','Kotak Teks'],['line','Garis'],['arrow','Garis Panah'],['rect','Persegi Panjang'],['round','Persegi Panjang Sudut Bulat'],['oval','Elips'],
 ['tri','Segitiga'],['rtri','Segitiga Siku-siku'],['diamond','Belah Ketupat'],['pent','Segi Lima'],['hex','Segi Enam'],['star','Bintang'],
 ['rarrow','Panah Kanan'],['larrow','Panah Kiri'],['uarrow','Panah Atas'],['darrow','Panah Bawah'],['chevron','Chevron'],['plus','Tanda Tambah']];
const PTS={tri:[[.5,0],[1,1],[0,1]],rtri:[[0,0],[1,1],[0,1]],diamond:[[.5,0],[1,.5],[.5,1],[0,.5]],pent:[[.5,0],[1,.38],[.81,1],[.19,1],[0,.38]],
 hex:[[.25,0],[.75,0],[1,.5],[.75,1],[.25,1],[0,.5]],
 rarrow:[[0,.25],[.6,.25],[.6,0],[1,.5],[.6,1],[.6,.75],[0,.75]],larrow:[[1,.25],[.4,.25],[.4,0],[0,.5],[.4,1],[.4,.75],[1,.75]],
 uarrow:[[.25,1],[.25,.4],[0,.4],[.5,0],[1,.4],[.75,.4],[.75,1]],darrow:[[.25,0],[.75,0],[.75,.6],[1,.6],[.5,1],[0,.6],[.25,.6]],
 chevron:[[0,0],[.7,0],[1,.5],[.7,1],[0,1],[.3,.5]],plus:[[.35,0],[.65,0],[.65,.35],[1,.35],[1,.65],[.65,.65],[.65,1],[.35,1],[.35,.65],[0,.65],[0,.35],[.35,.35]]};
PTS.star=Array.from({length:10},(_,i)=>{const a=-Math.PI/2+i*Math.PI/5,r=i%2?.19:.5;return[.5+r*Math.cos(a),.5+r*Math.sin(a)];});
/* preset OOXML yang sudah punya id bawaan PowerPoint */
const PPT_ID={rect:'rect',roundRect:'round',ellipse:'oval',triangle:'tri',rtTriangle:'rtri',diamond:'diamond',pentagon:'pent',hexagon:'hex',star5:'star',rightArrow:'rarrow',leftArrow:'larrow',upArrow:'uarrow',downArrow:'darrow',chevron:'chevron',plus:'plus'};
const QS=[['Isi Biru',{fill:'#5b9bd5',stroke:'#41719c',sw:1,color:'#fff'}],['Isi Oranye',{fill:'#ed7d31',stroke:'#ae5a21',sw:1,color:'#fff'}],['Isi Abu-abu',{fill:'#a5a5a5',stroke:'#787878',sw:1,color:'#fff'}],['Isi Emas',{fill:'#ffc000',stroke:'#bc8c00',sw:1,color:'#000'}],
 ['Isi Hijau',{fill:'#70ad47',stroke:'#507e32',sw:1,color:'#fff'}],['Garis Biru',{fill:'',stroke:'#5b9bd5',sw:2.25,color:'#41719c'}],['Garis Gelap',{fill:'',stroke:'#262626',sw:2.25,color:'#262626'}],['Isi Gelap',{fill:'#262626',stroke:'#000',sw:1,color:'#fff'}]];
const STATE=['bold','italic','underline','strikeThrough','insertUnorderedList','insertOrderedList','justifyLeft','justifyCenter','justifyRight','justifyFull'];
const CMDS=new Set(['bold','italic','underline','strikeThrough','insertUnorderedList','insertOrderedList','indent','outdent','justifyLeft','justifyCenter','justifyRight','justifyFull','removeFormat']);
const AN={t:'flex-start',m:'center',b:'flex-end'};
const VERT={v90:'writing-mode:vertical-rl;height:100%;width:auto;',v270:'writing-mode:vertical-rl;transform:rotate(180deg);height:100%;width:auto;',st:'writing-mode:vertical-rl;text-orientation:upright;height:100%;width:auto;'};

const esc=t=>String(t).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
/* ===== Ikon SVG gaya Excel 2013 (garis abu-abu + aksen oranye PowerPoint) ===== */
const PXA='#d24726',PXAL='#f8d5c8',PXB='#2f5496',PXBL='#bcd0ec',PXO='#ed7d31',PXY='#ffc000',PXG='#2b8a3e',PXGL='#c6e0b4',PXR='#c0392b';
const PXS=b=>'<svg class="xi" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round">'+b+'</svg>';
const PXT=(x,y,fs,t,f,o)=>'<text x="'+x+'" y="'+y+'" font-size="'+fs+'" text-anchor="middle" fill="'+(f||'currentColor')+'" stroke="none" font-family="'+(o&&o.ff||'Arial,sans-serif')+'"'+(o&&o.i?' font-style="italic"':'')+(o&&o.n?'':' font-weight="700"')+'>'+t+'</text>';
const PXC=(c,b)=>'<g stroke="'+c+'">'+b+'</g>';
const PXGRID=(x,y,w,h,c,r,hf)=>{let s='<rect x="'+x+'" y="'+y+'" width="'+w+'" height="'+h+'" fill="#fff"/>';if(hf)s+='<rect x="'+x+'" y="'+y+'" width="'+w+'" height="'+(h/r)+'" fill="'+hf+'" stroke="none"/>';
  for(let i=1;i<r;i++)s+='<path d="M'+x+' '+(y+h*i/r)+'h'+w+'"/>';for(let i=1;i<c;i++)s+='<path d="M'+(x+w*i/c)+' '+y+'v'+h+'"/>';return s+'<rect x="'+x+'" y="'+y+'" width="'+w+'" height="'+h+'"/>';};
const PXMAG='<circle cx="10" cy="10" r="5.8"/><path d="M14.5 14.5l6 6" stroke-width="2.2"/>';
const PXGLOBE=PXC(PXB,'<circle cx="12" cy="12" r="8.5" fill="#fff"/><path d="M3.5 12h17M12 3.5c-3.2 3.2-3.2 13.8 0 17M12 3.5c3.2 3.2 3.2 13.8 0 17"/>');
const PXBUB=a=>'<path d="M4 4.5h16v11H11l-4.5 4v-4H4z" fill="#fff2cc" stroke="#bf9000"/>'+(a||'');
const PXCHART=b=>PXS('<path d="M3.5 3.5v17h17"/><rect x="6.5" y="12" width="3" height="8" fill="#4472c4" stroke="none"/><rect x="11" y="7" width="3" height="13" fill="#ed7d31" stroke="none"/><rect x="15.5" y="10" width="3" height="10" fill="#4472c4" stroke="none"/>'+(b||''));
const PXSTAR='<path d="M18 13.5l1.3 2.7 3 .4-2.2 2.1.5 3-2.6-1.4-2.6 1.4.5-3-2.2-2.1 3-.4z" fill="#ffc000" stroke="#a67c00" stroke-width=".8"/>';
const PXSTAGE='<rect x="3.5" y="3.5" width="17" height="12" fill="#fff"/><path d="M12 15.5v3M12 18.5l-3.5 3M12 18.5l3.5 3"/>';
const PXLOCK='<rect x="6" y="11" width="12" height="9" rx="1" fill="#ffd966" stroke="#8a6d00"/><path d="M8.5 11V8a3.5 3.5 0 0 1 7 0v3" stroke="#8a6d00"/>';
const PX={
 /* --- Beranda --- */
 paste:PXS('<rect x="4.5" y="5" width="11" height="14.5" rx="1.2"/><rect x="7.5" y="3" width="5" height="3.6" rx=".8" fill="#fff"/>'+PXC(PXA,'<rect x="10.5" y="10" width="10" height="8" fill="#fff"/><path d="M10.5 12.6h10"/>')),
 pastet:PXS('<rect x="4.5" y="5" width="11" height="14.5" rx="1.2"/><rect x="7.5" y="3" width="5" height="3.6" rx=".8" fill="#fff"/>'+PXT(16.5,20,10,'A',PXA)),
 cut:PXS('<circle cx="7" cy="17.5" r="2.6"/><circle cx="17" cy="17.5" r="2.6"/><path d="M8.7 15.4L16 3.5M15.3 15.4L8 3.5"/>'),
 copy:PXS('<rect x="8.5" y="8.5" width="11.5" height="12" rx="1" fill="#fff"/><path d="M15.5 8.5v-4a1 1 0 0 0-1-1h-9.5a1 1 0 0 0-1 1v11a1 1 0 0 0 1 1h3.5"/>'),
 painter:PXS('<rect x="4" y="3.5" width="12" height="5" rx="1" fill="#ffd966" stroke="#8a6d00"/><path d="M16 6h3.2v5.5H11V14"/><rect x="9" y="14" width="4" height="7" rx="1.2" fill="#fff"/>'),
 newslide:PXS('<rect x="3.5" y="4.5" width="14" height="11" fill="#fff"/><path d="M6 8h9M6 11h6" stroke="#9a9a9a"/><circle cx="17.5" cy="17.5" r="4.2" fill="'+PXA+'" stroke="'+PXA+'"/><path d="M17.5 15.4v4.2M15.4 17.5h4.2" stroke="#fff"/>'),
 layout:PXS('<rect x="3.5" y="4" width="17" height="16" fill="#fff"/><rect x="6" y="6.5" width="12" height="3" fill="'+PXAL+'" stroke="'+PXA+'"/><rect x="6" y="11.5" width="5" height="6"/><rect x="13" y="11.5" width="5" height="6"/>'),
 reset:PXS('<rect x="3.5" y="5" width="13" height="10" fill="#fff"/><path d="M6 8h8M6 11h5" stroke="#9a9a9a"/>'+PXC(PXA,'<path d="M21 15.5a4.8 4.8 0 1 1-1.5-3.5"/><path d="M21 9.5v3h-3"/>')),
 section:PXS('<rect x="3.5" y="4" width="8" height="3.6" fill="'+PXAL+'" stroke="'+PXA+'"/><rect x="3.5" y="10" width="17" height="4"/><rect x="3.5" y="16.5" width="17" height="4"/>'),
 grow:PXS('<path d="M3 19L8.5 5l5.5 14M5 14.5h7"/><path d="M18 11V4M15.2 6.8L18 4l2.8 2.8" stroke="'+PXA+'"/>'),
 shrink:PXS('<path d="M3 19L8 7l5 12M4.8 15h6.4"/><path d="M18 4v7M15.2 8.2L18 11l2.8-2.8" stroke="'+PXA+'"/>'),
 rmfmt:PXS('<path d="M2.5 16L6 6.5 9.5 16M3.7 12.8h4.6"/><path d="M13.5 20.5h7M14 20.5l-3.5-3.5a1.4 1.4 0 0 1 0-2l5.5-5.5a1.4 1.4 0 0 1 2 0l3 3a1.4 1.4 0 0 1 0 2l-5.2 5.3" stroke="#c0455e" fill="#f9d3da"/>'),
 bold:PXS(PXT(12,18,18,'B')),
 italic:PXS(PXT(12,18,18,'I',null,{i:1,ff:'Georgia,serif',n:1})),
 underline:PXS(PXT(12,16.5,16,'U')+'<path d="M6 21h12"/>'),
 shadow:PXS(PXT(12.5,18.5,17,'S','#bdbdbd')+PXT(11,17,17,'S')),
 strike:PXS(PXT(12,16.5,14,'abc',null,{n:1})+'<path d="M3 12.5h18" stroke="'+PXA+'"/>'),
 bullets:PXS('<circle cx="5" cy="7" r="1.5" fill="'+PXA+'" stroke="none"/><circle cx="5" cy="12" r="1.5" fill="'+PXA+'" stroke="none"/><circle cx="5" cy="17" r="1.5" fill="'+PXA+'" stroke="none"/><path d="M9.5 7h11M9.5 12h11M9.5 17h11"/>'),
 numbered:PXS(PXT(5,9,7.5,'1',PXA)+PXT(5,14,7.5,'2',PXA)+PXT(5,19,7.5,'3',PXA)+'<path d="M9.5 7h11M9.5 12h11M9.5 17h11"/>'),
 outd:PXS('<path d="M4 4.5h16M11 9.5h9M11 14.5h9M4 19.5h16"/><path d="M8 9.2L4.2 12 8 14.8z" fill="'+PXA+'" stroke="'+PXA+'"/>'),
 ind:PXS('<path d="M4 4.5h16M11 9.5h9M11 14.5h9M4 19.5h16"/><path d="M4 9.2L7.8 12 4 14.8z" fill="'+PXA+'" stroke="'+PXA+'"/>'),
 smart:PXS('<rect x="9" y="3.5" width="6" height="5" fill="#dbe6f6" stroke="'+PXB+'"/><rect x="3.5" y="15.5" width="6" height="5" fill="#dbe6f6" stroke="'+PXB+'"/><rect x="14.5" y="15.5" width="6" height="5" fill="#dbe6f6" stroke="'+PXB+'"/><path d="M12 8.5v3.5M6.5 15.5V12h11v3.5"/>'),
 arrange:PXS('<rect x="3.5" y="9.5" width="11" height="11" fill="#fff"/><rect x="9.5" y="3.5" width="11" height="11" fill="'+PXAL+'" stroke="'+PXA+'"/>'),
 qstyle:PXS('<rect x="3.5" y="3.5" width="13" height="12" fill="'+PXAL+'" stroke="'+PXA+'"/><path d="M12 18l6.5-6.5 3 3L15 21z" fill="#ffd966" stroke="#8a6d00"/>'),
 fill:PXS('<path d="M4.5 12.5L11 6l6.5 6.5-5.5 5.5a1.4 1.4 0 0 1-2 0z" fill="#fff"/><path d="M11 6L9.2 4.2"/><path d="M19.5 14c1 1.5 1.6 2.4 1.6 3.2a1.6 1.6 0 0 1-3.2 0c0-.8.6-1.7 1.6-3.2z" fill="'+PXA+'" stroke="'+PXA+'" stroke-width=".8"/>'),
 nofill:PXS('<rect x="4.5" y="4.5" width="15" height="15" fill="#fff"/><path d="M4.5 19.5l15-15" stroke="'+PXR+'" stroke-width="1.8"/>'),
 outline:PXS('<path d="M5 19l1-4 10-10 3 3-10 10z" fill="#fff"/><path d="M14 7l3 3"/><path d="M3.5 21.5h9" stroke="'+PXA+'"/>'),
 find:PXS(PXMAG+'<path d="M3.5 4h5" stroke="'+PXA+'"/>'),
 replace:PXS(PXT(7,10,9,'ab')+PXT(17,20,9,'ac')+PXC(PXA,'<path d="M12 6.5h6.5a2 2 0 0 1 2 2V11M18.5 9.5l2 2 2-2"/>')),
 pick:PXS('<path d="M6 3.5v14l3.8-3.4 2.7 6 2.4-1.1-2.7-5.8H17.5z" fill="#fff"/>'),
 /* --- Sisipkan --- */
 table:PXS(PXC(PXB,PXGRID(3.5,4,17,16,3,4,'#9db7dd'))),
 pic:PXS('<rect x="3.5" y="4.5" width="17" height="15" rx="1" fill="#fff"/><circle cx="9" cy="9.5" r="1.8" fill="#f2b01e" stroke="none"/><path d="M3.5 17l5-5 4 4 3-3 5 5" stroke="#2b8a3e"/>'),
 picon:PXS(PXGLOBE+'<rect x="12" y="13" width="9" height="7" fill="#fff"/><path d="M12.5 19l2.5-3 2 2 1.5-1.5 2 2.5" stroke="#2b8a3e"/>'),
 shot:PXS('<rect x="3.5" y="5" width="17" height="11" rx="1" fill="#fff"/><path d="M8 20h8M12 16v4"/><rect x="7" y="8" width="7" height="5" stroke-dasharray="1.6 1.4" stroke="'+PXA+'"/>'),
 album:PXS('<rect x="3.5" y="9" width="12" height="11" fill="#fff"/><rect x="8.5" y="4" width="12" height="11" fill="#fff"/><circle cx="12.5" cy="8" r="1.4" fill="#f2b01e" stroke="none"/><path d="M8.5 13.5l3-3 2.5 2.5 2-2 4.5 4.5" stroke="#2b8a3e"/>'),
 shapes:PXS('<circle cx="9" cy="9" r="5" fill="#dbe6f6" stroke="'+PXB+'"/><rect x="11.5" y="11.5" width="8.5" height="8.5" fill="#fbe0cc" stroke="'+PXO+'"/>'),
 chart:PXCHART(),
 store:PXS('<path d="M5 8h14l-1 12H6z" fill="#fff"/><path d="M9 8V6.5a3 3 0 0 1 6 0V8"/><path d="M9.5 13h5" stroke="'+PXA+'"/>'),
 link:PXS('<path d="M10 14a3.5 3.5 0 0 0 5 0l3.5-3.5a3.5 3.5 0 0 0-5-5L12 7" stroke="'+PXB+'"/><path d="M14 10a3.5 3.5 0 0 0-5 0L5.5 13.5a3.5 3.5 0 0 0 5 5L12 17" stroke="'+PXB+'"/>'),
 action:PXS('<rect x="3.5" y="4.5" width="13" height="10" fill="#fff"/><path d="M12 11v9l2.4-2.2 2 3.7 1.8-1-2-3.6 3.3-.4z" fill="'+PXA+'" stroke="'+PXA+'" stroke-width=".8"/>'),
 cmnew:PXS(PXBUB(PXC(PXA,'<path d="M12 7v6M9 10h6"/>'))),
 cmdel:PXS(PXBUB('<path d="M9.5 7.5l5 5M14.5 7.5l-5 5" stroke="'+PXR+'" stroke-width="1.8"/>')),
 cmprev:PXS(PXBUB(PXC(PXA,'<path d="M13.5 7.5L10 10l3.5 2.5"/>'))),
 cmnext:PXS(PXBUB(PXC(PXA,'<path d="M10.5 7.5L14 10l-3.5 2.5"/>'))),
 cmshow:PXS(PXBUB()),
 textbox:PXS('<rect x="3.5" y="4.5" width="17" height="15" fill="#fff"/>'+PXT(12,16,12,'A')+'<path d="M3.5 4.5h2M18.5 4.5h2M3.5 19.5h2M18.5 19.5h2" stroke="'+PXA+'" stroke-width="2.2"/>'),
 hdr:PXS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M4.5 8.5h15" stroke="'+PXA+'"/><path d="M8 12.5h8M8 15.5h8"/>'),
 wordart:PXS('<text x="12" y="19" font-size="20" font-weight="700" text-anchor="middle" fill="#bcd0ec" stroke="'+PXB+'" stroke-width=".9" font-family="Georgia,serif" font-style="italic">A</text>'),
 dt:PXS('<rect x="3.5" y="5" width="14" height="14" rx="1.2" fill="#fff"/><path d="M3.5 9h14M7.5 3.5v3M13.5 3.5v3"/><circle cx="17" cy="17" r="4.5" fill="#fff"/><path d="M17 14.5V17l1.8 1.2"/>'),
 slnum:PXS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/>'+PXT(12,16,11,'#',PXA)),
 obj:PXS('<rect x="4" y="5" width="16" height="14" fill="#fff"/><rect x="7" y="8" width="6" height="5" fill="#bcd0ec" stroke="'+PXB+'"/><circle cx="16" cy="14.5" r="2.5" fill="#fbe0cc" stroke="'+PXO+'"/>'),
 eq:PXS(PXT(12,18,19,'π')),
 sym:PXS(PXT(12,18,19,'Ω')),
 video:PXS('<rect x="3.5" y="5.5" width="17" height="13" fill="#fff"/><path d="M6.5 5.5v13M17.5 5.5v13" stroke-dasharray="1.6 1.6"/><path d="M10 9.2l4.5 2.8-4.5 2.8z" fill="'+PXA+'" stroke="'+PXA+'"/>'),
 audio:PXS('<path d="M4 9.5h3.5L12 6v12l-4.5-3.5H4z" fill="#fff"/><path d="M15 9a4 4 0 0 1 0 6M17.5 6.5a7.5 7.5 0 0 1 0 11" stroke="'+PXA+'"/>'),
 mic:PXS('<rect x="9" y="3.5" width="6" height="10" rx="3" fill="#fff"/><path d="M6 11.5a6 6 0 0 0 12 0M12 17.5v3M9 20.5h6" stroke="'+PXA+'"/>'),
 chcol:PXS('<rect x="4" y="11" width="4" height="9" fill="#4472c4" stroke="none"/><rect x="10" y="5" width="4" height="15" fill="#ed7d31" stroke="none"/><rect x="16" y="13" width="4" height="7" fill="#4472c4" stroke="none"/>'),
 chbar:PXS('<rect x="4" y="4" width="10" height="4" fill="#4472c4" stroke="none"/><rect x="4" y="10" width="16" height="4" fill="#ed7d31" stroke="none"/><rect x="4" y="16" width="7" height="4" fill="#4472c4" stroke="none"/>'),
 chline:PXS('<polyline points="3.5,17 8,10 13,13 20.5,5" stroke="#4472c4" stroke-width="2"/><polyline points="3.5,20 8,16 13,18 20.5,12" stroke="#ed7d31" stroke-width="2"/>'),
 chpie:PXS('<circle cx="12" cy="12" r="8.5" fill="#ed7d31" stroke="none"/><path d="M12 12V3.5A8.5 8.5 0 0 1 20.5 12z" fill="#4472c4" stroke="none"/>'),
 ink:PXS('<path d="M5 19l1-4 10-10 3 3-10 10z" fill="#fff"/><path d="M14 7l3 3"/>'),
 globe:PXS(PXGLOBE),
 /* --- Animasi / Transisi / Desain --- */
 left:PXS('<path d="M14.5 6l-6 6 6 6"/>'),
 right:PXS('<path d="M9.5 6l6 6-6 6"/>'),
 gear:PXS('<circle cx="12" cy="12" r="3" fill="#fff"/><circle cx="12" cy="12" r="6.3" fill="none"/><path d="M12 3.5v2.7M12 17.8v2.7M3.5 12h2.7M17.8 12h2.7M6 6l1.9 1.9M16.1 16.1L18 18M6 18l1.9-1.9M16.1 7.9L18 6" stroke-width="2"/>'),
 aadd:PXS('<path d="M10 3l1.8 5.2L17 10l-5.2 1.8L10 17l-1.8-5.2L3 10l5.2-1.8z" fill="'+PXGL+'" stroke="'+PXG+'"/><path d="M18 14v7M14.5 17.5h7" stroke="'+PXA+'"/>'),
 anpane:PXS('<rect x="4" y="4" width="16" height="16" fill="#fff"/><path d="M10 8.5h7M10 12h7M10 15.5h7"/><circle cx="7" cy="8.5" r="1" fill="'+PXG+'" stroke="none"/><circle cx="7" cy="12" r="1" fill="'+PXG+'" stroke="none"/><circle cx="7" cy="15.5" r="1" fill="'+PXG+'" stroke="none"/>'),
 anpaint:PXS('<rect x="3.5" y="3.5" width="11" height="4.5" rx="1" fill="#ffd966" stroke="#8a6d00"/><path d="M14.5 5.8h2.7v4.7H10V13"/><rect x="8" y="13" width="3.6" height="6.5" rx="1.2" fill="#fff"/><path d="M19 12.5l1 2.1 2.3.3-1.7 1.6.4 2.3-2-1.1-2 1.1.4-2.3-1.7-1.6 2.3-.3z" fill="'+PXGL+'" stroke="'+PXG+'" stroke-width=".7"/>'),
 up:PXS('<path d="M12 19V6M7 11l5-5 5 5" stroke="'+PXG+'"/>'),
 down:PXS('<path d="M12 5v13M7 13l5 5 5-5" stroke="'+PXG+'"/>'),
 trprev:PXS('<rect x="3.5" y="4.5" width="17" height="12" fill="#fff"/><path d="M10 7.5l5 3-5 3z" fill="'+PXA+'" stroke="'+PXA+'"/><path d="M8 20h8"/>'),
 applyall:PXS('<rect x="3.5" y="9.5" width="11" height="9" fill="#fff"/><rect x="9.5" y="4.5" width="11" height="9" fill="'+PXAL+'" stroke="'+PXA+'"/><path d="M12 9.5l2 2 3.5-3.5" stroke="'+PXG+'"/>'),
 bgfmt:PXS('<rect x="3.5" y="4" width="17" height="12" fill="#fff"/><path d="M3.5 12l4.5-4 4 3.5 3-2.5 5.5 4" stroke="#9db7dd"/><path d="M14.5 17l3-3 3 3-3 3.2z" fill="#ffd966" stroke="#8a6d00"/><path d="M20.5 20.5l.1.1" stroke="'+PXA+'" stroke-width="2.2"/>'),
 /* --- Slide Show --- */
 ss_start:PXS(PXSTAGE+'<circle cx="17" cy="16.5" r="5" fill="'+PXG+'" stroke="'+PXG+'"/><path d="M15.4 14l4 2.5-4 2.5z" fill="#fff" stroke="none"/>'),
 ss_cur:PXS(PXSTAGE+'<circle cx="12" cy="9.5" r="3.4" fill="'+PXO+'" stroke="none"/><path d="M12 9.5V6.1a3.4 3.4 0 0 1 3.4 3.4z" fill="'+PXB+'" stroke="none"/>'),
 ss_online:PXS(PXSTAGE+'<circle cx="17" cy="16.5" r="5" fill="#3b8be0" stroke="#1f5fa8"/><path d="M12 16.5h10M17 11.5v10M14.7 12.8q2.3 3.7 0 7.4M19.3 12.8q-2.3 3.7 0 7.4" stroke="#fff" stroke-width=".8"/>'),
 ss_cust:PXS(PXSTAGE+'<rect x="13" y="12" width="8" height="9.5" fill="#fff" stroke="'+PXB+'"/><path d="M14.8 15h4.4M14.8 17.3h4.4M14.8 19.6h4.4" stroke="'+PXB+'"/>'),
 ss_setup:PXS('<rect x="4.5" y="3" width="12" height="16" fill="#fff"/><path d="M7 7h7M7 10h7M7 13h4" stroke="#9a9a9a"/><circle cx="16.5" cy="16.5" r="4.3" fill="#e8e8e8"/><circle cx="16.5" cy="16.5" r="1.6" fill="#fff"/><path d="M16.5 10.8v1.6M16.5 20.6v1.6M10.8 16.5h1.6M20.6 16.5h1.6" stroke-width="1.8"/>'),
 ss_hide:PXS('<rect x="3.5" y="5" width="17" height="12" fill="#fff"/><circle cx="12" cy="11" r="3.2" fill="'+PXO+'" stroke="none"/><path d="M12 11V7.8a3.2 3.2 0 0 1 3.2 3.2z" fill="'+PXB+'" stroke="none"/><path d="M3 20.5L21 2.5" stroke="#444" stroke-width="1.8"/>'),
 ss_reh:PXS('<rect x="3.5" y="4" width="14" height="11" fill="#fff"/><path d="M3.5 7.5h14"/><circle cx="16.5" cy="16.5" r="5" fill="#fff" stroke="#44546a"/><path d="M16.5 13.5v3l2.2 1.4" stroke="#44546a"/>'),
 ss_rec:PXS('<rect x="3.5" y="4" width="14" height="11" fill="#fff"/><path d="M3.5 7.5h14"/><circle cx="9" cy="13" r="4.2" fill="#e53935" stroke="#a31515"/><circle cx="17" cy="16.5" r="4.5" fill="#fff" stroke="#44546a"/><path d="M17 13.8v2.9l2 1.2" stroke="#44546a"/>'),
 rec:PXS('<circle cx="12" cy="12" r="6.5" fill="#e53935" stroke="#a31515"/>'),
 stop:PXS('<rect x="6" y="6" width="12" height="12" fill="#fff" stroke="#444"/>'),
 play:PXS('<path d="M8 5.5l11 6.5-11 6.5z" fill="'+PXA+'" stroke="'+PXA+'"/>'),
 mouse:PXS('<rect x="6.5" y="3.5" width="11" height="17" rx="5.5" fill="#fff"/><path d="M12 3.5v7M6.5 10.5h11"/>'),
 withp:PXS('<circle cx="12" cy="12" r="8" fill="#fff"/><path d="M12 4a8 8 0 0 0 0 16z" fill="'+PXG+'" stroke="none"/>'),
 after:PXS('<circle cx="12" cy="12" r="8.5" fill="#fff"/><path d="M12 7v5l3 2"/>'),
 /* --- Tinjau --- */
 rv_spell:PXS(PXT(9,11,8.5,'ABC')+'<path d="M5.5 16.5l4 4 10-10" stroke="'+PXB+'" stroke-width="2.2"/>'),
 rv_res:PXS('<path d="M4 4.5h8v12H4z" fill="#fff"/><path d="M6.5 8h3M6.5 11h3"/><circle cx="15" cy="14" r="4" fill="#fff"/><path d="M18 17l3 3.5" stroke-width="2"/>'),
 rv_thes:PXS('<path d="M12 6.5C10 5 7 4.5 4 5v13c3-.5 6 0 8 1.5 2-1.5 5-2 8-1.5V5c-3-.5-6 0-8 1.5zM12 6.5v13" fill="#fff"/>'),
 transl:PXS('<rect x="3.5" y="4" width="11" height="11" rx="1" fill="#fff"/><rect x="9.5" y="9" width="11" height="11" rx="1" fill="#fff" stroke="'+PXB+'"/>'+PXT(9,12.5,8,'A')+PXT(15,17.5,7,'文',PXB)),
 rv_lang:PXS('<rect x="3.5" y="4" width="11" height="11" rx="1" fill="#fff"/>'+PXT(9,12.5,9,'A')+'<circle cx="16.5" cy="16" r="5" fill="#fff" stroke="'+PXB+'"/><path d="M11.5 16h10M16.5 11v10M14.5 12.5q2 3.5 0 7M18.5 12.5q-2 3.5 0 7" stroke="'+PXB+'" stroke-width=".8"/>'),
 cmp:PXS('<rect x="3.5" y="4" width="8" height="11" fill="#fff"/><rect x="12.5" y="9" width="8" height="11" fill="#fff"/><path d="M13 6h6M17 4l2 2-2 2" stroke="'+PXA+'"/>'),
 accept:PXS('<circle cx="12" cy="12" r="8.5" fill="#e2f0d9" stroke="'+PXG+'"/><path d="M8 12.3l2.8 2.8 5.4-5.6" stroke="'+PXG+'" stroke-width="2"/>'),
 reject:PXS('<circle cx="12" cy="12" r="8.5" fill="#f9d3da" stroke="'+PXR+'"/><path d="M9 9l6 6M15 9l-6 6" stroke="'+PXR+'" stroke-width="2"/>'),
 endrv:PXS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M8 12.5l3 3 5-6" stroke="'+PXG+'" stroke-width="2"/>'),
 list:PXS('<path d="M4 6.5h16M4 12h16M4 17.5h16"/>'),
 /* --- Tampilan --- */
 v_normal:PXS('<rect x="3.5" y="4" width="17" height="16" fill="#fff"/><path d="M9 4v16"/><rect x="5" y="6.5" width="2.5" height="2" stroke="'+PXA+'"/><rect x="5" y="11" width="2.5" height="2" stroke="'+PXA+'"/><rect x="11" y="6.5" width="7.5" height="5" fill="'+PXAL+'" stroke="'+PXA+'"/><path d="M11 14.5h7.5M11 17h5" stroke="#9a9a9a"/>'),
 v_outline:PXS('<rect x="3.5" y="4" width="17" height="16" fill="#fff"/><path d="M6.5 8h11M6.5 17.5h6" stroke="'+PXA+'"/><path d="M9 11.5h8.5M9 14.5h8.5"/>'),
 v_sorter:PXS('<rect x="3.5" y="4" width="7.5" height="6" fill="#fff"/><rect x="13" y="4" width="7.5" height="6" fill="'+PXAL+'" stroke="'+PXA+'"/><rect x="3.5" y="13" width="7.5" height="6" fill="#fff"/><rect x="13" y="13" width="7.5" height="6" fill="#fff"/>'),
 v_notes:PXS('<rect x="5.5" y="3" width="13" height="18" fill="#fff"/><rect x="8" y="5.5" width="8" height="5.5" fill="'+PXAL+'" stroke="'+PXA+'"/><path d="M8 14h8M8 16.5h8M8 19h5" stroke="#9a9a9a"/>'),
 v_read:PXS('<path d="M3 5.5l9 1.5 9-1.5v13l-9 1.5-9-1.5z" fill="#fff"/><path d="M12 7v13"/><path d="M5.5 9l4.5.8M5.5 12l4.5.8M18.5 9l-4.5.8M18.5 12l-4.5.8" stroke="'+PXA+'"/>'),
 v_sm:PXS('<rect x="3.5" y="4" width="17" height="16" fill="#fff"/><rect x="6" y="6.5" width="12" height="3.5" stroke="'+PXA+'" stroke-dasharray="2 1.4"/><rect x="6" y="12" width="12" height="5.5" stroke="'+PXA+'" stroke-dasharray="2 1.4"/>'),
 v_hm:PXS('<rect x="5.5" y="3" width="13" height="18" fill="#fff"/><rect x="8" y="5.5" width="3.5" height="3.5" stroke="'+PXA+'" stroke-dasharray="1.6 1.2"/><rect x="12.5" y="5.5" width="3.5" height="3.5" stroke="'+PXA+'" stroke-dasharray="1.6 1.2"/><rect x="8" y="11" width="3.5" height="3.5" stroke="'+PXA+'" stroke-dasharray="1.6 1.2"/><rect x="12.5" y="11" width="3.5" height="3.5" stroke="'+PXA+'" stroke-dasharray="1.6 1.2"/><path d="M8 17.5h8" stroke="#9a9a9a"/>'),
 v_nm:PXS('<rect x="5.5" y="3" width="13" height="18" fill="#fff"/><rect x="8" y="5.5" width="8" height="5.5" stroke="'+PXA+'" stroke-dasharray="2 1.4"/><path d="M8 14h8M8 16.5h8M8 19h5" stroke="'+PXA+'" stroke-dasharray="2 1.4"/>'),
 v_notesb:PXS('<rect x="3.5" y="4" width="17" height="16" fill="#fff"/><rect x="5.5" y="6" width="13" height="7"/><rect x="5.5" y="15" width="13" height="3.5" fill="'+PXBL+'" stroke="'+PXB+'"/>'),
 zoom:PXS(PXMAG+'<path d="M7.3 10h5.4M10 7.3v5.4" stroke="'+PXA+'"/>'),
 fit:PXS('<rect x="3.5" y="5" width="17" height="14" fill="#fff"/><path d="M7 9.5V8h1.5M17 9.5V8h-1.5M7 14.5V16h1.5M17 14.5V16h-1.5" stroke="'+PXA+'" stroke-width="1.6"/>'),
 neww:PXS('<rect x="3.5" y="5" width="12" height="10" fill="#fff"/><rect x="8.5" y="9" width="12" height="10" fill="#fff"/><path d="M8.5 12h12" stroke="'+PXA+'"/>'),
 arrwin:PXS(PXGRID(3.5,3.5,17,17,2,2)+'<path d="M3.5 7.5h8.5M12 3.5v4M12 11.5h8.5" stroke="'+PXA+'"/>'),
 cascade:PXS('<rect x="3.5" y="3.5" width="12" height="9" fill="#fff"/><rect x="6.5" y="7.5" width="12" height="9" fill="#fff"/><rect x="9" y="11.5" width="11.5" height="9" fill="#fff" stroke="'+PXA+'"/>'),
 split:PXS('<rect x="3.5" y="4" width="17" height="16" fill="#fff"/><path d="M12 4v16M3.5 12h17" stroke="'+PXA+'"/>'),
 sw:PXS('<rect x="3.5" y="5" width="12" height="10" fill="#fff"/><rect x="8.5" y="9" width="12" height="10" fill="#fff"/><path d="M11 14h7M16 12l2 2-2 2" stroke="'+PXA+'"/>'),
 macro:PXS('<rect x="4.5" y="3" width="15" height="18" rx="1.5" fill="#fff"/><path d="M10 9l6 3-6 3z" fill="'+PXA+'" stroke="'+PXA+'"/>'),
 /* --- QAT, menu Berkas --- */
 save:PXS('<path d="M4.5 4.5h12l3 3v12h-15z"/><rect x="7.5" y="4.5" width="7" height="5"/><rect x="7.5" y="13.5" width="9" height="6" stroke="'+PXA+'"/>'),
 undo:PXS('<path d="M9 6L4.5 10.5 9 15"/><path d="M4.5 10.5H15a5 5 0 0 1 0 10h-3"/>'),
 redo:PXS('<path d="M15 6l4.5 4.5L15 15"/><path d="M19.5 10.5H9a5 5 0 0 0 0 10h3"/>'),
 qplay:PXS('<path d="M8 5.5l11 6.5-11 6.5z" fill="#fff"/>'),
 print:PXS('<rect x="6.5" y="3.5" width="11" height="5" fill="#fff"/><rect x="3.5" y="8.5" width="17" height="8" rx="1" fill="#fff"/><rect x="6.5" y="14" width="11" height="6.5" fill="#fff" stroke="'+PXA+'"/>'),
 mnew:PXS('<rect x="4.5" y="3" width="15" height="18" rx="1.5"/><path d="M12 9v6M9 12h6"/>'),
 mopen:PXS('<path d="M3.5 7h6l2 2h9v10h-17z"/>'),
 msave:PXS('<path d="M4.5 4.5h12l3 3v12h-15z"/><rect x="7.5" y="4.5" width="7" height="5"/><rect x="7.5" y="13.5" width="9" height="6"/>'),
 mprint:PXS('<rect x="6.5" y="3.5" width="11" height="5"/><rect x="3.5" y="8.5" width="17" height="8" rx="1"/><rect x="6.5" y="14" width="11" height="6.5"/>'),
 mback:PXS('<path d="M20 12H5M10 6l-6 6 6 6"/>'),
 /* --- Bilah status (putih di atas latar aksen; tanpa isian) --- */
 sb_notes:PXS('<rect x="3.5" y="4" width="17" height="10"/><path d="M5 17.5h14M5 20.5h9"/>'),
 sb_cm:PXS('<path d="M4 4.5h16v11H11l-4.5 4v-4H4z"/>'),
 sb_normal:PXS('<rect x="3.5" y="4.5" width="17" height="15"/><path d="M9 4.5v15"/>'),
 sb_sorter:PXS('<rect x="3.5" y="4.5" width="7" height="6"/><rect x="13.5" y="4.5" width="7" height="6"/><rect x="3.5" y="13.5" width="7" height="6"/><rect x="13.5" y="13.5" width="7" height="6"/>'),
 sb_show:PXS('<path d="M8 5.5l11 6.5-11 6.5z"/>'),
 sb_fit:PXS('<rect x="3.5" y="5" width="17" height="14"/><path d="M7 9.5V8h1.5M17 9.5V8h-1.5M7 14.5V16h1.5M17 14.5V16h-1.5"/>')
};
const B=(ic,tip,a,m)=>`<button class="b ${m||''}" title="${tip}" data-a="${a}"><em>${ic}</em>${m?`<span>${tip}</span>`:''}</button>`;
const BM=(ic,tip,m)=>`<button class="b rw" title="${tip}" data-m="${m}"><em>${ic}</em><span>${tip} ▾</span></button>`;
const S=(n,o,w,tip,r)=>`<span class="ddw"><select data-s="${n}" title="${tip||''}"${r?' data-r':''}>${o.map(x=>Array.isArray(x)?`<option value="${x[0]}">${x[1]}</option>`:`<option>${x}</option>`).join('')}</select><button class="b dd vl" data-dd="${n}" title="${tip||''}" style="width:${w}px"><span class="v"></span><i class="car">▾</i></button></span>`;
const C=(n,v,t,ic)=>`<span class="clr" title="${t}"><span style="border-bottom:3px solid ${v}">${ic}</span><input type="color" data-s="${n}" value="${v}"></span>`;
const CL=(n,v,t,ic)=>`<span class="clr lb" title="${t}"><span style="border-bottom:3px solid ${v}">${ic}</span><span>${t}</span><input type="color" data-s="${n}" value="${v}"></span>`;
const CKM=(lab,l,w)=>`<span class="ddw">${l.map(x=>`<input type="checkbox" data-${x[0]}="${x[1]}"${x[3]?' checked':''}>`).join('')}<button class="b dd vl" data-ckm="${l.map(x=>x[0]+'='+x[1]+'='+x[2]).join('|')}" title="${lab}" style="width:${w||120}px"><span class="v">${lab}</span><i class="car">▾</i></button></span>`;
const G=(n,h)=>`<div class="grp"><div class="gb">${h}</div><div class="gn">${n}</div></div>`;
const R=(...r)=>`<div class="rows">${r.map(x=>`<div class="row">${x}</div>`).join('')}</div>`;
const AL=t=>{const w=[14,9,14,9],x=i=>t==='L'||t==='J'?0:t==='C'?(14-w[i])/2:14-w[i];if(t==='J')w.fill(14);return `<svg width="16" height="14">${w.map((v,i)=>`<rect x="${1+x(i)}" y="${1+i*3.5}" width="${v}" height="1.6" fill="#444"/>`).join('')}</svg>`;};
const layIcon=id=>`<svg width="38" height="24" viewBox="0 0 36 22"><rect x=".5" y=".5" width="35" height="21" fill="#fff" stroke="#999"/>${LI[id].map(r=>`<rect x="${r[0]}" y="${r[1]}" width="${r[2]}" height="${r[3]}" fill="none" stroke="#777" stroke-dasharray="2 1"/>`).join('')}</svg>`;
const shapeIcon=id=>id==='tb'?`<svg width="16" height="16" viewBox="0 0 16 16"><rect x="1.5" y="2.5" width="13" height="11" fill="none" stroke="#4a4a4a"/><text x="8" y="11.5" font-size="9" text-anchor="middle" fill="#4a4a4a">A</text></svg>`
  :(id==='line'||id==='arrow')?`<svg width="16" height="16" viewBox="0 0 16 16"><path d="M2 14L${id==='arrow'?11:14} ${id==='arrow'?5:2}" stroke="#4a4a4a" fill="none"/>${id==='arrow'?'<path d="M14 2L8 4.5L11.5 8Z" fill="#4a4a4a"/>':''}</svg>`
  :`<svg width="16" height="16" viewBox="0 0 16 16">${shapeSVG({shape:id,w:16,h:16,fill:'none',stroke:'#4a4a4a',sw:1,dash:''})}</svg>`;

function shapeSVG(o){
  if(o.img||o.media)return '';
  const sw=o.stroke?(+o.sw||1):0,i=sw/2,w=Math.max(1,o.w),h=Math.max(1,o.h),x0=i,y0=i,x1=w-i,y1=h-i,t=o.shape;
  const A=`fill="${o.fill||'none'}"${o.fop!=null&&o.fop<100?` fill-opacity="${o.fop/100}"`:''} stroke="${o.stroke||'none'}" stroke-width="${sw}" stroke-linejoin="round"${o.dash?` stroke-dasharray="${o.dash}"`:''}`;
  const gf=o.gf&&o.gf.base===o.fill&&window.PptxIO?window.PptxIO.svgFill(o.gf):null;
  if(gf||t==='custom'){
    const P=gf?gf.defs:'',B=gf?A.replace(/^fill="[^"]*"/,`fill="${gf.paint}"`):A;
    if(t==='custom'&&o.geom&&o.geom.paths)return P+o.geom.paths.map(p=>{let a=B;if(!p.fill)a=a.replace(/^fill="[^"]*"/,'fill="none"');if(!p.stroke)a=a.replace(/ stroke="[^"]*"/,' stroke="none"');
      return `<g transform="scale(${w/p.w},${h/p.h})"><path d="${p.d}" ${a} vector-effect="non-scaling-stroke"/></g>`;}).join('');
    if(gf)return P+shapeSVG(Object.assign({},o,{gf:null})).replace(/fill="[^"]*"/,`fill="${gf.paint}"`);
  }
  if(t==='line'||t==='arrow'){const y=h/2;
    return `<line x1="${x0}" y1="${y}" x2="${t==='arrow'?w-12:w-i}" y2="${y}" ${A} fill="none"/>`+(t==='arrow'?`<polygon points="${w},${y} ${w-14},${y-7} ${w-14},${y+7}" fill="${o.stroke||'#000'}" stroke="none"/>`:'');}
  if(t==='oval')return `<ellipse cx="${w/2}" cy="${h/2}" rx="${Math.max(0,(x1-x0)/2)}" ry="${Math.max(0,(y1-y0)/2)}" ${A}/>`;
  if(PTS[t])return `<polygon points="${PTS[t].map(([a,b])=>(x0+a*(x1-x0)).toFixed(1)+','+(y0+b*(y1-y0)).toFixed(1)).join(' ')}" ${A}/>`;
  return `<rect x="${x0}" y="${y0}" width="${Math.max(0,x1-x0)}" height="${Math.max(0,y1-y0)}"${t==='round'?` rx="${Math.min(w,h)/6}"`:''} ${A}/>`;
}
function picFilter(o){
  const f=[];
  if(o.br!=null&&o.br!==100)f.push('brightness('+o.br/100+')');
  if(o.co!=null&&o.co!==100)f.push('contrast('+o.co/100+')');
  if(o.sat!=null&&o.sat!==100)f.push('saturate('+o.sat/100+')');
  if(o.eff==='gray')f.push('grayscale(1)');else if(o.eff==='sepia')f.push('sepia(1)');else if(o.eff==='invert')f.push('invert(1)');else if(o.eff==='blur')f.push('blur(2px)');
  return f.join(' ');
}
function fxCSS(o,pic){
  const c=o.fill||o.stroke||'#5b9bd5',F=[];let f='';
  if(pic){const p=picFilter(o);if(p)F.push(p);}
  if(o.fx==='shadow')F.push('drop-shadow(4px 4px 4px rgba(0,0,0,.45))');
  else if(o.fx==='glow')F.push('drop-shadow(0 0 10px '+c+')');
  else if(o.fx==='soft')F.push('blur(3px)');
  else if(o.fx==='bevel')F.push('drop-shadow(2px 2px 0 rgba(0,0,0,.35)) drop-shadow(-1px -1px 0 rgba(255,255,255,.7))');
  else if(o.fx==='refl')f+='-webkit-box-reflect:below 2px linear-gradient(transparent 65%,rgba(255,255,255,.45));';
  if(F.length)f+='filter:'+F.join(' ')+';';
  if(o.fh||o.fv)f+='transform:scale('+(o.fh?-1:1)+','+(o.fv?-1:1)+');';
  if(pic&&o.op!=null&&o.op<100)f+='opacity:'+o.op/100+';';
  return f;
}
function txCSS(o){
  const t=o.ts||{};
  return `font-family:'${t.font||'Calibri'}',Carlito,Calibri,sans-serif;font-size:${t.size||18}pt;color:${t.color||'#000'};text-align:${t.align||'left'};line-height:${t.lh||1.1};${t.bold?'font-weight:700;':''}${VERT[o.vert]||''}${o.cols>1?`column-count:${o.cols};column-gap:24px;`:''}`;
}
function obHTML(o,edit){
  const noTx=o.shape==='line'||o.shape==='arrow',pm=!!(o.img||o.media);
  const rad=o.rad===-1?'border-radius:50%;':(o.rad>0?'border-radius:'+o.rad+'px;':'');
  let bd='';
  if(pm&&o.stroke&&+o.sw>0)bd=`<div class="pbd" style="border:${o.sw}px ${o.dash==='2 4'?'dotted':o.dash?'dashed':'solid'} ${o.stroke};${rad}"></div>`;
  let pic='';
  if(o.img){
    const c=o.crop||{},l=+c.l||0,t=+c.t||0,r=+c.r||0,b=+c.b||0,vw=Math.max(5,100-l-r),vh=Math.max(5,100-t-b);
    pic=`<div class="pcr" style="${rad}${fxCSS(o,1)}"><img class="pic" src="${o.img}" alt="${esc(o.alt||'')}" draggable="false" style="width:${(10000/vw).toFixed(3)}%;height:${(10000/vh).toFixed(3)}%;left:${(-l*100/vw).toFixed(3)}%;top:${(-t*100/vh).toFixed(3)}%"></div>`;
  }
  const ms=o.media?rad+fxCSS(o,1):'';
  return `<div class="ob ${o.k}${o.media?' mdo':''}${/<table/i.test(o.html||'')?' tbl':''}" data-id="${o.id}"${o.link?' data-lk="1"':''} style="left:${o.x}px;top:${o.y}px;width:${o.w}px;height:${o.h}px;transform:rotate(${o.rot||0}deg);justify-content:${AN[o.anchor]||'flex-start'}">`+
    `<svg class="bg" viewBox="0 0 ${Math.max(1,o.w)} ${Math.max(1,o.h)}" style="${pm?'':fxCSS(o)}">${shapeSVG(o)}</svg>`+
    pic+
    (o.media?mediaHTML(o,edit,ms):'')+bd+
    (noTx||o.media?'':`<div class="tx"${edit===true?' contenteditable="true" spellcheck="true"':''} data-ph="${esc(o.ph||'')}" style="${txCSS(o)}">${o.html}</div>`)+`</div>`;
}
/* media: pemutar sungguhan hanya saat slide show (edit==='show'); di kanvas/thumbnail berupa penanda */
function mediaHTML(o,mode,ms){
  const m=o.media,au=m.type==='audio',st=ms?` style="${ms}"`:'';
  if(mode==='show'){
    if(m.embed)return `<div class="med"${st}><iframe src="${esc(m.src)}" allow="autoplay; encrypted-media; fullscreen" allowfullscreen></iframe></div>`;
    const at=(m.nc?'':' controls')+(m.loop?' loop':'')+(m.mute?' muted':'')+(m.auto?' autoplay':'');
    if(au)return `<div class="med au" style="${ms||''}${m.hid?'visibility:hidden;':''}"><audio${at} src="${esc(m.src)}"></audio></div>`;
    return `<div class="med"${st}><video${at} playsinline src="${esc(m.src)}"></video></div>`;}
  return `<div class="med${au?' au':''}"${st}><em>${au?'🔊':'▶'}</em><span>${esc(m.name||(au?'Audio':'Video'))}</span></div>`;
}

let uid=1;
const mk=p=>Object.assign({id:'o'+(uid++),k:'tb',shape:'rect',fill:'',stroke:'',sw:1,dash:'',fx:'',rot:0,fh:0,fv:0,anchor:'t',vert:'h',cols:1,html:'',ph:'',x:100,y:100,w:300,h:80},p,
  {ts:Object.assign({font:'Calibri',size:18,color:'#000',align:'left'},p.ts||{})});
function layoutObjs(l){const k=W/1280;return layoutBase(l).map(o=>Object.assign(o,{x:Math.round(o.x*k),w:Math.round(o.w*k)}));}
function layoutBase(l){
  const ti=(p)=>mk(Object.assign({k:'ph',role:'title',ph:'Klik untuk menambahkan judul',x:88,y:29,w:1104,h:140,anchor:'m',ts:{font:'Calibri Light',size:44,align:'left'}},p));
  const bd=(x,w)=>mk({k:'ph',role:'body',bul:1,ph:'Klik untuk menambahkan teks',x,y:168,w:w,h:500,anchor:'t',ts:{size:28}});
  switch(l){
    case'title':return[ti({x:160,y:118,w:960,h:251,anchor:'b',ts:{size:60,align:'center'}}),mk({k:'ph',role:'sub',ph:'Klik untuk menambahkan subjudul',x:160,y:379,w:960,h:174,anchor:'t',ts:{size:24,align:'center'}})];
    case'content':return[ti(),bd(88,1104)];
    case'section':return[ti({x:101,y:180,w:1078,h:300,anchor:'b',ts:{size:60}}),mk({k:'ph',role:'sub',ph:'Klik untuk menambahkan teks',x:101,y:489,w:1078,h:160,anchor:'t',ts:{size:24,color:'#898989'}})];
    case'two':return[ti(),bd(88,540),bd(652,540)];
    case'tonly':return[ti()];
    default:return[];
  }
}
const mkSlide=l=>({layout:l,objs:layoutObjs(l),notes:'',cw:W});
const textOf=h=>{const d=document.createElement('div');d.innerHTML=h;return d.textContent;};
const lines=h=>{const d=document.createElement('div');d.innerHTML=String(h).replace(/<\/(li|div|p|h\d)>|<br\s*\/?>/gi,'\n');return d.textContent.split('\n').filter((x,i,a)=>x.trim()||i<a.length-1&&0);};
const plainHTML=(o,h)=>{const L=lines(h).map(x=>x.trim()).filter(Boolean);if(!L.length)return'';
  return o.k==='ph'&&o.bul?'<ul>'+L.map(x=>'<li>'+esc(x)+'</li>').join('')+'</ul>':L.map(x=>'<div>'+esc(x)+'</div>').join('');};
const TXR=['body','sub','text'];

const RIB_HOME=
 G('Papan klip',`<div class="sp1"><button class="b big" data-a="paste" title="Tempel (Ctrl+V)"><em>${PX.paste}</em></button><button class="b sm" data-m="paste">Tempel ▾</button></div>`+
   `<div class="rows">${B(PX.cut,'Potong','cut','rw')}${B(PX.copy,'Salin','copy','rw')}${B(PX.painter,'Kuas Format','painter','rw')}</div>`)+
 G('Slide',`<div class="sp1"><button class="b big" data-a="newslide" title="Slide Baru (Ctrl+M)"><em>${PX.newslide}</em></button><button class="b sm" data-m="newslide">Slide Baru ▾</button></div>`+
   `<div class="rows">${BM(PX.layout,'Tata Letak','layout')}${B(PX.reset,'Atur Ulang','reset','rw')}${BM(PX.section,'Bagian','section')}</div>`)+
 G('Font',R(
   S('font',FONTS,128,'Font')+S('size',SIZES,48,'Ukuran font')+B(PX.grow,'Perbesar font','grow')+B(PX.shrink,'Perkecil font','shrink')+B(PX.rmfmt,'Hapus semua format','removeFormat'),
   B(PX.bold,'Tebal (Ctrl+B)','bold')+B(PX.italic,'Miring (Ctrl+I)','italic')+B(PX.underline,'Garis bawah (Ctrl+U)','underline')+B(PX.shadow,'Bayangan teks','tshadow')+B(PX.strike,'Coret','strikeThrough')+
   S('spc',[['','AV'],['-1','Rapat'],['0','Normal'],['1','Longgar'],['3','Sangat longgar']],52,'Jarak karakter',1)+
   S('case',[['','Aa'],['upper','HURUF BESAR'],['lower','huruf kecil'],['title','Kapital Tiap Kata'],['sent','Kapital kalimat']],50,'Ubah huruf besar/kecil',1)+
   C('color','#ff0000','Warna font','<b>A</b>')))+
 G('Paragraf',R(
   B(PX.bullets,'Poin','insertUnorderedList')+B(PX.numbered,'Penomoran','insertOrderedList')+B(PX.outd,'Kurangi indentasi','outdent')+B(PX.ind,'Tambah indentasi','indent')+
   S('lh',[['','↕ Spasi'],['1','1,0'],['1.15','1,15'],['1.5','1,5'],['2','2,0'],['3','3,0']],74,'Spasi baris',1),
   S('dir',[['','Arah Teks'],['h','Horizontal'],['v90','Putar 90°'],['v270','Putar 270°'],['st','Bertumpuk']],92,'Arah teks',1)+
   B(AL('L'),'Rata kiri (Ctrl+L)','justifyLeft')+B(AL('C'),'Tengah (Ctrl+E)','justifyCenter')+B(AL('R'),'Rata kanan (Ctrl+R)','justifyRight')+B(AL('J'),'Rata kiri-kanan (Ctrl+J)','justifyFull')+
   S('cols',[['1','1 Kol'],['2','2 Kol'],['3','3 Kol']],58,'Kolom'),
   S('anchor',[['','Ratakan Teks'],['t','Atas'],['m','Tengah'],['b','Bawah']],112,'Ratakan teks')+
   `<button class="b" data-m="smart" title="Konversi ke SmartArt"><em>${PX.smart}</em><span>Konversi ke SmartArt ▾</span></button>`))+
 G('Gambar',`<div class="shg">${SHAPES.map(([id,n])=>`<button class="b" data-a="shape:${id}" title="${n}">${shapeIcon(id)}</button>`).join('')}</div>`+
   `<button class="b big" data-m="arrange" title="Susun"><em>${PX.arrange}</em><span>Susun ▾</span></button><button class="b big" data-m="qstyle" title="Gaya Cepat"><em>${PX.qstyle}</em><span>Gaya Cepat ▾</span></button>`+
   R(`${CL('sfill','#5b9bd5','Isian Bentuk',PX.fill)}<button class="b" data-a="nofill" title="Tanpa isian">${PX.nofill}</button>`,
     `${CL('sline','#41719c','Kerangka',PX.outline)}${S('sw',[['0.5','½'],['1','1'],['2.25','2¼'],['3','3'],['4.5','4½'],['6','6']],46,'Tebal garis')}${S('dash',[['','—'],['8 5','- -'],['2 4','···']],42,'Jenis garis')}`,
     S('sfx',[['','Efek Bentuk ▾'],['shadow','Bayangan'],['refl','Pantulan'],['glow','Cahaya'],['soft','Tepi Halus'],['bevel','Timbul'],['none','Hapus efek']],112,'Efek bentuk',1)))+
 G('Penyuntingan',`<div class="rows">${B(PX.find,'Cari','find','rw')}${B(PX.replace,'Ganti','replace','rw')}${BM(PX.pick,'Pilih','pilih')}</div>`);

/* ---- tab SISIPKAN ---- */
const IB=(ic,tip,a,need,lab)=>`<button class="b big" title="${tip}" data-a="${a}"${need?` data-need="${need}"`:''}><em>${ic}</em><span>${lab||tip}</span></button>`;
const IM=(ic,tip,m,lab)=>`<button class="b big" title="${tip}" data-m="${m}"><em>${ic}</em><span>${lab||tip} ▾</span></button>`;
const SPLIT=(ic,tip,a,m,lab)=>`<div class="sp1"><button class="b big" title="${tip}" data-a="${a}"><em>${ic}</em></button><button class="b sm" data-m="${m}">${lab} ▾</button></div>`;
const RIB_INSERT=
 G('Slide',SPLIT(PX.newslide,'Slide Baru (Ctrl+M)','newslide','newslide','Slide Baru'))+
 G('Tabel',IM(PX.table,'Tabel','table'))+
 G('Gambar',IB(PX.pic,'Gambar dari berkas','pic',0,'Gambar')+IB(PX.picon,'Gambar online (dari URL)','onlinepic',0,'Gambar<br>Online')+IM(PX.shot,'Cuplikan layar','screenshot','Cuplikan<br>Layar')+IM(PX.album,'Album foto','album','Album<br>Foto'))+
 G('Ilustrasi',IM(PX.shapes,'Bentuk','shapes')+IM(PX.smart,'SmartArt','smartins')+IM(PX.chart,'Bagan','chartm'))+
 G('Aplikasi',IM(PX.store,'Aplikasi untuk Office','apps','Aplikasi<br>untuk Office'))+
 G('Tautan',IB(PX.link,'Hyperlink (Ctrl+K)','hlink','link','Hyperlink')+IB(PX.action,'Tindakan','action','obj','Tindakan'))+
 G('Komentar',IB(PX.cmnew,'Komentar','comment',0,'Komentar'))+
 G('Teks',SPLIT(PX.textbox,'Kotak Teks','shape:tb','textbox','Kotak<br>Teks')+IB(PX.hdr,'Header &amp; Footer','hf',0,'Header<br>&amp; Footer')+IM(PX.wordart,'WordArt','wordart')+IB(PX.dt,'Tanggal &amp; Waktu','datetime',0,'Tanggal<br>&amp; Waktu')+IB(PX.slnum,'Nomor Slide','slidenum',0,'Nomor<br>Slide')+IB(PX.obj,'Objek (gambar, teks, CSV)','object',0,'Objek'))+
 G('Simbol',IM(PX.eq,'Persamaan','eqm')+IB(PX.sym,'Simbol','symbol','text','Simbol'))+
 G('Media',IM(PX.video,'Video','video')+IM(PX.audio,'Audio','audio'));

/* ---- tab ANIMASI ---- */
const AEFF=[['none','Tidak Ada'],['appear','Muncul'],['fade','Pudar'],['fly','Terbang Masuk'],['float','Melayang Masuk'],['split','Belah'],['wipe','Sapu'],['shape','Bentuk'],['wheel','Roda'],['bars','Batang Acak'],['grow','Membesar & Putar']];
const FROMS=[['b','Dari Bawah'],['l','Dari Kiri'],['t','Dari Atas'],['r','Dari Kanan']];
const AOPT={fly:FROMS,wipe:FROMS,float:[['u','Naik'],['d','Turun']],split:[['v','Vertikal Keluar'],['h','Horizontal Keluar']],shape:[['c','Lingkaran'],['d','Belah Ketupat']],bars:[['h','Horizontal'],['v','Vertikal']]};
const getAn=o=>Object.assign({t:'none',o:'',x:0,start:'click',dur:.5,delay:0},o&&o.an||{});
const hasAn=o=>!!(o.an&&o.an.t&&o.an.t!=='none');
const objName=o=>{const t=textOf(o.html||'').trim();return t?t.slice(0,24):({title:'Judul',sub:'Subjudul',body:'Teks Isi'}[o.role]||(o.img?'Gambar':o.media?'Media':o.shape&&o.shape!=='rect'?'Bentuk':'Objek'));};
function anList(s){const have=s.objs.filter(hasAn),ord=(s.ao||[]).map(id=>have.find(o=>o.id===id)).filter(Boolean);return[...ord,...have.filter(o=>!ord.includes(o))];}
function anSteps(s){
  const steps=[];let st=null,pS=0,pE=0;
  anList(s).forEach(o=>{const a=getAn(o),D=(a.dur>0?+a.dur:.5)*1000,dl=(+a.delay||0)*1000;let at;
    if(a.start==='click'||!st){st={auto:a.start!=='click',items:[],ms:0};steps.push(st);at=dl;}
    else at=(a.start==='after'?pE:pS)+dl;
    st.items.push({o,a,at,D});pS=at;pE=at+D;st.ms=Math.max(st.ms,pE);});
  return steps;
}
function barsKF(op){const n=8,idx=[...Array(n).keys()].sort(()=>Math.random()-.5),half=new Set(idx.slice(0,n/2));
  const poly=f=>'polygon('+[...Array(n)].map((_,i)=>{const a=i*100/n,A=(i+1)*100/n,g=f(i);return op==='v'?`${a}% 0%,${a}% ${g}%,${A}% ${g}%,${A}% 0%`:`0% ${a}%,${g}% ${a}%,${g}% ${A}%,0% ${A}%`;}).join(',')+')';
  return[{clipPath:poly(()=>0),offset:0},{clipPath:poly(i=>half.has(i)?100:0),offset:.5},{clipPath:poly(()=>100),offset:1}];}
function anKF(o,a){
  const b=`rotate(${o.rot||0}deg)`,op=a.o||(AOPT[a.t]||[['']])[0][0],T=f=>f+' '+b;
  switch(a.t){
    case'appear':return[{opacity:0,offset:0},{opacity:1,offset:.001},{opacity:1,offset:1}];
    case'fly':{const f={l:`translateX(${-(o.x+o.w)}px)`,r:`translateX(${W-o.x}px)`,t:`translateY(${-(o.y+o.h)}px)`,b:`translateY(${H-o.y}px)`}[op];
      return[{transform:T(f),opacity:0,offset:0},{opacity:1,offset:.12},{transform:b,opacity:1,offset:1}];}
    case'float':return[{transform:T(`translateY(${op==='d'?-50:50}px)`),opacity:0},{transform:b,opacity:1}];
    case'split':return[{clipPath:op==='h'?'inset(50% 0 50% 0)':'inset(0 50% 0 50%)'},{clipPath:'inset(0 0 0 0)'}];
    case'wipe':return[{clipPath:{b:'inset(100% 0 0 0)',l:'inset(0 100% 0 0)',t:'inset(0 0 100% 0)',r:'inset(0 0 0 100%)'}[op]},{clipPath:'inset(0 0 0 0)'}];
    case'shape':return op==='d'?[{clipPath:'polygon(50% 50%,50% 50%,50% 50%,50% 50%)'},{clipPath:'polygon(50% -50%,150% 50%,50% 150%,-50% 50%)'}]:[{clipPath:'circle(0% at 50% 50%)'},{clipPath:'circle(75% at 50% 50%)'}];
    case'wheel':return[{transform:T('rotate(-360deg) scale(.1)'),opacity:0},{transform:b,opacity:1}];
    case'bars':return barsKF(op);
    case'grow':return[{transform:T('scale(.1) rotate(-90deg)'),opacity:0},{transform:b,opacity:1}];
    default:return[{opacity:0},{opacity:1}];
  }
}
const anEl=(root,o)=>root.querySelector(`.ob[data-id="${o.id}"]`);
function anInit(root,s,only){s.objs.forEach(o=>{if(!hasAn(o)||o.an.x||(only&&!only.includes(o)))return;const e=anEl(root,o);if(e)e.style.visibility='hidden';});}
function anPlayItems(root,items){items.forEach(({o,a,at,D})=>{const e=anEl(root,o);if(!e)return;
  e.animate(anKF(o,a).map(f=>Object.assign({visibility:'visible'},f)),{duration:D,delay:at,fill:'both',easing:'ease-out',direction:a.x?'reverse':'normal'});});}
const aIcon=t=>{const M={appear:'<path d="M3 3l4 4M31 3l-4 4M3 29l4-4M31 29l-4-4" stroke="#3d7a3d" stroke-width="1.6"/>',fade:'<circle cx="17" cy="16" r="15" fill="none" stroke="#7bbd7b" stroke-dasharray="2 2"/>',
  fly:'<path d="M1 30l9-9M10 21v5M10 21h5" stroke="#3d7a3d" stroke-width="1.6" fill="none"/>',float:'<path d="M4 31v-9M1 25l3-3 3 3" stroke="#3d7a3d" stroke-width="1.6" fill="none"/>',
  split:'<path d="M17 4v24" stroke="#fff" stroke-width="2"/>',wipe:'<path d="M1 16h9M7 12l4 4-4 4" stroke="#3d7a3d" stroke-width="1.6" fill="none"/>',shape:'<circle cx="17" cy="16" r="5" fill="#fff"/>',
  wheel:'<path d="M17 16V6M17 16l9 5" stroke="#fff" stroke-width="2"/>',bars:'<path d="M5 12h24M5 17h24M5 22h24" stroke="#fff" stroke-width="1.2"/>',grow:'<path d="M24 24l7 7M31 24v7h-7" stroke="#3d7a3d" stroke-width="1.6" fill="none"/>'};
  return `<svg width="34" height="32" viewBox="0 0 34 32"><path d="M17 2l4.2 8.6 9.3 1.3-6.8 6.6 1.7 9.3L17 23.3l-8.4 4.5 1.7-9.3-6.8-6.6 9.3-1.3z" fill="${t==='none'?'#d0d0d0':'#5ba85b'}" stroke="${t==='none'?'#aaa':'#3d7a3d'}" stroke-width=".8"/>${M[t]||''}</svg>`;};
const RIB_ANIM=
 G('Pratinjau',IB(PX.trprev,'Pratinjau animasi','anprev',0,'Pratinjau'))+
 G('Animasi',`<div class="tgal trg">${AEFF.map(([id,n])=>`<button class="trb anb2" data-an="${id}" data-a="anset:${id}" title="${n}" disabled>${aIcon(id)}<span>${n}</span></button>`).join('')}</div>`+
   `<div class="rows"><button class="b" data-a="anscroll:-1" title="Sebelumnya">${PX.left}</button><button class="b" data-a="anscroll:1" title="Berikutnya">${PX.right}</button></div>`+
   `<button class="b big aneff" data-m="aneff" disabled title="Opsi Efek"><em>${PX.gear}</em><span>Opsi Efek ▾</span></button>`)+
 G('Animasi Lanjutan',`<button class="b big" data-m="anadd" title="Tambah Animasi"><em>${PX.aadd}</em><span>Tambah<br>Animasi ▾</span></button><div class="rows">${B(PX.anpane,'Panel Animasi','anpane','rw')}${B(PX.anpaint,'Pelukis Animasi','anpaint','rw')}</div>`)+
 G('Pengaturan Waktu',`<div class="rows tmw"><div class="row">Mulai: ${S('anstart',[['click','Saat Klik'],['with','Bersama Sebelumnya'],['after','Setelah Sebelumnya']],150,'Mulai')}</div>`+
   `<div class="row">Durasi: <input type="number" data-s="andur" step="0.25" min="0.1" max="60" value="0.5"> dtk</div><div class="row">Tunda: <input type="number" data-s="andelay" step="0.25" min="0" max="60" value="0"> dtk</div></div>`+
   `<div class="rows tmw"><div class="row"><b>Urutkan Ulang Animasi</b></div>${B(PX.up,'Pindah Lebih Awal','anup','rw')}${B(PX.down,'Pindah Lebih Lambat','andown','rw')}</div>`);

/* ---- tab TRANSISI ---- */
const TRS=[['none','Tidak Ada'],['cut','Potong'],['fade','Pudar'],['push','Dorong'],['wipe','Sapu'],['split','Belah'],['reveal','Ungkap'],['bars','Batang Acak'],['shape','Bentuk'],['uncover','Singkap'],['cover','Tutupi'],['flash','Kilat'],['fall','Jatuh'],['zoom','Zoom']];
const DIRS=[['l','Dari Kanan'],['r','Dari Kiri'],['u','Dari Bawah'],['d','Dari Atas']],OUTS=[['l','Ke Kiri'],['r','Ke Kanan'],['u','Ke Atas'],['d','Ke Bawah']];
const TROPT={fade:[['s','Mulus'],['k','Melalui Hitam']],push:DIRS,wipe:DIRS,cover:DIRS,uncover:OUTS,reveal:OUTS,
  split:[['vo','Vertikal Keluar'],['ho','Horizontal Keluar'],['vi','Vertikal Masuk'],['hi','Horizontal Masuk']],bars:[['v','Vertikal'],['h','Horizontal']],
  shape:[['c','Lingkaran'],['d','Belah Ketupat']],fall:[['l','Kiri'],['r','Kanan']],zoom:[['i','Masuk'],['o','Keluar']]};
const getTr=s=>Object.assign({t:'none',o:'',dur:1,snd:'',click:1,afterOn:0,after:0},s&&s.tr||{});
const trIcon=t=>{const f=(x,y,w,h,o)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#3f6fb0"${o?` opacity="${o}"`:''}/>`;
  const m={none:'',cut:f(8,6,22,16),fade:f(1.5,1.5,33,25,.5),push:f(1.5,1.5,22,25)+'<path d="M26 9l7 5-7 5z" fill="#3f6fb0"/>',wipe:f(1.5,1.5,18,25)+'<path d="M24 4v20" stroke="#3f6fb0" stroke-width="3"/>',
    split:f(1.5,1.5,14,25)+f(20,1.5,14.5,25),reveal:f(1.5,1.5,33,25,.3)+f(1.5,1.5,14,25),bars:[0,1,2,3,4].map(i=>f(3+i*6.5,1.5,3.5,25)).join(''),
    shape:'<circle cx="18" cy="14" r="9" fill="#3f6fb0"/>',uncover:f(14,1.5,20.5,25)+f(1.5,1.5,12,25,.4),cover:f(10,6,25,20),
    flash:'<circle cx="18" cy="14" r="8" fill="#fff"/><circle cx="18" cy="14" r="3.5" fill="#3f6fb0"/>',fall:'<path d="M3 26V8l25 10z" fill="#3f6fb0"/>',zoom:f(11,8,14,11)};
  return `<svg width="38" height="30" viewBox="0 0 36 28"><rect x="1.5" y="1.5" width="33" height="25" fill="#cfe0f5" stroke="#4a73b5"/>${m[t]||''}</svg>`;};
function svEl(s,k,mode){const d=document.createElement('div');d.className='sv';d.style.cssText='position:absolute;inset:0;'+(s&&s.bg?'background:'+s.bg:'');
  d.innerHTML=`<div class="sc" style="transform:scale(${k})">${s?s.objs.map(o=>obHTML(o,mode)).join(''):''}</div>`;return d;}
function playSnd(n){if(!n)return;try{const A=window.AudioContext||window.webkitAudioContext,c=new A(),g=c.createGain(),o=c.createOscillator();
  const P={click:[900,.06,'square'],chime:[1320,.6,'sine'],pop:[520,.15,'triangle'],whoosh:[250,.5,'sawtooth']}[n];if(!P)return;
  o.type=P[2];o.frequency.setValueAtTime(P[0],c.currentTime);if(n==='whoosh')o.frequency.exponentialRampToValueAtTime(1400,c.currentTime+P[1]);
  g.gain.setValueAtTime(.08,c.currentTime);g.gain.exponentialRampToValueAtTime(.0001,c.currentTime+P[1]);o.connect(g);g.connect(c.destination);o.start();o.stop(c.currentTime+P[1]);setTimeout(()=>c.close(),P[1]*1000+200);}catch{}}
/* jalankan transisi: oldEl (slide lama) -> newEl (slide baru) di dalam box; mengembalikan fungsi untuk menyelesaikan seketika */
function runTr(box,oldEl,newEl,tr,done){
  const dur=Math.max(150,(tr.dur||1)*1000),o=tr.o||(TROPT[tr.t]||[['']])[0][0],anims=[],extra=[];
  const an=(el,kf,opt)=>{anims.push(el.animate(kf,Object.assign({duration:dur,easing:'cubic-bezier(.4,0,.2,1)',fill:'both'},opt||{})));};
  const mv={l:['translateX(100%)','translateX(-100%)'],r:['translateX(-100%)','translateX(100%)'],u:['translateY(100%)','translateY(-100%)'],d:['translateY(-100%)','translateY(100%)']}[o]||['none','none'];
  const wc={l:'inset(0 0 0 100%)',r:'inset(0 100% 0 0)',u:'inset(100% 0 0 0)',d:'inset(0 0 100% 0)'}[o]||'inset(0 0 0 100%)';
  const clones=(specs)=>{newEl.style.visibility='hidden';specs.forEach(([clip,from,delay,d2])=>{const c=newEl.cloneNode(true);c.style.visibility='visible';c.style.clipPath=clip;box.appendChild(c);extra.push(c);
    an(c,from?[{transform:from},{transform:'none'}]:[{opacity:0},{opacity:1}],{delay:delay||0,duration:d2||dur});});};
  const flat=e=>e;
  switch(tr.t){
    case'fade':if(o==='k'){box.style.background='#000';an(oldEl,[{opacity:1,offset:0},{opacity:0,offset:.5},{opacity:0,offset:1}],{easing:'linear'});an(newEl,[{opacity:0,offset:0},{opacity:0,offset:.5},{opacity:1,offset:1}],{easing:'linear'});}
      else an(newEl,[{opacity:0},{opacity:1}]);break;
    case'push':an(newEl,[{transform:mv[0]},{transform:'none'}]);an(oldEl,[{transform:'none'},{transform:mv[1]}]);break;
    case'wipe':an(newEl,[{clipPath:wc},{clipPath:'inset(0 0 0 0)'}]);break;
    case'cover':an(newEl,[{transform:mv[0]},{transform:'none'}]);break;
    case'uncover':oldEl.style.zIndex=2;an(oldEl,[{transform:'none'},{transform:mv[1]}]);break;
    case'reveal':oldEl.style.zIndex=2;an(oldEl,[{transform:'none',opacity:1},{transform:mv[1],opacity:.2}]);an(newEl,[{transform:'scale(.92)'},{transform:'none'}]);break;
    case'split':
      if(o==='vo')an(newEl,[{clipPath:'inset(0 50% 0 50%)'},{clipPath:'inset(0 0 0 0)'}]);
      else if(o==='ho')an(newEl,[{clipPath:'inset(50% 0 50% 0)'},{clipPath:'inset(0 0 0 0)'}]);
      else if(o==='vi')clones([['inset(0 50% 0 0)','translateX(-100%)'],['inset(0 0 0 50%)','translateX(100%)']]);
      else clones([['inset(0 0 50% 0)','translateY(-100%)'],['inset(50% 0 0 0)','translateY(100%)']]);break;
    case'bars':{const n=16,sp=[];for(let i=0;i<n;i++){const a=i*100/n,b=100-(i+1)*100/n;sp.push([o==='h'?`inset(${a}% 0 ${b}% 0)`:`inset(0 ${b}% 0 ${a}%)`,null,Math.random()*dur*.6,dur*.4]);}clones(sp);break;}
    case'shape':if(o==='d')an(newEl,[{clipPath:'polygon(50% 50%,50% 50%,50% 50%,50% 50%)'},{clipPath:'polygon(50% -50%,150% 50%,50% 150%,-50% 50%)'}]);
      else an(newEl,[{clipPath:'circle(0% at 50% 50%)'},{clipPath:'circle(75% at 50% 50%)'}]);break;
    case'flash':{const w=document.createElement('div');w.style.cssText='position:absolute;inset:0;background:#fff;z-index:5;opacity:0';box.appendChild(w);extra.push(w);
      an(w,[{opacity:0,offset:0},{opacity:1,offset:.45},{opacity:0,offset:1}],{easing:'linear'});
      an(newEl,[{opacity:0,offset:0},{opacity:0,offset:.45},{opacity:1,offset:.46},{opacity:1,offset:1}],{easing:'linear'});break;}
    case'fall':oldEl.style.zIndex=2;oldEl.style.transformOrigin=o==='r'?'100% 100%':'0% 100%';an(oldEl,[{transform:'rotate(0deg)',opacity:1},{transform:`rotate(${o==='r'?90:-90}deg)`,opacity:0}],{easing:'cubic-bezier(.5,0,1,.6)'});break;
    case'zoom':if(o==='o'){oldEl.style.zIndex=2;an(oldEl,[{transform:'none',opacity:1},{transform:'scale(1.6)',opacity:0}]);}else an(newEl,[{transform:'scale(.2)',opacity:0},{transform:'none',opacity:1}]);break;
  }
  const fin=()=>{clearTimeout(tm);anims.forEach(a=>{try{a.cancel();}catch{}});extra.forEach(e=>e.remove());if(oldEl)oldEl.remove();newEl.style.visibility='';box.style.background='';const d=done;done=null;if(d)d();};
  const tm=setTimeout(fin,dur+60);
  return fin;
}
const RIB_TRANS=
 G('Pratinjau',IB(PX.trprev,'Pratinjau','trprev',0,'Pratinjau'))+
 G('Transisi ke Slide Ini',`<div class="tgal trg">${TRS.map(([id,n])=>`<button class="trb" data-tr="${id}" data-a="trset:${id}" title="${n}">${trIcon(id)}<span>${n}</span></button>`).join('')}</div>`+
   `<div class="rows"><button class="b" data-a="trscroll:-1" title="Sebelumnya">${PX.left}</button><button class="b" data-a="trscroll:1" title="Berikutnya">${PX.right}</button><button class="b" data-m="trmenu" title="Semua transisi">▾</button></div>`+
   `<button class="b big treff" title="Opsi Efek" data-m="treff"><em>${PX.gear}</em><span>Opsi Efek ▾</span></button>`)+
 G('Pengaturan Waktu',`<div class="rows tmw"><div class="row">Suara: ${S('trsnd',[['','Tanpa Suara'],['click','Klik'],['chime','Denting'],['whoosh','Whoosh'],['pop','Pop']],112,'Suara')}</div>`+
   `<div class="row">Durasi: <input type="number" data-s="trdur" step="0.25" min="0.25" max="60" value="1" title="Durasi (detik)"> dtk</div>`+
   `<div class="row"><button class="b" data-a="trall" title="Terapkan transisi ke semua slide">${PX.applyall}<span>Terapkan ke Semua</span></button></div></div>`+
   `<div class="rows tmw"><div class="row"><b>Maju Slide</b></div><div class="row">${CKM('Opsi Maju Slide',[['s','trclk','Saat Klik Mouse',1],['s','traft','Setelah (detik di bawah)']],130)}</div>`+
   `<div class="row">Setelah: <input type="number" data-s="traftv" step="1" min="0" value="0" title="Detik"> dtk</div></div>`);

/* ---- tab DESAIN: tema, varian, latar belakang ---- */
const THEMES=[
 {n:'Office',hf:'Calibri Light',bf:'Calibri',acc:['#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47'],d:'plain'},
 {n:'Pita Biru',hf:'Trebuchet MS',bf:'Calibri',acc:['#2e75b6','#00b0f0','#7f7f7f','#ffc000','#4472c4','#70ad47'],d:'bar'},
 {n:'Hijau Segar',hf:'Georgia',bf:'Calibri',acc:['#70ad47','#a9d18e','#ed7d31','#ffc000','#4472c4','#a5a5a5'],d:'side'},
 {n:'Senja',hf:'Trebuchet MS',bf:'Calibri',acc:['#ed7d31','#c55a11','#ffc000','#a5a5a5','#5b9bd5','#70ad47'],d:'band'},
 {n:'Samudra',hf:'Segoe UI',bf:'Segoe UI',acc:['#1a8a9a','#2eb8c9','#0b5563','#ffc000','#ed7d31','#a5a5a5'],d:'frame'},
 {n:'Anggur',hf:'Cambria',bf:'Calibri',acc:['#7030a0','#b565d8','#d9a3f0','#ffc000','#ed7d31','#a5a5a5'],d:'corner'},
 {n:'Hutan',hf:'Georgia',bf:'Cambria',acc:['#4e7a3e','#8fb573','#c9a227','#a5a5a5','#5b9bd5','#ed7d31'],d:'side'},
 {n:'Grafit',hf:'Arial',bf:'Arial',acc:['#595959','#7f7f7f','#d24726','#ffc000','#5b9bd5','#70ad47'],d:'bar'},
 {n:'Marun',hf:'Times New Roman',bf:'Calibri',acc:['#a6192e','#d9534f','#f0ad4e','#a5a5a5','#5b9bd5','#70ad47'],d:'band'},
 {n:'Langit',hf:'Verdana',bf:'Verdana',acc:['#00a0d6','#5ad0f5','#1b3a6b','#ffc000','#ed7d31','#a5a5a5'],d:'corner'}
];
/* dekorasi: [jenis(r=isi,o=elips,f=bingkai),x,y,w,h] sebagai pecahan slide */
const DECO={plain:[],bar:[['r',0,0,1,.045]],side:[['r',0,0,.03,1]],band:[['r',0,.91,1,.09]],frame:[['f',.02,.035,.96,.93]],corner:[['o',.94,.05,.045,.08],['r',0,.95,1,.05]]};
const mixC=(a,b,k)=>{const q=h=>[1,3,5].map(i=>parseInt(h.slice(i,i+2),16)),x=q(a),y=q(b);return '#'+x.map((v,i)=>Math.round(v+(y[i]-v)*k).toString(16).padStart(2,'0')).join('');};
function pal(t,v){const a=t.acc[0];
  return [{bg:'#ffffff',title:mixC(a,'#000000',.35),body:'#404040',mute:'#898989',deco:a},
          {bg:mixC(a,'#ffffff',.9),title:mixC(a,'#000000',.45),body:'#333333',mute:'#7f7f7f',deco:mixC(a,'#000000',.1)},
          {bg:'#1e1e1e',title:'#ffffff',body:'#e0e0e0',mute:'#a6a6a6',deco:a},
          {bg:mixC(a,'#000000',.7),title:'#ffffff',body:'#f0f0f0',mute:'#c8c8c8',deco:mixC(a,'#ffffff',.25)}][v];}
function tThumb(t,v){const c=pal(t,v);
  const d=DECO[t.d].map(([k,x,y,w,h])=>`<i class="d" style="left:${x*100}%;top:${y*100}%;width:${w*100}%;height:${h*100}%;${k==='f'?`border:2px solid ${c.deco}`:`background:${c.deco}`}${k==='o'?';border-radius:50%':''}"></i>`).join('');
  return `<span class="tb" style="background:${c.bg}">${d}<b style="color:${c.title};font-family:'${t.hf}',sans-serif">Aa</b><span class="sws">${t.acc.map(x=>`<i style="background:${x}"></i>`).join('')}</span></span>`;}
const RIB_DESIGN=
 G('Tema',`<div class="tgal">${THEMES.map((t,i)=>`<button class="tt" data-t="${i}" data-a="theme:${i}" title="${t.n}">${tThumb(t,0)}</button>`).join('')}</div>`+
   `<div class="rows"><button class="b" data-a="tscroll:-1" title="Sebelumnya">${PX.left}</button><button class="b" data-a="tscroll:1" title="Berikutnya">${PX.right}</button><button class="b" data-m="themes" title="Semua tema">▾</button></div>`)+
 G('Varian','<div class="vgal"></div>')+
 G('Sesuaikan',IB(PX.bgfmt,'Format Latar Belakang','bgfmt',0,'Format<br>Latar Belakang'));

/* ---- tab SLIDE SHOW ---- */
const SHI={start:PX.ss_start,cur:PX.ss_cur,online:PX.ss_online,cust:PX.ss_cust,setup:PX.ss_setup,hide:PX.ss_hide,reh:PX.ss_reh,rec:PX.ss_rec};
const SB=(ic,tip,a,lab)=>`<button class="b big" title="${tip}" data-a="${a}"><em>${ic}</em><span>${lab||tip}</span></button>`;
const SM=(ic,tip,m,lab)=>`<button class="b big" title="${tip}" data-m="${m}"><em>${ic}</em><span>${lab||tip} ▾</span></button>`;
const RIB_SHOW=
 G('Mulai Slide Show',SB(SHI.start,'Mulai dari slide pertama (F5)','showfirst','Dari<br>Awal')+SB(SHI.cur,'Mulai dari slide saat ini (Shift+F5)','show','Dari Slide<br>Saat Ini')+
   SM(SHI.online,'Presentasikan Online','online','Presentasikan<br>Online')+SM(SHI.cust,'Slide Show Kustom','cshow','Slide Show<br>Kustom'))+
 G('Siapkan',SB(SHI.setup,'Siapkan Slide Show','shsetup','Siapkan<br>Slide Show')+SB(SHI.hide,'Sembunyikan slide yang dipilih','hideslide','Sembunyikan<br>Slide')+
   SB(SHI.reh,'Latih Pengaturan Waktu','rehearse','Latih Pengaturan<br>Waktu')+SM(SHI.rec,'Rekam Slide Show','rec','Rekam Slide<br>Show')+
   `<div class="rows tmw"><div class="row">${CKM('Opsi Slide Show',[['s','shnarr','Putar Narasi',1],['s','shtim','Gunakan Pengaturan Waktu',1],['s','shmed','Tampilkan Kontrol Media',1]],150)}</div></div>`)+
 G('Monitor',`<div class="rows tmw"><div class="row">Monitor: ${S('shmon',[['auto','Otomatis'],['main','Monitor Utama']],130,'Pilih monitor untuk slide show')}</div><div class="row">${CKM('Opsi Monitor',[['s','shpv','Gunakan Tampilan Presenter']],150)}</div></div>`);

const RV_IC={spell:PX.rv_spell,res:PX.rv_res,thes:PX.rv_thes,trans:PX.transl,lang:PX.rv_lang,newc:PX.cmnew,del:PX.cmdel,prev:PX.cmprev,next:PX.cmnext,show:PX.cmshow,
 cmp:PX.cmp,acc:PX.accept,rej:PX.reject,end:PX.endrv};
const RB=(ic,lab,a,rv,menu,tip)=>`<button class="b big" title="${(tip||lab).replace(/<br>/g," ")}" ${menu?'data-m':'data-a'}="${a}"${rv?` data-rv="${rv}" disabled`:''}><em>${ic}</em><span>${lab}${menu?' ▾':''}</span></button>`;
const RS=(ic,lab,a,rv)=>`<button class="b rw" title="${lab}" data-a="${a}"${rv?` data-rv="${rv}" disabled`:''}><em>${ic}</em><span>${lab}</span></button>`;
const RIB_REVIEW=
 G('Pemeriksaan',RB(RV_IC.spell,'Ejaan','rvspell')+RB(RV_IC.res,'Riset','rvres')+`<button class="b big" title="Tesaurus (pilih kata terlebih dahulu)" data-a="rvthes" data-need="text" disabled><em>${RV_IC.thes}</em><span>Tesaurus</span></button>`)+
 G('Bahasa',RB(RV_IC.trans,'Terjemahkan','rvtrans','',1)+RB(RV_IC.lang,'Bahasa','rvlang','',1))+
 G('Komentar',RB(RV_IC.newc,'Komentar<br>Baru','comment')+RB(RV_IC.del,'Hapus','rvdel','cm',1)+RB(RV_IC.prev,'Sebelumnya','rvcprev','cm')+RB(RV_IC.next,'Berikutnya','rvcnext','cm')+RB(RV_IC.show,'Tampilkan<br>Komentar','rvshow','',1))+
 G('Bandingkan',RB(RV_IC.cmp,'Bandingkan','rvcmp')+RB(RV_IC.acc,'Terima','rvacc','cmpn',1)+RB(RV_IC.rej,'Tolak','rvrej','cmpn',1)+
   `<div class="rows">${RS(PX.left,'Sebelumnya','rvprev','cmpn')}${RS(PX.right,'Berikutnya','rvnext','cmpn')}${RS(PX.list,'Panel Peninjauan','rvrpane','')}</div>`+RB(RV_IC.end,'Akhiri<br>Peninjauan','rvend','cmp'));

const VWI={normal:PX.v_normal,outline:PX.v_outline,sorter:PX.v_sorter,notes:PX.v_notes,read:PX.v_read,sm:PX.v_sm,hm:PX.v_hm,nm:PX.v_nm,notesb:PX.v_notesb,zoom:PX.zoom,fit:PX.fit,neww:PX.neww,sw:PX.sw,mac:PX.macro};
const SWT=(c)=>`<svg width="22" height="16" viewBox="0 0 22 16">${c}</svg>`;
const VWC={color:SWT('<rect x="1" y="1" width="20" height="4.6" fill="#d9534f"/><rect x="1" y="5.7" width="20" height="4.6" fill="#5b9bd5"/><rect x="1" y="10.4" width="20" height="4.6" fill="#70ad47"/>'),
 gray:SWT('<rect x="1" y="1" width="20" height="4.6" fill="#ddd"/><rect x="1" y="5.7" width="20" height="4.6" fill="#999"/><rect x="1" y="10.4" width="20" height="4.6" fill="#555"/>'),
 bw:SWT('<rect x="1" y="1" width="20" height="14" fill="#fff" stroke="#333"/><rect x="1" y="1" width="20" height="7" fill="#111"/>')};
const VB=(ic,lab,a,vw,tip,extra)=>`<button class="b big" title="${(tip||lab).replace(/<br>/g,' ')}" data-a="${a}"${vw?` data-vw="${vw}"`:''}${extra||''}><em>${ic}</em><span>${lab}</span></button>`;
const VBM=(ic,lab,m)=>`<button class="b big" title="${lab.replace(/<br>/g,' ')}" data-m="${m}"><em>${ic}</em><span>${lab} ▾</span></button>`;
const VRW=(ic,lab,a,vw,extra)=>`<button class="b rw" title="${lab}" data-a="${a}"${vw?` data-vw="${vw}"`:''}${extra||''}><em style="display:inline-flex">${ic}</em><span>${lab}</span></button>`;
const VCK=(lab,k)=>`<div class="row"><label><input type="checkbox" data-vc="${k}"> ${lab}</label></div>`;
const GIFI={
 play:'<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M7 4l13 8-13 8z"/></svg>',
 slide:'<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><rect x="3" y="5" width="18" height="14"/><path d="M10 9l5 3-5 3z" fill="currentColor"/></svg>',
 sel:'<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><rect x="2" y="8" width="5" height="8" fill="currentColor"/><rect x="10" y="5" width="12" height="14"/></svg>',
 all:'<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M2 4h5v4H2zM2 10h5v4H2zM2 16h5v4H2z" fill="currentColor"/><rect x="10" y="5" width="12" height="14"/></svg>'
};
const RIB_VIEW=
 G('Tampilan Presentasi',VB(VWI.normal,'Normal','vnormal','normal')+VB(VWI.outline,'Tampilan<br>Outline','vwoutline','outline')+VB(VWI.sorter,'Penyortir<br>Slide','vsorter','sorter')+VB(VWI.notes,'Halaman<br>Catatan','vwnotes','notes')+VB(VWI.read,'Tampilan<br>Baca','vwread'))+
 G('Tampilan Master',VB(VWI.sm,'Master<br>Slide','vwsm')+VB(VWI.hm,'Master<br>Handout','vwhm')+VB(VWI.nm,'Master<br>Catatan','vwnm'))+
 G('Tampilkan<button class="gl" data-a="vwgrid" title="Pengaturan Kisi dan Panduan">⌟</button>',`<div class="rows tmw"><div class="row">${CKM('Tampilkan',[['vc','ruler','Penggaris'],['vc','grid','Garis Kisi'],['vc','guide','Panduan']],110)}</div></div>`+VB(VWI.notesb,'Catatan','notes','notespane'))+
 G('Animasi GIF',`<div class="rows">${VRW(GIFI.play,'Hanya saat diputar','gifmode:play')}${VRW(GIFI.slide,'Hanya slide','gifmode:slide')}</div><div class="rows">${VRW(GIFI.sel,'Slide + thumbnailnya','gifmode:sel')}${VRW(GIFI.all,'Slide + semua thumbnail','gifmode:all')}</div>`)+
 G('Zoom',VB(VWI.zoom,'Zoom','vwzoom')+VB(VWI.fit,'Sesuaikan ke<br>Jendela','fit'))+
 G('Warna/Skala Abu-abu',`<div class="rows">${VRW(VWC.color,'Warna','vwcolor:color','c-color')}${VRW(VWC.gray,'Skala Abu-abu','vwcolor:gray','c-gray')}${VRW(VWC.bw,'Hitam Putih','vwcolor:bw','c-bw')}</div>`)+
 G('Jendela',VB(VWI.neww,'Jendela<br>Baru','vwnew')+`<div class="rows">${VRW(PX.arrwin,'Susun Semua','vwarr','',' data-vwd="win" disabled')}${VRW(PX.cascade,'Cascade','vwcas','',' data-vwd="win" disabled')}${VRW(PX.split,'Pindahkan Pemisah','vwsplit','')}</div>`+VBM(VWI.sw,'Beralih<br>Jendela','vwwin'))+
 G('Makro',VBM(VWI.mac,'Makro','vwmac'));

/* ===== FORMAT kontekstual (gambar / media / bentuk / tabel) — tab oranye yang muncul saat objek dipilih ===== */
const PXCM=96/2.54;
const CTXT=[['fpic','FORMAT GAMBAR'],['fmed','FORMAT MEDIA'],['fshp','FORMAT BENTUK'],['ftbl','FORMAT TABEL']];
const FX={
 lock:PXS('<rect x="5.5" y="11" width="13" height="9" rx="1.2" fill="#fff"/><path d="M8.5 11V8a3.5 3.5 0 0 1 7 0v3"/>'),
 fit:PXS('<rect x="3.5" y="5.5" width="17" height="12" fill="#fff"/><path d="M7 9V8h1M17 9V8h-1M7 14v1h1M17 14v1h-1" stroke="'+PXA+'"/>'),
 ctr:PXS('<rect x="3.5" y="5.5" width="17" height="12" fill="#fff"/><rect x="9" y="9" width="6" height="5" fill="'+PXAL+'" stroke="'+PXA+'"/>'),
 alt:PXS('<rect x="3.5" y="4.5" width="17" height="15" rx="1" fill="#fff"/><path d="M7 15l2.2-6 2.2 6M7.8 13h2.8M14 9v6M14 9.5h2.4a1.6 1.6 0 0 1 0 3.2H14" stroke="'+PXB+'"/>'),
 dup:PXS('<rect x="3.5" y="9.5" width="11" height="11" fill="#fff"/><rect x="9.5" y="3.5" width="11" height="11" fill="#fff" stroke="'+PXA+'"/>'),
 del:PXS('<path d="M5.5 7h13M10 7V4.5h4V7M7 7l.8 12.5h8.4L17 7M10.5 10.5v6M13.5 10.5v6"/>'),
 reset:PXS('<path d="M5 12a7 7 0 1 0 2.2-5.1M5 4.5v4h4" stroke="'+PXB+'"/>'),
 rep:PXS('<rect x="3.5" y="5.5" width="14" height="11" fill="#fff"/><path d="M5 14l3.5-4 3 3 2-2 3 3" stroke="'+PXG+'"/><path d="M15 19h5M18 17l2 2-2 2" stroke="'+PXA+'"/>'),
 orig:PXS('<rect x="4.5" y="4.5" width="15" height="15" fill="#fff"/>'+PXT(12,15.5,8,'1:1',PXA)),
 sel:PXS('<rect x="3.5" y="3.5" width="12" height="9" fill="#fff"/><rect x="8.5" y="8.5" width="12" height="9" fill="#fff" stroke="'+PXA+'"/><path d="M4 20h16" stroke="#999"/>'),
 front:PXS('<rect x="3.5" y="9.5" width="11" height="11" fill="#fff"/><rect x="9.5" y="3.5" width="11" height="11" fill="'+PXAL+'" stroke="'+PXA+'"/>'),
 back:PXS('<rect x="9.5" y="9.5" width="11" height="11" fill="#fff"/><rect x="3.5" y="3.5" width="11" height="11" fill="'+PXAL+'" stroke="'+PXA+'"/>'),
 rot:PXS('<path d="M19 12a7 7 0 1 1-2.2-5.1M19 4.5v4h-4" stroke="'+PXB+'"/>'),
 play:PXS('<rect x="3.5" y="5.5" width="17" height="13" rx="1.5" fill="#fff"/><path d="M10 9l5 3-5 3z" fill="'+PXA+'" stroke="none"/>')
};
const NI=(n,lab,tip,step,min,max)=>`<div class="row"><label class="nin" title="${tip}"><span>${lab}</span><input type="number" data-n="${n}" step="${step||1}"${min!==undefined?` min="${min}"`:''}${max!==undefined?` max="${max}"`:''}></label></div>`;
const TI=(n,lab,tip)=>`<div class="row"><label class="nin" title="${tip}"><span>${lab}</span><input type="text" data-n="${n}" autocomplete="off" spellcheck="false"></label></div>`;
const SR=(n,o,w,tip,r)=>`<div class="row">${S(n,o,w,tip,r)}</div>`;
const TB=(a,ic,lab,tip)=>`<div class="row"><button class="b rw" title="${tip||lab}" data-a="${a}"><em>${ic}</em><span>${lab}</span></button></div>`;
const CR=(n,v,t,ic)=>`<div class="row">${CL(n,v,t,ic)}</div>`;
const IBX=(ic,tip,a,lab)=>`<button class="b big" title="${tip}" data-a="${a}"><em>${ic}</em><span>${lab||tip}</span></button>`;
const IMX=(ic,tip,m,lab)=>`<button class="b big" title="${tip}" data-m="${m}"><em>${ic}</em><span>${lab||tip} ▾</span></button>`;
const FXO=[['','Efek ▾'],['shadow','Bayangan'],['glow','Cahaya'],['refl','Pantulan'],['soft','Tepi Halus'],['bevel','Timbul'],['none','Tanpa Efek']];
const DASHO=[['','Garis Polos'],['8 5','Putus-putus'],['2 4','Titik-titik']];
const PST={frame:{stroke:'#ffffff',sw:10,fx:'shadow'},black:{stroke:'#000000',sw:5},thin:{stroke:'#a6a6a6',sw:2},round:{rad:40},oval:{rad:-1},soft:{rad:16,fx:'shadow'},glow:{stroke:'#ffffff',sw:3,fx:'glow'},none:{}};
const PSTO=[['','Gaya Cepat'],['none','Tanpa Gaya'],['frame','Bingkai Putih + Bayangan'],['black','Bingkai Hitam'],['thin','Bingkai Tipis'],['round','Sudut Membulat'],['oval','Oval'],['soft','Bayangan Lembut'],['glow','Cahaya']];
const TBS=[['Biru','#5b9bd5','#cfd5ea','#e9ebf5'],['Oranye','#ed7d31','#fbe3d6','#fdf1ea'],['Abu-abu','#7f7f7f','#d9d9d9','#efefef'],['Hijau','#70ad47','#dbecd0','#edf6e8'],['Gelap','#404040','#cfcfcf','#e7e7e7'],['Tanpa Gaya','','','']];
const OSIZE=(extra)=>G('Ukuran',`<div class="rows">${NI('oh','Tinggi:','Tinggi (cm)',0.1,0.2)}${NI('ow','Lebar:','Lebar (cm)',0.1,0.2)}${NI('orot','Putar (°):','Sudut rotasi (derajat)',5,-360,360)}</div><div class="rows">${TB('otog:lock',FX.lock,'Kunci Rasio','Kunci rasio aspek saat mengubah ukuran')}${TB('ofitslide',FX.fit,'Pas ke Slide','Sesuaikan ke ukuran slide')}${extra||''}</div>`);
const OPOS=G('Posisi',`<div class="rows">${NI('ox','Horizontal:','Jarak dari tepi kiri slide (cm)',0.1)}${NI('oy','Vertikal:','Jarak dari tepi atas slide (cm)',0.1)}${TB('octr',FX.ctr,'Tengahkan','Tengahkan di slide')}</div>`);
const OSUSUN=G('Susun',IMX(PX.arrange,'Ratakan, putar, balik, urutan','arrange','Susun')+IBX(FX.front,'Bawa ke depan','arrange:front','Bawa ke<br>Depan')+IBX(FX.back,'Kirim ke belakang','arrange:back','Kirim ke<br>Belakang')+IMX(FX.sel,'Panel Seleksi: daftar objek di slide','selpane','Panel<br>Seleksi'));
const OPROP=G('Properti',`<div class="rows">${TI('oname','Nama:','Nama objek')}${TB('oalt',FX.alt,'Teks Alternatif','Teks alternatif untuk aksesibilitas')}${TB('odup',FX.dup,'Gandakan','Gandakan objek terpilih')}</div>`+IBX(FX.del,'Hapus objek terpilih','odel','Hapus<br>Objek'));
const RIBX={
fpic:
 G('Sesuaikan',`<div class="rows">${NI('obr','Kecerahan %','Kecerahan (100 = asli)',5,0,300)}${NI('oco','Kontras %','Kontras (100 = asli)',5,0,300)}${NI('osat','Saturasi %','Saturasi (100 = asli)',5,0,300)}</div><div class="rows">${SR('ofx',[['none','Warna Normal'],['gray','Hitam Putih'],['sepia','Sepia'],['invert','Negatif'],['blur','Buram']],104,'Efek warna')}${TB('ipreset',FX.reset,'Atur Ulang','Hapus semua penyesuaian, bingkai, dan efek')}${TB('irep',FX.rep,'Ganti Gambar','Ganti dengan gambar lain (ukuran dipertahankan)')}</div>`)+
 G('Gaya Gambar',`<div class="rows">${SR('opst',PSTO,124,'Gaya gambar cepat',1)}${CR('oline','#000000','Garis Tepi',PX.outline)}${SR('odash',DASHO,124,'Jenis garis tepi')}</div><div class="rows">${NI('obw','Tebal tepi:','Tebal garis tepi (px)',1,0,40)}${NI('orad','Sudut:','Sudut membulat (px)',4,0,400)}${SR('ofx2',FXO,92,'Efek gambar',1)}</div>`)+
 G('Pangkas',`<div class="rows">${NI('cl','Kiri %','Pangkas sisi kiri (%)',2,0,90)}${NI('cr','Kanan %','Pangkas sisi kanan (%)',2,0,90)}${NI('ct','Atas %','Pangkas sisi atas (%)',2,0,90)}</div><div class="rows">${NI('cb','Bawah %','Pangkas sisi bawah (%)',2,0,90)}${NI('oop','Opasitas %','Opasitas gambar (%)',10,0,100)}</div>`)+
 OSIZE(TB('oorig',FX.orig,'Ukuran Asli','Kembalikan ke ukuran asli gambar'))+
 G('Skala',`<div class="rows">${NI('osc','Skala %:','Skala terhadap ukuran asli (%)',5,5,1000)}</div>`)+OPOS+OSUSUN+OPROP,
fmed:
 G('Pemutaran',`<div class="rows">${TB('mt:auto',FX.play,'Mulai Otomatis','Putar otomatis saat slide tampil')}${TB('mt:loop',FX.rot,'Ulangi','Ulangi terus sampai dihentikan')}${TB('mt:mute',PX.audio||'','Senyap','Matikan suara')}</div><div class="rows">${TB('mt:hid',FX.fit,'Sembunyikan saat Tayang','Sembunyikan ikon audio saat slide show')}${TB('mt:nc',PX.video||'','Tanpa Kontrol','Sembunyikan kontrol pemutar saat slide show')}</div>`)+
 G('Gaya Media',`<div class="rows">${SR('opst',PSTO,124,'Gaya cepat',1)}${CR('oline','#000000','Garis Tepi',PX.outline)}${SR('odash',DASHO,124,'Jenis garis tepi')}</div><div class="rows">${NI('obw','Tebal tepi:','Tebal garis tepi (px)',1,0,40)}${NI('orad','Sudut:','Sudut membulat (px)',4,0,400)}${SR('ofx2',FXO,92,'Efek',1)}</div><div class="rows">${NI('oop','Opasitas %','Opasitas (%)',10,0,100)}${SR('omrat',[['','Rasio ▾'],['16:9','16:9'],['4:3','4:3'],['1:1','1:1']],92,'Atur rasio tinggi/lebar',1)}</div>`)+
 OSIZE('')+OPOS+OSUSUN+OPROP,
fshp:
 G('Bentuk',`<div class="rows">${SR('oshp',SHAPES.filter(x=>x[0]!=='tb'),124,'Ubah jenis bentuk')}${TB('otext',PX.textbox,'Edit Teks','Edit teks di dalam bentuk')}</div>`)+
 G('Gaya Bentuk',`<div class="rows"><div class="row"><button class="b rw" data-m="qstyle" title="Gaya cepat"><em>${PX.qstyle}</em><span>Gaya Cepat ▾</span></button></div>${CR('ofill','#5b9bd5','Isian Bentuk',PX.fill)}${CR('oline','#41719c','Garis Tepi',PX.outline)}</div><div class="rows">${TB('nofill',PX.nofill,'Tanpa Isian','Hapus isian')}${NI('olw','Tebal garis:','Tebal garis tepi (px)',0.5,0,20)}${NI('ofop','Opasitas isi %','Opasitas isian (%)',10,0,100)}</div><div class="rows">${SR('odash',DASHO,104,'Jenis garis')}${SR('ofx2',FXO,104,'Efek bentuk',1)}</div>`)+
 G('Teks',`<div class="rows"><div class="row">${S('ofont',FONTS,110,'Font')}${S('osize',SIZES,46,'Ukuran font')}</div><div class="row">${B(PX.bold,'Tebal','bold')}${B(PX.italic,'Miring','italic')}${B(PX.underline,'Garis bawah','underline')}${C('otc','#000000','Warna font','<b>A</b>')}</div><div class="row">${B(AL('L'),'Rata kiri','justifyLeft')}${B(AL('C'),'Tengah','justifyCenter')}${B(AL('R'),'Rata kanan','justifyRight')}${S('oanch',[['t','Atas'],['m','Tengah'],['b','Bawah']],66,'Ratakan teks vertikal')}</div></div><div class="rows">${SR('odir',[['h','Horizontal'],['v90','Putar 90°'],['v270','Putar 270°'],['st','Bertumpuk']],92,'Arah teks')}</div>`)+
 OSIZE('')+OPOS+OSUSUN+OPROP,
ftbl:
 G('Opsi Gaya',`<div class="rows">${TB('tbl:hdr',PX.hdr||'','Baris Judul','Baris pertama sebagai judul')}${TB('tbl:band',PX.table,'Baris Belang','Warna selang-seling')}${TB('tbl:first',PX.bold,'Kolom Pertama','Tebalkan kolom pertama')}</div>`)+
 G('Gaya Tabel',`<div class="rows">${SR('tbs',TBS.map((x,i)=>[i,x[0]]),104,'Gaya tabel')}${CR('tbc','#ffffff','Warna Tepi',PX.outline)}${NI('tbw','Tebal tepi:','Tebal garis tepi sel (px)',1,0,10)}</div>`)+
 G('Sel',`<div class="rows">${SR('tscope',[['cell','Sel Ini'],['row','Seluruh Baris'],['col','Seluruh Kolom'],['all','Seluruh Tabel']],104,'Cakupan perubahan sel')}${CR('tcfill','#ffff00','Isian Sel',PX.fill)}<div class="row">${B(AL('L'),'Rata kiri sel','tcal:left')}${B(AL('C'),'Tengah sel','tcal:center')}${B(AL('R'),'Rata kanan sel','tcal:right')}<button class="b" title="Rata atas" data-a="tva:top">⬒</button><button class="b" title="Rata tengah" data-a="tva:middle">⬓</button><button class="b" title="Rata bawah" data-a="tva:bottom">⬔</button></div></div>`)+
 G('Baris & Kolom',`<div class="rows">${TB('tins:above','＋','Sisipkan Atas','Sisipkan baris di atas')}${TB('tins:below','＋','Sisipkan Bawah','Sisipkan baris di bawah')}${TB('tdel:row','✕','Hapus Baris','Hapus baris')}</div><div class="rows">${TB('tins:left','＋','Sisipkan Kiri','Sisipkan kolom di kiri')}${TB('tins:right','＋','Sisipkan Kanan','Sisipkan kolom di kanan')}${TB('tdel:col','✕','Hapus Kolom','Hapus kolom')}</div>`)+
 OSIZE('')+OPOS+OSUSUN+OPROP
};
const FORMAT_CSS=`
.pp .tab.ctx{color:#9c3a1e;background:#fdeee8;border-color:#f0b9a6;font-weight:600}
.pp .tab.ctx.on{background:#fff;color:#9c3a1e}
.pp .ribbon.cx{background:#fffaf7}
.pp .nin{display:flex;align-items:center;gap:4px;height:22px;font-size:11.5px;color:#333;white-space:nowrap}
.pp .nin span{min-width:64px}
.pp .nin input{width:62px;height:20px;border:1px solid #ababab;padding:0 3px;background:#fff;font-size:12px}
.pp .nin input[type=text]{width:112px}
.pp .nin input:focus{outline:1px solid var(--acc);outline-offset:-1px}
.pp .stg .ob.sh,.pp .stg .ob.mdo,.pp .stg .hd,.pp .stg .ed,.pp .stg .rh{touch-action:none}
.pp .rh{position:absolute;left:50%;top:calc(-30px*var(--inv));width:calc(12px*var(--inv));height:calc(12px*var(--inv));transform:translate(-50%,-50%);border-radius:50%;background:#fff;border:calc(1px*var(--inv)) solid #d24726;cursor:grab;z-index:3}
.pp .rh::before{content:"";position:absolute;left:50%;top:100%;height:calc(18px*var(--inv));border-left:calc(1px*var(--inv)) solid #8a8a8a}
.pp .sg:not(.pm){position:absolute;background:#e23b8e;z-index:20;pointer-events:none}
.pp .ob>.pcr,.pp-print .ob>.pcr{position:absolute;inset:0;overflow:hidden;pointer-events:none}
.pp .ob>.pcr>img.pic,.pp-print .ob>.pcr>img.pic{position:absolute;max-width:none;pointer-events:none;-webkit-user-drag:none}
.pp .ob>.pbd,.pp-print .ob>.pbd{position:absolute;inset:0;pointer-events:none;box-sizing:border-box}
@media (pointer:coarse){.pp .hd{width:calc(22px*var(--inv));height:calc(22px*var(--inv))}.pp .rh{width:calc(24px*var(--inv));height:calc(24px*var(--inv))}.pp .ed.t{top:calc(-12px*var(--inv));height:calc(24px*var(--inv))}.pp .ed.b{bottom:calc(-12px*var(--inv));height:calc(24px*var(--inv))}.pp .ed.l{left:calc(-12px*var(--inv));width:calc(24px*var(--inv))}.pp .ed.r{right:calc(-12px*var(--inv));width:calc(24px*var(--inv))}.pp .nin{height:32px}.pp .nin input{height:28px;font-size:15px;width:70px}.pp .nin input[type=text]{width:120px}}
`;

/* ---------- panduan menu (tombol ?) ---------- */
/* kunci = data-a lengkap, 'm:…' untuk tombol menu, atau bagian sebelum ':' untuk tombol sejenis */
const PANDUAN={
 save:'Simpan presentasi.',undo:'Batalkan perubahan terakhir.',redo:'Ulangi perubahan yang dibatalkan.',showfirst:'Putar slide show dari slide pertama.',show:'Putar slide show dari slide ini.',
 paste:'Tempel isi papan klip.','m:paste':'Pilih cara menempel.',cut:'Potong pilihan.',copy:'Salin pilihan.',painter:'Salin format ke teks atau objek lain.',
 newslide:'Tambah slide baru.','m:newslide':'Pilih tata letak untuk slide baru.','m:layout':'Ganti tata letak slide.',reset:'Kembalikan posisi dan format bawaan slide.','m:section':'Kelompokkan slide menjadi bagian.',
 font:'Ganti jenis huruf.',size:'Ganti ukuran huruf.',grow:'Perbesar huruf.',shrink:'Perkecil huruf.',removeFormat:'Hapus format teks.',bold:'Tebalkan teks.',italic:'Miringkan teks.',underline:'Garis bawahi teks.',tshadow:'Beri bayangan pada teks.',strikeThrough:'Coret teks.',spc:'Atur jarak antar huruf.',case:'Ubah huruf besar atau kecil.',color:'Ganti warna huruf.',
 insertUnorderedList:'Buat daftar berpoin.',insertOrderedList:'Buat daftar bernomor.',outdent:'Geser paragraf ke kiri.',indent:'Geser paragraf ke kanan.',lh:'Atur jarak antar baris.',dir:'Atur arah teks.',justifyLeft:'Ratakan teks ke kiri.',justifyCenter:'Letakkan teks di tengah.',justifyRight:'Ratakan teks ke kanan.',justifyFull:'Ratakan teks kiri dan kanan.',cols:'Bagi teks menjadi kolom.',anchor:'Letakkan teks di atas, tengah, atau bawah kotak.','m:smart':'Ubah daftar menjadi diagram.',
 shape:'Gambar bentuk di slide.','shape:tb':'Tambah kotak teks.','m:shapes':'Pilih dan gambar bentuk.','m:textbox':'Pilihan kotak teks.','m:arrange':'Atur urutan, perataan, dan putaran objek.','m:qstyle':'Terapkan gaya cepat pada bentuk.',sfill:'Warnai isi bentuk.',nofill:'Hapus warna isi.',sline:'Warnai garis tepi.',sw:'Atur tebal garis.',dash:'Pilih jenis garis.',sfx:'Beri efek pada bentuk.',find:'Cari teks.',replace:'Cari teks lalu ganti.','m:pilih':'Pilih objek di slide.',
 'm:table':'Sisipkan tabel.',pic:'Sisipkan gambar dari perangkat.',onlinepic:'Sisipkan gambar dari alamat URL.','m:screenshot':'Sisipkan cuplikan layar.','m:album':'Buat album dari beberapa foto.','m:smartins':'Sisipkan diagram SmartArt.','m:chartm':'Sisipkan bagan.','m:apps':'Aplikasi tambahan.',hlink:'Buat tautan pada objek atau teks.',action:'Atur aksi saat objek diketuk di slide show.',comment:'Tambah komentar.',hf:'Atur teks bawah slide dan nomor.','m:wordart':'Sisipkan teks berhias.',datetime:'Sisipkan tanggal dan waktu.',slidenum:'Sisipkan nomor slide.',object:'Sisipkan gambar, teks, atau CSV.','m:eqm':'Sisipkan persamaan.',symbol:'Sisipkan simbol khusus.','m:video':'Sisipkan video.','m:audio':'Sisipkan audio.',
 theme:'Ganti tema presentasi.',variant:'Pilih variasi warna tema.',tscroll:'Geser daftar tema.','m:themes':'Lihat semua tema.',bgfmt:'Atur latar belakang slide.',
 trprev:'Lihat contoh transisi.',trset:'Pilih efek pergantian slide.',trscroll:'Geser daftar transisi.','m:trmenu':'Lihat semua transisi.','m:treff':'Atur arah atau variasi efek transisi.',trsnd:'Pilih suara transisi.',trdur:'Atur lama transisi.',trall:'Pakai transisi ini di semua slide.','ckm:Opsi Monitor':'Pilih monitor dan tampilan penyaji.','ckm:Tampilkan':'Tampilkan penggaris, kisi, atau garis bantu.','ckm:Opsi Maju Slide':'Pindah slide saat diklik atau otomatis.',traftv:'Jumlah detik sebelum pindah otomatis.',
 anprev:'Lihat contoh animasi.',anset:'Pilih animasi untuk objek terpilih.',anscroll:'Geser daftar animasi.','m:aneff':'Atur arah atau variasi animasi.','m:anadd':'Tambah animasi lain pada objek.',anpane:'Lihat daftar animasi slide.',anpaint:'Salin animasi ke objek lain.',anstart:'Tentukan kapan animasi mulai.',andur:'Atur lama animasi.',andelay:'Atur jeda sebelum animasi.',anup:'Majukan urutan animasi.',andown:'Mundurkan urutan animasi.',
 'm:online':'Presentasi secara online.','m:cshow':'Pilih slide tertentu untuk ditampilkan.',shsetup:'Atur cara slide show berjalan.',hideslide:'Sembunyikan slide saat slide show.',rehearse:'Latihan sambil mencatat waktu.','m:rec':'Rekam slide show.','ckm:Opsi Slide Show':'Atur narasi, waktu, dan kontrol media.',shmon:'Pilih layar untuk slide show.',shpv:'Aktifkan tampilan penyaji.',
 rvspell:'Periksa ejaan.',rvres:'Cari referensi.',rvthes:'Cari sinonim kata terpilih.','m:rvtrans':'Terjemahkan teks.','m:rvlang':'Atur bahasa.','m:rvdel':'Hapus komentar.',rvcprev:'Ke komentar sebelumnya.',rvcnext:'Ke komentar berikutnya.','m:rvshow':'Atur tampilan komentar.',rvcmp:'Bandingkan dengan presentasi lain.','m:rvacc':'Terima perubahan.','m:rvrej':'Tolak perubahan.',rvprev:'Ke perubahan sebelumnya.',rvnext:'Ke perubahan berikutnya.',rvrpane:'Lihat daftar perubahan.',rvend:'Selesai meninjau.',
 vnormal:'Tampilan edit biasa.',vwoutline:'Lihat kerangka teks slide.',vsorter:'Lihat dan susun semua slide.',vwnotes:'Lihat halaman catatan.',vwread:'Baca presentasi di jendela.',vwsm:'Edit master slide.',vwhm:'Edit master handout.',vwnm:'Edit master catatan.',notes:'Tampilkan atau sembunyikan catatan.','vc:ruler':'Tampilkan penggaris.','vc:grid':'Tampilkan kisi.','vc:guide':'Tampilkan garis bantu.',vwgrid:'Atur kisi dan garis bantu.',gifmode:'Atur kapan GIF bergerak.',vwzoom:'Pilih besar tampilan.',fit:'Sesuaikan slide dengan layar.',vwcolor:'Lihat berwarna, abu-abu, atau hitam putih.',vwnew:'Buka jendela baru.',vwarr:'Susun semua jendela.',vwcas:'Tumpuk jendela.',vwsplit:'Geser pembatas panel.','m:vwwin':'Pindah jendela.','m:vwmac':'Rekam dan jalankan makro.',
 ofx:'Beri efek warna.',ipreset:'Hapus penyesuaian, bingkai, dan efek.',irep:'Ganti gambar, ukuran tetap.',opst:'Terapkan gaya cepat.',oline:'Ganti garis tepi.',odash:'Pilih jenis garis tepi.',ofx2:'Beri efek pada objek.','otog:lock':'Jaga perbandingan lebar dan tinggi.',ofitslide:'Sesuaikan objek dengan ukuran slide.',oorig:'Kembalikan ukuran asli.',octr:'Letakkan di tengah slide.','arrange:front':'Bawa objek ke depan.','arrange:back':'Kirim objek ke belakang.','m:selpane':'Lihat daftar objek di slide.',oalt:'Tulis deskripsi objek.',odup:'Gandakan objek.',odel:'Hapus objek.',omrat:'Atur rasio tinggi dan lebar.',
 'mt:auto':'Putar otomatis saat slide tampil.','mt:loop':'Ulangi sampai dihentikan.','mt:mute':'Matikan suara.','mt:hid':'Sembunyikan ikon audio saat slide show.','mt:nc':'Sembunyikan tombol pemutar.',
 oshp:'Ubah jenis bentuk.',otext:'Edit teks di dalam bentuk.',ofill:'Warnai isi.',ofont:'Ganti huruf bentuk.',osize:'Ganti ukuran huruf bentuk.',otc:'Ganti warna huruf.',oanch:'Atur perataan teks tegak.',odir:'Atur arah teks.',
 'tbl:hdr':'Jadikan baris pertama sebagai judul.','tbl:band':'Warnai baris selang-seling.','tbl:first':'Tebalkan kolom pertama.',tbs:'Pilih gaya tabel.',tbc:'Warna garis tabel.',tscope:'Pilih sel yang terkena perubahan.',tcfill:'Warnai isi sel.',tcal:'Ratakan isi sel mendatar.',tva:'Ratakan isi sel tegak.',tins:'Sisipkan baris atau kolom.',tdel:'Hapus baris atau kolom.',tbw:'Atur tebal garis tabel.',
 obr:'Atur kecerahan.',oco:'Atur kontras.',osat:'Atur kepekatan warna.',obw:'Atur tebal garis tepi.',olw:'Atur tebal garis.',orad:'Bulatkan sudut.',cl:'Pangkas sisi kiri.',cr:'Pangkas sisi kanan.',ct:'Pangkas sisi atas.',cb:'Pangkas sisi bawah.',oop:'Atur ketembusan objek.',ofop:'Atur ketembusan isi.',oh:'Atur tinggi.',ow:'Atur lebar.',orot:'Atur sudut putar.',osc:'Atur skala.',ox:'Atur posisi dari kiri.',oy:'Atur posisi dari atas.',oname:'Beri nama objek.'};
/* nama untuk tombol yang judulnya kosong atau untuk kelompok tombol */
const PANDUAN_NAMA={shape:'Bentuk',theme:'Tema',variant:'Varian',tscroll:'Geser tema',trset:'Transisi',trscroll:'Geser transisi',anset:'Animasi',anscroll:'Geser animasi',gifmode:'Putar GIF',vwcolor:'Mode warna','m:newslide':'Pilihan slide baru','m:paste':'Opsi tempel','m:textbox':'Pilihan kotak teks',anstart:'Mulai',andur:'Durasi animasi',andelay:'Tunda animasi',shpv:'Tampilan Penyaji',traftv:'Waktu maju otomatis','vc:ruler':'Penggaris','vc:grid':'Kisi','vc:guide':'Garis bantu',obr:'Kecerahan',oco:'Kontras',osat:'Saturasi',obw:'Tebal tepi',olw:'Tebal garis',orad:'Sudut membulat',cl:'Pangkas kiri',cr:'Pangkas kanan',ct:'Pangkas atas',cb:'Pangkas bawah',oop:'Transparansi',ofop:'Transparansi isi',oh:'Tinggi',ow:'Lebar',orot:'Putaran',osc:'Skala',ox:'Posisi X',oy:'Posisi Y',oname:'Nama objek',tbw:'Tebal garis tabel'};

function mount(root,opts={}){W=1280;
  if(!document.getElementById('pp-css')){const s=document.createElement('style');s.id='pp-css';s.textContent=CSS+FORMAT_CSS;document.head.appendChild(s);}
  let name='Presentasi1.pptx',scale=.8,autoFit=true,slides=[mkSlide('title')],cur=0,sel=[],hist=[],hi=-1,clip=null,painting=null,lastR=null,lastTx=null,drawing=null,view='normal',fk=-1,timer=0,sortFrom=null;
  let ctxKind=null,ctxPrev=null,ctxRc=false,pinching=false,ctxReady=false;
  let ss={type:'full',loop:0,playNarr:1,noAnim:0,pen:'#ff0000',range:'all',from:1,to:0,custom:'',useTimings:1,mediaCtrl:1,monitor:'auto',presenter:0},customShows=[],cidn=1,scrList=[],scrTried=false;
  const panes=TABS.map((t,i)=>`<div class="ribbon" data-pane="${t[0]}"${i?' hidden':''}>${t[0]==='home'?RIB_HOME:t[0]==='insert'?RIB_INSERT:t[0]==='design'?RIB_DESIGN:t[0]==='trans'?RIB_TRANS:t[0]==='anim'?RIB_ANIM:t[0]==='show'?RIB_SHOW:t[0]==='review'?RIB_REVIEW:t[0]==='view'?RIB_VIEW:`<div class="soon">Menu ${t[1]} akan ditambahkan pada tahap berikutnya.</div>`}</div>`).join('')+CTXT.map(t=>`<div class="ribbon cx" data-pane="${t[0]}" hidden>${RIBX[t[0]]}</div>`).join('');
  root.innerHTML=`<div class="pp">
    <div class="qat"><div class="l"><span class="w">P</span><button data-a="save" title="Simpan (Ctrl+S)">${PX.save}</button><button data-a="undo" title="Urungkan (Ctrl+Z)">${PX.undo}</button><button data-a="redo" title="Ulangi (Ctrl+Y)">${PX.redo}</button><button data-a="showfirst" title="Mulai dari awal">${PX.qplay}</button></div><span class="fn"></span><button class="hlp hlp-hp" data-a="panduan" title="Panduan menu" aria-label="Panduan menu"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true" style="display:block;margin:auto"><path d="M8.5 8.500a3.5 3.5 0 1 1 5 3.150c-1 .5-1.5 1.1-1.5 2.1v1.100"/><path d="M12 17.400v1.700"/></svg></button><button class="xopt opt-hp" type="button" title="Opsi" aria-label="Opsi"><svg viewBox="0 0 24 24" width="21" height="21" fill="none" stroke="currentColor" aria-hidden="true"><circle cx="12" cy="12" r="4.2" stroke-width="1.55"/><g stroke-width="2.25"><path d="M12 5v2.4" transform="rotate(0 12 12)"/><path d="M12 5v2.4" transform="rotate(45 12 12)"/><path d="M12 5v2.4" transform="rotate(90 12 12)"/><path d="M12 5v2.4" transform="rotate(135 12 12)"/><path d="M12 5v2.4" transform="rotate(180 12 12)"/><path d="M12 5v2.4" transform="rotate(225 12 12)"/><path d="M12 5v2.4" transform="rotate(270 12 12)"/><path d="M12 5v2.4" transform="rotate(315 12 12)"/></g></svg></button><button class="xhome xhome-hp" data-a="home" title="Kembali ke menu utama" aria-label="Kembali ke menu utama"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M5 5l14 14M19 5L5 19"/></svg></button></div>
    <div class="tabs"><button class="tab file" data-a="menu">BERKAS</button>${TABS.map((t,i)=>`<button class="tab${i?'':' on'}" data-tab="${t[0]}">${t[1]}</button>`).join('')}${CTXT.map(t=>`<button class="tab ctx" data-tab="${t[0]}" hidden>${t[1]}</button>`).join('')}<button class="hlp" data-a="panduan" title="Panduan menu" aria-label="Panduan menu"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true" style="display:block;margin:auto"><path d="M8.5 8.500a3.5 3.5 0 1 1 5 3.150c-1 .5-1.5 1.1-1.5 2.1v1.100"/><path d="M12 17.400v1.700"/></svg></button><button class="xopt" type="button" title="Opsi" aria-label="Opsi"><svg viewBox="0 0 24 24" width="21" height="21" fill="none" stroke="currentColor" aria-hidden="true"><circle cx="12" cy="12" r="4.2" stroke-width="1.55"/><g stroke-width="2.25"><path d="M12 5v2.4" transform="rotate(0 12 12)"/><path d="M12 5v2.4" transform="rotate(45 12 12)"/><path d="M12 5v2.4" transform="rotate(90 12 12)"/><path d="M12 5v2.4" transform="rotate(135 12 12)"/><path d="M12 5v2.4" transform="rotate(180 12 12)"/><path d="M12 5v2.4" transform="rotate(225 12 12)"/><path d="M12 5v2.4" transform="rotate(270 12 12)"/><path d="M12 5v2.4" transform="rotate(315 12 12)"/></g></svg></button><button class="xhome" data-a="home" title="Kembali ke menu utama" aria-label="Kembali ke menu utama"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M5 5l14 14M19 5L5 19"/></svg></button></div>
    ${panes}
    <div class="main"><div class="thumbs" tabindex="0"></div>
      <div class="ws"><div class="desk"><div class="holder"><div class="slide stg" tabindex="-1"></div></div></div><div class="notes" contenteditable="true" data-ph="Klik untuk menambahkan catatan"></div></div>
      <div class="sorter" hidden></div>
      <div class="vview" hidden></div>
      <div class="apane" hidden><div class="ah"><span>Panel Animasi</span><span><button data-a="anprev" title="Putar semua">▶ Putar</button> <button data-a="anpane" title="Tutup">✕</button></span></div><div class="apl"></div></div>
      <div class="cpane" hidden><div class="ah"><span class="cph">Komentar</span><span><button data-a="rvpane" title="Tutup">✕</button></span></div><div class="cpl"></div></div></div>
    <div class="find" hidden><span>Cari:</span><span class="fw"><input type="text" class="f1"><span class="fcnt"></span></span><span>Ganti:</span><span class="fw"><input type="text" class="f2"><span class="fsp"></span></span>
      <div class="fb"><button data-a="fnext">Berikutnya</button><button data-a="frep">Ganti</button><button data-a="frall">Ganti semua</button><button data-a="fclose">Tutup</button></div></div>
    <div class="status"><div class="s"><span class="sn"><span class="snw">SLIDE </span>1<span class="snw"> DARI </span><span class="snx">/</span>1</span><span>BAHASA INDONESIA</span></div>
      <div class="s"><button data-a="notes" class="on" title="Catatan">${PX.sb_notes}<span class="bt"> CATATAN</span></button><button data-a="comments" title="Komentar">${PX.sb_cm}<span class="bt"> KOMENTAR</span></button>
      <button data-a="vnormal" class="on vb" title="Normal">${PX.sb_normal}</button><button data-a="vsorter" class="vb" title="Penyortir Slide">${PX.sb_sorter}</button><button data-a="show" title="Slide Show">${PX.sb_show}</button>
      <span><button data-a="zoomd:-10">−</button><input type="range" min="10" max="200" value="80" class="zr"><button data-a="zoomd:10">+</button> <span class="zv">80%</span> <button data-a="fit" title="Sesuaikan ke jendela">${PX.sb_fit}</button></span></div></div>
    <input type="file" class="fin" accept=".pptx" hidden>
    <div class="menu" hidden><button data-a="new">${PX.mnew}<span>Presentasi kosong baru</span></button><button data-a="open">${PX.mopen}<span>Buka…</span></button><button data-a="save">${PX.msave}<span>Simpan</span></button><button data-a="save" data-saveas="1">${PX.msave}<span>Simpan Sebagai…</span></button><button data-a="print">${PX.mprint}<span>Cetak / simpan PDF</span></button></div>
  </div>`;

  const $=s=>root.querySelector(s),$$=s=>[...root.querySelectorAll(s)];
  const pp=$('.pp'),stg=$('.stg'),hold=$('.holder'),desk=$('.desk'),notes=$('.notes'),thumbsEl=$('.thumbs'),sorter=$('.sorter'),fm=$('.menu'),fd=$('.find'),f1=$('.f1'),f2=$('.f2'),zr=$('.zr'),zv=$('.zv'),fin=$('.fin');
  const toast=(m,ms)=>{$$('.toast').forEach(x=>x.remove());const t=document.createElement('div');t.className='toast';t.textContent=m;pp.appendChild(t);setTimeout(()=>t.remove(),ms||3000);};
  const setName=()=>{$('.fn').textContent=name.replace(/\.pptx$/i,'')+' - PowerPoint';document.title=$('.fn').textContent;};
  window.addEventListener('office:renamed',function f(e){if(!root.isConnected){removeEventListener('office:renamed',f);return;}const d=e.detail||{};if(d.from===name)(name=d.to,setName());});
  const S0=()=>slides[cur],objs=()=>S0().objs,byId=id=>objs().find(o=>o.id===id),selObjs=()=>sel.map(byId).filter(Boolean);
  const elOf=id=>stg.querySelector(`.ob[data-id="${id}"]`);
  const txOf=n=>{const e=n&&(n.nodeType===3?n.parentElement:n);const t=e&&e.closest&&e.closest('.tx');return t&&stg.contains(t)?t:null;};
  const status=()=>{$('.sn').innerHTML=`<span class="snw">SLIDE </span>${cur+1}<span class="snw"> DARI </span><span class="snx">/</span>${slides.length}`;};

  /* ===== model ⇄ DOM, riwayat ===== */
  function sync(){
    $$('.stg .ob').forEach(el=>{const o=byId(el.dataset.id),t=el.querySelector('.tx');if(o&&t)o.html=(t.textContent.trim()||t.querySelector('table'))?t.innerHTML:'';});
    S0().notes=notes.textContent.trim()?notes.innerHTML:'';
  }
  const imgReg=new Map(),imgList=[];     // data gambar disimpan sekali; snapshot hanya memuat rujukan
  const snap=()=>JSON.stringify({slides,cur},(k,v)=>{if(k==='img'&&typeof v==='string'&&v[0]!=='@'){let i=imgReg.get(v);if(i==null){i=imgList.push(v)-1;imgReg.set(v,i);}return '@img'+i;}return v;});
  const unsnap=t=>JSON.parse(t,(k,v)=>k==='img'&&typeof v==='string'&&v.startsWith('@img')?imgList[+v.slice(4)]:v);
  function commit(){
    clearTimeout(timer);sync();
    const s=snap();if(hist[hi]===s)return;
    hist=hist.slice(0,hi+1);hist.push(s);if(hist.length>100)hist.shift();hi=hist.length-1;thumbs();
  }
  const commitSoon=()=>{clearTimeout(timer);timer=setTimeout(commit,500);};
  function restore(i){const d=unsnap(hist[i]);slides=d.slides;cur=Math.min(d.cur,slides.length-1);sel=[];draw();thumbs();notes.innerHTML=S0().notes||'';}
  const undo=()=>{commit();if(hi>0){hi--;restore(hi);}};
  const redo=()=>{if(hi<hist.length-1){hi++;restore(hi);}};

  /* ===== render ===== */
  function syncSize(){const w=(slides.find(s=>s.cw)||{}).cw||1280;
    let st=document.getElementById('pp-size');if(!st){st=document.createElement('style');st.id='pp-size';document.head.appendChild(st);}
    st.textContent=`.pp .slide,.pp .sc,.pp-print .pg{width:${w}px!important}@page{size:${w}px ${H}px;margin:0}.pp .pvn{aspect-ratio:${w}/${H}!important}`;
    if(w!==W){W=w;fit();}}
  function draw(){syncSize();renumber();stg.innerHTML=objs().map(o=>obHTML(o,true)).join('');stg.style.background=S0().bg||'';
    (S0().comments||[]).forEach((c,i)=>stg.insertAdjacentHTML('beforeend',`<div class="cm" data-ci="${i}" style="left:${c.x}px;top:${c.y}px" title="${esc(c.t)}">💬</div>`));animBadges();decorate();status();syncTr();syncSs();updRev();}
  function decorate(){
    $$('.stg .ob').forEach(el=>{const on=sel.includes(el.dataset.id);el.classList.toggle('sel',on);if(!on)el.classList.remove('edt');el.querySelectorAll('.hd,.ed').forEach(x=>x.remove());});
    if(sel.length===1){const o=byId(sel[0]),el=o&&elOf(o.id);if(el){
      el.insertAdjacentHTML('beforeend',['t','b','l','r'].map(s=>`<div class="ed ${s}" data-ed="1"></div>`).join(''));
      const line=o.shape==='line'||o.shape==='arrow',hs=line?['w','e']:['nw','n','ne','e','se','s','sw','w'];
      el.insertAdjacentHTML('beforeend',hs.map(h=>{const x=h.includes('w')?0:h.includes('e')?100:50,y=h.includes('n')?0:h.includes('s')?100:50;
        return `<div class="hd" data-h="${h}" style="left:${x}%;top:${y}%;cursor:${h}-resize"></div>`;}).join(''));el.insertAdjacentHTML('beforeend','<div class="rh" data-h="rot" title="Putar"></div>');}}
    syncUI();syncAn();ctxSync();
  }
  function redrawOb(o){sync();const el=elOf(o.id);if(el){el.outerHTML=obHTML(o,true);}decorate();}
  function thumbRaw(s,i,w,c){const k=w/W;return `<div class="${c}${i===cur?' on':''}${s.hid?' hid':''}" data-i="${i}" draggable="true"><span class="n">${i+1}${s.tr&&s.tr.t&&s.tr.t!=='none'?'<br><i class="trm">★</i>':''}</span><div class="tv" style="width:${w}px;height:${Math.round(H*k)}px${s.bg?';background:'+s.bg:''}"><div class="sc" style="transform:scale(${k})">${s.objs.map(o=>obHTML(o,false)).join('')}</div></div></div>`;}
  function thumbHTML(s,i,w,c){const h=thumbRaw(s,i,w,c);return gifMode==='all'||(gifMode==='sel'&&i===cur)?h:h.replace(/data:image\/gif;base64,[A-Za-z0-9+\/=]+/g,u=>still(u));}
  /* Animasi GIF saat mengedit (slide show selalu bergerak), dipilih di tab TAMPILAN:
     play = diam semua · slide = hanya slide utama · sel = slide utama + thumbnail terpilih · all = slide + semua thumbnail */
  let gifMode='sel';
  try{const v=localStorage.getItem('ppt-gif');if(/^(play|slide|sel|all)$/.test(v))gifMode=v;}catch(e){}
  const stills=new Map(),BLANK='data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
  let stillQ=Promise.resolve();
  function frame(src,max){                       // satu frame GIF sebagai PNG
    return new Promise(ok=>{const im=new Image();im.onload=()=>{im.onload=null;const c=document.createElement('canvas'),k=Math.min(1,max/im.width);c.width=Math.max(1,im.width*k);c.height=Math.max(1,im.height*k);c.getContext('2d').drawImage(im,0,0,c.width,c.height);const u=c.toDataURL();im.src=BLANK;ok(u);};im.onerror=()=>ok(src);im.src=src;});
  }
  function still(src){
    const v=stills.get(src);if(v!==undefined)return v;stills.set(src,BLANK);
    stillQ=stillQ.then(()=>frame(src,320)).then(u=>{stills.set(src,u);thumbs();});
    return BLANK;
  }
  /* mode "hanya saat diputar": GIF di kanvas edit juga diam. Data asli tetap di model (o.img), jadi simpan & slide show tidak terpengaruh */
  const big=new Map();
  function freeze(){
    if(gifMode!=='play')return;
    stg.querySelectorAll('img.pic[src^="data:image/gif"]').forEach(img=>{
      const src=img.getAttribute('src');if(src===BLANK)return;
      let p=big.get(src);if(!p){p=frame(src,1920);big.set(src,p);}
      img.src=BLANK;p.then(u=>{if(img.isConnected)img.src=u;});
    });
  }
  new MutationObserver(freeze).observe(stg,{childList:true,subtree:true});
  const gifButtons=()=>$$('[data-a^="gifmode:"]').forEach(x=>x.classList.toggle('on',x.dataset.a==='gifmode:'+gifMode));
  gifButtons();
  function thumbs(){
    renumber();const tp=thumbsEl.scrollTop,secs=slides.map((s,i)=>s.sec!=null?i:-1).filter(i=>i>=0);let h='';
    slides.forEach((s,i)=>{if(s.sec!=null){const nx=secs[secs.indexOf(i)+1];h+=`<div class="sec" data-sec="${i}"><i>▾</i><b>${esc(s.sec)}</b> (${(nx==null?slides.length:nx)-i})</div>`;}h+=thumbHTML(s,i,160,'th');});
    thumbsEl.innerHTML=h;thumbsEl.scrollTop=tp;
    if(view==='sorter')sorter.innerHTML=slides.map((s,i)=>thumbHTML(s,i,220,'th2')).join('');
    status();
  }
  function go(i){
    if(i<0||i>=slides.length)return;sync();cur=i;sel=[];lastR=null;draw();notes.innerHTML=S0().notes||'';
    $$('.th,.th2').forEach(t=>{const n=+t.dataset.i,was=t.classList.contains('on');t.classList.toggle('on',n===cur);
      /* pilihan pindah: thumbnail baru jadi bergerak, yang lama kembali diam */
      if(was!==(n===cur)&&slides[n]&&JSON.stringify(slides[n].objs).includes('data:image/gif')){
        const d=document.createElement('div');d.innerHTML=thumbHTML(slides[n],n,160,'th');t.querySelector('.sc').innerHTML=d.querySelector('.sc').innerHTML;}});
    const t=thumbsEl.querySelector('.th.on');if(t)t.scrollIntoView({block:'nearest'});
  }
  function setScale(s){scale=Math.max(.1,Math.min(2,s));hold.style.width=W*scale+'px';hold.style.height=H*scale+'px';stg.style.transform=`scale(${scale})`;stg.style.setProperty('--inv',1/scale);zr.value=Math.round(scale*100);zv.textContent=Math.round(scale*100)+'%';}
  function fit(){const dw=desk.clientWidth-48,dh=desk.clientHeight-48;if(dw>0&&dh>0)setScale(Math.min(dw/W,dh/H));}

  /* ===== seleksi teks & pemformatan ===== */
  document.addEventListener('selectionchange',function f(){
    if(!root.isConnected){document.removeEventListener('selectionchange',f);return;}
    const s=getSelection();if(!s.rangeCount)return;
    const tx=txOf(s.anchorNode);
    if(tx){lastR=s.getRangeAt(0).cloneRange();lastTx=tx;syncUI();}
    else if(stg.contains(s.anchorNode)||s.anchorNode===stg){lastR=null;updDis();}
  });
  const hasRange=()=>lastR&&lastTx&&lastTx.isConnected&&lastTx.contains(lastR.commonAncestorContainer);
  function target(fn,whole){
    const list=[];let range=null;
    if(hasRange()&&!(whole&&lastR.collapsed)){range=lastR;list.push(lastTx);}
    else if(hasRange()&&whole){list.push(lastTx);}
    else selObjs().forEach(o=>{const t=elOf(o.id)&&elOf(o.id).querySelector('.tx');if(t)list.push(t);});
    if(!list.length)return toast('Pilih objek atau teks terlebih dahulu');
    const s=getSelection();
    list.forEach(t=>{t.focus({preventScroll:true});s.removeAllRanges();
      if(range)s.addRange(range);else{const r=document.createRange();r.selectNodeContents(t);s.addRange(r);}
      fn(t);});
    if(!range){s.removeAllRanges();if(document.activeElement&&document.activeElement.blur)document.activeElement.blur();stg.focus({preventScroll:true});lastR=null;}
    commitSoon();syncUI();
  }
  const cmd=(c,v)=>target(()=>document.execCommand(c,false,v===undefined?null:v));
  function spanStyle(prop,val){
    document.execCommand('styleWithCSS',false,false);document.execCommand('fontSize',false,7);document.execCommand('styleWithCSS',false,true);
    let f;while((f=stg.querySelector('font[size="7"]'))){const s=document.createElement('span');s.style[prop]=val;s.innerHTML=f.innerHTML;s.querySelectorAll('[style]').forEach(e=>e.style[prop]='');f.replaceWith(s);}
  }
  const curSize=()=>{const t=hasRange()?lastTx:(selObjs()[0]&&elOf(sel[0])&&elOf(sel[0]).querySelector('.tx'));if(!t)return 18;const s=getSelection();let n=hasRange()&&s.rangeCount&&txOf(s.anchorNode)?(s.anchorNode.nodeType===3?s.anchorNode.parentElement:s.anchorNode):t;return Math.round(parseFloat(getComputedStyle(n).fontSize)*.75);};
  function syncUI(){
    updDis();
    const t=hasRange()?lastTx:(sel.length&&elOf(sel[0])?elOf(sel[0]).querySelector('.tx'):null);
    if(!t)return;
    const s=getSelection(),inTx=s.rangeCount&&txOf(s.anchorNode),n=inTx?(s.anchorNode.nodeType===3?s.anchorNode.parentElement:s.anchorNode):t,cs=getComputedStyle(n);
    const fam=cs.fontFamily.split(',')[0].replace(/["']/g,'').trim(),sz=Math.round(parseFloat(cs.fontSize)*.75);
    const fs=$('[data-s=font]'),ss=$('[data-s=size]');if(FONTS.includes(fam))fs.value=fam;if(SIZES.includes(sz))ss.value=sz;
    STATE.forEach(c=>{const b=root.querySelector(`[data-a="${c}"]`);if(!b)return;let on=false;
      if(inTx){try{on=document.queryCommandState(c);}catch{}}
      else if(c==='bold')on=+cs.fontWeight>=600;else if(c==='italic')on=cs.fontStyle==='italic';
      else if(c==='justifyLeft'||c==='justifyCenter'||c==='justifyRight'||c==='justifyFull'){const a=cs.textAlign;on=c==={left:'justifyLeft',start:'justifyLeft',center:'justifyCenter',right:'justifyRight',end:'justifyRight',justify:'justifyFull'}[a]?true:false;on=on||(c==='justifyLeft'&&(a==='left'||a==='start'));}
      $$(`[data-a="${c}"]`).forEach(x=>x.classList.toggle('on',!!on));});
    const ts=$('[data-a=tshadow]');if(ts)ts.classList.toggle('on',cs.textShadow&&cs.textShadow!=='none');
  }
  const fmtNow=()=>{const s=getSelection(),inTx=hasRange()&&s.rangeCount&&txOf(s.anchorNode);const t=hasRange()?lastTx:(sel.length&&elOf(sel[0])&&elOf(sel[0]).querySelector('.tx'));if(!t)return null;
    const n=inTx?(s.anchorNode.nodeType===3?s.anchorNode.parentElement:s.anchorNode):t,cs=getComputedStyle(n);const q=c=>{try{return inTx&&document.queryCommandState(c);}catch{return false;}};
    return{bold:inTx?q('bold'):+cs.fontWeight>=600,italic:inTx?q('italic'):cs.fontStyle==='italic',underline:q('underline'),font:cs.fontFamily.split(',')[0].replace(/["']/g,'').trim(),size:Math.round(parseFloat(cs.fontSize)*.75),color:cs.color,align:cs.textAlign};};
  function applyPaint(){
    const p=painting;painting=null;stg.classList.remove('paint');if(!p)return;
    target(()=>{['bold','italic','underline'].forEach(c=>{let cur;try{cur=document.queryCommandState(c);}catch{}if(!!cur!==p[c])document.execCommand(c,false,null);});
      document.execCommand('fontName',false,p.font);spanStyle('fontSize',p.size+'pt');document.execCommand('foreColor',false,p.color);
      document.execCommand({center:'justifyCenter',right:'justifyRight',justify:'justifyFull'}[p.align]||'justifyLeft',false,null);},false);
  }
  const caseOf=(t,m)=>m==='upper'?t.toUpperCase():m==='lower'?t.toLowerCase():m==='sent'?t.toLowerCase().replace(/(^\s*|[.!?]\s+)(\S)/g,(a,b,c)=>b+c.toUpperCase()):t.toLowerCase().replace(/(^|\s)\S/g,c=>c.toUpperCase());
  function changeCase(m){
    if(!m)return;
    if(hasRange()&&!lastR.collapsed)return target(()=>{const t=getSelection().toString();if(t)document.execCommand('insertText',false,caseOf(t,m));});
    const list=hasRange()?[lastTx]:selObjs().map(o=>elOf(o.id)&&elOf(o.id).querySelector('.tx')).filter(Boolean);
    list.forEach(t=>{const w=document.createTreeWalker(t,NodeFilter.SHOW_TEXT);let n;while(n=w.nextNode())n.data=caseOf(n.data,m);});commitSoon();
  }
  const forObjs=fn=>{if(!sel.length)return toast('Pilih objek terlebih dahulu');sync();selObjs().forEach(fn);draw();commit();};

  /* ===== menu popup ===== */
  const closePop=()=>$$('.pm').forEach(m=>m.remove());
  function pop(items,x,y,cls){
    closePop();const m=document.createElement('div');m.className='pm '+(cls||'');
    m.innerHTML=items.map(it=>it.h?`<div class="sgh">${it.h}</div>`:it==='-'?'<hr>':`<button data-a="${it[1]}" title="${esc(it[0])}">${it[2]||''}<span>${it[0]}</span></button>`).join('');
    pp.appendChild(m);const rr=pp.getBoundingClientRect();m.style.left=Math.max(0,Math.min(x-rr.left,rr.width-m.offsetWidth-4))+'px';m.style.top=Math.max(0,Math.min(y-rr.top,rr.height-m.offsetHeight-4))+'px';
  }
  const MENUS={
    paste:()=>[['Tempel','paste',PX.paste],['Tempel Teks Saja','pastetext',PX.pastet]],
    newslide:()=>[LAY.map(([id,n])=>[n,'newslide:'+id,layIcon(id)]),'grid'],
    layout:()=>[LAY.map(([id,n])=>[n,'layout:'+id,layIcon(id)]),'grid'],
    section:()=>[['Tambah Bagian','section:add'],['Ganti Nama Bagian','section:ren'],['Hapus Bagian','section:rm'],['Hapus Semua Bagian','section:rmall']],
    arrange:()=>[['Bawa ke Depan','arrange:front'],['Kirim ke Belakang','arrange:back'],['Majukan','arrange:fwd'],['Mundurkan','arrange:bwd'],'-',
      ['Rata Kiri','arrange:al'],['Rata Tengah','arrange:ac'],['Rata Kanan','arrange:ar'],['Rata Atas','arrange:at'],['Rata Tengah Vertikal','arrange:am'],['Rata Bawah','arrange:ab'],'-',
      ['Putar Kanan 90°','arrange:rcw'],['Putar Kiri 90°','arrange:rccw'],['Balik Horizontal','arrange:fh'],['Balik Vertikal','arrange:fv']],
    qstyle:()=>[QS.map(([n,s],i)=>[n,'qs:'+i,`<i class="sw" style="background:${s.fill||'#fff'};border:${s.sw}px solid ${s.stroke}"></i>`]),'grid qs'],
    smart:()=>[['Daftar Blok Dasar','smart:blocks'],['Proses Dasar','smart:process'],['Daftar Vertikal','smart:list']],
    pilih:()=>[['Pilih Semua','selall'],['Batalkan Pilihan','selnone']]
  };
  function openMenu(btn,k){let m=MENUS[k]();let cls='';if(m.length===2&&typeof m[1]==='string'&&Array.isArray(m[0])&&(Array.isArray(m[0][0])||m[0][0].h)){cls=m[1];m=m[0];}
    const r=btn.getBoundingClientRect();pop(m,r.left,r.bottom,cls);}

  /* ===== objek: tambah, hapus, salin ===== */
  const cloneO=o=>Object.assign(JSON.parse(JSON.stringify(o)),{id:'o'+(uid++)});
  function addObj(o,edit){sync();objs().push(o);sel=[o.id];draw();commit();if(edit){const t=elOf(o.id)&&elOf(o.id).querySelector('.tx');if(t)t.focus();}}
  function delSel(){if(!sel.length)return;sync();S0().objs=objs().filter(o=>!sel.includes(o.id));sel=[];draw();commit();}
  function copyObjs(){const l=selObjs();if(!l.length)return false;sync();clip=JSON.parse(JSON.stringify(l));return true;}
  function pasteObjs(){if(!clip)return false;sync();const n=clip.map(o=>Object.assign(cloneO(o),{x:o.x+24,y:o.y+24}));objs().push(...n);clip=JSON.parse(JSON.stringify(n));sel=n.map(o=>o.id);draw();commit();return true;}
  const selectedText=()=>hasRange()&&!lastR.collapsed;
  function newSlide(l){
    sync();const c=S0().layout;l=l||(c==='title'||c==='section'?'content':c);
    slides.splice(cur+1,0,mkSlide(l));if(themeOn)styleSlide(slides[cur+1]);if(vwMaster)vwApplyM(slides[cur+1]);if(hfs.all)hfBuild(slides[cur+1],cur+1,hfs,new Date());cur++;sel=[];draw();notes.innerHTML='';commit();
  }
  function applyLayout(s,l,reset){
    const old=s.objs.filter(o=>o.k==='ph'),nw=layoutObjs(l),used=new Set();
    const take=r=>{const o=old.find(x=>!used.has(x.id)&&x.role===r)||old.find(x=>!used.has(x.id)&&TXR.includes(x.role)&&TXR.includes(r));if(o)used.add(o.id);return o;};
    nw.forEach(n=>{const o=take(n.role);if(o)n.html=reset?plainHTML(n,o.html):o.html;});
    const orphans=old.filter(o=>!used.has(o.id)&&textOf(o.html).trim());
    s.objs=[...nw,...s.objs.filter(o=>o.k!=='ph'),...orphans];s.layout=l;
  }
  function smart(kind){
    const o=selObjs()[0];if(!o||o.shape==='line'||o.shape==='arrow')return toast('Pilih kotak teks berisi daftar poin');
    const L=lines(o.html).map(x=>x.trim()).filter(Boolean);if(!L.length)return toast('Objek tidak berisi teks');
    const out=smartBoxes(kind,L,o);
    sync();const i=objs().indexOf(o);objs().splice(i,1,...out);sel=out.map(x=>x.id);draw();commit();
  }
  function smartBoxes(kind,L,o){
    const n=L.length,pad=16,out=[];
    const box=(x,y,w,h,t)=>mk({k:'sh',shape:'round',x,y,w,h,fill:'#5b9bd5',stroke:'#41719c',sw:1,anchor:'m',html:'<div>'+esc(t)+'</div>',
      ts:{size:Math.max(10,Math.min(28,Math.floor(Math.min(h*.35,(w-20)/Math.max(6,t.length)*1.7)*.75))),color:'#fff',align:'center'}});
    if(kind==='blocks'){const c=Math.ceil(Math.sqrt(n)),r=Math.ceil(n/c),w=(o.w-pad*(c-1))/c,h=(o.h-pad*(r-1))/r;L.forEach((t,i)=>out.push(box(o.x+(i%c)*(w+pad),o.y+Math.floor(i/c)*(h+pad),w,h,t)));}
    else if(kind==='process'){const g=44,w=(o.w-g*(n-1))/n,h=Math.min(o.h,180),y=o.y+(o.h-h)/2;
      L.forEach((t,i)=>{out.push(box(o.x+i*(w+g),y,w,h,t));if(i<n-1)out.push(mk({k:'sh',shape:'rarrow',x:o.x+i*(w+g)+w+8,y:y+h/2-14,w:g-16,h:28,fill:'#a5a5a5',stroke:'#787878'}));});}
    else{const h=(o.h-pad*(n-1))/n;L.forEach((t,i)=>out.push(box(o.x,o.y+i*(h+pad),o.w,h,t)));}
    return out;
  }
  function arrange(v){
    if(!sel.length)return toast('Pilih objek terlebih dahulu');sync();const a=objs(),l=selObjs();
    if(v==='front'){S0().objs=[...a.filter(o=>!sel.includes(o.id)),...l];}
    else if(v==='back'){S0().objs=[...l,...a.filter(o=>!sel.includes(o.id))];}
    else if(v==='fwd'||v==='bwd'){const d=v==='fwd'?1:-1;(d>0?[...l].reverse():l).forEach(o=>{const i=a.indexOf(o),j=i+d;if(j>=0&&j<a.length&&!sel.includes(a[j].id)){a.splice(i,1);a.splice(j,0,o);}});}
    else if('al ac ar at am ab'.split(' ').includes(v)){
      const bx=l.length>1?{x:Math.min(...l.map(o=>o.x)),y:Math.min(...l.map(o=>o.y)),r:Math.max(...l.map(o=>o.x+o.w)),b:Math.max(...l.map(o=>o.y+o.h))}:{x:0,y:0,r:W,b:H};
      l.forEach(o=>{if(v==='al')o.x=bx.x;else if(v==='ac')o.x=(bx.x+bx.r-o.w)/2;else if(v==='ar')o.x=bx.r-o.w;else if(v==='at')o.y=bx.y;else if(v==='am')o.y=(bx.y+bx.b-o.h)/2;else o.y=bx.b-o.h;
        ['x','y'].forEach(k=>o[k]=Math.round(o[k]));});}
    else l.forEach(o=>{if(v==='rcw')o.rot=((o.rot||0)+90)%360;else if(v==='rccw')o.rot=((o.rot||0)-90+360)%360;else if(v==='fh')o.fh=o.fh?0:1;else if(v==='fv')o.fv=o.fv?0:1;});
    draw();commit();
  }
  function secOp(v){
    const s=S0(),has=slides.some(x=>x.sec!=null);
    if(v==='add'){const n=prompt('Nama bagian','Bagian Tanpa Judul');if(n==null)return;if(cur>0&&!has&&slides[0].sec==null)slides[0].sec='Bagian Default';s.sec=n||'Bagian Tanpa Judul';}
    else if(v==='ren'){let i=cur;while(i>=0&&slides[i].sec==null)i--;if(i<0)return toast('Belum ada bagian');const n=prompt('Ganti nama bagian',slides[i].sec);if(n)slides[i].sec=n;}
    else if(v==='rm'){let i=cur;while(i>=0&&slides[i].sec==null)i--;if(i<0)return toast('Belum ada bagian');delete slides[i].sec;}
    else slides.forEach(x=>delete x.sec);
    commit();
  }

  /* ===== cari & ganti ===== */
  function matches(q){const r=[],lq=q.toLowerCase();slides.forEach((s,si)=>s.objs.forEach(o=>{const t=textOf(o.html).toLowerCase();let i=t.indexOf(lq);while(i>=0){r.push({si,id:o.id,i});i=t.indexOf(lq,i+Math.max(1,lq.length));}}));return r;}
  function showCount(){const q=f1.value;$('.fcnt').textContent=q?(fk+1)+'/'+matches(q).length:'';}
  function selText(el,start,len){
    const w=document.createTreeWalker(el,NodeFilter.SHOW_TEXT),r=document.createRange();let n,pos=0,a=false;
    while(n=w.nextNode()){const L=n.data.length;if(!a&&start<pos+L){r.setStart(n,start-pos);a=true;}if(a&&start+len<=pos+L){r.setEnd(n,start+len-pos);break;}pos+=L;}
    el.focus({preventScroll:true});const s=getSelection();s.removeAllRanges();s.addRange(r);
  }
  /* layar sentuh: pilih hasil pencarian tanpa memunculkan keyboard; ketuk teks untuk mengetik lagi */
  const noKb=el=>{if(!matchMedia('(pointer:coarse)').matches)return;el.setAttribute('inputmode','none');el.addEventListener('pointerdown',()=>el.removeAttribute('inputmode'),{once:true});};
  function findNext(){
    sync();const q=f1.value;if(!q)return;const m=matches(q);if(!m.length){fk=-1;showCount();return toast('Tidak ditemukan');}
    fk=(fk+1)%m.length;const x=m[fk];if(x.si!==cur)go(x.si);
    sel=[x.id];decorate();const t=elOf(x.id).querySelector('.tx');noKb(t);selText(t,x.i,q.length);showCount();
  }
  function replaceAll(){
    sync();const q=f1.value;if(!q)return;const re=new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'gi');let n=0;
    slides.forEach(s=>s.objs.forEach(o=>{const d=document.createElement('div');d.innerHTML=o.html;const w=document.createTreeWalker(d,NodeFilter.SHOW_TEXT);let t;
      while(t=w.nextNode()){t.data=t.data.replace(re,()=>{n++;return f2.value;});}o.html=d.innerHTML;}));
    draw();commit();fk=-1;showCount();toast(n+' penggantian');
  }
  const showFind=()=>{fd.hidden=false;showCount();f1.focus();f1.select();};

  /* ===== slide show & cetak ===== */
  const fmtT=s=>{s=Math.max(0,Math.round(s));const h=Math.floor(s/3600),m=Math.floor(s%3600/60),c=s%60;return(h?h+':'+String(m).padStart(2,'0'):m)+':'+String(c).padStart(2,'0');};
  const cidIdx=id=>slides.findIndex(s=>s.cid===id);
  function showOrder(from,all,cs){
    const vis=i=>!slides[i].hid,every=slides.map((_,i)=>i);let list;
    if(from!=null||all){list=every.filter(i=>vis(i)||i===from);return{list,p:Math.max(0,list.indexOf(from!=null?from:0))};}
    if(cs)list=cs.ids.map(cidIdx).filter(i=>i>=0);
    else if(ss.range==='range'){const a=Math.max(1,Math.min(slides.length,+ss.from||1)),b=Math.max(a,Math.min(slides.length,+ss.to||slides.length));list=every.slice(a-1,b);}
    else list=every;
    return{list:list.filter(vis),p:0};
  }
  /* o: {mode:'play'|'rehearse'|'record', custom, timing, narr, mic} */
  function show(from,o){
    o=o||{};sync();
    const mode=o.mode||'play',rec=mode!=='play',kiosk=!rec&&ss.type==='kiosk',win=!rec&&ss.type==='win';
    const cs=o.custom||(!rec&&from==null&&ss.range==='custom'?customShows.find(x=>x.name===ss.custom):null);
    const ord=showOrder(from,rec,cs),order=ord.list;let p=ord.p;
    if(!order.length)return toast('Tidak ada slide untuk ditampilkan');
    let i=order[p];
    const pv=!rec&&ss.presenter&&!kiosk;
    const ov=document.createElement('div');ov.className='show'+(win?' win':'')+(pv?' pv':'');ov.tabIndex=0;
    let bk=null;if(win){bk=document.createElement('div');bk.className='showbk';pp.appendChild(bk);}
    const host=document.createElement('div');host.className='shh';ov.appendChild(host);
    let side=null;
    if(pv){side=document.createElement('div');side.className='pvs';side.innerHTML='<div class="pvn"></div><div class="pvx"></div><div class="pvi"><b class="pvc"></b><span class="pvt">0:00</span></div>';ov.appendChild(side);}
    const lz=document.createElement('div');lz.className='shlz';ov.appendChild(lz);
    if(!rec&&!kiosk){const tb=document.createElement('div');tb.className='shtb';
      tb.innerHTML='<button data-k="prev" title="Sebelumnya">◀</button><button data-k="next" title="Berikutnya">▶</button><button data-k="pen" title="Pena (Ctrl+P)">✎</button><button data-k="laser" title="Penunjuk laser (Ctrl+L)">◉</button><button data-k="erase" title="Hapus coretan (E)">⌫</button><button data-k="blk" title="Layar hitam (B)">■</button><button data-k="end" title="Akhiri slide show (Esc)">✕</button>';ov.appendChild(tb);}
    const scr=!win&&window.OfficeNative&&window.OfficeNative.Screen;   /* layar penuh & rotasi (APK) */
    let rb=null;
    if(rec){rb=document.createElement('div');rb.className='shrec';
      rb.innerHTML=`<button data-k="next" title="Slide berikutnya">➜</button><button data-k="pause" title="Jeda">⏸</button><span class="rt" title="Waktu slide ini">0:00</span><button data-k="repeat" title="Ulangi slide ini">↺</button><span class="rtt" title="Total waktu">0:00</span>${o.mic?'<b class="rdot" title="Merekam narasi">●</b>':''}<button data-k="end" title="Selesai (Esc)">✕</button>`;ov.appendChild(rb);}
    if(scr){const rot='<button data-k="rotate" title="Putar layar (landscape/potrait)">⟳</button>';
      ov.querySelectorAll('.shtb [data-k=end],.shrec [data-k=end]').forEach(b=>b.insertAdjacentHTML('beforebegin',rot));
      if(kiosk)ov.insertAdjacentHTML('beforeend','<div class="shtb">'+rot+'</div>');
      ov.classList.add('nat');}
    pp.appendChild(ov);

    let box=null,cancelTr=null,autoT=0,steps=[],si=0,aud=null,tool=null,ink=null,cv=null,mvT=0,closed=false;
    const noAnim=!rec&&!!ss.noAnim;

    /* waktu & narasi (latih / rekam) */
    let t0=performance.now(),acc=0,paused=false;const T={},Bl={},pend=[];let mr=null;
    const elapsed=()=>acc+(paused?0:(performance.now()-t0)/1000),resetT=()=>{acc=0;t0=performance.now();};
    const nrStart=()=>{if(!o.mic)return;try{const ch=[],idx=i,r=new MediaRecorder(o.mic);let res;const pr=new Promise(x=>res=x);
      r.ondataavailable=e=>{if(e.data&&e.data.size)ch.push(e.data);};
      r.onstop=()=>{if(!r.drop&&ch.length)Bl[idx]=new Blob(ch,{type:r.mimeType||'audio/webm'});res();};
      r.start();mr=r;r.done=pr;}catch{mr=null;}};
    const nrStop=drop=>{if(!mr)return;const r=mr;mr=null;r.drop=!!drop;pend.push(r.done);try{if(r.state!=='inactive')r.stop();}catch{}};
    const leave=()=>{if(!rec)return;T[i]=Math.max(1,Math.round(elapsed()));nrStop();resetT();};

    const playStep=()=>{const st=steps[si++];if(st&&box)anPlayItems(box.lastElementChild,st.items);};
    const arm=()=>{
      if(steps[0]&&steps[0].auto&&!si)playStep();
      const a=getTr(slides[i]);
      if(!rec&&a.afterOn&&(ss.useTimings||kiosk))autoT=setTimeout(()=>next(),(+a.after||0)*1000);
    };
    const stopAud=()=>{if(aud){try{aud.pause();}catch{}aud=null;}};
    const dropInk=()=>{if(ink){ink.remove();ink=null;}};
    const place=()=>{if(!ink||!box)return;const a=box.getBoundingClientRect(),b=ov.getBoundingClientRect(),w=Math.round(a.width),h=Math.round(a.height);
      ink.style.left=a.left-b.left+'px';ink.style.top=a.top-b.top+'px';ink.style.width=w+'px';ink.style.height=h+'px';
      if(ink.width!==w||ink.height!==h){const old=document.createElement('canvas');old.width=ink.width;old.height=ink.height;old.getContext('2d').drawImage(ink,0,0);
        ink.width=w;ink.height=h;ink.getContext('2d').drawImage(old,0,0,w,h);}};   /* coretan tetap ada saat layar diputar */
    const pvUpd=()=>{if(!side)return;const nx=order[p+1],pn=side.querySelector('.pvn');pn.innerHTML='';
      if(nx!=null){pn.appendChild(svEl(slides[nx],(pn.clientWidth||280)/W,false));}else pn.textContent='Akhir slide show';
      side.querySelector('.pvx').innerHTML=slides[i].notes||'<i style="color:#888">(Tidak ada catatan untuk slide ini)</i>';
      side.querySelector('.pvc').textContent='Slide '+(p+1)+' dari '+order.length;};
    const mediaFix=()=>{if(!ss.mediaCtrl)box.querySelectorAll('video,audio').forEach(m=>{m.controls=false;});};
    const paint=(play,quiet)=>{
      const k=Math.min(host.clientWidth/W,host.clientHeight/H);if(cancelTr){cancelTr();cancelTr=null;}clearTimeout(autoT);steps=play&&!noAnim?anSteps(slides[i]):[];si=0;
      const prev=box&&box.lastElementChild,t=getTr(slides[i]);
      if(play&&prev&&box.dataset.k==k&&t.t!=='none'&&t.t!=='cut'){const nw=svEl(slides[i],k,'show');box.appendChild(nw);if(!noAnim)anInit(nw,slides[i]);playSnd(t.snd);cancelTr=runTr(box,prev,nw,t,()=>{cancelTr=null;arm();});}
      else{host.innerHTML='';box=document.createElement('div');box.dataset.k=k;box.style.cssText=`position:relative;overflow:hidden;width:${W*k}px;height:${H*k}px`;{const nw=svEl(slides[i],k,'show');box.appendChild(nw);if(play&&!noAnim)anInit(nw,slides[i]);}host.appendChild(box);if(play)playSnd(t.snd);arm();}
      mediaFix();
      if(!quiet){stopAud();dropInk();if(tool==='pen')mkInk();if(rec)nrStart();else if(ss.playNarr&&slides[i].narr){aud=new Audio(slides[i].narr.src);aud.play().catch(()=>{});}}
      place();pvUpd();
    };
    const finish=()=>{
      if(closed)return;closed=true;clearTimeout(autoT);clearTimeout(mvT);clearInterval(tick);if(cancelTr)cancelTr();stopAud();if(rec)leave();
      document.removeEventListener('fullscreenchange',fc);removeEventListener('resize',rs);
      ov.remove();if(bk)bk.remove();if(scr)scr.exit().catch(()=>{});if(document.fullscreenElement)document.exitFullscreen().catch(()=>{});go(i);
      if(rec)Promise.all(pend).then(()=>{if(o.mic)o.mic.getTracks().forEach(t=>t.stop());finishRec(T,Bl,o);});
    };
    const close=finish;
    const fc=()=>{if(!document.fullscreenElement)close();};
    const rs=()=>{if(!closed)paint(0,1);};
    const cvOff=()=>{if(cv){cv.remove();cv=null;}};
    const blank=c=>{if(cv&&cv.dataset.c===c){cvOff();return;}cvOff();cv=document.createElement('div');cv.className='shcv';cv.dataset.c=c;cv.style.background=c;ov.appendChild(cv);};
    const goTo=n=>{leave();p=n;i=order[p];paint(1);};
    const next=()=>{
      if(cv){cvOff();return;}
      if(si<steps.length){playStep();return;}
      if(p<order.length-1)goTo(p+1);
      else if(!rec&&ss.loop)goTo(0);
      else close();
    };
    const prev=()=>{if(cv){cvOff();return;}if(p>0){leave();p--;i=order[p];paint();}};
    const mkInk=()=>{if(ink)return;ink=document.createElement('canvas');ink.className='shink';ov.appendChild(ink);place();
      ink.onpointerdown=e=>{if(tool!=='pen')return;e.preventDefault();ink.setPointerCapture(e.pointerId);const c=ink.getContext('2d'),r=ink.getBoundingClientRect();
        c.strokeStyle=ss.pen;c.lineWidth=Math.max(3,ink.width/280);c.lineCap=c.lineJoin='round';c.beginPath();c.moveTo(e.clientX-r.left,e.clientY-r.top);c.lineTo(e.clientX-r.left+.1,e.clientY-r.top);c.stroke();
        ink.onpointermove=ev=>{c.lineTo(ev.clientX-r.left,ev.clientY-r.top);c.stroke();c.beginPath();c.moveTo(ev.clientX-r.left,ev.clientY-r.top);};
        ink.onpointerup=ink.onpointercancel=()=>{ink.onpointermove=null;};};};
    const setTool=t=>{tool=tool===t?null:t;ov.classList.toggle('tpen',tool==='pen');ov.classList.toggle('tlaser',tool==='laser');
      ov.querySelectorAll('.shtb [data-k=pen]').forEach(b=>b.classList.toggle('on',tool==='pen'));ov.querySelectorAll('.shtb [data-k=laser]').forEach(b=>b.classList.toggle('on',tool==='laser'));
      if(tool==='pen')mkInk();};
    const api={set:n=>{n=Math.max(0,Math.min(slides.length-1,n));let q=order.indexOf(n);if(q<0){order.splice(p+1,0,n);q=p+1;}leave();p=q;i=n;paint();},end:close};
    const act=k=>{
      if(k==='rotate')scr.rotate().catch(()=>{});
      else if(k==='next')next();else if(k==='prev')prev();else if(k==='end')close();
      else if(k==='pen')setTool('pen');else if(k==='laser')setTool('laser');else if(k==='erase'){dropInk();if(tool==='pen')mkInk();}else if(k==='blk')blank('#000');
      else if(k==='pause'){paused=!paused;if(paused)acc+=(performance.now()-t0)/1000;else t0=performance.now();
        const b=rb.querySelector('[data-k=pause]');b.textContent=paused?'▶':'⏸';b.title=paused?'Lanjutkan':'Jeda';if(mr){try{paused?mr.pause():mr.resume();}catch{}}}
      else if(k==='repeat'){nrStop(true);resetT();paused=false;const b=rb.querySelector('[data-k=pause]');b.textContent='⏸';box=null;paint(1);}
    };
    ov.onclick=e=>{
      const kb=e.target.closest&&e.target.closest('[data-k]');if(kb){act(kb.dataset.k);return;}
      const a=e.target.closest&&e.target.closest('a[href]');if(a){e.preventDefault();if(/^https?:/i.test(a.href))open(a.href,'_blank','noopener');return;}
      if(e.target.closest&&e.target.closest('.med video,.med audio,.med iframe')){const m=e.target.closest('video,audio');if(m&&!ss.mediaCtrl){if(m.paused)m.play();else m.pause();}return;}
      if(tool==='pen')return;
      const el=e.target.closest&&e.target.closest('.ob[data-lk]'),ob=el&&slides[i].objs.find(x=>x.id===el.dataset.id);if(ob&&runLink(ob.link,i,api))return;
      if(rec){next();return;}if(kiosk)return;if(getTr(slides[i]).click)next();};
    ov.onmousemove=e=>{ov.classList.add('mv');clearTimeout(mvT);mvT=setTimeout(()=>ov.classList.remove('mv'),2500);
      if(tool==='laser'){const r=ov.getBoundingClientRect();lz.style.left=e.clientX-r.left+'px';lz.style.top=e.clientY-r.top+'px';}};
    ov.onkeydown=e=>{
      const k=e.key,kl=k.toLowerCase();
      if(k==='Escape'){if(tool)setTool(tool);else if(cv)cvOff();else close();return;}
      if(kiosk)return;
      if(!rec){
        if(e.ctrlKey&&kl==='p'){e.preventDefault();setTool('pen');return;}
        if(e.ctrlKey&&kl==='l'){e.preventDefault();setTool('laser');return;}
        if(e.ctrlKey&&kl==='a'){e.preventDefault();if(tool)setTool(tool);return;}
        if(!e.ctrlKey&&!e.metaKey&&!e.altKey){
          if(kl==='e'){dropInk();if(tool==='pen')mkInk();return;}
          if(kl==='b'||k==='.'){blank('#000');return;}
          if(kl==='w'||k===','){blank('#fff');return;}
          if(k==='Home'){e.preventDefault();goTo(0);return;}
          if(k==='End'){e.preventDefault();goTo(order.length-1);return;}}}
      if(['ArrowRight','ArrowDown','PageDown',' ','Enter'].includes(k)){e.preventDefault();next();}
      else if(['ArrowLeft','ArrowUp','PageUp','Backspace'].includes(k)){e.preventDefault();prev();}};
    const t00=Date.now();
    const tick=setInterval(()=>{
      if(rb){rb.querySelector('.rt').textContent=fmtT(elapsed());rb.querySelector('.rtt').textContent=fmtT(Object.keys(T).reduce((s,x)=>s+(+x===i?0:T[x]),0)+elapsed());}
      if(side)side.querySelector('.pvt').textContent=fmtT((Date.now()-t00)/1000);},250);
    paint(1);ov.focus();addEventListener('resize',rs);
    ov.addEventListener('endshow',close);
    if(scr){scr.enter().catch(()=>{});ov.onmousemove({clientX:0,clientY:0});}   /* tombol terlihat sebentar di awal */
    else if(!win&&ov.requestFullscreen){
      const sc=ss.monitor!=='auto'&&ss.monitor!=='main'?scrList[+ss.monitor]:null;
      Promise.resolve().then(()=>ov.requestFullscreen(sc?{screen:sc}:undefined)).then(()=>document.addEventListener('fullscreenchange',fc)).catch(()=>{});}
  }
  function printAll(){
    sync();const d=document.createElement('div');d.className='pp-print';
    d.innerHTML=slides.map(s=>`<div class="pg"${s.bg?` style="background:${s.bg}"`:''}>${s.objs.map(o=>obHTML(o,false)).join('')}</div>`).join('');document.body.appendChild(d);
    const done=()=>{d.remove();removeEventListener('afterprint',done);};addEventListener('afterprint',done);setTimeout(()=>{print();},50);
  }

  /* ===== berkas .pptx ===== */
  const PH={title:'Klik untuk menambahkan judul',sub:'Klik untuk menambahkan subjudul',body:'Klik untuk menambahkan teks'};
  /* ===== penanda perubahan, konfirmasi, draf otomatis ===== */
  let saved=null,pending=null,drafted=null,off=true,chkT=0,queue=Promise.resolve(),warned=false;   /* off: draf belum boleh ditulis */
  const child=(()=>{try{return !!window.opener&&window.opener.location.hash==='#ppt';}catch(e){return false;}})();   /* "Jendela Baru" hanya salinan: jangan sentuh draf */
  const normHTML=h=>{const t=document.createElement('template');t.innerHTML=h||'';return t.content.textContent.trim()||t.content.querySelector('table')?t.innerHTML:'';};
  /* isi presentasi saat ini, termasuk ketikan yang belum masuk model; model tidak diubah */
  function content(){
    const live=view==='normal';
    return slides.map((s,i)=>{const here=live&&i===cur;
      return Object.assign({},s,{notes:normHTML(here?notes.innerHTML:s.notes),objs:s.objs.map(o=>{const t=here&&stg.querySelector(`.ob[data-id="${o.id}"] .tx`);
        return Object.assign({},o,{html:normHTML(t?t.innerHTML:o.html)});})});});
  }
  /* rv/cid hanya penanda internal; nomor slide & tanggal otomatis berubah sendiri */
  const sig=l=>JSON.stringify(l.map(s=>Object.assign({},s,{rv:undefined,cid:undefined,objs:s.objs.map(o=>o.auto||o.hf==='num'?Object.assign({},o,{html:''}):o)})),
    (k,v)=>{if(k==='img'&&typeof v==='string'){let i=imgReg.get(v);if(i==null){i=imgList.push(v)-1;imgReg.set(v,i);}return '@img'+i;}return v;});
  const idb=(mode,fn)=>new Promise((ok,no)=>{const q=indexedDB.open('alethra-ppt',1);
    q.onupgradeneeded=()=>q.result.createObjectStore('d');q.onerror=()=>no(q.error);
    q.onsuccess=()=>{const db=q.result,t=db.transaction('d',mode),r=fn(t.objectStore('d'));
      t.oncomplete=()=>{db.close();ok(r.result);};t.onerror=t.onabort=()=>{db.close();no(t.error);};};});
  const DK='draft'+(root.dataset.slot||''); /* tiap dokumen terbuka punya draf sendiri */
  const draft=(mode,fn)=>child?queue:queue=queue.then(()=>idb(mode,fn)).catch(()=>{if(!warned){warned=true;toast('Draf otomatis tidak bisa disimpan');}});
  const dropDraft=()=>{drafted=null;draft('readwrite',s=>s.delete(DK));};
  const flag=d=>$('.fn').classList.toggle('dirty',d);
  function writeDraft(list,key){
    if(key===drafted)return;drafted=key;
    /* berkas video/audio/narasi berupa blob: hilang saat aplikasi ditutup, jadi tidak bisa ikut draf */
    const gone=m=>m&&/^blob:/.test(m.src||'');let lost=0;
    const data=list.map(s=>{const n=Object.assign({},s,{objs:s.objs.filter(o=>!(gone(o.media)&&++lost))});if(gone(n.narr)){delete n.narr;lost++;}return n;});
    const d={name,cur,slides:JSON.parse(JSON.stringify(data)),lost,at:Date.now()};
    draft('readwrite',s=>s.put(d,DK));
  }
  function check(){
    clearTimeout(chkT);chkT=0;if(off||saved===null)return false;
    const list=content(),key=sig(list),dirty=key!==saved;flag(dirty);
    if(dirty)writeDraft(list,key);else if(drafted!==null)dropDraft();
    return dirty;
  }
  const mark=()=>{saved=sig(content());off=false;flag(false);dropDraft();};
  /* dialog yang tidak bisa ditutup dengan mengetuk latar */
  function ask(msg,buttons){
    const bg=document.createElement('div');bg.className='dlgbg';
    bg.innerHTML='<div class="dlg" role="alertdialog"><div class="am"></div><div class="bt" style="flex-wrap:wrap"></div></div>';
    bg.querySelector('.am').textContent=msg;
    buttons.forEach(([l,fn,pri])=>{const b=document.createElement('button');b.textContent=l;if(pri)b.className='pri';b.onclick=()=>{bg.remove();if(fn)fn();};bg.querySelector('.bt').appendChild(b);});
    pp.appendChild(bg);bg.querySelector('button').focus({preventScroll:true});
  }
  function guard(next){
    fm.hidden=true;if(!check())return next();
    ask('Perubahan pada presentasi ini belum disimpan.',[['Batal'],['Buang perubahan',next],['Simpan dulu',savePptx,1]]);
  }
  function restoreDraft(d){
    slides=d.slides;cur=Math.min(d.cur||0,slides.length-1);let mx=0;
    slides.forEach(s=>s.objs.forEach(o=>{const k=parseInt(String(o.id).replace(/\D/g,''),10);if(k>mx)mx=k;}));if(mx>=uid)uid=mx+1;
    sel=[];hist=[];hi=-1;name=d.name;setName();if(slides.some(x=>x.bgf||x.objs.some(o=>o.gf)))lib('jszip',()=>window.JSZip).then(()=>lib('pptxio',()=>window.PptxIO)).then(()=>{draw();thumbs();});draw();thumbs();notes.innerHTML=S0().notes||'';commit();
    saved='';off=false;check();
  }
  /* ukuran slide dipilih saat membuat presentasi baru */
  function pickSize(done,cancel){
    const make=w=>()=>{W=w;hfs.all=0;customShows=[];slides=[mkSlide('title')];cur=0;sel=[];name='Presentasi1.pptx';setName();hist=[];hi=-1;draw();fit();thumbs();notes.innerHTML='';commit();if(done)done();};
    ask('Pilih ukuran slide untuk presentasi baru',[['16:9 (layar lebar)',make(1280),1],['4:3 (standar)',make(960)]].concat(cancel?[['Batal']]:[]));
  }
  async function begin(){
    const d=child?null:await idb('readonly',s=>s.get(DK)).catch(()=>null);
    const go=async()=>{mark();if(opts.file)await openFile(opts.file);else if(!child)pickSize(mark);};
    if(!d||!root.isConnected)return go();
    Loader.hide();ask(`Ada draf belum disimpan: "${d.name}" (${new Date(d.at).toLocaleString('id-ID')}).`+(d.lost?` ${d.lost} video/audio/narasi tidak bisa dipulihkan.`:''),
      [['Pulihkan',()=>restoreDraft(d),1],['Buang draf',go]]);
  }
  const alive=()=>{if(root.isConnected)return true;check();off=true;clearInterval(watch);mo.disconnect();
    removeEventListener('office:done',gDone);removeEventListener('pagehide',flush);removeEventListener('beforeunload',unload);document.removeEventListener('visibilitychange',flush);return false;};
  const gDone=e=>{if(alive()&&pending&&e.detail===pending.fn){saved=pending.key;pending=null;check();}},
    flush=()=>{if(alive())check();},unload=e=>{if(alive()&&check()){e.preventDefault();e.returnValue='';}};
  const soon=()=>{if(!chkT)chkT=setTimeout(check,800);};
  const mo=new MutationObserver(soon);mo.observe(pp,{subtree:true,childList:true,characterData:true,attributes:true});
  addEventListener('office:done',gDone);addEventListener('pagehide',flush);addEventListener('beforeunload',unload);document.addEventListener('visibilitychange',flush);
  const watch=setInterval(alive,1000);
  const st0=document.createElement('style');st0.textContent='.pp .fn.dirty::before{content:"\\25CF  "}';root.appendChild(st0);

  /* urutan animasi dari berkas (id bentuk asli -> id objek editor) */
  const anPick=(s,objs)=>{const r={};if(s.order)r.ao=s.order.map(sid=>(objs.find(o=>o.sid===sid)||{}).id).filter(Boolean);if(s.tm)r.tm=s.tm;return r;};
  function openFile(file){return Loader.run(file.name,'ppt',()=>openRaw(file));}
  async function openRaw(file){
    if(!/\.pptx$/i.test(file.name))return toast('Hanya berkas .pptx yang bisa dibuka');
    try{
      await lib('jszip',()=>window.JSZip);await lib('pptxio',()=>window.PptxIO);
      const buf=await file.arrayBuffer(),r=await PptxIO.read(buf,window.JSZip,(i,n)=>Loader.progress(i,n,'slide'));
      /* diperiksa sebelum isi dipasang: berkas yang tidak bisa disimpan utuh tidak pernah memakai nama aslinya */
      const lost=await OfficeNative.lossy(buf,'pptx',window.JSZip);
      if(r.warn.anim)lost.push('sebagian animasi');
      if(r.warn.media)lost.push('gambar (format tidak didukung)');
      if(r.warn.smart)lost.push('SmartArt yang tidak punya gambar cadangan');
      if(r.warn.other&&!lost.some(x=>/SmartArt/.test(x)||x==='objek tersemat'))lost.push('objek lain');
      const target=lost.length?OfficeNative.copyName(file.name,'pptx'):file.name;
      slides=r.slides.map(s=>{const n={layout:s.layout,notes:s.notes||'',objs:s.objs.map(o=>mk(o.k==='ph'?Object.assign({},o,{ph:PH[o.role]||PH.body}):o))};
        n.cw=s.cw;if(s.bg)n.bg=s.bg;if(s.bgf)n.bgf=s.bgf;Object.assign(n,anPick(s,n.objs));if(s.tr)n.tr=s.tr;if(s.hid)n.hid=1;if(s.sec!=null)n.sec=s.sec;return n;});
      themeOn=false;customShows=[];cur=0;sel=[];lastR=null;name=target;setName();hist=[];hi=-1;
      draw();thumbs();notes.innerHTML=S0().notes||'';commit();mark();
      toast('Dibuka: '+file.name);
      if(lost.length)ask(`Sebagian isi "${file.name}" belum didukung dan tidak akan ikut tersimpan: ${lost.join(', ')}. Agar berkas asli aman, hasil simpan menjadi berkas baru "${target}".`,[['Mengerti',null,1]]);
    }catch(e){Loader.fail(e.message||String(e));toast('Tidak bisa membuka berkas: '+e.message,6000);}
  }
  async function savePptx(){
    try{
      sync();const key=sig(content());toast('Menyiapkan .pptx…',60000);
      await lib('jszip',()=>window.JSZip);await lib('pptx',()=>window.PptxGenJS);await lib('pptxio',()=>window.PptxIO);
      const blob=await PptxIO.write({name,slides:await bakeAll()},window.PptxGenJS,window.JSZip);
      const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=/\.pptx$/i.test(name)?name:name+'.pptx';
      pending={fn:a.download,key};document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),1000);
      /* di Android, simpan baru dianggap berhasil setelah office:done (dialog nama bisa dibatalkan) */
      if(!(window.OfficeNative&&OfficeNative.isNative)){saved=key;pending=null;check();}
      const nm=slides.reduce((c,s)=>c+s.objs.filter(o=>o.media).length,0),nx=slides.reduce((c,s)=>c+s.objs.filter(o=>o.img&&!/^data:/.test(o.img)).length,0);
      toast('Tersimpan: '+a.download+(nm?' — '+nm+' video/audio tidak ikut tersimpan':'')+(nx?' — '+nx+' gambar online tidak ikut tersimpan':'')+(slides.some(x=>x.narr)?' — narasi tidak ikut tersimpan':''),nm||nx||slides.some(x=>x.narr)?7000:3000);
    }catch(e){toast('Gagal menyimpan: '+e.message,6000);}
  }
  fin.addEventListener('change',()=>{const f=fin.files[0];fin.value='';if(f)openFile(f);});

  /* ===== aksi ===== */
  /* dropdown ribbon: label tombol selalu mengikuti <select> tersembunyi (apa pun yang mengubah .value / .selectedIndex) */
  (function(){
    const P=HTMLSelectElement.prototype,dv=Object.getOwnPropertyDescriptor(P,'value'),di=Object.getOwnPropertyDescriptor(P,'selectedIndex');
    $$('.ddw select').forEach(sl=>{
      const lab=()=>{const v=root.querySelector(`.dd[data-dd="${sl.dataset.s}"] .v`);if(v){const o=sl.options[sl.selectedIndex];v.textContent=o?o.text.replace(/\s*▾\s*$/,''):'';}};
      Object.defineProperty(sl,'value',{configurable:true,get(){return dv.get.call(sl);},set(x){dv.set.call(sl,x);lab();}});
      Object.defineProperty(sl,'selectedIndex',{configurable:true,get(){return di.get.call(sl);},set(x){di.set.call(sl,x);lab();}});
      sl.addEventListener('change',lab);lab();
    });
  })();
  const PPAL=[['#000000','#434343','#666666','#999999','#b7b7b7','#cccccc','#d9d9d9','#efefef','#f3f3f3','#ffffff'],['#980000','#ff0000','#ff9900','#ffff00','#00ff00','#00ffff','#4a86e8','#0000ff','#9900ff','#ff00ff'],['#e6b8af','#f4cccc','#fce5cd','#fff2cc','#d9ead3','#d0e0e3','#c9daf8','#cfe2f3','#d9d2e9','#ead1dc'],['#dd7e6b','#ea9999','#f9cb9c','#ffe599','#b6d7a8','#a2c4c9','#a4c2f4','#9fc5e8','#b4a7d6','#d5a6bd'],['#a61c00','#cc0000','#e69138','#f1c232','#6aa84f','#45818e','#3c78d8','#3d85c6','#674ea7','#a64d79']];
  const ckMark=on=>`<b style="width:14px;display:inline-block">${on?'✓':''}</b>`;
  function openDD(btn){
    const n=btn.dataset.dd,sl=$(`[data-s=${n}]`);if(!sl)return;if(n==='shmon')loadScreens();
    const rs=sl.hasAttribute('data-r'),cur=sl.selectedIndex;
    const items=[...sl.options].map((o,i)=>rs&&i===0?null:[n==='font'?`<span style="font-family:'${o.text}'">${o.text}</span>`:o.text,`dd:${n}:${i}`,ckMark(!rs&&i===cur)]).filter(Boolean);
    const r=btn.getBoundingClientRect();pop(items,r.left,r.bottom);
  }
  function openCK(btn){
    const items=btn.dataset.ckm.split('|').map(x=>{const[t,k,nm]=x.split('=');const c=$(`[data-${t}="${k}"]`);return[nm,`ck:${t}=${k}`,ckMark(c&&c.checked)];});
    const r=btn.getBoundingClientRect();pop(items,r.left,r.bottom);
  }
  function openCP(el){
    const inp=el.querySelector('input');closePop();
    const m=document.createElement('div');m.className='pm pal';
    m.innerHTML=PPAL.map(r=>`<div class="pr">${r.map(c=>`<span class="sw" data-c="${c}" style="background:${c}" title="${c}"></span>`).join('')}</div>`).join('')+'<div class="mo" data-more="1">🎨 Warna lainnya…</div>';
    pp.appendChild(m);const r=el.getBoundingClientRect(),rr=pp.getBoundingClientRect();
    m.style.left=Math.max(0,Math.min(r.left-rr.left,rr.width-m.offsetWidth-4))+'px';m.style.top=Math.max(0,Math.min(r.bottom-rr.top,rr.height-m.offsetHeight-4))+'px';
    m.addEventListener('click',e=>{const b=e.target.closest('[data-c],[data-more]');if(!b)return;closePop();
      if(b.dataset.c){inp.value=b.dataset.c;inp.dispatchEvent(new Event('change',{bubbles:true}));}else inp.click();});
  }
  function panduan(){
    const cur=$$('[data-pane]').find(p=>!p.hidden),tab=cur?cur.dataset.pane:'home',rows=[],seen=new Set();
    const add=(box,pane)=>box.querySelectorAll('button[data-a],button[data-m],button[data-dd],button[data-ckm],input[data-s]:not([type=checkbox]),input[data-s=shpv],input[data-n],input[data-vc]').forEach(b=>{
      const d=b.dataset,full=d.a||(d.m&&'m:'+d.m)||d.dd||(d.ckm&&'ckm:'+b.title)||d.s||d.n||'vc:'+d.vc;
      const key=PANDUAN[full]?full:full.split(':')[0],txt=PANDUAN[key];
      if(!txt||seen.has(pane+key))return;seen.add(pane+key);
      const host=b.closest('label,.clr')||b,svg=b.querySelector('svg')||host.querySelector('svg');
      const nm=PANDUAN_NAMA[key]||(b.title||host.title||b.textContent.trim()).replace(/<br>/g,' ').replace(/ ▾$/,'');
      rows.push(`<div class="pg-row" data-p="${pane}"${pane===tab?'':' hidden'}><i>${svg?svg.outerHTML:''}</i><div><b>${esc(nm)}</b><br>${txt}</div></div>`);});
    $$('[data-pane]').forEach(p=>add(p,p.dataset.pane));add($('.qat'),tab);
    const bg=dlg('Panduan menu','<input type="text" class="cari" placeholder="Cari menu di semua tab…"><div class="pg-list">'+rows.join('')+'</div>',[['Tutup',null,true]]);
    const box=bg.querySelector('.cari');box.blur();
    box.addEventListener('keydown',e=>{if(e.key!=='Escape')e.stopPropagation();if(e.key==='Enter')box.blur();});
    box.addEventListener('input',()=>{const q=box.value.trim().toLowerCase(),shown=new Set();
      bg.querySelectorAll('.pg-row').forEach(r=>{const t=r.textContent;r.hidden=q?!t.toLowerCase().includes(q)||shown.has(t):r.dataset.p!==tab;if(q&&!r.hidden)shown.add(t);});});
  }
  const acts={
    panduan,
    dd:v=>{const j=v.indexOf(':'),sl=$(`[data-s=${v.slice(0,j)}]`);if(!sl)return;sl.selectedIndex=+v.slice(j+1);sl.dispatchEvent(new Event('change',{bubbles:true}));},
    ck:v=>{const[t,k]=v.split('=');const c=$(`[data-${t}="${k}"]`);if(!c)return;c.checked=!c.checked;c.dispatchEvent(new Event('change',{bubbles:true}));},
    menu(){fm.hidden=!fm.hidden;},
    new(){pickSize(null,true);},
    open(){guard(()=>fin.click());},
    save:savePptx,
    print:printAll,home(){guard(()=>{off=true;dropDraft();opts.onHome&&opts.onHome();});},undo,redo,
    showfirst(){show();},show(){show(cur);},
    cut(){if(selectedText()){target(()=>document.execCommand('cut'));}else if(copyObjs()){delSel();}},
    copy(){if(selectedText()){target(()=>document.execCommand('copy'));}else if(!copyObjs())toast('Pilih teks atau objek untuk disalin');},
    async paste(){
      if(hasRange()){try{const t=await navigator.clipboard.readText();target(()=>document.execCommand('insertText',false,t));}catch{toast('Gunakan Ctrl+V untuk menempel');}return;}
      if(!pasteObjs())toast('Tidak ada yang ditempel');
    },
    async pastetext(){try{const t=await navigator.clipboard.readText();if(hasRange())target(()=>document.execCommand('insertText',false,t));else addObj(mk({k:'tb',x:Math.round((W-480)/2),y:300,w:480,h:60,html:'<div>'+esc(t)+'</div>'}),false);}catch{toast('Gunakan Ctrl+Shift+V untuk menempel');}},
    painter(){const f=fmtNow();if(!f)return toast('Pilih teks atau objek sumber format');painting=f;stg.classList.add('paint');toast('Pilih teks atau objek untuk menerapkan format');},
    newslide:newSlide,
    layout(l){sync();applyLayout(S0(),l,false);sel=[];draw();commit();},
    reset(){sync();applyLayout(S0(),S0().layout,true);sel=[];draw();commit();},
    section:secOp,
    grow(){const n=SIZES.find(s=>s>curSize());if(n)target(()=>spanStyle('fontSize',n+'pt'),true);},
    shrink(){const n=[...SIZES].reverse().find(s=>s<curSize());if(n)target(()=>spanStyle('fontSize',n+'pt'),true);},
    tshadow(){const sh=getComputedStyle(hasRange()?lastTx:(elOf(sel[0])||stg).querySelector('.tx')||stg).textShadow;target(()=>spanStyle('textShadow',sh&&sh!=='none'&&$('[data-a=tshadow]').classList.contains('on')?'none':'2px 2px 3px rgba(0,0,0,.45)'),true);},
    shape(id){drawing=id;stg.classList.add('draw');toast('Seret pada slide untuk menggambar (Esc untuk batal)');},
    arrange,smart,
    qs(i){const q=QS[i][1];forObjs(o=>{o.fill=q.fill;o.stroke=q.stroke;o.sw=q.sw;o.ts.color=q.color;});},
    nofill(){forObjs(o=>o.fill='');},
    find:showFind,replace:showFind,fnext:findNext,fclose(){fd.hidden=true;},
    frep(){const s=getSelection();if(s.toString().toLowerCase()===f1.value.toLowerCase()&&txOf(s.anchorNode)){document.execCommand('insertText',false,f2.value);commit();fk--;}findNext();},
    frall:replaceAll,
    selall(){if(hasRange()){lastTx.focus();const r=document.createRange();r.selectNodeContents(lastTx);const s=getSelection();s.removeAllRanges();s.addRange(r);}else{sel=objs().map(o=>o.id);decorate();stg.focus();}},
    selnone(){sel=[];lastR=null;getSelection().removeAllRanges();decorate();},
    notes(e){notes.hidden=!notes.hidden;$$('[data-a=notes]').forEach(b=>b.classList.toggle('on',!notes.hidden));if(view==='normal')fit();},
    comments(){toast('Komentar akan tersedia di menu TINJAU');},
    vnormal(){view='normal';$('.thumbs').hidden=false;$('.ws').hidden=false;sorter.hidden=true;$$('.vb').forEach(b=>b.classList.toggle('on',b.dataset.a==='vnormal'));draw();fit();},
    vsorter(){commit();view='sorter';$('.thumbs').hidden=true;$('.ws').hidden=true;sorter.hidden=false;$$('.vb').forEach(b=>b.classList.toggle('on',b.dataset.a==='vsorter'));thumbs();},
    zoom(v){autoFit=false;setScale(+v/100);},zoomd(d){autoFit=false;setScale(Math.min(2,Math.max(.1,scale+(+d)/100)));},fit(){autoFit=true;fit();}
  };
  const sels={
    font:v=>target(()=>document.execCommand('fontName',false,v)),
    size:v=>target(()=>spanStyle('fontSize',v+'pt'),true),
    color:v=>target(()=>document.execCommand('foreColor',false,v)),
    spc:v=>v!==''&&target(()=>spanStyle('letterSpacing',v+'px'),true),
    case:changeCase,
    lh:v=>v&&forObjs(o=>o.ts.lh=+v),
    dir:v=>v&&forObjs(o=>o.vert=v),
    cols:v=>forObjs(o=>o.cols=+v),
    anchor:v=>v&&forObjs(o=>o.anchor=v),
    sfill:v=>forObjs(o=>o.fill=v),
    sline:v=>forObjs(o=>{o.stroke=v;if(!o.sw)o.sw=1;}),
    sw:v=>forObjs(o=>{o.sw=+v;if(!o.stroke)o.stroke='#41719c';}),
    dash:v=>forObjs(o=>{o.dash=v;if(!o.stroke)o.stroke='#41719c';}),
    sfx:v=>v&&forObjs(o=>o.fx=v==='none'?'':v)
  };

  /* ===== tab SISIPKAN ===== */
  let drawVert=false,hfs={date:0,auto:1,fmt:0,dtxt:'',num:0,foot:0,ftxt:'',notitle:0,all:0},recorder=null;
  const DF=[{weekday:'long',day:'numeric',month:'long',year:'numeric'},{day:'2-digit',month:'2-digit',year:'numeric'},{day:'numeric',month:'long',year:'numeric'},
    {day:'numeric',month:'short',year:'numeric'},'iso',{day:'numeric',month:'long',year:'numeric',hour:'2-digit',minute:'2-digit'},{hour:'2-digit',minute:'2-digit'}];
  const p2=n=>String(n).padStart(2,'0');
  const fmtDate=(f,d)=>DF[f]==='iso'?`${d.getFullYear()}-${p2(d.getMonth()+1)}-${p2(d.getDate())}`:d.toLocaleString('id-ID',DF[f]);
  /* nomor slide & tanggal otomatis ikut diperbarui */
  function renumber(){const now=new Date();slides.forEach((s,i)=>s.objs.forEach(o=>{
    if(o.hf==='num')o.html='<div>'+(i+1)+'</div>';else if(o.auto)o.html='<div>'+esc(fmtDate(o.fmt||0,now))+'</div>';}));}
  function updDis(){$$('[data-need]').forEach(b=>{const n=b.dataset.need;b.disabled=!(n==='text'?hasRange():n==='link'?(selectedText()||sel.length>0):sel.length>0);});}

  /* dialog sederhana */
  function dlg(title,body,buttons){
    const bg=document.createElement('div');bg.className='dlgbg';
    bg.innerHTML=`<div class="dlg" role="dialog" aria-label="${esc(title)}"><h3>${title}</h3>${body}<div class="bt"></div></div>`;
    const close=()=>bg.remove();
    buttons.forEach(([l,fn,pri])=>{const b=document.createElement('button');b.textContent=l;if(pri)b.className='pri';b.onclick=()=>{if(!fn||fn(bg)!==false)close();};bg.querySelector('.bt').appendChild(b);});
    bg.addEventListener('mousedown',e=>{if(e.target===bg)close();if(e.target.closest('button'))e.preventDefault();});
    bg.addEventListener('keydown',e=>{if(e.key==='Escape'){e.stopPropagation();close();}});
    pp.appendChild(bg);const f=bg.querySelector('input[type=text],select,button');if(f)f.focus({preventScroll:true});return bg;
  }
  const pick=(accept,multi)=>new Promise(ok=>{const i=document.createElement('input');i.type='file';i.accept=accept;i.multiple=!!multi;i.hidden=true;pp.appendChild(i);
    i.onchange=()=>{const f=[...i.files];i.remove();ok(f);};i.addEventListener('cancel',()=>{i.remove();ok([]);});i.click();});
  const readFile=(f,as)=>new Promise((ok,err)=>{const r=new FileReader();r.onload=()=>ok(r.result);r.onerror=()=>err(r.error);as==='text'?r.readAsText(f):r.readAsDataURL(f);});
  const loadImg=src=>new Promise((ok,err)=>{const i=new Image();i.onload=()=>ok(i);i.onerror=()=>err(new Error('Gambar tidak dapat dimuat'));i.src=src;});
  async function shrink(src){                       // perkecil gambar >1600px agar ringan
    const im=await loadImg(src),w=im.naturalWidth||400,h=im.naturalHeight||300,k=Math.min(1,1600/Math.max(w,h));
    if(k===1||/^data:image\/(svg|gif)/.test(src))return{src,w,h};
    const c=document.createElement('canvas');c.width=Math.round(w*k);c.height=Math.round(h*k);c.getContext('2d').drawImage(im,0,0,c.width,c.height);
    return{src:c.toDataURL(/^data:image\/png/.test(src)?'image/png':'image/jpeg',.9),w,h};
  }
  const picObj=(r,mw,mh)=>{const k=Math.min(1,mw/r.w,mh/r.h),w=Math.max(8,Math.round(r.w*k)),h=Math.max(8,Math.round(r.h*k));
    return mk({k:'sh',shape:'rect',img:r.src,x:Math.round((W-w)/2),y:Math.round((H-h)/2),w,h,html:''});};
  const addPic=r=>addObj(picObj(r,900,520),false);
  const addMedia=m=>addObj(mk({k:'tb',x:m.type==='audio'?490:240,y:m.type==='audio'?320:130,w:m.type==='audio'?300:800,h:m.type==='audio'?70:450,media:m,html:''}),false);
  function insText(t,props){
    if(hasRange())target(()=>document.execCommand('insertText',false,t));
    else addObj(mk(Object.assign({k:'tb',x:340,y:300,w:600,h:70,html:'<div>'+esc(t)+'</div>'},props)),false);
  }

  /* tabel */
  function tableHTML(r,c,data){
    let h='<table>';
    for(let i=0;i<r;i++){h+='<tr>';for(let j=0;j<c;j++){const hd=i===0,bg=hd?'#5b9bd5':(i%2?'#cfd5ea':'#e9ebf5');
      h+=`<td style="background:${bg};color:${hd?'#ffffff':'#000000'};${hd?'font-weight:700;':''}">${data?esc((data[i]&&data[i][j])||''):'<br>'}</td>`;}h+='</tr>';}
    return h+'</table>';
  }
  function insertTable(r,c,data){
    r=Math.max(1,Math.min(12,r|0));c=Math.max(1,Math.min(10,c|0));const w=Math.min(1104,c*200),h=r*46;
    const o=mk({k:'tb',x:Math.round((W-w)/2),y:Math.max(30,Math.round((H-h)/2)),w,h,html:tableHTML(r,c,data),ts:{size:18}});
    addObj(o,false);
    const td=elOf(o.id)&&elOf(o.id).querySelector('td');
    if(td&&!data){const t=td.closest('.tx');t.focus({preventScroll:true});const rg=document.createRange();rg.selectNodeContents(td);rg.collapse(true);const g=getSelection();g.removeAllRanges();g.addRange(rg);}
  }
  function tablePicker(btn){
    closePop();const m=document.createElement('div');m.className='pm tbg';let g='';
    for(let i=0;i<80;i++)g+=`<i data-r="${Math.floor(i/10)+1}" data-c="${i%10+1}"></i>`;
    m.innerHTML=`<div class="lb">Sisipkan Tabel</div><div class="gr">${g}</div><hr><button data-tb="dlg">${PX.table}<span>Sisipkan Tabel…</span></button>`;
    pp.appendChild(m);const rr=pp.getBoundingClientRect(),br=btn.getBoundingClientRect();
    m.style.left=Math.max(0,Math.min(br.left-rr.left,rr.width-m.offsetWidth-4))+'px';m.style.top=Math.max(0,Math.min(br.bottom-rr.top,rr.height-m.offsetHeight-4))+'px';
    const cells=[...m.querySelectorAll('i')],lb=m.querySelector('.lb');
    m.addEventListener('mouseover',e=>{const i=e.target.closest('i');if(!i)return;const r=+i.dataset.r,c=+i.dataset.c;
      cells.forEach(x=>x.classList.toggle('on',+x.dataset.r<=r&&+x.dataset.c<=c));lb.textContent=c+' x '+r+' Tabel';});
    m.addEventListener('click',e=>{const i=e.target.closest('i');if(i){closePop();insertTable(+i.dataset.r,+i.dataset.c);return;}
      if(e.target.closest('[data-tb]')){closePop();tableDlg();}});
  }
  function tableDlg(){
    dlg('Sisipkan Tabel',`<label>Jumlah kolom (1–10): <input type="text" class="tc" value="5"></label><label>Jumlah baris (1–12): <input type="text" class="tr" value="4"></label>`,
      [['Batal'],['OK',bg=>{const c=parseInt(bg.querySelector('.tc').value,10),r=parseInt(bg.querySelector('.tr').value,10);
        if(!(c>=1&&r>=1)){toast('Masukkan angka yang valid');return false;}insertTable(r,c);},1]]);
  }
  const parseCSV=t=>{const rows=[];let r=[],c='',q=false;
    for(let i=0;i<t.length;i++){const ch=t[i];
      if(q){if(ch==='"'){if(t[i+1]==='"'){c+='"';i++;}else q=false;}else c+=ch;}
      else if(ch==='"')q=true;else if(ch===','||ch===';'||ch==='\t'){r.push(c);c='';}
      else if(ch==='\n'||ch==='\r'){if(ch==='\r'&&t[i+1]==='\n')i++;r.push(c);c='';rows.push(r);r=[];}else c+=ch;}
    if(c!==''||r.length){r.push(c);rows.push(r);}return rows.filter(r=>r.some(x=>x.trim()));};

  /* bagan (digambar sebagai SVG lalu dijadikan gambar PNG agar ikut tersimpan di .pptx) */
  const CHARTS={col:'Kolom',bar:'Batang',line:'Garis',pie:'Pai'};
  function chartSVG(t,d,w,h){
    const P=['#5b9bd5','#ed7d31','#a5a5a5','#ffc000','#4472c4','#70ad47','#255e91','#9e480e','#636363','#997300','#264478','#43682b'];
    const F='font-family="Calibri,Carlito,Arial,sans-serif" font-size="22" fill="#595959"';
    const nice=v=>{if(v<=0)return 1;const p=Math.pow(10,Math.floor(Math.log10(v))),f=v/p;return(f<=1?1:f<=2?2:f<=5?5:10)*p;},fmt=v=>String(Math.round(v*100)/100);
    const n=d.length,max=Math.max(...d.map(x=>x[1]));
    let s=`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><rect width="${w}" height="${h}" fill="#fff"/>`;
    if(t==='pie'){
      const tot=d.reduce((a,x)=>a+x[1],0)||1,cx=w*.34,cy=h/2,r=Math.min(h/2-30,w*.3);let a0=-Math.PI/2;
      d.forEach((x,i)=>{const a=x[1]/tot*Math.PI*2,a1=a0+a;
        if(d.length===1)s+=`<circle cx="${cx}" cy="${cy}" r="${r}" fill="${P[0]}" stroke="#fff" stroke-width="2"/>`;
        else s+=`<path d="M${cx} ${cy}L${cx+r*Math.cos(a0)} ${cy+r*Math.sin(a0)}A${r} ${r} 0 ${a>Math.PI?1:0} 1 ${cx+r*Math.cos(a1)} ${cy+r*Math.sin(a1)}Z" fill="${P[i%P.length]}" stroke="#fff" stroke-width="2"/>`;
        if(x[1]/tot>.04){const am=a0+a/2;s+=`<text x="${cx+r*.66*Math.cos(am)}" y="${cy+r*.66*Math.sin(am)+7}" text-anchor="middle" ${F.replace('fill="#595959"','fill="#ffffff" font-weight="700"')}>${Math.round(x[1]/tot*100)}%</text>`;}
        a0=a1;});
      d.forEach((x,i)=>{const y=h/2-(n*34)/2+i*34+17;s+=`<rect x="${w*.7}" y="${y-13}" width="20" height="20" fill="${P[i%P.length]}"/><text x="${w*.7+30}" y="${y+4}" ${F}>${esc(x[0])}</text>`;});
      return s+'</svg>';
    }
    const top=nice(max),bar=t==='bar',m={l:bar?Math.min(240,30+Math.max(...d.map(x=>x[0].length))*11):70,r:40,t:30,b:bar?50:70},pw=w-m.l-m.r,ph=h-m.t-m.b;
    for(let i=0;i<=5;i++){const v=top*i/5;
      if(bar){const x=m.l+pw*i/5;s+=`<path d="M${x} ${m.t}V${m.t+ph}" stroke="#d9d9d9"/><text x="${x}" y="${m.t+ph+30}" text-anchor="middle" ${F}>${fmt(v)}</text>`;}
      else{const y=m.t+ph-ph*i/5;s+=`<path d="M${m.l} ${y}H${m.l+pw}" stroke="#d9d9d9"/><text x="${m.l-10}" y="${y+7}" text-anchor="end" ${F}>${fmt(v)}</text>`;}}
    if(t==='col'){const bw=pw/n;d.forEach((x,i)=>{const bh=ph*x[1]/top,bx=m.l+i*bw+bw*.18;
      s+=`<rect x="${bx}" y="${m.t+ph-bh}" width="${bw*.64}" height="${bh}" fill="${P[0]}"/><text x="${bx+bw*.32}" y="${m.t+ph-bh-8}" text-anchor="middle" ${F}>${fmt(x[1])}</text><text x="${m.l+i*bw+bw/2}" y="${m.t+ph+32}" text-anchor="middle" ${F}>${esc(x[0])}</text>`;});}
    else if(bar){const bh=ph/n;d.forEach((x,i)=>{const bw=pw*x[1]/top,by=m.t+i*bh+bh*.18;
      s+=`<rect x="${m.l}" y="${by}" width="${bw}" height="${bh*.64}" fill="${P[0]}"/><text x="${m.l+bw+8}" y="${by+bh*.32+7}" ${F}>${fmt(x[1])}</text><text x="${m.l-10}" y="${by+bh*.32+7}" text-anchor="end" ${F}>${esc(x[0])}</text>`;});}
    else{const st=pw/n,pts=d.map((x,i)=>[m.l+st*i+st/2,m.t+ph-ph*x[1]/top]);
      s+=`<polyline points="${pts.map(p=>p.join(',')).join(' ')}" fill="none" stroke="${P[0]}" stroke-width="5" stroke-linejoin="round"/>`;
      pts.forEach((p,i)=>{s+=`<circle cx="${p[0]}" cy="${p[1]}" r="8" fill="${P[0]}"/><text x="${p[0]}" y="${p[1]-16}" text-anchor="middle" ${F}>${fmt(d[i][1])}</text><text x="${p[0]}" y="${m.t+ph+32}" text-anchor="middle" ${F}>${esc(d[i][0])}</text>`;});}
    s+=bar?`<path d="M${m.l} ${m.t}V${m.t+ph}" stroke="#888"/>`:`<path d="M${m.l} ${m.t+ph}H${m.l+pw}" stroke="#888"/>`;
    return s+'</svg>';
  }
  async function addChart(t,d){
    const W2=900,H2=520,svg='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(chartSVG(t,d,W2,H2));
    try{const im=await loadImg(svg),c=document.createElement('canvas');c.width=W2*2;c.height=H2*2;const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.drawImage(im,0,0,c.width,c.height);
      addObj(picObj({src:c.toDataURL('image/png'),w:W2,h:H2},W2,H2),false);}
    catch(e){toast('Gagal membuat bagan: '+e.message,5000);}
  }
  function chartDlg(t){
    dlg('Sisipkan Bagan '+CHARTS[t],`<div>Data (format Label:Nilai, pisahkan dengan koma)</div><label><input type="text" class="cd" value="Kategori 1:4.3, Kategori 2:2.5, Kategori 3:3.5, Kategori 4:4.5"></label>`,
      [['Batal'],['OK',bg=>{
        const d=bg.querySelector('.cd').value.split(',').map(x=>{const i=x.lastIndexOf(':');return i<0?null:[x.slice(0,i).trim(),parseFloat(x.slice(i+1))];}).filter(x=>x&&x[0]&&isFinite(x[1])&&x[1]>=0).slice(0,12);
        if(!d.length){toast('Format data salah. Contoh: Jan:10, Feb:20, Mar:15 (nilai tidak boleh negatif)',5000);return false;}
        addChart(t,d);},1]]);
  }

  /* WordArt, persamaan, simbol */
  const WA=['color:#000000','color:#2f5597;text-shadow:3px 3px 3px rgba(0,0,0,.35)','color:#ed7d31;-webkit-text-stroke:1px #843c0c','color:#ffffff;-webkit-text-stroke:2px #2f5597',
    'color:#70ad47;text-shadow:2px 2px 0 #385723','color:#c00000;font-style:italic;text-shadow:0 0 8px rgba(192,0,0,.5)','color:#7030a0;-webkit-text-stroke:1px #3b1857','color:#ffc000;text-shadow:2px 2px 0 #7f6000'];
  const EQ=[['Luas Lingkaran','A = πr²'],['Teorema Pythagoras','a² + b² = c²'],['Rumus Kuadrat','x = (−b ± √(b² − 4ac)) / 2a'],['Teorema Binomial','(x + a)ⁿ = Σ [n! / (k!(n−k)!)] xᵏ aⁿ⁻ᵏ'],
    ['Identitas Euler','e^(iπ) + 1 = 0'],['Identitas Trigonometri','sin²θ + cos²θ = 1'],['Luas Segitiga','L = ½ × a × t'],['Volume Bola','V = (4/3)πr³']];
  const SYM={'Umum':'©®™§¶†‡•…‰′″°±×÷¼½¾µ¿¡«»‹›–—‘’“”','Panah':'←↑→↓↔↕↖↗↘↙⇐⇑⇒⇓⇔⇕↩↪↺↻➔➜➤','Matematika':'±×÷≠≈≤≥∞∑∏√∫∂∆∇∈∉∪∩⊂⊃⊆⊇∀∃∅∧∨¬≡∝∠⊥∥',
    'Huruf Yunani':'αβγδεζηθικλμνξοπρστυφχψωΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ','Mata Uang':'€£¥¢₹₩₽₺฿₫$¤₿','Bentuk':'★☆♠♣♥♦♪♫☀☁☂☎☑☒✓✔✗✘✚❤◆◇○●□■△▲▽▼'};
  function symbolDlg(){
    const cats=Object.keys(SYM),grid=c=>[...SYM[c]].map(ch=>`<button type="button" title="${ch}">${ch}</button>`).join('');
    const bg=dlg('Simbol',`<label>Kategori: <select class="sc">${cats.map(c=>`<option>${c}</option>`).join('')}</select></label><div class="sy">${grid(cats[0])}</div>`,[['Tutup',null,1]]);
    const sy=bg.querySelector('.sy');
    bg.querySelector('.sc').onchange=e=>{sy.innerHTML=grid(e.target.value);};
    sy.addEventListener('click',e=>{const b=e.target.closest('button');if(b)insText(b.textContent);});
  }

  /* header & footer, tanggal */
  function hfBuild(s,idx,h,now){
    s.objs=s.objs.filter(o=>!o.hf);
    if(h.notitle&&s.layout==='title')return;
    const f=(kind,x,w,al,html,extra)=>mk(Object.assign({k:'tb',hf:kind,x,y:664,w,h:40,anchor:'m',html:'<div>'+html+'</div>',ts:{size:12,color:'#8b8b8b',align:al}},extra));
    if(h.date)s.objs.push(f('date',88,288,'left',esc(h.auto?fmtDate(h.fmt,now):h.dtxt),h.auto?{auto:1,fmt:h.fmt}:{}));
    if(h.foot)s.objs.push(f('foot',436,408,'center',esc(h.ftxt)));
    if(h.num)s.objs.push(f('num',904,288,'right',String(idx+1)));
  }
  function hfDialog(pre){
    const now=new Date(),h=Object.assign({},hfs,pre||{}),ck=v=>v?' checked':'';
    dlg('Header dan Footer',
      `<label><input type="checkbox" class="hd"${ck(h.date)}> Tanggal dan waktu</label>
       <div style="margin-left:24px"><label><input type="radio" name="hdm" value="auto"${ck(h.auto)}> Perbarui otomatis</label>
       <label style="margin-left:24px"><select class="hdf">${DF.map((f,i)=>`<option value="${i}"${h.fmt===i?' selected':''}>${esc(fmtDate(i,now))}</option>`).join('')}</select></label>
       <label><input type="radio" name="hdm" value="fix"${ck(!h.auto)}> Tetap</label><label style="margin-left:24px"><input type="text" class="hdt" value="${esc(h.dtxt)}"></label></div>
       <label><input type="checkbox" class="hn"${ck(h.num)}> Nomor slide</label>
       <label><input type="checkbox" class="hf"${ck(h.foot)}> Footer</label><label style="margin-left:24px"><input type="text" class="hft" value="${esc(h.ftxt)}"></label>
       <label><input type="checkbox" class="hs"${ck(h.notitle)}> Jangan tampilkan pada slide judul</label>`,
      [['Batal'],['Terapkan',bg=>hfApply(bg,false)],['Terapkan ke Semua',bg=>hfApply(bg,true),1]]);
  }
  function hfApply(bg,all){
    const q=s=>bg.querySelector(s);
    hfs={date:q('.hd').checked?1:0,auto:q('[name=hdm]:checked').value==='auto'?1:0,fmt:+q('.hdf').value,dtxt:q('.hdt').value,num:q('.hn').checked?1:0,foot:q('.hf').checked?1:0,ftxt:q('.hft').value,notitle:q('.hs').checked?1:0,all:all?1:0};
    sync();const now=new Date();(all?slides:[S0()]).forEach(s=>hfBuild(s,slides.indexOf(s),hfs,now));draw();commit();
    toast(all?'Header dan footer diterapkan ke semua slide':'Header dan footer diterapkan ke slide ini');
  }

  /* tindakan objek saat slide show */
  function runLink(l,i,api){
    if(!l)return false;
    const a=l.a;
    if(a==='url'&&/^https?:\/\//i.test(l.url||'')){open(l.url,'_blank','noopener');return true;}
    if(a==='next'){api.set(i+1);return true;}if(a==='prev'){api.set(i-1);return true;}
    if(a==='first'){api.set(0);return true;}if(a==='last'){api.set(slides.length-1);return true;}
    if(a==='n'){api.set((+l.n||1)-1);return true;}if(a==='end'){api.end();return true;}
    return false;
  }
  const normUrl=u=>/^[a-z][a-z0-9+.-]*:/i.test(u)?u:'https://'+u;

  Object.assign(acts,{
    table:tablePicker,
    async pic(){const fs=await pick('image/*',true);if(!fs.length)return;
      try{for(const f of fs)addPic(await shrink(await readFile(f)));}catch(e){toast('Gagal menyisipkan gambar: '+e.message,5000);}},
    async onlinepic(){
      const u=(prompt('Alamat gambar (URL):','https://')||'').trim();if(!/^https?:\/\/./i.test(u))return;
      toast('Mengunduh gambar…',20000);
      try{const r=await fetch(u);if(!r.ok)throw new Error('x');const b=await r.blob();if(!/^image\//.test(b.type))throw new Error('x');addPic(await shrink(await readFile(b)));toast('Gambar disisipkan');}
      catch{try{const im=await loadImg(u);addPic({src:u,w:im.naturalWidth||400,h:im.naturalHeight||300});toast('Gambar disisipkan, tetapi situs tidak mengizinkan penyalinan sehingga tidak ikut tersimpan ke .pptx',7000);}
        catch{toast('Gambar tidak dapat dimuat dari alamat itu',5000);}}
    },
    async screen(){
      if(!navigator.mediaDevices||!navigator.mediaDevices.getDisplayMedia)return toast('Peramban ini tidak mendukung cuplikan layar');
      try{const st=await navigator.mediaDevices.getDisplayMedia({video:true,audio:false});const v=document.createElement('video');v.srcObject=st;v.muted=true;await v.play();
        await new Promise(r=>setTimeout(r,400));const c=document.createElement('canvas');c.width=v.videoWidth;c.height=v.videoHeight;c.getContext('2d').drawImage(v,0,0);
        st.getTracks().forEach(t=>t.stop());addPic(await shrink(c.toDataURL('image/png')));}
      catch(e){if(!e||e.name!=='NotAllowedError')toast('Cuplikan layar gagal: '+(e&&e.message||e));}
    },
    async album(){
      const fs=await pick('image/*',true);if(!fs.length)return;
      try{const ns=[];for(const f of fs){const s=mkSlide('blank');s.objs.push(picObj(await shrink(await readFile(f)),1100,640));ns.push(s);}
        sync();slides.splice(cur+1,0,...ns);cur++;sel=[];draw();notes.innerHTML='';commit();toast('Album foto: '+ns.length+' slide ditambahkan');}
      catch(e){toast('Gagal membuat album: '+e.message,5000);}
    },
    chart(t){chartDlg(t);},
    sm(kind){
      const L={blocks:['Teks','Teks','Teks','Teks'],process:['Langkah 1','Langkah 2','Langkah 3'],list:['Teks','Teks','Teks']}[kind];
      const out=smartBoxes(kind,L,{x:Math.round(W*140/1280),y:190,w:Math.round(W*1000/1280),h:340});sync();objs().push(...out);sel=out.map(x=>x.id);draw();commit();
    },
    apps(){toast('Aplikasi untuk Office belum tersedia pada versi web ini');},
    hlink(){
      if(selectedText()){const u=(prompt('Alamat hyperlink:','https://')||'').trim();if(!u||u==='https://')return;target(()=>document.execCommand('createLink',false,normUrl(u)));return;}
      if(sel.length){const c=selObjs()[0].link,u=prompt('Alamat hyperlink untuk objek (kosongkan untuk menghapus):',(c&&c.url)||'https://');if(u===null)return;
        const t=u.trim();forObjs(o=>{if(t&&t!=='https://')o.link={a:'url',url:normUrl(t)};else delete o.link;});return;}
      toast('Pilih teks atau objek terlebih dahulu');
    },
    action(){
      const o=selObjs()[0];if(!o)return toast('Pilih objek terlebih dahulu');const c=o.link||{};
      const opt=[['','Tidak ada'],['next','Slide Berikutnya'],['prev','Slide Sebelumnya'],['first','Slide Pertama'],['last','Slide Terakhir'],['n','Slide nomor…'],['url','Hyperlink ke URL…'],['end','Akhiri Show']];
      dlg('Pengaturan Tindakan',`<div>Saat objek diklik pada Slide Show:</div><label><select class="at">${opt.map(([v,n])=>`<option value="${v}"${(c.a||'')===v?' selected':''}>${n}</option>`).join('')}</select></label><label>Nomor slide / URL: <input type="text" class="av" value="${esc(c.a==='n'?c.n:c.url||'')}"></label>`,
        [['Batal'],['OK',bg=>{const a=bg.querySelector('.at').value,v=bg.querySelector('.av').value.trim();
          if(a==='n'&&!(parseInt(v,10)>=1)){toast('Masukkan nomor slide yang valid');return false;}
          if(a==='url'&&!v){toast('Masukkan alamat URL');return false;}
          forObjs(x=>{if(!a)delete x.link;else x.link=a==='n'?{a,n:parseInt(v,10)}:a==='url'?{a,url:normUrl(v)}:{a};});},1]]);
    },
    comment(){
      const t=(prompt('Tulis komentar:')||'').trim();if(!t)return;sync();const s=S0();s.comments=s.comments||[];
      s.comments.push({t,x:W-52,y:16+s.comments.length*34});draw();commit();toast('Komentar ditambahkan');
    },
    comments(){
      const c=S0().comments||[];if(!c.length)return toast('Belum ada komentar pada slide ini');
      dlg('Komentar slide '+(cur+1),c.map(x=>`<div style="margin:6px 0;padding:6px 8px;background:#fff8dc;border:1px solid #e6d28a">${esc(x.t)}</div>`).join(''),[['Tutup',null,1]]);
    },
    hf(){hfDialog();},
    slidenum(){hfDialog({num:1});},
    datetime(){
      const now=new Date();
      dlg('Tanggal dan Waktu',`<div>Format yang tersedia:</div><div class="dl">${DF.map((f,i)=>`<label><input type="radio" name="dtf" value="${i}"${i===0?' checked':''}> ${esc(fmtDate(i,now))}</label>`).join('')}</div><label><input type="checkbox" class="au"> Perbarui otomatis</label>`,
        [['Batal'],['OK',bg=>{const i=+bg.querySelector('[name=dtf]:checked').value,au=bg.querySelector('.au').checked,t=fmtDate(i,new Date());
          if(hasRange()&&!au)insText(t);else addObj(mk(Object.assign({k:'tb',x:340,y:300,w:600,h:60,html:'<div>'+esc(t)+'</div>',ts:{size:24}},au?{auto:1,fmt:i}:{})),false);},1]]);
    },
    async object(){
      const f=(await pick('image/*,.txt,.csv,.tsv,.html,.htm,.md',false))[0];if(!f)return;
      try{
        if(/^image\//.test(f.type)){addPic(await shrink(await readFile(f)));return;}
        let t=await readFile(f,'text');
        if(/\.(csv|tsv)$/i.test(f.name)){const rows=parseCSV(t).slice(0,12).map(r=>r.slice(0,10));if(!rows.length)return toast('Berkas kosong');insertTable(rows.length,Math.max(...rows.map(r=>r.length)),rows);return;}
        if(/\.html?$/i.test(f.name)){const d=new DOMParser().parseFromString(t,'text/html');d.querySelectorAll('script,style').forEach(e=>e.remove());t=d.body?d.body.textContent:'';}
        const L=t.split(/\r?\n/).map(x=>x.trim()).filter(Boolean).slice(0,200);if(!L.length)return toast('Berkas tidak berisi teks');
        addObj(mk({k:'tb',x:100,y:120,w:W-200,h:Math.min(560,L.length*34+20),html:L.map(x=>'<div>'+esc(x)+'</div>').join(''),ts:{size:20}}),false);
      }catch(e){toast('Gagal menyisipkan objek: '+e.message,5000);}
    },
    vtb(){drawVert=true;drawing='tb';stg.classList.add('draw');toast('Seret pada slide untuk menggambar kotak teks vertikal (Esc untuk batal)');},
    wa(i){const c=WA[+i];addObj(mk({k:'tb',x:240,y:250,w:800,h:160,anchor:'m',ts:{size:54,bold:1,align:'center'},html:`<div><span style="${c}">Teks Anda di sini</span></div>`}),false);},
    eq(i){const e=+i<0?['','Ketik persamaan di sini']:EQ[+i];insText(e[1],{x:240,w:800,h:90,anchor:'m',ts:{font:'Cambria Math',size:32,align:'center'}});},
    symbol:symbolDlg,
    video(v){
      if(v==='file'){pick('video/*').then(fs=>{const f=fs[0];if(f)addMedia({type:'video',src:URL.createObjectURL(f),name:f.name});});return;}
      const u=(prompt('Alamat video (YouTube atau berkas video langsung):','https://')||'').trim();if(!/^https?:\/\/./i.test(u))return;
      const m=/(?:youtu\.be\/|youtube\.com\/(?:watch\?(?:.*&)?v=|embed\/|shorts\/))([\w-]{11})/.exec(u);
      addMedia(m?{type:'video',embed:1,src:'https://www.youtube.com/embed/'+m[1],name:'Video YouTube'}:{type:'video',src:u,name:u.split('/').pop().split('?')[0]||'Video'});
    },
    audio(v){
      if(v==='file'){pick('audio/*').then(fs=>{const f=fs[0];if(f)addMedia({type:'audio',src:URL.createObjectURL(f),name:f.name});});return;}
      if(recorder){recorder.stop();return;}
      if(!navigator.mediaDevices||!window.MediaRecorder)return toast('Perekaman audio tidak didukung di peramban ini');
      navigator.mediaDevices.getUserMedia({audio:true}).then(st=>{const ch=[],r=new MediaRecorder(st);r.ondataavailable=e=>e.data&&e.data.size&&ch.push(e.data);
        r.onstop=()=>{st.getTracks().forEach(t=>t.stop());recorder=null;if(ch.length){addMedia({type:'audio',src:URL.createObjectURL(new Blob(ch,{type:r.mimeType||'audio/webm'})),name:'Rekaman audio'});toast('Rekaman disisipkan');}};
        r.start();recorder=r;toast('Merekam… pilih Audio ▾ Hentikan Rekaman untuk selesai',8000);}).catch(()=>toast('Mikrofon tidak dapat diakses'));
    },
    shape(id){drawVert=false;drawing=id;stg.classList.add('draw');toast('Seret pada slide untuk menggambar (Esc untuk batal)');}
  });
  Object.assign(MENUS,{
    shapes:()=>{
      const lib=window.ShapeCat,icon=(d,st)=>`<svg width="16" height="16" viewBox="-4 -4 108 108" fill="none" stroke="${st||'#4a4a4a'}" stroke-width="7"><path d="${d}"/></svg>`,out=[];
      lib.cats.forEach(([n,ks])=>{out.push({h:n});
        if(n==='Garis')return out.push(['Garis','shape:line',shapeIcon('line')],['Garis Panah','shape:arrow',shapeIcon('arrow')]);
        if(n==='Bentuk Dasar')out.push(['Kotak Teks Kosong','shape:tb',icon('M0 0H100V100H0ZM28 80 50 20 72 80M36 60H64','#d24726')],['Kotak Teks Vertikal Kosong','vtb',icon('M0 0H100V100H0ZM80 28 20 50 80 72M60 36V64','#d24726')]);
        ks.forEach(k=>out.push([k,'shape:'+(PPT_ID[k]||k),icon(lib.kinds[k])]));});
      return [out,'sg'];},
    smartins:()=>[['Daftar Blok Dasar','sm:blocks'],['Proses Dasar','sm:process'],['Daftar Vertikal','sm:list']],
    chartm:()=>Object.keys(CHARTS).map(k=>['Bagan '+CHARTS[k],'chart:'+k,{col:PX.chcol,bar:PX.chbar,line:PX.chline,pie:PX.chpie}[k]]),
    screenshot:()=>[['Tangkap layar / jendela / tab…','screen',PX.shot]],
    album:()=>[['Album Foto Baru…','album',PX.album]],
    apps:()=>[['Toko Office','apps'],['Aplikasi Saya','apps']],
    textbox:()=>[['Kotak Teks Horizontal','shape:tb'],['Kotak Teks Vertikal','vtb']],
    wordart:()=>[WA.map((c,i)=>['Gaya WordArt '+(i+1),'wa:'+i,`<b style="${c}">A</b>`]),'wa'],
    eqm:()=>[...EQ.map((e,i)=>[e[0],'eq:'+i,PX.eq]),'-',['Persamaan Baru','eq:-1',PX.ink]],
    video:()=>[['Video dari Berkas…','video:file',PX.video],['Video Online (URL)…','video:url',PX.globe]],
    audio:()=>[['Audio dari Berkas…','audio:file',PX.audio],[recorder?'Hentikan Rekaman':'Rekam Audio…','audio:rec',PX.mic]]
  });

  /* ===== tab DESAIN ===== */
  let themeOn=false,curT=0,curV=0;
  function styleSlide(sl){
    const t=THEMES[curT],c=pal(t,curV);
    sl.bg=c.bg;sl.objs=sl.objs.filter(o=>!o.deco);
    sl.objs.forEach(o=>{if(o.k!=='ph')return;
      o.ts.font=o.role==='title'?t.hf:t.bf;
      o.ts.color=o.role==='title'?c.title:(o.role==='sub'&&sl.layout==='section'?c.mute:c.body);});
    sl.objs.unshift(...DECO[t.d].map(([k,x,y,w,h])=>mk({k:'sh',shape:k==='o'?'oval':'rect',deco:1,x:Math.round(x*W),y:Math.round(y*H),w:Math.round(w*W),h:Math.round(h*H),
      fill:k==='f'?'':c.deco,stroke:k==='f'?c.deco:'',sw:4,html:''})));
  }
  function refreshDesign(){
    $$('.tt[data-t]').forEach(b=>b.classList.toggle('on',+b.dataset.t===curT));
    const vg=$('.vgal');if(vg)vg.innerHTML=[0,1,2,3].map(v=>`<button class="tt${v===curV?' on':''}" data-a="variant:${v}" title="Varian ${v+1}">${tThumb(THEMES[curT],v)}</button>`).join('');
  }
  function applyTheme(i,v){
    sync();curT=i;curV=v;themeOn=true;sel=[];slides.forEach(styleSlide);draw();commit();refreshDesign();
    toast('Tema "'+THEMES[i].n+'" (varian '+(v+1)+') diterapkan ke semua slide');
  }
  function setBg(v,all){
    sync();(all?slides:[S0()]).forEach(x=>{if(v)x.bg=v;else delete x.bg;});draw();commit();
  }
  Object.assign(acts,{
    theme(i){applyTheme(+i,curV);},
    variant(v){applyTheme(curT,+v);},
    tscroll(d){$('.tgal').scrollBy({left:+d*330,behavior:'smooth'});},
    bgfmt(){
      const cur=/^#[0-9a-f]{6}$/i.test(S0().bg||'')?S0().bg:'#ffffff';
      dlg('Format Latar Belakang',`<label>Warna isian: <input type="color" class="bgc" value="${cur}" style="width:64px;height:28px"></label>`,
        [['Setel Ulang',()=>setBg(themeOn?pal(THEMES[curT],curV).bg:null,false)],
         ['Terapkan ke Semua',bg=>setBg(bg.querySelector('.bgc').value,true)],
         ['Batal'],['Terapkan',bg=>setBg(bg.querySelector('.bgc').value,false),1]]);
    }
  });
  Object.assign(MENUS,{themes:()=>[THEMES.map((t,i)=>[t.n,'theme:'+i,`<span class="tbx">${tThumb(t,0)}</span>`]),'grid thm']});
  const _lay=acts.layout,_rst=acts.reset,_new=acts.new;
  acts.layout=l=>{_lay(l);if(themeOn){styleSlide(S0());draw();commit();}};
  acts.reset=()=>{_rst();if(themeOn){styleSlide(S0());draw();commit();}};
  acts.new=()=>guard(()=>{_new();themeOn=false;curT=0;curV=0;refreshDesign();mark();});
  refreshDesign();

  /* ===== tab TRANSISI ===== */
  function syncTr(){
    const t=getTr(S0()),q=n=>$('[data-s='+n+']');if(!q('trdur'))return;
    $$('.trb').forEach(b=>b.classList.toggle('on',b.dataset.tr===t.t));
    q('trsnd').value=t.snd;q('trdur').value=t.dur;q('trclk').checked=!!t.click;q('traft').checked=!!t.afterOn;q('traftv').value=t.after;
    const e=$('.treff');if(e)e.disabled=!TROPT[t.t];
  }
  function setTr(p){sync();S0().tr=Object.assign(getTr(S0()),p);commit();syncTr();}
  Object.assign(acts,{
    trset(id){setTr({t:id,o:(TROPT[id]||[['']])[0][0]});acts.trprev(true);},
    treff(v){setTr({o:v});acts.trprev(true);},
    trscroll(d){$('.trg').scrollBy({left:+d*320,behavior:'smooth'});},
    trall(){sync();const t=getTr(S0());slides.forEach(x=>x.tr=Object.assign({},t));commit();toast('Transisi diterapkan ke semua slide');},
    trprev(quiet){
      sync();const t=getTr(S0());
      if(t.t==='none'||t.t==='cut'){if(!quiet)toast('Pilih transisi terlebih dahulu');return;}
      hold.querySelectorAll('.trpv').forEach(x=>x.remove());
      const b=document.createElement('div');b.className='trpv';b.style.cssText=`position:absolute;left:0;top:0;width:${W*scale}px;height:${H*scale}px;overflow:hidden;z-index:8;background:#fff`;
      const od=svEl(cur>0?slides[cur-1]:null,scale,false),nw=svEl(S0(),scale,false);b.append(od,nw);hold.appendChild(b);playSnd(t.snd);runTr(b,od,nw,t,()=>b.remove());
    }
  });
  Object.assign(sels,{
    trsnd:v=>{setTr({snd:v});playSnd(v);},
    trdur:v=>{const d=parseFloat(String(v).replace(',','.'));if(d>0)setTr({dur:Math.min(60,d)});},
    trclk:()=>setTr({click:$('[data-s=trclk]').checked?1:0}),
    traft:()=>setTr({afterOn:$('[data-s=traft]').checked?1:0}),
    traftv:v=>setTr({after:Math.max(0,parseFloat(v)||0)})
  });
  Object.assign(MENUS,{
    trmenu:()=>[TRS.map(([id,n])=>[n,'trset:'+id,trIcon(id)]),'grid thm'],
    treff:()=>{const t=getTr(S0()),L=TROPT[t.t]||[],cu=t.o||(L[0]&&L[0][0]);return L.map(([v,n])=>[(v===cu?'✓ ':'\u2003')+n,'treff:'+v]);}
  });
  syncTr();

  /* ===== tab ANIMASI ===== */
  let anPaint=null,anT=0;
  const addAo=(sl,id)=>{sl.ao=sl.ao||[];if(!sl.ao.includes(id))sl.ao.push(id);};
  function animBadges(){anList(S0()).forEach((o,i)=>stg.insertAdjacentHTML('beforeend',`<div class="anb" style="left:${Math.max(0,o.x-30)}px;top:${o.y}px">${i+1}</div>`));}
  function renderPane(){
    const pn=$('.apane');if(!pn||pn.hidden)return;
    const L=anList(S0()),ic={click:PX.mouse,with:PX.withp,after:PX.after};
    $('.apl').innerHTML=L.length?L.map((o,i)=>{const a=getAn(o),n=(AEFF.find(e=>e[0]===a.t)||[,''])[1];
      return `<div class="ai${sel.includes(o.id)?' on':''}" data-a="anpick:${o.id}" title="${esc(n+(a.x?' (keluar)':''))}"><i>${i+1}</i><span>${ic[a.start]}</span><b>${esc(objName(o))}</b><em>${a.x?'⇥':'★'}</em></div>`;}).join('')
      :'<div class="am">Belum ada animasi. Pilih objek pada slide, lalu pilih sebuah efek.</div>';
  }
  function syncAn(){
    const q=n=>$('[data-s='+n+']');if(!q('andur'))return;
    const os=selObjs(),o=os[0],a=getAn(o),has=os.length>0,act=has&&hasAn(o);
    $$('.anb2').forEach(b=>{b.disabled=!has;b.classList.toggle('on',act&&a.t===b.dataset.an&&!a.x);});
    ['anstart','andur','andelay'].forEach(n=>q(n).disabled=!act);
    q('anstart').value=a.start;q('andur').value=a.dur;q('andelay').value=a.delay;
    $('.aneff').disabled=!(act&&AOPT[a.t]);
    ['anup','andown'].forEach(n=>$('[data-a='+n+']').disabled=!act);
    if(anPaint&&os.length===1&&o.id!==anPaint.src){const pt=anPaint;anPaint=null;
      setTimeout(()=>{sync();o.an=Object.assign({},pt.an);addAo(S0(),o.id);draw();commit();toast('Animasi disalin');},0);}
    renderPane();
  }
  function setAnP(p){forObjs(o=>{if(!hasAn(o))return;o.an=Object.assign(getAn(o),p);});}
  function anMove(d){
    const o=selObjs().find(hasAn);if(!o)return;sync();const sl=S0(),ids=anList(sl).map(x=>x.id),i=ids.indexOf(o.id),j=i+d;
    if(j<0||j>=ids.length)return;[ids[i],ids[j]]=[ids[j],ids[i]];sl.ao=ids;draw();commit();
  }
  function playIn(root,sl,steps,only){
    clearTimeout(anT);anInit(root,sl,only);let t=0;
    steps.forEach(st=>{setTimeout(()=>anPlayItems(root,st.items),t);t+=st.ms+250;});
    anT=setTimeout(()=>draw(),t+150);
  }
  Object.assign(acts,{
    anset(id){
      forObjs(o=>{if(id==='none'){delete o.an;if(S0().ao)S0().ao=S0().ao.filter(x=>x!==o.id);}
        else{o.an=Object.assign(getAn(o),{t:id,o:(AOPT[id]||[['']])[0][0],x:0});addAo(S0(),o.id);}});
      if(id!=='none')acts.anprev(true);
    },
    anadd(v){const[k,id]=v.split(':');
      forObjs(o=>{o.an=Object.assign(getAn(o),{t:id,o:(AOPT[id]||[['']])[0][0],x:k==='out'?1:0});addAo(S0(),o.id);});acts.anprev(true);},
    aneff(v){setAnP({o:v});acts.anprev(true);},
    anscroll(d){const g=$$('.trg')[1];if(g)g.scrollBy({left:+d*320,behavior:'smooth'});},
    anprev(only){
      sync();const sl=S0();
      if(only===true){const os=selObjs().filter(hasAn);if(!os.length)return;
        const items=os.map(o=>{const a=getAn(o);return{o,a,at:(+a.delay||0)*1000,D:(a.dur>0?+a.dur:.5)*1000};});
        playIn(stg,sl,[{items,ms:Math.max(...items.map(x=>x.at+x.D))}],os);return;}
      const steps=anSteps(sl);if(!steps.length)return toast('Slide ini belum memiliki animasi');
      sel=[];decorate();playIn(stg,sl,steps);
    },
    anpane(){const pn=$('.apane');pn.hidden=!pn.hidden;pp.classList.toggle('apo',!pn.hidden);renderPane();if(autoFit)fit();},
    anpick(id){sel=[id];decorate();},
    anpaint(){const o=selObjs()[0];if(!o||!hasAn(o))return toast('Pilih objek yang sudah memiliki animasi');
      anPaint={an:JSON.parse(JSON.stringify(o.an)),src:o.id};toast('Pilih objek tujuan untuk menyalin animasi');},
    anup(){anMove(-1);},andown(){anMove(1);}
  });
  Object.assign(sels,{
    anstart:v=>setAnP({start:v}),
    andur:v=>{const d=parseFloat(v);if(d>0)setAnP({dur:Math.min(60,d)});},
    andelay:v=>setAnP({delay:Math.max(0,parseFloat(v)||0)})
  });
  Object.assign(MENUS,{
    aneff:()=>{const o=selObjs()[0],a=getAn(o),L=AOPT[a.t]||[],cu=a.o||(L[0]&&L[0][0]);return L.map(([v,n])=>[(v===cu?'✓ ':'\u2003')+n,'aneff:'+v]);},
    anadd:()=>[...AEFF.filter(e=>e[0]!=='none').map(([id,n])=>['Masuk · '+n,'anadd:in:'+id,aIcon(id)]),'-',...AEFF.filter(e=>e[0]!=='none').map(([id,n])=>['Keluar · '+n,'anadd:out:'+id,aIcon(id)])]
  });

  /* ===== tab SLIDE SHOW ===== */
  const slideTitle=s=>{const t=s.objs.map(o=>textOf(o.html||'').trim()).find(Boolean)||'(tanpa teks)';return t.length>38?t.slice(0,38)+'…':t;};
  const ensureCid=s=>{if(!s.cid)s.cid='c'+(cidn++);return s.cid;};
  function syncSs(){
    const q=n=>$('[data-s='+n+']');if(!q('shnarr'))return;
    q('shnarr').checked=!!ss.playNarr;q('shtim').checked=!!ss.useTimings;q('shmed').checked=!!ss.mediaCtrl;q('shpv').checked=!!ss.presenter;
    if([...q('shmon').options].some(x=>x.value===ss.monitor))q('shmon').value=ss.monitor;
    const h=$('[data-a=hideslide]');if(h&&S0())h.classList.toggle('on',!!S0().hid);
  }
  async function loadScreens(){
    if(scrTried||!window.getScreenDetails)return;scrTried=true;
    try{const d=await window.getScreenDetails();scrList=[...d.screens];const sel=$('[data-s=shmon]');if(!sel||scrList.length<2)return;
      sel.innerHTML='<option value="auto">Otomatis</option>'+scrList.map((s,i)=>`<option value="${i}">Monitor ${i+1}: ${esc(s.label||(s.width+'×'+s.height))}${s.isPrimary?' (utama)':''}</option>`).join('');
      if(ss.monitor==='main')ss.monitor='auto';sel.value=ss.monitor;}catch{}
  }
  root.addEventListener('focusin',e=>{if(e.target.matches&&e.target.matches('[data-s=shmon]'))loadScreens();});
  root.addEventListener('mousedown',e=>{if(e.target.matches&&e.target.matches('[data-s=shmon]'))loadScreens();});

  function setupDlg(){
    const c=ss,n=slides.length,ck=v=>v?' checked':'',opt=customShows.map(x=>`<option${c.custom===x.name?' selected':''}>${esc(x.name)}</option>`).join('');
    dlg('Siapkan Slide Show',`
     <fieldset><legend>Jenis presentasi</legend>
      <label><input type="radio" name="sst" value="full"${ck(c.type==='full')}> Dipresentasikan oleh pembicara (layar penuh)</label>
      <label><input type="radio" name="sst" value="win"${ck(c.type==='win')}> Dilihat oleh individu (jendela)</label>
      <label><input type="radio" name="sst" value="kiosk"${ck(c.type==='kiosk')}> Dilihat di kios (layar penuh)</label></fieldset>
     <fieldset><legend>Opsi tampilan</legend>
      <label><input type="checkbox" class="sl"${ck(c.loop)}> Ulangi terus sampai 'Esc' ditekan</label>
      <label><input type="checkbox" class="sn"${ck(!c.playNarr)}> Tampilkan tanpa narasi</label>
      <label><input type="checkbox" class="sa"${ck(c.noAnim)}> Tampilkan tanpa animasi</label>
      <label>Warna pena: <input type="color" class="sp" value="${c.pen}"></label></fieldset>
     <fieldset><legend>Tampilkan slide</legend>
      <label><input type="radio" name="ssr" value="all"${ck(c.range==='all')}> Semua</label>
      <label><input type="radio" name="ssr" value="range"${ck(c.range==='range')}> Dari: <input type="number" class="sf" min="1" max="${n}" value="${Math.min(c.from,n)}"> Sampai: <input type="number" class="se" min="1" max="${n}" value="${Math.min(c.to||n,n)}"></label>
      <label><input type="radio" name="ssr" value="custom"${ck(c.range==='custom')}> Slide show kustom: <select class="sc">${opt||'<option value="">(belum ada)</option>'}</select></label></fieldset>
     <fieldset><legend>Slide berikutnya</legend>
      <label><input type="radio" name="ssa" value="m"${ck(!c.useTimings)}> Manual</label>
      <label><input type="radio" name="ssa" value="t"${ck(c.useTimings)}> Menggunakan pengaturan waktu, jika ada</label></fieldset>`,
     [['Batal'],['OK',bg=>{
       const g=q=>bg.querySelector(q),v=q=>bg.querySelector('input[name='+q+']:checked').value,r=v('ssr');
       if(r==='custom'&&!g('.sc').value){toast('Belum ada slide show kustom. Buat dulu lewat Slide Show Kustom.');return false;}
       const a=Math.max(1,Math.min(n,parseInt(g('.sf').value)||1)),b=Math.max(a,Math.min(n,parseInt(g('.se').value)||n));
       Object.assign(ss,{type:v('sst'),loop:g('.sl').checked?1:0,playNarr:g('.sn').checked?0:1,noAnim:g('.sa').checked?1:0,pen:g('.sp').value,range:r,from:a,to:b,custom:g('.sc').value,useTimings:v('ssa')==='t'?1:0});
       if(ss.type==='kiosk')ss.loop=1;syncSs();}, 1]]);
  }

  /* slide show kustom */
  function customMgr(){
    const bg=dlg('Slide Show Kustom',customShows.length?`<div>Slide show kustom:</div><select multiple size="6" class="cl" style="height:120px">${customShows.map((x,k)=>`<option value="${k}">${esc(x.name)} (${x.ids.length} slide)</option>`).join('')}</select>`:'<div>Belum ada slide show kustom. Klik <b>Baru…</b> untuk membuat.</div>',
      [['Baru…',()=>{customEdit(-1);}],['Edit…',b=>{const s=b.querySelector('.cl'),k=s&&s.selectedIndex;if(!s||k<0){toast('Pilih slide show terlebih dahulu');return false;}customEdit(k);}],
       ['Hapus',b=>{const s=b.querySelector('.cl'),k=s&&s.selectedIndex;if(!s||k<0){toast('Pilih slide show terlebih dahulu');return false;}const nm=customShows[k].name;customShows.splice(k,1);if(ss.custom===nm){ss.custom='';if(ss.range==='custom')ss.range='all';}customMgr();}],
       ['Putar',b=>{const s=b.querySelector('.cl'),k=s&&s.selectedIndex;if(!s||k<0){toast('Pilih slide show terlebih dahulu');return false;}setTimeout(()=>acts.cshowplay(k),0);}],
       ['Tutup',null,1]]);
    return bg;
  }
  function customEdit(k){
    sync();const ex=k>=0?customShows[k]:null,opts=slides.map((s,i)=>`<option value="${ensureCid(s)}">${i+1}. ${esc(slideTitle(s))}</option>`).join('');
    const label=id=>{const j=cidIdx(id);return j<0?null:`${j+1}. ${slideTitle(slides[j])}`;};
    const bg=dlg(ex?'Edit Slide Show Kustom':'Slide Show Kustom Baru',`<label>Nama slide show: <input type="text" class="cn" value="${esc(ex?ex.name:'Slide Show Kustom '+(customShows.length+1))}"></label>
      <div class="cs2"><div><div>Slide dalam presentasi:</div><select multiple class="ca">${opts}</select></div>
      <div class="cb"><button type="button" class="ad">Tambah ▸</button><button type="button" class="rm">◂ Hapus</button><button type="button" class="up">▲</button><button type="button" class="dn">▼</button></div>
      <div><div>Slide dalam slide show kustom:</div><select multiple class="cu"></select></div></div>`,
      [['Batal',()=>{customMgr();}],['OK',b=>{
        const nm=b.querySelector('.cn').value.trim(),ids=[...b.querySelector('.cu').options].map(x=>x.value);
        if(!nm){toast('Isi nama slide show');return false;}
        if(customShows.some((x,j)=>j!==k&&x.name===nm)){toast('Nama sudah dipakai');return false;}
        if(!ids.length){toast('Tambahkan minimal satu slide');return false;}
        if(ex){if(ss.custom===ex.name)ss.custom=nm;ex.name=nm;ex.ids=ids;}else customShows.push({name:nm,ids});
        customMgr();},1]]);
    bg.querySelector('.dlg').style.minWidth='min(520px,calc(100% - 24px))';
    const A=bg.querySelector('.ca'),U=bg.querySelector('.cu'),mkOpt=id=>{const x=document.createElement('option');x.value=id;x.textContent=label(id)||'(slide dihapus)';return x;};
    if(ex)ex.ids.filter(id=>cidIdx(id)>=0).forEach(id=>U.appendChild(mkOpt(id)));
    bg.querySelector('.ad').onclick=()=>[...A.selectedOptions].forEach(o=>U.appendChild(mkOpt(o.value)));
    bg.querySelector('.rm').onclick=()=>[...U.selectedOptions].forEach(o=>o.remove());
    bg.querySelector('.up').onclick=()=>[...U.selectedOptions].forEach(o=>{const pr=o.previousElementSibling;if(pr&&!pr.selected)U.insertBefore(o,pr);});
    bg.querySelector('.dn').onclick=()=>[...U.selectedOptions].reverse().forEach(o=>{const nx=o.nextElementSibling;if(nx&&!nx.selected)U.insertBefore(nx,o);});
  }

  /* hasil latih / rekam */
  function finishRec(T,Bl,o){
    const ks=Object.keys(T).map(Number);if(!ks.length)return;
    const tot=ks.reduce((s,x)=>s+T[x],0),what=[o.timing?'pengaturan waktu':'',o.narr&&Object.keys(Bl).length?'narasi':''].filter(Boolean).join(' dan ');
    if(!what)return;
    dlg('Slide show berakhir',`<div>Total waktu: <b>${fmtT(tot)}</b> untuk ${ks.length} slide.</div><div style="margin-top:6px">Simpan ${what}?</div>`,
      [['Jangan simpan'],['Simpan',()=>{
        sync();
        ks.forEach(k=>{const s=slides[k];if(!s)return;
          if(o.timing)s.tr=Object.assign(getTr(s),{afterOn:1,after:T[k]});
          if(o.narr&&Bl[k])s.narr={src:URL.createObjectURL(Bl[k]),t:T[k]};});
        commit();syncSs();toast('Tersimpan: '+what+'. Narasi tidak ikut tersimpan ke berkas .pptx.',5000);},1]]);
  }
  function recDlg(from){
    dlg('Rekam Slide Show','<div>Pilih yang ingin direkam sebelum memulai:</div><label><input type="checkbox" class="r1" checked> Waktu slide dan animasi</label><label><input type="checkbox" class="r2" checked> Narasi (membutuhkan mikrofon)</label>',
      [['Batal'],['Mulai Merekam',bg=>{
        const timing=bg.querySelector('.r1').checked,narr=bg.querySelector('.r2').checked;
        if(!timing&&!narr){toast('Pilih minimal satu opsi');return false;}
        (async()=>{let mic=null;
          if(narr){try{mic=await navigator.mediaDevices.getUserMedia({audio:true});}catch{
            if(!timing){toast('Mikrofon tidak dapat diakses');return;}toast('Mikrofon tidak dapat diakses — hanya merekam waktu slide',5000);}}
          show(from,{mode:'record',timing,narr:!!mic,mic});})();
      },1]]);
  }

  Object.assign(acts,{
    shsetup:setupDlg,
    hideslide(){sync();const s=S0();if(s.hid)delete s.hid;else s.hid=1;commit();syncSs();toast(s.hid?'Slide '+(cur+1)+' disembunyikan dan dilewati saat slide show':'Slide '+(cur+1)+' ditampilkan kembali');},
    rehearse(){show(null,{mode:'rehearse',timing:1});},
    recfrom(v){recDlg(v==='cur'?cur:null);},
    recclr(v){const[w,sc]=v.split(':');sync();(sc==='cur'?[S0()]:slides).forEach(s=>{if(w==='time'){if(s.tr){s.tr.afterOn=0;s.tr.after=0;}}else delete s.narr;});commit();syncSs();toast(w==='time'?'Pengaturan waktu dihapus':'Narasi dihapus');},
    cshowplay(v){const c=customShows[+v];if(!c)return;show(null,{custom:c});},
    cshowmgr:customMgr
  });
  Object.assign(sels,{
    shnarr:()=>{ss.playNarr=$('[data-s=shnarr]').checked?1:0;},
    shtim:()=>{ss.useTimings=$('[data-s=shtim]').checked?1:0;},
    shmed:()=>{ss.mediaCtrl=$('[data-s=shmed]').checked?1:0;},
    shpv:()=>{ss.presenter=$('[data-s=shpv]').checked?1:0;},
    shmon:v=>{ss.monitor=v;}
  });
  Object.assign(MENUS,{
    online:()=>[['Unduh .pptx untuk dibagikan','save',PX.save],['Cetak / simpan sebagai PDF','print',PX.print]],
    cshow:()=>[...customShows.map((c,k)=>[c.name,'cshowplay:'+k,PX.play]),...(customShows.length?['-']:[]),['Slide Show Kustom…','cshowmgr']],
    rec:()=>[['Mulai Merekam dari Awal…','recfrom:0',PX.rec],['Mulai Merekam dari Slide Saat Ini…','recfrom:cur',PX.rec],'-',
      ['Hapus Waktu pada Slide Saat Ini','recclr:time:cur'],['Hapus Waktu pada Semua Slide','recclr:time:all'],['Hapus Narasi pada Slide Saat Ini','recclr:narr:cur'],['Hapus Narasi pada Semua Slide','recclr:narr:all']]
  });
  root.addEventListener('keydown',e=>{
    if(e.key!=='F5'||pp.querySelector('.show'))return;e.preventDefault();if(e.shiftKey)acts.show();else acts.showfirst();});
  syncSs();

  /* ===== TAB KONTEKSTUAL FORMAT: gambar / media / bentuk-teks / tabel ===== */
  const isLock=o=>o.lock===undefined?!!(o.img||o.media):!!o.lock;
  const isPic=o=>!!o.img,isMed=o=>!!o.media,isTbl=o=>/<table/i.test(o.html||''),isShp=o=>!o.img&&!o.media&&!isTbl(o);
  const oname=o=>o.name||objName(o);
  const kindOf=o=>o.media?'fmed':isTbl(o)?'ftbl':o.img?'fpic':'fshp';
  const prim=()=>selObjs().slice(-1)[0]||null;
  function showTab(id,collapse){
    $$('.tab[data-tab]').forEach(x=>x.classList.toggle('on',!collapse&&x.dataset.tab===id));
    $$('[data-pane]').forEach(p=>p.hidden=p.dataset.pane!==id);
    pp.classList.toggle('rc',!!collapse);pp.classList.remove('ant');
    const t=$(`.tab[data-tab=${id}]`),bar=$('.tabs');if(t&&bar&&!collapse&&bar.scrollTo)bar.scrollTo({left:Math.max(0,t.offsetLeft-60),behavior:'smooth'});
  }
  function ctxSync(){
    if(!ctxReady)return;
    const o=prim(),kind=o?kindOf(o):null;
    $$('.tab.ctx').forEach(t=>{t.hidden=t.dataset.tab!==kind;});
    const act=$('.tab.on[data-tab]'),onCtx=!!(act&&act.classList.contains('ctx'));
    const auto=o&&(kind!=='fshp'||o.k==='sh'); /* kotak teks/placeholder: tab muncul tapi tidak memindahkan Beranda saat mengetik */
    if(kind&&kind!==ctxKind){
      if(onCtx||auto){if(!onCtx){ctxPrev=act?act.dataset.tab:null;ctxRc=pp.classList.contains('rc');}showTab(kind,false);}
    }else if(!kind&&ctxKind&&onCtx){showTab(ctxPrev||'home',ctxRc&&!ctxPrev);ctxRc=false;}
    ctxKind=kind;ctxFill();
  }
  function natOf(o){
    return new Promise(ok=>{
      if(o.nw)return ok({w:o.nw,h:o.nh});if(!o.img)return ok(null);
      const im=new Image();im.onload=()=>{o.nw=im.naturalWidth||o.w;o.nh=im.naturalHeight||o.h;ok({w:o.nw,h:o.nh});};im.onerror=()=>ok(null);im.src=o.img;
    });
  }
  function ctxFill(){
    const o=prim();if(!o||!ctxKind)return;
    const set=(n,v)=>$$(`[data-n=${n}]`).forEach(i=>{if(document.activeElement!==i)i.value=v;});
    const sv=(n,v)=>$$(`[data-s=${n}]`).forEach(s=>{if(s.value!==String(v))s.value=String(v);});
    const tg=(a,on)=>$$(`[data-a="${a}"]`).forEach(b=>b.classList.toggle('on',!!on));
    const cc=(n,c)=>$$(`[data-s=${n}]`).forEach(i=>{if(/^#[0-9a-f]{6}$/i.test(c||''))i.value=c;const sp=i.parentElement&&i.parentElement.firstElementChild;if(sp)sp.style.borderBottomColor=c||'#d0d0d0';});
    const cm=v=>+(v/PXCM).toFixed(2);
    set('ow',cm(o.w));set('oh',cm(o.h));set('orot',Math.round(o.rot||0));set('ox',cm(o.x));set('oy',cm(o.y));set('oname',oname(o));
    tg('otog:lock',isLock(o));
    if(ctxKind==='fpic'||ctxKind==='fmed'){
      const c=o.crop||{};
      set('obr',o.br==null?100:o.br);set('oco',o.co==null?100:o.co);set('osat',o.sat==null?100:o.sat);set('oop',o.op==null?100:o.op);
      set('obw',o.stroke?+o.sw||0:0);set('orad',o.rad>0?o.rad:0);set('cl',c.l||0);set('cr',c.r||0);set('ct',c.t||0);set('cb',c.b||0);
      sv('ofx',o.eff||'none');sv('odash',o.dash||'');cc('oline',o.stroke||'#000000');
      if(o.img){if(o.nw)set('osc',Math.round(o.w/o.nw*100));else natOf(o).then(r=>{if(r&&ctxKind==='fpic')ctxFill();});}
      if(o.media){const m=o.media;['auto','loop','mute','hid','nc'].forEach(k=>tg('mt:'+k,m[k]));}
    }else if(ctxKind==='fshp'){
      const t=o.ts||{};
      set('olw',o.stroke?+o.sw||0:0);set('ofop',o.fop==null?100:o.fop);
      sv('oshp',o.shape||'rect');sv('odash',o.dash||'');sv('ofont',t.font||'Calibri');sv('osize',t.size||18);sv('oanch',o.anchor||'t');sv('odir',o.vert||'h');
      cc('ofill',o.fill);cc('oline',o.stroke);cc('otc',t.color||'#000000');
      $$('[data-dd=oshp]').forEach(b=>{b.disabled=o.k==='ph';});
    }else if(ctxKind==='ftbl'){
      const st=o.tbs||{p:0,hdr:1,band:1,first:0},bb=o.tbb||{c:'#ffffff',w:1};
      tg('tbl:hdr',st.hdr);tg('tbl:band',st.band);tg('tbl:first',st.first);sv('tbs',st.p);set('tbw',bb.w);cc('tbc',bb.c);
    }
  }
  const objPatch=(fn,test)=>{
    if(!sel.length)return toast('Pilih objek terlebih dahulu');
    sync();let n=0;
    selObjs().forEach(o=>{if(test&&!test(o))return;n++;Object.assign(o,typeof fn==='function'?fn(o):fn);});
    if(!n)return toast('Perintah ini tidak berlaku untuk objek yang dipilih');
    draw();commit();
  };
  const cropP=(k,v,o)=>{const c=Object.assign({l:0,t:0,r:0,b:0},o.crop),opp={l:'r',r:'l',t:'b',b:'t'}[k];c[k]=v;if(c[k]+c[opp]>90)c[k]=90-c[opp];return{crop:c};};
  const NUMH={
    ow:(v,o)=>{const w=Math.max(12,Math.round(v*PXCM));return isLock(o)?{w,h:Math.max(12,Math.round(w*o.h/o.w))}:{w};},
    oh:(v,o)=>{const h=Math.max(12,Math.round(v*PXCM));return isLock(o)?{h,w:Math.max(12,Math.round(h*o.w/o.h))}:{h};},
    orot:v=>({rot:((Math.round(v)%360)+360)%360}),
    ox:v=>({x:Math.round(v*PXCM)}),oy:v=>({y:Math.round(v*PXCM)}),
    osc:(v,o)=>o.nw?{w:Math.round(o.nw*v/100),h:Math.round(o.nh*v/100)}:{},
    obr:v=>({br:v}),oco:v=>({co:v}),osat:v=>({sat:v}),oop:v=>({op:v}),
    obw:(v,o)=>v>0?{sw:v,stroke:o.stroke||'#000000'}:{sw:0,stroke:''},
    orad:v=>({rad:v}),
    cl:(v,o)=>cropP('l',v,o),cr:(v,o)=>cropP('r',v,o),ct:(v,o)=>cropP('t',v,o),cb:(v,o)=>cropP('b',v,o),
    olw:(v,o)=>v>0?{sw:v,stroke:o.stroke||'#41719c'}:{sw:0,stroke:''},
    ofop:v=>({fop:v})
  };
  root.addEventListener('change',async e=>{
    const el=e.target,n=el.dataset&&el.dataset.n;if(!n)return;
    if(n==='oname'){objPatch({name:el.value.trim()||undefined});return;}
    if(n==='tbw'){tblBorder(null,Math.max(0,Math.min(10,parseFloat(el.value)||0)));return;}
    let v=parseFloat(el.value);if(!isFinite(v)){ctxFill();return;}
    if(el.min!=='')v=Math.max(+el.min,v);if(el.max!=='')v=Math.min(+el.max,v);
    if(!NUMH[n])return;
    if(n==='osc')await Promise.all(selObjs().map(natOf));
    objPatch(o=>NUMH[n](v,o));
  });
  root.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.dataset&&e.target.dataset.n){e.preventDefault();e.target.blur();}});

  /* --- tabel --- */
  /* kisi tabel: g[baris][kolom] = sel yang menempati posisi itu (memperhitungkan colspan/rowspan) */
  const tgrid=tb=>{const g=[...tb.rows].map(()=>[]);[...tb.rows].forEach((r,i)=>{let j=0;[...r.cells].forEach(c=>{while(g[i][j])j++;
    for(let a=0;a<c.rowSpan&&g[i+a];a++)for(let b=0;b<c.colSpan;b++)g[i+a][j+b]=c;j+=c.colSpan;});});return g;};
  const tpos=(g,c)=>{for(let i=0;i<g.length;i++){const j=g[i].indexOf(c);if(j>=0)return[i,j];}return[0,0];};
  const tblank=td=>{const n=td.cloneNode(true);n.innerHTML='<br>';n.removeAttribute('rowspan');n.removeAttribute('colspan');return n;};
  /* sisipkan baris pada posisi at (0..jumlah baris) meniru baris ref */
  function trowAdd(tb,at,ref){
    const g=tgrid(tb),nr=tb.rows[ref].cloneNode(false),done=new Set();
    for(let j=0;j<g[ref].length;j++){const c=g[ref][j];
      if(at>0&&at<g.length&&g[at-1][j]&&g[at-1][j]===g[at][j]){const s=g[at][j];if(!done.has(s)){done.add(s);s.rowSpan++;}continue;}
      if(c){const n=tblank(c);nr.appendChild(n);}}
    if(at<tb.rows.length)tb.rows[at].before(nr);else tb.rows[tb.rows.length-1].after(nr);
    return nr;
  }
  function tcolAdd(tb,at,ref){
    const g=tgrid(tb),done=new Set();
    g.forEach((row,i)=>{
      if(at>0&&row[at-1]&&row[at-1]===row[at]){const s=row[at];if(!done.has(s)){done.add(s);s.colSpan++;}return;}
      const src=row[ref];if(!src)return;
      const next=row.slice(at).find(c=>c&&c.parentElement===tb.rows[i]);tb.rows[i].insertBefore(tblank(src),next||null);});
    const col=tb.querySelectorAll('col')[ref];if(col)col[at>ref?'after':'before'](col.cloneNode());
  }
  function trowDel(tb,at){
    const g=tgrid(tb),done=new Set();
    g[at].forEach((c,j)=>{if(!c||done.has(c))return;done.add(c);if(c.rowSpan<2)return;
      if(c.parentElement===tb.rows[at]){const next=g[at+1].slice(j+1).find(x=>x&&x.parentElement===tb.rows[at+1]);tb.rows[at+1].insertBefore(c,next||null);}
      c.rowSpan--;});
    tb.rows[at].remove();
  }
  function tcolDel(tb,at){
    const done=new Set();
    tgrid(tb).forEach(row=>{const c=row[at];if(!c||done.has(c))return;done.add(c);if(c.colSpan>1)c.colSpan--;else c.remove();});
    const col=tb.querySelectorAll('col')[at];if(col)col.remove();
  }
  const tbl0=o=>o.tbs||{p:0,hdr:1,band:1,first:0};
  const tcell=o=>{
    const el=elOf(o.id),tb=el&&el.querySelector('table');if(!tb)return null;
    let n=null;if(hasRange())n=lastR.startContainer;else{const s=getSelection();n=s.rangeCount?s.anchorNode:null;}
    const e=n&&(n.nodeType===3?n.parentElement:n),td=e&&e.closest&&e.closest('td');
    return td&&tb.contains(td)?td:tb.rows[0].cells[0];
  };
  const tcells=o=>{
    const el=elOf(o.id),tb=el&&el.querySelector('table'),c=tcell(o);if(!tb||!c)return[];
    const sc=($('[data-s=tscope]')||{}).value||'cell',g=tgrid(tb),[,ci]=tpos(g,c);
    const col=new Set(g.map(r=>r[ci]));
    return[...tb.rows].flatMap(r=>[...r.cells].filter(x=>sc==='all'||(sc==='row'&&x.parentElement===c.parentElement)||(sc==='col'&&col.has(x))||(sc==='cell'&&x===c)));
  };
  const tfin=o=>{redrawOb(o);commit();};
  function tblStyle(o,clearCustom){
    const el=elOf(o.id),tb=el&&el.querySelector('table');if(!tb)return;
    const st=tbl0(o),P=TBS[st.p]||TBS[0];
    const g=tgrid(tb);
    [...tb.rows].forEach((r,i)=>[...r.cells].forEach(c=>{const j=tpos(g,c)[1];
      if(clearCustom)delete c.dataset.cf;
      const hd=st.hdr&&i===0;
      if(!c.dataset.cf)c.style.background=!P[1]?'':hd?P[1]:(st.band&&(i-(st.hdr?1:0))%2===0?P[2]:P[3]);
      if(hd&&P[1])c.style.color='#ffffff';else if(c.style.color==='rgb(255, 255, 255)'||!c.style.color)c.style.color='#000000';
      c.style.fontWeight=hd||(st.first&&j===0)?'700':'';
    }));
    tfin(o);
  }
  function tblBorder(color,w){
    const o=prim();if(!o||!isTbl(o))return;sync();
    const b=Object.assign({c:'#ffffff',w:1},o.tbb);if(color)b.c=color;if(w!=null)b.w=w;o.tbb=b;
    const tb=elOf(o.id).querySelector('table');
    [...tb.querySelectorAll('td')].forEach(c=>{c.style.border=b.w>0?b.w+'px solid '+b.c:'0';});
    tfin(o);
  }
  function tblIns(where){
    const o=prim();if(!o||!isTbl(o))return;sync();
    const el=elOf(o.id),tb=el.querySelector('table'),c=tcell(o),g=tgrid(tb),[ri,ci]=tpos(g,c);
    if(where==='above'||where==='below'){
      if(tb.rows.length>=20)return toast('Jumlah baris maksimum 20');
      trowAdd(tb,where==='above'?ri:ri+c.rowSpan,ri);o.h+=46;
    }else{
      if(g[0].length>=12)return toast('Jumlah kolom maksimum 12');
      tcolAdd(tb,where==='left'?ci:ci+c.colSpan,ci);
    }
    tfin(o);
  }
  function tblDel(what){
    const o=prim();if(!o||!isTbl(o))return;sync();
    const tb=elOf(o.id).querySelector('table'),c=tcell(o),g=tgrid(tb),[ri,ci]=tpos(g,c);
    if((what==='row'&&tb.rows.length<=1)||(what==='col'&&g[0].length<=1)){delSel();return toast('Tabel dihapus karena tidak ada baris/kolom tersisa');}
    if(what==='row'){trowDel(tb,ri);o.h=Math.max(46,o.h-46);}else tcolDel(tb,ci);
    tfin(o);
  }

  /* --- sels (dropdown & warna) tambahan --- */
  Object.assign(sels,{
    ofx:v=>objPatch({eff:v==='none'?'':v},isPic),
    opst:v=>{const q=PST[v];if(q)objPatch(Object.assign({stroke:'',sw:0,rad:0,fx:''},q),o=>isPic(o)||isMed(o));},
    oline:v=>objPatch(o=>({stroke:v,sw:o.sw>0?o.sw:(o.img||o.media?3:1)})),
    ofill:v=>objPatch({fill:v},isShp),
    odash:v=>objPatch(o=>({dash:v,stroke:o.stroke||'#41719c',sw:o.sw>0?o.sw:1})),
    ofx2:v=>v&&objPatch({fx:v==='none'?'':v}),
    oshp:v=>objPatch(o=>{const line=v==='line'||v==='arrow',r={shape:v};
      if(o.k==='tb'){r.k='sh';}
      if(line&&!o.stroke){r.stroke='#5b9bd5';r.sw=2.25;}
      if(!line&&!o.fill&&!o.stroke){r.fill='#5b9bd5';r.stroke='#41719c';r.sw=1;}
      return r;},o=>isShp(o)&&o.k!=='ph'),
    omrat:v=>{if(!v)return;const [a,b]=v.split(':').map(Number);objPatch(o=>({h:Math.round(o.w*b/a)}));},
    ofont:v=>sels.font(v),osize:v=>sels.size(v),otc:v=>sels.color(v),oanch:v=>sels.anchor(v),odir:v=>sels.dir(v),
    tbs:v=>{const o=prim();if(!o||!isTbl(o))return;sync();o.tbs=Object.assign({},tbl0(o),{p:+v});tblStyle(o,true);},
    tcfill:v=>{const o=prim();if(!o||!isTbl(o))return;sync();tcells(o).forEach(c=>{c.style.background=v;c.dataset.cf='1';});tfin(o);},
    tbc:v=>tblBorder(v,null)
  });

  /* --- aksi tombol --- */
  Object.assign(acts,{
    otog(k){
      if(k==='lock'){objPatch(o=>({lock:!isLock(o)}));return;}
    },
    mt(k){objPatch(o=>{const m=Object.assign({},o.media);m[k]=!m[k];return{media:m};},isMed);},
    ofitslide(){objPatch(o=>{
      if(isLock(o)){const k=Math.min(W/o.w,H/o.h),w=Math.round(o.w*k),h=Math.round(o.h*k);return{w,h,x:Math.round((W-w)/2),y:Math.round((H-h)/2)};}
      return{x:0,y:0,w:W,h:H};});},
    octr(){objPatch(o=>({x:Math.round((W-o.w)/2),y:Math.round((H-o.h)/2)}));},
    oalt(){const o=prim();if(!o)return;const v=prompt('Teks alternatif (deskripsi untuk aksesibilitas):',o.alt||'');if(v!==null)objPatch({alt:v||undefined});},
    odup(){if(!sel.length)return;sync();const n=selObjs().map(o=>Object.assign(cloneO(o),{x:o.x+24,y:o.y+24}));objs().push(...n);sel=n.map(o=>o.id);draw();commit();},
    odel:delSel,
    ipreset(){objPatch({br:undefined,co:undefined,sat:undefined,eff:'',crop:undefined,rad:0,stroke:'',sw:1,dash:'',fx:'',op:undefined},isPic);},
    async oorig(){await Promise.all(selObjs().map(natOf));objPatch(o=>o.nw?{w:o.nw,h:o.nh}:{},isPic);},
    async irep(){
      const o=selObjs().find(isPic);if(!o)return toast('Pilih gambar terlebih dahulu');
      const fs=await pick('image/*',false);if(!fs.length)return;
      try{const r=await shrink(await readFile(fs[0]));sync();o.img=r.src;o.nw=r.w;o.nh=r.h;draw();commit();}catch(e){toast('Gagal mengganti gambar: '+e.message,5000);}
    },
    otext(){
      const o=prim();if(!o||o.shape==='line'||o.shape==='arrow')return toast('Garis tidak dapat berisi teks');
      const el=elOf(o.id),t=el&&el.querySelector('.tx');if(!t)return;
      el.classList.add('edt');t.focus();const r=document.createRange();r.selectNodeContents(t);r.collapse(false);const s=getSelection();s.removeAllRanges();s.addRange(r);
    },
    tbl(k){const o=prim();if(!o||!isTbl(o))return;sync();o.tbs=Object.assign({},tbl0(o));o.tbs[k]=o.tbs[k]?0:1;tblStyle(o,false);},
    tins:tblIns,tdel:tblDel,
    tcal(v){const o=prim();if(!o||!isTbl(o))return;sync();tcells(o).forEach(c=>c.style.textAlign=v);tfin(o);},
    tva(v){const o=prim();if(!o||!isTbl(o))return;sync();tcells(o).forEach(c=>c.style.verticalAlign=v);tfin(o);},
    osel(id){sel=[id];decorate();stg.focus({preventScroll:true});}
  });
  Object.assign(MENUS,{
    selpane:()=>{const L=objs().slice().reverse();return L.length?L.map(o=>[(sel.includes(o.id)?'✓ ':'')+oname(o),'osel:'+o.id]):[['(slide kosong)','selnone']];}
  });
  /* gambar yang diedit disimpan ke .pptx dengan efek "dipanggang" ke dalam gambar */
  const rrPath=(g,x,y,w,h,r)=>{g.beginPath();if(r===-1)g.ellipse(x+w/2,y+h/2,w/2,h/2,0,0,Math.PI*2);else if(r>0&&g.roundRect)g.roundRect(x,y,w,h,Math.min(r,w/2,h/2));else g.rect(x,y,w,h);};
  async function bakePic(o){
    const c=o.crop||{},has=(o.br!=null&&o.br!==100)||(o.co!=null&&o.co!==100)||(o.sat!=null&&o.sat!==100)||(o.eff&&o.eff!=='none')||c.l||c.t||c.r||c.b||o.rad||(o.stroke&&+o.sw>0)||o.fh||o.fv;
    if(!has||!/^data:/.test(o.img))return o;
    try{
      const im=await loadImg(o.img),l=(+c.l||0)/100,t=(+c.t||0)/100,r=(+c.r||0)/100,b=(+c.b||0)/100;
      const k=Math.min(2,2000/Math.max(o.w,o.h)),cw=Math.max(1,Math.round(o.w*k)),ch=Math.max(1,Math.round(o.h*k));
      const cv=document.createElement('canvas');cv.width=cw;cv.height=ch;const g=cv.getContext('2d');
      g.save();if(o.rad){rrPath(g,0,0,cw,ch,o.rad===-1?-1:o.rad*k);g.clip();}
      const f=picFilter(o);if(f)g.filter=f;
      if(o.fh||o.fv){g.translate(o.fh?cw:0,o.fv?ch:0);g.scale(o.fh?-1:1,o.fv?-1:1);}
      g.drawImage(im,im.naturalWidth*l,im.naturalHeight*t,Math.max(1,im.naturalWidth*(1-l-r)),Math.max(1,im.naturalHeight*(1-t-b)),0,0,cw,ch);
      g.restore();
      if(o.stroke&&+o.sw>0){const lw=o.sw*k;g.lineWidth=lw;g.strokeStyle=o.stroke;rrPath(g,lw/2,lw/2,cw-lw,ch-lw,o.rad===-1?-1:o.rad*k);g.stroke();}
      return Object.assign({},o,{img:cv.toDataURL('image/png'),fh:0,fv:0});
    }catch(e){return o;}
  }
  const bakeAll=()=>Promise.all(slides.map(async s=>Object.assign({},s,{objs:await Promise.all(s.objs.map(o=>o.img?bakePic(o):o))})));
  ctxReady=true;

  /* ===== event ===== */
  root.addEventListener('mousedown',e=>{
    if(!e.target.closest('.pm'))closePop();
    if(e.target.closest('.b,.tab,.status button,.pm button,.menu button,.clr,.pm .sw,.pm .mo'))e.preventDefault();
  });
  /* sentuhan di baris tab langsung menutup menu Berkas, walau jari sedikit bergeser (tanpa event click) */
  let menuClosedAt=0;
  root.addEventListener('pointerdown',e=>{if(!fm.hidden&&e.target.closest('.tabs')&&!e.target.closest('[data-a=menu]')){fm.hidden=true;menuClosedAt=Date.now();}},true);
  root.addEventListener('click',e=>{
    const fileOpen=!fm.hidden||Date.now()-menuClosedAt<700;if(!e.target.closest('.menu,[data-a=menu]'))fm.hidden=true;  /* klik di luar menu Berkas = tutup */
    const dd=e.target.closest('[data-dd]');if(dd){openDD(dd);return;}
    const ckb=e.target.closest('[data-ckm]');if(ckb){openCK(ckb);return;}
    const cl=e.target.closest('.clr');if(cl&&!e.target.closest('input')){openCP(cl);return;}
    const m=e.target.closest('[data-m]');if(m){if(m.dataset.m==='table')tablePicker(m);else openMenu(m,m.dataset.m);return;}
    const t=e.target.closest('[data-a],[data-tab]');if(!t)return;
    if(t.dataset.tab){
      const small=matchMedia('(max-width:700px),(max-height:500px)').matches;
      if(small&&!fileOpen&&t.classList.contains('on')&&!pp.classList.contains('rc')){pp.classList.add('rc');t.classList.remove('on');return;}
      pp.classList.remove('rc');pp.classList.toggle('ant',t.dataset.tab==='anim');$$('.tab[data-tab]').forEach(x=>x.classList.toggle('on',x===t));$$('[data-pane]').forEach(p=>p.hidden=p.dataset.pane!==t.dataset.tab);return;}
    const i=t.dataset.a.indexOf(':'),k=i<0?t.dataset.a:t.dataset.a.slice(0,i),v=i<0?undefined:t.dataset.a.slice(i+1);
    closePop();
    if(vwRec&&!/^(vwmac|vwrec|menu$|panduan$)/.test(k))vwRec.steps.push([k,v]);
    if(CMDS.has(k))cmd(k);else if(acts[k])acts[k](v);
    if(k!=='menu')fm.hidden=true;
  });
  const onSel=e=>{const s=e.target.dataset&&e.target.dataset.s;if(!s||!sels[s])return;
    if(e.type==='input'&&(e.target.tagName==='SELECT'||e.target.type==='number'))return;
    if(e.type==='input'&&e.target.type==='color'&&!['sfill','sline','color','ofill','oline','otc','tcfill','tbc'].includes(s))return;
    sels[s](e.target.value);if(e.target.hasAttribute('data-r'))e.target.selectedIndex=0;
    if(e.target.type==='color'){const sp=e.target.previousElementSibling;if(sp)sp.style.borderBottomColor=e.target.value;}};
  root.addEventListener('change',onSel);root.addEventListener('input',onSel);
  zr.oninput=e=>{autoFit=false;setScale(+e.target.value/100);};
  $('.desk').addEventListener('mousedown',()=>{fm.hidden=true;});

  /* kanvas: seleksi, geser, ubah ukuran, gambar */
  const pt=e=>{const q=(e.touches&&e.touches[0])||(e.changedTouches&&e.changedTouches[0])||e;const r=stg.getBoundingClientRect();return[(q.clientX-r.left)/scale,(q.clientY-r.top)/scale];};
  function drag(move,end){
    const mv=ev=>{if(ev.type==='touchmove'&&ev.cancelable)ev.preventDefault();move(ev);};
    const up=ev=>{removeEventListener('mousemove',mv);removeEventListener('mouseup',up);removeEventListener('touchmove',mv);removeEventListener('touchend',up);removeEventListener('touchcancel',up);end&&end(ev);};
    addEventListener('mousemove',mv);addEventListener('mouseup',up);addEventListener('touchmove',mv,{passive:false});addEventListener('touchend',up);addEventListener('touchcancel',up);
  }
  const applyGeom=(o,el)=>{Object.assign(el.style,{left:o.x+'px',top:o.y+'px',width:o.w+'px',height:o.h+'px'});const sv=el.querySelector('svg.bg');if(sv){sv.setAttribute('viewBox',`0 0 ${o.w} ${o.h}`);sv.innerHTML=shapeSVG(o);}};
  function guides(gx,gy){
    stg.querySelectorAll('.sg').forEach(x=>x.remove());
    const g1=s=>{const d=document.createElement('div');d.className='sg';d.style.cssText=s;stg.appendChild(d);};
    if(gx!=null)g1(`left:${gx}px;top:0;width:${1/scale}px;height:${H}px`);
    if(gy!=null)g1(`left:0;top:${gy}px;height:${1/scale}px;width:${W}px`);
  }
  function startMove(e){
    const [sx,sy]=pt(e),l=selObjs(),o0=l.map(o=>[o.x,o.y]),others=objs().filter(o=>!sel.includes(o.id));let moved=false;
    const bb={x:Math.min(...l.map(o=>o.x)),y:Math.min(...l.map(o=>o.y)),r:Math.max(...l.map(o=>o.x+o.w)),b:Math.max(...l.map(o=>o.y+o.h))};
    const snapAxis=(ed,tg)=>{const thr=6/scale;let best=null;ed.forEach(v=>tg.forEach(t=>{const d=t-v;if(Math.abs(d)<thr&&(best==null||Math.abs(d)<Math.abs(best.d)))best={d,t};}));return best;};
    drag(ev=>{if(pinching)return;const [x,y]=pt(ev);let dx=x-sx,dy=y-sy;if(!moved&&Math.hypot(dx,dy)*scale<3)return;moved=true;
      let gx=null,gy=null;
      if(!vwSnap&&!ev.altKey){ /* garis panduan pintar: tepi/tengah slide dan objek lain */
        const X=[0,W/2,W],Y=[0,H/2,H];others.forEach(o=>{X.push(o.x,o.x+o.w/2,o.x+o.w);Y.push(o.y,o.y+o.h/2,o.y+o.h);});
        const bx=snapAxis([bb.x+dx,(bb.x+bb.r)/2+dx,bb.r+dx],X),by=snapAxis([bb.y+dy,(bb.y+bb.b)/2+dy,bb.b+dy],Y);
        if(bx){dx+=bx.d;gx=bx.t;}if(by){dy+=by.d;gy=by.t;}}
      guides(gx,gy);
      l.forEach((o,i)=>{o.x=vsn(Math.round(o0[i][0]+dx));o.y=vsn(Math.round(o0[i][1]+dy));const el=elOf(o.id);el.style.left=o.x+'px';el.style.top=o.y+'px';});ctxFill();},
      ()=>{guides(null,null);if(moved)commit();if(painting)applyPaint();});
  }
  function startResize(e,h){
    const o=byId(sel[0]),el=elOf(o.id),[sx,sy]=pt(e),b={x:o.x,y:o.y,w:o.w,h:o.h},th=(o.rot||0)*Math.PI/180,cs=Math.cos(th),sn=Math.sin(th);
    const R=(x,y)=>[x*cs-y*sn,x*sn+y*cs],hx=h.includes('e')?1:h.includes('w')?-1:0,hy=h.includes('s')?1:h.includes('n')?-1:0,corner=hx&&hy,ratio=b.w/b.h;
    const A=R(-hx*b.w/2,-hy*b.h/2),AW=[b.x+b.w/2+A[0],b.y+b.h/2+A[1]]; /* titik jangkar (sisi seberang) tetap diam, juga saat objek diputar */
    drag(ev=>{const [x,y]=pt(ev),dx=x-sx,dy=y-sy,ldx=dx*cs+dy*sn,ldy=-dx*sn+dy*cs;
      let nw=hx?Math.max(12,b.w+hx*ldx):b.w,nh=hy?Math.max(12,b.h+hy*ldy):b.h;
      if(corner&&(isLock(o)||ev.shiftKey)){const k=Math.max(nw/b.w,nh/b.h);nw=Math.max(12,b.w*k);nh=nw/ratio;}
      const N=R(-hx*nw/2,-hy*nh/2);o.w=Math.round(nw);o.h=Math.round(nh);o.x=Math.round(AW[0]-N[0]-o.w/2);o.y=Math.round(AW[1]-N[1]-o.h/2);
      applyGeom(o,el);ctxFill();},commit);
  }
  function startRotate(e){
    const o=byId(sel[0]),el=elOf(o.id),cx=o.x+o.w/2,cy=o.y+o.h/2;
    drag(ev=>{const [x,y]=pt(ev);let a=Math.atan2(y-cy,x-cx)*180/Math.PI+90;a=((a%360)+360)%360;
      const s=Math.round(a/15)*15;if(ev.shiftKey||Math.abs(a-s)<3)a=s;a=Math.round(a)%360;o.rot=a;el.style.transform=`rotate(${a}deg)`;ctxFill();},commit);
  }
  function editShape(el){el.classList.add('edt');const t=el.querySelector('.tx');if(!t)return;t.focus();const r=document.createRange();r.selectNodeContents(t);r.collapse(false);const s=getSelection();s.removeAllRanges();s.addRange(r);}
  function pinch(e){
    const o=byId(sel[0]),el=o&&elOf(o.id);if(!o||!el||e.touches.length<2)return;e.preventDefault();pinching=true;
    const dist=ev=>Math.hypot(ev.touches[0].clientX-ev.touches[1].clientX,ev.touches[0].clientY-ev.touches[1].clientY),d0=dist(e)||1,b={x:o.x,y:o.y,w:o.w,h:o.h};let ch=false;
    const mv=ev=>{if(ev.touches.length<2)return;ev.preventDefault();const k=Math.max(.1,dist(ev)/d0);ch=true;
      o.w=Math.max(12,Math.round(b.w*k));o.h=Math.max(12,Math.round(b.h*k));o.x=Math.round(b.x+b.w/2-o.w/2);o.y=Math.round(b.y+b.h/2-o.h/2);applyGeom(o,el);ctxFill();};
    const up=ev=>{if(ev.touches&&ev.touches.length>0)return;pinching=false;removeEventListener('touchmove',mv);removeEventListener('touchend',up);removeEventListener('touchcancel',up);if(ch)commit();};
    addEventListener('touchmove',mv,{passive:false});addEventListener('touchend',up);addEventListener('touchcancel',up);
  }
  /* sentuhan (HP): geser, ubah ukuran, putar, cubit untuk skala, ketuk 2x untuk edit teks bentuk */
  let lastTap={t:0,id:null};
  stg.addEventListener('touchstart',e=>{
    if(drawing)return;
    if(e.touches.length===2&&sel.length===1){pinch(e);return;}
    if(e.touches.length>1)return;
    const tg=e.target,hd=tg.closest('.hd'),rh=tg.closest('.rh');
    if(hd){e.preventDefault();startResize(e,hd.dataset.h);return;}
    if(rh){e.preventDefault();startRotate(e);return;}
    const el=tg.closest('.ob');if(!el)return;
    const o=byId(el.dataset.id);if(!o)return;
    const ed=tg.closest('.ed'),editing=el.classList.contains('edt');
    if(ed||((o.k==='sh'||o.media)&&!editing)){
      e.preventDefault();const now=Date.now();
      if(!sel.includes(o.id)||sel.length>1){sel=[o.id];getSelection().removeAllRanges();lastR=null;decorate();}
      if(lastTap.id===o.id&&now-lastTap.t<350&&o.k==='sh'&&!o.img&&!o.media&&o.shape!=='line'&&o.shape!=='arrow'){lastTap={t:0,id:null};editShape(el);return;}
      lastTap={t:now,id:o.id};startMove(e);
    }
  },{passive:false});
  function startDraw(e){
    const [sx,sy]=pt(e),id=drawing,mq=document.createElement('div');mq.className='mq';stg.appendChild(mq);
    drag(ev=>{const [x,y]=pt(ev);Object.assign(mq.style,{left:Math.min(sx,x)+'px',top:Math.min(sy,y)+'px',width:Math.abs(x-sx)+'px',height:Math.abs(y-sy)+'px'});},
      ev=>{const [x,y]=pt(ev);mq.remove();drawing=null;stg.classList.remove('draw');
        let w=Math.abs(x-sx),h=Math.abs(y-sy),px=Math.min(sx,x),py=Math.min(sy,y);const click=w<8&&h<8;
        if(id==='tb'){const dv=drawVert;drawVert=false;if(click){w=dv?60:360;h=dv?360:60;}addObj(mk({k:'tb',vert:dv?'v90':'h',x:Math.round(px),y:Math.round(py),w:Math.round(Math.max(w,60)),h:Math.round(Math.max(h,40))}),true);return;}
        const ln=id==='line'||id==='arrow';
        const lib=window.ShapeCat,ex=!SHAPES.some(s=>s[0]===id)&&lib.kinds[id];
        if(ex){const open=lib.open.includes(id);if(click){w=180;h=140;px=sx-w/2;py=sy-h/2;}
          addObj(mk({k:'sh',shape:'custom',geom:{xml:`<a:prstGeom prst="${id}"><a:avLst/></a:prstGeom>`,paths:[{d:ex,w:100,h:100,fill:open?0:1,stroke:1}]},x:Math.round(px),y:Math.round(py),w:Math.round(Math.max(w,24)),h:Math.round(Math.max(h,24)),fill:open?'':'#5b9bd5',stroke:'#41719c',sw:1,anchor:'m',ts:{color:open?'#000':'#fff',align:'center'}}),false);return;}
        if(click){w=ln?300:220;h=ln?24:ln?24:140;px=sx-w/2;py=sy-h/2;}else if(ln)h=Math.max(24,h);
        addObj(mk(ln?{k:'sh',shape:id,x:Math.round(px),y:Math.round(py),w:Math.round(w),h:24,stroke:'#5b9bd5',sw:2.25}:
          {k:'sh',shape:id,x:Math.round(px),y:Math.round(py),w:Math.round(Math.max(w,24)),h:Math.round(Math.max(h,24)),fill:'#5b9bd5',stroke:'#41719c',sw:1,anchor:'m',ts:{color:'#fff',align:'center'}}),false);});
  }
  function startMarquee(e,add){
    const [sx,sy]=pt(e),mq=document.createElement('div');mq.className='mq';stg.appendChild(mq);const base=add?[...sel]:[];
    drag(ev=>{const [x,y]=pt(ev),l=Math.min(sx,x),t=Math.min(sy,y),r=Math.max(sx,x),b=Math.max(sy,y);
      Object.assign(mq.style,{left:l+'px',top:t+'px',width:r-l+'px',height:b-t+'px'});
      sel=[...new Set([...base,...objs().filter(o=>o.x<r&&o.x+o.w>l&&o.y<b&&o.y+o.h>t).map(o=>o.id)])];decorate();},()=>mq.remove());
  }
  stg.addEventListener('mousedown',e=>{
    if(e.button)return;
    if(e.target.closest('.cm'))return;
    if(drawing){e.preventDefault();startDraw(e);return;}
    const hd=e.target.closest('.hd');if(hd){e.preventDefault();startResize(e,hd.dataset.h);return;}
    const rh=e.target.closest('.rh');if(rh){e.preventDefault();startRotate(e);return;}
    const el=e.target.closest('.ob');
    if(!el){getSelection().removeAllRanges();lastR=null;if(document.activeElement&&document.activeElement!==document.body)document.activeElement.blur();
      if(!e.shiftKey){sel=[];decorate();}e.preventDefault();stg.focus({preventScroll:true});startMarquee(e,e.shiftKey);if(painting)applyPaint();return;}
    const o=byId(el.dataset.id),ed=e.target.closest('.ed'),inTx=!!e.target.closest('.tx')&&(o.k!=='sh'||el.classList.contains('edt'));
    if(ed||((o.k==='sh'||o.media)&&!el.classList.contains('edt'))){
      e.preventDefault();
      if(e.shiftKey)sel=sel.includes(o.id)?sel.filter(x=>x!==o.id):[...sel,o.id];else if(!sel.includes(o.id))sel=[o.id];
      getSelection().removeAllRanges();lastR=null;decorate();stg.focus({preventScroll:true});startMove(e);return;}
    if(!inTx){e.preventDefault();const t=el.querySelector('.tx');if(t){sel=[o.id];decorate();t.focus();const r=document.createRange();r.selectNodeContents(t);r.collapse(false);const s=getSelection();s.removeAllRanges();s.addRange(r);}return;}
    if(sel.length!==1||sel[0]!==o.id){sel=[o.id];decorate();}
  });
  stg.addEventListener('dblclick',e=>{const el=e.target.closest('.ob'),o=el&&byId(el.dataset.id);
    if(o&&o.k==='sh'&&o.shape!=='line'&&o.shape!=='arrow'){el.classList.add('edt');const t=el.querySelector('.tx');t.focus();const r=document.createRange();r.selectNodeContents(t);r.collapse(false);const s=getSelection();s.removeAllRanges();s.addRange(r);}});
  stg.addEventListener('mouseup',e=>{if(painting&&(selectedText()||sel.length))setTimeout(applyPaint,0);syncUI();});
  stg.addEventListener('focusin',e=>{const t=e.target.closest&&e.target.closest('.tx');if(!t)return;const el=t.closest('.ob'),o=byId(el.dataset.id);if(!o)return;
    if(sel.length!==1||sel[0]!==o.id){sel=[o.id];decorate();}
    if(o.bul&&!t.textContent.trim()&&!t.querySelector('li')){t.innerHTML='<ul><li><br></li></ul>';const li=t.querySelector('li'),r=document.createRange();r.selectNodeContents(li);r.collapse(true);const s=getSelection();s.removeAllRanges();s.addRange(r);}});
  stg.addEventListener('focusout',e=>{const t=e.target.closest&&e.target.closest('.tx');if(t&&!t.textContent.trim()&&!t.querySelector('img,table'))t.innerHTML='';});
  stg.addEventListener('input',e=>{if(e.target.closest('.tx'))commitSoon();});
  stg.addEventListener('paste',e=>{const t=e.target.closest&&e.target.closest('.tx');if(!t)return;e.preventDefault();const x=(e.clipboardData||window.clipboardData).getData('text/plain');if(x)document.execCommand('insertText',false,x);});
  stg.addEventListener('keydown',e=>{
    const intx=e.target.closest&&e.target.closest('.tx');
    if(e.key==='Escape'){if(drawing){drawing=null;stg.classList.remove('draw');return;}if(painting){painting=null;stg.classList.remove('paint');return;}
      if(intx){e.preventDefault();intx.blur();getSelection().removeAllRanges();lastR=null;stg.focus({preventScroll:true});}else{sel=[];decorate();}return;}
    if(e.key==='Tab'&&intx){const s=getSelection(),n=s.anchorNode,el=n&&(n.nodeType===3?n.parentElement:n),td=el&&el.closest&&el.closest('td');
      if(td&&intx.contains(td)){e.preventDefault();const tb=td.closest('table'),cells=[...tb.querySelectorAll('td')],i=cells.indexOf(td);let nx=cells[i+(e.shiftKey?-1:1)];
        if(!nx&&!e.shiftKey){const last=tb.rows.length-1,nr=trowAdd(tb,last+1,last);
          if(!tb.dataset.sz)nr.querySelectorAll('td').forEach(c=>{c.innerHTML='<br>';c.style.background=(tb.rows.length-1)%2?'#cfd5ea':'#e9ebf5';c.style.color='#000000';c.style.fontWeight='';});
          nx=nr.cells[0];const ob=intx.closest('.ob'),o=byId(ob.dataset.id);if(o){o.h+=46;ob.style.height=o.h+'px';}}
        if(nx){const r=document.createRange();r.selectNodeContents(nx);s.removeAllRanges();s.addRange(r);}commitSoon();return;}}
    if(intx||!sel.length)return;
    const k=e.key;
    if(k==='Delete'||k==='Backspace'){e.preventDefault();delSel();}
    else if(k==='Enter'){const t=elOf(sel[0]).querySelector('.tx');if(t){e.preventDefault();t.focus();const r=document.createRange();r.selectNodeContents(t);r.collapse(false);const s=getSelection();s.removeAllRanges();s.addRange(r);}}
    else if(k.startsWith('Arrow')){e.preventDefault();const st=e.ctrlKey?1:8,d={ArrowLeft:[-st,0],ArrowRight:[st,0],ArrowUp:[0,-st],ArrowDown:[0,st]}[k];
      selObjs().forEach(o=>{o.x+=d[0];o.y+=d[1];const el=elOf(o.id);el.style.left=o.x+'px';el.style.top=o.y+'px';});commitSoon();}
  });
  notes.addEventListener('input',()=>{S0().notes=notes.textContent.trim()?notes.innerHTML:'';commitSoon();});

  /* panel slide & penyortir */
  const listClick=e=>{const t=e.target.closest('.th,.th2,.sec');if(!t)return;go(+(t.dataset.i??t.dataset.sec));};
  thumbsEl.addEventListener('click',listClick);sorter.addEventListener('click',listClick);
  sorter.addEventListener('dblclick',e=>{if(e.target.closest('.th2'))acts.vnormal();});
  const ctx=e=>{const t=e.target.closest('.th,.th2');if(!t)return;e.preventDefault();go(+t.dataset.i);
    pop([['Slide Baru','newslide'],['Duplikat Slide','dup'],['Hapus Slide','delslide'],'-',['Mulai dari Slide Ini','show'],['Sembunyikan / Tampilkan Slide','hideslide']],e.clientX,e.clientY);};
  thumbsEl.addEventListener('contextmenu',ctx);sorter.addEventListener('contextmenu',ctx);
  acts.dup=()=>{sync();const c=JSON.parse(JSON.stringify(S0()));delete c.sec;delete c.cid;c.objs.forEach(o=>o.id='o'+(uid++));slides.splice(cur+1,0,c);cur++;sel=[];draw();notes.innerHTML=c.notes||'';commit();};
  acts.delslide=()=>{sync();if(slides.length===1)slides=[mkSlide('title')];else{slides.splice(cur,1);if(cur>=slides.length)cur=slides.length-1;}sel=[];draw();notes.innerHTML=S0().notes||'';commit();};
  thumbsEl.addEventListener('keydown',e=>{
    if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();acts.delslide();}
    else if(e.key==='Enter'){e.preventDefault();newSlide();}
    else if(e.key==='ArrowDown'||e.key==='ArrowRight'){e.preventDefault();go(cur+1);}
    else if(e.key==='ArrowUp'||e.key==='ArrowLeft'){e.preventDefault();go(cur-1);}});
  const dnd=(host)=>{
    host.addEventListener('dragstart',e=>{const t=e.target.closest('.th,.th2');if(!t)return;sync();sortFrom=+t.dataset.i;e.dataTransfer.effectAllowed='move';e.dataTransfer.setData('text/plain',String(sortFrom));});
    host.addEventListener('dragover',e=>{if(sortFrom==null)return;const t=e.target.closest('.th,.th2');if(!t)return;e.preventDefault();$$('.dr').forEach(x=>x.classList.remove('dr'));t.classList.add('dr');});
    host.addEventListener('drop',e=>{const t=e.target.closest('.th,.th2');if(!t||sortFrom==null)return;e.preventDefault();const to=+t.dataset.i,from=sortFrom;sortFrom=null;
      if(to!==from){const [m]=slides.splice(from,1);slides.splice(to,0,m);cur=to;sel=[];draw();commit();}$$('.dr').forEach(x=>x.classList.remove('dr'));});
    host.addEventListener('dragend',()=>{sortFrom=null;$$('.dr').forEach(x=>x.classList.remove('dr'));});
  };
  dnd(thumbsEl);dnd(sorter);

  root.addEventListener('keydown',e=>{
    if(!(e.ctrlKey||e.metaKey))return;const k=e.key.toLowerCase(),intx=e.target.closest&&e.target.closest('.tx'),inInput=e.target.matches&&e.target.matches('input[type=text],input[type=number],.notes');
    if(k==='z'&&!inInput){e.preventDefault();undo();}else if(k==='y'&&!inInput){e.preventDefault();redo();}
    else if(k==='s'){e.preventDefault();acts.save();}
    else if(k==='o'){e.preventDefault();acts.open();}
    else if(k==='f'||k==='h'){e.preventDefault();showFind();}
    else if(k==='k'&&!inInput){e.preventDefault();acts.hlink();}
    else if(k==='m'){e.preventDefault();newSlide();}
    else if(!intx&&!inInput&&sel.length&&(k==='c'||k==='x'||k==='v'||k==='d')){
      if(k==='c'){e.preventDefault();copyObjs();}else if(k==='x'){e.preventDefault();if(copyObjs())delSel();}
      else if(k==='v'&&clip){e.preventDefault();pasteObjs();}else if(k==='d'){e.preventDefault();if(copyObjs())pasteObjs();}}
  });
  f1.addEventListener('keydown',e=>{if(e.key==='Enter')findNext();});f1.addEventListener('input',()=>{fk=-1;sync();showCount();});
  if(window.ResizeObserver){let rt=0;new ResizeObserver(()=>{clearTimeout(rt);rt=setTimeout(()=>{if(root.isConnected&&autoFit&&view==='normal')fit();},80);}).observe(desk);}

  /* ===== menu TINJAU ===== */
  const LANGS=[['id-ID','Indonesia'],['en-US','Inggris (AS)'],['en-GB','Inggris (Inggris Raya)'],['ms-MY','Melayu'],['es-ES','Spanyol'],['fr-FR','Prancis'],['de-DE','Jerman'],['nl-NL','Belanda'],['ja-JP','Jepang'],['zh-CN','Mandarin (Sederhana)'],['ko-KR','Korea'],['ar-SA','Arab']];
  const LNAME=c=>(LANGS.find(l=>l[0]===c)||[c,c])[1];
  let rvL='id-ID',rvSp=true,rvSh=true,rvA=null,rvC=null,rvMode='cm',rvN=1;
  const cpEl=()=>$('.cpane'),cpOpen=()=>!cpEl().hidden;
  const allCm=()=>{const L=[];slides.forEach((s,si)=>(s.comments||[]).forEach((c,ci)=>L.push({si,ci,c})));return L;};
  const nowStr=()=>new Date().toLocaleString('id-ID',{dateStyle:'medium',timeStyle:'short'});
  const trunc=(t,n)=>{t=String(t).replace(/\s+/g,' ').trim();return t.length>n?t.slice(0,n)+'…':t;};
  const goSlide=i=>{sync();cur=Math.max(0,Math.min(slides.length-1,i));sel=[];draw();notes.innerHTML=S0().notes||'';thumbs();};
  const openUrl=u=>{window.open(u,'_blank','noopener');};

  function updRev(){
    const has=allCm().length>0;
    if(rvA&&!((slides[rvA.si]||{}).comments||[])[rvA.ci])rvA=null;
    const on={cm:has,cma:!!rvA,cmp:!!rvC,cmpn:!!(rvC&&rvC.items.length)};
    $$('[data-rv]').forEach(b=>{b.disabled=!on[b.dataset.rv];});
    $$('.stg .cm').forEach(el=>el.classList.toggle('on',!!rvA&&rvA.si===cur&&+el.dataset.ci===rvA.ci));
    $$('.stg .tx').forEach(t=>{t.lang=rvL;t.spellcheck=rvSp;});
    pp.classList.toggle('hidecm',!rvSh);
    const sp=$$('.status .s')[0];if(sp&&sp.children[1])sp.children[1].textContent='BAHASA '+LNAME(rvL).toUpperCase();
    $$('.stg .ob').forEach(el=>el.classList.remove('rvch','rvhl'));
    if(rvC){const s=S0();rvC.items.forEach((it,k)=>{if(it.sv&&it.sv===s.rv&&it.oid){const el=elOf(it.oid);if(el){el.classList.add('rvch');if(k===rvC.idx)el.classList.add('rvhl');}}});}
    if(cpOpen())rvPane();
  }

  /* panel samping: komentar & peninjauan */
  function rvOpen(mode){rvMode=mode;cpEl().hidden=false;pp.classList.add('cpo');rvPane();if(autoFit)fit();}
  function rvClose(){cpEl().hidden=true;pp.classList.remove('cpo');if(autoFit)fit();}
  function rvPane(){
    const L=$('.cpl');$('.cph').textContent=rvMode==='cm'?'Komentar':'Peninjauan';
    if(rvMode==='cm'){
      const A=allCm();
      L.innerHTML=A.length?A.map(({si,ci,c})=>`<div class="ci${rvA&&rvA.si===si&&rvA.ci===ci?' on':''}" data-si="${si}" data-ci="${ci}"><div class="cmeta"><b>${esc(c.a||'Pengguna')}</b><span>Slide ${si+1}</span></div>${c.d?`<small>${esc(c.d)}</small>`:''}<div>${esc(c.t)}</div></div>`).join(''):'<div class="am">Belum ada komentar. Pilih Komentar Baru untuk menambahkan.</div>';
    }else if(!rvC){
      L.innerHTML='<div class="am">Belum ada peninjauan. Pilih Bandingkan untuk membandingkan dengan berkas .pptx lain.</div>';
    }else{
      const I=rvC.items;
      L.innerHTML=`<div class="am">Dibandingkan dengan <b>${esc(rvC.name)}</b><br>${I.length?I.length+' perubahan tersisa':'Semua perubahan sudah ditangani'}</div>`+I.map((it,k)=>`<div class="ri${k===rvC.idx?' on':''}" data-k="${k}"><div class="cmeta"><b>${esc(it.label)}</b><span>${it.t==='addslide'?'Slide '+(it.pos+1):'Slide '+(slides.findIndex(s=>s.rv===it.sv)+1)}</span></div>${it.t==='text'?`<div><del>${esc(trunc(textOf(it.from),60))}</del><br><ins>${esc(trunc(textOf(it.to),60))}</ins></div>`:it.obj?`<div><ins>${esc(trunc(textOf(it.obj.html||''),60)||'(objek)')}</ins></div>`:''}<div class="rb"><button data-acc="${k}">Terima</button><button data-rej="${k}">Tolak</button></div></div>`).join('');
    }
  }
  cpEl().addEventListener('click',e=>{
    const a=e.target.closest('[data-acc]'),r=e.target.closest('[data-rej]');
    if(a){rvDo([rvC.items[+a.dataset.acc]],true);return;}
    if(r){rvDo([rvC.items[+r.dataset.rej]],false);return;}
    const c=e.target.closest('.ci');if(c){rvGoCm(+c.dataset.si,+c.dataset.ci);return;}
    const i=e.target.closest('.ri');if(i)rvGoItem(+i.dataset.k);
  });

  /* komentar */
  function rvGoCm(si,ci){rvA={si,ci};goSlide(si);}
  function addCm(t){
    sync();const s=S0();s.comments=s.comments||[];const o=selObjs()[0];
    const x=o?Math.max(4,Math.min(W-40,o.x+o.w-13)):W-52,y=o?Math.max(4,o.y-13):16+s.comments.length*34;
    s.comments.push({t,x,y,a:'Pengguna',d:nowStr()});rvA={si:cur,ci:s.comments.length-1};draw();commit();rvOpen('cm');toast('Komentar ditambahkan');
  }
  function cmStep(d){
    const A=allCm();if(!A.length)return toast('Belum ada komentar');
    let k=rvA?A.findIndex(x=>x.si===rvA.si&&x.ci===rvA.ci):-1;
    if(k<0)k=d>0?A.findIndex(x=>x.si>=cur)-1:A.length;if(k<-1)k=-1;
    let n=k+d;if(n>=A.length){n=0;toast('Kembali ke komentar pertama');}if(n<0){n=A.length-1;toast('Kembali ke komentar terakhir');}
    rvGoCm(A[n].si,A[n].ci);
  }
  function delCm(scope){
    sync();
    if(scope==='one'){if(!rvA)return toast('Pilih komentar terlebih dahulu (klik ikon 💬 atau item di panel)');slides[rvA.si].comments.splice(rvA.ci,1);rvA=null;}
    else if(scope==='slide'){if(!(S0().comments||[]).length)return toast('Slide ini tidak punya komentar');S0().comments=[];}
    else{slides.forEach(s=>{s.comments=[];});}
    draw();commit();toast('Komentar dihapus');
  }

  /* ejaan */
  function spellScan(){
    sync();const R=[];
    slides.forEach((s,si)=>s.objs.forEach(o=>{
      const t=textOf(o.html||'');if(!t.trim())return;let m;
      const d=/(?<![\p{L}\p{N}])(\p{L}+)(\s+\1)(?![\p{L}\p{N}])/giu;while((m=d.exec(t)))R.push({si,k:'Kata ganda',s:m[0]});
      const sp=/\S* {2,}\S*/g;while((m=sp.exec(t)))R.push({si,k:'Spasi ganda',s:m[0]});
      const pu=/\S+ +[,.;:!?]/g;while((m=pu.exec(t)))R.push({si,k:'Spasi sebelum tanda baca',s:m[0]});
    }));
    return R;
  }
  function spellFix(){
    sync();let n=0;
    slides.forEach(s=>s.objs.forEach(o=>{
      if(!o.html)return;const d=document.createElement('div');d.innerHTML=o.html;
      const w=document.createTreeWalker(d,NodeFilter.SHOW_TEXT);let tn;
      while((tn=w.nextNode())){const a=tn.nodeValue;
        const b=a.replace(/(?<![\p{L}\p{N}])(\p{L}+)(\s+\1)+(?![\p{L}\p{N}])/giu,'$1').replace(/(\S) {2,}/g,'$1 ').replace(/(\S) +([,.;:!?])/g,'$1$2');
        if(b!==a){tn.nodeValue=b;n++;}}
      if(n)o.html=d.innerHTML;
    }));
    return n;
  }
  function rvSpellDlg(){
    const R=spellScan();
    const body=`<div style="font-size:12px;color:#666;margin-bottom:6px">Kamus memakai pemeriksa ejaan bawaan peramban (garis bawah merah pada teks). Di sini juga diperiksa kata ganda, spasi ganda, dan spasi sebelum tanda baca.</div>`+
      `<label><input type="checkbox" class="sps"${rvSp?' checked':''}> Tampilkan garis bawah ejaan</label>`+
      `<div style="max-height:200px;overflow:auto;margin-top:8px;border:1px solid #ddd">${R.length?R.slice(0,100).map(r=>`<div style="padding:4px 8px;border-bottom:1px solid #eee"><b>${r.k}</b> — slide ${r.si+1}: “${esc(trunc(r.s,50))}”</div>`).join(''):'<div style="padding:10px;color:#3d7a3d">Tidak ditemukan masalah.</div>'}</div>`;
    dlg('Ejaan',body,[R.length?['Perbaiki Semua',bg=>{rvSp=bg.querySelector('.sps').checked;const n=spellFix();draw();commit();toast(n?'Diperbaiki pada '+n+' bagian teks':'Tidak ada yang diubah');},0]:null,['Tutup',bg=>{rvSp=bg.querySelector('.sps').checked;updRev();},1]].filter(Boolean));
  }

  /* riset & tesaurus & terjemahan */
  const rvSel=()=>selectedText()?lastR.toString().trim():'';
  function rvResearch(){
    const q0=rvSel();
    dlg('Riset',`<label>Cari: <input type="text" class="rq" value="${esc(q0)}" style="width:260px"></label><label>Sumber: <select class="rs"><option value="w">Wikipedia (Indonesia)</option><option value="k">KBBI Daring</option><option value="g">Google</option></select></label><div style="font-size:12px;color:#666;margin-top:6px">Hasil dibuka di tab baru dan memerlukan koneksi internet.</div>`,
      [['Batal'],['Cari',bg=>{const q=bg.querySelector('.rq').value.trim();if(!q){toast('Masukkan kata kunci');return false;}const s=bg.querySelector('.rs').value,e=encodeURIComponent(q);
        openUrl(s==='w'?'https://id.wikipedia.org/w/index.php?search='+e:s==='k'?'https://kbbi.kemdikbud.go.id/entri/'+e:'https://www.google.com/search?q='+e);},1]]);
  }
  function rvThes(){const q=rvSel();if(!q)return toast('Pilih kata pada slide terlebih dahulu');openUrl('https://www.google.com/search?q='+encodeURIComponent('sinonim '+q));}
  function slideText(i){return slides[i].objs.map(o=>textOf(o.html||'').trim()).filter(Boolean).join('\n');}
  function rvTrans(scope){
    sync();let t='';
    if(scope==='sel'){t=rvSel();if(!t)return toast('Pilih teks pada slide terlebih dahulu');}
    else if(scope==='all')t=slides.map((s,i)=>slideText(i)).filter(Boolean).join('\n\n');
    else t=slideText(cur);
    if(!t)return toast('Tidak ada teks untuk diterjemahkan');
    const tl=rvL==='id-ID'?'en':'id';
    const bg=dlg('Terjemahkan',`<label>Teks:<textarea class="tt" rows="6" style="width:100%">${esc(t.slice(0,3000))}</textarea></label><label>Terjemahkan ke: <select class="tl">${LANGS.map(l=>`<option value="${l[0].split('-')[0]}"${l[0].split('-')[0]===tl?' selected':''}>${l[1]}</option>`).filter((x,i,a)=>a.indexOf(x)===i).join('')}</select></label><div style="font-size:12px;color:#666;margin-top:6px">Terjemahan dibuka di Google Terjemahan (tab baru, perlu internet). Maksimum 3.000 karakter.</div>`,
      [['Batal'],['Terjemahkan',bg=>{const x=bg.querySelector('.tt').value.trim();if(!x){toast('Teks kosong');return false;}openUrl('https://translate.google.com/?sl=auto&tl='+bg.querySelector('.tl').value+'&op=translate&text='+encodeURIComponent(x));},1]]);
  }

  /* bandingkan */
  async function rvCompare(){
    const f=(await pick('.pptx',false))[0];if(!f)return;
    if(!/\.pptx$/i.test(f.name))return toast('Hanya berkas .pptx yang bisa dibandingkan');
    try{
      toast('Membandingkan dengan '+f.name+'…',60000);
      await lib('jszip',()=>window.JSZip);await lib('pptxio',()=>window.PptxIO);
      const r=await PptxIO.read(await f.arrayBuffer(),window.JSZip);
      const other=r.slides.map(s=>({layout:s.layout,notes:s.notes||'',bg:s.bg,bgf:s.bgf,objs:s.objs.map(o=>mk(o.k==='ph'?Object.assign({},o,{ph:PH[o.role]||PH.body}):o))})).map((n,i)=>Object.assign(n,anPick(r.slides[i],n.objs)));
      sync();slides.forEach(s=>{if(!s.rv)s.rv='r'+(rvN++);});
      const items=[],tb=s=>s.objs.filter(o=>textOf(o.html||'').trim());
      for(let i=0;i<Math.max(slides.length,other.length);i++){
        if(i>=slides.length){items.push({t:'addslide',pos:i,slide:other[i],label:'Slide ditambahkan'});continue;}
        const s=slides[i];
        if(i>=other.length){items.push({t:'delslide',sv:s.rv,label:'Slide dihapus'});continue;}
        const a=tb(s),b=tb(other[i]);
        for(let k=0;k<Math.max(a.length,b.length);k++){
          if(a[k]&&b[k]){if(textOf(a[k].html).trim()!==textOf(b[k].html).trim())items.push({t:'text',sv:s.rv,oid:a[k].id,from:a[k].html,to:b[k].html,label:'Teks diubah'});}
          else if(b[k])items.push({t:'newobj',sv:s.rv,obj:b[k],label:'Objek teks ditambahkan'});
          else items.push({t:'delobj',sv:s.rv,oid:a[k].id,label:'Objek teks dihapus'});
        }
      }
      $$('.toast').forEach(x=>x.remove());
      if(!items.length){rvC=null;draw();return toast('Tidak ada perbedaan teks/slide dengan '+f.name);}
      rvC={name:f.name,items,idx:0};rvOpen('rv');rvGoItem(0);
      toast(items.length+' perubahan ditemukan. Gunakan Terima / Tolak.');
    }catch(e){toast('Gagal membandingkan: '+e.message,6000);}
  }
  function itemSlide(it){return it.sv?slides.findIndex(s=>s.rv===it.sv):Math.min(it.pos,slides.length-1);}
  function rvGoItem(k){if(!rvC||!rvC.items.length)return;rvC.idx=((k%rvC.items.length)+rvC.items.length)%rvC.items.length;const si=itemSlide(rvC.items[rvC.idx]);goSlide(si<0?cur:si);}
  function rvApply(it){
    const si=it.sv?slides.findIndex(s=>s.rv===it.sv):-1,s=slides[si];
    if(it.t==='text'){const o=s&&s.objs.find(x=>x.id===it.oid);if(o)o.html=it.to;}
    else if(it.t==='newobj'&&s){const c=JSON.parse(JSON.stringify(it.obj));delete c.id;s.objs.push(mk(c));}
    else if(it.t==='delobj'&&s)s.objs=s.objs.filter(x=>x.id!==it.oid);
    else if(it.t==='delslide'&&s){if(slides.length===1)slides=[mkSlide('title')];else slides.splice(si,1);}
    else if(it.t==='addslide'){const c=JSON.parse(JSON.stringify(it.slide));c.objs=c.objs.map(o=>{o.id='o'+(uid++);return o;});c.rv='r'+(rvN++);slides.splice(Math.min(it.pos,slides.length),0,c);}
  }
  function rvDo(list,accept){
    if(!rvC||!list.length)return;sync();
    const prio=it=>it.t==='delslide'?1:it.t==='addslide'?2:0;
    if(accept)[...list].sort((a,b)=>prio(a)-prio(b)||(a.pos||0)-(b.pos||0)).forEach(rvApply);
    rvC.items=rvC.items.filter(x=>!list.includes(x));
    if(cur>=slides.length)cur=slides.length-1;
    rvC.idx=Math.min(rvC.idx,Math.max(0,rvC.items.length-1));sel=[];
    draw();thumbs();notes.innerHTML=S0().notes||'';if(accept)commit();
    if(rvC.items.length)rvGoItem(rvC.idx);else toast('Semua perubahan sudah ditangani. Pilih Akhiri Peninjauan untuk selesai.');
  }
  const rvCurItem=()=>rvC&&rvC.items[rvC.idx];
  const rvSlideItems=()=>rvC?rvC.items.filter(it=>it.sv&&it.sv===S0().rv):[];
  function rvEnd(){
    const fin=()=>{rvC=null;draw();if(rvMode==='rv')rvClose();toast('Peninjauan diakhiri');};
    if(rvC&&rvC.items.length)dlg('Akhiri Peninjauan',`<div>Masih ada ${rvC.items.length} perubahan yang belum ditangani. Perubahan tersebut akan ditolak (presentasi Anda tetap seperti sekarang).</div>`,[['Batal'],['Akhiri',()=>{fin();},1]]);
    else fin();
  }

  Object.assign(MENUS,{
    rvtrans:()=>[['Terjemahkan Teks yang Dipilih','rvtr:sel',PX.transl],['Terjemahkan Slide Ini','rvtr:slide',PX.transl],['Terjemahkan Seluruh Presentasi','rvtr:all',PX.transl]],
    rvlang:()=>LANGS.map(l=>[(rvL===l[0]?'✓ ':'\u2003')+l[1],'rvsetlang:'+l[0]]),
    rvdel:()=>[['Hapus','rvdel:one',PX.cmdel],['Hapus Semua Komentar pada Slide Ini','rvdel:slide'],['Hapus Semua Komentar dalam Presentasi','rvdel:all']],
    rvshow:()=>[[(rvSh?'✓ ':'\u2003')+'Tampilkan Markup','rvmarkup'],['\u2003Panel Komentar','rvcpane']],
    rvacc:()=>[['Terima Perubahan Ini','rvacc:one',PX.accept],['Terima Semua Perubahan pada Slide Ini','rvacc:slide'],['Terima Semua Perubahan','rvacc:all']],
    rvrej:()=>[['Tolak Perubahan Ini','rvrej:one',PX.reject],['Tolak Semua Perubahan pada Slide Ini','rvrej:slide'],['Tolak Semua Perubahan','rvrej:all']]
  });
  Object.assign(acts,{
    rvspell:rvSpellDlg,rvres:rvResearch,rvthes:rvThes,
    rvtr:v=>rvTrans(v),
    rvsetlang(v){rvL=v;updRev();toast('Bahasa pemeriksaan: '+LNAME(v));},
    comment(){
      const bg=dlg('Komentar Baru','<textarea class="cmt" rows="4" style="width:100%" placeholder="Tulis komentar…"></textarea>',
        [['Batal'],['Kirim',bg=>{const t=bg.querySelector('.cmt').value.trim();if(!t){toast('Tulis komentar terlebih dahulu');return false;}addCm(t);},1]]);
      const ta=bg.querySelector('.cmt');if(ta)ta.focus();
    },
    comments(){if(cpOpen()&&rvMode==='cm')rvClose();else rvOpen('cm');},
    rvdel:v=>delCm(v),
    rvcprev(){cmStep(-1);},rvcnext(){cmStep(1);},
    rvmarkup(){rvSh=!rvSh;updRev();},
    rvcpane(){rvOpen('cm');},
    rvpane(){rvClose();},
    rvrpane(){rvOpen('rv');},
    rvcmp:rvCompare,
    rvacc(v){const L=v==='all'?rvC.items.slice():v==='slide'?rvSlideItems():[rvCurItem()].filter(Boolean);rvDo(L,true);},
    rvrej(v){const L=v==='all'?rvC.items.slice():v==='slide'?rvSlideItems():[rvCurItem()].filter(Boolean);rvDo(L,false);},
    rvprev(){if(rvC)rvGoItem(rvC.idx-1);},rvnext(){if(rvC)rvGoItem(rvC.idx+1);},
    rvend:rvEnd
  });
  stg.addEventListener('click',e=>{const c=e.target.closest('.cm');if(!c)return;const ci=+c.dataset.ci;if(!(S0().comments||[])[ci])return;rvA={si:cur,ci};updRev();rvOpen('cm');});
  updRev();updDis();

  /* ===== menu TAMPILAN ===== */
  const vv=$('.vview');
  let vwRuler=false,vwGrid=false,vwGuide=false,vwSnap=false,vwGS=48,vwG={x:W/2,y:H/2},vwColor='color',vwWins=[],vwMaster=null,vwRec=null,vwMacros=[];
  let vwHO={n:6,h:'',f:'',date:1,num:1},vwNO={h:'',f:'',date:1,num:1,fs:14};
  try{vwMacros=JSON.parse(localStorage.getItem('ppt-macros')||'[]');}catch(e){vwMacros=[];}
  const vwSave=()=>{try{localStorage.setItem('ppt-macros',JSON.stringify(vwMacros));}catch(e){}};
  const vsn=v=>vwSnap&&vwGS?Math.round(v/vwGS)*vwGS:v;
  const objById=id=>{for(const s of slides){const o=s.objs.find(x=>x.id===id);if(o)return o;}return null;};

  function updView(){
    $$('[data-vw]').forEach(b=>{const k=b.dataset.vw;b.classList.toggle('on',k===view||k==='c-'+vwColor||(k==='notespane'&&!notes.hidden));});
    $$('[data-vc]').forEach(c=>{c.checked=c.dataset.vc==='ruler'?vwRuler:c.dataset.vc==='grid'?vwGrid:vwGuide;});
    pp.classList.toggle('vw-gray',vwColor==='gray');pp.classList.toggle('vw-bw',vwColor==='bw');
    vwWins=vwWins.filter(w=>{try{return !w.closed;}catch(e){return false;}});
    $$('[data-vwd=win]').forEach(b=>{b.disabled=!vwWins.length;});
  }

  /* penggaris, kisi, panduan */
  hold.insertAdjacentHTML('beforeend','<div class="rl rlh" hidden></div><div class="rl rlv" hidden></div><div class="gridov" hidden></div><div class="gd gx" hidden></div><div class="gd gy" hidden></div>');
  const rlh=hold.querySelector('.rlh'),rlv=hold.querySelector('.rlv'),gov=hold.querySelector('.gridov'),gdx=hold.querySelector('.gx'),gdy=hold.querySelector('.gy');
  function rulerSVG(w,h,pxcm,vert){
    const len=vert?h:w,n=Math.floor(len/pxcm*2),step=pxcm<16?2:1;let d='',t='';
    for(let i=0;i<=n;i++){const p=(i*pxcm/2).toFixed(1),cm=i/2,big=i%2===0,l=big?9:4;
      d+=vert?`M${17-l} ${p}H17`:`M${p} ${17-l}V17`;
      if(big&&cm%step===0&&cm>0)t+=vert?`<text x="2" y="${(+p+9).toFixed(1)}" font-size="9" fill="#555">${cm}</text>`:`<text x="${(+p+2).toFixed(1)}" y="9" font-size="9" fill="#555">${cm}</text>`;}
    return `<svg width="${w}" height="${h}"><path d="${d}" stroke="#777" stroke-width="1" fill="none"/>${t}</svg>`;
  }
  function vwLayout(){
    const w=W*scale,h=H*scale,pxcm=96/2.54*scale;
    rlh.hidden=rlv.hidden=!vwRuler;
    if(vwRuler){rlh.style.width=w+'px';rlv.style.height=h+'px';rlh.innerHTML=rulerSVG(w,17,pxcm,false);rlv.innerHTML=rulerSVG(17,h,pxcm,true);}
    gov.hidden=!vwGrid;if(vwGrid)gov.style.backgroundSize=(vwGS*scale)+'px '+(vwGS*scale)+'px';
    gdx.hidden=gdy.hidden=!vwGuide;
    gdx.style.left=(vwG.x*scale-4)+'px';gdy.style.top=(vwG.y*scale-4)+'px';
    gdx.title=(vwG.x/37.795).toFixed(1)+' cm';gdy.title=(vwG.y/37.795).toFixed(1)+' cm';
  }
  if(window.ResizeObserver)new ResizeObserver(()=>vwLayout()).observe(hold);
  [[gdx,'x',W],[gdy,'y',H]].forEach(([el,k,mx])=>el.addEventListener('mousedown',e=>{e.preventDefault();e.stopPropagation();
    drag(ev=>{const p=pt(ev);vwG[k]=Math.max(0,Math.min(mx,Math.round(p[k==='x'?0:1])));vwLayout();});}));
  root.addEventListener('change',e=>{const c=e.target.dataset&&e.target.dataset.vc;if(!c)return;
    if(c==='ruler')vwRuler=e.target.checked;else if(c==='grid')vwGrid=e.target.checked;else vwGuide=e.target.checked;vwLayout();updView();});

  /* tampilan outline & halaman catatan */
  function vwEnter(v){
    commit();view=v;$('.thumbs').hidden=true;$('.ws').hidden=true;sorter.hidden=true;vv.hidden=false;
    $$('.vb').forEach(b=>b.classList.remove('on'));vv.className='vview '+v;
    if(v==='outline')vwOutline();else vwNotes();updView();
  }
  function vwOutline(){
    vv.innerHTML=slides.map((s,i)=>{
      const t=s.objs.find(o=>o.k==='ph'&&o.role==='title'),b=s.objs.filter(o=>o.k==='ph'&&(o.role==='body'||o.role==='sub'));
      return `<div class="olr"><div class="oln" data-i="${i}" title="Buka slide ${i+1}">${i+1}</div><div class="olc">`+
        (t?`<div class="olt" contenteditable="true" data-oid="${t.id}" data-ph="(tanpa judul)">${esc(textOf(t.html||''))}</div>`:'<div class="olt dim">(tanpa judul)</div>')+
        b.map(o=>`<div class="olb" contenteditable="true" data-oid="${o.id}" data-ph="(kosong)">${lines(o.html||'').map(x=>'<div>'+esc(x)+'</div>').join('')}</div>`).join('')+`</div></div>`;}).join('');
  }
  function vwNotes(){
    vv.innerHTML=slides.map((s,i)=>`<div class="npg"><div class="npn">Slide ${i+1}</div>${thumbHTML(s,i,420,'npth')}<div class="npx" contenteditable="true" data-i="${i}" data-ph="Klik untuk menambahkan catatan">${s.notes||''}</div></div>`).join('');
  }
  vv.addEventListener('input',e=>{
    const t=e.target;
    if(t.dataset.oid){const o=objById(t.dataset.oid);if(!o)return;
      o.html=t.classList.contains('olt')?(t.textContent.trim()?'<div>'+esc(t.textContent.replace(/\n/g,' '))+'</div>':''):[...t.childNodes].map(n=>n.textContent).join('\n').split('\n').filter(x=>x.trim()).map(x=>'<div>'+esc(x)+'</div>').join('');
      if(S0().objs.includes(o))draw();commitSoon();}
    else if(t.classList.contains('npx')){const i=+t.dataset.i;slides[i].notes=t.textContent.trim()?t.innerHTML:'';if(i===cur)notes.innerHTML=slides[i].notes;commitSoon();}
  });
  vv.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.classList.contains('olt')){e.preventDefault();const n=e.target.parentElement.querySelector('.olb');if(n)n.focus();}});
  vv.addEventListener('click',e=>{const n=e.target.closest('.oln');if(n){goSlide(+n.dataset.i);acts.vnormal();}});
  const _vn=acts.vnormal,_vs=acts.vsorter;
  acts.vnormal=()=>{vv.hidden=true;_vn();updView();};
  acts.vsorter=()=>{vv.hidden=true;_vs();updView();};
  const _nt=acts.notes;acts.notes=e=>{_nt(e);updView();};

  /* master (slide / handout / catatan) */
  function vwApplyM(s){
    const m=vwMaster;if(!m)return;
    s.objs.forEach(o=>{if(o.k!=='ph')return;o.ts=o.ts||{};
      if(o.role==='title')Object.assign(o.ts,{font:m.tf,size:m.ts,color:m.tc});
      else if(o.role==='body')Object.assign(o.ts,{font:m.bf,size:m.bs,color:m.bc});
      else if(o.role==='sub')Object.assign(o.ts,{font:m.bf,color:m.bc});});
    if(m.useBg)s.bg=m.bg;
  }
  const fontSel=(c,v)=>`<select class="${c}">${FONTS.map(f=>`<option${f===v?' selected':''}>${f}</option>`).join('')}</select>`;
  function vwSlideMaster(){
    const m=vwMaster||{tf:'Calibri Light',ts:44,tc:'#000000',bf:'Calibri',bs:28,bc:'#000000',bg:'#ffffff',useBg:0};
    dlg('Master Slide',`<div style="font-size:12px;color:#666;margin-bottom:6px">Atur gaya judul, isi, dan latar. Diterapkan ke semua slide sekarang dan ke slide baru.</div>
      <fieldset><legend>Judul</legend>${fontSel('tf',m.tf)} <input type="number" class="ts" min="8" max="120" value="${m.ts}"> pt <input type="color" class="tc" value="${m.tc}"></fieldset>
      <fieldset><legend>Isi</legend>${fontSel('bf',m.bf)} <input type="number" class="bs" min="8" max="96" value="${m.bs}"> pt <input type="color" class="bc" value="${m.bc}"></fieldset>
      <fieldset><legend>Latar</legend><label><input type="checkbox" class="ub"${m.useBg?' checked':''}> Pakai warna latar</label> <input type="color" class="bg" value="${m.bg}"></fieldset>`,
      [['Batal'],['Hapus Master',()=>{vwMaster=null;toast('Master dihapus (slide yang sudah berubah tidak dikembalikan)');}],['Terapkan ke Semua',bg=>{
        const q=c=>bg.querySelector('.'+c);vwMaster={tf:q('tf').value,ts:+q('ts').value||44,tc:q('tc').value,bf:q('bf').value,bs:+q('bs').value||28,bc:q('bc').value,bg:q('bg').value,useBg:q('ub').checked?1:0};
        sync();slides.forEach(vwApplyM);draw();thumbs();commit();toast('Master diterapkan ke '+slides.length+' slide');},1]]);
  }
  function vwPrint(kind){
    sync();const o=kind==='handout'?vwHO:vwNO,n=kind==='handout'?o.n:1,dt=new Date().toLocaleDateString('id-ID',{dateStyle:'long'});
    const th=(s,w)=>{const k=w/W;return `<div style="width:${w}px;height:${Math.round(H*k)}px;position:relative;overflow:hidden;border:1px solid #888;flex:none;background:${s.bg||'#fff'}"><div style="position:absolute;left:0;top:0;width:${W}px;height:${H}px;transform:scale(${k});transform-origin:0 0">${s.objs.map(x=>obHTML(x,false)).join('')}</div></div>`;};
    const cols={1:1,2:1,3:1,4:2,6:2,9:3}[n]||1,rows=Math.ceil(n/cols),W0={1:700,2:560,3:380,4:340,6:340,9:222}[n]||340;
    const pages=[];for(let i=0;i<slides.length;i+=n)pages.push(slides.slice(i,i+n));
    const hf=(pg)=>`<div class="hh"><span>${esc(o.h)}</span><span>${o.date?dt:''}</span></div><div class="hf"><span>${esc(o.f)}</span><span>${o.num?'Halaman '+pg:''}</span></div>`;
    const html=pages.map((P,pi)=>`<div class="pg">${hf(pi+1)}`+(kind==='handout'
      ?`<div style="position:absolute;left:0;right:0;top:34px;bottom:34px;display:grid;grid-template-columns:repeat(${cols},1fr);grid-auto-rows:${Math.floor(970/rows)}px;gap:6px">${P.map(s=>`<div style="display:flex;gap:12px;align-items:flex-start;padding:6px">${th(s,W0)}${n===3?'<div style="flex:1;padding-top:30px">'+'<div style="border-bottom:1px solid #999;height:34px"></div>'.repeat(5)+'</div>':''}</div>`).join('')}</div>`
      :`<div style="position:absolute;left:0;right:0;top:40px;bottom:34px;display:flex;flex-direction:column;align-items:center;gap:20px">${th(P[0],520)}<div style="align-self:stretch;font-size:${o.fs}px;line-height:1.5;border-top:1px solid #bbb;padding-top:10px">${lines(P[0].notes||'').map(esc).join('<br>')||'<span style="color:#999">(Tidak ada catatan)</span>'}</div></div>`)+`</div>`).join('');
    const st=document.createElement('style');
    st.textContent='@media print{@page{size:A4 portrait;margin:12mm}.pp-print.hp .pg{width:718px;height:1040px;position:relative;overflow:hidden;background:#fff;color:#000;font:12px "Segoe UI",Arial,sans-serif;page-break-after:always;break-after:page}.pp-print.hp .hh,.pp-print.hp .hf{position:absolute;left:0;right:0;display:flex;justify-content:space-between;color:#444}.pp-print.hp .hh{top:0}.pp-print.hp .hf{bottom:0}}';
    const d=document.createElement('div');d.className='pp-print hp';d.innerHTML=html;document.head.appendChild(st);document.body.appendChild(d);
    const done=()=>{d.remove();st.remove();removeEventListener('afterprint',done);};addEventListener('afterprint',done);setTimeout(()=>print(),80);
  }
  function vwPrintDlg(kind){
    const o=kind==='handout'?vwHO:vwNO;
    dlg(kind==='handout'?'Master Handout':'Master Catatan',
      (kind==='handout'?`<label>Slide per halaman: <select class="hn">${[1,2,3,4,6,9].map(k=>`<option${k===o.n?' selected':''}>${k}</option>`).join('')}</select></label>`:`<label>Ukuran font catatan: <input type="number" class="hs" min="9" max="28" value="${o.fs}"> pt</label>`)+
      `<label>Header: <input type="text" class="hh" value="${esc(o.h)}" style="width:240px"></label><label>Footer: <input type="text" class="hf" value="${esc(o.f)}" style="width:240px"></label><label><input type="checkbox" class="hd"${o.date?' checked':''}> Tanggal</label> <label><input type="checkbox" class="hp"${o.num?' checked':''}> Nomor halaman</label><div style="font-size:12px;color:#666;margin-top:6px">Mencetak ke kertas A4 tegak lewat dialog cetak browser (bisa disimpan sebagai PDF).</div>`,
      [['Tutup'],['Simpan',bg=>{vwSet(bg,o);}],['Cetak…',bg=>{vwSet(bg,o);setTimeout(()=>vwPrint(kind),0);},1]]);
  }
  function vwSet(bg,o){const q=c=>bg.querySelector('.'+c);o.h=q('hh').value;o.f=q('hf').value;o.date=q('hd').checked?1:0;o.num=q('hp').checked?1:0;if(q('hn'))o.n=+q('hn').value;if(q('hs'))o.fs=+q('hs').value||14;}

  /* zoom, kisi, pemisah */
  function vwZoom(){
    const pr=[200,150,100,75,66,50,33,25,10],cur0=Math.round(scale*100);
    dlg('Zoom',`<div class="dl">${pr.map(v=>`<label><input type="radio" name="zm" value="${v}"${v===cur0?' checked':''}> ${v}%</label>`).join('')}<label><input type="radio" name="zm" value="fit"${autoFit?' checked':''}> Sesuaikan ke jendela</label></div><label>Persen: <input type="number" class="zc" min="10" max="200" value="${cur0}"> %</label>`,
      [['Batal'],['OK',bg=>{const r=bg.querySelector('[name=zm]:checked'),c=+bg.querySelector('.zc').value;
        if(r&&r.value==='fit')acts.fit();else if(c&&c!==cur0)acts.zoom(Math.max(10,Math.min(200,c)));else if(r)acts.zoom(+r.value);},1]]);
  }
  function vwGridDlg(){
    dlg('Kisi dan Panduan',`<fieldset><legend>Kisi</legend><label>Jarak: <select class="gs">${[[24,'0,25 inci'],[48,'0,5 inci'],[96,'1 inci'],[38,'1 cm']].map(([v,n])=>`<option value="${v}"${v===vwGS?' selected':''}>${n}</option>`).join('')}</select></label><label><input type="checkbox" class="gsn"${vwSnap?' checked':''}> Tempelkan objek ke kisi saat digeser</label><label><input type="checkbox" class="gsh"${vwGrid?' checked':''}> Tampilkan kisi</label></fieldset><fieldset><legend>Panduan</legend><label><input type="checkbox" class="gdh"${vwGuide?' checked':''}> Tampilkan panduan (seret garis untuk memindahkan)</label><button class="gdr" style="margin-top:4px">Kembalikan ke tengah</button></fieldset>`,
      [['Batal'],['OK',bg=>{vwGS=+bg.querySelector('.gs').value;vwSnap=bg.querySelector('.gsn').checked;vwGrid=bg.querySelector('.gsh').checked;vwGuide=bg.querySelector('.gdh').checked;vwLayout();updView();},1]]).querySelector('.gdr').onclick=()=>{vwG={x:W/2,y:H/2};vwLayout();};
  }
  function vwSplit(){
    const tw=$('.thumbs').offsetWidth,nh=notes.offsetHeight;
    const bg=dlg('Pindahkan Pemisah',`<label>Lebar panel slide: <input type="range" class="sw" min="100" max="400" value="${tw}"> <span class="swv">${tw}</span> px</label><label>Tinggi panel catatan: <input type="range" class="sh" min="30" max="300" value="${nh}"> <span class="shv">${nh}</span> px</label>`,
      [['Bawaan',()=>{$('.thumbs').style.width='';notes.style.height='';if(autoFit)fit();}],['Tutup',null,1]]);
    bg.querySelector('.sw').oninput=e=>{$('.thumbs').style.width=e.target.value+'px';bg.querySelector('.swv').textContent=e.target.value;if(autoFit)fit();};
    bg.querySelector('.sh').oninput=e=>{notes.style.height=e.target.value+'px';bg.querySelector('.shv').textContent=e.target.value;if(autoFit)fit();};
  }

  /* jendela */
  function vwNewWin(){
    sync();
    const w=window.open(location.pathname+'#ppt','_blank','popup=yes,width='+Math.round(screen.availWidth*.6)+',height='+Math.round(screen.availHeight*.85));
    if(!w)return toast('Pop-up diblokir. Izinkan pop-up untuk membuka jendela baru.',5000);
    const data=JSON.stringify({slides,cur,name}),idx=vwWins.length+2;let n=0;
    const iv=setInterval(()=>{try{
      if(typeof w.__pptImport==='function'){clearInterval(iv);w.__pptImport(data,idx);vwWins.push(w);updView();toast('Jendela baru dibuka (salinan presentasi; perubahan tidak disinkronkan)',5000);}
    }catch(e){}if(++n>100)clearInterval(iv);},100);
  }
  function vwTile(casc){
    updView();if(!vwWins.length)return;
    const aw=screen.availWidth,ah=screen.availHeight,n=vwWins.length;let ok=false;
    vwWins.forEach((w,i)=>{try{
      if(casc){w.resizeTo(Math.round(aw*.6),Math.round(ah*.7));w.moveTo(40+i*40,40+i*40);}
      else{const cw=Math.floor(aw/(n+1));w.resizeTo(cw,ah);w.moveTo(cw*(i+1),0);}
      w.focus();ok=true;}catch(e){}});
    toast(ok?'Jendela anak ditata. Jendela utama tidak dapat diatur oleh browser.':'Browser tidak mengizinkan penataan jendela',4000);
  }
  setInterval(()=>{if(!root.isConnected)return;updView();},2000);

  /* makro */
  async function vwRun(m){
    for(const [k,v] of m.steps){try{if(CMDS.has(k))cmd(k);else if(acts[k])acts[k](v);}catch(e){}await new Promise(r=>setTimeout(r,120));}
    toast('Makro selesai: '+m.name);
  }
  function vwMacroDlg(){
    const bg=dlg('Makro',`<div class="mcl" style="max-height:220px;overflow:auto;border:1px solid #ddd">${vwMacros.length?vwMacros.map((m,i)=>`<div style="display:flex;gap:6px;align-items:center;padding:5px 8px;border-bottom:1px solid #eee"><b style="flex:1">${esc(m.name)}</b><small>${m.steps.length} langkah</small><button data-run="${i}">Jalankan</button><button data-del="${i}">Hapus</button></div>`).join(''):'<div style="padding:10px;color:#888">Belum ada makro. Pilih Rekam Makro, lakukan perintah dengan tombol ribbon, lalu Hentikan Perekaman.</div>'}</div><div style="font-size:12px;color:#666;margin-top:6px">Makro merekam perintah tombol pada ribbon dan menjalankannya ulang berurutan.</div>`,[['Tutup',null,1]]);
    bg.addEventListener('click',e=>{const r=e.target.closest('[data-run]'),d=e.target.closest('[data-del]');
      if(r){const m=vwMacros[+r.dataset.run];bg.remove();vwRun(m);}
      if(d){vwMacros.splice(+d.dataset.del,1);vwSave();bg.remove();vwMacroDlg();}});
  }
  MENUS.vwwin=()=>{updView();return [['✓ '+name+' (jendela ini)','vwsw:me'],...vwWins.map((w,i)=>{let t='Jendela '+(i+2);try{t=w.document.title||t;}catch(e){}return ['\u2003'+t,'vwsw:'+i];})];};
  MENUS.vwmac=()=>[['Lihat Makro…','vwmacros',PX.macro],vwRec?['Hentikan Perekaman ('+vwRec.steps.length+' langkah)','vwrecstop',PX.stop]:['Rekam Makro…','vwrecstart',PX.rec]];

  Object.assign(acts,{
    vwoutline(){vwEnter('outline');},vwnotes(){vwEnter('notes');},
    vwread(){const t=ss.type;ss.type='win';try{show(cur);}finally{ss.type=t;}},
    vwsm:vwSlideMaster,vwhm(){vwPrintDlg('handout');},vwnm(){vwPrintDlg('notes');},
    vwzoom:vwZoom,vwgrid:vwGridDlg,
    vwcolor(v){vwColor=v;updView();},
    gifmode(v){gifMode=v;try{localStorage.setItem('ppt-gif',v);}catch(e){}gifButtons();sync();draw();thumbs();},
    vwnew:vwNewWin,vwarr(){vwTile(false);},vwcas(){vwTile(true);},vwsplit:vwSplit,
    vwsw(v){if(v==='me')return;const w=vwWins[+v];try{w.focus();}catch(e){}},
    vwmacros:vwMacroDlg,
    vwrecstart(){dlg('Rekam Makro','<label>Nama makro: <input type="text" class="mn" value="Makro'+(vwMacros.length+1)+'"></label>',[['Batal'],['Mulai Merekam',bg=>{const n=bg.querySelector('.mn').value.trim();if(!n){toast('Beri nama makro');return false;}vwRec={name:n,steps:[]};toast('Merekam… lakukan perintah, lalu Makro ▸ Hentikan Perekaman');},1]]);},
    vwrecstop(){if(!vwRec)return;const m=vwRec;vwRec=null;if(!m.steps.length)return toast('Tidak ada perintah yang terekam');vwMacros.push(m);vwSave();toast('Makro tersimpan: '+m.name+' ('+m.steps.length+' langkah)');}
  });
  /* terapkan master pada slide/tata letak baru */
  ['layout','reset'].forEach(k=>{const o=acts[k];acts[k]=(...a)=>{o(...a);if(vwMaster){vwApplyM(S0());draw();commit();}};});
  window.__pptImport=(json,n)=>{
    const d=JSON.parse(json);slides=d.slides;cur=Math.min(d.cur||0,slides.length-1);let mx=0;
    slides.forEach(s=>s.objs.forEach(o=>{const k=parseInt(String(o.id).replace(/\D/g,''),10);if(k>mx)mx=k;}));if(mx>=uid)uid=mx+1;
    themeOn=false;sel=[];hist=[];hi=-1;name=d.name;setName();$('.fn').textContent+=' : '+n;document.title=$('.fn').textContent;
    draw();thumbs();notes.innerHTML=S0().notes||'';commit();mark();
  };
  vwLayout();updView();

  /* mulai */
  document.execCommand('styleWithCSS',false,true);
  $('[data-s=font]').value='Calibri';$('[data-s=size]').value=18;
  if(matchMedia('(max-width:700px),(max-height:500px)').matches){pp.classList.add('rc');$$('.tab[data-tab]').forEach(x=>x.classList.remove('on'));}
  setName();draw();thumbs();fit();commit();
  begin();
}

window.Apps=window.Apps||{};
Apps.ppt={mount};
})();
