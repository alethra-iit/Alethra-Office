/* Mode "Hapus Latar Belakang" ala Word 2013.
   Pemisahan objek/latar memakai warna dan tepi (GrabCut: model warna GMM + graph cut), sepenuhnya offline.
   Bagian 1: WordBgSeg (hitungan murni). Bagian 2: WordBgRemove (mode penyuntingan di halaman). */

/* ---------- graph cut Boykov-Kolmogorov pada kisi 8 tetangga ---------- */
(function () {
  const DX = [-1, 0, 1, -1, 1, -1, 0, 1], DY = [-1, -1, -1, 0, 0, 1, 1, 1];
  function maxflow(W, H, tr, cap) {
    const n = W * H, off = DX.map((dx, d) => DY[d] * W + dx);
    const tree = new Uint8Array(n), par = new Int8Array(n), inQ = new Uint8Array(n), Q = [], orphans = [];
    let head = 0;
    const has = (p, d) => { const x = p % W + DX[d], y = ((p / W) | 0) + DY[d]; return x >= 0 && x < W && y >= 0 && y < H; };
    const activate = p => { if (!inQ[p]) { inQ[p] = 1; Q.push(p); } };
    for (let i = 0; i < n; i++) if (tr[i]) { tree[i] = tr[i] > 0 ? 1 : 2; par[i] = -1; activate(i); }
    const rooted = p => { for (;;) { const d = par[p]; if (d === -1) return true; if (d === -2) return false; p += off[d]; } };
    function augment(s, t, sd) {   /* sisi s -> t lewat arah sd */
      let f = cap[s * 8 + sd];
      for (let u = s; ;) { const d = par[u]; if (d < 0) { f = Math.min(f, tr[u]); break; } const v = u + off[d]; f = Math.min(f, cap[v * 8 + 7 - d]); u = v; }
      for (let u = t; ;) { const d = par[u]; if (d < 0) { f = Math.min(f, -tr[u]); break; } f = Math.min(f, cap[u * 8 + d]); u += off[d]; }
      cap[s * 8 + sd] -= f; cap[t * 8 + 7 - sd] += f;
      for (let u = s; ;) {
        const d = par[u];
        if (d < 0) { tr[u] -= f; if (tr[u] <= 1e-9) { tr[u] = 0; par[u] = -2; orphans.push(u); } break; }
        const v = u + off[d]; cap[v * 8 + 7 - d] -= f; cap[u * 8 + d] += f;
        if (cap[v * 8 + 7 - d] <= 1e-9) { cap[v * 8 + 7 - d] = 0; par[u] = -2; orphans.push(u); }
        u = v;
      }
      for (let u = t; ;) {
        const d = par[u];
        if (d < 0) { tr[u] += f; if (tr[u] >= -1e-9) { tr[u] = 0; par[u] = -2; orphans.push(u); } break; }
        const v = u + off[d]; cap[u * 8 + d] -= f; cap[v * 8 + 7 - d] += f;
        if (cap[u * 8 + d] <= 1e-9) { cap[u * 8 + d] = 0; par[u] = -2; orphans.push(u); }
        u = v;
      }
    }
    function adopt() {
      while (orphans.length) {
        const u = orphans.pop(), k = tree[u]; let found = false;
        for (let d = 0; d < 8 && !found; d++) {
          if (!has(u, d)) continue; const q = u + off[d];
          if (tree[q] !== k || !((k === 1 ? cap[q * 8 + 7 - d] : cap[u * 8 + d]) > 0) || !rooted(q)) continue;
          par[u] = d; found = true;
        }
        if (found) continue;
        for (let d = 0; d < 8; d++) {
          if (!has(u, d)) continue; const q = u + off[d];
          if (tree[q] !== k) continue;
          if ((k === 1 ? cap[q * 8 + 7 - d] : cap[u * 8 + d]) > 0) activate(q);
          if (par[q] === 7 - d) { par[q] = -2; orphans.push(q); }
        }
        tree[u] = 0; par[u] = 0;
      }
    }
    while (head < Q.length) {
      const p = Q[head];
      let augmented = false;
      for (let d = 0; d < 8 && tree[p]; d++) {
        if (!has(p, d)) continue; const q = p + off[d], k = tree[p];
        if (!((k === 1 ? cap[p * 8 + d] : cap[q * 8 + 7 - d]) > 0)) continue;
        if (!tree[q]) { tree[q] = k; par[q] = 7 - d; activate(q); }
        else if (tree[q] !== k) { if (k === 1) augment(p, q, d); else augment(q, p, 7 - d); adopt(); augmented = true; break; }
      }
      if (!augmented) { inQ[p] = 0; head++; if (head > 65536) { Q.splice(0, head); head = 0; } }
    }
    return tree;
  }

  /* ---------- model warna: campuran Gauss (kovarians diagonal) ---------- */
  function gmm(px, idx, K) {
    K = Math.min(K, idx.length);
    const cen = [];
    /* pusat awal tersebar menurut terang */
    const sorted = idx.slice().sort((a, b) => (px[a * 4] + px[a * 4 + 1] + px[a * 4 + 2]) - (px[b * 4] + px[b * 4 + 1] + px[b * 4 + 2]));
    for (let k = 0; k < K; k++) { const i = sorted[Math.floor((k + 0.5) * sorted.length / K)] * 4; cen.push([px[i], px[i + 1], px[i + 2]]); }
    let st;
    for (let it = 0; it < 8; it++) {
      st = cen.map(() => [0, 0, 0, 0, 0, 0, 0]);
      for (const p of idx) {
        const r = px[p * 4], g = px[p * 4 + 1], b = px[p * 4 + 2]; let best = 0, bd = 1e12;
        for (let k = 0; k < cen.length; k++) { const c = cen[k], d = (r - c[0]) ** 2 + (g - c[1]) ** 2 + (b - c[2]) ** 2; if (d < bd) { bd = d; best = k; } }
        const s = st[best]; s[0]++; s[1] += r; s[2] += g; s[3] += b; s[4] += r * r; s[5] += g * g; s[6] += b * b;
      }
      st.forEach((s, k) => { if (s[0]) cen[k] = [s[1] / s[0], s[2] / s[0], s[3] / s[0]]; });
    }
    return st.filter(s => s[0]).map(s => {
      const m = [s[1] / s[0], s[2] / s[0], s[3] / s[0]], v = [0, 1, 2].map(j => Math.max(30, s[4 + j] / s[0] - m[j] * m[j]));
      return { m, iv: v.map(x => 1 / (2 * x)), a: s[0] / idx.length / Math.sqrt(v[0] * v[1] * v[2]) };
    });
  }
  const cost = (G, r, g, b) => {
    let s = 0;
    for (const c of G) s += c.a * Math.exp(-((r - c.m[0]) ** 2 * c.iv[0] + (g - c.m[1]) ** 2 * c.iv[1] + (b - c.m[2]) ** 2 * c.iv[2]));
    return -Math.log(s + 1e-30);
  };

  /* px: RGBA; rect {l,t,r,b} 0..1; marks [{k:'keep'|'remove', p:[[x,y],...]}]; auto: kotak masih bawaan.
     Hasil: Uint8Array 1 = objek, 0 = latar. */
  function segment(px, W, H, rect, marks, auto) {
    const n = W * H, hard = new Uint8Array(n), mask = new Uint8Array(n);   /* hard: 1 objek, 2 latar */
    const bgSeed = [], fgSeed = [], x0 = rect.l * W, x1 = rect.r * W, y0 = rect.t * H, y1 = rect.b * H;
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
      const i = y * W + x, inside = x + .5 >= x0 && x + .5 <= x1 && y + .5 >= y0 && y + .5 <= y1;
      mask[i] = inside ? 1 : 0;
      /* kotak bawaan: tepi kiri/kanan bagian bawah belum tentu latar (bahu, badan) */
      if (!inside && (!auto || y < H * .65)) hard[i] = 2;
    }
    const r = Math.max(1, Math.round(Math.max(W, H) / 110));
    for (const m of marks) {
      const v = m.k === 'keep' ? 1 : 2;
      for (let s = 0; s < m.p.length; s++) {
        const a = m.p[s], b = m.p[s + 1] || a, len = Math.max(1, Math.ceil(Math.hypot((b[0] - a[0]) * W, (b[1] - a[1]) * H)));
        for (let t = 0; t <= len; t++) {
          const cx = Math.round((a[0] + (b[0] - a[0]) * t / len) * W), cy = Math.round((a[1] + (b[1] - a[1]) * t / len) * H);
          for (let y = cy - r; y <= cy + r; y++) for (let x = cx - r; x <= cx + r; x++)
            if (x >= 0 && y >= 0 && x < W && y < H && (x - cx) ** 2 + (y - cy) ** 2 <= r * r) hard[y * W + x] = v;
        }
      }
    }
    for (let i = 0; i < n; i++) {
      if (hard[i]) mask[i] = hard[i] === 1 ? 1 : 0;
      if (px[i * 4 + 3] < 8) { hard[i] = 2; mask[i] = 0; }
      else if (hard[i] === 2) bgSeed.push(i);
      else if (hard[i] === 1) fgSeed.push(i);
    }
    /* kontras antar tetangga */
    const nb = [[4, 1, 0, 1], [5, -1, 1, Math.SQRT2], [6, 0, 1, 1], [7, 1, 1, Math.SQRT2]];
    let sum = 0, cnt = 0;
    const diff = (i, j) => (px[i * 4] - px[j * 4]) ** 2 + (px[i * 4 + 1] - px[j * 4 + 1]) ** 2 + (px[i * 4 + 2] - px[j * 4 + 2]) ** 2;
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) for (const [, dx, dy] of nb) if (x + dx >= 0 && x + dx < W && y + dy < H) { sum += diff(y * W + x, (y + dy) * W + x + dx); cnt++; }
    const beta = 1 / (2 * (sum / Math.max(1, cnt)) + 1e-6);
    const links = new Float32Array(n * 8);
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) for (const [d, dx, dy, dist] of nb) if (x + dx >= 0 && x + dx < W && y + dy < H) {
      const i = y * W + x, j = i + dy * W + dx, w = 2 + 40 * Math.exp(-beta * diff(i, j)) / dist;
      links[i * 8 + d] = w; links[j * 8 + 7 - d] = w;
    }
    for (let it = 0; it < 4; it++) {
      const fg = [], bg = [];
      for (let i = 0; i < n; i++) if (px[i * 4 + 3] >= 8) (mask[i] ? fg : bg).push(i);
      /* putaran pertama: model latar hanya dari yang pasti latar, agar warna objek tidak ikut */
      const B = it === 0 && bgSeed.length > 20 ? bgSeed : bg;
      if (!fg.length || !B.length) break;
      const GF = gmm(px, fg, 6), GB = gmm(px, B, 6), tr = new Float64Array(n);
      for (let i = 0; i < n; i++) {
        if (hard[i]) { tr[i] = hard[i] === 1 ? 1e6 : -1e6; continue; }
        const R = px[i * 4], G = px[i * 4 + 1], Bl = px[i * 4 + 2];
        tr[i] = cost(GB, R, G, Bl) - cost(GF, R, G, Bl);
      }
      const tree = maxflow(W, H, tr, links.slice());
      let changed = 0;
      for (let i = 0; i < n; i++) { const v = tree[i] === 1 ? 1 : 0; if (v !== mask[i]) { mask[i] = v; changed++; } }
      if (changed < n / 500) break;
    }
    /* buang pulau kecil yang tidak ditandai */
    const lab = new Int32Array(n), comps = [];
    for (let s = 0; s < n; s++) {
      if (!mask[s] || lab[s]) continue;
      const list = [s]; let marked = false; lab[s] = comps.length + 1;
      for (let h = 0; h < list.length; h++) {
        const p = list[h], x = p % W, y = (p / W) | 0; if (hard[p] === 1) marked = true;
        for (let d = 0; d < 8; d++) { const a = x + DX[d], b = y + DY[d], q = b * W + a; if (a >= 0 && b >= 0 && a < W && b < H && mask[q] && !lab[q]) { lab[q] = lab[s]; list.push(q); } }
      }
      comps.push({ list, marked });
    }
    const big = comps.reduce((m, c) => Math.max(m, c.list.length), 0);
    for (const c of comps) if (!c.marked && c.list.length < big * .08) for (const p of c.list) mask[p] = 0;
    return mask;
  }
  window.WordBgSeg = segment;
})();

window.WordBgRemove = function (ctx) {
  const { root, wd, page, paper, desk, toast, showTab, look, render, done, getSel } = ctx;
  const WORK = 230, MAXOUT = 1800, DEF = { l: .03, t: .04, r: .97, b: 1 };
  let S = null;

  const load = u => new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = no; i.src = u; });
  const canvas = (w, h) => { const c = document.createElement('canvas'); c.width = w; c.height = h; return c; };
  const isDef = r => ['l', 't', 'r', 'b'].every(k => Math.abs(r[k] - DEF[k]) < .001);

  /* ---------- masuk ---------- */
  async function enter(o) {
    if (S) return;
    const d = o.dataset, src = d.bgsrc || d.base || d.org || o.getAttribute('src');
    let img;
    try {
      img = await load(src);
      const k = Math.min(1, WORK / Math.max(img.naturalWidth, img.naturalHeight)), W = Math.max(8, Math.round(img.naturalWidth * k)), H = Math.max(8, Math.round(img.naturalHeight * k));
      const c = canvas(W, H), x = c.getContext('2d', { willReadFrequently: true }); x.drawImage(img, 0, 0, W, H);
      let saved = null; try { saved = JSON.parse(d.bgm); } catch (e) {}
      if (!o.isConnected || S) return;
      S = { o, src, img, W, H, px: x.getImageData(0, 0, W, H).data, rect: { ...(saved ? saved.rect : DEF) }, marks: saved ? saved.marks : [], tool: null, mask: null, changed: false };
    } catch (e) { return toast('Gambar ini tidak bisa diolah'); }
    buildOverlay();
    wd.classList.add('bgr-on');
    const t = root.querySelector('.tab[data-tab=bgr]'); t.hidden = false;
    showTab('bgr', false); marksUI();
    compute();
    S.timer = setInterval(place, 250);
    addEventListener('resize', place);
    S.watch = new MutationObserver(() => { if (S && !S.o.isConnected) exit(); });
    S.watch.observe(page, { childList: true, subtree: true });
    toast('Atur kotak di sekitar objek, atau tandai area yang dipertahankan / dihapus');
  }

  /* ---------- lapisan di atas gambar ---------- */
  function buildOverlay() {
    const ov = document.createElement('div'); ov.className = 'bgrov';
    ov.innerHTML = '<canvas></canvas><svg viewBox="0 0 1 1" preserveAspectRatio="none"></svg><div class="bgrbox">' +
      ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map(h => `<i data-h="${h}"></i>`).join('') + '</div><div class="bgrtags"></div>';
    paper.appendChild(ov); S.ov = ov;
    const cv = ov.querySelector('canvas'); cv.width = S.W; cv.height = S.H;
    ov.addEventListener('pointerdown', down);
    ov.addEventListener('click', e => e.stopPropagation());
    place(); drawBox();
  }
  function place() {
    if (!S) return;
    const o = S.o; if (!o.isConnected) return exit();
    const pr = paper.getBoundingClientRect(), k = (pr.width / paper.offsetWidth) || 1, r = o.getBoundingClientRect(), cs = getComputedStyle(o);
    const bl = parseFloat(cs.borderLeftWidth) || 0, bt = parseFloat(cs.borderTopWidth) || 0, w = o.clientWidth || o.offsetWidth, h = o.clientHeight || o.offsetHeight;
    const cx = (r.left + r.width / 2 - pr.left) / k, cy = (r.top + r.height / 2 - pr.top) / k;
    Object.assign(S.ov.style, {
      left: cx - o.offsetWidth / 2 + bl + 'px', top: cy - o.offsetHeight / 2 + bt + 'px', width: w + 'px', height: h + 'px',
      transform: cs.transform === 'none' ? '' : cs.transform
    });
    S.ov.style.setProperty('--u', (1 / k) + 'px');
  }
  function drawBox() {
    const r = S.rect, b = S.ov.querySelector('.bgrbox');
    Object.assign(b.style, { left: r.l * 100 + '%', top: r.t * 100 + '%', width: (r.r - r.l) * 100 + '%', height: (r.b - r.t) * 100 + '%' });
  }
  function drawMarks(temp) {
    const list = temp ? [...S.marks, temp] : S.marks;
    S.ov.querySelector('svg').innerHTML = list.map(m => `<polyline class="${m.k}" points="${(m.p.length > 1 ? m.p : [m.p[0], m.p[0]]).map(p => p.join(',')).join(' ')}"/>`).join('');
    S.ov.querySelector('.bgrtags').innerHTML = list.map(m => { const p = m.p[m.p.length >> 1]; return `<b class="${m.k}" style="left:${p[0] * 100}%;top:${p[1] * 100}%">${m.k === 'keep' ? '+' : '−'}</b>`; }).join('');
  }
  function preview() {
    const { W, H, px, mask } = S, x = S.ov.querySelector('canvas').getContext('2d'), im = x.createImageData(W, H), p = im.data;
    for (let i = 0; i < W * H; i++) {
      const j = i * 4;
      if (mask[i]) { p[j] = px[j]; p[j + 1] = px[j + 1]; p[j + 2] = px[j + 2]; }
      else { p[j] = px[j] * .25 + 100; p[j + 1] = px[j + 1] * .08; p[j + 2] = px[j + 2] * .25 + 100; }
      p[j + 3] = 255;
    }
    x.putImageData(im, 0, 0);
    S.ov.querySelector('canvas').style.filter = look(S.o.dataset);
  }
  function compute() {
    if (!S) return;
    S.mask = window.WordBgSeg(S.px, S.W, S.H, S.rect, S.marks, isDef(S.rect));
    preview(); drawBox(); drawMarks();
  }
  /* hitungan agak berat: beri kesempatan layar menggambar dulu */
  let pending = 0;
  const later = () => { clearTimeout(pending); S.dirty = true; S.ov.classList.add('busy'); pending = setTimeout(() => { if (!S) return; S.dirty = false; compute(); S.ov.classList.remove('busy'); }, 30); };

  /* ---------- sentuhan: ubah kotak, atau menggambar tanda ---------- */
  function down(e) {
    e.preventDefault(); e.stopPropagation();
    if (e.button > 0) return;
    const ov = S.ov, q = ov.getBoundingClientRect(), cl = v => Math.min(1, Math.max(0, v));
    const at = ev => [cl((ev.clientX - q.left) / q.width), cl((ev.clientY - q.top) / q.height)];
    const start = at(e), h = e.target.dataset.h, s = { ...S.rect };
    let mark = null;
    if (S.tool === 'del') {
      const near = m => Math.min(...m.p.map((p, i) => {
        const a = p, b = m.p[i + 1] || p, ax = a[0] * q.width, ay = a[1] * q.height, dx = b[0] * q.width - ax, dy = b[1] * q.height - ay, px = start[0] * q.width - ax, py = start[1] * q.height - ay;
        const t = Math.max(0, Math.min(1, (px * dx + py * dy) / (dx * dx + dy * dy || 1)));
        return Math.hypot(px - dx * t, py - dy * t);
      }));
      const hit = S.marks.map((m, i) => [near(m), i]).sort((a, b) => a[0] - b[0])[0];
      if (hit && hit[0] < 22) { S.marks.splice(hit[1], 1); S.changed = true; later(); } else toast('Ketuk tepat pada tanda yang ingin dihapus');
      return;
    }
    if (S.tool) { mark = { k: S.tool, p: [start] }; drawMarks(mark); }
    else if (!h && !e.target.classList.contains('bgrbox')) return;
    ov.setPointerCapture(e.pointerId);
    ov.onpointermove = ev => {
      const p = at(ev);
      if (mark) { const l = mark.p[mark.p.length - 1]; if (Math.hypot(p[0] - l[0], p[1] - l[1]) > .012) { mark.p.push(p); drawMarks(mark); } return; }
      const dx = p[0] - start[0], dy = p[1] - start[1], r = S.rect;
      if (!h) { const mx = Math.min(1 - s.r, Math.max(-s.l, dx)), my = Math.min(1 - s.b, Math.max(-s.t, dy)); r.l = s.l + mx; r.r = s.r + mx; r.t = s.t + my; r.b = s.b + my; }
      else {
        if (h.includes('w')) r.l = Math.min(r.r - .08, cl(s.l + dx)); if (h.includes('e')) r.r = Math.max(r.l + .08, cl(s.r + dx));
        if (h.includes('n')) r.t = Math.min(r.b - .08, cl(s.t + dy)); if (h.includes('s')) r.b = Math.max(r.t + .08, cl(s.b + dy));
      }
      drawBox();
    };
    ov.onpointerup = ov.onpointercancel = ev => {
      ov.onpointermove = ov.onpointerup = ov.onpointercancel = null;
      if (mark) {
        if (ev.type === 'pointercancel') return drawMarks();
        S.marks.push(mark); S.changed = true; drawMarks(); later();
      } else if (['l', 't', 'r', 'b'].some(k => S.rect[k] !== s[k])) { S.changed = true; later(); }
    };
  }
  function marksUI() {
    for (const [a, v] of [['bgrkeep', 'keep'], ['bgrremove', 'remove'], ['bgrdel', 'del']]) root.querySelectorAll(`[data-a=${a}]`).forEach(b => b.classList.toggle('on', !!S && S.tool === v));
    root.querySelectorAll('[data-a=prmbg]').forEach(b => b.classList.toggle('on', !!S));
    if (S) S.ov.dataset.tool = S.tool || '';
  }
  const tool = t => { if (!S) return; S.tool = S.tool === t ? null : t; marksUI(); };

  /* ---------- hasil akhir: tepi dihaluskan pada ukuran asli ---------- */
  function cutout() {
    const { img, mask, W, H } = S, iw = img.naturalWidth, ih = img.naturalHeight;
    const k = Math.min(1, MAXOUT / Math.max(iw, ih)), w = Math.max(1, Math.round(iw * k)), h = Math.max(1, Math.round(ih * k)), n = w * h;
    const small = canvas(W, H), sx = small.getContext('2d'), si = sx.createImageData(W, H);
    for (let i = 0; i < W * H; i++) { si.data[i * 4 + 3] = 255; si.data[i * 4] = mask[i] * 255; }
    sx.putImageData(si, 0, 0);
    const read = src => { const c = canvas(w, h), x = c.getContext('2d', { willReadFrequently: true }); x.imageSmoothingQuality = 'high'; x.drawImage(src, 0, 0, w, h); return x.getImageData(0, 0, w, h).data; };
    const mp = read(small), ip = read(img);
    /* guided filter: tepi alfa mengikuti tepi gambar */
    const I = new Float32Array(n), P = new Float32Array(n);
    for (let i = 0; i < n; i++) { I[i] = (ip[i * 4] * .299 + ip[i * 4 + 1] * .587 + ip[i * 4 + 2] * .114) / 255; P[i] = mp[i * 4] / 255; }
    const rad = Math.max(2, Math.round(Math.max(w, h) / Math.max(W, H) * 1.6));
    const box = a => {
      const t = new Float32Array(n), o = new Float32Array(n);
      for (let y = 0; y < h; y++) { let s = 0, c = 0; for (let x = -rad; x < w; x++) { if (x + rad < w) { s += a[y * w + x + rad]; c++; } if (x - rad - 1 >= 0) { s -= a[y * w + x - rad - 1]; c--; } if (x >= 0) t[y * w + x] = s / c; } }
      for (let x = 0; x < w; x++) { let s = 0, c = 0; for (let y = -rad; y < h; y++) { if (y + rad < h) { s += t[(y + rad) * w + x]; c++; } if (y - rad - 1 >= 0) { s -= t[(y - rad - 1) * w + x]; c--; } if (y >= 0) o[y * w + x] = s / c; } }
      return o;
    };
    const mI = box(I), mP = box(P), mIP = box(I.map((v, i) => v * P[i])), mII = box(I.map(v => v * v));
    const A = new Float32Array(n), Bc = new Float32Array(n);
    for (let i = 0; i < n; i++) { A[i] = (mIP[i] - mI[i] * mP[i]) / (mII[i] - mI[i] * mI[i] + .001); Bc[i] = mP[i] - A[i] * mI[i]; }
    const mA = box(A), mB = box(Bc);
    const al = canvas(w, h), ax = al.getContext('2d'), ai = ax.createImageData(w, h);
    for (let i = 0; i < n; i++) { const q = Math.min(1, Math.max(0, (mA[i] * I[i] + mB[i] - .3) / .4)); ai.data[i * 4 + 3] = Math.round(q * q * (3 - 2 * q) * 255); }
    ax.putImageData(ai, 0, 0);
    const out = canvas(iw, ih), ox = out.getContext('2d'); ox.drawImage(img, 0, 0); ox.globalCompositeOperation = 'destination-in'; ox.imageSmoothingQuality = 'high'; ox.drawImage(al, 0, 0, iw, ih);
    return out.toDataURL('image/png');
  }

  /* ---------- keluar ---------- */
  function exit() {
    if (!S) return;
    clearTimeout(pending); clearInterval(S.timer); removeEventListener('resize', place); S.watch.disconnect(); S.ov.remove();
    const o = S.o; S = null;
    wd.classList.remove('bgr-on');
    const t = root.querySelector('.tab[data-tab=bgr]'), was = t.classList.contains('on'); t.hidden = true;
    marksUI();
    if (was) showTab(getSel() === o && o.isConnected ? 'pic' : 'home', false);
  }
  /* sinkron: perintah berikutnya (mis. Simpan) langsung melihat gambar hasil */
  function keep() {
    if (!S) return;
    if (S.dirty) compute();
    const { o, src, rect, marks } = S, d = o.dataset;
    try {
      const url = cutout();
      if (!d.org) d.org = o.getAttribute('src');
      d.base = url; d.bgsrc = src; d.bgm = JSON.stringify({ rect, marks });
      o.src = url;
    } catch (e) { exit(); return toast('Gambar terlalu besar untuk diolah'); }
    exit();
    /* terapkan kembali koreksi warna / bentuk yang sudah ada */
    render(o);
    done();
  }
  const discard = () => exit();

  /* perintah yang boleh dipakai tanpa menutup mode */
  const PASS = ['vw', 'ruler', 'vgrid', 'vnav', 'vsplit', 'zoom', 'zoomd', 'zoomdlg', 'macros', 'winsw', 'panduan', 'pscroll'];
  /* dipanggil sebelum perintah pita dijalankan; true = sudah ditangani di sini */
  function before(k) {
    if (!S || k.startsWith('bgr') || PASS.includes(k)) return false;
    if (k === 'prmbg') return true;
    if (k === 'undo') { if (S.marks.pop()) { S.changed = true; later(); } return true; }
    if (k === 'redo') return true;
    keep(); return false;
  }
  root.addEventListener('keydown', e => {
    if (!S) return;
    if (e.key === 'Escape' || e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); (e.key === 'Enter' ? keep : discard)(); }
    else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') keep();
  }, true);
  /* seperti Word: ketuk di luar gambar = simpan perubahan (menggulir tidak ikut) */
  desk.addEventListener('click', e => { if (S && !e.target.closest('.bgrov')) keep(); }, true);

  return { enter, keep, discard, before, tool, get active() { return !!S; }, get undoable() { return !!S && S.marks.length > 0; } };
};

window.WordBgrCSS = `
.wd.bgr-on .tab[data-tab]:not([data-tab=bgr]):not([data-tab=view]):not([data-tab=pic]){display:none}
.wd.bgr-on .hnd{display:none}
.wd .bgrov{position:absolute;z-index:6;touch-action:none;user-select:none;-webkit-user-select:none;--u:1px;outline:var(--u) dashed #666}
.wd .bgrov>canvas,.wd .bgrov>svg{position:absolute;inset:0;width:100%;height:100%;display:block}
.wd .bgrov>svg{pointer-events:none;overflow:visible}
.wd .bgrov polyline{fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;vector-effect:non-scaling-stroke}
.wd .bgrov polyline.keep{stroke:#3fae7a}.wd .bgrov polyline.remove{stroke:#e0533d}
.wd .bgrbox{position:absolute;box-sizing:border-box;border:var(--u) solid rgba(255,255,255,.85);cursor:move}
.wd .bgrov:is([data-tool=keep],[data-tool=remove],[data-tool=del]) :is(.bgrbox,.bgrbox i){pointer-events:none}
.wd .bgrov[data-tool=keep],.wd .bgrov[data-tool=remove]{cursor:crosshair}
.wd .bgrbox i{position:absolute;width:calc(var(--u)*22);height:calc(var(--u)*22);margin:calc(var(--u)*-11) 0 0 calc(var(--u)*-11);pointer-events:auto}
.wd .bgrbox i::after{content:'';position:absolute;inset:calc(var(--u)*7);background:#fff;box-shadow:0 0 0 var(--u) #555}
.wd .bgrbox [data-h=nw]{left:0;top:0;cursor:nwse-resize}.wd .bgrbox [data-h=n]{left:50%;top:0;cursor:ns-resize}.wd .bgrbox [data-h=ne]{left:100%;top:0;cursor:nesw-resize}
.wd .bgrbox [data-h=e]{left:100%;top:50%;cursor:ew-resize}.wd .bgrbox [data-h=se]{left:100%;top:100%;cursor:nwse-resize}.wd .bgrbox [data-h=s]{left:50%;top:100%;cursor:ns-resize}
.wd .bgrbox [data-h=sw]{left:0;top:100%;cursor:nesw-resize}.wd .bgrbox [data-h=w]{left:0;top:50%;cursor:ew-resize}
.wd .bgrtags{position:absolute;inset:0;pointer-events:none}
.wd .bgrtags b{position:absolute;width:calc(var(--u)*13);height:calc(var(--u)*13);transform:translate(-50%,-50%);border-radius:50%;color:#fff;font:700 calc(var(--u)*13)/calc(var(--u)*12) Arial,sans-serif;text-align:center;box-shadow:0 0 0 var(--u) #fff}
.wd .bgrtags .keep{background:#3f9e78}.wd .bgrtags .remove{background:#d9533d}
.wd .bgrov.busy{opacity:.75}
@media print{.wd .bgrov{display:none!important}}
`;
