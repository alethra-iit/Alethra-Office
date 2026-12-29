/* Deteksi tepi dokumen: Sobel + Hough, lalu pilih 4 garis dengan dukungan tepi terbaik.
   EdgeDetect.find(rgba, w, h) -> [[x,y] kiri-atas, kanan-atas, kanan-bawah, kiri-bawah] atau null.
   Dipakai pada gambar kecil (sisi panjang ~320 px). */
(function(root){
'use strict';
function find(rgba, w, h){
  const n = w * h, g = new Float32Array(n), t = new Float32Array(n);
  for (let i = 0; i < n; i++) g[i] = rgba[i*4]*.299 + rgba[i*4+1]*.587 + rgba[i*4+2]*.114;
  /* kabur 5x5 (dua arah) agar huruf dan serat latar tidak dominan */
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++){ let s = 0; for (let k = -2; k <= 2; k++) s += g[y*w + Math.max(0, Math.min(w-1, x+k))]; t[y*w+x] = s/5; }
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++){ let s = 0; for (let k = -2; k <= 2; k++) s += t[Math.max(0, Math.min(h-1, y+k))*w + x]; g[y*w+x] = s/5; }
  const mag = new Float32Array(n), gx = new Float32Array(n), gy = new Float32Array(n), hist = new Uint32Array(1500);
  for (let y = 1; y < h-1; y++) for (let x = 1; x < w-1; x++){
    const i = y*w+x;
    const a = g[i-w-1], b = g[i-w], c = g[i-w+1], d = g[i-1], f = g[i+1], p = g[i+w-1], q = g[i+w], r = g[i+w+1];
    gx[i] = c + 2*f + r - a - 2*d - p; gy[i] = p + 2*q + r - a - 2*b - c;
    mag[i] = Math.hypot(gx[i], gy[i]); hist[Math.min(1499, mag[i] | 0)]++;
  }
  let need = n * .1, th = 1499; while (th > 0 && need > 0) need -= hist[th--];
  th = Math.max(14, th);
  const edge = new Uint8Array(n), pts = [];
  for (let y = 2; y < h-2; y++) for (let x = 2; x < w-2; x++){
    const i = y*w+x, m = mag[i]; if (m < th) continue;
    const ax = Math.abs(gx[i]), ay = Math.abs(gy[i]);
    const o = ax > 2.4*ay ? 1 : ay > 2.4*ax ? w : gx[i]*gy[i] > 0 ? w+1 : w-1;   /* tipiskan tepi */
    if (m < mag[i-o] || m <= mag[i+o]) continue;
    pts.push(i);
    for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) edge[i + dy*w + dx] = 1;
  }
  if (pts.length < 40) return null;
  const D = Math.ceil(Math.hypot(w, h)), NR = D + 1, acc = new Uint16Array(180 * NR);
  const cs = [], sn = []; for (let a = 0; a < 180; a++){ cs[a] = Math.cos(a*Math.PI/180); sn[a] = Math.sin(a*Math.PI/180); }
  for (const i of pts){
    const x = i % w, y = (i / w) | 0, dir = Math.round(Math.atan2(gy[i], gx[i]) * 180/Math.PI);
    for (let k = -4; k <= 4; k++){ const a = ((dir + k) % 180 + 180) % 180; acc[a*NR + ((x*cs[a] + y*sn[a] + D) / 2 | 0)]++; }
  }
  const cand = [], minV = Math.min(w, h) * .18;
  for (let a = 0; a < 180; a++) for (let r = 0; r < NR; r++){ const v = acc[a*NR+r]; if (v >= minV) cand.push([v, a, r*2 - D + 1]); }
  cand.sort((p, q) => q[0] - p[0]);
  const H = [], V = [];
  for (const [, a, r] of cand){
    const list = a > 45 && a < 135 ? H : V;
    if (list.length >= 10) continue;
    const dup = list.some(([b, s]) => { let d = Math.abs(a-b), rr = s; if (d > 90){ d = 180-d; rr = -s; } return d < 12 && Math.abs(r-rr) < 14; });
    if (!dup) list.push([a, r]);
    if (H.length >= 10 && V.length >= 10) break;
  }
  const cross = (l, m) => { const d = cs[l[0]]*sn[m[0]] - sn[l[0]]*cs[m[0]]; return Math.abs(d) < .2 ? null : [(l[1]*sn[m[0]] - m[1]*sn[l[0]]) / d, (cs[l[0]]*m[1] - cs[m[0]]*l[1]) / d]; };
  const support = (p, q) => { let hit = 0; for (let k = 0; k < 40; k++){ const u = .03 + .94*k/39, x = Math.round(p[0] + (q[0]-p[0])*u), y = Math.round(p[1] + (q[1]-p[1])*u); if (x >= 0 && y >= 0 && x < w && y < h && edge[y*w+x]) hit++; } return hit / 40; };
  const pos = (l, horizontal) => horizontal ? (l[1] - cs[l[0]]*w/2) / sn[l[0]] : (l[1] - sn[l[0]]*h/2) / cs[l[0]];
  H.sort((a, b) => pos(a, true) - pos(b, true)); V.sort((a, b) => pos(a, false) - pos(b, false));
  let best = null, score = 0;
  for (let i = 0; i < H.length; i++) for (let j = i+1; j < H.length; j++)
  for (let k = 0; k < V.length; k++) for (let l = k+1; l < V.length; l++){
    const q = [cross(H[i], V[k]), cross(H[i], V[l]), cross(H[j], V[l]), cross(H[j], V[k])];
    if (q.some(p => !p || p[0] < -w*.04 || p[0] > w*1.04 || p[1] < -h*.04 || p[1] > h*1.04)) continue;
    let area = 0, convex = true;
    for (let m = 0; m < 4; m++){ const a = q[m], b = q[(m+1)%4], c = q[(m+2)%4]; area += a[0]*b[1] - b[0]*a[1];
      if ((b[0]-a[0])*(c[1]-b[1]) - (b[1]-a[1])*(c[0]-b[0]) <= 0) convex = false; }
    area = area / 2 / n;
    if (!convex || area < .16) continue;
    let sum = 0, low = 1;
    for (let m = 0; m < 4; m++){ const s = support(q[m], q[(m+1)%4]); sum += s; low = Math.min(low, s); }
    if (low < .45 || sum < 2.6) continue;
    const sc = Math.pow(sum/4, 2) * Math.sqrt(area);
    if (sc > score){ score = sc; best = q; }
  }
  return best && best.map(p => [Math.max(0, Math.min(w, p[0])), Math.max(0, Math.min(h, p[1]))]);
}
root.EdgeDetect = { find };
})(typeof window !== 'undefined' ? window : globalThis);
