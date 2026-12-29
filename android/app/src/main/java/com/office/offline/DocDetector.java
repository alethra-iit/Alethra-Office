package com.office.offline;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * Deteksi empat sudut dokumen, Java murni (tanpa pustaka luar).
 *
 * Tahapan: warna (terang + kroma) -> hapus huruf (closing) -> Canny -> garis Hough sesuai arah
 * gradien -> semua segi empat dinilai (cakupan tepi per sisi, polaritas, beda warna dalam/luar,
 * luas, bentuk) -> sudut dipertajam subpiksel dengan mencocokkan ulang tiap sisi.
 *
 * Sudut dikembalikan sebagai {x0,y0, x1,y1, x2,y2, x3,y3}: kiri-atas, kanan-atas, kanan-bawah,
 * kiri-bawah, dalam koordinat gambar masukan.
 */
public final class DocDetector {
    private DocDetector() {}

    /** Gambar 8-bit: terang (y) dan, bila ada, kroma (u, v) berukuran sama. */
    public static final class Img {
        final int w, h;
        final float[] y, u, v;

        public Img(int w, int h, boolean color) {
            this.w = w;
            this.h = h;
            y = new float[w * h];
            u = color ? new float[w * h] : null;
            v = color ? new float[w * h] : null;
        }

        /** Dari piksel ARGB (Bitmap.getPixels). */
        public static Img fromArgb(int[] px, int w, int h) {
            Img m = new Img(w, h, true);
            for (int i = 0; i < w * h; i++) {
                int p = px[i], r = (p >> 16) & 255, g = (p >> 8) & 255, b = p & 255;
                float l = .299f * r + .587f * g + .114f * b;
                m.y[i] = l;
                m.u[i] = (b - l) * .564f;
                m.v[i] = (r - l) * .713f;
            }
            return m;
        }

        /** Perkecil dengan rata-rata blok faktor bulat f. */
        public Img shrink(int f) {
            if (f <= 1) return this;
            Img m = new Img(w / f, h / f, u != null);
            shrink(y, w, m.y, m.w, m.h, f);
            if (u != null) {
                shrink(u, w, m.u, m.w, m.h, f);
                shrink(v, w, m.v, m.w, m.h, f);
            }
            return m;
        }

        private static void shrink(float[] s, int sw, float[] d, int dw, int dh, int f) {
            for (int y = 0; y < dh; y++)
                for (int x = 0; x < dw; x++) {
                    float a = 0;
                    for (int j = 0; j < f; j++)
                        for (int i = 0; i < f; i++) a += s[(y * f + j) * sw + x * f + i];
                    d[y * dw + x] = a / (f * f);
                }
        }
    }

    private static final int WORK = 400; /* sisi panjang untuk pencarian */
    private static final float CHROMA = 1.6f;

    private static final class Line {
        double nx, ny, c; /* nx*x + ny*y = c */
        double angle;     /* arah normal, derajat 0..180 */
        int votes;
    }

    private static final class Edges {
        int w, h;
        float[] gx, gy;
        boolean[] on;
        Img img; /* sudah dikaburkan, untuk warna dalam/luar */
    }

    /* ------------------------------------------------------------------ pintu masuk */

    public static float[] detect(Img src) {
        int f = Math.max(1, Math.round(Math.max(src.w, src.h) / (float) WORK));
        Img s = src.shrink(f);
        if (s.w < 40 || s.h < 40) return null;

        float[] best = null;
        double bestScore = 0;
        /* dua lintasan: huruf dihapus (biasa), lalu tanpa penghapusan (dokumen kecil / latar rumit) */
        for (int pass = 0; pass < 2; pass++) {
            Edges e = edges(s, pass == 0 ? 3 : 0);
            List<Line> lines = hough(e);
            double[] score = new double[1];
            float[] q = bestQuad(e, lines, score);
            if (q != null && score[0] > bestScore) {
                bestScore = score[0];
                best = q;
            }
            if (bestScore > .42) break;
        }
        if (best == null) return null;
        for (int i = 0; i < 8; i++) best[i] = best[i] * f + (f - 1) / 2f;
        return refine(src, best, Math.max(4f, f * 3f));
    }

    /* ------------------------------------------------------------------ tepi */

    private static float[] morph(float[] s, int w, int h, int r, boolean max) {
        float[] t = new float[w * h], d = new float[w * h];
        for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++) {
                float a = s[y * w + x];
                for (int k = Math.max(0, x - r); k <= Math.min(w - 1, x + r); k++) {
                    float b = s[y * w + k];
                    if (max ? b > a : b < a) a = b;
                }
                t[y * w + x] = a;
            }
        for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++) {
                float a = t[y * w + x];
                for (int k = Math.max(0, y - r); k <= Math.min(h - 1, y + r); k++) {
                    float b = t[k * w + x];
                    if (max ? b > a : b < a) a = b;
                }
                d[y * w + x] = a;
            }
        return d;
    }

    private static float[] blur(float[] s, int w, int h) {
        final float[] k = {.0614f, .2448f, .3877f, .2448f, .0614f};
        float[] t = new float[w * h], d = new float[w * h];
        for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++) {
                float a = 0;
                for (int i = -2; i <= 2; i++) a += k[i + 2] * s[y * w + Math.max(0, Math.min(w - 1, x + i))];
                t[y * w + x] = a;
            }
        for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++) {
                float a = 0;
                for (int i = -2; i <= 2; i++) a += k[i + 2] * t[Math.max(0, Math.min(h - 1, y + i)) * w + x];
                d[y * w + x] = a;
            }
        return d;
    }

    private static Edges edges(Img s, int close) {
        int w = s.w, h = s.h, n = w * h;
        Edges e = new Edges();
        e.w = w;
        e.h = h;
        Img b = new Img(w, h, s.u != null);
        float[] l = close > 0 ? morph(morph(s.y, w, h, close, true), w, h, close, false) : s.y;
        System.arraycopy(blur(l, w, h), 0, b.y, 0, n);
        if (s.u != null) {
            System.arraycopy(blur(s.u, w, h), 0, b.u, 0, n);
            System.arraycopy(blur(s.v, w, h), 0, b.v, 0, n);
        }
        e.img = b;
        e.gx = new float[n];
        e.gy = new float[n];
        float[] mag = new float[n];
        float[][] ch = s.u != null ? new float[][]{b.y, b.u, b.v} : new float[][]{b.y};
        for (int c = 0; c < ch.length; c++) {
            float[] p = ch[c];
            float wt = c == 0 ? 1f : CHROMA;
            for (int y = 1; y < h - 1; y++)
                for (int x = 1; x < w - 1; x++) {
                    int i = y * w + x;
                    float gx = (p[i - w + 1] - p[i - w - 1]) * 3 + (p[i + 1] - p[i - 1]) * 10 + (p[i + w + 1] - p[i + w - 1]) * 3;
                    float gy = (p[i + w - 1] - p[i - w - 1]) * 3 + (p[i + w] - p[i - w]) * 10 + (p[i + w + 1] - p[i - w + 1]) * 3;
                    gx *= wt / 32f;
                    gy *= wt / 32f;
                    float m = (float) Math.sqrt(gx * gx + gy * gy);
                    if (m > mag[i]) {
                        mag[i] = m;
                        e.gx[i] = gx;
                        e.gy[i] = gy;
                    }
                }
        }
        /* ambang dari sebaran gradien gambar itu sendiri; batas bawah kecil agar kontras rendah tetap terbaca */
        int[] hist = new int[1024];
        for (int i = 0; i < n; i++) hist[Math.min(1023, (int) (mag[i] * 8))]++;
        int need = n / 10, t = 1023;
        while (t > 0 && need > 0) need -= hist[t--];
        float hi = Math.max(2.2f, Math.min(20f, t / 8f)), lo = Math.max(1.1f, hi * .4f);

        byte[] state = new byte[n]; /* 1 = lemah, 2 = kuat */
        int[] stack = new int[n];
        int top = 0;
        for (int y = 2; y < h - 2; y++)
            for (int x = 2; x < w - 2; x++) {
                int i = y * w + x;
                float m = mag[i];
                if (m < lo) continue;
                float ax = Math.abs(e.gx[i]), ay = Math.abs(e.gy[i]);
                int o = ax > 2.4f * ay ? 1 : ay > 2.4f * ax ? w : e.gx[i] * e.gy[i] > 0 ? w + 1 : w - 1;
                if (m < mag[i - o] || m <= mag[i + o]) continue;
                if (m >= hi) {
                    state[i] = 2;
                    stack[top++] = i;
                } else state[i] = 1;
            }
        e.on = new boolean[n];
        while (top > 0) {
            int i = stack[--top];
            e.on[i] = true;
            for (int dy = -w; dy <= w; dy += w)
                for (int dx = -1; dx <= 1; dx++) {
                    int j = i + dy + dx;
                    if (state[j] == 1) {
                        state[j] = 2;
                        stack[top++] = j;
                    }
                }
        }
        return e;
    }

    /* ------------------------------------------------------------------ garis */

    private static List<Line> hough(Edges e) {
        int w = e.w, h = e.h;
        int d = (int) Math.ceil(Math.hypot(w, h)), nr = 2 * d + 1;
        int[] acc = new int[180 * nr];
        double[] cs = new double[180], sn = new double[180];
        for (int a = 0; a < 180; a++) {
            cs[a] = Math.cos(Math.toRadians(a));
            sn[a] = Math.sin(Math.toRadians(a));
        }
        for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++) {
                int i = y * w + x;
                if (!e.on[i]) continue;
                int dir = (int) Math.round(Math.toDegrees(Math.atan2(e.gy[i], e.gx[i])));
                for (int k = -5; k <= 5; k++) {
                    int a = ((dir + k) % 180 + 180) % 180;
                    acc[a * nr + (int) Math.round(x * cs[a] + y * sn[a]) + d]++;
                }
            }
        int minV = (int) (Math.min(w, h) * .12);
        /* jumlahkan 3 kotak rho agar garis yang agak bergelombang tidak terpecah */
        List<int[]> peaks = new ArrayList<>();
        for (int a = 0; a < 180; a++)
            for (int r = 1; r < nr - 1; r++) {
                int c = acc[a * nr + r];
                if (c == 0) continue;
                int v = c + acc[a * nr + r - 1] + acc[a * nr + r + 1];
                if (v >= minV) peaks.add(new int[]{v, a, r - d});
            }
        peaks.sort((p, q) -> q[0] - p[0]);
        List<Line> out = new ArrayList<>();
        List<int[]> kept = new ArrayList<>();
        int horiz = 0, vert = 0;
        for (int[] p : peaks) {
            boolean isH = p[1] > 45 && p[1] <= 135;
            if (isH ? horiz >= 18 : vert >= 18) continue;
            boolean dup = false;
            for (int[] k : kept) {
                int da = Math.abs(p[1] - k[1]), r = k[2];
                if (da > 90) {
                    da = 180 - da;
                    r = -r;
                }
                if (da < 10 && Math.abs(p[2] - r) < 9) {
                    dup = true;
                    break;
                }
            }
            if (dup) continue;
            kept.add(p);
            Line l = new Line();
            l.angle = p[1];
            l.nx = cs[p[1]];
            l.ny = sn[p[1]];
            l.c = p[2];
            l.votes = p[0];
            out.add(l);
            if (isH) horiz++;
            else vert++;
            if (horiz >= 18 && vert >= 18) break;
        }
        return out;
    }

    /* ------------------------------------------------------------------ segi empat */

    private static double angleGap(Line a, Line b) {
        double d = Math.abs(a.angle - b.angle);
        return d > 90 ? 180 - d : d;
    }

    private static double[] cross(Line a, Line b) {
        double det = a.nx * b.ny - a.ny * b.nx;
        if (Math.abs(det) < .3) return null;
        return new double[]{(a.c * b.ny - b.c * a.ny) / det, (a.nx * b.c - b.nx * a.c) / det};
    }

    private static final class Side {
        double cover, polarity, contrast, beyondStart, beyondEnd;
        double[] inner = new double[3];
    }

    private static final int SAMPLES = 48;

    /** Nilai satu sisi p->q; (ox, oy) normal satuan ke arah luar. */
    private static Side side(Edges e, double[] p, double[] q) {
        Side s = new Side();
        int w = e.w, h = e.h;
        double dx = q[0] - p[0], dy = q[1] - p[1], len = Math.hypot(dx, dy);
        double ox = dy / len, oy = -dx / len; /* urutan searah jarum jam pada layar */
        int hit = 0, pos = 0, cnt = 0, visible = 0;
        double diff = 0;
        Img m = e.img;
        for (int k = 0; k < SAMPLES; k++) {
            double t = .03 + .94 * k / (SAMPLES - 1), x = p[0] + dx * t, y = p[1] + dy * t;
            int sign = edgeAt(e, x, y, ox, oy);
            if (sign != 0) {
                hit++;
                if (sign > 0) pos++;
            }
            if (x >= 1 && y >= 1 && x < w - 1 && y < h - 1) visible++;
            int ix = (int) Math.round(x - ox * 7), iy = (int) Math.round(y - oy * 7);
            int jx = (int) Math.round(x + ox * 7), jy = (int) Math.round(y + oy * 7);
            if (ix >= 0 && iy >= 0 && ix < w && iy < h && jx >= 0 && jy >= 0 && jx < w && jy < h) {
                int a = iy * w + ix, b = jy * w + jx;
                double dl = m.y[a] - m.y[b], du = 0, dv = 0;
                if (m.u != null) {
                    du = m.u[a] - m.u[b];
                    dv = m.v[a] - m.v[b];
                    s.inner[1] += m.u[a];
                    s.inner[2] += m.v[a];
                }
                s.inner[0] += m.y[a];
                diff += Math.sqrt(dl * dl + 2 * (du * du + dv * dv));
                cnt++;
            }
        }
        s.cover = hit / (double) SAMPLES;
        s.polarity = hit == 0 ? 0 : (2.0 * pos - hit) / hit;
        if (cnt > 0) {
            s.contrast = diff / cnt;
            for (int c = 0; c < 3; c++) s.inner[c] /= cnt;
        }
        /* tepi yang terus berlanjut melewati sudut = garis meja / ubin / tepi kertas yang lebih panjang */
        int main = s.polarity >= 0 ? 1 : -1;
        for (int end = 0; end < 2; end++) {
            int over = 0, total = 0;
            for (int k = 0; k < 8; k++) {
                double t = .04 + .012 * k, tt = end == 0 ? -t : 1 + t, x = p[0] + dx * tt, y = p[1] + dy * tt;
                if (x < 2 || y < 2 || x >= w - 2 || y >= h - 2) continue;
                total++;
                if (edgeAt(e, x, y, ox, oy) == main) over++;
            }
            double v = total == 0 ? 0 : over / (double) total;
            if (end == 0) s.beyondStart = v;
            else s.beyondEnd = v;
        }
        return s;
    }

    /** 0 = tidak ada tepi searah di dekat (x,y); +1/-1 = arah gradien ke luar / ke dalam. */
    private static int edgeAt(Edges e, double x, double y, double ox, double oy) {
        for (int k = 0; k < 5; k++) {
            double off = k == 0 ? 0 : ((k + 1) / 2) * (k % 2 == 1 ? 1 : -1);
            int ix = (int) Math.round(x + ox * off), iy = (int) Math.round(y + oy * off);
            if (ix < 0 || iy < 0 || ix >= e.w || iy >= e.h) continue;
            int i = iy * e.w + ix;
            if (!e.on[i]) continue;
            double g = Math.hypot(e.gx[i], e.gy[i]), dot = (e.gx[i] * ox + e.gy[i] * oy) / (g + 1e-6);
            if (Math.abs(dot) > .9) return dot > 0 ? 1 : -1;
        }
        return 0;
    }

    private static float[] bestQuad(Edges e, List<Line> lines, double[] outScore) {
        int w = e.w, h = e.h, n = lines.size();
        List<int[]> pairs = new ArrayList<>(); /* pasangan sisi berhadapan */
        for (int i = 0; i < n; i++)
            for (int j = i + 1; j < n; j++) {
                Line a = lines.get(i), b = lines.get(j);
                if (angleGap(a, b) > 40) continue;
                double sameDir = a.nx * b.nx + a.ny * b.ny > 0 ? 1 : -1;
                if (Math.abs(a.c - sameDir * b.c) < Math.min(w, h) * .18) continue;
                pairs.add(new int[]{i, j});
            }
        float[] best = null;
        double bestScore = 0;
        double mx = w * .03, my = h * .03;
        for (int i = 0; i < pairs.size(); i++) {
            int[] A = pairs.get(i);
            for (int j = i + 1; j < pairs.size(); j++) {
                int[] B = pairs.get(j);
                if (angleGap(lines.get(A[0]), lines.get(B[0])) < 40 || angleGap(lines.get(A[1]), lines.get(B[1])) < 40
                        || angleGap(lines.get(A[0]), lines.get(B[1])) < 40 || angleGap(lines.get(A[1]), lines.get(B[0])) < 40)
                    continue;
                double[][] q = {
                        cross(lines.get(A[0]), lines.get(B[0])), cross(lines.get(A[0]), lines.get(B[1])),
                        cross(lines.get(A[1]), lines.get(B[1])), cross(lines.get(A[1]), lines.get(B[0]))};
                boolean ok = true;
                for (double[] p : q)
                    if (p == null || p[0] < -mx || p[0] > w + mx || p[1] < -my || p[1] > h + my) {
                        ok = false;
                        break;
                    }
                if (!ok) continue;
                order(q);
                double area = 0, worst = 0;
                for (int m = 0; m < 4 && ok; m++) {
                    double[] a = q[m], b = q[(m + 1) % 4], c = q[(m + 2) % 4];
                    area += a[0] * b[1] - b[0] * a[1];
                    double ux = a[0] - b[0], uy = a[1] - b[1], vx = c[0] - b[0], vy = c[1] - b[1];
                    double lu = Math.hypot(ux, uy), lv = Math.hypot(vx, vy);
                    if (lu < Math.min(w, h) * .15 || ux * vy - uy * vx >= 0) ok = false;
                    else {
                        double cos = Math.abs((ux * vx + uy * vy) / (lu * lv));
                        if (cos > .77) ok = false; /* sudut di luar ~40..140 derajat */
                        worst = Math.max(worst, cos);
                    }
                }
                area = area / 2 / (w * (double) h);
                if (!ok || area < .12) continue;

                Side[] s = new Side[4];
                double sum = 0, low = 1, pol = 0, contrast = 0, minContrast = 1e9, stop = 1;
                for (int m = 0; m < 4; m++) {
                    s[m] = side(e, q[m], q[(m + 1) % 4]);
                    sum += s[m].cover;
                    low = Math.min(low, s[m].cover);
                    if (low < .3) break;
                    pol += s[m].polarity * s[m].cover;
                    contrast += s[m].contrast;
                    minContrast = Math.min(minContrast, s[m].contrast);
                    stop *= (1 - .3 * s[m].beyondStart) * (1 - .3 * s[m].beyondEnd);
                }
                double cover = sum / 4;
                if (low < .3 || cover < .62) continue;
                /* garis tipis (nat ubin, garis tabel) punya warna sama di kedua sisinya */
                if (contrast / 4 < 4.5) continue;
                /* bagian dalam kertas seharusnya seragam di keempat sisi */
                double spread = 0;
                for (int c = 0; c < 3; c++) {
                    double lo = 1e9, hi = -1e9;
                    for (int m = 0; m < 4; m++) {
                        lo = Math.min(lo, s[m].inner[c]);
                        hi = Math.max(hi, s[m].inner[c]);
                    }
                    spread += (hi - lo) * (c == 0 ? 1 : 2);
                }
                double consistency = Math.abs(pol) / Math.max(1e-6, sum); /* 1 = semua sisi searah */
                double score = Math.pow(cover, 3)
                        * (.45 + .55 * low)
                        * Math.pow(area, .45)
                        * (.45 + .55 * consistency)
                        * (.55 + .45 * Math.min(1, contrast / 4 / 25))
                        * (.25 + .75 * Math.min(1, minContrast / 7))
                        * (1 - .25 * worst)
                        * stop
                        * (1.0 / (1 + spread / 380));
                if (score > bestScore) {
                    bestScore = score;
                    best = new float[8];
                    for (int m = 0; m < 4; m++) {
                        best[m * 2] = (float) q[m][0];
                        best[m * 2 + 1] = (float) q[m][1];
                    }
                }
            }
        }
        outScore[0] = bestScore;
        return bestScore > .08 ? best : null;
    }

    /** Urutkan searah jarum jam mulai dari sudut kiri-atas. */
    private static void order(double[][] q) {
        double cx = 0, cy = 0;
        for (double[] p : q) {
            cx += p[0] / 4;
            cy += p[1] / 4;
        }
        final double x = cx, y = cy;
        Arrays.sort(q, (a, b) -> Double.compare(Math.atan2(a[1] - y, a[0] - x), Math.atan2(b[1] - y, b[0] - x)));
        int first = 0;
        for (int i = 1; i < 4; i++)
            if (q[i][0] + q[i][1] < q[first][0] + q[first][1]) first = i;
        double[][] c = q.clone();
        for (int i = 0; i < 4; i++) q[i] = c[(first + i) % 4];
    }

    /* ------------------------------------------------------------------ penajaman subpiksel */

    private static float sample(float[] p, int w, int h, double x, double y) {
        if (x < 0) x = 0;
        if (y < 0) y = 0;
        if (x > w - 1.001) x = w - 1.001;
        if (y > h - 1.001) y = h - 1.001;
        int ix = (int) x, iy = (int) y, i = iy * w + ix;
        float fx = (float) (x - ix), fy = (float) (y - iy);
        return (p[i] * (1 - fx) + p[i + 1] * fx) * (1 - fy) + (p[i + w] * (1 - fx) + p[i + w + 1] * fx) * fy;
    }

    /**
     * Cocokkan ulang keempat sisi pada gambar resolusi penuh: di banyak titik sepanjang sisi cari
     * gradien terkuat tegak lurus sisi, lalu pasang garis yang tahan pencilan. radius = jarak cari (piksel).
     */
    public static float[] refine(Img m, float[] quad, float radius) {
        double[][] lines = new double[4][];
        float[][] ch = m.u != null ? new float[][]{m.y, m.u, m.v} : new float[][]{m.y};
        int r = Math.round(radius), N = 90;
        for (int s = 0; s < 4; s++) {
            double px = quad[s * 2], py = quad[s * 2 + 1], qx = quad[(s + 1) % 4 * 2], qy = quad[(s + 1) % 4 * 2 + 1];
            double dx = qx - px, dy = qy - py, len = Math.hypot(dx, dy);
            if (len < 8) return quad;
            double nx = dy / len, ny = -dx / len;
            double[] ts = new double[N], offs = new double[N], wts = new double[N];
            double[][] prof = new double[N][2 * r + 1];
            int cnt = 0;
            double polarity = 0;
            for (int k = 0; k < N; k++) {
                double t = .05 + .9 * k / (N - 1), x = px + dx * t, y = py + dy * t;
                if (x < 1 || y < 1 || x > m.w - 2 || y > m.h - 2) continue;
                for (int o = -r; o <= r; o++) {
                    double best = 0;
                    for (int c = 0; c < ch.length; c++) {
                        /* rata-rata 3 titik sejajar sisi untuk meredam derau */
                        double d = 0;
                        for (int j = -1; j <= 1; j++) {
                            double bx = x + nx * o + dx / len * j * 1.5, by = y + ny * o + dy / len * j * 1.5;
                            d += sample(ch[c], m.w, m.h, bx + nx * 1.5, by + ny * 1.5)
                                    - sample(ch[c], m.w, m.h, bx - nx * 1.5, by - ny * 1.5);
                        }
                        d *= c == 0 ? 1.0 / 3 : CHROMA / 3;
                        if (Math.abs(d) > Math.abs(best)) best = d;
                    }
                    prof[cnt][o + r] = best;
                }
                for (int o = 0; o <= 2 * r; o++) polarity += prof[cnt][o] * Math.abs(prof[cnt][o]) * (1 - Math.abs(o - r) / (r + 1.0));
                ts[cnt++] = t;
            }
            if (cnt < 12) return quad;
            double sign = polarity >= 0 ? 1 : -1;
            int used = 0;
            for (int k = 0; k < cnt; k++) {
                int bo = -1;
                double bv = 2.0;
                for (int o = 1; o < 2 * r; o++) {
                    double v = prof[k][o] * sign * (1 - .35 * Math.abs(o - r) / (double) r);
                    if (v > bv && prof[k][o] * sign >= prof[k][o - 1] * sign && prof[k][o] * sign >= prof[k][o + 1] * sign) {
                        bv = v;
                        bo = o;
                    }
                }
                if (bo < 0) continue;
                double a = prof[k][bo - 1] * sign, b = prof[k][bo] * sign, c = prof[k][bo + 1] * sign;
                double den = a - 2 * b + c, sub = den < 0 ? .5 * (a - c) / den : 0;
                ts[used] = ts[k];
                offs[used] = bo - r + sub;
                wts[used] = Math.min(b, 40);
                used++;
            }
            if (used < 12) {
                lines[s] = new double[]{nx, ny, nx * px + ny * py};
                continue;
            }
            /* RANSAC kecil: off = a + b*t */
            double ba = 0, bb = 0, bs = -1;
            for (int i = 0; i < used; i += 3)
                for (int j = i + used / 4; j < used; j += 3) {
                    double b = (offs[j] - offs[i]) / (ts[j] - ts[i]), a = offs[i] - b * ts[i], sc = 0;
                    for (int k = 0; k < used; k++)
                        if (Math.abs(offs[k] - a - b * ts[k]) < 1.6) sc += wts[k];
                    if (sc > bs) {
                        bs = sc;
                        ba = a;
                        bb = b;
                    }
                }
            for (int it = 0; it < 3; it++) {
                double sw = 0, st = 0, so = 0, stt = 0, sto = 0;
                for (int k = 0; k < used; k++) {
                    if (Math.abs(offs[k] - ba - bb * ts[k]) >= 1.6) continue;
                    double g = wts[k];
                    sw += g;
                    st += g * ts[k];
                    so += g * offs[k];
                    stt += g * ts[k] * ts[k];
                    sto += g * ts[k] * offs[k];
                }
                double den = sw * stt - st * st;
                if (den > 1e-9) {
                    bb = (sw * sto - st * so) / den;
                    ba = (so - bb * st) / sw;
                }
            }
            double ax = px + nx * ba, ay = py + ny * ba, cx = qx + nx * (ba + bb), cy = qy + ny * (ba + bb);
            double ex = cx - ax, ey = cy - ay, el = Math.hypot(ex, ey);
            double lnx = ey / el, lny = -ex / el;
            lines[s] = new double[]{lnx, lny, lnx * ax + lny * ay};
        }
        float[] out = new float[8];
        for (int s = 0; s < 4; s++) {
            double[] a = lines[(s + 3) % 4], b = lines[s];
            double det = a[0] * b[1] - a[1] * b[0];
            double x = quad[s * 2], y = quad[s * 2 + 1];
            if (Math.abs(det) > .2) {
                double ix = (a[2] * b[1] - b[2] * a[1]) / det, iy = (a[0] * b[2] - b[0] * a[2]) / det;
                if (Math.hypot(ix - x, iy - y) <= radius * 2.5) {
                    x = ix;
                    y = iy;
                }
            }
            out[s * 2] = (float) Math.max(0, Math.min(m.w, x));
            out[s * 2 + 1] = (float) Math.max(0, Math.min(m.h, y));
        }
        return out;
    }
}
