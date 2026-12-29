package com.office.offline;

import java.util.ArrayList;
import java.util.List;

/** Salinan www/edge.js (Sobel + Hough) dalam Java. Ubah keduanya bersama-sama. */
final class EdgeDetect {
    private EdgeDetect() {}

    /** gray: nilai 0..255. Hasil {x0,y0,...,x3,y3} kiri-atas, kanan-atas, kanan-bawah, kiri-bawah; atau null. */
    static double[] find(byte[] gray, int w, int h) {
        int n = w * h;
        float[] g = new float[n], t = new float[n];
        for (int i = 0; i < n; i++) g[i] = gray[i] & 255;
        for (int y = 0; y < h; y++) for (int x = 0; x < w; x++) { double s = 0; for (int k = -2; k <= 2; k++) s += g[y*w + Math.max(0, Math.min(w-1, x+k))]; t[y*w+x] = (float) (s/5); }
        for (int y = 0; y < h; y++) for (int x = 0; x < w; x++) { double s = 0; for (int k = -2; k <= 2; k++) s += t[Math.max(0, Math.min(h-1, y+k))*w + x]; g[y*w+x] = (float) (s/5); }
        float[] mag = new float[n], gx = new float[n], gy = new float[n];
        int[] hist = new int[1500];
        for (int y = 1; y < h-1; y++) for (int x = 1; x < w-1; x++) {
            int i = y*w+x;
            double a = g[i-w-1], b = g[i-w], c = g[i-w+1], d = g[i-1], f = g[i+1], p = g[i+w-1], q = g[i+w], r = g[i+w+1];
            gx[i] = (float) (c + 2*f + r - a - 2*d - p); gy[i] = (float) (p + 2*q + r - a - 2*b - c);
            mag[i] = (float) Math.hypot(gx[i], gy[i]); hist[Math.min(1499, (int) mag[i])]++;
        }
        double need = n * .1; int top = 1499; while (top > 0 && need > 0) need -= hist[top--];
        double th = Math.max(14, top);
        boolean[] edge = new boolean[n];
        int[] pts = new int[n]; int np = 0;
        for (int y = 2; y < h-2; y++) for (int x = 2; x < w-2; x++) {
            int i = y*w+x; double m = mag[i]; if (m < th) continue;
            double ax = Math.abs(gx[i]), ay = Math.abs(gy[i]);
            int o = ax > 2.4*ay ? 1 : ay > 2.4*ax ? w : (double) gx[i]*gy[i] > 0 ? w+1 : w-1;
            if (m < mag[i-o] || m <= mag[i+o]) continue;
            pts[np++] = i;
            for (int dy = -1; dy <= 1; dy++) for (int dx = -1; dx <= 1; dx++) edge[i + dy*w + dx] = true;
        }
        if (np < 40) return null;
        int D = (int) Math.ceil(Math.hypot(w, h)), NR = D + 1;
        int[] acc = new int[180 * NR];
        double[] cs = new double[180], sn = new double[180];
        for (int a = 0; a < 180; a++) { cs[a] = Math.cos(a*Math.PI/180); sn[a] = Math.sin(a*Math.PI/180); }
        for (int j = 0; j < np; j++) {
            int i = pts[j], x = i % w, y = i / w;
            int dir = (int) Math.round(Math.atan2(gy[i], gx[i]) * 180/Math.PI);
            for (int k = -4; k <= 4; k++) { int a = ((dir + k) % 180 + 180) % 180; acc[a*NR + (int) ((x*cs[a] + y*sn[a] + D) / 2)]++; }
        }
        List<int[]> cand = new ArrayList<>(); double minV = Math.min(w, h) * .18;
        for (int a = 0; a < 180; a++) for (int r = 0; r < NR; r++) { int v = acc[a*NR+r]; if (v >= minV) cand.add(new int[]{ v, a, r*2 - D + 1 }); }
        cand.sort((p, q) -> q[0] - p[0]);
        List<int[]> H = new ArrayList<>(), V = new ArrayList<>();
        for (int[] c : cand) {
            int a = c[1], r = c[2];
            List<int[]> list = a > 45 && a < 135 ? H : V;
            if (list.size() >= 10) continue;
            boolean dup = false;
            for (int[] l : list) { int d = Math.abs(a - l[0]), rr = l[1]; if (d > 90) { d = 180-d; rr = -rr; } if (d < 12 && Math.abs(r-rr) < 14) { dup = true; break; } }
            if (!dup) list.add(new int[]{ a, r });
            if (H.size() >= 10 && V.size() >= 10) break;
        }
        H.sort((a, b) -> Double.compare((a[1] - cs[a[0]]*w/2) / sn[a[0]], (b[1] - cs[b[0]]*w/2) / sn[b[0]]));
        V.sort((a, b) -> Double.compare((a[1] - sn[a[0]]*h/2) / cs[a[0]], (b[1] - sn[b[0]]*h/2) / cs[b[0]]));
        double[][] best = null; double score = 0;
        for (int i = 0; i < H.size(); i++) for (int j = i+1; j < H.size(); j++)
        for (int k = 0; k < V.size(); k++) for (int l = k+1; l < V.size(); l++) {
            double[][] q = { cross(H.get(i), V.get(k), cs, sn), cross(H.get(i), V.get(l), cs, sn), cross(H.get(j), V.get(l), cs, sn), cross(H.get(j), V.get(k), cs, sn) };
            boolean out = false;
            for (double[] p : q) if (p == null || p[0] < -w*.04 || p[0] > w*1.04 || p[1] < -h*.04 || p[1] > h*1.04) { out = true; break; }
            if (out) continue;
            double area = 0; boolean convex = true;
            for (int m = 0; m < 4; m++) { double[] a = q[m], b = q[(m+1)%4], c = q[(m+2)%4]; area += a[0]*b[1] - b[0]*a[1];
                if ((b[0]-a[0])*(c[1]-b[1]) - (b[1]-a[1])*(c[0]-b[0]) <= 0) convex = false; }
            area = area / 2 / n;
            if (!convex || area < .16) continue;
            double sum = 0, low = 1;
            for (int m = 0; m < 4; m++) { double s = support(q[m], q[(m+1)%4], edge, w, h); sum += s; low = Math.min(low, s); }
            if (low < .45 || sum < 2.6) continue;
            double sc = Math.pow(sum/4, 2) * Math.sqrt(area);
            if (sc > score) { score = sc; best = q; }
        }
        if (best == null) return null;
        double[] res = new double[8];
        for (int m = 0; m < 4; m++) { res[m*2] = Math.max(0, Math.min(w, best[m][0])); res[m*2+1] = Math.max(0, Math.min(h, best[m][1])); }
        return res;
    }

    private static double[] cross(int[] l, int[] m, double[] cs, double[] sn) {
        double d = cs[l[0]]*sn[m[0]] - sn[l[0]]*cs[m[0]];
        return Math.abs(d) < .2 ? null : new double[]{ (l[1]*sn[m[0]] - m[1]*sn[l[0]]) / d, (cs[l[0]]*m[1] - cs[m[0]]*l[1]) / d };
    }

    private static double support(double[] p, double[] q, boolean[] edge, int w, int h) {
        int hit = 0;
        for (int k = 0; k < 40; k++) {
            double u = .03 + .94*k/39;
            int x = (int) Math.round(p[0] + (q[0]-p[0])*u), y = (int) Math.round(p[1] + (q[1]-p[1])*u);
            if (x >= 0 && y >= 0 && x < w && y < h && edge[y*w+x]) hit++;
        }
        return hit / 40.0;
    }
}
