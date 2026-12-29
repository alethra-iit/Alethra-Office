package com.office.offline;

import android.content.Context;
import android.graphics.Bitmap;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Matrix;
import android.graphics.Paint;
import android.graphics.Path;
import android.view.MotionEvent;
import android.view.View;

/** Gambar + empat sudut yang bisa digeser (sudut atau tengah sisi), dengan kaca pembesar. */
final class CropView extends View {
    private final Bitmap bitmap;
    /** {x,y} x4 dalam piksel gambar: kiri-atas, kanan-atas, kanan-bawah, kiri-bawah. */
    final float[] quad;
    private final Matrix toView = new Matrix();
    private final Paint image = new Paint(Paint.FILTER_BITMAP_FLAG | Paint.ANTI_ALIAS_FLAG);
    private final Paint line = new Paint(Paint.ANTI_ALIAS_FLAG), fill = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final float dp;
    private float scale = 1, left, top, grabX, grabY;
    private int corner = -1, edge = -1;

    CropView(Context context, Bitmap bitmap, float[] quad) {
        super(context);
        this.bitmap = bitmap;
        this.quad = quad;
        dp = context.getResources().getDisplayMetrics().density;
        line.setStyle(Paint.Style.STROKE);
    }

    void reset(float[] q) {
        System.arraycopy(q, 0, quad, 0, 8);
        invalidate();
    }

    void selectAll() {
        float w = bitmap.getWidth(), h = bitmap.getHeight();
        float[] all = {0, 0, w, 0, w, h, 0, h};
        System.arraycopy(all, 0, quad, 0, 8);
        invalidate();
    }

    /** Segi empat harus cembung, kalau tidak pelurusan perspektifnya rusak. */
    static boolean convex(float[] q) {
        for (int i = 0; i < 4; i++) {
            float ax = q[i * 2], ay = q[i * 2 + 1];
            float bx = q[(i + 1) % 4 * 2], by = q[(i + 1) % 4 * 2 + 1];
            float cx = q[(i + 2) % 4 * 2], cy = q[(i + 2) % 4 * 2 + 1];
            if ((bx - ax) * (cy - by) - (by - ay) * (cx - bx) <= 0) return false;
        }
        return true;
    }

    @Override
    protected void onSizeChanged(int w, int h, int oldW, int oldH) {
        float pad = 24 * dp;
        scale = Math.min((w - 2 * pad) / bitmap.getWidth(), (h - 2 * pad) / bitmap.getHeight());
        left = (w - bitmap.getWidth() * scale) / 2;
        top = (h - bitmap.getHeight() * scale) / 2;
        toView.setScale(scale, scale);
        toView.postTranslate(left, top);
    }

    private float vx(float x) { return left + x * scale; }

    private float vy(float y) { return top + y * scale; }

    private Path outline() {
        Path p = new Path();
        p.moveTo(vx(quad[0]), vy(quad[1]));
        for (int i = 1; i < 4; i++) p.lineTo(vx(quad[i * 2]), vy(quad[i * 2 + 1]));
        p.close();
        return p;
    }

    private void frame(Canvas c, Path p) {
        fill.setColor(Color.argb(40, 196, 38, 46));
        c.drawPath(p, fill);
        line.setColor(Color.rgb(255, 77, 85));
        line.setStrokeWidth(2 * dp);
        c.drawPath(p, line);
    }

    private void handle(Canvas c, float x, float y, float r) {
        fill.setColor(Color.WHITE);
        c.drawCircle(x, y, r, fill);
        line.setColor(Color.rgb(196, 38, 46));
        line.setStrokeWidth(3 * dp);
        c.drawCircle(x, y, r, line);
    }

    @Override
    protected void onDraw(Canvas c) {
        c.drawBitmap(bitmap, toView, image);
        Path p = outline();
        frame(c, p);
        for (int i = 0; i < 4; i++) {
            int j = (i + 1) % 4;
            handle(c, vx((quad[i * 2] + quad[j * 2]) / 2), vy((quad[i * 2 + 1] + quad[j * 2 + 1]) / 2), 6 * dp);
        }
        for (int i = 0; i < 4; i++) handle(c, vx(quad[i * 2]), vy(quad[i * 2 + 1]), 11 * dp);
        if (corner >= 0) loupe(c, p);
    }

    /* tampilan diperbesar 3x di pojok yang jauh dari jari */
    private void loupe(Canvas c, Path outline) {
        float x = vx(quad[corner * 2]), y = vy(quad[corner * 2 + 1]), r = 62 * dp, zoom = 3;
        float cx = x < getWidth() / 2f ? getWidth() - r - 8 * dp : r + 8 * dp, cy = r + 8 * dp;
        Path circle = new Path();
        circle.addCircle(cx, cy, r, Path.Direction.CW);
        c.save();
        c.clipPath(circle);
        c.drawColor(Color.BLACK);
        c.translate(cx - x * zoom, cy - y * zoom);
        c.scale(zoom, zoom);
        c.drawBitmap(bitmap, toView, image);
        line.setColor(Color.rgb(255, 77, 85));
        line.setStrokeWidth(dp / 2);
        c.drawPath(outline, line);
        c.restore();
        line.setColor(Color.WHITE);
        line.setStrokeWidth(dp);
        c.drawLine(cx - 12 * dp, cy, cx + 12 * dp, cy, line);
        c.drawLine(cx, cy - 12 * dp, cx, cy + 12 * dp, line);
        line.setStrokeWidth(3 * dp);
        c.drawCircle(cx, cy, r, line);
    }

    @Override
    @SuppressWarnings("ClickableViewAccessibility")
    public boolean onTouchEvent(MotionEvent e) {
        float x = e.getX(), y = e.getY();
        switch (e.getActionMasked()) {
            case MotionEvent.ACTION_DOWN: {
                corner = edge = -1;
                float best = 40 * dp;
                for (int i = 0; i < 4; i++) {
                    float d = (float) Math.hypot(vx(quad[i * 2]) - x, vy(quad[i * 2 + 1]) - y);
                    if (d < best) {
                        best = d;
                        corner = i;
                    }
                }
                if (corner < 0) {
                    best = 32 * dp;
                    for (int i = 0; i < 4; i++) {
                        int j = (i + 1) % 4;
                        float d = (float) Math.hypot(vx((quad[i * 2] + quad[j * 2]) / 2) - x,
                                vy((quad[i * 2 + 1] + quad[j * 2 + 1]) / 2) - y);
                        if (d < best) {
                            best = d;
                            edge = i;
                        }
                    }
                }
                /* geser relatif: sudut tidak melompat ke bawah jari */
                grabX = x;
                grabY = y;
                invalidate();
                return corner >= 0 || edge >= 0;
            }
            case MotionEvent.ACTION_MOVE: {
                float dx = (x - grabX) / scale, dy = (y - grabY) / scale;
                grabX = x;
                grabY = y;
                if (corner >= 0) move(corner, dx, dy);
                if (edge >= 0) {
                    move(edge, dx, dy);
                    move((edge + 1) % 4, dx, dy);
                }
                invalidate();
                return true;
            }
            case MotionEvent.ACTION_UP:
            case MotionEvent.ACTION_CANCEL:
                corner = edge = -1;
                invalidate();
                return true;
            default:
                return true;
        }
    }

    private void move(int i, float dx, float dy) {
        quad[i * 2] = Math.max(0, Math.min(bitmap.getWidth(), quad[i * 2] + dx));
        quad[i * 2 + 1] = Math.max(0, Math.min(bitmap.getHeight(), quad[i * 2 + 1] + dy));
    }
}
