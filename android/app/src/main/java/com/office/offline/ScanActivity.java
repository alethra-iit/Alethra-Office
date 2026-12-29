package com.office.offline;

import android.Manifest;
import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.content.res.Configuration;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Matrix;
import android.graphics.Paint;
import android.graphics.Path;
import android.graphics.RectF;
import android.graphics.SurfaceTexture;
import android.graphics.drawable.Drawable;
import android.graphics.drawable.GradientDrawable;
import android.graphics.drawable.LayerDrawable;
import android.media.ExifInterface;
import android.net.Uri;
import android.os.Bundle;
import android.os.SystemClock;
import android.util.Size;
import android.view.Gravity;
import android.view.Surface;
import android.view.TextureView;
import android.view.View;
import android.view.WindowManager;
import android.widget.Button;
import android.widget.FrameLayout;
import android.widget.LinearLayout;
import android.widget.TextView;
import android.widget.Toast;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;

/**
 * Pemindai bawaan Alethra, native: kamera Camera2 dengan deteksi tepi langsung -> potong 4 sudut
 * -> halaman diluruskan. Hasil: RESULT_OK dengan extra "path" (berkas JPEG di cache).
 * Tinjau, filter, dan PDF tetap di www/scan.js.
 */
public class ScanActivity extends Activity implements DocCamera.Listener {
    static final String EXTRA_PAGES = "pages";
    static final String EXTRA_PATH = "path";

    private static final int ASK_CAMERA = 1, PICK_IMAGE = 2;
    private static final int PHOTO_MAX = 4096, DETECT_MAX = 1600, PAGE_MAX = 2200;
    private static final int RED = Color.rgb(196, 38, 46), GREY = Color.rgb(44, 44, 44);

    private float dp;
    private DocCamera camera;
    /* busy = menunggu foto atau mengolah; processing = sedang mengolah (tidak boleh disela) */
    private boolean resumed, busy, processing, auto = true, torch;
    private int fittedDegrees;

    /* layar kamera */
    private TextureView texture;
    private FrameLayout stage;
    private Overlay overlay;
    private TextView hint;
    private Button shutter, torchButton;

    /* layar potong (null = layar kamera) */
    private Bitmap shot;
    private CropView crop;
    private boolean found;
    /* sudut hasil pindai, disimpan agar bisa dikembalikan */
    private float[] scanned;

    /* sudut langsung, ternormalisasi 0..1 pada gambar tegak */
    private float[] live, ref;
    private int misses;
    private long stableSince, openedAt;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        dp = getResources().getDisplayMetrics().density;
        getWindow().addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
        showCamera();
        if (checkSelfPermission(Manifest.permission.CAMERA) != PackageManager.PERMISSION_GRANTED)
            requestPermissions(new String[]{Manifest.permission.CAMERA}, ASK_CAMERA);
    }

    @Override
    protected void onResume() {
        super.onResume();
        resumed = true;
        startCamera();
    }

    @Override
    protected void onPause() {
        resumed = false;
        stopCamera();
        /* jepretan yang belum sempat datang tidak akan datang lagi */
        if (crop == null && !processing) setBusy(false);
        super.onPause();
    }

    @Override
    public void onRequestPermissionsResult(int code, String[] permissions, int[] results) {
        if (code != ASK_CAMERA) return;
        if (results.length > 0 && results[0] == PackageManager.PERMISSION_GRANTED) startCamera();
        else if (hint != null) hint.setText("Izinkan akses kamera, atau pilih dari Galeri");
    }

    @Override
    public void onConfigurationChanged(Configuration config) {
        super.onConfigurationChanged(config);
        if (crop != null) showCrop(crop.quad);
        else {
            stopCamera();
            showCamera();
        }
    }

    @Override
    @SuppressWarnings("deprecation")
    public void onBackPressed() {
        if (processing) return;
        if (crop != null) showCamera();
        else super.onBackPressed();
    }

    /* ------------------------------------------------------------------ tampilan */

    private int px(float v) { return Math.round(v * dp); }

    private Button button(String text, int color, View.OnClickListener click) {
        Button b = new Button(this);
        b.setText(text);
        b.setAllCaps(false);
        b.setTextColor(Color.WHITE);
        b.setTextSize(14);
        b.setMinWidth(0);
        b.setMinimumWidth(0);
        b.setPadding(px(14), 0, px(14), 0);
        GradientDrawable d = new GradientDrawable();
        d.setColor(color);
        d.setCornerRadius(px(12));
        b.setBackground(d);
        b.setOnClickListener(v -> {
            if (!processing) click.onClick(v);
        });
        return b;
    }

    private LinearLayout.LayoutParams gap(int width, int height) {
        LinearLayout.LayoutParams p = new LinearLayout.LayoutParams(width, height);
        p.setMargins(px(5), 0, px(5), 0);
        return p;
    }

    @SuppressWarnings("deprecation")
    private LinearLayout page(String title, View body, LinearLayout foot) {
        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);
        root.setBackgroundColor(Color.rgb(20, 20, 20));
        root.setOnApplyWindowInsetsListener((v, i) -> {
            v.setPadding(i.getSystemWindowInsetLeft(), i.getSystemWindowInsetTop(),
                    i.getSystemWindowInsetRight(), i.getSystemWindowInsetBottom());
            return i.consumeSystemWindowInsets();
        });
        LinearLayout head = new LinearLayout(this);
        head.setGravity(Gravity.CENTER_VERTICAL);
        head.setPadding(px(7), px(8), px(7), px(8));
        Button back = button("", Color.TRANSPARENT, v -> onBackPressed());
        back.setForeground(getDrawable(R.drawable.ic_back));
        back.setForegroundGravity(Gravity.CENTER);
        back.setContentDescription("Kembali");
        head.addView(back, gap(px(48), px(44)));
        TextView t = new TextView(this);
        t.setText(title);
        t.setTextColor(Color.WHITE);
        t.setTextSize(16);
        head.addView(t, gap(0, -2));
        ((LinearLayout.LayoutParams) t.getLayoutParams()).weight = 1;
        root.addView(head, new LinearLayout.LayoutParams(-1, -2));
        root.addView(body, new LinearLayout.LayoutParams(-1, 0, 1));
        foot.setGravity(Gravity.CENTER);
        foot.setPadding(px(7), px(12), px(7), px(12));
        root.addView(foot, new LinearLayout.LayoutParams(-1, -2));
        setContentView(root);
        root.requestApplyInsets();
        return root;
    }

    private void showCamera() {
        stopCamera();
        crop = null;
        shot = null;
        busy = processing;
        torch = false;
        live = ref = null;

        stage = new FrameLayout(this);
        texture = new TextureView(this);
        overlay = new Overlay();
        hint = new TextView(this);
        hint.setText("Membuka kamera\u2026");
        hint.setTextColor(Color.WHITE);
        hint.setTextSize(13);
        hint.setPadding(px(12), px(6), px(12), px(6));
        GradientDrawable pill = new GradientDrawable();
        pill.setColor(Color.argb(150, 0, 0, 0));
        pill.setCornerRadius(px(20));
        hint.setBackground(pill);
        stage.addView(texture, new FrameLayout.LayoutParams(-1, -1, Gravity.CENTER));
        stage.addView(overlay, new FrameLayout.LayoutParams(-1, -1));
        FrameLayout.LayoutParams hp = new FrameLayout.LayoutParams(-2, -2, Gravity.TOP | Gravity.CENTER_HORIZONTAL);
        hp.topMargin = px(10);
        stage.addView(hint, hp);
        stage.addOnLayoutChangeListener((v, l, t, r, b, ol, ot, or, ob) -> v.post(this::fitPreview));
        texture.setSurfaceTextureListener(new TextureView.SurfaceTextureListener() {
            @Override
            public void onSurfaceTextureAvailable(SurfaceTexture s, int w, int h) { startCamera(); }

            @Override
            public void onSurfaceTextureSizeChanged(SurfaceTexture s, int w, int h) { fitPreview(); }

            @Override
            public boolean onSurfaceTextureDestroyed(SurfaceTexture s) {
                stopCamera();
                return true;
            }

            @Override
            public void onSurfaceTextureUpdated(SurfaceTexture s) {}
        });

        LinearLayout foot = new LinearLayout(this);
        foot.addView(side(button("Galeri", GREY, v -> pickImage())), new LinearLayout.LayoutParams(0, -2, 1));
        shutter = button("", Color.WHITE, v -> shoot());
        /* cincin putih, celah tipis, lalu lingkaran putih */
        GradientDrawable ring = new GradientDrawable();
        ring.setShape(GradientDrawable.OVAL);
        ring.setColor(Color.TRANSPARENT);
        ring.setStroke(px(5), Color.WHITE);
        GradientDrawable disc = new GradientDrawable();
        disc.setShape(GradientDrawable.OVAL);
        disc.setColor(Color.WHITE);
        LayerDrawable face = new LayerDrawable(new Drawable[]{ring, disc});
        face.setLayerInset(1, px(7), px(7), px(7), px(7));
        shutter.setBackground(face);
        shutter.setContentDescription("Jepret");
        shutter.setEnabled(false);
        foot.addView(shutter, gap(px(68), px(68)));
        torchButton = button("", Color.TRANSPARENT, v -> {
            if (camera == null) return;
            torch = !torch;
            camera.setTorch(torch);
            torchButton.getForeground().setTint(torch ? Color.rgb(255, 210, 60) : Color.WHITE);
        });
        torchButton.setForeground(getDrawable(R.drawable.ic_torch).mutate());
        torchButton.setForegroundGravity(Gravity.CENTER);
        torchButton.setContentDescription("Lampu");
        torchButton.setEnabled(false);
        Button[] a = new Button[1];
        a[0] = button("Otomatis", GREY, v -> {
            auto = !auto;
            tint(a[0], auto);
        });
        tint(a[0], auto);
        foot.addView(side(a[0]), new LinearLayout.LayoutParams(0, -2, 1));

        int n = getIntent().getIntExtra(EXTRA_PAGES, 0);
        LinearLayout root = page("Pindai Dokumen" + (n > 0 ? " (" + n + " halaman)" : ""), stage, foot);
        ((LinearLayout) root.getChildAt(0)).addView(torchButton, gap(px(48), px(44)));
        startCamera();
    }

    /* dua sisi sama lebar agar tombol jepret tepat di tengah */
    private LinearLayout side(Button b) {
        LinearLayout box = new LinearLayout(this);
        box.setGravity(Gravity.CENTER);
        box.addView(b, gap(-2, px(46)));
        return box;
    }

    private void tint(Button b, boolean on) {
        ((GradientDrawable) b.getBackground()).setStroke(on ? px(2) : 0, Color.rgb(255, 107, 114));
    }

    /* ikon di atas, teks di bawah */
    private Button icon(int image, String label, View.OnClickListener click) {
        Button b = button(label, GREY, click);
        b.setTextSize(12);
        b.setGravity(Gravity.CENTER);
        b.setPadding(0, px(8), 0, px(6));
        b.setCompoundDrawablesWithIntrinsicBounds(0, image, 0, 0);
        return b;
    }

    private void showCrop(float[] quad) {
        stopCamera();
        busy = false;
        crop = new CropView(this, shot, quad);
        LinearLayout foot = new LinearLayout(this);
        foot.addView(icon(R.drawable.ic_retake, "Ulangi", v -> showCamera()), gap(px(64), px(58)));
        foot.addView(icon(R.drawable.ic_undo, "Awal", v -> crop.reset(scanned)), gap(px(64), px(58)));
        foot.addView(icon(R.drawable.ic_full, "Semua", v -> crop.selectAll()), gap(px(64), px(58)));
        foot.addView(button("Pakai", RED, v -> use()), gap(px(96), px(58)));
        page(found ? "Periksa sudut, lalu Pakai" : "Potong: geser keempat sudut", crop, foot);
    }

    /* ------------------------------------------------------------------ kamera */

    private void startCamera() {
        if (!resumed || crop != null || camera != null || texture == null || !texture.isAvailable()
                || checkSelfPermission(Manifest.permission.CAMERA) != PackageManager.PERMISSION_GRANTED) return;
        try {
            camera = new DocCamera(this, this);
            openedAt = SystemClock.elapsedRealtime();
            fitPreview();
            camera.open(texture.getSurfaceTexture());
        } catch (Exception e) {
            stopCamera();
            hint.setText("Kamera tidak bisa dibuka. Pilih dari Galeri.");
        }
    }

    private void stopCamera() {
        if (camera != null) camera.close();
        if (shutter != null) shutter.setEnabled(false);
        camera = null;
        live = ref = null;
        if (overlay != null) overlay.invalidate();
    }

    @SuppressWarnings("deprecation")
    private int displayDegrees() {
        switch (getWindowManager().getDefaultDisplay().getRotation()) {
            case Surface.ROTATION_90: return 90;
            case Surface.ROTATION_180: return 180;
            case Surface.ROTATION_270: return 270;
            default: return 0;
        }
    }

    /** Putaran searah jarum jam agar gambar sensor tegak di layar. */
    private int rotation() {
        int sensor = camera == null ? 90 : camera.sensorOrientation();
        return (sensor - displayDegrees() + 360) % 360;
    }

    /** Pratinjau dipaskan utuh (tanpa terpotong) di tengah panggung. */
    private void fitPreview() {
        if (camera == null || texture == null || stage.getWidth() == 0) return;
        Size s = camera.previewSize();
        boolean swap = rotation() % 180 != 0;
        float sw = swap ? s.getHeight() : s.getWidth(), sh = swap ? s.getWidth() : s.getHeight();
        float k = Math.min(stage.getWidth() / sw, stage.getHeight() / sh);
        int w = Math.round(sw * k), h = Math.round(sh * k);
        FrameLayout.LayoutParams p = (FrameLayout.LayoutParams) texture.getLayoutParams();
        if (p.width != w || p.height != h) {
            p.width = w;
            p.height = h;
            texture.setLayoutParams(p);
        }
        /* TextureView sudah memperhitungkan arah sensor, tetapi tidak putaran layar */
        Matrix m = new Matrix();
        int d = fittedDegrees = displayDegrees();
        float cx = w / 2f, cy = h / 2f;
        if (d == 90 || d == 270) {
            RectF view = new RectF(0, 0, w, h), buf = new RectF(0, 0, s.getHeight(), s.getWidth());
            buf.offset(cx - buf.centerX(), cy - buf.centerY());
            m.setRectToRect(view, buf, Matrix.ScaleToFit.FILL);
            float fill = Math.max(h / (float) s.getHeight(), w / (float) s.getWidth());
            m.postScale(fill, fill, cx, cy);
            m.postRotate(d == 90 ? -90 : 90, cx, cy);
        } else if (d == 180) m.postRotate(180, cx, cy);
        texture.setTransform(m);
        overlay.invalidate();
    }

    @Override
    public void onReady(boolean hasFlash) {
        runOnUiThread(() -> {
            if (camera == null || crop != null) return;
            shutter.setEnabled(true);
            torchButton.setEnabled(hasFlash);
            hint.setText("Arahkan ke dokumen");
        });
    }

    @Override
    public void onError(String message) {
        runOnUiThread(() -> {
            toast(message);
            if (crop == null) {
                setBusy(false);
                hint.setText(message);
            }
        });
    }

    @Override
    public void onFrame(DocDetector.Img frame) {
        float[] q = DocDetector.detect(frame);
        runOnUiThread(() -> track(q, frame.w, frame.h));
    }

    /** Putar sudut ternormalisasi sebesar r derajat, lalu mulai lagi dari kiri-atas. */
    private static float[] upright(float[] q, int r) {
        float[] o = new float[8];
        int first = 0;
        for (int i = 0; i < 4; i++) {
            float x = q[i * 2], y = q[i * 2 + 1];
            o[i * 2] = r == 90 ? 1 - y : r == 180 ? 1 - x : r == 270 ? y : x;
            o[i * 2 + 1] = r == 90 ? x : r == 180 ? 1 - y : r == 270 ? 1 - x : y;
            if (o[i * 2] + o[i * 2 + 1] < o[first * 2] + o[first * 2 + 1]) first = i;
        }
        float[] out = new float[8];
        for (int i = 0; i < 4; i++) {
            out[i * 2] = o[(first + i) % 4 * 2];
            out[i * 2 + 1] = o[(first + i) % 4 * 2 + 1];
        }
        return out;
    }

    private static float far(float[] a, float[] b) {
        float m = 0;
        for (int i = 0; i < 8; i += 2) m = Math.max(m, (float) Math.hypot(a[i] - b[i], a[i + 1] - b[i + 1]));
        return m;
    }

    /* haluskan sudut antar-bingkai; jepret sendiri bila dokumen diam ~1 detik */
    private void track(float[] q, int w, int h) {
        if (camera == null || crop != null || busy) return;
        /* putaran 180 derajat tidak memicu onConfigurationChanged */
        if (displayDegrees() != fittedDegrees) fitPreview();
        long now = SystemClock.elapsedRealtime();
        if (q != null) {
            float[] n = new float[8];
            for (int i = 0; i < 8; i += 2) {
                n[i] = q[i] / w;
                n[i + 1] = q[i + 1] / h;
            }
            n = upright(n, rotation());
            misses = 0;
            if (ref == null || far(n, ref) > .025f) {
                ref = n;
                stableSince = now;
            }
            if (live != null && far(n, live) < .075f) {
                float a = far(n, live) < .008f ? .25f : .65f; /* diam: haluskan kuat; bergerak: ikuti cepat */
                for (int i = 0; i < 8; i++) n[i] = live[i] + (n[i] - live[i]) * a;
            }
            live = n;
        } else if (++misses > 3) live = ref = null;
        overlay.invalidate();
        hint.setText(live == null ? "Arahkan ke dokumen, keempat sudut terlihat"
                : auto ? "Dokumen terdeteksi, tahan diam" : "Dokumen terdeteksi");
        if (auto && ref != null && misses == 0 && now - stableSince > 1000 && now - openedAt > 1800) shoot();
    }

    private void setBusy(boolean b) {
        busy = b;
        if (crop == null && shutter != null) shutter.setEnabled(!b && camera != null);
    }

    private void shoot() {
        if (busy || camera == null) return;
        setBusy(true);
        hint.setText("Mengambil gambar, tahan diam\u2026");
        camera.takePhoto();
        DocCamera asked = camera;
        stage.postDelayed(() -> {
            if (camera != asked || !busy || processing || crop != null) return;
            toast("Kamera tidak merespons, coba lagi");
            showCamera();
        }, 8000);
    }

    @Override
    public void onPhoto(byte[] jpeg) {
        runOnUiThread(() -> {
            if (camera == null || crop != null || processing) return;
            int rotate = rotation();
            float[] fallback = live == null ? null : live.clone();
            hint.setText("Mencari tepi dokumen\u2026");
            prepare(() -> {
                BitmapFactory.Options o = new BitmapFactory.Options();
                o.inJustDecodeBounds = true;
                BitmapFactory.decodeByteArray(jpeg, 0, jpeg.length, o);
                sample(o);
                Bitmap b = BitmapFactory.decodeByteArray(jpeg, 0, jpeg.length, o);
                Matrix m = new Matrix();
                m.postRotate(rotate);
                return transform(b, m);
            }, fallback);
        });
    }

    /* ------------------------------------------------------------------ galeri */

    private void pickImage() {
        Intent i = new Intent(Intent.ACTION_GET_CONTENT).setType("image/*").addCategory(Intent.CATEGORY_OPENABLE);
        try {
            startActivityForResult(i, PICK_IMAGE);
        } catch (ActivityNotFoundException e) {
            toast("Tidak ada aplikasi galeri");
        }
    }

    @Override
    protected void onActivityResult(int code, int result, Intent data) {
        if (code != PICK_IMAGE || result != RESULT_OK || data == null || data.getData() == null) return;
        Uri uri = data.getData();
        setBusy(true);
        hint.setText("Membaca gambar\u2026");
        prepare(() -> load(uri), null);
    }

    /* disalin dulu ke cache supaya arah EXIF bisa dibaca */
    private Bitmap load(Uri uri) throws IOException {
        File f = new File(getCacheDir(), "scan_pick");
        try (InputStream in = getContentResolver().openInputStream(uri); OutputStream out = new FileOutputStream(f)) {
            if (in == null) throw new IOException("Gambar tidak bisa dibuka");
            byte[] buf = new byte[65536];
            for (int n; (n = in.read(buf)) > 0; ) out.write(buf, 0, n);
        }
        try {
            BitmapFactory.Options o = new BitmapFactory.Options();
            o.inJustDecodeBounds = true;
            BitmapFactory.decodeFile(f.getPath(), o);
            sample(o);
            Bitmap b = BitmapFactory.decodeFile(f.getPath(), o);
            int e = new ExifInterface(f.getPath()).getAttributeInt(ExifInterface.TAG_ORIENTATION, 1);
            Matrix m = new Matrix();
            if (e == 2) m.setScale(-1, 1);
            else if (e == 3) m.setRotate(180);
            else if (e == 4) m.setScale(1, -1);
            else if (e == 5) {
                m.setRotate(90);
                m.postScale(-1, 1);
            } else if (e == 6) m.setRotate(90);
            else if (e == 7) {
                m.setRotate(-90);
                m.postScale(-1, 1);
            } else if (e == 8) m.setRotate(-90);
            return transform(b, m);
        } finally {
            f.delete();
        }
    }

    /* ------------------------------------------------------------------ olah gambar */

    private interface Source {
        Bitmap get() throws Exception;
    }

    private static void sample(BitmapFactory.Options o) {
        int s = 1;
        while (Math.max(o.outWidth, o.outHeight) / s > PHOTO_MAX) s *= 2;
        o.inJustDecodeBounds = false;
        o.inSampleSize = s;
        o.inPreferredConfig = Bitmap.Config.ARGB_8888;
    }

    private static Bitmap transform(Bitmap b, Matrix m) throws IOException {
        if (b == null) throw new IOException("Gambar tidak bisa dibaca");
        return m.isIdentity() ? b : Bitmap.createBitmap(b, 0, 0, b.getWidth(), b.getHeight(), m, true);
    }

    /** Di utas latar: muat gambar, cari sudut pada resolusi tinggi, lalu buka layar potong. */
    private void prepare(Source source, float[] fallback) {
        busy = processing = true;
        new Thread(() -> {
            try {
                Bitmap b = source.get();
                int w = b.getWidth(), h = b.getHeight();
                float k = Math.min(1f, DETECT_MAX / (float) Math.max(w, h));
                Bitmap s = k < 1 ? Bitmap.createScaledBitmap(b, Math.round(w * k), Math.round(h * k), true) : b;
                int sw = s.getWidth(), sh = s.getHeight();
                int[] pixels = new int[sw * sh];
                s.getPixels(pixels, 0, sw, 0, 0, sw, sh);
                DocDetector.Img img = DocDetector.Img.fromArgb(pixels, sw, sh);
                float[] q = DocDetector.detect(img);
                if (q == null && fallback != null) {
                    /* pakai sudut dari pratinjau, dipertajam pada foto */
                    float[] f = new float[8];
                    for (int i = 0; i < 8; i += 2) {
                        f[i] = fallback[i] * sw;
                        f[i + 1] = fallback[i + 1] * sh;
                    }
                    q = DocDetector.refine(img, f, 16);
                }
                boolean ok = q != null;
                float[] quad = ok ? new float[8] : new float[]{w * .05f, h * .05f, w * .95f, h * .05f,
                        w * .95f, h * .95f, w * .05f, h * .95f};
                if (ok)
                    for (int i = 0; i < 8; i += 2) {
                        quad[i] = Math.min(w, q[i] * w / sw);
                        quad[i + 1] = Math.min(h, q[i + 1] * h / sh);
                    }
                runOnUiThread(() -> {
                    processing = false;
                    if (isFinishing() || isDestroyed()) return;
                    shot = b;
                    found = ok;
                    scanned = quad.clone();
                    showCrop(quad);
                });
            } catch (Exception | OutOfMemoryError e) {
                runOnUiThread(() -> {
                    processing = false;
                    toast("Gagal: " + e.getMessage());
                    showCamera();
                });
            }
        }).start();
    }

    private static float dist(float[] q, int a, int b) {
        return (float) Math.hypot(q[a * 2] - q[b * 2], q[a * 2 + 1] - q[b * 2 + 1]);
    }

    /** Luruskan perspektif lalu kembalikan ke aplikasi. */
    private void use() {
        float[] q = crop.quad.clone();
        if (!CropView.convex(q)) {
            toast("Sudut bersilangan, atur lagi");
            return;
        }
        float w = Math.max(dist(q, 0, 1), dist(q, 3, 2)), h = Math.max(dist(q, 0, 3), dist(q, 1, 2));
        float k = Math.min(1f, PAGE_MAX / Math.max(w, h));
        int W = Math.max(1, Math.round(w * k)), H = Math.max(1, Math.round(h * k));
        Bitmap src = shot;
        busy = processing = true;
        new Thread(() -> {
            try {
                Bitmap out = Bitmap.createBitmap(W, H, Bitmap.Config.ARGB_8888);
                Matrix m = new Matrix();
                if (!m.setPolyToPoly(q, 0, new float[]{0, 0, W, 0, W, H, 0, H}, 0, 4))
                    throw new IOException("Sudut tidak bisa diluruskan");
                Canvas c = new Canvas(out);
                c.drawColor(Color.WHITE);
                c.drawBitmap(src, m, new Paint(Paint.FILTER_BITMAP_FLAG | Paint.ANTI_ALIAS_FLAG | Paint.DITHER_FLAG));
                File f = new File(getCacheDir(), "scan_page.jpg");
                try (OutputStream o = new FileOutputStream(f)) {
                    if (!out.compress(Bitmap.CompressFormat.JPEG, 92, o)) throw new IOException("Gagal menyimpan halaman");
                }
                runOnUiThread(() -> {
                    setResult(RESULT_OK, new Intent().putExtra(EXTRA_PATH, f.getPath()));
                    finish();
                });
            } catch (Exception | OutOfMemoryError e) {
                runOnUiThread(() -> {
                    busy = processing = false;
                    toast("Gagal: " + e.getMessage());
                });
            }
        }).start();
    }

    private void toast(String message) {
        Toast.makeText(this, message, Toast.LENGTH_SHORT).show();
    }

    /** Bingkai biru di atas pratinjau. */
    private class Overlay extends View {
        private final Paint paint = new Paint(Paint.ANTI_ALIAS_FLAG);

        Overlay() {
            super(ScanActivity.this);
        }

        @Override
        protected void onDraw(Canvas c) {
            if (live == null || texture == null) return;
            Path p = new Path();
            for (int i = 0; i < 8; i += 2) {
                float x = texture.getLeft() + live[i] * texture.getWidth();
                float y = texture.getTop() + live[i + 1] * texture.getHeight();
                if (i == 0) p.moveTo(x, y);
                else p.lineTo(x, y);
            }
            p.close();
            paint.setStyle(Paint.Style.FILL);
            paint.setColor(Color.argb(60, 46, 160, 255));
            c.drawPath(p, paint);
            paint.setStyle(Paint.Style.STROKE);
            paint.setStrokeWidth(px(3));
            paint.setColor(Color.rgb(46, 160, 255));
            c.drawPath(p, paint);
        }
    }
}
