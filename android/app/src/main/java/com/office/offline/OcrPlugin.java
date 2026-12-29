package com.office.offline;

import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Point;
import android.util.Base64;

import com.google.android.gms.common.moduleinstall.InstallStatusListener;
import com.google.android.gms.common.moduleinstall.ModuleInstall;
import com.google.android.gms.common.moduleinstall.ModuleInstallClient;
import com.google.android.gms.common.moduleinstall.ModuleInstallRequest;
import com.google.android.gms.common.moduleinstall.ModuleInstallStatusUpdate;
import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import com.google.mlkit.vision.common.InputImage;
import com.google.mlkit.vision.text.Text;
import com.google.mlkit.vision.text.TextRecognition;
import com.google.mlkit.vision.text.TextRecognizer;
import com.google.mlkit.vision.text.latin.TextRecognizerOptions;

/**
 * OCR di perangkat (ML Kit, model aksara Latin diunduh sekali lewat Google Play Services).
 * status() -> {installed}; download() memasang model, kemajuan lewat event "ocrProgress".
 * recognize({image: JPEG base64}) -> {words: [{t, p: [x,y x4]}]}, sudut urut kiri-atas,
 * kanan-atas, kanan-bawah, kiri-bawah dalam piksel gambar.
 */
@CapacitorPlugin(name = "Ocr")
public class OcrPlugin extends Plugin {
    private TextRecognizer recognizer;

    private TextRecognizer recognizer() {
        if (recognizer == null) recognizer = TextRecognition.getClient(TextRecognizerOptions.DEFAULT_OPTIONS);
        return recognizer;
    }

    @PluginMethod
    public void status(PluginCall call) {
        ModuleInstall.getClient(getContext()).areModulesAvailable(recognizer())
                .addOnSuccessListener(r -> {
                    JSObject res = new JSObject();
                    res.put("installed", r.areModulesAvailable());
                    call.resolve(res);
                })
                .addOnFailureListener(e -> call.reject("Google Play Services tidak tersedia: " + e.getMessage()));
    }

    @PluginMethod
    public void download(PluginCall call) {
        ModuleInstallClient client = ModuleInstall.getClient(getContext());
        InstallStatusListener listener = new InstallStatusListener() {
            @Override
            public void onInstallStatusUpdated(ModuleInstallStatusUpdate u) {
                ModuleInstallStatusUpdate.ProgressInfo pi = u.getProgressInfo();
                if (pi != null && pi.getTotalBytesToDownload() > 0) {
                    JSObject ev = new JSObject();
                    ev.put("percent", pi.getBytesDownloaded() * 100 / pi.getTotalBytesToDownload());
                    notifyListeners("ocrProgress", ev);
                }
                int s = u.getInstallState();
                if (s == ModuleInstallStatusUpdate.InstallState.STATE_COMPLETED) {
                    client.unregisterListener(this);
                    call.resolve();
                } else if (s == ModuleInstallStatusUpdate.InstallState.STATE_FAILED
                        || s == ModuleInstallStatusUpdate.InstallState.STATE_CANCELED) {
                    client.unregisterListener(this);
                    call.reject("Unduhan gagal (kode " + u.getErrorCode() + ")");
                }
            }
        };
        client.installModules(ModuleInstallRequest.newBuilder().addApi(recognizer()).setListener(listener).build())
                .addOnSuccessListener(r -> { if (r.areModulesAlreadyInstalled()) call.resolve(); })
                .addOnFailureListener(e -> call.reject("Unduhan gagal: " + e.getMessage()));
    }

    @PluginMethod
    public void recognize(PluginCall call) {
        String b64 = call.getString("image");
        if (b64 == null) { call.reject("Gambar kosong"); return; }
        try {
            byte[] data = Base64.decode(b64, Base64.DEFAULT);
            final Bitmap bmp = BitmapFactory.decodeByteArray(data, 0, data.length);
            if (bmp == null) { call.reject("Gambar tidak bisa dibaca"); return; }
            recognizer().process(InputImage.fromBitmap(bmp, 0))
                    .addOnSuccessListener(text -> {
                        JSArray words = new JSArray();
                        for (Text.TextBlock block : text.getTextBlocks())
                            for (Text.Line line : block.getLines())
                                for (Text.Element el : line.getElements()) {
                                    Point[] c = el.getCornerPoints();
                                    if (c == null || c.length < 4) continue;
                                    JSArray p = new JSArray();
                                    for (int i = 0; i < 4; i++) { p.put(c[i].x); p.put(c[i].y); }
                                    JSObject w = new JSObject();
                                    w.put("t", el.getText());
                                    w.put("p", p);
                                    words.put(w);
                                }
                        bmp.recycle();
                        JSObject res = new JSObject();
                        res.put("words", words);
                        call.resolve(res);
                    })
                    .addOnFailureListener(e -> { bmp.recycle(); call.reject("OCR gagal: " + e.getMessage()); });
        } catch (Exception | OutOfMemoryError e) {
            call.reject("OCR gagal: " + e.getMessage());
        }
    }

    @Override
    protected void handleOnDestroy() {
        if (recognizer != null) recognizer.close();
    }
}
