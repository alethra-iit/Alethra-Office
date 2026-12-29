package com.office.offline;

import android.app.Activity;
import android.net.Uri;
import android.util.Base64;

import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.IntentSenderRequest;
import androidx.activity.result.contract.ActivityResultContracts;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import com.google.mlkit.vision.documentscanner.GmsDocumentScannerOptions;
import com.google.mlkit.vision.documentscanner.GmsDocumentScanning;
import com.google.mlkit.vision.documentscanner.GmsDocumentScanningResult;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;

/**
 * Pindai dokumen dengan kamera (ML Kit Document Scanner; layar pemindai dan modelnya
 * diunduh Google Play Services). scan() -> {data: PDF base64} atau {cancelled: true}.
 */
@CapacitorPlugin(name = "Scan")
public class ScanPlugin extends Plugin {
    private ActivityResultLauncher<IntentSenderRequest> launcher;
    private PluginCall pending;

    @Override
    public void load() {
        launcher = getActivity().registerForActivityResult(
                new ActivityResultContracts.StartIntentSenderForResult(), result -> {
                    final PluginCall call = pending;
                    pending = null;
                    if (call == null) return;
                    GmsDocumentScanningResult r = result.getResultCode() == Activity.RESULT_OK
                            ? GmsDocumentScanningResult.fromActivityResultIntent(result.getData()) : null;
                    if (r == null || r.getPdf() == null) {
                        JSObject res = new JSObject();
                        res.put("cancelled", true);
                        call.resolve(res);
                        return;
                    }
                    final Uri uri = r.getPdf().getUri();
                    new Thread(() -> {
                        try (InputStream in = getContext().getContentResolver().openInputStream(uri)) {
                            ByteArrayOutputStream out = new ByteArrayOutputStream();
                            byte[] buf = new byte[65536];
                            for (int n; (n = in.read(buf)) > 0; ) out.write(buf, 0, n);
                            JSObject res = new JSObject();
                            res.put("data", Base64.encodeToString(out.toByteArray(), Base64.NO_WRAP));
                            call.resolve(res);
                        } catch (Exception | OutOfMemoryError e) {
                            call.reject("Hasil pindaian gagal dibaca: " + e.getMessage());
                        }
                    }).start();
                });
    }

    @PluginMethod
    public void scan(PluginCall call) {
        if (pending != null) { call.reject("Pemindai sedang dibuka"); return; }
        pending = call;
        GmsDocumentScannerOptions options = new GmsDocumentScannerOptions.Builder()
                .setGalleryImportAllowed(true)
                .setResultFormats(GmsDocumentScannerOptions.RESULT_FORMAT_PDF)
                .setScannerMode(GmsDocumentScannerOptions.SCANNER_MODE_FULL)
                .build();
        GmsDocumentScanning.getClient(options).getStartScanIntent(getActivity())
                .addOnSuccessListener(sender -> launcher.launch(new IntentSenderRequest.Builder(sender).build()))
                .addOnFailureListener(e -> {
                    pending = null;
                    call.reject("Pemindai belum bisa dibuka: " + e.getMessage());
                });
    }
}
