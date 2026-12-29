package com.office.offline;

import android.app.Activity;
import android.content.Intent;
import android.util.Base64;

import androidx.activity.result.ActivityResult;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.ActivityCallback;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileInputStream;
import java.io.InputStream;

/**
 * Pemindai bawaan Alethra (ScanActivity). capture({pages}) -> {data: JPEG base64 satu halaman yang
 * sudah diluruskan} atau {cancelled: true}.
 */
@CapacitorPlugin(name = "DocScan")
public class DocScanPlugin extends Plugin {
    @PluginMethod
    public void capture(PluginCall call) {
        Intent i = new Intent(getContext(), ScanActivity.class);
        i.putExtra(ScanActivity.EXTRA_PAGES, call.getInt("pages", 0));
        startActivityForResult(call, i, "onCapture");
    }

    @ActivityCallback
    private void onCapture(PluginCall call, ActivityResult result) {
        if (call == null) return;
        Intent data = result.getData();
        String path = result.getResultCode() == Activity.RESULT_OK && data != null
                ? data.getStringExtra(ScanActivity.EXTRA_PATH) : null;
        if (path == null) {
            JSObject res = new JSObject();
            res.put("cancelled", true);
            call.resolve(res);
            return;
        }
        new Thread(() -> {
            File f = new File(path);
            try (InputStream in = new FileInputStream(f)) {
                ByteArrayOutputStream out = new ByteArrayOutputStream();
                byte[] buf = new byte[65536];
                for (int n; (n = in.read(buf)) > 0; ) out.write(buf, 0, n);
                JSObject res = new JSObject();
                res.put("data", Base64.encodeToString(out.toByteArray(), Base64.NO_WRAP));
                call.resolve(res);
            } catch (Exception | OutOfMemoryError e) {
                call.reject("Halaman pindaian gagal dibaca: " + e.getMessage());
            } finally {
                f.delete();
            }
        }).start();
    }
}
