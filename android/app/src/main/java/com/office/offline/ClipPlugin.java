package com.office.offline;

import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Context;
import android.net.Uri;
import android.util.Base64;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;

/* Membaca papan klip Android: WebView tidak mengizinkan navigator.clipboard.readText(). */
@CapacitorPlugin(name = "Clip")
public class ClipPlugin extends Plugin {
    private static final int MAX_IMAGE = 8 * 1024 * 1024;

    @PluginMethod
    public void read(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            try {
                Context c = getContext();
                ClipboardManager cm = (ClipboardManager) c.getSystemService(Context.CLIPBOARD_SERVICE);
                ClipData clip = cm == null ? null : cm.getPrimaryClip();
                JSObject out = new JSObject();
                if (clip != null && clip.getItemCount() > 0) {
                    ClipData.Item item = clip.getItemAt(0);
                    Uri uri = item.getUri();
                    String type = uri == null ? null : c.getContentResolver().getType(uri);
                    if (type != null && type.startsWith("image/")) {
                        try (InputStream in = c.getContentResolver().openInputStream(uri)) {
                            ByteArrayOutputStream buf = new ByteArrayOutputStream();
                            byte[] b = new byte[8192];
                            for (int n; (n = in.read(b)) > 0; ) {
                                buf.write(b, 0, n);
                                if (buf.size() > MAX_IMAGE) throw new Exception("Gambar terlalu besar");
                            }
                            out.put("image", "data:" + type + ";base64," + Base64.encodeToString(buf.toByteArray(), Base64.NO_WRAP));
                        }
                    } else {
                        if (item.getHtmlText() != null) out.put("html", item.getHtmlText());
                        CharSequence text = item.coerceToText(c);
                        if (text != null) out.put("text", text.toString());
                    }
                }
                call.resolve(out);
            } catch (Exception e) {
                call.reject(e.getMessage());
            }
        });
    }
}
