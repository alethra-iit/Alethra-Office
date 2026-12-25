package com.office.offline;

import android.speech.tts.TextToSpeech;
import android.speech.tts.UtteranceProgressListener;

import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.util.Locale;

/** Text to speech bawaan Android (WebView tidak menyediakan speechSynthesis). */
@CapacitorPlugin(name = "Tts")
public class TtsPlugin extends Plugin {
    private TextToSpeech tts;
    private boolean ready = false;
    private PluginCall current;
    private int seq = 0;

    @PluginMethod
    public void speak(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            finish(false);
            current = call;
            if (ready) {
                say();
                return;
            }
            if (tts != null) return; // masih menyiapkan mesin suara
            tts = new TextToSpeech(getContext(), status -> getActivity().runOnUiThread(() -> {
                if (status != TextToSpeech.SUCCESS) {
                    tts = null;
                    fail("Mesin suara tidak tersedia di HP ini");
                    return;
                }
                ready = true;
                tts.setOnUtteranceProgressListener(new UtteranceProgressListener() {
                    @Override public void onStart(String id) {}
                    @Override public void onDone(String id) { end(id, true); }
                    @Override public void onError(String id) { end(id, false); }
                });
                if (current != null) say();
            }));
        });
    }

    @PluginMethod
    public void stop(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            finish(false);
            if (tts != null) tts.stop();
            call.resolve();
        });
    }

    private void say() {
        Locale id = Locale.forLanguageTag("id-ID");
        if (tts.isLanguageAvailable(id) >= TextToSpeech.LANG_AVAILABLE) tts.setLanguage(id);
        tts.setSpeechRate(current.getFloat("rate", 1f));
        int r = tts.speak(current.getString("text", ""), TextToSpeech.QUEUE_FLUSH, null, String.valueOf(++seq));
        if (r != TextToSpeech.SUCCESS) fail("Gagal membacakan teks");
    }

    private void end(String id, boolean ok) {
        getActivity().runOnUiThread(() -> {
            if (!id.equals(String.valueOf(seq))) return;
            if (ok) finish(true);
            else fail("Gagal membacakan teks");
        });
    }

    private void finish(boolean done) {
        if (current == null) return;
        com.getcapacitor.JSObject o = new com.getcapacitor.JSObject();
        o.put("done", done);
        current.resolve(o);
        current = null;
    }

    private void fail(String msg) {
        if (current == null) return;
        current.reject(msg);
        current = null;
    }

    @Override
    protected void handleOnDestroy() {
        if (tts != null) tts.shutdown();
        tts = null;
        ready = false;
    }
}
