package com.office.offline;

import android.Manifest;
import android.content.Intent;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.speech.RecognitionListener;
import android.speech.RecognizerIntent;
import android.speech.SpeechRecognizer;

import com.getcapacitor.JSObject;
import com.getcapacitor.PermissionState;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import com.getcapacitor.annotation.Permission;
import com.getcapacitor.annotation.PermissionCallback;

import java.util.ArrayList;

/**
 * Speech to text bawaan Android (WebView tidak menyediakan SpeechRecognition).
 * Terus mendengarkan sampai stop() dipanggil. Hasil dikirim lewat event "stt".
 */
@CapacitorPlugin(name = "Stt", permissions = {
        @Permission(alias = "mic", strings = { Manifest.permission.RECORD_AUDIO })
})
public class SttPlugin extends Plugin {
    /* berhenti sendiri setelah sekian putaran tanpa suara, agar mic tidak menyala terus */
    private static final int MAX_SILENT = 5;

    private final Handler main = new Handler(Looper.getMainLooper());
    private SpeechRecognizer rec;
    private boolean active = false;
    private int silent = 0;
    private int gen = 0;
    private int retries = 0;
    private boolean heard = false; // sudah ada teks terkirim di sesi ini
    private static final int MAX_RETRIES = 3;

    @PluginMethod
    public void start(PluginCall call) {
        if (getPermissionState("mic") != PermissionState.GRANTED) {
            requestPermissionForAlias("mic", call, "micResult");
            return;
        }
        begin(call);
    }

    @PermissionCallback
    private void micResult(PluginCall call) {
        if (getPermissionState("mic") == PermissionState.GRANTED) begin(call);
        else call.reject("Izin mikrofon ditolak. Aktifkan di Pengaturan aplikasi.");
    }

    @PluginMethod
    public void stop(PluginCall call) {
        main.post(() -> {
            release();
            call.resolve();
        });
    }

    private void begin(PluginCall call) {
        main.post(() -> {
            if (!SpeechRecognizer.isRecognitionAvailable(getContext())) {
                call.reject("Pengenalan suara tidak tersedia di HP ini");
                return;
            }
            release();
            active = true;
            silent = 0;
            retries = 0;
            heard = false;
            listen();
            call.resolve();
        });
    }

    /* selalu dipanggil di main thread */
    private void listen() {
        final int my = ++gen; // abaikan callback dari putaran lama
        // dipakai ulang antar putaran: buat-hancurkan beruntun bisa memutus layanan (kode 11)
        if (rec == null) rec = SpeechRecognizer.createSpeechRecognizer(getContext());
        rec.setRecognitionListener(new RecognitionListener() {
            @Override public void onReadyForSpeech(Bundle params) {}
            @Override public void onBeginningOfSpeech() {}
            @Override public void onRmsChanged(float rmsdB) {}
            @Override public void onBufferReceived(byte[] buffer) {}
            @Override public void onEndOfSpeech() {}
            @Override public void onEvent(int type, Bundle params) {}

            @Override
            public void onPartialResults(Bundle results) {
                if (my == gen) send(results);
            }

            @Override
            public void onResults(Bundle results) {
                if (my != gen) return;
                retries = 0;
                if (send(results)) silent = 0;
                else silent++;
                again();
            }

            @Override
            public void onError(int error) {
                if (my != gen) return;
                if (error == SpeechRecognizer.ERROR_NO_MATCH || error == SpeechRecognizer.ERROR_SPEECH_TIMEOUT) {
                    retries = 0;
                    silent++;
                    again();
                    return;
                }
                // gangguan sementara (5 = client, 8 = sibuk, 11 = layanan terputus): sambung ulang
                boolean temporary = error == SpeechRecognizer.ERROR_CLIENT
                        || error == SpeechRecognizer.ERROR_RECOGNIZER_BUSY
                        || error == 11; // ERROR_SERVER_DISCONNECTED
                if (temporary && retries < MAX_RETRIES) {
                    retries++;
                    reconnect();
                    return;
                }
                // teks sudah tertulis: matikan mic saja, tanpa popup
                if (temporary && heard) {
                    finish(null);
                    return;
                }
                String msg = "Pengenalan suara gagal (kode " + error + ")";
                if (error == SpeechRecognizer.ERROR_NETWORK || error == SpeechRecognizer.ERROR_NETWORK_TIMEOUT) {
                    msg = "Perlu internet, atau unduh bahasa Indonesia offline di pengaturan suara HP";
                } else if (error == SpeechRecognizer.ERROR_INSUFFICIENT_PERMISSIONS) {
                    msg = "Izin mikrofon belum diberikan";
                } else if (temporary) {
                    msg = "Layanan suara HP terputus. Coba lagi, atau perbarui aplikasi Google";
                } else if (error == 12 || error == 13) { // bahasa tidak didukung / belum tersedia
                    msg = "Bahasa Indonesia belum tersedia di layanan suara HP";
                }
                finish(msg);
            }
        });
        Intent i = new Intent(RecognizerIntent.ACTION_RECOGNIZE_SPEECH);
        i.putExtra(RecognizerIntent.EXTRA_LANGUAGE_MODEL, RecognizerIntent.LANGUAGE_MODEL_FREE_FORM);
        i.putExtra(RecognizerIntent.EXTRA_LANGUAGE, "id-ID");
        i.putExtra(RecognizerIntent.EXTRA_PARTIAL_RESULTS, true);
        i.putExtra(RecognizerIntent.EXTRA_CALLING_PACKAGE, getContext().getPackageName());
        rec.startListening(i);
    }

    private boolean send(Bundle results) {
        ArrayList<String> list = results.getStringArrayList(SpeechRecognizer.RESULTS_RECOGNITION);
        if (list == null || list.isEmpty() || list.get(0).trim().isEmpty()) return false;
        JSObject o = new JSObject();
        o.put("type", "text");
        o.put("text", list.get(0).trim());
        notifyListeners("stt", o);
        heard = true;
        return true;
    }

    private void again() {
        if (silent >= MAX_SILENT) {
            finish(null);
            return;
        }
        final int my = gen;
        main.postDelayed(() -> {
            if (active && my == gen) listen();
        }, 250);
    }

    /* buang pengenal yang rusak, lalu buat yang baru setelah jeda */
    private void reconnect() {
        if (rec != null) {
            rec.destroy();
            rec = null;
        }
        final int my = ++gen;
        main.postDelayed(() -> {
            if (active && my == gen) listen();
        }, 700);
    }

    private void finish(String error) {
        release();
        JSObject o = new JSObject();
        o.put("type", "end");
        if (error != null) o.put("error", error);
        notifyListeners("stt", o);
    }

    private void release() {
        active = false;
        gen++;
        if (rec != null) {
            rec.destroy();
            rec = null;
        }
    }

    @Override
    protected void handleOnPause() {
        if (active) finish(null);
    }

    @Override
    protected void handleOnDestroy() {
        release();
    }
}
