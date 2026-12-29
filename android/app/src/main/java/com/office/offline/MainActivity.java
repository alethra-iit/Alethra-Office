package com.office.offline;

import android.os.Bundle;
import android.view.View;
import android.webkit.WebView;

import androidx.core.splashscreen.SplashScreen;

import com.getcapacitor.BridgeActivity;
import com.getcapacitor.WebViewListener;

public class MainActivity extends BridgeActivity {
    private volatile boolean ready = false;

    @Override
    public void onCreate(Bundle savedInstanceState) {
        // Tahan splash sampai beranda selesai dimuat dan posisinya stabil
        SplashScreen splash = SplashScreen.installSplashScreen(this);
        splash.setKeepOnScreenCondition(() -> !ready);
        bridgeBuilder.addWebViewListener(new WebViewListener() {
            @Override
            public void onPageLoaded(WebView view) {
                view.postDelayed(() -> ready = true, 250);
            }
        });
        registerPlugin(FileSaverPlugin.class);
        registerPlugin(FilesPlugin.class);
        registerPlugin(TtsPlugin.class);
        registerPlugin(SttPlugin.class);
        registerPlugin(UpdaterPlugin.class);
        registerPlugin(ScreenPlugin.class);
        registerPlugin(ClipPlugin.class);
        registerPlugin(OcrPlugin.class);
        registerPlugin(ScanPlugin.class);
        registerPlugin(AlethraCameraPlugin.class);
        super.onCreate(savedInstanceState);
        // Matikan efek melar bawaan WebView di ujung geseran
        getBridge().getWebView().setOverScrollMode(View.OVER_SCROLL_NEVER);
        // Ukuran huruf sistem / batas huruf minimum membuat lapisan teks PDF meleset
        getBridge().getWebView().getSettings().setTextZoom(100);
        getBridge().getWebView().getSettings().setMinimumFontSize(1);
        getBridge().getWebView().getSettings().setMinimumLogicalFontSize(1);
        getBridge().getWebView().setBackgroundColor(getColor(R.color.app_bg));
        // Cadangan: splash tidak boleh tertahan bila halaman gagal dimuat
        getWindow().getDecorView().postDelayed(() -> ready = true, 3000);
    }

    @Override
    public void onWindowFocusChanged(boolean hasFocus) {
        super.onWindowFocusChanged(hasFocus);
        if (!hasFocus || getBridge() == null) return;
        com.getcapacitor.PluginHandle h = getBridge().getPlugin("Screen");
        if (h != null) ((ScreenPlugin) h.getInstance()).reapply();
    }
}
