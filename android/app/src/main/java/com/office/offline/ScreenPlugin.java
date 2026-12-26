package com.office.offline;

import android.app.Activity;
import android.content.pm.ActivityInfo;
import android.content.res.Configuration;
import android.graphics.Color;
import android.graphics.drawable.Drawable;
import android.os.Build;
import android.view.View;
import android.view.Window;
import android.view.WindowManager;

import androidx.core.view.WindowCompat;
import androidx.core.view.WindowInsetsCompat;
import androidx.core.view.WindowInsetsControllerCompat;

import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

/** Layar penuh & rotasi layar untuk slide show. */
@CapacitorPlugin(name = "Screen")
public class ScreenPlugin extends Plugin {
    private boolean active = false;
    private Drawable oldBackground;

    @PluginMethod
    public void enter(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            Window w = getActivity().getWindow();
            View parent = (View) getBridge().getWebView().getParent();
            if (!active) oldBackground = parent.getBackground();
            active = true;
            parent.setBackgroundColor(Color.BLACK); // area poni tetap hitam
            cutout(true);
            w.addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
            hideBars();
            call.resolve();
        });
    }

    /** Ganti landscape <-> potrait, tanpa bergantung pada auto-rotate HP. */
    @PluginMethod
    public void rotate(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            Activity a = getActivity();
            boolean land = a.getResources().getConfiguration().orientation == Configuration.ORIENTATION_LANDSCAPE;
            a.setRequestedOrientation(land
                    ? ActivityInfo.SCREEN_ORIENTATION_SENSOR_PORTRAIT
                    : ActivityInfo.SCREEN_ORIENTATION_SENSOR_LANDSCAPE);
            call.resolve();
        });
    }

    @PluginMethod
    public void exit(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            if (active) {
                active = false;
                Window w = getActivity().getWindow();
                ((View) getBridge().getWebView().getParent()).setBackground(oldBackground);
                cutout(false);
                w.clearFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
                controller().show(WindowInsetsCompat.Type.systemBars());
                getActivity().setRequestedOrientation(ActivityInfo.SCREEN_ORIENTATION_UNSPECIFIED);
            }
            call.resolve();
        });
    }

    /** Dipanggil lagi saat jendela mendapat fokus, karena bar bisa muncul kembali. */
    void reapply() {
        if (active) hideBars();
    }

    private WindowInsetsControllerCompat controller() {
        Window w = getActivity().getWindow();
        return WindowCompat.getInsetsController(w, w.getDecorView());
    }

    private void hideBars() {
        WindowInsetsControllerCompat c = controller();
        c.setSystemBarsBehavior(WindowInsetsControllerCompat.BEHAVIOR_SHOW_TRANSIENT_BARS_BY_SWIPE);
        c.hide(WindowInsetsCompat.Type.systemBars());
    }

    private void cutout(boolean full) {
        if (Build.VERSION.SDK_INT < Build.VERSION_CODES.P) return;
        Window w = getActivity().getWindow();
        WindowManager.LayoutParams p = w.getAttributes();
        p.layoutInDisplayCutoutMode = full
                ? WindowManager.LayoutParams.LAYOUT_IN_DISPLAY_CUTOUT_MODE_SHORT_EDGES
                : WindowManager.LayoutParams.LAYOUT_IN_DISPLAY_CUTOUT_MODE_DEFAULT;
        w.setAttributes(p);
    }
}
