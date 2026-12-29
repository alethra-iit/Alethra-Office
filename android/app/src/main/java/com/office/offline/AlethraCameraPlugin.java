package com.office.offline;

import android.Manifest;
import android.graphics.Color;
import android.view.View;
import android.view.ViewGroup;
import android.widget.FrameLayout;
import androidx.camera.core.*;
import androidx.camera.core.resolutionselector.AspectRatioStrategy;
import androidx.camera.core.resolutionselector.ResolutionSelector;
import androidx.camera.lifecycle.ProcessCameraProvider;
import androidx.camera.view.PreviewView;
import androidx.core.content.ContextCompat;
import com.getcapacitor.*;
import com.getcapacitor.annotation.*;
import com.google.common.util.concurrent.ListenableFuture;
import java.io.File;
import java.nio.ByteBuffer;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.atomic.AtomicReference;

/** Kamera pemindai Alethra memakai CameraX. Pratinjau berada di belakang WebView yang dibuat tembus pandang. */
@CapacitorPlugin(name = "AlethraCamera", permissions = { @Permission(alias = "camera", strings = { Manifest.permission.CAMERA }) })
public class AlethraCameraPlugin extends Plugin {
    private final ExecutorService worker = Executors.newSingleThreadExecutor();
    private final AtomicReference<PluginCall> wanted = new AtomicReference<>();
    private FrameLayout layer;
    private ProcessCameraProvider provider;
    private ImageCapture capture;
    private Camera camera;
    private int generation = 0;

    @PluginMethod
    public void start(PluginCall call) {
        if (getPermissionState("camera") != PermissionState.GRANTED) requestPermissionForAlias("camera", call, "permitted");
        else open(call);
    }

    @PermissionCallback
    private void permitted(PluginCall call) {
        if (getPermissionState("camera") == PermissionState.GRANTED) open(call);
        else call.reject("Izin kamera ditolak");
    }

    private void open(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            close();
            final int mine = generation;
            ListenableFuture<ProcessCameraProvider> future = ProcessCameraProvider.getInstance(getContext());
            future.addListener(() -> {
                if (mine != generation) { call.reject("Dibatalkan"); return; }
                try {
                    provider = future.get();
                    View web = getBridge().getWebView();
                    PreviewView view = new PreviewView(getContext());
                    view.setImplementationMode(PreviewView.ImplementationMode.COMPATIBLE);
                    view.setScaleType(PreviewView.ScaleType.FIT_CENTER);
                    FrameLayout.LayoutParams lp = new FrameLayout.LayoutParams(call.getInt("width", 1), call.getInt("height", 1));
                    lp.leftMargin = web.getLeft() + call.getInt("x", 0);
                    lp.topMargin = web.getTop() + call.getInt("y", 0);
                    layer = new FrameLayout(getContext());
                    layer.setBackgroundColor(Color.rgb(20, 20, 20));
                    layer.addView(view, lp);
                    ((ViewGroup) web.getParent()).addView(layer, 0, new ViewGroup.LayoutParams(-1, -1));
                    web.setBackgroundColor(Color.TRANSPARENT);

                    ResolutionSelector ratio = new ResolutionSelector.Builder()
                        .setAspectRatioStrategy(AspectRatioStrategy.RATIO_4_3_FALLBACK_AUTO_STRATEGY).build();
                    Preview preview = new Preview.Builder().setResolutionSelector(ratio).build();
                    preview.setSurfaceProvider(view.getSurfaceProvider());
                    capture = new ImageCapture.Builder().setResolutionSelector(ratio)
                        .setCaptureMode(ImageCapture.CAPTURE_MODE_MINIMIZE_LATENCY).build();
                    ImageAnalysis analysis = new ImageAnalysis.Builder().setResolutionSelector(ratio)
                        .setBackpressureStrategy(ImageAnalysis.STRATEGY_KEEP_ONLY_LATEST).build();
                    analysis.setAnalyzer(worker, this::analyze);
                    camera = provider.bindToLifecycle(getActivity(), CameraSelector.DEFAULT_BACK_CAMERA, preview, capture, analysis);
                    call.resolve(new JSObject().put("torch", camera.getCameraInfo().hasFlashUnit()));
                } catch (Exception e) {
                    close();
                    call.reject("CameraX gagal: " + e.getMessage());
                }
            }, ContextCompat.getMainExecutor(getContext()));
        });
    }

    /** Deteksi pada bingkai kecil (sisi panjang ±320) yang sudah diputar tegak; hanya saat diminta. */
    private void analyze(ImageProxy image) {
        PluginCall call = wanted.getAndSet(null);
        if (call != null) {
            try {
                int w = image.getWidth(), h = image.getHeight(), rot = image.getImageInfo().getRotationDegrees();
                ImageProxy.PlaneProxy plane = image.getPlanes()[0];
                ByteBuffer y = plane.getBuffer();
                int step = Math.max(1, Math.round(Math.max(w, h) / 320f));
                int sw = w / step, sh = h / step;
                int ow = rot % 180 == 0 ? sw : sh, oh = rot % 180 == 0 ? sh : sw;
                byte[] out = new byte[ow * oh];
                for (int j = 0; j < sh; j++) for (int i = 0; i < sw; i++) {
                    int x = i, r = j;
                    if (rot == 90) { x = sh - 1 - j; r = i; }
                    else if (rot == 180) { x = sw - 1 - i; r = sh - 1 - j; }
                    else if (rot == 270) { x = j; r = sw - 1 - i; }
                    out[r * ow + x] = y.get(j * step * plane.getRowStride() + i * step * plane.getPixelStride());
                }
                JSObject res = new JSObject().put("width", ow).put("height", oh);
                double[] q = EdgeDetect.find(out, ow, oh);
                if (q != null) {
                    JSArray pts = new JSArray();
                    for (double v : q) pts.put((int) Math.round(v));
                    res.put("quad", pts);
                }
                call.resolve(res);
            } catch (Exception e) {
                call.reject(e.getMessage());
            }
        }
        image.close();
    }

    @PluginMethod
    public void frame(PluginCall call) {
        PluginCall old = wanted.getAndSet(call);
        if (old != null) old.reject("Diganti");
    }

    @PluginMethod
    public void capture(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            if (capture == null) { call.reject("Kamera belum siap"); return; }
            File file = new File(getContext().getCacheDir(), "alethra-scan.jpg");
            capture.takePicture(new ImageCapture.OutputFileOptions.Builder(file).build(), ContextCompat.getMainExecutor(getContext()),
                new ImageCapture.OnImageSavedCallback() {
                    @Override public void onImageSaved(ImageCapture.OutputFileResults r) { call.resolve(new JSObject().put("path", file.getAbsolutePath())); }
                    @Override public void onError(ImageCaptureException e) { call.reject(e.getMessage()); }
                });
        });
    }

    @PluginMethod
    public void torch(PluginCall call) {
        getActivity().runOnUiThread(() -> {
            if (camera == null) { call.reject("Kamera belum siap"); return; }
            camera.getCameraControl().enableTorch(call.getBoolean("on", false));
            call.resolve();
        });
    }

    @PluginMethod
    public void stop(PluginCall call) {
        getActivity().runOnUiThread(() -> { close(); call.resolve(); });
    }

    private void close() {
        generation++;
        PluginCall pending = wanted.getAndSet(null);
        if (pending != null) pending.reject("Kamera ditutup");
        if (provider != null) provider.unbindAll();
        camera = null;
        capture = null;
        if (layer != null) {
            ((ViewGroup) layer.getParent()).removeView(layer);
            layer = null;
            getBridge().getWebView().setBackgroundColor(ContextCompat.getColor(getContext(), R.color.app_bg));
        }
    }
}
