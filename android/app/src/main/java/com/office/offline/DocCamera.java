package com.office.offline;

import android.annotation.SuppressLint;
import android.content.Context;
import android.graphics.ImageFormat;
import android.graphics.SurfaceTexture;
import android.hardware.camera2.CameraAccessException;
import android.hardware.camera2.CameraCaptureSession;
import android.hardware.camera2.CameraCharacteristics;
import android.hardware.camera2.CameraDevice;
import android.hardware.camera2.CameraManager;
import android.hardware.camera2.CameraMetadata;
import android.hardware.camera2.CaptureFailure;
import android.hardware.camera2.CaptureRequest;
import android.hardware.camera2.CaptureResult;
import android.hardware.camera2.TotalCaptureResult;
import android.hardware.camera2.params.StreamConfigurationMap;
import android.media.Image;
import android.media.ImageReader;
import android.os.Handler;
import android.os.HandlerThread;
import android.util.Size;
import android.view.Surface;

import java.nio.ByteBuffer;
import java.util.Arrays;

/**
 * Kamera belakang lewat Camera2 (tanpa CameraX): pratinjau, bingkai analisis YUV, dan foto JPEG
 * resolusi tinggi. Satu objek untuk satu kali buka; setelah close() buat objek baru.
 */
final class DocCamera {
    /** Semua dipanggil dari utas kamera / analisis, bukan utas UI. */
    interface Listener {
        void onReady(boolean hasFlash);
        void onFrame(DocDetector.Img frame);
        void onPhoto(byte[] jpeg);
        void onError(String message);
    }

    private final CameraManager manager;
    private final Listener listener;
    private final HandlerThread camThread = new HandlerThread("doc-camera");
    private final HandlerThread anaThread = new HandlerThread("doc-analyze");
    private final Handler cam, ana;

    private String id;
    private Size previewSize, frameSize, photoSize;
    private int sensorOrientation = 90;
    private boolean hasFlash, hasAutoFocus, continuousFocus;

    private CameraDevice device;
    private CameraCaptureSession session;
    private CaptureRequest.Builder preview;
    private Surface previewSurface;
    private ImageReader frames, photos;
    private volatile boolean closed, analyzing;
    private boolean torch, waitingFocus, shooting;

    DocCamera(Context context, Listener listener) throws CameraAccessException {
        this.listener = listener;
        manager = (CameraManager) context.getSystemService(Context.CAMERA_SERVICE);
        choose();
        camThread.start();
        anaThread.start();
        cam = new Handler(camThread.getLooper());
        ana = new Handler(anaThread.getLooper());
    }

    Size previewSize() { return previewSize; }

    int sensorOrientation() { return sensorOrientation; }

    private void choose() throws CameraAccessException {
        String[] ids = manager.getCameraIdList();
        if (ids.length == 0) throw new CameraAccessException(CameraAccessException.CAMERA_ERROR, "Tidak ada kamera");
        id = ids[0];
        for (String c : ids) {
            Integer facing = manager.getCameraCharacteristics(c).get(CameraCharacteristics.LENS_FACING);
            if (facing != null && facing == CameraMetadata.LENS_FACING_BACK) {
                id = c;
                break;
            }
        }
        CameraCharacteristics ch = manager.getCameraCharacteristics(id);
        StreamConfigurationMap map = ch.get(CameraCharacteristics.SCALER_STREAM_CONFIGURATION_MAP);
        if (map == null) throw new CameraAccessException(CameraAccessException.CAMERA_ERROR, "Kamera tidak didukung");
        photoSize = pick(map.getOutputSizes(ImageFormat.JPEG), 4f / 3, 13_000_000);
        float aspect = photoSize.getWidth() / (float) photoSize.getHeight();
        /* rasio sama untuk ketiganya, agar koordinat sudut berlaku di pratinjau maupun foto */
        previewSize = pick(map.getOutputSizes(SurfaceTexture.class), aspect, 1440 * 1080);
        frameSize = pick(map.getOutputSizes(ImageFormat.YUV_420_888), aspect, 800 * 600);

        Integer o = ch.get(CameraCharacteristics.SENSOR_ORIENTATION);
        if (o != null) sensorOrientation = o;
        hasFlash = Boolean.TRUE.equals(ch.get(CameraCharacteristics.FLASH_INFO_AVAILABLE));
        int[] modes = ch.get(CameraCharacteristics.CONTROL_AF_AVAILABLE_MODES);
        if (modes != null)
            for (int m : modes) {
                if (m == CameraMetadata.CONTROL_AF_MODE_AUTO) hasAutoFocus = true;
                if (m == CameraMetadata.CONTROL_AF_MODE_CONTINUOUS_PICTURE) continuousFocus = true;
            }
    }

    /** Ukuran terbesar dengan rasio yang diminta dan luas <= maxArea. */
    private static Size pick(Size[] sizes, float aspect, int maxArea) {
        Size best = null, smallest = sizes[0];
        double bestScore = -1e18;
        for (Size s : sizes) {
            long area = (long) s.getWidth() * s.getHeight();
            if (area < (long) smallest.getWidth() * smallest.getHeight()) smallest = s;
            if (area > maxArea || Math.max(s.getWidth(), s.getHeight()) > 4096) continue; /* batas tekstur layar */
            double off = Math.abs(s.getWidth() / (double) s.getHeight() - aspect);
            double score = (off < .02 ? 1e12 : -off * 1e9) + area;
            if (score > bestScore) {
                bestScore = score;
                best = s;
            }
        }
        return best != null ? best : smallest;
    }

    @SuppressLint("MissingPermission") /* izin diperiksa pemanggil */
    void open(SurfaceTexture texture) {
        texture.setDefaultBufferSize(previewSize.getWidth(), previewSize.getHeight());
        previewSurface = new Surface(texture);
        frames = ImageReader.newInstance(frameSize.getWidth(), frameSize.getHeight(), ImageFormat.YUV_420_888, 2);
        photos = ImageReader.newInstance(photoSize.getWidth(), photoSize.getHeight(), ImageFormat.JPEG, 1);
        frames.setOnImageAvailableListener(this::onFrameAvailable, cam);
        photos.setOnImageAvailableListener(this::onPhotoAvailable, cam);
        try {
            manager.openCamera(id, new CameraDevice.StateCallback() {
                @Override
                public void onOpened(CameraDevice d) {
                    if (closed) {
                        d.close();
                        return;
                    }
                    device = d;
                    startSession();
                }

                @Override
                public void onDisconnected(CameraDevice d) {
                    d.close();
                    fail("Kamera terputus");
                }

                @Override
                public void onError(CameraDevice d, int error) {
                    d.close();
                    fail("Kamera tidak bisa dibuka (kode " + error + ")");
                }
            }, cam);
        } catch (CameraAccessException | SecurityException | IllegalArgumentException e) {
            fail("Kamera tidak bisa dibuka: " + e.getMessage());
        }
    }

    private void fail(String message) {
        if (!closed) listener.onError(message);
    }

    private void startSession() {
        try {
            device.createCaptureSession(Arrays.asList(previewSurface, frames.getSurface(), photos.getSurface()),
                    new CameraCaptureSession.StateCallback() {
                        @Override
                        public void onConfigured(CameraCaptureSession s) {
                            if (closed) return;
                            session = s;
                            try {
                                preview = device.createCaptureRequest(CameraDevice.TEMPLATE_PREVIEW);
                                preview.addTarget(previewSurface);
                                preview.addTarget(frames.getSurface());
                                settings(preview);
                                repeat();
                                listener.onReady(hasFlash);
                            } catch (CameraAccessException | IllegalStateException e) {
                                fail("Pratinjau kamera gagal: " + e.getMessage());
                            }
                        }

                        @Override
                        public void onConfigureFailed(CameraCaptureSession s) {
                            fail("Kamera tidak mendukung mode pindai");
                        }
                    }, cam);
        } catch (CameraAccessException | IllegalStateException | IllegalArgumentException e) {
            fail("Kamera gagal disiapkan: " + e.getMessage());
        }
    }

    private void settings(CaptureRequest.Builder b) {
        b.set(CaptureRequest.CONTROL_MODE, CameraMetadata.CONTROL_MODE_AUTO);
        if (continuousFocus)
            b.set(CaptureRequest.CONTROL_AF_MODE, CameraMetadata.CONTROL_AF_MODE_CONTINUOUS_PICTURE);
        else if (hasAutoFocus)
            b.set(CaptureRequest.CONTROL_AF_MODE, CameraMetadata.CONTROL_AF_MODE_AUTO);
        b.set(CaptureRequest.CONTROL_AE_MODE, CameraMetadata.CONTROL_AE_MODE_ON);
        b.set(CaptureRequest.FLASH_MODE, torch ? CameraMetadata.FLASH_MODE_TORCH : CameraMetadata.FLASH_MODE_OFF);
    }

    private final CameraCaptureSession.CaptureCallback watch = new CameraCaptureSession.CaptureCallback() {
        @Override
        public void onCaptureCompleted(CameraCaptureSession s, CaptureRequest request, TotalCaptureResult result) {
            if (!waitingFocus) return;
            Integer af = result.get(CaptureResult.CONTROL_AF_STATE);
            if (af == null || af == CameraMetadata.CONTROL_AF_STATE_FOCUSED_LOCKED
                    || af == CameraMetadata.CONTROL_AF_STATE_NOT_FOCUSED_LOCKED) still();
        }
    };

    private void repeat() throws CameraAccessException {
        session.setRepeatingRequest(preview.build(), watch, cam);
    }

    private void trigger(int value) throws CameraAccessException {
        preview.set(CaptureRequest.CONTROL_AF_TRIGGER, value);
        session.capture(preview.build(), watch, cam);
        preview.set(CaptureRequest.CONTROL_AF_TRIGGER, CameraMetadata.CONTROL_AF_TRIGGER_IDLE);
    }

    void setTorch(boolean on) {
        cam.post(() -> {
            torch = on;
            if (closed || session == null) return;
            try {
                settings(preview);
                repeat();
            } catch (CameraAccessException | IllegalStateException e) {
                fail("Lampu tidak tersedia");
            }
        });
    }

    private final Runnable focusTimeout = this::still;

    /** Fokus dikunci dulu (maks. 1,5 detik), lalu foto. */
    void takePhoto() {
        cam.post(() -> {
            if (closed || session == null || shooting) return;
            shooting = true;
            if (!hasAutoFocus && !continuousFocus) {
                waitingFocus = true;
                still();
                return;
            }
            try {
                waitingFocus = true;
                trigger(CameraMetadata.CONTROL_AF_TRIGGER_START);
                cam.postDelayed(focusTimeout, 1500);
            } catch (CameraAccessException | IllegalStateException e) {
                still();
            }
        });
    }

    private void still() {
        if (!waitingFocus || closed) return;
        waitingFocus = false;
        cam.removeCallbacks(focusTimeout);
        try {
            CaptureRequest.Builder b = device.createCaptureRequest(CameraDevice.TEMPLATE_STILL_CAPTURE);
            b.addTarget(photos.getSurface());
            settings(b);
            b.set(CaptureRequest.JPEG_QUALITY, (byte) 95);
            b.set(CaptureRequest.JPEG_ORIENTATION, 0); /* diputar sendiri, sama seperti bingkai analisis */
            session.capture(b.build(), new CameraCaptureSession.CaptureCallback() {
                @Override
                public void onCaptureFailed(CameraCaptureSession s, CaptureRequest r, CaptureFailure f) {
                    unlock();
                    fail("Gagal mengambil foto, coba lagi");
                }
            }, cam);
        } catch (CameraAccessException | IllegalStateException e) {
            unlock();
            fail("Gagal mengambil foto: " + e.getMessage());
        }
    }

    private void unlock() {
        shooting = false;
        if (closed || session == null || (!hasAutoFocus && !continuousFocus)) return;
        try {
            trigger(CameraMetadata.CONTROL_AF_TRIGGER_CANCEL);
        } catch (CameraAccessException | IllegalStateException ignored) {
        }
    }

    private void onPhotoAvailable(ImageReader reader) {
        if (closed) return;
        try (Image image = reader.acquireNextImage()) {
            if (image == null) return;
            ByteBuffer b = image.getPlanes()[0].getBuffer();
            byte[] data = new byte[b.remaining()];
            b.get(data);
            unlock();
            listener.onPhoto(data);
        } catch (IllegalStateException | OutOfMemoryError e) {
            unlock();
            fail("Foto gagal dibaca: " + e.getMessage());
        }
    }

    private void onFrameAvailable(ImageReader reader) {
        if (closed) return;
        DocDetector.Img frame;
        try (Image image = reader.acquireLatestImage()) {
            if (image == null || analyzing || shooting) return;
            frame = toImg(image);
        } catch (IllegalStateException e) {
            return;
        }
        analyzing = true;
        ana.post(() -> {
            try {
                if (!closed) listener.onFrame(frame);
            } finally {
                analyzing = false;
            }
        });
    }

    private static DocDetector.Img toImg(Image image) {
        int f = Math.max(1, Math.round(Math.max(image.getWidth(), image.getHeight()) / 640f));
        int w = image.getWidth() / f, h = image.getHeight() / f;
        DocDetector.Img m = new DocDetector.Img(w, h, true);
        Image.Plane[] p = image.getPlanes();
        ByteBuffer y = p[0].getBuffer(), u = p[1].getBuffer(), v = p[2].getBuffer();
        int ys = p[0].getRowStride(), yp = p[0].getPixelStride();
        int us = p[1].getRowStride(), up = p[1].getPixelStride();
        int vs = p[2].getRowStride(), vp = p[2].getPixelStride();
        for (int j = 0; j < h; j++)
            for (int i = 0; i < w; i++) {
                int k = j * w + i, x = i * f, row = j * f;
                m.y[k] = y.get(row * ys + x * yp) & 255;
                m.u[k] = (u.get((row / 2) * us + (x / 2) * up) & 255) - 128;
                m.v[k] = (v.get((row / 2) * vs + (x / 2) * vp) & 255) - 128;
            }
        return m;
    }

    void close() {
        if (closed) return;
        closed = true;
        cam.post(() -> {
            cam.removeCallbacks(focusTimeout);
            try {
                if (session != null) session.close();
                if (device != null) device.close();
            } catch (IllegalStateException ignored) {
            }
            if (frames != null) frames.close();
            if (photos != null) photos.close();
            if (previewSurface != null) previewSurface.release();
            camThread.quitSafely();
        });
        anaThread.quitSafely();
    }
}
