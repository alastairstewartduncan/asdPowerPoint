package uk.co.asd.powerpoint;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.ContentResolver;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.pm.ActivityInfo;
import android.database.Cursor;
import android.net.Uri;
import android.os.Bundle;
import android.os.CancellationSignal;
import android.os.Handler;
import android.os.Looper;
import android.os.ParcelFileDescriptor;
import android.print.PageRange;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintDocumentInfo;
import android.print.PrintJob;
import android.print.PrintManager;
import android.provider.DocumentsContract;
import android.provider.OpenableColumns;
import android.security.keystore.KeyGenParameterSpec;
import android.security.keystore.KeyProperties;
import android.util.Base64;
import android.view.Window;
import android.view.WindowManager;

import androidx.activity.OnBackPressedCallback;
import androidx.activity.result.ActivityResult;
import androidx.core.content.FileProvider;
import androidx.core.view.WindowCompat;
import androidx.core.view.WindowInsetsCompat;
import androidx.core.view.WindowInsetsControllerCompat;

import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.ActivityCallback;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.InputStreamReader;
import java.io.OutputStream;
import java.io.Reader;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.security.KeyStore;
import java.util.Iterator;
import java.util.List;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

import javax.crypto.Cipher;
import javax.crypto.KeyGenerator;
import javax.crypto.SecretKey;
import javax.crypto.spec.GCMParameterSpec;

/**
 * The phone side of the app's window.api: files through the Android document picker,
 * printing, sharing, the clipboard, full-screen slide shows, encrypted storage for API
 * keys, streaming HTTP for the AI services (which don't allow calls from web pages),
 * opening links and the back button.
 */
@CapacitorPlugin(name = "AsdNative")
public class AsdNativePlugin extends Plugin {

    private final ExecutorService pool = Executors.newCachedThreadPool();
    private final Map<String, HttpURLConnection> requests = new ConcurrentHashMap<>();
    private final Handler main = new Handler(Looper.getMainLooper());
    private String pendingUri;

    @Override
    public void load() {
        Intent intent = getActivity().getIntent();
        if (intent != null) pendingUri = viewUri(intent);
        getActivity().getOnBackPressedDispatcher().addCallback(getActivity(), new OnBackPressedCallback(true) {
            @Override
            public void handleOnBackPressed() {
                notifyListeners("backButton", new JSObject());
            }
        });
    }

    @Override
    protected void handleOnNewIntent(Intent intent) {
        super.handleOnNewIntent(intent);
        String uri = viewUri(intent);
        if (uri != null) {
            JSObject o = new JSObject();
            o.put("uri", uri);
            notifyListeners("openUri", o);
        }
    }

    private String viewUri(Intent intent) {
        Uri data = null;
        if (Intent.ACTION_VIEW.equals(intent.getAction()) || Intent.ACTION_EDIT.equals(intent.getAction())) {
            data = intent.getData();
        } else if (Intent.ACTION_SEND.equals(intent.getAction())) {
            data = intent.getParcelableExtra(Intent.EXTRA_STREAM);
        }
        return data == null ? null : data.toString();
    }

    /** A document the app was opened with (from Files, Gmail, Drive…), once. */
    @PluginMethod
    public void takeLaunchUri(PluginCall call) {
        JSObject o = new JSObject();
        o.put("uri", pendingUri);
        pendingUri = null;
        call.resolve(o);
    }

    // ---------- documents ----------

    @PluginMethod
    public void openDocument(PluginCall call) {
        Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        intent.addCategory(Intent.CATEGORY_OPENABLE);
        intent.setType("*/*");
        JSArray types = call.getArray("mimeTypes");
        if (types != null && types.length() > 0) {
            try {
                List<String> list = types.toList();
                intent.putExtra(Intent.EXTRA_MIME_TYPES, list.toArray(new String[0]));
            } catch (Exception ignored) {
                // fall back to every file type
            }
        }
        startActivityForResult(call, intent, "onOpened");
    }

    @ActivityCallback
    private void onOpened(PluginCall call, ActivityResult result) {
        if (call == null) return;
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null || result.getData().getData() == null) {
            call.resolve(new JSObject());
            return;
        }
        Uri uri = result.getData().getData();
        keepPermission(uri);
        pool.execute(() -> {
            try {
                call.resolve(readUri(uri));
            } catch (Exception e) {
                call.reject("Couldn't read the file: " + e.getMessage());
            }
        });
    }

    @PluginMethod
    public void readDocument(PluginCall call) {
        String uri = call.getString("uri");
        if (uri == null) {
            call.reject("No file");
            return;
        }
        pool.execute(() -> {
            try {
                call.resolve(readUri(Uri.parse(uri)));
            } catch (Exception e) {
                call.reject("Couldn't read the file: " + e.getMessage());
            }
        });
    }

    /**
     * Asks where to save and returns the new, empty file. The page then calls writeDocument.
     * The file's contents must not be passed here: Android keeps this call's options while the
     * picker is open, and the app would crash if they were bigger than about 1 MB.
     */
    @PluginMethod
    public void createDocument(PluginCall call) {
        Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        intent.addCategory(Intent.CATEGORY_OPENABLE);
        intent.setType(call.getString("mimeType", "application/octet-stream"));
        intent.putExtra(Intent.EXTRA_TITLE, call.getString("name", "Presentation"));
        startActivityForResult(call, intent, "onCreated");
    }

    @ActivityCallback
    private void onCreated(PluginCall call, ActivityResult result) {
        if (call == null) return;
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null || result.getData().getData() == null) {
            call.resolve(new JSObject());
            return;
        }
        Uri uri = result.getData().getData();
        keepPermission(uri);
        pool.execute(() -> {
            JSObject o = new JSObject();
            o.put("uri", uri.toString());
            o.put("name", displayName(uri));
            call.resolve(o);
        });
    }

    /** Asks for a folder, for saving several pictures at once. */
    @PluginMethod
    public void pickFolder(PluginCall call) {
        startActivityForResult(call, new Intent(Intent.ACTION_OPEN_DOCUMENT_TREE), "onFolder");
    }

    @ActivityCallback
    private void onFolder(PluginCall call, ActivityResult result) {
        if (call == null) return;
        JSObject o = new JSObject();
        if (result.getResultCode() == Activity.RESULT_OK && result.getData() != null && result.getData().getData() != null) {
            o.put("uri", result.getData().getData().toString());
        }
        call.resolve(o);
    }

    @PluginMethod
    public void writeInFolder(PluginCall call) {
        String folder = call.getString("folder");
        String name = call.getString("name", "Slide");
        String mime = call.getString("mimeType", "application/octet-stream");
        String data = call.getString("data", "");
        if (folder == null) {
            call.reject("No folder");
            return;
        }
        pool.execute(() -> {
            try {
                Uri tree = Uri.parse(folder);
                Uri parent = DocumentsContract.buildDocumentUriUsingTree(tree, DocumentsContract.getTreeDocumentId(tree));
                Uri file = DocumentsContract.createDocument(getContext().getContentResolver(), parent, mime, name);
                if (file == null) throw new IOException("can't write in this folder");
                writeUri(file, data);
                JSObject o = new JSObject();
                o.put("uri", file.toString());
                call.resolve(o);
            } catch (Exception e) {
                call.reject("Couldn't save the file: " + e.getMessage());
            }
        });
    }

    @PluginMethod
    public void writeDocument(PluginCall call) {
        String uri = call.getString("uri");
        String data = call.getString("data", "");
        if (uri == null) {
            call.reject("No file");
            return;
        }
        pool.execute(() -> {
            try {
                Uri u = Uri.parse(uri);
                writeUri(u, data);
                JSObject o = new JSObject();
                o.put("uri", uri);
                o.put("name", displayName(u));
                call.resolve(o);
            } catch (Exception e) {
                call.reject("Couldn't save the file: " + e.getMessage());
            }
        });
    }

    private void keepPermission(Uri uri) {
        try {
            int flags = Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION;
            getContext().getContentResolver().takePersistableUriPermission(uri, flags);
        } catch (Exception e) {
            try {
                getContext().getContentResolver().takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION);
            } catch (Exception ignored) {
                // Some providers don't offer lasting access; the file still works this session.
            }
        }
    }

    private JSObject readUri(Uri uri) throws IOException {
        ContentResolver cr = getContext().getContentResolver();
        try (InputStream in = cr.openInputStream(uri)) {
            if (in == null) throw new IOException("empty");
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            byte[] buf = new byte[65536];
            int n;
            while ((n = in.read(buf)) > 0) out.write(buf, 0, n);
            JSObject o = new JSObject();
            o.put("uri", uri.toString());
            o.put("name", displayName(uri));
            o.put("mimeType", cr.getType(uri));
            o.put("data", Base64.encodeToString(out.toByteArray(), Base64.NO_WRAP));
            return o;
        }
    }

    private void writeUri(Uri uri, String base64) throws IOException {
        byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
        OutputStream out;
        try {
            out = getContext().getContentResolver().openOutputStream(uri, "wt");
        } catch (Exception e) {
            out = getContext().getContentResolver().openOutputStream(uri, "w");
        }
        if (out == null) throw new IOException("can't write here");
        try (OutputStream o = out) {
            o.write(bytes);
        }
    }

    private String displayName(Uri uri) {
        if ("content".equals(uri.getScheme())) {
            try (Cursor c = getContext().getContentResolver().query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
                if (c != null && c.moveToFirst()) {
                    String name = c.getString(0);
                    if (name != null) return name;
                }
            } catch (Exception ignored) {
                // use the path below
            }
        }
        String last = uri.getLastPathSegment();
        return last == null ? "Presentation" : last.substring(last.lastIndexOf('/') + 1);
    }

    // ---------- sharing ----------

    @PluginMethod
    public void share(PluginCall call) {
        String name = call.getString("name", "Presentation").replaceAll("[\\\\/:*?\"<>|]", "_");
        String mime = call.getString("mimeType", "application/octet-stream");
        String data = call.getString("data", "");
        pool.execute(() -> {
            try {
                File dir = new File(getContext().getCacheDir(), "shared");
                dir.mkdirs();
                File[] old = dir.listFiles();
                if (old != null) for (File f : old) f.delete();
                File file = new File(dir, name);
                try (FileOutputStream out = new FileOutputStream(file)) {
                    out.write(Base64.decode(data, Base64.DEFAULT));
                }
                Context ctx = getContext();
                Uri uri = FileProvider.getUriForFile(ctx, ctx.getPackageName() + ".fileprovider", file);
                Intent send = new Intent(Intent.ACTION_SEND);
                send.setType(mime);
                send.putExtra(Intent.EXTRA_STREAM, uri);
                send.putExtra(Intent.EXTRA_SUBJECT, name);
                send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                Intent chooser = Intent.createChooser(send, "Share " + name);
                main.post(() -> {
                    getActivity().startActivity(chooser);
                    call.resolve();
                });
            } catch (Exception e) {
                call.reject("Couldn't share: " + e.getMessage());
            }
        });
    }

    @PluginMethod
    public void openExternal(PluginCall call) {
        String url = call.getString("url", "");
        if (!url.startsWith("https://") && !url.startsWith("http://")) {
            call.reject("Only web links can be opened");
            return;
        }
        try {
            getActivity().startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(url)));
            call.resolve();
        } catch (ActivityNotFoundException e) {
            call.reject("No browser found");
        }
    }

    /** Sends the app to the background, like the Home button. */
    @PluginMethod
    public void minimize(PluginCall call) {
        getActivity().moveTaskToBack(true);
        call.resolve();
    }

    // ---------- clipboard ----------

    /** Text or a picture copied in any app. (A web page isn't allowed to read the clipboard itself.) */
    @PluginMethod
    public void readClipboard(PluginCall call) {
        ClipboardManager cm = (ClipboardManager) getContext().getSystemService(Context.CLIPBOARD_SERVICE);
        ClipData clip = cm == null ? null : cm.getPrimaryClip();
        if (clip == null || clip.getItemCount() == 0) {
            call.resolve(new JSObject());
            return;
        }
        ClipData.Item item = clip.getItemAt(0);
        pool.execute(() -> {
            JSObject o = new JSObject();
            Uri uri = item.getUri();
            String type = uri == null ? null : getContext().getContentResolver().getType(uri);
            if (type != null && type.startsWith("image/")) {
                try {
                    o = readUri(uri);
                } catch (Exception ignored) {
                    // the app that owned the picture has taken it away
                }
            } else {
                CharSequence text = item.coerceToText(getContext());
                if (text != null) o.put("text", text.toString());
            }
            call.resolve(o);
        });
    }

    // ---------- slide shows ----------

    /** Hides the status and navigation bars; a slide show also turns sideways and keeps the screen on. */
    @PluginMethod
    public void setFullscreen(PluginCall call) {
        boolean on = Boolean.TRUE.equals(call.getBoolean("on", false));
        boolean show = Boolean.TRUE.equals(call.getBoolean("show", false));
        main.post(() -> {
            Activity a = getActivity();
            Window w = a.getWindow();
            WindowInsetsControllerCompat bars = WindowCompat.getInsetsController(w, w.getDecorView());
            if (on) {
                bars.setSystemBarsBehavior(WindowInsetsControllerCompat.BEHAVIOR_SHOW_TRANSIENT_BARS_BY_SWIPE);
                bars.hide(WindowInsetsCompat.Type.systemBars());
            } else {
                bars.show(WindowInsetsCompat.Type.systemBars());
            }
            if (on && show) {
                w.addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
                a.setRequestedOrientation(ActivityInfo.SCREEN_ORIENTATION_SENSOR_LANDSCAPE);
            } else {
                w.clearFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
                a.setRequestedOrientation(ActivityInfo.SCREEN_ORIENTATION_UNSPECIFIED);
            }
            call.resolve();
        });
    }

    // ---------- encrypted storage ----------

    private static final String SECRET_KEY = "asd-secrets";

    private SecretKey secretKey() throws Exception {
        KeyStore ks = KeyStore.getInstance("AndroidKeyStore");
        ks.load(null);
        if (ks.getKey(SECRET_KEY, null) instanceof SecretKey) return (SecretKey) ks.getKey(SECRET_KEY, null);
        KeyGenerator gen = KeyGenerator.getInstance(KeyProperties.KEY_ALGORITHM_AES, "AndroidKeyStore");
        gen.init(new KeyGenParameterSpec.Builder(SECRET_KEY, KeyProperties.PURPOSE_ENCRYPT | KeyProperties.PURPOSE_DECRYPT)
                .setBlockModes(KeyProperties.BLOCK_MODE_GCM)
                .setEncryptionPaddings(KeyProperties.ENCRYPTION_PADDING_NONE)
                .build());
        return gen.generateKey();
    }

    private SharedPreferences secrets() {
        return getContext().getSharedPreferences("secrets", Context.MODE_PRIVATE);
    }

    /** Encrypts text with a key held in the phone's keystore, and keeps it in the app's private storage. */
    @PluginMethod
    public void saveSecret(PluginCall call) {
        String name = call.getString("name", "");
        String value = call.getString("value", "");
        pool.execute(() -> {
            try {
                Cipher c = Cipher.getInstance("AES/GCM/NoPadding");
                c.init(Cipher.ENCRYPT_MODE, secretKey());
                String iv = Base64.encodeToString(c.getIV(), Base64.NO_WRAP);
                String data = Base64.encodeToString(c.doFinal(value.getBytes(StandardCharsets.UTF_8)), Base64.NO_WRAP);
                secrets().edit().putString(name, iv + ":" + data).apply();
                call.resolve();
            } catch (Exception e) {
                call.reject("Couldn't store this securely: " + e.getMessage());
            }
        });
    }

    @PluginMethod
    public void loadSecret(PluginCall call) {
        String name = call.getString("name", "");
        pool.execute(() -> {
            JSObject o = new JSObject();
            String saved = secrets().getString(name, null);
            if (saved != null) {
                try {
                    String[] parts = saved.split(":", 2);
                    Cipher c = Cipher.getInstance("AES/GCM/NoPadding");
                    c.init(Cipher.DECRYPT_MODE, secretKey(), new GCMParameterSpec(128, Base64.decode(parts[0], Base64.NO_WRAP)));
                    o.put("value", new String(c.doFinal(Base64.decode(parts[1], Base64.NO_WRAP)), StandardCharsets.UTF_8));
                } catch (Exception ignored) {
                    // The keystore was reset (for example a new phone), so the keys need typing again.
                }
            }
            call.resolve(o);
        });
    }

    // ---------- printing ----------

    /** Opens Android's print screen for a PDF. */
    @PluginMethod
    public void printPdf(PluginCall call) {
        String name = call.getString("name", "Presentation");
        boolean landscape = Boolean.TRUE.equals(call.getBoolean("landscape", false));
        int pages = call.getInt("pages", PrintDocumentInfo.PAGE_COUNT_UNKNOWN);
        byte[] pdf = Base64.decode(call.getString("data", ""), Base64.DEFAULT);
        main.post(() -> {
            try {
                PrintManager pm = (PrintManager) getActivity().getSystemService(Context.PRINT_SERVICE);
                final PrintJob[] job = {null};
                PrintDocumentAdapter adapter = new PrintDocumentAdapter() {
                    @Override
                    public void onLayout(PrintAttributes oldA, PrintAttributes newA, CancellationSignal cancel, LayoutResultCallback cb, Bundle extras) {
                        if (cancel.isCanceled()) {
                            cb.onLayoutCancelled();
                            return;
                        }
                        cb.onLayoutFinished(new PrintDocumentInfo.Builder(name + ".pdf")
                                .setContentType(PrintDocumentInfo.CONTENT_TYPE_DOCUMENT)
                                .setPageCount(pages)
                                .build(), false);
                    }

                    @Override
                    public void onWrite(PageRange[] ranges, ParcelFileDescriptor dest, CancellationSignal cancel, WriteResultCallback cb) {
                        pool.execute(() -> {
                            try (OutputStream out = new FileOutputStream(dest.getFileDescriptor())) {
                                out.write(pdf);
                                main.post(() -> cb.onWriteFinished(new PageRange[]{PageRange.ALL_PAGES}));
                            } catch (IOException e) {
                                main.post(() -> cb.onWriteFailed(e.getMessage()));
                            }
                        });
                    }

                    @Override
                    public void onFinish() {
                        JSObject o = new JSObject();
                        o.put("cancelled", job[0] != null && job[0].isCancelled());
                        call.resolve(o);
                    }
                };
                PrintAttributes.MediaSize a4 = PrintAttributes.MediaSize.ISO_A4;
                job[0] = pm.print(name, adapter, new PrintAttributes.Builder()
                        .setMediaSize(landscape ? a4.asLandscape() : a4.asPortrait())
                        .build());
            } catch (Exception e) {
                call.reject("Couldn't print: " + e.getMessage());
            }
        });
    }

    // ---------- streaming HTTP ----------

    /**
     * Starts a request and resolves with the status and headers. The body follows as
     * "httpChunk" events and ends with an "httpEnd" event, each carrying the id.
     */
    @PluginMethod
    public void httpStart(PluginCall call) {
        String id = call.getString("id");
        String url = call.getString("url");
        String method = call.getString("method", "GET");
        String body = call.getString("body");
        JSObject headers = call.getObject("headers", new JSObject());
        int timeout = call.getInt("timeout", 0);
        if (id == null || url == null || !(url.startsWith("https://") || url.startsWith("http://"))) {
            call.reject("Bad request");
            return;
        }
        pool.execute(() -> {
            HttpURLConnection conn = null;
            boolean answered = false;
            try {
                conn = (HttpURLConnection) new URL(url).openConnection();
                requests.put(id, conn);
                conn.setRequestMethod(method);
                conn.setConnectTimeout(timeout > 0 ? timeout : 20000);
                conn.setReadTimeout(timeout > 0 ? timeout : 300000);
                conn.setInstanceFollowRedirects(true);
                Iterator<String> keys = headers.keys();
                while (keys.hasNext()) {
                    String k = keys.next();
                    conn.setRequestProperty(k, headers.getString(k));
                }
                if (body != null && !"GET".equals(method) && !"HEAD".equals(method)) {
                    conn.setDoOutput(true);
                    byte[] bytes = body.getBytes(StandardCharsets.UTF_8);
                    conn.setFixedLengthStreamingMode(bytes.length);
                    try (OutputStream out = conn.getOutputStream()) {
                        out.write(bytes);
                    }
                }
                int status = conn.getResponseCode();
                JSObject res = new JSObject();
                res.put("status", status);
                JSObject h = new JSObject();
                for (Map.Entry<String, List<String>> e : conn.getHeaderFields().entrySet()) {
                    if (e.getKey() != null && e.getValue() != null && !e.getValue().isEmpty()) {
                        h.put(e.getKey().toLowerCase(), String.join(", ", e.getValue()));
                    }
                }
                res.put("headers", h);
                answered = true;
                call.resolve(res);

                InputStream in = status >= 400 ? conn.getErrorStream() : conn.getInputStream();
                if (in != null) {
                    try (Reader reader = new InputStreamReader(in, StandardCharsets.UTF_8)) {
                        char[] buf = new char[8192];
                        int n;
                        while ((n = reader.read(buf)) > 0) {
                            JSObject chunk = new JSObject();
                            chunk.put("id", id);
                            chunk.put("data", new String(buf, 0, n));
                            notifyListeners("httpChunk", chunk);
                        }
                    }
                }
                JSObject end = new JSObject();
                end.put("id", id);
                notifyListeners("httpEnd", end);
            } catch (Exception e) {
                String msg = e.getMessage() == null ? e.getClass().getSimpleName() : e.getMessage();
                if (!answered) call.reject(msg);
                JSObject end = new JSObject();
                end.put("id", id);
                end.put("error", msg);
                notifyListeners("httpEnd", end);
            } finally {
                requests.remove(id);
                if (conn != null) conn.disconnect();
            }
        });
    }

    @PluginMethod
    public void httpCancel(PluginCall call) {
        String id = call.getString("id");
        HttpURLConnection conn = id == null ? null : requests.remove(id);
        if (conn != null) pool.execute(conn::disconnect);
        call.resolve();
    }
}
