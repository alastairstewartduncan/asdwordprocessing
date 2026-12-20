package uk.co.asd.wordprocessing;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ContentResolver;
import android.content.Context;
import android.content.Intent;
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
import android.provider.OpenableColumns;
import android.util.Base64;
import android.webkit.WebView;

import androidx.activity.OnBackPressedCallback;
import androidx.activity.result.ActivityResult;
import androidx.core.content.FileProvider;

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
import java.util.Iterator;
import java.util.List;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

/**
 * The phone side of the app's window.api: files through the Android document picker,
 * printing (which includes Save as PDF), sharing, streaming HTTP for the AI services
 * (which don't allow calls from web pages), opening links and the back button.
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
        keepPermission(uri, true);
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

    @PluginMethod
    public void createDocument(PluginCall call) {
        Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        intent.addCategory(Intent.CATEGORY_OPENABLE);
        intent.setType(call.getString("mimeType", "application/octet-stream"));
        intent.putExtra(Intent.EXTRA_TITLE, call.getString("name", "Document"));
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
        keepPermission(uri, false);
        String data = call.getString("data", "");
        pool.execute(() -> {
            try {
                writeUri(uri, data);
                JSObject o = new JSObject();
                o.put("uri", uri.toString());
                o.put("name", displayName(uri));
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

    private void keepPermission(Uri uri, boolean alsoWrite) {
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
        return last == null ? "Document" : last.substring(last.lastIndexOf('/') + 1);
    }

    // ---------- sharing ----------

    @PluginMethod
    public void share(PluginCall call) {
        String name = call.getString("name", "Document").replaceAll("[\\\\/:*?\"<>|]", "_");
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

    // ---------- printing ----------

    @PluginMethod
    public void print(PluginCall call) {
        String name = call.getString("name", "Document");
        String size = call.getString("size", "A4");
        boolean landscape = "landscape".equals(call.getString("orientation", "portrait"));
        main.post(() -> {
            try {
                WebView web = getBridge().getWebView();
                PrintManager pm = (PrintManager) getActivity().getSystemService(Context.PRINT_SERVICE);
                PrintDocumentAdapter inner = web.createPrintDocumentAdapter(name);
                final boolean[] done = {false};
                PrintDocumentAdapter adapter = new PrintDocumentAdapter() {
                    @Override
                    public void onStart() {
                        inner.onStart();
                    }

                    @Override
                    public void onLayout(PrintAttributes oldA, PrintAttributes newA, CancellationSignal cancel, LayoutResultCallback cb, Bundle extras) {
                        inner.onLayout(oldA, newA, cancel, cb, extras);
                    }

                    @Override
                    public void onWrite(PageRange[] pages, ParcelFileDescriptor dest, CancellationSignal cancel, WriteResultCallback cb) {
                        inner.onWrite(pages, dest, cancel, cb);
                    }

                    @Override
                    public void onFinish() {
                        inner.onFinish();
                        if (!done[0]) {
                            done[0] = true;
                            call.resolve();
                        }
                    }
                };
                PrintAttributes.MediaSize media;
                switch (size) {
                    case "Letter": media = PrintAttributes.MediaSize.NA_LETTER; break;
                    case "Legal": media = PrintAttributes.MediaSize.NA_LEGAL; break;
                    case "A5": media = PrintAttributes.MediaSize.ISO_A5; break;
                    default: media = PrintAttributes.MediaSize.ISO_A4;
                }
                PrintAttributes attrs = new PrintAttributes.Builder()
                        .setMediaSize(landscape ? media.asLandscape() : media.asPortrait())
                        .setMinMargins(PrintAttributes.Margins.NO_MARGINS)
                        .build();
                PrintJob job = pm.print(name, adapter, attrs);
                if (job == null) call.reject("Printing isn't available on this phone");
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
