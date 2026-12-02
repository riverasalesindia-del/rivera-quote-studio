package com.rivera.quotestudio;

import android.app.Activity;
import android.app.AlertDialog;
import android.content.ClipData;
import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Intent;
import android.database.Cursor;
import android.graphics.Color;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.view.View;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;

import androidx.core.content.FileProvider;
import androidx.webkit.WebViewAssetLoader;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;
import java.util.concurrent.TimeUnit;

import android.os.Handler;
import android.os.Looper;

/**
 * Rivera Quote Studio — Android shell.
 * Serves the web app on a secure origin, and adds native tools:
 * file + camera picking, saving exports to Downloads/Rivera with Open / Share,
 * and receiving files shared from WhatsApp, Gmail or the file manager straight into Smart Scan.
 * Always the newest app (like the Windows app): pages come from the live website and are kept
 * in a cache for offline use; the copy bundled in the APK is the last fallback. The page origin
 * stays the same, so data saved on the phone is not touched.
 */
public class MainActivity extends Activity {
    private static final String HOST = "appassets.androidplatform.net";
    private static final String START = "https://" + HOST + "/assets/www/" + BuildConfig.START_PAGE;
    private static final int REQ_FILES = 1001;
    private static final long MAX_SHARE_BYTES = 30L * 1024 * 1024;

    /* live website the app updates itself from */
    private static final String LIVE = "https://riverasalesindia-del.github.io/rivera-quote-studio/";
    private static final String WWW = "/assets/www/";
    private static final long CHECK_EVERY_MS = 10L * 60 * 1000;
    private static final String RELOAD_JS = "(function(){if(window.__rq182)return;window.__rq182=1;"
            + "try{window.toast&&toast('New version of Rivera ERP - opening it…')}catch(e){}"
            + "var ok=function(){return !document.querySelector('#dr26')&&!document.querySelector('input:focus,textarea:focus,select:focus')&&!document.querySelector('.modal.open,dialog[open]')};"
            + "var t=function(){if(ok())location.reload();else setTimeout(t,15000)};t()})()";

    private WebView web;
    private WebViewAssetLoader loader;
    private ValueCallback<Uri[]> fileCallback;
    private Uri cameraUri;
    private boolean pageReady = false;
    private String pendingSharedJson = null;

    private final ExecutorService pool = Executors.newFixedThreadPool(3);
    private final Map<String, Object> locks = new ConcurrentHashMap<>();
    private final Map<String, Integer> servedHash = new ConcurrentHashMap<>();
    private final Handler ui = new Handler(Looper.getMainLooper());
    private volatile String mainRel = null;
    private long lastCheck = 0;
    private final Runnable checker = new Runnable() {
        @Override
        public void run() {
            checkForUpdate();
            ui.postDelayed(this, CHECK_EVERY_MS);
        }
    };

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        loader = new WebViewAssetLoader.Builder()
                .addPathHandler("/assets/", new WebViewAssetLoader.AssetsPathHandler(this))
                .build();

        web = new WebView(this);
        web.setBackgroundColor(Color.parseColor("#EEF1F0"));
        web.setOverScrollMode(View.OVER_SCROLL_NEVER);
        setContentView(web);

        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(true);
        s.setLoadWithOverviewMode(true);
        s.setUseWideViewPort(true);
        s.setMixedContentMode(WebSettings.MIXED_CONTENT_NEVER_ALLOW);
        s.setCacheMode(WebSettings.LOAD_DEFAULT);
        s.setUserAgentString(s.getUserAgentString() + " RiveraQuoteStudio/" + versionName());

        web.addJavascriptInterface(new Bridge(), "RiveraAndroid");

        web.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
                Uri u = request.getUrl();
                try {
                    String p = u.getPath();
                    if (HOST.equals(u.getHost()) && "GET".equalsIgnoreCase(request.getMethod()) && p != null && p.startsWith(WWW)) {
                        WebResourceResponse live = liveFile(p.substring(WWW.length()), request.isForMainFrame());
                        if (live != null) return live;
                    }
                } catch (Exception ignored) {
                }
                return loader.shouldInterceptRequest(u);
            }

            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                Uri u = request.getUrl();
                if (HOST.equals(u.getHost())) return false;
                try {
                    startActivity(new Intent(Intent.ACTION_VIEW, u));
                } catch (Exception e) {
                    toast("No app can open this link");
                }
                return true;
            }

            @Override
            public void onPageFinished(WebView view, String url) {
                pageReady = true;
                if (pendingSharedJson != null) {
                    deliverShared(pendingSharedJson);
                    pendingSharedJson = null;
                }
            }
        });

        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (fileCallback != null) fileCallback.onReceiveValue(null);
                fileCallback = callback;
                return openChooser(params);
            }
        });

        if (savedInstanceState != null) web.restoreState(savedInstanceState);
        else web.loadUrl(START);

        handleIntent(getIntent());
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        handleIntent(intent);
    }

    @Override
    protected void onSaveInstanceState(Bundle outState) {
        super.onSaveInstanceState(outState);
        web.saveState(outState);
    }

    @Override
    public void onBackPressed() {
        if (web.canGoBack()) web.goBack();
        else super.onBackPressed();
    }

    @Override
    protected void onResume() {
        super.onResume();
        ui.removeCallbacks(checker);
        long since = System.currentTimeMillis() - lastCheck;
        ui.postDelayed(checker, lastCheck == 0 ? 20000 : Math.max(1000, CHECK_EVERY_MS - since));
    }

    @Override
    protected void onPause() {
        ui.removeCallbacks(checker);
        super.onPause();
    }

    @Override
    protected void onDestroy() {
        ui.removeCallbacks(checker);
        pool.shutdownNow();
        super.onDestroy();
    }

    /* ---------- always the newest app: live website → saved copy → bundled copy ---------- */
    private static String mimeOf(String rel) {
        String r = rel.toLowerCase(Locale.ROOT);
        if (r.endsWith(".html")) return "text/html";
        if (r.endsWith(".js")) return "text/javascript";
        if (r.endsWith(".css")) return "text/css";
        if (r.endsWith(".json")) return "application/json";
        if (r.endsWith(".webmanifest")) return "application/manifest+json";
        if (r.endsWith(".png")) return "image/png";
        if (r.endsWith(".svg")) return "image/svg+xml";
        if (r.endsWith(".ico")) return "image/x-icon";
        if (r.endsWith(".txt")) return "text/plain";
        return null;
    }

    private File cacheFile(String rel) {
        File d = new File(getFilesDir(), "webcache");
        if (!d.exists()) d.mkdirs();
        return new File(d, rel.replaceAll("[^A-Za-z0-9._-]+", "_"));
    }

    private static byte[] readStream(InputStream in) throws Exception {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        byte[] buf = new byte[64 * 1024];
        int n;
        while ((n = in.read(buf)) > 0) out.write(buf, 0, n);
        return out.toByteArray();
    }

    private static byte[] readFile(File f) {
        try (InputStream in = new FileInputStream(f)) {
            return readStream(in);
        } catch (Exception e) {
            return null;
        }
    }

    private static void writeFile(File f, byte[] b) throws Exception {
        try (FileOutputStream os = new FileOutputStream(f)) {
            os.write(b);
        }
    }

    /** Downloads one file from the live website into the saved copy. True when the saved copy is up to date. */
    private boolean download(String rel) {
        synchronized (locks.computeIfAbsent(rel, k -> new Object())) {
            HttpURLConnection c = null;
            try {
                boolean html = rel.endsWith(".html");
                File f = cacheFile(rel), tag = new File(f.getPath() + ".etag");
                c = (HttpURLConnection) new URL(LIVE + rel + (html ? "?v=" + System.currentTimeMillis() : "")).openConnection();
                c.setConnectTimeout(8000);
                c.setReadTimeout(15000);
                c.setUseCaches(false);
                c.setRequestProperty("Cache-Control", "no-cache");
                if (f.exists() && tag.exists()) {
                    byte[] t = readFile(tag);
                    if (t != null && t.length > 0) c.setRequestProperty("If-None-Match", new String(t, "UTF-8"));
                }
                int code = c.getResponseCode();
                if (code == 304 && f.exists()) return true;
                if (code != 200) return false;
                byte[] b;
                try (InputStream in = c.getInputStream()) {
                    b = readStream(in);
                }
                if (html) {
                    String head = new String(b, 0, Math.min(b.length, 4096), "UTF-8").toLowerCase(Locale.ROOT);
                    if (b.length < 200 || !(head.contains("<!doctype html") || head.contains("<html"))) return false;
                } else if (b.length == 0) return false;
                File tmp = new File(f.getPath() + ".tmp");
                writeFile(tmp, b);
                if (!tmp.renameTo(f)) {
                    f.delete();
                    if (!tmp.renameTo(f)) return false;
                }
                String et = c.getHeaderField("ETag");
                if (et != null) writeFile(tag, et.getBytes("UTF-8"));
                else tag.delete();
                return true;
            } catch (Exception e) {
                return false;
            } finally {
                if (c != null) c.disconnect();
            }
        }
    }

    /**
     * Pages: the live copy when the network answers in time (3 s when a saved copy exists, 10 s on the very first open),
     * otherwise the saved copy at once while the download finishes in the background for next time.
     * Other files: the saved copy at once, refreshed in the background.
     * Returns null to fall back to the copy bundled in the APK.
     */
    private WebResourceResponse liveFile(final String rel, boolean mainFrame) {
        String mime = mimeOf(rel);
        if (mime == null || rel.isEmpty() || rel.equals("sw.js") || rel.contains("..")) return null;
        File f = cacheFile(rel);
        boolean have = f.exists();
        boolean html = mime.equals("text/html");
        if (html || !have) {
            Future<Boolean> job = pool.submit(() -> download(rel));
            try {
                job.get(html ? (have ? 3000 : 10000) : 8000, TimeUnit.MILLISECONDS);
            } catch (Exception ignored) {
                /* slow network: keep downloading in the background, use what we have now */
            }
        } else {
            pool.submit(() -> download(rel));
        }
        byte[] b = f.exists() ? readFile(f) : null;
        if (html && mainFrame) {
            mainRel = rel;
            servedHash.put(rel, b == null ? 0 : Arrays.hashCode(b));
        }
        if (b == null) return null;
        String enc = mime.startsWith("text/") || mime.contains("json") || mime.contains("svg") ? "utf-8" : null;
        WebResourceResponse r = new WebResourceResponse(mime, enc, new ByteArrayInputStream(b));
        Map<String, String> h = new HashMap<>();
        h.put("Cache-Control", "no-cache");
        r.setResponseHeaders(h);
        return r;
    }

    /** Every 10 minutes while the app is open (and when it comes back to the front): new version → reload when nothing is open. */
    private void checkForUpdate() {
        lastCheck = System.currentTimeMillis();
        final String rel = mainRel;
        if (rel == null) return;
        try {
            pool.submit(() -> {
                if (!download(rel)) return;
                byte[] b = readFile(cacheFile(rel));
                Integer served = servedHash.get(rel);
                if (b == null || served == null || served == Arrays.hashCode(b)) return;
                ui.post(() -> {
                    if (web != null) web.evaluateJavascript(RELOAD_JS, null);
                });
            });
        } catch (Exception ignored) {
        }
    }

    /* ---------- picking files and taking photos ---------- */
    private boolean openChooser(WebChromeClient.FileChooserParams params) {
        Intent camera = null;
        try {
            File dir = new File(getCacheDir(), "camera");
            if (!dir.exists()) dir.mkdirs();
            File photo = new File(dir, "quotation_" + System.currentTimeMillis() + ".jpg");
            cameraUri = FileProvider.getUriForFile(this, getPackageName() + ".files", photo);
            camera = new Intent(MediaStore.ACTION_IMAGE_CAPTURE);
            camera.putExtra(MediaStore.EXTRA_OUTPUT, cameraUri);
            camera.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_READ_URI_PERMISSION);
        } catch (Exception e) {
            cameraUri = null;
        }
        try {
            if (params != null && params.isCaptureEnabled() && camera != null) {
                startActivityForResult(camera, REQ_FILES);
                return true;
            }
            Intent pick = new Intent(Intent.ACTION_GET_CONTENT);
            pick.addCategory(Intent.CATEGORY_OPENABLE);
            pick.setType("*/*");
            boolean multiple = params != null && params.getMode() == WebChromeClient.FileChooserParams.MODE_OPEN_MULTIPLE;
            pick.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, multiple);
            String[] accept = params != null ? params.getAcceptTypes() : null;
            if (accept != null && accept.length == 1 && accept[0] != null && accept[0].startsWith("image/")) pick.setType("image/*");
            Intent chooser = Intent.createChooser(pick, "Choose quotation files");
            if (camera != null) chooser.putExtra(Intent.EXTRA_INITIAL_INTENTS, new Intent[]{camera});
            startActivityForResult(chooser, REQ_FILES);
            return true;
        } catch (Exception e) {
            if (fileCallback != null) fileCallback.onReceiveValue(null);
            fileCallback = null;
            toast("Can't open the file picker");
            return false;
        }
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode != REQ_FILES || fileCallback == null) return;
        Uri[] result = null;
        if (resultCode == RESULT_OK) {
            List<Uri> uris = new ArrayList<>();
            if (data != null && data.getClipData() != null) {
                ClipData c = data.getClipData();
                for (int i = 0; i < c.getItemCount(); i++) uris.add(c.getItemAt(i).getUri());
            } else if (data != null && data.getData() != null) {
                uris.add(data.getData());
            } else if (cameraUri != null) {
                uris.add(cameraUri);
            }
            if (!uris.isEmpty()) result = uris.toArray(new Uri[0]);
        }
        fileCallback.onReceiveValue(result);
        fileCallback = null;
    }

    /* ---------- files shared into the app ---------- */
    private void handleIntent(Intent intent) {
        if (intent == null) return;
        String action = intent.getAction();
        List<Uri> uris = new ArrayList<>();
        try {
            if (Intent.ACTION_SEND.equals(action)) {
                Uri u = intent.getParcelableExtra(Intent.EXTRA_STREAM);
                if (u != null) uris.add(u);
                else {
                    String text = intent.getStringExtra(Intent.EXTRA_TEXT);
                    if (text != null && !text.trim().isEmpty()) {
                        JSONArray arr = new JSONArray();
                        JSONObject o = new JSONObject();
                        o.put("name", "shared-text.txt");
                        o.put("type", "text/plain");
                        o.put("b64", Base64.encodeToString(text.getBytes("UTF-8"), Base64.NO_WRAP));
                        arr.put(o);
                        queueShared(arr.toString());
                        return;
                    }
                }
            } else if (Intent.ACTION_SEND_MULTIPLE.equals(action)) {
                ArrayList<Uri> list = intent.getParcelableArrayListExtra(Intent.EXTRA_STREAM);
                if (list != null) uris.addAll(list);
            } else if (Intent.ACTION_VIEW.equals(action) && intent.getData() != null && "content".equals(intent.getData().getScheme())) {
                uris.add(intent.getData());
            }
            if (uris.isEmpty()) return;
            JSONArray arr = new JSONArray();
            for (Uri u : uris) {
                byte[] bytes = readAll(u);
                if (bytes == null) continue;
                JSONObject o = new JSONObject();
                o.put("name", displayName(u));
                String type = getContentResolver().getType(u);
                o.put("type", type == null ? "" : type);
                o.put("b64", Base64.encodeToString(bytes, Base64.NO_WRAP));
                arr.put(o);
            }
            if (arr.length() > 0) queueShared(arr.toString());
            intent.setAction(null);
        } catch (Exception e) {
            toast("Couldn't open the shared file");
        }
    }

    private void queueShared(String json) {
        if (pageReady) deliverShared(json);
        else pendingSharedJson = json;
    }

    private void deliverShared(String json) {
        web.evaluateJavascript("window.riveraReceiveFiles && window.riveraReceiveFiles(" + json + ")", null);
    }

    private byte[] readAll(Uri u) {
        try (InputStream in = getContentResolver().openInputStream(u)) {
            if (in == null) return null;
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            byte[] buf = new byte[64 * 1024];
            int n;
            long total = 0;
            while ((n = in.read(buf)) > 0) {
                total += n;
                if (total > MAX_SHARE_BYTES) {
                    toast("File is larger than 30 MB");
                    return null;
                }
                out.write(buf, 0, n);
            }
            return out.toByteArray();
        } catch (Exception e) {
            return null;
        }
    }

    private String displayName(Uri u) {
        String name = null;
        try (Cursor c = getContentResolver().query(u, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) name = c.getString(0);
        } catch (Exception ignored) {
        }
        if (name == null) name = u.getLastPathSegment();
        return name == null ? "shared-file" : name;
    }

    /* ---------- saving exports ---------- */
    private Uri saveToDownloads(String name, String mime, byte[] bytes) throws Exception {
        if (Build.VERSION.SDK_INT >= 29) {
            ContentResolver cr = getContentResolver();
            ContentValues v = new ContentValues();
            v.put(MediaStore.MediaColumns.DISPLAY_NAME, name);
            v.put(MediaStore.MediaColumns.MIME_TYPE, mime);
            v.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/Rivera");
            Uri uri = cr.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
            if (uri == null) throw new Exception("insert failed");
            try (OutputStream os = cr.openOutputStream(uri)) {
                if (os == null) throw new Exception("open failed");
                os.write(bytes);
            }
            return uri;
        } else {
            File dir = new File(getExternalFilesDir(null), "Download");
            if (!dir.exists()) dir.mkdirs();
            File f = new File(dir, name);
            try (FileOutputStream os = new FileOutputStream(f)) {
                os.write(bytes);
            }
            return FileProvider.getUriForFile(this, getPackageName() + ".files", f);
        }
    }

    private void afterSave(final String name, final String mime, final Uri uri) {
        String where = Build.VERSION.SDK_INT >= 29 ? "Downloads › Rivera" : "the app's Download folder";
        new AlertDialog.Builder(this)
                .setTitle("Saved")
                .setMessage(name + "\nis in " + where + ".")
                .setPositiveButton("Open", (d, w) -> {
                    try {
                        Intent i = new Intent(Intent.ACTION_VIEW);
                        i.setDataAndType(uri, mime);
                        i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                        startActivity(i);
                    } catch (Exception e) {
                        toast("No app installed to open this file type");
                    }
                })
                .setNeutralButton("Share", (d, w) -> {
                    Intent i = new Intent(Intent.ACTION_SEND);
                    i.setType(mime);
                    i.putExtra(Intent.EXTRA_STREAM, uri);
                    i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    startActivity(Intent.createChooser(i, "Share " + name));
                })
                .setNegativeButton("Done", null)
                .show();
    }

    private void launchShare(Intent i, String target, String title) {
        if ("whatsapp".equals(target)) {
            for (String pkg : new String[]{"com.whatsapp", "com.whatsapp.w4b"}) {
                try {
                    Intent w = new Intent(i);
                    w.setPackage(pkg);
                    startActivity(w);
                    return;
                } catch (Exception ignored) {
                }
            }
        }
        if ("email".equals(target)) {
            i.putExtra(Intent.EXTRA_EMAIL, new String[]{});
        }
        try {
            startActivity(Intent.createChooser(i, title));
        } catch (Exception e) {
            toast("No app available to share");
        }
    }

    private String versionName() {
        try {
            return getPackageManager().getPackageInfo(getPackageName(), 0).versionName;
        } catch (Exception e) {
            return "1.0";
        }
    }

    private void toast(final String msg) {
        runOnUiThread(() -> Toast.makeText(MainActivity.this, msg, Toast.LENGTH_LONG).show());
    }

    /** Called from the web app as window.RiveraAndroid.* */
    private class Bridge {
        @JavascriptInterface
        public void saveFile(final String name, final String mime, final String b64) {
            try {
                byte[] bytes = Base64.decode(b64, Base64.DEFAULT);
                final String safe = name.replaceAll("[\\\\/:*?\"<>|]", "_");
                final String mt = (mime == null || mime.isEmpty()) ? "application/octet-stream" : mime;
                final Uri uri = saveToDownloads(safe, mt, bytes);
                runOnUiThread(() -> afterSave(safe, mt, uri));
            } catch (Exception e) {
                toast("Couldn't save " + name);
            }
        }

        @JavascriptInterface
        public void shareFile(final String name, final String mime, final String b64, final String text, final String target) {
            try {
                byte[] bytes = Base64.decode(b64, Base64.DEFAULT);
                File dir = new File(getCacheDir(), "share");
                if (!dir.exists()) dir.mkdirs();
                final String safe = name.replaceAll("[\\\\/:*?\"<>|]", "_");
                File f = new File(dir, safe);
                try (FileOutputStream os = new FileOutputStream(f)) {
                    os.write(bytes);
                }
                final Uri uri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".files", f);
                final String mt = (mime == null || mime.isEmpty()) ? "application/octet-stream" : mime;
                runOnUiThread(() -> {
                    Intent i = new Intent(Intent.ACTION_SEND);
                    i.setType(mt);
                    i.putExtra(Intent.EXTRA_STREAM, uri);
                    if (text != null && !text.isEmpty()) i.putExtra(Intent.EXTRA_TEXT, text);
                    i.putExtra(Intent.EXTRA_SUBJECT, safe);
                    i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    launchShare(i, target, "Share " + safe);
                });
            } catch (Exception e) {
                toast("Couldn't share " + name);
            }
        }

        @JavascriptInterface
        public void shareText(final String text, final String target) {
            runOnUiThread(() -> {
                Intent i = new Intent(Intent.ACTION_SEND);
                i.setType("text/plain");
                i.putExtra(Intent.EXTRA_TEXT, text);
                launchShare(i, target, "Send message");
            });
        }

        @JavascriptInterface
        public String appVersion() {
            return versionName();
        }
    }
}
