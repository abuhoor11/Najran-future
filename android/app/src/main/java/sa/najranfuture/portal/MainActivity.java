package sa.najranfuture.portal;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ClipData;
import android.content.Intent;
import android.graphics.Bitmap;
import android.graphics.Color;
import android.net.ConnectivityManager;
import android.net.NetworkInfo;
import android.net.Uri;
import android.os.Bundle;
import android.provider.MediaStore;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.webkit.CookieManager;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Button;
import android.widget.FrameLayout;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.ProgressBar;
import android.widget.TextView;

import java.io.File;
import java.util.ArrayList;

/** تطبيق بوابة ثانوية مستقبل نجران: يعرض البوابة بملء الشاشة مع دعم رفع الملفات والكاميرا. */
public class MainActivity extends Activity {
    private static final int REQ_FILE = 41;
    private WebView web;
    private View splash, errorView;
    private ValueCallback<Uri[]> pending;
    private Uri photoUri;

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        FrameLayout root = new FrameLayout(this);
        root.setBackgroundColor(Color.WHITE);

        web = new WebView(this);
        root.addView(web, new FrameLayout.LayoutParams(-1, -1));

        // شاشة البداية: شعار المدرسة + مؤشر تحميل
        LinearLayout sp = new LinearLayout(this);
        sp.setOrientation(LinearLayout.VERTICAL);
        sp.setGravity(Gravity.CENTER);
        sp.setBackgroundColor(Color.WHITE);
        ImageView logo = new ImageView(this);
        logo.setImageResource(R.mipmap.ic_launcher);
        int s = (int) (112 * getResources().getDisplayMetrics().density);
        sp.addView(logo, new LinearLayout.LayoutParams(s, s));
        ProgressBar pb = new ProgressBar(this);
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(-2, -2);
        lp.topMargin = s / 4;
        sp.addView(pb, lp);
        splash = sp;
        root.addView(splash, new FrameLayout.LayoutParams(-1, -1));

        // شاشة انقطاع الاتصال
        LinearLayout er = new LinearLayout(this);
        er.setOrientation(LinearLayout.VERTICAL);
        er.setGravity(Gravity.CENTER);
        er.setBackgroundColor(Color.WHITE);
        er.setPadding(s / 2, 0, s / 2, 0);
        TextView t = new TextView(this);
        t.setText("تعذّر الاتصال بالإنترنت\nتأكد من الاتصال ثم أعد المحاولة");
        t.setTextSize(18);
        t.setGravity(Gravity.CENTER);
        t.setTextColor(Color.parseColor("#1d2b2a"));
        er.addView(t);
        Button retry = new Button(this);
        retry.setText("إعادة المحاولة");
        retry.setOnClickListener(v -> { errorView.setVisibility(View.GONE); splash.setVisibility(View.VISIBLE); web.reload(); });
        LinearLayout.LayoutParams rp = new LinearLayout.LayoutParams(-2, -2);
        rp.topMargin = s / 4;
        er.addView(retry, rp);
        errorView = er;
        errorView.setVisibility(View.GONE);
        root.addView(errorView, new FrameLayout.LayoutParams(-1, -1));

        setContentView(root);

        WebSettings ws = web.getSettings();
        ws.setJavaScriptEnabled(true);
        ws.setDomStorageEnabled(true);
        ws.setDatabaseEnabled(true);
        ws.setLoadWithOverviewMode(true);
        ws.setUseWideViewPort(true);
        ws.setSupportZoom(false);
        ws.setMediaPlaybackRequiresUserGesture(false);
        ws.setAllowFileAccess(false);
        ws.setJavaScriptCanOpenWindowsAutomatically(false);
        ws.setSupportMultipleWindows(false);
        CookieManager cm = CookieManager.getInstance();
        cm.setAcceptCookie(true);
        cm.setAcceptThirdPartyCookies(web, true);

        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
                Uri u = r.getUrl();
                String h = u.getHost() == null ? "" : u.getHost();
                if (h.endsWith("script.google.com") || h.endsWith("googleusercontent.com") || h.endsWith("accounts.google.com")) return false;
                try { startActivity(new Intent(Intent.ACTION_VIEW, u)); } catch (ActivityNotFoundException ignored) { }
                return true;
            }
            @Override
            public void onPageStarted(WebView v, String url, Bitmap f) { }
            @Override
            public void onPageFinished(WebView v, String url) { splash.setVisibility(View.GONE); }
            @Override
            public void onReceivedError(WebView v, WebResourceRequest r, WebResourceError e) {
                if (r.isForMainFrame()) { splash.setVisibility(View.GONE); errorView.setVisibility(View.VISIBLE); }
            }
        });

        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView v, ValueCallback<Uri[]> cb, FileChooserParams p) {
                if (pending != null) pending.onReceiveValue(null);
                pending = cb;
                photoUri = null;
                try {
                    Intent pick = p.createIntent();
                    pick.addCategory(Intent.CATEGORY_OPENABLE);
                    if (p.getMode() == FileChooserParams.MODE_OPEN_MULTIPLE) pick.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                    String[] acc = p.getAcceptTypes();
                    boolean images = false, pdf = false;
                    ArrayList<String> types = new ArrayList<>();
                    for (String a : acc) for (String x : a.split(",")) {
                        x = x.trim();
                        if (x.isEmpty()) continue;
                        if (x.startsWith("image")) images = true;
                        if (x.contains("pdf")) pdf = true;
                        if (x.contains("/")) types.add(x);
                    }
                    if (!types.isEmpty()) {
                        pick.setType(types.size() == 1 ? types.get(0) : "*/*");
                        if (types.size() > 1) pick.putExtra(Intent.EXTRA_MIME_TYPES, types.toArray(new String[0]));
                    }
                    Intent cam = null;
                    if (images) {
                        File dir = new File(getCacheDir(), "photos");
                        dir.mkdirs();
                        File f = new File(dir, "photo_" + System.currentTimeMillis() + ".jpg");
                        photoUri = PhotoProvider.uriFor(MainActivity.this, f);
                        cam = new Intent(MediaStore.ACTION_IMAGE_CAPTURE);
                        cam.putExtra(MediaStore.EXTRA_OUTPUT, photoUri);
                        cam.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_READ_URI_PERMISSION);
                        cam.setClipData(ClipData.newRawUri("", photoUri));
                    }
                    Intent go;
                    if (p.isCaptureEnabled() && cam != null) go = cam;
                    else if (cam != null && !pdf) { go = Intent.createChooser(pick, "اختر الملف"); go.putExtra(Intent.EXTRA_INITIAL_INTENTS, new Intent[]{cam}); }
                    else go = Intent.createChooser(pick, "اختر الملف");
                    startActivityForResult(go, REQ_FILE);
                    return true;
                } catch (Exception e) {
                    pending = null;
                    return false;
                }
            }
        });

        if (b != null) web.restoreState(b);
        else web.loadUrl(BuildConfig.PORTAL_URL);
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (req != REQ_FILE || pending == null) return;
        Uri[] out = null;
        if (res == RESULT_OK) {
            if (data != null && data.getClipData() != null && data.getClipData().getItemCount() > 0 && (data.getData() != null || data.getClipData().getItemAt(0).getUri() != null)
                    && !(photoUri != null && photoUri.equals(data.getClipData().getItemAt(0).getUri()))) {
                int n = data.getClipData().getItemCount();
                out = new Uri[n];
                for (int i = 0; i < n; i++) out[i] = data.getClipData().getItemAt(i).getUri();
            } else if (data != null && data.getData() != null) {
                out = new Uri[]{data.getData()};
            } else if (photoUri != null) {
                out = new Uri[]{photoUri};
            }
        }
        pending.onReceiveValue(out);
        pending = null;
    }

    @Override
    protected void onSaveInstanceState(Bundle o) { super.onSaveInstanceState(o); web.saveState(o); }

    @Override
    public void onBackPressed() {
        if (web.canGoBack()) web.goBack();
        else super.onBackPressed();
    }

    @Override
    protected void onDestroy() {
        if (web != null) { ((ViewGroup) web.getParent()).removeView(web); web.destroy(); }
        super.onDestroy();
    }
}
