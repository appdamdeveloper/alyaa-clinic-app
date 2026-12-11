package com.dralyaa.clinic;

import android.Manifest;
import android.annotation.SuppressLint;
import android.app.Activity;
import android.app.NotificationChannel;
import android.app.NotificationManager;
import android.content.ActivityNotFoundException;
import android.content.Context;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.graphics.Color;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.print.PrintAttributes;
import android.print.PrintManager;
import android.util.Base64;
import android.view.View;
import android.view.ViewGroup;
import android.view.Window;
import android.view.WindowInsets;
import android.view.WindowInsetsController;
import android.webkit.CookieManager;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.ImageView;

import androidx.core.content.FileProvider;

import com.google.android.play.core.appupdate.AppUpdateInfo;
import com.google.android.play.core.appupdate.AppUpdateManager;
import com.google.android.play.core.appupdate.AppUpdateManagerFactory;
import com.google.android.play.core.appupdate.AppUpdateOptions;
import com.google.android.play.core.install.model.AppUpdateType;
import com.google.android.play.core.install.model.UpdateAvailability;
import com.google.firebase.FirebaseApp;
import com.google.firebase.messaging.FirebaseMessaging;

import java.io.File;
import java.io.FileOutputStream;

/**
 * The whole app: the clinic web app shown in a WebView (no browser, no URL bar), plus what a browser would give it:
 * native push notifications (Firebase), picking images, sharing / printing the PDF report, opening WhatsApp and other
 * outside links in their own apps, the Back button, and the Google Play in-app update.
 * The web page talks to this screen through window.AndroidApp (see Bridge below).
 */
public class MainActivity extends Activity {
    static final String HOST = "appdamdeveloper.github.io";
    static final String HOME = "https://" + HOST + "/alyaa-clinic-app/";
    static final String CHANNEL = "clinic";
    private static final int REQ_FILE = 11, REQ_NOTIF = 12, REQ_UPDATE = 7001;

    static MainActivity live;                 // the screen on display (the push service tells the page about new pushes)
    private WebView web;
    private FrameLayout root;
    private ImageView splash;
    private ValueCallback<Uri[]> fileCb;
    private boolean light;

    @SuppressLint({"SetJavaScriptEnabled", "AddJavascriptInterface"})
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        live = this;
        createChannel(this);

        root = new FrameLayout(this);
        root.setBackgroundColor(Color.parseColor("#17120E"));
        web = new WebView(this);
        web.setBackgroundColor(Color.parseColor("#17120E"));
        splash = new ImageView(this);
        splash.setImageResource(R.drawable.launch_bg);
        splash.setScaleType(ImageView.ScaleType.FIT_XY);
        root.addView(web, new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));
        root.addView(splash, new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));
        setContentView(root);
        applyInsets();
        setBars(false);

        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setTextZoom(100);                                   // the page has its own sizes; big system fonts must not break it
        s.setSupportZoom(false);
        s.setMediaPlaybackRequiresUserGesture(false);
        s.setMixedContentMode(WebSettings.MIXED_CONTENT_NEVER_ALLOW);
        s.setUserAgentString(s.getUserAgentString() + " DrAlyaaApp/" + BuildConfig.VERSION_NAME);
        CookieManager.getInstance().setAcceptCookie(true);
        web.addJavascriptInterface(new Bridge(), "AndroidApp");

        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest req) {
                Uri u = req.getUrl();
                if ("https".equals(u.getScheme()) && HOST.equals(u.getHost()) && String.valueOf(u.getPath()).startsWith("/alyaa-clinic-app")) return false;
                openOutside(u);                                // WhatsApp, phone, privacy page, ...: their own apps
                return true;
            }
            @Override
            public void onPageFinished(WebView view, String url) { hideSplash(); }
            @Override
            public void onReceivedError(WebView view, WebResourceRequest req, WebResourceError err) {
                if (req.isForMainFrame()) {
                    view.loadDataWithBaseURL(HOME, offlinePage(), "text/html", "utf-8", null);
                    hideSplash();
                }
            }
        });
        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> cb, FileChooserParams params) {
                if (fileCb != null) fileCb.onReceiveValue(null);
                fileCb = cb;
                try {
                    Intent pick = new Intent(Intent.ACTION_GET_CONTENT);
                    pick.addCategory(Intent.CATEGORY_OPENABLE);
                    pick.setType("image/*");
                    startActivityForResult(Intent.createChooser(pick, null), REQ_FILE);
                } catch (ActivityNotFoundException e) { fileCb = null; return false; }
                return true;
            }
        });

        if (savedInstanceState != null) web.restoreState(savedInstanceState);
        else web.loadUrl(startUrl(getIntent()));

        // Back: the page closes its popups / goes back a screen; at the first screen the app closes
        if (Build.VERSION.SDK_INT >= 33) getOnBackInvokedDispatcher().registerOnBackInvokedCallback(0, this::goBack);

        askNotifications();
        initPush();
        checkUpdate();
    }

    private String startUrl(Intent i) {
        Uri d = i == null ? null : i.getData();
        return d != null && HOST.equals(d.getHost()) ? d.toString() : HOME;
    }

    private void goBack() { if (web.canGoBack()) web.goBack(); else finish(); }

    @SuppressWarnings("deprecation")
    @Override
    public void onBackPressed() { goBack(); }

    /* Android 11+: the app draws behind the status / navigation bars (always so from Android 15); keep the page inside them and above the
       keyboard. Older Android lays the page out below the bars by itself. */
    private void applyInsets() {
        if (Build.VERSION.SDK_INT < 30) return;
        getWindow().setDecorFitsSystemWindows(false);
        root.setOnApplyWindowInsetsListener((v, in) -> {
            android.graphics.Insets bars = in.getInsets(WindowInsets.Type.systemBars() | WindowInsets.Type.displayCutout());
            android.graphics.Insets ime = in.getInsets(WindowInsets.Type.ime());
            v.setPadding(bars.left, bars.top, bars.right, Math.max(bars.bottom, ime.bottom));
            return WindowInsets.CONSUMED;
        });
    }

    /* status / navigation bar colours follow the page theme (light / dark) */
    @SuppressWarnings("deprecation")
    void setBars(boolean isLight) {
        light = isLight;
        int top = Color.parseColor(isLight ? "#FFFAF0" : "#0F0B08"), bottom = Color.parseColor(isLight ? "#EAD6B3" : "#4A3828");
        root.setBackgroundColor(top);
        Window w = getWindow();
        w.setStatusBarColor(top);
        w.setNavigationBarColor(bottom);
        if (Build.VERSION.SDK_INT >= 30) {
            WindowInsetsController c = w.getInsetsController();
            if (c != null) {
                int mask = WindowInsetsController.APPEARANCE_LIGHT_STATUS_BARS | WindowInsetsController.APPEARANCE_LIGHT_NAVIGATION_BARS;
                c.setSystemBarsAppearance(isLight ? mask : 0, mask);
            }
        } else if (Build.VERSION.SDK_INT >= 26) {
            int f = isLight ? (View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR | View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR) : 0;
            w.getDecorView().setSystemUiVisibility(f);
        }
    }

    private void hideSplash() {
        if (splash.getVisibility() != View.VISIBLE) return;
        splash.animate().alpha(0f).setDuration(250).withEndAction(() -> splash.setVisibility(View.GONE)).start();
    }

    private String offlinePage() {
        return "<html dir='rtl'><body style='margin:0;height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;"
                + "background:#17120e;color:#f3d9a4;font-family:sans-serif;text-align:center;padding:24px'>"
                + "<p style='font-size:18px'>مفيش اتصال بالإنترنت</p><p style='color:#b9a58d'>اتأكد من الإنترنت وجرّب تاني</p>"
                + "<button onclick=\"location.href='" + HOME + "'\" style='margin-top:16px;padding:12px 28px;border:0;border-radius:12px;"
                + "background:#d9a85b;color:#2a1c0c;font-size:16px;font-weight:bold'>إعادة المحاولة</button></body></html>";
    }

    private void openOutside(Uri u) {
        try {
            Intent i = "intent".equals(u.getScheme()) ? Intent.parseUri(u.toString(), Intent.URI_INTENT_SCHEME) : new Intent(Intent.ACTION_VIEW, u);
            i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            startActivity(i);
        } catch (Exception e) { /* nothing on the phone can open it */ }
    }

    /* ---------- push notifications ---------- */

    static void createChannel(Context c) {
        if (Build.VERSION.SDK_INT < 26) return;
        NotificationChannel ch = new NotificationChannel(CHANNEL, "إشعارات العيادة", NotificationManager.IMPORTANCE_HIGH);
        ch.enableVibration(true);
        ch.setVibrationPattern(new long[]{0, 300, 150, 300, 150, 500});
        c.getSystemService(NotificationManager.class).createNotificationChannel(ch);
    }

    private boolean notifAllowed() {
        return Build.VERSION.SDK_INT < 33 || checkSelfPermission(Manifest.permission.POST_NOTIFICATIONS) == PackageManager.PERMISSION_GRANTED;
    }

    private void askNotifications() {
        if (Build.VERSION.SDK_INT >= 33 && !notifAllowed() && !getSharedPreferences("push", MODE_PRIVATE).getBoolean("asked", false)) {
            getSharedPreferences("push", MODE_PRIVATE).edit().putBoolean("asked", true).apply();
            requestPermissions(new String[]{Manifest.permission.POST_NOTIFICATIONS}, REQ_NOTIF);   // first launch only
        }
    }

    static boolean firebaseReady(Context c) { return !FirebaseApp.getApps(c).isEmpty(); }

    private void initPush() {
        if (!firebaseReady(this)) return;                     // no google-services.json in this build: the app works without push
        try {
            FirebaseMessaging.getInstance().getToken().addOnSuccessListener(tk -> { saveToken(this, tk); tellPage("onNativePushToken", tk); });
        } catch (Exception e) { /* ignore */ }
    }

    static void saveToken(Context c, String tk) { c.getSharedPreferences("push", MODE_PRIVATE).edit().putString("token", tk).apply(); }
    static String token(Context c) { return c.getSharedPreferences("push", MODE_PRIVATE).getString("token", ""); }

    /** Calls window.<fn>(arg) in the page if it exists. */
    void tellPage(String fn, String arg) {
        String a = arg == null ? "null" : "'" + arg.replace("\\", "\\\\").replace("'", "\\'").replace("\n", " ") + "'";
        runOnUiThread(() -> web.evaluateJavascript("window." + fn + "&&window." + fn + "(" + a + ")", null));
    }

    /* ---------- Google Play in-app update (only for apps installed from Play) ---------- */

    private AppUpdateManager updates;

    private void checkUpdate() {
        try {
            updates = AppUpdateManagerFactory.create(this);
            updates.getAppUpdateInfo().addOnSuccessListener(this::onUpdateInfo);
        } catch (Exception e) { /* ignore */ }
    }

    private void onUpdateInfo(AppUpdateInfo info) {
        int a = info.updateAvailability();
        if ((a == UpdateAvailability.UPDATE_AVAILABLE || a == UpdateAvailability.DEVELOPER_TRIGGERED_UPDATE_IN_PROGRESS)
                && info.isUpdateTypeAllowed(AppUpdateType.IMMEDIATE)) {
            try { updates.startUpdateFlowForResult(info, this, AppUpdateOptions.newBuilder(AppUpdateType.IMMEDIATE).build(), REQ_UPDATE); }
            catch (Exception e) { /* ignore */ }
        }
    }

    /* ---------- lifecycle ---------- */

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode == REQ_FILE && fileCb != null) {
            Uri u = resultCode == RESULT_OK && data != null ? data.getData() : null;
            fileCb.onReceiveValue(u == null ? null : new Uri[]{u});
            fileCb = null;
        }
    }

    @Override
    public void onRequestPermissionsResult(int requestCode, String[] permissions, int[] grantResults) {
        super.onRequestPermissionsResult(requestCode, permissions, grantResults);
        if (requestCode == REQ_NOTIF) tellPage("onNativePushPermission", notifAllowed() ? "granted" : "denied");
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        Uri d = intent.getData();
        if (d != null && HOST.equals(d.getHost())) web.loadUrl(d.toString());
        else tellPage("onNativeResume", null);                // opened from a notification: refresh the badge / lists
    }

    @Override
    protected void onResume() {
        super.onResume();
        live = this;
        web.onResume();
        if (updates != null) updates.getAppUpdateInfo().addOnSuccessListener(i -> {
            if (i.updateAvailability() == UpdateAvailability.DEVELOPER_TRIGGERED_UPDATE_IN_PROGRESS) onUpdateInfo(i);
        });
    }

    @Override
    protected void onPause() { web.onPause(); super.onPause(); }

    @Override
    protected void onSaveInstanceState(Bundle out) { super.onSaveInstanceState(out); web.saveState(out); }

    @Override
    protected void onDestroy() {
        if (live == this) live = null;
        web.destroy();
        super.onDestroy();
    }

    /* ---------- what the page can ask for: window.AndroidApp.* ---------- */

    private class Bridge {
        @JavascriptInterface public String version() { return BuildConfig.VERSION_NAME; }
        @JavascriptInterface public boolean pushReady() { return firebaseReady(MainActivity.this); }
        @JavascriptInterface public String pushToken() { return token(MainActivity.this); }
        @JavascriptInterface public String pushPermission() { return notifAllowed() ? "granted" : "default"; }
        @JavascriptInterface public void askPushPermission() {
            runOnUiThread(() -> {
                if (notifAllowed()) { tellPage("onNativePushPermission", "granted"); return; }
                boolean asked = getSharedPreferences("push", MODE_PRIVATE).getBoolean("asked", false);
                if (!asked || shouldShowRequestPermissionRationale(Manifest.permission.POST_NOTIFICATIONS)) {
                    getSharedPreferences("push", MODE_PRIVATE).edit().putBoolean("asked", true).apply();
                    requestPermissions(new String[]{Manifest.permission.POST_NOTIFICATIONS}, REQ_NOTIF);
                } else openNotificationSettings();             // refused for good: only the system settings can turn it on
            });
        }
        @JavascriptInterface public void openNotificationSettings() {
            Intent i = new Intent("android.settings.APP_NOTIFICATION_SETTINGS").putExtra("android.provider.extra.APP_PACKAGE", getPackageName());
            i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            try { startActivity(i); } catch (Exception e) { /* ignore */ }
        }
        @JavascriptInterface public void setTheme(boolean isLight) { runOnUiThread(() -> setBars(isLight)); }
        @JavascriptInterface public void shareFile(String base64, String name, String mime, String title) {
            try {
                File dir = new File(getCacheDir(), "share"); dir.mkdirs();
                File f = new File(dir, name.replaceAll("[^A-Za-z0-9._-]", "_"));
                try (FileOutputStream o = new FileOutputStream(f)) { o.write(Base64.decode(base64, Base64.DEFAULT)); }
                Uri u = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".fileprovider", f);
                Intent send = new Intent(Intent.ACTION_SEND).setType(mime).putExtra(Intent.EXTRA_STREAM, u).putExtra(Intent.EXTRA_SUBJECT, title)
                        .addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                runOnUiThread(() -> startActivity(Intent.createChooser(send, title)));
            } catch (Exception e) { tellPage("onNativeShareFailed", null); }
        }
        @JavascriptInterface public void print(String jobName) {
            runOnUiThread(() -> {
                PrintManager pm = (PrintManager) getSystemService(Context.PRINT_SERVICE);
                pm.print(jobName, web.createPrintDocumentAdapter(jobName), new PrintAttributes.Builder().setMediaSize(PrintAttributes.MediaSize.ISO_A4).build());
            });
        }
    }
}
