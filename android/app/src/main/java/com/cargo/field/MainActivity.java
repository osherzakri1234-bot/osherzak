package com.cargo.field;

import android.Manifest;
import android.app.Activity;
import android.app.AlertDialog;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.pm.PackageManager;
import android.graphics.Color;
import android.graphics.drawable.AnimatedVectorDrawable;
import android.os.Handler;
import android.os.Looper;
import android.view.Gravity;
import android.widget.FrameLayout;
import android.widget.ImageView;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.PowerManager;
import android.provider.Settings;
import android.text.InputType;
import android.view.View;
import android.webkit.CookieManager;
import android.webkit.GeolocationPermissions;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.EditText;
import android.widget.LinearLayout;
import android.widget.TextView;

import java.util.Calendar;

/**
 * מסך האפליקציה: מציג את אפליקציית השטח (Apps Script) בתוך WebView,
 * ומנהל את ההרשאות לדיווח המיקום ברקע.
 */
public class MainActivity extends Activity {

    private static final int REQ_FG = 10, REQ_BG = 11, REQ_NOTIF = 12;
    private static final String ACTION_SETUP = "com.cargo.field.SETUP";
    private static final String K_STEP_DONE = "permsDone";
    private static final String K_LAST_OPEN_PING = "lastOpenPing";

    private WebView web;
    private View splash;
    private boolean pageDone, minDone;
    private final Handler ui = new Handler(Looper.getMainLooper());

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getWindow().setStatusBarColor(Color.parseColor("#952f33"));

        FrameLayout root = new FrameLayout(this);
        web = new WebView(this);
        root.addView(web, new FrameLayout.LayoutParams(-1, -1));
        splash = buildSplash();
        root.addView(splash, new FrameLayout.LayoutParams(-1, -1));
        setContentView(root);
        setupWebView();
        ui.postDelayed(() -> { minDone = true; maybeHideSplash(); }, 1900);
        ui.postDelayed(() -> { pageDone = true; minDone = true; maybeHideSplash(); }, 7000); // גיבוי: לא נתקעים במסך הפתיחה

        SharedPreferences p = Tracker.prefs(this);
        if (p.getString(Tracker.K_PIN, "").isEmpty() || ACTION_SETUP.equals(getIntent().getAction())) {
            pageDone = true;
            showSetup();
        } else {
            web.loadUrl(Tracker.WEB_URL);
            startPermissionFlow();
        }
    }

    // ===================== מסך פתיחה עם אנימציית הלוגו =====================

    private View buildSplash() {
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER);
        box.setBackgroundColor(Color.WHITE);
        box.setClickable(true); // שלא ילחצו דרכו על האתר
        ImageView logo = new ImageView(this);
        AnimatedVectorDrawable d = (AnimatedVectorDrawable) getDrawable(R.drawable.logo_anim);
        logo.setImageDrawable(d);
        logo.setAdjustViewBounds(true);
        int w = (int) (getResources().getDisplayMetrics().widthPixels * 0.68f);
        box.addView(logo, new LinearLayout.LayoutParams(w, -2));
        TextView sub = new TextView(this);
        sub.setText("מערכת שטח");
        sub.setTextColor(Color.parseColor("#6d6d6d"));
        sub.setTextSize(15);
        sub.setGravity(Gravity.CENTER);
        sub.setAlpha(0f);
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(-2, -2);
        lp.topMargin = (int) (18 * getResources().getDisplayMetrics().density);
        box.addView(sub, lp);
        if (d != null) d.start();
        sub.animate().alpha(1f).setStartDelay(1250).setDuration(400).start();
        return box;
    }

    private void maybeHideSplash() {
        if (splash == null || !pageDone || !minDone) return;
        final View v = splash;
        splash = null;
        v.animate().alpha(0f).setDuration(320).withEndAction(() -> {
            if (v.getParent() instanceof FrameLayout) ((FrameLayout) v.getParent()).removeView(v);
        }).start();
    }

    // ===================== WebView =====================

    private void setupWebView() {
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setGeolocationEnabled(true);
        s.setSupportMultipleWindows(false);
        s.setMediaPlaybackRequiresUserGesture(true);
        s.setUserAgentString(s.getUserAgentString() + " CargoFieldApp");
        CookieManager.getInstance().setAcceptCookie(true);
        CookieManager.getInstance().setAcceptThirdPartyCookies(web, true);

        web.setWebViewClient(new WebViewClient() {
            @Override
            public void onPageFinished(WebView view, String url) {
                pageDone = true;
                maybeHideSplash();
            }

            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest req) {
                Uri u = req.getUrl();
                String host = u.getHost() == null ? "" : u.getHost();
                String scheme = u.getScheme() == null ? "" : u.getScheme();
                boolean ours = scheme.startsWith("http") &&
                        (host.endsWith("github.io") || host.endsWith("script.google.com") || host.endsWith("googleusercontent.com"));
                if (ours) return false;
                // Waze, מפות, חיוג — נפתחים באפליקציה המתאימה
                try { startActivity(new Intent(Intent.ACTION_VIEW, u)); } catch (Exception ignored) {}
                return true;
            }
        });
        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public void onGeolocationPermissionsShowPrompt(String origin, GeolocationPermissions.Callback callback) {
                callback.invoke(origin, Tracker.hasLocationPermission(MainActivity.this), false);
            }
        });
    }

    @Override
    public void onBackPressed() {
        if (web != null && web.canGoBack()) web.goBack();
        else super.onBackPressed();
    }

    // ===================== הגדרה ראשונה =====================

    private void showSetup() {
        SharedPreferences p = Tracker.prefs(this);
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        int pad = (int) (20 * getResources().getDisplayMetrics().density);
        box.setPadding(pad, pad / 2, pad, 0);
        TextView t2 = new TextView(this); t2.setText("קוד הסוכן (אותו קוד שנכנסים איתו לאפליקציה)");
        EditText pin = new EditText(this);
        pin.setInputType(InputType.TYPE_CLASS_NUMBER | InputType.TYPE_NUMBER_VARIATION_PASSWORD);
        pin.setText(p.getString(Tracker.K_PIN, ""));
        box.addView(t2); box.addView(pin);

        new AlertDialog.Builder(this)
                .setTitle("הגדרת CARGO שטח")
                .setView(box)
                .setCancelable(false)
                .setPositiveButton("שמירה", (d, w) -> {
                    String code = pin.getText().toString().trim();
                    if (code.isEmpty()) { showSetup(); return; }
                    p.edit().putString(Tracker.K_PIN, code).apply();
                    web.loadUrl(Tracker.WEB_URL);
                    startPermissionFlow();
                })
                .show();
    }

    // ===================== הרשאות =====================

    private void startPermissionFlow() {
        if (!Tracker.hasLocationPermission(this)) {
            new AlertDialog.Builder(this)
                    .setTitle("שיתוף מיקום עם המשרד")
                    .setMessage("האפליקציה שומרת מיקום בצ׳ק-אין אצל לקוח, ובנוסף כל 30 דקות בימים א׳–ה׳ בין 08:00 ל-18:00 בלבד.\n\nמחוץ לשעות האלה לא נאסף שום מיקום. בזמן הדיווח תופיע הודעה קבועה למעלה.")
                    .setCancelable(false)
                    .setPositiveButton("הבנתי, המשך", (d, w) -> requestPermissions(new String[]{
                            Manifest.permission.ACCESS_FINE_LOCATION, Manifest.permission.ACCESS_COARSE_LOCATION}, REQ_FG))
                    .show();
            return;
        }
        if (!Tracker.hasBackgroundPermission(this)) {
            new AlertDialog.Builder(this)
                    .setTitle("עוד צעד אחד: \"כל הזמן\"")
                    .setMessage("כדי שהדיווח יעבוד גם כשהטלפון נעול, במסך הבא בחר:\n\n\"אפשר כל הזמן\" (Allow all the time)\n\nהדיווח עדיין יפעל רק בשעות העבודה.")
                    .setCancelable(false)
                    .setPositiveButton("פתח הגדרה", (d, w) -> requestPermissions(new String[]{Manifest.permission.ACCESS_BACKGROUND_LOCATION}, REQ_BG))
                    .show();
            return;
        }
        if (Build.VERSION.SDK_INT >= 33 && checkSelfPermission(Manifest.permission.POST_NOTIFICATIONS) != PackageManager.PERMISSION_GRANTED
                && !Tracker.prefs(this).getBoolean("askedNotif", false)) {
            Tracker.prefs(this).edit().putBoolean("askedNotif", true).apply();
            requestPermissions(new String[]{Manifest.permission.POST_NOTIFICATIONS}, REQ_NOTIF);
            return;
        }
        PowerManager pm = (PowerManager) getSystemService(POWER_SERVICE);
        if (!pm.isIgnoringBatteryOptimizations(getPackageName()) && !Tracker.prefs(this).getBoolean("askedBattery", false)) {
            Tracker.prefs(this).edit().putBoolean("askedBattery", true).apply();
            try {
                startActivity(new Intent(Settings.ACTION_REQUEST_IGNORE_BATTERY_OPTIMIZATIONS, Uri.parse("package:" + getPackageName())));
            } catch (Exception ignored) {}
            return; // ממשיכים ב-onResume
        }
        Tracker.prefs(this).edit().putBoolean(K_STEP_DONE, true).apply();
        Tracker.schedule(this);
        pingOnOpen();
    }

    @Override
    public void onRequestPermissionsResult(int requestCode, String[] permissions, int[] results) {
        super.onRequestPermissionsResult(requestCode, permissions, results);
        if (requestCode == REQ_BG && !Tracker.hasBackgroundPermission(this)) {
            // חלק מהטלפונים לא פותחים את המסך — שולחים להגדרות האפליקציה
            new AlertDialog.Builder(this)
                    .setTitle("צריך לאשר \"כל הזמן\"")
                    .setMessage("בהגדרות: הרשאות ← מיקום ← \"אפשר כל הזמן\"")
                    .setPositiveButton("להגדרות", (d, w) -> startActivity(new Intent(Settings.ACTION_APPLICATION_DETAILS_SETTINGS,
                            Uri.parse("package:" + getPackageName()))))
                    .setNegativeButton("אחר כך", null)
                    .show();
            return;
        }
        startPermissionFlow();
    }

    @Override
    protected void onResume() {
        super.onResume();
        SharedPreferences p = Tracker.prefs(this);
        if (p.getString(Tracker.K_PIN, "").isEmpty()) return;
        if (Tracker.hasLocationPermission(this) && Tracker.hasBackgroundPermission(this)) {
            Tracker.schedule(this);
            if (!p.getBoolean(K_STEP_DONE, false)) startPermissionFlow();
            else pingOnOpen();
        }
    }

    /** כשהאפליקציה נפתחת בשעות העבודה — דיווח נוסף (לכל היותר פעם ב-10 דקות) */
    private void pingOnOpen() {
        if (!Tracker.isWorkTime(Calendar.getInstance())) return;
        SharedPreferences p = Tracker.prefs(this);
        long last = p.getLong(K_LAST_OPEN_PING, 0);
        if (System.currentTimeMillis() - last < 10 * 60 * 1000) return;
        p.edit().putLong(K_LAST_OPEN_PING, System.currentTimeMillis()).apply();
        final android.content.Context c = getApplicationContext();
        Tracker.getLocation(c, 15000, (loc, status) -> new Thread(() -> {
            boolean ok = Tracker.post(c, loc, status, "אפליקציה פתוחה");
            Tracker.updateNotification(c, true, ok ? "פעיל" : "אין חיבור לשרת");
        }).start());
    }
}
