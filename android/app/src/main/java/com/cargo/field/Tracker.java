package com.cargo.field;

import android.Manifest;
import android.app.AlarmManager;
import android.app.Notification;
import android.app.NotificationChannel;
import android.app.NotificationManager;
import android.app.PendingIntent;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.pm.PackageManager;
import android.location.Location;
import android.location.LocationManager;
import android.os.BatteryManager;
import android.os.Build;
import android.os.CancellationSignal;
import android.os.Handler;
import android.os.Looper;

import org.json.JSONObject;

import java.io.OutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.util.Calendar;
import java.util.concurrent.Executors;

/**
 * דיווח מיקום ברקע.
 * כל 30 דקות, רק בימים א'–ה' בין 08:00 ל-18:00 (שעון הטלפון).
 * מחוץ לשעות האלה לא נאסף שום מיקום.
 */
public final class Tracker {

    // ===== הגדרות שעות העבודה =====
    public static final int START_HOUR = 8;
    public static final int END_HOUR = 18;          // עד 18:00 (לא כולל)
    public static final int INTERVAL_MIN = 30;

    // כתובת האפליקציה (GitHub Pages) וכתובת השרת (Apps Script)
    public static final String WEB_URL = "https://osherzakri1234-bot.github.io/osherzak/";
    public static final String API_URL = "https://script.google.com/macros/s/AKfycbwSSFADLekC6Ed0lS8A91l0luXVKMhE_UOnCZi2hui6jezEb6ShFcZnHWFwKZteniJG/exec";

    static final String PREFS = "cargo";
    static final String K_URL = "url";
    static final String K_PIN = "pin";
    static final String CHANNEL = "tracking";
    static final int NOTIF_ID = 77;

    private Tracker() {}

    public static SharedPreferences prefs(Context c) {
        return c.getSharedPreferences(PREFS, Context.MODE_PRIVATE);
    }

    /** האם עכשיו שעות עבודה: ראשון(1) עד חמישי(5), 08:00–18:00 */
    public static boolean isWorkTime(Calendar cal) {
        int dow = cal.get(Calendar.DAY_OF_WEEK); // SUNDAY=1 ... SATURDAY=7
        int h = cal.get(Calendar.HOUR_OF_DAY);
        return dow >= Calendar.SUNDAY && dow <= Calendar.THURSDAY && h >= START_HOUR && h < END_HOUR;
    }

    /** הזמן הבא שבו צריך לדווח */
    static long nextTrigger(long now) {
        Calendar cal = Calendar.getInstance();
        cal.setTimeInMillis(now);
        Calendar next = (Calendar) cal.clone();
        next.add(Calendar.MINUTE, INTERVAL_MIN);
        if (isWorkTime(next)) return next.getTimeInMillis();
        // קפיצה לתחילת יום העבודה הבא
        Calendar s = (Calendar) cal.clone();
        s.set(Calendar.HOUR_OF_DAY, START_HOUR);
        s.set(Calendar.MINUTE, 0);
        s.set(Calendar.SECOND, 5);
        s.set(Calendar.MILLISECOND, 0);
        if (s.getTimeInMillis() <= now) s.add(Calendar.DAY_OF_YEAR, 1);
        for (int i = 0; i < 8 && !isWorkTime(s); i++) s.add(Calendar.DAY_OF_YEAR, 1);
        return s.getTimeInMillis();
    }

    public static void schedule(Context c) {
        scheduleAt(c, nextTrigger(System.currentTimeMillis()));
    }

    static void scheduleAt(Context c, long when) {
        AlarmManager am = (AlarmManager) c.getSystemService(Context.ALARM_SERVICE);
        PendingIntent pi = PendingIntent.getBroadcast(c, 1,
                new Intent(c, TrackReceiver.class),
                PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
        am.setAndAllowWhileIdle(AlarmManager.RTC_WAKEUP, when, pi);
    }

    // ===== הודעה קבועה — שקיפות לסוכן =====
    static void ensureChannel(Context c) {
        NotificationManager nm = c.getSystemService(NotificationManager.class);
        if (nm.getNotificationChannel(CHANNEL) == null) {
            NotificationChannel ch = new NotificationChannel(CHANNEL, "שיתוף מיקום בשעות העבודה", NotificationManager.IMPORTANCE_LOW);
            ch.setShowBadge(false);
            nm.createNotificationChannel(ch);
        }
    }

    static void updateNotification(Context c, boolean working, String lastLine) {
        NotificationManager nm = c.getSystemService(NotificationManager.class);
        if (!working) { nm.cancel(NOTIF_ID); return; }
        ensureChannel(c);
        PendingIntent open = PendingIntent.getActivity(c, 0, new Intent(c, MainActivity.class),
                PendingIntent.FLAG_IMMUTABLE | PendingIntent.FLAG_UPDATE_CURRENT);
        Notification n = new Notification.Builder(c, CHANNEL)
                .setSmallIcon(R.drawable.ic_notif)
                .setContentTitle("CARGO שטח · המיקום משותף עם המשרד")
                .setContentText("כל 30 דק׳, א׳–ה׳ 08:00–18:00 בלבד" + (lastLine != null ? " · " + lastLine : ""))
                .setOngoing(true)
                .setContentIntent(open)
                .build();
        nm.notify(NOTIF_ID, n);
    }

    static boolean hasLocationPermission(Context c) {
        return c.checkSelfPermission(Manifest.permission.ACCESS_FINE_LOCATION) == PackageManager.PERMISSION_GRANTED
                || c.checkSelfPermission(Manifest.permission.ACCESS_COARSE_LOCATION) == PackageManager.PERMISSION_GRANTED;
    }

    public static boolean hasBackgroundPermission(Context c) {
        return Build.VERSION.SDK_INT < 29 ||
                c.checkSelfPermission(Manifest.permission.ACCESS_BACKGROUND_LOCATION) == PackageManager.PERMISSION_GRANTED;
    }

    public interface LocCallback { void done(Location l, String status); }

    /** מביא מיקום נוכחי, עם מגבלת זמן, ונופל למיקום האחרון הידוע */
    @SuppressWarnings({"MissingPermission", "deprecation"})
    static void getLocation(Context c, int timeoutMs, LocCallback cb) {
        if (!hasLocationPermission(c)) { cb.done(null, "אין הרשאת מיקום"); return; }
        LocationManager lm = (LocationManager) c.getSystemService(Context.LOCATION_SERVICE);
        if (!lm.isProviderEnabled(LocationManager.GPS_PROVIDER) && !lm.isProviderEnabled(LocationManager.NETWORK_PROVIDER)) {
            cb.done(null, "המיקום כבוי בטלפון"); return;
        }
        final boolean[] finished = {false};
        final Handler h = new Handler(Looper.getMainLooper());
        final Runnable fallback = () -> {
            if (finished[0]) return;
            finished[0] = true;
            Location best = lastKnown(lm);
            if (best != null && System.currentTimeMillis() - best.getTime() < 20 * 60 * 1000) cb.done(best, "מיקום אחרון ידוע");
            else cb.done(null, "לא התקבל מיקום");
        };
        h.postDelayed(fallback, timeoutMs);

        String provider;
        if (Build.VERSION.SDK_INT >= 31 && lm.hasProvider(LocationManager.FUSED_PROVIDER)) provider = LocationManager.FUSED_PROVIDER;
        else if (lm.isProviderEnabled(LocationManager.GPS_PROVIDER)) provider = LocationManager.GPS_PROVIDER;
        else provider = LocationManager.NETWORK_PROVIDER;

        try {
            if (Build.VERSION.SDK_INT >= 30) {
                lm.getCurrentLocation(provider, new CancellationSignal(), Executors.newSingleThreadExecutor(), loc -> h.post(() -> {
                    if (finished[0]) return;
                    if (loc == null) { h.removeCallbacks(fallback); fallback.run(); return; }
                    finished[0] = true; h.removeCallbacks(fallback); cb.done(loc, "ok");
                }));
            } else {
                lm.requestSingleUpdate(provider, new android.location.LocationListener() {
                    @Override public void onLocationChanged(Location loc) {
                        if (finished[0]) return;
                        finished[0] = true; h.removeCallbacks(fallback); cb.done(loc, "ok");
                    }
                    @Override public void onStatusChanged(String p, int s, android.os.Bundle b) {}
                    @Override public void onProviderEnabled(String p) {}
                    @Override public void onProviderDisabled(String p) {}
                }, Looper.getMainLooper());
            }
        } catch (Exception e) {
            h.removeCallbacks(fallback); fallback.run();
        }
    }

    @SuppressWarnings("MissingPermission")
    private static Location lastKnown(LocationManager lm) {
        Location best = null;
        for (String p : lm.getProviders(true)) {
            try {
                Location l = lm.getLastKnownLocation(p);
                if (l != null && (best == null || l.getTime() > best.getTime())) best = l;
            } catch (Exception ignored) {}
        }
        return best;
    }

    static int battery(Context c) {
        BatteryManager bm = (BatteryManager) c.getSystemService(Context.BATTERY_SERVICE);
        return bm != null ? bm.getIntProperty(BatteryManager.BATTERY_PROPERTY_CAPACITY) : -1;
    }

    static final String K_PENDING = "pendingPings";
    static final int MAX_PENDING = 16;

    /** שולח דיווח לשרת (Apps Script). רץ ב-thread נפרד. דיווח שלא נשלח נשמר בטלפון ונשלח בפעם הבאה. */
    static boolean post(Context c, Location l, String status, String source) {
        SharedPreferences p = prefs(c);
        String pin = p.getString(K_PIN, "");
        if (pin.isEmpty()) return false;
        try {
            JSONObject body = new JSONObject();
            body.put("pin", pin);
            body.put("action", "ping");
            JSONObject d = new JSONObject();
            if (l != null) {
                d.put("lat", String.format(java.util.Locale.US, "%.6f", l.getLatitude()));
                d.put("lng", String.format(java.util.Locale.US, "%.6f", l.getLongitude()));
                d.put("acc", Math.round(l.getAccuracy()));
                d.put("fixAgeMin", Math.round((System.currentTimeMillis() - l.getTime()) / 60000.0));
            }
            d.put("status", status);
            d.put("battery", battery(c));
            d.put("source", source);
            d.put("measuredAt", new java.text.SimpleDateFormat("yyyy-MM-dd HH:mm", java.util.Locale.US).format(new java.util.Date()));
            body.put("data", d);
            boolean ok = send(body);
            if (ok) flushPending(c);
            else queue(c, body);
            return ok;
        } catch (Exception e) {
            return false;
        }
    }

    /** דיווח שנכשל (אין קליטה) נשמר. בסטטוס נרשם מתי נמדד, כי השרת שומר את זמן ההגעה */
    static synchronized void queue(Context c, JSONObject body) {
        try {
            JSONObject d = body.getJSONObject("data");
            String st = d.optString("status", "ok");
            d.put("status", ("ok".equals(st) ? "תקין" : st) + " · נשלח באיחור, נמדד " + d.optString("measuredAt").substring(11));
            SharedPreferences p = prefs(c);
            org.json.JSONArray arr = new org.json.JSONArray(p.getString(K_PENDING, "[]"));
            arr.put(body);
            while (arr.length() > MAX_PENDING) arr.remove(0); // שומרים את האחרונים
            p.edit().putString(K_PENDING, arr.toString()).apply();
        } catch (Exception ignored) {}
    }

    /** שולח את הדיווחים שנשמרו, לפי הסדר. נעצר בכישלון הראשון */
    static synchronized void flushPending(Context c) {
        try {
            SharedPreferences p = prefs(c);
            org.json.JSONArray arr = new org.json.JSONArray(p.getString(K_PENDING, "[]"));
            org.json.JSONArray left = new org.json.JSONArray();
            boolean stop = false;
            for (int i = 0; i < arr.length(); i++) {
                JSONObject b = arr.getJSONObject(i);
                if (stop || !send(b)) { stop = true; left.put(b); }
            }
            p.edit().putString(K_PENDING, left.toString()).apply();
        } catch (Exception ignored) {}
    }

    static boolean send(JSONObject body) {
        HttpURLConnection con = null;
        try {
            con = (HttpURLConnection) new URL(API_URL).openConnection();
            con.setInstanceFollowRedirects(false); // Apps Script מחזיר 302 אחרי שהבקשה כבר נשמרה
            con.setConnectTimeout(10000);
            con.setReadTimeout(15000);
            con.setRequestMethod("POST");
            con.setDoOutput(true);
            con.setRequestProperty("Content-Type", "application/json; charset=utf-8");
            try (OutputStream os = con.getOutputStream()) {
                os.write(body.toString().getBytes(StandardCharsets.UTF_8));
            }
            int code = con.getResponseCode();
            return code == 200 || code == 302;
        } catch (Exception e) {
            return false;
        } finally {
            if (con != null) con.disconnect();
        }
    }
}
