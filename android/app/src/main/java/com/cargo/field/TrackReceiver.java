package com.cargo.field;

import android.content.BroadcastReceiver;
import android.content.Context;
import android.content.Intent;

import java.text.SimpleDateFormat;
import java.util.Calendar;
import java.util.Date;
import java.util.Locale;

/** מתעורר כל 30 דקות, ושולח מיקום רק בשעות העבודה */
public class TrackReceiver extends BroadcastReceiver {
    @Override
    public void onReceive(Context context, Intent intent) {
        final Context c = context.getApplicationContext();
        Tracker.schedule(c); // קודם כל — לקבוע את ההתעוררות הבאה
        if (!Tracker.isWorkTime(Calendar.getInstance())) {
            Tracker.updateNotification(c, false, null);
            return;
        }
        final PendingResult pr = goAsync();
        Tracker.getLocation(c, 20000, (loc, status) -> new Thread(() -> {
            boolean ok = Tracker.post(c, loc, status, "רקע");
            String t = new SimpleDateFormat("HH:mm", Locale.US).format(new Date());
            Tracker.updateNotification(c, true, (ok ? "דווח " : "לא נשלח ") + t);
            pr.finish();
        }).start());
    }
}
