package com.cargo.field;

import android.content.BroadcastReceiver;
import android.content.Context;
import android.content.Intent;

/** אחרי הפעלה מחדש של הטלפון או עדכון האפליקציה — מחזיר את התזמון */
public class BootReceiver extends BroadcastReceiver {
    @Override
    public void onReceive(Context context, Intent intent) {
        if (!Tracker.prefs(context).getString(Tracker.K_PIN, "").isEmpty()) {
            Tracker.scheduleAt(context.getApplicationContext(), System.currentTimeMillis() + 60_000);
        }
    }
}
