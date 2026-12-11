package com.dralyaa.clinic;

import android.app.Notification;
import android.app.NotificationManager;
import android.app.PendingIntent;
import android.content.Intent;
import android.graphics.Color;
import android.os.Build;

import com.google.firebase.messaging.FirebaseMessagingService;
import com.google.firebase.messaging.RemoteMessage;

/**
 * Firebase push. While the app is closed / in the background Android shows the notification by itself
 * (channel "clinic", set in the manifest). While it is open, it arrives here: show it, and refresh the page's badge.
 */
public class PushService extends FirebaseMessagingService {
    @Override
    public void onNewToken(String token) {
        MainActivity.saveToken(this, token);
        MainActivity a = MainActivity.live;
        if (a != null) a.tellPage("onNativePushToken", token);
    }

    @Override
    public void onMessageReceived(RemoteMessage msg) {
        RemoteMessage.Notification n = msg.getNotification();
        String title = n != null && n.getTitle() != null ? n.getTitle() : msg.getData().get("title");
        String body = n != null && n.getBody() != null ? n.getBody() : msg.getData().get("body");
        if (title == null && body == null) return;
        MainActivity.createChannel(this);
        Intent open = new Intent(this, MainActivity.class).addFlags(Intent.FLAG_ACTIVITY_SINGLE_TOP | Intent.FLAG_ACTIVITY_CLEAR_TOP);
        PendingIntent pi = PendingIntent.getActivity(this, 0, open, PendingIntent.FLAG_IMMUTABLE | PendingIntent.FLAG_UPDATE_CURRENT);
        Notification.Builder b = Build.VERSION.SDK_INT >= 26 ? new Notification.Builder(this, MainActivity.CHANNEL) : new Notification.Builder(this);
        b.setSmallIcon(R.drawable.ic_notification_icon).setColor(Color.parseColor("#D9A85B")).setContentTitle(title).setContentText(body)
                .setStyle(new Notification.BigTextStyle().bigText(body)).setAutoCancel(true).setContentIntent(pi);
        if (Build.VERSION.SDK_INT < 26) b.setPriority(Notification.PRIORITY_MAX).setDefaults(Notification.DEFAULT_ALL);
        getSystemService(NotificationManager.class).notify((int) (System.currentTimeMillis() % Integer.MAX_VALUE), b.build());
        MainActivity a = MainActivity.live;
        if (a != null) a.tellPage("onNativePush", title + (body != null ? " — " + body : ""));
    }
}
