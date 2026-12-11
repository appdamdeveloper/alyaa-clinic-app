package com.dralyaa.clinic;

import android.app.Activity;
import android.content.Intent;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;

import com.google.android.play.core.appupdate.AppUpdateInfo;
import com.google.android.play.core.appupdate.AppUpdateManager;
import com.google.android.play.core.appupdate.AppUpdateManagerFactory;
import com.google.android.play.core.appupdate.AppUpdateOptions;
import com.google.android.play.core.install.model.AppUpdateType;
import com.google.android.play.core.install.model.UpdateAvailability;
import com.google.androidbrowserhelper.trusted.LauncherActivity;

/**
 * First screen of the app. Asks Google Play whether a newer version is published; if yes, shows Play's full-screen
 * "Update" page inside the app (download + install + restart without opening the Play Store). Otherwise, or if Play
 * does not answer within a few seconds (no internet, app not installed from Play), it opens the web app right away.
 */
public class UpdateActivity extends Activity {
    private static final int REQ_UPDATE = 7001;
    private static final long WAIT_MS = 3500;

    private final Handler handler = new Handler(Looper.getMainLooper());
    private AppUpdateManager updates;
    private boolean opened;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        handler.postDelayed(this::openApp, WAIT_MS);
        try {
            updates = AppUpdateManagerFactory.create(this);
            updates.getAppUpdateInfo()
                    .addOnSuccessListener(this::onInfo)
                    .addOnFailureListener(e -> openApp());
        } catch (Exception e) {
            openApp();
        }
    }

    private void onInfo(AppUpdateInfo info) {
        if (opened) return;
        int a = info.updateAvailability();
        boolean available = a == UpdateAvailability.UPDATE_AVAILABLE
                || a == UpdateAvailability.DEVELOPER_TRIGGERED_UPDATE_IN_PROGRESS;
        if (!available || !info.isUpdateTypeAllowed(AppUpdateType.IMMEDIATE)) { openApp(); return; }
        handler.removeCallbacksAndMessages(null);
        try {
            updates.startUpdateFlowForResult(info, this, AppUpdateOptions.newBuilder(AppUpdateType.IMMEDIATE).build(), REQ_UPDATE);
        } catch (Exception e) {
            openApp();
        }
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        // RESULT_OK: Play installs the update and restarts the app. Cancelled / failed: open the app as it is.
        if (requestCode == REQ_UPDATE && resultCode != RESULT_OK) openApp();
    }

    private void openApp() {
        if (opened || isFinishing()) return;
        opened = true;
        handler.removeCallbacksAndMessages(null);
        Intent i = new Intent(this, LauncherActivity.class);
        if (getIntent() != null && getIntent().getData() != null) i.setData(getIntent().getData());
        i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_CLEAR_TASK);
        startActivity(i);
        overridePendingTransition(0, 0);
        finish();
    }

    @Override
    protected void onDestroy() {
        handler.removeCallbacksAndMessages(null);
        super.onDestroy();
    }
}
