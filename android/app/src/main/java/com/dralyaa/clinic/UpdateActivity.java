package com.dralyaa.clinic;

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
 * The app's only launcher screen (a Trusted Web Activity launcher that waits a moment before opening the web app).
 * While the splash (logo) shows, it asks Google Play whether a newer version is published; if yes, Play's full-screen
 * "Update" page opens inside the app (download + install + restart, without the Play Store). Otherwise, or if Play
 * does not answer within a few seconds (no internet, app not installed from Play), the web app opens right away.
 * Everything happens in this one screen, so no browser page flashes between two screens.
 */
public class UpdateActivity extends LauncherActivity {
    private static final int REQ_UPDATE = 7001;
    private static final long WAIT_MS = 3000;

    private final Handler handler = new Handler(Looper.getMainLooper());
    private AppUpdateManager updates;
    private boolean launched;

    @Override
    protected boolean shouldLaunchImmediately() {
        return false;                       // launchTwa() is called by openApp() below
    }

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        if (isFinishing()) return;          // LauncherActivity may finish itself (e.g. coming back from the web app)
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
        if (launched) return;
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
        if (launched || isFinishing()) return;
        launched = true;
        handler.removeCallbacksAndMessages(null);
        launchTwa();
    }

    @Override
    protected void onDestroy() {
        handler.removeCallbacksAndMessages(null);
        super.onDestroy();
    }
}
