# Apps Script backend

The Apps Script code (Code.gs etc.) lives in this folder.

- **Apps Script - Pull code** (Actions tab, Run workflow): downloads the current code from script.google.com into this folder.
- **Apps Script - Push & Deploy**: runs on every change to this folder on `main`; pushes the code and updates the existing web app deployment, so the URL stays the same.

Required repository secrets: `CLASPRC_JSON`, `SCRIPT_ID`, `DEPLOYMENT_ID`.
