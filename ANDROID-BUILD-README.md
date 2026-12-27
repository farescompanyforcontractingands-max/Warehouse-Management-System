# Benban WMS — Android build

This build target packages the existing web application as an installable Android APK.
It does not deploy a backend, modify any database, or configure the Google Apps Script endpoint.

## Build
A push to branch `build/android-apk` starts the GitHub Actions workflow:
`.github/workflows/android-apk.yml`.

When the workflow succeeds, download the artifact named
`Benban-WMS-Android-APK` from the workflow run. It contains:
- `app-debug.apk` — installable Android package
- `SHA256SUMS.txt` — checksum for integrity verification

## Important runtime requirement
The current web application asks for a Google Apps Script Web App URL ending in
`/exec` and its secret key. The APK packages that same web app; it does not
create the missing backend or provide multi-device synchronization by itself.
Configure only a properly deployed, secured backend. Never put a service-owner
secret in a public repository.

## Scope and safety
The original web app files and database SQL are not changed by this Android build
setup. The SQL schema is not executed. No production database or service is touched.
