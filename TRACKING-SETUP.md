# Teacher activity dashboard setup

The game now contains the teacher dashboard UI and anonymous activity pings. The Google Apps Script backend must be deployed once before the dashboard can receive live data.

## 1. Create the private data sheet

1. Create a new Google Sheet owned by the teacher.
2. Open **Extensions → Apps Script**.
3. Replace the editor contents with the code from [Code.gs](./Code.gs).
4. Save the project and run **setupTracker** once. Approve the requested Google permissions.
5. When prompted, create a teacher dashboard PIN of at least 6 characters. Keep it private.

The script creates tabs named **Student activity** (live sessions) and **Visit log** (one row per first visit in each browser tab session). The public counter on the game page reads aggregate totals from Visit log. Do not share the spreadsheet with students.

## 2. Deploy the Apps Script web app

1. In Apps Script choose **Deploy → New deployment**.
2. Select type **Web app**.
3. Set **Execute as: Me**.
4. Set **Who has access: Anyone** (the endpoint receives anonymous activity pings; dashboard reads still require the private teacher PIN).
5. Deploy and copy the Web app URL ending in `/exec`.

## 3. Connect the game

In `index.html`, find:

```js
const TRACKER_ENDPOINT='PASTE_YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL_HERE';
```

Replace the placeholder with the deployed `/exec` URL, commit the change, and allow GitHub Pages to publish.

## What is recorded

- A random per-tab session code (not a student's name); one first-visit event per session is added to Visit log for daily/monthly/yearly totals.
- First visit and most recent activity time.
- Current stage, points and number of completed stages.
- Active means the browser sent a heartbeat in the last 90 seconds.

No names, email addresses, IP addresses, answer choices or device fingerprint are collected. One student using several tabs/devices can create several sessions. A session that closes without a final message becomes inactive automatically after 90 seconds.

## Updating the web app later

If you edit the Apps Script backend, use **Deploy → Manage deployments → Edit → New version → Deploy**. If you create a completely new deployment, update the URL in `index.html` as well.
