# Meter Readings — setup guide

Two parts:

- **apps-script/**: the backend. It replaces your current `Code.gs` and reads and writes the Google Sheet.
- **web/**: the app. It goes on GitHub Pages and is installed on your phone with its own icon.

It takes about 20 minutes. Do the parts in order.

---

## Part A — Apps Script backend

1. Open your sheet → **Extensions → Apps Script**. Open the existing project.
2. **Back up the old code.** Select everything in `Code.gs` and paste it into a text file on your computer. Do the same for `Index.html`.
3. Replace everything in `Code.gs` with the new `apps-script/Code.gs`.
4. Delete the `Index.html` file from the project. Click ⋮ next to it, then **Delete**. The page now lives on GitHub.
5. Click **Project Settings** (gear icon) and tick **Show "appsscript.json" manifest file in editor**. Go back to the Editor, open `appsscript.json`, and replace its contents with the new `apps-script/appsscript.json`. This sets the time zone to Asia/Kolkata.
6. **Remove the old CallMeBot reminder trigger.** Click **Triggers** (clock icon) on the left. Delete the `checkReadingReminders` trigger, because that function no longer exists.
7. In the function dropdown at the top, choose **setup**, then click **Run**.
   - Google asks for permission to use your **Sheets** and **Calendar**. Allow both. If you see "Google hasn't verified this app", click **Advanced → Go to (project name)**. This is your own script.
   - When the run finishes, the **Execution log** shows your **API token**, a long string of letters and numbers. Copy it somewhere safe. You need it once, in Part C.
   - Setup also does three things:
     - creates a **Settings** tab with Upper Meter → Shreya and Lower Meter → Super 30
     - adds a **Bill Sent** column (J) to both log tabs
     - creates two monthly **Google Calendar** events with pop-up notifications: the 1st at 9:00 AM and the 10th at 9:00 AM
8. **Deploy a new version.** Go to **Deploy → Manage deployments**, click the pencil icon on your existing deployment, and set:
   - Version: **New version**
   - Execute as: **Me**
   - Who has access: **Anyone**

   Then click **Deploy** and copy the **Web app URL**. It ends in `/exec`.

   > "Anyone" is needed so the app on GitHub can reach the script. It is still safe: the script refuses any request without your API token. On its own, the URL only answers with "use the app".

## Part B — Put the app on GitHub Pages (free)

1. Sign in to github.com, or create a free account.
2. Click **+ → New repository**. Name it `meter-readings`, set it to **Public**, and click **Create repository**. Public is required for free GitHub Pages. Nothing secret is in these files: the URL and token are stored only on your phone.
3. Click **uploading an existing file**. Drag in **everything inside the `web` folder**: `index.html`, `sw.js`, `manifest.webmanifest`, and the whole `icons` folder. Then click **Commit changes**.
4. Go to **Settings → Pages**. Under Source choose **Deploy from a branch**, then **main** and **/ (root)**, and click **Save**.
5. Wait 1–2 minutes. Your app is at `https://<your-username>.github.io/meter-readings/`.

## Part C — Install on your phone

1. Open that GitHub address in **Chrome** on your Android phone.
2. Paste the **Web app URL** (Part A step 8) and the **API token** (Part A step 7), then tap **Connect**.
3. Tap Chrome's **⋮ → Add to Home screen → Install**. The **Meter Readings** icon appears on your home screen and opens full-screen like an app, with no address bar.
4. In the app, tap the **gear** icon and:
   - add each tenant's **WhatsApp number** as 91 followed by 10 digits
   - change the reminder day or time if you want
   - tap **Save**

   This also adds the app's link to the calendar reminders.
5. Make sure the **Google Calendar** app on your phone is signed in to the same Google account and has notifications turned on. That is where the monthly "Take Upper Meter reading" pop-up comes from.

## Test checklist

- [ ] The app opens and shows both meters with the correct last readings.
- [ ] Typing a reading shows live units and bill.
- [ ] Typing a reading with the decimal point missing (for example 84126 instead of 8412.6) shows the typo warning.
- [ ] **Review & save** shows the summary. After saving, a new row appears in that meter's log tab and in **Reading Log**.
- [ ] **Send to tenant** opens WhatsApp with the bill filled in, and the card then shows "Bill sent …".
- [ ] **Fix last reading** updates the log row and adds a note with the old value.
- [ ] Google Calendar shows "Take Upper Meter reading" on the 1st and "Take Lower Meter reading" on the 10th.

## Later changes

- **App look or behaviour:** edit the file on GitHub (open it and click the pencil icon). The phone picks it up the next time the app opens; sometimes it takes a second open.
- **Code.gs:** after editing, go to **Deploy → Manage deployments → pencil → New version → Deploy**. The URL stays the same.
- **Tenant name, rate, reminder day:** change them in the app's Settings or directly in the **Settings** tab. The Calendar reminder is only updated when you save from the app.
- **New token:** run `resetToken` in the editor, then paste the new token in the app (gear → Connection).
- **Old automation:** nothing in the new code reads the meters or talks to Tuya or CallMeBot. If `meter_reader.py` and Termux are still on your old phone, you can delete them.
