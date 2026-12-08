# Hail schedule → BodyShop Booster

Each shop's hail schedule workbook keeps that shop's BodyShop Booster (BSB) calendar up to date, so BSB doesn't offer customers a slot that is already booked. A small program (the **sync**) runs every 10 minutes on GitHub Actions, reads every shop's workbook, and sends BSB the new, changed and cancelled appointments. The shop workbooks need no script, and no Gmail or Google Workspace account runs anything: the sync signs in to Google Sheets as a *service account*, a robot identity that only sees the workbooks shared with it.

- **Schedulers**: read [For shop schedulers](#for-shop-schedulers).
- **Whoever runs the sync**: read [Running the sync](#running-the-sync).

---

## For shop schedulers

Schedule as usual on the day tabs ("Tues 12-8", "Wed 12-9", …): a name in the **Name** column at the time slot. Every few minutes BSB is brought in line with the sheet. You don't click anything.

**Add the customer's phone** in the **Phone** column. BSB needs a phone or email for every booking. A phone typed in the Name or NOTES cell, or written after the name on the first tab ("Lee Ortiz #405-555-0142"), is picked up too.

BSB treats people with the same phone or email as one customer. Two appointments with the same phone show under one name in BSB (whichever was entered last).

### Changes and cancellations

| You do this on the sheet | BSB gets |
|---|---|
| Type a name in an empty slot | A new booking |
| Move a row to another time or day tab (cut and paste the whole row) | The booking moved |
| Change vehicle, insurance or NOTES | The booking's description updated |
| Add or change the phone or email | The customer's contact details updated |
| Type a different person over a booked name | The old booking cancelled, a new one for the new person |
| Clear the name, or write **cancelled**, **rescheduled** or **no show** in NOTES | The booking cancelled |
| Delete the row, or delete the whole day tab | The booking cancelled |

To reschedule, either move the row, or write "rescheduled" in the old row's NOTES and enter the customer on the new day. Both leave one booking in BSB.

**Don't** copy a row or duplicate a day tab that has already been sent without clearing its BSB columns. The script refuses to send rows that share a BSB Repair ID until the copy is cleared. A day tab must keep a date in its name ("12-14 Mon"); if a tab is renamed without one, its bookings stop updating.

If more than 5 bookings would be cancelled at once (for example a day tab was deleted by mistake), nothing is cancelled until whoever runs the sync confirms it.

### What the BSB Status column means

| Status | Meaning | What to do |
|---|---|---|
| READY | Will be sent on the next sync. | Nothing. |
| NEEDS PHONE OR EMAIL | Can't be sent without one. | Add the phone. |
| POSTED | It's on the BSB calendar. | Nothing. |
| CHANGED | Changed since it was sent; goes out on the next sync. | Nothing. |
| TO CANCEL | Name was deleted, or NOTES says cancelled / rescheduled / no show. | Nothing. |
| NOT SENT (cancel/reschedule note) | New row whose NOTES already says cancelled, rescheduled or no show. | Remove the word if it should be booked. |
| CANCELLED | Cancelled in BSB. You can book someone new in this slot. | Nothing. |
| NO BSB SLOT AT THIS TIME | BSB's calendar has no slot at that day and time. Not sent. | Move the appointment, or ask for the slot to be added in BSB. |
| UPDATE IN BSB BY HAND | Changed, but BSB gave no ID the script can use to move it. | Move it in BSB yourself, then type **FIXED** in BSB Status. |
| REMOVE IN BSB BY HAND | Deleted, but the script can't cancel it (same reason). | Cancel it in BSB yourself, then type **FIXED** in BSB Status. |
| PAST | The time slot has passed. Not sent. | Nothing. |
| BAD TIME | The time in column A can't be read. | Fix it (e.g. "9:30 AM"). |
| ERROR 400 / 401 / 500 | BSB refused it. The reason is in BSB Response. | Tell whoever runs the sync. It's retried on the next sync. |

The **BSB Sync Log** tab lists every booking added, moved, updated or cancelled, newest first.

---

## Running the sync

### One-time setup

1. **Create a Google Cloud project and a service account.** Any Google account can do this at [console.cloud.google.com](https://console.cloud.google.com); nothing runs under that account and it costs nothing. Add a second person as project Owner (*IAM & Admin → IAM → Grant access*) so the project isn't tied to one person.
   - *APIs & Services → Library*: enable the **Google Sheets API**.
   - *IAM & Admin → Service accounts → Create service account*, e.g. `bsb-sync`. It needs no roles.
   - Open it, *Keys → Add key → Create new key → JSON*. A file downloads. Treat it like a password: it goes into a GitHub secret (step 5) and nowhere else.
2. **Share each shop workbook with the service account** as **Editor**. Its address is in the key file as `client_email` (like `bsb-sync@your-project.iam.gserviceaccount.com`). If the workbooks belong to a company Google domain that blocks sharing outside the domain, the domain admin has to allow this address.
3. **Get each shop's BSB API key** from that shop's BSB location (*Admin → Integrations → Open API*, type "Inbound matching"). A key works only in the BSB environment and region it was made in.
4. **Write the shop list**, one entry per shop:

   ```json
   {
     "shops": [
       { "name": "Yukon Ranchwood", "workbook": "https://docs.google.com/spreadsheets/d/…/edit",
         "env": "PROD", "calendarId": "", "on": false }
     ]
   }
   ```

   `env` is `PROD` (US), `PROD_CA` (Canada), or `STAGING` / `STAGING_CA` for BSB's test system. Leave `calendarId` empty and `on` false for now. This repository is public, so keep the list in the `BSB_SHOPS_JSON` secret (next step) rather than committing it as `config/shops.json`: the workbook links shouldn't be public.
5. **Add the secrets**: GitHub repo → *Settings → Secrets and variables → Actions → New repository secret*:

   | Secret | Value |
   |---|---|
   | `GOOGLE_SERVICE_ACCOUNT_JSON` | The whole key file from step 1 |
   | `BSB_API_KEYS` | `{"Yukon Ranchwood": "<key>", "Mustang": "<key>", …}`, names exactly as in the shop list |
   | `BSB_SHOPS_JSON` | The shop list from step 4 |
   | `ALERT_WEBHOOK_URL` | Optional, but without it nobody hears about problems. A Slack or Google Chat incoming-webhook address; the sync posts `{"text": "…"}` to it. |

6. **Find each calendar ID**: *Actions → BSB sync → Run workflow*, action **calendars**, shop name. The run's log lists the shop's BSB calendars. Put the right ID in the shop's `calendarId` and update the `BSB_SHOPS_JSON` secret. A 401 means the key doesn't match `env`.
7. **Calendars with time slots** ("managed" calendars; bookings fail with "calendarPatternItemId is required"): in BSB, open the calendar with the browser's developer tools on the **Network** tab (F12), click the **calendarPatterns** request, copy its **Response**, and save it in this repo as `config/slots/<calendarId>.json` (or run `node service/sync.js slots FILE`, which checks it and saves it there). Commit it. It holds the slot times and IDs, no customer data. Do it again whenever the calendar's slots are changed in BSB (BSB gives the slots new IDs).
8. **Check, then send, one shop at a time**: run the workflow with action **check** (no shop: all shops). It adds the Phone, Email and BSB columns to each workbook's day tabs, marks the rows, and sends nothing. The log shows each shop's count. Then run action **send** with the shop name and that count in **confirm**. If the sheet changed in between and the count no longer matches, nothing is sent.
9. **Turn shops on**: set `"on": true` in `BSB_SHOPS_JSON`. Scheduled runs (every 10 minutes) sync every shop that is on. Schedules run only from the default branch, so the workflow must be on `main`.

Each workbook's time zone (*File → Settings*) must be the shop's own (Arizona: "Phoenix").

### Day to day

- **Problems arrive at the alert webhook**, once each: errors from BSB, a workbook the sync can't open, cancellations held, rows with no BSB slot, bookings to fix by hand. The same problem isn't reported again until it clears and comes back.
- **The Actions tab** shows every run. Each run has a table with each shop's counts. Logs on a public repository can be read by anyone, so they hold counts only, never customer names; the details are in the alert and in each workbook's **BSB Sync Log** tab.
- **Held cancellations**: check the shop's day tabs and undo the mistake if it was one. Then run **check** for that shop and **send** with its count to confirm the rest.
- **Adding a shop**: share its workbook, add its key to `BSB_API_KEYS` and an entry to `BSB_SHOPS_JSON`, find its calendar ID, save its slots if needed, check, send, turn it on.
- **Shop workbooks that still have the old script** (Extensions → Apps Script): delete that script and its automatic sync, or the shop is synced twice.

### Limits and things to know

- **GitHub starts scheduled runs late** when it is busy, sometimes by 10 minutes or more, and now and then skips one. The calendar is brought up to date "every 10 minutes or so", not on the minute.
- **On a public repository, GitHub turns schedules off after 60 days without a commit** to the repository. It emails the repository's admins first. Turn it back on with *Actions → BSB sync → Enable workflow*.
- **On a private repository, runs use GitHub Actions minutes.** Each run is billed as at least one minute, so every 10 minutes is about 4,300 minutes a month. That is more than the 2,000 minutes included in GitHub's Free plan; check what your plan includes.
- A run handles shops one after another and stops starting new ones after about 3½ minutes; shops not reached go first on the next run. Only one run happens at a time.
- **Running it somewhere else**: any machine or scheduler with Node 18 or later can run `node service/sync.js auto` every 10 minutes with the same settings as environment variables (`BSB_SHOPS_JSON` or a `config/shops.json` file, `BSB_API_KEYS`, `GOOGLE_SERVICE_ACCOUNT_JSON` or `GOOGLE_APPLICATION_CREDENTIALS` with a path to the key file, `ALERT_WEBHOOK_URL`). Keep the `.bsb-state.json` file it writes between runs; it remembers which problems were already reported. Run `node service/sync.js` with no command for the other commands.

---

## Alternative: the Apps Script hub

The same sync can run inside a Google Sheet instead of on GitHub. It needs a shared Google Workspace account to own it, and it runs into Google's daily limits (see [Limits](#limits)). The service is the recommended setup.

### One-time setup

1. **Use a shared Google Workspace account** that won't leave (not a person's own account). It owns the hub and the automatic sync, and must have **edit** access to every shop workbook.
2. **Create the hub**: a new Google Sheet, e.g. "BSB Hail Hub". Put the script in it, either:
   - by hand: **Extensions → Apps Script**, replace `Code.gs` with `bsb_hail_schedule.gs` from this repo, save, reload the sheet; or
   - with [clasp](https://github.com/google/clasp) from this repo: copy `.clasp.json.example` to `.clasp.json`, put in the hub's script ID (Apps Script → Project Settings), then run `clasp push`. Only the script and `appsscript.json` are pushed.
3. Reload the hub. A **BSB** menu appears. Run **BSB → Set up hub** and allow the permissions Google asks for.
4. **Fill in the BSB Shops tab**, one row per shop:

   | Column | What to put |
   |---|---|
   | Shop | A short name, e.g. "Yukon Ranchwood" |
   | Workbook | Link to the shop's hail schedule workbook |
   | BSB environment | `PROD` (US), `PROD_CA` (Canada), or `STAGING` / `STAGING_CA` for BSB's test system |
   | Calendar ID | Filled in at step 6 |
   | On | `Yes` to sync this shop, `No` to leave it alone |

   The script fills in API key (set/MISSING), Last run, Last result and Needs attention.
5. **BSB → Set API key for a shop**, once per shop. Each key comes from that shop's own BSB location (*Admin → Integrations → Open API*, type "Inbound matching"). Keys are stored in the script's settings, never in a cell, so shop staff can't see them.
6. **BSB → List calendars for a shop**. The BSB Calendars tab shows the shop's calendars. Copy the right ID into the shop's Calendar ID column. A 401 here means the key doesn't match the BSB environment column.
7. **Calendars with time slots** ("managed" calendars; bookings fail with "calendarPatternItemId is required"): in BSB, open the calendar with the browser's developer tools on the **Network** tab (F12), click the **calendarPatterns** request, and copy its **Response** (not the Headers). Then **BSB → Load calendar slots**, paste, **Save slots**. Repeat for each such calendar, and again whenever its slots are changed in BSB (BSB gives the slots new IDs).
8. **BSB → Prepare shop workbooks**. Adds the Phone, Email and BSB columns to every day tab and shows each workbook's time zone. Each workbook's time zone (**File → Settings**) must be the shop's own (Arizona: "Phoenix").
9. **BSB → Check all shops (sends nothing)**, then **BSB → Send to BSB (all shops)**. The box shows what each shop will send; nothing goes until you click OK.
10. **BSB → Set alert email**, then **BSB → Turn on automatic sync** (every 10 minutes, all shops that are On).

If a shop workbook still has the old single-shop script in it (Extensions → Apps Script), delete that script and turn off its automatic sync, or the shop gets synced twice.

### Day to day

- The **BSB Shops** tab shows each shop's last run and anything that **needs attention**. The **BSB Hub Log** tab lists every action across shops, and its top lines say what the last automatic run did.
- You get **one email** when a shop develops a problem (errors from BSB, a workbook the hub can't open, cancellations held, rows with no BSB slot, bookings to fix by hand). The same problem isn't emailed again until it clears and comes back.
- **Held cancellations**: check the shop's day tabs, undo the mistake if it was one, then **BSB → Send to BSB** (or **Send to BSB (one shop)**) to confirm.
- **Adding a shop**: add a row, set its key, calendar ID and slots, run **Prepare shop workbooks**, check, send.
- **Updating the script**: `clasp push` (or paste again). The shop settings and keys are kept.

### Limits

A run handles shops one after another and stops starting new ones after about 3½ minutes (Apps Script stops any run at 6). Shops not reached go first on the next run. Google caps automatic runs at 90 minutes a day for a personal Gmail account and 6 hours for a Workspace account. Ten shops every 10 minutes is 144 runs a day; at an estimated 1 to 1½ minutes a run (not measured) that is 2½ to 3½ hours, over the Gmail cap and about half the Workspace cap. Use this only if the service above is not an option.

---

For whoever maintains the code: the sync logic is `bsb_hail_schedule.gs`. The service in `service/` runs that same file in Node: `service/model.js` stands in for a Google Sheet, `service/google.js` reads and writes it through the Sheets API, and `service/host.js` provides the Apps Script services the logic uses. Tests and how to run them are in `test/README.md`, and the BSB API spec the code was built against is in `docs/`. Each shop workbook has a hidden **BSB Registry** tab listing every booking the sync made there; it is how deleted rows and tabs are found. Don't edit or delete it.
