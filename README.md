# Hail schedule → BodyShop Booster

Each shop's hail schedule workbook keeps that shop's BodyShop Booster (BSB) calendar up to date, so BSB doesn't offer customers a slot that is already booked. One central **hub** spreadsheet does the work for every shop. The shop workbooks need no script.

- **Schedulers**: read [For shop schedulers](#for-shop-schedulers).
- **Whoever runs the hub**: read [Running the hub](#running-the-hub).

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

If more than 5 bookings would be cancelled at once (for example a day tab was deleted by mistake), nothing is cancelled until whoever runs the hub confirms it.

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
| ERROR 400 / 401 / 500 | BSB refused it. The reason is in BSB Response. | Tell whoever runs the hub. It's retried on the next sync. |

The **BSB Sync Log** tab lists every booking added, moved, updated or cancelled, newest first.

---

## Running the hub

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

A run handles shops one after another and stops starting new ones after about 3½ minutes (Apps Script stops any run at 6). Shops not reached go first on the next run. Ten shops fit comfortably. Google caps a Workspace account at 6 hours of automatic runs a day; ten shops every 10 minutes use a fraction of that.

---

For whoever maintains the script: the code is `bsb_hail_schedule.gs`, tests and how to run them are in `test/README.md`, and the BSB API spec the script was built against is in `docs/`. Each shop workbook has a hidden **BSB Registry** tab listing every booking the script made there; it is how deleted rows and tabs are found. Don't edit or delete it.
