# Hail schedule → BodyShop Booster

This sheet can send its hail-estimate appointments to your shop's BodyShop Booster (BSB) calendar, so BSB books other work around them. Everything runs from the **BSB** menu at the top of the sheet. The day tabs ("Tues 12-8", "Wed 12-9", …) are what gets sent. The first tab is only used to look up phone numbers.

## One-time setup (about 10 minutes, per shop workbook)

1. **Extensions → Apps Script**. Delete what's there, paste in `bsb_hail_schedule.gs`, click Save, then close that tab and reload the sheet. A **BSB** menu appears. The first time you use it, Google asks you to allow the script. Click through and allow it.
2. **File → Settings**: make sure the time zone is your shop's (Oklahoma: Central Time; Arizona: "Phoenix", not Mountain Time). A wrong time zone puts every booking at the wrong hour in BSB.
3. **BSB → Prepare day tabs**. This adds columns to the right of each day tab: Phone, Email, BSB Status, BSB Repair ID, BSB Booking ID, BSB Response, BSB Posted At, plus one hidden column. Don't rename them. You can move them.
4. **BSB → Set API key**. Paste the key your BSB admin created under *Admin → Integrations → Open API* (type "Inbound matching"). It's stored out of sight, not in any cell.
   The script talks to BSB's test system until whoever maintains it sets `ENV` at the top of the script: `PROD` for a US BSB account, `PROD_CA` for a Canadian one. The key only works with the matching setting; a mismatch shows up as 401 in the next step.
5. **BSB → List calendars**. A "BSB Calendars" tab appears with each calendar's name and ID. Copy the ID of the calendar for hail estimates.
6. **BSB → Set calendar ID**. Paste that ID.
7. **Only if the BSB calendar has time slots set up** (Configure Pattern Template in BSB; bookings fail with "calendarPatternItemId is required for a managed calendar" otherwise): in BSB, open the calendar with the browser's developer tools on the **Network** tab (F12), click the request named **calendarPatterns**, and copy its **Response** (not the Headers). Then **BSB → Load calendar slots**, paste it, and click **Save slots**. A "BSB Slots" tab lists each weekday and time. Do this again whenever the calendar's slots are changed in BSB.
8. Optional, recommended when several people edit the sheet: **BSB → Turn on automatic sync**. See below.

## Daily use

1. Schedule as usual on the day tabs: a name in the **Name** column at the time slot.
2. BSB needs a **phone or email** for every customer. Type it in the **Phone** or **Email** column. The script also picks up a phone typed in the Name or NOTES cell, or written after the customer's name on the first tab ("Lee Ortiz #405-555-0142").
3. **BSB → Check rows (sends nothing)**. Each row gets a status, and a box shows the counts. Fix anything that says NEEDS PHONE OR EMAIL or BAD TIME.
4. **BSB → Send to BSB**. A box shows how many bookings will be added, moved and cancelled. Click **OK** to send or **Cancel** to stop. Nothing is sent until you click OK.

Run it as often as you like. Rows already in BSB are not sent again.

## Changes and cancellations

Anyone can edit the day tabs as usual. On the next send, BSB is brought in line with the sheet:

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

**Don't** copy a row or duplicate a day tab that has already been sent without clearing its BSB columns. The script refuses to send rows that share a BSB Repair ID until the copy is cleared. A day tab must keep a date in its name ("12-14 Mon"); if a tab is renamed without one, its bookings stop updating and a warning says so.

## Automatic sync

**BSB → Turn on automatic sync** runs Send to BSB every 10 minutes without asking, so new appointments and changes made by anyone reach BSB on their own. Turn it on from the account that should own it; it keeps running when the sheet is closed. **BSB → Turn off automatic sync** stops it.

One safety catch: if more than 5 bookings would be cancelled in one run (for example someone deleted a whole tab by mistake), none of them are cancelled. The log tab shows **NEEDS ATTENTION**. Check the day tabs, undo the mistake if it was one, then click **BSB → Send to BSB** to confirm.

Every run, automatic or by hand, is written to the **BSB Sync Log** tab: the top line says when it last ran and what it did, the second line anything that needs a person, then one row per booking added, moved, updated or cancelled, newest first.

## What each status means

| Status | Meaning | What to do |
|---|---|---|
| READY | Will be sent next time. | Nothing. |
| READY (placeholder email) | No phone or email. A made-up email will be used (only if your admin turned this on). | Add a real phone if you have one. |
| NEEDS PHONE OR EMAIL | Can't be sent without one. | Add a phone or email. |
| POSTED | It's on the BSB calendar. | Nothing. |
| CHANGED | Name, time, day, details, phone or email changed since it was sent. | Click Send to BSB (or wait for the automatic sync). |
| TO CANCEL | Name was deleted, or NOTES says cancelled / rescheduled / no show. | Click Send to BSB (or wait for the automatic sync). |
| NOT SENT (cancel/reschedule note) | New row whose NOTES already says cancelled, rescheduled or no show. | Nothing. Remove the word if it should be booked. |
| CANCELLED | Cancelled in BSB. You can book someone new in this slot. | Nothing. |
| UPDATE IN BSB BY HAND | Changed, but BSB didn't give an ID the script can use to move it. | Move it in BSB yourself, select the row, then **BSB → Mark selected rows fixed by hand**. |
| REMOVE IN BSB BY HAND | Deleted, but the script can't cancel it (same reason). | Cancel it in BSB yourself, then use **Mark selected rows fixed by hand**. |
| PAST | The time slot has passed. Not sent. | Nothing. |
| NO BSB SLOT AT THIS TIME | The BSB calendar has no slot at that weekday and time. Not sent. | Add the slot to the calendar in BSB and load the slots again, or move the appointment. |
| BAD TIME | The time in column A can't be read. | Fix it (e.g. "9:30 AM"). |
| ERROR 400 / 401 / 500 | BSB refused it. The reason is in BSB Response. | 401: the API key is wrong. Otherwise send the BSB Response text to whoever supports this sheet. The row is retried next time you send. |

If a send stops with "Not sent (ran out of time)", click **Send to BSB** again to finish. Nothing gets sent twice.

---
For whoever maintains the script: the code is `bsb_hail_schedule.gs`, tests and how to run them are in `test/README.md`, and the BSB API spec the script was built against is in `docs/`. The hidden **BSB Registry** tab lists every booking the script has made; it is how deleted rows and tabs are found. Don't edit or delete it.
