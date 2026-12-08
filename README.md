# Hail schedule → BodyShop Booster

This sheet can send its hail-estimate appointments to your shop's BodyShop Booster (BSB) calendar, so BSB books other work around them. Everything runs from the **BSB** menu at the top of the sheet. The day tabs ("Tues 12-8", "Wed 12-9", …) are what gets sent. The first tab is only used to look up phone numbers.

## One-time setup (about 10 minutes, per shop workbook)

1. **Extensions → Apps Script**. Delete what's there, paste in `bsb_hail_schedule.gs`, click Save, then close that tab and reload the sheet. A **BSB** menu appears. The first time you use it, Google asks you to allow the script. Click through and allow it.
2. **File → Settings**: make sure the time zone is your shop's (Oklahoma: Central Time).
3. **BSB → Prepare day tabs**. This adds columns to the right of each day tab: Phone, Email, BSB Status, BSB Repair ID, BSB Booking ID, BSB Response, BSB Posted At, plus one hidden column. Don't rename them. You can move them.
4. **BSB → Set API key**. Paste the key your BSB admin created under *Admin → Integrations → Open API* (type "Inbound matching"). It's stored out of sight, not in any cell.
5. **BSB → List calendars**. A "BSB Calendars" tab appears with each calendar's name and ID. Copy the ID of the calendar for hail estimates.
6. **BSB → Set calendar ID**. Paste that ID.

## Daily use

1. Schedule as usual on the day tabs: a name in the **Name** column at the time slot.
2. BSB needs a **phone or email** for every customer. Type it in the **Phone** or **Email** column. The script also picks up a phone typed in the Name or NOTES cell, or written after the customer's name on the first tab ("Lee Ortiz #405-555-0142").
3. **BSB → Check rows (sends nothing)**. Each row gets a status, and a box shows the counts. Fix anything that says NEEDS PHONE OR EMAIL or BAD TIME.
4. **BSB → Send to BSB**. A box shows how many bookings will be added, moved and cancelled. Click **OK** to send or **Cancel** to stop. Nothing is sent until you click OK.

Run it as often as you like. Rows already in BSB are not sent again.

**Moving or removing someone.** Cut and paste the whole row to the new time or day tab, and their BSB booking moves. If you retype them in the new slot and delete the old one instead, BSB gets a cancellation and a new booking. Deleting a name cancels the booking in BSB. Typing a different person over a booked name cancels the old booking and books the new person. The change happens the next time you click **Send to BSB**.

**Don't** copy a row that has already been sent (copying the BSB columns too). The script will refuse to send either row until you clear the BSB columns on the copy.

## What each status means

| Status | Meaning | What to do |
|---|---|---|
| READY | Will be sent next time. | Nothing. |
| READY (placeholder email) | No phone or email. A made-up email will be used (only if your admin turned this on). | Add a real phone if you have one. |
| NEEDS PHONE OR EMAIL | Can't be sent without one. | Add a phone or email. |
| POSTED | It's on the BSB calendar. | Nothing. |
| CHANGED | Name, time or day changed since it was sent. | Click Send to BSB to update BSB. |
| TO CANCEL | Name was deleted. | Click Send to BSB to cancel it in BSB. |
| CANCELLED | Cancelled in BSB. You can book someone new in this slot. | Nothing. |
| UPDATE IN BSB BY HAND | Changed, but BSB didn't give an ID the script can use to move it. | Move it in BSB yourself, select the row, then **BSB → Mark selected rows fixed by hand**. |
| REMOVE IN BSB BY HAND | Deleted, but the script can't cancel it (same reason). | Cancel it in BSB yourself, then use **Mark selected rows fixed by hand**. |
| PAST | The time slot has passed. Not sent. | Nothing. |
| BAD TIME | The time in column A can't be read. | Fix it (e.g. "9:30 AM"). |
| ERROR 400 / 401 / 500 | BSB refused it. The reason is in BSB Response. | 401: the API key is wrong. Otherwise send the BSB Response text to whoever supports this sheet. The row is retried next time you send. |

If a send stops with "Not sent (ran out of time)", click **Send to BSB** again to finish. Nothing gets sent twice.

---
For whoever maintains the script: the code is `bsb_hail_schedule.gs`, tests and how to run them are in `test/README.md`, and the BSB API spec the script was built against is in `docs/`.
