# Test harness

Runs `bsb_hail_schedule.gs` in Node against mocked Apps Script services
(`SpreadsheetApp` with a hub and several shop workbooks, `UrlFetchApp`,
`PropertiesService`, `Utilities`, `LockService`, `MailApp`, `ScriptApp`,
`HtmlService`) and a fake BSB Open API built from the Swagger in
`docs/bsb_open_api_swagger_2026-12-08.json`. No dependencies; Node 18 or later.

The tests read a shop workbook export (`.xlsx`). It contains customer data, so
it is not in the repository (`.gitignore` blocks spreadsheets). Keep it outside
the repo and pass its path:

```bash
node test/run_tests.js "/path/to/Yukon Ranchwood - Hi-Tech Hail Schedule.xlsx"
```

or set `BSB_SAMPLE_XLSX`. Multi-shop tests use a second copy of the same
workbook as another shop. Several assertions are tied to that specific sample
(tab names, row counts, the one phone in a NOTES cell), so another shop's
workbook will fail those.

`service_test.js` tests the Node service (`service/`) end to end: it starts a
fake Google sign-in and Sheets API, a fake BSB API and a fake alert webhook on
local ports, and runs `service/sync.js` as a separate process against them, the
way GitHub Actions does. It takes the same workbook path:

```bash
node test/service_test.js "/path/to/Yukon Ranchwood - Hi-Tech Hail Schedule.xlsx"
```

Files:
- `run_tests.js`: the Apps Script tests.
- `service_test.js`: the service tests.
- `mocks.js`: Apps Script mocks and the fake BSB API.
- `xlsx.js`: a minimal .xlsx reader that produces the values Google Sheets would display.
