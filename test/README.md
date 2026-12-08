# Test harness

Runs `bsb_hail_schedule.gs` in Node against mocked Apps Script services
(`SpreadsheetApp`, `UrlFetchApp`, `PropertiesService`, `Utilities`,
`LockService`) and a fake BSB Open API built from the Swagger in
`docs/bsb_open_api_swagger_2026-12-08.json`. No dependencies; Node 18 or later.

The tests read a shop workbook export (`.xlsx`). It contains customer data, so
it is not in the repository (`.gitignore` blocks spreadsheets). Keep it outside
the repo and pass its path:

```bash
node test/run_tests.js "/path/to/Yukon Ranchwood - Hi-Tech Hail Schedule.xlsx"
```

or set `BSB_SAMPLE_XLSX`. Several assertions are tied to that specific sample
(tab names, row counts, the one phone in a NOTES cell), so another shop's
workbook will fail those.

Files:
- `run_tests.js`: the tests.
- `mocks.js`: Apps Script mocks and the fake BSB API.
- `xlsx.js`: a minimal .xlsx reader that produces the values Google Sheets would display.
