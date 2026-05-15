# PCI Compliance Dashboard

Open `index.html` in a browser to view the dashboard.

The dashboard is built from the CSV snapshots in `Merchant Status`. It uses the latest 90 calendar days of snapshots, ending on the newest snapshot in the folder. Current status is based on the latest snapshot, grouped by `aocDelegate`.

## Portable Install

The dashboard uses relative paths, so the whole `PCI Dashboard` folder can be copied to another location. Keep these files and folders together:

- `index.html`
- `styles.css`
- `dashboard.js`
- `dashboard-data.js`
- `Merchant Status`
- `scripts`

After moving the folder, open `index.html`. To refresh the data in the new location, run the scripts from the moved folder; they resolve paths relative to their own `scripts` directory.

## Compliance Rule

- A MID is compliant when `overallCompliance` is `true`, `validationStatus` is `VALIDATED`, `saqComplianceStatus` is `COMPLIANT`, and either `scanRequired` is `false` or `scanComplianceStatus` is `COMPLIANT`.
- The dashboard shows only these blocker badges: `SAQ Not Compliant`, `SAQ Partially Compliant`, `Scan Not Compliant`, `Validation Expired`, and `Never Validated`.
- An AOC delegate group is fully compliant when every MID in the selected scope is compliant.
- A group is partially compliant when at least one MID is compliant and at least one MID is not compliant.
- A group is not compliant when none of its scoped MIDs are compliant.
- Contact information uses `pciContactName`; if that is blank, it uses `emailAddress`.

The default scope is open MIDs. The dashboard does not use `aocApplicable` as a scope filter because subordinate MIDs can show `false` while still belonging to an AOC delegate group. The dashboard can also show every MID in the export.

## Refresh Data

After adding new merchant status CSV files, regenerate `dashboard-data.js`:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\Build-ComplianceData.ps1
```

The data build reads the latest 90 days of snapshots, so it can take several minutes.

## Embedded Chat (optional)

The dashboard includes an embedded chat panel, but **GitHub Pages cannot safely store API keys**. To use embedded chat, you must provide a **server-side proxy endpoint** that calls an LLM and returns a reply.

- **UI setting**: open “Chat settings” and set **Proxy endpoint**
- **Expected request** (`POST` JSON):
  - `message` (string)
  - `context` (object|null) – redacted dashboard context sample
- **Expected response** (`200` JSON):
  - `reply` (string)

If you don’t have a proxy endpoint, use the “Open ChatGPT” button instead.

## Custom GPT Reference Workbook

Regenerate the reference spreadsheet after rebuilding `dashboard-data.js`:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\New-GptReferenceWorkbook.ps1
```

The workbook is written to `PCI-Dashboard-GPT-Reference.xlsx` and includes dashboard metadata, summary metrics, latest AOC group rows, latest MID rows, 90-day summary trends, and 90-day group trend data for the Open MIDs and All MIDs scopes.

## 5-Day Club Status History Workbook

Generate the club status history spreadsheet from the latest five merchant status snapshots:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\New-ClubStatusHistoryWorkbook.ps1
```

The workbook is written to `5-day club status history.xlsx`. The `History` sheet has one row per club/MID, the AOC delegate in column B, the open/closed club status in column C, and the five snapshot dates in columns. Status codes are additive:

- `0` = compliant
- `1` = SAQ Not Compliant
- `2` = SAQ Partially Compliant
- `4` = Scan Not Compliant
- `8` = Validation Expired
- `16` = Never Validated

For example, `13` means `SAQ Not Compliant` + `Scan Not Compliant` + `Validation Expired`.
