# RMO MUSync — Project Handoff

> Use this document to onboard a new Antigravity conversation after moving this folder into its own standalone workspace.

## 1. Project Overview
- **App Name:** RMO MUSync *(formerly "RM Mgmt Updates" / "RM Monthly Checklist")*
- **Stack:** Google Apps Script Web App (`Code.js` backend + `Index.html` single-file frontend using vanilla JS and inline CSS/SVG)
- **Git Repository:** `https://github.com/vcs-tyler/RMO_MUSync.git` (branch `main`, tracked directly inside this folder's `.git`, separate from `Rate_Review.git`)
- **Active Project Files:**
  - `Code.js` — Apps Script backend (`doGet`, configurable database URL via `ScriptProperties`, spreadsheet data aggregation, `Summary` sync/sorting, update/reset handlers, `onOpen` menu, `onEdit` trigger)
  - `Index.html` — Web App UI (branding, settings modal, global search, filter drawer, status tabs, property cards, red/green utility chips)
  - *(Convention: Keep all backend code in `Code.js` only; do **not** create a duplicate `Code.gs`.)*

---

## 2. Google Spreadsheet Architecture

The backend reads directly from **`RMO Util Data`** and **`Retired MGMTs`** and writes status tracking to **`Summary`** (also matches `Summary Sheet`), targeting either the configured database URL in `ScriptProperties` (`DATABASE_SPREADSHEET_URL`) or the active bound spreadsheet. The legacy `Rates Checklist` middle-man sheet is no longer required.

### `RMO Util Data` (Master Utility Data)
Header-resolved columns in `getUtilDataColumnMap()` (with column-index fallbacks):
- `REC#` (Col A) — Account number used by `Locations` mapping
- `RM ACCT` (Col B) — Property Management name
- `TRGT` (Col C) — Target / Earliest Prd By Date (`12`, `14`, `16`, `18`, `20`, `22`, `24`, `26`, etc.)
- `ELE CO` (Col E) — Electric utility company
- `CCA INFO` (Col F) — CCA name
- `ELE ZONE` (Col G) — Electric zone
- `GAS CO` (Col H) — Gas utility company
- `GAS ZONE` (Col I) — Gas zone
- `GAS BTU` (Col J) — Gas BTU code
- *(Other columns present in sheet: `FILENAME` Col D, `WTR CO` Col K, `SEWR INFO` Col L, `GRPNG` Col M — not currently displayed in the Web App.)*

### `Locations` (Per-Account Sub-Location Mapping)
Header-resolved columns in `getLocationsColumnMap()` (`getOrCreateLocationsSheet()` auto-creates the tab with `['Account', 'Location', 'RM Acct']` headers when adding a custom location):
- `Account` (Col A) — `REC#` account number(s) assigned to the custom location
- `Location` (Col B) — Custom location name (e.g., `Thegrove`)
- `RM Acct` (Col C) — Property Management name attached to the account (populated automatically on add/rename)

### `Retired MGMTs` (Exclusion List)
- `getRetiredColumnMap()` resolves `Retired` (Col A) and `Month Retired` (Col B). `getRetiredMgmtSet()` automatically excludes any listed management account (e.g., `FOURWARD`) from aggregation, cards, and `Summary` sync without deleting historical rows from `RMO Util Data`. `Month Retired` stores real `Date` values normalized to the 1st of the month (e.g. `12/1/2026` formatted as `mmmyy` to display `Dec26`) and is sorted **Oldest $\rightarrow$ Newest** (e.g., `Jun23` $\rightarrow$ `Jan27`).

### `Summary` (Monthly Tracking Sheet)
Header-resolved columns in `getSummaryColumnMap()`:
- `Month` (Col A) — Cell `A2` holds the native formatted month date (e.g., `Dec26`). `syncAndSortSummarySheet()` intentionally skips clearing/writing the `Month` column so `A2` formatting/value is preserved untouched.
- `Property Mgmt` (Col B)
- `Status` (Col C) — `"To Be Updated"` (`#f4cccc`), `"Partially Completed"` (`#fce5cd`), or `"Completed"` (`#d9ead3`)
- `Updated` (Col D) — Comma-separated completed utility chips (`#d9ead3` when non-empty)
- `To Be Updated` (Col E) — Comma-separated pending utility chips (`#f4cccc` when non-empty)

---

## 3. Implemented Backend Behavior (`Code.js`)

1. **Direct Aggregation (`aggregateUtilData`)**:
   - Groups all active `RMO Util Data` rows by `RM ACCT`, skipping blank `RM ACCT` and `Retired MGMTs`.
   - Ignores `"CLEAR"` placeholders (`isValidUtilValue`) across utility companies, CCAs, zones, and BTUs.
   - `normalizeGasZoneValue()` strips trailing `"L"` from Gas Zones (e.g., `Z2L` $\rightarrow$ `Z2`, `X L` $\rightarrow$ `X`) and bypasses Zone `"L"` completely for `SDG&E GAS`.
   - Builds both management-wide totals and per-location sub-buckets (`Default` holds unassigned `REC#` rows; custom locations hold their assigned `REC#` rows from `Locations`).
   - Computes `MIN(TRGT)` per bucket for `earliestPrdDate`.
   - Builds `allOptions` (selectable chip list) from unique `ELE CO`, `CCA INFO`, and `GAS CO` values ordered alphabetically within Electric $\rightarrow$ CCA $\rightarrow$ Gas.
   - Formats grouped card strings via `formatCompanyAttributeMap(..., true)` (company prefixes sorted A–Z, values sorted naturally/chronologically via `naturalSort`):
     - `ccas`: Grouped by `ELE CO` (e.g., `PG&E ELE: AVACE-18, CCCE-18 and SOCAL ELE: CCCES-21, CPA GRN`), with fallback for any CCA lacking a valid `ELE CO`.
     - `electricZones`: Grouped by `ELE CO`.
     - `gasZones` / `gasBtus`: Grouped by `GAS CO`.
   - Formats `eleCompanies` and `gas` as A–Z comma-separated lists.
2. **Dynamic Sync & Dual Sorting (`syncAndSortSummarySheet`, `getSheetData`)**:
   - Sorts all active accounts by **Earliest Prd (`TRGT`) numeric ascending**, then **`Property Mgmt` A–Z**.
   - Preserves existing progress on `Summary`, reconciles added or removed utilities from `RMO Util Data` (recalculating `Status`, removing conflicting conditional formatting on `Status`/`Updated`/`To Be Updated`, and applying matching cell fills), and initializes brand-new accounts cleanly in their sorted row position.
   - When a management has custom locations, per-location chip progress is persisted in `ScriptProperties` (`LOC_PROGRESS_<spreadsheetId>`) and rolled up by `computeManagementRollupFromLocations()` so a shared utility only moves to `Summary.Updated` once every location containing it has completed it.
3. **Spreadsheet UI & Triggers (`onOpen`, `onEdit`)**:
   - `onOpen()` adds the **`RMO MUSync Checklist`** custom menu (`Sync & Sort Summary Sheet`, `Sort Retired MGMTs (Oldest -> Newest)`, `Import CSV to RMO Util Data`, `Clear RMO Util Data`, `Reset All Accounts`).
   - `importCsvToUtilData()` matches CSV columns to `RMO Util Data` Row 1 headers by header name (order-independent), optionally clears rows `2+` before writing, and re-syncs `Summary` (dialog includes export instructions tooltip). `clearUtilDataRows()` clears rows `2+` while keeping Row 1 headers intact. Both functions (plus Web App wrappers `runSyncAndSortSummary()` and `runSortRetiredMgmts()`) resolve `getTargetSpreadsheet()` and run `ensureRequiredDatabaseSheets()`.
   - `onEdit(e)` automatically re-syncs `Summary` when edits occur in `RMO Util Data` (row $\ge 2$, col $\le 10$), `Retired MGMTs` (row $\ge 2$), or `Locations` (row $\ge 2$).
4. **Account Rename, Retire/Unretire & Locations (`renamePropertyAccount`, `retirePropertyAccount`, `getRetiredAccounts`, `unretirePropertyAccount`, `saveLocationMapping`, `addLocationMapping`, `deleteLocationMapping`)**:
   - `renamePropertyAccount()` renames the account in UPPERCASE across all matching `RM ACCT` rows in `RMO Util Data`, updates `Summary`, and migrates per-location progress.
   - `retirePropertyAccount()` adds the UPPERCASE account and `Summary!A2`'s evaluated month normalized to the 1st of that month as a real `Date` (`01/01/2027` formatted `mmmyy` to display `Jan27`) to `Retired MGMTs`, sorts `Month Retired` Oldest $\rightarrow$ Newest (`sortRetiredMgmtSheet`), and re-syncs `Summary`.
   - `getRetiredAccounts()` & `unretirePropertyAccount()` power the Settings **Manage Retired Accounts** modal so retired accounts can be restored cleanly.
   - `saveLocationMapping()` (with `addLocationMapping()` wrapper) & `deleteLocationMapping()` validate `REC#`s against `RMO Util Data`, add/edit/remove rows in `Locations`, support adding/removing `REC#`s or renaming an existing location (migrating per-location progress), protect `Default` from deletion/modification, and re-sync `Summary`.
5. **Configurable Database URL & Schema Auto-Setup (`getTargetSpreadsheet`, `getAppSettings`, `saveDatabaseUrl`, `ensureRequiredDatabaseSheets`)**:
   - Reads/writes `DATABASE_SPREADSHEET_URL` in `PropertiesService.getScriptProperties()`.
   - `ensureRequiredDatabaseSheets()` runs on URL save and `getSheetData()` to verify `Summary`, `RMO Util Data`, `Retired MGMTs`, and `Locations`, auto-creating any missing tab with bold Row 1 headers (plus `Summary!A2` `=EOMONTH(TODAY(),1)` formatted `mmmyy` and removing empty `Sheet1` on blank sheets).

---

## 4. Implemented Frontend Behavior (`Index.html`)

- **Branding, Settings & Window Title:** Header displays the inline `38×38` Tri-Tone MU Sync SVG logo (`#0f2744` $\rightarrow$ `#1d4ed8` gradient, white `M`, sky-blue `U`, green sync arrow) next to **RMO MUSync**, plus a Settings gear button that opens the Settings modal (Database Spreadsheet URL, **Database Template** `Download .xlsx` / `Copy to My Drive` links pointing to master template `1F-KjPyq_AC2D8zeEk4xbdiJS7hqR8hDzAdwh0xjF-Hg` also backed up in [RMO MUSync Template.xlsx](file:///c:/Users/Tyler%20E/Desktop/RMO%20MUSync/RMO%20MUSync%20Template.xlsx), and **Manage Retired Accounts** button to view/unretire accounts). `doGet()` sets `.setTitle('RMO MUSync')`.
- **Search & `Filters` Drawer:**
  - Global full-text search across all card metadata and chips.
  - Dropdown filters for Electric Company, company-dependent `CCA'S`, Gas Company, company-dependent Electric Zones, company-dependent Gas Zones, company-dependent Gas BTUs, plus `TGT (Earliest Prd)` multi-select pills (with exact token matching).
  - Toolbar **`Data Tools`** button (replacing `Reset All Accounts` on the main toolbar for zero net extra buttons) opens a compact `460px` **Data Management** modal featuring drag-and-drop CSV upload (with the fP export instructions `(i)` tooltip, clear-before-import and sync-after checkboxes), a 2-column **Maintenance** grid (**Sync & Sort Summary**, **Sort Retired MGMTs**), and a stacked **Danger Zone** containing **Reset All Accounts** and **Clear RMO Util Data** (each with confirmation modals).
- **Status Tabs (`All`, `To Be Updated`, `Partially Completed`, `Completed`):**
  - Filtering uses **saved** snapshots (`savedUpdated`, `savedToBeUpdated`, `status`) so cards stay in place while checking/unchecking chips until **Save** or **Complete All** is clicked.
  - Color coding: `To Be Updated` (red text / pastel red active), `Partially Completed` (yellowish-orange text / pastel yellowish-orange active), `Completed` (green text / pastel green active).
- **Cards & Chips:**
  - Card header includes inline SVG **pencil (Rename)** and **trash (Retire)** buttons next to the account title, a centered **Location** dropdown (`Default (XX/ZZ)`, custom locations `(XX/ZZ)`, `+ Add / Edit Location`, `- Delete Location`), and status/Earliest Prd badges.
  - Selecting a Location scopes the card's 6 utility boxes, `Earliest Prd`, and chips to that location's `REC#` rows while keeping `Summary` synced at the management level.
  - Pending chips start **red** (`.pill.pending`); checked chips turn **green** (`.pill.completed`).
  - Footer bar: inline `Reset` (enabled when selections or saved progress exist; resets chips and persists to `Summary` if previously saved), `Save` (enabled when at least one chip is selected and unsaved changes exist), and `Complete All` (auto-saves directly to `Summary`; displays `Completed` and becomes disabled once completed, requiring `Reset` to clear selections).
  - 6 utility info boxes (`ELE COMPANIES`, `CCA'S`, `ELECTRIC ZONES`, `GAS COMPANIES`, `GAS ZONES`, `GAS BTUS`), all alphabetized and naturally sorted.

---

## 5. Deployment & Workflow Notes

- **Apps Script Automated Deployment (`.github/workflows/deploy-apps-script.yml`):** Pushing changes on `main` to `Code.js` (mapped to `Code` in Apps Script), `Index.html`, or `appsscript.json` triggers `@google/clasp` (`clasp push --force` + `clasp deploy --deploymentId ...`) to update the existing Web App `/exec` deployment in-place. Requires GitHub repository secrets `CLASPRC_JSON`, `APPS_SCRIPT_ID`, and `APPS_SCRIPT_DEPLOYMENT_ID` (plus enabling the Google Apps Script API at `https://script.google.com/home/usersettings`).
- **Git Repository:** Tracked on `origin/main` (`https://github.com/vcs-tyler/RMO_MUSync.git`), with `.claspignore` limiting `clasp` pushes to `Code.js`, `Index.html`, and `appsscript.json`.
