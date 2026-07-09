# TallyXL — Tally ERP → Excel Data Connector

TallyXL pulls live ledger data out of Tally (ERP 9 / TallyPrime) directly into Excel with a single click — no manual export, no copy-paste, no reformatting. It started as a personal Power Query connector and is being hardened into a licensed, sellable product for the Indian SME/CA market.

## Table of Contents
- [What it does](#what-it-does)
- [Architecture](#architecture)
- [Version history](#version-history)
- [Setup](#setup)
- [Troubleshooting / Diagnostics](#troubleshooting--diagnostics)
- [Commercialization plan](#commercialization-plan)
- [Roadmap](#roadmap)

## What it does

A user opens Excel, hits **Refresh**, and TallyXL:
1. Reads the target company name and date range from a `Parameters` sheet.
2. Builds a Tally-XML (TDL) request asking for ledger-level data.
3. Posts it to Tally's local HTTP server (`localhost:9000`).
4. Parses the CSV-style response Tally returns.
5. Writes clean, typed data into a `Report` sheet: Ledger Name, Ledger Group, Opening Balance (+ Dr/Cr type), Debit, Credit, Closing Balance, Balance Type (Dr/Cr).

## Architecture

Two implementations exist, representing a deliberate migration:

| | Power Query (M) | VBA |
|---|---|---|
| Files | `v1`, `v2_data_parameter_fix`, `v3_shift_fix`, `v4_opening_balance_type` | `v5_vba`, `v6_vba_debug` |
| Where logic lives | Excel's Query Editor (fully visible to any user) | A VBA module (can be password-protected) |
| IP protection | None — anyone can open and copy the M code | VBA project can be locked via *Tools → VBAProject Properties → Protection* |
| Status | Working, superseded | Current direction for the sellable product |

**Why the move to VBA:** Power Query's M code is always visible in the Query Editor, so it can't protect the connector logic. VBA can be compiled/password-protected inside the `.xlsm`, which is the first step toward a "blackboxed" product a customer can use but not freely clone.

### Request flow (both implementations)
```
Parameters sheet (Company, From Date, To Date)
        ↓
Build Tally XML/TDL request (ENVELOPE → HEADER + BODY → TDLMESSAGE)
        ↓
HTTP POST to http://localhost:9000  (Tally's ODBC/HTTP gateway)
        ↓
Raw CSV-ish text response (UTF-16, comma-delimited, trailing-comma quirk)
        ↓
Clean + parse rows → typed table
        ↓
Report sheet
```

### TDL report definition
All versions define the same custom Tally report (`MyReportLedgerBalances`) via TDL, fetching from the `Ledger` collection:
`Name, Parent, OpeningBalance, DebitTotals, CreditTotals, ClosingBalance`, with derived Dr/Cr fields computed via `$$IsDr`.

## Version history

### Power Query (M) track
- **v1** — First working version. Reads parameters as raw text, does manual `DD-MM-YYYY → yyyyMMdd` conversion via string splitting. Fetches Ledger Name, Group, Opening/Closing Balance, Debit, Credit, Balance Type.
- **v2_data_parameter_fix** — Fixes date handling: reads Excel's native date type via `ParamTable{1}[Value]` instead of parsing text, and converts with `Date.From` + `Date.ToText`. More robust against different date formats/locales.
- **v3_shift_fix** — Changes how numeric fields are emitted from Tally: instead of raw `$OpeningBalance` etc., wraps each in `if X = 0 then "0" else $$String:X`. This fixes a column-shift bug where zero-value fields were emitted as empty strings and threw off CSV column alignment.
- **v4_opening_balance_type** — Adds a genuinely new field: `FldOpeningBalanceType` (Dr/Cr for the *opening* balance, not just closing). Updates the CSV schema, column list, and type casts accordingly. This is the last/most complete Power Query version.

### VBA track (the "blackbox" rewrite)
- **v5_vba** — `TallyConnector.bas`. Full rewrite of the v4 logic in VBA:
  - `RefreshTallyData()` as the main entry point (bound to a ribbon/sheet button).
  - Builds the same XML/TDL body as a VBA string (concatenated with `vbCrLf`).
  - Uses `MSXML2.XMLHTTP.6.0` to POST to Tally instead of `Web.Contents`.
  - Custom `ParseCSVRow()` helper to split CSV lines while respecting quoted fields (handles commas inside ledger names).
  - Custom `CleanNum()` helper replicating the Power Query numeric cleanup (`1,00,000` → `100000`, `(500)` → `-500`).
  - Clears and rewrites the `Report` sheet each run, auto-fits columns, applies number formatting.
  - Wraps the Tally HTTP call in `On Error GoTo TallyNotRunning` for a friendly "Tally isn't running" message instead of a raw VBA error.
- **v6_vba_debug** — Same core `RefreshTallyData()` logic, restructured with string concatenation (`body = body & "..."`) instead of line-continuation for easier editing, plus a major addition:
  - **`DiagnoseTally()`** — a 7-step diagnostic sub for debugging failed refreshes in the field, without needing screen-share access to the user's machine:
    1. Confirms the `Parameters` sheet exists (exact name match).
    2. Shows the raw values read from B1/B2/B3 (company, from-date, to-date).
    3. Confirms date conversion to `YYYYMMDD` succeeded.
    4. Pings Tally on `localhost:9000` with a lightweight "List of Companies" request to confirm connectivity, reporting HTTP status and response length.
    5. Sends the real ledger-balances request and shows the first 300 characters of the raw response.
    6. Shows how the response splits into lines after cleanup (first 3 lines).
    7. Shows the column-by-column parse of the first data row, flagging `MISSING` columns.
  - Designed so a non-technical user (or CA firm client) can run one macro, screenshot the popups, and send them back for remote debugging — this was the actual pain point that motivated it (see Debugging notes below).

## Setup

1. Open Tally (ERP 9 or TallyPrime) with the target company loaded, **Gateway of Tally** on screen (not just the splash logo).
2. Enable Tally's HTTP/XML server: `F12 → Advanced Configuration → Client/Server` and confirm the port is `9000`.
3. In Excel:
   - `Parameters` sheet: `B1` = Company Name, `B2` = From Date, `B3` = To Date (must be real Excel date values, not text).
   - `Report` sheet: left empty, gets overwritten on each refresh.
4. Paste the VBA module (`v5_vba` or `v6_vba_debug`) into a VBA module via `Alt+F11 → Insert → Module`.
5. Wire `RefreshTallyData()` to a button/ribbon control.
6. Click Refresh.

## Troubleshooting / Diagnostics

If `RefreshTallyData()` fails or returns wrong/misaligned data, run `DiagnoseTally()` (available from v6 onward) and check, in order:
- **Step 1 fails** → the sheet isn't named exactly `Parameters`.
- **Step 3 fails** → B2/B3 contain text, not real dates.
- **Step 4 fails** → Tally isn't open, Gateway of Tally isn't on screen, or the port isn't 9000.
- **Steps 5–7** → share the popup contents; column count in Step 7 must be exactly 8. A count that's off usually means Tally's ASCII CSV export is emitting an unexpected trailing/missing comma for a zero or blank field (the same class of bug `v3_shift_fix` addressed).

Known Tally response quirks handled by the code:
- Response arrives as **UTF-16** encoded text.
- Tally appends a trailing comma before each line break — stripped via a `Replace` on `",\r\n"` / `",\n"`.
- Negative numbers are formatted as `(500)`, not `-500` — converted in `CleanNum`.
- Thousands separators use the Indian numbering style (`1,00,000`) — commas stripped before parsing.

## Commercialization plan

Captured from planning sessions (`implementationPath`, `road_map`). Not yet implemented — VBA rewrite above is Phase 1 of this plan.

**Target customer:** Small business owners and accountants running Tally ERP 9 / TallyPrime — a market Tally itself claims exceeds 7 million businesses in India.

**Value proposition:** Replace the manual "export from Tally → paste into Excel → reformat" cycle with one click. Price against time saved, not development effort.

### Phase 1 — Harden the product
- ✅ Rewrite Power Query logic in VBA (this repo's `v5`/`v6`).
- Password-protect the VBA project (`Tools → VBAProject Properties → Protection`) — stops casual cloning, not determined reverse-engineering.
- Longer-term option: package as an Excel Add-in (`.xlam`) so the logic lives outside the user's workbook entirely; further out, a compiled Office.js custom function via AppSource.
- Add a license-validation gate: `Workbook_Open` (or pre-refresh) calls a hosted `/validate` API with `{ license_key, machine_id, company_name }`; blocks refresh if invalid/expired.
  - `machine_id` obtained via WMI (`Win32_ComputerSystemProduct.UUID`) to tie a key to one machine.

### Phase 2 — Pricing & packaging
| Plan | Price | Includes |
|---|---|---|
| Basic | ₹1,999/yr | 1 company, Ledger Balances only |
| Pro | ₹4,999/yr | 3 companies, 5 report types |
| Enterprise | ₹9,999/yr | Unlimited companies, all reports, priority support |

Annual subscription (not one-time) so expiry naturally enforces renewal and funds ongoing development. Key format: `TXL{TIER}-XXXX-YYYY-ZZZZ`, generated server-side on confirmed payment.

License backend: minimal Node/Express or FastAPI service + Postgres/Supabase table (`key, plan, machine_id, company_name, buyer_email, expiry_date, is_active, created_at`), deployed on Railway/Render.

### Phase 3 — Payment & distribution
- Razorpay for India (UPI/cards/net banking, payment links, ~2% fee, no site required to start).
- Flow: Razorpay webhook → generate key → auto-email via Resend/Brevo → buyer enters key on first open.
- Delivery: a zip (`TallyXL.xlsm` + `Setup_Guide.pdf` + `README.txt`) hosted on Google Drive or Gumroad initially.

### Phase 4 — Go to market
- No paid ads initially. Direct channels: CA firms (one firm = many client companies), Tally partner/reseller network, Tally/accountant WhatsApp & Facebook groups, a short demo video showing before/after.
- Messaging: lead with the pain removed ("no exports, no copy-paste, one click refresh"), not the tech stack.

### Phase 5 — Expansion (post first 10 sales)
Additional report types as upsells/tier differentiators: Outstanding Payables/Receivables, Daybook, Stock Summary, Trial Balance, Party Ledger.

## Roadmap

- [x] v1–v4: Power Query connector, iterating on parameter handling, numeric-field shift bug, opening-balance type.
- [x] v5–v6: VBA rewrite for blackboxing, plus a field-diagnostics tool for remote debugging.
- [ ] Password-protect VBA project.
- [ ] License validator (MVP can be a simple Google Sheet + Apps Script before a real backend).
- [ ] License server (Node/Express or FastAPI + Postgres/Supabase) with `/validate` and `/activate` endpoints.
- [ ] Razorpay payment link + automated key delivery email.
- [ ] Beta with 2–3 real Tally users (discounted, e.g. ₹500–1,000) to validate before building the full licensing backend.
- [ ] Additional report types (Outstanding, Daybook, Stock Summary, Trial Balance, Party Ledger) as Pro/Enterprise upsells.
- [ ] Excel Add-in (`.xlam`) packaging for cleaner IP separation, medium-term.