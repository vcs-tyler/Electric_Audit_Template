# Palm View Electric Audit Template — Setup & User Guide

This Google Sheets + Apps Script solution replaces all fragile spreadsheet formulas in the Palm View review workbook with deterministic JavaScript in [Code.gs](Code.gs), including automatic day-weighted rate blending per customer billing period, raw tariff net-of-WFFC adjustments, CARE/FERA credit logic, a `Blended Rates` audit trail, and multi-month `Summary` rollups.

---

## 1. Installation in Google Sheets

### Deploying with `clasp` (Recommended)

This repository is preconfigured for Google's [`clasp`](https://github.com/google/clasp) CLI. A `.claspignore` file ensures only `Code.gs` and `appsscript.json` are pushed to Google Apps Script (ignoring tests, docs, git files, and npm config).

1. **Authenticate `clasp` (once per machine)**:
   ```bash
   clasp login
   ```
2. **Choose Option A or Option B**:
   - **Option A — Link an existing Google Sheet's Apps Script**:
     1. Open your Google Sheet → **Extensions → Apps Script → Project Settings** and copy the **Script ID**.
     2. Copy `.clasp.json.example` to `.clasp.json` and replace `PASTE_YOUR_APPS_SCRIPT_ID_HERE` with your Script ID.
     3. Push the code:
        ```bash
        clasp push
        ```
   - **Option B — Create a brand-new bound Google Sheet + Apps Script**:
     ```bash
     npm run clasp:create
     clasp push
     ```
     *(Equivalent to `clasp create --type sheets --title "Electric Audit Template" --rootDir .` followed by `clasp push`.)*
3. Reload the Google Sheet in your browser, then run **`Electric Audit → Setup / Initialize Template`** (or **`Load Sample Data (Palm View)`**).

### Manual Copy/Paste Alternative

1. Create a new blank Google Sheet (or open your target template spreadsheet).
2. Open **Extensions → Apps Script**.
3. Delete any starter `myFunction` code in `Code.gs`, paste the entire contents of [Code.gs](Code.gs), and click **Save** (`Ctrl+S`).
4. Reload the Google Sheet tab in your browser. After a few seconds, a new **`Electric Audit`** menu appears in the top toolbar.
5. Run **`Electric Audit → Setup / Initialize Template`** and grant script permissions when prompted.
   - *(Optional)* To test immediately with representative Palm View data, run **`Electric Audit → Load Sample Data (Palm View)`**.

### Automated Deployment via GitHub Actions

This repository includes [.github/workflows/deploy-clasp.yml](.github/workflows/deploy-clasp.yml). On every push to `main` (or when triggered manually from the **Actions** tab via **Run workflow**), GitHub Actions runs `npm test` and pushes `Code.gs` and `appsscript.json` to Google Apps Script using the `APPS_SCRIPT_ID` and `CLASPRC_JSON` repository secrets.

---

## 2. Tab Reference

| Tab Name | Purpose | User Input vs. Auto-Generated |
| :--- | :--- | :--- |
| **`Summary`** | Multi-month Executive Summary comparing Property Billed, VCS Calculated, SM/MM usage, and recovery ratios, plus a `Total` row. | **Auto-generated** (do not edit manually) |
| **`Customers`** | Customer meter reads, customer `Type`/`Code`, paired tier usage/charges (`T1 Usg`/`$ DelT1`, `T2 Usg`/`$ DelT2`, `T3 Usg`/`$ DelT3`, `UG Usg`/`$ UG`), and comparison to Property Billing. | **Inputs**: `A:H` (and optional `Y`)<br>**Calculated**: `I:X` and `Z` |
| **`Rates`** | Utility tariff schedules by `Rate Change Date` and `Type`, plus global parameters in `R1:S6`. Enter **raw** `DEL1–DEL3` rates. | **User input** |
| **`Master Bills`** | Master meter bill month, total usage (`MM Usage`), and total utility charges (`Master Bill Expense`). | **User input** |
| **`Property Billed`** | Monthly property-billed totals (`Space #` blank) or per-space property billing (`Space #` filled). | **User input** |
| **`Blended Rates`** | Read-only audit log of every unique `(Month, Prev Date, Curr Date, Type, Code)` rate/blend used during the run. | **Auto-generated** |

---

## 3. Customer `Type` & `Code` Matrix

In the **`Customers`** tab, column `C` (`Type`) and column `D` (`Code`) determine the rate schedule, medical baseline allowance, WFFC exemption, and discount:

| `Type` (Col `C`) | `Code` (Col `D`) | Rate Schedule Used | Medical Baseline Added | WFFC Exempt? | Credit Discount Applied |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `Std` | *(blank)* | `Std` | `0` | No | None |
| `Std` | `M` | `Std` | `1 × Med Base` (`16.5`) | **Yes** | None |
| `Std` | `N` | `Std` | `2 × Med Base` (`33.0`) | **Yes** | None |
| `Std` | `O` | `Std` | `3 × Med Base` (`49.5`) | **Yes** | None |
| `Low` | *(blank)* | `Low` (CARE) | `0` | **Yes** | CARE (`32.5%`) |
| `Low` | `M` | `Low` (CARE) | `1 × Med Base` (`16.5`) | **Yes** | CARE (`32.5%`) |
| `Low` | `N` | `Low` (CARE) | `2 × Med Base` (`33.0`) | **Yes** | CARE (`32.5%`) |
| `Low` | `O` | `Low` (CARE) | `3 × Med Base` (`49.5`) | **Yes** | CARE (`32.5%`) |
| `Std` / `Low` | `F` | `Fera` | `0` | No | FERA (`18%`) |
| `Std` / `Low` | `G` | `Fera` | `1 × Med Base` (`16.5`) | **Yes** | FERA (`18%`) |
| `Std` / `Low` | `H` | `Fera` | `2 × Med Base` (`33.0`) | **Yes** | FERA (`18%`) |
| `Std` / `Low` | `I` | `Fera` | `3 × Med Base` (`49.5`) | **Yes** | FERA (`18%`) |

---

## 4. Key Calculation Rules Implemented in Code

1. **Dynamic Day-Weighted Rate Blending (No Manual Blend Rows)**:
   - For each customer row, the script looks up the rate schedule active on `Prev Date` and splits `[Prev Date, Curr Date)` at any `Rate Change Date` falling strictly inside the period.
   - Each segment's effective baseline (`BL + medMult × Med Base`) is computed first, and `DEL1–DEL3` are prepared per WFFC status (**raw `DEL1–DEL3`** for non-exempt accounts; **net `DEL1–DEL3 Raw - WFFC`** with `WFFC = 0` for WFFC-exempt accounts), then day-weighted across segments and rounded to `5` decimals (configurable in `Rates!S5`).
2. **Raw Delivery Rates (`DEL1–DEL3`) & `Blended Rates` Audit Tab**:
   - Enter raw utility tariff delivery rates in `Rates!D:F`.
   - On `Blended Rates`, non-exempt rows (`Std` without a medical code, `F`) display `WFFC Exempt = No`, raw blended `DEL1–DEL3`, and the blended `WFFC (In DEL)` rate. WFFC-exempt rows (`Low`, `M/N/O`, `G/H/I`) display `WFFC Exempt = Yes`, net blended `DEL1–DEL3`, and `0.00000` in `WFFC (In DEL)`.
   - `Customers` multiplies tier usage directly by `Blended Rates` `DEL1–DEL3` and omits a separate `WFFC` column so WFFC is never double-counted.
3. **PUCRF Handling & CARE/FERA Credit**:
   - `PUCRF` is calculated in the background (not displayed as a visible column in `Customers`), **excluded from `Subtotal`** (since PUCRF is already embedded in the tier rates), and **subtracted inside the CARE/FERA credit formula**:
     $$\text{Credit} = -\text{ROUND}\!\big(\text{Discount} \times (\text{Subtotal} - \text{PUCRF}),\; 2\big)$$
   - Because `PUCRF` is removed before applying the discount, it passes through undiscounted in `Subtotal + Credit`.
   - `Low` (CARE) and all Medical Baseline codes (`M`, `N`, `O`, `G`, `H`, `I`) are exempt from `WFFC`; non-medical `Std` and `F` (FERA without medical baseline) pay `WFFC` inside `DEL1–DEL3`. All FERA accounts (`F`, `G`, `H`, `I`) receive the `18%` discount.
4. **Streamlined `Customers` Columns & Currency Rounding**:
   - Tier allowances are calculated in the background, and `Customers` (`A:Z`) pairs each usage bucket with its charge (`T1 Usg / $ DelT1`, `T2 Usg / $ DelT2`, `T3 Usg / $ DelT3`, `UG Usg / $ UG`).
   - All dollar columns (`$ DelT1–3`, `$ UG`, `Basic`, `Subtotal`, `Care/FERA Credit`, `CERS`, `UUT`, `Total`, and `Difference`) use Excel-compatible half-away-from-zero rounding to `2` decimals (`Rates!S6`).
5. **Multi-Month `Summary` & `Property Billed`**:
   - Enter any mix of billing months in `Customers`, `Master Bills`, and `Property Billed`.
   - `Summary` generates one row per month in chronological order, pulls `Property Billed` from the `Property Billed` tab, sums `SM Usage` and `VCS Calculated` from `Customers`, and pulls `Master Bill Expense` and `MM Usage` from `Master Bills`.
   - If `Property Billed` includes `Space #` values, the script also populates `Customers!Y` (`Property Billing`) and `Customers!Z` (`Difference`) automatically for matching `(Month, Space #)` rows.
