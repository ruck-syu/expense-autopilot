# Expense Autopilot — VBA Helpers Guide

This directory contains [ExpenseHelpers.bas](ExpenseHelpers.bas) (`vba/ExpenseHelpers.bas`), a cross-platform VBA module (macOS Excel & Windows Excel compatible — uses pure VBA `Collection` and arrays with zero `Scripting.Dictionary` dependencies) providing:

- **`ValidateRows`** — Highlights missing/invalid dates, non-positive amounts, missing/placeholder receipt IDs (`N/A`, `NONE`, `-`), and blank categories on the `Clean` sheet.
- **`RefreshSummary`** — Recomputes the *Spend by Category × Month*, *Spend by Person*, and *Anomaly Breakdown* tables on the `Summary` sheet with live `=SUM(...)` formulas and updates the `"Last Refreshed"` timestamp.
- **`AddSummaryButtons`** — Idempotently places `Refresh Summary` and `Validate Rows` Form Control buttons inside the top-right `G1:I4` callout box on `Summary`.

---

## 3-Step Setup (macOS & Windows Excel)

1. **Generate and open the report, then import `vba/ExpenseHelpers.bas`:**
   - Generate `output/expense_report.xlsx` and open it in Microsoft Excel.
   - Open the VBA Editor (`Option + F11` on macOS, `Alt + F11` on Windows).
   - Go to **File → Import File…** and select `vba/ExpenseHelpers.bas`.

2. **Place the buttons and save as `.xlsm`:**
   - Run the `AddSummaryButtons` macro (via **Developer → Macros**, `Option + F8` / `Alt + F8`, or the VBA Immediate Window).
   - Save the workbook as **Excel Macro-Enabled Workbook (`.xlsm`)**, e.g. `output/expense_autopilot_demo.xlsm`.

3. **Reuse the `.xlsm` template on future Python runs:**
   - Pass `--vba-template output/expense_autopilot_demo.xlsm` when running Expense Autopilot:
     ```bash
     python -m src.cli run --vba-template output/expense_autopilot_demo.xlsm
     ```
   - `write_workbook` loads the template with `openpyxl.load_workbook(..., keep_vba=True)` and rebuilds the 4 sheets (`Clean`, `Needs Review`, `Summary`, `Run Log`) while keeping the compiled VBA project intact.

---

## Why No Pre-Built `.xlsm` Binary Is Committed

Microsoft Excel compiles VBA source code into an opaque binary stream (`xl/vbaProject.bin`) inside `.xlsm` archives using Excel's own VBA host compiler. Generating a synthetic `vbaProject.bin` outside Excel is unsupported and fragile, and `openpyxl` cannot compile `.bas` source text into `vbaProject.bin`—it can only **preserve** an existing Excel-created VBA project when opening a template via `keep_vba=True`. Importing `vba/ExpenseHelpers.bas` once in Excel produces a valid, signed/clean `.xlsm` template that future runs preserve automatically.
