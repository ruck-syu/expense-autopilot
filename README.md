# Expense Autopilot

> Turns messy monthly expense exports (Corporate Card, Reimbursements, Vendor Invoices) into a cleaned, categorised, anomaly-flagged 4-sheet Excel workbook plus an interactive Streamlit dashboard in under a second.

Expense Autopilot replaces a multi-hour manual spreadsheet workflow—merging heterogeneous `.xlsx` and `.csv` exports, normalising dates/currencies/merchants, categorising transactions, flagging policy violations, and building executive pivot summaries—with an automated, auditable **Python + Excel VBA** pipeline.

---

## Why Python + VBA?

Expense Autopilot intentionally pairs **Python** for heavy data engineering and AI orchestration with **Excel VBA** for zero-install reviewer workflows inside Microsoft Excel:

- **Python (`pandas`, `openpyxl`, `pydantic`, `streamlit`, `plotly`, Gemini / Claude)** handles config-driven ingestion ([mappings.yaml](mappings.yaml)), currency & merchant normalisation, deterministic rule matching ([rules.yaml](rules.yaml)), batched LLM categorisation with strict Pydantic schema validation, rule-based anomaly detection, formatted Excel workbook generation, and an interactive web dashboard ([app.py](app.py)).
- **Excel VBA ([vba/ExpenseHelpers.bas](vba/ExpenseHelpers.bas))** ships three macros—`ValidateRows`, `RefreshSummary`, and `AddSummaryButtons`—written in pure VBA (`Collection` and native arrays, **no** Windows-only `Scripting.Dictionary` or ActiveX controls) so it works identically on **macOS Excel and Windows Excel**. Finance reviewers can highlight missing/invalid dates, amounts, receipt IDs, or categories and recompute the `Summary` tables with live `=SUM(...)` formulas in one click inside Excel without installing Python.

---

## Architecture & Pipeline

```text
  data/*.xlsx, *.csv
          │
          ▼
   1. Ingest (src/ingest.py + mappings.yaml)
      └─ Source schema detection & canonical column mapping
          │
          ▼
   2. Normalise (src/normalise.py)
      └─ ISO dates, float amounts, FX conversion to GBP/INR, merchant cleanup
          │
          ▼
   3. Hybrid Categorisation (src/categorise.py + src/llm.py + rules.yaml)
      ├─ Pass 1: Deterministic glob/regex rules first (100% precision)
      └─ Pass 2: Unmatched rows only → batched LLM (Gemini / Claude / mock)
                 + Pydantic validation; confidence < 0.7 or invalid JSON → Needs Review
          │
          ▼
   4. Anomaly Detection (src/anomalies.py)
      └─ Rule-based flags: DUPLICATE (3-day window), OVER_LIMIT, WEEKEND, MISSING_RECEIPT
          │
          ├───────────────────────────────────────────┐
          ▼                                           ▼
   5a. Excel Report (src/report.py)           5b. Streamlit UI (app.py)
      ├─ Clean (Table, filters, cond. fmt)       ├─ KPIs & Plotly spend charts
      ├─ Needs Review (dropdown validations)     ├─ Anomaly explorer
      ├─ Summary (Category×Month, Person, Flags) ├─ Inline Needs Review & rule learning
      └─ Run Log + usage_log.csv                 └─ Formatted .xlsx download
          │
          ▼
   6. Feedback Learning Loop (`python -m src.cli learn`)
      └─ Converts human-fixed Needs Review rows into new deterministic rules in rules.yaml
```

### Repository Structure

```text
expense-autopilot/
├── README.md
├── pyproject.toml
├── requirements.txt
├── mappings.yaml              # Source-to-canonical column mappings & date formats
├── rules.yaml                 # Merchant rules (glob/regex), FX rates, policy limits
├── app.py                     # Streamlit interactive dashboard
├── usage_log.csv              # Per-run execution metrics log
├── src/
│   ├── __init__.py
│   ├── models.py              # Canonical schema, Pydantic LLM validator, RunMetadata
│   ├── ingest.py              # Multi-source Excel/CSV reader using mappings.yaml
│   ├── normalise.py           # Date, amount, currency FX, and merchant normalisation
│   ├── llm.py                 # LLM provider interface: Gemini, Claude, offline mock, none
│   ├── categorise.py          # Rules-first engine, batched LLM pass, rule learning
│   ├── anomalies.py           # Duplicate, over-limit, weekend, missing-receipt checks
│   ├── report.py              # 4-sheet openpyxl workbook writer & usage_log.csv logger
│   └── cli.py                 # `python -m src.cli run ...` & `learn ...`
├── vba/
│   ├── ExpenseHelpers.bas     # Cross-platform macOS/Windows Excel helper macros
│   └── README.md              # Macro guide & .xlsm setup instructions
├── scripts/
│   ├── make_fake_data.py      # Seeded generator: 1,500 rows + planted anomalies + eval sets
│   └── evaluate.py            # Benchmark, classification accuracy, recall, & learn-loop eval
├── data/                      # Generated Corporate Card, Reimbursements, Vendor Invoices + eval sets
├── output/                    # Generated Excel reports & eval_results.json
└── tests/
    ├── test_ingest.py
    ├── test_normalise.py
    ├── test_categorise.py
    ├── test_anomalies.py
    ├── test_report.py
    └── test_cli_e2e.py        # End-to-end CLI run/learn tests & Streamlit AppTest smoke test
```

---

## Quickstart

### 1. Environment Setup (Python >= 3.11)

Using `uv`:

```bash
uv venv .venv
source .venv/bin/activate
uv pip install -e ".[dev]"
```

Or using standard `pip`:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
```

### 2. Generate Synthetic Expense Data

Generates 1,500 realistic transactions across 3 messy source formats (`data/corporate_card.xlsx`, `data/reimbursements.xlsx`, `data/vendor_invoices.csv`) plus `data/eval_labelled_150.csv`, `data/ground_truth.csv`, and `data/planted_anomalies.json`:

```bash
python scripts/make_fake_data.py
```

### 3. Run the CLI Pipeline

Run offline using the deterministic rules engine + built-in `mock` (`heuristic-v1`) fallback classifier:

```bash
python -m src.cli run data/corporate_card.xlsx data/reimbursements.xlsx data/vendor_invoices.csv \
  --provider mock \
  --output output/expense_report.xlsx \
  --usage-log usage_log.csv
```

To use a live LLM for unmatched rows instead, set an environment variable and omit `--provider mock` (default `--provider auto` automatically picks `gemini` or `claude` when a key is present, and falls back to `mock` otherwise):

```bash
export GEMINI_API_KEY="your-gemini-key"
# or: export ANTHROPIC_API_KEY="your-anthropic-key"

python -m src.cli run data/corporate_card.xlsx data/reimbursements.xlsx data/vendor_invoices.csv
```

### 4. Review & Learn New Rules (`learn`)

1. Open `output/expense_report.xlsx` and fix the `category` (and optional `cost_centre`) dropdown values on the **`Needs Review`** sheet.
2. Save the workbook and run:

```bash
python -m src.cli learn output/expense_report.xlsx --rules rules.yaml
```

Future runs will match those merchants deterministically via `rules.yaml` without calling the LLM.

### 5. Launch the Streamlit Dashboard

```bash
streamlit run app.py
```

The dashboard auto-loads the demo dataset on startup, lets you upload `.xlsx`/`.csv` files, inspect anomaly breakdowns, edit `Needs Review` rows inline to append rules, track **% Handled by Rules** across runs, and download the 4-sheet Excel report.

### 6. Run Evaluation & Tests

```bash
python scripts/evaluate.py --provider mock
pytest -v
```

---

## 3-Step Excel `.xlsm` Workflow (VBA Helpers)

See [vba/README.md](vba/README.md) for the full guide:

1. **Import `vba/ExpenseHelpers.bas`**: Generate and open `output/expense_report.xlsx` in Microsoft Excel, open the VBA Editor (`Option + F11` on macOS, `Alt + F11` on Windows), and choose **File → Import File…** → [vba/ExpenseHelpers.bas](vba/ExpenseHelpers.bas).
2. **Add buttons & save as `.xlsm`**: Run the `AddSummaryButtons` macro (`Option + F8` / `Alt + F8`) to place **Refresh Summary** and **Validate Rows** buttons in `G1:I4` on the `Summary` sheet, then save as **Excel Macro-Enabled Workbook (`.xlsm`)**, e.g. `output/expense_autopilot_demo.xlsm`.
3. **Preserve macros on future Python runs**: Pass `--vba-template`:
   ```bash
   python -m src.cli run data/corporate_card.xlsx data/reimbursements.xlsx data/vendor_invoices.csv \
     --vba-template output/expense_autopilot_demo.xlsm \
     --output output/expense_autopilot_demo.xlsm
   ```
   `write_workbook` opens the template with `openpyxl.load_workbook(..., keep_vba=True)` and rebuilds the 4 sheets while keeping the compiled VBA project intact.

> **Why no binary `.xlsm` is shipped in git:** Microsoft Excel compiles VBA source into an opaque binary stream (`xl/vbaProject.bin`) inside `.xlsm` archives using Excel's own host compiler. `openpyxl` cannot compile `.bas` source into `vbaProject.bin`—it can only preserve an existing Excel-compiled VBA project—so no synthetic binary `.xlsm` is fabricated or committed.

---

## Evaluation Results

All tool measurements below come directly from [output/eval_results.json](output/eval_results.json), generated by `python scripts/evaluate.py --provider mock` on the 1,500-row synthetic dataset.

### 150-Row Labelled Categorisation Accuracy

| Bucket | Correct / Total | Accuracy | Notes |
| --- | ---: | ---: | --- |
| Deterministic Rules (`rules.yaml`) | `90 / 90` | **100.00%** | Exact glob/regex matches never hit the LLM |
| Unmatched Classifier (`mock` / `heuristic-v1`) | `40 / 50` | **80.00%** | Evaluated using the offline `mock` (`heuristic-v1`) fallback provider rather than live Gemini/Claude API |
| Ambiguous Routing | `10 / 10` | **100.00%** | Correctly routed to `Needs Review` |
| **Combined Accuracy** | **`140 / 150`** | **93.33%** | Across all 150 labelled evaluation rows |

### Planted Anomaly Detection (1,500-Row Run)

| Anomaly Type | Found / Expected | Recall | Precision | False Positives |
| --- | ---: | ---: | ---: | ---: |
| `DUPLICATE` (same merchant & amount within 3 days) | `25 / 25` | **100.0%** | **100.0%** | `0` |
| `OVER_LIMIT` (exceeds category GBP policy cap) | `29 / 30` | **96.67%** | **96.67%** | `1` |
| `WEEKEND` (Saturday/Sunday transactions) | `40 / 40` | **100.0%** | **100.0%** | `0` |
| `MISSING_RECEIPT` (blank or placeholder receipt ID) | `50 / 50` | **100.0%** | **100.0%** | `0` |
| **Overall** | **`144 / 145`** | **99.31%** | **99.31%** | **`1`** |

*Note on `OVER_LIMIT` (`29/30` = `96.67%`):* Because `OVER_LIMIT` evaluates category-specific GBP thresholds (`policy_limits_gbp` in `rules.yaml`), the anomaly detector itself achieves `30/30` recall on ground-truth categories; the 1 variance demonstrates how upstream mis-categorisation by the offline `mock` classifier shifts a row's applicable policy limit.

### Learning Loop (`learn`)

- **Run 1:** `1,143 / 1,500` rows (**76.20%**) matched deterministically by rules; `98` rows in `Needs Review`.
- **Reviewer Fixes & Learning:** Fixing `38` non-ambiguous rows in `Needs Review` learned **`7` new rules** (`Docusign Esignature`, `Clearwave Wireless`, `Monogram Print Shop`, `Harbourview Auditors`, `Harbourview Residence`, `Brightspark Creative`, `Fiberlink Carrier`).
- **Run 2:** `1,181 / 1,500` rows (**78.73%**) matched by rules; `60` rows remaining in `Needs Review`.

### Time Saved (1,500 Rows Across 3 Sources)

Manual timings below are an **estimated manual baseline** for copying, normalising, categorising, policy-checking, and building pivot summaries across 1,500 rows (users can benchmark their own manual run on `data/`). Tool timings are **real measured runtimes** from `output/eval_results.json`:

| Step | Estimated Manual Baseline | Measured Tool Time |
| --- | ---: | ---: |
| Merge + clean 3 files (`corporate_card.xlsx`, `reimbursements.xlsx`, `vendor_invoices.csv`) | `~45 min` | `0.11 s` |
| Categorise ~1,500 rows (rules + unmatched pass) | `~90 min` | `0.29 s` |
| Anomaly checks + build 4-sheet summary workbook | `~20 min` | `0.44 s` |
| **Total End-to-End** | **`~155 min`** | **`0.84 s`** |

---

## Resume Bullets

- Built an expense-automation tool (Python, pandas, openpyxl) that merges messy Excel and CSV exports from 3 sources into a categorised, policy-checked 4-sheet workbook, cutting an estimated ~155-minute manual workflow to **0.84 seconds** across 1,500 transactions.
- Used deterministic rules first and an LLM interface (Gemini/Claude with Pydantic schema validation and confidence-threshold review routing) only for unmatched rows; achieved **93.3% combined accuracy** (`140/150` on a labelled evaluation set with the offline `mock` classifier; **100% deterministic rule accuracy** on `90/90` known merchants), **99.3% planted anomaly recall** (`144/145`), and a `--learn` feedback loop that grew rule coverage from `76.2%` to `78.7%`.
- Added an interactive Streamlit dashboard (spend KPIs, Plotly charts, inline `Needs Review` rule editor, and `.xlsx` export) and a cross-platform VBA helper module (`vba/ExpenseHelpers.bas`) so non-technical reviewers can validate rows and refresh summaries inside Excel.
