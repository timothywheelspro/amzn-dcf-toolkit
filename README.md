# amzn-dcf-toolkit

A lightweight Python utility for exporting multi-tab Excel financial models to individual CSVs — built as part of an Amazon (AMZN) DCF valuation project.

## What It Does

`export_to_csv.py` takes a multi-sheet `.xlsx` workbook and exports each canonical tab to a clean, Notion-importable CSV in one command.

- Skips duplicate or draft tabs automatically
- Resolves Excel formulas to their calculated values (`data_only=True`)
- Strips blank spacer rows
- Outputs file size confirmation for each export

## Workbook Structure (Pilot: AMZN DCF)

| Tab | Contents |
|---|---|
| `AMZN_DCF` | 5-year DCF — WACC, FCF forecast, terminal value, equity bridge, sensitivity |
| `Moat_ROIC` | ROIC build from 10-K (2022–2024), invested capital, CCC note |
| `AWS_Taper` | AWS revenue taper 2025–2029 with growth decay rationale |
| `Stress_Test` | Interview pushback counters + beta sensitivity table |
| `Evaluator_Scorecard` | AI output scoring grid — 10 dimensions, Delta column, Verdict block |
| `Meet_Greet_Prep` | Interview Q&A, positioning, questions to ask, follow-up email template |

## Usage

```bash
python3 export_to_csv.py
```

Output lands in `/CSV_Export/` relative to the workbook path defined in `WORKBOOK_PATH`.

## Configuration

Edit the top of `export_to_csv.py` to point at your workbook and define which tabs to export:

```python
WORKBOOK_PATH = "/path/to/your/workbook.xlsx"
OUTPUT_DIR    = "/path/to/output/folder"

TARGET_SHEETS = [
    "AMZN_DCF",
    "Moat_ROIC",
    "AWS_Taper",
    "Stress_Test",
    "Evaluator_Scorecard",
    "Meet_Greet_Prep",
]
```

## Key Model Inputs (2024 10-K Sourced)

| Input | Value | Source |
|---|---|---|
| Effective Tax Rate | 13.52% | 2024 10-K |
| Net Debt | $36.8B | LT Debt + Finance Leases − Cash − ST Investments |
| Diluted Shares | 10.721B | 2024 10-K |
| WACC (Base) | 9.4% | CAPM: Rf 4% + β1.2 × ERP 5% |
| Terminal Growth | 2.5% | Base case |

## Scenario Outputs

| Scenario | Implied Price/Share | WACC | TV % of EV |
|---|---|---|---|
| Base | $118.70 | 9.4% | 74.0% |
| Bull | $195.26 | 8.5% | 79.4% |
| Bear | $63.99 | 10.5% | 68.5% |
| **Spread** | **$131.27** | | |

## Requirements

```
openpyxl
```

```bash
pip install openpyxl
```

## Notes

- `data_only=True` means formula cells export as their last cached value, not the formula string. Open and save the workbook in Excel at least once before exporting to ensure all formula caches are current.
- The sensitivity table (WACC × terminal growth → implied price/share) is hard-written with computed values rather than Excel Data Table references, making it portable across environments.

---

*Built as a repeatable methodology for financial model → Notion pipeline. Adaptable to any multi-tab valuation workbook.*
