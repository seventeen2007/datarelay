# DataRelay

**Sales data cleanup and reporting, with an explicit reconciliation trail.**

DataRelay is an offline Python command-line application for small-business sales administration. It accepts a CSV or Excel worksheet, normalizes supported dates, quantities and Indonesian rupiah values, validates every record and produces a clean workbook, a complete row-level audit, and a responsive HTML report.

This is an independent portfolio project. All example records and screenshots are fictional, not client work.

![DataRelay generated dashboard](docs/dashboard-hero.png)

[Full report screenshot](docs/dashboard.png) · [Mobile screenshot](docs/mobile.png) · [Workbook overview](docs/workbook-overview-1.png) · [Clean data](docs/workbook-clean-7.png) · [Audit view](docs/workbook-audit-8.png)

## Run locally

Python 3.12 was used in verification. The only runtime dependency is openpyxl and its XML dependency. Once dependencies are available, the application works entirely offline without API tokens, accounts, databases or web services. If they are already installed in your Python environment, skip the install step.

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m datarelay examples/synthetic_sales.csv --date-format dmy --output-dir run-csv
python -m datarelay examples/synthetic_sales.xlsx --date-format dmy --sheet Sales --output-dir run-xlsx
```

Windows activation: `.venv\Scripts\activate`.

Open `run-csv/report.html` in a browser. Use `run-csv/clean_sales.xlsx` in a spreadsheet editor and inspect `run-csv/audit.csv` for the complete original parsed field mapping. The output directory must be new and its parent must already exist; DataRelay never overwrites an existing output folder or changes your source file.

### Input contract

The first record is the header. CSV must be UTF-8 with a comma delimiter (optional BOM); choose one explicit sheet with `--sheet` if an XLSX has multiple sheets. Header aliases are recognized case-insensitively and after spaces/punctuation are normalized.

| Canonical column | Required | Accepted / meaning |
|---|---|---|
| `record_id` | Yes | Unique sale-line ID, 1–80 ASCII letters/digits/dot/underscore/colon/slash/hyphen; use text cells for leading zeros |
| `sale_date` | Yes | ISO calendar date (YYYY-MM-DD), or DMY/MDY only via explicit option; real Excel dates accepted |
| `product` | Yes | Nonblank product name, 120 chars max |
| `quantity` | Yes | Whole positive units (1–100,000) |
| `unit_price` | Yes | Whole IDR, up to 1,000,000,000 |
| `discount` | No | Total discount for the entire line, not percentage or per-unit; blank defaults to 0 |
| `currency` | No | IDR only; absent/blank uses IDR |
| `category` | No | Blank becomes Uncategorized |
| `branch` | No | Blank becomes Unspecified |

For example, Indonesian headers `ID Transaksi,Tanggal,Produk,Jumlah,Harga Satuan,Diskon` are accepted.

**Money rules:** `Rp 12.500`, `IDR 12,500.00`, `12.500,00` and `12500` all normalize to 12,500 IDR. Period or comma is a grouping mark only when the grouping is valid; a decimal suffix must be exactly zero. Nonzero fractions, negative values, foreign currency and malformed grouping are held for review. Gross = quantity × unit price; net = gross − discount. Maximum gross line value is 10,000,000,000 IDR; bounded rows keep aggregate integers within Excel's 15-digit precision limit. DataRelay doesn't calculate profit, taxes or bank receipts.

**Dates:** ISO is valid in every mode. `--date-format iso` is the default and rejects non-ISO numeric dates. `dmy` and `mdy` allow slash or hyphen dates in that explicit sequence. The tool does not infer date order. Weekly periods start Monday, including ISO week/year boundaries. Months use calendar year-month.

**Duplicates:** IDs are compared case-insensitively. All occurrences of a duplicated ID are excluded from accepted totals (even when one is otherwise valid); review them in source and rerun. Product/category/branch names are trimmed and internal whitespace collapsed but differently spelled names are not merged or guessed. Unknown source columns are retained in audit, never used for calculations. Formula expressions in mapped fields are flagged rather than evaluated. Worksheet links are not resolved.

## Outputs

- `clean_sales.xlsx`: editable nine-tab workbook with overview, weekly/monthly/product/category/branch recaps, accepted normalized rows, full source-row audit, and a refresh guide. Each recap is a **fixed numerical snapshot** computed by the Python pipeline. Editing the workbook does not recalculate it.
- `audit.csv`: every parsed CSV record or worksheet data row, ACCEPTED/REVIEW status, explicit issues, normalized ID where available, and JSON mapping for the original parsed fields, including unknown/extra/missing positions. The raw mapping represents parsed values, not Excel cell formatting or the original file bytes.
- `report.html`: standalone responsive, printable summary; no remote assets or scripts. Shows accepted-only KPIs, review counts, leading products, weekly/monthly/category/branch recaps.
- `summary.json`: machine-readable totals, period breakdowns and issue counts for downstream integrations.

To review a report: confirm **source = accepted + review**, list all REVIEW rows, fix issues in a copy of the original input, rerun with a new output path. Never treat flagged rows as silently discarded. A review count of zero only indicates these explicit rules passed, not that source data is factually correct.

Output strings are written as literal Excel strings; formula-like data is never turned into a formula. Text is HTML-escaped. CSV-facing strings are protected against common spreadsheet formula prefixes; the audit's JSON array begins with a literal bracket. File-level errors fail without producing a partial report. Limits: 30 MiB input, 30,000 data rows, 64 columns, 5,000 chars per cell, 150 MiB expanded XLSX. Trailing spreadsheet formatting beyond limits should be removed in a source copy before rerunning.

### Return codes

| Exit | Meaning |
|---|---|
| 0 | Exported successfully; review rows may exist, see the report |
| 2 | Input/output/file-level error or incorrect arguments; no new partial report |
| 3 | `--strict` selected and one or more review rows; outputs still produced for inspection |

Use `--strict` in recurring reporting to catch data exceptions rather than silently treating a run as clean.

## Synthetic demo and evidence

The CSV example covers December 2025 through February 2026, with deliberate duplicates, unsupported currency, invalid dates/amounts and malformed rows.

Actual CLI run: **45 records / 36 accepted / 9 review, 106 units, gross IDR 1,831,000, discounts IDR 6,000, net IDR 1,825,000.** The XLSX example adds a real Excel date and a formula to review: **47 records / 37 accepted / 10 review, net IDR 1,861,000.**

Source fixtures can be rebuilt with `python examples/generate_demo.py`. `examples/output/` contains the genuine generated CSV example report, workbook, audit and JSON. Only synthetic data is included.

## Test suite

```bash
python -m unittest discover -s tests -v
```

Verified on Linux/Python 3.12.16, openpyxl 3.1.5: **11 tests passed**, including actual CLI subprocess execution, date/money/quantity boundaries, duplicate quarantine, wrong header/width, empty and malformed inputs, multi-sheet selection, XLSX formula rejection, output audit completeness, spreadsheet formula safety, HTML escaping, exact weekly/monthly totals and non-overwrite behavior.

A generated 10,000-row CSV completed in 17.9 seconds on the test computer (about 143 MB peak resident memory), and all 10,000 rows and IDR 29,500,000 net reconciled. This is a reproducible synthetic smoke result, not a production capacity guarantee.

Both sample input formats were run through the actual CLI; every accepted total was independently reconciled against the reopened workbook, audit CSV and JSON across all groupings. Chromium verified the generated HTML at 1440, 768, 390 and 360px, with zero external requests or document overflow (wide tables scroll inside their region). Every workbook tab was visually checked using a temporary formatted LibreOffice preview, not physical Microsoft Excel. Screenshots are from those actual outputs.

## Structure

```
datarelay/core.py       Input reading, normalization, validation, summaries
datarelay/output.py     XLSX, CSV, HTML and JSON report generation
datarelay/__main__.py   CLI, argument validation, output directory and exit status
tests/test_datarelay.py Automated unit, integration and CLI regression tests
examples/              Original synthetic examples and generated report
docs/                  Authentic report and workbook screenshots
```

## Scope and limitations

A local operational reporting utility, not accounting, tax, banking or payroll software. It does not handle negative quantities/returns, non-IDR conversion, fractional quantities, multiple worksheet consolidation, deduplication decisions, fuzzy matching or real-time integration. It doesn't auto-email, upload or track customer data. Input and output files are local; use an authorized secure machine and review data before sharing. Workbooks can contain sensitive raw fields because the purpose is traceability; do not distribute them without the data owner's approval.

Microsoft Excel, Google Sheets import, physical Android/Termux, load testing at the maximum input limit and external security audit were not verified. The workflow is deliberately deterministic; if requirements differ, update the schema/rules and tests.

License: MIT.
