# Excel Report Generator

Turn a plain CSV into a formatted, charted Excel workbook — one command,
no spreadsheet gymnastics.

Built for the boring, recurring task every business has: someone exports a CSV,
someone else spends 40 minutes formatting it, making a summary and a chart.
This does it in under a second.

## Features

- **Auto-detects numeric columns** (prices, units, totals) vs text columns
- **Summary sheet** — row/column counts, missing values, unique counts, and
  per-column stats (count, min, max, mean, sum)
- **Formatted data sheet** — styled header, frozen top row, auto-filter,
  readable column widths, number formats
- **Automatic chart** — picks a sensible category column (fewest distinct values)
  and the most meaningful numeric column (prefers names like *revenue*, *sales*,
  *amount*, *total*, *profit*), aggregates the top 10 and renders a bar chart
- **Semicolon and tab CSV support** — auto-detects the delimiter (Excel exports
  in Europe often use `;`)
- **UTF-8 / Cyrillic safe** — reads with `utf-8-sig`
- **Overrides** — choose your own category/value columns and chart size

## Quick start

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

python report.py sample_data/sales.csv
```

Output:

```
Report written to sample_data/sales-report.xlsx
Rows: 24 | Columns: 6
Chart: Revenue by Product
```

Open the `.xlsx` — you get three sheets: **Summary**, **Data**, **Chart**.

## Usage

```bash
python report.py data.csv                          # defaults
python report.py data.csv -o reports/q1.xlsx       # custom output
python report.py data.csv --category Region --value Revenue
python report.py data.csv --top 5                  # top 5 chart categories
```

| Option | Default | Meaning |
|---|---|---|
| `input` | — | Path to the input CSV |
| `-o, --output` | `<input>-report.xlsx` | Output workbook path |
| `--category` | auto | Column used for chart categories |
| `--value` | auto | Numeric column used for chart values |
| `--top` | `10` | How many categories to chart |

## How it works

1. Reads the CSV with delimiter sniffing (`csv.Sniffer`) and UTF-8 BOM handling.
2. Classifies every column: numeric only if **all** non-empty values parse as numbers.
3. Writes a Summary sheet with column metadata and numeric statistics.
4. Writes a styled Data sheet with filters, frozen header and widths.
5. Groups rows by the chosen category, sums the value column, sorts descending,
   keeps the top N and draws a native Excel bar chart.

## Tests

```bash
python -m unittest discover -s tests -v
```

Covers numeric detection, workbook structure, delimiter sniffing, argument
validation and the default output path.

## Requirements

- Python 3.9+
- `openpyxl` (see `requirements.txt`)

## License

MIT. See [LICENSE](LICENSE).
