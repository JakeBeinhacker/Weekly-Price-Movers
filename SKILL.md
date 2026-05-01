# Portfolio Price Buckets — Weekly Analysis Skill

## Description
Generates a professionally formatted Excel workbook with weekly price bucket analysis for loan/credit portfolios. Reads an input Excel file containing portfolio holdings data (with a "PCM" sheet or similar data sheet) and produces three analysis tabs:

1. **Price Bucket Summary** — Holdings organized into 5-point price buckets (100+, 95–100, 90–95, …), sorted high-to-low, with collapsible row groups, color-coded bucket headers, and a 3-color conditional format on the W/W change column.
2. **Top & Bottom 10 Movers** — The 10 biggest W/W gainers and 10 biggest W/W decliners, ranked by magnitude.
3. **Bucket Crossers** — Credits whose price moved enough to cross into a different 5-pt bucket vs. the prior week, split into "Moved Up" and "Moved Down" sections.

## Trigger Conditions
Use this skill when the user asks to:
- Create **price bucket** analysis for a loan portfolio
- Build a **weekly meeting summary** workbook with bucket breakdowns
- Generate **top/bottom movers** and **bucket crossers** from portfolio holdings
- Produce a **W/W (week-over-week) price change** report for credit holdings
- Refresh or update an existing price buckets Excel file with new weekly data

Keywords: price buckets, bucket summary, weekly movers, bucket crossers, W/W change, loan portfolio, credit portfolio, CLO, leveraged loans

## Input Requirements
An Excel file (`.xlsx`) containing a data sheet (typically named "PCM") with at minimum these columns (by position, starting from column A, row 3+):

| Column | Index | Content |
|--------|-------|---------|
| A | 0 | Borrower name |
| H | 7 | Current Bid price |
| I | 8 | W/W Change (week-over-week, in price points) |
| J | 9 | Market Value (in raw dollars — will be converted to $MM) |
| R | 17 | Seniority (e.g., "First Lien", "Second Lien", "Bond") |
| S | 18 | Maturity date (datetime — year is extracted) |

Header rows are in rows 1–2; data starts at row 3.

## Usage

### Running the script
```bash
python3 skills/portfolio-price-buckets/scripts/build_price_buckets.py \
    --input "/path/to/input.xlsx" \
    --output "/path/to/output.xlsx" \
    --sheet "PCM" \
    --current-date "May 1, 2026" \
    --prior-date "Apr 24, 2026"
```

### Arguments
| Argument | Required | Default | Description |
|----------|----------|---------|-------------|
| `--input` | Yes | — | Path to the input Excel file |
| `--output` | No | Same as input with `_buckets` suffix | Output file path |
| `--sheet` | No | `PCM` | Name of the data sheet in the input workbook |
| `--current-date` | No | Today's date | Label for the current week date |
| `--prior-date` | No | 7 days before current | Label for the prior week date |
| `--data-start-row` | No | `3` | First data row (1-indexed) |
| `--col-borrower` | No | `0` | Column index for Borrower |
| `--col-bid` | No | `7` | Column index for Current Bid |
| `--col-ww` | No | `8` | Column index for W/W Change |
| `--col-mv` | No | `9` | Column index for Market Value |
| `--col-seniority` | No | `17` | Column index for Seniority |
| `--col-maturity` | No | `18` | Column index for Maturity |

### Examples

**Basic (defaults):**
```bash
python3 skills/portfolio-price-buckets/scripts/build_price_buckets.py \
    --input "/home/ubuntu/Uploads/Price Buckets.xlsx"
```

**Custom columns and dates:**
```bash
python3 skills/portfolio-price-buckets/scripts/build_price_buckets.py \
    --input "/home/ubuntu/Uploads/portfolio.xlsx" \
    --output "/home/ubuntu/Uploads/Weekly_Buckets.xlsx" \
    --sheet "Holdings" \
    --current-date "Jan 10, 2026" \
    --prior-date "Jan 3, 2026" \
    --col-bid 5 --col-ww 6
```

## Output
A new `.xlsx` workbook with three tabs, professional formatting, and the original data sheet preserved. Ready for distribution at weekly credit meetings.
