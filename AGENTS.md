# AGENTS.md — Token-Optimized Reference

Single-file Python app (`tracker.py`, 864 lines) that fetches Indian stock data from Yahoo Finance and produces a Peter Lynch valuation Excel workbook. No modules, no tests, no CI/CD. Dependencies: `yfinance`, `openpyxl`.

## File Map

| File | Lines | Purpose |
|------|-------|---------|
| `tracker.py` | 864 | Entire application |
| `README.md` | 161 | User-facing docs (installation, usage, verdict criteria) |
| `requirements.txt` | 2 | `yfinance>=0.2.30`, `openpyxl>=3.1.2` |
| `update.bat` | 6 | Windows launcher for `python tracker.py update` |

## Section Boundaries (tracker.py)

| Lines | Section |
|-------|---------|
| 1–32 | Docstring, imports |
| 33–131 | **Configuration** — constants, column defs, styling |
| 134–275 | **Data Fetching** — Yahoo Finance API calls, EPS growth fallback chain |
| 278–379 | **Valuation** — Lynch metrics, verdict decision tree |
| 382–517 | **Excel Creation** — workbook/instructions/sheet setup |
| 520–701 | **Excel Update** — read symbols, fetch, write rows |
| 704–801 | **Add/Remove Symbols** — insert/delete rows |
| 803–864 | **CLI** — argparse subcommands |

## Function → Line Map

| Function | Lines | Signature |
|----------|-------|-----------|
| `_get_analyst_growth` | 138–155 | `(stock) -> float \| None` |
| `_get_forward_eps` | 158–174 | `(stock, info: dict) -> float \| None` |
| `_derive_growth_from_eps` | 177–181 | `(trailing_eps, forward_eps) -> float` |
| `fetch_stock_data` | 184–275 | `(symbol: str) -> dict \| None` |
| `calculate_lynch_metrics` | 278–379 | `(data: dict) -> dict` |
| `create_workbook` | 386–402 | `(symbols: list[str]) -> str` |
| `_populate_instructions` | 405–449 | `(ws)` |
| `_setup_valuation_sheet` | 452–489 | `(ws, symbols: list[str])` |
| `_setup_data_row` | 492–517 | `(ws, row: int, sno: int, symbol: str)` |
| `update_workbook` | 524–585 | `(filepath: str = None)` |
| `_write_data_to_row` | 588–679 | `(ws, row: int, data: dict)` |
| `_write_cell` | 682–692 | `(ws, row: int, col: int, value, fmt: str = None) -> cell` |
| `_clear_row` | 695–701 | `(ws, row: int)` |
| `add_symbol` | 708–750 | `(symbol: str)` |
| `remove_symbol` | 753–800 | `(symbol: str)` |
| `main` | 807–864 | `()` |

## Key Constants

- `WORKBOOK_NAME = "Peter_Lynch_Tracker.xlsx"` (line 37)
- `PROTECTION_PASSWORD = "lynch2024"` (line 38)
- `HEADER_ROW = 2`, `DATA_START_ROW = 3`, `DATA_END_ROW = 52` (lines 88–90)
- `DEFAULT_SYMBOLS`: 20 NSE tickers (lines 43–64)
- `COLUMNS`: 17 columns, S.No through Last Updated (lines 67–85)
- Fair value P/E cap: `EPS * 60` (line 318)

## EPS Growth — 5-Source Fallback Chain (lines 207–247)

1. Analyst +1y earnings estimate → `_get_analyst_growth` (line 208)
2. Forward EPS vs trailing EPS derived → `_get_forward_eps` + `_derive_growth_from_eps` (line 211)
3. If both 1+2 available: **blend 60/40** (analyst/forward) (line 219)
4. `info["earningsGrowth"] * 100` (line 232)
5. `info["earningsQuarterlyGrowth"] * 100 * 4` — quarterly annualized (line 239)
6. `info["revenueGrowth"] * 100` — last resort (line 246)

## Verdict Decision Tree (lines 299–371)

```
P/E < 0? → "LOSS MAKING" (use analyst target for upside)
Growth exists?
  ├─ Growth > 0 + PEG available:
  │   PEG < 0.5 AND upside > 20% → "STRONG BUY"
  │   PEG < 1 → "BUY"
  │   PEG < 1.5 → "HOLD"
  │   PEG < 2 → "FAIR VALUE"
  │   else → "OVERVALUED"
  ├─ Growth > 0, PEG unavailable → fallback to upside%:
  │   >30% → "STRONG BUY", >10% → "BUY", >-10% → "HOLD", else → "AVOID"
  ├─ Growth ≤ 0:
  │   earnings_line > 0 → "SLOW GROWTH"
  │   earnings_line > -5 → "DECLINING"
  │   else → "SHARP DECLINE"
No growth + P/E > 0 → "NO GROWTH DATA" (analyst target for upside)
Else → "INSUFFICIENT DATA"
```

## Data Flow

```
CLI (main) → create/update/add/remove
  update_workbook: reads symbols from col B → for each:
    fetch_stock_data(symbol) → dict
    calculate_lynch_metrics(dict) → dict with peg, fair_value, upside, verdict
    _write_data_to_row(ws, row, dict) → writes 17 cols with conditional formatting
  save workbook
```

## Sheet Protection

- All cells locked by default; column B (Symbol) unlocked via `Protection(locked=False)`
- `update_workbook`, `add_symbol`, `remove_symbol` toggle `ws.protection.sheet = False/True`
- Password: `lynch2024`

## CLI Commands

```
python tracker.py create [-s SYMBOL ...]   # new workbook (default: 20 NSE stocks)
python tracker.py update                   # refresh all data
python tracker.py add SYMBOL               # append row
python tracker.py remove SYMBOL            # delete row, renumber
```
