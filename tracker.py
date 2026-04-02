"""
Peter Lynch Valuation Tracker for Indian Stocks
================================================
Fetches stock data from Yahoo Finance and generates an Excel spreadsheet
with Peter Lynch valuation metrics. All cells except the Symbol column
are protected from accidental modification.

Peter Lynch Formula:
    Fair Value = EPS x (EPS Growth Rate + Dividend Yield)
    PEG Ratio = P/E Ratio / EPS Growth Rate
    Earnings Line = EPS Growth Rate + Dividend Yield

Usage:
    python tracker.py create          -- Create new workbook with default symbols
    python tracker.py create --symbols RELIANCE TCS INFY  -- Create with custom symbols
    python tracker.py update           -- Update existing workbook
    python tracker.py add RELIANCE    -- Add a new symbol to existing workbook
    python tracker.py remove RELIANCE -- Remove a symbol from existing workbook
"""

import sys
import os
import argparse
from datetime import datetime
from pathlib import Path

import yfinance as yf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection, numbers
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

WORKBOOK_NAME = "Peter_Lynch_Tracker.xlsx"
PROTECTION_PASSWORD = "lynch2024"
SHEET_NAME = "Lynch Valuation"
INSTRUCTION_SHEET = "Instructions"

# Default Indian stock symbols (NSE tickers)
DEFAULT_SYMBOLS = [
    # Conglomerate
    "RELIANCE",
    # IT
    "TCS",
    "INFY",
    "WIPRO",
    "HCLTECH",
    "TECHM",
    "LTIM",
    "PERSISTENT",
    "COFORGE",
    "MPHASIS",
    # Banks
    "HDFCBANK",
    "ICICIBANK",
    "SBIN",
    "KOTAKBANK",
    "AXISBANK",
    "INDUSINDBK",
    "PNB",
    "BANKBARODA",
    "FEDERALBNK",
    "IDFCFIRSTB",
    # FMCG
    "HINDUNILVR",
    "ITC",
    "NESTLEIND",
    "BRITANNIA",
    "DABUR",
    "MARICO",
    "TATACONSUM",
    "GODREJCP",
    "COLPAL",
    "PIDILITIND",
    # Consumer / Diversified
    "BHARTIARTL",
    "ASIANPAINT",
    "MARUTI",
    "TITAN",
    "ULTRACEMCO",
    "POWERGRID",
    "NTPC",
]

# Column definitions
COLUMNS = [
    ("S.No", 6),
    ("Symbol", 14),
    ("Company Name", 28),
    ("Sector", 22),
    ("CMP (Rs)", 12),
    ("EPS TTM (Rs)", 14),
    ("EPS Growth %", 14),
    ("P/E Ratio", 12),
    ("Fwd P/E", 10),
    ("PEG Ratio", 12),
    ("Div Yield %", 14),
    ("Earnings Line", 15),
    ("Fair Value (Rs)", 16),
    ("Analyst Target", 14),
    ("Upside %", 12),
    ("Verdict", 18),
    ("Last Updated", 18),
]

# Row where data starts (1-indexed)
HEADER_ROW = 2
DATA_START_ROW = 3
DATA_END_ROW = 52  # support up to 50 stocks

# Column indices (0-indexed from COLUMNS list)
COL_SNO = 0
COL_SYMBOL = 1
COL_COMPANY = 2
COL_SECTOR = 3
COL_CMP = 4
COL_EPS = 5
COL_EPS_GROWTH = 6
COL_PE = 7
COL_FWD_PE = 8
COL_PEG = 9
COL_DIV_YIELD = 10
COL_EARNINGS_LINE = 11
COL_FAIR_VALUE = 12
COL_ANALYST_TARGET = 13
COL_UPSIDE = 14
COL_VERDICT = 15
COL_UPDATED = 16

# Styling constants
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SUBHEADER_FILL = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
INPUT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
INPUT_FONT = Font(name="Calibri", size=11, bold=True, color="000000")
DATA_FONT = Font(name="Calibri", size=11)
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color="1F4E79")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="808080")
GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
GREEN_FONT = Font(name="Calibri", size=11, bold=True, color="006100")
RED_FONT = Font(name="Calibri", size=11, bold=True, color="9C0006")
YELLOW_FONT = Font(name="Calibri", size=11, bold=True, color="9C6500")
THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)


# ---------------------------------------------------------------------------
# Data Fetching
# ---------------------------------------------------------------------------

def _get_analyst_growth(stock) -> float | None:
    """Try to get analyst-estimated EPS growth from earnings_estimate."""
    try:
        estimates = stock.earnings_estimate
        if estimates is not None and not estimates.empty:
            # +1y row = next fiscal year growth estimate
            if "+1y" in estimates.index:
                growth = estimates.loc["+1y", "growth"]
                if growth is not None and not (isinstance(growth, float) and growth != growth):
                    return float(growth) * 100
            # Fall back to current year
            if "0y" in estimates.index:
                growth = estimates.loc["0y", "growth"]
                if growth is not None and not (isinstance(growth, float) and growth != growth):
                    return float(growth) * 100
    except Exception:
        pass
    return None


def _get_forward_eps(stock, info: dict) -> float | None:
    """Get forward EPS from analyst estimates or forwardPE."""
    try:
        estimates = stock.earnings_estimate
        if estimates is not None and not estimates.empty:
            if "0y" in estimates.index:
                avg_eps = estimates.loc["0y", "avg"]
                if avg_eps is not None and not (isinstance(avg_eps, float) and avg_eps != avg_eps):
                    return float(avg_eps)
    except Exception:
        pass
    # Fallback: derive from forwardPE
    forward_pe = info.get("forwardPE")
    price = info.get("currentPrice") or info.get("regularMarketPrice")
    if forward_pe and forward_pe > 0 and price:
        return price / forward_pe
    return None


def _derive_growth_from_eps(trailing_eps: float, forward_eps: float) -> float:
    """Derive annualized growth rate from trailing vs forward EPS."""
    if trailing_eps and trailing_eps > 0 and forward_eps:
        return ((forward_eps / trailing_eps) - 1) * 100
    return None


def fetch_stock_data(symbol: str) -> dict | None:
    """Fetch stock data from Yahoo Finance for an NSE-listed stock."""
    ticker = f"{symbol}.NS"
    try:
        stock = yf.Ticker(ticker)
        info = stock.info

        if not info or info.get("regularMarketPrice") is None:
            print(f"  [WARN] No data found for {symbol}")
            return None

        current_price = info.get("currentPrice") or info.get("regularMarketPrice")
        eps_ttm = info.get("trailingEps")
        pe_ratio = info.get("trailingPE")
        dividend_yield = info.get("dividendYield")  # as decimal
        company_name = info.get("shortName") or info.get("longName") or symbol
        sector = info.get("sector") or "N/A"
        forward_pe = info.get("forwardPE")

        # --- Multi-source EPS growth estimation ---
        eps_growth_pct = None
        growth_source = "N/A"

        # Source 1: Analyst +1y earnings estimate (most reliable forward estimate)
        analyst_growth = _get_analyst_growth(stock)

        # Source 2: Derive from forward EPS vs trailing EPS
        forward_eps = _get_forward_eps(stock, info)
        fwd_derived_growth = None
        if forward_eps is not None and eps_ttm and eps_ttm > 0:
            fwd_derived_growth = _derive_growth_from_eps(eps_ttm, forward_eps)

        # Prefer analyst estimate; blend with forward EPS if both available
        if analyst_growth is not None and fwd_derived_growth is not None:
            # Weight analyst estimate more (60%) as it's consensus-based
            eps_growth_pct = 0.6 * analyst_growth + 0.4 * fwd_derived_growth
            growth_source = "Blended"
        elif analyst_growth is not None:
            eps_growth_pct = analyst_growth
            growth_source = "Analyst"
        elif fwd_derived_growth is not None:
            eps_growth_pct = fwd_derived_growth
            growth_source = "Fwd EPS"

        # Source 3: Yahoo earningsGrowth field
        if eps_growth_pct is None:
            eg = info.get("earningsGrowth")
            if eg is not None:
                eps_growth_pct = eg * 100
                growth_source = "Yahoo"

        # Source 4: Quarterly earnings growth (annualized)
        if eps_growth_pct is None:
            eqg = info.get("earningsQuarterlyGrowth")
            if eqg is not None:
                eps_growth_pct = eqg * 100 * 4
                growth_source = "Quarterly"

        # Source 5: Revenue growth as last resort
        if eps_growth_pct is None:
            rg = info.get("revenueGrowth")
            if rg is not None:
                eps_growth_pct = rg * 100
                growth_source = "Revenue"

        div_yield_pct = (dividend_yield * 100) if dividend_yield else 0.0

        # Analyst target price
        analyst_target = None
        try:
            targets = stock.analyst_price_targets
            if targets and targets.get("mean"):
                analyst_target = targets["mean"]
        except Exception:
            pass

        return {
            "symbol": symbol,
            "company_name": company_name,
            "sector": sector,
            "current_price": current_price,
            "eps_ttm": eps_ttm,
            "eps_growth_pct": eps_growth_pct,
            "growth_source": growth_source,
            "pe_ratio": pe_ratio,
            "forward_pe": forward_pe,
            "dividend_yield_pct": div_yield_pct,
            "analyst_target": analyst_target,
        }
    except Exception as e:
        print(f"  [ERROR] Failed to fetch {symbol}: {e}")
        return None


def calculate_lynch_metrics(data: dict) -> dict:
    """Calculate Peter Lynch valuation metrics.

    Peter Lynch rules:
    - PEG < 1 = undervalued, PEG > 2 = overvalued
    - P/E should be < Earnings Line (Growth + Dividend Yield)
    - Fair Value = EPS x Earnings Line
    """
    eps = data.get("eps_ttm")
    growth = data.get("eps_growth_pct")
    pe = data.get("pe_ratio")
    div_yield = data.get("dividend_yield_pct", 0)
    price = data.get("current_price")
    analyst_target = data.get("analyst_target")

    peg_ratio = None
    earnings_line = None
    fair_value = None
    upside_pct = None
    verdict = "N/A"

    if pe is not None and pe < 0:
        # Negative P/E = loss making
        verdict = "LOSS MAKING"
        # Still try to show analyst target upside
        if analyst_target and price and price > 0:
            upside_pct = ((analyst_target - price) / price) * 100
            fair_value = analyst_target
    elif growth is not None and growth != 0:
        # Growth is positive OR negative - handle both
        earnings_line = growth + div_yield

        if pe is not None and pe > 0 and growth > 0:
            peg_ratio = pe / growth

        if eps is not None and eps > 0:
            # Peter Lynch: Fair Value = EPS x (Growth% + DivYield%)
            # The growth rate acts as the "fair P/E" multiple
            fair_value = eps * earnings_line
            # Cap fair value to a reasonable max P/E (60x) for extreme growth
            if fair_value and fair_value > eps * 60:
                fair_value = eps * 60

        if fair_value and price and price > 0:
            upside_pct = ((fair_value - price) / price) * 100

        # Verdict based on PEG for positive growth
        if growth > 0:
            if peg_ratio is not None:
                if peg_ratio < 0.5 and upside_pct and upside_pct > 20:
                    verdict = "STRONG BUY"
                elif peg_ratio < 1:
                    verdict = "BUY"
                elif peg_ratio < 1.5:
                    verdict = "HOLD"
                elif peg_ratio < 2:
                    verdict = "FAIR VALUE"
                else:
                    verdict = "OVERVALUED"
            elif upside_pct is not None:
                # Fallback to upside if PEG not available
                if upside_pct > 30:
                    verdict = "STRONG BUY"
                elif upside_pct > 10:
                    verdict = "BUY"
                elif upside_pct > -10:
                    verdict = "HOLD"
                else:
                    verdict = "AVOID"
        else:
            # Negative or zero growth
            if earnings_line is not None:
                if earnings_line > 0:
                    verdict = "SLOW GROWTH"
                elif earnings_line > -5:
                    verdict = "DECLINING"
                else:
                    verdict = "SHARP DECLINE"
            else:
                verdict = "NEGATIVE GROWTH"

            # Still show upside from analyst target if available
            if upside_pct is None and analyst_target and price and price > 0:
                upside_pct = ((analyst_target - price) / price) * 100
                fair_value = analyst_target
    elif pe is not None and pe > 0 and growth is None:
        # Has P/E but no growth data
        verdict = "NO GROWTH DATA"
        # Use analyst target as fair value
        if analyst_target and price and price > 0:
            upside_pct = ((analyst_target - price) / price) * 100
            fair_value = analyst_target
    else:
        verdict = "INSUFFICIENT DATA"

    data["peg_ratio"] = peg_ratio
    data["earnings_line"] = earnings_line
    data["fair_value"] = fair_value
    data["upside_pct"] = upside_pct
    data["verdict"] = verdict

    return data


# ---------------------------------------------------------------------------
# Excel Workbook Creation
# ---------------------------------------------------------------------------

def create_workbook(symbols: list[str]) -> str:
    """Create a new Peter Lynch valuation workbook."""
    wb = Workbook()

    # --- Instructions Sheet ---
    ws_instructions = wb.active
    ws_instructions.title = INSTRUCTION_SHEET
    _populate_instructions(ws_instructions)

    # --- Main Valuation Sheet ---
    ws = wb.create_sheet(SHEET_NAME)
    _setup_valuation_sheet(ws, symbols)

    filepath = os.path.join(os.getcwd(), WORKBOOK_NAME)
    wb.save(filepath)
    print(f"\n[OK] Workbook created: {filepath}")
    return filepath


def _populate_instructions(ws):
    """Populate the instructions sheet."""
    instructions = [
        ("Peter Lynch Valuation Tracker - Instructions", TITLE_FONT),
        ("", None),
        ("HOW TO USE", Font(name="Calibri", size=12, bold=True, color="1F4E79")),
        ("", None),
        ('1. Go to the "Lynch Valuation" sheet.', DATA_FONT),
        ("2. Enter stock symbols in the yellow Symbol column (Column B).", DATA_FONT),
        ("   - Use NSE symbols without .NS suffix (e.g., RELIANCE, TCS, INFY)", DATA_FONT),
        ("3. Run the update command to refresh data:", DATA_FONT),
        ("   python tracker.py update", Font(name="Consolas", size=11)),
        ("4. All metrics will be auto-calculated.", DATA_FONT),
        ("", None),
        ("PETER LYNCH FORMULA", Font(name="Calibri", size=12, bold=True, color="1F4E79")),
        ("", None),
        ("Fair Value = EPS x (EPS Growth Rate% + Dividend Yield%)", Font(name="Consolas", size=11)),
        ("PEG Ratio = P/E Ratio / EPS Growth Rate", Font(name="Consolas", size=11)),
        ("Earnings Line = EPS Growth Rate% + Dividend Yield%", Font(name="Consolas", size=11)),
        ("", None),
        ("VERDICT CRITERIA", Font(name="Calibri", size=12, bold=True, color="1F4E79")),
        ("", None),
        ("STRONG BUY  : PEG < 0.5 and upside > 20%", GREEN_FONT),
        ("BUY         : PEG < 1 (undervalued)", GREEN_FONT),
        ("HOLD        : PEG 1-1.5 (fairly valued)", YELLOW_FONT),
        ("FAIR VALUE  : PEG 1.5-2 (fairly priced)", YELLOW_FONT),
        ("OVERVALUED  : PEG > 2 (expensive)", RED_FONT),
        ("SLOW GROWTH : Positive but declining earnings", YELLOW_FONT),
        ("DECLINING   : Negative earnings growth", RED_FONT),
        ("LOSS MAKING : Company reporting losses", RED_FONT),
        ("", None),
        ("NOTES", Font(name="Calibri", size=12, bold=True, color="1F4E79")),
        ("", None),
        ("- Only the Symbol column (yellow cells) is editable.", DATA_FONT),
        ("- All other cells are protected. Password: lynch2024", DATA_FONT),
        ("- Data is sourced from Yahoo Finance.", DATA_FONT),
        ("- This is NOT financial advice. Do your own research.", Font(name="Calibri", size=11, italic=True, color="FF0000")),
    ]

    for i, (text, font) in enumerate(instructions, start=1):
        cell = ws.cell(row=i, column=1, value=text)
        if font:
            cell.font = font

    ws.column_dimensions["A"].width = 80


def _setup_valuation_sheet(ws, symbols: list[str]):
    """Set up the main valuation sheet with headers, formatting, and protection."""
    # Title row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLUMNS))
    title_cell = ws.cell(row=1, column=1, value="Peter Lynch Valuation Tracker - Indian Stocks")
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # Subtitle
    ws.cell(row=1, column=2).font = SUBTITLE_FONT

    # Headers
    for col_idx, (col_name, col_width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=HEADER_ROW, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = col_width

    ws.row_dimensions[HEADER_ROW].height = 28

    # Data rows
    for row_offset, symbol in enumerate(symbols):
        row = DATA_START_ROW + row_offset
        _setup_data_row(ws, row, row_offset + 1, symbol)

    # Protect the sheet (all cells locked by default, Symbol unlocked)
    ws.protection.sheet = True
    ws.protection.password = PROTECTION_PASSWORD
    ws.protection.enable()

    # Freeze panes
    ws.freeze_panes = f"C{DATA_START_ROW}"

    # Auto-filter
    ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(len(COLUMNS))}{DATA_END_ROW}"


def _setup_data_row(ws, row: int, sno: int, symbol: str):
    """Set up a single data row with formatting and formulas."""
    for col_idx in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=row, column=col_idx)
        cell.border = THIN_BORDER
        cell.font = DATA_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # S.No
    ws.cell(row=row, column=1, value=sno)

    # Symbol (INPUT CELL - unlocked and highlighted)
    symbol_cell = ws.cell(row=row, column=2, value=symbol)
    symbol_cell.fill = INPUT_FILL
    symbol_cell.font = INPUT_FONT
    symbol_cell.protection = Protection(locked=False)

    # Data columns will be populated by the update script
    # Set placeholder values
    for col in range(3, len(COLUMNS) + 1):
        ws.cell(row=row, column=col, value="-")

    # Verdict column formula (will be overwritten by update, but useful as fallback)
    # We keep it simple and let the Python script handle all calculations

    ws.row_dimensions[row].height = 22


# ---------------------------------------------------------------------------
# Excel Workbook Update
# ---------------------------------------------------------------------------

def update_workbook(filepath: str = None):
    """Update an existing workbook with latest stock data."""
    if filepath is None:
        filepath = os.path.join(os.getcwd(), WORKBOOK_NAME)

    if not os.path.exists(filepath):
        print(f"[ERROR] Workbook not found: {filepath}")
        print("  Run 'python tracker.py create' first.")
        sys.exit(1)

    wb = load_workbook(filepath)

    if SHEET_NAME not in wb.sheetnames:
        print(f"[ERROR] Sheet '{SHEET_NAME}' not found in workbook.")
        sys.exit(1)

    ws = wb[SHEET_NAME]

    # Temporarily remove protection to update cells
    ws.protection.sheet = False

    # Read symbols from column B
    symbols = []
    for row in range(DATA_START_ROW, DATA_END_ROW + 1):
        cell_value = ws.cell(row=row, column=2).value
        if cell_value and str(cell_value).strip():
            symbols.append((row, str(cell_value).strip().upper()))

    if not symbols:
        print("[WARN] No symbols found in the workbook.")
        return

    print(f"\nFetching data for {len(symbols)} stock(s)...\n")

    for row, symbol in symbols:
        print(f"  Fetching {symbol}...", end=" ")
        data = fetch_stock_data(symbol)

        if data is None:
            _clear_row(ws, row)
            ws.cell(row=row, column=3, value="DATA NOT FOUND")
            print("FAILED")
            continue

        data = calculate_lynch_metrics(data)
        _write_data_to_row(ws, row, data)
        print("OK")

    # Re-protect the sheet
    ws.protection.sheet = True
    ws.protection.password = PROTECTION_PASSWORD
    ws.protection.enable()

    # Ensure Symbol cells remain unlocked
    for row in range(DATA_START_ROW, DATA_END_ROW + 1):
        symbol_cell = ws.cell(row=row, column=2)
        if symbol_cell.value:
            symbol_cell.protection = Protection(locked=False)

    wb.save(filepath)
    print(f"\n[OK] Workbook updated: {filepath}")
    print(f"     Timestamp: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")


def _write_data_to_row(ws, row: int, data: dict):
    """Write fetched and calculated data to a row in the worksheet."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")

    # Company Name (col 3)
    _write_cell(ws, row, 3, data.get("company_name", "-"))

    # Sector (col 4)
    _write_cell(ws, row, 4, data.get("sector", "-"))

    # CMP (col 5)
    _write_cell(ws, row, 5, data.get("current_price"), fmt="#,##0.00")

    # EPS TTM (col 6)
    _write_cell(ws, row, 6, data.get("eps_ttm"), fmt="#,##0.00")

    # EPS Growth % (col 7) - with source indicator
    growth_src = data.get("growth_source", "")
    growth_val = data.get("eps_growth_pct")
    if growth_val is not None:
        _write_cell(ws, row, 7, growth_val, fmt="0.00")
        if growth_src:
            ws.cell(row=row, column=7).comment = None  # just note the source
    else:
        _write_cell(ws, row, 7, "-")

    # P/E Ratio (col 8)
    _write_cell(ws, row, 8, data.get("pe_ratio"), fmt="0.00")

    # Fwd P/E (col 9)
    _write_cell(ws, row, 9, data.get("forward_pe"), fmt="0.00")

    # PEG Ratio (col 10)
    peg = data.get("peg_ratio")
    _write_cell(ws, row, 10, peg, fmt="0.00")
    if peg is not None:
        cell = ws.cell(row=row, column=10)
        if peg < 1:
            cell.fill = GREEN_FILL
            cell.font = GREEN_FONT
        elif peg > 2:
            cell.fill = RED_FILL
            cell.font = RED_FONT
        else:
            cell.fill = YELLOW_FILL
            cell.font = YELLOW_FONT

    # Div Yield % (col 11)
    _write_cell(ws, row, 11, data.get("dividend_yield_pct"), fmt="0.00")

    # Earnings Line (col 12)
    _write_cell(ws, row, 12, data.get("earnings_line"), fmt="0.00")

    # Fair Value (col 13)
    _write_cell(ws, row, 13, data.get("fair_value"), fmt="#,##0.00")

    # Analyst Target (col 14)
    _write_cell(ws, row, 14, data.get("analyst_target"), fmt="#,##0.00")

    # Upside % (col 15)
    upside = data.get("upside_pct")
    _write_cell(ws, row, 15, upside, fmt="0.00")
    if upside is not None:
        cell = ws.cell(row=row, column=15)
        if upside > 10:
            cell.fill = GREEN_FILL
            cell.font = GREEN_FONT
        elif upside < -10:
            cell.fill = RED_FILL
            cell.font = RED_FONT
        else:
            cell.fill = YELLOW_FILL
            cell.font = YELLOW_FONT

    # Verdict (col 16)
    verdict = data.get("verdict", "N/A")
    verdict_cell = _write_cell(ws, row, 16, verdict)
    green_verdicts = ("STRONG BUY", "BUY")
    red_verdicts = ("AVOID", "LOSS MAKING", "OVERVALUED", "SHARP DECLINE", "DECLINING")
    yellow_verdicts = ("HOLD", "FAIR VALUE", "SLOW GROWTH")
    if verdict in green_verdicts:
        verdict_cell.fill = GREEN_FILL
        verdict_cell.font = GREEN_FONT
    elif verdict in red_verdicts:
        verdict_cell.fill = RED_FILL
        verdict_cell.font = RED_FONT
    elif verdict in yellow_verdicts:
        verdict_cell.fill = YELLOW_FILL
        verdict_cell.font = YELLOW_FONT

    # Last Updated (col 17)
    _write_cell(ws, row, 17, timestamp)


def _write_cell(ws, row: int, col: int, value, fmt: str = None):
    """Write a value to a cell with optional number format."""
    cell = ws.cell(row=row, column=col)
    if value is not None:
        cell.value = value
        if fmt and isinstance(value, (int, float)):
            cell.number_format = fmt
    else:
        cell.value = "-"
    cell.alignment = Alignment(horizontal="center", vertical="center")
    return cell


def _clear_row(ws, row: int):
    """Clear all data cells in a row (except symbol)."""
    for col in range(3, len(COLUMNS) + 1):
        cell = ws.cell(row=row, column=col)
        cell.value = "-"
        cell.fill = PatternFill()
        cell.font = DATA_FONT


# ---------------------------------------------------------------------------
# Add / Remove Symbols
# ---------------------------------------------------------------------------

def add_symbol(symbol: str):
    """Add a new symbol to the workbook."""
    filepath = os.path.join(os.getcwd(), WORKBOOK_NAME)
    if not os.path.exists(filepath):
        print(f"[ERROR] Workbook not found: {filepath}")
        sys.exit(1)

    wb = load_workbook(filepath)
    ws = wb[SHEET_NAME]

    # Find next empty row
    next_row = DATA_START_ROW
    for row in range(DATA_START_ROW, DATA_END_ROW + 1):
        val = ws.cell(row=row, column=2).value
        if not val or not str(val).strip():
            next_row = row
            break
    else:
        print("[ERROR] Maximum number of symbols reached (50).")
        sys.exit(1)

    ws.protection.sheet = False

    symbol = symbol.strip().upper()
    sno = 1
    for row in range(DATA_START_ROW, next_row):
        if ws.cell(row=row, column=2).value:
            sno += 1

    _setup_data_row(ws, next_row, sno, symbol)

    ws.protection.sheet = True
    ws.protection.password = PROTECTION_PASSWORD
    ws.protection.enable()

    # Unlock all symbol cells
    for row in range(DATA_START_ROW, DATA_END_ROW + 1):
        sc = ws.cell(row=row, column=2)
        sc.protection = Protection(locked=False)

    wb.save(filepath)
    print(f"[OK] Added {symbol} at row {next_row}.")
    print(f"     Run 'python tracker.py update' to fetch data.")


def remove_symbol(symbol: str):
    """Remove a symbol from the workbook."""
    filepath = os.path.join(os.getcwd(), WORKBOOK_NAME)
    if not os.path.exists(filepath):
        print(f"[ERROR] Workbook not found: {filepath}")
        sys.exit(1)

    wb = load_workbook(filepath)
    ws = wb[SHEET_NAME]
    ws.protection.sheet = False

    symbol = symbol.strip().upper()
    found = False

    for row in range(DATA_START_ROW, DATA_END_ROW + 1):
        val = ws.cell(row=row, column=2).value
        if val and str(val).strip().upper() == symbol:
            # Clear the row
            for col in range(1, len(COLUMNS) + 1):
                ws.cell(row=row, column=col).value = None
                ws.cell(row=row, column=col).fill = PatternFill()
                ws.cell(row=row, column=col).font = DATA_FONT
            ws.cell(row=row, column=2).fill = INPUT_FILL
            ws.cell(row=row, column=2).font = INPUT_FONT
            found = True
            break

    if not found:
        print(f"[WARN] Symbol '{symbol}' not found in workbook.")
    else:
        # Renumber S.No
        sno = 1
        for row in range(DATA_START_ROW, DATA_END_ROW + 1):
            if ws.cell(row=row, column=2).value:
                ws.cell(row=row, column=1).value = sno
                sno += 1

    ws.protection.sheet = True
    ws.protection.password = PROTECTION_PASSWORD
    ws.protection.enable()

    for row in range(DATA_START_ROW, DATA_END_ROW + 1):
        sc = ws.cell(row=row, column=2)
        sc.protection = Protection(locked=False)

    wb.save(filepath)
    if found:
        print(f"[OK] Removed {symbol}.")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Peter Lynch Valuation Tracker for Indian Stocks",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python tracker.py create                        Create with default Nifty 20 symbols
  python tracker.py create -s RELIANCE TCS INFY   Create with custom symbols
  python tracker.py update                        Update all data in existing workbook
  python tracker.py add WIPRO                     Add a new symbol
  python tracker.py remove WIPRO                  Remove a symbol
        """,
    )

    subparsers = parser.add_subparsers(dest="command", help="Command to run")

    # create
    create_parser = subparsers.add_parser("create", help="Create a new workbook")
    create_parser.add_argument(
        "-s", "--symbols", nargs="+", default=None,
        help="Stock symbols to track (default: Nifty 20 stocks)",
    )

    # update
    subparsers.add_parser("update", help="Update existing workbook with latest data")

    # add
    add_parser = subparsers.add_parser("add", help="Add a symbol to the workbook")
    add_parser.add_argument("symbol", help="Stock symbol to add (e.g., RELIANCE)")

    # remove
    remove_parser = subparsers.add_parser("remove", help="Remove a symbol from the workbook")
    remove_parser.add_argument("symbol", help="Stock symbol to remove")

    args = parser.parse_args()

    if args.command == "create":
        symbols = args.symbols if args.symbols else DEFAULT_SYMBOLS
        print(f"Creating Peter Lynch Tracker with {len(symbols)} symbol(s)...")
        filepath = create_workbook(symbols)
        print("\nFetching initial data...")
        update_workbook(filepath)

    elif args.command == "update":
        update_workbook()

    elif args.command == "add":
        add_symbol(args.symbol)

    elif args.command == "remove":
        remove_symbol(args.symbol)

    else:
        parser.print_help()


if __name__ == "__main__":
    main()
