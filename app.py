from __future__ import annotations

import html
import json
import os
import re
import shutil
import uuid
from dataclasses import dataclass
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse
import cgi

import pdfplumber
from openpyxl import load_workbook
from openpyxl.comments import Comment


ROOT = Path(__file__).resolve().parents[2]
APP_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = ROOT / "outputs" / "ytr_update_app"
RUN_DIR = ROOT / "work" / "ytr_update_app" / "runs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
RUN_DIR.mkdir(parents=True, exist_ok=True)
ACCESS_SLUG = os.environ.get("ACCESS_SLUG", "wia-fihnance-qtr-update-7f4c29b8")
APP_PATH = f"/{ACCESS_SLUG}"


FUND_NAME_PATTERNS = {
    "TIAA#": "TIAA Traditional Annuity",
    "GIUSX": "Guggenheim Core Bond Fund Institutional",
    "VAIPX": "Vanguard Inflation-Protected Secs Adm",
    "APODX": "American Century Short Dur Inf PrBd R6",
    "PHYQX": "PGIM High Yield R6",
    "PGBIX": "PIMCO Global Bond Opps",
    "TEDNX": "Nuveen Emerging Markets Debt R6",
    "AEUDX": "American Century Equity Income R6",
    "VFIAX": "Vanguard 500 Index Admiral",
    "AULDX": "American Century Ultra",
    "JLGMX": "JPMorgan Large Cap Growth R6",
    "AMDVX": "American Century Mid Cap Value R6",
    "VIMAX": "Vanguard Mid Cap Index Admiral",
    "OTCKX": "MFS Mid Cap Growth R6",
    "FRCSX": "Franklin Small Cap Value R6",
    "ANODX": "American Century Small Cap Growth R6",
    "DODFX": "Dodge & Cox International Stock I",
    "RERGX": "American Funds EUPAC R6",
    "GICUX": "Goldman Sachs Intl Sm Cp Insghts R6",
    "AEDMX": "American Century Emerging Markets R6",
    "CSSPX": "Cohen & Steers Global Realty I",
}


BENCHMARK_PATTERNS = {
    "TIAA#": "USTREAS T-Bill Sec Mkt 3 Mon",
    "GIUSX": "Bloomberg US Agg Bond TR USD",
    "VAIPX": "Bloomberg US Treasury US TIPS TR USD",
    "APODX": "Bloomberg U.S. Treasury TIPS 1-5Y TR USD",
    "PHYQX": "ICE BofA US High Yield TR USD",
    "PGBIX": "Bloomberg Global Aggregate TR Hdg USD",
    "TEDNX": "JPM EMBI Global Diversified TR USD",
    "AEUDX": "Russell 3000 Value TR USD",
    "VFIAX": "S&P 500 TR USD",
    "AULDX": "Russell 1000 Growth TR USD",
    "JLGMX": "Russell 1000 Growth TR USD",
    "AMDVX": "Russell Mid Cap Value TR USD",
    "VIMAX": "CRSP US Mid Cap TR USD",
    "OTCKX": "Russell Mid Cap Growth TR USD",
    "FRCSX": "Russell 2000 Value TR USD",
    "ANODX": "Russell 2000 Growth TR USD",
    "DODFX": "MSCI EAFE Value NR USD",
    "RERGX": "MSCI EAFE Growth NR USD",
    "GICUX": "MSCI EAFE SMID NR USD",
    "AEDMX": "MSCI EM NR USD",
    "CSSPX": "FTSE EPRA Nareit Developed TR USD",
}


ASSET_CLASS_BENCHMARK_PATTERNS = {
    "Fixed Income": "Bloomberg US Agg Bond TR USD",
    "U.S. Equity": "CRSP US Total Market TR USD",
    "Non-U.S. Equity": "MSCI ACWI Ex USA IMI NR USD",
    "Global REIT": "FTSE EPRA Nareit Developed TR USD",
}


MANUAL_SOURCE_TICKER_MAP = {
    "GIUSX": "SIUPX",
    "TEDNX": "TEDHX",
}


PERIODS = ["Last Qtr", "YTD", "1 Year", "3 Year", "5 Year"]
FUND_COLS = [4, 5, 6, 7, 8]
BENCHMARK_COLS = [9, 10, 11, 12, 13]


@dataclass
class Check:
    level: str
    item: str
    detail: str


def norm(text: object) -> str:
    return " ".join(str(text or "").split()).lower()


def parse_percent_token(token: str) -> float | None:
    token = token.strip()
    if not token:
        return None
    neg = token.startswith("(") and token.endswith(")")
    token = token.strip("()").replace("%", "").replace(",", "")
    try:
        value = float(token) / 100
    except ValueError:
        return None
    return -value if neg else value


def extract_returns_from_line(line: str) -> list[float] | None:
    tokens = re.findall(r"\(\d+\.\d+%\)|-?\d+\.\d+%", line)
    values = [parse_percent_token(token) for token in tokens]
    values = [value for value in values if value is not None]
    return values[:5] if len(values) >= 5 else None


def extract_qiu_return_series(text: str, after_date: bool = False) -> list[float | None] | None:
    if after_date:
        match = re.search(r"\d{2}/\d{2}/\d{2}\s+(.*)", text)
        if not match:
            return None
        text = match.group(1)
    else:
        match = re.search(r"\(?-?\d+\.\d+%\)?", text)
        if not match:
            return None
        text = text[match.start():]
    tokens = re.findall(r"\(\d+\.\d+%\)|-?\d+\.\d+%|(?<!\S)-(?!\S)", text)
    values = [None if token == "-" else parse_percent_token(token) for token in tokens[:5]]
    return values if len(values) == 5 else None


def extract_qiu_pdf_returns(pdf_path: Path) -> dict[tuple[str, str], list[float | None]]:
    rows: dict[tuple[str, str], list[float | None]] = {}
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            lines = [" ".join(line.split()) for line in (page.extract_text(x_tolerance=1, y_tolerance=3) or "").splitlines()]
            ticker_positions = []
            for index, line in enumerate(lines):
                match = re.search(r"\(([A-Z][A-Z0-9]{3,6})\)", line)
                if match:
                    ticker_positions.append((index, match.group(1)))
            for position, (start, ticker) in enumerate(ticker_positions):
                if (ticker, "fund") in rows:
                    continue
                end = ticker_positions[position + 1][0] if position + 1 < len(ticker_positions) else len(lines)
                block = lines[start:end]
                benchmark_index = next((i for i, line in enumerate(block) if line.startswith("Benchmark:")), None)
                # QIU tables often place the ticker on the line after the dated return row.
                fund_block = " ".join(lines[max(0, start - 5):min(len(lines), start + 4)])
                fund_values = extract_qiu_return_series(fund_block, after_date=True)
                if fund_values:
                    rows[(ticker, "fund")] = fund_values
                if benchmark_index is not None:
                    benchmark_values = extract_qiu_return_series(" ".join(block[benchmark_index:]))
                    if benchmark_values:
                        rows[(ticker, "benchmark")] = benchmark_values

            page_text = " ".join(lines)
            if "TIAA Traditional Annuity - Retirement Choice Plus" in page_text and ("TIAA#", "fund") not in rows:
                start = page_text.index("TIAA Traditional Annuity - Retirement Choice Plus")
                tiaa_values = extract_qiu_return_series(page_text[start:], after_date=True)
                if tiaa_values:
                    rows[("TIAA#", "fund")] = tiaa_values
    return rows


def extract_pdf_returns(pdf_path: Path) -> dict[tuple[str, str], list[float | None]]:
    rows: dict[tuple[str, str], list[float | None]] = {}
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(x_tolerance=1, y_tolerance=3) or ""
            if "INVESTMENT SCORECARD | INVESTMENT PERFORMANCE" not in text:
                continue
            for line in text.splitlines():
                normalized = norm(line)
                for ticker, pattern in FUND_NAME_PATTERNS.items():
                    if ticker != "TIAA#" and (ticker, "fund") not in rows and norm(pattern) in normalized:
                        values = extract_returns_from_line(line)
                        if values:
                            rows[(ticker, "fund")] = values
                for ticker, pattern in BENCHMARK_PATTERNS.items():
                    if (ticker, "benchmark") not in rows and norm(pattern) in normalized:
                        values = extract_returns_from_line(line)
                        if values:
                            rows[(ticker, "benchmark")] = values
    for key, values in extract_qiu_pdf_returns(pdf_path).items():
        rows.setdefault(key, values)
    return rows


def extract_asset_class_returns(pdf_path: Path) -> dict[str, list[float]]:
    rows: dict[str, list[float]] = {}
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(x_tolerance=1, y_tolerance=3) or ""
            if "INVESTMENT SCORECARD | INVESTMENT PERFORMANCE" not in text:
                continue
            for line in text.splitlines():
                normalized = norm(line)
                for asset_class, pattern in ASSET_CLASS_BENCHMARK_PATTERNS.items():
                    if asset_class not in rows and norm(pattern) in normalized:
                        values = extract_returns_from_line(line)
                        if values:
                            rows[asset_class] = values
    return rows


def load_morningstar_export(path: Path) -> dict[str, dict[str, float | str | None]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.active
    headers = {str(ws.cell(1, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
    aliases = {
        "Ticker": ["Ticker"],
        "Name": ["Name"],
        "Adjusted Expense Ratio": ["Adjusted Expense Ratio"],
        "Quarter Return": ["Last Qtr", "Market Return (QTD)", "Total Return (3M)"],
        "Total Return (YTD)": ["Total Return (YTD)", "YTD"],
        "Total Return (3Y)": ["Total Return (3Y)", "3 Year", "3Yr"],
        "Total Return (5Y)": ["Total Return (5Y)", "5Year", "5 Year", "5Yr"],
        "Primary Benchmark": ["Primary Benchmark"],
    }
    resolved = {}
    for key, options in aliases.items():
        for option in options:
            if option in headers:
                resolved[key] = headers[option]
                break
    required = ["Ticker", "Adjusted Expense Ratio", "Quarter Return", "Total Return (YTD)", "Total Return (3Y)", "Total Return (5Y)"]
    missing = [name for name in required if name not in resolved]
    if missing:
        raise ValueError(f"Morningstar export is missing columns: {', '.join(missing)}")

    def read(row: int, header: str) -> float | str | None:
        col = resolved.get(header)
        return ws.cell(row, col).value if col else None

    records: dict[str, dict[str, float | str | None]] = {}
    for row in range(2, ws.max_row + 1):
        ticker = read(row, "Ticker")
        if not ticker:
            continue
        records[str(ticker).strip()] = {
            "name": read(row, "Name"),
            "expense": read(row, "Adjusted Expense Ratio"),
            "ret_3m": read(row, "Quarter Return"),
            "ret_ytd": read(row, "Total Return (YTD)"),
            "ret_3y": read(row, "Total Return (3Y)"),
            "ret_5y": read(row, "Total Return (5Y)"),
            "benchmark": read(row, "Primary Benchmark"),
        }
    return records


def as_decimal(value: object) -> float | None:
    if value in (None, ""):
        return None
    try:
        return float(value) / 100
    except (TypeError, ValueError):
        return None


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._ -]+", "", value).strip()
    return cleaned or "YTR Attribution Update"


def update_workbook(
    template_path: Path,
    morningstar_path: Path | None,
    pdf_path: Path,
    asset_class_pdf_path: Path | None,
    quarter_end: str,
    output_name: str,
    allocations_path: Path | None = None,
) -> tuple[Path, list[Check]]:
    checks: list[Check] = []
    run_id = uuid.uuid4().hex[:10]
    output_path = OUTPUT_DIR / f"{safe_filename(output_name)}.xlsx"
    if output_path.exists():
        output_path = OUTPUT_DIR / f"{safe_filename(output_name)} {run_id}.xlsx"
    shutil.copyfile(template_path, output_path)

    morningstar = load_morningstar_export(morningstar_path) if morningstar_path else {}
    pdf_returns = extract_pdf_returns(pdf_path)
    asset_class_returns = extract_asset_class_returns(asset_class_pdf_path) if asset_class_pdf_path else {}

    wb = load_workbook(output_path)
    if allocations_path:
        checks.extend(apply_optional_allocations(wb, allocations_path))
    if "Relative Perf by Fund (U)" not in wb.sheetnames:
        raise ValueError("Template workbook does not contain the 'Relative Perf by Fund (U)' sheet.")
    ws = wb["Relative Perf by Fund (U)"]

    fund_updates = 0
    benchmark_updates = 0
    missing_funds = []
    missing_benchmarks = []

    for row in range(3, ws.max_row + 1):
        ticker_value = ws.cell(row, 1).value
        if not ticker_value:
            continue
        ticker = str(ticker_value).strip()

        source_ticker = MANUAL_SOURCE_TICKER_MAP.get(ticker, ticker)
        source = morningstar.get(source_ticker)
        pdf_fund = pdf_returns.get((ticker, "fund"))
        pdf_benchmark = pdf_returns.get((ticker, "benchmark"))

        row_updated = False
        if source:
            if source["expense"] is not None:
                ws.cell(row, 3).value = as_decimal(source["expense"])
            ws.cell(row, 4).value = as_decimal(source["ret_3m"])
            ws.cell(row, 5).value = as_decimal(source["ret_ytd"])
            ws.cell(row, 7).value = as_decimal(source["ret_3y"])
            ws.cell(row, 8).value = as_decimal(source["ret_5y"])
            row_updated = True
        elif morningstar_path and ticker != "TIAA#":
            missing_funds.append(ticker)

        # The PDF is the authority when it contains fund returns.
        if pdf_fund:
            for col, value in zip(FUND_COLS, pdf_fund):
                ws.cell(row, col).value = value
            row_updated = True
        elif ticker != "TIAA#":
            checks.append(Check("warning", ticker, "Fund return row was not found in the PDF; Morningstar values were used where available."))

        if pdf_benchmark:
            for col, value in zip(BENCHMARK_COLS, pdf_benchmark):
                ws.cell(row, col).value = value
            benchmark_updates += 1
        else:
            missing_benchmarks.append(ticker)

        if row_updated:
            fund_updates += 1

        # Restore relative-performance formulas, because benchmark cells may have been hard-coded.
        for col, fund_col, bench_col in zip([14, 15, 16, 17, 18], FUND_COLS, BENCHMARK_COLS):
            ws.cell(row, col).value = f"={ws.cell(row, fund_col).coordinate}-{ws.cell(row, bench_col).coordinate}"

    ws["T1"] = "YTR update app"
    ws["T2"] = "Quarter end"
    ws["U2"] = quarter_end
    ws["T3"] = "Morningstar source"
    ws["U3"] = morningstar_path.name if morningstar_path else "Not supplied"
    ws["T4"] = "Underlying-funds PDF"
    ws["U4"] = pdf_path.name
    ws["T5"] = "Updated"
    ws["U5"] = "Fund expenses from Morningstar; fund and benchmark returns from PDF when available"
    ws["T6"] = "Manual mappings"
    ws["U6"] = "GIUSX<-SIUPX; TEDNX<-TEDHX"
    ws["T1"].comment = Comment("Generated by the local YTR update app. Review validation notes before using.", "Codex")

    checks.extend(validate_returns_sheet(ws, pdf_returns))
    if asset_class_pdf_path:
        checks.extend(update_asset_class_returns(wb, asset_class_returns, asset_class_pdf_path, quarter_end))
    else:
        checks.append(Check("warning", "Asset class returns", "No separate asset-class benchmark PDF was supplied; this tab was not updated."))
    checks.extend(validate_allocations(wb))
    checks.extend(validate_fund_lineups(wb))

    if missing_funds:
        checks.append(Check("warning", "Morningstar export", f"Missing fund rows: {', '.join(missing_funds)}"))
    if missing_benchmarks:
        checks.append(Check("warning", "Underlying-funds PDF", f"Missing benchmark rows: {', '.join(missing_benchmarks)}"))
    checks.append(Check("success", "Fund rows updated", str(fund_updates)))
    checks.append(Check("success", "Benchmark rows updated", str(benchmark_updates)))

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except Exception:
        pass

    wb.save(output_path)
    return output_path, checks


def find_sheet_by_prefix(wb, prefix: str):
    for sheet_name in wb.sheetnames:
        if sheet_name.strip().startswith(prefix):
            return wb[sheet_name]
    return None


def update_asset_class_returns(wb, extracted: dict[str, list[float]], pdf_path: Path, quarter_end: str) -> list[Check]:
    ws = find_sheet_by_prefix(wb, "Asset Class Returns")
    if ws is None:
        return [Check("error", "Asset class returns", "The template does not contain an Asset Class Returns sheet.")]

    row_by_asset_class = {}
    for row in range(2, ws.max_row + 1):
        asset_class = norm(ws.cell(row, 1).value)
        if asset_class:
            row_by_asset_class[asset_class] = row

    updated = []
    missing = []
    for asset_class, pattern in ASSET_CLASS_BENCHMARK_PATTERNS.items():
        values = extracted.get(asset_class)
        row = row_by_asset_class.get(norm(asset_class))
        if not values:
            missing.append(f"{asset_class} ({pattern})")
            continue
        if row is None:
            missing.append(f"{asset_class} row in workbook")
            continue
        for col, value in zip(range(3, 8), values):
            ws.cell(row, col).value = value
        updated.append(asset_class)

    ws["I1"] = "YTR update app"
    ws["I2"] = "Quarter end"
    ws["J2"] = quarter_end
    ws["I3"] = "Asset class source"
    ws["J3"] = pdf_path.name
    ws["I4"] = "Updated"
    ws["J4"] = "Benchmark rows from the investment performance scorecard"

    checks = []
    if updated:
        checks.append(Check("success", "Asset class returns", f"Updated {len(updated)} benchmark rows: {', '.join(updated)}."))
    if missing:
        checks.append(Check("error", "Asset class benchmark PDF", f"Could not update: {', '.join(missing)}."))
    else:
        checks.append(Check("success", "Asset class validation", "All four asset-class benchmark rows match the uploaded PDF."))
    return checks


def find_ticker_header(ws) -> int | None:
    for row in range(1, min(ws.max_row, 12) + 1):
        if norm(ws.cell(row, 1).value) == "ticker":
            return row
    return None


def ticker_rows(ws, header_row: int) -> dict[str, int]:
    rows = {}
    for row in range(header_row + 1, ws.max_row + 1):
        ticker = ws.cell(row, 1).value
        if isinstance(ticker, str) and re.fullmatch(r"[A-Z0-9#]{3,8}", ticker.strip()):
            rows[ticker.strip()] = row
    return rows


def model_columns(ws, header_row: int) -> list[int]:
    columns = []
    for col in range(4, ws.max_column + 1):
        label = norm(ws.cell(header_row, col).value)
        if label and label != "asset class":
            columns.append(col)
    return columns


def apply_optional_allocations(wb, allocations_path: Path) -> list[Check]:
    src_wb = load_workbook(allocations_path, data_only=False, read_only=True)
    if "Allocations" not in src_wb.sheetnames:
        return [Check("warning", "Optional allocations", "No Allocations sheet was found in the optional workbook.")]
    if "Allocations" not in wb.sheetnames:
        return [Check("warning", "Optional allocations", "Template workbook has no Allocations sheet to update.")]

    src = src_wb["Allocations"]
    dst = wb["Allocations"]
    src_header = find_ticker_header(src)
    dst_header = find_ticker_header(dst)
    if src_header is None or dst_header is None:
        return [Check("warning", "Optional allocations", "Could not find a TICKER header in the optional workbook.")]

    src_rows = ticker_rows(src, src_header)
    dst_rows = ticker_rows(dst, dst_header)
    if set(src_rows) != set(dst_rows):
        added = sorted(set(src_rows) - set(dst_rows))
        removed = sorted(set(dst_rows) - set(src_rows))
        detail = []
        if added:
            detail.append(f"not in template: {', '.join(added)}")
        if removed:
            detail.append(f"missing from allocation file: {', '.join(removed)}")
        return [Check("error", "Allocation model mismatch", "; ".join(detail) + ". Use the matching AA template workbook.")]

    checks = []
    sheets_updated = []
    for sheet_name in ("Allocations", "Glidepath"):
        if sheet_name not in src_wb.sheetnames or sheet_name not in wb.sheetnames:
            continue
        source_sheet = src_wb[sheet_name]
        target_sheet = wb[sheet_name]
        source_header = find_ticker_header(source_sheet)
        target_header = find_ticker_header(target_sheet)
        if source_header is None or target_header is None:
            checks.append(Check("error", sheet_name, "Could not find matching TICKER headers."))
            continue
        source_rows = ticker_rows(source_sheet, source_header)
        target_rows = ticker_rows(target_sheet, target_header)
        if set(source_rows) != set(target_rows):
            checks.append(Check("error", sheet_name, "Fund lineup differs from the matching template sheet; no values were changed on this sheet."))
            continue
        source_cols = model_columns(source_sheet, source_header)
        target_cols = model_columns(target_sheet, target_header)
        source_labels = [norm(source_sheet.cell(source_header, col).value) for col in source_cols]
        target_labels = [norm(target_sheet.cell(target_header, col).value) for col in target_cols]
        if source_labels != target_labels:
            checks.append(Check("error", sheet_name, "Model allocation columns do not match the template; no values were changed on this sheet."))
            continue
        for ticker, source_row in source_rows.items():
            target_row = target_rows[ticker]
            target_sheet.cell(target_row, 2).value = source_sheet.cell(source_row, 2).value
            target_sheet.cell(target_row, 3).value = source_sheet.cell(source_row, 3).value
            for source_col, target_col in zip(source_cols, target_cols):
                target_sheet.cell(target_row, target_col).value = source_sheet.cell(source_row, source_col).value
        sheets_updated.append(sheet_name)

    if sheets_updated:
        checks.append(Check("success", "Optional allocations", f"Updated {len(src_rows)} funds by ticker on: {', '.join(sheets_updated)}. Summary rows and formulas were preserved."))
    return checks


def validate_returns_sheet(ws, pdf_returns: dict[tuple[str, str], list[float | None]]) -> list[Check]:
    checks: list[Check] = []
    tolerance = 0.000051
    for row in range(3, ws.max_row + 1):
        ticker_value = ws.cell(row, 1).value
        if not ticker_value:
            continue
        ticker = str(ticker_value).strip()
        name = ws.cell(row, 2).value or ticker
        fund_pdf = pdf_returns.get((ticker, "fund"))
        bench_pdf = pdf_returns.get((ticker, "benchmark"))
        if fund_pdf:
            for label, col, expected in zip(PERIODS, FUND_COLS, fund_pdf):
                actual = numeric_cell_value(ws, row, col)
                if expected is None:
                    if actual is not None:
                        checks.append(Check("error", str(name), f"Fund {label} should be blank because the PDF reports no value."))
                elif actual is None:
                    checks.append(Check("warning", str(name), f"Fund {label} is blank."))
                elif abs(float(actual) - expected) > tolerance:
                    checks.append(Check("error", str(name), f"Fund {label} differs from PDF: workbook {float(actual) * 100:.2f}%, PDF {expected * 100:.2f}%."))
        if bench_pdf:
            for label, col, expected in zip(PERIODS, BENCHMARK_COLS, bench_pdf):
                actual = numeric_cell_value(ws, row, col)
                if expected is None:
                    if actual is not None:
                        checks.append(Check("error", f"{name} benchmark", f"{label} should be blank because the PDF reports no value."))
                elif actual is None:
                    checks.append(Check("warning", f"{name} benchmark", f"{label} is blank."))
                elif abs(float(actual) - expected) > tolerance:
                    checks.append(Check("error", f"{name} benchmark", f"{label} differs from PDF: workbook {float(actual) * 100:.2f}%, PDF {expected * 100:.2f}%."))
    if not any(check.level == "error" for check in checks):
        checks.append(Check("success", "Returns validation", "No return mismatches found against the PDF values that were extracted."))
    return checks


def numeric_cell_value(ws, row: int, col: int) -> float | None:
    value = ws.cell(row, col).value
    if value in (None, ""):
        return None
    if isinstance(value, str) and value.startswith("="):
        match = re.fullmatch(r"=([A-Z]+)(\d+)", value)
        if match and int(match.group(2)) == row:
            target = ws[f"{match.group(1)}{match.group(2)}"].value
            try:
                return float(target)
            except (TypeError, ValueError):
                return None
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def validate_allocations(wb) -> list[Check]:
    checks: list[Check] = []
    if "Allocations" not in wb.sheetnames:
        return [Check("warning", "Allocations", "Allocations sheet was not found.")]
    ws = wb["Allocations"]
    total_rows = []
    header_row = None
    for row in range(1, ws.max_row + 1):
        if norm(ws.cell(row, 1).value) == "ticker":
            header_row = row
        if "total %" in norm(ws.cell(row, 2).value):
            total_rows.append(row)
    if len(total_rows) > 1:
        return [Check("error", "Allocation totals", f"Duplicate Total % rows found at rows {', '.join(map(str, total_rows))}.")]
    total_row = total_rows[0] if total_rows else None
    if total_row is None or header_row is None:
        return [Check("warning", "Allocation totals", "Could not find allocation header and Total % rows.")]
    bad = []
    for col in range(4, ws.max_column + 1):
        bucket = ws.cell(header_row, col).value
        total = 0
        for row in range(header_row + 1, total_row):
            value = ws.cell(row, col).value
            if value not in (None, ""):
                try:
                    total += float(value)
                except (TypeError, ValueError):
                    pass
        if not bucket or total in (None, ""):
            continue
        try:
            if abs(float(total) - 1.0) > 0.000001:
                bad.append(f"{bucket}: {float(total) * 100:.2f}%")
        except (TypeError, ValueError):
            bad.append(f"{bucket}: not numeric")
    if bad:
        checks.append(Check("error", "Allocation totals", "; ".join(bad)))
    else:
        checks.append(Check("success", "Allocation totals", "All visible model allocations total 100%."))
    return checks


def validate_fund_lineups(wb) -> list[Check]:
    sheet_names = [name for name in ("Allocations", "Glidepath", "Relative Perf by Fund (U)") if name in wb.sheetnames]
    lineups = {}
    for sheet_name in sheet_names:
        ws = wb[sheet_name]
        header = find_ticker_header(ws)
        if header is not None:
            lineups[sheet_name] = set(ticker_rows(ws, header))
    if len(lineups) < 2:
        return [Check("warning", "Fund lineup", "Not enough matching sheets were available for a cross-sheet lineup check.")]
    reference_name, reference = next(iter(lineups.items()))
    differences = []
    for sheet_name, tickers in list(lineups.items())[1:]:
        if tickers != reference:
            missing = sorted(reference - tickers)
            extra = sorted(tickers - reference)
            detail = []
            if missing:
                detail.append(f"missing {', '.join(missing)}")
            if extra:
                detail.append(f"extra {', '.join(extra)}")
            differences.append(f"{sheet_name}: {', '.join(detail)}")
    if differences:
        return [Check("error", "Fund lineup mismatch", f"Compared with {reference_name}; " + "; ".join(differences))]
    return [Check("success", "Fund lineup", f"The same {len(reference)} funds appear across {', '.join(lineups)}.")]


def render_page(message: str = "", results: list[Check] | None = None, download: str = "") -> bytes:
    results = results or []
    result_html = ""
    if results:
        cards = []
        for check in results:
            cards.append(
                f'<li class="result {html.escape(check.level)}">'
                f'<span>{html.escape(check.level.title())}</span>'
                f'<strong>{html.escape(check.item)}</strong>'
                f'<p>{html.escape(check.detail)}</p>'
                f"</li>"
            )
        result_html = f'<section class="results"><h2>Validation Results</h2><ul>{"".join(cards)}</ul></section>'
    download_html = f'<a class="download" href="{APP_PATH}/download?file={html.escape(download)}">Download Updated Workbook</a>' if download else ""
    message_html = f'<div class="message">{html.escape(message)}</div>' if message else ""
    html_text = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Fih-nance Attribution analysis Updater</title>
  <link rel="stylesheet" href="/static/styles.css">
</head>
<body>
  <main>
    <header>
      <div class="brand-title">
        <div class="logo" aria-label="World Investment Advisors">
          <span>WIA</span>
        </div>
        <div>
          <p>World Investment Advisors</p>
          <h1>Fih-nance Attribution analysis Updater</h1>
        </div>
      </div>
      {download_html}
    </header>
    {message_html}
    <form method="post" action="{APP_PATH}/run" enctype="multipart/form-data">
      <label>
        <span>Quarter End Date</span>
        <input name="quarter_end" placeholder="06/30/2026" required>
      </label>
      <label>
        <span>Output File Name</span>
        <input name="output_name" value="AA Attribution Update" required>
      </label>
      <label>
        <span>Template Workbook</span>
        <input type="file" name="template" accept=".xlsx" required>
      </label>
      <label>
        <span>Morningstar Fund Export (Optional)</span>
        <input type="file" name="morningstar" accept=".xlsx,.xls">
      </label>
      <label>
        <span>Fund Return &amp; Benchmark PDF</span>
        <input type="file" name="underlying_pdf" accept=".pdf" required>
      </label>
      <label>
        <span>Asset Class Benchmark PDF (Optional)</span>
        <input type="file" name="asset_class_pdf" accept=".pdf">
      </label>
      <label>
        <span>Optional Allocation Workbook</span>
        <input type="file" name="allocations" accept=".xlsx,.xls">
      </label>
      <button type="submit">Run Update</button>
    </form>
    {result_html}
  </main>
</body>
</html>"""
    return html_text.encode("utf-8")


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == APP_PATH:
            self.respond(HTTPStatus.OK, render_page())
        elif parsed.path == "/static/styles.css":
            self.respond(HTTPStatus.OK, (APP_DIR / "static" / "styles.css").read_bytes(), "text/css")
        elif parsed.path == f"{APP_PATH}/download":
            params = parse_qs(parsed.query)
            filename = Path(params.get("file", [""])[0]).name
            file_path = OUTPUT_DIR / filename
            if not filename or not file_path.exists():
                self.respond(HTTPStatus.NOT_FOUND, b"File not found", "text/plain")
                return
            data = file_path.read_bytes()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        else:
            self.respond(HTTPStatus.NOT_FOUND, b"Private updater link required.", "text/plain")

    def do_POST(self):
        if urlparse(self.path).path != f"{APP_PATH}/run":
            self.respond(HTTPStatus.NOT_FOUND, b"Not found", "text/plain")
            return
        form = cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ={"REQUEST_METHOD": "POST", "CONTENT_TYPE": self.headers.get("Content-Type")})
        run_dir = RUN_DIR / uuid.uuid4().hex
        run_dir.mkdir(parents=True, exist_ok=True)

        try:
            quarter_end = form.getfirst("quarter_end", "").strip()
            output_name = form.getfirst("output_name", "AA Attribution Update").strip()
            template = self.save_upload(form, "template", run_dir)
            morningstar = self.save_upload(form, "morningstar", run_dir) if "morningstar" in form and getattr(form["morningstar"], "filename", "") else None
            underlying_pdf = self.save_upload(form, "underlying_pdf", run_dir)
            asset_class_pdf = self.save_upload(form, "asset_class_pdf", run_dir) if "asset_class_pdf" in form and getattr(form["asset_class_pdf"], "filename", "") else None
            allocations = self.save_upload(form, "allocations", run_dir) if "allocations" in form and getattr(form["allocations"], "filename", "") else None
            output_path, checks = update_workbook(template, morningstar, underlying_pdf, asset_class_pdf, quarter_end, output_name, allocations)
            if any(check.level == "error" for check in checks):
                output_path.unlink(missing_ok=True)
                self.respond(HTTPStatus.OK, render_page("Update stopped. Fix the errors below and run it again.", checks))
            else:
                self.respond(HTTPStatus.OK, render_page("Update complete.", checks, output_path.name))
        except Exception as exc:
            self.respond(HTTPStatus.OK, render_page(f"Update failed: {exc}"))

    @staticmethod
    def save_upload(form, field_name: str, run_dir: Path) -> Path:
        item = form[field_name]
        filename = safe_filename(Path(item.filename or field_name).name)
        path = run_dir / filename
        with path.open("wb") as handle:
            shutil.copyfileobj(item.file, handle)
        return path

    def respond(self, status: HTTPStatus, data: bytes, content_type: str = "text/html; charset=utf-8"):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)


def main():
    port = int(os.environ.get("PORT", "8765"))
    host = os.environ.get("HOST", "127.0.0.1")
    display_host = "127.0.0.1" if host in ("0.0.0.0", "") else host
    server = ThreadingHTTPServer((host, port), Handler)
    print(f"Fih-nance Attribution analysis Updater running at http://{display_host}:{port}{APP_PATH}")
    server.serve_forever()


if __name__ == "__main__":
    main()
