from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from collections import defaultdict
import os

MONTH_SHEETS = [
    "01_Jan",
    "02_Feb",
    "03_Mar",
    "04_Apr",
    "05_May",
    "06_Jun",
    "07_Jul",
    "08_Aug",
    "09_Sep",
    "10_Oct",
    "11_Nov",
    "12_Dec",
]
CATEGORIES = [
    "Supermarket",
    "Dining",
    "Transport",
    "Utilities",
    "Health",
    "Shopping",
    "Other",
]
SUPERMARKETS = ["REWE", "LIDL", "DM", "ALDI", "EDEKA"]

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
BOLD_FONT = Font(bold=True)


def _style_header(ws, headers: list[str]) -> None:
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")


def _month_sheet_name(date_str: str) -> str:
    month_num = int(date_str.split("-")[1])
    return MONTH_SHEETS[month_num - 1]


def init_expenses_workbook(path: Path) -> None:
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"

    _style_header(summary, ["Month", "Total (€)"])
    for i, m in enumerate(MONTH_SHEETS, start=2):
        summary.cell(row=i, column=1, value=m)
        summary.cell(row=i, column=2, value=f"=SUM('{m}'!D2:D1000)").number_format = (
            "#,##0.00"
        )

    summary.cell(row=14, column=1, value="ANNUAL TOTAL").font = BOLD_FONT
    total_cell = summary.cell(row=14, column=2, value="=SUM(B2:B13)")
    total_cell.font = BOLD_FONT
    total_cell.number_format = "#,##0.00"

    summary.cell(row=1, column=4, value="Category").fill = HEADER_FILL
    summary.cell(row=1, column=4).font = HEADER_FONT
    summary.cell(row=1, column=5, value="Annual Total (€)").fill = HEADER_FILL
    summary.cell(row=1, column=5).font = HEADER_FONT

    for idx, cat in enumerate(CATEGORIES, start=2):
        summary.cell(row=idx, column=4, value=cat)
        formula = "+".join(
            [f"SUMIF('{m}'!C2:C1000, D{idx}, '{m}'!D2:D1000)" for m in MONTH_SHEETS]
        )
        summary.cell(row=idx, column=5, value=f"={formula}").number_format = "#,##0.00"

    for m in MONTH_SHEETS:
        ws = wb.create_sheet(title=m)
        _style_header(
            ws, ["Date", "Store", "Category", "Amount (€)", "Source", "Receipt File"]
        )

    wb.save(path)


def init_supermarket_workbook(path: Path) -> None:
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"

    headers = ["Month"] + SUPERMARKETS + ["Monthly Total (€)"]
    _style_header(summary, headers)

    for i, m in enumerate(MONTH_SHEETS, start=2):
        summary.cell(row=i, column=1, value=m)
        for s_idx, store in enumerate(SUPERMARKETS, start=2):
            summary.cell(
                row=i,
                column=s_idx,
                value=f"=SUMIF('{m}'!B2:B2000, \"{store}\", '{m}'!E2:E2000)",
            ).number_format = "#,##0.00"
        summary.cell(
            row=i, column=len(headers), value=f"=SUM(B{i}:F{i})"
        ).number_format = "#,##0.00"

    summary.cell(row=14, column=1, value="ANNUAL TOTAL").font = BOLD_FONT
    for c in range(2, len(headers) + 1):
        col_letter = chr(64 + c)
        cell = summary.cell(
            row=14, column=c, value=f"=SUM({col_letter}2:{col_letter}13)"
        )
        cell.font = BOLD_FONT
        cell.number_format = "#,##0.00"

    for m in MONTH_SHEETS:
        ws = wb.create_sheet(title=m)
        _style_header(
            ws, ["Date", "Store", "Item", "Qty", "Price (€)", "Item Category"]
        )

    wb.save(path)


def detect_supermarket(store_name: str) -> str | None:
    upper = store_name.upper()
    for sm in SUPERMARKETS:
        if sm in upper:
            return sm
    return None


def add_expense(
    nas_dir: Path,
    date_str: str,
    store: str,
    category: str,
    amount: float,
    source: str,
    receipt_file: str = "",
) -> str:
    year = int(date_str[:4])
    path = nas_dir / f"expenses_{year}.xlsx"
    if not path.exists():
        init_expenses_workbook(path)

    wb = load_workbook(path)
    ws = wb[_month_sheet_name(date_str)]

    for row in ws.iter_rows(min_row=2, values_only=False):
        r_date, r_store, _, r_amount, _, r_file = [c.value for c in row[:6]]
        if (
            r_date == date_str
            and r_amount is not None
            and abs(float(r_amount) - float(amount)) < 0.02
        ):
            if r_store and store.lower() in str(r_store).lower():
                if receipt_file and not r_file:
                    row[5].value = receipt_file
                    wb.save(path)
                return "merged_duplicate"

    ws.append(
        [date_str, store, category, round(float(amount), 2), source, receipt_file]
    )
    wb.save(path)
    return "added"


MONTH_SHEETS = [
    "01_Jan",
    "02_Feb",
    "03_Mar",
    "04_Apr",
    "05_May",
    "06_Jun",
    "07_Jul",
    "08_Aug",
    "09_Sep",
    "10_Oct",
    "11_Nov",
    "12_Dec",
]


def add_supermarket_items(nas_dir: str, date_str: str, store: str, items: list) -> int:
    if not items:
        return 0

    year = date_str[:4]
    month_idx = int(date_str[5:7]) - 1
    month_sheet = MONTH_SHEETS[month_idx]
    filepath = os.path.join(nas_dir, f"supermarket_{year}.xlsx")

    if os.path.exists(filepath):
        wb = load_workbook(filepath)
    else:
        wb = Workbook()
        wb.active.title = "Summary"
        for m in MONTH_SHEETS:
            ws_m = wb.create_sheet(m)
            ws_m.append(["Date", "Store", "Item", "Qty", "Price (€)", "Item Category"])

    if month_sheet not in wb.sheetnames:
        ws = wb.create_sheet(month_sheet)
        ws.append(["Date", "Store", "Item", "Qty", "Price (€)", "Item Category"])
    else:
        ws = wb[month_sheet]

    added = 0
    for item in items:
        name = item.get("normalized_name") or item.get("name") or "Unknown"
        qty = float(item.get("qty") or 1)
        price = float(item.get("price") or 0)
        cat = item.get("category") or "Other"
        ws.append([date_str, store, name, qty, round(price, 2), cat])
        added += 1

    # Rebuild Yearly Products summary from the 12 monthly sheets ONLY (never Summary)
    stats = {}
    for m in MONTH_SHEETS:
        if m not in wb.sheetnames:
            continue
        for row in wb[m].iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 5 or not row[2]:
                continue
            prod = str(row[2]).strip()
            if not prod or prod.startswith("="):
                continue
            try:
                q = float(row[3] or 0)
                p = float(row[4] or 0)
            except (ValueError, TypeError):
                continue
            entry = stats.setdefault(prod, {"times": 0, "qty": 0.0, "total": 0.0})
            entry["times"] += 1
            entry["qty"] += q
            entry["total"] += p

    if "Yearly Products" in wb.sheetnames:
        del wb["Yearly Products"]
    ws_sum = wb.create_sheet("Yearly Products")
    ws_sum.append(["Product", "Times Bought", "Total Qty", "Total Spent (€)"])
    for prod, s in sorted(stats.items(), key=lambda x: x[1]["times"], reverse=True):
        ws_sum.append([prod, s["times"], round(s["qty"], 2), round(s["total"], 2)])

    wb.save(filepath)
    return added


def add_fuel_entry(
    nas_dir,
    date_str: str,
    station: str,
    fuel_type: str,
    liters: float,
    price_per_liter_eur: float,
    total_eur: float,
    original_currency: str = "EUR",
    original_amount: float | None = None,
) -> None:
    year = date_str[:4]
    path = nas_dir / f"fuel_{year}.xlsx"

    if path.exists():
        wb = load_workbook(path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Fuel"
        ws.append(
            [
                "Date",
                "Station",
                "Fuel Type",
                "Liters",
                "EUR / Liter",
                "Total (EUR)",
                "Original Currency",
                "Original Amount",
            ]
        )

    ws.append(
        [
            date_str,
            station,
            fuel_type,
            round(liters, 3),
            round(price_per_liter_eur, 3),
            round(total_eur, 2),
            original_currency,
            round(original_amount if original_amount is not None else total_eur, 2),
        ]
    )
    wb.save(path)
