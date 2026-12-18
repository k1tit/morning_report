#!/usr/bin/env python3
from __future__ import annotations

import argparse
import shutil
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

from openpyxl import load_workbook

from create_report_folder import folder_name_for, format_date_ru

REPORT_ROOT = Path(r"\\runnvfd0\shared\BSO Russia\Master Data\Customers\Reports MD\NEWCUSTOMER_REPORT")
LINKS_DIR_NAME = "линки для базы"
XLSX_NAME = "1.XLSX"
SHEET_NAME = "Sheet3"
TERRITORY_HEADER = "Territory"
SFALITE_NAME = "SFALite EXT Dummy"
NEW_CUSTOMER_PREFIX = "New_Customer and Activation_"
LOCAL_BASE = Path(r"C:\NEW_CUSTOMER_онлайн_________")


def report_date_for(today: date) -> date:
    return today - timedelta(days=1)


def find_header_columns(ws) -> tuple[int, int]:
    headers = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(1, col).value
        if value is None:
            continue
        headers[str(value).strip()] = col

    if TERRITORY_HEADER not in headers:
        raise RuntimeError(
            f"Column '{TERRITORY_HEADER}' not found on {SHEET_NAME}. "
            f"Headers: {sorted(headers)}"
        )

    territory_col = headers[TERRITORY_HEADER]
    other_cols = [c for c in range(1, ws.max_column + 1) if c != territory_col]
    if not other_cols:
        raise RuntimeError(f"{SHEET_NAME} must have a second column besides Territory")
    return territory_col, other_cols[0]


def collect_rows(ws, territory_col: int, name_col: int) -> list[dict]:
    rows = []
    for row in range(2, ws.max_row + 1):
        territory = ws.cell(row, territory_col).value
        name = ws.cell(row, name_col).value
        if territory is None and name is None:
            continue
        territory_s = "" if territory is None else str(territory).strip()
        name_s = "" if name is None else str(name).strip()
        if not territory_s:
            continue
        rows.append({"row": row, "territory": territory_s, "name": name_s})
    return rows


def duplicate_groups(rows: list[dict]) -> dict[str, list[dict]]:
    by_territory: dict[str, list[dict]] = defaultdict(list)
    for item in rows:
        by_territory[item["territory"]].append(item)
    return {k: v for k, v in by_territory.items() if len(v) > 1}


def choose_rows_to_delete(groups: dict[str, list[dict]]) -> list[int]:
    to_delete: list[int] = []

    for territory, items in groups.items():
        sfalite = [i for i in items if i["name"] == SFALITE_NAME]
        others = [i for i in items if i["name"] != SFALITE_NAME]

        if sfalite and others:
            for item in sfalite:
                print(
                    f"Auto-delete: Territory={territory}, "
                    f"row={item['row']}, name={item['name']}"
                )
                to_delete.append(item["row"])
            leftover = others
            if len(leftover) <= 1:
                continue
            items = leftover
        elif sfalite and not others:
            if len(sfalite) > 1:
                items = sfalite
            else:
                continue
        else:
            items = items

        print(f"\nDuplicate Territory: {territory}")
        for idx, item in enumerate(items, start=1):
            print(f"  [{idx}] row={item['row']}  name={item['name']!r}")

        while True:
            answer = input(
                "Enter numbers to delete (comma-separated), "
                "'all-but-1' keep first, or 'skip': "
            ).strip().lower()
            if answer in {"skip", "s"}:
                break
            if answer in {"all-but-1", "keep-first"}:
                to_delete.extend(i["row"] for i in items[1:])
                break
            try:
                picks = [int(x.strip()) for x in answer.split(",") if x.strip()]
            except ValueError:
                print("Invalid input.")
                continue
            if not picks or any(p < 1 or p > len(items) for p in picks):
                print("Pick valid numbers from the list.")
                continue
            if len(picks) >= len(items):
                print("Cannot delete all rows for a Territory. Leave at least one.")
                continue
            to_delete.extend(items[p - 1]["row"] for p in picks)
            break

    return sorted(set(to_delete), reverse=True)


def process_links_file(links_file: Path) -> bool:
    """Clean Sheet3 Territory duplicates. Returns True if duplicates existed."""
    wb = load_workbook(links_file)
    if SHEET_NAME not in wb.sheetnames:
        raise RuntimeError(f"Sheet '{SHEET_NAME}' not found in {links_file}")

    ws = wb[SHEET_NAME]
    territory_col, name_col = find_header_columns(ws)
    rows = collect_rows(ws, territory_col, name_col)
    groups = duplicate_groups(rows)

    if not groups:
        print("No Territory duplicates on Sheet3.")
        wb.close()
        return False

    print(f"Found {len(groups)} Territory value(s) with duplicates.")
    to_delete = choose_rows_to_delete(groups)
    if not to_delete:
        print("No rows deleted. Links file left unchanged.")
        wb.close()
        return True

    for row_idx in to_delete:
        ws.delete_rows(row_idx, 1)

    wb.save(links_file)
    wb.close()
    print(f"Saved cleaned file: {links_file}")
    return True


def pick_new_customer_file(directory: Path) -> Path:
    if not directory.is_dir():
        raise RuntimeError(f"Folder not found: {directory}")

    matches = sorted(
        p for p in directory.iterdir()
        if p.is_file() and p.name.startswith(NEW_CUSTOMER_PREFIX)
    )
    if not matches:
        raise RuntimeError(
            f"File starting with '{NEW_CUSTOMER_PREFIX}' not found in {directory}"
        )
    if len(matches) > 1:
        print("Multiple matches, using first:")
        for m in matches:
            print(f"  - {m.name}")
    return matches[0]


def find_network_report(report_root: Path, today: date) -> Path:
    day_dir = report_root / str(today.year) / format_date_ru(today)
    return pick_new_customer_file(day_dir)


def find_local_report(local_base: Path) -> Path:
    return pick_new_customer_file(local_base)


def ensure_local_folder(local_base: Path, today: date) -> Path:
    name = folder_name_for(today)
    if name is None:
        raise RuntimeError("Weekend: local report folder is not created.")
    target = local_base / name
    target.mkdir(parents=True, exist_ok=True)
    return target


def stamp_report_date_via_excel(path: Path, date_s: str) -> None:
    """Set H2 via Excel COM so slicers/pivots are preserved (openpyxl strips them)."""
    import win32com.client as win32

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = None
    try:
        wb = excel.Workbooks.Open(str(path.resolve()))
        ws = wb.ActiveSheet
        ws.Range("H2").Value = f"Date: {date_s}"
        wb.Save()
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        excel.Quit()


def copy_and_stamp_report(src: Path, dest_dir: Path, report_day: date) -> Path:
    date_s = format_date_ru(report_day)
    dest = dest_dir / f"{NEW_CUSTOMER_PREFIX}{date_s}{src.suffix}"
    shutil.copy2(src, dest)
    stamp_report_date_via_excel(dest, date_s)
    print(f"Saved report: {dest}")
    return dest


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Clean Territory duplicates and copy New Customer report"
    )
    parser.add_argument("--report-root", type=Path, default=REPORT_ROOT)
    parser.add_argument("--local-base", type=Path, default=LOCAL_BASE)
    parser.add_argument(
        "--skip-links",
        action="store_true",
        help="Skip 1.XLSX Territory duplicate check",
    )
    parser.add_argument(
        "--skip-copy",
        action="store_true",
        help="Skip New_Customer file copy",
    )
    args = parser.parse_args()

    today = date.today()
    report_day = report_date_for(today)
    had_duplicates = False

    if not args.skip_links:
        links_dir = args.report_root / LINKS_DIR_NAME
        links_file = links_dir / XLSX_NAME
        if not links_file.is_file():
            raise FileNotFoundError(f"Links file not found: {links_file}")
        had_duplicates = process_links_file(links_file)

    if args.skip_copy:
        return

    if had_duplicates:
        print("Duplicates were present -> take local New_Customer file.")
        src = find_local_report(args.local_base)
    else:
        print("No duplicates -> take network New_Customer report.")
        src = find_network_report(args.report_root, today)

    print(f"Source: {src}")
    dest_dir = ensure_local_folder(args.local_base, today)
    copy_and_stamp_report(src, dest_dir, report_day)


if __name__ == "__main__":
    main()
