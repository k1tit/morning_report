#!/usr/bin/env python3
from __future__ import annotations

import argparse
import shutil
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from openpyxl import load_workbook

from create_report_folder import folder_name_for, format_date_ru

REPORT_ROOT = Path(r"\\runnvfd0\shared\BSO Russia\Master Data\Customers\Reports MD\NEWCUSTOMER_REPORT")
LINKS_DIR_NAME = "линки для базы"
XLSX_NAME = "1.XLSX"
SHEET_NAME = "Sheet3"
TERRITORY_HEADER = "Territory"
BP_TERRITORY_HEADER = "BP Territory"
SFALITE_NAME = "SFALite EXT Dummy"
NEW_CUSTOMER_PREFIX = "New_Customer and Activation_"
LOCAL_BASE = Path(r"C:\NEW_CUSTOMER_онлайн_________")


@dataclass
class LinksAnalysis:
    sfalite_territories: set[str] = field(default_factory=set)
    other_dup_territories: set[str] = field(default_factory=set)

    @property
    def mode(self) -> str:
        if self.other_dup_territories:
            return "other"
        if self.sfalite_territories:
            return "sfalite"
        return "none"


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


def classify_and_clean_links(links_file: Path) -> LinksAnalysis:
    wb = load_workbook(links_file)
    if SHEET_NAME not in wb.sheetnames:
        raise RuntimeError(f"Sheet '{SHEET_NAME}' not found in {links_file}")

    ws = wb[SHEET_NAME]
    territory_col, name_col = find_header_columns(ws)
    rows = collect_rows(ws, territory_col, name_col)
    groups = duplicate_groups(rows)
    analysis = LinksAnalysis()

    if not groups:
        print("No Territory duplicates on Sheet3.")
        wb.close()
        return analysis

    print(f"Found {len(groups)} Territory value(s) with duplicates.")
    to_delete: list[int] = []

    for territory, items in groups.items():
        sfalite = [i for i in items if i["name"] == SFALITE_NAME]
        others = [i for i in items if i["name"] != SFALITE_NAME]

        if sfalite and others:
            analysis.sfalite_territories.add(territory)
            for item in sfalite:
                print(
                    f"Auto-delete in 1.XLSX: Territory={territory}, "
                    f"row={item['row']}, name={item['name']}"
                )
                to_delete.append(item["row"])
            if len(others) > 1:
                analysis.other_dup_territories.add(territory)
            continue

        if sfalite and not others:
            analysis.sfalite_territories.add(territory)
            continue

        analysis.other_dup_territories.add(territory)
        print(f"Non-SFALite duplicate Territory: {territory}")
        for item in items:
            print(f"  row={item['row']}  name={item['name']!r}")

    if to_delete:
        for row_idx in sorted(set(to_delete), reverse=True):
            ws.delete_rows(row_idx, 1)
        wb.save(links_file)
        print(f"Saved cleaned 1.XLSX: {links_file}")
    else:
        print("1.XLSX left unchanged.")

    wb.close()
    return analysis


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


def _find_bp_territory_column(ws):
    used = ws.UsedRange
    if used is None:
        return None, None
    rows = used.Rows.Count
    cols = used.Columns.Count
    header_scan = min(rows, 30)
    for r in range(1, header_scan + 1):
        for c in range(1, cols + 1):
            value = ws.Cells(r, c).Value
            if value is None:
                continue
            if str(value).strip() == BP_TERRITORY_HEADER:
                return r, c
    return None, None


def _row_has_sfalite(ws, row: int, cols: int) -> bool:
    for c in range(1, cols + 1):
        value = ws.Cells(row, c).Value
        if value is None:
            continue
        if str(value).strip() == SFALITE_NAME:
            return True
    return False


def prepare_report_via_excel(
    path: Path,
    date_s: str,
    sfalite_territories: set[str] | None = None,
) -> None:
    import win32com.client as win32

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    wb = None
    try:
        wb = excel.Workbooks.Open(str(path.resolve()))

        if sfalite_territories:
            territories = {t.strip() for t in sfalite_territories}
            print(
                f"Filter BP Territory in report for: {', '.join(sorted(territories))}"
            )
            deleted = 0
            for ws in wb.Worksheets:
                header_row, bp_col = _find_bp_territory_column(ws)
                if header_row is None or bp_col is None:
                    continue
                used = ws.UsedRange
                last_row = used.Row + used.Rows.Count - 1
                last_col = used.Column + used.Columns.Count - 1
                for row in range(last_row, header_row, -1):
                    bp_value = ws.Cells(row, bp_col).Value
                    if bp_value is None:
                        continue
                    if str(bp_value).strip() not in territories:
                        continue
                    if not _row_has_sfalite(ws, row, last_col):
                        continue
                    ws.Rows(row).Delete()
                    deleted += 1
                print(f"Sheet '{ws.Name}': deleted {deleted} SFALite row(s)")
                break
            else:
                raise RuntimeError(
                    f"Column '{BP_TERRITORY_HEADER}' not found in {path}"
                )

        ws = wb.ActiveSheet
        ws.Range("H2").Value = f"Date: {date_s}"
        wb.Save()
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        excel.ScreenUpdating = True
        excel.Quit()


def copy_and_prepare_report(
    src: Path,
    dest_dir: Path,
    report_day: date,
    sfalite_territories: set[str] | None = None,
) -> Path:
    date_s = format_date_ru(report_day)
    dest = dest_dir / f"{NEW_CUSTOMER_PREFIX}{date_s}{src.suffix}"
    shutil.copy2(src, dest)
    prepare_report_via_excel(dest, date_s, sfalite_territories=sfalite_territories)
    print(f"Saved report: {dest}")
    return dest


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Clean Territory duplicates and prepare New Customer report"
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
    analysis = LinksAnalysis()

    if not args.skip_links:
        links_dir = args.report_root / LINKS_DIR_NAME
        links_file = links_dir / XLSX_NAME
        if not links_file.is_file():
            raise FileNotFoundError(f"Links file not found: {links_file}")
        analysis = classify_and_clean_links(links_file)

    if args.skip_copy:
        return

    dest_dir = ensure_local_folder(args.local_base, today)

    if analysis.mode == "other":
        print(
            "Duplicates without SFALite EXT Dummy -> empty local New_Customer file."
        )
        src = find_local_report(args.local_base)
        copy_and_prepare_report(src, dest_dir, report_day)
        return

    if analysis.mode == "sfalite":
        print(
            "SFALite duplicates -> network New_Customer, "
            "drop SFALite rows by BP Territory."
        )
        src = find_network_report(args.report_root, today)
        copy_and_prepare_report(
            src,
            dest_dir,
            report_day,
            sfalite_territories=analysis.sfalite_territories,
        )
        return

    print("No duplicates -> network New_Customer report.")
    src = find_network_report(args.report_root, today)
    copy_and_prepare_report(src, dest_dir, report_day)


if __name__ == "__main__":
    main()
