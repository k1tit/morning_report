#!/usr/bin/env python3
from __future__ import annotations

import argparse
import shutil
import tempfile
import time
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

from create_report_folder import folder_name_for, format_date_ru

REPORT_ROOT = Path(r"\\runnvfd0\shared\BSO Russia\Master Data\Customers\Reports MD\NEWCUSTOMER_REPORT")
LINKS_DIR_NAME = "линки для базы"
XLSX_NAME = "1.XLSX"
SHEET_NAME = "Sheet3"
TERRITORY_HEADER = "Territory"
BP_TERRITORY_HEADER = "BP Territory"
BP_TERRITORY_DESCRIPTION_HEADER = "BP Territory DESCRIPTION"
CUSTOMER_HEADER = "Customer"
CUSTOMER_FILE_NAME = "Customer.xlsx"
NEW_CUSTOMER_FILE_NAME = "New_Customer.xlsx"
QUALITY_COLUMNS = [
    "PostalCode",
    "Delivery address",
    "Legal address",
    "Tax Number 1",
    "CGrp",
    "Customer GroupN",
    "A7",
    "STCNName",
    "TRADE NAME",
    "Trade Name ISCOM_N",
    "SDst",
    "Sales DistrictN",
    "CH_Name_Cust.Hier_Name",
    "Cust#Hier_Name",
    "CH_Name_1_Cust.Hier_Name",
    "Cust#Hier_Name1",
    "Classification",
    "PY",
    "Name2",
    "PayT",
    "TofP_Name",
    "OrBlk",
    "Block_BlockN",
    "OrBlk2",
    "Block_1_BlockN",
    "Grp4",
    "CG4N",
    "TERRID",
    "DESCRIPTION",
]
QUALITY_COLUMN_ALIASES = {
    "Classification": ["Classification", "Сlassification"],
}
BLOCK_COLUMNS = ["OrBlk", "Block_BlockN", "OrBlk2", "Block_1_BlockN"]
BLOCK_VALUES = {"S", "S1"}
SFALITE_NAME = "SFALite EXT Dummy"
NEW_CUSTOMER_PREFIX = "New_Customer and Activation_"
LOCAL_BASE = Path(r"C:\NEW_CUSTOMER_онлайн_________")
BD_STRUCTURE_NAME = "Russia BD Structure Actual.xlsx"
BD_STRUCTURE_FALLBACK_NAME = "Russia BD Structure Actual.xlsm"
BP_TERRITORY_ID_HEADER = "BP territory id"


@dataclass
class LinksAnalysis:
    sfalite_territories: set[str] = field(default_factory=set)
    other_dup_territories: set[str] = field(default_factory=set)
    keep_fio: dict[str, str] = field(default_factory=dict)
    drop_fio: dict[str, set[str]] = field(default_factory=dict)

    @property
    def mode(self) -> str:
        if self.other_dup_territories:
            return "other"
        if self.keep_fio:
            return "fio"
        if self.sfalite_territories:
            return "sfalite"
        return "none"


def report_stamp_for(today: date) -> str:
    stamp = folder_name_for(today)
    if stamp is None:
        raise RuntimeError("Weekend: report stamp is not defined.")
    return stamp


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


def normalize_text(value: object) -> str:
    return " ".join(str(value).split()).casefold()


def names_match(left: object, right: object) -> bool:
    a = normalize_text(left)
    b = normalize_text(right)
    if not a or not b:
        return False
    if a == b:
        return True
    return sorted(a.split()) == sorted(b.split())


def description_matches_fio(description: object, fio: object) -> bool:
    if names_match(description, fio):
        return True
    desc = normalize_text(description)
    name = normalize_text(fio)
    if not desc or not name:
        return False
    if name in desc:
        return True
    tokens = name.split()
    desc_tokens = set(desc.split())
    return bool(tokens) and all(token in desc_tokens for token in tokens)


def territory_match(value: object, territory: str) -> bool:
    return normalize_text(value) == normalize_text(territory)


def _is_com_busy(exc: BaseException) -> bool:
    text = str(exc).casefold()
    return "rejected by callee" in text or "-2147418111" in text


def com_retry(func, attempts: int = 30, delay: float = 0.3):
    last_exc: BaseException | None = None
    for _ in range(attempts):
        try:
            return func()
        except Exception as exc:
            last_exc = exc
            if not _is_com_busy(exc):
                raise
            time.sleep(delay)
    raise last_exc  # type: ignore[misc]


def _as_grid(values) -> list[tuple]:
    if values is None:
        return []
    if not isinstance(values, tuple):
        return [(values,)]
    if values and not isinstance(values[0], tuple):
        return [values]
    return list(values)


def index_bd_rows(rows: list[tuple], sheet_name: str) -> dict[str, set[str]] | None:
    header_row = None
    territory_col = None
    scan = min(len(rows), 30)
    for r in range(scan):
        for c, value in enumerate(rows[r]):
            if value is None:
                continue
            if str(value).strip().casefold() == BP_TERRITORY_ID_HEADER.casefold():
                header_row = r
                territory_col = c
                break
        if territory_col is not None:
            break
    if header_row is None or territory_col is None:
        return None

    print(
        f"BD structure: sheet '{sheet_name}', "
        f"column '{BP_TERRITORY_ID_HEADER}'"
    )
    index: dict[str, set[str]] = defaultdict(set)
    for row in rows[header_row + 1 :]:
        if territory_col >= len(row):
            continue
        territory = row[territory_col]
        if territory is None:
            continue
        territory_s = str(territory).strip()
        if not territory_s:
            continue
        key = normalize_text(territory_s)
        for c, value in enumerate(row):
            if c == territory_col or value is None:
                continue
            name = str(value).strip()
            if name:
                index[key].add(name)
    return index


def load_bd_territory_names_openpyxl(bd_path: Path) -> dict[str, set[str]] | None:
    wb = load_workbook(bd_path, read_only=True, data_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows = [tuple(row) for row in ws.iter_rows(values_only=True)]
            index = index_bd_rows(rows, sheet_name)
            if index is None:
                continue
            if index:
                return index
            print("BD structure via openpyxl has headers but no cached values.")
            return None
        raise RuntimeError(
            f"Column '{BP_TERRITORY_ID_HEADER}' not found in {bd_path}"
        )
    finally:
        wb.close()


def load_bd_territory_names_excel(bd_path: Path) -> dict[str, set[str]]:
    import win32com.client as win32

    excel = win32.DispatchEx("Excel.Application")
    com_retry(lambda: setattr(excel, "Visible", False))
    com_retry(lambda: setattr(excel, "DisplayAlerts", False))
    com_retry(lambda: setattr(excel, "ScreenUpdating", False))
    com_retry(lambda: setattr(excel, "EnableEvents", False))
    com_retry(lambda: setattr(excel, "AskToUpdateLinks", False))
    try:
        excel.AutomationSecurity = 3
    except Exception:
        pass

    wb = None
    try:
        wb = com_retry(
            lambda: excel.Workbooks.Open(
                str(bd_path.resolve()),
                UpdateLinks=0,
                ReadOnly=True,
            )
        )
        for i in range(1, wb.Worksheets.Count + 1):
            ws = wb.Worksheets(i)
            used = com_retry(lambda ws=ws: ws.UsedRange.Value)
            index = index_bd_rows(_as_grid(used), ws.Name)
            if index is not None:
                return index
        raise RuntimeError(
            f"Column '{BP_TERRITORY_ID_HEADER}' not found in {bd_path}"
        )
    finally:
        if wb is not None:
            try:
                com_retry(lambda: wb.Close(SaveChanges=False))
            except Exception:
                pass
        try:
            com_retry(lambda: excel.Quit())
        except Exception:
            pass


def resolve_bd_structure_path(bd_path: Path) -> Path:
    if bd_path.is_file():
        return bd_path
    alt = bd_path.with_suffix(".xlsm" if bd_path.suffix.lower() == ".xlsx" else ".xlsx")
    if alt.is_file():
        print(f"BD structure fallback: {alt}")
        return alt
    fallback = bd_path.parent / BD_STRUCTURE_FALLBACK_NAME
    if fallback.is_file():
        print(f"BD structure fallback: {fallback}")
        return fallback
    raise FileNotFoundError(
        f"BD structure file not found: {bd_path} "
        f"(also checked {alt.name} and {BD_STRUCTURE_FALLBACK_NAME})"
    )


def load_bd_territory_names(bd_path: Path) -> dict[str, set[str]]:
    bd_path = resolve_bd_structure_path(bd_path)
    print(f"BD structure original stays closed: {bd_path}")

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp) / bd_path.name
        shutil.copy2(bd_path, tmp_path)
        print(f"BD structure read from temp copy: {tmp_path}")

        try:
            index = load_bd_territory_names_openpyxl(tmp_path)
            if index:
                print("BD structure read via openpyxl from temp copy.")
                return index
        except Exception as exc:
            print(f"openpyxl read failed ({exc}), fallback to Excel COM on temp copy.")

        print("BD structure read via Excel COM from temp copy.")
        return load_bd_territory_names_excel(tmp_path)


def fio_in_bd(name: str, names_in_bd: set[str]) -> bool:
    return any(names_match(name, candidate) for candidate in names_in_bd)


def resolve_other_duplicates(
    territory: str,
    items: list[dict],
    bd_index: dict[str, set[str]],
) -> tuple[list[int], bool, str | None, set[str]]:
    names_in_bd = bd_index.get(normalize_text(territory), set())
    print(f"BD lookup Territory={territory}")
    if not names_in_bd:
        print("  Territory not found in Russia BD Structure Actual")
        for item in items:
            print(f"  row={item['row']}  name={item['name']!r}")
        return [], False, None, set()

    matched = [i for i in items if fio_in_bd(i["name"], names_in_bd)]
    unmatched = [i for i in items if not fio_in_bd(i["name"], names_in_bd)]

    for item in matched:
        print(f"  keep:   row={item['row']}  name={item['name']!r}")
    for item in unmatched:
        print(f"  delete: row={item['row']}  name={item['name']!r}")

    if len(matched) == 1 and unmatched:
        drop_names = {i["name"] for i in unmatched}
        return [i["row"] for i in unmatched], True, matched[0]["name"], drop_names

    print("  unresolved: BD structure did not leave exactly one person")
    return [], False, None, set()


def classify_and_clean_links(links_file: Path, bd_path: Path) -> LinksAnalysis:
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
    bd_index: dict[str, set[str]] | None = None

    def ensure_bd_index() -> dict[str, set[str]]:
        nonlocal bd_index
        if bd_index is None:
            print(f"Open BD structure via temp copy: {bd_path}")
            bd_index = load_bd_territory_names(bd_path)
        return bd_index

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
            leftover = others
        elif sfalite and not others:
            analysis.sfalite_territories.add(territory)
            continue
        else:
            leftover = items

        if len(leftover) <= 1:
            continue

        print(f"Non-SFALite duplicate Territory: {territory}")
        for item in leftover:
            print(f"  row={item['row']}  name={item['name']!r}")

        delete_rows, resolved, keep_name, drop_names = resolve_other_duplicates(
            territory, leftover, ensure_bd_index()
        )
        if resolved and keep_name is not None:
            to_delete.extend(delete_rows)
            analysis.keep_fio[territory] = keep_name
            analysis.drop_fio[territory] = drop_names
        else:
            analysis.other_dup_territories.add(territory)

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


def today_network_dir(report_root: Path, today: date) -> Path:
    return report_root / str(today.year) / format_date_ru(today)


def find_network_report(report_root: Path, today: date) -> Path:
    return pick_new_customer_file(today_network_dir(report_root, today))


def find_customer_file(report_root: Path, today: date) -> Path:
    path = today_network_dir(report_root, today) / CUSTOMER_FILE_NAME
    if not path.is_file():
        raise FileNotFoundError(f"Customer file not found: {path}")
    return path


def find_new_customer_source(report_root: Path, today: date) -> Path:
    return today_network_dir(report_root, today) / NEW_CUSTOMER_FILE_NAME


def header_key(value: object) -> str:
    text = str(value).strip()
    text = text.replace("С", "C").replace("с", "c")
    return " ".join(text.split()).casefold()


def is_empty_cell(value: object) -> bool:
    if value is None:
        return True
    return str(value).strip() == ""


def find_quality_sheet(wb):
    wanted = {header_key(name) for name in QUALITY_COLUMNS}
    wanted.update(header_key(alias) for aliases in QUALITY_COLUMN_ALIASES.values() for alias in aliases)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row_idx, row in enumerate(ws.iter_rows(max_row=30, values_only=True), start=1):
            keys = {header_key(v) for v in row if v is not None and str(v).strip()}
            if wanted & keys:
                return ws, row_idx, row
    return None, None, None


def map_quality_headers(header_row: tuple) -> dict[str, int]:
    found: dict[str, int] = {}
    normalized = {}
    for idx, value in enumerate(header_row):
        if value is None or str(value).strip() == "":
            continue
        normalized[header_key(value)] = idx

    for column in QUALITY_COLUMNS:
        aliases = QUALITY_COLUMN_ALIASES.get(column, [column])
        for alias in aliases:
            idx = normalized.get(header_key(alias))
            if idx is not None:
                found[column] = idx
                break
    customer_idx = normalized.get(header_key(CUSTOMER_HEADER))
    if customer_idx is not None:
        found[CUSTOMER_HEADER] = customer_idx
    return found


def print_new_customer_quality(report_root: Path, today: date) -> None:
    src = find_new_customer_source(report_root, today)
    print("")
    print("=== New_Customer.xlsx quality check ===")
    print(f"File: {src}")
    if not src.is_file():
        print("New_Customer.xlsx not found, quality check skipped.")
        return

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp) / src.name
        shutil.copy2(src, tmp_path)
        wb = load_workbook(tmp_path, read_only=True, data_only=True)
        try:
            ws, header_row_idx, header_row = find_quality_sheet(wb)
            if ws is None or header_row_idx is None or header_row is None:
                print("Quality columns not found in New_Customer.xlsx.")
                return

            print(f"Sheet: {ws.title}, header row: {header_row_idx}")
            columns = map_quality_headers(tuple(header_row))
            missing = [name for name in QUALITY_COLUMNS if name not in columns]
            if missing:
                print("Missing columns:")
                for name in missing:
                    print(f"  - {name}")

            empty_hits: dict[str, list[str]] = {name: [] for name in QUALITY_COLUMNS if name in columns}
            block_hits: list[str] = []
            customer_idx = columns.get(CUSTOMER_HEADER)

            for excel_row, row in enumerate(
                ws.iter_rows(min_row=header_row_idx + 1, values_only=True),
                start=header_row_idx + 1,
            ):
                values = tuple(row)
                if customer_idx is not None:
                    customer = values[customer_idx] if customer_idx < len(values) else None
                    if is_empty_cell(customer):
                        continue
                    customer_s = str(customer).strip()
                else:
                    if all(is_empty_cell(v) for v in values):
                        continue
                    customer_s = ""

                row_label = f"row={excel_row}"
                if customer_s:
                    row_label += f" Customer={customer_s}"

                for name in QUALITY_COLUMNS:
                    idx = columns.get(name)
                    if idx is None:
                        continue
                    value = values[idx] if idx < len(values) else None
                    if is_empty_cell(value):
                        empty_hits[name].append(row_label)

                for name in BLOCK_COLUMNS:
                    idx = columns.get(name)
                    if idx is None:
                        continue
                    value = values[idx] if idx < len(values) else None
                    if is_empty_cell(value):
                        continue
                    block = str(value).strip().upper()
                    if block in BLOCK_VALUES:
                        block_hits.append(f"{row_label} {name}={block}")

            print("Empty values:")
            empty_found = False
            for name in QUALITY_COLUMNS:
                hits = empty_hits.get(name)
                if not hits:
                    continue
                empty_found = True
                print(f"  {name}: {len(hits)}")
                for hit in hits:
                    print(f"    {hit}")
            if not empty_found:
                print("  none")

            print("Blocks S / S1:")
            if block_hits:
                for hit in block_hits:
                    print(f"  {hit}")
            else:
                print("  none")
        finally:
            wb.close()


def find_local_report(local_base: Path) -> Path:
    return pick_new_customer_file(local_base)


def ensure_local_folder(local_base: Path, today: date) -> Path:
    name = folder_name_for(today)
    if name is None:
        raise RuntimeError("Weekend: local report folder is not created.")
    target = local_base / name
    target.mkdir(parents=True, exist_ok=True)
    return target


def _used_bounds(ws):
    used = ws.UsedRange
    if used is None:
        return None
    start_row = used.Row
    start_col = used.Column
    last_row = start_row + used.Rows.Count - 1
    last_col = start_col + used.Columns.Count - 1
    return start_row, start_col, last_row, last_col


def _find_header_cell(ws, header: str, scan_rows: int = 30):
    bounds = _used_bounds(ws)
    if bounds is None:
        return None, None
    start_row, start_col, last_row, last_col = bounds
    header_scan = min(last_row, start_row + scan_rows - 1)
    for r in range(start_row, header_scan + 1):
        for c in range(start_col, last_col + 1):
            value = ws.Cells(r, c).Value
            if value is None:
                continue
            if str(value).strip().casefold() == header.casefold():
                return r, c
    return None, None


def _count_filled_column(ws, header_row: int, col: int) -> int:
    used = ws.UsedRange
    last_row = used.Row + used.Rows.Count - 1
    count = 0
    for row in range(header_row + 1, last_row + 1):
        value = ws.Cells(row, col).Value
        if value is None:
            continue
        if str(value).strip():
            count += 1
    return count


def _row_has_sfalite(ws, row: int, cols: int) -> bool:
    for c in range(1, cols + 1):
        value = ws.Cells(row, c).Value
        if value is None:
            continue
        if str(value).strip() == SFALITE_NAME:
            return True
    return False


def count_customer_rows_via_excel(path: Path) -> int:
    import win32com.client as win32

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    wb = None
    try:
        wb = excel.Workbooks.Open(str(path.resolve()), ReadOnly=True)
        for ws in wb.Worksheets:
            header_row, col = _find_header_cell(ws, CUSTOMER_HEADER)
            if header_row is None or col is None:
                continue
            count = _count_filled_column(ws, header_row, col)
            print(f"{path.name} / sheet '{ws.Name}': Customer rows = {count}")
            return count
        raise RuntimeError(f"Column '{CUSTOMER_HEADER}' not found in {path}")
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        excel.ScreenUpdating = True
        excel.Quit()


def compare_customer_counts(report_path: Path, customer_path: Path, stage: str) -> None:
    report_count = count_customer_rows_via_excel(report_path)
    customer_count = count_customer_rows_via_excel(customer_path)
    print(f"Customer row check [{stage}]:")
    print(f"  report : {report_count}  ({report_path})")
    print(f"  control: {customer_count}  ({customer_path})")
    if report_count == customer_count:
        print("  OK: Customer row counts match.")
        return True
    diff = report_count - customer_count
    print(f"  MISMATCH: report - control = {diff}")
    return False


def _find_report_sheet(wb, path: Path):
    for ws in wb.Worksheets:
        header_row, bp_col = _find_header_cell(ws, BP_TERRITORY_HEADER)
        if header_row is None or bp_col is None:
            continue
        return ws, header_row, bp_col
    raise RuntimeError(f"Column '{BP_TERRITORY_HEADER}' not found in {path}")


def prepare_report_via_excel(
    path: Path,
    date_s: str,
    sfalite_territories: set[str] | None = None,
    keep_fio: dict[str, str] | None = None,
    drop_fio: dict[str, set[str]] | None = None,
) -> int:
    import win32com.client as win32

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    wb = None
    deleted = 0
    try:
        wb = excel.Workbooks.Open(str(path.resolve()))

        if sfalite_territories or keep_fio:
            ws, header_row, bp_col = _find_report_sheet(wb, path)
            used = ws.UsedRange
            last_row = used.Row + used.Rows.Count - 1
            last_col = used.Column + used.Columns.Count - 1

            if sfalite_territories:
                territories = {t.strip() for t in sfalite_territories}
                print(
                    f"Filter BP Territory in report for SFALite: "
                    f"{', '.join(sorted(territories))}"
                )
                sfalite_deleted = 0
                for row in range(last_row, header_row, -1):
                    bp_value = ws.Cells(row, bp_col).Value
                    if bp_value is None:
                        continue
                    if str(bp_value).strip() not in territories:
                        continue
                    if not _row_has_sfalite(ws, row, last_col):
                        continue
                    ws.Rows(row).Delete()
                    sfalite_deleted += 1
                    deleted += 1
                print(f"Sheet '{ws.Name}': deleted {sfalite_deleted} SFALite row(s)")
                used = ws.UsedRange
                last_row = used.Row + used.Rows.Count - 1
                last_col = used.Column + used.Columns.Count - 1

            if keep_fio:
                _, desc_col = _find_header_cell(ws, BP_TERRITORY_DESCRIPTION_HEADER)
                if desc_col is None:
                    raise RuntimeError(
                        f"Column '{BP_TERRITORY_DESCRIPTION_HEADER}' not found in {path}"
                    )
                _, customer_col = _find_header_cell(ws, CUSTOMER_HEADER)
                if customer_col is None:
                    raise RuntimeError(
                        f"Column '{CUSTOMER_HEADER}' not found in {path}"
                    )
                if ws.AutoFilterMode:
                    ws.AutoFilterMode = False
                drop_fio = drop_fio or {}
                fio_deleted = 0
                for territory, keep_name in keep_fio.items():
                    drops = drop_fio.get(territory, set())
                    print(
                        f"Deduplicate BP Territory={territory}: keep DESCRIPTION="
                        f"{keep_name!r}, drop {sorted(drops)!r}"
                    )
                    used = ws.UsedRange
                    last_row = used.Row + used.Rows.Count - 1
                    territory_items: list[dict] = []
                    desc_counts: dict[str, int] = {}
                    for row in range(header_row + 1, last_row + 1):
                        bp_value = ws.Cells(row, bp_col).Value
                        if bp_value is None or not territory_match(bp_value, territory):
                            continue
                        desc = ws.Cells(row, desc_col).Value
                        customer = ws.Cells(row, customer_col).Value
                        desc_s = "" if desc is None else str(desc).strip()
                        customer_s = "" if customer is None else str(customer).strip()
                        desc_counts[desc_s] = desc_counts.get(desc_s, 0) + 1
                        territory_items.append(
                            {
                                "row": row,
                                "customer": customer_s,
                                "desc": desc_s,
                            }
                        )
                    print(
                        f"  BP Territory={territory}: {len(territory_items)} row(s)"
                    )
                    for desc_s, count in sorted(desc_counts.items()):
                        print(f"    DESCRIPTION={desc_s!r}: {count}")

                    by_customer: dict[str, list[dict]] = defaultdict(list)
                    for item in territory_items:
                        key = item["customer"] or f"__row_{item['row']}"
                        by_customer[key].append(item)

                    rows_to_delete: list[int] = []
                    for customer, items in by_customer.items():
                        if len(items) == 1:
                            continue

                        keep_item = None
                        for item in items:
                            if description_matches_fio(item["desc"], keep_name):
                                keep_item = item
                                break
                        if keep_item is None:
                            for item in items:
                                if not any(
                                    description_matches_fio(item["desc"], drop_name)
                                    for drop_name in drops
                                ):
                                    keep_item = item
                                    break
                        if keep_item is None:
                            keep_item = items[0]

                        print(
                            f"  duplicate customer={customer!r}: "
                            f"keep row={keep_item['row']} "
                            f"DESCRIPTION={keep_item['desc']!r}"
                        )
                        for item in items:
                            if item["row"] == keep_item["row"]:
                                continue
                            print(
                                f"    delete row={item['row']} "
                                f"DESCRIPTION={item['desc']!r}"
                            )
                            rows_to_delete.append(item["row"])

                    rows_to_delete = sorted(set(rows_to_delete), reverse=True)
                    print(
                        f"  rows to delete on {territory}: {len(rows_to_delete)} "
                        f"{rows_to_delete}"
                    )
                    for row in rows_to_delete:
                        ws.Rows(row).Delete()
                        fio_deleted += 1
                        deleted += 1
                print(
                    f"Sheet '{ws.Name}': deleted {fio_deleted} duplicate territory row(s)"
                )

        ws = wb.ActiveSheet
        ws.Range("H2").Value = f"Date: {date_s}"
        wb.Save()
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        excel.ScreenUpdating = True
        excel.Quit()
    return deleted


def copy_and_prepare_report(
    src: Path,
    dest_dir: Path,
    date_s: str,
    customer_file: Path | None = None,
    sfalite_territories: set[str] | None = None,
    keep_fio: dict[str, str] | None = None,
    drop_fio: dict[str, set[str]] | None = None,
) -> Path:
    dest = dest_dir / f"{NEW_CUSTOMER_PREFIX}{date_s}{src.suffix}"
    shutil.copy2(src, dest)

    if customer_file is not None:
        compare_customer_counts(dest, customer_file, stage="before edits")

    deleted = prepare_report_via_excel(
        dest,
        date_s,
        sfalite_territories=sfalite_territories,
        keep_fio=keep_fio,
        drop_fio=drop_fio,
    )
    print(f"Saved report: {dest}")

    if customer_file is not None:
        stage = "after duplicate cleanup" if deleted else "after date stamp"
        matched = compare_customer_counts(dest, customer_file, stage=stage)
        if (keep_fio or sfalite_territories) and not matched:
            raise RuntimeError(
                "Customer counts differ after cleanup: "
                "report must match Customer.xlsx"
            )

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
    parser.add_argument(
        "--skip-customer-check",
        action="store_true",
        help="Skip Customer.xlsx row-count comparison",
    )
    parser.add_argument(
        "--bd-structure",
        type=Path,
        default=LOCAL_BASE / BD_STRUCTURE_NAME,
        help="Read-only BD structure workbook used to resolve FIO duplicates",
    )
    args = parser.parse_args()

    today = date.today()
    date_s = report_stamp_for(today)
    analysis = LinksAnalysis()

    if not args.skip_links:
        links_dir = args.report_root / LINKS_DIR_NAME
        links_file = links_dir / XLSX_NAME
        if not links_file.is_file():
            raise FileNotFoundError(f"Links file not found: {links_file}")
        analysis = classify_and_clean_links(
            links_file, resolve_bd_structure_path(args.bd_structure)
        )

    if not args.skip_copy:
        dest_dir = ensure_local_folder(args.local_base, today)
        customer_file = None
        if not args.skip_customer_check:
            customer_file = find_customer_file(args.report_root, today)

        if analysis.mode == "other":
            print(
                "Unresolved non-SFALite duplicates -> empty local New_Customer file."
            )
            src = find_local_report(args.local_base)
            copy_and_prepare_report(src, dest_dir, date_s, customer_file=customer_file)
        else:
            src = find_network_report(args.report_root, today)
            if analysis.keep_fio or analysis.sfalite_territories:
                print(
                    "Network New_Customer -> drop duplicate rows by BP Territory / DESCRIPTION."
                )
                copy_and_prepare_report(
                    src,
                    dest_dir,
                    date_s,
                    customer_file=customer_file,
                    sfalite_territories=analysis.sfalite_territories or None,
                    keep_fio=analysis.keep_fio or None,
                    drop_fio=analysis.drop_fio or None,
                )
            else:
                print("No duplicates -> network New_Customer report.")
                copy_and_prepare_report(src, dest_dir, date_s, customer_file=customer_file)

    print_new_customer_quality(args.report_root, today)


if __name__ == "__main__":
    main()
