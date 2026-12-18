#!/usr/bin/env python3
"""Creates a morning-report folder named by business day rules:
Mon  -> previous Fri-Sun range: DD.MM.YYYY-DD.MM.YYYY
Tue-Fri -> yesterday: DD.MM.YYYY
Sat/Sun -> no folder
"""

from __future__ import annotations

import argparse
from datetime import date, timedelta
from pathlib import Path


def format_date_ru(d: date) -> str:
    return d.strftime("%d.%m.%Y")


def folder_name_for(today: date) -> str | None:
    # Mon=0 ... Sun=6
    dow = today.weekday()

    if dow == 0:  # Monday -> Fri..Sun
        friday = today - timedelta(days=3)
        sunday = today - timedelta(days=1)
        return f"{format_date_ru(friday)}-{format_date_ru(sunday)}"

    if dow in (1, 2, 3, 4):  # Tue..Fri -> yesterday
        yesterday = today - timedelta(days=1)
        return format_date_ru(yesterday)

    return None  # Sat/Sun


def main() -> None:
    parser = argparse.ArgumentParser(description="Create morning-report folder by date rules")
    parser.add_argument(
        "--base-path",
        type=Path,
        default=Path(r"C:\NEW_CUSTOMER_онлайн_________"),
        help="Directory where the dated folder will be created",
    )
    args = parser.parse_args()

    today = date.today()
    name = folder_name_for(today)

    if name is None:
        print(f"Weekend ({today.strftime('%A')}): folder is not created.")
        return

    target = args.base_path / name
    if target.exists():
        print(f"Already exists: {target}")
        return

    target.mkdir(parents=True, exist_ok=False)
    print(f"Created: {target}")


if __name__ == "__main__":
    main()
