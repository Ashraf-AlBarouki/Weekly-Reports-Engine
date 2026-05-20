from __future__ import annotations

from datetime import date, timedelta
import re


def make_week_id(year: int, week_number: int, reports_suffix: bool = True) -> str:
    base = f"{year}-W{int(week_number):02d}"
    return f"{base}-Reports" if reports_suffix else base


def week_output_id(week_id: str) -> str:
    """Return canonical output id without the -Reports suffix, e.g. 2026-W18."""
    y, w = parse_week_id(week_id)
    return f"{y}-W{w:02d}"


def parse_week_id(week_id: str) -> tuple[int, int]:
    text = week_id.strip()
    m = re.match(r"^(\d{4})-W(\d{1,2})(?:-Reports)?$", text, re.I)
    if not m:
        raise ValueError(f"Invalid week id: {week_id}. Expected YYYY-WXX-Reports or YYYY-WXX, e.g. 2026-W18-Reports")
    return int(m.group(1)), int(m.group(2))


def iso_week_dates(year: int, week_number: int) -> tuple[date, date]:
    """Return Monday-Sunday dates for the reporting week.

    Uses ISO week dates when valid. For operational/accounting folders such as
    W54, falls back to extending from ISO week 1 Monday so the app does not fail
    just because the folder exists.
    """
    try:
        start = date.fromisocalendar(int(year), int(week_number), 1)
    except ValueError:
        week1 = date.fromisocalendar(int(year), 1, 1)
        start = week1 + timedelta(days=(int(week_number) - 1) * 7)
    return start, start + timedelta(days=6)
