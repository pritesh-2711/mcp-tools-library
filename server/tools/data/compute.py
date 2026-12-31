"""Exact calculations on a table that has a day and a number in each row."""

from __future__ import annotations

from collections import Counter, defaultdict
from datetime import date, timedelta
from typing import Any

from .reading import DataError, Table
from .store import Dataset

PERIODS = ("day", "week", "month", "quarter", "year")
MEASURES = ("high", "low", "open", "close", "average", "sum", "count", "change_pct")


def day_column(data: Dataset, name: str | None) -> str:
    """The column with the days: the given one, or the first that has them."""
    def has_days(i: int) -> bool:
        filled = [r[i] for r in data.table.rows if r[i] is not None][:50]
        return bool(filled) and all(isinstance(v, str) and _is_day(v) for v in filled)

    if name:
        if not has_days(data.index(name)):
            raise DataError(f'"{name}" has no days in it.')
        return data.table.columns[data.index(name)]
    for i, column in enumerate(data.table.columns):
        if has_days(i):
            return column
    raise DataError(f'"{data.name}" has no column with days.')


def _is_day(text: str) -> bool:
    try:
        date.fromisoformat(text)
        return True
    except ValueError:
        return False


def points(data: Dataset, value: str, day: str | None = None, since: str | None = None,
           until: str | None = None) -> list[tuple[date, float]]:
    """(day, number), oldest first. Rows without a number are left out.

    Raises:
        DataError: If the columns do not fit, or a day has several rows.
    """
    d, v = data.index(day_column(data, day)), data.index(value)
    found = sorted((date.fromisoformat(r[d]), float(r[v])) for r in data.table.rows
                   if isinstance(r[d], str) and _is_day(r[d]) and isinstance(r[v], (int, float)))
    twice = [k for k, n in Counter(p[0] for p in found).items() if n > 1]
    if twice:
        raise DataError(f'"{data.name}" has several rows for one day ({twice[0]}), so it mixes several things. '
                        "Load or filter it again for one of them.")
    try:
        first, last = (date.fromisoformat(x) if x else None for x in (since, until))
    except ValueError:
        raise DataError('Write days as "2024-01-31".') from None
    found = [p for p in found if (first is None or p[0] >= first) and (last is None or p[0] <= last)]
    if not found:
        raise DataError(f'"{data.name}" has no numbers in "{value}" for this time.')
    return found


def _begin(day: date, period: str) -> date:
    if period == "week":
        return day - timedelta(days=day.weekday())
    if period == "month":
        return day.replace(day=1)
    if period == "quarter":
        return day.replace(month=(day.month - 1) // 3 * 3 + 1, day=1)
    return day.replace(month=1, day=1) if period == "year" else day


def by_period(series: list[tuple[date, float]], period: str, measures: list[str]) -> Table:
    """One row per week, month, quarter or year. change_pct compares the last values of two periods."""
    groups: dict[date, list[float]] = defaultdict(list)
    for day, number in series:
        groups[_begin(day, period)].append(number)
    rows, before = [], None
    for begin, numbers in groups.items():
        facts: dict[str, Any] = {
            "high": max(numbers), "low": min(numbers), "open": numbers[0], "close": numbers[-1],
            "average": sum(numbers) / len(numbers), "sum": sum(numbers), "count": len(numbers),
            "change_pct": (numbers[-1] / before - 1) * 100 if before else None,
        }
        before = numbers[-1]
        rows.append([begin.isoformat(), *(round(facts[m], 6) if facts[m] is not None else None for m in measures)])
    return Table([period, *measures], rows)


def statistics(series: list[tuple[date, float]]) -> dict[str, Any]:
    """First, last, highest and lowest value, growth per year and the deepest fall from a peak."""
    (d0, first), (d1, last) = series[0], series[-1]
    high, low = max(series, key=lambda p: p[1]), min(series, key=lambda p: p[1])
    years = (d1 - d0).days / 365.25
    facts: dict[str, Any] = {
        "rows": len(series), "first": [d0.isoformat(), first], "last": [d1.isoformat(), last],
        "highest": [high[0].isoformat(), high[1]], "lowest": [low[0].isoformat(), low[1]],
        "years": round(years, 2),
    }
    if first > 0 and low[1] > 0:
        facts["change_pct"] = round((last / first - 1) * 100, 2)
        if years >= 1:
            facts["growth_per_year_pct"] = round(((last / first) ** (1 / years) - 1) * 100, 2)
        peak, worst = series[0], (0.0, series[0], series[0])
        for point in series:
            peak = point if point[1] > peak[1] else peak
            fall = point[1] / peak[1] - 1
            worst = (fall, peak, point) if fall < worst[0] else worst
        facts["deepest_fall"] = {"pct": round(worst[0] * 100, 2), "from": worst[1][0].isoformat(),
                                 "to": worst[2][0].isoformat()}
    return facts
