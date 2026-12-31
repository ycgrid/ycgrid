# SPDX-License-Identifier: Apache-2.0
"""A date typed without its year (1/2, Jan-26) is in the year it is typed in, so what Excel gave for one when it was
measured is a year or more behind what YCGrid gives when the measurement is replayed.

    agree(measured, got)   `got` is what Excel gave, with such dates in this year
    this_year(value)       a measured value with its dates of an earlier year moved to the same day of this one

A replay first compares as it always did; a value that differs is compared again with `this_year` of Excel's. Only a
day of a year measured in (FIRST_YEAR and later, before this one) moves, and a value that isn't such a date stays.
"""
from __future__ import annotations

import datetime
import math
import operator
import re

FIRST_YEAR = 2026  # the year of the first measurements
_DAY0 = datetime.date(1899, 12, 30)  # serial 0 of the 1900 date system, for every date after February 1900
_FIRST = (datetime.date(FIRST_YEAR, 1, 1) - _DAY0).days
_SERIAL = re.compile(r"(?<![\d.])\d{5}(?!\d)")  # a day's serial in a text: =46024, 46024.5, [46024, "x"]


def _moved(serial, year):
    """The serial of the same month and day in `year`, for a day of a year measured in before it; else the serial."""
    if not _FIRST <= serial < (datetime.date(year, 1, 1) - _DAY0).days:
        return serial
    day = _DAY0 + datetime.timedelta(days=serial)
    try:
        return (day.replace(year=year) - _DAY0).days
    except ValueError:  # February 29, which only a leap year has
        return serial


def this_year(v, year=None):
    """`v` as measured, with the dates of an earlier year moved to this one (or `year`): a number, the day serials in
    a text, every item of a list and every value of a dict. The time of day stays."""
    year = year or datetime.date.today().year
    if isinstance(v, bool) or v is None:
        return v
    if isinstance(v, int):
        return _moved(v, year)
    if isinstance(v, float):
        if not math.isfinite(v):
            return v
        day = math.floor(v)
        return v + (_moved(day, year) - day)
    if isinstance(v, str):
        return _SERIAL.sub(lambda m: str(_moved(int(m.group()), year)), v)
    if isinstance(v, (list, tuple)):
        return type(v)(this_year(x, year) for x in v)
    if isinstance(v, dict):
        return {k: this_year(x, year) for k, x in v.items()}
    return v


def agree(measured, got, same=operator.eq, year=None):
    """True when `got` is `measured` with the dates typed without a year in this year: item by item of a list, each the
    same (as `same` compares two values) as Excel's or as Excel's moved to this year."""
    if isinstance(measured, (list, tuple)) and isinstance(got, (list, tuple)):
        return len(measured) == len(got) and all(agree(a, b, same, year) for a, b in zip(measured, got))
    return bool(same(measured, got) or same(this_year(measured, year), got))
