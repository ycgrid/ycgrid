# SPDX-License-Identifier: Apache-2.0
"""Conditional formatting (FormatConditions), data validation (Validation), AutoFilter; Excel compatible.

Difference from Excel: relative references in FormatConditions and Validation are relative to the upper-left cell
of the applied range (Excel uses the active cell, which often confuses people). E.g. "=B2>100" applied to B2:B100 is
B3>100 for B3.
"""
from __future__ import annotations

from typing import Any

from .errors import ApplicationDefinedError, SubscriptOutOfRangeError


def _rq(method: str, **params) -> Any:
    from ._conn import current

    return current().request(method, params)


def _many_areas(method: str, sheet, areas, **params):
    """A request over many areas at once (the cells a filter shows of a long list are 120,000 of them): [its answer],
    or None when the areas are few, or YCGrid is an older one that takes a request an area."""
    if len(areas) <= 16:
        return None
    from ._conn import YcError

    try:
        return [_rq(method, sheet=sheet, areas=[list(a) for a in areas], **params)]
    except YcError as e:
        if e.Code != "E_UNSUPPORTED":
            raise
        return None


def _areas(rng) -> list:
    return [list(a) for a in rng._areas]


def _f(v) -> str:
    """Formula1 / Formula2: a number, a string, "=A1"."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return repr(v)
    s = str(v)
    if hasattr(v, "Address"):
        return "=" + v.Address(External="sheet")
    return s


def _cf_value(v) -> str:
    """A Cell Value rule's Formula1 / Formula2 given as text without "=": the value typed, as Excel reads it (Excel 16,
    measured 2026-12-12: "abc" is ="abc", "2024/1/5" =45296, "A3" ="A3", "10%" =0.1; finder f24-6 read them as a name, a
    division and a reference, and highlighted nothing)."""
    s = _f(v)
    if not isinstance(v, str) or not s or s.startswith("=") or s.upper() in ("TRUE", "FALSE"):
        return s
    try:
        float(s)
        return s
    except ValueError:
        pass
    from . import excel as _x

    esc = s.replace('"', '""')
    try:
        n = _x.Application.Evaluate(f'=--"{esc}"')
    except Exception:  # noqa: BLE001 - not a number: the text
        n = None
    if isinstance(n, (int, float)) and not isinstance(n, bool):
        return "=" + (str(int(n)) if float(n).is_integer() else repr(float(n)))
    return '="' + esc + '"'


# the formulas Excel makes for the rules that have no Formula1 of their own ({x}: the rule's first cell, relative; {t}:
# its text as a formula string), as FormatCondition.Formula1 reads them
_TEXT_FORMULAS = {0: "=NOT(ISERROR(SEARCH({t},{x})))", 1: "=ISERROR(SEARCH({t},{x}))", 2: "=LEFT({x},LEN({t}))={t}", 3: "=RIGHT({x},LEN({t}))={t}"}
_DATE_FORMULAS = {
    0: "=FLOOR({x},1)=TODAY()",
    1: "=FLOOR({x},1)=TODAY()-1",
    2: "=AND(TODAY()-FLOOR({x},1)<=6,FLOOR({x},1)<=TODAY())",
    3: "=AND(TODAY()-ROUNDDOWN({x},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({x},0)-TODAY()<=7-WEEKDAY(TODAY()))",
    4: "=AND(TODAY()-ROUNDDOWN({x},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({x},0)<(WEEKDAY(TODAY())+7))",
    5: "=AND(MONTH({x})=MONTH(EDATE(TODAY(),0-1)),YEAR({x})=YEAR(EDATE(TODAY(),0-1)))",
    6: "=FLOOR({x},1)=TODAY()+1",
    7: "=AND(ROUNDDOWN({x},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({x},0)-TODAY()<(15-WEEKDAY(TODAY())))",
    8: "=AND(MONTH({x})=MONTH(EDATE(TODAY(),0+1)),YEAR({x})=YEAR(EDATE(TODAY(),0+1)))",
    9: "=AND(MONTH({x})=MONTH(TODAY()),YEAR({x})=YEAR(TODAY()))",
}
_KIND_FORMULAS = {10: "=LEN(TRIM({x}))=0", 13: "=LEN(TRIM({x}))>0", 16: "=ISERROR({x})", 17: "=NOT(ISERROR({x}))"}


def _generated_formula(r: dict) -> str:
    """Formula1 of a rule kind that has none of its own (an empty string for the others)."""
    from ._r1c1 import _col_name

    ranges = r.get("ranges") or []
    if not ranges:
        return ""
    x = _col_name(int(ranges[0][1])) + str(int(ranges[0][0]) + 1)
    t = int(r.get("type", 0))
    if t == 9:
        f = _TEXT_FORMULAS.get(int(r.get("text_op", 0)), _TEXT_FORMULAS[0])
        quoted = '"' + str(r.get("text", "")).replace('"', '""') + '"'
        return f.replace("{x}", x).replace("{t}", quoted)
    if t == 11:
        return _DATE_FORMULAS.get(int(r.get("time_period", 0)), _DATE_FORMULAS[0]).replace("{x}", x)
    if t in _KIND_FORMULAS:
        return _KIND_FORMULAS[t].replace("{x}", x)
    return ""


# ---------------------------------------------------------------------------
# conditional formatting
# ---------------------------------------------------------------------------

def _theme_bgr(index, tint=0.0) -> int:
    """The color (BGR) of xlThemeColorDark1 ... xlThemeColorFollowedHyperlink in the workbook's theme, lighter or darker
    by a tint: what a rule's ThemeColor / TintAndShade show (finder f24-4: a recorded macro's rule showed nothing)."""
    from . import excel as _x

    argb = _x._rq("theme.get")["colors"][_x._theme_slot(int(index) - 1)]
    rgb = int(argb) & 0xFFFFFF
    if tint:
        rgb = _x._apply_tint(rgb, float(tint))
    return _x._argb_to_bgr(rgb)


def _palette_bgr(index) -> int:
    from . import excel as _x

    i = int(index)
    if not 1 <= i <= len(_x._PALETTE):
        raise ApplicationDefinedError(f"Unable to set the ColorIndex property: {index} isn't a color of the palette (1 to 56)")
    return _x._PALETTE[i - 1]


def _themed(key):
    """ThemeColor / TintAndShade / ColorIndex over a rule's color `key` (fill, font_color), kept on the rule object a With
    block sets them through."""

    def get_theme(self):
        return getattr(self._fc, "_theme_" + key, (None, 0.0))[0]

    def set_theme(self, v):
        if v is None:
            return
        tint = getattr(self._fc, "_theme_" + key, (None, 0.0))[1]
        object.__setattr__(self._fc, "_theme_" + key, (int(v), tint))
        self._fc._set(**{key: _theme_bgr(v, tint)})

    def get_tint(self):
        return getattr(self._fc, "_theme_" + key, (None, 0.0))[1]

    def set_tint(self, v):
        if v is None:
            return
        if not -1 <= float(v) <= 1:
            raise ApplicationDefinedError("Unable to set the TintAndShade property: it is from -1 to 1")
        index = getattr(self._fc, "_theme_" + key, (None, 0.0))[0]
        object.__setattr__(self._fc, "_theme_" + key, (index, float(v)))
        if index is not None:
            self._fc._set(**{key: _theme_bgr(index, float(v))})

    return property(get_theme, set_theme), property(get_tint, set_tint)


class _CfInterior:
    def __init__(self, fc: "FormatCondition"):
        self._fc = fc

    @property
    def Color(self):  # noqa: N802
        return self._fc._get().get("fill")

    @Color.setter
    def Color(self, v):  # noqa: N802
        self._fc._set(fill=None if v is None else int(v))

    @property
    def ColorIndex(self):  # noqa: N802
        return -4142 if self._fc._get().get("fill") is None else 1

    @ColorIndex.setter
    def ColorIndex(self, v):  # noqa: N802
        if v is None:
            return
        if int(v) == -4142:
            self._fc._set(fill_none=True)  # No Color: the cell's own fill doesn't show where the rule is true
        elif int(v) != -4105:  # (xlColorIndexAutomatic: no fill of the rule's own)
            self._fc._set(fill=_palette_bgr(v))

    ThemeColor, TintAndShade = _themed("fill")

    # Excel's XlPattern <-> model::FillPattern (Format... > Fill > Pattern Style)
    _PATTERNS = {1: 0, -4126: 1, -4125: 2, -4124: 3, 17: 4, 18: 5, -4128: 6, -4166: 7, -4121: 8, -4162: 9, 9: 10, 10: 11, 11: 12, 12: 13, 13: 14,
                 14: 15, 15: 16, 16: 17}

    @property
    def Pattern(self):  # noqa: N802
        p = self._fc._get().get("pattern")
        if p is None:
            return 1 if self._fc._get().get("fill") is not None else -4142
        return {v: k for k, v in _CfInterior._PATTERNS.items()}.get(p, 1)

    @Pattern.setter
    def Pattern(self, v):  # noqa: N802
        v = int(v)
        if v == -4142:  # No Color (Excel 16, measured 2026-12-12, finder f24-5)
            self._fc._set(pattern=None, fill_none=True)
            return
        self._fc._set(pattern=None if v == 1 else _CfInterior._PATTERNS.get(v, 0))

    @property
    def PatternColor(self):  # noqa: N802
        return self._fc._get().get("pattern_color", 0)

    @PatternColor.setter
    def PatternColor(self, v):  # noqa: N802
        self._fc._set(pattern_color=int(v))


class _CfBorder:
    """FormatCondition.Borders(xlTop / xlBottom / xlLeft / xlRight): one line of the rule's format."""

    _SIDE = {-4131: 0, 7: 0, -4160: 1, 8: 1, -4152: 2, 10: 2, -4107: 3, 9: 3}  # xlLeft, xlTop, xlRight, xlBottom (and xlEdgeLeft...)

    def __init__(self, fc, index):
        self._fc, self._k = fc, _CfBorder._SIDE.get(int(index), 0)

    def _sides(self):
        return [list(s) for s in self._fc._get().get("sides", [[0, 0]] * 4)]

    @property
    def LineStyle(self):  # noqa: N802
        return 1 if self._sides()[self._k][0] else -4142

    @LineStyle.setter
    def LineStyle(self, v):  # noqa: N802
        s = self._sides()
        s[self._k][0] = 0 if int(v) == -4142 else (s[self._k][0] or 1)
        self._fc._set(sides=s)

    @property
    def Weight(self):  # noqa: N802
        st = self._sides()[self._k][0]
        return {2: -4138, 5: 4, 7: 1}.get(st, 2)

    @Weight.setter
    def Weight(self, v):  # noqa: N802
        s = self._sides()
        s[self._k][0] = {1: 7, 2: 1, -4138: 2, 4: 5}.get(int(v), 1)
        self._fc._set(sides=s)

    @property
    def Color(self):  # noqa: N802
        return self._sides()[self._k][1]

    @Color.setter
    def Color(self, v):  # noqa: N802
        s = self._sides()
        s[self._k][1] = int(v)
        s[self._k][0] = s[self._k][0] or 1
        self._fc._set(sides=s)


class _CfBorders:
    """FormatCondition.Borders: the outline the rule draws around a cell (Excel's Red Border); Borders(xlTop) and
    the others are the same outline."""

    def __init__(self, fc: "FormatCondition"):
        self._fc = fc

    def __call__(self, Index=None):  # noqa: N803
        return self if Index is None else _CfBorder(self._fc, Index)

    def Item(self, Index):  # noqa: N802,N803
        return _CfBorder(self._fc, Index)

    @property
    def Color(self):  # noqa: N802
        return self._fc._get().get("border")

    @Color.setter
    def Color(self, v):  # noqa: N802
        self._fc._set(border=None if v is None else int(v))

    @property
    def LineStyle(self):  # noqa: N802
        return -4142 if self._fc._get().get("border") is None else 1

    @LineStyle.setter
    def LineStyle(self, v):  # noqa: N802
        if int(v) == -4142:
            self._fc._set(border=None)
        elif self._fc._get().get("border") is None:
            self._fc._set(border=0)


class _CfFont:
    def __init__(self, fc: "FormatCondition"):
        self._fc = fc

    def _prop(key):  # noqa: N805
        def g(self):
            return self._fc._get().get(key)

        def s(self, v):
            self._fc._set(**{key: v if key == "font_color" or v is None else bool(v)})

        return property(g, s)

    Color = _prop("font_color")
    ThemeColor, TintAndShade = _themed("font_color")

    @property
    def ColorIndex(self):  # noqa: N802
        return -4105 if self._fc._get().get("font_color") is None else 1

    @ColorIndex.setter
    def ColorIndex(self, v):  # noqa: N802
        if v is not None and int(v) not in (-4105, -4142):
            self._fc._set(font_color=_palette_bgr(v))

    Bold = _prop("bold")
    Italic = _prop("italic")
    Strikethrough = _prop("strike")
    del _prop

    @property
    def Underline(self):  # noqa: N802
        """xlUnderlineStyleNone / Single / Double / SingleAccounting / DoubleAccounting; None when the rule leaves it."""
        u = self._fc._get().get("underline")
        return None if u is None else {0: -4142, 1: 2, 2: -4119, 3: 4, 4: 5}.get(u, -4142)

    @Underline.setter
    def Underline(self, v):  # noqa: N802
        self._fc._set(underline=None if v is None else {-4142: 0, False: 0, 2: 1, True: 1, -4119: 2, 4: 3, 5: 4}.get(v, 1))


class _FormatColor:
    def __init__(self, fc: "FormatCondition", index: int):
        self._fc, self._i = fc, index

    @property
    def Color(self):  # noqa: N802
        return self._fc._get()["colors"][self._i]

    @Color.setter
    def Color(self, v):  # noqa: N802
        cols = list(self._fc._get()["colors"])
        cols[self._i] = int(v)
        self._fc._set(colors=cols)


class _ScaleCriterion:
    """ColorScaleCriteria(i): its color, and where it sits (Type: xlConditionValueLowestValue, ...Number, ...Percent,
    ...Formula, ...Percentile, ...HighestValue; Value)."""

    _DEFAULT = {0: 1, 1: 5, 2: 2}  # lowest, 50th percentile, highest

    def __init__(self, fc, index):
        self._fc, self._i = fc, index
        self.FormatColor = _FormatColor(fc, index)

    def _points(self):
        return [list(p) for p in self._fc._get()["scale_points"]]

    @property
    def Type(self):  # noqa: N802
        t = self._points()[self._i][0]
        return self._DEFAULT[self._i] if t < 0 else t

    @Type.setter
    def Type(self, v):  # noqa: N802
        pts = self._points()
        if pts[self._i][0] < 0 and self._i == 1:
            pts[self._i][1] = 50.0
        pts[self._i][0] = int(v)
        self._fc._set(scale_points=pts)

    @property
    def Value(self):  # noqa: N802
        p = self._points()[self._i]
        if p[0] == 4:
            return "=" + p[2]
        if self.Type in (1, 2):
            # Lowest / Highest Value read the range's lowest and highest number (Excel 16, measured 2026-12-12; finder
            # f24-12 read 0)
            nums = []
            rng = self._fc.AppliesTo
            for k in range(1, rng.Areas.Count + 1):
                area = rng.Areas(k)
                vals = area.Value
                rows = vals if isinstance(vals, (list, tuple)) else [[vals]]
                for row in rows:
                    for x in row if isinstance(row, (list, tuple)) else [row]:
                        if isinstance(x, (int, float)) and not isinstance(x, bool):
                            nums.append(x)
            if nums:
                return min(nums) if self.Type == 1 else max(nums)
            return 0
        return 50.0 if p[0] < 0 and self._i == 1 else p[1]

    @Value.setter
    def Value(self, v):  # noqa: N802
        pts = self._points()
        if isinstance(v, str) and v.startswith("="):
            pts[self._i][2] = v[1:]
            pts[self._i][0] = 4
        else:
            pts[self._i][1] = float(v)
            if pts[self._i][0] < 0:
                pts[self._i][0] = 0
        self._fc._set(scale_points=pts)


class _BarPoint:
    """Databar.MinPoint / MaxPoint: the value the shortest / longest bar stands for."""

    def __init__(self, fc, i):
        self._fc, self._i = fc, i

    def _b(self):
        return [list(x) for x in self._fc._get()["bar_bounds"]]

    @property
    def Type(self):  # noqa: N802
        t = self._b()[self._i][0]
        return (6 if self._i == 0 else 7) if t < 0 else t  # xlConditionValueAutomaticMin / Max

    @property
    def Value(self):  # noqa: N802
        b = self._b()[self._i]
        return ("=" + b[2]) if b[0] == 4 else b[1]

    def Modify(self, newtype, newvalue=None):  # noqa: N802
        b = self._b()
        t = int(newtype)
        if t in (6, 7):
            t = -1
        f = ""
        val = 0.0
        if isinstance(newvalue, str):
            f = newvalue[1:] if newvalue.startswith("=") else newvalue
            if t != 4:
                val = float(f)
                f = ""
        elif newvalue is not None:
            val = float(newvalue)
        b[self._i] = [t, val, f]
        self._fc._set(bar_bounds=b)


class _BarBorder:
    def __init__(self, fc):
        self._fc = fc

    @property
    def Type(self):  # noqa: N802
        return 1 if self._fc._get().get("bar_border") is not None else 0  # xlDataBarBorderSolid / None

    @Type.setter
    def Type(self, v):  # noqa: N802
        if int(v) == 0:
            self._fc._set(bar_border=None)
        elif self._fc._get().get("bar_border") is None:
            self._fc._set(bar_border=self._fc._get()["bar_color"])

    @property
    def Color(self):  # noqa: N802
        return _BarColor(self._fc, "bar_border")


class _BarColor:
    def __init__(self, fc, key="bar_color"):
        self._key = key
        self._fc = fc

    @property
    def Color(self):  # noqa: N802
        return self._fc._get()[self._key]

    @Color.setter
    def Color(self, v):  # noqa: N802
        if v is None and self._key == "bar_color":  # the bar always has a color: nothing to change
            return
        self._fc._set(**{self._key: None if v is None else int(v)})  # the border: None is no border, as it reads

    @property
    def TintAndShade(self):  # noqa: N802
        """0: the color is the color as shown (recorded with every bar color)."""
        return 0

    @TintAndShade.setter
    def TintAndShade(self, v):  # noqa: N802
        pass


class _KeptColor:
    """A color a recorded macro sets that YCGrid doesn't draw (a data bar's axis, its negative bars): kept and read back,
    so the macro goes on (finder f24-7: NegativeBarFormat and AxisColor stopped every recorded Data Bars macro)."""

    def __init__(self, color=0):
        object.__setattr__(self, "Color", color)
        object.__setattr__(self, "TintAndShade", 0)


class _NegativeBarFormat:
    """Databar.NegativeBarFormat, as Excel's fresh bar reads it (measured 2026-12-12): ColorType xlDataBarColor (1),
    Color 13012579, BorderColorType xlDataBarColor, BorderColor 0."""

    def __init__(self):
        object.__setattr__(self, "ColorType", 1)
        object.__setattr__(self, "BorderColorType", 1)
        object.__setattr__(self, "Color", _KeptColor(13012579))
        object.__setattr__(self, "BorderColor", _KeptColor(0))


class FormatCondition:
    def __init__(self, sheet_id: int, rule_id: int):
        self._sheet, self._id = sheet_id, rule_id

    def __repr__(self):
        return f"<FormatCondition {self._id}>"

    def _get(self) -> dict:
        for r in _rq("cf.list", sheet=self._sheet):
            if r["id"] == self._id:
                return r
        raise ApplicationDefinedError("The conditional formatting rule no longer exists")

    def _set(self, **props):
        _rq("cf.set", sheet=self._sheet, id=self._id, props=props)

    @property
    def Type(self):  # noqa: N802
        return self._get()["type"]

    @property
    def Operator(self):  # noqa: N802
        return self._get()["op"]

    @property
    def Formula1(self):  # noqa: N802
        """The rule's formula; for Text that Contains, A Date Occurring, Blanks, No Blanks, Errors and No Errors the
        formula Excel makes for the rule (=NOT(ISERROR(SEARCH("ab",C1)))), relative to its first cell."""
        r = self._get()
        f = r["formula1"]
        if not f:
            return _generated_formula(r)
        return f if f.startswith("=") else "=" + f

    @Formula1.setter
    def Formula1(self, v):  # noqa: N802
        r = self._get()
        gen = "" if r["formula1"] else _generated_formula(r)
        if gen and _f(v) == gen:
            return  # the formula it reads, written back: nothing changes
        self._set(formula1=_f(v))

    @property
    def Formula2(self):  # noqa: N802
        f = self._get()["formula2"]
        return f if not f or f.startswith("=") else "=" + f

    @Formula2.setter
    def Formula2(self, v):  # noqa: N802
        self._set(formula2=_f(v))

    @property
    def Interior(self):  # noqa: N802
        return _CfInterior(self)

    @property
    def Font(self):  # noqa: N802
        return _CfFont(self)

    @property
    def Borders(self):  # noqa: N802
        return _CfBorders(self)

    @property
    def StopIfTrue(self):  # noqa: N802
        return self._get()["stop_if_true"]

    @StopIfTrue.setter
    def StopIfTrue(self, v):  # noqa: N802
        self._set(stop_if_true=bool(v))

    @property
    def Priority(self):  # noqa: N802
        return self._get()["priority"]

    @Priority.setter
    def Priority(self, v):  # noqa: N802
        _rq("cf.set", sheet=self._sheet, id=self._id, priority=int(v))

    def SetFirstPriority(self):  # noqa: N802
        self.Priority = 1

    def SetLastPriority(self):  # noqa: N802
        self.Priority = 1_000_000

    @property
    def AppliesTo(self):  # noqa: N802
        from . import excel

        return excel.Range._from(self._sheet, [tuple(r) for r in self._get()["ranges"]])

    def ModifyAppliesToRange(self, Range):  # noqa: N802,N803
        self._set(ranges=_areas(Range))

    def Delete(self):  # noqa: N802
        _rq("cf.delete", sheet=self._sheet, id=self._id)

    # top N, average, duplicates
    @property
    def Rank(self):  # noqa: N802
        return self._get()["rank"]

    @Rank.setter
    def Rank(self, v):  # noqa: N802
        # 1 to 1000, or 1 to 100 for a percent: Excel raises outside them and keeps the rank (Excel 16, measured 2026-12-12;
        # finder f24-10 took 0 and 101)
        n = int(v)
        if not 1 <= n <= (100 if self._get()["percent"] else 1000):
            raise ApplicationDefinedError("Unable to set the Rank property: it is from 1 to 1000 (1 to 100 for a percent)")
        self._set(rank=n)

    @property
    def Percent(self):  # noqa: N802
        return self._get()["percent"]

    @Percent.setter
    def Percent(self, v):  # noqa: N802
        self._set(percent=bool(v))

    @property
    def TopBottom(self):  # noqa: N802
        return 0 if self._get()["bottom"] else 1

    @TopBottom.setter
    def TopBottom(self, v):  # noqa: N802
        self._set(bottom=int(v) == 0)

    @property
    def AboveBelow(self):  # noqa: N802
        """xlAboveAverage 0, xlBelowAverage 1, xlEqualAboveAverage 2, xlEqualBelowAverage 3, xlAboveStdDev 4, xlBelowStdDev 5."""
        r = self._get()
        if r.get("std_dev"):
            return 5 if r["below"] else 4
        if r.get("equal_average"):
            return 3 if r["below"] else 2
        return 1 if r["below"] else 0

    @AboveBelow.setter
    def AboveBelow(self, v):  # noqa: N802
        v = int(v)
        if not 0 <= v <= 5:  # Excel 16 refuses any other value (measured)
            raise ApplicationDefinedError()
        std = self._get().get("std_dev") or 1
        self._set(below=v in (1, 3, 5), equal_average=v in (2, 3), std_dev=std if v in (4, 5) else 0)

    @property
    def NumStdDev(self):  # noqa: N802
        # 1 for a rule that never set it (Excel 16, measured 2026-12-12; finder f24-12 read 0)
        return self._get().get("std_dev", 0) or 1

    @NumStdDev.setter
    def NumStdDev(self, v):  # noqa: N802
        self._set(std_dev=int(v))

    @property
    def TextOperator(self):  # noqa: N802
        """xlContains 0, xlDoesNotContain 1, xlBeginsWith 2, xlEndsWith 3."""
        return self._get().get("text_op", 0)

    @TextOperator.setter
    def TextOperator(self, v):  # noqa: N802
        self._set(text_op=int(v))

    @property
    def Text(self):  # noqa: N802
        return self._get()["text"]

    @Text.setter
    def Text(self, v):  # noqa: N802
        self._set(text=str(v))

    @property
    def DateOperator(self):  # noqa: N802
        """Excel's XlTimePeriods: xlToday 0, xlYesterday 1, xlLast7Days 2, xlThisWeek 3, xlLastWeek 4, xlLastMonth 5,
        xlTomorrow 6, xlNextWeek 7, xlNextMonth 8, xlThisMonth 9."""
        return self._get().get("time_period", 0)

    @DateOperator.setter
    def DateOperator(self, v):  # noqa: N802
        self._set(time_period=int(v))

    @property
    def DupeUnique(self):  # noqa: N802
        return 1 if self._get()["duplicate"] else 0

    @DupeUnique.setter
    def DupeUnique(self, v):  # noqa: N802
        self._set(duplicate=int(v) == 1)

    # color scales, data bars
    @property
    def ColorScaleCriteria(self):  # noqa: N802
        return _Criteria(self, lambda fc: fc._get()["points"], lambda fc, i, n: _ScaleCriterion(fc, 2 if (n == 2 and i == 2) else i - 1), "ColorScaleCriteria")

    @property
    def BarColor(self):  # noqa: N802
        return _BarColor(self)

    # data bars (Excel's Databar)
    @property
    def MinPoint(self):  # noqa: N802
        return _BarPoint(self, 0)

    @property
    def MaxPoint(self):  # noqa: N802
        return _BarPoint(self, 1)

    # what YCGrid doesn't draw but a recorded macro sets (finder f24-7): kept on the rule object, read back as Excel's fresh
    # bar reads them (Excel 16, measured 2026-12-12: AxisPosition xlDataBarAxisAutomatic, PercentMin 0, PercentMax 100,
    # AxisColor 0, CalcFor xlAllValues)
    def _kept(self, name, default):
        if not hasattr(self, "_kept_" + name):
            object.__setattr__(self, "_kept_" + name, default() if callable(default) else default)
        return getattr(self, "_kept_" + name)

    @property
    def NegativeBarFormat(self):  # noqa: N802
        return self._kept("neg", _NegativeBarFormat)

    @property
    def AxisColor(self):  # noqa: N802
        return self._kept("axis_color", _KeptColor)

    @property
    def AxisPosition(self):  # noqa: N802
        return self._kept("axis_position", 2)

    @AxisPosition.setter
    def AxisPosition(self, v):  # noqa: N802
        object.__setattr__(self, "_kept_axis_position", int(v))

    @property
    def PercentMin(self):  # noqa: N802
        return self._kept("percent_min", 0)

    @PercentMin.setter
    def PercentMin(self, v):  # noqa: N802
        object.__setattr__(self, "_kept_percent_min", int(v))

    @property
    def PercentMax(self):  # noqa: N802
        return self._kept("percent_max", 100)

    @PercentMax.setter
    def PercentMax(self, v):  # noqa: N802
        object.__setattr__(self, "_kept_percent_max", int(v))

    @property
    def CalcFor(self):  # noqa: N802
        return self._kept("calc_for", 0)

    @CalcFor.setter
    def CalcFor(self, v):  # noqa: N802
        object.__setattr__(self, "_kept_calc_for", int(v))

    @property
    def BarFillType(self):  # noqa: N802
        """xlDataBarFillGradient (1) or xlDataBarFillSolid (0)."""
        return 1 if self._get()["bar_gradient"] else 0

    @BarFillType.setter
    def BarFillType(self, v):  # noqa: N802
        self._set(bar_gradient=int(v) == 1)

    @property
    def BarBorder(self):  # noqa: N802
        return _BarBorder(self)

    @property
    def Direction(self):  # noqa: N802
        """xlContext, xlLTR or xlRTL."""
        return {0: -5002, 1: -5003, 2: -5004}[self._get()["bar_direction"]]

    @Direction.setter
    def Direction(self, v):  # noqa: N802
        self._set(bar_direction={-5002: 0, -5003: 1, -5004: 2}.get(int(v), 0))

    @property
    def ShowValue(self):  # noqa: N802
        """False = Show Bar Only (data bars)."""
        return self._get()["bar_show_value"]

    @ShowValue.setter
    def ShowValue(self, v):  # noqa: N802
        self._set(bar_show_value=bool(v))

    @property
    def NumberFormat(self):  # noqa: N802
        """The number format the rule shows its cells in (Format... > Number); None when it leaves the cell's."""
        return self._get().get("numfmt")

    @NumberFormat.setter
    def NumberFormat(self, v):  # noqa: N802
        self._set(numfmt=None if v is None else str(v))

    # icon sets
    @property
    def IconSet(self):  # noqa: N802
        """The icon set (an XlIconSet value such as xl3Arrows); also accepts Workbook.IconSets(n)."""
        return _IconSetNumber(self._get()["icon_style"])

    @IconSet.setter
    def IconSet(self, v):  # noqa: N802
        self._set(icon_style=int(getattr(v, "ID", v)))

    @property
    def ReverseOrder(self):  # noqa: N802
        return self._get()["icon_reverse"]

    @ReverseOrder.setter
    def ReverseOrder(self, v):  # noqa: N802
        self._set(icon_reverse=bool(v))

    @property
    def ShowIconOnly(self):  # noqa: N802
        return self._get()["icon_only"]

    @ShowIconOnly.setter
    def ShowIconOnly(self, v):  # noqa: N802
        self._set(icon_only=bool(v))

    @property
    def IconCriteria(self):  # noqa: N802
        """IconCriteria(1) is the lowest icon (no threshold); 2..n set where each next icon starts."""
        return _Criteria(self, lambda fc: len(fc._get()["icon_thresholds"]) + 1, lambda fc, i, n: _IconCriterion(fc, i - 2), "IconCriteria")

    @property
    def PTCondition(self):  # noqa: N802
        """Whether the rule is a PivotTable's (YCGrid's rules are on cells: False)."""
        return False

    def Modify(self, Type, Operator=None, Formula1=None, Formula2=None):  # noqa: N802,N803
        """Another kind of rule in its place (xlCellValue with Operator and the formulas, xlExpression)."""
        rule = {"type": int(Type)}
        if Operator is not None:
            rule["op"] = int(Operator)
        if Formula1 is not None:
            rule["formula1"] = _f(Formula1)
        rule["formula2"] = "" if Formula2 is None else _f(Formula2)
        self._set(**rule)


class _IconSetNumber(int):
    """An icon set's number, with the ID Excel's IconSet object has."""

    @property
    def ID(self):  # noqa: N802
        return int(self)


class _Criteria:
    """ColorScaleCriteria, IconCriteria: Count, (i), Item(i) and a walk."""

    def __init__(self, fc, count, item, name):
        self._fc, self._n, self._make, self._name = fc, count, item, name

    @property
    def Count(self):  # noqa: N802
        return self._n(self._fc)

    def Item(self, Index):  # noqa: N802,N803
        n, i = self.Count, int(Index)
        if not 1 <= i <= n:
            raise SubscriptOutOfRangeError(f"{self._name} index out of range")
        return self._make(self._fc, i, n)

    __call__ = Item

    def __iter__(self):
        return (self.Item(i) for i in range(1, self.Count + 1))


# icon thresholds: engine type <-> XlConditionValueTypes
_ICON_TYPE_TO_XL = {0: 3, 1: 0, 2: 5, 3: 4}  # percent, number, percentile, formula
_XL_TO_ICON_TYPE = {3: 0, 0: 1, 5: 2, 4: 3, 7: 2}


class _IconCriterion:
    def __init__(self, fc, i):
        self._fc, self._i = fc, i

    def _all(self):
        return [list(t) for t in self._fc._get()["icon_thresholds"]]

    def _put(self, **kw):
        if self._i < 0:
            return  # the lowest icon has no threshold
        th = self._all()
        t = th[self._i]
        if "type" in kw:
            t[0] = kw["type"]
        if "value" in kw:
            v = kw["value"]
            if isinstance(v, str) and v.startswith("="):
                t[0], t[2] = 3, v[1:]
            else:
                t[1] = float(v)
        if "gte" in kw:
            t[3] = kw["gte"]
        self._fc._set(icon_thresholds=th)

    @property
    def Type(self):  # noqa: N802
        # the lowest icon reads Percent, 0 (Excel 16, measured 2026-12-12; finder f24-12 read 0 and None)
        return 3 if self._i < 0 else _ICON_TYPE_TO_XL.get(self._all()[self._i][0], 3)

    @Type.setter
    def Type(self, v):  # noqa: N802
        self._put(type=_XL_TO_ICON_TYPE.get(int(v), 0))

    @property
    def Value(self):  # noqa: N802
        if self._i < 0:
            return 0
        t = self._all()[self._i]
        return "=" + t[2] if t[0] == 3 else t[1]

    @Value.setter
    def Value(self, v):  # noqa: N802
        self._put(value=v)

    @property
    def Operator(self):  # noqa: N802
        return 7 if self._i < 0 or self._all()[self._i][3] else 5  # xlGreaterEqual / xlGreater

    @Operator.setter
    def Operator(self, v):  # noqa: N802
        self._put(gte=int(v) != 5)


class FormatConditions:
    def __init__(self, rng):
        self._rng = rng
        self._sheet = rng._sheet

    def _rules(self):
        return _rq("cf.list", sheet=self._sheet, rect=list(self._rng._areas[0]))

    def _add(self, **rule) -> FormatCondition:
        rule.setdefault("ranges", _areas(self._rng))
        # last: Excel's object model appends a rule after the sheet's others (Priority = their count); the UI's go on top
        r = _rq("cf.add", sheet=self._sheet, rule=rule, last=True)
        return FormatCondition(self._sheet, r["id"])

    def Add(self, Type, Operator=None, Formula1=None, Formula2=None, String=None, TextOperator=None, DateOperator=None,  # noqa: N802,N803
            ScopeType=None):
        t = int(Type)
        rule = {"type": t}
        if Operator is not None:
            rule["op"] = int(Operator)
        elif t == 1:
            rule["op"] = 1  # xlBetween
        if Formula1 is not None:
            rule["formula1"] = _cf_value(Formula1) if t == 1 else _f(Formula1)
        if Formula2 is not None:
            rule["formula2"] = _cf_value(Formula2) if t == 1 else _f(Formula2)
        if t == 9:
            rule["text"] = str(String or "")
            if TextOperator is not None:
                rule["text_op"] = int(TextOperator)
        if t == 11:  # xlTimePeriod: A Date Occurring
            rule["time_period"] = int(DateOperator or 0)
        if t in (1, 2) and Formula1 is None:
            raise ApplicationDefinedError("FormatConditions.Add needs Formula1")
        # a formula that is a range of several cells or an array is no condition: Excel raises (Excel 16, measured
        # 2026-12-12: =A1:A2, ={1,0} and a Cell Value equal to =$A$1:$A$3; finder f24-11 took them)
        import re as _re

        for f in (rule.get("formula1"), rule.get("formula2")):
            if t in (1, 2) and isinstance(f, str) and (f.startswith("={") or _re.fullmatch(
                    r"=(?:'[^']+'!|[A-Za-z_][\w.]*!)?\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+", f)):
                raise ApplicationDefinedError("A conditional format's formula can't be a range of several cells or an array")
        # StopIfTrue is True from here and from AddAboveAverage (Excel 16, measured 2026-12-02: recorded macros set it back)
        return self._add(stop_if_true=True, **rule)

    def AddColorScale(self, ColorScaleType=3):  # noqa: N802,N803
        n = int(ColorScaleType)
        cols = [0x6B69F8, 0x84EBFF, 0x7BBE63] if n == 3 else [0x2871FF, 0x9CEFFF, 0x9CEFFF]  # (two points: Excel's orange to yellow)
        return self._add(type=3, points=n, colors=cols)

    def AddDatabar(self):  # noqa: N802
        """A data bar from the lowest to the highest value (MinPoint.Type xlConditionValueLowestValue, as Excel's method makes
        it; the UI's bars are automatic)."""
        fc = self._add(type=4)
        fc.MinPoint.Modify(1)
        fc.MaxPoint.Modify(2)
        return fc

    def AddIconSetCondition(self):  # noqa: N802
        """An icon set (3 traffic lights by default); change IconSet, IconCriteria, ReverseOrder, ShowIconOnly."""
        return self._add(type=6, icon_style=4)

    def AddTop10(self):  # noqa: N802
        return self._add(type=5, rank=10, bottom=False)

    def AddAboveAverage(self):  # noqa: N802
        return self._add(type=12, below=False, stop_if_true=True)

    def AddUniqueValues(self):  # noqa: N802
        return self._add(type=8, duplicate=False)  # (xlUnique until DupeUnique is set, as Excel's)

    @property
    def Count(self):  # noqa: N802
        return len(self._rules())

    def Item(self, Index):  # noqa: N802,N803
        rs = self._rules()
        i = int(Index)
        if not 1 <= i <= len(rs):
            raise SubscriptOutOfRangeError("FormatConditions index out of range")
        return FormatCondition(self._sheet, rs[i - 1]["id"])

    def __call__(self, *args, **kwargs):
        # like Excel: Coll(Index) is Coll.Item(Index), Coll() is the collection itself
        return self.Item(*args, **kwargs) if args or kwargs else self

    def __iter__(self):
        return iter([FormatCondition(self._sheet, r["id"]) for r in self._rules()])

    def __len__(self):
        return self.Count

    def Delete(self):  # noqa: N802
        if _many_areas("cf.clear_areas", self._sheet, self._rng._areas):
            return
        for a in self._rng._areas:
            _rq("cf.clear", sheet=self._sheet, rect=list(a))


# ---------------------------------------------------------------------------
# data validation
# ---------------------------------------------------------------------------
class Validation:
    def __init__(self, rng):
        self._rng = rng
        self._sheet = rng._sheet

    def _at(self, row, col):
        return _rq("dv.get", sheet=self._sheet, row=row, col=col)

    def _get(self) -> dict:
        """The rule of the range: every cell must have the same one, or Excel's properties raise 1004."""
        areas = [tuple(a) for a in self._rng._areas]
        a = areas[0]
        r = self._at(a[0], a[1])
        if r is None:
            raise ApplicationDefinedError("This range has no data validation (use Validation.Add first)")
        if len(areas) == 1 and a[0] == a[2] and a[1] == a[3]:
            return r
        look = {k: v for k, v in r.items() if k != "ranges"}
        todo = _subtract(areas, r.get("ranges") or [])
        for _ in range(4096):  # each step takes at least the cell it asks about
            if not todo:
                return r
            b = todo[0]
            o = self._at(b[0], b[1])
            if o is None or {k: v for k, v in o.items() if k != "ranges"} != look:
                raise ApplicationDefinedError("The cells of the range have different data validation (or some have none)")
            todo = _subtract(todo, o.get("ranges") or [(b[0], b[1], b[0], b[1])])
        return r

    def _has_any(self) -> bool:
        """Whether any cell of the range has data validation."""
        any_of_many = _many_areas("dv.any", self._sheet, self._rng._areas)
        if any_of_many is not None:
            return bool(any_of_many[0])
        for a in self._rng._areas:
            if a[0] == a[2] and a[1] == a[3]:
                if self._at(a[0], a[1]) is not None:
                    return True
            elif _rq("range.special", sheet=self._sheet, rect=list(a), kind=-4174, values=1 | 2 | 4 | 16):  # xlCellTypeAllValidation
                return True
        return False

    def _modify(self, **rule):
        for a in self._rng._areas:
            _rq("dv.modify", sheet=self._sheet, rect=list(a), rule=rule)

    @property
    def IMEMode(self):  # noqa: N802
        """The input method's mode (xlIMEModeNoControl): YCGrid leaves the input method as it is. A recorded macro sets
        it with every rule."""
        self._get()
        return 0

    @IMEMode.setter
    def IMEMode(self, v):  # noqa: N802
        self._get()

    def Add(self, Type, AlertStyle=1, Operator=1, Formula1=None, Formula2=None):  # noqa: N802,N803
        """Like Excel, raises 1004 when a cell of the range already has data validation (Delete it first) or the rule
        is incomplete (a list without Formula1, Between without Formula2, a number that isn't one)."""
        rule = {"type": int(Type), "alert": int(1 if AlertStyle is None else AlertStyle), "op": int(1 if Operator is None else Operator),
                "formula1": _f(Formula1), "formula2": _f(Formula2)}
        _check_dv(rule)
        self._check_formulas(rule)
        if self._has_any():
            raise ApplicationDefinedError("The range already has data validation (use Validation.Delete or Modify)")
        # the formulas are written for the first area's first cell; each area gets them for its own (finder f34-12)
        if _many_areas("dv.set_areas", self._sheet, self._rng._areas, rule=rule):
            return
        first = self._rng._areas[0]
        for a in self._rng._areas:
            _rq("dv.set", sheet=self._sheet, rect=list(a), rule=rule, base=[first[0], first[1]])

    def Modify(self, Type=None, AlertStyle=None, Operator=None, Formula1=None, Formula2=None):  # noqa: N802,N803
        rule = {}
        for k, v in (("type", Type), ("alert", AlertStyle), ("op", Operator)):
            if v is not None:
                rule[k] = int(v)
        if Formula1 is not None:
            rule["formula1"] = _f(Formula1)
            rule["formula2"] = _f(Formula2)  # as Excel: a new Formula1 without a Formula2 leaves none
        elif Formula2 is not None:
            rule["formula2"] = _f(Formula2)
        if rule.keys() & {"type", "op", "formula1", "formula2"}:
            a = self._rng._areas[0]
            cur = self._at(a[0], a[1]) or {}
            merged = {"type": cur.get("type", 0), "op": cur.get("op", 1), "formula1": cur.get("formula1", ""), "formula2": cur.get("formula2", "")}
            merged.update({k: v for k, v in rule.items() if k in merged})
            _check_dv(merged)
            self._check_formulas(merged)
        self._modify(**rule)

    def _check_formulas(self, rule: dict):
        # a formula that gives an error at the range's first cell: Excel 16 refuses it (1004, measured 2026-11-28),
        # where its dialog asks "The formula currently evaluates to an error"
        t, op = int(rule.get("type", 0)), int(rule.get("op", 1))
        if t == 0:
            return
        fs = [rule.get("formula1") or ""]
        if t in (1, 2, 4, 5, 6) and op in (1, 2):
            fs.append(rule.get("formula2") or "")
        a = self._rng._areas[0]
        for f in fs:
            if f.startswith("=") and _rq("dv.formula_fails", sheet=self._sheet, row=a[0], col=a[1], formula=f, list=t == 3):
                raise ApplicationDefinedError("The formula currently evaluates to an error: " + f)

    def Delete(self):  # noqa: N802
        if _many_areas("dv.clear_areas", self._sheet, self._rng._areas):
            return
        for a in self._rng._areas:
            _rq("dv.clear", sheet=self._sheet, rect=list(a))

    def _prop(key, conv=lambda v: v):  # noqa: N805
        def g(self):
            return self._get()[key]

        def s(self, v):
            self._modify(**{key: conv(v)})

        return property(g, s)

    Type = _prop("type", int)
    Operator = _prop("op", int)
    AlertStyle = _prop("alert", int)
    IgnoreBlank = _prop("ignore_blank", bool)
    InCellDropdown = _prop("in_cell_dropdown", bool)
    ShowInput = _prop("show_input", bool)
    ShowError = _prop("show_error", bool)
    InputTitle = _prop("input_title", str)
    InputMessage = _prop("input_message", str)
    ErrorTitle = _prop("error_title", str)
    ErrorMessage = _prop("error_message", str)
    del _prop

    @property
    def Formula1(self):  # noqa: N802
        return self._get()["formula1"]

    @property
    def Formula2(self):  # noqa: N802
        return self._get()["formula2"]

    @property
    def Value(self):  # noqa: N802
        """Whether the value the range's first cell holds passes validation (the value a formula gives, not its text:
        ="b" is in the list a,b,c; the text '1 is in 1,2,3)."""
        a = self._rng._areas[0]
        cell = self._rng.Cells(1, 1)
        v = cell.Value2
        if v is None:
            text = ""
        elif isinstance(v, bool):
            text = "=TRUE" if v else "=FALSE"
        elif isinstance(v, (int, float)):
            # the stored number itself: its text read back is cut to 15 digits (a time 8:30 wasn't in a list of 8:30)
            return _rq("dv.check", sheet=self._sheet, row=a[0], col=a[1], text="=" + repr(float(v)), value=float(v))["valid"]
        elif isinstance(v, str):
            text = "'" + v  # the text as it is, never read as a number
        else:
            text = cell.Formula  # an error: the cell's own formula or constant gives it again
            text = "" if text is None else str(text)
        r = _rq("dv.check", sheet=self._sheet, row=a[0], col=a[1], text=text)
        return r["valid"]


def _subtract(rects, cuts) -> list:
    """The parts of rects (r0, c0, r1, c1) outside every cut."""
    out = [tuple(int(x) for x in r) for r in rects]
    for c in cuts:
        c0r, c0c, c1r, c1c = (int(x) for x in c)
        nxt = []
        for r0, q0, r1, q1 in out:
            if r1 < c0r or r0 > c1r or q1 < c0c or q0 > c1c:
                nxt.append((r0, q0, r1, q1))
                continue
            if r0 < c0r:
                nxt.append((r0, q0, c0r - 1, q1))
            if r1 > c1r:
                nxt.append((c1r + 1, q0, r1, q1))
            mr0, mr1 = max(r0, c0r), min(r1, c1r)
            if q0 < c0c:
                nxt.append((mr0, q0, mr1, c0c - 1))
            if q1 > c1c:
                nxt.append((mr0, c1c + 1, mr1, q1))
        out = nxt
    return out


def _is_number_text(s: str) -> bool:
    """A Formula1 / Formula2 Excel takes for a number, date or time rule: a formula, or a number, date or time."""
    s = s.strip()
    if s.startswith("="):
        return len(s) > 1
    try:
        float(s.replace(",", ""))
        return True
    except ValueError:
        return any(ch.isdigit() for ch in s)  # a date or time (2026-01-01, 9:30); "abc" is refused, as in Excel


def _limit_number(f: str):
    """A limit typed as a number (1.5, 10%, -1, =0.5): its value; None for a date, a time or a formula of references."""
    s = str(f).strip().lstrip("=").replace(",", "")
    try:
        return float(s[:-1]) / 100 if s.endswith("%") else float(s)
    except ValueError:
        return None


def _check_dv(rule: dict):
    """Refuses with 1004 what Excel's Validation.Add / Modify refuse."""
    t, op = int(rule.get("type", 0)), int(rule.get("op", 1))
    f1, f2 = rule.get("formula1", "") or "", rule.get("formula2", "") or ""
    if t == 0:  # xlValidateInputOnly
        return
    if not f1:
        raise ApplicationDefinedError("This kind of data validation needs Formula1")
    if t in (1, 2, 4, 5, 6):  # whole number, decimal, date, time, text length
        two = op in (1, 2)  # xlBetween, xlNotBetween
        if two and not f2:
            raise ApplicationDefinedError("Between and Not Between need Formula2")
        if not _is_number_text(f1) or (two and not _is_number_text(f2)):
            raise ApplicationDefinedError("Formula1 and Formula2 must be numbers or formulas")
        # a whole number or text length limit with a fraction, a negative length or date, a time of a day or more (Excel 16,
        # measured 2026-12-12, finder f34-6)
        for f in (f1, f2) if two else (f1,):
            x = _limit_number(f)
            if x is None:
                continue
            if t in (1, 6) and x != int(x):
                raise ApplicationDefinedError("The limit must be a whole number")
            if t in (4, 5, 6) and x < 0:
                raise ApplicationDefinedError("The limit can't be negative")
            if t == 5 and x >= 1:
                raise ApplicationDefinedError("A time limit must be less than a day")
        if two:
            try:
                lo, hi = float(f1.replace(",", "")), float(f2.replace(",", ""))
            except ValueError:
                return
            if lo > hi:
                raise ApplicationDefinedError("The minimum must be less than or equal to the maximum")


# ---------------------------------------------------------------------------
# AutoFilter
# ---------------------------------------------------------------------------
_TOP = {3: (True, False), 4: (False, False), 5: (True, True), 6: (False, True)}


def refuse_code_filter(sheet: int) -> None:
    """A protected sheet's filter isn't code's to change, AllowFiltering or not: that lets a person use the buttons. Only
    UserInterfaceOnly lets code in (Excel 16, measured 2026-12-10: Range.AutoFilter and ShowAllData raise; feature walk
    f9-22 filtered)."""
    from .errors import ProtectedError

    p = _rq("protect.get", sheet=sheet)
    if p and p.get("on") and not p.get("ui_only"):
        raise ProtectedError("You can't use this command on a protected sheet.")


def range_autofilter(rng, Field=None, Criteria1=None, Operator=1, Criteria2=None, VisibleDropDown=True):
    sheet = rng._sheet
    refuse_code_filter(sheet)
    a0 = rng._areas[0]
    # a table holding the range: its own filter (the Filter Button turned on when it is off), and without arguments its
    # Filter Button on or off; elsewhere the sheet's AutoFilter, which a table's buttons never are (Excel 16, measured
    # 2026-12-02: a list beside a table gets its filter, the table keeps its own; the call turned the table's off)
    table = _rq("af.owner", sheet=sheet, row=a0[0], col=a0[1], any=True, rect=list(a0)) or 0
    # an empty cell outside the table, beside it (A1 right above a table in A2:D7), filters nothing: Excel raises (Excel 16,
    # measured 2026-12-12, finder f18-12; YCGrid filtered the table); a plain list there is filtered from it, as in Excel
    if rng._one_cell() and rng.ListObject is None and rng.Value2 in (None, ""):
        from .excel import Worksheet

        f = _filter_rect(rng)
        for lo in Worksheet(sheet).ListObjects:
            b = lo.Range._a
            if f and f[0] <= b[2] and b[0] <= f[2] and f[1] <= b[3] and b[1] <= f[3]:
                raise ApplicationDefinedError("AutoFilter method of Range class failed: the cell is outside the table")
    af = _rq("af.get", sheet=sheet, table=table) if table else _rq("af.get", sheet=sheet)
    on = bool(af and af.get("on")) and (bool(table) or not af.get("table_owned"))
    if Field is None and Criteria1 is None:
        if table:
            # turned off this way the filter goes and its rows show (Excel 16, measured by the macro replay: only
            # ShowAutoFilterDropDown = False keeps the filter, finder f18-28)
            if on:
                _rq("af.show_all", sheet=sheet, table=table)
            _rq("table.update", sheet=sheet, id=table, props={"filter_button": not on})
            # ... and the sheet's AutoFilter the table's buttons were goes with them: Worksheet.AutoFilter reads Nothing
            # (Excel 16, measured by the macro replay, cases of ListObjects.Add() then Selection.AutoFilter())
            if on and (_rq("af.get", sheet=sheet) or {}).get("table_owned"):
                _rq("af.set", sheet=sheet, rect=None)
        else:
            _rq("af.set", sheet=sheet, rect=None if on else _filter_rect(rng))
        return True
    if not on:
        if table:
            _rq("table.update", sheet=sheet, id=table, props={"filter_button": True})
        else:
            rect = _filter_rect(rng)
            if not 1 <= int(1 if Field is None else Field) <= rect[3] - rect[1] + 1:  # no filter is left behind (Excel 16, measured 2026-12-02)
                raise ApplicationDefinedError("AutoFilter method of Range class failed: Field is outside the range")
            _rq("af.set", sheet=sheet, rect=rect)
    p = {"sheet": sheet, "field": int(Field or 1)}
    if table:
        p["table"] = table
    op = int(Operator or 1)
    # (xlFilterNoFill, xlFilterAutomaticFontColor and xlFilterNoIcon take no Criteria1: finder f18-24 cleared the column)
    if Criteria1 is None and op not in (12, 13, 14) and not (op == 7 and Criteria2 is not None):
        p["kind"] = 0
    elif op == 7 and Criteria2 is not None:
        # the filter menu's date tree as a recorded macro writes it: Criteria2:=Array(level, date, ...), level 0 year, 1
        # month, 2 day, 3 hour, 4 minute, 5 second, the dates in the region's order or US Excel's (Excel 16, measured
        # 2026-12-10; feature walks f8-1, f3-20: the call filtered nothing and cleared the column's criterion)
        pairs = list(Criteria2) if isinstance(Criteria2, (list, tuple)) else [Criteria2]
        items = []
        for i in range(0, len(pairs) - 1, 2):
            items.append(f"d{int(pairs[i])}:{_group_date(pairs[i + 1])!r}")
        if Criteria1 is not None:
            vals = Criteria1 if isinstance(Criteria1, (list, tuple)) else [Criteria1]
            items += ["t:" + str(v).lstrip("=") for v in vals if v not in ("", "=")]
        if not items:
            raise ApplicationDefinedError("AutoFilter method of Range class failed: Criteria2 holds no date")
        p.update(kind=8, values=items)
    elif op == 7:  # xlFilterValues
        vals = Criteria1 if isinstance(Criteria1, (list, tuple)) else [Criteria1]
        p.update(kind=1, values=[str(v).lstrip("=") for v in vals if v not in ("", "=")], blanks=any(v in ("", "=") for v in vals))
    elif op in _TOP:
        top, pct = _TOP[op]
        # a column that holds an error value takes no Top 10: Excel 16 refuses it (measured 2026-11-28: #DIV/0! among
        # the numbers raises for the top and bottom items and percents; without it, the same rows as YCGrid's)
        # the count as a whole number ("2.5" is 2), 1 to 500 items or 1 to 100 percent, else refused before anything is
        # set (Excel 16, measured 2026-12-12, finder f33-10: "2.5" raised a ValueError, 0 and 501 filtered)
        try:
            count = int(float(Criteria1))
        except (TypeError, ValueError):
            raise ApplicationDefinedError("AutoFilter method of Range class failed") from None
        if not 1 <= count <= (100 if pct else 500):
            raise ApplicationDefinedError("AutoFilter method of Range class failed")
        cur = _rq("af.get", sheet=sheet, table=table) if table else _rq("af.get", sheet=sheet)
        if cur and cur.get("range"):
            r0, c0, r1, _ = cur["range"]
            col = c0 + int(Field or 1) - 1
            body = [r0 + 1, col, r1, col]
            if r1 > r0 and any(_rq("range.special", sheet=sheet, rect=body, kind=k, values=16, part=True) for k in (-4123, 2)):
                raise ApplicationDefinedError("AutoFilter method of Range class failed: a Top 10 filter over a column that holds an error value")
        p.update(kind=3, top=top, percent=pct, count=count)
    elif op in (8, 9):  # xlFilterCellColor, xlFilterFontColor: Criteria1 is an RGB color
        v = int(Criteria1)
        argb = 0xFF000000 | ((v & 0xFF) << 16) | (v & 0xFF00) | ((v >> 16) & 0xFF)
        p.update(kind=4 if op == 8 else 5, color=argb)
    elif op in (12, 13):  # xlFilterNoFill, xlFilterAutomaticFontColor
        p.update(kind=4 if op == 12 else 5, color=0)
    elif op == 10:  # xlFilterIcon: Criteria1 is ActiveWorkbook.IconSets(xl3Arrows).Item(n) (1 = the lowest values' icon)
        if Criteria1 is None or not hasattr(Criteria1, "Parent"):
            p.update(kind=7, icon_set=0, icon=-1)
        else:
            p.update(kind=7, icon_set=int(Criteria1.Parent.ID), icon=int(Criteria1.Index) - 1)
    elif op == 14:  # xlFilterNoIcon: the cells without a conditional formatting icon
        p.update(kind=7, icon_set=0, icon=-1)
    elif op == 11:  # xlFilterDynamic: Criteria1 is an XlDynamicFilterCriteria (xlFilterToday, xlFilterAboveAverage...)
        p.update(kind=6, dynamic=int(Criteria1))
    else:
        c1 = str(Criteria1)
        if c1[:1] not in "<>=":
            c1 = "=" + c1
        p.update(kind=2, crit1=c1)
        if Criteria2 is not None:
            c2 = str(Criteria2)
            if c2[:1] not in "<>=":
                c2 = "=" + c2
            p.update(crit2=c2, **{"or": op == 2})
    _rq("af.column", **p)
    return True


def _group_date(v):
    """A date of Criteria2's date groups as a serial: a date, a number, or a text in year-first or US order with an
    optional time ("2026/2/3", "2/3/2026", "2026/2/17 9:00")."""
    import datetime as dt

    from .types import datetime_to_serial

    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, (dt.datetime, dt.date)):
        return float(datetime_to_serial(v if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day)))
    text = str(v).strip()
    day, _, clock = text.partition(" ")
    parts = [int(x) for x in day.replace("-", "/").split("/")]
    if len(parts) != 3:
        raise ApplicationDefinedError(f"AutoFilter method of Range class failed: {v!r} is no date")
    y, m, d = parts if parts[0] > 31 else (parts[2], parts[0], parts[1])
    h = mi = s = 0
    if clock:
        hms = [int(float(x)) for x in clock.split(":")]
        h, mi, s = (hms + [0, 0, 0])[:3]
    return float(datetime_to_serial(dt.datetime(y, m, d, h, mi, s)))


def _filter_rect(rng):
    from . import excel

    a = rng._areas[0]
    # one merged cell is one cell: the list around it (Excel 16, measured 2026-12-10: B3 of B3:C4 merged inside A1:E6
    # filters $A$1:$E$6; feature walk f1-19 filtered B3:C6)
    if (a[0] == a[2] and a[1] == a[3]) or rng._one_cell():
        # without the columns of a table beside the cell (FilterListAround)
        list_ = excel.Range._from(rng._sheet, [tuple(_rq("range.current_region", sheet=rng._sheet, row=a[0], col=a[1], list=True, filter=True))])
        g = list_._areas[0]
        inside = a[0] <= g[0] and g[2] <= a[2] and a[1] <= g[1] and g[3] <= a[3]
        if inside and rng.Cells(1, 1).Formula == "":  # nothing around it (Excel 16, measured 2026-12-02)
            raise ApplicationDefinedError("AutoFilter method of Range class failed: there is no data around the cell")
        return list(list_._areas[0])
    # cells that hold nothing at all take no filter (Excel 16, measured 2026-12-10: A10:C12 under a list, or row 7 and row 9
    # under it, raise "This can't be applied to the selected range."; feature walks f8-34, f9-29 put buttons there)
    # beside a table they do (F1:F6 right of a table A1:E6, Excel 16 measured: TableEdgeTest)
    tables = _rq("table.list", sheet=rng._sheet)
    r1 = a[2] if a[2] < 1 << 30 else rng.Worksheet.RowLimit - 1
    touches = any(t[0] - 1 <= r1 and a[0] <= t[2] + 1 and t[1] - 1 <= a[3] and a[1] <= t[3] + 1
                  for t in (x["range"] for x in (tables if isinstance(tables, list) else [])
                            if isinstance(x, dict) and "range" in x))
    # what is asked is the list the filter takes, grown down through the data under the cells: blank A1:E6 over a list
    # in A7:E13 filters $A$1:$E$13 (Excel 16, measured; macro_diff seed 715)
    ext = _rq("af.extent", sheet=rng._sheet, rect=list(a))
    ask = tuple(ext) if isinstance(ext, (list, tuple)) and len(ext) == 4 else a
    if not touches and not rng.Worksheet.Evaluate("COUNTA(" + excel.Range._from(rng._sheet, [ask]).Address + ")"):
        raise ApplicationDefinedError("This can't be applied to the selected range. Select a single cell in a range and try again.")
    return list(a)


class AutoFilter:
    """Worksheet.AutoFilter (None when the sheet has no filter); ListObject.AutoFilter (a table's own buttons)."""

    def __init__(self, sheet_id: int, table: int = 0):
        self._sheet = sheet_id
        self._table = table

    def _get(self):
        return _rq("af.get", sheet=self._sheet, table=self._table)

    @property
    def Range(self):  # noqa: N802
        from . import excel

        return excel.Range._from(self._sheet, [tuple(self._get()["range"])])

    @property
    def FilterMode(self):  # noqa: N802
        return self._get()["hidden_rows"] > 0

    def ShowAllData(self):  # noqa: N802
        refuse_code_filter(self._sheet)
        _rq("af.show_all", sheet=self._sheet, table=self._table)

    def ApplyFilter(self):  # noqa: N802
        _rq("af.reapply", sheet=self._sheet, table=self._table)

    @property
    def Filters(self):  # noqa: N802
        """AutoFilter.Filters: Filters(i) / Filters.Item(i) is column i of the list (a Filter: On, Criteria1, Criteria2,
        Operator), Filters.Count the list's columns, as in Excel; Filters[k] and len(Filters) still give the filtered
        columns' settings (dicts)."""
        return _Filters(self)

    @property
    def Sort(self):  # noqa: N802
        """AutoFilter.Sort: the list's sort (SortFields, Apply); the filter buttons show it and Reapply sorts again.
        One object a list, as Excel's: a recorded macro's .Sort.SortFields.Clear, .Sort.SortFields.Add and .Sort.Apply
        each ask for it, and a new one each time sorted by nothing."""
        return _AF_SORTS.setdefault((self._sheet, self._table), AutoFilterSort(self._sheet, self._table))


class _Filters:
    def __init__(self, af):
        self._af = af

    def _columns(self):
        return self._af._get()["columns"]

    @property
    def Count(self):  # noqa: N802
        r = self._af._get()["range"]
        return int(r[3]) - int(r[1]) + 1

    def Item(self, Index):  # noqa: N802,N803
        i = int(Index)
        if not 1 <= i <= self.Count:
            raise IndexError(f"AutoFilter.Filters({i}): the list has {self.Count} columns")
        return Filter(self._af, i)

    def __call__(self, Index):  # noqa: N803
        return self.Item(Index)

    def __getitem__(self, k):
        return self._columns()[k]

    def __len__(self):
        return len(self._columns())

    def __iter__(self):
        return iter(self._columns())


class Filter:
    """One column of an AutoFilter (AutoFilter.Filters(i)): On, Criteria1, Criteria2, Operator, as Excel reads them."""

    def __init__(self, af, field):
        self._af, self._field = af, field

    def _col(self):
        for c in self._af._get()["columns"]:
            if int(c["field"]) == self._field and int(c["kind"]) != 0:
                return c
        return None

    @property
    def On(self):  # noqa: N802
        return self._col() is not None

    def _read(self):
        """(Operator, Criteria1, Criteria2) as Excel gives them."""
        c = self._col()
        if c is None:
            return 0, None, None
        k = int(c["kind"])
        if k == 1:
            vals = ["=" + v for v in c["values"]] + (["="] if c.get("blanks") else [])
            if len(vals) == 1:
                return 0, vals[0], None
            if len(vals) == 2:
                return 2, vals[0], vals[1]  # xlOr
            return 7, vals, None  # xlFilterValues
        if k == 2:
            if c.get("crit2"):
                return (2 if c.get("or") else 1), c["crit1"], c["crit2"]
            return 0, c["crit1"], None
        if k == 3:
            op = {(True, False): 3, (False, False): 4, (True, True): 5, (False, True): 6}[(bool(c["top"]), bool(c["percent"]))]
            return op, self._top_threshold(c), None
        if k in (4, 5):
            argb = int(c.get("color", 0))
            if not argb:
                return (12 if k == 4 else 13), None, None  # xlFilterNoFill / xlFilterAutomaticFontColor
            return (8 if k == 4 else 9), ((argb & 0xFF) << 16) | (argb & 0xFF00) | ((argb >> 16) & 0xFF), None
        if k == 6:
            return 11, int(c.get("dynamic", 0)), None  # xlFilterDynamic
        if k == 7:
            return (10 if int(c.get("icon_set", 0)) else 14), None, None  # xlFilterIcon / xlFilterNoIcon
        return 0, None, None

    def _top_threshold(self, c):
        """A Top 10 filter's Criteria1 reads the threshold it found, ">=1000.4" (Excel 16, measured 2026-12-10, feature
        walk f8-26); the count while the column holds no number."""
        from . import excel

        r = self._af._get()["range"]
        col = int(r[1]) + self._field - 1
        if int(r[2]) <= int(r[0]):
            return int(c["count"])
        vals = excel.Range._from(self._af._sheet, [(int(r[0]) + 1, col, int(r[2]), col)]).Value2
        rows = vals if isinstance(vals, (list, tuple)) else [[vals]]
        nums = sorted((x[0] if isinstance(x, (list, tuple)) else x) for x in rows
                      if isinstance(x[0] if isinstance(x, (list, tuple)) else x, (int, float))
                      and not isinstance(x[0] if isinstance(x, (list, tuple)) else x, bool))
        if not nums:
            return int(c["count"])
        n = int(c["count"])
        k = max(1, int(len(nums) * n / 100)) if c["percent"] else max(1, n)
        k = min(k, len(nums))
        v = nums[-k] if c["top"] else nums[k - 1]
        return (">=" if c["top"] else "<=") + f"{v:.15g}"

    @property
    def Operator(self):  # noqa: N802
        return self._read()[0]

    @property
    def Criteria1(self):  # noqa: N802
        return self._read()[1]

    @property
    def Criteria2(self):  # noqa: N802
        return self._read()[2]

    @property
    def Count(self):  # noqa: N802
        op, c1, c2 = self._read()
        return 0 if c1 is None else (len(c1) if isinstance(c1, list) else 1 + (c2 is not None))


class _AfSortField:
    def __init__(self, sheet_id, col, desc, table=0):
        self._sheet, self._col, self._table = sheet_id, col, table
        self.Order = 2 if desc else 1  # xlDescending / xlAscending

    @property
    def Key(self):  # noqa: N802
        from . import excel

        r = _rq("af.get", sheet=self._sheet, table=self._table)["range"]
        return excel.Range._from(self._sheet, [(r[0], r[1] + self._col, r[2], r[1] + self._col)])


class _AfSortFields:
    def __init__(self, owner):
        self._o = owner

    def _list(self):
        if self._o._pending is not None:
            return self._o._pending
        af = _rq("af.get", sheet=self._o._sheet, table=self._o._table) or {}
        return [_AfSortField(self._o._sheet, c, d, self._o._table) for c, d in af.get("sort", [])]

    @property
    def Count(self):  # noqa: N802
        return len(self._list())

    def __call__(self, Index):  # noqa: N803
        return self._list()[int(Index) - 1]

    Item = __call__

    def Clear(self):  # noqa: N802
        self._o._pending = []

    def Add(self, Key, SortOn=0, Order=1, CustomOrder=None, DataOption=0):  # noqa: N802,N803
        """Key: a cell or column of the filter range."""
        r = _rq("af.get", sheet=self._o._sheet, table=self._o._table)["range"]
        col = (Key._a[1] if hasattr(Key, "_a") else int(Key)) - r[1]
        if col < 0 or col > r[3] - r[1]:
            raise ApplicationDefinedError("The sort key is outside the filter range")
        if self._o._pending is None:
            self._o._pending = []
        f = _AfSortField(self._o._sheet, col, Order == 2, self._o._table)
        self._o._pending.append(f)
        return f

    Add2 = Add


_AF_SORTS = {}


class AutoFilterSort:
    """Worksheet.AutoFilter.Sort: SortFields.Add(Key, Order=xlDescending), then Apply sorts the list's visible rows."""

    def __init__(self, sheet_id, table=0):
        self._sheet = sheet_id
        self._table = table
        self._pending = None
        self.SortFields = _AfSortFields(self)
        self.Header = 1  # xlYes: the filter range has its header row

    def Apply(self):  # noqa: N802
        levels = [[f._col, f.Order == 2] for f in self.SortFields._list()]
        _rq("af.sort", sheet=self._sheet, levels=levels, table=self._table)
        self._pending = None
