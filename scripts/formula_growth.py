# SPDX-License-Identifier: Apache-2.0
r"""Which formulas take the square of the rows when they are filled down a long list: every function, the same way.

    <YCGrid>\runtime\python\python.exe -E -s scripts\formula_growth.py [--only MEDIAN,XLOOKUP] [--shape above] [--exe path] [--all]
    ... scripts\formula_growth.py --against <an older ycgrid.exe>

Every function that reads a range is filled down beside a list of 3,000 and of 12,000 rows, over the rows above (D$2:D2),
over the whole list (D$2:D$12001), with rows kept free under it (D$2:D$12061), and over the rows below (D2:D$12001), and entered once. Four times the rows take about
four times as long where the formulas share what they read, and sixteen times where each reads the list again: 0.5 s for
12,000 rows is five minutes for 300,000. The combinations people type (a SUMPRODUCT of conditions, MEDIAN(IF(...)), a
count of different values) are in the list too. A slow one fails the run unless KNOWN says why it stays.
A function of the program that is neither in FORMULAS nor in VALUES fails it too, so a new one can't be left out.
YCGrid runs on four processor cores, as on a small laptop, and one runs for every four cores there are.

--against: the same formulas give what the older program gives, over four lists of MIXED rows: one as above, one with
blanks, texts, logical values, errors and Decimals among its cells, one with them near its end, one with codes like 50 beside "0050". Run it after a change to
what the formulas share, with a few --seed.
"""
from __future__ import annotations

import argparse
import ctypes
import glob
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
SMALL, LARGE = 3000, 12000
MIXED = 400
KINDS = ("clean", "mixed", "late", "codes")
CODES = ["S0", "S1", "S2", "S3", "S4", "S5", 2330, 2317, 50, "'0050", "'2454", "'00878"]   # (names, numbers and texts that read as numbers)
LIMIT = 10.0  # seconds for one formula

# {A} is a range of column A in the shape measured. A: symbols (CODES), B: sides, C: whole numbers, D: prices, E: times going up,
# F: factors near 1, G: prices beside D's, H: names nobody shares; J1:J2: a criterion for the database functions
ONE = "SUM AVERAGE AVERAGEA COUNT COUNTA COUNTBLANK MAX MAXA MIN MINA MEDIAN SUMSQ STDEV STDEV.S STDEV.P STDEVP STDEVA STDEVPA VAR VAR.S VAR.P VARP VARA VARPA " \
      "AVEDEV DEVSQ GEOMEAN HARMEAN KURT SKEW SKEW.P MODE MODE.SNGL GCD LCM MULTINOMIAL AND OR XOR IMSUM IRR ROWS COLUMNS AREAS"
TWO = "CORREL PEARSON COVAR COVARIANCE.P COVARIANCE.S SLOPE INTERCEPT RSQ STEYX SUMX2MY2 SUMX2PY2 SUMXMY2 SUMPRODUCT F.TEST FTEST CHISQ.TEST CHITEST"
FORMULAS: dict[str, list[str]] = {n: [f"={n}({{D}})"] for n in ONE.split()} | {n: [f"={n}({{D}},{{G}})"] for n in TWO.split()} | {
    "MODE": ["=MODE({C})"], "MODE.SNGL": ["=MODE.SNGL({C})"], "MODE.MULT": ["=MAX(MODE.MULT({C}))"], "GCD": ["=GCD({C})"], "LCM": ["=LCM({B0})"],
    "PRODUCT": ["=PRODUCT({F})", "=PRODUCT(1+({F}-1))-1"], "IMPRODUCT": ["=IMPRODUCT({F})"], "TYPE": ["=TYPE({D})"],
    "MULTINOMIAL": ["=MULTINOMIAL({B0})"], "NPV": ["=NPV(0.0001,{C})"], "XNPV": ["=XNPV(0.05,{C},{E})"], "XIRR": ["=XIRR({D},{E})"], "MIRR": ["=MIRR({D},0.1,0.1)"],
    "FVSCHEDULE": ["=FVSCHEDULE(1,{B0})"], "SERIESSUM": ["=SERIESSUM(0.5,0,1,{C})"],
    "COUNTA": ["=COUNTA({A})", "=COUNTA(UNIQUE({A}))"], "COUNTBLANK": ["=COUNTBLANK({A})"],
    "CONCAT": ["=LEN(CONCAT({B0}))"], "TEXTJOIN": ['=LEN(TEXTJOIN(",",TRUE,{B0}))', '=LEN(TEXTJOIN(",",TRUE,IF({A}=A2,{B0},"")))'],
    "SUBTOTAL": ["=SUBTOTAL(9,{D})", "=SUBTOTAL(103,{A})", "=SUBTOTAL(1,{D})", "=SUBTOTAL(7,{D})", "=SUBTOTAL(6,{F})"],
    "AGGREGATE": ["=AGGREGATE(9,6,{D})", "=AGGREGATE(4,5,{D})", "=AGGREGATE(14,6,{D},2)", "=AGGREGATE(12,6,{D})", "=AGGREGATE(15,6,{D}/({A}=A2),1)"],
    "SUMIF": ["=SUMIF({A},A2,{D})", '=SUMIF({D},">"&D2)', '=SUMIF({A},"S1*",{C})'], "AVERAGEIF": ["=AVERAGEIF({A},A2,{D})"],
    "COUNTIF": ["=COUNTIF({A},A2)", '=COUNTIF({D},">"&D2)', '=COUNTIF({A},"*"&A2&"*")', "=COUNTIF({H},H2)", '=COUNTIF({D},"<="&D2)-COUNTIF({D},"<"&D2-5)'],
    "SUMIFS": ["=SUMIFS({D},{A},A2,{B},B2)", '=SUMIFS({C},{A},A2,{E},"<="&E2)', '=SUMIFS({C},{E},">="&E2-1,{E},"<="&E2)', '=SUMIFS({C},{A},A2,{D},">"&D2)',
               '=SUMIFS({D},{C},">"&C2)'],
    "COUNTIFS": ["=COUNTIFS({A},A2,{B},B2)", '=COUNTIFS({A},A2,{D},">"&D2)', '=COUNTIFS({D},">"&D2,{G},">"&G2)'],
    "AVERAGEIFS": ["=AVERAGEIFS({D},{A},A2,{B},B2)", '=AVERAGEIFS({D},{E},">"&E2-1,{E},"<="&E2)'],
    "MAXIFS": ["=MAXIFS({D},{A},A2)", '=MAXIFS({D},{A},A2,{E},"<"&E2)', '=MAXIFS({D},{E},">"&E2-1,{E},"<="&E2)'], "MINIFS": ["=MINIFS({D},{A},A2)", '=MINIFS({D},{C},">"&C2)'],
    "MATCH": ["=MATCH(A2,{A},0)", "=MATCH(H2,{H},0)", "=MATCH(E2,{E},1)", '=MATCH("zz*",{A},0)', "=MATCH(1,({A}=A2)*({B}=B2),0)", "=MATCH(D2-0.001,{D},0)"],
    "XMATCH": ["=XMATCH(H2,{H})", "=XMATCH(E2+0.01,{E},-1)", "=XMATCH(D2+0.001,{D},1)", "=XMATCH(E2,{E},0,2)", "=XMATCH(A2,{A},0,-1)"],
    "LOOKUP": ["=LOOKUP(E2,{E},{D})", "=LOOKUP(9.99E+307,{D})", "=LOOKUP(2,1/({A}=A2),{D})"],
    "VLOOKUP": ["=VLOOKUP(A2,{A:D},4,FALSE)", "=VLOOKUP(E2,{E:F},2,TRUE)", '=VLOOKUP(A2&"*",{A:D},3,FALSE)'], "HLOOKUP": ['=HLOOKUP("Price",A$1:D$%N%,ROW(),FALSE)'],
    "XLOOKUP": ["=XLOOKUP(H2,{H},{D})", '=XLOOKUP(A2,{A},{D},"",0,-1)', '=XLOOKUP(E2+0.01,{E},{D},"",-1)', '=XLOOKUP(D2+0.001,{D},{C},"",1)', "=XLOOKUP(E2,{E},{D},0,0,2)",
                '=XLOOKUP(1,({A}=A2)*({B}=B2),{D})', '=XLOOKUP(A2&B2,{A}&{B},{D})', '=XLOOKUP("zz*",{A},{D},"",2)'],
    "INDEX": ["=INDEX({D},ROWS({D}))", "=SUM(D$2:INDEX({D},ROWS({D})))", "=INDEX({D},MATCH(MAX({C}),{C},0))"],
    "OFFSET": ["=SUM(OFFSET(D$2,0,0,ROW()-1,1))", "=AVERAGE(OFFSET(D2,0,0,20,1))"], "INDIRECT": ['=SUM(INDIRECT("D$2:D"&ROW()))'],
    "CHOOSE": ["=SUM(CHOOSE(1+MOD(ROW(),2),{C},{D}))"], "FORMULATEXT": ["=ROWS(FORMULATEXT({D}))"],
    "LARGE": ["=LARGE({D},3)", "=LARGE({D},ROW()/2)", "=LARGE(IF({A}=A2,{D}),1)"], "SMALL": ["=SMALL({D},3)", "=SMALL(IF({A}=A2,ROW({A})),1)"],
    "PERCENTILE": ["=PERCENTILE({D},0.9)"], "PERCENTILE.INC": ["=PERCENTILE.INC({D},0.9)", "=PERCENTILE.INC(IF({A}=A2,{D}),0.9)"], "PERCENTILE.EXC": ["=PERCENTILE.EXC({D},0.9)"],
    "QUARTILE": ["=QUARTILE({D},1)"], "QUARTILE.INC": ["=QUARTILE.INC({D},1)"], "QUARTILE.EXC": ["=QUARTILE.EXC({D},1)"], "TRIMMEAN": ["=TRIMMEAN({D},0.1)"],
    "RANK": ["=RANK(D2,{D})"], "RANK.EQ": ["=RANK.EQ(D2,{D},1)"], "RANK.AVG": ["=RANK.AVG(D2,{D})"],
    "PERCENTRANK": ["=PERCENTRANK({D},D2)"], "PERCENTRANK.INC": ["=PERCENTRANK.INC({D},D2)"], "PERCENTRANK.EXC": ["=PERCENTRANK.EXC({D},D2)"],
    "FORECAST": ["=FORECAST(E2,{D},{E})"], "FORECAST.LINEAR": ["=FORECAST.LINEAR(E2,{D},{E})"], "TREND": ["=TREND({D},{E},E2)"], "GROWTH": ["=GROWTH({D},{E},E2)"],
    "LINEST": ["=INDEX(LINEST({D},{E}),1)"], "LOGEST": ["=INDEX(LOGEST({D},{E}),1)"], "T.TEST": ["=T.TEST({D},{G},2,1)"], "TTEST": ["=TTEST({D},{G},2,1)"],
    "Z.TEST": ["=Z.TEST({D},400)"], "ZTEST": ["=ZTEST({D},400)"], "PROB": ["=PROB({C},{F},1,5)"], "FREQUENCY": ["=SUM(FREQUENCY({D},D2))"],
    "FORECAST.ETS": ["=FORECAST.ETS(60000,{D},{E})"], "FORECAST.ETS.CONFINT": ["=FORECAST.ETS.CONFINT(60000,{D},{E})"],
    "FORECAST.ETS.SEASONALITY": ["=FORECAST.ETS.SEASONALITY({D},{E})"], "FORECAST.ETS.STAT": ["=FORECAST.ETS.STAT({D},{E},1)"],
    "SUM": ["=SUM({D})", "=SUM(({A}=A2)*{D})", "=SUM(IF({A}=A2,{D}))", "=SUM(FILTER({D},{A}=A2))", '=SUM(SUMIFS({D},{A},A2,{B},{"Buy","Sell"}))', "=C2/SUM({C})", "=SUM({C:D})"],
    "AVERAGE": ["=AVERAGE({D})", "=AVERAGE(IF({A}=A2,{D}))", "=D2/AVERAGE({D})-1"], "MAX": ["=MAX({D})", "=MAX(IF({A}=A2,{D}))", "=D2/MAX({D})-1", "=MAX(({A}=A2)*{E})"],
    "MIN": ["=MIN({D})", "=MIN(IF({A}=A2,{D}))"], "MEDIAN": ["=MEDIAN({D})", "=MEDIAN(IF({A}=A2,{D}))"],
    "STDEV.S": ["=STDEV.S({D})", "=(D2-AVERAGE({D}))/STDEV.S({D})", "=STDEV.S(IF({A}=A2,{D}))"],
    "COUNT": ["=COUNT({D})", "=COUNT(IF({A}=A2,{D}))"],
    "SUMPRODUCT": ["=SUMPRODUCT({C},{D})", "=SUMPRODUCT({C},{D})/SUM({C})", "=SUMPRODUCT(({A}=A2)*{C}*{D})", '=SUMPRODUCT(({A}=A2)*({B}="Buy")*{C})', "=SUMPRODUCT(--({A}=A2),{C})",
                   "=SUMPRODUCT(({A}=A2)*({D}>D2))+1", "=SUMPRODUCT(1/COUNTIF({A},{A}))"],
    "UNIQUE": ["=ROWS(UNIQUE({A}))", "=ROWS(UNIQUE({H}))", "=ROWS(UNIQUE(FILTER({C},{A}=A2)))"], "FILTER": ["=ROWS(FILTER({D},{A}=A2))", "=INDEX(FILTER({D},{A}=A2),1)"],
    "SORT": ["=INDEX(SORT({D}),1)", "=INDEX(SORT({D},,-1),3)"], "SORTBY": ["=INDEX(SORTBY({A},{D},-1),1)"], "TAKE": ["=SUM(TAKE({D},-20))"], "DROP": ["=SUM(DROP({D},1))"],
    "CHOOSEROWS": ["=CHOOSEROWS({D},1)"], "CHOOSECOLS": ["=SUM(CHOOSECOLS({C:D},2))"], "EXPAND": ["=ROWS(EXPAND({D},ROWS({D})+1,1,0))"], "TOCOL": ["=SUM(TOCOL({C:D}))"],
    "TOROW": ["=COUNT(TOROW({D0}))"], "VSTACK": ["=SUM(VSTACK({C},{D}))"], "HSTACK": ["=SUM(HSTACK({C},{D}))"], "WRAPROWS": ["=SUM(WRAPROWS({D},5,0))"],
    "WRAPCOLS": ["=SUM(WRAPCOLS({D},5,0))"], "TRANSPOSE": ["=SUM(TRANSPOSE({D0}))"], "TRIMRANGE": ["=SUM(TRIMRANGE({D}))"], "MMULT": ["=SUM(MMULT({C:D},{1;2}))"],
    "REDUCE": ["=REDUCE(0,{C},LAMBDA(a,b,a+b))"], "SCAN": ["=MAX(SCAN(0,{C},LAMBDA(a,b,a+b)))"], "MAP": ["=SUM(MAP({C},LAMBDA(x,x*2)))"], "BYROW": ["=SUM(BYROW({C:D},SUM))"],
    "BYCOL": ["=SUM(BYCOL({C:D},SUM))"], "GROUPBY": ["=ROWS(GROUPBY({A},{D},SUM))"], "PIVOTBY": ["=ROWS(PIVOTBY({A},{B},{D},SUM))"], "PERCENTOF": ["=PERCENTOF(D2,{D})"],
    "ARRAYTOTEXT": ["=LEN(ARRAYTOTEXT({B0}))"], "ISREF": ["=ISREF({D})"], "LET": ["=LET(x,FILTER({D},{A}=A2),MAX(x)-MIN(x))"],
    "IF": ['=IF(COUNTIF({A},A2)>1,"again","")', "=IF(D2=MAX({D}),1,0)"], "ROW": ["=MAX(ROW({D}))"], "COLUMN": ["=MAX(COLUMN({D}))"],
    "NETWORKDAYS": ["=NETWORKDAYS(E2,E2+30,{E})"], "NETWORKDAYS.INTL": ["=NETWORKDAYS.INTL(E2,E2+30,1,{E})"], "WORKDAY": ["=WORKDAY(E2,5,{E})"], "WORKDAY.INTL": ["=WORKDAY.INTL(E2,5,1,{E})"],
} | {f"D{n}": [f'=D{n}({{T}},"Price",J$1:J$2)'] for n in "AVERAGE COUNT COUNTA GET MAX MIN PRODUCT STDEV STDEVP SUM VAR VARP".split()}

# functions of single values (and those that take a small table or go online): nothing in them grows with the list
VALUES = set("""
    ABS ACCRINT ACCRINTM ACOS ACOSH ACOT ACOTH ADDRESS AMORDEGRC AMORLINC ARABIC ASC ASIN ASINH ATAN ATAN2 ATANH BAHTTEXT BASE BESSELI BESSELJ BESSELK BESSELY
    BETA.DIST BETA.INV BETADIST BETAINV BIN2DEC BIN2HEX BIN2OCT BINOM.DIST BINOM.DIST.RANGE BINOM.INV BINOMDIST BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING
    CEILING.MATH CEILING.PRECISE CELL CHAR CHIDIST CHIINV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CLEAN CODE COMBIN COMBINA COMPLEX CONCATENATE
    CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT COS COSH COT COTH COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CRITBINOM CSC CSCH CUMIPMT CUMPRINC
    DATE DATEDIF DATESTRING DATEVALUE DATE_TO_EPOCH DAY DAYS DAYS360 DB DBCS DDB DEC2BIN DEC2HEX DEC2OCT DECIMAL DECIMAL.SCALE DEGREES DELTA DETECTLANGUAGE DISC
    DOLLAR DOLLARDE DOLLARFR DURATION EDATE EFFECT ENCODEURL EOMONTH EPOCH_TO_DATE ERF ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EVEN EXACT EXP EXPON.DIST
    EXPONDIST F.DIST F.DIST.RT F.INV F.INV.RT FACT FACTDOUBLE FALSE FDIST FILTERXML FIND FINDB FINV FISHER FISHERINV FIXED FLOOR FLOOR.MATH FLOOR.PRECISE FV
    GAMMA GAMMA.DIST GAMMA.INV GAMMADIST GAMMAINV GAMMALN GAMMALN.PRECISE GAUSS GESTEP GETPIVOTDATA HEX2BIN HEX2DEC HEX2OCT HOUR HYPERLINK HYPGEOM.DIST
    HYPGEOMDIST IFERROR IFNA IFS IMABS IMAGE IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMREAL
    IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMTAN INFO INT INTRATE IPMT ISBLANK ISDECIMAL ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER
    ISO.CEILING ISODD ISOMITTED ISOWEEKNUM ISPMT ISTEXT LAMBDA LEFT LEFTB LEN LENB LN LOG LOG10 LOGINV LOGNORM.DIST LOGNORM.INV LOGNORMDIST LOWER MAKEARRAY
    MDETERM MDURATION MID MIDB MINUTE MINVERSE MOD MONTH MROUND MUNIT N NA NEGBINOM.DIST NEGBINOMDIST NOMINAL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST
    NORMINV NORMSDIST NORMSINV NOT NOW NOW_NS NPER NUMBERSTRING NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODD ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PDURATION PERMUT
    PERMUTATIONA PHI PHONETIC PI PMT POISSON POISSON.DIST POWER PPMT PRICE PRICEDISC PRICEMAT PROPER PV QUOTE QUOTIENT RADIANS RAND RANDARRAY RANDBETWEEN RATE
    RECEIVED REGEXEXTRACT REGEXREPLACE REGEXTEST REPLACE REPLACEB REPT RIGHT RIGHTB ROMAN ROUND ROUNDDOWN ROUNDUP RRI SEARCH SEARCHB SEC SECH SECOND SEQUENCE
    SHEET SHEETS SIGN SIN SINH SLN SQRT SQRTPI STANDARDIZE STOCKHISTORY STREAM SUBSTITUTE SWITCH SYD T T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T TAN TANH
    TBILLEQ TBILLPRICE TBILLYIELD TDIST TEXT TEXTAFTER TEXTBEFORE TEXTSPLIT TIME TIMEVALUE TINV TODAY TRANSLATE TRIM TRUE TRUNC TS_FROM_PARTS TS_PART UNICHAR
    UNICODE UPPER USDOLLAR VALUE VALUETOTEXT VDB WEBSERVICE WEEKDAY WEEKNUM WEIBULL WEIBULL.DIST YEAR YEARFRAC YIELD YIELDDISC YIELDMAT
""".split())

# slow, and left so: the shapes, why, and the functions (every way of theirs) or single formulas. An everyday formula is
# made quick instead
KNOWN: list[tuple[str, str, list[str]]] = [
    ("above below", "a figure of a whole series, seldom wanted again for each row; Excel reads the rows again too",
     "KURT SKEW TRIMMEAN MODE MODE.SNGL MODE.MULT QUARTILE.EXC GCD MULTINOMIAL IMSUM IMPRODUCT AND OR XOR AVERAGEA MAXA MINA STDEVA STDEVPA VARA VARPA Z.TEST ZTEST T.TEST TTEST F.TEST FTEST "
     "CHISQ.TEST CHITEST PROB SUMX2MY2 SUMX2PY2 SUMXMY2 CORREL PEARSON COVAR COVARIANCE.P COVARIANCE.S SLOPE INTERCEPT RSQ STEYX LINEST LOGEST TREND GROWTH FORECAST FORECAST.LINEAR IRR XIRR MIRR XNPV "
     "NPV SERIESSUM FVSCHEDULE AGGREGATE FREQUENCY SMALL LARGE PERCENTOF DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP".split()
     + ["=PERCENTILE.INC(IF({A}=A2,{D}),0.9)", "=STDEV.S(IF({A}=A2,{D}))", "=SUBTOTAL(6,{F})", "=SUBTOTAL(7,{D})"]),
    ("above below", "gives a table or a changed list, entered once and not in each row",
     "SORT SORTBY GROUPBY PIVOTBY SCAN REDUCE MAP BYROW BYCOL MMULT TOCOL TOROW VSTACK HSTACK WRAPROWS WRAPCOLS TRANSPOSE TRIMRANGE DROP EXPAND CHOOSECOLS CHOOSEROWS ARRAYTOTEXT CONCAT TEXTJOIN LET".split()
     + ["=INDEX(FILTER({D},{A}=A2),1)", "=ROWS(UNIQUE(FILTER({C},{A}=A2)))", "=MAX(ROW({D}))", "=SUM({C:D})", "=SUMPRODUCT(1/COUNTIF({A},{A}))"]),
    ("above below", "a pattern, or two columns put together, looked for among the rows so far: the whole list is quick",
     ['=VLOOKUP(A2&"*",{A:D},3,FALSE)', "=MATCH(\"zz*\",{A},0)", '=XLOOKUP("zz*",{A},{D},"",2)', '=COUNTIF({A},"*"&A2&"*")', '=SUMIF({A},"S1*",{C})', "=XLOOKUP(A2&B2,{A}&{B},{D})"]),
    ("above list below", "the values beside numbers in no order add up in the order of the rows, or the last digits would differ; quick where they are in order",
     ['=SUMIF({D},">"&D2)', '=SUMIFS({D},{C},">"&C2)', '=MINIFS({D},{C},">"&C2)']),
    ("above below", "a rank among the rows so far by a price in no order: over the whole list it is quick",
     ['=SUMIFS({C},{A},A2,{D},">"&D2)', '=COUNTIFS({A},A2,{D},">"&D2)', "=SUMPRODUCT(({A}=A2)*({D}>D2))+1"]),
    ("above list below", "two columns compared by size at once, both with another number in each row", ['=COUNTIFS({D},">"&D2,{G},">"&G2)']),
    ("above list below", "a forecast fits its model to the whole series, once for each different series", ["FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT"]),
    ("above list below", "a list of holidays has tens of days, not thousands", ["NETWORKDAYS", "NETWORKDAYS.INTL", "WORKDAY", "WORKDAY.INTL"]),
    ("list", "one row of the list, or the counts beside one number, copied out of the whole of it: INDEX and COUNTIF are quick", ["CHOOSEROWS", "FREQUENCY"]),
    ("above list below", "another range in each row, picked by the row's number", ["CHOOSE"]),
    ("above list", "as many rows as the window holds are read, at each row", ['=MAXIFS({D},{E},">"&E2-1,{E},"<="&E2)', '=AVERAGEIFS({D},{E},">"&E2-1,{E},"<="&E2)']),
    ("below", "from a row to the end: seldom filled down, and each starts at another number, so they are added again",
     "STDEV STDEV.S STDEV.P STDEVP VAR VAR.S VAR.P VARP GEOMEAN SUBTOTAL SUMPRODUCT AVERAGEIF AVERAGEIFS MAXIFS MINIFS SUMIF SUMIFS COUNTIFS UNIQUE FILTER COUNTA MAX MIN SUM AVERAGE COUNT MEDIAN PRODUCT "
     "INDEX IF".split()),
]


def why_slow(name: str, f: str, shape: str) -> str:
    shape = "list" if shape == "spare" else shape
    return next((why for shapes, why, which in KNOWN if shape in shapes.split() and (name in which or f in which)), "")


SHAPES = {"above": "{0}$2:{1}2", "list": "{0}$2:{1}${n}", "spare": "{0}$2:{1}${n}", "below": "{0}2:{1}${n}", "once": "{0}$2:{1}${n}"}


def names_of_functions() -> set[str]:
    out: set[str] = set()
    for p in glob.glob(os.path.join(ROOT, "src", "formula", "*.cpp")):
        with open(p, encoding="utf-8") as f:
            out |= set(re.findall(r'\{"([A-Z][A-Z0-9._]*)",\s*\d+,\s*-?\w+', f.read()))
    return out


def formula(f: str, shape: str, rows: int) -> str:
    if shape == "spare":
        rows += 60
    def put(m):
        a, _, b = m[1].partition(":")
        if a == "T":   # the list with its header
            return SHAPES[shape].format("A", "D", n=rows + 1).replace("A$2", "A$1") if shape != "below" else f"A$1:D${rows + 1}"
        if a.endswith("0"):   # a row at most as wide as a sheet, a text at most as long as a cell's
            return f"{a[0]}2:{a[0]}$2000" if shape == "below" else f"{a[0]}$2:{a[0]}2" if shape == "above" else f"{a[0]}$2:{a[0]}$2000"
        return SHAPES[shape].format(a, b or a, n=rows + 1)

    return re.sub(r"\{([A-HT]0?(?::[A-H])?)\}", put, f).replace("%N%", str(rows + 1))


def work() -> int:
    """One YCGrid on four cores: a line in names the first core or a formula, a line out what it took."""
    import random

    first = json.loads(sys.stdin.readline())
    sys.path.insert(0, os.path.join(os.path.dirname(first["exe"]), "python"))
    import yc
    from yc import excel as X

    p = yc.launch(hidden=True, exe=first["exe"], lang="en")
    try:
        k = ctypes.WinDLL("kernel32", use_last_error=True)
        k.SetProcessAffinityMask.argtypes = [ctypes.c_void_p, ctypes.c_size_t]
        k.SetProcessAffinityMask(int(p._handle), 0xF << first["core"])
        yc.connect(target=p.pid)
        sheets = {}
        for rows in (SMALL, LARGE):
            r = random.Random(7)
            ws = X.Worksheets.Add()
            ws.Range("A1:H1").Value = [["Symbol", "Side", "Qty", "Price", "Time", "Factor", "Other", "Name"]]
            ws.Range(f"A2:H{rows + 1}").Formula = [[r.choice(CODES), r.choice(["Buy", "Sell"]), r.randint(1, 900), round(r.uniform(300, 500), 2), 46000 + i / 390,
                                                  1 + r.randint(-100, 100) / 10000, round(r.uniform(300, 500), 2), f"N{(i * 7919) % rows}"] for i in range(rows)]
            ws.Range("J1:J2").Value = [["Symbol"], ["S3"]]
            sheets[rows] = ws
        for kind in KINDS if first.get("values") else ():
            r = random.Random(first["seed"])
            ws = sheets[kind] = X.Worksheets.Add()
            rows = [["Symbol", "Side", "Qty", "Price", "Time", "Factor", "Other", "Name"]]
            for i in range(MIXED):
                row = [r.choice(CODES + ["'50"]) if kind == "codes" else f"S{r.randrange(5)}", r.choice(["Buy", "Sell"]), r.randint(-90, 900), round(r.uniform(300, 500), 2), 46000 + i / 390, 1 + r.randint(-100, 100) / 10000,
                       round(r.uniform(300, 500), 1), f"N{(i * 79) % MIXED}"]
                if (kind == "mixed" and i % 3) or (kind == "late" and i > MIXED * 0.6):
                    for c in range(8):
                        if r.random() < 0.02:
                            row[c] = r.choice([None, None, "n/a", "", True, "'5", 7, "zz top", '=DECIMAL("1.25")', "=1/0" if i > MIXED // 2 else '=""', "s1", "=0.1*3"])
                rows.append(row)
            ws.Range(f"A1:H{MIXED + 1}").Formula = rows
            ws.Range("J1:J2").Value = [["Symbol"], ["S3"]]
        print(json.dumps({"pid": p.pid}), flush=True)
        for line in sys.stdin:
            f, shape, rows = json.loads(line)
            if rows in KINDS:
                ws = sheets[rows]
                ws.Range(f"L2:L{MIXED + 1}").Formula2 = formula(f, shape, MIXED)
                print(json.dumps({"values": [x[0] if isinstance(x[0], (int, float, str, type(None))) else str(x[0]) for x in ws.Range(f"L2:L{MIXED + 1}").Value2]}), flush=True)
                ws.Range("L:Z").ClearContents()
                continue
            ws = sheets[rows]
            cells = "L2" if shape == "once" else f"L2:L{rows + 1}"
            text = formula(f, shape, rows)
            t = time.time()
            try:
                ws.Range(cells).Formula2 = text
                got = ws.Range("L2" if shape == "once" else f"L{rows + 1 if shape == 'above' else rows // 2}").Value2
                took = time.time() - t
            except Exception as e:  # noqa: BLE001
                got, took = f"{type(e).__name__}: {e}"[:80], time.time() - t
            print(json.dumps({"took": took, "value": str(got)[:40]}), flush=True)
            ws.Range("L:Z").ClearContents()
    finally:
        p.terminate()
    return 0


class Worker:
    def __init__(self, exe: str, core: int, values: bool = False, seed: int = 0):
        self.exe, self.core, self.values, self.seed, self.p = exe, core, values, seed, None

    def start(self):
        self.p = subprocess.Popen([sys.executable, "-E", "-s", os.path.abspath(__file__), "--work"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True, encoding="utf-8",
                                  env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        self.lines: queue.Queue = queue.Queue()
        threading.Thread(target=lambda p=self.p, q=self.lines: [q.put(x) for x in p.stdout] + [q.put(None)], daemon=True).start()
        self.ask({"exe": self.exe, "core": self.core, "values": self.values, "seed": self.seed}, 90)

    def ask(self, what, limit: float):
        """The answer, or None past the limit: the program is stopped, a fresh one takes the next formula."""
        self.p.stdin.write(json.dumps(what) + "\n")
        self.p.stdin.flush()
        try:
            line = self.lines.get(timeout=limit)
        except queue.Empty:
            line = None
        if line is None:
            self.stop()
            return None
        got = json.loads(line)
        self.pid = got.get("pid", getattr(self, "pid", 0))
        return got

    def stop(self):
        if self.p is None:
            return
        subprocess.run(["taskkill", "/T", "/F", "/PID", str(self.p.pid)], capture_output=True)   # (and the YCGrid it started)
        self.p = None

    def time(self, f: str, shape: str, rows: int):
        if self.p is None:
            self.start()
        got = self.ask([f, shape, rows], LIMIT)
        return (LIMIT, "stopped") if got is None else (got["took"], got["value"])

    def measure(self, f: str, shape: str):
        """(seconds for SMALL rows, for LARGE rows, the last value, whether it grows with the square of the rows)"""
        for again in range(2):
            few, _ = self.time(f, shape, SMALL)
            many, value = self.time(f, shape, LARGE) if few < LIMIT / 10 else (LIMIT, "not tried")
            slow = many > 2 or many > 0.2 and many > 7 * few
            if not slow or many > 1:   # (a second look: something else may have used the cores)
                break
        return few, many, value, slow


def same(a, b) -> bool:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool):
        return a == b or abs(a - b) <= 1e-12 * max(abs(a), abs(b))
    return a == b


def compare(jobs: list[tuple[str, str]], exe: str, older: str, seed: int) -> int:
    todo: queue.Queue = queue.Queue()
    for j in jobs:
        todo.put(j)
    bad, lock, t0, count = [], threading.Lock(), time.time(), [0]

    def run(core: int):
        two = [Worker(exe, core, True, seed), Worker(older, core, True, seed)]
        try:
            while True:
                try:
                    f, shape = todo.get_nowait()
                except queue.Empty:
                    return
                for kind in KINDS:
                    got = []
                    for w in two:
                        if w.p is None:
                            w.start()
                        a = w.ask([f, shape, kind], 60)
                        got.append(a and a["values"])
                    at = None if got[0] and got[1] else 0
                    if at is None:
                        at = next((i for i, (x, y) in enumerate(zip(*got)) if not same(x, y)), None)
                    with lock:
                        count[0] += 1
                        if at is not None:
                            bad.append((f, shape, kind, at + 2, *(g and g[at] for g in got)))
        finally:
            for w in two:
                w.stop()

    ts = [threading.Thread(target=run, args=(4 * i,)) for i in range(max(1, (os.cpu_count() or 4) // 4))]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    for f, shape, kind, row, new, old in sorted(bad):
        print(f"DIFFERENT {shape} {kind} row {row}: {f} is {new!r}, was {old!r}")
    print(f"formula_growth: {count[0]} lists of answers in {time.time() - t0:.0f} s, {len(bad)} different")
    return 1 if bad or count[0] != len(KINDS) * len(jobs) else 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--only", default="", help="function names, comma separated")
    ap.add_argument("--shape", default="", help="above, list, spare, below or once")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    ap.add_argument("--against", default="", help="an older ycgrid.exe whose answers these must be")
    ap.add_argument("--seed", type=int, default=1, help="of the lists --against compares")
    ap.add_argument("--all", action="store_true", help="print the quick ones too")
    ap.add_argument("--work", action="store_true", help=argparse.SUPPRESS)
    a = ap.parse_args()
    if a.work:
        return work()
    have, listed = names_of_functions(), set(FORMULAS) | VALUES
    if have != listed:
        print(f"formula_growth: say in FORMULAS how these read a list, or put them in VALUES: {sorted(have - listed)}; not functions: {sorted(listed - have)}")
        return 1
    only = [x for x in a.only.split(",") if x]
    jobs: queue.Queue = queue.Queue()
    for name in FORMULAS:
        if only and name not in only:
            continue
        for f in FORMULAS[name]:
            for shape in SHAPES:
                if not a.shape or a.shape == shape:
                    jobs.put((name, f, shape))
    if a.against:
        return compare([(f, s) for _, f, s in list(jobs.queue) if s != "once"], os.path.abspath(a.exe), os.path.abspath(a.against), a.seed)
    count, t0, out, lock = jobs.qsize(), time.time(), [], threading.Lock()

    def run(core: int):
        w = Worker(os.path.abspath(a.exe), core)
        try:
            while True:
                try:
                    name, f, shape = jobs.get_nowait()
                except queue.Empty:
                    return
                got = w.measure(f, shape)
                with lock:
                    out.append((name, f, shape, *got))
        finally:
            w.stop()

    ts = [threading.Thread(target=run, args=(4 * i,)) for i in range(max(1, (os.cpu_count() or 4) // 4))]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    bad = 0
    for name, f, shape, few, many, value, slow in sorted(out, key=lambda x: -x[4]):
        if not slow and not a.all:
            continue
        why = why_slow(name, f, shape)
        bad += slow and not why
        print(f"{'known' if slow and why else 'SLOW ' if slow else 'ok   '} {shape:6} {few:6.2f} s {many:6.2f} s  {f}   {value}{'   ' + why if slow and why else ''}")
    print(f"formula_growth: {count} formulas of {len(only) or len(FORMULAS)} functions in {time.time() - t0:.0f} s, {bad} slow")
    return 1 if bad or len(out) != count else 0


if __name__ == "__main__":
    sys.exit(main())
