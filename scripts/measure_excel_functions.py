# SPDX-License-Identifier: Apache-2.0
r"""Every function's value for ordinary arguments, against Excel itself.

    <YCGrid>\runtime\python\python.exe -E -s scripts\measure_excel_functions.py            compare YCGrid with the measured values
    ... scripts\measure_excel_functions.py --measure    ask Excel again (a hidden one of the script's own) and keep its values
    ... scripts\measure_excel_functions.py --write      write tests/unit/excel_function_values.inc from the comparison
    ... scripts\measure_excel_functions.py --check      nothing started: every function has a measured case or a reason

A function nobody measured can be wrong for years while its tests pass: their expected values were written from a help
page or from the code itself. CASES holds a few everyday calls of every function that excel_measured_formulas.inc
leaves out or has under four cases of (the statistics and finance a researcher uses, dates, the database functions).
They read a small grid (GRID) or constants. Excel's values are kept in tests/data/excel_function_values.json; the cases
where YCGrid agrees are replayed by the unit tests (tests/unit/excel_function_values.inc), so a function that was right
stays right. A function of the program with no measured case anywhere fails --check unless WITHOUT says why it can't
have one: a new function gets its cases here.

The Excel is started hidden by the script (New-Object -ComObject never attaches to one the person runs), and quit and
killed by its own process id at the end.
"""
from __future__ import annotations

import argparse
import glob
import json
import math
import os
import re
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MEASURED = os.path.join(ROOT, "tests", "data", "excel_function_values.json")
INC = os.path.join(ROOT, "tests", "unit", "excel_function_values.inc")
OTHER_INC = os.path.join(ROOT, "tests", "unit", "excel_measured_formulas.inc")

# the cells the cases read: a list of trades (A1:D11), criteria for the database functions (F1:G2, F4:G5), two series
# that go together (H, I), returns (J), a year of months (K) with its timeline (L), a formula (M1)
GRID: dict[str, object] = {
    "A1": "Symbol", "B1": "Side", "C1": "Qty", "D1": "Price",
    "F1": "Symbol", "G1": "Qty", "F2": "S1", "G2": ">80", "F4": "Symbol", "G4": "Qty", "F5": "S3", "G5": 500,
    "M1": "=1+1",
}
for _i, _row in enumerate([("S1", "Buy", 100, 320.5), ("S2", "Sell", 250, 410.25), ("S1", "Sell", 50, 322), ("S3", "Buy", 300, 150.75), ("S2", "Buy", 120, 408.5),
                           ("S1", "Buy", 80, 325.25), ("S3", "Sell", 60, 152), ("S2", "Sell", 90, 412), ("S1", "Sell", 40, 318.75), ("S3", "Buy", 500, 149.5)]):
    for _c, _v in zip("ABCD", _row):
        GRID[f"{_c}{_i + 2}"] = _v
for _i, (_x, _y, _r) in enumerate(zip([2, 4, 4, 5, 7, 9, 10, 12, 15, 18], [1.5, 3.9, 4.1, 5.5, 6.8, 9.4, 9.9, 12.7, 14.6, 18.2],
                                      [0.012, -0.008, 0.021, -0.015, 0.004, 0.017, -0.022, 0.009, 0.013, -0.005])):
    GRID[f"H{_i + 2}"], GRID[f"I{_i + 2}"], GRID[f"J{_i + 2}"] = _x, _y, _r
for _i, _v in enumerate([112, 118, 132, 129, 121, 135, 148, 148, 136, 119, 104, 118]):
    GRID[f"K{_i + 2}"], GRID[f"L{_i + 2}"] = _v, _i + 1

RANGES = {"X": "$H$2:$H$11", "Y": "$I$2:$I$11", "R": "$J$2:$J$11", "S": "$K$2:$K$13", "T": "$L$2:$L$13", "DB": "$A$1:$D$11", "C1": "$F$1:$F$2",
          "C2": "$G$1:$G$2", "C3": "$F$1:$G$2", "C4": "$F$4:$G$5", "Q": "$C$2:$C$11", "P": "$D$2:$D$11", "SYM": "$A$2:$A$11", "SIDE": "$B$2:$B$11"}

CASES: dict[str, list[str]] = {
    # --- correlation and regression
    "CORREL": ["CORREL({X},{Y})", "CORREL({R},{X})", "CORREL({3,2,4,5,6},{9,7,12,15,17})"],
    "PEARSON": ["PEARSON({X},{Y})", "PEARSON({R},{Y})"],
    "COVAR": ["COVAR({X},{Y})", "COVAR({R},{X})"],
    "COVARIANCE.P": ["COVARIANCE.P({X},{Y})", "COVARIANCE.P({R},{Y})"],
    "COVARIANCE.S": ["COVARIANCE.S({X},{Y})", "COVARIANCE.S({2,4,8},{5,11,12})"],
    "SLOPE": ["SLOPE({Y},{X})", "SLOPE({R},{X})"],
    "INTERCEPT": ["INTERCEPT({Y},{X})", "INTERCEPT({R},{X})"],
    "RSQ": ["RSQ({Y},{X})", "RSQ({R},{X})"],
    "STEYX": ["STEYX({Y},{X})", "STEYX({R},{X})"],
    "FORECAST": ["FORECAST(20,{Y},{X})", "FORECAST(0,{Y},{X})"],
    "FORECAST.LINEAR": ["FORECAST.LINEAR(20,{Y},{X})", "FORECAST.LINEAR(7.5,{R},{X})"],
    "FREQUENCY": ["SUM(FREQUENCY({X},{5,10,15})*{1;10;100;1000})", "INDEX(FREQUENCY({X},{5,10,15}),2)", "SUM(FREQUENCY({Y},{4;8}))"],
    "TREND": ["SUM(TREND({Y},{X},{20;21}))", "INDEX(TREND({Y},{X}),3)", "SUM(TREND({Y},{X},{20;21},FALSE))"],
    "GROWTH": ["SUM(GROWTH({Y},{X},{20;21}))", "INDEX(GROWTH({Y},{X}),3)"],
    "LINEST": ["INDEX(LINEST({Y},{X}),1,2)", "INDEX(LINEST({Y},{X},TRUE,TRUE),3,1)", "INDEX(LINEST({Y},{X},TRUE,TRUE),2,1)", "INDEX(LINEST({Y},{X},FALSE),1,1)"],
    "LOGEST": ["INDEX(LOGEST({Y},{X}),1,1)", "INDEX(LOGEST({Y},{X}),1,2)", "INDEX(LOGEST({Y},{X},TRUE,TRUE),3,1)"],
    # --- statistics of a list
    "PERCENTILE.EXC": ["PERCENTILE.EXC({X},0.25)", "PERCENTILE.EXC({X},0.9)", "PERCENTILE.EXC({Y},0.5)"],
    "PERCENTILE.INC": ["PERCENTILE.INC({X},0.25)", "PERCENTILE.INC({Y},0.9)", "PERCENTILE.INC({R},0.05)"],
    "QUARTILE": ["QUARTILE({Y},1)", "QUARTILE({R},3)"],
    "QUARTILE.EXC": ["QUARTILE.EXC({X},1)", "QUARTILE.EXC({Y},3)"],
    "QUARTILE.INC": ["QUARTILE.INC({X},1)", "QUARTILE.INC({Y},3)", "QUARTILE.INC({R},2)"],
    "PERCENTRANK.EXC": ["PERCENTRANK.EXC({X},7)", "PERCENTRANK.EXC({X},8)", "PERCENTRANK.EXC({Y},6,5)"],
    "PERCENTRANK.INC": ["PERCENTRANK.INC({X},7)", "PERCENTRANK.INC({X},8)", "PERCENTRANK.INC({Y},6,5)"],
    "SKEW": ["SKEW({X})", "SKEW({R})"], "SKEW.P": ["SKEW.P({X})", "SKEW.P({R})"], "KURT": ["KURT({X})", "KURT({R})"],
    "VAR.S": ["VAR.S({X})", "VAR.S({R})", "VAR.S(1,2,4,8)"], "VAR.P": ["VAR.P({X})", "VAR.P({R})"], "VARP": ["VARP({X})", "VARP({R})"],
    "VARPA": ["VARPA({X})", "VARPA(1,TRUE,\"3\")"], "STDEV.S": ["STDEV.S({X})", "STDEV.S({R})"], "STDEV.P": ["STDEV.P({X})", "STDEV.P({R})"],
    "STDEVP": ["STDEVP({X})", "STDEVP({R})"], "STDEVPA": ["STDEVPA({X})", "STDEVPA(1,TRUE,\"3\")"],
    "DEVSQ": ["DEVSQ({X})", "DEVSQ({R})"], "AVEDEV": ["AVEDEV({X})", "AVEDEV({R})"], "HARMEAN": ["HARMEAN({X})", "HARMEAN({Y})"],
    "MODE.SNGL": ["MODE.SNGL({X})", "MODE.SNGL(3,3,5,5,1)"], "RANK.AVG": ["RANK.AVG(4,{X})", "RANK.AVG(4,{X},1)", "RANK.AVG(9.4,{Y})"],
    "RANK.EQ": ["RANK.EQ(4,{X})", "RANK.EQ(12,{X},1)"], "PROB": ["PROB({1,2,3,4},{0.1,0.2,0.3,0.4},2,3)", "PROB({1,2,3,4},{0.1,0.2,0.3,0.4},4)"],
    "ZTEST": ["ZTEST({X},8)", "ZTEST({X},8,5)"], "Z.TEST": ["Z.TEST({X},8)", "Z.TEST({Y},10,4)"],
    "CONFIDENCE": ["CONFIDENCE(0.05,2.5,50)"], "CONFIDENCE.NORM": ["CONFIDENCE.NORM(0.05,2.5,50)", "CONFIDENCE.NORM(0.01,1,9)"],
    "CONFIDENCE.T": ["CONFIDENCE.T(0.05,1.2,25)", "CONFIDENCE.T(0.1,3.5,8)"],
    "MINIFS": ["MINIFS({P},{SYM},\"S1\")", "MINIFS({Q},{SIDE},\"Buy\",{P},\">200\")", "MINIFS({P},{Q},\">1000\")"],
    "MAXIFS": ["MAXIFS({P},{SYM},\"S1\")", "MAXIFS({Q},{SIDE},\"Sell\",{P},\"<400\")", "MAXIFS({P},{Q},\">1000\")"],
    "AVERAGEIF": ["AVERAGEIF({SYM},\"S2\",{P})", "AVERAGEIF({Q},\">100\")", "AVERAGEIF({SYM},\"S9\",{P})"],
    "AVERAGEIFS": ["AVERAGEIFS({P},{SYM},\"S1\",{SIDE},\"Buy\")", "AVERAGEIFS({Q},{P},\">=300\",{P},\"<400\")"],
    "COUNTIFS": ["COUNTIFS({SYM},\"S1\",{SIDE},\"Sell\")", "COUNTIFS({Q},\">=100\",{P},\"<400\")", "COUNTIFS({SYM},\"s?\",{Q},\"<>50\")"],
    "SUMIFS": ["SUMIFS({Q},{SYM},\"S1\",{SIDE},\"Buy\")", "SUMIFS({Q},{P},\">=300\",{P},\"<400\")", "SUMIFS({P},{SYM},\"<>S1\")"],
    "SUMX2MY2": ["SUMX2MY2({X},{Y})"], "SUMX2PY2": ["SUMX2PY2({X},{Y})"], "SUMXMY2": ["SUMXMY2({X},{Y})"],
    # --- distributions
    "BINOM.INV": ["BINOM.INV(10,0.5,0.3)", "BINOM.INV(100,0.2,0.95)", "BINOM.INV(6,0.75,0.5)"], "CRITBINOM": ["CRITBINOM(10,0.5,0.3)", "CRITBINOM(50,0.3,0.9)"],
    "BINOMDIST": ["BINOMDIST(6,10,0.5,FALSE)", "BINOMDIST(6,10,0.5,TRUE)"], "BINOM.DIST": ["BINOM.DIST(3,20,0.1,FALSE)", "BINOM.DIST(3,20,0.1,TRUE)"],
    "BINOM.DIST.RANGE": ["BINOM.DIST.RANGE(60,0.75,48)", "BINOM.DIST.RANGE(60,0.75,45,50)"],
    "CHIDIST": ["CHIDIST(3.5,4)", "CHIDIST(18.307,10)", "CHIDIST(0.5,1)"], "CHIINV": ["CHIINV(0.05,10)", "CHIINV(0.5,3)", "CHIINV(0.001,25)"],
    "CHISQ.DIST": ["CHISQ.DIST(3.5,4,TRUE)", "CHISQ.DIST(3.5,4,FALSE)", "CHISQ.DIST(0.5,1,FALSE)"], "CHISQ.DIST.RT": ["CHISQ.DIST.RT(3.5,4)", "CHISQ.DIST.RT(30,12)"],
    "CHISQ.INV": ["CHISQ.INV(0.95,10)", "CHISQ.INV(0.1,2)", "CHISQ.INV(0.999,40)"], "CHISQ.INV.RT": ["CHISQ.INV.RT(0.05,10)", "CHISQ.INV.RT(0.9,7)"],
    "CHISQ.TEST": ["CHISQ.TEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})"], "CHITEST": ["CHITEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})"],
    "EXPONDIST": ["EXPONDIST(0.2,10,TRUE)", "EXPONDIST(0.2,10,FALSE)"], "EXPON.DIST": ["EXPON.DIST(0.2,10,TRUE)", "EXPON.DIST(3,0.5,FALSE)"],
    "F.DIST": ["F.DIST(2.5,4,10,TRUE)", "F.DIST(2.5,4,10,FALSE)"], "F.DIST.RT": ["F.DIST.RT(2.5,4,10)", "F.DIST.RT(0.8,12,7)"], "FDIST": ["FDIST(2.5,4,10)", "FDIST(15.2,6,4)"],
    "F.INV": ["F.INV(0.95,4,10)", "F.INV(0.1,3,30)"], "F.INV.RT": ["F.INV.RT(0.05,4,10)", "F.INV.RT(0.5,8,8)"], "FINV": ["FINV(0.05,4,10)", "FINV(0.01,6,4)"],
    "F.TEST": ["F.TEST({X},{Y})", "F.TEST({6,7,9,15,21},{20,28,31,38,40})"], "FTEST": ["FTEST({X},{Y})"],
    "FISHER": ["FISHER(0.75)", "FISHER(-0.3)"], "FISHERINV": ["FISHERINV(0.972955)", "FISHERINV(-1.5)"],
    "GAMMA": ["GAMMA(4.5)", "GAMMA(-3.75)", "GAMMA(0.5)"], "GAMMALN": ["GAMMALN(4.5)", "GAMMALN(0.1)"], "GAMMALN.PRECISE": ["GAMMALN.PRECISE(4.5)", "GAMMALN.PRECISE(0.1)", "GAMMALN.PRECISE(120)"],
    "GAMMA.DIST": ["GAMMA.DIST(10,9,2,TRUE)", "GAMMA.DIST(10,9,2,FALSE)"], "GAMMADIST": ["GAMMADIST(10,9,2,TRUE)", "GAMMADIST(10,9,2,FALSE)"],
    "GAMMA.INV": ["GAMMA.INV(0.5,3,2)", "GAMMA.INV(0.95,9,0.5)", "GAMMA.INV(0.01,0.5,1)"], "GAMMAINV": ["GAMMAINV(0.5,3,2)", "GAMMAINV(0.068094,9,2)"],
    "GAUSS": ["GAUSS(1.5)", "GAUSS(-0.7)"], "PHI": ["PHI(0.75)", "PHI(-2)"],
    "HYPGEOMDIST": ["HYPGEOMDIST(2,10,8,30)", "HYPGEOMDIST(0,5,3,20)"], "HYPGEOM.DIST": ["HYPGEOM.DIST(1,4,8,20,TRUE)", "HYPGEOM.DIST(1,4,8,20,FALSE)"],
    "LOGINV": ["LOGINV(0.039,3.5,1.2)", "LOGINV(0.9,0,1)"], "LOGNORM.INV": ["LOGNORM.INV(0.039,3.5,1.2)", "LOGNORM.INV(0.9,0,1)"],
    "LOGNORMDIST": ["LOGNORMDIST(4,3.5,1.2)", "LOGNORMDIST(40,3.5,1.2)"],
    "NEGBINOMDIST": ["NEGBINOMDIST(10,5,0.25)", "NEGBINOMDIST(3,2,0.6)"], "NEGBINOM.DIST": ["NEGBINOM.DIST(10,5,0.25,TRUE)", "NEGBINOM.DIST(10,5,0.25,FALSE)"],
    "NORMINV": ["NORMINV(0.908789,40,1.5)", "NORMINV(0.01,100,15)"], "NORM.INV": ["NORM.INV(0.908789,40,1.5)", "NORM.INV(0.001,0,1)", "NORM.INV(0.999999,0,1)"],
    "NORMSINV": ["NORMSINV(0.9088)", "NORMSINV(0.000001)"], "NORMDIST": ["NORMDIST(42,40,1.5,TRUE)", "NORMDIST(42,40,1.5,FALSE)"], "NORMSDIST": ["NORMSDIST(1.333333)", "NORMSDIST(-6)"],
    "POISSON": ["POISSON(2,5,TRUE)", "POISSON(2,5,FALSE)"], "POISSON.DIST": ["POISSON.DIST(20,12.5,TRUE)", "POISSON.DIST(20,12.5,FALSE)"],
    "T.DIST": ["T.DIST(1.5,8,TRUE)", "T.DIST(1.5,8,FALSE)", "T.DIST(-3,2,TRUE)"], "T.DIST.2T": ["T.DIST.2T(1.96,60)", "T.DIST.2T(0.3,4)"],
    "T.DIST.RT": ["T.DIST.RT(1.96,60)", "T.DIST.RT(-0.5,5)"], "TDIST": ["TDIST(1.96,60,2)", "TDIST(1.96,60,1)"],
    "T.INV": ["T.INV(0.75,2)", "T.INV(0.05,30)", "T.INV(0.999,4)"], "T.INV.2T": ["T.INV.2T(0.05,10)", "T.INV.2T(0.5,3)"], "TINV": ["TINV(0.05,10)", "TINV(0.2,60)"],
    "T.TEST": ["T.TEST({X},{Y},2,1)", "T.TEST({X},{Y},2,2)", "T.TEST({X},{Y},1,3)", "T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)"], "TTEST": ["TTEST({X},{Y},2,3)", "TTEST({X},{Y},1,1)"],
    "WEIBULL": ["WEIBULL(105,20,100,TRUE)", "WEIBULL(105,20,100,FALSE)"], "WEIBULL.DIST": ["WEIBULL.DIST(105,20,100,TRUE)", "WEIBULL.DIST(1.5,2,3,FALSE)"],
    "BETA.DIST": ["BETA.DIST(2,8,10,TRUE,1,3)", "BETA.DIST(2,8,10,FALSE,1,3)", "BETA.DIST(0.3,2,5,TRUE)"], "BETA.INV": ["BETA.INV(0.685470581,8,10,1,3)", "BETA.INV(0.05,2,5)"],
    "BETAINV": ["BETAINV(0.685470581,8,10,1,3)", "BETAINV(0.9,3,3)"],
    "ERFC": ["ERFC(1)", "ERFC(-0.5)", "ERFC(4)"], "ERF.PRECISE": ["ERF.PRECISE(1.2)", "ERF.PRECISE(-0.1)"], "ERFC.PRECISE": ["ERFC.PRECISE(0.3)", "ERFC.PRECISE(5)"],
    # --- finance
    "PPMT": ["PPMT(0.1/12,1,2*12,2000)", "PPMT(0.08,10,10,200000)", "PPMT(0.05/12,13,360,300000,0,1)"],
    "IPMT": ["IPMT(0.1/12,1,3*12,8000)", "IPMT(0.1,3,3,8000)", "IPMT(0.05/12,13,360,300000,0,1)"],
    "ISPMT": ["ISPMT(0.1/12,1,36,8000000)", "ISPMT(0.1,1,3,8000000)"],
    "CUMPRINC": ["CUMPRINC(0.09/12,360,125000,13,24,0)", "CUMPRINC(0.09/12,360,125000,1,1,0)", "CUMPRINC(0.09/12,360,125000,13,24,1)"],
    "PV": ["PV(0.08/12,12*20,500,,0)", "PV(0.05,10,-1000,5000,1)", "PV(0,12,-100)"],
    "MIRR": ["MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)", "MIRR({-120000,39000,30000,21000},0.1,0.14)"],
    "IRR": ["IRR({-70000,12000,15000,18000,21000,26000})", "IRR({-70000,12000,15000},-0.1)", "IRR({-1000,300,400,500,200})"],
    "RRI": ["RRI(96,10000,11000)", "RRI(5,100,50)"], "PDURATION": ["PDURATION(0.025,2000,2200)", "PDURATION(0.1,1,2)"],
    "SLN": ["SLN(30000,7500,10)"], "SYD": ["SYD(30000,7500,10,1)", "SYD(30000,7500,10,10)"],
    "AMORDEGRC": ["AMORDEGRC(2400,39679,39813,300,1,0.15,1)", "AMORDEGRC(2400,39679,39813,300,0,0.15,1)"],
    "COUPDAYS": ["COUPDAYS(40568,40862,2,1)", "COUPDAYS(40568,40862,4,0)"], "COUPDAYSNC": ["COUPDAYSNC(40568,40862,2,1)", "COUPDAYSNC(40568,40862,4,0)"],
    "COUPNCD": ["COUPNCD(40568,40862,2,1)", "COUPNCD(40568,40862,1,0)"], "COUPPCD": ["COUPPCD(40568,40862,2,1)", "COUPPCD(40568,40862,1,0)"],
    "DURATION": ["DURATION(43282,47665,0.08,0.09,2,1)", "DURATION(43282,47665,0.05,0.05,1,0)"], "MDURATION": ["MDURATION(39448,42370,0.08,0.09,2,1)"],
    "YIELD": ["YIELD(39493,42689,0.0575,95.04287,100,2,0)", "YIELD(39493,39600,0.0575,99.5,100,2,0)"],
    "PRICEDISC": ["PRICEDISC(39494,39508,0.0525,100,2)"], "PRICEMAT": ["PRICEMAT(39493,39551,39397,0.061,0.061,0)"],
    "YIELDDISC": ["YIELDDISC(39494,39508,99.795,100,2)"], "YIELDMAT": ["YIELDMAT(39522,39755,39394,0.0625,100.0123,0)"],
    "ODDFPRICE": ["ODDFPRICE(39763,44256,39736,39873,0.0785,0.0625,100,2,1)"], "ODDFYIELD": ["ODDFYIELD(39763,44256,39736,39873,0.0575,84.5,100,2,0)"],
    "ODDLPRICE": ["ODDLPRICE(39485,39614,39370,0.0375,0.0405,100,2,0)"], "ODDLYIELD": ["ODDLYIELD(39558,39614,39441,0.0375,99.875,100,2,0)"],
    "TBILLEQ": ["TBILLEQ(39538,39600,0.0914)"], "TBILLYIELD": ["TBILLYIELD(39538,39600,98.45)"],
    "INTRATE": ["INTRATE(39493,39583,1000000,1014420,2)"], "RECEIVED": ["RECEIVED(39493,39583,1000000,0.0575,2)"],
    "DOLLARFR": ["DOLLARFR(1.125,16)", "DOLLARFR(1.125,32)"],
    # --- dates and times
    "DATEVALUE": ["DATEVALUE(\"2026/12/25\")", "DATEVALUE(\"2024-02-29\")", "DATEVALUE(\"2026/12/25 13:45\")"],
    "TIMEVALUE": ["TIMEVALUE(\"13:45:30\")", "TIMEVALUE(\"2:24 AM\")", "TIMEVALUE(\"2026/12/25 6:35\")"],
    "DAY": ["DAY(46381)", "DAY(45351.9)", "DAY(60)", "DAY(61)"], "MONTH": ["MONTH(46381)", "MONTH(60)", "MONTH(0)"], "YEAR": ["YEAR(46381)", "YEAR(0)", "YEAR(2958465)"],
    "HOUR": ["HOUR(0.75)", "HOUR(46381.999999)", "HOUR(\"13:45\")"], "MINUTE": ["MINUTE(0.78125)", "MINUTE(46381.5007)"],
    "SECOND": ["SECOND(0.78125+17/86400)", "SECOND(0.999994)", "SECOND(0.9999943)"],
    "DAYS": ["DAYS(46381,45351)", "DAYS(\"2026/3/1\",\"2026/2/1\")"], "ISOWEEKNUM": ["ISOWEEKNUM(46381)", "ISOWEEKNUM(45292)", "ISOWEEKNUM(46023)"],
    # --- the database functions
    "DAVERAGE": ["DAVERAGE({DB},\"Price\",{C1})", "DAVERAGE({DB},4,{C3})", "DAVERAGE({DB},\"Qty\",{C2})"],
    "DMIN": ["DMIN({DB},\"Price\",{C1})", "DMIN({DB},3,{C2})"], "DMAX": ["DMAX({DB},\"Qty\",{C1})", "DMAX({DB},4,{C3})"],
    "DPRODUCT": ["DPRODUCT({DB},\"Qty\",{C3})"], "DSTDEV": ["DSTDEV({DB},\"Price\",{C1})"], "DSTDEVP": ["DSTDEVP({DB},\"Price\",{C1})"],
    "DVAR": ["DVAR({DB},\"Price\",{C1})"], "DVARP": ["DVARP({DB},\"Price\",{C1})"], "DSUM": ["DSUM({DB},\"Qty\",{C1})", "DSUM({DB},\"Qty\",{C3})"],
    "DCOUNT": ["DCOUNT({DB},\"Qty\",{C1})", "DCOUNT({DB},,{C2})"], "DCOUNTA": ["DCOUNTA({DB},\"Side\",{C2})"], "DGET": ["DGET({DB},\"Price\",{C4})"],
    # --- text
    "LOWER": ["LOWER(\"Hello WORLD 123\")", "LOWER(\"ÀÉÎ\")"], "UPPER": ["UPPER(\"hello wörld\")", "UPPER(\"abc-12\")"],
    "PROPER": ["PROPER(\"hello wORLD-foo bar's 2nd\")", "PROPER(\"o'brien mcdonald\")"], "TRIM": ["\"[\"&TRIM(\"  a   b  \")&\"]\"", "LEN(TRIM(\" \"))"],
    "CLEAN": ["LEN(CLEAN(CHAR(9)&\"a\"&CHAR(10)&\"b\"&CHAR(31)))"], "ENCODEURL": ["ENCODEURL(\"a b&c=d/é?\")", "ENCODEURL(\"https://x.com/q?a=1 2\")"],
    "UNICODE": ["UNICODE(\"A\")", "UNICODE(\"臺\")"], "FILTERXML": ["FILTERXML(\"<a><b>1</b><b>2</b></a>\",\"//b[2]\")"],
    "HYPERLINK": ["HYPERLINK(\"http://example.com\",\"go\")"],
    "REGEXTEST": ["REGEXTEST(\"abc123\",\"[0-9]+\")", "REGEXTEST(\"abc\",\"^b\")"], "REGEXEXTRACT": ["REGEXEXTRACT(\"abc123def\",\"[0-9]+\")"],
    "REGEXREPLACE": ["REGEXREPLACE(\"abc123\",\"[0-9]\",\"#\")"],
    # --- matrices and arrays
    "MDETERM": ["MDETERM({1,2;3,4})", "MDETERM({2,-1,0;-1,2,-1;0,-1,2})", "MDETERM({1,2;2,4})"],
    "MINVERSE": ["SUM(MINVERSE({4,7;2,6})*{1,10;100,1000})", "INDEX(MINVERSE({2,-1,0;-1,2,-1;0,-1,2}),2,3)"],
    "MUNIT": ["SUM(MUNIT(3)*{1,2,3;4,5,6;7,8,9})"], "MMULT": ["SUM(MMULT({1,2;3,4},{5,6;7,8})*{1,10;100,1000})", "INDEX(MMULT({1,2,3},{4;5;6}),1,1)"],
    "WRAPCOLS": ["SUM(WRAPCOLS({1,2,3,4,5},2,0)*{1,10,100;1000,10000,100000})"], "WRAPROWS": ["SUM(WRAPROWS({1,2,3,4,5},2,0)*{1,10;100,1000;10000,100000})"],
    "TOROW": ["TEXTJOIN(\",\",TRUE,TOROW({1,2;3,4}))", "TEXTJOIN(\",\",TRUE,TOROW({1,2;3,4},0,TRUE))"],
    "HSTACK": ["TEXTJOIN(\",\",TRUE,HSTACK({1;2},{3;4}))"], "SORTBY": ["TEXTJOIN(\",\",TRUE,SORTBY({\"a\",\"b\",\"c\"},{3,1,2}))"],
    "GROUPBY": ["TEXTJOIN(\";\",TRUE,GROUPBY({SYM},{Q},SUM))"], "PIVOTBY": ["TEXTJOIN(\";\",TRUE,PIVOTBY({SYM},{SIDE},{Q},SUM))"],
    "PERCENTOF": ["PERCENTOF({1,2,3},{1,2,3,4,5,6})"], "TRIMRANGE": ["SUM(TRIMRANGE({X}))"],
    # --- information
    "ISERR": ["ISERR(1/0)", "ISERR(NA())", "ISERR(5)"], "ISNA": ["ISNA(NA())", "ISNA(1/0)"], "ISNONTEXT": ["ISNONTEXT(5)", "ISNONTEXT(\"a\")"],
    "ISLOGICAL": ["ISLOGICAL(TRUE)", "ISLOGICAL(\"TRUE\")"], "ERROR.TYPE": ["ERROR.TYPE(1/0)", "ERROR.TYPE(NA())", "ERROR.TYPE(SQRT(-1))"],
    "ISFORMULA": ["ISFORMULA($M$1)", "ISFORMULA($H$2)"], "FORMULATEXT": ["FORMULATEXT($M$1)"], "FALSE": ["FALSE()"], "TRUE": ["TRUE()"],
    "SHEET": ["SHEET()"],
    # --- engineering
    "IMAGINARY": ["IMAGINARY(\"3+4i\")", "IMAGINARY(\"0-j\")"], "IMREAL": ["IMREAL(\"6-9i\")"], "IMABS": ["IMABS(\"5+12i\")"], "IMARGUMENT": ["IMARGUMENT(\"3+4i\")", "IMARGUMENT(\"-1-i\")"],
    "IMCONJUGATE": ["IMCONJUGATE(\"3+4i\")"], "IMCOS": ["IMCOS(\"1+i\")"], "IMCOSH": ["IMCOSH(\"4+3i\")"], "IMCOT": ["IMCOT(\"4+3i\")"], "IMCSC": ["IMCSC(\"4+3i\")"],
    "IMCSCH": ["IMCSCH(\"4+3i\")"], "IMEXP": ["IMEXP(\"1+i\")"], "IMLN": ["IMLN(\"3+4i\")"], "IMLOG10": ["IMLOG10(\"3+4i\")"], "IMLOG2": ["IMLOG2(\"3+4i\")"],
    "IMSEC": ["IMSEC(\"4+3i\")"], "IMSECH": ["IMSECH(\"4+3i\")"], "IMSIN": ["IMSIN(\"4+3i\")"], "IMSINH": ["IMSINH(\"4+3i\")"], "IMSQRT": ["IMSQRT(\"1+i\")", "IMSQRT(\"3-4i\")"],
    "IMTAN": ["IMTAN(\"4+3i\")"], "IMDIV": ["IMDIV(\"-238+240i\",\"10+24i\")"], "IMPRODUCT": ["IMPRODUCT(\"3+4i\",\"5-3i\")"], "IMPOWER": ["IMPOWER(\"2+3i\",3)"],
    "IMSUB": ["IMSUB(\"13+4i\",\"5+3i\")"],
    "HEX2OCT": ["HEX2OCT(\"F\",3)", "HEX2OCT(\"FFFFFFFF00\")"], "HEX2DEC": ["HEX2DEC(\"A5\")", "HEX2DEC(\"FFFFFFFF5B\")"], "HEX2BIN": ["HEX2BIN(\"F\",8)", "HEX2BIN(\"FFFFFFFFFF\")"],
    "OCT2DEC": ["OCT2DEC(54)", "OCT2DEC(7777777533)"], "OCT2HEX": ["OCT2HEX(100,4)", "OCT2HEX(7777777533)"], "OCT2BIN": ["OCT2BIN(3,3)", "OCT2BIN(7777777000)"],
    "BIN2OCT": ["BIN2OCT(1001,3)", "BIN2OCT(1111111111)"], "BIN2HEX": ["BIN2HEX(11111011,4)", "BIN2HEX(1111111111)"], "DEC2OCT": ["DEC2OCT(58,3)", "DEC2OCT(-100)"],
    "DEC2HEX": ["DEC2HEX(100,4)", "DEC2HEX(-54)"], "BITRSHIFT": ["BITRSHIFT(13,2)", "BITRSHIFT(1,-3)"], "BITLSHIFT": ["BITLSHIFT(4,2)", "BITLSHIFT(1024,-4)"],
    "BITXOR": ["BITXOR(5,3)"], "BITOR": ["BITOR(23,10)"],
    "BESSELI": ["BESSELI(1.5,1)", "BESSELI(4.2,3)"], "BESSELK": ["BESSELK(1.5,1)", "BESSELK(0.1,0)"], "BESSELY": ["BESSELY(2.5,1)", "BESSELY(10,4)"],
    "ATAN": ["ATAN(1)", "ATAN(-1E10)"], "LOG10": ["LOG10(86)", "LOG10(1E-5)"], "DEGREES": ["DEGREES(PI()/3)"], "RADIANS": ["RADIANS(270)"], "SEC": ["SEC(1)", "SEC(-2.5)"],
}

# a function with no measured case, and why it can't have one here
WITHOUT: dict[str, str] = {
    **{n: "its value changes at every calculation" for n in ("NOW", "TODAY", "RAND", "RANDARRAY", "RANDBETWEEN")},
    **{n: "it reads the web" for n in ("WEBSERVICE", "IMAGE", "STOCKHISTORY", "TRANSLATE", "DETECTLANGUAGE")},
    **{n: "[YC] Excel has no such function" for n in ("DATE_TO_EPOCH", "EPOCH_TO_DATE", "DECIMAL.SCALE", "ISDECIMAL", "NOW_NS", "QUOTE", "STREAM", "TS_FROM_PARTS", "TS_PART")},
    **{n: "its value follows the region's settings (docs/excel-parity-backlog.md, Regional settings)" for n in
       ("ASC", "DBCS", "BAHTTEXT", "DATESTRING", "NUMBERSTRING", "PHONETIC", "USDOLLAR", "LENB", "MIDB", "REPLACEB", "LEFTB", "RIGHTB", "FINDB", "SEARCHB", "CODE", "CHAR")},
    **{n: "Excel's optimizer is undocumented (docs/excel-parity-backlog.md, Not planned)" for n in
       ("FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT")},
    "GETPIVOTDATA": "it reads a PivotTable (tests/unit/test_pivot.cpp)",
    "INFO": "it says what the program and the computer are",
    "SHEETS": "the number of sheets a new workbook has is a setting of Excel's",
}

# a function whose value differs from Excel's on purpose: its cases are entered and not compared
KNOWN: dict[str, str] = {
    **{n: "Excel's Bessel functions are right to 8 digits, YCGrid's to 15 (worked out with 50)" for n in ("BESSELI", "BESSELK", "BESSELY")},
}

ERRORS = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!", -2146826252: "#NUM!",
          -2146826265: "#REF!", -2146826273: "#VALUE!", -2146826256: "#SPILL!", -2146826238: "#CALC!", -2146826237: "#BUSY!"}

PS = r"""param([string]$In, [string]$Out)
Add-Type @"
using System; using System.Runtime.InteropServices;
public class W32 { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }
"@
$job = Get-Content -Raw -Encoding UTF8 $In | ConvertFrom-Json
$sw = New-Object IO.StreamWriter($Out, $false, (New-Object Text.UTF8Encoding($false)))
$sw.AutoFlush = $true
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$xl = New-Object -ComObject Excel.Application
$xlpid = [uint32]0
[void][W32]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlpid)
if ($before -contains $xlpid) {
  # an Excel that was already running answered: it is somebody's, and is left as it is
  $sw.WriteLine('{"kind":"refused","value":"an Excel that was already running answered; close it or try again"}')
  exit 3
}
try {
  $xl.DisplayAlerts = $false
  $xl.ScreenUpdating = $false
  $wb = $xl.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1)
  $sw.WriteLine((ConvertTo-Json -Compress -InputObject ([ordered]@{ kind = 'excel'; value = ([string]$xl.Version + ' build ' + [string]$xl.Build) })))
  foreach ($c in $job.grid) {
    if ($c.v -is [string] -and $c.v.StartsWith('=')) { $ws.Range($c.a).Formula2 = [string]$c.v }
    elseif ($c.v -is [string]) { $ws.Range($c.a).Value2 = [string]$c.v }
    else { $ws.Range($c.a).Value2 = [double]$c.v }
  }
  foreach ($f in $job.formulas) {
    $kind = ''; $val = ''
    try {
      [void]$ws.Range('Z1000:AZ1100').Clear()
      $c = $ws.Range('Z1000')
      $c.Formula2 = '=' + [string]$f
      $v = $c.Value2
      if ($v -is [object[,]]) { $v = $v[1, 1] }
      if ($null -eq $v) { $kind = 'empty' }
      elseif ($v -is [int]) { $kind = 'error'; $val = [string]$v }
      elseif ($v -is [double]) { $kind = 'number'; $val = $v.ToString('R', [Globalization.CultureInfo]::InvariantCulture) }
      elseif ($v -is [bool]) { $kind = 'bool'; $val = [string]$v }
      else { $kind = 'string'; $val = [string]$v }
    } catch { $kind = 'refused'; $val = $_.Exception.Message }
    $sw.WriteLine((ConvertTo-Json -Compress -InputObject ([ordered]@{ kind = $kind; value = $val })))
  }
  $wb.Close($false)
} finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Start-Sleep 2
  if ($xlpid -ne 0) { Stop-Process -Id $xlpid -Force -ErrorAction SilentlyContinue }
}
"""


def text_of(f: str) -> str:
    return re.sub(r"\{([A-Z0-9]+)\}", lambda m: RANGES.get(m[1], m[0]), f)


def all_cases() -> list[tuple[str, str]]:
    return [(name, text_of(f)) for name in sorted(CASES) for f in CASES[name]]


def names_of_functions() -> set[str]:
    out: set[str] = set()
    for p in glob.glob(os.path.join(ROOT, "src", "formula", "*.cpp")):
        with open(p, encoding="utf-8") as f:
            out |= set(re.findall(r'\{"([A-Z][A-Z0-9._]*)",\s*\d+,\s*-?\w+', f.read()))
    return out


def measure() -> int:
    tmp = tempfile.mkdtemp(prefix="yc_function_values_")
    script, inp, out = (os.path.join(tmp, n) for n in ("measure.ps1", "in.json", "out.jsonl"))
    formulas = [f for _, f in all_cases()]
    with open(script, "w", encoding="utf-8-sig") as f:
        f.write(PS)
    with open(inp, "w", encoding="utf-8") as f:
        json.dump({"grid": [{"a": a, "v": v} for a, v in GRID.items()], "formulas": formulas}, f, ensure_ascii=False)
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, "-In", inp, "-Out", out], timeout=120 + 2 * len(formulas), check=False)
    got = [json.loads(line) for line in open(out, encoding="utf-8-sig") if line.strip()]
    if len(got) != len(formulas) + 1:
        print(f"Excel answered {len(got) - 1} of {len(formulas)} formulas")
        return 1
    values = {}
    for f, g in zip(formulas, got[1:]):
        values[f] = {"kind": g["kind"], "value": ERRORS.get(int(g["value"]), g["value"]) if g["kind"] == "error" else g["value"]}
    with open(MEASURED, "w", encoding="utf-8", newline="\n") as f:
        json.dump({"excel": got[0]["value"], "values": values}, f, ensure_ascii=False, indent=0, sort_keys=True)
        f.write("\n")
    print(f"{len(values)} formulas measured in Excel {got[0]['value']}: {MEASURED}")
    return 0


COMPLEX = re.compile(r"^([+-]?[0-9.]+(?:E[+-]?[0-9]+)?)?(?:([+-][0-9.]*(?:E[+-]?[0-9]+)?)([ij]))?$")


def parts(text: str):
    """A complex number's two parts, or None: IMSIN's digits end differently from one runtime library to the next."""
    m = COMPLEX.match(text)
    if not m or not (m[1] or m[2]):
        return None
    try:
        return float(m[1] or 0), float(m[2] if m[2] not in ("+", "-", None) else (m[2] or "0") + "1") if m[2] else 0.0
    except ValueError:
        return None


def close(a: float, b: float, tol: float) -> bool:
    return a == b or abs(a - b) <= tol * max(abs(a), abs(b)) or (abs(a) < 1e-300 and abs(b) < 1e-300)


def agrees(excel: dict, got, tol: float = 1e-9) -> bool:
    kind, v = excel["kind"], excel["value"]
    if kind == "number":
        return isinstance(got, (int, float)) and not isinstance(got, bool) and close(float(v), float(got), tol)
    if kind == "bool":
        return isinstance(got, bool) and got == (v == "True")
    if kind == "empty":
        return got in (None, "", 0)
    if kind == "error":
        return str(got) == v
    if isinstance(got, str) and got != v:
        a, b = parts(v), parts(got)
        return bool(a and b and close(a[0], b[0], tol) and close(a[1], b[1], tol))
    return isinstance(got, str) and got == v


def ycgrid_values(exe: str, formulas: list[str]) -> list:
    sys.path.insert(0, os.path.join(os.path.dirname(exe), "python"))
    import yc

    p = yc.launch(hidden=True, exe=exe, lang="en")
    try:
        ws = yc.excel.ActiveSheet
        for a, v in GRID.items():
            if isinstance(v, str) and v.startswith("="):
                ws.Range(a).Formula2 = v
            else:
                ws.Range(a).Value2 = v
        out = []
        for f in formulas:
            ws.Range("Z1000:AZ1100").Clear()
            try:
                ws.Range("Z1000").Formula2 = "=" + f
                v = ws.Range("Z1000").Value2
            except Exception as e:  # noqa: BLE001
                v = f"refused: {type(e).__name__}: {str(e)[:80]}"
            out.append(v if isinstance(v, (int, float, str, bool, type(None))) else str(v))
        return out
    finally:
        p.terminate()


def cxx(text: str) -> str:
    out = []
    for ch in text.encode("utf-8"):
        c = chr(ch)
        out.append("\\\\" if c == "\\" else '\\"' if c == '"' else c if 32 <= ch < 127 else f"\\{ch:03o}")
    return "".join(out)


def check() -> int:
    names = names_of_functions()
    measured = set()
    if os.path.exists(OTHER_INC):
        with open(OTHER_INC, encoding="utf-8") as f:
            for formula in re.findall(r'YC_CASE\(\d+, \d+, "((?:[^"\\]|\\.)*)"', f.read()):
                measured |= set(re.findall(r"([A-Z][A-Z0-9._]*)\(", formula))
    if os.path.exists(INC):
        with open(INC, encoding="utf-8") as f:
            for formula in re.findall(r'YC_VALUE\("((?:[^"\\]|\\.)*)"', f.read()):
                measured |= set(re.findall(r"([A-Z][A-Z0-9._]*)\(", formula))
    # (a function only Excel versions newer than the one measured know has cases that wait for one)
    missing = sorted(n for n in names if n not in measured and n not in WITHOUT and n not in CASES)
    gone = sorted(n for n in list(CASES) + list(WITHOUT) if n not in names)
    for n in missing:
        print(f"no value of {n} was measured in Excel: give it cases in CASES (scripts/measure_excel_functions.py), or its reason in WITHOUT")
    for n in gone:
        print(f"{n} isn't a function of the program any more: take it out of CASES / WITHOUT")
    print(f"function values: {len(names)} functions, {len(names) - len(missing) - len([n for n in names if n in WITHOUT and n not in measured])} with a value measured in Excel, "
          f"{len([n for n in names if n in WITHOUT and n not in measured])} that can't have one, {len(missing)} missing")
    return 1 if missing or gone else 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--measure", action="store_true", help="ask Excel again and keep its values")
    ap.add_argument("--write", action="store_true", help="write tests/unit/excel_function_values.inc")
    ap.add_argument("--check", action="store_true", help="every function has a measured case or a reason; starts nothing")
    ap.add_argument("--exe", default=os.environ.get("YCGRID_EXE") or os.path.join(ROOT, "dist_release", "ycgrid.exe"))
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    if a.check:
        return check()
    if a.measure and measure():
        return 1
    with open(MEASURED, encoding="utf-8") as f:
        data = json.load(f)
    cases = [(n, f) for n, f in all_cases() if f in data["values"]]
    unmeasured = [f for _, f in all_cases() if f not in data["values"]]
    got = ycgrid_values(a.exe, [f for _, f in cases])
    same, unknown, differ, known = [], [], [], []
    for (name, f), g in zip(cases, got):
        e = data["values"][f]
        if e["kind"] == "refused" or (e["kind"] == "error" and e["value"] == "#NAME?"):
            unknown.append((name, f, e, g))
        elif agrees(e, g):
            same.append((name, f, e, g))
        elif name in KNOWN:
            known.append((name, f, e, g))
        else:
            differ.append((name, f, e, g))
    for name, f, e, g in differ:
        print(f"DIFFERENT {name}: ={f}  Excel {e['kind']} {e['value']!r}, YCGrid {g!r}")
    for name, f, e, g in known:
        print(f"different on purpose: ={f}  Excel {e['value']!r}, YCGrid {g!r}  ({KNOWN[name]})")
    for name, f, e, g in unknown:
        print(f"unknown to this Excel: ={f}  (YCGrid {g!r})")
    for f in unmeasured:
        print(f"not measured yet (run --measure): ={f}")
    print(f"function values against Excel {data['excel']}: {len(same)} the same, {len(differ)} different, {len(known)} different on purpose, "
          f"{len(unknown)} unknown to this Excel")
    if a.write:
        lines = ["// generated by scripts/measure_excel_functions.py --write from tests/data/excel_function_values.json (Excel " + data["excel"] + "):",
                 "// the cases where YCGrid gives Excel's value; never edit by hand, measure again.",
                 "// YC_CELL(cell, what is typed): the grid the cases read; YC_VALUE(formula, kind, Excel's value): kind n number,",
                 "// s text, c a complex number's text (its parts compared as numbers), b logical (1 / 0), e error;",
                 "// YC_DIFFERS(formula): entered, not compared (KNOWN in the script says why)"]
        for cell, v in GRID.items():
            typed = v if isinstance(v, str) else repr(v)
            lines.append(f'YC_CELL("{cell}", "{cxx(typed)}")')
        for name, f, e, g in same:
            kind = {"number": "n", "string": "s", "bool": "b", "error": "e", "empty": "s"}[e["kind"]]
            if kind == "s" and e["kind"] == "string" and g != e["value"]:
                kind = "c"   # a complex number whose last digits differ: its parts are compared as numbers
            value = ("1" if e["value"] == "True" else "0") if kind == "b" else e["value"]
            lines.append(f'YC_VALUE("{cxx(f)}", \'{kind}\', "{cxx(value)}")')
        for name, f, e, g in differ + known:
            lines.append(f'YC_DIFFERS("{cxx(f)}")')
        with open(INC, "w", encoding="utf-8", newline="\n") as f:
            f.write("\n".join(lines) + "\n")
        print(f"wrote {INC}")
    return 1 if differ or unmeasured else 0


if __name__ == "__main__":
    sys.exit(main())
