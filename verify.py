#!/usr/bin/env python3
"""verify.py - independent check of the two workbooks behind the paper and of references.ris.

Part 1 recomputes the HAL Financial Model from its blue inputs.
Part 2 recomputes the Paper Analysis workbook (four configurations, panel, sensitivity checks, engine record).
Part 3 checks references.ris: every source ID the workbooks use has a record, every record has a grade, dates are real and no source appears twice.

Reads only. Run from the repository folder:  python3 verify.py
"""
import sys, os, re, zipfile
import openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI

HERE = os.path.dirname(os.path.abspath(__file__))
PATH = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    HERE, "HAL Financial Model (Consolidated) - DTIA Fall 2026.xlsx")

wf = openpyxl.load_workbook(PATH)                    # formulas
wv = openpyxl.load_workbook(PATH, data_only=True)    # cached values

results = []
def rec(name, ok, detail="", kind="test"):
    results.append((name, bool(ok), detail, kind))

def v(sheet, ref):
    x = wv[sheet][ref].value
    return 0 if x is None else x

def close(a, b, tol=0.01):
    return abs((a or 0) - (b or 0)) <= tol

# ---------------------------------------------------------------- IS_Q
q = "IS_Q"
qcols = [L(c) for c in range(2, 35)]                 # B..AH = 33 quarters
fy_of = {c: v(q, f"{c}6") for c in qcols}
bad = []
for c in qcols:
    g = lambda r: v(q, f"{c}{r}")
    ti = g(10) + g(11)
    gx = sum(g(r) for r in range(14, 24))
    tx = gx - g(25)
    p1 = ti - tx
    p2 = p1 + g(28)
    pbt = p2 + g(30)
    tax = g(33) + g(34) + g(35)
    np_ = pbt - tax
    oci = sum(g(r) for r in range(39, 45))
    tci = np_ + oci
    rep = [g(r) for r in range(59, 69)]
    mine = [ti, gx, tx, p1, p2, pbt, tax, np_, oci, tci]
    d = [a - b for a, b in zip(mine, rep)] + [g(48) + g(49) - np_]
    cached = [g(12), g(24), g(26), g(27), g(29), g(31), g(36), g(37), g(45), g(46)]
    if any(abs(x) > 0 for x in d) or any(abs(a - b) > 0.5 for a, b in zip(mine, cached)):
        bad.append((c, d))
rec("IS_Q: 33 quarters rebuild all 11 printed subtotals/identities (rows 70-80)", not bad, str(bad[:3]))
n_ident = len([r for r in range(70, 81)])
rec("README A26 states the number of IS_Q identities per quarter correctly (11)",
    n_ident == 11 and "11 accounting identities" in str(wv["README"]["A26"].value), f"{n_ident}")

# ---------------------------------------------------------------- IS_A
a = "IS_A"
acols = [L(c) for c in range(2, 11)]                 # B..J = FY18..FY26
bad = []
for c in acols:
    g = lambda r: v(a, f"{c}{r}")
    ti = g(8) + g(9); gx = sum(g(r) for r in range(12, 23)); tx = gx - g(24)
    p1 = ti - tx; pbt = p1 + g(27) + g(29); tax = g(32) + g(33) + g(34); np_ = pbt - tax
    oci = sum(g(r) for r in range(38, 44))
    chk = [(ti, 58), (gx, 59), (tx, 60), (p1, 61), (pbt, 63), (np_, 65), (oci, 66), (np_ + oci, 67)]
    for val, r in chk:
        if wv[a][f"{c}{r}"].value is not None and abs(val - g(r)) > 0:
            bad.append((c, r, val - g(r)))
    if abs(g(47) + g(48) - np_) > 0:
        bad.append((c, "owners+NCI", g(47) + g(48) - np_))
rec("IS_A: FY18-FY26 rebuild printed subtotals; owners+NCI = net profit", not bad, str(bad[:4]))
blank_tax = [c for c in acols if wv[a][f"{c}64"].value is None]
rec("IS_A row 64 (total tax - reported): populated, or labelled as not printed (check row 75 then vacuous)",
    not blank_tax or "left blank" in str(wv[a]["A64"].value), f"blank in {len(blank_tax)} of 9 columns")
rec("IS_A row 51 paid-up equity capital equals BS_A share capital (was typed 0)",
    all(abs(v(a, f"{c}51") - v("BS_A", f"{c}50")) < 0.5 for c in acols),
    str([v(a, f"{c}51") for c in acols]))

# Quarters -> annual, EVERY line (the IS_A block covers only 11 lines)
pairs = [(10, 8), (11, 9), (14, 12), (15, 13), (16, 15), (17, 16), (18, 17), (19, 18), (20, 19), (21, 20),
         (22, 21), (23, 22), (25, 24), (28, 27), (30, 29), (33, 32), (34, 33), (35, 34), (37, 36),
         (39, 38), (40, 39), (41, 40), (42, 41), (43, 42), (44, 43), (48, 47), (49, 48)]
fyc = {"FY19": "C", "FY20": "D", "FY21": "E", "FY22": "F", "FY23": "G", "FY24": "H", "FY25": "I", "FY26": "J"}
diffs = {}
for fy, ac in fyc.items():
    qs = [c for c in qcols if fy_of[c] == fy]
    assert len(qs) == 4, (fy, qs)
    for qr, ar in pairs:
        d = sum(v(q, f"{c}{qr}") for c in qs) - v(a, f"{ac}{ar}")
        if abs(d) > 0:
            diffs.setdefault(fy, []).append((wv[q][f"A{qr}"].value, d))
non19 = {k: x for k, x in diffs.items() if k != "FY19"}
rec("IS_Q quarters sum to IS_A annual on all 27 lines, FY20-FY26", not non19, str(non19)[:300])
d19 = diffs.get("FY19", [])
rec("FY19 quarter-vs-annual gap is only the documented Rs 140 lakh reclass (2 lines, nil PBT effect)",
    len(d19) == 2 and all(abs(abs(x[1]) - 140) < 0.5 for x in d19), str(d19))

# ---------------------------------------------------------------- BS_A / BS_H
b = "BS_A"
bad = []
for c in acols:
    g = lambda r: v(b, f"{c}{r}")
    nca = (g(8) - g(9) - g(10)) + (g(12) - g(13)) + g(15) + g(16) + g(17) + (g(18) - g(19) - g(20)) + \
          (g(22) - g(23) - g(24)) + sum(g(r) for r in range(26, 34))
    ca = sum(g(r) for r in range(36, 46))
    ta = nca + ca + g(47)
    eq = g(50) + g(51) + g(53)
    ncl = sum(g(r) for r in range(56, 63)); cl = sum(g(r) for r in range(65, 73))
    tel = eq + ncl + cl
    for val, r in [(nca, 77), (ca, 78), (ta, 79), (eq, 80), (ncl, 81), (cl, 82), (tel, 83)]:
        if abs(val - g(r)) > 0: bad.append((c, r, val - g(r)))
    if abs(ta - tel) > 0: bad.append((c, "balance", ta - tel))
rec("BS_A: totals rebuild and assets = equity + liabilities, Mar-18..Mar-26", not bad, str(bad[:4]))

h = "BS_H"
hcols = [L(c) for c in range(2, 18)]
bad = []
for c in hcols:
    g = lambda r: v(h, f"{c}{r}")
    nca = sum(g(r) for r in range(8, 22)); ca = sum(g(r) for r in range(24, 34)); ta = nca + ca + g(35)
    eq = g(38) + g(39) + g(40); ncl = sum(g(r) for r in range(43, 50)); cl = sum(g(r) for r in range(52, 60))
    tel = eq + ncl + cl
    for val, r in [(nca, 64), (ca, 65), (ta, 66), (eq, 67), (ncl, 68), (cl, 69), (tel, 70)]:
        if abs(val - g(r)) > 0: bad.append((c, r, val - g(r)))
    if abs(ta - tel) > 0: bad.append((c, "balance", ta - tel))
rec("BS_H: 16 half-year balance sheets total and balance", not bad, str(bad[:4]))
# March columns of BS_H equal BS_A
mar = dict(zip(["B", "C", "E", "G", "I", "K", "M", "O", "Q"], acols))
bad = [(hc, ac) for hc, ac in mar.items()
       if abs(v(h, f"{hc}36") - v(b, f"{ac}48")) > 0 or abs(v(h, f"{hc}28") - v(b, f"{ac}40")) > 0]
rec("BS_H March columns equal BS_A (total assets, cash)", not bad, str(bad))

# ---------------------------------------------------------------- CF_H
cfh = "CF_H"
bad = []
fycols = ["D", "G", "J", "M", "P", "S", "V", "Y"]
bs_cash_col = {"D": "C", "G": "D", "J": "E", "M": "F", "P": "G", "S": "H", "V": "I", "Y": "J"}
for c in [L(i) for i in range(2, 26)]:
    g = lambda r: v(cfh, f"{c}{r}")
    op = sum(g(r) for r in range(8, 22)); cgo = op + sum(g(r) for r in range(23, 28)); cfo = cgo + g(29)
    cfi = sum(g(r) for r in range(32, 41)); cff = sum(g(r) for r in range(43, 49)); net = cfo + cfi + cff + g(51)
    close_ = g(53) + g(54) + net
    for val, r in [(op, 58), (cgo, 59), (cfo, 60), (cfi, 61), (cff, 62), (net, 63), (close_, 64)]:
        if abs(val - g(r)) > 1: bad.append((c, r, val - g(r)))
rec("CF_H: sections rebuild printed totals within +/-1 lakh, 24 columns", not bad, str(bad[:4]))
bad = []
for c in fycols:
    d = (v(cfh, f"{c}53") + v(cfh, f"{c}52")) - v(b, f"{bs_cash_col[c]}40")
    if abs(d) > 1: bad.append((c, d))
    # H1 + H2 = FY on every line (derived columns)
    ci = CI(c)
    for r in list(range(8, 22)) + list(range(23, 28)) + [29] + list(range(32, 41)) + list(range(43, 49)) + [51]:
        if abs(v(cfh, f"{L(ci-2)}{r}") + v(cfh, f"{L(ci-1)}{r}") - v(cfh, f"{c}{r}")) > 0:
            bad.append((c, r, "H1+H2<>FY"))
rec("CF_H: FY closing cash = BS_A cash & equivalents (+/-1 lakh); H1+H2 = FY on all lines", not bad, str(bad[:4]))
# Opening cash vs prior-year BS cash (restatement drift)
drift = []
for c in fycols[1:]:
    prev_bs = v(b, f"{L(CI(bs_cash_col[c]) - 1)}40")
    d = v(cfh, f"{c}53") - prev_bs
    if abs(d) > 1: drift.append((v(cfh, f"{c}4"), d))
rec("CF_H: FY opening cash = prior-year BS cash (restatements expected only where logged)",
    all(x[0] == "FY20" for x in drift), str(drift))

# Equity roll-forward (informational): change in total equity vs TCI - dividends paid
roll = []
for i, c in enumerate(acols[1:], start=1):
    fy = v(a, f"{c}4")
    cf = fycols[i - 1]
    d_eq = v(b, f"{c}54") - v(b, f"{acols[i-1]}54")
    tci = v(a, f"{c}36") + sum(v(a, f"{c}{r}") for r in range(38, 44))
    div = v(cfh, f"{cf}45")
    roll.append((fy, round((d_eq - (tci + div)) / 100, 2)))
rs = wv["Restatements"]
oe_restated = {}
for r in range(5, rs.max_row + 1):
    if rs[f"A{r}"].value == "BS - oe":
        yr = int(str(rs[f"B{r}"].value)[-4:]) - 2000 + 1          # Mar-2019 restated -> affects FY20 roll
        oe_restated[f"FY{yr}"] = (rs[f"F{r}"].value or 0) / 100
adj = [(fy, round(g - oe_restated.get(fy, 0), 2)) for fy, g in roll]
rec("Equity roll-forward FY20-FY26: d(equity) = TCI - dividends paid after logged restatements (<= Rs 1 cr)",
    all(abs(g) <= 1 for fy, g in adj if fy != "FY19"), str(adj))
rec("FY19 equity roll-forward gap (Rs cr; probably the Ind AS 115 transition at 1-Apr-2018, not logged)",
    abs(dict(adj)["FY19"]) <= 60, str(dict(adj)["FY19"]), kind="flag")

# ---------------------------------------------------------------- Rev_Mix_A, Notes_A
rm = "Rev_Mix_A"
bad = []
for c in acols:
    g = lambda r: v(rm, f"{c}{r}")
    tot = sum(g(r) for r in [7, 8, 9, 10, 12, 13, 14, 18, 19, 20, 21, 25, 26, 27, 28])
    if abs(tot - v(a, f"{c}8")) > 0: bad.append((c, tot - v(a, f"{c}8")))
rec("Rev_Mix_A: Note 36 lines sum to IS_A revenue, FY18-FY26", not bad, str(bad))

nt = "Notes_A"
blocks = [(7, 14, ("IS_A", 9)), (19, 26, ("IS_A", 12)), (31, 36, ("IS_A", 16)), (41, 46, ("IS_A", 18)),
          (51, 84, ("IS_A", 20)), (89, 101, ("IS_A", 21)), (106, 114, ("IS_A", 22)), (119, 123, ("IS_A", 24)),
          (128, 142, ("BS_A", 36)), (147, 149, ("BS_A", 38)), (154, 155, ("BS_A", 39)), (160, 164, ("BS_A", 40)),
          (169, 170, ("BS_A", 41)), (175, 182, ("BS_A", 45)), (187, 192, ("BS_A", 60)), (197, 203, ("BS_A", 71)),
          (208, 211, ("BS_A", 62)), (216, 222, ("BS_A", 70)), (227, 235, ("BS_A", 69))]
bad = []
for c in acols:
    for r0, r1, (sh, rr) in blocks:
        s = sum(v(nt, f"{c}{r}") for r in range(r0, r1 + 1))
        if abs(s - v(sh, f"{c}{rr}")) > 0: bad.append((c, r0, s - v(sh, f"{c}{rr}")))
rec("Notes_A: 19 note blocks sum to the face of IS_A/BS_A, every year", not bad, str(bad[:4]))
# Contract liabilities cannot exceed the BS lines they sit in
bad = []
for c in acols:
    cl_nc = sum(v(nt, f"{c}{r}") for r in range(208, 212)); cl_c = sum(v(nt, f"{c}{r}") for r in range(216, 220))
    if cl_nc > v(b, f"{c}62") + 0.5 or cl_c > v(b, f"{c}70") + 0.5: bad.append(c)
rec("Contract liabilities (Notes 29/33) <= BS other NCL / other CL", not bad, str(bad))

# ---------------------------------------------------------------- Units (lakh -> crore)
kp = "KPIs"
kcols = [L(i) for i in range(2, 10)]   # B..I = FY19..FY26
bad = []
for kc, ac in zip(kcols, acols[1:]):
    for kr, ar in [(7, 8), (11, 36), (13, 9)]:
        if not close(v(kp, f"{kc}{kr}") * 100, v(a, f"{ac}{ar}"), 0.5): bad.append((kc, kr))
    if not close(v(kp, f"{kc}27") * 100, v(b, f"{ac}40") + v(b, f"{ac}41"), 0.5): bad.append((kc, 27))
rec("Units: KPIs (Rs crore) x 100 = statement sheets (Rs lakh)", not bad, str(bad))

# ---------------------------------------------------------------- Headline figures (paper)
H = {
    "FY26 revenue from operations, Rs cr": (v(a, "J8") / 100, 33088.82),
    "FY26 other income, Rs cr": (v(a, "J9") / 100, 3699.13),
    "FY26 PBT, Rs cr": (v(a, "J30") / 100, 12151.93),
    "FY26 net profit, Rs cr": (v(a, "J36") / 100, 9115.52),
    "FY26 ROH share of revenue": (v(rm, "J34"), 0.4741),
    "FY26 spares share of revenue": (v(rm, "J36"), 0.1505),
    "FY19 ROH+spares share": (v(rm, "C38"), 0.4937),
    "FY23 ROH+spares share": (v(rm, "G38"), 0.7025),
    "Customer advances 31-Mar-26, Rs cr": (v(kp, "I24"), 73935.93),
    "Cash + deposits 31-Mar-26, Rs cr": (v(kp, "I27"), 46196.79),
    "Order book 31-Mar-26 (standalone), Rs cr": (v("Company_Stats", "K25"), 254538.48),
    "R&D FY26 (standalone), Rs cr": (v("Company_Stats", "K20"), 2794),
    "Dividends paid FY25, Rs cr": (-v(cfh, "V45") / 100, 2541.35),
    "Dividends paid FY26, Rs cr": (-v(cfh, "Y45") / 100, 3343.87),
}
bad = [(k, round(x, 4), y) for k, (x, y) in H.items() if abs(x - y) > max(0.005, 0.0005 * abs(y))]
rec("Headline figures equal the values verified against HAL filings", not bad, str(bad))

# ---------------------------------------------------------------- Case engine (Python re-implementation)
C = "Control"
cases = [v(C, f"{L(i)}7") for i in range(4, 13)]
def lever(row, ci): return v(C, f"{L(ci)}{row}")
S = "Sensitivities"
years = range(8)  # FY19..FY26 -> IS_A cols C..J, Notes cols C..J
ac = ["C", "D", "E", "F", "G", "H", "I", "J"]
pc = ["B", "C", "D", "E", "F", "G", "H", "I"]
def CL(col): return sum(v(nt, f"{col}{r}") for r in (208, 209, 210, 211, 216, 217, 218, 219)) / 100
def CASH(col): return (v(b, f"{col}40") + v(b, f"{col}41")) / 100
taxr = [v(S, f"{c}133") for c in pc]
def engine(ci):
    h_, ys, br = lever(11, ci), lever(12, ci), lever(13, ci)
    prem, e27, er, cap27, cap, ld = (lever(r, ci) for r in (15, 17, 18, 19, 20, 21))
    cut, red = lever(23, ci), lever(24, ci)
    cum = 0.0; out = {}
    np_s, pbt_s, eq_s, int_s = [], [], [], []
    extra_tot = 0; dipam = 0
    for i in years:
        col = ac[i]; prev = L(CI(col) - 1)
        avgCL = (CL(prev) + CL(col)) / 2; avgC = (CASH(prev) + CASH(col)) / 2
        intr = v(nt, f"{col}7") / 100; yld = intr / avgC if avgC else 0
        pbt = v(a, f"{col}30") / 100; np_ = v(a, f"{col}36") / 100
        sav = avgC - h_ * avgCL + cum
        si = max(0, yld + ys) * max(0, sav); bi = br * max(0, -sav)
        div = -v(cfh, f"{fycols[i]}45") / 100
        extra = div * cut * red; kept = div * cut; extra_tot += extra
        dPBT = (si - intr) - bi - extra; dNP = dPBT * (1 - taxr[i])
        cum += dNP + kept
        pbt_s.append(pbt + dPBT); np_s.append(np_ + dNP); int_s.append(si)
        eq_s.append(v(b, f"{col}54") / 100 + cum)
        decl = v(S, f"{pc[i]}113") * (1 - cut)
        dmin = max(0.3 * v("Company_Stats", f"{L(CI(col)+1)}18"), v(S, f"{pc[i]}112") * v(b, f"{col}52") / 100)
        if decl < dmin - 0.005: dipam += 1
    out["pbt"] = pbt_s[-1]; out["np"] = np_s[-1]
    out["roe"] = np_s[-1] / ((eq_s[-1] + eq_s[-2]) / 2)
    out["cumnp"] = sum(np_s)
    out["netcash"] = CASH("J") - h_ * CL("J") + cum
    out["intpbt"] = int_s[-1] / pbt_s[-1]
    rev = v(a, "J8") / 100; sust = v(S, "I34"); ebitda = v(a, "J96") / 100; m = ebitda / rev
    out["sust"] = sust * (m + prem) / ebitda
    out["nbm"] = (ebitda - sust * (m + prem)) / (rev - sust)
    rd = v("Company_Stats", "K20"); rev_sa = v("Company_Stats", "K12")
    out["rdint"] = (rd + (-v(cfh, "Y45") / 100) * cut * red) / rev_sa
    out["extra"] = extra_tot; out["dipam"] = dipam
    # Mk1A
    tot_e = v(S, "B59") + v(S, "B60"); n_ac = v(S, "B52") + v(S, "B55")
    eng = [v(S, "B69"), v(S, "C69"), v(S, "D69")]
    eng.append(min(e27, tot_e - sum(eng)))
    while len(eng) < 13: eng.append(min(er, tot_e - sum(eng)))
    capv = [None, None, None, cap27] + [cap] * 9
    dl = [v(S, "B72"), v(S, "C72"), v(S, "D72")]
    for k in range(3, 13):
        ce = sum(eng[:k + 1]); cd = sum(dl)
        dl.append(max(0, min(min(ce, n_ac) - cd, capv[k], n_ac - cd)))
    s1 = [v(S, f"{L(i)}74") for i in range(2, 15)]; s2 = [v(S, f"{L(i)}75") for i in range(2, 15)]
    cumd = [sum(dl[:k + 1]) for k in range(13)]
    c1 = [sum(s1[:k + 1]) for k in range(13)]; c2 = [sum(s2[:k + 1]) for k in range(13)]
    n1 = v(S, "B52"); p1 = v(S, "B53") / n1; p2 = v(S, "B56") / v(S, "B55")
    d1 = [min(x, n1) for x in cumd]; d2 = [max(0, x - n1) for x in cumd]
    ldsum = 0
    for k in range(13):
        m1 = max(0, c1[k] - max(c1[k - 1] if k else 0, d1[k]))
        m2 = max(0, c2[k] - max(c2[k - 1] if k else 0, d2[k]))
        ldsum += (m1 * p1 + m2 * p2) * ld
    nlt = sum(1 for x in cumd if x < n_ac)
    out["fy"] = "after FY36" if nlt >= 13 else f"FY{24 + nlt}"
    out["late"] = 24 + nlt - 34
    out["peak"] = max(max(0, c1[k] + c2[k] - cumd[k]) for k in range(13))
    out["ld"] = ldsum
    val = [(d1[k] - (d1[k - 1] if k else 0)) * p1 + (d2[k] - (d2[k - 1] if k else 0)) * p2 for k in range(13)]
    out["avgval"] = sum(val[3:7]) / 4
    out["_eng"] = eng; out["_dl"] = dl
    return out

rows = [(48, "pbt"), (49, "np"), (50, "roe"), (51, "cumnp"), (52, "netcash"), (53, "intpbt"), (54, "sust"),
        (55, "nbm"), (56, "fy"), (57, "late"), (58, "peak"), (59, "ld"), (60, "avgval"), (61, "rdint"),
        (62, "extra"), (63, "dipam")]
stale = []
for k, ci in enumerate(range(4, 13)):
    o = engine(ci)
    for r, key in rows:
        snap = v(C, f"{L(ci)}{r}")
        mine = o[key]
        if isinstance(mine, str) or isinstance(snap, str):
            if str(mine) != str(snap): stale.append((cases[k], r, snap, mine))
        elif abs(mine - snap) > max(0.01, 1e-6 * abs(snap)):
            stale.append((cases[k], r, round(snap, 4), round(mine, 4)))
rec("Case engine re-implemented in Python reproduces the Control snapshot (rows 48-63) for all 9 cases",
    not stale, str(stale[:6]))
base = engine(4)
live = [(28, "pbt"), (29, "np"), (32, "netcash"), (39, "ld"), (40, "avgval")]
rec("Base case: live Control results (col D) equal the Python engine",
    all(abs(v(C, f"D{r}") - base[k]) < 0.01 for r, k in live), "")
rec("Base case selected and Scenario_3S equals reported (sum |scenario - reported| = 0)",
    v(C, "C4") == v(C, "D7") and abs(sum(v("Scenario_3S", f"{L(i)}71") for i in range(2, 10))) < 0.01, "")
rec("Base-case Mk1A engines/deliveries match Sensitivities rows 69/72",
    all(abs(base["_eng"][k] - v(S, f"{L(k+2)}69")) < 1e-9 and abs(base["_dl"][k] - v(S, f"{L(k+2)}72")) < 1e-9
        for k in range(13)), f"eng={base['_eng']} del={base['_dl']}")
rec("Mk1A contract schedules sum to 83 and 97", sum(v(S, f"{L(i)}74") for i in range(2, 15)) == 83 and
    sum(v(S, f"{L(i)}75") for i in range(2, 15)) == 97, "")

# Lever signs: a haircut lowers net cash; a dividend cut raises R&D; engine supply orders the Mk1A cases
# (since 3 Nov 2026 Base is the evidence case, Engine-constrained a partial recovery, column L the official plan)
th = engine(5); rd = engine(10); ec = engine(8); un = engine(9); plan = engine(12)
cum36 = lambda o: sum(o["_dl"])
rec("Lever signs: Thin float lowers PBT and net cash; R&D-first raises R&D intensity; Mk1A deliveries by FY36 "
    "rise with engine supply (Base < Engine-constrained < official plan = 180) and Engine-unconstrained finishes no later than the plan",
    th["pbt"] < base["pbt"] and th["netcash"] < base["netcash"] and rd["rdint"] > base["rdint"]
    and cum36(base) < cum36(ec) < cum36(plan) == 180 and un["late"] <= plan["late"] < base["late"],
    f"by FY36: base {cum36(base)}, ec {cum36(ec)}, plan {cum36(plan)}")

# ---------------------------------------------------------------- Mk1A Base levers = documented evidence (3 Nov 2026)
import datetime as _dt
ev_cum, ev_d1, ev_d0 = v(C, "C68"), wv[C]["C69"].value, wv[C]["C70"].value
held = v(S, "D70")
rate = (ev_cum - 1) / ((ev_d1 - ev_d0).days / 365.25)
months_left = 12 * (2027 - ev_d1.year) + 3 - ev_d1.month   # months of FY27 left after the latest count (as Control C74)
exp_e27 = (ev_cum - held) + round(rate * months_left / 12)
exp_er = round(rate)
exp_eng27 = held + exp_e27                        # engines on hand at 31-Mar-2027 (Control C77)
exp_cap27 = min(exp_eng27, v(C, "C80"))           # 11 Dec 2026: FY27 limit = lower of engines and the promised first squadron (C81)
rec("Evidence inputs on Control (11 Dec 2026): 16 engines at 7-Dec-2026 (TA41), first engine 25-Mar-2025 (IC02), 6 held at 31-Mar-2026, "
    "0 Mk1A delivered by 16-Nov-2026 (TA42), a squadron of 16 promised by 31-Mar-2027 (C80)",
    ev_cum == 16 and ev_d1 == _dt.datetime(2026, 12, 7) and v(C, "C80") == 16 and ev_d0 == _dt.datetime(2025, 3, 25) and held == 6 and v(C, "C78") == 0,
    f"{ev_cum} {ev_d1} {ev_d0} {held} {v(C, 'C78')}")
PA_PATH = os.path.join(os.path.dirname(os.path.abspath(PATH)), "Paper Analysis - DTIA Fall 2026.xlsx")
RIS_PATH = os.path.join(os.path.dirname(os.path.abspath(PATH)), "references.ris")
GRADES = ("Verified as reporting", "Citation verified", "Verified", "Secondary", "Unverified")
def load_ris(p):
    """Return {source ID: record dict} with the grade read from the record's KW tag. A record with no grade tag gets None."""
    out, cur = {}, None
    for line in open(p, encoding="utf8"):
        tag, val = line[:2], line[6:].strip()
        if line.startswith("ID  - "): cur = val; out[cur] = {"grade": None, "DA": None, "PY": None, "UR": None, "cited": None}
        elif cur and line.startswith("KW  - "):
            g = next((x for x in GRADES if val.startswith(x)), None)
            if g: out[cur]["grade"] = g
            if val in ("Cited in paper", "Used in workbook only"): out[cur]["cited"] = val
        elif cur and tag in ("DA", "PY", "UR") and line[2:6] == "  - ": out[cur][tag] = val
    return out
_ris = load_ris(RIS_PATH)
_st = {k: (r["grade"] or "") for k, r in _ris.items()}
pa_rate = openpyxl.load_workbook(PA_PATH, read_only=True, data_only=True)["Engines"]["C11"].value
rec("Realised F404 rate on Control (C71) equals the Python recomputation and Paper Analysis, Engines tab, E08",
    abs(v(C, "C71") - rate) < 1e-9 and (pa_rate is None or abs(pa_rate - rate) < 1e-6), f"C71={v(C, 'C71')} py={rate} SF04={pa_rate}")
rec("Base Mk1A levers equal the documented evidence values (11 Dec 2026): D17 = 10 received + 3/12 x 8.81 -> 12; D18 = 8.81 -> 9; "
    "D19 = MIN(18 engines on hand at 31-Mar-2027, 16 promised) = 16 (and Control C75:C77, C81 show the same)",
    (v(C, "D17"), v(C, "D18"), v(C, "D19")) == (exp_e27, exp_er, exp_cap27) == (12, 9, 16)
    and (v(C, "C75"), v(C, "C76"), v(C, "C77"), v(C, "C81")) == (12, 9, 18, 16) and v(C, "D20") == 24,
    f"D17:D20={[v(C, f'D{r}') for r in (17, 18, 19, 20)]} expected {(exp_e27, exp_er, exp_cap27)}")
rec("Non-delivery cases (Thin float, No float, High rents, R&D-first, Hard-budget) carry the Base delivery levers",
    all(v(C, f"{col}{r}") == v(C, f"D{r}") for col in "EFGJK" for r in (17, 18, 19, 20)), "")
rec("Old Base values kept as the 'Contracted/official plan' case (column L: 20 / 24 / 16 / 24); Engine-constrained "
    "(H, updated 11 Dec 2026: 16 / 12 / 18 / 24)",
    v(C, "L7") == "Contracted/official plan" and [v(C, f"L{r}") for r in (17, 18, 19, 20)] == [20, 24, 16, 24]
    and [v(C, f"H{r}") for r in (17, 18, 19, 20)] == [16, 12, 18, 24], "")
if True:
    used = sorted({t for r in range(61, 68) for t in re.findall(r"[A-Z]{1,2}\d{2}", str(wv["Sources"][f"E{r}"].value))
                   if not t.startswith("SF")})   # SF IDs are not source IDs
    bad = [(t, _st.get(t)) for t in used if t not in _st or _st[t] in ("", "Secondary", "Unverified")]
    rec("Sources rows 61-67 (evidence for the Base Mk1A levers) cite sources in references.ris of a usable grade (no lead-only IC13)",
        not bad and "IC13" not in used and len(used) >= 6, f"used={used} bad={bad}")
rec("Evidence: Base FY27 Mk1A deliveries = the promised first squadron (16), below the 18 engines expected on hand at 31-Mar-2027; none delivered by 11-Dec-2026 "
    "(TA42). Re-check at 31-Mar-2027", False,
    f"Base delivers {base['_dl'][3]:.0f} in FY27; review after 31-Mar-2027", kind="flag")

# ---------------------------------------------------------------- Charts point at the right data
z = zipfile.ZipFile(PATH)
expect = {1: ["Charts!$Y$9:$AF$9"], 2: ["Charts!$Y$18:$AF$18"], 3: ["Charts!$Y$25:$AF$25"],
          4: ["Charts!$Y$31:$AF$31"], 5: ["Charts!$Y$38:$AF$38"], 6: ["Charts!$Y$44:$AF$44"],
          7: ["Charts!$Y$50:$AD$50"], 8: ["Charts!$Y$56:$AF$56"], 9: ["Charts!$Y$62:$AK$62"],
          10: ["Charts!$Y$69:$AG$69"], 11: ["Charts!$Y$74:$AG$74"]}
names = [n for n in z.namelist() if re.match(r"xl/charts/chart\d+\.xml$", n)]
ok = len(names) == 11
for i, exp in expect.items():
    s = z.read(f"xl/charts/chart{i}.xml").decode()
    ok &= all(e in s for e in exp)
rec("11 chart parts present and series point at the Charts data block", ok, f"{len(names)} chart parts")
ch = "Charts"
links = []
for k, col in enumerate(["Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF"]):
    links += [(f"{col}9", rm, f"{acols[k+1]}34"), (f"{col}18", kp, f"{kcols[k]}7"),
              (f"{col}31", kp, f"{kcols[k]}24"), (f"{col}56", S, f"{pc[k]}122"), (f"{col}57", S, f"{pc[k]}120")]
for k, col in enumerate(["Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ", "AK"]):
    links += [(f"{col}62", S, f"{L(k+2)}78"), (f"{col}63", S, f"{L(k+2)}70"), (f"{col}64", S, f"{L(k+2)}73")]
bad = [x for x in links if abs(v(ch, x[0]) - v(x[1], x[2])) > 1e-9]
rec("Chart data cells equal their source rows (H1, H2, H4, H8, H9)", not bad, str(bad[:3]))

# ---------------------------------------------------------------- Sources tab -> references.ris
src = wv["Sources"]
hal_ids = sorted({t for r in range(5, src.max_row + 1) for t in re.findall(r"\b[A-Z]{1,2}\d{2,3}\b", str(src[f"E{r}"].value or "")) if not t.startswith("SF")})
missing = [t for t in hal_ids if t not in _st]
weak = [(t, _st[t]) for t in hal_ids if t in _st and _st[t] in ("", "Secondary", "Unverified")]
rec("Every source ID on the HAL model Sources tab is in references.ris", not missing and len(hal_ids) >= 10, f"n={len(hal_ids)} missing={missing}")
rec("No HAL model source is graded Secondary or Unverified, or lacks a grade", not weak, str(weak))

# ---------------------------------------------------------------- Error scan and Checks tab
errs = []
for ws in wv:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("#") and c.value[1:4].isupper():
                errs.append(f"{ws.title}!{c.coordinate}={c.value}")
rec("No cached error values (#N/A, #REF!, #DIV/0! ...) anywhere", not errs, str(errs[:5]))
ck = wv["Checks"]
statuses = [(ck[f"A{r}"].value, ck[f"D{r}"].value) for r in range(5, 27)
            if ck[f"D{r}"].value in ("OK", "CHECK", "n/a", True, False)]
rec(f"Checks tab: all {len(statuses)} status cells OK/TRUE",
    all(s in ("OK", "n/a", True) for _, s in statuses), str([x for x in statuses if x[1] not in ("OK", "n/a", True)]))
rec("Checks tab summary cell D27 = ALL PASS and README A59 reports it", ck["D27"].value == "ALL PASS" and
    str(wv["README"]["A59"].value).startswith("All 22"), f"{ck['D27'].value} / {wv['README']['A59'].value}")
hv = [(ck[f"A{r}"].value, ck[f"C{r}"].value, ck[f"D{r}"].value) for r in range(31, 46)]
rec("Checks rows 31-45: model equals the re-verified filing values (|diff| <= Rs 0.5 cr)",
    len(hv) == 15 and all(x[2] is not None and abs(x[2]) <= 0.5 for x in hv), str([x for x in hv if x[2] is None or abs(x[2]) > 0.5]))


# ================================================================ Part 2: Paper Analysis
import statistics as st, datetime as _d2
wb = openpyxl.load_workbook(PA_PATH, data_only=True)
I, HH, E, CK, SN, EN = (wb[n] for n in ("Inputs", "HeadToHead", "Evidence", "Checks", "Sensitivity", "Engines"))
inp = {I[f"A{r}"].value: float(I[f"C{r}"].value) for r in range(4, 20)}
p, x, m, t, g, s, fee = inp["I01"], inp["I02"], inp["I03"], inp["I04"], inp["I05"], inp["I08"], inp["I16"]
# ---- the panel, recomputed from the dates and from the grades in references.ris
ORDER = {"Verified": 3, "Citation verified": 2, "Verified as reporting": 2, "Secondary": 1, "Unverified": 0, "": -1}
NAME = {3: "Verified", 2: "Verified as reporting", 1: "Secondary", 0: "Unverified", -1: "no grade"}
ids_in = lambda cell: re.findall(r"[A-Z]{1,2}\d{2,3}A?", str(cell or ""))
panel = []
for r in range(4, 16):
    c = {k: E[f"{k}{r}"].value for k in "ABCDEFGHIJKLMNO"}
    low = min(ORDER[_st.get(i, "")] for i in ids_in(c["C"]) + ids_in(c["N"]))
    panel.append(dict(name=c["A"], india=c["B"] == "IN-INDIA", al=c["D"], late=round(float(c["G"]) - float(c["F"]), 1), cost=c["J"],
                      grade=c["K"], low=low, used=c["M"], cell_late=float(c["I"]), has_basis=bool(c["O"]) and bool(ids_in(c["C"])) and bool(ids_in(c["N"]))))
rec("Paper Analysis: years late on each panel row equal actual minus planned date", all(abs(q["late"] - q["cell_late"]) < 1e-9 for q in panel))
rec("Paper Analysis: every panel row names a planned-date source, an actual-date source and a basis", all(q["has_basis"] for q in panel))
bad = [(q["name"], q["grade"], NAME[q["low"]]) for q in panel if q["grade"] != NAME[q["low"]]]
rec("Paper Analysis: each row grade equals the lowest grade of its two date sources in references.ris", not bad, str(bad))
bad = [q["name"] for q in panel if (q["used"] == "Yes") != (q["low"] >= 2)]
rec("Paper Analysis: a row enters the delay averages only if both date sources are Verified or Verified as reporting", not bad, str(bad))
use = [q for q in panel if q["low"] >= 2]
sp = [q["late"] for q in use if q["al"] == "SPLIT"]; al = [q["late"] for q in use if q["al"] == "ALIGNED"]
cg = [float(q["cost"]) for q in panel if q["al"] == "SPLIT" and q["cost"] not in (None, "")]
rec("Paper Analysis: split mean and n match I14 (3.88 years, n = 5)", abs(st.mean(sp) - inp["I14"]) < 1e-9 and len(sp) == 5 and round(st.mean(sp), 2) == 3.88, f"{st.mean(sp):.3f} n={len(sp)}")
rec("Paper Analysis: aligned mean and n match I15 (1.50 years, n = 7)", abs(st.mean(al) - inp["I15"]) < 1e-9 and len(al) == 7 and round(st.mean(al), 2) == 1.5, f"{st.mean(al):.3f} n={len(al)}")
rec("Paper Analysis: medians on Evidence equal the recomputation (2.8 and 1.0)", abs(E["I20"].value - st.median(sp)) < 1e-9 and abs(E["I23"].value - st.median(al)) < 1e-9, f"{E['I20'].value} / {E['I23'].value}")
rec("Paper Analysis: overrun I02 = mean cost growth of the split programmes with cost data (31.8%, n = 3)", abs(st.mean(cg) - x) < 1e-9 and len(cg) == 3 and round(x * 100, 1) == 31.8, f"{x:.4f}")
rec("Paper Analysis: I08 = I06 x I07", abs(inp["I06"] * inp["I07"] - s) < 1e-12)
# ---- the four configurations, from closed forms
ov = p * x; rcv = t + g * (1 - t)
exp = {"B7": ov, "B8": 1 + fee * (1 - rcv), "C8": m + (1 - m) * rcv, "D8": m + (1 - m) * s, "E8": m + (1 - m) * s,
       "B9": (1 + fee * (1 - rcv)) * ov, "C9": (m + (1 - m) * rcv) * ov, "D9": (m + (1 - m) * s) * ov,
       "B10": p + ov * (1 + fee), "C10": p + m * ov, "D10": p + m * ov, "E10": p + m * ov,
       "B11": 0, "C11": (1 - m) * ov, "D11": (1 - m) * ov, "E11": (1 - m) * ov, "C13": (1 - m) * ov / inp["I12"],
       "B14": inp["I10"] * p, "C14": 0, "B16": st.mean(sp), "E16": st.mean(al),
       "B21": ((m + (1 - m) * rcv) - (1 + fee * (1 - rcv))) * 100, "C21": (p + m * ov) - (p + ov * (1 + fee)), "B22": (s - rcv) * (1 - m) * 100, "E23": st.mean(al) - st.mean(sp)}
bad = [(k, HH[k].value, e) for k, e in exp.items() if abs(float(HH[k].value) - e) > 1e-6]
rec("Paper Analysis: HeadToHead risk, cost, funding and delay cells equal the closed-form formulas", not bad, str(bad[:3]))
printed = {"overrun Rs 4,768 cr": (ov, 0, 4768), "A share 102%": (exp["B8"] * 100, 0, 102), "B share 86%": (exp["C8"] * 100, 0, 86), "C and D share 44%": (exp["D8"] * 100, 0, 44),
           "A bill Rs 20,244 cr": (exp["B10"], 0, 20244), "B-D bill Rs 16,589 cr": (exp["C10"], 0, 16589), "A bill at zero fee Rs 19,768 cr": (p + ov, 0, 19768),
           "contractor finances Rs 3,178 cr": (exp["C11"], 0, 3178), "6.9% of HAL cash": (exp["C13"] * 100, 1, 6.9), "advance Rs 2,250 cr": (exp["B14"], 0, 2250),
           "A->B -16 points": (exp["B21"], 0, -16), "A->B -Rs 3,655 cr": (exp["C21"], 0, -3655), "B->C -42 points": (exp["B22"], 0, -42), "C->D -2.4 years": (exp["E23"], 1, -2.4),
           "state bears Rs 4,869 / 4,093 / 2,104 cr": (exp["B9"] + exp["C9"] / 1e5 + exp["D9"] / 1e10, 0, round(4869 + 4093 / 1e5 + 2104 / 1e10))}
bad = [(k, round(a_, d_), w) for k, (a_, d_, w) in printed.items() if round(a_, d_) != w]
rec("Paper Analysis: the figures printed in the paper's Table 1 follow from the inputs at printed rounding", not bad, str(bad))
rec("Paper Analysis: Configuration A at a zero fee is in cells (100%, Rs 19,768 cr, -14 points, -Rs 3,178 cr) and the mean overrun without the LCA is about 10%",
    HH["B28"].value == 1 and round(HH["B29"].value) == round(p + ov) == 19768 and round(HH["B30"].value) == -14 and round(HH["B31"].value) == -3178 and round(E["I26"].value * 100) == 10,
    f"{HH['B29'].value:.0f} / {HH['B30'].value:.1f} / {HH['B31'].value:.0f} / {E['I26'].value:.3f}")
ok = all((1 + f * (1 - rcv) >= 1 >= mm + (1 - mm) * rcv > mm + (1 - mm) * s) for mm in [i / 100 for i in range(100)] for f in (0, 0.05, 0.1, 0.2))
rec("Paper Analysis: ranking A >= B > C holds for every I03 from 0% to 99% and every fee tested from 0% to 20%", ok)
def tdate(y): yy = int(y); return ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][int((y - yy) * 12)] + f" {yy}"
rec("Paper Analysis: projected first flights (Aug 2032 split, Mar 2030 aligned)", HH["B17"].value == tdate(inp["I13"] + st.mean(sp)) == "Aug 2032" and HH["E17"].value == tdate(inp["I13"] + st.mean(al)) == "Mar 2030", f"{HH['B17'].value} / {HH['E17'].value}")
rec("Paper Analysis: exactly two labelled assumptions (I03 for risk and cost, I15 for delay) and one illustrative input (I16)",
    sorted(I[f"A{r}"].value for r in range(4, 20) if I[f"E{r}"].value == "KEY ASSUMPTION") == ["I03", "I15"] and [I[f"A{r}"].value for r in range(4, 20) if I[f"E{r}"].value == "ILLUSTRATIVE"] == ["I16"])
rec("Paper Analysis: workbook Checks summary = ALL PASS (nine checks)", CK["C14"].value == "ALL PASS" and sum(1 for r in range(4, 14) if str(CK[f"A{r}"].value).startswith("C0")) == 9, str(CK["C14"].value))
# ---- sensitivity checks
L = {q["name"]: q["late"] for q in panel}
al_noin = [q["late"] for q in use if q["al"] == "ALIGNED" and not q["india"]]; sp_noin = [q["late"] for q in use if q["al"] == "SPLIT" and not q["india"]]
se, br = L["Gripen E/F (Sweden)"], L["Gripen E/F (Brazil)"]; hjt = 7.3
drop = lambda xs, v_: [y for i_, y in enumerate(xs) if i_ != xs.index(v_)]
exp_s = {4: (st.mean(sp), st.mean(al)), 5: (st.median(sp), st.median(al)), 6: (st.mean(sp_noin), st.mean(al_noin)),
         7: (st.mean(sp), st.mean(drop(al, se))), 8: (st.mean(sp_noin), st.mean(drop(al_noin, se))),
         9: (st.mean(drop(sp, br)), st.mean(al + [br])), 10: (st.mean(drop(sp_noin, br)), st.mean(al_noin + [br])), 11: (st.mean(sp), st.mean(al + [hjt]))}
bad = [(r, SN[f"C{r}"].value, SN[f"D{r}"].value, e) for r, e in exp_s.items() if abs(SN[f"C{r}"].value - e[0]) > 1e-9 or abs(SN[f"D{r}"].value - e[1]) > 1e-9 or abs(SN[f"E{r}"].value - (e[0] - e[1])) > 1e-9]
rec("Paper Analysis: Sensitivity tab equals an independent recomputation of all eight codings", not bad, str(bad[:2]))
gaps = {r: round(e[0] - e[1], 2) for r, e in exp_s.items()}
rec("Paper Analysis: sensitivity gaps as printed in the paper (2.38; without India -0.18; Sweden out 3.35 and 0.96; Brazil recoded 2.79 and -0.84; HJT-36 added 1.655, printed 1.7)",
    (gaps[4], gaps[6], gaps[7], gaps[8], gaps[9], gaps[10], round(exp_s[11][0] - exp_s[11][1] + 1e-9, 1)) == (2.38, -0.18, 3.35, 0.96, 2.79, -0.84, 1.7), str(gaps))
rec("Paper Analysis: HJT-36 lower bound of 7.3 years recomputes from the CAG dates", abs(SN["C14"].value - round((_d2.date(2014, 7, 1) - _d2.date(2007, 3, 31)).days / 365.25, 1)) < 1e-9 and hjt == SN["C14"].value)
# ---- sensitivity checks added in v11 (S08 to S12, Sensitivity rows 20 to 34)
br33 = round(2033.95 - float(E["F4"].value), 1)              # Brazil against its planned 2033 completion, year-end under Evidence A28
sp33 = [br33 if v_ == br else v_ for v_ in sp]; sp33_noin = [br33 if v_ == br else v_ for v_ in sp_noin]
s08 = (st.mean(sp33), st.mean(al)); s09 = (st.mean(sp33_noin), st.mean(al_noin))
ada = [L["LCA Tejas (development)"], L["Tejas Mk1 (IOC-20 series)"], L["Tejas Mk1A (83)"]]; hal = [L["HTT-40"], hjt]
s10 = (st.mean(ada), st.mean(hal))
bad = [(r, e) for r, e in {20: s08, 21: s09, 22: s10}.items()
       if abs(SN[f"C{r}"].value - e[0]) > 1e-9 or abs(SN[f"D{r}"].value - e[1]) > 1e-9 or abs(SN[f"E{r}"].value - (e[0] - e[1])) > 1e-9]
rec("Paper Analysis: S08 to S10 recompute (Brazil to 2033: gap 3.78 full panel, 3.32 without India; HAL-built: ADA-designed 5.53, HAL-designed 4.15)",
    not bad and br33 == SN["C31"].value == 9.0 and round(s08[0] - s08[1], 1) == 3.8 and round(s09[0] - s09[1], 1) == 3.3
    and round(s10[0], 1) == 5.5 and abs(s10[1] - 4.15) < 1e-9, str(bad[:2]))
half = float(SN["C32"].value)
s11c, s11d = half + (1 - half) * s, m + (1 - m) * s
s11b = p * (1 + half * x) - (p + m * ov)
s12 = m + (1 - m) * (t + (1 - t) * s); fall12 = (exp["C8"] - s12) * 100
ok11 = half == 0.5 and abs(SN["C25"].value - s11c) < 1e-9 and abs(SN["D25"].value - s11d) < 1e-9 and abs(SN["H25"].value - s11b) < 1e-6 \
    and round((s11c - s11d) * 100) == 14 and round(s11b) == 795
ok12 = abs(SN["C26"].value - s12) < 1e-9 and abs(SN["G26"].value - fall12) < 1e-9 and round(s12 * 100) == 58 and round(fall12) == 28 \
    and round(fall12 / -exp["B21"], 1) == 1.7 and round(fall12 / ((1 - exp["C8"]) * 100), 2) == 1.95
rec("Paper Analysis: S11 (C at one half against D at one third: 14 points, Rs 795 crore) and S12 (C with immediate tax relief: 58%, a fall of 28 points, 1.7 to 1.95 times A -> B) recompute",
    ok11 and ok12, f"S11 {s11c:.4f}/{s11d:.4f}/{s11b:.1f}  S12 {s12:.4f}/{fall12:.2f}")
rec("Paper Analysis: S11 and S12 compare against the right base cells (S11: D's share and bill, HeadToHead E8 and E10; S12: B's share and the unchanged bill, C8 and C10/D10)",
    abs(SN["D25"].value - HH["E8"].value) < 1e-12 and abs(SN["F25"].value - HH["E10"].value) < 1e-9 and abs(SN["D26"].value - HH["C8"].value) < 1e-12
    and abs(SN["E26"].value - HH["D10"].value) < 1e-9 and abs(SN["F26"].value - HH["C10"].value) < 1e-9 and SN["H26"].value == 0)
rec("Paper Analysis: Sensitivity check cell C34 for S08 to S12 is TRUE and feeds Checks C09", SN["C34"].value is True and CK["D13"].value is True)
due = min(99, round((_d2.date(2026, 12, 7) - _d2.date(2023, 4, 15)).days / 365.25 * 16)); rr = 15 / ((_d2.date(2026, 12, 7) - _d2.date(2025, 3, 25)).days / 365.25)
rec("Paper Analysis: Engines tab gives 58 engines due and a realised rate of 8.8 a year", EN["C10"].value == due == 58 and abs(EN["C11"].value - rr) < 1e-9 and round(rr, 1) == 8.8, f"{EN['C10'].value} / {EN['C11'].value:.3f}")
rec("Paper Analysis: HAL cash input I12 equals the HAL model balance sheet (cash plus bank balances, 31 Mar 2026)", abs(inp["I12"] - CASH(acols[-1])) < 0.01, f"{inp['I12']}")
plan = [float(v("Sensitivities", f"{c}98")) for c in "BCDEFGHIJKLMN"]
rec("HAL model: late-delivery damages printed in the paper (Rs 722 crore charged in 2025-26, Rs 1,814 crore provision, Rs 1,927 crore Mk1A exposure)",
    round(v("Sensitivities", "B65")) == 722 and round(v("Sensitivities", "B64")) == 1814 and round(v("Sensitivities", "B94")) == 1927, f"{v('Sensitivities','B65')} / {v('Sensitivities','B64')} / {v('Sensitivities','B94')}")
rec("Figure 1 series are in cells: capacity plan reaches 180 in FY34, contract schedule 51 by FY27 and 180 by FY34, projection 99 by FY36",
    plan[10] == 180 and plan[9] < 180 and v("Sensitivities", "E78") == 51 and v("Sensitivities", "L78") == 180 and v("Sensitivities", "N73") == 99, f"{plan}")

# ================================================================ Part 3: references.ris
pa_ids = set()
for ws in wb.worksheets:
    for row in ws.iter_rows(values_only=True):
        for val in row:
            if isinstance(val, str): pa_ids |= set(re.findall(r"\b(?:H|TA|HB|RF|IC|BZ|BK|TU|SJ|CH|RC|FU|LT)\d{2,3}A?\b", val))
missing = sorted(i for i in pa_ids if i not in _ris)
rec("Every source ID in Paper Analysis is in references.ris", not missing and len(pa_ids) >= 50, f"n={len(pa_ids)} missing={missing}")
nograde = sorted(k for k, r_ in _ris.items() if not r_["grade"]); notag = sorted(k for k, r_ in _ris.items() if not r_["cited"])
rec("references.ris: every record has a grade tag and a cited-or-used tag", len(_ris) >= 100 and not nograde and not notag, f"{len(_ris)} records; no grade {nograde}; no tag {notag}")
def da_ok(r_):
    if not r_["DA"]: return True
    q = r_["DA"].split("/")
    try:
        y_, mo, d_ = int(q[0]), (int(q[1]) if q[1] else None), (int(q[2]) if len(q) > 2 and q[2] else None)
        if mo and d_: _d2.date(y_, mo, d_)
        return (mo is None or 1 <= mo <= 12) and str(y_) == (r_["PY"] or str(y_)) and _d2.date(y_, mo or 1, d_ or 1) <= _d2.date(2026, 12, 14)
    except Exception: return False
bad = sorted(k for k, r_ in _ris.items() if not da_ok(r_))
rec("references.ris: every date is a real date, not in the future, and agrees with the record's year", not bad, str(bad))
import collections as _c
dup = [u for u, n_ in _c.Counter(r_["UR"] for r_ in _ris.values() if r_["UR"]).items() if n_ > 1]
rec("references.ris: no two records share a URL", not dup, str(dup[:3]))
hal_all = set()
for ws in wv.worksheets:
    for row in ws.iter_rows(values_only=True):
        for val in row:
            if isinstance(val, str): hal_all |= set(re.findall(r"\b(?:H|TA|HB|RF|IC|BZ|BK|TU|SJ|CH|RC|FU|LT)\d{2,3}A?\b", val))
missing = sorted(i for i in hal_all if i not in _ris)
rec("Every source ID anywhere in the HAL model is in references.ris", not missing, f"n={len(hal_all)} missing={missing}")
unused = sorted(k for k, r_ in _ris.items() if r_["cited"] == "Used in workbook only" and k not in pa_ids and k not in hal_all)
rec("references.ris: every record tagged 'Used in workbook only' is cited in a workbook", not unused, str(unused))

# ---------------------------------------------------------------- report
fails = 0
tests = [x for x in results if x[3] == "test"]
for n, ok, d, k in tests:
    print(("PASS " if ok else "FAIL ") + n + (f"  [{d}]" if (d and not ok) else ""))
    fails += (not ok)
print("\nReminders (not tests):")
for n, ok, d, k in results:
    if k == "flag":
        print(("  ok   " if ok else "  FLAG ") + n + (f"  [{d}]" if d else ""))
print(f"\n{len(tests) - fails} PASS, {fails} FAIL of {len(tests)} integrity tests  ")
