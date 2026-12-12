"""Independent recomputation of Paper Analysis - DTIA Fall 2026.xlsx (cached values).
Usage: python verify_paper_analysis.py "<workbook>" ["<DTIA Research Tracker>"]"""
import sys, re, statistics as st, openpyxl
P = sys.argv[1] if len(sys.argv) > 1 else "Paper Analysis - DTIA Fall 2026.xlsx"
wb = openpyxl.load_workbook(P, data_only=True)
I, H, E, C = wb["Inputs"], wb["HeadToHead"], wb["Evidence"], wb["Checks"]
res = []
def rec(name, ok, detail=""): res.append((ok, name, detail)); print(("PASS " if ok else "FAIL ") + name + (f"  [{detail}]" if detail else ""))
inp = {I[f"A{r}"].value: float(I[f"C{r}"].value) for r in range(4, 19)}
p, x, m, t, g, s = inp["I01"], inp["I02"], inp["I03"], inp["I04"], inp["I05"], inp["I08"]
# evidence recomputation
rows = [[E.cell(r, c).value for c in range(1, 14)] for r in range(4, 16)]
use = [r for r in rows if r[10] != "Unverified"]
slip = lambda r: round(float(r[6]) - float(r[5]), 1)
sp = [slip(r) for r in use if r[3] == "SPLIT"]; al = [slip(r) for r in use if r[3] == "ALIGNED"]
cg = [float(r[9]) for r in rows if r[3] == "SPLIT" and r[9] not in (None, "")]
rec("Years late recompute from planned/actual dates", all(abs(slip(r) - float(r[8])) < 1e-9 for r in rows))
rec("Split mean / n match I14", abs(st.mean(sp) - inp["I14"]) < 1e-9 and len(sp) == 5, f"{st.mean(sp):.3f} n={len(sp)}")
rec("Aligned mean / n match I15", abs(st.mean(al) - inp["I15"]) < 1e-9 and len(al) == 6, f"{st.mean(al):.3f} n={len(al)}")
rec("Overrun I02 = mean split cost growth", abs(st.mean(cg) - x) < 1e-9 and len(cg) == 3, f"{x:.4f}")
rec("I08 = I06 x I07", abs(inp["I06"] * inp["I07"] - s) < 1e-12)
ov = p * x
exp = {"B8": 1.0, "C8": m + (1 - m) * (t + g * (1 - t)), "D8": m + (1 - m) * s, "E8": m + (1 - m) * s,
       "B10": p * (1 + x), "C10": p + m * ov, "D10": p + m * ov, "E10": p + m * ov,
       "B11": 0, "C11": (1 - m) * ov, "D11": (1 - m) * ov, "E11": (1 - m) * ov,
       "B14": 0.15 * p, "B16": st.mean(sp), "E16": st.mean(al)}
bad = [(k, H[k].value, v) for k, v in exp.items() if abs(float(H[k].value) - v) > 1e-6]
rec("HeadToHead risk, cost, funding and delay cells equal the closed-form formulas", not bad, str(bad[:3]))
# ranking holds for every m in [0,1)
ok = all((1 >= mm + (1 - mm) * (t + g * (1 - t)) > mm + (1 - mm) * s) for mm in [i / 100 for i in range(100)])
rec("Ranking A >= B > C holds for every value of the key assumption I03 from 0% to 99%", ok)
def tdate(y): yy = int(y); return ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][int((y - yy) * 12)] + f" {yy}"
rec("Projected first flights", H["B17"].value == tdate(inp["I13"] + st.mean(sp)) and H["E17"].value == tdate(inp["I13"] + st.mean(al)), f"{H['B17'].value} / {H['E17'].value}")
rec("Exactly one KEY ASSUMPTION per measure (risk/cost/funding share I03; delay I15)",
    sorted(I[f"A{r}"].value for r in range(4, 19) if I[f"E{r}"].value == "KEY ASSUMPTION") == ["I03", "I15"])
rec("Workbook Checks summary = ALL PASS", C["C14"].value == "ALL PASS", str(C["C14"].value))
if len(sys.argv) > 2:
    tw = openpyxl.load_workbook(sys.argv[2], read_only=True, data_only=True)
    stt = {r[0]: str(r[7]) for r in tw["Sources"].iter_rows(min_row=2, values_only=True) if r[0]}
    ids = set()
    for r in range(4, 19): ids |= set(re.findall(r"\b[A-Z]{1,2}\d{2}\b", str(I[f"H{r}"].value)))
    for r in rows: ids |= set(re.findall(r"\b[A-Z]{1,2}\d{2}\b", str(r[11])))
    ids = {i for i in ids if not re.match(r"E\d{2}$|SF\d{2}$", i)}
    missing = sorted(i for i in ids if i not in stt)
    weak = sorted(i for i in ids if i in stt and re.search(r"lead only|Lead only", stt[i]))
    rec("Every tracker ID cited exists in the tracker", not missing, str(missing))
    rec("No cited tracker row is lead-only", not weak, str(weak))
n = sum(1 for r in res if r[0]); print(f"\n{n} PASS, {len(res)-n} FAIL")
