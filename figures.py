#!/usr/bin/env python3
"""figures.py - draws Figures 1 and 2 of the paper from the two workbooks. Run from the repository folder: python3 figures.py"""
import os, matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt, openpyxl
from matplotlib.lines import Line2D
HERE = os.path.dirname(os.path.abspath(__file__)); v = matplotlib.colormaps["viridis"]
hal = openpyxl.load_workbook(os.path.join(HERE, "HAL Financial Model (Consolidated) - DTIA Fall 2026.xlsx"), data_only=True)["Sensitivities"]
pa = openpyxl.load_workbook(os.path.join(HERE, "Paper Analysis - DTIA Fall 2026.xlsx"), data_only=True)
os.makedirs(os.path.join(HERE, "figures"), exist_ok=True)

# ---- Figure 1: Tejas Mk1A deliveries (HAL Financial Model, Sensitivities tab)
def series(label):
    for row in hal.iter_rows(values_only=True):
        if isinstance(row[0], str) and row[0].startswith(label): return [float(x or 0) for x in row[1:14]]
    raise KeyError(label)
hdr = next(r for r in hal.iter_rows(values_only=True) if isinstance(r[0], str) and r[0].startswith("Tejas Mk1A programme"))
fy = list(hdr[1:14]); x = list(range(13))
con = series("Contracted - cumulative, both"); proj = series("Delivered - cumulative")
plan = series("Plan at HAL")
rate = pa["Engines"]["C11"].value
fig, ax = plt.subplots(figsize=(10, 5.2))
ax.plot(x, con, color=v(0.0), lw=3, label="Contract schedule (83 + 97 aircraft)")
ax.plot(x, plan, color=v(0.5), lw=3, ls="--", label="Plan at HAL’s stated capacity (24 a year from FY28)")
ax.plot(x, proj, color=v(0.25), lw=3, ls=":", label=f"Projection at about nine engines a year (rate to date: {rate:.1f})")
ax.scatter([0, 1, 2, 2.7], [0, 0, 0, 0], color="#222", s=55, zorder=4, label="Delivered", clip_on=False)
ax.axvline(2.7, color="#bbb", lw=1.5); ax.text(2.8, 128, "11 December 2026:\nnone delivered", fontsize=10.5, color="#555")
ax.annotate("51 due by\n31 March 2027", xy=(3, 51), xytext=(0.5, 62), fontsize=10.5, arrowprops=dict(arrowstyle="-", color="#888"))
ax.text(12.15, 183, "Contract: 180 by FY34", fontsize=10.5, va="center"); ax.text(12.15, 170, "Capacity plan: 180 by FY34", fontsize=10.5, va="center")
ax.text(12.15, proj[-1], f"Projection: {proj[-1]:.0f} by FY36", fontsize=10.5, va="center")
ax.set_xticks(x); ax.set_xticklabels(fy, fontsize=10.5); ax.tick_params(axis="y", labelsize=10.5)
ax.set_xlim(-0.3, 12.1); ax.set_ylim(0, 192); ax.set_ylabel("Tejas Mk1A aircraft, cumulative", fontsize=11.5)
ax.set_xlabel("Financial year ending 31 March (FY34 = 2033–34)", fontsize=11)
ax.set_title("Tejas Mk1A deliveries: contract schedule, capacity plan\nand projection at the engine delivery rate", loc="left", fontsize=13)
ax.spines[["top", "right"]].set_visible(False); ax.grid(axis="y", color="#eee"); ax.legend(frameon=False, fontsize=10, loc="upper left")
plt.tight_layout(); plt.subplots_adjust(right=0.76); plt.savefig(os.path.join(HERE, "figures", "figure-1-mk1a-deliveries.png"), dpi=200); plt.close()

# ---- Figure 2: four configurations (Paper Analysis, HeadToHead, Evidence and Sensitivity tabs)
H, E, S = pa["HeadToHead"], pa["Evidence"], pa["Sensitivity"]
cols = [v(0.0), v(0.3), v(0.55), v(0.8)]
labels = ["A. Status quo", "B. Finance-first\n(HAL, fixed price)", "C. Risk-first\n(modelled at fixed price)", "D. Delay-first\n(private designer-builder)"]
risk = [H[f"{c}8"].value * 100 for c in "BCDE"]          # A includes the illustrative fee (Inputs I16)
cost = [H[f"{c}10"].value for c in "BCDE"]; over = H["B7"].value
fig = plt.figure(figsize=(8.6, 8.4)); gs = fig.add_gridspec(2, 2, height_ratios=[1.25, 1], hspace=0.55, wspace=0.08)
ax = [fig.add_subplot(gs[0, 0]), fig.add_subplot(gs[0, 1]), fig.add_subplot(gs[1, :])]; y = [3, 2, 1, 0]
for a in ax[:2]: a.spines[["top", "right"]].set_visible(False); a.set_yticks(y)
ax[0].barh(y, risk, color=cols, height=0.55); ax[0].set_yticklabels(labels, fontsize=11.5)
for yi, r, t in zip(y, risk, [f"{risk[0]:.0f}% (10% fee)"] + [f"{r:.0f}%" for r in risk[1:]]): ax[0].text(r + 2, yi, t, va="center", fontsize=11.5)
ax[0].set_xlim(0, 170); ax[0].set_xticks([0, 25, 50, 75, 100]); ax[0].set_xlabel("% of the overrun", fontsize=11.5)
ax[0].set_title(f"Risk: state’s share of a\nRs {over:,.0f} crore overrun", loc="left", fontsize=12.5)
ax[1].barh(y, [c / 1000 for c in cost], color=cols, height=0.55); ax[1].set_yticklabels([])
for yi, c in zip(y, cost): ax[1].text(c / 1000 + 0.3, yi, f"{c:,.0f}", va="center", fontsize=11.5)
ax[1].axvline(15, ls=":", color="grey"); ax[1].set_xlim(0, 27)
ax[1].set_xlabel("Rs crore, thousands\n(dotted line: price of 15,000)", fontsize=11.5)
ax[1].set_title("Cost: Ministry’s net bill after\nthe overrun (Rs crore)", loc="left", fontsize=12.5)
a = ax[2]; a.spines[["top", "right"]].set_visible(False)
prog = [(E[f"A{r}"].value, E[f"D{r}"].value, E[f"I{r}"].value, E[f"B{r}"].value == "IN-INDIA", E[f"H{r}"].value == "Yes") for r in range(4, 16) if E[f"M{r}"].value == "Yes"]
trainer = ("Super Tucano", "T-50", "Hürjet", "HTT-40")
for grp, yy, mean, wo in (("SPLIT", 1, S["C4"].value, S["C6"].value), ("ALIGNED", 0, S["D4"].value, S["D6"].value)):
    for i, p in enumerate(sorted((p for p in prog if p[1] == grp), key=lambda p: p[2])):
        j = (i % 3 - 1) * 0.16
        a.scatter(p[2], yy + j, s=70, marker="s" if any(t in p[0] for t in trainer) else "o", facecolor=v(0.15) if p[3] else "white", edgecolor=v(0.15), zorder=3)
        if p[4]: a.annotate("", xy=(p[2] + 0.45, yy + j), xytext=(p[2] + 0.12, yy + j), arrowprops=dict(arrowstyle="->", color=v(0.15), lw=1))
    a.plot([mean, mean], [yy - 0.3, yy + 0.3], color=v(0.6), lw=2.5); a.plot([wo, wo], [yy - 0.3, yy + 0.3], color=v(0.6), lw=1.5, ls=":")
    a.text(mean + 0.12, yy + 0.33, f"mean {mean:.2f}", ha="left", va="bottom", fontsize=11, color=v(0.45))
a.set_yticks([1, 0]); a.set_yticklabels([f"Split (A–C)\nn = {E['I19'].value:.0f}", f"Aligned (D)\nn = {E['I22'].value:.0f}"], fontsize=11.5); a.set_ylim(-0.6, 1.7); a.set_xlim(-0.5, 9)
a.set_xlabel("years late (below zero: ahead of plan)", fontsize=11.5); a.set_title("Delay: years late, by programme (panel data)", loc="left", fontsize=12.5)
h = [Line2D([], [], marker="o", ls="", mfc=v(0.15), mec=v(0.15), label="Indian programme"), Line2D([], [], marker="o", ls="", mfc="white", mec=v(0.15), label="Other country"),
     Line2D([], [], marker="s", ls="", mfc="white", mec=v(0.15), label="Trainer or light attack"), Line2D([], [], marker=r"$\rightarrow$", ls="", color=v(0.15), markersize=10, label="Still running (lower bound)"),
     Line2D([], [], ls=":", color=v(0.6), lw=1.5, label="Mean without Indian programmes")]
fig.legend(handles=h, fontsize=11, frameon=False, loc="lower center", ncol=3, bbox_to_anchor=(0.5, 0.0), columnspacing=1.2, handletextpad=0.4)
fig.subplots_adjust(left=0.27, right=0.97, top=0.93, bottom=0.17); plt.savefig(os.path.join(HERE, "figures", "figure-2-four-configurations.png"), dpi=200)
print("figures written")
