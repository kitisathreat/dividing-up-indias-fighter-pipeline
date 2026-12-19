# Dividing Up India's Fighter Pipeline: data and analysis

This repository holds the data and analysis behind the research paper *Dividing Up India's Fighter Pipeline: Allocating Combat-Aircraft Design and Production*. Kit Kumar wrote the paper for SA.552.125.01, Defense Technology and Innovation in Asia, at Johns Hopkins SAIS in Fall 2026.

The paper compares four ways of dividing the design, building, and financing of India's combat-aircraft programs. It measures each on risk, cost, and delay, using the Advanced Medium Combat Aircraft (AMCA) prototype contract as the test case. It reports risk as the state's share of a cost overrun; the rupee figures in its Table 1 and Figure 2 apply the overrun to the program's sanctioned outlay and are illustrative upper bounds.

## Contents

| File | What it is |
|---|---|
| `Paper Analysis - DTIA Fall 2026.xlsx` | Every number in the paper's comparison. Tabs: **README**, **HeadToHead** (the four configurations and the effect of each single change, the paper's Table 1), **Inputs** (each input with its source), **Evidence** (the 12-program delay and cost panel, with the source of each planned and actual date), **Sensitivity** (the robustness checks quoted in the paper), **Engines** (the F404 delivery record), **Checks** (nine checks and one information row). |
| `HAL Financial Model (Consolidated) - DTIA Fall 2026.xlsx` | A three-statement model of Hindustan Aeronautics Ltd (HAL), built from its stock-exchange filings and annual reports since its listing in 2018 and reconciled to the audited totals. Its Sensitivities tab holds the Tejas Mk1A delivery series plotted in Figure 1. Its README tab lists the tabs the paper uses. |
| `references.ris` | The 118 sources that the paper cites or the workbooks use, in RIS format (as of 19 December 2026). |
| `verify.py` | One script that recomputes both workbooks from their inputs, checks the panel's grades and every source ID the workbooks use against `references.ris`, and checks the paper's headline figures, typed into the script by hand, against the workbooks. |
| `figures.py` and `figures/` | The script that draws Figures 1 and 2 from the workbooks, and the two images. |

## Sources

Import `references.ris` into Zotero with File > Import. Each record carries:

- its source ID (for example `H41`) in the ID field and in the note, which is the ID the workbooks cite,
- a tag for its grade, in the words the file uses: *Verified*, *Verified as reporting (attribute in the sentence)*, *Citation verified* or *Secondary (do not cite for a claim)*,
- a tag saying whether the paper cites it (*Cited in paper*, 81 records) or only a workbook uses it (*Used in workbook only*, 37 records),
- an abstract saying what the source gives.

A Verified source may carry a claim in the paper without attribution. A Verified-as-reporting source is attributed in the sentence or its claim is worded as reported. A Citation-verified source has a confirmed reference, but its text was not re-read for the paper. A Secondary source carries no claim. Undated web pages carry their access date in place of a publication date.

## Reproducing the checks and figures

You need Python 3 with `openpyxl` and `matplotlib`. From the repository folder, run:

```
python3 verify.py
python3 figures.py
```

On 19 December 2026 `verify.py` printed "72 PASS, 0 FAIL of 72 integrity tests". The script does not read the paper. It checks the workbooks and the source file, and the table below ties each figure in the paper to its cell. The script reads cached formula values. If you edit a workbook, recalculate it in Excel or LibreOffice before you run it.

The output ends with a short "Reminders (not tests)" section. These lines are not failures. "ok" marks a known gap that is within tolerance. "FLAG" marks an evidence date that should be checked again later, such as the Mk1A deliveries due by 31 March 2027.

## Where each number in the paper lives

PA is the Paper Analysis workbook and HAL the HAL Financial Model. Percentages and years are stored as decimals and rounded in the paper. The table follows the paper as of 19 December 2026. The workbooks keep their own labels, which use British spelling, and hold some values the paper no longer prints (the unsecured advance, the 58 engines due, the 113 further engines, and the Mk1A damages exposure).

| Figure in the paper | Workbook, tab, cell |
|---|---|
| Overrun tested: 31.8% | PA, Evidence I24 (also Inputs C5, input I02) |
| Overrun in rupees: Rs 4,768 crore | PA, HeadToHead B7 |
| AMCA outlay: Rs 15,000 crore | PA, Inputs C4 (I01) |
| Assumption 1: one third of the overrun accepted by the Ministry | PA, Inputs C6 (I03) |
| Illustrative fee in Configuration A: 10% | PA, Inputs C19 (I16) |
| Tax rate 25.168%, government stake in HAL 71.64% | PA, Inputs C7 and C8 (I04, I05) |
| BEML 30% of the consortium, government 54.03% of BEML, state stake 16.2% | PA, Inputs C9, C10 and C11 (I06 to I08) |
| Share of a cost-plus fee the state recovers: about 79% | PA, Checks C10 (information row) |
| Configuration A: 102% of the overrun | PA, HeadToHead B8 |
| Configuration A: Ministry's bill Rs 20,244 crore (Figure 2) | PA, HeadToHead B10 |
| Configuration A with no fee: 100%; A to B with no fee: −14%age points and −Rs 3,178 crore | PA, HeadToHead B28, B30 and B31 |
| Configuration B: 86%, bill Rs 16,589 crore | PA, HeadToHead C8 and C10 |
| Overrun the contractor finances: Rs 3,178 crore, 6.9% of HAL's cash | PA, HeadToHead C11 and C13 |
| A to B: −16%age points, bill −Rs 3,655 crore | PA, HeadToHead B21 and C21 |
| Configurations C and D: 44%, and B to C −42%age points | PA, HeadToHead D8, E8 and B22 |
| HAL cash and deposits: Rs 46,197 crore | PA, Inputs C15 (I12), and HAL, KPIs I27 |
| AMCA first-flight target: September 2028 | PA, Inputs C16 (I13, coded 2028.71) |
| Years late, split programs: mean 3.88 (n = 5), median 2.8 | PA, Evidence I18, I19 and I20 |
| Years late, aligned programs: mean 1.50 (n = 7), median 1.0 | PA, Evidence I21, I22 and I23 |
| Gap from C to D: 2.4 years, first flight August 2032 (A to C) and March 2030 (D) | PA, HeadToHead E23, B17 and E17 |
| Gap on medians: 1.8 years | PA, Sensitivity E5 |
| Without India: split 1.4, aligned 1.58, gap −0.18 | PA, Sensitivity C6, D6 and E6 |
| Sweden's Gripen E/F left out: aligned 0.53, gap 3.3, and without India 0.44 and 1.0 | PA, Sensitivity D7, E7, D8 and E8 |
| Brazil's Gripen E/F coded aligned: split 4.35, aligned 1.56, gap 2.8, and without India 0.8, 1.64 and −0.8 | PA, Sensitivity C9, D9, E9, C10, D10 and E10 |
| HJT-36 added at 7.3 years: aligned 2.225, gap 1.655 (printed 1.7) | PA, Sensitivity C14, D11 and E11 |
| Brazil's Gripen E/F measured against its planned 2033 completion (9.0 years late): split 5.28, gap 3.78 (printed 3.8), and without India 4.90 and 3.32 (printed 3.3) | PA, Sensitivity C20, E20, C21 and E21 (S08, S09); inputs C30 and C31 |
| HAL-built programs by designer: ADA-designed 5.53 years late (printed 5.5), HAL-designed 4.15 (printed 4.2) | PA, Sensitivity C22 and D22 (S10) |
| Configuration C with the Ministry accepting one half, against D at one third: 14%age points (Rs 795 crore in the Table 1 note) | PA, Sensitivity G25, E25 and F25 (S11); input C32 |
| Configuration C with immediate tax relief: 58%, fall from B of 28 points | PA, Sensitivity C26 and G26 (S12) |
| Each program's years late (Table A1) | PA, Evidence I4 to I15 |
| Cost growth: LCA 75%, T129 19%, Gripen E/F 2%, KF-21 −5% | PA, Evidence J6, J5, J4 and J11 |
| F404 engines: 99 ordered, 16 delivered by 7 December 2026, about nine a year | PA, Engines C4, C9 and C11 |
| Mk1A orders: 83 and 97 aircraft | HAL, Sensitivities B52 and B55 |
| 51 Mk1A due by 31 March 2027 | HAL, Sensitivities E78 |
| Projection: about nine engines a year, 99 aircraft by 2035–36 | HAL, Control D18 and Sensitivities N73 |
| Contract schedule and capacity plan: 180 by 2033–34 | HAL, Sensitivities L78 and L98 |
| Liquidated damages: cap 10%, provisions Rs 1,814 crore, charged in 2025–26 Rs 722 crore | HAL, Control D21 and Sensitivities B64 and B65 |
| Revenue from operations 2025–26: Rs 33,089 crore | HAL, Sensitivities I33 |
| Repair, overhaul and spares 62.5%, new aircraft, helicopters and engines 29% | HAL, Rev_Mix_A J38 and J35 |
| Customer advances Rs 73,936 crore, 2.2 times revenue | HAL, KPIs I24 and I26 |
| Interest on deposits: 24.4% of profit before tax | HAL, Control C33 |
| Order book Rs 254,538 crore, 7.7 years of revenue | HAL, Company_Stats K25 and K26 |

## Notes and limitations

- **Two labeled assumptions and one illustrative input.** Every input is sourced except these three, all marked on the Inputs tab:
  - The Ministry of Defence accepts one third of any overrun as scope change. The risk ranking holds for any value from 0 to 100%.
  - The AMCA slips like the panel average for programs with the same design-build arrangement.
  - The fee on extra cost under cost-plus is set at 10%. It changes only the level of Configuration A.
- **Data as of 11 to 19 December 2026.** The panel is coded to 11 December 2026. Dates follow the convention written in cell A28 of the Evidence tab. It is applied by hand when each date is entered. The workbooks are dated 14 and 15 December 2026 and the source file 19 December 2026. The AMCA bid result is reported and has not been officially announced: on 8 December 2026 the three firms in the reported lowest-bidding consortium told the stock exchanges that they had received no official communication. The request for proposals is not public, so the fixed price in Configurations B to D is a modeling choice. The Rs 15,000 crore is the program's sanctioned outlay, not the builder's contract value, so the rupee figures are upper bounds.
- **The panel is small.** It has 12 programs. India's own programs make up three of the five split cases, and four of the seven aligned cases are trainers or light attack aircraft. Without India's programs the delay gap reverses on the base coding. The Sensitivity tab shows how far the gap moves under other codings.
- **Use of AI.** An AI assistant (Claude, Anthropic) was used to transcribe HAL's filings, build the workbooks, write the scripts, search for and grade sources, and draft the figures. The same assistant wrote `verify.py`, so it checks internal arithmetic and the consistency of the source file. It cannot show whether the inputs are true. The independent checks are the HAL model's reconciliation to audited totals and the author's figure-by-figure check against sources. The paper's appendix gives the full disclosure.

## Citation

Kit Kumar, "Dividing Up India's Fighter Pipeline: Data and Analysis," GitHub repository, December 2026, https://github.com/kitisathreat/dividing-up-indias-fighter-pipeline.
