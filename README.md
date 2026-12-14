# Dividing Up India's Fighter Pipeline: data and analysis

This repository holds the data and analysis behind the research paper *Dividing Up India's Fighter Pipeline: Allocating Combat-Aircraft Design and Production*. Kit Kumar wrote the paper for SA.552.125.01, Defense Technology and Innovation in Asia, at Johns Hopkins SAIS in Fall 2026.

The paper compares four ways of dividing the design, building and financing of India's combat-aircraft programmes. It measures each on risk, cost and delay, using the Advanced Medium Combat Aircraft (AMCA) prototype contract as the test case.

## Contents

| File | What it is |
|---|---|
| `Paper Analysis - DTIA Fall 2026.xlsx` | Every number in the paper's comparison. Tabs: **Inputs** (each input with its source), **Evidence** (the eleven-programme delay and cost panel), **HeadToHead** (the four configurations and the effect of each single change), **Sensitivity** (the robustness checks quoted in the paper), **Engines** (the F404 delivery record), **Checks**. |
| `HAL Financial Model (Consolidated) - DTIA Fall 2026.xlsx` | A three-statement model of Hindustan Aeronautics Ltd (HAL), built from its stock-exchange filings and annual reports since listing (FY19 onward) and reconciled to the audited totals. It also holds the Tejas Mk1A delivery series behind Figure 1. |
| `references.ris` | The 128 sources the paper cites or the workbooks use, in RIS format. |
| `verify.py` | One script that recomputes both workbooks from their inputs and checks that every source ID they use is in `references.ris`. |
| `figures.py` and `figures/` | The script that draws Figures 1 and 2 from the workbooks, and the two images. |

## Sources

Import `references.ris` into Zotero with File > Import. Each record carries:

- its source ID (for example `H41`) in the ID field and in the note, which is the ID the workbooks cite;
- a tag for its grade: *Verified*, *Verified as reporting (attribute in the sentence)*, *Citation verified*, *Secondary (do not cite for a claim)* or *Unverified*;
- a tag saying whether the paper cites it or only a workbook uses it;
- an abstract saying what the source gives.

The records were generated from the author's working source list. Author and outlet fields were parsed automatically, so check a record in Zotero before you cite from it.

## Reproducing the checks and figures

You need Python 3 with `openpyxl` and `matplotlib`. From the repository folder, run:

```
python3 verify.py
python3 figures.py
```

On 14 December 2026 `verify.py` passed 55 of 55 tests. The script reads cached formula values. If you edit a workbook, recalculate it in Excel or LibreOffice before you run it.

## Notes and limitations

- **Two labelled assumptions.** Every input is sourced except two assumptions, both marked on the Inputs tab:
  - The Ministry of Defence accepts one third of any overrun as scope change. The risk ranking holds for any value from 0 to 100 percent.
  - The AMCA slips like the panel average for programmes with the same design-build arrangement.
- **Data as of 11 to 14 December 2026.** The AMCA award is reported and has not been officially announced. The request for proposals is not public, so the fixed price in Configurations B to D is a modelling choice.
- **The panel is small.** It has eleven programmes, India's own programmes make up most of the split cases, and the aligned cases are mostly trainers. The Sensitivity tab shows how far the delay gap moves under other codings. The paper treats the delay result as an association.
- **Use of AI.** An AI assistant (Claude, Anthropic) was used to transcribe HAL's filings, build the workbooks, write the scripts, search for and grade sources, and draft the figures. The same assistant wrote `verify.py`, so it checks internal arithmetic only. It cannot show whether the inputs are true. The independent checks are the HAL model's reconciliation to audited totals and the author's figure-by-figure check against sources. The paper's appendix gives the full disclosure.

## Citation

Kit Kumar, "Dividing Up India's Fighter Pipeline: Data and Analysis," GitHub repository, December 2026.
