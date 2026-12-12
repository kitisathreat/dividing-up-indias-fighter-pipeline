# Dividing Up India's Fighter Pipeline: data and analysis

This repository holds the data and analysis behind the research paper *Dividing Up India's Fighter Pipeline: Allocating Combat-Aircraft Design and Production*. Kit Kumar wrote the paper for SA.552.125.01, Defense Technology and Innovation in Asia, at Johns Hopkins SAIS in Fall 2026.

The paper compares four ways of dividing the design, building and financing of India's combat-aircraft programmes. It measures each on risk, cost and delay, using the Advanced Medium Combat Aircraft (AMCA) prototype contract as the test case. Every number in the paper's comparison comes from the workbooks here.

## Contents

| Path | What it is |
|---|---|
| `workbooks/Paper Analysis - DTIA Fall 2026.xlsx` | The paper's numbers. Tabs: **Inputs** (every input, with source and status), **Evidence** (the eleven-programme delay and cost panel), **HeadToHead** (the four configurations and the effect of each single change), **Checks** (internal consistency tests). |
| `workbooks/HAL Financial Model (Consolidated) - DTIA Fall 2026.xlsx` | A three-statement model of Hindustan Aeronautics Ltd (HAL), built from its stock-exchange filings and annual reports since listing (FY19 onward), reconciled to the audited totals. |
| `workbooks/DTIA Research Tracker - Kit Kumar.xlsx` | The source register (592 entries as of 12 December 2026). Every source is graded *Verified*, *Verified as reporting*, *Secondary*, *Citation verified* or *Unverified*. The workbooks cite sources by tracker ID. |
| `scripts/verify_paper_analysis.py` | Recomputes the Paper Analysis results from its inputs and checks every cited tracker ID. |
| `scripts/verify_hal.py` | Integrity tests for the HAL model (40 tests). |
| `scripts/verify_tracker.py` | Integrity tests for the source register (IDs, status vocabulary, counts, links). |
| `figures/` | Figure 1 (Tejas Mk1A deliveries) and Figure 2 (the four configurations, with the delay panel). |

## Reproducing the checks

The checks need Python 3 and `openpyxl` (`pip install openpyxl`). From the repository root, run:

```
python3 scripts/verify_paper_analysis.py "workbooks/Paper Analysis - DTIA Fall 2026.xlsx" "workbooks/DTIA Research Tracker - Kit Kumar.xlsx"
python3 scripts/verify_hal.py "workbooks/HAL Financial Model (Consolidated) - DTIA Fall 2026.xlsx"
python3 scripts/verify_tracker.py "workbooks/DTIA Research Tracker - Kit Kumar.xlsx"
```

On 12 December 2026 all three passed: 12/12, 40/40 and 20/20. The scripts read cached formula values. If you edit a workbook, recalculate it in Excel or LibreOffice before you run them.

## Notes and limitations

- **Two labelled assumptions.** Every input is sourced except two assumptions, both marked on the Inputs tab:
  - The Ministry of Defence accepts one third of any overrun as scope change. The risk ranking holds for any value from 0 to 100 percent.
  - The AMCA slips like the panel average for programmes with the same design-build arrangement.
- **Data as of 11–12 December 2026.** The AMCA award is reported, not officially announced. The request for proposals is not public, so the fixed price in Configurations B to D is a modelling choice.
- **The panel is small.** It has eleven programmes, India's own programmes make up most of the split cases, and the aligned cases are mostly trainers. The paper treats the delay result as an association, not a causal estimate.
- **Excerpts from larger workbooks.** The Evidence tab copies rows from the author's larger Fighter Schedule Panel and Comparative Cases workbooks, which are not included here. Tracker IDs on each row point to the underlying sources.
- **Use of AI.** An AI assistant (Claude, Anthropic) was used to transcribe HAL's filings, build the workbooks, write the verification scripts, search for and grade sources, and draft the figures. The scripts were written by the same assistant, so they check internal arithmetic, not whether the inputs are true. The independent checks are the HAL model's reconciliation to audited totals and the author's figure-by-figure check against sources. The paper's appendix gives the full disclosure.

## Citation

Kit Kumar, "Dividing Up India's Fighter Pipeline: Data and Analysis," GitHub repository, December 2026.
