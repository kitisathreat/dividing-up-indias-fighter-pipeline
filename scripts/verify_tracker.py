#!/usr/bin/env python3
"""verify_tracker.py - independent checks of the DTIA Research Tracker (3 Nov 2026 review).

Usage: python3 verify_tracker.py [tracker.xlsx] [ref_dir] [deck.pptx]   (ref_dir and deck are optional)
Recomputes the README counts, ID integrity, status vocabulary and fill colours, URL form,
Key-figures source/grade/lookup consistency, ID_Map and Model_Sources resolution, and scans the
other five workbooks (read-only reference copies) and the deck for tracker IDs.
Run LibreOffice recalc first so cached formula values are current.
"""
import collections, glob, os, re, sys, zipfile
from urllib.parse import urlparse
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
TRK = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, 'DTIA Research Tracker - Kit Kumar.xlsx')
REF = sys.argv[2] if len(sys.argv) > 2 else ''
DECK = sys.argv[3] if len(sys.argv) > 3 else ''

results = []
def check(name, ok, detail=''):
    results.append((name, ok))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  -> {detail}" if detail else ''))
def info(name, detail):
    print(f"INFO  {name}  -> {detail}")

wb = openpyxl.load_workbook(TRK)
wv = openpyxl.load_workbook(TRK, data_only=True)
S = wb['Sources']
ID_RE = re.compile(r'^[A-Z]{1,2}\d{2,3}$')
TOKEN = re.compile(r'(?<![A-Za-z0-9])(O|H|TA|HB|IC|FU|BK|RC|SJ|BZ|TU|CH|RF|LT|LP)(\d{2,3})(?![0-9])')

def cls(s):
    s = str(s or '')
    if s.startswith('Verified as reporting') or s.startswith('Verified as published commentary'): return 'REP'
    if s.startswith('Verified'): return 'PRI'
    if s.startswith('Secondary'): return 'SEC'
    if s.startswith('Unverified'): return 'UNV'
    if s.startswith('Citation verified'): return 'CIT'
    return None
RANK = {'PRI': 4, 'REP': 3, 'SEC': 2, 'CIT': 2, 'UNV': 1, None: 0}
FILL = {'PRI': 'FFE2EFDA', 'REP': 'FFE2EFDA', 'SEC': 'FFFFF2CC', 'UNV': 'FFFCE4E4', 'CIT': 'FFDEEBF7'}

# ---------------- Sources ----------------
rows = {}
blank, badpat, badstatus, badfill, badurl, badlink, undated = [], [], [], [], [], [], []
ids = []
for r in range(2, S.max_row + 1):
    vals = [S.cell(r, c).value for c in range(1, 15)]
    if not any(v not in (None, '') for v in vals):
        continue
    i = str(vals[0] or '').strip()
    if not i:
        blank.append(r); continue
    ids.append(i); rows[i] = (r, vals)
    if not ID_RE.match(i): badpat.append(i)
    k = cls(vals[7])
    if k is None: badstatus.append((i, vals[7]))
    else:
        f = S.cell(r, 8).fill
        if not f.fill_type or f.fgColor.rgb != FILL[k]: badfill.append(i)
    u = str(vals[6] or '').strip()
    for part in u.split(' ; '):
        p = urlparse(part.strip())
        if p.scheme not in ('http', 'https') or '.' not in p.netloc or ' ' in part.strip():
            badurl.append((i, u[:80]))
    h = S.cell(r, 7).hyperlink
    if h and h.target and h.target.strip().rstrip('/') != u.rstrip('/') and ' ; ' not in u:
        badlink.append(i)
    if not re.search(r'(19|20)\d\d', str(vals[5] or '')): undated.append((i, vals[5]))
dups = [k for k, v in collections.Counter(ids).items() if v > 1]
check('Sources: no duplicate IDs', not dups, ', '.join(dups))
check('Sources: no blank IDs on rows with content', not blank, str(blank))
check('Sources: IDs match pattern XX00', not badpat, str(badpat))
check('Sources: Status in allowed vocabulary', not badstatus, str(badstatus))
check('Sources: Status fill matches class (green Verified*, yellow Secondary, blue Citation, pink Unverified)', not badfill, str(badfill[:20]))
check('Sources: URLs well-formed', not badurl, str(badurl))
check('Sources: hyperlink target equals URL text', not badlink, str(badlink))
info('Sources: date cells without a year (undated pages)', f'{len(undated)}: ' + ', '.join(f'{a} ({b})' for a, b in undated))
http_only = [i for i, (r, v) in rows.items() if str(v[6]).startswith('http://')]
info('Sources: plain http URLs', ', '.join(http_only))
generic = [i for i, (r, v) in rows.items() if urlparse(str(v[6]).split(' ; ')[0]).path in ('', '/')]
info('Sources: homepage-only URLs (no deep link)', ', '.join(generic))

# ---------------- counts vs README ----------------
cnt = collections.Counter(cls(v[7]) for _, v in rows.values())
total = len(rows)
commentary = sum(1 for _, v in rows.values() if str(v[7]).startswith('Verified as published commentary'))
R = wv['README']
readme = {k: R[k].value for k in ('B16', 'B17', 'B18', 'B19', 'B27', 'B28', 'B20')}
check('README B16 = sources recount', readme['B16'] == total, f"{readme['B16']} vs {total}")
check('README B17 = primary recount (README counts published commentary as primary)', readme['B17'] == cnt['PRI'] + commentary, f"{readme['B17']} vs {cnt['PRI'] + commentary}")
check('README B27 = verified-as-reporting recount', readme['B27'] == cnt['REP'] - commentary, f"{readme['B27']} vs {cnt['REP'] - commentary}")
check('README B18 = secondary recount', readme['B18'] == cnt['SEC'], f"{readme['B18']} vs {cnt['SEC']}")
check('README B19 = unverified recount', readme['B19'] == cnt['UNV'], f"{readme['B19']} vs {cnt['UNV']}")
check('README B28 = citation recount', readme['B28'] == cnt['CIT'], f"{readme['B28']} vs {cnt['CIT']}")
check('README classes sum to total', sum(readme[k] for k in ('B17', 'B18', 'B19', 'B27', 'B28')) == readme['B16'])
info('Counts for the deck', f"total {total}; primary {cnt['PRI'] + commentary} (incl. {commentary} commentary); reporting {cnt['REP'] - commentary}; secondary {cnt['SEC']}; citation {cnt['CIT']}; unverified {cnt['UNV']}")

# ---------------- Key figures ----------------
K = wb['Key figures']; KV = wv['Key figures']
kf_ids = set(); kf_bad = []
for r in range(2, K.max_row + 1):
    if not K.cell(r, 2).value: continue
    src = str(K.cell(r, 6).value or '')
    its = re.findall(r'[A-Z]{1,2}\d{2,3}', src)
    kf_ids |= set(its)
    if not its or any(i not in rows for i in its):
        kf_bad.append((r, 'missing ID', src)); continue
    first = its[0]
    g = K.cell(r, 7).value
    if RANK[cls(g)] > RANK[cls(rows[first][1][7])]:
        kf_bad.append((r, f'grade {cls(g)} above source {first} {cls(rows[first][1][7])}', src))
    if 'lead only' in str(rows[first][1][7]).lower():
        kf_bad.append((r, 'source is lead-only', src))
    f = str(K.cell(r, 9).value)
    cached = KV.cell(r, 9).value
    if f.startswith('='):
        if cached != rows[first][1][6]:
            kf_bad.append((r, f'lookup cached {str(cached)[:40]} != source URL', src))
    else:
        info(f'Key figures I{r} hard-coded URL', f[:90])
check('Key figures: IDs exist, grade <= source grade, no lead-only source, lookup URL = source URL', not kf_bad, str(kf_bad))

# ---------------- ID_Map and Model_Sources ----------------
im_bad = []
for r in range(2, wb['ID_Map'].max_row + 1):
    v = str(wb['ID_Map'].cell(r, 2).value or '')
    for i in re.findall(r'[A-Z]{1,2}\d{2,3}', v):
        if i not in rows: im_bad.append((r, i))
    a = str(wb['ID_Map'].cell(r, 1).value or '')
    if a in rows: info(f'ID_Map row {r}', f'column A {a} is itself a tracker row (row records a same-source duplicate / caveat, not a workbook-only ID)')
check('ID_Map: tracker IDs resolve', not im_bad, str(im_bad))
ms_bad = []; ms_ids = set()
M = wb['Model_Sources']
for r in range(2, M.max_row + 1):
    v = str(M.cell(r, 5).value or '')
    for p, n in TOKEN.findall(v):
        ms_ids.add(p + n)
        if p + n not in rows: ms_bad.append((r, p + n))
check('Model_Sources: every tracker ID resolves', not ms_bad, str(ms_bad))
ms_weak = sorted({i for i in ms_ids if cls(rows[i][1][7]) in ('SEC', 'UNV', 'CIT')})
info('Model_Sources rows resting on Secondary/Unverified/Citation-only tracker rows', ', '.join(f'{i} ({rows[i][1][7]})' for i in ms_weak))

# ---------------- cross-workbook scan ----------------
uses = collections.defaultdict(list)
for f in sorted(glob.glob(os.path.join(REF, '*.xlsx'))):
    if 'Tracker' in f: continue
    w = openpyxl.load_workbook(f, read_only=True)
    for ws in w.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith('='):
                    for p, n in TOKEN.findall(c.value):
                        uses[p + n].append(f"{os.path.basename(f).split(' - ')[0]}!{ws.title}!{c.coordinate}")
deck_ids = set()
if os.path.exists(DECK):
    z = zipfile.ZipFile(DECK)
    for n in z.namelist():
        if n.startswith('ppt/slides/slide') or n.startswith('ppt/notesSlides/'):
            t = ' '.join(re.findall(r'<a:t>([^<]*)</a:t>', z.read(n).decode('utf8', 'ignore')))
            deck_ids |= {p + n2 for p, n2 in TOKEN.findall(t)}
orph = {k: v for k, v in uses.items() if k not in rows}
check('Other workbooks: every cited tracker ID exists (no orphans)', not orph, '; '.join(f'{k}: {v[:3]}' for k, v in orph.items()))
check('Deck: every cited tracker ID exists', not (deck_ids - set(rows)), str(sorted(deck_ids - set(rows))))
used = set(uses) | ms_ids | kf_ids | deck_ids
unused = [i for i in ids if i not in used]
info(f'Tracker rows not cited in any workbook, Model_Sources, Key figures or the deck ({len(unused)})', ', '.join(unused))
lead_used = {i: uses[i] for i in uses if i in rows and ('lead only' in str(rows[i][1][7]).lower() or 'Lead only' in str(rows[i][1][11]))}
info('Lead-only rows cited in other workbooks (check they feed no figure)', '; '.join(f'{k}: {v[:4]}{"..." if len(v) > 4 else ""}' for k, v in lead_used.items()))
contra = [i for i, (r, v) in rows.items() if 'Lead only' in str(v[11]) and 'lead only' not in str(v[7]).lower()]
info('Status contradicts lead-only next action (Kit to decide)', ', '.join(f'{i} ({rows[i][1][7]})' for i in contra))
weak_deck = sorted(i for i in deck_ids if i in rows and cls(rows[i][1][7]) in ('SEC', 'UNV'))
info('Deck cites Secondary/Unverified rows', ', '.join(f'{i} ({rows[i][1][7]})' for i in weak_deck))

# ---------------- Checks tab ----------------
CV = wv['Checks']
check('Checks!B3 (all integrity checks pass) is TRUE in the cached values', CV['B3'].value is True, str(CV['B3'].value))

nf = sum(1 for _, ok in results if not ok)
print(f"\nSUMMARY: {len(results) - nf} PASS, {nf} FAIL")
sys.exit(1 if nf else 0)
