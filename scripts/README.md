# Scripts

**BVFD-RoadSafety — Analysis Scripts**

This directory contains the two scripts that power the full analysis pipeline.

---

## Files

| Script | Runtime | Purpose |
|--------|---------|---------|
| `analyze_incidents.py` | Python 3.9+ | Processes raw BVFD NFIRS/CAD data → exports aggregated JSON |
| `build_word_doc.js` | Node.js 18+ | Generates the grant foundation paper as a formatted .docx |

---

## Dependencies

### Python

```bash
pip install pandas openpyxl
```

| Package | Version | Purpose |
|---------|---------|---------|
| pandas | 2.x | DataFrame operations, groupby, left joins |
| openpyxl | 3.x | Excel file reading (pandas backend for .xlsx) |

### Node.js

```bash
npm install -g docx
```

| Package | Version | Purpose |
|---------|---------|---------|
| docx | 9.6.x | Programmatic Word document generation |

---

## Execution Order

Scripts must be run in order. The Word document script does not depend on the JSON output, but the JSON output should be regenerated whenever the raw data changes.

### Step 1 — Run incident analysis

```bash
# From project root
python scripts/analyze_incidents.py
```

**Requires:** `TOTAL_INCIDENTS_BVFD.xlsx` in project root (not included in repo — see `data/README.md`)

**Outputs:**
- `data/aggregated/summary_stats.json`
- Console summary of incident counts and classification results

**Expected output:**
```
============================================================
BVFD Roadway Safety — Incident Analysis Pipeline
============================================================
Loading data from TOTAL_INCIDENTS_BVFD.xlsx...
  Sheet 1 (incidents):  1,952 records
  Sheet 2 (apparatus):  1,818 records

Classifying incidents...
  Total incidents:      1,952
  Highway incidents:    861 (44.1%)
  Traffic-critical:     290 (33.7% of highway)

Apparatus join:
  Highway incidents:    861
  Apparatus records:    1,818
  Matched dispatches:   798

Computing aggregates...
  Map points generated: 861

Exported → data/aggregated/summary_stats.json
File size: 52.3 KB

Done. Summary:
  Total incidents:     1,952
  Highway calls:       861 (44.1%)
  Traffic-critical:    290
  Apparatus dispatches:798
============================================================
```

### Step 2 — Generate Word document

```bash
# From project root
node scripts/build_word_doc.js
```

**Requires:** `docx` globally installed (`npm install -g docx`)

**Outputs:**
- `BVFD_Highway_Safety_Grant_Foundation.docx` (project root)

**Expected output:**
```
Building Word document...
Done → /path/to/BVFD-RoadSafety/BVFD_Highway_Safety_Grant_Foundation.docx (22 KB)
```

### Step 3 — View the interactive report

```bash
# macOS
open index.html

# Linux
xdg-open index.html

# Windows
start index.html
```

The HTML report reads its chart data from inline JavaScript constants — no file loading required. The map uses Leaflet.js loaded from CDN, so an internet connection is needed for map tiles (OpenStreetMap). Chart functionality works fully offline.

---

## Updating the Report After New Data

When a new NFIRS/CAD export is available:

1. Place the updated Excel file at project root as `TOTAL_INCIDENTS_BVFD.xlsx`
2. Run `python scripts/analyze_incidents.py`
3. Copy the new map points from `data/aggregated/summary_stats.json` into `index.html` (replace the `MAP_PTS` constant)
4. Update the `DATA` constant in `index.html` with new aggregated counts
5. Commit the updated `index.html` and `summary_stats.json`
6. GitHub Pages will automatically serve the updated report

---

## Troubleshooting

| Error | Cause | Fix |
|-------|-------|-----|
| `ERROR: Source data file not found` | `TOTAL_INCIDENTS_BVFD.xlsx` not in project root | Copy the file from BVFD NFIRS/CAD export |
| `ModuleNotFoundError: pandas` | pandas not installed | `pip install pandas openpyxl` |
| `Error: Cannot find module 'docx'` | docx not installed globally | `npm install -g docx` |
| Map shows no tiles | No internet connection | Map data is still present; tiles require connectivity |
| Charts not rendering | JavaScript error in browser | Open browser DevTools console for details |

---

*JCV / Berlin Volunteer Fire Department · May 2026*
