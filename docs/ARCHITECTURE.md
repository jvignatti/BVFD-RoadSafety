# Architecture

**BVFD-RoadSafety — System Design & Technical Reference**
JCV / Berlin Volunteer Fire Department · May 2026

---

## Overview

This project is a **single-pass data pipeline** that transforms raw BVFD CAD/NFIRS incident records into two polished deliverables:

1. An interactive HTML report served via GitHub Pages
2. A grant-ready Word document (.docx)

The system is intentionally dependency-light: no database, no backend server, no build framework. Analysis runs in Python, output generation runs in Node.js, and the final report is a self-contained static HTML file.

---

## Architecture Diagram

```
┌─────────────────────────────────────────────────────────────────┐
│                      INPUT                                       │
│   TOTAL_INCIDENTS_BVFD.xlsx                                     │
│   ├── Sheet 1: 1,952 incident records (NFIRS/CAD export)        │
│   └── Sheet 2: 1,818 apparatus dispatch records                  │
└──────────────────────┬──────────────────────────────────────────┘
                       │
                       ▼
┌─────────────────────────────────────────────────────────────────┐
│                  ANALYSIS LAYER                                   │
│   scripts/analyze_incidents.py  (Python + pandas)               │
│                                                                   │
│   ├── Data loading (openpyxl via pandas)                        │
│   ├── Address normalization (str.upper())                        │
│   ├── Highway classification (regex pattern matching)           │
│   ├── Road-type sub-classification (corridor labels)            │
│   ├── Traffic-critical classification (NFIRS code filter)       │
│   ├── Apparatus join (left join on IncidentNumber)              │
│   ├── Temporal extraction (year, month, hour)                   │
│   ├── Derived metrics (rates, averages, growth %)               │
│   └── Export → data/aggregated/summary_stats.json              │
└──────────────────────┬──────────────────────────────────────────┘
                       │
            ┌──────────┴──────────┐
            │                     │
            ▼                     ▼
┌───────────────────┐   ┌────────────────────────────────────────┐
│  WORD DOCUMENT    │   │  INTERACTIVE HTML REPORT               │
│  GENERATOR        │   │                                        │
│                   │   │  index.html (self-contained)           │
│  scripts/         │   │                                        │
│  build_word_doc.js│   │  ├── Chart.js 4.4.1 (CDN)             │
│  (Node.js + docx) │   │  ├── Leaflet.js 1.9.4 (CDN)           │
│                   │   │  ├── GPS map data (inline JSON)        │
│                   │   │  ├── Aggregated chart data (inline)    │
│  OUTPUT:          │   │  └── 5 interactive tabs:              │
│  BVFD_Highway_    │   │      Overview / Corridors / Time /    │
│  Safety_Grant_    │   │      Apparatus / Incident Map          │
│  Foundation.docx  │   │                                        │
└───────────────────┘   └─────────────────┬──────────────────────┘
                                           │
                                           ▼
                              ┌────────────────────────┐
                              │   GITHUB PAGES         │
                              │   (static hosting)     │
                              │                        │
                              │   index.html served    │
                              │   at repo Pages URL    │
                              └────────────────────────┘
```

---

## Technology Stack

### Analysis layer

| Tool | Version | Purpose |
|------|---------|---------|
| Python | 3.9+ | Analysis runtime |
| pandas | 2.x | DataFrame operations, groupby, joins |
| openpyxl | 3.x | Excel file reading (pandas backend) |
| re (stdlib) | — | Regex pattern matching for highway classification |
| json (stdlib) | — | Aggregated output serialization |

### Document generation

| Tool | Version | Purpose |
|------|---------|---------|
| Node.js | 18+ | JavaScript runtime |
| docx | 9.6.x | Word document generation via XML |

### Frontend (index.html)

| Library | Version | Source | Purpose |
|---------|---------|--------|---------|
| Chart.js | 4.4.1 | cdnjs.cloudflare.com | Bar, line, and mixed charts |
| Leaflet.js | 1.9.4 | cdnjs.cloudflare.com | Interactive GPS incident map |
| OpenStreetMap | — | tile.openstreetmap.org | Map tile layer |

No build step required. All libraries loaded from CDN at runtime. No npm, no webpack, no transpilation.

### Hosting

| Platform | Config |
|----------|--------|
| GitHub | Private repository |
| GitHub Pages | Branch: `main` / Folder: `/root` / Entry: `index.html` |

---

## File-by-File Reference

### `index.html`
**Self-contained interactive report.** All CSS, JavaScript, chart data, and map point data are embedded inline. No external file dependencies beyond CDN libraries. Can be opened locally (`file://`) or served via GitHub Pages.

**Structure:**
```
<nav>          — 5-tab sticky navigation
<section>      — Overview: stat cards, year trend chart, type chart, month chart
<section>      — Corridors: horizontal bar charts + critical rate + detail table
<section>      — Time Analysis: hourly chart, monthly line, time-window risk table
<section>      — Apparatus: grouped bar + critical rate bar + detail table
<section>      — Incident Map: Leaflet map with filter controls
<script>       — Chart.js initialization, DATA constants, map init, tab switching
```

**Data embedding strategy:**
Chart data is declared as a JavaScript constant `DATA` object at the top of the script block. Map points are declared as `MAP_PTS` — a minified JSON array (abbreviated road type keys, 5-decimal lat/lon, binary critical flag). Both are generated from `summary_stats.json` and pasted inline to eliminate any file loading dependency.

### `scripts/analyze_incidents.py`
**Full analysis pipeline.** See inline docstrings and [`METHODOLOGY.md`](./METHODOLOGY.md) for logic documentation. Outputs `data/aggregated/summary_stats.json`.

### `scripts/build_word_doc.js`
**Word document generator.** Uses the `docx` Node.js library to programmatically construct a formatted `.docx` file. All styles, tables, borders, headers, footers, and content are defined in code — no template file required.

Key design choices:
- US Letter page size explicitly set (12,240 × 15,840 DXA) — `docx` defaults to A4
- Table widths use `WidthType.DXA` throughout — `WidthType.PERCENTAGE` breaks in Google Docs
- `ShadingType.CLEAR` used for all colored table cells — `ShadingType.SOLID` renders black backgrounds
- Bullet lists use `LevelFormat.BULLET` with a numbering config — never Unicode bullet characters
- Page numbers use `PageNumber.CURRENT` field — not static text

### `data/aggregated/summary_stats.json`
**Pre-computed analysis outputs.** Contains all aggregated counts, rates, and map points used by `index.html`. Generated by `analyze_incidents.py`. Safe to commit — contains no individual incident records, no PII, no precise scene addresses.

---

## Design Decisions

### Why a single HTML file?
The report needs to be shareable with grant reviewers, fire department leadership, and government evaluators — none of whom should need to install anything. A single `.html` file opens in any browser, emails as an attachment, and hosts on GitHub Pages without configuration.

### Why inline data instead of fetching JSON?
GitHub Pages serves static files, but `fetch()` calls to relative paths can fail depending on how the page is accessed (file protocol vs http). Inlining the data in the JavaScript constants eliminates this failure mode entirely and keeps the report fully self-contained.

### Why pandas instead of a spreadsheet tool?
The highway classification requires regex pattern matching across 1,952 address strings with 15+ patterns per address. This is impractical in Excel and straightforward in pandas. The apparatus join also benefits from DataFrame `.merge()` semantics over Excel VLOOKUP.

### Why docx (Node.js) for Word generation?
Python's `python-docx` library lacks support for several layout features used in this document (custom heading styles with border decorators, dual-width table cells, tab-stop-based footers). The `docx` Node.js library provides full XML control and supports all required features at version 9.6.x.

### Why not a Python-generated PDF?
Grant reviewers often need to annotate, modify, or reformat documents. A `.docx` file is more appropriate than PDF for a working document that will be edited and incorporated into a larger application package.

---

## GitHub Pages Setup

To enable the live report:

1. Go to **repository Settings** → **Pages**
2. Under **Source**, select:
   - Branch: `main`
   - Folder: `/ (root)`
3. Click **Save**
4. GitHub will build and publish; the URL will be:
   `https://<your-username>.github.io/BVFD-RoadSafety/`

> **Note:** GitHub Pages for private repositories requires a **GitHub Pro, Team, or Enterprise** account. With a free account, the repository must be public for Pages to function.

---

## Local Development

```bash
# Clone repository
git clone https://github.com/<username>/BVFD-RoadSafety.git
cd BVFD-RoadSafety

# Install Python dependencies
pip install pandas openpyxl

# Install Node dependencies
npm install -g docx

# Place raw data (not included in repo)
cp /path/to/TOTAL_INCIDENTS_BVFD.xlsx .

# Run analysis
python scripts/analyze_incidents.py

# Regenerate Word document
node scripts/build_word_doc.js

# View report (no server needed)
open index.html
```

---

*Maintained by JCV · Berlin Volunteer Fire Department · May 2026*
