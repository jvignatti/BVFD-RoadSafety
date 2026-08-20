# BVFD-RoadSafety

**Firefighter Roadway Safety & Apparatus Traffic Exposure Analysis**
Berlin Volunteer Fire Department · Berlin, Vermont · 2020–2025

---

## Overview

This repository contains the complete data analysis system built to support the Berlin Volunteer Fire Department's (BVFD) roadway safety grant application. It documents — in full technical detail — how 1,952 incident records were processed, classified, and visualized to quantify firefighter exposure on high-speed corridors across a six-year period.

The system produces two primary outputs:

| Output | Description |
|--------|-------------|
| [`index.html`](./index.html) | Interactive 5-tab data report with live maps, charts, and corridor tables |
| [`BVFD_Highway_Safety_Grant_Foundation.docx`](./docs/outputs/) | 28-page grant foundation paper with narrative, tables, and methodology |

**Live report →** [View on GitHub Pages](https://jvignatti.github.io/BVFD-RoadSafety/)
*(Requires GitHub Pages to be enabled in repository Settings → Pages → Deploy from branch: `main`, folder: `/root`)*

---

## Key Findings at a Glance

| Metric | Value |
|--------|-------|
| Total incidents analyzed | 1,952 |
| Highway / high-speed calls (≥45 mph) | **861 (44.1%)** |
| Traffic-critical incidents | **290** |
| Apparatus dispatches to highway scenes | **798** |
| Growth in traffic-critical calls (2020–2024) | **+156%** |
| I-89 traffic-critical rate | **66.0%** |
| Utility truck critical exposure rate (U1/U2) | **61–63%** |
| Peak exposure hour | **16:00 (4 PM)** |

---

## Repository Structure

```
BVFD-RoadSafety/
│
├── index.html                        # Interactive HTML report (GitHub Pages entry point)
│
├── docs/
│   ├── METHODOLOGY.md                # Full analysis methodology — classification logic,
│   │                                 # exposure definitions, statistical approach
│   ├── DATA_DICTIONARY.md            # Field definitions, NFIRS codes, corridor schema
│   ├── ARCHITECTURE.md               # System design — tools, pipeline, build process
│   └── CHANGELOG.md                  # Version history and commit narrative
│
├── scripts/
│   ├── analyze_incidents.py          # Python analysis pipeline (pandas-based)
│   ├── build_word_doc.js             # Node.js Word document generator (docx library)
│   └── README.md                     # Script usage, dependencies, execution order
│
├── data/
│   ├── README.md                     # Data schema and exclusion policy
│   └── aggregated/
│       └── summary_stats.json        # Pre-computed aggregated outputs (no raw PII)
│
├── LICENSE                           # All Rights Reserved — JCV / BVFD
├── .gitignore                        # Excludes all raw data files
└── README.md                         # This file
```

---

## How to Use This Repository

### View the live report
GitHub Pages serves `index.html` directly. No installation required.
→ Enable via: **Settings → Pages → Branch: main / Folder: / (root)**

### Run the analysis locally

**Requirements:**
- Python 3.9+
- Node.js 18+

**Python dependencies:**
```bash
pip install pandas openpyxl
```

**Node dependencies:**
```bash
npm install -g docx
```

**Execution order:**
```bash
# Step 1 — Run incident analysis (requires raw data file, not included)
python scripts/analyze_incidents.py

# Step 2 — Regenerate Word document
node scripts/build_word_doc.js

# Step 3 — Open the interactive report
open index.html
```

> **Note:** Raw incident data (`TOTAL_INCIDENTS_BVFD.xlsx`) is excluded from this repository for data governance reasons. See [`data/README.md`](./data/README.md) for the data schema and field definitions. Authorized BVFD personnel may obtain the source file from the department's CAD/NFIRS export system.

---

## Documentation Index

| Document | Purpose |
|----------|---------|
| [METHODOLOGY.md](./docs/METHODOLOGY.md) | How incidents were classified, filtered, and measured |
| [DATA_DICTIONARY.md](./docs/DATA_DICTIONARY.md) | Every field, code, and classification definition |
| [ARCHITECTURE.md](./docs/ARCHITECTURE.md) | Technical build — tools, libraries, design decisions |
| [CHANGELOG.md](./docs/CHANGELOG.md) | Development history and version notes |
| [scripts/README.md](./scripts/README.md) | How to run the analysis pipeline end-to-end |

---

## Authors & Attribution

| Role | Credit |
|------|--------|
| Analysis, development & documentation | **JCV** |
| Organization | **Berlin Volunteer Fire Department (BVFD)**, Berlin, Vermont |
| Data source | BVFD NFIRS/CAD records, 2020–2025 |

---

## License

© 2026 JCV — Berlin Volunteer Fire Department. **All Rights Reserved.**
See [`LICENSE`](./LICENSE) for full terms. Unauthorized use, reproduction, or distribution is prohibited.
