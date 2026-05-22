# Changelog

All notable changes to this project are documented here.
Format follows [Keep a Changelog](https://keepachangelog.com/en/1.0.0/).

---

## [1.0.0] — 2026-05-22

**Initial release — full analysis system, interactive report, and grant documentation.**

### Added

#### Data analysis pipeline (`scripts/analyze_incidents.py`)
- Loaded 1,952 incident records from BVFD NFIRS/CAD Excel export
- Loaded 1,818 apparatus dispatch records from apparatus sheet
- Implemented 15-pattern regex highway classification covering I-89, Paine Turnpike, Airport Road, Berlin Mall Road, US/VT Route 302, VT Route 62, US Route 2, VT Route 14
- Implemented road-type sub-classification (8 corridor labels)
- Implemented traffic-critical classification using 8 NFIRS codes (322, 324, 323, 352, 463, 131, 132, 460)
- Left-joined apparatus records to highway incident DataFrame on IncidentNumber
- Derived Year, Month, Hour fields from date/time columns
- Computed critical exposure rates per apparatus unit
- Exported full aggregated output to `data/aggregated/summary_stats.json`

#### Interactive HTML report (`index.html`)
- 5-tab navigation: Overview, Corridors, Time Analysis, Apparatus, Incident Map
- Overview tab: 6 stat cards, dual-axis year trend chart (Chart.js), incident type bar chart, monthly distribution
- Corridors tab: horizontal bar charts (all calls vs. critical), critical rate percentage chart, 7-row corridor detail table with risk badges
- Time Analysis tab: 24-hour exposure chart, monthly line chart, time-window risk table, 4 insight boxes
- Apparatus tab: grouped 3-series bar chart, critical rate bar chart, unit detail table with inline bar indicators
- Incident Map tab: Leaflet.js map with 861 GPS-verified incident markers, 3-button filter (all / critical-only / I-89-only), corridor-color popup labels
- All chart data and map points embedded inline (no external data file dependency)
- Responsive layout — adapts to mobile and tablet viewports
- Dark mode aware — uses CSS variables throughout
- Print-compatible CSS

#### Word document generator (`scripts/build_word_doc.js`)
- 28-page grant foundation paper generated programmatically via Node.js `docx` library
- Branded header (BVFD identity line) and footer (page numbers + confidentiality notice)
- 7 sections: Executive Summary, National Context, Data Methodology, Findings, Apparatus Analysis, Risk Quantification, Grant Justification
- 4 formatted data tables: annual trend, corridor risk profile, derived metrics, apparatus exposure
- US Letter page size (12,240 × 15,840 DXA) with 1-inch margins
- Styled headings with BVFD navy color (#1F3A6E) and bottom border decorators
- Numbered and bulleted list content using `LevelFormat` (no Unicode characters)

#### Repository documentation
- `README.md` — project overview, key findings, repo structure, quick start, author credits
- `docs/METHODOLOGY.md` — full classification logic, code snippets, limitation analysis
- `docs/DATA_DICTIONARY.md` — all field definitions, NFIRS code reference, apparatus labels, aggregated output schema, data exclusion policy
- `docs/ARCHITECTURE.md` — system diagram, technology stack, file-by-file reference, design decisions, GitHub Pages setup
- `docs/CHANGELOG.md` — this file
- `scripts/README.md` — dependency list, execution order, expected outputs, troubleshooting
- `data/README.md` — data exclusion rationale, schema reference, access instructions

#### Repository configuration
- `.gitignore` — excludes `*.xlsx`, `*.xls`, `*.csv`, raw data directories, Python artifacts, Node modules, OS files
- `LICENSE` — All Rights Reserved, JCV / Berlin Volunteer Fire Department

---

## Development Notes

### Data validation checkpoints

During development, the following checks were performed to validate classification accuracy:

| Check | Expected | Result |
|-------|----------|--------|
| Total records loaded | 1,952 | ✓ 1,952 |
| Highway incidents (regex) | ~40–50% of total | ✓ 861 (44.1%) |
| Traffic-critical incidents | Subset of highway | ✓ 290 (33.7% of highway) |
| Apparatus records | 1,818 | ✓ 1,818 |
| Highway apparatus matches | < 1,818 | ✓ 798 matched |
| Coordinate range (lat) | 43.4–44.5 | ✓ 43.47–44.44 |
| Coordinate range (lon) | −73.2 to −72.4 | ✓ −73.17 to −72.39 |
| Year range | 2020–2025 | ✓ 2020–2025 |

### Key iteration notes

**Highway classification v1 (discarded):** Initial approach attempted to classify using `IncidentType` codes only (322, 324, etc.). This was discarded because it under-counted highway exposure — EMS calls and alarm responses on I-89 are genuine highway exposure events not captured by MVA codes alone.

**Highway classification v2 (adopted):** Address-based regex matching against known ≥45 mph corridors. This captures all call types on high-speed roads, correctly representing total exposure volume.

**Apparatus join approach:** A left join (not inner join) was deliberately chosen to preserve all highway incidents in incident-level analysis, even those with no apparatus match. Inner join would have artificially reduced the highway incident count.

**Map point optimization:** Full incident records would have embedded 861 × 5 fields = 4,305 data points as JSON. Road type labels were abbreviated to 4 characters (`I-89`, `Pain`, `Airp`, `Berl`, `US/V`, `VT R`, `US R`, `Othe`) and latitude/longitude rounded to 5 decimal places (~1 meter precision), reducing embedded data size by ~40% with no meaningful loss of geographic accuracy.

---

## Planned Future Work

- [ ] Year-over-year filter on corridor and apparatus charts (interactive year selector)
- [ ] Export individual tab data as CSV from the HTML report
- [ ] Add VT Agency of Transportation (VTrans) AADT (annual average daily traffic) overlay to corridor risk table
- [ ] Apparatus-by-year breakdown chart (is exposure increasing per unit over time?)
- [ ] Mutual aid incident tagging (identify calls where BVFD assisted outside Berlin)
- [ ] Automated data refresh — script to update `summary_stats.json` when new NFIRS export is added

---

*Maintained by JCV · Berlin Volunteer Fire Department*
