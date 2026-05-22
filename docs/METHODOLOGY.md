# Methodology

**BVFD Firefighter Roadway Safety Analysis**
Version 1.0 · May 2026 · JCV / Berlin Volunteer Fire Department

---

## Table of Contents

1. [Research Objective](#1-research-objective)
2. [Data Source](#2-data-source)
3. [Data Preparation](#3-data-preparation)
4. [Highway Classification](#4-highway-classification)
5. [Traffic-Critical Classification](#5-traffic-critical-classification)
6. [Apparatus Exposure Analysis](#6-apparatus-exposure-analysis)
7. [Temporal Analysis](#7-temporal-analysis)
8. [Derived Metrics](#8-derived-metrics)
9. [Limitations and Caveats](#9-limitations-and-caveats)
10. [Reproducibility](#10-reproducibility)

---

## 1. Research Objective

The primary objective of this analysis is to **quantify firefighter exposure risk on high-speed roadway corridors** in Berlin, Vermont, using verified incident dispatch records from 2020–2025.

Specifically, the analysis answers:

- What proportion of BVFD responses occur on high-speed corridors (≥45 mph)?
- Of those, how many involve conditions that directly expose firefighters to live traffic (traffic-critical incidents)?
- Which apparatus units carry the highest cumulative traffic exposure?
- When (time of day, month, season) does exposure peak?
- Which specific corridors present the highest risk concentration?

These findings directly support grant applications targeting firefighter roadway safety equipment, training, and apparatus upgrades.

---

## 2. Data Source

### Primary dataset
- **File:** `TOTAL_INCIDENTS_BVFD.xlsx` (not included in repository — see [`data/README.md`](../data/README.md))
- **Sheet 1:** `TOTAL INCIDENTS BVFD` — 1,952 incident records
- **Sheet 2:** `apparatus` — 1,818 apparatus dispatch records
- **Period:** January 1, 2020 – December 31, 2025
- **Origin:** BVFD Computer-Aided Dispatch (CAD) and National Fire Incident Reporting System (NFIRS) export

### Data completeness
All 1,952 records in the primary sheet were included in analysis. Records were not filtered by completion status. Apparatus records were cross-referenced by `IncidentNumber` key; incidents with no apparatus match were retained in the incident-level analysis but excluded from apparatus-level calculations.

---

## 3. Data Preparation

### Address cleaning
Incident addresses contain formatting artifacts from the CAD export (`_x000D_\n` line breaks, inconsistent capitalization, mixed abbreviations). The analysis applies **case normalization (`.upper()`)** before any pattern matching. No address records were manually edited.

### Date/time parsing
- `IncidentDate` parsed with `pandas.to_datetime()` to extract year and month
- `IncidentTime` parsed with `format='%H:%M:%S'` and `errors='coerce'` to extract hour; records with unparseable times are excluded from hourly analysis only
- No timezone conversion applied (all records assumed local Vermont time)

### Coordinate validation
- `Latitude` and `Longitude` fields used as-is from CAD export
- Records with null coordinates are excluded from map visualization but retained in all other analyses
- Coordinate range for valid records: Lat 43.47–44.44, Lon −73.17 to −72.39 (consistent with central Vermont geography)

---

## 4. Highway Classification

### Definition
An incident is classified as occurring on a **high-speed corridor** if its address matches a road with a posted speed limit of ≥45 mph. Classification is address-based using regex pattern matching — not NFIRS incident type.

**Rationale:** Any call on a high-speed road creates secondary-collision exposure regardless of incident type. A medical call on I-89 carries the same exposure risk as a motor vehicle accident on the same road.

### Classified corridors

| Corridor | Regex Patterns Used | Speed Limit |
|----------|-------------------|-------------|
| I-89 Interstate | `I-89`, `MM\s*\d+`, `MILE\s*MARKER` | 65–70 mph |
| Paine Turnpike | `PAINE.?TPKE`, `PAINE.?TURNPIKE` | 50 mph |
| Airport Road | `AIRPORT\s*R[DO]` | 45–50 mph |
| Berlin Mall Road | `BERLIN.?MALL\s*RD` | 45 mph |
| US Route 302 / VT Route 302 | `US.?R[TO]?\s*302`, `VT.?R[TO]?\s*302`, `RT\s*302` | 45–55 mph |
| VT Route 62 | `VT.?R[TO]?\s*62` | 50 mph |
| US Route 2 | `US.?R[TO]?\s*2\b`, `US\s*2\s*RT` | 45–55 mph |
| VT Route 14 | `VT.?R[TO]?\s*14\b` | 45 mph |

### Implementation

```python
import re

HIGH_SPEED_PATTERNS = [
    r'I-89', r'I-91', r'I-93',
    r'US.?RT?\s*2\b', r'US.?ROUTE?\s*2\b', r'US\s*2\s*RT',
    r'US.?RT?\s*302', r'US.?ROUTE?\s*302',
    r'VT.?RT?\s*302', r'RT\s*302',
    r'VT.?RT?\s*62', r'VT.?RT?\s*14\b',
    r'PAINE.?TPKE', r'PAINE.?TURNPIKE',
    r'BERLIN.?MALL\s*RD',
    r'AIRPORT\s*R[DO]',
    r'MM\s*\d+', r'MILE\s*MARKER',
]

def is_high_speed(address: str) -> bool:
    """Return True if address matches a known ≥45 mph corridor."""
    if not isinstance(address, str):
        return False
    a = address.upper()
    return any(re.search(p, a) for p in HIGH_SPEED_PATTERNS)

df['is_highway'] = df['Address'].apply(is_high_speed)
```

### Road-type sub-classification

Each highway incident is additionally tagged with a specific corridor label for corridor-level analysis:

```python
def road_type(address: str) -> str:
    """Classify highway incident by specific corridor."""
    if not isinstance(address, str):
        return 'Other'
    a = address.upper()
    if re.search(r'I-89|MM\s*\d+|MILE\s*MARKER', a): return 'I-89 Interstate'
    if re.search(r'US.?R[TO]?\s*2\b|US\s*2\s*RT', a):   return 'US Route 2'
    if re.search(r'US.?R[TO]?\s*302|VT.?R[TO]?\s*302|RT\s*302', a): return 'US/VT Route 302'
    if re.search(r'VT.?R[TO]?\s*62', a):                 return 'VT Route 62'
    if re.search(r'VT.?R[TO]?\s*14\b', a):               return 'VT Route 14'
    if re.search(r'PAINE.?TPKE|PAINE.?TURNPIKE', a):     return 'Paine Turnpike'
    if re.search(r'AIRPORT\s*R[DO]', a):                  return 'Airport Road'
    if re.search(r'BERLIN.?MALL', a):                     return 'Berlin Mall Road'
    return 'Other Highway'
```

---

## 5. Traffic-Critical Classification

### Definition
A **traffic-critical** incident is any highway incident assigned one of the following NFIRS codes, indicating that firefighters are likely operating within or immediately adjacent to active traffic lanes:

| NFIRS Code | Description |
|-----------|-------------|
| 322 | Motor vehicle accident with injuries |
| 324 | Motor vehicle accident with no injuries |
| 323 | Motor vehicle / pedestrian accident |
| 352 | Extrication of victim(s) from vehicle |
| 463 | Vehicle accident, general cleanup |
| 131 | Passenger vehicle fire |
| 132 | Road freight or transport vehicle fire |
| 460 | Accident, potential accident, other |

### Implementation

```python
CRITICAL_NFIRS = ['322', '324', '463', '352', '323', '131', '132', '460']
CRITICAL_PATTERN = '|'.join(CRITICAL_NFIRS)

highway_df['is_critical'] = highway_df['IncidentType'].str.contains(
    CRITICAL_PATTERN, na=False
)
```

### Rationale for code selection
These codes were selected because they represent scenes where:
1. Vehicle wreckage or debris is present in a travel lane
2. Patient care requires personnel to work in proximity to passing vehicles
3. Fire suppression or cleanup requires extended on-scene time in traffic
4. Extrication requires equipment deployment that occupies lane space

Excluded from this tier: EMS calls (321), medical assists (311), cancelled responses (611), alarm activations (745, 733), and hazmat investigations — these occur on highway addresses but do not necessarily require active traffic lane operations.

---

## 6. Apparatus Exposure Analysis

### Data join
The apparatus sheet (`Sheet 2`) was imported with columns renamed to `['IncidentNumber', 'Apparatus']`. It was left-joined to the highway incident DataFrame on `IncidentNumber`:

```python
df2.columns = ['IncidentNumber', 'Apparatus']
merged = highway_df.merge(df2, on='IncidentNumber', how='left')
```

A left join is used to retain all highway incidents, including those with no apparatus record (e.g., cancelled calls where apparatus was not formally logged to the incident).

### Exposure definitions

| Metric | Definition |
|--------|-----------|
| Highway dispatches | Any apparatus dispatch record joined to a highway incident |
| Traffic-critical dispatches | Apparatus dispatches to incidents meeting traffic-critical classification |
| Injury MVA dispatches | Apparatus dispatches to incidents with NFIRS codes 322, 323, or 352 |
| Critical exposure rate | `traffic_critical_dispatches / total_highway_dispatches` × 100 |

### Apparatus labels

| Unit ID | Label | Role |
|---------|-------|------|
| R1 | Rescue 1 | Heavy rescue, primary EMS/MVA unit |
| E1 | Engine 1 | Structural suppression |
| E2 | Engine 2 | Structural suppression |
| E3 | Engine 3 | Structural suppression |
| U1 | Utility 1 | Support, traffic control, command |
| U2 | Utility 2 | Support, traffic control |

---

## 7. Temporal Analysis

### Hour of day
`IncidentTime` is parsed to extract the integer hour (0–23). Each incident is assigned to its dispatch hour. Incidents with null or unparseable times are excluded from hourly counts.

### Month
`IncidentDate` is parsed to extract the month (1–12). All 1,952 records have valid dates.

### Year
Year is extracted from `IncidentDate`. The dataset spans calendar years 2020–2025 inclusive.

### Seasonality note
Vermont's winter season (December–March) corresponds to peak highway incident months. This is consistent with VTRANS road condition data showing highest ice/snow event frequency during these months.

---

## 8. Derived Metrics

The following metrics are calculated from base counts and reported in the grant foundation paper:

| Metric | Formula |
|--------|---------|
| Highway call share | `highway_incidents / total_incidents × 100` |
| Traffic-critical rate (by corridor) | `crit_calls_on_corridor / all_calls_on_corridor × 100` |
| Avg days between critical calls | `(365.25 × years) / total_critical_calls` |
| Avg highway dispatches per year | `total_highway_dispatches / 6` |
| Growth rate (2020→2024) | `(crit_2024 - crit_2020) / crit_2020 × 100` |

---

## 9. Limitations and Caveats

### Address-based classification
Highway classification relies on address strings from CAD export. Incidents with non-standard address entries, partial addresses, or GPS-only records may be misclassified. The regex approach is deliberately broad to minimize false negatives (missed highway calls) at the cost of potential false positives.

### Apparatus matching
Not all incidents have apparatus records in Sheet 2. Cancelled calls and mutual aid responses may have incomplete apparatus logging. The 798 matched apparatus-highway records represent confirmed dispatches, not total fleet activity.

### Coordinate clustering
Many incidents share identical coordinates (same address, multiple calls). This is expected — addresses like "Airport Road" or "1075 Airport Road" map to the same GPS point across multiple calls. The map visualization clusters these naturally.

### Traffic-critical under-counts
The traffic-critical classification is conservative. It captures only explicitly coded MVA/fire/extrication calls. Incidents coded as "EMS call" (321) or "medical assist" (311) that occur on I-89 are not counted as traffic-critical even though they may involve active lane operations.

### No severity weighting
All traffic-critical incidents are weighted equally regardless of incident complexity, lane closure duration, or patient count. A single-vehicle minor MVA and a multi-vehicle injury crash with extrication count equally in the critical incident total.

---

## 10. Reproducibility

To reproduce this analysis from scratch:

1. Obtain `TOTAL_INCIDENTS_BVFD.xlsx` from BVFD's NFIRS/CAD system
2. Place it in the project root (it is gitignored and will not be committed)
3. Run `python scripts/analyze_incidents.py`
4. Compare output to `data/aggregated/summary_stats.json`

All random seeds, regex patterns, join keys, and classification logic are fully defined in this document and in `scripts/analyze_incidents.py`. No manual data editing was performed at any stage.

---

*Document maintained by JCV · Berlin Volunteer Fire Department · Last updated May 2026*
