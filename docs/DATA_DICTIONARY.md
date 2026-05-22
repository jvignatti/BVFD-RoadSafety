# Data Dictionary

**BVFD-RoadSafety · Data Field Reference**
JCV / Berlin Volunteer Fire Department · May 2026

---

## Source File

`TOTAL_INCIDENTS_BVFD.xlsx` — not included in repository (see exclusion policy below).
Two sheets: `TOTAL INCIDENTS BVFD` and `apparatus`.

---

## Sheet 1: TOTAL INCIDENTS BVFD

| Field | Type | Description | Example |
|-------|------|-------------|---------|
| `IncidentNumber` | String | Unique incident identifier. Format: `YYYY-NNN`. Primary join key with apparatus sheet. | `2024-142` |
| `IncidentDate` | Date | Date the incident was dispatched. Used to derive Year and Month for temporal analysis. | `2024-03-15` |
| `IncidentTime` | Time | Time of dispatch in `HH:MM:SS` format. Used to derive Hour (0–23). Null values excluded from hourly analysis. | `14:32:00` |
| `IncidentType` | String | NFIRS incident type code and description. Used for traffic-critical classification. See NFIRS Code Reference below. | `322 - Motor vehicle accident with injuries` |
| `Address` | String | Full address string from CAD export. May contain `_x000D_\n` formatting artifacts. Used for highway classification via regex. | `1075 Airport Road\nBerlin VT 05602` |
| `Latitude` | Float | GPS latitude from CAD. Used for map visualization. Valid range: ~43.4–44.5 (central Vermont). | `44.20516` |
| `Longitude` | Float | GPS longitude from CAD. Used for map visualization. Valid range: ~−73.2 to −72.4. | `−72.56055` |
| `Patients` | Integer | Number of patients documented at the incident. Used for injury analysis cross-check. | `2` |
| `Exposures` | Integer | Number of exposures recorded. Not used in primary classification (all highway dispatches treated as exposures). | `1` |

### Derived fields (added during analysis)

| Derived Field | Type | Logic |
|---------------|------|-------|
| `is_highway` | Boolean | True if `Address` matches any high-speed corridor pattern (≥45 mph). See Methodology §4. |
| `RoadType` | String | Specific corridor label: `I-89 Interstate`, `Paine Turnpike`, `Airport Road`, `Berlin Mall Road`, `US/VT Route 302`, `VT Route 62`, `US Route 2`, `VT Route 14`, `Other Highway`. |
| `is_critical` | Boolean | True if `is_highway` is True AND `IncidentType` contains a traffic-critical NFIRS code. See Methodology §5. |
| `Year` | Integer | Extracted from `IncidentDate`. Range: 2020–2025. |
| `Month` | Integer | Extracted from `IncidentDate`. Range: 1–12. |
| `Hour` | Integer | Extracted from `IncidentTime`. Range: 0–23. Null if time unparseable. |

---

## Sheet 2: apparatus

| Field | Original Column | Type | Description | Example |
|-------|----------------|------|-------------|---------|
| `IncidentNumber` | `a` | String | Incident identifier. Foreign key linking to Sheet 1. One row per apparatus per incident. | `2024-142` |
| `Apparatus` | `Apparatus` | String | Unit identifier code. See apparatus reference table below. | `R1` |

> **Note:** Column `a` is renamed to `IncidentNumber` during import to match Sheet 1 join key.

### Apparatus reference

| Unit ID | Full Name | Role | Highway Dispatches (2020–2025) |
|---------|-----------|------|-------------------------------|
| `R1` | Rescue 1 | Heavy rescue, primary EMS/MVA response | 375 |
| `U1` | Utility 1 | Support, traffic control, command | 243 |
| `E3` | Engine 3 | Structural suppression | 105 |
| `U2` | Utility 2 | Support, traffic control | 57 |
| `E1` | Engine 1 | Structural suppression | 18 |
| `E2` | Engine 2 | Structural suppression | 0 (no highway records) |

---

## NFIRS Code Reference

All incident types in the dataset use NFIRS (National Fire Incident Reporting System) codes. The following codes appear in the highway incident subset:

### Traffic-critical codes (used in critical classification)

| Code | Description | Count on Highway |
|------|-------------|-----------------|
| 324 | Motor vehicle accident with no injuries | 157 |
| 322 | Motor vehicle accident with injuries | 77 |
| 463 | Vehicle accident, general cleanup | 29 |
| 131 | Passenger vehicle fire | 14 |
| 352 | Extrication of victim(s) from vehicle | 7 |
| 460 | Accident, potential accident, other | 2 |
| 323 | Motor vehicle/pedestrian accident | 2 |
| 132 | Road freight or transport vehicle fire | 2 |

### Other highway codes (not traffic-critical)

| Code | Description | Count on Highway |
|------|-------------|-----------------|
| 321 | EMS call, excluding vehicle accident with injury | 133 |
| 611 | Dispatched & cancelled en route | 84 |
| 311 | Medical assist, assist EMS crew | 41 |
| 745 | Alarm system activation, no fire — unintentional | 39 |
| 733 | Smoke detector activation due to malfunction | 32 |
| 735 | Alarm system sounded due to malfunction | 27 |
| 651 | Smoke scare, odor of smoke | 19 |
| 622 | No incident found on arrival at dispatch address | 16 |
| 743 | Smoke detector activation, no fire — unintentional | 16 |
| 551 | Assist police or other governmental agency | 9 |
| *others* | Various (fire, hazmat, service calls) | ~40 |

---

## Aggregated Output Schema

`data/aggregated/summary_stats.json` contains pre-computed outputs used by the HTML report. Schema:

```json
{
  "total_incidents": 1952,
  "highway_incidents": 861,
  "traffic_critical": 290,
  "apparatus_dispatches": 798,
  "by_year": { "2020": 104, "2021": 171, ... },
  "crit_by_year": { "2020": 25, "2021": 33, ... },
  "by_road": { "I-89 Interstate": 212, ... },
  "crit_by_road": { "I-89 Interstate": 140, ... },
  "by_hour": { "0": 19, "1": 14, ... },
  "crit_by_hour": { "0": 5, "1": 3, ... },
  "by_month": { "1": 93, "2": 92, ... },
  "apparatus_highway": { "R1": 375, "U1": 243, ... },
  "apparatus_critical": { "R1": 218, "U1": 150, ... },
  "apparatus_injury": { "R1": 70, "U1": 47, ... },
  "map_points": [
    { "la": 44.15959, "lo": -72.58381, "r": "I-89", "c": 1, "y": 2025 },
    ...
  ]
}
```

### Map point schema

| Key | Type | Description |
|-----|------|-------------|
| `la` | Float | Latitude (5 decimal places) |
| `lo` | Float | Longitude (5 decimal places) |
| `r` | String | Road type abbreviation (4 chars): `I-89`, `Pain`, `Airp`, `Berl`, `US/V`, `VT R`, `US R`, `Othe` |
| `c` | Integer | `1` = traffic-critical, `0` = other highway |
| `y` | Integer | Incident year (2020–2025) |

---

## Data Exclusion Policy

The raw source file (`TOTAL_INCIDENTS_BVFD.xlsx`) is **excluded from this repository** under the following rationale:

1. **Operational security:** Incident addresses and GPS coordinates reveal response patterns that could be sensitive if broadly published.
2. **Data governance:** BVFD incident records are department property and are not approved for public distribution.
3. **Privacy:** Patient count fields and incident details relate to real events involving real people in Berlin, Vermont.

What IS included:
- Aggregated counts by year, month, hour, corridor, and apparatus (no individual incident detail)
- GPS coordinates embedded in `index.html` and `summary_stats.json` represent approximate corridor locations, not precise scene addresses
- All NFIRS codes are standard public codes; no patient or responder PII is included

Authorized BVFD personnel may reproduce the full analysis by obtaining the source Excel from the department's NFIRS/CAD export and placing it in the project root as `TOTAL_INCIDENTS_BVFD.xlsx`.

---

*Maintained by JCV · Berlin Volunteer Fire Department · May 2026*
