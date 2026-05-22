"""
analyze_incidents.py
====================
BVFD Firefighter Roadway Safety — Incident Analysis Pipeline

Processes raw BVFD NFIRS/CAD incident records to identify and quantify
firefighter exposure on high-speed road corridors (≥45 mph).

Outputs:
    data/aggregated/summary_stats.json — Pre-computed aggregated statistics
    used by index.html for chart rendering and map visualization.

Requirements:
    pip install pandas openpyxl

Usage:
    python scripts/analyze_incidents.py

    Raw data file must exist at: TOTAL_INCIDENTS_BVFD.xlsx (project root)
    This file is NOT included in the repository. See data/README.md.

Author:     JCV / Berlin Volunteer Fire Department
Created:    May 2026
License:    All Rights Reserved — see LICENSE
"""

import re
import json
import os
import sys
from pathlib import Path

try:
    import pandas as pd
except ImportError:
    sys.exit("ERROR: pandas not installed. Run: pip install pandas openpyxl")


# ─── CONFIGURATION ────────────────────────────────────────────────────────────

# Path to raw data file (not in repo — must be provided locally)
DATA_FILE = Path(__file__).parent.parent / "TOTAL_INCIDENTS_BVFD.xlsx"

# Output path for aggregated stats
OUTPUT_FILE = Path(__file__).parent.parent / "data" / "aggregated" / "summary_stats.json"

# Sheet names in the Excel file
SHEET_INCIDENTS  = "TOTAL INCIDENTS BVFD"
SHEET_APPARATUS  = "apparatus"


# ─── HIGHWAY CLASSIFICATION PATTERNS ──────────────────────────────────────────
# All roads with posted speed limits ≥ 45 mph in the BVFD coverage area.
# Patterns are applied to uppercased address strings.
# See docs/METHODOLOGY.md §4 for full rationale.

HIGH_SPEED_PATTERNS = [
    r'I-89',                            # Interstate 89 (65–70 mph)
    r'I-91',                            # Interstate 91 (65–70 mph)
    r'I-93',                            # Interstate 93 (65–70 mph)
    r'US.?RT?\s*2\b',                   # US Route 2
    r'US.?ROUTE?\s*2\b',
    r'US\s*2\s*RT',
    r'US.?RT?\s*302',                   # US Route 302
    r'US.?ROUTE?\s*302',
    r'VT.?RT?\s*302',                   # VT Route 302
    r'RT\s*302',
    r'VT.?RT?\s*62',                    # VT Route 62
    r'VT.?RT?\s*14\b',                  # VT Route 14
    r'PAINE.?TPKE',                     # Paine Turnpike
    r'PAINE.?TURNPIKE',
    r'BERLIN.?MALL\s*RD',              # Berlin Mall Road
    r'AIRPORT\s*R[DO]',                # Airport Road
    r'MM\s*\d+',                        # Mile markers (always highway)
    r'MILE\s*MARKER',
]


# ─── TRAFFIC-CRITICAL NFIRS CODES ─────────────────────────────────────────────
# Incident types that require firefighters to operate in or adjacent to
# active traffic lanes. See docs/METHODOLOGY.md §5.

CRITICAL_NFIRS_CODES = [
    '322',  # Motor vehicle accident with injuries
    '324',  # Motor vehicle accident with no injuries
    '323',  # Motor vehicle/pedestrian accident
    '352',  # Extrication of victim(s) from vehicle
    '463',  # Vehicle accident, general cleanup
    '131',  # Passenger vehicle fire
    '132',  # Road freight or transport vehicle fire
    '460',  # Accident, potential accident, other
]

# Injury-level subset (highest individual risk)
INJURY_NFIRS_CODES = ['322', '323', '352']

CRITICAL_PATTERN = '|'.join(CRITICAL_NFIRS_CODES)
INJURY_PATTERN   = '|'.join(INJURY_NFIRS_CODES)


# ─── APPARATUS LABELS ─────────────────────────────────────────────────────────

APPARATUS_LABELS = {
    'R1': 'Rescue 1',
    'E1': 'Engine 1',
    'E2': 'Engine 2',
    'E3': 'Engine 3',
    'U1': 'Utility 1',
    'U2': 'Utility 2',
}


# ─── ROAD-TYPE ABBREVIATIONS FOR MAP POINTS ───────────────────────────────────
# 4-character abbreviations used in minified map point JSON to reduce file size.

ROAD_ABBREV = {
    'I-89 Interstate': 'I-89',
    'US Route 2':      'US R',
    'US/VT Route 302': 'US/V',
    'VT Route 62':     'VT R',
    'VT Route 14':     'VT14',
    'Paine Turnpike':  'Pain',
    'Airport Road':    'Airp',
    'Berlin Mall Road':'Berl',
    'Other Highway':   'Othe',
}


# ─── CLASSIFICATION FUNCTIONS ─────────────────────────────────────────────────

def is_high_speed(address: str) -> bool:
    """
    Return True if the address string matches a known high-speed corridor.

    Applies case normalization before matching. Matches any of the patterns
    in HIGH_SPEED_PATTERNS. A single match is sufficient to classify.

    Args:
        address: Raw address string from CAD export. May contain formatting
                 artifacts (_x000D_\\n) — these are handled by .upper() and
                 do not affect pattern matching.

    Returns:
        bool: True if address matches a ≥45 mph corridor, False otherwise.
              Returns False for null/non-string values.
    """
    if not isinstance(address, str):
        return False
    a = address.upper()
    return any(re.search(p, a) for p in HIGH_SPEED_PATTERNS)


def classify_road_type(address: str) -> str:
    """
    Return the specific corridor label for a highway incident address.

    Called only on records already classified as highway (is_high_speed=True).
    Matches are evaluated in priority order — I-89 takes precedence over
    generic patterns.

    Args:
        address: Raw address string from CAD export.

    Returns:
        str: Corridor label. One of: 'I-89 Interstate', 'US Route 2',
             'US/VT Route 302', 'VT Route 62', 'VT Route 14',
             'Paine Turnpike', 'Airport Road', 'Berlin Mall Road',
             'Other Highway'.
    """
    if not isinstance(address, str):
        return 'Other Highway'
    a = address.upper()

    if re.search(r'I-89|MM\s*\d+|MILE\s*MARKER', a): return 'I-89 Interstate'
    if re.search(r'US.?R[TO]?\s*2\b|US\s*2\s*RT', a): return 'US Route 2'
    if re.search(r'US.?R[TO]?\s*302|VT.?R[TO]?\s*302|RT\s*302', a): return 'US/VT Route 302'
    if re.search(r'VT.?R[TO]?\s*62', a):  return 'VT Route 62'
    if re.search(r'VT.?R[TO]?\s*14\b', a): return 'VT Route 14'
    if re.search(r'PAINE.?TPKE|PAINE.?TURNPIKE', a): return 'Paine Turnpike'
    if re.search(r'AIRPORT\s*R[DO]', a):  return 'Airport Road'
    if re.search(r'BERLIN.?MALL', a):     return 'Berlin Mall Road'
    return 'Other Highway'


# ─── MAIN ANALYSIS ────────────────────────────────────────────────────────────

def load_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Load and validate both sheets from the Excel source file.

    Returns:
        tuple: (incidents_df, apparatus_df)

    Raises:
        SystemExit: If the source file does not exist.
    """
    if not DATA_FILE.exists():
        sys.exit(
            f"ERROR: Source data file not found at {DATA_FILE}\n"
            "This file is not included in the repository.\n"
            "See data/README.md for access instructions."
        )

    print(f"Loading data from {DATA_FILE.name}...")

    df_incidents  = pd.read_excel(DATA_FILE, sheet_name=SHEET_INCIDENTS)
    df_apparatus  = pd.read_excel(DATA_FILE, sheet_name=SHEET_APPARATUS)

    print(f"  Sheet 1 (incidents):  {len(df_incidents):,} records")
    print(f"  Sheet 2 (apparatus):  {len(df_apparatus):,} records")

    return df_incidents, df_apparatus


def prepare_incidents(df: pd.DataFrame) -> pd.DataFrame:
    """
    Parse date/time fields and add derived temporal columns.

    Args:
        df: Raw incidents DataFrame.

    Returns:
        DataFrame with 'Year', 'Month', 'Hour' columns added.
    """
    df = df.copy()
    df['IncidentDate'] = pd.to_datetime(df['IncidentDate'], errors='coerce')
    df['IncidentTime'] = pd.to_datetime(
        df['IncidentTime'], format='%H:%M:%S', errors='coerce'
    )
    df['Year']  = df['IncidentDate'].dt.year
    df['Month'] = df['IncidentDate'].dt.month
    df['Hour']  = df['IncidentTime'].dt.hour
    return df


def classify_incidents(df: pd.DataFrame) -> pd.DataFrame:
    """
    Apply highway and traffic-critical classification to all incidents.

    Adds columns:
        is_highway (bool)     — True if on a ≥45 mph corridor
        RoadType (str)        — Specific corridor label
        is_critical (bool)    — True if highway + traffic-critical NFIRS code
        is_injury (bool)      — True if injury MVA / extrication

    Args:
        df: Incidents DataFrame with 'Address' and 'IncidentType' columns.

    Returns:
        DataFrame with classification columns added.
    """
    print("\nClassifying incidents...")

    df = df.copy()
    df['is_highway']  = df['Address'].apply(is_high_speed)
    df['RoadType']    = df['Address'].apply(classify_road_type)
    df['is_critical'] = (
        df['is_highway'] &
        df['IncidentType'].str.contains(CRITICAL_PATTERN, na=False)
    )
    df['is_injury'] = (
        df['is_highway'] &
        df['IncidentType'].str.contains(INJURY_PATTERN, na=False)
    )

    print(f"  Total incidents:      {len(df):,}")
    print(f"  Highway incidents:    {df['is_highway'].sum():,} "
          f"({df['is_highway'].mean()*100:.1f}%)")
    print(f"  Traffic-critical:     {df['is_critical'].sum():,} "
          f"({df['is_critical'].sum()/df['is_highway'].sum()*100:.1f}% of highway)")

    return df


def prepare_apparatus(df_app: pd.DataFrame, df_highway: pd.DataFrame) -> pd.DataFrame:
    """
    Rename apparatus columns and join to highway incidents.

    Args:
        df_app:     Raw apparatus DataFrame (columns: 'a', 'Apparatus').
        df_highway: Highway incidents DataFrame.

    Returns:
        Merged DataFrame — apparatus records joined to highway incidents.
        Records with no apparatus match are excluded (inner join on apparatus,
        but all highway incidents are retained via the incident-level df).
    """
    df_app = df_app.copy()
    df_app.columns = ['IncidentNumber', 'Apparatus']

    merged = df_highway.merge(df_app, on='IncidentNumber', how='left')

    print(f"\nApparatus join:")
    print(f"  Highway incidents:    {len(df_highway):,}")
    print(f"  Apparatus records:    {len(df_app):,}")
    print(f"  Matched dispatches:   {merged['Apparatus'].notna().sum():,}")

    return merged


def compute_aggregates(df: pd.DataFrame, merged: pd.DataFrame) -> dict:
    """
    Compute all aggregated statistics for JSON export and HTML report.

    Args:
        df:     Full incidents DataFrame with classification columns.
        merged: Apparatus-joined highway incidents DataFrame.

    Returns:
        dict: Aggregated stats dictionary matching summary_stats.json schema.
    """
    print("\nComputing aggregates...")

    hw  = df[df['is_highway']]
    crt = df[df['is_critical']]

    # ── Core counts ──────────────────────────────────────────────────────────
    stats = {
        'total_incidents':     int(len(df)),
        'highway_incidents':   int(len(hw)),
        'traffic_critical':    int(len(crt)),
        'apparatus_dispatches': int(merged['Apparatus'].notna().sum()),
    }

    # ── By year ───────────────────────────────────────────────────────────────
    stats['by_year']      = {str(k): int(v) for k, v in hw['Year'].value_counts().sort_index().items()}
    stats['crit_by_year'] = {str(k): int(v) for k, v in crt['Year'].value_counts().sort_index().items()}

    # ── By corridor ───────────────────────────────────────────────────────────
    stats['by_road']      = hw['RoadType'].value_counts().to_dict()
    stats['crit_by_road'] = crt['RoadType'].value_counts().to_dict()

    # ── By hour ───────────────────────────────────────────────────────────────
    stats['by_hour']      = {str(k): int(v) for k, v in hw['Hour'].value_counts().sort_index().items()}
    stats['crit_by_hour'] = {str(k): int(v) for k, v in crt['Hour'].value_counts().sort_index().items()}

    # ── By month ──────────────────────────────────────────────────────────────
    stats['by_month'] = {str(k): int(v) for k, v in hw['Month'].value_counts().sort_index().items()}

    # ── Apparatus breakdown ───────────────────────────────────────────────────
    crit_mask   = merged['IncidentType'].str.contains(CRITICAL_PATTERN, na=False)
    injury_mask = merged['IncidentType'].str.contains(INJURY_PATTERN, na=False)

    stats['apparatus_highway']  = merged.groupby('Apparatus').size().to_dict()
    stats['apparatus_critical'] = merged[crit_mask].groupby('Apparatus').size().to_dict()
    stats['apparatus_injury']   = merged[injury_mask].groupby('Apparatus').size().to_dict()

    # ── Incident type distribution (top 15) ───────────────────────────────────
    stats['incident_type_highway'] = hw['IncidentType'].value_counts().head(15).to_dict()

    # ── Map points (minified) ─────────────────────────────────────────────────
    # Only include records with valid coordinates.
    map_df = hw.dropna(subset=['Latitude', 'Longitude']).copy()
    stats['map_points'] = [
        {
            'la': round(float(row.Latitude), 5),
            'lo': round(float(row.Longitude), 5),
            'r':  ROAD_ABBREV.get(row.RoadType, 'Othe'),
            'c':  1 if row.is_critical else 0,
            'y':  int(row.Year),
        }
        for _, row in map_df.iterrows()
    ]

    print(f"  Map points generated: {len(stats['map_points']):,}")
    return stats


def export_json(stats: dict) -> None:
    """
    Write aggregated stats to data/aggregated/summary_stats.json.

    Args:
        stats: Aggregated statistics dictionary.
    """
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(OUTPUT_FILE, 'w') as f:
        json.dump(stats, f, indent=2)
    print(f"\nExported → {OUTPUT_FILE}")
    print(f"File size: {OUTPUT_FILE.stat().st_size / 1024:.1f} KB")


# ─── ENTRY POINT ──────────────────────────────────────────────────────────────

def main():
    print("=" * 60)
    print("BVFD Roadway Safety — Incident Analysis Pipeline")
    print("=" * 60)

    # Load
    df_incidents, df_apparatus = load_data()

    # Prepare
    df_incidents = prepare_incidents(df_incidents)

    # Classify
    df_incidents = classify_incidents(df_incidents)

    # Apparatus join (highway incidents only)
    df_highway = df_incidents[df_incidents['is_highway']].copy()
    merged     = prepare_apparatus(df_apparatus, df_highway)

    # Aggregate
    stats = compute_aggregates(df_incidents, merged)

    # Export
    export_json(stats)

    print("\nDone. Summary:")
    print(f"  Total incidents:     {stats['total_incidents']:,}")
    print(f"  Highway calls:       {stats['highway_incidents']:,} "
          f"({stats['highway_incidents']/stats['total_incidents']*100:.1f}%)")
    print(f"  Traffic-critical:    {stats['traffic_critical']:,}")
    print(f"  Apparatus dispatches:{stats['apparatus_dispatches']:,}")
    print("=" * 60)


if __name__ == '__main__':
    main()
