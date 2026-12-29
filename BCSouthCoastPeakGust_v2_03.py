#!/usr/bin/env python3
"""
British Columbia peak-gust downloader and directional summary for four regions.

Version 2.03. One daily winner per station. ECCC daily maximum, then reported
SWOB or METAR/SPECI gust, then the strongest usable two-minute wind times the station's
speed-adjusted directional factor. Summaries include completed Pacific days only (UTC-7).
Run directly on the desktop, or use github_gusts.py on GitHub Actions.
Keep the example workbook and existing season files beside this script.
The daily archive location is configured below.

Required third-party packages:
  requests
  beautifulsoup4
  openpyxl
  matplotlib (for the PNG)
"""

from __future__ import annotations

import calendar
import csv
import re
import sys
import time
from tempfile import NamedTemporaryFile
from copy import copy
from datetime import date, datetime, timedelta, timezone
from collections import Counter
import math
import io
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple

try:
    import requests
    from bs4 import BeautifulSoup
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.cell.cell import MergedCell
    from requests.adapters import HTTPAdapter
    from urllib3.util.retry import Retry
except ImportError as exc:
    missing = getattr(exc, "name", "a required package")
    print(f"Missing Python package: {missing}")
    print("Install dependencies with:")
    print("  pip install requests beautifulsoup4 openpyxl matplotlib")
    sys.exit(1)


# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
import weather_shared as shared
# Laptop only. Change these here or change the defaults once in weather_shared.py.
WEATHER_DATA_DIRECTORY = shared.WEATHER_DIRECTORY
WEATHER_BACKFILL_START = shared.BACKFILL_START  # "2026-01-01", inclusive
UPDATE_WEATHER_ON_START = True
USE_SWOB = True
# Review flags do not change the existing 185.2 km/h threshold or discard data.
# Keys are the four-letter code and exact UTC peak minute.
REVIEW_PEAKS_UTC = {("CWME", "2026-12-19T18:35Z"): "Unusual 99 kt peak. Check sensor history."}
PACIFIC = timezone(timedelta(hours=-7), "Pacific")
DESKTOP_ARCHIVE = Path(
    "/Users/wolfread/Documents/Programming Files/PycharmProjects/"
    "PowerOutageDataDownloads/Daily Peak Gust Table PNG Files"
)
GITHUB_ARCHIVE = "daily-peak-gusts"
IEM_URL = "https://mesonet.agron.iastate.edu/cgi-bin/request/asos.py"
KNOT_KMH = 1.852
# These screens apply to fallbacks only. Published ECCC gusts always win.
MAX_PLAUSIBLE_WIND_KMH = 185.2   # Set to None to disable. Limit set to 100 knots = 185.2 km/h.
WIND_SPIKE_KMH = 35.0
MAX_NEIGHBOUR_MINUTES = 60
# DQ3 only. From the CYXX spreadsheet, in knots throughout the calculation.
REFERENCE_WIND_KT = 20.0
MAX_BASE_GUST_FACTOR = 2.25
MIN_GUST_FACTOR = 1.25
FALLBACK_QC_VERSION = "2.02"


# Current climate IDs first; historical station-thread IDs follow as fallbacks.
# The fallback IDs are useful if this script is later used for an earlier year.
STATIONS: Dict[str, List[str]] = {
    # SOUTH COAST
    "YHE": ["1113542", "1113543"],              # Hope A; 1113543 fallback
    "YXX": ["1100031"],                         # Abbotsford A
    "WMM": ["1106178"],                         # Pitt Meadows CS
    "YVR": ["1108395", "1108447"],              # Vancouver Intl A thread
    "YYJ": ["1018621", "1018620"],              # Victoria Intl A thread
    "WLM": ["1018611", "1018610"],              # Victoria Gonzales
    "YCD": ["1025365"],                         # Nanaimo A (NAVCAN/airport thread)
    "YQQ": ["1021830"],                         # Comox A
    "YPW": ["1046396"],                         # Powell River A
    "WSK": ["10476F0"],                         # Squamish Airport

    # SOUTHERN INTERIOR
    "WLY": ["1114738"],                         # Lytton A
    "YKA": ["1163781", "1163780"],              # Kamloops A; not Kamloops AUT/ZKA
    "YLW": ["1123939", "1123970"],              # Kelowna / Kelowna A airport thread
    "WSL": ["116FRMN"],                         # Salmon Arm CS
    "WPR": ["112FN0M"],                         # Princeton CS
    "WYY": ["1125852"],                         # Osoyoos CS
    "WJV": ["1128582"],                         # Vernon Auto
    "YRV": ["1176745"],                         # Revelstoke A
    "WNM": ["1145M29"],                         # Nelson CS
    "YXC": ["1152105", "1152102"],              # Cranbrook A; newer thread first

    # CENTRAL BC
    "YZT": ["1026271", "1026270"],              # Port Hardy A
    "WME": ["1061458"],                         # Cathedral Point (AUT)
    "BBC": ["1060815"],                         # Bella Bella
    "YBD": ["1060848", "1060841"],              # Bella Coola A
    "YWL": ["1098941", "1098940"],              # Williams Lake A
    "YCP": ["1160902", "1160899"],              # Blue River A
    "YQZ": ["1096629"],                         # Quesnel
    "YXS": ["1096439", "1096450"],              # Prince George

    # NORTHERN BC
    "YZP": ["1057052", "1057050"],              # Sandspit
    "ZMT": ["1054929", "1054920"],              # Masset A
    "YPR": ["1066482"],                         # Prince Rupert
    "YXT": ["1068134", "1068130"],              # Terrace A
    "YYD": ["1077499", "1077500"],              # Smithers
    "YZY": ["1184791"],                         # Mackenzie
    "YCQ": ["1181513", "1181508"],              # Chetwynd A
    "YDQ": ["1182289", "1182285"],              # Dawson Creek A
    "YXJ": ["1183001", "1183000"],              # Fort St. John A
    "YYE": ["1192946", "1192940"],              # Fort Nelson A
    "YDL": ["1192341"],                         # Dease Lake A
}

# Use the three-character Transport Canada codes from the seasonal CSV in all tables.
REGIONS = {
    "SOUTH COAST": ["YHE", "YXX", "WMM", "YVR", "YYJ", "WLM", "YCD", "YQQ", "YPW", "WSK"],
    "SOUTHERN INTERIOR": ["WLY", "YKA", "YLW", "WSL", "WPR", "WYY", "WJV", "YRV", "WNM", "YXC"],
    "CENTRAL BC": ["YZT", "WME", "BBC", "YBD", "YWL", "YCP", "YQZ", "YXS"],
    "NORTHERN BC": ["YZP", "ZMT", "YPR", "YXT", "YYD", "YZY", "YCQ", "YDQ", "YXJ", "YYE", "YDL"],
}
STATION_ORDER = [station for stations in REGIONS.values() for station in stations]
PNG_REGIONS = {
    "SouthernBC": ("SOUTH COAST", "SOUTHERN INTERIOR"),
    "CentralAndNorthBC": ("CENTRAL BC", "NORTHERN BC"),
}

DIRECTION_ORDER = ["N", "NE", "E", "SE", "S", "SW", "W", "NW"]

# ECCC daily directions are in tens of degrees. This assigns each reported
# 10-degree direction to the nearest of the eight compass points. It is exactly
# the requested 5/4/5/4... convention.
DIRECTION_BINS = {
    "N":  {34, 35, 36, 1, 2},
    "NE": {3, 4, 5, 6},
    "E":  {7, 8, 9, 10, 11},
    "SE": {12, 13, 14, 15},
    "S":  {16, 17, 18, 19, 20},
    "SW": {21, 22, 23, 24},
    "W":  {25, 26, 27, 28, 29},
    "NW": {30, 31, 32, 33},
}

ECCC_DAILY_URL = "https://climate.weather.gc.ca/climate_data/daily_data_e.html"
REQUEST_DELAY_SECONDS = 0.30
REFRESH_DAYS = 14

CSV_FIELDS = [
    "Date",
    "Station",
    "ClimateID",
    "GustDir10sDeg",
    "GustDirDeg",
    "DirectionCategory",
    "PeakGust_km_h",
    "DQ", "Source", "ReportUTC", "Gust_kt", "Wind_kt", "GustFactor",
    "ECCCChecked", "METARChecked", "BaseGustFactor", "WindQC", "FallbackQC",
]

# Copied from PowerOutageViewer_Dynamic_v1_4.py. See the viewer's research
# files for the donor bins. Use the maximum wind BEFORE applying the factor.
# SEVEN-YEAR DIRECTIONAL GUST FACTORS — editable station lists, not live fitting.
# IEM routine reports, 13 Dec 2019–12 Dec 2026, fixed PT UTC−7.
# Arithmetic mean of individual gust/sustained ratios; minimum 24 reports/bin.
# Sparse bins borrow nearest qualified compass bins (ties: equal mean).
# See research/gust_factors.csv for donor directions and original means/counts.
# Preserve the original measurements and donor factors for auditing.
# Only the capped GUST_FACTORS below are used in the DQ3 calculation.
# Every station list below has this order: N, NE, E, SE, S, SW, W, NW.
# ============================================================================
GUST_FACTOR_DIRECTIONS = ('N','NE','E','SE','S','SW','W','NW')
GUST_FACTOR_PERIOD = ('2019-12-13','2026-12-12')
ORIGINAL_GUST_FACTORS = {
    'CYHE': [2.297540, 2.397817, 1.638413, 1.559865, 2.113677, 2.036887, 1.933562, 2.197263],
    'CYXX': [1.678516, 1.586724, 1.632815, 1.685683, 1.540277, 1.633645, 1.812123, 1.745319],
    'CWMM': [1.728776, 1.783781, 1.622652, 1.947191, 2.119944, 2.204480, 1.727840, 1.728308],
    'CYVR': [1.541399, 1.622399, 1.495548, 1.528667, 1.633649, 1.796990, 1.403667, 1.460399],
    'CYYJ': [1.722549, 1.561462, 1.654200, 1.575287, 1.660722, 1.628828, 1.595751, 1.609478],
    'CWLM': [1.567569, 1.808519, 1.854365, 1.528886, 1.486875, 1.441093, 1.495053, 1.531311],
    'CYCD': [1.652928, 1.814183, 1.827143, 1.753561, 1.838351, 2.023353, 2.029380, 1.912007],
    'CYQQ': [1.477293, 1.498498, 1.519703, 1.435682, 1.584953, 1.728290, 1.637322, 1.546353],
    'CYPW': [1.882124, 1.804296, 1.804296, 1.792419, 2.192966, 1.879742, 1.566518, 1.882124],
    'CWSK': [2.008047, 2.008047, 1.964484, 1.964484, 1.832633, 1.832633, 1.936683, 1.936683],
    'CWLY': [2.283535, 2.383147, 2.686870, 2.990594, 1.880971, 2.305025, 2.979380, 3.653736],
    'CYKA': [1.935210, 1.813998, 1.545954, 1.807436, 1.765164, 1.718242, 1.551533, 1.738998],
    'CYLW': [1.707305, 2.879684, 2.381048, 1.882411, 1.813644, 1.588976, 1.622184, 1.664888],
    'CWSL': [1.566540, 1.566540, 2.139204, 2.139204, 1.951658, 2.302625, 2.303354, 2.052232],
    'CWPR': [1.640695, 1.893433, 2.057568, 2.165720, 2.273872, 1.877969, 1.707868, 1.658797],
    'CWYY': [1.807951, 1.807951, 1.666736, 1.666736, 1.654172, 1.654172, 1.849615, 1.849615],
    'CWJV': [2.344101, 1.838664, 1.838664, 2.070399, 2.187309, 2.304220, 2.391677, 2.344101],
    'CYRV': [1.670894, 1.776226, 2.550202, 1.913359, 1.530197, 2.205831, 2.116092, 1.689499],
    'CWNM': [1.710758, 1.625579, 1.882258, 2.201024, 1.872632, 1.848400, 1.669917, 1.690338],
    'CYXC': [1.720712, 1.983633, 1.858993, 1.761398, 1.600988, 1.807273, 1.858009, 1.937408],
    'CYZT': [1.551656, 1.484738, 1.417820, 1.573335, 1.826833, 1.806331, 1.872443, 1.618402],
    'CWME': [1.338846, 1.287909, 1.513849, 1.800619, 2.087390, 1.646130, 1.458930, 1.398888],
    'CBBC': [1.781394, 2.054638, 2.178787, 1.783787, 1.909829, 2.447594, 2.416965, 2.113286],
    'CYBD': [1.807142, 1.857279, 2.294254, 2.404906, 2.065915, 1.726923, 1.628447, 1.757004],
    'CYWL': [1.881561, 1.690192, 1.498823, 1.556096, 1.979476, 1.877320, 1.719508, 1.649099],
    'CYCP': [2.097270, 1.942802, 2.138356, 2.042835, 1.947314, 2.162278, 2.579197, 2.233499],
    'CYQZ': [1.705454, 2.026501, 1.958610, 1.700953, 1.627684, 2.093078, 2.083047, 1.620707],
    'CYXS': [1.539441, 1.624840, 1.873686, 1.755630, 1.530323, 1.737010, 1.792779, 1.851394],
    'CYZP': [1.398199, 1.444807, 1.348403, 1.332097, 1.617609, 1.637322, 1.449170, 1.436959],
    'CZMT': [1.824743, 3.417664, 3.308767, 1.716830, 1.608755, 2.379830, 2.057084, 1.616321],
    'CYPR': [1.654096, 1.910535, 1.805400, 1.678340, 2.037983, 1.991438, 1.871508, 1.810631],
    'CYXT': [1.504053, 1.747600, 1.875807, 1.508412, 1.510417, 1.883740, 1.834158, 1.819232],
    'CYYD': [1.774701, 2.275448, 2.440083, 1.846476, 1.731124, 1.938823, 2.000372, 1.775557],
    'CYZY': [2.175237, 1.966482, 2.093895, 1.682471, 1.625380, 1.775521, 1.939987, 2.168132],
    'CYCQ': [2.103077, 1.940391, 1.920147, 1.935001, 1.949854, 1.686389, 1.753975, 2.178853],
    'CYDQ': [1.634389, 1.600849, 1.721375, 1.730485, 1.815996, 1.615758, 1.560724, 1.651200],
    'CYXJ': [1.517107, 1.682198, 1.646056, 1.775385, 1.650682, 1.479839, 1.552555, 1.563579],
    'CYYE': [1.763811, 1.803519, 1.760107, 2.016765, 2.188622, 1.711516, 1.738962, 1.751082],
    'CYDL': [2.040856, 1.955350, 1.917686, 2.101367, 2.060519, 1.808375, 2.105403, 2.003903],
}


# Fix each direction separately before computing its 20 kt gust excess.
# BaseGustFactor in the CSV is this capped starting factor. GustFactor is
# the factor applied to the actual two-minute wind, before rounding.
GUST_FACTORS = {
    station: [min(value, MAX_BASE_GUST_FACTOR) for value in values]
    for station, values in ORIGINAL_GUST_FACTORS.items()
}


TITLE_PREFIX = "Max Gust (km/h) By Wind Direction For the "
TEMPLATE_GLOB = "PeakGustByWindDirection_BCSouthCoast_*_Example*.xlsx"
OUTPUT_XLSX_STEM = "PeakGustByWindDirection_BC_FourRegions"
LEGACY_XLSX_STEM = "PeakGustByWindDirection_BCSouthCoast"
TEMPLATE_FIRST_COL = 1   # A
TEMPLATE_LAST_COL = 10   # J
GAP_ROWS = 3

# Heatmap anchors in km/h and sRGB. Values outside this range use the end colours.
GUST_COLOUR_STOPS = (
    (30, (0, 123, 167)),    # cerulean blue
    (65, (255, 165, 0)),    # orange
    (90, (178, 34, 34)),    # brick red
)

# The existing example supplies two ten-station layouts. Reuse the Interior
# layout for both new regions, adjusting the number of body rows to fit.
TEMPLATE_COAST_SECTION_ROW = 5
TEMPLATE_INTERIOR_SECTION_ROW = 21
TEMPLATE_STATION_COUNT = 10


# -----------------------------------------------------------------------------
# Date / season helpers
# -----------------------------------------------------------------------------

def prompt_start_month() -> int:
    print("\nSelect the starting month for the summary:")
    for month in range(1, 13):
        print(f"  {month:2d}. {calendar.month_abbr[month]}")

    while True:
        raw = input("Enter month number (1-12): ").strip()
        try:
            month = int(raw)
            if 1 <= month <= 12:
                return month
        except ValueError:
            pass
        print("Please enter a number from 1 to 12.")


def most_recent_month_start(today: date, month: int) -> date:
    year = today.year if month <= today.month else today.year - 1
    return date(year, month, 1)


def storm_season_label(day: date) -> str:
    # Storm-season naming is based on July 1 through June 30.
    if day.month >= 7:
        first_year = day.year
        second_year = day.year + 1
    else:
        first_year = day.year - 1
        second_year = day.year
    return f"{first_year}-{str(second_year)[-2:]}"


def month_starts(start: date, end: date) -> Iterable[Tuple[int, int]]:
    cursor = date(start.year, start.month, 1)
    final = date(end.year, end.month, 1)
    while cursor <= final:
        yield cursor.year, cursor.month
        if cursor.month == 12:
            cursor = date(cursor.year + 1, 1, 1)
        else:
            cursor = date(cursor.year, cursor.month + 1, 1)


# -----------------------------------------------------------------------------
# ECCC download / parsing
# -----------------------------------------------------------------------------

def make_session(automatic: bool = False) -> requests.Session:
    session = requests.Session()
    retry = Retry(
        # The scheduled job handles connection retries at Pacific clock times.
        total=0 if automatic else 4,
        backoff_factor=0.8,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset(["GET"]),
    )
    session.mount("https://", HTTPAdapter(max_retries=retry))
    session.headers.update({
        "User-Agent": "BCSouthCoastPeakGust/2.03 (personal climate-data downloader)"
    })
    return session


def normalize_text(value: str) -> str:
    return " ".join(value.replace("\xa0", " ").split()).strip()


def parse_plain_int(value: str) -> Optional[int]:
    text = normalize_text(value)
    # Only accept a plain integer. Values such as M, blank, or <31 are not
    # exact observations and therefore remain missing.
    if re.fullmatch(r"[+-]?\d+", text):
        return int(text)
    return None


def parse_plain_number(value: str) -> Optional[float]:
    text = normalize_text(value)
    if re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", text):
        return float(text)
    return None


def direction_category(dir10: Optional[int]) -> Optional[str]:
    if dir10 is None:
        return None
    for label, members in DIRECTION_BINS.items():
        if dir10 in members:
            return label
    return None


def locate_daily_table(soup: BeautifulSoup):
    for table in soup.find_all("table"):
        text = normalize_text(table.get_text(" ", strip=True))
        if "Dir of Max Gust" in text and "Spd of Max Gust" in text:
            return table
    return None


def parse_daily_table(
    table,
    station: str,
    climate_id: str,
    year: int,
    month: int,
) -> List[dict]:
    rows: List[dict] = []

    for tr in table.find_all("tr"):
        cells = tr.find_all(["th", "td"])
        if len(cells) < 3:
            continue

        first = normalize_text(cells[0].get_text(" ", strip=True))
        match = re.match(r"^(\d{1,2})(?:\D|$)", first)
        if not match:
            continue

        day = int(match.group(1))
        try:
            obs_date = date(year, month, day)
        except ValueError:
            continue

        dir_text = cells[-2].get_text(" ", strip=True)
        gust_text = cells[-1].get_text(" ", strip=True)
        dir10 = parse_plain_int(dir_text)
        gust = parse_plain_number(gust_text)
        category = direction_category(dir10)

        # A direction outside 1..36 is not a usable compass direction.
        if dir10 is not None and not (1 <= dir10 <= 36):
            dir10 = None
            category = None

        rows.append({
            "Date": obs_date.isoformat(),
            "Station": station,
            "ClimateID": climate_id,
            "GustDir10sDeg": "" if dir10 is None else str(dir10),
            "GustDirDeg": "" if dir10 is None else str(dir10 * 10),
            "DirectionCategory": "" if category is None else category,
            "PeakGust_km_h": "" if gust is None else format_number(gust),
        })

    return rows


class NoStationReport(Exception):
    """ECCC responded, but this station-month has no published gust report."""


class UnrecognizedReport(Exception):
    """The response could not be identified as an ECCC daily-data page."""


class ECCCUnavailable(Exception):
    """The daily download must be retried before publishing."""


def fetch_station_month(
    session: requests.Session,
    station: str,
    year: int,
    month: int,
) -> Tuple[List[dict], str]:
    """Return parsed daily rows and the climate ID that supplied the page."""

    confirmed_missing = False
    for climate_id in STATIONS[station]:
        params = {
            "timeframe": 2,
            "Year": year,
            "Month": month,
            "Day": 1,
            "climate_id": climate_id,
            "time": "LST",
        }

        response = session.get(ECCC_DAILY_URL, params=params, timeout=30)
        if response.status_code in (404, 410):
            # An unavailable station thread may have a usable historical ID.
            continue
        response.raise_for_status()
        soup = BeautifulSoup(response.text, "html.parser")
        table = locate_daily_table(soup)

        if table is not None:
            rows = parse_daily_table(table, station, climate_id, year, month)
            return rows, climate_id

        page_text = normalize_text(soup.get_text(" ", strip=True)).lower()
        if any(phrase in page_text for phrase in (
            "service unavailable", "temporarily unavailable", "undergoing maintenance",
            "gateway timeout", "bad gateway",
        )):
            raise ECCCUnavailable(f"{station} {year}-{month:02d}: ECCC returned a service error page")
        title = soup.title.get_text(" ", strip=True).lower() if soup.title else ""
        if "no data available" in page_text or "daily data report" in title:
            confirmed_missing = True
        time.sleep(REQUEST_DELAY_SECONDS)

    message = f"{station} {year}-{month:02d}: no daily gust table for the configured climate IDs"
    if confirmed_missing:
        raise NoStationReport(message)
    raise UnrecognizedReport(message)


# -----------------------------------------------------------------------------
# CSV storage / incremental update
# -----------------------------------------------------------------------------

def format_number(value: float) -> str:
    if float(value).is_integer():
        return str(int(value))
    return f"{value:g}"


def read_csv_records(csv_path: Path) -> Dict[Tuple[str, str], dict]:
    records: Dict[Tuple[str, str], dict] = {}
    if not csv_path.exists():
        return records

    with csv_path.open("r", newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            if not row.get("Date") or not row.get("Station"):
                continue
            # Normalize older versions if extra columns are ever added.
            clean = {field: row.get(field) or "" for field in CSV_FIELDS}
            # The seven-column files contained ECCC observations only.
            if not clean["DQ"]:
                clean["ECCCChecked"] = "1"
                clean["DQ"] = "1" if clean["PeakGust_km_h"] else "4"
                clean["Source"] = "ECCC" if clean["PeakGust_km_h"] else ""
            records[(clean["Date"], clean["Station"])] = clean
    return records


def write_csv_records(csv_path: Path, records: Dict[Tuple[str, str], dict]) -> None:
    rows = sorted(
        records.values(),
        key=lambda r: (r["Date"], STATION_ORDER.index(r["Station"]) if r["Station"] in STATION_ORDER else 999),
    )
    with NamedTemporaryFile(dir=csv_path.parent, suffix=".csv", delete=False) as tmp:
        temp_path = Path(tmp.name)
    try:
        with temp_path.open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
            writer.writeheader()
            writer.writerows(rows)
        temp_path.replace(csv_path)
    finally:
        temp_path.unlink(missing_ok=True)


def number(value):
    try:
        n = float(value)
        return n if math.isfinite(n) and n >= 0 else None
    except (ValueError, TypeError):
        return None


def empty_day(station, day):
    return dict(Date=day.isoformat(), Station=station, ClimateID=STATIONS[station][0],
                DQ="4", Source="", PeakGust_km_h="", DirectionCategory="",
                GustDir10sDeg="", GustDirDeg="")


def read_daily_reports(records, first, last, automatic, recheck):
    """Check new dates, missing months and the last 14 days for delayed reports."""
    checked = 0
    days = [first + timedelta(days=n) for n in range((last - first).days + 1)]
    with make_session(automatic) as session:
        for station in STATION_ORDER:
            months = set()
            for day in days:
                key = (day.isoformat(), station)
                old = records.setdefault(key, empty_day(station, day))
                if old.get("ClimateID") and old["ClimateID"] not in STATIONS[station]:
                    old = records[key] = empty_day(station, day)
                if (recheck or (last - day).days < REFRESH_DAYS
                        or old.get("ECCCChecked") != "1"):
                    months.add((day.year, day.month))
            for year, month in sorted(months):
                print(f"  ECCC {station} {year}-{month:02d}", flush=True)
                try:
                    rows, climate_id = fetch_station_month(session, station, year, month)
                except NoStationReport as exc:
                    print(f"    {exc}")
                    checked += 1
                    for day in days:
                        if (day.year, day.month) == (year, month):
                            records[(day.isoformat(), station)]["ECCCChecked"] = "1"
                    continue
                except UnrecognizedReport as exc:
                    print(f"    WARNING {exc}")
                    continue
                except (requests.RequestException, ECCCUnavailable) as exc:
                    if automatic:
                        raise ECCCUnavailable(f"{station} {year}-{month:02d} ECCC {exc}") from exc
                    print(f"    WARNING {exc}")
                    continue
                checked += 1
                for row in rows:
                    d = date.fromisoformat(row["Date"])
                    if not first <= d <= last:
                        continue
                    key = (row["Date"], station)
                    old = records[key]
                    old["ECCCChecked"] = "1"
                    if number(row["PeakGust_km_h"]) is None:
                        # Delayed ECCC pages must never erase a previously usable winner.
                        if old["DQ"] == "4":
                            old["ClimateID"] = climate_id
                        continue
                    if (old["DQ"] == "1" and old.get("DirectionCategory")
                            and not row["DirectionCategory"]
                            and row["PeakGust_km_h"] == old["PeakGust_km_h"]):
                        continue
                    records[key] = dict(row, DQ="1", Source="ECCC", ECCCChecked="1")
                time.sleep(REQUEST_DELAY_SECONDS)
    if automatic and not checked:
        raise ECCCUnavailable("No recognizable ECCC daily report was reachable.")


# A peak in a PK WND remark may belong to the preceding local day.
PK_WIND = re.compile(r"\bPK\s+WND\s+(\d{3})(\d{2,3})/(?:(\d{2}))?(\d{2})\b")
WIND = re.compile(r"\b(\d{3}|VRB)(\d{2,3})(?:G(\d{2,3}))?KT\b")


def adjusted_gust_factor(station, sector, wind_kt):
    """DQ3 multiplier from the CYXX spreadsheet, Sheet1 rows 5, 6 and 9–59.

    The reference wind sets the factor for all speeds up to 20 kt. Multiply
    by the actual speed even below 20 kt. At higher speeds the fixed gust
    excess is at least 25% of the sustained wind. The formula continues
    beyond the last plotted row (70 kt). Only the final km/h value is rounded.
    """
    base = GUST_FACTORS[station][GUST_FACTOR_DIRECTIONS.index(sector)]
    if wind_kt <= REFERENCE_WIND_KT:
        return max(MIN_GUST_FACTOR, base)
    numerator_kt = REFERENCE_WIND_KT * (base - 1.0)
    return max(MIN_GUST_FACTOR, 1.0 + numerator_kt / wind_kt)


def estimated_gust(station, sector, wind_kt):
    """Return capped base, applied factor and unrounded km/h together."""
    base = GUST_FACTORS[station][GUST_FACTOR_DIRECTIONS.index(sector)]
    factor = adjusted_gust_factor(station, sector, wind_kt)
    return base, factor, wind_kt * factor * KNOT_KMH


def plausible_kmh(speed):
    # Allow exactly 100 kt despite binary floating-point conversion.
    return MAX_PLAUSIBLE_WIND_KMH is None or speed <= MAX_PLAUSIBLE_WIND_KMH + 1e-9


def compass(deg):
    # In these reports 360 is north. A non-calm 000 is not north.
    if deg is None or not 0 < deg <= 360:
        return ""
    return DIRECTION_ORDER[int(((deg % 360) + 22.5) // 45) % 8]


def wind_spikes(winds):
    """Return spike times and adjacent wind triples for one station.

    Use each distinct observation time once. Always test the original series,
    including calm winds. Never iterate deletions or use reported gusts here.
    """
    series = sorted(winds.items())
    limit = timedelta(minutes=MAX_NEIGHBOUR_MINUTES)
    flags = {}
    for before, centre, after in zip(series, series[1:], series[2:]):
        t, speed = centre
        if (t - before[0] <= limit and after[0] - t <= limit
                and (speed - max(before[1], after[1])) * KNOT_KMH >= WIND_SPIKE_KMH - 1e-9):
            flags[t] = (before, centre, after)
    return flags


def metar_winners(text, wanted, rejected=None):
    """One winner per requested Pacific station-day. DQ1 days are not requested.

    Neighbouring dates can supply a wind for QC or a timed PK WND remark.
    The optional set records discarded winds so obsolete cached estimates can
    be removed without erasing valid history on incomplete archive responses.
    """
    reader = csv.DictReader(line for line in io.StringIO(text.lstrip("\ufeff"))
                            if line.strip() and not line.startswith("#"))
    if not {"station", "valid", "drct", "sknt", "gust"} <= set(reader.fieldnames or []):
        raise ECCCUnavailable("IEM did not return the requested METAR CSV.")
    if rejected is None:
        rejected = set()
    stations = {station for _, station in wanted}
    winds = {st: {} for st in stations}
    measured, candidates = {}, {}
    margin = timedelta(minutes=max(60, MAX_NEIGHBOUR_MINUTES))

    def timestamp(t):
        return t.strftime("%Y-%m-%dT%H:%MZ")

    def measured_gust(st, t, deg, speed, source, wind=None):
        key = (t.astimezone(PACIFIC).date().isoformat(), st)
        if key not in wanted or not speed or speed >= 999 or deg == 0:
            return
        if not plausible_kmh(speed * KNOT_KMH):
            print(f"  QC excluded C{st} {timestamp(t)} {source} {speed:g} kt")
            return
        sector = compass(deg)
        rank = (-speed, not bool(sector), t)
        if key not in measured or rank < measured[key][0]:
            measured[key] = (rank, deg, source, wind)

    for row in reader:
        st = (row["station"] or "").strip().upper()
        if len(st) == 4 and st.startswith("C"):
            st = st[1:]
        if st not in stations:
            continue
        try:
            t = datetime.fromisoformat(row["valid"].replace("Z", "+00:00"))
        except (TypeError, ValueError, AttributeError) as exc:
            raise ECCCUnavailable("Malformed IEM report timestamp.") from exc
        t = t.replace(tzinfo=timezone.utc) if t.tzinfo is None else t.astimezone(timezone.utc)
        local = t.astimezone(PACIFIC)
        key = (local.date().isoformat(), st)
        if (key not in wanted
                and ((local - margin).date().isoformat(), st) not in wanted
                and ((local + margin).date().isoformat(), st) not in wanted):
            continue
        deg, wind, gust = (number(row[k]) for k in ("drct", "sknt", "gust"))
        raw = row.get("metar") or ""
        group = WIND.search(raw.split(" RMK ")[0])
        if group:
            deg, wind = number(group[1]), number(group[2])
            gust = number(group[3]) or gust
        if wind is not None and (wind >= 999 or (wind > 0 and deg == 0)
                                 or not plausible_kmh(wind * KNOT_KMH)):
            if key in wanted:
                rejected.add((key, timestamp(t)))
                print(f"  QC excluded C{st} {timestamp(t)} wind {wind:g} kt, direction {deg}")
            wind = None
        if wind is not None:
            winds[st][t] = wind
        if key in wanted and wind and compass(deg):
            candidates.setdefault(key, {})[t] = (wind, deg)
        measured_gust(st, t, deg, gust, "METAR/SPECI", wind)
        for pk in PK_WIND.finditer(raw):
            hour, minute = int(pk[3]) if pk[3] else t.hour, int(pk[4])
            if hour > 23 or minute > 59:
                continue
            stamp = t.replace(hour=hour, minute=minute, second=0)
            if stamp > t:
                stamp -= timedelta(days=1) if pk[3] else timedelta(hours=1)
            if t - stamp <= timedelta(hours=1):
                measured_gust(st, stamp, int(pk[1]), int(pk[2]), "PK WND")

    spikes = {st: wind_spikes(series) for st, series in winds.items()}
    for st, flags in spikes.items():
        for t, triple in flags.items():
            key = (t.astimezone(PACIFIC).date().isoformat(), st)
            if key in wanted:
                rejected.add((key, timestamp(t)))
                details = ", ".join(f"{timestamp(when)} {v:g} kt" for when, v in triple)
                print(f"  QC C{st} isolated two-minute wind excluded: {details}")

    result = {}

    def save(key, t, deg, source, kmh, wind=None, gust=None, base=None, factor=None, note=""):
        sector = compass(deg)
        result[key] = dict(
            PeakGust_km_h=str(int(kmh + 0.5)), DQ="2" if gust is not None else "3",
            Source=source, GustDir10sDeg=str(int((deg + 5) // 10) or 36) if sector else "",
            GustDirDeg=format_number(deg) if sector else "", DirectionCategory=sector,
            ReportUTC=timestamp(t), Gust_kt=format_number(gust) if gust is not None else "",
            Wind_kt=format_number(wind) if wind is not None else "",
            GustFactor=f"{factor:.6f}" if factor is not None else "",
            BaseGustFactor=f"{base:.6f}" if base is not None else "", WindQC=note,
        )

    # A rejected two-minute wind never disqualifies an independent measured gust.
    for key, ((negative, _, t), deg, source, wind) in measured.items():
        note = ""
        if wind is not None and t in spikes[key[1]]:
            wind = None
            note = "2-min spike excluded; measured gust retained"
        save(key, t, deg, source, -negative * KNOT_KMH, wind, gust=-negative, note=note)

    # Only estimate on days without a measured peak. Rank winds before factoring.
    for key, reports in candidates.items():
        st = key[1]
        station = "C" + st
        if key in measured or station not in GUST_FACTORS:
            continue
        for t, (wind, deg) in sorted(reports.items(), key=lambda item: (-item[1][0], item[0])):
            if t in spikes[st] or winds[st][t] != wind:
                continue
            sector = compass(deg)
            base, factor, kmh = estimated_gust(station, sector, wind)
            if not plausible_kmh(kmh):
                rejected.add((key, timestamp(t)))
                print(f"  QC excluded C{st} {timestamp(t)} implausible estimate from {wind:g} kt")
                continue
            note = "2-min spike excluded" if any(when in spikes[st] for when in reports) else ""
            save(key, t, deg, "Wind x factor", kmh, wind, base=base, factor=factor, note=note)
            break
    return result


def metar_csv(session, stations, first, last):
    """Routine (3) and special (4) reports in UTC, including late PK WND remarks."""
    start = datetime.combine(first, datetime.min.time(), PACIFIC).astimezone(timezone.utc)
    start -= timedelta(minutes=MAX_NEIGHBOUR_MINUTES)  # Previous-day QC neighbour
    stop = datetime.combine(last, datetime.min.time(), PACIFIC).astimezone(timezone.utc)
    stop += timedelta(days=1, minutes=max(60, MAX_NEIGHBOUR_MINUTES) + 1)
    params = dict(station=["C" + s for s in stations],
                  sts=start.strftime("%Y-%m-%dT%H:%M:%SZ"), ets=stop.strftime("%Y-%m-%dT%H:%M:%SZ"),
                  data=["sknt", "drct", "gust", "metar"], tz="UTC", format="onlycomma",
                  latlon="no", elev="no", missing="M", report_type=[3, 4])
    # The outer scheduler handles longer outages. Back off on transient errors
    # here to avoid repeating a whole season's data download.
    for attempt in range(3):
        try:
            r = session.get(IEM_URL, params=params, timeout=(15, 100))
            r.raise_for_status()
            return r.content.decode("utf-8-sig")
        except requests.RequestException as exc:
            status = getattr(exc.response, "status_code", None)
            if attempt == 2 or status not in (None, 429, 500, 502, 503, 504):
                raise
            time.sleep((60 if status == 429 else 5) * (attempt + 1))


def collect_winners(session, batch, first, last, wanted, rejected=None):
    try:
        return metar_winners(metar_csv(session, batch, first, last), wanted, rejected)
    except requests.RequestException as exc:
        if len(batch) == 1 or getattr(exc.response, "status_code", None) not in (None, 502, 503, 504):
            raise
        # Limit an expensive query to smaller subsets after repeated timeouts.
        smaller = {}
        half = len(batch) // 2
        for part in (batch[:half], batch[half:]):
            smaller.update(collect_winners(session, part, first, last, wanted, rejected))
        return smaller


def refresh_cached_estimate(row, station):
    """Apply the new method to a saved DQ3 wind before rechecking the archive.

    This also covers a temporary gap in archive coverage. Keep the original
    QC version until the download succeeds so the normal retry still runs.
    No daily or METAR gust is recomputed.
    """
    if row.get("DQ") != "3" or row.get("FallbackQC") == FALLBACK_QC_VERSION:
        return
    sector = row.get("DirectionCategory")
    wind = number(row.get("Wind_kt"))
    station = "C" + station
    if not wind or sector not in GUST_FACTOR_DIRECTIONS or station not in GUST_FACTORS:
        return
    base, factor, kmh = estimated_gust(station, sector, wind)
    if plausible_kmh(kmh):
        row.update(BaseGustFactor=f"{base:.6f}", GustFactor=f"{factor:.6f}",
                   PeakGust_km_h=str(int(kmh + 0.5)))


def merge_swob(records, rows, first, last):
    """Only DQ2 observations can improve DQ2/DQ3/empty entries. Keep the
    SWOB bearing for ties at the same reported knot. An independent larger
    measured gust still wins. Do not assign an invented minute to an interval."""
    best = {}
    for obs in rows:
        result = shared.gust_candidate(obs, MAX_PLAUSIBLE_WIND_KMH)
        if not result:
            continue
        t, speed, deg, exact = result
        day = t.astimezone(PACIFIC).date()
        key = (day.isoformat(), obs['station'][1:])
        if not first <= day <= last or key not in records or records[key].get("DQ")=="1":
            continue
        rank = (speed, exact, -t.timestamp())
        if key not in best or rank > best[key][0]:
            best[key] = (rank, obs, t, deg)
    for key, ((speed,exact,_), obs, t, deg) in best.items():
        old = records[key]
        if old.get("DQ")=="2":
            other = number(old.get("Gust_kt"))
            old_speed = other*KNOT_KMH if other else number(old.get("PeakGust_km_h")) or 0
            if old_speed > speed+0.001:
                # A whole-knot aviation report of the same peak may round up.
                same = (old.get("Source")=="PK WND" and exact and
                        old.get("ReportUTC")==t.strftime("%Y-%m-%dT%H:%MZ") and
                        abs(old_speed-speed)<=KNOT_KMH/2)
                if not same:
                    continue
        old.update(PeakGust_km_h=str(int(speed+0.5)), DQ="2", Source="SWOB",
                   GustDir10sDeg=str(int((deg+5)//10) or 36), GustDirDeg=format_number(deg),
                   DirectionCategory=compass(deg), ClimateID=obs["climate_id"],
                   ReportUTC=t.strftime("%Y-%m-%dT%H:%MZ") if exact else obs["valid_utc"],
                   Gust_kt=f"{speed/KNOT_KMH:.6f}", Wind_kt="", BaseGustFactor="", GustFactor="",
                   WindQC="Timed peak" if exact else f"End of {obs['gust_period_min']} min interval",
                   FallbackQC=FALLBACK_QC_VERSION)
    print("  SWOB measured winners:",sum(r.get("Source")=="SWOB" for r in records.values()))


def archive_metars(directory, first, last):
    """Index only the necessary date range once. No parallel monthly weather
    files. The standard IEM request remains available if local coverage failed."""
    a=datetime.combine(first,datetime.min.time(),PACIFIC)-timedelta(hours=1)
    b=datetime.combine(last+timedelta(days=1),datetime.min.time(),PACIFIC)+timedelta(hours=1)
    lo,hi=shared.iso(a),shared.iso(b)
    index={}
    for year in range(a.year,b.year+1):
        path=shared.path_for(directory,year)
        if not path.exists():
            continue
        with path.open(encoding="utf-8-sig",newline="") as f:
            for r in csv.DictReader(f):
                if r['source'] not in ("METAR","SPECI") or not lo<=r["valid_utc"]<=hi:
                    continue
                def knots(k):
                    v=number(r[k])
                    return "M" if v is None else f"{v/KNOT_KMH:.4f}"
                index.setdefault(r['station'][1:],[]).append((r["station"],r["valid_utc"],
                    knots("speed_kmh"),r["direction_deg"],knots("gust_kmh"),r["metar"]))
    return index


def archived_winners(index,batch,wanted,rejected):
    text=io.StringIO()
    w=csv.writer(text)
    w.writerow(["station","valid","sknt","drct","gust","metar"])
    for station in batch:
        w.writerows(index.get(station,()))
    return metar_winners(text.getvalue(),wanted,rejected)


def fill_missing(records, first, last, automatic, recheck, from_archive=False):
    pending = {}
    for key, row in records.items():
        day_text, station = key
        if station not in STATIONS or not first.isoformat() <= day_text <= last.isoformat():
            continue
        if row["DQ"] == "1":
            continue
        refresh_cached_estimate(row, station)
        day = date.fromisoformat(day_text)
        if (recheck or row.get("METARChecked") != "1"
                or row.get("FallbackQC") != FALLBACK_QC_VERSION
                or (last - day).days < REFRESH_DAYS):
            pending.setdefault(station, set()).add(key)
    if not pending:
        return
    # Keep historical requests modest and combine the rolling refresh across
    # the network. A validated, empty response means DQ4. An error does not.
    first_needed = date.fromisoformat(min(min(keys)[0] for keys in pending.values()))
    index = archive_metars(WEATHER_DATA_DIRECTORY, first_needed, last) if from_archive else None
    batch_size = max(1, 600 // ((last - first_needed).days + 1))
    stations = sorted(pending, key=STATION_ORDER.index)
    with make_session(automatic=True) as session:
        for i in range(0, len(stations), batch_size):
            batch = stations[i:i + batch_size]
            wanted = set().union(*(pending[s] for s in batch))
            start = date.fromisoformat(min(wanted)[0])
            print(f"  IEM {', '.join(batch)} ({start} through {last})", flush=True)
            try:
                rejected = set()
                if index is not None:
                    winners = archived_winners(index, batch, wanted, rejected)
                else:
                    winners = collect_winners(session, batch, start, last, wanted, rejected)
            except (requests.RequestException, ECCCUnavailable, UnicodeError) as exc:
                if automatic:
                    raise ECCCUnavailable(f"METAR/SPECI service unavailable for {batch}: {exc}") from exc
                print(f"  WARNING {exc}. Unchecked dates will be retried.")
                continue
            for key in wanted:
                row = records[key]
                new = winners.get(key)
                # Never downgrade a valid measured gust. Remove an obsolete
                # estimate only if the archive actually disproves its wind.
                # A partial/empty response alone cannot invalidate history.
                invalid = (row["DQ"] == "3" and (key, row.get("ReportUTC")) in rejected)
                if invalid:
                    clean = empty_day(key[1], date.fromisoformat(key[0]))
                    clean["ECCCChecked"] = row.get("ECCCChecked", "")
                    clean["ClimateID"] = row["ClimateID"]
                    row = records[key] = clean
                if new:
                    field = "Gust_kt" if new["DQ"] == "2" else "Wind_kt"
                    if new["DQ"] < row["DQ"] or (new["DQ"] == row["DQ"] and
                            float(new[field]) >= (number(row.get(field)) or 0)):
                        row.update(new)
                        row["FallbackQC"] = FALLBACK_QC_VERSION
                if row["DQ"] == "4":
                    row["FallbackQC"] = FALLBACK_QC_VERSION
                    if invalid:
                        row["WindQC"] = "Cached wind rejected; no usable replacement"
                row["METARChecked"] = "1"
            if index is None:
                time.sleep(1.0)


def update_records(csv_path, first, last, automatic=False, recheck=False):
    records = read_csv_records(csv_path)
    read_daily_reports(records, first, last, automatic, recheck)
    use_cache = False
    if not automatic and UPDATE_WEATHER_ON_START:
        _, problems = shared.update(WEATHER_DATA_DIRECTORY, WEATHER_BACKFILL_START,
                                    stations=["C"+s for s in STATION_ORDER])
        # If an aviation query failed, preserve the original online recovery.
        use_cache = (date.fromisoformat(WEATHER_BACKFILL_START) < first and not recheck
                     and not any(p.startswith(("METAR","SPECI")) for p in problems))
    fill_missing(records, first, last, automatic, recheck, from_archive=use_cache)
    if USE_SWOB:
        if automatic:
            observations=shared.github_swob(BASE_DIR,["C"+s for s in STATION_ORDER],first,last,
                                             recheck=recheck,cutoff=MAX_PLAUSIBLE_WIND_KMH)
        else:
            observations=shared.local_swob(WEATHER_DATA_DIRECTORY,first,last)
        merge_swob(records, observations, first, last)
    for (_, station), row in records.items():
        note=REVIEW_PEAKS_UTC.get(("C"+station, row.get("ReportUTC")))
        if note and row.get("DQ")=="2":
            row["WindQC"]="Review: "+note
            print(f"  REVIEW C{station} {row['ReportUTC']} {row['PeakGust_km_h']} km/h. {note}")
    write_csv_records(csv_path, records)
    return records


def build_group_summary(records, stations, first, last):
    """Rank by gust across days. On ties keep the better DQ for each cell."""
    best = {}
    for (day, station), row in records.items():
        if station not in stations or not first.isoformat() <= day <= last.isoformat():
            continue
        value = number(row["PeakGust_km_h"])
        if value is None:
            continue
        quality = int(row["DQ"])
        direction = row["DirectionCategory"]
        # An observed peak with unknown direction still belongs in Overall.
        directions = (direction, "Overall") if direction in DIRECTION_ORDER else ("Overall",)
        for s in (station, "Overall"):
            for d in directions:
                candidate = (value, -quality)
                if (s, d) not in best or candidate > best[s, d]:
                    best[s, d] = candidate

    def grid(quality):
        def cell(station, direction):
            speed, neg_dq = best.get((station, direction), (None, -4))
            return -neg_dq if quality else speed
        return ({s: {d: cell(s, d) for d in DIRECTION_ORDER} for s in stations},
                {s: cell(s, "Overall") for s in stations},
                {d: cell("Overall", d) for d in DIRECTION_ORDER},
                cell("Overall", "Overall"))
    return grid(False), grid(True)


def tables(records, first, last):
    pairs = {region: build_group_summary(records, stations, first, last)
             for region, stations in REGIONS.items()}
    return tuple({region: pair[i] for region, pair in pairs.items()} for i in (0, 1))


def excel_value(value: Optional[float]):
    if value is None:
        return None
    if float(value).is_integer():
        return int(value)
    return float(value)


# -----------------------------------------------------------------------------
# Excel template handling
# -----------------------------------------------------------------------------

def find_template() -> Path:
    candidates = list(BASE_DIR.glob(TEMPLATE_GLOB))
    if not candidates:
        raise FileNotFoundError(
            "Could not find the example workbook in the script directory.\n"
            f"Expected a file matching: {TEMPLATE_GLOB}"
        )

    # Prefer the most recently modified example. This allows revised Example2
    # files to supersede the original without hard-coding their temporary names.
    candidates.sort(key=lambda p: (p.stat().st_mtime, p.name), reverse=True)
    chosen = candidates[0]
    if len(candidates) > 1:
        print(f"Multiple example workbooks found; using newest: {chosen.name}")
    return chosen


def workbook_output_path(season: str) -> Path:
    return BASE_DIR / f"{OUTPUT_XLSX_STEM}_{season}.xlsx"


def copy_template_rows(template_ws, dest_ws, first: int, last: int, dest_first_row: int) -> None:
    row_offset = dest_first_row - first
    for src_row in range(first, last + 1):
        dst_row = src_row + row_offset
        src_dim = template_ws.row_dimensions[src_row]
        dst_dim = dest_ws.row_dimensions[dst_row]
        if src_dim.height is not None:
            dst_dim.height = src_dim.height
        dst_dim.hidden = src_dim.hidden

        for col in range(TEMPLATE_FIRST_COL, TEMPLATE_LAST_COL + 1):
            src = template_ws.cell(src_row, col)
            dst = dest_ws.cell(dst_row, col)
            if isinstance(src, MergedCell):
                continue
            dst.value = src.value
            dst.number_format = src.number_format
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.protection = copy(src.protection)

    # Preserve merges if the template later gains any inside the table block.
    for merged in template_ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = merged.bounds
        if (
            first <= min_row <= max_row <= last
            and TEMPLATE_FIRST_COL <= min_col <= TEMPLATE_LAST_COL
            and TEMPLATE_FIRST_COL <= max_col <= TEMPLATE_LAST_COL
        ):
            dest_ws.merge_cells(
                start_row=min_row + row_offset,
                start_column=min_col,
                end_row=max_row + row_offset,
                end_column=max_col,
            )


def last_meaningful_row(ws) -> int:
    """Return last row containing user table content, ignoring old instruction text."""
    last = 0
    for row in range(1, ws.max_row + 1):
        meaningful = False
        for col in range(1, TEMPLATE_LAST_COL + 1):
            value = ws.cell(row, col).value
            if value is None or value == "":
                continue
            if isinstance(value, str) and value.strip() == "Append next table below this row.":
                continue
            meaningful = True
            break
        if meaningful:
            last = row
    return last


def populate_group_table(
    ws,
    header_row: int,
    first_station_row: int,
    overall_row: int,
    stations: List[str],
    station_max,
    station_overall,
    direction_overall,
    grand_overall,
) -> None:
    headers = ["Station"] + DIRECTION_ORDER + ["Overall"]
    for col, value in enumerate(headers, start=1):
        ws.cell(header_row, col).value = value

    for i, station in enumerate(stations):
        row = first_station_row + i
        ws.cell(row, 1).value = station
        for j, direction in enumerate(DIRECTION_ORDER, start=2):
            cell = ws.cell(row, j)
            cell.value = excel_value(station_max[station][direction])
            # The YHE row in the current example workbook inherited header
            # formatting when it was inserted. Match the corresponding YXX
            # gust cell exactly, including regular font and Right (Indent) 1
            # horizontal alignment, rather than setting indent alone.
            if station == "YHE" and "YXX" in stations:
                yxx_row = first_station_row + stations.index("YXX")
                source_cell = ws.cell(yxx_row, j)
                cell.font = copy(source_cell.font)
                cell.alignment = copy(source_cell.alignment)
        overall_cell = ws.cell(row, 10)
        overall_cell.value = excel_value(station_overall[station])
        if station == "YHE" and "YXX" in stations:
            yxx_row = first_station_row + stations.index("YXX")
            source_overall = ws.cell(yxx_row, 10)
            overall_cell.font = copy(source_overall.font)
            overall_cell.alignment = copy(source_overall.alignment)

    ws.cell(overall_row, 1).value = "Overall"
    for j, direction in enumerate(DIRECTION_ORDER, start=2):
        ws.cell(overall_row, j).value = excel_value(direction_overall[direction])
    ws.cell(overall_row, 10).value = excel_value(grand_overall)


def populate_update_block(
    template_ws, ws, start_row, season, summary_start, today, summaries, qualities, daily=False,
) -> None:
    copy_template_rows(template_ws, ws, 1, 3, start_row)
    ws.cell(start_row, 1).value = f"{TITLE_PREFIX}{season} Storm Season"
    ws.cell(start_row + 1, 1).value = f"Summary begins: {summary_start:%Y%m%d}"
    ws.cell(start_row + 2, 1).value = f"Most recent update: {today:%Y%m%d}"

    if daily:
        ws.cell(start_row, 1).value = "Daily BC Peak Gusts by Wind Direction (km/h)"
        ws.cell(start_row + 1, 1).value = f"Observation date {summary_start:%Y-%m-%d}"
    else:
        ws.cell(start_row + 1, 1).value = f"Summary period {summary_start:%Y%m%d} – {today-timedelta(days=1):%Y%m%d}"
    section_row = start_row + 4
    sections = []
    for region, stations in REGIONS.items():
        example = TEMPLATE_COAST_SECTION_ROW if region == "SOUTH COAST" else TEMPLATE_INTERIOR_SECTION_ROW
        example_body = example + 3   # Section title, spacer, column headers, stations
        first_station = section_row + 3
        overall = first_station + len(stations) + 1

        # Copy the preceding spacer, heading, headers and as many station rows
        # as the example contains. Reuse its last station style for extra rows.
        count = min(len(stations), TEMPLATE_STATION_COUNT)
        copy_template_rows(template_ws, ws, example - 1, example_body + count - 1, section_row - 1)
        last_example_station = example_body + TEMPLATE_STATION_COUNT - 1
        for row in range(first_station + count, first_station + len(stations)):
            copy_template_rows(template_ws, ws, last_example_station, last_example_station, row)
        copy_template_rows(template_ws, ws, last_example_station + 1, last_example_station + 2, overall - 1)

        ws.cell(section_row, 1).value = region
        populate_group_table(ws, section_row + 2, first_station, overall, stations, *summaries[region])
        sections.append((region, first_station, overall))
        section_row = overall + 2

    # Mirror the original A:J table in L:U, leaving K blank. Copying styles
    # within this workbook also preserves template-specific number formats.
    offset = 11
    for col in range(1, 11):
        letter = get_column_letter(col)
        dest = get_column_letter(col + offset)
        if letter in ws.column_dimensions:
            ws.column_dimensions[dest].width = ws.column_dimensions[letter].width
        for r in range(start_row, overall + 1):
            a, b = ws.cell(r, col), ws.cell(r, col + offset)
            b._style = copy(a._style)
            b.value = a.value
    for merged in list(ws.merged_cells.ranges):
        if start_row <= merged.min_row <= merged.max_row <= overall and merged.max_col <= 10:
            mirror = copy(merged)
            mirror.shift(col_shift=offset)
            ws.merge_cells(str(mirror))
    ws.cell(start_row, 12).value = "Data quality (DQ) of each peak gust"
    ws.cell(start_row + 1, 12).value = "1  ECCC daily     2  METAR or SPECI"
    ws.cell(start_row + 2, 12).value = "3  Estimated      4  No value"
    for region, first_station, overall in sections:
        rows = summary_rows(REGIONS[region], *qualities[region])
        for i, (name, values) in enumerate(rows):
            r = overall if name == "Overall" else first_station + i
            for col, value in enumerate(values, start=13):
                ws.cell(r, col).value = value


def update_workbook(
    template_path, output_path, season, summary_start, today, seasonal_tables, daily_tables,
) -> int:
    legacy_path = output_path.with_name(f"{LEGACY_XLSX_STEM}_{season}.xlsx")
    history_path = output_path if output_path.exists() else legacy_path
    has_history = history_path.exists()
    template_wb = load_workbook(template_path)
    wb = load_workbook(history_path if has_history else template_path)
    try:
        # Appending always targets the original seasonal sheet even if the
        # workbook was last saved while looking at the daily sheet.
        ws = wb.worksheets[0]
        for row in range(1, ws.max_row + 1):
            if ws.cell(row, 1).value == "Append next table below this row.":
                ws.cell(row, 1).value = None

        start_row = 1
        if has_history:
            last_row = last_meaningful_row(ws)
            if last_row:
                start_row = last_row + GAP_ROWS + 1

        populate_update_block(template_wb.active, ws, start_row, season, summary_start,
                              today, *seasonal_tables)
        daily_name = "Daily peak gusts"
        daily_ws = wb[daily_name] if daily_name in wb.sheetnames else wb.create_sheet(daily_name)
        day = today - timedelta(days=1)
        # Keep one block per observation date, even after a manual rerun.
        last = last_meaningful_row(daily_ws)
        daily_row = last + GAP_ROWS + 1 if last else 1
        for row in range(last, 1, -1):
            if daily_ws.cell(row, 1).value == f"Observation date {day:%Y-%m-%d}":
                daily_row = row - 1
                break
        daily_ws.column_dimensions["A"].width = 13
        daily_ws.column_dimensions["J"].width = 11
        populate_update_block(template_wb.active, daily_ws, daily_row, season, day,
                              today, *daily_tables, daily=True)
        for sheet, at in ((ws, start_row), (daily_ws, daily_row)):
            sheet.sheet_view.topLeftCell = f"A{at}"
            sheet.sheet_view.selection[0].activeCell = f"A{at}"
            sheet.sheet_view.selection[0].sqref = f"A{at}"
        wb.active = ws
        # Publish only a fully saved workbook, including when carrying over
        # historical blocks from a previous version for the first time.
        with NamedTemporaryFile(dir=output_path.parent, suffix=".xlsx", delete=False) as tmp:
            temp_path = Path(tmp.name)
        try:
            wb.save(temp_path)
            temp_path.replace(output_path)
        finally:
            temp_path.unlink(missing_ok=True)
    finally:
        wb.close()
        template_wb.close()
    if has_history and history_path == legacy_path:
        print(f"  Carried forward spreadsheet history from {legacy_path.name}.")
    return start_row


# -----------------------------------------------------------------------------
# ASCII output
# -----------------------------------------------------------------------------

def ascii_cell(value: Optional[float]) -> str:
    if value is None:
        return ""
    return format_number(value)


def summary_rows(stations, station_max, station_overall, direction_overall, grand_overall):
    """Supply identical station and Overall rows to the console and the PNG."""
    for station in stations:
        values = [station_max[station][d] for d in DIRECTION_ORDER]
        yield station, values + [station_overall[station]]
    yield "Overall", [direction_overall[d] for d in DIRECTION_ORDER] + [grand_overall]


def print_ascii_group(
    group_name: str,
    stations: List[str],
    station_max,
    station_overall,
    direction_overall,
    grand_overall,
) -> None:
    headers = ["Station"] + DIRECTION_ORDER + ["Overall"]
    rows = [
        [label] + [ascii_cell(value) for value in values]
        for label, values in summary_rows(
            stations, station_max, station_overall, direction_overall, grand_overall
        )
    ]

    widths = []
    for col in range(len(headers)):
        widths.append(max(len(headers[col]), max(len(str(row[col])) for row in rows)))

    def line(values):
        parts = []
        for i, value in enumerate(values):
            text = str(value)
            if i == 0:
                parts.append(text.ljust(widths[i]))
            else:
                parts.append(text.rjust(widths[i]))
        return "  ".join(parts)

    print(f"\n{group_name}")
    print(line(headers))
    print(line(["-" * w for w in widths]))
    for row in rows[:-1]:
        print(line(row))
    print()
    print(line(rows[-1]))


def print_ascii_tables(
    season: str,
    summary_start: date,
    today: date,
    summaries,
) -> None:
    print("\n" + f"Max Gust (km/h) By Wind Direction For the {season} Storm Season")
    print(f"Summary begins: {summary_start:%Y%m%d}")
    print(f"Most recent update: {today:%Y%m%d}")

    for region, stations in REGIONS.items():
        print_ascii_group(region, stations, *summaries[region])


# -----------------------------------------------------------------------------
# PNG output
# -----------------------------------------------------------------------------

def gust_fill_rgb(value: float) -> Tuple[int, int, int]:
    """Interpolate sRGB between the configured anchors, clamping at either end."""
    low_speed, low_rgb = GUST_COLOUR_STOPS[0]
    if value <= low_speed:
        return low_rgb
    for high_speed, high_rgb in GUST_COLOUR_STOPS[1:]:
        if value <= high_speed:
            fraction = (value - low_speed) / (high_speed - low_speed)
            return tuple(round(a + fraction * (b - a)) for a, b in zip(low_rgb, high_rgb))
        low_speed, low_rgb = high_speed, high_rgb
    return low_rgb


def contrast_ink(rgb: Tuple[int, int, int]) -> str:
    """Compare black and white against the fill using sRGB relative luminance."""
    channels = [c / 255 for c in rgb]
    linear = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
              for c in channels]
    luminance = sum(w * c for w, c in zip((0.2126, 0.7152, 0.0722), linear))
    black_contrast = (luminance + 0.05) / 0.05
    white_contrast = 1.05 / (luminance + 0.05)
    return "black" if black_contrast >= white_contrast else "white"


def write_heatmap_png(summary_start, updated_at, area, summaries, archive=None) -> Path:
    # Agg draws directly to a file on macOS, Windows and headless machines.
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure
    from matplotlib.patches import Rectangle

    season = storm_season_label(summary_start)
    day = updated_at.date() - timedelta(days=1)
    if archive is None:
        path = BASE_DIR / f"PeakGusts_{area}_StormSeason{season}_Update{updated_at:%Y%m%d%H}.png"
    else:
        archive.mkdir(parents=True, exist_ok=True)
        path = archive / f"BCDailyPeakGust_{area}_{day:%Y%m%d}.png"
    groups = [
        (region, list(summary_rows(REGIONS[region], *summaries[region])))
        for region in PNG_REGIONS[area]
    ]

    # Use the same column geometry in both tables. Leave a black gutter before
    # the Overall column and above the Overall row as in the reference layout.
    margin, row_h = 28, 35
    col_gap, row_gap, region_gap = 18, 10, 34
    label_w, overall_w = 120, 106
    max_digits = max(len(ascii_cell(v)) for _, rows in groups for _, vals in rows for v in vals)
    data_w = max(72, max_digits * 12 + 16)
    overall_w = max(overall_w, data_w)
    table_w = label_w + len(DIRECTION_ORDER) * data_w + col_gap + overall_w
    first_table_y = 166
    width = 2 * margin + table_w
    height = first_table_y + region_gap + margin + sum(
        (2 + len(rows)) * row_h + row_gap for _, rows in groups
    )

    fig = Figure(figsize=(width / 100, height / 100), dpi=180, facecolor="black")
    canvas = FigureCanvasAgg(fig)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, width)
    ax.set_ylim(height, 0)  # Layout coordinates increase down the page.
    ax.set_axis_off()

    def draw_text(x, y, text, colour="white", align="left", size=13):
        ax.text(x, y, text, color=colour, ha=align, va="center", fontsize=size,
                fontfamily="DejaVu Sans Mono", fontweight="bold", zorder=4)

    def draw_label(x, y, w, text, align="left"):
        ax.add_patch(Rectangle((x, y), w, row_h, facecolor="black", edgecolor="#e8e8e8",
                               linewidth=0.65, zorder=3))
        tx = x + (w / 2 if align == "center" else 10)
        draw_text(tx, y + row_h / 2, text, align=align)

    def draw_value(x, y, w, value):
        rgb = (255, 255, 255) if value is None else gust_fill_rgb(value)
        ax.add_patch(Rectangle((x, y), w, row_h, facecolor=tuple(c / 255 for c in rgb),
                               edgecolor="black", linewidth=0.65))
        if value is not None:
            draw_text(x + w / 2, y + row_h / 2, format_number(value), contrast_ink(rgb), "center")

    if archive is None:
        draw_text(margin, 35, "Seasonal BC Peak Gusts by Wind Direction", size=18)
        draw_text(margin, 67, f"{season} Storm Season  ·  km/h", size=15)
        draw_text(margin, 103, f"Summary period: {summary_start:%Y%m%d} – {day:%Y%m%d}")
    else:
        draw_text(margin, 35, "Daily BC Peak Gusts by Wind Direction", size=18)
        draw_text(margin, 67, f"{day:%d %B %Y}  ·  km/h", size=15)
        draw_text(margin, 103, "Daily maximum at each station")
    draw_text(margin, 130, f"Most recent update: {updated_at:%Y%m%d}")

    columns = [(margin + label_w + i * data_w, data_w) for i in range(len(DIRECTION_ORDER))]
    columns.append((margin + table_w - overall_w, overall_w))
    y = first_table_y
    for region, rows in groups:
        draw_label(margin, y, table_w, region)
        y += row_h
        draw_label(margin, y, label_w, "Station")
        for (x, w), header in zip(columns, DIRECTION_ORDER + ["Overall"]):
            draw_label(x, y, w, header, "center")
        y += row_h
        for label, values in rows:
            if label == "Overall":
                y += row_gap
            draw_label(margin, y, label_w, label)
            for (x, w), value in zip(columns, values):
                draw_value(x, y, w, value)
            y += row_h
        y += region_gap

    # Complete the new file before replacing an earlier run in the same hour.
    with NamedTemporaryFile(dir=path.parent, suffix=".png", delete=False) as tmp:
        temp_path = Path(tmp.name)
    try:
        canvas.print_png(str(temp_path))
        temp_path.replace(path)
    finally:
        temp_path.unlink(missing_ok=True)
    return path


# -----------------------------------------------------------------------------
# Main
# -----------------------------------------------------------------------------

def generate_report(start_month, updated_at, automatic=False, *, recheck=False, archive=None):
    if updated_at.tzinfo is not None:
        updated_at = updated_at.astimezone(PACIFIC)
    today = updated_at.date()
    day = today - timedelta(days=1)
    # On July 1, the previous day still closes the preceding storm season.
    start = most_recent_month_start(day, start_month)
    season = storm_season_label(start)
    csv_path = BASE_DIR / f"BCSouthCoastPeakGust_{season}.csv"
    template_path = find_template()
    xlsx_path = workbook_output_path(season)
    if archive is None:
        archive = BASE_DIR / GITHUB_ARCHIVE if automatic else DESKTOP_ARCHIVE
    print(f"Storm season {season}. Summary from {start} through {day}.")
    records = update_records(csv_path, start, day, automatic, recheck)
    seasonal = tables(records, start, day)
    daily = tables(records, day, day)
    counts = {}
    for label, first in (("season", start), ("daily", day)):
        dq = Counter(row["DQ"] for (d, s), row in records.items()
                     if first.isoformat() <= d <= day.isoformat() and s in STATIONS)
        counts[label] = {f"DQ{i}": dq[str(i)] for i in range(1, 5)}
        print(f"  {label} station-days {counts[label]}")
    print_ascii_tables(season, start, today, seasonal[0])
    charts, daily_charts = {}, {}
    for area in PNG_REGIONS:
        path = write_heatmap_png(start, updated_at, area, seasonal[0])
        charts[area] = path.name
        print(f"  PNG {path}")
        path = write_heatmap_png(start, updated_at, area, daily[0], archive)
        daily_charts[area] = path.relative_to(BASE_DIR).as_posix() if automatic else str(path)
        print(f"  PNG {path}")
    row = update_workbook(template_path, xlsx_path, season, start, today, seasonal, daily)
    print(f"  CSV {csv_path}\n  Workbook {xlsx_path} (seasonal block at row {row})")
    return {
        "version": "2.03", "updated_at": updated_at.isoformat(timespec="minutes"),
        "summary_start": start.isoformat(), "season": season, "daily_date": day.isoformat(),
        "csv": csv_path.name, "workbook": xlsx_path.name, "charts": charts,
        "daily_charts": daily_charts, "station_days": counts,
    }


def main():
    import argparse
    parser = argparse.ArgumentParser(description="BC seasonal and daily peak gusts")
    parser.add_argument("--start-month", type=int, choices=range(1, 13))
    parser.add_argument("--recheck", action="store_true",
                        help="Recheck old ECCC and fallback dates as well as the normal refresh.")
    parser.add_argument("--archive", type=Path, help="Override the desktop daily PNG folder.")
    args = parser.parse_args()
    month = args.start_month or prompt_start_month()
    generate_report(month, datetime.now(PACIFIC), recheck=args.recheck, archive=args.archive)


if __name__ == "__main__":
    main()
