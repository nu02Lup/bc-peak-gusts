#!/usr/bin/env python3
"""
British Columbia peak-gust downloader and directional summary for four regions.

Outputs (in the same directory as this script):
  BCSouthCoastPeakGust_YYYY-YY.csv
  PeakGustByWindDirection_BC_FourRegions_YYYY-YY.xlsx
  PeakGusts_SouthernBC_StormSeasonYYYY-YY_Updateyyyymmddhh.png
  PeakGusts_CentralAndNorthBC_StormSeasonYYYY-YY_Updateyyyymmddhh.png

The selected start date sets the reporting window and the CSV and workbook season.
Both PNG names use the July–June storm season and hour of the local update.

The Excel workbook is based on the newest matching example workbook:
  PeakGustByWindDirection_BCSouthCoast_*_Example*.xlsx

Each update appends South Coast, Southern Interior, Central BC and Northern BC
tables to the same worksheet. Three blank rows separate successive updates.
The first four-region update carries forward the old season workbook if present.
The existing seasonal CSV supplies the observation history.

Run this file directly for the interactive desktop report. The companion
github_gusts.py runs the same calculations for GitHub Actions and Pages.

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
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple

try:
    import requests
    from bs4 import BeautifulSoup
    from openpyxl import load_workbook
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
]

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
        "User-Agent": "BCSouthCoastPeakGust/1.9 (personal climate-data downloader)"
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
            clean = {field: row.get(field, "") for field in CSV_FIELDS}
            records[(clean["Date"], clean["Station"])] = clean
    return records


def write_csv_records(csv_path: Path, records: Dict[Tuple[str, str], dict]) -> None:
    rows = sorted(
        records.values(),
        key=lambda r: (r["Date"], STATION_ORDER.index(r["Station"]) if r["Station"] in STATION_ORDER else 999),
    )
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def station_existing_dates(
    records: Dict[Tuple[str, str], dict], station: str
) -> List[date]:
    dates: List[date] = []
    for (date_text, stn) in records.keys():
        if stn != station:
            continue
        try:
            dates.append(date.fromisoformat(date_text))
        except ValueError:
            pass
    return sorted(dates)


def update_csv_from_eccc(
    csv_path: Path,
    summary_start: date,
    today: date,
    automatic: bool = False,
) -> Dict[Tuple[str, str], dict]:
    records = read_csv_records(csv_path)
    recognized = 0
    confirmed_missing = 0
    unknown = 0

    print("\nUpdating ECCC daily peak-gust data...")

    with make_session(automatic) as session:
        for station in STATION_ORDER:
            existing_dates = station_existing_dates(records, station)

            # If a previous script version stored this station under a Climate ID
            # that is no longer one of the configured station threads, force a
            # complete backfill.  This is important when correcting a station
            # assignment (for example YCD/YHE in v1.4), because otherwise the
            # normal rolling refresh could leave older blank/wrong rows in place.
            stored_ids = {
                row.get("ClimateID", "")
                for (date_text, stn), row in records.items()
                if stn == station and row.get("ClimateID", "")
            }
            stale_station_thread = bool(stored_ids - set(STATIONS[station]))

            if stale_station_thread:
                fetch_start = summary_start
                mode = "station-ID correction/backfill"
            elif not existing_dates or existing_dates[0] > summary_start:
                fetch_start = summary_start
                mode = "initial/backfill"
            else:
                fetch_start = max(summary_start, existing_dates[-1] - timedelta(days=REFRESH_DAYS))
                mode = "refresh"

            print(
                f"  {station}: {mode} {fetch_start.isoformat()} through {today.isoformat()}"
            )

            for year, month in month_starts(fetch_start, today):
                try:
                    rows, climate_id = fetch_station_month(session, station, year, month)
                except NoStationReport as exc:
                    confirmed_missing += 1
                    print(f"    Missing station report: {exc}")
                    continue
                except UnrecognizedReport as exc:
                    unknown += 1
                    print(f"    Unrecognized station report: {exc}")
                    continue
                except (requests.RequestException, ECCCUnavailable) as exc:
                    if automatic:
                        raise ECCCUnavailable(f"{station} {year}-{month:02d}: {exc}") from exc
                    print(f"    WARNING: {exc}")
                    continue

                recognized += 1

                # Only merge rows in the requested update range and not in the future.
                merged = 0
                for row in rows:
                    obs_date = date.fromisoformat(row["Date"])
                    if fetch_start <= obs_date <= today:
                        key = (row["Date"], station)
                        previous = records.get(key)
                        # Delayed pages can temporarily drop a reported gust. Keep
                        # the observed pair together until ECCC supplies a new pair.
                        if (automatic and previous and previous["ClimateID"] == climate_id
                                and previous["DirectionCategory"] and previous["PeakGust_km_h"]
                                and not (row["DirectionCategory"] and row["PeakGust_km_h"])):
                            continue
                        records[key] = row
                        merged += 1

                print(
                    f"    {year}-{month:02d}: {merged:2d} daily rows (Climate ID {climate_id})"
                )
                time.sleep(REQUEST_DELAY_SECONDS)

    if automatic and unknown and not (recognized or confirmed_missing):
        # Every response was an unknown page (or HTTP 404/410 across the whole
        # feed). A recognized empty report counts as a successful response.
        raise ECCCUnavailable(f"No ECCC daily table was reachable ({unknown} unrecognized reports)")
    print(f"  Received {recognized} station-month tables, {confirmed_missing} confirmed missing, {unknown} unrecognized.")
    write_csv_records(csv_path, records)
    return records


# -----------------------------------------------------------------------------
# Summary calculations
# -----------------------------------------------------------------------------

def float_or_none(value: str) -> Optional[float]:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def build_group_summary(
    records: Dict[Tuple[str, str], dict],
    stations: List[str],
    summary_start: date,
    today: date,
):
    station_max = {
        station: {direction: None for direction in DIRECTION_ORDER}
        for station in stations
    }

    for row in records.values():
        station = row.get("Station", "")
        if station not in station_max:
            continue

        try:
            obs_date = date.fromisoformat(row.get("Date", ""))
        except ValueError:
            continue
        if not (summary_start <= obs_date <= today):
            continue

        direction = row.get("DirectionCategory", "")
        gust = float_or_none(row.get("PeakGust_km_h", ""))
        if direction not in DIRECTION_ORDER or gust is None:
            continue

        current = station_max[station][direction]
        if current is None or gust > current:
            station_max[station][direction] = gust

    station_overall = {}
    for station in stations:
        values = [v for v in station_max[station].values() if v is not None]
        station_overall[station] = max(values) if values else None

    direction_overall = {}
    for direction in DIRECTION_ORDER:
        values = [
            station_max[station][direction]
            for station in stations
            if station_max[station][direction] is not None
        ]
        direction_overall[direction] = max(values) if values else None

    all_values = [v for v in station_overall.values() if v is not None]
    grand_overall = max(all_values) if all_values else None

    return station_max, station_overall, direction_overall, grand_overall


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
    template_ws, ws, start_row: int, season: str, summary_start: date, today: date, summaries,
) -> None:
    copy_template_rows(template_ws, ws, 1, 3, start_row)
    ws.cell(start_row, 1).value = f"{TITLE_PREFIX}{season} Storm Season"
    ws.cell(start_row + 1, 1).value = f"Summary begins: {summary_start:%Y%m%d}"
    ws.cell(start_row + 2, 1).value = f"Most recent update: {today:%Y%m%d}"

    section_row = start_row + 4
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
        section_row = overall + 2


def update_workbook(
    template_path: Path, output_path: Path, season: str, summary_start: date, today: date, summaries,
) -> int:
    legacy_path = output_path.with_name(f"{LEGACY_XLSX_STEM}_{season}.xlsx")
    history_path = output_path if output_path.exists() else legacy_path
    has_history = history_path.exists()
    template_wb = load_workbook(template_path)
    wb = load_workbook(history_path if has_history else template_path)
    try:
        ws = wb.active
        for row in range(1, ws.max_row + 1):
            if ws.cell(row, 1).value == "Append next table below this row.":
                ws.cell(row, 1).value = None

        start_row = 1
        if has_history:
            last_row = last_meaningful_row(ws)
            if last_row:
                start_row = last_row + GAP_ROWS + 1

        populate_update_block(template_wb.active, ws, start_row, season, summary_start, today, summaries)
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


def write_heatmap_png(summary_start: date, updated_at: datetime, area: str, summaries) -> Path:
    # Agg draws directly to a file on macOS, Windows and headless machines.
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure
    from matplotlib.patches import Rectangle

    season = storm_season_label(updated_at.date())
    path = BASE_DIR / f"PeakGusts_{area}_StormSeason{season}_Update{updated_at:%Y%m%d%H}.png"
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

    draw_text(margin, 35, "Max Gust (km/h) By Wind Direction", size=18)
    draw_text(margin, 67, f"For the {season} Storm Season", size=15)
    draw_text(margin, 103, f"Summary begins: {summary_start:%Y%m%d}")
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

def generate_report(start_month: int, updated_at: datetime, automatic: bool = False) -> dict:
    today = updated_at.date()
    summary_start = most_recent_month_start(today, start_month)
    season = storm_season_label(summary_start)

    print(f"\nSummary start: {summary_start:%Y-%m-%d}")
    print(f"Storm season designation: {season}")

    csv_path = BASE_DIR / f"BCSouthCoastPeakGust_{season}.csv"
    template_path = find_template()
    xlsx_path = workbook_output_path(season)

    records = update_csv_from_eccc(csv_path, summary_start, today, automatic)
    summaries = {
        region: build_group_summary(records, stations, summary_start, today)
        for region, stations in REGIONS.items()
    }

    table_start_row = update_workbook(template_path, xlsx_path, season, summary_start, today, summaries)
    print_ascii_tables(season, summary_start, today, summaries)

    print("\nFiles updated:")
    print(f"  CSV:  {csv_path}")
    print(f"  XLSX: {xlsx_path}")
    charts = {}
    for area in PNG_REGIONS:
        try:
            png_path = write_heatmap_png(summary_start, updated_at, area, summaries)
        except ImportError as exc:
            if automatic:
                raise
            print(f"  PNGs require Matplotlib ({exc}). Install it with:")
            print(f'  "{sys.executable}" -m pip install matplotlib')
            break
        except OSError as exc:
            if automatic:
                raise
            print(f"  {area} PNG could not be saved: {exc}")
        else:
            charts[area] = png_path.name
            print(f"  PNG:  {png_path}")
    print(f"  New spreadsheet update block begins on row {table_start_row}.")

    return {
        "updated_at": updated_at.isoformat(timespec="minutes"),
        "summary_start": summary_start.isoformat(), "season": season,
        "csv": csv_path.name, "workbook": xlsx_path.name, "charts": charts,
    }


def main() -> None:
    start_month = prompt_start_month()
    generate_report(start_month, datetime.now())


if __name__ == "__main__":
    main()
