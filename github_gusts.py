"""Prepare the two v2.03 gust pages once per Pacific calendar day."""

import argparse
import json
import shutil
import time
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

# Use the same BC calendar as the v2.03 data program, even on a UTC runner.
PACIFIC = timezone(timedelta(hours=-7), "Pacific")
BASE_DIR = Path(__file__).resolve().parent
LATEST = "latest-report.json"
PUBLIC_IMAGES = {"SouthernBC": "southern-bc.png", "CentralAndNorthBC": "central-and-north-bc.png"}


def pacific_now():
    return datetime.now(PACIFIC)


def read_report():
    try:
        return json.loads((BASE_DIR / LATEST).read_text(encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        return None


def saved_today(report, today, month, *, allow_missing_daily=False):
    """A completed report belongs to the day of the update, and covers yesterday."""
    if not isinstance(report, dict) or report.get("version") not in ("2.02","2.03"):
        return False
    target = today - timedelta(days=1)
    start = date(target.year if month <= target.month else target.year - 1, month, 1)
    try:
        updated = datetime.fromisoformat(report["updated_at"])
        if (updated.tzinfo is None or updated.astimezone(PACIFIC).date() != today
                or report["daily_date"] != target.isoformat()
                or report["summary_start"] != start.isoformat()
                or not report["season"]):
            return False
        names = [report["csv"], report["workbook"]]
        names.extend(report[group][area]
                     for group in (("charts",) if allow_missing_daily else ("charts","daily_charts")) for area in PUBLIC_IMAGES)
        return all(isinstance(name, str) and (BASE_DIR / name).is_file()
                   and (BASE_DIR / name).stat().st_size > 0 for name in names)
    except (KeyError, TypeError, ValueError, OSError):
        return False


def prepare_site(report, site_dir):
    root = BASE_DIR
    site_dir.mkdir(parents=True, exist_ok=True)
    updated = datetime.fromisoformat(report["updated_at"]).astimezone(PACIFIC)
    day = datetime.strptime(report["daily_date"], "%Y-%m-%d")
    start = datetime.strptime(report["summary_start"], "%Y-%m-%d")
    template = (root / "page-template.html").read_text(encoding="utf-8")
    for daily in (False, True):
        group = "daily_charts" if daily else "charts"
        name, other, link = (("daily.html", "index.html", "View seasonal gusts") if daily
                             else ("index.html", "daily.html", "View daily gusts"))
        title = ("Daily" if daily else "Seasonal") + " BC Peak Gusts by Wind Direction"
        period = (f"{day:%A, %d %B %Y}" if daily else
                  f"{report['season']} storm season · {start:%d %b %Y} – {day:%d %b %Y}")
        fields = dict(title=title, other=other, link=link, period=period,
                      updated=updated.strftime("%d %b %Y at %H:%M Pacific"))
        for area, stable in PUBLIC_IMAGES.items():
            source = root / report[group][area]
            # Seasonal links keep their original names. Daily downloads retain
            # the observation date. The whole daily history stays in Git.
            filename = source.name if daily else stable
            shutil.copyfile(source, site_dir / filename)
            fields[area] = filename
        page = template
        for key, value in fields.items():
            page = page.replace("{{" + key + "}}", value)
        (site_dir / name).write_text(page, encoding="utf-8")


def generate(start_month, now):
    # A date check or Pages-only rebuild needs only the Python standard library.
    import BCSouthCoastPeakGust_v2_03 as gusts

    try:
        return gusts.generate_report(start_month, now, automatic=True)
    except gusts.ECCCUnavailable as exc:
        print(f"Data service interrupted. Retrying in 30 seconds. {exc}", flush=True)
        time.sleep(30)
        # Keep the same observation day if a retry crosses midnight.
        return gusts.generate_report(start_month, now, automatic=True)


def run(mode, start_month, site_dir):
    # Read the actual clock once per build, independently of the nominal cron time.
    now = pacific_now()
    report = read_report()
    if (mode != "refresh" and saved_today(report,now.date(),start_month,allow_missing_daily=True)
            and not saved_today(report,now.date(),start_month)):
        # Older workflows published but forgot to commit the two dated images.
        # Rebuild them from the saved report without querying any station.
        import BCSouthCoastPeakGust_v2_03 as gusts
        day=date.fromisoformat(report["daily_date"])
        data=gusts.read_csv_records(BASE_DIR / report["csv"])
        if any((day.isoformat(),st) not in data for st in gusts.STATION_ORDER):
            raise RuntimeError("Saved station-day data incomplete. Use the manual refresh option.")
        when=datetime.fromisoformat(report["updated_at"])
        summary=gusts.tables(data,day,day)[0]
        for area in PUBLIC_IMAGES:
            gusts.write_heatmap_png(date.fromisoformat(report["summary_start"]),when,area,summary,
                                    BASE_DIR / gusts.GITHUB_ARCHIVE)
        if not saved_today(report,now.date(),start_month):
            raise RuntimeError("Cannot restore missing daily images from the saved CSV.")
    if mode != "refresh" and saved_today(report, now.date(), start_month):
        print("Today's saved report is complete. Reusing it without downloading.", flush=True)
        prepare_site(report, site_dir)
        return report

    print(f"Starting {mode} download at {now:%Y-%m-%d %H:%M} Pacific.", flush=True)
    report = generate(start_month, now)
    if not saved_today(report, now.date(), start_month):
        raise RuntimeError("Incomplete report. The next run can try again.")
    prepare_site(report, site_dir)
    # Publish the success record only after both pages and all four charts exist.
    path = BASE_DIR / LATEST
    temp = path.with_suffix(".json.tmp")
    temp.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    temp.replace(path)
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=("scheduled", "manual", "refresh"),
                        help="Only an explicit refresh overrides a completed day.")
    parser.add_argument("--start-month", type=int, choices=range(1, 13), default=7)
    parser.add_argument("--site-dir", type=Path)
    parser.add_argument("--check-only", action="store_true")
    args = parser.parse_args()
    if args.check_only:
        saved = args.mode != "refresh" and saved_today(
            read_report(), pacific_now().date(), args.start_month)
        repair = not saved and args.mode != "refresh" and saved_today(
            read_report(), pacific_now().date(), args.start_month, allow_missing_daily=True)
        print("saved" if saved else "repair" if repair else "download")
        return
    if args.site_dir is None:
        parser.error("--site-dir is required to prepare the site")
    try:
        run(args.mode, args.start_month, args.site_dir)
    except Exception as exc:
        message = " ".join(f"{type(exc).__name__}: {exc}".splitlines())[:600]
        parser.exit(1, message + "\n")


if __name__ == "__main__":
    main()
