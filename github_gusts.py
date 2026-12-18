"""Run one GitHub morning update and prepare the seasonal and daily Pages views."""

import argparse
import json
import shutil
import time
from datetime import datetime, time as clock_time, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import BCSouthCoastPeakGust_v2_02 as gusts

PACIFIC = ZoneInfo("America/Vancouver")
SLOTS = ((6, 35), (7, 5), (7, 35), (8, 5), (8, 35), (9, 5))
LATEST = "latest-report.json"
PUBLIC_IMAGES = {"SouthernBC": "southern-bc.png", "CentralAndNorthBC": "central-and-north-bc.png"}


def pacific_now():
    return datetime.now(PACIFIC)


def run_scheduled(day, start_month):
    """A slot is valid for its named minute. An attempt already in progress can finish."""
    failures = 0
    for hour, minute in SLOTS:
        slot = datetime.combine(day, clock_time(hour, minute), tzinfo=PACIFIC)
        now = pacific_now()
        if now < slot:
            print(f"Waiting for the {slot:%H:%M} Pacific attempt.", flush=True)
        while now < slot:
            time.sleep(min(60, (slot - now).total_seconds()))
            now = pacific_now()
        if now >= slot + timedelta(minutes=1):
            print(f"The {slot:%H:%M} slot has passed.", flush=True)
            continue
        print(f"Starting the {slot:%H:%M} Pacific download.", flush=True)
        try:
            return gusts.generate_report(start_month, now, automatic=True)
        except gusts.ECCCUnavailable as exc:
            failures += 1
            print(f"Data connection or service failure at {now:%H:%M}: {exc}", flush=True)
    raise gusts.ECCCUnavailable(
        f"Today's attempt window has closed ({failures} failed downloads). "
        "The last published report stays online. The next scheduled attempt is tomorrow at 06:35 Pacific."
    )


def saved_today(report, today, month):
    if not report or report.get("version") != "2.02":
        return False
    target = today - timedelta(days=1)
    if (report.get("daily_date") != target.isoformat()
            or report.get("summary_start") != gusts.most_recent_month_start(target, month).isoformat()):
        return False
    names = [report.get(k) for k in ("csv", "workbook")]
    names.extend(report.get(group, {}).get(area)
                 for group in ("charts", "daily_charts") for area in PUBLIC_IMAGES)
    return all(name and (gusts.BASE_DIR / name).is_file() for name in names)


def prepare_site(report, site_dir):
    root = gusts.BASE_DIR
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


def run(mode, start_month, site_dir):
    today = pacific_now().date()
    latest = gusts.BASE_DIR / LATEST
    report = json.loads(latest.read_text(encoding="utf-8")) if latest.exists() else None
    if mode == "scheduled" and saved_today(report, today, start_month):
        print("Today's report is already saved. Reusing it for publication.", flush=True)
        prepare_site(report, site_dir)
        return
    if mode == "scheduled":
        report = run_scheduled(today, start_month)
    else:
        print("Starting a single manual download.", flush=True)
        report = gusts.generate_report(start_month, pacific_now(), automatic=True)
    prepare_site(report, site_dir)
    latest.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=("scheduled", "manual"))
    parser.add_argument("--start-month", type=int, choices=range(1, 13), default=7)
    parser.add_argument("--site-dir", type=Path, required=True)
    args = parser.parse_args()
    try:
        run(args.mode, args.start_month, args.site_dir)
    except gusts.ECCCUnavailable as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    main()
