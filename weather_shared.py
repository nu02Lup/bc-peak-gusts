"""Shared BC weather archive. Only the laptop writes annual weather files.
Import update() from any project. Times in the data are UTC, years are Pacific.
The GitHub edition imports only the parser, downloader and SWOB peak helpers.
"""
from __future__ import annotations
import contextlib
import csv
import io
import json
import math
import os
from pathlib import Path
import re
import sqlite3
import tempfile
import time
from datetime import date, datetime, timedelta, timezone
from urllib.parse import urlencode

import requests

# ============================ USER SETTINGS =============================
WEATHER_DIRECTORY = Path("/Users/wolfread/Documents/Programming Files/PycharmProjects/WeatherDataForPythonPrograms")
BACKFILL_START = "2026-01-01"     # Pacific, inclusive. Change once here for all clients.
REQUEST_DELAY_SECONDS = 0.55     # Between calls, including pages and retries
TIMEOUT_SECONDS = 100
ATTEMPTS = 3
RECENT_DAYS = 30                 # Public rolling SWOB retention
RECHECK_HOURS = 48               # Late/corrected records; never delete older measurements
CLIMATE_LAG_HOURS = 168          # Allow for slower historical archive updates
IEM_STATION_DAYS = 360           # Bound each METAR query
SWOB_CHUNK_DAYS = 30
CLIMATE_CHUNK_DAYS = 180
INCLUDE_DAILY_SNOW = True        # Raw climate-day snowfall, never converted to hourly rain
GEOMET = "https://api.weather.gc.ca/collections/"
IEM = "https://mesonet.agron.iastate.edu/cgi-bin/request/asos.py"
LOCAL = timezone(timedelta(hours=-7), "Pacific")
UTC = timezone.utc
HOUR = timedelta(hours=1)
DAY = timedelta(days=1)
# Primary climate ID first. Other IDs are used for collocated climate records,
# never as replacement gust sensors. Extend this catalogue for future clients.
STATIONS = {
    "CYHE": ('1113542',),
    "CYXX": ('1100031', '1100032'),
    "CWMM": ('1106178',),
    "CYVR": ('1108395',),
    "CYYJ": ('1018621',),
    "CWLM": ('1018611',),
    "CYCD": ('1025365', '1025369'),
    "CYQQ": ('1021830',),
    "CYPW": ('1046396', '1046395'),
    "CWSK": ('10476F0',),
    "CWLY": ('1114738',),
    "CYKA": ('1163781',),
    "CYLW": ('1123939',),
    "CWSL": ('116FRMN',),
    "CWPR": ('112FN0M',),
    "CWYY": ('1125852',),
    "CWJV": ('1128582',),
    "CYRV": ('1176745',),
    "CWNM": ('1145M29',),
    "CYXC": ('1152105',),
    "CYZT": ('1026271',),
    "CWME": ('1061458',),
    "CBBC": ('1060815',),
    "CYBD": ('1060848', '1060845'),
    "CYWL": ('1098941',),
    "CYCP": ('1160902', '1160898'),
    "CYQZ": ('1096629',),
    "CYXS": ('1096439',),
    "CYZP": ('1057052',),
    "CZMT": ('1054929', '1054921'),
    "CYPR": ('1066482',),
    "CYXT": ('1068134',),
    "CYYD": ('1077499', '1077498'),
    "CYZY": ('1184791',),
    "CYCQ": ('1181513', '1181507'),
    "CYDQ": ('1182289',),
    "CYXJ": ('1183001',),
    "CYYE": ('1192946',),
    "CYDL": ('1192341',),
}
# Multiple origins at the same station/hour remain identifiable in a single CSV.
# Blank means missing. A reported trace is zero with the flag retained.
COLUMNS = """station valid_utc source climate_id report_type speed_kmh direction_deg
gust_kmh gust_dir_deg gust_time_utc gust_period_min temperature_c dewpoint_c
station_pressure_hpa slp_hpa precip_1h_mm precip_6h_mm precip_1h_flag precip_6h_flag
snowfall_1h_cm snowfall_6h_cm snow_depth_cm hourly_min_c hourly_max_c
altimeter_hpa elevation_m metar observation_id climate_day snowfall_24h_cm snow_on_ground_cm
precip_24h_mm rain_24h_mm snow_24h_flag daily_gust_kmh daily_gust_deg""".split()
KEY = COLUMNS[:4]


def path_for(directory, year):
    return Path(directory) / f"WeatherData_PythonPrograms_{year:04d}.csv"


def utc(t):
    if isinstance(t, str):
        t = datetime.fromisoformat(t.replace("Z", "+00:00"))
    return (t if t.tzinfo else t.replace(tzinfo=UTC)).astimezone(UTC)


def iso(t):
    return utc(t).strftime("%Y-%m-%dT%H:%M:%SZ")


def num(value, low=-10000, high=10000):
    try:
        x = float(value)
        return x if math.isfinite(x) and low <= x <= high else None
    except (TypeError, ValueError):
        return None


def swob_row(p, station, cid, identifier=""):
    """Parse ECCC hourly/special reports. Never confuse a peak sustained-wind
    time with a gust time, or snow depth with new snowfall."""
    if str(p.get("clim_id-value") or "") != cid or "-minute-" in identifier:
        return
    stamp = p.get("obs_date_tm") or p.get("date_tm-value")
    if not stamp:
        return
    t = utc(stamp)
    def val(k, unit, lo=0, hi=1000):
        if p.get(k+"-qa") not in (None, 100, "100"):
            return None
        if p.get(k+"-uom") not in (unit, None, ""):
            return None
        return num(p.get(k), lo, hi)
    def direction(k):
        return num(p.get(k), 1, 360) if p.get(k+"-qa") in (None, 100, "100") else None
    def snow(n):
        for name in ("snwfl_amt", "snowfall_amt", "snw_amt", "snowfall", "snwfl", "new_snw_amt"):
            value = val(f"{name}_pst{n}", "cm")
            if value is not None:
                return value
    def precip(n):
        k = "pcpn_amt_pst"+n
        flag = p.get(k+"-data_flag") or ""
        v = val(k, "mm")
        if str(p.get(k)).upper() in ("T", "TRACE") and p.get(k+"-qa") in (100, "100", None):
            return 0, "T"
        return v, flag
    a, af = precip("1hr")
    b, bf = precip("6hrs")
    d = direction("avg_wnd_dir_10m_pst2mts")
    g = val("max_wnd_spd_10m_pst1hr", "km/h")
    deg = direction("wnd_dir_10m_pst1hr_max_spd")
    gt = None
    period = 60
    if g is not None:
        hhmm = val("max_wnd_spd_pst1hr_tm", p.get("max_wnd_spd_pst1hr_tm-uom"), 0, 2359)
        if hhmm is not None and int(hhmm) % 100 < 60:
            guess = t.replace(hour=int(hhmm)//100, minute=int(hhmm)%100, second=0, microsecond=0)
            if guess > t:
                guess -= DAY
            if t-HOUR <= guess <= t:
                gt = guess
    else:
        g = val("max_wnd_gst_spd_10m_pst10mts", "km/h")
        if g is None:
            g = val("max_wnd_spd_10m_pst10mts", "km/h")
        bearing="wnd_dir_10m_pst10mts_max_spd"
        deg = direction(bearing) if p.get(bearing) is not None else d
        period = 10
    depth = val("snw_dpth", "cm")
    return dict(station=station, valid_utc=iso(t), source="SWOB", climate_id=cid,
                speed_kmh=val("avg_wnd_spd_10m_pst2mts","km/h"), direction_deg=d,
                gust_kmh=g, gust_dir_deg=deg if g is not None else None,
                gust_time_utc=iso(gt) if gt else None, gust_period_min=period if g is not None else None,
                station_pressure_hpa=val("stn_pres","hPa",200,1100), slp_hpa=val("mslp","hPa",870,1085),
                temperature_c=val("air_temp","°C",-90,60), dewpoint_c=val("dwpt_temp","°C",-100,60),
                hourly_min_c=val("min_air_temp_pst1hr","°C",-90,60),
                hourly_max_c=val("max_air_temp_pst1hr","°C",-90,60),
                precip_1h_mm=a, precip_6h_mm=b, precip_1h_flag=af, precip_6h_flag=bf,
                snowfall_1h_cm=snow("1hr"), snowfall_6h_cm=snow("6hrs"),
                snow_depth_cm=depth if depth is not None else val("avg_snw_dpth_pst5mts","cm"),
                observation_id=identifier)


def climate_row(p, station, cid, identifier=""):
    if str(p.get("CLIMATE_IDENTIFIER")) != cid or not p.get("UTC_DATE"):
        return
    def val(key, low=0, high=1000):
        if str(p.get(key+"_FLAG")).upper() in ("M","SUSPECT","INVALID"):
            return None
        return num(p.get(key), low, high)
    pressure = val("STATION_PRESSURE",20,110)
    direction = val("WIND_DIRECTION",1,36)
    trace = p.get("PRECIP_AMOUNT_FLAG")
    return dict(station=station, valid_utc=iso(p["UTC_DATE"]), source="Climate", climate_id=cid,
                speed_kmh=val("WIND_SPEED"), direction_deg=direction*10 if direction else None,
                temperature_c=val("TEMP",-90,60), dewpoint_c=val("DEW_POINT_TEMP",-100,60),
                station_pressure_hpa=round(pressure*10,3) if pressure else None,
                precip_1h_mm=0 if trace=="T" else val("PRECIP_AMOUNT"), precip_1h_flag=trace,
                snowfall_1h_cm=val("SNOWFALL_AMOUNT"), observation_id=identifier)


def daily_row(p, station, cid, identifier=""):
    """A date-labelled record. The midnight key is for storage only. Daily
    snow is depth of fresh snowfall in cm, never a water-equivalent input."""
    if str(p.get("CLIMATE_IDENTIFIER")) != cid or not p.get("LOCAL_DATE"):
        return
    day=date.fromisoformat(p["LOCAL_DATE"][:10])
    direction=num(p.get("DIRECTION_MAX_GUST"),1,36)
    return dict(station=station,valid_utc=iso(datetime.combine(day,datetime.min.time(),LOCAL)),
                source="Daily",climate_id=cid,climate_day=day.isoformat(),
                snowfall_24h_cm=num(p.get("TOTAL_SNOW"),0,1000),
                snow_24h_flag=p.get("TOTAL_SNOW_FLAG"),
                snow_on_ground_cm=num(p.get("SNOW_ON_GROUND"),0,2000),
                precip_24h_mm=num(p.get("TOTAL_PRECIPITATION"),0,2000),
                rain_24h_mm=num(p.get("TOTAL_RAIN"),0,2000),
                daily_gust_kmh=num(p.get("SPEED_MAX_GUST"),0,500),
                daily_gust_deg=direction*10 if direction else None,observation_id=identifier)


def metar_rows(text, stations, kind, lo, hi):
    reader = csv.DictReader(s for s in io.StringIO(text.lstrip("\ufeff")) if not s.startswith("#"))
    if not {"station","valid","drct","sknt","gust","metar"} <= set(reader.fieldnames or []):
        raise ValueError("Invalid aviation archive response")
    for v in reader:
        station = v["station"].upper()
        if len(station)==3:
            station="C"+station
        t=utc(v["valid"])
        if station not in stations or not lo <= t < hi:
            continue
        def scaled(k, factor, offset=0):
            x=num(v.get(k))
            return round((x-offset)*factor, 5) if x is not None else None
        raw=v["metar"] or ""
        # Only explicit Canadian metric remarks. Do not treat a US 3/6-hour
        # precipitation group or a depth-on-ground report as an hourly amount.
        def amount(field,units,period):
            m=re.search(r"\b"+field+r"\s+(\d+(?:\.\d+)?)\s*"+units+r"\s+PAST\s+"+period+r"\b",raw)
            return num(m[1],0,1000) if m else None
        yield dict(station=station, valid_utc=iso(t), source="METAR" if kind==3 else "SPECI",
                   climate_id="", report_type=kind, metar=raw, speed_kmh=scaled("sknt",1.852),
                   direction_deg=num(v["drct"],1,360), gust_kmh=scaled("gust",1.852),
                   gust_dir_deg=num(v["drct"],1,360) if num(v["gust"]) else None,
                   temperature_c=scaled("tmpf",5/9,32), dewpoint_c=scaled("dwpf",5/9,32),
                   slp_hpa=num(v.get("mslp"),870,1085),altimeter_hpa=scaled("alti",33.8638867),
                   elevation_m=num(v.get("elevation")),precip_1h_mm=amount("PCPN","MM","(?:1 )?HR"),
                   precip_6h_mm=amount("PCPN","MM","6 HRS?"),
                   snowfall_1h_cm=amount("(?:SNOW|SNOWFALL)","CM","(?:1 )?HR"),
                   snowfall_6h_cm=amount("(?:SNOW|SNOWFALL)","CM","6 HRS?"))


def correction_number(identifier):
    """The same SWOB report may appear as the original, COR1 and COR2 in any order."""
    match=re.search(r"-COR(\d+)-",identifier or "",re.I)
    return int(match[1]) if match else 0


class Client:
    def __init__(self, delay=REQUEST_DELAY_SECONDS, cancel=None):
        self.session=requests.Session()
        self.session.headers.update({"User-Agent":"BC-Weather-Archive/1.0"})
        self.delay=delay
        self.cancel=cancel
        self.last=0

    def wait(self, seconds):
        if self.cancel is not None:
            if self.cancel.wait(max(0,seconds)):
                raise InterruptedError("Cancelled")
        elif seconds>0:
            time.sleep(seconds)

    def fetch(self, url, params, json_response=True):
        for attempt in range(ATTEMPTS):
            self.wait(self.last+self.delay-time.monotonic())
            try:
                r=self.session.get(url,params=params,timeout=(15,TIMEOUT_SECONDS))
                r.raise_for_status()
                return r.json() if json_response else r.content.decode("utf-8-sig")
            except (requests.RequestException,ValueError) as exc:
                status=getattr(getattr(exc,"response",None),"status_code",None)
                if attempt+1==ATTEMPTS or status not in (None,408,429,500,502,503,504):
                    raise
                self.wait((60 if status==429 else 3)*(attempt+1))
            finally:
                self.last=time.monotonic()

    def geomet(self, source, station, cid, lo, hi):
        # Archive searches use station-local calendar days. Pad one day at
        # each end and filter the authoritative UTC time after downloading.
        sw=source=="SWOB"
        q={"f":"json","limit":5000 if sw else 10000}
        if sw:
            q.update({"clim_id-value":cid,"_is-minutely_obs-value":"false",
                      "datetime":iso(lo)+"/"+iso(hi)})
        else:
            q.update(CLIMATE_IDENTIFIER=cid,datetime=f"{(lo-DAY):%Y-%m-%d}/{(hi+DAY):%Y-%m-%d}")
        url=GEOMET+{"SWOB":"swob-realtime","Climate":"climate-hourly","Daily":"climate-daily"}[source]+"/items"
        parser={"SWOB":swob_row,"Climate":climate_row,"Daily":daily_row}[source]
        offset=0
        previous=None
        # Keep only the latest revision at a station/time, even when a
        # correction and its original arrive on different pages.
        corrected={}
        while True:
            if offset:
                q["offset"]=offset
            data=self.fetch(url,q)
            features=data["features"]
            if features and offset and features[0]["id"]==previous:
                raise ValueError("Repeated ECCC page")
            for f in features:
                row=parser(f["properties"],station,cid,f.get("id",""))
                if row and lo<=utc(row["valid_utc"])<hi:
                    if not sw:
                        yield row
                    else:
                        key=row['valid_utc']
                        rank=correction_number(row['observation_id'])
                        if key not in corrected or rank>corrected[key][0]:
                            corrected[key]=rank,row
            offset+=len(features)
            total=data.get("numberMatched")
            if isinstance(total,int) and offset>=total:
                break
            if not isinstance(total,int) and not any(l.get("rel")=="next" for l in data.get("links",[])):
                break
            if not features:
                raise ValueError("Incomplete ECCC page")
            previous=features[0]["id"]
        for rank,row in corrected.values():
            yield row

    def aviation(self, stations, kind, lo, hi):
        params=dict(station=stations,sts=iso(lo),ets=iso(hi),
                    data=["sknt","drct","gust","metar","tmpf","dwpf","alti","mslp"],
                    tz="UTC",format="onlycomma",latlon="no",elev="yes",missing="M",report_type=kind)
        return metar_rows(self.fetch(IEM,params,False),stations,kind,lo,hi)


@contextlib.contextmanager
def writer_lock(directory,cancel=None,progress=print):
    """One producer at a time across projects. OS releases the lock after a crash."""
    directory.mkdir(parents=True,exist_ok=True)
    with (directory/".weather.lock").open("a+b") as f:
        if not f.tell():
            f.write(b"0")
            f.flush()
        waiting=False
        while True:
            try:
                if os.name=="nt":
                    import msvcrt
                    f.seek(0)
                    msvcrt.locking(f.fileno(),msvcrt.LK_NBLCK,1)
                else:
                    import fcntl
                    fcntl.flock(f,fcntl.LOCK_EX | fcntl.LOCK_NB)
                break
            except OSError as ex:
                if ex.errno not in (11,13,35):
                    raise
                if not waiting:
                    progress("Waiting for the other weather downloader to finish…")
                    waiting=True
                if cancel is None:
                    time.sleep(1)
                elif cancel.wait(1):
                    raise InterruptedError("Cancelled")
        yield


def combine(spans):
    merged=[]
    for a,b in sorted(spans):
        if merged and a<=merged[-1][1]:
            merged[-1][1]=max(b,merged[-1][1])
        else:
            merged.append([a,b])
    return merged


def missing(spans,lo,hi,overlap,force):
    """Successful requests, per source and station, distinguish quiet intervals
    from failed ones. Never let a later station hide a gap or an earlier start."""
    if force:
        return [(lo,hi)]
    a=lo
    gaps=[]
    for left,right in spans:
        l,r=utc(left),utc(right)
        if l>=hi:
            break
        if a<l:
            gaps.append((a,min(l,hi)))
        a=max(a,r)
    if a<hi:
        gaps.append((max(lo,a-overlap),hi))
    return combine(gaps)


class Year:
    """Only the CSV holds permanent observations. The hidden JSON is a query
    checklist. Deleting it safely rechecks the sources. Temporary staging is
    disk-backed so the first year's downloads need not fit in RAM."""
    def __init__(self,path,tmp):
        self.path=path
        self.meta=path.with_name("."+path.stem+".coverage.json")
        self.coverage={}
        if path.exists() and self.meta.exists():
            try:
                doc=json.loads(self.meta.read_text(encoding="utf8"))
                if doc.get("csv_stamp")==self.stamp():
                    self.coverage=doc["intervals"]
            except (ValueError,KeyError):
                pass
        self.db=sqlite3.connect(str(tmp))
        self.db.execute("CREATE TABLE delta (key TEXT PRIMARY KEY, row TEXT)")
        self.count=0
        self.changed=False

    def stamp(self):
        s=self.path.stat()
        return [s.st_size,s.st_mtime_ns]

    def accept(self,keys,lo,hi,rows):
        # Keep each response atomic, including all pages of the same query.
        def records():
            for item in rows:
                data=["" if item.get(k) is None else str(item[k]) for k in COLUMNS]
                yield "|".join(data[:4]),json.dumps(data,ensure_ascii=False)
        with self.db:
            before=self.db.total_changes
            self.db.executemany("INSERT OR REPLACE INTO delta VALUES (?,?)",records())
            self.count+=self.db.total_changes-before
        for key in keys:
            self.coverage[key]=combine(self.coverage.get(key,[])+[[iso(lo),iso(hi)]])
        self.changed=True

    def save(self):
        if not self.changed:
            return
        # Preserve unknown fields added by another weather program. Empty new
        # values must not erase a previously reported measurement.
        if self.count or not self.path.exists():
            temp=self.path.with_suffix(".csv.part")
            try:
                with temp.open("w",encoding="utf-8-sig",newline="") as out:
                    w=csv.writer(out)
                    header=COLUMNS
                    if self.path.exists():
                        with self.path.open(encoding="utf-8-sig",newline="") as stream:
                            reader=csv.reader(stream)
                            header=next(reader,[])
                            if header==COLUMNS[:len(header)] and len(header)>=COLUMNS.index("observation_id")+1:
                                header=COLUMNS
                            if header[:len(COLUMNS)]!=COLUMNS:
                                raise ValueError(f"Unknown CSV schema. Existing file left intact: {self.path}")
                            w.writerow(header)
                            for row in reader:
                                if len(row)==COLUMNS.index("observation_id")+1 and header==COLUMNS:
                                    row.extend([""]*(len(COLUMNS)-len(row)))
                                if len(row)!=len(header):
                                    raise ValueError(f"Damaged row {reader.line_num} in {self.path}")
                                key="|".join(row[:4])
                                found=self.db.execute("SELECT row FROM delta WHERE key=?",(key,)).fetchone()
                                if found:
                                    values=json.loads(found[0])
                                    if row[2]=="SWOB":
                                        j=COLUMNS.index("observation_id")
                                        old,new=map(correction_number,(row[j],values[j]))
                                        # A formal correction can retract an earlier measurement.
                                        if new>old:
                                            row[:len(values)]=values
                                        elif new<old:
                                            values=row[:len(values)]
                                    # Direction and minute belong to this gust alone.
                                    if values[7] and (values[7]!=row[7] or values[8]!=row[8]):
                                        row[7:11]=values[7:11]
                                    for i,s in enumerate(values):
                                        if s:
                                            row[i]=s
                                    self.db.execute("DELETE FROM delta WHERE key=?",(key,))
                                w.writerow(row)
                    else:
                        w.writerow(header)
                    for (row,) in self.db.execute("SELECT row FROM delta ORDER BY key"):
                        w.writerow(json.loads(row)+[""]*(len(header)-len(COLUMNS)))
                    out.flush()
                    os.fsync(out.fileno())
                os.replace(temp,self.path)
            finally:
                temp.unlink(missing_ok=True)
        # Commit the checklist AFTER the CSV so interruption can only cause a
        # harmless repeat, never an unrecorded hole.
        tmp=self.meta.with_suffix(".part")
        tmp.write_text(json.dumps(dict(csv_stamp=self.stamp(),intervals=self.coverage)),encoding="utf8")
        os.replace(tmp,self.meta)


def update(directory=WEATHER_DIRECTORY, first=BACKFILL_START, stations=None, *, now=None,
           until=None, force=False, progress=print, cancel=None, client=None,
           sources=None):
    """Update annual files from first (Pacific day) through the current hour.
    Optional aware first/until timestamps restrict a manual window. Checks run
    per source, year, and station. A second launch that hour makes no requests.
    """
    directory=Path(directory)
    if sources is None:
        sources=("SWOB","Climate","METAR","SPECI")+(("Daily",) if INCLUDE_DAILY_SNOW else ())
    sites=list(dict.fromkeys(STATIONS if stations is None else stations))
    if not sites:
        return 0,[]
    if isinstance(first,str):
        first=date.fromisoformat(first)
    start=utc(first) if isinstance(first,datetime) else datetime.combine(first,datetime.min.time(),LOCAL).astimezone(UTC)
    own=client is None
    client=client or Client(cancel=cancel)
    total=0
    errors=[]
    def cancelled():
        return cancel is not None and cancel.is_set()
    try:
        with writer_lock(directory,cancel,progress):
            clock=utc(now or datetime.now(UTC))
            # A half-open upper bound includes the current top-of-hour report.
            stop=clock.replace(minute=0,second=0,microsecond=0)+timedelta(minutes=1)
            if until is not None:
                stop=min(stop,utc(until)+timedelta(minutes=1))
            if start>=stop:
                return 0,[]
            for y in range(stop.astimezone(LOCAL).year,start.astimezone(LOCAL).year-1,-1):
                lo=max(start,utc(datetime(y,1,1,tzinfo=LOCAL)))
                hi=min(stop,utc(datetime(y+1,1,1,tzinfo=LOCAL)))
                with tempfile.TemporaryDirectory(dir=directory) as temp:
                    data=Year(path_for(directory,y),Path(temp)/"delta.db")
                    try:
                        for feed in sources:
                            recent=feed=="SWOB"
                            lower=max(lo,clock.replace(minute=0,second=0,microsecond=0)-RECENT_DAYS*DAY) if recent else lo
                            # Completed calendar days only, with a rolling late-data refresh.
                            last=min(hi,utc(datetime.combine(clock.astimezone(LOCAL).date(),datetime.min.time(),LOCAL))) if feed=="Daily" else hi
                            if lower>=last:
                                continue
                            groups={}
                            for st in sites:
                                cids=STATIONS[st] if feed in ("SWOB","Climate","Daily") else ("",)
                                for cid in cids:
                                    key="/".join([feed,st,cid])
                                    overlap=(CLIMATE_LAG_HOURS if feed in ("Climate","Daily") else RECHECK_HOURS)*HOUR
                                    spans=data.coverage.get(key,[])
                                    # A small end-of-year correction pass per new Pacific day
                                    # while last year's late data can still be published.
                                    if (not force and last==hi and hi<stop and stop-hi<overlap and spans
                                            and not missing(spans,lower,last,overlap,False)):
                                        check=key+"/year-end"
                                        today=clock.astimezone(LOCAL).date().isoformat()
                                        if data.coverage.get(check)!=today:
                                            spans=[[a,min(b,iso(hi-overlap))] for a,b in spans if a<iso(hi-overlap)]
                                    for a,b in missing(spans,lower,last,overlap,force):
                                        groups.setdefault((a,b,cid),[]).append((key,st))
                            for (a,b,cid),jobs in groups.items():
                                group=[s for k,s in jobs]
                                keys=[k for k,s in jobs]
                                days=(SWOB_CHUNK_DAYS if recent else CLIMATE_CHUNK_DAYS) if cid else max(1,IEM_STATION_DAYS//len(group))
                                while b>a:
                                    if cancelled():
                                        return total+data.count,errors+["Cancelled. Completed downloads were kept."]
                                    x=max(a,b-days*DAY)
                                    label=f"{feed} {group[0] if cid else str(len(group))+' stations'} {cid} {x:%d %b %Y} – {b:%d %b %Y}"
                                    progress(label)
                                    try:
                                        if cid:
                                            rows=client.geomet(feed,group[0],cid,x,b)
                                        else:
                                            rows=client.aviation(group,3 if feed=="METAR" else 4,x,b)
                                        data.accept(keys,x,b,rows)
                                        if last==hi and hi<stop and b==hi:
                                            for key in keys:
                                                data.coverage[key+"/year-end"]=clock.astimezone(LOCAL).date().isoformat()
                                    except InterruptedError:
                                        return total+data.count,errors+["Cancelled. Completed downloads were kept."]
                                    except (requests.RequestException,ValueError,KeyError,TypeError,csv.Error) as e:
                                        errors.append(f"{label}: {e}")
                                        progress("Retry on next launch: "+errors[-1])
                                    b=x
                    finally:
                        try:
                            data.save()
                            total+=data.count
                        finally:
                            data.db.close()
    finally:
        if own:
            client.session.close()
    progress(f"Shared weather archive: {total:,} reports received, {len(errors)} failed requests.")
    return total,errors


def gust_candidate(row, cutoff=185.2):
    """Return (representative instant, km/h, degrees, exact minute?). For
    untimed past-hour maxima use the last second of the interval for dating.
    An untimed 00:00 report then belongs to the preceding Pacific day.
    Never invent a precise occurrence time for an interval maximum."""
    st=row["station"]
    if row["source"]!="SWOB" or row["climate_id"]!=STATIONS[st][0]:
        return
    g=num(row.get("gust_kmh"),0,cutoff if cutoff is not None else 999)
    d=num(row.get("gust_dir_deg"),1,360)
    if not g or not d:
        return
    report=utc(row["valid_utc"])
    exact=bool(row.get("gust_time_utc"))
    t=utc(row["gust_time_utc"]) if exact else report-timedelta(seconds=1)
    if report-HOUR<=t<=report:
        return t,g,d,exact


def local_swob(directory,first,last):
    # Include the first report of the next year for the preceding midnight.
    for y in range(first.year,(last+DAY).year+1):
        path=path_for(directory,y)
        if path.exists():
            with path.open(encoding="utf-8-sig",newline="") as f:
                for row in csv.DictReader(f):
                    if row["source"]=="SWOB" and row["station"] in STATIONS:
                        yield row


def github_swob(directory, sites, first, last, *, now=None, client=None, recheck=False, cutoff=185.2):
    """Repository-only, compact SWOB archive. One measured maximum per station
    and completed local day. No desktop files or laptop state needed on Actions.
    Return full observations so the two callers rank them identically."""
    path=Path(directory)/"SWOB_Daily_Peaks.csv"
    winners={}
    high={}
    def consider(r):
        code=r["station"]
        if code not in STATIONS:
            return
        result=gust_candidate(r,cutoff)
        if not result:
            return
        t,speed,deg,exact=result
        day=t.astimezone(LOCAL).date()
        key=code,day
        if day>last:
            return
        rank=(speed,exact,-t.timestamp())
        if key not in winners or rank>winners[key][0]:
            winners[key]=rank,r
        high[code]=max(high.get(code,day),day)
    if path.is_file():
        with path.open(encoding="utf-8-sig",newline="") as f:
            for r in csv.DictReader(f):
                consider(r)
    own=client is None
    client=client or Client()
    lower=max(utc(now or datetime.now(UTC))-RECENT_DAYS*DAY,utc(datetime.combine(first,datetime.min.time(),LOCAL)))
    upper=utc(datetime.combine(last+DAY,datetime.min.time(),LOCAL))+timedelta(minutes=1)
    try:
        for code in sites:
            a=lower
            if code in high and not recheck:
                a=max(a,utc(datetime.combine(high[code],datetime.min.time(),LOCAL))-HOUR)
            if a>=upper:
                continue
            try:
                for row in client.geomet("SWOB",code,STATIONS[code][0],a,upper):
                    if gust_candidate(row,cutoff):
                        consider(row)
            except (requests.RequestException,ValueError,KeyError,TypeError) as exc:
                print(f"  WARNING: {code} SWOB unavailable. Keeping archived data and other sources. {exc}",flush=True)
    finally:
        if own:
            client.session.close()
    tmp=path.with_suffix(".csv.tmp")
    with tmp.open("w",encoding="utf-8",newline="") as f:
        w=csv.DictWriter(f,fieldnames=COLUMNS)
        w.writeheader()
        for key in sorted(winners):
            w.writerow(winners[key][1])
    os.replace(tmp,path)
    return (item[1] for item in winners.values())
