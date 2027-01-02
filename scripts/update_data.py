#!/usr/bin/env python3
"""
Update the Germany EV/car-market datasets used by index.html.

Design goals
------------
* Prefer authoritative/public German sources where practical.
* Never replace a valid local dataset with an empty/obviously broken parse.
* Keep the site working when an upstream website changes or is temporarily down.
* Preserve missing values as missing. Do not interpolate or manufacture data.
* Record source/check status in data/metadata.json.

The script is intentionally defensive because KBA/BAFA Excel layouts can change.
When a parser cannot validate a new source, it logs the error and keeps the last
known-good JSON unchanged.

Run:
    python scripts/update_data.py --data-dir data
    python scripts/update_data.py --data-dir data --verbose
    python scripts/update_data.py --data-dir data --no-network   # validation only
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import math
import re
import sys
import time
from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import urljoin
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError
from openpyxl.utils.exceptions import InvalidFileException

if __package__:
    from .validate_data import validate_used
else:
    from validate_data import validate_used

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
import pdfplumber


USER_AGENT = "germany-ev-market-data-updater/1.0 (+GitHub Pages research project)"
TIMEOUT = 15
GERMANY_CSV = "https://raw.githubusercontent.com/robbieandrew/robbieandrew.github.io/master/carsales/data/all_carsales_monthly.csv"
ADAC_NEW = "https://www.adac.de/news/neuzulassungen-kba/"
BNETZA = "https://www.bundesnetzagentur.de/DE/Fachthemen/ElektrizitaetundGas/E-Mobilitaet/artikel.html"
BNETZA_PAGES = (BNETZA, BNETZA.replace("artikel.html", "DownloadundKontakt.html"),
                BNETZA.replace("artikel.html", "Ladesaeulenkarte/start.htm"))
BNETZA_WORKBOOK = BNETZA.replace("artikel.html", "_DL/Ladesaeuleninfrastruktur.xlsx?__blob=publicationFile")
IPHE_GERMANY = "https://www.iphe.net/archives/germany"
BAFA_BASE = "https://www.bafa.de/SharedDocs/Downloads/DE/Energie/Mineraloel/"
KBA_BASE = "https://www.kba.de/SharedDocs/Downloads/DE/Statistik/Fahrzeuge"

CANONICAL = ("Diesel", "Petrol", "NonPluginHybrid", "PluginHybrid", "BatteryElectric", "Hydrogen", "Others")
MONTH_EN = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
MONTH_DE = {
    "januar":1,"februar":2,"märz":3,"maerz":3,"april":4,"mai":5,"juni":6,
    "juli":7,"august":8,"september":9,"oktober":10,"november":11,"dezember":12,
}

session = requests.Session()
session.headers.update({"User-Agent": USER_AGENT, "Accept-Language": "de-DE,de;q=0.9,en;q=0.7"})


@dataclass
class Outcome:
    ok: bool
    changed: bool = False
    latest: str | None = None
    note: str = ""
    source: str = ""
    error: str | None = None


def now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def log(msg: str, verbose: bool = True) -> None:
    if verbose:
        print(msg, flush=True)


def load_json(path: Path, default: Any) -> Any:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return deepcopy(default)


def write_json_if_changed(path: Path, obj: Any) -> bool:
    new = json.dumps(obj, ensure_ascii=False, indent=2, sort_keys=False) + "\n"
    old = path.read_text(encoding="utf-8") if path.exists() else None
    if old == new:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(new, encoding="utf-8")
    tmp.replace(path)
    return True


def get(url: str, *, binary: bool = False) -> bytes | str:
    last = None
    for attempt in range(2):
        try:
            r = session.get(url, timeout=TIMEOUT)
            # Missing monthly files are normal; do not waste retries on 4xx
            # except rate limiting.
            if 400 <= r.status_code < 500 and r.status_code != 429:
                raise RuntimeError(f"HTTP {r.status_code}")
            r.raise_for_status()
            if binary:
                return r.content
            r.encoding = r.apparent_encoding or r.encoding or "utf-8"
            return r.text
        except Exception as e:
            last = e
            if "HTTP 4" in str(e) and "429" not in str(e):
                break
            if attempt < 1:
                time.sleep(1.2)
    raise RuntimeError(f"GET failed: {url} ({last})")


def parse_number(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)) and math.isfinite(float(value)):
        return float(value)
    s = str(value).strip().replace("\xa0", " ")
    if not s or s in {"-", "–", "—", "n.v.", "n/a"}:
        return None
    s = re.sub(r"[^\d,.\-]", "", s)
    if not s:
        return None
    # German-formatted integers/decimals.
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        tail = s.rsplit(",", 1)[-1]
        s = s.replace(".", "")
        s = s.replace(",", "." if len(tail) != 3 else "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    elif s.count(".") == 1 and len(s.rsplit(".",1)[-1]) == 3:
        s = s.replace(".", "")
    try:
        v = float(s)
        return v if math.isfinite(v) else None
    except ValueError:
        return None


def german_int(s: str) -> int:
    return int(re.sub(r"[^\d]", "", s))


def ym_key(year: int, month: int) -> str:
    return f"{year:04d}{month:02d}"


def canonical_fuel(name: str) -> str | None:
    n = re.sub(r"[^a-z0-9]+", "", name.lower())
    if n in {"diesel"}: return "Diesel"
    if n in {"petrol","gasoline","benzin"}: return "Petrol"
    if n in {"nonpluginhybrid","hev","hybridwithoutplugin","hybridohneplugin"}: return "NonPluginHybrid"
    if n in {"pluginhybrid","phev"}: return "PluginHybrid"
    if n in {"batteryelectric","bev","electric","elektro"}: return "BatteryElectric"
    if n in {"hydrogen","fuelcell","fcev","wasserstoff"}: return "Hydrogen"
    if n in {"others","other","sonstige","lpg","lpgblend","cng"}: return "Others"
    return None


def validate_new_rows(rows: list[dict]) -> None:
    if len(rows) < 100:
        raise ValueError(f"new-registration series too short ({len(rows)} rows)")
    by_month: dict[str, list[dict]] = {}
    for r in rows:
        if r.get("fuel") not in CANONICAL:
            continue
        if not isinstance(r.get("value"), (int, float)) or r["value"] < 0:
            raise ValueError("invalid new-registration value")
        by_month.setdefault(str(r["ym"]), []).append(r)
    if not by_month:
        raise ValueError("no months in new-registration data")
    for k, vals in list(sorted(by_month.items()))[-12:]:
        total = sum(float(x["value"]) for x in vals)
        if not (50_000 <= total <= 500_000):
            raise ValueError(f"implausible new-registration total {total:g} for {k}")


def update_new_registrations(path: Path, verbose: bool) -> Outcome:
    existing = load_json(path, {"schema_version": 1, "rows": []})
    old_rows = existing.get("rows", [])
    merged = {(str(r["ym"]), r["fuel"]): r for r in old_rows if r.get("fuel") in CANONICAL}

    # Long-run consolidated series. This is very useful for history and is
    # cross-checked/overlaid with a current KBA-derived monthly summary below.
    text = get(GERMANY_CSV)
    reader = csv.DictReader(io.StringIO(text))
    source_rows = 0
    source_agg: dict[tuple[str,str], int] = {}
    for row in reader:
        if str(row.get("Country", "")).strip().lower() != "germany":
            continue
        fuel = canonical_fuel(str(row.get("Fuel", "")))
        if not fuel:
            continue
        raw_ym = str(row.get("YYYYMM", "")).replace(".0", "")
        if not re.fullmatch(r"\d{6}", raw_ym):
            continue
        value = parse_number(row.get("Value"))
        if value is None or value < 0:
            continue
        y, m = int(raw_ym[:4]), int(raw_ym[4:])
        if not 1 <= m <= 12:
            continue
        # Multiple minor-fuel categories can map to "Others"; add them rather
        # than allowing the last row to overwrite the earlier one.
        source_agg[(raw_ym, fuel)] = source_agg.get((raw_ym, fuel), 0) + int(round(value))
        source_rows += 1

    if source_rows < 100:
        raise ValueError(f"historical source returned only {source_rows} Germany rows")
    for (raw_ym, fuel), value in source_agg.items():
        y, m = int(raw_ym[:4]), int(raw_ym[4:])
        merged[(raw_ym, fuel)] = {"ym": raw_ym, "year": y, "month": m, "fuel": fuel, "value": value}

    # Try to overlay the latest public KBA-derived figures from ADAC's rolling
    # KBA page. This avoids waiting for the consolidated history file when a
    # fresh German month has just been published.
    overlay_note = ""
    try:
        html = get(ADAC_NEW)
        text_clean = BeautifulSoup(html, "html.parser").get_text(" ", strip=True)
        lower = text_clean.lower()
        # Locate the most recent month/year explicitly mentioned around "Neuzulassungen".
        month_year = None
        for name, num in MONTH_DE.items():
            matches = list(re.finditer(rf"\b{name}\s+(20\d{{2}})\b", lower))
            if matches:
                yr = int(matches[-1].group(1))
                cand = (yr, num)
                if month_year is None or cand > month_year:
                    month_year = cand
        # Current ADAC wording has stable category phrases. Keep regexes narrow;
        # if any required category is missing we simply do not overlay.
        def first_int(patterns: Iterable[str]) -> int | None:
            for p in patterns:
                m = re.search(p, text_clean, flags=re.I)
                if m:
                    return german_int(m.group(1))
            return None

        bev = first_int([r"wurden\s+([\d.\s]+)\s+E-Autos", r"([\d.\s]+)\s+E-Autos.*?neu", r"Elektro.*?([\d.\s]+)\s+(?:Neuzulassungen|E-Autos)"])
        hev = first_int([r"Hybride\s+mit\s+([\d.\s]+)\s+Neuzulassungen", r"Hybrid(?:e)?.{0,30}?([\d.\s]+)\s+Neuzulassungen"])
        petrol = first_int([r"Benziner\s+mit\s+([\d.\s]+)\s+Zulassungen", r"Benziner.{0,30}?([\d.\s]+)\s+(?:Zulassungen|Neuanmeldungen)"])
        phev = first_int([r"Plug.?in.Hybrid(?:e)?.{0,40}?([\d.\s]+)\s+(?:Neuanmeldungen|Neuzulassungen)", r"([\d.\s]+)\s+Plug.?in.Hybrid"])
        diesel = first_int([r"Diesel(?:fahrzeuge)?.{0,50}?([\d.\s]+)\s+(?:Anmeldungen|Zulassungen)", r"Diesel.{0,30}?([\d.\s]+)\s+(?:Anmeldungen|Zulassungen)"])
        total = first_int([r"insgesamt\s+([\d.\s]+)\s+(?:neue\s+)?Pkw", r"([\d.\s]+)\s+(?:Pkw-)?Neuzulassungen"])
        if month_year and all(v is not None for v in (bev, hev, petrol, phev, diesel, total)):
            y, m = month_year
            main = {"BatteryElectric":bev,"NonPluginHybrid":hev,"Petrol":petrol,"PluginHybrid":phev,"Diesel":diesel}
            other = total - sum(main.values())
            if 0 <= other <= max(15_000, int(total * 0.08)):
                main["Hydrogen"] = 0
                main["Others"] = other
                ym = ym_key(y,m)
                for fuel, value in main.items():
                    merged[(ym, fuel)] = {"ym":ym,"year":y,"month":m,"fuel":fuel,"value":int(value)}
                overlay_note = f" Current month overlaid from ADAC's KBA-derived page: {y}-{m:02d}."
    except Exception as e:
        overlay_note = f" Current-month overlay skipped: {e}"

    rows = sorted(merged.values(), key=lambda r: (r["ym"], CANONICAL.index(r["fuel"])))
    validate_new_rows(rows)
    latest = max(r["ym"] for r in rows)
    obj = deepcopy(existing)
    obj.update({
        "schema_version": 1,
        "updated_at": now_iso(),
        "latest": f"{latest[:4]}-{latest[4:]}",
        "source": {
            "history": "Robbie Andrew consolidated monthly car-sales dataset (German rows; official registration sources collated)",
            "current_overlay": "ADAC rolling KBA summary when a complete latest-month parse is available",
            "history_url": GERMANY_CSV,
            "current_url": ADAC_NEW,
        },
        "rows": rows,
    })
    changed = write_json_if_changed(path, obj)
    return Outcome(True, changed, obj["latest"], f"{len(rows)} rows.{overlay_note}", GERMANY_CSV)


# ---------- KBA FZ 9 used transfers ----------

def workbook_from_bytes(content: bytes):
    return load_workbook(io.BytesIO(content), data_only=True, read_only=True)


def row_text(values: Iterable[Any]) -> str:
    return " | ".join("" if v is None else str(v) for v in values)


def kba_candidate_urls(series: str, year: int, month: int) -> list[str]:
    stem = f"{series.lower()}_{year}{month:02d}.xlsx"
    folder = series.upper()
    return [
        f"{KBA_BASE}/{folder}/{stem}?__blob=publicationFile&v={v}"
        for v in (4,3,2,1)
    ]


def download_first(urls: Iterable[str]) -> tuple[bytes, str]:
    last = None
    for url in urls:
        try:
            b = get(url, binary=True)
            if isinstance(b, bytes) and len(b) > 10_000 and b[:2] == b"PK":
                return b, url
        except Exception as e:
            last = e
    raise RuntimeError(str(last or "no candidate URL succeeded"))


def fz9_text(value: Any) -> str:
    return " ".join(str(value).casefold().split()) if value is not None else ""


def fz9_count(value: Any) -> int:
    if type(value) not in (int, float) or not math.isfinite(value) or value < 0 or int(value) != value:
        raise ValueError(f"invalid FZ 9 count: {value!r}")
    return int(value)


def fz9_rows(workbook, sheet: str, month: str, title_suffix: str, columns: int) -> list:
    rows = list(workbook[sheet].iter_rows(max_col=columns, values_only=True))
    heading = f"{sheet.lower()} besitzumschreibungen von personenkraftwagen im {month} {title_suffix}"
    if not any(fz9_text(row[1]) == heading for row in rows[:8]):
        raise ValueError(f"{sheet}: expected monthly Pkw heading for {month}")
    return rows


def extract_fz9_total(workbook, month: str) -> int:
    # FZ 9.1 has monthly counts in C and year-to-date counts in E.
    rows = fz9_rows(workbook, "FZ 9.1", month, "nach marken", 3)
    if not any(fz9_text(b) == "marke" and fz9_text(c) == month
               and fz9_text(rows[i + 1][2]) == "anzahl"
               for i, (_, b, c) in enumerate(rows[:-1])):
        raise ValueError("FZ 9.1: monthly count column not found")
    candidates = [fz9_count(c) for _, b, c in rows if fz9_text(b) == "insgesamt"]
    if len(candidates) != 1 or not 150_000 <= candidates[0] <= 900_000:
        raise ValueError("FZ 9.1: missing, ambiguous or implausible monthly Pkw total")
    return candidates[0]


def extract_fz9_drivetrains(workbook, month: str, total: int) -> dict[str, int]:
    # FZ 9.2 (not FZ 9.2.1) is the month, D is the total across emissions classes.
    rows = fz9_rows(workbook, "FZ 9.2", month, "nach kraftstoffarten, hubraum und emissionsklassen", 4)
    start = [i for i, (_, b, c, d) in enumerate(rows)
             if (fz9_text(b), fz9_text(c), fz9_text(d)) == ("kraftstoffart", "hubraum", "insgesamt")]
    end = [i for i, (_, b, _, _) in enumerate(rows) if fz9_text(b) == "insgesamt"]
    if len(start) != 1 or len(end) != 1 or end[0] <= start[0]:
        raise ValueError("FZ 9.2: monthly fuel table boundaries not found")
    if fz9_count(rows[end[0]][3]) != total:
        raise ValueError("FZ 9.2: Pkw total disagrees with FZ 9.1")
    labels = {"elektro (bev)": "BatteryElectric", "hybrid": "Hybrid",
              "darunter plug-in": "PluginHybrid", "sonstige": "Other"}
    counts: dict[str, int] = {}
    block = None
    for _, b, c, d in rows[start[0] + 1:end[0]]:
        label, detail = fz9_text(b), fz9_text(c)
        key = None
        if label:
            block = {"benzin": "Petrol", "diesel": "Diesel"}.get(label)
            key = labels.get(label)
            if label.startswith("flüssiggas (lpg)"):
                key = "LPG"
            if label.startswith("erdgas (cng)"):
                key = "CNG"
        if block and detail == "zusammen":
            key = block
            block = None
        if key:
            if key in counts:
                raise ValueError(f"FZ 9.2: duplicate {key} row")
            counts[key] = fz9_count(d)
    if set(counts) != {"Petrol", "Diesel", "BatteryElectric", "Hybrid", "PluginHybrid", "LPG", "CNG", "Other"}:
        raise ValueError("FZ 9.2: incomplete monthly drivetrain counts")
    phev = counts.pop("PluginHybrid")
    if sum(counts.values()) != total or phev > counts["Hybrid"]:
        raise ValueError("FZ 9.2: drivetrain counts do not reconcile with Pkw total")
    return {"Petrol": counts["Petrol"], "Diesel": counts["Diesel"],
            "BatteryElectric": counts["BatteryElectric"], "PluginHybrid": phev,
            "NonPluginHybrid": counts["Hybrid"] - phev,
            "Others": counts["LPG"] + counts["CNG"] + counts["Other"]}


USED_KEYS = ("Petrol", "Diesel", "NonPluginHybrid", "PluginHybrid", "BatteryElectric", "Others")
USED_HISTORY_START = "202601"


def shift_month(ym: str, offset: int) -> str:
    year, month = int(ym[:4]), int(ym[4:])
    y, m = divmod(year * 12 + month - 1 + offset, 12)
    return ym_key(y, m + 1)


def month_range(start: str, end: str) -> list[str]:
    result = []
    while start <= end:
        result.append(start)
        start = shift_month(start, 1)
    return result


def expected_used_month(now: datetime) -> str:
    # FZ 9 workbooks may lag the first press release: the 20th is a local
    # grace-period policy, not an official KBA publication deadline.
    return shift_month(ym_key(now.year, now.month), -1 if now.day >= 20 else -2)


def iso_month(ym: str | None) -> str | None:
    return ym[:4] + "-" + ym[4:] if ym else None


def update_used_transfers(path: Path, new_path: Path, verbose: bool, *, backfill_from: str | None = None) -> Outcome:
    obj = load_json(path, {"schema_version": 1, "drivetrain_shares": [], "market_totals": []})
    shares = {str(r["ym"]): r for r in obj.get("drivetrain_shares", [])}
    totals = {str(r["ym"]): r for r in obj.get("market_totals", [])}
    status = deepcopy(obj.get("month_status", {}))
    new_month_total: dict[str, int] = {}
    for r in load_json(new_path, {"rows": []}).get("rows", []):
        key = str(r["ym"])
        new_month_total[key] = new_month_total.get(key, 0) + int(r["value"])

    now = datetime.now(timezone.utc)
    checked = now_iso()
    current = ym_key(now.year, now.month)
    expected = expected_used_month(now)
    start = min([obj.get("coverage_start", USED_HISTORY_START), *totals])
    if backfill_from:
        if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", backfill_from) or backfill_from.replace("-", "") > current:
            raise ValueError("--used-from must be a non-future YYYY-MM")
        start = min(start, backfill_from.replace("-", ""))

    # Every month in coverage is tracked. Recheck the latest seven months,
    # retry all older gaps/legacy data, and optionally revalidate a longer range.
    for ym in month_range(start, max(expected, max(totals, default=expected))):
        state = status.setdefault(ym, {})
        state.setdefault("total", "unverified" if ym in totals else "missing")
        state.setdefault("split", "unverified" if ym in shares else "missing")
    pending = {ym for ym, state in status.items()
               if state.get("total") != "validated" or state.get("split") != "validated"}
    planned = set(month_range(max(start, shift_month(current, -6)), current)) | pending
    if backfill_from:
        planned.update(month_range(backfill_from.replace("-", ""), current))
    total_months, detailed_months = [], []
    names = {number: name for name, number in MONTH_DE.items() if name != "maerz"}

    for ym in sorted(planned):
        yy, mm = int(ym[:4]), int(ym[4:])
        month = f"{names[mm]} {yy}"
        state = status.setdefault(ym, {"total": "missing", "split": "missing"})
        old_total = totals.get(ym, {}).get("Used")
        old_split = shares.get(ym)
        old_split_proven = bool(old_split and old_split.get("denominator") == old_total
                                and state.get("split") in {"validated", "retained"})
        total_ok = False
        state.pop("issue", None)
        try:
            content, url = download_first(kba_candidate_urls("FZ9", yy, mm))
            workbook = workbook_from_bytes(content)
            try:
                total = extract_fz9_total(workbook, month)
                totals[ym] = {"ym": ym, "label": MONTH_EN[mm - 1], "year": yy, "month": mm,
                              "Used": total, "New": new_month_total.get(ym, totals.get(ym, {}).get("New"))}
                state.update(total="validated", total_source=url, total_validated_at=checked)
                total_months.append(ym)
                total_ok = True
                parsed = extract_fz9_drivetrains(workbook, month, total)
                shares[ym] = {"ym": ym, "year": yy, "month": mm, "total": 100.0,
                              "denominator": total, "counts": parsed,
                              **{k: round(n / total * 100, 4) for k, n in parsed.items()}}
                state.update(split="validated", split_source=url, split_validated_at=checked)
                detailed_months.append(ym)
            finally:
                workbook.close()
        except (ValueError, KeyError, RuntimeError, OSError, BadZipFile, InvalidFileException, ParseError) as e:
            log(f"[used] {ym}: {e}", verbose)
            state["issue"] = str(e)
            if not total_ok:
                state["total"] = ("retained" if state.get("total") in {"validated", "retained"} and ym in totals
                                  else "unverified" if ym in totals else "missing")
            # A previously validated split is safe to retain ONLY on the same
            # denominator. A revised total invalidates it until revalidated.
            if old_split_proven and old_total == totals.get(ym, {}).get("Used"):
                state["split"] = "retained"
            else:
                shares.pop(ym, None)
                state["split"] = "invalidated" if old_split or state.get("split") == "invalidated" else "missing"
                state.pop("split_source", None)
                state.pop("split_validated_at", None)

    # Do not advertise months that are not due yet and have no observations.
    status = {ym: state for ym, state in status.items() if ym <= expected or ym in totals or ym in shares}
    for ym, r in totals.items():
        if ym in new_month_total:
            r["New"] = new_month_total[ym]
    out = deepcopy(obj)
    out.update(schema_version=2, checked_at=checked, coverage_start=start,
               expected_through=expected, month_status=dict(sorted(status.items())),
               drivetrain_shares=sorted(shares.values(), key=lambda r: r["ym"]),
               market_totals=sorted(totals.values(), key=lambda r: r["ym"]))
    valid_totals = [ym for ym in totals if status.get(ym, {}).get("total") in {"validated", "retained"}]
    out["latest_total"] = iso_month(max(valid_totals, default=None))
    out["latest_detailed"] = iso_month(max(shares, default=None))
    latest_url = status.get(max(valid_totals, default=""), {}).get("total_source")
    out["source"] = {"name": "KBA FZ 9", "url": latest_url or f"{KBA_BASE}/FZ9/"}
    out["quality_note"] = ("FZ 9.1 monthly Pkw totals; FZ 9.2 exact category counts. "
                           "Only reconciled splits are published; month_status records retained, missing or invalidated data.")
    if any(out[k] != obj.get(k) for k in ("market_totals", "drivetrain_shares")):
        out["updated_at"] = checked
    validate_used(out)
    changed = write_json_if_changed(path, out)
    latest = f"{out['latest_total'] or '?'} total / {out['latest_detailed'] or '?'} drivetrain"
    note = (f"Validated monthly Pkw totals (FZ 9.1): {', '.join(total_months) or 'none'}. "
            f"Validated monthly drivetrain splits (FZ 9.2): {', '.join(detailed_months) or 'none'}.")
    warnings = []
    for field, label in (("total", "Pkw totals"), ("split", "Drivetrain data")):
        gaps = [ym for ym in month_range(start, max(expected, max(totals, default=expected)))
                if status.get(ym, {}).get(field) != "validated"]
        if gaps:
            warnings.append(f"{label} may be stale, missing or unverified: {', '.join(gaps)}.")
    partial = sorted(set(total_months) - set(detailed_months))
    if partial:
        warnings.append("Pkw totals validated, drivetrain not validated: " + ", ".join(partial) + ".")
    if warnings:
        return Outcome(False, changed, latest, note, out["source"]["url"], " ".join(warnings) + " " + note)
    return Outcome(True, changed, latest, note, out["source"]["url"])


# ---------- BAFA road fuels ----------

BAFA_INDEX = "https://www.bafa.de/DE/Energie/Rohstoffe/Mineraloelstatistik/mineraloel_node.html"
BAFA_SECTION = re.compile(r"(?:\d+\.\s*)?Entwicklung der Inlandsablieferungen", re.I)
BAFA_LABELS = {"dieselkraftstoff": "Diesel", "ottokraftstoff": "Petrol", "motorenbenzin": "Petrol"}


def bafa_label(value: Any) -> str | None:
    return BAFA_LABELS.get(str(value).strip().rstrip("*").strip().casefold())


def extract_bafa_xlsx(content: bytes, year: int | None = None,
                      month: int | None = None) -> tuple[float | None, float | None]:
    wb = workbook_from_bytes(content)
    if year is not None:
        periods = set()
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=12, values_only=True):
                period = re.search(r"Monat\s*:\s*([A-Za-zÄÖÜäöü]+)\s+(\d{4})", row_text(row), re.I)
                if period:
                    periods.add((int(period[2]), MONTH_DE.get(period[1].casefold())))
        if periods != {(year, month)}:
            raise ValueError("BAFA workbook report period does not match request")
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        for start, row in enumerate(rows):
            dedicated_sheet = BAFA_SECTION.fullmatch(ws.title.strip())
            if not any(BAFA_SECTION.fullmatch(str(v).strip()) for v in row):
                if start != 0 or not dedicated_sheet:
                    continue
            if not any(re.search(r"Mengenangaben in Tonnen", row_text(r), re.I)
                       for r in rows[start:start + 10]):
                continue
            for i, header in enumerate(rows[start:start + 12], start):
                monthly = [j for j, v in enumerate(header)
                           if str(v).strip().casefold() == "berichtsmonat"]
                if not monthly:
                    continue
                col = monthly[0]
                values = {}
                for vals in rows[i + 1:i + 22]:
                    if any(re.match(r"^\d+\.\s+(?:Entwicklung|Details) ", str(v).strip())
                           or str(v).strip().casefold() == "schmiermittel" and
                           any(str(x).strip().casefold() == "berichtsmonat" for x in vals)
                           for v in vals if v is not None):
                        break
                    key = next((bafa_label(v) for v in vals[:col] if bafa_label(v)), None)
                    if key is not None:
                        if key in values:
                            return None, None
                        n = parse_number(vals[col])
                        values[key] = n / 1000 if n is not None else None
                if values:
                    return values.get("Diesel"), values.get("Petrol")
    return None, None


def bafa_decoded_chars(page: Any):
    """BAFA 2026 Arial Identity-H PDFs without ToUnicode use original glyph IDs.
    Restrict the verified Arial mapping to that font; unknown glyphs stay invalid.
    """
    chars = getattr(page, "chars", [])
    if not any(re.fullmatch(r"\(cid:\d+\)", c["text"]) for c in chars):
        return None
    decoded = []
    for c in chars:
        match = re.fullmatch(r"\(cid:(\d+)\)", c["text"])
        if match:
            cid = int(match[1])
            font = c.get("fontname", "").split("+")[-1]
            value = "\ufffd"
            if font in {"ArialMT", "Arial-BoldMT"}:
                # The actual PDF glyph IDs for printable ASCII begin at 3.
                value = chr(cid + 29) if 3 <= cid <= 97 else {
                    108: "ä", 124: "ö", 129: "ü",
                }.get(cid, "\ufffd")
            c = {**c, "text": value}
        decoded.append(c)
    return decoded


def bafa_page_text(page: Any) -> str:
    chars = bafa_decoded_chars(page)
    return (pdfplumber.utils.extract_text(chars) if chars is not None
            else page.extract_text()) or ""


def bafa_pdf_page(page: Any) -> tuple[float | None, float | None]:
    chars = bafa_decoded_chars(page)
    text = (pdfplumber.utils.extract_text(chars) if chars is not None
            else page.extract_text()) or ""
    if not any(BAFA_SECTION.fullmatch(line.strip()) for line in text.splitlines()):
        return None, None
    if "Mengenangaben in Tonnen" not in text:
        return None, None
    # Keep column geometry: plain text drops empty cells and can shift the
    # previous-year number into a withheld current-month cell.
    lines: dict[float, list[dict]] = {}
    for word in (pdfplumber.utils.extract_words(chars) if chars is not None else page.extract_words()):
        lines.setdefault(round(word["top"], 1), []).append(word)
    ordered = [sorted(lines[y], key=lambda w: w["x0"]) for y in sorted(lines)]
    header = next((i for i, line in enumerate(ordered)
                   if BAFA_SECTION.fullmatch(" ".join(w["text"] for w in line))), None)
    if header is None:
        return None, None
    for i, words in enumerate(ordered[header + 1:], header + 1):
        columns = [w for w in words if w["text"].casefold() == "berichtsmonat"]
        if len(columns) >= 2:
            current, previous = columns[:2]
            left = current["x0"] - (previous["x0"] - current["x0"]) / 2
            right = (current["x1"] + previous["x1"]) / 2
            break
    else:
        return None, None
    values = {}
    for words in ordered[i + 1:]:
        if sum(w["text"].casefold() == "berichtsmonat" for w in words) >= 2:
            break
        label = " ".join(w["text"] for w in words if w["x1"] < left)
        key = bafa_label(label)
        if key is None:
            continue
        if key in values:
            return None, None
        cell = [w["text"] for w in words if left <= w["x1"] < right]
        n = parse_number(cell[0]) if len(cell) == 1 and re.fullmatch(r"\d[\d.,]*", cell[0]) else None
        values[key] = n / 1000 if n is not None else None
    return values.get("Diesel"), values.get("Petrol")


def extract_bafa_pdf(content: bytes, year: int, month: int) -> tuple[float | None, float | None]:
    with pdfplumber.open(io.BytesIO(content)) as pdf:
        cover = bafa_page_text(pdf.pages[0])
        period = re.search(r"Monat\s*:\s*([A-Za-zÄÖÜäöü]+)\s+(\d{4})", cover, re.I)
        if not period or (int(period[2]), MONTH_DE.get(period[1].casefold())) != (year, month):
            raise ValueError("BAFA PDF cover does not match the requested report month")
        for page in pdf.pages[1:]:
            diesel, petrol = bafa_pdf_page(page)
            if diesel is not None or petrol is not None:
                return diesel, petrol
    return None, None


def bafa_archive_links() -> list[tuple[str, str]]:
    # The official landing page links to an archive where BAFA can publish
    # differently named files. Failure here cannot disable direct downloads.
    fallback = ("https://www.bafa.de/SiteGlobals/Forms/Suche/Infothek/Infothek_Formular.html"
                "?nn=1463798&templateQueryString=Amtliche+Daten+Mineral%C3%B6l&submit=Senden"
                "&documentType_=type_statistic&resultsPerPage=100&sortOrder=dateOfIssue_dt+desc")
    try:
        soup = BeautifulSoup(get(BAFA_INDEX), "html.parser")
        link = next((a["href"] for a in soup.select("a[href]")
                     if a.get_text(" ", strip=True).casefold() == "amtliche mineralöldaten"), None)
    except RuntimeError:
        link = None
    url = urljoin(BAFA_INDEX, link) if link else fallback
    archive = BeautifulSoup(get(url), "html.parser")
    return [(a.get_text(" ", strip=True), urljoin(url, a["href"]))
            for a in archive.select("a[href]")
            if "/SharedDocs/Downloads/" in a["href"]]


def bafa_month_files(year: int, month: int, archive_links: list[tuple[str, str]]):
    month_name = next(name for name, number in MONTH_DE.items() if number == month)
    matching = re.compile(
        rf"(?<!\d)(?:{year}[_-]0?{month}|0?{month}[_-]{year}|{month_name}[ _-]?{year})(?!\d)",
        re.I,
    )
    candidates = [u for title, u in archive_links
                  if matching.search(title) or matching.search(u.split("?")[0])]
    stems = dict.fromkeys(f"moel_amtliche_daten_{year}_{m}" for m in
                          (str(month), f"{month:02d}") if year >= 2026)
    if not stems:
        stems = dict.fromkeys((f"moel_amtliche_daten_{year}_{month:02d}",))
    candidates.extend(BAFA_BASE + stem + extension for stem in stems for extension in (
        ".html",
        ".pdf?__blob=publicationFile",
        ".pdf?__blob=publicationFile&v=3",
        ".pdf?__blob=publicationFile&v=2",
        ".xlsx?__blob=publicationFile&v=2",
    ))
    seen = set()
    while candidates:
        url = candidates.pop(0)
        if url in seen:
            continue
        seen.add(url)
        try:
            content = get(url, binary=True)
            if content.startswith(b"%PDF"):
                yield content, "pdf", url
            elif content.startswith(b"PK"):
                yield content, "xlsx", url
            elif ".html" in url.split("?")[0]:
                soup = BeautifulSoup(content, "html.parser")
                candidates[0:0] = [urljoin(url, a["href"]) for a in soup.select("a[href]")
                                  if matching.search(a["href"].split("?")[0])
                                  and re.search(r"\.(?:pdf|xlsx)(?:\?|$)", a["href"], re.I)]
        except RuntimeError:
            continue


def update_road_fuels(path: Path, verbose: bool) -> Outcome:
    obj = load_json(path, {"schema_version": 1, "rows": []})
    rows = {str(r["ym"]): r for r in obj.get("rows", [])}
    now = datetime.now(timezone.utc)
    found, fully_verified = [], []
    try:
        archive_links = bafa_archive_links()
    except RuntimeError as e:
        archive_links = []
        log(f"[road fuels] BAFA archive unavailable; trying direct downloads: {e}", verbose)

    # Recheck recent months for revisions and newly published reports.
    for offset in range(15, 0, -1):
        y, m = divmod(now.year * 12 + now.month - 1 - offset, 12)
        m += 1
        ym = ym_key(y, m)
        verified, sources = {}, {}
        for content, typ, url in bafa_month_files(y, m, archive_links):
            try:
                diesel, petrol = (extract_bafa_xlsx(content, y, m) if typ == "xlsx"
                                  else extract_bafa_pdf(content, y, m))
            except Exception as e:
                log(f"[road fuels] {ym}: {url}: {e}", verbose)
                continue
            for key, n, lo, hi in (("Diesel", diesel, 800, 5000), ("Petrol", petrol, 400, 3000)):
                if n is not None and lo <= n <= hi:
                    if key not in verified:
                        verified[key] = round(n, 3)
                        sources[key] = url
            # Do not combine withheld cells across different report versions.
            if verified:
                break
        if not verified:
            log(f"[road fuels] {ym}: no validated domestic-delivery data", verbose)
            continue
        row = rows.setdefault(ym, {"ym": ym, "year": y, "month": m, "Diesel": None, "Petrol": None})
        row.update(verified)
        row.setdefault("sources", {}).update(sources)
        found.append(ym)
        if len(verified) == 2:
            fully_verified.append(ym)

    out = deepcopy(obj)
    out.update({
        "schema_version": 1, "unit": "1000 tonnes",
        "source": {"name": "BAFA Amtliche Mineralöldaten", "url": BAFA_INDEX},
        "definition": "Domestic deliveries of diesel and petrol; not literal filling-station sales. Published monthly values may be revised.",
        "rows": sorted(rows.values(), key=lambda r: r["ym"]),
    })
    complete = [r["ym"] for r in out["rows"] if r.get("Diesel") is not None and r.get("Petrol") is not None]
    latest = f"{complete[-1][:4]}-{complete[-1][4:]}" if complete else None
    out["latest_complete"] = latest
    out["latest_by_fuel"] = {
        key: max((f"{r['ym'][:4]}-{r['ym'][4:]}" for r in out["rows"] if r.get(key) is not None), default=None)
        for key in ("Diesel", "Petrol")
    }
    out["checked_at"] = now_iso()
    if out["rows"] != obj.get("rows"):
        out["updated_at"] = out["checked_at"]
    changed = write_json_if_changed(path, out)
    note = "Validated BAFA reports: " + ", ".join(found) if found else "No BAFA report validated."
    # Four months of publication lag are allowed (local monitoring policy).
    expected_year, expected_month = divmod(now.year * 12 + now.month - 1 - 4, 12)
    expected = f"{expected_year:04d}-{expected_month + 1:02d}"
    start = f"{now.year:04d}01"
    end = max(expected, latest or expected).replace("-", "")
    gaps = [ym for ym in month_range(start, end) if ym not in complete] if start <= end else []
    # The latest complete month must also have been rechecked, not just retained.
    warn = not found or latest is None or latest < expected or latest.replace("-", "") not in fully_verified or gaps
    if warn:
        return Outcome(False, changed, latest, note, BAFA_INDEX,
                       f"{note} Latest complete month: {latest or 'unknown'}; "
                       f"source may be stale. Missing complete months: {', '.join(gaps) or 'none'}")
    return Outcome(True, changed, latest, note, BAFA_INDEX)


# ---------- Bundesnetzagentur charging ----------

def parse_bnetza_current(html:str) -> dict[str,Any]:
    txt=BeautifulSoup(html,"html.parser").get_text(" ",strip=True)
    # "157.762 Normalladepunkte und 56.572 Schnellladepunkte, die am 1. September 2026..."
    m=re.search(r"([\d.\s]+)\s+Normalladepunkte\s+und\s+([\d.\s]+)\s+Schnellladepunkte.*?am\s+(\d{1,2})\.\s+([A-Za-zÄÖÜäöü]+)\s+(20\d{2}).*?insgesamt\s+([\d,.]+)\s*GW",txt,re.I|re.S)
    if not m:
        raise ValueError("current BNetzA headline figures not found")
    normal=german_int(m.group(1)); fast=german_int(m.group(2))
    day=int(m.group(3)); month=MONTH_DE.get(m.group(4).lower()); year=int(m.group(5))
    if not month: raise ValueError("BNetzA month name not understood")
    power=parse_number(m.group(6))
    if power is None: raise ValueError("BNetzA rated power not understood")
    if not (50_000<=normal<=500_000 and 5_000<=fast<=300_000 and 1<=power<=100):
        raise ValueError("BNetzA figures outside plausibility bounds")
    return {"date":datetime(year, month, day).date().isoformat(),"label":f"{MONTH_EN[month-1]} {year}",
            "normal":normal,"fast":fast,"power_mw":int(round(power*1000))}


def charging_date(value: Any) -> str:
    if not isinstance(value, datetime) or value.day != 1 or value.year < 2017:
        raise ValueError("Invalid BNetzA snapshot date")
    return value.date().isoformat()


def charging_row(date: str, normal: Any, fast: Any, total: Any, power_kw: Any,
                 *, source: str, series: str) -> dict[str, Any]:
    if not all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in (normal, fast, total, power_kw)):
        raise ValueError(f"Non-numeric BNetzA figures for {date}")
    n, f, t, p = (float(v) for v in (normal, fast, total, power_kw))
    if (n is None or f is None or t is None or p is None or
            not all(math.isfinite(v) for v in (n, f, t, p)) or
            not all(v.is_integer() for v in (n, f, t)) or
            not (500 <= n <= 1_000_000 and 50 <= f <= 1_000_000 and n + f == t)
            or not 1_000 <= p <= 100_000_000):
        raise ValueError(f"Unreconciled or implausible BNetzA figures for {date}")
    dt = datetime.fromisoformat(date)
    return {"date": date, "label": f"{MONTH_EN[dt.month - 1]} {dt.year}",
            "normal": int(n), "fast": int(f), "power_mw": round(p / 1000, 3),
            "source": source, "series": series}


def extract_bnetza_workbook(content: bytes, source: str) -> tuple[list[dict], str]:
    """Read nationwide horizontal tables only; never infer a date from another cell."""
    wb = workbook_from_bytes(content)
    points, power, current = (wb[name] for name in
        ("3.1 Ladepunkte", "3.2 Ladeleistung", "2. Aktueller Überblick DEU"))
    def require(ws, expected):
        for cell, label in expected.items():
            if ws[cell].value != label:
                raise ValueError(f"Unexpected BNetzA label: {ws.title} {cell}")
    require(points, {"E7": "Anzahl Ladepunkte", "E8": "Normalladepunkte",
                     "E9": "Schnellladepunkte", "E10": "Ladepunkte insgesamt"})
    require(power, {"E7": "Ladeleistung* insgesamt in kW", "E8": "Ladeleistung"})
    require(current, {"F13": "Anzahl Ladepunkte", "F14": "Normalladepunkte",
                      "F15": "Schnellladepunkte", "F16": "Insgesamt", "F18": "Ladeleistung* in kW"})
    history = []
    for col in range(6, max(points.max_column, power.max_column) + 1):
        date_value, power_date = points.cell(7, col).value, power.cell(7, col).value
        if date_value is None and power_date is None:
            continue
        if date_value != power_date:
            raise ValueError("BNetzA historical power/count dates do not align")
        date = charging_date(date_value)
        history.append(charging_row(date, *(points.cell(i, col).value for i in (8, 9, 10)),
                                    power.cell(8, col).value, source=source, series="quarterly"))
    # Check every quarter, including the first; no silent holes.
    dates = [r["date"] for r in history]
    if not dates or dates[0] != "2017-01-01":
        raise ValueError("BNetzA historical series start not recognised")
    for i, date in enumerate(dates):
        expected = f"{2017 + i // 4:04d}-{1 + 3 * (i % 4):02d}-01"
        if date != expected:
            raise ValueError(f"Missing, duplicate or invalid BNetzA quarter: {expected}")
    snapshots = []
    for col in (8, 9):
        date = charging_date(current.cell(13, col).value)
        if current.cell(13, col).value != current.cell(18, col).value:
            raise ValueError("BNetzA current power/count dates do not align")
        snapshots.append(charging_row(date, *(current.cell(i, col).value for i in (14, 15, 16)),
                                      current.cell(19, col).value, source=source, series="monthly"))
    latest = snapshots[0]["date"]
    latest_dt = datetime.fromisoformat(latest)
    quarter = f"{latest_dt.year:04d}-{1 + 3 * ((latest_dt.month - 1) // 3):02d}-01"
    if dates[-1] != quarter or snapshots[1]["date"] != f"{latest_dt.year - 1:04d}-{latest_dt.month:02d}-01":
        raise ValueError("BNetzA workbook snapshot dates are inconsistent")
    for row in snapshots:
        same = next((r for r in history if r["date"] == row["date"]), None)
        if same and any(same[k] != row[k] for k in ("normal", "fast", "power_mw")):
            raise ValueError("BNetzA overlapping snapshot disagrees with quarterly series")
    merged = {r["date"]: r for r in snapshots}
    merged.update({r["date"]: r for r in history})
    return sorted(merged.values(), key=lambda r: r["date"]), latest


def update_charging(path: Path, verbose: bool, *, now: datetime | None = None) -> Outcome:
    obj = load_json(path, {"schema_version": 1, "rows": []})
    rows = {str(r["date"]): r for r in obj.get("rows", [])}
    now = now or datetime.now(timezone.utc)
    latest_existing = max(rows, default="")
    headlines, links = {}, []
    conflicted_dates = set()
    def agrees(a, b):
        return (all(a[k] == b[k] for k in ("normal", "fast")) and
                abs(a["power_mw"] - b["power_mw"]) <= 5.1)
    for page in BNETZA_PAGES:
        try:
            html = get(page)
            try:
                headline = parse_bnetza_current(html)
                headline.update(source=page, series="monthly")
                date = headline["date"]
                if latest_existing <= date <= now.date().isoformat():
                    if date in headlines and not agrees(headlines[date], headline):
                        conflicted_dates.add(date)
                        log(f"[charging] conflicting headlines for {date}", verbose)
                    else:
                        headlines.setdefault(date, headline)
            except ValueError:
                pass
            links.extend(urljoin(page, a["href"]) for a in BeautifulSoup(html, "html.parser").select("a[href]")
                         if re.search(r"/Ladesaeuleninfrastruktur\.xlsx(?:\?|$)", a["href"], re.I))
        except RuntimeError as e:
            log(f"[charging] {e}", verbose)
    links.append(BNETZA_WORKBOOK)
    imported, workbook_latest, workbook_url = [], None, None
    for url in dict.fromkeys(links):
        try:
            candidate, latest = extract_bnetza_workbook(get(url, binary=True), url)
            if latest > now.date().isoformat() or latest < latest_existing:
                raise ValueError("BNetzA workbook is future-dated or older than retained data")
            if latest in conflicted_dates:
                raise ValueError("BNetzA headlines disagree for workbook date")
            if latest in headlines:
                current = next(r for r in candidate if r["date"] == latest)
                if not agrees(current, headlines[latest]):
                    raise ValueError("BNetzA workbook disagrees with same-date headline")
            if workbook_latest is None or latest > workbook_latest:
                imported, workbook_latest, workbook_url = candidate, latest, url
        except Exception as e:
            log(f"[charging] {url}: {e}", verbose)
    rows.update({r["date"]: r for r in imported})
    headline = max((h for d, h in headlines.items() if d not in conflicted_dates),
                   key=lambda h: h["date"], default=None)
    # A fresh headline can advance a snapshot, but cannot claim historical validation.
    if headline and headline["date"] >= max(rows, default="") and headline["date"] <= now.date().isoformat():
        if headline["date"] not in rows or not imported and headline["date"] > latest_existing:
            rows[headline["date"]] = headline
    latest = max(rows, default=None)
    out = deepcopy(obj)
    out.update({"schema_version": 1, "checked_at": now_iso(), "latest": latest,
                "source": {"name": "Bundesnetzagentur Ladesäulenregister / Ladeinfrastruktur in Zahlen",
                           "url": BNETZA, "workbook": workbook_url or obj.get("source", {}).get("workbook")},
                "rows": sorted(rows.values(), key=lambda r: r["date"])})
    if out["rows"] != obj.get("rows"):
        out["updated_at"] = out["checked_at"]
    changed = write_json_if_changed(path, out)
    expected_year, expected_month = divmod(now.year * 12 + now.month - 1 - 2, 12)
    expected = f"{expected_year:04d}-{expected_month + 1:02d}-01"
    if not imported or latest != workbook_latest or latest < expected or any(d >= latest for d in conflicted_dates):
        note = f"Latest snapshot: {latest or 'unknown'}. National workbook not fully validated or stale."
        return Outcome(False, changed, latest, note, BNETZA, note)
    row = rows[latest]
    note = (f"{row['normal']:,} normal + {row['fast']:,} fast; {row['power_mw']/1000:.2f} GW. "
            f"{sum(r['series'] == 'quarterly' for r in imported)} quarterly snapshots validated.")
    return Outcome(True, changed, latest, note, workbook_url)


# ---------- Hydrogen documented snapshots ----------

def update_hydrogen(path:Path,verbose:bool) -> Outcome:
    obj=load_json(path,{"schema_version":1,"rows":[]})
    rows={str(r["date"]):r for r in obj.get("rows",[])}
    html=get(IPHE_GERMANY)
    txt=BeautifulSoup(html,"html.parser").get_text(" ",strip=True)
    m=re.search(r"As of\s+([A-Za-z]+)\s+(20\d{2}).{0,120}?(\d+)\s+stations?\s+in\s+operation",txt,re.I|re.S)
    if not m:
        raise ValueError("IPHE operational-station snapshot not found")
    mon_name=m.group(1).lower()
    month={name:num for name,num in MONTH_DE.items()}.get(mon_name)
    if month is None:
        en={x.lower():i+1 for i,x in enumerate(["January","February","March","April","May","June","July","August","September","October","November","December"])}
        month=en.get(mon_name)
    if month is None: raise ValueError("IPHE snapshot month not understood")
    year=int(m.group(2));count=int(m.group(3))
    if not 20<=count<=300: raise ValueError("IPHE H2 station count implausible")
    date=f"{year:04d}-{month:02d}-01"
    rows[date]={"date":date,"label":f"{MONTH_EN[month-1]} {year}","count":count,
                "note":"Documented IPHE operational-station snapshot; not a real-time availability count."}
    out=deepcopy(obj)
    out.update({"schema_version":1,"updated_at":now_iso(),"latest":f"{year:04d}-{month:02d}",
                "cadence":"irregular documented snapshots; not interpolated monthly",
                "source":{"name":"IPHE Germany country update","url":IPHE_GERMANY},
                "rows":sorted(rows.values(),key=lambda r:r["date"])})
    changed=write_json_if_changed(path,out)
    return Outcome(True,changed,out["latest"],f"{count} stations in operation in documented snapshot.",IPHE_GERMANY)


def validate_all(data_dir:Path) -> None:
    new=load_json(data_dir/"new_registrations.json",{})
    validate_new_rows(new.get("rows",[]))
    validate_used(load_json(data_dir/"used_transfers.json",{}))
    fuel=load_json(data_dir/"road_fuels.json",{})
    if len(fuel.get("rows",[]))<60: raise ValueError("road-fuel history unexpectedly short")
    for r in fuel["rows"]:
        for k,lo,hi in (("Diesel",500,5000),("Petrol",300,3000)):
            v=r.get(k)
            if v is not None and not lo<=float(v)<=hi:
                raise ValueError(f"{k} value implausible for {r.get('ym')}: {v}")
    charging=load_json(data_dir/"charging_infrastructure.json",{})
    if len(charging.get("rows",[]))<5: raise ValueError("charging history unexpectedly short")
    h2=load_json(data_dir/"hydrogen_stations.json",{})
    if len(h2.get("rows",[]))<2: raise ValueError("hydrogen history unexpectedly short")


def main() -> int:
    ap=argparse.ArgumentParser()
    ap.add_argument("--data-dir",default="data")
    ap.add_argument("--no-network",action="store_true")
    ap.add_argument("--verbose",action="store_true")
    ap.add_argument("--used-from", help="Revalidate FZ 9 history from YYYY-MM")
    args=ap.parse_args()
    data_dir=Path(args.data_dir)
    data_dir.mkdir(parents=True,exist_ok=True)

    if args.no_network:
        validate_all(data_dir)
        print("Local datasets validated; network update skipped.")
        return 0

    jobs=[
        ("new_registrations", lambda: update_new_registrations(data_dir/"new_registrations.json", args.verbose)),
        ("used_transfers", lambda: update_used_transfers(data_dir/"used_transfers.json", data_dir/"new_registrations.json", args.verbose, backfill_from=args.used_from)),
        ("road_fuels", lambda: update_road_fuels(data_dir/"road_fuels.json", args.verbose)),
        ("charging", lambda: update_charging(data_dir/"charging_infrastructure.json", args.verbose)),
        ("hydrogen", lambda: update_hydrogen(data_dir/"hydrogen_stations.json", args.verbose)),
    ]
    outcomes={}
    for name,fn in jobs:
        print(f"Updating {name}...")
        try:
            out=fn()
            outcomes[name]=out
            print(f"  {'OK' if out.ok else 'WARNING'} · latest {out.latest or 'n/a'} · {'changed' if out.changed else 'no file change'}")
        except Exception as e:
            outcomes[name]=Outcome(False,error=str(e))
            print(f"  WARNING · {e}",file=sys.stderr)

    # Validate the complete repository state before metadata is written.
    validate_all(data_dir)

    meta_path=data_dir/"metadata.json"
    old_meta=load_json(meta_path,{"schema_version":1,"datasets":{}})
    meta={"schema_version":1,"checked_at":now_iso(),"datasets":deepcopy(old_meta.get("datasets",{}))}
    labels={
        "new_registrations":("New registrations","monthly","KBA / VDA + consolidated history"),
        "used_transfers":("Used transfers","monthly","KBA FZ 9"),
        "road_fuels":("Road fuels","monthly with publication lag","BAFA"),
        "charging":("Charging infrastructure","monthly","Bundesnetzagentur"),
        "hydrogen":("Hydrogen stations","irregular snapshots","IPHE / H2 Mobility"),
    }
    for key,out in outcomes.items():
        label,cadence,source=labels[key]
        previous=meta["datasets"].get(key,{})
        meta["datasets"][key]={
            "label":label,
            "status":"ok" if out.ok else "warning",
            "latest":out.latest or previous.get("latest","unknown"),
            "cadence":cadence,
            "source":source,
            "note":out.note if out.ok else f"Source warning; see dataset/month status. {out.error}",
        }
    write_json_if_changed(meta_path,meta)

    warnings=[k for k,o in outcomes.items() if not o.ok]
    if warnings:
        print("Completed with source warnings (last known-good data retained): "+", ".join(warnings))
    else:
        print("All source checks completed successfully.")
    return 0


if __name__=="__main__":
    raise SystemExit(main())
