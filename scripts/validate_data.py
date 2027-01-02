#!/usr/bin/env python3
"""Fail the CI job if a committed dataset is structurally or numerically implausible."""
from __future__ import annotations
import json, sys, math, re
from pathlib import Path
from datetime import date

FUEL_KEYS=("Diesel","Petrol","NonPluginHybrid","PluginHybrid","BatteryElectric","Hydrogen","Others")

USED_KEYS = ("Petrol", "Diesel", "NonPluginHybrid", "PluginHybrid", "BatteryElectric", "Others")


def validate_used(used):
    """Validate persisted FZ 9 counts, share denominators and month states."""
    def require(condition, message):
        if not condition:
            raise ValueError(message)

    def valid_month(ym):
        return isinstance(ym, str) and re.fullmatch(r"\d{4}(0[1-9]|1[0-2])", ym) is not None

    def rows_by_month(rows):
        result = {}
        for r in rows:
            ym = r.get("ym")
            require(valid_month(ym), f"invalid used month: {ym}")
            require(ym not in result, f"duplicate used month: {ym}")
            require(r.get("year") == int(ym[:4]) and r.get("month") == int(ym[4:]), f"inconsistent month: {ym}")
            result[ym] = r
        return result

    require(used.get("schema_version") == 2, "used data needs FZ 9 provenance schema v2")
    totals = rows_by_month(used.get("market_totals", []))
    shares = rows_by_month(used.get("drivetrain_shares", []))
    states = used.get("month_status", {})
    start, expected = used.get("coverage_start"), used.get("expected_through")
    require(valid_month(start) and valid_month(expected) and start <= expected, "invalid coverage interval")
    require(isinstance(states, dict), "missing month status")
    end = max(expected, max(totals, default=expected))
    y, m = int(start[:4]), int(start[4:])
    while f"{y:04d}{m:02d}" <= end:
        require(f"{y:04d}{m:02d}" in states, f"missing coverage status for {y:04d}{m:02d}")
        m += 1
        if m > 12:
            y, m = y + 1, 1
    confirmed = {"validated", "retained"}
    for ym, state in states.items():
        require(valid_month(ym) and start <= ym <= end, f"invalid month status: {ym}")
        t, d = state.get("total"), state.get("split")
        require(t in confirmed | {"missing", "unverified"}, f"invalid total status: {ym}")
        require(d in confirmed | {"missing", "invalidated"}, f"invalid split status: {ym}")
        require((ym in totals) == (t != "missing"), f"total status mismatch: {ym}")
        require((ym in shares) == (d in confirmed), f"split status mismatch: {ym}")
        for key, value in (("total", t), ("split", d)):
            if value in confirmed:
                url = state.get(key + "_source")
                require(isinstance(url, str) and url.startswith("https://www.kba.de/") and
                        f"fz9_{ym}.xlsx" in url and bool(state.get(key + "_validated_at")),
                        f"missing KBA provenance: {ym} {key}")
    require(set(totals) <= set(states) and set(shares) <= set(totals), "used series lack matching months")
    for ym, r in totals.items():
        require(type(r.get("Used")) is int and 150_000 <= r["Used"] <= 900_000, f"invalid used total: {ym}")
        new = r.get("New")
        require(new is None or (type(new) is int and 50_000 <= new <= 500_000), f"invalid new total: {ym}")
    for ym, r in shares.items():
        require(states[ym]["total"] in confirmed, f"split without validated total: {ym}")
        den, counts = r.get("denominator"), r.get("counts")
        require(type(den) is int and den == totals[ym]["Used"], f"split denominator mismatch: {ym}")
        require(isinstance(counts, dict) and set(counts) == set(USED_KEYS) and
                all(type(v) is int and v >= 0 for v in counts.values()) and sum(counts.values()) == den,
                f"split counts do not reconcile: {ym}")
        require(r.get("total") == 100, f"invalid share total: {ym}")
        for k in USED_KEYS:
            value = r.get(k)
            require(type(value) in (int, float) and math.isfinite(value) and 0 <= value <= 100 and
                    abs(value - round(counts[k] / den * 100, 4)) < 1e-8,
                    f"invalid share {k}: {ym}")
        require(abs(sum(r[k] for k in USED_KEYS) - 100) <= 0.0004, f"invalid share sum: {ym}")

    def latest(months):
        v = max(months, default=None)
        return v[:4] + "-" + v[4:] if v else None
    require(used.get("latest_total") == latest([ym for ym in totals if states[ym]["total"] in confirmed]),
            "latest total mismatch")
    require(used.get("latest_detailed") == latest(shares), "latest detail mismatch")


def load(p:Path):
    return json.loads(p.read_text(encoding="utf-8"))

def main():
    data=Path(sys.argv[1] if len(sys.argv)>1 else "data")

    new=load(data/"new_registrations.json")
    rows=new.get("rows",[])
    assert len(rows)>=100, "new registrations unexpectedly short"
    months={}
    for r in rows:
        assert r["fuel"] in FUEL_KEYS
        assert int(r["value"])>=0
        months.setdefault(r["ym"],0)
        months[r["ym"]]+=int(r["value"])
    for ym,total in sorted(months.items())[-12:]:
        assert 50_000<=total<=500_000, f"implausible new-registration total for {ym}: {total}"

    validate_used(load(data/"used_transfers.json"))

    fuels=load(data/"road_fuels.json")
    assert len(fuels.get("rows",[]))>=60
    for r in fuels["rows"]:
        d=r.get("Diesel"); p=r.get("Petrol")
        if d is not None: assert 500<=float(d)<=5000, (r["ym"],d)
        if p is not None: assert 300<=float(p)<=3000, (r["ym"],p)

    charging=load(data/"charging_infrastructure.json")
    assert len(charging.get("rows",[]))>=5
    dates=[]
    for r in charging["rows"]:
        assert type(r["normal"]) is int and 0<r["normal"]<1_000_000
        assert type(r["fast"]) is int and 0<r["fast"]<1_000_000
        assert date.fromisoformat(r["date"]).isoformat()==r["date"]
        dates.append(r["date"])
        if r.get("power_mw") is not None:
            assert isinstance(r["power_mw"],(int,float)) and 0<r["power_mw"]<100_000
    assert dates == sorted(set(dates)), "Unordered or duplicate charging snapshots"
    assert charging["latest"] == dates[-1]
    quarters=[r["date"] for r in charging["rows"] if r.get("series")=="quarterly"]
    for i,d in enumerate(quarters):
        assert d == f"{2017+i//4:04d}-{1+3*(i%4):02d}-01", "Incomplete historical charging quarters"

    h2=load(data/"hydrogen_stations.json")
    assert len(h2.get("rows",[]))>=2
    for r in h2["rows"]:
        assert 10<=int(r["count"])<=500

    meta=load(data/"metadata.json")
    assert "checked_at" in meta and "datasets" in meta
    print("All committed datasets validated.")
    return 0

if __name__=="__main__":
    raise SystemExit(main())
