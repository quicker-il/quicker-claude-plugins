#!/usr/bin/env python3
"""quicker-appraisal-comparables: comparables.py on a fictional find_comparable_deals reply.
Usage: python3 tests/test_comparables.py <work dir>"""
import json
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
C = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-comparables/scripts/comparables.py")
ENV = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}


def deal(title, d, ppm, first=False, ring=3):
    return {"similarity": 50, "source": "עסקאות נדל\"ן", "ring": ring, "title": title, "detail": "דירה · 4 חד'",
            "date": d, "amount": ppm * 100, "areaM2": 100, "pricePerM2": ppm, "adjustedPricePerM2": ppm,
            "indexFactor": 1, "deal": {"firstHand": first}, "differences": []}


def run(w, rep, *extra):
    p = os.path.join(w, "deals.json")
    json.dump(rep, open(p, "w", encoding="utf-8"), ensure_ascii=False)
    out = os.path.join(w, "rows.json")
    r = subprocess.run([sys.executable, C, p, "--json", out, *extra], capture_output=True, text=True,
                       encoding="utf-8", env=ENV)
    return r.returncode, r.stdout, json.load(open(out, encoding="utf-8"))


def main():
    w = sys.argv[1]
    os.makedirs(w, exist_ok=True)
    fails = []
    rep = {"subject": {"areaM2": 100, "newBuild": True}, "valuationDate": "2026-11-11", "comparables": [
        deal("א 1", "2026-08-01", 25000), deal("ב 2", "2026-06-01", 26000), deal("ג 3", "2026-03-01", 27000, ring=1),
        deal("ד 4", "2026-07-01", 33000, first=True), deal("ה 5", "2024-01-01", 24000)]}
    code, out, rows = run(w, rep, "--hand", "second")
    nums = sorted(r["n"] for r in rows)
    if nums != [1, 2, 3]:
        fails.append(f"auto selection should be the 3 resales inside 2 years, got {nums}")
    if "newBuild=false" not in out:
        fails.append("a search run as first hand for a resale was not flagged")
    if "יד ראשונה" not in out.split("## לא בטבלה")[-1]:
        fails.append("the developer's sale was not listed apart")
    if code != 3:
        fails.append(f"exit {code}, expected 3 (the search hand issue)")
    rep["subject"]["newBuild"] = False
    adj = os.path.join(w, "adj.json")
    json.dump([{"n": 1, "factors": {"גודל": 20, "מצב": -20}}, {"n": 2, "factors": {"קומה": 2}}],
              open(adj, "w", encoding="utf-8"), ensure_ascii=False)
    code, out, rows = run(w, rep, "--hand", "second", "--select", "1,2,3", "--adjustments", adj)
    r1 = next(r for r in rows if r["n"] == 1)
    if abs(r1["adj_sum"] - 40) > 0.01 or "40.0%" not in out:
        fails.append("total absolute adjustment of 40% not reported against the 35% limit")
    r2 = next(r for r in rows if r["n"] == 2)
    if abs(r2["final_ppm"] - 26000 * 1.02) > 1:
        fails.append(f"adjusted price wrong: {r2['final_ppm']}")
    if "לא שווי" not in out:
        fails.append("the observation is not labelled as not a value")
    code, out, rows = run(w, rep, "--hand", "second", "--select", "1,2")
    if code != 3 or "לפחות 3" not in out:
        fails.append("fewer than 3 comparables not flagged")
    for f in fails:
        print("FAIL:", f)
    print("comparables skill:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
