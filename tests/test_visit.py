#!/usr/bin/env python3
"""quicker-appraisal-visit: area91.py arithmetic (9.1 vs 9.0) and visit_checklist.py on the fictional org form.
Usage: python3 tests/test_visit.py <work dir>"""
import json
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
V = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-visit/scripts")
FORM = os.path.join(ROOT, "tests/fixtures/org-form.json")
ENV = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}


def run(*args):
    p = subprocess.run([sys.executable, *args], capture_output=True, text=True, encoding="utf-8", env=ENV)
    if p.returncode:
        sys.exit(f"FAILED: {args}\n{p.stdout}\n{p.stderr}")
    return p.stdout


def main():
    w = sys.argv[1]
    os.makedirs(w, exist_ok=True)
    fails = []
    m = {"outline_m2": 118.4,
         "walls": [{"kind": "shared", "length": 8.2, "thickness": 0.20}, {"kind": "common", "length": 6.0, "thickness": 0.25},
                   {"kind": "exterior", "length": 20, "thickness": 0.30}],
         "parts": [{"name": "מרפסת שמש", "kind": "balcony_open", "area": 12.0},
                   {"name": "מרפסת מקורה", "kind": "balcony_covered", "area": 9.5},
                   {"name": "מחסן צמוד", "kind": "storage_attached", "area": 4.7},
                   {"name": "עליית גג", "kind": "attic", "area": 20, "area_over_180": 11, "fixed_stairs": True}]}
    mp, jp = os.path.join(w, "m.json"), os.path.join(w, "a.json")
    json.dump(m, open(mp, "w", encoding="utf-8"), ensure_ascii=False)
    run(os.path.join(V, "area91.py"), mp, "--json", jp)
    r = json.load(open(jp, encoding="utf-8"))
    # 9.1: 118.4 - (8.2*0.10 + 6*0.15) + 4.7 (storage) + 11 (attic >= 1.80 with stairs) = 132.38
    if abs(r["9.1"]["flat"] - 132.38) > 0.005:
        fails.append(f"9.1 area {r['9.1']['flat']}, expected 132.38")
    # 9.0: 118.4 - (8.2*0.10 + 6*0.125) + 4.7 + 9.5 (covered balcony) = 131.03 (attic apart)
    if abs(r["9.0"]["flat"] - 131.03) > 0.005:
        fails.append(f"9.0 area {r['9.0']['flat']}, expected 131.03")
    apart91 = {n for n, _ in r["9.1"]["apart"]}
    if not {"מרפסת שמש", "מרפסת מקורה"} <= apart91:
        fails.append(f"9.1 must report both balconies apart: {apart91}")
    # a common wall thinner than 10 cm deducts nothing under 9.1
    m2 = {"outline_m2": 50, "walls": [{"kind": "common", "length": 5, "thickness": 0.08}]}
    json.dump(m2, open(mp, "w", encoding="utf-8"))
    run(os.path.join(V, "area91.py"), mp, "--json", jp)
    if abs(json.load(open(jp, encoding="utf-8"))["9.1"]["flat"] - 50) > 1e-9:
        fails.append("a common wall under 10 cm must not reduce the 9.1 area")
    # checklist: the org form has no visit tab in its metadata -> says so, does not crash
    out = run(os.path.join(V, "visit_checklist.py"), FORM)
    if "רשימת ביקור" not in out:
        fails.append("checklist did not render")
    for f in fails:
        print("FAIL:", f)
    print("visit skill:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
