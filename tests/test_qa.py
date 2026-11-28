#!/usr/bin/env python3
"""quicker-appraisal-qa: qa_check.py on a fictional project of the fictional org form.
Usage: python3 tests/test_qa.py <work dir>"""
import json
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
Q = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-qa/scripts")
FORM = os.path.join(ROOT, "tests/fixtures/org-form.json")
ENV = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}


def qa(w, ad, project, preflight=None, report_date="2026-11-20"):
    paths = {}
    for name, data in (("ad", ad), ("pr", project), ("pf", preflight)):
        if data is not None:
            paths[name] = os.path.join(w, f"{name}.json")
            json.dump(data, open(paths[name], "w", encoding="utf-8"), ensure_ascii=False)
    out = os.path.join(w, "qa.json")
    cmd = [sys.executable, os.path.join(Q, "qa_check.py"), "--form", FORM, "--ad", paths["ad"], "--project", paths["pr"],
           "--report-date", report_date, "--json", out]
    if "pf" in paths:
        cmd += ["--preflight", paths["pf"]]
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", env=ENV)
    return p.returncode, json.load(open(out, encoding="utf-8"))["findings"], p.stdout


def main():
    w = sys.argv[1]
    os.makedirs(w, exist_ok=True)
    fails = []
    project = {"number": 1, "gush": "6362", "helka": "219", "subHelka": "69", "street": "הרצל", "city": "חיפה",
               "propertyType": "דירת מגורים", "propertyDestiny": "מגורים", "squareMeter": 100}
    bad = {"loanNumber": "⚠️ לבדיקה: חסר מספר תיק",
           "visitDate": "2026-07-01T21:00:00.000Z",                 # > 3 months before 20/11/2026
           "floor": "קומה 9",                                       # not an option
           "dangerousBuilding": "אין צו מבנה מסוכן", "dangerousDetails": "צו ישן",   # hidden by the form
           "apartmentArea": 104,
           "extract": [{"extractDate": "2026-10-01"}],
           "determinesDate": "2026-11-20"}
    code, f, out = qa(w, bad, project, {"empty": [{"path": "p.ad.livingRoomFloorType"}, {"path": "p.ad.oldNotes"}, {"path": "p.ad.photos"}]})
    got = {(x["level"], x["field"]) for x in f}
    want = [("חוסם", "מספר תיק"), ("חוסם", "תאריך הביקור")]
    labels = {x["field"]: x for x in f}
    if code != 2:
        fails.append(f"exit code {code}, expected 2 (blocking findings)")
    if not any(x["level"] == "חוסם" and "⚠️" in x["what"] or "הערת בדיקה" in x["what"] for x in f):
        fails.append("review note not reported as blocking")
    if not any(x["level"] == "חוסם" and "3 חודשים" in x["what"] and "ביקור" in x["what"] for x in f):
        fails.append("old visit not reported as blocking")
    if not any("קומה 9" in x["what"] for x in f):
        fails.append("value outside the options not reported")
    if not any("מסתיר" in x["what"] for x in f):
        fails.append("hidden field with a value not reported")
    empt = [x for x in f if "שדות" in x["field"]]
    if not empt or "ריצוף" not in empt[0]["what"]:
        fails.append(f"empty printed field from preflight not reported: {empt}")
    if empt and "הערות" in empt[0]["what"]:
        fails.append("a field hidden in the form was reported as empty")
    if any("photos" in x["what"] or "תמונות" in x["what"] for x in f):
        fails.append("an empty image field was reported (it prints nothing)")
    # 9.1: a residential report signed in 2027, form without a 9.1 area field
    code, f, _ = qa(w, {"visitDate": "2026-12-20", "determinesDate": "2027-01-05"}, project, report_date="2027-01-05")
    if not any("9.1" in x["field"] for x in f):
        fails.append("9.1 not reported for a residential report signed in 2027")
    # a clean project: no blocking findings, exit 0
    code, f, _ = qa(w, {"visitDate": "2026-11-15", "determinesDate": "2026-11-20", "floor": "2"}, project)
    if code != 0 or any(x["level"] == "חוסם" for x in f):
        fails.append(f"clean project flagged: {f}")
    for x in fails:
        print("FAIL:", x)
    print("qa skill:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
