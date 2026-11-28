#!/usr/bin/env python3
"""quicker-appraisal-planning: planning_rights.py plans / rights on fictional data.
Usage: python3 tests/test_planning.py <work dir>"""
import json
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
P = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-planning/scripts/planning_rights.py")
ENV = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}


def run(*args):
    p = subprocess.run([sys.executable, P, *args], capture_output=True, text=True, encoding="utf-8", env=ENV)
    return p.returncode, p.stdout


def main():
    w = sys.argv[1]
    os.makedirs(w, exist_ok=True)
    fails = []
    taba = {"plansSmall": [
        {"planNumber": "א/1", "planId": 11, "status": "פרסום לתוקף ברשומות", "statusDate": " 14/10/93",
         "documents": [{"kind": "takanon", "url": "https://example.org/11.pdf"}]},
        {"planNumber": "א/2", "planId": 12, "status": "הפקדה", "statusDate": " 01/02/26", "documents": []}]}
    tp = os.path.join(w, "taba.json")
    json.dump(taba, open(tp, "w", encoding="utf-8"), ensure_ascii=False)
    code, out = run("plans", tp, "--read", "11")
    if "14/10/1993" not in out:
        fails.append("two-digit status year not expanded")
    if "לא נקראו**: א/2" not in out:
        fails.append("the unread plan was not listed as unread")
    if "שאינן בתוקף (א/2)" not in out:
        fails.append("the deposited plan was not flagged")
    ad = {"perutNesachTabo": [{"nesachTaboPinkas": "הבתים המשותפים", "nesachTaboDate": "2026-05-01",
                               "nesachTaboLishka": "חיפה",
                               "nesachTabogushchelka": [{"nesachTabogush": "1", "nesachTabohelka": "2", "nesachTabosubHelka": "3"}],
                               "nesachTaboOwner": [{"nesachTaboName": "פלוני", "nesachTaboPart": "1/2"}],
                               "nesachTaboShare": "⚠️ לבדיקה: חסר", "nesachTaboTakanon": "מוסכם"}]}
    ap = os.path.join(w, "ad.json")
    json.dump(ad, open(ap, "w", encoding="utf-8"), ensure_ascii=False)
    code, out = run("rights", ap, "--report-date", "2026-11-20")
    if code != 3:
        fails.append(f"exit {code}, expected 3 (missing items)")
    for want, why in [("מיום 01/05/2026", "the extract date in the opening line"), ("יותר מ-3 חודשים", "the old extract"),
                      ("לבדיקה: החלק ברכוש המשותף", "the review note on the common-property share"),
                      ("תקנון מוסכם", "agreed bylaws without details"), ("גוש 1, חלקה 2, תת חלקה 3", "the parcel line")]:
        if want not in out:
            fails.append(f"rights draft lacks {why}")
    json.dump({}, open(ap, "w"))
    code, out = run("rights", ap)
    if "פירוט נסח" not in out or code != 3:
        fails.append("no extract must be reported as missing")
    for f in fails:
        print("FAIL:", f)
    print("planning skill:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
