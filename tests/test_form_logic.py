#!/usr/bin/env python3
"""Form logic <-> template logic, both directions, on the fictional org form (needs python-docx):
  - lint_template.py: ungated-detail, unchecked-as-negative, unknown-option, image-length, fixed-value,
    and --fix-ops whose plan clears the mechanical findings;
  - template_fields.py: tags with no field -> inferred type / label / suffix, and --impact.
Usage: python3 tests/test_form_logic.py <work dir>"""
import json
import os
import subprocess
import sys

from docx import Document

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
T = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-template/scripts")
F = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-form/scripts")
FORM = os.path.join(ROOT, "tests/fixtures/org-form.json")
ENV = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}


def run(*args, ok=(0,)):
    p = subprocess.run([sys.executable, *args], capture_output=True, text=True, encoding="utf-8", env=ENV)
    if p.returncode not in ok:
        sys.exit(f"FAILED ({p.returncode}): {' '.join(args)}\n{p.stdout}\n{p.stderr}")
    return p.stdout


def codes(path):
    return {(i["code"], i["where"].split()[0]) for i in json.load(open(path, encoding="utf-8"))["issues"]}


def main():
    w = sys.argv[1]
    os.makedirs(w, exist_ok=True)
    run(os.path.join(T, "build_catalog.py"), FORM, os.path.join(w, "cat"))
    cat = os.path.join(w, "cat", "catalog.json")
    d = Document()
    for text in [
        "פירוט הצו: {p.ad.dangerousDetails}",                                                     # P0001 ungated
        "{#p.ad.antiquitiesSite != 'הנכס בתחום אתר עתיקות'}הנכס אינו בתחום אתר עתיקות."
        "{/p.ad.antiquitiesSite != 'הנכס בתחום אתר עתיקות'}",                                      # P0002 "לא נבדק" as "no"
        "{#p.ad.photos.length}תמונות:{/p.ad.photos.length}",                                       # P0003 image-length
        "סוג הלוואה: בנק",                                                                          # P0004 fixed value
        "{#p.ad.floor == 'קומה 9'}גבוה{/p.ad.floor == 'קומה 9'}",                                  # P0005 unknown option
        "תאריך החוזה: {p.ad.contractDate | date}",                                                 # P0006 missing: date
        "{#p.ad.hasStorage}יש מחסן{/p.ad.hasStorage}",                                             # P0007 missing: checkbox
        "שטח מרפסת: {p.ad.balconyArea | currency} מ\"ר",                                           # P0008 missing: area
    ]:
        d.add_paragraph(text)
    src = os.path.join(w, "tpl.docx")
    d.save(src)

    lj, fixes = os.path.join(w, "lint.json"), os.path.join(w, "fixes.json")
    run(os.path.join(T, "lint_template.py"), src, cat, "--quiet", "--json", lj, "--fix-ops", fixes, ok=(0, 1))
    got = codes(lj)
    fails = []
    for want in [("ungated-detail", "P0001"), ("unchecked-as-negative", "P0002"), ("image-length", "P0003"),
                 ("fixed-value", "P0004"), ("unknown-option", "P0005")]:
        if want not in got:
            fails.append(f"lint did not report {want}")
    out = os.path.join(w, "fixed.docx")
    res = json.loads(run(os.path.join(T, "apply_plan.py"), src, fixes, out, "--catalog", cat))
    if res["errors"]:
        fails.append(f"fix-ops failed: {res['errors']}")
    lj2 = os.path.join(w, "lint2.json")
    run(os.path.join(T, "lint_template.py"), out, cat, "--quiet", "--json", lj2, ok=(0, 1))
    left = {c for c, _ in codes(lj2)} & {"ungated-detail", "image-length"}
    if left:
        fails.append(f"--fix-ops left {left}")
    texts = [p.text for p in Document(out).paragraphs]
    if texts[0] != ("{#p.ad.dangerousBuilding != 'אין צו מבנה מסוכן'}פירוט הצו: {p.ad.dangerousDetails}"
                    "{/p.ad.dangerousBuilding != 'אין צו מבנה מסוכן'}"):
        fails.append(f"the ungated 'label: value' line was not wrapped whole: {texts[0]}")
    if "{#!(p.ad.photos | isEmpty)}" not in texts[2]:
        fails.append(f"image .length not replaced: {texts[2]}")

    md, draft = os.path.join(w, "tf.md"), os.path.join(w, "draft.json")
    run(os.path.join(F, "template_fields.py"), FORM, src, "--md", md, "--ops-out", draft)
    ops = {o["field"]["name"]: o for o in json.load(open(draft, encoding="utf-8"))["ops"] if o["op"] == "add_field"}
    if ops.get("contractDate", {}).get("field", {}).get("type") != "date" or ops["contractDate"]["field"]["label"] != "תאריך החוזה":
        fails.append(f"contractDate inferred wrong: {ops.get('contractDate')}")
    if ops.get("hasStorage", {}).get("field", {}).get("type") != "checkbox":
        fails.append(f"hasStorage inferred wrong: {ops.get('hasStorage')}")
    bal = ops.get("balconyArea", {}).get("field", {})
    if bal.get("type") != "currency" or bal.get("suffix") != 'מ"ר':
        fails.append(f"balconyArea inferred wrong: {bal}")
    if set(ops) != {"contractDate", "hasStorage", "balconyArea"}:
        fails.append(f"unexpected missing fields: {sorted(ops)}")
    impact_ops = os.path.join(w, "impact_ops.json")
    json.dump({"ops": [{"op": "add_options", "path": "antiquitiesSite", "values": ["חלקית בתחום"]},
                       {"op": "update_field", "path": "dangerousDetails", "set": {"if": "x"}}]},
              open(impact_ops, "w", encoding="utf-8"), ensure_ascii=False)
    imd = os.path.join(w, "impact.md")
    run(os.path.join(F, "template_fields.py"), FORM, src, "--md", imd, "--impact", impact_ops)
    impact = open(imd, encoding="utf-8").read()
    if "P0002" not in impact or "P0001" not in impact:
        fails.append("--impact did not list the branch on antiquitiesSite (P0002) and the printed detail (P0001)")
    # a template made for another form: many unknown fields -> foreign-form, no automatic fixes, STOP
    d2 = Document()
    for k in range(10):
        d2.add_paragraph(f"שדה זר {k}: {{p.ad.foreignField{k}}}")
    d2.add_paragraph("פירוט הצו: {p.ad.dangerousDetails}")
    src2, lj3, fx3 = (os.path.join(w, n) for n in ("foreign.docx", "lint3.json", "fixes3.json"))
    d2.save(src2)
    run(os.path.join(T, "lint_template.py"), src2, cat, "--quiet", "--json", lj3, "--fix-ops", fx3, ok=(0, 1))
    if "foreign-form" not in {c for c, _ in codes(lj3)}:
        fails.append("foreign-form not reported for a template whose fields are mostly unknown")
    if json.load(open(fx3, encoding="utf-8"))["ops"]:
        fails.append("--fix-ops wrote fixes for a foreign template")
    if "STOP" not in run(os.path.join(F, "template_fields.py"), FORM, src2, "--md", os.path.join(w, "tf3.md")):
        fails.append("template_fields.py did not STOP on a foreign template")
    # which form does a template belong to? the fixture template uses org-form fields
    other = os.path.join(ROOT, "tests/fixtures/form.json")
    d3 = Document()
    for name in ("antiquitiesSite", "dangerousBuilding", "reportKind", "loanNumber", "extendedNotes",
                 "apartmentArea", "livingRoomFloorType", "leaseEnd", "marketValue", "floor"):
        d3.add_paragraph(f"{name}: {{p.ad.{name}}}")
    own = os.path.join(w, "own.docx")
    d3.save(own)
    p = subprocess.run([sys.executable, os.path.join(F, "match_form.py"), own, "--forms", other, FORM],
                       capture_output=True, text=True, encoding="utf-8", env=ENV)
    form_id = json.load(open(FORM, encoding="utf-8"))["id"]
    if p.returncode != 0 or "MATCH" not in p.stdout or form_id not in p.stdout.split("MATCH")[-1]:
        fails.append(f"match_form did not pick the org form:\n{p.stdout}")
    p = subprocess.run([sys.executable, os.path.join(F, "match_form.py"), own, "--forms", other],
                       capture_output=True, text=True, encoding="utf-8", env=ENV)
    if p.returncode != 2 or "STOP" not in p.stdout:
        fails.append(f"match_form did not STOP when only a foreign form is given:\n{p.stdout}")
    # wrap_block on an already-tagged line that ends with the opener of the NEXT block: the new closer
    # must go before that opener, or the nesting breaks
    d5 = Document()
    for text in ["כותרת", "מספר תיק: {p.ad.loanNumber}{#p.ad.reportKind == 'שומה מורחבת'}",
                 "פרק מורחב{/p.ad.reportKind == 'שומה מורחבת'}"]:
        d5.add_paragraph(text)
    src5, out5, pl5 = (os.path.join(w, n) for n in ("tagged.docx", "tagged_out.docx", "tagged_plan.json"))
    d5.save(src5)
    json.dump({"ops": [{"op": "wrap_block", "from": "P0002", "to": "P0002", "open": "{#p.ad.loanNumber}",
                        "close": "{/p.ad.loanNumber}"}]}, open(pl5, "w", encoding="utf-8"), ensure_ascii=False)
    run(os.path.join(T, "apply_plan.py"), src5, pl5, out5, "--catalog", cat)
    got5 = [p.text for p in Document(out5).paragraphs]
    if got5[1] != "מספר תיק: {p.ad.loanNumber}{/p.ad.loanNumber}{#p.ad.reportKind == 'שומה מורחבת'}":
        fails.append(f"closer not placed before the next block's opener: {got5[1]}")

    # real_check.py: real-project data (two borrowers, a value outside the options, a review note)
    tpl_rc = os.path.join(w, "rc.docx")
    d4 = Document()
    for text in ["קומה: {p.ad.floor}{#p.ad.floor == 'קרקע'}",
                 "דירת קרקע.{/p.ad.floor == 'קרקע'}",
                 "דירות: {p.ad.oldNotes}", "מספר תיק: {p.ad.loanNumber}",
                 "לווים: {#p.ad.borrowers}{borrowerName}{#!_isLast}, {/!_isLast}{/p.ad.borrowers}",
                 "תמונות:", "{p.ad.photos | maxSize:200:150}", "מספר שומה: {p.number}"]:
        d4.add_paragraph(text)
    d4.save(tpl_rc)
    ad = {"floor": "קומה 4", "loanNumber": "⚠️ לבדיקה: חסר מספר תיק",
          "borrowers": [{"borrowerName": "א"}, {"borrowerName": "ב"}]}
    pr = {"number": 7, "street": "הרצל", "house": "1", "city": "חיפה", "customer": {"name": "לקוח"},
          "assignUser": {"fullName": "שמאי"}}
    adp, prp = os.path.join(w, "ad.json"), os.path.join(w, "pr.json")
    json.dump(ad, open(adp, "w", encoding="utf-8"), ensure_ascii=False)
    json.dump(pr, open(prp, "w", encoding="utf-8"), ensure_ascii=False)
    out = run(os.path.join(T, "real_check.py"), tpl_rc, cat, os.path.join(w, "rc"), "--case", adp, prp)
    for want, why in [("לבדיקה", "the review note in the data"), ("קומה 4", "the value outside the options"),
                      ("דירות", "the label left without a value"), ("הופק ב-v3", "the render")]:
        if want not in out:
            fails.append(f"real_check.py did not report {why}:\n{out}")
    for f in fails:
        print("FAIL:", f)
    print("form logic <-> template:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
