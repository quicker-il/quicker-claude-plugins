#!/usr/bin/env python3
"""Lines a template prints empty (found in a real report: 63 of 163 paragraphs empty) - lint blank-run,
value-only-line and empty-wrapper with their fix ops, apply_plan tidy_blanks (runs collapsed, whole-line
blocks anchored, inline blocks and page-break paragraphs left alone), real_check form defaults and
sections printed with no content. Needs python-docx.
Usage: python3 tests/test_blank_lines.py <catalog.json> <work dir>"""
import json
import os
import subprocess
import sys

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml import parse_xml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
S = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-template/scripts")
sys.path.insert(0, S)
from docxlib import Docx, collect, para_text  # noqa: E402
import real_check  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}


def texts(path):
    paras, _ = collect(Docx(path))
    return [para_text(pi.el) for pi in paras]


def main():
    cat, w = sys.argv[1], sys.argv[2]
    os.makedirs(w, exist_ok=True)
    fails = []
    d = Document()
    d.add_paragraph("פתיחה")
    d.add_paragraph("{p.ad.buildingType}")                       # value only -> wrap in its condition
    for _ in range(3):
        d.add_paragraph("")                                       # blank run -> one
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)          # page break: never touched
    d.add_paragraph("")
    d.add_paragraph("כותרת")
    d.add_paragraph("{#p.ad.hasElevator}יש מעלית{/p.ad.hasElevator}")         # whole line -> opener moves up
    d.add_paragraph("{#p.ad.hasElevator}מעלית{/p.ad.hasElevator} בבניין")     # inline -> stays
    d.add_paragraph("סוג הבניין ({p.ad.buildingType})")            # '()' when empty -> ternary
    src = os.path.join(w, "in.docx")
    d.save(src)

    lj, fix = os.path.join(w, "lint.json"), os.path.join(w, "fix.json")
    subprocess.run([sys.executable, os.path.join(S, "lint_template.py"), src, cat, "--quiet", "--json", lj,
                    "--fix-ops", fix], capture_output=True, text=True, encoding="utf-8", env=ENV)
    codes = [i["code"] for i in json.load(open(lj, encoding="utf-8"))["issues"]]
    for c in ("blank-run", "value-only-line", "empty-wrapper"):
        if c not in codes:
            fails.append(f"lint did not report {c}: {codes}")
    ops = json.load(open(fix, encoding="utf-8"))["ops"]
    kinds = [o["op"] for o in ops]
    if "tidy_blanks" not in kinds or not any(o["op"] == "wrap_block" and o["open"] == "{#p.ad.buildingType}"
                                              for o in ops):
        fails.append(f"fix ops missing tidy_blanks / the value-only wrap: {kinds}")
    out = os.path.join(w, "out.docx")
    r = subprocess.run([sys.executable, os.path.join(S, "apply_plan.py"), src, fix, out, "--catalog", cat],
                       capture_output=True, text=True, encoding="utf-8", env=ENV)
    res = json.loads(r.stdout)
    if res["errors"]:
        fails.append(f"apply errors: {res['errors']}")
    t = texts(out)
    blanks = [i for i, x in enumerate(t) if not x.strip()]
    if len(blanks) != 3:              # the run (1) + the page-break paragraph + the single blank after it
        fails.append(f"expected 3 empty paragraphs after tidy, got {len(blanks)}: {t}")
    if not any(x.startswith("{#p.ad.buildingType}") or x.endswith("{#p.ad.buildingType}") for x in t):
        fails.append(f"value-only line not wrapped: {t}")
    if not any(x.startswith("כותרת") and x.endswith("{#p.ad.hasElevator}") for x in t):
        fails.append(f"whole-line block opener not moved to the end of the line before: {t}")
    if "{#p.ad.hasElevator}מעלית{/p.ad.hasElevator} בבניין" not in t:
        fails.append("an inline block was moved - a false condition would merge two lines")
    if not any("{p.ad.buildingType ? '(' + p.ad.buildingType + ')' : ''}" in x for x in t):
        fails.append(f"'()' wrapper not turned into a ternary: {t}")
    if not any(b.get(f"{{{W}}}type") == "page" for b in Docx(out).trees["word/document.xml"].iter(f"{{{W}}}br")):
        fails.append("the page break paragraph was removed")

    # real_check: form defaults fill fields the project never set
    data, _ = real_check.build_data({"a": None}, {}, {"fields": [
        {"name": "a", "loop": None, "kind": "select", "default": "ברירת מחדל"},
        {"name": "b", "loop": None, "kind": "select", "default": "ב"},
        {"name": "c", "loop": None, "kind": "text", "default": None}]})
    if data["p"]["ad"].get("a") != "ברירת מחדל" or data["p"]["ad"].get("b") != "ב" or "c" in data["p"]["ad"]:
        fails.append(f"defaults not applied like Quicker: {data['p']['ad']}")

    # real_check: a numbered section that prints only its heading
    d = Document()
    for text in ("מצב משפטי:", "", "מצב תכנוני:", "לא נדרש", "שיקולים:", "טקסט"):
        p = d.add_paragraph(text)
        if text.endswith(":"):
            p._p.get_or_add_pPr().append(parse_xml(
                f'<w:numPr xmlns:w="{W}"><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>'))
    d.part.numbering_part._element = parse_xml(
        f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="90"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
        '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'
        '<w:num w:numId="7"><w:abstractNumId w:val="90"/></w:num></w:numbering>')
    sec = os.path.join(w, "sections.docx")
    d.save(sec)
    got = real_check.empty_sections(sec)
    if got != ["מצב משפטי"]:
        fails.append(f"empty sections: {got}, expected ['מצב משפטי']")
    for f in fails:
        print("FAIL:", f)
    print("blank lines:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
