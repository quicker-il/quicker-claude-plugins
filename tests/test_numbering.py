#!/usr/bin/env python3
"""Sub-items numbered by a list of their own (the "10.4 -> 12" jump): numlib finds them, lint reports
detached-sublist with a fix op, apply_plan relink_sublist ties them to the heading - checked with a
conditional numbered section before the heading both present and removed. Needs python-docx.
Usage: python3 tests/test_numbering.py <catalog.json>"""
import copy
import json
import os
import subprocess
import sys
import tempfile

from docx import Document
from docx.oxml import parse_xml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
S = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-template/scripts")
sys.path.insert(0, S)
import numlib  # noqa: E402
from docxlib import Docx, T  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NUMBERING = f"""<w:numbering xmlns:w="{W}">
<w:abstractNum w:abstractNumId="90"><w:multiLevelType w:val="hybridMultilevel"/>
 <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
 <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:isLgl/><w:lvlText w:val="%1.%2"/></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="91"><w:multiLevelType w:val="hybridMultilevel"/>
 <w:lvl w:ilvl="0"><w:start w:val="2"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
 <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/>
  <w:pPr><w:ind w:left="1069" w:hanging="360"/></w:pPr><w:rPr><w:b/><w:u w:val="single"/></w:rPr></w:lvl>
</w:abstractNum>
<w:num w:numId="7"><w:abstractNumId w:val="90"/></w:num>
<w:num w:numId="8"><w:abstractNumId w:val="91"/></w:num>
</w:numbering>"""


def numbered(d, text, num_id, ilvl):
    p = d.add_paragraph(text)
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:numPr xmlns:w="{W}"><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>'))
    return p


def labels(path, drop=None):
    """[(label, text)] of the visible numbered paragraphs; `drop` = text of a paragraph to remove first
    (a conditional section the report leaves out)."""
    d = Docx(path)
    root = d.trees[numlib.DOCUMENT]
    if drop:
        for p in numlib.body_paragraphs(root):
            if "".join(t.text or "" for t in p.iter(T)) == drop:
                p.getparent().remove(p)
    num = numlib.Numbering(numlib.numbering_root(d))
    paras = numlib.body_paragraphs(root)
    lab = numlib.simulate(paras, num)
    return [(lab[i], "".join(t.text or "" for t in paras[i].iter(T))) for i in sorted(lab) if numlib.has_text(paras[i])]


def main():
    cat = sys.argv[1]
    w = tempfile.mkdtemp()
    d = Document()
    numbered(d, "מבוא", 7, 0)
    numbered(d, "סעיף מותנה", 7, 0)
    numbered(d, "מצב משפטי", 7, 0)
    numbered(d, "", 8, 0)                       # empty paragraphs that push the sub-list's own counter
    numbered(d, "", 8, 0)
    numbered(d, "נסח רישום", 8, 1)
    numbered(d, "מסמכי בית משותף", 8, 1)
    numbered(d, "מצב תכנוני", 7, 0)
    np_ = d.part.numbering_part
    np_._element = parse_xml(NUMBERING)
    src = os.path.join(w, "in.docx")
    d.save(src)
    fails = []

    g = numlib.detached_sublists(Docx(src))
    if len(g) != 1 or g[0]["shows"] != ["3.1.", "3.2."] or len(g[0]["advancers"]) != 2:
        fails.append(f"detached sub-list not found as expected: {g}")
    before = dict((t, l) for l, t in labels(src, drop="סעיף מותנה"))
    if before.get("מצב משפטי") != "2." or before.get("נסח רישום") != "3.1.":
        fails.append(f"fixture does not reproduce the jump: {before}")

    fix = os.path.join(w, "fix.json")
    r = subprocess.run([sys.executable, os.path.join(S, "lint_template.py"), src, cat, "--quiet", "--fix-ops", fix,
                        "--json", os.path.join(w, "lint.json")], capture_output=True, text=True, encoding="utf-8")
    issues = json.load(open(os.path.join(w, "lint.json"), encoding="utf-8"))["issues"]
    if not any(i["code"] == "detached-sublist" for i in issues):
        fails.append("lint did not report detached-sublist:\n" + r.stdout)
    ops = json.load(open(fix, encoding="utf-8"))["ops"]
    rel = [o for o in ops if o["op"] == "relink_sublist"]
    if rel != [dict(rel[0], sub_num="8", main_num="7", level=1)] if rel else True:
        fails.append(f"fix op wrong: {ops}")

    out = os.path.join(w, "out.docx")
    plan = os.path.join(w, "plan.json")
    json.dump({"ops": rel}, open(plan, "w", encoding="utf-8"))
    r = subprocess.run([sys.executable, os.path.join(S, "apply_plan.py"), src, plan, out], capture_output=True,
                       text=True, encoding="utf-8")
    res = json.loads(r.stdout)
    if res["errors"]:
        fails.append(f"relink errors: {res['errors']}")
    if numlib.detached_sublists(Docx(out)):
        fails.append("still detached after relink_sublist")
    for drop, head in ((None, "3"), ("סעיף מותנה", "2")):
        lab = dict((t, l) for l, t in labels(out, drop=drop))
        want = {"מצב משפטי": f"{head}.", "נסח רישום": f"{head}.1.", "מסמכי בית משותף": f"{head}.2.",
                "מצב תכנוני": f"{int(head) + 1}."}
        if any(lab.get(k) != v for k, v in want.items()):
            fails.append(f"numbering after relink ({'without' if drop else 'with'} the conditional section): "
                         f"{lab} - expected {want}")
    lv = numlib.Numbering(numlib.numbering_root(Docx(out)))
    if lv.text("90", 1) != "%1.%2." or lv.lvl("90", 1).find(f"{{{W}}}rPr/{{{W}}}u") is None:
        fails.append("the sub-items lost their look (level text / underline not copied)")
    # not safe -> refused, nothing changed
    try:
        dd = Docx(out)
        numlib.relink_sublist(dd, "8", "7", 1)
        fails.append("a second relink into a used level must be refused")
    except ValueError:
        pass
    for f in fails:
        print("FAIL:", f)
    print("numbering:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
