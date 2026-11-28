#!/usr/bin/env python3
"""
The visit checklist of THIS office: the questions its form asks at the property (the visit tab), in the
form's order, for this property - fields the form hides for it left out, fields already filled from
documents marked to verify, choices listed so the answer can be picked on the spot.

Usage:
    python3 visit_checklist.py form.json [--ad ad.json] [--set buildingType=בנייה רוויה ...] [--md out.md]

form.json  get_project_form_template (the project's form) or get_form_template
ad.json    get_project_additional_details - what is already known (from documents / AI Fill)
--set      answers known before the visit (property kind, bank...) - more fields resolve
A field whose display depends on something not known yet is kept, marked "(רק אם ...)".
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(__file__))
from formlib import label_of, load_form, options_of, tabs_of, walk  # noqa: E402
from formlogic import UDict, UNKNOWN, condition_value, visibility_conds  # noqa: E402

SKIP_TYPES = {"read", "readNumber", "html"}
REVIEW_RE = re.compile(r"⚠️|⚠|לבדיקה\s*:")


def short_cond(c):
    s = c if isinstance(c, str) else json.dumps(c, ensure_ascii=False)
    s = re.sub(r"project\.additionalDetails\.", "", s)
    return s[:90]


def main():
    args = sys.argv[1:]
    sets, opt = {}, {}
    while "--set" in args:
        i = args.index("--set")
        k, _, v = args[i + 1].partition("=")
        sets[k] = True if v == "true" else False if v == "false" else v
        del args[i:i + 2]
    for k in ("--ad", "--md"):
        if k in args:
            i = args.index(k)
            opt[k] = args[i + 1]
            del args[i:i + 2]
    if len(args) != 1:
        sys.exit(__doc__)
    form = load_form(args[0])
    ad = json.load(open(opt["--ad"], encoding="utf-8")) if opt.get("--ad") else {}
    model = UDict({k: v for k, v in ad.items() if v not in (None, "", [])})
    model.update(sets)
    infos = list(walk(form["schema"]))
    index = {i["path"]: i for i in infos}
    md = form.get("metadata") or {}
    titles = {k: (v or {}).get("title") for k, v in ((md.get("sections") or {}).items())}
    visit = next((t for t in tabs_of(form) if t.get("key") == "visit"), None)
    sections = visit["sections"] if visit else []
    L = [f"# רשימת ביקור - {form.get('title')}", ""]
    if not visit:
        L.append("בטופס אין לשונית ביקור - הרשימה ריקה. (בטפסי Quicker הלשונית נקראת visit.)")
    total = known = 0
    for sec in sections:
        rows = []
        for info in infos:
            if info["section"] != sec or not info["top"]:
                continue
            node = info["node"]
            if node.get("hidden") or node.get("type") in SKIP_TYPES:
                continue
            conds = visibility_conds(info, index)
            vals = [condition_value(c, model) for c in conds]
            if any(v is False for v in vals):
                continue
            unknown = [c for c, v in zip(conds, vals) if v is UNKNOWN]
            lab = label_of(node)
            lab = None if lab == info["key"] else lab        # label_of falls back to the internal name
            lab = lab or node.get("title") or node.get("subTitle")
            if not lab and info["kind"] == "group":       # a group with no title: name it by its columns
                cols = [label_of(i["node"]) for i in infos if i.get("parent") == info["path"] and label_of(i["node"])]
                lab = ", ".join(cols[:4]) + ("..." if len(cols) > 4 else "")
            lab = lab or info["key"]
            kind = "group" if info["kind"] == "group" else node.get("type")
            cur = ad.get(info["key"])
            mark = "☐"
            extra = ""
            if cur not in (None, "", [], {}):
                mark = "↻"
                known += 1
                if isinstance(cur, str) and REVIEW_RE.search(cur):
                    extra = " - **יש הערת בדיקה: לברר בביקור**"
            if kind == "image":
                lab = "📷 " + lab
            elif kind == "group":
                lab = "▤ " + lab + " (טבלה)"
            opts = options_of(node)
            line = f"- {mark} {lab}"
            if opts and kind in ("select", "radio", "selectOther", "checkboxList"):
                line += ": " + " / ".join(opts[:10]) + (" / אחר" if kind == "selectOther" else "")
            elif kind == "checkbox":
                line += ": כן / לא"
            if unknown:
                line += f" _(רק אם {short_cond(unknown[0])})_"
            rows.append(line + extra)
            total += 1
        if rows:
            L += [f"## {titles.get(sec) or sec}", ""] + rows + [""]
    L.insert(2, f"{total} שאלות לביקור | ↻ = כבר מולא ממסמכים, לאמת במקום | ☐ = למלא | 📷 = לצלם")
    L.insert(3, "")
    out = "\n".join(L) + "\n"
    if opt.get("--md"):
        open(opt["--md"], "w", encoding="utf-8").write(out)
    print(out)


if __name__ == "__main__":
    main()
