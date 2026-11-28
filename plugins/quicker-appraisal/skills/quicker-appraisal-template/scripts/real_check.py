#!/usr/bin/env python3
"""
Render a template with the data of REAL projects (both engines) and report what sample data can't show.

Usage:
    python3 real_check.py <template.docx> <catalog.json> <work_dir> \
        --case ad1.json project1.json [--case ad2.json project2.json ...] [--md report.md]

adN.json      - get_project_additional_details reply (the form data, p.ad)
projectN.json - get_project reply (the project card: p.*, the customer, the assigned appraiser)
Pick 3-6 recent projects of the template's form and kind (completed ones carry the most data; include
one of each branch the template has - short/extended, flat/house, with/without a lease...).

Per project and engine it reports:
  - engine errors (the report would not be produced) and leftovers ([object Object] / undefined / tags)
  - review notes that would print into the report: values the office (or AI Fill) left marked
    "⚠️ לבדיקה" / "TODO" / "???" - listed by field label, and whether they reach the output
  - choice values that are not among the field's options (old option text, typos, values AI Fill made
    up): every `== 'option'` branch on such a field misses
  - labels left hanging with no value ("גוש: ." / "מספר כניסות:") - data that is missing for this
    project; when the same label hangs in most projects, the line needs a condition
  - empty paragraphs in the output, and numbered sections that print only their heading
Defaults: a field the project has no value for prints the form's defaultValue (as Quicker does - seen in a
real report: "לכבוד" printed the default bank for a project that never set it).
Images: the API returns the form data without images (Quicker loads them from Drive at render time), so
every image field gets ONE image - the case that breaks `.length` and `[0]`.

PRIVACY: the data and the renders are a client's. They stay in work_dir; the report holds labels,
option texts and counts - no names, IDs or descriptions. Don't attach the renders or quote values.
Exit code: 0 = every project rendered on both engines; 1 = an engine error or leftovers.
"""
import json
import os
import re
import subprocess
import sys
import zipfile
from datetime import datetime, timezone

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from validate import native_path, run  # noqa: E402

SAMPLE_IMG = os.path.normpath(os.path.join(HERE, "..", "assets", "sample.png"))
REVIEW_RE = re.compile(r"⚠️|⚠|לבדיקה\s*:|\bTODO\b|\?\?\?|XXX")
P_FIELDS = ["number", "name", "city", "street", "house", "neighborhood", "gush", "helka", "subHelka", "plot",
            "plotByTaba", "apartmentNumber", "floor", "rooms", "squareMeter", "appraisalType", "appraisalPurpose",
            "propertyType", "propertyDestiny", "status", "referrer", "referrerReference", "referrerCase",
            "apartmentOwner", "dueDate", "determinesDate", "visitDate", "visitContactName", "visitContactPhone"]
C_FIELDS = ["name", "phone", "email", "address", "city", "personalIdentity"]
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def load(path):
    data = json.load(open(path, encoding="utf-8"))
    if isinstance(data, dict) and isinstance(data.get("content"), list):          # raw MCP reply
        data = json.loads(data["content"][0]["text"])
    return data


def build_data(ad, project, catalog):
    ad = json.loads(json.dumps(ad))
    img = {"_type": "image", "path": SAMPLE_IMG, "width": 590, "height": 435}
    images = []
    for f in catalog["fields"]:            # Quicker prints a field's default value when the project has none
        if not f.get("loop") and f.get("default") not in (None, "") and ad.get(f["name"]) is None:
            ad[f["name"]] = f["default"]
    for f in catalog["fields"]:
        if f.get("kind") in ("image", "images") and not f.get("loop"):
            ad[f["name"]] = dict(img)
            images.append(f["name"])
    p = {k: project.get(k) for k in P_FIELDS if project.get(k) not in (None, "")}
    p["address"] = ", ".join(x for x in [" ".join(str(project.get(k) or "") for k in ("street", "house")).strip(),
                                         project.get("city") or ""] if x)
    p["agentName"] = ((project.get("assignUser") or {}).get("fullName")) or ""
    p["ad"] = ad
    cust = project.get("customer") or {}
    c = {k: cust.get(k, "") for k in C_FIELDS}
    now = datetime.now(timezone.utc)
    return {"p": p, "project": p, "c": c, "customers": [dict(c, isPrimary=True)] if cust else [],
            "today": now.astimezone().strftime("%d/%m/%Y"), "todayISO": now.strftime("%Y-%m-%dT%H:%M:%S.000Z"),
            "ownerName": "", "ownerManagerName": ""}, images


def walk_values(node, path=""):
    if isinstance(node, dict):
        for k, v in node.items():
            yield from walk_values(v, f"{path}.{k}" if path else k)
    elif isinstance(node, list):
        for v in node:
            yield from walk_values(v, path)
    elif isinstance(node, str):
        yield path, node


def paragraphs(docx_path):
    from lxml import etree
    root = etree.fromstring(zipfile.ZipFile(docx_path).read("word/document.xml"))
    return ["".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p")]


def empty_sections(path):
    """Numbered section headings that print with nothing under them (the next heading follows, only
    empty lines between) - e.g. "מצב משפטי:" when no document was ticked."""
    sys.path.insert(0, HERE)
    import numlib
    from docxlib import Docx, T as T_
    d = Docx(path)
    root = numlib.numbering_root(d)
    if root is None:
        return []
    paras = numlib.body_paragraphs(d.trees[numlib.DOCUMENT])
    lab = numlib.simulate(paras, numlib.Numbering(root))
    W_ = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    def text(p):
        return "".join(t.text or "" for t in p.iter(T_)).strip()
    heads = [i for i in sorted(lab) if re.fullmatch(r"\d+\.?", lab[i]) and text(paras[i])]
    out = []
    for a, b in zip(heads, heads[1:]):
        own = text(paras[a])
        if ":" not in own or own.split(":", 1)[1].strip(" .	"):
            continue
        if any(text(p) or p.find(".//" + W_ + "drawing") is not None for p in paras[a + 1:b]):
            continue
        out.append(own.split(":", 1)[0].strip())
    return out


HANG_RE = re.compile(r"^\s*([^:{}\n]{2,40}):[\s\t]*[.,;]?\s*$")


def main():
    args = sys.argv[1:]
    cases, md_out = [], None
    while "--case" in args:
        i = args.index("--case")
        cases.append((args[i + 1], args[i + 2]))
        del args[i:i + 3]
    if "--md" in args:
        i = args.index("--md"); md_out = args[i + 1]; del args[i:i + 2]
    if len(args) != 3 or not cases:
        sys.exit(__doc__)
    tpl, cat_path, work = args
    catalog = json.load(open(cat_path, encoding="utf-8"))
    labels = {f["name"]: f.get("label") or f["name"] for f in catalog["fields"]}
    options = {f["name"]: f.get("options") or [] for f in catalog["fields"]
               if f.get("kind") in ("select", "radio", "choice", "select_other") or f.get("options")}
    free = {f["name"] for f in catalog["fields"] if f.get("type") in ("selectOther",)}
    # headings and captions that end with ':' in the template itself are not "labels without a value"
    static = {m.group(1).strip() for t in paragraphs(tpl) for m in [HANG_RE.match(t)] if m}
    os.makedirs(os.path.join(work, "real"), exist_ok=True)
    harness = {}
    for eng in ("v3", "v8"):
        st = run(["bash", os.path.join(HERE, "setup_render.sh"), eng])
        if st.returncode == 0:
            harness[eng] = native_path(st.stdout.strip().splitlines()[-1])
    if not harness:
        sys.exit("render harness unavailable (node/npm) - run validate.py for the reason")

    L = [f"# בדיקה על נתוני פרויקטים אמיתיים - {os.path.basename(tpl)}", "",
         "הנתונים והפלטים נשארו מקומיים בתיקיית העבודה. בדוח: תוויות, נוסחי אפשרויות וספירות בלבד.",
         "כל שדה תמונה קיבל תמונה אחת (ה-API לא מחזיר תמונות; תמונה אחת היא המקרה ששובר `.length`).", ""]
    bad = 0
    hang_count = {}
    for n, (ad_path, pr_path) in enumerate(cases, 1):
        ad, project = load(ad_path), load(pr_path)
        data, images = build_data(ad, project, catalog)
        dp = os.path.join(work, "real", f"data_{n}.json")
        json.dump(data, open(dp, "w", encoding="utf-8"), ensure_ascii=False)
        kind = " / ".join(str(x) for x in (project.get("appraisalType"), project.get("propertyType")) if x)
        L.append(f"## פרויקט {n} ({kind})")
        # values that are notes for review, and choice values outside the options
        review = sorted({labels.get(path.split(".")[-1], path.split(".")[-1])
                         for path, v in walk_values(ad) if REVIEW_RE.search(v)})
        off = []
        for name, opts in options.items():
            v = ad.get(name)
            vals = v if isinstance(v, list) else [v]
            for x in vals:
                if isinstance(x, str) and x and opts and x not in opts and not REVIEW_RE.search(x):
                    off.append(f"{labels.get(name, name)}: '{x}'" + (" (ערך חופשי)" if name in free else ""))
        for pk in ("appraisalPurpose", "appraisalType", "propertyType"):
            pv = project.get(pk)
            if pv and pk in options and options[pk] and pv not in options[pk]:
                off.append(f"p.{pk}: '{pv}'")
        for eng, h in harness.items():
            out = os.path.join(work, "real", f"{eng}_{n}.docx")
            r = run(["node", os.path.join(h, "render_check.mjs"), tpl, dp, out])
            try:
                j = json.loads(r.stdout)
            except Exception:
                j = {"ok": False, "error": (r.stdout + r.stderr)[-300:]}
            if j.get("error"):
                bad += 1
                L.append(f"- **{eng}: הדוח לא הופק** - {j.get('error')}: {(j.get('message') or '')[:150]}")
                continue
            if not j.get("ok"):
                bad += 1
                for lo in j.get("leftovers", [])[:5]:
                    L.append(f"- **{eng}: שארית בפלט** - {(lo.get('context') or '')[:120]}")
            paras = paragraphs(out)
            empty = sum(1 for p in paras if not p.strip())
            printed_review = sum(1 for p in paras if REVIEW_RE.search(p))
            hanging = [m.group(1).strip() for p in paras for m in [HANG_RE.match(p)] if m and m.group(1).strip() not in static]
            if eng == "v3":
                for h_ in set(hanging):
                    hang_count[h_] = hang_count.get(h_, 0) + 1
                L.append(f"- הופק ב-v3{' וב-v8' if 'v8' in harness else ''}: {len(paras)} פסקאות, {empty} ריקות")
                if review:
                    L.append(f"- **הערות 'לבדיקה' בנתונים** ({len(review)} שדות): {', '.join(review[:12])}"
                             + (f" - {printed_review} מהן מגיעות לדוח כמו שהן" if printed_review else " - לא מגיעות לדוח"))
                if off:
                    L.append(f"- **ערכים שאינם מהאפשרויות** (תנאי `==` עליהם לא יתקיים): {'; '.join(off[:8])}")
                if hanging:
                    L.append(f"- תוויות בלי ערך: {', '.join(sorted(set(hanging))[:12])}")
                bare = empty_sections(out)
                if bare:
                    L.append(f"- **סעיפים שיודפסו בלי תוכן** (רק הכותרת): {', '.join(bare)} - חסרים נתונים בפרויקט, "
                             "או שהתבנית צריכה נוסח למקרה הזה")
        L.append("")
    common = sorted((k for k, v in hang_count.items() if v >= max(2, (len(cases) + 1) // 2)), key=lambda k: -hang_count[k])
    if common:
        L += ["## תוויות שנשארות ריקות ברוב הפרויקטים", "",
              "השדה לא ממולא בדרך כלל - השורה צריכה תנאי (`wrap_block`), או שהשדה צריך הנחיית AI Fill:", ""]
        L += [f"- {k} ({hang_count[k]} מתוך {len(cases)})" for k in common]
        L.append("")
    md = "\n".join(L) + "\n"
    if md_out:
        open(md_out, "w", encoding="utf-8").write(md)
    print(md)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
