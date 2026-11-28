#!/usr/bin/env python3
"""
Quality check of ONE project before its report is produced - what would go wrong in the signed report.

Usage:
    python3 qa_check.py --form form.json --ad ad.json --project project.json \
        [--preflight preflight.json] [--report-date YYYY-MM-DD] [--md out.md] [--json out.json]

form.json      get_project_form_template (or get_form_template of the project's form)
ad.json        get_project_additional_details (the form data)
project.json   get_project (the project card)
preflight.json preflight_report for the template the office will produce (optional, recommended): which
               fields that template prints would come out empty
--template     that template's .docx (optional): an empty field the template prints only inside its own
               condition ({#x}...{x}...{/x}) leaves nothing behind - it is not listed
--report-date  the date the report will be signed (default today) - decides the visit/extract limits and
               which standard version applies (9.1 from 1.1.2027)

Levels:
  חוסם    the report would state something wrong or unfinished: a review note ("⚠️ לבדיקה") that prints
          as-is, gush/helka that differ between the project and the extract, a visit older than 3 months,
          the 9.1 area missing in a report signed from 2027
  לבדיקה  likely a mistake: a value the form hides (it keeps printing if the template prints it), a field
          the template prints that is empty, an answer that isn't one of the options, areas that differ
  לידיעה  worth a look: borrowers who aren't the registered owners (normal in a purchase), a free value
          in a list with "other"
Exit code: 2 when there is a חוסם finding, else 0.

Checks that need fields the form doesn't have are skipped and listed - every office's form differs.
Nothing here decides a value or rewrites data: it lists what to fix, with the field's label.
"""
import json
import os
import re
import sys
from datetime import date, datetime, timedelta, timezone

sys.path.insert(0, os.path.dirname(__file__))
from formlib import label_of, load_form, options_of, org_list_of, walk  # noqa: E402
from formlogic import condition_value, visibility_conds  # noqa: E402

REVIEW_RE = re.compile(r"⚠️|⚠|לבדיקה\s*:|\bTODO\b|\?\?\?|\bXXX\b")
BLOCK, CHECK, INFO = "חוסם", "לבדיקה", "לידיעה"


def load_any(path):
    data = json.load(open(path, encoding="utf-8"))
    if isinstance(data, dict) and isinstance(data.get("content"), list):
        data = json.loads(data["content"][0]["text"])
    return data


# ----------------------------------------------------------------------------- dates (Israel time)
def _last_sunday(year, month):
    d = date(year, month + 1, 1) - timedelta(days=1) if month < 12 else date(year, 12, 31)
    while d.weekday() != 6:
        d -= timedelta(days=1)
    return d


def israel_date(value):
    """'2026-11-10T22:00:00.000Z' (stored in UTC) -> the date in Israel; 'YYYY-MM-DD' as is."""
    if not value or not isinstance(value, str):
        return None
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?", value)
    if not m:
        return None
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if m.group(4) is None:
        return date(y, mo, d)
    t = datetime(y, mo, d, int(m.group(4)), int(m.group(5)), tzinfo=timezone.utc)
    dst_start = _last_sunday(y, 3) - timedelta(days=2)      # Friday before the last Sunday of March
    dst_end = _last_sunday(y, 10)
    offset = 3 if dst_start <= t.date() < dst_end else 2
    return (t + timedelta(hours=offset)).date()


def months_between(a, b):
    """Calendar months from a to b (a <= b), fractional by days."""
    return (b.year - a.year) * 12 + (b.month - a.month) + (b.day - a.day) / 31.0


# ----------------------------------------------------------------------------- helpers
def empty(v):
    return v is None or v == "" or v == [] or v == {} or v is False


def first_row(ad, group):
    rows = ad.get(group)
    return rows[0] if isinstance(rows, list) and rows and isinstance(rows[0], dict) else {}


def num(v):
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def name_tokens(s):
    s = re.sub(r"[\"'׳״.,\-]", " ", str(s or ""))
    return {t for t in s.split() if len(t) > 1}


def guarded_fields(docx_path):
    """p.ad fields the template prints ONLY inside a block that tests the same field (empty -> nothing)."""
    from docxlib import Docx, collect, para_text
    paras, _ = collect(Docx(docx_path))
    stack, printed, unguarded = [], set(), set()
    for pi in paras:
        for m in re.finditer(r"\{([^{}]*)\}", para_text(pi.el)):
            t = m.group(1).strip()
            if t[:1] in "#^":
                stack.append(t[1:])
            elif t[:1] == "/":
                if stack:
                    stack.pop()
            else:
                for f in re.findall(r"p\.ad\.(\w+)", t):
                    printed.add(f)
                    if not any(re.search(r"\bp\.ad\." + f + r"\b", e) for e in stack) and                             not re.search(r"\?", t):                 # a ternary handles its own empty case
                        unguarded.add(f)
    return printed - unguarded


class QA:
    def __init__(self, form, ad, project, preflight=None, report_date=None, guarded=None):
        self.form, self.ad, self.p = form, ad, project
        self.report_date = report_date or date.today()
        self.findings, self.skipped = [], []
        self.infos = list(walk(form["schema"]))
        self.index = {i["path"]: i for i in self.infos}
        self.by_key = {i["key"]: i for i in self.infos if i["top"]}
        self.preflight = preflight
        self.guarded = guarded or set()

    def add(self, level, label, what, fix=""):
        self.findings.append({"level": level, "field": label, "what": what, "fix": fix})

    def label(self, key):
        i = self.by_key.get(key) or self.index.get(key) or next((x for x in self.infos if x["key"] == key), None)
        lab = (label_of(i["node"]) if i else "") or key
        if i and i.get("parent"):                       # a column of a group: "group title - column"
            g = self.index.get(i["parent"])
            if g:
                lab = f"{label_of(g['node']) or g['key']} - {lab}"
        return lab

    def has(self, *keys):
        missing = [k for k in keys if k not in self.by_key and k not in self.index]
        return not missing

    # ---- 1. review notes
    def review_notes(self):
        hits = {}

        def walk_v(v, key):
            if isinstance(v, dict):
                for k, x in v.items():
                    walk_v(x, k)
            elif isinstance(v, list):
                for x in v:
                    walk_v(x, key)
            elif isinstance(v, str) and REVIEW_RE.search(v):
                hits[key] = hits.get(key, 0) + 1
        for k, v in self.ad.items():
            walk_v(v, k)
        for k, n in sorted(hits.items()):
            self.add(BLOCK, self.label(k), "הערת בדיקה בתוך הערך (\"⚠️ לבדיקה...\") - תודפס בדוח כמו שהיא"
                     + (f" ({n} מקומות)" if n > 1 else ""), "לבדוק, לתקן את הערך ולמחוק את ההערה")

    # ---- 2. hidden fields that still hold a value / 3. visible fields left empty
    def visibility(self):
        pf_empty = set()
        if self.preflight:
            for e in self.preflight.get("empty") or []:
                pth = e.get("path") or ""
                if pth.startswith("p.ad.") and not pth.endswith(".length"):
                    pf_empty.add(pth[5:].split(".")[0])
        empties = []
        for info in self.infos:
            if not info["top"]:
                continue
            key, node = info["key"], info["node"]
            if node.get("hidden"):
                continue
            conds = visibility_conds(info, self.index)
            shown = True
            for c in conds:
                v = condition_value(c, self.ad)
                if v is False:
                    shown = False
                    break
            val = self.ad.get(key)
            if not shown and not empty(val) and node.get("type") not in ("read", "readNumber", "html"):
                self.add(CHECK, label_of(node) or key,
                         "יש ערך, אבל הטופס מסתיר את השדה בפרויקט הזה (התשובה שפותחת אותו השתנתה) - אם התבנית מדפיסה "
                         "אותו בלי אותו תנאי, הערך הישן ייכנס לדוח", "למחוק את הערך, או לבדוק שהתבנית מסתירה אותו")
            if shown and empty(val) and node.get("type") != "image":   # an empty image prints nothing
                if key in pf_empty and key not in self.guarded:
                    empties.append(label_of(node) or key)
                elif node.get("required") and not self.preflight:
                    self.add(CHECK, label_of(node) or key, "שדה חובה ריק", "למלא")
        if empties:
            self.add(CHECK, f"{len(empties)} שדות", "התבנית מדפיסה אותם, הטופס מציג אותם בפרויקט הזה, והם ריקים: "
                     + ", ".join(empties), "למלא את מה שחסר; שורה שתמיד ריקה - לבקש תנאי בתבנית")
        if not self.preflight:
            self.skipped.append("שדות ריקים שהתבנית מדפיסה - לא נבדק בלי preflight_report")

    # ---- 4. answers that aren't options
    def options(self):
        md = self.form.get("metadata") or {}
        for info in self.infos:
            if not info["top"]:
                continue
            node = info["node"]
            t = node.get("type")
            if t not in ("select", "radio", "checkboxList", "selectOther") or org_list_of(info, md):
                continue
            opts = options_of(node)
            v = self.ad.get(info["key"])
            vals = v if isinstance(v, list) else [v]
            for x in vals:
                if isinstance(x, str) and x and opts and x not in opts and not REVIEW_RE.search(x):
                    if t == "selectOther":
                        self.add(INFO, label_of(node) or info["key"], f"ערך חופשי '{x}' (לא מהרשימה)",
                                 "תנאי בתבנית על אפשרות מהרשימה לא יחול על הדוח הזה")
                    else:
                        self.add(CHECK, label_of(node) or info["key"], f"'{x}' אינו אחת מהאפשרויות ({' / '.join(opts[:6])})",
                                 "לבחור אפשרות מהרשימה - תנאים בתבנית ובטופס משווים לנוסח המדויק")

    # ---- 5. consistency between sources
    def parcel(self):
        pg, ph, ps = (str(self.p.get(k) or "").strip() for k in ("gush", "helka", "subHelka"))
        if not pg:
            return
        rows = []
        for ex in (self.ad.get("perutNesachTabo") or []):
            for r in (ex.get("nesachTabogushchelka") or []) if isinstance(ex, dict) else []:
                rows.append(("נסח", str(r.get("nesachTabogush") or ""), str(r.get("nesachTabohelka") or ""),
                             str(r.get("nesachTabosubHelka") or "")))
        ad_row = first_row(self.ad, "addressDetails")
        if ad_row:
            rows.append(("פרטי הכתובת בטופס", str(ad_row.get("gush") or ""), str(ad_row.get("helka") or ""),
                         str(ad_row.get("subHelka") or "")))
        if not rows:
            self.skipped.append("גוש/חלקה מול הנסח - אין גוש/חלקה בנסח שבטופס")
            return
        for src, g, h, s in rows:
            if not g:
                continue
            diff = [n for n, a, b in (("גוש", pg, g), ("חלקה", ph, h), ("תת חלקה", ps, s)) if a and b and a != b]
            if diff:
                self.add(BLOCK, "גוש / חלקה", f"{', '.join(diff)} בכרטיס הפרויקט ({pg}/{ph}/{ps}) שונים מ{src} ({g}/{h}/{s})",
                         "לתקן לפי הנסח - הזיהוי מודפס בכותרת ובכמה פרקים")

    def areas(self):
        vals = []
        if num(self.p.get("squareMeter")):
            vals.append(("שטח בכרטיס הפרויקט", num(self.p.get("squareMeter"))))
        if num(self.ad.get("squareMeter")):
            vals.append((self.label("squareMeter"), num(self.ad.get("squareMeter"))))
        ex = first_row(self.ad, "perutNesachTabo")
        if num(ex.get("nesachTaboRegistered")):
            vals.append(("שטח רשום בנסח", num(ex.get("nesachTaboRegistered"))))
        if len(vals) < 2:
            return
        lo, hi = min(v for _, v in vals), max(v for _, v in vals)
        if hi - lo > max(0.5, 0.01 * hi):
            self.add(CHECK, "שטח רשום", "השטח שונה בין המקורות: " + ", ".join(f"{n} {v:g}" for n, v in vals),
                     "לאחד לפי הנסח (ולציין מקור)")

    def owners(self):
        owners = [o.get("nesachTaboName") for ex in (self.ad.get("perutNesachTabo") or []) if isinstance(ex, dict)
                  for o in (ex.get("nesachTaboOwner") or []) if isinstance(o, dict) and o.get("nesachTaboName")]
        borrowers = [b.get("borrowerName") for b in (self.ad.get("borrowers") or [])
                     if isinstance(b, dict) and b.get("borrowerName")]
        if not owners or not borrowers:
            return
        otoks = [name_tokens(o) for o in owners]
        purchase = re.search(r"רכיש", " ".join(str(x) for x in (self.p.get("appraisalPurpose"), self.ad.get("loanPurpose"),
                                                                    self.ad.get("appraisalPurpose")) if x))
        for b in borrowers:
            bt = name_tokens(b)
            if not any(len(bt & ot) >= min(2, len(bt)) for ot in otoks):
                self.add(INFO, "לווים מול בעלים", "לווה שאינו מופיע בבעלים בנסח"
                         + (" - צפוי ברכישה" if purchase else ""),
                         "" if purchase else "לבדוק את הקשר של הלווה לנכס (מודפס בדוח)")

    def dates(self):
        rd = self.report_date
        vd = israel_date(self.ad.get("visitDate")) if "visitDate" in self.ad else None
        if vd:
            if vd > rd:
                self.add(CHECK, self.label("visitDate"), f"תאריך הביקור ({vd:%d/%m/%Y}) אחרי תאריך הדוח")
            elif months_between(vd, rd) > 3:
                self.add(BLOCK, self.label("visitDate"), f"הביקור ({vd:%d/%m/%Y}) מלפני יותר מ-3 חודשים",
                         "תקן 1.1: ביקור עד 3 חודשים לפני הדוח - ביקור חוזר")
        elif "visitDate" in self.by_key:
            self.add(CHECK, self.label("visitDate"), "אין תאריך ביקור", "תקן 1.1 דורש תאריך ומי ביקר")
        dd = israel_date(self.ad.get("determinesDate") or self.p.get("determinesDate"))
        if not dd:
            self.add(CHECK, "המועד הקובע", "אין מועד קובע", "תקן 1.1: \"המועד הקובע לשומה הוא ...\"")
        ex = first_row(self.ad, "perutNesachTabo")
        ed = israel_date(ex.get("nesachTaboDate")) if ex else None
        if ed and (not dd or dd == rd or abs((dd - rd).days) <= 7):
            if months_between(ed, rd) > 3:
                self.add(BLOCK, "תאריך הנסח", f"הנסח ({ed:%d/%m/%Y}) מלפני יותר מ-3 חודשים",
                         "תקן 7.1: נסח עד 3 חודשים כשהמועד הקובע הוא מועד הדוח (בתקן 19 - עד חודשיים)")

    def standard_91(self):
        if self.report_date < date(2027, 1, 1):
            return
        kind = " ".join(str(x) for x in (self.p.get("propertyType"), self.p.get("propertyDestiny")) if x)
        if not re.search(r"מגורים|דיר|צמוד קרקע|דופלקס|פנטהאוז|גן", kind):
            return
        f91 = [i for i in self.infos if i["top"] and re.search(r"9\.1", label_of(i["node"]) or "")]
        if not f91:
            self.add(CHECK, "שטח דירה (תקן 9.1)", "דוח שנחתם מ-1.1.2027 - בטופס אין שדה לשטח לפי 9.1",
                     "להוסיף לטופס (quicker-appraisal-form, מתכון 9.1)")
        elif all(empty(self.ad.get(i["key"])) for i in f91 if i["node"].get("type") in ("currency", "number")):
            self.add(BLOCK, "שטח דירה (תקן 9.1)", "דוח שנחתם מ-1.1.2027 - שטח הדירה לפי 9.1 לא מולא",
                     "למדוד/לחשב לפי 9.1 (בלי מרפסות שמש וגגות) ולציין מקור")

    def run(self):
        for fn in (self.review_notes, self.visibility, self.options, self.parcel, self.areas, self.owners,
                   self.dates, self.standard_91):
            fn()
        order = {BLOCK: 0, CHECK: 1, INFO: 2}
        self.findings.sort(key=lambda f: order[f["level"]])
        return self.findings


def to_md(qa, project):
    f = qa.findings
    n = {lvl: sum(1 for x in f if x["level"] == lvl) for lvl in (BLOCK, CHECK, INFO)}
    title = " ".join(str(project.get(k) or "") for k in ("number", "street", "house", "city")).strip()
    L = [f"# בקרת איכות לפני הפקה - {title}", "",
         f"תאריך הדוח: {qa.report_date:%d/%m/%Y} | חוסם: {n[BLOCK]} | לבדיקה: {n[CHECK]} | לידיעה: {n[INFO]}", ""]
    if not f:
        L.append("לא נמצא דבר לתיקון.")
    for lvl in (BLOCK, CHECK, INFO):
        items = [x for x in f if x["level"] == lvl]
        if not items:
            continue
        L += [f"## {lvl}", "", "| שדה | מה | מה לעשות |", "|---|---|---|"]
        L += [f"| {x['field']} | {x['what']} | {x['fix']} |" for x in items]
        L.append("")
    if qa.skipped:
        L += ["## לא נבדק", ""] + [f"- {s}" for s in qa.skipped]
    return "\n".join(L) + "\n"


def main():
    args = sys.argv[1:]
    opt = {}
    for k in ("--form", "--ad", "--project", "--preflight", "--report-date", "--md", "--json", "--template"):
        if k in args:
            i = args.index(k)
            opt[k] = args[i + 1]
            del args[i:i + 2]
    if not all(k in opt for k in ("--form", "--ad", "--project")):
        sys.exit(__doc__)
    rd = date.fromisoformat(opt["--report-date"]) if "--report-date" in opt else None
    qa = QA(load_form(opt["--form"]), load_any(opt["--ad"]), load_any(opt["--project"]),
            load_any(opt["--preflight"]) if "--preflight" in opt else None, rd,
            guarded_fields(opt["--template"]) if "--template" in opt else None)
    qa.run()
    md = to_md(qa, qa.p)
    if "--md" in opt:
        open(opt["--md"], "w", encoding="utf-8").write(md)
    if "--json" in opt:
        json.dump({"findings": qa.findings, "skipped": qa.skipped}, open(opt["--json"], "w", encoding="utf-8"),
                  ensure_ascii=False, indent=1)
    print(md)
    sys.exit(2 if any(x["level"] == BLOCK for x in qa.findings) else 0)


if __name__ == "__main__":
    main()
