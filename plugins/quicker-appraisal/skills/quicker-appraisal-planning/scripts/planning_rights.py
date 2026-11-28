#!/usr/bin/env python3
"""
The planning chapter (standard 6.1) and the rights chapter (standard 7.1) of an Israeli appraisal - built
from Quicker's sources and the project's form, with the source next to every statement and a list of what
is still missing. It drafts; it never states a building right it has not read, and the appraiser signs.

Usage:
    python3 planning_rights.py plans  taba.json [--status s1.json ...] [--read 4013776 ...] [--md out.md]
    python3 planning_rights.py rights ad.json [--report-date YYYY-MM-DD] [--md out.md]

plans   taba.json = list_taba_plans({gush, helka}); --status = lookup_gov_taba_status replies (validity
        check against the national register); --read = planIds whose takanon you actually read (fetch_document)
        - only those may be summarised; the others are listed "לא נקרא".
rights  ad.json = get_project_additional_details. Uses the system-form names (perutNesachTabo...): the
        extract group, owners, mortgages, notes, linkages, common property.

6.1 per plan: type, number, name, status + status date with publication reference, designation and
uses, building rights, conditions for a permit; record each source (site, date) and any oral information
(content, name, role, date). 7.1: registration status is mandatory; order register -> rights
confirmations -> contracts; extract from the official source up to 3 months old (when the valuation date
is the report date); opening line = register type + extract date; owners and shares; the share in the
common property AS A FRACTION; linkages; bylaws מצוי/מוסכם; relevant notes (warning notes, mortgages,
easements).
"""
import json
import re
import sys
from datetime import date

REVIEW_RE = re.compile(r"⚠️|⚠|לבדיקה\s*:")
VALID = re.compile(r"תוקף|תקפה|פורסמה")
PENDING = re.compile(r"הפקד|הוחלט|77|78|הוכרז")


def load(path):
    data = json.load(open(path, encoding="utf-8"))
    if isinstance(data, dict) and isinstance(data.get("content"), list):
        data = json.loads(data["content"][0]["text"])
    return data


def ddmmyy(s):
    s = (s or "").strip()
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{2,4})$", s)
    if not m:
        return s
    y = int(m.group(3))
    y = y + (1900 if y > 50 else 2000) if y < 100 else y
    return f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{y}"


def plans(args):
    opt, statuses, read = {}, [], set()
    while "--status" in args:
        i = args.index("--status"); statuses.append(load(args[i + 1])); del args[i:i + 2]
    while "--read" in args:
        i = args.index("--read"); read.add(str(args[i + 1])); del args[i:i + 2]
    if "--md" in args:
        i = args.index("--md"); opt["md"] = args[i + 1]; del args[i:i + 2]
    rep = load(args[0])
    rows = rep.get("plansSmall") or rep.get("plans") or []
    today = date.today().strftime("%d/%m/%Y")
    L = ["# המצב התכנוני - טיוטה (תקן 6.1)", "",
         f"מקור: איתור תב\"עות רמ\"י (TabaSearch), נשלף {today}. סדר האיסוף לפי התקן: אתר הוועדה המקומית (דף מידע "
         "תכנוני) -> מנהל התכנון -> אתרים נוספים / פנייה לוועדה. להוסיף את המקורות שנבדקו בפועל.", "",
         "| מס' תכנית | מהות | סטטוס | תאריך סטטוס | מסמכים | נקרא |", "|---|---|---|---|---|---|"]
    pending, unread = [], []
    for p in rows:
        num, pid = p.get("planNumber", ""), str(p.get("planId", ""))
        docs = p.get("documents") or []
        tak = next((d["url"] for d in docs if d.get("kind") == "takanon"), "")
        st = p.get("status", "")
        if PENDING.search(st) and not VALID.search(st):
            pending.append(num)
        if pid not in read:
            unread.append(num)
        links = " ".join(f"[{'תקנון' if d.get('kind') == 'takanon' else 'תשריט' if d.get('kind') == 'tasrit' else d.get('info', 'נספח')}]({d['url']})"
                         for d in docs if d.get("kind") in ("takanon", "tasrit", "nispach"))
        L.append(f"| {num} | {(p.get('mahut') or '').strip() or '—'} | {st} | {ddmmyy(p.get('statusDate'))} | {links} | "
                 f"{'✓' if pid in read else '✗'} |")
    L.append("")
    if statuses:
        L += ["## אימות מול מאגר התב\"עות הארצי", ""]
        for s in statuses:
            L.append(f"- {json.dumps(s, ensure_ascii=False)[:200]}")
        L.append("")
    L += ["## לפני שזה נכנס לדוח", ""]
    if not rows:
        L.append("- לא נמצאו תכניות לגוש/חלקה במאגר רמ\"י - לבדוק באתר הוועדה המקומית ובמנהל התכנון, ולציין שבוצעה בדיקה")
    if unread:
        L.append(f"- **לא נקראו**: {', '.join(unread)} - ייעוד, זכויות בנייה והוראות נכתבים רק אחרי קריאת התקנון "
                 "(fetch_document על קישור התקנון). אסור לסכם תכנית שלא נקראה")
    if pending:
        L.append(f"- תכניות שאינן בתוקף ({', '.join(pending)}) - לתאר ולשקול השפעה על השווי והיטל השבחה")
    L += ["- זכויות הבנייה, תנאים להיתר והוראות לפי סעיף 78 - מהתקנון, עם הפניה לסעיף",
          "- תיק הבניין: לכל היתר מספר, תאריך, מהות, טבלת שטחים לפי קומה ושימוש (עיקרי/שירות); טופס 4/5",
          "- **חריגות בנייה** (חובה לציין, כולל שימוש בניגוד להיתר) - חומרה, זכויות פנויות להכשרה, גיל",
          "- מידע בעל פה: תוכן, שם, תפקיד, תאריך; גוף שלא ענה - לציין, ואת ההנחות"]
    md = "\n".join(L) + "\n"
    if opt.get("md"):
        open(opt["md"], "w", encoding="utf-8").write(md)
    print(md)
    return 0


def heb_date(v):
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", str(v or ""))
    return f"{m.group(3)}/{m.group(2)}/{m.group(1)}" if m else (v or "")


def months_between(a, b):
    return (b.year - a.year) * 12 + (b.month - a.month) + (b.day - a.day) / 31.0


def rights(args):
    opt = {}
    for k in ("--md", "--report-date"):
        if k in args:
            i = args.index(k); opt[k] = args[i + 1]; del args[i:i + 2]
    ad = load(args[0])
    rd = date.fromisoformat(opt["--report-date"]) if opt.get("--report-date") else date.today()
    ex = (ad.get("perutNesachTabo") or [{}])[0] if isinstance(ad.get("perutNesachTabo"), list) and ad.get("perutNesachTabo") else {}
    missing, review = [], []

    def val(k, label, src=ex):
        v = src.get(k) if isinstance(src, dict) else None
        if v in (None, "", []):
            missing.append(label)
            return None
        if isinstance(v, str) and REVIEW_RE.search(v):
            review.append(label)
            return None
        return v

    L = ["# הזכויות בנכס - טיוטה (תקן 7.1)", ""]
    if not ex:
        L += ["אין פירוט נסח בטופס. מצב הרישום הוא סעיף חובה בכל שומה (תקן 7.1): לצרף נסח מהמקור הרשמי, או לציין "
              "\"הנכס נשוא השומה טרם נרשם בפנקסי המקרקעין\" ולפרט את מסמכי הזכויות.", ""]
        missing.append("פירוט נסח / מצב הרישום")
    else:
        pinkas = val("nesachTaboPinkas", "סוג הפנקס")
        edate = val("nesachTaboDate", "תאריך הנסח")
        lishka = val("nesachTaboLishka", "לשכת רישום")
        L.append(f"הוצג בפני נסח רישום מקרקעין{' מפנקס ' + pinkas if pinkas else ''}"
                 f"{', לשכת רישום מקרקעין ' + lishka if lishka else ''}{', מיום ' + heb_date(edate) if edate else ''}, ממנו עולים, "
                 "בין היתר, הפרטים הבאים:")
        if edate:
            try:
                ed = date.fromisoformat(str(edate)[:10])
                if months_between(ed, rd) > 3:
                    L.append(f"\n> ⚠ הנסח מיום {ed:%d/%m/%Y} - יותר מ-3 חודשים לפני הדוח (תקן 7.1, כשהמועד הקובע הוא מועד "
                             "הדוח). להפיק נסח עדכני.")
            except ValueError:
                pass
        gh = (ex.get("nesachTabogushchelka") or [{}])[0]
        parts = [f"גוש {gh.get('nesachTabogush')}" if gh.get("nesachTabogush") else None,
                 f"חלקה {gh.get('nesachTabohelka')}" if gh.get("nesachTabohelka") else None,
                 f"תת חלקה {gh.get('nesachTabosubHelka')}" if gh.get("nesachTabosubHelka") else None]
        L.append("- " + ", ".join(x for x in parts if x) if any(parts) else "- גוש/חלקה: —")
        if not any(parts):
            missing.append("גוש/חלקה בנסח")
        mr = val("nesachTaboMr", "שטח החלקה")
        reg = val("nesachTaboRegistered", "שטח תת החלקה")
        L.append(f"- שטח החלקה: {mr} מ\"ר" if mr else "- שטח החלקה: —")
        desc = val("nesachTaboDescription", "תיאור הנכס בנסח")
        L.append(f"- תיאור: {desc or '—'}{', בשטח ' + str(reg) + ' מ\"ר' if reg else ''}")
        owners = ex.get("nesachTaboOwner") or []
        if owners:
            L.append("- בעלות: " + "; ".join(f"{o.get('nesachTaboName', '')}{' - ' + o['nesachTaboPart'] if o.get('nesachTaboPart') else ''}"
                                             for o in owners))
        else:
            missing.append("בעלים וחלקים")
        share = val("nesachTaboShare", "החלק ברכוש המשותף")
        if share and not re.search(r"\d+\s*/\s*\d+|חלקים", str(share)):
            review.append("החלק ברכוש המשותף - התקן דורש שבר (למשל 45/3281)")
        L.append(f"- החלק ברכוש המשותף: {share or '—'}")
        links = ex.get("nesachTaboLinkagesGroup") or []
        if links:
            L.append("- הצמדות: " + ", ".join(f"{x.get('nesachTaboLinkages', '')} {x.get('nesachTaboLinkMR', '')} מ\"ר".strip()
                                              for x in links))
        tak = ex.get("nesachTaboTakanon")
        L.append(f"- תקנון: {tak or '—'}")
        if not tak:
            missing.append("תקנון מצוי/מוסכם")
        elif tak == "מוסכם" and not ex.get("nesachTaboTakanonDetails"):
            review.append("תקנון מוסכם - התקן מבקש את הסעיפים המשפיעים על השווי (למשל זכויות בנייה צמודות)")
        morts = ex.get("nesachTaboMashcanta") or []
        for m in morts:
            L.append(f"- משכנתא{' מיום ' + heb_date(m['nesachTaboMashcantaDate']) if m.get('nesachTaboMashcantaDate') else ''} לטובת "
                     f"{m.get('nesachTaboMashcantaOwner', '')}"
                     + (f" על סך {m['nesachTaboMashcantaSum']:,} ₪" if isinstance(m.get('nesachTaboMashcantaSum'), (int, float)) else ""))
        for n in ex.get("nesachTaboNote") or []:
            L.append(f"- הערה: {n.get('nesachTaboMaut', '')}{' מיום ' + heb_date(n['nesachTaboNoteDate']) if n.get('nesachTaboNoteDate') else ''}")
        L.append("")
        L.append("_בהמשך לפי סדר התקן: אישורי זכויות (רמ\"י / חברה משכנת / אגודה - סוג ותאריך, או שלא הוצג), העברות שלא "
                 "נרשמו, חוזי שכירות, מחזיקים ותובעי זכויות._")
    L += ["", "## מה חסר לפני שזה נכנס לדוח", ""]
    L += [f"- חסר: {m}" for m in missing] or []
    L += [f"- לבדיקה: {r}" for r in review]
    if not missing and not review:
        L.append("- הפרטים שהתקן מבקש קיימים בטופס")
    md = "\n".join(L) + "\n"
    if opt.get("--md"):
        open(opt["--md"], "w", encoding="utf-8").write(md)
    print(md)
    return 3 if (missing or review) else 0


def main():
    args = sys.argv[1:]
    if not args or args[0] not in ("plans", "rights") or len(args) < 2:
        sys.exit(__doc__)
    sys.exit(plans(args[1:]) if args[0] == "plans" else rights(args[1:]))


if __name__ == "__main__":
    main()
