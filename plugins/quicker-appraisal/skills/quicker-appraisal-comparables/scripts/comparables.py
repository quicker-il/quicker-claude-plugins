#!/usr/bin/env python3
"""
Comparable-sales table per standard 2.1 from Quicker's find_comparable_deals reply - screened, checked and
laid out the way the standard recommends. It never sets a value: adjustments and the conclusion are the
appraiser's.

Usage:
    python3 comparables.py deals.json --hand second|first [--build-year YYYY] [--valuation-date YYYY-MM-DD]
        [--select 1,4,5] [--adjustments adj.json] [--md table.md] [--json rows.json]

deals.json   find_comparable_deals reply. Pass newBuild to that tool explicitly (false for a second-hand
             property): left out, it is guessed from the form ("מצב פיזי: חדש" was read as first hand on a
             2006 building in a real project, and 7 of 12 comparables came from developers' sales).
--hand       the SUBJECT's hand - the appraiser's fact, not a guess: second = resale, first = a developer's
             sale. Comparables of the other hand are listed apart, not used.
--build-year the subject's build year (from the form / permit): shown, and used to warn when the subject's
             hand and age disagree.
--select     the comparables the appraiser chose (numbers in the candidates table); default: same hand,
             inside the 2-year window, best similarity first, up to 6.
--adjustments the appraiser's adjustments, percent per comparable:
             [{"n": 4, "factors": {"גודל": -2, "קומה": 1.5, "מצב": 3}, "note": "..."}]
             (the index adjustment to the valuation date is already in Quicker's adjusted ₪/m2 - don't add it)

Standard 2.1 (built property, from 1.7.2025): at least 3 comparables, dated within 2 years before or after
the valuation date, total absolute adjustments per comparable <= 35%; the property's own sale is the best
comparable; fewer than 3 -> weaker data (offers adjusted for negotiation, other appraisals) and say so.
Exit code: 0 the table meets those checks, 3 it doesn't (the report must explain, or more data is needed).
"""
import json
import statistics
import sys
from datetime import date


def load(path):
    data = json.load(open(path, encoding="utf-8"))
    if isinstance(data, dict) and isinstance(data.get("content"), list):
        data = json.loads(data["content"][0]["text"])
    return data


def months_apart(a, b):
    return abs((a.year - b.year) * 12 + (a.month - b.month) + (a.day - b.day) / 31.0)


def fmt(n):
    return f"{n:,.0f}" if isinstance(n, (int, float)) else ""


def main():
    args = sys.argv[1:]
    opt = {}
    for k in ("--hand", "--build-year", "--valuation-date", "--select", "--adjustments", "--md", "--json"):
        if k in args:
            i = args.index(k)
            opt[k] = args[i + 1]
            del args[i:i + 2]
    if len(args) != 1 or "--hand" not in opt or opt["--hand"] not in ("first", "second"):
        sys.exit(__doc__)
    rep = load(args[0])
    subj = rep.get("subject") or {}
    vdate = date.fromisoformat(opt.get("--valuation-date") or rep.get("valuationDate"))
    hand_first = opt["--hand"] == "first"
    build_year = int(opt["--build-year"]) if opt.get("--build-year") else None
    adj = {}
    if opt.get("--adjustments"):
        for a in load(opt["--adjustments"]):
            adj[int(a["n"])] = a

    rows = []
    for n, c in enumerate(rep.get("comparables") or [], 1):
        d = date.fromisoformat(c["date"])
        first = bool((c.get("deal") or {}).get("firstHand")) or "יד ראשונה מקבלן" in (c.get("tags") or [])
        rows.append({"n": n, "date": d, "title": c.get("title"), "detail": c.get("detail"), "amount": c.get("amount"),
                     "area": c.get("areaM2"), "ppm": c.get("pricePerM2"), "adj_ppm": c.get("adjustedPricePerM2"),
                     "index": c.get("indexFactor"), "first": first, "ring": c.get("ring"),
                     "source": c.get("source") or "", "build": (c.get("deal") or {}).get("buildYear"),
                     "months": months_apart(d, vdate), "similarity": c.get("similarity"),
                     "differences": c.get("differences") or []})

    def eligible(r):
        return r["first"] == hand_first and r["months"] <= 24

    if opt.get("--select"):
        chosen = [r for r in rows if r["n"] in {int(x) for x in opt["--select"].split(",") if x.strip()}]
    else:
        chosen = sorted([r for r in rows if eligible(r)], key=lambda r: (-(r["similarity"] or 0), r["months"]))[:6]
    issues, notes = [], []
    if subj.get("newBuild") is not None and bool(subj.get("newBuild")) != hand_first:
        issues.append(f"החיפוש רץ כ{'יד ראשונה' if subj.get('newBuild') else 'יד שנייה'}, והנכס "
                      f"{'יד ראשונה' if hand_first else 'יד שנייה'} - להריץ שוב את find_comparable_deals עם newBuild="
                      f"{'true' if hand_first else 'false'} (הדירוג והתוצאות משתנים)")
    if build_year and not hand_first and vdate.year - build_year <= 1:
        notes.append(f"שנת בנייה {build_year} ונכס יד שנייה - לוודא")
    if len(chosen) < 3:
        issues.append(f"רק {len(chosen)} עסקאות השוואה מתאימות (תקן 2.1: לפחות 3) - להרחיב אזור/תקופה, או לנמק "
                      "ולהשתמש בנתונים חלשים יותר (הצעות מחיר בהתאמה למשא ומתן, שומות אחרות) ולציין זאת")
    for r in chosen:
        if r["months"] > 24:
            issues.append(f"עסקה {r['n']} ({r['date']:%m/%Y}) רחוקה יותר משנתיים מהמועד הקובע (תקן 2.1)")
        if r["first"] != hand_first:
            issues.append(f"עסקה {r['n']} {'יד ראשונה מקבלן' if r['first'] else 'יד שנייה'} - שונה מהנכס; נדרשת "
                          "התאמה מנומקת או החלפה")
        a = adj.get(r["n"])
        if a:
            factors = a.get("factors") or {}
            r["adj_sum"] = sum(abs(float(v)) for v in factors.values())
            mult = 1.0
            for v in factors.values():
                mult *= 1 + float(v) / 100.0
            r["final_ppm"] = (r["adj_ppm"] or 0) * mult
            r["factors"] = factors
            if r["adj_sum"] > 35:
                issues.append(f"עסקה {r['n']}: סך ההתאמות {r['adj_sum']:.1f}% (תקן 2.1: עד 35%) - העסקה רחוקה מדי "
                              "מהנכס")
    if any(r["ring"] == 1 for r in chosen):
        notes.append("יש עסקאות באותה חלקה (טבעת 1) - לבדוק אם אחת מהן היא מכירה של הנכס עצמו (ההשוואה הטובה ביותר)")
    other_hand = [r for r in rows if r["first"] != hand_first]

    vals = [r.get("final_ppm") or r["adj_ppm"] for r in chosen if (r.get("final_ppm") or r["adj_ppm"])]
    L = ["# עסקאות השוואה - תקן 2.1", "",
         f"מועד קובע: {vdate:%d/%m/%Y} | הנכס: {'יד ראשונה' if hand_first else 'יד שנייה'}"
         + (f", נבנה {build_year}" if build_year else "")
         + (f", {subj.get('areaM2')} מ\"ר" if subj.get("areaM2") else "")
         + (f", {subj.get('rooms')} חד'" if subj.get("rooms") else "")
         + (f", קומה {subj.get('floor')}" if subj.get("floor") is not None else ""), "",
         f"מדד: {(rep.get('index') or {}).get('name', '')} - {(rep.get('index') or {}).get('note', '')}", ""]
    L += ["## הטבלה", "",
          "| # | תאריך | כתובת ופרטים | מחיר (₪) | מקור | ₪/מ\"ר | ₪/מ\"ר למועד הקובע (מדד) | התאמות השמאי | ₪/מ\"ר מתואם |",
          "|---|---|---|---|---|---|---|---|---|"]
    for r in chosen:
        f = ", ".join(f"{k} {float(v):+g}%" for k, v in (r.get("factors") or {}).items())
        L.append(f"| {r['n']} | {r['date']:%m/%Y} | {r['title']} - {r['detail']} | {fmt(r['amount'])} | {r['source']} | "
                 f"{fmt(r['ppm'])} | {fmt(r['adj_ppm'])} | {f or '—'} | {fmt(r.get('final_ppm')) or '—'} |")
    L.append("")
    if vals:
        L += [f"**תצפית (לא שווי):** {len(vals)} עסקאות, ₪/מ\"ר {fmt(min(vals))} - {fmt(max(vals))}, חציון "
              f"{fmt(statistics.median(vals))}" + ("" if adj else " - לפני התאמות השמאי"), ""]
    L += ["## בדיקת תקן 2.1", ""]
    L += [f"- ✗ {x}" for x in issues] or ["- ✓ לפחות 3 עסקאות, בתוך שנתיים, אותה יד"
                                          + (", סך התאמות עד 35%" if adj else "")]
    L += [f"- {x}" for x in notes]
    if not adj:
        L.append("- מקדמי ההתאמה (גודל, קומה, מצב, יד, מיקום) - שיקול דעת השמאי; אחרי שנקבעו: `--adjustments`")
    if other_hand:
        L += ["", f"## לא בטבלה - {'יד שנייה' if hand_first else 'יד ראשונה מקבלן'} ({len(other_hand)})", "",
              "פער מובנה מול הנכס; להשתמש רק בהתאמה מנומקת:", ""]
        L += [f"- {r['n']}. {r['date']:%m/%Y} {r['title']} - {fmt(r['adj_ppm'])} ₪/מ\"ר" for r in other_hand]
    candidates = [r for r in rows if r not in chosen and r not in other_hand]
    if candidates:
        L += ["", "## מועמדות נוספות", ""]
        L += [f"- {r['n']}. {r['date']:%m/%Y} {r['title']} - {fmt(r['adj_ppm'])} ₪/מ\"ר ({' · '.join(r['differences'])})"
              for r in candidates]
    md = "\n".join(L) + "\n"
    if opt.get("--md"):
        open(opt["--md"], "w", encoding="utf-8").write(md)
    if opt.get("--json"):
        json.dump([{k: (v.isoformat() if isinstance(v, date) else v) for k, v in r.items()} for r in chosen],
                  open(opt["--json"], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(md)
    sys.exit(3 if issues else 0)


if __name__ == "__main__":
    main()
