#!/usr/bin/env python3
"""
Apartment area per standard 9.1 (reports signed from 1.1.2027) next to the 9.0 area, from what is
measured at the visit or read off a surveyor's plan. Shows every step, so the appraiser can check it and
the report can state the method.

Usage:
    python3 area91.py measure.json [--registered 112.66] [--md out.md] [--json out.json]

measure.json:
{
  "outline_m2": 118.4,            area inside the OUTER face of the flat's perimeter walls (exterior walls at
                                  full thickness - e.g. a polygon on the surveyor's plan)
  "walls": [                      perimeter walls that are NOT exterior walls (only these change the area)
    {"kind": "shared", "length": 8.2, "thickness": 0.20},   wall shared with another flat
    {"kind": "common", "length": 6.0, "thickness": 0.25}    wall facing a common area / stairwell / shaft
  ],
  "parts": [                      areas OUTSIDE that outline
    {"name": "מרפסת שמש", "kind": "balcony_open", "area": 12.0},
    {"name": "מרפסת מקורה", "kind": "balcony_covered", "area": 9.5},
    {"name": "מחסן צמוד", "kind": "storage_attached", "area": 4.7},   attached, entered from the flat only
    {"name": "מחסן", "kind": "storage", "area": 5.0},
    {"name": "חניה", "kind": "parking", "area": 12.5},
    {"name": "גג", "kind": "roof", "area": 30}, {"name": "חצר", "kind": "yard", "area": 40},
    {"name": "עליית גג", "kind": "attic", "area": 20, "area_over_180": 11, "fixed_stairs": true}
  ],
  "levels": [ {"name": "קומה א", "outline_m2": ..., "walls": [...]}, ... ]   multi-level flat (instead of
                                  outline_m2/walls at the top): 9.1 asks for the area per level
}

Rules (references/standard-9.md, from the form skill's standards.md §5):
  9.1  outer line of exterior walls at full thickness; the CENTRE of a wall shared with another flat; a wall
       facing a common area or a shaft counts only 10 cm into the wall from the flat's face. Enclosed,
       continuous, direct permanent access from the flat. Sun balconies and roofs (covered or not) are NOT
       flat area - reported apart (covered / uncovered). Attic: only with fixed built stairs, the part at
       least 1.80 m high. Storeroom: inside only if attached and entered from the flat only.
  9.0  (signed until 31.12.2026) interior + exterior walls + half of shared walls; includes covered balconies,
       ממ"ד, storerooms and covered service areas when attached and entered from the flat only. Open
       balconies, yards, roof, storeroom, parking apart.
The 9.0 figure here treats a wall facing a common area like a shared wall (half) - the standard says "half
of shared walls" without singling it out; say so if the difference matters.
"""
import json
import sys

INCLUDED_91 = {"storage_attached"}
INCLUDED_90 = {"storage_attached", "balcony_covered"}
APART = {"balcony_open": "מרפסת לא מקורה", "balcony_covered": "מרפסת מקורה", "roof": "גג", "yard": "חצר",
         "storage": "מחסן", "parking": "חניה", "attic": "עליית גג", "storage_attached": "מחסן צמוד"}


def walls_deduction(walls, standard):
    out = []
    for w in walls or []:
        L, t = float(w["length"]), float(w["thickness"])
        if w["kind"] == "shared":
            d, why = L * t / 2, f"קיר משותף לדירה אחרת {L:g} מ' × {t:g}/2"
        elif w["kind"] == "common":
            if standard == "9.1":
                d, why = L * max(0.0, t - 0.10), f"קיר מול שטח משותף {L:g} מ' × ({t:g} - 0.10)"
            else:
                d, why = L * t / 2, f"קיר מול שטח משותף {L:g} מ' × {t:g}/2"
        elif w["kind"] == "exterior":
            d, why = 0.0, f"קיר חוץ {L:g} מ' - בעובי מלא, אין הפחתה"
        else:
            raise SystemExit(f"unknown wall kind {w['kind']!r} (shared / common / exterior)")
        out.append((d, why))
    return out


def level_area(outline, walls, standard):
    ded = walls_deduction(walls, standard)
    return outline - sum(d for d, _ in ded), ded


def compute(m):
    levels = m.get("levels") or [{"name": "", "outline_m2": m["outline_m2"], "walls": m.get("walls")}]
    res = {"9.1": {"levels": [], "parts_in": [], "apart": []}, "9.0": {"levels": [], "parts_in": [], "apart": []}}
    for std in ("9.1", "9.0"):
        for lv in levels:
            a, ded = level_area(float(lv["outline_m2"]), lv.get("walls"), std)
            res[std]["levels"].append({"name": lv.get("name", ""), "outline": float(lv["outline_m2"]), "area": a,
                                       "steps": [w for _, w in ded], "deducted": sum(d for d, _ in ded)})
        for p in m.get("parts") or []:
            kind, area = p["kind"], float(p.get("area") or 0)
            if kind not in APART:
                raise SystemExit(f"unknown part kind {kind!r}: {', '.join(APART)}")
            name = p.get("name") or APART[kind]
            if kind == "attic":
                inc = std == "9.1" and p.get("fixed_stairs") and float(p.get("area_over_180") or 0) > 0
                if inc:
                    res[std]["parts_in"].append((name + " (גובה 1.80 מ' ומעלה)", float(p["area_over_180"])))
                    rest = area - float(p["area_over_180"])
                    if rest > 0:
                        res[std]["apart"].append((name + " (נמוך מ-1.80 מ')", rest))
                else:
                    res[std]["apart"].append((name + ("" if p.get("fixed_stairs") else " (בלי מדרגות קבועות)"), area))
                continue
            included = INCLUDED_91 if std == "9.1" else INCLUDED_90
            (res[std]["parts_in"] if kind in included else res[std]["apart"]).append((name, area))
        res[std]["flat"] = sum(lv["area"] for lv in res[std]["levels"]) + sum(a for _, a in res[std]["parts_in"])
    return res


def to_md(res, registered=None):
    L = ["# שטח הדירה - תקן 9.1 מול 9.0", "",
         "| | תקן 9.1 (נחתם מ-1.1.2027) | תקן 9.0 (נחתם עד 31.12.2026) |", "|---|---|---|"]
    r1, r0 = res["9.1"], res["9.0"]
    for i, lv in enumerate(r1["levels"]):
        nm = lv["name"] or "קווי מתאר חיצוניים"
        L.append(f"| {nm} | {lv['outline']:.2f} | {r0['levels'][i]['outline']:.2f} |")
        L.append(f"| הפחתת קירות | −{lv['deducted']:.2f} | −{r0['levels'][i]['deducted']:.2f} |")
    names = sorted({n for n, _ in r1["parts_in"]} | {n for n, _ in r0["parts_in"]})
    for n in names:
        a1 = next((a for x, a in r1["parts_in"] if x == n), None)
        a0 = next((a for x, a in r0["parts_in"] if x == n), None)
        L.append(f"| + {n} | {('%.2f' % a1) if a1 is not None else '—'} | {('%.2f' % a0) if a0 is not None else '—'} |")
    L.append(f"| **שטח הדירה** | **{r1['flat']:.2f} מ\"ר** | **{r0['flat']:.2f} מ\"ר** |")
    L += ["", "**בנפרד משטח הדירה (תקן 9.1):** " + (", ".join(f"{n} {a:.2f} מ\"ר" for n, a in r1["apart"]) or "אין"), ""]
    L += ["## חישוב הקירות (9.1)", ""]
    for lv in r1["levels"]:
        L += [f"- {s}" for s in lv["steps"]] or ["- אין קירות משותפים - שטח קווי המתאר"]
    if registered:
        d = r1["flat"] - registered
        L += ["", f"שטח רשום {registered:g} מ\"ר - הפרש {d:+.2f} מ\"ר ({d / registered:+.1%}). שטח רשום הוא נתון בקרה "
              "בלבד (אלא בבית משותף שנרשם מ-1.1.2020); הפרש מהותי - לבדוק תוספת, מרפסת שנסגרה או טעות מדידה."]
    L += ["", "מקור: לציין ליד כל נתון שטח (מפת מודד / מפרט לפי חוק המכר / מדידה). מדידה גרפית: מפת מודד > תשריט בית "
              "משותף > תכנית היתר, ולאמת לפחות 3 מידות ארוכות."]
    return "\n".join(L) + "\n"


def main():
    args = sys.argv[1:]
    opt = {}
    for k in ("--registered", "--md", "--json"):
        if k in args:
            i = args.index(k)
            opt[k] = args[i + 1]
            del args[i:i + 2]
    if len(args) != 1:
        sys.exit(__doc__)
    res = compute(json.load(open(args[0], encoding="utf-8")))
    md = to_md(res, float(opt["--registered"]) if opt.get("--registered") else None)
    if opt.get("--md"):
        open(opt["--md"], "w", encoding="utf-8").write(md)
    if opt.get("--json"):
        json.dump(res, open(opt["--json"], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(md)


if __name__ == "__main__":
    main()
