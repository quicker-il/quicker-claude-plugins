#!/usr/bin/env python3
"""
Is a new office ready to produce reports? One gate over all its Word templates: for each template - which
of the office's forms it belongs to, lint against that form, test renders on both engines, and (with
real projects) a render of each project's data. Runs the other skills' scripts; nothing is changed.

Usage:
    python3 readiness.py --forms formA.json [formB.json ...] --templates t1.docx [t2.docx ...] --work work/ \
        [--case ad1.json pr1.json ...] [--md readiness.md]

--forms     get_form_template replies: the office's forms (list_custom_form_templates) + the system form
--case      real projects of the office (get_project_additional_details + get_project), used for every
            template whose form they belong to - pick a few per form / bank / kind
Verdict per template:
  מוכן          its form matches (MATCH), lint has no errors, every sample dataset renders on v3 and v8,
                every real project renders
  דורש תיקון    otherwise - the reasons, the skill that fixes each
Exit code: 0 all ready, 1 some not, 2 a template whose form was not found (STOP - ask which form).
"""
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILLS = os.path.normpath(os.path.join(HERE, "..", ".."))
T = os.path.join(SKILLS, "quicker-appraisal-template", "scripts")
F = os.path.join(SKILLS, "quicker-appraisal-form", "scripts")
ENV = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}


def py(*args, timeout=900):
    return subprocess.run([sys.executable, *args], capture_output=True, text=True, encoding="utf-8",
                          errors="replace", env=ENV, timeout=timeout)


def form_title(path):
    sys.path.insert(0, F)
    from formlib import load_form  # noqa: E402
    f = load_form(path)
    return f.get("title") or os.path.basename(path), f.get("id")


def main():
    args = sys.argv[1:]
    opt, cases = {"--forms": [], "--templates": []}, []
    while "--case" in args:
        i = args.index("--case")
        cases.append((args[i + 1], args[i + 2]))
        del args[i:i + 3]
    for k in ("--work", "--md"):
        if k in args:
            i = args.index(k)
            opt[k] = args[i + 1]
            del args[i:i + 2]
    cur = None
    for a in args:
        if a in ("--forms", "--templates"):
            cur = a
        elif cur:
            opt[cur].append(a)
    if not opt["--forms"] or not opt["--templates"] or "--work" not in opt:
        sys.exit(__doc__)
    for d in (T, F):
        if not os.path.isdir(d):
            sys.exit(f"missing skill folder {d} - the onboarding gate needs the template and form skills installed")
    work = opt["--work"]
    os.makedirs(work, exist_ok=True)
    titles = {p: form_title(p) for p in opt["--forms"]}
    rows, worst = [], 0
    for n, tpl in enumerate(opt["--templates"], 1):
        name = os.path.basename(tpl)
        tw = os.path.join(work, f"t{n}")
        os.makedirs(tw, exist_ok=True)
        reasons, notes = [], []
        # 1. which form
        m = py(os.path.join(F, "match_form.py"), tpl, "--forms", *opt["--forms"])
        verdict_line = next((l for l in m.stdout.splitlines() if l.startswith(("MATCH", "LIKELY", "STOP"))), "")
        if m.returncode == 2 or not verdict_line:
            rows.append((name, "—", "לא נמצא טופס", ["STOP: התבנית לא שייכת לאף אחד מהטפסים שנבדקו - לשאול לאיזה טופס"]))
            worst = 2
            continue
        form_path = next((p for p, (t, fid) in titles.items() if fid and fid in verdict_line), None) or opt["--forms"][0]
        cover = verdict_line.split("covers")[-1].split("of")[0].strip() if "covers" in verdict_line else ""
        if verdict_line.startswith("LIKELY"):
            reasons.append(f"התאמה חלקית לטופס ({cover}) - שדות חסרים בטופס: quicker-appraisal-form, template_fields.py")
        # 2. catalog + lint + renders
        cat_dir = os.path.join(tw, "cat")
        b = py(os.path.join(T, "build_catalog.py"), form_path, cat_dir)
        if b.returncode:
            reasons.append(f"build_catalog נכשל: {b.stderr[-200:]}")
            rows.append((name, titles[form_path][0], "דורש תיקון", reasons))
            worst = max(worst, 1)
            continue
        cat = os.path.join(cat_dir, "catalog.json")
        lj = os.path.join(tw, "lint.json")
        py(os.path.join(T, "lint_template.py"), tpl, cat, "--quiet", "--json", lj)
        issues = json.load(open(lj, encoding="utf-8"))["issues"] if os.path.exists(lj) else []
        errs = {}
        for i in issues:
            if i["level"] == "error":
                errs[i["code"]] = errs.get(i["code"], 0) + 1
        if errs:
            reasons.append("שגיאות lint: " + ", ".join(f"{k}×{v}" for k, v in errs.items())
                           + " - quicker-appraisal-template (lint --fix-ops, check/fix)")
        warn = sum(1 for i in issues if i["level"] == "warning" and i["code"] in ("ungated-detail", "unchecked-as-negative"))
        if warn:
            reasons.append(f"{warn} פרטים שמודפסים בלי תנאי הטופס / 'לא נבדק' שמודפס כ'לא' - lint --fix-ops")
        lines = sum(1 for i in issues if i["code"] == "tag-only-line")
        if lines > 8:
            reasons.append(f"{lines} תגיות בשורה משלהן - שורות ריקות בדוח: apply_plan reanchor")
        elif lines:
            notes.append(f"{lines} תגיות בשורה משלהן (שורות רווח של התבנית או מקומות בלי מיקום נקי)")
        v = py(os.path.join(T, "validate.py"), tpl, cat, os.path.join(tw, "val"))
        failed = [l for l in v.stdout.splitlines() if l.startswith("render") and "ok" not in l.split(":")[-1]]
        if v.returncode == 4:
            reasons.append("בדיקת ההפקה לא רצה (node/npm) - לנסות בפרויקט אמיתי ב-Quicker")
        elif failed:
            reasons.append("הפקה נכשלה: " + "; ".join(f[:80] for f in failed[:3]))
        # 3. real projects of this form
        if cases:
            mine = []
            fid = titles[form_path][1]
            for ad, pr in cases:
                mine += ["--case", ad, pr]
            r = py(os.path.join(T, "real_check.py"), tpl, cat, os.path.join(tw, "real"), *mine,
                   "--md", os.path.join(tw, "real.md"))
            bad = [l for l in r.stdout.splitlines() if "לא הופק" in l or "שארית" in l]
            if r.returncode or bad:
                reasons.append(f"פרויקטים אמיתיים: {len(bad)} כשלים - " + "; ".join(b_[:90] for b_ in bad[:2]))
            pr_notes = sum(1 for l in r.stdout.splitlines() if "הערות 'לבדיקה'" in l)
            if pr_notes:
                notes.append(f"ב-{pr_notes} פרויקטים יש הערות 'לבדיקה' שיודפסו - בקרה לפני הפקה (quicker-appraisal-qa)")
        verdict = "מוכן" if not reasons else "דורש תיקון"
        if verdict != "מוכן":
            worst = max(worst, 1)
        rows.append((name, f"{titles[form_path][0]} ({cover})", verdict, reasons + [f"(לידיעה) {x}" for x in notes]))

    L = ["# מוכנות משרד להפקת דוחות", "", "| תבנית | טופס | מצב |", "|---|---|---|"]
    L += [f"| {a} | {b} | **{c}** |" for a, b, c, _ in rows]
    for a, _, c, reasons in rows:
        if reasons:
            L += ["", f"## {a}", ""] + [f"- {x}" for x in reasons]
    md = "\n".join(L) + "\n"
    if opt.get("--md"):
        open(opt["--md"], "w", encoding="utf-8").write(md)
    print(md)
    sys.exit(worst)


if __name__ == "__main__":
    main()
