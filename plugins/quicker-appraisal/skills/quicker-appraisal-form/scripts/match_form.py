#!/usr/bin/env python3
"""
Which form does this Word template belong to? Run it BEFORE checking, fixing or "completing" an existing
template - every office builds its own form, so a template only makes sense against the form it was
made from. A template checked against another form looks broken (dozens of "missing" fields, wrong
conditions) when nothing is wrong with it.

Usage:
    python3 match_form.py tpl.docx [tpl2.docx ...] --forms formA.json formB.json ...

formX.json - get_form_template replies of the candidates: the organization's own forms
             (list_custom_form_templates) and the system form they were copied from. Which organization
             the connector acts for: whoami - say it to the user.

Prints, per form, how many of the fields the template uses exist there (top level and inside groups),
and the verdict:
    MATCH   one form holds >= 95% - use it (the few missing fields are real gaps of that form)
    LIKELY  the best form holds 85-95% - use it, list the missing fields, and mention the doubt
    STOP    no form holds 85% - the template belongs to another organization or to a form you weren't
            given. Ask the user; don't fix tags, wrap conditions or add fields against any of these forms.
Exit code: 0 MATCH/LIKELY, 2 STOP.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(__file__))
from formlib import load_form  # noqa: E402
from form_index import build  # noqa: E402
from template_fields import Scanner  # noqa: E402


def coverage(form_path, templates):
    form = load_form(form_path)
    idx = build(form)
    sc = Scanner(idx)
    for t in templates:
        sc.prev_top, sc.prev_child = None, {}
        sc.scan(t)
    missing = sc.resolve()
    n_missing = sum(1 + len(m.get("fields", [])) for m in missing)
    used = set()
    for (scope, name), _ in sc.uses.items():
        used.add((str(scope), name))
    # every field the template touches: existing ones are recorded as prints/compares/existing uses
    existing = {p for _, p in sc.prints} | {p for _, p, _ in sc.compares}
    total = len(existing) + n_missing
    return form, total, n_missing, missing


def main():
    args = sys.argv[1:]
    if "--forms" not in args:
        sys.exit(__doc__)
    i = args.index("--forms")
    templates, forms = args[:i], args[i + 1:]
    if not templates or not forms:
        sys.exit(__doc__)
    rows = []
    for fp in forms:
        form, total, n_missing, missing = coverage(fp, templates)
        share = 1 - n_missing / max(1, total)
        rows.append((share, form, total, n_missing, missing))
    rows.sort(key=lambda r: -r[0])
    print(f"{'form':40} {'version':>7} {'fields':>6} {'missing':>7} {'covered':>8}")
    for share, form, total, n_missing, _ in rows:
        title = (form.get("title") or "?")[:38] + (" (system)" if form.get("isSystem") else "")
        print(f"{title:40} {str(form.get('version')):>7} {total:>6} {n_missing:>7} {share:>8.0%}")
    best = rows[0]
    share, form = best[0], best[1]
    if share >= 0.95:
        verdict, code = "MATCH", 0
    elif share >= 0.85:
        verdict, code = "LIKELY", 0
    else:
        verdict, code = "STOP", 2
    print(f"\n{verdict}: {form.get('title')} ({form.get('id')}) covers {share:.0%} of the template's fields")
    if verdict == "STOP":
        print("The template was not made from any of these forms (another organization, or a form you weren't "
              "given). Tell the user which organization (whoami) and forms you checked and ask. Fix nothing "
              "against these forms.")
    elif best[3]:
        names = [(m["scope"] + "." if m.get("scope") else "") + m["name"] for m in best[4]]
        print(f"missing in that form ({best[3]}): {', '.join(names[:20])}{' ...' if len(names) > 20 else ''}")
    sys.exit(code)


if __name__ == "__main__":
    main()
