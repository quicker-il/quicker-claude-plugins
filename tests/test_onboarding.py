#!/usr/bin/env python3
"""quicker-appraisal-onboarding: readiness.py over the fixture template - ready against its own form,
STOP against a form it doesn't belong to. Needs node + npm (the renders), like smoke_test.sh.
Usage: python3 tests/test_onboarding.py <work dir> <template.docx>"""
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
R = os.path.join(ROOT, "plugins/quicker-appraisal/skills/quicker-appraisal-onboarding/scripts/readiness.py")
OWN = os.path.join(ROOT, "tests/fixtures/form.json")
OTHER = os.path.join(ROOT, "tests/fixtures/org-form.json")
ENV = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}


def run(*args):
    p = subprocess.run([sys.executable, R, *args], capture_output=True, text=True, encoding="utf-8", env=ENV,
                       timeout=900)
    return p.returncode, p.stdout


def main():
    w, tpl = sys.argv[1], sys.argv[2]
    fails = []
    code, out = run("--forms", OWN, OTHER, "--templates", tpl, "--work", os.path.join(w, "a"))
    if code != 0 or "**מוכן**" not in out:
        fails.append(f"the fixture template should be ready against its own form:\n{out}")
    code, out = run("--forms", OTHER, "--templates", tpl, "--work", os.path.join(w, "b"))
    if code != 2 or "לא נמצא טופס" not in out:
        fails.append(f"a template checked only against a foreign form must STOP:\n{out}")
    for f in fails:
        print("FAIL:", f)
    print("onboarding skill:", "FAILED" if fails else "ok")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
