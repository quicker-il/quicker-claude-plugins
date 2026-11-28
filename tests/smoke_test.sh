#!/usr/bin/env bash
# End-to-end smoke test of the skills' scripts on fictional forms and a template:
# build_catalog -> apply_plan regression -> validate.py (lint, 5 datasets x v3/v8, engine diff).
# Usage: bash tests/smoke_test.sh            (from the repo root; needs python3 + python-docx + Pillow, node + npm)
set -euo pipefail
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
S="$ROOT/plugins/quicker-appraisal/skills/quicker-appraisal-template/scripts"
W="$(mktemp -d)"
trap 'rm -rf "$W"' EXIT

python3 "$S/build_catalog.py" "$ROOT/tests/fixtures/form.json" "$W/cat" >/dev/null
python3 "$ROOT/tests/make_fixture_docx.py" "$W/template.docx"
python3 "$ROOT/tests/test_apply.py" "$W/cat/catalog.json"
# sub-items numbered by their own list (10.4 -> 12): numlib, lint detached-sublist, relink_sublist
python3 "$ROOT/tests/test_numbering.py" "$W/cat/catalog.json"
# empty lines a template prints: blank-run, value-only-line, empty-wrapper, tidy_blanks, real_check defaults
python3 "$ROOT/tests/test_blank_lines.py" "$W/cat/catalog.json" "$W/blank"
# form logic <-> template logic: lint checks, --fix-ops, template_fields.py
python3 "$ROOT/tests/test_form_logic.py" "$W/logic"
# quicker-appraisal-qa: blocking findings, hidden values, empty printed fields, 9.1, clean project
python3 "$ROOT/tests/test_qa.py" "$W/qa"
# quicker-appraisal-comparables / -visit / -planning: standard 2.1 table, 9.1 area, 6.1 / 7.1 drafts
python3 "$ROOT/tests/test_comparables.py" "$W/comp"
python3 "$ROOT/tests/test_visit.py" "$W/visit"
python3 "$ROOT/tests/test_planning.py" "$W/plan"
# lint + sample data + renders on v3 and v8 + v3/v8 diff, in one step (exit 0 = clean)
python3 "$S/validate.py" "$W/template.docx" "$W/cat/catalog.json" "$W/val"

# quicker-appraisal-form: index, local op checks (statuses verified against the Quicker engine),
# checklists, report inventory and the standards gap check
python3 "$ROOT/tests/test_form_skill.py" "$W/form" "$W/template.docx"

# quicker-appraisal-onboarding: the readiness gate over the fixture template (own form -> ready, foreign -> STOP)
python3 "$ROOT/tests/test_onboarding.py" "$W/onb" "$W/template.docx"
