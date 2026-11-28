---
name: quicker-appraisal-onboarding
description: Bring a new appraisal office onto Quicker end to end, or check that an office is ready to produce reports (קליטת משרד, מוכנות להפקה) - its own form built from its own report formats, a Word template per report kind / bank mapped to that form, and a readiness gate over all its templates (which form each belongs to, lint, test renders on both engines, renders of the office's real projects) that says per template "מוכן" or what to fix and with which skill. Use whenever someone onboards an office, migrates an office's report formats, asks "האם המשרד מוכן", "תבדוק את כל התבניות של המשרד", or after changes to an office's form. Orchestrates quicker-appraisal-form, quicker-appraisal-template and quicker-appraisal-qa. Requires the Quicker connector on the office's organization.
---

# קליטת משרד חדש - מקצה לקצה

An office is ready when every report it will produce comes out right from its own form. Each step uses the
skill made for it; this one keeps the order, and ends with a gate. Talk to the user in Hebrew.

```bash
S="${CLAUDE_SKILL_DIR}/scripts"
```

## 0. Whose office

`whoami` - say the organization's name before anything else. Every office's form is its own; nothing is
copied from another office (quicker-appraisal-form, principle 9).

## 1. The form (quicker-appraisal-form)

Collect one report of each kind the office writes (per bank, short / extended, house / flat...).
`list_custom_form_templates`: an office form exists -> extend it from the reports; none -> create one from
the system form (that skill's "Creating a form") and build it from the reports. Every change is a plan the
office approves.

## 2. The templates (quicker-appraisal-template)

One template per report format, mapped to the office's form - variables from `get_word_template_variables`
of THAT form. Existing templates the office already has: the check/fix flow (find their form with
`match_form.py` first).

## 3. The gate

Save the office's forms (`get_form_template` of each office form + the system form), the templates, and 3-6
real projects per form (`get_project_additional_details` + `get_project`, completed first) - then
```bash
python3 $S/readiness.py --forms office_form.json system_form.json --templates t1.docx t2.docx ... \
        --work work/ready [--case ad1.json pr1.json ...] --md work/readiness.md
```
Per template: its form (MATCH / LIKELY / STOP), lint errors, renders on v3 and v8, the real projects -
verdict **מוכן** / **דורש תיקון** with the reasons and the skill that fixes each. Exit 2 = a template that
belongs to none of the forms given (ask which). Notes marked "(לידיעה)" don't block: spacer lines that
carry tags, review notes in project data (those are for quicker-appraisal-qa before each report).

Measured on a real office: its original bank template - 14 lint errors, failed on v3, one real project not
produced; after the template fixes - "מוכן" for both its templates.

## 4. Handover

Tell the office, in Hebrew: which form each kind of project opens (appraisal types / default), which
template to produce for each bank, and that each report gets the pre-production check
(quicker-appraisal-qa). Real project data and renders stay in the work folder.
