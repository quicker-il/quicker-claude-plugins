---
name: quicker-appraisal-qa
description: Quality check of an appraisal project in Quicker before its report is produced or signed (בקרת איכות לפני הפקה) - finds what would go wrong in the report - "⚠️ לבדיקה" notes left in the data that print verbatim, values the form hides but the template still prints, fields the office's template prints that are empty, answers that are not one of the options, gush/helka that differ between the project and the land-registry extract, areas that differ between sources, a visit older than 3 months (standard 1.1), an extract older than 3 months (7.1), a report signed from 1.1.2027 without the standard 9.1 apartment area. Use whenever an appraiser asks to check a project or a report before sending it ("תבדוק את התיק", "מה חסר לפני שאני מפיק", "אפשר לשלוח לבנק?", "בקרה לפני חתימה") or before producing a report for someone. Requires the Quicker connector.
---

# בקרת איכות לפני הפקה

A signed appraisal goes to a bank or a court under the appraiser's name. The check finds what would print
wrong or unfinished - before it is produced. It lists; it never decides a value and never rewrites data on
its own.

Talk to the user in Hebrew. Lead with the blocking findings, keep each line short, say which field to fix.

## Workflow

```bash
S="${CLAUDE_SKILL_DIR}/scripts"
```

1. **Find the project.** `list_projects` (`search` with the address / number / client) or the project the
   user is in. Say which organization the connector acts for (`whoami`) if there is any doubt.
2. **Collect** (save each reply to a file in the work folder):
   - `get_project` -> `project.json`; `get_project_additional_details` -> `ad.json`;
   - `get_project_form_template` -> `form.json` (the project's own form - conditions and options differ
     per office);
   - the template the report will be produced from: `list_report_templates({projectId})` - the office's
     own (`custom: true`) template for the referrer / kind first; ask when it isn't clear - then
     `preflight_report({projectId, templateName})` -> `preflight.json`;
   - if the user attached that template's .docx, keep it: `--template` drops empty fields the template
     prints only inside their own condition.
3. **Run**
   ```bash
   python3 $S/qa_check.py --form form.json --ad ad.json --project project.json \
           --preflight preflight.json [--template tpl.docx] [--report-date YYYY-MM-DD] --md work/qa.md
   ```
   `--report-date` = the day the report will be signed (default today). It decides the 3-month limits and
   whether 9.1 applies (from 1.1.2027).
4. **Report** (Hebrew, from `work/qa.md`): the count per level, then **חוסם** items one per line, then
   **לבדיקה**, then **לידיעה** in a sentence. Add "לא נבדק" lines briefly - a check skipped because the
   form has no such field is not a pass.
5. **Fixing.** The appraiser fixes in Quicker. If they ask you to change a value, change only that field
   (`update_project_additional_details`) after they confirm the exact new value - never "clean" review
   notes or pick a value yourself; a review note marks something nobody verified yet.

## Reading the findings

| finding | why it matters | typical fix |
|---|---|---|
| review note in a value (`⚠️ לבדיקה ...`) | AI Fill or a colleague marked it unverified; it prints verbatim in the signed report | verify, write the real value, delete the note |
| gush / helka / sub-parcel differ (project vs extract) | identification is printed in the title and several chapters | correct from the extract |
| visit more than 3 months before the report | standard 1.1 | a new visit |
| extract older than 3 months (valuation date = report date) | standard 7.1 (2 months under standard 19) | a fresh extract |
| 9.1 area missing (signed from 2027) | standard 9.1 changes the apartment area | measure per 9.1; the form recipe is in quicker-appraisal-form |
| a value the form hides | the answer that opens the field changed; the old value stays and prints if the template doesn't hide it too | delete the value, or check the template |
| fields the template prints, empty | the line prints with a blank ("גוש: .") | fill; a line that is always empty -> ask for a condition in the template (quicker-appraisal-template) |
| answer not among the options | template and form conditions compare exact text - the branch for this report never fires | pick the option |
| borrowers who aren't the owners | normal in a purchase loan; otherwise the relation to the property must be explained | - |

Checks run only on fields the office's form has (names of the system form family: `perutNesachTabo`,
`borrowers`, `visitDate`, `addressDetails`...). What couldn't be checked is listed - say so.

## Privacy

The project is a client's. Show the appraiser their own data as needed to fix it, but don't send it
anywhere else, and keep the files in the work folder.
