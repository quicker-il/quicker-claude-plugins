---
name: quicker-appraisal-visit
description: Property visit for an Israeli appraisal in Quicker (ביקור בנכס) - before it, the office's own visit checklist for this property (the questions its form asks at the property, in order, with the answer options, what is already filled from documents to verify, what to photograph); at it, room measurements into areas (calculate_measurements) and the apartment area per standard 9.1 next to 9.0 from the plan outline and the walls (exterior full thickness, half of a wall shared with another flat, 10 cm of a wall facing a common area; sun balconies and roofs apart); after it, the visit summary into the project (record_visit_summary). Use whenever an appraiser prepares or does a visit ("מה לבדוק בביקור", "רשימת ביקור", "תמדוד לי", "כמה השטח לפי 9.1", "סיכום ביקור") or asks how 9.1 changes an area. Requires the Quicker connector for the checklist and the project; the 9.1 calculator works on numbers alone.
---

# ביקור בנכס ושטח לפי תקן 9.1

Data quality starts at the visit: what isn't asked there is typed from memory later, and from 1.1.2027 the
apartment area follows new rules. Talk to the user in Hebrew - often on a phone at the property: short
lines, one thing at a time.

```bash
S="${CLAUDE_SKILL_DIR}/scripts"
```

## Before the visit - the checklist

1. `get_project_form_template({id})` -> `form.json`, `get_project_additional_details` -> `ad.json`.
2. ```bash
   python3 $S/visit_checklist.py form.json --ad ad.json [--set buildingType=בנייה רוויה] --md work/visit.md
   ```
   It lists the office's visit-tab questions for this property: ☐ to fill, ↻ already filled from documents
   (verify on site; a "⚠️ לבדיקה" note is flagged to clear at the visit), 📷 to photograph, the options of
   each choice. Fields the form hides for this property are left out; ones that depend on an answer not
   known yet say "(רק אם ...)". `--set` known facts (kind of building, bank) to resolve more.
3. Send it as a short list; on a phone, section by section.

## At the visit - areas

- **Rooms** (net, for the description and a control of the registered area): `calculate_measurements
  ({projectId, rooms: [{name, length, width} | {name, area}]})` - Quicker sums the main area, keeps balconies
  / storage / parking apart and compares with the registered area. Saving to the project: only on request.
- **Apartment area 9.1 / 9.0** (references/standard-9.md): from the surveyor's plan or the measured outline -
  ```bash
  python3 $S/area91.py measure.json [--registered 112.66] --md work/area.md
  ```
  `outline_m2` = inside the OUTER face of the perimeter walls; list only walls shared with another flat
  (`shared`) or facing a common area / shaft (`common`), with length and thickness; balconies, roof,
  storeroom, parking, yard, attic as `parts`. It shows both standards side by side with every step - which
  applies depends on the **signing date** (9.1 from 1.1.2027). Say the source next to the figure, and that
  the registered area is only a control (except in a condominium registered from 1.1.2020).
  The 9.0 column treats a wall facing a common area like a shared wall (half) - mention it when it matters.

## After the visit

`record_visit_summary({projectId, summary, nextSteps?, newStatus?})` - the summary becomes the call record
and a project note. Write the summary from what the appraiser said; status changes only when they ask.
Form answers from the visit go into the form by the appraiser, or with `update_project_additional_details`
field by field after they confirm each value.
