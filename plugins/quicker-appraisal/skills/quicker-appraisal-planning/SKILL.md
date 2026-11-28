---
name: quicker-appraisal-planning
description: Draft the planning chapter (המצב התכנוני, standard 6.1) and the rights chapter (הזכויות בנכס, standard 7.1) of an Israeli appraisal from Quicker's sources and the project's form - plans for the gush/helka with status, status date and the scanned takanon/tasrit links, validity against the national register, decisive-appraiser decisions nearby; the extract opening line, parcel and sub-parcel, owners and shares, the share in the common property as a fraction, linkages, bylaws, mortgages and notes - with the source next to every statement and a list of what is still missing or unverified. Never summarises a plan it has not read and never states a building right it did not read in the takanon. Use whenever an appraiser asks to write or check the planning or rights section, "מה התב"ע", "מצב תכנוני", "זכויות בנכס", "תכין לי את פרק הזכויות", or for היטל השבחה / 197 research. Requires the Quicker connector.
---

# מצב תכנוני וזכויות - עם מקורות

Both chapters are where an appraisal is most often attacked: a plan described from memory, a right
nobody read, an extract that is too old. The skill drafts from the sources and lists what the appraiser
must still read or verify. Talk to the user in Hebrew.

```bash
S="${CLAUDE_SKILL_DIR}/scripts"
```

## Planning (standard 6.1)

1. `get_project` -> gush, helka (and the plan number from the form if the property is by תב"ע).
2. `list_taba_plans({gush, helka})` -> `taba.json` - plans with status, status date and document links.
   For a plan number found in documents: `lookup_gov_taba_status({taba})` -> its validity in the national
   register (`--status`).
3. **Read before you write.** For each plan whose provisions matter (designation, rights, conditions for a
   permit), read the takanon: `fetch_document` on its link (or `deep_research`). Only plans read may be
   summarised - pass their planIds with `--read`.
4. ```bash
   python3 $S/planning_rights.py plans taba.json [--status s.json] --read <planId> ... --md work/planning.md
   ```
   It writes the plans table (status, date, documents, read ✓/✗) and what is still needed: unread plans,
   plans not in force (deposited / decided to deposit / §77-78 - value effect and betterment levy), the
   building file (permits, area table per floor and use), **building deviations - mandatory to state**,
   oral information (content, name, role, date) and bodies that did not answer.
5. Betterment levy / 197 / expropriation: `find_relevant_decisions({projectId, caseType})` -> decisions in
   tiers (same parcel, plan, nearby); `read_decision` before quoting one. Detail level is high there (6.1).

The standard's collection order starts at the local committee's site (דף מידע תכנוני) - Quicker's sources
don't replace it; list what was checked where, with dates.

## Rights (standard 7.1, signed from 1.9.2026)

1. `get_project_additional_details` -> `ad.json` (the extract group as the office filled it - or AI Fill
   from the extract). A fresh extract the user attached: `check_tabu_against_project({projectId, fileId})`
   compares it with the project and flags owners, areas, liens.
2. ```bash
   python3 $S/planning_rights.py rights ad.json --report-date YYYY-MM-DD --md work/rights.md
   ```
   It drafts the chapter in the standard's order (register type + extract date, parcel, sub-parcel,
   owners and shares, common property, linkages, bylaws, mortgages, notes) and lists what is missing or
   unverified: an extract older than 3 months, the common-property share not as a fraction, agreed bylaws
   without the value-relevant clauses, "⚠️ לבדיקה" notes. No extract at all -> registration status is
   still mandatory ("טרם נרשם" + the rights documents).
3. After the register: rights confirmations (רמ"י / חברה משכנת / אגודה - type and date, or "לא הוצג"),
   unregistered transfers, leases, occupants - from the form's groups or the documents.

Deliver both as drafts the appraiser edits. Writing them into the form or the report: only on request.
