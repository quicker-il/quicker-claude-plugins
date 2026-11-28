---
name: quicker-appraisal-comparables
description: Comparable sales for an Israeli appraisal per standard 2.1 (עסקאות השוואה, גישת ההשוואה) from Quicker's Tax Authority deals - screens the deals the way an appraiser must (same hand: a resale is never compared with developers' first-hand sales without a reasoned adjustment; within 2 years of the valuation date; whole-unit market sales), lays out the table the standard recommends (date, details, price, source, ₪/m², index to the valuation date, the appraiser's adjustments, adjusted ₪/m²), and checks at least 3 comparables and total absolute adjustments <= 35% per comparable. Never sets a value or an adjustment - those are the appraiser's. Use whenever an appraiser asks for comparables, עסקאות השוואה, a market table, "כמה שווה למ"ר באזור", or to check a comparables table against standard 2.1. Requires the Quicker connector.
---

# עסקאות השוואה לפי תקן 2.1

The table is the appraiser's evidence. The skill finds, screens and lays it out, checks it against the
standard, and shows the market as an observation. The choice of comparables, the adjustment factors and
the value are the appraiser's - say so whenever a number could be read as a conclusion.

Talk to the user in Hebrew.

## Workflow

```bash
S="${CLAUDE_SKILL_DIR}/scripts"
```

1. **The subject - from the project, confirmed.** `get_project` + `get_project_additional_details`:
   gush/helka, registered area, rooms, floor, **build year** (form `buildingYear`, or the permit's year -
   `licensingNotes` / the permit), valuation date (`determinesDate`). **The hand** (resale / developer's
   sale) is a fact: a building more than a couple of years old is second hand whatever the form's
   "מצב פיזי: חדש" says. When unsure, ask.
2. **Search with the facts passed explicitly** - otherwise the tool guesses them:
   `find_comparable_deals({gush, helka, projectId, areaM2, rooms, floor, buildYear, newBuild,
   valuationDate, includeAdjacent: true, limit: 12})` -> `deals.json`.
   Measured on a real bank project: left to guess, the tool read "מצב פיזי: חדש" on a 2006 building as a
   developer's sale; 7 of 12 comparables were first-hand at 30-34 thousand ₪/m² against 25-28 thousand for
   resales - the summary median was 8% too high. With `newBuild: false` all 10 were resales.
   Too few deals: `periodYears`, `radiusMetres` or more `gushim`; `analyze_real_estate_deals` for the data
   quality of an area (partial sales, repeats, non-market deals).
3. **Build the table**
   ```bash
   python3 $S/comparables.py deals.json --hand second --build-year 2006 --md work/comparables.md
   ```
   Show the table and the 2.1 check. The appraiser picks (`--select 1,2,4`) and sets the adjustments -
   then run again with `--adjustments adj.json` (`[{"n": 1, "factors": {"קומה": 1, "גודל": -2}}]`, percent;
   the index adjustment is already in Quicker's adjusted ₪/m² - not again). Saved adjustment tables:
   `get_adjustments({projectId})` shows what the appraiser saved in Quicker - use those numbers.
4. **Deliver**: the table (Markdown, or into the report's comparables table / the form's comparables group
   if the office has one - writing to the project only after the appraiser approves), the 2.1 check, the
   observation range and median labelled **"תצפית - לא שווי"**.

## Standard 2.1 - what the check enforces

- at least **3** comparables; fewer -> say so, and use weaker data openly (offers adjusted for
  negotiation, other appraisals - quasi-judicial decisions weigh more);
- dated within **2 years** before or after the valuation date;
- **total absolute adjustments <= 35%** per comparable (the appraiser's factors; the index to the date is
  shown apart);
- the property's **own sale** is the best comparable - deals in the same parcel (ring 1) are flagged to check;
- source reliability: public tender > contract > Tax Authority report > informal - the source column says
  where each deal comes from.
Comparables of the other hand are listed apart, not used.
