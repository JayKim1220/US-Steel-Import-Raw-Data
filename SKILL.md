---
name: us-steel-import
description: >-
  Transform a raw ITA SIMA (Steel Import Monitoring and Analysis) export from the
  U.S. Department of Commerce / Enforcement and Compliance into the user's polished
  11-column monthly US steel-import dataset (a new .xlsx). Use this skill whenever
  the user mentions US steel imports, the ITA Steel Import Monitor / SIMA, steel
  import license or census tonnage data, a raw "Source United States Department of
  Commerce, Enforcement and Compliance" spreadsheet, or asks to "polish", "clean",
  or reformat monthly steel-import data into their standard layout — even if they
  don't name the skill. This is recurring last-week-of-the-month work, so trigger it
  readily for any monthly US steel-import data refresh.
---

# US Steel Import — monthly polishing

Turn the raw SIMA monitor export into the user's polished 11-column dataset, written
to a **new** `.xlsx` (the raw file is never modified). The bundled script does the
whole transform deterministically; this file explains the rules so you can run it,
verify it, and adapt it when the calendar or the source layout shifts.

## The core idea: which months to pull

Census data is the **final, official** figure and the ITA releases it ~1–2 months
late. License data is the **early** figure for the most recent completed month. So
the user always wants two months, by source:

- **License data of month M−1** — the most recently *completed* month.
- **Census data of month M−2** — the month before that, now finalized.

…where **M = the month the work is being done** (the last week of the month).

| Work done in | License month (M−1) | Census month (M−2) |
|--------------|---------------------|--------------------|
| May 2026     | April 2026          | March 2026         |
| June 2026    | May 2026            | April 2026         |

The newest month in the raw file (e.g. *June 2026* when working in June) is **not**
used — its month isn't complete yet. A transition month often carries BOTH `License
Data` and `Preliminary Census Data` rows; take **License Data only** for the license
month, and ignore `Preliminary Census Data` entirely.

## Quick start

Run the bundled script, pointing it at the freshly downloaded raw file. Pass the run
month explicitly so the result is reproducible and doesn't depend on the system clock:

```powershell
& "<skill-dir>\scripts\Build-SimaPolished.ps1" `
    -RawPath "C:\path\to\Source United States Department of Commerce, Enforcement and Compliance.xlsx" `
    -RunYear 2026 -RunMonth 6
```

This derives License = May 2026 and Census = April 2026, builds the dataset, and
saves `SIMA Steel Import - Polished - Apr 2026 (Census) + May 2026 (License).xlsx`
next to the raw file. Use `-OutPath` to choose the destination, or
`-LicenseYear/-LicenseMonth` and `-CensusYear/-CensusMonth` to override the two
target months directly. The script requires Excel (uses COM) — standard on the
user's Windows machine.

The script prints a summary: the two target months, the row count per source, the
total, and the output path. **0 rows for a target** is flagged as a warning (see
Edge cases).

## Output format — exactly 11 columns (with a header row)

| # | Header | Contents |
|---|--------|----------|
| 1 | `Year` | Year of that row's data (e.g. `2026`). Per row, from the data month. |
| 2 | `Categories` | Broad steel group — the raw **`Categories`** column. One of the 6: Flat (Carbon and Alloy), Long (Carbon and Alloy), Pipe and Tube (Carbon and Alloy), Semi-Finished (Carbon and Alloy), Stainless, Other (Carbon and Alloy). |
| 3 | `Country` | Exporting country, with renames: **South Korea → Korea**, **Türkiye → Turkey**. All other names unchanged. |
| 4 | *(blank)* | Intentionally empty. |
| 5 | `Month` | Month number — April = `4`, May = `5`. |
| 6 | `Year` | Same as column 1. |
| 7 | `Selected Measure Amount` | Quantity in metric tons (raw `Selected Measure Amount`), full precision, displayed as `#,##0.00`. |
| 8 | `Category` | Specific product — the raw **`Category`** column (e.g. `Carbon and Alloy Slab`). **Not** the broad `Categories` column. |
| 9 | *(blank)* | Intentionally empty. |
| 10 | *(blank)* | Intentionally empty. |
| 11 | `Data type` | Full source text, exactly `License Data` or `Census Data`. |

Columns 2 and 8 are the easy thing to get wrong: **column 2 = `Categories`** (6 broad
groups), **column 8 = `Category`** (≈58 specific products). They are different raw
columns with confusingly similar names.

## Rules the script applies

- **Row selection** — keep a raw row only if it is (license month + `License Data`)
  OR (census month + `Census Data`). Everything else, including `Preliminary Census
  Data` and the incomplete newest month, is dropped.
- **Country renames** — South Korea → Korea; Türkiye → Turkey (matched on `rkiye` so
  the special character can't cause a miss).
- **Order** — chronological: the census month (earlier) sorts before the license
  month. Within a month rows are grouped by `Categories`, then `Country`, then
  `Category` for a clean, stable layout.
- **Blanks** — columns 4, 9, 10 are left genuinely empty (header and cells).

## Verify before handing off — each column is a verifier

This is routine work feeding downstream analysis, so always reconcile the output
against the raw file — it's the real test that nothing was dropped, doubled, or
misfiled. The bundled verifier treats **each of the 11 columns as an independent
check**: it matches every output row back to its raw source row on the unique grain
(Country + Category + Month + Source) and confirms each column's value, plus row
integrity (1:1 join — no missing, extra, or duplicated rows). Run it every month:

```powershell
& "<skill-dir>\scripts\Verify-SimaPolished.ps1" `
    -RawPath "C:\path\to\raw.xlsx" `
    -OutPath "C:\path\to\polished.xlsx" `
    -RunYear 2026 -RunMonth 6
```

It prints PASS/FAIL per column with sample mismatches and ends with an overall
verdict. Expect **all-PASS**; any FAIL points straight at the offending column.

What each column verifier confirms:

1. **Year** == the year of the matched raw row's month. 5. **Month** == that month's
number (4/5). 6. **Year** mirrors column 1. 2. **Categories** == the canonical broad
group for the row's specific `Category` (and the raw row's `Categories`). 8.
**Category** is a known raw product and the join exists. 3. **Country** never leaves
`South Korea`/`Türkiye` unrenamed and the Korea/Turkey counts equal the raw
South Korea/Türkiye counts. 7. **Amount** == the raw tonnage exactly. 11. **Data
type** == the raw `Source` and the source expected for that month. 4/9/10 are empty.

For extra assurance you can also run multi-persona verification — one independent
adversarial agent per column — but the deterministic script above is the routine,
repeatable check.

## Edge cases

- **Year rollover** — working in Jan/Feb crosses a year. The script derives months
  with real date arithmetic, so e.g. working in Feb 2027 → License Jan 2027 (year
  2027), Census Dec 2026 (year 2026). Columns 1/6 carry each row's own year, so a
  run can legitimately contain two different years.
- **Census not released yet** — if final `Census Data` for M−2 isn't posted (only
  `Preliminary Census Data`), the census count comes back 0 and the script warns.
  Don't silently substitute preliminary data — tell the user, and only use it if
  they explicitly ask (via the `-CensusMonth` override on a month that has it).
- **License not posted yet** — running too early in the month can yield 0 license
  rows for M−1; the script warns. Re-run once the data is up.
- **Source layout changes** — the script finds the header row and columns by *name*,
  not fixed position, so it tolerates the filter-banner rows above the header and
  minor column reordering. If ITA renames a column it will error clearly naming the
  missing one; update the name list in the script.

See `references/data-format.md` for the full anatomy of the raw export (column
meanings, the source-maturity progression, value types, and known quirks).
