# Weekly Report Consolidator

An Excel macro I built with Claude to replace a weekly manual reporting pull on a corporate benefits finance team. Nobody asked for it. I noticed the same pull was eating hours every week and automated it.

> **This is a rebuild with fake data.** The original stays with the company. Every plan, number and file name here is made up. The logic matches what I built.

---

## The problem

Every week, benefits cost data had to land in one reporting file. It came from all over the place:

- Spreadsheets in a shared drive, updated by different people
- Files sent as email attachments
- Each person laying out their file differently: different column names, different column order, title rows on top, total rows at the bottom, money typed as text

Someone pulled it all together by hand every week. It was slow, and copying by hand is where mistakes creep in.

## What the macro does

Drop the week's files in one folder, run `ConsolidateWeekly`, pick the folder. It:

1. **Opens every file** in the folder, read-only, so sources never get changed
2. **Finds the header row**, even if there are title rows above it
3. **Matches columns by meaning, not position.** "Headcount", "Enrolled" and "Employees" all map to the same field. "Amount", "Total Cost" and "Monthly Cost ($)" all map to Cost.
4. **Cleans the values:** `$14,376.00` stored as text becomes a number, text dates become dates, and "Dental-Ortho" and "Dental - Ortho" become the same plan
5. **Skips junk rows:** blanks and total rows
6. **Stacks everything** into one Master table with the source file on every row
7. **Flags what a person needs to check** on an Issues tab: a missing column, a blank cost, a file it couldn't read
8. **Builds a Summary:** cost and headcount by category, share of total, rows pulled per file, and open issues

## Example

[`sample_inputs/`](sample_inputs) has four deliberately messy files, the way they actually show up:

| File | What's messy about it |
|---|---|
| `health_dental_from_jsmith.xlsx` | Total row at the bottom that would double-count |
| `vision_life_email_attachment.xlsx` | Title rows above the headers, different header names, money and headcount stored as text |
| `disability_hsa_shared_drive.xlsx` | Columns in a different order, a blank row in the middle, one missing cost |
| `addons_from_mpatel.xlsx` | No headcount column at all, plan names written differently |

[`example_output/weekly_report_example.xlsx`](example_output/weekly_report_example.xlsx) is what comes out: 12 clean rows, the total row skipped, text money converted, and 2 issues flagged for a person (the missing cost and the missing headcount column).

## Result (from the original, on the job)

- About 2 to 3 hours of manual work back every week
- More importantly, the report stopped depending on someone copying numbers correctly by hand

## How I built it

I'm not a developer, and I didn't hand-write this VBA from scratch. I understood the process well enough to spell out exactly what the macro had to do: where the data comes from, what goes wrong with it, and what the report needs. Then I iterated with Claude on the code, tested it on real weekly files, and fixed what broke until it ran reliably.

The skill wasn't the code. It was knowing what to automate and directing the tool to get there.

## Try it

1. Download the files in [`sample_inputs/`](sample_inputs) into one folder
2. Open a new Excel workbook, press Alt + F11, then File > Import File, and pick [`vba/modConsolidate.bas`](vba/modConsolidate.bas)
3. Save it as a macro-enabled workbook (`.xlsm`) somewhere outside that folder
4. Run `ConsolidateWeekly` and pick the folder

## Repo layout

```
vba/              the macro
sample_inputs/    four messy fake source files
example_output/   the consolidated report they produce
```
