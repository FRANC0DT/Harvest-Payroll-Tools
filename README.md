# Harvest Payroll Tools

Two tools for the harvest workbook (e.g. `251012 JEOM TJ Harv (09) Sep 26.xls`):

- `Print daily sheets - drop workbook here.bat` -> printable sheets for the supervisors
- `Print sheets from list - drop spreadsheet here.bat` -> the same sheets from `Daily Sheet List.xlsx`
- `Make ExcelDays - drop workbook here.bat` -> `ExcelDays.csv` for the Plan-A-Head import

Both need Python 3 on the PC (python.org, tick **Add python.exe to PATH**).  
First run installs `xlrd`, `openpyxl`, and `reportlab` (needs internet once).  
Or double-click `Build exe files.bat` once to make three exe files that do not need Python.

## Each Pay Period

1. Set up the new month's workbook as usual (names, clock numbers, start date in `F4`).
2. Drag it onto `Print daily sheets - drop workbook here.bat`.
   - `<workbook name> - daily sheets.pdf` appears next to the workbook.
   - One A4 landscape page per gang per week, plus one per team for indirect staff.
   - Print one week at a time and hand each supervisor their gang's page.
3. Supervisors fill in the page every day (see "The Daily Sheet" below).
4. The office types the pages into the workbook.
   - The footer of each page gives the Excel rows for that gang (e.g. `Euc 155-174`).
   - The `No` column is the row order.
5. At the end of the period, save the workbook in Excel.
6. In Plan-A-Head, open the pay period and generate the ExcelDays file.
   - It writes `C:\wwages\data\ExcelDays.csv` - one blank row per worker per day.
7. Drag the workbook onto `Make ExcelDays - drop workbook here.bat`. It fills in `C:\wwages\data\ExcelDays.csv` and saves:
   - `ExcelDays_check.xlsx` next to the workbook - **read the Summary sheet**
   - `ExcelDays <date>.csv` next to the workbook - a record of what was sent
   - `ExcelDays_blank_template.csv` in `C:\wwages\data` - the blank file, kept for re-runs
8. In Plan-A-Head, import `ExcelDays`. Import into a pay period that has not been keyed by hand yet, or lines will be doubled.

**First time:** Back up Plan-A-Head, then test the import with the converter's file and check a few employees' pay details against the workbook.

## The Daily Sheet

- Each box: the **number done** that day (e.g. `141`), not `141/180`. The gang's targets are printed at the top.
  - For Stack, write it as before (e.g. `22/70`).
- Or use one code:
  - `O` Off
  - `P` Permission
  - `A` Absent
  - `SL` Sick leave
  - `L` Leave
  - `PH` Public holiday
  - `DR` Day rate
  - `DE` Depot
  - Stack only: `BA` Bark, `DH` D/Handle, `LO` Loader
  - Indirect staff: `DR` for a day worked
- Each day:
  - Circle the operation: Pine, Euc, Wattle, or Stack.
  - Write the compartment.
  - Write the chainsaw operator's fuel.
  - Initial the column.
- Reasons such as sick or late for transport go in **Notes**, with the day.
- For new workers, use the blank rows at the bottom (name and clock number).
- The corner squares and QR code identify the page, so scanned pages can be read automatically later. Do not cut them off when copying.

## Print From a Simple List

Instead of using the harvest workbook, `Daily Sheet List.xlsx` can hold only:

- `Setup`: title, Monday of week 1, weeks, weeks to print, teams with codes and targets
- `Roster`: team no, gang (`0` = indirect), role, `No`, name, clock no

Edit it, save it, close it, and drag it onto `Print sheets from list - drop spreadsheet here.bat`.

The PDF (`Daily Sheet List - week 2.pdf`, etc.) appears next to the spreadsheet. It uses the same layout as the harvest workbook. Every page has a QR code in the format `T<team no>G<gang>W<week>M<month>`, for example `T01G2W3M09`. This is the same code used by the harvest-workbook sheets and the Excel template.

Keep each team's number the same all year.

## Safety Checks (Converter Version 3)

**Read this section before using the converter.**

Before anything is written, the converter checks the workbook and writes `ExcelDays_check.xlsx` next to it:

- **Summary**
- **Problems**
- **Lines**

Every problem has a level:

| Level | Meaning |
|---|---|
| `STOP` | Wrong pay would go into Plan-A-Head. `ExcelDays.csv` is **not** written. Fix the affected cells, save the workbook, and run the converter again. |
| `CHECK` | Probably a mistake. Review it, then import if it is correct. |
| `INFO` | For your information. |

On the Problems sheet, click the `Cell` link to open it in the workbook. Keep the report next to the workbook.

### What Is Checked

- **Layout:** Headers, codes in row 3, INDIRECTS codes, section rows, and the 35 dates are in the expected locations. This catches inserted or deleted rows or columns.
- **Rows:** Each section row and gang still belongs to the right worker. This catches moved, sorted, or overwritten rows.
- **Entries:**
  - Every day cell is a recognized code or valid output.
  - Recognized codes: `O`, `P`, `A`, `SL`, `L`, `PH`, `DR`, `DE`, `BA`, `DH`, `LO`.
  - Outputs must be numbers/targets with sensible values: not text, not 0, not more than 2x the target, not far below the target or the rest of the gang.
  - Entries are checked for Sunday use, duplicate use on one day, dates after the pay period, empty rows, blank days or gang-days, and duplicate page entries.
- **Recount:** Payroll totals in `CF-CS` are recounted from the day cells. A mismatch may mean a formula was overwritten, cleared, or moved.
- **Targets:** Every week with output has a target (Pine `20`, Euc `180`, Wattle `110`).
- **People:** The name for each clock number matches Plan-A-Head's name. This catches a wrong clock number paying the wrong person.

### Emergency Override

In an emergency, you can allow the converter to write despite `STOP` problems:

```ini
[checks]
on_stop = allow
```

Then correct the problems in Plan-A-Head yourself.

## What the Converter Does

It reads the payroll block on every team sheet (rows 8 to about 106, columns `CF-CS`) - the figures the clerk used to key in by hand - and writes one line per non-zero value in the same layout Plan-A-Head generates.

Code mappings:

| Payroll Column | Conversion |
|---|---|
| `CF` | `A` (Abs) |
| `CG` | `P` (Perm) |
| `CH` | `L` |
| `CI` | `SL` |
| `CJ` | `PH` |
| `CS` | `O` (Off) |
| `CK-CR` | Codes in row 3 of the sheet: `A2`, `HP1`, `HP2`, `HP3`, `A3`, `A4`, `A5`, `BL` |

Additional mappings:

- Chainsaw operators: `B1`, `B6/B4/B5`, `B3`, and the second line `B7/B8` (rows 6-7)
- INDIRECTS rows: codes on their header row (`S2`, `S8`, `S5`, `S6`, `S7`, `S10`)

### Checks Against Plan-A-Head

- The workbook dates must overlap Plan-A-Head's open pay period, or the converter stops.
- Every clock number must be a `Reg No` in that pay period; others are left out.
- The date on every line is the last day of Plan-A-Head's pay period.

### Other Rules

- Units are rounded as the Excel cell shows them (what the clerk keyed).
- Negative units are kept only for production codes (`HP1-3`, `B4-B8`, `S5-S8`). Others (for example `B3 = -21`) are left out and listed.
- Staff in `[job_codes]` get their days worked under their own code (for example `C1`, `D1`).
- Lines in `[extra_lines]` are added every period (for example `FMJ 1`, `SR H 21`).

Tested on the September 2026 workbook against what Plan-A-Head actually paid.

## Settings: `ExcelDays_settings.ini`

Open this file in Notepad.

```ini
[plan_a_head] file
[output] write_to
[output] date / date_format
[word_columns]
[negative_allowed]
[job_codes]
[extra_lines]
[rename]
```

- `[plan_a_head] file`: where Plan-A-Head generates `ExcelDays.csv`
- `[output] write_to`: `plan_a_head` (use the file above) or `workbook`
- `[output] date / date_format`: `period_end`, `yyyy-mm-dd` (Plan-A-Head's own format); try `dd/mm/yyyy` if the import rejects the dates
- `[word_columns]`: codes for Abs, Perm, L, SL, PH, and Off
- `[negative_allowed]`: codes that may be negative
- `[job_codes]`: `clock no = code`, for staff paid under their own job code
- `[extra_lines]`: `clock no = CODE units` (`units`: a number or `days`)
- `[rename]`: swap a sheet code for another code

A settings file from version 1 is automatically renamed `ExcelDays_settings_v1_old.ini`.
