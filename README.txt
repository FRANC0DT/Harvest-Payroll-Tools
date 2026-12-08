HARVEST PAYROLL TOOLS
=====================

Two tools for the harvest workbook (e.g. "251012 JEOM TJ Harv (09) Sep 26.xls"):

  Print daily sheets - drop workbook here.bat   -> printable sheets for the supervisors
  Print sheets from list - drop spreadsheet here.bat -> the same sheets from Daily Sheet List.xlsx
  Make ExcelDays - drop workbook here.bat       -> ExcelDays.csv for the Plan-A-Head import

Both need Python 3 on the PC (python.org, tick "Add python.exe to PATH").
First run installs xlrd, openpyxl and reportlab (needs internet once).
Or double-click "Build exe files.bat" once to make three exe files that don't need Python.


EACH PAY PERIOD
---------------
1. Set up the new month's workbook as usual (names, clock numbers, start date in F4).
2. Drag it onto "Print daily sheets - drop workbook here.bat".
   "<workbook name> - daily sheets.pdf" appears next to the workbook:
   one A4 landscape page per gang per week, plus one per team for indirect staff.
   Print one week at a time and hand each supervisor their gang's page.
3. Supervisors fill in the page every day (see "The daily sheet" below).
4. The office types the pages into the workbook. The footer of each page gives the
   Excel rows for that gang (e.g. "Euc 155-174"); the No column is the row order.
5. At the end of the period, save the workbook in Excel.
6. In Plan-A-Head, open the pay period and generate the ExcelDays file
   (it writes C:\wwages\data\ExcelDays.csv - one blank row per worker per day).
7. Drag the workbook onto "Make ExcelDays - drop workbook here.bat".
   It fills in C:\wwages\data\ExcelDays.csv and saves:
     ExcelDays_check.xlsx        next to the workbook - READ THE SUMMARY SHEET
     ExcelDays <date>.csv        next to the workbook - a record of what was sent
     ExcelDays_blank_template.csv in C:\wwages\data - the blank file, kept for re-runs
8. In Plan-A-Head, import ExcelDays. Import into a pay period that hasn't been
   keyed by hand yet, or lines will be doubled.

First time: back up Plan-A-Head, then test the import with the converter's file
and check a few employees' pay details against the workbook.


THE DAILY SHEET
---------------
- Each box: the NUMBER DONE that day (e.g. 141), not "141/180" - the gang's
  targets are printed at the top. For Stack, write it as before (e.g. 22/70).
- Or one code: O Off, P Permission, A Absent, SL Sick leave, L Leave,
  PH Public holiday, DR Day rate, DE Depot. Stack only: BA Bark, DH D/Handle, LO Loader.
  Indirect staff: DR for a day worked.
- Each day: circle the operation (Pine, Euc, Wattle, Stack), write the compartment,
  write the chainsaw operator's fuel, and initial the column.
- Reasons (sick, late for transport...) go in Notes with the day.
- New workers: the blank rows at the bottom (name and clock number).
- The corner squares and QR code identify the page, so scanned pages can be read
  automatically later. Don't cut them off when copying.


PRINT FROM A SIMPLE LIST (instead of the harvest workbook)
----------------------------------------------------------
Daily Sheet List.xlsx holds only Setup (title, Monday of week 1, weeks, weeks to print,
teams with codes and targets) and Roster (team no, gang - 0 = indirect, role, No,
name, clock no). Edit it, save, close, and drag it onto
"Print sheets from list - drop spreadsheet here.bat".
The PDF ("Daily Sheet List - week 2.pdf" etc.) appears next to it, same layout as
above. QR code on every page: T<team no>G<gang>W<week>M<month>, e.g. T01G2W3M09 -
the same code the harvest-workbook sheets and the Excel template use.
Keep each team's number the same all year.

SAFETY CHECKS (converter version 3) - READ THIS
----------------------------------------------
Before anything is written, the converter checks the workbook and writes
ExcelDays_check.xlsx next to it (Summary, Problems, Lines). Every problem has a level:

  STOP  - wrong pay would go into Plan-A-Head. ExcelDays.csv is NOT written.
          Fix the cell(s), save the workbook, run the converter again.
  CHECK - probably a mistake. Look at it; import if it's right.
  INFO  - for your information.

On the Problems sheet, click the Cell to open it in the workbook (keep the report
next to the workbook). Each line says what's wrong and what to do.

What is checked:
- Layout: headers, codes in row 3, INDIRECTS codes, section rows and the 35 dates
  are where they should be (catches inserted/deleted rows or columns).
- Rows: each section row and each gang still belongs to the right worker
  (catches moved, sorted or overwritten rows).
- Entries: every day cell is a code the workbook counts (O P A SL L PH DR DE,
  Stack BA DH LO) or an output =number/target that makes sense: not text, not 0,
  not more than 2x the target, not far below the target or the rest of the gang,
  not on a Sunday, not twice on one day, not after the pay period, not on an
  empty row; days or whole gang-days left blank; a page entered twice.
- Recount: the payroll totals in CF-CS are recounted from the day cells - a
  mismatch means a formula was overwritten, cleared or moved.
- Targets: every week with output has its target (Pine 20, Euc 180, Wattle 110).
- People: the name for each clock number matches Plan-A-Head's name
  (catches a wrong clock number paying the wrong person).

In an emergency you can let it write despite STOP problems:
ExcelDays_settings.ini, [checks] on_stop = allow. Then correct the problems in
Plan-A-Head yourself.

WHAT THE CONVERTER DOES
-----------------------
It reads the payroll block on every team sheet (rows 8 to about 106, columns CF-CS)
- the figures the clerk used to key in by hand - and writes one line per non-zero
value, in the same layout Plan-A-Head generates:

  CF Abs -> A   CG Perm -> P   CH L -> L   CI SL -> SL   CJ PH -> PH   CS Off -> O
  CK..CR -> the codes in row 3 of the sheet: A2 HP1 HP2 HP3 A3 A4 A5 BL
  Chainsaw operators: B1, B6/B4/B5, B3 and the second line B7/B8 (rows 6-7)
  INDIRECTS rows: the codes on their header row (S2 S8 S5 S6 S7 S10)

Checks against Plan-A-Head's generated file:
- The workbook's dates must overlap Plan-A-Head's open pay period, or it stops.
- Every clock number must be a Reg No in that pay period; others are left out.
- The date on every line is the last day of Plan-A-Head's pay period.
Other rules:
- Units are rounded as the Excel cell shows them (what the clerk keyed).
- Negative units are only kept for production codes (HP1-3, B4-B8, S5-S8);
  others (e.g. B3 = -21) are left out and listed.
- Staff in [job_codes] get their days worked under their own code (e.g. C1, D1).
- Lines in [extra_lines] are added every period (e.g. FMJ 1, SR H 21).

Tested on the September 2026 workbook against what Plan-A-Head actually paid.


SETTINGS - ExcelDays_settings.ini (Notepad)
--------------------------------------------
[plan_a_head] file        where Plan-A-Head generates ExcelDays.csv
[output] write_to         plan_a_head (fill in the file above) or workbook
[output] date / date_format   period_end, yyyy-mm-dd (Plan-A-Head's own format);
                          try dd/mm/yyyy if the import rejects the dates
[word_columns]            codes for Abs, Perm, L, SL, PH, Off
[negative_allowed]        codes that may be negative
[job_codes]               clock no = code, for staff paid under their own job code
[extra_lines]             clock no = CODE units  (units: a number or "days")
[rename]                  swap a sheet code for another code
A settings file from version 1 is renamed ExcelDays_settings_v1_old.ini automatically.

HARVEST PAYROLL TOOLS
=====================

Two tools for the harvest workbook (e.g. "251012 JEOM TJ Harv (09) Sep 26.xls"):

  Print daily sheets - drop workbook here.bat   -> printable sheets for the supervisors
  Print sheets from list - drop spreadsheet here.bat -> the same sheets from Daily Sheet List.xlsx
  Make ExcelDays - drop workbook here.bat       -> ExcelDays.csv for the Plan-A-Head import

Both need Python 3 on the PC (python.org, tick "Add python.exe to PATH").
First run installs xlrd, openpyxl and reportlab (needs internet once).
Or double-click "Build exe files.bat" once to make three exe files that don't need Python.


EACH PAY PERIOD
---------------
1. Set up the new month's workbook as usual (names, clock numbers, start date in F4).
2. Drag it onto "Print daily sheets - drop workbook here.bat".
   "<workbook name> - daily sheets.pdf" appears next to the workbook:
   one A4 landscape page per gang per week, plus one per team for indirect staff.
   Print one week at a time and hand each supervisor their gang's page.
3. Supervisors fill in the page every day (see "The daily sheet" below).
4. The office types the pages into the workbook. The footer of each page gives the
   Excel rows for that gang (e.g. "Euc 155-174"); the No column is the row order.
5. At the end of the period, save the workbook in Excel.
6. In Plan-A-Head, open the pay period and generate the ExcelDays file
   (it writes C:\wwages\data\ExcelDays.csv - one blank row per worker per day).
7. Drag the workbook onto "Make ExcelDays - drop workbook here.bat".
   It fills in C:\wwages\data\ExcelDays.csv and saves:
     ExcelDays_check.xlsx        next to the workbook - READ THE SUMMARY SHEET
     ExcelDays <date>.csv        next to the workbook - a record of what was sent
     ExcelDays_blank_template.csv in C:\wwages\data - the blank file, kept for re-runs
8. In Plan-A-Head, import ExcelDays. Import into a pay period that hasn't been
   keyed by hand yet, or lines will be doubled.

First time: back up Plan-A-Head, then test the import with the converter's file
and check a few employees' pay details against the workbook.


THE DAILY SHEET
---------------
- Each box: the NUMBER DONE that day (e.g. 141), not "141/180" - the gang's
  targets are printed at the top. For Stack, write it as before (e.g. 22/70).
- Or one code: O Off, P Permission, A Absent, SL Sick leave, L Leave,
  PH Public holiday, DR Day rate, DE Depot. Stack only: BA Bark, DH D/Handle, LO Loader.
  Indirect staff: DR for a day worked.
- Each day: circle the operation (Pine, Euc, Wattle, Stack), write the compartment,
  write the chainsaw operator's fuel, and initial the column.
- Reasons (sick, late for transport...) go in Notes with the day.
- New workers: the blank rows at the bottom (name and clock number).
- The corner squares and QR code identify the page, so scanned pages can be read
  automatically later. Don't cut them off when copying.


PRINT FROM A SIMPLE LIST (instead of the harvest workbook)
----------------------------------------------------------
Daily Sheet List.xlsx holds only Setup (title, Monday of week 1, weeks, weeks to print,
teams with codes and targets) and Roster (team no, gang - 0 = indirect, role, No,
name, clock no). Edit it, save, close, and drag it onto
"Print sheets from list - drop spreadsheet here.bat".
The PDF ("Daily Sheet List - week 2.pdf" etc.) appears next to it, same layout as
above. QR code on every page: T<team no>G<gang>W<week>M<month>, e.g. T01G2W3M09 -
the same code the harvest-workbook sheets and the Excel template use.
Keep each team's number the same all year.

SAFETY CHECKS (converter version 3) - READ THIS
----------------------------------------------
Before anything is written, the converter checks the workbook and writes
ExcelDays_check.xlsx next to it (Summary, Problems, Lines). Every problem has a level:

  STOP  - wrong pay would go into Plan-A-Head. ExcelDays.csv is NOT written.
          Fix the cell(s), save the workbook, run the converter again.
  CHECK - probably a mistake. Look at it; import if it's right.
  INFO  - for your information.

On the Problems sheet, click the Cell to open it in the workbook (keep the report
next to the workbook). Each line says what's wrong and what to do.

What is checked:
- Layout: headers, codes in row 3, INDIRECTS codes, section rows and the 35 dates
  are where they should be (catches inserted/deleted rows or columns).
- Rows: each section row and each gang still belongs to the right worker
  (catches moved, sorted or overwritten rows).
- Entries: every day cell is a code the workbook counts (O P A SL L PH DR DE,
  Stack BA DH LO) or an output =number/target that makes sense: not text, not 0,
  not more than 2x the target, not far below the target or the rest of the gang,
  not on a Sunday, not twice on one day, not after the pay period, not on an
  empty row; days or whole gang-days left blank; a page entered twice.
- Recount: the payroll totals in CF-CS are recounted from the day cells - a
  mismatch means a formula was overwritten, cleared or moved.
- Targets: every week with output has its target (Pine 20, Euc 180, Wattle 110).
- People: the name for each clock number matches Plan-A-Head's name
  (catches a wrong clock number paying the wrong person).

In an emergency you can let it write despite STOP problems:
ExcelDays_settings.ini, [checks] on_stop = allow. Then correct the problems in
Plan-A-Head yourself.

WHAT THE CONVERTER DOES
-----------------------
It reads the payroll block on every team sheet (rows 8 to about 106, columns CF-CS)
- the figures the clerk used to key in by hand - and writes one line per non-zero
value, in the same layout Plan-A-Head generates:

  CF Abs -> A   CG Perm -> P   CH L -> L   CI SL -> SL   CJ PH -> PH   CS Off -> O
  CK..CR -> the codes in row 3 of the sheet: A2 HP1 HP2 HP3 A3 A4 A5 BL
  Chainsaw operators: B1, B6/B4/B5, B3 and the second line B7/B8 (rows 6-7)
  INDIRECTS rows: the codes on their header row (S2 S8 S5 S6 S7 S10)

Checks against Plan-A-Head's generated file:
- The workbook's dates must overlap Plan-A-Head's open pay period, or it stops.
- Every clock number must be a Reg No in that pay period; others are left out.
- The date on every line is the last day of Plan-A-Head's pay period.
Other rules:
- Units are rounded as the Excel cell shows them (what the clerk keyed).
- Negative units are only kept for production codes (HP1-3, B4-B8, S5-S8);
  others (e.g. B3 = -21) are left out and listed.
- Staff in [job_codes] get their days worked under their own code (e.g. C1, D1).
- Lines in [extra_lines] are added every period (e.g. FMJ 1, SR H 21).

Tested on the September 2026 workbook against what Plan-A-Head actually paid.


SETTINGS - ExcelDays_settings.ini (Notepad)
--------------------------------------------
[plan_a_head] file        where Plan-A-Head generates ExcelDays.csv
[output] write_to         plan_a_head (fill in the file above) or workbook
[output] date / date_format   period_end, yyyy-mm-dd (Plan-A-Head's own format);
                          try dd/mm/yyyy if the import rejects the dates
[word_columns]            codes for Abs, Perm, L, SL, PH, Off
[negative_allowed]        codes that may be negative
[job_codes]               clock no = code, for staff paid under their own job code
[extra_lines]             clock no = CODE units  (units: a number or "days")
[rename]                  swap a sheet code for another code
A settings file from version 1 is renamed ExcelDays_settings_v1_old.ini automatically.
