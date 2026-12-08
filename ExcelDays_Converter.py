#!/usr/bin/env python3
"""
ExcelDays Converter 2
---------------------
Turns a harvest workbook (e.g. "251012 JEOM TJ Harv (09) Sep 26.xls") into the
ExcelDays.csv that Plan-A-Head Payroll imports.

Steps for the clerk:
  1. In Plan-A-Head, generate the ExcelDays file for the open pay period.
     (It writes C:\\wwages\\data\\ExcelDays.csv with one blank row per worker per day.)
  2. Drag the workbook onto "Make ExcelDays - drop workbook here.bat" (or the exe).
  3. Read ExcelDays_check.txt, then import ExcelDays in Plan-A-Head.

What it reads: on every team sheet, each worker row of the payroll block
(columns CF to CS: Abs, Perm, L, SL, PH, A2, HP1, HP2, HP3, A3, A4, A5, BL, Off),
one line per non-zero value - the same figures the clerk used to key in by hand.

What it checks against Plan-A-Head's generated file:
  - the workbook's dates overlap Plan-A-Head's open pay period
  - every clock number is a Reg No in that pay period (others are left out)
The date on every line is the last day of Plan-A-Head's pay period.

Settings: ExcelDays_settings.ini next to this program (created on first run).
"""

import configparser
import csv
import datetime
import os
import re
import shutil
import sys
import traceback
from decimal import Decimal, ROUND_HALF_UP

VERSION = "3.0"

# ---------------------------------------------------------------------------
# Workbook layout (0-based column numbers; Excel letters in comments)
# ---------------------------------------------------------------------------
COL_NAME = 3          # D  - name & surname
COL_CLOCK = 4         # E  - clock number (C.NO)
DATE_COLS = range(5, 40)               # F..AN - daily date header
WORD_COLS = [83, 84, 85, 86, 87, 96]   # CF CG CH CI CJ CS - Abs Perm L SL PH Off
CODE_COLS = list(range(88, 96))        # CK..CR - A2 HP1 HP2 HP3 A3 A4 A5 BL
PAY_COLS = sorted(WORD_COLS + CODE_COLS)
DAYS_COL = 88                          # CK - days worked

CODE_RE = re.compile(r"^[A-Z]{1,3}\d{0,2}$")                          # A2, HP1, BL, B6, S10
CLOCK_RE = re.compile(r"^(?=.*\d)[A-Za-z0-9][A-Za-z0-9/\-]{2,14}$")   # TJ23012, HC23/014
SECTION_END_RE = re.compile(r"HARVESTING|OPERATION", re.I)

ERROR = object()      # marker for Excel error cells (#DIV/0!, #REF!, ...)

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
SETTINGS_PATH = os.path.join(APP_DIR, "ExcelDays_settings.ini")
SETTINGS_VERSION = "2"

DEFAULT_SETTINGS = """\
; ExcelDays Converter settings (version 2)
; Lines starting with ; are comments. Save this file after changing it.

[plan_a_head]
; The ExcelDays.csv Plan-A-Head generates for the open pay period.
; Generate it in Plan-A-Head before each conversion. The converter takes the pay
; period dates and the list of Reg Nos from it.
file = C:\\wwages\\data\\ExcelDays.csv

[output]
; Where to write the result:
;   plan_a_head = over the file above, ready to import. The blank file is kept
;                 as ExcelDays_blank_template.csv in the same folder.
;   workbook    = only next to the workbook (copy it to Plan-A-Head yourself)
; A copy named "ExcelDays <period end>.csv" is always saved next to the workbook.
write_to = plan_a_head

; Date on every line:
;   period_end = last day of Plan-A-Head's open pay period
;   or a fixed date, for example 2026-09-26
date = period_end

; How dates are written: yyyy-mm-dd (as Plan-A-Head writes them) or dd/mm/yyyy
date_format = yyyy-mm-dd

; Decimals for Units: format = as the Excel cell shows it (what the clerk keyed
; by hand), or a number such as 2
decimals = format

[word_columns]
; Columns CF-CJ and CS have word headings; these are their Plan-A-Head codes.
; Leave a code blank to leave that column out.
Abs = A
Perm = P
L = L
SL = SL
PH = PH
Off = O

[negative_allowed]
; Codes that may have negative units (production short of target).
; Negative units on any other code are left out and listed in the check file.
codes = HP1, HP2, HP3, B4, B5, B6, B7, B8, S5, S6, S7, S8

[job_codes]
; Staff paid under their own job code instead of the sheet's code for days
; worked (column CK).   clock no = code
; Filled in from the September 2026 payroll - keep this list up to date.
MJ11009 = DW
MJ13045 = C3
TJ23006 = D1
TJ23020 = C1
TJ23034 = C1
TJ26006 = C1

[extra_lines]
; Extra lines added every pay period:   clock no = CODE units
; units can be a number, or "days" for the days worked in column CK.
; Several lines for one person: separate with ;   e.g.  TJ00000 = FMJ 1; SR H days
; Filled in from the September 2026 payroll - check the units every pay period.
MJ11009 = FMJ 1
TJ25011 = SR H 21

[checks]
; The safety checks sort problems into STOP (wrong pay would go into Plan-A-Head),
; CHECK (probably a mistake - have a look) and INFO. What to do on a STOP problem:
;   block = don't write ExcelDays.csv until it's fixed (recommended)
;   allow = write it anyway (only if you will correct it in Plan-A-Head yourself)
on_stop = block

[rename]
; Optional: replace a code taken from the sheet header with another code.
; Example:
; HP1 = HP1X
"""


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def col_letter(c):
    s, c = "", c + 1
    while c:
        c, m = divmod(c - 1, 26)
        s = chr(65 + m) + s
    return s


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def text(v):
    return v.strip() if isinstance(v, str) else ""


def clock_of(v):
    if is_num(v) and float(v).is_integer() and v > 0:
        v = str(int(v))
    v = text(v)
    return v if CLOCK_RE.match(v) else ""


def fmt_decimals(fmt):
    """Number of decimals an Excel number format shows (None = General)."""
    if not fmt or fmt.strip().lower() == "general":
        return None
    sec = fmt.split(";")[0]
    sec = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]|_.', "", sec)
    m = re.search(r"[0#?]\.([0#?]+)", sec)
    if m:
        return len(m.group(1))
    return 0 if re.search(r"[0#?]", sec) else None


def fmt_units(x, decimals):
    d = 4 if decimals is None else decimals
    q = Decimal(repr(float(x))).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP)
    s = format(q, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return "0" if s in ("", "-0") else s


def serial_to_date(serial):
    return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(serial))


def parse_date(s):
    s = s.strip()
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return datetime.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def dmy(d):
    return d.strftime("%d/%m/%Y")


# ---------------------------------------------------------------------------
# Workbook readers (same interface for .xls and .xlsx) - also used by Daily_Sheets.py
# ---------------------------------------------------------------------------
class XlsSheet:
    def __init__(self, book, sh):
        self.book, self.sh = book, sh
        self.name, self.nrows, self.ncols = sh.name, sh.nrows, sh.ncols

    def value(self, r, c):
        import xlrd
        if r >= self.nrows or c >= self.ncols:
            return None
        cell = self.sh.cell(r, c)
        t = cell.ctype
        if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
            return None
        if t == xlrd.XL_CELL_ERROR:
            return ERROR
        if t == xlrd.XL_CELL_TEXT:
            return cell.value if cell.value.strip() else None
        return float(cell.value)

    def decimals(self, r, c):
        try:
            xf = self.book.xf_list[self.sh.cell_xf_index(r, c)]
            return fmt_decimals(self.book.format_map[xf.format_key].format_str)
        except Exception:
            return None


class XlsxSheet:
    def __init__(self, ws):
        self.ws = ws
        self.name, self.nrows, self.ncols = ws.title, ws.max_row, ws.max_column

    def value(self, r, c):
        if r >= self.nrows or c >= self.ncols:
            return None
        v = self.ws.cell(r + 1, c + 1).value
        if v is None:
            return None
        if isinstance(v, datetime.datetime):
            return (v - datetime.datetime(1899, 12, 30)).total_seconds() / 86400.0
        if isinstance(v, datetime.date):
            return float((v - datetime.date(1899, 12, 30)).days)
        if isinstance(v, str):
            if v.startswith("#") and v.endswith(("!", "?", "A")):
                return ERROR
            return v if v.strip() else None
        if isinstance(v, bool):
            return float(v)
        return float(v) if is_num(v) else None

    def decimals(self, r, c):
        return fmt_decimals(self.ws.cell(r + 1, c + 1).number_format)


def open_workbook(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        import xlrd
        book = xlrd.open_workbook(path, formatting_info=True)
        return [XlsSheet(book, sh) for sh in book.sheets()]
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        return [XlsxSheet(ws) for ws in wb.worksheets]
    raise ValueError("Not an Excel workbook (.xls, .xlsx or .xlsm): " + os.path.basename(path))


def period_dates(sh, upto=40):
    """First and last date in the daily date header (row 4, F..AN)."""
    for r in range(0, min(upto, sh.nrows)):
        serials = [sh.value(r, c) for c in DATE_COLS]
        serials = [v for v in serials if is_num(v) and 20000 < v < 80000]
        if len(serials) >= 5:
            return serial_to_date(min(serials)), serial_to_date(max(serials))
    return None, None


# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------
def load_settings():
    if os.path.exists(SETTINGS_PATH):
        with open(SETTINGS_PATH, encoding="utf-8", errors="replace") as f:
            first = f.readline()
        if "version 2" not in first:            # settings from version 1: keep a copy, start fresh
            old = os.path.join(APP_DIR, "ExcelDays_settings_v1_old.ini")
            os.replace(SETTINGS_PATH, old)
            print(f"Old settings file renamed to {os.path.basename(old)}; new defaults written.")
    if not os.path.exists(SETTINGS_PATH):
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            f.write(DEFAULT_SETTINGS)
    cp = configparser.ConfigParser(inline_comment_prefixes=(";", "#"), interpolation=None)
    cp.optionxform = str
    cp.read_string(DEFAULT_SETTINGS)
    for sec in ("job_codes", "extra_lines"):        # the user's file decides these lists entirely
        cp.remove_section(sec)
        cp.add_section(sec)
    cp.read(SETTINGS_PATH, encoding="utf-8")
    out = cp["output"]
    dec = out.get("decimals", "format").strip().lower()
    extra = {}
    for clock, spec in cp["extra_lines"].items():
        for part in spec.split(";"):
            bits = part.split()
            if len(bits) >= 2:
                extra.setdefault(clock.strip(), []).append((" ".join(bits[:-1]), bits[-1]))
    return {
        "pah_file": cp["plan_a_head"].get("file", "").strip(),
        "write_to": out.get("write_to", "plan_a_head").strip().lower(),
        "date": out.get("date", "period_end").strip().lower(),
        "date_format": "%d/%m/%Y" if out.get("date_format", "").strip().lower().startswith("dd") else "%Y-%m-%d",
        "decimals": None if dec == "format" else int(dec),
        "words": {k.strip().lower(): v.strip() for k, v in cp["word_columns"].items()},
        "negative_ok": {c.strip() for c in cp["negative_allowed"].get("codes", "").split(",") if c.strip()},
        "job_codes": {k.strip(): v.strip() for k, v in cp["job_codes"].items() if v.strip()},
        "extra_lines": extra,
        "rename": {k.strip(): v.strip() for k, v in cp["rename"].items() if v.strip()},
        "on_stop": cp["checks"].get("on_stop", "block").strip().lower() if cp.has_section("checks") else "block",
    }


# ---------------------------------------------------------------------------
# Plan-A-Head's generated ExcelDays.csv
# ---------------------------------------------------------------------------
TEMPLATE_HEADER = ["Reg No", "Date", "Enterprise", "Units", "Grp", "Field",
                   "O/T Hrs 1", "O/T Hrs 2", "O/T Hrs 3"] + [""] * 13
NAME_COL = 10


def read_pah_file(path):
    with open(path, newline="", encoding="cp1252", errors="replace") as f:
        rows = [r for r in csv.reader(f)]
    if not rows or not rows[0] or rows[0][0].strip() != "Reg No":
        raise RuntimeError(f"{path} doesn't look like a Plan-A-Head ExcelDays file.")
    header, body = rows[0], [r for r in rows[1:] if r and r[0].strip()]
    filled = sum(1 for r in body if len(r) > 2 and r[2].strip())
    dates = {parse_date(r[1]) for r in body if len(r) > 1}
    dates.discard(None)
    names = {}
    for r in body:
        if len(r) > NAME_COL and r[NAME_COL].strip():
            names.setdefault(r[0].strip(), r[NAME_COL].strip())
        else:
            names.setdefault(r[0].strip(), "")
    return {"header": header, "filled": filled, "rows": len(body),
            "start": min(dates) if dates else None, "end": max(dates) if dates else None,
            "names": names}


def load_template(settings, warn):
    """Return (template info or None, path of the blank template used or None)."""
    path = settings["pah_file"]
    if not path:
        warn("No Plan-A-Head file set in the settings: dates and Reg Nos were NOT checked.")
        return None, None
    if not os.path.exists(path):
        warn(f"{path} not found: dates and Reg Nos were NOT checked against Plan-A-Head. "
             "Generate the ExcelDays file in Plan-A-Head first.")
        return None, None
    info = read_pah_file(path)
    if info["filled"] == 0:
        return info, path
    backup = os.path.join(os.path.dirname(path), "ExcelDays_blank_template.csv")
    if os.path.exists(backup):
        binfo = read_pah_file(backup)
        if binfo["filled"] == 0:
            return binfo, backup
    raise RuntimeError(f"{path} has already been filled in (it isn't the blank file Plan-A-Head "
                       "generates). Generate the ExcelDays file again in Plan-A-Head, then retry.")


# ---------------------------------------------------------------------------
# Sheet parsing
# ---------------------------------------------------------------------------
def code_cells(sh, r):
    return {c: text(sh.value(r, c)) for c in CODE_COLS if CODE_RE.match(text(sh.value(r, c)))}


def is_code_header(sh, r):
    if len(code_cells(sh, r)) < 4:
        return False
    return not any(is_num(sh.value(r, c)) for c in CODE_COLS)


def word_labels(sh, r):
    for rr in (r + 1, r + 2):
        labels = {c: text(sh.value(rr, c)) for c in WORD_COLS if text(sh.value(rr, c))}
        if labels:
            return labels
    return {}


def parse_sheet(sh, settings, warn):
    """Return (entries, period) or None if the sheet has no payroll block."""
    header = next((r for r in range(min(sh.nrows, 40)) if is_code_header(sh, r)), None)
    if header is None:
        return None
    codes = code_cells(sh, header)
    labels = word_labels(sh, header)
    first = next((r for r in range(header + 1, sh.nrows)
                  if clock_of(sh.value(r, COL_CLOCK)) and text(sh.value(r, COL_NAME))), None)
    if first is None:
        return None

    op_lines = [code_cells(sh, r) for r in range(header + 1, first) if code_cells(sh, r)]
    op1 = op_lines[0] if op_lines else {}
    op2 = op_lines[1] if len(op_lines) > 1 else {}
    period = period_dates(sh, first)
    entries, warned_labels = [], set()

    def resolve(col, colcodes, collabels):
        if col in colcodes:
            code = colcodes[col]
        else:
            label = collabels.get(col, "")
            if not label:
                return None
            code = settings["words"].get(label.lower())
            if code is None:
                if label not in warned_labels:
                    warned_labels.add(label)
                    warn(f"{sh.name}: column {col_letter(col)} heading '{label}' has no code under "
                         "[word_columns] in the settings - left out.", "STOP")
                return None
        if not code:
            return None
        return settings["rename"].get(code, code)

    def take(r, colcodes, collabels, name, clock, cols=PAY_COLS, main_row=None):
        for c in cols:
            v = sh.value(r, c)
            if v is ERROR:
                warn(f"{sh.name} row {r + 1} ({name}): {col_letter(c)} shows an Excel error - left out.", "STOP")
                continue
            if not is_num(v) or v == 0:
                continue
            code = resolve(c, colcodes, collabels)
            if code is None:
                continue
            entries.append({"row": r + 1, "main_row": main_row or r + 1, "col": col_letter(c),
                            "name": name, "clock": clock, "code": code, "value": v,
                            "decimals": sh.decimals(r, c), "note": ""})

    r, skip = first, set()
    while r < sh.nrows:
        if r in skip:
            r += 1
            continue
        if r > first and SECTION_END_RE.search(text(sh.value(r, 2)) or text(sh.value(r, COL_NAME))):
            break
        if is_code_header(sh, r):
            codes = code_cells(sh, r)
            labels = word_labels(sh, r) or labels
            r += 1
            continue
        clock = clock_of(sh.value(r, COL_CLOCK))
        name = text(sh.value(r, COL_NAME))
        if not clock:
            if name and any(is_num(sh.value(r, c)) and sh.value(r, c) != 0 for c in PAY_COLS):
                warn(f"{sh.name} row {r + 1} ({name}): payroll values but no clock number - left out.")
            r += 1
            continue
        nxt = r + 1
        nxt_codes = code_cells(sh, nxt) if nxt < sh.nrows else {}
        if nxt_codes and not clock_of(sh.value(nxt, COL_CLOCK)):        # chainsaw operator: 2 lines
            line1 = dict(codes)
            line1.update(op1)
            line1.update(nxt_codes)
            take(r, line1, labels, name, clock)
            take(nxt, op2, {}, name, clock, cols=sorted(op2), main_row=r + 1)
            for c in op1:
                v = sh.value(nxt, c)
                if c not in op2 and is_num(v) and v != 0:
                    warn(f"{sh.name} row {nxt + 1} ({name}): {col_letter(c)} = {v:g} but there is no "
                         f"second-line code for {col_letter(c)} - left out.")
            skip.add(nxt)
        else:
            take(r, codes, labels, name, clock)
        r += 1
    return entries, period


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def pick_files():
    try:
        import tkinter
        from tkinter import filedialog
        root = tkinter.Tk()
        root.withdraw()
        files = filedialog.askopenfilenames(
            title="Choose the harvest workbook(s)",
            filetypes=[("Excel workbooks", "*.xls *.xlsx *.xlsm"), ("All files", "*.*")])
        root.destroy()
        return list(files)
    except Exception:
        return []


def run(paths):
    settings = load_settings()
    warnings, notes = [], []          # warnings: (level, message)

    def warn(msg, level="CHECK"):
        warnings.append((level, msg))
    entries, periods, all_sheets = [], [], []

    for path in paths:
        print(f"Reading {os.path.basename(path)} ...")
        found = 0
        book_sheets = open_workbook(path)
        all_sheets.extend(book_sheets)
        for sh in book_sheets:
            res = parse_sheet(sh, settings, warn)
            if res is None:
                continue
            found += 1
            sheet_entries, period = res
            for e in sheet_entries:
                e["sheet"], e["file"] = sh.name, os.path.basename(path)
            entries.extend(sheet_entries)
            if period[0]:
                periods.append(period)
            print(f"  {sh.name}: {len({e['clock'] for e in sheet_entries})} workers, {len(sheet_entries)} lines")
            if not sheet_entries:
                warn(f"{sh.name}: no payroll values found in CF-CS. If the workbook wasn't last saved "
                     "in Excel, open it in Excel, save it, and try again.")
        if not found:
            warn(f"{os.path.basename(path)}: no team sheet with the payroll block (codes in CK-CR) found.", "STOP")

    # --- Plan-A-Head pay period and employee list
    tmpl, tmpl_path = load_template(settings, warn)
    wb_start = min((p[0] for p in periods), default=None)
    wb_end = max((p[1] for p in periods), default=None)
    if tmpl:
        p_start, p_end = tmpl["start"], tmpl["end"]
        print(f"Plan-A-Head pay period: {dmy(p_start)} to {dmy(p_end)} ({len(tmpl['names'])} employees)")
        if wb_start and (wb_end < p_start or wb_start > p_end):
            raise RuntimeError(
                f"The workbook covers {dmy(wb_start)} to {dmy(wb_end)}, but Plan-A-Head's open pay period "
                f"is {dmy(p_start)} to {dmy(p_end)}.\n       Open the right pay period in Plan-A-Head, "
                "generate the ExcelDays file again, and retry.")
        if wb_start and abs((wb_start - p_start).days) > 3:
            warn(f"The workbook starts {dmy(wb_start)} but Plan-A-Head's pay period starts {dmy(p_start)} - "
                 "check it's the right month.")
        if wb_end and wb_end > p_end + datetime.timedelta(days=1):
            notes.append(f"Plan-A-Head's pay period ends {dmy(p_end)} but the workbook runs to {dmy(wb_end)}: "
                         f"make sure nothing was entered after {dmy(p_end)}.")

    # --- line date
    if settings["date"] == "period_end":
        if tmpl:
            line_date = tmpl["end"]
        elif wb_end:
            line_date = wb_end
            warn(f"Date taken from the workbook ({dmy(wb_end)}), not checked against Plan-A-Head's pay period.")
        else:
            raise RuntimeError("No pay period found. Generate the ExcelDays file in Plan-A-Head, "
                               "or set a fixed date in ExcelDays_settings.ini.")
    else:
        line_date = parse_date(settings["date"])
        if not line_date:
            raise RuntimeError(f"date = {settings['date']} in the settings isn't period_end or a date.")
    date_text = line_date.strftime(settings["date_format"])

    # --- job codes for days worked (CK)
    for e in entries:
        jc = settings["job_codes"].get(e["clock"])
        if jc and e["col"] == "CK" and e["code"] != jc:
            e["note"] = f"(sheet: {e['code']})"
            e["code"] = jc

    # --- extra fixed lines
    days_by_clock = {}
    for e in entries:
        if e["col"] == "CK":
            days_by_clock[e["clock"]] = days_by_clock.get(e["clock"], 0) + e["value"]
    first_entry = {}
    for e in entries:
        first_entry.setdefault(e["clock"], e)
    for clock, lines in settings["extra_lines"].items():
        base = first_entry.get(clock)
        if not base:
            notes.append(f"Extra line(s) for {clock} not added: not on this workbook.")
            continue
        for code, units in lines:
            if units.lower() == "days":
                value = days_by_clock.get(clock, 0)
            else:
                try:
                    value = float(units)
                except ValueError:
                    warn(f"[extra_lines] {clock} = {code} {units}: units must be a number or 'days' - skipped.")
                    continue
            if value:
                entries.append({**base, "col": "extra", "code": code, "value": value,
                                "decimals": 2, "note": "(extra line from settings)"})

    # --- same clock number on more than one row
    rows_per_clock = {}
    for e in entries:
        if e["col"] != "extra":
            rows_per_clock.setdefault(e["clock"], set()).add((e["file"], e["sheet"], e["main_row"]))
    names_per_clock = {}
    for e in entries:
        if e["col"] != "extra":
            names_per_clock.setdefault(e["clock"], set()).add(e["name"].strip().lower())
    for clock, rows in sorted(rows_per_clock.items()):
        if len(rows) > 1:
            where = "; ".join(f"{s} row {r}" for _, s, r in sorted(rows))
            if len(names_per_clock.get(clock, ())) > 1:
                warn(f"Clock no {clock} is used for different people ({where}) - one of them would be paid "
                     "the other's work.", "STOP")
            else:
                warn(f"Clock no {clock} is on more than one row ({where}); all rows were exported - "
                     "check that's intended.")

    # --- build lines, with the checks
    lines, left_out_reg, left_out_neg = [], {}, []
    names = tmpl["names"] if tmpl else {}
    for e in entries:
        dec = settings["decimals"] if settings["decimals"] is not None else e["decimals"]
        units = fmt_units(e["value"], dec)
        if units == "0":
            continue
        if tmpl and e["clock"] not in names:
            left_out_reg.setdefault(e["clock"], e)
            continue
        if units.startswith("-") and e["code"] not in settings["negative_ok"]:
            left_out_neg.append((e, units))
            continue
        e["units"] = units
        row = [e["clock"], date_text, e["code"], units] + [""] * 18
        row[NAME_COL] = names.get(e["clock"]) or e["name"].upper()
        lines.append(row)
    for clock, e in sorted(left_out_reg.items()):
        warn(f"{clock} ({e['name']}, {e['sheet']} row {e['main_row']}) isn't in Plan-A-Head's employee list "
             "for this pay period - all their lines were left out.")
    for e, units in left_out_neg:
        warn(f"{e['clock']} ({e['name']}, {e['sheet']} row {e['row']}): {e['code']} = {units} is negative - "
             "left out. Key it by hand if it's right.")
    # --- safety checks on the workbook itself (Workbook_Check.py)
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import Workbook_Check as WC
    period = (tmpl["start"], tmpl["end"]) if tmpl else None
    issues = WC.run_checks(all_sheets, period, names if tmpl else None, serial_to_date)
    for level, msg in warnings:
        issues.append(WC.Issue(level, "", "", msg, action_for(msg), kind="converter"))
    for m in notes:
        issues.append(WC.Issue("INFO", "", "", m, "Just check it.", kind="note"))
    stops = [i for i in issues if i.level == "STOP"]
    checks = [i for i in issues if i.level == "CHECK"]
    blocked = bool(stops) and settings["on_stop"] != "allow"
    if not lines and not blocked:
        raise RuntimeError("Nothing to write - no lines passed the checks.")

    # --- write (only when nothing blocks it)
    wb_dir = os.path.dirname(os.path.abspath(paths[0]))
    targets = []
    if not blocked:
        targets.append(os.path.join(wb_dir, f"ExcelDays {line_date:%Y-%m-%d}.csv"))
        if settings["write_to"] == "plan_a_head" and tmpl:
            pah = settings["pah_file"]
            if tmpl_path == pah:      # keep the blank file for re-runs
                shutil.copyfile(pah, os.path.join(os.path.dirname(pah), "ExcelDays_blank_template.csv"))
            targets.insert(0, pah)
        elif settings["write_to"] == "plan_a_head":
            issues.append(WC.Issue("INFO", "", "", "Plan-A-Head file not available: the CSV was only saved "
                                   "next to the workbook.", "Copy it to Plan-A-Head yourself.", kind="note"))
        header = tmpl["header"] if tmpl and len(tmpl["header"]) >= 9 else TEMPLATE_HEADER
        for t in targets:
            with open(t, "w", newline="", encoding="cp1252", errors="replace") as f:
                w = csv.writer(f, quoting=csv.QUOTE_ALL, lineterminator="\r\n")
                w.writerow(header)
                w.writerows(lines)

    # --- the check report
    report = os.path.join(wb_dir, "ExcelDays_check.xlsx")
    meta = {"workbooks": [os.path.basename(p) for p in paths], "wb_period": (wb_start, wb_end),
            "pah_period": period, "date": date_text, "lines": len(lines),
            "workers": len({r[0] for r in lines}), "targets": targets, "blocked": blocked,
            "forced": bool(stops) and not blocked}
    write_report(report, paths[0], issues, entries, meta)

    bar = "=" * 72
    print()
    print(bar)
    if blocked:
        print(f" NOT READY: {len(stops)} STOP problem(s). ExcelDays.csv was NOT written.")
        print(" Open ExcelDays_check.xlsx, fix the STOP items in the workbook, save it, and run again.")
    elif stops:
        print(f" WRITTEN ANYWAY although there are {len(stops)} STOP problem(s) (on_stop = allow).")
    elif checks:
        print(f" READY: {len(lines)} lines for {meta['workers']} workers, dated {date_text}.")
        print(f" Look at the {len(checks)} CHECK item(s) in ExcelDays_check.xlsx before importing.")
    else:
        print(f" READY: {len(lines)} lines for {meta['workers']} workers, dated {date_text}. No problems found.")
    print(bar)
    for i in (stops + checks)[:12]:
        print("  " + i.line()[:230])
    if len(stops) + len(checks) > 12:
        print(f"  ... and {len(stops) + len(checks) - 12} more in ExcelDays_check.xlsx")
    for t in targets:
        print(f"Written: {t}")
    print(f"Report:  {report}")
    return 2 if blocked else 0


ACTIONS = [
    ("no clock number", "Add the clock number in column E of the Pine row, or pay this person by hand."),
    ("isn't in Plan-A-Head's employee list", "Check the clock number. If the person is in another company "
     "or pay period, pay them by hand."),
    ("is negative - left out", "If it's right, key it by hand in Plan-A-Head; otherwise fix the sheet."),
    ("used for different people", "Correct the clock number so each person has their own."),
    ("is on more than one row", "Make sure both rows are the same person (e.g. worker and operator)."),
    ("no second-line code", "Ask payroll which code applies; key it by hand meanwhile."),
    ("Excel error", "Fix the formula error (#DIV/0!, #REF!...) in that cell and run again."),
    ("has no code under", "A heading was changed: retype it exactly, or add it to the settings."),
    ("no team sheet", "Use the harvest workbook (with the payroll block in CF-CS)."),
]


def action_for(msg):
    return next((a for k, a in ACTIONS if k in msg), "Check it and correct it if needed.")


def write_report(path, workbook_path, issues, entries, meta):
    """ExcelDays_check.xlsx: Summary, Problems (with links to the cells), Lines."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    fills = {"STOP": "FFF4B6B6", "CHECK": "FFFFE699", "INFO": "FFD9E8F6"}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 80
    ws["A1"] = "ExcelDays check"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A2"] = f"{', '.join(meta['workbooks'])} - {datetime.datetime.now():%d/%m/%Y %H:%M} - converter {VERSION}"
    n = {lv: sum(1 for i in issues if i.level == lv) for lv in ("STOP", "CHECK", "INFO")}
    if meta["blocked"]:
        status, colour = "NOT READY - fix the STOP problems, then run the converter again", "FFF4B6B6"
    elif meta["forced"]:
        status, colour = "WRITTEN ANYWAY despite STOP problems (on_stop = allow) - correct them in Plan-A-Head", "FFF4B6B6"
    elif n["CHECK"]:
        status, colour = "READY - but look at the CHECK items first", "FFFFE699"
    else:
        status, colour = "READY TO IMPORT - no problems found", "FFC6EFCE"
    ws["A4"] = status
    ws["A4"].font = Font(bold=True, size=14)
    ws["A4"].fill = PatternFill("solid", fgColor=colour)
    ws.merge_cells("A4:B4")
    rows = [("STOP problems", n["STOP"]), ("CHECK items", n["CHECK"]), ("INFO", n["INFO"]), ("", ""),
            ("Plan-A-Head pay period", f"{dmy(meta['pah_period'][0])} to {dmy(meta['pah_period'][1])}"
             if meta["pah_period"] else "not checked (no Plan-A-Head file)"),
            ("Workbook dates", f"{dmy(meta['wb_period'][0])} to {dmy(meta['wb_period'][1])}"
             if meta["wb_period"][0] else ""),
            ("Date on every line", meta["date"]),
            ("Lines / workers", f"{meta['lines']} lines for {meta['workers']} workers"),
            ("Written to", "; ".join(meta["targets"]) if meta["targets"] else "NOTHING WRITTEN"), ("", ""),
            ("STOP", "Wrong pay would go into Plan-A-Head. The CSV is only written once these are fixed."),
            ("CHECK", "Probably a mistake. Look at it; import if it's right."),
            ("INFO", "For your information."),
            ("How to use", "Go to the Problems sheet. Click a cell reference to open that cell in the workbook, "
             "fix it, save the workbook, and run the converter again.")]
    for r, (a, b) in enumerate(rows, start=6):
        ws.cell(r, 1, a).font = Font(bold=True)
        ws.cell(r, 2, b).alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        if a in fills:
            ws.cell(r, 1).fill = PatternFill("solid", fgColor=fills[a])

    ps = wb.create_sheet("Problems")
    heads = ["Level", "Team sheet", "Cell", "Worker", "Clock no", "Day", "Problem", "What to do"]
    widths = [8, 17, 14, 26, 11, 11, 70, 48]
    for c, (h, w) in enumerate(zip(heads, widths), start=1):
        ps.cell(1, c, h).font = Font(bold=True)
        ps.cell(1, c).fill = PatternFill("solid", fgColor="FFD9D9D9")
        ps.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    order = {"STOP": 0, "CHECK": 1, "INFO": 2}
    kinds = {"layout": 0, "rows": 1, "recount": 2, "people": 3, "converter": 4, "entry": 5, "target": 6,
             "missing": 7, "note": 8}
    wb_name = os.path.basename(workbook_path)
    for r, i in enumerate(sorted(issues, key=lambda x: (order[x.level], kinds.get(x.kind, 9), x.sheet)), start=2):
        vals = [i.level, i.sheet, i.cell, i.worker, i.clock, i.date.strftime("%a %d/%m") if i.date else "",
                i.problem, i.action]
        for c, v in enumerate(vals, start=1):
            cell = ps.cell(r, c, v)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        ps.cell(r, 1).fill = PatternFill("solid", fgColor=fills[i.level])
        ps.cell(r, 1).font = Font(bold=True)
        m = re.match(r"([A-Z]{1,3}\d+)", i.cell or "")
        if i.sheet and m:
            ps.cell(r, 3).hyperlink = f"{wb_name}#'{i.sheet}'!{m.group(1)}"
            ps.cell(r, 3).font = Font(color="FF0563C1", underline="single")
    ps.freeze_panes = "A2"
    ps.auto_filter.ref = f"A1:H{max(2, len(issues) + 1)}"

    ls = wb.create_sheet("Lines")
    heads = ["Reg No", "Name", "Code", "Units", "Team sheet", "Row", "From column", "Note"]
    for c, (h, w) in enumerate(zip(heads, [11, 28, 8, 10, 17, 6, 12, 26]), start=1):
        ls.cell(1, c, h).font = Font(bold=True)
        ls.cell(1, c).fill = PatternFill("solid", fgColor="FFD9D9D9")
        ls.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    r = 2
    for e in entries:
        if "units" not in e:
            continue
        for c, v in enumerate([e["clock"], e["name"], e["code"], float(e["units"]), e["sheet"], e["main_row"],
                               e["col"], e["note"]], start=1):
            ls.cell(r, c, v)
        r += 1
    ls.freeze_panes = "A2"
    if not meta["targets"]:
        ls.cell(r + 1, 1, "Nothing was written to ExcelDays.csv because of STOP problems.").font = Font(bold=True)
    for sheet in (ws, ps, ls):
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.print_title_rows = "1:1" if sheet is not ws else None
    wb.save(path)




def main(argv):
    print(f"ExcelDays Converter {VERSION}\n")
    paths = [a.strip('"') for a in argv if a.strip()]
    if not paths:
        paths = pick_files()
    if not paths:
        print("Drag an Excel workbook onto this program (or onto the .bat file) to convert it.")
        return 1
    missing = [p for p in paths if not os.path.isfile(p)]
    if missing:
        print("File not found: " + ", ".join(missing))
        return 1
    try:
        return run(paths)
    except PermissionError as e:
        print(f"\nERROR: can't write {e.filename}. Close it in Excel or Plan-A-Head and try again.")
    except ImportError as e:
        print(f"\nERROR: missing Python package ({e.name}). Run:  py -m pip install xlrd openpyxl")
    except (ValueError, RuntimeError) as e:
        print(f"\nERROR: {e}")
    except Exception as e:
        print(f"\nERROR: {e}")
        traceback.print_exc()
    return 1


if __name__ == "__main__":
    code = main(sys.argv[1:])
    if getattr(sys, "frozen", False):
        input("\nPress Enter to close...")
    sys.exit(code)
