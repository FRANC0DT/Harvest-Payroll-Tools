"""
Workbook_Check - safety checks on the harvest workbook before ExcelDays.csv is made.

Three levels:
  STOP  - would put wrong pay into Plan-A-Head. ExcelDays.csv is NOT written until fixed.
  CHECK - probably a mistake; look at it, then import if it's right.
  INFO  - for your information.

What is checked (sheets with the JEOM harvest layout only):
  1. Layout   - headers, section rows, payroll codes and dates are where they should be
                (catches inserted/deleted rows or columns and overwritten headers).
  2. Rows     - every section row still belongs to the same worker as the Pine row
                (catches moved/sorted rows and overwritten name/clock formulas).
  3. Entries  - every daily cell holds an allowed code or a sensible output
                (catches typos, misreads, 0 for O, values without /target, extra digits,
                entries outside the pay period, on Sundays, twice on one day, on empty rows).
  4. Recount  - the payroll totals (CF-CS) are recounted from the daily cells and compared
                (catches overwritten or deleted formulas and anything the workbook misses).
  5. People   - the workbook name for each clock number matches Plan-A-Head's name.
"""
import difflib
import re

STOP, CHECK, INFO = "STOP", "CHECK", "INFO"

# ---- expected layout (JEOM harvest workbook) --------------------------------------
CNO_ROWS = [5, 102, 129, 226, 254, 351, 379, 468]           # 'C.NO' in column E (1-based rows)
SECTION_WORDS = {5: "PINE", 129: "EUCALYPTUS", 254: "WATTLE", 379: "SPECIES"}
ROW3_CODES = ["A2", "HP1", "HP2", "HP3", "A3", "A4", "A5", "BL"]        # CK3..CR3
ROW4_WORDS = {83: "Abs", 84: "Perm", 85: "L", 86: "SL", 87: "PH", 96: "Off"}   # CF4..CJ4, CS4
PINE_FUEL_ROWS = [29, 52, 75, 98]
IND_CODES = ["S2", "S8", "S5", "S6", "S7", "S10"]                      # INDIRECTS codes, CK100..CP100

# 0-based helpers
COL_NO, COL_NAME, COL_CLOCK = 1, 3, 4
DAY0, NDAYS = 5, 35                       # F .. AN
PINE_FIRST, GANG_STEP, GANGS, SLOTS = 7, 23, 4, 20    # Pine gang g worker k -> row 7 + 23g + k (0-based)
SEC_OFF = {"Pine": 0, "Euc": 124, "Wattle": 249}
STACK_FIRST, STACK_STEP = 381, 21         # Stack gang g worker k -> row 381 + 21g + k (0-based)
IND_PINE = range(102, 109)                # 0-based rows 103..109 (Excel) under the Pine INDIRECTS header
IND_OFF = [0, 124, 249, 366]              # Pine, Euc, Wattle, Stack indirect rows
WEEK_TARGET_COLS = [5, 13, 19, 26, 33]    # F, N, T, AA, AH
WEEK_RANGES = [(5, 10), (12, 17), (19, 24), (26, 31), (33, 38)]   # Mon-Sat columns the workbook totals
USUAL_TARGET = {"Pine": 20, "Euc": 180, "Wattle": 110}

CODES_WORK = {"O", "P", "A", "SL", "L", "PH", "DR", "DE"}
UNPAID = {"O", "P", "A"}                  # Plan-A-Head 'To pay = N' codes
CODES_STACK = CODES_WORK | {"BA", "DH", "LO"}
CODES_IND = {"O", "P", "A", "SL", "L", "PH", "DR"}
SUGGEST = {"0": "O (off)", "5L": "SL", "S1": "SL", "51": "SL", "S": "SL", "OR": "DR", "D": "DR",
           "F": "P", "4": "A", "FRL": "L (leave) or P", "SICK": "SL", "OFF": "O", "AP": "A or P"}

PAY_COLS = {"A": 83, "P": 84, "L": 85, "SL": 86, "PH": 87, "DAYS": 88, "HP1": 89, "HP2": 90,
            "HP3": 91, "O": 96}
COL_LETTERS = {83: "CF", 84: "CG", 85: "CH", 86: "CI", 87: "CJ", 88: "CK", 89: "CL", 90: "CM",
               91: "CN", 96: "CS"}
PAY_NAMES = {"A": "absent days", "P": "permission days", "L": "leave days", "SL": "sick days",
             "PH": "public holidays", "DAYS": "days worked", "HP1": "Pine production (HP1)",
             "HP2": "Euc production (HP2)", "HP3": "Wattle production (HP3)", "O": "off days"}


def col_letter(c):
    s, c = "", c + 1
    while c:
        c, m = divmod(c - 1, 26)
        s = chr(65 + m) + s
    return s


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def txt(v):
    return v.strip() if isinstance(v, str) else ""


class Issue:
    def __init__(self, level, sheet, cell, problem, action, worker="", clock="", date=None, kind=""):
        self.level, self.sheet, self.cell = level, sheet, cell
        self.problem, self.action = problem, action
        self.worker, self.clock, self.date, self.kind = worker, clock, date, kind

    def line(self):
        where = f"{self.sheet} {self.cell}".strip()
        who = f" ({self.worker})" if self.worker else ""
        return f"[{self.level}] {where}{who}: {self.problem} -> {self.action}"


def _tokens(s):
    s = re.sub(r"\(.*?\)", " ", s or "")
    return re.sub(r"[^A-Za-z ]", " ", s).upper().split()


def names_match(a, b):
    """Same surname (allowing a spelling slip) and the same initials for the other names,
    in any order - 'Zulu F. Hlengiwe' matches 'ZULU FAKZILE H'."""
    ta, tb = _tokens(a), _tokens(b)
    if not ta or not tb:
        return True
    if difflib.SequenceMatcher(None, ta[0], tb[0]).ratio() < 0.8:
        return False
    ia, ib = {t[0] for t in ta[1:]}, {t[0] for t in tb[1:]}
    return not ia or not ib or ia <= ib or ib <= ia


# ---- the checks -------------------------------------------------------------------------
def is_harvest_sheet(sh):
    """Recognise a team sheet even when rows/columns were inserted or deleted, so the layout
    check can report the damage instead of the sheet being skipped."""
    if sh.nrows < 300:
        return False
    for r in range(min(sh.nrows, 15)):
        for c in range(0, 12):
            if txt(sh.value(r, c)).upper() in ("C.NO", "NAME & SURNAME"):
                return True
        if sum(1 for c in range(70, 110) if txt(sh.value(r, c)) in ROW3_CODES) >= 4:
            return True
    return False


def check_layout(sh, add):
    ok = True
    for r in CNO_ROWS:
        if txt(sh.value(r - 1, COL_CLOCK)).upper() != "C.NO":
            found = next((rr + 1 for rr in range(max(0, r - 12), min(sh.nrows, r + 12))
                          if txt(sh.value(rr, COL_CLOCK)).upper() == "C.NO" and rr + 1 not in CNO_ROWS), None)
            hint = (f" It is now at row {found}, so {abs(found - r)} row(s) were "
                    f"{'inserted' if found > r else 'deleted'} above it." if found else "")
            add(STOP, f"E{r}", f"The section header 'C.NO' should be in row {r}.{hint}",
                "Undo the inserted/deleted rows (or start again from a clean copy of the workbook).", kind="layout")
            ok = False
            break
    for r, word in SECTION_WORDS.items():
        if ok and word not in txt(sh.value(r - 1, COL_NAME)).upper():
            add(CHECK, f"D{r}", f"The section title in row {r} should contain '{word}' but reads "
                f"'{txt(sh.value(r - 1, COL_NAME))}'.", "Check the section title wasn't overwritten.", kind="layout")
    got = [txt(sh.value(2, c)) for c in range(88, 96)]
    if got != ROW3_CODES:
        bad = next(i for i, (g, e) in enumerate(zip(got, ROW3_CODES)) if g != e)
        add(STOP, f"{col_letter(88 + bad)}3",
            f"The Plan-A-Head codes in row 3 (CK3:CR3) should read {' '.join(ROW3_CODES)} but read "
            f"{' '.join(g or '(blank)' for g in got)}. A column was inserted/deleted or a code was changed.",
            "Undo the column change or retype the code exactly; the converter uses these codes.", kind="layout")
        ok = False
    got = [txt(sh.value(99, c)) for c in range(88, 94)]
    if got != IND_CODES:
        add(STOP, "CK100", f"The INDIRECTS codes in CK100:CP100 should read {' '.join(IND_CODES)} but read "
            f"{' '.join(g or '(blank)' for g in got)} - indirect staff would be paid under the wrong codes.",
            "Retype the codes exactly (or undo the row/column change).", kind="layout")
        ok = False
    for c, word in ROW4_WORDS.items():
        if txt(sh.value(3, c)) != word:
            add(STOP, f"{col_letter(c)}4", f"The heading in {col_letter(c)}4 should be '{word}' but reads "
                f"'{txt(sh.value(3, c)) or '(blank)'}'.", "Retype the heading exactly as it was.", kind="layout")
            ok = False
    for r in PINE_FUEL_ROWS:
        if "fuel" not in txt(sh.value(r - 1, COL_CLOCK)).lower():
            add(STOP, f"E{r}", f"Row {r} should be the chainsaw operator's 'Fuel use' row.",
                "Rows were inserted or deleted inside the Pine gangs - undo that.", kind="layout")
            ok = False
            break
    dates = []
    for i in range(NDAYS):
        v = sh.value(3, DAY0 + i)
        dates.append(v if is_num(v) and 20000 < v < 80000 else None)
    if dates[0] is None or any(d is None or d != dates[0] + i for i, d in enumerate(dates)):
        bad = next((i for i, d in enumerate(dates) if d is None or d != (dates[0] or 0) + i), 0)
        add(STOP, f"{col_letter(DAY0 + bad)}4",
            "The dates in row 4 (F4:AN4) must be 35 days in a row starting with a date in F4. "
            f"{col_letter(DAY0 + bad)}4 breaks the sequence.",
            "Put the first Monday of the period as a date in F4 and don't insert/delete day columns.", kind="layout")
        ok = False
    return ok, dates


def run_checks(sheets, period=None, pah_names=None, serial_to_date=None):
    """sheets: reader objects with .name, .nrows, .value(r, c) (0-based). period: (start, end) dates.
    pah_names: {reg no: name}. Returns a list of Issue."""
    issues = []
    for sh in sheets:
        if not is_harvest_sheet(sh):
            continue

        def add(level, cell, problem, action, worker="", clock="", date=None, kind=""):
            issues.append(Issue(level, sh.name, cell, problem, action, worker, clock, date, kind))

        ok, serials = check_layout(sh, add)
        if not ok:
            continue
        dates = [serial_to_date(s) for s in serials]
        _check_sheet(sh, dates, period, pah_names, add)
    return issues


def _check_sheet(sh, dates, period, pah_names, add):
    V = sh.value

    def day_txt(i):
        return dates[i].strftime("%a %d/%m")

    def in_period(i):
        return not period or period[0] <= dates[i] <= period[1]

    # ---- the people: gang workers, operators, indirect staff -----------------------------
    people = []         # dict(kind, name, clock, rows{section: row}, pay_row)
    for g in range(GANGS):
        for k in range(SLOTS):
            r = PINE_FIRST + GANG_STEP * g + k
            rows = {s: r + off for s, off in SEC_OFF.items()}
            rows["Stack"] = STACK_FIRST + STACK_STEP * g + k
            people.append({"kind": "worker", "gang": g, "slot": k, "rows": rows, "pay_row": r,
                           "name": txt(V(r, COL_NAME)), "clock": txt(V(r, COL_CLOCK)) or
                           (str(int(V(r, COL_CLOCK))) if is_num(V(r, COL_CLOCK)) and V(r, COL_CLOCK) else "")})
        r = PINE_FIRST + GANG_STEP * g + SLOTS            # operator row
        people.append({"kind": "operator", "gang": g, "rows": {s: r + off for s, off in SEC_OFF.items()},
                       "pay_row": r, "name": txt(V(r, COL_NAME)), "clock": txt(V(r, COL_CLOCK)),
                       "fuel": {s: r + 1 + off for s, off in SEC_OFF.items()}})
    for r in IND_PINE:
        if not re.fullmatch(r"\d{1,2}", txt(V(r, COL_NO))):
            continue
        rows = dict(zip(["Pine", "Euc", "Wattle", "Stack"], [r + o for o in IND_OFF]))
        people.append({"kind": "indirect", "rows": rows, "pay_row": r, "name": txt(V(r, COL_NAME)),
                       "clock": txt(V(r, COL_CLOCK))})

    # ---- 2. rows still belong to the same person ----------------------------------------
    for p in people:
        if not (p["name"] or p["clock"]):
            for sec, r in p["rows"].items():
                if sec == "Pine":
                    continue
                n2, c2 = txt(V(r, COL_NAME)), txt(V(r, COL_CLOCK))
                if n2 or c2:
                    add(STOP, f"D{r + 1}:E{r + 1}",
                        f"The {sec} row {r + 1} shows '{n2} {c2}' but its Pine row {p['pay_row'] + 1} is empty. "
                        "A row was moved or deleted, so this person's pay is lost or goes to someone else.",
                        f"Undo the move (the Pine row {p['pay_row'] + 1} must hold the name and clock number).",
                        n2, c2, kind="rows")
            continue
        for sec, r in p["rows"].items():
            if sec == "Pine" and p["kind"] != "indirect":
                continue
            if sec == "Pine" and p["kind"] == "indirect":
                continue
            n2, c2 = txt(V(r, COL_NAME)), txt(V(r, COL_CLOCK))
            if not (n2 or c2):
                continue
            if (c2 and p["clock"] and c2 != p["clock"]) or (n2 and p["name"] and n2 != p["name"]):
                add(STOP, f"D{r + 1}:E{r + 1}",
                    f"The {sec} row {r + 1} shows '{n2} {c2}' but the Pine row {p['pay_row'] + 1} is "
                    f"'{p['name']} {p['clock']}'. Rows were moved/sorted or the name formula (=D{p['pay_row'] + 1}) "
                    "was overwritten, so entries would be paid to the wrong person.",
                    f"Undo the move, or put back =D{p['pay_row'] + 1} and =E{p['pay_row'] + 1} in this row.",
                    p["name"], p["clock"], kind="rows")

    # ---- an empty row in the middle of a gang (row moved, deleted or overwritten) ------------
    for g in range(GANGS):
        filled = [bool(p["name"] or p["clock"]) for p in people if p["kind"] == "worker" and p["gang"] == g]
        for k in range(1, SLOTS - 1):
            if not filled[k] and any(filled[:k]) and any(filled[k + 1:]):
                r = PINE_FIRST + GANG_STEP * g + k
                add(CHECK, f"D{r + 1}:E{r + 1}",
                    f"Row {r + 1} in gang {g + 1} is empty while the rows above and below are filled in.",
                    "If someone left, fine. Otherwise a row was moved, deleted or overwritten - check that "
                    "nobody is missing from the gang.", kind="rows")

    # ---- 3. daily entries -------------------------------------------------------------------
    per_day = {}            # (person idx, day) -> [(section, cell)]
    outside_unpaid = {}     # day -> cells with O/P/A outside the pay period
    gang_day = {}           # (gang, day) -> count of entries (workers)
    for pi, p in enumerate(people):
        named = bool(p["name"] or p["clock"])
        sections = p["rows"].items()
        for sec, r in sections:
            for i in range(NDAYS):
                v = V(r, DAY0 + i)
                if v is None or (isinstance(v, str) and not v.strip() and v == ""):
                    continue
                cell = f"{col_letter(DAY0 + i)}{r + 1}"
                who = dict(worker=p["name"], clock=p["clock"], date=dates[i])
                if isinstance(v, str) and not v.strip():
                    add(CHECK, cell, f"{day_txt(i)}: the cell holds only spaces.", "Clear the cell.", kind="entry", **who)
                    continue
                if p["kind"] == "operator" and is_num(v) and v == 0:
                    continue        # operator production formula on an idle day
                if not named:
                    add(STOP, cell, f"{day_txt(i)}: '{v}' is entered on an empty row (no worker name/clock).",
                        "Move it to the right worker's row, or delete it.", kind="entry", date=dates[i])
                    continue
                per_day.setdefault((pi, i), []).append((sec, cell))
                if p["kind"] == "worker":
                    gang_day[(p["gang"], i)] = gang_day.get((p["gang"], i), 0) + 1
                if not in_period(i):
                    if isinstance(v, str) and v.strip().upper() in UNPAID:
                        outside_unpaid.setdefault(i, []).append(cell)
                    else:
                        add(STOP, cell, f"{day_txt(i)} is outside Plan-A-Head's pay period "
                            f"({period[0]:%d/%m}-{period[1]:%d/%m}) but '{v}' is entered and will be paid in this period.",
                            "Delete it here (it belongs to the next/previous pay period).", kind="entry", **who)
                    continue
                _check_value(p, sec, i, v, cell, who, V, dates, add)
        if p["kind"] == "operator":
            for sec, r in p["fuel"].items():
                for i in range(NDAYS):
                    v = V(r, DAY0 + i)
                    if v is None:
                        continue
                    cell = f"{col_letter(DAY0 + i)}{r + 1}"
                    if not is_num(v):
                        add(STOP, cell, f"Fuel on {day_txt(i)} is '{v}', not a number.", "Type litres only, e.g. 5.7.",
                            p["name"], p["clock"], dates[i], "entry")
                    elif v > 15:
                        add(CHECK, cell, f"Fuel on {day_txt(i)} is {v:g} litres - unusually high (5.7 read as 57?).",
                            "Check the paper sheet.", p["name"], p["clock"], dates[i], "entry")

    for i, cells in outside_unpaid.items():
        add(INFO, cells[0], f"{day_txt(i)} is outside Plan-A-Head's pay period; {len(cells)} unpaid code(s) "
            "(O/P/A) entered that day are counted in the Off/Perm/Abs days.",
            "No pay effect. Delete them if Plan-A-Head's day counts must match exactly.", date=dates[i], kind="entry")

    # two entries on one day
    for (pi, i), where in per_day.items():
        if len(where) > 1 and in_period(i):
            p = people[pi]
            add(STOP, " & ".join(c for _, c in where),
                f"{day_txt(i)}: {p['name']} has entries in {len(where)} sections "
                f"({', '.join(s for s, _ in where)}) on the same day, so the day is counted twice.",
                "Keep only the section the person worked in that day.", p["name"], p["clock"], dates[i], "entry")

    # missed days / pages
    period_days = [i for i in range(NDAYS) if in_period(i) and (not period or dates[i] <= period[1])]
    if period:
        period_days = [i for i in period_days if dates[i] <= period[1]]
    else:
        last = max((i for (_, i) in per_day), default=-1)
        period_days = [i for i in range(last + 1)]
    for g in range(GANGS):
        active = [i for i in period_days if gang_day.get((g, i))]
        if not active:
            continue
        empty = [i for i in period_days if not gang_day.get((g, i))]
        if empty:
            add(CHECK, f"{col_letter(DAY0 + empty[0])}{PINE_FIRST + GANG_STEP * g + 1}",
                f"Gang {g + 1}: nobody has an entry on {len(empty)} day(s): "
                f"{', '.join(day_txt(i) for i in empty[:8])}{' ...' if len(empty) > 8 else ''} "
                "(other days are filled in).",
                "Was a page or a day column missed? Fill in each day (O if it was an off day). "
                "Ignore if the gang didn't work those days.", date=dates[empty[0]], kind="missing")
    for pi, p in enumerate(people):
        if p["kind"] != "worker" or not (p["name"] or p["clock"]):
            continue
        mine = [i for i in period_days if (pi, i) in per_day]
        if not mine:
            continue
        missed = [i for i in period_days if (pi, i) not in per_day and gang_day.get((p["gang"], i))]
        if missed:
            add(CHECK, f"row {p['pay_row'] + 1}",
                f"{len(missed)} day(s) with no entry: {', '.join(day_txt(i) for i in missed[:7])}"
                f"{' ...' if len(missed) > 7 else ''}.",
                "Fill in each day (output or a code). Blank days aren't paid or counted.",
                p["name"], p["clock"], kind="missing")

    # ---- far from the rest of the gang that day (misread digits that still look normal) -------
    for g in range(GANGS):
        for sec, off in SEC_OFF.items():
            for i in range(NDAYS):
                cells = []
                for k in range(SLOTS):
                    r = PINE_FIRST + GANG_STEP * g + k + off
                    x = V(r, DAY0 + i)
                    if is_num(x) and x > 0:
                        cells.append((x, r, k))
                if len(cells) < 4:
                    continue
                med = sorted(x for x, _, _ in cells)[len(cells) // 2]
                for x, r, k in cells:
                    if 0.2 <= x <= 1.6 and (x < 0.4 * med or x > 1.8 * med):
                        nm = txt(V(PINE_FIRST + GANG_STEP * g + k, COL_NAME))
                        add(CHECK, f"{col_letter(DAY0 + i)}{r + 1}",
                            f"{day_txt(i)}: {x:.2f} of target, while the rest of gang {g + 1} ({sec}) did about "
                            f"{med:.2f} - a misread or mistyped digit (8 read as 3, 1 as 7)?",
                            "Check the paper sheet.", nm, txt(V(PINE_FIRST + GANG_STEP * g + k, COL_CLOCK)),
                            dates[i], "entry")

    # ---- the same page entered twice (wrong week / wrong gang) --------------------------------
    sigs = {}
    for g in range(GANGS):
        for sec, off in SEC_OFF.items():
            for w, (a, b) in enumerate(WEEK_RANGES):
                vals = tuple(tuple(V(PINE_FIRST + GANG_STEP * g + k + off, c) for c in range(a, b + 1))
                             for k in range(SLOTS) if txt(V(PINE_FIRST + GANG_STEP * g + k, COL_NAME)))
                nums = sum(1 for row in vals for x in row if is_num(x) and x > 0)
                if nums >= 5:
                    sigs.setdefault(vals, []).append((g, sec, w))
    for found in sigs.values():
        if len(found) > 1:
            desc = " and ".join(f"gang {g + 1} {sec} week {w + 1}" for g, sec, w in found)
            add(CHECK, f"row {PINE_FIRST + GANG_STEP * found[0][0] + 1}",
                f"{desc} have exactly the same entries - was one page typed (or read) twice?",
                "Compare with the paper sheets.", kind="entry")

    # ---- 4. recount the payroll totals -----------------------------------------------------
    for p in people:
        if not (p["name"] or p["clock"]):
            continue
        r0 = p["pay_row"]
        counts = {k: 0 for k in ("A", "P", "L", "SL", "PH", "O")}
        days, prod = 0, {"Pine": 0.0, "Euc": 0.0, "Wattle": 0.0}
        for sec, r in p["rows"].items():
            for i in range(NDAYS):
                v = V(r, DAY0 + i)
                if isinstance(v, str):
                    t = v.upper() if v == v.strip() else None       # Excel COUNTIF ignores case, not spaces
                    if t in counts:
                        counts[t] += 1
                    if p["kind"] == "indirect":
                        days += t == "DR"
                    elif sec != "Stack":
                        days += t in ("DR", "DE")
                elif is_num(v) and v > 0:
                    if p["kind"] == "indirect":
                        days += v
                    elif sec != "Stack":
                        days += 1
            if p["kind"] == "worker" and sec in prod:
                trow = PINE_FIRST - 1 + GANG_STEP * p["gang"] + SEC_OFF[sec]
                for w, (a, b) in enumerate(WEEK_RANGES):
                    t = V(trow, WEEK_TARGET_COLS[w])
                    t = t if is_num(t) else 0
                    vals = [V(r, c) for c in range(a, b + 1)]
                    pos = [x for x in vals if is_num(x) and x > 0]
                    prod[sec] += t * (sum(pos) - len(pos))
        expect = dict(counts)
        if p["kind"] != "operator":
            expect["DAYS"] = days
        if p["kind"] == "worker":
            expect.update({"HP1": prod["Pine"], "HP2": prod["Euc"], "HP3": prod["Wattle"]})
        for key, val in expect.items():
            c = PAY_COLS[key]
            got = V(r0, c)
            got = got if is_num(got) else 0
            tol = 0.6 if key.startswith("HP") else 0.01
            if abs(got - val) > tol:
                add(STOP, f"{COL_LETTERS[c]}{r0 + 1}",
                    f"The payroll total for {PAY_NAMES[key]} shows {got:g}, but the daily entries add up to "
                    f"{round(val, 2):g}. The formula in {COL_LETTERS[c]}{r0 + 1} was probably overwritten or "
                    "deleted, or rows/columns were moved.",
                    f"Copy the formula into {COL_LETTERS[c]}{r0 + 1} from the row above/below, then save and run again.",
                    p["name"], p["clock"], kind="recount")

    # ---- target cells used by the production totals ---------------------------------------
    for g in range(GANGS):
        for sec, off in SEC_OFF.items():
            trow = PINE_FIRST - 1 + GANG_STEP * g + off
            for w, (a, b) in enumerate(WEEK_RANGES):
                used = any(is_num(V(PINE_FIRST + GANG_STEP * g + k + off, c)) and V(PINE_FIRST + GANG_STEP * g + k + off, c) > 0
                           for k in range(SLOTS) for c in range(a, b + 1))
                if not used:
                    continue
                t = V(trow, WEEK_TARGET_COLS[w])
                cell = f"{col_letter(WEEK_TARGET_COLS[w])}{trow + 1}"
                if not is_num(t) or t <= 0:
                    add(STOP, cell, f"Gang {g + 1} {sec}: week {w + 1} has output entered but no target in {cell}, "
                        "so production is worked out against 0.",
                        f"Type the target ({USUAL_TARGET[sec]}) in {cell}.", kind="target")
                elif t != USUAL_TARGET[sec]:
                    add(CHECK, cell, f"Gang {g + 1} {sec}: week {w + 1} target is {t:g} (usually {USUAL_TARGET[sec]}).",
                        "Check the target is right.", kind="target")

    # ---- 5. names against Plan-A-Head --------------------------------------------------------
    if pah_names:
        for p in people:
            if p["clock"] and p["clock"] in pah_names and p["name"] and not names_match(p["name"], pah_names[p["clock"]]):
                add(STOP, f"D{p['pay_row'] + 1}:E{p['pay_row'] + 1}",
                    f"Clock no {p['clock']} is '{pah_names[p['clock']]}' in Plan-A-Head, but this row says "
                    f"'{p['name']}'. The wrong person would be paid.",
                    "Correct the clock number (or the name) in the Pine row.", p["name"], p["clock"], kind="people")


def _check_value(p, sec, i, v, cell, who, V, dates, add):
    kind = p["kind"]
    sunday = dates[i].weekday() == 6
    day = dates[i].strftime("%a %d/%m")
    if isinstance(v, str):
        t = v
        if t != t.strip():
            add(STOP, cell, f"{day}: '{t}' has a space before/after it, so the workbook doesn't count it.",
                f"Retype it as {t.strip()}.", kind="entry", **who)
            return
        allowed = CODES_IND if kind == "indirect" else (CODES_STACK if sec == "Stack" else CODES_WORK)
        if t.upper() not in allowed:
            hint = SUGGEST.get(t.upper())
            if re.fullmatch(r"=?\s*\d+\s*/\s*\d+", t) or re.fullmatch(r"\d+([.,]\d+)?", t):
                problem = f"{day}: '{t}' was typed as text, so it isn't counted."
                action = "Retype it as a formula, e.g. =141/180 (start with =)."
            elif not hint and re.fullmatch(r"[A-Za-z][A-Za-z .'-]{3,}", t):
                add(CHECK, cell, f"{day}: '{t}' looks like a note. The workbook ignores it, so this day isn't "
                    "counted or paid.", "If the person worked or was on leave, enter the output or a code; "
                    "put notes in a cell comment.", kind="entry", **who)
                return
            else:
                problem = f"{day}: '{t}' isn't a code the workbook counts" + (f" - did you mean {hint}?" if hint else ".")
                action = "Use one of: " + " ".join(sorted(allowed)) + ", or the output as =number/target."
            add(STOP, cell, problem, action, kind="entry", **who)
        return
    if not is_num(v):
        return
    if kind == "indirect":
        if v != 1:
            add(STOP, cell, f"{day}: {v:g} entered for indirect staff - every number counts as that many days.",
                "Use DR (or 1) for a day worked.", kind="entry", **who)
        return
    if kind == "operator":
        if v < 0:
            add(STOP, cell, f"{day}: negative value {v:g} in the operator's row.", "Check the entry.", kind="entry", **who)
        return
    if v <= 0:
        add(STOP, cell, f"{day}: {v:g} entered - the workbook ignores 0 and negative values."
            + (" Did you mean O (off)?" if v == 0 else ""), "Enter the output (=number/target) or a code.",
            kind="entry", **who)
        return
    if sec != "Stack" and sunday:
        add(STOP, cell, f"{day} is a Sunday: output entered on a Sunday counts as a day worked but its "
            "production isn't added.", "Check the date column; move it to the right day.", kind="entry", **who)
        return
    tgt = None
    if sec in SEC_OFF:
        w = next((n for n, (a, b) in enumerate(WEEK_RANGES) if a <= DAY0 + i <= b), None)
        if w is not None:
            trow = PINE_FIRST - 1 + GANG_STEP * p["gang"] + SEC_OFF[sec]
            t = V(trow, WEEK_TARGET_COLS[w])
            tgt = t if is_num(t) and t > 0 else None
    shown = f" (= {v * tgt:.0f} against a target of {tgt:g})" if tgt else ""
    if v > 2.0:
        add(STOP, cell, f"{day}: {v:.2f} times the target{shown} - far too high. "
            "Typical causes: an extra digit (1410 instead of 141), the target left out (141 instead of =141/180) "
            "or a misread digit.", "Check the paper sheet and retype as =number/target.", kind="entry", **who)
    elif v > 1.6:
        add(CHECK, cell, f"{day}: {v:.2f} times the target{shown} - unusually high.",
            "Check the paper sheet (misread 1/7, 3/8?).", kind="entry", **who)
    elif v < 0.2:
        add(CHECK, cell, f"{day}: only {v:.2f} times the target{shown} - unusually low.",
            "Check for a dropped digit (14 instead of 141) or a wrong target (/1800).", kind="entry", **who)
