#!/usr/bin/env python3
"""
Print From List
---------------
Makes the printable daily sheets from a simple spreadsheet ("Daily Sheet List.xlsx")
that holds only:
  Setup  - title, the Monday of week 1, weeks in the period, weeks to print,
           and the teams (number, name, code, targets)
  Roster - one row per person: team no, gang (0 = indirect staff), role
           (Worker / Operator), No, name, clock no

Drag the spreadsheet onto "Print sheets from list - drop spreadsheet here.bat"
(or this program). A PDF appears next to it: one A4 landscape page per gang per
week, plus one per team for indirect staff, each with its QR code
(e.g. T01G2W3M09 = team 1, gang 2, week 3, September).
"""

import datetime
import os
import re
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ExcelDays_Converter import open_workbook, text, is_num, serial_to_date, parse_date, DATE_COLS
from Daily_Sheets import draw_pdf, OPERATIONS

VERSION = "1.0"


def as_date(v):
    if is_num(v):
        return serial_to_date(v)
    return parse_date(text(v)) if text(v) else None


def as_int(v):
    if is_num(v) and float(v).is_integer():
        return int(v)
    t = text(v)
    return int(t) if re.fullmatch(r"\d+", t) else None


def find_sheet(sheets, name):
    for sh in sheets:
        if sh.name.strip().lower() == name:
            return sh
    raise RuntimeError(f"The spreadsheet has no '{name.title()}' sheet.")


def parse_weeks(spec, total):
    """'all' / '' -> None; '2' -> {2}; '1,3' -> {1,3}; '2-4' -> {2,3,4}."""
    spec = text(spec) if not is_num(spec) else str(int(spec))
    if not spec or spec.lower() == "all":
        return None
    weeks = set()
    for part in re.split(r"[,; ]+", spec):
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            weeks.update(range(int(m.group(1)), int(m.group(2)) + 1))
        elif part.isdigit():
            weeks.add(int(part))
        elif part:
            raise RuntimeError(f"'Weeks to print' = {spec}: use all, a week number, 1,3 or 2-4.")
    bad = sorted(w for w in weeks if not 1 <= w <= total)
    if bad:
        raise RuntimeError(f"'Weeks to print' asks for week {bad[0]}, but the period has {total} weeks.")
    return weeks


def read_setup(sh):
    s = {"title": "", "start": None, "weeks": 5, "print": None, "month": None, "teams": {}}
    team_hdr = None
    for r in range(min(sh.nrows, 200)):
        label = text(sh.value(r, 0)).lower()
        v = sh.value(r, 1)
        if label == "team no":
            team_hdr = r
            break
        if "title" in label:
            s["title"] = text(v) if not is_num(v) else str(v)
        elif "week 1" in label:
            s["start"] = as_date(v)
        elif "weeks in" in label:
            s["weeks"] = as_int(v) or 5
        elif "weeks to print" in label or "week to print" in label:
            s["print"] = v
        elif "month" in label:
            s["month"] = as_int(v)
    if not s["start"]:
        raise RuntimeError("Setup: fill in 'Week 1 starts' with a date (the Monday of week 1).")
    if s["start"].weekday() != 0:
        print(f"Note: week 1 starts on {s['start']:%A %d/%m/%Y}, not a Monday - columns follow that day.")
    if s["month"] is not None and not 1 <= s["month"] <= 12:
        raise RuntimeError("Setup: 'Period month' must be 1 to 12, or blank for automatic.")
    if team_hdr is None:
        raise RuntimeError("Setup: can't find the teams table (a row starting with 'Team no').")
    heads = {text(sh.value(team_hdr, c)).lower(): c for c in range(sh.ncols) if text(sh.value(team_hdr, c))}

    def col(word):
        return next((c for h, c in heads.items() if word in h), None)
    cn, cc = col("name"), col("code")
    tcols = {sec: col(sec.lower()) for sec in ("Pine", "Euc", "Wattle")}
    for r in range(team_hdr + 1, sh.nrows):
        no, name = as_int(sh.value(r, 0)), text(sh.value(r, cn)) if cn is not None else ""
        if no is None or not name:
            continue
        code = text(sh.value(r, cc)) if cc is not None else ""
        targets = {}
        for sec, c in tcols.items():
            v = sh.value(r, c) if c is not None else None
            if is_num(v) and v > 0:
                targets[sec] = int(v) if float(v).is_integer() else v
        s["teams"][no] = {"name": name, "code": (code or re.sub(r"[^A-Za-z]", "", name)[:3]).upper(),
                          "targets": targets}
    if not s["teams"]:
        raise RuntimeError("Setup: the teams table is empty.")
    return s


def read_roster(sh, warn):
    hdr = next((r for r in range(min(sh.nrows, 20)) if "team" in text(sh.value(r, 0)).lower()), None)
    if hdr is None:
        raise RuntimeError("Roster: can't find the header row (first column 'Team no').")
    heads = [text(sh.value(hdr, c)).lower() for c in range(sh.ncols)]

    def col(test):
        return next((i for i, h in enumerate(heads) if test(h)), None)
    c_team = 0
    c_gang = col(lambda h: "gang" in h)
    c_role = col(lambda h: "role" in h)
    c_no = col(lambda h: h in ("no", "no.", "nr", "row no"))
    c_name = col(lambda h: "name" in h)
    c_clock = col(lambda h: "clock" in h)
    if c_gang is None or c_name is None:
        raise RuntimeError("Roster: needs at least the columns Team no, Gang and Name.")
    people, unassigned = [], 0
    for r in range(hdr + 1, sh.nrows):
        name = text(sh.value(r, c_name))
        if not name:
            continue
        team, gang = as_int(sh.value(r, c_team)), as_int(sh.value(r, c_gang))
        if team is None and gang is None:
            unassigned += 1
            continue
        if team is None or gang is None:
            warn(f"Roster row {r + 1} ({name}): team or gang missing - left out.")
            continue
        role = text(sh.value(r, c_role)).lower() if c_role is not None else ""
        no = sh.value(r, c_no) if c_no is not None else None
        no = f"{int(no):02d}" if is_num(no) else text(no)
        clock = sh.value(r, c_clock) if c_clock is not None else None
        clock = str(int(clock)) if is_num(clock) and float(clock).is_integer() else text(clock)
        people.append({"row": r + 1, "team": team, "gang": gang, "operator": role.startswith("o"),
                       "no": no, "name": name, "clock": clock})
    if unassigned:
        print(f"  {unassigned} people on the Roster have no team and gang yet - not printed.")
    return people


def build_teams(setup, people, warn):
    days = [setup["start"] + datetime.timedelta(days=i) for i in range(7 * setup["weeks"])]
    dates = [(DATE_COLS[0] + i, d) for i, d in enumerate(days)]
    teams = []
    for no in sorted(setup["teams"]):
        info = setup["teams"][no]
        mine = [p for p in people if p["team"] == no]
        if not mine:
            continue
        max_gang = max((p["gang"] for p in mine), default=0)
        all_gangs = [{"workers": [], "operator": None, "first": None} for _ in range(max_gang)]
        indirects = []
        for p in mine:
            entry = (p["no"], p["name"], p["clock"])
            if p["gang"] == 0:
                indirects.append(entry)
                continue
            g = all_gangs[p["gang"] - 1]
            if p["operator"]:
                if g["operator"]:
                    warn(f"Team {no} gang {p['gang']}: more than one operator - {p['name']} printed as a worker.")
                    g["workers"].append(entry)
                else:
                    g["operator"] = entry
            else:
                g["workers"].append(entry)
        targets, gang_rows = {}, {}
        for gi in range(max_gang):
            for sec in ("Pine", "Euc", "Wattle"):
                if sec in info["targets"]:
                    targets[(gi, sec)] = [(DATE_COLS[0], info["targets"][sec])]
            if gi < 4:                     # harvest workbook layout: 4 gang blocks per section
                gang_rows.update({(gi, "Pine"): 7 + 23 * gi, (gi, "Euc"): 131 + 23 * gi,
                                  (gi, "Wattle"): 256 + 23 * gi, (gi, "Stack"): 381 + 21 * gi})
        teams.append({"no": no, "name": info["name"], "code": info["code"], "qr_month": setup["month"],
                      "gangs": [g for g in all_gangs if g["workers"] or g["operator"]],
                      "all_gangs": all_gangs, "indirects": indirects, "targets": targets,
                      "gang_rows": gang_rows, "sections": list(OPERATIONS), "dates": dates})
    unknown = sorted({p["team"] for p in people} - set(setup["teams"]))
    for t in unknown:
        warn(f"Roster has team {t}, which isn't in the Setup teams table - those people were left out.")
    return teams


def make_pdf(path):
    print(f"Reading {os.path.basename(path)} ...")
    warnings = []
    sheets = open_workbook(path)
    setup = read_setup(find_sheet(sheets, "setup"))
    people = read_roster(find_sheet(sheets, "roster"), warnings.append)
    teams = build_teams(setup, people, warnings.append)
    if not teams:
        raise RuntimeError("No one in the Roster belongs to a team in the Setup table.")
    wanted = parse_weeks(setup["print"], setup["weeks"])
    for t in teams:
        print(f"  Team {t['no']} {t['name']}: {len(t['gangs'])} gangs, "
              f"{sum(len(g['workers']) + bool(g['operator']) for g in t['gangs'])} people in gangs, "
              f"{len(t['indirects'])} indirect staff")
    stem = os.path.splitext(os.path.basename(path))[0]
    label = "all weeks" if not wanted else "week " + ",".join(str(w) for w in sorted(wanted))
    out = os.path.join(os.path.dirname(os.path.abspath(path)), f"{stem} - {label}.pdf")
    n = draw_pdf(out, setup["title"] or stem, teams, wanted)
    print(f"\nWrote {n} pages ({label}):\n  {out}")
    print("Print on A4, landscape.")
    for w in warnings:
        print("  - " + w)
    return 0


def main(argv):
    print(f"Print From List {VERSION}\n")
    paths = [a.strip('"') for a in argv if a.strip()]
    if not paths:
        try:
            import tkinter
            from tkinter import filedialog
            root = tkinter.Tk()
            root.withdraw()
            paths = list(filedialog.askopenfilenames(
                title="Choose the daily sheet list", filetypes=[("Excel", "*.xlsx *.xlsm *.xls")]))
            root.destroy()
        except Exception:
            paths = []
    if not paths:
        print("Drag the daily sheet list (e.g. Daily Sheet List.xlsx) onto this program or the .bat file.")
        return 1
    rc = 0
    for p in paths:
        try:
            rc |= make_pdf(p)
        except PermissionError as e:
            print(f"\nERROR: can't write {e.filename}. Close the PDF and try again.")
            rc = 1
        except ImportError as e:
            print(f"\nERROR: missing Python package ({e.name}). Run:  py -m pip install xlrd openpyxl reportlab")
            rc = 1
        except (RuntimeError, ValueError) as e:
            print(f"\nERROR: {e}")
            rc = 1
        except Exception as e:
            print(f"\nERROR: {e}")
            traceback.print_exc()
            rc = 1
    return rc


if __name__ == "__main__":
    code = main(sys.argv[1:])
    if getattr(sys, "frozen", False):
        input("\nPress Enter to close...")
    sys.exit(code)
