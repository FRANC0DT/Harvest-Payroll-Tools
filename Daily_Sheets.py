#!/usr/bin/env python3
"""
Daily Sheets
------------
Drag a harvest workbook (e.g. "251012 JEOM TJ Harv (09) Sep 26.xls") onto this
program (or onto "Print daily sheets - drop workbook here.bat"). It makes a PDF
next to the workbook with one A4 page per gang per week:

  - names, clock numbers and row numbers in the same order as the Excel grid
  - the 7 dates of the week, the gang's targets, the chainsaw operator and fuel row
  - boxes for the number done each day (or an attendance code), compartment,
    operation, notes and the supervisor's initials
  - a page for each team's indirect staff
  - corner marks and a QR code on every page, so scanned sheets can later be
    read automatically

Print the PDF on A4 (landscape), one week at a time.
"""

import datetime
import os
import re
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ExcelDays_Converter import open_workbook, text, clock_of, is_num, serial_to_date, DATE_COLS

VERSION = "1.2"

COL_NO, COL_SEX, COL_NAME, COL_CLOCK = 1, 2, 3, 4      # B C D E

# the codes the harvest workbook counts (see its Abs/Perm/SL/L/Work days/PH/Off columns)
CODES = [("O", "Off"), ("P", "Permission"), ("A", "Absent"), ("SL", "Sick leave"),
         ("L", "Leave"), ("PH", "Public holiday"), ("DR", "Day rate"), ("DE", "Depot")]
STACK_CODES = "Stack only:  BA Bark   DH D/Handle   LO Loader"
OPERATIONS = ["Pine", "Euc", "Wattle", "Stack"]


# ---------------------------------------------------------------------------
# Reading the workbook layout
# ---------------------------------------------------------------------------
def section_label(title):
    t = title.upper()
    if "PINE" in t:
        return "Pine"
    if "EUC" in t:
        return "Euc"
    if "WATTLE" in t or "MEA" in t:
        return "Wattle"
    if "SPECIES" in t or "STACK" in t:
        return "Stack"
    return title.split()[0].title()


def find_dates(sh):
    """[(col, date)] from the daily date header row (row 4)."""
    for r in range(0, 40):
        cells = [(c, sh.value(r, c)) for c in DATE_COLS]
        cells = [(c, serial_to_date(v)) for c, v in cells if is_num(v) and 20000 < v < 80000]
        if len(cells) >= 5:
            return cells
    return []


def read_team(sh):
    """Gangs, indirect staff and per-section targets of one team sheet, or None."""
    headers = [r for r in range(min(sh.nrows, 600)) if text(sh.value(r, COL_CLOCK)).upper() == "C.NO"]
    if not headers:
        return None
    pine = headers[0]
    sections = [(r, section_label(text(sh.value(r, COL_NAME)))) for r in headers
                if "INDIRECT" not in text(sh.value(r, COL_NAME)).upper()]
    ind_hdr = next((r for r in headers if r > pine and "INDIRECT" in text(sh.value(r, COL_NAME)).upper()), None)
    stop = ind_hdr if ind_hdr else min(sh.nrows, pine + 120)

    gangs, current = [], {"workers": [], "operator": None, "first": None}
    r = pine + 1
    while r < stop:
        label = text(sh.value(r, COL_NO))
        name = text(sh.value(r, COL_NAME))
        clock = clock_of(sh.value(r, COL_CLOCK))
        nxt_e = text(sh.value(r + 1, COL_CLOCK)).lower()
        if "fuel" in nxt_e:                              # chainsaw operator row, then fuel row
            if name or clock:
                current["operator"] = (label, name, clock)
            gangs.append(current)
            current = {"workers": [], "operator": None, "first": None}
            r += 2
            continue
        if re.fullmatch(r"\d{1,2}", label):
            if current["first"] is None:
                current["first"] = r
            if name or clock:
                current["workers"].append((label, name, clock))
        r += 1
    if current["workers"]:
        gangs.append(current)

    indirects = []
    if ind_hdr:
        r = ind_hdr + 1
        while r < sh.nrows and r < ind_hdr + 30:
            t = text(sh.value(r, COL_NAME)) or text(sh.value(r, 2))
            if re.search(r"HARVESTING|OPERATION", t, re.I):
                break
            name, clock = text(sh.value(r, COL_NAME)), clock_of(sh.value(r, COL_CLOCK))
            if name and re.fullmatch(r"\d{1,2}", text(sh.value(r, COL_NO))):
                indirects.append((text(sh.value(r, COL_NO)), name, clock))
            r += 1

    # targets: the row above each gang's first row, in every section
    targets = {}            # (gang index, section) -> [(col, value)]
    gang_rows = {}          # (gang index, section) -> first row (0-based)
    for hdr, sec in sections:
        firsts = [r for r in range(hdr + 1, min(sh.nrows, hdr + 100)) if text(sh.value(r, COL_NO)) == "01"
                  and "fuel" not in text(sh.value(r + 1, COL_CLOCK)).lower()]
        # keep only gang starts (first "01" after each fuel row or the header)
        starts, last = [], None
        for r in firsts:
            if last is None or r - last > 5:
                starts.append(r)
            last = r
        for gi, start in enumerate(starts[:len(gangs)]):
            gang_rows[(gi, sec)] = start
            vals = [(c, sh.value(start - 1, c)) for c in DATE_COLS]
            vals = [(c, v) for c, v in vals if is_num(v) and v > 0]
            if vals:
                targets[(gi, sec)] = vals
    return {"name": sh.name, "gangs": [g for g in gangs if g["workers"] or g["operator"]],
            "indirects": indirects, "targets": targets, "gang_rows": gang_rows,
            "sections": [s for _, s in sections], "dates": find_dates(sh), "all_gangs": gangs}


def target_for(team, gang_index, section, week_first_col):
    vals = team["targets"].get((gang_index, section))
    if not vals:
        return None
    before = [v for c, v in vals if c <= week_first_col]
    v = before[-1] if before else vals[0][1]
    return int(v) if float(v).is_integer() else v


def weeks_of(dates):
    """Group [(col, date)] into Mon-Sun weeks: [(monday, [(col or None, date) x7])]."""
    if not dates:
        return []
    by_day = {d: c for c, d in dates}
    first, last = min(by_day), max(by_day)
    monday = first - datetime.timedelta(days=first.weekday())
    weeks = []
    while monday <= last:
        days = [monday + datetime.timedelta(days=i) for i in range(7)]
        weeks.append((monday, [(by_day.get(d), d) for d in days]))
        monday += datetime.timedelta(days=7)
    return weeks


# ---------------------------------------------------------------------------
# Drawing
# ---------------------------------------------------------------------------
def draw_pdf(path_pdf, workbook_title, teams, weeks_wanted=None):
    """One page per gang per week (+ indirect staff). weeks_wanted: set of week numbers, None = all.
    QR code text: T<team no>G<gang, 0 = indirect>W<week>M<period month>, e.g. T01G2W3M09."""
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas
    from reportlab.graphics.barcode.qr import QrCodeWidget
    from reportlab.graphics.shapes import Drawing
    from reportlab.graphics import renderPDF

    W, H = landscape(A4)
    M = 10 * mm
    pages = []          # (team, kind, gang index, gang number, week number, weeks total, monday, days, rows)
    for team in teams:
        weeks = weeks_of(team["dates"])
        for wi, (monday, days) in enumerate(weeks):
            if weeks_wanted and wi + 1 not in weeks_wanted:
                continue
            for g in team["gangs"]:
                gi = team["all_gangs"].index(g)
                pages.append((team, "gang", gi, gi + 1, wi + 1, len(weeks), monday, days, g))
            if team["indirects"]:
                pages.append((team, "ind", None, None, wi + 1, len(weeks), monday, days, team["indirects"]))
    pages.sort(key=lambda p: (p[4], teams.index(p[0]), 0 if p[1] == "gang" else 1, p[3] or 0))

    c = canvas.Canvas(path_pdf, pagesize=(W, H))
    c.setTitle(f"{workbook_title} - daily sheets")
    c.setAuthor("Daily Sheets " + VERSION)
    total = len(pages)

    for pno, (team, kind, gi, gno, wno, wtot, monday, days, data) in enumerate(pages, 1):
        sunday = monday + datetime.timedelta(days=6)
        short = team.get("code") or re.sub(r"[^A-Za-z]", "", team["name"])[:3].upper() or "TM"
        code = f"{short}-{'G' + str(gno) if kind == 'gang' else 'IND'}-W{wno}"
        month = team.get("qr_month") or (min(d for _, d in team["dates"]) + datetime.timedelta(days=17)).month
        qr_text = f"T{team.get('no', teams.index(team) + 1):02d}G{gno if kind == 'gang' else 0}W{wno}M{month:02d}"

        # corner marks (for straightening scans later)
        for x, y in ((5 * mm, 5 * mm), (W - 10 * mm, 5 * mm), (5 * mm, H - 10 * mm), (W - 10 * mm, H - 10 * mm)):
            c.rect(x, y, 5 * mm, 5 * mm, stroke=0, fill=1)

        # QR code + page code (top right)
        qr = QrCodeWidget(qr_text)
        b = qr.getBounds()
        size = 19 * mm
        d = Drawing(size, size, transform=[size / (b[2] - b[0]), 0, 0, size / (b[3] - b[1]), 0, 0])
        d.add(qr)
        renderPDF.draw(d, c, W - M - size - 4 * mm, H - M - size + 2 * mm)
        c.setFont("Helvetica-Bold", 9)
        c.drawCentredString(W - M - size / 2 - 4 * mm, H - M - size - 1 * mm, code)

        # header text
        top = H - M - 2 * mm
        c.setFont("Helvetica-Bold", 14)
        title = "DAILY PRODUCTION SHEET" if kind == "gang" else "DAILY ATTENDANCE - INDIRECT STAFF"
        c.drawString(M + 4 * mm, top - 4 * mm, title)
        c.setFont("Helvetica", 9)
        c.drawString(M + 4 * mm + c.stringWidth(title, "Helvetica-Bold", 14) + 4 * mm, top - 4 * mm, workbook_title)
        c.setFont("Helvetica-Bold", 11)
        who = f"Team: {team['name']}" + (f"     Gang {gno}" if kind == "gang" else "")
        c.drawString(M + 4 * mm, top - 10 * mm, who)
        c.drawString(M + 105 * mm, top - 10 * mm,
                     f"Week {wno} of {wtot}:  Mon {monday:%d/%m/%Y}  to  Sun {sunday:%d/%m/%Y}")
        c.setFont("Helvetica", 10)
        c.drawString(M + 4 * mm, top - 16 * mm, "Supervisor: ______________________________")
        if kind == "gang":
            first_col = next((col for col, _ in days if col is not None), DATE_COLS[0])
            parts = []
            for sec in OPERATIONS:
                if sec not in team["sections"]:
                    continue
                t = target_for(team, gi, sec, first_col)
                parts.append(f"{sec} {t}" if t else (f"{sec}: write as e.g. 22/70" if sec == "Stack" else None))
            parts = [p for p in parts if p]
            c.setFont("Helvetica-Bold", 10)
            c.drawString(M + 105 * mm, top - 16 * mm, "Targets per day:  " + "   |   ".join(parts))

        # table geometry
        x0 = M + 4 * mm
        widths = [9 * mm, 56 * mm, 21 * mm] + [21.5 * mm] * 7
        notes_w = (W - M - 4 * mm) - x0 - sum(widths)
        widths.append(notes_w)
        xs = [x0]
        for w_ in widths:
            xs.append(xs[-1] + w_)
        legend_h = 15 * mm
        table_top = top - 21 * mm
        table_bottom = M + legend_h

        head_rows = [("date", 9 * mm)]
        if kind == "gang":
            head_rows += [("op", 7 * mm), ("compt", 7 * mm)]
        body = []
        if kind == "gang":
            if data["operator"]:
                lab, name, clock = data["operator"]
                body.append(("op", lab, name, clock))
                body.append(("fuel", "", "Fuel used (litres)", ""))
            for lab, name, clock in data["workers"]:
                body.append(("w", lab, name, clock))
        else:
            for lab, name, clock in data:
                body.append(("w", lab, name, clock))
        spare = 3 if kind == "gang" else 2
        body += [("spare", "", "", "")] * spare
        body.append(("init", "", "Supervisor initials", ""))

        head_h = sum(h for _, h in head_rows)
        row_h = min(9 * mm, (table_top - table_bottom - head_h) / len(body))
        row_h = max(row_h, 5 * mm)

        # shade Sunday column and header rows
        y = table_top
        c.setFillGray(0.93)
        c.rect(xs[9], table_top - head_h - len(body) * row_h, widths[9], head_h + len(body) * row_h,
               stroke=0, fill=1)
        c.setFillGray(0.85)
        c.rect(xs[0], table_top - head_h, xs[-1] - xs[0], head_h, stroke=0, fill=1)
        c.setFillGray(0)

        # header rows
        for kind_h, h in head_rows:
            yb = y - h
            if kind_h == "date":
                c.setFont("Helvetica-Bold", 8)
                c.drawString(xs[0] + 1 * mm, yb + 2.5 * mm, "No")
                c.drawString(xs[1] + 1.5 * mm, yb + 2.5 * mm, "Name")
                c.drawString(xs[2] + 1.5 * mm, yb + 2.5 * mm, "Clock no")
                for i, (_, dte) in enumerate(days):
                    cx = xs[3 + i] + widths[3 + i] / 2
                    c.setFont("Helvetica-Bold", 10)
                    c.drawCentredString(cx, yb + 4.6 * mm, dte.strftime("%a"))
                    c.setFont("Helvetica", 8)
                    c.drawCentredString(cx, yb + 1.4 * mm, dte.strftime("%d/%m"))
                c.setFont("Helvetica-Bold", 8)
                c.drawString(xs[10] + 1.5 * mm, yb + 2.5 * mm, "Notes (day + reason)")
            elif kind_h == "op":
                c.setFont("Helvetica", 8)
                c.drawString(xs[1] + 1.5 * mm, yb + 2.2 * mm, "Operation - circle one per day")
                for i in range(7):
                    cx = xs[3 + i] + widths[3 + i] / 2
                    c.setFont("Helvetica", 6.5)
                    c.drawCentredString(cx, yb + 2.3 * mm, "Pine  Euc  Wat  Stk")
            elif kind_h == "compt":
                c.setFont("Helvetica", 8)
                c.drawString(xs[1] + 1.5 * mm, yb + 2.2 * mm, "Compartment")
            c.setLineWidth(0.5)
            c.line(xs[0], yb, xs[-1], yb)
            y = yb

        # body rows
        for kindb, lab, name, clock in body:
            yb = y - row_h
            ty = yb + row_h / 2 - 1.2 * mm
            if kindb in ("op", "w"):
                c.setFont("Helvetica-Bold" if kindb == "op" else "Helvetica", 8.5)
                c.drawString(xs[0] + 1.5 * mm, ty, lab)
                nm = name if c.stringWidth(name, "Helvetica", 8.5) < widths[1] - 3 * mm else name[:30] + "."
                c.drawString(xs[1] + 1.5 * mm, ty, nm)
                if kindb == "op":
                    c.setFont("Helvetica", 6.5)
                    c.drawRightString(xs[2] - 1 * mm, ty, "C/saw op.")
                c.setFont("Helvetica", 8.5)
                c.drawString(xs[2] + 1.5 * mm, ty, clock or "________")
            elif kindb == "fuel":
                c.setFont("Helvetica-Oblique", 8)
                c.drawString(xs[1] + 1.5 * mm, ty, name)
            elif kindb == "spare":
                c.setFont("Helvetica", 6.5)
                c.setFillGray(0.45)
                c.drawString(xs[1] + 1.5 * mm, ty, "new worker: name")
                c.drawString(xs[2] + 1.5 * mm, ty, "clock no")
                c.setFillGray(0)
            elif kindb == "init":
                c.setFont("Helvetica-Bold", 8)
                c.drawString(xs[1] + 1.5 * mm, ty, name)
            c.setLineWidth(0.5)
            c.line(xs[0], yb, xs[-1], yb)
            y = yb
        # heavier lines under the operator block and above the initials row
        c.setLineWidth(1.4)
        c.line(xs[0], y + row_h, xs[-1], y + row_h)
        if body and body[0][0] == "op":
            c.setLineWidth(1.4)
            yy = table_top - head_h - 2 * row_h
            c.line(xs[0], yy, xs[-1], yy)

        # outer frame and verticals
        c.setLineWidth(1.4)
        c.rect(xs[0], y, xs[-1] - xs[0], table_top - y, stroke=1, fill=0)
        for i, x in enumerate(xs[1:-1], 1):
            c.setLineWidth(1.2 if i in (3, 10) else 0.5)
            c.line(x, y, x, table_top)

        # legend
        ly = y - 5 * mm
        c.setFont("Helvetica-Bold", 9)
        if kind == "gang":
            msg = "In each box write the NUMBER DONE that day (e.g. 141) - not the target.  Or write one code:"
        else:
            msg = "Write DR for a day worked, or one code:"
        c.drawString(x0, ly, msg)
        c.setFont("Helvetica", 9)
        cx_ = x0 + c.stringWidth(msg, "Helvetica-Bold", 9) + 3 * mm
        legend = "   ".join(f"{k} {v}" for k, v in CODES)
        if cx_ + c.stringWidth(legend, "Helvetica", 9) > W - M - 4 * mm:
            ly2 = ly - 4.5 * mm
            c.drawString(x0, ly2, legend)
        else:
            c.drawString(cx_, ly, legend)
            ly2 = ly
        c.setFont("Helvetica", 8)
        c.drawString(x0, ly2 - 4.5 * mm,
                     (STACK_CODES + ".     " if kind == "gang" else "") +
                     "Write the reason for A, SL or anything unusual under Notes with the day (e.g. Tue: sick - flu). "
                     "Initial each day's column.")
        c.setFont("Helvetica", 7.5)
        c.setFillGray(0.35)
        if kind == "gang":
            spans = [f"{sec} {team['gang_rows'][(gi, sec)] + 1}-{team['gang_rows'][(gi, sec)] + 20}"
                     for sec in OPERATIONS if (gi, sec) in team["gang_rows"]]
            if spans:
                c.drawString(x0, M - 3 * mm, "Excel rows for this gang:  " + "   |   ".join(spans))
        c.drawRightString(W - M - 4 * mm, M - 3 * mm,
                          f"Office: captured by ________  date ________      Page {pno} of {total}")
        c.setFillGray(0)
        c.showPage()
    c.save()
    return total


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def make_sheets(path):
    print(f"Reading {os.path.basename(path)} ...")
    teams = []
    for sh in open_workbook(path):
        t = read_team(sh)
        if t and (t["gangs"] or t["indirects"]) and t["dates"]:
            t["no"] = len(teams) + 1
            teams.append(t)
            print(f"  {t['name']}: {len(t['gangs'])} gangs, "
                  f"{sum(len(g['workers']) for g in t['gangs'])} workers, {len(t['indirects'])} indirect staff")
    if not teams:
        raise RuntimeError("No team sheets with names and dates found in this workbook.")
    stem = os.path.splitext(os.path.basename(path))[0]
    out = os.path.join(os.path.dirname(os.path.abspath(path)), f"{stem} - daily sheets.pdf")
    n = draw_pdf(out, stem, teams)
    first, last = teams[0]["dates"][0][1], teams[0]["dates"][-1][1]
    print(f"\nWrote {n} pages ({first:%d/%m/%Y} to {last:%d/%m/%Y}):\n  {out}")
    print("Print on A4, landscape. Pages are in week order.")
    return 0


def main(argv):
    print(f"Daily Sheets {VERSION}\n")
    paths = [a.strip('"') for a in argv if a.strip()]
    if not paths:
        try:
            import tkinter
            from tkinter import filedialog
            root = tkinter.Tk()
            root.withdraw()
            paths = list(filedialog.askopenfilenames(
                title="Choose the harvest workbook", filetypes=[("Excel workbooks", "*.xls *.xlsx *.xlsm")]))
            root.destroy()
        except Exception:
            paths = []
    if not paths:
        print("Drag the harvest workbook onto this program (or onto the .bat file).")
        return 1
    code = 0
    for p in paths:
        try:
            code |= make_sheets(p)
        except PermissionError as e:
            print(f"\nERROR: can't write {e.filename}. Close the PDF and try again.")
            code = 1
        except ImportError as e:
            print(f"\nERROR: missing Python package ({e.name}). Run:  py -m pip install xlrd openpyxl reportlab")
            code = 1
        except Exception as e:
            print(f"\nERROR: {e}")
            traceback.print_exc()
            code = 1
    return code


if __name__ == "__main__":
    rc = main(sys.argv[1:])
    if getattr(sys, "frozen", False):
        input("\nPress Enter to close...")
    sys.exit(rc)
