#!/usr/bin/env python3
"""
Builds RFM_Donor_Segmentation_Engine.xlsx from the synthetic CSV files.

Every analytical value in the workbook is a live Excel formula. Nothing is
pre-computed in Python except the raw gift rows, the donor roster, and the
Tier 1 candidate ID list (a snapshot, refreshed by re-running this script).
"""

import csv
import math
import os
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
OUT = os.path.join(ROOT, "workbook", "RFM_Donor_Segmentation_Engine.xlsx")

AS_OF = date(2026, 8, 30)

# ---------------------------------------------------------------- styling ---
ARIAL = "Arial"
H1 = Font(name=ARIAL, size=14, bold=True, color="1F3864")
H2 = Font(name=ARIAL, size=11, bold=True, color="1F3864")
HDR = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
BODY = Font(name=ARIAL, size=10)
INPUT_FONT = Font(name=ARIAL, size=10, color="0000FF")
NOTE = Font(name=ARIAL, size=9, italic=True, color="595959")

HDR_FILL = PatternFill("solid", fgColor="1F3864")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
BAND_FILL = PatternFill("solid", fgColor="F2F2F2")

THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

MONEY = '$#,##0;($#,##0);-'
MONEY2 = '$#,##0.00;($#,##0.00);-'
PCT = '0.0%'
DATEFMT = 'yyyy-mm-dd'


def read_csv(name):
    with open(os.path.join(DATA, name), newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def header_row(ws, row, labels, widths=None):
    for i, label in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font = HDR
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    if widths:
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = 30


def main():
    donors = read_csv("donors_synthetic.csv")
    gifts = read_csv("gifts_synthetic.csv")
    n_gifts = len(gifts)
    g_last = n_gifts + 1                       # last data row on Gift Data
    d_last = len(donors) + 1                   # last data row on RFM Engine

    GD_DONOR = f"'Gift Data'!$B$2:$B${g_last}"
    GD_DATE = f"'Gift Data'!$C$2:$C${g_last}"
    GD_AMT = f"'Gift Data'!$D$2:$D${g_last}"

    wb = Workbook()

    # =====================================================  1. Read Me  =====
    ws = wb.active
    ws.title = "Read Me"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 92

    ws["B2"] = "RFM Donor Segmentation Engine"
    ws["B2"].font = Font(name=ARIAL, size=16, bold=True, color="1F3864")
    ws["B3"] = "A Recency / Frequency / Monetary scoring model for nonprofit donor files."
    ws["B3"].font = Font(name=ARIAL, size=10, italic=True, color="595959")

    rows = [
        ("", ""),
        ("HOW TO USE THIS FILE", ""),
        ("1. Set your date", "Open the Settings tab and change the As-Of Date to your analysis date. Every recency calculation flows from that one cell."),
        ("2. Replace the data", "Paste your own gift export over the Gift Data tab, keeping the same four leading columns: Gift ID, Donor ID, Gift Date, Gift Amount. Delete or extend rows as needed."),
        ("3. Refresh the roster", "Paste your unique donor list into columns A through C of the RFM Engine tab, then drag the formulas in columns D through P down to match."),
        ("4. Tune the levers", "All yellow cells on Settings are editable. Frequency bands, the mid-level gift range, and the upgrade multiplier all drive downstream results."),
        ("5. Read the output", "Segment Summary shows where donors and dollars sit. Tier 1 Pipeline is the working list for mid-level cultivation."),
        ("", ""),
        ("WHAT THE SCORES MEAN", ""),
        ("Recency (R)", "Days since the most recent gift. Scored 1 to 5 on quintiles of your own file, so a 5 means the donor gave more recently than 80 percent of your donors."),
        ("Frequency (F)", "Lifetime gift count. Scored on fixed bands rather than quintiles, because most nonprofit files have so many single-gift donors that quintiles collapse into a meaningless split."),
        ("Monetary (M)", "Lifetime giving. Scored on quintiles of your own file."),
        ("Segment", "A rules-based label derived from the three scores. The rules live in one visible formula on the RFM Engine tab, so you can read and change them."),
        ("", ""),
        ("ASSUMPTIONS WORTH KNOWING", ""),
        ("Quintiles are relative", "Scores compare donors to each other, not to a sector benchmark. A 5 in a small file is not a 5 in a large one."),
        ("Soft credits excluded", "This model scores hard credit only. If you count soft credits, add them to the gift file before scoring and expect household numbers to shift."),
        ("Pledges vs payments", "Gift Data should contain payments, not pledge balances, or Monetary will overstate realized revenue."),
        ("Tier 1 list is a snapshot", "The donor IDs on Tier 1 Pipeline are a point-in-time selection. Every other column on that tab is a live formula."),
        ("", ""),
        ("ABOUT THE SAMPLE DATA", ""),
        ("Fully synthetic", f"This file ships with {n_gifts:,} invented gifts across {len(donors):,} invented donors, produced by scripts/generate_synthetic_donors.py. No real donor information appears anywhere in this workbook."),
        ("Reproducible", "The generator is seeded, so anyone running it with the same seed gets the same file."),
        ("", ""),
        ("LEGEND", ""),
        ("Yellow fill, blue text", "An input. Safe to edit."),
        ("Black text", "A formula. Editing it changes the model."),
    ]
    r = 5
    for label, text in rows:
        if label and not text:
            ws.cell(row=r, column=2, value=label).font = H2
        elif label:
            c = ws.cell(row=r, column=2, value=label)
            c.font = Font(name=ARIAL, size=10, bold=True)
            c.alignment = Alignment(vertical="top")
            t = ws.cell(row=r, column=3, value=text)
            t.font = BODY
            t.alignment = Alignment(vertical="top", wrap_text=True)
            ws.row_dimensions[r].height = 28
        r += 1

    # ====================================================  2. Settings  =====
    st = wb.create_sheet("Settings")
    st.sheet_view.showGridLines = False
    st.column_dimensions["A"].width = 3
    st.column_dimensions["B"].width = 34
    st.column_dimensions["C"].width = 16
    st.column_dimensions["D"].width = 70

    st["B2"] = "Settings"
    st["B2"].font = H1
    st["B3"] = "Yellow cells are inputs. Everything else recalculates from them."
    st["B3"].font = NOTE

    def label(row, text, note=""):
        c = st.cell(row=row, column=2, value=text)
        c.font = Font(name=ARIAL, size=10, bold=True)
        if note:
            n = st.cell(row=row, column=4, value=note)
            n.font = NOTE
            n.alignment = Alignment(vertical="center", wrap_text=True)

    def inp(row, value, fmt=None):
        c = st.cell(row=row, column=3, value=value)
        c.font = INPUT_FONT
        c.fill = INPUT_FILL
        c.border = BOX
        c.alignment = Alignment(horizontal="center")
        if fmt:
            c.number_format = fmt
        return c

    def calc(row, formula, fmt=None):
        c = st.cell(row=row, column=3, value=formula)
        c.font = BODY
        c.border = BOX
        c.alignment = Alignment(horizontal="center")
        if fmt:
            c.number_format = fmt
        return c

    st["B5"] = "ANALYSIS DATE"
    st["B5"].font = H2
    label(6, "As-Of Date", "All recency is measured against this date. Set it to the date of your data export.")
    inp(6, AS_OF, DATEFMT)

    st["B8"] = "FREQUENCY SCORE BANDS"
    st["B8"].font = H2
    label(9, "F=5 when gift count is at least", "Fixed bands, not quintiles. Single-gift donors dominate most files, which makes frequency quintiles useless.")
    inp(9, 10)
    label(10, "F=4 when gift count is at least")
    inp(10, 5)
    label(11, "F=3 when gift count is at least")
    inp(11, 3)
    label(12, "F=2 when gift count is at least")
    inp(12, 2)
    label(13, "F=1 otherwise", "A single lifetime gift.")

    st["B15"] = "MID-LEVEL (TIER 1) DEFINITION"
    st["B15"].font = H2
    label(16, "Lifetime giving floor", "Sets who lands on the Tier 1 Pipeline tab. Adjust to your own file, not to a sector rule of thumb.")
    inp(16, 1000, MONEY)
    label(17, "Lifetime giving ceiling", "Above this, a donor belongs in the major gift portfolio instead.")
    inp(17, 25000, MONEY)
    label(18, "Minimum R score to qualify", "Keeps deeply lapsed donors off the active cultivation list.")
    inp(18, 2)
    label(19, "Upgrade ask multiplier", "Applied to the donor's largest previous gift.")
    inp(19, 1.5, "0.0x")
    label(20, "Round ask to nearest", "Ask amounts are rounded up to a clean number.")
    inp(20, 250, MONEY)

    st["B22"] = "SCORE CUTOFFS (CALCULATED)"
    st["B22"].font = H2
    st["D22"] = "Quintile boundaries computed from your own file. These update when the data changes."
    st["D22"].font = NOTE

    st["C23"] = "Recency (days)"
    st["D23"] = "Monetary (lifetime $)"
    for cell in ("C23", "D23"):
        st[cell].font = Font(name=ARIAL, size=10, bold=True)
        st[cell].alignment = Alignment(horizontal="center")

    rec_col = f"'RFM Engine'!$E$2:$E${d_last}"
    mon_col = f"'RFM Engine'!$G$2:$G${d_last}"
    for i, (pct, lbl) in enumerate([(0.2, "20th percentile"), (0.4, "40th percentile"),
                                    (0.6, "60th percentile"), (0.8, "80th percentile")]):
        row = 24 + i
        label(row, lbl)
        c = st.cell(row=row, column=3, value=f"=ROUND(PERCENTILE({rec_col},{pct}),0)")
        c.font = BODY
        c.border = BOX
        c.alignment = Alignment(horizontal="center")
        c.number_format = "#,##0"
        m = st.cell(row=row, column=4, value=f"=ROUND(PERCENTILE({mon_col},{pct}),0)")
        m.font = BODY
        m.border = BOX
        m.alignment = Alignment(horizontal="center")
        m.number_format = MONEY

    st["B29"] = "Note: recency is scored in reverse. Fewer days since the last gift earns a higher score."
    st["B29"].font = NOTE

    st["B31"] = "FILE TOTALS (CALCULATED)"
    st["B31"].font = H2
    label(32, "Donors in file")
    calc(32, f"=COUNTA('RFM Engine'!$A$2:$A${d_last})", "#,##0")
    label(33, "Gifts in file")
    calc(33, f"=COUNTA('Gift Data'!$A$2:$A${g_last})", "#,##0")
    label(34, "Total giving")
    calc(34, f"=SUM({GD_AMT})", MONEY)
    label(35, "Average lifetime giving")
    calc(35, "=IFERROR(C34/C32,0)", MONEY)
    label(36, "Median lifetime giving")
    calc(36, f"=MEDIAN({mon_col})", MONEY)

    # ===================================================  3. Gift Data  =====
    gd = wb.create_sheet("Gift Data")
    header_row(gd, 1, ["Gift ID", "Donor ID", "Gift Date", "Gift Amount",
                       "Fund", "Appeal", "Channel"],
               widths=[12, 12, 13, 14, 22, 24, 16])
    gd.freeze_panes = "A2"
    for i, g in enumerate(gifts, start=2):
        gd.cell(row=i, column=1, value=g["gift_id"]).font = BODY
        gd.cell(row=i, column=2, value=g["donor_id"]).font = BODY
        dc = gd.cell(row=i, column=3, value=datetime.strptime(g["gift_date"], "%Y-%m-%d").date())
        dc.font = BODY
        dc.number_format = DATEFMT
        ac = gd.cell(row=i, column=4, value=float(g["gift_amount"]))
        ac.font = BODY
        ac.number_format = MONEY
        gd.cell(row=i, column=5, value=g["fund"]).font = BODY
        gd.cell(row=i, column=6, value=g["appeal"]).font = BODY
        gd.cell(row=i, column=7, value=g["channel"]).font = BODY
    gd.auto_filter.ref = f"A1:G{g_last}"

    # ==================================================  4. RFM Engine  =====
    en = wb.create_sheet("RFM Engine")
    cols = ["Donor ID", "Donor Name", "Donor Type", "Last Gift Date", "Recency (days)",
            "Frequency (gifts)", "Monetary (lifetime)", "Largest Gift", "Average Gift",
            "R", "F", "M", "RFM Cell", "RFM Sum", "Segment", "Tier 1 Candidate"]
    header_row(en, 1, cols,
               widths=[11, 30, 13, 13, 12, 12, 16, 14, 13, 5, 5, 5, 10, 8, 22, 13])
    en.freeze_panes = "D2"

    for i, d in enumerate(donors, start=2):
        en.cell(row=i, column=1, value=d["donor_id"]).font = BODY
        en.cell(row=i, column=2, value=d["display_name"]).font = BODY
        en.cell(row=i, column=3, value=d["donor_type"]).font = BODY

        f = {}
        f[4] = f"=_xlfn.MAXIFS({GD_DATE},{GD_DONOR},$A{i})"
        f[5] = f"=Settings!$C$6-D{i}"
        f[6] = f"=COUNTIFS({GD_DONOR},$A{i})"
        f[7] = f"=SUMIFS({GD_AMT},{GD_DONOR},$A{i})"
        f[8] = f"=_xlfn.MAXIFS({GD_AMT},{GD_DONOR},$A{i})"
        f[9] = f"=IFERROR(G{i}/F{i},0)"
        f[10] = (f"=IF(E{i}<=Settings!$C$24,5,IF(E{i}<=Settings!$C$25,4,"
                 f"IF(E{i}<=Settings!$C$26,3,IF(E{i}<=Settings!$C$27,2,1))))")
        f[11] = (f"=IF(F{i}>=Settings!$C$9,5,IF(F{i}>=Settings!$C$10,4,"
                 f"IF(F{i}>=Settings!$C$11,3,IF(F{i}>=Settings!$C$12,2,1))))")
        f[12] = (f"=IF(G{i}>=Settings!$D$27,5,IF(G{i}>=Settings!$D$26,4,"
                 f"IF(G{i}>=Settings!$D$25,3,IF(G{i}>=Settings!$D$24,2,1))))")
        f[13] = f"=J{i}&K{i}&L{i}"
        f[14] = f"=J{i}+K{i}+L{i}"
        f[15] = (
            f'=IF(AND(J{i}>=4,K{i}>=4,L{i}>=4),"Champions",'
            f'IF(AND(J{i}>=4,K{i}=1),"New Donors",'
            f'IF(AND(J{i}>=4,L{i}>=4),"Recent High Value",'
            f'IF(AND(J{i}>=3,K{i}>=4),"Loyal Donors",'
            f'IF(AND(J{i}<=2,K{i}>=3,L{i}>=4),"At Risk High Value",'
            f'IF(AND(J{i}<=2,L{i}>=4),"Lapsed High Value",'
            f'IF(AND(J{i}<=2,K{i}>=2),"Lapsing",'
            f'IF(J{i}=1,"Dormant","Occasional Recent")))))))) '.rstrip()
        )
        f[16] = (f'=IF(AND(G{i}>=Settings!$C$16,G{i}<=Settings!$C$17,'
                 f'J{i}>=Settings!$C$18),"Yes","No")')

        for col, formula in f.items():
            c = en.cell(row=i, column=col, value=formula)
            c.font = BODY
            c.alignment = Alignment(horizontal="center")
        en.cell(row=i, column=4).number_format = DATEFMT
        en.cell(row=i, column=5).number_format = "#,##0"
        en.cell(row=i, column=6).number_format = "#,##0"
        en.cell(row=i, column=7).number_format = MONEY
        en.cell(row=i, column=8).number_format = MONEY
        en.cell(row=i, column=9).number_format = MONEY
        en.cell(row=i, column=2).alignment = Alignment(horizontal="left")
        en.cell(row=i, column=15).alignment = Alignment(horizontal="left")
    en.auto_filter.ref = f"A1:P{d_last}"

    # ==============================================  5. Segment Summary  ====
    sm = wb.create_sheet("Segment Summary")
    sm.sheet_view.showGridLines = False
    sm["B2"] = "Segment Summary"
    sm["B2"].font = H1
    sm["B3"] = "Counts and dollars by segment, plus the action each segment is built to trigger."
    sm["B3"].font = NOTE

    seg_defs = [
        ("Champions", "Recent, frequent, high value. Steward hard and ask for a leadership gift or a legacy conversation."),
        ("Loyal Donors", "Give consistently at a modest level. Best candidates for a monthly sustainer conversion."),
        ("Recent High Value", "Gave big recently but not often. Move to a personal cultivation plan before the moment cools."),
        ("New Donors", "One recent gift. Everything depends on a fast, warm second-gift ask."),
        ("At Risk High Value", "Were frequent and generous, now slipping. Personal outreach from a gift officer, not an appeal."),
        ("Lapsed High Value", "High lifetime giving, no recent activity. Worth a direct call to find out what changed."),
        ("Lapsing", "Gave more than once, drifting away. Reactivation series with a specific program story."),
        ("Occasional Recent", "Recent but shallow history. Low-cost nurture until a pattern emerges."),
        ("Dormant", "No activity in a long time. Suppress from most mail and test a low-cost win-back once a year."),
    ]

    header_row(sm, 5, ["", "Segment", "Donors", "% of Donors", "Lifetime Giving",
                       "% of Revenue", "Avg Lifetime Gift Value", "Recommended Action"],
               widths=[3, 24, 10, 12, 18, 13, 20, 74])

    seg_col = f"'RFM Engine'!$O$2:$O${d_last}"
    mon_col_e = f"'RFM Engine'!$G$2:$G${d_last}"
    first, last = 6, 6 + len(seg_defs) - 1
    for i, (name, action) in enumerate(seg_defs):
        r = first + i
        c = sm.cell(row=r, column=2, value=name)
        c.font = Font(name=ARIAL, size=10, bold=True)
        c.border = BOX
        vals = {
            3: (f"=COUNTIFS({seg_col},$B{r})", "#,##0"),
            4: (f"=IFERROR(C{r}/$C${last + 1},0)", PCT),
            5: (f"=SUMIFS({mon_col_e},{seg_col},$B{r})", MONEY),
            6: (f"=IFERROR(E{r}/$E${last + 1},0)", PCT),
            7: (f"=IFERROR(E{r}/C{r},0)", MONEY),
        }
        for col, (formula, fmt) in vals.items():
            cc = sm.cell(row=r, column=col, value=formula)
            cc.font = BODY
            cc.number_format = fmt
            cc.border = BOX
            cc.alignment = Alignment(horizontal="center")
        a = sm.cell(row=r, column=8, value=action)
        a.font = BODY
        a.border = BOX
        a.alignment = Alignment(vertical="center", wrap_text=True)
        sm.row_dimensions[r].height = 28
        if i % 2:
            for col in range(2, 9):
                sm.cell(row=r, column=col).fill = BAND_FILL

    tr = last + 1
    t = sm.cell(row=tr, column=2, value="TOTAL")
    t.font = Font(name=ARIAL, size=10, bold=True)
    t.border = BOX
    for col, (formula, fmt) in {
        3: (f"=SUM(C{first}:C{last})", "#,##0"),
        4: (f"=SUM(D{first}:D{last})", PCT),
        5: (f"=SUM(E{first}:E{last})", MONEY),
        6: (f"=SUM(F{first}:F{last})", PCT),
        7: (f"=IFERROR(E{tr}/C{tr},0)", MONEY),
    }.items():
        cc = sm.cell(row=tr, column=col, value=formula)
        cc.font = Font(name=ARIAL, size=10, bold=True)
        cc.number_format = fmt
        cc.border = BOX
        cc.alignment = Alignment(horizontal="center")

    sm.cell(row=tr + 2, column=2,
            value="Check: the TOTAL donor count should match Settings!C32. If it does not, a donor fell "
                  "outside every segment rule and the segment formula on RFM Engine column O needs a look.").font = NOTE

    sm.cell(row=tr + 4, column=2, value="CONCENTRATION").font = H2
    conc = [
        ("Donors scoring M=5", f"=COUNTIFS('RFM Engine'!$L$2:$L${d_last},5)", "#,##0"),
        ("Their share of all donors", f"=IFERROR(C{tr + 5}/Settings!$C$32,0)", PCT),
        ("Their share of all revenue",
         f"=IFERROR(SUMIFS({mon_col_e},'RFM Engine'!$L$2:$L${d_last},5)/Settings!$C$34,0)", PCT),
        ("Tier 1 pipeline candidates", f"=COUNTIFS('RFM Engine'!$P$2:$P${d_last},\"Yes\")", "#,##0"),
    ]
    for i, (lbl, formula, fmt) in enumerate(conc):
        r = tr + 5 + i
        lc = sm.cell(row=r, column=2, value=lbl)
        lc.font = Font(name=ARIAL, size=10, bold=True)
        vc = sm.cell(row=r, column=3, value=formula)
        vc.font = BODY
        vc.number_format = fmt
        vc.border = BOX
        vc.alignment = Alignment(horizontal="center")

    # ===============================================  6. Tier 1 Pipeline  ===
    tp = wb.create_sheet("Tier 1 Pipeline")
    tp["B2"] = "Tier 1 Mid-Level Pipeline"
    tp["B2"].font = H1
    tp["B3"] = ("Donors inside the mid-level range set on Settings. Ask amounts are formula-driven. "
                "Owner, status, next action, and notes are yours to fill in.")
    tp["B3"].font = NOTE

    hdr = ["Donor ID", "Donor Name", "Lifetime Giving", "Largest Gift", "Last Gift Date",
           "R", "F", "M", "Segment", "Sub-Segment", "Suggested Ask", "Increase Over Largest",
           "Outreach Status", "Owner", "Next Action Date", "Notes"]
    header_row(tp, 5, hdr,
               widths=[11, 30, 15, 13, 13, 5, 5, 5, 21, 18, 14, 15, 18, 16, 15, 34])
    tp.freeze_panes = "C6"

    # Point-in-time candidate selection, mirrored from the Settings defaults.
    floor, ceiling = 1000, 25000
    by_donor = {}
    for g in gifts:
        d = by_donor.setdefault(g["donor_id"], {"total": 0.0, "last": ""})
        d["total"] += float(g["gift_amount"])
        if g["gift_date"] > d["last"]:
            d["last"] = g["gift_date"]
    recencies = sorted((AS_OF - datetime.strptime(v["last"], "%Y-%m-%d").date()).days
                       for v in by_donor.values())

    def percentile_inc(sorted_vals, q):
        """Matches Excel's PERCENTILE (linear interpolation)."""
        k = (len(sorted_vals) - 1) * q
        lo = int(k)
        hi = min(lo + 1, len(sorted_vals) - 1)
        return sorted_vals[lo] + (k - lo) * (sorted_vals[hi] - sorted_vals[lo])

    # Mirrors the workbook rule exactly: R >= 2 means recency at or under the
    # 80th percentile cutoff on Settings, rounded the same way.
    r2_cutoff = math.floor(percentile_inc(recencies, 0.8) + 0.5)
    candidates = []
    for d in donors:
        v = by_donor.get(d["donor_id"])
        if not v:
            continue
        rdays = (AS_OF - datetime.strptime(v["last"], "%Y-%m-%d").date()).days
        if floor <= v["total"] <= ceiling and rdays <= r2_cutoff:
            candidates.append((d["donor_id"], v["total"]))
    candidates.sort(key=lambda x: -x[1])

    eng_id = f"'RFM Engine'!$A$2:$A${d_last}"
    status_dv = DataValidation(
        type="list",
        formula1='"Not Started,Research,Queued for Outreach,Contacted,Meeting Scheduled,Ask Made,Committed,Declined,Do Not Solicit"',
        allow_blank=True, showDropDown=False)
    tp.add_data_validation(status_dv)

    for i, (donor_id, _) in enumerate(candidates, start=6):
        idc = tp.cell(row=i, column=1, value=donor_id)
        idc.font = BODY
        idc.alignment = Alignment(horizontal="center")

        def lookup(col_letter):
            return f"=IFERROR(INDEX('RFM Engine'!${col_letter}$2:${col_letter}${d_last},MATCH($A{i},{eng_id},0)),\"\")"

        pairs = [
            (2, lookup("B"), None, "left"),
            (3, lookup("G"), MONEY, "center"),
            (4, lookup("H"), MONEY, "center"),
            (5, lookup("D"), DATEFMT, "center"),
            (6, lookup("J"), None, "center"),
            (7, lookup("K"), None, "center"),
            (8, lookup("L"), None, "center"),
            (9, lookup("O"), None, "left"),
            (10, (f'=IF(AND(F{i}>=4,G{i}>=3),"Upgrade Ready",'
                  f'IF(AND(F{i}>=4,G{i}<=2),"Warm, Shallow History",'
                  f'IF(F{i}=3,"Steady","Re-Engage First")))'), None, "left"),
            (11, (f"=IFERROR(CEILING(D{i}*Settings!$C$19,Settings!$C$20),0)"), MONEY, "center"),
            (12, f"=IFERROR(K{i}/D{i}-1,0)", PCT, "center"),
        ]
        for col, formula, fmt, align in pairs:
            c = tp.cell(row=i, column=col, value=formula)
            c.font = BODY
            c.alignment = Alignment(horizontal=align)
            if fmt:
                c.number_format = fmt

        sc = tp.cell(row=i, column=13, value="Not Started")
        sc.font = INPUT_FONT
        sc.fill = INPUT_FILL
        sc.alignment = Alignment(horizontal="center")
        status_dv.add(sc)
        for col in (14, 15, 16):
            c = tp.cell(row=i, column=col)
            c.font = INPUT_FONT
            c.fill = INPUT_FILL
        tp.cell(row=i, column=15).number_format = DATEFMT

    tlast = 5 + len(candidates)
    tot = tp.cell(row=tlast + 2, column=2, value="TOTAL PIPELINE")
    tot.font = Font(name=ARIAL, size=10, bold=True)
    for col, formula, fmt in [
        (3, f"=SUM(C6:C{tlast})", MONEY),
        (11, f"=SUM(K6:K{tlast})", MONEY),
    ]:
        c = tp.cell(row=tlast + 2, column=col, value=formula)
        c.font = Font(name=ARIAL, size=10, bold=True)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="center")
    tp.cell(row=tlast + 3, column=2,
            value="Suggested Ask = largest previous gift x the upgrade multiplier on Settings, rounded up. "
                  "It is a starting point for a human conversation, not a target.").font = NOTE
    tp.auto_filter.ref = f"A5:P{tlast}"

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    print(f"wrote {OUT}")
    print(f"donors {len(donors)}  gifts {n_gifts}  tier1 candidates {len(candidates)}")


if __name__ == "__main__":
    main()
