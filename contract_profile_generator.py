#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_contract_card.py   (v2)

Builds the Contract Card + Dashboard workbook from three sources:

    Contract_Profile.xlsx          Contract_Info (contract master) - kept untouched, only restyled
    Invoiceing_Status_Report.xlsx  sheet "Status"  -> copied into the sheet  'Invoice _Info'   (invoice level data)
    Financial_Dashboard.xlsx       payment-order export -> copied into the sheet 'Invoice_DB'

Usage
    python build_contract_card.py Contract_Profile.xlsx --status Invoiceing_Status_Report.xlsx \
           --db 05_Financial_Dashboard.xlsx -o Contract_Profile_Card.xlsx

Design
    * Every figure on 'Contract Card' and 'Dashboard' is a live formula.
    * The two data sheets are plain landing sheets. All formulas read them only through
      defined names (i_* for Invoice _Info, src_* for Invoice_DB), so the data can later be
      pasted over, refreshed with Power Query, or turned into links to another workbook
      without touching any formula.  See the 'Guide' sheet.
    * Contract figures follow the logic of the Invoicing Status "Summary" sheet.
"""
import argparse
import collections
import datetime
import re
import sys
from pathlib import Path

import openpyxl
import openpyxl.worksheet.properties
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.comments import Comment
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import column_index_from_string as CI_, get_column_letter as CL
from openpyxl.worksheet.table import TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

SH_CARD, SH_DASH, SH_CI, SH_DBK = "Contract Card", "Dashboard", "Contract_Info", "Database"
SH_INV, SH_DB, SH_AM, SH_SET, SH_GUIDE = "Invoice _Info", "Invoice_DB", "Amendments", "Settings", "Guide"
SH_CALC, SH_STG, SH_STI, SH_MST = "Calc", "Stage", "StageI", "Master"
SH_RATES = "Rates"

CONTRACT_HEADERS = {
    "no": ["Contract_No."], "name": ["Contract_Name"], "contractor": ["Contractor"], "type": ["Contract Type"],
    "ccy": ["Currency"], "amt": ["Contract_Amount"], "usd": ["USD_Equvalent", "USD_Equivalent"],
    "sign": ["Contract_Signing _Date", "Contract_Signing_Date"], "pfin": ["Finish_Date"],
    "cfin": ["Calculated_Finish_Date"], "status": ["Status"], "phys": ["WBS Progress%"],
    "wp1": ["Work package-Contracting sterategy", "Work package-Contracting strategy"],
    "wp2": ["Work package-IFS S4"], "wp3": ["Work package-pedram-ifs"],
}
REQUIRED_C = ("no", "name", "contractor", "ccy", "amt")

# logical field, label on the Settings sheet, header texts accepted in the payment-order export
DB_FIELDS = [
    ("order", "Payment order", ["دستور پرداخت"]),
    ("stage", "Review stage", ["مرحله بررسی"]),
    ("paystatus", "Payment status", ["وضعیت پرداخت"]),
    ("supplier", "Supplier", ["عنوان تامین کننده"]),
    ("invccy", "Invoice currency", ["ارز صورت حساب"]),
    ("amount", "Amount payable", ["مبلغ قابل پرداخت"]),
    ("amountirr", "Amount payable (IRR)", ["(ریال)مبلغ قابل پرداخت", "مبلغ قابل پرداخت ریال"]),
    ("paid", "Amount paid", ["مبلغ پرداخت شده"]),
    ("payccy", "Payment currency", ["ارز پرداخت"]),
    ("desc", "Description", ["شرح درخواست"]),
    ("req", "Request no", ["شماره درخواست"]),
    ("docdate", "Document date", ["تاریخ سند"]),
    ("paydate", "Payment date", ["تاریخ پرداخت"]),
    ("contract", "Contract no (text)", ["شماره قرارداد"]),
]
STAGE_LABELS = {"خزانه": "Treasury", "حسابداری مالی": "Finance"}
STATUS_FLAGS = [("Paid", 1), ("Treasury", 1), ("Finance", 1), ("Other", 0)]
KEY_LEN = 15
DB_HEADER_SCAN = 12
CAP_M = 400          # contracts (Contract_Info + extra contracts found only in Invoice _Info)
CAP_I = 2000         # rows of Invoice _Info
CAP_ROWS = 200       # rows listed on the card
RATE_DEFAULTS = {"IRR": 1}

# invoice-level sheet ('Invoice _Info' = report sheet "Status"): fixed layout, defined once here
INV_FIRST = 3
INV_COLS = {   # name -> column letter in 'Invoice _Info'
    "Contractor": "A", "Ctr": "C", "Scope": "D", "Resp": "E", "Inv": "F", "Period": "G", "Date": "I", "Gross": "J",
    "NetVat": "M", "Ccy": "N", "Usd": "O", "St": "P", "Pay": "R", "PayRem": "S", "AdvDate": "T", "LastDate": "U",
    "LastAmt": "V", "LastCcy": "W",
}
INV_RATE_EUR, INV_RATE_USD = "AB1", "AB2"

# --------------------------------------------------------------------------- #
FONT = "Calibri"
INDIGO, DEEP, PURPLE = "426B63", "2C4A44", "7FA79E"
SOFT, FAINT, TEXT, MUTED, RULE = "E8F0EE", "F5F9F8", "1F2937", "6B7280", "E2E8E6"
A_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
A_LN = Alignment(horizontal="left", vertical="center", wrap_text=False)
A_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
A_CN = Alignment(horizontal="center", vertical="center", wrap_text=False)
A_R = Alignment(horizontal="right", vertical="center")
NF_MONEY = '#,##0;(#,##0);"-"'
NF_DATE = "dd-mmm-yyyy"
NF_DATE_S = "dd-mmm-yy"
NF_PCT = "0.0%"
NF_KPI = '$#,##0;-$#,##0'
MONTHS = '{"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}'
hair = Side(style="thin", color=RULE)
ind = Side(style="thin", color=INDIGO)
med = Side(style="medium", color=INDIGO)


def fnt(size=10, bold=False, color=TEXT, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(h):
    return PatternFill("solid", fgColor=h, bgColor=h)


def sty(c, font=None, fl=None, al=None, border=None, nf=None):
    if font: c.font = font
    if fl: c.fill = fill(fl)
    if al: c.alignment = al
    if border: c.border = border
    if nf: c.number_format = nf
    return c


def merge(ws, rng, value=None, **kw):
    ws.merge_cells(rng)
    first = ws[rng.split(":")[0]]
    if value is not None:
        first.value = value
    for row in ws[rng]:
        for c in row:
            sty(c, **kw)
    return first


def chart_title(chart, text):
    cp = CharacterProperties(sz=1000, b=True, solidFill=DEEP)
    para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=text)])
    chart.title = Title(tx=Text(rich=RichText(p=[para])), overlay=False)


def norm(v):
    return re.sub(r"\s+", " ", str(v)).strip().lower() if v is not None else ""


def nk(v):
    return re.sub(r"[\s\u200c]+", "", str(v)).lower() if v is not None else ""


def header_map(ws, row):
    out = collections.defaultdict(list)
    for c in range(1, min(ws.max_column, 120) + 1):
        v = ws.cell(row, c).value
        if v not in (None, ""):
            out[norm(v)].append(c)
    return out


def find_cols(hmap, aliases):
    for a in aliases:
        if norm(a) in hmap:
            return list(hmap[norm(a)])
    for a in aliases:
        for k, v in hmap.items():
            if k.startswith(norm(a)):
                return list(v)
    return []


def txt(v):
    return "" if v is None else str(v).strip()


def trim_empty_tail(ws, keep=300):
    """Drop empty styled cells far below the data (some sheets are formatted down to row 1,048,576)."""
    last = max((r for (r, _c), cell in ws._cells.items() if cell.value not in (None, "")), default=0)
    cut = last + keep
    for key in [k for k, cell in ws._cells.items() if k[0] > cut and cell.value in (None, "")]:
        del ws._cells[key]
    for r in [r for r in ws.row_dimensions if r > cut]:
        del ws.row_dimensions[r]


def last_row(ws, col):
    return max((r for (r, c), cell in ws._cells.items() if c == col and cell.value not in (None, "")), default=0)


# --------------------------------------------------------------------------- #
# generic sheet styling used by the data sheets
def style_title_bar(ws, text, c1, c2, row=1, height=30):
    merge(ws, f"{CL(c1)}{row}:{CL(c2)}{row}", text, font=Font(name=FONT, size=15, bold=True, color=DEEP), al=A_L,
          border=Border(bottom=med))
    ws.row_dimensions[row].height = height


def style_header_row(ws, row, c1, c2, height=30):
    for c in range(c1, c2 + 1):
        cell = ws.cell(row, c)
        sty(cell, font=fnt(10, True, "FFFFFF"), fl=INDIGO, al=A_C, border=Border(left=Side(style="thin", color="FFFFFF"),
                                                                              right=Side(style="thin", color="FFFFFF")))
    ws.row_dimensions[row].height = height


def band_rule(ws, rng, key_cell):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND({key_cell}<>"",MOD(ROW(),2)=0)'], fill=fill(FAINT)))


def clear_sheet_cf(ws):
    from openpyxl.formatting.formatting import ConditionalFormattingList
    ws.conditional_formatting = ConditionalFormattingList()


def style_body(ws, r1, r2, c1, c2, align_map=None, nf_map=None, font=None, border=True):
    """align_map/nf_map: {col_index: value}"""
    font = font or fnt(10)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            cell.font = font
            cell.alignment = (align_map or {}).get(c, A_LN)
            if border:
                cell.border = Border(bottom=hair)
            if nf_map and c in nf_map:
                cell.number_format = nf_map[c]


# --------------------------------------------------------------------------- #
def explode_cols(ws):
    """Split grouped column definitions (min..max) into single columns so widths can be set per column."""
    for key, dim in list(ws.column_dimensions.items()):
        lo, hi = dim.min, dim.max
        if lo and hi and hi > lo:
            for idx in range(lo, hi + 1):
                nd = ws.column_dimensions[CL(idx)]
                nd.width, nd.hidden, nd.bestFit = dim.width, dim.hidden, dim.bestFit
                nd._style = dim._style
                nd.min = nd.max = idx
            dim.min = dim.max = lo
    for key, dim in ws.column_dimensions.items():
        idx = CI_(key)
        dim.min = dim.max = idx


def read_db(ws):
    """header row, {field: exact header text}, row count"""
    hdr = None
    for r in range(1, DB_HEADER_SCAN + 1):
        cells = {nk(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 80) + 1) if ws.cell(r, c).value not in (None, "")}
        if nk("دستور پرداخت") in cells:
            hdr = r
            break
    if hdr is None:
        sys.exit("Header row of the payment export not found (expected the column 'دستور پرداخت')")
    heads = {nk(ws.cell(hdr, c).value): (c, txt(ws.cell(hdr, c).value)) for c in range(1, min(ws.max_column, 80) + 1)
             if ws.cell(hdr, c).value not in (None, "")}
    mapping = {}
    for key, _lab, aliases in DB_FIELDS:
        hit = next((heads[nk(a)] for a in aliases if nk(a) in heads), None)
        if hit is None:
            sys.exit(f"Column for '{key}' not found in the payment export (looked for {aliases})")
        mapping[key] = hit
    rows = []
    for r in range(hdr + 1, ws.max_row + 1):
        if ws.cell(r, mapping["order"][0]).value in (None, ""):
            continue
        rows.append({k: ws.cell(r, c).value for k, (c, _t) in mapping.items()})
    return hdr, {k: t for k, (c, t) in mapping.items()}, rows


# --------------------------------------------------------------------------- #
#  data sheets
# --------------------------------------------------------------------------- #
def load_status_sheet(wb, status_path):
    """Copy the report sheet 'Status' into 'Invoice _Info'. Returns (last_row, summary_inputs)."""
    rb = openpyxl.load_workbook(status_path)
    rv = openpyxl.load_workbook(status_path, data_only=True)
    if "Status" not in rb.sheetnames:
        sys.exit(f"Sheet 'Status' not found in {status_path}. Found: {rb.sheetnames}")
    src = rb["Status"]
    last = max((r for r in range(1, src.max_row + 1) if src.cell(r, 3).value not in (None, "") or src.cell(r, 2).value not in (None, "")), default=0)
    idx = wb.sheetnames.index(SH_INV) if SH_INV in wb.sheetnames else len(wb.sheetnames)
    if SH_INV in wb.sheetnames:
        wb.remove(wb[SH_INV])
    ws = wb.create_sheet(SH_INV, idx)
    for row in src.iter_rows(min_row=1, max_row=last, max_col=29):
        for c in row:
            if c.value is not None:
                ws.cell(c.row, c.column, c.value)
    # values kept by the report's "Summary" sheet that do not exist on the Status sheet
    inputs = {"onacc": {}, "ret": {}, "remark": {}, "price": {}, "price_after": {}, "ccy": {}}
    if "Summary" in rv.sheetnames:
        sm = rv["Summary"]
        for r in range(3, sm.max_row + 1):
            no = txt(sm.cell(r, 5).value)
            if not no or not re.match(r"^[A-Z]{2}-\d", no) or no in inputs["price"]:
                continue
            q, w = sm.cell(r, 17).value, sm.cell(r, 23).value
            if isinstance(q, (int, float)) and q:
                inputs["onacc"][no] = q
            if isinstance(w, (int, float)) and w:
                inputs["ret"][no] = w
            rem = " | ".join(t for t in (txt(sm.cell(r, 28).value), txt(sm.cell(r, 29).value)) if t)
            if rem:
                inputs["remark"][no] = rem
            g, h = sm.cell(r, 7).value, sm.cell(r, 8).value
            inputs["ccy"][no] = txt(sm.cell(r, 6).value)
            inputs["price"][no] = g if isinstance(g, (int, float)) else None
            inputs["price_after"][no] = h if isinstance(h, (int, float)) else None
    return last, inputs


def load_amend_sheet(wb, path):
    """Copy the 'Amend' table (values) into the sheet Amendments and add the helper columns R:W."""
    src = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    heads = {norm(src.cell(1, c).value): c for c in range(1, 17)}
    for need, col in (("contract_no.", 2), ("amend/variation_category", 7), ("value", 9), ("value_unite", 10)):
        if heads.get(need) != col:
            sys.exit(f"Amend table: expected column '{need}' in position {col}. Found: {list(heads)}")
    if SH_AM in wb.sheetnames:
        wb.remove(wb[SH_AM])
    ws = wb.create_sheet(SH_AM)
    last = 1
    for r in range(1, src.max_row + 1):
        if r > 1 and src.cell(r, 2).value in (None, ""):
            continue
        for c in range(1, 17):
            v = src.cell(r, c).value
            if isinstance(v, str) and v.startswith("#"):
                v = None
            if v is not None:
                ws.cell(r, c, v)
        last = max(last, r)
    return ws, last


def style_amend_sheet(ws, last, cap=600):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "F59E0B"
    helper = ["Kind", "Value (contract ccy)", "USD", "Months added", "Days added", "Counts for finish date"]
    for i, h in enumerate(helper):
        ws.cell(1, 18 + i, h)
    style_header_row(ws, 1, 1, 16, 34)
    style_header_row(ws, 1, 18, 23, 34)
    for c in range(18, 24):
        sty(ws.cell(1, c), font=fnt(10, True, DEEP), fl=SOFT, al=A_C)
    widths = {"A": 28, "B": 18, "C": 18, "D": 12, "E": 10, "F": 13, "G": 24, "H": 18, "I": 17, "J": 9, "K": 12, "L": 14,
              "M": 12, "N": 12, "O": 12, "P": 70, "Q": 3, "R": 9, "S": 20, "T": 16, "U": 10, "V": 10, "W": 12}
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    for r in range(2, cap + 1):
        B_, D_, G_, I_, J_, K_ = (f"${c}{r}" for c in "BDGIJK")
        code = f'IFERROR(INDEX(t_Code,MATCH({B_},m_No,0)),"")'
        ws[f"R{r}"] = f'=IF({B_}="","",IF(ISNUMBER(SEARCH("Price",{G_})),"Price",IF(TRIM({G_})="Time Extension","Time","Other")))'
        ws[f"S{r}"] = (f'=IF(R{r}<>"Price","",IF(NOT(ISNUMBER({I_})),"no value",IF(OR({J_}="IRR",{J_}="EUR",{J_}="USD"),'
                       f'IF({J_}={code},{I_},"currency mismatch"),IF(OR({J_}="Month",{J_}="Day",{J_}="Year"),"not a price",{I_}))))')
        ws[f"T{r}"] = (f'=IF(ISNUMBER(S{r}),IF(AND(ISNUMBER({K_}),N({K_})>0),IF({code}="IRR",S{r}/{K_},IF({code}="EUR",S{r}*{K_},S{r})),'
                       f'S{r}*IFERROR(INDEX(t_Fac,MATCH({B_},m_No,0)),0)),"")')
        ws[f"U{r}"] = f'=IF(R{r}="Time",IF({J_}="Month",N({I_}),IF({J_}="Year",12*N({I_}),0)),0)'
        ws[f"V{r}"] = f'=IF(R{r}="Time",IF({J_}="Day",N({I_}),0),0)'
        ws[f"W{r}"] = f'=IF(R{r}="Time",IF(OR(TRIM({D_})="Amend",CountVar="Yes"),1,0),0)'
        for c in range(1, 24):
            cell = ws.cell(r, c)
            cell.font = fnt(10, color=INDIGO if c <= 16 else MUTED)
            cell.border = Border(bottom=hair)
            cell.alignment = A_LN if c in (1, 2, 3, 7, 16) else (A_CN if c in (4, 5, 6, 10, 18) else A_R)
            if c == 6:
                cell.number_format = NF_DATE_S
            elif c in (8, 9, 19, 20):
                cell.number_format = "#,##0.##;(#,##0.##);-"
            elif c in (13, 14):
                cell.number_format = NF_PCT
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:P{last}"


def load_rates_sheet(wb, rates_path):
    src = openpyxl.load_workbook(rates_path).worksheets[0]
    if SH_RATES in wb.sheetnames:
        wb.remove(wb[SH_RATES])
    ws = wb.create_sheet(SH_RATES)
    last = 1
    for row in src.iter_rows(min_row=1, max_col=26):
        for c in row:
            if c.value is not None:
                ws.cell(c.row, c.column, c.value)
                last = max(last, c.row)
    lastc = max(c.column for row in ws.iter_rows() for c in row if c.value is not None)
    heads = {txt(ws.cell(1, c).value): c for c in range(1, lastc + 1)}
    for need in ("Start", "IRR"):
        if need not in heads:
            sys.exit(f"Rates sheet: column '{need}' not found. Found: {list(heads)}")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "0EA5E9"
    style_header_row(ws, 1, 1, lastc, 30)
    for c in range(1, lastc + 1):
        h = txt(ws.cell(1, c).value)
        ws.column_dimensions[CL(c)].width = 14
        for r in range(2, last + 1):
            cell = ws.cell(r, c)
            cell.font, cell.border = fnt(10), Border(bottom=hair)
            cell.alignment = A_CN if h in ("Jalali Year", "Quarter", "Start", "Finish", "IRR") else A_R
            if h in ("Start", "Finish"):
                cell.number_format = NF_DATE_S
            elif h.startswith(("\u20ac", "$")) and "to" not in h:
                cell.number_format = "#,##0"
            elif "to" in h:
                cell.number_format = "0.0000"
    ws.freeze_panes = "C2"
    return last, heads


def style_invoice_sheet(ws, last):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "0EA5E9"
    title = ws["B1"].value or "Invoicing Status"
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    ws["B1"].value = None
    style_title_bar(ws, "", 1, 23, height=34)
    ws["A1"].value = title
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    if ws["C2"].value in (None, ""):
        ws["C2"].value = "Contract No. (link)"
    style_header_row(ws, 2, 1, 23, 32)
    widths = {"A": 30, "B": 18, "C": 18, "D": 42, "E": 20, "F": 40, "G": 24, "H": 3, "I": 12, "J": 17, "K": 17, "L": 15,
              "M": 17, "N": 11, "O": 14, "P": 12, "Q": 16, "R": 17, "S": 22, "T": 13, "U": 13, "V": 16, "W": 10,
              "X": 2, "Y": 2, "Z": 2, "AA": 7, "AB": 12, "AC": 14}
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    if all(ws.cell(r, 8).value in (None, "") for r in range(3, last + 1)):
        ws.column_dimensions["H"].hidden = True
    al = {i: A_LN for i in range(1, 24)}
    for i in (9, 14, 16, 17, 20, 21, 23):
        al[i] = A_CN
    for i in (10, 11, 12, 13, 15, 18, 22):
        al[i] = A_R
    nf = {i: '#,##0;(#,##0);"-"' for i in (10, 11, 12, 13, 15, 18, 22)}
    nf.update({9: NF_DATE_S, 20: NF_DATE_S, 21: NF_DATE_S})
    style_body(ws, 3, last, 1, 23, al, nf)
    clear_sheet_cf(ws)
    ws.conditional_formatting.add(f"A3:W{last}", FormulaRule(formula=['$B3<>""'], border=Border(top=ind), stopIfTrue=False))
    ws.conditional_formatting.add(f"P3:Q{last}", FormulaRule(formula=['LEFT(P3,4)="Paid"'], font=Font(color="15803D", bold=True)))
    ws.conditional_formatting.add(f"P3:Q{last}", FormulaRule(formula=['LEFT(P3,8)="Treasury"'], font=Font(color="B45309", bold=True)))
    # exchange rates used by every USD conversion
    for a, lab in (("AA1", "EUR"), ("AA2", "USD")):
        sty(ws[a], font=fnt(10, True, DEEP), fl=SOFT, al=A_CN, border=Border(top=ind, bottom=ind, left=ind))
    for a in ("AB1", "AB2"):
        sty(ws[a], font=fnt(10, False, INDIGO), fl=SOFT, al=A_R, border=Border(top=ind, bottom=ind), nf="#,##0")
        ws[a].comment = Comment("Exchange rate (IRR per 1 unit) used for every USD conversion in this workbook.", "Contract Card")
    sty(ws["AC1"], font=fnt(9, False, MUTED), al=A_R, border=Border(top=ind, bottom=ind, right=ind), nf="#,##0")
    sty(ws["AC2"], font=fnt(9), border=Border(bottom=ind, right=ind), fl=SOFT)
    ws.freeze_panes = "D3"
    ws.auto_filter.ref = f"A2:W{last}"


def load_db_sheet(wb, db_path):
    dbw = openpyxl.load_workbook(db_path, data_only=True).worksheets[0]
    hdr, headers, rows = read_db(dbw)
    if SH_DB in wb.sheetnames:
        wb.remove(wb[SH_DB])
    ws = wb.create_sheet(SH_DB)
    maxc = min(dbw.max_column, 78)
    last = hdr
    for row in dbw.iter_rows(min_row=1, max_col=maxc):
        for c in row:
            if c.value is not None:
                ws.cell(c.row, c.column, c.value)
                if c.row > last:
                    last = c.row
    return hdr, headers, rows, last, maxc


def style_db_sheet(ws, hdr, last, maxc):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "0EA5E9"
    sty(ws["A1"], font=fnt(9, False, MUTED, italic=True), al=A_LN)
    style_header_row(ws, hdr, 1, maxc, 32)
    kinds = {}
    for c in range(1, maxc + 1):
        sample = [ws.cell(r, c).value for r in range(hdr + 1, min(last, hdr + 60) + 1) if ws.cell(r, c).value is not None]
        if sample and all(isinstance(v, datetime.datetime) for v in sample):
            kinds[c] = "date"
        elif sample and all(isinstance(v, (int, float)) for v in sample):
            kinds[c] = "num"
        else:
            kinds[c] = "txt"
        head = txt(ws.cell(hdr, c).value)
        w = 16
        if any(k in head for k in ("شرح", "عنوان", "یادداشت", "شماره قرارداد", "پروژه")):
            w = 40
        if kinds[c] == "num":
            w = 18
        ws.column_dimensions[CL(c)].width = w
    for r in range(hdr + 1, last + 1):
        for c in range(1, maxc + 1):
            cell = ws.cell(r, c)
            cell.font = fnt(10)
            cell.border = Border(bottom=hair)
            if kinds[c] == "date":
                cell.number_format, cell.alignment = NF_DATE_S, A_CN
            elif kinds[c] == "num":
                cell.number_format, cell.alignment = '#,##0;(#,##0);"-"', A_R
            else:
                cell.alignment = A_LN
    clear_sheet_cf(ws)
    ws.auto_filter.ref = f"A{hdr}:{CL(maxc)}{last}"
    ws.freeze_panes = f"B{hdr + 1}"


def restyle_ci(ws):
    explode_cols(ws)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "0EA5E9"
    lastc = max((c for (r, c), cell in ws._cells.items() if r == 1 and cell.value not in (None, "")), default=1)
    last = max((r for (r, c), cell in ws._cells.items() if c == 7 and cell.value not in (None, "")), default=2)
    tbl = next(iter(ws.tables.values()), None)
    if tbl is not None:
        tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showFirstColumn=False, showLastColumn=False,
                                            showRowStripes=False, showColumnStripes=False)
        m = re.match(r"^[A-Z]+\d+:[A-Z]+(\d+)$", tbl.ref)
        if m:
            last = max(last, int(m.group(1)))
    style_header_row(ws, 1, 1, lastc, 46)
    wmap = {"row": 6, "contract_name": 46, "contractor": 36, "contract (time) progress %": 13, "wbs progress%": 12,
            "financial progress%": 12, "contract_no.": 18, "price_classification": 16, "contract_signing _date": 14,
            "persian_contract_signing _date": 14, "exchange_rate": 12, "contract_amount": 19, "currency": 9,
            "usd_equvalent": 15, "duration": 9, "duration_unit": 10, "efective_date": 14, "commencement_date": 14,
            "finish_date": 14, "total_contract_amount": 19, "total_contract_amount_usd": 16, "total_duration": 10,
            "total_duration_unit": 11, "calculated_finish_date": 14, "tender / single source": 14, "dcc/opex": 10,
            "status": 11, "discipline": 14, "timing status": 12, "contract type": 16, "wbs_code": 14,
            "work package-pedram-ifs": 30, "work package-contracting sterategy": 32, "work package-ifs s4": 22,
            "planner": 14, "conract_owner": 16, "conract_holder": 16}
    al, nf = {}, {}
    for c in range(1, lastc + 1):
        h = norm(ws.cell(1, c).value)
        ws.column_dimensions[CL(c)].width = wmap.get(h.split("\n")[0], 15 if not h.startswith("amended_finish") else 24)
        al[c] = A_LN
        if "date" in h and "persian" not in h:
            nf[c], al[c] = NF_DATE_S, A_CN
        elif "persian" in h or h in ("currency", "status", "duration_unit", "total_duration_unit", "timing status", "dcc/opex"):
            al[c] = A_CN
        elif "%" in h:
            nf[c], al[c] = NF_PCT, A_CN
        elif "amount" in h or "usd" in h or "exchange" in h:
            nf[c], al[c] = "#,##0", A_R
        elif h in ("row", "duration", "total_duration"):
            nf[c], al[c] = "0", A_CN
    style_body(ws, 2, last, 1, lastc, al, nf)
    for r in range(2, last + 1):
        ws.row_dimensions[r].height = 18
    clear_sheet_cf(ws)
    ws.freeze_panes = "C2"


def restyle_database(ws):
    explode_cols(ws)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "0EA5E9"
    last = max((r for (r, c), cell in ws._cells.items() if c == 4 and cell.value not in (None, "")), default=2)
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    ws["A1"].value = "#"
    style_header_row(ws, 1, 1, 17, 34)
    for k, w in {"A": 6, "B": 58, "C": 38, "D": 18, "E": 38, "F": 24, "G": 9, "H": 19, "I": 14, "J": 17, "K": 18, "L": 18,
                 "M": 18, "N": 18, "O": 13, "P": 13, "Q": 12}.items():
        ws.column_dimensions[k].width = w
    al = {i: A_LN for i in range(1, 18)}
    for i in (1, 4, 7, 15, 16, 17):
        al[i] = A_CN
    for i in (8, 9, 10, 11, 12, 13, 14):
        al[i] = A_R
    nf = {8: "#,##0", 9: "0.00000000", 10: "#,##0", 11: '#,##0;(#,##0);"-"', 12: '#,##0;(#,##0);"-"', 13: '#,##0;(#,##0);"-"',
          14: '#,##0;(#,##0);"-"', 15: NF_PCT, 16: NF_PCT}
    style_body(ws, 2, last, 1, 17, al, nf)
    clear_sheet_cf(ws)
    for r in range(2, last + 1):          # Remaining Budget is an input column: filled by hand later
        ws.cell(r, 12).value = None
        sty(ws.cell(r, 12), font=fnt(10, color=INDIGO), fl=SOFT, al=A_R, border=Border(bottom=hair), nf='#,##0;(#,##0);"-"')
    ws["L1"].comment = Comment("Input column: type the remaining budget of each contract here. The Contract Card reads it from this column.", "Contract Card")
    ws.freeze_panes = "C2"
    return last


# --------------------------------------------------------------------------- #
#  main build
# --------------------------------------------------------------------------- #
def build(src, status_path, db_path, rates_path, amend_path, dst, test_values=False, select=None):
    wb = openpyxl.load_workbook(src)
    if SH_CI not in wb.sheetnames:
        sys.exit(f"Sheet '{SH_CI}' not found. Found: {wb.sheetnames}")
    if test_values:                       # verification build: freeze Contract_Info formulas to their cached values
        wv = openpyxl.load_workbook(src, data_only=True)[SH_CI]
        for (r, c), cell in list(wb[SH_CI]._cells.items()):
            if cell.data_type == "f" or isinstance(cell.value, ArrayFormula):
                cell.value = wv.cell(r, c).value
        wb._external_links = []
    existing = set(wb.defined_names)
    for n_ in wb.sheetnames:
        trim_empty_tail(wb[n_])

    ci = wb[SH_CI]
    hmap = header_map(ci, 1)
    CC = {}
    for k, aliases in CONTRACT_HEADERS.items():
        cols = find_cols(hmap, aliases)
        if k in REQUIRED_C and not cols:
            sys.exit(f"Column for '{k}' not found in {SH_CI} (looked for {aliases})")
        CC[k] = cols[0] if cols else None
    cfirst = 2
    ci_nos = {txt(ci.cell(r, CC["no"]).value): r for r in range(cfirst, last_row(ci, CC["no"]) + 1) if txt(ci.cell(r, CC["no"]).value)}

    # ---------------- data sheets ---------------- #
    inv_last, inputs = load_status_sheet(wb, status_path)
    hdr, headers, drows, db_last, db_maxc = load_db_sheet(wb, db_path)
    rates_last, rate_heads = load_rates_sheet(wb, rates_path)
    stages = []
    for r in drows:
        s = txt(r["stage"])
        if s and s not in stages:
            stages.append(s)
    codes = list(RATE_DEFAULTS)
    for usd_eur in ("USD", "EUR", "AED"):
        codes.append(usd_eur)
    for r in drows:
        for k in ("invccy", "payccy"):
            c_ = txt(r[k]).upper()
            if c_ and c_ not in codes:
                codes.append(c_)

    # keep what the user already entered on a previous run
    old_sel = (None, None)
    old_in = {}
    if SH_CARD in wb.sheetnames:
        old = wb[SH_CARD]
        v2, v3 = old["B6"].value, old["D6"].value
        if isinstance(v3, str) and v3 and not v3.startswith("="):
            old_sel = (v2 if isinstance(v2, str) and not v2.startswith("=") else None, v3)
    if SH_SET in wb.sheetnames:
        s_ = wb[SH_SET]
        for r in range(4, 120):
            k = s_.cell(r, 16).value
            if k:
                old_in[str(k)] = [s_.cell(r, c).value for c in range(17, 20)]
    for n in (SH_CARD, SH_DASH, SH_SET, SH_CALC, SH_STG, SH_STI, SH_MST, SH_GUIDE, SH_AM):
        if n in wb.sheetnames:
            wb.remove(wb[n])
    card, dash, wsS, wsG = (wb.create_sheet(n) for n in (SH_CARD, SH_DASH, SH_SET, SH_GUIDE))
    wsA, amend_last = load_amend_sheet(wb, amend_path)
    calc, stg, sti, mst = (wb.create_sheet(n) for n in (SH_CALC, SH_STG, SH_STI, SH_MST))
    for ws in (card, dash, wsS, wsG, wsA):
        ws.sheet_view.showGridLines = False
    card.sheet_properties.tabColor, dash.sheet_properties.tabColor = INDIGO, PURPLE
    wsS.sheet_properties.tabColor = wsG.sheet_properties.tabColor = "F59E0B"
    for ws in (calc, stg, sti, mst):
        ws.sheet_state = "hidden"
    order = [SH_DASH, SH_CARD, SH_CI, SH_DBK, SH_INV, SH_DB, SH_RATES, SH_AM, SH_SET, SH_GUIDE, SH_CALC, SH_STG, SH_STI, SH_MST]
    wb._sheets = [wb[n] for n in order if n in wb.sheetnames] + [w for w in wb._sheets if w.title not in order]

    style_invoice_sheet(wb[SH_INV], inv_last)
    style_db_sheet(wb[SH_DB], hdr, db_last, db_maxc)
    restyle_ci(ci)
    dbk_last = restyle_database(wb[SH_DBK]) if SH_DBK in wb.sheetnames else 0

    CAP_SRC = max(3000, ((len(drows) * 2) // 500 + 1) * 500)
    S_FIRST = 4

    def name(n, ref):
        if n in existing:
            sys.exit(f"The workbook already has a defined name '{n}'")
        wb.defined_names[n] = DefinedName(n, attr_text=ref)

    lasts = {}

    def dyn(sheet, col, first, key):
        q = f"'{sheet}'!" if " " in sheet else f"{sheet}!"
        ref = (sheet, key, first)
        if ref not in lasts:
            lasts[ref] = f"Calc!${CL(2 + len(lasts))}$1"
        return f"{q}${col}${first}:INDEX({q}${col}${first}:${col}${first + 20000},{lasts[ref]})"

    # ---------------- Settings ---------------- #
    style_title_bar(wsS, "Settings", 1, 22)
    blocks = [(1, 2, "Payment orders: column mapping", ["Source field", "Header in " + SH_DB]),
              (4, 5, "General", ["Setting", "Value"]),
              (7, 8, "Review stage to label", ["Review stage (source)", "Status label"]),
              (10, 11, "Order status flags", ["Status label", "Counts in invoiced total"]),
              (13, 14, "Payment-order currency to rate label", ["Currency code", "Column in Rates"]),
              (16, 19, "Contract inputs (not available in the data sheets)",
               ["Contract No", "Payment on account", "Original price (only if not in Contract_Info / Database)", "Remark"]),
              (21, 22, "Data checks", ["Check", "Rows"])]
    for c1, c2, title, heads in blocks:
        merge(wsS, f"{CL(c1)}2:{CL(c2)}2", title, font=fnt(11, True, DEEP), al=A_L, border=Border(bottom=ind))
        for i, h in enumerate(heads):
            wsS.cell(3, c1 + i, h)
        style_header_row(wsS, 3, c1, c2, 34)
    wsS.row_dimensions[2].height = 24

    def inp(c, nf=None, al=A_C):
        return sty(c, font=fnt(10, color=INDIGO), fl=SOFT, al=al, border=Border(bottom=hair), nf=nf)

    def plain(c, bold=False, al=A_L):
        return sty(c, font=fnt(10, bold), al=al, border=Border(bottom=hair))
    for i, (key, lab, _a) in enumerate(DB_FIELDS):
        plain(wsS.cell(S_FIRST + i, 1, lab), True)
        inp(wsS.cell(S_FIRST + i, 2, headers[key]), al=A_L)
    for r, (lab, v, nf) in enumerate([("Header row of the export in " + SH_DB, hdr, "0"), ("Contract no length in source text", KEY_LEN, "0"),
                                       ("Paid status text", "Paid", None), ("Rate date", "Transaction date", None),
                                       ("USD reporting rate", "$-Market", None), ("Rate label for EUR amounts", "€-Market", None),
                                       ("Rate label for USD amounts", "$-Market", None),
                                       ("Count time extensions of Variations", "No", None),
                                       ("Keyword: SSO retention (order description)", "سپرده بیمه", None),
                                       ("Keyword: GPG retention (order description)", "حسن انجام کار", None)], S_FIRST):
        plain(wsS.cell(r, 4, lab), True)
        inp(wsS.cell(r, 5, v), nf)
    dvr = DataValidation(type="list", formula1='"Transaction date,As-of date"', allow_blank=False)
    dvu = DataValidation(type="list", formula1='"$-Market,$-Nima"', allow_blank=False)
    dvc = DataValidation(type="list", formula1='"No,Yes"', allow_blank=False)
    wsS.add_data_validation(dvc)
    dvc.add("E11")
    wsS["E11"].comment = Comment("No (default): only time extensions of type 'Amend' move the finish date. A time extension written as a Variation (e.g. 'estimated duration of this variation') is not counted. Yes: count them too.", "Contract Card")
    for dv_, a_ in ((dvr, "E7"), (dvu, "E8")):
        wsS.add_data_validation(dv_)
        dv_.add(a_)
    wsS["E7"].comment = Comment("Transaction date: every invoice / order is converted with the rate of the quarter of its own date (dates outside the Rates table use the first or last quarter). As-of date: everything is converted with the rate of the quarter of the as-of date.", "Contract Card")
    wsS["E8"].comment = Comment("All USD figures are expressed at this rate column of the Rates sheet.", "Contract Card")
    for i, st in enumerate(stages):
        inp(wsS.cell(S_FIRST + i, 7, st), al=A_L)
        inp(wsS.cell(S_FIRST + i, 8, STAGE_LABELS.get(st, "Other")))
    for i, (st, a) in enumerate(STATUS_FLAGS):
        plain(wsS.cell(S_FIRST + i, 10, st), True, A_C)
        inp(wsS.cell(S_FIRST + i, 11, a), "0")
    for i, code in enumerate(codes):
        r = S_FIRST + i
        plain(wsS.cell(r, 13, code), True, A_C)
        v = {"IRR": "IRR", "USD": "=E10", "EUR": "=E9", "AED": "AED"}.get(code)
        inp(wsS.cell(r, 14, v))
    # contract inputs, pre-filled from the report's Summary sheet
    contracts_in = {}
    for no in set(list(inputs["onacc"]) + list(inputs["remark"])):
        contracts_in[no] = {"onacc": inputs["onacc"].get(no), "remark": inputs["remark"].get(no)}
    for no, vals in old_in.items():
        contracts_in[no] = {"onacc": vals[0], "price": vals[1], "remark": vals[2]}
    # contracts that have a price change in the Summary but no row in the amend table: keep the Summary figure as one row
    amend_nos = {txt(wsA.cell(r, 2).value) for r in range(2, amend_last + 1)}
    extra_amend = []
    for no, h in inputs["price_after"].items():
        g = inputs["price"].get(no)
        if h is None or g is None or h == g or no in amend_nos:
            continue
        if no not in ci_nos:
            contracts_in.setdefault(no, {})["price"] = g
        elif not (isinstance(ci.cell(ci_nos[no], CC["amt"]).value, (int, float)) and abs(ci.cell(ci_nos[no], CC["amt"]).value - g) < 1e-6):
            continue
        lab = inputs["ccy"].get(no, "")
        unit = "IRR" if lab[:1] in ("I", "i") else ("EUR" if lab[:1] in ("€", "E", "e") else ("USD" if lab[:1] in ("$", "U") else ""))
        extra_amend.append((no, "Price Increase" if h > g else "Price Decrease", h - g, unit))
    for k, (no, cat, val, unit) in enumerate(extra_amend, 1):
        r = amend_last + k
        wsA.cell(r, 2, no)
        wsA.cell(r, 3, "Summary")
        wsA.cell(r, 4, "Variation")
        wsA.cell(r, 7, cat)
        wsA.cell(r, 9, val)
        wsA.cell(r, 10, unit)
        wsA.cell(r, 16, "Imported from the Invoicing Status Summary (price after amendments & VOs); no row in the amend table")
    amend_last += len(extra_amend)
    for i in range(100):
        r = S_FIRST + i
        for c in range(16, 20):
            inp(wsS.cell(r, c), "#,##0" if c in (17, 18) else None, A_L if c in (16, 19) else A_R)
    for i, (no, v) in enumerate(sorted(contracts_in.items())):
        r = S_FIRST + i
        wsS.cell(r, 16, no)
        for c, k in ((17, "onacc"), (18, "price"), (19, "remark")):
            if v.get(k) not in (None, ""):
                wsS.cell(r, c, v[k])
    for col, w in {"A": 24, "B": 34, "C": 3, "D": 34, "E": 12, "F": 3, "G": 22, "H": 14, "I": 3, "J": 16, "K": 22, "L": 3,
                   "M": 14, "N": 16, "O": 3, "P": 20, "Q": 19, "R": 26, "S": 44, "T": 3, "U": 56, "V": 10}.items():
        wsS.column_dimensions[col].width = w
    wsS.freeze_panes = "A4"

    style_amend_sheet(wsA, amend_last)

    # ---------------- names ---------------- #
    for n, k in (("c_No", "no"), ("c_Name", "name"), ("c_Contractor", "contractor"), ("c_Type", "type"), ("c_Ccy", "ccy"),
                 ("c_Amt", "amt"), ("c_Usd", "usd"), ("c_Sign", "sign"), ("c_PFin", "pfin"), ("c_CFin", "cfin"),
                 ("c_Status", "status"), ("c_Phys", "phys"), ("c_Wp1", "wp1"), ("c_Wp2", "wp2"), ("c_Wp3", "wp3")):
        name(n, dyn(SH_CI, CL(CC[k]), cfirst, CL(CC["no"])) if CC.get(k) else "Calc!$ZZ$1")
    for n, col in INV_COLS.items():
        name("i_" + n, dyn(SH_INV, col, INV_FIRST, INV_COLS["Ctr"]))
    # payment-order export: columns are found by header text (Settings), data rows start under the header row
    name("DBHdr", "Settings!$E$4")
    name("KeyLen", "Settings!$E$5")
    name("PaidText", "Settings!$E$6")
    name("RateMode", "Settings!$E$7")
    name("USDBasis", "Settings!$E$8")
    name("LblEUR", "Settings!$E$9")
    name("LblUSD", "Settings!$E$10")
    name("CountVar", "Settings!$E$11")
    name("KwSSO", "Settings!$E$12")
    name("KwGPG", "Settings!$E$13")
    name("RT", f"{SH_RATES}!$A$2:$Z$200")
    name("RTH", f"{SH_RATES}!$A$1:$Z$1")
    name("rt_Start", dyn(SH_RATES, CL(rate_heads["Start"]), 2, CL(rate_heads["Start"])))
    name("q_Now", "Calc!$T$1")
    name("usd_Now", "Calc!$U$1")
    name("n_ord", "Calc!$V$1")
    for i, (key, _l, _a) in enumerate(DB_FIELDS):
        m = f"MATCH(SUBSTITUTE(SUBSTITUTE(TRIM(Settings!$B${S_FIRST + i}&\"\"),_xlfn.UNICHAR(8204),\"\"),\" \",\"\"),Stage!$AB$1:$DA$1,0)"
        name("src_" + key, f"INDEX({SH_DB}!$A$1:$BZ$6000,DBHdr+1,{m}):INDEX({SH_DB}!$A$1:$BZ$6000,6000,{m})")
    for n, col in (("st_Src", "G"), ("st_Lab", "H")):
        name(n, dyn("Settings", col, S_FIRST, "G"))
    for n, col in (("s_St", "J"), ("s_Act", "K")):
        name(n, dyn("Settings", col, S_FIRST, "J"))
    for n, col in (("r_Code", "M"), ("r_Lab", "N")):
        name(n, dyn("Settings", col, S_FIRST, "M"))
    for n, col in (("b_No", "P"), ("b_OnAcc", "Q"), ("b_Price", "R"), ("b_Rem", "S")):
        name(n, dyn("Settings", col, S_FIRST, "P"))
    for n, col in (("db_Name", "B"), ("db_Ctr", "C"), ("db_No", "D"), ("db_Scope", "E"), ("db_Type", "F"), ("db_Ccy", "G"),
                   ("db_Orig", "H"), ("db_Remain", "L")):
        name(n, dyn(SH_DBK, col, 2, "D") if dbk_last else "Calc!$ZZ$1")
    for n, col in (("am_No", "B"), ("am_Kind", "R"), ("am_ValCC", "S"), ("am_Usd", "T"), ("am_Mon", "U"), ("am_Day", "V"), ("am_Cnt", "W"),
                   ("am_Type", "D"), ("am_Unit", "J")):
        name(n, dyn(SH_AM, col, 2, "B"))
    name("n_con", "Calc!$B$1")
    name("n_inv", "Calc!$C$1")
    name("n_src", "Calc!$P$1")
    name("n_ext", "Calc!$Q$1")
    name("n_master", "Calc!$R$1")
    name("n_dbx", "Calc!$S$1")

    # ---------------- Master: one row per contract (Contract_Info + extra contracts only found in Invoice _Info) ---------------- #
    MN = ["j", "no", "src", "r1", "name", "ctr", "stscope", "wp1", "wp2", "wp3", "scope", "type", "lbl", "rl", "code", "irr", "facr", "facci", "fac",
          "orig", "amend", "commit", "orig_u", "amend_u", "totinv", "appr", "payinv", "payadv", "payoa", "totpay", "unpaid",
          "treas", "ret", "sso", "gpg", "retu", "sso_u", "gpg_u", "retu_u", "outst", "ninv", "nappr", "remain", "commit_u", "inv_u", "appr_u", "pay_u", "unpaid_u", "treas_u",
          "outst_u", "remain_u", "dbr", "dno", "dfl", "dcum", "sign", "pfin", "cfin", "fin0", "fin", "tmon", "tday", "status", "phys", "finp",
          "remark", "isf", "cum1", "raw1", "fin1", "fl", "cum2", "raw2", "fin2", "rk"]
    MC = {n: CL(1 + i) for i, n in enumerate(MN)}
    for n, c in MC.items():
        mst[f"{c}2"] = n
    TN = {"No": "no", "Name": "name", "Ctr": "ctr", "Scope": "scope", "Type": "type", "Code": "code", "Commit": "commit",
          "TotInv": "totinv", "Appr": "appr", "PayInv": "payinv", "TotPay": "totpay", "Unpaid": "unpaid", "Remain": "remain",
          "InvU": "inv_u", "ApprU": "appr_u", "PayU": "pay_u", "UnpaidU": "unpaid_u", "TreasU": "treas_u", "Status": "status",
          "Phys": "phys", "FinP": "finp", "NInv": "ninv", "Fac": "fac", "FacCI": "facci", "Sso": "sso", "Gpg": "gpg", "RetU": "retu",
          "SsoU": "sso_u", "GpgU": "gpg_u", "OutstU": "outst_u", "Amend": "amend", "Rk": "rk", "Raw1": "raw1", "Fin1": "fin1", "Fin2": "fin2"}
    M0, M1 = 3, 2 + CAP_M
    for n, k in TN.items():
        name("t_" + n, f"Master!${MC[k]}${M0}:${MC[k]}${M1}")
    name("m_No", f"Master!${MC['no']}${M0}:${MC['no']}${M1}")
    name("m_Ctr", f"Master!${MC['ctr']}${M0}:${MC['ctr']}${M1}")
    name("m_NoList", f"Master!${MC['no']}${M0}:INDEX(Master!${MC['no']}${M0}:${MC['no']}${M1},MAX(1,n_master))")

    # ---------------- StageI: one row per Invoice _Info row ---------------- #
    IC = {n: CL(1 + i) for i, n in enumerate(["i", "v", "ctr", "eff", "rl", "dt", "q", "fr", "cfc", "fac", "adv", "inv_u", "pay_u", "gr_u",
                                                "st", "tr_u", "appr_u", "first", "ext", "extcum", "bad", "sel", "cum"])}
    for n, c in IC.items():
        sti[f"{c}1"] = n
    IR = lambda n: f"StageI!${IC[n]}$2:${IC[n]}${CAP_I + 1}"
    for r in range(2, CAP_I + 2):
        f = lambda n: f"{IC[n]}{r}"
        ix = lambda nm: f"INDEX({nm},{f('i')})"
        V = f("v")
        sti[f("i")] = r - 1
        sti[f("v")] = f"=IF({f('i')}<=n_inv,1,0)"
        sti[f("ctr")] = f'=IF({V}=0,"",TRIM({ix("i_Ctr")}&""))'
        own = f'TRIM({ix("i_Ccy")}&"")'
        sti[f("eff")] = f'=IF({V}=0,"",IF({own}<>"",{own},IFERROR(TRIM(INDEX(i_Ccy,MATCH({f("ctr")},i_Ctr,0))&""),"")))'
        e1 = f'LEFT({f("eff")},1)'
        sti[f("rl")] = (f'=IF({V}=0,"",IF(ISNUMBER(MATCH({f("eff")},RTH,0)),{f("eff")},IF({e1}="I","IRR",'
                        f'IF(OR({e1}="€",UPPER({e1})="E"),LblEUR,IF(OR({e1}="$",UPPER({e1})="U"),LblUSD,"")))))')
        sti[f("dt")] = f'=IF({V}=0,0,IF(RateMode="As-of date",Calc!$B$6,IF(ISNUMBER({ix("i_Date")}),{ix("i_Date")},Calc!$B$6)))'
        sti[f("q")] = f'=IF({V}=0,1,IFERROR(MATCH({f("dt")},rt_Start,1),1))'
        rl1 = f'LEFT({f("rl")},1)'
        sti[f("fr")] = (f'=IF(OR({V}=0,{f("rl")}=""),0,IF({rl1}="€",IFERROR(INDEX(RT,{f("q")},MATCH("€ to $",RTH,0)),0),'
                        f'IF({rl1}="$",1,IFERROR(1/INDEX(RT,{f("q")},MATCH(USDBasis,RTH,0)),0))))')
        sti[f("cfc")] = f'=IF({V}=0,0,IFERROR(INDEX(t_FacCI,MATCH({f("ctr")},m_No,0)),0))'
        sti[f("fac")] = f'=IF({f("cfc")}>0,{f("cfc")},{f("fr")})'
        sti[f("adv")] = f'=IF({V}=0,0,IF(TRIM({ix("i_Inv")}&"")="Advance",1,0))'
        sti[f("inv_u")] = f'=IF({V}=0,0,IF({ix("i_Date")}="WPA",0,N({ix("i_NetVat")})*{f("fac")}))'
        sti[f("pay_u")] = f'=IF({V}=0,0,N({ix("i_Pay")})*{f("fac")})'
        sti[f("gr_u")] = f'=IF({V}=0,0,N({ix("i_Gross")})*{f("fac")})'
        p = f'TRIM({ix("i_St")}&"")'
        sti[f("st")] = (f'=IF({V}=0,"",IF(UPPER({p})="PAID","Paid",IF(UPPER(LEFT({p},8))="TREASURY","Treasury",'
                        f'IF(UPPER(LEFT({p},7))="FINANCE","Finance","Other"))))')
        sti[f("tr_u")] = f'=IF({f("st")}="Treasury",{f("inv_u")}+{f("adv")}*{f("gr_u")}-{f("pay_u")},0)'
        sti[f("appr_u")] = f'=IF({f("st")}="Other",0,{f("inv_u")})'
        sti[f("first")] = f'=IF(AND({V}=1,{f("ctr")}<>"",{f("ctr")}<>"0"),IF(COUNTIF(${IC["ctr"]}$2:{f("ctr")},{f("ctr")})=1,1,0),0)'
        sti[f("ext")] = f'=IF({f("first")}=1,IF(OR(ISNUMBER(MATCH({f("ctr")},c_No,0)),ISNUMBER(MATCH({f("ctr")},db_No,0))),0,1),0)'
        sti[f("extcum")] = f'={f("ext")}' if r == 2 else f'={IC["extcum"]}{r - 1}+{f("ext")}'
        sti[f("bad")] = f'=IF({V}=0,0,IF(N({ix("i_NetVat")})<>0,IF({f("fac")}>0,0,1),0))'
        sti[f("sel")] = f'=IF(AND({V}=1,Calc!$B$3<>"",{f("ctr")}=Calc!$B$3),1,0)'
        sti[f("cum")] = f'={f("sel")}' if r == 2 else f'={IC["cum"]}{r - 1}+{f("sel")}'
    for cell in sti._cells.values():
        cell.font = fnt(9)

    # ---------------- Stage: one row per payment order ---------------- #
    SC = {n: CL(1 + i) for i, n in enumerate(["i", "v", "rawk", "key", "ctr", "ccy", "amt", "irr0", "paid", "pccy", "st", "dd", "pd", "pdn",
                                                "qd", "qp", "cf", "cc", "ksso", "kgpg", "fa", "irr", "usd", "pirr", "pusd", "ua", "ofirst", "ocum", "sel", "cum"])}
    for n, c in SC.items():
        stg[f"{c}1"] = n
    for k in range(78):          # normalised header of the export (zero-width joiners and spaces removed)
        stg.cell(1, 28 + k, f'=SUBSTITUTE(SUBSTITUTE(TRIM(INDEX({SH_DB}!$A$1:$BZ$6000,DBHdr,{k + 1})&""),_xlfn.UNICHAR(8204),"")," ","")')
    USD_AT = lambda q: f'INDEX(RT,{q},MATCH(USDBasis,RTH,0))'
    IRATE = lambda c, q: (f'IF({c}="IRR",1,IF({c}="AED",IFERROR({USD_AT(q)}/3.6725,0),'
                          f'IFERROR(INDEX(RT,{q},MATCH(INDEX(r_Lab,MATCH({c},r_Code,0)),RTH,0)),0)))')
    for r in range(2, CAP_SRC + 2):
        f = lambda n: f"{SC[n]}{r}"
        ix = lambda nm: f"INDEX({nm},{f('i')})"
        v0 = f'=IF({f("v")}=0,"",'
        stg[f("i")] = r - 1
        stg[f("v")] = f"=IF({f('i')}<=n_src,1,0)"
        raw15 = f'LEFT(TRIM({ix("src_contract")}&""),KeyLen)'
        stg[f("rawk")] = f'{v0}IF(RIGHT({raw15},1)="-",LEFT({raw15},LEN({raw15})-1),{raw15}))'
        stg[f("key")] = f'{v0}IF(AND({f("rawk")}<>"",ISNUMBER(MATCH({f("rawk")},m_No,0))),{f("rawk")},"Others"))'
        stg[f("ctr")] = f'{v0}IF({f("key")}="Others","Others",IFERROR(INDEX(m_Ctr,MATCH({f("key")},m_No,0)),"Others")))'
        stg[f("ccy")] = f'{v0}UPPER(TRIM({ix("src_invccy")}&"")))'
        stg[f("amt")] = f'{v0}N({ix("src_amount")}))'
        stg[f("irr0")] = f'{v0}N({ix("src_amountirr")}))'
        stg[f("paid")] = f'{v0}N({ix("src_paid")}))'
        stg[f("pccy")] = f'{v0}UPPER(TRIM({ix("src_payccy")}&"")))'
        stg[f("st")] = (f'{v0}IF(TRIM({ix("src_paystatus")}&"")=PaidText,"Paid",'
                        f'IFERROR(INDEX(st_Lab,MATCH(TRIM({ix("src_stage")}&""),st_Src,0)),"Other")))')
        stg[f("dd")] = f'{v0}IF(ISNUMBER({ix("src_docdate")}),{ix("src_docdate")},""))'
        stg[f("pd")] = f'{v0}IF(ISNUMBER({ix("src_paydate")}),{ix("src_paydate")},""))'
        stg[f("pdn")] = f'=IF({f("v")}=0,0,IF(AND(ISNUMBER({f("pd")}),{f("paid")}>0),{f("pd")},0))'
        stg[f("qd")] = f'=IF({f("v")}=0,1,IFERROR(MATCH(IF(RateMode="As-of date",Calc!$B$6,IF(ISNUMBER({f("dd")}),{f("dd")},Calc!$B$6)),rt_Start,1),1))'
        stg[f("qp")] = f'=IF({f("v")}=0,1,IFERROR(MATCH(IF(RateMode="As-of date",Calc!$B$6,IF(ISNUMBER({f("pd")}),{f("pd")},Calc!$B$6)),rt_Start,1),1))'
        stg[f("cf")] = f'=IF({f("v")}=0,0,IFERROR(INDEX(t_FacCI,MATCH({f("key")},m_No,0)),0))'
        stg[f("cc")] = f'{v0}IFERROR(INDEX(t_Code,MATCH({f("key")},m_No,0))&"",""))'
        NK = lambda x: f'SUBSTITUTE(SUBSTITUTE({x},_xlfn.UNICHAR(8204),"")," ","")'
        dsc = f'{NK(ix("src_desc") + chr(38) + chr(34) + chr(34))}'
        for k_, kw_ in (("ksso", "KwSSO"), ("kgpg", "KwGPG")):
            stg[f(k_)] = f'=IF({f("v")}=0,0,IF(AND({kw_}<>"",ISNUMBER(SEARCH({NK(kw_ + chr(38) + chr(34) + chr(34))},{dsc}))),1,0))'
        stg[f("fa")] = f'{v0}IFERROR(INDEX(s_Act,MATCH({f("st")},s_St,0)),0))'
        stg[f("irr")] = f'{v0}IF({f("irr0")}<>0,{f("irr0")},{f("amt")}*{IRATE(f("ccy"), f("qd"))}))'
        cr = lambda q: f'INDEX(RT,{q},MATCH("€ to $",RTH,0))'
        stg[f("usd")] = (f'{v0}IFERROR(IF(AND({f("cf")}>0,{f("ccy")}={f("cc")}),{f("amt")}*{f("cf")},IF({f("amt")}=0,{f("irr")}/{USD_AT(f("qd"))},IF({f("ccy")}="USD",{f("amt")},'
                         f'IF({f("ccy")}="EUR",{f("amt")}*{cr(f("qd"))},IF({f("ccy")}="AED",{f("amt")}/3.6725,{f("irr")}/{USD_AT(f("qd"))}))))),0))')
        stg[f("pirr")] = f'{v0}{f("paid")}*{IRATE(f("pccy"), f("qp"))})'
        stg[f("pusd")] = (f'{v0}IFERROR(IF({f("paid")}=0,0,IF(AND({f("cf")}>0,{f("pccy")}={f("cc")}),{f("paid")}*{f("cf")},IF({f("pccy")}="USD",{f("paid")},IF({f("pccy")}="EUR",{f("paid")}*{cr(f("qp"))},'
                          f'IF({f("pccy")}="AED",{f("paid")}/3.6725,{f("pirr")}/{USD_AT(f("qp"))}))))),0))')
        stg[f("ua")] = f'{v0}{f("usd")}*{f("fa")})'
        lk = f'AND(LEFT({f("rawk")},2)="SO",MID({f("rawk")},3,1)="-",MID({f("rawk")},7,1)="-")'
        stg[f("ofirst")] = (f'=IF({f("v")}=0,0,IF(AND({lk},ISNA(MATCH({f("rawk")},c_No,0)),ISNA(MATCH({f("rawk")},db_No,0)),'
                            f'ISNA(MATCH({f("rawk")},i_Ctr,0))),IF(COUNTIF(${SC["rawk"]}$2:{f("rawk")},{f("rawk")})=1,1,0),0))')
        stg[f("ocum")] = f'={f("ofirst")}' if r == 2 else f'={SC["ocum"]}{r - 1}+{f("ofirst")}'
        stg[f("sel")] = f'=IF(AND({f("v")}=1,Calc!$B$3<>"",{f("key")}=Calc!$B$3),1,0)'
        stg[f("cum")] = f"={f('sel')}" if r == 2 else f"={SC['cum']}{r - 1}+{f('sel')}"
    SR = lambda n: f"Stage!${SC[n]}$2:${SC[n]}${CAP_SRC + 1}"
    for cell in stg._cells.values():
        cell.font = fnt(9)

    # ---------------- Master formulas ---------------- #
    NOT_OK = lambda x: f'OR({x}="",{x}="0",{x}="no found",{x}="not found")'
    for r in range(M0, M1 + 1):
        j = r - 2
        m = lambda n: f"{MC[n]}{r}"
        mst[m("j")] = j
        dcr = f"${MC['dcum']}${M0}:${MC['dcum']}${M1}"
        mst[m("no")] = (f'=IF({m("j")}<=n_con,IFERROR(INDEX(c_No,{m("j")})&"",""),IF({m("j")}<=n_con+n_dbx,'
                        f'IFERROR(INDEX(db_No,MATCH({m("j")}-n_con,{dcr},0))&"",""),IF({m("j")}<=n_master,'
                        f'IF({m("j")}<=n_con+n_dbx+n_ext,IFERROR(INDEX(i_Ctr,MATCH({m("j")}-n_con-n_dbx,{IR("extcum")},0))&"",""),'
                        f'IFERROR(INDEX({SR("rawk")},MATCH({m("j")}-n_con-n_dbx-n_ext,{SR("ocum")},0))&"","")),"")))')
        mst[m("src")] = (f'=IF({m("no")}="","",IF({m("j")}<=n_con,"CI",IF({m("j")}<=n_con+n_dbx,"DB",'
                         f'IF({m("j")}<=n_con+n_dbx+n_ext,"Status","Orders"))))')
        osup = f'IFERROR(INDEX(src_supplier,MATCH({m("no")},{SR("rawk")},0))&"","")'
        mst[m("dbr")] = f'=IF({m("no")}="",0,IFERROR(MATCH({m("no")},db_No,0),0))'
        mst[m("dno")] = f'=IF({m("j")}<=ROWS(db_No),IFERROR(INDEX(db_No,{m("j")})&"",""),"")'
        mst[m("dfl")] = (f'=IF({m("dno")}="",0,IF(ISNUMBER(MATCH({m("dno")},c_No,0)),0,'
                         f'IF(COUNTIF(${MC["dno"]}${M0}:{MC["dno"]}{r},{m("dno")})=1,1,0)))')
        mst[m("dcum")] = f'={m("dfl")}' if r == M0 else f'={MC["dcum"]}{r - 1}+{m("dfl")}'
        mst[m("r1")] = f'=IF({m("no")}="",0,IFERROR(MATCH({m("no")},i_Ctr,0),0))'
        mst[m("stscope")] = f'=IF({m("r1")}>0,IFERROR(INDEX(i_Scope,{m("r1")})&"",""),"")'
        for k, nm in (("wp1", "c_Wp1"), ("wp2", "c_Wp2"), ("wp3", "c_Wp3")):
            mst[m(k)] = f'=IF({m("src")}="CI",IFERROR(INDEX({nm},{m("j")})&"",""),"")'
        dbs = f'IFERROR(INDEX(db_Scope,{m("dbr")})&"","")'
        mst[m("scope")] = (f'=IF(NOT({NOT_OK(m("wp1"))}),{m("wp1")},IF(NOT({NOT_OK(m("wp2"))}),{m("wp2")},'
                           f'IF(NOT({NOT_OK(m("wp3"))}),{m("wp3")},IF({dbs}<>"",{dbs},{m("stscope")}))))')
        mst[m("name")] = (f'=IF({m("no")}="","",IF({m("src")}="CI",IFERROR(INDEX(c_Name,{m("j")})&"",""),'
                          f'IF({m("src")}="DB",IFERROR(INDEX(db_Name,{m("dbr")})&"",""),IF({m("src")}="Orders",{osup},{m("stscope")}))))')
        mst[m("ctr")] = (f'=IF({m("no")}="","",IF({m("src")}="CI",IFERROR(INDEX(c_Contractor,{m("j")})&"",""),'
                         f'IF({m("src")}="DB",IFERROR(INDEX(db_Ctr,{m("dbr")})&"",""),IF({m("src")}="Orders",{osup},'
                         f'IF({m("r1")}>0,IFERROR(INDEX(i_Contractor,{m("r1")})&"",""),"")))))')
        mst[m("type")] = (f'=IF({m("src")}="CI",IFERROR(INDEX(c_Type,{m("j")})&"",""),'
                          f'IF({m("src")}="DB",IFERROR(INDEX(db_Type,{m("dbr")})&"",""),""))')
        fb = (f'IF({m("src")}="CI",IFERROR(TRIM(INDEX(c_Ccy,{m("j")})&""),""),'
              f'IF({m("src")}="DB",IFERROR(TRIM(INDEX(db_Ccy,{m("dbr")})&""),""),'
              f'IF({m("src")}="Orders",IFERROR(INDEX({SR("ccy")},MATCH({m("no")},{SR("rawk")},0))&"",""),"")))')
        mst[m("lbl")] = (f'=IF({m("no")}="","",IF({m("r1")}>0,IF(TRIM(INDEX(i_Ccy,{m("r1")})&"")<>"",'
                         f'TRIM(INDEX(i_Ccy,{m("r1")})&""),{fb}),{fb}))')
        l1 = f'LEFT({m("lbl")},1)'
        mst[m("rl")] = (f'=IF({m("lbl")}="","",IF(ISNUMBER(MATCH({m("lbl")},RTH,0)),{m("lbl")},IF({l1}="I","IRR",'
                        f'IF(OR({l1}="€",UPPER({l1})="E"),LblEUR,IF(OR({l1}="$",UPPER({l1})="U"),LblUSD,"")))))')
        r1_ = f'LEFT({m("rl")},1)'
        mst[m("code")] = (f'=IF({m("rl")}="","",IF({m("rl")}="IRR","IRR",IF({r1_}="€","EUR",IF({r1_}="$","USD",{m("rl")}))))')
        mst[m("irr")] = f'=IF({m("rl")}="",0,IFERROR(INDEX(RT,q_Now,MATCH({m("rl")},RTH,0)),0))'
        mst[m("facr")] = (f'=IF({m("rl")}="",0,IF({r1_}="€",IFERROR(INDEX(RT,q_Now,MATCH("€ to $",RTH,0)),0),'
                          f'IF({r1_}="$",1,IF(usd_Now>0,1/usd_Now,0))))')
        # USD per 1 unit of the contract currency from Contract_Info itself (USD_Equvalent / Contract_Amount), no Rates involved
        mst[m("facci")] = (f'=IF({m("src")}="CI",IFERROR(IF(AND(ISNUMBER(INDEX(c_Usd,{m("j")})),N(INDEX(c_Amt,{m("j")}))>0,'
                           f'N(INDEX(c_Usd,{m("j")}))>0),INDEX(c_Usd,{m("j")})/INDEX(c_Amt,{m("j")}),0),0),0)')
        mst[m("fac")] = f'=IF({m("facci")}>0,{m("facci")},{m("facr")})'
        G = lambda body: f'=IF({m("no")}="","",{body})'
        no = m("no")
        mst[m("orig")] = G(f'IF({m("src")}="CI",IFERROR(N(INDEX(c_Amt,{m("j")})),0),IF({m("src")}="DB",IFERROR(N(INDEX(db_Orig,{m("dbr")})),0),'
                           f'N(IFERROR(INDEX(b_Price,MATCH({no},b_No,0)),0))))')
        mst[m("amend")] = G(f'SUMIFS(am_ValCC,am_No,{no})')
        mst[m("commit")] = G(f'{m("orig")}+{m("amend")}')
        mst[m("orig_u")] = G(f'IF({m("facci")}>0,IFERROR(INDEX(c_Usd,{m("j")}),0),{m("orig")}*{m("facr")})')
        mst[m("amend_u")] = G(f'SUMIFS(am_Usd,am_No,{no})')
        mst[m("totinv")] = G(f'SUMIFS(i_NetVat,i_Ctr,{no})-SUMIFS(i_NetVat,i_Ctr,{no},i_Date,"WPA")')
        mst[m("appr")] = G(f'SUMIFS(i_NetVat,i_Ctr,{no},i_St,"Finance*")+SUMIFS(i_NetVat,i_Ctr,{no},i_St,"Treasury*")+SUMIFS(i_NetVat,i_Ctr,{no},i_St,"Paid")')
        mst[m("payinv")] = G(f'SUMIFS(i_Pay,i_Ctr,{no})-SUMIFS(i_Pay,i_Ctr,{no},i_Inv,"Advance")')
        mst[m("payadv")] = G(f'SUMIFS(i_Pay,i_Ctr,{no},i_Inv,"Advance")')
        mst[m("payoa")] = G(f'N(IFERROR(INDEX(b_OnAcc,MATCH({no},b_No,0)),0))')
        mst[m("totpay")] = G(f'{m("payinv")}+{m("payadv")}+{m("payoa")}')
        mst[m("unpaid")] = G(f'MAX(0,{m("totinv")}-{m("payinv")}-{m("payoa")})')
        mst[m("treas")] = G(f'SUMIFS(i_NetVat,i_Ctr,{no},i_St,"Treasury*")+SUMIFS(i_Gross,i_Ctr,{no},i_St,"Treasury*",i_Inv,"Advance")-SUMIFS(i_Pay,i_Ctr,{no},i_St,"Treasury*")')
        U_ = SR("usd")
        mst[m("sso_u")] = G(f'SUMIFS({U_},{SR("key")},{no},{SR("ksso")},1)')
        mst[m("gpg_u")] = G(f'SUMIFS({U_},{SR("key")},{no},{SR("kgpg")},1)')
        mst[m("retu_u")] = G(f'SUMIFS({U_},{SR("key")},{no},{SR("ksso")},1,{SR("st")},"<>Paid")+SUMIFS({U_},{SR("key")},{no},{SR("kgpg")},1,{SR("st")},"<>Paid")')
        for k_, b_ in (("sso", "sso_u"), ("gpg", "gpg_u"), ("retu", "retu_u")):
            mst[m(k_)] = G(f'IF({m("fac")}>0,{m(b_)}/{m("fac")},0)')
        mst[m("ret")] = G(f'{m("sso")}+{m("gpg")}')
        mst[m("outst")] = G(f'{m("unpaid")}+{m("retu")}')
        mst[m("ninv")] = G(f'COUNTIF(i_Ctr,{no})-COUNTIFS(i_Ctr,{no},i_Inv,"Advance")')
        mst[m("nappr")] = G(f'MAX(0,COUNTIFS(i_Ctr,{no},i_St,"Finance*")+COUNTIFS(i_Ctr,{no},i_St,"Treasury*")+COUNTIFS(i_Ctr,{no},i_St,"Paid")-COUNTIFS(i_Ctr,{no},i_Inv,"Advance"))')
        mst[m("remain")] = G(f'IF({m("dbr")}>0,IF(ISNUMBER(INDEX(db_Remain,{m("dbr")})),INDEX(db_Remain,{m("dbr")}),""),"")')
        mst[m("commit_u")] = G(f'{m("orig_u")}+{m("amend_u")}')
        mst[m("inv_u")] = G(f'SUMIFS({IR("inv_u")},{IR("ctr")},{no})')
        mst[m("appr_u")] = G(f'SUMIFS({IR("appr_u")},{IR("ctr")},{no})')
        mst[m("pay_u")] = G(f'SUMIFS({IR("pay_u")},{IR("ctr")},{no})+{m("payoa")}*{m("fac")}')
        mst[m("unpaid_u")] = G(f'MAX(0,{m("inv_u")}-SUMIFS({IR("pay_u")},{IR("ctr")},{no},{IR("adv")},0)-{m("payoa")}*{m("fac")})')
        mst[m("treas_u")] = G(f'SUMIFS({IR("tr_u")},{IR("ctr")},{no})')
        mst[m("outst_u")] = G(f'{m("unpaid_u")}+{m("retu_u")}')
        mst[m("remain_u")] = G(f'IF({m("remain")}="","",{m("remain")}*{m("fac")})')
        for k, nm in (("sign", "c_Sign"), ("pfin", "c_PFin"), ("cfin", "c_CFin"), ("phys", "c_Phys")):
            mst[m(k)] = f'=IF({m("src")}="CI",IFERROR(IF(ISNUMBER(INDEX({nm},{m("j")})),INDEX({nm},{m("j")}),""),""),"")'
        mst[m("fin0")] = f'=IF(ISNUMBER({m("pfin")}),{m("pfin")},IF(ISNUMBER({m("cfin")}),{m("cfin")},""))'
        mst[m("tmon")] = G(f'SUMIFS(am_Mon,am_No,{no},am_Cnt,1)')
        mst[m("tday")] = G(f'SUMIFS(am_Day,am_No,{no},am_Cnt,1)')
        mst[m("fin")] = f'=IF(ISNUMBER({m("fin0")}),IF(N({m("tmon")})+N({m("tday")})>0,IFERROR(EDATE({m("fin0")},N({m("tmon")}))+N({m("tday")}),{m("fin0")}),{m("fin0")}),"")'
        mst[m("status")] = f'=IF({m("src")}="CI",IFERROR(INDEX(c_Status,{m("j")})&"",""),"")'
        mst[m("finp")] = G(f'IF({m("commit")}>0,{m("totpay")}/{m("commit")},"")')
        mst[m("remark")] = G(f'IFERROR(INDEX(b_Rem,MATCH({no},b_No,0))&"","")')
        # drop-down helpers
        E = MC["ctr"]
        mst[m("isf")] = f'=IF(OR({no}="",{m("ctr")}=""),0,IF(COUNTIF(${E}${M0}:{E}{r},{m("ctr")})=1,1,0))'
        mst[m("cum1")] = f'={m("isf")}' if r == M0 else f'={MC["cum1"]}{r - 1}+{m("isf")}'
        mst[m("raw1")] = f'=IFERROR(INDEX(${E}${M0}:${E}${M1},MATCH({m("j")},${MC["cum1"]}${M0}:${MC["cum1"]}${M1},0)),"")'
        mst[m("fin1")] = '="Others"' if r == M0 else f'={MC["raw1"]}{r - 1}'
        flt, kw = "Calc!$B$4", "Calc!$B$5"
        mst[m("fl")] = (f'=IF({no}="",0,IF(AND(OR({flt}="",{m("ctr")}={flt}),OR({kw}="",ISNUMBER(SEARCH({kw},'
                        f'{m("ctr")}&" "&{no}&" "&{m("name")}&" "&{m("scope")})))),1,0))')
        mst[m("cum2")] = f'={m("fl")}' if r == M0 else f'={MC["cum2"]}{r - 1}+{m("fl")}'
        B_ = MC["no"]
        mst[m("raw2")] = f'=IFERROR(INDEX(${B_}${M0}:${B_}${M1},MATCH({m("j")},${MC["cum2"]}${M0}:${MC["cum2"]}${M1},0)),"")'
        shw = f'OR({flt}="",{flt}="Others")'
        mst[m("fin2")] = (f'=IF({shw},"Others",{m("raw2")})' if r == M0 else
                          f'=IF({shw},IF({m("j")}=1,"Others",{MC["raw2"]}{r - 1}),{m("raw2")})')
        mst[m("rk")] = f'=IF(N({m("inv_u")})>0,{m("inv_u")}+ROW()/1000000,0)'
    for cell in mst._cells.values():
        cell.font = fnt(9)
    name("dd_Contractors", f'OFFSET(Master!${MC["fin1"]}${M0},0,0,MAX(1,COUNTIF(Master!${MC["fin1"]}${M0}:${MC["fin1"]}${M1},"?*")),1)')
    name("dd_Contracts", f'OFFSET(Master!${MC["fin2"]}${M0},0,0,MAX(1,COUNTIF(Master!${MC["fin2"]}${M0}:${MC["fin2"]}${M1},"?*")),1)')

    # ---------------- Calc: selection ---------------- #
    for (sheet, key, first), cell in lasts.items():
        q = f"'{sheet}'!" if " " in sheet else f"{sheet}!"
        k = f"{q}${key}${first}:${key}${first + 20000}"
        calc[cell.split("!")[1].replace("$", "")] = f'=MAX(1,SUMPRODUCT(MAX(({k}<>"")*ROW({k})))-{first - 1})'
    calc["P1"] = f'=MAX(0,SUMPRODUCT(MAX((src_order<>"")*ROW(src_order)))-DBHdr)'
    calc["Q1"] = f'=MAX(IF(MAX({IR("extcum")})>0,MAX({IR("extcum")}),0),0)'
    calc["S1"] = f'=MAX(0,MAX(Master!${MC["dcum"]}${M0}:${MC["dcum"]}${M1}))'
    calc["V1"] = f'=MAX(0,MAX({SR("ocum")}))'
    calc["T1"] = '=IFERROR(MATCH(Calc!$B$6,rt_Start,1),1)'
    calc["U1"] = '=IFERROR(INDEX(RT,T1,MATCH(USDBasis,RTH,0)),0)'
    calc["R1"] = f'=n_con+n_dbx+n_ext+n_ord'
    calc.column_dimensions["A"].width = 38
    calc.column_dimensions["B"].width = 24
    QC = f"'{SH_CARD}'!"
    CELL_CTR, CELL_NO, CELL_KW, CELL_ASOF, CELL_VIEW = "B6", "D6", "G6", "I6", "K6"
    S, row = {}, [3]

    def put(key, label, formula, nf=None):
        r = row[0]
        calc.cell(r, 1, label)
        c = calc.cell(r, 2, formula)
        if nf:
            c.number_format = nf
        S[key] = f"Calc!$B${r}"
        S["_" + key] = f"$B${r}"
        row[0] += 1
    L = lambda k: S["_" + k]
    put("sel", "Selected", f'=IF(TRIM({QC}${CELL_NO[0]}${CELL_NO[1:]})<>"",TRIM({QC}${CELL_NO[0]}${CELL_NO[1:]}),IF(TRIM({QC}${CELL_CTR[0]}${CELL_CTR[1:]})="Others","Others",""))')
    put("flt", "Contractor filter", f'=TRIM({QC}${CELL_CTR[0]}${CELL_CTR[1:]})')
    put("kw", "Keyword", f'=TRIM({QC}${CELL_KW[0]}${CELL_KW[1:]})')
    put("asof", "As-of date", f'=IF(ISNUMBER({QC}${CELL_ASOF[0]}${CELL_ASOF[1:]}),{QC}${CELL_ASOF[0]}${CELL_ASOF[1:]},TODAY())', NF_DATE)
    put("view", "List view", f'=IF({L("sel")}="Others","Orders",IF({QC}${CELL_VIEW[0]}${CELL_VIEW[1:]}="Payment orders","Orders","Invoices"))')
    put("idx", "Row in Master (0 missing, -1 none, -2 Others)",
        f'=IF({L("sel")}="",-1,IF({L("sel")}="Others",-2,IFERROR(MATCH({L("sel")},m_No,0),0)))')
    for k_, lab, tn, nf in (("name", "Contract name", "Name", None), ("ctr", "Contractor", "Ctr", None), ("type", "Type", "Type", None),
                            ("scope", "Scope", "Scope", None), ("code", "Currency", "Code", None), ("commit", "Commitment", "Commit", "#,##0"),
                            ("totinv", "Invoiced", "TotInv", "#,##0"), ("appr", "Certified", "Appr", "#,##0"),
                            ("totpay", "Paid", "TotPay", "#,##0"), ("unpaid", "Unpaid", "Unpaid", "#,##0"),
                            ("remain", "Remaining budget", "Remain", "#,##0"), ("payinv", "Paid on invoices", "PayInv", "#,##0"),
                            ("status", "Status", "Status", None), ("phys_raw", "Physical progress", "Phys", NF_PCT),
                            ("finp", "Financial progress", "FinP", NF_PCT), ("ninv", "Invoices", "NInv", "0")):
        put(k_, lab, f'=IF({L("idx")}>0,INDEX(t_{tn},{L("idx")}),"")', nf)
    for k_, lab, col, nf in (("orig", "Original price", "orig", "#,##0"), ("amend", "Amendments", "amend", "#,##0"),
                             ("payadv", "Advance paid", "payadv", "#,##0"),
                             ("payoa", "Paid on account", "payoa", "#,##0"), ("treas", "In Treasury", "treas", "#,##0"),
                             ("ret", "Retentions / misc.", "ret", "#,##0"), ("outst", "Total outstanding", "outst", "#,##0"),
                             ("nappr", "Approved invoices", "nappr", "0"), ("commit_u", "Commitment USD", "commit_u", "#,##0"),
                             ("inv_u", "Invoiced USD", "inv_u", "#,##0"), ("appr_u", "Certified USD", "appr_u", "#,##0"),
                             ("pay_u", "Paid USD", "pay_u", "#,##0"), ("unpaid_u", "Unpaid USD", "unpaid_u", "#,##0"),
                             ("remain_u", "Remaining USD", "remain_u", "#,##0"), ("sso", "SSO retention", "sso", "#,##0"), ("gpg", "GPG retention", "gpg", "#,##0"),
                             ("fin0", "Original finish date", "fin0", NF_DATE), ("tmon", "Months added", "tmon", "0"), ("tday", "Days added", "tday", "0"),
                             ("sign", "Signing date", "sign", NF_DATE),
                             ("pfin", "Planned finish", "pfin", NF_DATE), ("fin", "Finish date used", "fin", NF_DATE),
                             ("remark", "Remark", "remark", None)):
        put(k_, lab, f'=IF({L("idx")}>0,INDEX(Master!${MC[col]}${M0}:${MC[col]}${M1},{L("idx")}),"")', nf)
    put("lastd", "Last payment date (payment orders)", f'=IF({L("sel")}="",0,SUMPRODUCT(MAX(({SR("key")}={L("sel")})*{SR("pdn")})))', NF_DATE)
    put("lasta", "Last payment amount USD", f'=IF({L("lastd")}>0,SUMIFS({SR("pusd")},{SR("key")},{L("sel")},{SR("pdn")},{L("lastd")}),0)', "#,##0")
    put("time", "Time progress",
        f'=IF(AND(ISNUMBER({L("sign")}),ISNUMBER({L("fin")})),IF({L("fin")}>{L("sign")},'
        f'MIN(1,MAX(0,({L("asof")}-{L("sign")})/({L("fin")}-{L("sign")}))),"n/a"),"n/a")', NF_PCT)
    put("phys", "Physical progress used", f'=IF(ISNUMBER({L("phys_raw")}),{L("phys_raw")},"n/a")', NF_PCT)
    put("daysleft", "Days to finish", f'=IF(ISNUMBER({L("fin")}),{L("fin")}-{L("asof")},"")', "0")
    put("daystxt", "Schedule text",
        f'=IF({L("daysleft")}="","",IF({L("daysleft")}>=0,{L("daysleft")}&" days to finish",-{L("daysleft")}&" days past finish"))')
    put("n_list_i", "Invoice rows for selection", f'=IF({L("sel")}="",0,MAX({IR("cum")}))', "0")
    put("n_list_o", "Order rows for selection", f'=IF({L("sel")}="",0,MAX({SR("cum")}))', "0")
    put("n_list", "Rows in the chosen view", f'=IF({L("view")}="Invoices",{L("n_list_i")},{L("n_list_o")})', "0")
    put("o_usd", "Orders in USD (selection)", f'=IF({L("sel")}="",0,SUMIFS({SR("ua")},{SR("key")},{L("sel")}))', "#,##0")
    put("n_bad_i", "Invoice rows with unknown currency", f'=SUM({IR("bad")})', "0")

    # list index table: k-th row of the selection
    LC = {n: CL(7 + i) for i, n in enumerate(["k", "xi", "xo", "x"])}
    for n, c in LC.items():
        calc[f"{c}2"] = n
    for i in range(1, CAP_ROWS + 1):
        r = 2 + i
        calc[f"{LC['k']}{r}"] = i
        calc[f"{LC['xi']}{r}"] = f'=IF({L("sel")}="","",IFERROR(MATCH({LC["k"]}{r},{IR("cum")},0),""))'
        calc[f"{LC['xo']}{r}"] = f'=IF({L("sel")}="","",IFERROR(MATCH({LC["k"]}{r},{SR("cum")},0),""))'
        calc[f"{LC['x']}{r}"] = f'=IF({L("view")}="Invoices",{LC["xi"]}{r},{LC["xo"]}{r})'

    # ---------------- Calc: dashboard tables ---------------- #
    nxt = [12]

    def alloc(ns):
        d = {n: CL(nxt[0] + i) for i, n in enumerate(ns)}
        nxt[0] += len(ns) + 1
        return d
    P = alloc(["i", "a", "b", "lab", "inv", "paid", "cinv", "cpaid"])
    put("g_t0", "First document date", f'=IF(COUNT({SR("dd")})>0,MIN({SR("dd")}),"")', NF_DATE)
    put("g_t1", "Last date", f'=IF({L("g_t0")}="","",MAX(MAX({SR("dd")}),IF(COUNT({SR("pd")})>0,MAX({SR("pd")}),0)))', NF_DATE)
    put("g_w", "Period width (days)", f'=IF({L("g_t0")}="","",MAX(1,({L("g_t1")}-{L("g_t0")})/24))', "0.0")
    for n, h in zip(P, ["#", "from", "to", "label", "invoiced USD", "paid USD", "cumulative invoiced", "cumulative paid"]):
        calc[f"{P[n]}2"] = h
    for i in range(1, 25):
        r = 2 + i
        calc[f"{P['i']}{r}"] = i
        calc[f"{P['a']}{r}"] = f'=IF({L("g_t0")}="","",{L("g_t0")}+({P["i"]}{r}-1)*{L("g_w")})'
        calc[f"{P['b']}{r}"] = f'=IF({P["a"]}{r}="","",{L("g_t0")}+{P["i"]}{r}*{L("g_w")})'
        calc[f"{P['lab']}{r}"] = f'=IF({P["b"]}{r}="","",INDEX({MONTHS},MONTH({P["b"]}{r}))&"-"&RIGHT(YEAR({P["b"]}{r}),2))'
        end = f'({P["b"]}{r}+IF({P["i"]}{r}=24,1,0))'
        calc[f"{P['inv']}{r}"] = f'=IF({P["a"]}{r}="",0,SUMIFS({SR("ua")},{SR("dd")},">="&{P["a"]}{r},{SR("dd")},"<"&{end}))'
        calc[f"{P['paid']}{r}"] = f'=IF({P["a"]}{r}="",0,SUMIFS({SR("pusd")},{SR("pd")},">="&{P["a"]}{r},{SR("pd")},"<"&{end}))'
        for k_, b_ in (("cinv", "inv"), ("cpaid", "paid")):
            calc[f"{P[k_]}{r}"] = f'={P[b_]}{r}' if i == 1 else f'={P[k_]}{r - 1}+{P[b_]}{r}'
    SD = alloc(["lab", "val"])
    n_st = len(STATUS_FLAGS)
    calc[f"{SD['lab']}2"], calc[f"{SD['val']}2"] = "status", "USD"
    for i in range(n_st):
        r = 3 + i
        calc[f"{SD['lab']}{r}"] = f'=IFERROR(INDEX(s_St,{i + 1})&"",""))'.replace('"")', '""', 1) if False else f'=IFERROR(INDEX(s_St,{i + 1})&"","")'
        calc[f"{SD['val']}{r}"] = f'=IF({SD["lab"]}{r}="",0,SUMIFS({SR("ua")},{SR("st")},{SD["lab"]}{r}))'
    TC = alloc(["name", "val", "key"])
    for n, h in zip(TC, ["contractor", "invoiced USD", "rank key"]):
        calc[f"{TC[n]}2"] = h
    for i in range(1, CAP_M + 1):
        r = 2 + i
        calc[f"{TC['name']}{r}"] = f'=Master!{MC["raw1"]}{M0 + i - 1}'
        calc[f"{TC['val']}{r}"] = f'=IF({TC["name"]}{r}="",0,SUMIFS({SR("ua")},{SR("ctr")},{TC["name"]}{r}))'
        calc[f"{TC['key']}{r}"] = f'=IF({TC["val"]}{r}>0,{TC["val"]}{r}+ROW()/1000000,0)'
    TOP = alloc(["name", "val"])
    calc[f"{TOP['name']}2"], calc[f"{TOP['val']}2"] = "top contractors (orders)", "USD"
    last_ = CAP_M + 2
    krng = f"${TC['key']}$3:${TC['key']}${last_}"
    for i in range(1, 9):
        r = 2 + i
        pos = f'MATCH(LARGE({krng},{i}),{krng},0)'
        calc[f"{TOP['name']}{r}"] = f'=IFERROR(IF(LARGE({krng},{i})>0,INDEX(${TC["name"]}$3:${TC["name"]}${last_},{pos}),""),"")'
        calc[f"{TOP['val']}{r}"] = f'=IFERROR(IF(LARGE({krng},{i})>0,INDEX(${TC["val"]}$3:${TC["val"]}${last_},{pos}),0),0)'
    # contracts (Invoice _Info) tables
    SDI = alloc(["lab", "val"])
    calc[f"{SDI['lab']}2"], calc[f"{SDI['val']}2"] = "invoice status", "USD"
    for i, lab in enumerate(["Paid", "Treasury", "Finance", "Other"]):
        r = 3 + i
        calc[f"{SDI['lab']}{r}"] = lab
        calc[f"{SDI['val']}{r}"] = f'=SUMIFS({IR("inv_u")},{IR("st")},{SDI["lab"]}{r})'
    TOPC = alloc(["name", "val"])
    calc[f"{TOPC['name']}2"], calc[f"{TOPC['val']}2"] = "top contracts (invoiced)", "USD"
    rk = f"Master!${MC['rk']}${M0}:${MC['rk']}${M1}"
    for i in range(1, 9):
        r = 2 + i
        pos = f'MATCH(LARGE({rk},{i}),{rk},0)'
        calc[f"{TOPC['name']}{r}"] = (f'=IFERROR(IF(LARGE({rk},{i})>0,LEFT(INDEX(t_Ctr,{pos}),24)&" ("&RIGHT(INDEX(t_No,{pos}),8)&")",""),"")')
        calc[f"{TOPC['val']}{r}"] = f'=IFERROR(IF(LARGE({rk},{i})>0,INDEX(t_InvU,{pos}),0),0)'
    # tiles
    put("g_inv", "Orders: invoiced (USD)", f'=SUM({SR("ua")})', "#,##0")
    put("g_paid", "Orders: paid (USD)", f'=SUMIFS({SR("ua")},{SR("st")},"Paid")', "#,##0")
    put("g_unpaid", "Orders: unpaid (USD)", f'=SUMIFS({SR("ua")},{SR("st")},"<>Paid")', "#,##0")
    put("g_oth", "Orders: not linked (USD)", f'=SUMIFS({SR("ua")},{SR("ctr")},"Others")', "#,##0")
    put("g_n", "Payment orders", "=n_src", "0")
    put("g_nlink", "Orders linked to a contract", f'=SUMPRODUCT(({SR("v")}=1)*({SR("key")}<>"Others"))', "0")
    put("g_noth", "Orders not linked", f'=COUNTIF({SR("key")},"Others")', "0")
    put("g_npaid", "Orders paid", f'=COUNTIF({SR("st")},"Paid")', "0")
    put("g_nctr", "Contractors with orders", f'=COUNTIF({TC["val"]}3:{TC["val"]}{last_},">0")', "0")
    put("s_inv", "Contracts: invoiced (USD)", "=SUM(t_InvU)", "#,##0")
    put("s_appr", "Contracts: certified (USD)", "=SUM(t_ApprU)", "#,##0")
    put("s_pay", "Contracts: paid (USD)", "=SUM(t_PayU)", "#,##0")
    put("s_unpaid", "Contracts: unpaid (USD)", "=SUM(t_UnpaidU)", "#,##0")
    put("s_treas", "Contracts: in Treasury (USD)", "=SUM(t_TreasU)", "#,##0")
    put("s_ncon", "Contracts with invoices", '=COUNTIF(t_NInv,">0")', "0")
    put("s_ninv", "Invoices (excl. advances)", "=SUM(t_NInv)", "0")
    put("s_ncon_all", "Contracts in the list", "=n_master", "0")
    for cell in list(calc._cells.values()):
        cell.font = fnt(9)

    # data checks on Settings
    checks = [("Payment orders in Invoice_DB", "=n_src", 0), ("Orders beyond Stage capacity", f"=MAX(0,n_src-{CAP_SRC})", 1),
              ("Orders not linked to a contract (go to 'Others')", "=" + S["g_noth"], 0),
              ("Orders with unknown currency or rate", f'=SUMPRODUCT(({SR("v")}=1)*({SR("amt")}<>0)*({SR("irr")}=0))', 1),
              ("Paid orders with unknown payment currency", f'=SUMPRODUCT(({SR("v")}=1)*({SR("paid")}>0)*({SR("pirr")}=0))', 1),
              ("Orders with status Other", f'=COUNTIF({SR("st")},"Other")', 0),
              ("Rows in Invoice _Info", "=n_inv", 0), ("Invoice rows beyond capacity", f"=MAX(0,n_inv-{CAP_I})", 1),
              ("Amendments: price in another currency than the contract (not counted)", '=COUNTIF(am_ValCC,"currency mismatch")', 1),
              ("Amendments: price rows without a usable value or unit (not counted)", '=COUNTIF(am_ValCC,"no value")+COUNTIF(am_ValCC,"not a price")', 1),
              ("Amendments: contract not in the contract list", '=SUMPRODUCT((am_No<>"")*ISNA(MATCH(am_No,m_No,0)))', 1),
              ("Time extensions of Variations (not counted, see E11)", '=COUNTIFS(am_Kind,"Time",am_Cnt,0)', 0),
              ("Contracts with invoices but no USD rate in Contract_Info (Rates sheet used)", '=COUNTIFS(t_NInv,">0",t_FacCI,0)', 0),
              ("Contracts only in Invoice _Info (not in Contract_Info / Database)", "=n_ext", 0),
              ("Contracts only in Database (not in Contract_Info)", "=n_dbx", 0),
              ("Contracts found only in payment orders (SO-... numbers)", "=n_ord", 0),
              ("Contracts beyond Master capacity", f"=MAX(0,n_master-{CAP_M})", 1),
              ("Invoice rows with unknown currency", "=" + S["n_bad_i"], 1),
              ("Invoice rows with status outside Paid / Treasury / Finance", f'=COUNTIF({IR("st")},"Other")', 0)]
    for i, (lab, f, flag) in enumerate(checks):
        plain(wsS.cell(S_FIRST + i, 21, lab))
        c = plain(wsS.cell(S_FIRST + i, 22, f), True, A_R)
        c.number_format = "0"
        if flag:
            wsS.conditional_formatting.add(f"V{S_FIRST + i}", FormulaRule(formula=[f"V{S_FIRST + i}>0"], fill=fill("FDE2E2")))

    # ---------------- Database: fill the metric columns ---------------- #
    if dbk_last:
        dbk = wb[SH_DBK]
        dbk["I1"].comment = Comment("USD per 1 unit of the contract currency: from Contract_Info (USD_Equvalent / Contract_Amount). Only contracts that are not in Contract_Info use the Rates sheet (as-of quarter).", "Contract Card")
        dbk["J1"].comment = Comment("Original contract value in USD (without amendments).", "Contract Card")
        dbk["K1"].comment = Comment("Actual Cost = total of the invoices (Net + VAT, all statuses) of the contract in sheet 'Invoice _Info', in contract currency. It is the 'Total of Invoices' of the Invoicing Status Summary.", "Contract Card")
        for r in range(2, dbk_last + 1):
            d = f"$D{r}"
            dbk[f"I{r}"] = f'=IFERROR(INDEX(t_Fac,MATCH($D{r},m_No,0)),"")'
            dbk[f"J{r}"] = f'=IF(AND(ISNUMBER(H{r}),ISNUMBER(I{r})),H{r}*I{r},"")'
            for col, tn in (("K", "TotInv"), ("L", "Remain"), ("M", "Appr"), ("N", "TotPay"), ("O", "Phys"), ("P", "FinP"), ("Q", "Status")):
                dbk[f"{col}{r}"] = f'=IFERROR(INDEX(t_{tn},MATCH({d},m_No,0)),"")'

    # ---------------- Contract Card ---------------- #
    A_LS = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
    card.column_dimensions["A"].width = 2
    for c_ in range(2, 14):
        card.column_dimensions[CL(c_)].width = 13.5
    card.column_dimensions["N"].width = 2
    card.column_dimensions["I"].width = 18
    card.column_dimensions["K"].width = 18
    merge(card, "B1:M1", "CONTRACT CARD", font=Font(name=FONT, size=15, bold=True, color=DEEP), al=A_L, border=Border(bottom=med))
    card.row_dimensions[1].height = 30
    merge(card, "B2:M2", f'=IF({S["sel"]}="","",IF({S["idx"]}=-2,"Others: payment orders not linked to a contract",IF({S["idx"]}=0,"",{S["name"]})))',
          font=Font(name=FONT, size=14, bold=True, color=TEXT), al=A_L)
    card.row_dimensions[2].height = 26
    merge(card, "B3:M3", (f'=IF({S["sel"]}="","Pick a contract in D6. Optionally narrow the list by contractor or a search word first.",'
                          f'IF({S["idx"]}=0,"Contract not found in Contract_Info or Invoice _Info",'
                          f'IF({S["idx"]}=-2,"Orders that do not belong to any contract; amounts in USD",'
                          f'IF({S["remark"]}<>"","Remark: "&{S["remark"]},{S["ctr"]}&"  |  "&{S["sel"]}&"  |  "&{S["code"]}))))'),
          font=fnt(9, color=MUTED), al=A_L)
    card.row_dimensions[4].height = 8
    for rng, lab in (("B5:C5", "CONTRACTOR"), ("D5:F5", "CONTRACT NO"), ("G5:H5", "SEARCH"), ("I5:J5", "AS-OF DATE"), ("K5:L5", "LIST VIEW")):
        merge(card, rng, lab, font=fnt(8, True, MUTED), al=A_L)
    box = Border(left=ind, right=ind, top=ind, bottom=ind)
    default_ctr, default_no = old_sel if (not select and old_sel[1]) else (None, select or "SO-004-00005-01")
    for rng, val, nf in (("B6:C6", default_ctr, None), ("D6:F6", default_no, None), ("G6:H6", None, None),
                         ("I6:J6", "=TODAY()", NF_DATE), ("K6:L6", "Invoices", None)):
        merge(card, rng, val, font=fnt(11, True, INDIGO), fl=SOFT, al=A_C, border=box, nf=nf)
    card.row_dimensions[6].height = 26
    card.row_dimensions[7].height = 10
    ok = f'{S["idx"]}>0'
    tiles = [
        ("COMMITMENT (after amendments)", "commit_u", "commit",
         f'=IF({ok},IF({S["commit"]}=0,"price not found (Settings, col R)",IF({S["amend"]}<>0,"incl. amendments","")),"")'),
        ("INVOICED (Net + VAT)", "inv_u", "totinv",
         f'=IF({ok},IF({S["commit"]}>0,TEXT({S["totinv"]}/{S["commit"]},"0.0%")&" of commitment",""),"")'),
        ("CERTIFIED (approved invoices)", "appr_u", "appr",
         f'=IF({ok},{S["nappr"]}&" of "&{S["ninv"]}&" invoices approved","")'),
        ("PAID", "pay_u", "totpay",
         f'=IF({ok},IF(ISNUMBER({S["finp"]}),TEXT({S["finp"]},"0.0%")&" of commitment",""),"")'),
        ("UNPAID INVOICES", "unpaid_u", "unpaid",
         "=\"\""),
        ("REMAINING BUDGET", "remain_u", "remain",
         f'=IF({ok},IF(ISNUMBER({S["remain"]}),"","enter it in Database, column L"),"")'),
    ]
    for i, (lab, uk, ck, sub2) in enumerate(tiles):
        a, b = CL(2 + 2 * i), CL(3 + 2 * i)
        merge(card, f"{a}8:{b}8", lab, font=fnt(8, True, MUTED), al=A_L, border=Border(top=med))
        cc = merge(card, f"{a}9:{b}9", f'=IF({ok},{S[uk]},"")', font=Font(name=FONT, size=20, bold=True, color=INDIGO), al=A_L, nf=NF_KPI)
        merge(card, f"{a}10:{b}10", f'=IF(AND({ok},ISNUMBER({S[ck]})),{S["code"]}&" "&TEXT({S[ck]},"#,##0"),"")', font=fnt(9, color=MUTED), al=A_LS)
        merge(card, f"{a}11:{b}11", sub2, font=fnt(9, color=MUTED), al=A_LS)
    card.row_dimensions[9].height = 36
    card.row_dimensions[12].height = 10
    # panels
    merge(card, "B13:F13", "Contract details", font=fnt(11, True, DEEP), al=A_L, border=Border(bottom=ind))
    merge(card, "H13:M13", f'="Progress & payments"&IF({S["code"]}="",""," (amounts in "&{S["code"]}&")")', font=fnt(11, True, DEEP), al=A_L, border=Border(bottom=ind))
    vis = lambda k, nf=None: f'=IF({S["idx"]}>0,IF({S[k]}="","—",{S[k]}),"")'
    left = [("Contractor", f'=IF({S["idx"]}>0,IF({S["ctr"]}="","—",{S["ctr"]}),IF({S["idx"]}=-2,"Others",""))', None),
            ("Contract subject", vis("name"), None), ("Contract type", vis("type"), None), ("Scope", vis("scope"), None),
            ("Currency", vis("code"), None), ("Signing date", vis("sign"), NF_DATE),
            ("Finish date (with amendments)", (f'=IF({S["idx"]}>0,IF(ISNUMBER({S["fin"]}),TEXT({S["fin"]},"dd-mmm-yyyy")&IF(N({S["tmon"]})+N({S["tday"]})>0,'
                                               f'"  (original "&TEXT({S["fin0"]},"dd-mmm-yyyy")&IF(N({S["tmon"]})>0,", +"&{S["tmon"]}&" months","")&'
                                               f'IF(N({S["tday"]})>0,", +"&{S["tday"]}&" days","")&")",""),"—"),"")'), None),
            ("Schedule", vis("daystxt"), None), ("Status", vis("status"), None),
            ("Last payment", (f'=IF({S["idx"]}>0,IF({S["lastd"]}>0,TEXT({S["lastd"]},"dd-mmm-yyyy")&"  |  USD "&TEXT({S["lasta"]},"#,##0"),"—"),"")'), None)]
    for i, (lab, f, nf) in enumerate(left):
        r = 14 + i
        merge(card, f"B{r}:C{r}", lab, font=fnt(10, True, MUTED), al=A_L, border=Border(bottom=hair))
        cc = merge(card, f"D{r}:F{r}", f, font=fnt(10), al=A_L, border=Border(bottom=hair))
        if nf:
            cc.number_format = nf
        card.row_dimensions[r].height = 30 if lab in ("Contract subject", "Scope", "Contractor") else 20
    prog = [("Physical progress", "phys"), ("Financial progress (paid / commitment)", "finp"), ("Time progress", "time")]
    for i, (lab, k) in enumerate(prog):
        r = 14 + i
        merge(card, f"H{r}:I{r}", lab, font=fnt(10, True, MUTED), al=A_L, border=Border(bottom=hair))
        merge(card, f"J{r}:M{r}", f'=IF({S["idx"]}>0,IF(ISNUMBER({S[k]}),{S[k]},"n/a"),"")', font=fnt(10, True), al=A_C, border=Border(bottom=hair), nf=NF_PCT)
    merge(card, "H17:I17", "Invoices", font=fnt(10, True, MUTED), al=A_L, border=Border(bottom=hair))
    merge(card, "J17:M17", f'=IF({S["idx"]}>0,{S["ninv"]}&" invoices  |  "&{S["nappr"]}&" approved","")', font=fnt(10), al=A_C, border=Border(bottom=hair))
    pay = [("Paid on invoices", "payinv"), ("Advance paid", "payadv"), ("Paid on account", "payoa"),
           ("In Treasury (invoices + advance)", "treas"), ("SSO retention (سپرده بیمه)", "sso"), ("GPG retention (حسن انجام کار)", "gpg"),
           ("Total outstanding (unpaid + unpaid retention)", "outst")]
    for i, (lab, k) in enumerate(pay):
        r = 18 + i
        merge(card, f"H{r}:K{r}", lab, font=fnt(10, True, MUTED), al=A_L, border=Border(bottom=hair))
        merge(card, f"L{r}:M{r}", f'=IF({S["idx"]}>0,{S[k]},"")', font=fnt(10, i == 6), al=A_R, border=Border(bottom=hair), nf=NF_MONEY)
    card.row_dimensions[25].height = 10
    # list
    TH = 27
    FIRST, LAST = TH + 1, TH + CAP_ROWS
    view = S["view"]
    merge(card, "B26:E26", f'=IF({view}="Invoices","Invoices","Payment orders")&"  ("&{S["n_list"]}&")"', font=Font(name=FONT, size=11, bold=True, color=DEEP), al=A_L, border=Border(bottom=ind))
    merge(card, "F26:H26", (f'=IF({S["sel"]}="","Select a contract in D6",IF({S["n_list"]}>{CAP_ROWS},"Only the first {CAP_ROWS} rows are shown",'
                            f'IF({S["n_list"]}=0,"Nothing found for this contract in this view",IF({view}="Invoices","Amounts in contract currency","Orders: amounts in their own currency"))))'),
          font=fnt(9, color=MUTED), al=A_L, border=Border(bottom=ind))
    for c_ in "IJKLM":
        card[f"{c_}26"].border = Border(bottom=ind)
    for c_, base in (("I", f'IF({view}="Invoices",SUM(I{FIRST}:I{LAST}),"")'), ("K", f'IF({view}="Invoices",SUM(K{FIRST}:K{LAST}),"")'),
                     ("L", f"SUM(L{FIRST}:L{LAST})")):
        card[f"{c_}26"] = "=" + base
        sty(card[f"{c_}26"], font=fnt(10, True, DEEP), al=A_R, border=Border(bottom=ind), nf=NF_MONEY)
    card.row_dimensions[26].height = 22
    heads = [("B", "C", 'Invoice', 'Request / description'), ("D", "E", "Work period", "Supplier"), ("F", None, "Invoice date", "Document date"),
             ("G", None, "Last payment date", "Payment date"), ("H", None, "Currency", "Currency"), ("I", None, "Net + VAT", "Amount payable"),
             ("J", None, "Status", "Status"), ("K", None, "Payment", "Paid"), ("L", None, "Amount (USD)", "Amount (USD)"),
             ("M", None, "Payment remark", "Payment ccy")]
    for a, b, h1, h2 in heads:
        f = f'=IF({view}="Invoices","{h1}","{h2}")'
        if b:
            merge(card, f"{a}{TH}:{b}{TH}", f, font=fnt(10, True, "FFFFFF"), fl=INDIGO, al=A_C)
        else:
            sty(card[f"{a}{TH}"], font=fnt(10, True, "FFFFFF"), fl=INDIGO, al=A_C).value = f
    card.row_dimensions[TH].height = 26
    oi = lambda nm, X: f"INDEX({nm},{X})"
    for j in range(CAP_ROWS):
        r, cr = FIRST + j, 3 + j
        X = f"Calc!${LC['x']}${cr}"
        inv_ = f'{view}="Invoices"'
        desc = f'IF(TRIM(INDEX(src_desc,{X})&"")<>"",INDEX(src_desc,{X}),INDEX(src_req,{X}))&""'
        exprs = {
            "B": (f'INDEX(i_Inv,{X})&""', desc),
            "D": (f'IF(ISNUMBER(INDEX(i_Period,{X})),TEXT(INDEX(i_Period,{X}),"mmm-yy"),INDEX(i_Period,{X})&"")', f'INDEX(src_supplier,{X})&""'),
            "F": (f'IF(ISNUMBER(INDEX(i_Date,{X})),INDEX(i_Date,{X}),"")', f'INDEX({SR("dd")},{X})'),
            "G": (f'IF(ISNUMBER(INDEX(i_LastDate,{X})),INDEX(i_LastDate,{X}),"")', f'INDEX({SR("pd")},{X})'),
            "H": (f'IF(TRIM(INDEX(i_Ccy,{X})&"")<>"",INDEX(i_Ccy,{X}),IFERROR(INDEX(i_Ccy,MATCH(INDEX(i_Ctr,{X}),i_Ctr,0))&"",""))', f'INDEX({SR("ccy")},{X})'),
            "I": (f'IF(TRIM(INDEX(i_Inv,{X})&"")="Advance",N(INDEX(i_Gross,{X})),N(INDEX(i_NetVat,{X})))', f'INDEX({SR("amt")},{X})'),
            "J": (f'INDEX(i_St,{X})&""', f'INDEX({SR("st")},{X})'),
            "K": (f'N(INDEX(i_Pay,{X}))', f'INDEX({SR("paid")},{X})'),
            "L": (f'IF(TRIM(INDEX(i_Inv,{X})&"")="Advance",N(INDEX(i_Gross,{X})),N(INDEX(i_NetVat,{X})))*INDEX({IR("fac")},{X})', f'INDEX({SR("usd")},{X})'),
            "M": (f'INDEX(i_PayRem,{X})&""', f'INDEX({SR("pccy")},{X})'),
        }
        for col, (fi, fo) in exprs.items():
            card[f"{col}{r}"] = f'=IF({X}="","",IF({inv_},{fi},{fo}))'
        for a, b in (("B", "C"), ("D", "E")):
            card.merge_cells(f"{a}{r}:{b}{r}")
        for c_ in range(2, 14):
            cell = card.cell(r, c_)
            cell.font = fnt(10)
            cell.border = Border(bottom=hair)
            cell.alignment = A_LS if c_ in (2, 3, 4, 5, 13) else (A_CN if c_ in (6, 7, 8, 10) else A_R)
            if c_ in (6, 7):
                cell.number_format = NF_DATE_S
            if c_ in (9, 11, 12):
                cell.number_format = NF_MONEY
    rngT = f"B{FIRST}:M{LAST}"
    J_ = f"J{FIRST}:J{LAST}"
    card.conditional_formatting.add(J_, FormulaRule(formula=[f'LEFT($J{FIRST},4)="Paid"'], font=Font(color="15803D", bold=True)))
    card.conditional_formatting.add(J_, FormulaRule(formula=[f'LEFT($J{FIRST},8)="Treasury"'], font=Font(color="B45309", bold=True)))
    card.conditional_formatting.add(J_, FormulaRule(formula=[f'LEFT($J{FIRST},7)="Finance"'], font=Font(color=INDIGO, bold=True)))
    card.conditional_formatting.add(J_, FormulaRule(formula=[f'AND($J{FIRST}<>"",LEFT($J{FIRST},4)<>"Paid",LEFT($J{FIRST},8)<>"Treasury",LEFT($J{FIRST},7)<>"Finance")'],
                                                    font=Font(color="B91C1C", bold=True)))
    dv1 = DataValidation(type="list", formula1="dd_Contractors", allow_blank=True, errorStyle="warning")
    dv2 = DataValidation(type="list", formula1="dd_Contracts", allow_blank=True, errorStyle="warning")
    dv3 = DataValidation(type="list", formula1='"Invoices,Payment orders"', allow_blank=False)
    for dv, a in ((dv1, "B6"), (dv2, "D6"), (dv3, "K6")):
        card.add_data_validation(dv)
        dv.add(a)
    dva = DataValidation(type="list", formula1="m_NoList", allow_blank=True, errorStyle="warning")
    wsA.add_data_validation(dva)
    dva.add("B2:B600")
    card.sheet_view.zoomScale = 90
    card.freeze_panes = "A7"

    # ---------------- Dashboard ---------------- #
    dash.column_dimensions["A"].width = 2
    for c_ in range(2, 14):
        dash.column_dimensions[CL(c_)].width = 13
    dash.column_dimensions["N"].width = 2
    merge(dash, "B1:M1", "DASHBOARD", font=Font(name=FONT, size=15, bold=True, color=DEEP), al=A_L, border=Border(bottom=med))
    dash.row_dimensions[1].height = 30
    merge(dash, "B2:M2", "Contracts and payment orders", font=Font(name=FONT, size=14, bold=True, color=TEXT), al=A_L)
    dash.row_dimensions[2].height = 26
    merge(dash, "B3:M3", (f'="Invoicing status: "&{S["s_ninv"]}&" invoices on "&{S["s_ncon"]}&" contracts  |  Payment orders: "&{S["g_n"]}&'
                          f'IF(ISNUMBER({S["g_t0"]}),"  ("&TEXT({S["g_t0"]},"dd-mmm-yyyy")&" to "&TEXT({S["g_t1"]},"dd-mmm-yyyy")&")","")&"  |  all amounts in USD"'),
          font=fnt(9, color=MUTED), al=A_L)

    def section(r, text):
        merge(dash, f"B{r}:M{r}", text, font=fnt(11, True, DEEP), al=A_L, border=Border(bottom=ind))
        dash.row_dimensions[r].height = 24

    def dtile(c1, r, label, valf, subf):
        a, b = CL(c1), CL(c1 + 2)
        merge(dash, f"{a}{r}:{b}{r}", label, font=fnt(8, True, MUTED), al=A_L, border=Border(top=med))
        merge(dash, f"{a}{r + 1}:{b}{r + 1}", valf, font=Font(name=FONT, size=22, bold=True, color=INDIGO), al=A_L, nf=NF_KPI)
        merge(dash, f"{a}{r + 2}:{b}{r + 2}", subf, font=fnt(9, color=MUTED), al=A_LS)
        dash.row_dimensions[r + 1].height = 36

    def pct(a, b):
        return f'IF({b}>0,TEXT({a}/{b},"0.0%"),"")'
    section(5, "Contracts: invoicing status (sheet Invoice _Info)")
    dtile(2, 6, "TOTAL INVOICED (Net + VAT)", f'={S["s_inv"]}', f'={S["s_ncon"]}&" contracts, "&{S["s_ninv"]}&" invoices"')
    dtile(5, 6, "CERTIFIED (approved invoices)", f'={S["s_appr"]}', f'={pct(S["s_appr"], S["s_inv"])}&" of invoiced"')
    dtile(8, 6, "PAID", f'={S["s_inv"]}-{S["s_unpaid"]}', f'={pct("(" + S["s_inv"] + "-" + S["s_unpaid"] + ")", S["s_inv"])}&" of invoiced"')
    dtile(11, 6, "UNPAID INVOICES", f'={S["s_unpaid"]}', f'="In Treasury: "&TEXT({S["s_treas"]},"$#,##0")')
    section(10, "")
    dash["B10"].value = "Top contracts by invoiced amount"
    ch1 = BarChart()
    ch1.type, ch1.style, ch1.legend = "bar", 10, None
    ch1.add_data(Reference(calc, min_col=CI_(TOPC["val"]), min_row=2, max_row=10), titles_from_data=True)
    ch1.set_categories(Reference(calc, min_col=CI_(TOPC["name"]), min_row=3, max_row=10))
    ch1.series[0].graphicalProperties.solidFill = INDIGO
    ch1.x_axis.scaling.orientation = "maxMin"
    ch1.x_axis.delete = ch1.y_axis.delete = False
    ch1.y_axis.numFmt = "$#,##0"
    ch1.y_axis.majorGridlines = None
    ch1.gapWidth = 60
    chart_title(ch1, "Top 8 contracts, invoiced (USD)")
    ch1.width, ch1.height = 15.4, 8.4
    dash.add_chart(ch1, "B11")
    pal = [INDIGO, "D9A441", PURPLE, "B8C4C2", "2F8F6B"]

    def donut(lab_col, val_col, r1, r2, title, anchor):
        d = DoughnutChart()
        d.add_data(Reference(calc, min_col=CI_(val_col), min_row=r1 - 1, max_row=r2), titles_from_data=True)
        d.set_categories(Reference(calc, min_col=CI_(lab_col), min_row=r1, max_row=r2))
        d.holeSize = 55
        for i in range(r2 - r1 + 1):
            pt = DataPoint(idx=i)
            pt.graphicalProperties.solidFill = pal[i % len(pal)]
            d.series[0].dPt.append(pt)
        d.legend.position = "b"
        chart_title(d, title)
        d.width, d.height = 11.8, 8.4
        dash.add_chart(d, anchor)
    donut(SDI["lab"], SDI["val"], 3, 6, "Invoiced by status (USD)", "H11")
    section(28, "Payment orders (sheet Invoice_DB)")
    dtile(2, 29, "TOTAL INVOICED (orders)", f'={S["g_inv"]}', f'={S["g_n"]}&" payment orders"')
    dtile(5, 29, "PAID", f'={S["g_paid"]}', f'={S["g_npaid"]}&" orders paid  |  "&{pct(S["g_paid"], S["g_inv"])}&" of invoiced"')
    dtile(8, 29, "UNPAID", f'={S["g_unpaid"]}', f'={pct(S["g_unpaid"], S["g_inv"])}&" of invoiced"')
    dtile(11, 29, "NOT LINKED TO A CONTRACT", f'={S["g_oth"]}', f'={S["g_noth"]}&" orders ("&{pct(S["g_oth"], S["g_inv"])}&" of invoiced, included above)"')
    section(33, "Invoiced and paid per period")
    ch2 = BarChart()
    ch2.type, ch2.style, ch2.grouping = "col", 10, "clustered"
    for k, colr in (("inv", INDIGO), ("paid", "A9C5BF")):
        ch2.add_data(Reference(calc, min_col=CI_(P[k]), min_row=2, max_row=26), titles_from_data=True)
    ch2.set_categories(Reference(calc, min_col=CI_(P["lab"]), min_row=3, max_row=26))
    ch2.series[0].graphicalProperties.solidFill, ch2.series[1].graphicalProperties.solidFill = INDIGO, "A9C5BF"
    ch2.x_axis.delete = ch2.y_axis.delete = False
    ch2.y_axis.numFmt = "$#,##0"
    ch2.y_axis.majorGridlines = None
    ch2.legend.position = "b"
    ch2.gapWidth = 60
    chart_title(ch2, "Invoiced vs paid by period (USD)")
    ch2.width, ch2.height = 15.4, 8.4
    dash.add_chart(ch2, "B34")
    ln = LineChart()
    ln.style, ln.legend = 10, None
    for k_ in ("cinv", "cpaid"):
        ln.add_data(Reference(calc, min_col=CI_(P[k_]), min_row=2, max_row=26), titles_from_data=True)
    ln.set_categories(Reference(calc, min_col=CI_(P["lab"]), min_row=3, max_row=26))
    for sr_, col_ in zip(ln.series, (INDIGO, "D9A441")):
        sr_.graphicalProperties.line.solidFill = col_
        sr_.graphicalProperties.line.width = 22000
        sr_.smooth = False
    ln.legend = ln.legend
    ln.x_axis.delete = ln.y_axis.delete = False
    ln.y_axis.numFmt = "$#,##0"
    ln.y_axis.majorGridlines = None
    chart_title(ln, "Cumulative invoiced (green) vs paid (gold), USD")
    ln.width, ln.height = 11.6, 8.4
    dash.add_chart(ln, "H34")
    dash.sheet_view.zoomScale = 90

    # ---------------- Guide ---------------- #
    wsG.column_dimensions["A"].width = 2
    wsG.column_dimensions["B"].width = 34
    wsG.column_dimensions["C"].width = 110
    style_title_bar(wsG, "Guide", 2, 3)
    lines = [
        ("How the workbook works", None),
        ("Contract Card", "Pick a contract in D6 (filter by contractor or search word first if you like). KPIs follow the logic of the Invoicing Status Summary sheet; the list shows the invoices or the payment orders of that contract."),
        ("Dashboard", "Totals for all contracts (from Invoice _Info) and for all payment orders (from Invoice_DB). Everything is a formula."),
        ("Contract_Info / Database", "Contract master. Only restyled; formulas and structure are untouched. The contract list is Contract_Info plus the extra contracts of Database and Invoice _Info. Database: metric columns are formulas; Remaining Budget (column L) is an empty input that you fill and the card reads."),
        ("Amendments, Settings", "Yellow tab = your inputs: amendments and VOs, payment on account, retentions, remarks, exchange-rate links."),
        ("Definitions", None),
        ("Actual cost / Invoiced", "Total of the invoices (Net + VAT) of a contract in Invoice _Info, all statuses. Same as 'Total of Invoices' in the Invoicing Status Summary."),
        ("Certified", "Invoices whose status starts with Finance or Treasury, or is Paid."),
        ("Paid", "Payments on invoices + advance payments + payment on account (Settings)."),
        ("Unpaid", "Invoiced minus paid on invoices minus payment on account (never below zero)."),
        ("USD amounts", "Contracts in Contract_Info: USD = amount x (USD_Equvalent / Contract_Amount) of that contract, for invoices, payments and payment orders of the contract alike, so invoices and payments use the same rate. Amendments use their own USD value (Value / Exchange_Rate for IRR, Value x Exchange_Rate for EUR). Only contracts that are not in Contract_Info, and payment orders that belong to no contract, use the Rates sheet (EUR x '€ to $', IRR / USD reporting rate, quarter of the date)."),
        ("Amendments and finish date", "Sheet Amendments holds the amend table (paste values from A1; columns R:W are formulas). Price: Price Increase / Decrease rows in the contract currency are added to the original price. Time: Month/Day (Year) extensions of type 'Amend' are added to Finish_Date of Contract_Info (EDATE for months, then days). Time extensions written as Variations are not counted unless Settings E11 is Yes."),
        ("Retentions", "SSO retention = payment orders of the contract whose description contains the keyword in Settings E12; GPG retention = keyword in E13. Amounts are the 'amount payable' of those orders; total outstanding = unpaid invoices + the part of these orders that is not Paid yet."),
        ("Replacing the data", None),
        ("Rates", "Paste the new quarterly rate table over the sheet Rates from A1 (same column titles: Start, IRR, €-Nima, €-Market, $-Nima, $-Market). Dates before the first quarter use the first row, dates after the last use the last row."),
        ("Invoice _Info (Status report)", "Paste the 'Status' sheet of the new Invoicing Status report over this sheet, same layout (cell A1). Keep the rates in AA1:AB2. Columns are read through the names i_* (Formulas > Name Manager), so a different layout only needs those names changed."),
        ("Invoice_DB (payment orders)", "Paste the new export from cell A1. Put the header row number in Settings E4. Columns are found by header text listed in Settings A:B, so a different column order is fine; if a header is renamed, edit it there."),
        ("Link to another workbook", "Option 1: Data > Get Data > From Workbook, load the table into the sheet Invoice_DB (or Invoice _Info) starting at the same cell. Option 2: replace the cell values by links such as ='[Source.xlsx]Sheet1'!A1. No formula elsewhere needs to change because everything reads these sheets only through names."),
        ("Capacity", f"Up to {CAP_SRC - 1} payment orders, {CAP_I} invoice rows, {CAP_M} contracts. Settings > Data checks turns red if a limit is hit."),
        ("Good to know", None),
        ("Contracts only in Invoice _Info", "Contracts that have invoices but are not in Contract_Info are added to the list automatically (see Data checks). Their price can be typed in Settings, column R."),
        ("Payment orders and contracts", f"A payment order is linked to a contract by the first {KEY_LEN} characters of the contract text (e.g. SO-004-00009-01). Anything else goes to 'Others'."),
        ("First open", "Press Enable Editing so Excel can calculate; the file is calculated when opened."),
    ]
    r = 3
    for a, b in lines:
        if b is None:
            r += 1
            merge(wsG, f"B{r}:C{r}", a, font=fnt(11, True, DEEP), al=A_L, border=Border(bottom=ind))
        else:
            sty(wsG.cell(r, 2, a), font=fnt(10, True, MUTED), al=Alignment(vertical="top", wrap_text=True), border=Border(bottom=hair))
            sty(wsG.cell(r, 3, b), font=fnt(10), al=Alignment(vertical="top", wrap_text=True), border=Border(bottom=hair))
            wsG.row_dimensions[r].height = 18 * max(1, -(-len(b) // 105))
        r += 1

    from openpyxl.worksheet.properties import PageSetupProperties
    for ws_ in (card, dash, wsS, wsG):
        ws_.page_setup.orientation = "landscape"
        ws_.page_setup.fitToWidth, ws_.page_setup.fitToHeight = 1, 0
        ws_.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb.calculation.fullCalcOnLoad = True
    wb.active = wb.sheetnames.index(SH_CARD)
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == SH_CARD
    wb.save(dst)
    return {"MC": MC, "S": S, "IC": IC, "SC": SC, "CAP_ROWS": CAP_ROWS, "FIRST": FIRST, "ci_nos": ci_nos}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("workbook", help="Contract_Profile.xlsx")
    ap.add_argument("--status", required=True, help="Invoicing Status report (sheet 'Status')")
    ap.add_argument("--db", required=True, help="payment-order export")
    ap.add_argument("--rates", required=True, help="quarterly exchange-rate table (Rate.xlsx)")
    ap.add_argument("--amend", required=True, help="amendments / variations table (amend.xlsx)")
    ap.add_argument("-o", "--out", default="Contract_Profile_Card.xlsx")
    ap.add_argument("--select", help="contract no to preselect on the card")
    ap.add_argument("--test-values", action="store_true", help="verification build (Contract_Info formulas frozen)")
    a = ap.parse_args()
    build(a.workbook, a.status, a.db, a.rates, a.amend, a.out, a.test_values, a.select)
    print("saved", a.out)


if __name__ == "__main__":
    main()