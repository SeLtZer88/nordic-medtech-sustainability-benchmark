import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, Font as DFont
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment

SRC, OUT = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(SRC)

F = "Arial"
NAVY = "1F4E78"
def font(**k):
    k.setdefault("name", F); k.setdefault("size", 10)
    return Font(**k)
BLUE_IN = font(color="0000FF")
GREEN_LINK = font(color="008000")
BOLD = font(bold=True)
HDR_FILL = PatternFill("solid", fgColor=NAVY)
HDR_FONT = font(bold=True, color="FFFFFF")
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

# Company colours: validated categorical slots 1-5 (dataviz reference palette)
COMPANIES = ["Coloplast", "Ambu", "Demant", "GN Store Nord", "Getinge"]
CCOL = {"Coloplast": "257DE0", "Ambu": "F47230", "Demant": "00B894",
        "GN Store Nord": "F2A600", "Getinge": "EE7FAC"}

# ---------------------------------------------------------------- settings
# (company, latest, prior, latest numeric FY-end, target year, S1+2 target, currency,
#  FX yr latest, FX yr prior, packaging KPI, packaging definition)
SETTINGS = [
    ("Coloplast", "2025/26", "2024/25", 2026, 2030, 0.90, "DKK", "2025", "2024",
     "Packaging: recyclable content in packaging",
     "E5-5: % of packaging raw-material weight that is recyclable (excl. Atos, Kerecis)"),
    ("Ambu", "2025/26", "2024/25", 2026, 2030, 0.75, "DKK", "2025", "2024",
     "Packaging: rate of recyclable content in product packaging",
     "E5-5: % of product-packaging weight designed for recycling"),
    ("Demant", "2025", "2024", 2025, 2030, 0.46, "DKK", "2025", "2024",
     "Packaging: reused or recycled materials used in manufacturing and packaging",
     "E5-4: recycled share of products + packaging inputs combined (not packaging-only)"),
    ("GN Store Nord", "2025", "2024", 2025, 2030, 0.80, "DKK", "2025", "2024",
     "Packaging: FSC-certified material share of packaging",
     "FSC-certified material as % of total packaging weight"),
    ("Getinge", "2025", "2024", 2025, 2030, 0.90, "SEK", "2025", "2024",
     "Not reported",
     "Getinge AR 2025 states it does not disclose recyclable content in packaging (printed p.101)"),
]
BASE_NUM = {"Coloplast": 2019, "Ambu": 2021, "Demant": 2019, "GN Store Nord": 2021, "Getinge": 2021}

bm = wb.create_sheet("Benchmark")
db = wb.create_sheet("Dashboard")
# order: Dashboard, Benchmark, then original sheets
wb._sheets = [db, bm] + [s for s in wb._sheets if s not in (db, bm)]
wb.active = 0

N = 2000  # data rows covered by lookups (table currently ends at row 417)
D = {c: f"Data!${c}$2:${c}${N}" for c in "ADFGHIJ"}
EXCL = '"<>Like-for-like (excl. new acquisitions)"'

def lookup(kpi, detail, co, yr, unit=None):
    crit = f'{D["A"]},{co},{D["D"]},{yr},{D["F"]},{EXCL},{D["G"]},"{kpi}",{D["H"]},"{detail}"'
    if unit:
        crit += f',{D["I"]},"{unit}"'
    return f'IF(COUNTIFS({crit})=0,"n/r",SUMIFS({D["J"]},{crit}))'

def lookup_kpi_cell(kpicell, co, yr, unit):
    crit = f'{D["A"]},{co},{D["D"]},{yr},{D["G"]},{kpicell},{D["I"]},"{unit}"'
    return f'IF(COUNTIFS({crit})=0,"n/r",SUMIFS({D["J"]},{crit}))'

def hdr(ws, row, col0, labels, height=30):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col0 + i, value=lab)
        c.font = HDR_FONT; c.fill = HDR_FILL; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[row].height = height

def section(ws, ref, text):
    ws[ref] = text; ws[ref].font = font(bold=True, size=12, color=NAVY)

# ================================================================ BENCHMARK
ws = bm
ws["A1"] = "Benchmark calculations (feeds the Dashboard)"; ws["A1"].font = font(bold=True, size=14, color=NAVY)
ws["A2"] = ("Every number below is a formula on the Data, Targets and FX_rates sheets. Blue text = inputs you can edit; "
            "black = formulas; green = links to another sheet. 'n/r' = not reported.")
ws["A2"].font = font(italic=True, color="595959")
ws["A4"] = "Year shown (set on Dashboard)"; ws["A4"].font = BOLD
ws["B4"] = "=Dashboard!$C$4"; ws["B4"].font = GREEN_LINK

section(ws, "A6", "1. Settings per company")
hdr(ws, 7, 1, ["Company", "Latest year", "Prior year", "Base year", "Latest FY-end (numeric)",
               "Base FY-end (numeric)", "Target year", "Scope 1+2 reduction target", "Reporting currency",
               "FX year (latest)", "FX year (prior)", "Packaging KPI (as named in Data)", "Packaging definition",
               "Year shown", "FX year shown", "FY-end shown (numeric)"], 45)
for i, s in enumerate(SETTINGS):
    r = 8 + i
    co, lat, pri, latn, ty, tgt, cur, fxl, fxp, pk, pdef = s
    vals = [co, lat, pri, None, latn, BASE_NUM[co], ty, tgt, cur, fxl, fxp, pk, pdef]
    for j, v in enumerate(vals):
        c = ws.cell(row=r, column=1 + j, value=v)
        c.font = BLUE_IN; c.border = BOX
    ws.cell(row=r, column=4, value=f"=INDEX(Targets!$C$2:$C$100,MATCH(A{r},Targets!$A$2:$A$100,0))").font = GREEN_LINK
    ws.cell(row=r, column=8).number_format = "0%"
    ws.cell(row=r, column=14, value=f'=IF($B$4="Prior year",C{r},B{r})')
    ws.cell(row=r, column=15, value=f'=IF($B$4="Prior year",K{r},J{r})')
    ws.cell(row=r, column=16, value=f'=E{r}-IF($B$4="Prior year",1,0)')
    for j in (14, 15, 16):
        ws.cell(row=r, column=j).border = BOX; ws.cell(row=r, column=j).font = font()
ws["H8"].comment = Comment("Scope 1+2 % reduction targets as stated in each report; see Targets sheet column B "
                           "(Coloplast 90% by 2030 vs 2018/19; Ambu 75% by 2029/30 vs 2020/21; Demant 46% by 2030 vs 2019; "
                           "GN 80% by 2030 vs 2021; Getinge >=90% by 2030 vs 2021).", "Claude")
ws["G8"].comment = Comment("Target year as a number (Ambu's FY2029/30 ends Sep 2030, so 2030).", "Claude")
ws["E8"].comment = Comment("Calendar year in which the fiscal year ends; used to place each company on its target path.", "Claude")

# ---------------------------------------------------------------- KPI block (year shown)
section(ws, "A14", "2. KPIs for the year shown (market-based Scope 2)")
KH = ["Company", "Year", "Scope 1 (tCO2e)", "Scope 2 market-based (tCO2e)", "Scope 3 (tCO2e)",
      "Total GHG market-based (tCO2e, reported)", "Check: S1+S2+S3 minus total", "Revenue (local m)", "Currency",
      "FX (local per EUR)", "Revenue (EUR m)", "Intensity (tCO2e / EUR m)", "Intensity (tCO2e / local m)",
      "Intensity as reported (local)", "Renewable share of energy (E1-5)", "Scope 3 share of total",
      "Scope 1+2 market-based (tCO2e)"]
hdr(ws, 15, 1, KH, 58)
for i in range(5):
    r, s = 16 + i, 8 + i
    co, yr = f"$A{r}", f"$B{r}"
    row = {
        1: f"=A{s}", 2: f"=N{s}",
        3: "=" + lookup("Scope 1 GHG emissions", "Gross", co, yr),
        4: "=" + lookup("Scope 2 GHG emissions", "Market-based", co, yr),
        5: "=" + lookup("Scope 3 GHG emissions", "Total*", co, yr),
        6: "=" + lookup("Total GHG emissions", "Market-based", co, yr),
        7: f'=IFERROR(C{r}+D{r}+E{r}-F{r},"n/r")',
        8: "=" + lookup("Revenue", "*", co, yr),
        9: f"=I{s}",
        10: f'=IF(I{r}="EUR",1,SUMIFS(FX_rates!$C$2:$C$200,FX_rates!$A$2:$A$200,O{s},FX_rates!$B$2:$B$200,"EUR/"&I{r}))',
        11: f'=IFERROR(H{r}/J{r},"n/r")',
        12: f'=IFERROR(F{r}/K{r},"n/r")',
        13: f'=IFERROR(F{r}/H{r},"n/r")',
        14: "=" + lookup("GHG intensity per net revenue (as reported)", "Market-based", co, yr),
        15: "=" + lookup("Renewable share of total energy consumption", "E1-5*", co, yr),
        16: f'=IFERROR(E{r}/F{r},"n/r")',
        17: f'=IFERROR(C{r}+D{r},"n/r")',
    }
    for c, v in row.items():
        cell = ws.cell(row=r, column=c, value=v); cell.border = BOX; cell.font = font()
    for c in (3, 4, 5, 6, 7, 8, 11, 17):
        ws.cell(row=r, column=c).number_format = "#,##0;(#,##0);-"
    ws.cell(row=r, column=10).number_format = "0.0000"
    for c in (12, 13, 14):
        ws.cell(row=r, column=c).number_format = "0.0"
    for c in (15, 16):
        ws.cell(row=r, column=c).number_format = "0%"
    ws.cell(row=r, column=1).font = GREEN_LINK; ws.cell(row=r, column=2).font = GREEN_LINK
    ws.cell(row=r, column=9).font = GREEN_LINK
r = 21
ws.cell(row=r, column=1, value="Group median (all 5)").font = BOLD
for c, fmt in ((12, "0.0"), (15, "0%"), (16, "0%")):
    L = openpyxl.utils.get_column_letter(c)
    cell = ws.cell(row=r, column=c, value=f"=MEDIAN({L}16:{L}20)"); cell.number_format = fmt; cell.font = BOLD; cell.border = BOX
ws["G22"] = "Small non-zero values come from rounding in the reports themselves (e.g. Ambu 2024/25)."; ws["G22"].font = font(italic=True, size=9, color="595959")
ws["E15"].comment = Comment("Scope 3 boundaries differ: Coloplast reports only categories 1, 2, 4; Ambu 9; Demant 11; GN 11; "
                            "Getinge 10 (see Discrepancies). Getinge 2025 uses reported (incl. acquisitions), not like-for-like.", "Claude")
ws["J15"].comment = Comment("ECB calendar-year average (FX_rates). Coloplast/Ambu fiscal years end 30 Sep; calendar FX is an "
                            "approximation (DKK is pegged, so negligible).", "Claude")

# ---------------------------------------------------------------- YoY block (always latest vs prior)
section(ws, "A24", "3. Year-on-year change (latest vs prior year, independent of the selector)")
YH = ["Company", "Latest year", "Prior year", "Total MB latest", "Total MB prior", "Total YoY %",
      "Revenue latest (local m)", "Revenue prior (local m)", "FX latest", "FX prior",
      "Intensity latest (t/EUR m)", "Intensity prior (t/EUR m)", "Intensity YoY %",
      "Scope 3 latest", "Scope 3 prior", "Scope 3 YoY %"]
hdr(ws, 25, 1, YH, 45)
for i in range(5):
    r, s = 26 + i, 8 + i
    co = f"$A{r}"
    fx = lambda yrcell: (f'IF($I${s}="EUR",1,SUMIFS(FX_rates!$C$2:$C$200,FX_rates!$A$2:$A$200,{yrcell},'
                         f'FX_rates!$B$2:$B$200,"EUR/"&$I${s}))')
    row = {
        1: f"=A{s}", 2: f"=B{s}", 3: f"=C{s}",
        4: "=" + lookup("Total GHG emissions", "Market-based", co, f"$B{r}"),
        5: "=" + lookup("Total GHG emissions", "Market-based", co, f"$C{r}"),
        6: f'=IFERROR(D{r}/E{r}-1,"n/r")',
        7: "=" + lookup("Revenue", "*", co, f"$B{r}"),
        8: "=" + lookup("Revenue", "*", co, f"$C{r}"),
        9: "=" + fx(f"$J${s}"), 10: "=" + fx(f"$K${s}"),
        11: f'=IFERROR(D{r}/(G{r}/I{r}),"n/r")',
        12: f'=IFERROR(E{r}/(H{r}/J{r}),"n/r")',
        13: f'=IFERROR(K{r}/L{r}-1,"n/r")',
        14: "=" + lookup("Scope 3 GHG emissions", "Total*", co, f"$B{r}"),
        15: "=" + lookup("Scope 3 GHG emissions", "Total*", co, f"$C{r}"),
        16: f'=IFERROR(N{r}/O{r}-1,"n/r")',
    }
    for c, v in row.items():
        cell = ws.cell(row=r, column=c, value=v); cell.border = BOX; cell.font = font()
    for c in (4, 5, 7, 8, 14, 15):
        ws.cell(row=r, column=c).number_format = "#,##0"
    for c in (9, 10):
        ws.cell(row=r, column=c).number_format = "0.0000"
    for c in (11, 12):
        ws.cell(row=r, column=c).number_format = "0.0"
    for c in (6, 13, 16):
        ws.cell(row=r, column=c).number_format = "+0.0%;-0.0%;0.0%"
    for c in (1, 2, 3):
        ws.cell(row=r, column=c).font = GREEN_LINK
ws["A31"] = "Getinge 2025 total is reported incl. acquisitions; its like-for-like Scope 3 change vs 2024 is smaller (see Discrepancies)."
ws["A31"].font = font(italic=True, size=9, color="595959")

# ---------------------------------------------------------------- Target progress
section(ws, "A33", "4. Scope 1+2 (market-based) progress vs target, for the year shown")
TH = ["Company", "Base year", "Base Scope 1+2 MB (tCO2e)", "Year shown", "Scope 1+2 MB shown (tCO2e)",
      "Reduction achieved vs base", "Target reduction", "Target year", "Required by now on a straight-line path",
      "Gap (achieved minus required)", "Status", "Headline target (Targets sheet)", "SBTi status (Targets sheet)"]
hdr(ws, 34, 1, TH, 45)
for i in range(5):
    r, s, k = 35 + i, 8 + i, 16 + i
    base = (f'IFERROR({lookup("Scope 1 GHG emissions", "Gross", f"$A{r}", f"$B{r}")}'
            f'+{lookup("Scope 2 GHG emissions", "Market-based", f"$A{r}", f"$B{r}")},"n/r")')
    row = {
        1: f"=A{s}", 2: f"=D{s}", 3: "=" + base, 4: f"=N{s}", 5: f"=Q{k}",
        6: f'=IFERROR(1-E{r}/C{r},"n/r")', 7: f"=H{s}", 8: f"=G{s}",
        9: f'=IFERROR(G{r}*(P{s}-F{s})/(G{s}-F{s}),"n/r")',
        10: f'=IFERROR(F{r}-I{r},"n/r")',
        11: f'=IF(ISNUMBER(J{r}),IF(J{r}>=0,"Ahead of path","Behind path"),"n/r")',
        12: f"=INDEX(Targets!$B$2:$B$100,MATCH(A{r},Targets!$A$2:$A$100,0))",
        13: f"=INDEX(Targets!$I$2:$I$100,MATCH(A{r},Targets!$A$2:$A$100,0))",
    }
    for c, v in row.items():
        cell = ws.cell(row=r, column=c, value=v); cell.border = BOX; cell.font = font()
    ws.cell(row=r, column=3).number_format = "#,##0"; ws.cell(row=r, column=5).number_format = "#,##0"
    for c in (6, 7, 9):
        ws.cell(row=r, column=c).number_format = "0%"
    ws.cell(row=r, column=10).number_format = "+0%;-0%;0%"
    for c in (1, 2, 4, 5, 7, 8, 12, 13):
        ws.cell(row=r, column=c).font = GREEN_LINK
ws["A40"] = ("Straight-line path = target x (FY-end shown - base FY-end) / (target year - base FY-end). "
             "A simple pacing check, not a forecast.")
ws["A40"].font = font(italic=True, size=9, color="595959")

# ---------------------------------------------------------------- Packaging
section(ws, "A42", "5. Packaging indicators (not comparable across companies: show as a table, not a chart)")
hdr(ws, 43, 1, ["Company", "Indicator", "Definition", "Latest", "Prior"], 30)
for i in range(5):
    r, s = 44 + i, 8 + i
    row = {1: f"=A{s}", 2: f"=L{s}", 3: f"=M{s}",
           4: "=" + lookup_kpi_cell(f"$L{s}", f"$A{s}", f"$B{s}", "%"),
           5: "=" + lookup_kpi_cell(f"$L{s}", f"$A{s}", f"$C{s}", "%")}
    for c, v in row.items():
        cell = ws.cell(row=r, column=c, value=v); cell.border = BOX; cell.font = font()
    for c in (4, 5):
        ws.cell(row=r, column=c).number_format = "0%"
        ws.cell(row=r, column=c).alignment = Alignment(horizontal="right")
    for c in (1, 2, 3):
        ws.cell(row=r, column=c).font = GREEN_LINK

ws.column_dimensions["A"].width = 16
for col in "BCDEFGHIJKNOPQ":
    ws.column_dimensions[col].width = 14
ws.column_dimensions["L"].width = 30; ws.column_dimensions["M"].width = 30
ws.freeze_panes = "B8"
ws.sheet_view.showGridLines = False

# ================================================================ DASHBOARD
ws = db
ws.sheet_view.showGridLines = False
widths = {"A": 2, "B": 16, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13,
          "I": 13, "J": 13, "K": 13, "L": 13, "M": 13, "N": 14, "O": 2}
for k, v in widths.items():
    ws.column_dimensions[k].width = v

ws["B1"] = "Sustainability KPI Tracker: Nordic MedTech Benchmark"
ws["B1"].font = font(bold=True, size=18, color=NAVY)
ws["B2"] = ("Coloplast, Ambu, Demant, GN Store Nord, Getinge. Source: each company's latest annual report "
            "(ESRS sustainability statements), page-referenced in the Data sheet. Scope 2 is market-based throughout.")
ws["B2"].font = font(italic=True, color="595959")

ws["B4"] = "Year shown:"; ws["B4"].font = BOLD; ws["B4"].alignment = Alignment(horizontal="right", vertical="center")
ws["C4"] = "Latest year"; ws["C4"].font = font(bold=True, color="0000FF"); ws["C4"].fill = INPUT_FILL; ws["C4"].border = BOX
ws.merge_cells("C4:D4"); ws["C4"].alignment = Alignment(horizontal="center", vertical="center")
dv = DataValidation(type="list", formula1='"Latest year,Prior year"', allow_blank=False,
                    showDropDown=False)
dv.prompt = "Pick Latest year or Prior year; every table and chart updates."; dv.promptTitle = "Year shown"
ws.add_data_validation(dv); dv.add("C4")
ws["E4"] = ("<- pick from the list. Latest = FY2025/26 for Coloplast and Ambu (Oct-Sep), 2025 for Demant, GN and Getinge. "
            "Yellow cell is the only input on this sheet.")
ws["E4"].font = font(size=9, italic=True, color="595959"); ws["E4"].alignment = Alignment(vertical="center")
ws.row_dimensions[4].height = 20

# ---- headline findings (live text)
section(ws, "B6", "Headline findings (update with the data)")
K = "Benchmark!"
co_rng, int_rng = f"{K}$A$16:$A$20", f"{K}$L$16:$L$20"
findings = [
    (f'="1. Scope 3 is "&TEXT(MIN({K}P16:P20),"0%")&" to "&TEXT(MAX({K}P16:P20),"0%")&'
     f'" of total market-based emissions at every company, so purchased materials, transport and product use and '
     f'end-of-life drive the footprint, not the factories."'),
    (f'="2. Emission intensity runs from "&TEXT(MIN({int_rng}),"0")&" tCO2e per EUR m ("&INDEX({co_rng},MATCH(MIN({int_rng}),{int_rng},0))'
     f'&") to "&TEXT(MAX({int_rng}),"0")&" ("&INDEX({co_rng},MATCH(MAX({int_rng}),{int_rng},0))&"); the median of the five is "'
     f'&TEXT(MEDIAN({int_rng}),"0")&"."'),
    (f'="3. Coloplast: "&TEXT({K}L16,"0")&" tCO2e per EUR m (median of the five: "&TEXT({K}L21,"0")&"), Scope 2 market-based of only "'
     f'&TEXT({K}D16,"#,##0")&" t and "&TEXT({K}O16,"0%")&" renewable energy, but its Scope 3 covers only categories 1, 2 and 4, '
     f'so its intensity is understated against peers."'),
    (f'="4. "&COUNTIF({K}K35:K39,"Ahead*")&" of 5 companies are ahead of a straight-line path to their Scope 1+2 target. Behind: "'
     f'&IF(COUNTIF({K}K35:K39,"Behind*")=0,"none",'
     f'MID(IF({K}K35="Behind path",", "&{K}A35,"")&IF({K}K36="Behind path",", "&{K}A36,"")&IF({K}K37="Behind path",", "&{K}A37,"")'
     f'&IF({K}K38="Behind path",", "&{K}A38,"")&IF({K}K39="Behind path",", "&{K}A39,""),3,200))&"."'),
    '="5. Packaging KPIs are not comparable: every company uses a different indicator, and Getinge reports none (see table below)."',
]
for i, f in enumerate(findings):
    r = 7 + i
    ws.cell(row=r, column=2, value=f).font = font()
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=14)
    ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 27

# ---- KPI table
section(ws, "B13", "KPI table for the year shown")
DH = ["Company", "Year", "Scope 1 (tCO2e)", "Scope 2 MB (tCO2e)", "Scope 3 (tCO2e)", "Total MB (tCO2e)",
      "Scope 3 share", "Revenue (EUR m)", "Intensity (t / EUR m)", "Renewable energy share",
      "Scope 1+2 cut vs base", "Total YoY (latest vs prior)", "Intensity YoY (latest vs prior)"]
hdr(ws, 14, 2, DH, 42)
src_cols = ["A", "B", "C", "D", "E", "F", "P", "K", "L", "O"]
fmts = [None, None, "#,##0", "#,##0", "#,##0", "#,##0", "0%", "#,##0", "0.0", "0%"]
for i in range(5):
    r, k = 15 + i, 16 + i
    for j, (sc, fm) in enumerate(zip(src_cols, fmts)):
        c = ws.cell(row=r, column=2 + j, value=f"={K}{sc}{k}")
        c.border = BOX; c.font = font(bold=(j == 0))
        if fm: c.number_format = fm
        if j: c.alignment = Alignment(horizontal="right")
    extra = [(f"={K}F{35+i}", "0%"), (f"={K}F{26+i}", "+0.0%;-0.0%;0.0%"), (f"={K}M{26+i}", "+0.0%;-0.0%;0.0%")]
    for j, (f, fm) in enumerate(extra):
        c = ws.cell(row=r, column=12 + j, value=f); c.border = BOX; c.font = font(); c.number_format = fm
        c.alignment = Alignment(horizontal="right")
    ws.cell(row=r, column=2).fill = PatternFill("solid", fgColor="EAF2FB" if COMPANIES[i] == "Coloplast" else "FFFFFF")
r = 20
ws.cell(row=r, column=2, value="Group median (all 5)").font = BOLD
for col, fm in ((8, "0%"), (10, "0.0"), (11, "0%")):
    L = openpyxl.utils.get_column_letter(col)
    c = ws.cell(row=r, column=col, value=f"=MEDIAN({L}15:{L}19)"); c.number_format = fm; c.font = BOLD; c.border = BOX
ws["B21"] = ("Scope 3 boundaries differ (Coloplast reports 3 categories, peers 9-11), so compare Scope 1+2 with most confidence. "
             "Intensity = total market-based emissions / revenue converted to EUR at ECB annual average rates.")
ws["B21"].font = font(size=9, italic=True, color="595959")
ws.merge_cells("B21:N21"); ws["B21"].alignment = Alignment(wrap_text=True, vertical="top"); ws.row_dimensions[21].height = 26

# ---- charts
def style_chart(ch, title, yfmt, w=14.8, h=8.2):
    ch.title = title
    ch.style = 10
    ch.roundedCorners = False
    ch.width, ch.height = w, h
    ch.y_axis.number_format = yfmt
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E3E3E3"))
    ch.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
    ch.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="BFBFBF"))
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.x_axis.tickLblPos = "low"
    cp = CharacterProperties(latin=DFont(typeface=F), sz=900, solidFill="404040")
    for ax in (ch.x_axis, ch.y_axis):
        ax.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])
    if ch.legend is not None:
        ch.legend.overlay = False
        ch.legend.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])
    ch.title.overlay = False
    tp = CharacterProperties(latin=DFont(typeface=F), sz=1100, b=True, solidFill="1F1F1F")
    ch.title.tx.rich.p[0].pPr = ParagraphProperties(defRPr=tp)
    for run in ch.title.tx.rich.p[0].r:
        run.rPr = tp

def labels(series, fmt):
    series.dLbls = DataLabelList(); series.dLbls.showVal = True
    for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(series.dLbls, a, False)
    series.dLbls.numFmt = fmt
    series.dLbls.position = "outEnd"
    cp = CharacterProperties(latin=DFont(typeface=F), sz=900, solidFill="404040")
    series.dLbls.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])

def colour_points(series):
    for idx, co in enumerate(COMPANIES):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = CCOL[co]
        pt.graphicalProperties.line.solidFill = "FFFFFF"
        series.dPt.append(pt)

cats = Reference(bm, min_col=1, min_row=16, max_row=20)

# 1. stacked Scope 1/2/3
c1 = BarChart(); c1.type = "col"; c1.grouping = "stacked"; c1.overlap = 100; c1.gapWidth = 60
c1.add_data(Reference(bm, min_col=3, max_col=5, min_row=15, max_row=20), titles_from_data=True)
c1.set_categories(cats)
for s, col in zip(c1.series, ["0B2540", "4F6F8F", "9DB4CB"]):
    s.graphicalProperties.solidFill = col; s.graphicalProperties.line.solidFill = "FFFFFF"
c1.legend.position = "b"
style_chart(c1, "GHG emissions by scope (tCO2e, Scope 2 market-based)", "#,##0")
ws.add_chart(c1, "B23")

# 2. intensity
c2 = BarChart(); c2.type = "col"; c2.gapWidth = 60
c2.add_data(Reference(bm, min_col=12, min_row=15, max_row=20), titles_from_data=True)
c2.set_categories(cats); colour_points(c2.series[0]); labels(c2.series[0], "0")
c2.legend = None
style_chart(c2, "Emission intensity (tCO2e per EUR m revenue)", "0")
ws.add_chart(c2, "I23")

# 3. renewable share
c3 = BarChart(); c3.type = "col"; c3.gapWidth = 60
c3.add_data(Reference(bm, min_col=15, min_row=15, max_row=20), titles_from_data=True)
c3.set_categories(cats); colour_points(c3.series[0]); labels(c3.series[0], "0%")
c3.legend = None
c3.y_axis.scaling.min = 0; c3.y_axis.scaling.max = 1
style_chart(c3, "Renewable share of total energy (ESRS E1-5)", "0%")
ws.add_chart(c3, "B41")

# 4. target progress
c4 = BarChart(); c4.type = "col"; c4.gapWidth = 80; c4.overlap = -10
c4.add_data(Reference(bm, min_col=6, max_col=7, min_row=34, max_row=39), titles_from_data=True)
c4.add_data(Reference(bm, min_col=9, min_row=34, max_row=39), titles_from_data=True)
c4.set_categories(Reference(bm, min_col=1, min_row=35, max_row=39))
c4.series[0].graphicalProperties.solidFill = "257DE0"
c4.series[1].graphicalProperties.solidFill = "D0D0D0"
c4.series[2].graphicalProperties.solidFill = "7F7F7F"
for s in c4.series:
    s.graphicalProperties.line.solidFill = "FFFFFF"
colour_points(c4.series[0]); labels(c4.series[0], "0%")
c4.y_axis.scaling.min = 0; c4.y_axis.scaling.max = 1
c4.legend.position = "b"
style_chart(c4, "Scope 1+2 (MB) reduction vs base year: achieved, target, straight-line path", "0%")
ws.add_chart(c4, "I41")

# ---- targets table
section(ws, "B59", "Climate targets and progress (Scope 1+2, market-based)")
hdr(ws, 60, 2, ["Company", "Headline target (as stated in the report)", "", "", "", "", "", "SBTi status", "", "",
                "Achieved vs base", "Required by now", "Status"], 30)
ws.merge_cells("C60:H60"); ws.merge_cells("I60:K60")
for i in range(5):
    r, t = 61 + i, 35 + i
    vals = {2: f"={K}A{t}", 3: f"={K}L{t}", 9: f"={K}M{t}", 12: f"={K}F{t}", 13: f"={K}I{t}", 14: f"={K}K{t}"}
    for c in range(2, 15):
        ws.cell(row=r, column=c).border = BOX
    for c, v in vals.items():
        cell = ws.cell(row=r, column=c, value=v); cell.font = font(bold=(c == 2), size=9 if c in (3, 9) else 10)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="right" if c in (12, 13) else "left")
    ws.cell(row=r, column=12).number_format = "0%"; ws.cell(row=r, column=13).number_format = "0%"
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
    ws.row_dimensions[r].height = 64
ws.conditional_formatting.add("N61:N65", FormulaRule(formula=['LEFT(N61,5)="Ahead"'],
                              fill=PatternFill("solid", fgColor="DFF2E1"), font=Font(name=F, color="0B6B1F", bold=True)))
ws.conditional_formatting.add("N61:N65", FormulaRule(formula=['LEFT(N61,6)="Behind"'],
                              fill=PatternFill("solid", fgColor="FDEBD3"), font=Font(name=F, color="9A4B00", bold=True)))
ws["B66"] = ("Required by now = target x share of the base-to-target period elapsed (straight line). Status is a pacing check only. "
             "SBTi status from the SBTi Target Dashboard export (Targets sheet).")
ws["B66"].font = font(size=9, italic=True, color="595959"); ws.merge_cells("B66:N66")
ws["B66"].alignment = Alignment(wrap_text=True, vertical="top"); ws.row_dimensions[66].height = 26

# ---- packaging table
section(ws, "B68", "Packaging indicators (definitions differ: directional only)")
hdr(ws, 69, 2, ["Company", "Indicator", "", "", "", "Definition", "", "", "", "", "", "Latest", "Prior"], 30)
ws.merge_cells("C69:F69"); ws.merge_cells("G69:L69")
for i in range(5):
    r, p = 70 + i, 44 + i
    for c in range(2, 15):
        ws.cell(row=r, column=c).border = BOX
    vals = {2: f"={K}A{p}", 3: f'=SUBSTITUTE({K}B{p},"Packaging: ","")', 7: f"={K}C{p}", 13: f"={K}D{p}", 14: f"={K}E{p}"}
    for c, v in vals.items():
        cell = ws.cell(row=r, column=c, value=v); cell.font = font(bold=(c == 2), size=9 if c in (3, 7) else 10)
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="right" if c in (13, 14) else "left")
    ws.cell(row=r, column=13).number_format = "0%"; ws.cell(row=r, column=14).number_format = "0%"
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=12)
    ws.row_dimensions[r].height = 30

# ---- limitations
section(ws, "B76", "Read before quoting")
notes = [
    "Public, company-level data only. KPI definitions differ, so the benchmark is directional.",
    "Coloplast's Scope 3 was restated to its 3 significant categories (1, 2, 4) in AR 2025/26; peers report 9-11 categories.",
    "Getinge 2025 is reported including new acquisitions; it reports in SEK and has no location-based Scope 2 history.",
    "Fiscal years differ (Coloplast and Ambu end 30 Sep); FX uses calendar-year ECB averages. See Discrepancies and Data_gaps.",
]
for i, n in enumerate(notes):
    ws.cell(row=77 + i, column=2, value="• " + n).font = font(size=9)
ws.freeze_panes = "A5"
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_area = "A1:O81"
ws.sheet_properties.tabColor = NAVY

# ---- README additions
rd = wb["README"]
add = ["", "Added sheets (dashboard build, 2026-12-11)",
       "Dashboard - KPI table, four benchmark charts, target table and packaging table. Pick Latest/Prior year in the yellow cell C4.",
       "Benchmark - every dashboard number as a live formula (SUMIFS on Data, FX_rates, Targets). Edit the blue settings to change years, targets or packaging KPI.",
       "To add a year or company: append rows to the Data table and update Benchmark section 1."]
start = rd.max_row + 1
for i, t in enumerate(add):
    c = rd.cell(row=start + i, column=1, value=t); c.font = font(bold=(i == 1))

wb.save(OUT)
print("saved", OUT)
