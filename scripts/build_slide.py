import sys
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

SRC, OUT = sys.argv[1], sys.argv[2]
d = pd.read_excel(SRC, "Data", dtype={"Year": str})
LFL = "Like-for-like (excl. new acquisitions)"

PEERS = [("Coloplast", "2025/26", "2018/19"), ("Ambu", "2025/26", "2020/21"), ("Demant", "2025", "2019"),
         ("GN Store Nord", "2025", "2021"), ("Getinge", "2025", "2021")]

def v(co, yr, kpi, detail_prefix, vtype_lfl=False):
    m = (d.Company == co) & (d.Year == yr) & (d.KPI == kpi) & d["Scope / detail"].str.startswith(detail_prefix)
    m &= (d["Value type"] == LFL) if vtype_lfl else (d["Value type"] != LFL)
    x = d[m]
    assert len(x) == 1, (co, yr, kpi, detail_prefix, len(x))
    return float(x.Value.iloc[0])

rows = []
for co, lat, base in PEERS:
    s12 = v(co, lat, "Scope 1 GHG emissions", "Gross") + v(co, lat, "Scope 2 GHG emissions", "Market-based")
    s12b = v(co, base, "Scope 1 GHG emissions", "Gross") + v(co, base, "Scope 2 GHG emissions", "Market-based")
    s3 = v(co, lat, "Scope 3 GHG emissions", "Total", vtype_lfl=(co == "Getinge"))
    s3b = v(co, base, "Scope 3 GHG emissions", "Total")
    tot = v(co, lat, "Total GHG emissions", "Market-based")
    s3rep = v(co, lat, "Scope 3 GHG emissions", "Total")
    rows.append(dict(co=co, base=base, d12=s12 / s12b - 1, d3=s3 / s3b - 1, share3=s3rep / tot,
                     s2=v(co, lat, "Scope 2 GHG emissions", "Market-based")))
df = pd.DataFrame(rows)
print(df.round(3).to_string())

# check against the agreed slide design
DESIGN = {"Coloplast": (-52, 65), "Ambu": (-48, 13), "Demant": (-16, 24), "GN Store Nord": (-53, -33), "Getinge": (-54, -7)}
for r in rows:
    a, b = DESIGN[r["co"]]
    assert round(r["d12"] * 100) == a and round(r["d3"] * 100) == b, (r["co"], r["d12"], r["d3"])
assert round(df.share3.min() * 100) == 88 and round(df.share3.max() * 100) == 98
assert df.loc[df.s2.idxmin(), "co"] == "Coloplast"
up3 = (df.d3 > 0).sum(); assert up3 == 3
# Scope 3 category drivers
lat = {co: l for co, l, _ in PEERS}
largest = {}
for co, l, _ in PEERS:
    x = d[(d.Company == co) & (d.Year == l) & (d.KPI == "Scope 3 GHG emissions") & d["Scope / detail"].str.startswith("Cat")
          & (d["Value type"] != LFL)].sort_values("Value", ascending=False)
    largest[co] = x["Scope / detail"].iloc[0]
assert sum(s.startswith("Cat 1 ") for s in largest.values()) == 4
g = d[(d.Company == "Getinge") & (d.Year == "2025") & (d["Scope / detail"] == "Cat 11 Use of sold products") & (d["Value type"] != LFL)].Value.iloc[0]
g_share = g / v("Getinge", "2025", "Scope 3 GHG emissions", "Total")
assert round(g_share * 100) == 55
print("all design numbers verified")

# ------------------------------------------------------------------ slide
INK = RGBColor(0x1F, 0x29, 0x33)
MUTED = RGBColor(0x5F, 0x6B, 0x76)
S12 = RGBColor(0x36, 0x45, 0x4F)   # charcoal
S3 = RGBColor(0x9F, 0xB3, 0xC8)    # cool grey-blue
CARD = RGBColor(0xF2, 0xF4, 0xF6)
FONT = "Arial"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
s = prs.slides.add_slide(prs.slide_layouts[6])

def tb(x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, fill=None, margin=0.0):
    shp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)) if fill else \
        s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill; shp.line.fill.background(); shp.shadow.inherit = False
    tf = shp.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, Inches(margin))
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(para.get("after", 0))
        for run in para["runs"]:
            r = p.add_run(); r.text = run[0]
            f = r.font; f.name = FONT; f.size = Pt(run[1]); f.bold = run[2] if len(run) > 2 else False
            f.color.rgb = run[3] if len(run) > 3 else INK
    return shp

def P(*runs, after=0):
    return {"runs": runs, "after": after}

# title + subtitle
tb(0.5, 0.3, 12.3, 0.85, [P(("Nordic MedTech has halved its own emissions, but the value chain keeps growing", 26, True))],
   anchor=MSO_ANCHOR.BOTTOM)
tb(0.5, 1.22, 12.3, 0.35, [P(("Five Nordic MedTech peers: latest reported year vs each company's own base year, Scope 2 market-based", 14, False, MUTED))])

# left column: findings
LX, LW = 0.5, 6.0
tb(LX, 1.8, LW, 0.35, [P(("Three headline findings", 16, True))])
findings = [
    ("88–98%", "Scope 3 is 88–98% of every company's footprint: the value chain, not the factories, is the climate problem."),
    ("~50%", "Scope 1+2 is down about half at 4 of 5 companies (−48% to −54%); Demant is the laggard at −16%."),
    ("3 of 5", "Scope 3 is still rising at 3 of 5 companies (Coloplast, Ambu, Demant); only GN and Getinge cut it."),
]
y = 2.2
for big, text in findings:
    card = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(LX), Inches(y), Inches(LW), Inches(0.78))
    card.fill.solid(); card.fill.fore_color.rgb = CARD; card.line.fill.background(); card.shadow.inherit = False
    tb(LX + 0.15, y, 1.3, 0.78, [P((big, 22, True, S12))], anchor=MSO_ANCHOR.MIDDLE)
    tb(LX + 1.5, y, LW - 1.65, 0.78, [P((text, 14))], anchor=MSO_ANCHOR.MIDDLE)
    y += 0.88

# Coloplast box
tb(LX, 4.98, LW, 0.35, [P(("Coloplast in the benchmark", 16, True))])
tb(LX, 5.36, LW, 1.25, [
    P(("+  ", 14, True, S12), ("Lowest market-based Scope 2 of the peer group: 40 tCO2e, after a 52% Scope 1+2 cut since 2018/19.", 14), after=4),
    P(("?  ", 14, True, S12), ("Scope 3 is up 65% since 2018/19, and that is on only 3 reported categories (1, 2, 4), "
                               "while peers report 9 to 11.", 14)),
])

# right column: chart
RX, RW = 6.9, 5.93
tb(RX, 1.8, RW, 0.35, [P(("Change vs own base year: Scope 1+2 vs Scope 3", 16, True))])
cd = CategoryChartData()
cats = [r["co"] + (" *" if r["co"] == "Getinge" else "") + f" ({r['base']})" for r in rows]
cd.categories = cats
cd.add_series("Scope 1+2 (market-based)", [r["d12"] for r in rows])
cd.add_series("Scope 3", [r["d3"] for r in rows])
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(RX), Inches(2.12), Inches(RW), Inches(2.85), cd)
ch = gf.chart
ch.font.name = FONT; ch.font.size = Pt(11); ch.font.color.rgb = INK
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(11); ch.legend.font.name = FONT
plot = ch.plots[0]; plot.gap_width = 55; plot.overlap = -5
for ser, col in zip(plot.series, (S12, S3)):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col
    ser.invert_if_negative = False
    ser.data_labels.show_value = True
    ser.data_labels.number_format = '+0%;-0%;0%'; ser.data_labels.number_format_is_linked = False
    ser.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    ser.data_labels.font.size = Pt(11); ser.data_labels.font.name = FONT; ser.data_labels.font.color.rgb = INK
ca = ch.category_axis; ca.reverse_order = True; ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
ca.format.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF); ca.has_major_gridlines = False
ca.tick_labels.font.size = Pt(11); ca.tick_labels.font.name = FONT
va = ch.value_axis; va.minimum_scale = -0.8; va.maximum_scale = 0.9; va.major_unit = 0.2
va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE3, 0xE3)
va.tick_labels.number_format = '+0%;-0%;0%'; va.tick_labels.number_format_is_linked = False
va.tick_labels.font.size = Pt(10); va.tick_labels.font.color.rgb = MUTED
va.format.line.fill.background()

# drivers
tb(RX, 4.98, RW, 0.35, [P(("What drives the industry footprint", 16, True))])
tb(RX, 5.36, RW, 1.25, [
    P(("1  ", 14, True, S12), ("Purchased goods and materials are the largest Scope 3 category at 4 of 5.", 14), after=3),
    P(("2  ", 14, True, S12), ("Use of sold products dominates for equipment makers (55% of Getinge).", 14), after=3),
    P(("3  ", 14, True, S12), ("Upstream transport and capital goods come next.", 14)),
])

# footnote
tb(0.5, 6.85, 12.3, 0.45, [
    P(("Base years in brackets. Scope 3 boundaries differ (Coloplast 3 categories, peers 9–11). * Getinge Scope 3 like-for-like "
       "(excl. 2025 acquisitions). Latest = FY2025/26 (Oct–Sep) for Coloplast and Ambu, 2025 for others. "
       "Source: company annual reports (ESRS statements), compiled in Nordic_MedTech_KPI_Data.xlsx.", 10, False, MUTED)),
])

s.notes_slide.notes_text_frame.text = (
    "Every number is computed from Nordic_MedTech_KPI_Data.xlsx (Data sheet). Scope 1+2 = Scope 1 gross + Scope 2 market-based, "
    "latest year vs base year. Scope 3 = reported total; Getinge uses like-for-like 2025 (567,571 t) vs 2021 base (610,757 t). "
    "Coloplast's Scope 3 base year was restated to the same 3 categories, so its +65% is like-for-like within Coloplast.")
prs.core_properties.author = "Nordic MedTech benchmark"
prs.core_properties.last_modified_by = "Nordic MedTech benchmark"
prs.save(OUT)
print("saved", OUT)
