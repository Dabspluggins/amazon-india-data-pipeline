"""
Amazon Dashboard v4 — Bold 3D bevel borders on KPI cards and chart panels
Dark chart backgrounds, single-view layout, thick bevel borders + drop shadow cells
"""
import pandas as pd, numpy as np, re, zipfile, shutil, os
from io import BytesIO
from lxml import etree
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, PieChart
from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing

SRC  = "/sessions/modest-keen-allen/mnt/Desktop/My Excel jobs/amazon.xlsx"
TMP  = "/sessions/modest-keen-allen/amazon_v4_tmp.xlsx"
OUT  = "/sessions/modest-keen-allen/Amazon_Dashboard_v4.xlsx"

# ── Palette ────────────────────────────────────────────────────────────────────
BG_DARK    = "0A1628"
BG_MID     = "0F2044"
BG_PANEL   = "162B52"
BG_ALT     = "1A3460"
DIVIDER    = "1E3A6E"
CYAN       = "00D4FF"
GREEN      = "00E676"
GOLD       = "FFD600"
CORAL      = "FF6B6B"
PURPLE     = "BB86FC"
WHITE      = "FFFFFF"
LGREY      = "B0BEC5"
SHADOW_DARK = "040B18"  # near-black for 3D drop shadow (bottom/right edges + shadow cells)

# ── Data Prep ──────────────────────────────────────────────────────────────────
raw = pd.read_excel(SRC, sheet_name='amazon Proposed')

def cp(v):
    if pd.isna(v): return np.nan
    s = re.sub(r'^[^\d]+','',str(v)).replace(',','')
    try: return float(s)
    except: return np.nan

def rc(v):
    if pd.isna(v): return np.nan
    try: return int(float(str(v).replace(',','').strip()))
    except: return np.nan

raw['discounted_price'] = raw['discounted_price'].apply(cp)
raw['actual_price']     = raw['actual_price'].apply(cp)
raw['discount_pct']     = (raw['discount_percentage']*100).round(1)
raw['rating_count']     = raw['rating_count'].apply(rc)
raw['rating_count']     = raw['rating_count'].fillna(raw['rating_count'].median()).astype(int)
raw['rating']           = pd.to_numeric(raw['rating'], errors='coerce')
cs = raw['category'].str.split('|', expand=True)
raw['main_category']    = cs[0].str.strip()
raw['sub_category']     = cs[1].str.strip() if 1 in cs else ''
raw['savings']          = (raw['actual_price'] - raw['discounted_price']).round(2)

PCOLS = ['product_id','product_name','main_category','sub_category',
         'discounted_price','actual_price','savings','discount_pct','rating','rating_count']
dim = (raw[PCOLS].sort_values('rating_count',ascending=False)
       .drop_duplicates('product_id',keep='first').reset_index(drop=True))

agg_cat = (dim.groupby('main_category')
           .agg(Products=('product_id','count'),
                Avg_Rating=('rating','mean'),
                Avg_Disc=('discount_pct','mean'),
                Total_Reviews=('rating_count','sum'))
           .round(2).sort_values('Products',ascending=False).reset_index())

dim['discount_band'] = pd.cut(dim['discount_pct'],
    bins=[0,20,40,60,80,100], labels=['0-20%','21-40%','41-60%','61-80%','81-100%'])
agg_disc = (dim.groupby('discount_band',observed=True)
            .agg(Products=('product_id','count'), Avg_Rating=('rating','mean'))
            .round(2).reset_index())

top5_cat = agg_cat.head(5)

# ── Helpers ────────────────────────────────────────────────────────────────────
def fl(c): return PatternFill("solid", fgColor=c)
def fnt(bold=False, sz=11, color=WHITE, italic=False):
    return Font(name="Arial", bold=bold, size=sz, color=color, italic=italic)
def aln(h="center", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def side(c=DIVIDER, w="thin"): return Side(style=w, color=c)
def box(color=CYAN, w="medium"):
    s = Side(style=w, color=color)
    return Border(top=s, bottom=s, left=s, right=s)
def thin_box(): return box(DIVIDER, "thin")

def fill_rect(ws, r1, c1, r2, c2, color):
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            ws.cell(r,c).fill = fl(color)

def merge_style(ws, r1, c1, r2, c2, text, bg, fg=WHITE, sz=11, bold=False, h="center",
                border_color=None, italic=False):
    ltr = get_column_letter(c1); rtr = get_column_letter(c2)
    ws.merge_cells(f"{ltr}{r1}:{rtr}{r2}")
    cell = ws.cell(r1, c1, text)
    cell.fill = fl(bg); cell.font = fnt(bold, sz, fg, italic)
    cell.alignment = aln(h, "center", True)
    if border_color:
        cell.border = box(border_color)
    return cell

def kpi_card(ws, rows, cols, label, value, fmt, accent, label_sz=9, val_sz=20):
    r1,r2 = rows; c1,c2 = cols

    # Fill panel background
    fill_rect(ws, r1, c1, r2, c2, BG_PANEL)

    # Top label
    ltr = get_column_letter(c1); rtr = get_column_letter(c2)
    ws.merge_cells(f"{ltr}{r1}:{rtr}{r1+1}")
    lc = ws.cell(r1, c1, label)
    lc.font = fnt(True, label_sz, accent); lc.fill = fl(BG_PANEL)
    lc.alignment = aln("center","center")

    # Value
    ws.merge_cells(f"{ltr}{r1+2}:{rtr}{r2-1}")
    vc = ws.cell(r1+2, c1, value)
    vc.font = fnt(True, val_sz, WHITE); vc.fill = fl(BG_PANEL)
    vc.alignment = aln("center","center"); vc.number_format = fmt

    # Bottom accent strip
    ws.merge_cells(f"{ltr}{r2}:{rtr}{r2}")
    ac = ws.cell(r2, c1); ac.fill = fl(accent)
    ws.row_dimensions[r2].height = 5

    # ── 3D BEVEL BORDER ────────────────────────────────────────────────────────
    # Top + Left = bright accent (light source from top-left) → raised look
    # Bottom + Right = near-black SHADOW_DARK → depth / drop-shadow illusion
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            # Top edge: thick accent (bright highlight)
            t = Side(style="thick", color=accent) if r == r1 else Side(style="thin", color=DIVIDER)
            # Bottom edge: thick shadow (dark depth)
            b = Side(style="thick", color=SHADOW_DARK) if r == r2 else Side(style="thin", color=DIVIDER)
            # Left edge: thick accent
            l = Side(style="thick", color=accent) if c == c1 else Side(style=None)
            # Right edge: thick shadow
            rr = Side(style="thick", color=SHADOW_DARK) if c == c2 else Side(style=None)
            ws.cell(r,c).border = Border(top=t, bottom=b, left=l, right=rr)

    # ── DROP SHADOW CELLS ──────────────────────────────────────────────────────
    # Cells just outside bottom edge (shifted right 1) → casts shadow below-right
    shadow_row = r2 + 1  # row 12 (spacer)
    shadow_col = c2 + 1  # col between cards
    # Bottom shadow strip: same width as card, offset 1 col right
    for c in range(c1 + 1, c2 + 2):
        cell = ws.cell(shadow_row, c)
        cell.fill = fl(SHADOW_DARK)
    # Right shadow strip: same height as card, offset 1 row down
    for r in range(r1 + 1, r2 + 2):
        cell = ws.cell(r, shadow_col)
        cell.fill = fl(SHADOW_DARK)

# ════════════════════════════════════════════════════════════════════════════
# WORKBOOK
# ════════════════════════════════════════════════════════════════════════════
wb = Workbook()
wb.remove(wb.active)

sh_dash  = wb.create_sheet("Amazon Dashboard")
sh_clean = wb.create_sheet("Cleaned Data")
sh_cat   = wb.create_sheet("Category Summary")
sh_top   = wb.create_sheet("Top 50 Products")
sh_disc  = wb.create_sheet("Discount vs Rating")

sh_dash.sheet_properties.tabColor  = CYAN
sh_clean.sheet_properties.tabColor = BG_PANEL
sh_cat.sheet_properties.tabColor   = GREEN
sh_top.sheet_properties.tabColor   = GOLD
sh_disc.sheet_properties.tabColor  = CORAL

# ════════════════════════════════════════════════════════════════════════════
# SUPPORT SHEETS
# ════════════════════════════════════════════════════════════════════════════
def build_support_sheet(ws, df, title, accent):
    ws.sheet_view.showGridLines = False
    fill_rect(ws, 1, 1, len(df)+5, len(df.columns)+2, BG_DARK)
    ws.freeze_panes = "A3"
    ws.merge_cells(f"A1:{get_column_letter(len(df.columns))}1")
    tc = ws.cell(1,1,f"  {title}")
    tc.font = fnt(True,13,accent); tc.fill = fl(BG_MID); tc.alignment = aln("left")
    ws.row_dimensions[1].height = 26
    for ci, col in enumerate(df.columns,1):
        c = ws.cell(2,ci,col)
        c.font = fnt(True,10,accent); c.fill = fl(BG_PANEL)
        c.alignment = aln("center"); c.border = thin_box()
    for ri,(_, row) in enumerate(df.iterrows(),1):
        alt = ri%2==0
        for ci, val in enumerate(row,1):
            c = ws.cell(2+ri, ci, val)
            c.fill = fl(BG_ALT if alt else BG_MID)
            c.font = fnt(sz=10); c.border = thin_box(); c.alignment = aln("left")
    for col in ws.columns:
        cl = get_column_letter(col[0].column)
        ml = max((len(str(c.value)) for c in col if c.value), default=10)
        ws.column_dimensions[cl].width = min(ml+4, 55)

build_support_sheet(sh_clean, dim.rename(columns={
    'product_id':'Product ID','product_name':'Product Name',
    'main_category':'Category','sub_category':'Sub-Category',
    'discounted_price':'Disc. Price (₹)','actual_price':'Actual Price (₹)',
    'savings':'Savings (₹)','discount_pct':'Discount %',
    'rating':'Rating','rating_count':'Review Count'}),
    "AMAZON INDIA — CLEANED PRODUCT DATA  |  1,351 Unique Products", CYAN)

build_support_sheet(sh_cat, agg_cat.rename(columns={
    'main_category':'Category','Avg_Rating':'Avg Rating',
    'Avg_Disc':'Avg Discount %','Total_Reviews':'Total Reviews'}),
    "CATEGORY PERFORMANCE SUMMARY", GREEN)

top50 = dim.sort_values('rating_count',ascending=False).head(50).reset_index(drop=True)
top50.insert(0,'Rank', range(1,51))
build_support_sheet(sh_top, top50.rename(columns={
    'product_id':'Product ID','product_name':'Product Name',
    'main_category':'Category','sub_category':'Sub-Category',
    'discounted_price':'Disc. Price (₹)','actual_price':'Actual Price (₹)',
    'savings':'Savings (₹)','discount_pct':'Discount %',
    'rating':'Rating','rating_count':'Review Count'}),
    "TOP 50 MOST-REVIEWED PRODUCTS", GOLD)

build_support_sheet(sh_disc, agg_disc.rename(columns={
    'discount_band':'Discount Band','Avg_Rating':'Avg Rating'}),
    "DISCOUNT BAND vs AVERAGE RATING", CORAL)

# ════════════════════════════════════════════════════════════════════════════
# DASHBOARD SHEET
# ════════════════════════════════════════════════════════════════════════════
ws = sh_dash
ws.sheet_view.showGridLines  = False
ws.sheet_view.showRowColHeaders = False
ws.sheet_view.zoomScale = 85

# Paint canvas
fill_rect(ws, 1, 1, 60, 27, BG_DARK)

# Row heights
ws.row_dimensions[1].height  = 8
ws.row_dimensions[2].height  = 40
ws.row_dimensions[3].height  = 18
ws.row_dimensions[4].height  = 8
for r in [5,6,7,8,9,10,11]: ws.row_dimensions[r].height = 17
ws.row_dimensions[5].height  = 18
ws.row_dimensions[9].height  = 18
ws.row_dimensions[11].height = 5
ws.row_dimensions[12].height = 8
ws.row_dimensions[13].height = 18
for r in range(14, 36): ws.row_dimensions[r].height = 16
ws.row_dimensions[36].height = 8
ws.row_dimensions[37].height = 18
for r in range(38, 57): ws.row_dimensions[r].height = 16
ws.row_dimensions[57].height = 12

# Column widths
ws.column_dimensions['A'].width  = 1
for c in range(2, 27):
    ws.column_dimensions[get_column_letter(c)].width = 8.8

# ── Title ─────────────────────────────────────────────────────────────────────
fill_rect(ws, 2, 1, 2, 26, BG_MID)
ws.merge_cells("B2:Z2")
t = ws.cell(2,2,"  AMAZON INDIA  ·  PRODUCT & REVIEWS ANALYTICS DASHBOARD")
t.font = fnt(True, 18, CYAN); t.fill = fl(BG_MID); t.alignment = aln("left")
from openpyxl.styles import Border as Bdr, Side as Sd
for c in range(1,27):
    ws.cell(2,c).border = Bdr(bottom=Sd(style="medium",color=CYAN))

# ── Subtitle ──────────────────────────────────────────────────────────────────
ws.merge_cells("B3:Z3")
s = ws.cell(3,2,"  1,351 Products  ·  9 Categories  ·  23.8M Reviews  ·  Analyst: Enyinnaya Daberechi  ·  March 2026")
s.font = fnt(sz=9, color=LGREY, italic=True); s.alignment = aln("left")

# ── KPI Cards ─────────────────────────────────────────────────────────────────
kpis = [
    ("UNIQUE\nPRODUCTS",  1351,      "#,##0",    CYAN,    2,  5),
    ("TOTAL\nREVIEWS",    23812821,  "#,##0",    GREEN,   7,  10),
    ("AVG RATING\n/ 5.0", 4.09,      "0.00",     GOLD,    12, 15),
    ("AVG DISCOUNT",      "46.7%",   "@",        CORAL,   17, 20),
    ("AVG PRICE (₹)",     3305,      "₹#,##0",   PURPLE,  22, 25),
]
for label, val, fmt, accent, c1, c2 in kpis:
    kpi_card(ws, (5,11), (c1,c2), label, val, fmt, accent, label_sz=9, val_sz=18)

# ── Section Labels row 13 ─────────────────────────────────────────────────────
def sec_label(ws, row, c1, c2, txt, color):
    ws.merge_cells(start_row=row,start_column=c1,end_row=row,end_column=c2)
    c = ws.cell(row, c1, f"  {txt}")
    c.font = fnt(True, 10, color); c.fill = fl(BG_DARK)
    c.border = Bdr(bottom=Sd(style="medium",color=color))
    c.alignment = aln("left"); ws.row_dimensions[row].height = 20

sec_label(ws, 13,  2, 13, "PRODUCTS BY CATEGORY",         CYAN)
sec_label(ws, 13, 14, 25, "AVG RATING BY CATEGORY",       GREEN)
sec_label(ws, 37,  2, 13, "DISCOUNT BAND vs AVG RATING",  CORAL)
sec_label(ws, 37, 14, 25, "REVIEW VOLUME BY CATEGORY",    PURPLE)

# ── Chart background panel boxes ──────────────────────────────────────────────
fill_rect(ws, 14, 2,  35, 13, BG_PANEL)
fill_rect(ws, 14, 14, 35, 25, BG_PANEL)
fill_rect(ws, 38, 2,  56, 13, BG_PANEL)
fill_rect(ws, 38, 14, 56, 25, BG_PANEL)

# ── 3D BEVEL BORDERS on chart panels ──────────────────────────────────────────
# Top + Left = bright accent colour (highlight side, light source from top-left)
# Bottom + Right = SHADOW_DARK (shadow/depth side)
PANEL_DEFS = [
    (14, 2,  35, 13, CYAN),
    (14, 14, 35, 25, GREEN),
    (38, 2,  56, 13, CORAL),
    (38, 14, 56, 25, PURPLE),
]
for (r1, c1, r2, c2, color) in PANEL_DEFS:
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            t  = Sd(style="thick", color=color)       if r == r1 else Sd(style=None)
            b  = Sd(style="thick", color=SHADOW_DARK) if r == r2 else Sd(style=None)
            l  = Sd(style="thick", color=color)       if c == c1 else Sd(style=None)
            rr = Sd(style="thick", color=SHADOW_DARK) if c == c2 else Sd(style=None)
            ws.cell(r,c).border = Bdr(top=t, bottom=b, left=l, right=rr)

    # ── DROP SHADOW CELLS for chart panels ────────────────────────────────────
    # Bottom shadow: row 36 (spacer) for top panels only (row 57 is insight bar)
    if r2 == 35:
        for c in range(c1 + 1, c2 + 2):
            ws.cell(36, c).fill = fl(SHADOW_DARK)
    # Right shadow: only for right-side panels (c2=25), col 26 is BG_DARK gutter
    if c2 == 25:
        for r in range(r1 + 1, r2 + 2):
            if r <= 57:
                ws.cell(r, 26).fill = fl(SHADOW_DARK)

# ── Insight bar at bottom ─────────────────────────────────────────────────────
fill_rect(ws, 57, 1, 57, 26, BG_PANEL)
ws.merge_cells("B57:Y57")
ic = ws.cell(57,2, "  KEY INSIGHT  ·  Discount vs Rating correlation = -0.162  ·  Heavier discounts do NOT produce better ratings  ·  Quality drives ratings, not price cuts")
ic.font = fnt(sz=9, color=CYAN, italic=True); ic.fill = fl(BG_PANEL)
ic.alignment = aln("left"); ws.row_dimensions[57].height = 18
for c in range(1,27):
    ws.cell(57,c).border = Bdr(top=Sd(style="medium",color=CYAN))

# ── Chart data area ────────────────────────────────────────────────────────────
cat_r = len(agg_cat)
ws.cell(60,1,"Category"); ws.cell(60,2,"Products")
ws.cell(60,3,"Avg Rating"); ws.cell(60,4,"Total Reviews")
for i, row in agg_cat.iterrows():
    ws.cell(61+i,1, row['main_category'])
    ws.cell(61+i,2, row['Products'])
    ws.cell(61+i,3, round(row['Avg_Rating'],2))
    ws.cell(61+i,4, row['Total_Reviews'])

disc_r = len(agg_disc)
ws.cell(73,1,"Discount Band"); ws.cell(73,2,"Avg Rating"); ws.cell(73,3,"Products")
for i, row in agg_disc.iterrows():
    ws.cell(74+i,1, str(row['discount_band']))
    ws.cell(74+i,2, round(row['Avg_Rating'],2))
    ws.cell(74+i,3, row['Products'])

# ── Charts ────────────────────────────────────────────────────────────────────
ch1 = BarChart()
ch1.type = "bar"; ch1.grouping = "clustered"
ch1.title = None; ch1.style = 2
ch1.width = 14; ch1.height = 13.5
ch1.legend = None
d1 = Reference(ws, min_col=2, max_col=2, min_row=60, max_row=60+cat_r)
c1 = Reference(ws, min_col=1, min_row=61, max_row=60+cat_r)
ch1.add_data(d1, titles_from_data=True)
ch1.set_categories(c1)
ch1.series[0].graphicalProperties.solidFill = CYAN
ch1.series[0].graphicalProperties.line.solidFill = CYAN
ws.add_chart(ch1, "B14")

ch2 = BarChart()
ch2.type = "bar"; ch2.grouping = "clustered"
ch2.title = None; ch2.style = 2
ch2.width = 14; ch2.height = 13.5
ch2.legend = None
d2 = Reference(ws, min_col=3, max_col=3, min_row=60, max_row=60+cat_r)
ch2.add_data(d2, titles_from_data=True)
ch2.set_categories(c1)
ch2.series[0].graphicalProperties.solidFill = GREEN
ch2.series[0].graphicalProperties.line.solidFill = GREEN
ws.add_chart(ch2, "N14")

ch3 = BarChart()
ch3.type = "col"; ch3.grouping = "clustered"
ch3.title = None; ch3.style = 2
ch3.width = 14; ch3.height = 13.5
ch3.legend = None
d3 = Reference(ws, min_col=2, max_col=2, min_row=73, max_row=73+disc_r)
c3 = Reference(ws, min_col=1, min_row=74, max_row=73+disc_r)
ch3.add_data(d3, titles_from_data=True)
ch3.set_categories(c3)
ch3.series[0].graphicalProperties.solidFill = CORAL
ch3.series[0].graphicalProperties.line.solidFill = CORAL
ws.add_chart(ch3, "B38")

ch4 = BarChart()
ch4.type = "col"; ch4.grouping = "clustered"
ch4.title = None; ch4.style = 2
ch4.width = 14; ch4.height = 13.5
ch4.legend = None
d4 = Reference(ws, min_col=4, max_col=4, min_row=60, max_row=60+cat_r)
ch4.add_data(d4, titles_from_data=True)
ch4.set_categories(c1)
ch4.series[0].graphicalProperties.solidFill = PURPLE
ch4.series[0].graphicalProperties.line.solidFill = PURPLE
ws.add_chart(ch4, "N38")

# ── Save initial file ─────────────────────────────────────────────────────────
wb.save(TMP)
print("Initial save done.")

# ════════════════════════════════════════════════════════════════════════════
# POST-PROCESS: Patch chart XMLs for dark backgrounds
# ════════════════════════════════════════════════════════════════════════════
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

def solid_fill_el(ns_a, hex_color):
    sf = etree.Element(f"{{{ns_a}}}solidFill")
    clr = etree.SubElement(sf, f"{{{ns_a}}}srgbClr")
    clr.set("val", hex_color)
    return sf

def patch_chart_xml(xml_bytes, bar_color, panel_color, border_color, axis_color):
    ns_c = C_NS
    ns_a_main = "http://schemas.openxmlformats.org/drawingml/2006/main"
    tree = etree.fromstring(xml_bytes)

    # 1. Chart space background
    existing_spPr = tree.find(f"{{{ns_c}}}spPr")
    if existing_spPr is not None:
        tree.remove(existing_spPr)
    spPr_space = etree.Element(f"{{{ns_c}}}spPr")
    spPr_space.append(solid_fill_el(ns_a_main, BG_MID))
    ln_space = etree.SubElement(spPr_space, f"{{{ns_a_main}}}ln")
    ln_space.append(solid_fill_el(ns_a_main, border_color))
    tree.append(spPr_space)

    # 2. Plot area background
    chart_el = tree.find(f"{{{ns_c}}}chart")
    if chart_el is not None:
        plot_area = chart_el.find(f"{{{ns_c}}}plotArea")
        if plot_area is not None:
            ex_pa_spPr = plot_area.find(f"{{{ns_c}}}spPr")
            if ex_pa_spPr is not None:
                plot_area.remove(ex_pa_spPr)
            spPr_plot = etree.Element(f"{{{ns_c}}}spPr")
            spPr_plot.append(solid_fill_el(ns_a_main, panel_color))
            ln_plot = etree.SubElement(spPr_plot, f"{{{ns_a_main}}}ln")
            ln_plot.append(solid_fill_el(ns_a_main, DIVIDER))
            plot_area.insert(0, spPr_plot)

        legend = chart_el.find(f"{{{ns_c}}}legend")
        if legend is not None:
            ex_leg_spPr = legend.find(f"{{{ns_c}}}spPr")
            if ex_leg_spPr is not None: legend.remove(ex_leg_spPr)
            spPr_leg = etree.Element(f"{{{ns_c}}}spPr")
            spPr_leg.append(solid_fill_el(ns_a_main, BG_MID))
            legend.append(spPr_leg)
            txPr_leg = etree.SubElement(legend, f"{{{ns_c}}}txPr")
            bodyPr = etree.SubElement(txPr_leg, f"{{{ns_a_main}}}bodyPr")
            lstSt  = etree.SubElement(txPr_leg, f"{{{ns_a_main}}}lstStyle")
            p = etree.SubElement(txPr_leg, f"{{{ns_a_main}}}p")
            pPr = etree.SubElement(p, f"{{{ns_a_main}}}pPr")
            defRPr = etree.SubElement(pPr, f"{{{ns_a_main}}}defRPr")
            sf = etree.SubElement(defRPr, f"{{{ns_a_main}}}solidFill")
            clr = etree.SubElement(sf, f"{{{ns_a_main}}}srgbClr")
            clr.set("val", WHITE)

    # 3. Axis colors → white labels
    for axis_tag in [f"{{{ns_c}}}valAx", f"{{{ns_c}}}catAx", f"{{{ns_c}}}barAx"]:
        for ax in tree.iter(axis_tag):
            ex_ax_spPr = ax.find(f"{{{ns_c}}}spPr")
            if ex_ax_spPr is not None: ax.remove(ex_ax_spPr)
            spPr_ax = etree.Element(f"{{{ns_c}}}spPr")
            ln_ax = etree.SubElement(spPr_ax, f"{{{ns_a_main}}}ln")
            ln_ax.append(solid_fill_el(ns_a_main, DIVIDER))
            ax.append(spPr_ax)
            txPr = ax.find(f"{{{ns_c}}}txPr")
            if txPr is not None: ax.remove(txPr)
            txPr = etree.SubElement(ax, f"{{{ns_c}}}txPr")
            bodyPr = etree.SubElement(txPr, f"{{{ns_a_main}}}bodyPr")
            lstSt  = etree.SubElement(txPr, f"{{{ns_a_main}}}lstStyle")
            p = etree.SubElement(txPr, f"{{{ns_a_main}}}p")
            pPr = etree.SubElement(p, f"{{{ns_a_main}}}pPr")
            defRPr = etree.SubElement(pPr, f"{{{ns_a_main}}}defRPr")
            sf = etree.SubElement(defRPr, f"{{{ns_a_main}}}solidFill")
            clr = etree.SubElement(sf, f"{{{ns_a_main}}}srgbClr")
            clr.set("val", WHITE)

    # 4. Grid lines → subtle
    for gridlines_tag in [f"{{{ns_c}}}majorGridlines", f"{{{ns_c}}}minorGridlines"]:
        for gl in tree.iter(gridlines_tag):
            ex_gl = gl.find(f"{{{ns_c}}}spPr")
            if ex_gl is not None: gl.remove(ex_gl)
            spPr_gl = etree.Element(f"{{{ns_c}}}spPr")
            ln_gl = etree.SubElement(spPr_gl, f"{{{ns_a_main}}}ln")
            ln_gl.set("w","6350")
            sf_gl = etree.SubElement(ln_gl, f"{{{ns_a_main}}}solidFill")
            clr_gl = etree.SubElement(sf_gl, f"{{{ns_a_main}}}srgbClr")
            clr_gl.set("val", DIVIDER)
            gl.append(spPr_gl)

    return etree.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)


# ── Apply patches ─────────────────────────────────────────────────────────────
with zipfile.ZipFile(TMP, 'r') as zin:
    names = zin.namelist()
    entries = {}
    for name in names:
        entries[name] = zin.read(name)

chart_files_in_zip = sorted([n for n in names if n.startswith("xl/charts/chart") and n.endswith(".xml")])
print(f"Found chart files: {chart_files_in_zip}")

configs = [
    (CYAN,   BG_PANEL, CYAN,   WHITE),
    (GREEN,  BG_PANEL, GREEN,  WHITE),
    (CORAL,  BG_PANEL, CORAL,  WHITE),
    (PURPLE, BG_PANEL, PURPLE, WHITE),
]
for i, chart_file in enumerate(chart_files_in_zip):
    if i < len(configs):
        bar_c, panel_c, border_c, axis_c = configs[i]
        print(f"Patching {chart_file}...")
        entries[chart_file] = patch_chart_xml(
            entries[chart_file], bar_c, panel_c, border_c, axis_c)

with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
    for name, data in entries.items():
        zout.writestr(name, data)

os.remove(TMP)
print(f"\nDone! Saved to: {OUT}")
