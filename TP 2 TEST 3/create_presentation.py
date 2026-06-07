"""Generate HydroGuard AI PowerPoint for Teams presentation."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE = Path(__file__).resolve().parent
VIS = BASE / "visualizations"
OUT = BASE / "presentations"
OUT.mkdir(exist_ok=True)

# Colours
DARK = RGBColor(0x1F, 0x49, 0x7D)
ACCENT = RGBColor(0x2E, 0x75, 0xB6)
LIGHT = RGBColor(0xF0, 0xF6, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GRAY = RGBColor(0x33, 0x41, 0x55)
MINT = RGBColor(0x0F, 0x76, 0x6E)


def set_bg(slide, color=LIGHT):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header_bar(slide, title, subtitle=None):
    bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = DARK
    bar.line.fill.background()
    tf = bar.text_frame
    tf.text = title
    p = tf.paragraphs[0]
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE
    if subtitle:
        sub = slide.shapes.add_textbox(Inches(0.5), Inches(1.15), Inches(9), Inches(0.4))
        stf = sub.text_frame
        stf.text = subtitle
        stf.paragraphs[0].font.size = Pt(14)
        stf.paragraphs[0].font.color.rgb = ACCENT


def add_bullets(slide, items, left=0.6, top=1.7, width=8.8, height=4.5, size=18):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.level = 0
        p.font.size = Pt(size)
        p.font.color.rgb = GRAY
        p.space_after = Pt(10)


def add_table_slide(slide, headers, rows, top=2.0):
    cols, row_count = len(headers), len(rows) + 1
    table = slide.shapes.add_table(row_count, cols, Inches(0.8), Inches(top), Inches(8.4), Inches(0.55 * row_count)).table
    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = DARK
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.size = Pt(12)
            p.font.color.rgb = WHITE
            p.alignment = PP_ALIGN.CENTER
    for r, row in enumerate(rows, 1):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = str(val)
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(12)
                p.font.color.rgb = GRAY
                p.alignment = PP_ALIGN.CENTER


def add_image(slide, path, left, top, width):
    if path.exists():
        slide.shapes.add_picture(str(path), Inches(left), Inches(top), width=Inches(width))


def add_footer(slide, num):
    box = slide.shapes.add_textbox(Inches(8.5), Inches(7.0), Inches(1.2), Inches(0.3))
    tf = box.text_frame
    tf.text = f"HydroGuard AI  |  {num}"
    tf.paragraphs[0].font.size = Pt(9)
    tf.paragraphs[0].font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
    tf.paragraphs[0].alignment = PP_ALIGN.RIGHT


def build():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # 1 Title
    slide = prs.slides.add_slide(blank)
    set_bg(slide, DARK)
    tag = slide.shapes.add_shape(1, Inches(0.7), Inches(0.9), Inches(3.2), Inches(0.45))
    tag.fill.solid()
    tag.fill.fore_color.rgb = MINT
    tag.line.fill.background()
    tag.text_frame.text = "DATA SCIENCE PROJECT"
    tag.text_frame.paragraphs[0].font.size = Pt(10)
    tag.text_frame.paragraphs[0].font.bold = True
    tag.text_frame.paragraphs[0].font.color.rgb = DARK

    title = slide.shapes.add_textbox(Inches(0.7), Inches(1.6), Inches(8.5), Inches(1.0))
    title.text_frame.text = "HydroGuard AI"
    title.text_frame.paragraphs[0].font.size = Pt(44)
    title.text_frame.paragraphs[0].font.bold = True
    title.text_frame.paragraphs[0].font.color.rgb = WHITE

    sub = slide.shapes.add_textbox(Inches(0.7), Inches(2.6), Inches(8.5), Inches(0.8))
    sub.text_frame.text = "Smart Water Crisis Prediction\nWater Leak Dataset"
    for p in sub.text_frame.paragraphs:
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(0xCC, 0xFB, 0xF1)

    members = slide.shapes.add_textbox(Inches(0.7), Inches(4.2), Inches(8.5), Inches(2.0))
    mtf = members.text_frame
    mtf.text = "Group Members"
    mtf.paragraphs[0].font.size = Pt(14)
    mtf.paragraphs[0].font.bold = True
    mtf.paragraphs[0].font.color.rgb = WHITE
    for line in [
        "22339617  SS Mathonsi",
        "22442801  Tshabalala",
        "22409287  Zwana A",
        "22327842  T Ngongoma",
    ]:
        p = mtf.add_paragraph()
        p.text = line
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
        p.space_before = Pt(4)
    add_footer(slide, 1)

    # 2 Agenda
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Presentation Overview")
    add_bullets(slide, [
        "Problem Statement",
        "Why We Chose the Water Leak Dataset",
        "Data Understanding",
        "Data Cleaning — What We Did and Why",
        "Key Findings & Visualisations",
        "Summary",
    ], top=1.8, size=20)
    add_footer(slide, 2)

    # 3 Problem
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Problem Statement", "Why HydroGuard AI is needed")
    add_bullets(slide, [
        "Communities face water crises from hidden leaks and abnormal water flow.",
        "Aging infrastructure causes damage before problems are detected.",
        "Traditional systems are reactive — they act after the crisis starts.",
        "This leads to water loss, high costs, and unsafe conditions.",
        "HydroGuard AI predicts crisis risk early using pressure and flow data.",
    ])
    callout = slide.shapes.add_shape(1, Inches(0.6), Inches(5.8), Inches(8.8), Inches(0.7))
    callout.fill.solid()
    callout.fill.fore_color.rgb = ACCENT
    callout.line.fill.background()
    callout.text_frame.text = "Goal: Proactive monitoring — not reactive response"
    callout.text_frame.paragraphs[0].font.size = Pt(16)
    callout.text_frame.paragraphs[0].font.bold = True
    callout.text_frame.paragraphs[0].font.color.rgb = WHITE
    callout.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    add_footer(slide, 3)

    # 4 Why dataset
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Why We Chose This Dataset", "Water Leak Dataset (Kaggle)")
    add_bullets(slide, [
        "Directly matches our problem — infrastructure pressure, flow, and leak risk.",
        "Contains exactly 3 key columns required by the assignment.",
        "Suitable for data cleaning, visualisation, and machine learning.",
        "Supports prediction of infrastructure stress and crisis risk.",
    ], top=1.7, height=2.2)
    add_table_slide(
        slide,
        ["Original Column", "Renamed Column", "Purpose"],
        [
            ["Pressure", "Pressure_Level", "Water pressure in pipes"],
            ["Flow Rate", "Water_Flow", "Speed of water movement"],
            ["Leak Status", "Crisis_Risk", "Low / Medium / High risk"],
        ],
        top=4.0,
    )
    add_footer(slide, 4)

    # 5 Data understanding
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Data Understanding", "Exploring the raw dataset")
    add_bullets(slide, [
        "Loaded water_leak_raw.csv — 353 rows, 8 columns.",
        "Checked data types: Pressure and Flow Rate are numeric; Leak Status is text.",
        "Found 2 missing Pressure values; Unused Column is 100% empty.",
        "Most records are Low risk; fewer Medium and High.",
        "Higher pressure + higher flow → more likely High leak status.",
    ])
    add_footer(slide, 5)

    # 6 Data cleaning
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Data Cleaning", "What we did and why")
    add_table_slide(
        slide,
        ["Step", "What We Did", "Why"],
        [
            ["1", "Selected 3 columns", "Assignment requires 3 key variables only"],
            ["2", "Renamed columns", "Clear HydroGuard AI naming"],
            ["3", "Removed missing rows", "ML needs complete records (353 → 351)"],
            ["4", "Removed duplicates", "Avoid biased counts (351 → 348)"],
            ["5", "Standardised labels", "Consistent Low / Medium / High"],
        ],
        top=1.7,
    )
    result = slide.shapes.add_textbox(Inches(0.8), Inches(5.5), Inches(8.4), Inches(0.6))
    result.text_frame.text = "Final cleaned dataset: 348 rows × 3 columns  |  Low: 244  Medium: 76  High: 28"
    result.text_frame.paragraphs[0].font.size = Pt(14)
    result.text_frame.paragraphs[0].font.bold = True
    result.text_frame.paragraphs[0].font.color.rgb = MINT
    add_footer(slide, 6)

    # 7 Chart - pressure
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Visualisation 1", "Pressure Level Distribution")
    add_image(slide, VIS / "chart1_pressure_distribution.png", 1.2, 1.5, 7.5)
    add_footer(slide, 7)

    # 8 Chart - scatter
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Visualisation 2", "Water Flow vs Pressure by Crisis Risk")
    add_image(slide, VIS / "chart2_flow_vs_pressure.png", 1.2, 1.5, 7.5)
    add_footer(slide, 8)

    # 9 Chart - pie + flow
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Visualisations 3 & 4", "Risk distribution and average flow")
    add_image(slide, VIS / "chart3_crisis_risk_pie.png", 0.5, 1.5, 4.2)
    add_image(slide, VIS / "chart4_flow_by_risk.png", 5.0, 1.5, 4.2)
    add_footer(slide, 9)

    # 10 ML results
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Machine Learning Result", "Random Forest — predicts Crisis_Risk")
    add_bullets(slide, [
        "Features: Pressure_Level, Water_Flow",
        "Target: Crisis_Risk (Low, Medium, High)",
        "Model accuracy: 87.4% on test data",
        "High risk linked to higher pressure and abnormal flow",
    ], top=1.7, height=2.0)
    add_image(slide, VIS / "chart5_prediction_results.png", 2.5, 3.8, 5.0)
    add_footer(slide, 10)

    # 11 Summary
    slide = prs.slides.add_slide(blank)
    set_bg(slide)
    add_header_bar(slide, "Summary", "What we achieved")
    add_bullets(slide, [
        "Identified the water crisis problem and need for proactive monitoring.",
        "Chose the Water Leak Dataset with 3 focused columns.",
        "Understood raw data: shape, missing values, patterns.",
        "Cleaned data: 353 → 348 usable records.",
        "Built charts and a model that predicts crisis risk from pressure and flow.",
        "Jupyter Notebook contains all code, markdown explanations, and outputs.",
    ])
    add_footer(slide, 11)

    # 12 Thank you
    slide = prs.slides.add_slide(blank)
    set_bg(slide, DARK)
    thanks = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.2))
    thanks.text_frame.text = "Thank You"
    thanks.text_frame.paragraphs[0].font.size = Pt(40)
    thanks.text_frame.paragraphs[0].font.bold = True
    thanks.text_frame.paragraphs[0].font.color.rgb = WHITE
    thanks.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    q = slide.shapes.add_textbox(Inches(1), Inches(3.8), Inches(8), Inches(0.6))
    q.text_frame.text = "Questions?"
    q.text_frame.paragraphs[0].font.size = Pt(22)
    q.text_frame.paragraphs[0].font.color.rgb = RGBColor(0xCC, 0xFB, 0xF1)
    q.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    add_footer(slide, 12)

    out_path = OUT / "HydroGuard_AI_Presentation.pptx"
    prs.save(out_path)
    print(f"Presentation saved: {out_path}")
    return out_path


if __name__ == "__main__":
    build()
