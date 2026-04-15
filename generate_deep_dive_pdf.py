#!/usr/bin/env python3
"""Generate a professional GEO Deep Dive PDF report from JSON data — full version with dashboard, competitive comparison, and potential impact."""

import json, sys, os, math
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white, black, Color
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                 TableStyle, PageBreak, KeepTogether)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.graphics.shapes import Drawing, Wedge, String, Circle, Line, Rect
from reportlab.graphics import renderPDF

HEBREW_FONT = None
for font_path in ["/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                  "/usr/share/fonts/truetype/noto/NotoSansHebrew-Regular.ttf",
                  "/usr/share/fonts/truetype/freefont/FreeSans.ttf"]:
    if os.path.exists(font_path):
        try:
            name = os.path.basename(font_path).replace(".ttf", "")
            pdfmetrics.registerFont(TTFont(name, font_path))
            HEBREW_FONT = name
            break
        except:
            pass

# Try bold variant
HEBREW_FONT_BOLD = None
for font_path in ["/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                  "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf"]:
    if os.path.exists(font_path):
        try:
            name = os.path.basename(font_path).replace(".ttf", "")
            pdfmetrics.registerFont(TTFont(name, font_path))
            HEBREW_FONT_BOLD = name
            break
        except:
            pass

DARK_BLUE = HexColor("#2B3A67")
LIGHT_GRAY = HexColor("#F2F2F2")
GREEN_BG = HexColor("#C6EFCE")
YELLOW_BG = HexColor("#FFEB9C")
RED_BG = HexColor("#FFC7CE")
MEDIUM_GRAY = HexColor("#999999")


def score_color(score):
    try:
        s = float(score)
        if s >= 8: return GREEN_BG
        if s >= 5: return YELLOW_BG
        return RED_BG
    except:
        return LIGHT_GRAY


def severity_color(sev):
    m = {"Critical": RED_BG, "High": YELLOW_BG, "Medium": HexColor("#E2EFDA"), "Low": LIGHT_GRAY}
    return m.get(sev, LIGHT_GRAY)


def create_gauge(score, width=200, height=120):
    """Create a semicircular gauge drawing for the GEO Health Score."""
    d = Drawing(width, height)
    cx, cy = width / 2, 30
    radius = 70

    # Background arc segments (red -> yellow -> green)
    segments = [
        (180, 144, HexColor("#FFC7CE")),  # 0-2 red
        (144, 108, HexColor("#FFD699")),  # 2-4 orange
        (108, 72, HexColor("#FFEB9C")),   # 4-6 yellow
        (72, 36, HexColor("#B8E0B8")),    # 6-8 light green
        (36, 0, HexColor("#C6EFCE")),     # 8-10 green
    ]
    for start_angle, end_angle, color in segments:
        w = Wedge(cx, cy, radius, end_angle, start_angle, fillColor=color, strokeColor=white, strokeWidth=1)
        d.add(w)

    # Inner white circle to make it a donut
    inner = Circle(cx, cy, radius * 0.55, fillColor=white, strokeColor=white)
    d.add(inner)

    # Needle
    try:
        s = float(score)
        angle = 180 - (s / 10.0) * 180
        rad = math.radians(angle)
        nx = cx + (radius * 0.7) * math.cos(rad)
        ny = cy + (radius * 0.7) * math.sin(rad)
        needle = Line(cx, cy, nx, ny, strokeColor=DARK_BLUE, strokeWidth=2.5)
        d.add(needle)
        center_dot = Circle(cx, cy, 4, fillColor=DARK_BLUE, strokeColor=DARK_BLUE)
        d.add(center_dot)
    except:
        pass

    # Score text
    score_str = str(round(float(score), 1)) if score else "N/A"
    font = HEBREW_FONT_BOLD or HEBREW_FONT or "Helvetica-Bold"
    s_text = String(cx, cy + radius * 0.15, score_str, fontSize=22, fillColor=DARK_BLUE,
                    textAnchor="middle", fontName=font)
    d.add(s_text)

    # Labels
    label_font = HEBREW_FONT or "Helvetica"
    d.add(String(cx - radius - 5, cy - 12, "0", fontSize=8, fillColor=MEDIUM_GRAY, textAnchor="middle", fontName=label_font))
    d.add(String(cx + radius + 5, cy - 12, "10", fontSize=8, fillColor=MEDIUM_GRAY, textAnchor="middle", fontName=label_font))
    d.add(String(cx, cy + radius + 8, "GEO Health Score", fontSize=10, fillColor=DARK_BLUE, textAnchor="middle", fontName=font))

    return d


def create_bar_chart_drawing(company_name, company_score, competitors, width=400, height=150):
    """Create a simple horizontal bar chart for competitive comparison."""
    d = Drawing(width, height)
    font = HEBREW_FONT or "Helvetica"
    bold_font = HEBREW_FONT_BOLD or HEBREW_FONT or "Helvetica-Bold"

    all_companies = [(company_name, company_score)] + [(c.get("name", ""), c.get("weighted_score", 0)) for c in competitors]
    bar_height = 20
    gap = 8
    label_width = 120
    chart_width = width - label_width - 40
    y_start = height - 25

    for i, (name, score) in enumerate(all_companies):
        y = y_start - i * (bar_height + gap)
        # Label
        truncated = name[:18] + "..." if len(name) > 18 else name
        d.add(String(label_width - 5, y + 5, truncated, fontSize=8, fillColor=black,
                     textAnchor="end", fontName=bold_font if i == 0 else font))
        # Bar
        bar_w = max((float(score) / 10.0) * chart_width, 2)
        color = DARK_BLUE if i == 0 else HexColor("#8899BB")
        d.add(Rect(label_width, y, bar_w, bar_height, fillColor=color, strokeColor=None))
        # Score label
        d.add(String(label_width + bar_w + 5, y + 5, str(round(float(score), 1)),
                     fontSize=8, fillColor=black, fontName=font))

    return d


def create_deep_dive_pdf(data, output_path):
    doc = SimpleDocTemplate(output_path, pagesize=A4,
                            leftMargin=20*mm, rightMargin=20*mm,
                            topMargin=20*mm, bottomMargin=20*mm)

    styles = getSampleStyleSheet()
    font = HEBREW_FONT or "Helvetica"
    bold_font = HEBREW_FONT_BOLD or HEBREW_FONT or "Helvetica-Bold"

    title_style = ParagraphStyle("Title2", parent=styles["Title"], fontName=bold_font, fontSize=20, textColor=DARK_BLUE, spaceAfter=4)
    h1 = ParagraphStyle("H1", parent=styles["Heading1"], fontName=bold_font, fontSize=14, textColor=DARK_BLUE, spaceAfter=8)
    h2 = ParagraphStyle("H2", parent=styles["Heading2"], fontName=bold_font, fontSize=12, textColor=DARK_BLUE, spaceAfter=6)
    normal = ParagraphStyle("Norm", parent=styles["Normal"], fontName=font, fontSize=9, leading=13)
    bold_style = ParagraphStyle("Bold", parent=normal, fontName=bold_font, fontSize=9, leading=13)
    small = ParagraphStyle("Small", parent=normal, fontSize=8, leading=11)
    center_style = ParagraphStyle("Center", parent=normal, alignment=TA_CENTER, fontSize=9)

    story = []
    profile = data.get("profile", {})
    presence = data.get("digital_presence", {})
    scores = data.get("scores", {})
    weighted = data.get("weighted_score", 0)
    potential = data.get("potential_score", 0)
    failures = data.get("failures", [])
    recommendations = data.get("recommendations", [])
    competitors = data.get("competitors", [])
    company_en = profile.get("name_en", "")
    company_he = profile.get("name_he", "")
    date_str = data.get("date", "")

    engines = ["chatgpt", "gemini", "google_ai_overview", "claude", "grok", "google_organic"]
    eng_labels = {"chatgpt": "ChatGPT", "gemini": "Gemini", "google_ai_overview": "Google AI Overview",
                  "claude": "Claude", "grok": "Grok", "google_organic": "Google Organic"}

    # ===== Page 1: Cover / Dashboard =====
    story.append(Paragraph("GEO Deep Dive Analysis", title_style))
    story.append(Paragraph(company_en, ParagraphStyle("Sub", parent=h1, fontSize=16, spaceAfter=2)))
    story.append(Paragraph(f"Analysis Date: {date_str}", normal))
    story.append(Spacer(1, 8*mm))

    # Gauge
    gauge = create_gauge(weighted)
    story.append(gauge)
    story.append(Spacer(1, 3*mm))

    # Dashboard summary table
    critical_count = sum(1 for f in failures if f.get("severity") == "Critical")
    dash_data = [
        ["Current Score", "Potential Score", "Critical Failures", "Total Recommendations"],
        [str(round(weighted, 1)), str(round(potential, 1)) if potential else "N/A",
         str(critical_count), str(len(recommendations))]
    ]
    dash_table = Table(dash_data, colWidths=[40*mm, 40*mm, 40*mm, 45*mm])
    dash_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), DARK_BLUE),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("FONTSIZE", (0, 1), (-1, 1), 14),
        ("FONTNAME", (0, 1), (-1, 1), bold_font),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#D9D9D9")),
        ("BACKGROUND", (0, 1), (0, 1), score_color(weighted)),
        ("BACKGROUND", (2, 1), (2, 1), RED_BG if critical_count > 0 else GREEN_BG),
    ]))
    story.append(dash_table)
    story.append(Spacer(1, 5*mm))

    # Top 3 critical findings
    critical_failures = [f for f in failures if f.get("severity") == "Critical"][:3]
    if critical_failures:
        story.append(Paragraph("Top Critical Findings", h2))
        for i, f in enumerate(critical_failures):
            story.append(Paragraph(f"<b>{i+1}.</b> {f.get('failure', '')}", small))
        story.append(Spacer(1, 3*mm))

    # Competitive comparison bar chart
    if competitors:
        story.append(Paragraph("Competitive Overview", h2))
        bar_drawing = create_bar_chart_drawing(company_en, weighted, competitors)
        story.append(bar_drawing)

    story.append(PageBreak())

    # ===== Page 2: Company Profile =====
    story.append(Paragraph("Company Profile", h1))

    profile_data = [
        ["Field", "Value"],
        ["Company (EN)", company_en],
        ["Company (HE)", company_he],
        ["Founded", str(profile.get("founded", ""))],
        ["Location", profile.get("location", "")],
        ["CEO", profile.get("ceo", "")],
        ["Sector", profile.get("sector", "")],
        ["Employees", str(profile.get("employees", ""))],
        ["Revenue / Size", str(profile.get("revenue", ""))],
        ["Website", profile.get("url", "")],
        ["Ad Agency", profile.get("agency", "")],
    ]
    t = Table(profile_data, colWidths=[45*mm, 120*mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), DARK_BLUE),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#D9D9D9")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [white, LIGHT_GRAY]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(t)
    story.append(Spacer(1, 5*mm))

    if profile.get("activity_israel"):
        story.append(Paragraph("Activity in Israel", h2))
        story.append(Paragraph(profile["activity_israel"], normal))
        story.append(Spacer(1, 3*mm))

    if profile.get("activity_international"):
        story.append(Paragraph("International Activity", h2))
        story.append(Paragraph(profile["activity_international"], normal))

    story.append(PageBreak())

    # ===== Page 3: Digital Presence =====
    story.append(Paragraph("Digital Presence", h1))

    all_channels = [
        "linkedin", "instagram", "facebook", "tiktok", "youtube",
        "wikipedia", "wikidata", "knowledge_panel",
        "google_reviews", "trustpilot", "glassdoor",
        "website",
        "chatgpt", "gemini", "google_ai_overview", "claude", "grok"
    ]
    channel_labels = {
        "linkedin": "LinkedIn", "instagram": "Instagram", "facebook": "Facebook",
        "tiktok": "TikTok", "youtube": "YouTube",
        "wikipedia": "Wikipedia", "wikidata": "Wikidata",
        "knowledge_panel": "Knowledge Panel",
        "google_reviews": "Google Reviews", "trustpilot": "TrustPilot",
        "glassdoor": "Glassdoor", "website": "Website",
        "chatgpt": "ChatGPT", "gemini": "Gemini",
        "google_ai_overview": "Google AI Overview", "claude": "Claude", "grok": "Grok"
    }

    dp_data = [["Channel", "Status", "Score", "Key Findings"]]
    dp_colors = []
    for ch in all_channels:
        info = presence.get(ch, {})
        sc = info.get("score", "")
        dp_data.append([channel_labels.get(ch, ch), info.get("status", ""), str(sc),
                        Paragraph(info.get("findings", ""), small)])
        dp_colors.append(score_color(sc))

    t2 = Table(dp_data, colWidths=[35*mm, 18*mm, 13*mm, 99*mm])
    style2 = [
        ("BACKGROUND", (0, 0), (-1, 0), DARK_BLUE),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#D9D9D9")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ALIGN", (1, 0), (2, -1), "CENTER"),
    ]
    for i, c in enumerate(dp_colors):
        style2.append(("BACKGROUND", (2, i+1), (2, i+1), c))
    t2.setStyle(TableStyle(style2))
    story.append(t2)

    story.append(PageBreak())

    # ===== Page 4: GEO Scores =====
    story.append(Paragraph("GEO Scores", h1))
    weights = data.get("weights", {})

    sc_data = [["Engine", "Weight", "Score"]]
    sc_colors = []
    for eng in engines:
        sc = scores.get(eng, 0)
        sc_data.append([eng_labels.get(eng, eng), f"{weights.get(eng, 0)}%", str(sc)])
        sc_colors.append(score_color(sc))
    sc_data.append(["WEIGHTED SCORE", "", str(round(weighted, 1))])

    t3 = Table(sc_data, colWidths=[55*mm, 25*mm, 25*mm])
    style3 = [
        ("BACKGROUND", (0, 0), (-1, 0), DARK_BLUE),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#D9D9D9")),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("BACKGROUND", (0, -1), (-1, -1), DARK_BLUE),
        ("TEXTCOLOR", (0, -1), (-1, -1), white),
        ("FONTSIZE", (0, -1), (-1, -1), 11),
        ("FONTNAME", (0, -1), (-1, -1), bold_font),
    ]
    for i, c in enumerate(sc_colors):
        style3.append(("BACKGROUND", (2, i+1), (2, i+1), c))
    t3.setStyle(TableStyle(style3))
    story.append(t3)
    story.append(Spacer(1, 5*mm))

    # ===== Competitive Comparison =====
    if competitors:
        story.append(Paragraph("Competitive Comparison", h1))

        comp_data = [["Company", "Website", "Weighted Score", "vs. Analyzed"]]
        comp_data.append([Paragraph(f"<b>{company_en}</b>", small), profile.get("url", ""),
                          str(round(weighted, 1)), "—"])
        for comp in competitors:
            diff = round(comp.get("weighted_score", 0) - weighted, 1)
            diff_str = f"+{diff}" if diff > 0 else str(diff)
            comp_data.append([comp.get("name", ""), comp.get("url", ""),
                              str(comp.get("weighted_score", 0)), diff_str])

        t_comp = Table(comp_data, colWidths=[45*mm, 55*mm, 30*mm, 30*mm])
        t_comp.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), DARK_BLUE),
            ("TEXTCOLOR", (0, 0), (-1, 0), white),
            ("FONTNAME", (0, 0), (-1, -1), font),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#D9D9D9")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ALIGN", (2, 0), (-1, -1), "CENTER"),
            ("BACKGROUND", (0, 1), (-1, 1), HexColor("#E8EBF0")),
            ("ROWBACKGROUNDS", (0, 2), (-1, -1), [white, LIGHT_GRAY]),
        ]))
        story.append(t_comp)

    story.append(PageBreak())

    # ===== Failures =====
    story.append(Paragraph("Key GEO Failures", h1))
    f_data = [["#", "Failure", "Severity", "Affected Engines"]]
    f_styles = []
    for i, f in enumerate(failures):
        sev = f.get("severity", "")
        ae = f.get("affected_engines", "")
        if isinstance(ae, list):
            ae = ", ".join(str(x) for x in ae)
        f_data.append([str(i+1), Paragraph(f.get("failure", ""), small), sev, Paragraph(str(ae), small)])
        f_styles.append(severity_color(sev))

    t4 = Table(f_data, colWidths=[8*mm, 80*mm, 22*mm, 55*mm])
    style4 = [
        ("BACKGROUND", (0, 0), (-1, 0), DARK_BLUE),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#D9D9D9")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 0), (2, -1), "CENTER"),
    ]
    for i, c in enumerate(f_styles):
        style4.append(("BACKGROUND", (2, i+1), (2, i+1), c))
    t4.setStyle(TableStyle(style4))
    story.append(t4)
    story.append(Spacer(1, 8*mm))

    # ===== Recommendations =====
    story.append(Paragraph("Recommendations", h1))
    r_data = [["#", "Recommendation", "Priority", "Effort", "Potential Impact"]]
    for i, rec in enumerate(recommendations):
        r_data.append([str(i+1), Paragraph(rec.get("recommendation", ""), small),
                       rec.get("priority", ""), rec.get("effort", ""),
                       Paragraph(rec.get("potential_impact", ""), small)])

    t5 = Table(r_data, colWidths=[8*mm, 70*mm, 18*mm, 28*mm, 41*mm])
    t5.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), DARK_BLUE),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, -1), font),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#D9D9D9")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 0), (3, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [white, LIGHT_GRAY]),
    ]))
    story.append(t5)
    story.append(Spacer(1, 5*mm))

    # Impact summary
    impact_text = data.get("impact_summary", "")
    if not impact_text and potential:
        impact_text = f"Implementing all High-priority recommendations could improve the GEO score from {round(weighted, 1)} to approximately {round(potential, 1)}"
    if impact_text:
        impact_style = ParagraphStyle("Impact", parent=bold_style, fontSize=10, textColor=DARK_BLUE, spaceAfter=4)
        story.append(Paragraph(impact_text, impact_style))

    doc.build(story)
    print(f"PDF saved: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python generate_deep_dive_pdf.py <json_file> <output_pdf>")
        sys.exit(1)
    with open(sys.argv[1], "r", encoding="utf-8") as f:
        data = json.load(f)
    create_deep_dive_pdf(data, sys.argv[2])
