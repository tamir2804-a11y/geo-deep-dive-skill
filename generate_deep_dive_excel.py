#!/usr/bin/env python3
"""Generate a professional GEO Deep Dive Excel file from JSON data — 6-sheet version."""

import json, sys, math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import RadarChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter


def style_header_row(ws, row, cols, fill, font, border):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = font
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border


DARK = PatternFill("solid", fgColor="2B3A67")
WHITE_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Arial", bold=True, size=14, color="2B3A67")
SUBTITLE_FONT = Font(name="Arial", bold=True, size=12, color="2B3A67")
BOLD = Font(name="Arial", bold=True, size=10)
NORMAL = Font(name="Arial", size=10)
LINK_FONT = Font(name="Arial", size=10, color="0563C1", underline="single")
ALT = PatternFill("solid", fgColor="F2F2F2")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
GREEN = PatternFill("solid", fgColor="C6EFCE")
YELLOW = PatternFill("solid", fgColor="FFEB9C")
RED = PatternFill("solid", fgColor="FFC7CE")
BORDER = Border(
    left=Side("thin", color="D9D9D9"), right=Side("thin", color="D9D9D9"),
    top=Side("thin", color="D9D9D9"), bottom=Side("thin", color="D9D9D9"))


def score_fill(score):
    try:
        s = float(score)
        if s >= 8: return GREEN
        if s >= 5: return YELLOW
        return RED
    except:
        return PatternFill()


def create_deep_dive_excel(data, output_path):
    wb = Workbook()

    profile = data.get("profile", {})
    presence = data.get("digital_presence", {})
    scores = data.get("scores", {})
    weights = data.get("weights", {})
    failures = data.get("failures", [])
    recommendations = data.get("recommendations", [])
    competitors = data.get("competitors", [])
    weighted_score = data.get("weighted_score", 0)
    potential_score = data.get("potential_score", 0)
    company_en = profile.get("name_en", profile.get("name_he", ""))
    date_str = data.get("date", "")

    engines = ["chatgpt", "gemini", "google_ai_overview", "claude", "grok", "google_organic"]
    engine_labels = {
        "chatgpt": "ChatGPT", "gemini": "Gemini", "google_ai_overview": "Google AI Overview",
        "claude": "Claude", "grok": "Grok", "google_organic": "Google Organic"
    }

    # ==================== Sheet 1: Dashboard ====================
    ws1 = wb.active
    ws1.title = "Dashboard"
    ws1.sheet_properties.tabColor = "2B3A67"

    ws1.merge_cells("A1:F1")
    ws1["A1"] = f"GEO Deep Dive — {company_en}"
    ws1["A1"].font = Font(name="Arial", bold=True, size=18, color="2B3A67")
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 40

    ws1.merge_cells("A2:F2")
    ws1["A2"] = f"Analysis Date: {date_str}"
    ws1["A2"].font = Font(name="Arial", size=11, color="666666")
    ws1["A2"].alignment = Alignment(horizontal="center")

    # GEO Health Score box
    ws1.merge_cells("A4:B6")
    ws1["A4"] = "GEO HEALTH SCORE"
    ws1["A4"].font = Font(name="Arial", bold=True, size=12, color="FFFFFF")
    ws1["A4"].fill = DARK
    ws1["A4"].alignment = Alignment(horizontal="center", vertical="center")
    for r in range(4, 7):
        for c in range(1, 3):
            ws1.cell(row=r, column=c).fill = DARK
            ws1.cell(row=r, column=c).border = BORDER

    ws1.merge_cells("C4:D6")
    ws1["C4"] = round(weighted_score, 1)
    ws1["C4"].font = Font(name="Arial", bold=True, size=28, color="2B3A67")
    ws1["C4"].alignment = Alignment(horizontal="center", vertical="center")
    ws1["C4"].number_format = "0.0"
    ws1["C4"].fill = score_fill(weighted_score)
    for r in range(4, 7):
        for c in range(3, 5):
            ws1.cell(row=r, column=c).fill = score_fill(weighted_score)
            ws1.cell(row=r, column=c).border = BORDER

    ws1.merge_cells("E4:F6")
    ws1["E4"] = f"Potential: {round(potential_score, 1)}" if potential_score else "Potential: N/A"
    ws1["E4"].font = Font(name="Arial", bold=True, size=14, color="2B3A67")
    ws1["E4"].alignment = Alignment(horizontal="center", vertical="center")
    for r in range(4, 7):
        for c in range(5, 7):
            ws1.cell(row=r, column=c).border = BORDER

    # Quick summary
    critical_count = sum(1 for f in failures if f.get("severity") == "Critical")
    ws1["A8"] = "Critical Failures:"
    ws1["A8"].font = BOLD
    ws1["B8"] = critical_count
    ws1["B8"].font = Font(name="Arial", bold=True, size=12, color="FF0000")
    ws1["C8"] = "Total Failures:"
    ws1["C8"].font = BOLD
    ws1["D8"] = len(failures)
    ws1["D8"].font = BOLD
    ws1["E8"] = "Recommendations:"
    ws1["E8"].font = BOLD
    ws1["F8"] = len(recommendations)
    ws1["F8"].font = BOLD

    # Radar chart data (placed in hidden area)
    radar_start = 11
    ws1.cell(row=radar_start, column=1, value="Engine").font = BOLD
    ws1.cell(row=radar_start, column=2, value="Score").font = BOLD
    for i, eng in enumerate(engines):
        ws1.cell(row=radar_start + 1 + i, column=1, value=engine_labels.get(eng, eng)).font = NORMAL
        ws1.cell(row=radar_start + 1 + i, column=2, value=scores.get(eng, 0)).font = NORMAL

    radar = RadarChart()
    radar.type = "filled"
    radar.title = "GEO Score by AI Engine"
    radar.style = 10
    cats = Reference(ws1, min_col=1, min_row=radar_start + 1, max_row=radar_start + len(engines))
    vals = Reference(ws1, min_col=2, min_row=radar_start, max_row=radar_start + len(engines))
    radar.add_data(vals, titles_from_data=True)
    radar.set_categories(cats)
    radar.width = 16
    radar.height = 12
    ws1.add_chart(radar, "A20")

    # Competitor comparison bar chart data
    comp_start = radar_start
    ws1.cell(row=comp_start, column=4, value="Company").font = BOLD
    ws1.cell(row=comp_start, column=5, value="Weighted Score").font = BOLD
    ws1.cell(row=comp_start + 1, column=4, value=company_en).font = NORMAL
    ws1.cell(row=comp_start + 1, column=5, value=round(weighted_score, 1)).font = NORMAL
    for i, comp in enumerate(competitors):
        ws1.cell(row=comp_start + 2 + i, column=4, value=comp.get("name", "")).font = NORMAL
        ws1.cell(row=comp_start + 2 + i, column=5, value=comp.get("weighted_score", 0)).font = NORMAL

    if competitors:
        bar = BarChart()
        bar.type = "col"
        bar.title = "Competitive Comparison"
        bar.style = 10
        bar.y_axis.title = "Weighted GEO Score"
        bar.y_axis.scaling.min = 0
        bar.y_axis.scaling.max = 10
        bar_cats = Reference(ws1, min_col=4, min_row=comp_start + 1, max_row=comp_start + 1 + len(competitors))
        bar_vals = Reference(ws1, min_col=5, min_row=comp_start, max_row=comp_start + 1 + len(competitors))
        bar.add_data(bar_vals, titles_from_data=True)
        bar.set_categories(bar_cats)
        bar.width = 16
        bar.height = 12
        bar.series[0].graphicalProperties.solidFill = "2B3A67"
        ws1.add_chart(bar, "H20")

    for col in "ABCDEF":
        ws1.column_dimensions[col].width = 18

    # ==================== Sheet 2: Company Profile ====================
    ws2 = wb.create_sheet("Company Profile")
    ws2.merge_cells("A1:B1")
    ws2["A1"] = f"Company Profile — {company_en}"
    ws2["A1"].font = TITLE_FONT
    ws2["A1"].alignment = Alignment(horizontal="center")
    ws2.row_dimensions[1].height = 35

    fields = [
        ("Company Name", profile.get("name_en", "")),
        ("Hebrew Name", profile.get("name_he", "")),
        ("Founded", profile.get("founded", "")),
        ("Location", profile.get("location", "")),
        ("CEO", profile.get("ceo", "")),
        ("Sector", profile.get("sector", "")),
        ("Employees", profile.get("employees", "")),
        ("Revenue / Size", profile.get("revenue", "")),
        ("Website", profile.get("url", "")),
        ("Ad Agency", profile.get("agency", "")),
    ]

    for i, (field, val) in enumerate(fields):
        r = i + 3
        ws2.cell(row=r, column=1, value=field).font = BOLD
        cell = ws2.cell(row=r, column=2, value=str(val))
        cell.font = NORMAL
        if field == "Website" and str(val).startswith("http"):
            cell.hyperlink = str(val)
            cell.font = LINK_FONT
        ws2.cell(row=r, column=1).border = BORDER
        cell.border = BORDER

    act_row = len(fields) + 4
    ws2.cell(row=act_row, column=1, value="Activity in Israel").font = SUBTITLE_FONT
    ws2.merge_cells(f"A{act_row+1}:B{act_row+3}")
    c = ws2.cell(row=act_row + 1, column=1, value=profile.get("activity_israel", ""))
    c.font = NORMAL
    c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")

    intl_row = act_row + 5
    ws2.cell(row=intl_row, column=1, value="International Activity").font = SUBTITLE_FONT
    ws2.merge_cells(f"A{intl_row+1}:B{intl_row+3}")
    c = ws2.cell(row=intl_row + 1, column=1, value=profile.get("activity_international", ""))
    c.font = NORMAL
    c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")

    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 55

    # ==================== Sheet 3: Digital Presence ====================
    ws3 = wb.create_sheet("Digital Presence")
    ws3.merge_cells("A1:D1")
    ws3["A1"] = f"Digital Presence — {company_en}"
    ws3["A1"].font = TITLE_FONT
    ws3.row_dimensions[1].height = 35

    headers3 = ["Channel", "Status", "Score (1-10)", "Key Findings"]
    for j, h in enumerate(headers3, 1):
        ws3.cell(row=3, column=j, value=h)
    style_header_row(ws3, 3, 4, DARK, WHITE_FONT, BORDER)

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
        "knowledge_panel": "Google Knowledge Panel",
        "google_reviews": "Google Reviews", "trustpilot": "TrustPilot",
        "glassdoor": "Glassdoor", "website": "Website",
        "chatgpt": "ChatGPT", "gemini": "Gemini",
        "google_ai_overview": "Google AI Overview", "claude": "Claude", "grok": "Grok"
    }

    for i, ch in enumerate(all_channels):
        r = 4 + i
        info = presence.get(ch, {})
        fill = ALT if i % 2 == 1 else WHITE_FILL
        ws3.cell(row=r, column=1, value=channel_labels.get(ch, ch)).font = BOLD
        ws3.cell(row=r, column=2, value=info.get("status", "")).font = NORMAL
        score_cell = ws3.cell(row=r, column=3, value=info.get("score", ""))
        score_cell.font = NORMAL
        score_cell.alignment = Alignment(horizontal="center")
        ws3.cell(row=r, column=4, value=info.get("findings", "")).font = NORMAL
        ws3.cell(row=r, column=4).alignment = Alignment(wrap_text=True, vertical="top")
        for c in range(1, 5):
            ws3.cell(row=r, column=c).fill = fill
            ws3.cell(row=r, column=c).border = BORDER
        ws3.row_dimensions[r].height = 45

    last3 = 3 + len(all_channels)
    ws3.conditional_formatting.add(f"C4:C{last3}", CellIsRule(operator="greaterThanOrEqual", formula=["8"], fill=GREEN))
    ws3.conditional_formatting.add(f"C4:C{last3}", CellIsRule(operator="between", formula=["5", "7.9"], fill=YELLOW))
    ws3.conditional_formatting.add(f"C4:C{last3}", CellIsRule(operator="lessThan", formula=["5"], fill=RED))

    ws3.column_dimensions["A"].width = 28
    ws3.column_dimensions["B"].width = 14
    ws3.column_dimensions["C"].width = 14
    ws3.column_dimensions["D"].width = 65
    ws3.freeze_panes = "A4"

    # ==================== Sheet 4: GEO Scores ====================
    ws4 = wb.create_sheet("GEO Scores")
    ws4.merge_cells("A1:C1")
    ws4["A1"] = f"GEO Scores — {company_en}"
    ws4["A1"].font = TITLE_FONT
    ws4.row_dimensions[1].height = 35

    headers4 = ["AI Engine", "Weight (%)", "Score (1-10)"]
    for j, h in enumerate(headers4, 1):
        ws4.cell(row=3, column=j, value=h)
    style_header_row(ws4, 3, 3, DARK, WHITE_FONT, BORDER)

    for i, eng in enumerate(engines):
        r = 4 + i
        ws4.cell(row=r, column=1, value=engine_labels.get(eng, eng)).font = BOLD
        w_cell = ws4.cell(row=r, column=2, value=weights.get(eng, 0))
        w_cell.font = NORMAL
        w_cell.alignment = Alignment(horizontal="center")
        w_cell.number_format = "0"
        s_cell = ws4.cell(row=r, column=3, value=scores.get(eng, 0))
        s_cell.font = NORMAL
        s_cell.alignment = Alignment(horizontal="center")
        s_cell.number_format = "0.0"
        for c in range(1, 4):
            ws4.cell(row=r, column=c).border = BORDER

    ws_row = 4 + len(engines) + 1
    ws4.cell(row=ws_row, column=1, value="Weighted Score").font = Font(name="Arial", bold=True, size=12)
    ws4.cell(row=ws_row, column=3, value=round(weighted_score, 1)).font = Font(name="Arial", bold=True, size=14, color="2B3A67")
    ws4.cell(row=ws_row, column=3).alignment = Alignment(horizontal="center")
    ws4.cell(row=ws_row, column=3).number_format = "0.0"
    for c in range(1, 4):
        ws4.cell(row=ws_row, column=c).border = BORDER

    last4 = 3 + len(engines)
    ws4.conditional_formatting.add(f"C4:C{last4}", CellIsRule(operator="greaterThanOrEqual", formula=["8"], fill=GREEN))
    ws4.conditional_formatting.add(f"C4:C{last4}", CellIsRule(operator="between", formula=["5", "7.9"], fill=YELLOW))
    ws4.conditional_formatting.add(f"C4:C{last4}", CellIsRule(operator="lessThan", formula=["5"], fill=RED))

    # Radar chart on scores sheet too
    radar2_start = ws_row + 2
    ws4.cell(row=radar2_start, column=1, value="Engine").font = BOLD
    ws4.cell(row=radar2_start, column=2, value="Score").font = BOLD
    for i, eng in enumerate(engines):
        ws4.cell(row=radar2_start + 1 + i, column=1, value=engine_labels.get(eng, eng))
        ws4.cell(row=radar2_start + 1 + i, column=2, value=scores.get(eng, 0))

    radar2 = RadarChart()
    radar2.type = "filled"
    radar2.title = "Score Distribution"
    radar2.style = 10
    cats2 = Reference(ws4, min_col=1, min_row=radar2_start + 1, max_row=radar2_start + len(engines))
    vals2 = Reference(ws4, min_col=2, min_row=radar2_start, max_row=radar2_start + len(engines))
    radar2.add_data(vals2, titles_from_data=True)
    radar2.set_categories(cats2)
    radar2.width = 16
    radar2.height = 12
    ws4.add_chart(radar2, "E3")

    ws4.column_dimensions["A"].width = 25
    ws4.column_dimensions["B"].width = 14
    ws4.column_dimensions["C"].width = 14
    ws4.freeze_panes = "A4"

    # ==================== Sheet 5: Competitive Comparison ====================
    ws5 = wb.create_sheet("Competitive Comparison")
    ws5.merge_cells("A1:D1")
    ws5["A1"] = f"Competitive Comparison — {company_en}"
    ws5["A1"].font = TITLE_FONT
    ws5.row_dimensions[1].height = 35

    comp_headers = ["Company", "Website", "Weighted Score", "vs. Analyzed Company"]
    for j, h in enumerate(comp_headers, 1):
        ws5.cell(row=3, column=j, value=h)
    style_header_row(ws5, 3, 4, DARK, WHITE_FONT, BORDER)

    # Analyzed company row
    r = 4
    ws5.cell(row=r, column=1, value=f"{company_en} (analyzed)").font = Font(name="Arial", bold=True, size=10, color="2B3A67")
    url_val = profile.get("url", "")
    url_cell = ws5.cell(row=r, column=2, value=str(url_val))
    if str(url_val).startswith("http"):
        url_cell.hyperlink = str(url_val)
        url_cell.font = LINK_FONT
    else:
        url_cell.font = NORMAL
    ws5.cell(row=r, column=3, value=round(weighted_score, 1)).font = Font(name="Arial", bold=True, size=11)
    ws5.cell(row=r, column=3).alignment = Alignment(horizontal="center")
    ws5.cell(row=r, column=3).number_format = "0.0"
    ws5.cell(row=r, column=4, value="—").font = NORMAL
    ws5.cell(row=r, column=4).alignment = Alignment(horizontal="center")
    for c in range(1, 5):
        ws5.cell(row=r, column=c).border = BORDER
        ws5.cell(row=r, column=c).fill = PatternFill("solid", fgColor="E8EBF0")

    # Competitor rows
    for i, comp in enumerate(competitors):
        r = 5 + i
        fill = ALT if i % 2 == 0 else WHITE_FILL
        ws5.cell(row=r, column=1, value=comp.get("name", "")).font = BOLD
        comp_url = comp.get("url", "")
        comp_url_cell = ws5.cell(row=r, column=2, value=str(comp_url))
        if str(comp_url).startswith("http"):
            comp_url_cell.hyperlink = str(comp_url)
            comp_url_cell.font = LINK_FONT
        else:
            comp_url_cell.font = NORMAL
        comp_score = comp.get("weighted_score", 0)
        ws5.cell(row=r, column=3, value=comp_score).font = NORMAL
        ws5.cell(row=r, column=3).alignment = Alignment(horizontal="center")
        ws5.cell(row=r, column=3).number_format = "0.0"
        diff = round(comp_score - weighted_score, 1)
        diff_str = f"+{diff}" if diff > 0 else str(diff)
        diff_cell = ws5.cell(row=r, column=4, value=diff_str)
        diff_cell.font = Font(name="Arial", size=10, color="FF0000" if diff > 0 else "008000" if diff < 0 else "000000")
        diff_cell.alignment = Alignment(horizontal="center")
        for c in range(1, 5):
            ws5.cell(row=r, column=c).fill = fill
            ws5.cell(row=r, column=c).border = BORDER

    # Bar chart
    if competitors:
        chart_data_start = 4 + len(competitors) + 2
        ws5.cell(row=chart_data_start, column=1, value="Company").font = BOLD
        ws5.cell(row=chart_data_start, column=2, value="Score").font = BOLD
        ws5.cell(row=chart_data_start + 1, column=1, value=company_en)
        ws5.cell(row=chart_data_start + 1, column=2, value=round(weighted_score, 1))
        for i, comp in enumerate(competitors):
            ws5.cell(row=chart_data_start + 2 + i, column=1, value=comp.get("name", ""))
            ws5.cell(row=chart_data_start + 2 + i, column=2, value=comp.get("weighted_score", 0))

        bar2 = BarChart()
        bar2.type = "col"
        bar2.title = "GEO Score Comparison"
        bar2.style = 10
        bar2.y_axis.title = "Weighted GEO Score"
        bar2.y_axis.scaling.min = 0
        bar2.y_axis.scaling.max = 10
        bar2_cats = Reference(ws5, min_col=1, min_row=chart_data_start + 1, max_row=chart_data_start + 1 + len(competitors))
        bar2_vals = Reference(ws5, min_col=2, min_row=chart_data_start, max_row=chart_data_start + 1 + len(competitors))
        bar2.add_data(bar2_vals, titles_from_data=True)
        bar2.set_categories(bar2_cats)
        bar2.width = 18
        bar2.height = 12
        ws5.add_chart(bar2, "A" + str(chart_data_start + len(competitors) + 4))

    ws5.column_dimensions["A"].width = 30
    ws5.column_dimensions["B"].width = 35
    ws5.column_dimensions["C"].width = 18
    ws5.column_dimensions["D"].width = 22
    ws5.freeze_panes = "A4"

    # ==================== Sheet 6: Failures & Recommendations ====================
    ws6 = wb.create_sheet("Failures & Recommendations")

    ws6.merge_cells("A1:D1")
    ws6["A1"] = "Key GEO Failures"
    ws6["A1"].font = TITLE_FONT
    ws6.row_dimensions[1].height = 30

    fail_headers = ["#", "Failure", "Severity", "Affected Engines"]
    for j, h in enumerate(fail_headers, 1):
        ws6.cell(row=3, column=j, value=h)
    style_header_row(ws6, 3, 4, DARK, WHITE_FONT, BORDER)

    sev_fills = {
        "Critical": PatternFill("solid", fgColor="FFC7CE"),
        "High": PatternFill("solid", fgColor="FFEB9C"),
        "Medium": PatternFill("solid", fgColor="E2EFDA"),
        "Low": PatternFill("solid", fgColor="F2F2F2")
    }

    for i, f in enumerate(failures):
        r = 4 + i
        ws6.cell(row=r, column=1, value=i + 1).font = NORMAL
        ws6.cell(row=r, column=1).alignment = Alignment(horizontal="center")
        ws6.cell(row=r, column=2, value=f.get("failure", "")).font = NORMAL
        ws6.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
        sev = f.get("severity", "")
        sev_cell = ws6.cell(row=r, column=3, value=sev)
        sev_cell.font = BOLD
        sev_cell.alignment = Alignment(horizontal="center")
        sev_cell.fill = sev_fills.get(sev, PatternFill())
        ae = f.get("affected_engines", "")
        if isinstance(ae, list):
            ae = ", ".join(str(x) for x in ae)
        ws6.cell(row=r, column=4, value=ae).font = NORMAL
        for c in range(1, 5):
            ws6.cell(row=r, column=c).border = BORDER
        ws6.row_dimensions[r].height = 35

    # Recommendations section
    rec_start = 4 + len(failures) + 2
    ws6.merge_cells(f"A{rec_start}:F{rec_start}")
    ws6.cell(row=rec_start, column=1, value="Recommendations").font = TITLE_FONT
    ws6.row_dimensions[rec_start].height = 30

    rec_headers = ["#", "Recommendation", "Priority", "Effort", "Potential Impact", "Related Failure"]
    for j, h in enumerate(rec_headers, 1):
        ws6.cell(row=rec_start + 2, column=j, value=h)
    style_header_row(ws6, rec_start + 2, 6, DARK, WHITE_FONT, BORDER)

    for i, rec in enumerate(recommendations):
        r = rec_start + 3 + i
        ws6.cell(row=r, column=1, value=i + 1).font = NORMAL
        ws6.cell(row=r, column=1).alignment = Alignment(horizontal="center")
        ws6.cell(row=r, column=2, value=rec.get("recommendation", "")).font = NORMAL
        ws6.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
        pri = rec.get("priority", "")
        pri_cell = ws6.cell(row=r, column=3, value=pri)
        pri_cell.font = BOLD
        pri_cell.alignment = Alignment(horizontal="center")
        ws6.cell(row=r, column=4, value=rec.get("effort", "")).font = NORMAL
        ws6.cell(row=r, column=4).alignment = Alignment(horizontal="center")
        ws6.cell(row=r, column=5, value=rec.get("potential_impact", "")).font = NORMAL
        ws6.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
        ws6.cell(row=r, column=6, value=rec.get("related_failure", "")).font = NORMAL
        for c in range(1, 7):
            ws6.cell(row=r, column=c).border = BORDER
        ws6.row_dimensions[r].height = 35

    # Impact summary
    impact_row = rec_start + 3 + len(recommendations) + 1
    ws6.merge_cells(f"A{impact_row}:F{impact_row}")
    impact_text = data.get("impact_summary", "")
    if not impact_text and potential_score:
        impact_text = f"Implementing all High-priority recommendations could improve the GEO score from {round(weighted_score, 1)} to approximately {round(potential_score, 1)}"
    ws6.cell(row=impact_row, column=1, value=impact_text).font = Font(name="Arial", bold=True, size=11, color="2B3A67")
    ws6.cell(row=impact_row, column=1).alignment = Alignment(wrap_text=True)
    ws6.row_dimensions[impact_row].height = 30

    ws6.column_dimensions["A"].width = 5
    ws6.column_dimensions["B"].width = 55
    ws6.column_dimensions["C"].width = 14
    ws6.column_dimensions["D"].width = 16
    ws6.column_dimensions["E"].width = 25
    ws6.column_dimensions["F"].width = 20
    ws6.freeze_panes = "A4"

    wb.save(output_path)
    print(f"Excel saved: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python generate_deep_dive_excel.py <json_file> <output_xlsx>")
        sys.exit(1)
    with open(sys.argv[1], "r", encoding="utf-8") as f:
        data = json.load(f)
    create_deep_dive_excel(data, sys.argv[2])
