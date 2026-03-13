from __future__ import annotations

import sys
from pathlib import Path

vendor_dir = Path(__file__).resolve().parent / ".vendor"
if vendor_dir.exists():
    sys.path.insert(0, str(vendor_dir))

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


OUTPUT_PATH = Path("/Users/rom/Documents/FinSummit/BasisPoint/chatgpt_for_excel_credit_risk_demo.xlsx")


borrowers = [
    {
        "Featured": "YES",
        "Company": "Northstar Care Management",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Home-based and post-acute care platform serving Medicare Advantage plans.",
        "Revenue 2023 ($mm)": 1085,
        "Revenue 2024 ($mm)": 1198,
        "Revenue 2025E ($mm)": 1280,
        "EBITDA 2023 ($mm)": 148,
        "EBITDA 2024 ($mm)": 153,
        "EBITDA 2025E ($mm)": 142,
        "EBITDA Margin 2025E": "11.1%",
        "Gross Debt ($mm)": 620,
        "Cash ($mm)": 58,
        "Net Debt ($mm)": 562,
        "Interest Expense ($mm)": 41,
        "Interest Coverage (x)": 3.5,
        "Leverage (x)": 4.0,
        "Liquidity Ratio (x)": 1.3,
        "Management Note": "Management is integrating a regional acquisition while protecting referral volumes.",
        "Recent Event": "Closed a debt-funded acquisition in Q2; integration costs and wage pressure reduced margins.",
        "Covenant Note": "Senior leverage covenant steps down to 4.5x next quarter; current headroom is present but tighter than peers.",
    },
    {
        "Featured": "",
        "Company": "Harbor Point Health Services",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Provider enablement and care navigation network with recurring contracts.",
        "Revenue 2023 ($mm)": 980,
        "Revenue 2024 ($mm)": 1045,
        "Revenue 2025E ($mm)": 1110,
        "EBITDA 2023 ($mm)": 139,
        "EBITDA 2024 ($mm)": 146,
        "EBITDA 2025E ($mm)": 150,
        "EBITDA Margin 2025E": "13.5%",
        "Gross Debt ($mm)": 430,
        "Cash ($mm)": 76,
        "Net Debt ($mm)": 354,
        "Interest Expense ($mm)": 29,
        "Interest Coverage (x)": 5.2,
        "Leverage (x)": 2.4,
        "Liquidity Ratio (x)": 1.8,
        "Management Note": "Stable commercial wins and disciplined pricing are supporting margins.",
        "Recent Event": "Expanded one national payer relationship without material integration risk.",
        "Covenant Note": "Comfortable cushion versus a 4.75x leverage covenant.",
    },
    {
        "Featured": "",
        "Company": "BridgeWell Clinical Partners",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Specialty clinic management and outsourced staffing support.",
        "Revenue 2023 ($mm)": 890,
        "Revenue 2024 ($mm)": 955,
        "Revenue 2025E ($mm)": 1010,
        "EBITDA 2023 ($mm)": 117,
        "EBITDA 2024 ($mm)": 121,
        "EBITDA 2025E ($mm)": 118,
        "EBITDA Margin 2025E": "11.7%",
        "Gross Debt ($mm)": 515,
        "Cash ($mm)": 44,
        "Net Debt ($mm)": 471,
        "Interest Expense ($mm)": 38,
        "Interest Coverage (x)": 3.1,
        "Leverage (x)": 4.0,
        "Liquidity Ratio (x)": 1.2,
        "Management Note": "Management turnover in revenue-cycle leadership created some billing disruption.",
        "Recent Event": "Recent labor inflation offset pricing gains in two markets.",
        "Covenant Note": "Leverage covenant at 4.5x leaves limited room if EBITDA slips again.",
    },
    {
        "Featured": "",
        "Company": "Summit Patient Solutions",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Patient engagement and care coordination services for regional health systems.",
        "Revenue 2023 ($mm)": 760,
        "Revenue 2024 ($mm)": 820,
        "Revenue 2025E ($mm)": 895,
        "EBITDA 2023 ($mm)": 96,
        "EBITDA 2024 ($mm)": 105,
        "EBITDA 2025E ($mm)": 113,
        "EBITDA Margin 2025E": "12.6%",
        "Gross Debt ($mm)": 300,
        "Cash ($mm)": 62,
        "Net Debt ($mm)": 238,
        "Interest Expense ($mm)": 24,
        "Interest Coverage (x)": 4.7,
        "Leverage (x)": 2.1,
        "Liquidity Ratio (x)": 1.9,
        "Management Note": "Healthy retention and modest acquisition pipeline.",
        "Recent Event": "Rolled out two new digital workflows that improved patient throughput.",
        "Covenant Note": "Well inside all maintenance covenants.",
    },
    {
        "Featured": "",
        "Company": "Blue Mesa Care Platforms",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Managed services partner for outpatient care groups.",
        "Revenue 2023 ($mm)": 1135,
        "Revenue 2024 ($mm)": 1205,
        "Revenue 2025E ($mm)": 1260,
        "EBITDA 2023 ($mm)": 151,
        "EBITDA 2024 ($mm)": 149,
        "EBITDA 2025E ($mm)": 146,
        "EBITDA Margin 2025E": "11.6%",
        "Gross Debt ($mm)": 540,
        "Cash ($mm)": 51,
        "Net Debt ($mm)": 489,
        "Interest Expense ($mm)": 40,
        "Interest Coverage (x)": 3.7,
        "Leverage (x)": 3.3,
        "Liquidity Ratio (x)": 1.4,
        "Management Note": "Management expects synergies to offset some contract repricing pressure.",
        "Recent Event": "A large customer renegotiation compressed margins this year.",
        "Covenant Note": "Still compliant, but leverage cushion has narrowed.",
    },
    {
        "Featured": "",
        "Company": "Redwood Continuum Health",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Behavioral health and transitional care support services.",
        "Revenue 2023 ($mm)": 690,
        "Revenue 2024 ($mm)": 735,
        "Revenue 2025E ($mm)": 810,
        "EBITDA 2023 ($mm)": 92,
        "EBITDA 2024 ($mm)": 100,
        "EBITDA 2025E ($mm)": 110,
        "EBITDA Margin 2025E": "13.6%",
        "Gross Debt ($mm)": 250,
        "Cash ($mm)": 70,
        "Net Debt ($mm)": 180,
        "Interest Expense ($mm)": 19,
        "Interest Coverage (x)": 5.8,
        "Leverage (x)": 1.6,
        "Liquidity Ratio (x)": 2.0,
        "Management Note": "Management has consistently delivered de novo site openings on budget.",
        "Recent Event": "Recent ramp in new sites increased near-term working capital use but supports growth.",
        "Covenant Note": "No near-term covenant pressure.",
    },
    {
        "Featured": "",
        "Company": "Evergreen Post-Acute Services",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Skilled nursing support and discharge coordination services.",
        "Revenue 2023 ($mm)": 1240,
        "Revenue 2024 ($mm)": 1295,
        "Revenue 2025E ($mm)": 1330,
        "EBITDA 2023 ($mm)": 168,
        "EBITDA 2024 ($mm)": 165,
        "EBITDA 2025E ($mm)": 160,
        "EBITDA Margin 2025E": "12.0%",
        "Gross Debt ($mm)": 700,
        "Cash ($mm)": 47,
        "Net Debt ($mm)": 653,
        "Interest Expense ($mm)": 49,
        "Interest Coverage (x)": 3.3,
        "Leverage (x)": 4.1,
        "Liquidity Ratio (x)": 1.1,
        "Management Note": "Occupancy gains are helping volume, but reimbursement mix remains a watch item.",
        "Recent Event": "State reimbursement changes and labor costs weighed on EBITDA.",
        "Covenant Note": "Covenant headroom is thin relative to stronger peers.",
    },
    {
        "Featured": "",
        "Company": "Crestline Community Health",
        "Sector": "Healthcare Services",
        "Region": "US",
        "Business Description": "Community care administration and chronic-condition outreach platform.",
        "Revenue 2023 ($mm)": 845,
        "Revenue 2024 ($mm)": 915,
        "Revenue 2025E ($mm)": 990,
        "EBITDA 2023 ($mm)": 104,
        "EBITDA 2024 ($mm)": 116,
        "EBITDA 2025E ($mm)": 123,
        "EBITDA Margin 2025E": "12.4%",
        "Gross Debt ($mm)": 360,
        "Cash ($mm)": 68,
        "Net Debt ($mm)": 292,
        "Interest Expense ($mm)": 26,
        "Interest Coverage (x)": 4.7,
        "Leverage (x)": 2.4,
        "Liquidity Ratio (x)": 1.7,
        "Management Note": "Pipeline is healthy and payer concentration is gradually improving.",
        "Recent Event": "Won a multi-state contract that begins contributing in the second half.",
        "Covenant Note": "Comfortable but should be monitored during the ramp period.",
    },
]

peer_rows = [
    ["Northstar Care Management", "Featured borrower", 1280, "11.1%", 4.0, 3.5, 1.3, "Scale is solid, but leverage is elevated after acquisition and margin compression."],
    ["Harbor Point Health Services", "Stronger peer", 1110, "13.5%", 2.4, 5.2, 1.8, "Best balance-sheet profile in the set with resilient margins and ample covenant room."],
    ["BridgeWell Clinical Partners", "Similar / weaker peer", 1010, "11.7%", 4.0, 3.1, 1.2, "Closest stressed comp; labor inflation and execution turnover are weighing on coverage."],
    ["Blue Mesa Care Platforms", "Near peer", 1260, "11.6%", 3.3, 3.7, 1.4, "Margin pressure exists, but leverage and liquidity remain somewhat better than Northstar."],
    ["Evergreen Post-Acute Services", "Weaker peer", 1330, "12.0%", 4.1, 3.3, 1.1, "Highest net debt burden and thin liquidity make this the weakest comparator."],
]

prompt_rows = [
    ("Quick reasoning prompt", "What are the 2-3 most important underwriting issues for Northstar, and why do they matter?", "Use this for the visible reasoning moment in the ChatGPT pane before creating the full artifact."),
    ("Populate decision brief", "Using the borrower and peer data in this workbook, populate the existing Credit_Decision_Brief sheet for Northstar Care Management. Keep the current layout and headings. Fill the recommendation, underwriting thesis, top risks, mitigants, diligence questions, peer context, and decision summary sections in concise committee-ready language. Do not add citations, worksheet names, cell references, or hyperlinks.", "This is the main wow moment. ChatGPT fills a polished executive brief directly in Excel without having to invent the layout."),
    ("Fallback lighter version", "Populate the existing Credit_Decision_Brief sheet with a shorter version for Northstar. Fill only recommendation, top risks, mitigants, and decision summary. Keep the current layout and headings. Do not include worksheet references, cell references, or hyperlinks.", "Use this if the full brief becomes too long or inconsistent in rehearsal."),
]


def apply_style(cell, *, fill=None, bold=False, font_color="1F1F1F", italic=False, wrap=True, size=11, align="left"):
    cell.font = Font(name="Aptos", sz=size, bold=bold, italic=italic, color=font_color)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal=align, vertical="top", wrap_text=wrap)
    thin = Side(style="thin", color="D9E2F3")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def merged_block(ws, cell_range: str, value: str, *, fill: str, bold=False, font_color="1F1F1F", size=11, italic=False):
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(":")[0]]
    cell.value = value
    apply_style(cell, fill=fill, bold=bold, font_color=font_color, size=size, italic=italic)


def set_widths(ws, widths: list[float]) -> None:
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def make_readme(ws) -> None:
    ws.title = "README"
    merged_block(ws, "A1:H1", "ChatGPT for Excel Demo Workbook", fill="1F4E78", bold=True, font_color="FFFFFF", size=16)
    merged_block(ws, "A2:H2", "Financial Services Summit | AI-populated credit decision brief | Synthetic demo data", fill="EEF4F9")
    sections = [
        ("A4:H4", "Demo Goal", "A5:H5", "Show how an analyst can move from borrower data to a polished credit decision brief without leaving Excel."),
        ("A7:H7", "5-Minute Talk Track", "A8:H8", "1. Open Borrower_Data and highlight Northstar Care Management, the featured borrower."),
        ("A9:H9", "", "A9:H9", "2. Ask one quick analysis prompt in the ChatGPT pane: 'What are the 2-3 most important underwriting issues for Northstar, and why do they matter?'"),
        ("A10:H10", "", "A10:H10", "3. Move to Peer_Comparison for a quick contrast between the strongest and weakest peers."),
        ("A11:H11", "", "A11:H11", "4. Open Credit_Decision_Brief and run the main prompt from Prompt_Examples so ChatGPT fills the brief directly in Excel."),
        ("A12:H12", "", "A12:H12", "5. End the demo on the populated brief and walk through the recommendation, thesis, risks, mitigants, and decision summary."),
        ("A14:H14", "Suggested Demo Sequence", "A15:H15", "Show one visible reasoning moment in the pane, then let ChatGPT populate a polished executive-ready brief directly in the workbook."),
        ("A17:H17", "Reset Instructions", "A18:H18", "Clear the placeholder text on Credit_Decision_Brief before each rehearsal if needed. Prompt_Examples contains the main and fallback prompts."),
        ("A20:H20", "Presenter Tip", "A21:H21", "The wow comes from the reasoning plus the polished final artifact. Let the template provide the visual quality and let ChatGPT supply the judgment."),
    ]
    for header_range, header_text, body_range, body_text in sections:
        if header_text:
            merged_block(ws, header_range, header_text, fill="1F4E78", bold=True, font_color="FFFFFF")
        merged_block(ws, body_range, body_text, fill="FFFFFF")
    set_widths(ws, [24, 18, 18, 18, 18, 18, 18, 18])


def make_borrower_data(ws) -> None:
    ws.title = "Borrower_Data"
    headers = list(borrowers[0].keys())
    merged_block(ws, "A1:V1", "Borrower Data Pack", fill="1F4E78", bold=True, font_color="FFFFFF", size=16)
    merged_block(ws, "A2:V2", "All companies are fictional and sized for a realistic middle-market / upper-middle-market sponsor-backed credit discussion.", fill="EEF4F9")

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=header)
        apply_style(cell, fill="DCE6F1", bold=True, align="center")

    for row_idx, borrower in enumerate(borrowers, start=5):
        row_fill = "FFF2CC" if borrower["Featured"] == "YES" else "FFFFFF"
        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=borrower[header])
            apply_style(cell, fill=row_fill)

    ws.freeze_panes = "A5"
    ws.auto_filter.ref = "A4:V12"
    set_widths(ws, [10, 28, 20, 10, 36, 16, 16, 16, 15, 15, 15, 14, 14, 12, 14, 16, 15, 12, 14, 30, 34, 34])


def make_peer_comparison(ws) -> None:
    ws.title = "Peer_Comparison"
    headers = ["Company", "Role", "Revenue 2025E ($mm)", "EBITDA Margin 2025E", "Leverage (x)", "Interest Coverage (x)", "Liquidity Ratio (x)", "Key Readout"]
    merged_block(ws, "A1:H1", "Peer Comparison", fill="1F4E78", bold=True, font_color="FFFFFF", size=16)
    merged_block(ws, "A2:H2", "Use this sheet to ask whether Northstar's pressure is company-specific or part of a broader healthcare-services pattern.", fill="EEF4F9")

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=header)
        apply_style(cell, fill="DCE6F1", bold=True, align="center")

    for row_idx, row in enumerate(peer_rows, start=5):
        if row[1] == "Featured borrower":
            fill = "FFF2CC"
        elif "Stronger" in row[1]:
            fill = "E2F0D9"
        elif "Weaker" in row[1]:
            fill = "FCE4D6"
        else:
            fill = "FFFFFF"
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            apply_style(cell, fill=fill)

    merged_block(ws, "A12:H12", "Demo Prompt Angle", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "A13:H13", "Ask ChatGPT to compare Northstar to Harbor Point and Evergreen. That usually produces a balanced answer with a clear strong/weak contrast.", fill="FFFFFF")
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = "A4:H9"
    set_widths(ws, [28, 18, 18, 16, 12, 18, 15, 48])


def make_credit_decision_brief(ws) -> None:
    ws.title = "Credit_Decision_Brief"
    set_widths(ws, [18, 18, 18, 18, 18, 18, 18, 18, 18, 18])

    merged_block(ws, "A1:J1", "Credit Decision Brief", fill="1F4E78", bold=True, font_color="FFFFFF", size=18)
    merged_block(ws, "A2:G3", "Northstar Care Management\nHealthcare Services | Featured borrower for live demo", fill="DCE6F1", bold=True, size=14)
    merged_block(ws, "H2:J3", "Recommendation\nAwaiting AI fill", fill="FFF2CC", bold=True, size=13)

    merged_block(ws, "A5:B5", "Revenue", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "C5:D5", "EBITDA", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "E5:F5", "Leverage", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "G5:H5", "Coverage", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "I5:J5", "Liquidity", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "A6:B6", "$1,280mm 2025E", fill="EEF4F9", bold=True, size=13)
    merged_block(ws, "C6:D6", "$142mm 2025E", fill="EEF4F9", bold=True, size=13)
    merged_block(ws, "E6:F6", "4.0x", fill="EEF4F9", bold=True, size=13)
    merged_block(ws, "G6:H6", "3.5x", fill="EEF4F9", bold=True, size=13)
    merged_block(ws, "I6:J6", "1.3x", fill="EEF4F9", bold=True, size=13)

    merged_block(ws, "A8:F8", "Underwriting Thesis", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "G8:J8", "Peer Context", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "A9:F13", "AI fills this section with a short 3-5 sentence underwriting thesis.", fill="FFFFFF", italic=True)
    merged_block(ws, "G9:J13", "AI compares Northstar to the strongest and weakest peers here.", fill="FFFFFF", italic=True)

    merged_block(ws, "A15:D15", "Top Risks", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "E15:H15", "Mitigants", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "I15:J15", "Risk Level", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "A16:D22", "AI fills 3-4 concise risk bullets with brief explanation.", fill="FCE4D6", italic=True)
    merged_block(ws, "E16:H22", "AI fills 2-4 balancing strengths or mitigating factors.", fill="E2F0D9", italic=True)
    merged_block(ws, "I16:J22", "High / Medium / Low\nwith short rationale", fill="FFF2CC", italic=True, size=12)

    merged_block(ws, "A24:F24", "Key Diligence Questions", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "G24:J24", "Decision Summary", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "A25:F31", "AI fills 3-5 diligence questions for the next underwriting step.", fill="FFFFFF", italic=True)
    merged_block(ws, "G25:J31", "AI gives a bottom-line committee-ready summary here.", fill="FFF2CC", italic=True)

    merged_block(ws, "A33:J33", "Presenter Note", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "A34:J34", "Use Prompt_Examples to have ChatGPT populate this existing sheet. The template provides the look; ChatGPT provides the reasoning.", fill="EEF4F9")


def make_prompts(ws) -> None:
    ws.title = "Prompt_Examples"
    merged_block(ws, "A1:C1", "Prompt Examples", fill="1F4E78", bold=True, font_color="FFFFFF", size=16)
    merged_block(ws, "A2:C2", "Prompts designed for a 5-6 minute underwriting demo where ChatGPT reasons in the pane and then populates a polished executive brief directly in Excel.", fill="EEF4F9")

    headers = ["Task", "Prompt", "Why it lands well in the demo"]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=header)
        apply_style(cell, fill="DCE6F1", bold=True, align="center")

    for row_idx, row in enumerate(prompt_rows, start=5):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            apply_style(cell, fill="FFFFFF")

    merged_block(ws, "A9:C9", "Live Demo Tip", fill="1F4E78", bold=True, font_color="FFFFFF")
    merged_block(ws, "A10:C10", "For the main prompt, keep the ask explicit: populate the existing Credit_Decision_Brief sheet, keep the layout intact, and write in concise committee-ready language with no citations or references.", fill="FFFFFF")
    ws.freeze_panes = "A5"
    set_widths(ws, [20, 70, 34])


def main() -> None:
    wb = Workbook()
    default_sheet = wb.active
    make_readme(default_sheet)
    make_borrower_data(wb.create_sheet())
    make_peer_comparison(wb.create_sheet())
    make_credit_decision_brief(wb.create_sheet())
    make_prompts(wb.create_sheet())
    wb.save(OUTPUT_PATH)
    print(f"Wrote {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
