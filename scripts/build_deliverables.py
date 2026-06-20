import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from pptx import Presentation
from pptx.util import Inches as PInches, Pt as PPt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor as PRGBColor

# --- STYLING CONSTANTS ---
NAVY_HEX = "1B365D"
SLATE_HEX = "5C768D"
LIGHT_GRAY_HEX = "F2F4F7"
WHITE_HEX = "FFFFFF"

NAVY_RGB = RGBColor(27, 54, 93)
SLATE_RGB = RGBColor(92, 118, 141)
GRAY_RGB = RGBColor(128, 128, 128)
LIGHT_GRAY_RGB = RGBColor(242, 244, 247)

P_NAVY_RGB = PRGBColor(27, 54, 93)
P_SLATE_RGB = PRGBColor(92, 118, 141)
P_GRAY_RGB = PRGBColor(100, 100, 100)
P_LIGHT_GRAY_RGB = PRGBColor(240, 240, 240)

# --- EXCEL FORMATTING HELPERS ---
def format_excel_sheet(ws, title, columns_data):
    # Header Style
    header_fill = PatternFill(start_color=NAVY_HEX, end_color=NAVY_HEX, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color=WHITE_HEX)
    header_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    
    # Body Style
    body_font = Font(name="Calibri", size=11)
    body_align = Alignment(horizontal="left", vertical="top", wrap_text=True)
    
    # Borders
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    # Title Row
    ws.merge_cells('A1:D1')
    title_cell = ws['A1']
    title_cell.value = title
    title_cell.font = Font(name="Calibri", size=14, bold=True, color=NAVY_HEX)
    ws.row_dimensions[1].height = 30
    
    # Write Headers
    headers = ["Field Name", "Data Type", "Validation / Range Constraints", "Description"]
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col_idx)
        cell.value = h
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = thin_border
    ws.row_dimensions[3].height = 25
    
    # Write Body
    for row_idx, r_data in enumerate(columns_data, 4):
        for col_idx, val in enumerate(r_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.value = val
            cell.font = body_font
            cell.alignment = body_align
            cell.border = thin_border
            
            # Format PK specifically
            if col_idx == 1 and val.endswith("_id"):
                cell.font = Font(name="Calibri", size=11, bold=True, color=SLATE_HEX)
        ws.row_dimensions[row_idx].height = 24
        
    # Autofit column widths
    for col in ws.columns:
        max_len = 0
        for cell in col:
            if cell.row == 1:
                continue
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 15)

# --- WORD FORMATTING HELPERS ---
def set_cell_background(cell, fill_hex):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def style_heading(doc, text, level, space_before=12, space_after=6):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = True
    
    # Style runs
    for r in p.runs:
        r.font.name = 'Georgia'
        if level == 1:
            r.font.size = Pt(18)
            r.font.color.rgb = NAVY_RGB
        elif level == 2:
            r.font.size = Pt(14)
            r.font.color.rgb = SLATE_RGB
        elif level == 3:
            r.font.size = Pt(12)
            r.font.color.rgb = NAVY_RGB
            r.italic = True
    return p

def add_styled_paragraph(doc, text="", style=None, bold=False, space_after=6):
    p = doc.add_paragraph(text, style=style)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    for r in p.runs:
        r.font.name = 'Calibri'
        r.font.size = Pt(11)
        if bold:
            r.bold = True
    return p

def add_bullet_point(doc, bold_prefix, text, space_after=3):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    r_prefix = p.add_run(bold_prefix)
    r_prefix.bold = True
    r_prefix.font.name = 'Calibri'
    r_prefix.font.size = Pt(11)
    
    r_text = p.add_run(text)
    r_text.font.name = 'Calibri'
    r_text.font.size = Pt(11)
    return p

def add_callout_box(doc, text):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell = table.cell(0, 0)
    set_cell_background(cell, LIGHT_GRAY_HEX)
    
    # Left border only (Word borders require XML editing, so we set background and indentation)
    cell.width = Inches(6.0)
    p = cell.paragraphs[0]
    p.paragraph_format.left_indent = Inches(0.15)
    p.paragraph_format.right_indent = Inches(0.15)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(8)
    
    r = p.add_run(text)
    r.font.name = 'Georgia'
    r.font.size = Pt(10.5)
    r.italic = True
    r.font.color.rgb = NAVY_RGB
    doc.add_paragraph().paragraph_format.space_after = Pt(6) # Spacing after table

def create_styled_table(doc, headers, data, col_widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Table Grid'
    
    # Header row
    hdr_cells = table.rows[0].cells
    for idx, h in enumerate(headers):
        hdr_cells[idx].text = h
        set_cell_background(hdr_cells[idx], NAVY_HEX)
        p = hdr_cells[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.space_before = Pt(4)
        for r in p.runs:
            r.font.name = 'Calibri'
            r.font.size = Pt(10.5)
            r.bold = True
            r.font.color.rgb = RGBColor(255, 255, 255)
            
    # Body rows
    for r_idx, row_data in enumerate(data):
        row = table.add_row()
        cells = row.cells
        fill_color = LIGHT_GRAY_HEX if r_idx % 2 == 1 else WHITE_HEX
        for idx, val in enumerate(row_data):
            cells[idx].text = str(val)
            set_cell_background(cells[idx], fill_color)
            p = cells[idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.space_before = Pt(3)
            for r in p.runs:
                r.font.name = 'Calibri'
                r.font.size = Pt(10)
                
    # Apply column widths if provided
    if col_widths:
        for row in table.rows:
            for idx, w in enumerate(col_widths):
                row.cells[idx].width = Inches(w)
                
    doc.add_paragraph().paragraph_format.space_after = Pt(6) # Spacing after table

# --- GENERATE EXCEL DATA DICTIONARY ---
def generate_excel():
    wb = openpyxl.Workbook()
    
    # Beneficiaries Sheet
    ws1 = wb.active
    ws1.title = "Beneficiaries"
    beneficiaries_cols = [
        ["beneficiary_id", "VARCHAR(10)", "Primary Key, Format: 'BENXXXXX'", "Unique beneficiary identifier."],
        ["age", "INT", "Range: 15 to 25", "Age of the beneficiary."],
        ["gender", "VARCHAR(10)", "Values: 'Female', 'Male'", "Gender of the beneficiary."],
        ["state", "VARCHAR(50)", "Values: AP, Telangana, Maharashtra, Karnataka, Odisha, Tamil Nadu", "State where beneficiary is enrolled."],
        ["program", "VARCHAR(50)", "Values: Women Empowerment, Financial Literacy, Soft Skills Training, Career Guidance, Digital Literacy", "Enrolled program name."],
        ["enrollment_date", "DATE", "Format: YYYY-MM-DD (2024 to 2025)", "Date of program enrollment."],
        ["attendance_percent", "NUMERIC(5,2)", "Range: 55.0 to 99.0", "Percentage of classes attended by beneficiary."],
        ["pre_score", "INT", "Range: 30 to 74", "Assessment score out of 100 before training."],
        ["post_score", "INT", "Range: 39 to 100", "Assessment score out of 100 after training."],
        ["completion_status", "VARCHAR(15)", "Values: 'Completed', 'Incomplete' (Attendance >= 70% gets 'Completed')", "Status indicating program completion."]
    ]
    format_excel_sheet(ws1, "NayePankh Foundation - Beneficiary Data Dictionary", beneficiaries_cols)
    
    # Donations Sheet
    ws2 = wb.create_sheet(title="Donations")
    donations_cols = [
        ["donation_id", "VARCHAR(10)", "Primary Key, Format: 'DONXXXX'", "Unique donation identifier."],
        ["date", "DATE", "Format: YYYY-MM-DD (1st of month in 2025)", "Transaction date. Bucketed to monthly intervals."],
        ["donor_type", "VARCHAR(15)", "Values: 'Corporate', 'Individual'", "Classification of donor."],
        ["amount", "NUMERIC(12,2)", "Range: 1,236.00 to 199,232.00. Individual max: 24,991. Corporate min: 26,986.", "Donation amount in INR (₹)."]
    ]
    format_excel_sheet(ws2, "NayePankh Foundation - Donation Data Dictionary", donations_cols)
    
    # Volunteers Sheet
    ws3 = wb.create_sheet(title="Volunteers")
    volunteers_cols = [
        ["volunteer_id", "VARCHAR(10)", "Primary Key, Format: 'VOLXXXX'", "Unique volunteer identifier."],
        ["hours_contributed", "INT", "Range: 10 to 247", "Cumulative hours volunteered in 2024-2025."],
        ["events_attended", "INT", "Range: 1 to 19", "Number of calendar events attended by the volunteer."]
    ]
    format_excel_sheet(ws3, "NayePankh Foundation - Volunteer Data Dictionary", volunteers_cols)
    
    # Save Workbook
    wb.save("Data_Dictionary.xlsx")
    print("Generated Data_Dictionary.xlsx successfully.")

# --- GENERATE EXECUTIVE SUMMARY (WORD) ---
def generate_executive_summary():
    doc = Document()
    
    # Set standard margins (1 inch)
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
        
    # Title Block
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_p.paragraph_format.space_before = Pt(0)
    title_p.paragraph_format.space_after = Pt(2)
    run_title = title_p.add_run("NayePankh Foundation Impact Analytics")
    run_title.font.name = 'Georgia'
    run_title.font.size = Pt(24)
    run_title.bold = True
    run_title.font.color.rgb = NAVY_RGB
    
    subtitle_p = doc.add_paragraph()
    subtitle_p.paragraph_format.space_after = Pt(18)
    run_sub = subtitle_p.add_run("Consulting Engagement — Executive Summary")
    run_sub.font.name = 'Georgia'
    run_sub.font.size = Pt(12)
    run_sub.font.color.rgb = SLATE_RGB
    run_sub.italic = True
    
    # Add horizontal rule
    p_hr = doc.add_paragraph()
    p_hr.paragraph_format.space_after = Pt(12)
    p_hr_border = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="1" w:color="{NAVY_HEX}"/></w:pBdr>')
    p_hr._p.get_or_add_pPr().append(p_hr_border)
    
    # Section: Executive Overview
    style_heading(doc, "Executive Overview", level=1, space_before=6)
    add_styled_paragraph(doc, "NayePankh Foundation, a leading non-governmental organization focused on social upliftment, operates comprehensive programs in education, literacy, career guidance, and women empowerment. This assessment analyzes a operational database comprising 1,200 beneficiaries, 300 donation records, and 150 volunteers. The analysis measures learning outcomes, maps geographical reach, analyzes donor funding seasonality, and evaluates volunteer contribution distributions. The final solution delivers a high-impact, professional Tableau suite to support strategic decisions.")
    
    # Key Program KPIs Table
    style_heading(doc, "Core Performance Metrics", level=2)
    kpi_headers = ["Key Performance Indicator (KPI)", "Metric Value", "Business Significance"]
    kpi_data = [
        ["Total Beneficiaries Supported", "1,200", "Reflects the geographical reach across 6 key Indian states."],
        ["Program Completion Rate", "67.42%", "809 beneficiaries completed programs (cut-off set at >=70% attendance)."],
        ["Average Skill Improvement", "+18.79 pts", "Assessment scores rose from 53.98 (pre) to 72.77 (post), showing 34.8% net learning gains."],
        ["Total Funding Raised", "₹10,018,327", "Corporate sponsors contribute 68.65% (₹6.88M) across 59 key transactions."],
        ["Total Volunteer Hours", "18,795 hrs", "Supported by 150 volunteers averaging 125.3 hours and 10 events each."]
    ]
    create_styled_table(doc, kpi_headers, kpi_data, col_widths=[2.2, 1.3, 3.0])
    
    # Section: Key Insights
    style_heading(doc, "Key Findings & Critical Inconsistencies", level=1)
    add_bullet_point(doc, "Registration Anomalies: ", "A logical inconsistency was identified in beneficiaries: 103 male beneficiaries are currently registered in the 'Women Empowerment' program. This represents data validation leakage.")
    add_bullet_point(doc, "High Impact in Financial Literacy: ", "Financial Literacy students showed the highest learning progress (+19.28 points), improving from the lowest starting baseline (pre-score 46.38) to 65.67. This program offers the highest educational return on investment.")
    add_bullet_point(doc, "Funding Vulnerability: ", "While individual donors represent 80.3% of transactions, corporate sponsors provide 68.6% of capital. This concentration creates high institutional dependency on a small number of relationships.")
    add_bullet_point(doc, "Key-Person Risk: ", "The top 10% of volunteers (15 individuals) contribute 18.5% (3,467 hours) of total support, making operations vulnerable to core volunteer attrition.")
    
    # Callout Recommendation
    add_callout_box(doc, "Strategic Action Plan: To optimize impact, the foundation must establish early-warning attendance alerts at 75%, initiate a mid-tier sponsor campaign (₹25k-₹50k) to target small local businesses, double capacity in the highly-responsive Odisha region, and implement validated database entry schemas to enforce program boundaries.")
    
    # Save Document
    doc.save("Executive_Summary.docx")
    print("Generated Executive_Summary.docx successfully.")

# --- GENERATE FINAL REPORT (WORD) ---
def generate_final_report():
    doc = Document()
    
    # Set standard margins (1 inch)
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
        
    # Title Block
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_before = Pt(12)
    title_p.paragraph_format.space_after = Pt(2)
    run_title = title_p.add_run("NayePankh Foundation Impact Analytics")
    run_title.font.name = 'Georgia'
    run_title.font.size = Pt(26)
    run_title.bold = True
    run_title.font.color.rgb = NAVY_RGB
    
    subtitle_p = doc.add_paragraph()
    subtitle_p.paragraph_format.space_after = Pt(24)
    run_sub = subtitle_p.add_run("Comprehensive Analytics Engagement Report — 2024-2025")
    run_sub.font.name = 'Georgia'
    run_sub.font.size = Pt(13)
    run_sub.font.color.rgb = SLATE_RGB
    run_sub.italic = True
    
    # Add horizontal rule
    p_hr = doc.add_paragraph()
    p_hr.paragraph_format.space_after = Pt(18)
    p_hr_border = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="{NAVY_HEX}"/></w:pBdr>')
    p_hr._p.get_or_add_pPr().append(p_hr_border)
    
    # 1. Introduction
    style_heading(doc, "1. Introduction", level=1)
    add_styled_paragraph(doc, "NayePankh Foundation is a non-governmental organization dedicated to empowering marginalized communities across India through education, skill development, digital literacy, and women's rights initiatives. To optimize resource allocation and evaluate the success of its programs, the foundation commissioned a detailed analytics audit of its operations. This report evaluates the operational metrics, learning outcomes, funding structures, and volunteer performance to transition NayePankh into a data-driven social institution.")
    
    # 2. Objectives
    style_heading(doc, "2. Project Objectives", level=1)
    add_styled_paragraph(doc, "The primary objectives of this analytical consultation include:")
    add_bullet_point(doc, "Assess Beneficiary Progress: ", "Track attendance and quantify knowledge acquisition by analyzing the shift from pre-assessment to post-assessment test scores.")
    add_bullet_point(doc, "Evaluate Program Efficacy: ", "Compare performance, enrollment sizes, and completion rates across all 5 foundation training tracks.")
    add_bullet_point(doc, "Analyze Funding Dynamics: ", "Evaluate donation patterns, corporate vs. individual donor segments, and monthly seasonality to secure funding stability.")
    add_bullet_point(doc, "Measure Volunteer Leverage: ", "Evaluate the distribution of volunteer hours and event attendance to reduce organizational risk.")
    add_bullet_point(doc, "Design Interactive Tools: ", "Provide exact specifications for a multi-layered Tableau Dashboard solution to support leadership decision-making.")
    
    # 3. Dataset Overview and Methodology
    style_heading(doc, "3. Dataset Overview and Methodology", level=1)
    add_styled_paragraph(doc, "The audit evaluated three main flat datasets containing records from the 2024-2025 operational cycles. The tables consist of:")
    add_bullet_point(doc, "Beneficiary Ledger (1,200 rows): ", "Records student IDs, age (15-25), gender, state of participation, program enrolled, enrollment dates, attendance percentages, pre-scores, post-scores, and completion status.")
    add_bullet_point(doc, "Donation Journal (300 rows): ", "Logs transaction IDs, monthly dates in 2025, donor types (Corporate/Individual), and donation amounts in INR.")
    add_bullet_point(doc, "Volunteer Registry (150 rows): ", "Tracks hours contributed and events attended per volunteer.")
    
    add_styled_paragraph(doc, "Methodological Steps: (1) Performed data validation to check unique constraints, ranges, and logical alignment; (2) Aggregated program-level indicators and metrics; (3) Designed dashboard mockups and calculated fields; (4) Synthesized business findings; and (5) Structured operational recommendations.")
    
    # 4. Data Quality & Validation Audit
    style_heading(doc, "4. Data Quality & Data Validation Audit", level=1)
    add_styled_paragraph(doc, "A comprehensive pre-processing validation check was conducted on the source data. The files show high levels of completeness (0.0% null values) and correct unique primary keys. However, three key findings require technical changes:")
    add_bullet_point(doc, "Gender-Program Inconsistency: ", "There are 103 male beneficiaries registered in the 'Women Empowerment' program. This indicates a data entry oversight.")
    add_bullet_point(doc, "Deterministic Completion Threshold: ", "Program completion is strictly dependent on attendance: every beneficiary with >=70% attendance is marked 'Completed' (809 students), while those below 70% are 'Incomplete' (391 students). This indicates that completion is administrative rather than academic.")
    add_bullet_point(doc, "Volunteer Hour Anomalies: ", "28 volunteers have extremely high hours-to-events ratios (e.g. 207 hours for 1 event). This indicates that remote hours are logged continuously, but event participation is underreported.")
    
    # 5. Program Efficacy and Learning Gains
    style_heading(doc, "5. Program Efficacy and Learning Gains", level=1)
    add_styled_paragraph(doc, "All five programs run by NayePankh showed strong educational performance. Across 1,200 beneficiaries, the overall average pre-score was 53.98, shifting to a post-score of 72.77 (+18.79 points), which represents a 34.8% net increase in competence.")
    
    # Table of Program Performance
    prog_headers = ["Program Name", "Enrollment", "Avg Attendance", "Avg Pre-Score", "Avg Post-Score", "Net Gain", "Completion Rate"]
    prog_data = [
        ["Women Empowerment", "205", "76.06%", "55.52", "73.51", "+18.00", "62.93%"],
        ["Financial Literacy", "247", "77.46%", "46.38", "65.67", "+19.28", "67.61%"],
        ["Soft Skills Training", "246", "76.36%", "60.04", "78.68", "+18.64", "65.85%"],
        ["Career Guidance", "262", "76.90%", "56.08", "74.79", "+18.71", "67.94%"],
        ["Digital Literacy", "240", "77.69%", "52.00", "71.19", "+19.19", "72.08%"]
    ]
    create_styled_table(doc, prog_headers, prog_data, col_widths=[1.8, 0.9, 1.1, 1.0, 1.0, 0.8, 1.2])
    
    # Callout for Financial Literacy
    add_callout_box(doc, "Key Efficacy Insight: Financial Literacy achieved the highest learning gains (+19.28 points) despite working with the lowest entry baseline (pre-score 46.38). This makes it the most effective program on a per-point basis.")
    
    # 6. Fundraising and Donor Analytics
    style_heading(doc, "6. Fundraising and Donor Analytics", level=1)
    add_styled_paragraph(doc, "Total funding raised during the period was ₹10,018,327 from 300 donations. The analysis reveals a significant reliance on corporate funding. Corporate contributions account for 68.65% (₹6.88M) of the total, despite making up only 19.67% (59 transactions) of the donor volume. Conversely, individual donors provide 80.33% of the transactions but only 31.35% (₹3.14M) of total funds.")
    
    add_styled_paragraph(doc, "Fundraising also shows significant seasonal trends: donations peak in November (₹1.26M, driven by corporate giving) and June/July (~₹1.14M each), while dropping to their lowest in March (₹401k) and December (₹516k). In addition, there is a lack of mid-tier donations between ₹25,000 and ₹27,000, presenting an opportunity to target small local businesses.")
    
    # 7. Strategic Recommendations
    style_heading(doc, "7. Strategic Recommendations", level=1)
    add_styled_paragraph(doc, "To maximize social impact and secure long-term sustainability, we recommend that NayePankh Foundation execute the following action plans:")
    add_bullet_point(doc, "Operational Retention System: ", "Deploy a trigger system that alerts program coordinators when a beneficiary's attendance falls below 75% in the first few weeks, allowing mentors to step in and prevent them from falling below the 70% completion threshold.")
    add_bullet_point(doc, "Geographic Rebalancing: ", "Double beneficiary enrollment in Odisha (currently only 9.17% of total), as the region shows high attendance (77.82%) and completion rates (69.09%).")
    add_bullet_point(doc, "Stewardship for Super-Volunteers: ", "Implement formal recognition programs for the top 10% of volunteers who contribute 18.5% of total hours to protect against key-person risk.")
    add_bullet_point(doc, "Mid-Tier Sponsor Campaign: ", "Create a program targeting the ₹25k - ₹50k donation range to convert transactional individual donors into monthly recurring givers, helping stabilize cash flow during slow months like March and December.")
    
    # Save Document
    doc.save("Final_Report.docx")
    print("Generated Final_Report.docx successfully.")

# --- GENERATE PRESENTATION (POWERPOINT) ---
def generate_presentation():
    prs = Presentation()
    
    # Delete default slides
    while len(prs.slides) > 0:
        rId = prs.slides._sldIdLst[0].rId
        prs.part.drop_rel(rId)
        del prs.slides._sldIdLst[0]
        
    blank_layout = prs.slide_layouts[6]
    
    # Helper to add standard text box
    def add_textbox(slide, left, top, width, height, text, font_name="Calibri", font_size=14, bold=False, color=P_NAVY_RGB, align=PP_ALIGN.LEFT):
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.name = font_name
        run.font.size = PPt(font_size)
        run.font.bold = bold
        run.font.color.rgb = color
        return txBox

    # Helper to style slide background
    def add_background_box(slide, left, top, width, height, fill_color):
        shape = slide.shapes.add_shape(
            1, # Rectangle
            left, top, width, height
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
        shape.line.fill.background() # No border
        return shape

    # SLIDE 1: Title Slide (Navy Background)
    slide1 = prs.slides.add_slide(blank_layout)
    add_background_box(slide1, 0, 0, PInches(10), PInches(7.5), P_NAVY_RGB)
    
    # Subtitle Accent Bar
    accent = slide1.shapes.add_shape(1, PInches(1.0), PInches(2.2), PInches(8.0), PInches(0.08))
    accent.fill.solid()
    accent.fill.fore_color.rgb = P_SLATE_RGB
    accent.line.fill.background()

    add_textbox(slide1, PInches(1.0), PInches(2.5), PInches(8.0), PInches(2.0), 
                "NayePankh Foundation\nImpact Analytics", 
                font_name="Georgia", font_size=40, bold=True, color=PRGBColor(255, 255, 255))
                
    add_textbox(slide1, PInches(1.0), PInches(5.0), PInches(8.0), PInches(1.0), 
                "A Data-Driven Evaluation of Program Efficacy, Funding, and Volunteers\nPrepared by Senior Analytics Consultant", 
                font_name="Calibri", font_size=16, color=P_LIGHT_GRAY_RGB)

    # Helper for slide titles (Light slides)
    def add_slide_header(slide, title, category):
        # Category Tracker
        add_textbox(slide, PInches(0.6), PInches(0.4), PInches(8.8), PInches(0.3), 
                    category.upper(), font_name="Calibri", font_size=10, bold=True, color=P_SLATE_RGB)
        # Title
        add_textbox(slide, PInches(0.6), PInches(0.7), PInches(8.8), PInches(0.6), 
                    title, font_name="Georgia", font_size=24, bold=True, color=P_NAVY_RGB)
        # Underline
        rule = slide.shapes.add_shape(1, PInches(0.6), PInches(1.35), PInches(8.8), PInches(0.02))
        rule.fill.solid()
        rule.fill.fore_color.rgb = P_NAVY_RGB
        rule.line.fill.background()

    # SLIDE 2: Context & Objectives
    slide2 = prs.slides.add_slide(blank_layout)
    add_slide_header(slide2, "Strategic Context & Objectives", "Background")
    
    # Left Box (Context)
    add_background_box(slide2, PInches(0.6), PInches(1.8), PInches(4.1), PInches(4.8), P_LIGHT_GRAY_RGB)
    add_textbox(slide2, PInches(0.9), PInches(2.1), PInches(3.5), PInches(0.4), "THE CONTEXT", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB)
    add_textbox(slide2, PInches(0.9), PInches(2.6), PInches(3.5), PInches(3.8), 
                "NayePankh Foundation is a registered NGO focused on education, skill development, digital literacy, career guidance, financial literacy, and women empowerment.\n\nTo scale operations and prove social impact to corporate sponsors, the foundation requested a comprehensive audit of its performance data.",
                font_name="Calibri", font_size=14, color=P_NAVY_RGB)
                
    # Right Box (Objectives)
    add_background_box(slide2, PInches(5.1), PInches(1.8), PInches(4.3), PInches(4.8), P_NAVY_RGB)
    add_textbox(slide2, PInches(5.4), PInches(2.1), PInches(3.7), PInches(0.4), "KEY OBJECTIVES", font_name="Calibri", font_size=13, bold=True, color=P_LIGHT_GRAY_RGB)
    
    obj_text = (
        "• Evaluate Beneficiary Performance: Analyze attendance and pre/post score improvements.\n\n"
        "• Assess Program Efficacy: Compare completion rates and learning gains across the 5 programs.\n\n"
        "• Identify Operational Bottlenecks: Detect database anomalies and retention drops.\n\n"
        "• Analyze Funding Seasonality: Guide donor outreach and financial sustainability."
    )
    add_textbox(slide2, PInches(5.4), PInches(2.6), PInches(3.7), PInches(3.8), obj_text, font_name="Calibri", font_size=13, color=P_LIGHT_GRAY_RGB)

    # SLIDE 3: Data Quality & Volume Audit
    slide3 = prs.slides.add_slide(blank_layout)
    add_slide_header(slide3, "Operational Data Quality Audit", "Data Integrity")
    
    # KPI Grid for volume
    add_background_box(slide3, PInches(0.6), PInches(1.8), PInches(2.7), PInches(1.8), P_LIGHT_GRAY_RGB)
    add_textbox(slide3, PInches(0.6), PInches(2.0), PInches(2.7), PInches(0.5), "1,200", font_name="Georgia", font_size=32, bold=True, color=P_NAVY_RGB, align=PP_ALIGN.CENTER)
    add_textbox(slide3, PInches(0.6), PInches(2.6), PInches(2.7), PInches(0.4), "Beneficiary Records", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB, align=PP_ALIGN.CENTER)
    
    add_background_box(slide3, PInches(3.65), PInches(1.8), PInches(2.7), PInches(1.8), P_LIGHT_GRAY_RGB)
    add_textbox(slide3, PInches(3.65), PInches(2.0), PInches(2.7), PInches(0.5), "300", font_name="Georgia", font_size=32, bold=True, color=P_NAVY_RGB, align=PP_ALIGN.CENTER)
    add_textbox(slide3, PInches(3.65), PInches(2.6), PInches(2.7), PInches(0.4), "Donation Records", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB, align=PP_ALIGN.CENTER)
    
    add_background_box(slide3, PInches(6.7), PInches(1.8), PInches(2.7), PInches(1.8), P_LIGHT_GRAY_RGB)
    add_textbox(slide3, PInches(6.7), PInches(2.0), PInches(2.7), PInches(0.5), "150", font_name="Georgia", font_size=32, bold=True, color=P_NAVY_RGB, align=PP_ALIGN.CENTER)
    add_textbox(slide3, PInches(6.7), PInches(2.6), PInches(2.7), PInches(0.4), "Volunteer Records", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB, align=PP_ALIGN.CENTER)
    
    # Audit Findings Box
    add_background_box(slide3, PInches(0.6), PInches(4.0), PInches(8.8), PInches(2.6), P_NAVY_RGB)
    add_textbox(slide3, PInches(0.9), PInches(4.2), PInches(8.2), PInches(0.3), "CRITICAL DATA QUALITY FINDINGS", font_name="Calibri", font_size=13, bold=True, color=P_LIGHT_GRAY_RGB)
    
    findings = (
        "1. Program Registration Anomalies: Found 103 male beneficiaries enrolled in the 'Women Empowerment' program.\n"
        "2. Deterministic Completion Rule: Analysis confirms completion status is strictly determined by attendance (cutoff set at >=70%), rather than academic assessment.\n"
        "3. Volunteer Hour Logging: Found 28 records with extremely high hours-to-events ratios (e.g. VOL0059 logged 207 hours for 1 event). This indicates remote work is logged, but event participation is underreported."
    )
    add_textbox(slide3, PInches(0.9), PInches(4.6), PInches(8.2), PInches(1.8), findings, font_name="Calibri", font_size=13, color=P_LIGHT_GRAY_RGB)

    # SLIDE 4: Program Efficacy (Pre vs Post)
    slide4 = prs.slides.add_slide(blank_layout)
    add_slide_header(slide4, "Program Performance & Learning Outcomes", "Program Impact")
    
    # Stats callout left
    add_background_box(slide4, PInches(0.6), PInches(1.8), PInches(3.5), PInches(4.8), P_NAVY_RGB)
    add_textbox(slide4, PInches(0.9), PInches(2.1), PInches(2.9), PInches(0.4), "OVERALL LEARNING GAIN", font_name="Calibri", font_size=13, bold=True, color=P_LIGHT_GRAY_RGB)
    add_textbox(slide4, PInches(0.9), PInches(2.6), PInches(2.9), PInches(0.6), "+18.79 pts", font_name="Georgia", font_size=36, bold=True, color=P_LIGHT_GRAY_RGB)
    add_textbox(slide4, PInches(0.9), PInches(3.3), PInches(2.9), PInches(3.0), 
                "Overall pre-assessment average score shifted from 53.98 to a post-assessment average of 72.77 points.\n\nThis represents a +34.8% net increase in competence across all 1,200 beneficiaries.",
                font_name="Calibri", font_size=14, color=P_LIGHT_GRAY_RGB)

    # Program Table Right
    add_textbox(slide4, PInches(4.5), PInches(1.8), PInches(4.9), PInches(0.3), "PROGRAM PERFORMANCE RANKING", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB)
    
    # We construct a textual list/table of program-level details
    prog_rows = (
        "• Financial Literacy (247 Enrolled) — Net Gain: +19.28 points\n"
        "  Avg Pre: 46.38 | Avg Post: 65.67 | Completion: 67.61%\n\n"
        "• Digital Literacy (240 Enrolled) — Net Gain: +19.19 points\n"
        "  Avg Pre: 52.00 | Avg Post: 71.19 | Completion: 72.08%\n\n"
        "• Career Guidance (262 Enrolled) — Net Gain: +18.71 points\n"
        "  Avg Pre: 56.08 | Avg Post: 74.79 | Completion: 67.94%\n\n"
        "• Soft Skills (246 Enrolled) — Net Gain: +18.64 points\n"
        "  Avg Pre: 60.04 | Avg Post: 78.68 | Completion: 65.85%\n\n"
        "• Women Empowerment (205 Enrolled) — Net Gain: +18.00 points\n"
        "  Avg Pre: 55.52 | Avg Post: 73.51 | Completion: 62.93%"
    )
    add_textbox(slide4, PInches(4.5), PInches(2.2), PInches(4.9), PInches(4.4), prog_rows, font_name="Calibri", font_size=12, color=P_NAVY_RGB)

    # SLIDE 5: Geography and Gender
    slide5 = prs.slides.add_slide(blank_layout)
    add_slide_header(slide5, "Geographic Reach & Gender Distributions", "Reach & Demographics")
    
    # Map findings (left)
    add_background_box(slide5, PInches(0.6), PInches(1.8), PInches(4.1), PInches(4.8), P_LIGHT_GRAY_RGB)
    add_textbox(slide5, PInches(0.9), PInches(2.1), PInches(3.5), PInches(0.4), "GEOGRAPHIC DISTRIBUTION", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB)
    
    geo_text = (
        "• Andhra Pradesh (334) and Telangana (237) combine to account for 47.6% of all beneficiaries.\n\n"
        "• Odisha represents the smallest enrollment (110, 9.2% of total) but boasts the highest attendance (77.82%) and second-highest completion rate (69.09%).\n\n"
        "• Rebalancing capacity from the high-density states to Odisha represents a high-impact operational opportunity."
    )
    add_textbox(slide5, PInches(0.9), PInches(2.6), PInches(3.5), PInches(3.8), geo_text, font_name="Calibri", font_size=13, color=P_NAVY_RGB)

    # Gender findings (right)
    add_background_box(slide5, PInches(5.1), PInches(1.8), PInches(4.3), PInches(4.8), P_LIGHT_GRAY_RGB)
    add_textbox(slide5, PInches(5.4), PInches(2.1), PInches(3.7), PInches(0.4), "GENDER AND RETENTION INSIGHTS", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB)
    
    gender_text = (
        "• Balanced Enrollment: Cohort is evenly split (609 Female vs. 591 Male).\n\n"
        "• Completion Rate Disparity: Female completion rate (69.95%) exceeds male completion rate (64.81%) by 5.14%.\n\n"
        "• Learning Gain Edge: Female beneficiaries also show higher average pre-to-post test score improvement (+19.11 points) than males (+18.46 points).\n\n"
        "• Action: Tailor recruiting and program retention to gender-specific dynamics."
    )
    add_textbox(slide5, PInches(5.4), PInches(2.6), PInches(3.7), PInches(3.8), gender_text, font_name="Calibri", font_size=13, color=P_NAVY_RGB)

    # SLIDE 6: Funding and Donations
    slide6 = prs.slides.add_slide(blank_layout)
    add_slide_header(slide6, "Funding Structures & Seasonality", "Financial Sustainability")
    
    # Financial KPIs Top
    add_background_box(slide6, PInches(0.6), PInches(1.8), PInches(4.1), PInches(2.2), P_NAVY_RGB)
    add_textbox(slide6, PInches(0.9), PInches(2.1), PInches(3.5), PInches(0.3), "TOTAL FUNDING RAISED", font_name="Calibri", font_size=12, bold=True, color=P_LIGHT_GRAY_RGB)
    add_textbox(slide6, PInches(0.9), PInches(2.5), PInches(3.5), PInches(0.5), "₹10,018,327", font_name="Georgia", font_size=32, bold=True, color=P_LIGHT_GRAY_RGB)
    add_textbox(slide6, PInches(0.9), PInches(3.1), PInches(3.5), PInches(0.8), "Corporate sponsors contribute 68.7% (₹6.88M) of funding across 59 transactions.", font_name="Calibri", font_size=11, color=P_LIGHT_GRAY_RGB)
    
    add_background_box(slide6, PInches(5.1), PInches(1.8), PInches(4.3), PInches(2.2), P_LIGHT_GRAY_RGB)
    add_textbox(slide6, PInches(5.4), PInches(2.1), PInches(3.7), PInches(0.3), "INDIVIDUAL GIVING PROFILE", font_name="Calibri", font_size=12, bold=True, color=P_SLATE_RGB)
    add_textbox(slide6, PInches(5.4), PInches(2.5), PInches(3.7), PInches(0.5), "₹3,140,698", font_name="Georgia", font_size=32, bold=True, color=P_NAVY_RGB)
    add_textbox(slide6, PInches(5.4), PInches(3.1), PInches(3.7), PInches(0.8), "Individual donors represent 80.3% of transactions (241) but only 31.3% of capital.", font_name="Calibri", font_size=11, color=P_NAVY_RGB)
    
    # Seasonality and Gaps
    add_background_box(slide6, PInches(0.6), PInches(4.3), PInches(8.8), PInches(2.3), P_LIGHT_GRAY_RGB)
    add_textbox(slide6, PInches(0.9), PInches(4.5), PInches(8.2), PInches(0.3), "FUNDING SEASONALITY & MID-TIER SPONSOR GAP", font_name="Calibri", font_size=13, bold=True, color=P_NAVY_RGB)
    
    funding_insights = (
        "• Seasonality: Funding peaks in November (₹1.26M, driven by corporate giving) and June/July (~₹1.14M each), while dropping to their lowest in March (₹401k) and December (₹516k).\n\n"
        "• Mid-Tier Donor Gap: Individual donations max out at ₹24,991, while corporate donations start at ₹26,986. There is a complete lack of mid-tier donations in the ₹25k-₹50k range, presenting a clear target for small local businesses (SMEs)."
    )
    add_textbox(slide6, PInches(0.9), PInches(4.9), PInches(8.2), PInches(1.5), funding_insights, font_name="Calibri", font_size=12, color=P_NAVY_RGB)

    # SLIDE 7: Volunteer Leverage
    slide7 = prs.slides.add_slide(blank_layout)
    add_slide_header(slide7, "Volunteer Contribution & Key Person Risk", "Volunteer Operations")
    
    # Volunteer KPIs Left
    add_background_box(slide7, PInches(0.6), PInches(1.8), PInches(3.5), PInches(4.8), P_NAVY_RGB)
    add_textbox(slide7, PInches(0.9), PInches(2.1), PInches(2.9), PInches(0.4), "VOLUNTEER FORCE VALUE", font_name="Calibri", font_size=13, bold=True, color=P_LIGHT_GRAY_RGB)
    add_textbox(slide7, PInches(0.9), PInches(2.6), PInches(2.9), PInches(0.6), "18,795 hrs", font_name="Georgia", font_size=36, bold=True, color=P_LIGHT_GRAY_RGB)
    add_textbox(slide7, PInches(0.9), PInches(3.3), PInches(2.9), PInches(3.0), 
                "Supported by 150 volunteers averaging 125.3 hours and 10.05 events each.\n\nCalculated value: equivalent to ~9 full-time employees, providing critical operational leverage.",
                font_name="Calibri", font_size=14, color=P_LIGHT_GRAY_RGB)
                
    # Volunteer Risk Right
    add_textbox(slide7, PInches(4.5), PInches(1.8), PInches(4.9), PInches(0.3), "VOLUNTEER AUDIT INSIGHTS", font_name="Calibri", font_size=13, bold=True, color=P_SLATE_RGB)
    
    vol_text = (
        "• Key-Person Risk: The top 10% of volunteers (15 individuals) contribute 18.5% of total hours (3,467 hours), making operations vulnerable to core volunteer attrition.\n\n"
        "• Hour Logging Inconsistency: 28 volunteers have extremely high hours-to-events ratios (e.g. VOL0059 logged 207 hours for 1 event). This indicates remote work is logged, but event participation is underreported.\n\n"
        "• Action Required: Transition to task-based logs and implement a volunteer stewardship program."
    )
    add_textbox(slide7, PInches(4.5), PInches(2.2), PInches(4.9), PInches(4.4), vol_text, font_name="Calibri", font_size=13, color=P_NAVY_RGB)

    # SLIDE 8: Strategic Recommendations (Roadmap)
    slide8 = prs.slides.add_slide(blank_layout)
    add_slide_header(slide8, "Strategic Roadmap & Recommendations", "Action Plan")
    
    # 4 Quadrants for Recommendations
    # Quad 1: Operational
    add_background_box(slide8, PInches(0.6), PInches(1.8), PInches(4.2), PInches(2.2), P_LIGHT_GRAY_RGB)
    add_textbox(slide8, PInches(0.8), PInches(2.0), PInches(3.8), PInches(0.3), "OPERATIONAL ACTIONS", font_name="Calibri", font_size=12, bold=True, color=P_NAVY_RGB)
    add_textbox(slide8, PInches(0.8), PInches(2.3), PInches(3.8), PInches(1.6), 
                "• Implement student retention alerts at <75% attendance.\n• Standardize volunteer logging by activity type.",
                font_name="Calibri", font_size=11, color=P_NAVY_RGB)
                
    # Quad 2: Program Expansion
    add_background_box(slide8, PInches(5.2), PInches(1.8), PInches(4.2), PInches(2.2), P_LIGHT_GRAY_RGB)
    add_textbox(slide8, PInches(5.4), PInches(2.0), PInches(3.8), PInches(0.3), "PROGRAM EXPANSION", font_name="Calibri", font_size=12, bold=True, color=P_NAVY_RGB)
    add_textbox(slide8, PInches(5.4), PInches(2.3), PInches(3.8), PInches(1.6), 
                "• Double capacity in highly responsive Odisha (9.2% reach).\n• Scale Financial Literacy, our highest-gain track (+19.3 pts).",
                font_name="Calibri", font_size=11, color=P_NAVY_RGB)
                
    # Quad 3: Volunteer Stewardship
    add_background_box(slide8, PInches(0.6), PInches(4.4), PInches(4.2), PInches(2.2), P_LIGHT_GRAY_RGB)
    add_textbox(slide8, PInches(0.8), PInches(4.6), PInches(3.8), PInches(0.3), "VOLUNTEER STEWARDSHIP", font_name="Calibri", font_size=12, bold=True, color=P_NAVY_RGB)
    add_textbox(slide8, PInches(0.8), PInches(4.9), PInches(3.8), PInches(1.6), 
                "• Recognize the top 10% 'super-volunteers' (18.5% hours).\n• Segment volunteers by hours for better task matching.",
                font_name="Calibri", font_size=11, color=P_NAVY_RGB)
                
    # Quad 4: Funding Strategy
    add_background_box(slide8, PInches(5.2), PInches(4.4), PInches(4.2), PInches(2.2), P_LIGHT_GRAY_RGB)
    add_textbox(slide8, PInches(5.4), PInches(4.6), PInches(3.8), PInches(0.3), "FUNDING STRATEGY", font_name="Calibri", font_size=12, bold=True, color=P_NAVY_RGB)
    add_textbox(slide8, PInches(5.4), PInches(4.9), PInches(3.8), PInches(1.6), 
                "• Target mid-tier donations (₹25k-₹50k) from local businesses.\n• Secure recurring individual subscriptions to mitigate seasonality.",
                font_name="Calibri", font_size=11, color=P_NAVY_RGB)

    # Save Presentation
    prs.save("Project_Presentation.pptx")
    print("Generated Project_Presentation.pptx successfully.")

if __name__ == '__main__':
    generate_excel()
    generate_executive_summary()
    generate_final_report()
    generate_presentation()
    print("All documents generated successfully.")
