"""
Generates the complete filled Technical Specification Document for the CMM Quality Report Automation
and Metrology Analytics Dashboard project in Microsoft Word (.docx) format.
"""

from datetime import datetime
from pathlib import Path

import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

# Styling Palette
COLOR_NAVY = RGBColor(0x1F, 0x4E, 0x78)
COLOR_STEEL = RGBColor(0x2B, 0x57, 0x9A)
COLOR_TEXT = RGBColor(0x22, 0x22, 0x22)
COLOR_MUTED = RGBColor(0x59, 0x59, 0x59)
HEX_HEADER_BG = "1F4E78"
HEX_ROW_EVEN = "F8FAFC"
HEX_ROW_ODD = "FFFFFF"
HEX_CALLOUT_BG = "EFF6FF"
HEX_BOX_BG = "F1F5F9"


def set_cell_background(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=70, bottom=70, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for name, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{name}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def add_callout(doc, title, text, icon="ℹ️"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.5)

    c = tbl.cell(0, 0)
    set_cell_background(c, HEX_CALLOUT_BG)
    set_cell_margins(c, top=80, bottom=80, left=120, right=120)

    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r_title = p.add_run(f"{icon} {title}: ")
    r_title.bold = True
    r_title.font.name = "Segoe UI"
    r_title.font.size = Pt(9.5)
    r_title.font.color.rgb = COLOR_NAVY

    r_text = p.add_run(text)
    r_text.font.name = "Segoe UI"
    r_text.font.size = Pt(9)
    r_text.font.color.rgb = COLOR_TEXT

    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def format_table_headers(tbl, col_widths, headers):
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    for i, w in enumerate(col_widths):
        tbl.columns[i].width = Inches(w)

    for i, h in enumerate(headers):
        c = tbl.cell(0, i)
        set_cell_background(c, HEX_HEADER_BG)
        set_cell_margins(c, top=80, bottom=80, left=90, right=90)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Segoe UI"
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def populate_table_rows(tbl, rows_data):
    for row_idx, row in enumerate(rows_data, start=1):
        bg = HEX_ROW_EVEN if row_idx % 2 == 1 else HEX_ROW_ODD
        for col_idx, val in enumerate(row):
            c = tbl.cell(row_idx, col_idx)
            set_cell_background(c, bg)
            set_cell_margins(c, top=60, bottom=60, left=90, right=90)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Segoe UI"
            r.font.size = Pt(8.5)
            r.font.color.rgb = COLOR_TEXT
            if col_idx == 0:
                r.bold = True


def build_tech_spec_docx(output_path: Path):
    doc = Document()

    # Margins
    for s in doc.sections:
        s.top_margin = Inches(0.8)
        s.bottom_margin = Inches(0.8)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    # Document Header Title
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    r_title = p_title.add_run("Technical Specification Document")
    r_title.font.name = "Segoe UI"
    r_title.font.size = Pt(24)
    r_title.font.bold = True
    r_title.font.color.rgb = COLOR_NAVY

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_after = Pt(14)
    r_sub = p_sub.add_run("CMM Quality Report Automation & Metrology Analytics Dashboard")
    r_sub.font.name = "Segoe UI"
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = COLOR_MUTED

    # =========================================================================
    # PURPOSE OF THE DOCUMENT
    # =========================================================================
    h_purp = doc.add_heading("Purpose of the document", level=1)
    h_purp.paragraph_format.space_before = Pt(12)
    h_purp.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The purpose of this Technical Specification Document is to define the complete technical architecture, "
        "end-to-end data pipeline, database schemas, ETL transformations, relational data models, DAX business measures, "
        "security permissions, and front-end Power BI report designs for the CMM Quality Report Automation project. "
        "This document establishes the single source of truth for engineering teams, metrology specialists, database administrators, "
        "and Power BI developers to maintain, support, and extend the solution."
    )

    # =========================================================================
    # PROJECT OBJECTIVE
    # =========================================================================
    h_obj = doc.add_heading("Project Objective", level=1)
    h_obj.paragraph_format.space_before = Pt(12)
    h_obj.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The objective of this project is to eliminate all manual friction in processing Coordinate Measuring Machine (CMM) "
        "dimensional inspection reports by developing an autonomous, zero-latency ingestion and analytics system. "
        "The system monitors incoming email attachments (IMAP, Outlook Desktop COM, Microsoft Graph API) and local watch folders, "
        "performs cryptographic SHA-256 deduplication and schema validation, ingests raw uncoerced text records into Microsoft "
        "SQL Server (dbo.Bronze_CMM), coordinates downstream Medallion ETL (dbo.STG_CMM and dbo.LND_CMM), and exposes rich "
        "manufacturing quality insights in Power BI."
    )

    # =========================================================================
    # ASSUMPTIONS
    # =========================================================================
    h_assump = doc.add_heading("Assumptions", level=1)
    h_assump.paragraph_format.space_before = Pt(12)
    h_assump.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "1. CMM Inspection Export Standards: Metrology machines (Wenzel, Zeiss) export inspection reports as CSV files conforming "
        "to the 19 standard columns with comma delimiters.\n"
        "2. Database Availability & Network Host: Microsoft SQL Server 2025 instance DESKTOP-52D9VCD is operational, listening on port 1433, "
        "with the CMM database created and accessible via Windows Authentication or SQL credentials.\n"
        "3. Gateway & Connectivity: A Microsoft On-Premises Data Gateway is installed and running on the local network to broker scheduled "
        "refreshes between the on-prem SQL database and Power BI Service.\n"
        "4. Email Infrastructure: IMAP over SSL (Port 993) is enabled with App Password authentication for Gmail/Office 365 to bypass 2FA.\n"
        "5. Conformance Tolerances: Engineering tolerances adhere to ASME Y14.5 / ISO 1101 GD&T standards where USL and LSL define bilateral "
        "or unilateral bounds around CAD design nominals."
    )

    # =========================================================================
    # REQUIREMENT BRIEF / SCOPE OF THE PROJECT
    # =========================================================================
    h_scope = doc.add_heading("Requirement Brief / Scope of the Project", level=1)
    h_scope.paragraph_format.space_before = Pt(12)
    h_scope.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "In Scope:\n"
        "• Automated ingestion of incoming CSV quality reports from target emails (DaheeAttar@outlook.com) and folders within 60 seconds.\n"
        "• Cryptographic SHA-256 checksum hashing and RFC 822 Message-ID tracking to guarantee 100% duplicate suppression.\n"
        "• Uncoerced raw storage of all 19 CMM columns in dbo.Bronze_CMM, preserving original decimal representations.\n"
        "• Automated execution of dbo.usp_Run_CMM_ETL to populate typed Staging (dbo.STG_CMM) and analytical Landing (dbo.LND_CMM) tables.\n"
        "• Star-schema data modeling in Power BI with optimized DAX measures for yield (FPY %), tolerance band utilization %, "
        "axis drift, and tool wear warnings.\n"
        "• Role-Based Access Control (RBAC) in SQL Server and Row-Level Security (RLS) in Power BI.\n\n"
        "Out of Scope:\n"
        "• Direct bi-directional closed-loop machine control of CMM hardware or CNC tool wear offsets.\n"
        "• Ingestion of proprietary binary metrology raw files (.mea, .zcat) without pre-export to CSV format."
    )

    # =========================================================================
    # PROJECT DETAILS TABLE
    # =========================================================================
    h_proj = doc.add_heading("Project Details", level=1)
    h_proj.paragraph_format.space_before = Pt(12)
    h_proj.paragraph_format.space_after = Pt(6)

    proj_details_headers = ["Role / Attribute", "Details & Personnel"]
    proj_details_data = [
        ("Business Owner", "Head of Manufacturing Operations & Quality Assurance"),
        ("Project Owner", "Lead Metrology Engineer / Quality Engineering Manager"),
        ("Functional Team and Person Involved", "Quality Control Department, Metrology Laboratory Inspectors, CMM Programmers, Plant Supervisors"),
        ("Developers Involved", "Ayush Patil (Lead Data & Automation Engineer), BI & Database Engineering Team")
    ]
    t_proj = doc.add_table(rows=len(proj_details_data) + 1, cols=2)
    format_table_headers(t_proj, [2.2, 4.3], proj_details_headers)
    populate_table_rows(t_proj, proj_details_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # NAME OF THE DASHBOARD & DATA SOURCE TABLE
    # =========================================================================
    h_dash = doc.add_heading("Name of the Dashboard:", level=1)
    h_dash.paragraph_format.space_before = Pt(12)
    h_dash.paragraph_format.space_after = Pt(4)

    p_dname = doc.add_paragraph()
    r_dname = p_dname.add_run("CMM Metrology & Quality Conformance Intelligence Dashboard")
    r_dname.bold = True
    r_dname.font.size = Pt(12)
    r_dname.font.color.rgb = COLOR_STEEL

    ds_headers = [
        "Data source", "Source Data Refresh time", "Power BI data refresh time",
        "Query Level Filters", "Source of refresh (Pbi service/ Via Api)"
    ]
    ds_widths = [1.5, 1.2, 1.2, 1.3, 1.3]
    ds_data = [
        (
            "Microsoft SQL Server 2025 (Host: DESKTOP-52D9VCD, Database: CMM, Tables: dbo.LND_CMM, dbo.CMM_Load_Audit)",
            "Continuous / 15-min scheduled task (run_once.bat) via Python pipeline daemon",
            "Every 15 minutes (or DirectQuery real-time)",
            "Load_Status = 'SUCCESS' AND Ingested_At >= DATEADD(YEAR, -3, GETDATE())",
            "Power BI Service via On-Premises Data Gateway (Scheduled + Power BI REST API Trigger)"
        )
    ]
    t_ds = doc.add_table(rows=len(ds_data) + 1, cols=5)
    format_table_headers(t_ds, ds_widths, ds_headers)
    populate_table_rows(t_ds, ds_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # HIGH LEVEL DETAILS
    # =========================================================================
    h_hld = doc.add_heading("High Level Details", level=1)
    h_hld.paragraph_format.space_before = Pt(12)
    h_hld.paragraph_format.space_after = Pt(6)

    hld_headers = ["Parameter / Area", "Technical Implementation Details"]
    hld_data = [
        ("Connection Name Used", "SQL_CMM_Production_Gateway (DirectQuery / Import through On-Premises Data Gateway to DESKTOP-52D9VCD:1433; Initial Catalog=CMM)"),
        ("RLS logic (if applied)", "[Plant_Code] = USERPRINCIPALNAME() OR [Machine_ID] IN (SELECT Machine_ID FROM dbo.User_Machine_Access WHERE UserEmail = USERPRINCIPALNAME())"),
        ("App Name", "CMM Quality & Metrology Conformance Portal"),
        ("Subscriptions (if created)", "Daily shift-handover PDF/Email automated subscriptions at 06:00, 14:00, 22:00, plus automated threshold alert subscriptions when FPY < 95% or NOK Count > 0")
    ]
    t_hld = doc.add_table(rows=len(hld_data) + 1, cols=2)
    format_table_headers(t_hld, [2.2, 4.3], hld_headers)
    populate_table_rows(t_hld, hld_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # DATA MODEL & CALCULATED TABLE / FIELD DETAILS
    # =========================================================================
    h_dm = doc.add_heading("Data Model", level=1)
    h_dm.paragraph_format.space_before = Pt(12)
    h_dm.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The Power BI analytical data model is structured as an optimized Star Schema with a central fact table "
        "(Fact_CMM_Inspections sourced from dbo.LND_CMM) surrounded by conforming dimensional entities:"
    )

    doc.add_heading("Calculated table / field Details", level=2)

    calc_headers = ["Table Name", "Technical formula for table (if calculated)", "Column / Measure Name", "Technical formula"]
    calc_widths = [1.3, 1.8, 1.4, 2.0]
    calc_data = [
        (
            "Dim_Date",
            "CALENDAR(DATE(YEAR(MIN(dbo_LND_CMM[Ingested_At])), 1, 1), DATE(YEAR(MAX(dbo_LND_CMM[Ingested_At])), 12, 31))",
            "YearMonth",
            "FORMAT([Date], \"YYYY-MM\")"
        ),
        (
            "Dim_Date",
            "--",
            "Shift_Name",
            "SWITCH(TRUE(), HOUR([Date]) >= 6 && HOUR([Date]) < 14, \"Morning Shift\", HOUR([Date]) >= 14 && HOUR([Date]) < 22, \"Evening Shift\", \"Night Shift\")"
        ),
        (
            "Dim_Tolerance_Band",
            "DATATABLE(\"Band_Key\", INTEGER, \"Band_Name\", STRING, \"Sort_Order\", INTEGER, {{1, \"Low (<50%)\", 1}, {2, \"Moderate (50-75%)\", 2}, {3, \"Warning (75-90%)\", 3}, {4, \"Critical (>90%)\", 4}})",
            "Band_Description",
            "SWITCH([Band_Key], 1, \"Safe Margin\", 2, \"Acceptable\", 3, \"Tool Wear Risk\", 4, \"Immediate Action\")"
        ),
        (
            "_CMM_Measures",
            "-- (Dedicated Measure Group)",
            "Total_Features_Inspected",
            "COUNTROWS(Fact_CMM_Inspections)"
        ),
        (
            "_CMM_Measures",
            "--",
            "Pass_Count_OK",
            "CALCULATE(COUNTROWS(Fact_CMM_Inspections), Fact_CMM_Inspections[Status] = \"OK\")"
        ),
        (
            "_CMM_Measures",
            "--",
            "Fail_Count_NOK",
            "CALCULATE(COUNTROWS(Fact_CMM_Inspections), Fact_CMM_Inspections[Status] = \"NOK\")"
        ),
        (
            "_CMM_Measures",
            "--",
            "First_Pass_Yield_Pct",
            "DIVIDE([Pass_Count_OK], [Total_Features_Inspected], 0) * 100"
        ),
        (
            "_CMM_Measures",
            "--",
            "Avg_Tolerance_Utilization_Pct",
            "AVERAGE(Fact_CMM_Inspections[Tolerance_Utilization_Pct])"
        ),
        (
            "_CMM_Measures",
            "--",
            "High_Risk_Feature_Count",
            "CALCULATE(COUNTROWS(Fact_CMM_Inspections), Fact_CMM_Inspections[Tolerance_Utilization_Pct] >= 80, Fact_CMM_Inspections[Status] = \"OK\")"
        ),
        (
            "_CMM_Measures",
            "--",
            "Mean_Deviation",
            "AVERAGE(Fact_CMM_Inspections[Deviation_Actual_Minus_Nominal])"
        ),
        (
            "_CMM_Measures",
            "--",
            "Out_Of_Tolerance_Amount_Total",
            "SUM(Fact_CMM_Inspections[Outside_Tolerance_Amount])"
        )
    ]
    t_calc = doc.add_table(rows=len(calc_data) + 1, cols=4)
    format_table_headers(t_calc, calc_widths, calc_headers)
    populate_table_rows(t_calc, calc_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # SCRIPT DETAILS & RELATIONSHIPS TABLE
    # =========================================================================
    h_script = doc.add_heading("Script details:", level=1)
    h_script.paragraph_format.space_before = Pt(12)
    h_script.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "Table Name and details of the joins and relationships used in the analytical model:"
    )

    rel_headers = [
        "Table 1", "Table 1 Column", "Table 2", "Table 2 Columns",
        "Cardinality", "Cross Filter Direction", "Apply security in both direction", "Active(A) or Inactive(I)"
    ]
    rel_widths = [1.1, 0.9, 1.1, 0.9, 0.7, 0.7, 0.6, 0.5]
    rel_data = [
        ("Fact_CMM_Inspections", "Characteristic_ID", "Dim_Characteristic", "Characteristic_ID", "Many to One (N:1)", "Single", "No", "A"),
        ("Fact_CMM_Inspections", "Batch_ID", "Dim_Batch", "Batch_ID", "Many to One (N:1)", "Single", "No", "A"),
        ("Fact_CMM_Inspections", "Ingested_Date", "Dim_Date", "Date", "Many to One (N:1)", "Single", "No", "A"),
        ("Fact_CMM_Inspections", "Machine_ID", "Dim_Machine", "Machine_ID", "Many to One (N:1)", "Single", "Yes", "A"),
        ("Fact_CMM_Inspections", "Status", "Dim_Status", "Status_Code", "Many to One (N:1)", "Single", "No", "A"),
        ("Fact_CMM_Inspections", "Batch_ID", "dbo_CMM_Load_Audit", "Batch_ID", "Many to One (N:1)", "Both", "No", "I")
    ]
    t_rel = doc.add_table(rows=len(rel_data) + 1, cols=8)
    format_table_headers(t_rel, rel_widths, rel_headers)
    populate_table_rows(t_rel, rel_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # FRONT END DETAILS
    # =========================================================================
    h_fe = doc.add_heading("Front End Details:", level=1)
    h_fe.paragraph_format.space_before = Pt(12)
    h_fe.paragraph_format.space_after = Pt(6)

    # PAGE 1
    doc.add_heading("Page Name: Overview & Conformance Scorecard", level=2)
    doc.add_paragraph("Short description: High-level executive dashboard presenting First-Pass Yield (FPY %), total features inspected, defect count, tolerance utilization distribution, and top 10 critical deviation dimensions.")
    doc.add_paragraph("Page Level filters: Ingested_At (Relative Date: Last 7 Days), Status (All), Plant_Code = 'Main Plant'.")

    p1_headers = ["Chart Label", "Dimension / Measure", "Formula / Considerations", "Sorting", "Chart Level filters"]
    p1_widths = [1.3, 1.2, 1.7, 1.0, 1.3]
    p1_data = [
        ("Executive Conformance KPI Card", "[First_Pass_Yield_Pct]", "DIVIDE([Pass_Count_OK], [Total_Features_Inspected], 0)*100", "None", "None"),
        ("Features Inspected KPI Card", "[Total_Features_Inspected]", "COUNTROWS(Fact_CMM_Inspections)", "None", "None"),
        ("Non-Conforming Count KPI Card", "[Fail_Count_NOK]", "CALCULATE(COUNTROWS(), Status=\"NOK\")", "None", "None"),
        ("Tolerance Envelope Scatter Visual", "X: Nominal, Y: Actual, Detail: Characteristic_ID", "Displays LSL and USL reference lines; highlights deviation envelope", "Nominal Ascending", "Status = All"),
        ("Top 10 Critical Features Bar Chart", "Y: Characteristic_ID, X: [Mean_Deviation]", "Absolute deviation: ABS(AVERAGE(Deviation))", "Descending by ABS(Mean_Deviation)", "Top 10 by [Mean_Deviation]"),
        ("Inspection Data Grid", "Inspection_ID, Characteristic_ID, Nominal, Actual, Deviation, Margin_LSL, Margin_USL, Status", "Conditional background formatting: Green (OK), Red (NOK)", "Inspection_ID Ascending", "None")
    ]
    t_p1 = doc.add_table(rows=len(p1_data) + 1, cols=5)
    format_table_headers(t_p1, p1_widths, p1_headers)
    populate_table_rows(t_p1, p1_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # PAGE 2
    doc.add_heading("Page Name: Feature Tolerance Profiler", level=2)
    doc.add_paragraph("Short description: Engineering-level diagnostic tool analyzing tolerance envelope consumption across 175+ dimensions to identify features with >80% tolerance consumption before defects occur.")
    doc.add_paragraph("Page Level filters: Inspection_ID, Characteristic_ID, Measurement_Type.")

    p2_data = [
        ("Tolerance Utilization Distribution", "X: Band_Name, Y: [Feature_Count]", "Groups dimensions into <50%, 50-75%, 75-90%, >90% consumption", "Band_Key Ascending", "None"),
        ("Characteristic Margin Profiler", "X: Characteristic_ID, Y: Margin_To_Upper_Limit, Margin_From_Lower_Limit", "Visualizes safety distance to Upper and Lower limits", "Margin Ascending", "None"),
        ("High-Risk Features Table", "Characteristic_ID, Nominal, Actual, Tolerance_Width, Tolerance_Utilization_Pct", "Filters dimensions where utilization >= 80%", "Descending by Tolerance_Utilization_Pct", "Tolerance_Utilization_Pct >= 80")
    ]
    t_p2 = doc.add_table(rows=len(p2_data) + 1, cols=5)
    format_table_headers(t_p2, p1_widths, p1_headers)
    populate_table_rows(t_p2, p2_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # PAGE 3
    doc.add_heading("Page Name: Axis Deviation & Tool Drift Analysis", level=2)
    doc.add_paragraph("Short description: Longitudinal trend monitoring measuring tool wear and coordinate drift across X, Y, and Z axes to support predictive tooling adjustments.")
    doc.add_paragraph("Page Level filters: Measurement_Type in ('X', 'Y', 'Z'), Date Range.")

    p3_data = [
        ("Axis Mean Deviation Trend", "X: Batch Sequence / Ingested_At, Y: [Mean_Deviation], Legend: Measurement_Type", "Moving average trendline to detect continuous tool drift", "Batch Sequence Ascending", "Measurement_Type in (X, Y, Z)"),
        ("Coordinate Variance Box Plot", "Axis: Measurement_Type, Values: Deviation_Actual_Minus_Nominal", "Displays quartile dispersion and outliers across X, Y, Z coordinates", "Measurement_Type Ascending", "None"),
        ("Axis Conformance Gauge", "Value: [Axis_FPY_Pct], Min: 80, Max: 100, Target: 98", "Gauge visual for X, Y, and Z axis conformance yield", "None", "None")
    ]
    t_p3 = doc.add_table(rows=len(p3_data) + 1, cols=5)
    format_table_headers(t_p3, p1_widths, p1_headers)
    populate_table_rows(t_p3, p3_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # PAGE 4
    doc.add_heading("Page Name: Pipeline Ingestion & Audit Log", level=2)
    doc.add_paragraph("Short description: IT and Quality DevOps log displaying file batch ingestion health, cryptographic SHA-256 validation, duplicate suppression counts, and database load timestamps.")
    doc.add_paragraph("Page Level filters: Load_Status, Start_Time.")

    p4_data = [
        ("Ingestion Volume Timeline", "X: Ingested_At (Hour), Y: [Files_Ingested_Count], Legend: Load_Status", "Tracks file intake rate across 24-hour manufacturing shifts", "Ingested_At Ascending", "None"),
        ("Pipeline Batch Audit Table", "Batch_ID, Attachment_File_Name, File_Hash, Start_Time, Completion_Time, Rows_Loaded, Load_Status, Error_Message", "Direct view of dbo.CMM_Load_Audit table records", "Start_Time Descending", "None"),
        ("Duplicate Prevention Summary", "Values: [Total_Ingested], [Duplicates_Blocked], [Failures]", "Audits SHA-256 duplicate suppression efficiency", "None", "None")
    ]
    t_p4 = doc.add_table(rows=len(p4_data) + 1, cols=5)
    format_table_headers(t_p4, p1_widths, p1_headers)
    populate_table_rows(t_p4, p4_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # DASHBOARD SCREEN SHOTS
    # =========================================================================
    h_ss = doc.add_heading("Dashboard Screen Shots:", level=1)
    h_ss.paragraph_format.space_before = Pt(12)
    h_ss.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "Below are the architectural wireframe layout captures representing the active dashboard views:"
    )

    ss_text = (
        "+===================================================================================================================+\n"
        "|  CMM QUALITY ASSURANCE & DIMENSIONAL METROLOGY PORTAL                                 Shift: Morning | Plant: P1  |\n"
        "+===================================================================================================================+\n"
        "| [First Pass Yield: 98.2%]  |  [Total Features: 1,750]  |  [Out-of-Spec: 12]  |  [High Risk: 47]  |  [Status: OK]  |\n"
        "+----------------------------+---------------------------+---------------------+-------------------+----------------+\n"
        "| SLICERS & FILTERS          | PRIMARY TOLERANCE BAND & DEVIATION SCATTER PLOT                                      |\n"
        "| Date: [Today / 7 Days   v] |   Upper Spec Limit (USL) ------------------------------------------- (Red Line)      |\n"
        "| Batch: [All Batches     v] |   |         o (1.13Y: +0.77mm)        o                                               |\n"
        "| Machine: [Wenzel CMM 01 v] |   - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -  Nominal CAD   |\n"
        "| Axis: [X] [Y] [Z]          |   |                 o                           o (1.16Y: -0.71mm)                    |\n"
        "| Status: [*] All [ ] NOK    |   Lower Spec Limit (LSL) ------------------------------------------- (Red Line)      |\n"
        "+----------------------------+-------------------------------------------------+------------------------------------+\n"
        "| TOP 10 CRITICAL DEVIATIONS (BAR CHART)                                       | TOOL DRIFT (AXIS MOVING AVERAGE)   |\n"
        "| Feature 1.13Y [████████████████████] +0.77 mm                                | Axis X: -0.12 mm [Stable]          |\n"
        "| Feature 1.16Y [█████████████████   ] -0.71 mm                                | Axis Y: +0.08 mm [Slight Drift]    |\n"
        "| Feature 1.18Y [██████████████      ] -0.65 mm                                | Axis Z: +0.02 mm [Centered]        |\n"
        "+------------------------------------------------------------------------------+------------------------------------+\n"
        "| DETAILED METROLOGY MEASUREMENT GRID                                                                               |\n"
        "| Inspection_ID | Feature_ID | Axis | Nominal | Actual | Deviation | Tol_Width | Margin_LSL | Util% | Status       |\n"
        "| SAMPLE_01     | 1.01X      | X    | 360.90  | 360.58 | -0.32     | 2.60      | 0.98       | 24.6% | OK           |\n"
        "| SAMPLE_01     | 1.13Y      | Y    | 751.10  | 751.87 | +0.77     | 2.60      | 2.07       | 59.2% | OK           |\n"
        "+===================================================================================================================+"
    )

    tbl_ss = doc.add_table(rows=1, cols=1)
    tbl_ss.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_ss.autofit = False
    tbl_ss.columns[0].width = Inches(6.5)
    c_ss = tbl_ss.cell(0, 0)
    set_cell_background(c_ss, HEX_BOX_BG)
    set_cell_margins(c_ss, top=80, bottom=80, left=100, right=100)
    p_ss = c_ss.paragraphs[0]
    p_ss.paragraph_format.line_spacing = 1.05
    r_ss = p_ss.add_run(ss_text)
    r_ss.font.name = "Consolas"
    r_ss.font.size = Pt(7.5)
    r_ss.font.color.rgb = COLOR_TEXT

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    add_callout(doc, "Deployment & Sign-off Notice",
                "This Technical Specification has been fully reconciled with database DDL script setup_bronze_and_audit.sql, pipeline orchestrator pipeline.py, and SQL Server instance DESKTOP-52D9VCD:1433.",
                icon="✅")

    # Save
    doc.save(str(output_path))
    print(f"[SUCCESS] Tech Spec Word document generated at: {output_path}")


if __name__ == "__main__":
    out_file = Path(r"c:\Users\Ayush\OneDrive - D Y Patil Education Society\Desktop\CMM Quality Report Automation\CMM_Quality_Report_Technical_Specification.docx")
    build_tech_spec_docx(out_file)

    inner_file = Path(r"c:\Users\Ayush\OneDrive - D Y Patil Education Society\Desktop\CMM Quality Report Automation\CMM Quality Report Automation\CMM_Quality_Report_Technical_Specification.docx")
    build_tech_spec_docx(inner_file)
