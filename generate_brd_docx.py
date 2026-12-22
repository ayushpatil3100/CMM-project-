"""
Generates the filled Business Requirement Document (BRD) & Dashboard Specification
for the CMM Quality Report Automation & Analytics project in Microsoft Word (.docx) format.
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

# Styling Constants
COLOR_NAVY = RGBColor(0x1F, 0x4E, 0x78)
COLOR_STEEL = RGBColor(0x2B, 0x57, 0x9A)
COLOR_TEXT = RGBColor(0x22, 0x22, 0x22)
COLOR_MUTED = RGBColor(0x59, 0x59, 0x59)
HEX_HEADER_BG = "1F4E78"
HEX_ROW_EVEN = "F8FAFC"
HEX_ROW_ODD = "FFFFFF"
HEX_BORDER = "CBD5E1"
HEX_CALLOUT_BG = "EFF6FF"
HEX_BOX_BG = "F1F5F9"


def set_cell_background(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=70, bottom=70, left=100, right=100):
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
    set_cell_margins(c, top=90, bottom=90, left=130, right=130)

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


def build_brd_document(output_path: Path):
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
    r_title = p_title.add_run("Business Requirement Document & Technical Specification")
    r_title.font.name = "Segoe UI"
    r_title.font.size = Pt(22)
    r_title.font.bold = True
    r_title.font.color.rgb = COLOR_NAVY

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_after = Pt(14)
    r_sub = p_sub.add_run("CMM Quality Report Automation & Metrology Analytics Dashboard")
    r_sub.font.name = "Segoe UI"
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = COLOR_MUTED

    # =========================================================================
    # DOCUMENT CONTROL / VERSION HISTORY TABLE
    # =========================================================================
    doc_control_headers = ["Attribute", "Specification / Value"]
    doc_control_data = [
        ("Version", "1.0 (Production Release)"),
        ("Particulars of changes", "Initial release of CMM Quality Report Automation, Medallion Data Ingestion (Bronze/STG/LND), and Quality Intelligence Dashboard Specification."),
        ("Created by", "Quality Engineering, Metrology Automation & Data Analytics Team (Lead: Ayush Patil)"),
        ("Date of Creation", "October 19, 2026"),
        ("Signed off by", "Quality Assurance Manager / Lead Metrology & Manufacturing Operations"),
        ("Date of Signed off", "October 19, 2026"),
        ("Date of publish", "October 19, 2026"),
        ("Distribution list", "Quality Control Department, Metrology Engineers, Production Supervisors, CMM Operators, Business Intelligence & Data Engineering Team")
    ]

    t_ctrl = doc.add_table(rows=len(doc_control_data) + 1, cols=2)
    format_table_headers(t_ctrl, [2.0, 4.5], doc_control_headers)
    populate_table_rows(t_ctrl, doc_control_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # =========================================================================
    # TABLE OF CONTENTS
    # =========================================================================
    h_toc = doc.add_heading("Contents", level=1)
    h_toc.paragraph_format.space_before = Pt(14)
    h_toc.paragraph_format.space_after = Pt(6)

    toc_items = [
        ("1. Project Objective", "Page 2"),
        ("2. Expected Insights from Dashboard", "Page 2"),
        ("3. Distribution Mode", "Page 3"),
        ("4. Dashboard Wireframe & Layout Architecture", "Page 3"),
        ("5. Dashboard Functionalities (Interactivity, Filters, Navigation)", "Page 4"),
        ("6. Source Data Specifications", "Page 4"),
        ("7. Source Data Mappings", "Page 5"),
        ("8. Administrative Details", "Page 6"),
        ("9. Data Load Strategy", "Page 6")
    ]

    t_toc = doc.add_table(rows=len(toc_items) + 1, cols=2)
    format_table_headers(t_toc, [5.0, 1.5], ["Section / Deliverable", "Location"])
    populate_table_rows(t_toc, toc_items)

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # =========================================================================
    # SECTION 1: PROJECT OBJECTIVE
    # =========================================================================
    h_obj = doc.add_heading("Project Objective", level=1)
    h_obj.paragraph_format.space_before = Pt(14)
    h_obj.paragraph_format.space_after = Pt(6)

    p_obj = doc.add_paragraph()
    p_obj.paragraph_format.space_after = Pt(6)
    p_obj.add_run(
        "The primary objective of the CMM Quality Report Automation project is to eliminate manual handling of Coordinate "
        "Measuring Machine (CMM) dimensional inspection reports by establishing a continuous, fully automated, resilient data "
        "pipeline from email/folder sources directly into Microsoft SQL Server and Power BI analytical dashboards.\n\n"
        "Historically, metrology laboratories (utilizing WENZEL, ZEISS, and multi-sensor CMM systems) exported dimensional quality "
        "reports as CSV files attached to emails or saved in local directories. Quality inspectors manually downloaded, opened, "
        "and transcribed data into spreadsheets or databases. This manual workflow introduced severe operational drawbacks: data "
        "latency (hours to days), risk of missed non-conforming batches, duplicate data entry, lack of centralized traceability, "
        "and inability to detect machine tool wear before parts breached specification limits."
    )

    doc.add_heading("Project Specific Business Requirements:", level=2)
    doc.add_paragraph(
        "1. Automated Multi-Source Ingestion: Continuously poll target mailboxes (IMAP/Office 365/Gmail), local Outlook Desktop (pywin32 COM), "
        "Microsoft Graph Cloud API, and local watch folders for incoming inspection CSV files from designated senders (e.g., DaheeAttar@outlook.com).\n"
        "2. Cryptographic Zero-Duplicate Guarantee: Ensure 100% idempotent loading by generating SHA-256 file content hashes and logging RFC 822 "
        "email Message-IDs in dbo.CMM_Load_Audit, preventing duplicate runs regardless of filename variations.\n"
        "3. High-Fidelity Bronze Layer Storage: Preserve all 19 raw metrology measurement columns as uncoerced NVARCHAR strings in dbo.Bronze_CMM "
        "to prevent numeric truncation, locale decimal mismatches, or date parsing failures.\n"
        "4. Automated Downstream ETL Orchestration: Trigger dbo.usp_Run_CMM_ETL immediately upon successful Bronze commits to transform, cleanse, "
        "and populate typed Staging (dbo.STG_CMM) and analytical Landing (dbo.LND_CMM) layers.\n"
        "5. Metrology Intelligence & SPC Dashboard: Provide interactive Power BI dashboards highlighting first-pass yield (FPY %), "
        "tolerance band consumption (>80% utilization warning), out-of-tolerance scrap items, axis-level mean shift (X, Y, Z tool drift), "
        "and batch-over-batch dimensional stability."
    )

    doc.add_heading("Targeted Audience:", level=2)
    doc.add_paragraph(
        "• Plant Managers & Quality Directors: Real-time visibility into overall plant conformance rates, vendor part quality, and scrap cost drivers.\n"
        "• Quality Assurance Engineers & Metrologists: Granular geometric tolerance inspection, tolerance margin analysis, and root-cause failure investigations.\n"
        "• CNC Machinists & Production Line Supervisors: Immediate feedback on dimension drift to adjust tooling offsets before parts run out of specification.\n"
        "• CMM Operators: Automated audit confirmation that inspection runs have been ingested and verified by the central pipeline without manual intervention."
    )

    # =========================================================================
    # SECTION 2: EXPECTED INSIGHTS FROM DASHBOARD
    # =========================================================================
    h_ins = doc.add_heading("Expected Insights from Dashboard", level=1)
    h_ins.paragraph_format.space_before = Pt(14)
    h_ins.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The analytical dashboard translates raw CMM metrology data into actionable manufacturing intelligence. "
        "The business questions, measures, slicing dimensions, and drill paths are defined below:"
    )

    insights_headers = [
        "Sr.", "Business Questions", "Associated KPI / Measure", "Specific Logic to Derive KPI/Measure",
        "Associated Dimensions for Slicing", "Filters (if any)", "Drill Level / Path",
        "Drill Through (Dimension)", "Drill Through (Page)"
    ]
    insights_widths = [0.3, 1.2, 0.9, 1.2, 0.8, 0.6, 0.6, 0.5, 0.6]

    insights_data = [
        (
            "1",
            "What is the overall batch conformance rate, and how many parts pass inspection without defects?",
            "First Pass Yield (FPY %)\nTotal Inspected\nPass (OK)\nFail (NOK)",
            "FPY % = (COUNT(CASE WHEN Status='OK' THEN 1 END) / COUNT(*)) * 100\nTotal Fail = COUNT(CASE WHEN Status='NOK' THEN 1 END)",
            "Inspection_ID,\nBatch_ID,\nIngested_At (Date/Shift),\nMachine_ID",
            "Date Range,\nInspection Batch,\nStatus",
            "Plant -> Machine -> Batch -> Inspection_ID",
            "Inspection_ID",
            "Batch Detailed Inspection Breakdown"
        ),
        (
            "2",
            "Which geometric characteristics consume >80% of allowable tolerance, indicating high scrap risk?",
            "High-Risk Features Count\nAvg Tolerance Utilization %\nCritical Warning Ratio %",
            "Tolerance_Utilization_Pct = (ABS(Actual - Nominal) / (Tolerance_Width / 2)) * 100\nHigh-Risk = Utilization >= 80% AND Status = 'OK'",
            "Characteristic_ID,\nMeasurement_Type,\nNominal,\nTolerance_Width",
            "Status (OK/NOK/WARN),\nMeasurement Axis (X/Y/Z),\nUtilization Slider",
            "Measurement_Type -> Characteristic_ID",
            "Characteristic_ID",
            "Characteristic Tolerance Profiler"
        ),
        (
            "3",
            "Are machining tools experiencing systematic drift across coordinates (X, Y, Z axes)?",
            "Mean Deviation\nAxis Drift Trend\nMax Positive Deviation\nMax Negative Deviation",
            "Mean Deviation = AVG(Deviation_Actual_Minus_Nominal)\nDeviation = Actual - Nominal\nTrend = Moving Avg of Deviation across sequential batches",
            "Measurement_Type (X/Y/Z),\nCharacteristic_ID,\nInspection_ID (Sequential)",
            "Measurement Axis,\nDate Range,\nPart Family",
            "Axis -> Characteristic_ID -> Inspection Run Sequence",
            "Measurement_Type",
            "Axis Deviation & Tool Drift Analysis"
        ),
        (
            "4",
            "What are the specific out-of-spec dimensions causing part rejections, and did they breach Upper (USL) or Lower (LSL) limits?",
            "Total Non-Conformances\nOut-of-Tolerance Amount\nDefect Severity Index\nOver USL vs Under LSL Count",
            "Sum Out_Amount = SUM(Outside_Tolerance_Amount)\nLimit_Result = CASE WHEN Actual > Upper_Spec_Limit THEN 'OVER_USL' WHEN Actual < Lower_Spec_Limit THEN 'UNDER_LSL' ELSE 'WITHIN_LIMITS' END",
            "Characteristic_ID,\nLimit_Result,\nInspection_ID,\nStatus",
            "Limit_Result (OVER_USL / UNDER_LSL),\nSeverity Threshold",
            "Limit_Result -> Characteristic_ID -> Individual Measurement Record",
            "Limit_Result",
            "Out-of-Spec Root Cause Analysis"
        ),
        (
            "5",
            "How robust is the automated ingestion pipeline, and are all email reports processed without error or duplicates?",
            "Ingestion Success Rate %\nFiles Ingested\nDuplicates Suppressed\nPipeline Latency (sec)",
            "Success Rate = (COUNT(CASE WHEN Load_Status='SUCCESS' THEN 1 END) / COUNT(*)) * 100 from dbo.CMM_Load_Audit\nDuplicates = COUNT(Load_Status='SKIPPED_DUPLICATE')",
            "Batch_ID,\nIngestion_Source,\nLoad_Status,\nDate/Hour",
            "Load_Status,\nIngestion Channel",
            "Date -> Hour -> Batch_ID -> File_Hash",
            "Batch_ID",
            "Pipeline Audit & Ingestion Log"
        )
    ]

    t_ins = doc.add_table(rows=len(insights_data) + 1, cols=9)
    format_table_headers(t_ins, insights_widths, insights_headers)
    populate_table_rows(t_ins, insights_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # SECTION 3: DISTRIBUTION MODE
    # =========================================================================
    h_dist = doc.add_heading("Distribution Mode", level=1)
    h_dist.paragraph_format.space_before = Pt(14)
    h_dist.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The CMM Quality Intelligence Reporting System utilizes a hybrid multi-device distribution strategy to serve both "
        "executive decision-makers and floor personnel:\n\n"
        "1. Web Browser (Desktop / Tablet):\n"
        "   • Platform: Power BI Service (Cloud) / Power BI Report Server on corporate intranet.\n"
        "   • Target Audience: Quality Assurance Managers, Metrology Engineers, Production Planners.\n"
        "   • Experience: Full interactive 16:9 widescreen layout (1920x1080) equipped with cross-visual filtering, "
        "dense multi-axis scatter plots, tolerance bell curves, and Excel data export capabilities.\n\n"
        "2. Mobile App (Smartphone):\n"
        "   • Platform: Power BI Mobile App for iOS and Android.\n"
        "   • Target Audience: Plant Supervisors, Operations Managers, On-call Quality Engineers.\n"
        "   • Experience: Responsive portrait layout (9:16) featuring KPI summary scorecards, push notifications for out-of-spec batches, "
        "and high-level yield health badges.\n\n"
        "3. Shop-Floor Metrology Wallboard:\n"
        "   • Platform: Dedicated 55-inch Full-HD Kiosk Display in the CMM Quality Lab.\n"
        "   • Experience: Fullscreen dashboard with automatic 5-minute auto-refresh showing the most recent 10 inspection runs and immediate red-flag indicators."
    )

    # =========================================================================
    # SECTION 4: DASHBOARD WIREFRAME & LAYOUT
    # =========================================================================
    h_wf = doc.add_heading("Dashboard Wireframe", level=1)
    h_wf.paragraph_format.space_before = Pt(14)
    h_wf.paragraph_format.space_after = Pt(6)

    doc.add_paragraph("Expected Wireframe / Layout Architecture (Browser 16:9 View):")

    wireframe_text = (
        "+-------------------------------------------------------------------------------------------------------------------+\n"
        "|  [LOGO]  CMM QUALITY ASSURANCE & DIMENSIONAL METROLOGY DASHBOARD                    Last Batch: 2026-10-19 12:45  |\n"
        "+-------------------------------------------------------------------------------------------------------------------+\n"
        "|  KPI 1: Conformance Yield | KPI 2: Total Features   | KPI 3: Out-of-Spec (NOK) | KPI 4: High Risk (>80%) | Status: |\n"
        "|         98.2%             |        1,750            |           12             |           47            | HEALTHY |\n"
        "+-------------------------------------------------------------------------------------------------------------------+\n"
        "| FILTERS & SLICERS        | CENTRAL VISUAL: TOLERANCE BAND & DEVIATION DISTRIBUTION                                |\n"
        "|                          | (Nominal vs Actual Scatter with LSL/USL Tolerance Envelope)                            |\n"
        "| [Date: Last 7 Days    v] |   +Upper Spec Limit (USL) --------------------------------------------- (Red Line)     |\n"
        "| [Batch: All Batches   v] |   |          o          o         o (Feature 1.13Y: +0.77mm)                       |\n"
        "| [Machine: Wenzel CMM  v] |   | - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - (Nominal)     |\n"
        "| [Axis: X, Y, Z        v] |   |       o        o         o                                                        |\n"
        "| [Status: [x] OK [x] NOK] |   -Lower Spec Limit (LSL) --------------------------------------------- (Red Line)     |\n"
        "+--------------------------+----------------------------------------------------+-----------------------------------+\n"
        "| TOP 10 CRITICAL CHARACTERISTICS (BY DEVIATION)                                | AXIS MEAN SHIFT (TOOL DRIFT)      |\n"
        "| 1.13Y  [████████████████████] +0.77 mm (59.2% Util)                           | Axis X:  -0.12 mm (Within Spec)   |\n"
        "| 1.16Y  [█████████████████   ] -0.71 mm (54.6% Util)                           | Axis Y:  +0.08 mm (Slight Drift)  |\n"
        "| 1.18Y  [██████████████      ] -0.65 mm (50.0% Util)                           | Axis Z:  +0.02 mm (Centered)      |\n"
        "+-------------------------------------------------------------------------------+-----------------------------------+\n"
        "| DETAILED CMM MEASUREMENT GRID (Drill-through enabled to Characteristic Level)                                     |\n"
        "| Insp_ID   | Char_ID | Type | Nominal | Actual | Dev    | LSL    | USL    | Tol_Width | Margin_LSL | Util% | Status |\n"
        "| SAMPLE_01 | 1.01X   | X    | 360.90  | 360.58 | -0.32  | 359.60 | 362.20 | 2.60      | 0.98       | 24.6% | OK     |\n"
        "| SAMPLE_01 | 1.13Y   | Y    | 751.10  | 751.87 | +0.77  | 749.80 | 752.40 | 2.60      | 2.07       | 59.2% | OK     |\n"
        "+-------------------------------------------------------------------------------------------------------------------+"
    )

    tbl_wf = doc.add_table(rows=1, cols=1)
    tbl_wf.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_wf.autofit = False
    tbl_wf.columns[0].width = Inches(6.5)
    c_wf = tbl_wf.cell(0, 0)
    set_cell_background(c_wf, HEX_BOX_BG)
    set_cell_margins(c_wf, top=80, bottom=80, left=100, right=100)
    p_wf = c_wf.paragraphs[0]
    p_wf.paragraph_format.line_spacing = 1.05
    r_wf = p_wf.add_run(wireframe_text)
    r_wf.font.name = "Consolas"
    r_wf.font.size = Pt(7.5)
    r_wf.font.color.rgb = COLOR_TEXT

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # SECTION 5: DASHBOARD FUNCTIONALITIES
    # =========================================================================
    h_func = doc.add_heading("Dashboard Functionalities", level=1)
    h_func.paragraph_format.space_before = Pt(14)
    h_func.paragraph_format.space_after = Pt(6)

    doc.add_heading("Interactivity", level=2)
    doc.add_paragraph(
        "• Bidirectional Cross-Filtering: Selecting any visual element (e.g. clicking Axis 'Y' in the bar chart or clicking an inspection batch) "
        "instantly cross-filters all KPI scorecards, tolerance scatter plots, and the detailed tabular grid.\n"
        "• Dynamic Tooltips: Hovering over any characteristic datapoint displays a rich tooltip showing design nominal, lower/upper tolerances, "
        "actual deviation, percentage of tolerance consumed, and originating source file lineage.\n"
        "• Zoom and Pan: Metrology reports contain over 175 characteristics per inspection run. The main scatter plot supports rectangular box zoom "
        "and horizontal panning to inspect tightly clustered geometric features.\n"
        "• Conditional Alert Badging: Data grid rows and status cards dynamically format text in Emerald Green (OK / In-Spec), Amber (Warning / >75% utilized), "
        "and Crimson Red (NOK / Out of Specification)."
    )

    doc.add_heading("Filters", level=2)
    doc.add_paragraph(
        "• Report-Level Filters: Applied globally across all dashboard pages:\n"
        "  - Facility / Manufacturing Plant Code.\n"
        "  - Metrology Machine ID (Wenzel CMM 01, Zeiss Prismo, etc.).\n"
        "  - Global Conformance Status (All, OK Only, NOK Only).\n"
        "• Page-Level Filters: Specific to the active page:\n"
        "  - Relative Date Slicer (Today, Yesterday, Last 7 Days, Custom Date Range).\n"
        "  - Inspection Batch ID / Part Serial Number dropdown.\n"
        "  - Measurement Type axis filter (X, Y, Z, Diameter, Profile, Distance).\n"
        "• Visual-Level Filters: Numerical range slider on Tolerance_Utilization_Pct (e.g. filter to display only features where utilization >= 70%)."
    )

    doc.add_heading("Navigation", level=2)
    doc.add_paragraph(
        "• Tabbed Ribbon Menu: Top navigation bar offering one-click switching between:\n"
        "  1. Overview & Conformance Scorecard (High-level yield, batch pass rate, executive KPIs).\n"
        "  2. Feature Tolerance Profiler (Deep dive into 175+ dimensions and tolerance band utilization).\n"
        "  3. Axis Drift & Statistical Process Control (X/Y/Z coordinate mean drift, tool wear trends).\n"
        "  4. Automated Ingestion & Audit Log (Real-time monitoring of pipeline executions, batch hashes, and latency).\n"
        "• Contextual Drill-Through Actions: Right-clicking any Inspection_ID enables drill-through to the 'Batch Detailed Inspection Breakdown' "
        "with all filters inherited. Right-clicking any Characteristic_ID navigates to historical run charts for that specific feature.\n"
        "• Reset Filters Button: Visible 'Clear All Filters' action icon in the top right header to instantly return the dashboard to baseline state."
    )

    # =========================================================================
    # SECTION 6: SOURCE DATA SPECIFICATIONS
    # =========================================================================
    h_src = doc.add_heading("Source Data Specifications", level=1)
    h_src.paragraph_format.space_before = Pt(14)
    h_src.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The data architecture utilizes a multi-tiered Medallion pattern deployed on Microsoft SQL Server 2025 (Host: DESKTOP-52D9VCD:1433, Database: CMM). "
        "Data flows continuously from edge CMM inspection machines to analytical endpoints:\n\n"
        "1. Data Origin: WENZEL / ZEISS Coordinate Measuring Machines outputting standardized CSV reports containing 19 metrology measurement columns.\n"
        "2. Extraction Engine: Python automation service (pipeline.py) polling email inboxes (IMAP SSL / Outlook Desktop COM / Graph API) and local watch folders.\n"
        "3. Bronze Raw Ingestion Layer (dbo.Bronze_CMM):\n"
        "   • Storage Format: Uncoerced NVARCHAR text fields with clustered primary key (Bronze_Row_ID) and non-clustered indexes on Batch_ID and Source_File_Name.\n"
        "   • Audit Control (dbo.CMM_Load_Audit): Logs Batch_ID, File_Hash (SHA-256), Email_Message_ID, start/end timestamps, row count, and status.\n"
        "4. Staging Cleansing Layer (dbo.STG_CMM):\n"
        "   • Typed relational table populated by stored procedure dbo.usp_Load_Bronze_To_STG_CMM. Casts text to DECIMAL(12,4), verifies limits, trims strings, and calculates flags.\n"
        "5. Landing / Reporting Layer (dbo.LND_CMM):\n"
        "   • Curated star-schema dimensional layer populated by dbo.usp_Load_STG_To_LND_CMM. Directly connected to Power BI via DirectQuery / Scheduled Import Gateway."
    )

    # =========================================================================
    # SECTION 7: SOURCE DATA MAPPINGS
    # =========================================================================
    h_map = doc.add_heading("Source Data Mappings", level=1)
    h_map.paragraph_format.space_before = Pt(14)
    h_map.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The table below defines the complete transformation, business logic, and cleansing rules applied from raw CSV input to the reporting model:"
    )

    mapping_headers = [
        "Sr.", "Description", "Type", "Business Logic / Formula", "Source Table", "Column / Expression", "Cleansing Specification"
    ]
    mapping_widths = [0.3, 1.1, 0.9, 1.4, 0.8, 0.9, 1.1]

    mapping_data = [
        (
            "1",
            "Unique Inspection Run Identifier",
            "Dimension",
            "Identifies individual inspected part or batch run",
            "dbo.Bronze_CMM",
            "Inspection_ID",
            "TRIM(), strip leading/trailing whitespace, default to 'UNKNOWN' if null"
        ),
        (
            "2",
            "Characteristic / Feature ID",
            "Dimension",
            "Identifier of measured dimension (e.g., 1.01X, 1.13Y)",
            "dbo.Bronze_CMM",
            "Characteristic_ID",
            "UPPER(TRIM()), strip illegal characters"
        ),
        (
            "3",
            "Measurement Axis / Type",
            "Dimension",
            "Classification of coordinate (X, Y, Z, Dia, Distance)",
            "dbo.Bronze_CMM",
            "Measurement_Type",
            "Standardize to 'X', 'Y', 'Z', 'DIA', 'POS', 'DIST'"
        ),
        (
            "4",
            "Nominal CAD Value",
            "Measure",
            "Design nominal reference value from CAD model",
            "dbo.Bronze_CMM",
            "TRY_CAST(Nominal AS DECIMAL(12,4))",
            "Validate numeric format; replace blank or non-numeric with NULL"
        ),
        (
            "5",
            "Actual Measured Value",
            "Measure",
            "Physical dimension recorded by CMM physical probe",
            "dbo.Bronze_CMM",
            "TRY_CAST(Actual AS DECIMAL(12,4))",
            "Ensure precision preserved without rounding"
        ),
        (
            "6",
            "Actual vs Nominal Deviation",
            "Measure / Derived",
            "Calculated dimensional error: Actual - Nominal",
            "dbo.Bronze_CMM",
            "TRY_CAST(Deviation_Actual_Minus_Nominal AS DECIMAL(12,4))",
            "Cross-validate: verify Deviation == (Actual - Nominal) within 0.001 delta"
        ),
        (
            "7",
            "Lower Specification Limit",
            "Measure",
            "Design engineering minimum acceptable limit (LSL)",
            "dbo.Bronze_CMM",
            "TRY_CAST(Lower_Spec_Limit AS DECIMAL(12,4))",
            "Confirm Lower_Spec_Limit <= Nominal"
        ),
        (
            "8",
            "Upper Specification Limit",
            "Measure",
            "Design engineering maximum acceptable limit (USL)",
            "dbo.Bronze_CMM",
            "TRY_CAST(Upper_Spec_Limit AS DECIMAL(12,4))",
            "Confirm Upper_Spec_Limit >= Nominal"
        ),
        (
            "9",
            "Tolerance Band Width",
            "Measure / Derived",
            "Total allowable tolerance range: USL - LSL",
            "dbo.Bronze_CMM",
            "TRY_CAST(Tolerance_Width AS DECIMAL(12,4))",
            "If missing, calculate as (Upper_Spec_Limit - Lower_Spec_Limit)"
        ),
        (
            "10",
            "Margin from Lower Limit",
            "Measure / Derived",
            "Safety distance to lower limit: Actual - LSL",
            "dbo.Bronze_CMM",
            "TRY_CAST(Margin_From_Lower_Limit AS DECIMAL(12,4))",
            "Verify: Actual - Lower_Spec_Limit"
        ),
        (
            "11",
            "Margin to Upper Limit",
            "Measure / Derived",
            "Safety distance to upper limit: USL - Actual",
            "dbo.Bronze_CMM",
            "TRY_CAST(Margin_To_Upper_Limit AS DECIMAL(12,4))",
            "Verify: Upper_Spec_Limit - Actual"
        ),
        (
            "12",
            "Outside Tolerance Amount",
            "Measure / Derived",
            "Quantity out-of-spec (0 if conforming)",
            "dbo.Bronze_CMM",
            "TRY_CAST(Outside_Tolerance_Amount AS DECIMAL(12,4))",
            "Replace negative or corrupt strings with 0.0000"
        ),
        (
            "13",
            "Tolerance Band Utilization %",
            "KPI / Measure",
            "Percentage of allowable tolerance envelope consumed",
            "dbo.Bronze_CMM",
            "TRY_CAST(Tolerance_Utilization_Pct AS DECIMAL(8,2))",
            "Calculate as (ABS(Deviation) / (Tolerance_Width / 2)) * 100"
        ),
        (
            "14",
            "Feature Inspection Status",
            "Dimension",
            "Pass/Fail conformance status: 'OK', 'NOK', 'WARN'",
            "dbo.Bronze_CMM",
            "UPPER(TRIM(Status))",
            "Standardize: 'PASS'/'ACCEPT' -> 'OK'; 'FAIL'/'REJECT' -> 'NOK'"
        ),
        (
            "15",
            "Boundary Limit Conformance",
            "Dimension",
            "Boundary classification: WITHIN_LIMITS, OVER_USL, UNDER_LSL",
            "dbo.Bronze_CMM",
            "Limit_Result",
            "Derive dynamically if blank based on Actual vs LSL / USL"
        ),
        (
            "16",
            "Pipeline Batch Lineage",
            "Audit Dimension",
            "Unique batch identifier created during ingestion",
            "dbo.Bronze_CMM",
            "Batch_ID",
            "Non-nullable execution GUID string"
        ),
        (
            "17",
            "Ingestion UTC Timestamp",
            "Audit Dimension",
            "Exact UTC time when record was inserted into Bronze table",
            "dbo.Bronze_CMM",
            "Ingested_At",
            "DATETIME2(3) defaulted to SYSUTCDATETIME()"
        )
    ]

    t_map = doc.add_table(rows=len(mapping_data) + 1, cols=7)
    format_table_headers(t_map, mapping_widths, mapping_headers)
    populate_table_rows(t_map, mapping_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # SECTION 8: ADMINISTRATIVE DETAILS
    # =========================================================================
    h_adm = doc.add_heading("Administrative Details", level=1)
    h_adm.paragraph_format.space_before = Pt(14)
    h_adm.paragraph_format.space_after = Pt(6)

    doc.add_paragraph("Operational administration, scheduling, security, and hosting specifications:")

    admin_headers = ["Sr. No", "Particulars", "Details & Technical Specifications"]
    admin_widths = [0.6, 2.2, 3.7]

    admin_data = [
        (
            "1",
            "Data Refresh Frequency",
            "• Automated Batch Polling: Python daemon polls email inbox / folder every 60 seconds (configurable via POLL_INTERVAL_SECONDS in .env).\n"
            "• Scheduled Windows Task: Windows Task Scheduler (setup_windows_task.ps1) triggers run_once.bat every 15 minutes continuously.\n"
            "• Power BI Service Refresh: Scheduled incremental refresh every 15 minutes via On-Premises Data Gateway, with direct DirectQuery option for real-time inspection view."
        ),
        (
            "2",
            "Email Alerts & Incident Notifications",
            "• Pipeline Failure Alerts: Dispatches immediate high-priority alert email if an inspection file fails SHA-256 validation or SQL Server transaction rollback occurs.\n"
            "• Quality Conformance Alerts: Triggers automated notification to Metrology Supervisors when any batch contains > 0 out-of-spec (NOK) dimensions.\n"
            "• Predictive Tool Wear Warnings: Automated alert when 3 consecutive batches show tolerance utilization >= 85% on the same characteristic."
        ),
        (
            "3",
            "Data Authorization & Access Control Details",
            "• Database Role-Based Access Control (RBAC):\n"
            "  - db_cmm_pipeline_user: Service account role for pipeline with SELECT, INSERT, UPDATE on dbo.Bronze_CMM & dbo.CMM_Load_Audit, and EXECUTE on dbo.usp_Run_CMM_ETL.\n"
            "  - db_datareader: Read-only access for BI reporting accounts.\n"
            "• Power BI Row-Level Security (RLS):\n"
            "  - Plant Security: Machine operators restricted to their assigned plant and CMM machine.\n"
            "  - Executive Role: Unrestricted view across all manufacturing sites and part families."
        ),
        (
            "4",
            "Power BI Workspace",
            "• Workspace Name: Manufacturing Operations & Quality Intelligence - CMM Reports\n"
            "• Environment: Production Workspace hosted on Microsoft Fabric / Power BI Premium Capacity\n"
            "• Deployment Pipeline: Development -> Test -> Production lifecycle stages."
        ),
        (
            "5",
            "Power BI Apps & Distribution Channels",
            "• Enterprise App: CMM Quality & Metrology Conformance Portal\n"
            "• Publishing Cadence: Managed release to all quality managers, plant directors, and machine shop supervisors.\n"
            "• Export Permissions: Excel (.xlsx) and CSV export enabled for authorized quality engineers."
        )
    ]

    t_adm = doc.add_table(rows=len(admin_data) + 1, cols=3)
    format_table_headers(t_adm, admin_widths, admin_headers)
    populate_table_rows(t_adm, admin_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # SECTION 9: DATA LOAD STRATEGY
    # =========================================================================
    h_load = doc.add_heading("Data Load Strategy", level=1)
    h_load.paragraph_format.space_before = Pt(14)
    h_load.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The data load architecture is designed for high reliability, minimal database load, and audit compliance:\n\n"
        "1. Historical Data Retention Requirement:\n"
        "   • Operational Requirement: 3 years of active historical CMM inspection data retained online in SQL Server "
        "to satisfy ISO 9001, AS9100, and IATF 16949 automotive/aerospace quality traceability standards.\n"
        "   • Partitioning Strategy: dbo.Bronze_CMM and dbo.LND_CMM partitioned by year/month on Ingested_At to maintain sub-second query performance.\n"
        "   • Cold Archival: Data older than 3 years automatically migrated to compressed parquet files in Azure Blob Storage / AWS S3 cold tier.\n\n"
        "2. Load Strategy: Incremental Idempotent Batch Loading:\n"
        "   • Full initial baseline load conducted during cutover.\n"
        "   • Subsequent loads operate strictly in incremental mode, ingesting only newly discovered, non-duplicate files.\n\n"
        "3. Incremental Deduplication & Verification Logic:\n"
        "   • Step 1 (Network Level): For email ingestion (IMAP/Graph/Outlook), the system checks the RFC 822 Message-ID against dbo.CMM_Load_Audit. "
        "Processed emails are marked as \\Seen (read) and skipped.\n"
        "   • Step 2 (Cryptographic Content Level): Before committing any file to the database, the parser reads the file bytes and generates a "
        "streaming SHA-256 checksum (File_Hash). It executes:\n"
        "     SELECT TOP 1 Batch_ID, Rows_Loaded FROM dbo.CMM_Load_Audit WHERE File_Hash = @Hash AND Load_Status = 'SUCCESS';\n"
        "     If a match is found, the file is logged as a duplicate and immediately bypassed without database write.\n"
        "   • Step 3 (Atomic Ingestion Transaction):\n"
        "     - Opens SQL transaction.\n"
        "     - Inserts batch record into dbo.CMM_Load_Audit with Load_Status = 'IN_PROGRESS'.\n"
        "     - Executes fast_executemany batch insert of all raw CSV rows into dbo.Bronze_CMM.\n"
        "     - Updates dbo.CMM_Load_Audit with Load_Status = 'SUCCESS' and exact Rows_Loaded.\n"
        "     - Commits transaction. (On any failure, complete rollback occurs and Load_Status = 'FAILED' is recorded).\n"
        "   • Step 4 (Downstream Incremental Staging):\n"
        "     - Pipeline executes dbo.usp_Run_CMM_ETL @BatchID = 'BATCH_YYYYMMDD_HHMMSS_xxxxxx'.\n"
        "     - Only the records tagged with that specific Batch_ID are transformed and appended into dbo.STG_CMM and dbo.LND_CMM, "
        "ensuring near-zero CPU and memory overhead compared to full-table reloads."
    )

    add_callout(doc, "Data Governance & Compliance Note",
                "The combination of SHA-256 cryptographic hashing, RFC 822 message tracking, and atomic SQL transactions guarantees 100% idempotent data delivery with zero duplicate records and zero lost inspection batches.",
                icon="✅")

    # Save
    doc.save(str(output_path))
    print(f"[SUCCESS] BRD Word document generated at: {output_path}")


if __name__ == "__main__":
    target_file = Path(r"c:\Users\Ayush\OneDrive - D Y Patil Education Society\Desktop\CMM Quality Report Automation\CMM_Quality_Report_BRD_Dashboard_Specification.docx")
    build_brd_document(target_file)

    inner_target = Path(r"c:\Users\Ayush\OneDrive - D Y Patil Education Society\Desktop\CMM Quality Report Automation\CMM Quality Report Automation\CMM_Quality_Report_BRD_Dashboard_Specification.docx")
    build_brd_document(inner_target)
