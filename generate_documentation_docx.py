"""
Comprehensive Word Document (.docx) Generator for CMM Quality Report Automation.
Generates an executive-level Technical Architecture & Specification Document.
"""

import sys
from datetime import datetime
from pathlib import Path

import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn


# Color Palette
COLOR_PRIMARY = RGBColor(0x1F, 0x4E, 0x78)      # Corporate Navy
COLOR_SECONDARY = RGBColor(0x2B, 0x57, 0x9A)    # Deep Steel Blue
COLOR_TEXT_MAIN = RGBColor(0x22, 0x22, 0x22)    # Dark Charcoal
COLOR_MUTED = RGBColor(0x59, 0x59, 0x59)        # Slate Gray
COLOR_ACCENT = RGBColor(0x00, 0x78, 0xD4)       # Blue Accent
HEX_HEADER_BG = "1F4E78"
HEX_ROW_EVEN = "F8FAFC"
HEX_ROW_ODD = "FFFFFF"
HEX_CODE_BG = "F3F4F6"
HEX_CALLOUT_BG = "EBF3FB"
HEX_BORDER = "CBD5E1"


def set_cell_background(cell, hex_color):
    """Sets cell background shading."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    """Sets cell inner padding in dxa."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for name, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{name}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def add_callout(doc, title, text, icon="ℹ️"):
    """Adds a stylized callout box."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.5)

    c = tbl.cell(0, 0)
    set_cell_background(c, HEX_CALLOUT_BG)
    set_cell_margins(c, top=100, bottom=100, left=160, right=160)

    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r_title = p.add_run(f"{icon} {title}: ")
    r_title.bold = True
    r_title.font.name = "Segoe UI"
    r_title.font.size = Pt(9.5)
    r_title.font.color.rgb = COLOR_PRIMARY

    r_text = p.add_run(text)
    r_text.font.name = "Segoe UI"
    r_text.font.size = Pt(9.5)
    r_text.font.color.rgb = COLOR_TEXT_MAIN

    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def add_code_block(doc, code_str):
    """Adds a shaded monospace code box."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.5)

    c = tbl.cell(0, 0)
    set_cell_background(c, HEX_CODE_BG)
    set_cell_margins(c, top=100, bottom=100, left=140, right=140)

    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(code_str)
    run.font.name = "Consolas"
    run.font.size = Pt(8.5)
    run.font.color.rgb = COLOR_TEXT_MAIN

    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def format_table_headers(tbl, col_widths, headers):
    """Applies corporate styling to table headers."""
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    for i, w in enumerate(col_widths):
        tbl.columns[i].width = Inches(w)

    for i, h in enumerate(headers):
        c = tbl.cell(0, i)
        set_cell_background(c, HEX_HEADER_BG)
        set_cell_margins(c, top=80, bottom=80, left=100, right=100)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Segoe UI"
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def populate_table_rows(tbl, rows_data):
    """Populates table rows with alternating shading and clean typography."""
    for row_idx, row in enumerate(rows_data, start=1):
        bg = HEX_ROW_EVEN if row_idx % 2 == 1 else HEX_ROW_ODD
        for col_idx, val in enumerate(row):
            c = tbl.cell(row_idx, col_idx)
            set_cell_background(c, bg)
            set_cell_margins(c, top=60, bottom=60, left=100, right=100)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Segoe UI"
            r.font.size = Pt(9)
            r.font.color.rgb = COLOR_TEXT_MAIN
            if col_idx == 0:
                r.bold = True


def build_documentation_docx(output_path: Path):
    doc = Document()

    # Set Margins (0.8 inches all around)
    for s in doc.sections:
        s.top_margin = Inches(0.8)
        s.bottom_margin = Inches(0.8)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    # Document Header / Title
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    r_title = p_title.add_run("CMM Quality Report Automation")
    r_title.font.name = "Segoe UI"
    r_title.font.size = Pt(26)
    r_title.font.bold = True
    r_title.font.color.rgb = COLOR_PRIMARY

    # Subtitle
    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_after = Pt(14)
    r_sub = p_sub.add_run("Technical Specification, Technology Stack & Architecture Documentation")
    r_sub.font.name = "Segoe UI"
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = COLOR_MUTED

    # Metadata Block Table
    meta_tbl = doc.add_table(rows=5, cols=2)
    meta_widths = [2.2, 4.3]
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.autofit = False
    for i, w in enumerate(meta_widths):
        meta_tbl.columns[i].width = Inches(w)

    meta_info = [
        ("System Name:", "CMM Quality Report Automation & SQL Ingestion Engine"),
        ("Date / Generated:", f"{datetime.now().strftime('%B %d, %Y')} | Version 1.0"),
        ("Target Database:", "Microsoft SQL Server 2025 (RTM) - Host: DESKTOP-52D9VCD:1433"),
        ("Active Runtime:", "Python 3.13.16 / 3.15.0 Environment (Windows 64-bit)"),
        ("Author / Organization:", "Quality Engineering & Data Pipeline Automation Team")
    ]
    for idx, (k, v) in enumerate(meta_info):
        c0, c1 = meta_tbl.cell(idx, 0), meta_tbl.cell(idx, 1)
        set_cell_background(c0, "F1F5F9")
        set_cell_background(c1, "FFFFFF")
        set_cell_margins(c0, top=50, bottom=50, left=80, right=80)
        set_cell_margins(c1, top=50, bottom=50, left=80, right=80)
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k)
        r0.bold = True
        r0.font.name = "Segoe UI"
        r0.font.size = Pt(9)
        r1 = p1.add_run(v)
        r1.font.name = "Segoe UI"
        r1.font.size = Pt(9)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # =========================================================================
    # SECTION 1: EXECUTIVE SUMMARY
    # =========================================================================
    h1 = doc.add_heading("1. Executive Summary & Project Purpose", level=1)
    h1.paragraph_format.space_before = Pt(14)
    h1.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The CMM Quality Report Automation system is a production-grade data pipeline built to automate the end-to-end "
        "ingestion of Coordinate Measuring Machine (CMM) dimensional metrology reports. In high-precision manufacturing, "
        "inspection equipment (such as WENZEL and ZEISS coordinate measuring systems) outputs granular deviation and tolerance "
        "measurements as CSV files. Historically, acquiring and importing these files required manual email downloads, file "
        "management, and error-prone database insertion."
    )

    doc.add_paragraph(
        "This project completely automates and hardens the workflow by providing:\n"
        "• Multi-Channel Autonomous Ingestion: Supports direct SSL IMAP polling (Gmail/Outlook 365), local Windows Outlook Desktop COM automation (MAPI), Microsoft Graph Cloud API (OAuth2), and filesystem watch directories.\n"
        "• Cryptographic Deduplication: Implements SHA-256 file content hashing alongside email RFC 822 Message-ID tracking, guaranteeing zero redundant inserts.\n"
        "• Encoding Resilience & Schema Verification: Automatically resolves file encodings (UTF-8, UTF-8 with BOM, CP1252, Latin1) and enforces the 19 standard CMM dimensional inspection columns.\n"
        "• Transactional Medallion Ingestion: Atomically inserts raw data into dbo.Bronze_CMM and updates dbo.CMM_Load_Audit with complete rollback protection on error.\n"
        "• Downstream ETL Integration: Triggers dbo.usp_Run_CMM_ETL upon successful Bronze commits, advancing data into staging (STG) and reporting/landing (LND) layers."
    )

    add_callout(doc, "Key Operational Principle", 
                "All raw measurements are stored as uncoerced NVARCHAR strings in dbo.Bronze_CMM to guarantee 100% source fidelity, preserving exact decimal representations without precision truncation.", 
                icon="🔒")

    # =========================================================================
    # SECTION 2: TECHNOLOGY STACK & DETAILS
    # =========================================================================
    h2 = doc.add_heading("2. Complete Technology Stack & Specifications", level=1)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The project is engineered with enterprise reliability, high-performance database connectivity, and minimal external "
        "dependency risk. The comprehensive technology stack breakdown is structured as follows:"
    )

    tech_headers = ["Domain / Component", "Technology / Package", "Version", "Operational Role & Description"]
    tech_widths = [1.5, 1.4, 1.0, 2.6]
    tech_data = [
        ("Runtime Environment", "CPython (64-bit)", "3.13.16 / 3.15.0", "Core execution runtime executing within a dedicated virtual environment (.venv). Compatible with Python 3.8+ through 3.15."),
        ("Database Engine", "Microsoft SQL Server", "2025 RTM (17.0.1000.7)", "Enterprise relational database host (DESKTOP-52D9VCD:1433) housing CMM database with ACID transactional logging."),
        ("Primary DB Driver", "pyodbc", ">= 5.0.0", "High-throughput ODBC bridge to ODBC Driver 18 for SQL Server. Uses fast_executemany for high-speed batch inserts."),
        ("Secondary DB Driver", "pymssql", ">= 2.3.0", "Pure FreeTDS DB-API driver that acts as an automatic, transparent fallback if ODBC drivers are missing."),
        ("Tertiary DB Driver", "adodbapi (pywin32)", ">= 306", "OLE DB provider interface (MSOLEDBSQL) for native Windows COM-based database access."),
        ("Mail Ingestion (IMAP)", "imaplib & email", "Standard Lib", "Secure IMAP over TLS/SSL (Port 993) connecting to imap.gmail.com or outlook.office365.com using 16-char App Passwords."),
        ("Desktop Client (COM)", "pywin32 (win32com)", ">= 306", "Automates local Outlook Desktop client via MAPI COM dispatch without requiring network credentials."),
        ("Cloud Mail (OAuth2)", "msal & requests", ">= 1.26.0 / >= 2.31.0", "Acquires Azure Entra ID app-only OAuth2 bearer tokens to query Microsoft Graph API v1.0 REST endpoints."),
        ("Configuration", "python-dotenv", ">= 1.0.0", "Decouples secrets and runtime options via .env files, with an internal manual fallback parser in config.py."),
        ("Deduplication Engine", "hashlib (sha256)", "Standard Lib", "Computes streaming SHA-256 checksums in 64 KB buffers to identify duplicate files across batches."),
        ("CSV Parser", "csv & io", "Standard Lib", "Detects and strips UTF-8 BOM (\\ufeff), enforces 19 CMM header definitions, and handles encoding fallback."),
        ("Logging Engine", "logging.handlers", "Standard Lib", "Rotating file logging (cmm_ingestion.log) with 5 MB threshold and 5 rolling history backups."),
        ("Operating System", "Microsoft Windows", "11 / 10 / Server", "Host OS leveraging PowerShell 5.1+ and Windows Task Scheduler (setup_windows_task.ps1)."),
        ("Documentation", "python-docx", ">= 1.2.0", "Programmatically generates formatted Word (.docx) specifications and runbooks.")
    ]

    t_tech = doc.add_table(rows=len(tech_data) + 1, cols=4)
    format_table_headers(t_tech, tech_widths, tech_headers)
    populate_table_rows(t_tech, tech_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Narrative Breakdown of Stack
    doc.add_heading("2.1 Database Drivers & Connection Resilience Hierarchy", level=2)
    doc.add_paragraph(
        "To prevent runtime crashes caused by driver incompatibilities, db_manager.py implements an automatic 3-tier driver hierarchy:\n"
        "1. pyodbc (Tier 1): Selected when available. Communicates through ODBC Driver 18 for SQL Server with connection string parameters "
        "(DRIVER={ODBC Driver 18 for SQL Server};SERVER=...;DATABASE=...;TrustServerCertificate=yes). Automatically enables fast_executemany.\n"
        "2. pymssql (Tier 2): Seamless fallback that requires no system-level ODBC driver installations. Utilizes FreeTDS protocol directly.\n"
        "3. adodbapi (Tier 3): Invokes native Microsoft OLE DB Provider (MSOLEDBSQL) through Windows COM interfaces."
    )

    doc.add_heading("2.2 Multi-Mode Ingestion Adapters", level=2)
    doc.add_paragraph(
        "The system uses the Adapter Pattern to decouple email extraction from core processing. Ingestion sources configured in .env:\n"
        "• INGESTION_SOURCE=IMAP: Uses standard Python imaplib connecting over Port 993 with SSL. Automatically handles RFC 822 decoding, UTF-8 MIME headers, and base64 attachments.\n"
        "• INGESTION_SOURCE=OUTLOOK_LOCAL: Uses win32com.client.Dispatch('Outlook.Application') to access the running desktop Outlook client and inspect olFolderInbox (Folder 6).\n"
        "• INGESTION_SOURCE=GRAPH_API: Uses MSAL client credentials grant (Tenant ID, Client ID, Client Secret) to query /v1.0/users/{mailbox}/messages.\n"
        "• INGESTION_SOURCE=FOLDER: Monitors a local or network share directory (./downloads) and moves processed files into an archive directory (./processed)."
    )

    # =========================================================================
    # SECTION 3: SYSTEM ARCHITECTURE & MEDALLION MODEL
    # =========================================================================
    h3 = doc.add_heading("3. System Architecture & Medallion Pipeline", level=1)
    h3.paragraph_format.space_before = Pt(14)
    h3.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The architecture adheres to the Medallion Data Design Pattern, separating data stages to maximize auditability, "
        "traceability, and data quality:"
    )

    medallion_headers = ["Layer", "Database Object", "Storage Format", "Data Role & Responsibility"]
    medallion_widths = [1.2, 1.8, 1.3, 2.2]
    medallion_data = [
        ("Ingestion & Audit", "dbo.CMM_Load_Audit", "Relational (Metadata)", "Audit ledger recording Batch ID, SHA-256 hash, email message ID, timestamps, rows, and status (IN_PROGRESS, SUCCESS, FAILED)."),
        ("Bronze Layer", "dbo.Bronze_CMM", "Relational (Raw NVARCHAR)", "Immutable landing layer preserving original uncoerced text for all 19 inspection columns plus 6 pipeline lineage attributes."),
        ("Silver Layer", "dbo.Staging_CMM (STG)", "Typed Relational", "Structured staging layer where datatypes (DECIMAL, FLOAT, DATETIME) are cast, trimmed, validated, and normalized."),
        ("Gold Layer", "dbo.Landing_CMM (LND)", "Production Dimensional", "Curated analytical model ready for Power BI dashboards, statistical process control (SPC), and quality KPIs.")
    ]

    t_med = doc.add_table(rows=len(medallion_data) + 1, cols=4)
    format_table_headers(t_med, medallion_widths, medallion_headers)
    populate_table_rows(t_med, medallion_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # =========================================================================
    # SECTION 4: DATABASE SCHEMA & SPECIFICATIONS
    # =========================================================================
    h4 = doc.add_heading("4. Database Schema & Data Models", level=1)
    h4.paragraph_format.space_before = Pt(14)
    h4.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The database schema is defined in setup_bronze_and_audit.sql and verified during pipeline startup via "
        "db_manager.ensure_tables_exist():"
    )

    doc.add_heading("4.1 Audit Table: dbo.CMM_Load_Audit", level=2)
    add_code_block(doc,
        "CREATE TABLE dbo.CMM_Load_Audit (\n"
        "    Audit_ID             BIGINT IDENTITY(1,1) PRIMARY KEY,\n"
        "    Batch_ID             NVARCHAR(100) NOT NULL,            -- e.g. BATCH_20261018_203539_781889\n"
        "    Email_Message_ID     NVARCHAR(255) NULL,                -- RFC 822 Email Message-ID\n"
        "    Attachment_File_Name NVARCHAR(500) NOT NULL,            -- Original attachment filename\n"
        "    File_Hash            CHAR(64) NOT NULL,                 -- SHA-256 hexadecimal hash\n"
        "    Start_Time           DATETIME2(3) NOT NULL,\n"
        "    Completion_Time      DATETIME2(3) NULL,\n"
        "    Rows_Loaded          BIGINT NOT NULL DEFAULT 0,\n"
        "    Load_Status          VARCHAR(20) NOT NULL,              -- 'SUCCESS', 'FAILED', 'IN_PROGRESS'\n"
        "    Error_Message        NVARCHAR(MAX) NULL,\n"
        "    Created_At           DATETIME2(3) NOT NULL DEFAULT SYSUTCDATETIME()\n"
        ");\n"
        "CREATE NONCLUSTERED INDEX IX_CMM_Load_Audit_File_Hash ON dbo.CMM_Load_Audit(File_Hash, Load_Status);\n"
        "CREATE NONCLUSTERED INDEX IX_CMM_Load_Audit_Batch_ID ON dbo.CMM_Load_Audit(Batch_ID);"
    )

    doc.add_heading("4.2 Raw Ingestion Table: dbo.Bronze_CMM", level=2)
    doc.add_paragraph(
        "The Bronze table contains 6 pipeline metadata fields followed by 19 raw metrology measurement fields:"
    )

    bronze_headers = ["Field Category", "Column Name", "Data Type", "Description / Content"]
    bronze_widths = [1.5, 2.0, 1.2, 1.8]
    bronze_data = [
        ("Metadata", "Bronze_Row_ID", "BIGINT IDENTITY(1,1)", "Clustered Primary Key"),
        ("Metadata", "Batch_ID", "NVARCHAR(100)", "Pipeline execution batch identifier"),
        ("Metadata", "Source_File_Name", "NVARCHAR(500)", "Filename of the source CSV report"),
        ("Metadata", "Source_Email_ID", "NVARCHAR(255)", "RFC 822 Email Message-ID or folder tag"),
        ("Metadata", "Source_Email_Subject", "NVARCHAR(500)", "Subject line of originating email"),
        ("Metadata", "Ingested_At", "DATETIME2(3)", "UTC ingestion timestamp"),
        ("Measurement", "Inspection_ID", "NVARCHAR(100)", "Unique inspection / run code"),
        ("Measurement", "Characteristic_ID", "NVARCHAR(100)", "Feature / dimension identifier (e.g. D1, CIR1)"),
        ("Measurement", "Measurement_Type", "NVARCHAR(100)", "Dimension type (Diameter, Position, Distance)"),
        ("Measurement", "Nominal", "NVARCHAR(100)", "Design nominal CAD value"),
        ("Measurement", "Actual", "NVARCHAR(100)", "Physical value measured by CMM probe"),
        ("Measurement", "Deviation_Actual_Minus_Nominal", "NVARCHAR(100)", "Computed deviation (Actual - Nominal)"),
        ("Measurement", "Lower_Spec_Limit", "NVARCHAR(100)", "Engineering Lower Specification Limit (LSL)"),
        ("Measurement", "Upper_Spec_Limit", "NVARCHAR(100)", "Engineering Upper Specification Limit (USL)"),
        ("Measurement", "Lower_Tolerance_From_Nominal", "NVARCHAR(100)", "Lower allowable tolerance delta"),
        ("Measurement", "Upper_Tolerance_From_Nominal", "NVARCHAR(100)", "Upper allowable tolerance delta"),
        ("Measurement", "Source_Tolerance_Column_1", "NVARCHAR(255)", "Auxiliary tolerance descriptor 1"),
        ("Measurement", "Source_Tolerance_Column_2", "NVARCHAR(255)", "Auxiliary tolerance descriptor 2"),
        ("Measurement", "Tolerance_Width", "NVARCHAR(100)", "Total tolerance band (USL - LSL)"),
        ("Measurement", "Margin_From_Lower_Limit", "NVARCHAR(100)", "Distance from Actual to LSL"),
        ("Measurement", "Margin_To_Upper_Limit", "NVARCHAR(100)", "Distance from Actual to USL"),
        ("Measurement", "Outside_Tolerance_Amount", "NVARCHAR(100)", "Out-of-spec quantity if non-conforming"),
        ("Measurement", "Tolerance_Utilization_Pct", "NVARCHAR(100)", "Percentage of tolerance band consumed"),
        ("Measurement", "Status", "NVARCHAR(50)", "Feature inspection status (Pass, Fail, Warning)"),
        ("Measurement", "Limit_Result", "NVARCHAR(50)", "Conformance result (In-Limit, Over, Under)")
    ]

    t_brz = doc.add_table(rows=len(bronze_data) + 1, cols=4)
    format_table_headers(t_brz, bronze_widths, bronze_headers)
    populate_table_rows(t_brz, bronze_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # =========================================================================
    # SECTION 5: DATA INTEGRITY & DEDUPLICATION ALGORITHMS
    # =========================================================================
    h5 = doc.add_heading("5. Data Integrity, Validation & Deduplication", level=1)
    h5.paragraph_format.space_before = Pt(14)
    h5.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The pipeline employs a defense-in-depth approach to ensure only valid, non-corrupt, non-duplicate files enter the database:"
    )

    doc.add_paragraph(
        "1. Multi-Encoding Auto-Resolution:\n"
        "   CMM software outputs files across various Windows character sets. The parser tests encodings in sequential order:\n"
        "   • utf-8-sig: Auto-detects and strips Byte Order Marks (BOM \\ufeff).\n"
        "   • utf-8: Standard UTF-8 decoding.\n"
        "   • cp1252 / latin1: Windows Western European fallback to prevent decoding exceptions.\n\n"
        "2. Cryptographic Content Hashing (SHA-256):\n"
        "   Instead of relying on filenames (which can be renamed or timestamped), the system streams file bytes through "
        "hashlib.sha256 in 64 KB chunks. Before inserting, it executes a fast indexed query against dbo.CMM_Load_Audit:\n"
        "   SELECT TOP 1 Batch_ID FROM dbo.CMM_Load_Audit WHERE File_Hash = ? AND Load_Status = 'SUCCESS';\n"
        "   If found, the file is logged as a duplicate and skipped without writing duplicate rows to Bronze.\n\n"
        "3. Atomic Transaction Management:\n"
        "   The insert into dbo.Bronze_CMM and the status update in dbo.CMM_Load_Audit occur within a single database transaction:\n"
        "   • If any row fails validation, type checking, or database constraints, conn.rollback() triggers immediately.\n"
        "   • The failure reason is recorded in dbo.CMM_Load_Audit with Load_Status = 'FAILED'. No orphaned rows remain in Bronze.\n\n"
        "4. Filename & Path Traversal Sanitization:\n"
        "   Incoming filenames are scrubbed with regex re.sub(r'[<>:\"/\\\\|?*\\x00-\\x1f]', '_', clean_name) and stripped of "
        "relative directory paths (../) to prevent directory traversal vulnerabilities."
    )

    # =========================================================================
    # SECTION 6: EXECUTION MODES & OPERATIONAL RUNBOOK
    # =========================================================================
    h6 = doc.add_heading("6. Operational Runbook & Execution Modes", level=1)
    h6.paragraph_format.space_before = Pt(14)
    h6.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "The application provides flexible execution modes via main.py and accompanying Windows batch scripts:"
    )

    run_headers = ["Mode / Target", "Command / Script", "Behavior & Typical Use Case"]
    run_widths = [1.8, 2.0, 2.7]
    run_data = [
        ("Diagnostic Check", "python main.py --test\n(run_test.bat)", "Validates SQL Server connection, verifies tables exist, checks active driver, and tests mailbox credentials."),
        ("Single Execution", "python main.py --once\n(run_once.bat)", "Performs a single complete scan, ingests new files, triggers ETL, and exits. Ideal for Windows Task Scheduler."),
        ("Continuous Daemon", "python main.py --continuous\n(run_continuous.bat)", "Runs an uninterrupted background daemon loop polling the ingestion source every N seconds (default: 60s)."),
        ("Single File Load", "python main.py --file <path>", "Directly parses, validates, and loads a single CSV file manually for ad-hoc or recovery operations."),
        ("Folder Bulk Load", "python main.py --folder <path>", "Iterates through an entire folder of historical CSV files, validating and loading all un-ingested files."),
        ("Downstream ETL", "python main.py --trigger-etl", "Manually executes the stored procedure dbo.usp_Run_CMM_ETL to refresh downstream Silver and Gold tables.")
    ]

    t_run = doc.add_table(rows=len(run_data) + 1, cols=3)
    format_table_headers(t_run, run_widths, run_headers)
    populate_table_rows(t_run, run_data)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    doc.add_heading("6.1 Windows Task Scheduler Deployment", level=2)
    doc.add_paragraph(
        "For unattended server production, the included setup_windows_task.ps1 script automates registration in Windows Task Scheduler:\n"
        "1. Opens PowerShell as Administrator.\n"
        "2. Executes: powershell -ExecutionPolicy Bypass -File setup_windows_task.ps1\n"
        "3. Registers task AutoEmailCSVDownloader executing run_once.bat every 15 minutes indefinitely, with automatic restart upon failure."
    )

    # =========================================================================
    # SECTION 7: CONFIGURATION REFERENCE (.ENV)
    # =========================================================================
    h7 = doc.add_heading("7. Configuration Reference (.env)", level=1)
    h7.paragraph_format.space_before = Pt(14)
    h7.paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "All environment-specific credentials and switches are maintained in .env (or .env.example template):"
    )

    add_code_block(doc,
        "# ==============================================================================\n"
        "# SQL SERVER SETTINGS\n"
        "# ==============================================================================\n"
        "SQL_SERVER=DESKTOP-52D9VCD              # Hostname, IP, or NetBIOS name\n"
        "SQL_DATABASE=CMM                        # Target database\n"
        "SQL_PORT=1433                           # Default SQL Server port\n"
        "SQL_AUTH_TYPE=WINDOWS                   # 'WINDOWS' or 'SQL'\n"
        "SQL_USERNAME=                           # Required if SQL_AUTH_TYPE=SQL\n"
        "SQL_PASSWORD=                           # Required if SQL_AUTH_TYPE=SQL\n"
        "ODBC_DRIVER=ODBC Driver 18 for SQL Server\n"
        "SQL_TRUST_SERVER_CERTIFICATE=True       # Required for self-signed certificates\n\n"
        "# ==============================================================================\n"
        "# INGESTION SOURCE SETTINGS\n"
        "# ==============================================================================\n"
        "INGESTION_SOURCE=IMAP                   # FOLDER, OUTLOOK_LOCAL, GRAPH_API, IMAP\n"
        "WATCH_FOLDER=./downloads                # Monitored directory for FOLDER mode\n"
        "SAVE_FOLDER=./downloads                 # Target extraction directory\n"
        "PROCESSED_FOLDER=./processed            # Archive directory for completed files\n"
        "POLL_INTERVAL_SECONDS=60                # Daemon polling frequency\n"
        "BATCH_SIZE=1000                         # Maximum bulk insert batch size\n"
        "AUTO_TRIGGER_DOWNSTREAM_ETL=True        # Auto-execute dbo.usp_Run_CMM_ETL\n\n"
        "# ==============================================================================\n"
        "# EMAIL FILTERING & IMAP CREDENTIALS\n"
        "# ==============================================================================\n"
        "IMAP_SERVER=imap.gmail.com              # outlook.office365.com or imap.gmail.com\n"
        "IMAP_PORT=993                           # TLS/SSL IMAP Port\n"
        "EMAIL_ADDRESS=ayushpatil03050@gmail.com # Monitored inbox\n"
        "EMAIL_PASSWORD=igml dtof edpy poys      # 16-character App Password\n"
        "TARGET_SENDER=DaheeAttar@outlook.com    # Filter: Only download from this sender\n"
        "SUBJECT_KEYWORD=                        # Filter: Optional keyword in subject\n"
        "MARK_AS_SEEN=True                       # Mark as read after download\n"
        "APPEND_TIMESTAMP=True                   # Prevent filename collisions on disk"
    )

    add_callout(doc, "Security Notice", 
                "Never commit active production passwords or credentials to version control repositories. Keep .env listed in .gitignore at all times.", 
                icon="⚠️")

    # Save document
    doc.save(str(output_path))
    print(f"[SUCCESS] Word document generated at: {output_path}")


if __name__ == "__main__":
    out_file = Path(r"c:\Users\Ayush\OneDrive - D Y Patil Education Society\Desktop\CMM Quality Report Automation\CMM_Quality_Report_Automation_Documentation.docx")
    build_documentation_docx(out_file)

    # Also make a copy inside inner project folder for convenience
    inner_file = Path(r"c:\Users\Ayush\OneDrive - D Y Patil Education Society\Desktop\CMM Quality Report Automation\CMM Quality Report Automation\CMM_Quality_Report_Automation_Documentation.docx")
    build_documentation_docx(inner_file)
