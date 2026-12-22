# Project Understanding & Technical Architecture
## CMM Quality Report Automation Pipeline

---

## 1. Project Overview & Objectives

The **CMM Quality Report Automation** system is an enterprise-grade data ingestion and ETL orchestration engine developed in Python. It automates the extraction, validation, deduplication, and transactional loading of Coordinate Measuring Machine (CMM) quality inspection reports (CSV format) directly into **Microsoft SQL Server**.

### Core Problem Solved
In manufacturing and metrology environments, CMM inspection machines (e.g., WENZEL, ZEISS) output detailed geometric tolerance and dimension reports. Historically, these files were manually downloaded from email inboxes or shared network drives, hand-checked, and manually imported into databases—introducing human error, missed batches, duplicate data entry, and latency in quality feedback loops.

This project completely automates the pipeline:
1. **Automated Monitoring:** Continuously listens for incoming CMM CSV files via 4 configurable ingestion channels (IMAP, Outlook Desktop COM, Microsoft Graph API, or Local/Network Folder Watch).
2. **Filtering & Extraction:** Filters messages by specific sender addresses and subject keywords, extracts CSV attachments, decodes MIME headers, and sanitizes filenames.
3. **Multi-layer Deduplication:** Employs SHA-256 file content hashing and email RFC 822 `Message-ID` tracking to guarantee idempotent, zero-duplicate processing.
4. **Encoding & Schema Validation:** Auto-resolves character encodings (UTF-8, UTF-8 BOM, CP1252, Latin1) and verifies the 19 standard CMM metrology columns.
5. **Transactional Bronze Loading:** Loads raw records atomically into `dbo.Bronze_CMM` in SQL Server with full ACID guarantees and rollback on failure.
6. **Audit Trail & Downstream Trigger:** Records batch metrics in `dbo.CMM_Load_Audit` and triggers downstream ETL stored procedures (`dbo.usp_Run_CMM_ETL`) to promote data into staging (`STG`) and landing/reporting (`LND`) layers.

---

## 2. Technology Stack & Component Specifications

| Layer / Domain | Technology / Package | Detected / Target Version | Operational Details & Rationale |
|---|---|---|---|
| **Runtime Environment** | **Python (CPython)** | `3.15.0` (Active virtual environment)<br>*(Compatible with 3.8+ up to 3.15)* | Standard 64-bit Python runtime executing within a managed `.venv` virtual environment. Compatible with Windows 10/11/Server. |
| **Database Server** | **Microsoft SQL Server** | `SQL Server 2025 (RTM) - 17.0.1000.7 (X64)` | Host instance `DESKTOP-52D9VCD`, port `1433`. Host database `CMM`. Supports Windows Authentication (`Trusted_Connection=yes`) and SQL Authentication. |
| **Primary DB Driver** | **pyodbc** | `>= 5.0.0` | High-performance ODBC bridge utilizing `ODBC Driver 18 for SQL Server` with `fast_executemany = True` for bulk record insertion. |
| **Secondary DB Driver** | **pymssql** | `>= 2.3.0` | FreeTDS-based DB-API driver acting as an immediate failover when ODBC drivers are unavailable or misconfigured. |
| **Fallback DB Driver** | **adodbapi (pywin32)** | `>= 306` | OLE DB provider bridge (`MSOLEDBSQL` / `SQLOLEDB`) for native Windows COM-based database access. |
| **Email Protocol (IMAP)** | **Python `imaplib` & `email`** | Standard Library (`3.15.0`) | Connects over TLS/SSL (TCP Port 993) to `imap.gmail.com` or `outlook.office365.com`. Uses RFC 822 MIME parser and App Passwords for 2FA bypass. |
| **Local Desktop Mail (COM)**| **pywin32 (win32com)** | `>= 306` | MAPI COM automation (`Outlook.Application`) interacting directly with the local Outlook desktop client. |
| **Cloud API Mail (O365)** | **MSAL (`msal`)** | `>= 1.26.0` | Microsoft Authentication Library for Entra ID (Azure AD) OAuth 2.0 client credential token acquisition. |
| **HTTP Client (Graph API)** | **Requests (`requests`)** | `>= 2.31.0` | REST client used to invoke Microsoft Graph API v1.0 endpoints (`/users/{id}/mailFolders/inbox/messages`). |
| **Environment Config** | **python-dotenv** | `>= 1.0.0` | Loads environment configurations from `.env` files with a graceful manual fallback parser if dotenv is uninstalled. |
| **Deduplication Engine** | **hashlib (`sha256`)** | Standard Library (`3.15.0`) | Computes 64-character SHA-256 hashes in 64 KB streaming buffers to detect duplicate files regardless of filename. |
| **File & Path Management** | **pathlib**, **shutil**, **os** | Standard Library (`3.15.0`) | Cross-platform and Windows path handling, illegal character sanitization (`[<>:"/\\|?*]`), and atomic file archival. |
| **Data Parsing & CSV** | **csv**, **io** | Standard Library (`3.15.0`) | Standard RFC 4180 CSV reader supporting BOM detection (`\ufeff`) and streaming memory buffers. |
| **Logging & Auditing** | **logging**, `RotatingFileHandler` | Standard Library (`3.15.0`) | Dual-stream logging (Console stdout + UTF-8 rotating log file `cmm_ingestion.log`, 5 MB max size, 5 backup cycles). |
| **CLI & Argument Parsing** | **argparse** | Standard Library (`3.15.0`) | Command-line interface providing execution switches: `--once`, `--continuous`, `--test`, `--file`, `--folder`, `--trigger-etl`. |
| **Operating System** | **Microsoft Windows** | Windows 11 / Windows 10 (X64) | Target production OS leveraging Windows Task Scheduler and PowerShell 5.1+. |
| **Shell & Execution** | **Windows Batch (`.bat`) & PowerShell (`.ps1`)** | PowerShell 5.1+ / CMD | Root wrapper scripts (`run_continuous.bat`, `run_once.bat`, `run_test.bat`) and task scheduler installer (`setup_windows_task.ps1`). |
| **Documentation Generator** | **python-docx** | `>= 0.8.11` | Generates formatted Microsoft Word `.docx` handover and technical documentation programmatically. |

---

## 3. High-Level Architecture & Data Flow

```text
+---------------------------------------------------------------------------------------------------+
|                                      INGESTION SOURCES                                            |
|                                                                                                   |
|  [IMAP SSL (Port 993)]       [Outlook Desktop COM]     [MS Graph API (OAuth2)]   [Folder Watch]   |
|   (Gmail / Office 365)          (pywin32 MAPI)          (Azure AD App Secret)   (./downloads/*.csv)
+---------------------------------------------------------------------------------------------------+
                                                  │
                                                  ▼
+---------------------------------------------------------------------------------------------------+
|                                  EMAIL INGESTION & FILTERING                                      |
|                                                                                                   |
|  • Sender Email Filter (TARGET_SENDER)                                                            |
|  • Subject Keyword Filter (SUBJECT_KEYWORD)                                                       |
|  • Filename Sanitization & Path Traversal Guard                                                   |
|  • Attachment Extraction into temporary staging (./downloads)                                     |
+---------------------------------------------------------------------------------------------------+
                                                  │
                                                  ▼
+---------------------------------------------------------------------------------------------------+
|                                  VALIDATION & DEDUPLICATION                                       |
|                                                                                                   |
|  1. Encoding Resolution: utf-8-sig -> utf-8 -> cp1252 -> latin1                                    |
|  2. SHA-256 Checksum Calculation (File content level)                                             |
|  3. Deduplication Check against dbo.CMM_Load_Audit (File Hash + Email Message ID)                 |
|  4. CMM Schema Verification (Exact 19 metrology columns)                                          |
+---------------------------------------------------------------------------------------------------+
                                                  │
                                    ┌─────────────┴─────────────┐
                                    │ Valid & Non-Duplicate     │ Failed or Duplicate
                                    ▼                           ▼
+-------------------------------------------------------+  +----------------------------------------+
|             TRANSACTIONAL BRONZE INSERT               |  |              AUDIT LOGGING             |
|                                                       |  |                                        |
|  BEGIN TRANSACTION                                    |  |  • Record FAILED or DUPLICATE in       |
|    1. INSERT INTO dbo.CMM_Load_Audit ('IN_PROGRESS')  |  |    dbo.CMM_Load_Audit                  |
|    2. executemany INTO dbo.Bronze_CMM (Raw strings)   |  |  • Skip Bronze insert                  |
|    3. UPDATE dbo.CMM_Load_Audit ('SUCCESS')           |  |  • Log error to cmm_ingestion.log      |
|  COMMIT TRANSACTION                                   |  |  • Mark message as processed           |
+-------------------------------------------------------+  +----------------------------------------+
                                    │
                                    ▼
+---------------------------------------------------------------------------------------------------+
|                              DOWNSTREAM ETL TRIGGER & CLEANUP                                     |
|                                                                                                   |
|  • If AUTO_TRIGGER_DOWNSTREAM_ETL=True:                                                           |
|      EXEC dbo.usp_Run_CMM_ETL @BatchID = 'BATCH_YYYYMMDD_HHMMSS_xxxxxx'                           |
|      (Bronze -> Staging [STG] -> Landing [LND])                                                   |
|  • Mark Email as Read (\Seen flag) or Archive file to ./processed/ folder                         |
+---------------------------------------------------------------------------------------------------+
```

---

## 4. Key Files & Directory Structure

```text
CMM Quality Report Automation/
├── .venv/                                      # Python 3.15 virtual environment
├── .vscode/
│   └── settings.json                          # VS Code configuration (useEnvFile: true)
├── run_continuous.bat                          # Root launcher: Continuous polling daemon
├── run_once.bat                                # Root launcher: Single execution (Task Scheduler)
├── run_test.bat                                # Root launcher: Diagnostic connectivity test
└── CMM Quality Report Automation/              # Primary application folder
    ├── .env                                    # Private configuration (Active credentials & settings)
    ├── .env.example                            # Configuration template and documentation
    ├── config.py                               # Dataclass-based configuration loader & validator
    ├── csv_validator.py                        # CSV encoding detector, SHA-256 hasher, column validator
    ├── db_manager.py                           # Database manager (pyodbc/pymssql/adodbapi fallback, transactions)
    ├── email_ingestion.py                      # Multi-source ingestion clients (Folder, Outlook, Graph, IMAP)
    ├── email_downloader.py                     # Standalone IMAP downloader with JSON history tracking
    ├── gmail_csv_downloader.py                 # Dedicated Gmail downloader utility
    ├── pipeline.py                             # End-to-end pipeline orchestrator
    ├── main.py                                 # Main CLI entry point
    ├── requirements.txt                        # Python package dependencies
    ├── setup_bronze_and_audit.sql              # SQL DDL script for dbo.Bronze_CMM & dbo.CMM_Load_Audit
    ├── share_sql_server_with_team.sql          # SQL security script to grant team permissions
    ├── setup_windows_task.ps1                  # PowerShell script to register 15-minute scheduled task
    ├── generate_handover_docx.py               # Script generating Word (.docx) technical specification
    ├── downloads/                              # Active download directory for extracted CSVs
    ├── processed/                              # Archive directory for completed CSV files
    ├── logs/
    │   └── cmm_ingestion.log                   # Primary rotating application log
    └── processed_history.json                  # Local JSON deduplication ledger
```

---

## 5. Database Schema & Data Models

### 1. `dbo.CMM_Load_Audit` (Audit & Deduplication Ledger)
Tracks every file processing attempt with cryptographic verification.
- `Audit_ID` (`BIGINT IDENTITY(1,1) PRIMARY KEY`)
- `Batch_ID` (`NVARCHAR(100) NOT NULL`): Unique batch string, e.g., `BATCH_20261018_203539_781889`
- `Email_Message_ID` (`NVARCHAR(255) NULL`): RFC 822 Email Message-ID
- `Attachment_File_Name` (`NVARCHAR(500) NOT NULL`): Filename of attachment
- `File_Hash` (`CHAR(64) NOT NULL`): SHA-256 hash of file content
- `Start_Time` / `Completion_Time` (`DATETIME2(3)`): Ingestion timing benchmarks
- `Rows_Loaded` (`BIGINT NOT NULL`): Row count loaded into Bronze table
- `Load_Status` (`VARCHAR(20) NOT NULL`): `'IN_PROGRESS'`, `'SUCCESS'`, or `'FAILED'`
- `Error_Message` (`NVARCHAR(MAX) NULL`): Full exception stack trace if failed
- `Created_At` (`DATETIME2(3)`): UTC system timestamp

### 2. `dbo.Bronze_CMM` (Raw Ingestion Layer)
Stores original uncoerced data as string values to ensure zero data truncation or conversion corruption.
- **Metadata Columns (6):** `Bronze_Row_ID`, `Batch_ID`, `Source_File_Name`, `Source_Email_ID`, `Source_Email_Subject`, `Ingested_At`.
- **19 CMM Inspection Columns (Raw `NVARCHAR`):**
  1. `Inspection_ID`
  2. `Characteristic_ID`
  3. `Measurement_Type`
  4. `Nominal`
  5. `Actual`
  6. `Deviation_Actual_Minus_Nominal`
  7. `Lower_Spec_Limit`
  8. `Upper_Spec_Limit`
  9. `Lower_Tolerance_From_Nominal`
  10. `Upper_Tolerance_From_Nominal`
  11. `Source_Tolerance_Column_1`
  12. `Source_Tolerance_Column_2`
  13. `Tolerance_Width`
  14. `Margin_From_Lower_Limit`
  15. `Margin_To_Upper_Limit`
  16. `Outside_Tolerance_Amount`
  17. `Tolerance_Utilization_Pct`
  18. `Status`
  19. `Limit_Result`

---

## 6. Execution Modes & CLI Reference

```powershell
# 1. Run diagnostic connection test (Verifies SQL Server, tables, and email/folder access)
python main.py --test

# 2. Run a single ingestion cycle and exit (Built for Windows Task Scheduler)
python main.py --once

# 3. Run continuous background monitoring daemon (Polls every N seconds configured in .env)
python main.py --continuous

# 4. Ingest a specific single CSV file manually
python main.py --file "C:\path\to\report.csv"

# 5. Ingest all CSV files in a specific directory
python main.py --folder "C:\path\to\reports_folder"

# 6. Manually execute downstream ETL stored procedure
python main.py --trigger-etl
```
