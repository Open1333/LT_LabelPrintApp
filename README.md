# LT_LabelPrintApp — SAP Production Order Label Generator

A C# .NET Windows Forms application that automates SAP Production Order PDF extraction, Outlook OMS email downloading, ZPL label generation, silent Zebra/A4 printing, and multi-PC print analytics.

## Key Features

- **Coordinate-Aware PDF Parsing (`PDFOrderExtractor`)**: Extracts order, material, customer, and dimension fields via `UglyToad.PdfPig` with auto-detection for 6 templates (`B.GUIDE RAIL CS`, `B.GUIDE RAIL NRII`, `BALL GUIDE`, `BALL SCREW ASSEMB.`, `MINI GUI.RAIL NRII`, `MINIATURE RAIL SET`). Supports multi-line `SO Text` / `Prod. Order Text`, `Part No.:` extraction, `JOB:` delimiters, and `MIT` customer overrides.
- **ZPL Generation & Printing (`ZPLGenerator`, `PrinterService`)**: Populates `.prn`/`.txt` Zebra templates, previews labels via the Labelary API, prints raw ZPL via `winspool.Drv`, and prints A4 PDFs silently via `PdfiumViewer`.
- **Excel Lookups (`ExcelLookupService`)**: Resolves FD Month codes, Customer Short Codes (exact-first matching), and Production Order Release Dates using embedded `Month FD.xlsx`, `Company_Name_Short_Format.xlsx`, and SAP export sheets via `ClosedXML`.
- **Role-Based Modes (`MainForm`)**:
  - **Operator Mode**: Numeric-only Production Order search & barcode-scan filtering with live `FileSystemWatcher` refresh, USB scanner health monitor (`UsbScannerMonitor`), editable label preview, ZebraDesigner `.nlbl` launcher, and one-click Outlook bug reporting.
  - **Admin Mode** *(password-protected with idle auto-logout)*:
    - **Batch SAP CO03 → OMS (`SAPBatchProcessor`)**: Reads orders from Excel/CSV and automates SAP GUI printing with a floating progress HUD and global `Q` emergency stop.
    - **Outlook OMS Auto-Saver (`OutlookGraphHelper` / Classic Outlook)**: Polls a configured Outlook folder (e.g., `SAP OMS Prints`) and saves/renames PDF attachments by Production Order number.
    - **Analytics & Savings (`PrintAnalyticsService`)**: Merges monthly per-PC `.jsonl` logs (`prints_{MachineName}_{MMM-yyyy}.jsonl`) from the shared network folder, deduplicates by `ProdOrder` to calculate time saved (`70s` per unique order), and provides an interactive Daily/Monthly bar chart (`dd/MMM/yy`), searchable print history (`dd-MM-yyyy HH:mm:ss`), and CSV export.
- **Deployment & Reliability (`Program`, `MainForm`)**: ClickOnce network auto-update check (automatically skipped when debugging) and global crash logging to `%LocalAppData%\RickyLabelPrintApp\crash.log`.

## Prerequisites

- Windows OS with .NET 8 Desktop Runtime / Visual Studio 2022
- Zebra Printer (configured in Windows) & ZebraDesigner (optional, for `.nlbl` editing)
- SAP GUI & Microsoft Outlook (Classic or New Outlook via Graph) for Admin batch/auto-saver features

## Setup & Configuration

1. Open the solution in Visual Studio and restore NuGet packages (`UglyToad.PdfPig`, `ClosedXML`, `PdfiumViewer`).
2. Configure printer names, PDF save folder, and Outlook folder settings in the app settings (`ConfigManager`).
3. Ensure Zebra `.prn`/`.txt` templates are placed in the configured template directory and `.nlbl` files are marked as `Embedded Resource`.

## Usage

- **Operators**: Scan or type a numeric Production Order number, verify the Labelary preview, and print to Zebra or A4.
- **Admins**: Unlock Admin Mode to run a batch `CO03` Excel/CSV job (press `Q` anytime to abort), auto-download OMS PDFs from Outlook, or review multi-PC savings in **Analytics & Savings**.
