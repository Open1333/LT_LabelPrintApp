# RickyLabelPrintApp — SAP Production Order Label Generator

A C# .NET Windows Forms application that automates SAP Production Order PDF extraction, Outlook OMS email downloading, ZPL label generation, and silent Zebra/A4 printing.

## Key Features
- **Coordinate-Aware PDF Parsing (`PDFOrderExtractor`)**: Extracts order, material, customer, and dimension fields via `UglyToad.PdfPig` with auto-detection for 6 templates (`B.GUIDE RAIL CS`, `B.GUIDE RAIL NRII`, `BALL GUIDE`, `BALL SCREW ASSEMB.`, `MINI GUI.RAIL NRII`, `MINIATURE RAIL SET`).
- **ZPL Generation & Printing (`ZPLGenerator`, `PrinterService`)**: Populates `.prn`/`.txt` Zebra templates, previews labels via the Labelary API, prints raw ZPL via `winspool.Drv`, and prints A4 PDFs silently via `PdfiumViewer`.
- **Excel Lookups (`ExcelLookupService`)**: Resolves FD Month codes and Customer Short Codes using embedded `Month FD.xlsx` and `Company_Name_Short_Format.xlsx` (with custom file overrides via `ClosedXML`).
- **Role-Based Modes (`MainForm`)**:
  - **Operator Mode**: Search/barcode-scan PDFs with live `FileSystemWatcher` refresh, editable label preview, ZebraDesigner `.nlbl` launcher, and one-click Outlook bug reporting.
  - **Admin Mode** *(password-protected)*:
    - **Batch SAP CO03 → OMS (`SAPBatchProcessor`)**: Reads orders from Excel/CSV and automates SAP GUI printing with a floating progress HUD and global `Q` emergency stop.
    - **Outlook OMS Auto-Saver (`SAPPrintListener`)**: Polls a configured Outlook folder (e.g., `SAP OMS Prints`) and saves/renames PDF attachments by Production Order number.

## Prerequisites
- Windows OS with .NET Desktop Runtime / Visual Studio
- Zebra Printer (configured in Windows) & ZebraDesigner (optional, for `.nlbl` editing)
- SAP GUI & Microsoft Outlook desktop client (for Admin batch/auto-saver features)

## Setup & Configuration
1. Open the solution in Visual Studio and restore NuGet packages (`UglyToad.PdfPig`, `ClosedXML`, `PdfiumViewer`).
2. Configure printer names, watched folders, and Outlook folder settings in the app settings (`ConfigManager`).
3. Ensure Zebra `.prn`/`.txt` templates are placed in the configured template directory.

## Usage
- **Operators**: Scan or search a Production Order number, verify the Labelary preview, and print to Zebra or A4.
- **Admins**: Unlock Admin Mode to start the Outlook OMS listener or run a batch `CO03` Excel/CSV job (press `Q` anytime to abort).
