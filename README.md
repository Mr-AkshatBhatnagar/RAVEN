# RAVEN - Report Automation for Vulnerability ENrichment

A Python-based automation tool that takes vulnerability scan report CSVs (e.g., from Qualys VMDR), enriches the data with calculated fields (age, SLA, MTTR, severity levels), generates Excel pivot tables and charts, and assembles a final PowerPoint presentation — all in one pipeline.

## Features

- **CSV Enrichment**: Adds calculated columns like Age, Week classification, Severity Level, SLA status, MTTR, and Environment tags
- **Excel Integration**: Inserts enriched data into a macro-enabled Excel template that auto-refreshes pivot tables and charts
- **Chart Export**: Programmatically exports charts and pivot tables as PNG images using xlwings
- **PowerPoint Generation**: Places exported images into a branded PPTX template at precise positions
- **Report Pulling** (optional): PowerShell scripts to pull reports from a vulnerability scanner API

## Project Structure

```
RAVEN/
├── README.md
├── requirements.txt
├── config.example.env          # Example environment config (copy to .env)
├── BW/                         # Bi-Weekly report pipeline
│   ├── MTI_BW.py              # Main orchestrator (runs all steps)
│   ├── GenerateReports.ps1    # PowerShell: pull report from scanner API
│   ├── sample.csv             # Place your input CSV here
│   ├── BWTemplate.xlsm        # Excel template with pivot tables
│   ├── BWTemplate.pptx        # PowerPoint template
│   └── exported_images/       # Auto-generated chart images
├── MSR/                        # Monthly Security Review pipeline
│   ├── MTI_MSR.py             # Main orchestrator
│   ├── GenerateReports.ps1    # PowerShell: pull report from scanner API
│   ├── MSRTemplate.xlsm       # Excel template
│   └── MSRTemplate.pptx       # PowerPoint template
├── Ticketing/                  # Monthly ticketing workflow
│   ├── MonthlyTicketing.ps1   # Pull report + format + send email
│   └── TaskScheduler.bat      # Windows Task Scheduler launcher
└── docs/
    └── workflow.md            # Step-by-step usage guide
```

## Prerequisites

- Python 3.9+
- Microsoft Excel (for xlwings chart export)
- Microsoft Outlook (for email automation, optional)

## Installation

```bash
pip install -r requirements.txt
```

## Quick Start

1. Place your vulnerability scan CSV as `sample.csv` in the appropriate folder (`BW/` or `MSR/`)
2. Ensure your Excel template (`.xlsm`) and PowerPoint template (`.pptx`) are in the same folder
3. Run the pipeline:

```bash
python BW/MTI_BW.py
# or
python MSR/MTI_MSR.py
```

4. Find your final presentation as `Final.pptx` in the same folder

## Configuration

Copy `config.example.env` to `.env` and fill in your scanner API credentials:

```env
SCANNER_USERNAME=your_username
SCANNER_PASSWORD=your_password
SCANNER_API_URL=https://your-scanner-api.example.com/api/2.0/fo/report/
TEMPLATE_ID=12345678
```

## CSV Input Format

The tool expects a vulnerability scan CSV with these columns:
- IP, DNS, NetBIOS, Tracking Method, OS, IP Status
- QID, Title, Vuln Status, Type, Severity
- First Detected, Last Detected, Date Last Fixed
- CVE ID, Vendor Reference, Bugtraq ID
- Associated Tags
- (and others as exported by your scanner)

## Enriched Columns Added

| Column | Description |
|--------|-------------|
| Age (days) | Days between First Detected and Last Detected |
| Week | Week 1-4 classification based on detection date |
| Month & Year | Formatted month/year of first detection |
| Severity Level | Text label (Info/Low/Medium/High/Critical) |
| Fixed past SLA | Whether fix exceeded 30-day SLA |
| MTTR (days) | Mean Time To Remediate |
| Environment | Derived from Associated Tags |

## Customization

### Excel Template
1. Create an Excel workbook with your desired pivot tables and charts on a "Graphs" sheet
2. Add VBA macro to auto-refresh on open:
```vba
Private Sub Workbook_Open()
    Me.RefreshAll
End Sub
```
3. Save as `.xlsm` and name the data sheet `enriched_output`

### PowerPoint Template
- Create slides with your branding
- Update the `positions` dictionary in the Python script to match your layout
- Image positions are specified in inches (left, top, width, height)

## License

MIT License - See [LICENSE](LICENSE) for details.

## Contributing

Contributions welcome! Please open an issue or submit a PR.
