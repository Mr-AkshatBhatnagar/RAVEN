# Workflow Guide

## Overview

RAVEN automates the process of turning raw vulnerability scan CSVs into presentation-ready reports. The pipeline works in 4 stages:

```
sample.csv → enriched_output.csv → Template_updatedSheet.xlsm → exported_images/ → Final.pptx
```

## Step-by-Step

### 1. Get Your Input CSV

Export a vulnerability scan report from your scanner (e.g., Qualys VMDR) as a CSV file. The file should contain at minimum these columns:

- IP, DNS, NetBIOS
- QID, Title, Vuln Status, Severity
- First Detected, Last Detected, Date Last Fixed
- Associated Tags

Save it as `sample.csv` in the pipeline folder (BW/ or MSR/).

**Automated option:** Use the `GenerateReports.ps1` PowerShell script to pull reports directly from the scanner API. Configure credentials in `.env` first.

### 2. Run the Python Pipeline

```bash
python BW/MTI_BW.py
```

This runs 4 steps automatically:
1. **Enrich**: Adds calculated columns (Age, Week, MTTR, SLA, etc.)
2. **Excel Insert**: Places data into the template workbook
3. **Export Images**: Opens Excel, refreshes pivots, exports charts as PNGs
4. **Build PPTX**: Places images into the PowerPoint template

### 3. Prepare Templates (First Time Only)

#### Excel Template (.xlsm)

1. Create a new Excel workbook
2. Add a sheet named `enriched_output` (this is where data gets inserted)
3. Create pivot tables and charts on a sheet named `Graphs`
4. Add VBA macro (Alt+F11 → ThisWorkbook):
   ```vba
   Private Sub Workbook_Open()
       Me.RefreshAll
   End Sub
   ```
5. Save as macro-enabled workbook (.xlsm)

#### PowerPoint Template (.pptx)

1. Create slides with your branding/headers
2. Leave space where charts will be inserted
3. Note the positions (in inches) where you want each image
4. Update the `positions` dictionary in the Python script

### 4. Customize Image Placement

In the Python script, update these dictionaries to match your templates:

```python
# Which image goes on which slide (0-based index)
image_to_slide = {
    "chart_1": 1,    # Slide 2
    "pivot_2": 2,    # Slide 3
}

# Position and size in inches
positions = {
    "chart_1": {"left": 0.0, "top": 1.66, "width": 5.18, "height": 2.67},
    "pivot_2": {"left": 0.91, "top": 2.61, "width": 11.52, "height": 3.43},
}
```

## Ticketing Workflow

The `Ticketing/MonthlyTicketing.ps1` script combines report pulling, CSV formatting, and email sending into a single automated workflow. Schedule it with Windows Task Scheduler using `TaskScheduler.bat`.

## Tips

- Excel must be installed and accessible (xlwings uses COM automation)
- Close any open Excel instances before running the pipeline
- If chart export fails, try increasing the `time.sleep()` values
- The script dynamically detects all charts and pivot tables, so adding new ones to your template "just works"
