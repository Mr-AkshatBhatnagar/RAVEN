"""
Monthly Security Review (MSR) Report Pipeline

Similar to the BW pipeline but handles a different CSV format with
additional columns (Network, CVSS scores). Also exports charts only
(no pivot table images needed for this report type).

Usage:
    python MTI_MSR.py
"""

import os
from pathlib import Path
import pandas as pd
from datetime import datetime
import shutil
import openpyxl
import xlwings as xw
import time
from pptx import Presentation
from pptx.util import Inches

# === DYNAMIC BASE FOLDER (script location) ===
base_path = Path(__file__).parent.resolve()
print(f"Running from: {base_path}")

# === PART 1: Enrich CSV ===
INPUT_FILE = base_path / "sample.csv"
OUTPUT_FILE = base_path / "enriched_output.csv"

# Remove header rows first (some scanners prepend metadata rows)
print("Checking for header rows to remove...")
with open(INPUT_FILE, 'r', encoding='utf-8') as f:
    lines = f.readlines()

header_idx = -1
for i, line in enumerate(lines):
    line_clean = line.strip().replace('"', '').replace('\t', ',')
    if line_clean.startswith("IP,DNS,NetBIOS") or line_clean.startswith("IP,Network,DNS,NetBIOS"):
        header_idx = i
        break

if header_idx > 0:
    print(f"Removing {header_idx} header rows...")
    with open(INPUT_FILE, 'w', encoding='utf-8') as f:
        f.writelines(lines[header_idx:])
    print("[OK] Header rows removed")
elif header_idx == -1:
    raise Exception("Could not find data header in CSV")

df = pd.read_csv(INPUT_FILE, encoding='utf-8', low_memory=False)

# Insert dummy column after column A (IP) - this becomes column B
df.insert(1, 'Network', '')

# Insert CVSS dummy columns after Bugtraq ID
bugtraq_idx = df.columns.get_loc('Bugtraq ID')
dummy_cols = [
    'CVSS', 'CVSS Base', 'CVSS Temporal', 'CVSS Environment',
    'CVSS3.1', 'CVSS3.1 Base', 'CVSS3.1 Temporal'
]
for i, col_name in enumerate(dummy_cols):
    df.insert(bugtraq_idx + 1 + i, col_name, '')

# Convert date columns
df['First Detected'] = pd.to_datetime(df['First Detected'], errors='coerce')
df['Last Detected'] = pd.to_datetime(df['Last Detected'], errors='coerce')
df['Date Last Fixed'] = pd.to_datetime(df['Date Last Fixed'], errors='coerce')

# Age calculation
df['Age (days)'] = (df['Last Detected'] - df['First Detected']).dt.days

# Week classification
today = datetime.today()


def classify_week(first_detected):
    if pd.isnull(first_detected):
        return ''
    delta_days = (today - first_detected).days
    if 0 <= delta_days <= 6:
        return 'Week 4'
    elif 7 <= delta_days <= 13:
        return 'Week 3'
    elif 14 <= delta_days <= 20:
        return 'Week 2'
    elif 21 <= delta_days <= 27:
        return 'Week 1'
    return ''


df['Week'] = df['First Detected'].apply(classify_week)

# Month & Year
df['Month & Year'] = df['First Detected'].dt.strftime('%B %Y')

# Severity Level
if pd.api.types.is_numeric_dtype(df['Severity']):
    severity_map = {1: 'Info', 2: 'Low', 3: 'Medium', 4: 'High', 5: 'Critical'}
    df['Severity Level'] = df['Severity'].map(severity_map)
else:
    df['Severity Level'] = df['Severity']


# SLA logic
def calculate_sla(row):
    status = str(row['Vuln Status']).strip().lower()
    age = row['Age (days)']
    if status in ['active', 'new', 'reopened']:
        return 'NA'
    elif status == 'fixed':
        return 'Yes' if age > 30 else 'No'
    return 'NA'


df['Fixed past SLA'] = df.apply(calculate_sla, axis=1)


# MTTR logic
def calculate_mttr(row):
    if pd.notnull(row['Date Last Fixed']) and pd.notnull(row['First Detected']):
        return (row['Date Last Fixed'] - row['First Detected']).days
    return 0


df['MTTR (days)'] = df.apply(calculate_mttr, axis=1)


# Environment classification
def extract_env(tag_str):
    if pd.isnull(tag_str):
        return 'Unknown'
    tags = tag_str.replace("Cloud Agent,", "").replace("Cloud Agent", "").strip()
    return tags if tags else 'Unknown'


df['Environment'] = df['Associated Tags'].apply(extract_env)

# Save enriched CSV
df.to_csv(OUTPUT_FILE, index=False)
print(f"[OK] Enriched CSV saved as '{OUTPUT_FILE}'")

# === PART 2: Insert into Excel template ===
csv_file = OUTPUT_FILE
template_file = base_path / "MSRTemplate.xlsm"
output_file = base_path / "MSRTemplate_updatedSheet.xlsm"

shutil.copy(template_file, output_file)
df = pd.read_csv(csv_file)

# Convert Month & Year back to datetime for Excel
df['Month & Year'] = pd.to_datetime(df['Month & Year'], format='%B %Y', errors='coerce')

wb = openpyxl.load_workbook(output_file, keep_vba=True)
ws = wb["enriched_output"]

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    for cell in row:
        cell.value = None

for r_idx, row in enumerate(df.values, start=2):
    for c_idx, value in enumerate(row, start=1):
        ws.cell(row=r_idx, column=c_idx, value=value)

wb.save(output_file)
print(f"[OK] New data inserted into {output_file}")
print("[NOTE] Open the file and your macro will auto-refresh the graphs.")

# === PART 3: Export charts as PNG ===
image_folder = base_path / "chart_images"
os.makedirs(image_folder, exist_ok=True)

print("\n" + "=" * 60)
print("Starting Excel export process...")
print("=" * 60)

app = xw.App(visible=True)
wb_xw = None
try:
    print(f"Opening workbook: {output_file}")
    wb_xw = app.books.open(str(output_file))
    print("Workbook opened successfully")
    time.sleep(3)

    # Export Charts
    chart_sheet = wb_xw.sheets["Graphs"]
    chart_sheet.activate()
    time.sleep(3)

    charts = chart_sheet.api.ChartObjects()
    print(f"Total charts found: {charts.Count}")

    for i in range(1, charts.Count + 1):
        max_retries = 3
        for attempt in range(max_retries):
            try:
                print(f"Exporting chart {i}...")
                chart_obj = charts.Item(i)
                chart_obj.Activate()
                time.sleep(4)
                image_path = str(image_folder / f"chart_{i}.png")
                if chart_obj.Chart.Export(image_path):
                    print(f"[OK] Exported chart {i} to {image_path}")
                    time.sleep(1)
                    break
                else:
                    if attempt < max_retries - 1:
                        print(f"[RETRY] Chart {i} export failed, retrying...")
                        time.sleep(3)
                    else:
                        print(f"[WARNING] Failed to export chart {i}")
            except Exception as e:
                if attempt < max_retries - 1:
                    print(f"[RETRY] Chart {i} failed (attempt {attempt + 1}): {str(e)}")
                    time.sleep(4)
                else:
                    print(f"[WARNING] Failed to export chart {i} after {max_retries} attempts: {str(e)}")
                    break

    print("\nClosing workbook...")
    try:
        wb_xw.save()
        time.sleep(2)
        wb_xw.close()
        print("Workbook closed successfully")
    except Exception as e:
        print(f"[WARNING] Error closing workbook: {str(e)}")

except Exception as e:
    print(f"[ERROR] Error during export: {str(e)}")
    import traceback
    traceback.print_exc()
finally:
    try:
        if wb_xw:
            wb_xw.close()
    except:
        pass
    try:
        print("Quitting Excel application...")
        app.quit()
        print("Excel quit successfully")
    except Exception as e:
        print(f"Warning: Could not quit Excel cleanly: {str(e)}")

print("[OK] Charts exported as images")

# === PART 4: Insert into PPTX ===
pptx_file = base_path / "MSRTemplate.pptx"
output_pptx_file = base_path / "final.pptx"

# Map chart number -> slide index (0-based)
# Customize for your template
chart_to_slide = {
    1: 1,  # Slide 2
    2: 2,  # Slide 3
    3: 3,  # Slide 4
    4: 4,  # Slide 5
    5: 5,  # Slide 6
    6: 6   # Slide 7
}

# Positions in inches - customize for your template
positions = {
    1: {"left": 0.0, "top": 1.73, "width": 5.2, "height": 2.6},
    2: {"left": 2.51, "top": 2.74, "width": 7.57, "height": 3.7},
    3: {"left": 2.27, "top": 2.72, "width": 8.8, "height": 4.28},
    4: {"left": 1.53, "top": 2.41, "width": 10.24, "height": 4.77},
    5: {"left": 1.53, "top": 2.41, "width": 10.24, "height": 4.77},
    6: {"left": 1.53, "top": 2.41, "width": 10.24, "height": 4.77}
}

prs = Presentation(pptx_file)
for chart_num, slide_idx in chart_to_slide.items():
    image_path = image_folder / f"chart_{chart_num}.png"
    if not image_path.exists() or image_path.stat().st_size == 0:
        continue
    if slide_idx >= len(prs.slides):
        continue
    slide = prs.slides[slide_idx]
    pos = positions[chart_num]
    slide.shapes.add_picture(
        str(image_path),
        Inches(pos["left"]),
        Inches(pos["top"]),
        width=Inches(pos["width"]),
        height=Inches(pos["height"]),
    )
    print(f"[OK] Inserted chart {chart_num} into slide {slide_idx + 1}")

prs.save(output_pptx_file)
print(f"[DONE] Final PPTX saved as {output_pptx_file}")
