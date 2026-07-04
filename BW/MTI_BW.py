"""
Bi-Weekly Vulnerability Report Pipeline

This script orchestrates the full report generation workflow:
1. Enrich the raw vulnerability scan CSV with calculated fields
2. Insert enriched data into an Excel template (with pivot tables/charts)
3. Export charts and pivot tables as PNG images
4. Insert images into a PowerPoint template

Usage:
    python MTI_BW.py

Prerequisites:
    - sample.csv in the same folder (raw vulnerability scan export)
    - BWTemplate.xlsm (Excel template with "enriched_output" sheet and "Graphs" sheet)
    - BWTemplate.pptx (PowerPoint template)
    - Microsoft Excel installed (required for xlwings)
"""

import pandas as pd
from datetime import datetime, timedelta
import openpyxl
from pathlib import Path
import shutil
import xlwings as xw
import os
import time
from pptx import Presentation
from pptx.util import Inches

# === BASE PATH ===
base_path = Path(__file__).parent.resolve()
print(f"Running from: {base_path}")


# === STEP 1: Enrich CSV ===
def enrich_csv():
    """
    Reads the raw scan CSV and adds calculated columns:
    - Age (days): time between first and last detection
    - Week: classification into Week 1-4 based on detection recency
    - Month & Year: formatted date string
    - Severity Level: text label from numeric severity
    - Fixed past SLA: whether remediation exceeded 30-day SLA
    - MTTR (days): Mean Time To Remediate
    - Environment: derived from asset tags
    """
    INPUT_FILE = base_path / "sample.csv"
    OUTPUT_FILE = base_path / "enriched_output.csv"

    df = pd.read_csv(INPUT_FILE, encoding='utf-8', low_memory=False)

    # Convert date columns
    df['First Detected'] = pd.to_datetime(df['First Detected'], errors='coerce')
    df['Last Detected'] = pd.to_datetime(df['Last Detected'], errors='coerce')
    df['Date Last Fixed'] = pd.to_datetime(df['Date Last Fixed'], errors='coerce')

    # Age
    df['Age (days)'] = (df['Last Detected'] - df['First Detected']).dt.days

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
        else:
            return ''
    df['Week'] = df['First Detected'].apply(classify_week)

    df['Month & Year'] = df['First Detected'].dt.strftime('%B %Y')

    if pd.api.types.is_numeric_dtype(df['Severity']):
        severity_map = {1: 'Info', 2: 'Low', 3: 'Medium', 4: 'High', 5: 'Critical'}
        df['Severity Level'] = df['Severity'].map(severity_map)
    else:
        df['Severity Level'] = df['Severity']

    def calculate_sla(row):
        status = str(row['Vuln Status']).strip().lower()
        age = row['Age (days)']
        if status in ['active', 'new', 'reopened']:
            return 'NA'
        elif status == 'fixed':
            return 'Yes' if age > 30 else 'No'
        else:
            return 'NA'
    df['Fixed past SLA'] = df.apply(calculate_sla, axis=1)

    def calculate_mttr(row):
        if pd.notnull(row['Date Last Fixed']) and pd.notnull(row['First Detected']):
            return (row['Date Last Fixed'] - row['First Detected']).days
        return 0
    df['MTTR (days)'] = df.apply(calculate_mttr, axis=1)

    def extract_env(tag_str):
        if pd.isnull(tag_str):
            return 'Unknown'
        # Remove common generic tags, keep environment-specific ones
        tags = tag_str.replace("Cloud Agent,", "").replace("Cloud Agent", "").strip()
        return tags if tags else 'Unknown'
    df['Environment'] = df['Associated Tags'].apply(extract_env)

    df.to_csv(OUTPUT_FILE, index=False)
    print(f"[OK] Enriched CSV saved as '{OUTPUT_FILE}'")


# === STEP 2: Insert into Excel template ===
def insert_into_excel():
    """
    Copies the Excel template and inserts enriched CSV data into the
    'enriched_output' sheet. The template's VBA macro will auto-refresh
    pivot tables when opened.
    """
    csv_file = base_path / "enriched_output.csv"
    template_file = base_path / "BWTemplate.xlsm"
    output_file = base_path / "BWTemplate_updatedSheet.xlsm"

    shutil.copy(template_file, output_file)
    df = pd.read_csv(csv_file)

    # Convert Month & Year back to datetime for Excel (with explicit format)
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


# === STEP 3: Export charts & pivots as PNG ===
def export_images():
    """
    Opens the updated Excel workbook with xlwings, exports all charts
    and pivot tables from the 'Graphs' sheet as PNG images.
    """
    excel_file = str(base_path / "BWTemplate_updatedSheet.xlsm")
    image_folder = base_path / "exported_images"
    os.makedirs(image_folder, exist_ok=True)

    app = xw.App(visible=True)
    try:
        wb = app.books.open(excel_file)

        # Export Charts
        chart_sheet = wb.sheets["Graphs"]
        chart_sheet.activate()
        time.sleep(2)

        charts = chart_sheet.api.ChartObjects()
        print(f"Total charts found: {charts.Count}")

        for i in range(1, charts.Count + 1):
            try:
                chart_obj = charts.Item(i)
                chart_obj.Activate()
                time.sleep(2)
                image_path = str(image_folder / f"chart_{i}.png")
                if chart_obj.Chart.Export(image_path):
                    print(f"[OK] Exported chart {i} to {image_path}")
                else:
                    print(f"[WARNING] Failed to export chart {i}")
            except Exception as e:
                print(f"[WARNING] Failed to export chart {i}: {str(e)}")
                continue

        # Export Pivot Tables as Images
        pivot_sheet = wb.sheets["Graphs"]
        pivot_tables = pivot_sheet.api.PivotTables()
        print(f"Total pivot tables found: {pivot_tables.Count}")

        for i in range(1, pivot_tables.Count + 1):
            pivot = pivot_tables.Item(i)
            pivot_name = pivot.Name
            export_name = f"pivot_{i}"

            # Apply descending sort for specific pivots (largest to smallest)
            if i in [2, 3]:
                try:
                    if pivot.DataFields.Count > 0:
                        data_field = pivot.DataFields.Item(1)
                        if pivot.RowFields.Count > 0:
                            row_field = pivot.RowFields.Item(1)
                            pivot.PivotFields(row_field.Name).AutoSort(2, data_field.Name)
                            print(f"[OK] Applied descending sort to {pivot_name}")
                except Exception as e:
                    print(f"[WARNING] Could not apply sort to {pivot_name}: {str(e)}")

            max_retries = 3
            for attempt in range(max_retries):
                try:
                    pivot_sheet.activate()
                    time.sleep(2)

                    table_range = pivot.TableRange1
                    start_row = table_range.Row
                    start_col = table_range.Column
                    end_row = start_row + table_range.Rows.Count - 1
                    end_col = start_col + table_range.Columns.Count - 1

                    has_column_fields = pivot.ColumnFields.Count > 0

                    if has_column_fields:
                        start_row += 1
                        if pivot.ColumnGrand and table_range.Columns.Count > 2:
                            end_col -= 1

                    if pivot.RowGrand and table_range.Rows.Count > 1:
                        end_row -= 1

                    # Limit to maximum 10 data rows (plus header)
                    max_rows = 11
                    actual_rows = end_row - start_row + 1
                    if actual_rows > max_rows:
                        end_row = start_row + max_rows - 1

                    pivot_range = pivot_sheet.range(
                        (start_row, start_col), (end_row, end_col)
                    ).api

                    pivot_range.Select()
                    time.sleep(1)
                    pivot_range.CopyPicture(Appearance=1, Format=2)
                    time.sleep(2)

                    temp_sheet = wb.sheets.add(name=f"Temp_{export_name}")
                    temp_sheet.activate()
                    time.sleep(1)
                    temp_sheet.api.Paste()
                    time.sleep(3)

                    shape = temp_sheet.api.Shapes(1)
                    chart_obj = temp_sheet.api.ChartObjects().Add(
                        0, 0, shape.Width, shape.Height
                    )
                    chart_obj.Chart.Paste()
                    time.sleep(3)

                    image_path = str(image_folder / f"{export_name}.png")
                    chart_obj.Chart.Export(image_path)

                    temp_sheet.delete()
                    print(f"[OK] Exported {pivot_name} (as {export_name}) to {image_path}")
                    break

                except Exception as e:
                    if attempt < max_retries - 1:
                        print(f"[RETRY] {pivot_name} failed (attempt {attempt + 1}), retrying...")
                        try:
                            for sheet in wb.sheets:
                                if sheet.name == f"Temp_{export_name}":
                                    sheet.delete()
                                    break
                        except:
                            pass
                        time.sleep(3)
                    else:
                        print(f"[ERROR] Failed to export {pivot_name} after {max_retries} attempts: {str(e)}")
                        try:
                            for sheet in wb.sheets:
                                if sheet.name == f"Temp_{export_name}":
                                    sheet.delete()
                                    break
                        except:
                            pass

        wb.close()
    except Exception as e:
        print(f"[WARNING] Error during export: {str(e)}")
    finally:
        try:
            app.quit()
        except:
            pass

    print("[OK] Charts & pivots exported as images")


# === STEP 4: Insert PNGs into PPTX ===
def insert_into_pptx():
    """
    Inserts exported chart/pivot images into the PowerPoint template
    at predefined positions. Customize the image_to_slide mapping and
    positions dictionary to match your template layout.
    """
    pptx_file = os.path.join(base_path, "BWTemplate.pptx")
    output_pptx_file = os.path.join(base_path, "Final.pptx")
    image_folder = os.path.join(base_path, "exported_images")

    # Map image name -> slide index (0-based)
    # Customize this for your template
    image_to_slide = {
        "chart_1": 1,      # Slide 2
        "pivot_2": 2,      # Slide 3
        "pivot_3": 3,      # Slide 4
        "pivot_4": 4,      # Slide 5 (left)
        "chart_2": 4,      # Slide 5 (right)
    }

    # Image positions in inches (left, top, width, height)
    # Customize these to match your PPTX template layout
    positions = {
        "chart_1": {"left": 0.0, "top": 1.66, "width": 5.18, "height": 2.67},
        "pivot_2": {"left": 0.91, "top": 2.61, "width": 11.52, "height": 3.43},
        "pivot_3": {"left": 1.59, "top": 2.61, "width": 9.08, "height": 3.48},
        "pivot_4": {"left": 0.44, "top": 2.96, "width": 4.32, "height": 3.02},
        "chart_2": {"left": 5.82, "top": 2.96, "width": 6.32, "height": 3.02},
    }

    prs = Presentation(pptx_file)
    for img_name, slide_idx in image_to_slide.items():
        image_path = os.path.join(image_folder, f"{img_name}.png")
        if not os.path.exists(image_path):
            print(f"[WARNING] {image_path} not found, skipping")
            continue
        pos = positions.get(img_name)
        if not pos:
            print(f"[WARNING] No position defined for {img_name}, skipping")
            continue
        slide = prs.slides[slide_idx]
        slide.shapes.add_picture(
            image_path,
            Inches(max(0, pos["left"])),
            Inches(pos["top"]),
            width=Inches(pos["width"]),
            height=Inches(pos["height"])
        )
        print(f"[OK] Inserted {img_name} into slide {slide_idx + 1}")
    prs.save(output_pptx_file)
    print(f"[DONE] Final PPTX saved as {output_pptx_file}")


# === RUN ALL STEPS ===
if __name__ == "__main__":
    enrich_csv()
    insert_into_excel()
    export_images()
    insert_into_pptx()
