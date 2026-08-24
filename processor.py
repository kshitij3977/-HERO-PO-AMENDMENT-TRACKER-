import os
import re
import shutil
import zipfile
from pathlib import Path

import fitz
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


class HeroPDFReader:
    def __init__(self, pdf_path):
        self.pdf_path = str(pdf_path)
        self.doc = None

    def open(self):
        self.doc = fitz.open(self.pdf_path)

    def close(self):
        if self.doc:
            self.doc.close()
            self.doc = None

    def get_all_fields(self):
        fields = []
        for page_no in range(len(self.doc)):
            page = self.doc.load_page(page_no)
            widgets = page.widgets()
            if widgets is None:
                continue
            for widget in widgets:
                fields.append({
                    "PDF": os.path.basename(self.pdf_path),
                    "Page": page_no + 1,
                    "Field Name": str(widget.field_name or ""),
                    "Value": str(widget.field_value or ""),
                })
        return fields


def extract_header(fields_df):
    header = {
        "PURCHASE ORDER AMENDMENT": "",
        "AMMENDMENT NO.": "",
        "APPROVAL DATE": "",
        "EFFECTIVE FROM": "",
        "VENDOR CODE": "",
        "FULL ADDRESS": "",
    }

    name = street = city = pin = ""

    for _, row in fields_df.iterrows():
        field = str(row["Field Name"])
        upper = field.upper()
        value = str(row["Value"]).strip()
        if not value:
            continue

        if "EBELN" in upper:
            header["PURCHASE ORDER AMENDMENT"] = value
        elif "EXT_AMND" in upper:
            header["AMMENDMENT NO."] = value
        elif "CPUDT" in upper:
            header["APPROVAL DATE"] = value
        elif "EFF_DT" in upper:
            header["EFFECTIVE FROM"] = value
        elif "LIFNR" in upper:
            header["VENDOR CODE"] = value
        elif "NAME1[1]" in field:
            name = value
        elif "STREET[0]" in field:
            street = value
        elif "CITY1[0]" in field:
            city = value
        elif "POST_CODE1[0]" in field:
            pin = value

    address = [x for x in (name, street, city, pin) if x]
    header["FULL ADDRESS"] = ", ".join(address)
    return header


def clean_price(value):
    if value is None:
        return ""
    value = str(value).strip()
    if not value:
        return ""
    if "/" in value:
        value = value.split("/")[0].strip()
    return value


def get_row_key(field_name):
    match = re.search(r"(.*Row\d+\[\d+\])", str(field_name))
    return match.group(1) if match else None


def extract_items(fields_df):
    rows = {}

    for _, row in fields_df.iterrows():
        field = str(row["Field Name"])
        value = str(row["Value"]).strip()
        row_key = get_row_key(field)

        if row_key is None:
            continue

        rows.setdefault(row_key, {})

        if "EBELP" in field:
            rows[row_key]["S.NO"] = value
        elif "MATNR" in field:
            rows[row_key]["ITEM CODE"] = value
        elif "TEXT1" in field:
            rows[row_key]["DESCRIPTION"] = value
        elif "OLD_PRICE" in field:
            rows[row_key]["EX. PRICE AS PER PO"] = clean_price(value)
        elif "NEW_PRICE" in field:
            rows[row_key]["NOW REVISED TO"] = clean_price(value)

    return [
        item for item in rows.values()
        if str(item.get("ITEM CODE", "")).strip()
    ]


def build_pdf_records(pdf_path):
    reader = HeroPDFReader(pdf_path)
    reader.open()
    try:
        fields = reader.get_all_fields()
    finally:
        reader.close()

    fields_df = pd.DataFrame(fields)
    header = extract_header(fields_df)
    items = extract_items(fields_df)

    records = []
    for item in items:
        record = dict(header)
        record.update(item)
        record["PDF NAME"] = os.path.basename(pdf_path)
        records.append(record)
    return records


def format_workbook(output_file):
    wb = load_workbook(output_file)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    for ws in wb.worksheets:
        if ws.max_row >= 1:
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center
                cell.border = border

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.border = border
                cell.alignment = center if isinstance(cell.value, (int, float)) else left

        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            width = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            ws.column_dimensions[letter].width = min(width + 3, 45)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    if "Tracker" in wb.sheetnames:
        ws = wb["Tracker"]
        if ws.max_row >= 2:
            ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
            table = Table(displayName="TrackerTable", ref=ref)
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            ws.add_table(table)

        headers = {cell.value: cell.column for cell in ws[1]}
        for name in ("EX. PRICE AS PER PO", "NOW REVISED TO", "PRICE DIFFERENCE"):
            if name in headers:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row, headers[name]).number_format = '#,##0.00'

        for name in ("APPROVAL DATE", "EFFECTIVE FROM"):
            if name in headers:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row, headers[name]).number_format = "dd-mm-yyyy"

    wb.save(output_file)
    wb.close()


def create_dashboard(output_file, tracker, total_pdfs, successful_pdfs, failed_pdfs):
    wb = load_workbook(output_file)

    if "Dashboard" in wb.sheetnames:
        del wb["Dashboard"]

    dashboard = wb.create_sheet("Dashboard", 0)
    dashboard["A1"] = "HERO PO AMENDMENT TRACKER DASHBOARD"
    dashboard["A1"].font = Font(size=18, bold=True, color="FFFFFF")
    dashboard["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    dashboard.merge_cells("A1:E1")

    kpis = [
        ("Total PDFs", total_pdfs),
        ("Successful PDFs", successful_pdfs),
        ("Failed PDFs", failed_pdfs),
        ("Total Records", len(tracker)),
        ("Unique PO", tracker["PURCHASE ORDER AMENDMENT"].nunique()),
        ("Unique Items", tracker["ITEM CODE"].nunique()),
        ("Average Difference", round(tracker["PRICE DIFFERENCE"].mean(), 2) if not tracker.empty else 0),
    ]

    for i, (label, value) in enumerate(kpis, start=3):
        dashboard.cell(i, 1, label)
        dashboard.cell(i, 2, value)

    dashboard["A11"] = "PO Number"
    dashboard["B11"] = "Items"

    if not tracker.empty:
        summary = tracker.groupby("PURCHASE ORDER AMENDMENT").size().reset_index(name="Items")
        for i, row in summary.iterrows():
            dashboard.cell(12 + i, 1, row["PURCHASE ORDER AMENDMENT"])
            dashboard.cell(12 + i, 2, row["Items"])

        from openpyxl.chart import BarChart, Reference
        chart = BarChart()
        data = Reference(dashboard, min_col=2, min_row=11, max_row=11 + len(summary))
        cats = Reference(dashboard, min_col=1, min_row=12, max_row=11 + len(summary))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.title = "Items per Purchase Order"
        chart.height = 8
        chart.width = 15
        dashboard.add_chart(chart, "D3")

    for row in dashboard.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")

    dashboard.column_dimensions["A"].width = 28
    dashboard.column_dimensions["B"].width = 18
    dashboard.column_dimensions["D"].width = 20
    dashboard.column_dimensions["E"].width = 15

    wb.save(output_file)
    wb.close()


def process_zip(zip_path, output_path, progress_callback=None):
    work_dir = Path(output_path).parent.parent / "temp_processing"
    if work_dir.exists():
        shutil.rmtree(work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)

    pdf_dir = work_dir / "PDFs"
    pdf_dir.mkdir()

    with zipfile.ZipFile(zip_path, "r") as z:
        z.extractall(pdf_dir)

    pdf_files = sorted(
        p for p in pdf_dir.rglob("*")
        if p.is_file() and p.suffix.lower() == ".pdf"
    )

    total = len(pdf_files)
    records = []
    errors = []

    if progress_callback:
        progress_callback({"progress": 5, "message": f"Found {total} PDF files.", "total_pdfs": total})

    for index, pdf in enumerate(pdf_files, start=1):
        try:
            records.extend(build_pdf_records(pdf))
        except Exception as exc:
            errors.append({
                "PDF NAME": pdf.name,
                "STATUS": "FAILED",
                "ERROR": str(exc),
            })

        percent = 5 + int((index / max(total, 1)) * 80)
        if progress_callback:
            progress_callback({
                "progress": percent,
                "message": f"Processing PDF {index} of {total}: {pdf.name}",
                "total_pdfs": total,
                "processed_pdfs": index,
                "records": len(records),
                "failed": len(errors),
            })

    tracker = pd.DataFrame(records)

    required = [
        "PURCHASE ORDER AMENDMENT", "AMMENDMENT NO.", "APPROVAL DATE",
        "EFFECTIVE FROM", "VENDOR CODE", "FULL ADDRESS", "S.NO",
        "ITEM CODE", "DESCRIPTION", "EX. PRICE AS PER PO",
        "NOW REVISED TO", "PDF NAME"
    ]

    for col in required:
        if col not in tracker.columns:
            tracker[col] = ""

    tracker = tracker[required]
    tracker = tracker[tracker["ITEM CODE"].astype(str).str.strip() != ""]
    tracker = tracker.drop_duplicates().reset_index(drop=True)

    for col in ("EX. PRICE AS PER PO", "NOW REVISED TO"):
        tracker[col] = (
            tracker[col].astype(str)
            .str.replace(",", "", regex=False)
            .str.strip()
        )
        tracker[col] = pd.to_numeric(tracker[col], errors="coerce")

    tracker["PRICE DIFFERENCE"] = (
        tracker["NOW REVISED TO"] - tracker["EX. PRICE AS PER PO"]
    ).round(2)

    tracker = tracker[
        [
            "PURCHASE ORDER AMENDMENT", "AMMENDMENT NO.", "APPROVAL DATE",
            "EFFECTIVE FROM", "VENDOR CODE", "FULL ADDRESS", "S.NO",
            "ITEM CODE", "DESCRIPTION", "EX. PRICE AS PER PO",
            "NOW REVISED TO", "PRICE DIFFERENCE", "PDF NAME"
        ]
    ]

    processing_df = pd.DataFrame([{
        "PDF NAME": p.name,
        "STATUS": "FAILED" if any(e["PDF NAME"] == p.name for e in errors) else "SUCCESS",
    } for p in pdf_files])

    error_df = pd.DataFrame(errors)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        tracker.to_excel(writer, sheet_name="Tracker", index=False)
        processing_df.to_excel(writer, sheet_name="Processing_Log", index=False)
        error_df.to_excel(writer, sheet_name="Error_Log", index=False)

    if progress_callback:
        progress_callback({"progress": 90, "message": "Formatting Excel workbook..."})

    format_workbook(output_path)
    create_dashboard(output_path, tracker, total, total - len(errors), len(errors))

    if progress_callback:
        progress_callback({"progress": 100, "message": "Excel tracker is ready."})

    shutil.rmtree(work_dir, ignore_errors=True)

    return {
        "total_pdfs": total,
        "processed_pdfs": total - len(errors),
        "records": len(tracker),
        "failed": len(errors),
    }
