import re
import io
import os
import tempfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import fitz  # PyMuPDF
import openpyxl
import streamlit as st
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment

st.set_page_config(page_title="Universal Precision Automation", layout="wide")
st.title("Universal Precision Automation")
st.caption("Upload any number of assay-report PDFs and an Excel precision template. Analytes are detected dynamically.")

# Template layout: three QC-level sections, five replication columns per day.
# These coordinates match the supplied DUMMY(2).xlsx template.
LEVEL_BLOCKS = [
    {"header": 9, "unit": 11, "start": 15, "end": 19, "overall": 22},
    {"header": 26, "unit": 28, "start": 32, "end": 36, "overall": 39},
    {"header": 45, "unit": 47, "start": 51, "end": 55, "overall": 58},
]
MAX_LEVELS_IN_TEMPLATE = len(LEVEL_BLOCKS)
REPLICATION_COLUMNS = [3, 4, 5, 6, 7]
MAX_REPLICATIONS_IN_TEMPLATE = len(REPLICATION_COLUMNS)

# A QC material ID is commonly numeric or starts with a letter (e.g. R7208081).
QC_ID_RE = re.compile(r"^(?:[A-Za-z][A-Za-z0-9_-]{3,}|[0-9]{4,})$")
RESULT_RE = re.compile(
    r"^\s*([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?)\s+([^\s]+)"
)
DATE_RE = re.compile(r"\b(\d{1,2}/\d{1,2}/\d{4})\b")


def clean_lines(pdf_bytes):
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    lines = []
    for page in doc:
        lines.extend(line.strip() for line in page.get_text("text").splitlines())
    return [line for line in lines if line]


def parse_pdf(pdf_bytes, filename):
    """Extract analyte, QC ID, numeric result, unit and report date from text-based assay PDFs."""
    lines = clean_lines(pdf_bytes)
    records = []
    current_analyte = None

    for i, line in enumerate(lines):
        # In these assay reports, the analyte title appears immediately before this header.
        if line.lower() == "calibrator name or":
            j = i - 1
            while j >= 0 and not lines[j]:
                j -= 1
            if j >= 0:
                candidate = lines[j].strip()
                if candidate and candidate.lower() not in {
                    "assay report", "software version", "sample type"
                }:
                    current_analyte = candidate
            continue

        if not current_analyte or not QC_ID_RE.match(line):
            continue
        if i + 1 >= len(lines):
            continue

        result_match = RESULT_RE.match(lines[i + 1])
        if not result_match:
            continue

        try:
            value = float(result_match.group(1).replace(",", ""))
        except ValueError:
            continue

        unit = result_match.group(2).strip()
        # Ignore instrument signal units and invalid/non-result rows.
        if unit in {"/", "RLU", "MAU"}:
            continue

        report_date = None
        for look in lines[i + 2:i + 8]:
            date_match = DATE_RE.search(look)
            if date_match:
                try:
                    report_date = datetime.strptime(date_match.group(1), "%m/%d/%Y").date()
                except ValueError:
                    pass
                break

        records.append({
            "analyte": current_analyte,
            "qc_id": line,
            "value": value,
            "unit": unit,
            "date": report_date,
            "source": filename,
        })

    return records


def safe_sheet_name(name, used):
    # Excel sheet names are limited to 31 chars and disallow these characters.
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", str(name)).strip("'") or "Analyte"
    base = cleaned[:31]
    candidate = base
    n = 2
    while candidate in used:
        suffix = f"_{n}"
        candidate = base[:31-len(suffix)] + suffix
        n += 1
    used.add(candidate)
    return candidate


def set_lab_details(ws, details):
    ws["C3"] = details["location"]
    ws["C4"] = details["instrument"]
    ws["C5"] = details["hod"]
    ws["C6"] = details["technician"]

    # Put lab name into an unused area without overwriting the original location field.
    ws["H3"] = "Lab Name"
    ws["I3"] = details["lab_name"]


def copy_template_sheet(wb, template_ws, analyte, used_names):
    ws = wb.copy_worksheet(template_ws)
    ws.title = safe_sheet_name(analyte, used_names)
    return ws


def build_workbook(template_bytes, records, details):
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    template_ws = wb[wb.sheetnames[0]]

    # Group records by analyte and QC ID, preserving first-seen order.
    grouped = defaultdict(lambda: defaultdict(list))
    analyte_order = []
    qc_order = defaultdict(list)
    units = defaultdict(list)

    for rec in records:
        analyte = rec["analyte"]
        qcid = rec["qc_id"]
        if analyte not in analyte_order:
            analyte_order.append(analyte)
        if qcid not in qc_order[analyte]:
            qc_order[analyte].append(qcid)
        if rec["unit"] not in units[analyte]:
            units[analyte].append(rec["unit"])
        grouped[analyte][qcid].append(rec)

    # Sort all detected dates chronologically; use source filename if date is absent.
    all_dates = sorted({r["date"] for r in records if r["date"] is not None})
    if not all_dates:
        all_dates = []
    date_labels = []
    for d in all_dates:
        date_labels.append((d, d.strftime("%d-%b-%Y")))

    used_names = {template_ws.title}
    template_ws.title = safe_sheet_name(analyte_order[0], set()) if analyte_order else "Template"
    used_names = {template_ws.title}

    # Use original first worksheet as the first analyte worksheet.
    if analyte_order:
        first_analyte = analyte_order[0]
        template_ws.title = safe_sheet_name(first_analyte, set())
        used_names = {template_ws.title}
        analyte_sheets = {first_analyte: template_ws}
        for analyte in analyte_order[1:]:
            analyte_sheets[analyte] = copy_template_sheet(
                wb, template_ws, analyte, used_names
            )
    else:
        analyte_sheets = {}

    # Remove unrelated template sheets only if they are not used as the first sheet.
    for analyte in analyte_order:
        ws = analyte_sheets[analyte]
        set_lab_details(ws, details)
        ws["C7"] = analyte

        # Unit labels are displayed consistently in all QC sections.
        unit_text = " / ".join(units[analyte])
        for block in LEVEL_BLOCKS:
            ws.cell(block["unit"], 3).value = unit_text

        qcs = qc_order[analyte]
        for level_idx, block in enumerate(LEVEL_BLOCKS):
            qcid = qcs[level_idx] if level_idx < len(qcs) else None
            if qcid:
                ws.cell(block["header"], 2).comment = Comment(
                    f"QC material ID detected from PDF: {qcid}", "Precision Automation"
                )

            # Populate one row per report date, in chronological order.
            for day_idx, (day_date, _) in enumerate(date_labels[:5]):
                row = block["start"] + day_idx
                ws.cell(row, 2).value = day_date
                ws.cell(row, 2).number_format = "dd-mmm-yyyy"

                day_values = []
                if qcid:
                    day_values = [
                        r["value"] for r in grouped[analyte][qcid]
                        if r["date"] == day_date
                    ]

                for rep_idx, col in enumerate(REPLICATION_COLUMNS):
                    ws.cell(row, col).value = (
                        day_values[rep_idx] if rep_idx < len(day_values) else None
                    )

            # Clear unused date rows if fewer than five dates exist.
            for day_idx in range(len(date_labels[:5]), 5):
                row = block["start"] + day_idx
                ws.cell(row, 2).value = None
                for col in REPLICATION_COLUMNS:
                    ws.cell(row, col).value = None

            # Add a visible note if this analyte has more than 3 QC IDs.
            if level_idx == 2 and len(qcs) > MAX_LEVELS_IN_TEMPLATE:
                ws.cell(block["header"], 2).comment = Comment(
                    "Template has 3 QC-level sections. Additional detected QC IDs: "
                    + ", ".join(qcs[3:]),
                    "Precision Automation",
                )

    # Extraction audit sheet: dynamic analyte list and per-QC/date counts.
    if "Extraction Check" in wb.sheetnames:
        del wb["Extraction Check"]
    audit = wb.create_sheet("Extraction Check")
    audit.append([
        "Analyte", "Unit(s)", "QC IDs detected",
        "Date", "QC ID", "Valid results extracted", "Source PDF(s)"
    ])
    for cell in audit[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    for analyte in analyte_order:
        for qcid in qc_order[analyte]:
            by_date = defaultdict(list)
            for rec in grouped[analyte][qcid]:
                key = rec["date"].strftime("%d-%b-%Y") if rec["date"] else "Date not detected"
                by_date[key].append(rec)
            for date_label, date_recs in by_date.items():
                audit.append([
                    analyte,
                    " / ".join(units[analyte]),
                    ", ".join(qc_order[analyte]),
                    date_label,
                    qcid,
                    len(date_recs),
                    ", ".join(sorted({r["source"] for r in date_recs})),
                ])

    audit.freeze_panes = "A2"
    audit.auto_filter.ref = audit.dimensions
    for col, width in {
        "A": 18, "B": 18, "C": 40, "D": 18, "E": 18, "F": 24, "G": 55
    }.items():
        audit.column_dimensions[col].width = width
    for row in audit.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except Exception:
        pass

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue(), analyte_order, qc_order, date_labels


with st.sidebar:
    st.header("Laboratory details")
    lab_name = st.text_input("Lab Name", placeholder="Enter laboratory name")
    location = st.text_input("Location", placeholder="City / branch / site")
    instrument = st.text_input("Instrument", placeholder="Instrument model")
    hod = st.text_input("HOD / COL Name")
    technician = st.text_input("Technician Name")

st.subheader("Upload source files")
pdf_files = st.file_uploader(
    "Upload one or more assay-report PDFs",
    type=["pdf"],
    accept_multiple_files=True,
)
template_file = st.file_uploader(
    "Upload dummy Excel precision template",
    type=["xlsx"],
)

if st.button("Generate Precision Excel", type="primary"):
    if not pdf_files:
        st.error("Please upload at least one PDF report.")
    elif not template_file:
        st.error("Please upload the Excel precision template.")
    elif not lab_name.strip() or not location.strip():
        st.error("Please enter at least Lab Name and Location.")
    else:
        details = {
            "lab_name": lab_name.strip(),
            "location": location.strip(),
            "instrument": instrument.strip(),
            "hod": hod.strip(),
            "technician": technician.strip(),
        }

        all_records = []
        parse_errors = []
        # Sort uploaded files by filename for predictable processing.
        for uploaded in sorted(pdf_files, key=lambda f: f.name.lower()):
            try:
                parsed = parse_pdf(uploaded.getvalue(), uploaded.name)
                all_records.extend(parsed)
                if not parsed:
                    parse_errors.append(
                        f"{uploaded.name}: no numeric result rows detected (may be scanned/image-only)."
                    )
            except Exception as exc:
                parse_errors.append(f"{uploaded.name}: {exc}")

        if not all_records:
            st.error("No numeric assay results could be extracted from the uploaded PDFs.")
            for err in parse_errors:
                st.warning(err)
        else:
            try:
                xlsx_bytes, analytes, qc_map, dates = build_workbook(
                    template_file.getvalue(), all_records, details
                )
                st.success(
                    f"Completed: {len(analytes)} analytes detected, "
                    f"{len(all_records)} numeric results extracted."
                )
                st.write("Detected analytes:", ", ".join(analytes))
                st.download_button(
                    "Download populated Precision Excel",
                    data=xlsx_bytes,
                    file_name="Precision_Final_Report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                st.info(
                    "Template note: this supplied format has 3 QC-level sections, "
                    "5 replication columns and 5 date rows per level. Extra detected QC IDs "
                    "and results beyond the template capacity are listed in Extraction Check; "
                    "they are not silently forced into the template."
                )
                for err in parse_errors:
                    st.warning(err)
            except Exception as exc:
                st.exception(exc)

st.divider()
st.caption(
    "Important: the extractor reads selectable PDF text. Scanned PDFs need OCR support. "
    "Always verify the Extraction Check sheet against the original instrument reports before customer use."
)
