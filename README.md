# Universal Precision Automation

## Run locally
1. Install Python 3.10 or later.
2. Open a terminal in this folder.
3. Run: `pip install -r requirements.txt`
4. Run: `streamlit run app.py`
5. Upload one or more assay-report PDFs and the Excel precision template.
6. Enter Lab Name, Location, Instrument, HOD/COL and Technician Name in the sidebar.
7. Click **Generate Precision Excel** and download the result.

## Important template limits
The supplied dummy template has three QC-level blocks, five replication columns, and five date rows per level. The app detects analytes and QC IDs dynamically, but it does not silently expand the existing template when the source contains more QC levels, more than five replications per day, or more than five dates. Such cases are identified in the Extraction Check sheet and need a template-expansion rule agreed for that laboratory.

The PDF parser currently expects selectable text in the instrument assay reports. Scanned/image-only PDFs require OCR support. Verify all extracted results against the original reports before customer use.
