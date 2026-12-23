# Doorwin import formats and limitations

The upload endpoint now accepts these common formats: PDF, XLSX, XLSM, XLS, CSV, DOCX, PPTX, TXT, MD, RTF, HTML, JSON, XML, PNG, JPG/JPEG, TIFF, BMP and WEBP.

Import strategy:
1. Try the Doorwin-specific Excel/PDF layout parser first.
2. If that does not identify door rows, extract text/tables from the uploaded document and map recognisable job metadata and simple door rows into the editable Doorwin job schema.
3. Return extracted fields and warnings for review; never treat uncertain extraction as manufacturing approval.

OCR:
- Scanned PDFs and image uploads require the Tesseract OCR application installed on Windows, in addition to Python packages in requirements.txt.
- Install Tesseract separately and ensure `tesseract.exe` is on PATH. If necessary set `pytesseract.pytesseract.tesseract_cmd` in `upload_parser.py` to its installed path.

Important limits:
- “Any format” cannot literally mean every proprietary or encrypted format. Password-protected files, CAD drawings (DWG/DXF), EML, legacy binary Office formats and unusual archives are not included in this release.
- Generic text extraction is best-effort. Door rows with nonstandard layouts may be extracted as text but still require mapping or manual review.
- A file being readable does not guarantee every manufacturing field is present. Confirm door dimensions, quantities, door type, hardware, rebate, opening and specifications before generation.
- The app recalculates manufacturing fields from its configured rules; it does not blindly trust source calculation outputs.
