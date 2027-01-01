"""Extract editable Doorwin job data from the supplied Excel/PDF job-order layouts."""
from __future__ import annotations
import re
from datetime import datetime
from pathlib import Path
import csv
import pytesseract
import re
import os
import pytesseract
from PIL import Image

TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

if os.path.exists(TESSERACT_PATH):
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


pytesseract.pytesseract.tesseract_cmd = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

def _s(v):
    return "" if v is None else str(v).strip()


def _num(v, default=None):
    try:
        if v is None or str(v).strip() == "": return default
        return float(v) if float(v) % 1 else int(float(v))
    except (ValueError, TypeError): return default


def _date(v):
    if isinstance(v, datetime): return v.strftime("%Y-%m-%d")
    value = _s(v)
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d"):
        try: return datetime.strptime(value[:10], fmt).strftime("%Y-%m-%d")
        except ValueError: pass
    return value


def _base_job():
    return {"job_number":"", "client_name":"", "job_date":"", "company_name":"DOORWIN TECHNOLOGIES PVT LTD",
            "ref_erp":"", "ref_po":"", "ref_quotation":"", "ref_person":"", "job_description":"", "powder_colour":"",
            "doors":[], "hardware_schedule":[]}



def parse_excel(content):
    """Read all Doorwin schedule sections in the workbook, not only the first print page."""
    import io
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(content), data_only=True, read_only=False)
    job = _base_job()
    all_doors = []
    hardware = []
    seen_door_ids = set()

    def cell(row, idx):
        return row[idx] if idx < len(row) else None

    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        section_description = ""
        in_schedule = False
        in_hardware = False
        in_powder = False
        first_hardware_block_done = False
        last_door = None

        for row in rows:
            padded = row + [None] * max(0, 30 - len(row))
            text_cells = [_s(v) for v in row if v is not None]
            joined = " ".join(text_cells).upper()
            c = _s(cell(row, 2))
            t = _s(cell(row, 19))

            # Capture the first job's metadata; repeated print-page headers belong
            # to the same workbook and must not overwrite the original metadata.
            if c.upper().startswith("JOB ORDER NO") and not job["job_number"]:
                job["job_number"] = re.sub(r"(?i)^JOB ORDER NO\s*[:-]*\s*", "", c).strip()
                job["ref_erp"] = re.sub(r"(?i)^REF ERP\s*:?\s*", "", t).strip()
            elif c.upper().startswith("DATE") and not job["job_date"]:
                job["job_date"] = _date(re.sub(r"(?i)^DATE\s*[:-]*\s*", "", c).strip())
                job["ref_po"] = re.sub(r"(?i)^REF PO\s*:?\s*", "", t).strip()
            elif c.upper().startswith("NAME OF THE CLIENT") and not job["client_name"]:
                job["client_name"] = re.sub(r"(?i)^NAME OF THE CLIENT\s*[:-]*\s*", "", c).strip()
                job["ref_quotation"] = re.sub(r"(?i)^REF QUO\s*:?\s*", "", t).strip()
            if t.upper().startswith("REF PERSON") and not job["ref_person"]:
                job["ref_person"] = re.sub(r"(?i)^REF PERSON\s*:?\s*", "", t).strip()

            # Section descriptions appear immediately before each repeated door table.
            if c and ("LEAF" in c.upper() or "DOOR" in c.upper()) and not any(
                x in c.upper() for x in ("DOOR SIZE", "DOOR NO", "DOORWIN", "HARDWARE", "POWDER")
            ):
                section_description = c
                if not job["job_description"]:
                    job["job_description"] = c

            # Identify the door table header even when customers spell Rebate differently.
            header_compact = re.sub(r"[^A-Z0-9]", "", joined)
            has_rebate_header = any(
                label in header_compact
                for label in ("REBATESIZE", "REBITESIZE", "REBYTESIZE")
            )
            is_door_header = "DOORNO" in header_compact and has_rebate_header
            if is_door_header:
                in_schedule, in_hardware, in_powder = True, False, False
                last_door = None
                rebate_col = next(
                    (
                        idx for idx, value in enumerate(row)
                        if "REB" in re.sub(r"[^A-Z]", "", _s(value).upper())
                        and "SIZE" in re.sub(r"[^A-Z]", "", _s(value).upper())
                    ),
                    6,
                )
                continue
            if "HARDWARE OUR SCOPE" in joined:
                in_schedule, in_powder = False, False
                in_hardware = not first_hardware_block_done
                continue
            if "POWDER COATING WORK SHEET" in joined or "SUB : POWDER" in joined:
                in_schedule, in_hardware, in_powder = False, False, True
                first_hardware_block_done = True
                continue
            if "DOORWIN TECHNOLOGIES" in joined:
                # Repeated page headings are normal. Keep scanning subsequent groups.
                in_schedule = in_hardware = in_powder = False
                continue

            if in_schedule:
                door_no = _s(padded[3])
                if door_no and re.match(r"^[A-Za-z]{1,5}[-/]?\d+[A-Za-z]?$", door_no):
                    width, height = _num(padded[4]), _num(padded[5])
                    door_key = (
                        ws.title,
                        re.sub(r"\s+", " ", section_description).strip().upper(),
                        door_no.upper(),
                    )
                    if width is not None and height is not None and door_key not in seen_door_ids:
                        desc = section_description.lower()
                        if "unequal" in desc:
                            typ = "double_leaf_unequal"
                        elif "double" in desc:
                            typ = "double_leaf_equal"
                        elif "fire" in desc:
                            typ = "fire_rated"
                        elif "toilet" in desc:
                            typ = "single_leaf"
                        else:
                            typ = "single_leaf"
                        parsed_door = {
                            "door_no": door_no, "description": section_description,
                            "door_type": typ, "width_mm": width, "height_mm": height,
                            "rebate_mm": _num(padded[rebate_col], 125), "opening": _s(padded[7]),
                            "quantity": int(_num(padded[8], 1)),
                            "shutter_1_width_mm": _num(padded[9]), "shutter_1_height_mm": _num(padded[10]),
                            "blank_1_width_mm": _num(padded[12]), "blank_1_height_mm": _num(padded[13]),
                            "blank_l_width_mm": _num(padded[15]), "blank_l_height_mm": _num(padded[16]),
                            "frame_cutting_width_mm": _num(padded[18]), "frame_cutting_height_mm": _num(padded[19]),
                            "head_frame_width_mm": _num(padded[21]), "head_frame_height_mm": _num(padded[22]),
                        }
                        all_doors.append(parsed_door)
                        last_door = parsed_door
                        seen_door_ids.add(door_key)
                elif last_door is not None:
                    # Double-leaf schedules place the second shutter/blank on a
                    # continuation row with no repeated door number.
                    sw, sh = _num(padded[9]), _num(padded[10])
                    bw, bh = _num(padded[12]), _num(padded[13])
                    if sw is not None and sh is not None:
                        last_door["shutter_2_width_mm"] = sw
                        last_door["shutter_2_height_mm"] = sh
                    if bw is not None and bh is not None:
                        last_door["blank_2_width_mm"] = bw
                        last_door["blank_2_height_mm"] = bh
                    # The second Blank Size (L) is in columns P/Q as well.
                    blank_l_w, blank_l_h = _num(padded[15]), _num(padded[16])
                    if blank_l_w is not None and blank_l_h is not None:
                        last_door["blank_l_2_width_mm"] = blank_l_w
                        last_door["blank_l_2_height_mm"] = blank_l_h

            if in_hardware:
                serial = _num(padded[2]); desc = _s(padded[3]); qty = _s(padded[15]); spec = _s(padded[17])
                if serial is not None and 0 < serial < 100 and (desc or qty or spec):
                    hardware.append({
                        "description": desc,
                        "quantity": qty if qty and _num(qty) is not None else "",
                        "value": qty if qty and _num(qty) is None else "",
                        "specification": spec,
                        "quantity_basis": "job_total",
                        "kind": "material" if any(x in desc.upper() for x in ("INFILL", "PACKING")) else "hardware",
                        "scope": "our_scope",
                    })

        # A workbook may contain multiple worksheets; scan each one.

    job["doors"] = all_doors
    job["hardware_schedule"] = hardware
    if not all_doors:
        job["extraction_warning"] = "The workbook opened, but no Doorwin door rows matched the recognised Door No / Door Size columns."
    return job



def _parse_horizontal_quote_pdf(content: bytes):
    """Parse the horizontal, 23-column quotation layout used by DOORS.pdf.

    The door attributes are printed as one row per attribute and one column per
    door. Read values by their PDF coordinates so wrapped descriptions and the
    multi-column hardware schedule do not get mistaken for vertical door rows.
    """
    import fitz
    doc = fitz.open(stream=content, filetype="pdf")
    job = _base_job()
    words = [w for page in doc for w in page.get_text("words")]
    if not words:
        return job

    full_text = "\n".join(page.get_text("text") for page in doc)
    m = re.search(r"CLIENT\s*NAME\s*[:\-]*\s*([^\n]+)", full_text, re.I)
    if m: job["client_name"] = _s(m.group(1)).split("Date:")[0].strip()
    m = re.search(r"DATE\s*[:\-]*\s*(\d{1,2}[./-]\d{1,2}[./-]\d{4})", full_text, re.I)
    if m: job["job_date"] = _date(m.group(1))
    m = re.search(r"QUOTATION\s*[:\-]*\s*([^\n]+)", full_text, re.I)
    if m: job["ref_quotation"] = _s(m.group(1))
    m = re.search(r"SUBJECT\s*[:\-]*\s*([^\n]+)", full_text, re.I)
    if m: job["job_description"] = _s(m.group(1))
    job["job_number"] = job["ref_quotation"] or ""

    # Get all words in a narrow horizontal band, sorted by x position.
    def band(y, tol=2.8, xmin=105):
        return sorted([w for w in words if xmin <= w[0] <= 780 and abs((w[1]+w[3])/2-y) <= tol], key=lambda w:w[0])

    # The width row provides the 23 door column centres in this quotation.
    width_words = [w for w in band(107.7, 3.2) if re.fullmatch(r"\d+(?:\.\d+)?", w[4])]
    centers = [(w[0]+w[2])/2 for w in width_words]
    if len(centers) < 2:
        return job

    def values_at(y, tol=3.0):
        result = [""] * len(centers)
        for w in band(y, tol):
            token = w[4].strip()
            # Assign each word to its nearest door column; multiword values are joined.
            x = (w[0]+w[2])/2
            idx = min(range(len(centers)), key=lambda i: abs(centers[i]-x))
            if abs(centers[idx]-x) <= 13.8:
                result[idx] = (result[idx] + " " + token).strip()
        return result

    widths = [_num(w) for w in values_at(107.7)]
    heights = [_num(v) for v in values_at(120.0)]
    thickness = values_at(132.2)
    sheet = values_at(144.5)
    frame_thickness = values_at(156.7)
    infill = values_at(168.9)
    profile = values_at(181.0, 4.0)
    quantities = [_num(v, 1) for v in values_at(193.9)]
    finishes = values_at(205.5, 4.0)
    door_types = values_at(218.2, 4.0)
    shutter_types = values_at(230.5, 4.0)

    for i, (width, height) in enumerate(zip(widths, heights)):
        if width is None or height is None:
            continue
        st = shutter_types[i].lower()
        if "double" in st:
            typ = "double_leaf"
        elif "triple" in st:
            typ = "double_leaf_unequal"
        elif "fire" in door_types[i].lower():
            typ = "fire_rated"
        else:
            typ = "single_leaf"
        rebate_match = re.search(r"(\d+(?:\.\d+)?)\s*x\s*(\d+(?:\.\d+)?)", profile[i], re.I)
        rebate = _num(rebate_match.group(1), 125) if rebate_match else 100
        job["doors"].append({
            "door_no": f"D{i+1}", "description": shutter_types[i] or door_types[i],
            "door_type": typ, "width_mm": width, "height_mm": height,
            "rebate_mm": rebate, "opening": "", "quantity": int(quantities[i] or 1),
            "shutter_thickness": thickness[i], "shutter_sheet_thickness": sheet[i],
            "shutter_frame_thickness": frame_thickness[i], "infill_material": infill[i],
            "profile": profile[i], "finish": finishes[i], "source_door_index": i,
        })

    # Hardware appears as a description at the left and per-door quantities
    # across the same 23 columns. Sum the visible source cells once per item.
    hardware_rows = [
        (267.8, "SS Ball Bearing Butt Hinges 101 x 76 x 3 mm - Doorwin Make"),
        (280.0, "Mortise Dead Lock with Both Side Key Cylinder - Dorset Make"),
        (292.0, "SS304 Double Side D Handle 19x250 - Doorwin Make"),
        (304.5, "Vision Panel Double Glazed Glass 215x315mm - Clear Glass"),
        (316.5, "Door Closer Standard Arm - Dorset Make"),
        (328.5, "Concealed Flush Bolt 600mm - Doorwin Make"),
        (340.5, "Concealed Flush Bolt 300mm - Doorwin Make"),
    ]
    for y, description in hardware_rows:
        row_words = band(y, 6.0)
        nums = []
        for w in row_words:
            if w[0] < 110:
                continue
            if re.fullmatch(r"\d+(?:\.\d+)?", w[4]):
                nums.append(float(w[4]))
        total = int(sum(nums)) if nums and sum(nums).is_integer() else sum(nums)
        if nums:
            job["hardware_schedule"].append({
                "description": description, "quantity": total, "value": "",
                "specification": "", "quantity_basis": "job_total",
                "kind": "hardware", "scope": "our_scope",
            })

    if not job["doors"]:
        job["extraction_warning"] = "Horizontal quotation detected, but door dimensions could not be mapped from its column layout."
    job["source_format"] = "pdf"
    return job


def _apply_explicit_shutter_classification(job, source_text):
    """Honor an explicitly selected 'Double Door' value in OCR/text quotations.

    Customer forms often print the available choices in the field label
    (Single / Double / Triple) and the selected value separately. Only treat
    'Double Door' as a selection when it appears on the shutter field line or
    its immediate continuation, not merely in the list of available choices.
    """
    if not isinstance(job, dict) or not job.get("doors"):
        return job

    lines = [
        re.sub(r"\\s+", " ", line).strip()
        for line in str(source_text or "").splitlines()
        if line.strip()
    ]

    for index, line in enumerate(lines):
        if "SHUTTER" not in line.upper():
            continue

        selected_text = " ".join(lines[index:index + 3])
        if not re.search(r"\\bDOUBLE\\s*[-_]?\\s*DOOR\\b", selected_text, re.I):
            continue

        unequal = bool(re.search(r"\\bDOUBLE\\s+DOOR\\b.{0,30}\\bUNEQUAL\\b|\\bUNEQUAL\\b.{0,30}\\bDOUBLE\\s+DOOR\\b", selected_text, re.I))
        door_type = "double_leaf_unequal" if unequal else "double_leaf_equal"

        for door in job["doors"]:
            # Do not replace an explicit fire-rated classification.
            if str(door.get("door_type", "")).lower() != "fire_rated":
                door["door_type"] = door_type
                door["shutter_type"] = "Double Door"
                if not door.get("description") or "shutter" in str(door.get("description", "")).lower():
                    door["description"] = "Double Door"

        return job

    return job


def _classification(shutter_text, general_type=""):
    combined = f"{_s(shutter_text)} {_s(general_type)}".lower()

    # Fire-rated door
    if "fire" in combined:
        return "fire_rated"

    # Unequal double door
    if "unequal" in combined:
        return "double_leaf_unequal"

    # Equal double door
    if (
        "double" in combined
        or "doube" in combined
        or "2 leaf" in combined
        or "two leaf" in combined
    ):
        return "double_leaf_equal"

    # Triple door (current app supports only two-leaf classifications)
    if "triple" in combined:
        return "double_leaf_unequal"

    # Single door
    return "single_leaf"


def _fitz_span_rows(page):
    """Read PDF text spans with coordinates for horizontal customer schedules."""
    rows = []
    for block in page.get_text("dict").get("blocks", []):
        for line in block.get("lines", []):
            spans = [span for span in line.get("spans", []) if _s(span.get("text"))]
            if spans:
                y = sum(span["bbox"][1] for span in spans) / len(spans)
                rows.append((y, sorted(spans, key=lambda span: span["bbox"][0])))
    return rows


def _fitz_cell_text(rows, y_target, x_left, x_right, tolerance=1.25):
    found = []
    for y, spans in rows:
        if abs(y - y_target) <= tolerance:
            for span in spans:
                x = (span["bbox"][0] + span["bbox"][2]) / 2
                if x_left <= x < x_right:
                    found.append((x, _s(span.get("text"))))
    return _s(" ".join(value for _, value in sorted(found)))


def _parse_peddhamadi_pdf(content):
    """Coordinate-aware parser for the PEDDHAMADI horizontal PDF schedule.

    Returns None when the PDF does not match this page layout, allowing the
    general-purpose PDF parser to handle it instead.
    """
    try:
        import fitz
    except ImportError:
        return None

    document = fitz.open(stream=content, filetype="pdf")
    try:
        if not document:
            return None
        page = document[0]
        rows = _fitz_span_rows(page)
        header = []
        for y, spans in rows:
            if 85 <= y <= 91:
                for span in spans:
                    value = _s(span.get("text"))
                    if re.fullmatch(r"\d+", value):
                        header.append(((span["bbox"][0] + span["bbox"][2]) / 2, int(value)))
        header.sort()
        # Require multiple numbered columns and the expected horizontal fields.
        page_text = page.get_text("text")
        if len(header) < 2 or not re.search(r"SHUTTER|FRAME OPENING|DOOR THICKNESS", page_text, re.I):
            return None

        edges = [180.0]
        centers = [x for x, _ in header]
        for left, right in zip(centers, centers[1:]):
            edges.append((left + right) / 2)
        edges.append(float(page.rect.width) + 1)

        full_text = page.get_text("text")
        first_line = next((line.strip() for line in full_text.splitlines()
                           if "ENTERPRISES" in line.upper()), "")
        order_match = re.search(r"ORDER\s*NO\s*[:\-]?\s*([A-Za-z0-9./_\-]+)", full_text, re.I)
        subject_match = re.search(r"SUBJECT\s*[:\-]?\s*(.+)", full_text, re.I)
        to_match = re.search(r"\bTO\s*[:\-]?\s*(.+)", full_text, re.I)
        date_match = re.search(r"\bDate\s*[:\-]\s*(\d{1,2}[./-]\d{1,2}[./-]\d{4})", full_text, re.I)
        job_date = ""
        if date_match:
            for fmt in ("%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y"):
                try:
                    job_date = datetime.strptime(date_match.group(1), fmt).strftime("%Y-%m-%d")
                    break
                except ValueError:
                    continue

        field_y = {
            "width": 94.2, "height": 100.3, "door_thickness": 106.4,
            "door_sheet": 112.5, "frame_sheet": 118.6, "infill": 124.8,
            "rebate": 130.9, "quantity": 137.0, "finish": 143.1,
            "opening": 149.2, "general_type": 155.4, "shutter_type": 162.4,
        }
        doors, observed_rebates = [], []
        for col_index, ((center, serial), x_left, x_right) in enumerate(zip(header, edges[:-1], edges[1:])):
            def cell(key):
                return _fitz_cell_text(rows, field_y[key], x_left, x_right)

            shutter_label = cell("shutter_type")
            classification = _classification(shutter_label, cell("general_type"))
            rebate_text = cell("rebate")
            rebate_match = re.search(r"(\d+(?:\.\d+)?)", rebate_text)
            rebate_value = _num(rebate_match.group(1)) if rebate_match else ""
            if rebate_value != "":
                observed_rebates.append(rebate_value)
            # Correct common customer spelling while retaining the source classification.
            display_shutter = re.sub(r"\bdoube\b", "Double", shutter_label, flags=re.I)
            display_shutter = re.sub(r"\bsingle\s+door\b", "Single Door", display_shutter, flags=re.I)
            door = {
                "door_no": str(serial),
                "description": display_shutter or cell("general_type") or ("Double Door" if classification.startswith("double") else "Single Door"),
                "door_type": classification,
                "width_mm": _num(cell("width")),
                "height_mm": _num(cell("height")),
                "rebate_mm": rebate_value,
                "opening": cell("opening"),
                "quantity": int(_num(cell("quantity"), 1) or 1),
                "door_thickness": cell("door_thickness"),
                "door_sheet_thickness": cell("door_sheet"),
                "frame_sheet_thickness": cell("frame_sheet"),
                "infill_material": re.sub(r"^HONYCOMB$", "HONEYCOMB", cell("infill"), flags=re.I),
                "finish": cell("finish"),
                "general_type": cell("general_type"),
                "rebate_description": rebate_text,
                "source_column": serial,
            }
            # Ignore numbered columns that do not contain actual door dimensions.
            if door["width_mm"] and door["height_mm"]:
                doors.append(door)

        if not doors:
            return None
        if observed_rebates:
            from collections import Counter
            common_rebate = Counter(observed_rebates).most_common(1)[0][0]
            for door in doors:
                if door["rebate_mm"] == "":
                    door["rebate_mm"] = common_rebate

        hardware_rows = [182.5, 189.4, 196.3, 203.4, 210.7]
        hardware = []
        for y in hardware_rows:
            description = _fitz_cell_text(rows, y, 0, 180, tolerance=1.5)
            if not description:
                continue
            source_quantities = []
            job_total = 0
            for door in doors:
                serial = door["source_column"]
                col_index = next((i for i, (_, number) in enumerate(header) if number == serial), None)
                if col_index is None:
                    continue
                qty_text = _fitz_cell_text(rows, y, edges[col_index], edges[col_index + 1], tolerance=1.5)
                # Each PDF hardware cell contains quantity followed by its price
                # (for example: "6 1,220.0"). Read only the first number;
                # never import the price into the hardware quantity.
                qty_match = re.match(r"\s*(\d+)", qty_text)
                qty = int(qty_match.group(1)) if qty_match else 0
                door_qty = int(door.get("quantity", 0) or 0)
                source_quantities.append({"door_no": door["door_no"], "quantity_per_door": qty})
                job_total += qty * door_qty
                # source_quantities.append({
                #     "door_no": door["door_no"],
                #     "quantity_per_door": qty
                # })
            if job_total or source_quantities:
                hardware.append({
                    "description": description,
                    "quantity": job_total,
                    # Source quantities are already multiplied by each door-row Qty.
                    # Mark as job_total so the calculation layer cannot multiply twice.
                    "quantity_basis": "job_total",
                    "kind": "hardware",
                    "scope": "our_scope",
                    "source_quantities": source_quantities,
                })

        job = _base_job()
        job.update({
            "client_name": first_line or "ADITYA VARMA ENTERPRISES",
            "job_number": order_match.group(1).strip() if order_match else "",
            "job_date": job_date,
            "job_description": _s(subject_match.group(1)) if subject_match else "POWDER COATED METAL DOORS",
            "notes": _s(to_match.group(1)) if to_match else "",
            "powder_colour": next((door.get("finish") for door in doors if door.get("finish")), ""),
            "doors": doors,
            "hardware_schedule": hardware,
            "extracted_text_preview": full_text[:12000],
            "source_format": "pdf",
            "total_door_rows": len(doors),
            "total_door_quantity": sum(int(d.get("quantity", 1) or 1) for d in doors),
            "extraction_warning": (
                f"Imported {len(doors)} door columns and {len(hardware)} hardware lines. "
                "Price, amount, GST and quotation values were excluded. Review the dimensions before saving."
            ),
        })
        return job
    finally:
        document.close()


# def _parse_horizontal_quotation_pdf(content):
    """
    Generic coordinate-based parser for horizontal door quotation PDFs.
    Detects numbered door columns and field rows from their text labels.
    """
    try:
        import fitz
    except ImportError:
        return None

    document = fitz.open(stream=content, filetype="pdf")

    try:
        if not document:
            return None

        page = document[0]
        rows = _fitz_span_rows(page)
        full_text = page.get_text("text")

        # Find the numbered header row dynamically.
        header = []
        for y, spans in rows:
            row_numbers = []
            for span in spans:
                value = _s(span.get("text"))
                if re.fullmatch(r"\d{1,2}", value):
                    x = (span["bbox"][0] + span["bbox"][2]) / 2
                    row_numbers.append((x, int(value)))

            serials = [number for _, number in row_numbers]
            if len(serials) >= 2 and serials == list(range(1, len(serials) + 1)):
                header = sorted(row_numbers)
                break

        if len(header) < 2:
            return None

        # Build column boundaries from the detected serial positions.
        centers = [x for x, _ in header]
        left_edge = min(
            (span["bbox"][2] for _, spans in rows for span in spans
             if span["bbox"][0] < centers[0] - 20),
            default=centers[0] - 60
        )
        edges = [left_edge]
        edges.extend((a + b) / 2 for a, b in zip(centers, centers[1:]))
        edges.append(float(page.rect.width) + 1)

        # Locate each data row using its left-side label.
        def normalized(value):
            return re.sub(r"[^a-z0-9]+", " ", value.lower()).strip()

        label_patterns = {
            "width": ("frame opening size width",),
            "height": ("frame opening size height",),
            "door_thickness": ("door thickness",),
            "door_sheet": ("sheet thickness for door",),
            "frame_sheet": ("sheet thickness for frame",),
            "infill": ("infill material of the door",),
            "rebate": ("rebate size",),
            "quantity": ("qty", "quantity"),
            "finish": ("finish",),
            "opening": ("door openings", "door opening", "door openigs"),
            "general_type": ("door type",),
            "shutter_type": ("shutter",),
        }

        field_y = {}

        for y, spans in rows:
            label = normalized(" ".join(
                _s(span.get("text"))
                for span in spans
                if span["bbox"][0] < centers[0] - 15
            ))

            if not label:
                continue

            for key, variants in label_patterns.items():
                if key in field_y:
                    continue

                if any(normalized(v) in label for v in variants):
                    field_y[key] = y

        required = ("width", "height", "quantity", "shutter_type")
        if not all(key in field_y for key in required):
            return None

        def cell_at(y, left, right, tolerance=2.5):
            found = []

            for row_y, spans in rows:
                if abs(row_y - y) > tolerance:
                    continue

                for span in spans:
                    x = (span["bbox"][0] + span["bbox"][2]) / 2
                    if left <= x < right:
                        found.append((x, _s(span.get("text"))))

            return " ".join(value for _, value in sorted(found)).strip()

        def cell(key, left, right):
            y = field_y.get(key)
            return cell_at(y, left, right) if y is not None else ""

        job = _base_job()

        # Extract general quotation details without using a customer name.
        order_match = re.search(
            r"ORDER\s*NO\s*[:\-]?\s*([A-Za-z0-9./_-]+)",
            full_text, re.I
        )
        date_match = re.search(
            r"\bDate\s*[:\-]\s*(\d{1,2}[./-]\d{1,2}[./-]\d{4})",
            full_text, re.I
        )
        subject_match = re.search(
            r"SUBJECT\s*[:\-]?\s*([^\n]+)",
            full_text, re.I
        )
        to_match = re.search(
            r"\bTO\s*[:\-]?\s*([^\n]+)",
            full_text, re.I
        )

        if order_match:
            job["job_number"] = order_match.group(1).strip()

        if date_match:
            job["job_date"] = _date(date_match.group(1))

        if subject_match:
            job["job_description"] = _s(subject_match.group(1))

        if to_match:
            job["notes"] = _s(to_match.group(1))

        # Extract door columns.
        doors = []

        for index, ((center, serial), left, right) in enumerate(
            zip(header, edges[:-1], edges[1:])
        ):
            width = _num(cell("width", left, right))
            height = _num(cell("height", left, right))

            if not width or not height:
                continue

            shutter_text = cell("shutter_type", left, right)
            general_text = cell("general_type", left, right)

            classification = _classification(
                shutter_text, general_text
            )

            rebate_text = cell("rebate", left, right)
            rebate_match = re.search(
                r"(\d+(?:\.\d+)?)", rebate_text
            )

            quantity = int(
                _num(cell("quantity", left, right), 1) or 1
            )

            doors.append({
                "door_no": str(serial),
                "description": shutter_text or general_text,
                "door_type": classification,
                "width_mm": width,
                "height_mm": height,
                "rebate_mm": (
                    _num(rebate_match.group(1))
                    if rebate_match else ""
                ),
                "opening": cell("opening", left, right),
                "quantity": quantity,
                "door_thickness": cell("door_thickness", left, right),
                "door_sheet_thickness": cell("door_sheet", left, right),
                "frame_sheet_thickness": cell("frame_sheet", left, right),
                "infill_material": cell("infill", left, right),
                "finish": cell("finish", left, right),
                "general_type": general_text,
                "source_column": serial,
            })

        if not doors:
            return None

        # Extract hardware rows dynamically.
        # A hardware description is a text row to the left of the door columns.
        hardware = []
        excluded = (
            "basic price",
            "total price",
            "grand price",
            "summary",
            "gst",
            "total amount",
        )

        for y, spans in rows:
            description = " ".join(
                _s(span.get("text"))
                for span in spans
                if span["bbox"][0] < centers[0] - 15
            ).strip()

            if not description:
                continue

            if any(word in description.lower() for word in excluded):
                continue

            # Only consider rows below the detected Hardware heading.
            hardware_heading_y = next(
                (
                    row_y for row_y, row_spans in rows
                    if "hardware" in normalized(
                        " ".join(_s(s.get("text")) for s in row_spans)
                    )
                ),
                None
            )

            if hardware_heading_y is None or y <= hardware_heading_y:
                continue

            # Ignore rows without numeric quantity cells.
            total_quantity = 0
            source_quantities = []

            for door, left, right in zip(
                doors, edges[:-1], edges[1:]
            ):
                if door["source_column"] not in [
                    number for _, number in header
                ]:
                    continue

                text_value = cell_at(y, left, right, tolerance=2.5)

                # Each cell may contain quantity followed by price.
                # Only the first integer is the hardware quantity.
                qty_match = re.match(r"\s*(\d+)\b", text_value)

                qty = int(qty_match.group(1)) if qty_match else 0
                door_qty = int(door.get("quantity", 1) or 1)

                if qty:
                    total_quantity += qty * door_qty

                source_quantities.append({
                    "door_no": door["door_no"],
                    "quantity_per_door": qty,
                })

            if total_quantity:
                hardware.append({
                    "description": description,
                    "quantity": total_quantity,
                    "value": "",
                    "specification": "",
                    "quantity_basis": "job_total",
                    "kind": "hardware",
                    "scope": "our_scope",
                    "source_quantities": source_quantities,
                })

        job.update({
            "doors": doors,
            "hardware_schedule": hardware,
            "source_format": "pdf",
            "total_door_rows": len(doors),
            "total_door_quantity": sum(
                int(d.get("quantity", 1) or 1) for d in doors
            ),
            "powder_colour": next(
                (d.get("finish") for d in doors if d.get("finish")), ""
            ),
            "extracted_text_preview": full_text[:12000],
            "extraction_warning": (
                f"Imported {len(doors)} door columns and "
                f"{len(hardware)} hardware lines. "
                "Review extracted dimensions and quantities."
            ),
        })

        return job

    finally:
        document.close()


def parse_pdf(content):
    # Special layout: ADITYA VARMA ENTERPRISES / PEDDHAMADI horizontal schedule.
    # This runs first and returns None for other PDF layouts, leaving the
    # existing DOORS.pdf and generic text extraction paths unchanged.
    peddhamadi = _parse_peddhamadi_pdf(content)
    if peddhamadi and peddhamadi.get("doors"):
        return peddhamadi

    horizontal = _parse_horizontal_quote_pdf(content)
    if horizontal.get("doors"):
        return horizontal
    import fitz
    doc=fitz.open(stream=content,filetype="pdf")
    job=_base_job(); page_lines=[]
    for page in doc:
        words=page.get_text("words")
        grouped={}
        for w in words:
            # PyMuPDF word tuple: x0,y0,x1,y1,text,block,line,word_no
            key=(w[5],w[6])
            grouped.setdefault(key,[]).append(w)
        for group in grouped.values():
            group.sort(key=lambda z:z[0])
            page_lines.append(" ".join(z[4] for z in group).strip())
    text="\n".join(page_lines)
    patterns={"job_number":r"JOB\s*ORDER\s*NO\s*[:\-]*\s*([^\n]+)","job_date":r"DATE\s*[:\-]*\s*([^\n]+)",
      "client_name":r"NAME\s*OF\s*THE\s*CLIENT\s*[:\-]*\s*([^\n]+)","ref_erp":r"REF\s*ERP\s*:\s*([^\n]*)",
      "ref_po":r"REF\s*PO\s*:\s*([^\n]*)","ref_quotation":r"REF\s*QUO\s*:\s*([^\n]*)","ref_person":r"REF\s*PERSON\s*:\s*([^\n]*)"}
    for key,pat in patterns.items():
        m=re.search(pat,text,re.I)
        if m: job[key]=_s(m.group(1))
    job["job_date"]=_date(job["job_date"])
    for line in page_lines:
        upper=line.upper()
        if ("LEAF" in upper or "DOOR" in upper) and not any(x in upper for x in ("DOOR SIZE","DOOR NO","DOORWIN")):
            if not job["job_description"]: job["job_description"]=line
        # Door schedule row: serial + door id + numeric manufacturing fields.
        m=re.match(r"^\s*\d+\s+([A-Z]{1,5}[-/]?\d+[A-Z]?)\s+(.+)$",line,re.I)
        if m:
            parts=m.group(2).split()
            if len(parts) >= 20:
                opening=parts[3]
                numeric_parts=parts[:3] + parts[4:]
                try: n=[float(x) for x in numeric_parts if re.fullmatch(r"\d+(?:\.\d+)?",x)]
                except ValueError: n=[]
            else:
                opening=""
                n=[float(x) for x in re.findall(r"\d+(?:\.\d+)?",m.group(2))]
            if len(n)>=18:
                desc=job["job_description"].lower()
                typ="double_leaf_unequal" if "unequal" in desc else "double_leaf" if "double" in desc else "fire_rated" if "fire" in desc else "single_leaf"
                job["doors"].append({"door_no":m.group(1),"description":"","door_type":typ,
                    "width_mm":n[0],"height_mm":n[1],"rebate_mm":n[2],"opening":opening,"quantity":int(n[3]),
                    "shutter_1_width_mm":n[4],"shutter_1_height_mm":n[5],"blank_1_width_mm":n[7],"blank_1_height_mm":n[8],
                    "blank_l_width_mm":n[10],"blank_l_height_mm":n[11],"frame_cutting_width_mm":n[13],"frame_cutting_height_mm":n[14],
                    "head_frame_width_mm":n[16],"head_frame_height_mm":n[17]})
    # Hardware is retained from text lines when the PDF text layer provides a complete row.
    in_hw=False
    for line in page_lines:
        if "HARDWARE OUR SCOPE" in line.upper(): in_hw=True; continue
        if "POWDER COATING" in line.upper(): in_hw=False
        if in_hw:
            m=re.match(r"^\s*\d+\s+(.+?)\s{2,}(\d+|Honey\s+comb|Puff|Protective\s+Tape)?\s*(.*)$",line,re.I)
            if m:
                q=m.group(2) or ""
                job["hardware_schedule"].append({"description":m.group(1).strip(),"quantity":q if q.isdigit() else "",
                    "value":q if q and not q.isdigit() else "","specification":m.group(3).strip(),
                    "quantity_basis":"job_total",
                    "kind":"material" if any(x in m.group(1).upper() for x in ("INFILL","PACKING")) else "hardware",
                    "scope":"our_scope"})
    # Remove repeated rows caused by repeated page headers while preserving original order.
    unique=[]; seen=set()
    for d in job["doors"]:
        if d["door_no"] not in seen: unique.append(d); seen.add(d["door_no"])
    job["doors"]=unique
    if not job["doors"]:
        job["extraction_warning"]="No door rows could be confidently identified in this PDF. Check the extracted fields and add door rows manually. Scanned PDFs require OCR before automatic extraction."
    return job


def _extract_text_from_file(filename: str, content: bytes) -> str:
    """Best-effort text extraction for common office, text, PDF and image formats."""
    import io
    from pathlib import Path
    ext = Path(filename).suffix.lower()
    if ext == '.pdf':
        import fitz
        doc = fitz.open(stream=content, filetype='pdf')
        text = '\n'.join(page.get_text('text') for page in doc)
        if text.strip(): return text
        # OCR fallback for image-only PDFs; requires Tesseract installed on Windows.
        try:
            import pytesseract
            from PIL import Image
            import fitz
            chunks=[]
            for page in doc:
                pix=page.get_pixmap(matrix=fitz.Matrix(2,2), alpha=False)
                img=Image.open(io.BytesIO(pix.tobytes('png')))
                chunks.append(pytesseract.image_to_string(img))
            return '\n'.join(chunks)
        except Exception:
            return ''
    if ext in ('.docx',):
        from docx import Document
        d=Document(io.BytesIO(content)); lines=[p.text for p in d.paragraphs]
        for table in d.tables:
            lines.extend(' | '.join(c.text for c in row.cells) for row in table.rows)
        return '\n'.join(lines)
    if ext in ('.pptx',):
        from pptx import Presentation
        p=Presentation(io.BytesIO(content)); lines=[]
        for slide in p.slides:
            for shape in slide.shapes:
                if getattr(shape,'has_text_frame',False): lines.append(shape.text)
                if getattr(shape,'has_table',False):
                    lines.extend(' | '.join(c.text for c in row.cells) for row in shape.table.rows)
        return '\n'.join(lines)
    if ext in ('.xlsx','.xlsm','.xls'):
        try:
            from openpyxl import load_workbook
            wb=load_workbook(io.BytesIO(content),data_only=True,read_only=True)
            return '\n'.join(' | '.join(_s(v) for v in row if v is not None) for ws in wb.worksheets for row in ws.iter_rows(values_only=True))
        except Exception:
            import pandas as pd
            sheets=pd.read_excel(io.BytesIO(content),sheet_name=None,header=None)
            return '\n'.join(' | '.join(_s(v) for v in row if _s(v)) for df in sheets.values() for row in df.fillna('').values.tolist())
    if ext == '.csv':
        import csv
        return '\n'.join(' | '.join(row) for row in csv.reader(io.StringIO(content.decode('utf-8-sig',errors='replace'))))
    if ext in ('.txt','.md','.log','.json','.xml','.html','.htm','.rtf'):
        s=content.decode('utf-8-sig',errors='replace')
        if ext in ('.html','.htm'):
            from html import unescape
            s=re.sub(r'<[^>]+>',' ',s); return unescape(s)
        if ext=='.rtf': s=re.sub(r"\\'[0-9a-fA-F]{2}|\\[a-zA-Z]+-?\d* ?|[{}]",' ',s)
        return s
    
    if ext in ('.png', '.jpg', '.jpeg', '.tif', '.tiff', '.bmp', '.webp'):
        try:
            import io
            import pytesseract
            from PIL import Image, ImageOps, ImageEnhance, ImageFilter

            image = Image.open(io.BytesIO(content)).convert("RGB")

            # Enlarge image for better recognition of small quantities.
            image = image.resize(
                (image.width * 2, image.height * 2),
                Image.Resampling.LANCZOS
            )

            # Improve contrast and sharpen text.
            image = ImageOps.grayscale(image)
            image = ImageEnhance.Contrast(image).enhance(2.0)
            image = image.filter(ImageFilter.SHARPEN)

            return pytesseract.image_to_string(
                image,
                config="--oem 3 --psm 6"
            )

        except Exception as e:
            raise ValueError(
                "Image OCR requires Pillow, pytesseract and "
                "Tesseract OCR installed on Windows."
            ) from e


def _ocr_image_with_coordinates(content: bytes):
    """
    OCR an image while preserving word positions.

    Returns:
        text: OCR text reconstructed in visual reading order.
        word_count: Number of recognised words.
    """
    import io
    from collections import defaultdict
    from PIL import Image, ImageOps, ImageEnhance, ImageFilter
    import pytesseract
    from pytesseract import Output

    image = Image.open(io.BytesIO(content)).convert("RGB")

    # Improve recognition of small dimensions and quantities.
    image = image.resize(
        (image.width * 2, image.height * 2),
        Image.Resampling.LANCZOS
    )
    image = ImageOps.grayscale(image)
    image = ImageEnhance.Contrast(image).enhance(2.0)
    image = image.filter(ImageFilter.SHARPEN)

    best_data = None
    best_count = -1

    # Try two OCR segmentation modes and retain the result
    # containing the most recognised words.
    for psm in (6, 11):
        data = pytesseract.image_to_data(
            image,
            output_type=Output.DICT,
            config=f"--oem 3 --psm {psm}"
        )

        count = sum(
            1 for word in data["text"]
            if str(word).strip()
        )

        if count > best_count:
            best_data = data
            best_count = count

    if not best_data or best_count <= 0:
        return "", 0

    # Group words using Tesseract's detected line coordinates.
    grouped = defaultdict(list)

    for i, word in enumerate(best_data["text"]):
        word = str(word).strip()

        if not word:
            continue

        try:
            confidence = float(best_data["conf"][i])
        except (ValueError, TypeError):
            confidence = -1

        # Retain low-confidence words too: dimensions and quantities
        # can have lower OCR confidence than ordinary text.
        grouped[
            (
                best_data["block_num"][i],
                best_data["par_num"][i],
                best_data["line_num"][i],
            )
        ].append({
            "text": word,
            "left": int(best_data["left"][i]),
            "top": int(best_data["top"][i]),
            "width": int(best_data["width"][i]),
            "height": int(best_data["height"][i]),
            "confidence": confidence,
        })

    output_lines = []

    for key, words in grouped.items():
        words.sort(key=lambda item: item["left"])

        parts = []
        previous_right = None

        heights = [
            item["height"] for item in words
            if item["height"] > 0
        ]
        average_height = (
            sum(heights) / len(heights)
            if heights else 12
        )

        for item in words:
            if previous_right is not None:
                gap = item["left"] - previous_right

                # Preserve large horizontal gaps as column separators.
                if gap > average_height * 2.5:
                    parts.append(" | ")
                else:
                    parts.append(" ")

            parts.append(item["text"])
            previous_right = item["left"] + item["width"]

        output_lines.append((
            min(item["top"] for item in words),
            "".join(parts)
        ))

    # Restore top-to-bottom reading order.
    output_lines.sort(key=lambda item: item[0])

    text = "\n".join(line for _, line in output_lines)

    print("COORDINATE OCR WORD COUNT:", best_count)
    print("COORDINATE OCR LINE COUNT:", len(output_lines))

    return text, best_count


def _parse_text_job_single(text: str):
    """Map loosely formatted extracted text into Doorwin's editable job schema."""
    job=_base_job()
    patterns={
      'job_number':r'JOB\s*(?:ORDER\s*)?NO\.?\s*[:#\-]*\s*([^\n|]+)',
      'job_date':r'\bDATE\b\s*[:#\-]*\s*([^\n|]+)',
      'client_name':r'(?:NAME\s*OF\s*THE\s*CLIENT|CLIENT\s*NAME|CUSTOMER)\s*[:#\-]*\s*([^\n|]+)',
      'ref_erp':r'REF\s*ERP\s*[:#\-]*\s*([^\n|]+)', 'ref_po':r'REF\s*PO\s*[:#\-]*\s*([^\n|]+)',
      'ref_quotation':r'REF\s*QUO(?:TATION)?\s*[:#\-]*\s*([^\n|]+)', 'ref_person':r'REF\s*PERSON\s*[:#\-]*\s*([^\n|]+)'}
    for k,p in patterns.items():
        m=re.search(p,text,re.I)
        if m: job[k]=_s(m.group(1))
    job['job_date']=_date(job['job_date'])
    if job['client_name']:
        job['client_name']=re.sub(r'\s*DATE\s*:?\s*.*$', '', job['client_name'], flags=re.I).strip()

    # Layout-independent label/value extraction. This handles quotations where
    # PDF text extraction places each field label and its value on separate lines.
    raw_lines=[re.sub(r'\s+',' ',line).strip(' :\t') for line in text.splitlines()]
    raw_lines=[line for line in raw_lines if line]
    upper_lines=[line.upper() for line in raw_lines]

    def value_after(labels):
        labels=[x.upper() for x in labels]
        for i,line in enumerate(upper_lines):
            for label in labels:
                if label in line:
                    # Value may follow the label on the same line.
                    original=raw_lines[i]
                    pos=original.upper().find(label)
                    tail=original[pos+len(label):].strip(' :\t-')
                    if tail:
                        return tail
                    # Or occupy the next non-empty line.
                    if i+1 < len(raw_lines):
                        return raw_lines[i+1]
        return ''

    def first_number(value, default=None):
        m=re.search(r'(?<![A-Za-z])\d+(?:\.\d+)?',str(value))
        return _num(m.group(0),default) if m else default

    width=first_number(value_after(['Frame Opening Size Width (W)','Frame Opening Size Width','Opening Width']))
    height=first_number(value_after(['Frame Opening Size Height (H)','Frame Opening Size Height','Opening Height']))
    # Values may be printed as a block after the subject, even when all labels
    # appear at the beginning of the PDF text. Find the first plausible width
    # followed by a plausible height instead of assuming the next line is width.
    positional={}
    if not (width and height):
        start_idx=next((i for i,line in enumerate(upper_lines) if line.startswith('SUBJECT')), -1)
        numeric=[]
        for i in range(max(0,start_idx+1),len(raw_lines)):
            value=raw_lines[i].strip()
            if re.fullmatch(r"\d{2,4}(?:\.\d+)?",value):
                number=float(value)
                if 300 <= number <= 4000:
                    numeric.append((i,number))
        pair=None
        for a_pair,b_pair in zip(numeric,numeric[1:]):
            if b_pair[0] > a_pair[0] and 1000 <= b_pair[1] <= 4000:
                pair=(a_pair,b_pair); break
        if pair:
            width,height=pair[0][1],pair[1][1]
            vals=raw_lines[pair[1][0]+1:]
            stop=('BASIC PRICE','TOTAL PRICE','GRAND PRICE','SUMMARY','TOTAL QTY',
                  'TOTAL AMOUNT','PACKING CHARGES','GST','FACTORY ADDRESS',
                  'OFFICE ADDRESS','EMAIL','MOBILE','CIVIL WORK','DISPATCH')
            vals=[v for v in vals if not any(x in v.upper() for x in stop)]
            if len(vals)>=9:
                positional={'thickness':vals[0], 'door_sheet':vals[1],
                    'frame_sheet':vals[2], 'infill':vals[3], 'rebate_text':vals[4],
                    'quantity_text':vals[5], 'finish_text':vals[6],
                    'general_text':vals[7], 'shutter_text':vals[8]}
    if width and height:
        def field_value(labels, positional_key):
            found=value_after(labels)
            if found and any(token in found.upper() for token in ('FRAME OPENING','DOOR THICKNESS','SHEET THICKNESS','INFILL MATERIAL','REBATE SIZE','QTY','FINISH','DOOR TYPE','SHUTTER')):
                found=''
            return found or positional.get(positional_key,'')
        thickness=field_value(['Door thickness'],'thickness')
        door_sheet=field_value(['Sheet Thickness For Door'],'door_sheet')
        frame_sheet=field_value(['Sheet Thickness For Frame'],'frame_sheet')
        infill=field_value(['Infill Material Of the Door','Infill Material Of Door'],'infill')
        rebate_text=field_value(['Rebate Size'],'rebate_text')
        rebate_match=re.search(r'(\d+(?:\.\d+)?)\s*(?:x|X|×)',rebate_text)
        rebate=_num(rebate_match.group(1),100) if rebate_match else first_number(rebate_text,100)
        quantity=int(first_number(field_value(['Qty.','Quantity'],'quantity_text'),1) or 1)
        finish=field_value(['Finish'],'finish_text')
        general_type=field_value(['Door Type (General / Scientific / Fire / Lead)','Door Type'],'general_text')
        shutter=field_value(['Shutter - Single / Double / Triple','Shutter'],'shutter_text')
        if 'EQUAL' in shutter.upper() and 'UNEQUAL' in shutter.upper():
            shutter=positional.get('shutter_text',shutter)
        shutter_upper=shutter.upper()
        if 'TRIPLE' in shutter_upper:
            door_type='double_leaf_unequal'
        elif 'DOUBLE' in shutter_upper:
            door_type='double_leaf'
        elif 'FIRE' in general_type.upper():
            door_type='fire_rated'
        else:
            door_type='single_leaf'
        door={
            'door_no':'D1','description':shutter or general_type or 'Imported quotation door',
            'door_type':door_type,'width_mm':width,'height_mm':height,
            'rebate_mm':rebate,'opening':'','quantity':quantity,
            'door_thickness':thickness,'door_sheet_thickness':door_sheet,
            'frame_sheet_thickness':frame_sheet,'infill_material':infill,
            'finish':finish,'general_type':general_type,'shutter_type':shutter,
        }
        job['doors']=[door]
        job['powder_colour']=finish
        job['job_description']=value_after(['SUBJECT']) or shutter or job['job_description']
        job['ref_quotation']=job['ref_quotation'] or (re.search(r'QUO(?:TATION)?\s*[:#-]?\s*([A-Z0-9/._-]+)',text,re.I).group(1) if re.search(r'QUO(?:TATION)?\s*[:#-]?\s*([A-Z0-9/._-]+)',text,re.I) else '')
        job['job_number']=job['job_number'] or job['ref_quotation']

        
        # Hardware rows: extract quantity only from the END of the row.
        # Numbers inside product descriptions (SS304, 101x76x3, 100A, 70mm)
        # must never be interpreted as quantities.
        hardware = []
        hardware_terms = (
            'BALL BEARING BUTT HINGES',
            'MORTISE SASH LOCK',
            'KEY CYLINDER',
            'LEVER HANDLE',
            'DOOR CLOSER',
            'PANIC BAR',
            'TOWER BOLT',
            'DOOR STOPPER',
            'D HANDLE',
            'DROP',
        )

        stop_terms = (
            'BASIC PRICE PER HARDWARE',
            'TOTAL PRICE',
            'GRAND PRICE',
            'SUMMARY',
            'TOTAL QTY',
            'TOTAL AMOUNT',
            'PACKING CHARGES',
            'GST',
            'FACTORY ADDRESS',
            'OFFICE ADDRESS',
        )

        i = 0
        while i < len(raw_lines):
            line = raw_lines[i]
            upper_line = line.upper()

            if any(term in upper_line for term in stop_terms):
                if hardware:
                    break
                i += 1
                continue

            if not any(term in upper_line for term in hardware_terms):
                i += 1
                continue

            description_line = line.strip()
            quantity = None

            # Format 1: Description + quantity + price on the same line.
            # Example: Lever Handle-Dorset/Make 1 1,150.0
            match = re.search(
                r'\s+(\d+)\s+([\d,]+(?:\.\d{1,2})?)\s*$',
                description_line
            )

            if match:
                quantity = int(match.group(1))
                description = description_line[:match.start()].strip()

            else:
                # Format 2: Description + quantity on the same line.
                match = re.search(r'\s+(\d+)\s*$', description_line)

                if match:
                    quantity = int(match.group(1))
                    description = description_line[:match.start()].strip()

                else:
                    # Format 3: PDF has wrapped the quantity onto the next line.
                    # Accept only a numeric-only continuation line.
                    description = description_line

                    if i + 1 < len(raw_lines):
                        next_line = raw_lines[i + 1].strip()

                        next_match = re.fullmatch(
                            r'(\d+)(?:\s+([\d,]+(?:\.\d{1,2})?))?',
                            next_line
                        )

                        if next_match:
                            quantity = int(next_match.group(1))
                            i += 1

            # Do not guess a quantity from numbers embedded in a description.
            if quantity is not None and description:
                hardware.append({
                    'description': description,
                    'quantity': quantity,
                    'quantity_basis': 'per_door',
                    'kind': 'hardware',
                    'scope': 'our_scope',
                })

            i += 1

        job['hardware_schedule'] = hardware


    desc=''
    for line in text.splitlines():
        if ('LEAF' in line.upper() or 'FIRE RATED' in line.upper()) and not any(x in line.upper() for x in ('DOOR NO','DOOR SIZE')):
            desc=line.strip(); job['job_description']=job['job_description'] or desc
        # Common free-form row: serial, door id, width, height, rebate, opening, qty.
        m=re.search(r'(?:^|\s)([A-Z]{1,5}[-/]\d+[A-Z]?)\s+([\d,.]+)\s*[xX×]\s*([\d,.]+)(?:\s+([\d,.]+))?(?:\s+(RH|LH|R\s*/\s*H|L\s*/\s*H))?(?:\s+([\d,.]+))?',line,re.I)
        if m:
            vals=[_num(m.group(i)) for i in (2,3,4,6)]
            if vals[0] and vals[1]:
                u=desc.upper(); typ='double_leaf_unequal' if 'UNEQUAL' in u else 'double_leaf' if 'DOUBLE' in u else 'fire_rated' if 'FIRE' in u else 'single_leaf'
                job['doors'].append({'door_no':m.group(1),'description':desc,'door_type':typ,'width_mm':vals[0],'height_mm':vals[1], 'rebate_mm':vals[2] or 125,'opening':m.group(5) or '', 'quantity':int(vals[3] or 1)})
    # De-duplicate repeated PDF page/table rows.
    seen=set(); job['doors']=[d for d in job['doors'] if not (d['door_no'].upper() in seen or seen.add(d['door_no'].upper()))]
    if not job['doors']: job['extraction_warning']='File text was extracted, but no door rows could be confidently mapped. Use the review screen to add rows or provide a clearer source.'
    return job




def parse_text_job(text: str):
    """Generic text parser with multi-door label-column support."""

    job = _parse_text_job_single(text)

    if not isinstance(job, dict):
        job = _base_job()

    lines = [
        re.sub(r"\s+", " ", x).strip()
        for x in str(text or "").splitlines()
        if x.strip()
    ]
    upper = [x.upper() for x in lines]

    def read_label_values(labels, numeric=False):
        labels_u = [x.upper() for x in labels]

        stop_words = (
            "FRAME OPENING SIZE",
            "DOOR THICKNESS",
            "SHEET THICKNESS",
            "INFILL MATERIAL",
            "REBATE SIZE",
            "QTY",
            "QUANTITY",
            "FINISH",
            "DOOR TYPE",
            "SHUTTER",
            "BASIC PRICE",
            "TOTAL PRICE",
            "GRAND PRICE",
            "SUMMARY",
            "HARDWARE",
            "GST",
            "PACKING CHARGES",
        )

        for i, line in enumerate(upper):
            label = next(
                (x for x in labels_u if x in line),
                None
            )

            if not label:
                continue

            original = lines[i]
            position = original.upper().find(label)

            tail = original[position + len(label):].strip(" :\t=-")

            collected = []

            if tail:
                collected.append(tail)

            # Continue reading values from following lines,
            # even when the first value is on the label line.
            for j in range(i + 1, len(lines)):
                candidate = upper[j]

                if any(word in candidate for word in stop_words):
                    break

                collected.append(lines[j])

            if numeric:
                result = []

                for value in collected:
                    matches = re.findall(
                        r"(?<![A-Za-z])\d+(?:\.\d+)?",
                        value
                    )

                    for number in matches:
                        parsed = _num(number)
                        if parsed is not None:
                            result.append(parsed)

                return result

            return [value for value in collected if value]

        return []

    # Extract door dimensions and quantities.
    widths = read_label_values(
        [
            "Frame Opening Size Width (W)",
            "Frame Opening Size Width",
            "Opening Width"
        ],
        True
    )

    heights = read_label_values(
        [
            "Frame Opening Size Height (H)",
            "Frame Opening Size Height",
            "Opening Height"
        ],
        True
    )

    quantities = read_label_values(
        ["Qty.", "Quantity"],
        True
    )

    count = min(len(widths), len(heights))

    if count > 1:

        base = job["doors"][0] if job.get("doors") else {}

        def vals(labels):
            return read_label_values(labels, False)

        thickness = vals(["Door thickness"])
        door_sheet = vals(["Sheet Thickness For Door"])
        frame_sheet = vals(["Sheet Thickness For Frame"])

        infill = vals([
            "Infill Material Of the Door",
            "Infill Material Of Door"
        ])

        rebates = vals(["Rebate Size"])
        finishes = vals(["Finish"])

        generals = vals([
            "Door Type (General / Scientific / Fire / Lead)",
            "Door Type"
        ])

        shutters = vals([
            "Shutter - Single / Double / Triple",
            "Shutter"
        ])

        def at(items, i, default=""):
            return (
                items[i]
                if i < len(items)
                else (items[0] if len(items) == 1 else default)
            )

        doors = []

        for i in range(count):

            rtext = at(
                rebates,
                i,
                str(base.get("rebate_mm", 100))
            )

            rm = re.search(r"(\d+(?:\.\d+)?)", rtext)

            # Do not silently reuse the first door's quantity
            # when multiple door quantities are expected.
            if i < len(quantities):
                q = quantities[i]
            elif len(quantities) == 1:
                q = quantities[0]
            else:
                q = base.get("quantity", 1)

            g = at(
                generals,
                i,
                base.get("general_type", "")
            )

            sh = at(
                shutters,
                i,
                base.get(
                    "shutter_type",
                    base.get("description", "")
                )
            )

            doors.append({
                **base,
                "door_no": f"D{i + 1}",
                "description": (
                    sh or g or
                    base.get("description", "Imported quotation door")
                ),
                "door_type": _classification(sh, g),
                "width_mm": widths[i],
                "height_mm": heights[i],
                "quantity": int(q or 1),
                "rebate_mm": (
                    _num(rm.group(1), 100)
                    if rm else base.get("rebate_mm", 100)
                ),
                "door_thickness": at(
                    thickness, i,
                    base.get("door_thickness", "")
                ),
                "door_sheet_thickness": at(
                    door_sheet, i,
                    base.get("door_sheet_thickness", "")
                ),
                "frame_sheet_thickness": at(
                    frame_sheet, i,
                    base.get("frame_sheet_thickness", "")
                ),
                "infill_material": at(
                    infill, i,
                    base.get("infill_material", "")
                ),
                "finish": at(
                    finishes, i,
                    base.get("finish", "")
                ),
                "general_type": g,
                "shutter_type": sh,
            })

        job["doors"] = doors

        job["powder_colour"] = next(
            (
                d.get("finish")
                for d in doors
                if d.get("finish")
            ),
            job.get("powder_colour", "")
        )

    # Always return a dictionary.
    return job


def _normalise_upload_filename(filename) -> str:
    """Convert UploadFile names and path-like values safely to text.

    Some callers accidentally pass the filename as bytes. pathlib.Path does not
    accept bytes, so decode it before asking for the extension.
    """
    import os
    if isinstance(filename, bytes):
        filename = os.fsdecode(filename)
    elif not isinstance(filename, (str, os.PathLike)):
        filename = str(filename or "upload")
    return os.fsdecode(os.fspath(filename))



def _ocr_pdf_text(content: bytes) -> str:
    """OCR every page of a scanned PDF using Tesseract."""
    import io
    import fitz
    import pytesseract
    from PIL import Image

    doc = fitz.open(stream=content, filetype="pdf")
    pages = []

    try:
        for page_number, page in enumerate(doc, start=1):
            # Render at 300 DPI for better recognition of dimensions and quantities.
            pix = page.get_pixmap(
                matrix=fitz.Matrix(3, 3),
                colorspace=fitz.csRGB,
                alpha=False
            )

            image = Image.open(io.BytesIO(pix.tobytes("png")))

            page_text = pytesseract.image_to_string(
                image,
                config="--oem 3 --psm 6"
            )

            if page_text.strip():
                pages.append(
                    f"\n--- OCR PAGE {page_number} ---\n{page_text}"
                )

    finally:
        doc.close()

    return "\n".join(pages)





def _positioned_hardware_rows(items):
    """Extract hardware descriptions and quantities using OCR coordinates."""
    if not items:
        return []

    items = sorted(items, key=lambda item: (item[2], item[1]))

    rows = []

    for item in items:
        if not rows or abs(item[2] - rows[-1]["y"]) > 8:
            rows.append({"y": item[2], "items": [item]})
        else:
            rows[-1]["items"].append(item)

    header_index = None
    qty_x = None
    right_boundary = None

    qty_labels = {"QTY", "QTY.", "QUANTITY", "QTY:", "QUANTITY:"}
    desc_labels = {
        "DESCRIPTION", "PARTICULARS", "ITEM",
        "ITEMS", "HARDWARE", "MATERIAL"
    }

    for i, row in enumerate(rows):
        header_items = sorted(row["items"], key=lambda x: x[1])

        labels = [
            (x[0].strip().upper().rstrip(":"), x[1])
            for x in header_items
        ]

        qty_headers = [
            (label, x) for label, x in labels
            if label in qty_labels
        ]

        has_desc = any(
            label in desc_labels for label, _ in labels
        )

        nearby_title = any(
            "HARDWARE" in " ".join(x[0] for x in rows[j]["items"]).upper()
            for j in range(max(0, i - 2), i + 1)
        )

        if qty_headers and (has_desc or nearby_title):
            header_index = i
            qty_x = qty_headers[0][1]

            next_headers = [
                x for label, x in labels if x > qty_x
            ]

            if next_headers:
                right_boundary = (qty_x + min(next_headers)) / 2

            break

    if header_index is None:
        return []

    extracted = []

    for row in rows[header_index + 1:]:
        row_items = sorted(row["items"], key=lambda x: x[1])

        row_text = " ".join(x[0] for x in row_items).upper()

        if any(marker in row_text for marker in (
            "BASIC PRICE PER HARDWARE",
            "TOTAL PRICE PER DOOR",
            "GRAND PRICE",
            "GRAND TOTAL",
            "POWDER COATING"
        )):
            break

        desc_items = [
            x for x in row_items if x[1] < qty_x
        ]

        if len(desc_items) > 1 and re.fullmatch(
            r"\d+\.?", desc_items[0][0].strip()
        ):
            desc_items = desc_items[1:]

        description = " ".join(
            x[0] for x in desc_items
        ).strip(" :-|")

        if not description:
            continue

        if description.upper() in (
            "HARDWARE", "DESCRIPTION", "PARTICULARS",
            "ITEM", "S.NO", "S.NO."
        ):
            continue

        candidates = []

        for token, x, _y in row_items:
            if x < qty_x - 24:
                continue

            if right_boundary is not None and x >= right_boundary:
                continue

            cleaned = token.strip().replace(",", "")

            if re.fullmatch(r"\d+(?:\.0+)?", cleaned):
                value = _num(cleaned)

                if value is not None and value >= 0:
                    candidates.append((abs(x - qty_x), value))

        if not candidates:
            continue

        quantity = min(candidates, key=lambda pair: pair[0])[1]

        extracted.append({
            "description": description,
            "quantity": quantity,
            "value": "",
            "specification": "",
            "kind": (
                "material"
                if any(k in description.upper() for k in ("INFILL", "PACKING"))
                else "hardware"
            ),
            "quantity_basis": "job_total",
            "scope": "our_scope",
        })

    return extracted




def _positioned_ocr_lines(data):
    """
    Reconstruct OCR text lines from pytesseract.image_to_data()
    while preserving word positions.
    Returns: [(text, x_center, y_center), ...]
    """
    if not data or "text" not in data:
        return []

    grouped = {}

    for i, raw_text in enumerate(data["text"]):
        text = str(raw_text).strip()
        if not text:
            continue

        try:
            confidence = float(data["conf"][i])
        except (ValueError, TypeError, KeyError):
            confidence = -1

        if confidence < 0:
            continue

        key = (
            data["block_num"][i],
            data["par_num"][i],
            data["line_num"][i],
        )

        left = int(data["left"][i])
        top = int(data["top"][i])
        width = int(data["width"][i])
        height = int(data["height"][i])

        grouped.setdefault(key, []).append({
            "text": text,
            "left": left,
            "top": top,
            "width": width,
            "height": height,
        })

    positioned = []

    for words in grouped.values():
        words.sort(key=lambda word: word["left"])

        line_text = " ".join(word["text"] for word in words)

        x_center = sum(
            word["left"] + word["width"] / 2
            for word in words
        ) / len(words)

        y_center = sum(
            word["top"] + word["height"] / 2
            for word in words
        ) / len(words)

        positioned.append((line_text, x_center, y_center))

    positioned.sort(key=lambda item: item[2])

    return positioned




def parse_any(filename: str, content: bytes):
    """Parse uploaded files, using OCR when PDF text extraction finds no doors."""

    filename = _normalise_upload_filename(filename)

    if isinstance(content, bytearray):
        content = bytes(content)

    if not isinstance(content, bytes):
        raise TypeError("Uploaded file content must be bytes")

    ext = Path(filename).suffix.lower()

    # Parse both modern Excel files and legacy .xls workbooks.
    if ext in (".xlsx", ".xlsm", ".xls"):
        try:
            excel_content = content
            if ext == ".xls":
                # openpyxl cannot read the legacy BIFF .xls format.
                # Convert its cell values in memory, then reuse the same
                # Doorwin worksheet parser so rebate and both shutter rows
                # are mapped through one consistent code path.
                import io
                import xlrd
                from openpyxl import Workbook

                source_book = xlrd.open_workbook(file_contents=content)
                converted_book = Workbook()
                converted_book.remove(converted_book.active)

                for source_sheet in source_book.sheets():
                    target_sheet = converted_book.create_sheet(source_sheet.name)
                    for row_index in range(source_sheet.nrows):
                        for col_index in range(source_sheet.ncols):
                            value = source_sheet.cell_value(row_index, col_index)
                            if value == "":
                                value = None
                            target_sheet.cell(
                                row=row_index + 1,
                                column=col_index + 1,
                                value=value
                            )

                output = io.BytesIO()
                converted_book.save(output)
                excel_content = output.getvalue()

            result = parse_excel(excel_content)
            if isinstance(result, dict) and result.get("doors"):
                result["source_format"] = "xls" if ext == ".xls" else "xlsx"
                return result

        except Exception as exc:
            print("EXCEL PARSER ERROR:", exc)

    if ext == ".pdf":

        # First try all existing specialised and normal PDF parsers.
        try:
            result = parse_pdf(content)

            print(
                "PDF PARSER RESULT:",
                "Doors:", len(result.get("doors", [])),
                "Hardware:", len(result.get("hardware_schedule", []))
            )

            if isinstance(result, dict) and result.get("doors"):
                return result

        except Exception as exc:
            print("PDF PARSER ERROR:", exc)

        # Second: extract selectable PDF text.
        try:
            native_text = _extract_text_from_file(filename, content)
        except Exception as exc:
            print("PDF TEXT EXTRACTION ERROR:", exc)
            native_text = ""

        print("NATIVE PDF TEXT LENGTH:", len(native_text))

        native_result = parse_text_job(native_text)
        native_result = _apply_explicit_shutter_classification(native_result, native_text)

        if native_result.get("doors"):
            native_result["source_format"] = "pdf"
            native_result["extracted_text_preview"] = native_text[:12000]
            return native_result

        # Third: OCR fallback.
        # This also handles PDFs where the header is selectable text
        # but the actual door schedule is an embedded image.
        try:
            ocr_text = _ocr_pdf_text(content)

            print("OCR TEXT LENGTH:", len(ocr_text))
            print("OCR TEXT PREVIEW:", ocr_text[:3000])

        except Exception as exc:
            print("PDF OCR ERROR:", exc)

            native_result["source_format"] = "pdf"
            native_result["extracted_text_preview"] = native_text[:12000]
            native_result["extraction_warning"] = (
                "No door rows were detected in the PDF text. "
                "OCR could not run. Install Pillow, pytesseract and "
                "the Tesseract OCR application on Windows. "
                f"OCR error: {exc}"
            )
            return native_result

        # Combine both sources because a PDF can contain a mixture
        # of selectable text and scanned image pages.
        combined_text = "\n".join(
            part for part in (native_text, ocr_text) if part.strip()
        )

        ocr_result = parse_text_job(combined_text)
        ocr_result = _apply_explicit_shutter_classification(ocr_result, combined_text)

        ocr_result["source_format"] = "pdf"
        ocr_result["extracted_text_preview"] = combined_text[:12000]

        if ocr_result.get("doors"):
            ocr_result["extraction_warning"] = (
                f"OCR extracted {len(ocr_result['doors'])} door row(s). "
                "Please verify dimensions, door quantities and hardware "
                "before saving."
            )
            return ocr_result

        ocr_result["extraction_warning"] = (
            "The PDF was processed using normal text extraction and OCR, "
            "but no door rows could be confidently identified. "
            "Check the extracted text preview and verify the PDF image quality."
        )

        return ocr_result

    
    
    # Coordinate-aware OCR for JPEG, PNG and other image files.
    if ext in (".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp"):
        try:
            import io
            import pytesseract
            from PIL import Image, ImageOps, ImageEnhance, ImageFilter

            # IMPORTANT:
            # Use the previous OCR reconstruction that preserves
            # horizontal gaps between the seven door columns.
            extracted, word_count = _ocr_image_with_coordinates(content)

            print("IMAGE OCR WORD COUNT:", word_count)
            print("IMAGE OCR TEXT LENGTH:", len(extracted))
            print("IMAGE OCR PREVIEW:", extracted[:5000])

            # Keep a second OCR pass as an additional candidate.
            image = Image.open(io.BytesIO(content)).convert("RGB")
            image = ImageOps.grayscale(image)
            image = ImageOps.autocontrast(image)
            image = ImageEnhance.Contrast(image).enhance(1.35)

            if image.width < 1800:
                scale = 1800 / image.width
                image = image.resize(
                    (1800, int(image.height * scale)),
                    Image.Resampling.LANCZOS
                )

            image = image.filter(ImageFilter.SHARPEN)

            plain_text = pytesseract.image_to_string(
                image,
                config="--oem 3 --psm 6"
            )

            # Parse both OCR results independently.
            candidates = []

            if extracted.strip():
                candidates.append(parse_text_job(extracted))

            if plain_text.strip():
                candidates.append(parse_text_job(plain_text))

            # Select the candidate with the greatest number of door rows.
            result = max(
                candidates,
                key=lambda item: len(item.get("doors", [])),
                default=_base_job()
            )

            if not isinstance(result, dict):
                raise ValueError("Image parser did not return a valid job.")

            # Extract hardware independently.
            # Hardware must never overwrite or reduce the door rows.
            data = pytesseract.image_to_data(
                image,
                output_type=pytesseract.Output.DICT,
                config="--oem 3 --psm 11"
            )

            positioned = []

            for i, raw in enumerate(data.get("text", [])):
                token = str(raw).strip()

                if not token:
                    continue

                try:
                    confidence = float(data["conf"][i])
                except (ValueError, TypeError, IndexError):
                    confidence = -1

                if confidence < 0:
                    continue

                x = (
                    int(data["left"][i])
                    + int(data["width"][i]) / 2
                )

                y = (
                    int(data["top"][i])
                    + int(data["height"][i]) / 2
                )

                positioned.append((token, x, y))

            image_hardware = _positioned_hardware_rows(positioned)

            # Only update hardware if actual hardware rows were detected.
            if image_hardware:
                result["hardware_schedule"] = image_hardware

            result["source_format"] = ext.lstrip(".")
            result["extracted_text_preview"] = (
                extracted or plain_text
            )[:12000]

            door_count = len(result.get("doors", []))
            hardware_count = len(result.get("hardware_schedule", []))

            result["total_door_rows"] = door_count
            result["total_door_quantity"] = sum(
                int(d.get("quantity", 1) or 1)
                for d in result.get("doors", [])
            )

            if not door_count:
                result["extraction_warning"] = (
                    "Image OCR recognised the file, but door columns "
                    "could not be mapped. Check the extracted text preview."
                )
            else:
                result["extraction_warning"] = (
                    f"OCR detected {door_count} door row(s) and "
                    f"{hardware_count} hardware line(s). "
                    "Verify dimensions and quantities before saving."
                )

               

            print("FINAL IMAGE DOOR ROWS:", door_count)
            print("FINAL IMAGE HARDWARE ROWS:", hardware_count)

            return result

        except Exception as exc:
            import traceback
            traceback.print_exc()

            raise ValueError(
                f"Image OCR failed: {type(exc).__name__}: {exc}"
            ) from exc










