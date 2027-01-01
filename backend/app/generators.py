from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle,
    Paragraph, Spacer, PageBreak, KeepTogether
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from xml.sax.saxutils import escape
import re
from datetime import datetime
from .config import OUTPUT_DIR, load_json, DEFAULT_HARDWARE, DEFAULT_RULES


def _safe_job_filename(job_number):
    value = re.sub(r"[^A-Za-z0-9._-]+", "_", str(job_number or "job_order")).strip("._")
    return value or "job_order"

def _display_date(value):
    value = str(value or "")
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(value[:10], fmt).strftime("%d-%m-%Y")
        except ValueError:
            pass
    return value

def get_door_value(d, new_key, old_key=None, default=""):
    value = d.get(new_key)
    if value is None and old_key:
        value = d.get(old_key)
    return default if value is None else value


def get_leaf_display_values(
    d,
    width_1_key,
    height_1_key,
    width_2_key,
    height_2_key,
    old_width_key=None,
    old_height_key=None
):
    """Return display strings for one or two leaves.

    Reads calculated nested ``shutters`` first and falls back to the
    flat fields used by older/imported job records.
    """
    shutters = d.get("shutters") or []
    if not isinstance(shutters, list):
        shutters = []

    is_shutter = width_1_key == "shutter_1_width_mm"
    is_blank_p = width_1_key == "blank_1_width_mm"
    is_blank_l = width_1_key == "blank_l_1_width_mm"

    def value_from(mapping, *keys):
        if not isinstance(mapping, dict):
            return ""
        for key in keys:
            value = mapping.get(key)
            if value is not None and value != "":
                return value
        return ""

    first = shutters[0] if len(shutters) > 0 else {}
    second = shutters[1] if len(shutters) > 1 else {}

    if is_shutter:
        width_1 = value_from(first, "shutter_width_mm", "width_mm", "width") or value_from(d, width_1_key, old_width_key)
        height_1 = value_from(first, "shutter_height_mm", "height_mm", "height") or value_from(d, height_1_key, old_height_key)
        width_2 = value_from(second, "shutter_width_mm", "width_mm", "width") or value_from(d, width_2_key)
        height_2 = value_from(second, "shutter_height_mm", "height_mm", "height") or value_from(d, height_2_key)
    elif is_blank_p:
        width_1 = value_from(first, "blank_width_mm", "blank_p_width_mm", "blank_width", "width_mm") or value_from(d, width_1_key, old_width_key)
        height_1 = value_from(first, "blank_height_mm", "blank_p_height_mm", "blank_height", "height_mm") or value_from(d, height_1_key, old_height_key)
        width_2 = value_from(second, "blank_width_mm", "blank_p_width_mm", "blank_width", "width_mm") or value_from(d, width_2_key)
        height_2 = value_from(second, "blank_height_mm", "blank_p_height_mm", "blank_height", "height_mm") or value_from(d, height_2_key)
    elif is_blank_l:
        width_1 = value_from(first, "blank_l_width_mm", "blank_l_width") or value_from(d, width_1_key, old_width_key)
        height_1 = value_from(first, "blank_l_height_mm", "blank_l_height") or value_from(d, height_1_key, old_height_key)
        width_2 = value_from(second, "blank_l_width_mm", "blank_l_width") or value_from(d, width_2_key)
        height_2 = value_from(second, "blank_l_height_mm", "blank_l_height") or value_from(d, height_2_key)
    else:
        width_1 = value_from(d, width_1_key, old_width_key)
        height_1 = value_from(d, height_1_key, old_height_key)
        width_2 = value_from(d, width_2_key)
        height_2 = value_from(d, height_2_key)

    try:
        leaf_count = int(d.get("leaf_count") or 0)
    except (TypeError, ValueError):
        leaf_count = 0

    raw_door_type = str(
        d.get("door_type") or d.get("hardware_category") or ""
    ).strip().lower()
    normalized_door_type = re.sub(r"[\s-]+", "_", raw_door_type)
    compact_door_type = re.sub(r"[^a-z]", "", raw_door_type)

    # A concatenated dropdown-option list is not a real classification.
    if (
        "singleleaf" in compact_door_type
        and "doubleequal" in compact_door_type
        and "doubleunequal" in compact_door_type
    ):
        is_double = False
    # A clear imported description such as "Double Door" corrects a
    # stale single_leaf default. Fire-rated remains single-leaf.
    elif normalized_door_type in {
        "fire_rated", "fire_rating", "fire_door", "firerated"
    }:
        is_double = False
    elif re.search(r"\bdoubl?e\s+(?:door|leaf)\b", str(d.get("description") or "").lower()):
        is_double = True
    # Explicit single classification overrides stale leaf counts and
    # placeholder second-leaf columns when description is not clearly double.
    elif normalized_door_type in {"single_leaf", "single"}:
        is_double = False
    elif normalized_door_type in {
        "double_leaf", "double_leaf_equal", "double_equal",
        "double_leaf_unequal", "double_unequal", "unequal_double"
    }:
        is_double = True
    else:
        second_leaf = shutters[1] if len(shutters) > 1 else {}
        has_second_nested_leaf = isinstance(second_leaf, dict) and any(
            second_leaf.get(key) not in (None, "")
            for key in (
                "shutter_width_mm", "shutter_height_mm", "width_mm",
                "height_mm", "blank_width_mm", "blank_height_mm"
            )
        )
        is_double = (
            leaf_count >= 2
            or has_second_nested_leaf
            or width_2 not in (None, "")
            or height_2 not in (None, "")
        )

    try:
        quantity = int(d.get("quantity") or 1)
    except (TypeError, ValueError):
        quantity = 1

    if is_double:
        return (
            f"S1: {width_1 or ''}\nS2: {width_2 or ''}",
            f"S1: {height_1 or ''}\nS2: {height_2 or ''}",
            f"S1: {quantity}\nS2: {quantity}"
        )

    return width_1, height_1, quantity


def get_shutter_values(d):
    return [
        get_door_value(d, "shutter_1_width_mm", "shutter_width_mm"),
        get_door_value(d, "shutter_1_height_mm", "shutter_height_mm"),
        get_door_value(d, "blank_1_width_mm", "blank_width_mm"),
        get_door_value(d, "blank_1_height_mm", "blank_height_mm"),
        d.get("shutter_2_width_mm") or "",
        d.get("shutter_2_height_mm") or "",
        d.get("blank_2_width_mm") or "",
        d.get("blank_2_height_mm") or "",
    ]


# Hardware quantity rules (keep in sync with the frontend preview):
#   * Normal per-door items  = quantity x total door quantity.
#   * Hinges                 = automatic, from door height / leaf type.
#   * D-handle (double / single side) = 1 per single door, 2 per double door.
#   * Job-total items        = quantity stays exactly as entered.
D_HANDLES_PER_SINGLE_DOOR = 1
D_HANDLES_PER_DOUBLE_DOOR = 2
_D_HANDLE_RE = re.compile(r"\bd[\s._-]*handle", re.IGNORECASE)


def _d_handle_rate(value, default):
    """Editable D-handle count per door; blank / invalid / negative -> default."""
    if value is None or str(value).strip() == "":
        return default
    try:
        rate = float(value)
    except (TypeError, ValueError):
        return default
    return rate if rate >= 0 else default


def _is_d_handle(description):
    # Any D-handle row (double side or single side) follows the same rule.
    return bool(_D_HANDLE_RE.search(str(description or "")))


def _is_double_door(door):
    """True when the door row is a double-leaf door (used for the D-handle count only)."""
    raw_type = str(
        door.get("door_type") or door.get("hardware_category") or ""
    ).strip().lower()
    normalized_type = re.sub(r"[\s-]+", "_", raw_type)

    if normalized_type in {
        "fire_rated", "fire_rating", "fire_door", "firerated"
    }:
        return False
    if re.search(r"\bdoubl?e\s+(?:door|leaf)\b", str(door.get("description") or "").lower()):
        return True
    if normalized_type in {"single_leaf", "single"}:
        return False
    if normalized_type in {
        "double_leaf", "double_leaf_equal", "double_equal",
        "double_leaf_unequal", "double_unequal", "unequal_double"
    }:
        return True
    try:
        return int(door.get("leaf_count") or 0) >= 2
    except (TypeError, ValueError):
        return False


def _hinges_for_door(door, hinge_rules):
    """Return hinge count for one door using its height and leaf category."""
    try:
        height = float(door.get("height_mm") or door.get("height") or 0)
    except (TypeError, ValueError):
        height = 0
    threshold = float(hinge_rules.get("height_threshold_mm", 2300))
    raw_type = str(
        door.get("door_type") or door.get("hardware_category") or ""
    ).strip().lower()
    normalized_type = re.sub(r"[\s-]+", "_", raw_type)

    if normalized_type in {
        "fire_rated", "fire_rating", "fire_door", "firerated"
    }:
        is_double = False
    elif re.search(r"\bdoubl?e\s+(?:door|leaf)\b", str(door.get("description") or "").lower()):
        is_double = True
    elif normalized_type in {"single_leaf", "single"}:
        is_double = False
    elif normalized_type in {
        "double_leaf", "double_leaf_equal", "double_equal",
        "double_leaf_unequal", "double_unequal", "unequal_double"
    }:
        is_double = True
    else:
        is_double = int(door.get("leaf_count") or 0) >= 2
    if height > threshold:
        key = "double_leaf_above_threshold" if is_double else "single_leaf_above_threshold"
    else:
        key = "double_leaf_at_or_below_threshold" if is_double else "single_leaf_at_or_below_threshold"
    return int(hinge_rules.get(key, 8 if is_double and height > threshold else 6 if is_double else 4 if height > threshold else 3))


def _total_hinge_quantity(job):
    rules = load_json("calculation_rules.json", DEFAULT_RULES)
    hinge_rules = rules.get("hinges", DEFAULT_RULES.get("hinges", {}))
    total = 0
    for door in job.get("doors", []):
        try:
            door_qty = int(door.get("quantity") or 1)
        except (TypeError, ValueError):
            door_qty = 1
        total += _hinges_for_door(door, hinge_rules) * max(door_qty, 0)
    return total




def _normalise_scope(value):
    """Convert hardware scope values into consistent internal values."""
    value = str(value or "").strip().lower()
    value = re.sub(r"[\s-]+", "_", value)

    if value in ("client_scope", "client", "customer_scope"):
        return "client_scope"

    return "our_scope"




def _normalise_hardware_record(item):
    """Return a clean hardware record from calculations.py output."""
    if not isinstance(item, dict):
        return None
    description = str(item.get("description") or "").strip()
    if not description:
        return None
    return {
        "description": description,
        "quantity": item.get("total_quantity", item.get("quantity", "")),
        "value": item.get("value", ""),
        "specification": item.get("specification", ""),
        "kind": item.get("kind") or "hardware",
        "scope": _normalise_scope(item.get("scope")),
        "quantity_basis": item.get("quantity_basis") or "per_door",
    }


def _merge_calculated_hardware(door_rows):
    """Merge hardware already calculated per door row; do not multiply again."""
    merged = {}
    order = []
    for door in door_rows or []:
        items = door.get("hardware") or []
        if not isinstance(items, list):
            continue
        for raw in items:
            item = _normalise_hardware_record(raw)
            if not item:
                continue

            key = tuple(str(item.get(k, "")) for k in (
                "description", "value", "specification", "kind", "scope",
                "quantity_basis"
            ))
            if key not in merged:
                merged[key] = dict(item)
                order.append(key)
            else:
                basis = str(item.get("quantity_basis") or "").lower()
                if basis not in ("job_total", "total", "job"):
                    old = merged[key].get("quantity", "")
                    new = item.get("quantity", "")
                    try:
                        merged[key]["quantity"] = float(old or 0) + float(new or 0)
                    except (TypeError, ValueError):
                        if not str(old).strip():
                            merged[key]["quantity"] = new
            # Job-total quantities are entered once for the entire job.
    result = []
    for key in order:
        item = merged[key]
        quantity = item.get("quantity")
        if isinstance(quantity, float) and quantity.is_integer():
            item["quantity"] = int(quantity)
        result.append(item)
    return result


def _calculated_job_hardware(rows):
    """Use the consolidated list attached by calculate_job(), when available."""
    for door in rows or []:
        items = door.get("job_hardware_total")
        if isinstance(items, list):
            return [
                clean for raw in items
                if (clean := _normalise_hardware_record(raw)) is not None
            ]
    return None


def _hardware_records(job, page_doors=None, page_index=None, total_pages=None, all_page_doors=None, calculated_rows=None):
    """Build hardware lines for the whole job or for one PDF page.

    Per-door rows are multiplied by the physical door quantity on the current
    page. Job-total rows are shown once (on the final PDF page) so a repeated
    page schedule does not duplicate the grand total. Hinges are recalculated
    from only the doors on the current page.
    """
    all_doors = job.get("doors") or []
    doors = all_doors if page_doors is None else (page_doors or [])

    # Hardware schedule quantities are source quantities. The selected
    # quantity_basis (per_door or job_total) is descriptive only here: do not
    # multiply, split, or otherwise recalculate imported/user-entered values.
    # Automatic hinges remain the one exception and are calculated below.
    calculated_rows = calculated_rows or []

    def _number(value, default=0):
        try:
            return float(value)
        except (TypeError, ValueError):
            return float(default)

    def _door_qty(door):
        return max(0, int(_number(door.get("quantity", 1), 1)))

    def _category(door):
        return str(door.get("hardware_category") or door.get("door_type") or "single_leaf").strip().lower()

    total_doors = sum(_door_qty(door) for door in doors)
    page_job = dict(job)
    page_job["doors"] = doors
    hinge_total = _total_hinge_quantity(page_job)
    # Physical double doors on this page / job (door quantity counted).
    double_door_total = sum(_door_qty(door) for door in doors if _is_double_door(door))
    configured = job.get("hardware_schedule")

    if not configured:
        library = load_json("hardware_library.json", DEFAULT_HARDWARE)
        configured = []
        category_counts = {}
        for door in doors:
            category = _category(door)
            category_counts[category] = category_counts.get(category, 0) + _door_qty(door)
        for category, door_count in category_counts.items():
            for library_item in library.get(category, []):
                if isinstance(library_item, str):
                    entry = {"description": library_item}
                elif isinstance(library_item, dict):
                    entry = dict(library_item)
                else:
                    continue
                entry["_applicable_door_count"] = door_count
                configured.append(entry)

    result, seen = [], set()
    for original_item in configured or []:
        if isinstance(original_item, str):
            item = {"description": original_item}
        elif isinstance(original_item, dict):
            item = dict(original_item)
        else:
            continue

        description = str(item.get("description") or "").strip()
        if not description:
            continue

        kind = str(item.get("kind") or "hardware").strip().lower()
        quantity_basis = str(item.get("quantity_basis") or "per_door").strip().lower()
        value = item.get("value", "")
        specification = str(item.get("specification") or "")
        description_lower = description.lower()

        is_hinge = kind == "automatic_hinges" or "hinge" in description_lower
        is_material = kind in ("material", "note", "specification", "text")
        is_job_total_basis = quantity_basis in ("job_total", "total", "job")
        is_d_handle = _is_d_handle(description)

        # Imported horizontal schedules may store one quantity per source
        # door column. Sum those source quantities exactly once for the whole
        # job; never multiply them by the door Qty field. Non-hinge hardware
        # is printed on the final PDF page, so use all source columns there.
        source_quantities = item.get("source_quantities") or []
        if is_hinge:
            quantity = hinge_total
        elif is_material:
            quantity = ""
        elif source_quantities:
            source_total = 0
            source_values_found = False
            for source in source_quantities:
                if not isinstance(source, dict):
                    continue
                raw_source_qty = source.get("quantity", source.get("quantity_per_door", 0))
                source_total += _number(raw_source_qty, 0)
                source_values_found = True
            quantity = source_total if source_values_found else _number(item.get("quantity", 0), 0)
        else:
            # Both Per Door and Job Total preserve the entered/imported value.
            quantity = _number(item.get("quantity", 1) or 0, 0)

        if isinstance(quantity, float) and quantity.is_integer():
            quantity = int(quantity)

        record = {
            "description": description,
            "quantity": quantity,
            "value": value,
            "specification": specification,
            "kind": kind,
            "scope": _normalise_scope(
                item.get("scope") or job.get("hardware_scope")
            ),
            "quantity_basis": quantity_basis,
        }
        key = tuple(str(record[field]) for field in (
            "description", "quantity", "value", "specification",
            "kind", "scope", "quantity_basis"
        ))
        if key not in seen:
            seen.add(key)
            result.append(record)

    return result


def _qty_or_value(item):
    return item.get("quantity") if str(item.get("quantity", "")).strip() else item.get("value", "")


def _is_hinge_record(item):
    """Same test _hardware_records uses to decide a line is a hinge line."""
    return (
        str(item.get("kind") or "").strip().lower() == "automatic_hinges"
        or "hinge" in str(item.get("description") or "").lower()
    )


def generate_excel(job, rows):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    path = OUTPUT_DIR / (
        f"{_safe_job_filename(job.get('job_number'))}_job_order.xlsx"
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Job Order"

    company = job.get("company_name") or "DOORWIN TECHNOLOGIES PVT LTD"

    # Prepare hardware records once
    hardware_records = _hardware_records(job, calculated_rows=rows)

    # =========================================================
    # COMPANY HEADER
    # =========================================================

    ws.merge_cells("A1:W1")
    ws["A1"] = company

    ws.merge_cells("A3:H3")
    ws["A3"] = f"JOB ORDER NO :- {job.get('job_number', '')}"

    ws.merge_cells("I3:W3")
    ws["I3"] = f"REF ERP : {job.get('ref_erp', '')}"

    ws.merge_cells("A4:H4")
    ws["A4"] = f"DATE :- {_display_date(job.get('job_date', ''))}"

    ws.merge_cells("I4:W4")
    ws["I4"] = f"REF PO : {job.get('ref_po', '')}"

    ws.merge_cells("A5:H5")
    ws["A5"] = f"NAME OF THE CLIENT :- {job.get('client_name', '')}"

    ws.merge_cells("I5:W5")
    ws["I5"] = f"REF QUO : {job.get('ref_quotation', '')}"

    ws.merge_cells("A6:H6")
    ws["A6"] = job.get(
        "job_description",
        "DOOR MANUFACTURING DETAILS"
    )

    ws.merge_cells("I6:W6")
    ws["I6"] = f"REF PERSON : {job.get('ref_person', '')}"

    # =========================================================
    # DOOR MANUFACTURING TABLE HEADER
    # =========================================================

    groups = [
        (1, 1, "SI.No"),
        (2, 2, "Door No"),
        (3, 4, "Door Size"),
        (5, 5, "Rebite Size"),
        (6, 6, "Opening"),
        (7, 7, "Qty"),
        (8, 9, "Shutter Size"),
        (10, 10, "Qty"),
        (11, 12, "Blank Size (P)"),
        (13, 13, "Qty"),
        (14, 15, "Blank Size (L)"),
        (16, 16, "Qty"),
        (17, 18, "Frame Cutting Size"),
        (19, 19, "Qty"),
        (20, 21, "Head Frame"),
        (22, 22, "Qty")
    ]

    for c1, c2, label in groups:
        if c1 != c2:
            ws.merge_cells(
                start_row=8,
                start_column=c1,
                end_row=8,
                end_column=c2
            )

        ws.cell(row=8, column=c1, value=label)

    subheaders = {
        3: "Width",
        4: "Length",
        8: "Width",
        9: "Length",
        11: "Width",
        12: "Length",
        14: "Width",
        15: "Length",
        17: "Width",
        18: "Length",
        20: "Width",
        21: "Length"
    }

    for col, label in subheaders.items():
        ws.cell(row=9, column=col, value=label)

    # =========================================================
    # DOOR MANUFACTURING ROWS
    # =========================================================

    for idx, d in enumerate(rows, 1):

        r = 9 + idx

        # -----------------------------------------------------
        # SHUTTER SIZE
        # -----------------------------------------------------

        shutter_w, shutter_h, shutter_qty = get_leaf_display_values(
            d,
            "shutter_1_width_mm",
            "shutter_1_height_mm",
            "shutter_2_width_mm",
            "shutter_2_height_mm",
            "shutter_width_mm",
            "shutter_height_mm"
        )

        # -----------------------------------------------------
        # BLANK SIZE P
        # -----------------------------------------------------

        blank_p_w, blank_p_h, blank_p_qty = get_leaf_display_values(
            d,
            "blank_1_width_mm",
            "blank_1_height_mm",
            "blank_2_width_mm",
            "blank_2_height_mm",
            "blank_width_mm",
            "blank_height_mm"
        )

        # -----------------------------------------------------
        # BLANK SIZE L
        # -----------------------------------------------------

        blank_l_w, blank_l_h, blank_l_qty = get_leaf_display_values(
            d,
            "blank_l_1_width_mm",
            "blank_l_1_height_mm",
            "blank_l_2_width_mm",
            "blank_l_2_height_mm",
            "blank_l_width_mm",
            "blank_l_height_mm"
        )

        # -----------------------------------------------------
        # SERIAL NUMBER
        # -----------------------------------------------------

        serial_match = re.search(
            r"\d+",
            str(d.get("door_no", ""))
        )

        serial = d.get("si_no") or (
            serial_match.group(0) if serial_match else idx
        )

        # -----------------------------------------------------
        # MANUFACTURING VALUES
        # -----------------------------------------------------

        values = [
            serial,
            d.get("door_no", ""),
            d.get("width_mm", ""),
            d.get("height_mm", ""),
            d.get("rebate_mm", ""),
            d.get("opening", ""),
            d.get("quantity", ""),

            # Shutter
            shutter_w,
            shutter_h,
            shutter_qty,

            # Blank P
            blank_p_w,
            blank_p_h,
            blank_p_qty,

            # Blank L
            blank_l_w,
            blank_l_h,
            blank_l_qty,

            # Frame Cutting
            d.get(
                "frame_cutting_width_mm",
                d.get("frame_width_mm", "")
            ),
            d.get(
                "frame_cutting_height_mm",
                d.get("frame_height_mm", "")
            ),
            d.get(
                "frame_quantity",
                int(d.get("quantity", 0) or 0) * 2
            ),

            # Head Frame
            d.get("head_frame_width_mm", ""),
            d.get("head_frame_height_mm", ""),
            d.get(
                "head_frame_quantity",
                d.get("quantity", "")
            )
        ]

        for col, value in enumerate(values, 1):

            cell = ws.cell(
                row=r,
                column=col,
                value=value
            )

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        # Double-door row height: leaf_count / door type also identify doubles.
        try:
            is_double_row = int(d.get("leaf_count") or 0) >= 2
        except (TypeError, ValueError):
            is_double_row = False
        door_type_text = str(d.get("door_type") or d.get("description") or "").lower()
        is_double_row = is_double_row or len(d.get("shutters") or []) >= 2 or "double" in door_type_text or "unequal" in door_type_text
        ws.row_dimensions[r].height = 42 if is_double_row else 22

    # =========================================================
    # TOTAL DOORS
    # =========================================================

    total_row = 10 + len(rows)

    ws.merge_cells(
        start_row=total_row,
        start_column=1,
        end_row=total_row,
        end_column=6
    )

    ws.cell(total_row, 1, "TOTAL DOORS")

    ws.cell(
        total_row,
        7,
        sum(
            int(d.get("quantity", 0) or 0)
            for d in rows
        )
    )

    # =========================================================
    # HARDWARE SCHEDULE
    # =========================================================

    hardware_title_row = total_row + 2

    hardware_scope = (
        job.get("hardware_scope") or "HARDWARE OUR SCOPE"
    ).upper()

    ws.merge_cells(
        start_row=hardware_title_row,
        start_column=1,
        end_row=hardware_title_row,
        end_column=23
    )

    ws.cell(
        hardware_title_row,
        1,
        hardware_scope
    )

    hw_start = hardware_title_row + 1

    for n, item in enumerate(hardware_records):

        r = hw_start + n

        ws.cell(r, 1, n + 1)

        ws.merge_cells(
            start_row=r,
            start_column=2,
            end_row=r,
            end_column=14
        )

        ws.cell(
            r,
            2,
            item.get("description", "")
        )

        ws.cell(
            r,
            15,
            _qty_or_value(item)
        )

        ws.cell(r, 16, "")

        ws.merge_cells(
            start_row=r,
            start_column=17,
            end_row=r,
            end_column=23
        )

        ws.cell(
            r,
            17,
            item.get("specification", "")
        )

    # =========================================================
    # POWDER COATING WORKSHEET
    # =========================================================

    powder_title_row = (
        hw_start + len(hardware_records) + 1
    )

    ws.merge_cells(
        start_row=powder_title_row,
        start_column=1,
        end_row=powder_title_row,
        end_column=22
    )

    ws.cell(
        powder_title_row,
        1,
        "SUB : POWDER COATING WORK SHEET"
    )

    ws.cell(
        powder_title_row,
        23,
        f"COLOUR : {job.get('powder_colour', '')}"
    )

    pc_header = powder_title_row + 1
    pc_sub = powder_title_row + 2

    pc_groups = [
        (1, 1, "Sl No"),
        (2, 3, "Door Size"),
        (4, 4, "Rebite Size"),
        (5, 5, "Qty"),
        (6, 7, "Shutter"),
        (8, 8, "Qty"),
        (9, 10, "Frame Size-(B)"),
        (11, 11, "Qty"),
        (12, 13, "Head Frame Size-(C)"),
        (14, 14, "Qty"),
        (15, 15, "Sqft (A)"),
        (16, 16, "Sqft (B)"),
        (17, 17, "Sqft (C)"),
        (18, 18, "Total Sqft")
    ]

    for c1, c2, label in pc_groups:

        if c1 != c2:
            ws.merge_cells(
                start_row=pc_header,
                start_column=c1,
                end_row=pc_header,
                end_column=c2
            )

        ws.cell(pc_header, c1, label)

    pc_subheaders = {
        2: "Width",
        3: "Length",
        6: "Width",
        7: "Length",
        9: "Width",
        10: "Length",
        12: "Width",
        13: "Length"
    }

    for col, label in pc_subheaders.items():
        ws.cell(pc_sub, col, label)

    # Powder coating rows
    for idx, d in enumerate(rows, 1):

        rr = pc_sub + idx

        vals = [
            idx,
            d.get("width_mm", ""),
            d.get("height_mm", ""),
            d.get("rebate_mm", ""),
            d.get("quantity", ""),

            d.get("powder_shutter_width_mm", ""),
            d.get("powder_shutter_height_mm", ""),
            1,

            d.get("powder_frame_width_mm", ""),
            d.get("powder_frame_height_mm", ""),
            2,

            d.get("powder_head_frame_width_mm", ""),
            d.get("powder_head_frame_height_mm", ""),
            1,

            d.get("powder_sqft_a", ""),
            d.get("powder_sqft_b", ""),
            d.get("powder_sqft_c", ""),

            d.get(
                "powder_total_sqft",
                d.get("powder_coating_sqft", "")
            )
        ]

        for col, value in enumerate(vals, 1):
            ws.cell(rr, col, value)

    # Powder coating total
    pc_total_row = pc_sub + len(rows) + 1

    ws.merge_cells(
        start_row=pc_total_row,
        start_column=1,
        end_row=pc_total_row,
        end_column=17
    )

    ws.cell(pc_total_row, 1, "TOTAL SQFT")

    ws.cell(
        pc_total_row,
        18,
        sum(
            float(
                d.get(
                    "powder_total_sqft",
                    d.get("powder_coating_sqft", 0)
                ) or 0
            )
            for d in rows
        )
    )

    # =========================================================
    # FORMATTING
    # =========================================================

    navy = "17365D"
    blue = "4472C4"

    thin = Side(
        style="thin",
        color="AAB7C4"
    )

    for sheet in wb.worksheets:

        sheet.sheet_view.showGridLines = False

        sheet.sheet_properties.pageSetUpPr.fitToPage = True

        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0

        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4

        sheet.oddFooter.center.text = "Page &P of &N"

        for row in sheet.iter_rows():

            for cell in row:

                cell.alignment = Alignment(
                    vertical="center",
                    wrap_text=True
                )

                cell.border = Border(
                    bottom=thin
                )

        if sheet.title == "Job Order":

            # Company heading
            sheet["A1"].font = Font(
                bold=True,
                size=15,
                color="FFFFFF"
            )

            sheet["A1"].fill = PatternFill(
                "solid",
                fgColor=navy
            )

            sheet["A1"].alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

            sheet.row_dimensions[1].height = 30

            # Job information
            for rr in range(3, 7):

                sheet.cell(rr, 1).font = Font(
                    bold=True,
                    size=10,
                    color=navy
                )

                sheet.cell(rr, 9).font = Font(
                    bold=True,
                    size=10,
                    color=navy
                )

            # Main door table headers
            for rr in (8, 9):

                for c in range(1, 23):

                    cell = sheet.cell(rr, c)

                    cell.font = Font(
                        bold=True,
                        color="FFFFFF",
                        size=8
                    )

                    cell.fill = PatternFill(
                        "solid",
                        fgColor=blue
                    )

                    cell.alignment = Alignment(
                        horizontal="center",
                        vertical="center",
                        wrap_text=True
                    )

            sheet.row_dimensions[8].height = 30
            sheet.row_dimensions[9].height = 22

            sheet.freeze_panes = "A10"
            sheet.print_title_rows = "1:9"

            # Hardware heading
            title_cell = sheet.cell(
                hardware_title_row,
                1
            )

            title_cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            title_cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

            for c in range(1, 24):

                sheet.cell(
                    hardware_title_row,
                    c
                ).fill = PatternFill(
                    "solid",
                    fgColor=navy
                )

            # Hardware row formatting
            for rr in range(
                hw_start,
                hw_start + len(hardware_records)
            ):

                sheet.cell(rr, 2).alignment = Alignment(
                    vertical="center",
                    wrap_text=True
                )

                sheet.cell(rr, 15).alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

                sheet.cell(rr, 17).alignment = Alignment(
                    vertical="center",
                    wrap_text=True
                )

            # Powder coating title
            sheet.cell(
                powder_title_row,
                1
            ).font = Font(
                bold=True,
                color="FFFFFF"
            )

            sheet.cell(
                powder_title_row,
                23
            ).font = Font(
                bold=True,
                color="FFFFFF"
            )

            for c in range(1, 24):

                sheet.cell(
                    powder_title_row,
                    c
                ).fill = PatternFill(
                    "solid",
                    fgColor=navy
                )

            # Powder coating headers
            for rr in (pc_header, pc_sub):

                for c in range(1, 19):

                    cell = sheet.cell(rr, c)

                    cell.font = Font(
                        bold=True,
                        color="FFFFFF",
                        size=8
                    )

                    cell.fill = PatternFill(
                        "solid",
                        fgColor=blue
                    )

                    cell.alignment = Alignment(
                        horizontal="center",
                        vertical="center",
                        wrap_text=True
                    )

            # Powder coating number formats
            for rr in range(
                pc_sub + 1,
                pc_sub + len(rows) + 1
            ):

                for cc in range(15, 19):
                    sheet.cell(
                        rr,
                        cc
                    ).number_format = "0.00"

                sheet.cell(
                    rr,
                    18
                ).number_format = "0.0"

            sheet.cell(
                pc_total_row,
                18
            ).number_format = "0.0"

            # Column widths
            widths = [
                7, 14, 10, 10, 10, 10, 7,
                10, 10, 7, 10, 10, 7, 10,
                10, 7, 10, 10, 7, 10, 10,
                7, 8
            ]

            for c, width in enumerate(widths, 1):

                sheet.column_dimensions[
                    get_column_letter(c)
                ].width = width

        else:

            for cell in sheet[1]:

                cell.font = Font(
                    bold=True,
                    color="FFFFFF"
                )

                cell.fill = PatternFill(
                    "solid",
                    fgColor=blue
                )

            sheet.freeze_panes = "A2"

    # =========================================================
    # SAVE EXCEL FILE
    # =========================================================

    ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(path)

    return path




def generate_pdf(job, rows):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    path = OUTPUT_DIR / (
        f"{_safe_job_filename(job.get('job_number'))}_job_order.pdf"
    )

    styles = getSampleStyleSheet()

    small = ParagraphStyle(
        "DoorwinSmall",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=5.5,
        leading=6.5,
        alignment=1
    )

    normal = ParagraphStyle(
        "DoorwinNormal",
        parent=styles["BodyText"],
        fontSize=7,
        leading=8
    )

    section_style = ParagraphStyle(
        "DoorwinSection",
        parent=styles["Heading3"],
        fontSize=9,
        leading=11,
        spaceBefore=2,
        spaceAfter=3
    )

    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(A4),
        rightMargin=7 * mm,
        leftMargin=7 * mm,
        topMargin=29 * mm,
        bottomMargin=10 * mm
    )

    company = job.get("company_name") or "DOORWIN TECHNOLOGIES PVT LTD"

    # Seven doors per page initially, matching the supplied template.
    PAGE_DOOR_LIMIT = 7

    def page_header(canvas, document):
        canvas.saveState()

        pw, ph = landscape(A4)

        canvas.setFont("Helvetica-Bold", 13)
        canvas.drawCentredString(
            pw / 2, ph - 9 * mm, company
        )

        canvas.setFont("Helvetica", 7)

        canvas.drawString(
            7 * mm, ph - 16 * mm,
            f"JOB ORDER NO :- {job.get('job_number', '')}"
        )

        canvas.drawString(
            7 * mm, ph - 21 * mm,
            f"DATE :- {_display_date(job.get('job_date', ''))}"
        )

        canvas.drawString(
            7 * mm, ph - 26 * mm,
            f"NAME OF THE CLIENT :- {job.get('client_name', '')}"
        )

        canvas.drawRightString(
            pw - 7 * mm, ph - 16 * mm,
            f"REF ERP : {job.get('ref_erp', '')}"
        )

        canvas.drawRightString(
            pw - 7 * mm, ph - 21 * mm,
            f"REF PO : {job.get('ref_po', '')}"
        )

        canvas.drawRightString(
            pw - 7 * mm, ph - 26 * mm,
            f"REF QUO : {job.get('ref_quotation', '')}   "
            f"REF PERSON : {job.get('ref_person', '')}"
        )

        canvas.setFont("Helvetica", 7)
        canvas.drawString(
            7 * mm, 5 * mm,
            f"{job.get('job_number', '')} | "
            f"{job.get('client_name', '')}"
        )

        canvas.drawRightString(
            pw - 7 * mm, 5 * mm,
            f"Page {document.page}"
        )

        canvas.restoreState()

    def make_door_table(page_rows):
        header_top = [
            "SI.No", "Door No", "Door Size", "",
            "Rebite Size", "Opening", "Qty",
            "Shutter Size", "", "Qty",
            "Blank Size (P)", "", "Qty",
            "Blank Size (L)", "", "Qty",
            "Frame Cutting Size", "", "Qty",
            "Head Frame", "", "Qty"
        ]

        header_bottom = [
            "", "", "Width", "Length", "", "", "",
            "Width", "Length", "", "Width", "Length",
            "", "Width", "Length", "", "Width", "Length",
            "", "Width", "Length", ""
        ]

        data = [
            [Paragraph(escape(str(x)), small) for x in header_top],
            [Paragraph(escape(str(x)), small) for x in header_bottom]
        ]

        for i, d in enumerate(page_rows, 1):
            shutter_w, shutter_h, shutter_qty = get_leaf_display_values(
                d,
                "shutter_1_width_mm",
                "shutter_1_height_mm",
                "shutter_2_width_mm",
                "shutter_2_height_mm",
                "shutter_width_mm",
                "shutter_height_mm"
            )

            blank_p_w, blank_p_h, blank_p_qty = get_leaf_display_values(
                d,
                "blank_1_width_mm",
                "blank_1_height_mm",
                "blank_2_width_mm",
                "blank_2_height_mm",
                "blank_width_mm",
                "blank_height_mm"
            )

            blank_l_w, blank_l_h, blank_l_qty = get_leaf_display_values(
                d,
                "blank_l_1_width_mm",
                "blank_l_1_height_mm",
                "blank_l_2_width_mm",
                "blank_l_2_height_mm",
                "blank_l_width_mm",
                "blank_l_height_mm"
            )

            serial_match = re.search(r"\d+", str(d.get("door_no", "")))
            serial = d.get("si_no") or (serial_match.group(0) if serial_match else i)

            values = [
                serial,
                d.get("door_no", ""),
                d.get("width_mm", ""),
                d.get("height_mm", ""),
                d.get("rebate_mm", ""),
                d.get("opening", ""),
                d.get("quantity", ""),
                shutter_w,
                shutter_h,
                shutter_qty,
                blank_p_w,
                blank_p_h,
                blank_p_qty,
                blank_l_w,
                blank_l_h,
                blank_l_qty,
                d.get("frame_cutting_width_mm", d.get("frame_width_mm", "")),
                d.get("frame_cutting_height_mm", d.get("frame_height_mm", "")),
                d.get("frame_quantity", int(d.get("quantity", 0) or 0) * 2),
                d.get("head_frame_width_mm", ""),
                d.get("head_frame_height_mm", ""),
                d.get("head_frame_quantity", d.get("quantity", ""))
            ]

            data.append([
                Paragraph(escape(str(x)).replace("\n", "<br/>"), small)
                for x in values
            ])

        widths = [
            9, 20, 14, 14, 14, 14, 8,
            14, 14, 8, 14, 14, 8,
            14, 14, 8, 14, 14, 8,
            14, 14, 8
        ]

        available_width = landscape(A4)[0] - doc.leftMargin - doc.rightMargin
        table = Table(
            data,
            colWidths=[w * mm * (available_width / (sum(widths) * mm)) for w in widths],
            repeatRows=2
        )

        table.setStyle(TableStyle([
            ("SPAN", (2, 0), (3, 0)),
            ("SPAN", (7, 0), (8, 0)),
            ("SPAN", (10, 0), (11, 0)),
            ("SPAN", (13, 0), (14, 0)),
            ("SPAN", (16, 0), (17, 0)),
            ("SPAN", (19, 0), (20, 0)),

            ("SPAN", (0, 0), (0, 1)),
            ("SPAN", (1, 0), (1, 1)),
            ("SPAN", (4, 0), (4, 1)),
            ("SPAN", (5, 0), (5, 1)),
            ("SPAN", (6, 0), (6, 1)),
            ("SPAN", (9, 0), (9, 1)),
            ("SPAN", (12, 0), (12, 1)),
            ("SPAN", (15, 0), (15, 1)),
            ("SPAN", (18, 0), (18, 1)),
            ("SPAN", (21, 0), (21, 1)),

            ("BACKGROUND", (0, 0), (-1, 1),
             colors.HexColor("#DCE6F1")),
            ("TEXTCOLOR", (0, 0), (-1, 1), colors.HexColor("#172B49")),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
            ("FONTSIZE", (0, 0), (-1, -1), 5.5),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("ROWBACKGROUNDS", (0, 2), (-1, -1),
             [colors.white, colors.HexColor("#EEF3F8")]),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3)
        ]))

        return table

    def make_hardware_table(hardware):
        data = [[
            Paragraph("<b>S.No</b>", small),
            Paragraph("<b>Description</b>", small),
            Paragraph("<b>Qty / Value</b>", small),
            Paragraph("<b>Technical Specifications</b>", small)
        ]]

        for i, item in enumerate(hardware, 1):
            data.append([
                Paragraph(str(i), small),
                Paragraph(escape(item["description"]), small),
                Paragraph(escape(str(_qty_or_value(item))), small),
                Paragraph(escape(item["specification"]), small)
            ])

        available_width = landscape(A4)[0] - doc.leftMargin - doc.rightMargin
        hardware_widths = [12, 105, 25, 125]
        table = Table(
            data,
            colWidths=[w * mm * (available_width / (sum(hardware_widths) * mm)) for w in hardware_widths],
            repeatRows=1
        )

        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0),
             colors.HexColor("#DCE6F1")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#172B49")),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (0, -1), "CENTER"),
            ("ALIGN", (2, 1), (2, -1), "CENTER"),
            ("FONTSIZE", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3)
        ]))

        return table

    def make_powder_table(page_rows):
        top = [
            "Sl No", "Door Size", "", "Rebite Size", "Qty",
            "Shutter", "", "Qty",
            "Frame Size (B)", "", "Qty",
            "Head Frame Size (C)", "", "Qty",
            "Sqft (A)", "Sqft (B)", "Sqft (C)", "Total Sqft"
        ]

        bottom = [
            "", "Width", "Length", "", "",
            "Width", "Length", "",
            "Width", "Length", "",
            "Width", "Length", "", "", "", "", ""
        ]

        data = [
            [Paragraph(escape(x), small) for x in top],
            [Paragraph(escape(x), small) for x in bottom]
        ]

        for i, d in enumerate(page_rows, 1):
            
            values = [
                d.get("si_no", i),
                d.get("width_mm", ""),
                d.get("height_mm", ""),
                d.get("rebate_mm", ""),
                d.get("quantity", ""),

                d.get("powder_shutter_width_mm", ""),
                d.get("powder_shutter_height_mm", ""),
                1,

                d.get("powder_frame_width_mm", ""),
                d.get("powder_frame_height_mm", ""),
                2,

                d.get("powder_head_frame_width_mm", ""),
                d.get("powder_head_frame_height_mm", ""),
                1,

                d.get("powder_sqft_a", ""),
                d.get("powder_sqft_b", ""),
                d.get("powder_sqft_c", ""),
                d.get(
                    "powder_total_sqft",
                    d.get("powder_coating_sqft", "")
                )
            ]

            data.append([
                Paragraph(escape(str(x)), small)
                for x in values
            ])

        total_sqft = sum(
            float(
                d.get(
                    "powder_total_sqft",
                    d.get("powder_coating_sqft", 0)
                ) or 0
            )
            for d in page_rows
        )

        data.append(
            [Paragraph("", small) for _ in range(17)]
            + [Paragraph(f"<b>{total_sqft:.1f}</b>", small)]
        )

        widths = [
            10, 18, 18, 13, 8,
            17, 17, 8,
            17, 17, 8,
            17, 17, 8,
            14, 14, 14, 17
        ]

        table = Table(
            data,
            colWidths=[w * mm for w in widths],
            repeatRows=2
        )

        table.setStyle(TableStyle([
            ("SPAN", (1, 0), (2, 0)),
            ("SPAN", (5, 0), (6, 0)),
            ("SPAN", (8, 0), (9, 0)),
            ("SPAN", (11, 0), (12, 0)),

            ("SPAN", (0, 0), (0, 1)),
            ("SPAN", (3, 0), (3, 1)),
            ("SPAN", (4, 0), (4, 1)),
            ("SPAN", (7, 0), (7, 1)),
            ("SPAN", (10, 0), (10, 1)),
            ("SPAN", (13, 0), (13, 1)),
            ("SPAN", (14, 0), (14, 1)),
            ("SPAN", (15, 0), (15, 1)),
            ("SPAN", (16, 0), (16, 1)),
            ("SPAN", (17, 0), (17, 1)),

            ("BACKGROUND", (0, 0), (-1, 1),
             colors.HexColor("#17365D")),
            ("TEXTCOLOR", (0, 0), (-1, 1), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
            ("FONTSIZE", (0, 0), (-1, -1), 5.5),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3)
        ]))

        return table

    story = []

    # Split doors into separate repeated Doorwin page sections.
    page_chunks = [
        rows[i:i + PAGE_DOOR_LIMIT]
        for i in range(0, len(rows), PAGE_DOOR_LIMIT)
    ]

    if not page_chunks:
        page_chunks = [[]]

    for page_index, page_rows in enumerate(page_chunks):

        if page_index > 0:
            story.append(PageBreak())

        # Door description
        story.append(
            Paragraph(
                escape(
                    str(
                        job.get(
                            "job_description",
                            "DOOR MANUFACTURING DETAILS"
                        )
                    )
                ),
                section_style
            )
        )

        story.append(make_door_table(page_rows))

        # Match the preview API: show the total physical door quantity
        # for the complete job, not only the current PDF page.
        total_doors = sum(
            int(d.get("quantity", 0) or 0)
            for d in rows
        )

        story.append(Spacer(1, 2 * mm))
        story.append(
            Paragraph(
                f"<b>TOTAL DOORS: {total_doors}</b>",
                normal
            )
        )

        # Manufacturing specifications
        story.append(Spacer(1, 2 * mm))

        specification_text = (
            f"Shutter Thickness: {escape(str(job.get('door_thickness', '')))}"
            f" &nbsp;&nbsp; "
            f"Shutter Sheet: {escape(str(job.get('door_sheet_thickness', '')))}"
            f" &nbsp;&nbsp; "
            f"Frame Sheet: {escape(str(job.get('frame_sheet_thickness', '')))}"
            f" &nbsp;&nbsp; "
            f"Infill: {escape(str(job.get('infill_material', '')))}"
        )

        story.append(
            Paragraph(specification_text, normal)
        )

        # Keep the PDF hardware schedule identical to the preview API:
        # render the complete job hardware list once, with the same quantities.
        # Hardware schedule - separate Our Scope and Client Scope
  
        # Hardware schedule - show once on the final PDF page
        if page_index == len(page_chunks) - 1:

            job_hardware = _hardware_records(
                job,
                calculated_rows=rows
            )

            our_scope = [
                item for item in job_hardware
                if item.get("scope", "our_scope") == "our_scope"
            ]

            client_scope = [
                item for item in job_hardware
                if item.get("scope", "our_scope") == "client_scope"
            ]

            if our_scope:
                story.append(Spacer(1, 2 * mm))
                story.append(
                    Paragraph(
                        "<b>HARDWARE OUR SCOPE</b>",
                        section_style
                    )
                )
                story.append(make_hardware_table(our_scope))

            if client_scope:
                story.append(Spacer(1, 2 * mm))
                story.append(
                    Paragraph(
                        "<b>HARDWARE CLIENT SCOPE</b>",
                        section_style
                    )
                )
                story.append(make_hardware_table(client_scope))

        # Powder-coating schedule - every page
        story.append(Spacer(1, 2 * mm))

        story.append(
            Paragraph(
                f"<b>SUB: POWDER COATING WORK SHEET</b>"
                f"&nbsp;&nbsp;&nbsp; "
                f"COLOUR: {escape(str(job.get('powder_colour', '')))}",
                section_style
            )
        )

        story.append(make_powder_table(page_rows))

        # Signatures at the bottom of each page
        story.append(Spacer(1, 4 * mm))

        signature_data = [[
            Paragraph("<b>PREPARED BY</b>", small),
            Paragraph("<b>PROGRAMMED BY</b>", small),
            Paragraph("<b>CHECKED BY</b>", small)
        ]]

        signature_table = Table(
            signature_data,
            colWidths=[95 * mm, 95 * mm, 95 * mm],
            rowHeights=[12 * mm]
        )

        signature_table.setStyle(TableStyle([
            ("LINEABOVE", (0, 0), (-1, 0), 0.5, colors.grey),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "BOTTOM")
        ]))

        story.append(signature_table)

    # Build PDF after all page sections have been added
    doc.build(
        story,
        onFirstPage=page_header,
        onLaterPages=page_header
    )

    return path
