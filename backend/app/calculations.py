from .config import load_json, DEFAULT_RULES, DEFAULT_HARDWARE, merge_defaults


# ============================================================
# DOOR CLASSIFICATION
# ============================================================

def classify_door(door):
    explicit = str(
        door.get("door_type") or ""
    ).strip().lower()

    label = str(
        door.get("description") or ""
    ).strip().lower()

    explicit = explicit.replace("-", "_").replace(" ", "_")
    label = label.replace("-", "_").replace(" ", "_")

    # Unequal double-leaf door
    if explicit in (
        "double_leaf_unequal",
        "unequal",
        "unequal_double",
        "double_unequal",
        "unequal_double_leaf"
    ):
        return "double_leaf_unequal"

    # Equal double-leaf door
    if explicit in (
        "double_leaf_equal",
        "double",
        "double_leaf",
        "double_equal",
        "equal_double"
    ):
        return "double_leaf_equal"

    # Fire-rated door
    if (
        explicit in ("fire_rated", "firerated", "fire_door")
        or "fire" in label
    ):
        return "fire_rated"

    # Single-leaf door
    if explicit in (
        "single_leaf",
        "single",
        "single_door",
        "single_leaf_door"
    ):
        return "single_leaf"

    if "unequal" in label:
        return "double_leaf_unequal"

    if "double" in label:
        return "double_leaf_equal"

    return "single_leaf"


# ============================================================
# HINGE CALCULATION
# ============================================================

def calculate_hinges(door, rules):
    """
    Calculate total hinges for one door row.

    Single leaf:
        Height <= 2300 mm = 3 hinges
        Height > 2300 mm  = 4 hinges

    Double leaf:
        Height <= 2300 mm = 6 hinges
        Height > 2300 mm  = 8 hinges

    Final quantity = hinges per door x door quantity.
    """

    hinge_rules = rules.get("hinges", {})

    height = float(door.get("height_mm") or 0)
    quantity = int(door.get("quantity") or 1)

    if height <= 0:
        raise ValueError("Door height must be greater than zero.")

    if quantity <= 0:
        raise ValueError("Door quantity must be greater than zero.")

    door_type = classify_door(door)

    is_double = door_type in (
        "double_leaf_equal",
        "double_leaf_unequal"
    )

    threshold = float(
        hinge_rules.get("height_threshold_mm", 2300)
    )

    if is_double:
        if height > threshold:
            rule_key = "double_leaf_above_threshold"
            default_hinges = 8
        else:
            rule_key = "double_leaf_at_or_below_threshold"
            default_hinges = 6

    else:
        if height > threshold:
            rule_key = "single_leaf_above_threshold"
            default_hinges = 4
        else:
            rule_key = "single_leaf_at_or_below_threshold"
            default_hinges = 3

    hinges_per_door = int(
        hinge_rules.get(rule_key, default_hinges)
    )

    total_hinges = hinges_per_door * quantity

    return total_hinges




# ============================================================
# HARDWARE QUANTITY CALCULATION
# ============================================================







# ============================================================
# A4 PAGE-WISE HINGE TOTAL
# ============================================================

def page_hinge_total(page_rows):
    """
    Calculate hinge total for only the door rows
    printed on the current A4 page.

    Pass the current page's calculated rows.
    """

    return sum(
        int(door.get("hinge_quantity") or 0)
        for door in page_rows
    )


# ============================================================
# SINGLE DOOR CALCULATION
# DOUBLE DOOR CALCULATION
# FRAME CALCULATION
# POWDER COATING CALCULATION
# ============================================================

def calculate_door(door, rules):

    kind = classify_door(door)

    width = float(door.get("width_mm") or 0)
    height = float(door.get("height_mm") or 0)
    rebate = float(door.get("rebate_mm") or 0)
    qty = int(door.get("quantity") or 0)

    if width <= 0 or height <= 0 or qty <= 0:
        raise ValueError(
            "Width, height and quantity must be greater than zero."
        )

    r = rules

    # --------------------------------------------------------
    # 1. SELECT MANUFACTURING RULES
    # --------------------------------------------------------

    if kind == "double_leaf_equal":

        cfg = r["double_leaf_equal"]

        # Excel rule for equal double doors: (overall width - configured deduction) / 2.
        total_shutter_w = width - cfg.get("total_shutter_width_deduction_mm", 88)
        if total_shutter_w <= 0:
            raise ValueError("Invalid double door width.")
        shutter_widths = [total_shutter_w / 2, total_shutter_w / 2]

        leaf_count = 2

    elif kind == "double_leaf_unequal":

        cfg = r["double_leaf_unequal"]

        # Excel rule for unequal double doors: main leaf = (overall width - 88)
        # minus the smaller leaf. Keep the imported smaller-leaf size when present,
        # but always recalculate the main leaf from the current editable door width.
        total_shutter_w = width - 88
        if total_shutter_w <= 0:
            raise ValueError("Invalid double door width.")

        source_w1 = float(door.get("shutter_1_width_mm") or 0)
        source_w2 = float(door.get("shutter_2_width_mm") or 0)
        source_small_leaf = min(
            (value for value in (source_w1, source_w2) if value > 0),
            default=0
        )
        small_leaf = float(
            door.get("small_leaf_width_mm")
            or source_small_leaf
            or cfg.get("small_leaf_width_mm", 300)
        )
        if not 0 < small_leaf < total_shutter_w:
            raise ValueError("Small shutter width must be between zero and total shutter width.")

        # Keep the workbook's order: main shutter first, smaller shutter second.
        shutter_widths = [total_shutter_w - small_leaf, small_leaf]
        leaf_count = 2

    else:

        cfg = (
            r["fire_rated"]
            if kind == "fire_rated"
            else r["single_leaf"]
        )

        shutter_widths = [
            width - cfg["shutter_width_deduction_mm"]
        ]

        leaf_count = 1

    # --------------------------------------------------------
    # 2. SHUTTER HEIGHT
    # --------------------------------------------------------

    shutter_height = (
        height - cfg["shutter_height_deduction_mm"]
    )

    if shutter_height <= 0 or any(
        w <= 0 for w in shutter_widths
    ):
        raise ValueError(
            "Calculated shutter dimensions must be positive."
        )

    # --------------------------------------------------------
    # 3. BLANK DIMENSIONS
    # --------------------------------------------------------

    if leaf_count == 2:
        # Separate, editable P-blank allowances for the two double-door leaves.
        # Values mirror the supplied workbook: P1 = S1 + 186; P2 = S2 + 122.
        blank_widths = [
            shutter_widths[0] + cfg.get("blank_p_leaf_1_addition_mm", 186),
            shutter_widths[1] + cfg.get("blank_p_leaf_2_addition_mm", 122),
        ]
    else:
        blank_widths = [
            w + cfg["blank_width_addition_mm"]
            for w in shutter_widths
        ]

    # The supplied Doorwin Excel keeps both Blank P and Blank L lengths
    # exactly equal to the shutter length for double-leaf doors.
    # Preserve the existing configurable single-door formula unchanged.
    blank_height = (
        shutter_height
        if leaf_count == 2
        else shutter_height + cfg["blank_height_addition_mm"]
    )

    # --------------------------------------------------------
    # 4. FRAME CALCULATION
    # --------------------------------------------------------

    frame_width = (
        rebate + r["frame"]["frame_width_addition_to_rebate_mm"]
    )

    # --------------------------------------------------------
    # 5. POWDER COATING
    # --------------------------------------------------------

    pc = r["powder_coating"]

    coating_width = (
        width + pc["shutter_width_addition_mm"]
    )

    coating_height = (
        height + pc["shutter_height_addition_mm"]
    )

    round_to = int(
        r.get("rounding", {}).get("decimal_places", 0)
    )

    def rnd(value):
        return round(value, round_to)

    shutter_area = (
        coating_width * coating_height * leaf_count
    ) / pc["square_mm_per_sqft"]

    frame_area = (
        frame_width * height * 2
    ) / pc["square_mm_per_sqft"]

    # --------------------------------------------------------
    # 6. INDIVIDUAL SHUTTER DETAILS
    # --------------------------------------------------------

    shutters = []

    for i in range(leaf_count):

        shutters.append({
            "shutter_number": i + 1,
            "shutter_width_mm": rnd(shutter_widths[i]),
            "shutter_height_mm": rnd(shutter_height),
            "blank_width_mm": rnd(blank_widths[i]),
            "blank_height_mm": rnd(blank_height)
        })

    # --------------------------------------------------------
    # 7. DOORWIN BLANK L AND FRAME DIMENSIONS
    # --------------------------------------------------------

    if leaf_count == 2:
        # Separate, editable L-blank deductions for the two double-door leaves.
        # Values mirror the supplied workbook: L1 = P1 - 170; L2 = P2 - 77.
        blank_l_widths = [
            blank_widths[0] - cfg.get("blank_l_leaf_1_deduction_mm", 170),
            blank_widths[1] - cfg.get("blank_l_leaf_2_deduction_mm", 77),
        ]
    else:
        blank_l_widths = [blank_widths[0] - 111]

    # Attach the L blank dimensions to their corresponding shutter records.
    # This keeps per-leaf P and L values together for every output renderer.
    for index, shutter in enumerate(shutters):
        shutter["blank_l_width_mm"] = rnd(blank_l_widths[index])
        shutter["blank_l_height_mm"] = rnd(blank_height)

    if leaf_count == 2:
        # Double-door frame and head-frame dimensions match the workbook.
        frame_cutting_width = frame_width
        frame_cutting_height = height
        head_frame_width = frame_width
        head_frame_height = width
    else:
        # Keep the existing single-door calculations unchanged.
        frame_cutting_width = frame_width + 29
        frame_cutting_height = height + 20
        head_frame_width = frame_cutting_width
        head_frame_height = width + 40

    # --------------------------------------------------------
    # 8. POWDER COATING WORKSHEET DIMENSIONS
    # --------------------------------------------------------

    pc_shutter_width = (
        width + pc["shutter_width_addition_mm"]
    )

    pc_shutter_height = (
        height + pc["shutter_height_addition_mm"]
    )

    pc_frame_width = frame_width
    pc_frame_height = height

    pc_head_width = pc_frame_width
    pc_head_height = width - 76

    sqft_factor = 10.754

    sqft_a = (
        pc_shutter_width
        * pc_shutter_height
        / 1_000_000
    ) * sqft_factor * 2

    sqft_b = (
        pc_frame_width
        * pc_frame_height
        / 1_000_000
    ) * sqft_factor * 4

    sqft_c = (
        pc_head_width
        * pc_head_height
        / 1_000_000
    ) * sqft_factor * 2

    coating_total = (
        sqft_a + sqft_b + sqft_c
    ) * qty

    # --------------------------------------------------------
    # 9. HINGE CALCULATION
    # --------------------------------------------------------

    hinge_quantity = calculate_hinges(door, r)

    # --------------------------------------------------------
    # 10. SHUTTER 1 AND SHUTTER 2
    # --------------------------------------------------------

    first_shutter_width = rnd(shutter_widths[0])
    first_blank_width = rnd(blank_widths[0])

    second_shutter_width = (
        rnd(shutter_widths[1])
        if leaf_count == 2
        else None
    )

    second_blank_width = (
        rnd(blank_widths[1])
        if leaf_count == 2
        else None
    )

    # --------------------------------------------------------
    # 11. RETURN CALCULATED VALUES
    # --------------------------------------------------------

    return {

        **door,

        "door_type": kind,
        "leaf_count": leaf_count,

        # Hinges
        "hinge_quantity": hinge_quantity,

        # Individual shutters
        "shutters": shutters,

        # Shutter 1
        "shutter_1_width_mm": first_shutter_width,
        "shutter_1_height_mm": rnd(shutter_height),
        "blank_1_width_mm": first_blank_width,
        "blank_1_height_mm": rnd(blank_height),

        # Shutter 2
        "shutter_2_width_mm": second_shutter_width,

        "shutter_2_height_mm": (
            rnd(shutter_height)
            if leaf_count == 2
            else None
        ),

        "blank_2_width_mm": second_blank_width,

        "blank_2_height_mm": (
            rnd(blank_height)
            if leaf_count == 2
            else None
        ),

        # Backward compatibility
        "shutter_width_mm": first_shutter_width,
        "shutter_height_mm": rnd(shutter_height),
        "blank_width_mm": first_blank_width,
        "blank_height_mm": rnd(blank_height),

        # Frame
        "frame_width_mm": rnd(frame_width),
        "head_frame_width_mm": rnd(head_frame_width),
        "head_frame_height_mm": rnd(head_frame_height),

        # Blank L - Leaf 1
        "blank_l_1_width_mm": rnd(blank_l_widths[0]),
        "blank_l_1_height_mm": rnd(blank_height),

        # Blank L - Leaf 2
        "blank_l_2_width_mm": (
            rnd(blank_l_widths[1])
            if leaf_count == 2
            else None
        ),

        "blank_l_2_height_mm": (
            rnd(blank_height)
            if leaf_count == 2
            else None
        ),

        # Backward compatibility
        "blank_l_width_mm": rnd(blank_l_widths[0]),
        "blank_l_height_mm": rnd(blank_height),

        # Frame cutting
        "frame_cutting_width_mm": rnd(frame_cutting_width),
        "frame_cutting_height_mm": rnd(frame_cutting_height),
        "frame_height_mm": rnd(frame_cutting_height),
        "frame_quantity": qty * 2,

        # Head frame
        "head_frame_quantity": qty,

        # Powder coating dimensions
        "powder_shutter_width_mm": rnd(pc_shutter_width),
        "powder_shutter_height_mm": rnd(pc_shutter_height),

        "powder_frame_width_mm": rnd(pc_frame_width),
        "powder_frame_height_mm": rnd(pc_frame_height),

        "powder_head_frame_width_mm": rnd(pc_head_width),
        "powder_head_frame_height_mm": rnd(pc_head_height),

        # Powder coating areas
        "powder_sqft_a": round(sqft_a, 2),
        "powder_sqft_b": round(sqft_b, 2),
        "powder_sqft_c": round(sqft_c, 2),

        "powder_total_sqft": round(coating_total, 1),

        "powder_coating_sqft": round(coating_total, 1),

        "shutter_coating_sqft": round(
            sqft_a * qty, 2
        ),

        "frame_coating_sqft": round(
            sqft_b * qty, 2
        ),

        "head_frame_coating_sqft": round(
            sqft_c * qty, 2
        )
    }




def calculate_hardware_schedule(job):
    """
    Normalize imported hardware quantities.

    job_total:
        Keep the imported quantity unchanged.

    per_door:
        Multiply quantity by the total door quantity.

    Scope does not affect quantity.
    """
    schedule = job.get("hardware_schedule") or []

    total_doors = sum(
        max(0, int(door.get("quantity") or 0))
        for door in job.get("doors", [])
    )

    calculated_schedule = []

    for item in schedule:
        item = dict(item)

        quantity = float(item.get("quantity") or 0)

        if quantity <= 0:
            continue

        basis = str(
            item.get("quantity_basis") or "per_door"
        ).strip().lower().replace(" ", "_")

        if basis in ("job_total", "jobtotal", "total"):
            final_quantity = quantity
            final_basis = "job_total"
        else:
            final_quantity = quantity * total_doors
            final_basis = "job_total"

        item["quantity"] = (
            int(final_quantity)
            if final_quantity.is_integer()
            else final_quantity
        )

        item["quantity_basis"] = final_basis
        calculated_schedule.append(item)

    return calculated_schedule






# ============================================================
# CALCULATE COMPLETE JOB
# ============================================================




# def calculate_job(job):

#     rules = load_json(
#         "calculation_rules.json",
#         DEFAULT_RULES
#     )

#     hardware = load_json(
#         "hardware_library.json",
#         DEFAULT_HARDWARE
#     )

#     calculated = []
#     errors = []

#     for idx, door in enumerate(
#         job.get("doors", []), 1
#     ):

#         try:

#             result = calculate_door(door, rules)

#             result["hardware"] = hardware.get(
#                 result["door_type"],
#                 []
#             )

#             result["row_number"] = idx

#             calculated.append(result)

#             print("\n========== DOOR DEBUG ==========")
#             print("ROW:", idx)
#             print("DOOR TYPE:", result["door_type"])
#             print("HEIGHT:", result["height_mm"])
#             print("QUANTITY:", result["quantity"])
#             print("LEAF COUNT:", result["leaf_count"])
#             print("HINGE QUANTITY:", result["hinge_quantity"])
#             print("SHUTTERS:", result["shutters"])
#             print("================================\n")

#         except Exception as exc:

#             errors.append(
#                 f"Door row {idx}: {exc}"
#             )

#             print(
#                 f"DOOR ROW {idx} ERROR:",
#                 repr(exc)
#             )

#     return calculated, errors



def calculate_job(job):

    rules = merge_defaults(
        DEFAULT_RULES,
        load_json("calculation_rules.json", DEFAULT_RULES)
    )

    hardware = load_json(
        "hardware_library.json",
        DEFAULT_HARDWARE
    )

    calculated = []
    errors = []

    # Calculate imported hardware once for the complete job.
    job_hardware = calculate_hardware_schedule(job)

    for idx, door in enumerate(job.get("doors", []), 1):

        try:
            result = calculate_door(door, rules)

            # Keep standard hardware library for compatibility.
            result["hardware"] = hardware.get(
                result["door_type"],
                []
            )

            result["row_number"] = idx

            calculated.append(result)

            print("\n========== DOOR DEBUG ==========")
            print("ROW:", idx)
            print("DOOR TYPE:", result["door_type"])
            print("HEIGHT:", result["height_mm"])
            print("QUANTITY:", result["quantity"])
            print("HINGE QUANTITY:", result["hinge_quantity"])
            print("SHUTTERS:", result["shutters"])
            print("================================\n")

        except Exception as exc:
            errors.append(f"Door row {idx}: {exc}")

    # Attach the complete imported schedule to the job result.
    # It is not duplicated across individual door rows.
    if calculated:
        calculated[0]["job_hardware_schedule"] = job_hardware

    print("\n========== HARDWARE DEBUG ==========")
    for item in job_hardware:
        print(
            item.get("description"),
            "=>",
            item.get("quantity"),
            "|",
            item.get("quantity_basis")
        )
    print("====================================\n")

    return calculated, errors
