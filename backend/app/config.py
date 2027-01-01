from pathlib import Path
import json

BASE_DIR = Path(__file__).resolve().parents[2]
OUTPUT_DIR = BASE_DIR / "output"
TEMPLATE_DIR = BASE_DIR / "templates"
DB_PATH = BASE_DIR / "door_jobs.db"
OUTPUT_DIR.mkdir(exist_ok=True)
TEMPLATE_DIR.mkdir(exist_ok=True)

DEFAULT_RULES = {
    "single_leaf": {"shutter_width_deduction_mm": 82, "shutter_height_deduction_mm": 50,
                    "blank_width_addition_mm": 139, "blank_height_addition_mm": 0},
    "double_leaf_equal": {
        "total_shutter_width_deduction_mm": 88,
        "shutter_height_deduction_mm": 50,
        "blank_p_leaf_1_addition_mm": 186,
        "blank_p_leaf_2_addition_mm": 122,
        "blank_l_leaf_1_deduction_mm": 170,
        "blank_l_leaf_2_deduction_mm": 77,
        "blank_height_addition_mm": 0
    },
    "double_leaf_unequal": {
        "total_shutter_width_deduction_mm": 88,
        "shutter_height_deduction_mm": 50,
        "small_leaf_width_mm": 300,
        "blank_p_leaf_1_addition_mm": 186,
        "blank_p_leaf_2_addition_mm": 122,
        "blank_l_leaf_1_deduction_mm": 170,
        "blank_l_leaf_2_deduction_mm": 77,
        "blank_height_addition_mm": 0
    },
    "fire_rated": {"shutter_width_deduction_mm": 82, "shutter_height_deduction_mm": 50,
                   "blank_width_addition_mm": 139, "blank_height_addition_mm": 0},
    "frame": {"frame_width_addition_to_rebate_mm": 127},
    "powder_coating": {"shutter_width_addition_mm": 45, "shutter_height_addition_mm": 37,
                       "frame_qty_per_door": 1, "head_frame_qty_per_door": 2,
                       "square_mm_per_sqft": 92903.04},
    "rounding": {"decimal_places": 0},
    "hinges": {"height_threshold_mm": 2300,
                "single_leaf_at_or_below_threshold": 3,
                "single_leaf_above_threshold": 4,
                "double_leaf_at_or_below_threshold": 6,
                "double_leaf_above_threshold": 8}
}

DEFAULT_HARDWARE = json.loads((Path(__file__).resolve().parents[2] / "hardware_library.json").read_text(encoding="utf-8"))

def load_json(name, default):
    path = BASE_DIR / name
    if not path.exists():
        path.write_text(json.dumps(default, indent=2), encoding="utf-8")
    return json.loads(path.read_text(encoding="utf-8"))

def save_json(name, data):
    (BASE_DIR / name).write_text(json.dumps(data, indent=2), encoding="utf-8")


def merge_defaults(default, saved):
    """Merge newly introduced settings into existing saved configuration."""
    if not isinstance(default, dict) or not isinstance(saved, dict):
        return saved if saved is not None else default
    merged = {}
    for key, value in default.items():
        if key in saved:
            merged[key] = merge_defaults(value, saved[key]) if isinstance(value, dict) else saved[key]
        else:
            merged[key] = value
    for key, value in saved.items():
        if key not in merged:
            merged[key] = value

    # Migrate the previous built-in double-door width deduction (82 mm)
    # to the workbook's current 88 mm rule. Preserve any other user-edited value.
    if (
        "total_shutter_width_deduction_mm" in merged
        and merged.get("total_shutter_width_deduction_mm") == 82
        and (
            "blank_p_leaf_1_addition_mm" in merged
            or "small_leaf_width_mm" in merged
        )
    ):
        merged["total_shutter_width_deduction_mm"] = 88

    return merged
