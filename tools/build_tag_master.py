"""Build TAG_MASTER.xlsx - EVERY tag of every screen with an empty
YOUR PLC ADDRESS column for the user to fill in.

Sources: the register tables of the code (SERVO_REG_TABLE, MANUAL_REG_TABLE,
BRAKE_* rows, BRAKE_GENERAL_REGS, BRAKE_LIMIT_REGS, BRAKE_OFFSET_REGS,
plc_map defaults, IO packed registers) + TAG_LIST.md.
"""
import json
import os

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

OUT = r"C:\Users\upend\Documents\Default Project\TAG_MASTER.xlsx"

rows = []   # (screen, tag, description, type, data type, hmi register,
#             bit, div, unit, rw)

# counter-like tags = unsigned integers (0..65535)
UINT_TAGS = set()
for _c in (1, 2, 3, 4):
    UINT_TAGS |= {f"CAV{_c}_COUNT", f"CAV{_c}_OK_COUNT", f"CAV{_c}_NG_COUNT"}
UINT_TAGS |= {"BATCH_COUNT", "PROD_COUNT", "OK_COUNT", "NG_COUNT",
              "COUPLER_COUNT", "TARGET", "TARGET_COUNTER", "BATCH_SET",
              "LINE_SPEED", "BATCH_PRESET", "COUPLER_1_PRESET",
              "COUPLER_2_PRESET", "COUPLER_3_PRESET", "COUPLER_4_PRESET"}
for _c in (1, 2, 3, 4):
    UINT_TAGS |= {f"CAV{_c}_OK_COUNT", f"CAV{_c}_NG_COUNT", f"CAV{_c}_COUNT"}

# text tags = STRING / ASCII (no numeric register)
TEXT_TAGS = {"MODEL_CODE", "MODEL_NAME", "MODEL_NO", "DESCRIPTION",
             "BARCODE_TYPE", "IMAGE_PATH", "SWITCH_TYPE", "RECIPE_NO",
             "COMMENT", "PRINTER_QR_PART", "PRINTER_OUT_PART",
             "PRINTER_INDEX_REV", "PRINTER_SUPPLIER", "PRINTER_BAL_PART"}


def data_type_of(tag, typ, div):
    """Data type per the agreed taxonomy (BOOL / INT / UINT / DINT / ...)."""
    if typ in ("M", "X", "Y"):
        return "BOOL"                 # 1 bit, ON/OFF
    if typ == "D":
        try:
            if div and int(div) > 1:
                return "Scaled INT/UINT"   # raw x 0.1 engineering value
        except (TypeError, ValueError):
            pass
        if tag in UINT_TAGS:
            return "UINT"             # 1 word, 0..65535
        return "INT"                  # 1 word, -32768..32767
    if typ == "PC":
        if tag in TEXT_TAGS:
            return "STRING/ASCII"
        if tag in UINT_TAGS:
            return "UINT"
        return "BOOL" if tag in ("OFF_TO_ON_ENABLED",) else "INT"
    return "INT"


def add(screen, tag, desc, typ, reg, div="", unit="", rw="", bit="",
        dtype=None):
    rows.append((screen, tag, desc, typ,
                 dtype or data_type_of(tag, typ, div), reg, bit, div, unit,
                 rw))


CAV = [1, 2, 3, 4]

# ================================================================ AUTO
for i, c in enumerate(CAV):
    on, off = 121 + 12 * i, 127 + 12 * i
    for tag, d_on, d_off, unit in (
            ("CURRENT", on, off, "A"), ("MVD", on + 1, off + 1, "V"),
            ("CONTPT", on + 2, off + 2, "mm"),
            ("OPFORCE", on + 3, off + 3, "gF")):
        add("Testing (Auto)", f"CAV{c}_ON2OFF_{tag}",
            f"Cavity {c} {tag} (ON TO OFF)", "D", f"D{d_on}", 10, unit, "ro")
        add("Testing (Auto)", f"CAV{c}_OFF2ON_{tag}",
            f"Cavity {c} {tag} (OFF TO ON)", "D", f"D{d_off}", 10, unit, "ro")
    for tag, desc in (("TESTVOLT", "Testing Volt"),
                      ("RES_ZERO", "Resistance at 0 position"),
                      ("RES_CONTACT", "Resistance at contact point")):
        add("Testing (Auto)", f"CAV{c}_{tag}_ON2OFF",
            f"Cavity {c} {desc} (ON TO OFF)", "D", "MAPPING REQUIRED",
            10, "", "ro")
        add("Testing (Auto)", f"CAV{c}_{tag}_OFF2ON",
            f"Cavity {c} {desc} (OFF TO ON)", "D", "MAPPING REQUIRED",
            10, "", "ro")
    add("Testing (Auto)", f"CAV{c}_MAX_TRAVEL",
        "Actual max travel (ONE register shared by all cavities)", "D",
        "D60", 10, "mm", "ro")
    add("Testing (Auto)", f"CAV{c}_HEADER_REG",
        f"Cavity {c} name-block header colour reg (0/1/2/3)", "D",
        "MAPPING REQUIRED", 1, "", "ro")
    add("Testing (Auto)", f"CAV{c}_COUNT", "Completed cycle counter (coupler)",
        "D", f"D{[620, 622, 624, 628][i]}", 1, "pcs", "ro")
    add("Testing (Auto)", f"CAV{c}_OK_COUNT", "Cavity OK counter", "D",
        "MAPPING REQUIRED", 1, "pcs", "ro")
    add("Testing (Auto)", f"CAV{c}_NG_COUNT", "Cavity NG counter", "D",
        "MAPPING REQUIRED", 1, "pcs", "ro")
    add("Testing (Auto)", f"CAV{c}_COUNT_RESET", "Reset cavity counter",
        "M", f"M{[210, 211, 212, 213][i]}", 1, "", "pulse")
    add("Testing (Auto)", f"CAV{c}_INPUT", "Cavity input present lamp",
        "X", f"X{i}", 1, "", "ro")
for tag, desc, typ, reg, div, rw in (
        ("AUTO_MAX_TRAVEL", "Actual max travel", "D", "D60", 10, "ro"),
        ("AUTO_CYCLE_TIME", "Cycle time", "D", "D107", 10, "ro"),
        ("BATCH_COUNT", "Batch counter", "D", "D610", 1, "ro"),
        ("PROD_COUNT", "Production counter", "D", "D602", 1, "ro"),
        ("OK_COUNT", "OK counter", "D", "D604", 1, "ro"),
        ("NG_COUNT", "NG counter", "D", "D608", 1, "ro"),
        ("COUPLER_COUNT", "Coupler counter (also shown in Settings)",
         "D", "D414", 1, "ro"),
        ("TARGET", "Target / batch set value", "D", "D402", 1, "rw"),
        ("RST_BATCH", "Reset batch counter (auto screen)", "M", "M208", 1,
         "pulse"),
        ("RST_OK", "Reset OK counter", "M", "M206", 1, "pulse"),
        ("RST_NG", "Reset NG counter", "M", "M207", 1, "pulse"),
        ("PROCESS_ON", "Process ON lamp (1 = auto cycle running)", "D",
         "MAPPING REQUIRED", 1, "ro"),
        ("RESULT", "Whole-test result (1=OK / 2=NG)", "D",
         "MAPPING REQUIRED", 1, "rw"),
        ("SM400_FLG", "Always-ON flag lamp (simulated in the PC)", "PC",
         "SQLite", 1, "ro")):
    add("Testing (Auto)", tag, desc, typ, reg, div, "", rw)

# ================================================================ MANUAL
for i, c in enumerate(CAV):
    for tag, desc, kind, base, stride, div, unit, rw in (
            ("TARGET_POS", "Servo target position (shared with Servo Setting)",
             "D", 1002, 15, 10, "mm", "rw"),
            ("AUTO_SPEED", "Auto speed (shared with Servo Setting)",
             "D", 1004, 15, 1, "rpm", "rw"),
            ("POS_MOD", "Position mode enable = servo jog mode",
             "M", 1004, 10, 1, "", "rw"),
            ("ACTUAL_POS", "Actual servo position", "D", 2000, 6, 10, "mm",
             "ro"),
            ("LVDT_POS", "LVDT position", "D", 0, 2, 10, "mm", "ro"),
            ("SUPPLY", "Supply ON/OFF", "M", 47, 1, 1, "", "rw"),
            ("TEST_CURRENT", "Test current (manual read)", "D", 180, 2, 10,
             "A", "ro"),
            ("OP_FORCE", f"Operating force (same as LOADCELL{c}_ONLINE)",
             "D", 175, 1, 10, "gF", "ro")):
        add("Manual", f"CAV{c}_{tag}", desc, kind,
            f"{kind}{base + stride * i}", div, unit, rw)
    add("Manual", f"CAV{c}_INPUT", "Input X lamp", "X", f"X{i}", 1, "", "ro")
    add("Manual", f"SERVO{c}_HOME", "Servo home command", "M", f"M{c}", 1,
        "", "pulse")

# ================================================================ SERVO
for i, n in enumerate(CAV):
    sv = f"SERVO{n}"
    for tag, desc, kind, base, stride, div, rw, scr in (
            ("JOG_SPEED", "Jog speed", "D", 1000, 15, 1, "rw", "Servo Setting"),
            ("ACCEL", "Acceleration", "D", 1007, 15, 1, "rw", "Servo Setting"),
            ("DECEL", "Deacceleration", "D", 1009, 15, 1, "rw",
             "Servo Setting"),
            ("ACTUAL_SPEED", "Actual speed", "D", 2002, 6, 1, "ro",
             "Servo Setting"),
            ("SERVO_ON", "Servo ON button", "M", 1000, 10, 1, "rw",
             "Servo Setting"),
            ("TEACH0", "TEACH '0' button", "M", 1003, 10, 1, "pulse",
             "Servo Setting"),
            ("F_DN", "Positioning F-DN (forward)", "M", 1001, 10, 1, "pulse",
             "Servo Setting"),
            ("R_UP", "Positioning R-UP (reverse)", "M", 1002, 10, 1, "pulse",
             "Servo Setting"),
            ("RESET", "Reset button (= RESET ALARM)", "M", 1007, 10, 1,
             "pulse", "Servo Setting, Servo Status"),
            ("HOME_SR", "Home sensor input", "X", 15, 10, 1, "ro",
             "Servo Setting"),
            ("READY", "Ready lamp", "M", 2000, 13, 1, "ro",
             "Servo Setting, Servo Status"),
            ("BUSY", "Busy lamp", "M", 2004, 13, 1, "ro",
             "Servo Setting, Servo Status"),
            ("HALT", "Halt lamp", "M", 1009, 10, 1, "ro",
             "Servo Setting, Servo Status"),
            ("ALARM_CODE", "Alarm code", "D", 2005, 12, 1, "ro",
             "Servo Setting, Servo Status"),
            ("ALARM", "Alarm lamp", "M", 2006, 13, 1, "ro",
             "Servo Setting, Servo Status"),
            ("WARNING", "Warning lamp", "M", 2007, 13, 1, "ro",
             "Servo Setting, Servo Status"),
            ("COM", "Communication lamp", "M", 2010, 13, 1, "ro",
             "Servo Setting, Servo Status"),
            ("STOP", "Stop lamp / button", "M", 1008, 10, 1, "rw",
             "Servo Setting, Servo Status")):
        add(scr, f"{sv}_{tag}", desc, kind, f"{kind}{base + stride * i}",
            div, "", rw)
    add("Servo Setting", f"{sv}_HOME_MODE_ENABLE",
        "Home mode enable (PC setting, stored in the recipe)", "PC",
        "SQLite", "", "", "rw")

# ================================================================ SETTINGS
LIM_REGS = {"ON2OFF": {"CURRENT": (215, 222), "MVD": (216, 223),
                      "CONTPT": (217, 224), "OPFORCE": (218, 225)},
            "OFF2ON": {"CURRENT": (201, 207), "MVD": (202, 208),
                       "CONTPT": (203, 209), "OPFORCE": (204, 210)}}
for dname, regs in LIM_REGS.items():
    for p, (mn, mx) in regs.items():
        add("Settings - Limits", f"LIM_{dname}_{p}_MIN",
            f"Shared limit {p} MIN ({dname}) - all cavities", "D", f"D{mn}",
            10, "", "rw")
        add("Settings - Limits", f"LIM_{dname}_{p}_MAX",
            f"Shared limit {p} MAX ({dname}) - all cavities", "D", f"D{mx}",
            10, "", "rw")
    for p in ("TESTVOLT", "RES_ZERO", "RES_CONTACT"):
        for b in ("MIN", "MAX"):
            add("Settings - Limits", f"LIM_{dname}_{p}_{b}",
                f"Shared limit {p} {b} ({dname})", "D", "MAPPING REQUIRED",
                10, "", "rw")
    for b in ("MIN", "MAX"):
        add("Settings - Limits", f"LIM_{dname}_MAXTRAVEL_{b}",
            f"Shared limit Max Travel {b} ({dname}) - PC only", "PC",
            "SQLite", 10, "mm", "rw")
add("Settings - Limits", "RES_TEST_CURRENT",
    "Contact switch resistance test current - code 1-5 = "
    "0.5/2/2.5/3.5/4.5 A", "D", "MAPPING REQUIRED", "", "A", "rw")
for i, c in enumerate(CAV):
    on_base, off_base = [362, 374, 386, 398][i], [356, 368, 380, 392][i]
    for j, p in enumerate(("CURRENT", "MVD", "CONTPT", "OPFORCE")):
        add("Settings - Offsets", f"CAV{c}_ON2OFF_{p}_OFFSET",
            f"Cavity {c} {p} offset (ON TO OFF)", "D", f"D{on_base + j}",
            10, "", "rw")
        add("Settings - Offsets", f"CAV{c}_OFF2ON_{p}_OFFSET",
            f"Cavity {c} {p} offset (OFF TO ON)", "D", f"D{off_base + j}",
            10, "", "rw")
    for dname in ("ON2OFF", "OFF2ON"):
        for p in ("TESTVOLT", "RES_ZERO", "RES_CONTACT"):
            add("Settings - Offsets", f"CAV{c}_{dname}_{p}_OFFSET",
                f"Cavity {c} {p} offset ({dname})", "D", "MAPPING REQUIRED",
                10, "", "rw")
        add("Settings - Offsets", f"CAV{c}_{dname}_MAXTRAVEL_OFFSET",
            f"Cavity {c} Max Travel offset ({dname}) - PC only", "PC",
            "SQLite", 10, "mm", "rw")
for i, c in enumerate(CAV):
    add("Settings - Bypass", f"CAV_BYPASS_CAV{c}", f"Cavity {c} bypass",
        "M", "MAPPING REQUIRED", 1, "", "rw")
    add("Settings - Bypass", f"PID_BYPASS_CAV{c}", f"Cavity {c} PID bypass",
        "M", "MAPPING REQUIRED", 1, "", "rw")
for tag, desc in (("AIR_PRESSURE_BYPASS", "Air pressure bypass"),
                  ("PRINTER_BYPASS", "Printer bypass"),
                  ("SCANNER_BYPASS", "Scanner bypass")):
    add("Settings - Bypass", tag, desc, "M", "MAPPING REQUIRED", 1, "", "rw")
for tag, desc, reg, div in (
        ("HOME_POS", "Home position", "D333", 10),
        ("HOME_SPEED", "Home speed", "D334", 1),
        ("MAX_POS", "Max position", "D336", 10),
        ("TEST_SPEED", "Test speed", "D337", 1),
        ("FORCE_CHK_POS", "Force check position", "D339", 10),
        ("BATCH_TIME", "Batch time", "D340", 10),
        ("MAX_TRAVEL_SET", "Max travel set value", "D570", 10),
        ("BATCH_SET", "Batch count set value", "D402", 1)):
    add("Settings - General", tag, desc, "D", reg, div, "", "rw")
add("Settings - General", "RST_BATCH_SET", "Reset batch counter", "M", "M205",
    1, "", "pulse")
for i, c in enumerate(CAV):
    add("Settings - General", f"RST_CAV{c}_COUNT", f"Reset cavity {c} counter",
        "M", f"M{[210, 211, 212, 213][i - 1]}", 1, "", "pulse")
add("Settings - General", "TEST_VOLTAGE", "Test voltage (PC only)", "PC",
    "SQLite", 1, "V", "rw")
for i in range(5):
    add("Load Cell", f"LOADCELL{i + 1}_DISPLAY",
        f"Load cell {i + 1} display value", "D", f"D{170 + i}", 10, "", "rw")
    add("Load Cell", f"LOADCELL{i + 1}_ONLINE",
        f"Load cell {i + 1} online value (same as CAV{i + 1}_OP_FORCE)",
        "D", f"D{175 + i}", 10, "", "ro")
    add("Load Cell", f"LOADCELL{i + 1}_CHANGE",
        f"Load cell {i + 1} change value", "D", f"D{411 + i}", 10, "", "rw")
    add("Load Cell", f"LOADCELL{i + 1}_SET",
        f"Load cell {i + 1} SET button", "M", "D410", 1, "", "pulse",
        bit=f"b{i}")
# ---- Settings - Counters: EVERY tag of the Counters page of the
# RECIPE & COUNTERS tab - value = live register, preset = recipe/SQLite,
# RESET = the PLC pulse coil that clears it (write-0 where no coil exists)
for tag, desc, typ, reg, div, unit, rw in (
        ("PROD_COUNT", "Production Counter value (SET writes / RESET writes 0)",
         "D", "D602", 1, "pcs", "rw"),
        ("BATCH_COUNT", "Batch Counter value", "D", "D610", 1, "pcs", "rw"),
        ("BATCH_PRESET", "Batch Counter preset (SAVE)", "PC", "SQLite", 1,
         "pcs", "rw"),
        ("RST_BATCH", "Batch Counter RESET pulse", "M", "M208", 1, "", "pulse"),
        ("CAV1_COUNT", "Coupler Counter 1 value (CAV1_COUNT)", "D", "D620", 1,
         "pcs", "rw"),
        ("CAV2_COUNT", "Coupler Counter 2 value (CAV2_COUNT)", "D", "D622", 1,
         "pcs", "rw"),
        ("CAV3_COUNT", "Coupler Counter 3 value (CAV3_COUNT)", "D", "D624", 1,
         "pcs", "rw"),
        ("CAV4_COUNT", "Coupler Counter 4 value (CAV4_COUNT)", "D", "D628", 1,
         "pcs", "rw"),
        ("COUPLER_1_PRESET", "Coupler Counter 1 preset (SAVE)", "PC",
         "SQLite", 1, "pcs", "rw"),
        ("COUPLER_2_PRESET", "Coupler Counter 2 preset (SAVE)", "PC",
         "SQLite", 1, "pcs", "rw"),
        ("COUPLER_3_PRESET", "Coupler Counter 3 preset (SAVE)", "PC",
         "SQLite", 1, "pcs", "rw"),
        ("COUPLER_4_PRESET", "Coupler Counter 4 preset (SAVE)", "PC",
         "SQLite", 1, "pcs", "rw"),
        ("CAV1_COUNT_RESET", "Coupler Counter 1 RESET pulse", "M", "M210", 1,
         "", "pulse"),
        ("CAV2_COUNT_RESET", "Coupler Counter 2 RESET pulse", "M", "M211", 1,
         "", "pulse"),
        ("CAV3_COUNT_RESET", "Coupler Counter 3 RESET pulse", "M", "M212", 1,
         "", "pulse"),
        ("CAV4_COUNT_RESET", "Coupler Counter 4 RESET pulse", "M", "M213", 1,
         "", "pulse"),
        ("CAV1_OK_COUNT", "OK Counter Cavity 1 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("CAV2_OK_COUNT", "OK Counter Cavity 2 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("CAV3_OK_COUNT", "OK Counter Cavity 3 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("CAV4_OK_COUNT", "OK Counter Cavity 4 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("CAV1_NG_COUNT", "NG Counter Cavity 1 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("CAV2_NG_COUNT", "NG Counter Cavity 2 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("CAV3_NG_COUNT", "NG Counter Cavity 3 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("CAV4_NG_COUNT", "NG Counter Cavity 4 value", "D", "MAPPING REQUIRED",
         1, "pcs", "rw"),
        ("TARGET", "Target Counter value (SET writes / RESET writes 0)", "D",
         "D402", 1, "pcs", "rw"),
        ("LINE_SPEED", "Line Speed value, Qty per hour (SET only)", "PC",
         "SQLite", 1, "qty/h", "rw"),
        ("OK_COUNT", "Global OK counter (Auto strip)", "D", "D604", 1, "pcs",
         "ro"),
        ("RST_OK", "Global OK counter RESET pulse", "M", "M206", 1, "", "pulse"),
        ("NG_COUNT", "Global NG counter (Auto strip)", "D", "D608", 1, "pcs",
         "ro"),
        ("RST_NG", "Global NG counter RESET pulse", "M", "M207", 1, "", "pulse"),
        ("COUPLER_COUNT", "Global coupler counter (Auto strip)", "D", "D414",
         1, "pcs", "ro"),
        ("AUTO_CYCLE_TIME", "Cycle time counter", "D", "D107", 10, "s", "ro")):
    add("Settings - Counters", tag, desc, typ, reg, div, unit, rw)
for tag, desc in (
        ("MODEL_CODE", "Recipe / model code"),
        ("MODEL_NAME", "Recipe / model name"),
        ("MODEL_NO", "Model number"),
        ("DESCRIPTION", "Recipe description"),
        ("BARCODE_TYPE", "Barcode type"),
        ("IMAGE_PATH", "Recipe image path"),
        ("SWITCH_TYPE", "Contact based / resistance based"),
        ("OFF_TO_ON_ENABLED", "OFF TO ON column toggle"),
        ("RES_TEST_CURRENT", "Resistance test current selection (A)"),
        ("RECIPE_NO", "Unique recipe number")):
    add("Recipe (PC)", tag, desc, "PC", "SQLite", "", "", "rw")
# recipe structure: module / state names, recipe counters, recipe globals
# (the description carries the machine key used by the Excel round-trip)
for i, c in enumerate(CAV):
    add("Recipe (PC)", f"CAVITY{c}_MODULE_NAME",
        f"Cavity {c} module name (recipe key module.{i}.name)", "PC",
        "SQLite", "", "", "rw", dtype="STRING/ASCII")
    add("Recipe (PC)", f"CAVITY{c}_ON2OFF_STATE_NAME",
        f"Cavity {c} ON TO OFF state name "
        f"(recipe key module.{i}.state.0.name)", "PC", "SQLite", "", "",
        "rw", dtype="STRING/ASCII")
    add("Recipe (PC)", f"CAVITY{c}_OFF2ON_STATE_NAME",
        f"Cavity {c} OFF TO ON state name "
        f"(recipe key module.{i}.state.1.name)", "PC", "SQLite", "", "",
        "rw", dtype="STRING/ASCII")
for key, lab in (("batch_preset", "Batch counter preset"),
                 ("coupler_preset", "Coupler counter preset (single key)"),
                 ("target", "Target counter"),
                 ("line_speed", "Line speed, qty per hour")):
    add("Recipe (PC)", f"RECIPE_COUNTER_{key.upper()}",
        f"{lab} (recipe key counter.{key})", "PC", "SQLite", "", "", "rw",
        dtype="UINT")
for key, lab, dtype in (
        ("home_pos", "Home position", "Scaled INT/UINT"),
        ("home_speed", "Home speed", "INT"),
        ("max_pos", "Max position", "Scaled INT/UINT"),
        ("test_speed", "Test speed", "INT"),
        ("force_chk_pos", "Force check position", "Scaled INT/UINT"),
        ("batch_time", "Batch time", "Scaled INT/UINT"),
        ("max_travel_set", "Max travel set value", "Scaled INT/UINT"),
        ("batch_set", "Batch count set value", "UINT"),
        ("test_voltage", "Test voltage (V)", "REAL/FLOAT32"),
        ("lc1_display", "Load cell 1 display calibration", "Scaled INT/UINT"),
        ("lc2_display", "Load cell 2 display calibration", "Scaled INT/UINT"),
        ("lc3_display", "Load cell 3 display calibration", "Scaled INT/UINT"),
        ("lc4_display", "Load cell 4 display calibration", "Scaled INT/UINT"),
        ("lc5_display", "Load cell 5 display calibration", "Scaled INT/UINT"),
        ("lc1_change", "Load cell 1 change calibration", "Scaled INT/UINT"),
        ("lc2_change", "Load cell 2 change calibration", "Scaled INT/UINT"),
        ("lc3_change", "Load cell 3 change calibration", "Scaled INT/UINT"),
        ("lc4_change", "Load cell 4 change calibration", "Scaled INT/UINT"),
        ("lc5_change", "Load cell 5 change calibration", "Scaled INT/UINT")):
    add("Recipe (PC)", f"RECIPE_GLOBAL_{key.upper()}",
        f"{lab} (recipe key global.{key})", "PC", "SQLite", "", "", "rw",
        dtype=dtype)
for tag, desc in (("QR_PART", "QR customer part no"),
                  ("OUT_PART", "Out customer part no"),
                  ("INDEX_REV", "Index rev no"),
                  ("SUPPLIER", "Supplier code"),
                  ("BAL_PART", "Bal part no")):
    add("Settings - Recipe", f"PRINTER_{tag}", desc, "PC", "SQLite",
        "", "", "rw")

# ================================================================ IO
for kind, base in (("X", 7900), ("Y", 7910)):
    for w in range(5):
        add("Input & Output", f"IO_{kind}_PACKED_{w}",
            f"{kind}{w * 20}-{kind}{w * 20 + 17} packed 16 bit "
            f"(low bit = lowest point)" if w < 4 else "spare word of the block",
            "D", f"D{base + w}", 1, "", "ro")
    for n in range(64):
        add("Input & Output", f"{kind}{n:o}",
            f"{'Input' if kind == 'X' else 'Output'} {kind}{n:o} = "
            f"D{base + n // 16} bit {n % 16} (coil "
            f"M{(6000 if kind == 'X' else 6100) + n})",
            kind, f"D{base + n // 16}", 1, "", "ro", bit=f"b{n % 16}")

# ================================================================ misc
add("Comments", "COMMENT", "Comment text (stored in SQLite)", "PC",
    "SQLite", "", "", "rw")


# ====================================================== merge with edits
# The workbook is EDITABLE: anything typed by hand (YOUR PLC ADDRESS,
# HMI Register corrections, descriptions, types) is preserved.  Re-run
#     python tools/build_tag_master.py
# after adding/removing tags in the code: new tags are appended with an
# empty address, deleted tags move to the REMOVED TAGS sheet.
MANIFEST = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "tag_manifest.json")
NCOL = 12

old = {}
old_order = []
if os.path.exists(OUT):
    owb = load_workbook(OUT)
    ows = owb["TAG LIST"]
    for r in range(2, ows.max_row + 1):
        vals = [ows.cell(row=r, column=c).value for c in range(1, NCOL + 1)]
        if vals[2] in (None, ""):
            continue
        if all(v in (None, "") for v in vals[1:]):
            continue
        old[(vals[1], vals[2])] = vals
        old_order.append((vals[1], vals[2]))
    owb.close()

prev = set()
if os.path.exists(MANIFEST):
    try:
        with open(MANIFEST, encoding="utf-8") as f:
            prev = {tuple(x) for x in json.load(f)}
    except Exception:
        prev = set()


def _merged(key, code_row):
    """user-edited cells win; empty user cells take the code value."""
    code_cells = list(code_row[2:]) + [""]
    o = old.pop(key, None)
    if o is None:
        cands = [k for k in old if k[1] == key[1]]
        if len(cands) == 1:
            o = old.pop(cands[0])
    if o is None:
        return code_cells, False
    out = []
    for u, c in zip(o[3:12], code_cells):
        out.append(u if u not in (None, "") else c)
    return out, True


sheet_rows = []
kept = added = 0
for row in rows:
    key = (row[0], row[1])
    cells, was_old = _merged(key, row)
    sheet_rows.append([row[0], row[1], *cells])
    if was_old:
        kept += 1
    else:
        added += 1

removed_rows = []
user_rows = []
for key in old_order:
    if key not in old:
        continue
    vals = old[key]
    if key in prev:
        removed_rows.append(vals)
    else:
        user_rows.append(vals[1:NCOL])

final_rows = sheet_rows + user_rows      # 11 cells: screen, tag, ... addr

# same tag on several screens: copy a filled address to empty siblings
addr_by_tag = {}
for r11 in final_rows:
    if r11[10] not in (None, ""):
        addr_by_tag.setdefault(r11[1], r11[10])
filled = 0
for r11 in final_rows:
    if r11[10] in (None, "") and r11[1] in addr_by_tag:
        r11[10] = addr_by_tag[r11[1]]
        filled += 1

# ================================================================ workbook
wb = Workbook()
ws = wb.active
ws.title = "TAG LIST"
hdr = ["No.", "Screen", "Tag Name", "Description", "Type", "Data Type",
       "HMI Register", "Bit", "DIV", "Unit", "RW", "YOUR PLC ADDRESS"]
hdr_font = Font(bold=True, color="FFFFFF")
hdr_fill = PatternFill("solid", fgColor="1F3044")
fill_addr = PatternFill("solid", fgColor="FFF6CC")
ws.append(hdr)
for i, r11 in enumerate(final_rows, start=1):
    ws.append([i, *r11])
for c in ws[1]:
    c.font = hdr_font
    c.fill = hdr_fill
    c.alignment = Alignment(horizontal="center")
for r in range(2, ws.max_row + 1):
    ws.cell(row=r, column=12).fill = fill_addr
widths = [5, 20, 30, 56, 6, 15, 18, 5, 5, 5, 7, 20]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[chr(64 + i)].width = w
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:L{ws.max_row}"

# dropdown lists - anyone editing the file picks from the list
for col, formula in (
        ("E", '"D,M,X,Y,PC"'),
        ("F", '"BOOL,INT,UINT,DINT,UDINT,REAL/FLOAT32,DOUBLE/FLOAT64,'
              'Scaled INT/UINT,STRING/ASCII"'),
        ("K", '"ro,rw,pulse"')):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showDropDown=False)
    ws.add_data_validation(dv)
    dv.add(f"{col}2:{col}{ws.max_row}")

# tags that disappeared from the code - never silently dropped
if removed_rows:
    rs = wb.create_sheet("REMOVED TAGS")
    rs.append(hdr + ["NOTE"])
    for vals in removed_rows:
        rs.append([*vals, "tag removed from the code - re-run "
                          "tools/build_tag_master.py to refresh"])
    for i, w in enumerate(widths + [50], start=1):
        rs.column_dimensions[chr(64 + i)].width = w
    for c in rs[1]:
        c.font = hdr_font
        c.fill = hdr_fill

notes = wb.create_sheet("Notes")
for line in [
    "GENERATED + EDITABLE FILE",
    "- After adding/removing tags in the code run:   python tools/build_tag_master.py",
    "  Your edits (YOUR PLC ADDRESS, HMI Register, descriptions, types) are kept;",
    "  new code tags are appended, deleted tags move to the REMOVED TAGS sheet.",
    "- Type / Data Type / RW columns have dropdown lists - pick from the list.",
    "- In the app (PLC Address Mapping screen) the same grid is editable:",
    "  double-click Type / Data Type / RW for the dropdown, other cells to",
    "  type; Save stores the edits with the PLC map.",
    "- Whenever a tag is added or removed in the code, its row must appear /",
    "  disappear here too: edit the tables in tools/build_tag_master.py and",
    "  re-run it (merge mode - hand edits are kept, deleted tags are listed",
    "  on the REMOVED TAGS sheet, never silently dropped).",
    "- Import into the app: PLC Address Mapping screen -> IMPORT TAG_MASTER reads",
    "  this file (registers 40001+D, coils 8193+M, inputs 10001+X octal) and",
    "  replaces the old PLC mapping.",
    "",
    "CONVENTIONS",
    "- DIV: engineering value = raw / DIV (10 = one decimal place).",
    "- RW: ro = read only, rw = read/write, pulse = momentary command.",
    "- Type: D = data register, M = coil/memory bit, X = input, PC = no PLC register (SQLite / PC only).",
    "- Bit: bit position inside a packed register (IO points, load cell SET).",
    "- MAPPING REQUIRED = no address exists in the HMI program yet.",
    "",
    "DATA TYPE LEGEND (Data Type column)",
    "BOOL            1 bit (M/X/Y address typically)          ON/OFF",
    "INT             1 x 16-bit D word   -32768..32767       signed integer",
    "UINT            1 x 16-bit D word   0..65535            unsigned integer (counters)",
    "DINT            2 x 16-bit D words  -2147483648..2147483647   32-bit signed (2 consecutive words)",
    "UDINT           2 x 16-bit D words  0..4294967295       32-bit unsigned (2 consecutive words)",
    "REAL/FLOAT32    2 x 16-bit D words  IEEE-754 32-bit float",
    "DOUBLE/FLOAT64  4 x 16-bit D words  IEEE-754 64-bit float",
    "Scaled INT/UINT 1 x 16-bit D word   engineering = raw x scale (DIV=10 -> raw 123 = 12.3)",
    "STRING/ASCII    multiple D words / PC text               barcode, model name, comments",
    "",
    "SECTION GUIDE",
    "- Recipe (PC): tags stored in the recipe; the description carries the",
    "  machine key of the Excel round-trip (module.n..., counter...., global....).",
    "- Settings - Counters: value / preset / RESET rows of the Counters page",
    "  of the RECIPE & COUNTERS tab.",
    "",
    "No tag in this project currently uses DINT / UDINT / DOUBLE -",
    "REAL/FLOAT32 is used by the recipe tag test_voltage only. If the PLC",
    "sends 32-bit values, say so when returning the file and the mapping will",
    "reserve 2 (or 4) consecutive words for those tags.",
    "",
    "KNOWN CONFLICTS TO RESOLVE",
    "- LOADCELL1-5_CHANGE: TAG_LIST says D141-D145, but D141/D142 are CAV2 OFFTOON",
    "  Cont. Break Point / Op. Force and D145 is CAV3 ONTOOFF current.",
    "  The app currently uses D411-D415 (from the HMI picture).",
    "- CAV2_OP_FORCE = LOADCELL2_ONLINE = D176: deliberate sharing per TAG_LIST.",
    "- CAV{n}_POS_MOD = SERVO{n}_JOG_MODE (same HMI bit M1004+10n).",
    "- RES_TEST_CURRENT (contact switch): code written to one register -",
    "  1 = 0.5 A, 2 = 2 A, 3 = 2.5 A, 4 = 3.5 A, 5 = 4.5 A.",
    "- MAX TRAVEL: D60 actual (one register, all cavities), D570 set value.",
]:
    notes.append([line])
notes.column_dimensions["A"].width = 110

wb.save(OUT)

# remember which tags exist in the code (so a later deletion is detected)
with open(MANIFEST, "w", encoding="utf-8") as f:
    json.dump([list(k) for k in
               [(r[0], r[1]) for r in rows]], f, indent=0)

from collections import Counter
print(f"OK  {OUT}: {len(final_rows)} tags (kept {kept}, new {added}, "
      f"removed {len(removed_rows)}, user-added {len(user_rows)}, "
      f"addresses copied to siblings {filled})")
for k, v in Counter(r[0] for r in final_rows).items():
    print(f"    {k:28s} {v}")
