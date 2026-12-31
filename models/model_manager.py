"""
Model definitions - modules, states, limits, counters per model (recipe style)
Definition JSON structure:
{
  "model_code": "SW-1267G",
  "model_name": "Control Switch LH",
  "model_no": 3,
  "recipe_no": 1,         # UNIQUE per recipe (user assigned or auto)
  "description": "...",
  "barcode_type": "Switch Old",
  "modules": [
    {"name": "Dipper Module", "bypass": false, "test_cycle": 2,
     "current_offset": 0.0, "voltage_offset": 0.0,
     "states": [
        {"name": "LOW", "coil": 0, "amp_reg": 100, "volt_reg": 101,
         "mvd_min": 0.0, "mvd_max": 0.55, "cur_min": 0.5, "cur_max": 5.0},
        ...
     ]}
  ],
  "global": {"illum_min":0.0,"illum_max":0.08,"debounce":0.2,"hold":0.2,
             "check_time":0.6,"dot_mark":1.0,"test_voltage":12.0},
  "counters": {"batch":10000,"coupler":10000,"target":0,"line_speed":500},
  "printer": {"qr_part":"","out_part":"","index_rev":"","supplier":"","bal_part":""},
  "bypasses": {"camera":true, "scanner":false, ...},
  "plc_map": {"result_reg": 6, "batch_reg": 0, "coupler_reg": 1,
              "ok_reg": 2, "ng_reg": 3, "prod_reg": 4, "target_reg": 5,
              "cycle_reg": 7}
}
"""
import logging
from typing import Dict, List, Optional

logger = logging.getLogger(__name__)

# Coil / register address layout
FIRST_COIL = 0
FIRST_AMP_REG = 100       # measurements: amp, volt pairs
COUNTER_REGS = {"batch": 0, "coupler": 1, "ok": 2, "ng": 3, "prod": 4, "target": 5, "result": 6, "cycle": 7}

# Every switch shows the complete union of modules (user requirement: settings
# shows all modules for any selected recipe; a module is only hidden on the
# Testing screen when its BYPASS is on). Order matters for the 2-column
# settings grid: Call/ABS sits below Horn, Start below CNG,
# Navigation (the widest panel) shares a row with Keyless.
# Navigation carries the RESISTANCE limits (per state + module offset).
# (Pass Module was removed at the user's request.)
UNI_MODULES = [
    {"name": "Dipper Module", "states": ["LOW", "HIGH", "PASS"]},
    {"name": "Blinker Module", "states": ["LEFT", "RIGHT", "OFF"]},
    {"name": "Horn Module", "states": ["OFF", "HORN"]},
    {"name": "CNG Module", "states": ["PETROL", "CNG"]},
    {"name": "Call Module", "states": ["OFF", "ABS"]},
    {"name": "Start Module", "states": ["OFF", "START"]},
    {"name": "Navigation Module", "states": ["OFF", "UP", "DOWN", "LEFT", "RIGHT"],
     "resistance": True},
    {"name": "Keyless Module", "states": ["FREE", "PUSH"]},
    {"name": "Hazard Module", "states": ["OFF", "ON"]},
]

# Module variants per model family (kept for compatibility - every variant
# now resolves to the same complete module set)
MODULE_SETS = {
    "A": UNI_MODULES,
    "B": UNI_MODULES,
    "C": UNI_MODULES,
}

DEFAULT_BYPASSES = [
    "Camera Bypass", "ILLumination Current ByPass", "Blinker Limit Switch Bypass",
    "Scanner ByPass", "Wire Length Check ByPass", "PID ByPass",
    "Body Short ByPass", "Pressure Guage ByPass", "Printer ByPass",
    "Upper Cover Case ByPass", "PCB Voltage ByPass",
]


def build_default_definition(model_code: str, model_name: str, variant: str = "A") -> Dict:
    modules_def = MODULE_SETS.get(variant, MODULE_SETS["A"])
    coil = FIRST_COIL
    amp_reg = FIRST_AMP_REG
    modules = []
    for md in modules_def:
        states = []
        for sname in md["states"]:
            st = {
                "name": sname,
                "coil": coil,
                "amp_reg": amp_reg,
                "volt_reg": amp_reg + 1,
                "res_reg": amp_reg + 2,
                # OK/NG lamp register: 0 gray, 1 green OK, 2 red NG
                "status_reg": amp_reg + 3,
                "mvd_min": 0.0, "mvd_max": 0.550,
                "cur_min": 0.500, "cur_max": 5.000,
            }
            if md.get("resistance"):
                st["res_min"] = 0.0
                st["res_max"] = 0.0
            states.append(st)
            coil += 1
            amp_reg += 4
        mod = {
            "name": md["name"],
            "bypass": False,
            "test_cycle": 2,
            "current_offset": 0.0,
            "voltage_offset": 0.0,
            # register that colors the module NAME block on the testing
            # screen (0 faint gray / 1 yellow / 2 green / 3 red)
            "status_reg": amp_reg,
            "states": states,
        }
        amp_reg += 1
        if md.get("resistance"):
            mod["resistance_off"] = 0.0
        modules.append(mod)
    return {
        "model_code": model_code,
        "model_name": model_name,
        "model_no": 0,
        "recipe_no": 0,     # unique per recipe - auto-assigned on save
        "description": model_name,
        "barcode_type": "Switch Old",
        "image_path": "",
        "modules": modules,
        "global": {
            "illum_min": 0.000, "illum_max": 0.080, "illum_offset": 0.000,
            "pcb_volt_min": 0.000, "pcb_volt_max": 0.000, "pcb_volt_offset": 0.000,
            "debounce": 0.200, "hold": 0.200,
            "check_time": 0.600, "dot_mark": 1.0,
            "test_voltage": 12.000,
            "cam1_angle": 0.0, "cam2_angle": 0.0, "cam3_angle": 0.0,
            "cam1_pos": 0.0, "cam2_pos": 0.0, "cam3_pos": 0.0,
            "testing_angle": 0.0, "marking_angle": 0.0,
        },
        "counters": {"batch_preset": 10000, "coupler_preset": 10000,
                     "target": 0, "line_speed": 500},
        "printer": {"qr_part": "96311070000", "out_part": "963.11.070.000",
                    "index_rev": "003", "supplier": "100221", "bal_part": "JP401417"},
        "bypasses": {name: (name in ("Camera Bypass", "Wire Length Check ByPass",
                                     "Upper Cover Case ByPass"))
                     for name in DEFAULT_BYPASSES},
        # plc_map: counters/flags + illumination + pcb voltage registers
        "plc_map": dict(COUNTER_REGS, **{
            "illum_amp": 30, "illum_volt": 31, "illum_status": 32,
            "pcb_volt": 33, "pcb_status": 34,
        }),
    }


# ---------------------------------------------------------------------------
# Brake switch tester (SW-0546W family): 4 cavities x 2 directions
# ---------------------------------------------------------------------------
# A definition is "brake shaped" when it carries switch_type - the marker
# set by build_brake_definition().  Brake definitions bypass every legacy
# migration (coil/amp/volt layout, nav order, status_reg assignment) because
# they carry their own explicit register fields.
BRAKE_DIRECTIONS = ["ON TO OFF", "OFF TO ON"]
# snake_case direction keys used in limits / offsets
BRAKE_DIR_KEYS = ["on_to_off", "off_to_on"]
# contact switch: 5 measured rows (VB reference); resistance switch: 2
BRAKE_CONTACT_ROWS = [
    ("testvolt", "Testing Volt(V)", "testvolt_reg"),
    ("current", "Testing Cur.(A)", "cur_reg"),
    ("mvd", "MVD(V)", "mvd_reg"),
    ("cont_point", "Cont. Break Point(mm)", "contpt_reg"),
    ("op_force", "Operating Force(gF)", "opforce_reg"),
    ("max_travel", "Max Travel(mm)", "max_travel_reg"),
]
BRAKE_RES_ROWS = [
    ("res_zero", "Resist 0(Ohm)", "res_zero_reg"),
    ("res_contact", "Resist CP(Ohm)", "res_contact_reg"),
    # resistance mode also displays these (shared registers of the servo)
    ("cont_point", "Cont. Break Point(mm)", "contpt_reg"),
    ("op_force", "Operating Force(gF)", "opforce_reg"),
    ("max_travel", "Max Travel(mm)", "max_travel_reg"),
]
BRAKE_ALL_PARAMS = ["testvolt", "current", "mvd", "cont_point", "op_force",
                    "res_zero", "res_contact", "max_travel"]
# decimal places (raw = value x 10^dec) per measurement field - stored in
# addr_meta so the PLC map Dec. column can override per address
BRAKE_FIELD_DEC = {"cur_reg": 2, "mvd_reg": 2, "contpt_reg": 2,
                   "opforce_reg": 0, "testvolt_reg": 2,
                   "res_zero_reg": 3, "res_contact_reg": 3,
                   # max travel D60 is DIV 10 (mm)
                   "max_travel_reg": 1}
# state register fields of a brake recipe
BRAKE_STATE_ADDR_FIELDS = ["coil", "testvolt_reg", "cur_reg", "mvd_reg",
                           "contpt_reg", "opforce_reg", "res_zero_reg",
                           "res_contact_reg", "status_reg"]
# module-level address fields of a brake recipe
BRAKE_MOD_ADDR_FIELDS = ["status_reg", "ok_reg", "ng_reg", "coupler_reg",
                         "rst_reg", "input_x"]
# panels that do not exist on this machine - hidden on the Auto screen
BRAKE_HIDDEN_BYPASSES = ("Camera Bypass", "Wire Length Check ByPass",
                         "Upper Cover Case ByPass",
                         "ILLumination Current ByPass",
                         "PCB Voltage ByPass")

# SETTINGS general page defaults (HMI D333+ / load cells D170+, D411+)
BRAKE_GLOBAL_DEFAULTS = {
    "home_pos": 0.0, "home_speed": 0.0, "max_pos": 0.0,
    "test_speed": 0.0, "force_chk_pos": 0.0, "batch_time": 0.0,
    "max_travel_set": 0.0, "batch_set": 0.0, "test_voltage": 12.000,
    # load cell calibration: DISPLAY D170-174 / CHANGE D411-415 (DIV 10)
    "lc1_display": 0.0, "lc2_display": 0.0, "lc3_display": 0.0,
    "lc4_display": 0.0, "lc5_display": 0.0,
    "lc1_change": 0.0, "lc2_change": 0.0, "lc3_change": 0.0,
    "lc4_change": 0.0, "lc5_change": 0.0,
}
# legacy global keys that must not live on a brake recipe (illumination /
# PCB / cameras / legacy timing belong to the old switch testers)
BRAKE_LEGACY_GLOBAL = (
    "illum_min", "illum_max", "illum_offset",
    "pcb_volt_min", "pcb_volt_max", "pcb_volt_offset",
    "debounce", "hold", "check_time", "dot_mark",
    "cam1_angle", "cam2_angle", "cam3_angle",
    "cam1_pos", "cam2_pos", "cam3_pos",
    "testing_angle", "marking_angle",
)
# PLC-map rows with a known HMI register (dec = decimal point)
BRAKE_GLOBAL_META = {
    "plcmap.max_travel": {"type": "SCALED INT", "access": "READ ONLY",
                          "dec": 1},
    "plcmap.max_travel_set": {"type": "SCALED INT", "access": "EDITABLE",
                              "dec": 1},
    "plcmap.rst_batch_set": {"type": "MEMORY BIT", "access": "EDITABLE"},
    "plcmap.res_test_current": {"type": "SIGNED BIN16", "access": "EDITABLE"},
    "plcmap.comment": {"type": "UNSIGNED BIN16", "access": "READ ONLY"},
    "plcmap.screen_no": {"type": "UNSIGNED BIN16", "access": "EDITABLE"},
}
# global registers with an HMI default (added by heal to older recipes)
BRAKE_PLC_MAP_DEFAULTS = {"max_travel": 60, "max_travel_set": 570,
                          "rst_batch_set": 205, "res_test_current": None,
                          "comment": 0, "screen_no": 10}
# recipe-level bypass switches (HMI bits - addresses MAPPING REQUIRED):
# air pressure D330.b10, printer + scanner have no known register yet
BRAKE_BYPASS_KEYS = ("air_pressure", "printer", "scanner")
# resistance test current selection of the CONTACT switch (Testing Volt /
# Cur / MVD / Cont. Point / Force are tested at one of these currents).
# Written as a CODE into one data register / memory word:
# 1 = 0.5 A, 2 = 2 A, 3 = 2.5 A, 4 = 3.5 A, 5 = 4.5 A.
# The HMI address is not known yet - map it on the PLC map screen.
RES_TEST_CURRENTS = (0.5, 2.0, 2.5, 3.5, 4.5)
RES_TEST_CURRENT_CODES = {v: i + 1 for i, v in enumerate(RES_TEST_CURRENTS)}
RES_TEST_CURRENT_DEFAULT = 0.5


def is_brake_definition(d: Optional[Dict]) -> bool:
    """True for definitions built for the 4-cavity brake switch tester."""
    return isinstance(d, dict) and d.get("switch_type") in ("contact",
                                                            "resistance")


def _brake_zero_limits() -> Dict:
    return {dk: {p: {"min": 0.0, "max": 0.0} for p in BRAKE_ALL_PARAMS}
            for dk in BRAKE_DIR_KEYS}


def build_brake_definition(model_code: str, model_name: str) -> Dict:
    """Fresh recipe for the 4-cavity brake switch tester.

    Default addresses are the HMI registers read off the machine's own
    screens (D121+ measurements, D201/D215+ shared limits, D356+ offsets,
    D602+ counters).  Fields with no known address stay None and appear as
    empty rows on the PLC Address Mapping screen (MAPPING REQUIRED).
    """
    # per-cavity HMI registers
    coupler_regs = [620, 622, 624, 628]        # CAV1-4_COUNT
    rst_regs = [210, 211, 212, 213]            # RST CAVITY-N COUNT (M coils)

    modules = []
    addr_meta: Dict[str, Dict] = {}
    for c in range(4):
        on2off = 121 + 12 * c                  # D121 / D133 / D145 / D157
        off2on = 127 + 12 * c                  # D127 / D139 / D151 / D163
        states = []
        for si, (sname, base) in enumerate((("ON TO OFF", on2off),
                                            ("OFF TO ON", off2on))):
            states.append({
                "name": sname,
                "coil": None,                  # no force bit known yet
                "testvolt_reg": None,          # Testing Volt row (map when known)
                "cur_reg": base,
                "mvd_reg": base + 1,
                "contpt_reg": base + 2,
                "opforce_reg": base + 3,
                "res_zero_reg": None,          # resistance switch (map when known)
                "res_contact_reg": None,
                "status_reg": None,
            })
            for f in ("testvolt_reg", "cur_reg", "mvd_reg", "contpt_reg",
                      "opforce_reg", "res_zero_reg", "res_contact_reg"):
                addr_meta[f"module.{c}.state.{si}.{f}"] = {
                    "type": "SCALED INT", "access": "READ ONLY",
                    "dec": BRAKE_FIELD_DEC[f],
                }
        mod = {
            "name": f"CAVITY {c + 1}",
            "bypass": False,                   # hide cavity on Auto screen
            "pid_bypass": False,               # D330.b1-b4 (PLC side)
            "status_reg": None,                # header color reg (map when known)
            "states": states,
            "ok_reg": None,                    # per-cavity OK count (map when known)
            "ng_reg": None,                    # per-cavity NG count (map when known)
            "coupler_reg": coupler_regs[c],    # CAVn_COUNT
            "rst_reg": rst_regs[c],            # RST CAVITY-N COUNT coil
            "input_x": c,                      # X input = Sw Contact lamp
        }
        for f, t, a in (("ok_reg", "SIGNED BIN16", "EDITABLE"),
                        ("ng_reg", "SIGNED BIN16", "EDITABLE"),
                        ("coupler_reg", "SIGNED BIN16", "EDITABLE"),
                        ("rst_reg", "MEMORY BIT", "EDITABLE"),
                        ("input_x", "UNSIGNED BIN16", "READ ONLY")):
            addr_meta[f"module.{c}.{f}"] = {"type": t, "access": a}
        modules.append(mod)

    # PLC-map rows of the SETTINGS general page (max travel / batch reset)
    for fkey, meta in BRAKE_GLOBAL_META.items():
        addr_meta[fkey] = dict(meta)

    return {
        "model_code": model_code,
        "model_name": model_name,
        "model_no": 0,
        "recipe_no": 0,     # unique per recipe - auto-assigned on save
        "description": model_name,
        "barcode_type": "Switch New",
        "image_path": "",
        "switch_type": "contact",              # contact | resistance
        "off_to_on_enabled": True,             # show the OFF TO ON column
        # contact switch: current the resistance is tested at (code 1-5 in
        # the mapped register: 1 0.5 / 2 2 / 3 2.5 / 4 3.5 / 5 4.5 A)
        "res_test_current": RES_TEST_CURRENT_DEFAULT,
        "modules": modules,
        # MIN/MAX limits are SHARED by all four cavities (engineering units)
        "limits": _brake_zero_limits(),
        # offsets are DIFFERENT for each cavity: offsets[cav][dir][param]
        "offsets": {str(c): {dk: {p: 0.0 for p in BRAKE_ALL_PARAMS}
                             for dk in BRAKE_DIR_KEYS}
                    for c in range(4)},
        # SETTINGS general page (HMI D333+) + load cell calibration
        "global": dict(BRAKE_GLOBAL_DEFAULTS),
        "counters": {"batch_preset": 10000, "coupler_preset": 10000,
                     "target": 0, "line_speed": 500},
        "printer": {"qr_part": "", "out_part": "", "index_rev": "",
                    "supplier": "", "bal_part": ""},
        # machine bypasses: AIR PRESSURE (HMI D330.b10), PRINTER and SCANNER
        # (HMI bits, mapping required); cavity / PID bypasses live on each
        # module (D330.b1-b9)
        "bypasses": {name: False for name in BRAKE_BYPASS_KEYS},
        # counters / cycle time (HMI registers); no Result Reg yet - map it
        # on the PLC Address Mapping screen to enable OK/NG test recording
        "plc_map": {"prod": 602, "ok": 604, "ng": 608, "batch": 610,
                    "coupler": 414, "target": 402, "cycle": 107,
                    "max_travel": 60, "max_travel_set": 570,
                    "rst_batch_set": 205, "res_test_current": None,
                    "comment": 0, "screen_no": 10},
        "addr_meta": addr_meta,
    }


def rebuild_for_variant(d: Dict, variant: str) -> Dict:
    """Rebuild a definition whose stored module structure does not match the
    configured variant (the old Excel-import bug flattened every model to the
    variant-A template). User data is carried over by name:
      - per-state limits (mvd/cur min/max) where module + state names match
      - global / counters / printer parameters (key-wise)
      - bypass values and module bypass flags (by name)
    The PLC map and coil/register layout reset to the fresh variant's defaults
    because renumbering the structure invalidates old addresses."""
    fresh = build_default_definition(d.get("model_code", ""),
                                     d.get("model_name")
                                     or d.get("model_code", ""), variant)
    fresh["description"] = d.get("description", fresh.get("description"))
    fresh["barcode_type"] = d.get("barcode_type", fresh.get("barcode_type"))
    fresh["model_no"] = d.get("model_no", 0)
    fresh["recipe_no"] = d.get("recipe_no", 0)  # keep its unique number
    fresh["image_path"] = d.get("image_path", "")
    for section in ("global", "counters", "printer"):
        fresh[section].update(d.get(section) or {})
    stored_bypasses = d.get("bypasses") or {}
    for name in fresh.get("bypasses", {}):
        if name in stored_bypasses:
            fresh["bypasses"][name] = bool(stored_bypasses[name])
    stored_mods = {m.get("name"): m for m in d.get("modules", [])}
    for fmod in fresh["modules"]:
        smod = stored_mods.get(fmod.get("name"))
        if not smod:
            continue
        fmod["bypass"] = bool(smod.get("bypass", False))
        for k in ("voltage_offset", "current_offset", "test_cycle",
                  "resistance_off"):
            if k in smod:
                fmod[k] = smod[k]
        stored_states = {s.get("name"): s for s in smod.get("states", [])}
        for fst in fmod["states"]:
            sst = stored_states.get(fst.get("name"))
            if not sst:
                continue
            for k in ("mvd_min", "mvd_max", "cur_min", "cur_max",
                      "res_min", "res_max"):
                if k in sst:
                    fst[k] = sst[k]
    return fresh


class ModelManager:
    def __init__(self, db_handler):
        self.db = db_handler
        self._defs: Dict[str, Dict] = {}
        self._rcp_checked: set = set()   # recipes whose number was validated

    def get_definition(self, model_code: str) -> Optional[Dict]:
        if model_code in self._defs:
            return self._defs[model_code]
        d = self.db.get_model_definition(model_code)
        if d:
            # brake recipes carry explicit register fields - the legacy
            # coil/amp/volt layout rebuild must never touch them
            if not is_brake_definition(d):
                d = self._ensure_registers(d)
            self._defs[model_code] = d
        return d

    def save_definition(self, definition: Dict) -> bool:
        code = definition.get("model_code", "")
        if not code:
            return False
        # every recipe carries a UNIQUE recipe number: the user sets one in
        # Setting, otherwise the software assigns the next free number
        if not isinstance(definition.get("recipe_no"), int) \
                or definition["recipe_no"] < 1:
            definition["recipe_no"] = self.next_recipe_no(exclude_code=code)
        ok = self.db.save_model_definition(code, definition)
        if ok:
            self._defs[code] = definition
        return ok

    # ---------------- unique recipe numbers ----------------
    def _used_recipe_nos(self, exclude_code: str = "") -> set:
        used = set()
        for o in self.db.get_all_model_definitions():
            if o.get("model_code") == exclude_code:
                continue
            n = o.get("recipe_no")
            if isinstance(n, int) and n > 0:
                used.add(n)
        for c2, dd in self._defs.items():
            if c2 == exclude_code:
                continue
            n = dd.get("recipe_no")
            if isinstance(n, int) and n > 0:
                used.add(n)
        return used

    def next_recipe_no(self, exclude_code: str = "") -> int:
        """Smallest positive recipe number no other recipe uses."""
        used = self._used_recipe_nos(exclude_code)
        nn = 1
        while nn in used:
            nn += 1
        return nn

    def recipe_no_owner(self, number: int,
                        exclude: str = "") -> Optional[str]:
        """Model code that already uses this recipe number (None = free)."""
        if number < 1:
            return None
        for o in self.db.get_all_model_definitions():
            if o.get("model_code") != exclude and o.get("recipe_no") == number:
                return o.get("model_code")
        for c2, dd in self._defs.items():
            if c2 != exclude and dd.get("recipe_no") == number:
                return c2
        return None

    def _migrate_recipe_no(self, d: Optional[Dict]) -> Optional[Dict]:
        """Every recipe carries a UNIQUE positive recipe number; the software
        assigns one automatically when the user did not (yet)."""
        if not d:
            return d
        code = d.get("model_code", "")
        if code in self._rcp_checked:
            return d
        used = self._used_recipe_nos(exclude_code=code)
        self._rcp_checked.add(code)
        n = d.get("recipe_no")
        if isinstance(n, int) and n > 0 and n not in used:
            return d
        nn = 1
        while nn in used:
            nn += 1
        d["recipe_no"] = nn
        self.save_definition(d)
        logger.info(f"Assigned recipe number {nn} to {code}")
        return d

    def _migrate_nav_order(self, d: Optional[Dict]) -> Optional[Dict]:
        """Navigation states in the standard single-column sequence
        OFF / UP / DOWN / LEFT / RIGHT (it used to be a cross layout in
        the order OFF, LEFT, RIGHT, UP, DOWN). Reorders the stored states
        so every screen - Testing, Setting, map, export - shows the same
        sequence; each state keeps its own limits and PLC addresses."""
        if not d:
            return d
        want = ["OFF", "UP", "DOWN", "LEFT", "RIGHT"]
        changed = False
        for mod in d.get("modules", []):
            states = mod.get("states", [])
            if len(states) != len(want):
                continue
            names = [str(s.get("name", "")).strip().upper() for s in states]
            if names == want or sorted(names) != sorted(want):
                continue
            by_name = {str(s.get("name", "")).strip().upper(): s
                       for s in states}
            mod["states"] = [by_name[n] for n in want]
            changed = True
        if changed:
            self.save_definition(d)
            logger.info("Navigation states reordered to " + " / ".join(want))
        return d

    def build_default(self, model_code: str, model_name: str,
                      variant: str = "A") -> Dict:
        """Return a fresh default definition (not saved)."""
        return build_default_definition(model_code, model_name, variant)

    def ensure_definition(self, model_code: str, model_name: str,
                          variant: str = "A", brake: bool = False) -> Dict:
        d = self.get_definition(model_code)
        if not d:
            if brake:
                d = build_brake_definition(model_code, model_name)
                self.save_definition(d)
                logger.info(f"Seeded BRAKE definition for {model_code}")
                return d
            d = build_default_definition(model_code, model_name, variant)
            self.save_definition(d)
            logger.info(f"Seeded definition for {model_code} (variant {variant})")
            return d
        if is_brake_definition(d):
            # brake recipes carry their own explicit register fields -
            # never rebuild / reorder them with the legacy migrations
            return self._migrate_recipe_no(self._heal_brake(d))
        if brake:
            logger.warning(
                f"{model_code}: config asks for a brake recipe but the stored "
                "one is legacy-shaped - structure left unchanged")
        # Navigation single-column sequence FIRST: the self-heal below
        # compares the stored state ORDER with the seed, so migrating
        # first prevents a rebuild (which would reset PLC addresses)
        d = self._migrate_nav_order(d)
        # self-heal: stored structure must match the configured variant
        # (module names AND each module's state list - e.g. Navigation
        # gained an OFF state, so matching names alone is not enough)
        expected_mods = MODULE_SETS.get(variant, MODULE_SETS["A"])
        expected = [m["name"] for m in expected_mods]
        stored = [m.get("name") for m in d.get("modules", [])]
        stored_by_name = {m.get("name"): m for m in d.get("modules", [])}
        states_ok = all(
            [s.get("name") for s in stored_by_name.get(em["name"], {})
             .get("states", [])] == list(em.get("states", []))
            for em in expected_mods)
        if stored != expected or not states_ok:
            d = rebuild_for_variant(d, variant)
            self.save_definition(d)
            logger.warning(
                f"Rebuilt {model_code} to variant {variant}: "
                f"{len(stored)} -> {len(expected)} modules"
                + ("" if states_ok else " (state list updated)"))
        return self._migrate_recipe_no(self._migrate_module_status(d))

    def get_or_create(self, model_code: str) -> Optional[Dict]:
        d = self.get_definition(model_code)
        if not d:
            d = self.db.get_model_definition(model_code)
            if d:
                self._defs[model_code] = d
            else:
                # 546-only project: a new code always gets a BRAKE recipe
                # (never a legacy one - there are no legacy models here)
                d = build_brake_definition(model_code, model_code)
                self.save_definition(d)
                logger.info(f"Auto-created definition for {model_code}")
        if is_brake_definition(d):
            # brake recipe: top up missing keys only - the legacy
            # coil/amp/volt layout and status_reg migrations would
            # collide with the machine's real registers
            d = self._heal_brake(d)
            return self._migrate_recipe_no(d)
        d = self._ensure_registers(d)
        d = self._migrate_nav_order(d)
        d = self._migrate_resistance(d)
        d = self._migrate_bypasses(d)
        d = self._migrate_module_status(d)
        d = self._migrate_recipe_no(d)
        return d

    def _heal_brake(self, d: Optional[Dict]) -> Optional[Dict]:
        """Top up a brake recipe with every key the current schema knows:
        OFF TO ON toggle, shared MIN/MAX limits, per-cavity offsets, module
        and state address fields, bypass entries.  Missing values only -
        user data and mapped addresses are never touched.  Returns the
        definition, saving it when something was added."""
        if not d or not is_brake_definition(d):
            return d
        changed = False
        if d.get("off_to_on_enabled") is None:
            d["off_to_on_enabled"] = True
            changed = True
        if not isinstance(d.get("switch_type"), str):
            d["switch_type"] = "contact"
            changed = True
        if d.get("res_test_current") not in RES_TEST_CURRENTS:
            d["res_test_current"] = RES_TEST_CURRENT_DEFAULT
            changed = True
        # shared MIN/MAX limits: limits[direction][param] = {min, max}
        lim = d.get("limits")
        if not isinstance(lim, dict):
            lim = {}
            d["limits"] = lim
            changed = True
        for dk in BRAKE_DIR_KEYS:
            per_dir = lim.setdefault(dk, {})
            for p in BRAKE_ALL_PARAMS:
                cell = per_dir.setdefault(p, {})
                for bound in ("min", "max"):
                    if not isinstance(cell.get(bound), (int, float)):
                        cell[bound] = 0.0
                        changed = True
        # per-cavity offsets: offsets[cav][direction][param] = value
        offs = d.get("offsets")
        if not isinstance(offs, dict):
            offs = {}
            d["offsets"] = offs
            changed = True
        for c in range(4):
            per_cav = offs.setdefault(str(c), {})
            for dk in BRAKE_DIR_KEYS:
                per_dir = per_cav.setdefault(dk, {})
                for p in BRAKE_ALL_PARAMS:
                    if not isinstance(per_dir.get(p), (int, float)):
                        per_dir[p] = 0.0
                        changed = True
        if not isinstance(d.get("addr_meta"), dict):
            d["addr_meta"] = {}
            changed = True
        for key in ("global", "counters", "printer", "bypasses"):
            if not isinstance(d.get(key), dict):
                d[key] = {}
                changed = True
        # SETTINGS general page keys; legacy illumination / PCB / camera /
        # timing keys are stripped - they belong to the old switch testers
        g = d["global"]
        for key in BRAKE_LEGACY_GLOBAL:
            if key in g:
                del g[key]
                changed = True
        for key, val in BRAKE_GLOBAL_DEFAULTS.items():
            if not isinstance(g.get(key), (int, float)):
                g[key] = val
                changed = True
        # bypasses: AIR PRESSURE (HMI D330.b10), PRINTER and SCANNER (HMI
        # bits, mapping required); cavity / PID bypasses live on each module
        byps = d["bypasses"]
        for name in list(byps):
            if name not in BRAKE_BYPASS_KEYS:
                del byps[name]
                changed = True
        for name in BRAKE_BYPASS_KEYS:
            if name not in byps:
                byps[name] = False
                changed = True
        # global registers + their Data Type rows on the PLC map
        pm = d.get("plc_map")
        if not isinstance(pm, dict):
            pm = d["plc_map"] = {}
            changed = True
        for key, addr in BRAKE_PLC_MAP_DEFAULTS.items():
            if key not in pm:
                pm[key] = addr
                changed = True
        am = d["addr_meta"]
        for key, meta in BRAKE_GLOBAL_META.items():
            if key not in am:
                am[key] = dict(meta)
                changed = True
        # module + state address fields
        for mi, mod in enumerate(d.get("modules", [])):
            for f, default in (("bypass", False), ("pid_bypass", False),
                               ("status_reg", None), ("ok_reg", None),
                               ("ng_reg", None), ("coupler_reg", None),
                               ("rst_reg", None), ("input_x", mi)):
                if f not in mod:
                    mod[f] = default
                    changed = True
            # legacy module-level params (old schema / Excel import) -
            # brake offsets live in definition["offsets"] per cavity and
            # the contact/resistance variant is selected by switch_type
            for f in ("voltage_offset", "current_offset", "test_cycle",
                      "resistance_off", "resistance_check"):
                if f in mod:
                    del mod[f]
                    changed = True
            for st in mod.get("states", []):
                # legacy layout values injected by the old _ensure_registers
                # path: amp/volt/res never exist on a brake recipe, and a
                # coil holding a legacy address resets to the placeholder
                for f in ("amp_reg", "volt_reg", "res_reg"):
                    if f in st:
                        del st[f]
                        changed = True
                if st.get("coil") is not None:
                    st["coil"] = None
                    changed = True
                # legacy per-state limits (old schema / Excel import) -
                # brake limits are SHARED in definition["limits"]
                for f in ("mvd_min", "mvd_max", "cur_min", "cur_max",
                          "res_min", "res_max"):
                    if f in st:
                        del st[f]
                        changed = True
                for f in BRAKE_STATE_ADDR_FIELDS:
                    if f not in st:
                        st[f] = None
                        changed = True
        if changed:
            self.save_definition(d)
            logger.info(f"Healed brake schema for {d.get('model_code')}")
        return d

    def _migrate_module_status(self, d: Optional[Dict]) -> Optional[Dict]:
        """Give every module a status_reg (register that colors its name
        block) and every contact a status_reg (its OK/NG lamp) when missing;
        assigned above the highest register in use."""
        if not d:
            return d
        mods = d.get("modules", [])
        if not mods:
            return d
        states = [st for m in mods for st in m.get("states", [])]
        if (all(m.get("status_reg") is not None for m in mods)
                and all(st.get("status_reg") is not None for st in states)):
            return d
        used = {FIRST_AMP_REG - 1}
        for mod in mods:
            if isinstance(mod.get("status_reg"), int):
                used.add(mod["status_reg"])
            for st in mod.get("states", []):
                for k in ("amp_reg", "volt_reg", "res_reg", "status_reg"):
                    if isinstance(st.get(k), int):
                        used.add(st[k])
        for v in (d.get("plc_map") or {}).values():
            if isinstance(v, int) and v >= FIRST_AMP_REG:
                used.add(v)
        nxt = max(used) + 1
        changed = False
        for mod in mods:
            if mod.get("status_reg") is None:
                mod["status_reg"] = nxt
                nxt += 1
                changed = True
        # per-contact OK/NG lamp registers (after the module headers)
        nxt = max(used | {m["status_reg"] for m in mods
                          if isinstance(m.get("status_reg"), int)}) + 1
        for mod in mods:
            for st in mod.get("states", []):
                if st.get("status_reg") is None:
                    st["status_reg"] = nxt
                    nxt += 1
                    changed = True
        if changed:
            self.save_definition(d)
            logger.warning(
                f"Added module/contact status registers for {d.get('model_code')}")
        return d

    def _ensure_registers(self, d: Optional[Dict]) -> Optional[Dict]:
        """Rebuild the sequential coil/amp/volt/res layout for definitions whose
        states lost their coil or measurement registers (e.g. an Excel import
        that did not carry register columns). States with a complete set are
        never touched when the whole definition is intact; missing res_reg only
        is left to _migrate_resistance."""
        if not d:
            return d
        states = [st for m in d.get("modules", []) for st in m.get("states", [])]
        if not states:
            return d
        if all(st.get("coil") is not None and st.get("amp_reg") is not None
               and st.get("volt_reg") is not None for st in states):
            return d
        coil, amp = FIRST_COIL, FIRST_AMP_REG
        for st in states:
            st["coil"] = coil
            coil += 1
            st["amp_reg"] = amp
            st["volt_reg"] = amp + 1
            st["res_reg"] = amp + 2
            amp += 3
        self.save_definition(d)
        logger.warning(f"Rebuilt state register layout for {d.get('model_code')}")
        return d

    def _migrate_resistance(self, d: Optional[Dict]) -> Optional[Dict]:
        """Add res_reg to any state that lacks it (definitions seeded before
        resistance existed). Assigns registers after the highest used one so
        nothing collides."""
        if not d:
            return d
        used = set()
        for mod in d.get("modules", []):
            for st in mod.get("states", []):
                for k in ("coil", "amp_reg", "volt_reg", "res_reg"):
                    if st.get(k) is not None:
                        used.add(st[k])
        pm = d.get("plc_map", {})
        used.update(v for v in pm.values() if isinstance(v, int))
        # start measuring registers above the amp/volt block
        nxt = (max((v for v in used if v >= FIRST_AMP_REG), default=FIRST_AMP_REG - 1)
               + 1)
        changed = False
        for mod in d.get("modules", []):
            for st in mod.get("states", []):
                if st.get("res_reg") is None:
                    # prefer volt_reg+1 when free, else the next free block
                    cand = (st.get("volt_reg") or 0) + 1
                    while cand in used:
                        cand = nxt
                        nxt += 1
                    st["res_reg"] = cand
                    used.add(cand)
                    changed = True
        if changed:
            self.save_definition(d)
            logger.info(f"Migrated resistance registers for {d.get('model_code')}")
        return d

    def _migrate_bypasses(self, d: Optional[Dict]) -> Optional[Dict]:
        """Add any bypass entries missing from a stored definition (e.g. the
        PCB Voltage bypass added later). Missing entries default to off."""
        if not d:
            return d
        byps = d.setdefault("bypasses", {})
        changed = False
        for name in DEFAULT_BYPASSES:
            if name not in byps:
                byps[name] = False
                changed = True
        if changed:
            self.save_definition(d)
            logger.info(f"Migrated bypass entries for {d.get('model_code')}")
        return d
