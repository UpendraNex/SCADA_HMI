"""
Settings screens (recipe style):
 mode="params"  -> General Settings: test limits per module, bypasses, counters,
                   camera/angle params, model info, printer
 mode="plcmap"  -> PLC Address Mapping screen
"""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import logging
import copy
import json
import os

from openpyxl import load_workbook

from screens.theme import *
from core.data_manager import IO_X_BASE   # X point n lives on coil M(6000+n)
from models.recipe_manager import (flatten_definition, apply_rows,
                                   export_recipes_excel, import_recipes_excel)
from models.model_manager import (is_brake_definition, build_brake_definition,
                                  BRAKE_STATE_ADDR_FIELDS, BRAKE_MOD_ADDR_FIELDS,
                                  BRAKE_DIR_KEYS, BRAKE_DIRECTIONS,
                                  BRAKE_CONTACT_ROWS, BRAKE_RES_ROWS,
                                  RES_TEST_CURRENTS, RES_TEST_CURRENT_CODES,
                                  RES_TEST_CURRENT_DEFAULT)

logger = logging.getLogger(__name__)

# Address Data Type / Access options for the PLC map - as in the PLC recipe
# editor photo: Bit / Signed+Unsigned BIN16 / Signed+Unsigned BIN32 / Real /
# String, plus SCALED INT (integer shown with a decimal point)
TYPE_OPTS = ["MEMORY BIT", "SIGNED BIN16", "UNSIGNED BIN16",
             "SIGNED BIN32", "UNSIGNED BIN32", "FLOAT",
             "SCALED INT", "STRING"]
ACCESS_OPTS = ["READ ONLY", "EDITABLE"]
# old type names (Excel era) -> new device types
LEGACY_TYPES = {"INT": "SIGNED BIN16", "DINT": "SIGNED BIN32",
                "FLOAT": "FLOAT", "DINT-FLOAT": "SCALED INT",
                "BIT": "MEMORY BIT"}
# types that carry a Decimal Point option (0-4 decimal places)
DECIMAL_TYPES = ("FLOAT", "SCALED INT")
# registers occupied per type (STRING: 2 characters per data register)
TYPE_POINTS = {"MEMORY BIT": 1, "SIGNED BIN16": 1, "UNSIGNED BIN16": 1,
               "SIGNED BIN32": 2, "UNSIGNED BIN32": 2, "FLOAT": 2,
               "SCALED INT": 1}


def norm_type(t):
    """Old saved type names map onto the new device types."""
    t = (t or "").strip().upper()
    if t in TYPE_OPTS:
        return t
    return LEGACY_TYPES.get(t, "SIGNED BIN16")


def type_points(t, chars=None):
    """Registers the tag occupies (STRING: 2 chars per data register)."""
    if t == "STRING":
        try:
            n = int(chars or 0)
        except (TypeError, ValueError):
            n = 0
        return max(1, -(-n // 2)) if n > 0 else 1
    return TYPE_POINTS.get(t, 1)


GLOBAL_TYPES = {
    "result": ("SIGNED BIN16", "EDITABLE"), "ok": ("SIGNED BIN16", "EDITABLE"),
    "ng": ("SIGNED BIN16", "EDITABLE"), "prod": ("SIGNED BIN16", "EDITABLE"),
    "target": ("SIGNED BIN16", "EDITABLE"), "batch": ("SIGNED BIN16", "EDITABLE"),
    "coupler": ("SIGNED BIN16", "EDITABLE"), "cycle": ("SIGNED BIN16", "READ ONLY"),
    "process": ("SIGNED BIN16", "READ ONLY"),
    "max_travel": ("SCALED INT", "READ ONLY"),
    "max_travel_set": ("SCALED INT", "EDITABLE"),
    "rst_batch_set": ("MEMORY BIT", "EDITABLE"),
    "res_test_current": ("SIGNED BIN16", "EDITABLE"),
}
FIELD_TYPES = {
    "status_reg": ("SIGNED BIN16", "READ ONLY"),
    "coil": ("MEMORY BIT", "EDITABLE"),
    "amp_reg": ("FLOAT", "READ ONLY"),
    "volt_reg": ("FLOAT", "READ ONLY"),
    "res_reg": ("FLOAT", "READ ONLY"),
    "res_check_reg": ("MEMORY BIT", "EDITABLE"),
    # ---- brake switch tester (4 cavities x 2 directions) ----
    "testvolt_reg": ("SCALED INT", "READ ONLY"),
    "cur_reg": ("SCALED INT", "READ ONLY"),
    "mvd_reg": ("SCALED INT", "READ ONLY"),
    "contpt_reg": ("SCALED INT", "READ ONLY"),
    "opforce_reg": ("SCALED INT", "READ ONLY"),
    "res_zero_reg": ("SCALED INT", "READ ONLY"),
    "res_contact_reg": ("SCALED INT", "READ ONLY"),
    "ok_reg": ("SIGNED BIN16", "EDITABLE"),
    "ng_reg": ("SIGNED BIN16", "EDITABLE"),
    "coupler_reg": ("SIGNED BIN16", "EDITABLE"),
    "rst_reg": ("MEMORY BIT", "EDITABLE"),
    "input_x": ("UNSIGNED BIN16", "READ ONLY"),
}
GLOBAL_REGS = [
    ("result", "Result Reg", "1=OK / 2=NG, triggers report save"),
    ("ok", "OK Count Reg"), ("ng", "NG Count Reg"),
    ("prod", "Production Count Reg"),
    ("target", "Target / Batch Set Reg", "D402 (Auto: Target Production)"),
    ("batch", "Batch Actual Reg"), ("coupler", "Coupler Actual Reg"),
    ("cycle", "Cycle Time Reg"),
    ("process", "PROCESS ON Lamp Reg",
     "1 = machine auto cycle running (brake Auto screen)"),
    ("max_travel", "Max Travel Actual Reg", "D60 actual travel (mm)"),
    ("max_travel_set", "Max Travel Set Reg", "D570 set value (mm)"),
    ("rst_batch_set", "Batch Reset Coil (Settings)", "M205 pulse"),
    ("res_test_current", "Resistance Test Current Sel",
     "contact switch: code 1-5 = 0.5/2/2.5/3.5/4.5 A"),
]

# ---------------------------------------------------------------------------
# IMPORT TAG_MASTER - the editable TAG_MASTER.xlsx is the address master:
# "YOUR PLC ADDRESS" column (40001+D register, 8193+M coil, 10001+X octal
# point) replaces the addresses of the PLC Address Mapping screen.
# ---------------------------------------------------------------------------
TAG_MASTER_PATH = r"C:\Users\upend\Documents\Default Project\TAG_MASTER.xlsx"
# PLC map row -> Tag Name of TAG_MASTER (global rows)
GLOBAL_TAGS = {
    "result": "RESULT", "ok": "OK_COUNT", "ng": "NG_COUNT",
    "prod": "PROD_COUNT", "target": "TARGET", "batch": "BATCH_COUNT",
    "coupler": "COUPLER_COUNT", "cycle": "AUTO_CYCLE_TIME",
    "process": "PROCESS_ON", "max_travel": "AUTO_MAX_TRAVEL",
    "max_travel_set": "MAX_TRAVEL_SET", "rst_batch_set": "RST_BATCH_SET",
    "res_test_current": "RES_TEST_CURRENT",
}
# module rows -> tag ({n} = cavity number 1-4)
MODULE_TAGS = {
    "status_reg": "CAV{n}_HEADER_REG", "ok_reg": "CAV{n}_OK_COUNT",
    "ng_reg": "CAV{n}_NG_COUNT", "coupler_reg": "CAV{n}_COUNT",
    "rst_reg": "CAV{n}_COUNT_RESET", "input_x": "CAV{n}_INPUT",
}
# state rows -> tag ({n} = cavity, {d} = ON2OFF / OFF2ON direction token)
STATE_TAGS = {
    "testvolt_reg": "CAV{n}_TESTVOLT_{d}",
    "cur_reg": "CAV{n}_{d}_CURRENT", "mvd_reg": "CAV{n}_{d}_MVD",
    "contpt_reg": "CAV{n}_{d}_CONTPT", "opforce_reg": "CAV{n}_{d}_OPFORCE",
    "res_zero_reg": "CAV{n}_RES_ZERO_{d}",
    "res_contact_reg": "CAV{n}_RES_CONTACT_{d}",
}
DIR_TOKENS = ("ON2OFF", "OFF2ON")        # state 0 / state 1
# TAG_MASTER Data Type column -> device type of a user defined row
DTYPE_TO_OPT = {
    "BOOL": "MEMORY BIT", "INT": "SIGNED BIN16", "UINT": "UNSIGNED BIN16",
    "DINT": "SIGNED BIN32", "UDINT": "UNSIGNED BIN32",
    "REAL/FLOAT32": "FLOAT", "DOUBLE/FLOAT64": "FLOAT",
    "SCALED INT/UINT": "SCALED INT", "STRING/ASCII": "STRING",
}
# TAG_MASTER DIV column -> Decimal Point option (DIV 10 = one decimal place)
DEC_FROM_DIV = {1: "0", 10: "1", 100: "2", 1000: "3", 10000: "4"}

# ---------------------------------------------------------------------------
# SETTINGS pages of the brake tester: display labels + HMI register tables
# (TAG_LIST defaults; addresses stay overridable on the PLC map screen)
# ---------------------------------------------------------------------------
# display label of every measurement parameter (same rows as the Auto screen)
BRAKE_PARAM_LABELS = {pk: lab for pk, lab, _rf
                      in list(BRAKE_CONTACT_ROWS) + list(BRAKE_RES_ROWS)}
# rows shown per switch type, in Auto-screen order
BRAKE_LIMIT_ROWS = {"contact": [pk for pk, _l, _r in BRAKE_CONTACT_ROWS],
                    "resistance": [pk for pk, _l, _r in BRAKE_RES_ROWS]}
# SHARED min/max registers per direction: param -> (MIN, MAX).  Params
# missing here (Testing Volt / resistance) have no limit registers - they
# are PC-side limits only.
BRAKE_LIMIT_REGS = {
    "on_to_off": {"current": (215, 222), "mvd": (216, 223),
                  "cont_point": (217, 224), "op_force": (218, 225)},
    "off_to_on": {"current": (201, 207), "mvd": (202, 208),
                  "cont_point": (203, 209), "op_force": (204, 210)},
}
# per-cavity offset registers: cavity -> direction -> param -> register
BRAKE_OFFSET_REGS = {
    0: {"on_to_off": {"current": 362, "mvd": 363, "cont_point": 364,
                      "op_force": 365},
        "off_to_on": {"current": 356, "mvd": 357, "cont_point": 358,
                      "op_force": 359}},
    1: {"on_to_off": {"current": 374, "mvd": 375, "cont_point": 376,
                      "op_force": 377},
        "off_to_on": {"current": 368, "mvd": 369, "cont_point": 370,
                      "op_force": 371}},
    2: {"on_to_off": {"current": 386, "mvd": 387, "cont_point": 388,
                      "op_force": 389},
        "off_to_on": {"current": 380, "mvd": 381, "cont_point": 382,
                      "op_force": 383}},
    3: {"on_to_off": {"current": 398, "mvd": 399, "cont_point": 400,
                      "op_force": 401},
        "off_to_on": {"current": 392, "mvd": 393, "cont_point": 394,
                      "op_force": 395}},
}
# GENERAL page rows: global key -> (register or None, DIV, unit, label)
BRAKE_GENERAL_REGS = {
    "home_pos": (333, 10, "mm", "Home Pos"),
    "home_speed": (334, 1, "rpm", "Home Speed"),
    "max_pos": (336, 10, "mm", "Max Pos"),
    "test_speed": (337, 1, "rpm", "Test Speed"),
    "force_chk_pos": (339, 10, "mm", "Force Chk Pos"),
    "batch_time": (340, 10, "s", "Batch Time"),
    "max_travel_set": (570, 10, "mm", "Max Travel Set"),
    "batch_set": (402, 1, "pcs", "Batch Count Set"),
    "test_voltage": (None, 1, "V", "Test Voltage"),
}
# SETTINGS page tab bar: key -> button text
BRAKE_TABS = (("limits", "TEST LIMITS"),
              ("offsets", "OFFSET & BYPASS"),
              ("general", "GENERAL"),
              ("recipe", "RECIPE & COUNTERS"))

# brake recipe: label of every state address row on the PLC map screen
BRAKE_STATE_LABELS = {
    "testvolt_reg": "Testing Volt Reg",
    "cur_reg": "Testing Current Reg",
    "mvd_reg": "MVD Reg",
    "contpt_reg": "Cont. Break Point Reg",
    "opforce_reg": "Operating Force Reg",
    "res_zero_reg": "Resistance @0 Reg",
    "res_contact_reg": "Resistance @ CP Reg",
}


class SettingsScreen:
    def __init__(self, parent, auth, data_manager, db, model_codes, on_close,
                 mode="params", start_model=None):
        self.parent = parent
        self.auth = auth
        self.dm = data_manager
        self.db = db
        self.model_codes = model_codes
        self.on_close = on_close
        self.mode = mode
        self.frame = tk.Frame(parent, bg=BG)
        self.current_model = None
        self.definition = None
        self._field_vars = {}
        self._model_list_sel = None
        self._build_ui()
        if self.mode == "plcmap":
            # PLC mapping is COMMON for all screens and all models
            self._load_global_map()
            self._render_plcmap()
        else:
            self._load_model(start_model or (model_codes[0] if model_codes else None))

    # ------------------------------------------------ common UI
    def _build_ui(self):
        head = tk.Frame(self.frame, bg=TITLE_BG, height=52)
        head.pack(fill="x")
        head.pack_propagate(False)
        title = ("PLC Address Mapping" if self.mode == "plcmap"
                 else "SETTING")
        # logo placeholder (left)
        logo = tk.Label(head, text="UNO MINDA", bg="#F2F5FA", fg="#C0392B",
                        font=("Segoe UI", 12, "bold"), padx=10, pady=4,
                        relief="flat")
        logo.pack(side="left", padx=10, pady=6)
        tk.Label(head, text=" DRIVING THE NEW", bg="#F2F5FA", fg="#7F8C9A",
                 font=("Segoe UI", 6, "bold")).pack(side="left")
        # centered title
        tk.Label(head, text=title, bg=TITLE_BG, fg=FG,
                 font=("Segoe UI", 20, "bold")).pack(expand=True)
        tk.Button(head, text="HOME", bg=ACCENT, fg=BG,
                  font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2",
                  command=self.on_close).pack(side="right", padx=12, ipady=3,
                                              ipadx=14)

        body = tk.Frame(self.frame, bg=BG)
        body.pack(fill="both", expand=True, padx=6, pady=6)

        # right side: Recipe panel (name, data record list, entry table, actions)
        right = tk.Frame(body, bg=PANEL, bd=2, relief="groove", width=340, padx=8, pady=8)
        self.right_panel = right
        right.pack(side="right", fill="y", padx=(6, 0))
        right.pack_propagate(False)

        tk.Label(right, text="Recipe Name", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        self.model_name_var = tk.StringVar()
        tk.Entry(right, textvariable=self.model_name_var, bg=FIELD_BG, fg=YELLOW,
                 font=("Segoe UI", 11, "bold"), state="readonly",
                 relief="flat", bd=0).pack(fill="x", pady=(2, 6))

        tk.Label(right, text="Data Record Name", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        self.model_list = tk.Listbox(right, bg=FIELD_BG, fg=FG, font=("Segoe UI", 10),
                                      height=10, selectbackground=TITLE_BG,
                                      selectforeground=FG, relief="flat", bd=0,
                                      exportselection=False)
        self.model_list.pack(fill="x", pady=(2, 2))
        for m in self.model_codes:
            self.model_list.insert("end", m)
        self.model_list.bind("<<ListboxSelect>>", self._on_model_select)
        self.model_list.bind("<Double-Button-1>", self._on_model_double)

        tk.Label(right, text="Click a record to load its recipe",
                 bg=PANEL, fg=GRAY, font=("Segoe UI", 8)).pack(fill="x", pady=(2, 0))

        # action buttons: New / Delete / Export / Import
        ab = tk.Frame(right, bg=PANEL)
        ab.pack(fill="x", pady=(8, 0))
        tk.Button(ab, text="New Recipe", bg=GREEN, fg=BG, font=("Segoe UI", 9, "bold"),
                  relief="flat", cursor="hand2", command=self._new_recipe).pack(
            side="left", fill="x", expand=True, padx=(0, 3), ipady=4)
        tk.Button(ab, text="Delete", bg=RED, fg=FG, font=("Segoe UI", 9, "bold"),
                  relief="flat", cursor="hand2", command=self._delete_recipe).pack(
            side="left", fill="x", expand=True, padx=3, ipady=4)
        ab2 = tk.Frame(right, bg=PANEL)
        ab2.pack(fill="x", pady=(4, 0))
        tk.Button(ab2, text="Export Excel", bg=CARD, fg=FG, font=("Segoe UI", 9),
                  relief="flat", cursor="hand2", command=self._export_excel).pack(
            side="left", fill="x", expand=True, padx=(0, 3), ipady=4)
        tk.Button(ab2, text="Import Excel", bg=CARD, fg=FG, font=("Segoe UI", 9),
                  relief="flat", cursor="hand2", command=self._import_excel).pack(
            side="left", fill="x", expand=True, padx=3, ipady=4)
        if self.mode == "plcmap":
            # the PLC mapping is COMMON for all screens and all models -
            # no recipe panel (New/Delete/Export/Import) on this screen
            right.pack_forget()

        # left: scrollable content. The content frame is forced to the
        # canvas width so wide module grids never clip columns off-screen
        # (vertical scrolling only).
        canvas = tk.Canvas(body, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
        self.content = tk.Frame(canvas, bg=BG)
        self.content.bind("<Configure>", lambda e: canvas.configure(
            scrollregion=canvas.bbox("all")))
        win = canvas.create_window((0, 0), window=self.content, anchor="nw")
        canvas.bind("<Configure>", lambda e: (
            canvas.itemconfigure(win, width=e.width),
            canvas.configure(scrollregion=canvas.bbox("all"))))
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        canvas.bind_all("<MouseWheel>",
                        lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

        # bottom buttons
        btns = tk.Frame(self.frame, bg=BG)
        btns.pack(fill="x", padx=8, pady=(0, 8))
        btn_defs = [("Reset", self._reset, CARD),
                    ("Save", self._save, GREEN)]
        if self.mode != "plcmap":
            btn_defs.append(("Delete Row", self._delete_model, RED))
        for label, cmd, color in btn_defs:
            tk.Button(btns, text=label, width=12, bg=color, fg=FG,
                      font=("Segoe UI", 10, "bold"), relief="raised", bd=2,
                      cursor="hand2", command=cmd).pack(side="left", padx=4, ipady=3)
        tk.Label(btns, text="", bg=BG).pack(side="right")

        if self.mode == "plcmap":
            self._build_plcmap_content()
        else:
            self._build_params_content()

    # ------------------------------------------------ params mode
    def _build_params_content(self):
        """SETTINGS screen of the brake tester: recipe number + switch type
        row on top, then four tab pages (limits / offsets / general / recipe)."""
        c = self.content
        self._module_frames = []

        # recipe number - UNIQUE per recipe, entered by the user or assigned
        # automatically by the software (blank on save = auto)
        rn = tk.Frame(c, bg=PANEL)
        rn.pack(fill="x", padx=4, pady=(4, 2))
        tk.Label(rn, text="RECIPE NUMBER", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(8, 6))
        self._recipe_no_var = tk.StringVar()
        tk.Entry(rn, textvariable=self._recipe_no_var, bg=FIELD_BG, fg=YELLOW,
                 font=("Consolas", 13, "bold"), width=8, relief="flat",
                 bd=0).pack(side="left", ipady=2)
        tk.Label(rn, text="unique - entered by you, or auto by the software "
                          "(blank = auto)",
                 bg=PANEL, fg=GRAY, font=FONT_SMALL).pack(side="left", padx=8)

        # switch type: resistance-based testing (Resist 0 / Resist CP) or
        # contact-based (Testing Volt / Cur / MVD / Cont. Point / Force)
        st = tk.Frame(c, bg=PANEL)
        st.pack(fill="x", padx=4, pady=(0, 2))
        tk.Label(st, text="SWITCH TYPE", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(8, 6))
        self._stype_var = tk.StringVar(value="contact")
        for val, text in (("contact", "Contact  (Testing Volt / Cur / MVD / "
                                      "Cont. Point / Force)"),
                          ("resistance", "Resistance  (Resist 0 / Resist CP)")):
            tk.Radiobutton(st, text=text, variable=self._stype_var, value=val,
                           command=self._on_switch_type, bg=PANEL, fg=FG,
                           selectcolor=FIELD_BG, activebackground=PANEL,
                           activeforeground=FG, font=("Segoe UI", 9)).pack(
                side="left", padx=(6, 14))
        tk.Label(st, text="OFF TO ON:", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(10, 4))
        self._o2o_var = tk.BooleanVar(value=True)
        self._o2o_btn = tk.Button(st, text="ON", bg=GREEN, fg=BG,
                                  font=("Segoe UI", 9, "bold"), relief="flat",
                                  cursor="hand2", width=6,
                                  command=self._toggle_o2o)
        self._o2o_btn.pack(side="left", padx=4, ipady=2)
        tk.Label(st, text="shows the OFF TO ON column on Auto / Limits / "
                          "Offsets (Save applies it)",
                 bg=PANEL, fg=GRAY, font=FONT_SMALL).pack(side="left", padx=8)

        # tab bar: TEST LIMITS / OFFSET & BYPASS / GENERAL / RECIPE & COUNTERS
        bar = tk.Frame(c, bg=BG)
        bar.pack(fill="x", padx=4, pady=(6, 0))
        self.tab_bar = bar
        self._tab_btns = {}
        for key, text in BRAKE_TABS:
            btn = tk.Button(bar, text=text, relief="flat", bd=0,
                            cursor="hand2", font=("Segoe UI", 9, "bold"),
                            command=lambda k=key: self._select_tab(k))
            btn.pack(side="left", padx=(0, 4), ipadx=10, ipady=3)
            self._tab_btns[key] = btn

        # tab content host (rebuilt on every tab switch / model load)
        host = tk.Frame(c, bg=BG)
        host.pack(fill="both", expand=True, padx=4, pady=4)
        self.tab_host = host
        self._settings_tab = "limits"

    def _select_tab(self, key):
        """Switch tab page; visible edits are flushed into the in-memory
        definition first so nothing typed is lost between pages."""
        if key == self._settings_tab:
            return
        self._flush_fields()
        self._settings_tab = key
        self._render_modules()

    def _on_switch_type(self):
        """Contact / Resistance radio: the limits + offsets rows follow the
        selected type (both variants stay stored in the recipe)."""
        if self._settings_tab in ("limits", "offsets"):
            self._flush_fields()
            self._render_modules()

    def _toggle_o2o(self):
        """OFF TO ON column toggle (applied on Save, previewed live)."""
        self._o2o_var.set(not self._o2o_var.get())
        on = bool(self._o2o_var.get())
        self._o2o_btn.config(text="ON" if on else "OFF",
                             bg=GREEN if on else RED, fg=BG)
        if self._settings_tab in ("limits", "offsets"):
            self._flush_fields()
            self._render_modules()

    def _render_modules(self):
        """Render the active SETTINGS tab (brake recipe: 4 tab pages)."""
        for w in self.tab_host.winfo_children():
            w.destroy()
        self._field_vars.clear()
        self._bypass_btns = {}
        if not self.definition:
            return
        # paint the tab bar (active tab highlighted)
        for key, btn in self._tab_btns.items():
            if key == self._settings_tab:
                btn.config(bg=ACCENT, fg=BG, activebackground=ACCENT)
            else:
                btn.config(bg=CARD, fg=FG, activebackground=ACCENT)
        builder = {"limits": self._tab_limits,
                   "offsets": self._tab_offsets,
                   "general": self._tab_general,
                   "recipe": self._tab_recipe}[self._settings_tab]
        builder()

    # ---------------- shared helpers for the tab pages ----------------
    def _variant(self):
        """(switch type, show OFF TO ON column) as currently selected in
        the top row - the tab rows follow these, not the stored recipe."""
        stype = (self._stype_var.get() if getattr(self, "_stype_var", None)
                 else self.definition.get("switch_type", "contact"))
        two = (bool(self._o2o_var.get()) if getattr(self, "_o2o_var", None)
               else bool(self.definition.get("off_to_on_enabled", True)))
        if stype not in BRAKE_LIMIT_ROWS:
            stype = "contact"
        return stype, two

    def _flush_fields(self):
        """Best-effort: apply the visible field vars to the in-memory
        definition (no save) so tab switches never lose an edit."""
        if self.definition:
            self._apply_field_vars(self.definition, strict=False)

    def _pulse_coil(self, addr, name):
        """Momentary ON -> OFF of a counter-reset coil (M205 / M210-M213)."""
        if not isinstance(addr, int):
            messagebox.showinfo(
                "Not mapped",
                f"{name} reset coil has no address yet - map it on the "
                "PLC Address Mapping screen")
            return
        if not self.dm.connected():
            messagebox.showwarning("PLC", "PLC not connected - reset not sent")
            return
        if self.dm.force_bit(addr, True):
            self.frame.after(300, lambda a=addr: self._coil_off(a))
        else:
            messagebox.showerror("PLC",
                                 f"Could not pulse the {name} reset coil")

    def _coil_off(self, addr):
        try:
            if self.frame.winfo_exists() and self.dm.connected():
                self.dm.force_bit(addr, False)
        except tk.TclError:
            pass

    def _apply_field_vars(self, d, strict=True):
        """Write the visible field vars into definition d.
        keys: module.N.(state.S.field | bypass | pid_bypass | ...),
        global.X, printer.X, info.X, bypass.NAME,
        limits.DIR.PARAM.{min|max} and offsets.N.DIR.PARAM.
        Returns True when every field parsed."""
        ok = True
        for fkey, var in self._field_vars.items():
            parts = fkey.split(".")
            try:
                if parts[0] == "module":
                    mi = int(parts[1])
                    if parts[2] == "state":
                        si = int(parts[3])
                        field = parts[4]
                        d["modules"][mi]["states"][si][field] = float(var.get())
                    elif parts[2] in ("bypass", "pid_bypass",
                                      "resistance_check"):
                        d["modules"][mi][parts[2]] = bool(var.get())
                    elif parts[2] == "test_cycle":
                        d["modules"][mi]["test_cycle"] = int(float(var.get()))
                    elif parts[2] in ("current_offset", "voltage_offset",
                                      "resistance_off"):
                        d["modules"][mi][parts[2]] = float(var.get())
                elif parts[0] == "global":
                    # camera positions are integers; brake motion positions
                    # (home/max/force-chk) are FLOATS - keep them exact
                    if parts[1].startswith("cam") and parts[1].endswith("_pos"):
                        d["global"][parts[1]] = int(float(var.get()))
                    else:
                        d["global"][parts[1]] = float(var.get())
                elif parts[0] == "printer":
                    d["printer"][parts[1]] = var.get()
                elif parts[0] == "info":
                    d[parts[1]] = var.get()
                elif parts[0] == "bypass":
                    key = fkey[len("bypass."):]
                    d.setdefault("bypasses", {})[key] = bool(var.get())
                elif parts[0] == "limits" and len(parts) == 4:
                    # limits.{direction}.{param}.{min|max}
                    d.setdefault("limits", {}).setdefault(parts[1], {}) \
                        .setdefault(parts[2], {})[parts[3]] = float(var.get())
                elif parts[0] == "offsets" and len(parts) == 4:
                    # offsets.{cavity}.{direction}.{param}
                    d.setdefault("offsets", {}).setdefault(parts[1], {}) \
                        .setdefault(parts[2], {})[parts[3]] = float(var.get())
                elif parts[0] == "res_test_current":
                    d["res_test_current"] = float(var.get())
            except Exception as e:
                logger.error(f"Field {fkey}: {e}")
                ok = False
                if strict:
                    messagebox.showwarning(
                        "Invalid", f"{fkey}: '{var.get()}' is not a number")
        return ok

    # ---------------- tab 1: TEST LIMITS ----------------
    def _tab_limits(self):
        d = self.definition
        stype, two = self._variant()
        params = BRAKE_LIMIT_ROWS[stype]
        lim = d.get("limits") or {}
        dirs = [0] + ([1] if two else [])

        tk.Label(self.tab_host,
                 text="SHARED limits - the same MIN / MAX applies to ALL "
                      "FOUR cavities.   Verdict:  MIN <= value + cavity "
                      "offset <= MAX   (no verdict while MIN and MAX are 0)",
                 bg=BG, fg=GRAY, font=("Segoe UI", 8), anchor="w").pack(
            fill="x", padx=2)
        panel = tk.LabelFrame(self.tab_host,
                              text=" TEST LIMITS (all cavities) ",
                              bg=PANEL, fg=FG, font=("Segoe UI", 10, "bold"),
                              bd=1, padx=8, pady=6)
        panel.pack(fill="x", pady=4)

        # header: Parameter | per direction: MIN / MAX / Register
        hdr = tk.Frame(panel, bg=HEADER)
        hdr.pack(fill="x")
        tk.Label(hdr, text="Parameter", bg=HEADER, fg=FG, width=26,
                 anchor="w", font=("Segoe UI", 9, "bold")).pack(
            side="left", padx=(2, 4))
        for si in dirs:
            for text in (f"{BRAKE_DIRECTIONS[si]} MIN",
                         f"{BRAKE_DIRECTIONS[si]} MAX", "Register"):
                tk.Label(hdr, text=text, bg=HEADER, fg=YELLOW,
                         anchor="center",
                         font=("Segoe UI", 8, "bold")).pack(
                    side="left", padx=1)

        for p in params:
            row = tk.Frame(panel, bg=PANEL)
            row.pack(fill="x", pady=1)
            tk.Label(row, text=BRAKE_PARAM_LABELS.get(p, p), bg=PANEL, fg=FG,
                     width=26, anchor="w", font=("Segoe UI", 9)).pack(
                side="left", padx=(2, 4))
            for si in dirs:
                dk = BRAKE_DIR_KEYS[si]
                cell = (lim.get(dk) or {}).get(p) or {}
                for bound in ("min", "max"):
                    try:
                        val = float(cell.get(bound, 0) or 0)
                    except (TypeError, ValueError):
                        val = 0.0
                    var = tk.StringVar(value=f"{val:g}")
                    tk.Entry(row, textvariable=var, width=9,
                             font=("Consolas", 9), bg=FIELD_BG, fg=YELLOW,
                             justify="center", relief="flat", bd=0).pack(
                        side="left", padx=1, ipady=1)
                    self._field_vars[f"limits.{dk}.{p}.{bound}"] = var
                regs = BRAKE_LIMIT_REGS.get(dk, {}).get(p)
                tk.Label(row, text=(f"D{regs[0]} / D{regs[1]}" if regs
                                    else "PC only"),
                         bg=PANEL, fg=GRAY, width=9, anchor="center",
                         font=("Consolas", 7)).pack(side="left", padx=1)

        tk.Label(panel,
                 text="Register = the HMI MIN/MAX pair (written to the PLC "
                      "on Save).   PC only = no PLC register exists - the "
                      "limit is evaluated by this PC alone.",
                 bg=PANEL, fg=GRAY, font=("Segoe UI", 7), anchor="w").pack(
            fill="x", pady=(4, 0))

        # contact switch: current the resistance is tested at - written as a
        # code (1 = 0.5 A ... 5 = 4.5 A) to the mapped register
        if stype == "contact":
            sel = tk.Frame(panel, bg=PANEL)
            sel.pack(fill="x", pady=(6, 0))
            tk.Label(sel, text="Resistance Test Current", bg=PANEL, fg=FG,
                     width=26, anchor="w",
                     font=("Segoe UI", 9)).pack(side="left", padx=(2, 4))
            try:
                cur = float(d.get("res_test_current",
                                  RES_TEST_CURRENT_DEFAULT) or 0)
            except (TypeError, ValueError):
                cur = RES_TEST_CURRENT_DEFAULT
            var = tk.StringVar(value=f"{cur:g}")
            self._field_vars["res_test_current"] = var
            for v in RES_TEST_CURRENTS:
                tk.Radiobutton(sel, text=f"{v:g}A", variable=var,
                               value=f"{v:g}", bg=PANEL, fg=FG,
                               selectcolor=FIELD_BG, activebackground=PANEL,
                               activeforeground=FG,
                               font=("Segoe UI", 9)).pack(side="left",
                                                         padx=(0, 6))
            addr = (d.get("plc_map") or {}).get("res_test_current")
            tk.Label(sel,
                     text=(f"code 1-5 -> D{addr}"
                           if isinstance(addr, int)
                           else "code 1-5 (MAPPING REQUIRED)"),
                     bg=PANEL, fg=GRAY, font=("Consolas", 7)).pack(side="left")

    # ---------------- tab 2: OFFSET & BYPASS ----------------
    def _tab_offsets(self):
        d = self.definition
        stype, two = self._variant()
        params = BRAKE_LIMIT_ROWS[stype]
        offs = d.get("offsets") or {}
        dirs = [0] + ([1] if two else [])

        tk.Label(self.tab_host,
                 text="Per-cavity offset is ADDED to the measured value "
                      "before the verdict (value + offset).   Bypass "
                      "toggles = the HMI D330 bits.",
                 bg=BG, fg=GRAY, font=("Segoe UI", 8), anchor="w").pack(
            fill="x", padx=2)

        grid = tk.Frame(self.tab_host, bg=BG)
        grid.pack(fill="both", expand=True)
        modules = d.get("modules", [])
        for mi, mod in enumerate(modules[:4]):
            r, cc = divmod(mi, 2)
            grid.grid_columnconfigure(cc, weight=1, uniform="cav")
            gf = tk.LabelFrame(
                grid,
                text=f" {mod.get('name', f'CAVITY {mi + 1}')} OFFSET ",
                bg=PANEL, fg=FG, font=("Segoe UI", 10, "bold"),
                bd=1, padx=6, pady=4)
            gf.grid(row=r, column=cc, sticky="nsew", padx=4, pady=3)

            # cavity bypass (D330.b6-b9) + PID bypass (D330.b1-b4)
            bwrap = tk.Frame(gf, bg=PANEL)
            bwrap.pack(fill="x", pady=(0, 2))
            self._make_bypass_toggle(bwrap, f"module.{mi}.bypass",
                                     f"CAVITY {mi + 1} BYPASS (D330.b{6 + mi})",
                                     bool(mod.get("bypass")))
            self._make_bypass_toggle(bwrap, f"module.{mi}.pid_bypass",
                                     f"PID BYPASS (D330.b{1 + mi})",
                                     bool(mod.get("pid_bypass")))

            tbl = tk.Frame(gf, bg=BG_CARD2)
            tbl.pack(fill="both", expand=True)
            tbl.grid_columnconfigure(0, weight=3, uniform="cell")
            tbl.grid_columnconfigure(1, weight=2, uniform="cell")
            if two:
                tbl.grid_columnconfigure(2, weight=2, uniform="cell")
            heads = ["Process", "On to Off"] + (["Off to On"] if two else [])
            for ci, htext in enumerate(heads):
                tk.Label(tbl, text=htext, bg=HEADER, fg=FG,
                         font=("Segoe UI", 9, "bold")).grid(
                    row=0, column=ci, sticky="ew", padx=1, pady=1)
            for ri, p in enumerate(params, start=1):
                tk.Label(tbl, text=BRAKE_PARAM_LABELS.get(p, p), bg=PANEL,
                         fg=FG, font=("Segoe UI", 8), anchor="w").grid(
                    row=ri, column=0, sticky="ew", padx=3, pady=1)
                for si in dirs:
                    dk = BRAKE_DIR_KEYS[si]
                    try:
                        val = float(((offs.get(str(mi)) or {}).get(dk)
                                     or {}).get(p, 0) or 0)
                    except (TypeError, ValueError):
                        val = 0.0
                    cellf = tk.Frame(tbl, bg=PANEL)
                    cellf.grid(row=ri, column=si + 1, sticky="ew",
                               padx=1, pady=1)
                    var = tk.StringVar(value=f"{val:g}")
                    tk.Entry(cellf, textvariable=var, width=7,
                             font=("Consolas", 9), bg=FIELD_BG, fg=YELLOW,
                             justify="center", relief="flat", bd=0).pack(
                        side="left", padx=(4, 2))
                    self._field_vars[f"offsets.{mi}.{dk}.{p}"] = var
                    reg = (BRAKE_OFFSET_REGS.get(mi, {}).get(dk) or {}).get(p)
                    tk.Label(cellf, text=(f"D{reg}" if reg else "PC only"),
                             bg=PANEL, fg=GRAY, font=("Consolas", 7)).pack(
                        side="left")

        # machine-level bypass switches (HMI bits - mapping required)
        ap = tk.Frame(self.tab_host, bg=PANEL, bd=1, relief="groove")
        ap.pack(fill="x", pady=(4, 0))
        tk.Label(ap, text="MACHINE", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold")).pack(side="left",
                                                    padx=(8, 6))
        for key, label in (("air_pressure", "AIR PRESSURE BYPASS (D330.b10)"),
                           ("printer", "PRINTER BYPASS"),
                           ("scanner", "SCANNER BYPASS")):
            self._make_bypass_toggle(
                ap, f"bypass.{key}", label,
                bool((d.get("bypasses") or {}).get(key)))
        tk.Label(ap, text="HMI bits stay HMI-side until their PLC address "
                          "is mapped - stored with the recipe",
                 bg=PANEL, fg=GRAY, font=FONT_SMALL).pack(side="left", padx=8)

    # ---------------- tab 3: GENERAL ----------------
    def _tab_general(self):
        d = self.definition
        g = d.get("global") or {}
        pm = d.get("plc_map") or {}
        mods = d.get("modules", [])

        cols = tk.Frame(self.tab_host, bg=BG)
        cols.pack(fill="both", expand=True)
        left = tk.Frame(cols, bg=BG)
        left.pack(side="left", fill="both", expand=True, padx=(0, 4))
        right = tk.Frame(cols, bg=BG)
        right.pack(side="left", fill="both", expand=True)

        # motion / test positions (HMI D333+)
        mf = tk.LabelFrame(left, text=" MOTION / TEST ", bg=PANEL, fg=FG,
                           font=("Segoe UI", 9, "bold"), bd=1,
                           padx=8, pady=6)
        mf.pack(fill="x")
        for key in ("home_pos", "home_speed", "max_pos", "test_speed",
                    "force_chk_pos", "max_travel_set", "test_voltage"):
            self._gen_row(mf, key, g)

        # batch (HMI D340 / D402)
        bf = tk.LabelFrame(left, text=" BATCH ", bg=PANEL, fg=FG,
                           font=("Segoe UI", 9, "bold"), bd=1,
                           padx=8, pady=6)
        bf.pack(fill="x", pady=(6, 0))
        for key in ("batch_time", "batch_set"):
            self._gen_row(bf, key, g)

        # counter resets: pulse the HMI coils
        rf = tk.LabelFrame(right, text=" COUNTER RESETS (pulse) ", bg=PANEL,
                           fg=FG, font=("Segoe UI", 9, "bold"), bd=1,
                           padx=8, pady=6)
        rf.pack(fill="x")
        row = tk.Frame(rf, bg=PANEL)
        row.pack(fill="x", pady=1)
        breg = pm.get("rst_batch_set", 205)
        tk.Button(row, text="BATCH RESET", bg=BTN_OFF, fg=FG,
                  relief="flat", font=("Segoe UI", 8, "bold"),
                  cursor="hand2",
                  command=lambda: self._pulse_coil(breg, "batch")).pack(
            side="left", ipadx=8, ipady=2)
        tk.Label(row, text=f"M{breg}" if isinstance(breg, int)
                 else "not mapped", bg=PANEL, fg=GRAY,
                 font=("Consolas", 8)).pack(side="left", padx=6)
        for mi, mod in enumerate(mods[:4]):
            row = tk.Frame(rf, bg=PANEL)
            row.pack(fill="x", pady=1)
            addr = mod.get("rst_reg")
            tk.Button(row, text=f"RST CAVITY-{mi + 1} COUNT", bg=BTN_OFF,
                      fg=FG, relief="flat", font=("Segoe UI", 8, "bold"),
                      cursor="hand2",
                      command=lambda a=addr, n=mi + 1: self._pulse_coil(
                          a, f"cavity {n}")).pack(side="left", ipadx=8,
                                                  ipady=2)
            tk.Label(row, text=(f"M{addr}" if isinstance(addr, int)
                                else "not mapped"), bg=PANEL, fg=GRAY,
                     font=("Consolas", 8)).pack(side="left", padx=6)

    def _gen_row(self, parent, key, g):
        """One GENERAL page row: label + entry + register hint."""
        reg, div, unit, label = BRAKE_GENERAL_REGS[key]
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=1)
        tk.Label(row, text=f"{label} ({unit})", bg=PANEL, fg=FG, width=18,
                 anchor="w", font=("Segoe UI", 9)).pack(side="left")
        try:
            val = float(g.get(key, 0) or 0)
        except (TypeError, ValueError):
            val = 0.0
        var = tk.StringVar(value=f"{val:g}")
        tk.Entry(row, textvariable=var, width=8, font=("Consolas", 9),
                 bg=FIELD_BG, fg=YELLOW, justify="center", relief="flat",
                 bd=0).pack(side="left", padx=2, ipady=1)
        self._field_vars[f"global.{key}"] = var
        tk.Label(row, text=(f"D{reg} (÷{div})" if reg else "PC only"),
                 bg=PANEL, fg=GRAY, font=("Consolas", 8)).pack(
            side="left", padx=4)

    # ---------------- tab 4: RECIPE & COUNTERS ----------------
    def _tab_recipe(self):
        d = self.definition
        pr = d.get("printer") or {}

        # PC-side counters: presets / set / reset
        self._build_counters_panel(self.tab_host)

        two = tk.Frame(self.tab_host, bg=BG)
        two.pack(fill="x", pady=(6, 0))

        # printer detail
        pf = tk.LabelFrame(two, text=" Printer Detail ", bg=PANEL, fg=FG,
                           font=("Segoe UI", 9, "bold"), bd=1,
                           padx=8, pady=6)
        pf.pack(side="left", fill="both", expand=True, padx=(0, 4))
        for key, label in (("qr_part", "QR Cust. Part No"),
                           ("out_part", "Out Cust Part No"),
                           ("index_rev", "Index Rev. No"),
                           ("supplier", "Supplier Code"),
                           ("bal_part", "Bal Part No")):
            row = tk.Frame(pf, bg=PANEL)
            row.pack(fill="x", pady=1)
            tk.Label(row, text=label, bg=PANEL, fg=FG, width=16,
                     anchor="w", font=("Segoe UI", 9)).pack(side="left")
            var = tk.StringVar(value=str(pr.get(key, "")))
            tk.Entry(row, textvariable=var, font=("Consolas", 9),
                     bg=FIELD_BG, fg=FG, relief="flat", bd=0).pack(
                side="left", fill="x", expand=True, ipady=1)
            self._field_vars[f"printer.{key}"] = var

        # model info
        mf = tk.LabelFrame(two, text=" Model Info ", bg=PANEL, fg=FG,
                           font=("Segoe UI", 9, "bold"), bd=1,
                           padx=8, pady=6)
        mf.pack(side="left", fill="both", expand=True)
        for key, label in (("model_name", "Model Desc"),
                           ("model_no", "Model No"),
                           ("barcode_type", "Barcode Type"),
                           ("description", "Description")):
            row = tk.Frame(mf, bg=PANEL)
            row.pack(fill="x", pady=1)
            tk.Label(row, text=label, bg=PANEL, fg=FG, width=14,
                     anchor="w", font=("Segoe UI", 9)).pack(side="left")
            var = tk.StringVar(value=str(d.get(key, "")))
            tk.Entry(row, textvariable=var, font=("Consolas", 9),
                     bg=FIELD_BG, fg=FG, relief="flat", bd=0).pack(
                side="left", fill="x", expand=True, ipady=1)
            self._field_vars[f"info.{key}"] = var

    def _make_bypass_toggle(self, parent, key, label, value):
        """Bypass as a select/tick button that turns green when ON. Several
        buttons can share one key (e.g. the Illumination bypass appears on
        its panel and in the bypass list); they share one variable and
        repaint together. No fixed width - the button sizes to its text."""
        var = self._field_vars.get(key)
        if var is None:
            var = tk.BooleanVar(value=bool(value))
            self._field_vars[key] = var
        btn = tk.Button(parent, text=label, font=("Segoe UI", 8, "bold"),
                        relief="flat", bd=0, cursor="hand2",
                        command=lambda: self._toggle_bypass(key))
        btn.pack(side="left", padx=(0, 4), ipady=2)
        self._bypass_btns.setdefault(key, []).append((btn, var))
        self._paint_bypass(btn, var.get())
        return btn

    def _paint_bypass(self, btn, on):
        if on:
            btn.config(bg=GREEN, fg=BG, activebackground=GREEN, activeforeground=BG)
        else:
            btn.config(bg="#31445C", fg=FG, activebackground=ACCENT,
                       activeforeground=BG)

    def _toggle_bypass(self, key):
        entries = self._bypass_btns.get(key) or []
        if not entries:
            return
        var = entries[0][1]
        var.set(not var.get())
        for btn, _ in entries:
            self._paint_bypass(btn, var.get())

    def _refresh_recipe_table(self):
        """Fill the Entry Name / Value table from the current definition."""
        if not hasattr(self, "recipe_table"):
            return
        for iid in self.recipe_table.get_children():
            self.recipe_table.delete(iid)
        if not self.definition:
            return
        for key, label, value in flatten_definition(self.definition):
            self.recipe_table.insert("", "end", values=(label, value))

    # ------------------------------------------------ counters panel (params)
    # counter rows of the Counters page: cid, label, preset?, set?, reset?
    # (coupler_n = CAVn_COUNT register, ok_n / ng_n = cavity OK/NG registers)
    COUNTER_SPECS = [
        ("prod", "Production Counter", False, True, True),
        ("batch", "Batch Counter", True, True, True),
        ("coupler_1", "Coupler Counter - 1", True, True, True),
        ("coupler_2", "Coupler Counter - 2", True, True, True),
        ("coupler_3", "Coupler Counter - 3", True, True, True),
        ("coupler_4", "Coupler Counter - 4", True, True, True),
        ("ok_1", "OK Counter Cavity - 1", False, True, True),
        ("ng_1", "NG Counter Cavity - 1", False, True, True),
        ("ok_2", "OK Counter Cavity - 2", False, True, True),
        ("ng_2", "NG Counter Cavity - 2", False, True, True),
        ("ok_3", "OK Counter Cavity - 3", False, True, True),
        ("ng_3", "NG Counter Cavity - 3", False, True, True),
        ("ok_4", "OK Counter Cavity - 4", False, True, True),
        ("ng_4", "NG Counter Cavity - 4", False, True, True),
    ]

    def _build_counters_panel(self, parent=None):
        """Counters page of the VB reference: the counter list on the left,
        Target Counter / Line Speed on the right (Model Name + Existing
        Models = the recipe panel of this screen)."""
        c = parent if parent is not None else self.content
        box = tk.LabelFrame(c, text=" Counters ", bg=PANEL, fg=FG,
                            font=("Segoe UI", 11, "bold"), bd=1, padx=16,
                            pady=12)
        box.pack(fill="x", padx=8, pady=8)
        left = tk.Frame(box, bg=PANEL)
        left.pack(side="left", fill="both", expand=True)
        right = tk.Frame(box, bg=PANEL)
        right.pack(side="left", fill="y", padx=(20, 0))

        self._counter_widgets = {}
        for cid, label, has_preset, has_set, has_reset in self.COUNTER_SPECS:
            self._counter_row(left, cid, label, has_preset, has_set, has_reset)

        # Target Counter (reset only)
        trow = tk.Frame(right, bg=PANEL)
        trow.pack(fill="x", pady=4)
        tk.Label(trow, text="Target Counter", bg=PANEL, fg=FG,
                 font=("Segoe UI", 10, "bold"), width=14,
                 anchor="w").pack(side="left")
        tv = tk.StringVar(value="0")
        tk.Entry(trow, textvariable=tv, width=9, font=("Consolas", 10),
                 bg=FIELD_BG, fg=FG, justify="center", relief="flat",
                 bd=0).pack(side="left", padx=4)
        self._counter_widgets["target_value"] = tv
        tk.Button(trow, text="RESET", width=7, bg=CARD, fg=FG,
                  font=("Segoe UI", 9, "bold"), relief="raised", bd=1,
                  command=lambda: self._reset_counter("target")).pack(
            side="left", padx=2)

        # Line Speed + Qty per hour SET
        lrow = tk.Frame(right, bg=PANEL)
        lrow.pack(fill="x", pady=4)
        tk.Label(lrow, text="Line Speed", bg=PANEL, fg=FG,
                 font=("Segoe UI", 10, "bold"), width=14,
                 anchor="w").pack(side="left")
        lv = tk.StringVar(value="0")
        tk.Entry(lrow, textvariable=lv, width=9, font=("Consolas", 10),
                 bg=FIELD_BG, fg=FG, justify="center", relief="flat",
                 bd=0).pack(side="left", padx=4)
        self._counter_widgets["line_speed_value"] = lv
        tk.Button(lrow, text="SET", width=6, bg=CARD, fg=FG,
                  font=("Segoe UI", 9, "bold"), relief="raised", bd=1,
                  command=lambda: self._set_counter("line_speed")).pack(
            side="left", padx=2)
        tk.Label(lrow, text="Qty per hour", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9)).pack(side="left", padx=4)

        self._refresh_counters()

    def _counter_row(self, parent, cid, label, has_preset, has_set,
                     has_reset):
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=3)
        tk.Label(row, text=label, bg=PANEL, fg=FG,
                 font=("Segoe UI", 10, "bold"), width=24,
                 anchor="w").pack(side="left")
        if has_preset:
            pv = tk.StringVar()
            tk.Entry(row, textvariable=pv, width=9, font=("Consolas", 10),
                     bg=FIELD_BG, fg=FG, justify="center", relief="flat",
                     bd=0).pack(side="left", padx=4)
            tk.Button(row, text="SAVE", width=6, bg=CARD, fg=FG,
                      font=("Segoe UI", 9, "bold"), relief="raised", bd=1,
                      command=lambda k=cid: self._save_preset(k)).pack(
                side="left", padx=2)
            self._counter_widgets[f"{cid}_preset"] = pv
        cv = tk.StringVar(value="0")
        tk.Entry(row, textvariable=cv, width=9, font=("Consolas", 10),
                 bg=FIELD_BG, fg=FG, justify="center", relief="flat",
                 bd=0).pack(side="left", padx=(12, 4))
        self._counter_widgets[f"{cid}_value"] = cv
        if has_set:
            tk.Button(row, text="SET", width=6, bg=CARD, fg=FG,
                      font=("Segoe UI", 9, "bold"), relief="raised", bd=1,
                      command=lambda k=cid: self._set_counter(k)).pack(
                side="left", padx=2)
        if has_reset:
            tk.Button(row, text="RESET", width=7, bg=CARD, fg=FG,
                      font=("Segoe UI", 9, "bold"), relief="raised", bd=1,
                      command=lambda k=cid: self._reset_counter(k)).pack(
                side="left", padx=2)

    def _refresh_counters(self):
        if not self.current_model or not getattr(self, "_counter_widgets", None):
            return
        vals = self.db.get_counter_values(self.current_model)
        defs = self.definition.get("counters", {}) if self.definition else {}
        cids = [spec[0] for spec in self.COUNTER_SPECS] + ["target",
                                                          "line_speed"]
        for cid in cids:
            if f"{cid}_value" in self._counter_widgets:
                v = vals.get(cid, {}).get("value", 0)
                self._counter_widgets[f"{cid}_value"].set(str(int(v)))
            if f"{cid}_preset" in self._counter_widgets:
                p = vals.get(cid, {}).get("preset",
                                          defs.get(f"{cid}_preset",
                                                   defs.get(cid, 0)) or 0)
                self._counter_widgets[f"{cid}_preset"].set(str(int(p)))

    def _save_preset(self, cid):
        try:
            val = float(self._counter_widgets[f"{cid}_preset"].get())
        except Exception:
            messagebox.showwarning("Invalid", "Enter a number")
            return
        self.db.set_counter(self.current_model, cid, preset=val)
        messagebox.showinfo("Saved", f"{cid} preset = {val}")

    def _counter_plc_addr(self, cid):
        """PLC register of a counter: a plc_map key, or the per-cavity
        coupler / OK / NG register of the module (coupler_1, ok_2, ...)."""
        pm = (self.definition or {}).get("plc_map") or {}
        if cid in pm:
            return pm.get(cid)
        if "_" in cid:
            kind, n = cid.rsplit("_", 1)
            if n.isdigit():
                mi = int(n) - 1
                mods = (self.definition or {}).get("modules") or []
                field = {"coupler": "coupler_reg", "ok": "ok_reg",
                         "ng": "ng_reg"}.get(kind)
                if field and 0 <= mi < len(mods):
                    return mods[mi].get(field)
        return None

    def _set_counter(self, cid):
        try:
            val = float(self._counter_widgets[f"{cid}_value"].get())
        except Exception:
            messagebox.showwarning("Invalid", "Enter a number")
            return
        self.db.set_counter(self.current_model, cid, value=val)
        addr = self._counter_plc_addr(cid)
        if self.dm.connected() and isinstance(addr, int):
            self.dm.write_reg(addr, int(val))
        self._refresh_counters()

    def _reset_counter(self, cid):
        self.db.set_counter(self.current_model, cid, value=0)
        addr = self._counter_plc_addr(cid)
        if self.dm.connected() and isinstance(addr, int):
            self.dm.write_reg(addr, 0)
        self._refresh_counters()

    # ------------------------------------------------ plcmap mode
    def _build_plcmap_content(self):
        c = self.content
        for child in c.winfo_children():     # rebuild from scratch
            child.destroy()
        # dark combobox style for Data Type / Access dropdowns
        st = ttk.Style(c)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure("Map.TCombobox", fieldbackground=FIELD_BG,
                     background=CARD, foreground=FG, arrowcolor=FG)
        st.map("Map.TCombobox",
               fieldbackground=[("readonly", FIELD_BG)],
               foreground=[("readonly", FG)])
        self._plc_widgets = {}      # fkey -> address StringVar
        self._meta_widgets = {}     # fkey -> (Data Type Var, Access Var)
        self._custom_rows = []      # user-defined rows (add / edit / remove)
        meta = (self.definition or {}).get("addr_meta", {})

        # toolbar: machine family switch + add user-defined addresses
        tb = tk.Frame(c, bg=BG)
        tb.pack(fill="x", padx=4, pady=(4, 2))
        tk.Label(tb, text="SW-0546G BRAKE TESTER", bg=BG, fg=FG,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 12))
        tk.Button(tb, text="+  ADD ADDRESS", bg=ACCENT, fg=BG,
                  font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2",
                  command=self._add_custom_row).pack(side="left")
        tk.Button(tb, text="IMPORT TAG MASTER", bg=GREEN, fg=BG,
                  font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2",
                  command=self._import_tag_master).pack(
            side="left", padx=(6, 0))
        tk.Label(tb,
                 text="Edit any address, its Data Type and Access, then press "
                      "Save (bottom).  + ADD ADDRESS appends your own memory "
                      "bits / registers — ✕ removes them.  IMPORT TAG MASTER "
                      "replaces every address with the YOUR PLC ADDRESS "
                      "column of TAG_MASTER.xlsx.",
                 bg=BG, fg=GRAY, font=("Segoe UI", 8)).pack(
            side="left", padx=10)

        # column captions (like the PLC recipe editor photo)
        cap = tk.Frame(c, bg=BG)
        cap.pack(fill="x", padx=4)
        for text, w in [("No.", 3), ("Name", 27), ("Address", 8),
                        ("Data Type", 13), ("Pts", 4), ("Dec./Chars", 8),
                        ("Access", 12)]:
            tk.Label(cap, text=text, bg=BG, fg=ACCENT,
                     font=("Segoe UI", 8, "bold"), width=w,
                     anchor="w").pack(side="left", padx=(6, 4))

        # ---- global registers ----
        self._group_band(c, "GLOBAL REGISTERS — counters / process / "
                            "max travel / batch reset")
        gf = tk.Frame(c, bg=PANEL)
        gf.pack(fill="x", padx=4, pady=2)
        pm = (self.definition or {}).get("plc_map", {})
        for gi, item in enumerate(GLOBAL_REGS):
            key, label = item[0], item[1]
            hint = item[2] if len(item) > 2 else ""
            self._map_row(gf, f"plcmap.{key}", label, pm.get(key, ""),
                          hint=hint, defaults=GLOBAL_TYPES.get(key),
                          meta=meta, no=gi + 1)

        # ---- per module / per state registers ----
        brake = True   # 546-only project: the map is always the brake map
        self._group_band(c, "PER-CAVITY REGISTERS — OK/NG + coupler "
                            "counts, Sw Contact input, measured rows")

        def _val(v):
            return "" if v is None else v

        for mi, mod in enumerate((self.definition or {}).get("modules", [])):
            mf = tk.Frame(c, bg=PANEL)
            mf.pack(fill="x", padx=4, pady=2)
            tk.Label(mf, text=mod.get("name", f"Module {mi + 1}").upper(),
                     bg=HEADER, fg=FG, font=("Segoe UI", 9, "bold"),
                     anchor="w").pack(fill="x", pady=(1, 2))
            no = 1   # per-module row counter (column No.)
            # module NAME block register (colors the header on Testing)
            self._map_row(mf, f"module.{mi}.status_reg",
                          "Header Reg (name block)", _val(mod.get("status_reg")),
                          hint="0 gray / 1 yellow / 2 green / 3 red",
                          defaults=FIELD_TYPES["status_reg"], meta=meta,
                          no=no)
            if brake:
                # per-cavity counters + Sw Contact input (X)
                for field, fname, hint in (
                        ("ok_reg", "Cavity OK Count Reg",
                         "per-cavity OK counter"),
                        ("ng_reg", "Cavity NG Count Reg",
                         "per-cavity NG counter"),
                        ("coupler_reg", "Cavity Coupler Count Reg",
                         "CAVn_COUNT register (right panel)"),
                        ("rst_reg", "Cavity Count Reset",
                         "RST CAVITY-N COUNT memory bit"),
                        ("input_x", "Sw Contact Input (X)",
                         "X input shown as the Sw Contact lamp")):
                    no += 1
                    self._map_row(mf, f"module.{mi}.{field}", fname,
                                  _val(mod.get(field)), hint=hint,
                                  defaults=FIELD_TYPES.get(field), meta=meta,
                                  no=no)
            for si, st in enumerate(mod.get("states", [])):
                sname = st.get("name", f"S{si}")
                if brake:
                    # measured rows of the Process table (both directions)
                    for field in ("testvolt_reg", "cur_reg", "mvd_reg",
                                  "contpt_reg", "opforce_reg",
                                  "res_zero_reg", "res_contact_reg"):
                        no += 1
                        self._map_row(mf, f"module.{mi}.state.{si}.{field}",
                                      f"{sname} — {BRAKE_STATE_LABELS[field]}",
                                      _val(st.get(field)),
                                      defaults=FIELD_TYPES.get(field),
                                      meta=meta, no=no)
                    continue

        # ---- user-defined addresses (add / edit / remove) ----
        self._group_band(c, "USER DEFINED ADDRESSES — added by you "
                            "(any memory bit / data register)")
        self._custom_group = tk.Frame(c, bg=PANEL)
        self._custom_group.pack(fill="x", padx=4, pady=2)
        for cr in (self.definition or {}).get("custom_map", []):
            self._add_custom_row(cr.get("name", ""), str(cr.get("addr", "")),
                                 norm_type(cr.get("type", "SIGNED BIN16")),
                                 cr.get("access", "READ ONLY"),
                                 cr.get("dec", ""), cr.get("chars", ""))

        tk.Label(c,
                 text="Data Type: MEMORY BIT = coil; SIGNED / UNSIGNED BIN16 "
                      "= 16-bit integer (1 register); SIGNED / UNSIGNED "
                      "BIN32 = 32-bit integer (2 registers); FLOAT = 32-bit "
                      "real (2 registers, Dec. = decimal points); SCALED INT "
                      "= integer scaled by the decimal point; STRING = "
                      "2 characters per data register (Chars = total "
                      "characters, e.g. 10 chars = 5 registers).  "
                      "Pts = registers the tag occupies.  "
                      "Access: EDITABLE = the app may write this address, "
                      "READ ONLY = status / measurements.  "
                      "Header Reg = module NAME block (raw 0/1/2/3 → "
                      "gray/yellow/green/red).  Coil = contact memory bit "
                      "(small box 0 faint gray / 1 blue; yellow strip only "
                      "behind it, measured rows stay dark gray).  "
                      "Result Reg = whole-test OK/NG lamp (0 gray, 1 green "
                      "OK, 2 red NG).  CHECK REG = check contact bit "
                      "(big check box 0 dark gray / 1 yellow).  "
                      "Resistance Check = Navigation module resistance-test "
                      "flag (same button on Setting screen; memory bit, "
                      "1 = check enabled / 0 = skipped).  "
                      "Addresses are shown on the Testing screen "
                      "only for the developer role.",
                 bg=BG, fg=GRAY, font=("Segoe UI", 8), anchor="w",
                 wraplength=760, justify="left").pack(
            fill="x", padx=4, pady=(6, 2))

    def _group_band(self, c, text):
        tk.Label(c, text=f"  {text} ", bg=HEADER, fg=ACCENT,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(
            fill="x", padx=4, pady=(6, 1))

    def _map_row(self, parent, fkey, name, value, hint="", defaults=None,
                 meta=None, no=0, legacy_fix=None):
        """One address row (as in the PLC recipe editor photo):
        No | Name | Address | Data Type | Pts | Dec./Chars | Access [| hint]
        Dec. shows for FLOAT / SCALED INT, Chars for STRING (2 chars per
        data register); Pts = registers occupied (auto)."""
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=1)
        tk.Label(row, text=str(no) if no else "", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 8), width=3, anchor="e").pack(
            side="left", padx=(2, 2))
        tk.Label(row, text=name, bg=PANEL, fg=FG, font=("Segoe UI", 9),
                 anchor="w", width=27).pack(side="left", padx=(6, 4))
        var = tk.StringVar(value=str(value))
        tk.Entry(row, textvariable=var, width=6, font=("Consolas", 9),
                 bg=FIELD_BG, fg=YELLOW, justify="center",
                 relief="flat", bd=0).pack(side="left", padx=(0, 8))
        self._plc_widgets[fkey] = var
        saved = (meta or {}).get(fkey) or {}
        d_t, d_a = defaults or ("SIGNED BIN16", "READ ONLY")
        raw_t = str(saved.get("type", "")).strip().upper()
        if legacy_fix and raw_t in legacy_fix:
            raw_t = legacy_fix[raw_t]   # e.g. old "INT" on a coil
        tv = tk.StringVar(value=norm_type(raw_t or d_t))
        ttk.Combobox(row, textvariable=tv, values=TYPE_OPTS, width=12,
                     state="readonly", font=("Segoe UI", 8),
                     style="Map.TCombobox").pack(side="left", padx=(0, 4))
        # Pts = registers occupied (auto-computed)
        ptxt = tk.StringVar()
        tk.Label(row, textvariable=ptxt, bg=PANEL, fg=ACCENT,
                 font=("Consolas", 8, "bold"), width=3, anchor="e").pack(
            side="left", padx=(0, 6))
        # Decimal Point (FLOAT / SCALED INT) or Chars (STRING)
        xl = tk.Label(row, text="", bg=PANEL, fg=GRAY,
                      font=("Segoe UI", 8))
        xl.pack(side="left")
        xv = tk.StringVar(value=str(saved.get("dec",
                                              saved.get("chars", ""))))
        xe = tk.Entry(row, textvariable=xv, width=4, font=("Consolas", 9),
                      bg=FIELD_BG, fg=YELLOW, justify="center",
                      relief="flat", bd=0)
        xe.pack(side="left", padx=(2, 6))
        av = tk.StringVar(value=saved.get("access", d_a))
        ttk.Combobox(row, textvariable=av, values=ACCESS_OPTS, width=11,
                     state="readonly", font=("Segoe UI", 8),
                     style="Map.TCombobox").pack(side="left", padx=(0, 6))
        # (Data Type Var, Access Var, Dec/Chars Var, extra Label, Pts Var)
        self._meta_widgets[fkey] = (tv, av, xv, xl, ptxt)

        def refresh(*_):
            t = norm_type(tv.get())
            if t in DECIMAL_TYPES:
                xl.config(text="Dec.")
                xe.config(state="normal")
                if not xv.get().strip():
                    xv.set("2")
            elif t == "STRING":
                xl.config(text="Chars")
                xe.config(state="normal")
                if not xv.get().strip():
                    xv.set("10")
            else:
                xl.config(text="")
                xe.config(state="disabled")
                if xv.get().strip():
                    xv.set("")
            ptxt.set(str(type_points(t, xv.get())))

        tv.trace_add("write", refresh)
        xv.trace_add("write", refresh)
        refresh()
        if hint:
            tk.Label(row, text=hint, bg=PANEL, fg=GRAY,
                     font=("Segoe UI", 7), anchor="w").pack(
                side="left", padx=4)

    def _add_custom_row(self, name="", addr="", typ="SIGNED BIN16",
                        acc="READ ONLY", dec="", chars=""):
        """User-defined address row (add / edit / remove)."""
        row = tk.Frame(self._custom_group, bg=PANEL)
        row.pack(fill="x", pady=1)
        nolbl = tk.Label(row, text="", bg=PANEL, fg=GRAY,
                         font=("Segoe UI", 8), width=3, anchor="e")
        nolbl.pack(side="left", padx=(2, 2))
        nv = tk.StringVar(value=name)
        tk.Entry(row, textvariable=nv, font=("Segoe UI", 9), bg=FIELD_BG,
                 fg=FG, relief="flat", bd=0, width=27).pack(
            side="left", padx=(6, 4), ipady=1)
        av = tk.StringVar(value=str(addr))
        tk.Entry(row, textvariable=av, width=6, font=("Consolas", 9),
                 bg=FIELD_BG, fg=YELLOW, justify="center",
                 relief="flat", bd=0).pack(side="left", padx=(0, 8))
        tv = tk.StringVar(value=norm_type(typ))
        ttk.Combobox(row, textvariable=tv, values=TYPE_OPTS, width=12,
                     state="readonly", font=("Segoe UI", 8),
                     style="Map.TCombobox").pack(side="left", padx=(0, 4))
        ptxt = tk.StringVar()
        tk.Label(row, textvariable=ptxt, bg=PANEL, fg=ACCENT,
                 font=("Consolas", 8, "bold"), width=3, anchor="e").pack(
            side="left", padx=(0, 6))
        xl = tk.Label(row, text="", bg=PANEL, fg=GRAY,
                      font=("Segoe UI", 8))
        xl.pack(side="left")
        xv = tk.StringVar(value=str(dec if dec not in (None, "")
                                    else (chars if chars not in (None, "")
                                          else "")))
        xe = tk.Entry(row, textvariable=xv, width=4, font=("Consolas", 9),
                      bg=FIELD_BG, fg=YELLOW, justify="center",
                      relief="flat", bd=0)
        xe.pack(side="left", padx=(2, 6))
        accv = tk.StringVar(value=acc)
        ttk.Combobox(row, textvariable=accv, values=ACCESS_OPTS, width=11,
                     state="readonly", font=("Segoe UI", 8),
                     style="Map.TCombobox").pack(side="left", padx=(0, 6))
        tk.Button(row, text="✕ REMOVE", bg=RED, fg=FG,
                  font=("Segoe UI", 8, "bold"), relief="flat", cursor="hand2",
                  command=lambda r=row: self._remove_custom_row(r)).pack(
            side="left", padx=(0, 6))

        def refresh(*_):
            t = norm_type(tv.get())
            if t in DECIMAL_TYPES:
                xl.config(text="Dec.")
                xe.config(state="normal")
                if not xv.get().strip():
                    xv.set("2")
            elif t == "STRING":
                xl.config(text="Chars")
                xe.config(state="normal")
                if not xv.get().strip():
                    xv.set("10")
            else:
                xl.config(text="")
                xe.config(state="disabled")
                if xv.get().strip():
                    xv.set("")
            ptxt.set(str(type_points(t, xv.get())))

        tv.trace_add("write", refresh)
        xv.trace_add("write", refresh)
        refresh()
        self._custom_rows.append({"frame": row, "no": nolbl, "name": nv,
                                  "addr": av, "typ": tv, "acc": accv,
                                  "extra": xv, "pts": ptxt})
        self._renumber_custom()

    def _renumber_custom(self):
        for i, r in enumerate(self._custom_rows):
            r["no"].config(text=str(i + 1))

    def _extra_meta(self, fkey, t, xv):
        """Decimal Point option (FLOAT / SCALED INT) or Number of Chars
        option (STRING - 2 chars per data register). Returns the dict to
        store, or None when the input is invalid."""
        if t in DECIMAL_TYPES:
            try:
                dec = int((xv.get() or "0").strip() or "0")
            except ValueError:
                messagebox.showwarning(
                    "Invalid",
                    f"{fkey}: decimal point '{xv.get()}' "
                    "is not a whole number")
                return None
            if not 0 <= dec <= 4:
                messagebox.showwarning("Invalid",
                                       f"{fkey}: decimal point must be 0-4")
                return None
            return {"dec": dec}
        if t == "STRING":
            try:
                chars = int((xv.get() or "0").strip() or "0")
            except ValueError:
                messagebox.showwarning(
                    "Invalid",
                    f"{fkey}: number of chars '{xv.get()}' "
                    "is not a whole number")
                return None
            if chars < 1 or chars > 200:
                messagebox.showwarning(
                    "Invalid",
                    f"{fkey}: number of chars must be 1-200 "
                    "(2 chars per data register)")
                return None
            return {"chars": chars}
        return {}

    def _remove_custom_row(self, frame):
        self._custom_rows = [r for r in self._custom_rows
                             if r["frame"] is not frame]
        frame.destroy()
        self._renumber_custom()

    # --------------------------------------------------- TAG_MASTER import
    def _import_tag_master(self):
        """IMPORT TAG MASTER button: pick the workbook, then rebuild the
        whole PLC map from its YOUR PLC ADDRESS column."""
        path = filedialog.askopenfilename(
            title="Import TAG_MASTER.xlsx",
            initialdir=os.path.dirname(TAG_MASTER_PATH) or ".",
            initialfile=os.path.basename(TAG_MASTER_PATH),
            filetypes=[("Excel workbook", "*.xlsx"), ("All files", "*.*")])
        if path:
            self._apply_tag_master(path)

    def _apply_tag_master(self, path, notify=True):
        """Replace every PLC map address with TAG_MASTER.xlsx.

        Map rows (globals / per-cavity / per direction) are filled from the
        matching Tag Name, rows the file does not cover are cleared; every
        other addressed tag becomes a user defined row.  Data Type and
        Access of the map rows keep the app's own interpretation - only the
        user defined rows take the file's Data Type / RW / DIV.
        Returns the stats dict, or None when the file cannot be read."""
        try:
            tags, stats = self._read_tag_master(path)
        except Exception as exc:  # noqa: BLE001 - reported to the user
            logger.exception("TAG_MASTER import failed: %s", path)
            if notify:
                messagebox.showerror("Import failed", f"{path}\n\n{exc}")
            return None

        used = set()
        filled = cleared = 0
        for fkey in list(self._plc_widgets):
            parts = fkey.split(".")
            tag = None
            if parts[0] == "plcmap" and len(parts) == 2:
                tag = GLOBAL_TAGS.get(parts[1])
            elif parts[0] == "module" and len(parts) >= 3:
                try:
                    cav = int(parts[1]) + 1
                except ValueError:
                    cav = 0
                if len(parts) == 3:
                    tpl = MODULE_TAGS.get(parts[2])
                    tag = tpl.format(n=cav) if tpl else None
                elif len(parts) == 5 and parts[2] == "state":
                    tpl = STATE_TAGS.get(parts[4])
                    try:
                        si = int(parts[3])
                    except ValueError:
                        si = -1
                    if tpl and 0 <= si < len(DIR_TOKENS):
                        tag = tpl.format(n=cav, d=DIR_TOKENS[si])
            entry = tags.get(tag) if tag else None
            if entry is None:
                self._plc_widgets[fkey].set("")   # old address removed
                cleared += 1
                continue
            addr = entry["addr"]
            if parts[-1] == "input_x" and addr >= IO_X_BASE:
                addr -= IO_X_BASE     # X point index, not the M6000 coil
            self._plc_widgets[fkey].set(str(addr))
            used.add(tag)
            filled += 1

        # user defined rows = every other tag that carries an address
        for row in list(self._custom_rows):
            row["frame"].destroy()
        self._custom_rows = []
        custom = 0
        for name, e in tags.items():
            if name in used:
                continue
            self._add_custom_row(name, str(e["addr"]), e["type"],
                                 e["access"], e["dec"])
            custom += 1

        stats.update({"filled": filled, "cleared": cleared, "custom": custom})
        logger.info("TAG_MASTER imported: %s", stats)
        if notify:
            messagebox.showinfo(
                "TAG_MASTER imported",
                f"{os.path.basename(path)}\n\n"
                f"PLC map rows filled ......... {filled}\n"
                f"PLC map rows cleared ........ {cleared}\n"
                f"User defined rows ........... {custom}\n"
                f"Skipped - Input & Output .... {stats['io']}\n"
                f"Skipped - no address ........ {stats['no_addr']}\n"
                f"Skipped - unreadable ........ {stats['bad']}\n\n"
                "Press SAVE (bottom) to store the map.")
        return stats

    @staticmethod
    def _wire_addr(raw, typ):
        """TAG_MASTER wire address -> app register / coil number.

        40001+D = data register, 10001+X / 12001+Y = IO point (point
        number in decimal, the HMI writes it in octal), 8193+M = coil.
        None when the cell holds no number."""
        try:
            n = int(float(str(raw).strip()))
        except (TypeError, ValueError):
            return None
        if n >= 40000:                       # holding register 40001 + D
            return n - 40001
        if typ in ("X", "Y") and 10000 <= n < 13000:
            return n - (10000 if typ == "X" else 12000) - 1
        if n >= 8193:                        # coil 8193 + M
            return n - 8193
        return n

    @staticmethod
    def _custom_meta(typ, dtype, rw, div):
        """Type / Data Type / RW / DIV of TAG_MASTER -> device type, Access
        and Decimal Point option of a user defined PLC map row."""
        access = "READ ONLY" if str(rw or "").strip().lower() == "ro" \
            else "EDITABLE"
        if str(typ or "").strip().upper() == "M" or \
                str(dtype or "").strip().upper().startswith("BOOL"):
            return "MEMORY BIT", access, ""
        app_type = DTYPE_TO_OPT.get(str(dtype or "").strip().upper(),
                                    "SIGNED BIN16")
        try:
            div_n = int(float(div))
        except (TypeError, ValueError):
            div_n = None
        dec = DEC_FROM_DIV.get(div_n, "") if app_type in ("SCALED INT",
                                                          "FLOAT") else ""
        return app_type, access, dec

    @staticmethod
    def _read_tag_master(path):
        """TAG_MASTER.xlsx -> ({tag: entry}, stats).

        entry = decoded app address + Data Type / Access / Decimal Point of
        the row; Input & Output rows (packed registers of the IO screen) and
        rows without an address are counted, not imported."""
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            if "TAG LIST" not in wb.sheetnames:
                raise ValueError("the workbook has no 'TAG LIST' sheet")
            rows = wb["TAG LIST"].iter_rows(values_only=True)
            header = next(rows, None)
            if not header:
                raise ValueError("'TAG LIST' sheet is empty")
            col = {str(h).strip().upper(): i
                   for i, h in enumerate(header) if h is not None}

            def _col(*names):
                for nm in names:
                    if nm in col:
                        return col[nm]
                return None

            c_tag = _col("TAG NAME", "TAG")
            c_addr = _col("YOUR PLC ADDRESS", "PLC ADDRESS")
            if c_tag is None or c_addr is None:
                raise ValueError("Tag Name / YOUR PLC ADDRESS column "
                                 "not found in the header")
            c_type, c_dtype = _col("TYPE"), _col("DATA TYPE")
            c_rw, c_div, c_scr = _col("RW"), _col("DIV"), _col("SCREEN")

            def _cell(row, i):
                return row[i] if i is not None and i < len(row) else None

            tags = {}
            stats = {"io": 0, "no_addr": 0, "bad": 0}
            for row in rows:
                raw_tag = _cell(row, c_tag)
                if raw_tag in (None, ""):
                    continue
                tag = str(raw_tag).strip()
                screen = str(_cell(row, c_scr) or "").strip().upper()
                if screen.startswith("INPUT & OUTPUT"):
                    stats["io"] += 1          # packed bits of the IO page
                    continue
                raw_addr = _cell(row, c_addr)
                if raw_addr in (None, ""):
                    stats["no_addr"] += 1     # PC / SQLite only tags
                    continue
                typ = str(_cell(row, c_type) or "").strip().upper()
                addr = SettingsScreen._wire_addr(raw_addr, typ)
                if addr is None:
                    stats["bad"] += 1
                    continue
                if tag in tags:
                    continue                  # same tag listed twice
                dtype = str(_cell(row, c_dtype) or "").strip().upper()
                rw = str(_cell(row, c_rw) or "").strip().lower()
                dt, acc, dec = SettingsScreen._custom_meta(
                    typ, dtype, rw, _cell(row, c_div))
                tags[tag] = {"addr": addr, "type": dt, "access": acc,
                             "dec": dec}
            return tags, stats
        finally:
            wb.close()

    def _render_plcmap(self):
        if self.mode != "plcmap":
            return
        self._build_plcmap_content()

    # ------------------------------------------------ model load/save
    def _on_model_select(self, event=None):
        """Single click on a Data Record loads that recipe immediately
        (the photo's Data Record dropdown switches instantly)."""
        sel = self.model_list.curselection()
        if not sel:
            return
        code = self.model_list.get(sel[0])
        self._model_list_sel = code
        if code != self.current_model:
            self._load_model(code)

    def _on_model_double(self, event=None):
        self._on_model_select()
        if self._model_list_sel:
            self._load_model(self._model_list_sel)

    def _load_model(self, model_code):
        if not model_code:
            return
        self.current_model = model_code
        self.model_name_var.set(model_code)
        for i in range(self.model_list.size()):
            if self.model_list.get(i) == model_code:
                self.model_list.selection_clear(0, "end")
                self.model_list.selection_set(i)
                break
        self.definition = self.dm.model_mgr.get_or_create(model_code)
        if self.mode == "params":
            # show this recipe's unique number
            self._recipe_no_var.set(str(self.definition.get("recipe_no", 0)))
            # switch type / OFF TO ON toggles follow the loaded recipe
            stype = self.definition.get("switch_type", "contact")
            self._stype_var.set(stype if stype in ("contact", "resistance")
                                else "contact")
            on = bool(self.definition.get("off_to_on_enabled", True))
            self._o2o_var.set(on)
            self._o2o_btn.config(text="ON" if on else "OFF",
                                 bg=GREEN if on else RED, fg=BG)
        if self.mode == "plcmap":
            self._render_plcmap()
        else:
            self._render_modules()
        self._refresh_counters()   # counters panel (params mode) follows the model
        self._refresh_recipe_table()

    # ---------------- common (global) PLC map ----------------
    GLOBAL_MAP_KEY = "plc_map_global"

    def _load_global_map(self, family=None):
        """PLC mapping is COMMON for all recipes of this machine (546-only
        project).  The brake map lives under payload["brake"] and is pushed
        to every brake recipe."""
        self._map_family = "brake"
        payload = None
        try:
            raw = self.db.get_config(self.GLOBAL_MAP_KEY) if self.db else None
            payload = json.loads(raw) if raw else None
        except Exception:
            payload = None
        if not isinstance(payload, dict):
            payload = {}
        sub = payload.get("brake")
        if not isinstance(sub, dict):
            # first run: seed the common map from the first brake recipe
            bcode = next(
                (c for c in self.model_codes
                 if is_brake_definition(
                     self.dm.model_mgr.get_or_create(c) or {})), None)
            base = ((self.dm.model_mgr.get_or_create(bcode) if bcode
                     else {}) or {})
            sub = {"plc_map": copy.deepcopy(base.get("plc_map", {})),
                   "addr_meta": copy.deepcopy(base.get("addr_meta", {})),
                   "custom_map": copy.deepcopy(base.get("custom_map", [])),
                   "modules": copy.deepcopy(base.get("modules", []))}
            payload["brake"] = sub
            try:
                self.db.set_config(self.GLOBAL_MAP_KEY, json.dumps(payload))
            except Exception:
                pass
        self.current_model = None
        self.model_name_var.set("BRAKE MAP (all brake models)")
        self.definition = sub

    def _reset(self):
        if self.mode == "plcmap":
            self._load_global_map()
            self._render_plcmap()
            return
        if self.current_model:
            self.definition = self.dm.model_mgr.get_or_create(self.current_model)
            if self.mode == "plcmap":
                self._render_plcmap()
            else:
                self._render_modules()
            self._refresh_counters()

    def _save(self):
        if not self.definition:
            return
        if self.mode != "plcmap" and not self.current_model:
            return
        if self.mode == "counters":
            for cid in ("batch", "coupler", "line_speed"):
                key = f"{cid}_preset"
                if key in self._counter_widgets:
                    try:
                        self.db.set_counter(self.current_model, cid,
                                            preset=float(self._counter_widgets[key].get()))
                    except Exception:
                        pass
            messagebox.showinfo("Saved", "Counter settings saved")
            return
        if self.mode == "plcmap":
            d = copy.deepcopy(self.definition)
            d["model_code"] = self.current_model  # ensure saving to the opened model
            pm = dict(d.get("plc_map", {}))
            for fkey, var in self._plc_widgets.items():
                parts = fkey.split(".")
                try:
                    raw = var.get().strip()
                    if raw == "":
                        continue
                    val = int(raw)
                    if parts[0] == "plcmap":
                        pm[parts[1]] = val
                    elif parts[0] == "module":
                        if len(parts) == 3:   # module.{mi}.<module field>
                            d["modules"][int(parts[1])][parts[2]] = val
                        else:                 # module.{mi}.state.{si}.{field}
                            d["modules"][int(parts[1])]["states"][int(parts[3])][parts[4]] = val
                except ValueError:
                    messagebox.showwarning("Invalid",
                                           f"{fkey}: '{var.get()}' is not a whole number")
                    return
            # per-address Data Type + Access (memory bit / BIN16 / BIN32 /
            # FLOAT / SCALED INT / STRING + Decimal Point or Chars option,
            # READ ONLY / EDITABLE)
            am = dict(d.get("addr_meta", {}))
            for fkey, mw in self._meta_widgets.items():
                t = norm_type(mw[0].get())
                extra = self._extra_meta(fkey, t, mw[2])
                if extra is None:
                    return
                am[fkey] = {"type": t, "access": mw[1].get()}
                am[fkey].update(extra)
            d["addr_meta"] = am
            # user-defined addresses (added / edited / removed rows)
            custom = []
            for i, r in enumerate(self._custom_rows):
                cname = r["name"].get().strip()
                raw = r["addr"].get().strip()
                if not cname and not raw:
                    continue
                try:
                    caddr = int(raw)
                except ValueError:
                    messagebox.showwarning(
                        "Invalid",
                        f"Address row {i + 1}: '{raw}' is not a whole number")
                    return
                ct = norm_type(r["typ"].get())
                cextra = self._extra_meta(f"Address row {i + 1}", ct,
                                          r["extra"])
                if cextra is None:
                    return
                centry = {"id": i, "name": cname, "addr": caddr,
                          "type": ct, "access": r["acc"].get()}
                centry.update(cextra)
                custom.append(centry)
            d["custom_map"] = custom
            d["plc_map"] = pm
            # ONE common brake map: stored globally, then pushed into
            # every recipe of this machine
            brake = True
            payload = {"plc_map": copy.deepcopy(pm),
                       "addr_meta": copy.deepcopy(d.get("addr_meta", {})),
                       "custom_map": copy.deepcopy(custom),
                       "modules": copy.deepcopy(d.get("modules", []))}
            stored = None
            try:
                raw = self.db.get_config(self.GLOBAL_MAP_KEY)
                stored = json.loads(raw) if raw else None
            except Exception:
                stored = None
            if not isinstance(stored, dict):
                stored = {}
            if brake:
                stored["brake"] = payload
            else:
                stored.update(payload)   # keeps any stored["brake"] intact
            ok = self.db.set_config(self.GLOBAL_MAP_KEY, json.dumps(stored))
            pushed = 0
            if ok:
                mfields = (tuple(BRAKE_MOD_ADDR_FIELDS) if brake
                           else ("status_reg", "res_check_reg"))
                sfields = (tuple(BRAKE_STATE_ADDR_FIELDS) if brake
                           else ("coil", "amp_reg", "volt_reg",
                                 "res_reg", "status_reg"))
                for code in list(self.model_codes):
                    md = self.dm.model_mgr.get_or_create(code)
                    if not md or is_brake_definition(md) != brake:
                        continue   # the other machine family keeps its map
                    md["plc_map"] = copy.deepcopy(pm)
                    md["addr_meta"] = copy.deepcopy(d.get("addr_meta", {}))
                    md["custom_map"] = copy.deepcopy(custom)
                    for mm, src in zip(md.get("modules", []),
                                       d.get("modules", [])):
                        for mfield in mfields:
                            if mfield in src:
                                mm[mfield] = src[mfield]
                        # states matched BY NAME - the list order can
                        # differ between map and recipe
                        src_by = {str(s.get("name", "")).strip().upper(): s
                                  for s in src.get("states", [])}
                        for ms in mm.get("states", []):
                            ss = src_by.get(
                                str(ms.get("name", "")).strip().upper())
                            if not ss:
                                continue
                            for f in sfields:
                                if f in ss:
                                    ms[f] = ss[f]
                    if self.dm.model_mgr.save_definition(md):
                        pushed += 1
            if ok:
                self.definition = d
                fam = "brake models" if brake else "all models"
                messagebox.showinfo(
                    "Saved",
                    f"PLC mapping saved - COMMON for {fam} "
                    f"(applied to {pushed} recipes)")
            else:
                messagebox.showerror("Error", "Could not save mapping")
            return

        d = copy.deepcopy(self.definition)
        d["model_code"] = self.current_model  # ensure saving to the opened model
        # recipe number: unique per recipe (user entered or auto by software)
        raw_rcp = self._recipe_no_var.get().strip()
        try:
            rno = int(raw_rcp) if raw_rcp else 0
        except ValueError:
            messagebox.showwarning(
                "Invalid", f"Recipe number '{raw_rcp}' is not a whole number")
            return
        if rno < 0:
            messagebox.showwarning("Invalid",
                                   "Recipe number cannot be negative")
            return
        owner = (self.dm.model_mgr.recipe_no_owner(rno, self.current_model)
                 if rno else None)
        if owner:
            messagebox.showwarning(
                "Not unique",
                f"Recipe number {rno} is already used by {owner} - "
                "choose another or leave blank for auto")
            return
        d["recipe_no"] = rno   # 0 -> the software assigns a free number
        # switch type + OFF TO ON toggles from the top row
        d["switch_type"] = self._stype_var.get()
        d["off_to_on_enabled"] = bool(self._o2o_var.get())
        ok = self._apply_field_vars(d)
        if ok and self.dm.model_mgr.save_definition(d):
            self.definition = d
            self.dm.current_def = d
            self._recipe_no_var.set(str(d.get("recipe_no", 0)))
            pushed = self._push_brake_to_plc(d)
            msg = f"Parameters saved for {self.current_model}"
            if pushed:
                msg += f"\n{pushed} value(s) written to the PLC"
            messagebox.showinfo("Saved", msg)
        else:
            messagebox.showerror("Error", "Some fields could not be saved")

    def _push_brake_to_plc(self, d):
        """Write the brake limits / offsets / general page values to the HMI
        registers (TAG_LIST addresses).  Only when the PLC is connected;
        returns the number of registers written.  Registers without a known
        address (MAPPING REQUIRED - Testing Volt / resistance limits, D330
        bypass bits, D410 SET) are skipped: they are stored with the recipe."""
        if not self.dm.connected():
            return 0
        writes = []   # (address, raw value, label)
        lim = d.get("limits") or {}
        for si, dk in enumerate(BRAKE_DIR_KEYS):
            per = lim.get(dk) or {}
            for p, (rmin, rmax) in BRAKE_LIMIT_REGS.get(dk, {}).items():
                cell = per.get(p) or {}
                for addr, bound in ((rmin, "min"), (rmax, "max")):
                    try:
                        val = float(cell.get(bound, 0) or 0)
                    except (TypeError, ValueError):
                        val = 0.0
                    writes.append((addr, int(round(val * BRAKE_LIMIT_DIV)),
                                   f"{BRAKE_DIRECTIONS[si]} {p} {bound}"))
        offs = d.get("offsets") or {}
        for mi in range(4):
            per_cav = offs.get(str(mi)) or {}
            for dk in BRAKE_DIR_KEYS:
                per = per_cav.get(dk) or {}
                for p, addr in ((BRAKE_OFFSET_REGS.get(mi) or {})
                                .get(dk) or {}).items():
                    try:
                        val = float(per.get(p, 0) or 0)
                    except (TypeError, ValueError):
                        val = 0.0
                    writes.append((addr, int(round(val * BRAKE_OFFSET_DIV)),
                                   f"CAV{mi + 1} {dk} {p} offset"))
        g = d.get("global") or {}
        for key, (addr, div, _unit, label) in BRAKE_GENERAL_REGS.items():
            if not isinstance(addr, int):
                continue
            try:
                val = float(g.get(key, 0) or 0)
            except (TypeError, ValueError):
                val = 0.0
            writes.append((addr, int(round(val * div)), label))
        # contact switch resistance test current: 1-5 code of the option
        # (map 'Resistance Test Current Sel' to write it)
        addr = (d.get("plc_map") or {}).get("res_test_current")
        if isinstance(addr, int):
            try:
                cur = float(d.get("res_test_current", RES_TEST_CURRENT_DEFAULT))
            except (TypeError, ValueError):
                cur = RES_TEST_CURRENT_DEFAULT
            writes.append((addr, RES_TEST_CURRENT_CODES.get(cur, 0),
                           "resistance test current"))
        sent = 0
        for addr, raw, label in writes:
            # clamp to a signed 16-bit register, send as unsigned
            raw = max(-32768, min(32767, raw)) & 0xFFFF
            if self.dm.write_reg(addr, raw):
                sent += 1
            else:
                logger.warning(f"PLC write D{addr} ({label}) failed")
        return sent

    def _delete_model(self):
        if self.mode == "counters":
            return
        if not self.current_model:
            return
        if not messagebox.askyesno("Delete Row",
                                   f"Delete definition of {self.current_model}?"):
            return
        self.db.delete_model_definition(self.current_model)
        self.dm.model_mgr._defs.pop(self.current_model, None)
        self.auth.delete_model(self.current_model)
        messagebox.showinfo("Deleted", f"{self.current_model} definition deleted")

    # ------------------------------------------------ recipe management
    def _new_recipe(self):
        """Create a new recipe (model). Optionally copy the currently-open one."""
        dlg = tk.Toplevel(self.frame)
        dlg.title("New Recipe")
        dlg.configure(bg=PANEL)
        dlg.geometry("360x220")
        dlg.transient(self.frame.winfo_toplevel())
        dlg.grab_set()

        tk.Label(dlg, text="New Recipe", bg=PANEL, fg=FG,
                 font=("Segoe UI", 13, "bold")).pack(pady=(10, 6))
        form = tk.Frame(dlg, bg=PANEL)
        form.pack(fill="x", padx=16)

        tk.Label(form, text="Model Code", bg=PANEL, fg=FG,
                 font=("Segoe UI", 9), anchor="w").grid(row=0, column=0, sticky="w",
                                                        pady=3)
        code_var = tk.StringVar()
        tk.Entry(form, textvariable=code_var, bg=FIELD_BG, fg=YELLOW,
                 font=("Consolas", 10), width=18, relief="flat", bd=0).grid(
            row=0, column=1, pady=3, padx=6)

        tk.Label(form, text="Model Name", bg=PANEL, fg=FG,
                 font=("Segoe UI", 9), anchor="w").grid(row=1, column=0, sticky="w",
                                                        pady=3)
        name_var = tk.StringVar()
        tk.Entry(form, textvariable=name_var, bg=FIELD_BG, fg=FG,
                 font=("Consolas", 10), width=18, relief="flat", bd=0).grid(
            row=1, column=1, pady=3, padx=6)

        copy_var = tk.BooleanVar(value=True)
        tk.Checkbutton(dlg, text="Copy settings from current recipe",
                       variable=copy_var, bg=PANEL, fg=ACCENT,
                       selectcolor=FIELD_BG, activebackground=PANEL,
                       font=("Segoe UI", 9)).pack(pady=(6, 0))

        def create():
            code = code_var.get().strip()
            if not code:
                messagebox.showwarning("Invalid", "Enter a model code", parent=dlg)
                return
            codes = self._all_codes()
            if code in codes:
                messagebox.showwarning("Exists", f"{code} already exists", parent=dlg)
                return
            name = name_var.get().strip() or code
            # register in models table
            self.auth.create_model(code, name, "")
            # build definition
            if copy_var.get() and self.definition:
                d = copy.deepcopy(self.definition)
                d["model_code"] = code
                d["model_name"] = name
                d["recipe_no"] = 0   # software assigns a new unique number
            elif getattr(self, "_map_family", "legacy") == "brake" or \
                    is_brake_definition(self.definition or {}):
                # created from a brake context -> same machine family
                d = build_brake_definition(code, name)
            else:
                d = self.dm.model_mgr.build_default(code, name)
            self.dm.model_mgr.save_definition(d)
            # assign to all users so it is selectable
            model_row = next((m for m in self.auth.get_all_models()
                              if m["model_code"] == code), None)
            if model_row:
                for u in self.auth.get_all_users():
                    self.auth.assign_model_to_user(u["id"], model_row["id"])
            self._reload_code_list(select=code)
            dlg.destroy()
            messagebox.showinfo("Created", f"Recipe {code} created")

        tk.Button(dlg, text="Create", bg=GREEN, fg=BG, font=("Segoe UI", 10, "bold"),
                  relief="flat", cursor="hand2", command=create).pack(
            fill="x", padx=16, pady=(12, 4), ipady=4)
        tk.Button(dlg, text="Cancel", bg=CARD, fg=FG, font=("Segoe UI", 9),
                  relief="flat", command=dlg.destroy).pack(fill="x", padx=16, ipady=2)

    def _delete_recipe(self):
        if not self.current_model:
            return
        if not messagebox.askyesno("Delete Recipe",
                                   f"Delete recipe {self.current_model}?"):
            return
        self.db.delete_model_definition(self.current_model)
        self.dm.model_mgr._defs.pop(self.current_model, None)
        self.auth.delete_model(self.current_model)
        codes = [c for c in self._all_codes() if c != self.current_model]
        if codes:
            self._reload_code_list(select=codes[0])
        messagebox.showinfo("Deleted", f"Recipe {self.current_model} deleted")

    def _export_excel(self):
        # save current edits first
        self._save()
        codes = self._all_codes()
        recipes = []
        for c in codes:
            d = self.dm.model_mgr.get_or_create(c)
            if d:
                recipes.append(d)
        path = filedialog.asksaveasfilename(
            title="Export Recipes",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
            initialfile="recipes.xlsx")
        if not path:
            return
        if export_recipes_excel(path, recipes):
            messagebox.showinfo("Exported",
                                f"{len(recipes)} recipes exported to:\n{path}")
        else:
            messagebox.showerror("Export Failed",
                                 "Could not write Excel file (is openpyxl installed?)")

    def _import_excel(self):
        path = filedialog.askopenfilename(
            title="Import Recipes",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")])
        if not path:
            return
        imported = import_recipes_excel(path)
        if not imported:
            messagebox.showwarning("Import", "No recipes found in file")
            return
        count = 0
        for item in imported:
            code = item.get("model_code", "").strip()
            if not code:
                continue
            entries = item.pop("_entries", {})
            # start from the existing definition (deep copy): keeps PLC wiring
            # (plc_map) and state registers, which Excel export does not carry
            base = self.dm.model_mgr.get_or_create(code)
            if base:
                d = copy.deepcopy(base)
            else:
                d = {
                    "model_code": code, "model_name": code, "model_no": 0,
                    "description": "", "barcode_type": "Switch Old",
                    "image_path": "", "modules": [], "global": {},
                    "counters": {}, "printer": {}, "bypasses": {}, "plc_map": {},
                }
            d["model_code"] = code
            d["model_name"] = item.get("model_name", code)
            if item.get("description"):
                d["description"] = item["description"]
            if item.get("barcode_type"):
                d["barcode_type"] = item["barcode_type"]
            apply_rows(d, entries)
            self.dm.model_mgr.save_definition(d)
            # ensure models table + access
            if not any(m["model_code"] == code for m in self.auth.get_all_models()):
                self.auth.create_model(code, item.get("model_name", code), "")
                model_row = next((m for m in self.auth.get_all_models()
                                  if m["model_code"] == code), None)
                if model_row:
                    for u in self.auth.get_all_users():
                        self.auth.assign_model_to_user(u["id"], model_row["id"])
            count += 1
        self._reload_code_list()
        messagebox.showinfo("Imported", f"{count} recipes imported")

    # ------------------------------------------------ helpers
    def _all_codes(self):
        return [m["model_code"] for m in self.auth.get_all_models()]

    def _reload_code_list(self, select=None):
        codes = self._all_codes()
        self.model_codes = codes
        self.model_list.delete(0, "end")
        for m in codes:
            self.model_list.insert("end", m)
        target = select or (self.current_model if self.current_model in codes
                            else (codes[0] if codes else None))
        if target:
            self._load_model(target)

    def on_show(self):
        if self.mode == "counters":
            self._refresh_counters()

    def pack(self, **kwargs):
        self.frame.pack(**kwargs)

    def pack_forget(self):
        self.frame.pack_forget()
