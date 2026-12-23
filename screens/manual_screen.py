"""
MANUAL screen - per-cavity servo table (VB reference, 4 cavities).

Rows per cavity: TARGET POSITION (mm), AUTO SPEED (RPM), POS MOD ENABLE,
ACTUAL POSITION SERVO, LVDT POSITION, SUPPLY, TEST CURRENT (A), INPUT (X
lamp), OP. FORCE (gF) and the SERVO n HOME command button.

Registers follow TAG_LIST.md (cavity n -> index n-1):
  base + stride * (n - 1)
TARGET POSITION and AUTO SPEED are stored per recipe in
definition["servo"][n] (shared with the SERVO SETTING screen) and written
to the PLC on Save only while connected.
"""
import copy
import logging
import tkinter as tk
from tkinter import messagebox

from screens.theme import *

logger = logging.getLogger(__name__)

N_CAV = 4

# per-cavity register table: key -> (kind, base, stride)
# kind: coil = M bit, reg = D word, xin = X input
MANUAL_REG_TABLE = {
    "target_pos":   ("reg", 1002, 15),
    "auto_speed":   ("reg", 1004, 15),
    "pos_mod":      ("coil", 1004, 10),
    "actual_pos":   ("reg", 2000, 6),
    "lvdt_pos":     ("reg", 0, 2),
    "supply":       ("coil", 47, 1),
    "test_current": ("reg", 180, 2),
    "input_x":      ("xin", 0, 1),
    "op_force":     ("reg", 175, 1),
    "home":         ("coil", 1, 1),
}
# rows of the table, top to bottom: key -> (label, unit, DIV)
MANUAL_ROWS = [
    ("target_pos", "TARGET POSITION", "mm", 10),
    ("auto_speed", "AUTO SPEED", "RPM", 1),
    ("pos_mod", "POS MOD ENABLE", "", 1),
    ("actual_pos", "ACTUAL POSITION SERVO", "", 10),
    ("lvdt_pos", "LVDT POSITION", "", 10),
    ("supply", "SUPPLY", "", 1),
    ("test_current", "TEST CURRENT", "A", 10),
    ("input_x", "INPUT", "", 1),
    ("op_force", "OP. FORCE", "gF", 10),
]
# editable rows (stored in the recipe, written to the PLC on Save)
EDIT_ROWS = ("target_pos", "auto_speed")
# DIV of every row (raw = value x DIV)
MANUAL_DIV = {k: dv for k, _l, _u, dv in MANUAL_ROWS}
LAMP_OFF_BG = "#3A4150"


def cav_addr(key, cav):
    """HMI register of a cavity tag (cav = 0..3)."""
    kind, base, stride = MANUAL_REG_TABLE[key]
    return base + stride * cav


class ManualScreen:
    def __init__(self, parent, auth, data_manager, db, model_code, on_close):
        self.parent = parent
        self.auth = auth
        self.dm = data_manager
        self.db = db
        self.on_close = on_close
        self.current_model = model_code
        self.definition = None
        self._edit_vars = {}      # (cav, key) -> StringVar
        self._value_vars = {}     # (cav, key) -> StringVar (read only)
        self._toggle_btns = {}    # key -> [Button]
        self._input_lamps = {}    # cav -> Label
        self._poll_job = None
        self._show_addr = ((self.auth.current_user or {}).get("role", "")
                           == "developer")
        self.frame = tk.Frame(parent, bg=BG)
        self._build_ui()
        self._load_model(model_code)

    # ------------------------------------------------ UI
    def _build_ui(self):
        head = tk.Frame(self.frame, bg=TITLE_BG, height=52)
        head.pack(fill="x")
        head.pack_propagate(False)
        tk.Label(head, text="MANUAL", bg=TITLE_BG, fg=FG,
                 font=("Segoe UI", 20, "bold")).pack(expand=True)
        tk.Button(head, text="HOME", bg=ACCENT, fg=BG,
                  font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2",
                  command=self.on_close).pack(side="right", padx=12, ipady=3,
                                              ipadx=14)

        body = tk.Frame(self.frame, bg=BG)
        body.pack(fill="both", expand=True, padx=6, pady=6)

        # right: recipe panel (name)
        right = tk.Frame(body, bg=PANEL, bd=2, relief="groove", width=280,
                         padx=8, pady=8)
        right.pack(side="right", fill="y", padx=(6, 0))
        right.pack_propagate(False)
        tk.Label(right, text="Recipe Name", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        self.model_name_var = tk.StringVar()
        tk.Entry(right, textvariable=self.model_name_var, bg=FIELD_BG,
                 fg=YELLOW, font=("Segoe UI", 11, "bold"), state="readonly",
                 relief="flat", bd=0).pack(fill="x", pady=(2, 6))

        # left: the cavity table
        wrap = tk.Frame(body, bg=BG)
        wrap.pack(side="left", fill="both", expand=True)
        self.table = tk.Frame(wrap, bg=PANEL, bd=1, relief="flat")
        self.table.pack(fill="x", anchor="n")

        # bottom: servo home buttons + save / reset
        bottom = tk.Frame(wrap, bg=BG)
        bottom.pack(fill="x", pady=(8, 0))
        self.home_row = tk.Frame(bottom, bg=BG)
        self.home_row.pack(fill="x", pady=(0, 8))
        btns = tk.Frame(bottom, bg=BG)
        btns.pack(fill="x")
        for label, cmd, color in (("Reset", self._reset, CARD),
                                  ("Save", self._save, GREEN)):
            tk.Button(btns, text=label, width=12, bg=color, fg=FG,
                      font=("Segoe UI", 10, "bold"), relief="raised", bd=2,
                      cursor="hand2", command=cmd).pack(side="left", padx=4,
                                                        ipady=3)

    # ------------------------------------------------ table
    def _load_model(self, model_code):
        if not model_code:
            return
        self.current_model = model_code
        self.model_name_var.set(model_code)
        self.definition = self.dm.model_mgr.get_or_create(model_code)
        self._render_table()

    def _cav_values(self, cav):
        d = (self.definition or {}).get("servo") or {}
        return d.get(str(cav)) or {}

    def _render_table(self):
        self._cancel_poll()
        for w in self.table.winfo_children():
            w.destroy()
        for w in self.home_row.winfo_children():
            w.destroy()
        self._edit_vars.clear()
        self._value_vars.clear()
        self._toggle_btns.clear()
        self._input_lamps.clear()
        if not self.definition:
            return
        # header row: row label column + one column per cavity
        tk.Label(self.table, text="", bg=HEADER, width=22).grid(
            row=0, column=0, sticky="nsew", padx=1, pady=1)
        for cav in range(N_CAV):
            tk.Label(self.table, text=f"CAVITY {cav + 1}", bg=HEADER, fg=YELLOW,
                     font=("Segoe UI", 11, "bold")).grid(
                row=0, column=cav + 1, sticky="nsew", padx=1, pady=1)
        # one row per item
        for r, (key, label, unit, div) in enumerate(MANUAL_ROWS, start=1):
            txt = label + (f"\n({unit})" if unit else "")
            tk.Label(self.table, text=txt, bg=PANEL, fg=FG, anchor="w",
                     justify="left", padx=6,
                     font=("Segoe UI", 9, "bold")).grid(
                row=r, column=0, sticky="nsew", padx=1, pady=1)
            for cav in range(N_CAV):
                cell = tk.Frame(self.table, bg=PANEL, padx=4, pady=3)
                cell.grid(row=r, column=cav + 1, sticky="nsew", padx=1, pady=1)
                self._build_cell(cell, cav, key, div)
        for c in range(N_CAV + 1):
            self.table.grid_columnconfigure(c, weight=1, uniform="col")
        # servo home buttons (one per cavity, pulse M1-M4)
        tk.Label(self.home_row, text="", width=22).pack(side="left")
        for cav in range(N_CAV):
            tk.Button(self.home_row, text=f"SERVO{cav + 1} HOME", bg=BTN_OFF,
                      fg=FG, font=("Segoe UI", 9, "bold"), relief="flat",
                      cursor="hand2",
                      command=lambda c=cav: self._pulse("home", c,
                                                        f"servo {c + 1} home")
                      ).pack(side="left", fill="x", expand=True, padx=3,
                             ipady=4)
        self._poll()

    def _build_cell(self, cell, cav, key, div):
        kind = MANUAL_REG_TABLE[key][0]
        addr = cav_addr(key, cav)
        tag = (f"D{addr}" if kind == "reg" else
               (f"X{addr}" if kind == "xin" else f"M{addr}"))
        if self._show_addr:
            tk.Label(cell, text=tag, bg=PANEL, fg=GRAY,
                     font=("Consolas", 7)).pack(anchor="w")
        if key in EDIT_ROWS:
            val = float(self._cav_values(cav).get(key, 0) or 0)
            var = tk.StringVar(value=f"{val:g}")
            tk.Entry(cell, textvariable=var, width=9, font=("Consolas", 11),
                     bg=FIELD_BG, fg=YELLOW, justify="center", relief="flat",
                     bd=0).pack(fill="x", ipady=1)
            self._edit_vars[(cav, key)] = var
        elif kind == "coil":
            btn = tk.Button(cell, text="OFF", bg=LAMP_OFF_BG, fg=FG,
                            font=("Segoe UI", 9, "bold"), relief="flat",
                            cursor="hand2",
                            command=lambda: self._toggle(key, cav,
                                                         key.replace("_", " ")))
            btn.pack(fill="x", ipady=2)
            self._toggle_btns.setdefault(key, []).append((cav, btn))
        elif kind == "xin":
            lamp = tk.Label(cell, text=" ", bg=LAMP_OFF_BG, fg=FG,
                            font=("Segoe UI", 9, "bold"))
            lamp.pack(fill="x", ipady=2)
            self._input_lamps[cav] = lamp
        else:
            var = tk.StringVar(value="--")
            tk.Label(cell, textvariable=var, bg=FIELD_BG, fg=FG, width=9,
                     font=("Consolas", 11, "bold"), anchor="e").pack(
                fill="x", ipady=1)
            self._value_vars[(cav, key)] = var

    # ------------------------------------------------ PLC commands
    def _pulse(self, key, cav, name):
        addr = cav_addr(key, cav)
        if not self.dm.connected():
            messagebox.showwarning("PLC", "PLC not connected - command not sent")
            return
        if self.dm.force_bit(addr, True):
            self.frame.after(300, lambda a=addr: self._coil_off(a))
        else:
            messagebox.showerror("PLC", f"Could not pulse {name} (M{addr})")

    def _coil_off(self, addr):
        try:
            if self.frame.winfo_exists() and self.dm.connected():
                self.dm.force_bit(addr, False)
        except tk.TclError:
            pass

    def _toggle(self, key, cav, name):
        addr = cav_addr(key, cav)
        if not self.dm.connected():
            messagebox.showwarning("PLC", "PLC not connected - command not sent")
            return
        cur = bool(self.dm.get_bit(addr))
        if not self.dm.force_bit(addr, not cur):
            messagebox.showerror("PLC", f"Could not write {name} (M{addr})")

    # ------------------------------------------------ live poll
    def _cancel_poll(self):
        if self._poll_job is not None:
            try:
                self.frame.after_cancel(self._poll_job)
            except Exception:
                pass
            self._poll_job = None

    def _poll(self):
        self._poll_job = None
        try:
            if not self.frame.winfo_exists():
                return
            online = self.dm.online()
            for (cav, key), var in self._value_vars.items():
                div = MANUAL_DIV[key]
                raw = self.dm.get_reg(cav_addr(key, cav)) if online else None
                if raw is None:
                    var.set("--")
                else:
                    if raw >= 32768:
                        raw -= 65536
                    var.set(f"{raw / div:.{1 if div == 10 else 0}f}")
            for key, entries in self._toggle_btns.items():
                for cav, btn in entries:
                    on = (bool(self.dm.get_bit(cav_addr(key, cav)))
                          if online else False)
                    btn.config(text="ON" if on else "OFF",
                               bg=GREEN if on else LAMP_OFF_BG,
                               fg=BG if on else FG)
            for cav, lamp in self._input_lamps.items():
                on = bool(online and self.dm.get_io_bit("X", cav))
                lamp.config(bg=GREEN if on else LAMP_OFF_BG, fg=BG if on else FG,
                            text=f"X{cav}")
            self._poll_job = self.frame.after(500, self._poll)
        except tk.TclError:
            self._poll_job = None

    # ------------------------------------------------ save / reset
    def _flush_edits(self):
        if not self.definition:
            return
        for (cav, key), var in self._edit_vars.items():
            per = self.definition.setdefault("servo", {}).setdefault(
                str(cav), {})
            try:
                per[key] = float(var.get())
            except (TypeError, ValueError):
                pass

    def _save(self):
        if not self.current_model or not self.definition:
            return
        self._flush_edits()
        d = copy.deepcopy(self.definition)
        d["model_code"] = self.current_model
        if not self.dm.model_mgr.save_definition(d):
            messagebox.showerror("Error", "Could not save manual settings")
            return
        self.definition = d
        pushed = self._push_to_plc(d)
        msg = f"Manual values saved for {self.current_model}"
        if pushed:
            msg += f"\n{pushed} value(s) written to the PLC"
        messagebox.showinfo("Saved", msg)

    def _push_to_plc(self, d):
        """Write TARGET POSITION / AUTO SPEED to the HMI registers (only
        while connected); returns the number of registers written."""
        if not self.dm.connected():
            return 0
        sent = 0
        for cav in range(N_CAV):
            per = (d.get("servo") or {}).get(str(cav)) or {}
            for key in EDIT_ROWS:
                div = MANUAL_DIV[key]
                try:
                    val = float(per.get(key, 0) or 0)
                except (TypeError, ValueError):
                    val = 0.0
                raw = int(round(val * div)) & 0xFFFF
                if self.dm.write_reg(cav_addr(key, cav), raw):
                    sent += 1
                else:
                    logger.warning(f"Manual write D{cav_addr(key, cav)} failed")
        return sent

    def _reset(self):
        if self.current_model:
            self.definition = self.dm.model_mgr.get_or_create(
                self.current_model)
            self._render_table()

    # ------------------------------------------------ lifecycle
    def on_show(self):
        self.dm.start_io_polling()

    def on_hide(self):
        self._cancel_poll()
        self.dm.stop_io_polling()

    def pack(self, **kwargs):
        self.frame.pack(**kwargs)

    def pack_forget(self):
        self.frame.pack_forget()
