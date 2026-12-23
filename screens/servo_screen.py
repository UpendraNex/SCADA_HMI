"""
SERVO SETTING - 4 servos (SW-0546G brake switch tester).

One tab page per servo, following the VB reference (SERVO n SETTING):
status lamps (ready / busy / stop / halt / alarm code / alarm / warning /
com / SM400), editable parameters (target position, jog speed, auto speed,
acceleration, deacceleration), read-only actual position / actual speed,
positioning buttons (F-DN / POS MOD ENABLE / R-UP), TEACH '0', HOME MODE
ENABLE (PC setting), RESET, STOP and the HOME SR input lamp.

Registers follow TAG_LIST.md (servo n -> index n-1):
  SERVO n = base + stride * (n - 1)
Editable values are stored per recipe (definition["servo"][n]) and written
to the PLC on Save only while connected.
"""
import copy
import logging
import tkinter as tk
from tkinter import messagebox, ttk

from screens.theme import *

logger = logging.getLogger(__name__)

# per-servo register table: key -> (kind, base, stride)
# kind: coil = M bit, reg = D word, xin = X input
SERVO_REG_TABLE = {
    "ready":        ("coil", 2000, 13),
    "busy":         ("coil", 2004, 13),
    "halt":         ("coil", 1009, 10),
    "alarm_code":   ("reg", 2005, 12),
    "alarm":        ("coil", 2006, 13),
    "warning":      ("coil", 2007, 13),
    "com":          ("coil", 2010, 13),
    "servo_on":     ("coil", 1000, 10),
    "stop":         ("coil", 1008, 10),
    "reset":        ("coil", 1007, 10),
    "teach0":       ("coil", 1003, 10),
    "f_dn":         ("coil", 1001, 10),
    "r_up":         ("coil", 1002, 10),
    "pos_mod":      ("coil", 1004, 10),   # same bit as jog mode (TAG_LIST)
    "home":         ("coil", 1, 1),
    "home_sr":      ("xin", 15, 10),
    "jog_speed":    ("reg", 1000, 15),
    "accel":        ("reg", 1007, 15),
    "decel":        ("reg", 1009, 15),
    "actual_speed": ("reg", 2002, 6),
    "target_pos":   ("reg", 1002, 15),
    "auto_speed":   ("reg", 1004, 15),
    "actual_pos":   ("reg", 2000, 6),
}
# editable parameters: key -> (label, unit, DIV)
SERVO_EDIT = {
    "target_pos": ("TARGET POSITION", "mm", 10),
    "jog_speed": ("JOG SPEED", "rpm", 1),
    "auto_speed": ("AUTO SPEED", "rpm", 1),
    "accel": ("ACCELERATION", "", 1),
    "decel": ("DEACCELERATION", "", 1),
}
# read-only live values: key -> (label, unit, DIV)
SERVO_READ = {
    "actual_pos": ("ACTUAL POSITION", "mm", 10),
    "actual_speed": ("ACTUAL SPEED", "rpm", 1),
}
# status lamps in the top strip: key -> (label, ON color)
SERVO_LAMPS = [("ready", "READY", GREEN), ("busy", "BUSY", YELLOW),
               ("halt", "HALT", YELLOW), ("alarm", "ALARM", RED),
               ("warning", "WARN", YELLOW), ("com", "COM", GREEN)]
LAMP_OFF_BG = "#3A4150"
N_SERVOS = 4


def servo_addr(key, servo):
    """HMI register of a servo tag (servo = 0..3)."""
    kind, base, stride = SERVO_REG_TABLE[key]
    return base + stride * servo


class ServoScreen:
    def __init__(self, parent, auth, data_manager, db, model_codes, on_close,
                 start_model=None):
        self.parent = parent
        self.auth = auth
        self.dm = data_manager
        self.db = db
        self.model_codes = model_codes
        self.on_close = on_close
        self.current_model = None
        self.definition = None
        self._servo = 0                 # active servo tab (0..3)
        self._edit_vars = {}           # (servo, key) -> StringVar
        self._lamps = {}               # key -> Label (status lamps)
        self._lamp_vars = {}           # key -> StringVar (alarm code etc.)
        self._toggle_btns = {}         # key -> Button (servo ON / pos mod / stop)
        self._home_sr_lbl = None
        self._poll_job = None
        self.frame = tk.Frame(parent, bg=BG)
        self._build_ui()
        self._load_model(start_model or (model_codes[0] if model_codes
                                         else None))

    # ------------------------------------------------ common UI
    def _build_ui(self):
        head = tk.Frame(self.frame, bg=TITLE_BG, height=52)
        head.pack(fill="x")
        head.pack_propagate(False)
        tk.Label(head, text="SERVO SETTING", bg=TITLE_BG, fg=FG,
                 font=("Segoe UI", 20, "bold")).pack(expand=True)
        tk.Button(head, text="HOME", bg=ACCENT, fg=BG,
                  font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2",
                  command=self.on_close).pack(side="right", padx=12, ipady=3,
                                              ipadx=14)

        body = tk.Frame(self.frame, bg=BG)
        body.pack(fill="both", expand=True, padx=6, pady=6)

        # right side: recipe panel (name + data record list)
        right = tk.Frame(body, bg=PANEL, bd=2, relief="groove", width=300,
                         padx=8, pady=8)
        right.pack(side="right", fill="y", padx=(6, 0))
        right.pack_propagate(False)
        tk.Label(right, text="Recipe Name", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        self.model_name_var = tk.StringVar()
        tk.Entry(right, textvariable=self.model_name_var, bg=FIELD_BG,
                 fg=YELLOW, font=("Segoe UI", 11, "bold"), state="readonly",
                 relief="flat", bd=0).pack(fill="x", pady=(2, 6))
        tk.Label(right, text="Data Record Name", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        self.model_list = tk.Listbox(right, bg=FIELD_BG, fg=FG,
                                     font=("Segoe UI", 10), height=10,
                                     selectbackground=TITLE_BG,
                                     selectforeground=FG, relief="flat", bd=0,
                                     exportselection=False)
        self.model_list.pack(fill="x", pady=(2, 2))
        for m in self.model_codes:
            self.model_list.insert("end", m)
        self.model_list.bind("<<ListboxSelect>>", self._on_model_select)
        tk.Label(right, text="Click a record to load its servo values",
                 bg=PANEL, fg=GRAY, font=("Segoe UI", 8)).pack(fill="x")

        # left: scrollable content (tab bar + active servo page)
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
                        lambda e: canvas.yview_scroll(
                            int(-1 * (e.delta / 120)), "units"))

        # servo tab bar
        bar = tk.Frame(self.content, bg=BG)
        bar.pack(fill="x", padx=4, pady=(4, 0))
        self._tab_btns = {}
        for i in range(N_SERVOS):
            btn = tk.Button(bar, text=f"SERVO {i + 1}", relief="flat", bd=0,
                            cursor="hand2", font=("Segoe UI", 10, "bold"),
                            command=lambda k=i: self._select_tab(k))
            btn.pack(side="left", padx=(0, 4), ipadx=14, ipady=3)
            self._tab_btns[i] = btn

        # tab content host (rebuilt on every tab switch / model load)
        self.tab_host = tk.Frame(self.content, bg=BG)
        self.tab_host.pack(fill="both", expand=True, padx=4, pady=4)

        # bottom buttons
        btns = tk.Frame(self.frame, bg=BG)
        btns.pack(fill="x", padx=8, pady=(0, 8))
        for label, cmd, color in (("Reset", self._reset, CARD),
                                  ("Save", self._save, GREEN)):
            tk.Button(btns, text=label, width=12, bg=color, fg=FG,
                      font=("Segoe UI", 10, "bold"), relief="raised", bd=2,
                      cursor="hand2", command=cmd).pack(side="left", padx=4,
                                                        ipady=3)

    # ------------------------------------------------ model load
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
        self._servo = 0
        self._render()

    def _on_model_select(self, event=None):
        sel = self.model_list.curselection()
        if not sel:
            return
        code = self.model_list.get(sel[0])
        if code != self.current_model:
            self._load_model(code)

    # ------------------------------------------------ tabs
    def _select_tab(self, i):
        if i == self._servo:
            return
        self._flush_fields()
        self._servo = i
        self._render()

    def _servo_values(self, i):
        """Stored servo parameters of servo i (0-based)."""
        d = (self.definition or {}).get("servo") or {}
        return d.get(str(i)) or {}

    def _flush_fields(self):
        """Apply the visible entries of the active tab to the in-memory
        definition (no save) so tab switches never lose an edit."""
        if not self.definition:
            return
        per = self.definition.setdefault("servo", {}).setdefault(
            str(self._servo), {})
        for (i, key), var in self._edit_vars.items():
            if i != self._servo:
                continue
            try:
                per[key] = float(var.get())
            except (TypeError, ValueError):
                pass

    def _render(self):
        self._cancel_poll()
        for w in self.tab_host.winfo_children():
            w.destroy()
        self._edit_vars.clear()
        self._lamps.clear()
        self._lamp_vars.clear()
        self._toggle_btns.clear()
        self._home_sr_lbl = None
        if not self.definition:
            return
        for i, btn in self._tab_btns.items():
            if i == self._servo:
                btn.config(bg=ACCENT, fg=BG, activebackground=ACCENT)
            else:
                btn.config(bg=CARD, fg=FG, activebackground=ACCENT)
        self._build_servo_page(self._servo)
        self._poll()

    # ------------------------------------------------ servo page
    def _build_servo_page(self, i):
        host = self.tab_host
        vals = self._servo_values(i)

        page = tk.Frame(host, bg=PANEL, bd=1, relief="flat", padx=10, pady=8)
        page.pack(fill="both", expand=True)
        tk.Label(page, text=f"SERVO {i + 1} SETTING", bg=HEADER, fg=FG,
                 font=("Segoe UI", 13, "bold")).pack(fill="x", pady=(0, 6))

        # ---- top status strip: lamps + alarm code + SM400 + reset alarm ----
        top = tk.Frame(page, bg=PANEL)
        top.pack(fill="x", pady=(0, 8))
        for key, label, on_color in SERVO_LAMPS:
            cell = tk.Frame(top, bg=PANEL)
            cell.pack(side="left", padx=(0, 6))
            tk.Label(cell, text=label, bg=PANEL, fg=GRAY,
                     font=("Segoe UI", 7, "bold")).pack()
            lamp = tk.Label(cell, text=" ", bg=LAMP_OFF_BG, width=6,
                            font=("Segoe UI", 7, "bold"), relief="flat")
            lamp.pack(ipady=2)
            lamp._on_color = on_color      # used by the poll
            self._lamps[key] = lamp
        # alarm code (D2005 + 12i)
        cell = tk.Frame(top, bg=PANEL)
        cell.pack(side="left", padx=(0, 6))
        tk.Label(cell, text="ALARM CODE", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 7, "bold")).pack()
        av = tk.StringVar(value="0")
        self._lamp_vars["alarm_code"] = av
        tk.Label(cell, textvariable=av, bg=FIELD_BG, fg=YELLOW, width=7,
                 font=("Consolas", 10, "bold")).pack(ipady=2)
        # SM400 always-ON lamp (simulated in the PC)
        cell = tk.Frame(top, bg=PANEL)
        cell.pack(side="left", padx=(0, 6))
        tk.Label(cell, text="SM400", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 7, "bold")).pack()
        tk.Label(cell, text="ON", bg=GREEN, fg=BG, width=5,
                 font=("Segoe UI", 7, "bold")).pack(ipady=2)
        # reset alarm (M1007 + 10i, pulse)
        tk.Button(top, text="RESET ALARM", bg=BTN_OFF, fg=FG,
                  font=("Segoe UI", 8, "bold"), relief="flat", cursor="hand2",
                  command=lambda: self._pulse("reset", i, "reset alarm")).pack(
            side="left", padx=(6, 0), ipady=4)

        # ---- main area: left toggles | center values | right commands ----
        main = tk.Frame(page, bg=PANEL)
        main.pack(fill="both", expand=True)

        left = tk.Frame(main, bg=PANEL)
        left.pack(side="left", fill="y", padx=(0, 10))
        self._big_toggle(left, "pos_mod", i, "SERVO JOG MODE")
        self._big_toggle(left, "servo_on", i, "SERVO ON")

        center = tk.Frame(main, bg=PANEL)
        center.pack(side="left", fill="both", expand=True)
        for key, (label, unit, div) in SERVO_EDIT.items():
            self._edit_row(center, i, key, label, unit, div, vals)
        for key, (label, unit, div) in SERVO_READ.items():
            self._read_row(center, i, key, label, unit, div)

        right = tk.Frame(main, bg=PANEL)
        right.pack(side="left", fill="y", padx=(10, 0))
        self._small_btn(right, "teach0", i, "TEACH '0'", pulse=True)
        self._home_mode_toggle(right, i)
        self._small_btn(right, "reset", i, "RESET", pulse=True)
        self._small_btn(right, "home", i, "HOME", pulse=True)

        # ---- positioning strip ----
        pos = tk.LabelFrame(page, text=" POSITIONING ", bg=PANEL, fg=FG,
                            font=("Segoe UI", 9, "bold"), bd=1,
                            padx=8, pady=6)
        pos.pack(fill="x", pady=(8, 0))
        row = tk.Frame(pos, bg=PANEL)
        row.pack(fill="x")
        self._small_btn(row, "stop", i, "STOP", pulse=False, side="left")
        self._small_btn(row, "f_dn", i, "F-DN", pulse=True, side="left")
        self._big_toggle(row, "pos_mod", i, "POS MOD ENABLE", side="left")
        self._small_btn(row, "r_up", i, "R-UP", pulse=True, side="left")
        # HOME SR input lamp (X15 + 10i)
        cell = tk.Frame(row, bg=PANEL)
        cell.pack(side="left", padx=(12, 0))
        tk.Label(cell, text="HOME SR", bg=PANEL, fg=GRAY,
                 font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 4))
        self._home_sr_lbl = tk.Label(cell, text=f"X{servo_addr('home_sr', i)}",
                                    bg=LAMP_OFF_BG, fg=FG, width=5,
                                    font=("Segoe UI", 8, "bold"))
        self._home_sr_lbl.pack(side="left", ipady=3)

    # ---- widget factories ----
    def _edit_row(self, parent, i, key, label, unit, div, vals):
        addr = servo_addr(key, i)
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=2)
        tk.Label(row, text=label, bg=PANEL, fg=FG, width=18, anchor="w",
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        try:
            val = float(vals.get(key, 0) or 0)
        except (TypeError, ValueError):
            val = 0.0
        var = tk.StringVar(value=f"{val:g}")
        tk.Entry(row, textvariable=var, width=9, font=("Consolas", 10),
                 bg=FIELD_BG, fg=YELLOW, justify="center", relief="flat",
                 bd=0).pack(side="left", padx=(0, 6), ipady=2)
        self._edit_vars[(i, key)] = var
        tk.Label(row, text=f"D{addr}" + (f" (÷{div})" if div != 1 else "")
                 + (f"  {unit}" if unit else ""), bg=PANEL, fg=GRAY,
                 font=("Consolas", 8)).pack(side="left")
        if key in ("target_pos", "auto_speed"):
            tk.Label(row, text="(shared with Manual)", bg=PANEL, fg=GRAY,
                     font=("Segoe UI", 7)).pack(side="left", padx=(8, 0))

    def _read_row(self, parent, i, key, label, unit, div):
        addr = servo_addr(key, i)
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=2)
        tk.Label(row, text=label, bg=PANEL, fg=FG, width=18, anchor="w",
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        var = tk.StringVar(value="--")
        self._lamp_vars[key] = var
        tk.Label(row, textvariable=var, bg=FIELD_BG, fg=FG, width=9,
                 font=("Consolas", 10, "bold"), anchor="e").pack(
            side="left", padx=(0, 6), ipady=2)
        tk.Label(row, text=f"D{addr}" + (f" (÷{div})" if div != 1 else "")
                 + (f"  {unit}" if unit else ""), bg=PANEL, fg=GRAY,
                 font=("Consolas", 8)).pack(side="left")

    def _big_toggle(self, parent, key, i, label, side=None):
        btn = tk.Button(parent, text=label, bg=LAMP_OFF_BG, fg=FG, width=16,
                        font=("Segoe UI", 9, "bold"), relief="flat",
                        cursor="hand2", command=lambda: self._toggle(
                            key, i, label))
        if side:
            btn.pack(side=side, padx=(0, 8), ipady=4)
        else:
            btn.pack(fill="x", pady=3, ipady=4)
        # several buttons can share one bit (jog mode == pos mode enable)
        self._toggle_btns.setdefault(key, []).append(btn)
        return btn

    def _small_btn(self, parent, key, i, label, pulse, side=None):
        cmd = ((lambda: self._pulse(key, i, label)) if pulse
               else (lambda: self._toggle(key, i, label)))
        btn = tk.Button(parent, text=label, bg=BTN_OFF, fg=FG,
                        font=("Segoe UI", 9, "bold"), relief="flat",
                        cursor="hand2", command=cmd)
        if side:
            btn.pack(side=side, padx=(0, 8), ipady=4, ipadx=8)
        else:
            btn.pack(fill="x", pady=3, ipady=3)
        if not pulse:
            self._toggle_btns.setdefault(key, []).append(btn)
        return btn

    def _home_mode_toggle(self, parent, i):
        per = self._servo_values(i)
        on = bool(per.get("home_mode"))
        btn = tk.Button(parent, text="HOME MODE ENABLE",
                        bg=GREEN if on else LAMP_OFF_BG, fg=BG if on else FG,
                        width=16, font=("Segoe UI", 9, "bold"), relief="flat",
                        cursor="hand2",
                        command=lambda: self._toggle_home_mode(i, btn))
        btn.pack(fill="x", pady=3, ipady=3)
        self._home_mode_btn = btn

    def _toggle_home_mode(self, i, btn):
        per = self.definition.setdefault("servo", {}).setdefault(str(i), {})
        on = not bool(per.get("home_mode"))
        per["home_mode"] = on
        btn.config(text="HOME MODE ENABLE", bg=GREEN if on else LAMP_OFF_BG,
                   fg=BG if on else FG)

    # ---- PLC commands ----
    def _pulse(self, key, i, name):
        addr = servo_addr(key, i)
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

    def _toggle(self, key, i, name):
        addr = servo_addr(key, i)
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
            i = self._servo
            # status lamps
            for key, lbl in self._lamps.items():
                kind, addr = SERVO_REG_TABLE[key][0], servo_addr(key, i)
                on = False
                if online:
                    if kind == "coil":
                        on = bool(self.dm.get_bit(addr))
                    elif kind == "reg":
                        on = bool(self.dm.get_reg(addr))
                if on:
                    lbl.config(bg=lbl._on_color, fg=BG)
                else:
                    lbl.config(bg=LAMP_OFF_BG, fg=FG)
            # alarm code
            code = (self.dm.get_reg(servo_addr("alarm_code", i))
                    if online else None)
            self._lamp_vars["alarm_code"].set(
                f"{int(code)}" if code is not None else "--")
            # actual position / speed
            for key, (_l, _u, div) in SERVO_READ.items():
                raw = (self.dm.get_reg(servo_addr(key, i))
                       if online else None)
                if raw is None:
                    txt = "--"
                else:
                    if raw >= 32768:
                        raw -= 65536
                    txt = f"{raw / div:.{1 if div == 10 else 0}f}"
                self._lamp_vars[key].set(txt)
            # toggle buttons mirror their bit (green = ON)
            for key, btns in self._toggle_btns.items():
                addr = servo_addr(key, i)
                on = bool(self.dm.get_bit(addr)) if online else False
                for b in btns:
                    b.config(bg=GREEN if on else LAMP_OFF_BG,
                             fg=BG if on else FG)
            # HOME SR input lamp (X inputs polled only while this page is open)
            if self._home_sr_lbl is not None:
                ix = servo_addr("home_sr", i)
                on = bool(online and self.dm.get_io_bit("X", ix))
                self._home_sr_lbl.config(bg=GREEN if on else LAMP_OFF_BG,
                                         fg=BG if on else FG)
            self._poll_job = self.frame.after(500, self._poll)
        except tk.TclError:
            self._poll_job = None

    # ------------------------------------------------ save / reset
    def _save(self):
        if not self.current_model or not self.definition:
            return
        self._flush_fields()
        d = copy.deepcopy(self.definition)
        d["model_code"] = self.current_model
        ok = self.dm.model_mgr.save_definition(d)
        if not ok:
            messagebox.showerror("Error", "Could not save servo settings")
            return
        self.definition = d
        pushed = self._push_servo_to_plc(d)
        msg = f"Servo settings saved for {self.current_model}"
        if pushed:
            msg += f"\n{pushed} value(s) written to the PLC"
        messagebox.showinfo("Saved", msg)

    def _push_servo_to_plc(self, d):
        """Write the stored servo parameters to the HMI registers (TAG_LIST
        DIV).  Only when connected; returns the number of registers written."""
        if not self.dm.connected():
            return 0
        per_all = d.get("servo") or {}
        sent = 0
        for i in range(N_SERVOS):
            per = per_all.get(str(i)) or {}
            for key, (_l, _u, div) in SERVO_EDIT.items():
                try:
                    val = float(per.get(key, 0) or 0)
                except (TypeError, ValueError):
                    val = 0.0
                raw = int(round(val * div)) & 0xFFFF
                if self.dm.write_reg(servo_addr(key, i), raw):
                    sent += 1
                else:
                    logger.warning(f"Servo write D{servo_addr(key, i)} failed")
        return sent

    def _reset(self):
        if self.current_model:
            self.definition = self.dm.model_mgr.get_or_create(
                self.current_model)
            self._render()

    # ----------------------------------- I/O polling for the X input lamps
    def on_show(self):
        self.dm.start_io_polling()

    def on_hide(self):
        self._cancel_poll()
        self.dm.stop_io_polling()

    def pack(self, **kwargs):
        self.frame.pack(**kwargs)

    def pack_forget(self):
        self.frame.pack_forget()
