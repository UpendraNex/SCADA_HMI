"""
LOAD CELL screen - calibration table (own screen from Screen Selection).

DISPLAY D170-174 (rw) / ONLINE D175-179 (live, read only) / CHANGE D411-415
(rw) + SET (HMI D410.b0-b4 - no PC address yet).  DIV 10.

DISPLAY / CHANGE are stored per recipe in definition["global"] and written
to the PLC on Save only while connected; ONLINE is polled while the page is
open.
"""
import copy
import logging
import tkinter as tk
from tkinter import messagebox

from screens.theme import *

logger = logging.getLogger(__name__)

LC_DISPLAY_BASE = 170
LC_ONLINE_BASE = 175
# CHANGE: the picture read D411-415.  TAG_LIST section 5 says D141-145, but
# those addresses are already live measurements (CAV2 OFF2ON Cont. Break
# Point / Op. Force = D141/142, CAV3 ON2OFF current = D145) - writing there
# would corrupt the Auto display, so the collision-free block is used until
# the HMI address is confirmed.
LC_CHANGE_BASE = 411
LC_DIV = 10
LC_COUNT = 5


class LoadCellScreen:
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
        self._display_vars = {}   # i -> StringVar
        self._change_vars = {}    # i -> StringVar
        self._online_lbls = {}    # i -> Label
        self._poll_job = None
        self.frame = tk.Frame(parent, bg=BG)
        self._build_ui()
        self._load_model(start_model or (model_codes[0] if model_codes
                                         else None))

    # ------------------------------------------------ UI
    def _build_ui(self):
        head = tk.Frame(self.frame, bg=TITLE_BG, height=52)
        head.pack(fill="x")
        head.pack_propagate(False)
        tk.Label(head, text="LOAD CELL CALIBRATION", bg=TITLE_BG, fg=FG,
                 font=("Segoe UI", 20, "bold")).pack(expand=True)
        tk.Button(head, text="HOME", bg=ACCENT, fg=BG,
                  font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2",
                  command=self.on_close).pack(side="right", padx=12, ipady=3,
                                              ipadx=14)

        body = tk.Frame(self.frame, bg=BG)
        body.pack(fill="both", expand=True, padx=6, pady=6)

        # right: recipe panel (name + record list)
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
        tk.Label(right, text="Click a record to load its calibration",
                 bg=PANEL, fg=GRAY, font=("Segoe UI", 8)).pack(fill="x")

        # left: calibration table
        left = tk.Frame(body, bg=BG)
        left.pack(side="left", fill="both", expand=True)
        self.table = tk.Frame(left, bg=PANEL, bd=1, relief="flat")
        self.table.pack(fill="x", anchor="n")

        tk.Label(left,
                 text="DISPLAY D170-174 (rw, ÷10)  -  ONLINE D175-179 "
                      "(live, read only)  -  CHANGE D411-415 (rw, ÷10)  "
                      "-  SET = HMI D410.b0-b4 (PLC mapping required)",
                 bg=BG, fg=GRAY, font=("Segoe UI", 8), anchor="w",
                 wraplength=1000, justify="left").pack(fill="x", pady=(4, 0))

        btns = tk.Frame(left, bg=BG)
        btns.pack(fill="x", pady=(8, 0))
        for label, cmd, color in (("Reset", self._reset, CARD),
                                  ("Save", self._save, GREEN)):
            tk.Button(btns, text=label, width=12, bg=color, fg=FG,
                      font=("Segoe UI", 10, "bold"), relief="raised", bd=2,
                      cursor="hand2", command=cmd).pack(side="left", padx=4,
                                                        ipady=3)

    # ------------------------------------------------ model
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
        self._render_table()

    def _on_model_select(self, event=None):
        sel = self.model_list.curselection()
        if not sel:
            return
        code = self.model_list.get(sel[0])
        if code != self.current_model:
            self._load_model(code)

    def _g(self):
        return (self.definition or {}).get("global") or {}

    def _render_table(self):
        self._cancel_poll()
        for w in self.table.winfo_children():
            w.destroy()
        self._display_vars.clear()
        self._change_vars.clear()
        self._online_lbls.clear()
        if not self.definition:
            return
        g = self._g()
        hdr = tk.Frame(self.table, bg=HEADER)
        hdr.grid(row=0, column=0, sticky="ew")
        for text, w in (("", 10), ("DISPLAY", 9), ("ONLINE", 9),
                        ("CHANGE", 9), ("", 5)):
            tk.Label(hdr, text=text, bg=HEADER, fg=FG, width=w,
                     font=("Segoe UI", 8, "bold")).pack(side="left", padx=2)
        for i in range(LC_COUNT):
            row = tk.Frame(self.table, bg=PANEL)
            row.grid(row=i + 1, column=0, sticky="ew")
            tk.Label(row, text=f"LOAD CELL {i + 1}", bg=PANEL, fg=FG,
                     width=10, anchor="w",
                     font=("Segoe UI", 9)).pack(side="left", padx=2)
            # DISPLAY (rw, D170-174, DIV 10)
            dvar = tk.StringVar(
                value=f"{float(g.get(f'lc{i + 1}_display', 0) or 0):g}")
            tk.Entry(row, textvariable=dvar, width=8, font=("Consolas", 9),
                     bg=FIELD_BG, fg=YELLOW, justify="center",
                     relief="flat", bd=0).pack(side="left", padx=2, ipady=1)
            self._display_vars[i] = dvar
            tk.Label(row, text=f"D{LC_DISPLAY_BASE + i}", bg=PANEL,
                     fg=GRAY, font=("Consolas", 7)).pack(
                side="left", padx=(0, 6))
            # ONLINE (ro, D175-179, live while the page is open)
            onlbl = tk.Label(row, text="--", bg=FIELD_BG, fg=GRAY, width=8,
                             font=("Consolas", 9), relief="flat")
            onlbl.pack(side="left", padx=2, ipady=1)
            self._online_lbls[i] = onlbl
            tk.Label(row, text=f"D{LC_ONLINE_BASE + i}", bg=PANEL,
                     fg=GRAY, font=("Consolas", 7)).pack(
                side="left", padx=(0, 6))
            # CHANGE (rw, D411-415, DIV 10)
            cvar = tk.StringVar(
                value=f"{float(g.get(f'lc{i + 1}_change', 0) or 0):g}")
            tk.Entry(row, textvariable=cvar, width=8, font=("Consolas", 9),
                     bg=FIELD_BG, fg=YELLOW, justify="center",
                     relief="flat", bd=0).pack(side="left", padx=2, ipady=1)
            self._change_vars[i] = cvar
            tk.Label(row, text=f"D{LC_CHANGE_BASE + i}", bg=PANEL,
                     fg=GRAY, font=("Consolas", 7)).pack(
                side="left", padx=(0, 6))
            # SET button (HMI D410.b0-b4 - no PC address yet)
            tk.Button(row, text="SET", bg=BTN_OFF, fg=FG, relief="flat",
                      font=("Segoe UI", 8, "bold"), cursor="hand2",
                      command=lambda n=i: self._lc_set(n)).pack(
                side="left", padx=4, ipadx=6, ipady=1)
        self._start_poll()

    def _lc_set(self, i):
        """Load cell SET button - HMI D410.b0-b4 has no PC address yet."""
        messagebox.showinfo(
            "Load Cell SET",
            f"LOAD CELL {i + 1} SET = HMI D410.b{i} - no PC address yet "
            "(PLC mapping required)")

    # ------------------------------------------------ live ONLINE column
    def _cancel_poll(self):
        if self._poll_job is not None:
            try:
                self.frame.after_cancel(self._poll_job)
            except Exception:
                pass
            self._poll_job = None

    def _start_poll(self):
        self._cancel_poll()
        self._poll_job = self.frame.after(700, self._poll)

    def _poll(self):
        self._poll_job = None
        try:
            if not self.frame.winfo_exists():
                return
            online = self.dm.online()
            for i, lbl in self._online_lbls.items():
                v = self.dm.get_reg(LC_ONLINE_BASE + i) if online else None
                if v is None:
                    lbl.config(text="--", fg=GRAY)
                else:
                    if v >= 32768:
                        v -= 65536
                    lbl.config(text=f"{v / LC_DIV:.3f}", fg="#7FE0A0")
            self._poll_job = self.frame.after(700, self._poll)
        except tk.TclError:
            self._poll_job = None

    # ------------------------------------------------ save / reset
    def _flush(self):
        if not self.definition:
            return
        g = self.definition.setdefault("global", {})
        for i in range(LC_COUNT):
            for prefix, var in (("display", self._display_vars.get(i)),
                                ("change", self._change_vars.get(i))):
                if var is None:
                    continue
                try:
                    g[f"lc{i + 1}_{prefix}"] = float(var.get())
                except (TypeError, ValueError):
                    pass

    def _save(self):
        if not self.current_model or not self.definition:
            return
        self._flush()
        d = copy.deepcopy(self.definition)
        d["model_code"] = self.current_model
        if not self.dm.model_mgr.save_definition(d):
            messagebox.showerror("Error", "Could not save load cell settings")
            return
        self.definition = d
        pushed = self._push_to_plc(d)
        msg = f"Load cell settings saved for {self.current_model}"
        if pushed:
            msg += f"\n{pushed} value(s) written to the PLC"
        messagebox.showinfo("Saved", msg)

    def _push_to_plc(self, d):
        """Write DISPLAY / CHANGE (DIV 10) to the HMI registers - only when
        connected; returns the number of registers written."""
        if not self.dm.connected():
            return 0
        g = d.get("global") or {}
        sent = 0
        for i in range(LC_COUNT):
            for prefix, base in (("display", LC_DISPLAY_BASE),
                                 ("change", LC_CHANGE_BASE)):
                try:
                    val = float(g.get(f"lc{i + 1}_{prefix}", 0) or 0)
                except (TypeError, ValueError):
                    val = 0.0
                raw = int(round(val * LC_DIV)) & 0xFFFF
                if self.dm.write_reg(base + i, raw):
                    sent += 1
                else:
                    logger.warning(f"Load cell write D{base + i} failed")
        return sent

    def _reset(self):
        if self.current_model:
            self.definition = self.dm.model_mgr.get_or_create(
                self.current_model)
            self._render_table()

    # ------------------------------------------------ lifecycle
    def on_show(self):
        pass

    def on_hide(self):
        self._cancel_poll()

    def pack(self, **kwargs):
        self.frame.pack(**kwargs)

    def pack_forget(self):
        self.frame.pack_forget()
