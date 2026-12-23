"""Verify the brake Testing (Auto) and Manual screens: 4 cavity panels,
shared limits strip, bypass hiding, OFF TO ON toggle, developer addresses and
the state-click behaviour, plus General save / Report search smoke."""
import sys
import traceback
import tkinter as tk
import tkinter.messagebox as mb
import tkinter.filedialog as fd

mb.showinfo = lambda *a, **k: None
mb.showwarning = lambda *a, **k: None
mb.showerror = lambda *a, **k: None
mb.askyesno = lambda *a, **k: True
fd.asksaveasfilename = lambda *a, **k: ""
fd.askopenfilename = lambda *a, **k: ""

from main import SCADASystem

app = SCADASystem()
root = app.root
errors = []


def step(name, fn):
    try:
        fn()
        root.update()
        print(f"OK  : {name}", flush=True)
    except Exception as e:
        errors.append(name)
        print(f"FAIL: {name}: {e}", flush=True)
        traceback.print_exc()


def wtexts(widget):
    """All Label texts under a widget tree."""
    out = [widget.cget("text")] if isinstance(widget, tk.Label) else []
    for c in widget.winfo_children():
        out += wtexts(c)
    return out


def strip_texts(s):
    """Texts of the shared limits strip (grid row 1 of the modules frame)."""
    out = []
    for c in s.modules_frame.winfo_children():
        if c.grid_info().get("row") == 1:
            out += wtexts(c)
    return out


step("show login", app._show_login)
step("login", lambda: app._on_login({"id": 1, "username": "admin", "role": "admin",
                                     "full_name": "Administrator", "permissions": {},
                                     "allowed_screens": set()}))

model = "SW-0546G"
step("nav testing", lambda: app._navigate("testing", model))
step("refresh", lambda: app.screen._refresh())


def check_auto_screen():
    s = app.screen
    assert s.brake, "Auto screen must be the brake screen"
    assert not s.manual_mode, "testing = auto mode"
    assert len(s._cav_widgets) == 4, f"cavities: {len(s._cav_widgets)}"
    # brake layout has no illumination / PCB panels
    assert not hasattr(s, "illum_box"), "illum panel on the brake screen"
    assert not hasattr(s, "pcb_box"), "pcb panel on the brake screen"
    # contact switch: 6 rows x 2 directions per cavity
    cw = s._cav_widgets[0]
    assert cw["hdr"].cget("text").startswith("CAVITY 1")
    assert len(cw["cells"]) == 12, f"cells: {len(cw['cells'])}"
    # whole-test lamp exists and is neutral offline
    assert s.test_lamp is not None, "no whole-test lamp"
    assert s.test_lamp.itemcget("c", "fill") == "#3A4150", \
        "test lamp offline must be gray"
    # shared limits strip: one row per direction with the brake rows
    texts = strip_texts(s)
    joined = " | ".join(texts)
    assert "LIMITS (all cavities)" in joined, joined
    assert "ON TO OFF:" in joined and "OFF TO ON:" in joined, joined
    assert "Testing Volt" in joined and "Operating Force" in joined, joined


step("auto brake screen", check_auto_screen)


def check_developer_addresses():
    """Register addresses appear ONLY for the developer role."""
    s = app.screen
    assert s._show_addr is False, "admin must not see addresses"
    mod = s.definition["modules"][0]
    orig = mod.get("status_reg")
    try:
        mod["status_reg"] = 600
        s._show_addr = True
        s._build_brake_modules()
        root.update()
        hdr = s._cav_widgets[0]["hdr"].cget("text")
        assert "[600]" in hdr, f"no header address for developer: {hdr}"
        s._show_addr = False
        s._build_brake_modules()
        root.update()
        hdr = s._cav_widgets[0]["hdr"].cget("text")
        assert "[" not in hdr, f"address visible for admin: {hdr}"
    finally:
        mod["status_reg"] = orig
        s._build_brake_modules()
        root.update()


step("developer addresses", check_developer_addresses)


def check_bypass_hides_cavity():
    """A bypassed cavity is hidden from the Auto screen entirely."""
    s = app.screen
    mod = s.definition["modules"][0]
    orig = mod.get("bypass", False)
    try:
        mod["bypass"] = True
        s._build_brake_modules()
        root.update()
        assert len(s._cav_widgets) == 3, \
            f"bypassed cavity still shown: {len(s._cav_widgets)}"
        assert 0 not in s._cav_widgets, "bypassed cavity still registered"
    finally:
        mod["bypass"] = orig
        s._build_brake_modules()
        root.update()
    assert len(s._cav_widgets) == 4, "cavity not restored after unbypass"


step("bypass hides cavity", check_bypass_hides_cavity)


def check_o2o_toggle():
    """OFF TO ON toggle: OFF -> one direction column per cavity."""
    s = app.screen
    orig = s.definition.get("off_to_on_enabled", True)
    try:
        s.definition["off_to_on_enabled"] = False
        s._build_brake_modules()
        root.update()
        assert len(s._cav_widgets[0]["cells"]) == 6, \
            "OFF TO ON OFF must leave one column"
        texts = strip_texts(s)
        assert not any("OFF TO ON:" in t for t in texts), \
            "OFF TO ON strip row still shown"
    finally:
        s.definition["off_to_on_enabled"] = orig
        s._build_brake_modules()
        root.update()
    assert len(s._cav_widgets[0]["cells"]) == 12, "toggle not restored"


step("OFF TO ON toggle", check_o2o_toggle)


def check_no_scroll():
    s = app.screen

    def find_scrollbars(widget):
        found = []
        for c in widget.winfo_children():
            if "scrollbar" in c.winfo_class().lower():
                found.append(c)
            found += find_scrollbars(c)
        return found

    sbs = find_scrollbars(s.frame)
    assert not sbs, f"scrollbars found: {len(sbs)}"


step("no scrollbars", check_no_scroll)
step("close testing", app._show_menu)
step("nav manual", lambda: app._navigate("manual", model))


def check_manual_screen():
    """Manual = per-cavity servo table (4 cavities, TAG_LIST registers)."""
    from screens.manual_screen import cav_addr
    s = app.screen
    assert s.current_model == model
    assert len(s._edit_vars) == 8, f"edit cells: {len(s._edit_vars)}"
    assert len(s._value_vars) == 16, f"read cells: {len(s._value_vars)}"
    assert len(s._input_lamps) == 4, "input lamps"
    # registers must match TAG_LIST.md
    assert [cav_addr("target_pos", c) for c in range(4)] == \
        [1002, 1017, 1032, 1047], "target position regs"
    assert [cav_addr("auto_speed", c) for c in range(4)] == \
        [1004, 1019, 1034, 1049], "auto speed regs"
    assert [cav_addr("actual_pos", c) for c in range(4)] == \
        [2000, 2006, 2012, 2018], "actual position regs"
    assert [cav_addr("supply", c) for c in range(4)] == [47, 48, 49, 50], \
        "supply regs"
    # offline poll: values "--", lamps neutral, toggles OFF
    s._poll()
    root.update()
    assert s._value_vars[(0, "actual_pos")].get() == "--"
    assert s._input_lamps[0].cget("bg") == "#3A4150"
    # offline commands are refused with a warning, not a crash
    s._toggle("supply", 0, "supply")
    s._pulse("home", 0, "servo home")
    # editable values save to the recipe
    s._edit_vars[(2, "target_pos")].set("7.5")
    s._edit_vars[(2, "auto_speed")].set("321")
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert d["servo"]["2"]["target_pos"] == 7.5, "target not saved"
    assert d["servo"]["2"]["auto_speed"] == 321, "auto speed not saved"
    s._reset()
    assert s._edit_vars[(2, "target_pos")].get() == "7.5", "reload"


step("manual screen: 4-cavity servo table", check_manual_screen)
step("close manual", app._show_menu)
step("nav loadcell", lambda: app._navigate("loadcell", model))


def check_loadcell_screen():
    """Load Cell is its own screen: 5 cells, TAG_LIST registers, save."""
    s = app.screen
    assert len(s._display_vars) == 5, "5 DISPLAY cells"
    assert len(s._change_vars) == 5, "5 CHANGE cells"
    assert len(s._online_lbls) == 5, "5 ONLINE cells"
    txt = " ".join(wtexts(s.frame))
    for hint in ("D170", "D175", "D411", "D410"):
        assert hint in txt, f"load cell register hint {hint} missing"
    s._display_vars[0].set("3.5")
    s._change_vars[4].set("1.25")
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert d["global"]["lc1_display"] == 3.5, "DISPLAY not saved"
    assert d["global"]["lc5_change"] == 1.25, "CHANGE not saved"
    s._reset()
    assert s._display_vars[0].get() == "3.5", "reload"


step("load cell screen: 5 cells, registers, save", check_loadcell_screen)
step("close loadcell", app._show_menu)

step("nav general", lambda: app._navigate("general", model))
step("save params", lambda: app.screen._save())
step("close general", app._show_menu)

step("nav report", lambda: app._navigate("report", model))
step("report search", lambda: (app._show_report(model, "Production Analysis"),
                               root.update()))
step("close report", app._show_menu)

step("logout", app._on_logout)

if errors:
    print(f"\nFAILED: {len(errors)} -> {errors}")
    raise SystemExit(1)
print("\nSCREEN TESTS PASSED")
