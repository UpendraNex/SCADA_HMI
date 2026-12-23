"""Verify the 4-cavity brake switch tester: recipe schema, heal convergence,
Auto screen (contact / resistance rows, OFF TO ON toggle, offline colors),
verdict logic and the BRAKE PLC-map family."""
import copy
import tkinter.messagebox as mb

mb.showinfo = mb.showwarning = mb.showerror = lambda *a, **k: None
mb.askyesno = lambda *a, **k: True

from main import SCADASystem
from models.model_manager import (is_brake_definition, build_brake_definition,
                                  BRAKE_CONTACT_ROWS, BRAKE_RES_ROWS,
                                  BRAKE_STATE_ADDR_FIELDS, RES_TEST_CURRENTS)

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


step("show login", app._show_login)


def login():
    app._on_login({"id": 1, "username": "admin", "role": "admin",
                   "full_name": "Admin", "permissions": {},
                   "allowed_screens": set()})


step("login", login)

BRAKE = "SW-0546G"


def recipe_shape():
    d = app.dm.model_mgr.get_or_create(BRAKE)
    assert is_brake_definition(d), "SW-0546G must be brake shaped"
    assert [m["name"] for m in d["modules"]] == \
        [f"CAVITY {i}" for i in range(1, 5)], "4 cavities"
    assert d["switch_type"] == "contact"
    assert d["off_to_on_enabled"] is True
    assert d["res_test_current"] in RES_TEST_CURRENTS, \
        f"resistance test current must be one of the options: {d['res_test_current']}"
    assert d["plc_map"].get("res_test_current") is None, \
        "resistance test current selection is MAPPING REQUIRED"
    # shared limits + per-cavity offsets exist for both directions
    assert set(d["limits"]) == {"on_to_off", "off_to_on"}
    assert set(d["offsets"]) == {"0", "1", "2", "3"}
    # HMI default addresses: measurements D121+12c / D127+12c
    s0, s1 = d["modules"][0]["states"]
    assert (s0["cur_reg"], s1["cur_reg"]) == (121, 127), "cavity 1 rows"
    assert d["modules"][1]["states"][0]["cur_reg"] == 133, "cavity 2 rows"
    assert [m["coupler_reg"] for m in d["modules"]] == [620, 622, 624, 628]
    assert [m["rst_reg"] for m in d["modules"]] == [210, 211, 212, 213]
    assert d["plc_map"]["prod"] == 602 and d["plc_map"]["ok"] == 604
    # decimals stored for the PLC map Dec. column
    meta = d["addr_meta"]["module.0.state.0.cur_reg"]
    assert meta["dec"] == 2 and meta["type"] == "SCALED INT"


step("recipe shape + HMI defaults", recipe_shape)


def heal_converges():
    mm = app.dm.model_mgr
    d = mm.get_or_create(BRAKE)
    snap = copy.deepcopy(d)
    mm._heal_brake(d)
    assert d == snap, "heal must be a no-op on an already-healed recipe"
    st = d["modules"][0]["states"][0]
    for legacy in ("amp_reg", "volt_reg", "res_reg", "mvd_min", "cur_max"):
        assert legacy not in st, f"legacy key {legacy} on brake state"
    assert st.get("coil") is None, "coil is the None placeholder only"
    mod = d["modules"][0]
    for legacy in ("voltage_offset", "current_offset", "test_cycle"):
        assert legacy not in mod, f"legacy key {legacy} on brake module"
    for f in BRAKE_STATE_ADDR_FIELDS:
        assert f in st, f"missing brake state field {f}"


step("heal converges, no legacy keys", heal_converges)


def auto_screen_build():
    app._navigate("testing", BRAKE)
    s = app.screen
    assert s.brake, "testing screen must take the brake branch"
    assert len(s._cav_widgets) == 4, "4 cavity panels"
    for mi, cw in s._cav_widgets.items():
        assert str(cw["hdr"].cget("text")).startswith(f"CAVITY {mi + 1}")
        # contact + both directions: 6 rows x 2 columns
        assert len(cw["cells"]) == 12, f"cavity {mi} cells {len(cw['cells'])}"
        assert cw["ok"].get() == "--" and cw["ng"].get() == "--", \
            "per-cavity counters show -- while unmapped/offline"
    # row labels of cavity 1
    texts = []

    def walk(w):
        for ch in w.winfo_children():
            if isinstance(ch, tk.Label):
                texts.append(str(ch.cget("text")))
            walk(ch)

    import tkinter as tk
    walk(s.modules_frame)
    for label in ("Testing Volt(V)", "Testing Cur.(A)", "MVD(V)",
                  "Cont. Break Point(mm)", "Operating Force(gF)",
                  "Max Travel(mm)", "On to Off", "Off to On", "Sw Contact"):
        assert label in texts, f"missing row/header {label!r}"
    # shared limits strip below the panels
    assert any("LIMITS (all cavities)" in t for t in texts), \
        "shared limits strip missing"
    # offline: neutral value color, zero shown (drive one refresh directly)
    s._update_states()
    cell = s._cav_widgets[0]["cells"][0]
    assert cell["lbl"].cget("fg") == "#C8D2E0", "offline value must be neutral"
    assert cell["lbl"].cget("text").startswith("0.00")
    # brake-only widgets present, legacy illum/PCB panels absent
    assert getattr(s, "illum_box", None) is None, "no illum panel on brake"
    assert getattr(s, "pcb_box", None) is None, "no PCB panel on brake"
    assert getattr(s, "process_lamp", None) is not None, "PROCESS ON lamp"
    assert getattr(s, "inet_canvas", None) is not None, "Internet lamp"
    assert len(s._cav_counter_vars) == 4, "per-cavity coupler counters"
    assert s.barcode_var is not None, "scanner strip stays"


step("auto screen: 4 cavities + rows + strip", auto_screen_build)


def verdict_logic():
    s = app.screen
    d = s.definition
    orig = copy.deepcopy(d["limits"]), copy.deepcopy(d["offsets"])
    try:
        d["limits"]["on_to_off"]["current"] = {"min": 1.0, "max": 3.0}
        d["offsets"]["0"]["on_to_off"]["current"] = 0.10
        d["offsets"]["1"]["on_to_off"]["current"] = -0.50
        # cavity 1: 1.00 + 0.10 = 1.10 -> inside
        assert s._brake_verdict(0, 0, "current", 1.00) is True
        assert s._brake_verdict(0, 0, "current", 0.50) is False, "below min"
        assert s._brake_verdict(0, 0, "current", 3.50) is False, "above max"
        # cavity 2 offset shifts the window down: 1.60 - 0.50 = 1.10
        assert s._brake_verdict(1, 0, "current", 1.60) is True, \
            "offset applies per cavity"
        assert s._brake_verdict(1, 0, "current", 1.40) is False, \
            "offset shifts the lower bound too"
        # limits not configured -> no verdict
        assert s._brake_verdict(0, 0, "mvd", 1.23) is None
    finally:
        d["limits"], d["offsets"] = orig


step("verdict: MIN <= value + offset <= MAX", verdict_logic)


def resistance_rows():
    s = app.screen
    d = s.definition
    orig = d.get("switch_type")
    try:
        d["switch_type"] = "resistance"
        s._build_brake_modules()
        assert len(s._cav_widgets[0]["cells"]) == 10, \
            "resistance: 5 rows x 2 directions"
        texts = []

        def walk(w):
            for ch in w.winfo_children():
                if isinstance(ch, tk.Label):
                    texts.append(str(ch.cget("text")))
                walk(ch)

        import tkinter as tk
        walk(s._cav_widgets[0]["hdr"].master)
        for label in ("Resist 0(Ohm)", "Resist CP(Ohm)",
                      "Cont. Break Point(mm)", "Operating Force(gF)",
                      "Max Travel(mm)"):
            assert label in texts, f"missing resistance row {label!r}"
        assert not any(t.startswith("Testing Volt") for t in texts), \
            "contact rows must disappear"
    finally:
        d["switch_type"] = orig
        s._build_brake_modules()


step("resistance variant rows", resistance_rows)


def off_to_on_toggle():
    s = app.screen
    d = s.definition
    orig = d.get("off_to_on_enabled")
    try:
        d["off_to_on_enabled"] = False
        s._build_brake_modules()
        assert len(s._cav_widgets[0]["cells"]) == 6, \
            "toggle OFF: one column, 6 rows"
        texts = []

        def walk(w):
            for ch in w.winfo_children():
                if isinstance(ch, tk.Label):
                    texts.append(str(ch.cget("text")))
                walk(ch)

        import tkinter as tk
        walk(s._cav_widgets[0]["hdr"].master)
        assert "Off to On" not in texts, "OFF TO ON column must hide"
        assert "On to Off" in texts
    finally:
        d["off_to_on_enabled"] = orig
        s._build_brake_modules()


step("OFF TO ON toggle hides the column", off_to_on_toggle)


def plcmap_brake_family():
    app._navigate("plcmap", BRAKE)
    s = app.screen
    assert s._map_family == "brake", "546 map is always the brake map"
    assert "BRAKE" in s.model_name_var.get().upper()
    w = s._plc_widgets
    for k in ("plcmap.process", "plcmap.max_travel", "plcmap.max_travel_set",
              "plcmap.rst_batch_set", "module.0.ok_reg", "module.0.ng_reg",
              "module.0.coupler_reg", "module.0.rst_reg", "module.0.input_x",
              "module.0.state.0.testvolt_reg", "module.3.state.1.res_contact_reg"):
        assert k in w, f"brake map row {k} missing"
    # a legacy row must NOT be rendered on the brake map
    assert "module.0.state.0.coil" not in w, "legacy coil row on brake map"
    assert "plcmap.illum_amp" not in w, "legacy illum row on brake map"
    # saving the map pushes it into every brake recipe
    prod_before = app.dm.model_mgr.get_or_create(BRAKE)["plc_map"].get("prod")
    s._save()
    d = app.dm.model_mgr.get_or_create(BRAKE)
    assert d["plc_map"].get("prod") == int(w["plcmap.prod"].get()), \
        "brake save must push into brake recipes"
    assert prod_before == d["plc_map"].get("prod"), "prod address changed"


step("PLC map: brake family + family-scoped save", plcmap_brake_family)


step("back to menu", app._show_menu)
step("logout", app._on_logout)

if errors:
    print(f"\nFAILED: {len(errors)} -> {errors}")
    raise SystemExit(1)
print("\nBRAKE SCREEN TESTS PASSED")
