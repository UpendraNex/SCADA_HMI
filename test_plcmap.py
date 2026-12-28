"""Verify the brake PLC Address Mapping screen: brake-only rows, common map
store, save/restore, type + access columns, custom rows, role access."""
import json as _json
import sys
import tkinter.messagebox as mb

mb.showinfo = mb.showwarning = mb.showerror = lambda *a, **k: None
mb.askyesno = lambda *a, **k: True

from main import SCADASystem
from models.model_manager import is_brake_definition

app = SCADASystem()
root = app.root
errors = []


def all_models():
    """Every recipe of this 546-only project (all brake recipes)."""
    return [m for m in app.auth.get_all_models()
            if is_brake_definition(app.dm.model_mgr.get_or_create(
                m["model_code"]))]


def step(name, fn):
    try:
        fn()
        root.update()
        print(f"OK  : {name}", flush=True)
    except Exception as e:
        errors.append(name)
        print(f"FAIL: {name}: {e}", flush=True)


step("show login", app._show_login)
step("login", lambda: app._on_login({"id": 1, "username": "admin", "role": "admin",
                                     "full_name": "Admin", "permissions": {},
                                     "allowed_screens": set()}))

model = "SW-0546G"


def clean_map_store():
    """Remove leftovers of earlier failed runs from the common map store
    and the recipes so this suite is repeatable."""
    raw = app.db.get_config("plc_map_global")
    payload = _json.loads(raw) if raw else {}
    sub = payload.get("brake")
    if isinstance(sub, dict):
        sub["custom_map"] = []
        (sub.get("addr_meta") or {}).pop("plcmap.cycle", None)
        for mod in sub.get("modules") or []:
            mod.pop("ok_reg", None)
        app.db.set_config("plc_map_global", _json.dumps(payload))
    for m in all_models():
        d = app.dm.model_mgr.get_or_create(m["model_code"])
        d["custom_map"] = []
        (d.get("addr_meta") or {}).pop("plcmap.cycle", None)
        d["modules"][0].pop("ok_reg", None)
        app.dm.model_mgr.save_definition(d)


step("clean map leftovers", clean_map_store)


def open_plcmap():
    app._navigate("plcmap", model)
    s = app.screen
    assert s.mode == "plcmap", "mode not plcmap"
    assert hasattr(s, "_plc_widgets"), "no _plc_widgets"
    assert len(s._plc_widgets) > 10, f"only {len(s._plc_widgets)} mapping fields"
    # 546-only: no machine-family switch any more
    assert not hasattr(s, "_family_var"), "family combobox must be gone"
    assert s._map_family == "brake", "map must be the brake map"
    assert len(s.definition.get("modules", [])) == 4, "map needs 4 cavities"


step("open plcmap", open_plcmap)


def check_fields():
    s = app.screen
    w = s._plc_widgets
    # the mapping is COMMON - no recipe panel on this screen
    assert not s.right_panel.winfo_ismapped(), \
        "recipe panel must be hidden on the common PLC map"
    assert "BRAKE" in s.model_name_var.get().upper(), \
        "map title must show it is the brake map"
    # brake global registers present
    for key in ("plcmap.result", "plcmap.ok", "plcmap.ng", "plcmap.prod",
                "plcmap.target", "plcmap.batch", "plcmap.coupler",
                "plcmap.cycle", "plcmap.process", "plcmap.max_travel",
                "plcmap.max_travel_set", "plcmap.rst_batch_set"):
        assert key in w, f"missing {key}"
    # legacy global registers are gone
    for key in ("plcmap.recipe_no", "plcmap.msg", "plcmap.illum_amp",
                "plcmap.illum_volt", "plcmap.illum_status",
                "plcmap.pcb_volt", "plcmap.pcb_status"):
        assert key not in w, f"legacy row {key} on the brake map"
    # per-module + per-state brake rows
    for key in ("module.0.status_reg", "module.0.ok_reg", "module.0.ng_reg",
                "module.0.coupler_reg", "module.0.rst_reg", "module.0.input_x",
                "module.0.state.0.testvolt_reg", "module.0.state.0.cur_reg",
                "module.0.state.0.mvd_reg", "module.0.state.0.contpt_reg",
                "module.0.state.0.opforce_reg",
                "module.0.state.0.res_zero_reg",
                "module.0.state.0.res_contact_reg"):
        assert key in w, f"missing {key}"
    # values pre-filled from the definition (HMI defaults)
    d = s.definition
    st0 = d["modules"][0]["states"][0]
    assert w["module.0.state.0.cur_reg"].get() == str(st0["cur_reg"]) == "121"
    assert w["module.0.state.0.mvd_reg"].get() == "122"
    assert w["module.0.state.0.testvolt_reg"].get() == "", \
        "Testing Volt has no known address yet (MAPPING REQUIRED)"
    assert w["module.0.coupler_reg"].get() == "620"
    assert w["module.0.rst_reg"].get() == "210"
    assert w["plcmap.max_travel"].get() == "60"
    assert w["plcmap.rst_batch_set"].get() == "205"


step("field content", check_fields)

orig = {}


def save_new_map():
    # remember the real values so the test can restore them afterwards
    d0 = app.dm.model_mgr.get_or_create(model)
    orig["ok"] = d0["plc_map"]["ok"]
    orig["ng"] = d0["plc_map"]["ng"]
    orig["ok_reg"] = d0["modules"][0].get("ok_reg")
    w = app.screen._plc_widgets
    w["plcmap.ok"].set("10")
    w["plcmap.ng"].set("11")
    w["module.0.ok_reg"].set("700")
    app.screen._save()


step("save mapping", save_new_map)


def verify_saved():
    d = app.dm.model_mgr.get_or_create(model)
    assert d["plc_map"]["ok"] == 10, f"ok reg {d['plc_map']['ok']}"
    assert d["plc_map"]["ng"] == 11, f"ng reg {d['plc_map']['ng']}"
    assert d["modules"][0]["ok_reg"] == 700, "cavity OK reg not saved"
    # reload UI reflects it
    app.screen._reset()
    assert app.screen._plc_widgets["plcmap.ok"].get() == "10"


step("verify saved", verify_saved)


def check_global_common_map():
    # the map is stored GLOBALLY - one brake map for all recipes
    raw = app.db.get_config("plc_map_global")
    assert raw, "global PLC map must be stored in app_config"
    payload = _json.loads(raw)
    assert "brake" in payload, "brake map must live under payload['brake']"
    assert payload["brake"]["plc_map"]["ok"] == 10, \
        "global store must hold saved value"
    # ...and pushed into EVERY brake recipe
    for m in all_models():
        code = m["model_code"]
        d = app.dm.model_mgr.get_or_create(code)
        assert d["plc_map"]["ok"] == 10, \
            f"{code} did not receive the common map"


step("common map: global store + all recipes", check_global_common_map)


def bad_input_rejected():
    app.screen._plc_widgets["plcmap.ok"].set("abc")
    app.screen._save()  # should warn, not save
    d = app.dm.model_mgr.get_or_create(model)
    assert d["plc_map"]["ok"] == 10, "bad input was saved!"
    app.screen._plc_widgets["plcmap.ok"].set("10")


step("reject bad input", bad_input_rejected)


def restore_original_map():
    w = app.screen._plc_widgets
    w["plcmap.ok"].set(str(orig["ok"]))
    w["plcmap.ng"].set(str(orig["ng"]))
    w["module.0.ok_reg"].set("" if orig["ok_reg"] is None
                            else str(orig["ok_reg"]))
    # an empty address field is skipped by _save - clear the test value from
    # the screen definition so it is not pushed back
    if orig["ok_reg"] is None:
        app.screen.definition["modules"][0].pop("ok_reg", None)
    app.screen._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert d["plc_map"]["ok"] == orig["ok"], "restore of ok reg failed"
    assert d["plc_map"]["ng"] == orig["ng"], "restore of ng reg failed"
    if orig["ok_reg"] is None:
        # _save only copies mapped fields - drop the test value everywhere
        for m in all_models():
            dd = app.dm.model_mgr.get_or_create(m["model_code"])
            dd["modules"][0].pop("ok_reg", None)
            app.dm.model_mgr.save_definition(dd)
        payload = _json.loads(app.db.get_config("plc_map_global"))
        payload["brake"]["modules"][0].pop("ok_reg", None)
        app.db.set_config("plc_map_global", _json.dumps(payload))
    d = app.dm.model_mgr.get_or_create(model)
    assert d["modules"][0].get("ok_reg") == orig["ok_reg"], \
        "restore of cavity OK reg failed"


step("restore original map", restore_original_map)


def check_type_access_columns():
    from screens.settings_screen import TYPE_OPTS, GLOBAL_TYPES
    s = app.screen
    m = s._meta_widgets
    assert set(m) == set(s._plc_widgets), "every address needs Type/Access"
    # every row uses one of the new device types
    for k, mw in m.items():
        assert mw[0].get() in TYPE_OPTS, f"{k}: bad type {mw[0].get()}"
    # brake defaults
    assert GLOBAL_TYPES["max_travel"] == ("SCALED INT", "READ ONLY")
    assert GLOBAL_TYPES["max_travel_set"] == ("SCALED INT", "EDITABLE")
    assert GLOBAL_TYPES["rst_batch_set"] == ("MEMORY BIT", "EDITABLE")
    assert m["plcmap.result"][0].get() == "SIGNED BIN16"
    assert m["plcmap.result"][1].get() == "EDITABLE", "result must be editable"
    assert m["module.0.state.0.cur_reg"][0].get() == "SCALED INT", \
        "measured rows are scaled ints"
    # SCALED INT occupies 1 register -> Pts 1, with a Decimal Point option
    assert m["module.0.state.0.cur_reg"][4].get() == "1", \
        "SCALED INT must show Pts 1"
    assert m["module.0.state.0.cur_reg"][2].get() == "2", \
        "current decimal point must default to 2"


step("type + access columns", check_type_access_columns)

_orig_extra = {}


def custom_rows_add_save_remove():
    s = app.screen
    d0 = app.dm.model_mgr.get_or_create(model)
    _orig_extra["addr_meta"] = d0.get("addr_meta")
    _orig_extra["custom_map"] = d0.get("custom_map")
    # add a user-defined address + change a Data Type
    n0 = len(s._custom_rows)
    s._add_custom_row("My Sensor", "500", "FLOAT", "EDITABLE")
    assert len(s._custom_rows) == n0 + 1, "ADD ADDRESS must add a row"
    # FLOAT shows the Decimal Point option and Pts 2 (2 registers)
    assert s._custom_rows[-1]["pts"].get() == "2", "FLOAT row must show Pts 2"
    assert s._custom_rows[-1]["extra"].get() == "2", "FLOAT default dec"
    # STRING shows the Chars option; 2 chars per data register -> 10 = Pts 5
    s._add_custom_row("My Text", "510", "STRING", "READ ONLY")
    assert s._custom_rows[-1]["extra"].get() == "10", "STRING default chars"
    s._custom_rows[-1]["extra"].set("10")
    assert s._custom_rows[-1]["pts"].get() == "5", "10 chars must be Pts 5"
    # SCALED INT shows the Decimal Point option too
    s._add_custom_row("My Scaled", "520", "SCALED INT", "READ ONLY")
    assert s._custom_rows[-1]["extra"].get() == "2", "SCALED INT default dec"
    s._remove_custom_row(s._custom_rows[-1]["frame"])
    s._remove_custom_row(s._custom_rows[-1]["frame"])
    assert len(s._custom_rows) == n0 + 1, "REMOVE must delete the rows"
    s._meta_widgets["plcmap.cycle"][0].set("SIGNED BIN32")
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    cm = d.get("custom_map", [])
    assert len(cm) == 1, f"custom_map {cm}"
    assert cm[0]["name"] == "My Sensor" and cm[0]["addr"] == 500, \
        f"custom row content {cm[0]}"
    assert cm[0]["type"] == "FLOAT" and cm[0]["access"] == "EDITABLE"
    assert cm[0].get("dec") == 2, f"FLOAT decimal point not saved {cm[0]}"
    assert d["addr_meta"]["plcmap.cycle"]["type"] == "SIGNED BIN32", \
        "type not saved"
    # reload -> the saved row comes back with its options
    s._reset()
    assert len(s._custom_rows) == 1, "saved custom row must reload"
    assert s._custom_rows[0]["name"].get() == "My Sensor"
    assert s._custom_rows[0]["typ"].get() == "FLOAT"
    assert s._custom_rows[0]["extra"].get() == "2", "dec must reload"
    assert s._custom_rows[0]["pts"].get() == "2", "Pts must reload"
    # remove it
    s._remove_custom_row(s._custom_rows[0]["frame"])
    assert len(s._custom_rows) == 0, "REMOVE must delete the row"
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert d.get("custom_map") == [], "removed row must not save"


step("custom rows: add / save / reload / remove", custom_rows_add_save_remove)


def restore_extra():
    d = app.dm.model_mgr.get_or_create(model)
    if _orig_extra["addr_meta"] is None:
        d.pop("addr_meta", None)
    else:
        d["addr_meta"] = _orig_extra["addr_meta"]
    if _orig_extra["custom_map"] is None:
        d.pop("custom_map", None)
    else:
        d["custom_map"] = _orig_extra["custom_map"]
    app.dm.model_mgr.save_definition(d)
    app.screen._reset()


step("restore addr_meta / custom_map", restore_extra)


def import_tag_master():
    """IMPORT TAG MASTER: the editable TAG_MASTER.xlsx replaces the map."""
    import os
    import tempfile
    from openpyxl import Workbook
    from screens.settings_screen import SettingsScreen

    # --- address decoding of the file's YOUR PLC ADDRESS column
    assert SettingsScreen._wire_addr(40221, "D") == 220, "40001+D register"
    assert SettingsScreen._wire_addr(8403, "M") == 210, "8193+M coil"
    assert SettingsScreen._wire_addr(14193, "X") == 6000, "M6000 coil"
    assert SettingsScreen._wire_addr(10014, "X") == 13, "10001+X octal point"
    assert SettingsScreen._wire_addr("abc", "D") is None, "junk cell"

    hdr = ["No.", "Screen", "Tag Name", "Description", "Type", "Data Type",
           "HMI Register", "Bit", "DIV", "Unit", "RW", "YOUR PLC ADDRESS"]
    body = [
        ("Testing (Auto)", "OK_COUNT", "D", "UINT", 1, "rw", 40209),
        ("Testing (Auto)", "RESULT", "D", "INT", 1, "rw", 40403),
        ("Testing (Auto)", "CAV1_ON2OFF_CURRENT", "D", "Scaled INT/UINT",
         10, "ro", 40221),
        ("Testing (Auto)", "CAV1_INPUT", "X", "BOOL", 1, "ro", 14193),
        ("Testing (Auto)", "CAV1_COUNT_RESET", "M", "BOOL", 1, "pulse",
         8403),
        ("Manual", "CAV1_TARGET_POS", "D", "INT", 1, "rw", 41003),
        ("Input & Output", "X10", "X", "BOOL", 1, "ro", 47901),
        ("Recipe (PC)", "BATCH_PRESET", "PC", "INT", 1, "rw", None),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "TAG LIST"
    ws.append(hdr)
    for i, (scr, tag, typ, dtype, div, rw, addr) in enumerate(body, 1):
        ws.append([i, scr, tag, "", typ, dtype, "", "", div, "", rw, addr])
    path = os.path.join(tempfile.gettempdir(), "_tag_master_test.xlsx")
    wb.save(path)

    s = app.screen
    stats = s._apply_tag_master(path, notify=False)
    os.remove(path)
    assert stats, "import returned no stats"
    assert stats["io"] == 1 and stats["no_addr"] == 1 and stats["bad"] == 0, \
        f"skip counters {stats}"

    w = s._plc_widgets
    # map rows filled from the file
    assert w["plcmap.ok"].get() == "208", f"ok reg {w['plcmap.ok'].get()}"
    assert w["plcmap.result"].get() == "402"
    assert w["module.0.state.0.cur_reg"].get() == "220", "measurement reg"
    assert w["module.0.rst_reg"].get() == "210", "reset coil"
    # input_x stores the X POINT index, not the M6000 coil number
    assert w["module.0.input_x"].get() == "0", "X point index"
    # rows the file does not cover are cleared (old mapping removed)
    assert w["plcmap.cycle"].get() == "", "old address must be removed"
    assert w["module.1.state.1.opforce_reg"].get() == "", "old addr removed"
    # every other addressed tag becomes a user defined row
    names = [r["name"].get() for r in s._custom_rows]
    assert names == ["CAV1_TARGET_POS"], f"custom rows {names}"
    row = s._custom_rows[0]
    assert row["addr"].get() == "1002", "40001+D must be decoded"
    assert row["typ"].get() == "SIGNED BIN16" and row["acc"].get() == "EDITABLE"
    # map rows keep the app's own Data Type / Access
    assert s._meta_widgets["module.0.state.0.cur_reg"][0].get() == "SCALED INT"
    assert s._meta_widgets["plcmap.ok"][1].get() == "EDITABLE"
    # nothing is written until Save
    d = app.dm.model_mgr.get_or_create(model)
    assert d["plc_map"]["ok"] == orig["ok"], "import must not save by itself"
    s._reset()          # back to the stored map
    assert s._plc_widgets["plcmap.ok"].get() == str(orig["ok"]), \
        "reset must undo import"
    assert len(s._custom_rows) == 0, "reset must drop imported rows"


step("import TAG_MASTER.xlsx", import_tag_master)

step("back to menu", app._show_menu)


def role_access_has_plcmap():
    ra = app.auth.get_role_access("admin")
    assert ra.get("plcmap") in (1, True), "admin lacks plcmap access"


step("role access migration", role_access_has_plcmap)

step("logout", app._on_logout)

print(flush=True)
if errors:
    print(f"FAILED: {len(errors)} -> {errors}", flush=True)
    sys.exit(1)
print("PLC MAPPING TESTS PASSED", flush=True)
root.destroy()
