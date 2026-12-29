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
        sub["grid_edits"] = {}
        (sub.get("addr_meta") or {}).pop("plcmap.cycle", None)
        for mod in sub.get("modules") or []:
            mod.pop("ok_reg", None)
        app.db.set_config("plc_map_global", _json.dumps(payload))
    for m in all_models():
        d = app.dm.model_mgr.get_or_create(m["model_code"])
        d["custom_map"] = []
        d["grid_edits"] = {}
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
    assert getattr(s, "_tag_tree", None) is not None, "no TAG LIST grid"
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


def tag_grid_like_excel():
    """The TAG LIST grid shows TAG_MASTER.xlsx itself: the same columns,
    grouped by Screen with alternating rows, editable addresses."""
    from screens.settings_screen import SettingsScreen, TAG_MASTER_PATH

    s = app.screen
    tree = s._tag_tree
    assert tree is not None, "no TAG LIST grid"
    heads = [tree.heading(c, "text") for c in tree["columns"]]
    assert heads == ["No.", "Screen", "Tag Name", "Description", "Type",
                     "Data Type", "HMI Register", "Bit", "DIV", "Unit",
                     "RW", "YOUR PLC ADDRESS"], heads
    assert s._grid_path == TAG_MASTER_PATH, "grid must load the workbook"

    rows, _stats = SettingsScreen._read_tag_grid(TAG_MASTER_PATH)
    groups = []
    for r in rows:
        if r["group"] not in groups:
            groups.append(r["group"])
    items = tree.get_children("")
    assert len(items) == len(rows) + len(groups), \
        f"{len(items)} items for {len(rows)} rows + {len(groups)} groups"
    # first band = first Screen of the file, its rows follow
    assert tree.item(items[0], "values")[1] == groups[0], "group header"
    assert "group" in tree.item(items[0], "tags"), "group style"
    tags_of = [tree.item(i, "tags") for i in items]
    assert any("alt" in t for t in tags_of), "alternating row colour"
    assert any("group" not in t for t in tags_of), "data rows present"
    # an Input & Output row is dimmed (it is never imported / saved)
    io_row = next(r for r in s._grid_rows.values() if r.get("io"))
    assert "dim" in tree.item(io_row["iid"], "tags"), "IO row must be dim"

    # double-click editing: the wiring row above follows the grid cell
    ok_row = next(r for r in s._grid_rows.values()
                  if r.get("tag") == "OK_COUNT")
    orig_raw = str(ok_row["addr"])
    orig_ok = s._plc_widgets["plcmap.ok"].get()
    assert orig_raw, "OK_COUNT must carry its file address"
    assert s._set_grid_addr(ok_row, "40210") is True
    assert s._plc_widgets["plcmap.ok"].get() == "209", "wiring row follows"
    assert s._set_grid_addr(ok_row, "not-a-number") is False, "junk rejected"
    assert s._plc_widgets["plcmap.ok"].get() == "209", "junk changes nothing"
    s._set_grid_addr(ok_row, orig_raw)
    s._plc_widgets["plcmap.ok"].set(orig_ok)   # the stored map wins again
    assert ok_row["addr"] == orig_raw, "address restored"


step("TAG LIST grid: rows / columns / edit", tag_grid_like_excel)


def grid_cell_dropdown_edits():
    """Excel-like cell editing: Type / Data Type / RW dropdowns, text cells,
    wiring meta follows, and the edits survive Save + reopen."""
    from screens.settings_screen import SettingsScreen

    s = app.screen
    # the same lists as the workbook's data validation
    assert SettingsScreen.GRID_TYPE_OPTS == ("D", "M", "X", "Y", "PC")
    assert "SCALED INT/UINT" in SettingsScreen.GRID_DTYPE_OPTS
    assert "UINT" in SettingsScreen.GRID_DTYPE_OPTS
    assert "REAL/FLOAT32" in SettingsScreen.GRID_DTYPE_OPTS
    assert SettingsScreen.GRID_RW_OPTS == ("ro", "rw", "pulse")

    cur = next(r for r in s._grid_rows.values()
               if r.get("tag") == "CAV1_ON2OFF_CURRENT")
    fkey = "module.0.state.0.cur_reg"
    orig = {f: str(cur.get(f, "") or "")
            for f in SettingsScreen.GRID_EDIT_FIELDS}
    mw = s._meta_widgets[fkey]
    orig_meta = (mw[0].get(), mw[1].get(), mw[2].get())

    # the in-cell dropdown opens over the cell; Esc leaves it untouched
    ed = s._grid_cell_edit(cur, "dtype", SettingsScreen.GRID_DTYPE_OPTS)
    assert ed is not None, "no cell editor"
    root.update()
    ed.event_generate("<Escape>")
    root.update()
    assert not ed.winfo_exists(), "Esc must close the editor"
    assert cur["dtype"] == orig["dtype"], "Esc changed the cell"

    # Data Type dropdown -> the wiring row's device type follows
    assert s._set_grid_cell(cur, "dtype", "REAL/FLOAT32") is True
    assert cur["dtype"] == "REAL/FLOAT32"
    assert mw[0].get() == "FLOAT", "meta type must follow the dropdown"
    # RW dropdown -> Access follows
    assert s._set_grid_cell(cur, "rw", "rw") is True
    assert mw[1].get() == "EDITABLE", "rw must make the row EDITABLE"
    # DIV text cell -> Decimal Point follows (DIV 100 = 2 places)
    assert s._set_grid_cell(cur, "div", "100") is True
    assert mw[2].get() == "2", "DIV 100 must set dec 2"
    # junk is rejected and changes nothing
    assert s._set_grid_cell(cur, "dtype", "NOPE") is False
    assert s._set_grid_cell(cur, "div", "abc") is False
    assert cur["dtype"] == "REAL/FLOAT32" and cur["div"] == "100"

    # Save stores the cell edits; reopening shows them again
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    edmap = (d.get("grid_edits") or {}).get("CAV1_ON2OFF_CURRENT", {})
    assert edmap.get("dtype") == "REAL/FLOAT32", f"grid_edits {edmap}"
    assert edmap.get("rw") == "rw" and edmap.get("div") == "100", edmap
    s._reset()
    cur2 = next(r for r in s._grid_rows.values()
                if r.get("tag") == "CAV1_ON2OFF_CURRENT")
    assert (cur2["dtype"], cur2["rw"], cur2["div"]) == \
        ("REAL/FLOAT32", "rw", "100"), "cell edits must reload"

    # restore the workbook cells + wiring meta, then save again
    # (re-fetch mw: _reset rebuilt the screen's variables)
    mw = s._meta_widgets[fkey]
    for f in ("dtype", "rw", "div"):
        assert s._set_grid_cell(cur2, f, orig[f]) is True
    mw[0].set(orig_meta[0])
    mw[1].set(orig_meta[1])
    mw[2].set(orig_meta[2])
    s._save()
    s._reset()
    cur3 = next(r for r in s._grid_rows.values()
                if r.get("tag") == "CAV1_ON2OFF_CURRENT")
    assert cur3["dtype"] == orig["dtype"], "dtype must be restored"


step("TAG LIST grid: dropdown cell edits", grid_cell_dropdown_edits)


def grid_tagname_edit():
    """Every cell is editable like Excel - including Tag Name (a rename is
    stored under the workbook name and survives Save + reopen)."""
    s = app.screen
    row = next(r for r in s._grid_rows.values()
               if r.get("tag") == "CAV1_TARGET_POS")
    orig_no, orig_desc = str(row.get("no")), str(row.get("desc"))
    assert s._set_grid_cell(row, "tag", "CAV1 TARGET POS") is False, \
        "spaces must be rejected"
    assert s._set_grid_cell(row, "no", "999") is True, "no edit rejected"
    assert row["no"] == "999", f"no cell {row['no']}"
    assert s._set_grid_cell(row, "tag", "CAV1_TARGET_POS_X") is True, \
        "tag rename rejected"
    assert s._set_grid_cell(row, "desc", "Renamed in test") is True, \
        "desc edit rejected"
    s._save()
    s._reset()
    row2 = next((r for r in s._grid_rows.values()
                 if r.get("tag") == "CAV1_TARGET_POS_X"), None)
    assert row2 is not None, "renamed row missing after reopen"
    assert row2["desc"] == "Renamed in test", "rename must reload"
    # restore the workbook identity, then save again
    assert s._set_grid_cell(row2, "tag", "CAV1_TARGET_POS") is True, \
        "tag restore rejected"
    assert s._set_grid_cell(row2, "no", orig_no) is True, "no restore rejected"
    assert s._set_grid_cell(row2, "desc", orig_desc) is True, \
        "desc restore rejected"
    s._save()
    s._reset()
    assert any(r.get("tag") == "CAV1_TARGET_POS"
               for r in s._grid_rows.values()), "tag must be restored"


step("TAG LIST grid: tag name edit", grid_tagname_edit)

_orig_extra = {}


def custom_rows_add_save_remove():
    from screens.settings_screen import SettingsScreen, TAG_MASTER_PATH
    s = app.screen
    d0 = app.dm.model_mgr.get_or_create(model)
    _orig_extra["addr_meta"] = d0.get("addr_meta")
    _orig_extra["custom_map"] = d0.get("custom_map")
    # add a user-defined address + change a Data Type
    n0 = len(s._custom_rows)
    s._add_custom_row("My Sensor", "500", "FLOAT", "EDITABLE")
    assert len(s._custom_rows) == n0 + 1, "ADD ADDRESS must add a row"
    row = s._custom_rows[-1]
    assert row["no"] == f"U{n0 + 1}", f"row number {row['no']}"
    assert "user" in s._tag_tree.item(row["iid"], "tags"), "user style"
    # FLOAT shows the Decimal Point option and Pts 2 (2 registers)
    assert row["pts"].get() == "2", "FLOAT row must show Pts 2"
    assert row["extra"].get() == "2", "FLOAT default dec"
    # STRING shows the Chars option; 2 chars per data register -> 10 = Pts 5
    s._add_custom_row("My Text", "510", "STRING", "READ ONLY")
    assert s._custom_rows[-1]["extra"].get() == "10", "STRING default chars"
    s._custom_rows[-1]["extra"].set("10")
    assert s._custom_rows[-1]["pts"].get() == "5", "10 chars must be Pts 5"
    # SCALED INT shows the Decimal Point option too
    s._add_custom_row("My Scaled", "520", "SCALED INT", "READ ONLY")
    assert s._custom_rows[-1]["extra"].get() == "2", "SCALED INT default dec"
    s._remove_custom_row(s._custom_rows[-1]["iid"])
    s._remove_custom_row(s._custom_rows[-1]["iid"])
    assert len(s._custom_rows) == n0 + 1, "REMOVE must delete the rows"
    s._meta_widgets["plcmap.cycle"][0].set("SIGNED BIN32")
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    cm = d.get("custom_map", [])
    names = [c["name"] for c in cm]
    assert "My Sensor" in names, f"custom_map starts {names[:5]}"
    me = next(c for c in cm if c["name"] == "My Sensor")
    assert me["addr"] == 500, f"custom row content {me}"
    assert me["type"] == "FLOAT" and me["access"] == "EDITABLE"
    assert me.get("dec") == 2, f"FLOAT decimal point not saved {me}"
    # the TAG LIST grid saves with it: workbook rows yes, the rest no
    assert "CAV1_MAX_TRAVEL" in names, "workbook row must be saved"
    assert "OK_COUNT" not in names, "wiring row must not be duplicated"
    assert len(names) == len(set(names)), "duplicate names in custom_map"
    rows, _stats = SettingsScreen._read_tag_grid(TAG_MASTER_PATH)
    io_tags = {r["tag"] for r in rows if r["io"]}
    assert not (io_tags & set(names)), "Input & Output rows must be skipped"
    no_addr = {r["tag"] for r in rows if not r["addr"]}
    assert not (no_addr & set(names)), "rows without address must be skipped"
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
    s._remove_custom_row(s._custom_rows[0]["iid"])
    assert len(s._custom_rows) == 0, "REMOVE must delete the row"
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert "My Sensor" not in [c["name"] for c in d.get("custom_map", [])], \
        "removed row must not save"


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
    from screens.settings_screen import SettingsScreen, TAG_MASTER_PATH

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
    # the TAG LIST grid mirrors the imported workbook - and nothing else
    assert s._grid_path == path, "grid must be rebuilt from the file"
    assert len(s._grid_rows) == len(body), \
        f"{len(s._grid_rows)} grid rows for {len(body)} file rows"
    assert len(s._custom_rows) == 0, "import must drop the old user rows"
    tgt = next(r for r in s._grid_rows.values()
               if r.get("tag") == "CAV1_TARGET_POS")
    assert tgt["addr"] == "41003", f"raw cell {tgt['addr']}"
    assert (tgt["type"], tgt["dtype"], tgt["rw"]) == ("D", "INT", "rw"), \
        f"columns {tgt['type']} {tgt['dtype']} {tgt['rw']}"
    assert SettingsScreen._wire_addr(tgt["addr"], tgt["type"]) == 1002, \
        "40001+D must decode to a register"
    io_row = next(r for r in s._grid_rows.values() if r.get("tag") == "X10")
    assert io_row["io"], "X10 is an Input & Output row"
    pc_row = next(r for r in s._grid_rows.values()
                  if r.get("tag") == "BATCH_PRESET")
    assert not pc_row["addr"], "PC-only tag carries no address"
    # map rows keep the app's own Data Type / Access
    assert s._meta_widgets["module.0.state.0.cur_reg"][0].get() == "SCALED INT"
    assert s._meta_widgets["plcmap.ok"][1].get() == "EDITABLE"
    # nothing is written until Save
    d = app.dm.model_mgr.get_or_create(model)
    assert d["plc_map"]["ok"] == orig["ok"], "import must not save by itself"
    s._reset()          # back to the stored map
    assert s._plc_widgets["plcmap.ok"].get() == str(orig["ok"]), \
        "reset must undo import"
    assert s._grid_path == TAG_MASTER_PATH, "reset must reload TAG_MASTER"
    leftover = [r["name"].get() for r in s._custom_rows]
    assert not leftover, f"reset must drop imported rows: {leftover[:8]}"


step("import TAG_MASTER.xlsx", import_tag_master)


def export_tags_excel():
    """EXPORT TAGS writes the grid (rows as edited) to
    Desktop\\TAG_MASTER_Export.xlsx with the workbook's columns/dropdowns."""
    import os

    from openpyxl import load_workbook

    s = app.screen
    dest = os.path.join(os.path.expanduser("~"), "Desktop",
                        "TAG_MASTER_Export.xlsx")
    expected = len(s._grid_rows)
    s._export_tags()
    assert os.path.exists(dest), f"export file missing: {dest}"
    try:
        wb = load_workbook(dest)
        ws = wb["TAG LIST"]
        hdr = [c.value for c in ws[1]]
        assert hdr == ["No.", "Screen", "Tag Name", "Description", "Type",
                       "Data Type", "HMI Register", "Bit", "DIV", "Unit",
                       "RW", "YOUR PLC ADDRESS"], hdr
        assert ws.max_row - 1 == expected, \
            f"exported {ws.max_row - 1} rows for {expected} grid rows"
        formulas = {str(dv.formula1) for dv in ws.data_validations.dataValidation}
        assert any("D,M,X,Y,PC" in f for f in formulas), formulas
        assert any("REAL/FLOAT32" in f for f in formulas), formulas
        assert any("ro,rw,pulse" in f for f in formulas), formulas
        # a spot row carries the grid's current cell values
        cur = next(r for r in s._grid_rows.values()
                   if r.get("tag") == "CAV1_ON2OFF_CURRENT")
        found = None
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 3).value == "CAV1_ON2OFF_CURRENT":
                found = (ws.cell(r, 6).value, ws.cell(r, 12).value)
                break
        assert found is not None, "CAV1_ON2OFF_CURRENT missing in export"
        assert found[0] == cur["dtype"], f"dtype {found[0]} vs {cur['dtype']}"
        assert str(found[1]) == str(cur["addr"]), \
            f"addr {found[1]} vs {cur['addr']}"
        wb.close()
    finally:
        if os.path.exists(dest):
            os.remove(dest)


step("export tags excel", export_tags_excel)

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
