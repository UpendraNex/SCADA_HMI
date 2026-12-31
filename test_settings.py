"""Verify the brake SETTINGS screen: the four tab pages (TEST LIMITS /
OFFSET & BYPASS / GENERAL / RECIPE & COUNTERS), switch type + OFF TO ON
toggles, Save round-trip, recipe numbers and Excel export/import."""
import os
import tkinter.messagebox as mb
import tkinter.filedialog as fd

mb.showinfo = mb.showwarning = mb.showerror = lambda *a, **k: None
mb.askyesno = lambda *a, **k: True
fd.asksaveasfilename = lambda *a, **k: os.path.join(os.environ.get("TEMP", "."), "test_recipes.xlsx")
fd.askopenfilename = lambda *a, **k: os.path.join(os.environ.get("TEMP", "."), "test_recipes.xlsx")

from main import SCADASystem
from models.model_manager import is_brake_definition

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
        import traceback
        traceback.print_exc()


def all_descendants(w):
    out = []
    for c in w.winfo_children():
        out.append(c)
        out += all_descendants(c)
    return out


def texts_in(w):
    out = []
    for c in all_descendants(w):
        try:
            out.append(str(c.cget("text")))
        except Exception:
            pass
    return out


step("show login", app._show_login)
step("login", lambda: app._on_login({"id": 1, "username": "admin", "role": "admin",
                                     "full_name": "Admin", "permissions": {},
                                     "allowed_screens": set()}))

model = "SW-0546G"
step("nav general", lambda: app._navigate("general", model))


def drop_code(code):
    """Remove a leftover test recipe (earlier failed run) completely."""
    if any(m["model_code"] == code for m in app.auth.get_all_models()):
        app.db.delete_model_definition(code)
        app.dm.model_mgr._defs.pop(code, None)
        app.auth.delete_model(code)


step("cleanup leftovers", lambda: [drop_code(c)
                                   for c in ("SW-TEST1", "SW-TEMP")])


def check_top_row():
    s = app.screen
    assert set(s._tab_btns) == {"limits", "offsets", "general", "recipe"}, \
        f"tab buttons: {list(s._tab_btns)}"
    assert s._settings_tab == "limits", "default tab"
    assert s.tab_host.winfo_children(), "tab content not rendered"
    assert s._stype_var.get() == "contact", "switch type not loaded"
    assert s._o2o_var.get() is True, "OFF TO ON toggle not loaded"
    # recipe list holds the seeded model
    assert s.model_list.size() >= 1


step("top row + tab bar", check_top_row)


def check_tab_limits():
    s = app.screen
    s._select_tab("limits")
    fv = s._field_vars
    for p in ("current", "mvd", "cont_point", "op_force", "testvolt"):
        assert f"limits.on_to_off.{p}.min" in fv, f"no {p} min"
        assert f"limits.on_to_off.{p}.max" in fv, f"no {p} max"
        assert f"limits.off_to_on.{p}.min" in fv, f"no off2on {p} min"
    txt = " ".join(texts_in(s.tab_host))
    assert "D215 / D222" in txt, "current register hint missing"
    assert "PC only" in txt, "no PC-only hint (Testing Volt)"
    # contact switch limits: the resistance params are NOT shown
    assert "limits.on_to_off.res_zero.min" not in fv, "res row on contact"
    # resistance test current selector (contact switch only): 5 options,
    # written as a 1-5 code to a register that still has to be mapped
    assert "res_test_current" in fv, "resistance test current selector missing"
    for v in ("0.5A", "2A", "2.5A", "3.5A", "4.5A"):
        assert v in txt, f"option {v} missing"
    assert "code 1-5" in txt, "code-mapping hint missing"


step("tab: TEST LIMITS", check_tab_limits)


def check_switch_type_rows():
    s = app.screen
    # switch to resistance -> rows become Resist 0 / Resist CP
    s._stype_var.set("resistance")
    s._on_switch_type()
    root.update()
    fv = s._field_vars
    assert "limits.on_to_off.res_zero.min" in fv, "no resist 0 row"
    assert "limits.on_to_off.res_contact.max" in fv, "no resist CP row"
    assert "limits.on_to_off.current.min" not in fv, "current row on resistance"
    assert "res_test_current" not in fv, \
        "test current selector is contact only"
    txt = " ".join(texts_in(s.tab_host))
    assert "PC only" in txt, "resistance limits must be PC only"
    # back to contact
    s._stype_var.set("contact")
    s._on_switch_type()
    root.update()
    assert "limits.on_to_off.current.min" in s._field_vars


step("switch type swaps the limit rows", check_switch_type_rows)


def check_tab_offsets():
    s = app.screen
    s._select_tab("offsets")
    fv = s._field_vars
    for mi in range(4):
        assert f"offsets.{mi}.on_to_off.current" in fv, f"cav{mi} offset"
        assert f"offsets.{mi}.off_to_on.op_force" in fv, f"cav{mi} off2on offset"
        assert f"module.{mi}.bypass" in fv, f"cav{mi} bypass"
        assert f"module.{mi}.pid_bypass" in fv, f"cav{mi} PID bypass"
    assert "bypass.air_pressure" in fv, "air pressure bypass missing"
    assert "bypass.printer" in fv, "printer bypass missing"
    assert "bypass.scanner" in fv, "scanner bypass missing"
    txt = " ".join(texts_in(s.tab_host))
    assert "D362" in txt, "CAV1 ON TO OFF offset register hint missing"
    assert "D330.b10" in txt, "air pressure bypass hint missing"


step("tab: OFFSET & BYPASS", check_tab_offsets)


def check_tab_general():
    s = app.screen
    s._select_tab("general")
    fv = s._field_vars
    for k in ("home_pos", "home_speed", "max_pos", "test_speed",
              "force_chk_pos", "max_travel_set", "test_voltage",
              "batch_time", "batch_set"):
        assert f"global.{k}" in fv, f"general field {k} missing"
    # load cell calibration moved to its own tab
    assert "global.lc1_display" not in fv, "load cells must leave GENERAL"
    txt = " ".join(texts_in(s.tab_host))
    for hint in ("D333", "D570", "D402", "M205"):
        assert hint in txt, f"register hint {hint} missing"


step("tab: GENERAL", check_tab_general)


def check_tab_recipe():
    s = app.screen
    s._select_tab("recipe")
    # counters moved to the selection screen - the Recipe tab keeps only
    # barcode/printer details + model info
    assert not getattr(s, "_counter_widgets", None), \
        "counters panel must leave the Settings Recipe tab"
    assert "printer.qr_part" in s._field_vars, "printer field missing"
    assert "info.model_name" in s._field_vars, "model info missing"
    assert "info.barcode_type" in s._field_vars, "barcode type missing"
    # per-cavity counters resolve the module registers
    assert s._counter_plc_addr("coupler_1") == 620, "coupler 1 address"
    assert s._counter_plc_addr("coupler_4") == 628, "coupler 4 address"
    assert s._counter_plc_addr("target") == 402, "target address"

    # the standalone Counters screen (from Screen Selection) has the panel
    app._navigate("counters", model)
    root.update()
    cs = app.screen
    assert cs.mode == "counters", "counters mode screen expected"
    assert app.dm.active_screen == "counters", "counters screen active"
    assert app.dm._screen_no_pending == (10, 6), \
        "counters must announce screen number 6 to D10"
    cw = getattr(cs, "_counter_widgets", {})
    for cid in ("prod", "batch", "coupler_1", "coupler_2", "coupler_3",
                "coupler_4", "ok_1", "ng_1", "ok_2", "ng_2", "ok_3", "ng_3",
                "ok_4", "ng_4", "target", "line_speed"):
        assert f"{cid}_value" in cw, f"counter {cid} missing on counters screen"
    for cid in ("batch", "coupler_1", "coupler_4"):
        assert f"{cid}_preset" in cw, f"counter {cid} preset missing"
    # back to General Settings for the following steps
    app._navigate("general", model)
    root.update()


step("tab: RECIPE + counters screen", check_tab_recipe)


def check_save_roundtrip():
    s = app.screen
    before_ap = bool(app.dm.model_mgr.get_or_create(model)
                     ["bypasses"].get("air_pressure"))
    s._select_tab("limits")
    s._field_vars["limits.on_to_off.current.min"].set("1.55")
    s._field_vars["limits.off_to_on.op_force.max"].set("250")
    s._field_vars["res_test_current"].set("2.5")
    s._select_tab("offsets")
    s._field_vars["offsets.0.off_to_on.mvd"].set("0.25")
    s._toggle_bypass("bypass.air_pressure")   # flips the stored value
    s._select_tab("general")
    s._field_vars["global.home_pos"].set("12.34")
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert d["limits"]["on_to_off"]["current"]["min"] == 1.55, \
        f"limit: {d['limits']['on_to_off']['current']}"
    assert d["limits"]["off_to_on"]["op_force"]["max"] == 250
    assert d["res_test_current"] == 2.5, "resistance test current not saved"
    assert d["offsets"]["0"]["off_to_on"]["mvd"] == 0.25, "offset not saved"
    assert bool(d["bypasses"].get("air_pressure")) is not before_ap, \
        "air bypass not saved"
    hp = d["global"]["home_pos"]
    assert hp == 12.34 and isinstance(hp, float), \
        f"home_pos must stay a float with decimals: {hp!r}"
    # reload shows the stored values again
    s._load_model(model)
    assert s._field_vars["global.home_pos"].get() == "12.34"
    # restore the bypass value
    if bool(app.dm.model_mgr.get_or_create(model)
            ["bypasses"].get("air_pressure")) is not before_ap:
        s._select_tab("offsets")
        s._toggle_bypass("bypass.air_pressure")
        s._save()


step("save round-trip (limits, offsets, bypass, float pos)",
     check_save_roundtrip)


def check_switch_type_save():
    s = app.screen
    s._stype_var.set("resistance")
    s._toggle_o2o()          # ON -> OFF
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert d["switch_type"] == "resistance", "switch type not saved"
    assert d["off_to_on_enabled"] is False, "OFF TO ON toggle not saved"
    s._load_model(model)
    assert s._stype_var.get() == "resistance", "switch type not reloaded"
    assert s._o2o_btn.cget("text") == "OFF", "toggle button not reloaded"
    # restore
    s._stype_var.set("contact")
    s._on_switch_type()
    s._toggle_o2o()
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    assert d["switch_type"] == "contact" and d["off_to_on_enabled"] is True


step("switch type + OFF TO ON save/reload", check_switch_type_save)


def check_recipe_numbers():
    """Recipe numbers are unique - user assigned or auto by the software."""
    s = app.screen
    temp = "SW-TEMP"
    if len(s._all_codes()) < 2:
        # a second recipe is needed to prove the duplicate check
        from models.model_manager import build_brake_definition
        app.auth.create_model(temp, temp, "")
        app.dm.model_mgr.save_definition(build_brake_definition(temp, temp))
        s._reload_code_list(select=model)
    # deterministic start: renumber every recipe 1..N
    codes = s._all_codes()
    for i, c in enumerate(codes, start=1):
        dd = app.dm.model_mgr.get_or_create(c)
        dd["recipe_no"] = i
        app.dm.model_mgr.save_definition(dd)
    nos = {i: c for i, c in enumerate(codes, start=1)}
    s._load_model(model)
    orig = app.dm.model_mgr.get_or_create(model)["recipe_no"]
    assert s._recipe_no_var.get() == str(orig), "recipe number not shown"
    taken, taken_code = next((n, c) for n, c in nos.items() if c != model)
    fresh = max(nos) + 1
    # user assigns a unique number
    s._recipe_no_var.set(str(fresh))
    s._save()
    assert app.dm.model_mgr.get_or_create(model)["recipe_no"] == fresh, \
        "user recipe number not saved"
    # a number already used by another recipe is rejected
    s._recipe_no_var.set(str(taken))
    s._save()
    assert app.dm.model_mgr.get_or_create(model)["recipe_no"] == fresh, \
        f"duplicate recipe number ({taken} = {taken_code}) accepted"
    # blank -> the software auto-assigns a free number
    s._recipe_no_var.set("")
    s._save()
    auto = app.dm.model_mgr.get_or_create(model)["recipe_no"]
    assert auto >= 1 and auto not in (fresh, taken), \
        f"auto-assigned number bad: {auto}"
    assert s._recipe_no_var.get() == str(auto), "field not refreshed (auto)"
    # restore the original number
    s._recipe_no_var.set(str(orig))
    s._save()
    assert app.dm.model_mgr.get_or_create(model)["recipe_no"] == orig
    drop_code(temp)
    print(f"    {len(nos)} recipes: unique numbers, user/auto/reject OK",
          flush=True)


step("recipe numbers unique", check_recipe_numbers)


def check_new_recipe():
    import tkinter as tk
    s = app.screen
    before = len(s._all_codes())
    s._new_recipe()
    root.update()
    dlgs = [w for w in all_descendants(root)
            if isinstance(w, tk.Toplevel) and w.title() == "New Recipe"]
    assert dlgs, "New Recipe dialog did not open"
    dg = dlgs[0]
    ents = [w for w in all_descendants(dg) if isinstance(w, tk.Entry)]
    assert len(ents) >= 2, f"dialog form missing (only {len(ents)} entries)"
    ents[0].delete(0, "end")
    ents[0].insert(0, "SW-TEST1")
    ents[1].delete(0, "end")
    ents[1].insert(0, "Test Recipe 1")
    creates = [w for w in all_descendants(dg)
               if isinstance(w, tk.Button) and w.cget("text") == "Create"]
    assert creates, "Create button missing"
    creates[0].invoke()
    root.update()
    after = s._all_codes()
    assert "SW-TEST1" in after, "new recipe not in list"
    assert len(after) == before + 1, "count did not grow"
    s._load_model("SW-TEST1")
    assert s.current_model == "SW-TEST1"
    d = s.definition
    assert is_brake_definition(d), "new recipe must be a brake recipe"
    assert len(d.get("modules", [])) == 4, "new recipe must have 4 cavities"
    assert s.tab_host.winfo_children(), "tab content not rendered"
    print("    dialog-created recipe OK (4 cavities, brake)", flush=True)


step("new recipe", check_new_recipe)


def check_click_switch():
    """Single click on another Data Record must load it and render the tabs."""
    s = app.screen
    codes = s._all_codes()
    target = next(c for c in codes if c != s.current_model)
    idx = list(s.model_list.get(0, "end")).index(target)
    s.model_list.selection_clear(0, "end")
    s.model_list.selection_set(idx)
    s._on_model_select()
    root.update()
    assert s.current_model == target, f"click did not load {target}"
    assert len(s.definition.get("modules", [])) == 4
    assert s.tab_host.winfo_children(), "tab content not rendered"
    idx2 = list(s.model_list.get(0, "end")).index(model)
    s.model_list.selection_clear(0, "end")
    s.model_list.selection_set(idx2)
    s._on_model_select()
    assert s.current_model == model
    print(f"    switched to {target} and back", flush=True)


step("click switch", check_click_switch)

# ---- Excel round-trip: a distinctive brake value must survive ----
DISTINCT = 4.44


def prep_export():
    s = app.screen
    # the distinctive value + switch type are set on SW-TEST1 itself so the
    # Excel round-trip can be verified on the imported copy
    s._load_model("SW-TEST1")
    s._select_tab("limits")
    s._field_vars["limits.on_to_off.cont_point.max"].set(str(DISTINCT))
    s._field_vars["res_test_current"].set("3.5")
    s._stype_var.set("resistance")    # switch type must round-trip too
    s._on_switch_type()
    s._save()


step("prep export", prep_export)
step("export excel", lambda: app.screen._export_excel())


def check_export_file():
    path = os.path.join(os.environ.get("TEMP", "."), "test_recipes.xlsx")
    assert os.path.exists(path), "export file missing"
    size = os.path.getsize(path)
    assert size > 3000, f"export file too small: {size}"
    print(f"    exported {size} bytes", flush=True)


step("export file exists", check_export_file)


def drop_sw_test1():
    """Delete SW-TEST1 so the import must recreate it from the workbook."""
    s = app.screen
    s.db.delete_model_definition("SW-TEST1")
    app.dm.model_mgr._defs.pop("SW-TEST1", None)
    app.auth.delete_model("SW-TEST1")


step("drop recipe before import", drop_sw_test1)
step("import excel", lambda: app.screen._import_excel())


def check_import():
    s = app.screen
    assert "SW-TEST1" in s._all_codes(), "imported recipe missing"
    d = app.dm.model_mgr.get_or_create("SW-TEST1")
    assert is_brake_definition(d), "imported recipe must stay a brake recipe"
    assert len(d.get("modules", [])) == 4, "imported recipe lost its cavities"
    assert d["limits"]["on_to_off"]["cont_point"]["max"] == DISTINCT, \
        f"limit did not round-trip: {d['limits']['on_to_off']['cont_point']}"
    assert d.get("switch_type") == "resistance", "switch type did not round-trip"
    assert d.get("res_test_current") == 3.5, \
        "resistance test current did not round-trip"
    print("    brake limits + switch type round-trip OK", flush=True)
    # cleanup
    s.db.delete_model_definition("SW-TEST1")
    app.dm.model_mgr._defs.pop("SW-TEST1", None)
    app.auth.delete_model("SW-TEST1")


step("import content", check_import)

step("back to menu", app._show_menu)
step("logout", app._on_logout)

if errors:
    print(f"\nFAILED: {len(errors)} -> {errors}")
    raise SystemExit(1)
print("\nSETTINGS SCREEN TESTS PASSED")
