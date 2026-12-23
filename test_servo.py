"""Verify the SERVO SETTING screen: 4 servo tabs, TAG_LIST register table,
edit/save round-trip (including tab-switch flush), HOME MODE toggle and the
offline behaviour (neutral lamps, no crash, commands refused)."""
import tkinter.messagebox as mb

warns = []
mb.showinfo = lambda *a, **k: None
mb.showwarning = lambda *a, **k: warns.append(a)
mb.showerror = mb.showwarning
mb.askyesno = lambda *a, **k: True

from main import SCADASystem
from screens.servo_screen import servo_addr, SERVO_REG_TABLE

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


step("show login", app._show_login)
step("login", lambda: app._on_login({"id": 1, "username": "admin",
                                     "role": "admin", "full_name": "Admin",
                                     "permissions": {}, "allowed_screens": set()}))

model = "SW-0546G"
step("nav servo", lambda: app._navigate("servo", model))


def check_screen_shape():
    s = app.screen
    assert s.current_model == model
    assert len(s._tab_btns) == 4, f"servo tabs: {len(s._tab_btns)}"
    assert s._servo == 0, "first servo tab must be active"
    assert s.tab_host.winfo_children(), "servo page not rendered"
    for key in ("target_pos", "jog_speed", "auto_speed", "accel", "decel"):
        assert (0, key) in s._edit_vars, f"edit field {key} missing"
    assert set(s._lamps) == {"ready", "busy", "halt", "alarm", "warning",
                             "com"}, f"lamps: {sorted(s._lamps)}"
    assert s._home_sr_lbl is not None, "HOME SR lamp missing"
    assert s._home_sr_lbl.cget("text") == "X15", \
        f"servo 1 home sensor must be X15: {s._home_sr_lbl.cget('text')}"


step("screen shape (4 tabs, fields, lamps)", check_screen_shape)


def check_register_table():
    """The servo register table must match TAG_LIST.md (servo n -> n-1)."""
    want = {
        "jog_speed": [1000, 1015, 1030, 1045],
        "accel": [1007, 1022, 1037, 1052],
        "decel": [1009, 1024, 1039, 1054],
        "target_pos": [1002, 1017, 1032, 1047],
        "auto_speed": [1004, 1019, 1034, 1049],
        "actual_pos": [2000, 2006, 2012, 2018],
        "actual_speed": [2002, 2008, 2014, 2020],
        "servo_on": [1000, 1010, 1020, 1030],
        "pos_mod": [1004, 1014, 1024, 1034],
        "reset": [1007, 1017, 1027, 1037],
        "stop": [1008, 1018, 1028, 1038],
        "ready": [2000, 2013, 2026, 2039],
        "alarm_code": [2005, 2017, 2029, 2041],
        "home_sr": [15, 25, 35, 45],
    }
    for key, addrs in want.items():
        got = [servo_addr(key, i) for i in range(4)]
        assert got == addrs, f"{key}: {got} != {addrs}"


step("register table matches TAG_LIST", check_register_table)


def check_every_tab_renders():
    s = app.screen
    for i in range(4):
        s._select_tab(i)
        root.update()
        assert s._servo == i
        assert (i, "target_pos") in s._edit_vars, f"servo {i + 1} not rendered"
        assert s._home_sr_lbl.cget("text") == f"X{15 + 10 * i}", \
            f"servo {i + 1} home sensor label"
    s._select_tab(0)


step("all 4 servo tabs render", check_every_tab_renders)


def check_offline_state():
    s = app.screen
    s._poll()
    root.update()
    assert not app.dm.online(), "test must run offline"
    for key, lbl in s._lamps.items():
        assert lbl.cget("bg") == "#3A4150", f"{key} lamp not neutral offline"
    assert s._lamp_vars["actual_pos"].get() == "--", "actual pos offline"
    assert s._lamp_vars["actual_speed"].get() == "--", "actual speed offline"
    assert s._lamp_vars["alarm_code"].get() == "--", "alarm code offline"


step("offline: neutral lamps + '--' values", check_offline_state)


def check_offline_commands_refused():
    s = app.screen
    n0 = len(warns)
    s._pulse("reset", 0, "reset alarm")
    s._toggle("servo_on", 0, "servo on")
    assert len(warns) == n0 + 2, "offline commands must warn, not write"


step("offline: commands refused", check_offline_commands_refused)


def check_save_roundtrip():
    s = app.screen
    # servo 1 values
    s._select_tab(0)
    s._edit_vars[(0, "target_pos")].set("12.3")
    s._edit_vars[(0, "jog_speed")].set("456")
    # servo 2 values (tab switch must flush servo 1 into the definition)
    s._select_tab(1)
    s._edit_vars[(1, "auto_speed")].set("789")
    s._edit_vars[(1, "accel")].set("4")
    s._edit_vars[(1, "decel")].set("5")
    # HOME MODE ENABLE is a PC setting (stored in the recipe, no PLC write)
    before_hm = bool((s._servo_values(1) or {}).get("home_mode"))
    s._toggle_home_mode(1, s._home_mode_btn)
    s._save()
    d = app.dm.model_mgr.get_or_create(model)
    sv = d.get("servo") or {}
    assert sv["0"]["target_pos"] == 12.3, f"servo1 target: {sv.get('0')}"
    assert sv["0"]["jog_speed"] == 456, f"servo1 jog: {sv.get('0')}"
    assert sv["1"]["auto_speed"] == 789, f"servo2 auto: {sv.get('1')}"
    assert sv["1"]["accel"] == 4 and sv["1"]["decel"] == 5, \
        f"servo2 accel/decel: {sv.get('1')}"
    assert bool(sv["1"].get("home_mode")) is (not before_hm), \
        "home mode not saved"
    # reload shows the stored values again
    s._load_model(model)
    assert s._edit_vars[(0, "target_pos")].get() == "12.3"
    assert s._edit_vars[(0, "jog_speed")].get() == "456"
    s._select_tab(1)
    assert s._edit_vars[(1, "auto_speed")].get() == "789"


step("save round-trip (4 servos, tab flush, home mode)", check_save_roundtrip)


def check_reset():
    s = app.screen
    s._select_tab(0)
    s._edit_vars[(0, "target_pos")].set("99")
    s._reset()
    assert s._edit_vars[(0, "target_pos")].get() == "12.3", \
        "Reset must reload the saved value"


step("reset reloads saved values", check_reset)


def check_menu_button():
    from screens.menu_screen import BUTTONS
    assert "servo" in dict(BUTTONS), "Servo Setting missing from the menu"
    assert app.auth.get_role_access("admin").get("servo"), \
        "admin must have servo access"


step("menu + role access", check_menu_button)

step("back to menu", app._show_menu)
step("logout", app._on_logout)

if errors:
    print(f"\nFAILED: {len(errors)} -> {errors}")
    raise SystemExit(1)
print("\nSERVO SETTING TESTS PASSED")
