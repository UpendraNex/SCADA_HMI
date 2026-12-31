# Goal / Requirements Tracker

> **Living document.** This file records everything the user has stated (past and future) and
> tracks status. Update it as new requirements arrive: add a row to §3, move items between
> status sections in §2, and append a dated entry to the change log (§5).
>
> Legend: **[DONE]** implemented & verified · **[ACTIVE]** in progress / awaiting reply ·
> **[BLOCKED]** cannot proceed until something external happens · **[OPEN]** stated but not
> started · **[CUT]** superseded / no longer wanted.

---

## 1. Overall objective

Iteratively build a Python SCADA app (Tkinter) that replicates the user's VB-based UNO MINDA
switch-testing machine. Refine one screen/change at a time → verify → wait for user confirmation.
PLC tag infrastructure (editable PLC map, tag Excel exchange) is central to the workflow.

---

## 2. Status summary

- **[DONE]** 546 project (`C:\Users\upend\Desktop\SCADA_546`, SW-0546G brake tester, 546 only):
  scaffold (fresh DBs, one seeded model), brake Auto screen, the brake SETTINGS rework
  (4 tabs: TEST LIMITS / OFFSET & BYPASS / GENERAL / RECIPE & COUNTERS; switch type +
  OFF TO ON toggles; shared limits + per-cavity offsets; brake-only PLC map), and the
  SERVO SETTING screen (4 servo tabs, TAG_LIST registers) - 7 test suites PASS.
- **[ACTIVE]** 546 next increments: Manual standalone screen (4 cavities real buttons),
  Servo Status (4 rows) - one screen at a time, verify each.
- **[DONE]** Legacy project (`SCADA_VB_STYLE`, frozen as reference): Navigation flow, roles,
  Testing/Manual look & feel, Settings, Communication, User Config, Reports,
  Printer/Scanner, PLC Address Mapping, I/O, Comments, common PLC map, recipe numbering,
  limits strip, Resistance Check, Nav single-column migration, typed map table,
  tag export.
- **[ACTIVE]** Awaiting user's answer on resetting bypass flags in recipes (last question asked).
- **[ACTIVE]** Awaiting user's filled `TAGS_ALL_SCREENS.xlsx` before building Excel Import.
- **[BLOCKED]** Live PLC connection — no PLC reachable; WPLSoft simulator cannot be linked
  (proprietary protocol); `pymodbus 3.15` `slave=` incompatibility must be fixed first.
- **[OPEN]** User's latest live-test direction: "WPL soft simulator Modbus serial RTU COM1 COM2".
- **[OPEN]** Wire MSG Reg into Testing message bar; wire `resistance_check` flag into Testing
  behavior; Export Tags button on PLC map screen.
- **[CUT]** Old cross-shaped Navigation layout (replaced by single column).

---

## 3. Requirement register

### 3.1 Workflow & screens

| ID | Requirement | Status |
|---|---|---|
| WF-01 | Login → Screen Selection (Model dropdown + icon buttons) → Testing / Manual / Reports / Settings / User Config / Printer / Exit / PLC Address Mapping / Input&Output / Comments | [DONE] |
| WF-02 | One change at a time → verify → wait for confirmation | [DONE] (process) |
| WF-03 | Role-gated menu; admin/engineer/operator/viewer/developer | [DONE] |
| WF-04 | PLC addresses shown only to developer role | [DONE] |

### 3.2 Testing screen

| ID | Requirement | Status |
|---|---|---|
| TS-01 | All data fits with no scrolling | [DONE] |
| TS-02 | Offline PLC → no colors, registers 0, counters "00", NO simulation | [DONE] |
| TS-03 | Small contact box (name above) sits OVER the big check box | [DONE] |
| TS-04 | Small box ← coil bit: 0 faint gray / 1 BLUE (#2D7FF9); Manual forces it | [DONE] |
| TS-05 | Big check box ← CHECK REG: 0 dark gray / 1 yellow; yellow only as strip behind small box, NEVER over measured rows; measured zone dark gray, plain values | [DONE] |
| TS-06 | Illum/PCB values plain; lamps 0 gray / 1 green / 2 red | [DONE] |
| TS-07 | Module NAME header ← data register: 0 gray / 1 yellow / 2 green / 3 red | [DONE] |
| TS-08 | One whole-test OK/NG lamp below Reset Counters (Result reg 0 gray / 1 green OK / 2 red NG) | [DONE] |
| TS-09 | Min/max limits strip inside modules grid row 1, each cell under its module column, values match Settings | [DONE] |
| TS-10 | Navigation module = single column like all others, states in sequence OFF, UP, DOWN, LEFT, RIGHT; A/V/R rows per contact; whole screen still fits | [DONE] |
| TS-11 | Resistance Check toggle on Navigation only (styled like BYPASS) + its tag row in PLC map | [DONE] |
| TS-12 | Wire MSG Reg into the message bar when online | [OPEN] |
| TS-13 | Wire `resistance_check` flag into Testing behavior (e.g. skip resistance row when OFF) | [OPEN] |

### 3.3 Settings / recipe system

| ID | Requirement | Status |
|---|---|---|
| ST-01 | Settings shows editable unique recipe number (user-assigned or blank = auto-assign; duplicates rejected) | [DONE] |
| ST-02 | Export/Import recipes to Excel | [DONE] |
| ST-03 | Per-contact min/max limits, offsets, test cycle, bypasses, camera/angle, printer detail, counters | [DONE] |
| ST-04 | New/Delete recipe | [DONE] |

### 3.4 PLC map (central)

| ID | Requirement | Status |
|---|---|---|
| PM-01 | PLC Address Mapping common for ALL screens and models — one global map (`plc_map_global` in `app_config`) pushed into every recipe on save | [DONE] |
| PM-02 | Map table per photo: No. / Name / Address / Data Type / Pts / Dec./Chars / Access | [DONE] |
| PM-03 | TYPE_OPTS: MEMORY BIT, SIGNED BIN16, UNSIGNED BIN16, SIGNED BIN32, UNSIGNED BIN32, FLOAT, SCALED INT, STRING | [DONE] |
| PM-04 | FLOAT/SCALED INT → Decimal Point 0–4 (default 2); STRING → Chars (2/register); Pts auto | [DONE] |
| PM-05 | `+ ADD ADDRESS` / `✕ REMOVE` user rows (USER DEFINED band of the TAG LIST grid) | [DONE] |
| PM-06 | Recipe No Reg row in map | [DONE] |
| PM-07 | MSG Reg row in map | [DONE] |
| PM-08 | **EXPORT TAGS** button on PLC map screen: writes the grid as edited (workbook rows + USER DEFINED rows) to `Desktop\TAG_MASTER_Export.xlsx` — same 12 columns, formatting and Type/Data Type/RW dropdowns as the master | [DONE] |
| PM-09 | **IMPORT TAG MASTER** button on the PLC map: reads the editable `TAG_MASTER.xlsx` (`Tag Name` → `YOUR PLC ADDRESS`: 40001+D register, 8193+M coil, 10001+X point) and replaces the stored map (wiring variables filled/cleared; Input & Output rows skipped); the TAG LIST grid is rebuilt from the same workbook | [DONE] |
| PM-10 | Resolve Result Reg (200) collision with Hazard/ON CHECK REG (200) | [OPEN] |
| PM-11 | PLC map is the TAG LIST grid only (no wiring rows); every cell editable like Excel — Type/Data Type/RW dropdowns (workbook lists), text editors for all other columns incl. Tag Name, address dialog for YOUR PLC ADDRESS; edits stored as `grid_edits` with the common map; `tools/build_tag_master.py` merge-updates `TAG_MASTER.xlsx` when tags are added/removed in code | [DONE] |
| PM-12 | Opening Testing for a chosen part loads its whole recipe into the PLC once (limits/offsets/GENERAL, `brake_recipe_plc_writes`); whole recipes save in the database; poll loop fetches only the open screen's blocks (Settings/menu fetch nothing); PLC comment number (D0) shows the DB comment text on Testing | [DONE] |
| PM-13 | Counters moved out of Settings (RECIPE tab keeps barcode/printer details + model info only) to a standalone Counters screen opened from Screen Selection | [DONE] |
| PM-14 | Screen-number register (SCRRENS tag, mapped D10): opening any screen writes its number (menu 1, Testing 2, Manual 3, Settings 4, PLC map 5, Counters 6, Servo 7, Load Cell 8, I/O 9, Comments 10, Report 11, other 12, app close 0) so the PLC knows which screen is open/closed | [DONE] |

### 3.5 I/O & Comments

| ID | Requirement | Status |
|---|---|---|
| IO-01 | IO screen for all; edit admin+developer; X0–X77/Y0–Y77 octal, 3 columns | [DONE] |
| IO-02 | X = M6000–M6063, Y = M6100–M6163, polled ONLY while page open | [DONE] |
| IO-03 | Developer-only M-mapping note | [DONE] |
| CM-01 | Comments screen admin+developer; ADD NEW COMMENT, No. starts 0, editable, EDIT/DELETE (renumber), SAVE; line spans half screen | [DONE] |

### 3.6 Data / infrastructure

| ID | Requirement | Status |
|---|---|---|
| DB-01 | SQLite auth.db + scada.db (table `model_definitions`), PBKDF2, roles incl. developer | [DONE] |
| DB-02 | openpyxl, Pillow, venv at project root | [DONE] |
| DB-03 | Common map self-heal + state-name matching on save; positional nav address healing | [DONE] |
| DB-04 | Nav order migration seed + `_migrate_nav_order` before self-heal | [DONE] |
| DB-05 | Fix `slave=` → `device_id` pymodbus 3.15 incompatibility in modbus_tcp/rtu | [OPEN — required for any live test] |
| DB-06 | Fix `TestingScreen._check_result()` result-code/resistance bug | [OPEN] |
| DB-07 | Login lockout config actually honored | [OPEN] |

### 3.7 Live PLC / testing (current focus)

| ID | Requirement | Status |
|---|---|---|
| LC-01 | Connect SCADA to a real Delta PLC at 192.168.1.10 when hardware available | [BLOCKED — PLC unreachable] |
| LC-02 | User asked to connect WPLSoft simulator (running). Investigation: DVPSimulator_SS2 listens TCP 10000, proprietary, no Modbus answer on 502/RTU/ASCII; COMMGR absent → direct link impossible | [DONE — investigated] |
| LC-03 | User's chosen path: "WPL soft simulator Modbus serial RTU COM1 COM2" — establish Modbus RTU over a COM pair | [OPEN] |
| LC-04 | ELTIMA virtual serial port: only COM1 (VSerial_0) exists; COM2 does not exist; no process holds COM1 | [DONE — investigated] |
| LC-05 | Typed live reads (FLOAT/BIN32 decode) for real PLC | [OPEN] |

### 3.8 Still-open offers (awaiting user)

- Reset bypass flags in recipes: SW-1268T (Dipper, Blinker, CNG, Navigation, Hazard),
  SW-1267G (Dipper), SW-1257J (CNG, Call, Start, Keyless), 1273E (those 4 + Hazard).
- Rebuild `_snap_plcmap.py` / `_snap_io.py` to use own-window `PrintWindow` capture.

---

## 4. Decisions locked in

1. **SQLite** for auth/data; `model_definitions` stores full recipe JSON.
2. **Common global PLC map** is the single source of truth; save pushes addresses into every
   recipe. States matched **by name**; modules matched **by order**.
3. **Nav migration** reorders whole state dicts, each keeping its own fields; runs before
   self-heal so PLC addresses are not wiped.
4. **Nav compact layout** (fonts 9/6, paddings reduced) — fits by size, never scroll.
5. **No simulation** inside SCADA — offline = zeros/gray.
6. Screenshots capture the app's **own window** via `PrintWindow` (immune to overlaps).
7. Limits strip shares the modules grid row 1 for exact column alignment.
8. `resistance_check` (bool flag) is distinct from `res_check_reg` (address row).

---

## 5. Change log

- **2026-12-20** - **MANUAL screen rebuilt as the per-cavity servo table (`SCADA_546`).**
  `screens/manual_screen.py` is no longer a TestingScreen subclass: it shows the VB
  reference table with CAVITY 1-4 columns - TARGET POSITION (DIV 10), AUTO SPEED, POS MOD
  ENABLE (M1004+10c), ACTUAL POSITION SERVO (DIV 10), LVDT POSITION (D0+2c, DIV 10),
  SUPPLY (M47+c), TEST CURRENT (D180+2c, DIV 10), INPUT X lamp (X0-c), OP. FORCE
  (D175+c, DIV 10) and SERVO1-4 HOME pulses (M1-M4). TARGET POSITION / AUTO SPEED are
  stored per recipe in `definition["servo"]` (shared with SERVO SETTING) and pushed on
  Save when connected. test_screen.py manual section updated. 7 suites PASS.
- **2026-12-20** - **SERVO SETTING screen (`SCADA_546`).** New `screens/servo_screen.py`:
  4 servo tabs (SERVO 1-4) following the VB reference - status lamps (ready / busy / halt /
  alarm / warning / com), ALARM CODE, SM400 always-ON lamp, RESET ALARM; editable TARGET
  POSITION (DIV 10), JOG SPEED, AUTO SPEED, ACCELERATION, DEACCELERATION; read-only ACTUAL
  POSITION (DIV 10) / ACTUAL SPEED; SERVO JOG MODE + SERVO ON + POS MOD ENABLE toggles,
  F-DN / R-UP / TEACH '0' / RESET / HOME pulses, STOP, HOME MODE ENABLE (PC setting stored
  in the recipe), HOME SR input lamp (X15/25/35/45, I/O polled while the page is open).
  Registers follow TAG_LIST.md via `SERVO_REG_TABLE` (base + stride x servo index).
  Editable values are stored per recipe in `definition["servo"][n]` and pushed to the PLC
  on Save only while connected. Wired into the menu (Servo Setting), role access
  (`servo` key: admin / engineer / developer) and `main._navigate`. New `test_servo.py`;
  text audit extended to the screen. 7 suites PASS.
- **2026-12-20** - **546 increment 2 complete: brake SETTINGS rework (`SCADA_546`).**
  `settings_screen.py` params mode rebuilt as 4 tabs (TEST LIMITS: shared MIN/MAX per direction
  with register hints from TAG_LIST; OFFSET & BYPASS: 2x2 cavity panels with CAVITY/PID bypass
  + AIR PRESSURE, offset registers; GENERAL: motion/batch/load-cell calibration + counter
  reset pulses M205/M210-213; RECIPE & COUNTERS: counters, printer, model info) with the switch
  type + OFF TO ON toggles in the top row. `_save` now uses the shared `_apply_field_vars`
  (brake keys: limits/offsets/switch_type/off_to_on/pid_bypass/bypass.air_pressure) and pushes
  limits/offsets/general/load-cell values to the HMI registers (DIV 10) only when the PLC is
  connected. PLC map is brake-only (no family selector, no legacy rows; payload under
  `payload["brake"]`). `model_manager.py`: brake global defaults (`home_pos` ... `test_voltage`,
  load cells), only `air_pressure` bypass at recipe level, map rows for max travel (D60/D570)
  and batch reset (M205), `_heal_brake` strips legacy globals/bypasses. `recipe_manager.py`:
  brake branch in `flatten_definition` / `apply_rows` (limits, offsets, switch type, OFF TO ON,
  PID bypass) for Excel round-trip. Tests rewritten brake-only: `test_settings.py`,
  `test_plcmap.py`, `test_screen.py`; `test_brake.py` map step updated. All 6 suites PASS.
- **2026-12-20** - **Increment 1 complete: 4-cavity brake Auto screen (SW-0546G).**
  Brake schema in `model_manager.py` (`build_brake_definition`, `_heal_brake` — converges
  after first heal, strips all legacy keys incl. Excel round-trip per-state limits),
  `get_definition` skips legacy register rebuild for brake recipes, `config.yaml`
  `SW-0546G / brake: true` seed, `testing_screen.py` brake branch (4 cavity panels,
  contact/resistance rows, OFF TO ON toggle, shared LIMITS strip, per-cavity verdict
  `min ≤ value+offset ≤ max`, green/white/red + neutral offline, Internet + PROCESS ON
  lamps, per-cavity coupler counts), `settings_screen.py` PLC-map family selector
  (COMMON/BRAKE, family-scoped save), `test_plcmap.py` family-aware loops,
  new `test_brake.py`. All 6 suites PASS; screenshot `RESULT_BRAKE_AUTO.png` verified
  (DPI-aware capture). Open: final PLC register mappings + PLC IP/port from user.
- **2026-11-18** — Created `docs/README.md`, `docs/goal.md`, `docs/context_handoff.md`.
  Verified live credentials (developer = `nexgensis/nexgensis`, operator password changed),
  both PLCs disabled, test suites present. (This session.)
- **2026-11-17** — WPLSoft-simulator investigation: port 10000 proprietary (no Modbus TCP/
  RTU/ASCII response); no port 502; COMMGR absent; ELTIMA only COM1. User chose Modbus RTU
  over COM1/COM2 path.
- **2026-11-17** — Nav single-column round completed; all 5 suites PASS; final screenshot
  verified; app relaunched.
- **2026-11-04** — Illum/PCB panels, IO+Comments, common PLC map, Recipe No Reg, map table per
  photo, MSG Reg, tag export (1400 tags), limits strip, Resistance Check completed.
