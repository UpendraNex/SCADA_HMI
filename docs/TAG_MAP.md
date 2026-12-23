# TAG MAP - SW-0546G Brake Switch Tester (SCADA_546)

Every tag of every screen with its data register, generated from the code
(`SCADA_546`) and `TAG_LIST.md` (authoritative register list).

- **DIV**: engineering value = raw / DIV (10 = one decimal place).
- **ro** = read only, **rw** = read/write, **pulse** = momentary command.
- **MAPPING REQUIRED** = no register exists in the HMI program yet.
- Cavity index `i` = 0..3 (CAVITY 1-4), servo index `i` = 0..3 (SERVO 1-4).
- "all 4": addresses for cavity/servo 1, 2, 3, 4 in order.

---

## 1. LOGIN

No PLC tags - users and roles live in SQLite (`auth.db`).

## 2. SCREEN SELECTION (menu)

No PLC tags - the screen choice is done by the PC (no screen-number register).

---

## 3. TESTING (AUTO) - `screens/testing_screen.py`

### 3.1 Cavity measurements (per cavity x direction), ro, DIV 10

| Tag | Register (all 4) | Unit |
|---|---|---|
| CAV{n}_ON2OFF_CURRENT | D121 / D133 / D145 / D157 | A |
| CAV{n}_ON2OFF_MVD | D122 / D134 / D146 / D158 | V |
| CAV{n}_ON2OFF_CONTPT | D123 / D135 / D147 / D159 | mm |
| CAV{n}_ON2OFF_OPFORCE | D124 / D136 / D148 / D160 | gF (same as LOADCELL{n}_ONLINE) |
| CAV{n}_OFF2ON_CURRENT | D127 / D139 / D151 / D163 | A |
| CAV{n}_OFF2ON_MVD | D128 / D140 / D152 / D164 | V |
| CAV{n}_OFF2ON_CONTPT | D129 / D141 / D153 / D165 | mm |
| CAV{n}_OFF2ON_OPFORCE | D130 / D142 / D154 / D166 | gF |
| CAV{n}_TESTVOLT (both dir.) | MAPPING REQUIRED | V |
| CAV{n}_RES_ZERO / RES_CONTACT | MAPPING REQUIRED | Ohm |
| CAV{n}_MAX_TRAVEL | D60 (one register, all cavities) | mm |

### 3.2 Cavity status + commands

| Tag | Register (all 4) | RW | Notes |
|---|---|---|---|
| CAV{n}_COUNT (coupler) | D620 / D622 / D624 / D628 | ro | right panel |
| CAV{n}_OK_COUNT | not mapped (map row `module.n.ok_reg`) | ro | shows `--` |
| CAV{n}_NG_COUNT | not mapped (map row `module.n.ng_reg`) | ro | shows `--` |
| CAV{n}_COUNT_RESET | M210 / M211 / M212 / M213 | pulse | Settings GENERAL tab |
| CAV{n}_INPUT (Sw Contact) | X0 / X1 / X2 / X3 | ro | X input lamp |

### 3.3 Machine counters (right panel)

| Tag | Register | RW | Notes |
|---|---|---|---|
| PROD_COUNT | D602 | ro | |
| OK_COUNT | D604 | ro | |
| NG_COUNT | D608 | ro | |
| BATCH_COUNT | D610 | ro | |
| COUPLER_COUNT | D414 | ro | also shown in Settings |
| TARGET / BATCH SET | D402 | rw | Auto target + Settings batch count |
| AUTO_CYCLE_TIME | D107 | ro | cycle time |
| RESULT | map row `plcmap.result` | rw | 1=OK / 2=NG, triggers report save |
| PROCESS_ON lamp | map row `plcmap.process` | ro | 1 = auto cycle running |
| RST_BATCH (auto) | M208 | pulse | currently the Reset button writes 0 to the counter regs instead (follow-up) |
| RST_OK / RST_NG (auto) | M206 / M207 | pulse | same follow-up |

---

## 4. MANUAL - `screens/manual_screen.py` (per cavity)

| Tag | Register (all 4) | DIV | RW |
|---|---|---|---|
| TARGET_POS | D1002 / D1017 / D1032 / D1047 | 10 | rw (stored per recipe) |
| AUTO_SPEED | D1004 / D1019 / D1034 / D1049 | 1 | rw (stored per recipe) |
| POS_MOD_ENABLE | M1004 / M1014 / M1024 / M1034 | 1 | rw (same bit as servo jog mode) |
| ACTUAL_POS | D2000 / D2006 / D2012 / D2018 | 10 | ro |
| LVDT_POS | D0 / D2 / D4 / D6 | 10 | ro |
| SUPPLY | M47 / M48 / M49 / M50 | 1 | rw |
| TEST_CURRENT | D180 / D182 / D184 / D186 | 10 | ro |
| INPUT | X0 / X1 / X2 / X3 | 1 | ro |
| OP_FORCE | D175 / D176 / D177 / D178 | 10 | ro (same as LOADCELL{n}_ONLINE) |
| SERVO{n}_HOME | M1 / M2 / M3 / M4 | 1 | pulse |

---

## 5. SERVO SETTING - `screens/servo_screen.py` (per servo)

| Tag | Register (all 4) | RW |
|---|---|---|
| SERVO{n}_JOG_SPEED | D1000 / D1015 / D1030 / D1045 | rw |
| SERVO{n}_ACCEL | D1007 / D1022 / D1037 / D1052 | rw |
| SERVO{n}_DECEL | D1009 / D1024 / D1039 / D1054 | rw |
| SERVO{n}_ACTUAL_SPEED | D2002 / D2008 / D2014 / D2020 | ro |
| SERVO{n}_TARGET_POS | D1002 / D1017 / D1032 / D1047 | rw (shared with Manual) |
| SERVO{n}_AUTO_SPEED | D1004 / D1019 / D1034 / D1049 | rw (shared with Manual) |
| SERVO{n}_SERVO_ON | M1000 / M1010 / M1020 / M1030 | rw |
| SERVO{n}_TEACH0 | M1003 / M1013 / M1023 / M1033 | pulse |
| SERVO{n}_F_DN | M1001 / M1011 / M1021 / M1031 | pulse |
| SERVO{n}_R_UP | M1002 / M1012 / M1022 / M1032 | pulse |
| SERVO{n}_POS_MOD / JOG_MODE | M1004 / M1014 / M1024 / M1034 | rw |
| SERVO{n}_RESET | M1007 / M1017 / M1027 / M1037 | pulse (same as RESET_ALARM) |
| SERVO{n}_HOME | M1 / M2 / M3 / M4 | pulse |
| SERVO{n}_HOME_SR | X15 / X25 / X35 / X45 | ro |
| SERVO{n}_READY | M2000 / M2013 / M2026 / M2039 | ro |
| SERVO{n}_BUSY | M2004 / M2017 / M2030 / M2043 | ro |
| SERVO{n}_HALT | M1009 / M1019 / M1029 / M1039 | ro |
| SERVO{n}_ALARM_CODE | D2005 / D2017 / D2029 / D2041 | ro |
| SERVO{n}_ALARM | M2006 / M2019 / M2032 / M2045 | ro |
| SERVO{n}_WARNING | M2007 / M2020 / M2033 / M2046 | ro |
| SERVO{n}_COM | M2010 / M2023 / M2036 / M2049 | ro |
| SERVO{n}_STOP | M1008 / M1018 / M1028 / M1038 | rw |
| HOME_MODE_ENABLE | PC only (stored in the recipe) | rw |

## 6. SERVO STATUS (planned screen)

Same registers as SERVO SETTING above: READY / BUSY / STOP / HALT lamps,
ALARM_CODE, ALARM lamp, STOP button, RESET ALARM pulse. (The VB HMI shows
5 servos; this machine has 4.)

---

## 7. SETTINGS - `screens/settings_screen.py`

### 7.1 TEST LIMITS tab (shared by all 4 cavities, DIV 10)

| Parameter | ON TO OFF MIN / MAX | OFF TO ON MIN / MAX |
|---|---|---|
| Testing Cur. | D215 / D222 | D201 / D207 |
| MVD | D216 / D223 | D202 / D208 |
| Cont. Break Point | D217 / D224 | D203 / D209 |
| Operating Force | D218 / D225 | D204 / D210 |
| Testing Volt | PC only | PC only |
| Resist 0 / Resist CP | MAPPING REQUIRED | MAPPING REQUIRED |
| Max Travel | PC only | PC only |

Contact switch only: **Resistance Test Current** selection 0.5 / 2 / 2.5 /
3.5 / 4.5 A - written as a code 1-5 to one data register (1 = 0.5 A ...
5 = 4.5 A), register MAPPING REQUIRED.

### 7.2 OFFSET & BYPASS tab (per cavity, DIV 10)

| Cavity | ON TO OFF (Cur / MVD / ContPt / OpForce) | OFF TO ON (Cur / MVD / ContPt / OpForce) |
|---|---|---|
| CAVITY 1 | D362 / D363 / D364 / D365 | D356 / D357 / D358 / D359 |
| CAVITY 2 | D374 / D375 / D376 / D377 | D368 / D369 / D370 / D371 |
| CAVITY 3 | D386 / D387 / D388 / D389 | D380 / D381 / D382 / D383 |
| CAVITY 4 | D398 / D399 / D400 / D401 | D392 / D393 / D394 / D395 |

Bypass bits (HMI D330, MAPPING REQUIRED on the PLC side):
CAVITY BYPASS = D330.b6 / b7 / b8 / b9, PID BYPASS = D330.b1 / b2 / b3 / b4,
AIR PRESSURE BYPASS = D330.b10. PRINTER BYPASS and SCANNER BYPASS are also
recipe bypass switches (HMI bits, MAPPING REQUIRED).

### 7.3 GENERAL tab

| Tag | Register | DIV |
|---|---|---|
| HOME_POS | D333 | 10 |
| HOME_SPEED | D334 | 1 |
| MAX_POS | D336 | 10 |
| TEST_SPEED | D337 | 1 |
| FORCE_CHK_POS | D339 | 10 |
| BATCH_TIME | D340 | 10 |
| MAX_TRAVEL_SET | D570 | 10 |
| BATCH_SET | D402 | 1 |
| TEST_VOLTAGE | PC only | 1 |
| RST_BATCH_SET | M205 pulse | 1 |
| RST_CAV{n}_COUNT | M210 / M211 / M212 / M213 pulse | 1 |

### 7.4 LOAD CELL - own screen from Screen Selection
(`screens/loadcell_screen.py`, DIV 10)

| Tag | Register | RW |
|---|---|---|
| LOADCELL{n}_DISPLAY | D170 / D171 / D172 / D173 / D174 | rw |
| LOADCELL{n}_ONLINE | D175 / D176 / D177 / D178 / D179 | ro (live while open) |
| LOADCELL{n}_CHANGE | D411 / D412 / D413 / D414 / D415 | rw |
| LOADCELL{n}_SET | HMI D410.b0-b4 (MAPPING REQUIRED) | pulse |

> **CONFLICT in TAG_LIST:** section 5 lists LOADCELL CHANGE as D141-D145,
> but D141/D142 are CAV2 OFFTOON Cont. Break Point / Op. Force and D145 is
> CAV3 ONTOOFF current (section 1). The app uses D411-D415 (as read from the
> HMI picture) until the address is confirmed.

### 7.5 RECIPE & COUNTERS tab

- Counters page (PC-side values / presets in SQLite, PLC registers for
  SET / RESET): Production, Batch, **Coupler 1-4** (CAVn_COUNT D620-628),
  **OK / NG Cavity 1-4** (map rows `module.n.ok_reg` / `ng_reg`), Target,
  Line Speed. Live PLC values: D610 / D414 / D402 / D602 / D604 / D608.
- Printer detail + model info: SQLite only (no PLC register).

---

## 8. PLC ADDRESS MAPPING - `screens/settings_screen.py` (plcmap mode)

Global rows (`plc_map` in every recipe):

| Key | Default |
|---|---|
| result / ok / ng | not mapped |
| prod | D602 |
| ok | D604 |
| ng | D608 |
| batch | D610 |
| target | D402 |
| coupler | D414 |
| cycle | D107 |
| process | not mapped |
| max_travel | D60 (SCALED INT, dec 1) |
| max_travel_set | D570 (SCALED INT, dec 1) |
| rst_batch_set | M205 (MEMORY BIT) |
| res_test_current | not mapped (code 1-5 = 0.5/2/2.5/3.5/4.5 A) |

Per cavity: status_reg / ok_reg / ng_reg (none), coupler_reg D620-628,
rst_reg M210-213, input_x X0-3.
Per state: testvolt / cur / mvd / contpt / opforce / res_zero / res_contact
as in section 3.1 (max travel is the shared `plcmap.max_travel` = D60).

---

## 9. INPUT & OUTPUT - `screens/io_screen.py`

X/Y states are read from packed data registers **only while this screen is
open**, 16 points per register, low bit = lowest point
(X0 = bit 0 of D7900, X17 = bit 15, X20 = bit 0 of D7901, ...):

| Points | Inputs | Outputs |
|---|---|---|
| {kind}0-{kind}17 | D7900 | D7910 |
| {kind}20-{kind}37 | D7901 | D7911 |
| {kind}40-{kind}57 | D7902 | D7912 |
| {kind}60-{kind}77 | D7903 | D7913 |
| (5th word, read as part of the block) | D7904 | D7914 |

Also read while open: X = M6000-M6063, Y = M6100-M6163 (coil blocks).
Point descriptions are stored in SQLite (`io_labels`) - no PLC register.

---

## 10. COMMENTS - `screens/comments_screen.py`

No PLC register - comments are stored in SQLite. If the HMI mirrors
comments into D registers, send the address list (note D0 is already
CAV1 LVDT position on the Manual screen).

## 11. PRODUCTION REPORT / USER CONFIGURATION / CHANGE SETTINGS / PRINT BARCODE

No PLC tags - SQLite (`scada.db` / `auth.db`) and `config.yaml` only.

---

## 12. RECIPE TAGS (stored in SQLite, no PLC register)

`recipe_no`, `model_code`, `model_name`, `model_no`, `description`,
`barcode_type`, `switch_type` (contact/resistance), `off_to_on_enabled`,
`limits` (shared MIN/MAX per direction), `offsets` (per cavity),
`servo[n]` (target pos / auto speed / jog / accel / decel / home mode),
`bypasses`, `printer` detail, counter presets. The PLC gets only the
addresses/values listed above - the recipe itself is never a PLC tag.
