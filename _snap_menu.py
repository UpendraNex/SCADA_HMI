"""Re-capture the SCADA_546 main menu (forcefully raise the app window)."""
import ctypes
import time
import tkinter as tk

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

from PIL import ImageGrab
from main import SCADASystem

OUT = r"C:\Users\upend\Desktop\SCADA_546"

app = SCADASystem()
root = app.root

app._show_login()
app._on_login({"id": 1, "username": "admin", "role": "admin",
               "full_name": "Administrator", "permissions": {},
               "allowed_screens": set()})

sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
w, h = min(1600, sw - 20), min(880, sh - 60)
root.geometry(f"{w}x{h}+10+10")
root.deiconify()
root.attributes("-topmost", True)
root.lift()
root.focus_force()
try:
    ctypes.windll.user32.SetForegroundWindow(root.winfo_id())
except Exception:
    pass

for _ in range(20):
    root.update_idletasks()
    root.update()
    time.sleep(0.1)

# verify OUR window is actually at the capture point before grabbing
x, y = root.winfo_rootx(), root.winfo_rooty()
ww, hh = root.winfo_width(), root.winfo_height()
hwnd = ctypes.windll.user32.WindowFromPoint(x + ww // 2, y + hh // 2)
title = ctypes.create_unicode_buffer(256)
ctypes.windll.user32.GetWindowTextW(hwnd, title, 256)
print("window under capture point:", repr(title.value), flush=True)

img = ImageGrab.grab(bbox=(max(0, x), max(0, y),
                           min(sw, x + ww), min(sh, y + hh)),
                     all_screens=True)
img.save(OUT + r"\RESULT_546_MENU.png")
print("saved:", img.size, flush=True)

app._show_menu()
try:
    app._on_logout()
except Exception:
    pass
root.destroy()
