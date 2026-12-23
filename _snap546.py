"""Capture the SCADA_546 menu + brake Auto screen for review."""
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


def snap(name):
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    w, h = min(1600, sw - 20), min(880, sh - 60)
    root.geometry(f"{w}x{h}+10+10")
    root.deiconify()
    try:
        root.attributes("-topmost", True)
    except tk.TclError:
        pass
    root.lift()
    for _ in range(10):
        root.update_idletasks()
        root.update()
        time.sleep(0.08)
    x, y = root.winfo_rootx(), root.winfo_rooty()
    ww, hh = root.winfo_width(), root.winfo_height()
    img = ImageGrab.grab(bbox=(max(0, x), max(0, y),
                               min(sw, x + ww), min(sh, y + hh)),
                         all_screens=True)
    img.save(OUT + "\\" + name)
    print("saved:", OUT + "\\" + name, "size:", img.size, flush=True)


# main menu (should list only 546 screens + extras)
snap("RESULT_546_MENU.png")

# Auto screen of the only recipe
app._navigate("testing", "SW-0546G")
time.sleep(0.8)
snap("RESULT_546_AUTO.png")

app._show_menu()
try:
    app._on_logout()
except Exception:
    pass
root.destroy()
