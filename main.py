"""
Template-in-Macro-Out
Portable Excel automation tool: upload source + template, get formatted output + VBA macro.
Runs entirely off a flash drive (no install required when packaged with PyInstaller).
"""

import sys
import os

# When frozen by PyInstaller, use the exe directory as base
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Make all relative paths resolve from BASE_DIR
os.chdir(BASE_DIR)
sys.path.insert(0, BASE_DIR)

import tkinter as tk
from app.gui.app_window import AppWindow


def main():
    root = tk.Tk()
    root.withdraw()  # hide until fully loaded
    app = AppWindow(root)
    root.deiconify()
    root.mainloop()


if __name__ == '__main__':
    main()
