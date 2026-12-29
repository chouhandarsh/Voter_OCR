"""Show the Windows folder or MDB file picker and print the chosen path as JSON."""
import ctypes
import json
import sys
import tkinter
from tkinter import filedialog

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except (AttributeError, OSError):
    pass
root = tkinter.Tk()
root.withdraw()
# The server has no window of its own, so keep the dialog above the browser.
root.attributes('-topmost', True)
root.update()
initial = sys.argv[1] if len(sys.argv) > 1 else None
if sys.argv[2:] == ['mdb']:
    chosen = filedialog.askopenfilename(parent=root, title='Choose the MDB file with the correct data',
        initialdir=initial, filetypes=[('Access database', '*.mdb *.accdb'), ('All files', '*.*')])
else:
    chosen = filedialog.askdirectory(parent=root, title='Choose where to save converted files',
                                     initialdir=initial, mustexist=True)
root.destroy()
print(json.dumps(chosen or ''))
