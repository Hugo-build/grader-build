"""Run Tk on its own main thread, separate from the threaded web server."""

import json
import sys
from tkinter import Tk, filedialog


if __name__ == "__main__":
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    folder = filedialog.askdirectory(
        parent=root, title="Choose candidate papers folder", initialdir=sys.argv[1], mustexist=True
    )
    root.destroy()
    print(json.dumps(folder or ""))
