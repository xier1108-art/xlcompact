"""GUI 진입점. python -m xlcompact 또는 패키징된 exe에서 실행된다."""
from __future__ import annotations

import tkinter as tk

from xlcompact.gui.app import App


def main() -> None:
    try:
        from tkinterdnd2 import TkinterDnD

        root = TkinterDnD.Tk()
    except ImportError:
        root = tk.Tk()

    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
