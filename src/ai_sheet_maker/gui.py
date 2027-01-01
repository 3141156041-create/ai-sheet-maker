# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Tk fallback window (--tk): type a sentence, save the .xlsx."""
import tkinter as tk
from tkinter import filedialog, messagebox

from . import planner
from .xlsx import build_xlsx


def main(argv=None):
    root = tk.Tk()
    root.title("AI Sheet Maker — AI 表格工坊")
    root.geometry("560x320")
    tk.Label(root, text="想要什么表格？", font=("", 16, "bold")).pack(pady=16)
    entry = tk.Entry(root, font=("", 13))
    entry.insert(0, planner.EXAMPLES[0])
    entry.pack(fill="x", padx=20)

    def make():
        spec = planner.plan(entry.get())
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile=spec["title"] + ".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if path:
            with open(path, "wb") as f:
                f.write(build_xlsx(spec))
            messagebox.showinfo("AI Sheet Maker", "已生成：" + path)

    tk.Button(root, text="一键生成 Excel", command=make).pack(pady=18)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
