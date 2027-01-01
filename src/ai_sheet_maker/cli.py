# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Command line: make / import / examples / update / gui."""
import argparse
import json
import re
import sys
from pathlib import Path

from . import __version__, importer, planner, updates
from .xlsx import build_xlsx


def _save(spec, out):
    name = re.sub(r'[\\/:*?"<>|]', "_", spec.get("title") or "表格")
    path = Path(out) if out else Path.cwd() / (name + ".xlsx")
    path.write_bytes(build_xlsx(spec))
    return path


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="ai-sheet-maker",
        description="One sentence -> Excel sheet with formulas, "
                    "charts and styles (local, offline).")
    parser.add_argument("--version", action="version",
                        version="ai-sheet-maker " + __version__)
    parser.add_argument("--lang", default="zh-CN",
                        help="interface language (window)")
    sub = parser.add_subparsers(dest="command")

    p = sub.add_parser("make", help="generate a sheet from a sentence")
    p.add_argument("prompt", nargs="*", help="what sheet you want")
    p.add_argument("--out", default="", help="output .xlsx path")
    p.add_argument("--rows", type=int, default=None)
    p.add_argument("--theme", default=None,
                   choices=["blue", "green", "orange", "purple", "pink",
                            "teal", "mono"])
    p.add_argument("--chart", default=None,
                   choices=["bar", "line", "pie", "none"])
    p.add_argument("--model", action="store_true",
                   help="prefer the local Ollama model")
    p.add_argument("--csv", default="",
                   help="CSV file to beautify instead of a prompt")

    p = sub.add_parser("import",
                       help="open an .xlsx/.csv and save it back edited")
    p.add_argument("file", help="input .xlsx or .csv path")
    p.add_argument("--out", default="", help="output .xlsx path")

    sub.add_parser("examples", help="list example prompts")
    sub.add_parser("update", help="check for a newer version")
    sub.add_parser("gui", help="open the window")

    args = parser.parse_args(argv)
    if args.command == "import":
        source = Path(args.file)
        doc, info = importer.import_file(source.read_bytes(), source.name)
        spec = planner.spec_from_editor(doc)
        path = _save(spec, args.out)
        print("imported: %s -> %s (%d sheet(s), %d row(s)%s)"
              % (source, path, info["sheets"], info["rows"],
                 ", warnings: " + ",".join(info["warnings"])
                 if info["warnings"] else ""))
        return 0
    if args.command == "examples":
        for ex in planner.EXAMPLES:
            print("-", ex)
        return 0
    if args.command == "update":
        info = updates.check_software_update()
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0
    if args.command == "gui" or args.command is None:
        from .webui import main as web_main
        try:
            return web_main()
        except RuntimeError:  # 无 Edge/Chrome: Tk 窗口兜底, 不跳浏览器
            from .gui import main as gui_main
            return gui_main()
    # make
    prompt = " ".join(args.prompt)
    if args.csv:
        text = Path(args.csv).read_text(encoding="utf-8-sig")
        spec = planner.plan_from_csv(text, prompt, theme=args.theme,
                                     chart=args.chart)
    else:
        spec = None
        if args.model:
            spec = planner.plan_with_model(prompt or "销售报表")
        if spec is None:
            spec = planner.plan(prompt, rows=args.rows, theme=args.theme,
                                chart=args.chart)
    path = _save(spec, args.out)
    print("generated: %s (%s, %d sheet(s))"
          % (path, spec.get("engine", "rules"), len(spec["sheets"])))
    return 0


if __name__ == "__main__":
    sys.exit(main())
