# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Clean minimal desktop window: one sentence -> Excel sheet.

Zero dependencies.  Serves the single-file page on 127.0.0.1 and opens
it like a native app (pywebview if installed, else Edge/Chrome
``--app`` window, else default browser).  Generation is local: a local
Ollama model when present, otherwise the built-in rule engine.
"""
import base64
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from . import __version__, importer, planner, updates
from .app_html import HTML
from .i18n import UI
from .xlsx import build_xlsx

TITLE = "AI Sheet Maker"
_ICON_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024">'
    '<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1">'
    '<stop offset="0" stop-color="#22C55E"/>'
    '<stop offset="1" stop-color="#15803D"/></linearGradient>'
    '<clipPath id="c"><rect width="1024" height="1024" rx="232"/>'
    '</clipPath></defs><g clip-path="url(#c)">'
    '<rect width="1024" height="1024" fill="url(#g)"/>'
    '<ellipse cx="512" cy="-145" rx="772" ry="475" fill="#fff" '
    'opacity="0.16"/></g>'
    '<g stroke="#fff" stroke-width="46" stroke-linecap="round" '
    'fill="none"><rect x="232" y="252" width="560" height="520" '
    'rx="36"/><path d="M232 382 H792 M232 512 H792 M232 642 H792"/>'
    '<path d="M418 252 V772 M606 252 V772"/></g>'
    '<path d="M792 150 L824 238 L912 270 L824 302 L792 390 L760 302 '
    'L672 270 L760 238 Z" fill="#fff"/></svg>')

_last_ping = time.time()
_models_cache = {"at": 0, "models": []}


def render_html():
    return (HTML.replace("__UI_JSON__", json.dumps(UI, ensure_ascii=False))
            .replace("__EXAMPLES_JSON__",
                     json.dumps(planner.EXAMPLES, ensure_ascii=False))
            .replace("__TEMPLATES_JSON__",
                     json.dumps(planner.TEMPLATE_CATALOG,
                                ensure_ascii=False))
            .replace("__ICON_SVG__", _ICON_SVG))


def _models():
    now = time.time()
    if now - _models_cache["at"] > 20:
        _models_cache.update(at=now, models=planner.ollama_models())
    return _models_cache["models"]


def _state():
    models = _models()
    return {"version": __version__,
            "platform": "%s %s" % (platform.system(), platform.machine()),
            "model": models[0] if models else "",
            "example": planner.EXAMPLES[0]}


def generate(body):
    prompt = str(body.get("prompt", "")).strip()
    theme = body.get("theme") or None
    chart = body.get("chart") or None
    rows = body.get("rows") or None
    if body.get("csv"):
        spec = planner.plan_from_csv(str(body["csv"]), prompt,
                                     theme=theme, chart=chart)
    else:
        spec = None
        if body.get("use_model", True) and _models():
            spec = planner.plan_with_model(prompt or "销售报表")
            if spec and theme:
                spec["theme"] = theme
        if spec is None:
            spec = planner.plan(prompt, rows=rows, theme=theme,
                                chart=chart)
    data = build_xlsx(spec)
    name = re.sub(r'[\\/:*?"<>|]', "_", spec.get("title") or "表格")
    return {"filename": name + ".xlsx",
            "data_b64": base64.b64encode(data).decode(),
            "size": len(data), "preview": planner.preview(spec),
            "doc": planner.editor_spec(spec)}


def import_doc(body):
    filename = str(body.get("filename") or "表格.xlsx")
    try:
        data = base64.b64decode(body.get("data_b64") or "",
                                validate=True)
    except Exception:
        raise ValueError("文件数据损坏，请重新选择")
    doc, info = importer.import_file(data, filename)
    return {"filename": filename, "doc": doc, "info": info}


def export_doc(body):
    spec = planner.spec_from_editor(body.get("doc") or body)
    data = build_xlsx(spec)
    name = re.sub(r'[\\/:*?"<>|]', "_", spec.get("title") or "表格")
    return {"filename": name + ".xlsx",
            "data_b64": base64.b64encode(data).decode(),
            "size": len(data)}


def handle_api(path, body):
    """Pure request handler (unit-testable). Returns (status, dict)."""
    try:
        if path == "/api/state":
            return 200, _state()
        if path == "/api/generate":
            return 200, generate(body)
        if path == "/api/export":
            return 200, export_doc(body)
        if path == "/api/import":
            return 200, import_doc(body)
        if path == "/api/update":
            return 200, updates.check_software_update()
        if path == "/api/update/download":
            info = updates.check_software_update()
            if not info.get("asset"):
                raise ValueError("no download for this system yet")
            dest = updates.download_update(info["asset"])
            updates.open_path(os.path.dirname(dest))
            return 200, {"downloaded": dest}
        return 404, {"error": "not found"}
    except Exception as exc:
        return 400, {"error": str(exc)}


def make_handler():
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def _send(self, status, body, content_type="application/json"):
            raw = body if isinstance(body, bytes) else json.dumps(
                body, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", content_type + "; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

        def do_GET(self):
            global _last_ping
            if self.path in ("/", "/index.html"):
                self._send(200, render_html().encode("utf-8"), "text/html")
            elif self.path == "/api/ping":
                _last_ping = time.time()
                self._send(200, {"ok": True})
            elif self.path in ("/api/state", "/api/update"):
                status, payload = handle_api(self.path, {})
                self._send(status, payload)
            else:
                self._send(404, {"error": "not found"})

        def do_POST(self):
            global _last_ping
            _last_ping = time.time()
            length = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(length) if length else b"{}"
            try:
                body = json.loads(raw.decode("utf-8"))
            except Exception:
                body = {}
            status, payload = handle_api(self.path, body)
            self._send(status, payload)

    return Handler


def _browser_candidates():
    """Edge/Chrome 可执行文件位置。

    Windows 上 Edge/Chrome 不在 PATH 里, 只用 shutil.which("msedge")
    永远找不到, 旧版因此每次都跳默认浏览器页签。必须查
    ProgramFiles / LOCALAPPDATA 下的固定安装路径 (与其余软件一致)。
    """
    names = []
    if sys.platform.startswith("win"):
        roots = [os.environ.get("ProgramFiles(x86)", ""),
                 os.environ.get("ProgramFiles", ""),
                 os.environ.get("LOCALAPPDATA", "")]
        for root in roots:
            if root:
                names += [os.path.join(
                    root, r"Microsoft\Edge\Application\msedge.exe"),
                    os.path.join(
                        root, r"Google\Chrome\Application\chrome.exe")]
        names += ["msedge", "chrome"]
    elif sys.platform == "darwin":
        names += ["/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
                  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                  "microsoft-edge", "google-chrome"]
    else:
        names += ["microsoft-edge", "google-chrome", "google-chrome-stable",
                  "chromium", "chromium-browser", "brave-browser"]
    found = []
    for n in names:
        path = n if os.path.isfile(n) else shutil.which(n)
        if path and path not in found:
            found.append(path)
    return found


def _open_window(url):
    """打开应用窗口。返回浏览器进程; pywebview 已处理完返回 None;
    没有 Edge/Chrome 时抛 RuntimeError 让入口打开 Tk 窗口兜底,
    不跳默认浏览器页签。"""
    try:
        import webview
        webview.create_window(TITLE, url, width=1180, height=820)
        webview.start()
        return None
    except ImportError:
        pass
    for exe in _browser_candidates():
        profile = Path.home() / ".cache" / "ai-sheet-maker" / "browser-profile"
        try:
            profile.mkdir(parents=True, exist_ok=True)
            kwargs = {"stdout": subprocess.DEVNULL,
                      "stderr": subprocess.DEVNULL,
                      "stdin": subprocess.DEVNULL}
            if os.name == "nt":
                kwargs["creationflags"] = getattr(
                    subprocess, "CREATE_NO_WINDOW", 0)
            return subprocess.Popen(
                [exe, f"--app={url}", "--window-size=1180,820",
                 f"--user-data-dir={profile}", "--no-first-run",
                 "--disable-extensions"], **kwargs)
        except Exception:
            continue
    raise RuntimeError("no Edge/Chrome app-window browser found")


def main(argv=None):
    server = ThreadingHTTPServer(("127.0.0.1", 0), make_handler())
    url = "http://127.0.0.1:%d/" % server.server_address[1]
    threading.Thread(target=server.serve_forever, daemon=True).start()
    global _last_ping
    _last_ping = time.time()
    try:
        proc = _open_window(url)
    except Exception:
        server.shutdown()
        server.server_close()
        raise
    if proc is None:  # pywebview 窗口已关闭
        server.shutdown()
        server.server_close()
        return 0
    # 等窗口心跳: 冷启动/杀毒扫描时浏览器可能 >20s 才打开页面,
    # 首个心跳前给 120s (旧逻辑 20s 无心跳就关服务器, 窗口断连);
    # Edge/Chrome 把 --app 转发给已运行的同 profile 进程时启动器
    # 会立刻退出, 不能据此关服务器。心跳停 20s 才判定窗口已关。
    started = time.time()
    first_ping = _last_ping
    proc_exited_at = None
    while True:
        time.sleep(1)
        now = time.time()
        seen_ping = _last_ping > first_ping
        if proc.poll() is not None and proc_exited_at is None:
            proc_exited_at = now
        if seen_ping and now - _last_ping > 20:
            break
        if not seen_ping and proc_exited_at is not None \
                and now - proc_exited_at > 15:
            break
        if not seen_ping and now - started > 120:
            break
    server.shutdown()
    server.server_close()
    return 0


def self_test():
    html = render_html()
    assert "__UI_JSON__" not in html and "AI Sheet Maker" in html
    status, payload = handle_api("/api/generate", {
        "prompt": "销售报表，带利润率和柱状图", "use_model": False})
    assert status == 200, payload
    raw = base64.b64decode(payload["data_b64"])
    assert raw[:2] == b"PK" and payload["preview"]["rows"]
    doc = payload["doc"]
    doc["sheets"][0]["rows"][0][2] = 999
    status, out = handle_api("/api/export", {"doc": doc})
    assert status == 200, out
    assert base64.b64decode(out["data_b64"])[:2] == b"PK"
    status, opened = handle_api("/api/import", {
        "filename": "销售.xlsx", "data_b64": out["data_b64"]})
    assert status == 200, opened
    assert opened["doc"]["sheets"][0]["rows"]
    status, opened = handle_api("/api/import", {
        "filename": "成绩.csv",
        "data_b64": base64.b64encode(
            "姓名,语文\n张伟,90\n".encode()).decode()})
    assert status == 200, opened
    assert opened["doc"]["sheets"][0]["rows"][0][1] == 90
    print("self-test OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
