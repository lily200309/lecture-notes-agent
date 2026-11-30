# -*- coding: utf-8 -*-
"""本地 HTTP 服务：配置向导、上传界面、识别与生成接口。"""
import json
import sys
import threading
import urllib.error
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from . import config
from .docgen import generate
from .vision import recognize

WEB_DIR = Path(__file__).resolve().parent.parent / "web"
handler_log = print


class Handler(BaseHTTPRequestHandler):
    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _file(self, name, ctype):
        p = WEB_DIR / name
        self._send(200, p.read_text(encoding="utf-8"), ctype)

    def do_GET(self):
        cfg = config.load_config()
        path = self.path.split("?")[0]
        if path == "/":
            self._file("setup.html" if not config.is_configured(cfg) else "index.html", "text/html; charset=utf-8")
        elif path == "/app":
            self._file("index.html", "text/html; charset=utf-8")
        elif path == "/setup":
            self._file("setup.html", "text/html; charset=utf-8")
        elif path == "/api/config":
            safe = {k: cfg.get(k, "") for k in ("api_base", "model", "output_dir", "port")}
            safe["api_key_set"] = bool(cfg.get("api_key", "").strip())
            safe["configured"] = config.is_configured(cfg)
            self._send(200, json.dumps(safe, ensure_ascii=False))
        elif path == "/api/next":
            out = cfg.get("output_dir", "")
            self._send(200, json.dumps({"next_index": config.next_index(out) if out else 1}, ensure_ascii=False))
        else:
            self._send(404, json.dumps({"error": "not found"}, ensure_ascii=False))

    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8"))
            if self.path == "/api/config":
                cfg = config.load_config()
                for k in ("api_key", "api_base", "model", "output_dir", "port"):
                    if k in body and str(body[k]).strip():
                        cfg[k] = body[k]
                config.save_config(cfg)
                self._send(200, json.dumps({"ok": True, "configured": config.is_configured(cfg)}, ensure_ascii=False))
                return
            if self.path == "/api/reset":
                cfg = config.load_config()
                cfg["api_key"] = ""
                cfg["output_dir"] = ""
                config.save_config(cfg)
                self._send(200, json.dumps({"ok": True}, ensure_ascii=False))
                return
            if self.path == "/api/template":
                # 保存用户上传的模板（base64）
                import base64
                data = body.get("data", "")
                raw = data.split(",", 1)[-1]
                p = config.app_dir() / "模板.docx"
                p.write_bytes(base64.b64decode(raw))
                self._send(200, json.dumps({"ok": True, "path": str(p)}, ensure_ascii=False))
                return
            if self.path != "/api/process":
                self._send(404, json.dumps({"error": "not found"}, ensure_ascii=False))
                return

            cfg = config.load_config()
            if not config.is_configured(cfg):
                self._send(400, json.dumps({"error": "请先完成初始设置"}, ensure_ascii=False))
                return
            images = body.get("images", [])
            if not images:
                self._send(400, json.dumps({"error": "请至少上传一张图片"}, ensure_ascii=False))
                return
            idx = body.get("index")
            idx = int(idx) if idx not in (None, "") else None
            handler_log(f"[处理] {len(images)} 张图片，序号={idx or '自动'}")
            fields = recognize(images)
            template = config.TEMPLATE_PATH if config.TEMPLATE_PATH.exists() else None
            result = generate(fields, cfg["output_dir"], idx, template)
            handler_log(f"[完成] {result['path']}")
            self._send(200, json.dumps({"ok": True, "fields": fields, **result}, ensure_ascii=False))
        except urllib.error.HTTPError as e:
            self._send(502, json.dumps({"error": f"识别接口错误 {e.code}：{e.read().decode('utf-8', 'replace')[:300]}"}, ensure_ascii=False))
        except Exception as e:
            self._send(500, json.dumps({"error": str(e)}, ensure_ascii=False))

    def log_message(self, fmt, *args):
        pass


def run(port=None, open_browser=True):
    cfg = config.load_config()
    p = int(port or cfg.get("port", 8765))
    server = ThreadingHTTPServer(("127.0.0.1", p), Handler)
    url = f"http://127.0.0.1:{p}/"
    print("=" * 50)
    print("听课记录智能体 已启动")
    print(f"打开浏览器：{url}")
    print("关闭此窗口即停止服务")
    print("=" * 50)
    if open_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止")
