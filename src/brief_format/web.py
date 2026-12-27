"""網頁介面：只用標準函式庫，沒有帳號、沒有資料庫、不連外。

每次請求在獨立子程序內排版，檔案只存在該次的暫存資料夾，回應後立即刪除，也不寫進紀錄。
"""

from __future__ import annotations

import base64
import json
import os
import subprocess
import sys
import tempfile
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

MAX_BODY = 20 * 1024 * 1024
TIMEOUT = 90
PDF_TIMEOUT = 900  # 含排隊等 Word 的時間
_PAGE = Path(__file__).with_name("index.html")
_SLOTS = threading.BoundedSemaphore(int(os.environ.get("BRIEF_FORMAT_WORKERS", "2")))
_FLAGS = {"allow_pending": "--allow-pending", "allow_renumber": "--allow-renumber",
          "no_autonumber": "--no-autonumber", "constitutional": "--constitutional", "tw_kai": "--font=tw-kai",
          "keep_size": "--keep-size", "pdf": "--pdf"}
_HEADERS = {
    "Cache-Control": "no-store",
    "X-Content-Type-Options": "nosniff",
    "X-Frame-Options": "DENY",
    "Referrer-Policy": "no-referrer",
    "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; "
                               "connect-src 'self'; img-src data:; base-uri 'none'; form-action 'none'",
}


def _child_env() -> dict:
    env = dict(os.environ)
    root = str(Path(__file__).resolve().parent.parent)
    env["PYTHONPATH"] = os.pathsep.join([root] + ([env["PYTHONPATH"]] if env.get("PYTHONPATH") else []))
    env["PYTHONIOENCODING"] = "utf-8"
    return env


def run_job(action: str, body: bytes, flags: list[str], config: str | None) -> dict:
    with tempfile.TemporaryDirectory(prefix="brief-format-web-") as tmp:
        source = Path(tmp) / ("書狀.txt" if action == "build" else "書狀.docx")
        output = Path(tmp) / "成品.docx"
        source.write_bytes(body)
        command = [sys.executable, "-m", "brief_format", action, str(source), str(output), "--json", *flags]
        if config:
            command += ["--config", config]
        limit = PDF_TIMEOUT if "--pdf" in flags else TIMEOUT
        try:
            done = subprocess.run(command, capture_output=True, timeout=limit, env=_child_env(), cwd=tmp)
            answer = json.loads(done.stdout.decode("utf-8"))
        except subprocess.TimeoutExpired:
            return {"ok": False, "error": f"處理超過 {limit} 秒，已停止。"}
        except ValueError:
            return {"ok": False, "error": "排版程式沒有正常結束。"}
        for key in ("error", "report", "pdf_error"):
            if answer.get(key):
                answer[key] = answer[key].replace(tmp + os.sep, "")
        answer.pop("output", None)
        if answer.get("ok"):
            answer["docx"] = base64.b64encode(output.read_bytes()).decode("ascii")
        if answer.pop("pdf", None):
            answer["pdf"] = base64.b64encode(output.with_suffix(".pdf").read_bytes()).decode("ascii")
        return answer


class Handler(BaseHTTPRequestHandler):
    server_version = "brief-format"
    sys_version = ""
    timeout = 60
    config: str | None = None

    def log_message(self, *args):  # 不記錄請求，避免留下案件資訊
        pass

    def _send(self, status: int, body: bytes, kind: str) -> None:
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        for name, value in _HEADERS.items():
            self.send_header(name, value)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, status: int, value: dict) -> None:
        if status >= 400:
            self.close_connection = True
        self._send(status, json.dumps(value, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def do_GET(self):  # noqa: N802
        path = urlsplit(self.path).path
        if path == "/":
            self._send(200, _PAGE.read_bytes(), "text/html; charset=utf-8")
        elif path == "/healthz":
            self._json(200, {"ok": True})
        else:
            self._json(404, {"ok": False, "error": "找不到頁面"})

    def do_POST(self):  # noqa: N802
        url = urlsplit(self.path)
        action = {"/api/build": "build", "/api/format": "format"}.get(url.path)
        if not action:
            return self._json(404, {"ok": False, "error": "找不到頁面"})
        # 自訂標頭會讓瀏覽器對跨站請求先行詢問，而本服務不回應詢問，等於只接受自己的頁面。
        if self.headers.get("X-Brief-Format") != "1":
            return self._json(403, {"ok": False, "error": "請從本服務的網頁操作"})
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError:
            return self._json(411, {"ok": False, "error": "缺少檔案長度"})
        if not 0 < length <= MAX_BODY:
            return self._json(413, {"ok": False, "error": "內容是空的，或超過 20 MB"})
        body = self.rfile.read(length)
        if len(body) != length:
            return self._json(400, {"ok": False, "error": "檔案沒有傳完整"})
        query = parse_qs(url.query)
        flags = [flag for key, flag in _FLAGS.items() if query.get(key) == ["1"]]
        only = {"build": "--keep-size", "format": "--allow-pending"}[action]
        flags = [flag for flag in flags if flag != only]  # 另一種輸入才有的選項
        if "--allow-renumber" in flags and "--no-autonumber" in flags:
            return self._json(400, {"ok": False, "error": "「照順序重編」和「保留手打編號」只能選一個"})
        if not _SLOTS.acquire(timeout=30):
            return self._json(503, {"ok": False, "error": "目前使用的人較多，請稍後再試"})
        try:
            answer = run_job(action, body, flags, self.config)
        finally:
            _SLOTS.release()
        return self._json(200 if answer.get("ok") else 422, answer)


def make_server(host: str, port: int, config: str | None = None) -> ThreadingHTTPServer:
    handler = type("ConfiguredHandler", (Handler,), {"config": str(Path(config).resolve()) if config else None})
    server = ThreadingHTTPServer((host, port), handler)
    server.daemon_threads = True
    return server


def serve(host: str, port: int, config: str | None = None) -> int:
    if config:
        from brief_format import office_profile
        try:
            office_profile.load_office_profile(config)
        except office_profile.OfficeProfileError as exc:
            print(f"停止：事務所設定檔有問題：{exc}", file=sys.stderr)
            return 2
    server = make_server(host, port, config)
    print(f"書狀排版已啟動：http://{host}:{server.server_address[1]}　（Ctrl+C 結束）", flush=True)
    if host not in ("127.0.0.1", "localhost", "::1"):
        print("提醒：這個服務沒有登入機制，請只開在事務所內網或 VPN 內。", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
    return 0
