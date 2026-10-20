# -*- coding: utf-8 -*-
"""Local web server for the Jounce bumper (JB) static report tool.

Serves a single page on 127.0.0.1, accepts an uploaded workbook plus the free
height and Spec control points, builds the report with report_core and hands
the finished .xlsx back as a browser download. Nothing leaves this machine.
"""
import argparse
import base64
import json
import logging
import os
import socket
import sys
import tempfile
import threading
import time
import uuid
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

ROOT = os.path.dirname(os.path.abspath(__file__))
WEB = os.path.join(ROOT, "web")
TMP = os.path.join(ROOT, "tmp")
LOG = os.path.join(ROOT, "app.log")
URL_FILE = os.path.join(ROOT, "url.txt")
MAX_UPLOAD = 40 * 1024 * 1024
PENDING = {}
PENDING_TTL = 30 * 60
SHUTDOWN = threading.Event()

logging.basicConfig(
    filename=LOG, level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s", encoding="utf-8")


def emit(message):
    """print() is unavailable (and raises) under pythonw.exe, where stdout is None."""
    try:
        if sys.stdout is not None:
            print(message, flush=True)
    except Exception:  # noqa: BLE001
        pass


_CORE = None


def get_core():
    """Import the workbook builder on first use (openpyxl costs ~1 s)."""
    global _CORE
    if _CORE is None:
        import report_core as _module
        _CORE = _module
    return _CORE


def publish_url(url, lan_url=None):
    """Hand the real URL to the launcher, which opens the browser for us."""
    try:
        with open(URL_FILE, "w", encoding="utf-8") as fh:
            fh.write(url + "\n")
            if lan_url:
                fh.write(lan_url + "\n")
    except OSError:
        logging.exception("cannot write url file")
    logging.info("url %s", url)


def cleanup_pending():
    now = time.time()
    for token, item in list(PENDING.items()):
        if now - item["time"] > PENDING_TTL:
            PENDING.pop(token, None)


class Handler(BaseHTTPRequestHandler):
    server_version = "JBReport/1.0"

    def log_message(self, fmt, *args):
        logging.info("%s %s", self.address_string(), fmt % args)

    def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, code, obj):
        self._send(code, json.dumps(obj, ensure_ascii=False))

    def do_GET(self):
        path = self.path.split("?")[0]
        if path in ("/", "/index.html"):
            return self._serve_file(os.path.join(WEB, "index.html"), "text/html; charset=utf-8")
        if path.startswith("/web/"):
            name = os.path.basename(path)
            target = os.path.join(WEB, name)
            if os.path.isfile(target):
                ctype = "text/javascript; charset=utf-8" if name.endswith(".js") else \
                        "text/css; charset=utf-8" if name.endswith(".css") else \
                        "image/svg+xml" if name.endswith(".svg") else "application/octet-stream"
                return self._serve_file(target, ctype)
        if path.startswith("/download/"):
            cleanup_pending()
            item = PENDING.get(path.rsplit("/", 1)[-1])
            if not item:
                return self._json(404, {"ok": False, "error": "链接已过期，请重新生成"})
            from urllib.parse import quote
            name = quote(item["name"])
            return self._send(
                200, item["data"], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                {"Content-Disposition": f"attachment; filename*=UTF-8''{name}"})
        if path == "/api/ping":
            return self._json(200, {"ok": True})
        if path == "/favicon.ico":
            return self._send(204, b"")
        self._json(404, {"ok": False, "error": "not found"})

    def _serve_file(self, path, ctype):
        try:
            with open(path, "rb") as fh:
                data = fh.read()
        except OSError:
            return self._json(404, {"ok": False, "error": "missing file"})
        self._send(200, data, ctype)

    def do_POST(self):
        path = self.path.split("?")[0]
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length > MAX_UPLOAD * 2:
            return self._json(413, {"ok": False, "error": "文件太大"})
        raw = self.rfile.read(length) if length else b""

        if path == "/api/generate":
            return self._generate(raw)
        if path == "/api/shutdown":
            SHUTDOWN.set()
            self._json(200, {"ok": True})
            threading.Thread(target=self.server.shutdown, daemon=True).start()
            return
        self._json(404, {"ok": False, "error": "not found"})

    def _generate(self, raw):
        try:
            req = json.loads(raw.decode("utf-8"))
            name = str(req.get("filename") or "upload.xlsx")
            data = base64.b64decode(req.get("data") or "")
            h0 = float(req.get("h0"))
            spec = req.get("spec") or []
        except Exception as exc:  # noqa: BLE001
            return self._json(400, {"ok": False, "error": f"请求格式不对：{exc}"})

        if not name.lower().endswith(".xlsx"):
            return self._json(400, {"ok": False, "error": "只支持 .xlsx 文件"})
        if len(data) > MAX_UPLOAD:
            return self._json(400, {"ok": False, "error": "文件超过 40 MB"})

        os.makedirs(TMP, exist_ok=True)
        workdir = tempfile.mkdtemp(prefix="job-", dir=TMP)
        try:
            src = os.path.join(workdir, "input.xlsx")
            with open(src, "wb") as fh:
                fh.write(data)
            out_name = os.path.splitext(os.path.basename(name))[0] + "-剩余高度.xlsx"
            dst = os.path.join(workdir, out_name)
            rc = get_core()          # imported lazily so the page opens instantly
            payload = rc.build_report(src, dst, h0, spec)
            token = uuid.uuid4().hex
            with open(dst, "rb") as fh:
                PENDING[token] = dict(name=out_name, data=fh.read(), time=time.time())
            cleanup_pending()
            logging.info("built %s (%d bytes) from %s", out_name,
                         len(PENDING[token]["data"]), name)
            return self._json(200, {"ok": True, "payload": payload,
                                    "download": f"/download/{token}",
                                    "filename": out_name})
        except Exception as exc:  # noqa: BLE001
            if type(exc).__name__ == "ReportError":
                return self._json(400, {"ok": False, "error": str(exc)})
            logging.exception("generation failed")
            return self._json(500, {"ok": False, "error": f"处理失败：{exc}"})
        finally:
            for f in os.listdir(workdir):
                try:
                    os.remove(os.path.join(workdir, f))
                except OSError:
                    pass
            try:
                os.rmdir(workdir)
            except OSError:
                pass


def free_port(start=8765, tries=30):
    for port in range(start, start + tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    raise SystemExit("no free port found")


def find_running(start=8765, tries=30):
    """Return the port of an already running instance, if any.

    A plain socket probe keeps this fast: urlopen would wait out its timeout on
    every closed port and delay startup by several seconds.
    """
    for port in range(start, start + tries):
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        sock.settimeout(0.05)
        try:
            if sock.connect_ex(("127.0.0.1", port)) == 0 and _is_ours(port):
                return port
        except OSError:
            continue
        finally:
            sock.close()
    return None


def _is_ours(port, timeout=0.5):
    """Make sure the port belongs to this tool and not to some other program."""
    import urllib.request
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/ping",
                                    timeout=timeout) as resp:
            return resp.status == 200
    except Exception:  # noqa: BLE001
        return False


def open_browser(url):
    """Best effort only: the launcher opens the URL from url.txt."""
    try:
        webbrowser.open(url)
    except Exception:  # noqa: BLE001
        logging.exception("webbrowser.open failed")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=0)
    ap.add_argument("--host", default="127.0.0.1",
                    help="127.0.0.1 = 仅本机；0.0.0.0 = 允许局域网访问")
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--open", action="store_true",
                    help="从控制台直接运行时，自己试着打开浏览器")
    args = ap.parse_args()

    running = find_running()
    if running:
        url = f"http://127.0.0.1:{running}/"
        emit(f"already running at {url}")
        logging.info("already running at %s", url)
        publish_url(url)
        if args.open and not args.no_browser:
            open_browser(url)
        return

    port = args.port or free_port()
    httpd = ThreadingHTTPServer((args.host, port), Handler)
    local = "127.0.0.1" if args.host in ("0.0.0.0", "::") else args.host
    url = f"http://{local}:{port}/"
    logging.info("serving %s (host=%s)", url, args.host)
    emit(f"serving {url}")
    lan_url = None
    if args.host == "0.0.0.0":
        try:
            with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
                s.connect(("8.8.8.8", 80))
                lan = s.getsockname()[0]
            lan_url = f"http://{lan}:{port}/"
            emit(f"局域网访问：{lan_url}")
            logging.info("lan url %s", lan_url)
        except OSError:
            pass
    publish_url(url, lan_url)
    if args.open and not args.no_browser:
        threading.Timer(0.8, lambda: open_browser(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()
        try:
            os.remove(URL_FILE)
        except OSError:
            pass
        logging.info("server stopped")


if __name__ == "__main__":
    main()
