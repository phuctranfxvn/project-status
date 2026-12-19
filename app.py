# /// script
# requires-python = ">=3.9"
# dependencies = ["openpyxl", "pystray", "pillow"]
# ///
"""Tiến độ dự án Forge: chạy như một ứng dụng trên máy.

- Server chỉ nghe trên 127.0.0.1, phục vụ index.html và lấy dữ liệu TMS thay cho trình duyệt
  (Python gọi TMS nên không bị trình duyệt chặn CORS; TMS không cần cấu hình gì).
- Icon trên thanh taskbar / menu bar: Mở báo cáo, Thoát. Khởi động xong tự mở trình duyệt.
- Đăng nhập (Basic auth + tài khoản TMS) nhập trên trang web; tick "Ghi nhớ" thì lưu vào connection.conf.
- Chạy lần hai khi đang chạy: chỉ mở lại trang của bản đang chạy.

Chạy:  uv run app.py            (cài icon ứng dụng: python3 install.py)
       uv run app.py --no-tray  (không có icon, tắt bằng Ctrl+C hoặc nút "Tắt service" trên trang)
"""
import argparse
import base64
import configparser
import io
import json
import logging
import os
import secrets
import sys
import threading
import time
import urllib.parse
import urllib.request
import webbrowser
from http import cookies
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import export_forge_tickets as efx

HERE = os.path.dirname(os.path.abspath(__file__))
APP_ID = "project-status"
PORT = 8765  # cổng cố định để lần chạy sau tìm thấy bản đang chạy
STATE_DIR = os.path.join(os.path.expanduser("~"), ".project-status")
INSTANCE = os.path.join(STATE_DIR, "instance.json")
CONF = os.path.join(HERE, "connection.conf")
CONF_KEYS = ["url", "database", "http_user", "http_pass", "tms_user", "tms_pass"]
SECRET_KEYS = {"http_pass", "tms_pass"}
log = logging.getLogger(APP_ID)


def read_conf():
    if not os.path.exists(CONF):
        return {}
    try:
        return {k: v for k, v in efx.load_conf(CONF).items() if k in CONF_KEYS}
    except (OSError, configparser.Error):
        return {}


def write_conf(c):
    with open(CONF, "w", encoding="utf-8") as f:
        f.writelines(f"{k} = {c.get(k, '')}\n" for k in CONF_KEYS)
    os.chmod(CONF, 0o600)


class App:
    """Trạng thái dùng chung: phiên TMS đang đăng nhập (một người dùng trên máy này)."""

    def __init__(self):
        self.token = secrets.token_urlsafe(24)
        self.lock = threading.Lock()  # xmlrpc.client không an toàn khi gọi song song
        self.odoo = None
        self.conf = {}
        self.user_name = ""
        self.port = PORT
        self.stop = None

    def state(self):
        saved = read_conf()
        cur = self.conf or saved
        return {
            "loggedIn": self.odoo is not None, "userName": self.user_name,
            "conf": {k: cur.get(k, "") for k in CONF_KEYS if k not in SECRET_KEYS},
            "savedPass": {k: bool(saved.get(k)) for k in SECRET_KEYS},
        }

    def login(self, form):
        saved = read_conf()
        c = {k: (form.get(k) or "").strip() for k in CONF_KEYS}
        for k in SECRET_KEYS:  # bỏ trống mật khẩu = dùng mật khẩu đã lưu
            if not c[k] and saved.get(k) and saved.get("url") == c["url"]:
                c[k] = saved[k]
        if not c["url"] or not c["database"] or not c["tms_user"]:
            raise efx.ExportError("Cần nhập địa chỉ TMS, database và tài khoản TMS")
        if not c["url"].startswith("https://") and not c["url"].startswith("http://"):
            c["url"] = "https://" + c["url"]
        with self.lock:
            try:
                odoo = efx.Odoo(c)
            except efx.ExportError:
                raise
            except Exception as e:  # lỗi mạng, sai Basic auth (401), sai database…
                raise efx.ExportError(f"Không kết nối được TMS: {friendly(e)}") from e
            me = odoo.read("res.users", [odoo.uid], ["name"])[0]
            self.odoo, self.conf, self.user_name = odoo, c, me["name"]
        if form.get("remember"):
            write_conf(c)
        return self.state()

    def logout(self, forget=False):
        with self.lock:
            self.odoo, self.user_name = None, ""
        if forget and os.path.exists(CONF):
            c = read_conf()
            for k in SECRET_KEYS:
                c[k] = ""
            write_conf(c)
        return self.state()

    def need_odoo(self):
        if not self.odoo:
            raise efx.ExportError("Chưa đăng nhập TMS")
        return self.odoo

    def projects(self):
        with self.lock:
            odoo = self.need_odoo()
            rows = odoo.call("tms.project", "search_read", [("active", "=", True)], fields=["name"], order="name")
        return [r["name"] for r in rows]

    def milestones(self, project):
        with self.lock:
            odoo = self.need_odoo()
            mss = odoo.call("tms.milestone", "search_read", [("project_id.name", "=", project)],
                            fields=["name", "date_start", "date_end", "state"], order="date_start, id")
            state_label = odoo.selection("tms.milestone", "state")
            groups = odoo.call(efx.SUPPORT, "read_group",
                               [("milestone_id", "in", [m["id"] for m in mss])] + efx.CLOSED_FIXED_ONLY,
                               ["milestone_id"], ["milestone_id"], lazy=False) if mss else []
        counts = {g["milestone_id"][0]: g["__count"] for g in groups if g["milestone_id"]}
        return [{"id": m["id"], "name": m["name"], "start": m["date_start"] or "", "end": m["date_end"] or "",
                 "state": m["state"], "stateLabel": state_label.get(m["state"], m["state"]), "done": m["state"] == "done",
                 "count": counts.get(m["id"], 0)} for m in mss]

    def export(self, project, milestone_ids, has_milestone):
        dom = [("project_id.name", "=", project)]
        if milestone_ids:
            dom.append(("milestone_id", "in", [int(i) for i in milestone_ids]))
        if has_milestone:
            dom.append(("milestone_id", "!=", False))
        with self.lock:
            odoo = self.need_odoo()
            names = [m["name"] for m in odoo.read("tms.milestone", [int(i) for i in milestone_ids], ["name"])] if milestone_ids else []
            res = efx.build_workbook(odoo, dom + efx.CLOSED_FIXED_ONLY)
        buf = io.BytesIO()
        res["wb"].save(buf)
        stamp = time.strftime("%Y-%m-%d %H%M%S")
        name = f"{efx.safe(project)}-{efx.safe('+'.join(names) if names else 'all')}-{stamp}.xlsx"
        return {"name": name, "data": base64.b64encode(buf.getvalue()).decode(), "summary": res["summary"], "notes": res["notes"]}


def friendly(e):
    s = str(e)
    if "401" in s:
        return "sai tài khoản Basic auth (HTTPS)"
    if "database" in s.lower() and "not exist" in s.lower():
        return "database không tồn tại"
    return s[:300]


def page_html(app):
    """index.html kèm cấu hình cho chế độ ứng dụng (giống cách export_forge_tickets.py nhúng dữ liệu)."""
    with open(os.path.join(HERE, "index.html"), encoding="utf-8") as f:
        html = f.read()
    tag = "<script>window.__PS_APP__ = " + json.dumps({"version": 1}) + ";</script>\n"
    marker = "<script>\n(() => {"
    return html.replace(marker, tag + marker, 1)


def make_handler(app):
    class Handler(BaseHTTPRequestHandler):
        server_version = "ProjectStatus"

        def log_message(self, fmt, *args):
            log.info("%s %s", self.address_string(), (fmt % args).replace(app.token, "***"))

        # chặn trang web khác gọi vào server này: chỉ nhận Host là chính nó (chống DNS rebinding)
        # và API phải có cookie phiên (SameSite=Strict: trình duyệt không gửi khi trang khác gọi tới)
        def host_ok(self):
            return self.headers.get("Host", "") in (f"127.0.0.1:{app.port}", f"localhost:{app.port}")

        def authed(self):
            c = cookies.SimpleCookie(self.headers.get("Cookie", ""))
            return "ps_token" in c and secrets.compare_digest(c["ps_token"].value, app.token)

        def send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
            data = body if isinstance(body, bytes) else (json.dumps(body, ensure_ascii=False) if not isinstance(body, str) else body).encode()
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            self.wfile.write(data)

        def do_GET(self):
            if not self.host_ok():
                return self.send(403, {"error": "Host không hợp lệ"})
            u = urllib.parse.urlsplit(self.path)
            q = urllib.parse.parse_qs(u.query)
            if u.path == "/api/ping":
                return self.send(200, {"app": APP_ID})
            if u.path == "/":
                t = (q.get("t") or [""])[0]
                if t and secrets.compare_digest(t, app.token):  # mở từ icon: đặt cookie phiên rồi bỏ token khỏi URL
                    return self.send(302, b"", extra={"Location": "/", "Set-Cookie": f"ps_token={app.token}; Path=/; HttpOnly; SameSite=Strict"})
                if not self.authed():
                    return self.send(403, "<meta charset=utf-8><p style='font:16px system-ui;margin:40px'>Mở trang này từ icon "
                                          "<b>Tiến độ dự án</b> trên thanh taskbar / menu bar.</p>", "text/html; charset=utf-8")
                return self.send(200, page_html(app), "text/html; charset=utf-8")
            if u.path == "/holiday.xlsx":
                p = os.path.join(HERE, "holiday.xlsx")
                if not os.path.exists(p):
                    return self.send(404, {"error": "không có holiday.xlsx"})
                with open(p, "rb") as f:
                    return self.send(200, f.read(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                     {"Last-Modified": time.strftime("%a, %d %b %Y %H:%M:%S GMT", time.gmtime(os.path.getmtime(p)))})
            if not u.path.startswith("/api/"):
                return self.send(404, {"error": "không tìm thấy"})
            if not self.authed():
                return self.send(403, {"error": "Phiên không hợp lệ: mở lại trang từ icon trên taskbar"})
            try:
                if u.path == "/api/state":
                    return self.send(200, app.state())
                if u.path == "/api/projects":
                    return self.send(200, {"projects": app.projects()})
                if u.path == "/api/milestones":
                    return self.send(200, {"milestones": app.milestones((q.get("project") or [""])[0])})
            except efx.ExportError as e:
                return self.send(400, {"error": str(e)})
            except Exception as e:
                log.exception("lỗi API")
                return self.send(500, {"error": f"Lỗi khi gọi TMS: {friendly(e)}"})
            return self.send(404, {"error": "không tìm thấy"})

        def do_POST(self):
            if not self.host_ok() or not self.authed():
                return self.send(403, {"error": "Phiên không hợp lệ: mở lại trang từ icon trên taskbar"})
            if "application/json" not in self.headers.get("Content-Type", ""):
                return self.send(415, {"error": "cần JSON"})
            n = int(self.headers.get("Content-Length") or 0)
            try:
                body = json.loads(self.rfile.read(n) or b"{}")
            except ValueError:
                return self.send(400, {"error": "JSON lỗi"})
            path = urllib.parse.urlsplit(self.path).path
            try:
                if path == "/api/login":
                    return self.send(200, app.login(body))
                if path == "/api/logout":
                    return self.send(200, app.logout(bool(body.get("forget"))))
                if path == "/api/export":
                    return self.send(200, app.export(body.get("project") or "", body.get("milestones") or [], bool(body.get("hasMilestone"))))
                if path == "/api/quit":
                    self.send(200, {"ok": True})
                    threading.Timer(0.3, app.stop).start()
                    return None
            except efx.ExportError as e:
                return self.send(400, {"error": str(e)})
            except Exception as e:
                log.exception("lỗi API")
                return self.send(500, {"error": f"Lỗi khi gọi TMS: {friendly(e)}"})
            return self.send(404, {"error": "không tìm thấy"})

    return Handler


def running_instance():
    """Bản đang chạy (nếu có): đọc cổng + token đã ghi và kiểm tra server còn trả lời."""
    try:
        with open(INSTANCE, encoding="utf-8") as f:
            inst = json.load(f)
        with urllib.request.urlopen(f"http://127.0.0.1:{inst['port']}/api/ping", timeout=1.5) as r:
            if json.load(r).get("app") == APP_ID:
                return inst
    except (OSError, ValueError, KeyError):
        pass
    return None


def open_page(port, token):
    webbrowser.open(f"http://127.0.0.1:{port}/?t={token}")


def tray_image():
    """Icon: 3 cột biểu đồ trắng trên nền tím bo góc."""
    from PIL import Image, ImageDraw
    size = 128
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((4, 4, size - 4, size - 4), radius=28, fill=(91, 78, 224, 255))
    for x0, top in ((24, 62), (54, 32), (84, 76)):
        d.rounded_rectangle((x0, top, x0 + 20, 102), radius=4, fill=(255, 255, 255, 255))
    return img


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--no-tray", action="store_true", help="không hiện icon trên taskbar")
    ap.add_argument("--no-browser", action="store_true", help="không tự mở trình duyệt khi khởi động")
    ap.add_argument("--make-icon", metavar="PNG", help="chỉ ghi icon ra file PNG (install.py dùng) rồi thoát")
    args = ap.parse_args()

    if args.make_icon:
        tray_image().resize((256, 256)).save(args.make_icon)
        return

    os.makedirs(STATE_DIR, exist_ok=True)
    logging.basicConfig(filename=os.path.join(STATE_DIR, "app.log"), level=logging.INFO,
                        format="%(asctime)s %(levelname)s %(message)s")
    inst = running_instance()
    if inst:  # đã chạy rồi: chỉ mở lại trang
        open_page(inst["port"], inst["token"])
        return

    app = App()
    try:
        httpd = ThreadingHTTPServer(("127.0.0.1", PORT), make_handler(app))
    except OSError:  # cổng bị chương trình khác chiếm: lấy cổng trống bất kỳ
        httpd = ThreadingHTTPServer(("127.0.0.1", 0), make_handler(app))
    app.port = httpd.server_address[1]
    with open(INSTANCE, "w", encoding="utf-8") as f:
        json.dump({"port": app.port, "token": app.token, "pid": os.getpid()}, f)
    os.chmod(INSTANCE, 0o600)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    log.info("đang chạy tại http://127.0.0.1:%s", app.port)
    print(f"Tiến độ dự án đang chạy tại http://127.0.0.1:{app.port} (log: {STATE_DIR}/app.log)")

    done = threading.Event()
    icon = None

    def stop(*_):
        httpd.shutdown()
        try:
            os.remove(INSTANCE)
        except OSError:
            pass
        if icon is not None:
            icon.stop()
        done.set()

    app.stop = stop
    if not args.no_browser:
        threading.Timer(0.4, open_page, (app.port, app.token)).start()

    if not args.no_tray:
        try:
            import pystray
            icon = pystray.Icon(APP_ID, tray_image(), "Tiến độ dự án", menu=pystray.Menu(
                pystray.MenuItem("Mở báo cáo", lambda *_: open_page(app.port, app.token), default=True),
                pystray.MenuItem(lambda _: f"Đang chạy: 127.0.0.1:{app.port}", None, enabled=False),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("Thoát", stop),
            ))
            icon.run()  # chạy trên luồng chính (bắt buộc trên macOS); trả về khi icon.stop()
            return
        except Exception:  # không có khay hệ thống: vẫn chạy, tắt bằng nút trên trang hoặc Ctrl+C
            log.exception("không hiện được icon trên taskbar")
            icon = None
            print("Không hiện được icon trên taskbar: tắt bằng nút \"Tắt service\" trên trang hoặc Ctrl+C")
    try:
        done.wait()
    except KeyboardInterrupt:
        stop()


if __name__ == "__main__":
    main()
