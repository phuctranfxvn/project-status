# /// script
# requires-python = ">=3.9"
# dependencies = ["openpyxl", "playwright"]
# ///
"""Export dữ liệu tiến độ từ TMS ra xlsx (cùng định dạng file export tms.forge.ticket của TMS).

Dữ liệu căn cứ vào support ticket (tms.support.ticket):
- lọc support ticket theo project / milestone của support ticket;
- mỗi forge ticket của support ticket là một dòng;
- support ticket chưa có forge ticket vẫn có một dòng, state = "No Forge Ticket";
- milestone và ngày milestone lấy theo support ticket;
- ticket Closed (support hoặc forge) chỉ lấy khi resolution = Fixed;
- giờ đã dùng tách theo job type của working hour (mọi người ghi giờ):
    time_spent_dev      = Development / Unit test
    time_spent_fc       = Functional tests
    time_spent_analysis = Analysis / Specifications (chỉ để theo dõi, không tính vào budget)
  giờ ghi thẳng trên support ticket (không có forge ticket) cộng vào forge ticket đầu tiên của support đó;
- time_spent_dev_std / time_spent_fc_std = giờ chuẩn = giờ thực ÷ EI, EI lấy từ bảng User EI
  (user_ei_ids) của project: đúng user, valid_from <= ngày ghi giờ, ưu tiên dòng có job type trùng,
  lấy dòng valid_from gần nhất; không có cấu hình thì EI = 1;
- dev_fc_budget = tỷ lệ budget Dev + FC so với workload của support ticket, đọc từ description của project
  (dòng "dev_fc_budget: 100%"); không có thì 100%;
- developer_id = developer_id, riêng ticket WIP chưa có developer_id thì lấy owner_id (Assignee).
- sheet "Working Hours": giờ mọi thành viên ghi cho project (tms.working.hour theo project_id, mọi job type)
  trong WH_DAYS ngày gần nhất, cộng theo user, ngày và activity (this_project = 1); kèm giờ cùng những người đó
  ghi cho project khác hoặc không thuộc project nào, ví dụ Days Off (this_project = 0).
  Báo cáo dùng để tính % thời gian dành cho dự án và cho biết phần còn lại đi đâu.
  Cột no_work = 1 khi activity nằm trong no_work_activity_ids của project (dòng "no_work_activity_ids = 11157, 8457"
  trong description), tức giờ ghi vào activity "không có việc".

Chạy:
    uv run export_forge_tickets.py --project kyodo-sojitz            # hỏi chọn milestone hiện hành
    uv run export_forge_tickets.py --project kyodo-sojitz --all      # cả project, không hỏi
    uv run export_forge_tickets.py --project kyodo-sojitz --all --has-milestone
    uv run export_forge_tickets.py --project kyodo-sojitz --milestone "kyodo-sojitz 1.0" -o out.xlsx
    uv run export_forge_tickets.py --project kyodo-sojitz --view     # tạo file html báo cáo (đã nhúng dữ liệu) và mở bằng trình duyệt
    uv run export_forge_tickets.py --project kyodo-sojitz --export   # xuất báo cáo PDF (giống nút "Xuất PDF" trên trang)
    uv run export_forge_tickets.py --project kyodo-sojitz --view --export
    uv run export_forge_tickets.py --domain "[('project_id.name','=','kyodo-sojitz')]"   # domain trên tms.support.ticket

Đọc thông tin kết nối từ connection.conf (url, database, http_user, http_pass, tms_user, tms_pass).
Script chỉ đọc dữ liệu, không ghi gì lên TMS.
"""
import argparse
import ast
import base64
import configparser
import datetime as dt
import io
import json
import os
import pathlib
import re
import sys
import tempfile
import webbrowser
import xmlrpc.client
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
FORGE = "tms.forge.ticket"
SUPPORT = "tms.support.ticket"
CHUNK = 500
NO_FORGE = "No Forge Ticket"  # state ghi cho support ticket chưa có forge ticket

# thứ tự cột giống file export mẫu, thêm developer và trạng thái support ở cuối
COLUMNS = [
    "id", "name", "project_id", "milestone_id", "summary", "time_spent", "time_spent_dev",
    "tms_support_ticket_id/name", "tms_support_ticket_id/workload", "development_time", "state",
    "milestone_id/date_start", "milestone_id/date_end", "wip_start", "developer_id",
    "tms_support_ticket_id/state", "time_spent_dev_std", "time_spent_fc", "time_spent_fc_std",
    "time_spent_analysis", "dev_fc_budget", "url", "tms_support_ticket_id/url",
]
JOB_DEV, JOB_FC, JOB_ANALYSIS = "development", "functional", "analysis"  # code của tms.job.type
JOB_KEY = {JOB_DEV: "dev", JOB_FC: "fc", JOB_ANALYSIS: "ana"}

WH_DAYS = 31  # số ngày working hour lấy về cho sheet "Working Hours" (báo cáo chọn 7 ngày làm việc gần nhất)
class ExportError(Exception):
    """Lỗi có thông báo cho người dùng (CLI in ra rồi thoát, app trả về trang web)."""


CLOSED_FIXED_ONLY = ["|", ("state", "!=", "closed"), ("resolution", "=", "fixed")]


def load_conf(path):
    cp = configparser.ConfigParser()
    with open(path, encoding="utf-8") as f:
        cp.read_string("[c]\n" + f.read())
    return cp["c"]


class Odoo:
    def __init__(self, c):
        auth = None
        if c.get("http_user"):
            auth = "Basic " + base64.b64encode(f"{c['http_user']}:{c.get('http_pass', '')}".encode()).decode()

        class Transport(xmlrpc.client.SafeTransport):
            def send_headers(self, conn, headers):
                if auth:
                    headers.append(("Authorization", auth))
                super().send_headers(conn, headers)

        url = c["url"].rstrip("/")
        self.url = url
        self.db, self.pwd = c["database"], c["tms_pass"]
        common = xmlrpc.client.ServerProxy(url + "/xmlrpc/2/common", transport=Transport())
        self.uid = common.authenticate(self.db, c["tms_user"], self.pwd, {})
        if not self.uid:
            raise ExportError("Đăng nhập TMS thất bại: kiểm tra tài khoản / mật khẩu TMS")
        self.obj = xmlrpc.client.ServerProxy(url + "/xmlrpc/2/object", transport=Transport(), allow_none=True)

    def call(self, model, method, *args, **kw):
        return self.obj.execute_kw(self.db, self.uid, self.pwd, model, method, list(args), kw)

    def read(self, model, ids, fields):
        out = []
        ids = list(ids)
        for i in range(0, len(ids), CHUNK):
            out += self.call(model, "read", ids[i:i + CHUNK], fields=fields)
        return out

    def selection(self, model, field):
        return dict(self.call(model, "fields_get", [field], attributes=["selection"])[field]["selection"])


def m2o_name(v):
    return v[1] if v else None


def m2o_id(v):
    return v[0] if v else None


def to_date(s):
    return dt.datetime.strptime(s, "%Y-%m-%d") if s else None


def to_datetime(s, tz):
    # Odoo lưu datetime theo UTC; file export của TMS hiển thị theo múi giờ của user
    if not s:
        return None
    d = dt.datetime.strptime(s, "%Y-%m-%d %H:%M:%S").replace(tzinfo=dt.timezone.utc)
    return d.astimezone(tz).replace(tzinfo=None)


def choose_milestones(odoo, project):
    """Liệt kê milestone hiện hành (chưa Done) của project và hỏi người dùng chọn."""
    if not odoo.call("tms.project", "search", [("name", "=", project)], limit=1):
        sys.exit(f"Không tìm thấy project '{project}' trên TMS")
    mss = odoo.call("tms.milestone", "search_read", [("project_id.name", "=", project), ("state", "!=", "done")],
                    fields=["name", "date_start", "date_end", "state"], order="date_start, id")
    if not mss:
        sys.exit(f"Project '{project}' không có milestone hiện hành nào (tất cả đã Done). Dùng --all để lấy cả project.")
    state_label = odoo.selection("tms.milestone", "state")
    groups = odoo.call(SUPPORT, "read_group", [("milestone_id", "in", [m["id"] for m in mss])] + CLOSED_FIXED_ONLY,
                       ["milestone_id"], ["milestone_id"], lazy=False)
    counts = {g["milestone_id"][0]: g["__count"] for g in groups if g["milestone_id"]}

    print(f"Milestone hiện hành của {project}:")
    for i, m in enumerate(mss, 1):
        print(f"  {i}. {m['name']:<30} {m['date_start'] or '?'} → {m['date_end'] or '?'}  "
              f"[{state_label.get(m['state'], m['state'])}]  {counts.get(m['id'], 0)} support ticket")
    if not sys.stdin.isatty():
        sys.exit("Không chạy tương tác được: dùng --milestone hoặc --all")
    while True:
        ans = input("Chọn milestone (vd 1 hoặc 1,3 hoặc 'a' = tất cả ở trên): ").strip().lower()
        if ans in ("a", "all", "*"):
            return mss
        try:
            picks = sorted({int(x) for x in ans.replace(" ", ",").split(",") if x})
            if picks and all(1 <= k <= len(mss) for k in picks):
                return [mss[k - 1] for k in picks]
        except ValueError:
            pass
        print(f"  Nhập số từ 1 đến {len(mss)}, cách nhau bằng dấu phẩy, hoặc 'a'.")


def build_domain(args, odoo):
    """Domain trên tms.support.ticket."""
    if args.domain:
        return ast.literal_eval(args.domain) + CLOSED_FIXED_ONLY
    dom = []
    if args.project:
        dom.append(("project_id.name", "=", args.project))
    if args.milestone:
        dom.append(("milestone_id.name", "ilike", args.milestone))
    elif args.project and not args.all:
        picked = choose_milestones(odoo, args.project)
        print("Export: " + ", ".join(m["name"] for m in picked))
        dom.append(("milestone_id", "in", [m["id"] for m in picked]))
        args.picked = [m["name"] for m in picked]
    if args.has_milestone:
        dom.append(("milestone_id", "!=", False))
    if not dom:
        sys.exit("Cần --project, --milestone hoặc --domain")
    return dom + CLOSED_FIXED_ONLY


def safe(name):
    # bỏ ký tự không dùng được trong tên file, gộp khoảng trắng thừa
    return " ".join("".join("_" if ch in '\\/:*?"<>|' else ch for ch in str(name)).split())


def default_filename(args, records):
    """[Tên Project]-[Milestone]-[yyyy-mm-dd HHMMSS] (chưa có đuôi), ghi ở thư mục hiện tại."""
    projects = sorted({m2o_name(r["project_id"]) for r in records} - {None})
    project = args.project or ("+".join(projects) if len(projects) <= 3 else "nhieu-project")
    names = getattr(args, "picked", None)
    if names:
        milestone = "+".join(names)
    elif args.milestone:
        milestone = args.milestone
    else:
        milestone = "all"
    return os.path.join(os.getcwd(), f"{safe(project)}-{safe(milestone)}-{dt.datetime.now():%Y-%m-%d %H%M%S}")


def developer(t):
    """developer_id; ticket WIP chưa có developer_id thì lấy owner_id (Assignee)."""
    if t["developer_id"]:
        return t["developer_id"]
    if t["state"] == "wip":
        return t["owner_id"]
    return False


def parse_budget(desc):
    """Tỷ lệ budget Dev + FC trong description của project ("dev_fc_budget: 80%" hoặc "0.8"); None nếu không có."""
    text = re.sub(r"<[^>]+>", " ", desc or "").replace("&nbsp;", " ")
    m = re.search(r"dev_fc_budget\s*[:=]\s*([0-9]+(?:[.,][0-9]+)?)\s*(%?)", text, re.I)
    if not m:
        return None
    v = float(m.group(1).replace(",", "."))
    return v / 100 if m.group(2) or v > 3 else v


def parse_ids(desc, key):
    """Danh sách id trong description của project, ví dụ "no_work_activity_ids = 11157, 8457"."""
    text = re.sub(r"<[^>]+>", " ", desc or "").replace("&nbsp;", " ")
    m = re.search(key + r"\s*[:=]\s*([0-9][0-9,;\s]*)", text, re.I)
    return [int(x) for x in re.findall(r"[0-9]+", m.group(1))] if m else []


class EiTable:
    """Bảng User EI của các project: EI = số giờ thực để tạo ra 1 giờ chuẩn."""

    def __init__(self, rows):
        self.rows = rows
        self.by_key = {}
        for r in rows:
            self.by_key.setdefault((m2o_id(r["project_id"]), m2o_id(r["user_id"])), []).append(r)
        self.missing = set()

    def rate(self, project_id, user, job_type_id, date):
        cands = [r for r in self.by_key.get((project_id, m2o_id(user)), [])
                 if (r["ei_rate"] or 0) > 0 and (not r["valid_from"] or not date or r["valid_from"] <= date)
                 and m2o_id(r["tms_job_type_id"]) in (None, job_type_id)]
        if not cands:
            self.missing.add((project_id, m2o_name(user)))
            return 1.0
        # ưu tiên dòng có job type trùng, rồi dòng valid_from gần nhất
        best = max(cands, key=lambda r: (m2o_id(r["tms_job_type_id"]) is not None, r["valid_from"] or ""))
        return best["ei_rate"]


def empty_hours():
    return {"dev": 0.0, "dev_std": 0.0, "fc": 0.0, "fc_std": 0.0, "ana": 0.0}


def add_hours(acc, h, ei, job_code):
    k = JOB_KEY[job_code]
    acc[k] += h["duration_hour"]
    if k != "ana":
        acc[k + "_std"] += h["duration_hour"] / ei


def rounded(acc):
    return {k: round(v, 2) for k, v in acc.items()}


def build_html(xlsx_bytes, data_name, out):
    """Nhúng file xlsx (và holiday.xlsx cạnh script nếu có) vào bản sao index.html."""
    tpl_path = os.path.join(HERE, "index.html")
    with open(tpl_path, encoding="utf-8") as f:
        html = f.read()
    embed = {"name": data_name, "data": base64.b64encode(xlsx_bytes).decode(), "builtAt": dt.datetime.now().astimezone().isoformat()}
    hol = os.path.join(HERE, "holiday.xlsx")
    if os.path.exists(hol):
        with open(hol, "rb") as f:
            embed.update(holidayName="holiday.xlsx", holiday=base64.b64encode(f.read()).decode())
    # "</" trong JSON có thể đóng thẻ <script> sớm
    tag = "<script>window.__PS_EMBED__ = " + json.dumps(embed, ensure_ascii=False).replace("</", "<\\/") + ";</script>\n"
    marker = "<script>\n(() => {"
    if html.count(marker) != 1:
        sys.exit(f"Không tìm thấy chỗ nhúng dữ liệu trong {tpl_path}")
    with open(out, "w", encoding="utf-8") as f:
        f.write(html.replace(marker, tag + marker))
    return bool(embed.get("holiday"))


def export_pdf(html, pdf):
    """Mở báo cáo bằng Chrome/Edge headless, bấm nút "Xuất PDF" của trang và lưu file tải về."""
    from playwright.sync_api import sync_playwright, Error as PwError
    with sync_playwright() as p:
        browser = None
        for channel in ("chrome", "msedge", None):  # ưu tiên trình duyệt đã cài sẵn trên máy
            try:
                browser = p.chromium.launch(channel=channel, headless=True) if channel else p.chromium.launch(headless=True)
                break
            except PwError:
                continue
        if not browser:
            sys.exit("Không mở được Chrome/Edge để xuất PDF. Cài Google Chrome, hoặc chạy: uvx playwright install chromium")
        page = browser.new_page(viewport={"width": 1280, "height": 900}, accept_downloads=True)
        errors = []
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.goto(pathlib.Path(html).as_uri())
        try:
            page.wait_for_selector("#exportPdf:not(.hidden)", timeout=60000)
            page.wait_for_timeout(1500)  # chờ hiệu ứng / biểu đồ vẽ xong
            with page.expect_download(timeout=180000) as dl:
                page.click("#exportPdf")
            dl.value.save_as(pdf)
        except PwError as e:
            sys.exit(f"Xuất PDF thất bại: {e}" + (f"\nLỗi trên trang: {errors}" if errors else ""))
        finally:
            browser.close()


def build_workbook(odoo, domain):
    """Lấy dữ liệu theo domain trên tms.support.ticket, trả về dict: wb (Workbook), sups, summary, notes (lưu ý)."""
    tz = ZoneInfo(odoo.read("res.users", [odoo.uid], ["tz"])[0]["tz"] or "UTC")

    # 1. support ticket là gốc
    sup_ids = odoo.call(SUPPORT, "search", domain, order="name")
    if not sup_ids:
        raise ExportError(f"Không tìm thấy support ticket nào với domain {domain}")
    sups = odoo.read(SUPPORT, sup_ids, ["name", "project_id", "milestone_id", "summary", "workload", "state"])
    proj_ids = sorted({m2o_id(s["project_id"]) for s in sups} - {None})
    projects = {p["id"]: p for p in odoo.read("tms.project", proj_ids, ["name", "description", "user_ei_ids"])}
    budget_pct = {pid: parse_budget(p["description"]) for pid, p in projects.items()}
    no_work_ids = {pid: parse_ids(p["description"], "no_work_activity_ids") for pid, p in projects.items()}
    no_work = {i for ids in no_work_ids.values() for i in ids}
    ei = EiTable(odoo.read("project.user.efficiency.indicator", [i for p in projects.values() for i in p["user_ei_ids"]],
                           ["project_id", "user_id", "tms_job_type_id", "valid_from", "ei_rate"]))
    sup_state = odoo.selection(SUPPORT, "state")

    # 2. forge ticket của các support ticket đó
    forge_ids = odoo.call(FORGE, "search", [("tms_support_ticket_id", "in", sup_ids)] + CLOSED_FIXED_ONLY, order="id desc")
    forges = odoo.read(FORGE, forge_ids, [
        "name", "milestone_id", "summary", "time_spent", "time_spent_dev", "tms_support_ticket_id",
        "development_time", "state", "wip_start", "developer_id", "owner_id",
    ])
    forge_state = odoo.selection(FORGE, "state")
    forge_by_sup = {}
    for t in forges:
        forge_by_sup.setdefault(m2o_id(t["tms_support_ticket_id"]), []).append(t)

    # giờ Dev / FC / Analysis: ghi trên forge ticket đã chọn, hoặc ghi thẳng trên support ticket (không có forge)
    jobs = {j["code"]: j["id"] for j in odoo.call("tms.job.type", "search_read", [("code", "in", list(JOB_KEY))], fields=["code"])}
    job_code = {v: k for k, v in jobs.items()}
    wh_dom = ["&", ("tms_job_type_id", "in", list(jobs.values())),
              "|", ("tms_forge_ticket_id", "in", forge_ids),
              "&", ("tms_forge_ticket_id", "=", False), ("tms_support_ticket_id", "in", sup_ids)]
    whs = odoo.call("tms.working.hour", "search_read", wh_dom, fields=[
        "user_id", "duration_hour", "date", "project_id", "tms_job_type_id", "tms_forge_ticket_id", "tms_support_ticket_id"])
    forge_ids_set = set(forge_ids)
    hours_by_forge, hours_by_sup = {}, {}
    for h in whs:
        jt = m2o_id(h["tms_job_type_id"])
        rate = ei.rate(m2o_id(h["project_id"]), h["user_id"], jt, h["date"]) if job_code[jt] != JOB_ANALYSIS else 1.0
        fid = m2o_id(h["tms_forge_ticket_id"])
        if fid:
            if fid in forge_ids_set:
                add_hours(hours_by_forge.setdefault(fid, empty_hours()), h, rate, job_code[jt])
        else:
            add_hours(hours_by_sup.setdefault(m2o_id(h["tms_support_ticket_id"]), empty_hours()), h, rate, job_code[jt])
    ms_ids = {m2o_id(s["milestone_id"]) for s in sups} - {None}
    mss = {m["id"]: m for m in odoo.read("tms.milestone", ms_ids, ["date_start", "date_end"])}

    # external id giống file export (chỉ đọc id đã có, không tạo mới)
    xmlids = {}
    if forge_ids:
        for d in odoo.call("ir.model.data", "search_read", [("model", "=", FORGE), ("res_id", "in", forge_ids)],
                           fields=["module", "name", "res_id"]):
            xmlids.setdefault(d["res_id"], f"{d['module']}.{d['name']}")

    def rec_url(rid, model):
        return f"{odoo.url}/web#id={rid}&model={model}&view_type=form"

    # 3. ghi file: mỗi forge ticket một dòng, support ticket không có forge ticket một dòng
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(COLUMNS)
    for c in ws[1]:
        c.font = Font(bold=True)

    diff_ms, no_forge, sup_hours, n_rows = [], [], [], 0
    for s in sups:
        ms = mss.get(m2o_id(s["milestone_id"]), {})
        sup_cols = dict(project=m2o_name(s["project_id"]), milestone=m2o_name(s["milestone_id"]),
                        name=s["name"] or None, workload=s["workload"],
                        start=to_date(ms.get("date_start")), end=to_date(ms.get("date_end")),
                        state=sup_state.get(s["state"], s["state"]))
        sup_url = rec_url(s["id"], SUPPORT)
        pct = budget_pct.get(m2o_id(s["project_id"]))
        pct = 1.0 if pct is None else pct
        forge = forge_by_sup.get(s["id"], [])
        sup_h = hours_by_sup.get(s["id"])
        if sup_h and forge:
            sup_hours.append(f"{s['name'].split(' - ')[0]} → {forge[0]['name']}")
        if not forge:
            no_forge.append(s["name"])
            hs = rounded(sup_h or empty_hours())
            ws.append([
                f"__export__.tms_support_ticket_{s['id']}", None, sup_cols["project"], sup_cols["milestone"],
                s["summary"] or None, 0, hs["dev"], sup_cols["name"], sup_cols["workload"], 0, NO_FORGE,
                sup_cols["start"], sup_cols["end"], None, None, sup_cols["state"], hs["dev_std"],
                hs["fc"], hs["fc_std"], hs["ana"], pct, None, sup_url,
            ])
            n_rows += 1
        for i, t in enumerate(forge):
            acc = dict(hours_by_forge.get(t["id"], empty_hours()))
            if i == 0 and sup_h:  # giờ ghi thẳng trên support ticket tính vào forge ticket đầu tiên
                acc = {k: acc[k] + sup_h[k] for k in acc}
            hs = rounded(acc)
            if m2o_id(t["milestone_id"]) != m2o_id(s["milestone_id"]):
                diff_ms.append(t["name"])
            ws.append([
                xmlids.get(t["id"], f"__export__.tms_forge_ticket_{t['id']}"),
                t["name"],
                sup_cols["project"],
                sup_cols["milestone"],
                t["summary"] or None,
                t["time_spent"],
                hs["dev"],
                sup_cols["name"],
                sup_cols["workload"],
                t["development_time"],
                forge_state.get(t["state"], t["state"]),
                sup_cols["start"],
                sup_cols["end"],
                to_datetime(t["wip_start"], tz),
                m2o_name(developer(t)),
                sup_cols["state"],
                hs["dev_std"],
                hs["fc"],
                hs["fc_std"],
                hs["ana"],
                pct,
                rec_url(t["id"], FORGE),
                sup_url,
            ])
            n_rows += 1

    for row in ws.iter_rows(min_row=2):
        for c in row[11:13]:
            c.number_format = "yyyy-mm-dd"
        row[13].number_format = "yyyy-mm-dd hh:mm:ss"
    ws.column_dimensions["A"].width = 30.7

    # thông số lấy từ project (báo cáo hiện ở đầu trang): budget Dev + FC và bảng User EI
    wp = wb.create_sheet("Project")
    wp.append(["project", "dev_fc_budget", "source", "no_work_activity_ids"])
    for pid in proj_ids:
        v = budget_pct[pid]
        wp.append([projects[pid]["name"], 1.0 if v is None else v, "description" if v is not None else "default",
                   ", ".join(map(str, no_work_ids[pid])) or None])
    we = wb.create_sheet("User EI")
    we.append(["project", "user", "job_type", "valid_from", "ei_rate"])
    for r in sorted(ei.rows, key=lambda r: (m2o_name(r["project_id"]) or "", m2o_name(r["user_id"]) or "", r["valid_from"] or "")):
        we.append([m2o_name(r["project_id"]), m2o_name(r["user_id"]), m2o_name(r["tms_job_type_id"]), r["valid_from"] or None, r["ei_rate"]])
    for pid, name in sorted(ei.missing, key=lambda x: (x[0] or 0, x[1] or "")):
        if name:  # có giờ Dev / FC nhưng chưa cấu hình EI: ei_rate để trống
            we.append([projects.get(pid, {}).get("name"), name, None, None, None])
    # giờ mọi thành viên ghi cho project trong WH_DAYS ngày gần nhất, và giờ cùng những người đó ghi ở nơi khác
    wh_from, wh_to = (dt.date.today() - dt.timedelta(days=WH_DAYS)).isoformat(), dt.date.today().isoformat()
    wh_fields = ["project_id", "user_id", "date", "duration_hour", "tms_activity_id"]
    proj_whs = odoo.call("tms.working.hour", "search_read",
                         [("project_id", "in", proj_ids), ("date", ">=", wh_from), ("date", "<=", wh_to)], fields=wh_fields)
    member_ids = sorted({m2o_id(h["user_id"]) for h in proj_whs} - {None})
    other_whs = odoo.call("tms.working.hour", "search_read",
                          [("user_id", "in", member_ids), ("date", ">=", wh_from), ("date", "<=", wh_to),
                           "|", ("project_id", "=", False), ("project_id", "not in", proj_ids)], fields=wh_fields) if member_ids else []
    wh_sum = {}
    for mine, rows in ((1, proj_whs), (0, other_whs)):
        for h in rows:
            k = (mine, m2o_name(h["project_id"]), m2o_name(h["user_id"]), h["date"], m2o_name(h["tms_activity_id"]),
                 int(m2o_id(h["tms_activity_id"]) in no_work))
            wh_sum[k] = wh_sum.get(k, 0.0) + (h["duration_hour"] or 0)
    ww = wb.create_sheet("Working Hours")
    ww.append(["project", "user", "date", "activity", "duration_hour", "this_project", "no_work"])
    for (mine, proj, user, day, act, nw), hrs in sorted(wh_sum.items(), key=lambda x: (-x[0][0],) + tuple(v or "" for v in x[0][1:5])):
        ww.append([proj, user, to_date(day), act, round(hrs, 2), mine, nw])
    for row in ww.iter_rows(min_row=2):
        row[2].number_format = "yyyy-mm-dd"
    for w in (wp, we, ww):
        for c in w[1]:
            c.font = Font(bold=True)

    summary = f"{len(sups)} support ticket, {len(forges)} forge ticket ({n_rows} dòng)"
    notes = []
    if no_forge:
        notes.append(f"{len(no_forge)} support ticket chưa có forge ticket: {', '.join(no_forge)}")
    if diff_ms:
        notes.append(f"Lưu ý: {len(diff_ms)} forge ticket có milestone khác support ticket, đã tính theo milestone "
              f"của support: {', '.join(diff_ms)}")
    for pid in proj_ids:
        v = budget_pct[pid]
        notes.append(f"Budget Dev + FC của {projects[pid]['name']}: "
              + (f"{v * 100:g}% workload support ticket (theo description project)" if v is not None
                 else "100% workload support ticket (description project chưa có dev_fc_budget)"))
        notes.append(f"Activity không có việc của {projects[pid]['name']}: "
              + (", ".join(map(str, no_work_ids[pid])) if no_work_ids[pid] else "chưa cấu hình (description project chưa có no_work_activity_ids)"))
    missing = sorted({n for _, n in ei.missing} - {None})
    if missing:
        notes.append(f"Chưa có EI trong bảng User EI của project (giờ chuẩn = giờ thực): {', '.join(missing)}")
    if sup_hours:
        notes.append(f"{len(sup_hours)} support ticket có giờ ghi thẳng trên support, đã cộng vào forge ticket đầu tiên: {', '.join(sup_hours)}")

    return {"wb": wb, "sups": sups, "summary": summary, "notes": notes}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--project", help="tên project TMS, ví dụ kyodo-sojitz")
    ap.add_argument("--milestone", help="lọc milestone của support ticket theo tên (ilike)")
    ap.add_argument("--all", action="store_true", help="lấy cả project, không hỏi chọn milestone")
    ap.add_argument("--has-milestone", action="store_true", help="bỏ các support ticket không có milestone")
    ap.add_argument("--domain", help="domain Odoo tuỳ ý trên tms.support.ticket, ghi đè --project/--milestone")
    ap.add_argument("--conf", default=os.path.join(HERE, "connection.conf"))
    ap.add_argument("-o", "--output", help="tên file đầu ra; đuôi file tự đổi theo loại (.xlsx / .html / .pdf). "
                                           "Mặc định ./[Project]-[Milestone]-[yyyy-mm-dd HHMMSS]")
    ap.add_argument("--view", action="store_true",
                    help="tạo file html báo cáo (index.html đã nhúng dữ liệu, kèm holiday.xlsx nếu có) và mở bằng trình duyệt mặc định")
    ap.add_argument("--export", action="store_true", help="xuất báo cáo PDF ra thư mục hiện tại (giống nút Xuất PDF trên trang)")
    args = ap.parse_args()

    try:
        odoo = Odoo(load_conf(args.conf))
        domain = build_domain(args, odoo)
        res = build_workbook(odoo, domain)
    except ExportError as e:
        sys.exit(str(e))
    wb, sups, summary = res["wb"], res["sups"], res["summary"]

    base = os.path.abspath(args.output or default_filename(args, sups))
    # chỉ bỏ đuôi file đã biết (tên milestone như "1.0" cũng có dấu chấm)
    if os.path.splitext(base)[1].lower() in (".xlsx", ".html", ".htm", ".pdf"):
        base = os.path.splitext(base)[0]
    if args.view or args.export:
        buf = io.BytesIO()
        wb.save(buf)
        data_name = os.path.basename(base) + ".xlsx"
        # --export không kèm --view: html chỉ là file tạm để dựng PDF
        html = base + ".html" if args.view else os.path.join(tempfile.mkdtemp(), "report.html")
        has_hol = build_html(buf.getvalue(), data_name, html)
        if not has_hol:
            print("Không thấy holiday.xlsx cạnh script: báo cáo chưa trừ ngày lễ")
        if args.view:
            print(f"Đã tạo báo cáo {summary}: {html}")
            webbrowser.open(pathlib.Path(html).as_uri())
        if args.export:
            pdf = base + ".pdf"
            export_pdf(html, pdf)
            print(f"Đã xuất PDF {summary}: {pdf}")
    else:
        out = base + ".xlsx"
        wb.save(out)
        print(f"Đã ghi {summary} vào {out}")
    for n in res["notes"]:
        print(n)


if __name__ == "__main__":
    main()
