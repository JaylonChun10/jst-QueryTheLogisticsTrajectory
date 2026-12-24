# -*- coding: utf-8 -*-
"""
聚水潭 ERP (www.erp321.com) 订单出库单物流轨迹批量抓取工具（图形界面版）。

功能：
    - 首次运行粘贴浏览器整段 Cookie 并保存（cookies.dpapi），之后自动复用。
    - 批量输入出仓单号（io_id），支持「粘贴多个，逗号/空格/换行分隔」或「从 txt 文件读取」。
    - 逐个请求物流轨迹接口，解析快递单号（有轨迹=l_id，无轨迹=空）。
    - 结果显示在表格中，可一键导出 CSV。

注意：
    - 请遵守目标站点 robots.txt 与服务条款。
    - 不要将 cookies.dpapi 提交到代码仓库。
"""

import csv
from concurrent.futures import Future
import json
import win32crypt
from pathlib import Path
import tempfile
import os
import random
import re
import sys
import threading
import time
import tkinter as tk
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from tkinter import filedialog, messagebox, scrolledtext, ttk

import openpyxl
import requests
import xlrd
import updater

# ---------------------------------------------------------------------------
# 配置区
# ---------------------------------------------------------------------------

# 确定数据文件存放目录：
#   - 打包成 exe 时（sys.frozen），存到 exe 同目录，保证 Cookie 持久化、重启不丢；
#   - 直接跑 .py 时，存到脚本所在目录。
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    # onefile 模式下资源被解压到临时目录
    RESOURCE_DIR = getattr(sys, "_MEIPASS", BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RESOURCE_DIR = os.path.join(BASE_DIR, "..", "assets")

COOKIE_FILE = Path(BASE_DIR) / "cookies.dpapi"
DEFAULT_OUTPUT = os.path.join(BASE_DIR, "express_result.csv")

# 窗口图标文件（打包时作为 data 打入 exe）
ICON_FILE = os.path.join(RESOURCE_DIR, "app_icon.png")

# 随机间隔（秒）：每次请求前随机 sleep，近似 1~4 个/秒
INTERVAL_MIN = 0.25
INTERVAL_MAX = 1.0
MAX_WORKERS = 4          # 最大并发数
MAX_CONSECUTIVE_FAIL = 5  # 连续失败达到该次数自动暂停
TIMEOUT = 10             # 超时（秒）
MAX_RETRIES = 2          # 单条请求重试次数

URL = "https://www.erp321.com/app/order/order/lookExpress.aspx"

HEADERS = {
    "accept": "*/*",
    "accept-language": "zh-CN,zh;q=0.9,en;q=0.8,en-GB;q=0.7,en-US;q=0.6",
    "content-type": "application/x-www-form-urlencoded; charset=UTF-8",
    "origin": "https://www.erp321.com",
    "priority": "u=1, i",
    "sec-ch-ua": '"Microsoft Edge";v="159", "Not/A)Brand";v="8", "Chromium";v="159"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-origin",
    "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/159.0.0.0 Safari/537.36 Edg/159.0.0.0",
    "x-requested-with": "XMLHttpRequest",
}

DEFAULT_PARAMS = {
    "isLimitWms": "false",
    "_h": "500px",
    "_float": "true",
    "am___": "LoadTrace",
}

POST_DATA = (
    "__VIEWSTATE="
    "&__VIEWSTATEGENERATOR="
    "&__CALLBACKID=ACall1"
    "&__CALLBACKPARAM=%7B%22Method%22%3A%22LoadTrace%22%2C%22CallControl%22%3A%22%7Bpage%7D%22%7D"
)

CSV_FIELDS = ["出仓单号", "快递单号", "物流状态", "物流公司", "最新状态", "最新轨迹", "轨迹时间"]

# ---------------------------------------------------------------------------
# 界面主题（聚水潭 erp321 品牌色）
# ---------------------------------------------------------------------------

# 品牌主色与辅助色
BRAND_BLUE = "#0b4fd7"      # 主蓝（按钮 / 强调）
BRAND_BLUE_DARK = "#083ba6"  # 主蓝深色（按下 / 悬停）
BRAND_TEAL = "#11a5a2"      # 辅助青绿（次要强调）
TEXT_DARK = "#24344a"       # 深蓝灰（标题 / 主文字）
TEXT_MID = "#3d4d66"        # 中灰蓝（次要文字）
TEXT_MUTED = "#8593a8"      # 弱文字（说明 / 占位）
BG_MAIN = "#eef2f9"         # 主背景（聚水潭浅蓝灰）
BG_CARD = "#ffffff"         # 卡片背景（纯白）
BG_INPUT = "#f7faff"        # 输入区背景
BORDER = "#dfe6f1"          # 边框 / 分隔线
ACCENT_ORANGE = "#f5a524"   # 警示 / 进度强调

# 结果状态配色
STATUS_HAS = "#0f9d58"      # 有轨迹（绿）
STATUS_NONE = "#8593a8"     # 无轨迹（灰）
STATUS_FAIL = "#e5484d"     # 失败（红）

APP_FONT = "微软雅黑"


# ---------------------------------------------------------------------------
# 业务逻辑（与命令行版一致）
# ---------------------------------------------------------------------------

def parse_cookie_string(raw: str) -> dict:
    cookies = {}
    for part in raw.split(";"):
        part = part.strip()
        if not part or "=" not in part:
            continue
        key, _, value = part.partition("=")
        key = key.strip()
        value = value.strip()
        if key:
            if key == "u_co_id" and key in cookies and cookies[key] != value:
                raise ValueError("企业编号冲突，请重新设置 Cookie")
            cookies[key] = value
    company(cookies)
    return cookies


def company(values):
    key = values.get("u_co_id")
    if not isinstance(key, str) or not re.fullmatch(r"[1-9][0-9]{0,19}", key):
        raise ValueError("缺少有效企业编号，请在正确的企业下重新设置 Cookie。")
    return key


def read_secure(path):
    data = win32crypt.CryptUnprotectData(path.read_bytes(), None, None, None, 1)[1]
    values = json.loads(data)
    company(values)
    return values


def persist(path, values):
    company(values)
    data = json.dumps(values).encode()
    blob = win32crypt.CryptProtectData(data, "LookExpress", None, None, None, 1)
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False, suffix=".dpapi") as f:
        tmp = Path(f.name)
    try:
        tmp.write_bytes(blob)
        if read_secure(tmp) != values:
            raise ValueError("校验失败")
        os.replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)


def load_cookies():
    legacy = COOKIE_FILE.with_suffix(".json")
    if COOKIE_FILE.exists():
        return read_secure(COOKIE_FILE)
    if not legacy.exists():
        return {}
    values = json.loads(legacy.read_text(encoding="utf-8"))
    persist(COOKIE_FILE, values)
    legacy.unlink()
    return values


def build_headers(io_id: str, company_id: str) -> dict:
    headers = dict(HEADERS)
    t_ms = str(int(time.time() * 1000))
    headers["referer"] = (
        "https://www.erp321.com/app/order/order/lookExpress.aspx"
        f"?io_id={io_id}&owner_co_id={company_id}&co_id={company_id}"
        f"&isLimitWms=false&_t={t_ms}&_h=500px&_float=true"
    )
    return headers


def build_params(io_id: str, company_id: str) -> dict:
    t_ms = str(int(time.time() * 1000))
    params = dict(DEFAULT_PARAMS, owner_co_id=company_id, co_id=company_id)
    params["io_id"] = io_id
    params["_t"] = t_ms
    params["ts___"] = t_ms
    return params


def fetch_raw(session, io_id: str, before_request=None) -> str:
    last_err = None
    company_id = company(session.cookies)
    for attempt in range(1, MAX_RETRIES + 2):
        if before_request is not None:
            before_request()
        try:
            resp = session.post(
                URL,
                headers=build_headers(io_id, company_id),
                allow_redirects=False,
                params=build_params(io_id, company_id),
                data=POST_DATA,
                timeout=TIMEOUT,
            )
            if resp.status_code == 200:
                return resp.text
            last_err = f"HTTP {resp.status_code}"
        except requests.RequestException:
            last_err = "网络请求失败"
        if attempt <= MAX_RETRIES:
            time.sleep(attempt)
    raise RuntimeError(f"重试 {MAX_RETRIES} 次后仍失败：{last_err}")


def parse_response(text: str) -> dict:
    if "|" in text and text.split("|", 1)[0] in ("0", "1"):
        text = text.split("|", 1)[1]
    try:
        payload = json.loads(text)
    except json.JSONDecodeError as e:
        raise ValueError(f"响应不是合法 JSON：{text[:200]}...") from e

    # 增强失败识别：登录失效 / 业务失败 / 需要跳转登录
    if payload.get("GotoLogin") is True:
        raise ValueError("登录已失效（GotoLogin=true），请重新设置 Cookie")
    if payload.get("IsSuccess") is False:
        msg = payload.get("ExceptionMessage") or payload.get("Message") or "未知业务错误"
        raise ValueError(f"业务返回失败：{msg}")

    rv = payload.get("ReturnValue")

    if isinstance(rv, list) and rv:
        first = rv[0]
        nodes = [{
            "快递单号": node.get("l_id") or first.get("l_id", ""),
            "物流状态": "有",
            "物流公司": node.get("lc_id") or first.get("lc_id", ""),
            "最新状态": node.get("StatusSrc", ""),
            "最新轨迹": node.get("detail", ""),
            "轨迹时间": node.get("created", ""),
        } for node in rv]
        return {**nodes[0], "_nodes": nodes}
    return {
        "快递单号": None,
        "物流状态": "无",
        "物流公司": None,
        "最新状态": None,
        "最新轨迹": None,
        "轨迹时间": None,
    }


def parse_ids(raw: str) -> list:
    return [x for x in re.split(r"[,\s]+", raw.strip()) if x]


def read_excel(path: str):
    """
    读取 Excel 表格（.xlsx / .xls），返回 (出仓单号列表, 出仓单号->快递单号 映射)。

    规则：
    - 根据第一行列名定位「出仓单号」「快递单号」两列；
    - 出仓单号去重（保留首次出现顺序）；
    - 快递单号列可选，若不存在则映射为空字典。
    """
    if path.lower().endswith(".xlsx"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
    elif path.lower().endswith(".xls"):
        wb = xlrd.open_workbook(path)
        ws = wb.sheet_by_index(0)
        rows = [ws.row_values(r) for r in range(ws.nrows)]
    else:
        raise ValueError("仅支持 .xlsx 或 .xls 文件")

    if not rows:
        raise ValueError("表格为空")

    header = rows[0]
    # 定位列索引
    def find_col(keyword):
        for i, h in enumerate(header):
            if h is not None and keyword in str(h).strip():
                return i
        return None

    io_col = find_col("出仓单号")
    exp_col = find_col("快递单号")

    if io_col is None:
        raise ValueError("表格第一行未找到「出仓单号」列")

    ids = []
    seen = set()
    exp_map = {}  # 出仓单号 -> 快递单号
    for row in rows[1:]:
        if row is None or io_col >= len(row):
            continue
        io_val = row[io_col]
        if io_val is None or str(io_val).strip() == "":
            continue
        io_id = str(io_val).strip()
        # 去重
        if io_id in seen:
            continue
        seen.add(io_id)
        ids.append(io_id)

        # 快递单号填充映射（可选列）
        if exp_col is not None and exp_col < len(row):
            exp_val = row[exp_col]
            if exp_val is not None and str(exp_val).strip() != "":
                exp_map[io_id] = str(exp_val).strip()

    return ids, exp_map


# ---------------------------------------------------------------------------
# 界面主题构建
# ---------------------------------------------------------------------------

def apply_theme(root):
    """基于聚水潭品牌色构建 ttk 主题与全局样式，返回已配置的 ttk.Style。"""
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    style.configure(".", font=(APP_FONT, 10), foreground=TEXT_DARK, background=BG_MAIN)

    # 卡片式分组框
    style.configure("Card.TLabelframe", background=BG_CARD, bordercolor=BORDER,
                    borderwidth=1, relief="solid", padding=12)
    style.configure("Card.TLabelframe.Label", background=BG_CARD, foreground=TEXT_DARK,
                    font=(APP_FONT, 10, "bold"), padding=(2, 0))

    # 按钮：主按钮（品牌蓝）与次按钮（浅底）
    style.configure("TButton", font=(APP_FONT, 9), foreground=TEXT_DARK,
                    background="#eef2f9", bordercolor=BORDER, focuscolor=BG_CARD,
                    padding=(8, 3), relief="flat")
    style.map("TButton",
              background=[("active", "#e2e9f3"), ("pressed", "#d6e0ef")],
              foreground=[("disabled", TEXT_MUTED)])

    style.configure("Primary.TButton", font=(APP_FONT, 9, "bold"),
                    foreground="#ffffff", background=BRAND_BLUE, bordercolor=BRAND_BLUE,
                    padding=(10, 3), relief="flat")
    style.map("Primary.TButton",
              background=[("active", BRAND_BLUE_DARK), ("pressed", BRAND_BLUE_DARK)],
              foreground=[("disabled", "#cfd9e8")])

    # 标签 / 状态
    style.configure("Muted.TLabel", foreground=TEXT_MUTED, font=(APP_FONT, 9))
    style.configure("Brand.TLabel", foreground=BRAND_BLUE, font=(APP_FONT, 9))

    # 输入文本区（ScrolledText 内部用 Text 控件，走 option 配置）
    style.configure("TFrame", background=BG_MAIN)
    style.configure("Card.TFrame", background=BG_CARD)

    # 表格
    style.configure("Treeview", font=(APP_FONT, 10), rowheight=28,
                    background=BG_CARD, fieldbackground=BG_CARD, foreground=TEXT_MID,
                    bordercolor=BORDER, borderwidth=0)
    style.configure("Treeview.Heading", font=(APP_FONT, 10, "bold"),
                    background="#eef2f9", foreground=TEXT_DARK, relief="flat",
                    borderwidth=0, padding=(6, 8))
    style.map("Treeview.Heading", background=[("active", "#e2e9f3")])
    style.map("Treeview",
              background=[("selected", "#dbe7ff")],
              foreground=[("selected", TEXT_DARK)])

    return style


def _status_color(status):
    """根据物流状态返回着色标签（有 / 无 / 失败）。"""
    return {
        "有": STATUS_HAS,
        "无": STATUS_NONE,
        "失败": STATUS_FAIL,
    }.get(status, TEXT_MID)


# ---------------------------------------------------------------------------
# 图形界面
# ---------------------------------------------------------------------------

class App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"聚水潭物流轨迹批量查询工具 v{updater.VERSION}")
        self.root.geometry("960x680")
        self.root.configure(bg=BG_MAIN)
        self._set_window_icon()
        self._center_window(960, 680)
        self.style = apply_theme(root)  # 统一品牌主题
        try:
            self.cookies = load_cookies()
        except Exception:
            self.cookies = {}
            messagebox.showwarning("登录设置", "无法读取或迁移凭据，请重新设置 Cookie，并检查旧版 cookies.json 是否仍在。")
        else:
            if COOKIE_FILE.with_suffix(".json").exists():
                messagebox.showwarning("登录设置", "检测到旧版明文 cookies.json，请确认后删除。")
        self.session = self._build_session()  # 复用的 requests.Session
        self.results = []          # 保存本次结果，供导出
        self.exp_map = {}          # 出仓单号 -> 表格里的快递单号（用于无轨迹填充）
        self._running = False
        self._paused = False       # 暂停标志
        self._pause_event = threading.Event()  # 暂停用事件
        self._pause_event.set()
        self._consec_fail = 0      # 连续失败计数
        self._closing = False
        self.root.bind("<Destroy>", self._close_queries, add="+")  # 失败计数锁
        self._start_time = 0.0     # 本次抓取开始时间（用于统计耗时）

        self._build_ui()
        self._refresh_cookie_status()

        # 首次启动（无 Cookie）时，自动弹出图文引导
        if not self.cookies:
            self.root.after(300, self._show_first_guide)
        if updater.REPOSITORY:
            self.root.after(1500, lambda: self._check_update(True))

    def _set_window_icon(self):
        """设置窗口左上角 / 任务栏图标（运行时图标）。"""
        try:
            if os.path.exists(ICON_FILE):
                self._icon_img = tk.PhotoImage(file=ICON_FILE)
                self.root.iconphoto(True, self._icon_img)
        except Exception:
            # 图标加载失败不影响主流程
            pass

    def _build_session(self):
        """创建复用的 Session，挂载 Cookie。"""
        s = requests.Session()
        if self.cookies:
            s.cookies.update(self.cookies)
        return s

    # ---- 窗口居中 ----
    def _center_window(self, width, height):
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - width) // 2
        y = (sh - height) // 2
        if y < 0:
            y = 0
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    # ---- UI 构建 ----
    def _build_ui(self):
        pad = {"padx": 12, "pady": 5}

        # ===== 登录 Cookie 卡片（紧凑） =====
        top = ttk.LabelFrame(self.root, text="登录 Cookie", style="Card.TLabelframe")
        top.pack(fill="x", **pad)
        self.cookie_status = tk.StringVar(value="")
        self.cookie_label = tk.Label(top, textvariable=self.cookie_status,
                                     bg=BG_CARD, fg=TEXT_MID, font=(APP_FONT, 9), anchor="w")
        self.cookie_label.pack(side="left", padx=(12, 4), pady=3)
        ttk.Button(top, text="重置", command=self._set_cookie).pack(side="right", padx=12, pady=3)

        # ===== 输入区卡片 =====
        inp = ttk.LabelFrame(self.root, text="出仓单号（多个用逗号 / 空格 / 换行分隔）",
                             style="Card.TLabelframe")
        inp.pack(fill="both", expand=False, **pad)
        self.id_text = scrolledtext.ScrolledText(
            inp, height=5, wrap="word", relief="solid", borderwidth=1,
            bg=BG_INPUT, fg=TEXT_DARK, insertbackground=TEXT_DARK,
            selectbackground="#dbe7ff", font=(APP_FONT, 10), highlightthickness=0,
        )
        self.id_text.pack(fill="both", expand=True, padx=12, pady=(2, 4))

        row = ttk.Frame(inp, style="Card.TFrame")
        row.pack(fill="x", padx=12, pady=(2, 8))
        ttk.Button(row, text="从文件读取", command=self._load_from_file).pack(side="left", padx=(0, 4))
        ttk.Button(row, text="开始查询", style="Primary.TButton", command=self._start).pack(side="left", padx=(0, 4))
        self.pause_btn = ttk.Button(row, text="暂停", command=self._toggle_pause)
        self.pause_btn.pack(side="left", padx=(0, 4))
        ttk.Button(row, text="导出 CSV", command=self._export).pack(side="left", padx=(0, 4))
        ttk.Button(row, text="复制出仓单号", command=self._copy_io_id).pack(side="left", padx=(0, 4))
        ttk.Button(row, text="复制快递单号", command=self._copy_express_no).pack(side="left", padx=(0, 4))
        self.progress = tk.StringVar(value="待开始")
        self.progress_label = tk.Label(row, textvariable=self.progress,
                                       bg=BG_CARD, fg=BRAND_BLUE, font=(APP_FONT, 9, "bold"))
        self.progress_label.pack(side="right", padx=(12, 0))

        # ===== 底部状态栏（先 pack，固定在底部，避免被结果区挤掉） =====
        bottom = ttk.Frame(self.root, style="TFrame")
        bottom.pack(side="bottom", fill="x", padx=14, pady=(4, 10))
        self.update_btn = ttk.Button(bottom, text="检查更新", command=self._check_update)
        self.update_btn.pack(side="left")
        self.update_status = ttk.Label(bottom, text=f"v{updater.VERSION}", style="Muted.TLabel")
        self.update_status.pack(side="left", padx=8)
        self.tugemiao_btn = tk.Label(
            bottom,
            text="推荐 · 图个妙（AI 生图，第三方服务）",
            fg=BRAND_BLUE,
            cursor="hand2",
            font=(APP_FONT, 9),
            bg=BG_MAIN,
        )
        self.tugemiao_btn.pack(side="right")
        self.tugemiao_btn.bind("<Button-1>", lambda e: self._open_tugemiao())

        # ===== 结果表格卡片 =====
        res = ttk.LabelFrame(self.root, text="查询结果", style="Card.TLabelframe")
        res.pack(fill="both", expand=True, **pad)
        cols = CSV_FIELDS
        self.tree = ttk.Treeview(res, columns=cols, show="headings")
        # 列宽（保证「轨迹时间」在默认窗口宽度下可见）
        col_widths = {
            "出仓单号": 95, "快递单号": 145, "物流状态": 70,
            "物流公司": 70, "最新状态": 85, "最新轨迹": 275, "轨迹时间": 170,
        }
        for c in cols:
            self.tree.heading(c, text="物流轨迹" if c == "物流状态" else c)
            self.tree.column(c, width=col_widths[c], anchor="center", stretch=c != "最新轨迹")
        self.tree.column("出仓单号", anchor="w")
        self.tree.column("快递单号", anchor="w")
        self.tree.column("最新轨迹", anchor="w")
        # 斑马纹与状态着色
        self.tree.tag_configure("odd", background="#fafcff")
        self.tree.tag_configure("even", background="#ffffff")
        for key, color in (("有", STATUS_HAS), ("无", STATUS_NONE), ("失败", STATUS_FAIL)):
            self.tree.tag_configure(f"st_{key}", foreground=color)
        # 垂直 + 水平滚动条
        vsb = ttk.Scrollbar(res, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(res, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(12, 0), pady=(4, 12))
        vsb.pack(side="right", fill="y", pady=(4, 12))
        hsb.pack(side="bottom", fill="x", padx=(12, 0))

    def _check_update(self, automatic=False):
        if self.update_btn.instate(["disabled"]):
            return
        self._update_job("正在检查更新…", updater.latest, self._offer_update, automatic)

    def _update_job(self, status, task, done, quiet=False, installing=False):
        if installing:
            self.root.attributes("-disabled", True)
        self.update_btn.configure(state="disabled")
        self.update_status.configure(text=status)
        result = Future()

        def run():
            try:
                result.set_result(task())
            except Exception as exc:
                result.set_exception(exc)

        def poll():
            if not result.done():
                self.root.after(150, poll)
                return
            if installing:
                self.root.attributes("-disabled", False)
            self.update_btn.configure(state="normal")
            self.update_status.configure(text=f"v{updater.VERSION}")
            try:
                done(result.result())
            except Exception as exc:
                self.update_status.configure(text="更新失败，可重试")
                if not quiet:
                    messagebox.showerror("更新失败", str(exc))

        threading.Thread(target=run, daemon=True).start()
        poll()

    def _offer_update(self, release):
        if not release:
            self.update_status.configure(text=f"v{updater.VERSION} · 已是最新版本")
            return
        self.update_status.configure(text=f"发现新版 {release.tag}")
        if self._running or self.root.grab_current():
            self.update_status.configure(text=f"发现新版 {release.tag}，空闲时请点击检查更新")
            return
        install = getattr(sys, "frozen", False) and sys.platform == "win32"
        action = "下载并校验新版？" if install else "打开发布页？"
        if not messagebox.askyesno("发现新版本",
                f"{updater.REPOSITORY}\nv{updater.VERSION} → {release.tag}\n\n"
                f"{release.notes[:450]}\n\n{action}", default="no"):
            return
        if not install:
            webbrowser.open(release.page)
            return
        self._update_job("正在下载并校验…", lambda: updater.download(release), self._install)

    def _install(self, path):
        try:
            if self._running or self.root.grab_current():
                self.update_status.configure(text="请在操作结束后重新检查更新")
                return
            if messagebox.askyesno("新版已校验", "立即安装并重启？未保存的输入和结果将丢失。\n"
                                   "如需导出，请先选“否”。", default="no"):
                self._update_job("等待新版启动…", lambda file=path: self._replace(file),
                                 lambda _: self.root.destroy(), installing=True)
                path = None
        finally:
            if path is not None:
                path.unlink(missing_ok=True)

    @staticmethod
    def _replace(path):
        try:
            updater.replace_and_launch(path)
        finally:
            path.unlink(missing_ok=True)

    def _open_tugemiao(self):
        """在系统默认浏览器打开「图个妙」网址。"""
        url = "https://tugemiao.junlistudio.com/"
        try:
            webbrowser.open(url)
        except Exception:
            messagebox.showerror("打开失败", f"无法打开浏览器，请手动访问：\n{url}")

    # ---- Cookie ----
    def _refresh_cookie_status(self):
        if self.cookies:
            self.cookie_status.set(f"已加载 Cookie（{len(self.cookies)} 项）")
            self.cookie_label.configure(fg=STATUS_HAS)
        else:
            self.cookie_status.set("尚未设置 Cookie，请点击右侧按钮粘贴")
            self.cookie_label.configure(fg=ACCENT_ORANGE)

    def _show_first_guide(self):
        """首次启动（无 Cookie）时的图文引导弹窗。"""
        dlg = tk.Toplevel(self.root)
        dlg.title("首次使用 · 欢迎引导")
        dlg.geometry("640x480")
        dlg.transient(self.root)
        dlg.grab_set()

        # 居中
        self.root.update_idletasks()
        px, py = self.root.winfo_x(), self.root.winfo_y()
        pw, ph = self.root.winfo_width(), self.root.winfo_height()
        dlg.geometry(f"640x480+{px + (pw - 640) // 2}+{py + (ph - 480) // 2}")

        txt = scrolledtext.ScrolledText(dlg, wrap="word", font=("微软雅黑", 10))
        txt.pack(fill="both", expand=True, padx=12, pady=12)

        guide = """欢迎使用「聚水潭物流轨迹批量查询工具」！

首次使用只需要做一件事：复制一次登录 Cookie，之后软件会自动记住，不用重复操作。

━━━━━━━━━━━━━━━━━━━━━━━━━━━━
【如何复制 Cookie】（约 30 秒）
━━━━━━━━━━━━━━━━━━━━━━━━━━━━

第 1 步：用浏览器（Edge / Chrome 均可）打开
        https://www.erp321.com 并登录你的账号。

第 2 步：在网页上按键盘 F12 键（打开开发者工具）。

第 3 步：在开发者工具里，点顶部的「Console / 控制台」标签。

第 4 步：在下面的输入框里，粘贴这一行代码后按回车：
        copy(document.cookie)

第 5 步：按键盘 Ctrl+V（或右键粘贴）到下面的输入框，
        再点「保存」即可。

━━━━━━━━━━━━━━━━━━━━━━━━━━━━
【提示】
· 如果某天软件提示「Cookie 已过期」，重复上面 5 步即可。
· Cookie 相当于你的登录凭证，请勿发给他人。
━━━━━━━━━━━━━━━━━━━━━━━━━━━━
"""
        txt.insert("1.0", guide)
        txt.config(state="disabled")

        ttk.Button(dlg, text="我知道了，去设置 Cookie", command=lambda: (dlg.destroy(), self._set_cookie())).pack(pady=10)

    def _set_cookie(self):
        if self._running:
            messagebox.showinfo("提示", "请等查询完成后再更换账号。")
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("设置 Cookie")
        dlg.geometry("640x430")
        dlg.transient(self.root)
        dlg.grab_set()

        # 居中
        self.root.update_idletasks()
        px, py = self.root.winfo_x(), self.root.winfo_y()
        pw, ph = self.root.winfo_width(), self.root.winfo_height()
        dlg.geometry(f"640x430+{px + (pw - 640) // 2}+{py + (ph - 430) // 2}")

        ttk.Label(dlg, text="请把浏览器里复制好的 Cookie 粘贴到下面：", font=("微软雅黑", 10)).pack(anchor="w", padx=10, pady=(10, 2))
        ttk.Label(
            dlg,
            text="（获取方法：浏览器打开 erp321.com → 按 F12 → Console 控制台 → 输入 copy(document.cookie) 回车 → 回来粘贴）",
            foreground=TEXT_MUTED,
        ).pack(anchor="w", padx=10, pady=(0, 4))

        txt = scrolledtext.ScrolledText(dlg, height=14)
        txt.pack(fill="both", expand=True, padx=10, pady=4)

        def on_ok():
            raw = txt.get("1.0", "end").strip()
            if not raw:
                messagebox.showwarning("提示", "未输入任何内容")
                return
            try:
                values = parse_cookie_string(raw)
            except ValueError as e:
                messagebox.showerror("错误", str(e))
                return
            try:
                persist(COOKIE_FILE, values)
            except Exception:
                messagebox.showerror("保存失败", "Windows 加密或写入失败，请检查当前账户与目录权限。")
                return
            try:
                COOKIE_FILE.with_suffix(".json").unlink(missing_ok=True)
            except OSError:
                messagebox.showwarning("请检查旧文件", "请手动删除旧版明文 cookies.json。")
            self.cookies = values
            self.session.close()
            self.session = self._build_session()  # Cookie 更新后重建 Session
            self._refresh_cookie_status()
            dlg.destroy()
            messagebox.showinfo("成功", f"Cookie 已加密保存（{len(self.cookies)} 项）")

        def on_paste_clipboard():
            # 从剪贴板读取 Cookie（省去手动框选）
            try:
                clip = self.root.clipboard_get()
            except tk.TclError:
                messagebox.showwarning("提示", "剪贴板为空或没有文本内容")
                return
            txt.delete("1.0", "end")
            txt.insert("1.0", clip)

        btn_row = ttk.Frame(dlg)
        btn_row.pack(fill="x", padx=10, pady=8)
        ttk.Button(btn_row, text="从剪贴板读取", command=on_paste_clipboard).pack(side="left", padx=4)
        ttk.Button(btn_row, text="保存", command=on_ok).pack(side="right", padx=4)

    # ---- 输入 ----
    def _load_from_file(self):
        path = filedialog.askopenfilename(
            title="选择出仓单号文件",
            filetypes=[
                ("Excel 表格", "*.xlsx *.xls"),
                ("文本文件", "*.txt"),
                ("所有文件", "*.*"),
            ],
        )
        if not path:
            return

        low = path.lower()
        if low.endswith((".xlsx", ".xls")):
            try:
                ids, exp_map = read_excel(path)
            except Exception as e:
                messagebox.showerror("错误", f"读取表格失败：{e}")
                return
            # 存入输入框（去重后）
            self.id_text.delete("1.0", "end")
            self.id_text.insert("1.0", "\n".join(ids))
            self.exp_map = exp_map
            tip = f"已读取 {len(ids)} 个出仓单号"
            if exp_map:
                tip += f"，含 {len(exp_map)} 条快递单号映射"
            self.progress.set(tip)
            messagebox.showinfo("成功", tip)
        else:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            self.id_text.delete("1.0", "end")
            self.id_text.insert("1.0", content)
            self.exp_map = {}
            self.progress.set(f"已从文本文件读取")

    # ---- 抓取（后台线程） ----
    def _start(self):
        if self._running:
            return
        if not self.cookies:
            messagebox.showwarning("提示", "请先设置 Cookie")
            return
        ids = parse_ids(self.id_text.get("1.0", "end"))
        if not ids:
            messagebox.showwarning("提示", "请输入出仓单号")
            return

        # 去重（输入框内容可能重复）
        ids = list(dict.fromkeys(ids))

        # 清空旧结果
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.results = []
        self._consec_fail = 0
        self._start_time = time.time()  # 记录开始时间
        self._running = True
        self.progress.set(f"共 {len(ids)} 个，开始抓取...")
        self._poll_id = None
        self._total = len(ids)
        self._pending = iter(ids)
        self._pool = ThreadPoolExecutor(max_workers=MAX_WORKERS)
        self._active = {}
        self._poll_queries()

    def _close_queries(self, event):
        if event.widget is self.root:
            self._closing = True
            self._pause_event.set()

    def _before_request(self):
        self._pause_event.wait()
        if self._closing:
            raise RuntimeError("窗口已关闭")

    def _fetch_one(self, io_id):
        """抓取单个出仓单号，返回 (io_id, row)。"""
        # 随机间隔，近似 1~4 个/秒
        time.sleep(random.uniform(INTERVAL_MIN, INTERVAL_MAX))

        row = {"出仓单号": io_id}
        try:
            raw = fetch_raw(self.session, io_id, self._before_request)
            parsed = parse_response(raw)
        except (RuntimeError, ValueError):
            parsed = {
                "快递单号": None, "物流状态": "失败",
                "物流公司": None, "最新状态": None,
                "最新轨迹": None, "轨迹时间": None,
            }
        # 无物流轨迹时，用表格里的快递单号填充（有轨迹的不覆盖）
        if parsed.get("物流状态") == "无" and io_id in self.exp_map:
            parsed["快递单号"] = self.exp_map[io_id]
        row.update(parsed)
        return io_id, row

    def _poll_queries(self):
        """由主线程收取结果和补充任务，暂停期间保留已完成的请求。"""
        self._poll_id = None
        if self._paused or self._closing:
            return
        for future, io_id in list(self._active.items()):
            if not future.done():
                continue
            del self._active[future]
            try:
                _, row = future.result()
            except Exception:
                row = {"出仓单号": io_id, "物流状态": "失败"}
            self.results.append(row)
            self._append_row(row)
            self.progress.set(f"[{len(self.results)}/{self._total}] {io_id} 完成")
            self._consec_fail = self._consec_fail + 1 if row["物流状态"] == "失败" else 0
            if self._consec_fail >= MAX_CONSECUTIVE_FAIL and len(self.results) < self._total:
                self._toggle_pause()
                messagebox.showwarning("自动暂停",
                    f"连续失败 {self._consec_fail} 次，已自动暂停。请检查 Cookie 或网络后点「继续」。")
                return

        while len(self._active) < MAX_WORKERS:
            io_id = next(self._pending, None)
            if io_id is None:
                break
            self._active[self._pool.submit(self._fetch_one, io_id)] = io_id

        if self._active:
            self._poll_id = self.root.after(40, self._poll_queries)
            return
        self._pool.shutdown(wait=False)
        self._running = False
        self.progress.set(f"全部完成，共 {self._total} 条")
        self._on_done({
            "total": self._total,
            "has": sum(r["物流状态"] == "有" for r in self.results),
            "none": sum(r["物流状态"] == "无" for r in self.results),
            "fail": sum(r["物流状态"] == "失败" for r in self.results),
            "elapsed": time.time() - self._start_time,
        })

    def _on_done(self, summary):
        total = summary["total"]
        has = summary["has"]
        none = summary["none"]
        fail = summary["fail"]
        elapsed = summary["elapsed"]
        # 格式化耗时
        if elapsed < 60:
            time_str = f"{elapsed:.1f} 秒"
        else:
            m = int(elapsed // 60)
            s = elapsed % 60
            time_str = f"{m} 分 {s:.1f} 秒"
        msg = (
            f"查询完成，共 {total} 条\n"
            f"有物流轨迹：{has} 条\n"
            f"无物流轨迹：{none} 条"
        )
        if fail:
            msg += f"\n抓取失败：{fail} 条"
        msg += f"\n总耗时：{time_str}"
        messagebox.showinfo("完成", msg)

    # ---- 暂停/继续 ----
    def _toggle_pause(self):
        if not self._running:
            return
        self._paused = not self._paused
        if self._paused:
            self._pause_event.clear()
            if self._poll_id is not None:
                self.root.after_cancel(self._poll_id)
            self.progress.set(f"已暂停 [{len(self.results)}/{self._total}]")
        else:
            self._consec_fail = 0
            self._pause_event.set()
            self.progress.set(f"继续查询 [{len(self.results)}/{self._total}]")
            self._poll_id = self.root.after(0, self._poll_queries)
        self._refresh_pause_btn()

    def _refresh_pause_btn(self):
        if self._running and self._paused:
            self.pause_btn.config(text="继续")
        else:
            self.pause_btn.config(text="暂停")

    # ---- 复制 ----
    def _copy_selected(self, col_idx, filter_mode="all"):
        # 批量复制：遍历结果表所有行，按 filter_mode 过滤后收集指定列的值
        # filter_mode: all=全部 / trace=有物流轨迹 / no_trace=无物流轨迹
        items = self.tree.get_children()
        if not items:
            messagebox.showwarning("提示", "暂无结果可复制")
            return
        col_name = CSV_FIELDS[col_idx]
        # 物流状态列索引
        status_idx = CSV_FIELDS.index("物流状态")
        vals = []
        for item in items:
            row_vals = self.tree.item(item, "values")
            status = str(row_vals[status_idx])
            if filter_mode == "trace" and status != "有":
                continue
            if filter_mode == "no_trace" and status != "无":
                continue
            v = row_vals[col_idx]
            if v:
                vals.append(str(v))
        if not vals:
            messagebox.showinfo("提示", f"「{col_name}」列在所选范围内没有内容")
            return
        text = "\n".join(vals)
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.root.update()  # 保持剪贴板内容在窗口关闭后仍可用
        messagebox.showinfo("已复制", f"已复制 {len(vals)} 个「{col_name}」到剪贴板")

    def _copy_io_id(self):
        # 出仓单号：弹窗选择复制范围（相对主窗口居中）
        dlg = tk.Toplevel(self.root)
        dlg.title("复制出仓单号")
        w, h = 300, 180
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)

        # 相对主窗口居中
        self.root.update_idletasks()
        px = self.root.winfo_x()
        py = self.root.winfo_y()
        pw = self.root.winfo_width()
        ph = self.root.winfo_height()
        x = px + (pw - w) // 2
        y = py + (ph - h) // 2
        dlg.geometry(f"{w}x{h}+{x}+{y}")

        ttk.Label(dlg, text="请选择要复制的出仓单号范围：").pack(anchor="w", padx=12, pady=10)

        def do(mode):
            dlg.destroy()
            self._copy_selected(0, mode)

        ttk.Button(dlg, text="全部", command=lambda: do("all")).pack(fill="x", padx=20, pady=4)
        ttk.Button(dlg, text="有物流轨迹", command=lambda: do("trace")).pack(fill="x", padx=20, pady=4)
        ttk.Button(dlg, text="无物流轨迹", command=lambda: do("no_trace")).pack(fill="x", padx=20, pady=4)

    def _copy_express_no(self):
        # 快递单号：弹窗选择复制范围（三项）
        dlg = tk.Toplevel(self.root)
        dlg.title("复制快递单号")
        w, h = 300, 180
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)

        self.root.update_idletasks()
        px = self.root.winfo_x()
        py = self.root.winfo_y()
        pw = self.root.winfo_width()
        ph = self.root.winfo_height()
        x = px + (pw - w) // 2
        y = py + (ph - h) // 2
        dlg.geometry(f"{w}x{h}+{x}+{y}")

        ttk.Label(dlg, text="请选择要复制的快递单号范围：").pack(anchor="w", padx=12, pady=10)

        def do(mode):
            dlg.destroy()
            self._copy_selected(1, mode)

        ttk.Button(dlg, text="全部", command=lambda: do("all")).pack(fill="x", padx=20, pady=4)
        ttk.Button(dlg, text="有物流轨迹", command=lambda: do("trace")).pack(fill="x", padx=20, pady=4)
        ttk.Button(dlg, text="无物流轨迹", command=lambda: do("no_trace")).pack(fill="x", padx=20, pady=4)

    def _append_row(self, row):
        vals = [row.get(f, "") for f in CSV_FIELDS]
        vals = ["" if v is None else v for v in vals]
        # 斑马纹 + 物流状态着色
        n = len(self.tree.get_children())
        tag = ("odd",) if n % 2 == 0 else ("even",)
        status = str(row.get("物流状态", ""))
        if status in ("有", "无", "失败"):
            tag = tag + (f"st_{status}",)
        iid = self.tree.insert("", "end", values=vals, tags=tag)
        # 最新数据永远插入在最底部，并自动滚动到可见位置
        self.tree.see(iid)
        self.tree.yview_moveto(1.0)

    # ---- 导出 ----
    def _export(self):
        if not self.results:
            messagebox.showwarning("提示", "暂无结果可导出")
            return
        path = filedialog.asksaveasfilename(
            title="保存 CSV",
            defaultextension=".csv",
            initialfile="express_result.csv",
            filetypes=[("CSV 文件", "*.csv")],
        )
        if not path:
            return
        count = 0
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(["出仓单号", "快递单号", "物流轨迹", "物流公司",
                                 "节点状态", "轨迹详情", "轨迹时间"])
                for result in self.results:
                    for node in result.get("_nodes") or [result]:
                        writer.writerow([result["出仓单号"]] + [node.get(k) for k in CSV_FIELDS[1:]])
                        count += 1
        except OSError as exc:
            messagebox.showerror("导出失败", str(exc))
            return
        messagebox.showinfo("成功", f"已导出 {len(self.results)} 个出仓单，共 {count} 行\n{path}")


def main():
    root = tk.Tk()
    App(root)
    marker = os.environ.pop("LOOKEXPRESS_READY", None)
    if marker:
        def ready():
            if not root.winfo_viewable():
                root.after(50, ready)
                return
            try:
                with open(marker, "x", encoding="ascii") as f:
                    f.write(updater.VERSION)
            except OSError:
                root.destroy()
                return
            if "--smoke-test" in sys.argv:
                root.destroy()
        root.after(100, ready)
    root.mainloop()


if __name__ == "__main__":
    main()
