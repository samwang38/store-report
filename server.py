#!/usr/bin/env python3
"""門市報表製作 — 本機 Web 工具

可下拉選任一門市，產生該門市的士林式 13 張週報（含個人項目動態填入）。
EPB 即時查詢免登入，採用「選日期 → 背景產生 → 下載」的非同步流程。

報表核心（EPB 查詢 / 13 張填表 / 個人項目動態填入）移植自 live-report-app，
邏輯零改動；本檔僅去掉登入閘、改成非同步任務佇列、加上免登入門市下拉。
"""
import base64
import copy
from contextlib import contextmanager
import csv
import importlib.util
import json
import os
import re
import subprocess
import sys
import threading
import time
import traceback
import urllib.parse
import uuid
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path

import openpyxl
import pandas as pd

try:
    import shoppertrak_traffic as traffic_mod
except Exception as _exc:  # 缺套件等情況下仍讓 server 正常啟動
    traffic_mod = None
    _TRAFFIC_IMPORT_ERROR = str(_exc)

import mycoach_client
import mysetup
import mysetup_mail

try:
    import dss_client as dss_mod
except Exception as _exc:
    dss_mod = None
    _DSS_IMPORT_ERROR = str(_exc)


ROOT = Path(__file__).resolve().parent
try:  # 啟動當下的版本；啟動檔用 /api/version 判斷執行中的伺服器是不是舊版
    APP_VERSION = (ROOT / "VERSION").read_text("utf-8").strip()
except OSError:
    APP_VERSION = ""
STATIC_ROOT = ROOT / "static"
TEMPLATE_PATH = ROOT / "週報模板.xlsx"
DATA_DIR = ROOT / "銷售資料"
ENGINE_PATH = ROOT / "fill_weekly_excel.py"
SACARE_PATH = DATA_DIR / "SAcare對應價目表.xlsx"

# Java 路徑：環境變數 EPB_JAVA_HOME 優先（指到 JDK Home），否則沿用預設 JDK 1.8 安裝路徑
_DEFAULT_JDK = "/Library/Java/JavaVirtualMachines/jdk1.8.0_251.jdk/Contents/Home"
_JAVA_HOME = os.environ.get("EPB_JAVA_HOME", _DEFAULT_JDK)
JAVA = (
    f"{_JAVA_HOME}/jre/bin/java"
    if Path(f"{_JAVA_HOME}/jre/bin/java").exists()
    else f"{_JAVA_HOME}/bin/java"
)
JAVAC = f"{_JAVA_HOME}/bin/javac"
EPB_HOME = Path(os.environ.get("EPB_HOME", "/Library/EPBrowser"))
EPB_SHELL = EPB_HOME / "EPB" / "Shell"
JAVA_CP = ":".join(
    [
        str(ROOT),
        str(EPB_SHELL / "classes"),
        str(EPB_SHELL / "lib" / "*"),
        str(EPB_SHELL / "shell.jar"),
        str(EPB_HOME / "Tools" / "lib" / "*"),
    ]
)
EPB_CLIENT_JARS = (
    EPB_SHELL / "lib" / "epbwsc.jar",
    EPB_HOME / "Tools" / "lib" / "EPB_AP_EPB_CLIENT.jar",
)

LOCAL_CONFIG_PATH = ROOT / "local_config.json"


def _local_config():
    try:
        return json.loads(LOCAL_CONFIG_PATH.read_text("utf-8"))
    except Exception:
        return {}


# EPB WSDL 端點：環境變數 EPB_WSDL_URL → local_config.json 的 epb.wsdlUrl → 預設內網位址
EPB_WSDL_URL = (
    os.environ.get("EPB_WSDL_URL")
    or _local_config().get("epb", {}).get("wsdlUrl")
    or "http://192.168.1.177:8080/EPB_AP_EPB/EPB_AP?wsdl"
)

ORG_ID = "01"
DEFAULT_SHOP_ID = "004"

# EPB 門市主檔查詢失敗時的後備清單（取自北一區 multistore_engine 的 STORES）
FALLBACK_STORES = {
    "004": "士林門市",
    "005": "微風門市",
    "024": "美麗華門市",
    "046": "阿波羅門市",
    "054": "大葉高島屋門市",
    "057": "羅東門市",
    "068": "新店裕隆城",
}
# 門市下拉只開放這幾間（士林、新店裕隆城）
SELECTABLE_STORES = ("004", "068")

REPORT_SHEETS = [
    "1.主機銷售台數",
    "2.教育價",
    "3.每月重點",
    "4.Speakers",
    "5.門市人流",
    "6.門市週報",
    "7.3PP配件比較",
    "8.3PP 銷售排名",
    "9.VAP銷售排名",
    "10.搭售統計_週",
    "11.搭售統計_月",
    "12.個人新制獎金",
    "13.個人週主機",
    "14.個人月主機",
    "15.個人月3PP",
    "16.月報YOY",
    "17.3PP YOY",
]


def validate_template_sheet_order(wb):
    actual = [name for name in wb.sheetnames if name != "設定"]
    expected = REPORT_SHEETS
    if actual[:len(expected)] != expected:
        raise RuntimeError(
            "週報模板 sheet 順序不符："
            f"預期 {' > '.join(expected)}；實際 {' > '.join(actual)}"
        )

TRANS_TYPE_MAP = {
    "A": "銷售",
    "E": "銷退",
    "G": "訂金",
    "H": "尾款",
    "J": "退訂",
}

STANDARD_COLUMNS = [
    "交易類型",
    "單據日期",
    "單據代碼",
    "員工代碼",
    "員工名稱",
    "員工英文名",
    "存貨代碼",
    "名稱",
    "數量",
    "銷售金額(含稅)",
    "銷退金額",
    "單位成本",
    "品牌代碼",
    "類別1代碼",
    "類別3代碼",
    "類別4代碼",
    "類別6代碼",
    "折扣",
    "等級代碼",
    "淨銷售金額(未稅)",
    "促銷活動名稱",
    "折後金額",
    "活動細項",
]


def load_engine():
    if not ENGINE_PATH.exists():
        raise RuntimeError(f"找不到週報引擎：{ENGINE_PATH}")
    spec = importlib.util.spec_from_file_location("shilin_weekly_engine", ENGINE_PATH)
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


engine = load_engine()

JOBS = {}
_LOCK = threading.Lock()


# ─── 共用小工具（移植自 live-report-app）────────────────────────────────
def json_default(value):
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return str(value)


def safe_shop_id(raw):
    value = str(raw or DEFAULT_SHOP_ID).strip().upper()
    if not value:
        return DEFAULT_SHOP_ID
    if not all(ch.isalnum() or ch in "_-" for ch in value):
        raise ValueError("門市代碼格式錯誤")
    return value


def quote_sql(value):
    return "'" + str(value).replace("'", "''") + "'"


def parse_date(value, fallback=None):
    if not value:
        if fallback is None:
            raise ValueError("缺少日期")
        return fallback
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value)[:10])


def last_saturday(as_of=None):
    as_of = as_of or date.today()
    days = (as_of.weekday() + 2) % 7  # Sat→0, Sun→1, Mon→2, …
    return as_of - timedelta(days=days if days else 7)


def this_week_start(as_of=None):
    """本週（週日起）的週日；今天是週日就是今天。"""
    as_of = as_of or date.today()
    return as_of - timedelta(days=(as_of.weekday() + 1) % 7)


def is_full_week(wk_start, wk_end):
    """週日～週六整週（正式週報）；其他都是提前版或自訂區間。"""
    return wk_start.weekday() == 6 and (wk_end - wk_start).days == 6


def compute_periods(wk_start, wk_end):
    year, prev_year = wk_start.year, wk_start.year - 1
    cross_month = wk_end.month != wk_start.month
    report_month = wk_start.month
    prev_month = report_month - 1 if report_month > 1 else 12
    prev_mo_year = year if report_month > 1 else year - 1

    if cross_month:
        mo_start = date(year, report_month, 1)
        mo_end = date(year, report_month, engine.monthrange(year, report_month)[1])
        lm_start = date(prev_mo_year, prev_month, 1)
        lm_end = date(prev_mo_year, prev_month, engine.monthrange(prev_mo_year, prev_month)[1])
        ly_start = date(prev_year, report_month, 1)
        ly_end = date(prev_year, report_month, engine.monthrange(prev_year, report_month)[1])
    else:
        mo_start = date(year, report_month, 1)
        mo_end = wk_end
        lm_last = engine.monthrange(prev_mo_year, prev_month)[1]
        lm_start = date(prev_mo_year, prev_month, 1)
        lm_end = date(prev_mo_year, prev_month, min(wk_end.day, lm_last))
        ly_last = engine.monthrange(prev_year, report_month)[1]
        ly_start = date(prev_year, report_month, 1)
        ly_end = date(prev_year, report_month, min(wk_end.day, ly_last))

    prev_wk_end = wk_start - timedelta(days=1)
    prev_wk_start = prev_wk_end - timedelta(days=6)
    return {
        "wk_start": wk_start,
        "wk_end": wk_end,
        "prev_wk_start": prev_wk_start,
        "prev_wk_end": prev_wk_end,
        "mo_start": mo_start,
        "mo_end": mo_end,
        "lm_start": lm_start,
        "lm_end": lm_end,
        "ly_start": ly_start,
        "ly_end": ly_end,
        "ytd_cur_start": date(year, 1, 1),
        "ytd_prv_start": date(prev_year, 1, 1),
    }


# 進階「自訂計算區間」：前端欄位名 → dates 鍵（本週 wkStart/wkEnd 在 compute_periods 前已套用為基準）
PERIOD_OVERRIDE_KEYS = {
    "prevWkStart": "prev_wk_start",
    "prevWkEnd": "prev_wk_end",
    "moStart": "mo_start",
    "moEnd": "mo_end",
    "lmStart": "lm_start",
    "lmEnd": "lm_end",
    "lyStart": "ly_start",
    "lyEnd": "ly_end",
}

# (起鍵, 迄鍵, 顯示名) 供區間合法性檢查
PERIOD_PAIRS = [
    ("prev_wk_start", "prev_wk_end", "上週"),
    ("wk_start", "wk_end", "本週"),
    ("mo_start", "mo_end", "本月"),
    ("lm_start", "lm_end", "上月"),
    ("ly_start", "ly_end", "去年同期"),
]


def apply_period_overrides(dates, overrides, log=lambda m: None):
    """套用進階面板的自訂區間（提供才覆寫），並驗證各組起訖合法。"""
    applied = []
    for okey, dkey in PERIOD_OVERRIDE_KEYS.items():
        raw = overrides.get(okey)
        if raw:
            dates[dkey] = parse_date(raw)
            applied.append(dkey)
    for skey, ekey, label in PERIOD_PAIRS:
        if dates[ekey] < dates[skey]:
            raise ValueError(f"{label}區間的結束日早於起始日")
    if applied:
        log(f"套用自訂區間：上週 {dates['prev_wk_start']}~{dates['prev_wk_end']}、"
            f"本月 {dates['mo_start']}~{dates['mo_end']}、上月 {dates['lm_start']}~{dates['lm_end']}、"
            f"去年同期 {dates['ly_start']}~{dates['ly_end']}")


def compile_java(source_name):
    source = ROOT / source_name
    target = ROOT / source_name.replace(".java", ".class")
    if target.exists() and target.stat().st_mtime >= source.stat().st_mtime:
        return
    proc = subprocess.run(
        [JAVAC, "-cp", JAVA_CP, str(source)],
        cwd=str(ROOT),
        text=True,
        capture_output=True,
        timeout=30,
    )
    if proc.returncode != 0:
        raise RuntimeError(proc.stderr.strip() or proc.stdout.strip())


def run_remote(sql, timeout=180, max_rows=100000):
    compile_java("EPBReportQuery.java")
    proc = subprocess.run(
        [
            JAVA,
            "-Dsun.net.client.defaultConnectTimeout=5000",
            "-Dsun.net.client.defaultReadTimeout=120000",
            "-Duser.timezone=Asia/Taipei",   # ERP 日期是台灣當地日期；Mac 在國外時區時不固定會整份偏一天
            f"-Depb.wsdl={EPB_WSDL_URL}",
            "-cp",
            JAVA_CP,
            "EPBReportQuery",
            sql,
            str(max_rows),
        ],
        cwd=str(ROOT),
        text=True,
        capture_output=True,
        timeout=timeout,
    )
    if proc.returncode != 0:
        raise RuntimeError((proc.stderr or proc.stdout).strip())
    lines = [line for line in proc.stdout.splitlines() if line.strip()]
    if not lines:
        return [], []
    reader = csv.reader(lines, delimiter="\t")
    rows = list(reader)
    headers = rows[0]
    return headers, rows[1:]


def number(value):
    if value in (None, ""):
        return 0.0
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return 0.0


def text(value):
    return "" if value is None else str(value).strip()


def empty_standard_df():
    df = pd.DataFrame(columns=STANDARD_COLUMNS)
    df["NET"] = pd.Series(dtype=float)
    return df


def standardize_remote_records(records):
    rows = []
    for rec in records:
        trans_code = text(rec.get("TRANS_TYPE")).upper()
        doc_date = pd.to_datetime(text(rec.get("DOC_DATE"))[:19], errors="coerce")
        qty = number(rec.get("STK_QTY"))
        line_total_net = number(rec.get("LINE_TOTAL_NET"))
        line_tax = number(rec.get("LINE_TAX"))
        gross_amount = line_total_net + line_tax
        unit_cost = number(rec.get("TRN_COST_PRICE")) or number(rec.get("COST_PRICE"))
        rows.append(
            {
                "交易類型": TRANS_TYPE_MAP.get(trans_code, trans_code or "銷售"),
                "單據日期": doc_date,
                "單據代碼": text(rec.get("DOC_ID")),
                "員工代碼": text(rec.get("EMP_ID1")),
                "員工名稱": text(rec.get("EMP_NAME")),
                "員工英文名": text(rec.get("EMP_NAME_LANG")),
                "存貨代碼": text(rec.get("STK_ID")),
                "名稱": text(rec.get("NAME")),
                "數量": qty,
                "銷售金額(含稅)": gross_amount,
                "銷退金額": 0.0,
                "單位成本": unit_cost,
                "品牌代碼": number(rec.get("BRAND_ID")),
                "類別1代碼": number(rec.get("CAT1_ID")),
                "類別3代碼": number(rec.get("CAT3_ID")),
                "類別4代碼": number(rec.get("CAT4_ID")),
                "類別6代碼": number(rec.get("CAT6_ID")),
                "折扣": number(rec.get("DISC_NUM")),
                "等級代碼": "",
                "淨銷售金額(未稅)": line_total_net,
                "促銷活動名稱": text(rec.get("MC_NAME")),
                # 尾款列 NET=0，實際出貨金額在 LINE_TOTAL_AFTDISC（第 6 頁「訂單出貨金額(b)」）
                "折後金額": number(rec.get("LINE_TOTAL_AFTDISC")),
                "活動細項": text(rec.get("SUB_MC_REMARK")),   # 主機活動頁：ERP 子活動說明
            }
        )
    if not rows:
        return empty_standard_df()
    df = pd.DataFrame(rows, columns=STANDARD_COLUMNS)
    df["單據日期"] = pd.to_datetime(df["單據日期"])
    df["存貨代碼"] = df["存貨代碼"].astype(str).str.strip()
    df["員工代碼"] = df["員工代碼"].astype(str).str.strip()
    df["等級代碼"] = df["等級代碼"].astype(str).str.strip()
    for col in ["品牌代碼", "類別1代碼", "類別3代碼", "類別4代碼", "類別6代碼"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df["NET"] = df["銷售金額(含稅)"].fillna(0) + df["銷退金額"].fillna(0)
    return df


def remote_sales_df(shop_id, ranges, extra_where=""):
    """ranges: [(start_date, end_date), ...]。多組區間以 OR 合併成單一 SQL，
    只啟動一次 JVM / 一次 SOAP 來回，由呼叫端再依日期切分。extra_where：額外的 SQL 條件（例：限定類別 6）。"""
    ranges = [(s, e) for s, e in ranges if e >= s]
    if not ranges:
        return empty_standard_df()
    date_conds = " or ".join(
        f"(l.doc_date >= to_date({quote_sql(s.isoformat())}, 'yyyy-mm-dd')"
        f" and l.doc_date < to_date({quote_sql((e + timedelta(days=1)).isoformat())}, 'yyyy-mm-dd'))"
        for s, e in ranges
    )
    sql = f"""
select
  l.trans_type,
  l.doc_date,
  l.doc_id,
  l.emp_id1,
  coalesce(e.name, u.name, l.emp_id1) as emp_name,
  e.name_lang as emp_name_lang,
  l.emp_id2,
  l.stk_id,
  l.name,
  l.stk_qty,
  l.line_total_net,
  l.line_tax,
  l.line_total,
  l.line_total_aftdisc,
  l.cost_price,
  l.trn_cost_price,
  l.brand_id,
  l.cat1_id,
  l.cat3_id,
  l.cat4_id,
  l.cat6_id,
  l.disc_num,
  l.line_no,
  m.mc_name,
  l.sub_mc_remark
from poslinev_bi l
-- 姓名查 EP_EMP（ep_user 是登入帳號，工讀生等沒有）；EP_EMP 同人多列，先合併避免銷售列重複
left join (select emp_id, max(name) as name, max(name_lang) as name_lang from ep_emp group by emp_id) e
  on e.emp_id = l.emp_id1
left join ep_user u on u.user_id = l.emp_id1
left join pos_mc_code m on m.mc_id = l.mc_id
where l.org_id = {quote_sql(ORG_ID)}
  and l.shop_id = {quote_sql(shop_id)}
  and ({date_conds}){f" and ({extra_where})" if extra_where else ""}
order by l.doc_date, l.doc_id, l.line_no
"""
    headers, rows = run_remote(sql, max_rows=500000)
    records = []
    for row in rows:
        row = (row + [""] * len(headers))[: len(headers)]
        records.append({headers[i].upper(): row[i] for i in range(len(headers))})
    return standardize_remote_records(records)


_SACARE_CACHE = {"mtime": None, "prices": None}
_C6_NAME_CACHE = {}


def load_c6_names():
    """ERP 類別 6 名稱（STKCAT6），供 3PP 類別細分頁列名；名稱去掉括號後的韓文。查詢失敗回空 dict（列名改顯示代碼）。"""
    if not _C6_NAME_CACHE:
        headers, rows = run_remote(
            "select cat6_id, name from stkcat6 where org_id is null", timeout=60)  # 類別主檔不分公司（org_id 空值）
        for row in rows:
            try:
                code = float(row[0])
            except (TypeError, ValueError, IndexError):
                continue
            _C6_NAME_CACHE[code] = text(row[1]).split("(")[0].strip()
    return dict(_C6_NAME_CACHE)


_C4_NAME_CACHE = {}


def load_c4_names():
    """ERP 類別 4 名稱（STKCAT4），供個人客單價頁細項平均單價欄名。查詢失敗由呼叫端處理（欄名改顯示代碼）。"""
    if not _C4_NAME_CACHE:
        headers, rows = run_remote("select cat4_id, name from stkcat4 where org_id is null", timeout=60)
        for row in rows:
            try:
                _C4_NAME_CACHE[float(row[0])] = _strip_korean(text(row[1]))
            except (TypeError, ValueError, IndexError):
                continue
    return dict(_C4_NAME_CACHE)


def _strip_korean(name):
    """類別名稱後面接著韓文翻譯（例「CPU/iOS通用週邊配件CPU/iOS 공용주변기기」）：
    從第一個韓文字切掉，再去掉翻譯前段重複的英文字頭。"""
    hangul = re.search(r"[\u1100-\u11ff\u3130-\u318f\uac00-\ud7af]", name)
    if not hangul:
        return name.split("(")[0].strip()
    head = name[:hangul.start()].rstrip()
    lead = re.match(r"[A-Za-z0-9/ ]+", head)
    if lead:
        word = lead.group(0).strip()
        if word and head.endswith(word) and len(head) > len(word):
            head = head[: -len(word)].rstrip()
    return head.strip() or name


def load_launch_df(shop_id, wk_end):
    """新機上市追蹤頁：只抓追蹤機種（新機與對照機種）近 3 年的銷售列，加上 AppleCare+ 追蹤機種的 ACPP 列。"""
    acpp = "".join(f" or (l.cat3_id = 3032 and lower(l.name) like {quote_sql('%' + kw + '%')})"
                   for _, _, _, kw in engine.LAUNCH_ACPP)
    return remote_sales_df(shop_id, [(wk_end - timedelta(days=3 * 366), wk_end)],
                           extra_where="l.cat6_id in (" + ",".join(str(c) for c in engine.LAUNCH_C6) + ")" + acpp)


def epb_emp_names(codes):
    """EP_EMP 員工中文名／英文名：{code: (name, name_lang)}。ep_user 沒有工讀生，所以用 EP_EMP。
    同一人可能多列（有的英文名空白），合併取非空值。"""
    codes = sorted({text(c) for c in codes if text(c)})
    if not codes:
        return {}
    headers, rows = run_remote(
        "select distinct emp_id, name, name_lang from ep_emp where emp_id in ("
        + ",".join(quote_sql(c) for c in codes) + ")", timeout=60)
    result = {}
    for row in rows:
        code, name, name_lang = text(row[0]), text(row[1]), text(row[2])
        cn, en = result.get(code, ("", ""))
        result[code] = (cn or name, en or name_lang)
    return result


def store_employee_options(shop_id, days=90):
    """MySetup 設定卡的員工下拉：近 days 天在本店有交易的員工（SA999 總公司沖帳除外）。"""
    since = (date.today() - timedelta(days=days)).isoformat()
    headers, rows = run_remote(
        "select distinct emp_id1 from poslinev_bi where org_id = '01' and shop_id = "
        + quote_sql(shop_id)
        + f" and doc_date >= to_date('{since}', 'yyyy-mm-dd')", timeout=120)
    codes = [text(r[0]) for r in rows if text(r[0]) and text(r[0]) != engine.VOUCHER_SETTLE_EMP]
    names = epb_emp_names(codes)
    return [
        {"code": c, "name": names.get(c, ("", ""))[0], "nameLang": names.get(c, ("", ""))[1]}
        for c in sorted(codes)
    ]


MYSETUP_SHEETS = (("13.個人週主機", "wk_start", "wk_end"), ("14.個人月主機", "mo_start", "mo_end"))
MYSETUP_COUNT_COL, MYSETUP_RATE_COL = 23, 24   # W 提交數量、X 提交率
MYSETUP_DEVICE_COLS = (2, 6, 10, 15)           # 提交率分母：CPU＋iPad＋iPhone＋Watch 台數


def _sheet_device_total(ws, row):
    return sum(ws.cell(row=row, column=c).value or 0 for c in MYSETUP_DEVICE_COLS)


# ─── 員工姓名顯示（週報小幫手每店設定：英文名／中文名／別名，可複選；預設英文名）──────
EMP_DISPLAY_FIELDS = ("cn", "en", "alias")   # 串接順序固定：中文 → 英文 → 別名
_DISPLAY_OVERRIDE = None


def normalize_emp_display(cfg):
    """{fields:[cn/en/alias], aliases:{代碼: 別名}} → 清理過的設定；fields 空或無效時預設只顯示英文名。"""
    cfg = cfg if isinstance(cfg, dict) else {}
    fields = [f for f in EMP_DISPLAY_FIELDS if f in (cfg.get("fields") or [])] or ["en"]
    aliases = {text(k): text(v) for k, v in (cfg.get("aliases") or {}).items() if text(k) and text(v)}
    return {"fields": fields, "aliases": aliases}


@contextmanager
def emp_display_override(cfg):
    """週報小幫手的工作：門市的姓名顯示設定由 Worker 隨工作帶來，期間內不讀 local_config。"""
    global _DISPLAY_OVERRIDE
    prev = _DISPLAY_OVERRIDE
    _DISPLAY_OVERRIDE = normalize_emp_display(cfg)
    try:
        yield
    finally:
        _DISPLAY_OVERRIDE = prev


def _emp_display_cfg():
    if _DISPLAY_OVERRIDE is not None:
        return _DISPLAY_OVERRIDE
    return normalize_emp_display(_local_config().get("employeeDisplay"))


def emp_display_name(code, cn="", en=""):
    """依設定串出名字（不含代碼）；勾的欄位都空時退回中文名，再沒有回空字串。"""
    cfg = _emp_display_cfg()
    clean = lambda v: "" if text(v).lower() in ("", "nan", "none", text(code).lower()) else text(v)
    vals = {"cn": clean(cn), "en": clean(en), "alias": clean(cfg["aliases"].get(text(code), ""))}
    parts = []
    for f in cfg["fields"]:
        if vals[f] and vals[f].lower() not in (x.lower() for x in parts):
            parts.append(vals[f])
    return " ".join(parts) or vals["cn"]


def emp_label(code, cn="", en=""):
    """「代碼 名字」；沒有名字只顯示代碼。"""
    name = emp_display_name(code, cn, en)
    return f"{code} {name}" if name else code


def _code_label(code, emp_names):
    """不在報表員工列的員工代碼，補列時顯示「代碼 姓名」（查不到姓名只顯示代碼）。"""
    cn, en = emp_names.get(code) or ("", "")
    return emp_label(code, cn, en)


def _sheet_rows(ws, employees, extra_labels):
    """第 13/14 頁：員工列從第 3 列起，加總列在最後。extra_labels 是要補在加總列上方的列（MySetup、MyCoach 共用，
    已補過的同名列沿用）。回傳 ({code: row}, {label: row}, total_row)。"""
    total_row = next(r for r in range(3, ws.max_row + 1) if text(ws.cell(row=r, column=1).value) == "加總")
    first_extra = 3 + len(employees)
    existing = {text(ws.cell(row=r, column=1).value): r for r in range(first_extra, total_row)}
    missing = [label for label in dict.fromkeys(extra_labels) if label not in existing]
    if missing:
        ws.insert_rows(total_row, len(missing))
        for i, label in enumerate(missing):
            copy_row_style(ws, 3, total_row + i, ws.max_column)
            ws.cell(row=total_row + i, column=1).value = label
            existing[label] = total_row + i
        total_row += len(missing)
    return {code: 3 + i for i, (code, _) in enumerate(employees)}, existing, total_row


def _mysetup_detail_rows(ws, records, mapping, start, end, employees, row_of, total_row, emp_names):
    """分析頁「MySetup 提交細項」一期的列：各機種台數讀第 13/14 頁同一列（Mac／iPad／iPhone／Watch），
    提交數依 Device 欄拆；不在報表的員工與對不上的名字台數留空。"""
    devices = engine.MYSETUP_DETAIL_DEVICES
    units_at = lambda r: {d: ws.cell(row=r, column=c).value or 0 for d, c in zip(devices, MYSETUP_DEVICE_COLS)}
    counts, unmatched = mysetup.summarize_by_device(records, mapping, start, end)
    rows = [{"label": text(ws.cell(row=row_of[code], column=1).value) or code, "units": units_at(row_of[code]),
             "subs": counts.get(code, {})} for code, _ in employees]
    rows += [{"label": _code_label(code, emp_names), "units": {}, "subs": subs}
             for code, subs in counts.items() if code not in row_of]
    rows += [{"label": f"{name}（未對上）", "units": {}, "subs": subs} for name, subs in unmatched.items()]
    total_subs = {}
    for r in rows:
        for d, n in r["subs"].items():
            total_subs[d] = total_subs.get(d, 0) + n
    rows.append({"label": "門市合計", "units": units_at(total_row), "subs": total_subs, "total": True})
    return rows


def fill_mysetup_sheets(wb, shop_id, records, employees, dates, log=lambda m: None):
    """第 13/14 頁 W/X 欄：依 Submission Time 切本週／本月，對應到員工列；對不上的名字補列在加總列上方。"""
    names = [r["name"] for r in records]
    try:
        emp_names = epb_emp_names([code for code, _ in employees])
    except Exception as exc:  # 名字查不到時只剩人工對照規則可用
        emp_names = {}
        log(f"  ⚠ 員工姓名（EP_EMP）查詢失敗，MySetup 只套用人工對照規則：{exc}")
    mapping = mysetup.match_names(names, emp_names, mysetup.alias_codes(shop_id))
    by_how = {}
    for code, how in mapping.values():
        by_how[how] = by_how.get(how, 0) + 1
    log("  名字對應：" + "、".join(f"{k} {v} 人" for k, v in by_how.items()))

    in_report = {code for code, _ in employees}
    all_unmatched = {}
    detail_blocks = []
    week = None
    for sheet_name, start_key, end_key in MYSETUP_SHEETS:
        ws = wb[sheet_name]
        counts, unmatched, skipped = mysetup.summarize(records, mapping, dates[start_key], dates[end_key])
        if start_key == "wk_start":   # 本週每人提交數回報 Worker，閉店網站週進度改用這份正式數字
            week = {"week_start": dates["wk_start"].isoformat(), "counts": dict(counts),
                    "unmatched": [{"name": n, "count": c} for n, c in unmatched.items()]}
        for name, n in unmatched.items():   # 週跨月時本週可能有本月沒有的名字，兩頁取聯集（取較大筆數）
            all_unmatched[name] = max(all_unmatched.get(name, 0), n)
        # 不在報表員工列的：人工指定到本月沒交易的員工、或還沒對上的原始名字 → 補列在加總列上方
        extra = [(_code_label(code, emp_names), n) for code, n in counts.items() if code not in in_report]
        extra += [(f"{name}（未對上）", n) for name, n in unmatched.items()]
        row_of, extra_row, total_row = _sheet_rows(ws, employees, [label for label, _ in extra])
        for code, row in row_of.items():
            n = counts.get(code, 0)
            ws.cell(row=row, column=MYSETUP_COUNT_COL).value = n or None
            ws.cell(row=row, column=MYSETUP_RATE_COL).value = (
                engine.safe_rate(n, _sheet_device_total(ws, row)) if n else None)
        for label, n in extra:
            ws.cell(row=extra_row[label], column=MYSETUP_COUNT_COL).value = n
        total = sum(ws.cell(row=r, column=MYSETUP_COUNT_COL).value or 0 for r in range(3, total_row))
        ws.cell(row=total_row, column=MYSETUP_COUNT_COL).value = total or None
        ws.cell(row=total_row, column=MYSETUP_RATE_COL).value = (
            engine.safe_rate(total, _sheet_device_total(ws, total_row)) if total else None)
        detail_blocks.append((("本週" if start_key == "wk_start" else "本月")
                              + f" {dates[start_key]:%m/%d}~{dates[end_key]:%m/%d}",
                              _mysetup_detail_rows(ws, records, mapping, dates[start_key], dates[end_key],
                                                   employees, row_of, total_row, emp_names)))
        msg = f"  {sheet_name}：MySetup {total} 筆"
        if unmatched:
            msg += "；⚠ 未對上：" + "、".join(f"{k}（{v} 筆）" for k, v in unmatched.items())
        if skipped:
            msg += "；不計入：" + "、".join(f"{k}（{v} 筆）" for k, v in skipped.items())
        log(msg)
    engine.fill_sheet_mysetup_detail(wb, detail_blocks)
    mysetup.save_unmatched(shop_id, all_unmatched, dates["mo_end"].isoformat())
    employees_out = [{"code": code, "name": emp_names.get(code, ("", ""))[0], "nameLang": emp_names.get(code, ("", ""))[1]}
                     for code, _ in employees]
    return all_unmatched, employees_out, week


MYCOACH_DUE_COL, MYCOACH_ACTUAL_COL, MYCOACH_RATE_COL = 26, 27, 28   # Z 應充值數、AA 實際充值數、AB 儲值率


def _mycoach_due(ws, row):
    """MyCoach 應充值數（課時）：Mac 每台 4 節、iPhone／iPad／Watch 每台 2 節（同 MyCoach 儲值詳情的贈送規則）。"""
    v = lambda c: ws.cell(row=row, column=c).value or 0
    return v(2) * 4 + (v(6) + v(10) + v(15)) * 2


def fill_mycoach_sheets(wb, rows, employees, dates, log=lambda m: None):
    """第 13/14 頁 Z/AA/AB：充值紀錄「操作人」就是員工代碼，依儲值時間切本週／本月加總課時數。"""
    in_report = {code for code, _ in employees}
    others = {r["operator"] for r in rows if r["operator"] and r["operator"] not in in_report}
    try:
        emp_names = epb_emp_names(others) if others else {}
    except Exception:  # 查不到姓名只顯示代碼
        emp_names = {}
    for sheet_name, start_key, end_key in MYSETUP_SHEETS:
        ws = wb[sheet_name]
        hours = mycoach_client.hours_by_operator(rows, dates[start_key], dates[end_key])
        extra = [(_code_label(code, emp_names), n) for code, n in hours.items() if code not in in_report]
        row_of, extra_row, total_row = _sheet_rows(ws, employees, [label for label, _ in extra])
        for code, row in row_of.items():
            due, actual = _mycoach_due(ws, row), hours.get(code, 0)
            ws.cell(row=row, column=MYCOACH_DUE_COL).value = due or None
            ws.cell(row=row, column=MYCOACH_ACTUAL_COL).value = actual or None
            ws.cell(row=row, column=MYCOACH_RATE_COL).value = engine.safe_rate(actual, due) if due else None
        for label, n in extra:
            ws.cell(row=extra_row[label], column=MYCOACH_ACTUAL_COL).value = n
        tot = lambda c: sum(ws.cell(row=r, column=c).value or 0 for r in range(3, total_row))
        due, actual = tot(MYCOACH_DUE_COL), tot(MYCOACH_ACTUAL_COL)
        ws.cell(row=total_row, column=MYCOACH_DUE_COL).value = due or None
        ws.cell(row=total_row, column=MYCOACH_ACTUAL_COL).value = actual or None
        ws.cell(row=total_row, column=MYCOACH_RATE_COL).value = engine.safe_rate(actual, due) if due else None
        msg = f"  {sheet_name}：MyCoach 應充值 {due}、實際充值 {actual}"
        if extra:
            msg += "；不在員工列：" + "、".join(f"{k}（{v}）" for k, v in extra)
        log(msg)


def load_sacare_cached():
    """SAcare 價目表以檔案 mtime 快取，檔案沒變就不重讀 Excel。"""
    mtime = SACARE_PATH.stat().st_mtime
    if _SACARE_CACHE["mtime"] != mtime:
        _SACARE_CACHE["prices"] = engine.load_sacare(SACARE_PATH)
        _SACARE_CACHE["mtime"] = mtime
    return _SACARE_CACHE["prices"]


def load_epb_data(shop_id, dates, quarter_start):
    sacare_prices = load_sacare_cached()
    # 納入 Sheet 16/17 年對年區間（截止日可由前端自訂，可能晚於週結束日）
    yoy_cur_s, yoy_cur_e, yoy_prv_s, yoy_prv_e = engine._yoy_periods(dates)
    # df_cur 涵蓋上週/本週/本月/上月，df_prev 涵蓋去年同期；納入自訂覆寫區間邊界以確保資料齊全
    # 個人近 8 週走勢頁：往前多抓 7 週
    cur_start = min(dates["ytd_cur_start"], dates["prev_wk_start"], dates["wk_start"],
                    dates["mo_start"], dates["lm_start"], quarter_start, yoy_cur_s,
                    dates["wk_start"] - timedelta(days=49))
    cur_end = max(dates["mo_end"], dates["wk_end"], dates["prev_wk_end"], dates["lm_end"], yoy_cur_e)
    prv_start = min(dates["ytd_prv_start"], dates["ly_start"], yoy_prv_s)
    prv_end = max(dates["ly_end"], yoy_prv_e)
    # 兩個年度區間合併成單一查詢（單次 JVM/SOAP），回來後依日期切分
    df_all = remote_sales_df(shop_id, [(cur_start, cur_end), (prv_start, prv_end)])
    dts = pd.to_datetime(df_all["單據日期"], errors="coerce")
    df_cur = df_all[(dts >= pd.Timestamp(cur_start)) & (dts < pd.Timestamp(cur_end + timedelta(days=1)))].reset_index(drop=True)
    df_prev = df_all[(dts >= pd.Timestamp(prv_start)) & (dts < pd.Timestamp(prv_end + timedelta(days=1)))].reset_index(drop=True)
    return df_cur, df_prev, sacare_prices, {
        "shopId": shop_id,
        "currentRange": f"{cur_start.isoformat()}~{cur_end.isoformat()}",
        "previousRange": f"{prv_start.isoformat()}~{prv_end.isoformat()}",
        "currentRows": int(len(df_cur)),
        "previousRows": int(len(df_prev)),
    }


# ─── ShopperTrak 來客數（人流）─────────────────────────────────────────
def _emp_count(payload):
    v = payload.get("employeeCount", payload.get("employee_count"))
    try:
        return int(v) if v not in (None, "") else None
    except (TypeError, ValueError):
        return None


def load_traffic(shop_id, dates, log=lambda m: None):
    """回傳 (traffic_sheet2, traffic_sheet10)。
    任何失敗（未裝套件 / 未設帳密 / 無 siteId / 登入或查詢錯誤）→ 回 ({}, {})，
    並記錄 log，讓報表「略過來客數、其餘照常產生」。"""
    if traffic_mod is None:
        log("未載入來客數模組，略過來客數")
        return {}, {}
    if not traffic_mod.has_credentials():
        log("未設定 ShopperTrak 帳密，略過來客數")
        return {}, {}
    if not traffic_mod.site_id_for_shop(shop_id):
        log(f"門市 {shop_id} 無對應 ShopperTrak siteId，略過來客數")
        return {}, {}

    periods2 = {
        "上週": (dates["prev_wk_start"], dates["prev_wk_end"]),
        "本週": (dates["wk_start"], dates["wk_end"]),
        "本月": (dates["mo_start"], dates["mo_end"]),
        "上月": (dates["lm_start"], dates["lm_end"]),
        "去年": (dates["ly_start"], dates["ly_end"]),
    }
    yoy_cur_s, yoy_cur_e, yoy_prv_s, yoy_prv_e = engine._yoy_periods(dates)
    periods10 = {"cur": (yoy_cur_s, yoy_cur_e), "prv": (yoy_prv_s, yoy_prv_e)}

    try:
        tasks = [("t2", name, s, e) for name, (s, e) in periods2.items()]
        tasks += [("t10", name, s, e) for name, (s, e) in periods10.items()]
        results = {}
        # 第一個區間先單獨查（觸發登入、建立 token 快取），其餘並行查詢
        first = tasks[0]
        results[first[:2]] = traffic_mod.get_traffic_total(shop_id, first[2], first[3], log=log)
        with ThreadPoolExecutor(max_workers=6) as pool:
            futures = {
                pool.submit(traffic_mod.get_traffic_total, shop_id, s, e, log=log): (which, name)
                for which, name, s, e in tasks[1:]
            }
            for fut, key in futures.items():
                results[key] = fut.result()
        t2 = {name: results[("t2", name)] for name in periods2}
        t10 = {name: results[("t10", name)] for name in periods10}
        log(f"  來客數：本週 {t2.get('本週'):,} / 本月 {t2.get('本月'):,}")
        return t2, t10
    except Exception as exc:
        log(f"  來客數查詢失敗，已略過：{exc}")
        return {}, {}


def load_traffic_daily(shop_id, dates, log=lambda m: None):
    """第 5 頁「門市人流」用的逐日來客數 {date: 人數}。

    失敗（未裝套件／未設帳密／無 siteId／查詢錯誤）→ 回 {}，該頁留空、其餘照常產生。
    區間：今年 1/1~本週結束日、去年 1/1~去年同日；若上週或上月落在去年（1 月的報表）
    再補抓一段。年度累積固定算到本週結束日，不跟隨前端「年對年截止日」。
    """
    if traffic_mod is None or not traffic_mod.has_credentials():
        return {}
    if not traffic_mod.site_id_for_shop(shop_id):
        return {}

    wk_end = dates["wk_end"]
    year = dates["wk_start"].year
    # _yoy_periods 不帶 yoy_end → 去年同日（含 2/29 夾擠）
    _, _, prv_start, prv_end = engine._yoy_periods({"wk_end": wk_end})
    ranges = [
        (date(year, 1, 1), wk_end),
        (prv_start, max(prv_end, dates["ly_end"])),
    ]
    back_start = min(dates["prev_wk_start"], dates["lm_start"])
    if back_start < date(year, 1, 1):
        ranges.append((back_start, date(year, 1, 1) - timedelta(days=1)))

    try:
        daily = {}
        for start, end in ranges:
            daily.update(traffic_mod.get_traffic_daily(shop_id, start, end, log=log))
        log(f"  人流逐日：{len(daily)} 天（{ranges[0][0]}~{wk_end} 等 {len(ranges)} 段）")
        return daily
    except Exception as exc:
        log(f"  人流逐日查詢失敗，已略過：{exc}")
        return {}


# ─── DSS 搭售統計（Sheet 10/11）─────────────────────────────────────────
# Sheet 10「搭售統計_週」：本期＝本週（週日～週六），歷史 3 列＝前 3 個完整週（W{財務季週次}）
# Sheet 11「搭售統計_月」：本期比照其他月報表 compute_periods() 的 mo_start~mo_end
#   （跨月週取 wk_start 那個月的整月，同月週則取 1 日～週結束日），歷史 3 列＝前 3 個完整日曆月（{n}月）
# 定義（2026-06 與 DSS「3PP搭售率報表(人)」逐格核對確認）：
#   m=搭售台數（有搭配件的主機）、s=配件數、ms=零搭售台數
#   搭售率=s/m、零搭售比例=ms/(m+ms)、AA 3PP搭售率=Σs/Σm

BUNDLE_SHEET_WEEK = "10.搭售統計_週"
BUNDLE_SHEET_MONTH = "11.搭售統計_月"
# 各機種欄位起點（B/G/L/Q/V），每組 5 欄：台數、配件、搭售率、零搭售、零搭售比例
BUNDLE_GROUP_COLS = (("cpu", 2), ("iphone", 7), ("ipad", 12),
                     ("watch", 17), ("airpods", 22))
BUNDLE_3PP_COL = 27  # AA


def load_bundle_stats(shop_id, wk_start, wk_end, mo_start, mo_end, fiscal_start, log=lambda m: None):
    """抓搭售統計（8 個區間）。預設 EPB 直接計算（免登入），失敗自動退 DSS。

    local_config.json 可設 "bundleSource": "dss" 強制改回 DSS 為主。
    EPB 演算法與 DSS 經 5 週 155 數據點驗證（154 吻合，唯一差異為 DSS 端漏單）。
    失敗回 None → 略過 Sheet 10/11。mo_start/mo_end 直接沿用 compute_periods() 算好的
    「本月」區間，與 Sheet 12/14/15/16 等其他月報表口徑一致（含進階自訂區間覆寫）。
    """
    periods = {("w", 0): (wk_start, wk_end)}
    for i in range(1, 8):   # 前 3 週給第 10 頁；前 7 週給個人近 8 週走勢頁
        s = wk_start - timedelta(days=7 * i)
        periods[("w", i)] = (s, s + timedelta(days=6))
    periods[("m", 0)] = (mo_start, mo_end)
    cursor = mo_start
    for i in (1, 2, 3):
        last_end = cursor - timedelta(days=1)
        periods[("m", i)] = (last_end.replace(day=1), last_end)
        cursor = last_end.replace(day=1)

    # bundleSource=dss → 強制只用 DSS（不退回 EPB）；預設 EPB 為主、DSS 備援
    forced_dss = bool(traffic_mod and traffic_mod.load_config().get("bundleSource") == "dss")
    order = ["dss"] if forced_dss else ["epb", "dss"]

    def via_epb():
        span_lo = min(s for s, _ in periods.values())
        span_hi = max(e for _, e in periods.values())
        prefetched = _epb_bundle_query(shop_id, span_lo, span_hi)
        return {key: epb_bundle_stats(shop_id, s, e, _prefetched=prefetched)
                for key, (s, e) in periods.items()}

    def via_dss():
        if dss_mod is None:
            raise RuntimeError("DSS 模組未載入")
        if not dss_mod.is_logged_in():
            raise RuntimeError("DSS 未登入")
        results = {}
        items = list(periods.items())
        # 第一個區間先單獨查（確認 session / 取 CSRF），其餘並行
        first_key, (fs, fe) = items[0]
        results[first_key] = dss_mod.fetch_bundle_stats(shop_id, fs, fe, log=log)
        with ThreadPoolExecutor(max_workers=4) as pool:
            futures = {pool.submit(dss_mod.fetch_bundle_stats, shop_id, s, e): key
                       for key, (s, e) in items[1:]}
            for fut, key in futures.items():
                results[key] = fut.result()
        return results

    results = None
    for source in order:
        try:
            results = via_epb() if source == "epb" else via_dss()
            log(f"  搭售統計來源：{source.upper()}{'（強制 DSS）' if forced_dss else ''}")
            break
        except Exception as exc:
            log(f"  搭售統計 {source.upper()} 查詢失敗：{exc}")
    if results is None:
        log("  ✗ 搭售統計無法取得，略過 Sheet 10/11"
            + ("（強制 DSS 模式：請先登入 DSS 或取消強制）" if forced_dss else ""))
        return None

    def label_week(idx):
        s = periods[("w", idx)][0]
        if fiscal_start:
            _, w_num = engine.compute_fiscal_week_number(s, fiscal_start)
            return f"W{w_num}"
        return f"前{idx}週"

    return {
        "week": {
            "current": results[("w", 0)],
            "history": [(label_week(i), results[("w", i)]) for i in (1, 2, 3)],
        },
        "weeks8": [(periods[("w", i)][0], results[("w", i)]) for i in range(7, -1, -1)],
        "month": {
            "current": results[("m", 0)],
            "history": [(f"{periods[('m', i)][0].month}月", results[("m", i)])
                        for i in (1, 2, 3)],
        },
    }


def _bundle_totals(rows):
    tot = {k: {"m": 0, "s": 0, "ms": 0} for k, _ in BUNDLE_GROUP_COLS}
    for r in rows:
        for k in tot:
            for f in ("m", "s", "ms"):
                tot[k][f] += (r.get(k) or {}).get(f, 0)
    return tot


def _write_bundle_row(ws, row, label, stats):
    ws.cell(row=row, column=1).value = label
    sum_m = sum_s = 0
    for k, base in BUNDLE_GROUP_COLS:
        g = stats.get(k) or {"m": 0, "s": 0, "ms": 0}
        m, s, ms = g["m"], g["s"], g["ms"]
        sum_m += m
        sum_s += s
        ws.cell(row=row, column=base).value = m
        ws.cell(row=row, column=base + 1).value = s
        ws.cell(row=row, column=base + 2).value = round(s / m, 2) if m else None
        ws.cell(row=row, column=base + 3).value = ms
        ws.cell(row=row, column=base + 4).value = round(ms / (m + ms), 2) if (m + ms) else None
    ws.cell(row=row, column=BUNDLE_3PP_COL).value = round(sum_s / sum_m, 2) if sum_m else None


def _fill_bundle_sheet(ws, data, employees):
    """employees=[(code, name)]；員工列依報表員工順序，配 DSS emp_id 對應資料。"""
    by_id = {r["empId"]: r for r in data["current"]}
    matched = set()
    rows = []
    for code, name in employees:
        r = by_id.get(code)
        if r:
            matched.add(code)
        # 報表員工一律用報表員工名（依門市姓名顯示設定），不用 DSS 的姓名
        rows.append((name, r or {}))
    # DSS 有、但不在報表員工清單者也補列出，避免漏資料
    for r in data["current"]:
        if r["empId"] not in matched and any((r.get(k) or {}).get(f) for k, _ in BUNDLE_GROUP_COLS for f in ("m", "s", "ms")):
            rows.append((r.get("empName") or r["empId"], r))

    # 調整員工列數：模板第 2 列起至 Total 前一列
    total_row = next(
        (r for r in range(2, ws.max_row + 1) if str(ws.cell(row=r, column=1).value).strip() == "Total"),
        None,
    )
    if total_row is None:
        raise RuntimeError(f"{ws.title}：找不到 Total 列")
    slots = total_row - 2
    if len(rows) > slots:
        ws.insert_rows(total_row, len(rows) - slots)
        for r in range(total_row, total_row + len(rows) - slots):
            for c in range(1, ws.max_column + 1):
                ws.cell(row=r, column=c)._style = copy.copy(ws.cell(row=2, column=c)._style)
        total_row += len(rows) - slots
    elif len(rows) < slots:
        ws.delete_rows(2 + len(rows), slots - len(rows))
        total_row -= slots - len(rows)

    for i, (display, r) in enumerate(rows):
        _write_bundle_row(ws, 2 + i, display, r)
    _write_bundle_row(ws, total_row, "Total", _bundle_totals(data["current"]))
    for j, (label, hist_rows) in enumerate(data["history"]):
        _write_bundle_row(ws, total_row + 1 + j, label, _bundle_totals(hist_rows))


def fill_bundle_sheets(wb, bundle, employees, log=lambda m: None):
    _fill_bundle_sheet(wb[BUNDLE_SHEET_WEEK], bundle["week"], employees)
    _fill_bundle_sheet(wb[BUNDLE_SHEET_MONTH], bundle["month"], employees)


def clear_bundle_sheets(wb):
    """搭售統計抓不到時，避免輸出保留模板中的舊樣本數字。"""
    for sheet_name in (BUNDLE_SHEET_WEEK, BUNDLE_SHEET_MONTH):
        ws = wb[sheet_name]
        total_row = next(
            (r for r in range(2, ws.max_row + 1)
             if str(ws.cell(row=r, column=1).value).strip() == "Total"),
            None,
        )
        for row in range(2, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                if row == total_row and col == 1:
                    ws.cell(row=row, column=col).value = "Total"
                else:
                    ws.cell(row=row, column=col).value = None


# ─── EPB 並行計算搭售統計（反推 DSS 規則；2026-06 逐列驗證，2026-08 補最高價/產業排除）──
# 規則（與 DSS「3PP搭售率報表」完全重現）：
#   主機：C3=3001 且 C4∈{4001,4002}=CPU / 4004=iPhone / {4005,4006,4041}=iPad / 4038=Watch；
#         AirPods＝C3=3002 且 C4=4014 且 C6∈C6_AIRPODS
#   配件：C3=3003（3PP）。歸類：跟著「同單最高價主機」的類別（3001 主機層優先於 AirPods 層）；
#         同單無主機→跟著同 VIP 當日最高價主機（VIP 當日無主機→不計）
#   搭售：每單每類別有歸類配件時，該類「單價最高的 1 台」記搭售、其餘記零搭售（POS 組合販賣行為）；
#         純配件單可讓同 VIP 同日同類別尚無搭售的 1 台零搭售升級為搭售
#   排除：會員產業 OCCUPATION_ID 88（企業公司戶）、99（通訊業/大量購買）整張單不列入統計
#   交易：A/H 正計、E 負計（qty 相加自然沖銷）

BUNDLE_CERT_BRANDS = {881.0, 885.0, 886.0, 888.0}   # 認證機/整新機品牌：bypass C3，DSS 一樣計主機

# 會員產業代碼（POS_VIP_MAS.OCCUPATION_ID）：DSS 3PP 報表不計這兩類客戶的單
BUNDLE_EXCLUDE_OCC = {"88", "99"}   # 88=企業公司戶、99=通訊業（大量購買）


def _bundle_mach_cat(c3, c4, c6, brand=None):
    if c3 == 3001.0 or (brand in BUNDLE_CERT_BRANDS):
        if c4 in (4001.0, 4002.0):
            return "cpu"
        if c4 == 4004.0:
            return "iphone"
        if c4 in (4005.0, 4006.0, 4041.0):
            return "ipad"
        if c4 == 4038.0:
            return "watch"
    if c4 == 4014.0 and c6 in engine.C6_AIRPODS:
        return "airpods"
    return None


def _epb_bundle_query(shop_id, start_d, end_d):
    headers, raw = run_remote(f"""
select doc_id, trans_type, emp_id1, stk_qty, line_total_net,
       cat3_id, cat4_id, cat6_id, brand_id, coalesce(vip_id,'') vip,
       coalesce(occupation_id,'') occ, to_char(doc_date,'yyyymmdd') dd
from poslinev_bi
where shop_id = {quote_sql(str(shop_id))} and org_id = '01'
  and doc_date >= to_date('{start_d.isoformat()}','yyyy-mm-dd')
  and doc_date <  to_date('{(end_d + timedelta(days=1)).isoformat()}','yyyy-mm-dd')
order by doc_id, line_no
""", max_rows=200000)
    return headers, raw


def epb_bundle_stats(shop_id, start_d, end_d, _prefetched=None):
    """以 EPB poslinev_bi 重現 DSS 搭售統計。回傳格式同 dss_client.fetch_bundle_stats。

    _prefetched=(headers, raw)：跨期間共用同一次大區間查詢（VIP 配對以「日」為界，切片安全）。
    """
    headers, raw = _prefetched if _prefetched else _epb_bundle_query(shop_id, start_d, end_d)
    idx = {c: i for i, c in enumerate(headers)}
    lo, hi = start_d.strftime("%Y%m%d"), end_d.strftime("%Y%m%d")
    raw = [r for r in raw if lo <= r[idx["DD"]] <= hi]

    def numf(v):
        try:
            return float(str(v).replace(",", ""))
        except (TypeError, ValueError):
            return 0.0

    docs = {}
    for r in raw:
        # 僅 A=銷售 / E=銷退 / H=尾款 進統計（DSS 明細不含 G 訂金 / J 退訂）
        if r[idx["TRANS_TYPE"]] not in ("A", "E", "H"):
            continue
        if (r[idx["OCC"]] or "").strip() in BUNDLE_EXCLUDE_OCC:
            continue   # 企業公司戶／通訊業大量購買，DSS 不列入
        docs.setdefault(r[idx["DOC_ID"]], []).append(r)

    def doc_vip(lines):
        v = (lines[0][idx["VIP"]] or "").strip()
        return v if v not in ("", "0") else None   # 無會員不做跨單配對

    def unit_price(r):
        qty = abs(numf(r[idx["STK_QTY"]])) or 1.0
        return abs(numf(r[idx["LINE_TOTAL_NET"]])) / qty

    # VIP-day 主機類別 → 該類別當日最高單價（3001 主機與 AirPods 分開記，歸類時 3001 優先）
    vipday_m3001, vipday_mair = {}, {}
    for lines in docs.values():
        vip = doc_vip(lines)
        if not vip:
            continue
        for r in lines:
            g = _bundle_mach_cat(numf(r[idx["CAT3_ID"]]), numf(r[idx["CAT4_ID"]]),
                                 numf(r[idx["CAT6_ID"]]), numf(r[idx["BRAND_ID"]]))
            if not g:
                continue
            key = (vip, r[idx["DD"]])
            pool = vipday_mair if g == "airpods" else vipday_m3001
            cats = pool.setdefault(key, {})
            cats[g] = max(cats.get(g, 0.0), unit_price(r))

    def top_cat(cats):
        """cats={類別: 最高單價} → 單價最高的類別（DSS：配件全部掛同單最高價主機）。"""
        return max(cats.items(), key=lambda kv: kv[1])[0] if cats else None

    entries = []   # (emp, cat, kind B/A/Z, qty, vip, dd)
    free_acc = {}  # (vip, dd, cat) → 純配件單配件數
    for lines in docs.values():
        vip, dd = doc_vip(lines), lines[0][idx["DD"]]
        machs, accs = [], []
        for r in lines:
            c3, c4, c6 = numf(r[idx["CAT3_ID"]]), numf(r[idx["CAT4_ID"]]), numf(r[idx["CAT6_ID"]])
            g = _bundle_mach_cat(c3, c4, c6, numf(r[idx["BRAND_ID"]]))
            if g:
                machs.append((r, g))
            elif c3 == 3003.0:
                accs.append(r)
        m3001, mair = {}, {}
        for r, g in machs:
            pool = mair if g == "airpods" else m3001
            pool[g] = max(pool.get(g, 0.0), unit_price(r))
        acc_cat_count = {}
        for r in accs:
            g, is_free = None, False
            # 歸類優先序：同單 3001 主機 → 同單 AirPods → 同 VIP 當日 3001 → 當日 AirPods；
            # 每一層取該層「單價最高」的主機類別
            for cats, free in ((m3001, False), (mair, False),
                               (vipday_m3001.get((vip, dd), {}) if vip else {}, True),
                               (vipday_mair.get((vip, dd), {}) if vip else {}, True)):
                if cats:
                    g, is_free = top_cat(cats), free
                    break
            if g is None:
                continue   # 無任何主機脈絡 → 不列入統計（與 DSS 明細一致）
            if is_free:
                key = (vip, dd, g)
                free_acc[key] = free_acc.get(key, 0) + 1
            acc_cat_count[g] = acc_cat_count.get(g, 0) + 1
            entries.append((r[idx["EMP_ID1"]], g, "A", numf(r[idx["STK_QTY"]]), vip, dd))
        bycat = {}
        for r, g in machs:
            bycat.setdefault(g, []).append(r)
        for g, ms in bycat.items():
            for i, r in enumerate(sorted(ms, key=unit_price, reverse=True)):
                kind = "B" if (acc_cat_count.get(g, 0) > 0 and i == 0) else "Z"
                entries.append((r[idx["EMP_ID1"]], g, kind, numf(r[idx["STK_QTY"]]), vip, dd))

    has_b = {(vip, dd, g) for _, g, kind, _, vip, dd in entries if kind == "B" and vip}
    upgraded = set()
    fixed = []
    for emp, g, kind, qty, vip, dd in entries:
        key = (vip, dd, g)
        if (kind == "Z" and vip and free_acc.get(key, 0) > 0
                and key not in has_b and key not in upgraded):
            upgraded.add(key)
            kind = "B"
        fixed.append((emp, g, kind, qty))

    by_emp = {}
    for emp, g, kind, qty in fixed:
        slot = by_emp.setdefault(emp, {k: {"m": 0, "s": 0, "ms": 0} for k in
                                       ("cpu", "iphone", "ipad", "watch", "airpods")})
        field = {"B": "m", "A": "s", "Z": "ms"}[kind]
        slot[g][field] += int(qty)
    return [{"empId": emp, "empName": emp, **stats} for emp, stats in sorted(by_emp.items())]


# ─── 免登入門市清單 ────────────────────────────────────────────────────
def list_stores():
    """回傳所有可選門市。先嘗試 EPB 門市主檔（免使用者權限），
    失敗則退回後備硬編清單。回傳 {items:[{storeId,name}], default}。
    """
    items = []
    sql = (
        f"select shop_id, name from pos_shop "
        f"where org_id = {quote_sql(ORG_ID)} order by shop_id"
    )
    by_id = {}
    try:
        headers, rows = run_remote(sql, timeout=60)
        for row in rows:
            row = (row + [""] * len(headers))[: len(headers)]
            rec = {headers[i].upper(): row[i] for i in range(len(headers))}
            sid = text(rec.get("SHOP_ID"))
            if sid:
                by_id[sid] = text(rec.get("NAME")) or sid
    except Exception:
        by_id = {}
    # 補上後備清單中 EPB 未回傳的門市（如新門市 068），EPB 名稱優先
    for sid, name in FALLBACK_STORES.items():
        by_id.setdefault(sid, name)
    items = [{"storeId": sid, "name": by_id[sid]} for sid in SELECTABLE_STORES if sid in by_id]
    return {"items": items, "default": DEFAULT_SHOP_ID}


# ─── 員工解析 + 個人 sheet 動態重建（移植自 live-report-app）─────────────
def employees_from_sales(df, start_date, end_date, template_employees):
    if df.empty or "員工代碼" not in df.columns:
        return []
    template_names = {code: name for code, name in template_employees}
    d = engine.period(df, start_date, end_date)
    if d.empty:
        return []
    active = d[
        (d["員工代碼"].astype(str).str.strip() != "")
        & ((d["NET"].fillna(0).abs() > 0) | (d["數量"].fillna(0).abs() > 0))
    ].copy()
    if active.empty:
        return []
    employees = {}
    for _, row in active.iterrows():
        code = text(row.get("員工代碼"))
        if not code:
            continue
        name = text(row.get("員工名稱"))
        if not name or name == code:
            name = template_names.get(code, code)
            # 模板名是「代碼 姓名」顯示字串，只取姓名
            name = name[len(code):].strip() if name.startswith(code) else name
        employees[code] = emp_label(code, name, row.get("員工英文名"))
    return [(code, employees[code]) for code in sorted(employees)]


def resolve_report_employees(df_cur, dates, template_employees):
    # 員工列依「整月」有無交易判定：第 10/12/13 頁皆為整月，本週沒業績但整月
    # 有業績的員工（如月初有單、本週掛零）也要列出；第 13 頁(本週)對這些人顯示零，
    # 之後 filter_employees_by_report_numbers 再把整月全空者剔除。
    employees = employees_from_sales(df_cur, dates["mo_start"], dates["mo_end"], template_employees)
    return employees or []


def copy_row_style(ws, source_row, target_row, max_col):
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for col in range(1, max_col + 1):
        source = ws.cell(row=source_row, column=col)
        target = ws.cell(row=target_row, column=col)
        if source.has_style:
            target._style = copy.copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy.copy(source.alignment)
        if source.font:
            target.font = copy.copy(source.font)
        if source.fill:
            target.fill = copy.copy(source.fill)
        if source.border:
            target.border = copy.copy(source.border)


def rebuild_employee_sheet(ws, employees, start_row, template_employee_count, total_label="加總"):
    max_col = ws.max_column
    existing_total_row = start_row + template_employee_count
    data_style_row = start_row
    total_style_row = existing_total_row if existing_total_row <= ws.max_row else ws.max_row
    target_total_row = start_row + len(employees)
    clear_to = max(ws.max_row, target_total_row)

    for row in range(start_row, clear_to + 1):
        for col in range(1, max_col + 1):
            ws.cell(row=row, column=col).value = None
        copy_row_style(ws, data_style_row, row, max_col)

    for idx, (_, name) in enumerate(employees):
        row = start_row + idx
        ws.cell(row=row, column=1).value = name

    copy_row_style(ws, total_style_row, target_total_row, max_col)
    ws.cell(row=target_total_row, column=1).value = total_label
    if ws.max_row > target_total_row:
        ws.delete_rows(target_total_row + 1, ws.max_row - target_total_row)


def _snapshot_row(ws, row, max_col):
    """把整列的值與樣式抄一份下來（改列數時用來原樣搬到新位置）。"""
    return {
        "height": ws.row_dimensions[row].height,
        "cells": [
            {
                "value": ws.cell(row=row, column=col).value,
                "style": copy.copy(ws.cell(row=row, column=col)._style),
                "number_format": ws.cell(row=row, column=col).number_format,
            }
            for col in range(1, max_col + 1)
        ],
    }


def _restore_row(ws, row, snap, max_col):
    ws.row_dimensions[row].height = snap["height"]
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        info = snap["cells"][col - 1]
        cell.value = info["value"]
        cell._style = copy.copy(info["style"])
        cell.number_format = info["number_format"]


def rebuild_two_col_employee_sheet(ws, employees, total_label="Total"):
    """第 3/4 頁專用：A=員工編號、B=姓名，Total 列 A:B 合併。

    與 rebuild_employee_sheet 的差別：員工代碼與姓名分兩欄，且 Total 之後的列
    （Speakers 的空列 + 「年累積金額」列）要原樣保留、跟著 Total 一起位移，
    不能像 rebuild_employee_sheet 那樣直接刪掉。
    """
    max_col = ws.max_column
    total_row = next(
        (r for r in range(2, ws.max_row + 1)
         if str(ws.cell(row=r, column=1).value).strip() == total_label),
        None,
    )
    if total_row is None:
        raise RuntimeError(f"{ws.title}：找不到 {total_label} 列")

    total_snap = _snapshot_row(ws, total_row, max_col)
    tail_snaps = [_snapshot_row(ws, r, max_col) for r in range(total_row + 1, ws.max_row + 1)]
    # Total 列上的合併（A:B）先拆掉，改完列數再照新位置合回去
    total_merges = [(rng.min_col, rng.max_col, str(rng)) for rng in list(ws.merged_cells.ranges)
                    if rng.min_row == total_row and rng.max_row == total_row]
    for _, _, ref in total_merges:
        ws.unmerge_cells(ref)

    target_total_row = 2 + len(employees)
    last_row = target_total_row + len(tail_snaps)
    for row in range(2, max(ws.max_row, last_row) + 1):
        for col in range(1, max_col + 1):
            ws.cell(row=row, column=col).value = None
        copy_row_style(ws, 2, row, max_col)

    for idx, (code, display) in enumerate(employees):
        # employees 的顯示名為 "SA1092 Sam"（無姓名時只有代碼）→ 拆成兩欄
        name = display[len(code):].strip() if display.startswith(code) else display
        ws.cell(row=2 + idx, column=1).value = code
        ws.cell(row=2 + idx, column=2).value = name or None

    _restore_row(ws, target_total_row, total_snap, max_col)
    for i, snap in enumerate(tail_snaps):
        _restore_row(ws, target_total_row + 1 + i, snap, max_col)
    if ws.max_row > last_row:
        ws.delete_rows(last_row + 1, ws.max_row - last_row)
    for min_col, max_merge_col, _ in total_merges:
        ws.merge_cells(start_row=target_total_row, start_column=min_col,
                       end_row=target_total_row, end_column=max_merge_col)


def rebuild_employee_report_sheets(wb, employees, template_employee_count):
    rebuild_two_col_employee_sheet(wb["3.每月重點"], employees)
    rebuild_two_col_employee_sheet(wb["4.Speakers"], employees)
    rebuild_employee_sheet(wb["12.個人新制獎金"], employees, start_row=2, template_employee_count=template_employee_count)
    rebuild_employee_sheet(wb["13.個人週主機"], employees, start_row=3, template_employee_count=template_employee_count)
    rebuild_employee_sheet(wb["14.個人月主機"], employees, start_row=3, template_employee_count=template_employee_count)
    rebuild_employee_sheet(wb["15.個人月3PP"], employees, start_row=2, template_employee_count=template_employee_count)


def cell_has_sales_number(value):
    return isinstance(value, (int, float)) and abs(value) > 0.000001


def row_has_report_numbers(ws, row):
    for col in range(2, ws.max_column + 1):
        if cell_has_sales_number(ws.cell(row=row, column=col).value):
            return True
    return False


def employee_has_report_numbers(wb, employee_index):
    checks = [
        ("12.個人新制獎金", 2),
        ("13.個人週主機", 3),
        ("14.個人月主機", 3),
        ("15.個人月3PP", 2),
    ]
    for sheet_name, start_row in checks:
        if row_has_report_numbers(wb[sheet_name], start_row + employee_index):
            return True
    return False


def filter_employees_by_report_numbers(wb, employees):
    return [
        employee
        for index, employee in enumerate(employees)
        if employee_has_report_numbers(wb, index)
    ]


def finalize_known_formulas(wb):
    ws = wb["12.個人新制獎金"]
    for row in range(2, ws.max_row + 1):
        b = ws.cell(row=row, column=2).value or 0
        c = ws.cell(row=row, column=3).value or 0
        e = ws.cell(row=row, column=5).value or 0
        h = ws.cell(row=row, column=8).value or 0
        i = ws.cell(row=row, column=9).value or 0
        ws.cell(row=row, column=6).value = engine.safe_rate(e, e + b) if (e + b) else None
        ws.cell(row=row, column=7).value = engine.safe_rate(c, b) if b else None
        ws.cell(row=row, column=10).value = round(e / 2 / 1.05, 6) if e else None
        ws.cell(row=row, column=11).value = (h or 0) + (i or 0) + (ws.cell(row=row, column=10).value or 0)


# ─── 第 12 頁 B/C/D/H/I 直接取 ERP BI 原始值 ──────────────────────────────
# 來源：EPB「已儲存 BI 查詢」(BIQUERY)。改用 ERP 報表原公式直接打底層 view，
# 取代引擎以 poslinev_bi 明細近似重算（2026-06 與 Sam 逐欄核對「完全正確」）。
#   B 總業績      ← S_週報_員工個人總業績      (SHOPPOSB / POSLINEV_BI)
#   C 3PP金額     ← S_週報_員工個人3PP金額     (SHOPPOSB / POSLINEV_BI)
#   D 原廠總業績  ← S_週報_員工個人原廠總業績  (SHOPPOSB / POSLINEV_BI)
#   H Apple毛利   ← 13-門市獎金Apple毛利額未稅-員工 (BISHOP / BIPOS_VIEW)
#   I 3PP毛利     ← 14-門市獎金3PP毛利額未稅-員工  (BISHOP / BIPOS_VIEW)
# B/C/D = SUM(LINE_TOTAL_NET + LINE_TAX)（含稅）；H/I = 收入÷1.05 − 成本（未稅）。
# 期間用第 12 頁原本的本月區間 mo_start~mo_end。E 欄(SA Care)與 F/G/J/K 公式不動。

# D 原廠總業績排除碼
_BI_D_STK_EXCL = ("'99200168','99500006','99900946','99900947','99900948','99900949',"
                  "'99900950','99901684','99901685','99902607','99902608','99902609','99902610'")
# 報表13 Apple 毛利排除碼
_BI_H_STK_EXCL = ("'99903303','99903302','07307154','07309136','07309137','07310037','07310042',"
                  "'07310053','07310093','07311242','88600895','88601027','90501795','90501799',"
                  "'99200168','99500006','99900946','99900947','99900948','99900949','99900950',"
                  "'99901684','99901685','99902607','99902608','99902609','99902610','99903343','99903339'")
# 報表14 3PP 毛利排除碼
_BI_I_STK_EXCL = ("'99903303','99903302','99200168','99500006','99900946','99900947','99900948',"
                  "'99900949','99900950','99901684','99901685','99902607','99902608','99902609',"
                  "'99902610','99903343','99903339'")

# 日報 BI「02-日報 Apple 毛利額 含稅」「03-日報 3PP 毛利額 含稅」的排除碼（與報表 13/14 不同：無 99903302/99903303）
_BI_DAILY_APL_STK_EXCL = ("'07307154','07309136','07309137','07310037','07310042',"
                          "'07310053','07310093','07311242','88600895','88601027','90501795','90501799',"
                          "'99200168','99500006','99900946','99900947','99900948','99900949','99900950',"
                          "'99901684','99901685','99902607','99902608','99902609','99902610','99903343','99903339'")
_BI_DAILY_TPP_STK_EXCL = ("'99200168','99500006','99900946','99900947','99900948',"
                          "'99900949','99900950','99901684','99901685','99902607','99902608','99902609',"
                          "'99902610','99903343','99903339'")


def epb_store_gross_bi(shop_id, ranges):
    """第 6/16 頁門市毛利，重現 ERP BI「02-日報 Apple 毛利額 含稅」「03-日報 3PP 毛利額 含稅」（BIPOS_VIEW）。
    ranges：{label: (start, end)}，回傳 {label: {'apl_host_gross','apl_acc_gross','tpp_gross','acpp_gross','acpp_gross_wk'}}（int）。
    毛利 = round(sum(收入 qty*unit_price)) − round(sum(qty*unit_cost)*1.05)，含尾款、排除訂金/退訂(G/I/J/K)；
    日報把 ACPP(C3=3032) 算在 Apple 毛利內，新格式另列 → Apple 扣掉 3032、ACPP 單獨加總。
    公司週報（2026-12 版）把 Apple 毛利拆成主機（含 AirPods）與配件（C3=3002 扣 AirPods）。
    一次 SOAP：各區間用 case 條件式加總。"""
    shop = quote_sql(shop_id)
    items = list(ranges.items())
    common = """(cat6_id not in ('6888','6889') or cat6_id is null)
  and (cat1_id not in ('1002','1004','1008') or cat1_id is null)
  and (trans_type not in ('G','J') or trans_type is null)
  and brand_id not in ('297')
  and (class_id not in ('05') or class_id is null)"""
    apl = (f"(cat3_id not in ('3047','3003','3004','3018','3019','3006') or cat3_id is null)"
           f" and stk_id not in ({_BI_DAILY_APL_STK_EXCL})")
    airpods = ",".join(f"'{int(c)}'" for c in sorted(engine.C6_AIRPODS))
    # Apple 配件（不含 AirPods）；用 nvl 避免 cat3 為空時 not(...) 變 NULL 而漏掉主機毛利
    acc = f"(nvl(cat3_id, '-') = '3002' and nvl(cat6_id, '-') not in ({airpods}))"
    masks = {
        "apl_host_gross": f"{apl} and (cat3_id <> '3032' or cat3_id is null) and not ({acc})",
        "apl_acc_gross": f"{apl} and {acc}",
        "acpp_gross": f"{apl} and cat3_id = '3032'",
        "acpp_gross_wk": f"{apl} and cat3_id = '3032'",   # 週欄（上週/本週）用：公司週報成本不乘 1.05
        "tpp_gross": f"cat3_id in ('3003','3004','3018','3019','3006') and stk_id not in ({_BI_DAILY_TPP_STK_EXCL})",
    }

    def in_range(s, e):
        return (f"doc_date >= to_date({quote_sql(s.isoformat())}, 'yyyy-mm-dd')"
                f" and doc_date < to_date({quote_sql((e + timedelta(days=1)).isoformat())}, 'yyyy-mm-dd')")

    # ACPP 在 ERP 的 unit_cost 全是 0（會讓毛利＝整筆營收），改用 std_unit_cost（同 BI「S_週報-6 AC+ 毛利額」）
    cost_col = {"acpp_gross": "std_unit_cost", "acpp_gross_wk": "std_unit_cost"}
    cost_mult = {"acpp_gross_wk": ""}

    cols, keys = [], []
    for i, (label, (s, e)) in enumerate(items):
        for key, mask in masks.items():
            cond = f"{in_range(s, e)} and {mask}"
            cost = cost_col.get(key, "unit_cost")
            mult = cost_mult.get(key, "*1.05")
            cols.append(f"round(sum(case when {cond} then "
                        f"decode(trans_type,'G',0,'I',0,'J',0,'K',0, qty*unit_price) else 0 end), 0)"
                        f" - round(sum(case when {cond} then "
                        f"decode(trans_type,'G',0,'I',0,'J',0,'K',0, qty*{cost}) else 0 end){mult}, 0) as g{len(cols)}")
            keys.append((label, key))
    where_dates = " or ".join(f"({in_range(s, e)})" for _, (s, e) in items)
    sql = f"""
select {", ".join(cols)}
from bipos_view
where org_id = {quote_sql(ORG_ID)} and loc_id = {shop}
  and ({where_dates})
  and {common}
"""
    headers, rows = run_remote(sql, timeout=180)
    row = (rows[0] if rows else []) + [""] * len(keys)
    result = {label: {} for label, _ in items}
    for (label, key), val in zip(keys, row):
        result[label][key] = int(round(number(val)))
    return result


def epb_sheet8_bi(shop_id, start, end):
    """回傳 {emp_code: {'b','c','d','h','i'}}，值為 ERP BI 原始輸出（int）。
    兩次 SOAP 來回：B/C/D 打 POSLINEV_BI、H/I 打 BIPOS_VIEW。"""
    d_lo = quote_sql(start.isoformat())
    d_hi = quote_sql((end + timedelta(days=1)).isoformat())
    shop = quote_sql(shop_id)
    result = {}

    def _put(code, key, val):
        if not code:
            return
        try:
            num = int(round(float(val)))
        except (TypeError, ValueError):
            return
        result.setdefault(str(code).strip(), {})[key] = num

    # ── B/C/D：SHOPPOSB BI（POSLINEV_BI，含稅 = line_total_net + line_tax）──
    sql_bcd = f"""
select emp_id1,
  round(sum(line_total_net + line_tax), 0) as b,
  round(sum(case when cat3_id = '3003' then line_total_net + line_tax else 0 end), 0) as c,
  round(sum(case when (cat6_id not in ('6888','6889') or cat6_id is null)
                  and (cat1_id not in ('1002','1004','1008') or cat1_id is null)
                  and stk_id not in ({_BI_D_STK_EXCL})
                  and (trans_type not in ('G','J') or trans_type is null)
                  and brand_id not in ('297')
                  and (vip_id not in ('05') or vip_id is null)
                  and (cat3_id not in ('3047','3003','3004','3018','3019','3012') or cat3_id is null)
             then line_total_net + line_tax else 0 end), 0) as d
from poslinev_bi
where org_id = {quote_sql(ORG_ID)} and shop_id = {shop}
  and doc_date >= to_date({d_lo}, 'yyyy-mm-dd') and doc_date < to_date({d_hi}, 'yyyy-mm-dd')
group by emp_id1
"""
    headers, rows = run_remote(sql_bcd, timeout=120)
    for row in rows:
        row = (row + [""] * 4)[:4]
        _put(row[0], "b", row[1]); _put(row[0], "c", row[2]); _put(row[0], "d", row[3])

    # ── H/I：BISHOP 報表 13/14（BIPOS_VIEW，未稅毛利 = 收入÷1.05 − 成本）──
    # 共同排除條件放 WHERE；Apple/3PP 差異（cat3 條件 + stk 排除碼）放 case mask。
    common = f"""(cat6_id not in ('6888','6889') or cat6_id is null)
  and (cat1_id not in ('1002','1004','1008') or cat1_id is null)
  and (trans_type not in ('G','J') or trans_type is null)
  and brand_id not in ('297')
  and (class_id not in ('05') or class_id is null)"""
    h_mask = (f"(cat3_id not in ('3047','3003','3004','3018','3019','3012','3006') or cat3_id is null)"
              f" and stk_id not in ({_BI_H_STK_EXCL})")
    i_mask = f"cat3_id in ('3003','3004','3018','3019','3012','3006') and stk_id not in ({_BI_I_STK_EXCL})"
    # decode(trans_type,'G','I','J','K' -> 0, 否則金額)：含尾款 H、排除訂金/退訂/I/K
    def gross(mask, unit_cost="unit_cost"):
        rev = (f"round(sum(case when {mask} then "
               f"decode(trans_type,'G',0,'I',0,'J',0,'K',0, qty*unit_price)/1.05 else 0 end), 0)")
        cost = (f"round(sum(case when {mask} then "
                f"decode(trans_type,'G',0,'I',0,'J',0,'K',0, qty*{unit_cost}) else 0 end), 0)")
        return f"({rev} - {cost})"
    # ACPP(C3=3032) 在 ERP 的 unit_cost 全是 0，H 欄改用 std_unit_cost（同 BI「11-門市獎金ACPP 毛利額 未稅 -員工」）
    h_cost = "(case when cat3_id = '3032' then std_unit_cost else unit_cost end)"
    sql_hi = f"""
select emp_id, {gross(h_mask, h_cost)} as h, {gross(i_mask)} as i
from bipos_view
where org_id = {quote_sql(ORG_ID)} and loc_id = {shop}
  and doc_date >= to_date({d_lo}, 'yyyy-mm-dd') and doc_date < to_date({d_hi}, 'yyyy-mm-dd')
  and {common}
group by emp_id
"""
    headers, rows = run_remote(sql_hi, timeout=120)
    for row in rows:
        row = (row + [""] * 3)[:3]
        _put(row[0], "h", row[1]); _put(row[0], "i", row[2])

    return result


def override_sheet8_with_bi(ws, bi):
    """用 ERP BI 原始值覆寫第 12 頁 B/C/D/H/I 欄與「加總」列。
    員工列順序、加總列掃描方式與 engine.fill_sheet6 一致。"""
    col_map = {"b": 2, "c": 3, "d": 4, "h": 8, "i": 9}
    employees = engine.EMPLOYEES
    for i, (code, _) in enumerate(employees):
        row = i + 2
        vals = bi.get(str(code).strip(), {})
        for key, col in col_map.items():
            ws.cell(row=row, column=col).value = vals.get(key) or None  # 0 → 空白

    emp_end = 1 + len(employees)
    total_row = None
    for r in range(emp_end + 1, emp_end + 10):
        cell_val = ws.cell(row=r, column=1).value
        if cell_val is not None and "加總" in str(cell_val):
            total_row = r
            break
    if total_row is None:
        total_row = emp_end + 1
    for col in [2, 3, 4, 5, 8, 9]:  # 含 E(5)：E 仍由引擎填，加總需含它
        total = sum(ws.cell(row=r, column=col).value or 0 for r in range(2, emp_end + 1))
        ws.cell(row=total_row, column=col).value = total or None


def fill_employee_report_sheets(wb, df_cur, sacare_prices, dates, sheet8_bi=None):
    engine.fill_sheet_focus(wb["3.每月重點"], df_cur, dates)
    engine.fill_sheet_speakers(wb["4.Speakers"], df_cur, dates)
    engine.fill_sheet6(wb["12.個人新制獎金"], df_cur, sacare_prices, dates)
    if sheet8_bi is not None:
        override_sheet8_with_bi(wb["12.個人新制獎金"], sheet8_bi)
    engine.fill_sheet78(wb["13.個人週主機"], wb["14.個人月主機"], df_cur, sacare_prices, dates)
    engine.fill_sheet9(wb["15.個人月3PP"], df_cur, sacare_prices, dates)
    finalize_known_formulas(wb)


def serialize_periods(dates, quarter_start, fiscal_start, q_num, w_num):
    payload = {key: value.isoformat() for key, value in dates.items()}
    payload["quarterStart"] = quarter_start.isoformat()
    payload["fiscalYearStart"] = fiscal_start.isoformat() if fiscal_start else ""
    payload["fiscalQuarter"] = q_num
    payload["fiscalWeek"] = w_num
    return payload


# ─── 報表組裝（移植自 live-report-app，加入 log 進度回呼）────────────────
def build_report_workbook(payload, log=lambda m: None):
    shop_id = safe_shop_id(payload.get("shopId"))
    overrides = payload.get("periods") or {}
    default_end = last_saturday()
    default_start = default_end - timedelta(days=6)
    # 本週基準：進階面板的 wkStart/wkEnd 優先，否則沿用主欄位
    wk_start = parse_date(overrides.get("wkStart") or payload.get("weekStart"), default_start)
    wk_end = parse_date(overrides.get("wkEnd") or payload.get("weekEnd"), default_end)
    if wk_end < wk_start:
        raise ValueError("本週結束日不可早於起始日")
    log(f"門市 {shop_id}　本週 {wk_start} ~ {wk_end}")
    if not is_full_week(wk_start, wk_end):
        log(f"提前版／自訂區間：本週資料到 {wk_end:%m/%d}"
            + ("（含今天，今天還在營業，數字會再變）" if wk_end >= date.today() else "")
            + "；上週、本月等比較區間照正式週報推算")
    dates = compute_periods(wk_start, wk_end)
    apply_period_overrides(dates, overrides, log=log)
    # 年對年截止日（Sheet 16/17）：前端可自訂，留空則沿用本週結束日
    yoy_end = parse_date(payload.get("yoyEnd"), wk_end)
    dates["yoy_end"] = yoy_end
    # 第 4 頁 Speakers 年累積截止日：年對年截止日有填就跟著它，留空則用本月結束日。
    # （yoy_end 本身留空時會預設成週結束日，所以要看 payload 有沒有真的填。）
    dates["ytd_end"] = yoy_end if payload.get("yoyEnd") else dates["mo_end"]
    if yoy_end != wk_end:
        log(f"年對年截止日（自訂）：{yoy_end}（對比 {yoy_end.year-1} 年同期）")
    mysetup_records = None
    if payload.get("mysetupFile"):
        try:
            raw = str(payload["mysetupFile"])
            mysetup_records = mysetup.parse_personal_setup(base64.b64decode(raw.split("base64,", 1)[-1]))
            log(f"讀取 Personal Setup Excel：{len(mysetup_records)} 筆")
        except Exception as exc:  # 檔案有問題不擋產報，MySetup 欄留空
            log(f"  ⚠ Personal Setup Excel 無法讀取，MySetup 欄留空：{exc}")
    # 每日信件存檔（MBP-Hub 匯入的全公司 Personal Setup）：與上傳檔以 Unique ID 合併去重
    ms_missing = []
    try:
        ms_start = min(dates["wk_start"], dates["mo_start"])
        ms_end = max(dates["wk_end"], dates["mo_end"])
        archived = mysetup_mail.records_for(shop_id, ms_start, ms_end)
        uploaded_range = mysetup_mail.file_range(payload.get("mysetupFileName"), mysetup_records or ())
        missing = mysetup_mail.missing_days(ms_start, ms_end, also_covered=uploaded_range, shop_id=shop_id)
        if mysetup_mail.apple_ids_of(shop_id) and (archived or missing is not None):
            mysetup_records = mysetup_mail.merge_records(mysetup_records, archived, shop_id)
            log(f"MySetup 每日存檔：{len(archived)} 筆，合併後共 {len(mysetup_records)} 筆")
            if missing:
                ms_missing = [d.isoformat() for d in missing]
                log("  ⚠ MySetup 每日存檔缺這幾天的信：" + "、".join(f"{d:%m/%d}" for d in missing))
    except Exception as exc:  # 存檔有問題不擋產報，照舊只用上傳檔
        log(f"  ⚠ MySetup 每日存檔讀取失敗，只用上傳檔：{exc}")
    wb = openpyxl.load_workbook(TEMPLATE_PATH)
    validate_template_sheet_order(wb)
    template_employees = engine.load_employees(wb) or engine.EMPLOYEES
    template_employee_count = len(template_employees)
    fiscal_start = engine.resolve_fiscal_year_start(wk_start, engine.load_fiscal_year_start(wb))
    quarter_start = engine.compute_quarter_start(wk_start, fiscal_start)

    log("查詢 EPB 銷售資料…")
    df_cur, df_prev, sacare_prices, source_meta = load_epb_data(shop_id, dates, quarter_start)
    log(f"  取得 本期 {source_meta['currentRows']:,} 筆 / 去年 {source_meta['previousRows']:,} 筆")

    emp_count = _emp_count(payload)
    if emp_count:
        log(f"編制人數：{emp_count} 人（人均產值 = 營業額 / 編制人數）")
    traffic2, traffic10 = load_traffic(shop_id, dates, log=log)
    traffic_daily = load_traffic_daily(shop_id, dates, log=log)
    # 有設帳密、有 siteId 卻沒拿到 → 查詢失敗（多半是 ShopperTrak 太慢），寄信時提醒重產
    if (traffic_mod is not None and traffic_mod.has_credentials() and traffic_mod.site_id_for_shop(shop_id)
            and not (traffic2 and traffic_daily)):
        source_meta["trafficFailed"] = True

    log("解析員工清單、重建個人 sheet…")
    employees = resolve_report_employees(df_cur, dates, template_employees)
    engine.EMPLOYEES = employees
    engine.EMP_CODES = [code for code, _ in employees]
    rebuild_employee_report_sheets(wb, employees, template_employee_count)
    log(f"  本月有交易員工 {len(employees)} 人")

    log("查詢第 6/16 頁門市毛利 ERP BI（02/03-日報 毛利額 含稅）…")
    yoy_cur_s, yoy_cur_e, yoy_prv_s, yoy_prv_e = engine._yoy_periods(dates)
    try:
        store_gross = epb_store_gross_bi(shop_id, {
            "上週": (dates["prev_wk_start"], dates["prev_wk_end"]),
            "本週": (dates["wk_start"], dates["wk_end"]),
            "本月": (dates["mo_start"], dates["mo_end"]),
            "上月": (dates["lm_start"], dates["lm_end"]),
            "去年": (dates["ly_start"], dates["ly_end"]),
            "cur": (yoy_cur_s, yoy_cur_e),
            "prv": (yoy_prv_s, yoy_prv_e),
        })
    except Exception as exc:  # BI 查詢失敗時退回引擎計算值，報表照常產生
        store_gross = None
        log(f"  ⚠ 門市毛利 BI 查詢失敗，第 6/16 頁毛利暫用引擎計算值：{exc}")

    log("填入 1-2、5-9 報表…")
    engine.fill_sheet1(wb["1.主機銷售台數"], df_cur, quarter_start, wk_end)
    engine.fill_sheet_edu(wb["2.教育價"], df_cur, quarter_start, wk_end)
    engine.fill_sheet_traffic(wb["5.門市人流"], traffic_daily, dates)
    engine.fill_sheet2(wb["6.門市週報"], df_cur, df_prev, sacare_prices, dates,
                       traffic=traffic2, emp_count=emp_count,
                       gross_bi={k: store_gross.get(k) for k in ("上週", "本週", "本月", "上月", "去年")} if store_gross else None)
    engine.fill_sheet3(wb["7.3PP配件比較"], df_cur, df_prev, sacare_prices, dates)
    engine.fill_sheet45(wb["8.3PP 銷售排名"], wb["9.VAP銷售排名"], df_cur, sacare_prices, dates)

    log("填入 16-17 年對年報表…")
    engine.fill_sheet10(wb["16.月報YOY"], df_cur, df_prev, sacare_prices, dates,
                        traffic=traffic10, emp_count=emp_count,
                        gross_bi={"cur": store_gross.get("cur"), "prv": store_gross.get("prv")} if store_gross else None)
    engine.fill_sheet11(wb["17.3PP YOY"], df_cur, df_prev, sacare_prices, dates)

    log("填入分析頁：商品明細比較／3PP 類別細分／經營結構比較／3PP 熱門商品…")
    try:
        engine.C6_NAMES = load_c6_names()
    except Exception as exc:  # 名稱查不到不影響數字，列名改顯示代碼
        log(f"  ⚠ 類別 6 名稱查詢失敗，3PP 類別細分頁列名改顯示代碼：{exc}")
    engine.fill_sheet_detail_products(wb, df_cur, df_prev, sacare_prices, dates)
    engine.fill_sheet_tpp_detail(wb, df_cur, df_prev, sacare_prices, dates)
    engine.fill_sheet_detail_ops(wb, df_cur, df_prev, sacare_prices, dates)
    engine.fill_sheet_hot_series(wb, df_cur, sacare_prices, dates)

    log("填入分析頁：主機活動／新機上市追蹤…")
    engine.fill_sheet_promo(wb, df_cur, sacare_prices, dates)
    try:
        df_launch = load_launch_df(shop_id, wk_end)
    except Exception as exc:  # 查不到就留空，報表照常
        df_launch = None
        log(f"  ⚠ 新機上市追蹤資料查詢失敗，新機上市追蹤頁留空：{exc}")
    engine.fill_sheet_launch(wb, df_launch, dates, fiscal_start=fiscal_start)

    log("查詢第 12 頁 ERP BI（總業績/3PP/原廠/Apple毛利/3PP毛利）…")
    try:
        sheet8_bi = epb_sheet8_bi(shop_id, dates["mo_start"], dates["mo_end"])
        log(f"  取得 {len(sheet8_bi)} 位員工 BI 數據（本月 {dates['mo_start']}~{dates['mo_end']}）")
    except Exception as exc:  # BI 查詢失敗時退回引擎計算值，報表照常產生
        sheet8_bi = None
        log(f"  ⚠ ERP BI 查詢失敗，第 12 頁 B/C/D/H/I 暫用引擎計算值：{exc}")

    log("填入 3-4、12-15 個人報表…")
    fill_employee_report_sheets(wb, df_cur, sacare_prices, dates, sheet8_bi=sheet8_bi)

    active_employees = filter_employees_by_report_numbers(wb, employees)
    if active_employees != employees:
        log(f"  過濾無資料員工 → 保留 {len(active_employees)} 人，重算個人 sheet")
        engine.EMPLOYEES = active_employees
        engine.EMP_CODES = [code for code, _ in active_employees]
        rebuild_employee_report_sheets(wb, active_employees, len(employees))
        fill_employee_report_sheets(wb, df_cur, sacare_prices, dates, sheet8_bi=sheet8_bi)
        employees = active_employees
    # 週報小幫手「員工姓名顯示」設定卡的員工清單（中文名、英文名照 ERP）
    names = df_cur.drop_duplicates("員工代碼").set_index("員工代碼") if not df_cur.empty else None
    source_meta["employeeNames"] = [
        {"code": code,
         "name": "" if names is None or code not in names.index or text(names.at[code, "員工名稱"]) == code
         else text(names.at[code, "員工名稱"]),
         "nameLang": "" if names is None or code not in names.index else text(names.at[code, "員工英文名"])}
        for code, _ in employees]

    bundle = load_bundle_stats(shop_id, wk_start, wk_end, dates["mo_start"], dates["mo_end"], fiscal_start, log=log)
    if bundle:
        log("填入 10-11 搭售統計…")
        fill_bundle_sheets(wb, bundle, employees, log=log)
    else:
        log("未填入搭售統計，清空 10-11 模板預設值…")
        clear_bundle_sheets(wb)

    log("填入分析頁：員工分析…")
    try:
        engine.C4_NAMES = load_c4_names()
    except Exception as exc:  # 名稱查不到不影響數字
        log(f"  ⚠ 類別 4 名稱查詢失敗，個人客單價頁欄名改顯示代碼：{exc}")
    engine.fill_sheet_emp_aov(wb, df_cur, sacare_prices, dates)
    engine.fill_sheet_emp_warranty(wb, df_cur, sacare_prices, dates)
    engine.fill_sheet_emp_mix(wb, df_cur, sacare_prices, dates)
    engine.fill_sheet_emp_trend(wb, df_cur, sacare_prices, dates,
                                bundle_weeks=bundle["weeks8"] if bundle else None, fiscal_start=fiscal_start)

    if mysetup_records is None:
        engine.fill_sheet_mysetup_detail(wb, None)   # 分析頁固定存在，沒有匯出檔時寫「無資料」
    else:
        log("填入 13-14 MySetup 提交數量…")
        unmatched, ms_employees, ms_week = fill_mysetup_sheets(wb, shop_id, mysetup_records, employees, dates, log=log)
        source_meta["mysetupUnmatched"] = len(unmatched)
        source_meta["mysetup"] = {
            "unmatched": [{"name": n, "count": c} for n, c in sorted(unmatched.items(), key=lambda x: -x[1])],
            "employees": ms_employees,   # 週報小幫手設定對照時的下拉選項
            "week": ms_week,             # 本週每人 MySetup 數 {week_start, counts, unmatched}
            "missing": ms_missing,       # 每日存檔缺信的日子（產報期間內），信裡提醒店長
        }

    mc_session = mycoach_client.current_session()
    if mc_session is None:
        log("MyCoach 未登入，第 13/14 頁充值數留空")
    else:
        log("查詢 MyCoach 充值紀錄…")
        try:
            mc_rows = mycoach_client.fetch_recharge(mc_session, min(dates["wk_start"], dates["mo_start"]),
                                                    max(dates["wk_end"], dates["mo_end"]))
            fill_mycoach_sheets(wb, mc_rows, employees, dates, log=log)
            source_meta["mycoach"] = True
        except Exception as exc:  # 登入過期等：充值數留空，報表照常
            log(f"  ⚠ MyCoach 充值紀錄查詢失敗，充值數留空：{exc}")

    source_meta["employeeCount"] = len(employees)
    source_meta["employees"] = [{"code": code, "name": name} for code, name in employees]

    # 本 app 輸出不含「設定」工作表（設定僅為共用模板的設定來源，仍保留在模板供讀取）
    if "設定" in wb.sheetnames:
        del wb["設定"]

    # 修正 13/14 頁：引擎 fill_sheet78 從第 3 列起寫資料，第 2 列恆為空白 → 移除該空列
    for sheet_name in ("13.個人週主機", "14.個人月主機"):
        ws_fix = wb[sheet_name]
        if all(ws_fix.cell(row=2, column=c).value in (None, "") for c in range(1, ws_fix.max_column + 1)):
            ws_fix.delete_rows(2, 1)

    q_num, w_num = engine.compute_fiscal_week_number(wk_start, fiscal_start) if fiscal_start else ("", "")
    return wb, {
        "ok": True,
        "source": "epb",
        "sourceMeta": source_meta,
        "generatedAt": datetime.now().isoformat(timespec="seconds"),
        "periods": serialize_periods(dates, quarter_start, fiscal_start, q_num, w_num),
    }


def _xlsx_bytes(wb):
    stream = BytesIO()
    wb.save(stream)
    return stream.getvalue()


def build_report_excel(payload, log=lambda m: None):
    """回傳 ([(檔名, bytes), ...], meta)：週報（1–17 頁）與分析（engine.ANALYSIS_SHEETS）各一個檔案。"""
    wb, meta = build_report_workbook(payload, log=log)
    log("儲存 Excel…")
    analysis = [n for n in engine.ANALYSIS_SHEETS if n in wb.sheetnames]
    wb_a = openpyxl.load_workbook(BytesIO(_xlsx_bytes(wb)))   # 整本複製一份，分析檔只留分析頁
    for name in wb_a.sheetnames:
        if name not in analysis:
            del wb_a[name]
    for name in analysis:
        del wb[name]
    for book in (wb, wb_a):
        book.active = 0
        for ws in book.worksheets:
            ws.sheet_view.tabSelected = ws is book.worksheets[0]
    periods = meta["periods"]
    shop_id = meta["sourceMeta"].get("shopId", safe_shop_id(payload.get("shopId")))
    span = f"{shop_id}_{periods['wk_start']}~{periods['wk_end']}"
    files = [(f"門市報表_{span}.xlsx", _xlsx_bytes(wb))]
    if analysis:
        files.append((f"門市分析_{span}.xlsx", _xlsx_bytes(wb_a)))
    return files, meta


# ─── Job 管理（仿北一區週報-app）───────────────────────────────────────
def _run_job(job_id, payload):
    def log(msg):
        ts = time.strftime("%H:%M:%S")
        with _LOCK:
            JOBS[job_id]["messages"].append(f"[{ts}] {msg}")

    with _LOCK:
        JOBS[job_id]["status"] = "running"

    try:
        wk_end = date.fromisoformat(payload["weekEnd"])
        payload.setdefault("weekStart", (wk_end - timedelta(days=6)).isoformat())
        # 記住本店編制人數，下次預設帶入
        if traffic_mod is not None and payload.get("employeeCount") not in (None, ""):
            try:
                traffic_mod.set_employee_count(payload["shopId"], payload["employeeCount"])
            except Exception:
                pass
        files, meta = build_report_excel(payload, log=log)
        with _LOCK:
            JOBS[job_id]["status"] = "done"
            JOBS[job_id]["files"] = files
            JOBS[job_id]["meta"] = meta
        log("✓ 完成！" + "、".join(f"{name}（{len(body):,} bytes）" for name, body in files))
    except Exception:
        tb = traceback.format_exc()
        with _LOCK:
            JOBS[job_id]["status"] = "error"
            JOBS[job_id]["error"] = tb
        log(f"✗ 錯誤:\n{tb}")


# ─── HTTP Handler ─────────────────────────────────────────────────────
class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(STATIC_ROOT), **kwargs)

    def log_message(self, fmt, *args):
        pass

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def send_json(self, status, payload):
        body = json.dumps(payload, ensure_ascii=False, default=json_default).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_xlsx(self, filename, body):
        quoted = urllib.parse.quote(filename)
        self.send_response(200)
        self.send_header(
            "Content-Type",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quoted}")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_png(self, body, content_type="image/png"):
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_body(self):
        n = int(self.headers.get("Content-Length", 0))
        return json.loads(self.rfile.read(n).decode("utf-8") if n else "{}")

    def do_GET(self):
        p = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(p.query)
        try:
            if p.path == "/api/version":
                self.send_json(200, {"version": APP_VERSION})
                return
            if p.path == "/api/default-date":
                today = date.today()
                self.send_json(200, {"date": last_saturday().isoformat(),
                                     "thisWeekStart": this_week_start(today).isoformat(),
                                     "today": today.isoformat(),
                                     "yesterday": (today - timedelta(days=1)).isoformat()})
                return
            if p.path == "/api/stores":
                self.send_json(200, list_stores())
                return
            if p.path == "/api/periods":
                wk_end_s = qs.get("weekEnd", [""])[0]
                if not wk_end_s:
                    self.send_json(400, {"error": "缺少 weekEnd"})
                    return
                wk_end = parse_date(wk_end_s)
                wk_start = parse_date(qs.get("wkStart", [""])[0], wk_end - timedelta(days=6))
                if qs.get("wkEnd", [""])[0]:
                    wk_end = parse_date(qs.get("wkEnd", [""])[0])
                d = compute_periods(wk_start, wk_end)
                self.send_json(200, {
                    "prevWkStart": d["prev_wk_start"].isoformat(),
                    "prevWkEnd": d["prev_wk_end"].isoformat(),
                    "wkStart": d["wk_start"].isoformat(),
                    "wkEnd": d["wk_end"].isoformat(),
                    "moStart": d["mo_start"].isoformat(),
                    "moEnd": d["mo_end"].isoformat(),
                    "lmStart": d["lm_start"].isoformat(),
                    "lmEnd": d["lm_end"].isoformat(),
                    "lyStart": d["ly_start"].isoformat(),
                    "lyEnd": d["ly_end"].isoformat(),
                })
                return
            if p.path == "/api/shoppertrak/status":
                if traffic_mod is None:
                    self.send_json(200, {"available": False, "hasCredentials": False,
                                         "username": ""})
                    return
                u, _ = traffic_mod.get_credentials()
                self.send_json(200, {
                    "available": True,
                    "hasCredentials": traffic_mod.has_credentials(),
                    "username": u or "",
                })
                return
            if p.path == "/api/bundle/preview":
                # 搭售統計兩源比對：?shopId=004&start=YYYY-MM-DD&end=YYYY-MM-DD&source=epb|dss|both
                shop_id = safe_shop_id(qs.get("shopId", [""])[0] or DEFAULT_SHOP_ID)
                start_s, end_s = qs.get("start", [""])[0], qs.get("end", [""])[0]
                if not (start_s and end_s):
                    self.send_json(400, {"error": "缺少 start / end（YYYY-MM-DD）"})
                    return
                start_d, end_d = parse_date(start_s), parse_date(end_s)
                source = (qs.get("source", ["both"])[0] or "both").lower()
                resp = {"shopId": shop_id, "start": start_d.isoformat(), "end": end_d.isoformat()}
                if source in ("epb", "both"):
                    resp["epb"] = epb_bundle_stats(shop_id, start_d, end_d)
                if source in ("dss", "both"):
                    try:
                        resp["dss"] = dss_mod.fetch_bundle_stats(shop_id, start_d, end_d) if dss_mod else None
                    except Exception as exc:
                        resp["dssError"] = str(exc)
                self.send_json(200, resp)
                return
            if p.path == "/api/dss/status":
                force = bool(traffic_mod and traffic_mod.load_config().get("bundleSource") == "dss")
                if dss_mod is None:
                    self.send_json(200, {"available": False, "hasCredentials": False,
                                         "username": "", "state": "idle", "error": "",
                                         "force": force})
                    return
                payload = dss_mod.status()
                payload["force"] = force
                self.send_json(200, payload)
                return
            if p.path == "/api/dss/captcha":
                png = dss_mod.get_captcha_png() if dss_mod else None
                if not png:
                    self.send_json(404, {"error": "目前沒有驗證碼，請先按「登入 DSS」"})
                    return
                self.send_png(png)
                return
            if p.path == "/api/config":
                shop_id = safe_shop_id(qs.get("shopId", [""])[0] or DEFAULT_SHOP_ID)
                emp = traffic_mod.get_employee_count(shop_id) if traffic_mod else None
                has_site = bool(traffic_mod and traffic_mod.site_id_for_shop(shop_id))
                self.send_json(200, {"employeeCount": emp, "hasSiteId": has_site})
                return
            if p.path == "/api/mycoach/status":
                self.send_json(200, mycoach_client.status(probe=qs.get("probe", ["0"])[0] == "1"))
                return
            if p.path == "/api/mycoach/captcha":
                img, ctype = mycoach_client.get_captcha()
                if not img:
                    self.send_json(404, {"error": "目前沒有驗證碼，請先按「取得驗證碼」"})
                    return
                self.send_png(img, ctype)
                return
            if p.path == "/api/mysetup/aliases":
                shop_id = safe_shop_id(qs.get("shopId", [""])[0] or DEFAULT_SHOP_ID)
                resp = {
                    "rules": list(mysetup.get_aliases(shop_id).values()),
                    "unmatched": mysetup.get_unmatched(shop_id),
                    "skip": mysetup.SKIP,
                }
                # ?employees=0 只回規則與未對上清單（徽章用，不連 EPB）
                if qs.get("employees", ["1"])[0] != "0":
                    try:
                        resp["employees"] = store_employee_options(shop_id)
                    except Exception as exc:  # 連不到 EPB 時仍可看／刪規則，下拉改用規則裡已有的代碼
                        resp["employees"] = []
                        resp["employeesError"] = str(exc)
                self.send_json(200, resp)
                return
            if p.path == "/api/status":
                job_id = qs.get("jobId", [""])[0]
                with _LOCK:
                    job = JOBS.get(job_id)
                if not job:
                    self.send_json(404, {"error": "找不到工作"})
                    return
                resp = {
                    "status": job["status"],
                    "messages": list(job["messages"]),
                    "files": [name for name, _ in job.get("files", [])],
                }
                if job["status"] == "error":
                    resp["error"] = job.get("error", "未知錯誤")
                if job["status"] == "done":
                    resp["mysetupUnmatched"] = (job.get("meta") or {}).get("sourceMeta", {}).get("mysetupUnmatched")
                self.send_json(200, resp)
                return
            if p.path == "/api/analysis/list":
                # 網頁版分析：本次執行期間產過的報表（最新在前），供分析頁切換週期
                with _LOCK:
                    done = [(k, v) for k, v in JOBS.items() if v["status"] == "done" and len(v.get("files", [])) > 1]
                items = []
                for k, v in sorted(done, key=lambda kv: -kv[1].get("created", 0)):
                    meta = v.get("meta") or {}
                    per, src = meta.get("periods") or {}, meta.get("sourceMeta") or {}
                    items.append({"jobId": k, "shopId": src.get("shopId", ""), "wkStart": str(per.get("wk_start", "")),
                                  "wkEnd": str(per.get("wk_end", "")), "created": v.get("created")})
                self.send_json(200, {"items": items})
                return
            if p.path == "/api/analysis":
                job_id = qs.get("jobId", [""])[0]
                with _LOCK:
                    job = JOBS.get(job_id)
                if not job or job["status"] != "done" or len(job.get("files", [])) < 2:
                    self.send_json(404, {"error": "找不到這份分析，請重新產生報表"})
                    return
                if "snapshot" not in job:   # 第一次看時才把分析 Excel 轉成網頁資料，之後沿用
                    import analysis_snapshot
                    job["snapshot"] = analysis_snapshot.snapshot(openpyxl.load_workbook(BytesIO(job["files"][1][1])))
                self.send_json(200, {"snapshot": job["snapshot"], "filename": job["files"][1][0]})
                return
            if p.path == "/api/download":
                job_id = qs.get("jobId", [""])[0]
                with _LOCK:
                    job = JOBS.get(job_id)
                if not job or job["status"] != "done":
                    self.send_json(400, {"error": "檔案尚未就緒"})
                    return
                files = job["files"]
                try:
                    idx = int(qs.get("part", ["0"])[0])
                except ValueError:
                    idx = 0
                if not 0 <= idx < len(files):
                    self.send_json(404, {"error": "找不到檔案"})
                    return
                self.send_xlsx(*files[idx])
                return
        except Exception as exc:
            self.send_json(500, {"error": str(exc)})
            return
        super().do_GET()

    def do_POST(self):
        p = urllib.parse.urlparse(self.path)
        if p.path == "/api/generate":
            try:
                payload = self.read_body()
                shop_id = safe_shop_id(payload.get("shopId"))
                wk_end_s = str(payload.get("weekEnd", payload.get("week_end", ""))).strip()
                date.fromisoformat(wk_end_s)
                payload["shopId"] = shop_id
                payload["weekEnd"] = wk_end_s
            except Exception as e:
                self.send_json(400, {"error": f"參數錯誤: {e}"})
                return
            job_id = str(uuid.uuid4())
            now = time.time()
            with _LOCK:
                # 順手清掉超過 24 小時的舊工作，避免長期運行記憶體無限增長
                for old_id in [k for k, v in JOBS.items() if now - v.get("created", now) > 86400]:
                    del JOBS[old_id]
                JOBS[job_id] = {"status": "pending", "messages": [], "result": None, "created": now}
            threading.Thread(
                target=_run_job, args=(job_id, payload), daemon=True
            ).start()
            self.send_json(200, {"jobId": job_id})
            return
        if p.path.startswith("/api/dss/"):
            if dss_mod is None:
                self.send_json(400, {"error": "DSS 模組未載入"})
                return
            try:
                body = self.read_body()
            except Exception as e:
                self.send_json(400, {"error": f"參數錯誤: {e}"})
                return
            if p.path == "/api/dss/credentials":
                if body.get("clear"):
                    dss_mod.clear_credentials()
                    self.send_json(200, {"ok": True, "hasCredentials": False})
                    return
                username = str(body.get("username", "")).strip()
                password = str(body.get("password", ""))
                if not username or not password:
                    self.send_json(400, {"error": "請輸入帳號與密碼"})
                    return
                dss_mod.set_credentials(username, password)
                self.send_json(200, {"ok": True, "hasCredentials": True, "username": username})
                return
            if p.path == "/api/dss/force":
                # 勾選「強制使用 DSS」：bundleSource=dss（不退回 EPB）；取消 → 預設 EPB 為主
                if traffic_mod is None:
                    self.send_json(400, {"error": "設定模組未載入"})
                    return
                cfg = traffic_mod.load_config()
                if body.get("force"):
                    cfg["bundleSource"] = "dss"
                else:
                    cfg.pop("bundleSource", None)
                traffic_mod.save_config(cfg)
                self.send_json(200, {"ok": True, "force": bool(body.get("force"))})
                return
            if p.path == "/api/dss/login/start":
                self.send_json(200, dss_mod.start_login())
                return
            if p.path == "/api/dss/login/refresh-captcha":
                self.send_json(200, dss_mod.refresh_captcha())
                return
            if p.path == "/api/dss/login/captcha":
                self.send_json(200, dss_mod.submit_captcha(str(body.get("code", ""))))
                return
            if p.path == "/api/dss/login/otp":
                self.send_json(200, dss_mod.submit_otp(str(body.get("code", ""))))
                return
            self.send_json(404, {"error": "Not found"})
            return
        if p.path.startswith("/api/mycoach/"):
            try:
                body = self.read_body()
            except Exception as e:
                self.send_json(400, {"error": f"參數錯誤: {e}"})
                return
            if p.path == "/api/mycoach/credentials":
                if body.get("clear"):
                    mycoach_client.clear_credentials()
                    self.send_json(200, mycoach_client.status())
                    return
                username, password = str(body.get("username", "")).strip(), str(body.get("password", ""))
                if not username or not password:
                    self.send_json(400, {"error": "請輸入帳號與密碼"})
                    return
                mycoach_client.set_credentials(username, password)
                self.send_json(200, mycoach_client.status())
                return
            if p.path == "/api/mycoach/login/start":
                self.send_json(200, mycoach_client.start_login())
                return
            if p.path == "/api/mycoach/login/code":
                self.send_json(200, mycoach_client.submit_code(str(body.get("code", ""))))
                return
            self.send_json(404, {"error": "Not found"})
            return
        if p.path == "/api/mysetup/aliases":
            try:
                body = self.read_body()
                shop_id = safe_shop_id(body.get("shopId") or DEFAULT_SHOP_ID)
                rules = body.get("rules")
                if not isinstance(rules, list):
                    raise ValueError("rules 必須是陣列")
            except Exception as e:
                self.send_json(400, {"error": f"參數錯誤: {e}"})
                return
            saved = mysetup.save_aliases(shop_id, rules)
            self.send_json(200, {"ok": True, "rules": list(saved.values()),
                                 "unmatched": mysetup.get_unmatched(shop_id)})
            return
        if p.path == "/api/shoppertrak/credentials":
            if traffic_mod is None:
                self.send_json(400, {"error": "來客數模組未載入"})
                return
            try:
                body = self.read_body()
            except Exception as e:
                self.send_json(400, {"error": f"參數錯誤: {e}"})
                return
            if body.get("clear"):
                traffic_mod.clear_credentials()
                self.send_json(200, {"ok": True, "hasCredentials": False})
                return
            username = str(body.get("username", "")).strip()
            password = str(body.get("password", ""))
            if not username or not password:
                self.send_json(400, {"error": "請輸入帳號與密碼"})
                return
            traffic_mod.set_credentials(username, password)
            self.send_json(200, {"ok": True, "hasCredentials": True, "username": username})
            return
        self.send_json(404, {"error": "Not found"})


def main():
    for label, path in (("java", JAVA), ("javac", JAVAC)):
        if not Path(path).exists():
            sys.exit(
                f"找不到 {label}：{path}\n"
                "請安裝 JDK 1.8，或設定環境變數 EPB_JAVA_HOME 指到 JDK Home 目錄，例如：\n"
                "  export EPB_JAVA_HOME=/Library/Java/JavaVirtualMachines/jdk1.8.0_251.jdk/Contents/Home"
            )
    if not any(path.exists() for path in EPB_CLIENT_JARS):
        checked = "\n".join(f"  - {path}" for path in EPB_CLIENT_JARS)
        sys.exit(
            "找不到 EPBrowser 查詢函式庫（com.epb.ap）。\n"
            "請先在這台 Mac 安裝完整 EPBrowser，程式已檢查：\n"
            f"{checked}\n"
            "若 EPBrowser 安裝在其他位置，請設定 EPB_HOME 指到其根目錄。"
        )
    compile_java("EPBReportQuery.java")
    if dss_mod is not None:
        # 嘗試還原上次 DSS session（背景執行，不阻擋啟動）
        def _dss_restore():
            try:
                if dss_mod.restore_session():
                    print("DSS：已還原上次登入 session", flush=True)
            except Exception:
                pass
        threading.Thread(target=_dss_restore, daemon=True).start()
    port = int(os.environ.get("PORT", "8783"))
    try:
        server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    except OSError as exc:
        if exc.errno == 48:  # Address already in use
            sys.exit(
                f"port {port} 已被使用中，伺服器可能已經在執行。\n"
                f"請直接開瀏覽器連到 http://127.0.0.1:{port}/，"
                "或關閉先前開啟的視窗後再重新啟動。"
            )
        raise
    print(f"門市報表製作：http://127.0.0.1:{port}", flush=True)
    print("按 Ctrl+C 停止", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("已停止。")


if __name__ == "__main__":
    main()
