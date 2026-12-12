#!/usr/bin/env python3
"""
週報小幫手 Mac 端工作程式（launchd 每 60 秒呼叫一次，用 install_report_worker.sh 安裝）。

做什麼（Pattern B：Mac 主動拉取，外部不連進公司網路）：
  0) 自動更新：最多每 10 分鐘檢查 GitHub，有新版就 fast-forward 後以新版重新啟動；
     本機有未 commit 的修改或分歧時不更新，改寄信通知 Sam（每天最多一次）。
  1) 向 Worker 拉待寄信件（綁定驗證碼等），用公司 SMTP 寄出並回報。
  2) EPB 連得上才領產報工作：呼叫 server.build_report_excel 產出週報，
     以附件寄給店長並回報結果；失敗時 Worker 會退回次數並推播店長，同時寄信通知 Sam。
  3) MySetup 每日信件（每小時一次；收信帳密用 mysetupMail，沒有就沿用 smtp）：抓 Sam 信箱的全公司 Personal Setup 檔
     存進本機存檔（mysetup_mail.py），產週報時自動帶入；有設定 scheduleSystem 就把每人每日每裝置數推到排班系統「我的業績」。

設定（local_config.json）：
  "smtp":         由 smtp_test.py 測試成功後存入（host/port/username/password/from）
  "reportWeekly": {"workerUrl": "...", "macSecret": "..."}
  "mysetupMail":  {"username": "...", "password": "...", "host": "studioa.com.tw", "port": 143}（選填，沒有就用 smtp 帳密收信）
  "scheduleSystem": {"url": "https://...", "agentToken": "<agent_id>.<secret>"}（選填，排班系統後台建立的同步代理）

手動測試（不經 Worker，直接產一份寄出）：
  python3 report_worker.py --local 004 2026-10-10 收件人@studioa.com.tw [編制人數]
  提前版／自訂區間：週結束改寫成 起~迄，例 2026-12-06~2026-12-11
"""
import base64
import json
import os
import plistlib
import socket
import subprocess
import sys
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
from contextlib import nullcontext
from datetime import date, timedelta
from email.message import EmailMessage
from pathlib import Path

from smtp_test import connect

HERE = Path(__file__).resolve().parent
MAX_JOBS_PER_RUN = 3
QUICK_ROUNDS = 3            # 每輪結束後再快速檢查幾次（3 × 12 秒，留空檔給下一輪啟動）
QUICK_INTERVAL_SEC = 12
MYCOACH_AGENT_LABEL = "com.studioa.report-weekly-mycoach"   # MyCoach 常駐程式（report_worker.py --mycoach）
MYCOACH_WAIT_SEC = 25       # 對 Worker 長輪詢的秒數：店長按下去 1–2 秒內就領走
MYCOACH_ALIVE_SEC = 600     # 每 10 分鐘確認各店 MyCoach 登入還有效（順便讓連線不閒置）
UPDATE_INTERVAL_SEC = 600
UPDATE_STAMP = HERE / ".last_update_check"
UPDATE_BLOCKED_STAMP = HERE / ".update_blocked_notified"
MYSETUP_MAIL_INTERVAL_SEC = 3600       # 每小時抓一次 MySetup 每日信
MYSETUP_MAIL_STAMP = HERE / ".last_mysetup_mail"
MYSETUP_STATE = HERE / ".mysetup_mail_state.json"   # 待回填閉店網站的日子、今天通知過什麼
MYSETUP_ALERT_HOUR = 12                # 到中午還沒收到前一天的信就通知 Sam
MYSETUP_PUSH_DAYS = 45                 # 推排班系統的天數（涵蓋本月；第一次設定、改名稱對照時重推這麼多天）


def log(msg):
    print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}", flush=True)


def load_cfg():
    cfg = json.loads((HERE / "local_config.json").read_text("utf-8"))
    if not cfg.get("smtp"):
        raise SystemExit("local_config.json 沒有 smtp 設定，請先執行 smtp_test.py 並選擇存檔")
    return cfg


# ─── Worker API ───────────────────────────────────────────
def worker(cfg, method, path, body=None, timeout=30):
    rw = cfg["reportWeekly"]
    req = urllib.request.Request(
        rw["workerUrl"].rstrip("/") + path, method=method,
        data=json.dumps(body).encode() if body is not None else None,
        headers={"authorization": f"Bearer {rw['macSecret']}", "content-type": "application/json",
                 "user-agent": "report-weekly-mac/1.0", "x-app-version": app_version()})
    with urllib.request.urlopen(req, timeout=timeout) as res:
        return json.loads(res.read().decode())


# ─── 自動更新 ─────────────────────────────────────────────
def git(*args, timeout=60):
    r = subprocess.run(["git", *args], cwd=HERE, capture_output=True, text=True, timeout=timeout)
    if r.returncode != 0:
        raise RuntimeError(f"git {' '.join(args)}：{(r.stderr or r.stdout).strip()[:300]}")
    return r.stdout.strip()


def app_version():
    try:
        v = (HERE / "VERSION").read_text().strip()
    except OSError:
        v = "?"
    try:
        return f"{v} ({git('rev-parse', '--short', 'HEAD', timeout=10)})"
    except Exception:
        return v


def _notify_update_blocked(cfg, reason):
    today = time.strftime("%Y-%m-%d")
    try:
        if UPDATE_BLOCKED_STAMP.read_text().strip() == today:
            return
    except OSError:
        pass
    UPDATE_BLOCKED_STAMP.write_text(today)
    notify_sam(cfg, "自動更新暫停", f"常開 Mac 上的週報工具沒有自動更新：{reason}\n\n"
               f"目前版本：{app_version()}。請到那台 Mac 的工具資料夾處理後執行 git pull。")


def maybe_update(cfg):
    """有新版就更新並以新版重新啟動（os.execv），沒有就直接返回。"""
    if not (HERE / ".git").exists():
        return
    try:
        if time.time() - UPDATE_STAMP.stat().st_mtime < UPDATE_INTERVAL_SEC:
            return
    except OSError:
        pass
    UPDATE_STAMP.write_text(time.strftime("%Y-%m-%d %H:%M:%S"))
    try:
        if git("status", "--porcelain", "--untracked-files=no"):
            _notify_update_blocked(cfg, "這台 Mac 上的程式有未 commit 的修改。")
            return
        git("fetch", "--quiet", "origin", "main")
        head, remote = git("rev-parse", "HEAD"), git("rev-parse", "origin/main")
        if head == remote:
            return
        try:
            git("merge-base", "--is-ancestor", "HEAD", "origin/main")
        except RuntimeError:
            _notify_update_blocked(cfg, "這台 Mac 的版本和 GitHub 分歧，無法直接更新。")
            return
        before = app_version()
        git("merge", "--ff-only", "--quiet", "origin/main")
        log(f"已自動更新：{before} → {app_version()}，以新版重新啟動")
    except Exception as e:
        log(f"自動更新檢查失敗（沿用目前版本）：{e}")
        return
    os.execv(sys.executable, [sys.executable, *sys.argv])


# ─── 寄信 ─────────────────────────────────────────────────
def send_mail(cfg, to, subject, body, attachments=()):
    s_cfg = cfg["smtp"]
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = s_cfg["from"]
    msg["To"] = to
    msg.set_content(body)
    for name, data in attachments:
        msg.add_attachment(data, maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=name)
    s, _ = connect(s_cfg["host"], int(s_cfg["port"]), timeout=60)
    try:
        if s_cfg.get("username"):
            s.login(s_cfg["username"], s_cfg["password"])
        s.send_message(msg)
    finally:
        try:
            s.quit()
        except Exception:
            pass


def notify_sam(cfg, subject, body):
    try:
        send_mail(cfg, cfg["smtp"]["from"], f"【週報小幫手・系統通知】{subject}", body)
    except Exception as e:
        log(f"通知 Sam 失敗：{e}")


# ─── 產報 ─────────────────────────────────────────────────
def epb_reachable(timeout=3):
    import server  # 只為了取得 EPB 位址；import 不會啟動 web server
    u = urllib.parse.urlparse(server.EPB_WSDL_URL)
    try:
        with socket.create_connection((u.hostname, u.port or 80), timeout=timeout):
            return True
    except OSError:
        return False


WEEKDAY_ZH = "一二三四五六日"


def job_range(week_end, range_start=None, range_end=None):
    """工作的本週起迄：有 range_start/range_end（LINE 提前出／自訂區間）就用它，否則週六往前 6 天的完整週。
    回傳 (起, 迄, 是否完整週)。"""
    if range_start and range_end:
        wk_start, wk_end = date.fromisoformat(range_start), date.fromisoformat(range_end)
    else:
        wk_end = date.fromisoformat(week_end)
        wk_start = wk_end - timedelta(days=6)
    full = wk_start.weekday() == 6 and (wk_end - wk_start).days == 6
    return wk_start, wk_end, full


def build_files(shop_id, week_end, yoy_end, employee_count, traffic=None, mysetup_job=None, emp_display=None,
                range_start=None, range_end=None):
    """產出週報與分析 Excel：回傳 (files, meta)。門市的人流帳號、MySetup、MyCoach 照常帶入。"""
    import mycoach_client
    import mysetup
    import server
    import shoppertrak_traffic
    wk_start, wk_end, _ = job_range(week_end, range_start, range_end)
    payload = {"shopId": shop_id, "weekEnd": wk_end.isoformat(), "weekStart": wk_start.isoformat(),
               "employeeCount": employee_count}
    if yoy_end:
        payload["yoyEnd"] = yoy_end
    t = traffic or {}
    if t.get("username"):
        log("  使用門市自己的人流帳號")
    ms = mysetup_job or {}
    if ms.get("data"):
        payload["mysetupFile"] = ms["data"]
        payload["mysetupFileName"] = ms.get("filename") or ""
        log(f"  使用門市上傳的 Personal Setup Excel：{ms.get('filename', '')}（對照規則 {len(ms.get('rules') or [])} 條）")
    # MyCoach：店長在 LINE 輸入驗證碼後，本機存著該門市的登入 cookie（撐不過一天，過期就留空）
    mc_session = mycoach_client.load_shop_session(shop_id)
    if mc_session is not None and not mycoach_client.session_valid(mc_session):
        mc_session = None
    if mc_session is not None:
        log("  使用門市的 MyCoach 登入")
    with shoppertrak_traffic.credentials_override(t.get("username"), t.get("password")), \
            mysetup.aliases_override(ms.get("rules") or []), \
            (server.emp_display_override(emp_display) if emp_display is not None else nullcontext()), \
            (mycoach_client.session_override(mc_session) if mc_session is not None else nullcontext()):
        files, meta = server.build_report_excel(payload, log=lambda m: log(f"  {m}"))
    return files, meta


def upload_analysis(cfg, shop_id, week_end, files, analysis_job_id=None):
    """把分析 Excel 轉成網頁快照上傳；回傳網頁版分析的連結，失敗回 None（呼叫端改附 Excel）。"""
    if len(files) < 2:
        return None
    try:
        import analysis_snapshot
        name, body = files[1]
        json_gz, xlsx_b64, raw_len = analysis_snapshot.snapshot_payload(body)
        r = worker(cfg, "POST", "/api/mac/analysis", {
            "shop_id": shop_id, "week_end": week_end, "json_gz": json_gz, "xlsx": xlsx_b64, "xlsx_name": name,
            "version": app_version(), "analysis_job_id": analysis_job_id})
        log(f"  已上傳網頁版分析（{raw_len:,} bytes → 壓縮 {len(json_gz):,}）")
        return r.get("url")
    except Exception as e:
        log(f"  ⚠ 網頁版分析上傳失敗，改附分析 Excel：{e}")
        return None


def build_and_send(cfg, shop_id, shop_name, week_end, yoy_end, employee_count, to, manager_name="", traffic=None,
                   mysetup_job=None, mycoach_set=False, emp_display=None, range_start=None, range_end=None):
    """mysetup_job：Worker 帶來的 {filename, data(base64), rules}（店長在 LINE 上傳的 Personal Setup Excel 與名稱對照）。
    回傳 (MySetup 結果 {unmatched, employees} 或 None, 報表員工清單 [{code, name, nameLang}]) 供回報 Worker。"""
    t0 = time.time()
    wk_start, wk_end, full_week = job_range(week_end, range_start, range_end)
    ms = mysetup_job or {}
    files, meta = build_files(shop_id, week_end, yoy_end, employee_count, traffic, mysetup_job, emp_display,
                              range_start, range_end)
    ms_result = meta["sourceMeta"].get("mysetup")   # 有上傳檔或每日存檔才會有
    notice = ""
    if ms_result and ms_result["unmatched"]:
        names = "、".join(f"{u['name']}（{u['count']} 筆）" for u in ms_result["unmatched"])
        notice = (f"\nMySetup 有名字對不上員工：{names}。這些筆數暫時列在第 13/14 頁加總列上方，"
                  "請到 LINE「我的帳戶」的 MySetup 名稱對照指定員工，下次產出會自動套用。\n")
    if ms_result and ms_result.get("missing"):
        days = "、".join(f"{date.fromisoformat(d):%m/%d}" for d in ms_result["missing"])
        notice += (f"\nMySetup 每日資料缺 {days}，這幾天的提交數沒有算進第 13/14 頁。"
                   "需要的話可以在 LINE「產出週報」上傳涵蓋這幾天的 Personal Setup 匯出檔，再重新產出。\n")
    if mycoach_set and not meta["sourceMeta"].get("mycoach"):
        notice += ("\nMyCoach 這次沒有登入（或登入已過期），第 13/14 頁充值數留空。"
                   "下次產出前請在 LINE「產出週報」頁先輸入驗證碼登入。\n")
    if meta["sourceMeta"].get("trafficFailed"):
        notice += ("\n這次 ShopperTrak 人流系統回應過慢，沒有抓到來客數，第 5 頁門市人流與第 6/16 頁來客數、提袋率留空。"
                   "請稍後在 LINE「產出週報」重新產出這一週，7 天內重產不扣次。\n")
    span = f"{wk_start:%m/%d}–{wk_end:%m/%d}"
    if not full_week:   # 提前版／自訂區間：說明資料範圍，上週等比較欄照正式週報推算
        notice = (f"\n這是提前版（自訂區間），本週資料算到 {wk_end:%m/%d}"
                  + ("，含今天：今天還在營業，數字之後還會變" if wk_end >= date.today() else "")
                  + "。上週、本月等比較欄照正式週報的算法（上週取完整一週）。\n") + notice
    # 網頁版分析快照一週一份：提前版不上傳，免得蓋掉正式週報的分析，改附分析 Excel
    url = upload_analysis(cfg, shop_id, week_end, files) if full_week else None
    if url:   # 分析改在網頁上看：信件只附週報 Excel
        files = files[:1]
        analysis = f"\n分析報表請在網頁上看（用 LINE 登入，可切換週期、下載 Excel）：\n{url}\n\n"
        what = "的週報"
    else:
        analysis = ""
        what = "的週報" + ("，以及另附的分析（共 2 個 Excel）" if len(files) > 1 else "")
    send_mail(cfg, to, f"【週報{'' if full_week else '・提前版'}】{shop_name} {span}",
              f"{manager_name or '店長'} 你好：\n\n附件是 {shop_name} {wk_start:%Y/%m/%d}（{WEEKDAY_ZH[wk_start.weekday()]}）"
              f"到 {wk_end:%Y/%m/%d}（{WEEKDAY_ZH[wk_end.weekday()]}）{what}。\n"
              f"{analysis}{notice}"
              "數字有疑問，直接在 LINE 告訴 Sam，確認後修正重寄不扣次。\n\n週報小幫手",
              attachments=files)
    log(f"  已寄出 " + "、".join(f"{name}（{len(body):,} bytes）" for name, body in files) + f"，{time.time() - t0:.0f} 秒")
    return ms_result, meta["sourceMeta"].get("employeeNames")


# ─── 主流程 ───────────────────────────────────────────────
def process_outbox(cfg):
    items = worker(cfg, "GET", "/api/mac/outbox")["items"]
    for it in items:
        try:
            send_mail(cfg, it["to_email"], it["subject"], it["body"])
            worker(cfg, "POST", "/api/mac/outbox/result", {"id": it["id"], "ok": True})
            log(f"已寄出 {it['kind']} 信 #{it['id']}")
        except Exception as e:
            worker(cfg, "POST", "/api/mac/outbox/result", {"id": it["id"], "ok": False, "error": str(e)})
            log(f"寄信失敗 #{it['id']}：{e}")


def process_traffic_verify(cfg):
    """店長在 LINE 填的人流帳號：每輪試登入一組，結果回報給 Worker。"""
    item = worker(cfg, "GET", "/api/mac/traffic/verify/next")["item"]
    if not item:
        return
    import shoppertrak_traffic
    try:
        shoppertrak_traffic.verify_login(item["username"], item["password"])
        worker(cfg, "POST", "/api/mac/traffic/verify/result", {"shop_id": item["shop_id"], "ok": True})
        log(f"門市 {item['shop_id']} 人流帳號驗證成功")
    except Exception as e:
        worker(cfg, "POST", "/api/mac/traffic/verify/result",
               {"shop_id": item["shop_id"], "ok": False, "error": "帳號或密碼不正確，或人流系統暫時無法登入"})
        log(f"門市 {item['shop_id']} 人流帳號驗證失敗：{e}")


def process_mycoach(cfg, wait=0):
    """店長在 LINE 要 MyCoach 驗證碼／送出驗證碼：每輪處理一件，有處理回 True。驗證碼綁在這台 Mac 的連線上，cookie 以門市存檔。
    wait：在 Worker 等待待辦的秒數（常駐程式用；主程式每輪不等，當備援）。"""
    try:
        item = worker(cfg, "GET", "/api/mac/mycoach/next" + (f"?wait={wait}" if wait else ""),
                      timeout=wait + 30)["item"]
    except urllib.error.HTTPError as e:
        if e.code == 404:   # Worker 還沒部署 MyCoach 功能：略過，不影響產報
            return False
        raise
    if not item:
        return False
    import mycoach_client
    shop = item["shop_id"]
    result = {"shop_id": shop}
    try:
        if item["action"] == "captcha":
            s = mycoach_client.new_session()
            img, ctype = mycoach_client.fetch_captcha(s)
            mycoach_client.save_shop_session(shop, s, logged_in=False)
            result.update(state="need_captcha", captcha=base64.b64encode(img).decode(), contentType=ctype)
            log(f"門市 {shop} MyCoach 驗證碼已取得")
        else:
            s = mycoach_client.load_shop_session(shop, require_login=False)
            if s is None:
                raise mycoach_client.LoginError("驗證碼已失效")
            mycoach_client.login(s, item["username"], item["password"], item.get("code"))
            mycoach_client.save_shop_session(shop, s, logged_in=True)
            result["state"] = "logged_in"
            log(f"門市 {shop} MyCoach 登入成功")
    except mycoach_client.LoginError as e:
        result.update(state="failed", error=f"登入失敗：{e}")
        log(f"門市 {shop} MyCoach 登入失敗：{e}")
    except Exception as e:
        result.update(state="failed", error="MyCoach 暫時無法連線")
        log(f"門市 {shop} MyCoach 處理失敗：{e}")
    worker(cfg, "POST", "/api/mac/mycoach/result", result)
    return True


def mycoach_keepalive(cfg):
    """各店 MyCoach 登入還有沒有效：有效就存回 cookie，失效就標成未登入；結果回報 Worker（記錄登入實際撐多久）。
    連不上 MyCoach 時不算失效，下次再確認。"""
    import mycoach_client
    for shop in mycoach_client.logged_in_shops():
        s = mycoach_client.load_shop_session(shop)
        try:
            alive = mycoach_client.session_alive(s)
        except Exception as e:
            log(f"門市 {shop} MyCoach 確認登入時連不上（下次再試）：{e}")
            continue
        mycoach_client.save_shop_session(shop, s, logged_in=alive)
        if not alive:
            log(f"門市 {shop} MyCoach 登入已失效")
        try:
            worker(cfg, "POST", "/api/mac/mycoach/alive", {"shop_id": shop, "alive": alive})
        except urllib.error.HTTPError as e:
            if e.code != 404:   # Worker 還沒部署：略過
                log(f"回報 MyCoach 登入狀態失敗：HTTP {e.code}")
        except Exception as e:
            log(f"回報 MyCoach 登入狀態失敗：{e}")


def _code_stamp():
    """程式檔的修改時間：自動更新換了檔案，常駐程式就結束、讓 launchd 以新版重啟。"""
    return tuple(_mtime(HERE / f) for f in ("VERSION", "report_worker.py", "mycoach_client.py"))


def _mtime(p):
    try:
        return p.stat().st_mtime
    except OSError:
        return 0


def mycoach_loop(cfg):
    """--mycoach 常駐程式（launchd KeepAlive）：一直對 Worker 長輪詢 MyCoach 待辦，不用等主程式每分鐘一輪、
    也不會被產週報、抓信卡住；每 10 分鐘確認一次各店登入。"""
    log("MyCoach 常駐程式啟動")
    started, last_alive = _code_stamp(), 0.0
    while _code_stamp() == started:
        if time.time() - last_alive >= MYCOACH_ALIVE_SEC:
            last_alive = time.time()
            mycoach_keepalive(cfg)
        t0 = time.time()
        try:
            handled = process_mycoach(cfg, wait=MYCOACH_WAIT_SEC)
        except Exception as e:
            log(f"MyCoach 常駐程式連 Worker 失敗：{e}")
            handled = False
        if not handled and time.time() - t0 < 5:   # Worker 沒有等就回（舊版或連線錯誤）：別一直打
            time.sleep(5)
    log("程式已更新，MyCoach 常駐程式結束（launchd 會以新版重啟）")


def ensure_mycoach_agent(cfg, agents_dir=None, load=True):
    """自動更新只會換檔案、不會裝新的 launchd；這裡補裝 MyCoach 常駐程式（已裝就不動）。
    local_config.json 設 "mycoachAgent": false 可停用。回傳是否新裝。"""
    if cfg.get("mycoachAgent") is False:
        return False
    agents = Path(agents_dir) if agents_dir else Path.home() / "Library" / "LaunchAgents"
    plist = agents / f"{MYCOACH_AGENT_LABEL}.plist"
    if plist.exists():
        return False
    agents.mkdir(parents=True, exist_ok=True)
    with open(plist, "wb") as f:
        plistlib.dump({
            "Label": MYCOACH_AGENT_LABEL,
            "ProgramArguments": [sys.executable, "report_worker.py", "--mycoach"],
            "WorkingDirectory": str(HERE),
            "KeepAlive": True, "ThrottleInterval": 10, "RunAtLoad": True,
            "StandardOutPath": "/tmp/report-weekly-worker.log", "StandardErrorPath": "/tmp/report-weekly-worker.log",
        }, f)
    if load:
        r = subprocess.run(["launchctl", "load", str(plist)], capture_output=True, text=True)
        log("已安裝 MyCoach 常駐程式" + ("" if r.returncode == 0 else f"，但載入失敗：{(r.stderr or r.stdout).strip()[:200]}"))
    return True


def process_jobs(cfg):
    if not epb_reachable():
        log("EPB 連不上（VPN／內網？），本輪不領產報工作")
        return
    for _ in range(MAX_JOBS_PER_RUN):
        job = worker(cfg, "POST", "/api/mac/jobs/claim", {})["job"]
        if not job:
            return
        log(f"領到工作 #{job['id']}：{job['shop_id']} {job['shop_name']} 週結束 {job['week_end']}"
            + (f"（提前／自訂 {job['range_start']}~{job['range_end']}）" if job.get("range_start") else ""))
        process_mysetup_mail(cfg, min_interval=600)   # 產報前先看有沒有剛到的 MySetup 每日信
        try:
            ms_result, report_emps = build_and_send(cfg, job["shop_id"], job["shop_name"], job["week_end"], job.get("yoy_end"),
                                       job.get("employee_count"), job["to_email"], job.get("manager_name", ""),
                                       job.get("traffic"), job.get("mysetup"), job.get("mycoach_set"),
                                       job.get("emp_display"), job.get("range_start"), job.get("range_end"))
            result = {"id": job["id"], "ok": True, "version": app_version()}
            if ms_result is not None:
                result["mysetup"] = ms_result
            if report_emps:
                result["employees"] = report_emps   # 「員工姓名顯示」設定卡的員工清單
            worker(cfg, "POST", "/api/mac/jobs/result", result)
        except Exception as e:
            tb = traceback.format_exc()
            log(f"工作 #{job['id']} 失敗：{e}")
            worker(cfg, "POST", "/api/mac/jobs/result",
                   {"id": job["id"], "ok": False, "error": f"{type(e).__name__}: {e}", "version": app_version()})
            notify_sam(cfg, f"產報失敗 {job['shop_name']} {job['week_end']}",
                       f"工作 #{job['id']}，收件人 {job['to_email']}，版本 {app_version()}。"
                       f"已自動退回次數並通知店長。\n\n{tb}")


# ─── MySetup 每日信件 ─────────────────────────────────────
def _mysetup_state():
    try:
        return json.loads(MYSETUP_STATE.read_text("utf-8"))
    except Exception:
        return {}


def process_mysetup_mail(cfg, min_interval=MYSETUP_MAIL_INTERVAL_SEC):
    """抓 Sam 信箱的 Personal Setup 每日信（全公司、前一天）→ 本機存檔 → 回報 Worker 狀態 → 推排班系統。
    收信帳密見 mysetup_mail.mail_config；都沒有就什麼都不做。"""
    import mysetup_mail
    mc = mysetup_mail.mail_config(cfg)
    if not mc:
        return
    try:
        if time.time() - MYSETUP_MAIL_STAMP.stat().st_mtime < min_interval:
            return
    except OSError:
        pass
    MYSETUP_MAIL_STAMP.write_text(time.strftime("%Y-%m-%d %H:%M:%S"))
    state = _mysetup_state()
    pending = set(state.get("push") or [])
    oldest = date.today() - timedelta(days=MYSETUP_PUSH_DAYS)
    if _schedule_cfg(cfg) and not state.get("schedule_initial_push"):   # 剛設定排班系統：先補推近 45 天
        pending |= {d.isoformat() for d in mysetup_mail.covered_days(oldest, date.today())}
        state["schedule_initial_push"] = date.today().isoformat()
    new_files = 0
    try:
        r = mysetup_mail.fetch_mail(mc, log=log)
        new_files = r["files"]
        if r["files"]:
            log(f"MySetup 每日信：匯入 {r['files']} 個檔，新增 {r['new']} 筆")
        pending |= {d for d in r["dates"] if d >= oldest.isoformat()}
    except Exception as e:
        log(f"MySetup 抓信失敗：{e}")
    st = mysetup_mail.status()
    try:
        worker(cfg, "POST", "/api/mac/mysetup/status",
               {**st, "shops": sorted(set(mysetup_mail.APPLE_ID_TO_SHOP.values())),
                "checked_at": time.strftime("%Y-%m-%dT%H:%M:%S+08:00")})
    except urllib.error.HTTPError as e:
        if e.code != 404:   # Worker 還沒部署這個 API：略過
            log(f"回報 MySetup 存檔狀態失敗：HTTP {e.code}")
    except Exception as e:
        log(f"回報 MySetup 存檔狀態失敗：{e}")
    if (new_files or state.get("names_pushed") != date.today().isoformat()) and push_mysetup_names(cfg):
        state["names_pushed"] = date.today().isoformat()
    if not _schedule_cfg(cfg):
        pending = set()
    elif pending and push_mysetup_schedule(cfg, sorted(set(mysetup_mail.APPLE_ID_TO_SHOP.values())),
                                           date.fromisoformat(min(pending)), date.fromisoformat(max(pending))):
        pending = set()
    state.pop("backfill", None)
    state["push"] = sorted(pending)
    _mysetup_alerts(cfg, st, state)
    MYSETUP_STATE.write_text(json.dumps(state, ensure_ascii=False), "utf-8")


def _mysetup_alerts(cfg, st, state):
    """中午還沒收到前一天的信、或出現對照表沒有的 Apple ID：寄信通知 Sam（同一件事一天一次）。"""
    today = date.today()
    notified = state.get("notified") or {}
    notified = {k: v for k, v in notified.items() if v == today.isoformat()}
    yesterday = (today - timedelta(days=1)).isoformat()
    if (time.localtime().tm_hour >= MYSETUP_ALERT_HOUR and st.get("through") and st["through"] < yesterday
            and f"late:{yesterday}" not in notified):
        notified[f"late:{yesterday}"] = today.isoformat()
        notify_sam(cfg, "MySetup 每日信還沒到",
                   f"到 {MYSETUP_ALERT_HOUR}:00 還沒收到 {yesterday} 的 Personal Setup 信，存檔目前只到 {st['through']}。\n"
                   f"缺的日子：{'、'.join(st.get('missing') or []) or '無'}。\n"
                   "信到了下一輪（每小時）會自動匯入；若信件格式或寄件方式改了，請檢查 mysetupMail 設定。")
    seen = set(state.get("unknown_notified") or [])
    new_unknown = [u for u in st.get("unknown") or [] if u["apple_id"] not in seen]
    if new_unknown:
        notify_sam(cfg, "MySetup 有門市對不上",
                   "每日 Personal Setup 檔出現對照表沒有的 Apple ID，這些門市的資料先存著、不會算進任何週報：\n"
                   + "\n".join(f"  {u['apple_id']}　{u['pos']}（{u['rows']} 筆）" for u in new_unknown)
                   + "\n\n請把門市代碼補進 mysetup_mail.py 的 APPLE_ID_TO_SHOP。")
        state["unknown_notified"] = sorted(seen | {u["apple_id"] for u in new_unknown})
    state["notified"] = notified


def process_mysetup_refill(cfg):
    """店長在 LINE 改了 MySetup 名稱對照：依存檔把該店近 45 天重推到排班系統。只有有存檔的 Mac（MBP-Hub）會做。"""
    import mysetup_mail
    if not mysetup_mail.has_data():
        return
    try:
        reqs = worker(cfg, "GET", "/api/mac/mysetup/refill")["requests"]
    except urllib.error.HTTPError as e:
        if e.code != 404:   # Worker 還沒部署這個 API：略過
            log(f"取 MySetup 重算請求失敗：HTTP {e.code}")
        return
    yesterday = date.today() - timedelta(days=1)
    for q in reqs:
        if not push_mysetup_schedule(cfg, [q["store_id"]], yesterday - timedelta(days=MYSETUP_PUSH_DAYS - 1), yesterday):
            continue   # 失敗留到下一輪
        worker(cfg, "POST", "/api/mac/mysetup/refill/done", q)
        log(f"門市 {q['store_id']} 名稱對照已更新，排班系統 MySetup 依新對照重算")


def _schedule_cfg(cfg):
    ss = cfg.get("scheduleSystem") or {}
    return ss if ss.get("url") and ss.get("agentToken") else None


def _schedule_post(ss, path, body):
    req = urllib.request.Request(
        ss["url"].rstrip("/") + path, method="POST", data=json.dumps(body).encode(),
        headers={"authorization": f"Bearer {ss['agentToken']}", "content-type": "application/json",
                 "user-agent": "report-weekly-mac/1.0"})
    with urllib.request.urlopen(req, timeout=60) as res:
        return json.loads(res.read().decode())


def push_mysetup_names(cfg):
    """每日信近 45 天對不上員工的名字＋各店員工清單 → Worker，店長在「我的帳戶」不用等產出週報就能設定對照。
    收到新信或今天還沒推過才做；EPB 連不上（查不到員工）回 False，下一輪再試。"""
    if not epb_reachable():
        return False
    import mysetup_daily
    import mysetup_mail
    shops = sorted(set(mysetup_mail.APPLE_ID_TO_SHOP.values()))
    end = date.today() - timedelta(days=1)
    try:
        rules = worker(cfg, "GET", "/api/mac/mysetup/rules")["rules"]
        cands = mysetup_daily.store_candidates(shops)
        data = mysetup_daily.daily_counts(shops, end - timedelta(days=MYSETUP_PUSH_DAYS - 1), end, rules, candidates=cands)
        stores = mysetup_daily.account_names(data, cands)
        worker(cfg, "POST", "/api/mac/mysetup/names", {"stores": stores})
    except urllib.error.HTTPError as e:
        if e.code == 404:   # Worker 還沒部署這個 API：當作做過，明天再試
            return True
        log(f"回報 MySetup 對不上的名字失敗：HTTP {e.code}")
        return False
    except Exception as e:
        log(f"回報 MySetup 對不上的名字失敗：{e}")
        return False
    n = sum(len(v["unmatched"]) for v in stores.values())
    log(f"MySetup 名稱對照：{len(stores)} 家店近 {MYSETUP_PUSH_DAYS} 天有 {n} 個名字對不上，已回報「我的帳戶」")
    return True


def push_mysetup_schedule(cfg, shops, start, end):
    """把 start~end 各店每人每日每裝置的 MySetup 推到排班系統「我的業績」（/api/sales/mysetup-sync）。
    每店依存檔有資料的連續區間整段覆寫（沒收到信的日子不碰）。沒設定 scheduleSystem 視為成功；失敗回 False 留到下一輪。"""
    ss = _schedule_cfg(cfg)
    if not ss:
        return True
    if not epb_reachable():
        log("EPB 連不上（查不到員工姓名），排班系統 MySetup 留到下一輪")
        return False
    import mysetup_daily
    import mysetup_mail
    try:
        rules = worker(cfg, "GET", "/api/mac/mysetup/rules")["rules"]
        data = mysetup_daily.daily_counts(shops, start, end, rules)
    except Exception as e:
        log(f"排班系統 MySetup 計算失敗：{e}")
        return False
    ok, sent = True, 0
    for shop, per_day in data["counts"].items():
        for d_from, d_to in mysetup_mail._ranges(date.fromisoformat(d) for d in per_day):
            records = [{"employee_id": code, "day": day, "counts": {k.lower(): n for k, n in devs.items()}}
                       for day, people in per_day.items() if d_from <= day <= d_to for code, devs in people.items()]
            try:
                _schedule_post(ss, "/api/sales/mysetup-sync",
                               {"store_code": shop, "range_start": d_from, "range_end": d_to, "records": records})
                sent += len(records)
            except Exception as e:
                log(f"門市 {shop} 排班系統 MySetup 上傳失敗：{e}")
                ok = False
    log(f"排班系統 MySetup：{len(data['counts'])} 家店 {start:%m/%d}–{end:%m/%d}，{sent} 筆" + ("" if ok else "（有失敗，下一輪重試）"))
    return ok


def process_analysis_jobs(cfg):
    """店長在網頁上要補算的週（不扣次、不寄信）：產出後只上傳網頁版分析。"""
    try:
        job = worker(cfg, "POST", "/api/mac/analysis/claim", {})["job"]
    except urllib.error.HTTPError as e:
        if e.code == 404:   # Worker 還沒部署網頁版分析：略過
            return
        raise
    if not job:
        return
    log(f"領到分析補算 #{job['id']}：{job['shop_id']} {job['shop_name']} 週結束 {job['week_end']}")
    try:
        files, _ = build_files(job["shop_id"], job["week_end"], None, job.get("employee_count"),
                               job.get("traffic"), job.get("mysetup"), job.get("emp_display"))
        if not upload_analysis(cfg, job["shop_id"], job["week_end"], files, analysis_job_id=job["id"]):
            raise RuntimeError("網頁版分析上傳失敗")
    except Exception as e:
        log(f"分析補算 #{job['id']} 失敗：{e}")
        worker(cfg, "POST", "/api/mac/analysis/fail", {"id": job["id"], "error": f"{type(e).__name__}: {e}"})


def main():
    cfg = load_cfg()
    if len(sys.argv) >= 5 and sys.argv[1] == "--local":
        shop_id, week_end, to = sys.argv[2], sys.argv[3], sys.argv[4]
        emp = int(sys.argv[5]) if len(sys.argv) > 5 else None
        rs = re_ = None
        if "~" in week_end:   # 提前版／自訂區間：2026-12-06~2026-12-11
            rs, re_ = week_end.split("~", 1)
            week_end = re_
        build_and_send(cfg, shop_id, shop_id, week_end, None, emp, to, range_start=rs, range_end=re_)
        return
    if sys.argv[1:] == ["--mycoach"]:
        mycoach_loop(cfg)
        return
    maybe_update(cfg)
    try:
        ensure_mycoach_agent(cfg)
    except Exception as e:
        log(f"安裝 MyCoach 常駐程式失敗：{e}")
    try:
        process_outbox(cfg)
        process_traffic_verify(cfg)
        process_mycoach(cfg)
        process_jobs(cfg)
        process_mysetup_mail(cfg)
        process_mysetup_refill(cfg)
        if epb_reachable():
            process_analysis_jobs(cfg)
        # launchd 每 60 秒才啟動一次；這輪剩下的時間每 12 秒再看一次驗證碼信與待測人流帳號，
        # 讓店長按「測試登入」或等驗證碼時不用等滿一分鐘
        for _ in range(QUICK_ROUNDS):
            time.sleep(QUICK_INTERVAL_SEC)
            process_outbox(cfg)
            process_traffic_verify(cfg)
            process_mycoach(cfg)
    except urllib.error.URLError as e:
        log(f"Worker 連線失敗：{e}")


if __name__ == "__main__":
    main()
