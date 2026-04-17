# -*- coding: utf-8 -*-
"""
Flask 版學生簽到退系統

用途：
- 將原本 tkinter + Excel 的本機簽到退系統改成 Flask 內網 Web 版
- 保留原始資料結構：attendance.xlsx / users.xlsx / manual_log.xlsx
- 同樣以程式所在資料夾作為資料根目錄

主要頁面：
- /                    首頁
- /checkin             打卡頁（輸入學號，自動判斷簽到/簽退）
- /register-card       註冊/綁定卡號
- /manual              補登頁
- /admin               管理員瀏覽紀錄
- /export/monthly-log  匯出單月簽到退明細
- /export/custom-range 匯出自訂區間報表（淨時數）
- /export/selected-users 匯出指定員工報表

安裝：
    pip install flask pandas openpyxl

啟動：
    python app.py

區網使用：
    http://主機IP:5000/checkin
"""

from __future__ import annotations

from flask import (
    Flask,
    request,
    redirect,
    url_for,
    render_template_string,
    send_file,
    flash,
    session,
)
import pandas as pd
from datetime import datetime, date
import os
from collections import defaultdict
import re
import sys
import calendar
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple



# ===================== 基本設定 =====================
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

try:
    os.chdir(BASE_DIR)
except Exception:
    pass

REQUIRED_HOURS_PER_MONTH = 38.0
DATA_FILE = os.path.join(BASE_DIR, "attendance.xlsx")
USER_FILE = os.path.join(BASE_DIR, "users.xlsx")
MANUAL_FILE = os.path.join(BASE_DIR, "manual_log.xlsx")
EXPORT_DIR = os.path.join(BASE_DIR, "exports")

Path(EXPORT_DIR).mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.secret_key = "attendance-flask-secret-key-change-me"
ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "wu220715"

# ===================== 檔案初始化 =====================
def ensure_openpyxl() -> None:
    try:
        import openpyxl  # noqa: F401
    except Exception as e:
        raise RuntimeError(
            f"缺少 openpyxl，請先執行：pip install openpyxl；詳細：{e}"
        )


def touch_files() -> None:
    ensure_openpyxl()
    if not os.path.exists(DATA_FILE):
        pd.DataFrame(columns=["學號", "簽到類型", "時間"]).to_excel(DATA_FILE, index=False)
    if not os.path.exists(USER_FILE):
        pd.DataFrame(columns=["學號", "姓名"]).to_excel(USER_FILE, index=False)
    if not os.path.exists(MANUAL_FILE):
        pd.DataFrame(columns=["學號", "簽到類型", "時間"]).to_excel(MANUAL_FILE, index=False)


# ===================== I/O 工具 =====================
def load_data() -> pd.DataFrame:
    touch_files()
    df = pd.read_excel(DATA_FILE, dtype={"學號": str, "簽到類型": str})
    df["時間"] = pd.to_datetime(df["時間"], errors="coerce")
    df = df.dropna(subset=["時間"])
    return df


def save_data(df: pd.DataFrame) -> None:
    ensure_openpyxl()
    df.to_excel(DATA_FILE, index=False)


def load_users() -> pd.DataFrame:
    touch_files()
    users = pd.read_excel(USER_FILE, dtype={"學號": str, "姓名": str})
    if "每月應到時數" not in users.columns:
        users["每月應到時數"] = REQUIRED_HOURS_PER_MONTH
        save_users(users)
    users["每月應到時數"] = pd.to_numeric(users["每月應到時數"], errors="coerce").fillna(REQUIRED_HOURS_PER_MONTH)
    return users


def save_users(df: pd.DataFrame) -> None:
    ensure_openpyxl()
    save_df = df.copy()
    if "每月應到時數" not in save_df.columns:
        save_df["每月應到時數"] = REQUIRED_HOURS_PER_MONTH
    save_df = save_df[["學號", "姓名", "每月應到時數"]]
    save_df.to_excel(USER_FILE, index=False)



def save_manual_log(sid: str, action: str, t: datetime) -> None:
    ensure_openpyxl()
    if os.path.exists(MANUAL_FILE):
        base = pd.read_excel(MANUAL_FILE, parse_dates=["時間"])
    else:
        base = pd.DataFrame(columns=["學號", "簽到類型", "時間"])
    base.loc[len(base)] = [sid, action, t]
    base.to_excel(MANUAL_FILE, index=False)


# ===================== 共用邏輯 ====================
def is_admin() -> bool:
    return session.get("is_admin", False)

def check_user(sid: str) -> bool:
    users = load_users()
    return sid in users["學號"].astype(str).values


def add_user(sid: str, name: str) -> bool:
    sid = sid.strip().upper()
    name = name.strip()
    if not sid:
        return False
    users = load_users()
    if (users["學號"] == sid).any():
        return True
    users.loc[len(users)] = [sid, name, REQUIRED_HOURS_PER_MONTH]
    save_users(users)
    return True

def get_user_required_hours(sid: str) -> float:
    users = load_users()
    row = users[users["學號"].astype(str) == str(sid)]
    if row.empty:
        return REQUIRED_HOURS_PER_MONTH
    value = pd.to_numeric(row.iloc[0].get("每月應到時數", REQUIRED_HOURS_PER_MONTH), errors="coerce")
    return round(float(value) if pd.notna(value) else REQUIRED_HOURS_PER_MONTH, 2)


def update_user_required_hours(sid: str, monthly_hours: float) -> bool:
    users = load_users()
    mask = users["學號"].astype(str) == str(sid)
    if not mask.any():
        return False
    users.loc[mask, "每月應到時數"] = float(monthly_hours)
    save_users(users)
    return True


def compute_employee_month_stats(sid: str, year: int, month: int) -> Dict[str, float]:
    start_dt, end_dt = month_range(year, month)
    hours_by_sid_month, _ = compute_hours_in_range(start_dt, end_dt)
    ym = f"{year:04d}-{month:02d}"
    worked = round(float(hours_by_sid_month.get((sid, ym), 0.0)), 2)
    required = round(get_user_required_hours(sid), 2)
    owed = round(max(required - worked, 0.0), 2)
    extra = round(max(worked - required, 0.0), 2)
    net = round(worked - required, 2)
    return {
        "worked": worked,
        "required": required,
        "owed": owed,
        "extra": extra,
        "net": net,
    }


def compute_employee_recent_months(sid: str, count: int = 6):
    now = datetime.now()
    months = []
    y, m = now.year, now.month
    for _ in range(count):
        months.append((y, m))
        if m == 1:
            y, m = y - 1, 12
        else:
            m -= 1
    months.reverse()
    rows = []
    for y, m in months:
        stats = compute_employee_month_stats(sid, y, m)
        rows.append({
            "月份": f"{y:04d}-{m:02d}",
            "已到時數": stats["worked"],
            "應到時數": stats["required"],
            "已欠時數": stats["owed"],
            "多做時數": stats["extra"],
            "淨時數": stats["net"],
        })
    return rows


def resolve_sid(raw_text: str) -> Tuple[Optional[str], Optional[str]]:
    raw = (raw_text or "").strip().upper()

    if not raw:
        return None, "空白輸入，已忽略"

    if not re.match(r"^[A-Z][0-9]{8}$", raw):
        return None, "請輸入合法學號（A+8 位數）"

    return raw, None


def infer_next_action(sid: str, now: datetime) -> str:
    df = load_data()
    if df.empty:
        return "簽到"
    df = df[df["學號"] == sid].copy()
    if df.empty:
        return "簽到"
    df["時間"] = pd.to_datetime(df["時間"], errors="coerce")
    df = df.dropna(subset=["時間"]).sort_values("時間")

    today = now.date()
    signins: List[datetime] = []
    used = set()
    for _, row in df[df["時間"].dt.date == today].iterrows():
        if row["簽到類型"] == "簽到":
            signins.append(row["時間"])
        elif row["簽到類型"] == "簽退":
            for i, t_in in enumerate(signins):
                if i not in used and row["時間"] > t_in:
                    used.add(i)
                    break
    unpaired_today = [t for i, t in enumerate(signins) if i not in used]
    return "簽退" if unpaired_today else "簽到"


def calculate_today_total_hours(sid: str, now: datetime) -> float:
    df = load_data()
    today = now.date()
    today_records = df[(df["學號"] == sid) & (df["時間"].dt.date == today)].sort_values(by="時間")
    total_hours = 0.0
    stack: List[datetime] = []
    for _, row in today_records.iterrows():
        if row["簽到類型"] == "簽到":
            stack.append(row["時間"])
        elif row["簽到類型"] == "簽退" and stack:
            in_time = stack.pop(0)
            total_hours += (row["時間"] - in_time).total_seconds() / 3600.0
    return round(total_hours, 2)


def get_today_staff_status(now: Optional[datetime] = None):
    now = now or datetime.now()
    users = load_users()
    user_map = {}
    if not users.empty:
        user_map = dict(zip(users["學號"].astype(str), users["姓名"].astype(str)))

    df = load_data()
    if df.empty:
        return [], []

    today_df = df[df["時間"].dt.date == now.date()].copy().sort_values(["學號", "時間"])
    if today_df.empty:
        return [], []

    inside = []
    outside = []
    for sid, g in today_df.groupby("學號"):
        signins: List[datetime] = []
        used = set()
        for _, row in g.iterrows():
            if row["簽到類型"] == "簽到":
                signins.append(row["時間"])
            elif row["簽到類型"] == "簽退":
                for i, t_in in enumerate(signins):
                    if i not in used and row["時間"] > t_in:
                        used.add(i)
                        break
        unpaired = [t for i, t in enumerate(signins) if i not in used]
        last_row = g.iloc[-1]
        record = {
            "學號": sid,
            "姓名": user_map.get(str(sid), ""),
            "最後動作": str(last_row["簽到類型"]),
            "最後時間": pd.to_datetime(last_row["時間"]),
            "今日累計": calculate_today_total_hours(sid, now),
        }
        if unpaired:
            record["在場時長"] = round((now - unpaired[-1]).total_seconds() / 3600.0, 2)
            inside.append(record)
        else:
            outside.append(record)

    inside.sort(key=lambda x: x["最後時間"], reverse=True)
    outside.sort(key=lambda x: x["最後時間"], reverse=True)
    return inside, outside


def add_log(sid: str, action: str) -> Tuple[Optional[datetime], Optional[float], Optional[str]]:
    now = datetime.now()
    df = load_data()
    user_records = df[df["學號"] == sid].sort_values(by="時間")

    signins: List[datetime] = []
    used_signins = set()
    for _, row in user_records.iterrows():
        if row["簽到類型"] == "簽到":
            signins.append(row["時間"])
        elif row["簽到類型"] == "簽退":
            for i, sin_time in enumerate(signins):
                if i not in used_signins and row["時間"] > sin_time:
                    used_signins.add(i)
                    break
    unpaired_signins = [t for i, t in enumerate(signins) if i not in used_signins]

    if action == "簽到" and unpaired_signins:
        return None, None, f"{sid} 已有未簽退的簽到，忽略本次簽到"

    if action == "簽退":
        today = now.date()
        today_signins = [t for t in unpaired_signins if t.date() == today]
        if not today_signins:
            return None, None, f"{sid} 今天尚未簽到，忽略簽退"

    df.loc[len(df)] = [sid, action, now]
    save_data(df)

    if action == "簽退":
        total_hours = calculate_today_total_hours(sid, now)
        return now, total_hours, None

    return now, None, None


def month_range(year: int, month: int) -> Tuple[datetime, datetime]:
    start = datetime(year, month, 1)
    end = datetime(year + (1 if month == 12 else 0), 1 if month == 12 else month + 1, 1)
    return start, end


def iterate_months(start: datetime, end: datetime):
    y, m = start.year, start.month
    while True:
        cur_start, _ = month_range(y, m)
        if cur_start >= end:
            break
        yield y, m
        if m == 12:
            y, m = y + 1, 1
        else:
            m += 1


def compute_hours_in_range(start_dt: datetime, end_dt: datetime):
    df = load_data()
    if df.empty:
        return {}, []
    df = df[(df["時間"] >= start_dt) & (df["時間"] < end_dt)].copy()
    df = df.sort_values(["學號", "時間"])
    hours_by_sid_month = defaultdict(float)
    missing = []

    for sid, g in df.groupby("學號"):
        stack_by_day = defaultdict(list)
        for _, row in g.iterrows():
            t = row["時間"]
            day = t.date()
            action = row["簽到類型"]
            if action == "簽到":
                stack_by_day[day].append(t)
            elif action == "簽退":
                if stack_by_day[day]:
                    in_time = stack_by_day[day].pop(0)
                    if in_time.date() != t.date():
                        missing.append((sid, "跨日配對錯誤", t))
                        continue
                    dur = max((t - in_time).total_seconds() / 3600.0, 0)
                    ym = t.strftime("%Y-%m")
                    hours_by_sid_month[(sid, ym)] += dur
                else:
                    missing.append((sid, "簽退無對應簽到", t))
        for _, lst in stack_by_day.items():
            for t_in in lst:
                missing.append((sid, "簽到無對應簽退", t_in))
    return hours_by_sid_month, missing


def export_interval_summary(start_dt: datetime, end_dt: datetime, file_basename: str) -> str:
    ensure_openpyxl()
    hours_by_sid_month, missing = compute_hours_in_range(start_dt, end_dt)
    months = [f"{y:04d}-{m:02d}" for (y, m) in iterate_months(start_dt, end_dt)]
    n_months = len(months)

    users_df = load_users()
    user_sids = list(users_df["學號"]) if not users_df.empty else []

    rows = []
    for sid in user_sids:
        worked_total = sum(float(hours_by_sid_month.get((sid, ym), 0.0)) for ym in months)
        should_total = REQUIRED_HOURS_PER_MONTH * n_months
        net = worked_total - should_total
        rows.append(
            {
                "學號": sid,
                "區間總出勤時數": round(worked_total, 2),
                "區間應到職時數": round(should_total, 2),
                "區間淨時數": round(net, 2),
                "狀態": "多做" if net > 0 else ("已欠" if net < 0 else "剛好"),
            }
        )

    summary_df = pd.DataFrame(rows).sort_values("學號") if rows else pd.DataFrame(
        columns=["學號", "區間總出勤時數", "區間應到職時數", "區間淨時數", "狀態"]
    )

    out_summary = os.path.join(EXPORT_DIR, f"{file_basename}.xlsx")
    with pd.ExcelWriter(out_summary) as writer:
        summary_df.to_excel(writer, index=False, sheet_name="summary")
        if missing:
            pd.DataFrame(missing, columns=["學號", "問題類型", "時間"]).to_excel(
                writer, index=False, sheet_name="missing"
            )
    return out_summary


def export_monthly_attendance_log_file(year: int, month: int) -> str:
    ensure_openpyxl()
    start_dt, end_dt = month_range(year, month)
    df = load_data()
    df = df[(df["時間"] >= start_dt) & (df["時間"] < end_dt)].copy()
    df = df.sort_values(["學號", "時間"])

    users = load_users()
    name_map = {}
    if not users.empty and {"學號", "姓名"}.issubset(users.columns):
        name_map = dict(zip(users["學號"].astype(str), users["姓名"].astype(str)))

    rows = []
    for sid, g in df.groupby("學號"):
        stack_by_day = defaultdict(list)
        for _, row in g.iterrows():
            t = pd.to_datetime(row["時間"])
            day = t.date()
            action = row["簽到類型"]
            if action == "簽到":
                stack_by_day[day].append(t)
            elif action == "簽退":
                if stack_by_day[day]:
                    in_time = stack_by_day[day].pop(0)
                    dur = max((t - in_time).total_seconds() / 3600.0, 0.0)
                    rows.append(
                        {
                            "學號": sid,
                            "姓名": name_map.get(str(sid), ""),
                            "日期": day.strftime("%Y-%m-%d"),
                            "簽到時間": in_time.strftime("%H:%M:%S"),
                            "簽退時間": t.strftime("%H:%M:%S"),
                            "時數": round(dur, 2),
                            "備註": "",
                        }
                    )
                else:
                    rows.append(
                        {
                            "學號": sid,
                            "姓名": name_map.get(str(sid), ""),
                            "日期": day.strftime("%Y-%m-%d"),
                            "簽到時間": "",
                            "簽退時間": t.strftime("%H:%M:%S"),
                            "時數": "",
                            "備註": "簽退無對應簽到",
                        }
                    )
        for dday, lst in stack_by_day.items():
            for t_in in lst:
                rows.append(
                    {
                        "學號": sid,
                        "姓名": name_map.get(str(sid), ""),
                        "日期": dday.strftime("%Y-%m-%d"),
                        "簽到時間": t_in.strftime("%H:%M:%S"),
                        "簽退時間": "",
                        "時數": "",
                        "備註": "簽到無對應簽退",
                    }
                )

    out_df = pd.DataFrame(rows).sort_values(["學號", "日期", "簽到時間"]) if rows else pd.DataFrame(
        columns=["學號", "姓名", "日期", "簽到時間", "簽退時間", "時數", "備註"]
    )
    out_name = os.path.join(EXPORT_DIR, f"{year:04d}{month:02d}_attendance_log.xlsx")
    out_df.to_excel(out_name, index=False)
    return out_name


def export_selected_users_file(sids: List[str], start_dt: datetime, end_dt: datetime, range_tuple) -> str:
    ensure_openpyxl()
    sy, sm, ey, em = range_tuple
    hours_by_sid_month, missing_all = compute_hours_in_range(start_dt, end_dt)
    months = [f"{y:04d}-{m:02d}" for (y, m) in iterate_months(start_dt, end_dt)]

    rows = []
    for sid in sids:
        sum_work = 0.0
        for ym in months:
            worked = float(hours_by_sid_month.get((sid, ym), 0.0))
            owed = max(REQUIRED_HOURS_PER_MONTH - worked, 0.0)
            extra = max(worked - REQUIRED_HOURS_PER_MONTH, 0.0)
            sum_work += worked
            rows.append(
                {
                    "學號": sid,
                    "月份": ym,
                    "出勤時數": round(worked, 2),
                    "應到職時數": REQUIRED_HOURS_PER_MONTH,
                    "已欠時數": round(owed, 2),
                    "多時數": round(extra, 2),
                }
            )
        rows.append(
            {
                "學號": "",
                "月份": "總計",
                "出勤時數": round(sum_work, 2),
                "應到職時數": len(months) * REQUIRED_HOURS_PER_MONTH,
                "已欠時數": round(max(len(months) * REQUIRED_HOURS_PER_MONTH - sum_work, 0.0), 2),
                "多時數": round(max(sum_work - len(months) * REQUIRED_HOURS_PER_MONTH, 0.0), 2),
            }
        )

    by_month_df = pd.DataFrame(rows)
    n_months = len(months)
    sum_rows = []
    for sid in sids:
        worked_total = sum(float(hours_by_sid_month.get((sid, ym), 0.0)) for ym in months)
        should_total = REQUIRED_HOURS_PER_MONTH * n_months
        net = worked_total - should_total
        sum_rows.append(
            {
                "學號": sid,
                "區間總出勤時數": round(worked_total, 2),
                "區間應到職時數": round(should_total, 2),
                "區間淨時數": round(net, 2),
                "狀態": "多做" if net > 0 else ("已欠" if net < 0 else "剛好"),
            }
        )
    summary_df = pd.DataFrame(sum_rows)
    missing = [m for m in missing_all if m[0] in sids]

    out_summary = os.path.join(EXPORT_DIR, f"{sy:04d}{sm:02d}-{ey:04d}{em:02d}_selected_{len(sids)}users.xlsx")
    with pd.ExcelWriter(out_summary) as writer:
        if not by_month_df.empty:
            by_month_df.to_excel(writer, index=False, sheet_name="by_month")
        if not summary_df.empty:
            summary_df.to_excel(writer, index=False, sheet_name="summary")
        if missing:
            pd.DataFrame(missing, columns=["學號", "問題類型", "時間"]).to_excel(
                writer, index=False, sheet_name="missing"
            )
    return out_summary


# ===================== UI / Template =====================
BASE_HTML = """
<!doctype html>
<html lang="zh-Hant">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{{ title }}</title>
  <style>
    :root {
      --primary: #4f46e5;
      --primary-2: #7c3aed;
      --bg: #f4f7fb;
      --bg-soft: #eef2ff;
      --card: rgba(255,255,255,.92);
      --text: #18212f;
      --muted: #5f6b7a;
      --line: #d9e1ec;
      --success-bg: #e9f9ee;
      --success-text: #137333;
      --warning-bg: #fff8db;
      --warning-text: #8a6700;
      --danger-bg: #ffe9e7;
      --danger-text: #b3261e;
      --shadow: 0 18px 45px rgba(79,70,229,.10);
      --radius: 20px;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: Arial, "Noto Sans TC", sans-serif;
      color: var(--text);
      background:
        radial-gradient(circle at top left, rgba(124,58,237,.16), transparent 28%),
        radial-gradient(circle at top right, rgba(79,70,229,.14), transparent 24%),
        linear-gradient(180deg, #f8fbff 0%, var(--bg) 100%);
    }
    .wrap { max-width: 1180px; margin: 0 auto; padding: 28px 18px 40px; }
    .hero {
      background: linear-gradient(135deg, rgba(79,70,229,.96), rgba(124,58,237,.92));
      color: #fff; border-radius: 28px; padding: 28px; box-shadow: var(--shadow); margin-bottom: 22px;
    }
    .hero h1 { margin: 0 0 8px; font-size: 30px; }
    .hero p { margin: 0; opacity: .92; }
    .nav { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 18px; }
    .nav a {
      text-decoration: none; color: #fff; padding: 10px 14px; border-radius: 999px;
      background: rgba(255,255,255,.16); border: 1px solid rgba(255,255,255,.18);
      backdrop-filter: blur(8px); font-size: 14px; font-weight: 700;
    }
    .nav a:hover { background: rgba(255,255,255,.24); }
    .stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 14px; margin: 18px 0 22px; }
    .stat {
      background: var(--card); border: 1px solid rgba(255,255,255,.65); border-radius: 18px;
      box-shadow: var(--shadow); padding: 18px;
    }
    .stat .k { color: var(--muted); font-size: 13px; margin-bottom: 6px; }
    .stat .v { font-size: 28px; font-weight: 800; }
    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 18px; }
    .card {
      background: var(--card); border: 1px solid rgba(255,255,255,.7); border-radius: var(--radius);
      padding: 22px; box-shadow: var(--shadow); backdrop-filter: blur(10px);
    }
    .card h2, .card h3 { margin-top: 0; margin-bottom: 10px; }
    .muted { color: var(--muted); }
    .flash { padding: 14px 16px; border-radius: 16px; margin-bottom: 16px; font-weight: 700; border: 1px solid transparent; }
    .flash.success { background: var(--success-bg); color: var(--success-text); }
    .flash.warning { background: var(--warning-bg); color: var(--warning-text); }
    .flash.danger { background: var(--danger-bg); color: var(--danger-text); }
    label { display:block; font-weight: 800; margin: 12px 0 7px; }
    input, select, button, textarea {
      width: 100%; padding: 13px 14px; font-size: 15px; border-radius: 14px;
      border: 1px solid var(--line); background: #fff; outline: none;
    }
    input:focus, select:focus, textarea:focus { border-color: var(--primary); box-shadow: 0 0 0 4px rgba(79,70,229,.12); }
    button {
      background: linear-gradient(135deg, var(--primary), var(--primary-2));
      color: #fff; border: none; cursor: pointer; font-weight: 800; letter-spacing: .2px;
      box-shadow: 0 12px 24px rgba(79,70,229,.18);
    }
    button:hover { transform: translateY(-1px); }
    button.secondary { background: linear-gradient(135deg, #475569, #64748b); }
    .row { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
    .cta-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; }
    .cta {
      display: block; text-decoration: none; color: inherit; background: linear-gradient(180deg, #fff, #f9fbff);
      border: 1px solid var(--line); border-radius: 18px; padding: 20px; box-shadow: var(--shadow);
    }
    .cta .big { font-size: 22px; font-weight: 800; margin-bottom: 6px; }
    .pill { display: inline-block; padding: 6px 10px; border-radius: 999px; font-size: 12px; font-weight: 800; }
    .pill.in { background: #e8f7ee; color: #137333; }
    .pill.out { background: #eef2ff; color: #4338ca; }
    .pill.warn { background: #fff4d6; color: #8a6700; }
    table { width: 100%; border-collapse: collapse; font-size: 14px; overflow: hidden; }
    th, td { border-bottom: 1px solid #e8edf5; padding: 10px 8px; text-align: left; vertical-align: top; }
    th { background: #f7f9fc; position: sticky; top: 0; }
    tr:hover td { background: #fafcff; }
    .mono { font-family: Consolas, monospace; }
    .small { font-size: 13px; }
    .center { text-align: center; }
    .page-note { margin-top: 12px; color: var(--muted); font-size: 13px; }
    @media (max-width: 640px) {
      .row { grid-template-columns: 1fr; }
      .wrap { padding: 14px; }
      .hero { padding: 22px 18px; border-radius: 22px; }
      .hero h1 { font-size: 24px; }
    }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hero">
      <h1>{{ title }}</h1>
      <p>{{ subtitle or "" }}</p>
      <div class="nav">
        <a href="{{ url_for('home') }}">首頁</a>
        {% if show_admin_menu %}
          <a href="{{ url_for('admin_page') }}">管理紀錄</a>
          <a href="{{ url_for('current_staff_page') }}">目前員工</a>
          <a href="{{ url_for('employee_list_page') }}">查看員工</a>
          <a href="{{ url_for('manual_page') }}">補登</a>
          <a href="{{ url_for('report_page') }}">匯出報表</a>
          <a href="{{ url_for('admin_logout') }}">登出</a>
        {% else %}
          <a href="{{ url_for('checkin') }}">打卡</a>
          <a href="{{ url_for('register_user_page') }}">註冊學號</a>
        {% endif %}
      </div>
    </div>
    {% with messages = get_flashed_messages(with_categories=true) %}
      {% if messages %}
        {% for category, message in messages %}
          <div class="flash {{ category }}">{{ message|safe }}</div>
        {% endfor %}
      {% endif %}
    {% endwith %}
    {{ body|safe }}
  </div>
</body>
</html>
"""

def render_page(title: str, body: str, subtitle: str = "", **kwargs):
    return render_template_string(BASE_HTML, title=title, body=body, subtitle=subtitle, **kwargs)


# ===================== Routes =====================
@app.route("/")
def home():
    users = load_users()
    inside, outside = get_today_staff_status()
    total_users = 0 if users.empty else len(users)
    today_total = len(inside) + len(outside)
    if is_admin():
        body = f"""
        <div class="cta-grid">
          <a class="cta" href="/admin"><div class="big">查看管理紀錄</div><div class="muted">瀏覽最新 500 筆簽到退紀錄</div></a>
          <a class="cta" href="/current-staff"><div class="big">查看目前員工</div><div class="muted">即時掌握今天誰還在場、誰已簽退</div></a>
          <a class="cta" href="/manual"><div class="big">補登</div><div class="muted">由管理者補登簽到與簽退紀錄</div></a>
          <a class="cta" href="/report"><div class="big">匯出報表</div><div class="muted">下載月報、區間報表與指定員工報表</div></a>
          <a class="cta" href="/admin-logout"><div class="big">登出管理員</div><div class="muted">返回一般使用者模式</div></a>
        </div>
        """
    else:
        body = f"""
        <div class="cta-grid">
          <a class="cta" href="/checkin"><div class="big">開始打卡</div></a>
          <a class="cta" href="/register"><div class="big">註冊學號</div></a>
        </div>
        """
    return render_page("簽到退系統", body, subtitle="", show_admin_menu=is_admin())
@app.route("/checkin", methods=["GET", "POST"])
def checkin():
    if request.method == "POST":
        raw_input = request.form.get("identity", "")
        sid = raw_input.strip().upper()

        if not re.match(r"^[A-Z][0-9]{8}$", sid):
            flash("請輸入學號（A+8位數）", "danger")
            return redirect(url_for("checkin"))

        if not check_user(sid):
            name = request.form.get("new_name", "").strip()
            if not name:
                flash(f"學號 {sid} 不在使用者清單中。若要新增，請連同姓名一起送出。", "warning")
                return redirect(url_for("checkin"))
            add_user(sid, name)
            flash(f"已新增使用者：{sid} / {name}", "success")

        now = datetime.now()
        action = infer_next_action(sid, now)
        t, total_hours, log_err = add_log(sid, action)
        if log_err:
            flash(log_err, "danger")
            return redirect(url_for("checkin"))

        if total_hours is not None and action == "簽退":
            flash(f"{sid} 已{action} {t.strftime('%H:%M:%S')}｜今日累計 {total_hours} 小時", "success")
        else:
            flash(f"{sid} 已{action} {t.strftime('%H:%M:%S')}", "success")
        return redirect(url_for("checkin"))

    body = """
    <div class="grid">
      <div class="card">
        <h2>快速打卡</h2>
        <form method="post">
          <label>學號</label>
          <input name="identity" placeholder="例如 A12345678" autofocus required>
          <label>姓名（第一次使用才需要）</label>
          <input name="new_name" placeholder="新使用者填寫">
          <div style="height:12px"></div>
          <button type="submit">立即打卡</button>
        </form>
      </div>
      <div class="card">
        <h2>使用說明</h2>
        <div class="page-note">1. 已存在的學號可直接打卡。</div>
        <div class="page-note">2. 新使用者可直接在這頁補姓名，系統會自動建立。</div>
        <div class="page-note">3. 管理者可到「目前員工」查看今天在場狀態。</div>
      </div>
    </div>
    """
    return render_page("打卡頁", body, subtitle="", show_admin_menu=is_admin())


@app.route("/register", methods=["GET", "POST"])
def register_user_page():
    if request.method == "POST":
        sid = request.form.get("sid", "").strip().upper()
        name = request.form.get("name", "").strip()

        # 檢查學號格式
        if not re.match(r"^[A-Z][0-9]{8}$", sid):
            flash("學號格式需為 A 開頭 + 8 位數字", "danger")
            return redirect(url_for("register_user_page"))

        if not name:
            flash("請輸入姓名", "danger")
            return redirect(url_for("register_user_page"))

        users = load_users()

        if (users["學號"] == sid).any():
            flash("此學號已存在", "warning")
        else:
            users.loc[len(users)] = [sid, name, REQUIRED_HOURS_PER_MONTH]
            save_users(users)
            flash(f"已新增：{sid} / {name}", "success")

        return redirect(url_for("register_user_page"))

    users = load_users()

    rows = "".join(
        f"<tr><td>{r['學號']}</td><td>{r['姓名']}</td></tr>"
        for _, r in users.iterrows()
    ) or '<tr><td colspan="2">尚無資料</td></tr>'

    body = f"""
    <div class="grid">
      <div class="card">
        <h2>註冊學號</h2>
        <form method="post">
          <label>學號</label>
          <input name="sid" placeholder="例如 A12345678" required>

          <label>姓名</label>
          <input name="name" placeholder="例如 王小明" required>

          <div style="height:12px"></div>
          <button type="submit">新增</button>
        </form>
      </div>
    </div>
    """

    return render_page("註冊學號", body, subtitle="", show_admin_menu=is_admin())

@app.route("/manual", methods=["GET", "POST"])
def manual_page():
    if not is_admin():
        flash("補登功能僅限管理者使用", "warning")
        return redirect(url_for("home"))

    if request.method == "POST":
        sid = request.form.get("sid", "").strip().upper()
        date_str = request.form.get("date", "").strip()
        start_str = request.form.get("start", "").strip()
        end_str = request.form.get("end", "").strip()
        name = request.form.get("name", "").strip()

        if not re.match(r"^[A-Z][0-9]{8}$", sid):
            flash("學號格式錯誤，需為 A 開頭 + 8 位數字。", "danger")
            return redirect(url_for("manual_page"))
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
            flash("日期格式需為 YYYY-MM-DD。", "danger")
            return redirect(url_for("manual_page"))
        if not re.match(r"^\d{1,2}:\d{2}$", start_str):
            flash("起始時間格式需為 HH:MM。", "danger")
            return redirect(url_for("manual_page"))
        if not re.match(r"^\d{1,2}:\d{2}$", end_str):
            flash("結束時間格式需為 HH:MM。", "danger")
            return redirect(url_for("manual_page"))

        try:
            date_obj = datetime.strptime(date_str, "%Y-%m-%d").date()
            start_time = datetime.strptime(start_str, "%H:%M").time()
            end_time = datetime.strptime(end_str, "%H:%M").time()
        except ValueError:
            flash("日期或時間格式錯誤。", "danger")
            return redirect(url_for("manual_page"))

        dt_in = datetime.combine(date_obj, start_time)
        dt_out = datetime.combine(date_obj, end_time)
        if dt_out <= dt_in:
            flash("結束時間需晚於起始時間。", "danger")
            return redirect(url_for("manual_page"))

        if not check_user(sid):
            if not name:
                flash(f"學號 {sid} 不存在，請一併填寫姓名。", "warning")
                return redirect(url_for("manual_page"))
            add_user(sid, name)

        df = load_data()
        new_rows = pd.DataFrame([[sid, "簽到", dt_in], [sid, "簽退", dt_out]], columns=["學號", "簽到類型", "時間"])
        df = pd.concat([df, new_rows], ignore_index=True)
        df["時間"] = pd.to_datetime(df["時間"], errors="coerce")
        df = df.dropna(subset=["時間"]).sort_values("時間").reset_index(drop=True)
        save_data(df)
        save_manual_log(sid, "簽到(補)", dt_in)
        save_manual_log(sid, "簽退(補)", dt_out)

        flash(f"已補登 {sid}｜{date_str} {start_str} ~ {end_str}", "success")
        return redirect(url_for("manual_page"))

    today = date.today().strftime("%Y-%m-%d")
    body = f"""
    <div class="card">
      <h2>補登</h2>
      <form method="post">
        <div class="row">
          <div>
            <label>學號</label>
            <input name="sid" placeholder="例如 A12345678" required>
          </div>
          <div>
            <label>姓名（若為新使用者）</label>
            <input name="name" placeholder="新使用者才需要填">
          </div>
        </div>
        <div class="row">
          <div>
            <label>日期</label>
            <input type="date" name="date" value="{today}" required>
          </div>
          <div></div>
        </div>
        <div class="row">
          <div>
            <label>起始時間</label>
            <input type="time" name="start" value="09:00" required>
          </div>
          <div>
            <label>結束時間</label>
            <input type="time" name="end" value="17:00" required>
          </div>
        </div>
        <div style="height:12px"></div>
        <button type="submit">寫入補登</button>
      </form>
    </div>
    """
    return render_page("補登", body, subtitle="", show_admin_menu=is_admin())


@app.route("/admin")
def admin_page():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))

    df = load_data().sort_values("時間", ascending=False)
    users = load_users()
    name_map = {}
    if not users.empty and {"學號", "姓名"}.issubset(users.columns):
        name_map = dict(zip(users["學號"].astype(str), users["姓名"].astype(str)))

    rows = "".join(
        f"<tr><td>{r['學號']}</td><td>{name_map.get(str(r['學號']), '-')}</td><td>{r['簽到類型']}</td><td>{pd.to_datetime(r['時間']).strftime('%Y-%m-%d %H:%M:%S')}</td></tr>"
        for _, r in df.head(500).iterrows()
    ) or '<tr><td colspan="4" class="muted">尚無紀錄</td></tr>'

    body = f"""
    <div class="card">
      <h2>管理員紀錄檢視</h2>
      <p class="muted">以下顯示最新 500 筆紀錄，已包含學生姓名欄位。</p>
      <div style="overflow:auto; max-height:650px;">
        <table>
          <thead><tr><th>學號</th><th>姓名</th><th>簽到類型</th><th>時間</th></tr></thead>
          <tbody>{rows}</tbody>
        </table>
      </div>
    </div>
    """
    return render_page("管理員紀錄檢視", body, subtitle="可搭配目前員工頁一起查看即時狀態", show_admin_menu=is_admin())


@app.route("/current-staff")
def current_staff_page():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))

    inside, outside = get_today_staff_status()
    in_rows = "".join(
        f"<tr><td>{r['學號']}</td><td>{r['姓名'] or '-'}</td><td><span class='pill in'>在場中</span></td><td>{r['最後時間'].strftime('%H:%M:%S')}</td><td>{r['今日累計']}</td><td>{r['在場時長']}</td></tr>"
        for r in inside
    ) or '<tr><td colspan="6" class="muted center">目前沒有在場員工</td></tr>'
    out_rows = "".join(
        f"<tr><td>{r['學號']}</td><td>{r['姓名'] or '-'}</td><td><span class='pill out'>已離場</span></td><td>{r['最後時間'].strftime('%H:%M:%S')}</td><td>{r['今日累計']}</td><td>-</td></tr>"
        for r in outside
    ) or '<tr><td colspan="6" class="muted center">今天尚無離場紀錄</td></tr>'

    body = f"""
    <div class="stats">
      <div class="stat"><div class="k">目前在場</div><div class="v">{len(inside)}</div></div>
      <div class="stat"><div class="k">今日已離場</div><div class="v">{len(outside)}</div></div>
      <div class="stat"><div class="k">今日總出勤人數</div><div class="v">{len(inside)+len(outside)}</div></div>
    </div>
    <div class="grid">
      <div class="card">
        <h2>目前在場員工</h2>
        <p class="muted">依最後簽到時間排序。</p>
        <div style="overflow:auto; max-height:500px;">
          <table>
            <thead><tr><th>學號</th><th>姓名</th><th>狀態</th><th>最後時間</th><th>今日累計(小時)</th><th>本次在場(小時)</th></tr></thead>
            <tbody>{in_rows}</tbody>
          </table>
        </div>
      </div>
      <div class="card">
        <h2>今日已離場員工</h2>
        <p class="muted">依最後簽退時間排序。</p>
        <div style="overflow:auto; max-height:500px;">
          <table>
            <thead><tr><th>學號</th><th>姓名</th><th>狀態</th><th>最後時間</th><th>今日累計(小時)</th><th>本次在場(小時)</th></tr></thead>
            <tbody>{out_rows}</tbody>
          </table>
        </div>
      </div>
    </div>
    """
    return render_page("目前員工狀態", body, subtitle="即時查看今天哪些員工還在場", show_admin_menu=True)


@app.route("/employees")
def employee_list_page():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))

    users = load_users().copy()
    now = datetime.now()
    rows_html = []
    for _, row in users.sort_values(["學號"]).iterrows():
        sid = str(row["學號"])
        name = str(row.get("姓名", "") or "-")
        stats = compute_employee_month_stats(sid, now.year, now.month)
        rows_html.append(
            f"<tr>"
            f"<td>{sid}</td>"
            f"<td>{name}</td>"
            f"<td>{stats['worked']}</td>"
            f"<td>{stats['required']}</td>"
            f"<td>{stats['owed']}</td>"
            f"<td>{stats['extra']}</td>"
            f"<td><a href='/employees/{sid}'><button type='button'>查看</button></a></td>"
            f"</tr>"
        )
    rows = "".join(rows_html) or '<tr><td colspan="7" class="muted center">尚無員工資料</td></tr>'

    body = f"""
    <div class="card">
      <h2>查看員工</h2>
      <p class="muted">可點進個別員工頁面，查看本月時數與修改每月應到時數。</p>
      <div style="overflow:auto; max-height:700px;">
        <table>
          <thead><tr><th>學號</th><th>姓名</th><th>本月已到</th><th>每月應到</th><th>本月已欠</th><th>本月多做</th><th>操作</th></tr></thead>
          <tbody>{rows}</tbody>
        </table>
      </div>
    </div>
    """
    return render_page("查看員工", body, subtitle="管理者可查看個人時數與調整每月應到時數", show_admin_menu=True)


@app.route("/employees/<sid>", methods=["GET", "POST"])
def employee_detail_page(sid: str):
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))

    sid = sid.strip().upper()
    users = load_users()
    row = users[users["學號"].astype(str) == sid]
    if row.empty:
        flash("查無此員工", "danger")
        return redirect(url_for("employee_list_page"))

    if request.method == "POST":
        monthly_required_hours = request.form.get("monthly_required_hours", "").strip()
        try:
            value = float(monthly_required_hours)
            if value <= 0:
                raise ValueError
        except ValueError:
            flash("每月應到時數需為大於 0 的數字", "danger")
            return redirect(url_for("employee_detail_page", sid=sid))

        update_user_required_hours(sid, value)
        flash(f"{sid} 的每月應到時數已更新為 {value} 小時", "success")
        return redirect(url_for("employee_detail_page", sid=sid))

    employee = row.iloc[0]
    name = str(employee.get("姓名", "") or "-")
    now = datetime.now()
    month_stats = compute_employee_month_stats(sid, now.year, now.month)
    recent_rows = compute_employee_recent_months(sid, count=6)
    recent_html = "".join(
        f"<tr><td>{r['月份']}</td><td>{r['已到時數']}</td><td>{r['應到時數']}</td><td>{r['已欠時數']}</td><td>{r['多做時數']}</td><td>{r['淨時數']}</td></tr>"
        for r in recent_rows
    )

    body = f"""
    <div class="stats">
      <div class="stat"><div class="k">員工</div><div class="v" style="font-size:22px;">{sid}</div><div class="muted">{name}</div></div>
      <div class="stat"><div class="k">本月已到時數</div><div class="v">{month_stats['worked']}</div></div>
      <div class="stat"><div class="k">本月已欠時數</div><div class="v">{month_stats['owed']}</div></div>
      <div class="stat"><div class="k">本月多做時數</div><div class="v">{month_stats['extra']}</div></div>
    </div>
    <div class="grid">
      <div class="card">
        <h2>本月時數摘要</h2>
        <table>
          <tbody>
            <tr><th>月份</th><td>{now.year:04d}-{now.month:02d}</td></tr>
            <tr><th>已到時數</th><td>{month_stats['worked']}</td></tr>
            <tr><th>應到時數</th><td>{month_stats['required']}</td></tr>
            <tr><th>已欠時數</th><td>{month_stats['owed']}</td></tr>
            <tr><th>多做時數</th><td>{month_stats['extra']}</td></tr>
            <tr><th>淨時數</th><td>{month_stats['net']}</td></tr>
          </tbody>
        </table>
      </div>
      <div class="card">
        <h2>修改每月應到時數</h2>
        <form method="post">
          <label>每月應到時數</label>
          <input name="monthly_required_hours" type="number" min="0.1" step="0.1" value="{month_stats['required']}" required>
          <div style="height:12px"></div>
          <button type="submit">儲存設定</button>
        </form>
        <div class="page-note">此設定會作為該員工每個月份的應到時數基準。</div>
      </div>
    </div>
    <div class="card" style="margin-top:18px;">
      <h2>近六個月時數</h2>
      <div style="overflow:auto;">
        <table>
          <thead><tr><th>月份</th><th>已到時數</th><th>應到時數</th><th>已欠時數</th><th>多做時數</th><th>淨時數</th></tr></thead>
          <tbody>{recent_html}</tbody>
        </table>
      </div>
      <div style="margin-top:16px;">
        <a href="/employees"><button type="button" class="secondary">返回員工列表</button></a>
      </div>
    </div>
    """
    return render_page(f"員工資料｜{sid}", body, subtitle="查看本月時數與調整每月應到時數", show_admin_menu=True)


@app.route("/report", methods=["GET"])
def report_page():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))
    users_df = load_users()
    options = "".join(
        f'<option value="{sid}">{sid} {name}</option>'
        for sid, name in zip(users_df.get("學號", []), users_df.get("姓名", []))
    )
    body = f"""
    <div class="grid">
      <div class="card">
        <h2>匯出單月簽到退明細</h2>
        <form method="post" action="{url_for('export_monthly_log_route')}">
          <div class="row">
            <div>
              <label>年份</label>
              <input type="number" name="year" min="2000" max="2100" value="{datetime.now().year}" required>
            </div>
            <div>
              <label>月份</label>
              <input type="number" name="month" min="1" max="12" value="{datetime.now().month}" required>
            </div>
          </div>
          <div style="height:12px"></div>
          <button type="submit">下載單月簽到退明細</button>
        </form>
      </div>

      <div class="card">
        <h2>匯出自訂區間報表（淨時數）</h2>
        <form method="post" action="{url_for('export_custom_range_route')}">
          <div class="row">
            <div>
              <label>起始年份</label>
              <input type="number" name="sy" min="2000" max="2100" value="{datetime.now().year}" required>
            </div>
            <div>
              <label>起始月份</label>
              <input type="number" name="sm" min="1" max="12" value="{datetime.now().month}" required>
            </div>
          </div>
          <div class="row">
            <div>
              <label>結束年份</label>
              <input type="number" name="ey" min="2000" max="2100" value="{datetime.now().year}" required>
            </div>
            <div>
              <label>結束月份</label>
              <input type="number" name="em" min="1" max="12" value="{datetime.now().month}" required>
            </div>
          </div>
          <div style="height:12px"></div>
          <button type="submit">下載自訂區間報表</button>
        </form>
      </div>

      <div class="card" style="grid-column: 1 / -1;">
        <h2>匯出指定員工報表（多選）</h2>
        <form method="post" action="{url_for('export_selected_users_route')}">
          <label>選取員工（Ctrl / Command 可多選）</label>
          <select name="sids" multiple size="10">{options}</select>
          <div class="row">
            <div>
              <label>起始年份</label>
              <input type="number" name="sy" min="2000" max="2100" value="{datetime.now().year}" required>
            </div>
            <div>
              <label>起始月份</label>
              <input type="number" name="sm" min="1" max="12" value="{datetime.now().month}" required>
            </div>
          </div>
          <div class="row">
            <div>
              <label>結束年份</label>
              <input type="number" name="ey" min="2000" max="2100" value="{datetime.now().year}" required>
            </div>
            <div>
              <label>結束月份</label>
              <input type="number" name="em" min="1" max="12" value="{datetime.now().month}" required>
            </div>
          </div>
          <div style="height:12px"></div>
          <button type="submit">下載指定員工報表</button>
        </form>
      </div>
    </div>
    """
    return render_page("匯出報表", body, subtitle="支援月報、區間報表與指定員工下載", show_admin_menu=is_admin())


@app.route("/export/monthly-log", methods=["POST"])
def export_monthly_log_route():
    try:
        year = int(request.form.get("year", ""))
        month = int(request.form.get("month", ""))
        if not (2000 <= year <= 2100 and 1 <= month <= 12):
            raise ValueError
    except ValueError:
        flash("年份或月份格式錯誤。", "danger")
        return redirect(url_for("report_page"))

    file_path = export_monthly_attendance_log_file(year, month)
    return send_file(file_path, as_attachment=True)


@app.route("/export/custom-range", methods=["POST"])
def export_custom_range_route():
    try:
        sy = int(request.form.get("sy", ""))
        sm = int(request.form.get("sm", ""))
        ey = int(request.form.get("ey", ""))
        em = int(request.form.get("em", ""))
        start_dt, _ = month_range(sy, sm)
        _, end_dt_next = month_range(ey, em)
        if end_dt_next <= start_dt:
            raise ValueError
    except Exception:
        flash("自訂區間格式錯誤，請確認起訖年月。", "danger")
        return redirect(url_for("report_page"))

    file_basename = f"{sy:04d}{sm:02d}-{ey:04d}{em:02d}_attendance_summary"
    file_path = export_interval_summary(start_dt, end_dt_next, file_basename)
    return send_file(file_path, as_attachment=True)


@app.route("/export/selected-users", methods=["POST"])
def export_selected_users_route():
    try:
        sids = request.form.getlist("sids")
        if not sids:
            raise ValueError("未選取員工")
        sy = int(request.form.get("sy", ""))
        sm = int(request.form.get("sm", ""))
        ey = int(request.form.get("ey", ""))
        em = int(request.form.get("em", ""))
        start_dt, _ = month_range(sy, sm)
        _, end_dt = month_range(ey, em)
        if end_dt <= start_dt:
            raise ValueError("區間錯誤")
    except Exception:
        flash("指定員工報表參數錯誤。", "danger")
        return redirect(url_for("report_page"))

    file_path = export_selected_users_file(sids, start_dt, end_dt, (sy, sm, ey, em))
    return send_file(file_path, as_attachment=True)

@app.route("/admin-login", methods=["GET", "POST"])
def admin_login():
    if is_admin():
        body = """
        <div class="card" style="max-width:420px;margin:40px auto; text-align:center;">
          <h2>管理員已登入</h2>
          <div style="margin-top:20px;">
            <a href="/admin">
              <button type="button">前往管理頁面</button>
            </a>
          </div>
          <div style="margin-top:12px;">
            <a href="/admin-logout">
              <button type="button" class="secondary">登出</button>
            </a>
          </div>
        </div>
        """
        return render_page("管理員已登入", body, subtitle="可直接前往管理頁面", show_admin_menu=True)

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["is_admin"] = True
            flash("管理員登入成功", "success")
            return redirect(url_for("admin_page"))
        else:
            flash("帳號或密碼錯誤", "danger")
            return redirect(url_for("admin_login"))

    body = """
    <div class="card" style="max-width:420px;margin:40px auto;">
      <h2>管理員登入</h2>
      <form method="post">
        <label>帳號</label>
        <input name="username" required>

        <label>密碼</label>
        <input type="password" name="password" required>

        <div style="height:12px"></div>
        <button type="submit">登入</button>
      </form>
    </div>
    """
    return render_page("管理員登入", body, subtitle="登入後可查看管理紀錄、目前員工與報表", show_admin_menu=is_admin())
@app.route("/admin-logout")
def admin_logout():
    session.pop("is_admin", None)
    flash("已登出管理員模式", "success")
    return redirect(url_for("home"))
# ===================== 啟動 =====================
if __name__ == "__main__":
    touch_files()
    print(f"BASE_DIR = {BASE_DIR}")
    print(f"DATA_FILE = {DATA_FILE}")
    print(f"USER_FILE = {USER_FILE}")
    print(f"MANUAL_FILE = {MANUAL_FILE}")

    from waitress import serve
    print("Server running at http://0.0.0.0:5000")

    serve(app, host="0.0.0.0", port=5000)
