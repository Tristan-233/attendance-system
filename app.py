# -*- coding: utf-8 -*-
"""
Flask 版學生/員工簽到退系統

新增功能：
- 使用者密碼登入
- 使用者登入後可查看今日已值班時數、指定月份/區間時數
- 使用者忘記密碼時，由管理員重設密碼
- 忘記簽退防呆：
  1. 若使用者忘記簽退，系統會自動補上該日 22:00 的簽退紀錄
  2. 若使用者隔天才登入或打卡，系統會先自動補齊舊的未簽退紀錄
- 管理員補登、查看紀錄、查看員工、修改每月應到時數、匯出報表

安裝：
    pip install flask pandas openpyxl waitress

啟動：
    python attendance_system_clean_user.py

區網使用：
    http://主機IP:5000/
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
from datetime import datetime, date, time
import os
from collections import defaultdict
import re
import sys
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from werkzeug.security import generate_password_hash, check_password_hash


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

USER_COLUMNS = ["學號", "姓名", "每月應到時數", "密碼雜湊", "需重設密碼"]
ATTENDANCE_COLUMNS = ["學號", "簽到類型", "時間", "備註"]
AUTO_CHECKOUT_TIME = time(22, 0, 0)
AUTO_NOTE_PREFIX = "系統自動簽退"


# ===================== 檔案初始化 =====================
def ensure_openpyxl() -> None:
    try:
        import openpyxl  # noqa: F401
    except Exception as e:
        raise RuntimeError(f"缺少 openpyxl，請先執行：pip install openpyxl；詳細：{e}")


def touch_files() -> None:
    ensure_openpyxl()
    if not os.path.exists(DATA_FILE):
        pd.DataFrame(columns=ATTENDANCE_COLUMNS).to_excel(DATA_FILE, index=False)
    if not os.path.exists(USER_FILE):
        pd.DataFrame(columns=USER_COLUMNS).to_excel(USER_FILE, index=False)
    if not os.path.exists(MANUAL_FILE):
        pd.DataFrame(columns=["學號", "簽到類型", "時間", "備註"]).to_excel(MANUAL_FILE, index=False)


# ===================== I/O 工具 =====================
def load_data() -> pd.DataFrame:
    touch_files()
    df = pd.read_excel(DATA_FILE, dtype={"學號": str, "簽到類型": str, "備註": str})
    for col in ATTENDANCE_COLUMNS:
        if col not in df.columns:
            df[col] = "" if col != "時間" else pd.NaT
    df["學號"] = df["學號"].fillna("").astype(str).str.strip().str.upper()
    df["簽到類型"] = df["簽到類型"].fillna("").astype(str)
    df["備註"] = df["備註"].fillna("").astype(str)
    df["時間"] = pd.to_datetime(df["時間"], errors="coerce")
    df = df.dropna(subset=["時間"])
    return df[ATTENDANCE_COLUMNS]


def save_data(df: pd.DataFrame) -> None:
    ensure_openpyxl()
    save_df = df.copy()
    for col in ATTENDANCE_COLUMNS:
        if col not in save_df.columns:
            save_df[col] = "" if col != "時間" else pd.NaT
    save_df["學號"] = save_df["學號"].fillna("").astype(str).str.strip().str.upper()
    save_df["簽到類型"] = save_df["簽到類型"].fillna("").astype(str)
    save_df["備註"] = save_df["備註"].fillna("").astype(str)
    save_df["時間"] = pd.to_datetime(save_df["時間"], errors="coerce")
    save_df = save_df.dropna(subset=["時間"]).sort_values(["學號", "時間"]).reset_index(drop=True)
    save_df[ATTENDANCE_COLUMNS].to_excel(DATA_FILE, index=False)


def load_users() -> pd.DataFrame:
    touch_files()
    users = pd.read_excel(USER_FILE, dtype={"學號": str, "姓名": str, "密碼雜湊": str})

    for col in USER_COLUMNS:
        if col not in users.columns:
            if col == "每月應到時數":
                users[col] = REQUIRED_HOURS_PER_MONTH
            elif col == "需重設密碼":
                users[col] = False
            else:
                users[col] = ""

    users["學號"] = users["學號"].fillna("").astype(str).str.strip().str.upper()
    users["姓名"] = users["姓名"].fillna("").astype(str)
    users["每月應到時數"] = pd.to_numeric(users["每月應到時數"], errors="coerce").fillna(REQUIRED_HOURS_PER_MONTH)
    users["密碼雜湊"] = users["密碼雜湊"].fillna("").astype(str)
    users["需重設密碼"] = users["需重設密碼"].fillna(False).astype(bool)
    users = users[USER_COLUMNS]
    save_users(users)
    return users


def save_users(df: pd.DataFrame) -> None:
    ensure_openpyxl()
    save_df = df.copy()
    for col in USER_COLUMNS:
        if col not in save_df.columns:
            if col == "每月應到時數":
                save_df[col] = REQUIRED_HOURS_PER_MONTH
            elif col == "需重設密碼":
                save_df[col] = False
            else:
                save_df[col] = ""
    save_df = save_df[USER_COLUMNS]
    save_df.to_excel(USER_FILE, index=False)


def save_manual_log(sid: str, action: str, t: datetime, note: str = "") -> None:
    ensure_openpyxl()
    if os.path.exists(MANUAL_FILE):
        base = pd.read_excel(MANUAL_FILE)
    else:
        base = pd.DataFrame(columns=["學號", "簽到類型", "時間", "備註"])
    for col in ["學號", "簽到類型", "時間", "備註"]:
        if col not in base.columns:
            base[col] = ""
    base.loc[len(base)] = [sid, action, t, note]
    base.to_excel(MANUAL_FILE, index=False)


# ===================== 共用工具 =====================
def is_admin() -> bool:
    return bool(session.get("is_admin", False))


def current_user_sid() -> Optional[str]:
    sid = session.get("user_sid")
    return str(sid).upper() if sid else None


def is_user_logged_in() -> bool:
    return current_user_sid() is not None


def require_user_or_admin():
    if is_user_logged_in() or is_admin():
        return None
    flash("請先登入", "warning")
    return redirect(url_for("user_login"))


def valid_sid(sid: str) -> bool:
    return bool(re.match(r"^[A-Z][0-9]{8}$", sid or ""))


def check_user(sid: str) -> bool:
    users = load_users()
    return sid.upper() in users["學號"].astype(str).values


def get_user_row(sid: str) -> Optional[pd.Series]:
    users = load_users()
    row = users[users["學號"].astype(str) == str(sid).upper()]
    if row.empty:
        return None
    return row.iloc[0]


def get_user_name(sid: str) -> str:
    row = get_user_row(sid)
    if row is None:
        return ""
    return str(row.get("姓名", "") or "")


def add_user(sid: str, name: str, password: str = "123456", must_reset: bool = True) -> bool:
    sid = sid.strip().upper()
    name = name.strip()
    if not valid_sid(sid) or not name:
        return False
    users = load_users()
    if (users["學號"] == sid).any():
        return True
    users.loc[len(users)] = [
        sid,
        name,
        REQUIRED_HOURS_PER_MONTH,
        generate_password_hash(password),
        bool(must_reset),
    ]
    save_users(users)
    return True


def set_user_password(sid: str, new_password: str, must_reset: bool = False) -> bool:
    sid = sid.strip().upper()
    users = load_users()
    mask = users["學號"].astype(str) == sid
    if not mask.any():
        return False
    users.loc[mask, "密碼雜湊"] = generate_password_hash(new_password)
    users.loc[mask, "需重設密碼"] = bool(must_reset)
    save_users(users)
    return True


def verify_user_password(sid: str, password: str) -> bool:
    row = get_user_row(sid)
    if row is None:
        return False
    pw_hash = str(row.get("密碼雜湊", "") or "")
    if not pw_hash:
        return False
    return check_password_hash(pw_hash, password)


def get_user_required_hours(sid: str) -> float:
    row = get_user_row(sid)
    if row is None:
        return REQUIRED_HOURS_PER_MONTH
    value = pd.to_numeric(row.get("每月應到時數", REQUIRED_HOURS_PER_MONTH), errors="coerce")
    return round(float(value) if pd.notna(value) else REQUIRED_HOURS_PER_MONTH, 2)


def update_user_required_hours(sid: str, monthly_hours: float) -> bool:
    users = load_users()
    mask = users["學號"].astype(str) == str(sid).upper()
    if not mask.any():
        return False
    users.loc[mask, "每月應到時數"] = float(monthly_hours)
    save_users(users)
    return True


def month_range(year: int, month: int) -> Tuple[datetime, datetime]:
    start = datetime(year, month, 1)
    end = datetime(year + (1 if month == 12 else 0), 1 if month == 12 else month + 1, 1)
    return start, end


def parse_date_time(date_str: str, time_str: str) -> datetime:
    d = datetime.strptime(date_str, "%Y-%m-%d").date()
    tm = datetime.strptime(time_str, "%H:%M").time()
    return datetime.combine(d, tm)


def format_hours_minutes(hours: float) -> str:
    """
    將十進位小時轉成使用者較容易閱讀的「X 小時 Y 分鐘」格式。
    例如：1.5 -> 1 小時 30 分鐘；0.25 -> 15 分鐘。
    """
    try:
        total_minutes = int(round(float(hours) * 60))
    except (TypeError, ValueError):
        total_minutes = 0

    if total_minutes < 0:
        total_minutes = 0

    h = total_minutes // 60
    m = total_minutes % 60

    if h == 0:
        return f"{m} 分鐘"
    if m == 0:
        return f"{h} 小時"
    return f"{h} 小時 {m} 分鐘"


# ===================== 時數與防呆邏輯 =====================
def find_unpaired_signins(sid: Optional[str] = None, until: Optional[datetime] = None) -> List[Dict[str, object]]:
    df = load_data()
    if until is not None:
        df = df[df["時間"] <= until]
    if sid:
        df = df[df["學號"].astype(str) == sid.upper()]
    df = df.sort_values(["學號", "時間"])

    result: List[Dict[str, object]] = []
    for cur_sid, g in df.groupby("學號"):
        signins: List[datetime] = []
        used = set()
        for _, row in g.iterrows():
            t = pd.to_datetime(row["時間"])
            action = str(row["簽到類型"])
            if action == "簽到":
                signins.append(t.to_pydatetime() if hasattr(t, "to_pydatetime") else t)
            elif action == "簽退":
                for i, t_in in enumerate(signins):
                    if i not in used and t > t_in:
                        used.add(i)
                        break
        for i, t_in in enumerate(signins):
            if i not in used:
                result.append({
                    "學號": str(cur_sid),
                    "姓名": get_user_name(str(cur_sid)),
                    "簽到時間": t_in,
                    "距今小時": round((datetime.now() - t_in).total_seconds() / 3600.0, 2),
                })
    result.sort(key=lambda x: x["簽到時間"])
    return result


def auto_checkout_unclosed_records(now: Optional[datetime] = None) -> int:
    """
    自動處理忘記簽退：
    - 昨天或更早的未簽退紀錄：補該簽到日 22:00 簽退。
    - 今天的未簽退紀錄：若現在已經 22:00 之後，也補今天 22:00 簽退。
    回傳本次自動補簽退筆數。
    """
    now = now or datetime.now()
    unpaired = find_unpaired_signins()
    if not unpaired:
        return 0

    df = load_data()
    added = 0
    new_rows = []

    for item in unpaired:
        sid = str(item["學號"]).strip().upper()
        t_in = item["簽到時間"]
        if isinstance(t_in, pd.Timestamp):
            t_in = t_in.to_pydatetime()

        should_close = (t_in.date() < now.date()) or (t_in.date() == now.date() and now.time() >= AUTO_CHECKOUT_TIME)
        if not should_close:
            continue

        auto_out = datetime.combine(t_in.date(), AUTO_CHECKOUT_TIME)
        if auto_out <= t_in:
            auto_out = t_in + pd.Timedelta(minutes=1)
            if isinstance(auto_out, pd.Timestamp):
                auto_out = auto_out.to_pydatetime()

        note = f"{AUTO_NOTE_PREFIX}：忘記簽退，自動補為 {AUTO_CHECKOUT_TIME.strftime('%H:%M')}；對應簽到：{t_in.strftime('%Y-%m-%d %H:%M:%S')}"
        new_rows.append([sid, "簽退", auto_out, note])
        save_manual_log(sid, "簽退(系統自動)", auto_out, note)
        added += 1

    if new_rows:
        df = pd.concat([df, pd.DataFrame(new_rows, columns=ATTENDANCE_COLUMNS)], ignore_index=True)
        save_data(df)

    return added


def has_old_unclosed_signin(sid: str, now: Optional[datetime] = None) -> Optional[Dict[str, object]]:
    now = now or datetime.now()
    for item in find_unpaired_signins(sid):
        t_in = item["簽到時間"]
        if isinstance(t_in, pd.Timestamp):
            t_in = t_in.to_pydatetime()
        if t_in.date() < now.date():
            return item
    return None


def infer_next_action(sid: str, now: datetime) -> str:
    unpaired = find_unpaired_signins(sid)
    today_unpaired = [x for x in unpaired if x["簽到時間"].date() == now.date()]
    return "簽退" if today_unpaired else "簽到"


def add_log(sid: str, action: str) -> Tuple[Optional[datetime], Optional[float], Optional[str]]:
    now = datetime.now()

    auto_checkout_unclosed_records(now)

    unpaired = find_unpaired_signins(sid)
    today_unpaired = [x for x in unpaired if x["簽到時間"].date() == now.date()]

    if action == "簽到" and today_unpaired:
        return None, None, f"{sid} 今天已有未簽退的簽到，請先簽退。"

    if action == "簽退":
        if not today_unpaired:
            return None, None, f"{sid} 今天尚未簽到，無法簽退。"
        last_signin = today_unpaired[-1]["簽到時間"]
        minutes = int((now - last_signin).total_seconds() // 60)
        if minutes < 1:
            return None, None, "簽到後間隔過短，請稍後再簽退。"

    df = load_data()
    df.loc[len(df)] = [sid, action, now, ""]
    save_data(df)

    if action == "簽退":
        return now, calculate_today_total_hours(sid, now), None
    return now, None, None


def calculate_hours_for_day(sid: str, target_day: date, include_running: bool = False) -> float:
    df = load_data()
    day_records = df[(df["學號"].astype(str) == sid.upper()) & (df["時間"].dt.date == target_day)].sort_values("時間")
    total = 0.0
    stack: List[datetime] = []
    for _, row in day_records.iterrows():
        t = pd.to_datetime(row["時間"]).to_pydatetime()
        if row["簽到類型"] == "簽到":
            stack.append(t)
        elif row["簽到類型"] == "簽退" and stack:
            in_time = stack.pop(0)
            total += max((t - in_time).total_seconds() / 3600.0, 0.0)
    if include_running and stack and target_day == datetime.now().date():
        total += max((datetime.now() - stack[-1]).total_seconds() / 3600.0, 0.0)
    return round(total, 2)


def calculate_today_total_hours(sid: str, now: Optional[datetime] = None) -> float:
    now = now or datetime.now()
    return calculate_hours_for_day(sid, now.date(), include_running=False)


def compute_hours_in_range(start_dt: datetime, end_dt: datetime):
    df = load_data()
    if df.empty:
        return {}, []
    df = df[(df["時間"] >= start_dt) & (df["時間"] < end_dt)].copy().sort_values(["學號", "時間"])
    hours_by_sid_month = defaultdict(float)
    hours_by_sid_day = defaultdict(float)
    missing = []

    for sid, g in df.groupby("學號"):
        stack_by_day = defaultdict(list)
        for _, row in g.iterrows():
            t = pd.to_datetime(row["時間"]).to_pydatetime()
            day = t.date()
            action = row["簽到類型"]
            if action == "簽到":
                stack_by_day[day].append(t)
            elif action == "簽退":
                if stack_by_day[day]:
                    in_time = stack_by_day[day].pop(0)
                    dur = max((t - in_time).total_seconds() / 3600.0, 0.0)
                    ym = t.strftime("%Y-%m")
                    hours_by_sid_month[(sid, ym)] += dur
                    hours_by_sid_day[(sid, day.strftime("%Y-%m-%d"))] += dur
                else:
                    missing.append((sid, "簽退無對應簽到", t))
        for _, lst in stack_by_day.items():
            for t_in in lst:
                missing.append((sid, "簽到無對應簽退", t_in))
    return hours_by_sid_month, hours_by_sid_day, missing


def compute_employee_month_stats(sid: str, year: int, month: int) -> Dict[str, float]:
    start_dt, end_dt = month_range(year, month)
    hours_by_sid_month, _, _ = compute_hours_in_range(start_dt, end_dt)
    ym = f"{year:04d}-{month:02d}"
    worked = round(float(hours_by_sid_month.get((sid, ym), 0.0)), 2)
    required = round(get_user_required_hours(sid), 2)
    owed = round(max(required - worked, 0.0), 2)
    extra = round(max(worked - required, 0.0), 2)
    net = round(worked - required, 2)
    return {"worked": worked, "required": required, "owed": owed, "extra": extra, "net": net}


def compute_employee_range_stats(sid: str, start_dt: datetime, end_dt: datetime) -> Dict[str, float]:
    hours_by_sid_month, _, _ = compute_hours_in_range(start_dt, end_dt)
    months = []
    y, m = start_dt.year, start_dt.month
    while datetime(y, m, 1) < end_dt:
        months.append(f"{y:04d}-{m:02d}")
        if m == 12:
            y, m = y + 1, 1
        else:
            m += 1
    worked = round(sum(float(hours_by_sid_month.get((sid, ym), 0.0)) for ym in months), 2)
    required = round(get_user_required_hours(sid) * len(months), 2)
    return {
        "worked": worked,
        "required": required,
        "owed": round(max(required - worked, 0.0), 2),
        "extra": round(max(worked - required, 0.0), 2),
        "net": round(worked - required, 2),
    }


def get_today_staff_status(now: Optional[datetime] = None):
    now = now or datetime.now()
    users = load_users()
    name_map = dict(zip(users["學號"].astype(str), users["姓名"].astype(str))) if not users.empty else {}
    df = load_data()
    if df.empty:
        return [], []

    today_df = df[df["時間"].dt.date == now.date()].copy().sort_values(["學號", "時間"])
    if today_df.empty:
        return [], []

    inside, outside = [], []
    for sid, g in today_df.groupby("學號"):
        unpaired_today = [x for x in find_unpaired_signins(str(sid)) if x["簽到時間"].date() == now.date()]
        last_row = g.iloc[-1]
        record = {
            "學號": str(sid),
            "姓名": name_map.get(str(sid), ""),
            "最後動作": str(last_row["簽到類型"]),
            "最後時間": pd.to_datetime(last_row["時間"]).to_pydatetime(),
            "今日累計": calculate_today_total_hours(str(sid), now),
        }
        if unpaired_today:
            record["在場時長"] = round((now - unpaired_today[-1]["簽到時間"]).total_seconds() / 3600.0, 2)
            inside.append(record)
        else:
            outside.append(record)
    inside.sort(key=lambda x: x["最後時間"], reverse=True)
    outside.sort(key=lambda x: x["最後時間"], reverse=True)
    return inside, outside


# ===================== 匯出功能 =====================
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


def export_monthly_attendance_log_file(year: int, month: int) -> str:
    ensure_openpyxl()
    start_dt, end_dt = month_range(year, month)
    df = load_data()
    df = df[(df["時間"] >= start_dt) & (df["時間"] < end_dt)].copy().sort_values(["學號", "時間"])

    users = load_users()
    name_map = dict(zip(users["學號"].astype(str), users["姓名"].astype(str))) if not users.empty else {}
    rows = []
    for sid, g in df.groupby("學號"):
        stack_by_day = defaultdict(list)
        for _, row in g.iterrows():
            t = pd.to_datetime(row["時間"]).to_pydatetime()
            day = t.date()
            action = row["簽到類型"]
            if action == "簽到":
                stack_by_day[day].append(t)
            elif action == "簽退":
                if stack_by_day[day]:
                    in_time = stack_by_day[day].pop(0)
                    dur = max((t - in_time).total_seconds() / 3600.0, 0.0)
                    rows.append({"學號": sid, "姓名": name_map.get(str(sid), ""), "日期": day.strftime("%Y-%m-%d"), "簽到時間": in_time.strftime("%H:%M:%S"), "簽退時間": t.strftime("%H:%M:%S"), "時數": round(dur, 2), "備註": ""})
                else:
                    rows.append({"學號": sid, "姓名": name_map.get(str(sid), ""), "日期": day.strftime("%Y-%m-%d"), "簽到時間": "", "簽退時間": t.strftime("%H:%M:%S"), "時數": "", "備註": "簽退無對應簽到"})
        for dday, lst in stack_by_day.items():
            for t_in in lst:
                rows.append({"學號": sid, "姓名": name_map.get(str(sid), ""), "日期": dday.strftime("%Y-%m-%d"), "簽到時間": t_in.strftime("%H:%M:%S"), "簽退時間": "", "時數": "", "備註": "簽到無對應簽退"})

    out_df = pd.DataFrame(rows) if rows else pd.DataFrame(columns=["學號", "姓名", "日期", "簽到時間", "簽退時間", "時數", "備註"])
    out_name = os.path.join(EXPORT_DIR, f"{year:04d}{month:02d}_attendance_log.xlsx")
    out_df.to_excel(out_name, index=False)
    return out_name


def export_interval_summary(start_dt: datetime, end_dt: datetime, file_basename: str) -> str:
    ensure_openpyxl()
    hours_by_sid_month, _, missing = compute_hours_in_range(start_dt, end_dt)
    months = [f"{y:04d}-{m:02d}" for (y, m) in iterate_months(start_dt, end_dt)]
    users_df = load_users()
    rows = []
    for _, u in users_df.iterrows():
        sid = str(u["學號"])
        worked_total = sum(float(hours_by_sid_month.get((sid, ym), 0.0)) for ym in months)
        should_total = get_user_required_hours(sid) * len(months)
        net = worked_total - should_total
        rows.append({"學號": sid, "姓名": u.get("姓名", ""), "區間總出勤時數": round(worked_total, 2), "區間應到職時數": round(should_total, 2), "區間淨時數": round(net, 2), "狀態": "多做" if net > 0 else ("已欠" if net < 0 else "剛好")})
    out_summary = os.path.join(EXPORT_DIR, f"{file_basename}.xlsx")
    with pd.ExcelWriter(out_summary) as writer:
        pd.DataFrame(rows).to_excel(writer, index=False, sheet_name="summary")
        if missing:
            pd.DataFrame(missing, columns=["學號", "問題類型", "時間"]).to_excel(writer, index=False, sheet_name="missing")
    return out_summary


def export_selected_users_file(sids: List[str], start_dt: datetime, end_dt: datetime, range_tuple) -> str:
    ensure_openpyxl()
    sy, sm, ey, em = range_tuple
    hours_by_sid_month, _, missing_all = compute_hours_in_range(start_dt, end_dt)
    months = [f"{y:04d}-{m:02d}" for (y, m) in iterate_months(start_dt, end_dt)]
    rows, summary = [], []
    for sid in sids:
        sum_work = 0.0
        required_per_month = get_user_required_hours(sid)
        for ym in months:
            worked = float(hours_by_sid_month.get((sid, ym), 0.0))
            sum_work += worked
            rows.append({"學號": sid, "姓名": get_user_name(sid), "月份": ym, "出勤時數": round(worked, 2), "應到職時數": required_per_month, "已欠時數": round(max(required_per_month - worked, 0), 2), "多時數": round(max(worked - required_per_month, 0), 2)})
        should_total = required_per_month * len(months)
        net = sum_work - should_total
        summary.append({"學號": sid, "姓名": get_user_name(sid), "區間總出勤時數": round(sum_work, 2), "區間應到職時數": round(should_total, 2), "區間淨時數": round(net, 2), "狀態": "多做" if net > 0 else ("已欠" if net < 0 else "剛好")})
    missing = [m for m in missing_all if m[0] in sids]
    out_summary = os.path.join(EXPORT_DIR, f"{sy:04d}{sm:02d}-{ey:04d}{em:02d}_selected_{len(sids)}users.xlsx")
    with pd.ExcelWriter(out_summary) as writer:
        pd.DataFrame(rows).to_excel(writer, index=False, sheet_name="by_month")
        pd.DataFrame(summary).to_excel(writer, index=False, sheet_name="summary")
        if missing:
            pd.DataFrame(missing, columns=["學號", "問題類型", "時間"]).to_excel(writer, index=False, sheet_name="missing")
    return out_summary


# ===================== UI Template =====================
BASE_HTML = """
<!doctype html>
<html lang="zh-Hant">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{{ title }}</title>
  <style>
    :root {
      --primary:#1e40af;
      --primary-2:#2563eb;
      --primary-soft:#eff6ff;
      --accent:#0f172a;
      --bg:#f3f6fa;
      --surface:#ffffff;
      --surface-soft:#f8fafc;
      --surface-muted:#f1f5f9;
      --card:#ffffff;
      --text:#0f172a;
      --muted:#64748b;
      --muted-2:#94a3b8;
      --line:#dbe3ee;
      --line-soft:#edf2f7;
      --success-bg:#ecfdf5;
      --success-text:#047857;
      --warning-bg:#fffbeb;
      --warning-text:#b45309;
      --danger-bg:#fef2f2;
      --danger-text:#b91c1c;
      --shadow:0 20px 55px rgba(15,23,42,.10);
      --shadow-soft:0 10px 30px rgba(15,23,42,.07);
      --shadow-xs:0 1px 2px rgba(15,23,42,.06);
      --radius:20px;
      --radius-sm:14px;
    }

    * { box-sizing:border-box; }
    html { min-height:100%; scroll-behavior:smooth; }
    body {
      margin:0;
      font-family: Inter, Arial, "Noto Sans TC", "Microsoft JhengHei", sans-serif;
      color:var(--text);
      background:
        radial-gradient(circle at 8% -10%, rgba(37,99,235,.14), transparent 30%),
        radial-gradient(circle at 96% 0%, rgba(15,23,42,.10), transparent 28%),
        linear-gradient(180deg,#f8fafc 0%,#f3f6fa 48%,#eef3f8 100%);
      letter-spacing:.01em;
      -webkit-font-smoothing:antialiased;
      text-rendering:optimizeLegibility;
    }

    .wrap {
      max-width:1220px;
      margin:0 auto;
      padding:28px 22px 48px;
    }

    .hero {
      position:relative;
      overflow:visible;
      z-index:1000;
      color:#fff;
      border-radius:26px;
      padding:28px 30px;
      box-shadow:var(--shadow);
      margin-bottom:24px;
      border:1px solid rgba(255,255,255,.18);
      background:
        linear-gradient(135deg,rgba(15,23,42,.98) 0%,rgba(30,64,175,.96) 58%,rgba(37,99,235,.94) 100%);
      isolation:isolate;
    }


    .hero::before {
      content:"";
      position:absolute;
      inset:0;
      background:
        linear-gradient(90deg,rgba(255,255,255,.10) 0%,transparent 38%),
        radial-gradient(circle at 86% 20%,rgba(255,255,255,.18),transparent 25%);
      z-index:-1;
    }

    .hero::after {
      content:"";
      position:absolute;
      right:-90px;
      top:-120px;
      width:320px;
      height:320px;
      border-radius:50%;
      background:rgba(255,255,255,.10);
      border:1px solid rgba(255,255,255,.16);
      z-index:-1;
    }

    .hero h1 {
      margin:0 0 8px;
      font-size:31px;
      font-weight:900;
      letter-spacing:.02em;
      line-height:1.2;
    }

    .hero p {
      margin:0;
      opacity:.86;
      font-size:14px;
      line-height:1.7;
    }


    .hero-topline {
      position:relative;
      display:flex;
      align-items:flex-start;
      justify-content:space-between;
      gap:16px;
      position:relative;
      z-index:1200;
    }

    .hero-user-area {
      flex:0 0 auto;
      display:flex;
      align-items:flex-start;
      justify-content:flex-end;
      padding-top:0;
    }

    .hero-copy {
      min-width:0;
    }

    .user-menu {
      position:relative;
      flex:0 0 auto;
      max-width:260px;
    }

    .user-menu summary {
      list-style:none;
      display:flex;
      align-items:center;
      gap:9px;
      cursor:pointer;
      padding:8px 11px 8px 8px;
      border-radius:999px;
      background:rgba(255,255,255,.14);
      border:1px solid rgba(255,255,255,.24);
      color:#fff;
      box-shadow:0 1px 0 rgba(255,255,255,.08) inset;
      backdrop-filter:blur(10px);
      transition:background .18s ease, border-color .18s ease, transform .18s ease;
    }

    .user-menu summary::-webkit-details-marker {
      display:none;
    }

    .user-menu summary:hover {
      background:rgba(255,255,255,.22);
      border-color:rgba(255,255,255,.34);
      transform:translateY(-1px);
    }

    .user-menu .avatar {
      width:30px;
      height:30px;
      border-radius:999px;
      display:grid;
      place-items:center;
      background:rgba(255,255,255,.20);
      font-weight:900;
      font-size:14px;
      flex:0 0 auto;
    }

    .user-menu .display-name {
      font-size:13px;
      font-weight:900;
      line-height:1.25;
      white-space:nowrap;
      overflow:hidden;
      text-overflow:ellipsis;
      max-width:130px;
    }

    .user-menu .chevron {
      font-size:10px;
      opacity:.82;
      transition:transform .18s ease;
      margin-left:2px;
    }

    .user-menu[open] .chevron {
      transform:rotate(180deg);
    }

    .user-dropdown {
      position:absolute;
      right:0;
      top:calc(100% + 8px);
      width:110px;
      z-index:9999;
      padding:14px;
      border-radius:16px;
      background:#ffffff;
      border:1px solid rgba(226,232,240,.98);
      color:#0f172a;
      box-shadow:0 20px 55px rgba(15,23,42,.22);
      backdrop-filter:blur(12px);
    }

    .user-dropdown::before {
      display:none;
    }

    .user-dropdown .label {
      color:#64748b;
      font-size:12px;
      font-weight:900;
      margin-bottom:4px;
    }

    .user-dropdown .value {
      color:#0f172a;
      font-size:14px;
      font-weight:900;
      margin-bottom:10px;
      word-break:break-all;
    }

    .user-dropdown .dropdown-link {
      display:block;
      width:100%;
      text-decoration:none;
      text-align:center;
      margin-top:8px;
      padding:10px 12px;
      border-radius:12px;
      background:#eff6ff;
      color:#1d4ed8;
      font-size:13px;
      font-weight:900;
      border:1px solid #dbeafe;
    }

    .nav {
      display:block;
      margin-top:20px;
      position:relative;
      z-index:40;
    }

    .nav-left {
      display:flex;
      align-items:center;
      flex-wrap:wrap;
      gap:10px;
      min-width:0;
    }

    .nav-right {
      grid-column:2;
      grid-row:1;
      justify-self:end;
      align-self:start;
      display:flex;
      align-items:center;
      position:relative;
      z-index:80;
    }

    .nav a {
      text-decoration:none;
      color:#fff;
      padding:9px 14px;
      border-radius:999px;
      background:rgba(255,255,255,.13);
      border:1px solid rgba(255,255,255,.20);
      font-size:14px;
      font-weight:800;
      backdrop-filter:blur(10px);
      box-shadow:0 1px 0 rgba(255,255,255,.08) inset;
      transition:transform .18s ease, background .18s ease, border-color .18s ease;
    }

    .nav a:hover {
      background:rgba(255,255,255,.24);
      border-color:rgba(255,255,255,.34);
      transform:translateY(-1px);
    }

    .stats {
      position:relative;
      z-index:1;
      display:grid;
      grid-template-columns:repeat(auto-fit,minmax(190px,1fr));
      gap:16px;
      margin:20px 0 24px;
    }

    .stat {
      background:rgba(255,255,255,.96);
      border:1px solid var(--line-soft);
      border-radius:20px;
      box-shadow:var(--shadow-soft);
      padding:19px 20px;
      position:relative;
      overflow:hidden;
    }

    .stat::before {
      content:"";
      position:absolute;
      inset:0 0 auto 0;
      height:4px;
      background:linear-gradient(90deg,var(--primary),#38bdf8);
    }

    .stat::after {
      content:"";
      position:absolute;
      right:-24px;
      bottom:-28px;
      width:96px;
      height:96px;
      border-radius:50%;
      background:rgba(37,99,235,.06);
    }

    .stat .k {
      color:var(--muted);
      font-size:13px;
      margin-bottom:9px;
      font-weight:900;
      letter-spacing:.03em;
    }

    .stat .v {
      font-size:30px;
      font-weight:900;
      line-height:1.1;
      color:#0f172a;
      position:relative;
      z-index:1;
    }

    .grid {
      display:grid;
      grid-template-columns:repeat(auto-fit,minmax(320px,1fr));
      gap:18px;
    }

    .card {
      background:rgba(255,255,255,.97);
      border:1px solid var(--line-soft);
      border-radius:var(--radius);
      padding:23px;
      box-shadow:var(--shadow-soft);
      backdrop-filter:blur(8px);
    }

    .card h2,.card h3 {
      margin-top:0;
      margin-bottom:12px;
      color:#0f172a;
      font-weight:900;
      letter-spacing:.01em;
      line-height:1.35;
    }

    .muted {
      color:var(--muted);
      line-height:1.7;
    }

    .flash {
      padding:14px 16px;
      border-radius:16px;
      margin-bottom:16px;
      font-weight:850;
      border:1px solid transparent;
      box-shadow:var(--shadow-xs);
    }
    .flash.success { background:var(--success-bg); color:var(--success-text); border-color:#bbf7d0; }
    .flash.warning { background:var(--warning-bg); color:var(--warning-text); border-color:#fde68a; }
    .flash.danger { background:var(--danger-bg); color:var(--danger-text); border-color:#fecaca; }

    label {
      display:block;
      font-weight:900;
      margin:12px 0 7px;
      color:#1e293b;
      font-size:14px;
    }

    input,select,button,textarea {
      width:100%;
      padding:13px 14px;
      font-size:15px;
      border-radius:13px;
      border:1px solid var(--line);
      background:#fff;
      outline:none;
      transition:border-color .16s ease, box-shadow .16s ease, transform .16s ease, filter .16s ease;
    }

    input,select,textarea {
      color:#0f172a;
      box-shadow:0 1px 0 rgba(15,23,42,.02);
    }

    input:focus,select:focus,textarea:focus {
      border-color:var(--primary-2);
      box-shadow:0 0 0 4px rgba(37,99,235,.12);
    }

    button {
      background:linear-gradient(135deg,var(--primary),var(--primary-2));
      color:#fff;
      border:none;
      cursor:pointer;
      font-weight:900;
      letter-spacing:.02em;
      box-shadow:0 12px 22px rgba(37,99,235,.18);
    }

    button:hover {
      transform:translateY(-1px);
      filter:brightness(1.035);
    }

    button.secondary {
      background:linear-gradient(135deg,#475569,#334155);
      box-shadow:0 12px 22px rgba(51,65,85,.16);
    }

    button.danger {
      background:linear-gradient(135deg,#dc2626,#991b1b);
      box-shadow:0 12px 22px rgba(220,38,38,.16);
    }

    .row {
      display:grid;
      grid-template-columns:1fr 1fr;
      gap:12px;
    }

    .cta-grid {
      display:grid;
      grid-template-columns:repeat(auto-fit,minmax(230px,1fr));
      gap:16px;
    }

    .cta {
      display:block;
      text-decoration:none;
      color:inherit;
      background:linear-gradient(180deg,#ffffff,#f8fafc);
      border:1px solid var(--line-soft);
      border-radius:20px;
      padding:22px 22px 22px 24px;
      box-shadow:var(--shadow-soft);
      transition:transform .18s ease, box-shadow .18s ease, border-color .18s ease;
      position:relative;
      overflow:hidden;
    }

    .cta::before {
      content:"";
      position:absolute;
      left:0;
      top:0;
      height:100%;
      width:5px;
      background:linear-gradient(180deg,var(--primary),#38bdf8);
    }

    .cta::after {
      content:"";
      position:absolute;
      right:-34px;
      bottom:-38px;
      width:115px;
      height:115px;
      border-radius:50%;
      background:rgba(37,99,235,.055);
    }

    .cta:hover {
      transform:translateY(-2px);
      box-shadow:var(--shadow);
      border-color:#d7e3f3;
    }

    .cta .big {
      font-size:21px;
      font-weight:900;
      margin-bottom:8px;
      color:#0f172a;
      position:relative;
      z-index:1;
    }

    .pill {
      display:inline-block;
      padding:6px 10px;
      border-radius:999px;
      font-size:12px;
      font-weight:900;
      letter-spacing:.02em;
    }
    .pill.in { background:#dcfce7; color:#166534; }
    .pill.out { background:#dbeafe; color:#1d4ed8; }
    .pill.warn { background:#fef3c7; color:#92400e; }

    table {
      width:100%;
      border-collapse:separate;
      border-spacing:0;
      font-size:14px;
      overflow:hidden;
      border:1px solid var(--line-soft);
      border-radius:15px;
      background:#fff;
      box-shadow:var(--shadow-xs);
    }

    th,td {
      border-bottom:1px solid var(--line-soft);
      padding:12px 11px;
      text-align:left;
      vertical-align:top;
    }

    th {
      background:#f1f5f9;
      color:#334155;
      font-weight:900;
      white-space:nowrap;
    }

    td { color:#1e293b; }
    tr:last-child td { border-bottom:none; }
    tr:hover td { background:#f8fafc; }

    .small { font-size:13px; }
    .center { text-align:center; }
    .page-note {
      margin-top:12px;
      color:var(--muted);
      font-size:13px;
      line-height:1.65;
    }

    @media (max-width:760px) {
      .row { grid-template-columns:1fr; }
      .wrap { padding:14px; }
      .hero { padding:22px 18px; border-radius:22px; }
      .hero h1 { font-size:24px; }
      .hero-topline { flex-direction:row; align-items:flex-start; gap:10px; }
      .hero-user-area { padding-top:0; }
      .nav {
        display:block;
      }
      .nav-left { gap:8px; padding-right:0; }
      .nav-right { justify-self:end; align-self:start; }
      .user-menu { max-width:100%; }
      .user-menu summary { padding:7px 9px 7px 7px; gap:7px; }
      .user-menu .avatar { width:28px; height:28px; font-size:13px; }
      .user-menu .display-name { max-width:76px; font-size:13px; }
      .user-dropdown { right:0; min-width:110px; top:calc(100% + 8px); }
      .nav a { padding:8px 12px; font-size:13px; }
      .card { padding:18px; }
      .stats { grid-template-columns:1fr; }
      th,td { padding:10px 9px; }
    }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hero">
      <div class="hero-topline">
        <div class="hero-copy">
          <h1>{{ title }}</h1>
          <p>{{ subtitle or "" }}</p>
        </div>
        {% if is_user or show_admin_menu %}
          <div class="hero-user-area">
            <details class="user-menu">
              <summary title="{{ current_name or current_sid }}">
                <span class="avatar">{{ current_name[:1] if current_name else current_sid[:1] }}</span>
                <span class="display-name">{{ current_name or current_sid }}</span>
                <span class="chevron">▼</span>
              </summary>
              <div class="user-dropdown">
                <div class="label">{{ '帳號' if show_admin_menu else '學號' }}</div>
                <div class="value">{{ current_sid }}</div>
                <div class="label">名稱</div>
                <div class="value">{{ current_name or current_sid }}</div>
                {% if show_admin_menu %}
                  <a class="dropdown-link" href="{{ url_for('admin_logout') }}">登出</a>
                {% else %}
                  <a class="dropdown-link" href="{{ url_for('user_logout') }}">登出</a>
                {% endif %}
              </div>
            </details>
          </div>
        {% endif %}
      </div>
      <div class="nav">
        <div class="nav-left">
          {% if show_admin_menu %}
            <a href="{{ url_for('home') }}">首頁</a>
            <a href="{{ url_for('admin_page') }}">紀錄</a>
            <a href="{{ url_for('current_staff_page') }}">在場員工</a>
            <a href="{{ url_for('employee_list_page') }}">員工</a>
            <a href="{{ url_for('unclosed_page') }}">未簽退紀錄</a>
            <a href="{{ url_for('manual_page') }}">補登</a>
            <a href="{{ url_for('report_page') }}">報表</a>
          {% elif is_user %}
          <a href="{{ url_for('home') }}">首頁</a>
            <a href="{{ url_for('checkin') }}">打卡</a>
            <a href="{{ url_for('user_profile') }}">個人時數</a>
            <a href="{{ url_for('change_password') }}">修改密碼</a>
          {% else %}
            <a href="{{ url_for('register_user_page') }}">註冊</a>
          {% endif %}
        </div>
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


def render_page(title: str, body: str, subtitle: str = ""):
    return render_template_string(
        BASE_HTML,
        title=title,
        body=body,
        subtitle=subtitle,
        show_admin_menu=is_admin(),
        is_user=is_user_logged_in(),
        current_sid=ADMIN_USERNAME if is_admin() else (current_user_sid() or ""),
        current_name="管理者" if is_admin() else (get_user_name(current_user_sid()) if current_user_sid() else ""),
    )


@app.before_request
def auto_checkout_before_request():
    # 每次有人開啟系統時，順手補齊應在 22:00 自動簽退的紀錄。
    auto_checkout_unclosed_records()


# ===================== Routes：首頁/使用者 =====================
@app.route("/")
def home():
    users = load_users()
    inside, outside = get_today_staff_status()
    if is_admin():
        body = """
        <div class="cta-grid">
          <a class="cta" href="/admin"><div class="big">查看管理紀錄</div><div class="muted">瀏覽最新簽到退紀錄</div></a>
          <a class="cta" href="/current-staff"><div class="big">查看目前員工</div><div class="muted">即時掌握今天誰還在場</div></a>
          <a class="cta" href="/unclosed"><div class="big">未簽退查看</div><div class="muted">查看尚未到自動簽退時間的紀錄</div></a>
          <a class="cta" href="/employees"><div class="big">查看員工</div><div class="muted">重設密碼與修改應到時數</div></a>
          <a class="cta" href="/manual"><div class="big">補登</div><div class="muted">由管理者補登簽到與簽退紀錄</div></a>
          <a class="cta" href="/report"><div class="big">匯出報表</div><div class="muted">下載月報、區間報表與指定員工報表</div></a>
        </div>
        """
    elif is_user_logged_in():
        body = f"""
        <div class="cta-grid">
          <a class="cta" href="/checkin">
            <div class="big">立即打卡</div>
            <div class="muted">進行簽到或簽退</div>
          </a>
          <a class="cta" href="/profile">
            <div class="big">查看個人時數</div>
            <div class="muted">查看今日已值班、本月已到與本月已欠時數</div>
          </a>
        </div>
        """
    else:
        body = f"""
        <div class="cta-grid">
          <a class="cta" href="/login"><div class="big">使用者登入</div><div class="muted">登入後可打卡、查看今日與月份時數</div></a>
        </div>
        """
    return render_page("簽到退系統", body)


@app.route("/login", methods=["GET", "POST"])
def user_login():
    if request.method == "POST":
        sid = request.form.get("sid", "").strip().upper()
        password = request.form.get("password", "")
        if not valid_sid(sid):
            flash("請輸入合法學號（A+8位數）", "danger")
            return redirect(url_for("user_login"))
        if not verify_user_password(sid, password):
            flash("學號或密碼錯誤。若忘記密碼，請聯絡管理員重設。", "danger")
            return redirect(url_for("user_login"))
        session.pop("is_admin", None)
        session["user_sid"] = sid
        row = get_user_row(sid)
        if row is not None and bool(row.get("需重設密碼", False)):
            flash("管理員已重設你的密碼，請先修改密碼。", "warning")
            return redirect(url_for("change_password"))
        flash("登入成功", "success")
        return redirect(url_for("home"))

    body = """
    <div class="card" style="max-width:460px;margin:40px auto;">
      <h2>使用者登入</h2>
      <form method="post">
        <label>學號</label>
        <input name="sid" placeholder="例如 A12345678" required autofocus>
        <label>密碼</label>
        <input type="password" name="password" required>
        <div style="height:12px"></div>
        <button type="submit">登入</button>
      </form>
      <div class="page-note">忘記密碼時，請聯絡管理員到「查看員工」頁面重設密碼。</div>
    </div>
    """
    return render_page("使用者登入", body)


@app.route("/logout")
def user_logout():
    session.pop("user_sid", None)
    flash("已登出", "success")
    return redirect(url_for("home"))


@app.route("/change-password", methods=["GET", "POST"])
def change_password():
    sid = current_user_sid()
    if not sid:
        flash("請先登入", "warning")
        return redirect(url_for("user_login"))
    if request.method == "POST":
        old_password = request.form.get("old_password", "")
        new_password = request.form.get("new_password", "")
        confirm = request.form.get("confirm", "")
        row = get_user_row(sid)
        must_reset = bool(row.get("需重設密碼", False)) if row is not None else False
        if not must_reset and not verify_user_password(sid, old_password):
            flash("原密碼錯誤", "danger")
            return redirect(url_for("change_password"))
        if len(new_password) < 6:
            flash("新密碼至少需要 6 個字元", "danger")
            return redirect(url_for("change_password"))
        if new_password != confirm:
            flash("兩次輸入的新密碼不一致", "danger")
            return redirect(url_for("change_password"))
        set_user_password(sid, new_password, must_reset=False)
        flash("密碼已更新", "success")
        return redirect(url_for("home"))
    body = """
    <div class="card" style="max-width:460px;margin:40px auto;">
      <h2>修改密碼</h2>
      <form method="post">
        <label>原密碼</label>
        <input type="password" name="old_password" placeholder="若管理員剛重設，可留空">
        <label>新密碼</label>
        <input type="password" name="new_password" minlength="6" required>
        <label>確認新密碼</label>
        <input type="password" name="confirm" minlength="6" required>
        <div style="height:12px"></div>
        <button type="submit">儲存新密碼</button>
      </form>
    </div>
    """
    return render_page("修改密碼", body)


@app.route("/register", methods=["GET", "POST"])
def register_user_page():
    if request.method == "POST":
        sid = request.form.get("sid", "").strip().upper()
        name = request.form.get("name", "").strip()
        password = request.form.get("password", "")
        confirm = request.form.get("confirm", "")
        if not valid_sid(sid):
            flash("學號格式需為 A 開頭 + 8 位數字", "danger")
            return redirect(url_for("register_user_page"))
        if not name:
            flash("請輸入姓名", "danger")
            return redirect(url_for("register_user_page"))
        if len(password) < 6:
            flash("密碼至少需要 6 個字元", "danger")
            return redirect(url_for("register_user_page"))
        if password != confirm:
            flash("兩次密碼不一致", "danger")
            return redirect(url_for("register_user_page"))
        if check_user(sid):
            flash("此學號已存在，請直接登入。", "warning")
            return redirect(url_for("register_user_page"))
        add_user(sid, name, password, must_reset=False)
        flash("註冊完成，請登入。", "success")
        return redirect(url_for("user_login"))

    body = """
    <div class="card" style="max-width:520px;margin:30px auto;">
      <h2>註冊帳號</h2>
      <form method="post">
        <label>學號</label>
        <input name="sid" placeholder="例如 A12345678" required>
        <label>姓名</label>
        <input name="name" required>
        <label>密碼</label>
        <input type="password" name="password" minlength="6" required>
        <label>確認密碼</label>
        <input type="password" name="confirm" minlength="6" required>
        <div style="height:12px"></div>
        <button type="submit">建立帳號</button>
      </form>
    </div>
    """
    return render_page("註冊帳號", body)


@app.route("/checkin", methods=["GET", "POST"])
def checkin():
    sid = current_user_sid()
    if not sid:
        flash("請先登入後再打卡", "warning")
        return redirect(url_for("user_login"))

    auto_count = auto_checkout_unclosed_records()
    if auto_count > 0:
        flash(f"系統已自動補上 {auto_count} 筆忘記簽退紀錄，簽退時間為當天 22:00。", "warning")

    now = datetime.now()
    action = infer_next_action(sid, now)
    if request.method == "POST":
        action = request.form.get("action", action)
        if action not in ["簽到", "簽退"]:
            action = infer_next_action(sid, datetime.now())
        t, total_hours, log_err = add_log(sid, action)
        if log_err:
            flash(log_err, "danger")
        elif action == "簽退":
            flash(f"{sid} 已簽退 {t.strftime('%H:%M:%S')}｜今日累計 {format_hours_minutes(total_hours)}", "success")
        else:
            flash(f"{sid} 已簽到 {t.strftime('%H:%M:%S')}", "success")
        return redirect(url_for("checkin"))

    today_done = calculate_hours_for_day(sid, now.date(), include_running=False)
    today_running = calculate_hours_for_day(sid, now.date(), include_running=True)
    today_done_text = format_hours_minutes(today_done)
    today_running_text = format_hours_minutes(today_running)
    btn_text = "我要簽退" if action == "簽退" else "我要簽到"
    note = "目前偵測為已簽到未簽退，下一步會執行簽退。" if action == "簽退" else "目前沒有進行中的簽到，下一步會執行簽到。"
    body = f"""
    <div class="stats">
      <div class="stat"><div class="k">下一個動作</div><div class="v">{action}</div></div>
    </div>
    <div class="card" style="max-width:520px;margin:0 auto;">
      <h2>快速打卡</h2>
      <p class="muted">{note}</p>
      <form method="post">
        <input type="hidden" name="action" value="{action}">
        <button type="submit">{btn_text}</button>
      </form>
    </div>
    """
    return render_page("打卡", body)


@app.route("/profile", methods=["GET", "POST"])
def user_profile():
    sid = current_user_sid()
    if not sid:
        flash("請先登入", "warning")
        return redirect(url_for("user_login"))
    now = datetime.now()
    year = int(request.values.get("year", now.year))
    month = int(request.values.get("month", now.month))
    if not (2000 <= year <= 2100 and 1 <= month <= 12):
        year, month = now.year, now.month
    stats = compute_employee_month_stats(sid, year, month)
    today_done = calculate_hours_for_day(sid, now.date(), include_running=False)
    today_running = calculate_hours_for_day(sid, now.date(), include_running=True)

    today_done_text = format_hours_minutes(today_done)
    today_running_text = format_hours_minutes(today_running)
    worked_text = format_hours_minutes(stats["worked"])
    required_text = format_hours_minutes(stats["required"])
    owed_text = format_hours_minutes(stats["owed"])
    extra_text = format_hours_minutes(stats["extra"])
    net_prefix = "-" if stats["net"] < 0 else ""
    net_text = net_prefix + format_hours_minutes(abs(stats["net"]))

    start_dt, end_dt = month_range(year, month)
    _, hours_by_day, missing = compute_hours_in_range(start_dt, end_dt)
    day_rows = []
    for d in pd.date_range(start_dt, end_dt - pd.Timedelta(days=1), freq="D"):
        key = d.strftime("%Y-%m-%d")
        val = round(float(hours_by_day.get((sid, key), 0.0)), 2)
        if val > 0:
            day_rows.append(f"<tr><td>{key}</td><td>{format_hours_minutes(val)}</td></tr>")
    day_html = "".join(day_rows) or '<tr><td colspan="2" class="muted center">此月份尚無已完成簽到退時數</td></tr>'
    missing_html = "".join(
        f"<tr><td>{m[1]}</td><td>{pd.to_datetime(m[2]).strftime('%Y-%m-%d %H:%M:%S')}</td></tr>"
        for m in missing if m[0] == sid
    ) or '<tr><td colspan="2" class="muted center">無異常紀錄</td></tr>'

    body = f"""
    <div class="stats">
      <div class="stat"><div class="k">今日已累計</div><div class="v">{today_running_text}</div></div>
      <div class="stat"><div class="k">{year}-{month:02d} 已到</div><div class="v">{worked_text}</div></div>
      <div class="stat"><div class="k">{year}-{month:02d} 已欠</div><div class="v">{owed_text}</div></div>
    </div>
    <div class="grid">
      <div class="card">
        <h2>選擇月份查詢</h2>
        <form method="get">
          <div class="row">
            <div><label>年份</label><input type="number" name="year" value="{year}" min="2000" max="2100" required></div>
            <div><label>月份</label><input type="number" name="month" value="{month}" min="1" max="12" required></div>
          </div>
          <div style="height:12px"></div>
          <button type="submit">查詢</button>
        </form>
      </div>
      <div class="card">
        <h2>月份摘要</h2>
        <table><tbody>
          <tr><th>已到時數</th><td>{worked_text}</td></tr>
          <tr><th>應到時數</th><td>{required_text}</td></tr>
          <tr><th>已欠時數</th><td>{owed_text}</td></tr>
          <tr><th>多做時數</th><td>{extra_text}</td></tr>
          <tr><th>淨時數</th><td>{net_text}</td></tr>
        </tbody></table>
      </div>
    </div>
    <div class="grid" style="margin-top:18px;">
      <div class="card">
        <h2>每日已完成時數</h2>
        <div style="overflow:auto;max-height:500px;"><table><thead><tr><th>日期</th><th>時數</th></tr></thead><tbody>{day_html}</tbody></table></div>
      </div>
      <div class="card">
        <h2>異常紀錄</h2>
        <p class="muted">若有未配對紀錄，這裡會顯示異常；一般忘記簽退會由系統補為當天 22:00。</p>
        <table><thead><tr><th>問題</th><th>時間</th></tr></thead><tbody>{missing_html}</tbody></table>
      </div>
    </div>
    """
    return render_page("個人時數", body)


# ===================== Routes：管理員 =====================
@app.route("/admin-login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()
        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session.pop("user_sid", None)
            session["is_admin"] = True
            flash("管理員登入成功", "success")
            return redirect(url_for("admin_page"))
        flash("帳號或密碼錯誤", "danger")
        return redirect(url_for("admin_login"))
    body = """
    <div class="card" style="max-width:420px;margin:40px auto;">
      <h2>管理員登入</h2>
      <form method="post">
        <label>帳號</label><input name="username" required>
        <label>密碼</label><input type="password" name="password" required>
        <div style="height:12px"></div><button type="submit">登入</button>
      </form>
    </div>
    """
    return render_page("管理員登入", body)


@app.route("/admin-logout")
def admin_logout():
    session.pop("is_admin", None)
    flash("已登出管理員模式", "success")
    return redirect(url_for("admin_login"))


@app.route("/admin")
def admin_page():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))
    df = load_data().sort_values("時間", ascending=False)
    users = load_users()
    name_map = dict(zip(users["學號"].astype(str), users["姓名"].astype(str))) if not users.empty else {}
    rows = "".join(
        f"<tr><td>{r['學號']}</td><td>{name_map.get(str(r['學號']), '-')}</td><td>{r['簽到類型']}</td><td>{pd.to_datetime(r['時間']).strftime('%Y-%m-%d %H:%M:%S')}</td></tr>"
        for _, r in df.head(500).iterrows()
    ) or '<tr><td colspan="4" class="muted center">尚無紀錄</td></tr>'
    body = f"""
    <div class="card">
      <h2>管理員紀錄檢視</h2>
      <p class="muted">以下顯示最新 500 筆紀錄。</p>
      <div style="overflow:auto; max-height:650px;">
        <table><thead><tr><th>學號</th><th>姓名</th><th>簽到類型</th><th>時間</th></tr></thead><tbody>{rows}</tbody></table>
      </div>
    </div>
    """
    return render_page("管理員紀錄檢視", body)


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
      <div class="card"><h2>目前在場員工</h2><div style="overflow:auto;max-height:500px;"><table><thead><tr><th>學號</th><th>姓名</th><th>狀態</th><th>最後時間</th><th>今日累計</th><th>本次在場</th></tr></thead><tbody>{in_rows}</tbody></table></div></div>
      <div class="card"><h2>今日已離場員工</h2><div style="overflow:auto;max-height:500px;"><table><thead><tr><th>學號</th><th>姓名</th><th>狀態</th><th>最後時間</th><th>今日累計</th><th>本次在場</th></tr></thead><tbody>{out_rows}</tbody></table></div></div>
    </div>
    """
    return render_page("目前員工狀態", body)




def get_auto_checkout_records(limit: int = 500) -> List[Dict[str, object]]:
    """取得系統自動 22:00 簽退紀錄，供管理員調整時間。"""
    df = load_data()
    if df.empty:
        return []
    mask = (
        (df["簽到類型"].astype(str) == "簽退")
        & (df["備註"].astype(str).str.contains(AUTO_NOTE_PREFIX, na=False))
    )
    auto_df = df[mask].copy().sort_values("時間", ascending=False).head(limit)

    rows: List[Dict[str, object]] = []
    for _, r in auto_df.iterrows():
        sid = str(r["學號"]).strip().upper()
        out_time = pd.to_datetime(r["時間"]).to_pydatetime()
        day = out_time.date()

        # 找同一天、同一學號，在該筆自動簽退前最近的一筆簽到，方便判斷調整時間是否合法。
        same_day = df[
            (df["學號"].astype(str) == sid)
            & (df["時間"].dt.date == day)
            & (df["簽到類型"].astype(str) == "簽到")
            & (df["時間"] < out_time)
        ].sort_values("時間")

        signin_time = None
        if not same_day.empty:
            signin_time = pd.to_datetime(same_day.iloc[-1]["時間"]).to_pydatetime()

        rows.append({
            "學號": sid,
            "姓名": get_user_name(sid),
            "簽到時間": signin_time,
            "原簽退時間": out_time,
            "備註": str(r.get("備註", "") or ""),
        })
    return rows


def update_auto_checkout_time(sid: str, original_checkout_time: datetime, new_checkout_time: datetime) -> Tuple[bool, str]:
    """管理員將系統自動 22:00 簽退改成同一天其他時間。"""
    sid = sid.strip().upper()
    df = load_data()
    original_checkout_time = pd.to_datetime(original_checkout_time).to_pydatetime()
    new_checkout_time = pd.to_datetime(new_checkout_time).to_pydatetime()

    if new_checkout_time.date() != original_checkout_time.date():
        return False, "只能調整為同一天的簽退時間。"

    day = original_checkout_time.date()
    same_day_signins = df[
        (df["學號"].astype(str) == sid)
        & (df["簽到類型"].astype(str) == "簽到")
        & (df["時間"].dt.date == day)
        & (df["時間"] < original_checkout_time)
    ].sort_values("時間")

    if same_day_signins.empty:
        return False, "找不到同一天對應的簽到紀錄，無法調整。"

    signin_time = pd.to_datetime(same_day_signins.iloc[-1]["時間"]).to_pydatetime()
    if new_checkout_time <= signin_time:
        return False, "新的簽退時間必須晚於當天簽到時間。"

    mask = (
        (df["學號"].astype(str) == sid)
        & (df["簽到類型"].astype(str) == "簽退")
        & (df["備註"].astype(str).str.contains(AUTO_NOTE_PREFIX, na=False))
        & (df["時間"] == pd.Timestamp(original_checkout_time))
    )

    idx_list = list(df[mask].index)
    if not idx_list:
        return False, "找不到可調整的自動簽退紀錄。"

    idx = idx_list[0]
    old_str = original_checkout_time.strftime("%Y-%m-%d %H:%M:%S")
    new_str = new_checkout_time.strftime("%Y-%m-%d %H:%M:%S")
    df.loc[idx, "時間"] = new_checkout_time
    df.loc[idx, "備註"] = f"{AUTO_NOTE_PREFIX}（管理員調整）：原自動簽退 {old_str}，改為 {new_str}"
    save_data(df)
    save_manual_log(sid, "調整自動簽退", new_checkout_time, f"原時間：{old_str}；新時間：{new_str}")
    return True, f"已將 {sid} 的自動簽退時間由 {old_str} 調整為 {new_str}。"

@app.route("/unclosed", methods=["GET", "POST"])
def unclosed_page():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))

    if request.method == "POST":
        form_type = request.form.get("form_type", "")

        if form_type == "adjust_auto":
            sid = request.form.get("sid", "").strip().upper()
            original_checkout_time = request.form.get("original_checkout_time", "").strip()
            checkout_date = request.form.get("checkout_date", "").strip()
            checkout_time = request.form.get("checkout_time", "").strip()
            try:
                old_dt = datetime.strptime(original_checkout_time, "%Y-%m-%d %H:%M:%S")
                new_dt = parse_date_time(checkout_date, checkout_time)
            except Exception:
                flash("調整時間格式錯誤。", "danger")
                return redirect(url_for("unclosed_page"))

            ok, msg = update_auto_checkout_time(sid, old_dt, new_dt)
            flash(msg, "success" if ok else "danger")
            return redirect(url_for("unclosed_page"))

        # 保留：若真的有尚未到 22:00、但管理員想提前補簽退，也可手動補。
        sid = request.form.get("sid", "").strip().upper()
        signin_str = request.form.get("signin_time", "")
        checkout_date = request.form.get("checkout_date", "")
        checkout_time = request.form.get("checkout_time", "")
        try:
            signin_dt = datetime.strptime(signin_str, "%Y-%m-%d %H:%M:%S")
            out_dt = parse_date_time(checkout_date, checkout_time)
            if out_dt.date() != signin_dt.date():
                raise ValueError
            if out_dt <= signin_dt:
                raise ValueError
        except Exception:
            flash("簽退時間格式錯誤；簽退時間必須與簽到同一天，且晚於簽到時間。", "danger")
            return redirect(url_for("unclosed_page"))

        df = load_data()
        df.loc[len(df)] = [sid, "簽退", out_dt, "管理員手動補簽退"]
        save_data(df)
        save_manual_log(sid, "簽退(忘記簽退補登)", out_dt, f"對應簽到：{signin_str}")
        flash(f"已替 {sid} 補簽退：{out_dt.strftime('%Y-%m-%d %H:%M:%S')}", "success")
        return redirect(url_for("unclosed_page"))

    unclosed = find_unpaired_signins()
    unclosed_rows = []
    for item in unclosed:
        sid = item["學號"]
        signin_time = item["簽到時間"].strftime("%Y-%m-%d %H:%M:%S")
        default_date = item["簽到時間"].strftime("%Y-%m-%d")
        unclosed_rows.append(f"""
        <tr>
          <td>{sid}</td><td>{item['姓名'] or '-'}</td><td>{signin_time}</td><td>{item['距今小時']}</td>
          <td>
            <form method="post" style="min-width:260px;">
              <input type="hidden" name="form_type" value="manual_close">
              <input type="hidden" name="sid" value="{sid}">
              <input type="hidden" name="signin_time" value="{signin_time}">
              <div class="row">
                <input type="date" name="checkout_date" value="{default_date}" required>
                <input type="time" name="checkout_time" value="{AUTO_CHECKOUT_TIME.strftime('%H:%M')}" required>
              </div>
              <div style="height:8px"></div>
              <button type="submit">手動補簽退</button>
            </form>
          </td>
        </tr>
        """)
    unclosed_html = "".join(unclosed_rows) or '<tr><td colspan="5" class="muted center">目前沒有尚未處理的未簽退紀錄</td></tr>'

    auto_records = get_auto_checkout_records(limit=500)
    auto_rows = []
    for item in auto_records:
        sid = item["學號"]
        signin_str = item["簽到時間"].strftime("%Y-%m-%d %H:%M:%S") if item["簽到時間"] else "-"
        out_dt = item["原簽退時間"]
        out_str = out_dt.strftime("%Y-%m-%d %H:%M:%S")
        default_date = out_dt.strftime("%Y-%m-%d")
        default_time = out_dt.strftime("%H:%M")
        auto_rows.append(f"""
        <tr>
          <td>{sid}</td>
          <td>{item['姓名'] or '-'}</td>
          <td>{signin_str}</td>
          <td>{out_str}</td>
          <td>
            <form method="post" style="min-width:260px;">
              <input type="hidden" name="form_type" value="adjust_auto">
              <input type="hidden" name="sid" value="{sid}">
              <input type="hidden" name="original_checkout_time" value="{out_str}">
              <div class="row">
                <input type="date" name="checkout_date" value="{default_date}" required>
                <input type="time" name="checkout_time" value="{default_time}" required>
              </div>
              <div style="height:8px"></div>
              <button type="submit">調整簽退時間</button>
            </form>
          </td>
        </tr>
        """)
    auto_html = "".join(auto_rows) or '<tr><td colspan="5" class="muted center">目前沒有系統自動簽退紀錄</td></tr>'

    body = f"""
    <div class="card">
      <h2>未簽退查看與自動簽退調整</h2>
      <p class="muted">使用者忘記簽退時，系統預設會在當天 22:00 自動補簽退。若管理員確認實際離開時間不是 22:00，可在下方把該筆自動簽退改成同一天其他時間。</p>
    </div>

    <div class="card" style="margin-top:18px;">
      <h2>已自動簽退紀錄，可手動調整</h2>
      <div style="overflow:auto;max-height:700px;">
        <table>
          <thead><tr><th>學號</th><th>姓名</th><th>對應簽到時間</th><th>目前簽退時間</th><th>調整為同一天其他時間</th></tr></thead>
          <tbody>{auto_html}</tbody>
        </table>
      </div>
    </div>

    <div class="card" style="margin-top:18px;">
      <h2>尚未到自動簽退時間的未簽退紀錄</h2>
      <p class="muted">通常這裡會顯示今天 22:00 前仍在場的人；若需要提前處理，也可以手動補簽退。</p>
      <div style="overflow:auto;max-height:700px;">
        <table>
          <thead><tr><th>學號</th><th>姓名</th><th>未簽退的簽到時間</th><th>距今小時</th><th>手動處理</th></tr></thead>
          <tbody>{unclosed_html}</tbody>
        </table>
      </div>
    </div>
    """
    return render_page("未簽退查看", body)


@app.route("/manual", methods=["GET", "POST"])
def manual_page():
    if not is_admin():
        flash("補登功能僅限管理者使用", "warning")
        return redirect(url_for("home"))
    if request.method == "POST":
        sid = request.form.get("sid", "").strip().upper()
        name = request.form.get("name", "").strip()
        date_str = request.form.get("date", "").strip()
        start_str = request.form.get("start", "").strip()
        end_str = request.form.get("end", "").strip()
        if not valid_sid(sid):
            flash("學號格式錯誤，需為 A 開頭 + 8 位數字。", "danger")
            return redirect(url_for("manual_page"))
        try:
            dt_in = parse_date_time(date_str, start_str)
            dt_out = parse_date_time(date_str, end_str)
            if dt_out <= dt_in:
                raise ValueError
        except Exception:
            flash("日期或時間格式錯誤，且結束時間需晚於起始時間。", "danger")
            return redirect(url_for("manual_page"))
        if not check_user(sid):
            if not name:
                flash(f"學號 {sid} 不存在，請一併填寫姓名。", "warning")
                return redirect(url_for("manual_page"))
            add_user(sid, name, password="123456", must_reset=True)
        df = load_data()
        df = pd.concat([df, pd.DataFrame([[sid, "簽到", dt_in, "管理員補登"], [sid, "簽退", dt_out, "管理員補登"]], columns=ATTENDANCE_COLUMNS)], ignore_index=True)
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
        <div class="row"><div><label>學號</label><input name="sid" placeholder="例如 A12345678" required></div><div><label>姓名（新使用者才需要）</label><input name="name"></div></div>
        <div class="row"><div><label>日期</label><input type="date" name="date" value="{today}" required></div><div></div></div>
        <div class="row"><div><label>起始時間</label><input type="time" name="start" value="09:00" required></div><div><label>結束時間</label><input type="time" name="end" value="17:00" required></div></div>
        <div style="height:12px"></div><button type="submit">寫入補登</button>
      </form>
    </div>
    """
    return render_page("補登", body)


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
        stats = compute_employee_month_stats(sid, now.year, now.month)
        rows_html.append(f"<tr><td>{sid}</td><td>{row.get('姓名','') or '-'}</td><td>{stats['worked']}</td><td>{stats['required']}</td><td>{stats['owed']}</td><td>{'是' if bool(row.get('需重設密碼', False)) else '否'}</td><td><a href='/employees/{sid}'><button type='button'>查看</button></a></td></tr>")
    rows = "".join(rows_html) or '<tr><td colspan="7" class="muted center">尚無員工資料</td></tr>'
    body = f"""
    <div class="card">
      <h2>查看員工</h2>
      <p class="muted">可點進個別員工頁面，查看本月時數、修改每月應到時數、重設使用者密碼。</p>
      <div style="overflow:auto; max-height:700px;"><table><thead><tr><th>學號</th><th>姓名</th><th>本月已到</th><th>每月應到</th><th>本月已欠</th><th>需重設密碼</th><th>操作</th></tr></thead><tbody>{rows}</tbody></table></div>
    </div>
    """
    return render_page("查看員工", body)


@app.route("/employees/<sid>", methods=["GET", "POST"])
def employee_detail_page(sid: str):
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))
    sid = sid.strip().upper()
    row = get_user_row(sid)
    if row is None:
        flash("查無此員工", "danger")
        return redirect(url_for("employee_list_page"))
    if request.method == "POST":
        form_type = request.form.get("form_type", "")
        if form_type == "hours":
            try:
                value = float(request.form.get("monthly_required_hours", ""))
                if value <= 0:
                    raise ValueError
            except ValueError:
                flash("每月應到時數需為大於 0 的數字", "danger")
                return redirect(url_for("employee_detail_page", sid=sid))
            update_user_required_hours(sid, value)
            flash(f"{sid} 的每月應到時數已更新為 {value} 小時", "success")
        elif form_type == "password":
            new_password = request.form.get("new_password", "")
            if len(new_password) < 6:
                flash("新密碼至少需要 6 個字元", "danger")
            else:
                set_user_password(sid, new_password, must_reset=True)
                flash(f"已重設 {sid} 的密碼。使用者下次登入後會被要求修改密碼。", "success")
        return redirect(url_for("employee_detail_page", sid=sid))

    name = str(row.get("姓名", "") or "-")
    now = datetime.now()
    month_stats = compute_employee_month_stats(sid, now.year, now.month)
    recent_html = ""
    y, m = now.year, now.month
    recent = []
    for _ in range(6):
        recent.append((y, m))
        if m == 1:
            y, m = y - 1, 12
        else:
            m -= 1
    recent.reverse()
    for y, m in recent:
        s = compute_employee_month_stats(sid, y, m)
        recent_html += f"<tr><td>{y:04d}-{m:02d}</td><td>{s['worked']}</td><td>{s['required']}</td><td>{s['owed']}</td><td>{s['extra']}</td><td>{s['net']}</td></tr>"
    body = f"""
    <div class="stats">
      <div class="stat"><div class="k">員工</div><div class="v" style="font-size:22px;">{sid}</div><div class="muted">{name}</div></div>
      <div class="stat"><div class="k">本月已到時數</div><div class="v">{month_stats['worked']}</div></div>
      <div class="stat"><div class="k">本月已欠時數</div><div class="v">{month_stats['owed']}</div></div>
      <div class="stat"><div class="k">本月多做時數</div><div class="v">{month_stats['extra']}</div></div>
    </div>
    <div class="grid">
      <div class="card">
        <h2>修改每月應到時數</h2>
        <form method="post"><input type="hidden" name="form_type" value="hours"><label>每月應到時數</label><input name="monthly_required_hours" type="number" min="0.1" step="0.1" value="{month_stats['required']}" required><div style="height:12px"></div><button type="submit">儲存設定</button></form>
      </div>
      <div class="card">
        <h2>重設使用者密碼</h2>
        <p class="muted">使用者忘記密碼時，由管理員在此設定臨時密碼。</p>
        <form method="post"><input type="hidden" name="form_type" value="password"><label>新臨時密碼</label><input name="new_password" type="password" minlength="6" required><div style="height:12px"></div><button type="submit" class="danger">重設密碼</button></form>
      </div>
    </div>
    <div class="card" style="margin-top:18px;">
      <h2>近六個月時數</h2>
      <div style="overflow:auto;"><table><thead><tr><th>月份</th><th>已到時數</th><th>應到時數</th><th>已欠時數</th><th>多做時數</th><th>淨時數</th></tr></thead><tbody>{recent_html}</tbody></table></div>
      <div style="margin-top:16px;"><a href="/employees"><button type="button" class="secondary">返回員工列表</button></a></div>
    </div>
    """
    return render_page(f"員工資料｜{sid}", body)


@app.route("/report")
def report_page():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))
    users_df = load_users()
    options = "".join(f'<option value="{sid}">{sid} {name}</option>' for sid, name in zip(users_df.get("學號", []), users_df.get("姓名", [])))
    body = f"""
    <div class="grid">
      <div class="card"><h2>匯出單月簽到退明細</h2><form method="post" action="{url_for('export_monthly_log_route')}"><div class="row"><div><label>年份</label><input type="number" name="year" min="2000" max="2100" value="{datetime.now().year}" required></div><div><label>月份</label><input type="number" name="month" min="1" max="12" value="{datetime.now().month}" required></div></div><div style="height:12px"></div><button type="submit">下載單月簽到退明細</button></form></div>
      <div class="card"><h2>匯出自訂區間報表</h2><form method="post" action="{url_for('export_custom_range_route')}"><div class="row"><div><label>起始年份</label><input type="number" name="sy" min="2000" max="2100" value="{datetime.now().year}" required></div><div><label>起始月份</label><input type="number" name="sm" min="1" max="12" value="{datetime.now().month}" required></div></div><div class="row"><div><label>結束年份</label><input type="number" name="ey" min="2000" max="2100" value="{datetime.now().year}" required></div><div><label>結束月份</label><input type="number" name="em" min="1" max="12" value="{datetime.now().month}" required></div></div><div style="height:12px"></div><button type="submit">下載自訂區間報表</button></form></div>
      <div class="card" style="grid-column:1/-1;"><h2>匯出指定員工報表</h2><form method="post" action="{url_for('export_selected_users_route')}"><label>選取員工（Ctrl / Command 可多選）</label><select name="sids" multiple size="10">{options}</select><div class="row"><div><label>起始年份</label><input type="number" name="sy" min="2000" max="2100" value="{datetime.now().year}" required></div><div><label>起始月份</label><input type="number" name="sm" min="1" max="12" value="{datetime.now().month}" required></div></div><div class="row"><div><label>結束年份</label><input type="number" name="ey" min="2000" max="2100" value="{datetime.now().year}" required></div><div><label>結束月份</label><input type="number" name="em" min="1" max="12" value="{datetime.now().month}" required></div></div><div style="height:12px"></div><button type="submit">下載指定員工報表</button></form></div>
    </div>
    """
    return render_page("匯出報表", body)


@app.route("/export/monthly-log", methods=["POST"])
def export_monthly_log_route():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))
    try:
        year = int(request.form.get("year", "")); month = int(request.form.get("month", ""))
        if not (2000 <= year <= 2100 and 1 <= month <= 12):
            raise ValueError
    except ValueError:
        flash("年份或月份格式錯誤。", "danger")
        return redirect(url_for("report_page"))
    return send_file(export_monthly_attendance_log_file(year, month), as_attachment=True)


@app.route("/export/custom-range", methods=["POST"])
def export_custom_range_route():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))
    try:
        sy = int(request.form.get("sy", "")); sm = int(request.form.get("sm", "")); ey = int(request.form.get("ey", "")); em = int(request.form.get("em", ""))
        start_dt, _ = month_range(sy, sm); _, end_dt = month_range(ey, em)
        if end_dt <= start_dt:
            raise ValueError
    except Exception:
        flash("自訂區間格式錯誤，請確認起訖年月。", "danger")
        return redirect(url_for("report_page"))
    file_path = export_interval_summary(start_dt, end_dt, f"{sy:04d}{sm:02d}-{ey:04d}{em:02d}_attendance_summary")
    return send_file(file_path, as_attachment=True)


@app.route("/export/selected-users", methods=["POST"])
def export_selected_users_route():
    if not is_admin():
        flash("請先登入管理員", "warning")
        return redirect(url_for("admin_login"))
    try:
        sids = request.form.getlist("sids")
        if not sids:
            raise ValueError
        sy = int(request.form.get("sy", "")); sm = int(request.form.get("sm", "")); ey = int(request.form.get("ey", "")); em = int(request.form.get("em", ""))
        start_dt, _ = month_range(sy, sm); _, end_dt = month_range(ey, em)
        if end_dt <= start_dt:
            raise ValueError
    except Exception:
        flash("指定員工報表參數錯誤。", "danger")
        return redirect(url_for("report_page"))
    return send_file(export_selected_users_file(sids, start_dt, end_dt, (sy, sm, ey, em)), as_attachment=True)


# ===================== 啟動 =====================
if __name__ == "__main__":
    touch_files()
    print(f"BASE_DIR = {BASE_DIR}")
    print(f"DATA_FILE = {DATA_FILE}")
    print(f"USER_FILE = {USER_FILE}")
    print(f"MANUAL_FILE = {MANUAL_FILE}")
    try:
        from waitress import serve
        print("Server running at http://0.0.0.0:5000")
        serve(app, host="0.0.0.0", port=5000)
    except Exception:
        print("waitress 未安裝，改用 Flask 開發伺服器啟動。")
        app.run(host="0.0.0.0", port=5000, debug=True)
