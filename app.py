import streamlit as st
from streamlit_gsheets import GSheetsConnection
import pandas as pd
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from google.oauth2 import service_account
import io
import time
import threading
import hashlib
import uuid
import html as _html
import base64
import re
import random
import string
from PIL import Image
import urllib.parse  
import json
import hmac
import secrets
import gspread
from gspread.utils import rowcol_to_a1
import requests  
from fpdf import FPDF  

# ==========================================
# 0. 基本設定與 CSS 美化 (依據最新版面需求調整)
# ==========================================
st.set_page_config(page_title="學習扶助教學輔導登錄系統", layout="wide", page_icon="🏫")

st.markdown("""
    <style>
    /* 全域間距調整 */
    /* Streamlit 頂端工具列為固定定位（高約 3.75rem），上方留白需大於工具列高度，否則頁首內容會被遮住 */
    .block-container { padding-top: calc(3.75rem + 1rem) !important; padding-bottom: 2rem !important; max-width: 1100px; }
    
    /* 登入首頁：方案 C－簡約清爽資訊風 */
    .login-home-marker { height: 0; margin: 0; padding: 0; }
    .login-brand-row {
        display: flex;
        align-items: center;
        justify-content: center;
        gap: 28px;
        margin: 0 0 18px 0;
        padding: 8px 0 16px 0;
        border-bottom: 2px solid #c6a15b;
    }
    .login-school-logo {
        display: block;
        width: 158px;
        height: 158px;
        flex: 0 0 158px;
        object-fit: contain;
    }
    .login-brand {
        flex: 0 1 auto;
        min-width: 0;
        text-align: center;
    }
    .login-school-name {
        color: #16325c;
        font-size: 3.33rem;
        font-weight: 750;
        letter-spacing: 1.8px;
        line-height: 1.35;
        margin: 0 0 3px 0;
    }
    .login-school-en {
        color: #64748b;
        font-size: 1.3rem;
        letter-spacing: 2px;
        margin: 0;
    }
    .login-news-panel { margin-top: 10px; }
    .login-news-heading {
        color: #16325c;
        font-size: 1.12rem;
        font-weight: 750;
        padding: 0 0 10px 0;
        margin: 0 0 12px 0;
        border-bottom: 1px solid #d9dee7;
    }
    .login-news-list {
        max-height: 690px;
        overflow-y: auto;
        padding-right: 5px;
    }
    .news-item-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-left: 3px solid #c6a15b;
        border-radius: 5px;
        padding: 13px 15px;
        margin: 0 0 10px 0;
    }
    .news-item-title-wrap {
        display: flex;
        flex-wrap: wrap;
        align-items: baseline;
        gap: 5px 12px;
        margin-bottom: 7px;
    }
    .news-item-title {
        color: #16325c;
        font-size: 0.98rem;
        font-weight: 700;
        line-height: 1.5;
        margin: 0;
    }
    .news-item-date {
        color: #7b8492;
        font-size: 0.78rem;
        white-space: nowrap;
    }
    .news-item-body {
        color: #475569;
        font-size: 0.88rem;
        line-height: 1.65;
        margin: 0;
        white-space: pre-wrap;
        overflow-wrap: anywhere;
    }
    .login-news-empty {
        color: #64748b;
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 5px;
        padding: 18px;
        font-size: 0.9rem;
    }

    .login-header { text-align: center; margin-bottom: 24px; }
    .login-icon { font-size: 29px; color: #16325c; margin-bottom: 6px; }
    .login-title { font-size: 1.35rem; font-weight: 700; color: #16325c; margin: 0; }
    .login-subtitle { font-size: 0.88rem; color: #64748b; margin-top: 5px; }

    /* 登入頁窄螢幕調整；只在未登入首頁生效 */
    @media (max-width: 760px) {
        .stApp:has(.login-home-marker) div[data-testid="stHorizontalBlock"]:has(.login-news-panel) {
            flex-direction: column !important;
            gap: 1rem !important;
        }
        .stApp:has(.login-home-marker) div[data-testid="stHorizontalBlock"]:has(.login-news-panel) > div[data-testid="column"] {
            width: 100% !important;
            flex: 1 1 100% !important;
        }
        .login-brand-row { flex-direction: column; gap: 8px; }
        .login-school-logo { width: 115px; height: 115px; flex-basis: 115px; }
        .login-school-name { font-size: 2.1rem; letter-spacing: 1px; }
        .login-school-en { font-size: 0.85rem; letter-spacing: 1.2px; }
        .login-news-list { max-height: 420px; }
    }
    
    /* 頁尾 */
    .sys-footer { text-align: center; color: #64748b; font-size: 0.82rem; margin-top: 40px; margin-bottom: 20px; line-height: 1.6; }
    .sys-footer a { color: #1b3e6f; text-decoration: underline; font-weight: 600; }
    
    /* Streamlit 按鈕外觀客製 */
    div.stButton > button[kind="primary"] {
        background-color: #1b3e6f !important;
        color: white !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
        border: none !important;
        padding: 0.5rem 1rem !important;
    }
    </style>
""", unsafe_allow_html=True)

# 可在 secrets 以 sheet_url / folder_id 覆寫（測試站指向副本時使用）
_DEFAULT_SHEET_URL = "https://docs.google.com/spreadsheets/d/1D1YXEMnsa58p0RKHgaOyDFo3290d03hz_JY_bJrbcpM/edit"
_DEFAULT_FOLDER_ID = "0AJdsyYPdSxydUk9PVA"
try:
    SHEET_URL = st.secrets.get("sheet_url", _DEFAULT_SHEET_URL)
    FOLDER_ID = st.secrets.get("folder_id", _DEFAULT_FOLDER_ID)
except Exception:
    SHEET_URL, FOLDER_ID = _DEFAULT_SHEET_URL, _DEFAULT_FOLDER_ID
_DEFAULT_MAIL_URL = "https://script.google.com/macros/s/AKfycbxIQXJ-QENFEZn6IgyQLdESmdPMMj4NTKF1O4FlE4WhAPeBanbYFMoprVfiqo4c2Wt4/exec"
try:
    GAS_MAIL_URL = st.secrets.get("gas_mail_url", _DEFAULT_MAIL_URL)
except Exception:
    GAS_MAIL_URL = _DEFAULT_MAIL_URL

# 預警系統定義之 9 大科目
WARN_SUBJECTS = ["國語", "本土語", "英語", "數學", "社會", "自然", "健體", "藝文", "綜合"]
WARN_STUDENT_COLS = ["班別", "學生姓名"] + [col for sub in WARN_SUBJECTS for col in (sub, f"{sub}教學者")]

# 學習扶助與學習預警「共用」的填寫選項（兩系統一致，同步登錄時才能直接共用同一份內容）
COMMON_STRATEGIES = ["演示教學", "學習單、試題習寫", "實物操作", "數位學習平台"]
COMMON_STATUS = ["精熟", "未精熟，已解說", "未精熟，改日再測"]
SUP_SUBJECTS = ['國語', '英語', '數學']
LINK_COL = "同步編號"   # 同步登錄的兩筆紀錄共用同一個編號，用來在修改/刪除時找到另一筆
ID_COL = "紀錄編號"      # 每筆紀錄的永久編號（不再用「第幾列」辨認資料）
TEACHER_COL = "指導教師"
DEL_COL = "刪除時間"     # 軟刪除：只做記號、不移除列，誤刪可救回
DELBY_COL = "刪除者"
META_COLS = [ID_COL, TEACHER_COL, DEL_COL, DELBY_COL]
RECORD_SHEETS = ["Records", "Warning_Records"]
SUP_RECORD_COLS = ["學年度", "授課科目", "學生姓名", "篩選測驗成績", "教學內容摘要", "教學輔導策略", "學習狀況", "診斷日期", "輔導日期", "佐證資料連結", LINK_COL]
WARN_RECORD_COLS = ["學年度", "預警科目", "學生姓名", "輔導內容摘要", "教學輔導策略", "學習狀況", "填報日期", "輔導日期", TEACHER_COL, "佐證資料連結", LINK_COL]
DATE_COLS = ["輔導日期", "診斷日期", "填報日期", "日期"]
ADMIN_ROLES = ["管理者", "超級管理者"]
MIN_PWD_LEN = 6

# ==========================================
# 1. 核心工具函數
# ==========================================
def apply_bg_color(subject):
    bg_color = "#FFFFFF"
    if subject == "數學": bg_color = "#E6F3FF"
    elif subject == "英語": bg_color = "#FFE6E6"
    st.markdown(f"""
        <style>
        .stApp {{ background-color: {bg_color} !important; transition: background-color 0.4s ease; }}
        </style>
    """, unsafe_allow_html=True)

# Streamlit 1.37+ 支援 fragment（局部重跑）；舊版自動退回為一般函式
_fragment = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None) or (lambda f: f)

def _norm_cell(v):
    """比對用：空值→空字串、3.0→'3'、去除前後空白"""
    try:
        if v is None or pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()

def read_roster_csv(raw_bytes):
    """讀取名單 CSV（先試 UTF-8，再試 Big5）；失敗回傳 None"""
    for enc in ("utf-8-sig", "big5"):
        try:
            df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc)
            df.columns = [str(c).strip() for c in df.columns]
            return df.dropna(how="all")
        except Exception:
            continue
    return None

def roster_target_cols(existing_df, upload_df, sheet_name):
    """新增學生時要寫入的欄位：以系統現有欄位為準，檔案多出的欄位會被忽略"""
    cols = list(existing_df.columns) if len(existing_df.columns) > 0 else list(upload_df.columns)
    if sheet_name == "Warning_Students":
        cols += [c for c in WARN_STUDENT_COLS if c not in cols]
    return cols

def diff_roster(existing_df, upload_df):
    """比對名單：以「班別 + 學生姓名」判定是否為同一位學生。
    回傳 dict：new_df(尚未存在者)、skipped(已存在者)、changed/changes(已存在但內容與檔案不同，含逐欄差異)、
    dup_in_file(檔案內重複)、blank_name(姓名空白)、name_clash(與現有學生同名但班別不同的新增者)"""
    up = upload_df.copy()
    blank_mask = up['學生姓名'].map(_norm_cell) == ""
    blank_name = int(blank_mask.sum())
    up = up[~blank_mask]
    up['_k'] = [(_norm_cell(c), _norm_cell(n)) for c, n in zip(up['班別'], up['學生姓名'])]
    dup_mask = up['_k'].duplicated(keep='first')
    dup_in_file = int(dup_mask.sum())
    up = up[~dup_mask]

    exist_rows, exist_names = {}, set()
    if not existing_df.empty and '班別' in existing_df.columns and '學生姓名' in existing_df.columns:
        for _, r in existing_df.iterrows():
            exist_rows[(_norm_cell(r['班別']), _norm_cell(r['學生姓名']))] = r
            exist_names.add(_norm_cell(r['學生姓名']))
    common = [c for c in up.columns if c not in ('_k', '班別', '學生姓名') and c in existing_df.columns]

    flags, changes, name_clash = [], [], []
    for _, r in up.iterrows():
        k = r['_k']
        if k in exist_rows:
            flags.append(False)
            er = exist_rows[k]
            diffs = [(c, _norm_cell(er[c]), _norm_cell(r[c]), r[c]) for c in common if _norm_cell(r[c]) != _norm_cell(er[c])]
            if diffs:
                changes.append({"key": k, "班別": k[0], "學生姓名": k[1], "diffs": diffs})
        else:
            flags.append(True)
            if k[1] in exist_names:
                name_clash.append(f"{k[0]} {k[1]}")
    new_df = up.loc[pd.Series(flags, index=up.index, dtype=bool)].drop(columns=['_k'])
    return {"new_df": new_df, "skipped": len(up) - len(new_df), "changed": len(changes), "changes": changes,
            "dup_in_file": dup_in_file, "blank_name": blank_name, "name_clash": name_clash, "total": len(up)}

def prepare_fresh_roster(fresh_df, sheet_name):
    """預警學生名單若缺少標準欄位就補空欄（與讀取時的處理一致）"""
    if sheet_name == "Warning_Students":
        for c in WARN_STUDENT_COLS:
            if c not in fresh_df.columns:
                fresh_df[c] = ""
    return fresh_df

def _disp_cell(v):
    return v if v != "" else "（空白）"

def apply_roster_updates(fresh_df, changes, selected_keys):
    """把勾選學生的「有差異欄位」更新成檔案內的值；回傳 (新資料表, 實際更新學生數)"""
    df = fresh_df.copy()
    key_to_idx = {}
    for idx, r in df.iterrows():
        key_to_idx.setdefault((_norm_cell(r['班別']), _norm_cell(r['學生姓名'])), []).append(idx)
    n_students = 0
    for ch in changes:
        if ch["key"] not in selected_keys:
            continue
        idxs = key_to_idx.get(ch["key"], [])
        if not idxs:
            continue
        for col, _old, _new, raw in ch["diffs"]:
            if col not in df.columns:
                df[col] = ""
            df[col] = df[col].astype(object)  # 避免數字欄位寫入文字時發生型別衝突
            if hasattr(raw, "item"):
                raw = raw.item()
            if _norm_cell(raw) == "":
                val = float("nan")
            elif isinstance(raw, float) and raw.is_integer():
                val = int(raw)
            else:
                val = raw
            for i in idxs:
                df.at[i, col] = val
        n_students += 1
    return df, n_students

def new_link_id():
    return "L-" + uuid.uuid4().hex   # 加前綴，避免被試算表當成科學記號

def new_record_id():
    return "R-" + uuid.uuid4().hex

def now_tw():
    return pd.Timestamp.now(tz="Asia/Taipei")

# ---------- 密碼雜湊（使用 Python 內建函式庫，不需安裝新套件） ----------
def hash_password(pwd, salt=None, rounds=200_000):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", str(pwd).encode("utf-8"), salt.encode(), rounds).hex()
    return f"pbkdf2${rounds}${salt}${digest}"

def is_hashed(stored):
    return str(stored).startswith("pbkdf2$")

def verify_password(pwd, stored):
    stored = _norm_cell(stored)
    if not stored or not pwd:
        return False
    if not is_hashed(stored):   # 舊的明文密碼：登入成功後會自動改存雜湊值
        return hmac.compare_digest(str(pwd).strip().encode("utf-8"), stored.encode("utf-8"))
    try:
        _, rounds, salt, _digest = stored.split("$")
        return hmac.compare_digest(hash_password(pwd, salt, int(rounds)).encode(), stored.encode())
    except ValueError:
        return False

def password_problem(pwd, account):
    if len(pwd) < MIN_PWD_LEN:
        return f"密碼至少需要 {MIN_PWD_LEN} 個字元"
    if pwd == str(account):
        return "密碼不可以和帳號相同"
    return ""

# ---------- 嘗試次數限制（同一台伺服器上所有連線共用） ----------
@st.cache_resource
def _attempts():
    return {}

def is_locked(key, limit=5, window=600):
    now = time.time()
    hist = [t for t in _attempts().get(key, []) if now - t < window]
    _attempts()[key] = hist
    return len(hist) >= limit

def add_attempt(key):
    _attempts().setdefault(key, []).append(time.time())

def clear_attempts(key):
    _attempts().pop(key, None)

def evidence_links_html(p_data):
    """只允許 http/https，並跳脫特殊字元，避免惡意內容被當成 HTML"""
    btns = []
    for p in str(p_data).split(" / "):
        for prefix, icon, label in (("連結: ", "🔗", "[網址]"), ("檔案: ", "📁", "[檔案]")):
            if p.startswith(prefix):
                url = p[len(prefix):].strip()
                if url.lower().startswith(("https://", "http://")):
                    btns.append(f'{icon} <a href="{_html.escape(url, quote=True)}" target="_blank" rel="noopener noreferrer">{label}</a>')
                else:
                    btns.append(f"{icon} {_html.escape(url)}（非網址，未建立連結）")
    return " ".join(btns)

# ---------- 活動紀錄日誌 ----------
LOG_SHEET = "Activity_Log"
LOG_COLS = ["時間", "帳號", "姓名", "權限", "動作", "對象", "說明"]
PWD_STAMP = "密碼更新時間"   # 空白表示使用者登入後必須修改或重新輸入密碼
SHEET_LABELS = {"Records": "扶助紀錄", "Warning_Records": "預警紀錄", "Users": "使用者", "Students": "扶助學生名單",
                "Warning_Students": "預警學生名單", "News": "公告", "Settings": "系統設定"}

def log_action(action, target="", detail="", account=None, flush=True):
    """記錄一筆操作。寫入失敗不影響原本功能，會暫存到下次再補寫。絕不記錄密碼與驗證碼"""
    try:
        ss = st.session_state
        logged_in = ss.get("logged_in", False)
        acc = account if account is not None else (ss.get("user_account") or ss.get("reset_account") or "（未登入）")
        entry = [now_tw().strftime("%Y/%m/%d %H:%M:%S"), str(acc)[:50],
                 ss.get("user_name", "") if logged_in else "", ss.get("user_role", "") if logged_in else "",
                 action, str(target)[:100], str(detail)[:5000]]
        store = _get_data_store()
        with store.setdefault("log_lock", threading.Lock()):
            pending = store.setdefault("log_pending", [])
            pending.append(entry)
            del pending[:-500]
            if not flush:   # 跟下一次寫入一起送出
                return
            try:
                ws = store.get("log_ws")
                if ws is None:
                    try:
                        ws = _book().worksheet(LOG_SHEET)
                    except gspread.WorksheetNotFound:
                        ws = _book().add_worksheet(title=LOG_SHEET, rows=1, cols=len(LOG_COLS))
                        ws.update(values=[LOG_COLS], range_name="A1", value_input_option="RAW")
                    store["log_ws"] = ws
                ws.append_rows(pending, value_input_option="RAW", insert_data_option="INSERT_ROWS", table_range="A1")
                pending.clear()
            except Exception as e:
                store["log_ws"] = None
                print(f"活動日誌寫入失敗（已暫存 {len(pending)} 筆）：{e}")
    except Exception as e:
        print(f"活動日誌處理失敗：{e}")

def logged_download(label, **kwargs):
    return st.download_button(label, on_click=log_action, args=("下載檔案", kwargs.get("file_name", label)), **kwargs)

def describe_row(r):
    """日誌用的紀錄摘要"""
    parts = [r.get("學生姓名"), r.get("授課科目") or r.get("預警科目"), r.get("輔導日期"), r.get("帳號"), r.get("姓名"), r.get("標題")]
    return "｜".join(_norm_cell(p) for p in parts if _norm_cell(p))

def save_password(account, new_pwd):
    ensure_columns("Users", [PWD_STAMP])
    update_row("Users", "帳號", account, {"密碼": hash_password(new_pwd), PWD_STAMP: now_tw().strftime("%Y/%m/%d %H:%M:%S")})

def hash_all_passwords():
    """把仍是明文的密碼轉成雜湊（含舊備份分頁的密碼欄清空）。使用者仍可用原密碼登入"""
    converted = 0
    with _get_data_store()["lock"]:
        for ws in _book().worksheets():
            if ws.title != "Users" and not ws.title.startswith("Users_"):
                continue
            values = ws.get_all_values()
            if not values or "密碼" not in values[0]:
                continue
            col = values[0].index("密碼")
            batch = []
            for i, row in enumerate(values[1:], start=2):
                pwd = row[col].strip() if col < len(row) else ""
                if not pwd:
                    continue
                if ws.title == "Users":
                    if is_hashed(pwd):
                        continue
                    batch.append({"range": rowcol_to_a1(i, col + 1), "values": [[hash_password(pwd)]]})
                    converted += 1
                else:
                    batch.append({"range": rowcol_to_a1(i, col + 1), "values": [[""]]})
            if batch:
                ws.batch_update(batch, value_input_option="RAW")
        _invalidate("Users")
    log_action("密碼轉為雜湊", "使用者", f"共 {converted} 筆")
    return converted

def render_activity_log():
    st.subheader("📜 活動紀錄日誌")
    if not st.toggle("載入活動紀錄", key="show_log"):
        return
    try:
        values = _book().worksheet(LOG_SHEET).get_all_values()
    except gspread.WorksheetNotFound:
        st.info("目前尚無活動紀錄。")
        return
    except Exception as e:
        st.error(f"❌ 讀取日誌失敗：{e}")
        return
    df = pd.DataFrame(values[1:], columns=values[0]).iloc[::-1]
    c1, c2, c3 = st.columns(3)
    days = c1.selectbox("期間", ["最近 7 天", "最近 30 天", "全部"], key="log_days")
    who = c2.selectbox("帳號", ["全部"] + sorted(df["帳號"].unique().tolist()), key="log_who")
    act = c3.selectbox("動作", ["全部"] + sorted(df["動作"].unique().tolist()), key="log_act")
    kw = st.text_input("關鍵字（學生姓名、科目等）", key="log_kw").strip()
    if days != "全部":
        since = (now_tw() - pd.Timedelta(days=7 if "7" in days else 30)).strftime("%Y/%m/%d %H:%M:%S")
        df = df[df["時間"] >= since]
    if who != "全部": df = df[df["帳號"] == who]
    if act != "全部": df = df[df["動作"] == act]
    if kw:
        df = df[df[["姓名", "對象", "說明"]].apply(lambda r: kw in " ".join(r.astype(str)), axis=1)]
    st.caption(f"符合 {len(df)} 筆，畫面顯示最新 500 筆（下載檔包含全部符合資料）。")
    st.dataframe(df.head(500), use_container_width=True, hide_index=True)
    # 避免 Excel 把使用者輸入的內容當公式執行
    safe = df.apply(lambda col: col.map(lambda v: "'" + v if str(v).startswith(("=", "+", "-", "@")) else v))
    logged_download("📥 下載日誌 CSV", data=safe.to_csv(index=False).encode("utf-8-sig"),
                    file_name="活動紀錄日誌.csv", mime="text/csv")

# ---------- 雲端附件比對（唯讀：不修改任何資料與檔案） ----------
def drive_file_id(url):
    m = re.search(r"(?:/d/|[?&]id=)([A-Za-z0-9_-]+)", str(url))
    return m.group(1) if m else ""

def list_drive_files():
    service = get_drive_service()
    if not service:
        raise RuntimeError("無法連接雲端硬碟")
    files, token = [], None
    while True:
        res = service.files().list(
            q=f"'{FOLDER_ID}' in parents", corpora="allDrives", supportsAllDrives=True,
            includeItemsFromAllDrives=True, pageSize=1000, pageToken=token,
            fields="nextPageToken, files(id, name, createdTime, webViewLink, trashed)").execute()
        files += res.get("files", [])
        token = res.get("nextPageToken")
        if not token:
            return files

def match_attachments(files, tables, teachers, students, minutes=10):
    """tables = {工作表名稱: 二維陣列}。回傳 (沒有紀錄引用的檔案, 紀錄有連結但資料夾找不到的)"""
    refs = {}
    for sheet, values in tables.items():
        if not values or "佐證資料連結" not in values[0]:
            continue
        for row_no, row in enumerate(values[1:], start=2):
            r = dict(zip(values[0], row))
            for part in str(r.get("佐證資料連結", "")).split(" / "):
                fid = drive_file_id(part)
                if fid:
                    refs.setdefault(fid, []).append({"工作表": sheet, "列": row_no, "資料": describe_row(r),
                                                     "教師": r.get(TEACHER_COL, ""), "網址": part.split(": ", 1)[-1],
                                                     "上傳": part.startswith("檔案: ")})
    when = {f["id"]: pd.Timestamp(f["createdTime"]).tz_convert("Asia/Taipei") for f in files}
    known = [f for f in files if f["id"] in refs]
    orphans = []
    for f in sorted(files, key=lambda x: when[x["id"]]):
        if f["id"] in refs:
            continue
        near = []
        for k in known:
            gap = abs((when[k["id"]] - when[f["id"]]).total_seconds())
            if gap <= minutes * 60:
                near += [(gap, f"{x['資料']}｜{x['教師']}") for x in refs[k["id"]]]
        orphans.append({
            "檔名": f["name"], "上傳時間": when[f["id"]].strftime("%Y/%m/%d %H:%M:%S"),
            "檔案連結": f.get("webViewLink", ""), "在垃圾桶": "是" if f.get("trashed") else "",
            "檔名中的教師": "、".join(t for t in teachers if t and t in f["name"]),
            "檔名中的學生": "、".join(n for n in students if n and n in f["name"]),
            "前後上傳的已知紀錄": "\n".join(dict.fromkeys(t for _, t in sorted(near)[:5])),
        })
    ids = {f["id"] for f in files}
    missing = [{"工作表": x["工作表"], "列": x["列"], "紀錄": x["資料"], "連結": x["網址"]}
               for fid, items in refs.items() if fid not in ids for x in items if x["上傳"]]
    return orphans, missing

def render_file_matcher():
    st.subheader("🔎 雲端附件比對")
    st.caption("找出雲端硬碟中沒有任何紀錄引用的附件。此功能只讀取，不會修改資料。")
    if st.button("開始比對", key="btn_match"):
        try:
            with st.spinner("讀取雲端硬碟與試算表中..."):
                sheets = [w for w in _book().worksheets() if w.title.startswith(("Records", "Warning_Records"))]
                tables = {w.title: w.get_all_values() for w in sheets}
                def names(sheet, col):
                    df = read_sheet(sheet, ttl=0)
                    return sorted({_norm_cell(v) for v in df[col] if len(_norm_cell(v)) >= 2}) if col in df.columns else []
                students = sorted(set(names("Students", "學生姓名") + names("Warning_Students", "學生姓名")))
                st.session_state.match_result = match_attachments(list_drive_files(), tables, names("Users", "姓名"), students)
            log_action("比對雲端附件", "雲端硬碟", f"未引用 {len(st.session_state.match_result[0])} 個")
        except Exception as e:
            st.error(f"❌ 比對失敗：{e}")
    if "match_result" not in st.session_state:
        return
    orphans, missing = st.session_state.match_result
    st.write(f"沒有紀錄引用的檔案：**{len(orphans)}** 個｜紀錄有連結但資料夾中找不到：**{len(missing)}** 筆")
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for title, rows in (("未引用檔案", orphans), ("找不到的檔案", missing)):
            df = pd.DataFrame(rows)
            if rows:
                st.write(f"**{title}**")
                st.dataframe(df, use_container_width=True, hide_index=True)
                df = df.apply(lambda c: c.map(lambda v: "'" + v if str(v).startswith(("=", "+", "-", "@")) else v))
            df.to_excel(writer, index=False, sheet_name=title)
    logged_download("📥 下載比對結果", data=buf.getvalue(), file_name="附件比對結果.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

def upload_all(files, prefix):
    """全部附件都上傳成功才回傳；任何一個失敗就中止，不儲存紀錄"""
    links = []
    for f in (files or [])[:3]:
        link = upload_to_drive(f, f"{prefix}_{f.name}")
        if not link:
            log_action("附件上傳失敗", f.name)
            st.error(f"❌ 附件「{f.name}」上傳失敗，**本次資料沒有儲存**。表單內容仍保留，請稍後再按一次儲存。")
            st.stop()
        log_action("上傳附件", f.name, link)
        links.append(f"檔案: {link}")
    return links

def send_mail(email, subject, body):
    payload = {"email": email, "subject": subject, "body": body}
    token = st.secrets.get("mail_token", "")
    if token:
        payload["token"] = token
    try:
        resp = requests.post(GAS_MAIL_URL, json=payload, timeout=20)
    except Exception:
        log_action("寄送郵件失敗", email, subject)
        raise
    log_action("寄送郵件", email, f"{subject}（回應 {resp.status_code}）")
    return resp

def get_dual_triples(df_sup_students, df_warn_students_, user):
    """同時是扶助與預警對象的集合 {(學生姓名, 科目)}：同學生＋同科目＋同一位教學者（目前登入者）。
    兩份名單的「班別」寫法可能不同（例如「六年一班」與「601」），因此只以姓名比對，不比對班別。"""
    sup = set()
    for _, r in df_sup_students.iterrows():
        for sub in SUP_SUBJECTS:
            if str(r.get(f'{sub}_教學者', '')).strip() == user:
                sup.add((_norm_cell(r.get('學生姓名', '')), sub))
    warn = set()
    for sub in SUP_SUBJECTS:  # 只有扶助的三個科目才可能重疊
        col = f"{sub}教學者"
        if col in df_warn_students_.columns:
            sub_df = df_warn_students_[df_warn_students_[col].astype(str).str.strip() == user]
            for _, r in sub_df.iterrows():
                warn.add((_norm_cell(r.get('學生姓名', '')), sub))
    return sup & warn

def own_sup_mask(df, students, user):
    """有指導教師欄位者依教師判斷；舊資料空白時才依目前的「學生＋科目」指派判斷"""
    pairs = {(_norm_cell(r.get('學生姓名')), sub) for _, r in students.iterrows()
             for sub in SUP_SUBJECTS if _norm_cell(r.get(f'{sub}_教學者')) == user}
    teacher = df[TEACHER_COL] if TEACHER_COL in df.columns else [""] * len(df)
    return pd.Series([_norm_cell(t) == user or (_norm_cell(t) == "" and (_norm_cell(n), _norm_cell(sub)) in pairs)
                      for t, n, sub in zip(teacher, df['學生姓名'], df['授課科目'])], index=df.index, dtype=bool)

def find_linked_idx(df_other, link_id):
    """在另一個系統的資料表中，找出與此編號對應的紀錄（回傳 index 清單）"""
    lid = _norm_cell(link_id)
    if lid == "" or LINK_COL not in df_other.columns:
        return []
    return df_other.index[df_other[LINK_COL].map(_norm_cell) == lid].tolist()

def link_id_set(df):
    if LINK_COL not in df.columns:
        return set()
    return {_norm_cell(v) for v in df[LINK_COL]} - {""}

def rec_signature(row):
    """用來確認「要刪除的是不是同一筆」：學生、日期、科目"""
    return (_norm_cell(row.get('學生姓名', '')), _norm_cell(row.get('輔導日期', '')),
            _norm_cell(row.get('授課科目', row.get('預警科目', ''))))

def render_dual_retry_box():
    """同步登錄時，第一個系統已寫入、第二個系統寫入失敗 → 顯示明確錯誤並提供重試"""
    info = st.session_state.get("dual_retry")
    if not info:
        return
    st.error(f"⚠️ **同步登錄未完成**：【{info['done_label']}】紀錄已成功儲存，但【{info['label']}】的 {len(info['rows'])} 筆同步紀錄**寫入失敗**。\n\n失敗原因：{info['error']}")
    c1, c2, _sp = st.columns([2, 2, 6])
    retry_ok = False
    if c1.button("🔁 重試寫入", key="dual_retry_btn"):
        try:
            append_rows(info["sheet"], info["rows"])
            retry_ok = True
        except Exception as e:
            info["error"] = str(e)
            st.error(f"❌ 重試仍然失敗：{e}")
    if retry_ok:
        st.session_state.pop("dual_retry", None)
        flash(f"✅ 已補寫入【{info['label']}】{len(info['rows'])} 筆紀錄！", icon="🎉")
        st.rerun()
    if c2.button("放棄補寫", key="dual_retry_drop_btn"):
        st.session_state.pop("dual_retry", None)
        st.rerun()

def safe_html_text(value):
    """公告文字轉成可安全嵌入 HTML 的單行字串：
    跳脫特殊字元，並把換行改成 <br>，避免空白行或縮排讓 Markdown 把 HTML 當成程式碼區塊"""
    try:
        if value is None or pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, pd.Timestamp):
        value = value.strftime("%Y/%m/%d")
    text = _html.escape(str(value).strip())
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")

def flash(message, icon=None):
    """先記下訊息，rerun 之後再顯示（取代 toast + time.sleep 的人為等待）"""
    st.session_state["_flash"] = (message, icon)

def show_flash():
    data = st.session_state.pop("_flash", None)
    if data:
        st.toast(data[0], icon=data[1])
    err = st.session_state.get("_sticky_error")
    if err:  # 需要使用者確實看到的錯誤（不會自動消失）
        st.error(err)
        if st.button("✖ 我知道了", key="_sticky_error_close"):
            st.session_state.pop("_sticky_error", None)
            st.rerun()

def get_drive_service():
    # 每個使用者連線只建立一次 Drive 服務物件（原本每上傳一個檔案就重建一次）
    cached = st.session_state.get("_drive_service")
    if cached is not None:
        return cached
    if "connections" not in st.secrets or "gsheets" not in st.secrets["connections"]:
        st.error("❌ 尚未於 st.secrets 配置 Google Credentials 連線設定。")
        return None
    creds_info = st.secrets["connections"]["gsheets"]
    creds = service_account.Credentials.from_service_account_info(creds_info, scopes=["https://www.googleapis.com/auth/drive"])
    service = build('drive', 'v3', credentials=creds, cache_discovery=False)
    st.session_state["_drive_service"] = service
    return service

def _compress_image_if_needed(file, filename):
    """大張圖片先縮小再上傳（長邊 1600px、JPEG），可大幅縮短上傳時間；其他檔案維持原樣"""
    raw = file.getvalue()
    mime = file.type
    try:
        if mime in ("image/jpeg", "image/png") and len(raw) > 400 * 1024:
            img = Image.open(io.BytesIO(raw))
            if img.mode != "RGB":
                img = img.convert("RGB")
            img.thumbnail((1600, 1600))
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=85, optimize=True)
            small = buf.getvalue()
            if len(small) < len(raw):
                base = filename.rsplit(".", 1)[0] if "." in filename else filename
                return small, "image/jpeg", base + ".jpg"
    except Exception:
        pass
    return raw, mime, filename

def upload_to_drive(file, filename):
    try:
        service = get_drive_service()
        if not service: return None
        data, mime, filename = _compress_image_if_needed(file, filename)
        file_metadata = {'name': filename, 'parents': [FOLDER_ID]}
        # 小檔案用一般上傳即可，省掉 resumable 多出來的來回請求
        media = MediaIoBaseUpload(io.BytesIO(data), mimetype=mime, resumable=len(data) > 5 * 1024 * 1024)
        uploaded_file = service.files().create(body=file_metadata, media_body=media, fields='id, webViewLink', supportsAllDrives=True).execute()
        return uploaded_file.get('webViewLink')
    except Exception as e:
        st.session_state.pop("_drive_service", None)  # 發生錯誤時，下次重新建立連線
        st.error(f"❌ 雲端硬碟上傳失敗：{e}")
        return None

@st.cache_data(ttl=300, show_spinner=False)
def list_archive_sheet_names(sheet_id):
    """列出歷史封存分頁名稱（快取 5 分鐘，避免每次互動都重新呼叫 Sheets API）"""
    creds_info = st.secrets["connections"]["gsheets"]
    creds = service_account.Credentials.from_service_account_info(
        creds_info, scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"]
    )
    service = build('sheets', 'v4', credentials=creds, cache_discovery=False)
    meta = service.spreadsheets().get(spreadsheetId=sheet_id, fields="sheets.properties.title").execute()
    names = [s['properties']['title'] for s in meta.get('sheets', [])]
    return [n for n in names if n.startswith('Records_') or n.startswith('Warning_Records_')]

@_fragment
def render_target_checkboxes(teacher_students, form_id, dual_set=frozenset()):
    """勾選輔導對象：放進 fragment，勾選時只重跑這一小塊，不必重跑整支程式"""
    st.markdown("**✅ 請勾選本次輔導的對象 (可多選)：**")
    selected = []
    chk_cols = st.columns(4)
    for i, ts in enumerate(teacher_students):
        if chk_cols[i % 4].checkbox(f"{ts} 🔗" if ts in dual_set else ts, key=f"add_chk_{ts}_{form_id}"):
            selected.append(ts)
    if st.session_state.edit_record_idx is None:
        if selected: apply_bg_color(selected[0].split(" - ")[1])
        else: apply_bg_color("預設")

def process_image_to_base64(uploaded_file):
    try:
        img = Image.open(uploaded_file)
        if img.mode != 'RGB': img = img.convert('RGB')
        img.thumbnail((150, 150)) 
        buffered = io.BytesIO()
        img.save(buffered, format="JPEG", quality=85)
        img_str = base64.b64encode(buffered.getvalue()).decode()
        return f"data:image/jpeg;base64,{img_str}"
    except Exception as e:
        st.error(f"圖片處理失敗: {e}")
        return ""

class CustomPDF(FPDF):
    def footer(self):
        self.set_y(-15)
        try:
            self.set_font('CustomFont', size=9)
            self.cell(0, 10, f"共 {{nb}} 頁，本頁是第 {self.page_no()} 頁", align='C')
        except:
            pass

@st.cache_data(show_spinner=False, max_entries=30, ttl=3600)
def generate_report_pdf(df, title_name, sys_name):
    pdf = CustomPDF()
    try: 
        pdf.add_font('CustomFont', '', 'font.ttf')
        pdf.set_font('CustomFont', size=9)
    except Exception:
        st.error("⚠️ 找不到字型檔 font.ttf，請確認檔案位置。")
        return None
    
    pdf.add_page()
    pdf.alias_nb_pages()

    pdf.set_font('CustomFont', size=18)
    pdf.cell(0, 15, f"{sys_name}", new_x="LMARGIN", new_y="NEXT", align='C')
    pdf.set_font('CustomFont', size=14)
    pdf.cell(0, 10, f"報表名稱：{title_name}", new_x="LMARGIN", new_y="NEXT", align='C')
    
    today_str = pd.Timestamp.today().strftime("%Y/%m/%d")
    pdf.set_font('CustomFont', size=10)
    pdf.cell(0, 10, f"統計日期：{today_str}", new_x="LMARGIN", new_y="NEXT", align='C')
    pdf.ln(2)

    pdf.set_font('CustomFont', size=9)
    col_widths = [pdf.get_string_width(str(col)) + 4 for col in df.columns]
    for _, row in df.iterrows():
        for i, item in enumerate(row):
            w = pdf.get_string_width(str(item)) + 4
            if w > col_widths[i]: col_widths[i] = w

    row_height = pdf.font_size + 4 
    total_table_width = sum(col_widths)
    start_x = (pdf.w - total_table_width) / 2
    
    pdf.set_fill_color(235, 235, 235) 
    pdf.set_x(start_x)
    for i, col in enumerate(df.columns):
        pdf.cell(col_widths[i], row_height, str(col), border=1, fill=True, align='C')
    pdf.ln()

    for _, row in df.iterrows():
        if pdf.get_y() > 260: pdf.add_page()
        pdf.set_x(start_x)
        for i, item in enumerate(row):
            pdf.cell(col_widths[i], row_height, str(item), border=1, align='C')
        pdf.ln()

    pdf.ln(10)
    pdf.set_font('CustomFont', size=11)
    pdf.cell(0, 10, "承辦人簽章：__________________________", new_x="LMARGIN", new_y="NEXT", align='R')
    pdf.set_font('CustomFont', size=9)
    pdf.cell(0, 5, f"列印日期：{today_str}", new_x="LMARGIN", new_y="NEXT", align='R')
    
    return bytes(pdf.output())

def get_auto_school_year():
    """根據系統當前時間，自動判斷並回傳所屬的學年度"""
    today = pd.Timestamp.today()
    tw_yr = today.year - 1911
    if today.month >= 8:
        return str(tw_yr)
    else:
        return str(tw_yr - 1)

def get_archive_term_name(diag_date_str):
    """根據統一診斷日期，自動判讀並產生學期備份名稱"""
    try:
        d = pd.to_datetime(diag_date_str)
        tw_yr = d.year - 1911 if d.month >= 8 else d.year - 1912
        term = '上' if d.month >= 8 or d.month == 1 else '下'
        return f"{tw_yr}{term}"
    except Exception:
        return "新學期"

# 連線初始化防呆
try:
    conn = st.connection("gsheets", type=GSheetsConnection)
except Exception as e:
    st.error(f"❌ 無法連線至 Google Sheets，請檢查 Secrets 配置。錯誤資訊：{e}")
    st.stop()

# ==========================================
# 資料存取層：伺服器端共用快取 + 寫入鎖
#  - 讀取：同一張工作表在 ttl 內只向 Google 讀一次，所有使用者共用
#  - 寫入：只讓「被寫入的那一張表」快取失效（原本是整批清空快取，導致全部資料表重讀）
# ==========================================
@st.cache_resource
def _get_data_store():
    return {"data": {}, "ver": {}, "lock": threading.RLock()}

def _normalize_dates(df):
    """日期一律整理成 YYYY/MM/DD（儲存格可能是日期格式、文字或序號）"""
    def fix(v):
        if _norm_cell(v) == "":
            return v
        try:
            if isinstance(v, (int, float)):
                return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))).strftime("%Y/%m/%d")
            return pd.to_datetime(str(v)).strftime("%Y/%m/%d")
        except Exception:
            return v
    for c in DATE_COLS:
        if c in df.columns:
            df[c] = df[c].astype(object).map(fix)
    return df

def read_sheet(worksheet, ttl=600):
    store = _get_data_store()
    now = time.time()
    if ttl > 0:
        entry = store["data"].get(worksheet)
        if entry and now - entry[0] < ttl:
            return entry[1].copy()
    ver_before = store["ver"].get(worksheet, 0)
    df = _normalize_dates(_retry(lambda: conn.read(spreadsheet=SHEET_URL, worksheet=worksheet, ttl=0)))
    # 讀取期間若有人剛寫入，就不要把可能過期的資料放進快取
    if store["ver"].get(worksheet, 0) == ver_before:
        store["data"][worksheet] = (now, df)
    return df.copy()

@st.cache_resource
def _book():
    gc = gspread.service_account_from_dict(dict(st.secrets["connections"]["gsheets"]))
    return gc.open_by_url(SHEET_URL)

def _cell(v):
    """轉成可寫入試算表的值"""
    try:
        if v is None or pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, pd.Timestamp):
        return v.strftime("%Y/%m/%d")
    if hasattr(v, "item"):
        v = v.item()
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v

def _invalidate(worksheet):
    store = _get_data_store()
    store["ver"][worksheet] = store["ver"].get(worksheet, 0) + 1
    store["data"].pop(worksheet, None)

# 所有寫入一律使用 RAW：以「=」開頭的內容只會當成文字，不會被當公式執行
AUTO_BACKUP_SHEETS = ["Records", "Warning_Records", "Students", "Warning_Students"]
AUTO_BACKUP_KEEP = 14

def _retry(fn):
    """Google 寫入配額用完 (429) 時稍候重試；被拒絕的請求不會寫入，重送是安全的"""
    for wait in (2, 5, 10, 20, 30):   # 配額以每分鐘計算，累計需等超過 60 秒
        try:
            return fn()
        except gspread.exceptions.APIError as e:
            if getattr(getattr(e, "response", None), "status_code", None) != 429:
                raise
            time.sleep(wait)
    return fn()

def auto_backup(worksheet, strict=False):
    """每天第一次修改前，先把整張工作表複製一份（保留最近 14 天）。呼叫者需持有資料鎖"""
    if worksheet not in AUTO_BACKUP_SHEETS:
        return
    store = _get_data_store()
    title = f"AutoBak_{worksheet}_{now_tw().strftime('%Y%m%d')}"
    if title in store.setdefault("backed_up", set()):
        return
    try:
        book = _book()
        titles = [w.title for w in book.worksheets()]
        if title not in titles:
            book.worksheet(worksheet).duplicate(new_sheet_name=title)
            log_action("自動備份", title, flush=False)
            old = sorted(t for t in titles + [title] if t.startswith(f"AutoBak_{worksheet}_"))[:-AUTO_BACKUP_KEEP]
            for t in old:
                book.del_worksheet(book.worksheet(t))
        store["backed_up"].add(title)
    except Exception as e:
        log_action("自動備份失敗", title, str(e), flush=False)
        if strict:   # 整張覆寫前一定要有備份
            raise RuntimeError(f"自動備份失敗，為保護資料已取消寫入：{e}")

PREWRITE_KEEP = 10

def backup_before_overwrite(worksheet):
    """整張覆寫前「每一次」都另存一份（每張表保留最近 10 份）。備份失敗就不寫入"""
    book = _book()
    prefix = f"PreWrite_{worksheet}_"
    title = prefix + now_tw().strftime("%Y%m%d_%H%M%S_%f")
    try:
        book.worksheet(worksheet).duplicate(new_sheet_name=title)
    except Exception as e:
        raise RuntimeError(f"覆寫前備份失敗，為保護資料已取消寫入：{e}")
    try:
        for t in sorted(w.title for w in book.worksheets() if w.title.startswith(prefix))[:-PREWRITE_KEEP]:
            book.del_worksheet(book.worksheet(t))
    except Exception as e:
        log_action("清理舊備份失敗", worksheet, str(e), flush=False)

def write_sheet(worksheet, df):
    """整張覆寫：只給「系統設定」與「名單」使用。先寫入再裁掉多餘列，不會先清空"""
    with _get_data_store()["lock"]:
        if df.empty and worksheet in ("Users", "Students", "Warning_Students", "Settings"):
            raise ValueError(f"新資料是空的，為保護資料不覆寫 {worksheet}")
        backup_before_overwrite(worksheet)
        ws = _book().worksheet(worksheet)
        old_rows = max(ws.row_count - 1, 0)
        values = [[str(c) for c in df.columns]] + [[_cell(v) for v in r] for r in df.itertuples(index=False, name=None)]
        if len(values) < 2:
            values.append([""] * len(df.columns))   # 保留一列空白，避免凍結列造成裁切失敗
        rows, cols = len(values), len(values[0])
        if ws.row_count < rows or ws.col_count < cols:
            ws.resize(rows=max(ws.row_count, rows), cols=max(ws.col_count, cols))
        ws.update(values=values, range_name="A1", value_input_option="RAW")
        ws.resize(rows=rows, cols=cols)
        _invalidate(worksheet)
    log_action("整張改寫", SHEET_LABELS.get(worksheet, worksheet), f"原約 {old_rows} 列 → {len(df)} 列")

def ensure_columns(worksheet, cols):
    """缺少的欄位加在最右邊，不動既有資料"""
    with _get_data_store()["lock"]:
        ws = _book().worksheet(worksheet)
        header = ws.row_values(1)
        missing = [c for c in cols if c not in header]
        if missing:
            new_header = header + missing
            if ws.col_count < len(new_header):
                ws.resize(cols=len(new_header))
            ws.update(values=[new_header], range_name="A1", value_input_option="RAW")
            _invalidate(worksheet)
        return header + missing

def append_rows(worksheet, rows):
    """只在最下方附加新列，不會碰到別人的資料。相同紀錄編號只會寫入一次（重試安全）"""
    if not rows:
        return 0
    with _get_data_store()["lock"]:
        ws = _book().worksheet(worksheet)
        header = ws.row_values(1)
        missing = {k for r in rows for k in r} - set(header)
        if not header or missing:
            raise ValueError(f"工作表 {worksheet} 缺少欄位 {missing or '（標題列是空的）'}，請管理員執行「資料升級」")
        if ID_COL in header:
            existing = set(ws.col_values(header.index(ID_COL) + 1)[1:])
            rows = [r for r in rows if r.get(ID_COL) not in existing]
        if rows:
            auto_backup(worksheet)
            _retry(lambda: ws.append_rows([[_cell(r.get(h, "")) for h in header] for r in rows],
                           value_input_option="RAW", insert_data_option="INSERT_ROWS", table_range="A1"))
        _invalidate(worksheet)
    for i, r in enumerate(rows):
        full = {k: _cell(v) for k, v in r.items() if k != "密碼" and _norm_cell(v)}
        log_action("新增", SHEET_LABELS.get(worksheet, worksheet),
                   f"{describe_row(r)}｜{json.dumps(full, ensure_ascii=False, default=str)}", flush=i == len(rows) - 1)
    return len(rows)

def update_row(worksheet, key_col, key, changes):
    """只修改「指定那一列」的指定欄位；找不到或不唯一就不修改"""
    with _get_data_store()["lock"]:
        ws = _book().worksheet(worksheet)
        header = ws.row_values(1)
        missing = [c for c in [key_col, *changes] if c not in header]
        if missing:
            raise ValueError(f"工作表 {worksheet} 缺少欄位 {missing}")
        keys = ws.col_values(header.index(key_col) + 1)
        hits = [i for i, v in enumerate(keys, 1) if i > 1 and str(v).strip() == str(key).strip()]
        if len(hits) != 1:
            raise ValueError("找不到這筆資料（可能已被移除）或編號重複，未做任何修改")
        try:
            before = dict(zip(header, ws.row_values(hits[0])))   # 只為了寫日誌
        except Exception:
            before = {}
        auto_backup(worksheet)
        _retry(lambda: ws.batch_update([{"range": rowcol_to_a1(hits[0], header.index(c) + 1), "values": [[_cell(v)]]}
                         for c, v in changes.items()], value_input_option="RAW"))
        _invalidate(worksheet)
    if DEL_COL in changes:
        action = "刪除"
        detail = json.dumps({k: v for k, v in before.items() if k != "密碼" and v}, ensure_ascii=False)
    elif "密碼" in changes:
        action, detail = "變更密碼", ""
    else:
        action = "修改"
        detail = "；".join(f"{c}：{_norm_cell(before.get(c))} → {_norm_cell(v)}" for c, v in changes.items()
                          if c != PWD_STAMP and _norm_cell(before.get(c)) != _norm_cell(v))
    log_action(action, SHEET_LABELS.get(worksheet, worksheet),
               "｜".join(x for x in [describe_row(before), str(key), detail] if x))

def soft_delete(worksheet, rec_id, user):
    update_row(worksheet, ID_COL, rec_id, {DEL_COL: now_tw().strftime("%Y/%m/%d %H:%M:%S"), DELBY_COL: user})

def prepare_records(df, base_cols):
    """過濾已刪除的紀錄，並以紀錄編號當索引"""
    missing_core = [c for c in base_cols if c != LINK_COL and c not in df.columns]
    if missing_core:
        raise ValueError(f"紀錄工作表缺少欄位 {missing_core}，為保護資料已停止執行")
    df = df.copy()
    for c in [LINK_COL, *META_COLS]:
        if c not in df.columns:
            df[c] = ""
    df = df[df[DEL_COL].map(_norm_cell) == ""]
    df = df.astype(object)
    df.index = [_norm_cell(v) or f"NOID-{n}" for n, v in enumerate(df[ID_COL])]
    return df

# ---------- 資料升級與復原（管理員使用，可重複執行） ----------
def upgrade_record_sheets():
    """補欄位、替舊紀錄補上紀錄編號與指導教師。只寫入空白儲存格"""
    ensure_columns("Records", SUP_RECORD_COLS + META_COLS)
    ensure_columns("Warning_Records", WARN_RECORD_COLS + META_COLS)
    students = read_sheet("Students", ttl=0).dropna(how="all")
    owner = {}
    for _, r in students.iterrows():
        for sub in SUP_SUBJECTS:
            owner[(_norm_cell(r.get("學生姓名")), sub)] = _norm_cell(r.get(f"{sub}_教學者"))
    filled = 0
    with _get_data_store()["lock"]:
        for name in RECORD_SHEETS:
            ws = _book().worksheet(name)
            values = ws.get_all_values()
            header, batch = values[0], []
            for i, row in enumerate(values[1:], start=2):
                rec = dict(zip(header, row))
                if not str(rec.get("學生姓名", "")).strip():
                    continue
                if not str(rec.get(ID_COL, "")).strip():
                    batch.append({"range": rowcol_to_a1(i, header.index(ID_COL) + 1), "values": [[new_record_id()]]})
                    filled += 1
                if name == "Records" and not str(rec.get(TEACHER_COL, "")).strip():
                    t = owner.get((_norm_cell(rec.get("學生姓名")), _norm_cell(rec.get("授課科目"))), "")
                    if t:
                        batch.append({"range": rowcol_to_a1(i, header.index(TEACHER_COL) + 1), "values": [[t]]})
            if batch:
                ws.batch_update(batch, value_input_option="RAW")
            _invalidate(name)
    return filled

def build_recovery_rows(up, current, students=None, diag_date=""):
    """把復原清單／老師填寫表轉成扶助紀錄。必填欄位不齊的列不匯入；已存在的略過"""
    need = ["指導教師(核對用)" if "指導教師(核對用)" in up.columns else TEACHER_COL,
            "授課科目", "學生姓名", "輔導日期", "教學內容摘要", "佐證資料連結"]
    missing = [c for c in need if c not in up.columns]
    if missing:
        raise ValueError(f"清單缺少欄位：{missing}")
    teacher_col = need[0]
    up = _normalize_dates(up.copy())
    def key(r):
        return tuple(_norm_cell(r.get(c)) for c in ["學生姓名", "授課科目", "輔導日期", "教學內容摘要"])
    # 同一學生、科目、日期、摘要的多列視為同一筆，附件合併
    merged = {}
    for _, r in up.iterrows():
        complete = all(_norm_cell(r.get(c)) for c in ["授課科目", "學生姓名", "輔導日期", "教學內容摘要"])
        valid_date = pd.notna(pd.to_datetime(_norm_cell(r.get("輔導日期")), format="%Y/%m/%d", errors="coerce"))
        # 舊版復原清單有同步編號，內容原本就完整；老師填寫表則要求指導教師與附件
        if not complete or not valid_date or _norm_cell(r.get("授課科目")) not in SUP_SUBJECTS:
            continue
        if not _norm_cell(r.get(LINK_COL)) and not (_norm_cell(r.get(teacher_col)) and _norm_cell(r.get("佐證資料連結"))):
            continue
        k = key(r) + (_norm_cell(r.get(LINK_COL)),)
        rec = merged.setdefault(k, dict(r))
        links = [x for v in (rec.get("佐證資料連結"), r.get("佐證資料連結")) for x in _norm_cell(v).split(" / ") if x]
        rec["佐證資料連結"] = " / ".join(dict.fromkeys(links))
    ids = {_norm_cell(v) for v in current[ID_COL]} if ID_COL in current.columns else set()
    keys = {key(r) for _, r in current.iterrows() if not _norm_cell(r.get(ID_COL)).startswith("REC-")}
    scores = {}
    if students is not None:
        for _, r in students.iterrows():
            for sub in SUP_SUBJECTS:
                scores[(_norm_cell(r.get("學生姓名")), sub)] = r.get(f"{sub}_成績", "")
    rows = []
    for k, r in merged.items():
        # 紀錄編號由內容固定推算，同一份清單匯入兩次也不會重複
        seed = k[4] or "|".join(k[:4])
        rid = "REC-" + hashlib.sha1(seed.encode()).hexdigest()[:24]
        if rid in ids or k[:4] in keys:
            continue
        rec = {c: _cell(r.get(c, "")) for c in SUP_RECORD_COLS}
        rec["學年度"] = rec["學年度"] or get_auto_school_year()
        rec["診斷日期"] = rec["診斷日期"] or diag_date
        rec["篩選測驗成績"] = rec["篩選測驗成績"] if _norm_cell(rec["篩選測驗成績"]) else _cell(scores.get((k[0], k[1]), ""))
        for c in ["學年度", "篩選測驗成績"]:
            num = pd.to_numeric(rec[c], errors="coerce")
            if pd.notna(num):
                rec[c] = _cell(float(num))
        rec[ID_COL] = rid
        rec[TEACHER_COL] = _norm_cell(r.get(teacher_col, ""))
        rows.append(rec)
    return rows

def rename_teacher(old_name, new_name):
    with _get_data_store()["lock"]:
        for name in RECORD_SHEETS:
            ws = _book().worksheet(name)
            values = ws.get_all_values()
            if not values or TEACHER_COL not in values[0]:
                continue
            col = values[0].index(TEACHER_COL)
            batch = [{"range": rowcol_to_a1(i, col + 1), "values": [[new_name]]}
                     for i, row in enumerate(values[1:], start=2) if len(row) > col and row[col].strip() == old_name]
            if batch:
                auto_backup(name)
                _retry(lambda: ws.batch_update(batch, value_input_option="RAW"))
                _invalidate(name)
                log_action("更新指導教師姓名", SHEET_LABELS[name], f"{old_name} → {new_name}，{len(batch)} 筆")

def render_data_tools():
    st.subheader("🛠️ 資料升級與遺失紀錄復原")
    st.caption("系統每天第一次修改紀錄或名單前，會自動建立 AutoBak_ 備份分頁（保留 14 天）。")
    if st.button("① 執行資料升級（補欄位與紀錄編號）", key="btn_upgrade"):
        try:
            with st.spinner("升級中..."):
                n = upgrade_record_sheets()
            log_action("執行資料升級", "紀錄工作表", f"補上 {n} 個編號")
            flash(f"✅ 升級完成，補上 {n} 個紀錄編號。")
            st.rerun()
        except Exception as e:
            st.error(f"❌ 升級失敗（可再按一次）：{e}")
    f = st.file_uploader("② 上傳復原清單或老師填寫表（.xlsx）", type=["xlsx"], key="recovery_file")
    if f:
        try:
            up = pd.read_excel(f, sheet_name=0, dtype=str)
            current = read_sheet("Records", ttl=0).dropna(how="all")
            settings = read_sheet("Settings", ttl=0)
            diag = dict(zip(settings["設定項"].map(_norm_cell), settings["設定值"].map(_norm_cell))).get("DiagDate", "")
            rows = build_recovery_rows(up, current, read_sheet("Students", ttl=0).dropna(how="all"), diag)
            st.write(f"清單共 {len(up)} 筆，其中 **{len(rows)} 筆** 可匯入（其餘為必填欄位未齊、或已存在而略過）。")
            if rows:
                st.dataframe(pd.DataFrame(rows).astype(str), use_container_width=True, hide_index=True)
                if st.button(f"✅ 確認匯入 {len(rows)} 筆到扶助紀錄", type="primary", key="btn_recover"):
                    n = append_rows("Records", rows)
                    flash(f"✅ 已復原 {n} 筆扶助紀錄。")
                    st.rerun()
        except Exception as e:
            st.error(f"❌ 無法匯入：{e}")

def archive_and_clear(term):
    """先在試算表伺服器端複製工作表，再只刪掉「已經複製過」的列；期間新增的紀錄會保留"""
    with _get_data_store()["lock"]:
        book = _book()
        titles = {w.title for w in book.worksheets()}
        stamp = now_tw().strftime("%m%d%H%M%S")
        def copy_of(base):
            name = f"{base}_{term}"
            if name in titles:
                name = f"{name}_{stamp}"
            return book.worksheet(base).duplicate(new_sheet_name=name)
        for base in ["Students", "Warning_Students"]:
            copy_of(base)
        users = copy_of("Users")
        header = users.row_values(1)
        if "密碼" in header:   # 備份檔不保存密碼
            col = header.index("密碼") + 1
            n = len(users.col_values(col))
            if n > 1:
                users.batch_clear([f"{rowcol_to_a1(2, col)}:{rowcol_to_a1(n, col)}"])
        copies = {base: copy_of(base) for base in RECORD_SHEETS}   # 全部備份成功才開始刪
        for base, dup in copies.items():
            n = len(dup.get_all_values())
            if n > 1:
                ws = book.worksheet(base)
                ws.add_rows(1)
                ws.delete_rows(2, n)
            _invalidate(base)
        list_archive_sheet_names.clear()
    log_action("學期備份並清空", term)

def refresh_all_data():
    store = _get_data_store()
    with store["lock"]:
        store["data"].clear()

# ==========================================
# 2. 讀取系統設定與狀態初始化
# ==========================================
try:
    df_settings = read_sheet("Settings", ttl=600).dropna(how="all")
    sys_name = df_settings.loc[df_settings['設定項'] == 'SchoolName', '設定值'].values[0] if 'SchoolName' in df_settings['設定項'].values else "文昌國小"
    sys_logo = df_settings.loc[df_settings['設定項'] == 'LogoLink', '設定值'].values[0] if 'LogoLink' in df_settings['設定項'].values else ""
    sys_year = df_settings.loc[df_settings['設定項'] == 'SchoolYear', '設定值'].values[0] if 'SchoolYear' in df_settings['設定項'].values else "114上" 
    sys_date = df_settings.loc[df_settings['設定項'] == 'DiagDate', '設定值'].values[0] if 'DiagDate' in df_settings['設定項'].values else pd.Timestamp.today().strftime("%Y/%m/%d")
except Exception:
    sys_name = "文昌國小"
    sys_logo = ""
    sys_year = "114上"
    sys_date = pd.Timestamp.today().strftime("%Y/%m/%d")

try:
    df_news = read_sheet("News", ttl=600).dropna(how="all")
except Exception:
    df_news = pd.DataFrame(columns=["日期", "標題", "內容"])

if "logged_in" not in st.session_state: st.session_state.logged_in = False
if "user_name" not in st.session_state: st.session_state.user_name = ""
if "user_role" not in st.session_state: st.session_state.user_role = "教師"
if "edit_record_idx" not in st.session_state: st.session_state.edit_record_idx = None
if "edit_record_type" not in st.session_state: st.session_state.edit_record_type = "扶助"
if "record_form_id" not in st.session_state: st.session_state.record_form_id = 0
if "warn_form_id" not in st.session_state: st.session_state.warn_form_id = 0

# 忘記密碼狀態管理
if "reset_mode" not in st.session_state: st.session_state.reset_mode = False
if "reset_code" not in st.session_state: st.session_state.reset_code = ""
if "reset_account" not in st.session_state: st.session_state.reset_account = ""
if "reset_expires" not in st.session_state: st.session_state.reset_expires = 0

show_flash()

# ==========================================
# 畫面區塊 1：登入與忘記密碼介面 (優化首頁視覺與版面)
# ==========================================
if not st.session_state.logged_in:
    apply_bg_color("純白") 
    
    # 方案 C：白色校務識別頁首，直接顯示 Settings 中原有的校徽資料
    st.markdown('<div class="login-home-marker"></div>', unsafe_allow_html=True)
    logo_html = ""
    if isinstance(sys_logo, str) and sys_logo.startswith("data:image"):
        logo_html = f'<img class="login-school-logo" src="{sys_logo}" alt="文昌國小校徽">'
    st.markdown(
        '<div class="login-brand-row">'
        f'{logo_html}'
        '<div class="login-brand">'
        f'<div class="login-school-name">{safe_html_text(str(sys_name).replace("🏫", "").strip())}</div>'
        '<div class="login-school-en">WUN CHANG ELEMENTARY SCHOOL</div>'
        '</div>'
        '</div>',
        unsafe_allow_html=True
    )

    # 公告與登入採左右分欄；完整呈現 News 工作表內所有公告，不再只顯示前三筆
    col_news, col_login = st.columns([1.15, 0.85], gap="large")
    with col_news:
        news_html = [
            '<div class="login-news-panel">',
            '<div class="login-news-heading">最新消息 <span style="font-size:0.72rem;font-weight:500;color:#8490a0;letter-spacing:1px;">NEWS &amp; ANNOUNCEMENTS</span></div>',
            '<div class="login-news-list">'
        ]
        if df_news.empty:
            news_html.append('<div class="login-news-empty">目前尚無公告。</div>')
        else:
            for _, n in df_news.sort_values("日期", ascending=False).iterrows():
                news_html.append(
                    '<div class="news-item-card">'
                    '<div class="news-item-title-wrap">'
                    f'<span class="news-item-title">{safe_html_text(n.get("標題", ""))}</span>'
                    f'<span class="news-item-date">{safe_html_text(n.get("日期", ""))}</span>'
                    '</div>'
                    f'<div class="news-item-body">{safe_html_text(n.get("內容", ""))}</div>'
                    '</div>'
                )
        news_html.extend(['</div>', '</div>'])
        st.markdown("".join(news_html), unsafe_allow_html=True)

    with col_login:
        
        # 模式 1：標準登入
        if not st.session_state.reset_mode:
            st.markdown("""
                <div class="login-header">
                    <div class="login-icon">🔒</div>
                    <h3 class="login-title">使用者登入</h3>
                    <div class="login-subtitle">請輸入您的帳號與密碼</div>
                </div>
            """, unsafe_allow_html=True)
            
            do_login = False
            matched_user_name = ""
            matched_user_role = "教師"
            
            with st.form("login_form"):
                login_account = st.text_input("帳號", placeholder="請輸入使用者帳號")
                login_password = st.text_input("密碼", type="password", placeholder="請輸入密碼")
                submit_login = st.form_submit_button("登入系統", use_container_width=True, type="primary")
                
                if submit_login:
                    lock_key = f"login:{login_account.strip()}"
                    if is_locked(lock_key):
                        st.error("❌ 嘗試次數過多，請 10 分鐘後再試。")
                    else:
                        try:
                            df_users = read_sheet("Users", ttl=0).dropna(how="all")
                            user_match = df_users[df_users['帳號'].map(_norm_cell) == login_account.strip()]
                            if len(user_match) == 1 and verify_password(login_password, user_match.iloc[0]['密碼']):
                                info = user_match.iloc[0]
                                if info.get('狀態', '啟用') == '停用':
                                    log_action("登入失敗", "帳號已停用", account=login_account.strip())
                                    st.error("❌ 此帳號已被停用，請聯絡系統管理員。")
                                else:
                                    clear_attempts(lock_key)
                                    do_login = True
                                    matched_user_name = info['姓名']
                                    matched_user_role = info.get('權限', '教師')
                                    st.session_state.user_account = login_account.strip()
                                    st.session_state.must_change = bool(password_problem(login_password.strip(), login_account.strip())) or not _norm_cell(info.get(PWD_STAMP, ""))
                                    if not is_hashed(info['密碼']):
                                        try:
                                            update_row("Users", "帳號", login_account.strip(), {"密碼": hash_password(login_password.strip())})
                                        except Exception:
                                            pass   # 下次登入再轉換
                            else:
                                add_attempt(lock_key)
                                log_action("登入失敗", "帳號或密碼錯誤", account=login_account.strip())
                                st.error("❌ 帳號或密碼錯誤")
                        except Exception as e:
                            st.error(f"連線失敗：{e}")

            # 忘記密碼觸發按鈕
            c_left, c_center, c_right = st.columns([1, 2, 1])
            with c_center:
                if st.button("🔑 忘記密碼？點此寄送驗證碼重置", use_container_width=True):
                    st.session_state.reset_mode = True
                    st.rerun()

            if do_login:
                st.session_state.logged_in = True
                st.session_state.user_name = matched_user_name
                st.session_state.user_role = matched_user_role
                log_action("登入系統")
                flash(f"歡迎回來，{matched_user_name}！", icon="👋")
                st.rerun()
                
        # 模式 2：忘記密碼與驗證碼重置
        else:
            st.markdown("""
                <div class="login-header">
                    <div class="login-icon">🔑</div>
                    <h3 class="login-title">重置密碼</h3>
                    <div class="login-subtitle">請輸入您的帳號或 Email 獲取驗證碼</div>
                </div>
            """, unsafe_allow_html=True)
            
            if not st.session_state.reset_code:
                # 步驟 1：輸入帳號/Email 寄發驗證碼
                with st.form("send_code_form"):
                    input_acc_or_email = st.text_input("帳號或註冊 Email", placeholder="例如: teacher01 或 teacher@school.edu.tw")
                    btn_send_code = st.form_submit_button("✉️ 寄送驗證碼", use_container_width=True, type="primary")
                    
                    if btn_send_code:
                        if not input_acc_or_email:
                            st.warning("⚠️ 請輸入帳號或 Email！")
                        elif is_locked(f"mail:{input_acc_or_email}", limit=3):
                            st.error("❌ 寄送次數過多，請 10 分鐘後再試。")
                        else:
                            add_attempt(f"mail:{input_acc_or_email}")
                            log_action("申請重設密碼", input_acc_or_email, account="（未登入）")
                            try:
                                df_users = read_sheet("Users", ttl=120).dropna(how="all")
                                u_match = df_users[(df_users['帳號'].map(_norm_cell) == input_acc_or_email.strip()) | (df_users['Email'] == input_acc_or_email.strip())]
                                target_email = _norm_cell(u_match.iloc[0].get('Email', '')) if not u_match.empty else ""
                                v_code = ''.join(secrets.choice(string.digits) for _ in range(6))
                                if target_email:
                                    user_info = u_match.iloc[0]
                                    subject = f"[{sys_name}] 密碼重置認證碼"
                                    body = f"{user_info['姓名']} 老師您好：\n\n您正在進行密碼重置，您的驗證碼為：【 {v_code} 】\n驗證碼 10 分鐘內有效。\n\n若非本人操作請忽略此信件。"
                                    with st.spinner("正在傳送驗證碼至信箱..."):
                                        send_mail(target_email, subject, body)
                                # 無論帳號是否存在都顯示相同訊息，避免被用來探測帳號
                                st.session_state.reset_code = v_code
                                st.session_state.reset_account = _norm_cell(u_match.iloc[0]['帳號']) if target_email else ""
                                st.session_state.reset_expires = time.time() + 600
                                st.rerun()
                            except Exception:
                                st.error("❌ 郵件寄送失敗，請稍後再試。")
            else:
                # 步驟 2：輸入驗證碼與新密碼
                st.info("若帳號存在且已設定 Email，驗證碼已寄出。沒收到請洽系統管理員。")
                with st.form("verify_code_form"):
                    user_code = st.text_input("輸入 6 位數驗證碼", max_chars=6)
                    new_pwd = st.text_input("設定新密碼", type="password")
                    new_pwd_confirm = st.text_input("再次確認新密碼", type="password")
                    btn_submit_reset = st.form_submit_button("💾 重置密碼並登入", use_container_width=True, type="primary")
                    
                    if btn_submit_reset:
                        reset_key = f"reset:{st.session_state.reset_account}"
                        if time.time() > st.session_state.reset_expires:
                            st.error("❌ 驗證碼已過期，請返回重新寄送。")
                        elif is_locked(reset_key):
                            st.error("❌ 嘗試次數過多，請 10 分鐘後再試。")
                        elif not st.session_state.reset_account or not hmac.compare_digest(user_code.encode(), st.session_state.reset_code.encode()):
                            add_attempt(reset_key)
                            st.error("❌ 驗證碼錯誤，請重新確認！")
                        elif password_problem(new_pwd, st.session_state.reset_account):
                            st.warning("⚠️ " + password_problem(new_pwd, st.session_state.reset_account))
                        elif new_pwd != new_pwd_confirm:
                            st.error("❌ 兩次輸入的新密碼不一致！")
                        else:
                            try:
                                save_password(st.session_state.reset_account, new_pwd.strip())
                                clear_attempts(f"login:{st.session_state.reset_account}")
                                flash("🎉 密碼已成功變更！請回登入頁面進行登入。")
                                st.session_state.reset_mode = False
                                st.session_state.reset_code = ""
                                st.session_state.reset_account = ""
                                st.rerun()
                            except Exception as e:
                                st.error(f"❌ 密碼更新失敗：{e}")
                                
            # 返回登入按鈕
            if st.button("⬅️ 返回登入頁面", use_container_width=True):
                st.session_state.reset_mode = False
                st.session_state.reset_code = ""
                st.session_state.reset_account = ""
                st.rerun()
                

    # 取得超級管理者的 Email 並在頁尾加上 mailto 連結
    admin_email = ""
    try:
        df_users_footer = read_sheet("Users", ttl=600).dropna(how="all")
        admin_match = df_users_footer[df_users_footer['權限'].isin(['超級管理者', '管理者'])]
        if not admin_match.empty and 'Email' in admin_match.columns:
            valid_emails = admin_match['Email'].dropna().tolist()
            if valid_emails:
                admin_email = str(valid_emails[0]).strip()
    except Exception:
        admin_email = ""
        
    footer_unit_html = f'<a href="mailto:{_html.escape(admin_email, quote=True)}">系統管理單位</a>' if admin_email else "系統管理單位"

    # 頁尾資訊
    st.markdown(f"""
        <div class="sys-footer">
            臺中市北屯區文昌國民小學<br>
            學習扶助教學輔導登錄平台 | {footer_unit_html}
        </div>
    """, unsafe_allow_html=True)

# ==========================================
# 畫面區塊 2：系統主畫面
# ==========================================
else:
    col_logo, col_title, col_btn = st.columns([1, 8, 2])
    with col_logo:
        if sys_logo and sys_logo.startswith("data:image"): st.image(sys_logo, width=60)
    with col_title:
        clean_sys_name = sys_name.replace("🏫", "").strip() 
        st.title(clean_sys_name)
        st.write(f"👤 登入者：**{st.session_state.user_name}** | 🛡️ 權限：**{st.session_state.user_role}**")
    with col_btn:
        st.write("") 
        if st.button("🔄 重新載入資料", use_container_width=True, help="若您剛在 Google 試算表直接修改了資料，可按此立即更新"):
            refresh_all_data()
            st.rerun()
        if st.button("🚪 登出系統", use_container_width=True):
            log_action("登出系統")
            for key in list(st.session_state.keys()): del st.session_state[key]
            st.rerun() 

    st.markdown("---")

    try:
        df_users = read_sheet("Users", ttl=600).dropna(how="all")
        if '狀態' not in df_users.columns: df_users['狀態'] = '啟用'
            
        # 每次操作都確認帳號仍有效（停用或改權限會在一分鐘內生效）
        me = read_sheet("Users", ttl=60).dropna(how="all")
        me = me[me['帳號'].map(_norm_cell) == st.session_state.get("user_account", "")]
        if me.empty or me.iloc[0].get('狀態', '啟用') == '停用':
            for key in list(st.session_state.keys()): del st.session_state[key]
            st.rerun()
        st.session_state.user_role = me.iloc[0].get('權限', '教師')

        if st.session_state.get("must_change"):
            st.warning(f"🔐 為了帳號安全，請修改密碼，或重新輸入您要使用的密碼（至少 {MIN_PWD_LEN} 碼，不可與帳號相同）。完成後才能繼續使用。")
            with st.form("force_change_form"):
                p1 = st.text_input("新密碼（或重新輸入目前密碼）", type="password")
                p2 = st.text_input("再次確認新密碼", type="password")
                if st.form_submit_button("💾 儲存新密碼", type="primary"):
                    problem = password_problem(p1.strip(), st.session_state.user_account)
                    if problem: st.error("❌ " + problem)
                    elif p1 != p2: st.error("❌ 兩次輸入的新密碼不一致！")
                    else:
                        save_password(st.session_state.user_account, p1.strip())
                        st.session_state.must_change = False
                        flash("✅ 密碼已更新！")
                        st.rerun()
            st.stop()

        df_students = read_sheet("Students", ttl=600).dropna(how="all")
        # 紀錄工作表快取時間縮短；讀取失敗時直接停止，絕不以空表代替
        raw_records = read_sheet("Records", ttl=60).dropna(how="all")
        raw_warn_records = read_sheet("Warning_Records", ttl=60).dropna(how="all")
        if any(c not in raw.columns for raw in (raw_records, raw_warn_records) for c in META_COLS):
            if st.session_state.user_role in ADMIN_ROLES:
                st.warning("⚠️ 資料表需要升級後才能使用。請先備份試算表，再按下方按鈕。")
                render_data_tools()
            else:
                st.info("🛠️ 系統資料升級中，請稍後再試。")
            st.stop()
        df_records = prepare_records(raw_records, SUP_RECORD_COLS)
        df_warn_records = prepare_records(raw_warn_records, WARN_RECORD_COLS)

        df_warn_students = read_sheet("Warning_Students", ttl=600).dropna(how="all")
        for col in WARN_STUDENT_COLS:
            if col not in df_warn_students.columns:
                df_warn_students[col] = ""

        # ==================================================
        # 動態分頁選單生成 (策略一：依據細分角色授權)
        # ==================================================
        cur_role = st.session_state.user_role
        tabs_list = ["✍️ 新增輔導紀錄", "🗂️ 個人紀錄回顧", "🕰️ 歷史紀錄查詢", "⚙️ 個人設定"]
        
        has_report_access = cur_role in ["管理者", "超級管理者", "扶助承辦人", "預警承辦人"]
        has_sys_settings_access = cur_role in ["管理者", "超級管理者"]
        
        if has_report_access:
            tabs_list.extend(["📊 學生報表", "👨‍🏫 教師報表"])
        if has_sys_settings_access:
            tabs_list.append("⚙️ 系統設定")
        has_roster_upload_access = cur_role in ["扶助承辦人", "預警承辦人"]
        if has_roster_upload_access:
            tabs_list.append("📥 學生名單匯入")
        
        # 改用單選導覽：只執行目前所選功能的程式碼（st.tabs 每次都會把所有分頁全部執行一遍）
        active_tab = st.radio("功能選單", tabs_list, horizontal=True, key="main_nav", label_visibility="collapsed")
        if st.session_state.get("last_tab") != active_tab:
            st.session_state.last_tab = active_tab
            log_action("開啟頁面", active_tab, flush=False)
        st.markdown("---")

        # ==================================================
        # 分頁 1：✍️ 新增輔導紀錄
        # ==================================================
        if active_tab == tabs_list[0]:
            render_dual_retry_box()
            dual_triples = get_dual_triples(df_students, df_warn_students, st.session_state.user_name)
            sys_mode = st.radio("🔍 請選擇欲填報的輔導系統：", ["📚 學習扶助系統", "⚠️ 學習預警系統"], horizontal=True)
            if not dual_triples:
                st.caption("ℹ️ 同步登錄：目前沒有同時屬於扶助與預警對象的學生（需同一位學生、同一科目，且兩個系統的教學者都是您）。符合條件的學生會標示 🔗。")
            st.markdown("---")
            
            if sys_mode == "📚 學習扶助系統":
                st.subheader("📚 新增學習扶助紀錄")
                teacher_students = []
                sup_dual = set()
                for _, row in df_students.iterrows():
                    for sub in SUP_SUBJECTS:
                        if str(row.get(f'{sub}_教學者', '')).strip() == st.session_state.user_name:
                            ts = f"{row['學生姓名']} - {sub}"
                            teacher_students.append(ts)
                            if (_norm_cell(row['學生姓名']), sub) in dual_triples:
                                sup_dual.add(ts)
                
                if not teacher_students:
                    st.info("您目前沒有被指派負責的扶助學生。")
                    apply_bg_color("預設") 
                else:
                    render_target_checkboxes(teacher_students, st.session_state.record_form_id, frozenset(sup_dual))
                    selected_st_subs = [ts for ts in teacher_students if st.session_state.get(f"add_chk_{ts}_{st.session_state.record_form_id}", False)]
                    if sup_dual:
                        st.caption("🔗 標示 🔗 的學生同時也是【學習預警】對象（同學生、同科目、同一位教學者），可在下方選擇是否同步登錄到預警系統，免重複填寫。")
                            
                    with st.form(key=f"record_form_{st.session_state.record_form_id}", clear_on_submit=False):
                        c1, c2 = st.columns(2)
                        with c1:
                            counsel_term = get_auto_school_year()
                            st.info(f"⏳ **(系統帶入) 教學輔導學年度：** {counsel_term}")
                            st.info(f"📋 **(系統帶入) 診斷日期：** {sys_date}")
                            counsel_date = st.date_input("🗓️ 實際輔導日期", value=pd.Timestamp.today().date())
                        with c2:
                            summary = st.text_input("教學摘要 (代碼)")
                            strategy = st.multiselect("輔導策略", COMMON_STRATEGIES)
                            status = st.radio("學習狀況", COMMON_STATUS)
                        p_link = st.text_input("佐證網址 (選填)")
                        u_files = st.file_uploader("上傳佐證檔案 (最多三個)", type=["png", "jpg", "jpeg", "pdf", "docx"], accept_multiple_files=True)
                        
                        do_sync = False
                        if sup_dual:
                            sync_choice = st.radio("🔗 同步登錄（僅適用於標示 🔗 的學生）",
                                                   ["只登錄在學習扶助", "同時登錄到學習預警（共用同一份內容與佐證）"], horizontal=True)
                            do_sync = sync_choice.startswith("同時")
                        
                        if st.form_submit_button("💾 儲存紀錄"):
                            if not selected_st_subs: st.warning("⚠️ 請至少勾選一位輔導對象！")
                            elif not summary: st.warning("⚠️ 教學摘要為必填！")
                            elif not p_link and not u_files: st.warning("⚠️ 必須填寫「佐證網址」或上傳「佐證檔案」！")
                            elif p_link and not p_link.strip().lower().startswith(("http://", "https://")): st.warning("⚠️ 佐證網址必須以 http:// 或 https:// 開頭！")
                            else:
                                with st.spinner('上傳資料中...'):
                                    p_entries = []
                                    if p_link: p_entries.append(f"連結: {p_link}")
                                    p_entries += upload_all(u_files, f"{counsel_date:%Y%m%d}_{st.session_state.user_name}")
                                    
                                    new_records_list = []
                                    new_warn_rows = []
                                    for st_sub in selected_st_subs:
                                        sel_stu, sel_sub = st_sub.split(" - ")
                                        stu_score = 0
                                        stu_data = df_students[df_students['學生姓名'] == sel_stu]
                                        if not stu_data.empty:
                                            score_col_name = f"{sel_sub}_成績"
                                            if score_col_name in stu_data.columns:
                                                val = stu_data.iloc[0].get(score_col_name, 0)
                                                if pd.notna(val): stu_score = val
                                                
                                        rec = {
                                            "學年度": counsel_term, "授課科目": sel_sub, "學生姓名": sel_stu,
                                            "篩選測驗成績": stu_score, "教學內容摘要": summary, "教學輔導策略": ", ".join(strategy),
                                            "學習狀況": status, "診斷日期": sys_date, "輔導日期": counsel_date.strftime("%Y/%m/%d"),
                                            "佐證資料連結": " / ".join(p_entries),
                                            ID_COL: new_record_id(), TEACHER_COL: st.session_state.user_name
                                        }
                                        if do_sync and st_sub in sup_dual:
                                            lid = new_link_id()
                                            rec[LINK_COL] = lid
                                            new_warn_rows.append({
                                                "學年度": counsel_term, "預警科目": sel_sub, "學生姓名": sel_stu,
                                                "輔導內容摘要": summary, "教學輔導策略": ", ".join(strategy),
                                                "學習狀況": status, "填報日期": sys_date, "輔導日期": counsel_date.strftime("%Y/%m/%d"),
                                                "指導教師": st.session_state.user_name,
                                                "佐證資料連結": " / ".join(p_entries), LINK_COL: lid, ID_COL: new_record_id()
                                            })
                                        new_records_list.append(rec)
                                    
                                    primary_ok = True
                                    try:
                                        append_rows("Records", new_records_list)
                                    except Exception as e:
                                        primary_ok = False
                                        log_action("儲存失敗", "輔導紀錄", str(e))
                                        st.error(f"❌ 【學習扶助】紀錄儲存失敗，本次資料**均未寫入**（包含預警同步紀錄）。請稍後再按一次「儲存紀錄」。\n\n錯誤訊息：{e}")
                                    
                                    if primary_ok:
                                        sync_failed = False
                                        if new_warn_rows:
                                            try:
                                                append_rows("Warning_Records", new_warn_rows)
                                            except Exception as e:
                                                sync_failed = True
                                                st.session_state.dual_retry = {"sheet": "Warning_Records", "label": "學習預警", "done_label": "學習扶助",
                                                                               "rows": new_warn_rows, "error": str(e)}
                                        st.session_state.record_form_id += 1 
                                        if not sync_failed:
                                            msg = f'✅ 已成功儲存 {len(new_records_list)} 筆扶助紀錄！'
                                            if new_warn_rows: msg = f'✅ 已成功儲存 {len(new_records_list)} 筆扶助紀錄，並同步登錄 {len(new_warn_rows)} 筆預警紀錄！'
                                            flash(msg, icon='🎉')
                                        st.rerun()
                                    
            else:
                apply_bg_color("預設")
                st.subheader("⚠️ 新增學習預警紀錄")
                
                my_warn_subjects = []
                for sub in WARN_SUBJECTS:
                    teacher_col = f"{sub}教學者"
                    if teacher_col in df_warn_students.columns:
                        if (df_warn_students[teacher_col].astype(str).str.strip() == st.session_state.user_name).any():
                            my_warn_subjects.append(sub)
                
                if not my_warn_subjects:
                    st.info("目前沒有分配給您的預警學生名單。")
                else:
                    selected_warn_subject = st.selectbox("📌 步驟一：請選擇本次輔導的預警科目", my_warn_subjects)
                    
                    teacher_col = f"{selected_warn_subject}教學者"
                    df_target_students = df_warn_students[df_warn_students[teacher_col].astype(str).str.strip() == st.session_state.user_name]
                    warn_opt_map = {}
                    for _, r in df_target_students.iterrows():
                        cls_n, stu_n = _norm_cell(r['班別']), _norm_cell(r['學生姓名'])
                        is_dual = (stu_n, selected_warn_subject) in dual_triples
                        label = f"{r['學生姓名']} ({r['班別']})" + (" 🔗" if is_dual else "")
                        warn_opt_map[label] = (cls_n, stu_n, is_dual)
                    student_options = list(warn_opt_map.keys())
                    any_dual = any(v[2] for v in warn_opt_map.values())
                    if any_dual:
                        st.caption("🔗 標示 🔗 的學生同時也是【學習扶助】對象（同學生、同科目、同一位教學者），可在表單中選擇是否同步登錄到扶助系統，免重複填寫。")
                    
                    with st.form(f"warning_record_form_{st.session_state.warn_form_id}", clear_on_submit=False):
                        st.markdown(f"**📌 步驟二：請選擇參與輔導的【{selected_warn_subject}】預警學生 (可多選)：**")
                        selected_warn_students = []
                        warn_chk_cols = st.columns(4)
                        for i, opt in enumerate(student_options):
                            if warn_chk_cols[i % 4].checkbox(opt, key=f"warn_chk_{selected_warn_subject}_{opt}_{st.session_state.warn_form_id}"):
                                selected_warn_students.append(opt)
                        
                        c1, c2 = st.columns(2)
                        with c1:
                            counsel_term = get_auto_school_year()
                            st.info(f"⏳ **(系統帶入) 教學輔導學年度：** {counsel_term}")
                            counsel_date = st.date_input("🗓️ 實際輔導日期", value=pd.Timestamp.today().date())
                        with c2:
                            summary = st.text_input("輔導內容摘要 / 觀察紀錄")
                            strategy = st.multiselect("輔導策略", COMMON_STRATEGIES)
                            status = st.radio("學習狀況", COMMON_STATUS)
                        
                        p_link = st.text_input("佐證網址 (選填)")
                        u_files = st.file_uploader("上傳佐證檔案 (最多三個)", type=["png", "jpg", "jpeg", "pdf", "docx"], accept_multiple_files=True)
                        
                        do_sync = False
                        if any_dual:
                            sync_choice = st.radio("🔗 同步登錄（僅適用於標示 🔗 的學生）",
                                                   ["只登錄在學習預警", "同時登錄到學習扶助（共用同一份內容與佐證）"], horizontal=True)
                            do_sync = sync_choice.startswith("同時")
                        
                        if st.form_submit_button("💾 批次儲存預警紀錄"):
                            sync_targets = [s for s in selected_warn_students if warn_opt_map[s][2]] if do_sync else []
                            if not selected_warn_students: st.warning("⚠️ 請至少選擇一位學生！")
                            elif not summary: st.warning("⚠️ 輔導內容摘要為必填！")
                            elif p_link and not p_link.strip().lower().startswith(("http://", "https://")): st.warning("⚠️ 佐證網址必須以 http:// 或 https:// 開頭！")
                            elif sync_targets and not p_link and not u_files: st.warning("⚠️ 同步登錄到學習扶助時，必須填寫「佐證網址」或上傳「佐證檔案」！")
                            else:
                                with st.spinner('上傳資料中...'):
                                    p_entries = []
                                    if p_link: p_entries.append(f"連結: {p_link}")
                                    p_entries += upload_all(u_files, f"{counsel_date:%Y%m%d}_{st.session_state.user_name}")
                                    
                                    new_warn_records = []
                                    new_sup_rows = []
                                    for stu_info in selected_warn_students:
                                        cls_n, name, is_dual = warn_opt_map[stu_info]
                                        rec = {
                                            "學年度": counsel_term, 
                                            "預警科目": selected_warn_subject, 
                                            "學生姓名": name,
                                            "輔導內容摘要": summary, 
                                            "教學輔導策略": ", ".join(strategy),
                                            "學習狀況": status, 
                                            "填報日期": sys_date, 
                                            "輔導日期": counsel_date.strftime("%Y/%m/%d"),
                                            "指導教師": st.session_state.user_name,
                                            "佐證資料連結": " / ".join(p_entries),
                                            ID_COL: new_record_id()
                                        }
                                        if do_sync and is_dual:
                                            lid = new_link_id()
                                            rec[LINK_COL] = lid
                                            stu_score = 0
                                            sd = df_students[df_students['學生姓名'] == name]
                                            if '班別' in sd.columns and not sd.empty:
                                                sd_cls = sd[sd['班別'].map(_norm_cell) == cls_n]
                                                if not sd_cls.empty: sd = sd_cls
                                            score_col_name = f"{selected_warn_subject}_成績"
                                            if not sd.empty and score_col_name in sd.columns:
                                                val = sd.iloc[0].get(score_col_name, 0)
                                                if pd.notna(val): stu_score = val
                                            new_sup_rows.append({
                                                "學年度": counsel_term, "授課科目": selected_warn_subject, "學生姓名": name,
                                                "篩選測驗成績": stu_score, "教學內容摘要": summary, "教學輔導策略": ", ".join(strategy),
                                                "學習狀況": status, "診斷日期": sys_date, "輔導日期": counsel_date.strftime("%Y/%m/%d"),
                                                "佐證資料連結": " / ".join(p_entries), LINK_COL: lid,
                                                ID_COL: new_record_id(), TEACHER_COL: st.session_state.user_name
                                            })
                                        new_warn_records.append(rec)
                                    
                                    primary_ok = True
                                    try:
                                        append_rows("Warning_Records", new_warn_records)
                                    except Exception as e:
                                        primary_ok = False
                                        log_action("儲存失敗", "輔導紀錄", str(e))
                                        st.error(f"❌ 【學習預警】紀錄儲存失敗，本次資料**均未寫入**（包含扶助同步紀錄）。請稍後再按一次「批次儲存預警紀錄」。\n\n錯誤訊息：{e}")
                                    
                                    if primary_ok:
                                        sync_failed = False
                                        if new_sup_rows:
                                            try:
                                                append_rows("Records", new_sup_rows)
                                            except Exception as e:
                                                sync_failed = True
                                                st.session_state.dual_retry = {"sheet": "Records", "label": "學習扶助", "done_label": "學習預警",
                                                                               "rows": new_sup_rows, "error": str(e)}
                                        st.session_state.warn_form_id += 1
                                        if not sync_failed:
                                            msg = f'✅ 已成功批次儲存 {len(new_warn_records)} 筆預警紀錄！'
                                            if new_sup_rows: msg = f'✅ 已成功批次儲存 {len(new_warn_records)} 筆預警紀錄，並同步登錄 {len(new_sup_rows)} 筆扶助紀錄！'
                                            flash(msg, icon='🎉')
                                        st.rerun()

        # ==================================================
        # 分頁 2：🗂️ 個人紀錄回顧
        # ==================================================
        if active_tab == tabs_list[1]:
            if st.session_state.edit_record_idx is None:
                rev_mode = st.radio("🔍 選擇查詢範圍：", ["📚 學習扶助系統", "⚠️ 學習預警系統"], horizontal=True, key="rev_mode")
                st.markdown("---")
                sup_link_ids = link_id_set(df_records)
                warn_link_ids = link_id_set(df_warn_records)

                # ---- 刪除有「同步登錄」對應紀錄的資料：詢問要同時刪除或只刪除這一筆 ----
                pend = st.session_state.get("pending_delete")
                if pend:
                    is_sup_rec = pend["type"] == "扶助"
                    src_df, oth_df = (df_records, df_warn_records) if is_sup_rec else (df_warn_records, df_records)
                    src_sheet, oth_sheet = ("Records", "Warning_Records") if is_sup_rec else ("Warning_Records", "Records")
                    src_label, oth_label = ("學習扶助", "學習預警") if is_sup_rec else ("學習預警", "學習扶助")
                    if pend["idx"] not in src_df.index or rec_signature(src_df.loc[pend["idx"]]) != pend["sig"]:
                        st.session_state.pop("pending_delete", None)
                        st.warning("⚠️ 該筆紀錄已變動或不存在，已取消刪除。請重新操作。")
                    else:
                        row_p = src_df.loc[pend["idx"]]
                        partner_idx = find_linked_idx(oth_df, row_p.get(LINK_COL, ""))
                        if not partner_idx:
                            st.session_state.pop("pending_delete", None)
                            st.info("ℹ️ 另一系統的對應紀錄已不存在，請重新按一次「刪除」。")
                        else:
                            st.warning(f"🔗 您要刪除的【{src_label}】紀錄（{row_p['學生姓名']}｜{_norm_cell(row_p.get('輔導日期', ''))}）有同步登錄的【{oth_label}】紀錄（{len(partner_idx)} 筆），請選擇：")
                            bd1, bd2, bd3 = st.columns(3)
                            do_both = bd1.button(f"🗑️ 同時刪除兩筆（{src_label}＋{oth_label}）", key="pend_del_both", use_container_width=True)
                            do_one = bd2.button("🗑️ 只刪除這一筆", key="pend_del_one", use_container_width=True)
                            do_cancel = bd3.button("↩️ 取消", key="pend_del_cancel", use_container_width=True)
                            if do_cancel:
                                st.session_state.pop("pending_delete", None)
                                st.rerun()
                            if do_one or do_both:
                                src_ok, src_err, oth_err = True, None, None
                                try:
                                    soft_delete(src_sheet, pend["idx"], st.session_state.user_name)
                                except Exception as e:
                                    src_ok, src_err = False, e
                                if not src_ok:
                                    st.error(f"❌ 【{src_label}】紀錄刪除失敗，**未刪除任何資料**。錯誤訊息：{src_err}")
                                else:
                                    if do_both:
                                        try:
                                            for pid in partner_idx:
                                                soft_delete(oth_sheet, pid, st.session_state.user_name)
                                        except Exception as e:
                                            oth_err = e
                                    st.session_state.pop("pending_delete", None)
                                    if oth_err:
                                        st.session_state["_sticky_error"] = f"⚠️ 【{src_label}】紀錄已刪除，但【{oth_label}】對應紀錄**刪除失敗**：{oth_err}。請至「個人紀錄回顧」切換到【{oth_label}】手動刪除。"
                                    elif do_both:
                                        flash(f"✅ 已同時刪除【{src_label}】與【{oth_label}】的紀錄！", icon="🗑️")
                                    else:
                                        flash(f"✅ 已刪除這一筆【{src_label}】紀錄（【{oth_label}】對應紀錄保留）。", icon="🗑️")
                                    st.rerun()
                
                if rev_mode == "📚 學習扶助系統":
                    st.subheader("🗂️ 您的學習扶助紀錄")
                    my_records = df_records[own_sup_mask(df_records, df_students, st.session_state.user_name)]
                    if my_records.empty: st.info("尚無相關紀錄")
                    else:
                        _lim = st.session_state.get("_lim_sup", 30)
                        _recs_sorted = my_records.sort_values("輔導日期", ascending=False)
                        for idx, row in _recs_sorted.head(_lim).iterrows():
                            with st.expander(f"📅 {row.get('輔導日期', row.get('診斷日期', ''))} | {row['學生姓名']} ({row['授課科目']}) - {row['教學內容摘要']}"):
                                if _norm_cell(row.get(LINK_COL, "")) in warn_link_ids: st.caption("🔗 此紀錄已同步登錄於【學習預警】")
                                st.markdown(f"- **教學輔導時間：** {row.get('學年度', '未註記')}\n- **輔導日期：** {row.get('輔導日期', '未註記')}\n- **診斷日期：** {row['診斷日期']}\n- **篩選成績：** {row['篩選測驗成績']}\n- **策略：** {row['教學輔導策略']}\n- **狀況：** {row['學習狀況']}")
                                p_data = str(row['佐證資料連結'])
                                if p_data and p_data != "nan":
                                    st.markdown("---")
                                    st.markdown(evidence_links_html(p_data), unsafe_allow_html=True)
                                
                                st.markdown("---")
                                col_space, col_edit, col_del = st.columns([6, 1, 1])
                                with col_edit:
                                    if st.button("✏️ 編輯", key=f"btn_edit_sup_{idx}"):
                                        st.session_state.edit_record_idx = idx
                                        st.session_state.edit_record_type = "扶助"
                                        st.rerun()
                                with col_del:
                                    if st.button("🗑️ 刪除", key=f"btn_del_sup_{idx}"):
                                        if _norm_cell(row.get(LINK_COL, "")) in warn_link_ids and find_linked_idx(df_warn_records, row.get(LINK_COL, "")):
                                            st.session_state["pending_delete"] = {"type": "扶助", "idx": idx, "sig": rec_signature(row)}
                                            st.rerun()
                                        else:
                                            soft_delete("Records", idx, st.session_state.user_name)
                                            flash("✅ 紀錄已成功刪除！", icon="🗑️")
                                            st.rerun()
                                        
                        if len(_recs_sorted) > _lim:
                            if st.button(f"⬇️ 顯示更多（目前顯示 {_lim} / 共 {len(_recs_sorted)} 筆）", key="more_sup"):
                                st.session_state["_lim_sup"] = _lim + 30
                                st.rerun()
                else:
                    st.subheader("🗂️ 您的學習預警紀錄")
                    my_warn_records = df_warn_records[df_warn_records['指導教師'] == st.session_state.user_name]
                    if my_warn_records.empty: st.info("尚無相關紀錄")
                    else:
                        _lim = st.session_state.get("_lim_warn", 30)
                        _recs_sorted = my_warn_records.sort_values("輔導日期", ascending=False)
                        for idx, row in _recs_sorted.head(_lim).iterrows():
                            with st.expander(f"📅 {row.get('輔導日期', '')} | {row['學生姓名']} ({row['預警科目']}) - {row['輔導內容摘要']}"):
                                if _norm_cell(row.get(LINK_COL, "")) in sup_link_ids: st.caption("🔗 此紀錄已同步登錄於【學習扶助】")
                                st.markdown(f"- **學年度：** {row.get('學年度', '未註記')}\n- **輔導日期：** {row.get('輔導日期', '未註記')}\n- **策略：** {row['教學輔導策略']}\n- **狀況：** {row['學習狀況']}")
                                p_data = str(row['佐證資料連結'])
                                if p_data and p_data != "nan":
                                    st.markdown("---")
                                    st.markdown(evidence_links_html(p_data), unsafe_allow_html=True)
                                
                                st.markdown("---")
                                col_space, col_edit, col_del = st.columns([6, 1, 1])
                                with col_edit:
                                    if st.button("✏️ 編輯", key=f"btn_edit_warn_{idx}"):
                                        st.session_state.edit_record_idx = idx
                                        st.session_state.edit_record_type = "預警"
                                        st.rerun()
                                with col_del:
                                    if st.button("🗑️ 刪除", key=f"btn_del_warn_{idx}"):
                                        if _norm_cell(row.get(LINK_COL, "")) in sup_link_ids and find_linked_idx(df_records, row.get(LINK_COL, "")):
                                            st.session_state["pending_delete"] = {"type": "預警", "idx": idx, "sig": rec_signature(row)}
                                            st.rerun()
                                        else:
                                            soft_delete("Warning_Records", idx, st.session_state.user_name)
                                            flash("✅ 預警紀錄已刪除！", icon="🗑️")
                                            st.rerun()

                        if len(_recs_sorted) > _lim:
                            if st.button(f"⬇️ 顯示更多（目前顯示 {_lim} / 共 {len(_recs_sorted)} 筆）", key="more_warn"):
                                st.session_state["_lim_warn"] = _lim + 30
                                st.rerun()
            else:
                edit_idx = st.session_state.edit_record_idx
                rec_type = st.session_state.edit_record_type
                
                if rec_type == "扶助":
                    if edit_idx not in df_records.index or str(edit_idx).startswith("NOID-"):
                        st.session_state.edit_record_idx = None ; st.rerun()
                    edit_row = df_records.loc[edit_idx]
                    edit_sub = edit_row['授課科目']
                    apply_bg_color(edit_sub)
                    
                    st.subheader(f"✏️ 編輯扶助紀錄：{edit_row['學生姓名']} - {edit_sub}")
                    partner_idx_list = find_linked_idx(df_warn_records, edit_row.get(LINK_COL, ""))
                    with st.form("edit_record_form", clear_on_submit=False):
                        c1, c2 = st.columns(2)
                        with c1:
                            old_term = str(edit_row.get('學年度', get_auto_school_year()))
                            st.info(f"⏳ **(原紀錄) 學年度：** {old_term}")
                            new_counsel_term = old_term
                            st.info(f"📊 **篩選測驗成績：** {edit_row['篩選測驗成績']}")
                            st.info(f"📋 **診斷日期：** {edit_row['診斷日期']}")
                            try: default_c_date = pd.to_datetime(edit_row.get('輔導日期')).date()
                            except: default_c_date = pd.Timestamp.today().date()
                            new_counsel_date = st.date_input("🗓️ 實際輔導日期", value=default_c_date)
                        with c2:
                            new_summary = st.text_input("教學摘要 (代碼)", value=str(edit_row['教學內容摘要']))
                            old_strat_str = str(edit_row['教學輔導策略'])
                            old_strats = [s.strip() for s in old_strat_str.split(",")] if old_strat_str and old_strat_str != "nan" else []
                            available_strats = COMMON_STRATEGIES
                            valid_old_strats = [s for s in old_strats if s in available_strats]
                            new_strategy = st.multiselect("輔導策略", available_strats, default=valid_old_strats)
                            old_status = str(edit_row['學習狀況'])
                            status_options = COMMON_STATUS
                            default_status_idx = status_options.index(old_status) if old_status in status_options else 0
                            new_status = st.radio("學習狀況", status_options, index=default_status_idx)
                        
                        old_p_data = str(edit_row['佐證資料連結'])
                        st.markdown(f"📂 **目前佐證資料：** `{old_p_data if old_p_data and old_p_data != 'nan' else '無'}`")
                        drop_old = st.checkbox("移除原有附件，只保留這次新增的（未勾選＝原有附件保留並附加新的）", value=False)
                        new_p_link = st.text_input("新佐證網址 (若不更改請留白)")
                        new_u_files = st.file_uploader("上傳新佐證檔案 (若不更改請留白，最多三個)", type=["png", "jpg", "jpeg", "pdf", "docx"], accept_multiple_files=True)
                        
                        sync_edit = False
                        if partner_idx_list:
                            sync_edit_choice = st.radio("🔗 此紀錄已同步登錄於【學習預警】，這次修改要：",
                                                        ["同步修改【學習預警】的對應紀錄（日期、摘要、策略、學習狀況、佐證）", "只修改這一筆（兩筆之後各自獨立）"])
                            sync_edit = sync_edit_choice.startswith("同步")
                        
                        c_save, c_cancel = st.columns([1, 1])
                        with c_save: save_btn = st.form_submit_button("💾 儲存修改", use_container_width=True)
                        with c_cancel: cancel_btn = st.form_submit_button("❌ 取消編輯", use_container_width=True)
                            
                        if cancel_btn: st.session_state.edit_record_idx = None ; st.rerun()
                        if save_btn:
                            if not new_summary: st.warning("⚠️ 教學摘要為必填！")
                            else:
                                with st.spinner("更新資料中..."):
                                    kept = old_p_data.split(" / ") if old_p_data and old_p_data != 'nan' else []
                                    added = [f"連結: {new_p_link}"] if new_p_link else []
                                    added += upload_all(new_u_files, f"{new_counsel_date:%Y%m%d}_{st.session_state.user_name}")
                                    # 原有附件預設保留；只有勾選移除且確實有新附件時才取代
                                    final_p_entries = added if (drop_old and added) else kept + added
                                    
                                    changes = {'教學輔導策略': ", ".join(new_strategy), '學習狀況': new_status,
                                               '輔導日期': new_counsel_date.strftime("%Y/%m/%d"), '佐證資料連結': " / ".join(final_p_entries)}
                                    edit_ok, sync_err = True, None
                                    try:
                                        update_row("Records", ID_COL, edit_idx, {**changes, '學年度': new_counsel_term, '教學內容摘要': new_summary})
                                    except Exception as e:
                                        edit_ok = False
                                        st.error(f"❌ 儲存失敗，本次修改**尚未寫入**：{e}。請稍後再按一次「儲存修改」。")
                                    if edit_ok and sync_edit:
                                        try:
                                            for pidx in partner_idx_list:
                                                update_row("Warning_Records", ID_COL, pidx, {**changes, '輔導內容摘要': new_summary})
                                        except Exception as e:
                                            sync_err = e
                                    if edit_ok and sync_err:
                                        st.error(f"⚠️ 本筆【學習扶助】紀錄已更新，但同步修改【學習預警】對應紀錄**失敗**：{sync_err}。請再按一次「儲存修改」重試同步，或稍後至預警系統手動修改。")
                                    elif edit_ok:
                                        st.session_state.edit_record_idx = None
                                        flash('✅ 扶助紀錄更新成功！' + ('（已同步修改預警對應紀錄）' if sync_edit else ''), icon='🎉')
                                        st.rerun()
                elif rec_type == "預警":
                    if edit_idx not in df_warn_records.index or str(edit_idx).startswith("NOID-"):
                        st.session_state.edit_record_idx = None ; st.rerun()
                    edit_row = df_warn_records.loc[edit_idx]
                    edit_sub = edit_row['預警科目']
                    apply_bg_color("預設")
                    
                    st.subheader(f"✏️ 編輯預警紀錄：{edit_row['學生姓名']} - {edit_sub}")
                    partner_idx_list = find_linked_idx(df_records, edit_row.get(LINK_COL, ""))
                    with st.form("edit_warn_record_form", clear_on_submit=False):
                        c1, c2 = st.columns(2)
                        with c1:
                            old_term = str(edit_row.get('學年度', get_auto_school_year()))
                            st.info(f"⏳ **(原紀錄) 學年度：** {old_term}")
                            try: default_c_date = pd.to_datetime(edit_row.get('輔導日期')).date()
                            except: default_c_date = pd.Timestamp.today().date()
                            new_counsel_date = st.date_input("🗓️ 實際輔導日期", value=default_c_date)
                        with c2:
                            new_summary = st.text_input("輔導內容摘要", value=str(edit_row['輔導內容摘要']))
                            old_strat_str = str(edit_row['教學輔導策略'])
                            old_strats = [s.strip() for s in old_strat_str.split(",")] if old_strat_str and old_strat_str != "nan" else []
                            available_strats = COMMON_STRATEGIES
                            valid_old_strats = [s for s in old_strats if s in available_strats]
                            new_strategy = st.multiselect("輔導策略", available_strats, default=valid_old_strats)
                            _legacy_strats = [s for s in old_strats if s not in available_strats]
                            if _legacy_strats: st.caption(f"ℹ️ 原策略「{'、'.join(_legacy_strats)}」為舊版選項，已不在清單中，儲存後將被取代。")
                            old_status = str(edit_row['學習狀況'])
                            status_options = COMMON_STATUS
                            default_status_idx = status_options.index(old_status) if old_status in status_options else 0
                            new_status = st.radio("學習狀況", status_options, index=default_status_idx)
                            if old_status not in status_options and old_status not in ("", "nan"):
                                st.caption(f"ℹ️ 原紀錄的學習狀況為「{old_status}」（舊版選項），請重新選擇。")
                        
                        old_p_data = str(edit_row['佐證資料連結'])
                        st.markdown(f"📂 **目前佐證資料：** `{old_p_data if old_p_data and old_p_data != 'nan' else '無'}`")
                        drop_old = st.checkbox("移除原有附件，只保留這次新增的（未勾選＝原有附件保留並附加新的）", value=False)
                        new_p_link = st.text_input("新佐證網址 (若不更改請留白)")
                        new_u_files = st.file_uploader("上傳新佐證檔案 (若不更改請留白，最多三個)", type=["png", "jpg", "jpeg", "pdf", "docx"], accept_multiple_files=True)
                        
                        sync_edit = False
                        if partner_idx_list:
                            sync_edit_choice = st.radio("🔗 此紀錄已同步登錄於【學習扶助】，這次修改要：",
                                                        ["同步修改【學習扶助】的對應紀錄（日期、摘要、策略、學習狀況、佐證）", "只修改這一筆（兩筆之後各自獨立）"])
                            sync_edit = sync_edit_choice.startswith("同步")
                        
                        c_save, c_cancel = st.columns([1, 1])
                        with c_save: save_btn = st.form_submit_button("💾 儲存修改", use_container_width=True)
                        with c_cancel: cancel_btn = st.form_submit_button("❌ 取消編輯", use_container_width=True)
                            
                        if cancel_btn: st.session_state.edit_record_idx = None ; st.rerun()
                        if save_btn:
                            if not new_summary: st.warning("⚠️ 輔導摘要為必填！")
                            else:
                                with st.spinner("更新資料中..."):
                                    kept = old_p_data.split(" / ") if old_p_data and old_p_data != 'nan' else []
                                    added = [f"連結: {new_p_link}"] if new_p_link else []
                                    added += upload_all(new_u_files, f"{new_counsel_date:%Y%m%d}_{st.session_state.user_name}")
                                    # 原有附件預設保留；只有勾選移除且確實有新附件時才取代
                                    final_p_entries = added if (drop_old and added) else kept + added
                                    
                                    changes = {'教學輔導策略': ", ".join(new_strategy), '學習狀況': new_status,
                                               '輔導日期': new_counsel_date.strftime("%Y/%m/%d"), '佐證資料連結': " / ".join(final_p_entries)}
                                    edit_ok, sync_err = True, None
                                    try:
                                        update_row("Warning_Records", ID_COL, edit_idx, {**changes, '輔導內容摘要': new_summary})
                                    except Exception as e:
                                        edit_ok = False
                                        st.error(f"❌ 儲存失敗，本次修改**尚未寫入**：{e}。請稍後再按一次「儲存修改」。")
                                    if edit_ok and sync_edit:
                                        try:
                                            for pidx in partner_idx_list:
                                                update_row("Records", ID_COL, pidx, {**changes, '教學內容摘要': new_summary})
                                        except Exception as e:
                                            sync_err = e
                                    if edit_ok and sync_err:
                                        st.error(f"⚠️ 本筆【學習預警】紀錄已更新，但同步修改【學習扶助】對應紀錄**失敗**：{sync_err}。請再按一次「儲存修改」重試同步，或稍後至扶助系統手動修改。")
                                    elif edit_ok:
                                        st.session_state.edit_record_idx = None
                                        flash('✅ 預警紀錄更新成功！' + ('（已同步修改扶助對應紀錄）' if sync_edit else ''), icon='🎉')
                                        st.rerun()

        # ==================================================
        # 分頁 3：🕰️ 歷史紀錄查詢
        # ==================================================
        if active_tab == tabs_list[2]:
            st.subheader("🕰️ 歷史紀錄查詢")
            st.write("系統會自動讀取已封存的歷史紀錄，請從下拉式選單選擇要查詢的資料表。")
            
            record_sheets = []
            try:
                sheet_id_match = re.search(r'/d/([a-zA-Z0-9-_]+)', SHEET_URL)
                if sheet_id_match and "connections" in st.secrets and "gsheets" in st.secrets["connections"]:
                    record_sheets = list_archive_sheet_names(sheet_id_match.group(1))
            except Exception as e:
                st.warning(f"⚠️ 無法自動抓取歷史資料表清單。錯誤：{e}")
                
            if not record_sheets:
                st.info("📭 目前系統中找不到任何已封存的歷史資料表。請確認是否曾經執行過「學期轉換與資料備份」。")
            else:
                with st.form("history_search_form"):
                    selected_archive = st.selectbox("🔍 請選擇要查詢的歷史學年度資料表", record_sheets)
                    submit_search = st.form_submit_button("查詢歷史紀錄")
                    
                if submit_search:
                    log_action("查詢歷史紀錄", selected_archive)
                    with st.spinner(f"正在搜尋 {selected_archive} ..."):
                        try:
                            df_history = read_sheet(selected_archive, ttl=300).dropna(how="all")
                            if DEL_COL in df_history.columns:
                                df_history = df_history[df_history[DEL_COL].map(_norm_cell) == ""]
                            if st.session_state.user_role == "教師" and not df_history.empty:
                                if selected_archive.startswith("Records_"):
                                    df_history = df_history[own_sup_mask(df_history, df_students, st.session_state.user_name)]
                                elif TEACHER_COL in df_history.columns:
                                    df_history = df_history[df_history[TEACHER_COL].map(_norm_cell) == st.session_state.user_name]
                            if df_history.empty:
                                st.info(f"📭 `{selected_archive}` 資料表存在，但目前沒有任何紀錄。")
                            else:
                                st.success(f"✅ 成功讀取 {selected_archive} 歷史資料！共找到 {len(df_history)} 筆紀錄。")
                                st.dataframe(df_history, use_container_width=True)
                        except Exception as e:
                            st.error(f"❌ 找不到名為 `{selected_archive}` 的歷史資料表，或讀取時發生錯誤。")

        # ==================================================
        # 分頁 4：⚙️ 個人帳號設定
        # ==================================================
        if active_tab == tabs_list[3]:
            st.subheader("⚙️ 個人帳號設定")
            with st.form("change_pwd_form"):
                old_pwd = st.text_input("目前的密碼", type="password")
                new_pwd = st.text_input("新密碼", type="password")
                new_pwd_confirm = st.text_input("再次確認新密碼", type="password")
                if st.form_submit_button("💾 儲存新密碼"):
                    account = st.session_state.user_account
                    fresh = read_sheet("Users", ttl=0).dropna(how="all")
                    mine = fresh[fresh['帳號'].map(_norm_cell) == account]
                    if mine.empty: st.error("找不到使用者資料")
                    elif not verify_password(old_pwd, mine.iloc[0]['密碼']): st.error("❌ 目前的密碼輸入錯誤！")
                    elif new_pwd != new_pwd_confirm: st.error("❌ 兩次輸入的新密碼不一致！")
                    elif password_problem(new_pwd.strip(), account): st.error("❌ " + password_problem(new_pwd.strip(), account))
                    else:
                        save_password(account, new_pwd.strip())
                        for key in list(st.session_state.keys()): del st.session_state[key]
                        flash("✅ 密碼修改成功！請重新登入。")
                        st.rerun()

        # ==================================================
        # 授權管理分頁 (依據角色開放)
        # ==================================================
        tab_idx_counter = 4
        
        # --- 📊 學生報表分頁 ---
        if has_report_access:
            if active_tab == tabs_list[tab_idx_counter]:
                st.subheader("📊 學生輔導狀況報表")
                
                allowed_modes = []
                if cur_role in ["管理者", "超級管理者", "扶助承辦人"]:
                    allowed_modes.append("📚 學習扶助系統")
                if cur_role in ["管理者", "超級管理者", "預警承辦人"]:
                    allowed_modes.append("⚠️ 學習預警系統")
                
                if not allowed_modes:
                    st.warning("⚠️ 您目前沒有可存取的學生報表類型。")
                else:
                    report_mode = st.radio("選擇產出報表類型：", allowed_modes, horizontal=True, key="rep_stu")
                    
                    if report_mode == "📚 學習扶助系統":
                        report_data = []
                        _cnt_sup = df_records.groupby(['學生姓名', '授課科目']).size().to_dict()
                        for _, stu in df_students.iterrows():
                            s_name = stu['學生姓名']
                            s_class = str(stu.get('班別', '?'))
                            for sub in ['國語', '英語', '數學']:
                                teacher = str(stu.get(f'{sub}_教學者', '')).strip()
                                if teacher and teacher != "nan":
                                    count = _cnt_sup.get((s_name, sub), 0)
                                    report_data.append({
                                        "班別": s_class, "學生姓名": s_name, "科目": sub,
                                        "指導教師": teacher, "紀錄筆數": count,
                                        "狀態": "✅ 已填寫" if count > 0 else "❌ 未填寫"
                                    })
                        df_report = pd.DataFrame(report_data)
                        
                        col_h1, col_dl_csv, col_dl_pdf = st.columns([3.5, 1, 1])
                        with col_dl_csv: 
                            csv_stu = df_report.to_csv(index=False).encode('utf-8-sig')
                            logged_download(label="📥 匯出 CSV", data=csv_stu, file_name="學習扶助_學生狀況.csv", mime="text/csv", use_container_width=True)
                        with col_dl_pdf:
                            pdf_data = generate_report_pdf(df_report, "學習扶助_學生輔導狀況", clean_sys_name)
                            if pdf_data: logged_download(label="📥 匯出 PDF", data=pdf_data, file_name="學習扶助_學生狀況.pdf", mime="application/pdf", use_container_width=True)
                        
                        classes = sorted(df_report['班別'].unique()) if not df_report.empty else []
                        for cls in classes:
                            with st.expander(f"🏫 【{cls}】 扶助學生列表"):
                                df_cls = df_report[df_report['班別'] == cls]
                                c1, c2, c3, c4, c5 = st.columns([1.5, 1, 1.5, 1.5, 1])
                                c1.markdown("**🧑‍🎓 姓名**") ; c2.markdown("**📖 科目**") ; c3.markdown("**🧑‍🏫 指導教師**")
                                c4.markdown("**📋 狀態**") ; c5.markdown("**🔍 操作**")
                                st.markdown('<div style="border-bottom: 2px solid #ccc; margin-bottom: 5px;"></div>', unsafe_allow_html=True)
                                for _, r in df_cls.iterrows():
                                    c1, c2, c3, c4, c5 = st.columns([1.5, 1, 1.5, 1.5, 1])
                                    c1.write(f"**{r['學生姓名']}**") ; c2.write(r['科目']) ; c3.write(r['指導教師'])
                                    c4.markdown(f"{r['狀態']} ({r['紀錄筆數']}筆)" if r['紀錄筆數']>0 else "<span style='color:red;'>❌ 未填寫</span>", unsafe_allow_html=True)
                                    is_expanded = False
                                    with c5:
                                        if r['紀錄筆數'] > 0: is_expanded = st.toggle("查看", key=f"tgl_stu_sup_{cls}_{r['學生姓名']}_{r['科目']}")
                                    if is_expanded:
                                        with st.container():
                                            target_recs = df_records[(df_records['學生姓名'] == r['學生姓名']) & (df_records['授課科目'] == r['科目'])]
                                            for _, row in target_recs.sort_values("輔導日期", ascending=False).iterrows():
                                                with st.expander(f"📅 {row.get('輔導日期', row.get('診斷日期', ''))} | {row['教學內容摘要']}", expanded=True):
                                                    st.markdown(f"- **策略：** {row['教學輔導策略']}\n- **狀況：** {row['學習狀況']}")
                                    st.markdown('<div style="border-bottom: 1px dashed #eee; margin-bottom: 2px;"></div>', unsafe_allow_html=True)
                                    
                    elif report_mode == "⚠️ 學習預警系統":
                        report_data = []
                        _cnt_warn = df_warn_records.groupby(['學生姓名', '預警科目', '指導教師']).size().to_dict()
                        for _, stu in df_warn_students.iterrows():
                            s_name = stu['學生姓名']
                            s_class = str(stu.get('班別', '?'))
                            for sub in WARN_SUBJECTS:
                                teacher_col = f"{sub}教學者"
                                teacher = str(stu.get(teacher_col, '')).strip()
                                if teacher and teacher != "nan":
                                    count = _cnt_warn.get((s_name, sub, teacher), 0)
                                    report_data.append({
                                        "班別": s_class, "學生姓名": s_name, "預警科目": sub,
                                        "指導教師": teacher, "紀錄筆數": count,
                                        "狀態": "✅ 已填寫" if count > 0 else "❌ 未填寫"
                                    })
                        df_report_warn = pd.DataFrame(report_data)
                        
                        col_h1, col_dl_csv, col_dl_pdf = st.columns([3.5, 1, 1])
                        with col_dl_csv:
                            if not df_report_warn.empty:
                                csv_stu = df_report_warn.to_csv(index=False).encode('utf-8-sig')
                                logged_download(label="📥 匯出 CSV", data=csv_stu, file_name="學習預警_學生狀況.csv", mime="text/csv", use_container_width=True)
                        with col_dl_pdf:
                            if not df_report_warn.empty:
                                pdf_data = generate_report_pdf(df_report_warn, "學習預警_學生輔導狀況", clean_sys_name)
                                if pdf_data: logged_download(label="📥 匯出 PDF", data=pdf_data, file_name="學習預警_學生狀況.pdf", mime="application/pdf", use_container_width=True)

                        classes = sorted(df_report_warn['班別'].unique()) if not df_report_warn.empty else []
                        for cls in classes:
                            with st.expander(f"🏫 【{cls}】 預警學生列表"):
                                df_cls = df_report_warn[df_report_warn['班別'] == cls]
                                c1, c2, c3, c4, c5 = st.columns([1.5, 1, 1.5, 1.5, 1])
                                c1.markdown("**🧑‍🎓 姓名**") ; c2.markdown("**📖 科目**") ; c3.markdown("**🧑‍🏫 指導教師**")
                                c4.markdown("**📋 狀態**") ; c5.markdown("**🔍 操作**")
                                st.markdown('<div style="border-bottom: 2px solid #ccc; margin-bottom: 5px;"></div>', unsafe_allow_html=True)
                                for _, r in df_cls.iterrows():
                                    c1, c2, c3, c4, c5 = st.columns([1.5, 1, 1.5, 1.5, 1])
                                    c1.write(f"**{r['學生姓名']}**") ; c2.write(r['預警科目']) ; c3.write(r['指導教師'])
                                    c4.markdown(f"{r['狀態']} ({r['紀錄筆數']}筆)" if r['紀錄筆數']>0 else "<span style='color:red;'>❌ 未填寫</span>", unsafe_allow_html=True)
                                    is_expanded = False
                                    with c5:
                                        if r['紀錄筆數'] > 0: is_expanded = st.toggle("查看", key=f"tgl_stu_warn_{cls}_{r['學生姓名']}_{r['預警科目']}")
                                    if is_expanded:
                                        with st.container():
                                            target_recs = df_warn_records[(df_warn_records['學生姓名'] == r['學生姓名']) & (df_warn_records['預警科目'] == r['預警科目'])]
                                            for _, row in target_recs.sort_values("輔導日期", ascending=False).iterrows():
                                                with st.expander(f"📅 {row.get('輔導日期', '')} | {row['輔導內容摘要']}", expanded=True):
                                                    st.markdown(f"- **策略：** {row['教學輔導策略']}\n- **狀況：** {row['學習狀況']}")
                                    st.markdown('<div style="border-bottom: 1px dashed #eee; margin-bottom: 2px;"></div>', unsafe_allow_html=True)
            tab_idx_counter += 1

        # --- 👨‍🏫 教師報表分頁 ---
        if has_report_access:
            if active_tab == tabs_list[tab_idx_counter]:
                st.subheader("👨‍🏫 教師填寫進度報表")
                
                allowed_modes_tch = []
                if cur_role in ["管理者", "超級管理者", "扶助承辦人"]:
                    allowed_modes_tch.append("📚 學習扶助系統")
                if cur_role in ["管理者", "超級管理者", "預警承辦人"]:
                    allowed_modes_tch.append("⚠️ 學習預警系統")
                
                if not allowed_modes_tch:
                    st.warning("⚠️ 您目前沒有可存取的教師進度報表類型。")
                else:
                    report_mode_tch = st.radio("選擇產出報表類型：", allowed_modes_tch, horizontal=True, key="rep_tch")
                    
                    if report_mode_tch == "📚 學習扶助系統":
                        report_data = []
                        _cnt_sup = df_records.groupby(['學生姓名', '授課科目']).size().to_dict()
                        for _, stu in df_students.iterrows():
                            s_name = stu['學生姓名']
                            s_class = str(stu.get('班別', '?'))
                            for sub in ['國語', '英語', '數學']:
                                teacher = str(stu.get(f'{sub}_教學者', '')).strip()
                                if teacher and teacher != "nan":
                                    count = _cnt_sup.get((s_name, sub), 0)
                                    report_data.append({
                                        "班別": s_class, "學生姓名": s_name, "科目": sub,
                                        "指導教師": teacher, "紀錄筆數": count,
                                        "狀態": "✅ 已填寫" if count > 0 else "❌ 未填寫"
                                    })
                        df_report = pd.DataFrame(report_data)
                        
                        col_h1, col_dl_csv2, col_dl_pdf2 = st.columns([3.5, 1, 1])
                        with col_dl_csv2: 
                            csv_tch = df_report.to_csv(index=False).encode('utf-8-sig')
                            logged_download(label="📥 匯出 CSV", data=csv_tch, file_name="學習扶助_教師進度.csv", mime="text/csv", use_container_width=True)
                        with col_dl_pdf2:
                            df_teacher_pdf = df_report.copy().sort_values(by="指導教師")[['指導教師', '班別', '學生姓名', '科目', '紀錄筆數', '狀態']]
                            pdf_data2 = generate_report_pdf(df_teacher_pdf, "學習扶助_教師填寫進度", clean_sys_name)
                            if pdf_data2: logged_download(label="📥 匯出 PDF", data=pdf_data2, file_name="學習扶助_教師進度.pdf", mime="application/pdf", use_container_width=True)
                        
                        show_unassigned = st.checkbox("👁️ 顯示未指派學生的教師", value=True, key="chk_tch_sup")
                        teachers_list = df_users[df_users['權限'] == '教師']['姓名'].dropna().unique().tolist()
                        for t_name in teachers_list:
                            df_tch = df_report[df_report['指導教師'] == t_name]
                            if df_tch.empty:
                                if show_unassigned:
                                    with st.expander(f"🧑‍🏫 【{t_name} 老師】 - 無指派學生"): st.info("無指派對象")
                            else:
                                t_email = ""
                                if 'Email' in df_users.columns:
                                    email_match = df_users[df_users['姓名'] == t_name]['Email'].values
                                    if len(email_match) > 0 and pd.notna(email_match[0]): t_email = str(email_match[0]).strip()
                                incomplete_count = len(df_tch[df_tch['狀態'] == "❌ 未填寫"])
                                with st.expander(f"🧑‍🏫 【{t_name} 老師】 - 負責 {len(df_tch)} 項輔導"):
                                    if incomplete_count > 0 and t_email:
                                        subject = f"[{sys_name}] 扶助紀錄填寫提醒"
                                        body = f"{t_name} 老師您好：\n\n系統顯示您尚有 {incomplete_count} 筆學生「學習扶助」紀錄尚未完成，請盡速登入系統進行填報。\n\n感謝您的辛勞與配合！"
                                        if st.button(f"✉️ 寄發 Email 提醒 ({incomplete_count}筆未填)", key=f"btn_mail_sup_{t_name}"):
                                            with st.spinner(f"正在傳送郵件..."):
                                                try:
                                                    resp = send_mail(t_email, subject, body)
                                                    if resp.status_code == 200 and resp.json().get("status") == "success": st.success(f"✅ 已寄出！")
                                                    else: st.error(f"❌ 失敗：{resp.text}")
                                                except Exception as e: st.error(f"❌ 錯誤：{e}")
                                    c1, c2, c3, c4, c5 = st.columns([1.5, 1.5, 1, 1.5, 1])
                                    c1.markdown("**🏫 班別**") ; c2.markdown("**🧑‍🎓 姓名**") ; c3.markdown("**📖 科目**")
                                    c4.markdown("**📋 狀態**") ; c5.markdown("**🔍 操作**")
                                    st.markdown('<div style="border-bottom: 2px solid #ccc; margin-bottom: 5px;"></div>', unsafe_allow_html=True)
                                    for _, r in df_tch.iterrows():
                                        c1, c2, c3, c4, c5 = st.columns([1.5, 1.5, 1, 1.5, 1])
                                        c1.write(r['班別']) ; c2.write(f"**{r['學生姓名']}**") ; c3.write(r['科目'])
                                        c4.markdown(f"{r['狀態']} ({r['紀錄筆數']}筆)" if r['紀錄筆數']>0 else "<span style='color:red;'>❌ 未填寫</span>", unsafe_allow_html=True)
                                        is_expanded = False
                                        with c5:
                                            if r['紀錄筆數'] > 0: is_expanded = st.toggle("查看", key=f"tgl_tch_sup_{t_name}_{r['班別']}_{r['學生姓名']}_{r['科目']}")
                                        if is_expanded:
                                            with st.container():
                                                target_recs = df_records[(df_records['學生姓名'] == r['學生姓名']) & (df_records['授課科目'] == r['科目'])]
                                                for _, row in target_recs.sort_values("輔導日期", ascending=False).iterrows():
                                                    with st.expander(f"📅 {row.get('輔導日期', row.get('診斷日期', ''))} | {row['教學內容摘要']}", expanded=True):
                                                        st.markdown(f"- **策略：** {row['教學輔導策略']}\n- **狀況：** {row['學習狀況']}")
                                        st.markdown('<div style="border-bottom: 1px dashed #eee; margin-bottom: 2px;"></div>', unsafe_allow_html=True)
                                        
                    elif report_mode_tch == "⚠️ 學習預警系統":
                        report_data = []
                        _cnt_warn = df_warn_records.groupby(['學生姓名', '預警科目', '指導教師']).size().to_dict()
                        for _, stu in df_warn_students.iterrows():
                            s_name = stu['學生姓名']
                            s_class = str(stu.get('班別', '?'))
                            for sub in WARN_SUBJECTS:
                                teacher_col = f"{sub}教學者"
                                teacher = str(stu.get(teacher_col, '')).strip()
                                if teacher and teacher != "nan":
                                    count = _cnt_warn.get((s_name, sub, teacher), 0)
                                    report_data.append({
                                        "班別": s_class, "學生姓名": s_name, "科目": sub,
                                        "指導教師": teacher, "紀錄筆數": count,
                                        "狀態": "✅ 已填寫" if count > 0 else "❌ 未填寫"
                                    })
                        df_report_warn = pd.DataFrame(report_data)
                        
                        col_h1, col_dl_csv2, col_dl_pdf2 = st.columns([3.5, 1, 1])
                        with col_dl_csv2:
                            if not df_report_warn.empty:
                                csv_tch = df_report_warn.to_csv(index=False).encode('utf-8-sig')
                                logged_download(label="📥 匯出 CSV", data=csv_tch, file_name="學習預警_教師進度.csv", mime="text/csv", use_container_width=True)
                        with col_dl_pdf2:
                            if not df_report_warn.empty:
                                df_teacher_pdf = df_report_warn.copy().sort_values(by="指導教師")[['指導教師', '班別', '學生姓名', '科目', '紀錄筆數', '狀態']]
                                pdf_data2 = generate_report_pdf(df_teacher_pdf, "學習預警_教師填寫進度", clean_sys_name)
                                if pdf_data2: logged_download(label="📥 匯出 PDF", data=pdf_data2, file_name="學習預警_教師進度.pdf", mime="application/pdf", use_container_width=True)
                        
                        show_unassigned = st.checkbox("👁️ 顯示未指派學生的教師", value=True, key="chk_tch_warn")
                        teachers_list = df_users[df_users['權限'] == '教師']['姓名'].dropna().unique().tolist()
                        for t_name in teachers_list:
                            df_tch = df_report_warn[df_report_warn['指導教師'] == t_name]
                            if df_tch.empty:
                                if show_unassigned:
                                    with st.expander(f"🧑‍🏫 【{t_name} 老師】 - 無指派學生"): st.info("無指派對象")
                            else:
                                t_email = ""
                                if 'Email' in df_users.columns:
                                    email_match = df_users[df_users['姓名'] == t_name]['Email'].values
                                    if len(email_match) > 0 and pd.notna(email_match[0]): t_email = str(email_match[0]).strip()
                                incomplete_count = len(df_tch[df_tch['狀態'] == "❌ 未填寫"])
                                with st.expander(f"🧑‍🏫 【{t_name} 老師】 - 負責 {len(df_tch)} 項預警輔導"):
                                    if incomplete_count > 0 and t_email:
                                        subject = f"[{sys_name}] 預警紀錄填寫提醒"
                                        body = f"{t_name} 老師您好：\n\n系統顯示您尚有 {incomplete_count} 筆學生「學習預警」紀錄尚未完成，請盡速登入系統進行填報。\n\n感謝您的辛勞與配合！"
                                        if st.button(f"✉️ 寄發 Email 提醒 ({incomplete_count}筆未填)", key=f"btn_mail_warn_{t_name}"):
                                            with st.spinner(f"正在傳送郵件..."):
                                                try:
                                                    resp = send_mail(t_email, subject, body)
                                                    if resp.status_code == 200 and resp.json().get("status") == "success": st.success(f"✅ 已寄出！")
                                                    else: st.error(f"❌ 失敗：{resp.text}")
                                                except Exception as e: st.error(f"❌ 錯誤：{e}")
                                    c1, c2, c3, c4, c5 = st.columns([1.5, 1.5, 1, 1.5, 1])
                                    c1.markdown("**🏫 班別**") ; c2.markdown("**🧑‍🎓 姓名**") ; c3.markdown("**📖 科目**")
                                    c4.markdown("**📋 狀態**") ; c5.markdown("**🔍 操作**")
                                    st.markdown('<div style="border-bottom: 2px solid #ccc; margin-bottom: 5px;"></div>', unsafe_allow_html=True)
                                    for _, r in df_tch.iterrows():
                                        c1, c2, c3, c4, c5 = st.columns([1.5, 1.5, 1, 1.5, 1])
                                        c1.write(r['班別']) ; c2.write(f"**{r['學生姓名']}**") ; c3.write(r['科目'])
                                        c4.markdown(f"{r['狀態']} ({r['紀錄筆數']}筆)" if r['紀錄筆數']>0 else "<span style='color:red;'>❌ 未填寫</span>", unsafe_allow_html=True)
                                        is_expanded = False
                                        with c5:
                                            if r['紀錄筆數'] > 0: is_expanded = st.toggle("查看", key=f"tgl_tch_warn_{t_name}_{r['班別']}_{r['學生姓名']}_{r['科目']}")
                                        if is_expanded:
                                            with st.container():
                                                target_recs = df_warn_records[(df_warn_records['學生姓名'] == r['學生姓名']) & (df_warn_records['預警科目'] == r['科目'])]
                                                for _, row in target_recs.sort_values("輔導日期", ascending=False).iterrows():
                                                    with st.expander(f"📅 {row.get('輔導日期', '')} | {row['輔導內容摘要']}", expanded=True):
                                                        st.markdown(f"- **策略：** {row['教學輔導策略']}\n- **狀況：** {row['學習狀況']}")
                                        st.markdown('<div style="border-bottom: 1px dashed #eee; margin-bottom: 2px;"></div>', unsafe_allow_html=True)
            tab_idx_counter += 1

        # --- 📥 學生名單匯入分頁（扶助承辦人 / 預警承辦人專用）---
        if has_roster_upload_access:
            if active_tab == "📥 學生名單匯入":
                st.subheader("📥 學生名單匯入")

                # 依角色鎖定可匯入的名單：扶助承辦人只能匯入扶助學生，預警承辦人只能匯入預警學生
                if cur_role == "扶助承辦人":
                    roster_label, roster_sheet, roster_now = "扶助學生", "Students", df_students
                    if roster_now.empty:
                        roster_sample_cols = ["班別", "學生姓名", "國語_教學者", "國語_成績", "英語_教學者", "英語_成績", "數學_教學者", "數學_成績"]
                    else:
                        roster_sample_cols = list(roster_now.columns)
                else:
                    roster_label, roster_sheet, roster_now = "預警學生", "Warning_Students", df_warn_students
                    roster_sample_cols = WARN_STUDENT_COLS

                st.info(f"💡 上傳後會先與系統現有的【{roster_label}】名單比對（以「班別＋學生姓名」判定，目前系統內有 {len(roster_now)} 筆）並顯示預覽：①**尚未存在的學生**可勾選「確認新增」；②**已存在但內容有差異的學生**可逐位勾選後更新。任何學生都不會被刪除，且需按下確認才會寫入。")

                st.write(f"**1. 下載【{roster_label}】範例檔**")
                logged_download(
                    f"📥 下載【{roster_label}】範例",
                    data=pd.DataFrame(columns=roster_sample_cols).to_csv(index=False).encode('utf-8-sig'),
                    file_name=f"{roster_label}_範例.csv", mime="text/csv", key="roster_sample_dl"
                )

                st.write(f"**2. 上傳【{roster_label}】名單並預覽差異**")
                roster_file = st.file_uploader(f"上傳【{roster_label}】名單 (CSV)", type=["csv"], key="roster_upload")

                if roster_file:
                    up_df = read_roster_csv(roster_file.getvalue())
                    if up_df is None:
                        st.error("❌ 無法讀取檔案，請確認為 CSV 格式（UTF-8 或 Big5 編碼）。")
                    else:
                        missing_cols = [c for c in ["班別", "學生姓名"] if c not in up_df.columns]
                        if missing_cols:
                            st.error(f"❌ 檔案缺少必要欄位：{'、'.join(missing_cols)}。請參考範例檔的欄位名稱。")
                        elif up_df.empty:
                            st.error("❌ 檔案內沒有任何學生資料。")
                        else:
                            res = diff_roster(roster_now, up_df)
                            target_cols = roster_target_cols(roster_now, up_df, roster_sheet)
                            ignored_cols = [c for c in up_df.columns if c not in target_cols]

                            m1, m2, m3, m4 = st.columns(4)
                            m1.metric("檔案內學生數", res["total"])
                            m2.metric("🆕 尚未存在", len(res["new_df"]))
                            m3.metric("🔄 內容有差異", res["changed"])
                            m4.metric("已存在且相同", res["skipped"] - res["changed"])

                            if res["blank_name"] or res["dup_in_file"]:
                                st.caption(f"ℹ️ 已自動排除：姓名空白 {res['blank_name']} 列、檔案內重複 {res['dup_in_file']} 列。")
                            if ignored_cols:
                                st.caption(f"ℹ️ 檔案中的欄位 {'、'.join(ignored_cols)} 不在系統資料表內，將被忽略。")

                            if res["new_df"].empty and not res["changes"]:
                                st.success("✅ 檔案內容與系統名單完全一致，沒有需要新增或更新的資料。")

                            # ---------- ① 新增尚未存在的學生 ----------
                            if not res["new_df"].empty:
                                st.markdown("---")
                                st.markdown(f"**① 預覽：以下 {len(res['new_df'])} 位學生尚未存在，可新增**")
                                st.dataframe(res["new_df"].reindex(columns=[c for c in target_cols if c in res["new_df"].columns]),
                                             use_container_width=True, hide_index=True)
                                if res["name_clash"]:
                                    st.warning("⚠️ 以下新增學生與系統內現有學生「同名但班別不同」（輔導紀錄以姓名對應，請確認是否為不同學生）：" + "、".join(res["name_clash"]))

                                if st.button(f"✅ 確認新增 {len(res['new_df'])} 位學生", type="primary", key="roster_confirm_btn"):
                                    roster_saved, added_n = False, 0
                                    try:
                                        with st.spinner("新增中..."), _get_data_store()["lock"]:
                                            # 寫入前重新讀取最新名單再比對一次，避免覆蓋他人剛做的修改
                                            fresh = prepare_fresh_roster(read_sheet(roster_sheet, ttl=0).dropna(how="all"), roster_sheet)
                                            fresh_res = diff_roster(fresh, up_df)
                                            if not fresh_res["new_df"].empty:
                                                fresh_cols = roster_target_cols(fresh, up_df, roster_sheet)
                                                add_df = fresh_res["new_df"].reindex(columns=fresh_cols)
                                                write_sheet(roster_sheet, pd.concat([fresh, add_df], ignore_index=True))
                                                added_n = len(add_df)
                                            roster_saved = True
                                    except Exception as e:
                                        st.error(f"❌ 新增失敗：{e}")
                                    if roster_saved:
                                        flash(f"✅ 已新增 {added_n} 位{roster_label}！" if added_n else "📭 沒有需要新增的名單（可能已被他人新增）。")
                                        st.rerun()

                            # ---------- ② 更新已存在但內容有差異的學生 ----------
                            if res["changes"]:
                                st.markdown("---")
                                st.markdown(f"**② 預覽：以下 {len(res['changes'])} 位學生已存在，但檔案內容與系統不同，請勾選要更新的學生**")
                                st.caption("只會更新「變更內容」中列出的欄位；未勾選的學生維持原樣。檔案內的空白會把系統內原有資料清空，請留意「（空白）」的項目。已儲存的輔導紀錄（含當時的篩選成績）不會因此改變。")

                                chg_keys = [ch["key"] for ch in res["changes"]]
                                sel_all = st.checkbox("全選", key="roster_chg_sel_all")
                                chg_df = pd.DataFrame({
                                    "更新": [bool(sel_all)] * len(chg_keys),
                                    "班別": [ch["班別"] for ch in res["changes"]],
                                    "學生姓名": [ch["學生姓名"] for ch in res["changes"]],
                                    "變更內容": ["；".join(f"{c}：{_disp_cell(o)} → {_disp_cell(n)}" for c, o, n, _raw in ch["diffs"]) for ch in res["changes"]],
                                })
                                # 差異內容或全選狀態改變時換一個 key，避免舊的勾選狀態錯置到別的學生
                                sig = hashlib.md5((repr(chg_keys) + repr(chg_df["變更內容"].tolist())).encode("utf-8")).hexdigest()[:10]
                                edited = st.data_editor(
                                    chg_df, key=f"roster_chg_editor_{int(bool(sel_all))}_{sig}",
                                    hide_index=True, use_container_width=True,
                                    disabled=["班別", "學生姓名", "變更內容"],
                                    column_config={
                                        "更新": st.column_config.CheckboxColumn("更新", default=False, width="small"),
                                        "變更內容": st.column_config.TextColumn("變更內容", width="large"),
                                    },
                                )
                                sel_pos = [i for i, v in enumerate(edited["更新"].tolist()) if v]

                                if st.button(f"✅ 確認更新已勾選的 {len(sel_pos)} 位學生", type="primary", key="roster_update_btn", disabled=(len(sel_pos) == 0)):
                                    sel_keys = {chg_keys[i] for i in sel_pos}
                                    roster_saved, upd_n = False, 0
                                    try:
                                        with st.spinner("更新中..."), _get_data_store()["lock"]:
                                            # 寫入前重新讀取最新名單再比對，只套用仍有差異且已勾選的學生
                                            fresh = prepare_fresh_roster(read_sheet(roster_sheet, ttl=0).dropna(how="all"), roster_sheet)
                                            fresh_res = diff_roster(fresh, up_df)
                                            merged, upd_n = apply_roster_updates(fresh, fresh_res["changes"], sel_keys)
                                            if upd_n:
                                                write_sheet(roster_sheet, merged)
                                            roster_saved = True
                                    except Exception as e:
                                        st.error(f"❌ 更新失敗：{e}")
                                    if roster_saved:
                                        flash(f"✅ 已更新 {upd_n} 位{roster_label}的資料！" if upd_n else "📭 勾選的學生已沒有差異，無需更新。")
                                        st.rerun()

        # --- ⚙️ 系統設定分頁 ---
        if has_sys_settings_access:
            if active_tab == tabs_list[tab_idx_counter]:
                render_data_tools()
                st.markdown("---")
                st.subheader("⚙️ 系統基本設定")
                with st.form("settings_form"):
                    new_sys_name = st.text_input("學校名稱 / 系統標題", value=sys_name)
                    new_logo_file = st.file_uploader("上傳學校 Logo", type=["png", "jpg", "jpeg"])
                    try: default_date = pd.to_datetime(sys_date).date()
                    except: default_date = pd.Timestamp.today().date()
                    new_sys_date = st.date_input("設定統一診斷日期", value=default_date)
                    if st.form_submit_button("💾 儲存系統設定"):
                        final_logo_url = sys_logo
                        if new_logo_file: final_logo_url = process_image_to_base64(new_logo_file)
                        # 以試算表最新內容為底，只改這次有變更的項目（讀取失敗會直接停止，不會用預設值覆蓋）
                        with _get_data_store()["lock"]:
                            latest = read_sheet("Settings", ttl=0).dropna(how="all")
                            values = dict(zip(latest["設定項"], latest["設定值"]))
                            values["SchoolName"] = new_sys_name
                            values["DiagDate"] = new_sys_date.strftime("%Y/%m/%d")
                            values.setdefault("SchoolYear", sys_year)
                            if new_logo_file:
                                values["LogoLink"] = final_logo_url
                            write_sheet("Settings", pd.DataFrame({"設定項": list(values), "設定值": list(values.values())}))
                        flash('已儲存！') ; st.rerun()
                
                # ==================================================
                # --- 學期轉換與備份管理 ---
                # ==================================================
                st.markdown("---")
                st.subheader("📦 學期轉換與資料備份管理")
                
                st.write("**1. 一鍵自動備份與封存**")
                
                dynamic_sys_year = get_archive_term_name(sys_date)
                
                st.info(f"💡 系統將建立 `{dynamic_sys_year}` 備份分頁（使用者、學生、預警名單、扶助紀錄、預警紀錄），成功後才**清空**本學期紀錄。")
                confirm_text = st.text_input(f"此操作會清空所有輔導紀錄。確定要執行請輸入「{dynamic_sys_year}」", key="archive_confirm")
                if st.button("📦 備份資料並清空本學期所有輔導紀錄", disabled=confirm_text.strip() != dynamic_sys_year):
                    try:
                        with st.spinner("正在備份資料..."):
                            archive_and_clear(dynamic_sys_year)
                        flash(f"✅ 資料已備份至 `{dynamic_sys_year}` 分頁，本學期紀錄已清空！")
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ 備份或清空失敗，請到試算表確認後再操作：{e}")

                st.write("**2. 下載名單範例檔**")
                col_dl1, col_dl2, col_dl3 = st.columns(3)
                with col_dl1:
                    empty_users_df = pd.DataFrame(columns=["帳號", "密碼", "姓名", "權限", "Email", "狀態"]) if df_users.empty else pd.DataFrame(columns=df_users.columns)
                    logged_download("📥 下載【使用者名單】範例", data=empty_users_df.to_csv(index=False).encode('utf-8-sig'), file_name="使用者名單_範例.csv", mime="text/csv", use_container_width=True)
                with col_dl2:
                    empty_students_df = pd.DataFrame(columns=["班別", "學生姓名", "國語_教學者", "國語_成績", "英語_教學者", "英語_成績", "數學_教學者", "數學_成績"]) if df_students.empty else pd.DataFrame(columns=df_students.columns)
                    logged_download("📥 下載【扶助學生】範例", data=empty_students_df.to_csv(index=False).encode('utf-8-sig'), file_name="扶助學生_範例.csv", mime="text/csv", use_container_width=True)
                with col_dl3:
                    empty_warn_stu_df = pd.DataFrame(columns=WARN_STUDENT_COLS)
                    logged_download("📥 下載【預警學生】範例", data=empty_warn_stu_df.to_csv(index=False).encode('utf-8-sig'), file_name="預警學生_範例.csv", mime="text/csv", use_container_width=True)

                st.write("**3. 匯入新學期名單**（會**整張取代**現有名單）")
                imports = [("使用者名單", "Users", ["帳號", "密碼", "姓名", "權限"], "更新使用者"),
                           ("扶助學生", "Students", ["班別", "學生姓名"], "更新扶助學生"),
                           ("預警學生", "Warning_Students", ["班別", "學生姓名"], "更新預警學生")]
                for col_ui, (label, sheet, required, btn) in zip(st.columns(3), imports):
                    with col_ui:
                        up_file = st.file_uploader(f"上傳【{label}】", type=["csv"], key=f"imp_{sheet}")
                        if not up_file:
                            continue
                        new_df = read_roster_csv(up_file.getvalue())
                        if new_df is None or new_df.empty or any(c not in new_df.columns for c in required):
                            st.error(f"❌ 檔案無資料或缺少欄位：{'、'.join(required)}")
                            continue
                        current_cols = read_sheet(sheet, ttl=0).columns
                        lost = [c for c in current_cols if c not in new_df.columns and c not in (PWD_STAMP, "狀態")
                                and not str(c).startswith("Unnamed")]
                        if lost:
                            st.error(f"❌ 檔案缺少現有欄位：{'、'.join(lost)}。整張取代會清掉這些資料，已拒絕匯入。")
                            continue
                        if sheet == "Users":
                            new_df = new_df.astype(object)
                            if not new_df['權限'].isin(["超級管理者"]).any() and st.session_state.user_role == "超級管理者":
                                st.error("❌ 名單內沒有任何超級管理者，已拒絕匯入。"); continue
                            if st.session_state.user_role != "超級管理者":
                                st.error("❌ 只有超級管理者可以整批取代使用者名單。"); continue
                        ok = st.checkbox(f"我確定要以 {len(new_df)} 筆取代現有名單", key=f"imp_ok_{sheet}")
                        if st.button(f"💾 {btn}", disabled=not ok, key=f"imp_btn_{sheet}"):
                            with st.spinner("更新中..."):
                                if sheet == "Users":
                                    new_df[PWD_STAMP] = ""
                                    new_df['密碼'] = [v if is_hashed(v) else hash_password(_norm_cell(v)) for v in new_df['密碼']]
                                    if '狀態' not in new_df.columns: new_df['狀態'] = '啟用'
                                write_sheet(sheet, new_df)
                                flash("✅ 完成！") ; st.rerun()

                st.markdown("---")
                
                st.subheader("👥 使用者帳號管理")
                if st.button("🔒 立即將所有明文密碼轉為雜湊", key="btn_hash_all"):
                    try:
                        with st.spinner("轉換中，請勿關閉頁面..."):
                            n = hash_all_passwords()
                        flash(f"✅ 已轉換 {n} 筆密碼。使用者仍以原密碼登入，登入後需修改或重新輸入。")
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ 轉換失敗（可再按一次）：{e}")
                with st.form("add_user_form", clear_on_submit=True):
                    st.write("➕ **新增使用者**")
                    c_acc, c_pwd, c_name = st.columns(3)
                    with c_acc: n_acc = st.text_input("帳號 (必填)")
                    with c_pwd: n_pwd = st.text_input("密碼 (必填)")
                    with c_name: n_name = st.text_input("姓名 (必填)")
                    
                    c_role, c_email, c_space = st.columns(3)
                    with c_role: n_role = st.selectbox("權限", ["教師", "扶助承辦人", "預警承辦人", "管理者"])
                    with c_email: n_email = st.text_input("Email (選填)")
                    
                    if st.form_submit_button("新增帳號"):
                        if not n_acc or not n_pwd or not n_name:
                            st.warning("⚠️ 帳號、密碼、姓名皆為必填！")
                        elif n_acc.strip() in set(read_sheet("Users", ttl=0)["帳號"].map(_norm_cell)):
                            st.error("❌ 此帳號已存在，請更換帳號名稱！")
                        else:
                            append_rows("Users", [{
                                "帳號": n_acc.strip(), "密碼": hash_password(n_pwd.strip()), "姓名": n_name.strip(),
                                "權限": n_role, "Email": n_email.strip(), "狀態": "啟用"
                            }])
                            flash("✅ 使用者新增成功！") ; st.rerun()

                st.write("✏️ **編輯或停用使用者**")
                
                user_options = df_users['姓名'].astype(str) + " (" + df_users['帳號'].astype(str) + ")"
                selected_user_str = st.selectbox("🔍 搜尋或選擇要編輯的使用者", user_options, index=0)
                
                if selected_user_str:
                    selected_idx = user_options[user_options == selected_user_str].index[0]
                    selected_user = df_users.loc[selected_idx]
                    
                    with st.form("edit_user_form"):
                        st.info(f"正在編輯：**{selected_user['姓名']}** 的資料")
                        e_c1, e_c2, e_c3 = st.columns(3)
                        with e_c1: 
                            e_acc = st.text_input("帳號", value=selected_user['帳號'])
                        with e_c2: 
                            e_pwd = st.text_input("重設密碼（留白表示不變）", type="password")
                        with e_c3: 
                            e_name = st.text_input("姓名", value=selected_user['姓名'])
                        
                        e_c4, e_c5, e_c6 = st.columns(3)
                        with e_c4: 
                            roles = ["教師", "扶助承辦人", "預警承辦人", "管理者", "超級管理者"]
                            if st.session_state.user_role != "超級管理者" and selected_user.get('權限') != "超級管理者":
                                roles.remove("超級管理者")
                            cur_role_val = selected_user.get('權限', '教師')
                            default_r_idx = roles.index(cur_role_val) if cur_role_val in roles else 0
                            e_role = st.selectbox("權限", roles, index=default_r_idx)
                        with e_c5: 
                            e_email = st.text_input("Email", value=selected_user.get('Email', ''))
                        with e_c6:
                            statuses = ["啟用", "停用"]
                            cur_status = selected_user.get('狀態', '啟用')
                            default_s_idx = statuses.index(cur_status) if cur_status in statuses else 0
                            e_status = st.selectbox("狀態", statuses, index=default_s_idx)
                            
                        if st.form_submit_button("💾 儲存修改"):
                            if not e_acc or not e_name:
                                st.warning("⚠️ 帳號、姓名皆不可為空！")
                            elif selected_user.get('權限') == "超級管理者" and st.session_state.user_role != "超級管理者":
                                st.error("❌ 只有超級管理者可以修改超級管理者帳號。")
                            else:
                                other_users = df_users.drop(selected_idx)
                                if e_acc in other_users['帳號'].values:
                                    st.error("❌ 此帳號已存在，請更換帳號名稱！")
                                elif selected_user['姓名'] == st.session_state.user_name and e_status == '停用':
                                    st.warning("⚠️ 為了安全起見，您無法停用您自己正在使用的帳號！")
                                else:
                                    old_acc = _norm_cell(selected_user['帳號'])
                                    changes = {'帳號': e_acc.strip(), '姓名': e_name.strip(), '權限': e_role, 'Email': e_email, '狀態': e_status}
                                    if e_pwd.strip():
                                        changes['密碼'] = hash_password(e_pwd.strip())
                                        ensure_columns("Users", [PWD_STAMP])
                                        changes[PWD_STAMP] = ""
                                    update_row("Users", "帳號", old_acc, changes)
                                    old_name = _norm_cell(selected_user['姓名'])
                                    if old_name and old_name != e_name.strip():
                                        rename_teacher(old_name, e_name.strip())
                                    if old_acc == st.session_state.user_account:
                                        st.session_state.user_account = e_acc.strip()
                                    flash(f"✅ 【{e_name}】的資料更新成功！")
                                    st.rerun()

                st.markdown("---")
                st.subheader("📢 最新消息公告管理")
                with st.form("add_news_form", clear_on_submit=True):
                    c_date, c_title = st.columns([1, 3])
                    with c_date: n_date = st.date_input("發布日期")
                    with c_title: n_title = st.text_input("公告標題")
                    n_content = st.text_area("公告內容")
                    if st.form_submit_button("➕ 新增公告"):
                        if not n_title: st.warning("⚠️ 標題為必填！")
                        else:
                            new_news = pd.DataFrame([{"日期": n_date.strftime("%Y/%m/%d"), "標題": n_title, "內容": n_content}])
                            append_rows("News", new_news.to_dict("records"))
                            st.rerun()
                if not df_news.empty:
                    for i, row in df_news.sort_values("日期", ascending=False).iterrows():
                        with st.expander(f"【{row.get('日期','')}】 {row.get('標題','')}"):
                            st.write(f"{row.get('內容','')}")
                            if st.button("🗑️ 刪除", key=f"del_news_{i}"):
                                with _get_data_store()["lock"]:
                                    fresh_news = read_sheet("News", ttl=0).dropna(how="all")
                                    same = (fresh_news["標題"].map(_norm_cell) == _norm_cell(row.get("標題"))) & (fresh_news["日期"].map(_norm_cell) == _norm_cell(row.get("日期"))) & (fresh_news["內容"].map(_norm_cell) == _norm_cell(row.get("內容")))
                                    write_sheet("News", fresh_news[~same])
                                st.rerun()

                st.markdown("---")
                render_file_matcher()
                st.markdown("---")
                render_activity_log()

    except Exception as e:
        log_action("系統錯誤", type(e).__name__, str(e))
        st.error(f"系統錯誤：{e}")