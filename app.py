# ============================================================
# app.py：股票篩選器（Streamlit）
#   - Tab 1：日線模式（讀 IndexCross_YYYYMMDD_daily.xlsx）
#   - Tab 2：週線模式（讀 IndexCross_YYYYMMDD_weekly.xlsx）
#   - Tab 3：日週交集（Tab 1 ∩ Tab 2，只顯示基本 4 欄）
#   - Tab 4：日線3線糾結 + 紅K棒
#   - Tab 5：週線3線糾結 + 紅K棒
#   - Tab 6：日週3線糾結交集
#   - Tab 7：日線均線色帶（滿足最後交易日均線色帶條件 == 'O'）
#   - Tab 8：週線均線色帶
#   - Tab 9：日週均線色帶交集
#   - 側邊欄：全域日期選擇
#   - 篩選條件：勾選欄位 → 展開該欄位可選值 → 多選/範圍
#   - 日期欄位 6 個互斥，只能選一個；預設日期起迄為「當天與當天」
# ★ V68.1 費氏對齊（僅改欄位名稱參照）：
#   - KAMA10>20>30 → KAMA5>13>21
#   - 收盤價>KAMA10 → 收盤價>KAMA5
#   - RSI（14）等級 → RSI（21）等級
#   - 收>5/10/20扣 → 收>5/13/21扣
# ============================================================
import os
import re
import numpy as np
import pandas as pd
import streamlit as st
from datetime import datetime, timedelta

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
# 雲端版：直接把 app.py 所在的根目錄當作母資料夾（底下放 20261230/ 等日期資料夾）
BASE_OUTPUT_DIR = CURRENT_DIR

# 舊版相容常數（先指向母資料夾，實際讀取時會透過 get_active_data_dir() 切換到日期子資料夾）
OUTPUT_DIR = BASE_OUTPUT_DIR
STRATEGY12_DIR = BASE_OUTPUT_DIR
DOWNTREND_BO_DIR = BASE_OUTPUT_DIR
TP_BB_MF_DIR = BASE_OUTPUT_DIR


def list_date_folders():
    """掃描 BASE_OUTPUT_DIR 下所有 8 位數日期資料夾（如 20261230），由新到舊排序"""
    if not os.path.exists(BASE_OUTPUT_DIR):
        return []
    pat = re.compile(r'^\d{8}$')
    folders = [
        d for d in os.listdir(BASE_OUTPUT_DIR)
        if pat.match(d) and os.path.isdir(os.path.join(BASE_OUTPUT_DIR, d))
    ]
    folders.sort(reverse=True)
    return folders


def get_active_data_dir():
    """取得側邊欄目前選中的日期資料夾完整路徑；若尚未建立任何日期資料夾則退回母資料夾"""
    sel_folder = st.session_state.get('selected_date_folder')
    if sel_folder:
        candidate = os.path.join(BASE_OUTPUT_DIR, sel_folder)
        if os.path.isdir(candidate):
            return candidate
    folders = list_date_folders()
    if folders:
        return os.path.join(BASE_OUTPUT_DIR, folders[0])
    return BASE_OUTPUT_DIR


# =========================
# 欄位定義
# =========================

# 文字欄位（關鍵字搜尋，預設不勾選）
TEXT_FIELDS = ['代號', '公司名稱', '產業類別', '不符項目']

# 日期欄位（互斥，只能選一個）
DATE_FIELDS = [
    '最近MJ交點', 'stochRSI最近交叉日期',
    'ut bot買入訊號日期', 'ut bot賣出訊號日期',
    'HSI金叉日期', 'HSI死叉日期',
    'DC20斜率上拐', 'DC55斜率上拐',
    '最近1次TP多頭排列',
]

# 類別型欄位：(欄位名, 可選值清單, 預設勾選, 預設選中值)
# ★ V68.1：KAMA10>20>30 → KAMA5>13>21、收盤價>KAMA10 → 收盤價>KAMA5、
#           RSI（14）等級 → RSI（21）等級
CATEGORICAL_FIELDS = [
    ('KAMA5>13>21', ['O', 'X'], True, ['O']),
    ('收盤價>KAMA5', ['O', 'X'], True, ['O']),
    ('趨勢線突破', ['O', '△', 'X'], True, ['O']),
    ('EHMA趨勢', ['綠帶(多)', '紅帶(空)'], True, ['綠帶(多)']),
    ('TP日EMA趨勢', ['上升', '持平', '下降'], True, ['上升']),
    ('TP週EMA趨勢', ['上升', '持平', '下降'], True, ['上升']),
    ('StochRSI_交點等級',
     ['極度超賣', '超賣', '弱勢反彈／超賣修復', '偏弱', '中性',
      '偏強', '強勢', '超買／強勢', '極度超買', '資料不足'],
     True,
     ['極度超賣', '超賣', '弱勢反彈／超賣修復', '偏弱', '中性', '偏強']),
    # ★ NEW：RSI（14）等級（預設與 StochRSI 相同）
    ('RSI（14）等級',
     ['極度超賣', '超賣', '弱勢反彈／超賣修復', '偏弱', '中性',
      '偏強', '強勢', '超買／強勢', '極度超買', '資料不足'],
     True,
     ['極度超賣', '超賣', '弱勢反彈／超賣修復', '偏弱', '中性', '偏強']),
    # ★ NEW：RSI14連續3天
    ('RSI14連續3天', ['O', 'X'], False, ['O']),
    # ★ NEW：RSI（6）趨勢
    ('RSI（6）趨勢', ['向上', '持平', '下降'], False, ['向上', '持平']),
    ('stochRSI最近交叉方向', ['金叉', '死叉'], True, ['金叉']),
    ('StochRSI_K_趨勢',
     ['明顯上升', '緩步上升', '持平', '緩步下降', '明顯下降'],
     True, ['明顯上升', '緩步上升', '持平']),
    ('MACD紅綠柱', ['紅柱', '綠柱'], True, ['紅柱']),
    ('J線位置', ['>0', '<0'], True, ['>0']),
    ('J線方向', ['上升', '下降', '持平'], True, ['上升', '持平']),
    ('MFI方向', ['上升', '下降', '持平'], True, ['上升', '持平']),
    ('OBV方向', ['上升', '下降', '持平'], True, ['上升', '持平']),
    # ★ NEW：型態（中文顯示，實際值由 CATEGORICAL_VALUE_MAP 對應）
    ('型態', ['W型態', 'M型態', '無型態'], False, ['W型態']),
    # 底底高（維持原樣）
    ('底底高', ['O', 'X', '缺U值', '缺D值', '缺U值及D值'], False, ['O']),
    # 突破狀態（維持原樣）
    ('突破狀態',
     ['已突破', '接近', '未突破', '已跌破', '未跌破'],
     False, ['已突破', '接近']),
    # 均線 TP 條件
    ('滿足最後交易日均線TP條件', ['O', 'X'], False, ['O']),
    # TP3線糾結K棒型態
    ('TP3線糾結K棒型態', ['紅K棒', '綠K棒'], False, ['紅K棒']),
    # 標準3線糾結K棒型態
    ('標準3線糾結K棒型態', ['紅K棒', '綠K棒'], False, ['紅K棒']),
    # CCI 穿越 100
    ('滿足最後交易日CCI穿越100', ['O', 'X'], False, ['O']),
    # ★ NEW：SK-SD 最後交易日交點型態
    ('sk-sd交點型態', ['金叉', '死叉', '無'], False, ['金叉']),
    # ★ NEW：最後交易日sk是否大於sd
    ('最後交易日sk是否大於sd', ['O', 'X'], False, ['O']),
    ('PVO上穿0軸', ['O', 'X'], False, ['O']),
    ('布林突破', ['O', 'X'], False, ['O']),
    # ★ V68.3：布林下軌大於EMA144（EMA144 < 布林下軌即符合）
    ('布林下軌大於EMA144', ['O', 'X'], False, ['O']),
    # ★ V68.4：紅K實體佔布林7成（收紅且實體 >= 布林空間 70%）
    ('紅K實體佔布林7成', ['O', 'X'], False, ['O']),
    # ★ NEW：Mansfield20RS>0軸
    ('Mansfield20RS>0軸', ['O', 'X'], False, ['O']),
]

# ★ 類別欄位的「顯示名稱 → 實際值」映射（僅型態需要）
CATEGORICAL_VALUE_MAP = {
    '型態': {
        'W型態': 'W',
        'M型態': 'M',
        '無型態': '',
    },
}

# 數值型欄位（共通）：(欄位名, 最小值, 最大值, 預設值, 步進, 預設勾選)
NUMERIC_FIELDS_COMMON = [
    ('實收資本額（億）', 0.0, 10000.0, (0.0, 10000.0), 0.5, False),
    ('符合數', 0.0, 28.0, (0.0, 28.0), 1.0, False),
    ('Hurst Exponent', 0.0, 100.0, (50.0, 100.0), 1.0, True),
    ('STC數值', -100.0, 200.0, (0.0, 80.0), 1.0, True),
    ('StochRSI_K', -100.0, 200.0, (0.0, 80.0), 1.0, True),
    ('RSI（6）', 0.0, 100.0, (0.0, 80.0), 1.0, True),
    ('當時J值', -100.0, 200.0, (0.0, 80.0), 1.0, True),
    # ★ 新增：最後交易日TP3線糾結（單位：比值，通常 < 0.1）
    ('最後交易日TP3線糾結', 0.0, 1.0, (0.0, 1.0), 0.001, False),
    # ★ 新增：最後交易日標準3線糾結（單位：比值）
    ('最後交易日標準3線糾結', 0.0, 1.0, (0.0, 1.0), 0.001, False),
]

# 數值型欄位（換手率，日線/週線不同）
NUMERIC_FIELDS_TURNOVER_DAILY = [
    ('單日換手率％', 0.0, 100.0, (0.0, 100.0), 0.1, False),
    ('5期均換手率％', 0.0, 100.0, (0.0, 100.0), 0.1, False),
    ('20期均換手率％', 0.0, 100.0, (0.0, 100.0), 0.1, False),
    ('換手率5期比', 0.0, 10.0, (0.0, 10.0), 0.1, False),
    ('換手率20期比', 0.0, 10.0, (0.0, 10.0), 0.1, False),
]
NUMERIC_FIELDS_TURNOVER_WEEKLY = [
    ('單週換手率％', 0.0, 100.0, (0.0, 100.0), 0.1, False),
    ('5期均換手率％', 0.0, 100.0, (0.0, 100.0), 0.1, False),
    ('20期均換手率％', 0.0, 100.0, (0.0, 100.0), 0.1, False),
    ('換手率5期比', 0.0, 10.0, (0.0, 10.0), 0.1, False),
    ('換手率20期比', 0.0, 10.0, (0.0, 10.0), 0.1, False),
]


def get_numeric_fields(period_label):
    if period_label == 'daily':
        return NUMERIC_FIELDS_COMMON + NUMERIC_FIELDS_TURNOVER_DAILY
    return NUMERIC_FIELDS_COMMON + NUMERIC_FIELDS_TURNOVER_WEEKLY
# =========================
# 資料讀取
# =========================
def list_simply_dates():
    """列出所有 available 的日期（YYYYMMDD）"""
    if not os.path.exists(get_active_data_dir()):
        return []
    pat = re.compile(r'^IndexCross_(\d{8})_daily\.xlsx$')
    dates = set()
    for f in os.listdir(get_active_data_dir()):
        m = pat.match(f)
        if m:
            dates.add(m.group(1))
    return sorted(dates, reverse=True)


@st.cache_data(show_spinner=False)
def load_simply(date_str, period_label):
    path = os.path.join(get_active_data_dir(), f"IndexCross_{date_str}_{period_label}.xlsx")
    if not os.path.exists(path):
        return None
    try:
        return pd.read_excel(path, sheet_name=0)
    except Exception:
        return None


def list_tp_cross_dates():
    """列出所有 available 的 TP_cross 日期（YYYYMMDD）"""
    if not os.path.exists(get_active_data_dir()):
        return []
    pat = re.compile(r'^TP_cross_(\d{8})_daily\.xlsx$')
    dates = set()
    for f in os.listdir(get_active_data_dir()):
        m = pat.match(f)
        if m:
            dates.add(m.group(1))
    return sorted(dates, reverse=True)


@st.cache_data(show_spinner=False)
def load_tp_cross(date_str, period_label):
    """讀取 TP_cross_YYYYMMDD_daily.xlsx 或 _weekly.xlsx"""
    path = os.path.join(get_active_data_dir(), f"TP_cross_{date_str}_{period_label}.xlsx")
    if not os.path.exists(path):
        return None
    try:
        return pd.read_excel(path, sheet_name=0)
    except Exception:
        return None


def _get_week_friday_str(date_str):
    """
    給定 YYYYMMDD 字串，回傳該日期當週星期五的 YYYYMMDD 字串。
    例如：20261224（週四）-> 20261225（週五）。
    """
    try:
        dt = datetime.strptime(date_str, '%Y%m%d')
        # weekday(): 週一=0 ... 週四=3, 週五=4, 週六=5, 週日=6
        days_to_friday = 4 - dt.weekday()
        friday_dt = dt + timedelta(days=days_to_friday)
        return friday_dt.strftime('%Y%m%d')
    except Exception:
        return date_str


def _get_downtrend_search_dirs():
    active = get_active_data_dir()
    dirs = []
    for d in [active, BASE_OUTPUT_DIR]:
        if os.path.exists(d) and d not in dirs:
            dirs.append(d)
    return dirs


def list_breakout_20ma_files(period_label):
    """回傳由新到舊排序的 [(date_str, filename, full_path), ...]"""
    pat = re.compile(rf'^downtrend_breakout_scored_(\d{{8}})_{period_label}\.xlsx$')
    items = []
    seen = set()
    for d in _get_downtrend_search_dirs():
        for f in os.listdir(d):
            m = pat.match(f)
            if m and f not in seen:
                seen.add(f)
                items.append((m.group(1), f, os.path.join(d, f)))
    items.sort(key=lambda x: x[0], reverse=True)
    return items


@st.cache_data(show_spinner=False)
def load_downtrend_sheet(full_path, sheet_name=0):
    if not full_path or not os.path.exists(full_path):
        return None
    try:
        return pd.read_excel(full_path, sheet_name=sheet_name)
    except Exception:
        return None


def list_strsi_gold_cross_files(period_label):
    """
    列出目前日期資料夾內所有 stRSI_gold_cross_YYYYMMDD_{period_label}.xlsx，
    回傳由新到舊排序的 [(date_str, filename), ...]
    """
    active_dir = get_active_data_dir()
    if not os.path.exists(active_dir):
        return []
    pat = re.compile(rf'^stRSI_gold_cross_(\d{{8}})_{period_label}\.xlsx$')
    items = []
    for f in os.listdir(active_dir):
        m = pat.match(f)
        if m:
            items.append((m.group(1), f))
    items.sort(key=lambda x: x[0], reverse=True)
    return items


@st.cache_data(show_spinner=False)
def _load_strsi_gold_cross_cached(full_path):
    if not os.path.exists(full_path):
        return None
    try:
        return pd.read_excel(full_path, sheet_name=0)
    except Exception:
        return None


def load_strsi_gold_cross_by_filename(filename):
    """依指定檔名讀取目前日期資料夾下的 stRSI_gold_cross xlsx"""
    path = os.path.join(get_active_data_dir(), filename)
    return _load_strsi_gold_cross_cached(path)


def _get_tp_bb_search_dirs():
    active = get_active_data_dir()
    dirs = []
    for d in [active, BASE_OUTPUT_DIR]:
        if os.path.exists(d) and d not in dirs:
            dirs.append(d)
    return dirs


def list_bb_lower_files(period_label):
    """相容 tp_bb_scored_YYYYMMDD_{period}.xlsx / tp_bb_multifactor_YYYYMMDD_{period}.xlsx / bb_lower_YYYYMMDD_{period}.xlsx"""
    pat = re.compile(rf'^(?:tp_bb_scored|tp_bb_multifactor|bb_lower)_(\d{{8}})_{period_label}\.xlsx$')
    items = []
    seen = set()
    for d in _get_tp_bb_search_dirs():
        for f in os.listdir(d):
            m = pat.match(f)
            if m and f not in seen:
                seen.add(f)
                items.append((m.group(1), f, os.path.join(d, f)))
    items.sort(key=lambda x: x[0], reverse=True)
    return items


@st.cache_data(show_spinner=False)
def load_tp_bb_sheet(full_path, sheet_name=0):
    if not full_path or not os.path.exists(full_path):
        return None
    try:
        return pd.read_excel(full_path, sheet_name=sheet_name)
    except Exception:
        return None


# =========================
# Arrow 相容處理
# =========================
def _arrow_safe(df):
    df = df.copy()
    for c in df.columns:
        if df[c].dtype == object:
            non_null = df[c].dropna()
            if len(non_null) == 0:
                continue
            types = non_null.map(type).nunique()
            if types > 1:
                df[c] = df[c].apply(lambda x: '' if pd.isna(x) else str(x))
    return df


# =========================
# ★ NEW：直通 GitHub 技術子圖（自動把「代號 / 股票代號 / 代碼 / 公司名稱」變成超連結）
# =========================
import json
import urllib.request

GITHUB_CHART_BASE = "https://khslo.github.io/my-charts/"
COMPANIES_JSON_URL = "https://khslo.github.io/my-charts/companies.json"

@st.cache_data(ttl=3600, show_spinner=False)
def _load_company_name_to_code():
    """僅在表格只有「公司名稱」而沒有代號欄時，從 GitHub 反查代號用"""
    try:
        with urllib.request.urlopen(COMPANIES_JSON_URL, timeout=5) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return {str(k).strip(): str(v).strip().zfill(4) for k, v in data.items()}
    except Exception:
        return {}

def _extract_code_4(val):
    if val is None or str(val).strip() == "":
        return ""
    s = re.sub(r"\D", "", str(val))
    return s[:4].zfill(4) if s else ""

def _apply_chart_links(df, column_config=None, default_type="daily"):
    """
    自動將 df 內的「代號 / 股票代號 / 代碼 / 公司名稱」本身轉換為直通 GitHub 秀圖的超連結，
    保留原本顯示文字、欄寬 (width) 與凍結 (pinned) 設定。
    注意：不會修改原始 df，因此 CSV 匯出仍是乾淨文字。
    """
    if df is None or df.empty:
        return df, (dict(column_config) if column_config else {})

    out = df.copy()
    cfg = dict(column_config) if column_config else {}

    code_cols = [c for c in ["代號", "股票代號", "代碼"] if c in out.columns]
    name_col = "公司名稱" if "公司名稱" in out.columns else None

    if not code_cols and not name_col:
        return out, cfg

    # 取得每列對應的 4 碼股票代號
    if code_cols:
        ref_codes = out[code_cols[0]].apply(_extract_code_4)
    else:
        name_map = _load_company_name_to_code()
        ref_codes = out[name_col].astype(str).str.strip().map(lambda n: name_map.get(n, ""))

    def _to_link_list(series):
        links = []
        for raw_txt, c4 in zip(series.fillna("").astype(str), ref_codes):
            label = raw_txt.strip()
            if c4:
                # 直接將原文字放在 #label= 後方，讓 display_text 抓出原樣顯示
                links.append(f"{GITHUB_CHART_BASE}?code={c4}&type={default_type}#label={label}")
            else:
                links.append(label)
        return links

    for col in code_cols + ([name_col] if name_col else []):
        out[col] = _to_link_list(out[col])
        existing = cfg.get(col, {})
        # 保留原本 TextColumn 設定的 pinned 與 width
        pinned = existing.get("pinned", None) if isinstance(existing, dict) else None
        width = existing.get("width", None) if isinstance(existing, dict) else None

        link_kwargs = {
            "label": col,
            "help": f"點擊「{col}」直接開啟 GitHub 技術子圖",
            "display_text": r"#label=(.*)$",
        }
        if pinned is not None:
            link_kwargs["pinned"] = pinned
        if width is not None:
            link_kwargs["width"] = width
        cfg[col] = st.column_config.LinkColumn(**link_kwargs)

    # ★ NEW：在最左側（第 1 欄）動態插入「個股資訊」連結欄位（https://toalpha.tw/stock/xxxx）
    if "個股資訊" in out.columns:
        out = out.drop(columns=["個股資訊"])
    info_links = [f"https://toalpha.tw/stock/{c4}" if c4 else "" for c4 in ref_codes]
    out.insert(0, "個股資訊", info_links)
    cfg["個股資訊"] = st.column_config.LinkColumn(
        label="個股資訊",
        help="點擊前往 ToAlpha 查看個股資訊",
        display_text="個股資訊",
        pinned=True,
        width=85,
    )

    return out, cfg

def _show_df(df, column_config=None, default_type="daily", **kwargs):
    """包裝 st.dataframe：顯示時自動套用超連結，不影響原始 DataFrame"""
    linked_df, linked_cfg = _apply_chart_links(df, column_config=column_config, default_type=default_type)
    return st.dataframe(_arrow_safe(linked_df), column_config=linked_cfg, **kwargs)


# =========================
# 取消全選 回呼
# =========================
def _make_deselect_all_cb(keys):
    """建立「取消全部勾選」的回呼函式。"""
    def cb():
        for k in keys:
            st.session_state[k] = False
    return cb


# =========================
# 篩選 UI 構建（在主區域，不在 sidebar）
# =========================
def build_filter_ui(df, period_label, key_prefix):
    """
    在主區域構建篩選 UI，回傳 filters dict。
    每個欄位前有 checkbox，勾選才展開可選值。
    日期欄位互斥，共用一個 radio。
    頂部提供「取消全部勾選」按鈕。
    日期預設起迄為「當天與當天」。
    """
    filters = {}

    # ---- 收集所有 checkbox 的 key（用於「取消全部勾選」）----
    all_cb_keys = []
    for field in TEXT_FIELDS:
        if field in df.columns:
            all_cb_keys.append(f'{key_prefix}_cb_text_{field}')
    for field, _opts, _dc, _dv in CATEGORICAL_FIELDS:
        if field in df.columns:
            all_cb_keys.append(f'{key_prefix}_cb_cat_{field}')
    # ★ V68.1：收>5/10/20扣 → 收>5/13/21扣
    if '收>5/13/21扣' in df.columns:
        all_cb_keys.append(f'{key_prefix}_cb_deduct_check')
    for field, _lo, _hi, _dv, _st, _dc in get_numeric_fields(period_label):
        if field in df.columns:
            all_cb_keys.append(f'{key_prefix}_cb_num_{field}')

    # ---- 初始化：若 key 不存在，依預設值寫入 ----
    for field, _opts, default_checked, _dv in CATEGORICAL_FIELDS:
        if field in df.columns:
            k = f'{key_prefix}_cb_cat_{field}'
            if k not in st.session_state:
                st.session_state[k] = default_checked
    for field, _lo, _hi, _dv, _st, default_checked in get_numeric_fields(period_label):
        if field in df.columns:
            k = f'{key_prefix}_cb_num_{field}'
            if k not in st.session_state:
                st.session_state[k] = default_checked
    for field in TEXT_FIELDS:
        if field in df.columns:
            k = f'{key_prefix}_cb_text_{field}'
            if k not in st.session_state:
                st.session_state[k] = False

    # ---- 全域操作按鈕 ----
    btn_col1, btn_col2 = st.columns([1, 3])
    with btn_col1:
        st.button(
            "🧹 取消全部勾選",
            key=f'{key_prefix}_deselect_all',
            on_click=_make_deselect_all_cb(all_cb_keys),
            use_container_width=True,
        )
    with btn_col2:
        st.caption("💡 點擊後會取消所有已勾選的篩選欄位，再按下方「開始執行」重新篩選")

    # ---- 文字欄位 ----
    with st.expander("📝 文字欄位（關鍵字搜尋）", expanded=False):
        for field in TEXT_FIELDS:
            if field not in df.columns:
                continue
            cb_key = f'{key_prefix}_cb_text_{field}'
            is_checked = st.checkbox(field, key=cb_key)
            if is_checked:
                val = st.text_input(
                    f"{field} 關鍵字",
                    key=f'{key_prefix}_text_{field}',
                    placeholder='留空則不篩選',
                )
                if val and val.strip():
                    filters[field] = val.strip()

    # ---- 日期欄位（互斥）----
    date_fields_present = [f for f in DATE_FIELDS if f in df.columns]
    if date_fields_present:
        with st.expander("📅 日期欄位（僅能選一個）", expanded=False):
            selected = st.radio(
                "選擇要篩選的日期欄位",
                options=['不啟用'] + date_fields_present,
                index=0,
                horizontal=True,
                key=f'{key_prefix}_date_field_radio',
            )
            if selected != '不啟用':
                # ★ 預設日期起迄改為「當天與當天」
                today = datetime.today().date()
                default_range = (today, today)
                d = st.date_input(
                    f"{selected} 日期區間",
                    value=default_range,
                    key=f'{key_prefix}_date_range_{selected}',
                )
                if isinstance(d, tuple) and len(d) == 2:
                    filters['_date_field'] = selected
                    filters['_date_range'] = d

    # ---- 類別型欄位 ----
    with st.expander("🏷️ 類別型欄位", expanded=True):
        for field, options, default_checked, default_val in CATEGORICAL_FIELDS:
            if field not in df.columns:
                continue
            cb_key = f'{key_prefix}_cb_cat_{field}'
            is_checked = st.checkbox(field, key=cb_key)
            if is_checked:
                safe_default = [v for v in default_val if v in options]
                val = st.multiselect(
                    f"{field} 選項",
                    options=options,
                    default=safe_default,
                    key=f'{key_prefix}_cat_{field}',
                    label_visibility='collapsed',
                )
                if val:
                    filters[field] = val

    # ---- ★ NEW：收>5/13/21扣（專屬 expander，V68.1：原 收>5/10/20扣）----
    if '收>5/13/21扣' in df.columns:
        with st.expander("🎯 收>5/13/21扣", expanded=False):
            cb_key = f'{key_prefix}_cb_deduct_check'
            if cb_key not in st.session_state:
                st.session_state[cb_key] = False
            is_checked = st.checkbox(
                '收>5/13/21扣（收盤同時大於 5/13/21MA 扣抵值）',
                key=cb_key,
            )
            if is_checked:
                val = st.multiselect(
                    "收>5/13/21扣 選項",
                    options=['O', 'X'],
                    default=['O'],
                    key=f'{key_prefix}_deduct_check_val',
                    label_visibility='collapsed',
                )
                if val:
                    filters['收>5/13/21扣'] = val
    # ---- ★ NEW：布林四區域（selectbox 單選）----
    boll_zone_all = ['布林上軌之上', '布林上軌與中軌間',
                     '布林中軌與下軌間', '布林下軌之下']
    boll_zone_present = [c for c in boll_zone_all if c in df.columns]
    if boll_zone_present:
        with st.expander("📊 布林四區域（單選）", expanded=False):
            opts = ['不啟用'] + boll_zone_present
            sel = st.selectbox(
                "選擇布林區域（篩選最後交易日收盤落在哪一區）",
                options=opts,
                index=0,
                key=f'{key_prefix}_boll_zone',
            )
            if sel != '不啟用':
                filters['_boll_zone'] = sel


    # ---- 數值型欄位 ----
    with st.expander("🔢 數值型欄位", expanded=True):
        for field, lo, hi, default_val, step, default_checked in get_numeric_fields(period_label):
            if field not in df.columns:
                continue
            cb_key = f'{key_prefix}_cb_num_{field}'
            is_checked = st.checkbox(field, key=cb_key)
            if is_checked:
                val = st.slider(
                    f"{field} 範圍",
                    min_value=float(lo),
                    max_value=float(hi),
                    value=(float(default_val[0]), float(default_val[1])),
                    step=float(step),
                    key=f'{key_prefix}_num_{field}',
                    label_visibility='collapsed',
                )
                filters[field] = val

    return filters
# =========================
# 篩選邏輯
# =========================
def apply_filters(df, filters):
    if df is None or df.empty:
        return df
    mask = pd.Series([True] * len(df), index=df.index)

    # 日期欄位
    if '_date_field' in filters and '_date_range' in filters:
        date_col = filters['_date_field']
        start, end = filters['_date_range']
        if date_col in df.columns:
            s = pd.to_datetime(df[date_col], format='mixed',errors='coerce')
            mask = mask & s.notna() & \
                   (s >= pd.to_datetime(start)) & \
                   (s <= pd.to_datetime(end))

    # ★ NEW：布林四區域（selectbox 單選，值為欄位名）
    if '_boll_zone' in filters:
        col = filters['_boll_zone']
        if col in df.columns:
            mask = mask & (df[col].astype(str).str.strip() == 'O')

    # 其他欄位
    for field, val in filters.items():
        if field.startswith('_'):
            continue
        if field not in df.columns:
            continue
        if isinstance(val, str):
            mask = mask & df[field].astype(str).str.contains(
                val, case=False, na=False, regex=False)
        elif isinstance(val, list):
            # ★ NEW：若該欄位有「顯示名稱→實際值」映射，先轉換
            if field in CATEGORICAL_VALUE_MAP:
                vmap = CATEGORICAL_VALUE_MAP[field]
                raw_vals = [vmap.get(v, v) for v in val]
                # 空字串與 NaN 都要視為「無」
                s = df[field].fillna('').astype(str).str.strip()
                mask = mask & s.isin([str(v) for v in raw_vals])
            else:
                mask = mask & df[field].astype(str).isin([str(v) for v in val])
        elif isinstance(val, tuple) and len(val) == 2:
            s = pd.to_numeric(df[field], errors='coerce')
            mask = mask & s.notna() & (s >= val[0]) & (s <= val[1])

    return df[mask].copy()


# =========================
# 結果顯示
# =========================
def _calc_table_height(n_rows, row_px=35, header_px=40, min_h=80, max_h=800):
    """依列數動態計算 dataframe 高度，避免大量空白列。"""
    if n_rows <= 0:
        return min_h
    h = header_px + row_px * n_rows
    return int(min(max(h, min_h), max_h))


def _build_pinned_config(df, extra_pinned=None):
    """建立凍結欄位 config；只保留 df 實際存在的欄位。"""
    pinned_cfg = {
        '代號':            st.column_config.TextColumn('代號', pinned=True),
        '公司名稱':        st.column_config.TextColumn('公司名稱', pinned=True),
        '產業類別':        st.column_config.TextColumn('產業類別', pinned=True),
        '實收資本額（億）': st.column_config.NumberColumn('實收資本額（億）', pinned=True),
    }
    if extra_pinned:
        for k, v in extra_pinned.items():
            pinned_cfg[k] = v
    return {k: v for k, v in pinned_cfg.items() if k in df.columns}


def render_result(df, key_prefix, extra_pinned=None, sort_by=None, sort_ascending=True):
    if df is None or df.empty:
        st.warning("🔍 查無符合條件的股票")
        return

    # ★ 排序（若有指定）
    if sort_by and sort_by in df.columns:
        df = df.sort_values(sort_by, ascending=sort_ascending,
                            na_position='last').reset_index(drop=True)

    # ============================================================
    # ★ 關鍵：把所有「要凍結的欄位」推到 DataFrame 最左邊，
    #   且順序與 column_config 完全一致，Streamlit 才會全部凍結。
    # ============================================================
    pinned_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    if extra_pinned:
        for k in extra_pinned.keys():
            if k not in pinned_order:
                pinned_order.append(k)
    pinned_order = [c for c in pinned_order if c in df.columns]

    if pinned_order:
        other_cols = [c for c in df.columns if c not in pinned_order]
        df = df[pinned_order + other_cols]

    st.success(f"✅ 共 {len(df)} 檔符合")

    column_config = _build_pinned_config(df, extra_pinned=extra_pinned)
    chart_type = 'weekly' if 'weekly' in str(key_prefix).lower() else 'daily'
    linked_df, linked_cfg = _apply_chart_links(df, column_config=column_config, default_type=chart_type)

    st.data_editor(
        _arrow_safe(linked_df),
        width='stretch',
        height=_calc_table_height(len(linked_df)),
        column_config=linked_cfg,
        column_order=list(linked_df.columns),
        hide_index=True,
        disabled=True,  # 设为只读
        key=f'{key_prefix}_editor_{datetime.now().timestamp()}',  # 确保 key 唯一
    )

    csv = df.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出篩選結果（CSV）",
        data=csv,
        file_name=f"filtered_{key_prefix}_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )
    # =========================
# Tab 1：日線
# =========================
def render_tab_daily():
    st.header("🔵 日線模式")
    period_label = 'daily'
    key_prefix = 'daily'

    date_str = st.session_state.get('selected_date')
    if not date_str:
        st.info("👈 請先在左側選擇日期")
        return

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    st.caption(f"📂 IndexCross_{date_str}_{period_label}.xlsx（共 {len(df)} 檔）")

    filters = build_filter_ui(df, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行（日線）",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df, filters)
        st.session_state['daily_result'] = result
        st.session_state['daily_date'] = date_str

    stored_date = st.session_state.get('daily_date')
    if stored_date and stored_date != date_str:
        st.warning(f"⚠️ 你儲存的結果日期是 {stored_date}，"
                   f"目前側邊欄選擇的日期是 {date_str}，請重新執行篩選")

    if 'daily_result' in st.session_state:
        st.markdown("---")
        render_result(st.session_state['daily_result'], key_prefix)
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


# =========================
# Tab 2：週線
# =========================
def render_tab_weekly():
    st.header("🟢 週線模式")
    period_label = 'weekly'
    key_prefix = 'weekly'

    date_str = st.session_state.get('selected_date')
    if not date_str:
        st.info("👈 請先在左側選擇日期")
        return

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    st.caption(f"📂 IndexCross_{date_str}_{period_label}.xlsx（共 {len(df)} 檔）")

    filters = build_filter_ui(df, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行（週線）",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df, filters)
        st.session_state['weekly_result'] = result
        st.session_state['weekly_date'] = date_str

    stored_date = st.session_state.get('weekly_date')
    if stored_date and stored_date != date_str:
        st.warning(f"⚠️ 你儲存的結果日期是 {stored_date}，"
                   f"目前側邊欄選擇的日期是 {date_str}，請重新執行篩選")

    if 'weekly_result' in st.session_state:
        st.markdown("---")
        render_result(st.session_state['weekly_result'], key_prefix)
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


# =========================
# Tab 4/5：3線糾結 + 紅K棒
#   - 日期鎖定為最新交易日
#   - 硬過濾：最後交易日標準3線糾結 非空 且 標準3線糾結K棒型態 == '紅K棒'
#   - 其餘提供與 Tab1/Tab2 相同的完整篩選 UI
# =========================
def render_tab_3line(period_label, key_prefix, title):
    st.header(title)

    # ---- 日期鎖定為最新交易日 ----
    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]  # 已 reverse=True，取最新
    st.caption(f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）")

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    # ---- 檢查欄位是否存在 ----
    col_3line = '最後交易日標準3線糾結'
    col_type  = '標準3線糾結K棒型態'
    missing = [c for c in [col_3line, col_type] if c not in df.columns]
    if missing:
        st.error(
            f"❌ 此日期檔案缺少欄位：{'、'.join(missing)}\n\n"
            f"請用新版（V68 以上）重新產出 IndexCross_{date_str}_{period_label}.xlsx"
        )
        return

    # ---- 硬過濾：非空 + 紅K棒 ----
    mask = df[col_3line].notna() & (df[col_type].astype(str).str.strip() == '紅K棒')
    df_filtered = df[mask].copy()

    if df_filtered.empty:
        st.warning("🔍 此日期無符合『3線糾結 + 紅K棒』的個股")
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → 3線糾結+紅K棒 **{len(df_filtered)} 檔**）"
    )

    # ---- 沿用 Tab1/Tab2 的篩選 UI ----
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        # 把 3line 欄位與基本欄位重排到前面（與釘選順序一致）
        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_3line, col_type]
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    # ---- 若儲存的結果日期與目前最新日期不同，提示 ----
    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    # ---- 顯示結果 ----
    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        extra_pinned = {
            col_3line: st.column_config.NumberColumn(
                col_3line, pinned=True, format='%.5f'),
            col_type: st.column_config.TextColumn(
                col_type, pinned=True),
        }
        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
            sort_by=col_3line,
            sort_ascending=True,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


# =========================
# Tab 7/8：均線色帶（日線 / 週線）
#   - 日期鎖定為最新交易日
#   - 硬過濾：滿足最後交易日均線色帶條件 == 'O'
#   - 其餘提供與 Tab1/Tab2 相同的完整篩選 UI
# =========================
def render_tab_ma_ribbon(period_label, key_prefix, title):
    st.header(title)

    # ---- 日期鎖定為最新交易日 ----
    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]  # 已 reverse=True，取最新
    st.caption(f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）")

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    # ---- 檢查欄位是否存在 ----
    col_ribbon = '滿足最後交易日均線TP條件'
    if col_ribbon not in df.columns:
        st.error(
            f"❌ 此日期檔案缺少欄位：{col_ribbon}\n\n"
            f"請用新版重新產出 IndexCross_{date_str}_{period_label}.xlsx"
        )
        return

    # ---- 硬過濾：== 'O' ----
    mask = df[col_ribbon].astype(str).str.strip() == 'O'
    df_filtered = df[mask].copy()

    if df_filtered.empty:
        st.warning("🔍 此日期無符合『最後交易日均線TP條件』的個股")
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → 均線TP **{len(df_filtered)} 檔**）"
    )

    # ---- 沿用 Tab1/Tab2 的篩選 UI ----
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        # 把色帶欄位與基本欄位重排到前面（與釘選順序一致）
        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_ribbon]
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    # ---- 若儲存的結果日期與目前最新日期不同，提示 ----
    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    # ---- 顯示結果 ----
    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        extra_pinned = {
            col_ribbon: st.column_config.TextColumn(col_ribbon, pinned=True),
        }
        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")
# =========================
# Tab 10/11：CCI 穿越 100（日線 / 週線）
#   - 日期鎖定為最新交易日
#   - 硬過濾：滿足最後交易日CCI穿越100 == 'O'
#   - 其餘提供與 Tab1/Tab2 相同的完整篩選 UI
# =========================
def render_tab_cci(period_label, key_prefix, title):
    st.header(title)

    # ---- 日期鎖定為最新交易日 ----
    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]  # 已 reverse=True，取最新
    st.caption(f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）")

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    # ---- 檢查欄位是否存在 ----
    col_cci = '滿足最後交易日CCI穿越100'
    if col_cci not in df.columns:
        st.error(
            f"❌ 此日期檔案缺少欄位：{col_cci}\n\n"
            f"請用新版重新產出 IndexCross_{date_str}_{period_label}.xlsx"
        )
        return

    # ---- 硬過濾：== 'O' ----
    mask = df[col_cci].astype(str).str.strip() == 'O'
    df_filtered = df[mask].copy()

    if df_filtered.empty:
        st.warning("🔍 此日期無符合『最後交易日CCI穿越100』的個股")
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → CCI穿越100 **{len(df_filtered)} 檔**）"
    )

    # ---- 沿用 Tab1/Tab2 的篩選 UI ----
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        # 把 CCI 欄位與基本欄位重排到前面（與釘選順序一致）
        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_cci]
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    # ---- 若儲存的結果日期與目前最新日期不同，提示 ----
    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    # ---- 顯示結果 ----
    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        extra_pinned = {
            col_cci: st.column_config.TextColumn(col_cci, pinned=True),
        }
        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


# =========================
# Tab 3：日週交集
# =========================
def render_tab_intersection():
    st.header("🔀 日週交集")

    df_daily = st.session_state.get('daily_result')
    df_weekly = st.session_state.get('weekly_result')

    if df_daily is None or df_weekly is None:
        st.info("👈 請先在「日線模式」與「週線模式」分別執行篩選，"
                "交集結果會自動顯示在這裡")
        return

    daily_date = st.session_state.get('daily_date', '?')
    weekly_date = st.session_state.get('weekly_date', '?')

    st.caption(f"📂 日線結果：{daily_date}（{len(df_daily)} 檔）"
               f"　|　週線結果：{weekly_date}（{len(df_weekly)} 檔）")

    codes_d = set(df_daily['代號'].astype(str))
    codes_w = set(df_weekly['代號'].astype(str))
    common = codes_d & codes_w

    if not common:
        st.warning(f"🔍 查無交集"
                   f"（日線 {len(codes_d)} 檔、週線 {len(codes_w)} 檔，"
                   f"無相同個股）")
        return

    st.success(f"✅ 日線符合 {len(codes_d)} 檔、週線符合 {len(codes_w)} 檔，"
               f"交集 {len(common)} 檔")

    # 只顯示基本 4 欄
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    base_cols = [c for c in base_cols if c in df_daily.columns]
    result = df_daily[df_daily['代號'].astype(str).isin(common)][base_cols].copy()
    result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    _show_df(
        result,
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"intersection_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key='intersection_download_csv',
    )


# =========================
# Tab 6：日週3線糾結交集
# =========================
def render_tab_intersection_3line():
    st.header("🔀 日週3線糾結交集")

    df_d = st.session_state.get('daily_3line_result')
    df_w = st.session_state.get('weekly_3line_result')

    if df_d is None or df_w is None:
        st.info("👈 請先在「日線3線糾結」與「週線3線糾結」分別執行篩選，"
                "交集結果會自動顯示在這裡")
        return

    daily_date  = st.session_state.get('daily_3line_date', '?')
    weekly_date = st.session_state.get('weekly_3line_date', '?')

    st.caption(
        f"📂 日線3線結果：{daily_date}（{len(df_d)} 檔）"
        f"　|　週線3線結果：{weekly_date}（{len(df_w)} 檔）"
    )

    codes_d = set(df_d['代號'].astype(str))
    codes_w = set(df_w['代號'].astype(str))
    common = codes_d & codes_w

    if not common:
        st.warning(
            f"🔍 查無交集（日線 {len(codes_d)} 檔、週線 {len(codes_w)} 檔，無相同個股）"
        )
        return

    st.success(
        f"✅ 日線3線符合 {len(codes_d)} 檔、週線3線符合 {len(codes_w)} 檔，"
        f"日週共振 **{len(common)} 檔**"
    )

    # 只顯示基本 4 欄
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    base_cols = [c for c in base_cols if c in df_d.columns]
    result = df_d[df_d['代號'].astype(str).isin(common)][base_cols].copy()
    result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    _show_df(
        result,
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"intersection_3line_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key='intersection_3line_download_csv',
    )


# =========================
# Tab 9：日週均線色帶交集
# =========================
def render_tab_intersection_ribbon():
    st.header("🔀 日週均線TP交集")

    df_d = st.session_state.get('daily_ribbon_result')
    df_w = st.session_state.get('weekly_ribbon_result')

    if df_d is None or df_w is None:
        st.info("👈 請先在「日線均線TP」與「週線均線TP」分別執行篩選，"
                "交集結果會自動顯示在這裡")
        return

    daily_date  = st.session_state.get('daily_ribbon_date', '?')
    weekly_date = st.session_state.get('weekly_ribbon_date', '?')

    st.caption(
        f"📂 日線結果：{daily_date}（{len(df_d)} 檔）"
        f"　|　週線結果：{weekly_date}（{len(df_w)} 檔）"
    )

    codes_d = set(df_d['代號'].astype(str))
    codes_w = set(df_w['代號'].astype(str))
    common = codes_d & codes_w

    if not common:
        st.warning(
            f"🔍 查無交集（日線 {len(codes_d)} 檔、週線 {len(codes_w)} 檔，無相同個股）"
        )
        return

    st.success(
        f"✅ 日線符合 {len(codes_d)} 檔、週線符合 {len(codes_w)} 檔，"
        f"日週共振 **{len(common)} 檔**"
    )

    # 只顯示基本 4 欄
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    base_cols = [c for c in base_cols if c in df_d.columns]
    result = df_d[df_d['代號'].astype(str).isin(common)][base_cols].copy()
    result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    _show_df(
        result,
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"intersection_ribbon_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key='intersection_ribbon_download_csv',
    )

# =========================
# Tab 12：日週 CCI 穿越 100 交集
# =========================
def render_tab_intersection_cci():
    st.header("🔀 日週CCI穿越100交集")

    df_d = st.session_state.get('daily_cci_result')
    df_w = st.session_state.get('weekly_cci_result')

    if df_d is None or df_w is None:
        st.info("👈 請先在「日線CCI穿越100」與「週線CCI穿越100」分別執行篩選，"
                "交集結果會自動顯示在這裡")
        return

    daily_date  = st.session_state.get('daily_cci_date', '?')
    weekly_date = st.session_state.get('weekly_cci_date', '?')

    st.caption(
        f"📂 日線結果：{daily_date}（{len(df_d)} 檔）"
        f"　|　週線結果：{weekly_date}（{len(df_w)} 檔）"
    )

    codes_d = set(df_d['代號'].astype(str))
    codes_w = set(df_w['代號'].astype(str))
    common = codes_d & codes_w

    if not common:
        st.warning(
            f"🔍 查無交集（日線 {len(codes_d)} 檔、週線 {len(codes_w)} 檔，無相同個股）"
        )
        return

    st.success(
        f"✅ 日線符合 {len(codes_d)} 檔、週線符合 {len(codes_w)} 檔，"
        f"日週共振 **{len(common)} 檔**"
    )

    # 只顯示基本 4 欄
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    base_cols = [c for c in base_cols if c in df_d.columns]
    result = df_d[df_d['代號'].astype(str).isin(common)][base_cols].copy()
    result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    _show_df(
        result,
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"intersection_cci_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key='intersection_cci_download_csv',
    )

# =========================
# Tab 13：日週 Mansfield 交集
#   - 日期鎖定為最新交易日
#   - 硬過濾：Mansfield20RS>0軸 == 'O'（日線 + 週線各自）
#   - 交集顯示基本 4 欄 + Mansfield20RS 數值
# =========================
def render_tab_intersection_mansfield():
    st.header("🔀 日週 Mansfield 交集")

    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]
    st.caption(f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）")

    df_d = load_simply(date_str, 'daily')
    df_w = load_simply(date_str, 'weekly')
    if df_d is None or df_w is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_daily.xlsx 或 _weekly.xlsx")
        return

    col_mansfield_flag = 'Mansfield20RS>0軸'
    col_mansfield_val  = 'Mansfield20RS'

    # ---- 檢查欄位 ----
    for df_, label, period in [(df_d, '日線', 'daily'), (df_w, '週線', 'weekly')]:
        if col_mansfield_flag not in df_.columns:
            st.error(
                f"❌ {label}檔案缺少欄位：{col_mansfield_flag}\n\n"
                f"請用新版重新產出 IndexCross_{date_str}_{period}.xlsx"
            )
            return

    # ---- 硬過濾 ----
    df_d_f = df_d[df_d[col_mansfield_flag].astype(str).str.strip() == 'O'].copy()
    df_w_f = df_w[df_w[col_mansfield_flag].astype(str).str.strip() == 'O'].copy()

    codes_d = set(df_d_f['代號'].astype(str))
    codes_w = set(df_w_f['代號'].astype(str))
    common = codes_d & codes_w

    st.caption(
        f"📂 日線 Mansfield>0軸：**{len(codes_d)}** 檔"
        f"　|　週線 Mansfield>0軸：**{len(codes_w)}** 檔"
        f"　|　交集：**{len(common)}** 檔"
    )

    if not common:
        st.warning("🔍 查無日週 Mansfield 交集")
        return

    st.success(f"✅ 日週 Mansfield 共振 **{len(common)} 檔**")

    # ---- 顯示基本 4 欄 + Mansfield20RS ----
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    if col_mansfield_val in df_d_f.columns:
        base_cols.append(col_mansfield_val)
    base_cols = [c for c in base_cols if c in df_d_f.columns]

    result = df_d_f[df_d_f['代號'].astype(str).isin(common)][base_cols].copy()
    # 依 Mansfield20RS 由高到低排序（若存在）
    if col_mansfield_val in result.columns:
        result = result.sort_values(col_mansfield_val,
                                    ascending=False,
                                    na_position='last').reset_index(drop=True)
    else:
        result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    _show_df(
        result,
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"intersection_mansfield_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key='intersection_mansfield_download_csv',
    )
# =========================
# Tab 14/15：丹贊格選股（日線 / 週線）
#   - 日期鎖定為最新交易日
#   - 硬過濾：(最後交易日sk是否大於sd == 'O') 且 (最後日期10EMA>20EMA>50SMA>200SMA == 'O')
#   - 排序：丹贊格3線糾結值 由小到大（越小越糾結）
#   - 缺欄位時：顯示警告 + 空表格（不終止）
# =========================
def render_tab_danzan(period_label, key_prefix, title):
    st.header(title)

    # ---- 日期鎖定為最新交易日 ----
    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]  # 已 reverse=True，取最新
    st.caption(f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）")

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    col_sk = '最後交易日sk是否大於sd'
    col_ma = '最後日期10EMA>20EMA>50SMA>200SMA'
    col_dz3 = '丹贊格3線糾結值'

    # ---- 檢查欄位（缺欄位 → 顯示警告 + 空表格，不終止）----
    missing = [c for c in [col_sk, col_ma] if c not in df.columns]
    if missing:
        st.warning(
            f"⚠️ 此檔案缺少欄位：{'、'.join(missing)}，無法進行丹贊格硬過濾"
        )
        st.info(
            f"📋 由於欄位缺失，無法進行篩選。"
            f"請用新版重新產出 IndexCross_{date_str}_{period_label}.xlsx"
        )
        empty_cols = [c for c in ['代號', '公司名稱', '產業類別', '實收資本額（億）']
                      if c in df.columns]
        st.dataframe(pd.DataFrame(columns=empty_cols), width='stretch')
        return

    # ---- 硬過濾 ----
    mask = (df[col_sk].astype(str).str.strip() == 'O') & \
           (df[col_ma].astype(str).str.strip() == 'O')
    df_filtered = df[mask].copy()

    if df_filtered.empty:
        st.warning(
            "🔍 此日期無符合『丹贊格』條件"
            "（最後交易日sk>sd 且 10EMA>20EMA>50SMA>200SMA）的個股"
        )
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → 丹贊格 **{len(df_filtered)} 檔**）"
    )

    # ---- 沿用 Tab1/Tab2 的篩選 UI ----
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        # 把丹贊格相關欄位與基本欄位重排到前面
        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_ma, col_sk, col_dz3]
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    # ---- 若儲存的結果日期與目前最新日期不同，提示 ----
    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    # ---- 顯示結果 ----
    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        extra_pinned = {
            col_ma: st.column_config.TextColumn(col_ma, pinned=True),
            col_sk: st.column_config.TextColumn(col_sk, pinned=True),
        }
        if col_dz3 in df.columns:
            extra_pinned[col_dz3] = st.column_config.NumberColumn(
                col_dz3, pinned=True, format='%.5f')
        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
            sort_by=col_dz3,
            sort_ascending=True,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


# =========================
# Tab 17/18：Hull 綠帶選股（日線 / 週線）
#   - 日期鎖定為最新交易日
#   - 硬過濾：最後日期是uptrend == 'O'
#   - 排序：符合數 由大到小
#   - 缺欄位時：顯示警告 + 空表格（不終止）
# =========================
def render_tab_hull_uptrend(period_label, key_prefix, title):
    st.header(title)

    # ---- 日期鎖定為最新交易日 ----
    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]  # 已 reverse=True，取最新
    st.caption(f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）")

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    col_uptrend = '最後日期是uptrend'

    # ---- 檢查欄位（缺欄位 → 顯示警告 + 空表格，不終止）----
    if col_uptrend not in df.columns:
        st.warning(
            f"⚠️ 此檔案缺少欄位：{col_uptrend}，無法進行 Hull 綠帶硬過濾"
        )
        st.info(
            f"📋 由於欄位缺失，無法進行篩選。"
            f"請用新版重新產出 IndexCross_{date_str}_{period_label}.xlsx"
        )
        empty_cols = [c for c in ['代號', '公司名稱', '產業類別', '實收資本額（億）']
                      if c in df.columns]
        st.dataframe(pd.DataFrame(columns=empty_cols), width='stretch')
        return

    # ---- 硬過濾 ----
    mask = df[col_uptrend].astype(str).str.strip() == 'O'
    df_filtered = df[mask].copy()

    if df_filtered.empty:
        st.warning("🔍 此日期無符合『Hull 綠帶（uptrend）』的個股")
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → Hull 綠帶 **{len(df_filtered)} 檔**）"
    )

    # ---- 沿用 Tab1/Tab2 的篩選 UI ----
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        # 把 uptrend 欄位與基本欄位重排到前面
        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_uptrend, '符合數']
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    # ---- 若儲存的結果日期與目前最新日期不同，提示 ----
    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    # ---- 顯示結果 ----
    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        extra_pinned = {
            col_uptrend: st.column_config.TextColumn(col_uptrend, pinned=True),
        }
        if '符合數' in df.columns:
            extra_pinned['符合數'] = st.column_config.NumberColumn(
                '符合數', pinned=True)
        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
            sort_by='符合數',
            sort_ascending=False,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


# =========================
# Tab 20/21：三役好轉選股（日線 / 週線）
#   - 日期鎖定為最新交易日
#   - 硬過濾：三役好轉 == 'O'
#   - 排序：符合數 由大到小
#   - 缺欄位時：顯示警告 + 空表格（不終止）
# =========================
def render_tab_ichimoku_gyakuten(period_label, key_prefix, title,
                                  filter_col='三役好轉',
                                  filter_label='三役好轉',
                                  filter_desc='三役好轉（今日剛發生）'):
    """
    ★ V68.2：一目均衡表選股（參數化）
    - filter_col   ：要硬過濾的欄位名（'三役好轉' 或 '5日內三役好轉'）
    - filter_label ：顯示用名稱（同欄位名）
    - filter_desc  ：空結果時的描述文字
    """
    st.header(title)

    # ---- 日期鎖定為最新交易日 ----
    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]  # 已 reverse=True，取最新
    st.caption(f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）")

    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    col_gyakuten = filter_col

    # ---- 檢查欄位（缺欄位 → 顯示警告 + 空表格，不終止）----
    if col_gyakuten not in df.columns:
        st.warning(
            f"⚠️ 此檔案缺少欄位：{col_gyakuten}，無法進行{filter_label}硬過濾"
        )
        st.info(
            f"📋 由於欄位缺失，無法進行篩選。"
            f"請用新版（含一目均衡表 {filter_label}）重新產出 "
            f"IndexCross_{date_str}_{period_label}.xlsx"
        )
        empty_cols = [c for c in ['代號', '公司名稱', '產業類別', '實收資本額（億）']
                      if c in df.columns]
        st.dataframe(pd.DataFrame(columns=empty_cols), width='stretch')
        return

    # ---- 硬過濾 ----
    mask = df[col_gyakuten].astype(str).str.strip() == 'O'
    df_filtered = df[mask].copy()

    if df_filtered.empty:
        st.warning(f"🔍 此日期無符合『{filter_desc}』的個股")
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → {filter_label} **{len(df_filtered)} 檔**）"
    )

    # ---- 沿用 Tab1/Tab2 的篩選 UI ----
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        # 把目標欄位與基本欄位重排到前面
        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_gyakuten, '符合數']
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    # ---- 若儲存的結果日期與目前最新日期不同，提示 ----
    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    # ---- 顯示結果 ----
    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        extra_pinned = {
            col_gyakuten: st.column_config.TextColumn(col_gyakuten, pinned=True),
        }
        if '符合數' in df.columns:
            extra_pinned['符合數'] = st.column_config.NumberColumn(
                '符合數', pinned=True)
        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
            sort_by='符合數',
            sort_ascending=False,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


# =========================
# Tab 16：丹贊格日週交集
# =========================
def render_tab_intersection_danzan():
    st.header("🔀 丹贊格日週交集")

    df_d = st.session_state.get('daily_danzan_result')
    df_w = st.session_state.get('weekly_danzan_result')

    if df_d is None or df_w is None:
        st.info("👈 請先在「丹贊格選股（日）」與「丹贊格選股（週）」分別執行篩選，"
                "交集結果會自動顯示在這裡")
        return

    daily_date  = st.session_state.get('daily_danzan_date', '?')
    weekly_date = st.session_state.get('weekly_danzan_date', '?')

    st.caption(
        f"📂 日線結果：{daily_date}（{len(df_d)} 檔）"
        f"　|　週線結果：{weekly_date}（{len(df_w)} 檔）"
    )

    codes_d = set(df_d['代號'].astype(str))
    codes_w = set(df_w['代號'].astype(str))
    common = codes_d & codes_w

    if not common:
        st.warning(
            f"🔍 查無交集（日線 {len(codes_d)} 檔、週線 {len(codes_w)} 檔，無相同個股）"
        )
        return

    st.success(
        f"✅ 日線符合 {len(codes_d)} 檔、週線符合 {len(codes_w)} 檔，"
        f"日週共振 **{len(common)} 檔**"
    )

    # 基本 4 欄 + 丹贊格3線糾結值（若有）
    col_dz3 = '丹贊格3線糾結值'
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    if col_dz3 in df_d.columns:
        base_cols.append(col_dz3)
    base_cols = [c for c in base_cols if c in df_d.columns]

    result = df_d[df_d['代號'].astype(str).isin(common)][base_cols].copy()

    # 排序：丹贊格3線糾結值 由小到大
    if col_dz3 in result.columns:
        result = result.sort_values(col_dz3, ascending=True,
                                    na_position='last').reset_index(drop=True)
    else:
        result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    _show_df(
        result,
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"intersection_danzan_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key='intersection_danzan_download_csv',
    )


# =========================
# Tab 19：Hull綠帶日週交集
# =========================
def render_tab_intersection_hull_uptrend():
    st.header("🔀 Hull綠帶日週交集")

    df_d = st.session_state.get('daily_hull_result')
    df_w = st.session_state.get('weekly_hull_result')

    if df_d is None or df_w is None:
        st.info("👈 請先在「Hull綠帶選股（日）」與「Hull綠帶選股（週）」分別執行篩選，"
                "交集結果會自動顯示在這裡")
        return

    daily_date  = st.session_state.get('daily_hull_date', '?')
    weekly_date = st.session_state.get('weekly_hull_date', '?')

    st.caption(
        f"📂 日線結果：{daily_date}（{len(df_d)} 檔）"
        f"　|　週線結果：{weekly_date}（{len(df_w)} 檔）"
    )

    codes_d = set(df_d['代號'].astype(str))
    codes_w = set(df_w['代號'].astype(str))
    common = codes_d & codes_w

    if not common:
        st.warning(
            f"🔍 查無交集（日線 {len(codes_d)} 檔、週線 {len(codes_w)} 檔，無相同個股）"
        )
        return

    st.success(
        f"✅ 日線符合 {len(codes_d)} 檔、週線符合 {len(codes_w)} 檔，"
        f"日週共振 **{len(common)} 檔**"
    )

    # 基本 4 欄 + 符合數
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    if '符合數' in df_d.columns:
        base_cols.append('符合數')
    base_cols = [c for c in base_cols if c in df_d.columns]

    result = df_d[df_d['代號'].astype(str).isin(common)][base_cols].copy()

    # 排序：符合數 由大到小
    if '符合數' in result.columns:
        result = result.sort_values('符合數', ascending=False,
                                    na_position='last').reset_index(drop=True)
    else:
        result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    _show_df(
        result,
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"intersection_hull_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key='intersection_hull_download_csv',
    )


# =========================
# Tab 22：三役好轉日週交集
# =========================
def render_tab_intersection_ichimoku_gyakuten(
        title="🔀 三役好轉日週交集",
        daily_key='daily_gyakuten_result',
        weekly_key='weekly_gyakuten_result',
        daily_date_key='daily_gyakuten_date',
        weekly_date_key='weekly_gyakuten_date',
        csv_prefix='intersection_gyakuten',
        filter_label='三役好轉'):
    """
    ★ V68.2：一目均衡表日週交集（參數化）
    - daily_key / weekly_key       ：session_state 中存放日/週結果的 key
    - daily_date_key / weekly_date_key ：session_state 中存放日/週日期的 key
    - csv_prefix                   ：CSV 檔名前綴
    - filter_label                 ：顯示用名稱
    """
    st.header(title)

    df_d = st.session_state.get(daily_key)
    df_w = st.session_state.get(weekly_key)

    if df_d is None or df_w is None:
        st.info(f"👈 請先在「日{filter_label}」與「週{filter_label}」分別執行篩選，"
                "交集結果會自動顯示在這裡")
        return

    daily_date  = st.session_state.get(daily_date_key, '?')
    weekly_date = st.session_state.get(weekly_date_key, '?')

    st.caption(
        f"📂 日線結果：{daily_date}（{len(df_d)} 檔）"
        f"　|　週線結果：{weekly_date}（{len(df_w)} 檔）"
    )

    codes_d = set(df_d['代號'].astype(str))
    codes_w = set(df_w['代號'].astype(str))
    common = codes_d & codes_w

    if not common:
        st.warning(
            f"🔍 查無交集（日線 {len(codes_d)} 檔、週線 {len(codes_w)} 檔，無相同個股）"
        )
        return

    st.success(
        f"✅ 日線符合 {len(codes_d)} 檔、週線符合 {len(codes_w)} 檔，"
        f"日週共振 **{len(common)} 檔**"
    )

    # 基本 4 欄 + 符合數
    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    if '符合數' in df_d.columns:
        base_cols.append('符合數')
    base_cols = [c for c in base_cols if c in df_d.columns]

    result = df_d[df_d['代號'].astype(str).isin(common)][base_cols].copy()

    # 排序：符合數 由大到小
    if '符合數' in result.columns:
        result = result.sort_values('符合數', ascending=False,
                                    na_position='last').reset_index(drop=True)
    else:
        result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    st.dataframe(
        _arrow_safe(result),
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"{csv_prefix}_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key=f'{csv_prefix}_download_csv',
    )


# =========================
# ★ NEW：通用「單一 O/X 欄位硬過濾」輔助函式（供 Tab 26/27 使用）
# =========================
def _render_flag_filter_single(date_str, period_label, col_flag,
                                key_prefix, display_label):
    """
    單一週期硬過濾：col_flag == 'O'
    - 沿用 build_filter_ui / apply_filters / render_result
    - 顯示時將 col_flag 與「符合數」釘選
    """
    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    # ---- 缺欄位 → 警告 + 空表格（不終止）----
    if col_flag not in df.columns:
        st.warning(f"⚠️ 此檔案缺少欄位：{col_flag}")
        st.info(
            f"📋 請用新版重新產出 "
            f"IndexCross_{date_str}_{period_label}.xlsx"
        )
        empty_cols = [c for c in ['代號', '公司名稱', '產業類別', '實收資本額（億）']
                      if c in df.columns]
        st.dataframe(pd.DataFrame(columns=empty_cols), width='stretch')
        return

    # ---- 硬過濾 ----
    mask = df[col_flag].astype(str).str.strip() == 'O'
    df_filtered = df[mask].copy()

    if df_filtered.empty:
        st.warning(f"🔍 此日期無符合『{display_label}』的個股")
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → {display_label} **{len(df_filtered)} 檔**）"
    )

    # ---- 篩選 UI ----
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_flag, '符合數']
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        extra_pinned = {
            col_flag: st.column_config.TextColumn(col_flag, pinned=True),
        }
        if '符合數' in df.columns:
            extra_pinned['符合數'] = st.column_config.NumberColumn(
                '符合數', pinned=True)
        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
            sort_by='符合數',
            sort_ascending=False,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


def _render_flag_filter_intersection(date_str, col_flag, key_prefix, display_label):
    """
    日週交集硬過濾：日 == 'O' AND 週 == 'O'
    - 顯示基本 4 欄 + 符合數
    """
    df_d = load_simply(date_str, 'daily')
    df_w = load_simply(date_str, 'weekly')
    if df_d is None or df_w is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_daily.xlsx 或 _weekly.xlsx")
        return

    for df_, label, period in [(df_d, '日線', 'daily'),
                                (df_w, '週線', 'weekly')]:
        if col_flag not in df_.columns:
            st.error(
                f"❌ {label}檔案缺少欄位：{col_flag}\n\n"
                f"請用新版重新產出 IndexCross_{date_str}_{period}.xlsx"
            )
            return

    df_d_f = df_d[df_d[col_flag].astype(str).str.strip() == 'O'].copy()
    df_w_f = df_w[df_w[col_flag].astype(str).str.strip() == 'O'].copy()

    codes_d = set(df_d_f['代號'].astype(str))
    codes_w = set(df_w_f['代號'].astype(str))
    common = codes_d & codes_w

    st.caption(
        f"📂 日線 {display_label}：**{len(codes_d)}** 檔"
        f"　|　週線 {display_label}：**{len(codes_w)}** 檔"
        f"　|　交集：**{len(common)}** 檔"
    )

    if not common:
        st.warning(f"🔍 查無日週 {display_label} 交集")
        return

    st.success(f"✅ 日週 {display_label} 共振 **{len(common)} 檔**")

    base_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）']
    if '符合數' in df_d_f.columns:
        base_cols.append('符合數')
    base_cols = [c for c in base_cols if c in df_d_f.columns]

    result = df_d_f[df_d_f['代號'].astype(str).isin(common)][base_cols].copy()
    if '符合數' in result.columns:
        result = result.sort_values('符合數', ascending=False,
                                    na_position='last').reset_index(drop=True)
    else:
        result = result.reset_index(drop=True)

    column_config = _build_pinned_config(result)

    st.dataframe(
        _arrow_safe(result),
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


# =========================
# ★ NEW：Tab 26 — 最後日期鱷魚線金叉（日 / 週 / 日週交集）
# =========================
def render_tab_alligator_golden():
    st.header("🎯 最後日期鱷魚線金叉")

    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]
    st.caption(
        f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）"
    )

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='alligator_golden_mode',
    )

    col_flag = '最後日期鱷魚線金叉'
    label = '鱷魚線金叉'

    if mode == '日線':
        _render_flag_filter_single(date_str, 'daily', col_flag,
                                    'daily_alligator_golden',
                                    f'{label}（日）')
    elif mode == '週線':
        _render_flag_filter_single(date_str, 'weekly', col_flag,
                                    'weekly_alligator_golden',
                                    f'{label}（週）')
    else:
        _render_flag_filter_intersection(date_str, col_flag,
                                          'alligator_golden_intersection',
                                          label)


# =========================
# ★ NEW：Tab 27 — 最後日期拋物線金叉（日 / 週 / 日週交集）
# =========================
def render_tab_sar_golden():
    st.header("🎯 最後日期拋物線金叉")

    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]
    st.caption(
        f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）"
    )

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='sar_golden_mode',
    )

    col_flag = '最後日期拋物線金叉'
    label = '拋物線金叉'

    if mode == '日線':
        _render_flag_filter_single(date_str, 'daily', col_flag,
                                    'daily_sar_golden',
                                    f'{label}（日）')
    elif mode == '週線':
        _render_flag_filter_single(date_str, 'weekly', col_flag,
                                    'weekly_sar_golden',
                                    f'{label}（週）')
    else:
        _render_flag_filter_intersection(date_str, col_flag,
                                          'sar_golden_intersection',
                                          label)


# =========================
# ★ NEW：3線糾結（日 / 週 / 日週交集）合併版
# =========================
def render_tab_3line_merged():
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='3line_merged_mode',
    )
    if mode == '日線':
        render_tab_3line('daily', 'daily_3line', "🎯 日線 3線糾結 + 紅K棒")
    elif mode == '週線':
        render_tab_3line('weekly', 'weekly_3line', "🎯 週線 3線糾結 + 紅K棒")
    else:
        render_tab_intersection_3line()


# =========================
# ★ NEW：均線TP（改讀 TP_cross_YYYYMMDD_daily/weekly.xlsx + 多頭排列新鮮度 + 日 / 週 / 日週交集）
# =========================
def _filter_df_by_tp_cross_freshness(df, col_date, period_label, freshness, date_str):
    """
    依多頭排列新鮮度過濾 TP_cross DataFrame，回傳 (df_filtered, info_text)。
    - period_label: 'daily' 或 'weekly'
    - freshness: 'latest' | '3bars' | '5bars' | 'all'
    """
    s_dt = pd.to_datetime(df[col_date], format='mixed', errors='coerce')
    valid_mask = s_dt.notna()

    if freshness == 'all':
        return df[valid_mask].copy(), "所有歷史有效多頭排列紀錄"

    # 以檔名日期 YYYYMMDD 作為最新K棒基準日（若解析失敗則用欄位最大值）
    ref_dt = pd.to_datetime(date_str, format='%Y%m%d', errors='coerce')
    if pd.isna(ref_dt) and valid_mask.any():
        ref_dt = s_dt.max()
    if pd.isna(ref_dt):
        return df.iloc[0:0].copy(), "無有效日期基準"

    if freshness == 'latest':
        cond = valid_mask & (s_dt == ref_dt)
        return df[cond].copy(), f"最新K棒（{ref_dt.strftime('%Y-%m-%d')}）剛轉多頭排列"

    n_bars = 3 if freshness == '3bars' else 5
    cal_days = (n_bars + 2) if period_label == 'daily' else (n_bars * 7)
    cutoff_dt = ref_dt - timedelta(days=cal_days)
    cond = valid_mask & (s_dt >= cutoff_dt) & (s_dt <= ref_dt)
    unit = "交易日" if period_label == 'daily' else "週"
    return df[cond].copy(), f"近 {n_bars} {unit}內轉多頭排列（{cutoff_dt.strftime('%Y-%m-%d')} ~ {ref_dt.strftime('%Y-%m-%d')}）"


def _build_tp_cross_filters_and_apply(df_filtered, key_prefix):
    """針對 TP_cross 欄位提供精簡篩選（關鍵字、資本額、成交量倍率、Mansfield RS）"""
    fcol1, fcol2, fcol3, fcol4 = st.columns([2, 1.5, 1.5, 1.5])
    out = df_filtered.copy()

    with fcol1:
        kw = st.text_input(
            "🔍 關鍵字（代號 / 公司 / 產業）",
            key=f"{key_prefix}_kw",
        ).strip()
        if kw:
            search_cols = [c for c in ['代號', '公司名稱', '產業類別'] if c in out.columns]
            if search_cols:
                kw_mask = pd.Series(False, index=out.index)
                for sc in search_cols:
                    kw_mask |= out[sc].astype(str).str.contains(kw, case=False, na=False, regex=False)
                out = out[kw_mask]

    with fcol2:
        if '資本額（億）' in out.columns:
            min_cap = st.number_input(
                "資本額（億）下限",
                min_value=0.0,
                value=0.0,
                step=1.0,
                key=f"{key_prefix}_min_cap",
            )
            if min_cap > 0:
                cap_s = pd.to_numeric(out['資本額（億）'], errors='coerce')
                out = out[cap_s.notna() & (cap_s >= min_cap)]

    with fcol3:
        if '多頭排列日期成交量倍率' in out.columns:
            min_vr = st.number_input(
                "成交量倍率下限",
                min_value=0.0,
                value=0.0,
                step=0.1,
                key=f"{key_prefix}_min_vr",
            )
            if min_vr > 0:
                vr_s = pd.to_numeric(out['多頭排列日期成交量倍率'], errors='coerce')
                out = out[vr_s.notna() & (vr_s >= min_vr)]

    with fcol4:
        if 'Mansfield RS' in out.columns:
            min_mrs = st.number_input(
                "Mansfield RS 下限",
                value=-999.0,
                step=1.0,
                key=f"{key_prefix}_min_mrs",
            )
            if min_mrs > -999.0:
                mrs_s = pd.to_numeric(out['Mansfield RS'], errors='coerce')
                out = out[mrs_s.notna() & (mrs_s >= min_mrs)]

    return out


def _render_tp_bull_single(date_str, period_label, col_tp_bull,
                           freshness, key_prefix, display_label):
    df = load_tp_cross(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 TP_cross_{date_str}_{period_label}.xlsx")
        return

    if col_tp_bull not in df.columns:
        st.warning(f"⚠️ 此檔案缺少欄位：{col_tp_bull}")
        st.info(f"📋 請確認 TP_cross_{date_str}_{period_label}.xlsx 欄位名稱是否正確")
        return

    df_filtered, desc_txt = _filter_df_by_tp_cross_freshness(
        df, col_tp_bull, period_label, freshness, date_str
    )

    if df_filtered.empty:
        st.warning(f"🔍 此條件下無符合『{display_label}（{desc_txt}）』的個股")
        return

    st.caption(
        f"📂 TP_cross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → {desc_txt}：**{len(df_filtered)} 檔**）"
    )

    result = _build_tp_cross_filters_and_apply(df_filtered, key_prefix)

    # 排序：最近一次TP多頭排列日期由新到舊，同日期依 Mansfield RS 由大到小
    sort_cols = [col_tp_bull]
    sort_asc = [False]
    if 'Mansfield RS' in result.columns:
        sort_cols.append('Mansfield RS')
        sort_asc.append(False)
    result = result.sort_values(
        sort_cols, ascending=sort_asc, na_position='last'
    ).reset_index(drop=True)

    st.success(f"✅ 共 **{len(result)}** 檔符合")

    pin_order = ['代號', '公司名稱', '產業類別', '資本額（億）', col_tp_bull]
    pin_order = [c for c in pin_order if c in result.columns]
    other_cols = [c for c in result.columns if c not in pin_order]
    display_df = result[pin_order + other_cols]

    # 依欄位內容長度給精確像素寬度，且不加 pinned=True，避免剩餘欄位被撐滿
    col_width_map = {
        '代號': 65,
        '公司名稱': 95,
        '產業類別': 115,
        '資本額（億）': 100,
        '最新收盤價': 90,
        col_tp_bull: 185,
        '最近一次TP多頭排列日期': 185,
        '多頭排列日期成交量倍率': 180,
        'Mansfield RS': 110,
    }
    col_cfg = {}
    for c in display_df.columns:
        w = col_width_map.get(c, 95)
        if c in ('資本額（億）', '最新收盤價', '多頭排列日期成交量倍率', 'Mansfield RS'):
            col_cfg[c] = st.column_config.NumberColumn(c, width=w)
        else:
            col_cfg[c] = st.column_config.TextColumn(c, width=w)

    _show_df(
        display_df,
        default_type=period_label,
        use_container_width=False,
        height=_calc_table_height(len(display_df)),
        column_config=col_cfg,
        hide_index=True,
    )

    csv = display_df.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出篩選結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{date_str}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def _render_tp_bull_intersection(date_str, col_tp_bull, freshness,
                                 key_prefix, display_label):
    df_d = load_tp_cross(date_str, 'daily')
    df_w = load_tp_cross(date_str, 'weekly')
    if df_d is None or df_w is None:
        st.error(f"❌ 讀不到 TP_cross_{date_str}_daily.xlsx 或 _weekly.xlsx")
        return

    for df_, label, period in [(df_d, '日線', 'daily'),
                                (df_w, '週線', 'weekly')]:
        if col_tp_bull not in df_.columns:
            st.error(
                f"❌ {label}檔案缺少欄位：{col_tp_bull}\n\n"
                f"請確認 TP_cross_{date_str}_{period}.xlsx 欄位名稱是否正確"
            )
            return

    df_d_f, desc_d = _filter_df_by_tp_cross_freshness(df_d, col_tp_bull, 'daily', freshness, date_str)
    df_w_f, desc_w = _filter_df_by_tp_cross_freshness(df_w, col_tp_bull, 'weekly', freshness, date_str)

    codes_d = set(df_d_f['代號'].astype(str))
    codes_w = set(df_w_f['代號'].astype(str))
    common = codes_d & codes_w

    st.caption(
        f"📂 日線（{desc_d}）：**{len(codes_d)}** 檔"
        f" | 週線（{desc_w}）：**{len(codes_w)}** 檔"
        f" | 交集：**{len(common)}** 檔"
    )

    if not common:
        st.warning(f"🔍 查無日週 {display_label} 交集")
        return

    st.success(f"✅ 日週 {display_label} 共振 **{len(common)} 檔**")

    result = df_d_f[df_d_f['代號'].astype(str).isin(common)].copy()
    result = result.rename(columns={
        col_tp_bull: f'日_{col_tp_bull}',
        '多頭排列日期成交量倍率': '日_成交量倍率',
        'Mansfield RS': '日_Mansfield RS',
    })

    w_indexed = df_w_f.set_index(df_w_f['代號'].astype(str))
    result[f'週_{col_tp_bull}'] = result['代號'].astype(str).map(w_indexed[col_tp_bull].to_dict())
    if '多頭排列日期成交量倍率' in w_indexed.columns:
        result['週_成交量倍率'] = result['代號'].astype(str).map(w_indexed['多頭排列日期成交量倍率'].to_dict())
    if 'Mansfield RS' in w_indexed.columns:
        result['週_Mansfield RS'] = result['代號'].astype(str).map(w_indexed['Mansfield RS'].to_dict())

    front_cols = [
        '代號', '公司名稱', '產業類別', '資本額（億）', '最新收盤價',
        f'日_{col_tp_bull}', f'週_{col_tp_bull}',
        '日_成交量倍率', '週_成交量倍率',
        '日_Mansfield RS', '週_Mansfield RS',
    ]
    front_cols = [c for c in front_cols if c in result.columns]
    rest_cols = [c for c in result.columns if c not in front_cols]
    result = result[front_cols + rest_cols]

    sort_cols = [f'日_{col_tp_bull}']
    sort_asc = [False]
    if '日_Mansfield RS' in result.columns:
        sort_cols.append('日_Mansfield RS')
        sort_asc.append(False)
    result = result.sort_values(
        sort_cols, ascending=sort_asc, na_position='last'
    ).reset_index(drop=True)

    # 依欄位內容長度給精確像素寬度，且不加 pinned=True，避免剩餘欄位被撐滿
    col_width_map = {
        '代號': 65,
        '公司名稱': 95,
        '產業類別': 115,
        '資本額（億）': 100,
        '最新收盤價': 90,
        f'日_{col_tp_bull}': 205,
        f'週_{col_tp_bull}': 205,
        '日_成交量倍率': 115,
        '週_成交量倍率': 115,
        '日_Mansfield RS': 120,
        '週_Mansfield RS': 120,
    }
    col_cfg = {}
    for c in result.columns:
        w = col_width_map.get(c, 95)
        if c in ('資本額（億）', '最新收盤價', '日_成交量倍率', '週_成交量倍率',
                 '日_Mansfield RS', '週_Mansfield RS'):
            col_cfg[c] = st.column_config.NumberColumn(c, width=w)
        else:
            col_cfg[c] = st.column_config.TextColumn(c, width=w)

    _show_df(
        result,
        use_container_width=False,
        height=_calc_table_height(len(result)),
        column_config=col_cfg,
        hide_index=True,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{date_str}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def render_tab_ma_ribbon_merged():
    st.header("🎯 均線TP多頭排列（TP_cross）")

    dates = list_tp_cross_dates()
    if not dates:
        st.error(f"❌ 在 `{OUTPUT_DIR}` 找不到任何 `TP_cross_YYYYMMDD_daily.xlsx` 檔案")
        return
    date_str = dates[0]
    st.caption(
        f"📅 日期鎖定為最新檔案：**{date_str}**（日線：`EMA_TP5 > EMA_TP13 > EMA_TP20`｜週線：`EMA_TP4 > EMA_TP8 > EMA_TP12`）"
    )

    freshness_label = st.radio(
        "⏱️ 多頭排列新鮮度",
        options=[
            '最新交易日剛轉多頭',
            '近 3 根 K 棒內轉多頭',
            '近 5 根 K 棒內轉多頭',
            '不限日期（所有維持多頭排列）',
        ],
        index=1,  # 預設「近 3 根 K 棒內轉多頭」
        horizontal=True,
        key='ma_ribbon_tp_bull_freshness',
    )

    freshness_map = {
        '最新交易日剛轉多頭': 'latest',
        '近 3 根 K 棒內轉多頭': '3bars',
        '近 5 根 K 棒內轉多頭': '5bars',
        '不限日期（所有維持多頭排列）': 'all',
    }
    freshness = freshness_map[freshness_label]

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='ma_ribbon_tp_bull_mode',
    )

    col_tp_bull = '最近一次TP多頭排列日期'
    if mode == '日線':
        _render_tp_bull_single(
            date_str, 'daily', col_tp_bull, freshness,
            f'daily_tp_bull_{freshness}',
            '最近一次TP多頭排列（日）')
    elif mode == '週線':
        _render_tp_bull_single(
            date_str, 'weekly', col_tp_bull, freshness,
            f'weekly_tp_bull_{freshness}',
            '最近一次TP多頭排列（週）')
    else:
        _render_tp_bull_intersection(
            date_str, col_tp_bull, freshness,
            f'tp_bull_intersection_{freshness}',
            '最近一次TP多頭排列')


# =========================
# ★ NEW：CCI穿越100（日 / 週 / 日週交集）合併版
# =========================
def render_tab_cci_merged():
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='cci_merged_mode',
    )
    if mode == '日線':
        render_tab_cci('daily', 'daily_cci', "🎯 日線 CCI穿越100")
    elif mode == '週線':
        render_tab_cci('weekly', 'weekly_cci', "🎯 週線 CCI穿越100")
    else:
        render_tab_intersection_cci()


# =========================
# ★ NEW：丹贊格（日 / 週 / 日週交集）合併版
# =========================
def render_tab_danzan_merged():
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='danzan_merged_mode',
    )
    if mode == '日線':
        render_tab_danzan('daily', 'daily_danzan', "🎯 丹贊格選股（日）")
    elif mode == '週線':
        render_tab_danzan('weekly', 'weekly_danzan', "🎯 丹贊格選股（週）")
    else:
        render_tab_intersection_danzan()


# =========================
# ★ NEW：Hull綠帶（日 / 週 / 日週交集）合併版
# =========================
def render_tab_hull_uptrend_merged():
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='hull_uptrend_merged_mode',
    )
    if mode == '日線':
        render_tab_hull_uptrend('daily', 'daily_hull', "🎯 Hull綠帶選股（日）")
    elif mode == '週線':
        render_tab_hull_uptrend('weekly', 'weekly_hull', "🎯 Hull綠帶選股（週）")
    else:
        render_tab_intersection_hull_uptrend()


# =========================
# ★ NEW：三役好轉（日 / 週 / 日週交集）合併版
# =========================
def render_tab_ichimoku_gyakuten_merged():
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='gyakuten_merged_mode',
    )
    if mode == '日線':
        render_tab_ichimoku_gyakuten(
            'daily', 'daily_gyakuten', "🎯 日三役好轉",
            filter_col='三役好轉',
            filter_label='三役好轉',
            filter_desc='三役好轉（今日剛發生）')
    elif mode == '週線':
        render_tab_ichimoku_gyakuten(
            'weekly', 'weekly_gyakuten', "🎯 週三役好轉",
            filter_col='三役好轉',
            filter_label='三役好轉',
            filter_desc='三役好轉（今日剛發生）')
    else:
        render_tab_intersection_ichimoku_gyakuten(
            title="🔀 三役好轉日週交集",
            daily_key='daily_gyakuten_result',
            weekly_key='weekly_gyakuten_result',
            daily_date_key='daily_gyakuten_date',
            weekly_date_key='weekly_gyakuten_date',
            csv_prefix='intersection_gyakuten',
            filter_label='三役好轉')


# =========================
# ★ NEW：5日內三役好轉（日 / 週 / 日週交集）合併版
# =========================
def render_tab_ichimoku_gyakuten5d_merged():
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='gyakuten5d_merged_mode',
    )
    if mode == '日線':
        render_tab_ichimoku_gyakuten(
            'daily', 'daily_gyakuten5d', "🎯 日5日內三役好轉",
            filter_col='5日內三役好轉',
            filter_label='5日內三役好轉',
            filter_desc='5日內三役好轉（最後 5 根任一天發生）')
    elif mode == '週線':
        render_tab_ichimoku_gyakuten(
            'weekly', 'weekly_gyakuten5d', "🎯 週5日內三役好轉",
            filter_col='5日內三役好轉',
            filter_label='5日內三役好轉',
            filter_desc='5日內三役好轉（最後 5 根任一天發生）')
    else:
        render_tab_intersection_ichimoku_gyakuten(
            title="🔀 5日內三役好轉日週交集",
            daily_key='daily_gyakuten5d_result',
            weekly_key='weekly_gyakuten5d_result',
            daily_date_key='daily_gyakuten5d_date',
            weekly_date_key='weekly_gyakuten5d_date',
            csv_prefix='intersection_gyakuten5d',
            filter_label='5日內三役好轉')


# =========================
# ★ NEW：最後日期 supertrend 翻紅（日 / 週 / 日週交集）
# =========================
def render_tab_supertrend_flip_red():
    st.header("🎯 最後日期supertrend翻紅")

    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]
    st.caption(
        f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）"
    )

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='supertrend_flip_red_mode',
    )

    col_flag = '最後日期supertrend翻紅'
    label = 'supertrend翻紅'

    if mode == '日線':
        _render_flag_filter_single(date_str, 'daily', col_flag,
                                    'daily_supertrend_flip_red',
                                    f'{label}（日）')
    elif mode == '週線':
        _render_flag_filter_single(date_str, 'weekly', col_flag,
                                    'weekly_supertrend_flip_red',
                                    f'{label}（週）')
    else:
        _render_flag_filter_intersection(date_str, col_flag,
                                          'supertrend_flip_red_intersection',
                                          label)


# =========================
# ★ NEW：最後交易日一目均衡金叉（日 / 週 / 日週交集）
#   - 硬過濾：最後交易日一目均衡金叉 == 'O'
#   - 定義：最後一根 K 棒 轉換線 HMA7 > 基準線 HMA22
# =========================
def render_tab_ichimoku_golden():
    st.header("🎯 最後交易日一目均衡金叉")

    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]
    st.caption(
        f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）"
    )

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='ichimoku_golden_mode',
    )

    col_flag = '最後交易日一目均衡金叉'
    label = '一目均衡金叉'

    if mode == '日線':
        _render_flag_filter_single(date_str, 'daily', col_flag,
                                    'daily_ichimoku_golden',
                                    f'{label}（日）')
    elif mode == '週線':
        _render_flag_filter_single(date_str, 'weekly', col_flag,
                                    'weekly_ichimoku_golden',
                                    f'{label}（週）')
    else:
        _render_flag_filter_intersection(date_str, col_flag,
                                          'ichimoku_golden_intersection',
                                          label)


# =========================
# ★ NEW：初始日週指標（日線 / 週線 / 日週交集）合併版
# =========================
def render_tab_initial_merged():
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='initial_merged_mode',
    )
    if mode == '日線':
        render_tab_daily()
    elif mode == '週線':
        render_tab_weekly()
    else:
        render_tab_intersection()

# =========================
# ★ NEW：突破週20MA（日 / 週 / 日週交集 + 突破/在之上二擇一）
#   - 過濾條件一：股價突破週20MA（事件：T-1 收盤<=週20MA、T 收盤>週20MA、T 紅K）
#   - 過濾條件二：股價是否在週20MA之上（狀態：T 收盤>週20MA）
#   - 日期鎖定為最新交易日
# =========================
def render_tab_weekly_ma20_breakout():
    st.header("🎯 股價突破週20MA")

    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]
    st.caption(
        f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）"
    )

    # ---- 第一層：過濾條件（突破 / 在之上）----
    filter_choice = st.radio(
        "🔍 篩選條件",
        options=[
            '股價突破週20MA',
            '股價是否在週20MA之上',
        ],
        index=0,
        horizontal=True,
        key='weekly_ma20_filter_choice',
        help='突破週20MA：事件型（只在突破當天標 O）\n'
             '在週20MA之上：狀態型（收盤在 20MA 上就標 O）',
    )

    is_breakout = (filter_choice == '股價突破週20MA')
    col_flag = '股價突破週20MA' if is_breakout else '股價是否在週20MA之上'
    label = '突破週20MA' if is_breakout else '在週20MA之上'
    filter_key = 'breakout' if is_breakout else 'above'

    # 顯示說明
    if is_breakout:
        st.caption(
            "📖 定義：**T-1 收盤 ≤ 週20MA** 且 **T 收盤 > 週20MA** 且 "
            "**T 為紅K棒**（前一日尚未突破、今日突破）"
        )
    else:
        st.caption(
            "📖 定義：**T 收盤 > 週20MA**（狀態型，只要收盤在 20MA 上方即符合）"
        )

    # ---- 第二層：顯示模式（日 / 週 / 交集）----
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key=f'weekly_ma20_mode_{filter_key}',
    )

    if mode == '日線':
        _render_flag_filter_single(
            date_str, 'daily', col_flag,
            f'daily_weekly_ma20_{filter_key}',
            f'{label}（日）')
    elif mode == '週線':
        _render_flag_filter_single(
            date_str, 'weekly', col_flag,
            f'weekly_weekly_ma20_{filter_key}',
            f'{label}（週）')
    else:
        _render_flag_filter_intersection(
            date_str, col_flag,
            f'weekly_ma20_intersection_{filter_key}',
            label)

# =========================
# ★ NEW：唐奇安通道斜率上拐（DC20斜率上拐 / DC55斜率上拐 + 新鮮度 + 日 / 週 / 日週交集）
#   - 記錄通道上軌斜率由 <= 0 轉 > 0 的突破起漲日期
#   - 支援新鮮度過濾：最新交易日剛上拐 / 近 3 根 K 棒內 / 近 5 根 K 棒內 / 不限日期
# =========================
def _filter_df_by_dc_freshness(df, col_inflection, period_label, freshness):
    """
    依上拐新鮮度過濾 DataFrame，回傳 (df_filtered, info_text)。
    - period_label: 'daily' 或 'weekly'
    - freshness: 'latest' | '3bars' | '5bars' | 'all'
    """
    s_dt = pd.to_datetime(df[col_inflection], format='mixed',errors='coerce')
    valid_mask = s_dt.notna()

    if freshness == 'all':
        return df[valid_mask].copy(), "所有歷史有效上拐紀錄"

    # 取得該報表的最新 K 棒基準日（優先用「最後日期」欄位最大值，否則用 s_dt 最大值）
    ref_dt = None
    if '最後日期' in df.columns:
        ref_series = pd.to_datetime(df['最後日期'],format='mixed', errors='coerce').dropna()
        if not ref_series.empty:
            ref_dt = ref_series.max()
    if ref_dt is None and valid_mask.any():
        ref_dt = s_dt.max()
    if ref_dt is None:
        return df.iloc[0:0].copy(), "無有效日期基準"

    if freshness == 'latest':
        # 若個股有各自的最後日期，比對各自最後日期；否則比對報表最新基準日
        if '最後日期' in df.columns:
            stock_last = pd.to_datetime(df['最後日期'],format='mixed', errors='coerce')
            cond = valid_mask & (s_dt == stock_last.fillna(ref_dt))
        else:
            cond = valid_mask & (s_dt == ref_dt)
        return df[cond].copy(), f"最新K棒（{ref_dt.strftime('%Y-%m-%d')}）剛上拐"

    n_bars = 3 if freshness == '3bars' else 5
    # 日線：近 3 根約 5 日曆天、近 5 根約 7 日曆天（涵蓋週末）；週線：近 N 週
    cal_days = (n_bars + 2) if period_label == 'daily' else (n_bars * 7)
    cutoff_dt = ref_dt - timedelta(days=cal_days)
    cond = valid_mask & (s_dt >= cutoff_dt) & (s_dt <= ref_dt)
    unit = "交易日" if period_label == 'daily' else "週"
    return df[cond].copy(), f"近 {n_bars} {unit}內上拐（{cutoff_dt.strftime('%Y-%m-%d')} ~ {ref_dt.strftime('%Y-%m-%d')}）"


def _render_donchian_single(date_str, period_label, col_inflection,
                            freshness, key_prefix, display_label):
    df = load_simply(date_str, period_label)
    if df is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_{period_label}.xlsx")
        return

    if col_inflection not in df.columns:
        st.warning(f"⚠️ 此檔案缺少欄位：{col_inflection}")
        st.info(
            f"📋 請用新版（含斜率上拐欄位）重新產出 "
            f"IndexCross_{date_str}_{period_label}.xlsx"
        )
        empty_cols = [c for c in ['代號', '公司名稱', '產業類別', '實收資本額（億）']
                      if c in df.columns]
        st.dataframe(pd.DataFrame(columns=empty_cols), width='stretch')
        return

    df_filtered, desc_txt = _filter_df_by_dc_freshness(
        df, col_inflection, period_label, freshness
    )

    if df_filtered.empty:
        st.warning(f"🔍 此條件下無符合『{display_label}（{desc_txt}）』的個股")
        return

    st.caption(
        f"📂 IndexCross_{date_str}_{period_label}.xlsx "
        f"（原始 {len(df)} 檔 → {desc_txt}：**{len(df_filtered)} 檔**）"
    )

    # 沿用完整進階篩選 UI
    filters = build_filter_ui(df_filtered, period_label, key_prefix)

    run_clicked = st.button(
        "▶️ 開始執行",
        type='primary',
        key=f'{key_prefix}_run',
        use_container_width=True,
    )

    if run_clicked:
        result = apply_filters(df_filtered, filters)

        # 排序：上拐日期由新到舊，同日期依符合數由大到小
        sort_cols = [col_inflection]
        sort_asc = [False]
        if '符合數' in result.columns:
            sort_cols.append('符合數')
            sort_asc.append(False)
        result = result.sort_values(
            sort_cols, ascending=sort_asc, na_position='last'
        ).reset_index(drop=True)

        # 將 DC20/DC55 上拐欄位與符合數排到基本 4 欄右側
        other_dc = 'DC55斜率上拐' if col_inflection == 'DC20斜率上拐' else 'DC20斜率上拐'
        front_cols_order = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                            col_inflection, other_dc, '符合數']
        front_cols_order = [c for c in front_cols_order if c in result.columns]
        rest_cols = [c for c in result.columns if c not in front_cols_order]
        result = result[front_cols_order + rest_cols]

        st.session_state[f'{key_prefix}_result'] = result
        st.session_state[f'{key_prefix}_date'] = date_str

    stored_date = st.session_state.get(f'{key_prefix}_date')
    if stored_date and stored_date != date_str:
        st.warning(
            f"⚠️ 你儲存的結果日期是 {stored_date}，目前最新交易日是 {date_str}，"
            f"請重新執行篩選"
        )

    if f'{key_prefix}_result' in st.session_state:
        st.markdown("---")
        other_dc = 'DC55斜率上拐' if col_inflection == 'DC20斜率上拐' else 'DC20斜率上拐'
        extra_pinned = {
            col_inflection: st.column_config.TextColumn(col_inflection, pinned=True),
        }
        if other_dc in df.columns:
            extra_pinned[other_dc] = st.column_config.TextColumn(other_dc, pinned=True)
        if '符合數' in df.columns:
            extra_pinned['符合數'] = st.column_config.NumberColumn('符合數', pinned=True)

        render_result(
            st.session_state[f'{key_prefix}_result'],
            key_prefix,
            extra_pinned=extra_pinned,
        )
    else:
        st.info("👆 設定完篩選條件後，點選「開始執行」")


def _render_donchian_intersection(date_str, col_inflection, freshness,
                                  key_prefix, display_label):
    df_d = load_simply(date_str, 'daily')
    df_w = load_simply(date_str, 'weekly')
    if df_d is None or df_w is None:
        st.error(f"❌ 讀不到 IndexCross_{date_str}_daily.xlsx 或 _weekly.xlsx")
        return

    for df_, label, period in [(df_d, '日線', 'daily'),
                                (df_w, '週線', 'weekly')]:
        if col_inflection not in df_.columns:
            st.error(
                f"❌ {label}檔案缺少欄位：{col_inflection}\n\n"
                f"請用新版重新產出 IndexCross_{date_str}_{period}.xlsx"
            )
            return

    df_d_f, desc_d = _filter_df_by_dc_freshness(df_d, col_inflection, 'daily', freshness)
    df_w_f, desc_w = _filter_df_by_dc_freshness(df_w, col_inflection, 'weekly', freshness)

    codes_d = set(df_d_f['代號'].astype(str))
    codes_w = set(df_w_f['代號'].astype(str))
    common = codes_d & codes_w

    st.caption(
        f"📂 日線（{desc_d}）：**{len(codes_d)}** 檔"
        f" | 週線（{desc_w}）：**{len(codes_w)}** 檔"
        f" | 交集：**{len(common)}** 檔"
    )

    if not common:
        st.warning(f"🔍 查無日週 {display_label} 交集")
        return

    st.success(f"✅ 日週 {display_label} 共振 **{len(common)} 檔**")

    # 保留日線全部欄位，並將「日上拐日、週上拐日、符合數」置頂釘選於基本 4 欄右側
    result = df_d_f[df_d_f['代號'].astype(str).isin(common)].copy()
    result = result.rename(columns={col_inflection: f'日_{col_inflection}'})

    w_map = df_w_f.set_index(df_w_f['代號'].astype(str))[col_inflection].to_dict()
    result[f'週_{col_inflection}'] = result['代號'].astype(str).map(w_map)

    front_cols = ['代號', '公司名稱', '產業類別', '實收資本額（億）',
                  f'日_{col_inflection}', f'週_{col_inflection}', '符合數']
    front_cols = [c for c in front_cols if c in result.columns]
    rest_cols = [c for c in result.columns if c not in front_cols]
    result = result[front_cols + rest_cols]

    sort_cols = [f'日_{col_inflection}']
    sort_asc = [False]
    if '符合數' in result.columns:
        sort_cols.append('符合數')
        sort_asc.append(False)
    result = result.sort_values(
        sort_cols, ascending=sort_asc, na_position='last'
    ).reset_index(drop=True)

    extra_pinned = {
        f'日_{col_inflection}': st.column_config.TextColumn(f'日_{col_inflection}', pinned=True),
        f'週_{col_inflection}': st.column_config.TextColumn(f'週_{col_inflection}', pinned=True),
    }
    if '符合數' in result.columns:
        extra_pinned['符合數'] = st.column_config.NumberColumn('符合數', pinned=True)
    column_config = _build_pinned_config(result, extra_pinned=extra_pinned)

    st.dataframe(
        _arrow_safe(result),
        width='stretch',
        height=_calc_table_height(len(result)),
        column_config=column_config,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{datetime.today().strftime('%Y%m%d')}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def render_tab_donchian():
    st.header("🎯 唐奇安通道斜率上拐")

    dates = list_simply_dates()
    if not dates:
        st.error("❌ 找不到任何 simply_report 檔案")
        return
    date_str = dates[0]
    st.caption(
        f"📅 日期鎖定為最新交易日：**{date_str}**（此頁面不受側邊欄日期影響）"
    )

    # ---- 第一層：選擇通道週期 ----
    filter_choice = st.radio(
        "🔍 通道週期",
        options=[
            'DC20斜率上拐',
            'DC55斜率上拐',
        ],
        index=0,
        horizontal=True,
        key='donchian_filter_choice',
        help='DC20斜率上拐：20 期唐奇安通道上軌斜率由 <= 0 轉 > 0 的突破起漲日\n'
             'DC55斜率上拐：55 期唐奇安通道上軌斜率由 <= 0 轉 > 0 的突破起漲日',
    )

    is_dc20 = (filter_choice == 'DC20斜率上拐')
    col_inflection = filter_choice
    filter_key = 'dc20' if is_dc20 else 'dc55'

    # ---- 第二層：選擇上拐新鮮度（方案 B）----
    freshness_label = st.radio(
        "⏱️ 上拐新鮮度",
        options=[
            '最新交易日剛上拐',
            '近 3 根 K 棒內上拐',
            '近 5 根 K 棒內上拐',
            '不限日期（所有上拐紀錄）',
        ],
        index=1,  # 預設「近 3 根 K 棒內上拐」，兼顧剛突破與起漲發動期
        horizontal=True,
        key=f'donchian_freshness_{filter_key}',
    )

    freshness_map = {
        '最新交易日剛上拐': 'latest',
        '近 3 根 K 棒內上拐': '3bars',
        '近 5 根 K 棒內上拐': '5bars',
        '不限日期（所有上拐紀錄）': 'all',
    }
    freshness = freshness_map[freshness_label]

    # ---- 第三層：顯示模式（日線 / 週線 / 日週交集）----
    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key=f'donchian_mode_{filter_key}',
    )

    state_key_base = f'{filter_key}_{freshness}'

    if mode == '日線':
        _render_donchian_single(
            date_str, 'daily', col_inflection, freshness,
            f'daily_donchian_{state_key_base}',
            f'{col_inflection}（日）')
    elif mode == '週線':
        _render_donchian_single(
            date_str, 'weekly', col_inflection, freshness,
            f'weekly_donchian_{state_key_base}',
            f'{col_inflection}（週）')
    else:
        _render_donchian_intersection(
            date_str, col_inflection, freshness,
            f'donchian_intersection_{state_key_base}',
            col_inflection)


# =========================
# 側邊欄（只放全域設定）
# =========================
def build_sidebar():
    st.sidebar.markdown("### ⚙️ 全域設定")

    # 優先選擇 YYYYMMDD 日期資料夾
    date_folders = list_date_folders()
    if date_folders:
        sel_folder = st.sidebar.selectbox(
            "📁 選擇資料日期資料夾",
            date_folders,
            index=0,  # 預設最新日期資料夾，例如 20261230
            key='selected_date_folder',
        )
        # 偵測日期資料夾切換時自動清除快取，避免讀到前一個資料夾的同名檔案
        if st.session_state.get('_last_date_folder') != sel_folder:
            st.session_state['_last_date_folder'] = sel_folder
            st.cache_data.clear()
        active_dir = os.path.join(BASE_OUTPUT_DIR, sel_folder)
        st.sidebar.caption(f"目前讀取目錄：`{active_dir}`")
    else:
        st.sidebar.warning(f"⚠️ 在 `{BASE_OUTPUT_DIR}` 尚未找到 `YYYYMMDD` 日期資料夾，將改讀母目錄。")

    dates = list_simply_dates()
    if not dates:
        st.sidebar.error("❌ 找不到任何 IndexCross 檔案")
        st.sidebar.caption(f"請確認 `{get_active_data_dir()}` 內有 "
                           f"IndexCross_YYYYMMDD_daily.xlsx")
        return None

    date_str = st.sidebar.selectbox(
        "📅 選擇日期",
        dates,
        key='selected_date',
    )
    st.sidebar.caption(
        f"將讀取：\n"
        f"- IndexCross_{date_str}_daily.xlsx\n"
        f"- IndexCross_{date_str}_weekly.xlsx"
    )
    # ★ NEW：單獨開啟目前日期資料夾內的其他 .xlsx 檔案
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 📄 檢視其他 xlsx 檔案")
    active_dir = get_active_data_dir()
    all_xlsx = []
    if os.path.isdir(active_dir):
        all_xlsx = sorted(
            [f for f in os.listdir(active_dir) if f.lower().endswith('.xlsx')]
        )
    st.sidebar.selectbox(
        "選擇要單獨開啟的檔案",
        options=["（不開啟，顯示預設分頁）"] + all_xlsx,
        index=0,
        key='sidebar_preview_xlsx',
    )

    st.sidebar.markdown("---")
    st.sidebar.caption(
        "💡 操作流程：\n"
        "1. 在「日線」Tab 設定篩選條件 → 按開始執行\n"
        "2. 在「週線」Tab 設定篩選條件 → 按開始執行\n"
        "3. 切到「日週交集」Tab 自動顯示交集結果\n"
        "4. 3線糾結 / 均線色帶 Tab 會鎖定最新交易日"
    )
    return date_str


# =========================
# ★ NEW：Tab 16 — 12 策略終極選股總表（含防追高燈號・停利/停損）
# =========================
def list_strategy12_files():
    """找出最新的 12策略終極選股總表_*.xlsx"""
    if not os.path.exists(get_active_data_dir()):
        return []
    pat = re.compile(r'^12策略終極選股總表_(\d{8}_\d{4})\.xlsx$')
    files = []
    for f in os.listdir(get_active_data_dir()):
        m = pat.match(f)
        if m:
            files.append((m.group(1), os.path.join(get_active_data_dir(), f)))
    files.sort(key=lambda x: x[0], reverse=True)
    return files


@st.cache_data(show_spinner=False)
def load_strategy12_sheets(filepath):
    try:
        xls = pd.ExcelFile(filepath)
        return xls.sheet_names
    except Exception:
        return []


@st.cache_data(show_spinner=False)
def load_strategy12_sheet_df(filepath, sheet_name):
    try:
        return pd.read_excel(filepath, sheet_name=sheet_name)
    except Exception:
        return None


def render_tab_strategy12():
    st.header("🚀 12 策略終極選股總表（含防追高燈號・停利/停損）")

    files = list_strategy12_files()
    if not files:
        st.warning(f"⚠️ 在 `{STRATEGY12_DIR}` 找不到 `12策略終極選股總表_*.xlsx`")
        st.info("請先執行 `screen_12strategies_master.py` 產出總表，或確認檔案放在 `STRATEGY12_DIR` 指定的資料夾內。")
        return

    file_options = {f"{ts}  ({os.path.basename(p)})": p for ts, p in files}
    sel_file_label = st.selectbox("📂 選擇總表版本", list(file_options.keys()), index=0, key="s12_file_sel")
    sel_path = file_options[sel_file_label]

    sheets = load_strategy12_sheets(sel_path)
    if not sheets:
        st.error("❌ 讀取 Excel 分頁失敗")
        return

    sel_sheet = st.selectbox("📑 選擇檢視分頁", sheets, index=0, key="s12_sheet_sel")
    df = load_strategy12_sheet_df(sel_path, sel_sheet)
    if df is None or df.empty:
        st.warning("🔍 此分頁目前無資料")
        return

    if sel_sheet in ("選股邏輯說明", "異常與略過清單"):
        st.dataframe(_arrow_safe(df), width="stretch", height=_calc_table_height(len(df)))
        return

    if "防追高燈號" in df.columns:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("📊 總檔數", len(df))
        c2.metric("🟢 安全追價", int((df["防追高燈號"] == "🟢 安全追價").sum()))
        c3.metric("🟡 警戒分批", int((df["防追高燈號"] == "🟡 警戒分批").sum()))
        c4.metric("🔴 禁追高", int((df["防追高燈號"] == "🔴 禁追高").sum()))

    fcol1, fcol2, fcol3 = st.columns([2, 1.5, 2])
    filtered = df.copy()

    with fcol1:
        if "防追高燈號" in df.columns:
            light_opts = ["🟢 安全追價", "🟡 警戒分批", "🔴 禁追高"]
            present_lights = [x for x in light_opts if x in df["防追高燈號"].astype(str).unique()]
            if not present_lights:
                present_lights = sorted(df["防追高燈號"].dropna().astype(str).unique().tolist())
            sel_lights = st.multiselect(
                "🚦 防追高燈號篩選",
                options=present_lights,
                default=present_lights,
                key=f"s12_light_{sel_sheet}",
            )
            if sel_lights:
                filtered = filtered[filtered["防追高燈號"].astype(str).isin(sel_lights)]

    with fcol2:
        if "命中策略數" in df.columns:
            max_hit = int(pd.to_numeric(df["命中策略數"], errors="coerce").max() or 1)
            min_hit = st.slider(
                "🎯 最少命中策略數",
                min_value=1,
                max_value=max(max_hit, 1),
                value=1,
                step=1,
                key=f"s12_minhit_{sel_sheet}",
            )
            filtered = filtered[pd.to_numeric(filtered["命中策略數"], errors="coerce").fillna(0) >= min_hit]

    with fcol3:
        kw = st.text_input("🔍 關鍵字搜尋（代號 / 公司 / 產業）", key=f"s12_kw_{sel_sheet}").strip()
        if kw:
            search_cols = [c for c in ["股票代號", "公司名稱", "產業類別", "命中策略清單"] if c in filtered.columns]
            if search_cols:
                kw_mask = pd.Series(False, index=filtered.index)
                for sc in search_cols:
                    kw_mask |= filtered[sc].astype(str).str.contains(kw, case=False, na=False, regex=False)
                filtered = filtered[kw_mask]

    # ★ NEW：成交量燈號篩選（日成交量燈號 / 週成交量燈號）
    vcol1, vcol2 = st.columns(2)
    with vcol1:
        if "日成交量燈號" in df.columns:
            d_vol_opts = sorted(df["日成交量燈號"].dropna().astype(str).unique().tolist())
            sel_d_vols = st.multiselect(
                "📊 日成交量燈號篩選",
                options=d_vol_opts,
                default=d_vol_opts,
                key=f"s12_dvol_{sel_sheet}",
            )
            if sel_d_vols:
                filtered = filtered[filtered["日成交量燈號"].astype(str).isin(sel_d_vols)]
    with vcol2:
        if "週成交量燈號" in df.columns:
            w_vol_opts = sorted(df["週成交量燈號"].dropna().astype(str).unique().tolist())
            sel_w_vols = st.multiselect(
                "📊 週成交量燈號篩選",
                options=w_vol_opts,
                default=w_vol_opts,
                key=f"s12_wvol_{sel_sheet}",
            )
            if sel_w_vols:
                filtered = filtered[filtered["週成交量燈號"].astype(str).isin(sel_w_vols)]

    st.success(f"✅ 篩選後共 **{len(filtered)}** 檔")

    # 完整指定顯示順序
    desired_order = [
        "股票代號", "公司名稱", "資本額(億)", "產業類別", "最後日期",
        "收盤價",  "日成交量燈號", "週成交量燈號",
        "防追高燈號","建議停利價", "建議停損價","日成交量", "週成交量",
        "命中策略數", "命中策略清單",
         "燈號觸發原因", "風控備註",
        "Mansfield_RS", "5日量比",
        "日_BIAS20(%)", "日_超上軌(%)", "週_BIAS20(%)", "週_超上軌(%)",
        "RSI(14)", "CCI(20)", "ADX", "BB位置(%)", "BB帶寬(%)",
        "TP乖離(%)", "DC55位置(%)", "SK", "SD",
    ]
    ordered_cols = [c for c in desired_order if c in filtered.columns]
    rest_cols = [c for c in filtered.columns if c not in ordered_cols]
    display_df = filtered[ordered_cols + rest_cols].reset_index(drop=True)

    # 僅將最左側基本欄位凍結，避免佔滿螢幕
    pinned_cols = {"股票代號", "公司名稱", "資本額(億)", "產業類別"}
    text_cols = {
        "股票代號", "公司名稱", "產業類別", "最後日期",
        "命中策略清單", "日成交量燈號", "週成交量燈號",
        "防追高燈號", "燈號觸發原因", "風控備註",
    }

    col_cfg = {}
    for c in ordered_cols:
        is_pinned = c in pinned_cols
        if c in text_cols:
            col_cfg[c] = st.column_config.TextColumn(c, pinned=is_pinned)
        else:
            col_cfg[c] = st.column_config.NumberColumn(c, pinned=is_pinned)

    _show_df(
        display_df,
        width="stretch",
        height=_calc_table_height(len(display_df)),
        column_config=col_cfg,
        hide_index=True,
    )

    csv = display_df.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "📥 匯出當前篩選結果（CSV）",
        data=csv,
        file_name=f"strategy12_{sel_sheet}_{datetime.today().strftime('%Y%m%d')}.csv",
        mime="text/csv",
        key=f"s12_dl_{sel_sheet}",
    )


# =========================
# ★ NEW：Tab 17 — 12 策略反相放空總表（含防殺低燈號・停利(回補)/停損(防守)）
# =========================
def list_strategy12_short_files():
    """找出最新的 12策略反相放空總表_*.xlsx"""
    if not os.path.exists(get_active_data_dir()):
        return []
    pat = re.compile(r'^12策略反相放空總表_(\d{8}_\d{4})\.xlsx$')
    files = []
    for f in os.listdir(get_active_data_dir()):
        m = pat.match(f)
        if m:
            files.append((m.group(1), os.path.join(get_active_data_dir(), f)))
    files.sort(key=lambda x: x[0], reverse=True)
    return files


def render_tab_strategy12_short():
    st.header("🐻 12 策略反相放空總表（含防殺低燈號・停利/停損）")

    files = list_strategy12_short_files()
    if not files:
        st.warning(f"⚠️ 在 `{STRATEGY12_DIR}` 找不到 `12策略反相放空總表_*.xlsx`")
        st.info("請先執行 `screen_12strategies_short_master.py` 產出總表，或確認檔案放在 `STRATEGY12_DIR` 指定的資料夾內。")
        return

    file_options = {f"{ts}  ({os.path.basename(p)})": p for ts, p in files}
    sel_file_label = st.selectbox("📂 選擇總表版本", list(file_options.keys()), index=0, key="s12s_file_sel")
    sel_path = file_options[sel_file_label]

    sheets = load_strategy12_sheets(sel_path)
    if not sheets:
        st.error("❌ 讀取 Excel 分頁失敗")
        return

    sel_sheet = st.selectbox("📑 選擇檢視分頁", sheets, index=0, key="s12s_sheet_sel")
    df = load_strategy12_sheet_df(sel_path, sel_sheet)
    if df is None or df.empty:
        st.warning("🔍 此分頁目前無資料（當下最後一根K棒無符合個股）")
        return

    if sel_sheet in ("反相邏輯說明", "異常與略過清單"):
        st.dataframe(_arrow_safe(df), width="stretch", height=_calc_table_height(len(df)))
        return

    if "防殺低燈號" in df.columns:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("📊 總檔數", len(df))
        c2.metric("🟢 結構轉空", int((df["防殺低燈號"] == "🟢 結構轉空").sum()))
        c3.metric("🟡 警戒超跌", int((df["防殺低燈號"] == "🟡 警戒超跌").sum()))
        c4.metric("🔴 禁殺低(防軋空)", int((df["防殺低燈號"] == "🔴 禁殺低(防軋空)").sum()))

    fcol1, fcol2, fcol3 = st.columns([2, 1.5, 2])
    filtered = df.copy()

    with fcol1:
        if "防殺低燈號" in df.columns:
            light_opts = ["🟢 結構轉空", "🟡 警戒超跌", "🔴 禁殺低(防軋空)"]
            present_lights = [x for x in light_opts if x in df["防殺低燈號"].astype(str).unique()]
            if not present_lights:
                present_lights = sorted(df["防殺低燈號"].dropna().astype(str).unique().tolist())
            sel_lights = st.multiselect(
                "🚦 防殺低燈號篩選",
                options=present_lights,
                default=present_lights,
                key=f"s12s_light_{sel_sheet}",
            )
            if sel_lights:
                filtered = filtered[filtered["防殺低燈號"].astype(str).isin(sel_lights)]

    with fcol2:
        if "命中反相數" in df.columns:
            max_hit_raw = pd.to_numeric(df["命中反相數"], errors="coerce").max()
            max_hit = int(max_hit_raw) if pd.notna(max_hit_raw) and max_hit_raw >= 1 else 1
            if max_hit > 1:
                min_hit = st.slider(
                    "🎯 最少命中反相數",
                    min_value=1,
                    max_value=max_hit,
                    value=1,
                    step=1,
                    key=f"s12s_minhit_{sel_sheet}",
                )
            else:
                min_hit = 1
                st.caption("🎯 最少命中反相數：固定 ≥ 1（目前最高僅 1）")
            filtered = filtered[pd.to_numeric(filtered["命中反相數"], errors="coerce").fillna(0) >= min_hit]

    with fcol3:
        kw = st.text_input("🔍 關鍵字搜尋（代號 / 公司 / 產業）", key=f"s12s_kw_{sel_sheet}").strip()
        if kw:
            search_cols = [c for c in ["股票代號", "公司名稱", "產業類別", "命中反相清單"] if c in filtered.columns]
            if search_cols:
                kw_mask = pd.Series(False, index=filtered.index)
                for sc in search_cols:
                    kw_mask |= filtered[sc].astype(str).str.contains(kw, case=False, na=False, regex=False)
                filtered = filtered[kw_mask]

    # ★ NEW：成交量燈號篩選（日成交量燈號 / 週成交量燈號）
    vcol1, vcol2 = st.columns(2)
    with vcol1:
        if "日成交量燈號" in df.columns:
            d_vol_opts = sorted(df["日成交量燈號"].dropna().astype(str).unique().tolist())
            sel_d_vols = st.multiselect(
                "📊 日成交量燈號篩選",
                options=d_vol_opts,
                default=d_vol_opts,
                key=f"s12s_dvol_{sel_sheet}",
            )
            if sel_d_vols:
                filtered = filtered[filtered["日成交量燈號"].astype(str).isin(sel_d_vols)]
    with vcol2:
        if "週成交量燈號" in df.columns:
            w_vol_opts = sorted(df["週成交量燈號"].dropna().astype(str).unique().tolist())
            sel_w_vols = st.multiselect(
                "📊 週成交量燈號篩選",
                options=w_vol_opts,
                default=w_vol_opts,
                key=f"s12s_wvol_{sel_sheet}",
            )
            if sel_w_vols:
                filtered = filtered[filtered["週成交量燈號"].astype(str).isin(sel_w_vols)]

    st.success(f"✅ 篩選後共 **{len(filtered)}** 檔")

    # 反相放空總表對應之完整顯示順序
    desired_order = [
        "股票代號", "公司名稱", "資本額(億)", "產業類別", "最後日期",
        "收盤價", "建議停利價(回補)", "建議停損價(防守)",
        "命中反相數", "命中反相清單",
        "日成交量", "週成交量", "日成交量燈號", "週成交量燈號",
        "防殺低燈號", "燈號觸發原因", "風控備註",
        "Mansfield_RS", "5日量比",
        "日_BIAS20(%)", "日_超上軌(%)", "週_BIAS20(%)", "週_超上軌(%)",
        "RSI(14)", "CCI(20)", "ADX", "BB位置(%)", "BB帶寬(%)",
        "TP乖離(%)", "DC55位置(%)", "SK", "SD",
    ]
    ordered_cols = [c for c in desired_order if c in filtered.columns]
    rest_cols = [c for c in filtered.columns if c not in ordered_cols]
    display_df = filtered[ordered_cols + rest_cols].reset_index(drop=True)

    # 僅將最左側基本欄位凍結，避免佔滿螢幕
    pinned_cols = {"股票代號", "公司名稱", "資本額(億)", "產業類別"}
    text_cols = {
        "股票代號", "公司名稱", "產業類別", "最後日期",
        "命中反相清單", "日成交量燈號", "週成交量燈號",
        "防殺低燈號", "燈號觸發原因", "風控備註",
    }

    col_cfg = {}
    for c in ordered_cols:
        is_pinned = c in pinned_cols
        if c in text_cols:
            col_cfg[c] = st.column_config.TextColumn(c, pinned=is_pinned)
        else:
            col_cfg[c] = st.column_config.NumberColumn(c, pinned=is_pinned)

    _show_df(
        display_df,
        width="stretch",
        height=_calc_table_height(len(display_df)),
        column_config=col_cfg,
        hide_index=True,
    )

    csv = display_df.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "📥 匯出當前篩選結果（CSV）",
        data=csv,
        file_name=f"strategy12_short_{sel_sheet}_{datetime.today().strftime('%Y%m%d')}.csv",
        mime="text/csv",
        key=f"s12s_dl_{sel_sheet}",
    )


# =========================
# ★ NEW：Tab 11 — 突破下降壓力線（downtrend_breakout_scanner 量身定做）
#   - 優先讀取 scanner_downtrend_breakout_output/downtrend_breakout_scored_YYYYMMDD_daily/weekly.xlsx
#   - 找不到時自動 fallback 檢查 scanner_output/
# =========================
def _build_downtrend_filters_and_apply(df_in, key_prefix):
    out = df_in.copy()

    r1c1, r1c2, r1c3 = st.columns([2, 1.5, 2.2])
    with r1c1:
        kw = st.text_input("🔍 關鍵字（代號 / 公司 / 得分明細）", key=f"{key_prefix}_kw").strip()
        if kw:
            search_cols = [c for c in ['代號', '公司名稱', '得分明細'] if c in out.columns]
            if search_cols:
                kw_mask = pd.Series(False, index=out.index)
                for sc in search_cols:
                    kw_mask |= out[sc].astype(str).str.contains(kw, case=False, na=False, regex=False)
                out = out[kw_mask]

    with r1c2:
        if '總分' in out.columns:
            min_score = st.slider("🎯 最低總分", min_value=0, max_value=100, value=0, step=5, key=f"{key_prefix}_min_score")
            if min_score > 0:
                sc_s = pd.to_numeric(out['總分'], errors='coerce')
                out = out[sc_s.notna() & (sc_s >= min_score)]

    with r1c3:
        if '評級' in out.columns:
            tier_opts = ['S級(85+)', 'A級(75-84)', 'B級(65-74)', '觀察(<65)']
            present = [t for t in tier_opts if t in out['評級'].astype(str).unique()]
            if not present:
                present = sorted(out['評級'].dropna().astype(str).unique().tolist())
            sel_tiers = st.multiselect("🏅 評級篩選", options=present, default=present, key=f"{key_prefix}_tiers")
            if sel_tiers:
                out = out[out['評級'].astype(str).isin(sel_tiers)]

    if '防追高燈號' in out.columns:
        light_opts = ['🟢 安全追價', '🟡 警戒分批', '🔴 禁追高']
        present_lights = [x for x in light_opts if x in df_in['防追高燈號'].astype(str).unique()]
        if not present_lights:
            present_lights = sorted(df_in['防追高燈號'].dropna().astype(str).unique().tolist())
        sel_lights = st.multiselect(
            "🚦 防追高燈號篩選",
            options=present_lights,
            default=present_lights,
            key=f"{key_prefix}_chase_light",
        )
        if sel_lights:
            out = out[out['防追高燈號'].astype(str).isin(sel_lights)]

    r2c1, r2c2, r2c3, r2c4 = st.columns(4)
    with r2c1:
        hide_overheat = st.checkbox("🚫 隱藏爆量過熱警示", value=False, key=f"{key_prefix}_hide_oh")
        if hide_overheat and '過熱警示' in out.columns:
            out = out[out['過熱警示'].fillna('').astype(str).str.strip() == '']
    with r2c2:
        only_vol_cross = st.checkbox("只看 VolMA5>20", value=False, key=f"{key_prefix}_vol_cross")
        if only_vol_cross and 'VolMA5大於20' in out.columns:
            out = out[out['VolMA5大於20'].astype(str).str.strip() == '是']
    with r2c3:
        only_ma_bull = st.checkbox("只看短中均線多排", value=False, key=f"{key_prefix}_ma_bull")
        if only_ma_bull and '短中均線多排' in out.columns:
            out = out[out['短中均線多排'].astype(str).str.strip() == '是']
    with r2c4:
        only_cci_up = st.checkbox("只看 CCI 向上", value=False, key=f"{key_prefix}_cci_up")
        if only_cci_up and 'CCI向上' in out.columns:
            out = out[out['CCI向上'].astype(str).str.strip() == '是']

    return out


def _render_downtrend_single(full_path, filename, date_str, key_prefix):
    sheets = load_strategy12_sheets(full_path)
    if not sheets:
        st.error(f"❌ 讀取 Excel 分頁失敗：{filename}")
        return

    sel_sheet = st.selectbox("📑 選擇檢視分頁", sheets, index=0, key=f"{key_prefix}_sheet")
    df = load_downtrend_sheet(full_path, sheet_name=sel_sheet)
    if df is None or df.empty:
        st.warning(f"🔍 `{filename}` → `{sel_sheet}` 目前無資料")
        return

    if sel_sheet == "權重與規則說明":
        st.dataframe(_arrow_safe(df), use_container_width=True, height=_calc_table_height(len(df)), hide_index=True)
        return

    if '總分' in df.columns:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("📊 總檔數", len(df))
        c2.metric("🟢 安全追價", int((df.get('防追高燈號', pd.Series()) == '🟢 安全追價').sum()))
        c3.metric("🟡 警戒分批", int((df.get('防追高燈號', pd.Series()) == '🟡 警戒分批').sum()))
        c4.metric("🔴 禁追高", int((df.get('防追高燈號', pd.Series()) == '🔴 禁追高').sum()))

    result = _build_downtrend_filters_and_apply(df, f"{key_prefix}_{sel_sheet}")

    sort_cols = [c for c in ['總分', 'CCI', 'DC55位置(%)'] if c in result.columns]
    if sort_cols:
        result = result.sort_values(sort_cols, ascending=[False] * len(sort_cols), na_position='last').reset_index(drop=True)

    st.success(f"✅ 篩選後共 **{len(result)}** 檔")

    pin_order = ['排名', '總分', '評級', '防追高燈號', '燈號觸發原因', '代號', '公司名稱', 'D_start突破日']
    pin_order = [c for c in pin_order if c in result.columns]
    other_cols = [c for c in result.columns if c not in pin_order]
    display_df = result[pin_order + other_cols]

    col_width_map = {
        '排名': 55, '總分': 60, '評級': 95, '過熱警示': 100, '代號': 75, '公司名稱': 90,
        'D_start突破日': 110, '最新日期': 100, '距今K棒數': 85, '最新收盤': 80, '最新TP': 80,
        'CCI': 75, 'SK': 65, 'SD': 65, 'DC55位置(%)': 95, 'VolMA5大於20': 95, '量比5': 70,
        '得分明細': 320,
    }
    col_cfg = {}
    for c in display_df.columns:
        w = col_width_map.get(c, 85)
        if c in ('排名', '總分', '距今K棒數', '最新收盤', '最新TP', '壓線數值', '壓線角度(度)',
                 '突破幅度(%)', 'P1距今K棒', '乖離20MA(%)', 'CCI', 'SK', 'SD', 'DC55位置(%)', '量比5'):
            col_cfg[c] = st.column_config.NumberColumn(c, width=w)
        else:
            col_cfg[c] = st.column_config.TextColumn(c, width=w)

    _show_df(
        display_df,
        default_type=('weekly' if 'weekly' in str(key_prefix).lower() else 'daily'),
        use_container_width=False,
        height=_calc_table_height(len(display_df)),
        column_config=col_cfg,
        hide_index=True,
    )

    csv = display_df.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出篩選結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{date_str}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def _render_downtrend_intersection(daily_path, daily_file, daily_date,
                                   weekly_path, weekly_file, weekly_date, key_prefix):
    df_d = load_downtrend_sheet(daily_path, sheet_name="全部突破評分總表")
    if df_d is None:
        df_d = load_downtrend_sheet(daily_path, sheet_name=0)
    df_w = load_downtrend_sheet(weekly_path, sheet_name="全部突破評分總表")
    if df_w is None:
        df_w = load_downtrend_sheet(weekly_path, sheet_name=0)

    if df_d is None or df_w is None:
        st.error(f"❌ 讀不到 {daily_file} 或 {weekly_file}")
        return

    codes_d = set(df_d['代號'].astype(str)) if '代號' in df_d.columns else set()
    codes_w = set(df_w['代號'].astype(str)) if '代號' in df_w.columns else set()
    common = codes_d & codes_w

    st.caption(
        f"📂 日線（{daily_file}）：**{len(codes_d)}** 檔"
        f" | 週線（{weekly_file}）：**{len(codes_w)}** 檔"
        f" | 交集：**{len(common)}** 檔"
    )
    if not common:
        st.warning("🔍 查無日週突破下降壓力線交集")
        return

    result = df_d[df_d['代號'].astype(str).isin(common)].copy()
    result = result.rename(columns={
        '總分': '日_總分', '評級': '日_評級',
        '防追高燈號': '日_防追高燈號', '燈號觸發原因': '日_燈號原因',
        '過熱警示': '日_過熱警示',
        'D_start突破日': '日_突破日',
        'CCI': '日_CCI', 'VolMA5大於20': '日_VolMA5>20', '量比5': '日_量比5',
    })
    w_idx = df_w.set_index(df_w['代號'].astype(str))
    for src, dst in [('總分', '週_總分'), ('評級', '週_評級'),
                     ('防追高燈號', '週_防追高燈號'), ('燈號觸發原因', '週_燈號原因'),
                     ('過熱警示', '週_過熱警示'),
                     ('D_start突破日', '週_突破日'),
                     ('CCI', '週_CCI'), ('VolMA5大於20', '週_VolMA5>20'), ('量比5', '週_量比5')]:
        if src in w_idx.columns:
            result[dst] = result['代號'].astype(str).map(w_idx[src].to_dict())

    if '日_總分' in result.columns and '週_總分' in result.columns:
        result['日週平均總分'] = (
            pd.to_numeric(result['日_總分'], errors='coerce')
            + pd.to_numeric(result['週_總分'], errors='coerce')
        ) / 2.0
        result = result.sort_values('日週平均總分', ascending=False, na_position='last').reset_index(drop=True)

    front = [
        '代號', '公司名稱', '日週平均總分',
        '日_總分', '週_總分', '日_評級', '週_評級',
        '日_防追高燈號', '週_防追高燈號',
        '日_燈號原因', '週_燈號原因',
        '日_突破日', '週_突破日',
        '日_CCI', '週_CCI',
        '日_VolMA5>20', '週_VolMA5>20',
        '日_過熱警示', '週_過熱警示',
    ]
    front = [c for c in front if c in result.columns]
    result = result[front]

    st.success(f"✅ 日週突破共振 **{len(result)} 檔**")
    _show_df(
        result,
        use_container_width=False,
        height=_calc_table_height(len(result)),
        hide_index=True,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{daily_date}_{weekly_date}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def render_tab_breakout_20ma():
    st.header("📈 突破下降壓力線（downtrend_breakout 多因子評分）")

    daily_items = list_breakout_20ma_files('daily')
    weekly_items = list_breakout_20ma_files('weekly')

    if not daily_items and not weekly_items:
        st.error(
            f"❌ 在 `{DOWNTREND_BO_DIR}` 與 `{OUTPUT_DIR}` 都找不到 "
            f"`downtrend_breakout_scored_YYYYMMDD_daily/weekly.xlsx` 檔案"
        )
        return

    daily_labels = [f for _, f, _ in daily_items]
    weekly_labels = [f for _, f, _ in weekly_items]

    default_daily_idx = 0
    default_weekly_idx = 0
    if daily_items and weekly_items:
        latest_daily_date = daily_items[0][0]
        target_friday = _get_week_friday_str(latest_daily_date)
        expected_weekly = f"downtrend_breakout_scored_{target_friday}_weekly.xlsx"
        if expected_weekly in weekly_labels:
            default_weekly_idx = weekly_labels.index(expected_weekly)

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='breakout_20ma_mode',
    )
    st.caption("評分架構：CCI(25) + 中長線動能與位階(25) + 均線結構與壓線角度(20) + 溫和持續放量(15) + 輔助與新鮮度(15)｜爆量過熱(-10)")

    if mode == '日線':
        if not daily_items:
            st.error("❌ 找不到 daily 評分檔案")
            return
        sel_file = st.selectbox("📂 選擇日線檔案（daily）", options=daily_labels, index=default_daily_idx, key='dtbo_sel_daily')
        d_date, _, d_path = daily_items[daily_labels.index(sel_file)]
        _render_downtrend_single(d_path, sel_file, d_date, 'daily_dtbo')

    elif mode == '週線':
        if not weekly_items:
            st.error("❌ 找不到 weekly 評分檔案")
            return
        sel_file = st.selectbox("📂 選擇週線檔案（weekly）", options=weekly_labels, index=default_weekly_idx, key='dtbo_sel_weekly')
        w_date, _, w_path = weekly_items[weekly_labels.index(sel_file)]
        _render_downtrend_single(w_path, sel_file, w_date, 'weekly_dtbo')

    else:
        if not daily_items or not weekly_items:
            st.error("❌ 需要同時有 daily 與 weekly 檔案才能進行交集")
            return
        scol1, scol2 = st.columns(2)
        with scol1:
            sel_d_file = st.selectbox("📂 選擇日線檔案（daily）", options=daily_labels, index=default_daily_idx, key='dtbo_inter_d')
        d_date, _, d_path = daily_items[daily_labels.index(sel_d_file)]
        target_friday = _get_week_friday_str(d_date)
        expected_weekly = f"downtrend_breakout_scored_{target_friday}_weekly.xlsx"
        inter_w_idx = weekly_labels.index(expected_weekly) if expected_weekly in weekly_labels else default_weekly_idx
        with scol2:
            sel_w_file = st.selectbox("📂 選擇週線檔案（weekly）", options=weekly_labels, index=inter_w_idx, key='dtbo_inter_w')
        w_date, _, w_path = weekly_items[weekly_labels.index(sel_w_file)]
        _render_downtrend_intersection(d_path, sel_d_file, d_date, w_path, sel_w_file, w_date, 'intersection_dtbo')


# =========================
# ★ NEW：Tab 12 — stochRSI金叉（stRSI_gold_cross）
#   - 讀取 scanner_output/stRSI_gold_cross_YYYYMMDD_daily/weekly.xlsx
#   - 支援自由選取檔案、日週交集預設配對當週星期五
#   - 支援新鮮度（最新 / 近 3 根 / 近 5 根 / 不限）+ MJ柱顏色 / 資本額 / 成交量倍率 / Mansfield RS 篩選
# =========================
def _filter_df_by_strsi_freshness(df, col_date, period_label, freshness, date_str):
    s_dt = pd.to_datetime(df[col_date], format='mixed', errors='coerce')
    valid_mask = s_dt.notna()

    if freshness == 'all':
        return df[valid_mask].copy(), "所有歷史金叉紀錄"

    ref_dt = pd.to_datetime(date_str, format='%Y%m%d', errors='coerce')
    if pd.isna(ref_dt) and valid_mask.any():
        ref_dt = s_dt.max()
    if pd.isna(ref_dt):
        return df.iloc[0:0].copy(), "無有效日期基準"

    if freshness == 'latest':
        cond = valid_mask & (s_dt == ref_dt)
        return df[cond].copy(), f"最新K棒（{ref_dt.strftime('%Y-%m-%d')}）剛金叉"

    n_bars = 3 if freshness == '3bars' else 5
    cal_days = (n_bars + 2) if period_label == 'daily' else (n_bars * 7)
    cutoff_dt = ref_dt - timedelta(days=cal_days)
    cond = valid_mask & (s_dt >= cutoff_dt) & (s_dt <= ref_dt)
    unit = "交易日" if period_label == 'daily' else "週"
    return df[cond].copy(), f"近 {n_bars} {unit}內金叉（{cutoff_dt.strftime('%Y-%m-%d')} ~ {ref_dt.strftime('%Y-%m-%d')}）"


def _build_strsi_filters_and_apply(df_in, key_prefix):
    fcol1, fcol2, fcol3, fcol4, fcol5 = st.columns([1.8, 1.4, 1.2, 1.2, 1.2])
    out = df_in.copy()

    with fcol1:
        kw = st.text_input(
            "🔍 關鍵字（代號 / 公司 / 產業）",
            key=f"{key_prefix}_kw",
        ).strip()
        if kw:
            search_cols = [c for c in ['代號', '公司名稱', '產業類別'] if c in out.columns]
            if search_cols:
                kw_mask = pd.Series(False, index=out.index)
                for sc in search_cols:
                    kw_mask |= out[sc].astype(str).str.contains(kw, case=False, na=False, regex=False)
                out = out[kw_mask]

    with fcol2:
        if 'MJ柱顏色' in out.columns:
            color_opts = ['紅柱', '綠柱']
            present_colors = [x for x in color_opts if x in out['MJ柱顏色'].astype(str).unique()]
            if not present_colors:
                present_colors = sorted(out['MJ柱顏色'].dropna().astype(str).unique().tolist())
            sel_colors = st.multiselect(
                "📊 MJ柱顏色",
                options=present_colors,
                default=present_colors,
                key=f"{key_prefix}_mj_color",
            )
            if sel_colors:
                out = out[out['MJ柱顏色'].astype(str).isin(sel_colors)]

    with fcol3:
        if '資本額（億）' in out.columns:
            min_cap = st.number_input(
                "資本額（億）下限",
                min_value=0.0,
                value=0.0,
                step=1.0,
                key=f"{key_prefix}_min_cap",
            )
            if min_cap > 0:
                cap_s = pd.to_numeric(out['資本額（億）'], errors='coerce')
                out = out[cap_s.notna() & (cap_s >= min_cap)]

    with fcol4:
        if '成交量倍率' in out.columns:
            min_vr = st.number_input(
                "成交量倍率下限",
                min_value=0.0,
                value=0.0,
                step=0.1,
                key=f"{key_prefix}_min_vr",
            )
            if min_vr > 0:
                vr_s = pd.to_numeric(out['成交量倍率'], errors='coerce')
                out = out[vr_s.notna() & (vr_s >= min_vr)]

    with fcol5:
        if 'Mansfield RS' in out.columns:
            min_mrs = st.number_input(
                "Mansfield RS 下限",
                value=-999.0,
                step=1.0,
                key=f"{key_prefix}_min_mrs",
            )
            if min_mrs > -999.0:
                mrs_s = pd.to_numeric(out['Mansfield RS'], errors='coerce')
                out = out[mrs_s.notna() & (mrs_s >= min_mrs)]

    return out


def _render_strsi_single(filename, date_str, period_label, freshness, key_prefix):
    df = load_strsi_gold_cross_by_filename(filename)
    if df is None:
        st.error(f"❌ 讀不到 {filename}")
        return

    col_date = '最後stRSI金叉日期'
    if col_date not in df.columns:
        st.warning(f"⚠️ {filename} 缺少欄位：{col_date}")
        return

    df_filtered, desc_txt = _filter_df_by_strsi_freshness(
        df, col_date, period_label, freshness, date_str
    )

    if df_filtered.empty:
        st.warning(f"🔍 此條件下無符合『{desc_txt}』的個股")
        return

    st.caption(f"📂 {filename}（原始 {len(df)} 檔 → {desc_txt}：**{len(df_filtered)} 檔**）")

    result = _build_strsi_filters_and_apply(df_filtered, key_prefix)

    sort_cols = [c for c in [col_date, '成交量倍率', 'Mansfield RS'] if c in result.columns]
    if sort_cols:
        result = result.sort_values(
            sort_cols, ascending=[False] * len(sort_cols), na_position='last'
        ).reset_index(drop=True)

    st.success(f"✅ 共 **{len(result)}** 檔符合")

    col_order = [
        '代號', '公司名稱', '產業類別', '資本額（億）', '最新收盤價',
        '最後stRSI金叉日期', 'MJ柱顏色', '成交量倍率', 'Mansfield RS',
    ]
    col_order = [c for c in col_order if c in result.columns]
    other_cols = [c for c in result.columns if c not in col_order]
    display_df = result[col_order + other_cols]

    # 依欄位內容長度給精確像素寬度，不加 pinned=True，避免剩餘欄位被撐滿
    col_width_map = {
        '代號': 65,
        '公司名稱': 95,
        '產業類別': 115,
        '資本額（億）': 100,
        '最新收盤價': 90,
        '最後stRSI金叉日期': 155,
        'MJ柱顏色': 85,
        '成交量倍率': 95,
        'Mansfield RS': 110,
    }
    col_cfg = {}
    for c in display_df.columns:
        w = col_width_map.get(c, 95)
        if c in ('資本額（億）', '最新收盤價', '成交量倍率', 'Mansfield RS'):
            col_cfg[c] = st.column_config.NumberColumn(c, width=w)
        else:
            col_cfg[c] = st.column_config.TextColumn(c, width=w)

    _show_df(
        display_df,
        default_type=period_label,
        use_container_width=False,
        height=_calc_table_height(len(display_df)),
        column_config=col_cfg,
        hide_index=True,
    )

    csv = display_df.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出篩選結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{date_str}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def _render_strsi_intersection(daily_filename, daily_date, weekly_filename, weekly_date, freshness, key_prefix):
    df_d = load_strsi_gold_cross_by_filename(daily_filename)
    df_w = load_strsi_gold_cross_by_filename(weekly_filename)
    if df_d is None or df_w is None:
        st.error(f"❌ 讀不到 {daily_filename} 或 {weekly_filename}")
        return

    col_date = '最後stRSI金叉日期'
    for df_, label, fname in [(df_d, '日線', daily_filename), (df_w, '週線', weekly_filename)]:
        if col_date not in df_.columns:
            st.error(f"❌ {label}檔案（{fname}）缺少欄位：{col_date}")
            return

    df_d_f, desc_d = _filter_df_by_strsi_freshness(df_d, col_date, 'daily', freshness, daily_date)
    df_w_f, desc_w = _filter_df_by_strsi_freshness(df_w, col_date, 'weekly', freshness, weekly_date)

    codes_d = set(df_d_f['代號'].astype(str))
    codes_w = set(df_w_f['代號'].astype(str))
    common = codes_d & codes_w

    st.caption(
        f"📂 日線（{desc_d}）：**{len(codes_d)}** 檔"
        f" | 週線（{desc_w}）：**{len(codes_w)}** 檔"
        f" | 交集：**{len(common)}** 檔"
    )

    if not common:
        st.warning("🔍 查無日週 StochRSI 金叉交集")
        return

    st.success(f"✅ 日週 StochRSI 金叉共振 **{len(common)} 檔**")

    result = df_d_f[df_d_f['代號'].astype(str).isin(common)].copy()
    result = result.rename(columns={
        col_date: '日_金叉日期',
        'MJ柱顏色': '日_MJ柱',
        '成交量倍率': '日_成交量倍率',
        'Mansfield RS': '日_Mansfield RS',
    })

    w_indexed = df_w_f.set_index(df_w_f['代號'].astype(str))
    result['週_金叉日期'] = result['代號'].astype(str).map(w_indexed[col_date].to_dict())
    if 'MJ柱顏色' in w_indexed.columns:
        result['週_MJ柱'] = result['代號'].astype(str).map(w_indexed['MJ柱顏色'].to_dict())
    if '成交量倍率' in w_indexed.columns:
        result['週_成交量倍率'] = result['代號'].astype(str).map(w_indexed['成交量倍率'].to_dict())
    if 'Mansfield RS' in w_indexed.columns:
        result['週_Mansfield RS'] = result['代號'].astype(str).map(w_indexed['Mansfield RS'].to_dict())

    front_cols = [
        '代號', '公司名稱', '產業類別', '資本額（億）', '最新收盤價',
        '日_金叉日期', '週_金叉日期',
        '日_MJ柱', '週_MJ柱',
        '日_成交量倍率', '週_成交量倍率',
        '日_Mansfield RS', '週_Mansfield RS',
    ]
    front_cols = [c for c in front_cols if c in result.columns]
    rest_cols = [c for c in result.columns if c not in front_cols]
    result = result[front_cols + rest_cols]

    sort_cols = [c for c in ['日_金叉日期', '日_成交量倍率'] if c in result.columns]
    if sort_cols:
        result = result.sort_values(
            sort_cols, ascending=[False] * len(sort_cols), na_position='last'
        ).reset_index(drop=True)

    col_width_map = {
        '代號': 65,
        '公司名稱': 95,
        '產業類別': 115,
        '資本額（億）': 100,
        '最新收盤價': 90,
        '日_金叉日期': 110,
        '週_金叉日期': 110,
        '日_MJ柱': 80,
        '週_MJ柱': 80,
        '日_成交量倍率': 115,
        '週_成交量倍率': 115,
        '日_Mansfield RS': 120,
        '週_Mansfield RS': 120,
    }
    col_cfg = {}
    for c in result.columns:
        w = col_width_map.get(c, 95)
        if c in ('資本額（億）', '最新收盤價', '日_成交量倍率', '週_成交量倍率',
                 '日_Mansfield RS', '週_Mansfield RS'):
            col_cfg[c] = st.column_config.NumberColumn(c, width=w)
        else:
            col_cfg[c] = st.column_config.TextColumn(c, width=w)

    _show_df(
        result,
        use_container_width=False,
        height=_calc_table_height(len(result)),
        column_config=col_cfg,
        hide_index=True,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{daily_date}_{weekly_date}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def render_tab_strsi_gold_cross():
    st.header("✨ stochRSI金叉（stRSI_gold_cross）")

    daily_items = list_strsi_gold_cross_files('daily')
    weekly_items = list_strsi_gold_cross_files('weekly')

    if not daily_items and not weekly_items:
        st.error(f"❌ 在 `{OUTPUT_DIR}` 找不到任何 `stRSI_gold_cross_YYYYMMDD_daily/weekly.xlsx` 檔案")
        return

    daily_labels = [f for _, f in daily_items]
    weekly_labels = [f for _, f in weekly_items]

    default_daily_idx = 0
    default_weekly_idx = 0
    if daily_items and weekly_items:
        latest_daily_date = daily_items[0][0]
        target_friday = _get_week_friday_str(latest_daily_date)
        expected_weekly_name = f"stRSI_gold_cross_{target_friday}_weekly.xlsx"
        if expected_weekly_name in weekly_labels:
            default_weekly_idx = weekly_labels.index(expected_weekly_name)

    freshness_label = st.radio(
        "⏱️ 金叉新鮮度",
        options=[
            '最新交易日剛金叉',
            '近 3 根 K 棒內金叉',
            '近 5 根 K 棒內金叉',
            '不限日期（所有金叉紀錄）',
        ],
        index=1,  # 預設「近 3 根 K 棒內金叉」
        horizontal=True,
        key='strsi_gold_cross_freshness',
    )
    freshness_map = {
        '最新交易日剛金叉': 'latest',
        '近 3 根 K 棒內金叉': '3bars',
        '近 5 根 K 棒內金叉': '5bars',
        '不限日期（所有金叉紀錄）': 'all',
    }
    freshness = freshness_map[freshness_label]

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='strsi_gold_cross_mode',
    )

    st.caption("條件：StochRSI(14,14,3,3) K 線由左下上穿 D 線（weekly 預設配對 daily 當週星期五）")

    if mode == '日線':
        if not daily_items:
            st.error(f"❌ 在 `{OUTPUT_DIR}` 找不到任何 `stRSI_gold_cross_YYYYMMDD_daily.xlsx` 檔案")
            return
        sel_daily_file = st.selectbox(
            "📂 選擇日線檔案（daily）",
            options=daily_labels,
            index=default_daily_idx,
            key='strsi_sel_daily',
        )
        sel_daily_date = daily_items[daily_labels.index(sel_daily_file)][0]
        _render_strsi_single(sel_daily_file, sel_daily_date, 'daily', freshness, f'daily_strsi_{freshness}')

    elif mode == '週線':
        if not weekly_items:
            st.error(f"❌ 在 `{OUTPUT_DIR}` 找不到任何 `stRSI_gold_cross_YYYYMMDD_weekly.xlsx` 檔案")
            return
        sel_weekly_file = st.selectbox(
            "📂 選擇週線檔案（weekly）",
            options=weekly_labels,
            index=default_weekly_idx,
            key='strsi_sel_weekly',
        )
        sel_weekly_date = weekly_items[weekly_labels.index(sel_weekly_file)][0]
        _render_strsi_single(sel_weekly_file, sel_weekly_date, 'weekly', freshness, f'weekly_strsi_{freshness}')

    else:
        if not daily_items or not weekly_items:
            st.error("❌ 需要同時有 daily 與 weekly 的 stRSI_gold_cross 檔案才能進行交集")
            return
        scol1, scol2 = st.columns(2)
        with scol1:
            sel_daily_file = st.selectbox(
                "📂 選擇日線檔案（daily）",
                options=daily_labels,
                index=default_daily_idx,
                key='strsi_inter_sel_daily',
            )
        sel_daily_date = daily_items[daily_labels.index(sel_daily_file)][0]
        target_friday = _get_week_friday_str(sel_daily_date)
        expected_weekly_name = f"stRSI_gold_cross_{target_friday}_weekly.xlsx"
        inter_weekly_idx = weekly_labels.index(expected_weekly_name) if expected_weekly_name in weekly_labels else default_weekly_idx

        with scol2:
            sel_weekly_file = st.selectbox(
                "📂 選擇週線檔案（weekly）",
                options=weekly_labels,
                index=inter_weekly_idx,
                key='strsi_inter_sel_weekly',
            )
        sel_weekly_date = weekly_items[weekly_labels.index(sel_weekly_file)][0]
        _render_strsi_intersection(
            sel_daily_file, sel_daily_date,
            sel_weekly_file, sel_weekly_date,
            freshness,
            f'intersection_strsi_{freshness}',
        )


# =========================
# ★ NEW：Tab 13 — TP值BB下軌起漲（tp_bb_multifactor_scanner 量身定做）
#   - 自動搜尋 scanner_tp_bb_output/ 與 scanner_output/ 下的 tp_bb_scored_*.xlsx 或 bb_lower_*.xlsx
#   - 支援「多因子總分、評級、訊號/K棒篩選、得分明細、日週共振平均分」
# =========================
def _build_tp_bb_filters_and_apply(df_in, key_prefix):
    out = df_in.copy()
    c1, c2, c3, c4 = st.columns([2, 1.5, 1.8, 1.5])

    with c1:
        kw = st.text_input("🔍 關鍵字（代號 / 公司 / 明細）", key=f"{key_prefix}_kw").strip()
        if kw:
            search_cols = [c for c in ['代號', '公司名稱', '得分明細', '產業類別'] if c in out.columns]
            if search_cols:
                kw_mask = pd.Series(False, index=out.index)
                for sc in search_cols:
                    kw_mask |= out[sc].astype(str).str.contains(kw, case=False, na=False, regex=False)
                out = out[kw_mask]

    with c2:
        if '總分' in out.columns:
            min_score = st.slider("🎯 最低總分", min_value=0, max_value=100, value=0, step=5, key=f"{key_prefix}_min_score")
            if min_score > 0:
                sc_s = pd.to_numeric(out['總分'], errors='coerce')
                out = out[sc_s.notna() & (sc_s >= min_score)]
        elif '成交量倍率' in out.columns:
            min_vr = st.number_input("成交量倍率下限", min_value=0.0, value=0.0, step=0.1, key=f"{key_prefix}_min_vr")
            if min_vr > 0:
                vr_s = pd.to_numeric(out['成交量倍率'], errors='coerce')
                out = out[vr_s.notna() & (vr_s >= min_vr)]

    with c3:
        if '評級' in out.columns:
            present = sorted(out['評級'].dropna().astype(str).unique().tolist())
            if present:
                sel_tiers = st.multiselect("🏅 評級篩選", options=present, default=present, key=f"{key_prefix}_tiers")
                if sel_tiers:
                    out = out[out['評級'].astype(str).isin(sel_tiers)]
        elif '訊號' in out.columns:
            present = sorted(out['訊號'].dropna().astype(str).unique().tolist())
            if present:
                sel_sig = st.multiselect("📍 訊號篩選", options=present, default=present, key=f"{key_prefix}_sig")
                if sel_sig:
                    out = out[out['訊號'].astype(str).isin(sel_sig)]

    with c4:
        if '距今K棒數' in out.columns:
            max_bars = int(pd.to_numeric(out['距今K棒數'], errors='coerce').max() or 5)
            bar_limit = st.number_input("最大距今K棒數", min_value=0, max_value=max(max_bars, 5), value=max(max_bars, 5), step=1, key=f"{key_prefix}_bars")
            bs = pd.to_numeric(out['距今K棒數'], errors='coerce')
            out = out[bs.isna() | (bs <= bar_limit)]

    return out


def _render_tp_bb_single(full_path, filename, date_str, key_prefix):
    sheets = load_strategy12_sheets(full_path)
    if not sheets:
        st.error(f"❌ 讀取 Excel 分頁失敗：{filename}")
        return

    sel_sheet = st.selectbox("📑 選擇檢視分頁", sheets, index=0, key=f"{key_prefix}_sheet")
    df = load_tp_bb_sheet(full_path, sheet_name=sel_sheet)
    if df is None or df.empty:
        st.warning(f"🔍 `{filename}` → `{sel_sheet}` 目前無資料")
        return

    if '說明' in sel_sheet:
        st.dataframe(_arrow_safe(df), use_container_width=True, height=_calc_table_height(len(df)), hide_index=True)
        return

    if '總分' in df.columns:
        m1, m2, m3 = st.columns(3)
        m1.metric("📊 總檔數", len(df))
        sc_num = pd.to_numeric(df['總分'], errors='coerce')
        m2.metric("🔥 高分 (≥70分)", int((sc_num >= 70).sum()))
        m3.metric("📈 平均總分", f"{sc_num.mean():.1f}" if sc_num.notna().any() else "-")

    result = _build_tp_bb_filters_and_apply(df, f"{key_prefix}_{sel_sheet}")

    sort_cols = [c for c in ['總分', '成交量倍率', 'Mansfield RS'] if c in result.columns]
    if sort_cols:
        result = result.sort_values(sort_cols, ascending=[False] * len(sort_cols), na_position='last').reset_index(drop=True)

    st.success(f"✅ 篩選後共 **{len(result)}** 檔")

    pin_order = ['排名', '總分', '評級', '代號', '公司名稱', '訊號', '訊號日期', 'TP大於下軌日期']
    pin_order = [c for c in pin_order if c in result.columns]
    other_cols = [c for c in result.columns if c not in pin_order]
    display_df = result[pin_order + other_cols]

    _show_df(
        display_df,
        default_type=('weekly' if 'weekly' in str(key_prefix).lower() else 'daily'),
        use_container_width=False,
        height=_calc_table_height(len(display_df)),
        hide_index=True,
    )

    csv = display_df.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出篩選結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{date_str}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def _render_tp_bb_intersection(daily_path, daily_file, daily_date,
                               weekly_path, weekly_file, weekly_date, key_prefix):
    d_sheets = load_strategy12_sheets(daily_path)
    w_sheets = load_strategy12_sheets(weekly_path)
    d_sheet = next((s for s in d_sheets if '全部' in s or '總表' in s), 0)
    w_sheet = next((s for s in w_sheets if '全部' in s or '總表' in s), 0)

    df_d = load_tp_bb_sheet(daily_path, sheet_name=d_sheet)
    df_w = load_tp_bb_sheet(weekly_path, sheet_name=w_sheet)
    if df_d is None or df_w is None:
        st.error(f"❌ 讀不到 {daily_file} 或 {weekly_file}")
        return

    codes_d = set(df_d['代號'].astype(str)) if '代號' in df_d.columns else set()
    codes_w = set(df_w['代號'].astype(str)) if '代號' in df_w.columns else set()
    common = codes_d & codes_w

    st.caption(
        f"📂 日線（{daily_file}）：**{len(codes_d)}** 檔"
        f" | 週線（{weekly_file}）：**{len(codes_w)}** 檔"
        f" | 交集：**{len(common)}** 檔"
    )
    if not common:
        st.warning("🔍 查無日週 TP值BB下軌起漲交集")
        return

    result = df_d[df_d['代號'].astype(str).isin(common)].copy()
    w_idx = df_w.set_index(df_w['代號'].astype(str))

    rename_d = {}
    for col in ['總分', '評級', '訊號', '訊號日期', 'TP大於下軌日期']:
        if col in result.columns:
            rename_d[col] = f'日_{col}'
    result = result.rename(columns=rename_d)

    for col in ['總分', '評級', '訊號', '訊號日期', 'TP大於下軌日期']:
        if col in w_idx.columns:
            result[f'週_{col}'] = result['代號'].astype(str).map(w_idx[col].to_dict())

    if '日_總分' in result.columns and '週_總分' in result.columns:
        result['日週平均總分'] = (
            pd.to_numeric(result['日_總分'], errors='coerce')
            + pd.to_numeric(result['週_總分'], errors='coerce')
        ) / 2.0
        result = result.sort_values('日週平均總分', ascending=False, na_position='last').reset_index(drop=True)

    front = ['代號', '公司名稱', '日週平均總分', '日_總分', '週_總分', '日_評級', '週_評級',
             '日_訊號', '週_訊號', '日_訊號日期', '週_訊號日期', '日_TP大於下軌日期', '週_TP大於下軌日期']
    front = [c for c in front if c in result.columns]
    result = result[front]

    st.success(f"✅ 日週 TP+BB 多因子共振 **{len(result)} 檔**")
    _show_df(
        result,
        use_container_width=False,
        height=_calc_table_height(len(result)),
        hide_index=True,
    )

    csv = result.to_csv(index=False).encode('utf-8-sig')
    st.download_button(
        "📥 匯出交集結果（CSV）",
        data=csv,
        file_name=f"{key_prefix}_{daily_date}_{weekly_date}.csv",
        mime='text/csv',
        key=f'{key_prefix}_download_csv',
    )


def render_tab_bb_lower():
    st.header("📈 TP值BB下軌起漲（tp_bb_multifactor 多因子評分）")

    daily_items = list_bb_lower_files('daily')
    weekly_items = list_bb_lower_files('weekly')

    if not daily_items and not weekly_items:
        st.error(
            f"❌ 在 `{TP_BB_MF_DIR}` 與 `{OUTPUT_DIR}` 都找不到 "
            f"`tp_bb_scored_*.xlsx` 或 `bb_lower_*.xlsx` 檔案"
        )
        return

    daily_labels = [f for _, f, _ in daily_items]
    weekly_labels = [f for _, f, _ in weekly_items]

    default_daily_idx = 0
    default_weekly_idx = 0
    if daily_items and weekly_items:
        latest_daily_date = daily_items[0][0]
        target_friday = _get_week_friday_str(latest_daily_date)
        for prefix in ['tp_bb_scored', 'tp_bb_multifactor', 'bb_lower']:
            candidate = f"{prefix}_{target_friday}_weekly.xlsx"
            if candidate in weekly_labels:
                default_weekly_idx = weekly_labels.index(candidate)
                break

    mode = st.radio(
        "📊 顯示模式",
        options=['日線', '週線', '日週交集'],
        index=0,
        horizontal=True,
        key='bb_lower_mode',
    )
    st.caption("已為 `tp_bb_multifactor_scanner.py` 輸出檔案量身定做（支援多分頁檢視、總分與評級篩選、日週共振平均分）")

    if mode == '日線':
        if not daily_items:
            st.error("❌ 找不到 daily 檔案")
            return
        sel_file = st.selectbox("📂 選擇日線檔案（daily）", options=daily_labels, index=default_daily_idx, key='tpbb_sel_daily')
        d_date, _, d_path = daily_items[daily_labels.index(sel_file)]
        _render_tp_bb_single(d_path, sel_file, d_date, 'daily_tpbb')

    elif mode == '週線':
        if not weekly_items:
            st.error("❌ 找不到 weekly 檔案")
            return
        sel_file = st.selectbox("📂 選擇週線檔案（weekly）", options=weekly_labels, index=default_weekly_idx, key='tpbb_sel_weekly')
        w_date, _, w_path = weekly_items[weekly_labels.index(sel_file)]
        _render_tp_bb_single(w_path, sel_file, w_date, 'weekly_tpbb')

    else:
        if not daily_items or not weekly_items:
            st.error("❌ 需要同時有 daily 與 weekly 檔案才能進行交集")
            return
        scol1, scol2 = st.columns(2)
        with scol1:
            sel_d_file = st.selectbox("📂 選擇日線檔案（daily）", options=daily_labels, index=default_daily_idx, key='tpbb_inter_d')
        d_date, _, d_path = daily_items[daily_labels.index(sel_d_file)]
        target_friday = _get_week_friday_str(d_date)
        inter_w_idx = default_weekly_idx
        for prefix in ['tp_bb_scored', 'tp_bb_multifactor', 'bb_lower']:
            candidate = f"{prefix}_{target_friday}_weekly.xlsx"
            if candidate in weekly_labels:
                inter_w_idx = weekly_labels.index(candidate)
                break
        with scol2:
            sel_w_file = st.selectbox("📂 選擇週線檔案（weekly）", options=weekly_labels, index=inter_w_idx, key='tpbb_inter_w')
        w_date, _, w_path = weekly_items[weekly_labels.index(sel_w_file)]
        _render_tp_bb_intersection(d_path, sel_d_file, d_date, w_path, sel_w_file, w_date, 'intersection_tpbb')


# =========================
# 主程式
# =========================
def render_sidebar_xlsx_preview(filename):
    """在主畫面單獨預覽側邊欄選取的 .xlsx 檔案（支援多工作表切換、關鍵字搜尋與匯出 CSV）"""
    active_dir = get_active_data_dir()
    full_path = os.path.join(active_dir, filename)
    st.subheader(f"📄 單獨檢視：{filename}")
    st.caption(f"📂 檔案路徑：`{full_path}`（將左側「選擇要單獨開啟的檔案」改回「不開啟，顯示預設分頁」即可回到原本 Tab）")

    if not os.path.exists(full_path):
        st.error(f"❌ 找不到檔案：{full_path}")
        return

    sheets = load_strategy12_sheets(full_path)
    if not sheets:
        st.error("❌ 讀取 Excel 分頁失敗")
        return

    sel_sheet = st.selectbox("📑 選擇工作表", sheets, index=0, key=f"preview_sheet_{filename}")
    df = load_strategy12_sheet_df(full_path, sel_sheet)
    if df is None or df.empty:
        st.warning("🔍 此工作表目前無資料")
        return

    kw = st.text_input("🔍 關鍵字搜尋（搜尋全表欄位）", key=f"preview_kw_{filename}_{sel_sheet}").strip()
    view_df = df.copy()
    if kw:
        mask = view_df.astype(str).apply(
            lambda col: col.str.contains(kw, case=False, na=False, regex=False)
        ).any(axis=1)
        view_df = view_df[mask]

    st.success(f"✅ 共 **{len(view_df)}** 筆資料（原始 {len(df)} 筆）")
    _show_df(
        view_df,
        width="stretch",
        height=_calc_table_height(len(view_df)),
        hide_index=True,
    )

    csv = view_df.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "📥 匯出目前檢視內容（CSV）",
        data=csv,
        file_name=f"{os.path.splitext(filename)[0]}_{sel_sheet}.csv",
        mime="text/csv",
        key=f"preview_dl_{filename}_{sel_sheet}",
    )


def main():
    st.set_page_config(page_title="股票篩選器", layout="wide")
    st.title("📈 simply_report 股票篩選器")

    build_sidebar()

    preview_xlsx = st.session_state.get('sidebar_preview_xlsx')
    if preview_xlsx and preview_xlsx != "（不開啟，顯示預設分頁）":
        render_sidebar_xlsx_preview(preview_xlsx)
        return

    (tab1, tab2, tab3, tab4,
     tab5, tab6, tab7, tab8,
     tab9, tab10, tab11, tab12, tab13) = st.tabs([
        "🔵 初始日週指標",
        "🎯 3線糾結",
        "🎯 均線TP",
        "🎯 CCI穿越100",
        "🎯 Hull綠帶",
        "🎯 拋物線金叉",
        "🎯 突破週20MA",
        "🎯 唐奇安通道",
        "🚀 12策略總表",
        "🐻 反相放空總表",
        "📈 突破下降壓力線",
        "✨ stochRSI金叉",
        "📈 TP值BB下軌起漲",
    ])
    with tab1:
        render_tab_initial_merged()
    with tab2:
        render_tab_3line_merged()
    with tab3:
        render_tab_ma_ribbon_merged()
    with tab4:
        render_tab_cci_merged()
    with tab5:
        render_tab_hull_uptrend_merged()
    with tab6:
        render_tab_sar_golden()
    with tab7:
        render_tab_weekly_ma20_breakout()
    with tab8:
        render_tab_donchian()
    with tab9:
        render_tab_strategy12()
    with tab10:
        render_tab_strategy12_short()
    with tab11:
        render_tab_breakout_20ma()
    with tab12:
        render_tab_strsi_gold_cross()
    with tab13:
        render_tab_bb_lower()


if __name__ == "__main__":
    main()