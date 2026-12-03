# -*- coding: utf-8 -*-
"""
護理品質指標 SPC 管制圖與年度閾值建議系統
================================================
支援：
  (A) TCPI 院內護理品質指標監測格式（寬格式，每列一指標，欄位為1~12月）
  (B) 一般長格式（每列一個時間點）
"""

import io
import re
import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go

# ---------------------------------------------------------------
# 頁面設定
# ---------------------------------------------------------------
st.set_page_config(
    page_title="護理品質指標 SPC 管制圖系統",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .main .block-container {padding-top: 1.5rem;}
    .metric-card {
        background: #f7fafc; border-left: 4px solid #2b6cb0;
        padding: 12px 16px; border-radius: 6px; margin-bottom: 8px;
    }
    .alert-card {
        background: #fff5f5; border-left: 4px solid #c53030;
        padding: 12px 16px; border-radius: 6px; margin-bottom: 8px;
    }
    .ok-card {
        background: #f0fff4; border-left: 4px solid #2f855a;
        padding: 12px 16px; border-radius: 6px; margin-bottom: 8px;
    }
    .info-card {
        background: #ebf8ff; border-left: 4px solid #3182ce;
        padding: 10px 14px; border-radius: 6px; margin-bottom: 8px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("📊 護理品質指標 SPC 管制圖與年度閾值建議系統")
st.caption(
    "以統計製程管制（SPC）區分共同原因與特殊原因變異，提供年度閾值建議。"
    " 本結果僅供年度品質檢討參考，臨床應用仍須搭配院內政策與專業審查。"
)

# ---------------------------------------------------------------
# 工具函式
# ---------------------------------------------------------------
def clean_numeric(series: pd.Series) -> pd.Series:
    """處理 Excel 髒資料：千分位、% 字號、空白、非數值"""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    s = series.astype(str).str.strip()
    s = s.str.replace(",", "", regex=False)
    s = s.str.replace("%", "", regex=False)
    s = s.str.replace("‰", "", regex=False)
    s = s.replace({"": np.nan, "nan": np.nan, "None": np.nan, "-": np.nan})
    return pd.to_numeric(s, errors="coerce")


def parse_threshold(th_str):
    """解析 '≦0.65%' / '≦ 64.7%' / '≦0.07‰' / '0件' 字串成浮點數與方向"""
    if pd.isna(th_str):
        return None, None, None
    s = str(th_str).strip()
    direction = None
    if "≦" in s or "≤" in s or "<=" in s:
        direction = "lower_better"
    elif "≧" in s or "≥" in s or ">=" in s:
        direction = "higher_better"
    unit = None
    if "‰" in s:
        unit = "‰"
    elif "%" in s:
        unit = "%"
    elif "件" in s:
        unit = "件"
    num = re.findall(r"[\d.]+", s)
    val = float(num[0]) if num else None

    # 處理「1」代表 100% 達成率的情況（如共通性指標的閾值欄位）
    if val is not None and direction is None and unit is None and val == 1.0:
        direction = "higher_better"  # 達成率型，1 = 100% = 越高越好
    return val, direction, unit


def detect_tcpi_format(df_raw: pd.DataFrame):
    """
    偵測是否為 TCPI 寬格式。
    回傳 (is_tcpi, kind, header_row_idx)
      kind: 'summary'（彙整表：直接有比率）或 'monthly'（每月結果：有分子分母）
    """
    for i in range(min(5, len(df_raw))):
        row_vals = [str(v) for v in df_raw.iloc[i].tolist()]
        row_text = " ".join(row_vals)
        if "指標項目" in row_text and "分子定義" in row_text:
            # 判斷是彙整表或每月分子分母
            if "1月分子" in row_text or "分子" in row_text and "1月" not in row_text:
                # 檢查有沒有「1月分子」
                if any("1月分子" in v for v in row_vals):
                    return True, "monthly", i
            if any(v == "1月" or v.strip() == "1月" for v in row_vals):
                return True, "summary", i
    return False, None, None


def load_tcpi_summary(df_raw: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """
    從 TCPI 彙整表擷取：指標項目 + 閾值 + 1月~12月比率
    """
    df = df_raw.iloc[header_row:].copy()
    df.columns = df.iloc[0].astype(str).str.strip()
    df = df.iloc[1:].reset_index(drop=True)

    # 找關鍵欄
    col_name = next((c for c in df.columns if "指標項目" in c), None)
    col_cat = next((c for c in df.columns if "指標類別" in c or "指標\n類別" in c), None)
    col_th = next((c for c in df.columns if "閾值" in c), None)
    col_area = next((c for c in df.columns if str(c).strip() == "院區"), None)
    col_freq = next((c for c in df.columns if "監測頻率" in c or "監測\n頻率" in c), None)
    col_num_def = next((c for c in df.columns if "分子定義" in str(c)), None)
    col_den_def = next((c for c in df.columns if "分母定義" in str(c)), None)
    month_cols = [c for c in df.columns if re.match(r"^\d{1,2}月$", str(c).strip())]

    if col_name is None or not month_cols:
        return None

    keep = [col_area, col_cat, col_name, col_num_def, col_den_def, col_freq, col_th] + month_cols
    keep = [c for c in keep if c is not None]
    out = df[keep].copy()
    rename_map = {col_name: "指標項目"}
    if col_cat: rename_map[col_cat] = "指標類別"
    if col_th: rename_map[col_th] = "閾值"
    if col_area: rename_map[col_area] = "院區"
    if col_freq: rename_map[col_freq] = "監測頻率"
    if col_num_def: rename_map[col_num_def] = "分子定義"
    if col_den_def: rename_map[col_den_def] = "分母定義"
    out = out.rename(columns=rename_map)
    out = out[out["指標項目"].notna() & (out["指標項目"].astype(str).str.strip() != "")]
    out["指標項目"] = out["指標項目"].astype(str).str.replace("\n", " ", regex=False).str.strip()
    if "院區" in out.columns:
        out["院區"] = out["院區"].astype(str).str.strip().replace({"nan": "", "": "—"})
    return out.reset_index(drop=True)


def load_tcpi_monthly(df_raw: pd.DataFrame, header_row: int) -> pd.DataFrame:
    """
    從 TCPI 每月分子/分母表擷取並計算比率
    """
    df = df_raw.iloc[header_row:].copy()
    df.columns = df.iloc[0].astype(str).str.strip()
    df = df.iloc[1:].reset_index(drop=True)

    col_name = next((c for c in df.columns if "指標項目" in c), None)
    col_cat = next((c for c in df.columns if "指標類別" in c or "指標\n類別" in c), None)
    col_area = next((c for c in df.columns if str(c).strip() == "院區"), None)
    col_freq = next((c for c in df.columns if "監測頻率" in c or "監測\n頻率" in c), None)
    col_num_def = next((c for c in df.columns if "分子定義" in str(c)), None)
    col_den_def = next((c for c in df.columns if "分母定義" in str(c)), None)
    if col_name is None:
        return None

    num_cols = {}
    den_cols = {}
    for c in df.columns:
        m = re.match(r"^(\d{1,2})月分子$", str(c).strip())
        if m:
            num_cols[int(m.group(1))] = c
        m = re.match(r"^(\d{1,2})月分母$", str(c).strip())
        if m:
            den_cols[int(m.group(1))] = c

    if not num_cols or not den_cols:
        return None

    base_cols = [c for c in [col_area, col_cat, col_name, col_num_def, col_den_def, col_freq] if c is not None]
    out = df[base_cols].copy()
    rename_map = {col_name: "指標項目"}
    if col_cat: rename_map[col_cat] = "指標類別"
    if col_area: rename_map[col_area] = "院區"
    if col_freq: rename_map[col_freq] = "監測頻率"
    if col_num_def: rename_map[col_num_def] = "分子定義"
    if col_den_def: rename_map[col_den_def] = "分母定義"
    out = out.rename(columns=rename_map)
    if "指標類別" not in out.columns:
        out["指標類別"] = ""

    # 計算每月比率（分子/分母），並同時保留原始分子、分母欄位
    for m in sorted(num_cols.keys()):
        if m in den_cols:
            n = clean_numeric(df[num_cols[m]])
            d = clean_numeric(df[den_cols[m]])
            with np.errstate(divide="ignore", invalid="ignore"):
                r = np.where((d > 0) & d.notna(), n / d, np.nan)
            out[f"{m}月"] = r
            out[f"{m}月分子"] = n.values
            out[f"{m}月分母"] = d.values

    out["指標項目"] = out["指標項目"].astype(str).str.replace("\n", " ", regex=False).str.strip()
    out = out[out["指標項目"].notna() & (out["指標項目"] != "")]
    if "院區" in out.columns:
        out["院區"] = out["院區"].astype(str).str.strip().replace({"nan": "", "": "—"})
    return out.reset_index(drop=True)


def build_sample_data() -> pd.DataFrame:
    """產生示範長格式資料"""
    rng = np.random.default_rng(42)
    months = pd.period_range("2024-01", "2025-12", freq="M").astype(str)
    units = ["內科加護病房", "外科加護病房", "心臟內科病房"]
    rows = []
    for u in units:
        base = {"內科加護病房": 2.4, "外科加護病房": 1.8, "心臟內科病房": 1.2}[u]
        for i, m in enumerate(months):
            denom = int(rng.integers(900, 1300))
            rate = max(0, rng.normal(base, 0.5))
            if u == "內科加護病房" and i == 10:
                rate = base + 3.2
            numerator = int(round(rate * denom / 1000))
            rows.append({
                "年月": m, "單位": u,
                "指標名稱": "跌倒發生率（每千床日）",
                "分子_事件數": numerator, "分母_總床日": denom,
                "比率": round(numerator / denom * 1000, 3),
            })
    return pd.DataFrame(rows)


def compute_spc(values: np.ndarray):
    mean = float(np.nanmean(values))
    sd = float(np.nanstd(values, ddof=1)) if np.sum(~np.isnan(values)) > 1 else 0.0
    return {
        "mean": mean, "sd": sd,
        "ucl": mean + 3 * sd, "lcl": mean - 3 * sd,
        "u2": mean + 2 * sd, "l2": mean - 2 * sd,
        "u1": mean + 1 * sd, "l1": mean - 1 * sd,
    }


def detect_rules(values: np.ndarray, limits: dict, enabled: dict):
    """
    SPC 管制圖 8 大判讀規則（整合 Nelson Rules 1984 + Western Electric Rules 1956）
    每條規則附上「變異性質」分類：特殊原因 / 內部警示 / 結構警示
    """
    n = len(values)
    out = []
    mean = limits["mean"]
    sd = limits["sd"]
    ucl, lcl = limits["ucl"], limits["lcl"]
    u2, l2 = limits["u2"], limits["l2"]
    u1, l1 = limits["u1"], limits["l1"]

    # --- Rule 1：任一點落在 ±3σ 之外（特殊原因）
    if enabled.get("rule1", True):
        for i, v in enumerate(values):
            if np.isnan(v):
                continue
            if v > ucl or v < lcl:
                side = "超出 UCL" if v > ucl else "低於 LCL"
                out.append({"index": i, "rule": "Rule 1", "tier": "特殊原因",
                            "desc": f"任一點落在 ±3σ 之外（{side}）"})

    # --- Rule 2：連續 9 點落在中心線同一側（結構警示）
    if enabled.get("rule2", True):
        for i in range(8, n):
            window = values[i - 8:i + 1]
            if np.any(np.isnan(window)):
                continue
            if np.all(window > mean):
                out.append({"index": i, "rule": "Rule 2", "tier": "結構警示",
                            "desc": "連續 9 點落在中心線上方同一側（結構改變）"})
            elif np.all(window < mean):
                out.append({"index": i, "rule": "Rule 2", "tier": "結構警示",
                            "desc": "連續 9 點落在中心線下方同一側（結構改變）"})

    # --- Rule 3：連續 6 點以上遞增或遞減（趨勢）
    if enabled.get("rule3", True):
        for i in range(5, n):
            window = values[i - 5:i + 1]
            if np.any(np.isnan(window)):
                continue
            diffs = np.diff(window)
            if np.all(diffs > 0):
                out.append({"index": i, "rule": "Rule 3", "tier": "結構警示",
                            "desc": "連續 6 點持續遞增（趨勢-惡化或改善）"})
            elif np.all(diffs < 0):
                out.append({"index": i, "rule": "Rule 3", "tier": "結構警示",
                            "desc": "連續 6 點持續遞減（趨勢-惡化或改善）"})

    # --- Rule 4：連續 14 點上下交替振盪（週期性）
    if enabled.get("rule4", True):
        for i in range(13, n):
            window = values[i - 13:i + 1]
            if np.any(np.isnan(window)):
                continue
            diffs = np.diff(window)
            signs = np.sign(diffs)
            # 連續交替：相鄰 sign 必須相反
            if len(signs) >= 13 and np.all(signs[:-1] * signs[1:] < 0):
                out.append({"index": i, "rule": "Rule 4", "tier": "結構警示",
                            "desc": "連續 14 點上下交替振盪（週期性，可能兩班別/資料來源交替）"})

    # --- Rule 5：連續 3 點中有 2 點落在 2σ 外且同側（內部警示）
    if enabled.get("rule5", True):
        for i in range(2, n):
            window = values[i - 2:i + 1]
            if np.sum(np.isnan(window)) > 1:
                continue
            upper_cnt = np.sum(window > u2)
            lower_cnt = np.sum(window < l2)
            if upper_cnt >= 2:
                out.append({"index": i, "rule": "Rule 5", "tier": "內部警示",
                            "desc": "連續 3 點中 2 點落在 +2σ 外（內部關注）"})
            if lower_cnt >= 2:
                out.append({"index": i, "rule": "Rule 5", "tier": "內部警示",
                            "desc": "連續 3 點中 2 點落在 -2σ 外（內部關注）"})

    # --- Rule 6：連續 5 點中有 4 點落在 1σ 外且同側（結構偏移）
    if enabled.get("rule6", True):
        for i in range(4, n):
            window = values[i - 4:i + 1]
            if np.sum(np.isnan(window)) > 1:
                continue
            upper_cnt = np.sum(window > u1)
            lower_cnt = np.sum(window < l1)
            if upper_cnt >= 4:
                out.append({"index": i, "rule": "Rule 6", "tier": "結構警示",
                            "desc": "連續 5 點中 4 點落在 +1σ 外同側（結構偏移）"})
            if lower_cnt >= 4:
                out.append({"index": i, "rule": "Rule 6", "tier": "結構警示",
                            "desc": "連續 5 點中 4 點落在 -1σ 外同側（結構偏移）"})

    # --- Rule 7：連續 15 點都落在 ±1σ 之內（太穩定）
    if enabled.get("rule7", True):
        for i in range(14, n):
            window = values[i - 14:i + 1]
            if np.any(np.isnan(window)):
                continue
            if np.all((window >= l1) & (window <= u1)):
                out.append({"index": i, "rule": "Rule 7", "tier": "資料存疑",
                            "desc": "連續 15 點落在 ±1σ 內（太穩定-懷疑資料造假或分層錯誤）"})

    # --- Rule 8：連續 8 點都不在 ±1σ 之內（變動太大）
    if enabled.get("rule8", True):
        for i in range(7, n):
            window = values[i - 7:i + 1]
            if np.any(np.isnan(window)):
                continue
            if np.all((window > u1) | (window < l1)):
                out.append({"index": i, "rule": "Rule 8", "tier": "資料存疑",
                            "desc": "連續 8 點都不在 ±1σ 內（變動太大-可能混合兩個母體）"})

    return out


def merge_anomalies(anoms, time_labels):
    df = pd.DataFrame(anoms)
    if df.empty:
        return df
    df["時間點"] = df["index"].map(lambda i: time_labels[i])
    tier_priority = {"特殊原因": 1, "結構警示": 2, "內部警示": 3, "資料存疑": 4}
    def highest_tier(x):
        tiers = list(set(x))
        tiers.sort(key=lambda t: tier_priority.get(t, 99))
        return tiers[0]
    grouped = df.groupby("時間點").agg({
        "rule": lambda x: "、".join(sorted(set(x))),
        "desc": lambda x: "；".join(sorted(set(x))),
        "tier": highest_tier,
        "index": "first",
    }).reset_index().rename(columns={"rule": "觸發規則", "desc": "說明",
                                     "tier": "變異性質"})
    return grouped.sort_values("index").reset_index(drop=True)


def build_official_style_reason(values_all, time_labels, limits, direction,
                                official_threshold, recommended, rec_type,
                                achievement_rate, latest_year, target_year,
                                n_years, is_safety_item=True, is_tcpi=True,
                                custom_tags=None):
    """
    依「中國醫藥大學附設醫院 共通性護理品質監測指標 檢視及修訂記錄」的官方書寫
    格式，產生可直接複製貼上的閾值修訂理由。

    參數：
      latest_year: 資料中最新一年（用於「X年度達閾值」「X年有N%小於均值」）
      target_year: 要套用新閾值的下一年度（用於「故建議N年調整...」）
      n_years:     資料跨越的年度數（用於「參考N年管制圖」）

    範例（用 114+115 資料設 116 年閾值）：
    「115年度達閾值，參考2年管制圖，均值為0.0087，115年有55.6%小於均值，
      考量此指標為病安訪查與醫院評鑑重要項目、為TCPI指標，
      故建議116年閾值調整均值加上1個標準差為≦0.0049持續監測。」
    """
    mean = limits["mean"]
    sd = limits["sd"]
    parts = []

    # 找出最新年度的資料索引（以 time_labels 前綴比對 latest_year）
    latest_mask = np.array([str(lbl).startswith(str(latest_year))
                            for lbl in time_labels])
    latest_vals = values_all[latest_mask] if latest_mask.any() else values_all
    latest_vals_valid = latest_vals[~np.isnan(latest_vals)]
    latest_mean = float(np.nanmean(latest_vals_valid)) if len(latest_vals_valid) else mean

    # 計算最新年度的達成率
    if official_threshold is not None and len(latest_vals_valid) > 0:
        if direction == "lower_better":
            latest_achieve = np.sum(latest_vals_valid <= official_threshold) / \
                             len(latest_vals_valid) * 100
        else:
            latest_achieve = np.sum(latest_vals_valid >= official_threshold) / \
                             len(latest_vals_valid) * 100
    else:
        latest_achieve = achievement_rate

    # (1) 本年度達閾值 / 未達閾值
    if official_threshold is not None and latest_achieve is not None:
        if latest_achieve >= 75:
            parts.append(f"{latest_year}年度達閾值")
        elif latest_achieve >= 50:
            if direction == "lower_better" and latest_mean > official_threshold:
                parts.append(f"{latest_year}年度未達閾值，"
                             f"{latest_year}年平均值({latest_mean:.2f})高於閾值({official_threshold})")
            elif direction == "higher_better" and latest_mean < official_threshold:
                parts.append(f"{latest_year}年度未達閾值，"
                             f"{latest_year}年平均值({latest_mean:.2f})低於閾值({official_threshold})")
            else:
                parts.append(f"{latest_year}年度部分月份未達閾值")
        else:
            parts.append(f"{latest_year}年度未達閾值")

    # (2) 參考 N 年管制圖資訊
    n_valid = int(np.sum(~np.isnan(values_all)))
    if n_years >= 2:
        if direction == "lower_better":
            below_pct = np.sum(latest_vals_valid < mean) / \
                        len(latest_vals_valid) * 100 if len(latest_vals_valid) else 0
            parts.append(f"參考{n_years}年管制圖，均值為{mean:.2f}，"
                         f"{latest_year}年有{below_pct:.1f}%小於均值")
        else:
            above_pct = np.sum(latest_vals_valid > mean) / \
                        len(latest_vals_valid) * 100 if len(latest_vals_valid) else 0
            parts.append(f"參考{n_years}年管制圖，均值為{mean:.2f}，"
                         f"{latest_year}年有{above_pct:.1f}%大於均值")
    elif n_valid >= 6:
        parts.append(f"參考{latest_year}年管制圖均值為{mean:.2f}")

    # (3) 考量重要性
    importance_bits = []
    if is_safety_item:
        importance_bits.append("此指標為病安訪查與醫院評鑑重要項目")
    if is_tcpi:
        importance_bits.append("為TCPI指標")
    if custom_tags:
        importance_bits.extend([t for t in custom_tags if t])
    if importance_bits:
        parts.append("考量" + "、".join(importance_bits))

    # (4) 結論：閾值設定
    op = "≦" if direction == "lower_better" else "≧"
    if rec_type.startswith("改善型（X̄") and sd > 0:
        if direction == "lower_better":
            parts.append(f"故建議{target_year}年閾值調整為均值加上1個標準差"
                         f"{op}{recommended}持續監測")
        else:
            parts.append(f"故建議{target_year}年閾值調整為均值加1個標準差"
                         f"{op}{recommended}持續監測")
    elif "維持" in rec_type:
        if official_threshold is not None:
            parts.append(f"故{target_year}年維持原閾值{op}{official_threshold}持續監測")
        else:
            parts.append(f"故{target_year}年以{op}{recommended}為閾值持續監測")
    elif "暫行" in rec_type:
        parts.append(f"故建議{target_year}年暫以{op}{recommended}為閾值持續監測，"
                     "待累積24個月資料後正式訂定")
    else:
        parts.append(f"故{target_year}年以{op}{recommended}為閾值持續監測")

    return "，".join(parts) + "。"


def smart_recommend_threshold(values_all, values_baseline_only, limits, direction,
                              clip_zero, official_threshold, anom_count, n_points):
    """
    智慧閾值推薦：綜合 SPC 統計、院內原始閾值、達成率、資料穩定性，
    推薦一個「建議採用值」，並給出完整說明。
    回傳 dict: recommended_value, confidence, reasons[list],
               achievement_rate, stability_desc, action_suggestion
    """
    mean = limits["mean"]
    sd = limits["sd"]
    reasons = []

    # 1. 評估資料穩定性
    cv = (sd / mean * 100) if mean > 0 else float("inf")
    if n_points >= 24:
        n_desc = f"✅ 資料充足（{n_points} 個時間點，≥24 建議門檻）"
    elif n_points >= 12:
        n_desc = f"🟡 資料基本足夠（{n_points} 個時間點，建議累積到 24 個更穩定）"
    else:
        n_desc = f"⚠️ 資料不足（{n_points} 個時間點，< 12 個月，統計推論較不穩定）"
    reasons.append(n_desc)

    if cv < 15:
        stab_desc = f"✅ 流程穩定度佳（變異係數 CV={cv:.1f}%，< 15%）"
    elif cv < 30:
        stab_desc = f"🟡 流程變異中等（CV={cv:.1f}%）"
    else:
        stab_desc = f"⚠️ 流程變異較大（CV={cv:.1f}%，>30%，建議先探究變異來源再談閾值）"
    reasons.append(stab_desc)

    # 2. 異常點比例
    anom_rate = anom_count / n_points * 100 if n_points > 0 else 0
    if anom_rate == 0:
        reasons.append("✅ 無 SPC 異常點 → 流程處於統計管制狀態，閾值設定可信度高")
    elif anom_rate <= 10:
        reasons.append(f"🟡 異常點比例 {anom_rate:.1f}% → 流程大致受控，可參考排除後重算的穩健期")
    else:
        reasons.append(f"⚠️ 異常點比例 {anom_rate:.1f}% 偏高 → 應先介入改善，不宜立即設新閾值")

    # 3. 達成率（相對於院內原始閾值）
    achievement_rate = None
    if official_threshold is not None:
        if direction == "lower_better":
            achieved = np.sum(values_all <= official_threshold)
        else:
            achieved = np.sum(values_all >= official_threshold)
        total = np.sum(~np.isnan(values_all))
        achievement_rate = achieved / total * 100 if total else 0
        if achievement_rate >= 90:
            reasons.append(f"🏆 院內閾值達成率 {achievement_rate:.0f}%（{int(achieved)}/{int(total)}）→ "
                           "表現優於現行標準，建議設更**嚴格的改善型閾值**")
        elif achievement_rate >= 70:
            reasons.append(f"🟢 院內閾值達成率 {achievement_rate:.0f}% → "
                           "穩定達標，可維持現行閾值或微調")
        elif achievement_rate >= 50:
            reasons.append(f"🟡 院內閾值達成率 {achievement_rate:.0f}% → "
                           "半數時間點未達標，建議以**維持型閾值**搭配改善計畫")
        else:
            reasons.append(f"🔴 院內閾值達成率僅 {achievement_rate:.0f}% → "
                           "多數時間點未達標，應優先釐清流程問題而非調整閾值")

    # 4. 決定推薦值（核心邏輯）
    if direction == "lower_better":
        conservative = mean          # 維持
        aggressive   = mean - sd     # 改善
        warning      = mean + 2 * sd # 預警上限
        # 若院內閾值比統計 X̄ 還寬鬆（表示實際表現優於標準），建議收緊
        if official_threshold is not None and mean < official_threshold * 0.7:
            recommended = max(aggressive, 0) if clip_zero else aggressive
            rec_type = "改善型（X̄ − 1σ）"
            why = (f"實際 X̄ ({mean:.2f}) 已明顯優於院內閾值 ({official_threshold})，"
                   f"顯示有餘裕設定更挑戰的改善目標 X̄−1σ = {aggressive:.2f}")
            confidence = "高（有統計基礎 + 達成空間）"
        elif official_threshold is not None and mean > official_threshold:
            recommended = min(mean, official_threshold)
            rec_type = "維持型（院內閾值）"
            why = (f"實際 X̄ ({mean:.2f}) 已超過院內閾值 ({official_threshold})，"
                   "表示尚未穩定達標，應維持院內標準並優先改善")
            confidence = "中（需搭配改善計畫）"
        else:
            recommended = mean
            rec_type = "維持型（X̄）"
            why = f"以穩健期 X̄ = {mean:.2f} 作為維持目標，接近院內現行水準"
            confidence = "中-高"
    else:  # higher_better
        conservative = mean
        aggressive   = mean + sd
        warning      = mean - 2 * sd
        if official_threshold is not None and mean > official_threshold * 1.3:
            recommended = aggressive
            rec_type = "改善型（X̄ + 1σ）"
            why = (f"實際 X̄ ({mean:.2f}) 已明顯優於院內閾值 ({official_threshold})，"
                   f"顯示有餘裕設定更挑戰的改善目標 X̄+1σ = {aggressive:.2f}")
            confidence = "高（有統計基礎 + 達成空間）"
        elif official_threshold is not None and mean < official_threshold:
            recommended = max(mean, official_threshold)
            rec_type = "維持型（院內閾值）"
            why = (f"實際 X̄ ({mean:.2f}) 尚未達到院內閾值 ({official_threshold})，"
                   "應維持院內標準並優先改善")
            confidence = "中（需搭配改善計畫）"
        else:
            recommended = mean
            rec_type = "維持型（X̄）"
            why = f"以穩健期 X̄ = {mean:.2f} 作為維持目標"
            confidence = "中-高"

    # 若資料不足，降低信心度並改用保守值
    if n_points < 12:
        recommended = conservative
        rec_type = "暫行值（X̄，資料不足）"
        why = "資料僅 " + str(n_points) + " 個時間點，建議以 X̄ 作為暫行值，待累積到 24 個月再正式訂定"
        confidence = "低（資料不足）"

    if clip_zero and recommended < 0:
        recommended = 0

    # 5. 行動建議
    actions = []
    if anom_rate > 10:
        actions.append("🔍 先進行異常點根本原因分析（RCA），釐清是系統問題或個案事件")
    if cv > 30:
        actions.append("📊 建議先穩定流程、縮小變異後再訂定閾值")
    if achievement_rate is not None and achievement_rate < 50:
        actions.append("🎯 優先推動改善專案，而非調整閾值標準")
    if not actions:
        actions.append("✅ 建議依此閾值進行年度監測，每季檢視一次")
    actions.append("🏥 提交品質委員會／護理部主管會議討論拍板")

    return {
        "recommended_value": round(recommended, 2),
        "rec_type": rec_type,
        "why": why,
        "confidence": confidence,
        "reasons": reasons,
        "achievement_rate": achievement_rate,
        "cv": cv,
        "n_points": n_points,
        "anom_rate": anom_rate,
        "actions": actions,
    }


def build_threshold_recommendation(limits: dict, direction: str, clip_zero: bool,
                                   official_threshold=None):
    mean, sd = limits["mean"], limits["sd"]
    if direction == "lower_better":
        rows = [
            ("現況基準（維持目標）", mean, "穩健期平均值 X̄"),
            ("改善目標（進取）", mean - sd, "X̄ − 1σ，鼓勵優於現況之改善"),
            ("預警門檻（上限）", mean + 2 * sd, "X̄ + 2σ，接近管制上限，啟動檢討"),
        ]
    else:
        rows = [
            ("現況基準（維持目標）", mean, "穩健期平均值 X̄"),
            ("改善目標（進取）", mean + sd, "X̄ + 1σ，鼓勵優於現況之改善"),
            ("預警門檻（下限）", mean - 2 * sd, "X̄ − 2σ，接近管制下限，啟動檢討"),
        ]
    if official_threshold is not None:
        rows.append(("院內／醫策會現行閾值", official_threshold,
                     "Excel 彙整表「閾值」欄之官方值"))
    df = pd.DataFrame(rows, columns=["建議類別", "建議閾值", "推導依據"])
    if clip_zero:
        df["建議閾值"] = df["建議閾值"].clip(lower=0)
    df["建議閾值"] = df["建議閾值"].round(2)
    return df


# ---------------------------------------------------------------
# Sidebar：資料來源
# ---------------------------------------------------------------
with st.sidebar:
    st.header("① 資料來源")
    source = st.radio("選擇資料來源",
                      ["上傳 TCPI / Excel / CSV", "一鍵載入示範資料"], index=0)
    uploaded = None
    if source == "上傳 TCPI / Excel / CSV":
        uploaded = st.file_uploader(
            "支援 .xlsx / .xls / .csv（可**同時上傳多個年度檔案**合併分析）",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
        )
        st.caption("💡 建立年度閾值建議上傳 2 年以上資料（至少 20 個時間點，SPC 統計推估較穩定）")

    st.markdown("---")
    st.header("③ 異常判讀規則")
    st.caption("對應 Nelson Rules (1984) + Western Electric Rules (1956) 的 8 大規則")

    st.markdown("**🔴 特殊原因（最強警訊）**")
    rule1 = st.checkbox("Rule 1：任一點落在 ±3σ 之外", value=True,
                        help="→ 極可能是特殊原因，應立即調查並啟動 RCA/PDCA")

    st.markdown("**🟠 結構警示（流程改變）**")
    rule2 = st.checkbox("Rule 2：連續 9 點落在中心線同一側", value=True,
                        help="→ 代表結構改變（新 SOP、新團隊）")
    rule3 = st.checkbox("Rule 3：連續 6 點以上遞增或遞減", value=True,
                        help="→ 趨勢（惡化或改善）")
    rule4 = st.checkbox("Rule 4：連續 14 點上下交替振盪", value=True,
                        help="→ 週期性，可能兩班別／兩資料來源交替")
    rule6 = st.checkbox("Rule 6：連續 5 點中 4 點落在 1σ 外同側", value=True,
                        help="→ 連串規則之一，觀察結構是否偏移")

    st.markdown("**🟡 內部警示（連串規則）**")
    rule5 = st.checkbox("Rule 5：連續 3 點中 2 點落在 2σ 外同側", value=True,
                        help="→ 內部警示，連 2 期才啟動")

    st.markdown("**⚪ 資料存疑（分層／抽樣問題）**")
    rule7 = st.checkbox("Rule 7：連續 15 點都落在 ±1σ 之內", value=False,
                        help="→ 「太穩定」要懷疑資料造假或分層錯誤")
    rule8 = st.checkbox("Rule 8：連續 8 點都不在 ±1σ 之內", value=False,
                        help="→ 「變動太大」可能混合兩個母體")

    enabled_rules = {
        "rule1": rule1, "rule2": rule2, "rule3": rule3, "rule4": rule4,
        "rule5": rule5, "rule6": rule6, "rule7": rule7, "rule8": rule8,
    }

# ---------------------------------------------------------------
# 讀取 / 判斷格式
# ---------------------------------------------------------------
mode = None          # 'tcpi' or 'long'
tcpi_df = None       # 指標清單（含月份）
official_threshold_val = None
official_direction = None
official_unit = None
df_work = None       # 最終給 SPC 的長表 (_時間_, _指標值_)
selected_group = "（全體）"

tcpi_sources = []   # [(year_label, tcpi_df), ...]  多檔案合併用

if source == "一鍵載入示範資料":
    df_raw = build_sample_data()
    mode = "long"
    st.subheader("📋 原始資料預覽")
    st.dataframe(df_raw.head(20), use_container_width=True, height=240)

elif uploaded:
    if not isinstance(uploaded, list):
        uploaded = [uploaded]

    file_settings = []
    with st.expander(f"📁 已上傳 **{len(uploaded)}** 個檔案（點此可調整工作表／年度）",
                     expanded=False):
        for idx, up in enumerate(uploaded):
            m = re.search(r"(11[0-9]|1[0-9]{3})", up.name)
            default_year = m.group(1) if m else ""
            sheets, default_sheet = [], None
            if not up.name.lower().endswith(".csv"):
                try:
                    xls = pd.ExcelFile(up)
                    sheets = xls.sheet_names
                    default_sheet = next(
                        (s for s in sheets if "彙整" in s), sheets[0])
                except Exception as e:
                    st.error(f"❌ {up.name}：{e}")
                    continue

            short = up.name if len(up.name) <= 28 else up.name[:12] + "…" + up.name[-14:]
            c1, c2, c3 = st.columns([1, 3, 4])
            with c1:
                year_label = st.text_input(
                    "年度", value=default_year, key=f"yr_{idx}",
                    label_visibility="collapsed", placeholder="年度")
            with c2:
                st.markdown(
                    f"<div style='padding-top:6px;font-size:0.88rem;color:#4a5568'>📄 {short}</div>",
                    unsafe_allow_html=True)
            with c3:
                if sheets:
                    sh = st.selectbox(
                        "工作表", sheets,
                        index=sheets.index(default_sheet),
                        key=f"sh_{idx}",
                        label_visibility="collapsed")
                else:
                    sh = None
            file_settings.append((up, year_label, sh))

    # 實際讀取（同時嘗試讀取同檔案內的「彙整」和「每月分子分母」兩個工作表）
    tcpi_raw_data = {}  # {year_label: {"summary": df, "monthly": df_with_numerator_denominator}}
    for up, year_label, sh in file_settings:
        try:
            if up.name.lower().endswith(".csv"):
                df_raw_u = pd.read_csv(up, header=None)
                sheets_in_file = [sh]
            else:
                xls = pd.ExcelFile(up)
                sheets_in_file = xls.sheet_names
                df_raw_u = pd.read_excel(up, sheet_name=sh, header=None)
        except Exception as e:
            st.error(f"讀取 {up.name} 失敗：{e}")
            continue

        # 處理主選的工作表
        is_tcpi, kind, hr = detect_tcpi_format(df_raw_u)
        main_df = None
        if is_tcpi:
            main_df = (load_tcpi_summary(df_raw_u, hr) if kind == "summary"
                       else load_tcpi_monthly(df_raw_u, hr))
            if main_df is not None and not main_df.empty:
                tcpi_sources.append((year_label, main_df, up.name))
                tcpi_raw_data.setdefault(year_label, {})
                tcpi_raw_data[year_label][kind] = main_df
        else:
            mode = "long"
            if up.name.lower().endswith(".csv"):
                up.seek(0)
                df_raw = pd.read_csv(up)
            else:
                df_raw = pd.read_excel(up, sheet_name=sh)
            break

        # 嘗試讀取同檔案內「另一種」工作表（補齊分子/分母或比率）
        if is_tcpi and not up.name.lower().endswith(".csv") and sheets_in_file:
            other_kind = "monthly" if kind == "summary" else "summary"
            for other_sh in sheets_in_file:
                if other_sh == sh:
                    continue
                try:
                    df_other = pd.read_excel(up, sheet_name=other_sh, header=None)
                    is_t_o, k_o, hr_o = detect_tcpi_format(df_other)
                    if is_t_o and k_o == other_kind:
                        other_df = (load_tcpi_summary(df_other, hr_o)
                                    if k_o == "summary"
                                    else load_tcpi_monthly(df_other, hr_o))
                        if other_df is not None and not other_df.empty:
                            tcpi_raw_data[year_label][k_o] = other_df
                        break
                except Exception:
                    continue

    # 一行精簡摘要
    if tcpi_sources:
        mode = "tcpi"
        yrs = "、".join([str(y) for y, _, _ in tcpi_sources])
        n_ind = tcpi_sources[0][1].shape[0]
        st.success(
            f"✅ 已載入 **{len(tcpi_sources)}** 個 TCPI 檔案（年度：**{yrs}**）"
            f"　|　指標數：**{n_ind}**　|　預計合併 **{len(tcpi_sources)*12}** 個月資料"
        )
    elif mode is None:
        st.error("沒有可分析的檔案，請重新上傳。")
        st.stop()

else:
    st.info("👈 請在左側上傳檔案或點選「一鍵載入示範資料」開始使用。")
    st.stop()

# ---------------------------------------------------------------
# ② 欄位對應 / 指標選擇
# ---------------------------------------------------------------
st.markdown("---")
st.header("② 指標選擇與設定")

if mode == "tcpi":
    # 是否有「院區」欄位（共通性品質監測檔案）
    has_area = any("院區" in tdf.columns for _, tdf, _ in tcpi_sources)
    selected_area = None
    if has_area:
        all_areas = []
        for _, tdf, _ in tcpi_sources:
            if "院區" in tdf.columns:
                for a in tdf["院區"].dropna().unique():
                    if a and a != "—" and a not in all_areas:
                        all_areas.append(a)
        if all_areas:
            ac1, ac2 = st.columns([1, 3])
            with ac1:
                selected_area = st.selectbox(
                    "🏥 院區", ["全部"] + all_areas, index=1,
                    help="共通性品質指標通常分院區監測（總院/兒醫）",
                )

    # 取聯集的指標清單（依院區過濾）
    all_indicators = []
    for _, tdf, _ in tcpi_sources:
        tdf_f = tdf
        if selected_area and selected_area != "全部" and "院區" in tdf.columns:
            tdf_f = tdf[tdf["院區"] == selected_area]
        for ind in tdf_f["指標項目"].tolist():
            if ind not in all_indicators:
                all_indicators.append(ind)

    if not all_indicators:
        st.error(f"院區「{selected_area}」下無任何指標。")
        st.stop()

    default_idx = next(
        (i for i, v in enumerate(all_indicators) if "跌倒發生率" in v and "傷害" not in v),
        0
    )
    c1, c2 = st.columns([2, 1])
    with c1:
        selected_indicator = st.selectbox(
            f"選擇要分析的指標（共 {len(all_indicators)} 個，跨年度合併）",
            all_indicators, index=default_idx,
        )
    selected_group = (f"{selected_area}-{selected_indicator}"
                      if selected_area and selected_area != "全部"
                      else selected_indicator)

    # 依年度順序串接 12 個月資料
    time_labels_merge = []
    values_merge = []
    official_threshold_candidates = []

    # 排序 tcpi_sources：按 year_label
    def year_sort_key(item):
        y = item[0]
        try:
            return int(y)
        except Exception:
            return 9999

    for year_label, tdf, fname in sorted(tcpi_sources, key=year_sort_key):
        tdf_f = tdf
        if selected_area and selected_area != "全部" and "院區" in tdf.columns:
            tdf_f = tdf[tdf["院區"] == selected_area]
        matched = tdf_f[tdf_f["指標項目"] == selected_indicator]
        if matched.empty:
            continue
        row = matched.iloc[0]
        month_cols = sorted(
            [c for c in tdf.columns if re.match(r"^\d{1,2}月$", c)],
            key=lambda x: int(x.replace("月", "")),
        )
        month_series = clean_numeric(pd.Series(
            [row[c] for c in month_cols], index=month_cols))

        for mc in month_cols:
            time_labels_merge.append(f"{year_label}-{mc}")
            values_merge.append(month_series[mc])

        if "閾值" in row.index and pd.notna(row.get("閾值")):
            v, d, u = parse_threshold(row["閾值"])
            if v is not None:
                official_threshold_candidates.append((year_label, v, d, u, row["閾值"]))

    # 以最晚年度的閾值為主
    if official_threshold_candidates:
        official_threshold_candidates.sort(
            key=lambda x: int(x[0]) if str(x[0]).isdigit() else 9999, reverse=True)
        y_latest, official_threshold_val, official_direction, official_unit, raw_th = \
            official_threshold_candidates[0]

    with c2:
        if official_threshold_val is not None:
            # 達成率型（閾值為 1 且無單位）→ 顯示 100%
            def _fmt_th(v, raw):
                try:
                    f = float(v)
                    if abs(f - 1.0) < 1e-9 and (not raw or str(raw).strip() == "1"):
                        return "100%"
                    if 0 < f <= 1 and (not raw or str(raw).strip() in ("1", "1.0")):
                        return f"{f*100:.2f}%"
                except Exception:
                    pass
                return str(raw) if raw else str(v)

            all_th_text = "；".join([
                f"{y}: {_fmt_th(v, r)}"
                for y, v, _, _, r in official_threshold_candidates
            ])
            latest_display = _fmt_th(official_threshold_val, raw_th)
            st.markdown(
                f"<div class='info-card'><b>各年度原始閾值：</b><br>{all_th_text}"
                f"<br>採用最新：<b>{latest_display}</b> "
                f"（方向：{'越低越好' if official_direction=='lower_better' else '越高越好' if official_direction=='higher_better' else '未判別'}）"
                "</div>", unsafe_allow_html=True
            )
        else:
            st.markdown("<div class='info-card'>此指標無閾值資訊</div>",
                        unsafe_allow_html=True)

    c3, c4 = st.columns(2)
    with c3:
        default_dir = official_direction if official_direction else "lower_better"
        direction = st.radio(
            "指標方向性",
            ["數值越低越好（發生率/感染率/約束率…）",
             "數值越高越好（完整率/達標率…）"],
            index=0 if default_dir == "lower_better" else 1,
        )
        direction_key = "lower_better" if "越低越好" in direction else "higher_better"
    with c4:
        clip_zero = st.checkbox("LCL < 0 時截斷為 0（比率類建議開啟）", value=True)
        drop_na = st.checkbox("自動略過空值月份（未填報資料）", value=True)

        # 自動判定百分比顯示（不需使用者勾選）：
        #   - 閾值為「1」（如共通性品質達成率閾值）
        #   - 或所有值介於 0~1 之間（純比率形式）
        _vals_check = np.array([v for v in values_merge if pd.notna(v)])
        show_as_percent = False
        if len(_vals_check) > 0:
            if _vals_check.max() <= 1.0 and _vals_check.min() >= 0:
                show_as_percent = True
        if official_threshold_val == 1.0 and official_unit is None:
            show_as_percent = True

        if show_as_percent:
            st.caption("🔢 已自動以百分比顯示（偵測為比率型資料）")

    # 百分比轉換係數
    pct_scale = 100.0 if show_as_percent else 1.0
    pct_suffix = "%" if show_as_percent else ""

    # 將原始值轉為百分比
    values_merge_display = [v * pct_scale if pd.notna(v) else v for v in values_merge]
    # 閾值轉換：只有當原始閾值不是百分比／千分比（如純比率「1」）才需要 ×100
    # 若 Excel 寫「≧90%」，已是百分比格式，不可再乘 100 變成 9000
    if show_as_percent and official_threshold_val is not None:
        if official_unit not in ("%", "‰"):
            official_threshold_val = official_threshold_val * pct_scale
        official_unit = "%"

    df_work = pd.DataFrame({
        "_時間_": time_labels_merge,
        "_指標值_": values_merge_display,
    })
    valid_before = df_work["_指標值_"].notna().sum()
    if drop_na:
        df_work = df_work.dropna(subset=["_指標值_"]).reset_index(drop=True)

    # 偵測季監測指標（有效資料遠少於總月份數時）
    total_slots = len(time_labels_merge)
    is_quarterly = valid_before > 0 and valid_before <= total_slots * 0.5
    freq_note = ""
    # 從資料中讀取監測頻率提示
    try:
        for year_label, tdf, _ in tcpi_sources:
            if "監測頻率" in tdf.columns:
                tdf_f = tdf
                if selected_area and selected_area != "全部" and "院區" in tdf.columns:
                    tdf_f = tdf[tdf["院區"] == selected_area]
                matched = tdf_f[tdf_f["指標項目"] == selected_indicator]
                if not matched.empty:
                    freq_val = str(matched.iloc[0].get("監測頻率", "")).strip()
                    if freq_val and freq_val != "nan":
                        freq_note = f"（院內監測頻率：**{freq_val}**）"
                        break
    except Exception:
        pass

    msg = (f"📊 合併後共 **{len(df_work)}** 個有效時間點"
           f"（跨 {len(tcpi_sources)} 年度）{freq_note}")
    if is_quarterly:
        msg += "　｜　⏱️ 已自動略過無填報資料的月份"
    st.caption(msg)

else:
    # 傳統長格式
    cols = list(df_raw.columns)
    c1, c2, c3 = st.columns(3)
    with c1:
        time_col = st.selectbox("時間週期欄位", cols,
                                index=cols.index("年月") if "年月" in cols else 0)
        group_col = st.selectbox("分群／單位欄位（選填）", ["（不分組）"] + cols,
                                 index=(["（不分組）"] + cols).index("單位")
                                 if "單位" in cols else 0)
    with c2:
        value_mode = st.radio("指標數值來源", ["直接欄位", "分子／分母計算"],
                              index=0 if "比率" in cols else 1)
        if value_mode == "直接欄位":
            value_col = st.selectbox("指標數值欄位", cols,
                                     index=cols.index("比率") if "比率" in cols else 0)
            num_col = den_col = None
            scale = 1
        else:
            value_col = None
            num_col = st.selectbox("分子欄位", cols,
                                   index=cols.index("分子_事件數") if "分子_事件數" in cols else 0)
            den_col = st.selectbox("分母欄位", cols,
                                   index=cols.index("分母_總床日") if "分母_總床日" in cols else 0)
            scale = st.selectbox("比率倍數", [1, 100, 1000, 10000],
                                 index=2, format_func=lambda x: f"×{x}")
    with c3:
        direction = st.radio("指標方向性",
                             ["數值越低越好（例：跌倒率、感染率）",
                              "數值越高越好（例：完整率、達標率）"], index=0)
        direction_key = "lower_better" if "越低越好" in direction else "higher_better"
        clip_zero = st.checkbox("LCL < 0 時截斷為 0", value=True)

    if group_col != "（不分組）":
        groups = sorted(df_raw[group_col].dropna().unique().tolist())
        selected_group = st.selectbox(f"選擇要分析的「{group_col}」", groups)
        df_work_raw = df_raw[df_raw[group_col] == selected_group].copy()
    else:
        selected_group = "（全體）"
        df_work_raw = df_raw.copy()

    if value_mode == "直接欄位":
        df_work_raw["_指標值_"] = clean_numeric(df_work_raw[value_col])
    else:
        n = clean_numeric(df_work_raw[num_col])
        d = clean_numeric(df_work_raw[den_col])
        with np.errstate(divide="ignore", invalid="ignore"):
            df_work_raw["_指標值_"] = np.where(d > 0, n / d * scale, np.nan)

    df_work_raw["_時間_"] = df_work_raw[time_col].astype(str)
    try:
        df_work_raw["_時間排序_"] = pd.to_datetime(df_work_raw["_時間_"], errors="coerce")
        if df_work_raw["_時間排序_"].isna().all():
            df_work_raw["_時間排序_"] = df_work_raw["_時間_"]
    except Exception:
        df_work_raw["_時間排序_"] = df_work_raw["_時間_"]
    df_work_raw = df_work_raw.sort_values("_時間排序_").reset_index(drop=True)

    df_work = df_work_raw[["_時間_", "_指標值_"]].dropna(subset=["_指標值_"]).reset_index(drop=True)

# ---------------------------------------------------------------
# 資料檢查
# ---------------------------------------------------------------
if df_work is None or df_work["_指標值_"].notna().sum() < 3:
    st.error("有效資料點少於 3 筆，無法進行 SPC 分析。請確認檔案或指標選擇。")
    st.stop()

# ---------------------------------------------------------------
# ③-補 排除已知特殊原因點
# ---------------------------------------------------------------
st.markdown("---")
st.header("③ 標記／排除已知特殊原因點（可選）")
time_labels_all = df_work["_時間_"].tolist()
excluded = st.multiselect(
    "勾選要排除於基線計算的時間點",
    time_labels_all,
    help="排除後重新計算穩健基線（X̄、σ、UCL/LCL），但圖面仍會顯示該點。"
)

mask_excluded = df_work["_時間_"].isin(excluded)
values_all = df_work["_指標值_"].to_numpy(dtype=float)
values_baseline = np.where(mask_excluded, np.nan, values_all)
limits = compute_spc(values_baseline[~np.isnan(values_baseline)])

display_lcl = max(0, limits["lcl"]) if clip_zero and limits["lcl"] < 0 else limits["lcl"]
display_l1 = max(0, limits["l1"]) if clip_zero and limits["l1"] < 0 else limits["l1"]
display_l2 = max(0, limits["l2"]) if clip_zero and limits["l2"] < 0 else limits["l2"]

# ---------------------------------------------------------------
# SPC 圖
# ---------------------------------------------------------------
st.markdown("---")
st.header("📈 SPC 管制圖")

info_bits = [
    f"**分析指標：** {selected_group}",
    f"**資料點數：** {int(np.sum(~np.isnan(values_all)))}",
    f"**排除點數：** {int(mask_excluded.sum())}",
]
if official_threshold_val is not None:
    info_bits.append(f"**院內原始閾值：** {official_threshold_val} {official_unit or ''}")
st.markdown("　|　".join(info_bits))

anomalies = detect_rules(values_all, limits, enabled_rules)
anomaly_idx = {a["index"] for a in anomalies}

fig = go.Figure()
x_range = list(range(len(values_all)))
labels = df_work["_時間_"].tolist()

def add_band(y_upper, y_lower, color):
    """繪製 Zone 色帶（背景用，不顯示在圖例以免遮蓋圖面）"""
    fig.add_trace(go.Scatter(
        x=x_range + x_range[::-1],
        y=[y_upper]*len(x_range) + [y_lower]*len(x_range),
        fill="toself", fillcolor=color, line=dict(width=0),
        hoverinfo="skip", showlegend=False,
    ))

add_band(limits["ucl"], limits["u2"], "rgba(229,62,62,0.10)")
add_band(limits["u2"], limits["u1"],  "rgba(237,137,54,0.10)")
add_band(limits["u1"], display_l1,    "rgba(56,161,105,0.08)")
add_band(display_l1, display_l2,      "rgba(237,137,54,0.10)")
add_band(display_l2, display_lcl,     "rgba(229,62,62,0.10)")

# 所有管制線（粗細與顏色加強可辨識度，確保 UCL/LCL 最突出）
line_defs = [
    (limits["mean"], "X̄（中心線）", "solid", "#2b6cb0", 2.8),
    (limits["ucl"],  "UCL (+3σ)",   "solid", "#c53030", 3.0),
    (display_lcl,    "LCL (−3σ)",   "solid", "#c53030", 3.0),
    (limits["u2"],   "+2σ",         "dash",  "#dd6b20", 1.6),
    (display_l2,     "−2σ",         "dash",  "#dd6b20", 1.6),
    (limits["u1"],   "+1σ",         "dot",   "#718096", 1.2),
    (display_l1,     "−1σ",         "dot",   "#718096", 1.2),
]
line_x = [x_range[0], x_range[-1]]  # 只用兩個端點畫線，避免中間產生點
for y, name, dash, color, width in line_defs:
    fig.add_trace(go.Scatter(
        x=line_x, y=[y, y], mode="lines",
        line=dict(color=color, dash=dash, width=width),
        name=f"{name}={y:.2f}", hoverinfo="name",
    ))

# 院內原始閾值
if official_threshold_val is not None:
    fig.add_trace(go.Scatter(
        x=[x_range[0], x_range[-1]],
        y=[official_threshold_val, official_threshold_val], mode="lines",
        line=dict(color="#805ad5", width=2.2, dash="dashdot"),
        name=f"院內閾值={official_threshold_val:.2f}", hoverinfo="name",
    ))

normal_x, normal_y, normal_label = [], [], []
abn_x, abn_y, abn_label = [], [], []
for i, v in enumerate(values_all):
    if np.isnan(v):
        continue
    diff = v - limits["mean"]
    tag = f"<b>{labels[i]}</b><br>數值：{v:.2f}<br>與 X̄ 差：{diff:+.4f}"
    if i in anomaly_idx:
        rules_hit = "；".join(sorted({a["desc"] for a in anomalies if a["index"] == i}))
        tag += f"<br><span style='color:#c53030'>⚠ {rules_hit}</span>"
        abn_x.append(i); abn_y.append(v); abn_label.append(tag)
    else:
        normal_x.append(i); normal_y.append(v); normal_label.append(tag)

fig.add_trace(go.Scatter(
    x=x_range, y=values_all, mode="lines",
    line=dict(color="#2d3748", width=1.6),
    name="指標值趨勢", hoverinfo="skip",
))
fig.add_trace(go.Scatter(
    x=normal_x, y=normal_y, mode="markers",
    marker=dict(size=10, color="#2b6cb0", line=dict(color="white", width=1)),
    name="正常點", hovertext=normal_label, hoverinfo="text",
))
if abn_x:
    fig.add_trace(go.Scatter(
        x=abn_x, y=abn_y, mode="markers",
        marker=dict(size=15, color="#c53030", symbol="x-thin",
                    line=dict(color="#c53030", width=3)),
        name="異常點 ⚠", hovertext=abn_label, hoverinfo="text",
    ))

# Y 軸智慧自動縮放：以資料 + 管制線 + 閾值的整體範圍為基準
# 並將上下限「取整到漂亮的數字」，讓刻度看起來整齊
import math as _math
valid_vals = values_all[~np.isnan(values_all)]
y_min_auto = None
y_max_auto = None
nticks_auto = 8
tick_fmt = ".2f"
is_pct_scale = ('show_as_percent' in dir()) and show_as_percent

def _nice_step(span):
    """根據跨度選一個漂亮的刻度間距（1, 2, 5 的倍數）"""
    if span <= 0:
        return 1
    magnitude = 10 ** _math.floor(_math.log10(span))
    for m in [1, 2, 5, 10]:
        step = m * magnitude
        if span / step <= 8:
            return step
    return magnitude * 10

if len(valid_vals) > 0:
    data_min = float(np.min(valid_vals))
    data_max = float(np.max(valid_vals))
    data_range = data_max - data_min

    # 收集所有必須看到的 y 值：資料、UCL、LCL、院內閾值
    key_points = [data_min, data_max, limits["ucl"], display_lcl]
    if official_threshold_val is not None:
        key_points.append(official_threshold_val)
    key_points = [v for v in key_points if not np.isnan(v) and np.isfinite(v)]

    all_min = min(key_points)
    all_max = max(key_points)
    all_range = all_max - all_min

    if all_range < 1e-9:
        # σ=0 且閾值也等於資料的特殊情況
        center = data_min
        delta = max(abs(center) * 0.001, 0.001 if is_pct_scale else 0.0001)
        y_min_auto = center - delta
        y_max_auto = center + delta
    else:
        pad = all_range * 0.15
        raw_min = all_min - pad
        raw_max = all_max + pad
        if clip_zero and raw_min < 0:
            raw_min = 0

        # 取漂亮的刻度間距
        step = _nice_step((raw_max - raw_min) / 7)
        y_min_auto = _math.floor(raw_min / step) * step
        y_max_auto = _math.ceil(raw_max / step) * step
        if clip_zero and y_min_auto < 0:
            y_min_auto = 0
        # 百分比模式不超過 100%
        if is_pct_scale and y_max_auto > 100:
            y_max_auto = 100

        # 根據 step 決定小數位
        if step >= 1:
            tick_fmt = ".0f"
        elif step >= 0.1:
            tick_fmt = ".1f"
        elif step >= 0.01:
            tick_fmt = ".2f"
        else:
            tick_fmt = ".3f"

fig.update_layout(
    # 長方形比例（A4 剪貼適用，寬約 2.5:1）
    height=380,
    xaxis=dict(
        tickmode="array", tickvals=x_range, ticktext=labels,
        tickangle=-45, title="時間週期",
        title_font=dict(size=12),
        tickfont=dict(size=10),
    ),
    yaxis=dict(
        title="指標值 (%)" if is_pct_scale else "指標值",
        range=[y_min_auto, y_max_auto] if y_min_auto is not None else None,
        ticksuffix="%" if is_pct_scale else "",
        gridcolor="rgba(0,0,0,0.05)",
        tickmode="auto",
        nticks=nticks_auto,
        tickformat=tick_fmt,
        title_font=dict(size=12),
        tickfont=dict(size=10),
    ),
    hovermode="closest",
    # 圖例移到圖外右側（較小字體，省空間）
    legend=dict(
        orientation="v",
        yanchor="top", y=1.0,
        xanchor="left", x=1.02,
        bgcolor="rgba(255,255,255,0.9)",
        bordercolor="#e2e8f0",
        borderwidth=1,
        font=dict(size=9),
        itemwidth=30,
    ),
    margin=dict(l=55, r=180, t=15, b=65),
    plot_bgcolor="white",
)
st.plotly_chart(fig, use_container_width=True)

# 若資料全部相同（σ=0），顯示提示
if len(valid_vals) > 0 and np.max(valid_vals) - np.min(valid_vals) < 1e-6:
    st.info(
        f"ℹ️ **流程完全穩定**：{int(np.sum(~np.isnan(values_all)))} 個資料點全部為 "
        f"{valid_vals[0]:.2f}，變異為 0（σ=0），管制上下限與均值重合，Y 軸已自動放大顯示。"
        "此情況下 SPC 無法偵測異常，閾值建議維持院內原始標準。"
    )

# ---------------------------------------------------------------
# 異常點清單
# ---------------------------------------------------------------
st.markdown("---")

# --- 該指標逐月原始資料（橫式：月份為欄，分子/分母/結果為列） ---
if mode == "tcpi" and tcpi_raw_data:
    with st.expander("🔍 檢視該指標所有月份原始資料（分子 / 分母 / 結果）", expanded=False):

        # 收集每月資料 → month_cols = ["11401", "11402", ..., "11512"]
        month_cols = []
        numerators = {}
        denominators = {}
        results = {}

        for year_label, tdf, _ in sorted(
            tcpi_sources,
            key=lambda x: int(x[0]) if str(x[0]).isdigit() else 9999
        ):
            year_data = tcpi_raw_data.get(year_label, {})
            summary_df_y = year_data.get("summary")
            monthly_df_y = year_data.get("monthly")

            def filter_area(d):
                if d is None:
                    return None
                if selected_area and selected_area != "全部" and "院區" in d.columns:
                    return d[d["院區"] == selected_area]
                return d

            summary_df_y = filter_area(summary_df_y)
            monthly_df_y = filter_area(monthly_df_y)

            row_sum = None
            row_mon = None
            if summary_df_y is not None:
                mm_ = summary_df_y[summary_df_y["指標項目"] == selected_indicator]
                if not mm_.empty:
                    row_sum = mm_.iloc[0]
            if monthly_df_y is not None:
                mm_ = monthly_df_y[monthly_df_y["指標項目"] == selected_indicator]
                if not mm_.empty:
                    row_mon = mm_.iloc[0]

            for mm in range(1, 13):
                col_name = f"{year_label}{mm:02d}"  # 11401、11402...
                month_cols.append(col_name)

                num_v = (row_mon[f"{mm}月分子"] if row_mon is not None
                                                   and f"{mm}月分子" in row_mon.index
                         else None)
                den_v = (row_mon[f"{mm}月分母"] if row_mon is not None
                                                   and f"{mm}月分母" in row_mon.index
                         else None)
                ratio_v = None
                mkey = f"{mm}月"
                if row_sum is not None and mkey in row_sum.index:
                    ratio_v = row_sum[mkey]
                elif row_mon is not None and mkey in row_mon.index:
                    ratio_v = row_mon[mkey]

                numerators[col_name] = (int(num_v) if pd.notna(num_v)
                                        and float(num_v).is_integer() else num_v)
                denominators[col_name] = (int(den_v) if pd.notna(den_v)
                                          and float(den_v).is_integer() else den_v)
                if pd.notna(ratio_v):
                    results[col_name] = round(float(ratio_v) * (100 if show_as_percent else 1), 2)
                else:
                    results[col_name] = None

        # 合計欄位
        num_total = sum(v for v in numerators.values() if pd.notna(v) and isinstance(v, (int, float)))
        den_total = sum(v for v in denominators.values() if pd.notna(v) and isinstance(v, (int, float)))
        result_total = (round(num_total / den_total * (100 if show_as_percent else 1), 2)
                        if den_total else None)

        # 取得分子/分母定義（從彙整表 or 每月表的欄位）
        numerator_name = "分子"
        denominator_name = "分母"
        result_name = f"執行率 ({'%' if show_as_percent else '比率'})"
        for yl, yd in tcpi_raw_data.items():
            for kind_, df_ in yd.items():
                if df_ is not None and "分子定義" in df_.columns:
                    m_ = df_[df_["指標項目"] == selected_indicator]
                    if not m_.empty:
                        nn = m_.iloc[0].get("分子定義")
                        dd = m_.iloc[0].get("分母定義")
                        if pd.notna(nn) and str(nn).strip() not in ("", "-"):
                            numerator_name = str(nn).replace("\n", " ").strip()
                        if pd.notna(dd) and str(dd).strip() not in ("", "-"):
                            denominator_name = str(dd).replace("\n", " ").strip()
                        break
            if numerator_name != "分子":
                break

        # 組橫式表格
        display_row_num = {"年/月": numerator_name}
        display_row_den = {"年/月": denominator_name}
        display_row_res = {"年/月": result_name}
        for c in month_cols:
            display_row_num[c] = (numerators[c] if numerators[c] is not None
                                  and pd.notna(numerators[c]) else "—")
            display_row_den[c] = (denominators[c] if denominators[c] is not None
                                  and pd.notna(denominators[c]) else "—")
            display_row_res[c] = (results[c] if results[c] is not None else "—")

        display_row_num["合計"] = int(num_total) if num_total == int(num_total) else num_total
        display_row_den["合計"] = int(den_total) if den_total == int(den_total) else den_total
        display_row_res["合計"] = result_total if result_total is not None else "—"

        raw_df_h = pd.DataFrame([display_row_num, display_row_den, display_row_res])
        st.dataframe(raw_df_h, use_container_width=True, hide_index=True, height=160)

        # 下載按鈕
        csv_data = raw_df_h.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "⬇️ 下載此指標逐月原始資料（CSV）",
            data=csv_data,
            file_name=f"原始資料_{re.sub(r'[\\\\/:*?\"<>|]+', '_', str(selected_group))[:40]}.csv",
            mime="text/csv",
        )

st.header("🚨 異常點清單")
anom_df = merge_anomalies(anomalies, labels)
if anom_df.empty:
    st.markdown(
        "<div class='ok-card'>✅ <b>本期未偵測到任何 SPC 異常規則觸發。</b>"
        " 流程處於統計穩態（僅存共同原因變異）。</div>",
        unsafe_allow_html=True,
    )
else:
    st.markdown(
        f"<div class='alert-card'>⚠️ <b>共偵測到 {len(anom_df)} 個異常時間點</b>，"
        "建議進行根本原因分析（RCA）。</div>",
        unsafe_allow_html=True,
    )
    anom_df["指標值"] = anom_df["index"].map(lambda i: round(values_all[i], 2))
    anom_df["與 X̄ 差"] = anom_df["index"].map(
        lambda i: round(values_all[i] - limits["mean"], 2))
    show_df = anom_df[["時間點", "指標值", "與 X̄ 差", "變異性質", "觸發規則", "說明"]]
    st.dataframe(show_df, use_container_width=True, hide_index=True)

# --- 3σ 管理決策對照表（固定顯示，教學/對照用）---
with st.expander("📘 3σ 管理決策對照表（看圖→做決定）", expanded=False):
    st.markdown("""
| 管制圖觀察 | 變異性質 | 管理決策 |
|---|---|---|
| 點落在 CL ± 2σ 內 | 🟢 **自然波動** | 維持常規監測，不需特別介入 |
| 點超出 2σ 但未超出 3σ | 🟡 **內部警示** | 內部關注；連續兩期或符合連串規則再啟動 |
| 點突破 ±3σ 行動線 | 🔴 **特殊原因** | **兩週內提報對策，啟動 RCA² ／ PDCA** |
| 改善後觀察 3 個月 | 🔵 **追蹤觀察** | 確認是否回到 CL、是否穩定 |
| 小分母、稀有事件 | ⚪ **樣本不足** | 合併月份再判讀，或改 G 圖 |

---

**🎯 看圖順序**：
① 有沒有超出 ±3σ 的點 → ② 有沒有 9 點在同一側 → ③ 有沒有 6 點連續趨勢 → ④ 兩個反向警訊（太穩／太亂）
    """)

# ---------------------------------------------------------------
# 年度閾值建議
# ---------------------------------------------------------------
st.markdown("---")

# --- 年度閾值建議：僅限業務負責督導使用，預設隱藏 ---
show_threshold_section = st.checkbox(
    "🔐 顯示「年度閾值（Threshold）建議」區塊（僅限業務負責督導使用）",
    value=False,
    help="勾選後會展開年度閾值智慧推薦、院內文件格式理由與備選閾值表。預設關閉，避免管制圖觀看者誤看。",
)

# 先計算（匯出報表需要），但只在勾選時才顯示
n_valid = int(np.sum(~np.isnan(values_all)))
smart = smart_recommend_threshold(
    values_all=values_all,
    values_baseline_only=values_baseline,
    limits=limits,
    direction=direction_key,
    clip_zero=clip_zero,
    official_threshold=official_threshold_val,
    anom_count=0 if anom_df.empty else len(anom_df),
    n_points=n_valid,
)
# 預設值（避免下方未定義，確保「匯出報表」在未勾選閾值建議時也能正常執行）
official_reason = ""
latest_year_input = ""
target_year_input = ""
op_symbol = "≦" if direction_key == "lower_better" else "≧"
unit_suffix = ("%" if ('show_as_percent' in dir() and show_as_percent)
               else (f" {official_unit}" if official_unit and official_unit != "件" else ""))
# 預先建立備選閾值表（匯出報表需要）
thr_df = build_threshold_recommendation(
    limits, direction_key, clip_zero, official_threshold_val)

if show_threshold_section:
    st.header("🎯 ④ 年度閾值（Threshold）建議")

    col_a, col_b, col_c = st.columns(3)
    with col_a:
        st.markdown(f"""<div class='metric-card'>
        <b>穩健期 X̄</b><br>
        <span style='font-size:1.6rem'>{limits['mean']:.2f}</span><br>
        <small>排除 {int(mask_excluded.sum())} 個已知特殊原因點後</small>
        </div>""", unsafe_allow_html=True)
    with col_b:
        st.markdown(f"""<div class='metric-card'>
        <b>標準差 σ</b><br>
        <span style='font-size:1.6rem'>{limits['sd']:.2f}</span>
        </div>""", unsafe_allow_html=True)
    with col_c:
        st.markdown(f"""<div class='metric-card'>
        <b>管制區間</b><br>
        UCL={limits['ucl']:.2f}　LCL={display_lcl:.2f}
        </div>""", unsafe_allow_html=True)

    st.markdown("### 🌟 系統智慧推薦閾值")

    # ---- 官方風格「修訂理由」文字 ----
    with st.container():
        st.markdown("#### 📝 閾值修訂理由（可直接複製至院內檢視及修訂記錄）")

        # 從合併資料自動推算：最新年度與年度數
        all_years_in_data = []
        for lbl in df_work["_時間_"].tolist():
            m_y = re.match(r"^(\d+)", str(lbl))
            if m_y:
                yv = m_y.group(1)
                if yv not in all_years_in_data:
                    all_years_in_data.append(yv)
        latest_year_auto = all_years_in_data[-1] if all_years_in_data else "114"
        try:
            target_year_auto = str(int(latest_year_auto) + 1)
        except Exception:
            target_year_auto = ""

        oc1, oc2, oc3, oc4 = st.columns([1, 1, 2, 2])
        with oc1:
            latest_year_input = st.text_input(
                "資料最新年度", value=latest_year_auto, key="cur_yr",
                help="資料中最新的年度（例：資料跨 114+115 → 填 115）",
            )
        with oc2:
            target_year_input = st.text_input(
                "套用新閾值年度", value=target_year_auto, key="nxt_yr",
                help="即新閾值要套用的年度（例：以 114+115 資料訂定 → 填 116）",
            )
        with oc3:
            importance_tags = st.multiselect(
                "重要性註記（可複選）",
                ["TCPI指標", "病安訪查與醫院評鑑要項",
                 "病安訪查目標四", "病安訪查目標七", "病安訪查目標八",
                 "病人安全目標三", "院內指標系統回報-部門指標",
                 "呼應《健康台灣深耕計畫》核心精神"],
                default=["TCPI指標", "病安訪查與醫院評鑑要項"],
            )
        with oc4:
            custom_notes = st.text_input(
                "補充說明（選填，將加入理由末段）",
                value="",
                placeholder="例：AIC壓傷分級系統即將上線",
            )

        n_years_calc = max(1, len(all_years_in_data))
        is_safety = any("病安" in t or "病人安全" in t for t in importance_tags)
        is_tcpi_item = "TCPI指標" in importance_tags
        other_tags = [t for t in importance_tags if "TCPI" not in t
                      and "病安" not in t and "病人安全" not in t]

        official_reason = build_official_style_reason(
            values_all=values_all,
            time_labels=df_work["_時間_"].tolist(),
            limits=limits,
            direction=direction_key,
            official_threshold=official_threshold_val,
            recommended=smart["recommended_value"],
            rec_type=smart["rec_type"],
            achievement_rate=smart["achievement_rate"],
            latest_year=latest_year_input,
            target_year=target_year_input,
            n_years=n_years_calc,
            is_safety_item=is_safety,
            is_tcpi=is_tcpi_item,
            custom_tags=other_tags + ([custom_notes] if custom_notes else []),
        )

        st.markdown(f"""
    <div style='background:#fffaf0; border: 1px solid #ed8936;
                padding: 16px 20px; border-radius: 8px; margin-bottom: 12px;
                font-size: 1.02rem; line-height: 1.8;'>
    <b>📋 閾值修訂理由（院內文件格式）：</b><br>
    <div style='margin-top: 8px; color: #2d3748;'>
    {official_reason}
    </div>
    </div>
    """, unsafe_allow_html=True)

        # 複製用的 code box（使用 st.code 確保隨更動即時更新）
        st.markdown("**💾 純文字版本（點右上角 📋 複製）**")
        st.code(official_reason, language=None)

    # 推薦值大卡片
    conf_color = {"高": "#2f855a", "中": "#d69e2e", "中-高": "#2f855a",
                  "中（需搭配改善計畫）": "#d69e2e",
                  "高（有統計基礎 + 達成空間）": "#2f855a",
                  "低（資料不足）": "#c53030"}.get(smart["confidence"], "#2b6cb0")

    op_symbol = "≦" if direction_key == "lower_better" else "≧"
    # 達成率模式下強制顯示 %
    if 'show_as_percent' in dir() and show_as_percent:
        unit_suffix = "%"
    else:
        unit_suffix = f" {official_unit}" if official_unit and official_unit != "件" else ""

    st.markdown(f"""
    <div style='background: linear-gradient(135deg, #ebf8ff 0%, #f0fff4 100%);
                border-left: 6px solid {conf_color};
                padding: 20px 24px; border-radius: 10px; margin-bottom: 12px;'>
      <div style='font-size: 0.9rem; color: #4a5568;'>建議年度閾值</div>
      <div style='font-size: 2.6rem; font-weight: 700; color: #2d3748; letter-spacing: 1px;'>
        {op_symbol} {smart['recommended_value']}{unit_suffix}
      </div>
      <div style='font-size: 1rem; color: #4a5568; margin-top: 6px;'>
        📌 類型：<b>{smart['rec_type']}</b>　|
        信心度：<span style='color:{conf_color};font-weight:600'>{smart['confidence']}</span>
      </div>
    </div>
    """, unsafe_allow_html=True)

    # 推導原因
    st.markdown("#### 📖 為什麼是這個數字？")
    st.markdown(f"""
    <div style='background:#f7fafc; padding: 14px 18px; border-radius: 8px;
                border-left: 4px solid #2b6cb0; margin-bottom: 12px;'>
    <b>核心邏輯：</b>{smart['why']}
    </div>
    """, unsafe_allow_html=True)

    # 綜合判斷依據
    st.markdown("#### 🔍 綜合判斷依據")
    for r in smart["reasons"]:
        st.markdown(f"- {r}")

    # 建議行動
    st.markdown("#### 🎯 建議後續行動")
    for a in smart["actions"]:
        st.markdown(f"- {a}")

    # 備選閾值表
    st.markdown("---")
    with st.expander("📋 其他備選閾值（供討論參考）", expanded=False):
        thr_df = build_threshold_recommendation(
            limits, direction_key, clip_zero, official_threshold_val)
        st.dataframe(thr_df, use_container_width=True, hide_index=True)
        st.caption(
            "三組備選閾值的策略差異：\n"
            "- **現況基準（X̄）**：以目前平均表現為目標，適用於流程已穩定、追求維持\n"
            "- **改善目標（±1σ）**：設定有挑戰性的進步目標，適用於有改善空間\n"
            "- **預警門檻（±2σ）**：接近管制界線，超過即啟動 RCA，適用於做早期預警"
        )

    st.info(
        "💡 **臨床安全提醒：** 以上智慧推薦僅為統計推導，實際採用前請搭配院內政策、"
        "醫策會 TCPI 標準、評鑑規範與單位實際情況，由品質委員會或跨專業團隊討論拍板。"
    )

# ---------------------------------------------------------------
# 匯出報表
# ---------------------------------------------------------------
st.markdown("---")
st.header("📥 匯出年度檢討報表")

summary_df = pd.DataFrame([
    {"項目": "分析指標", "數值": str(selected_group)},
    {"項目": "有效資料點", "數值": int(np.sum(~np.isnan(values_all)))},
    {"項目": "排除點數", "數值": int(mask_excluded.sum())},
    {"項目": "指標方向", "數值": "越低越好" if direction_key == "lower_better" else "越高越好"},
    {"項目": "穩健期 X̄", "數值": round(limits["mean"], 2)},
    {"項目": "標準差 σ", "數值": round(limits["sd"], 2)},
    {"項目": "變異係數 CV(%)", "數值": round(smart["cv"], 2)},
    {"項目": "UCL (+3σ)", "數值": round(limits["ucl"], 2)},
    {"項目": "LCL (−3σ)", "數值": round(display_lcl, 2)},
    {"項目": "院內原始閾值",
     "數值": str(official_threshold_val) if official_threshold_val else "—"},
    {"項目": "院內閾值達成率(%)",
     "數值": round(smart["achievement_rate"], 1) if smart["achievement_rate"] is not None else "—"},
    {"項目": "異常點數", "數值": 0 if anom_df.empty else len(anom_df)},
    {"項目": "═══ 智慧推薦 ═══", "數值": ""},
    {"項目": "★ 建議年度閾值", "數值": f"{op_symbol} {smart['recommended_value']}"},
    {"項目": "★ 推薦類型", "數值": smart["rec_type"]},
    {"項目": "★ 信心度", "數值": smart["confidence"]},
    {"項目": "★ 推導核心邏輯", "數值": smart["why"]},
    {"項目": "★ 綜合判斷依據",
     "數值": "\n".join([f"• {r}" for r in smart["reasons"]])},
    {"項目": "★ 建議後續行動",
     "數值": "\n".join([f"• {a}" for a in smart["actions"]])},
    {"項目": "═══ 院內文件格式 ═══", "數值": ""},
    {"項目": "★ 閾值修訂理由（院內格式）", "數值": official_reason},
])

data_out = df_work[["_時間_", "_指標值_"]].rename(
    columns={"_時間_": "時間週期", "_指標值_": "指標值"}).copy()
data_out["是否排除於基線"] = mask_excluded.values
data_out["是否異常點"] = data_out.index.isin(anomaly_idx)

buf = io.BytesIO()
with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
    summary_df.to_excel(writer, sheet_name="分析摘要", index=False)
    data_out.to_excel(writer, sheet_name="原始與標記", index=False)
    (anom_df if not anom_df.empty else
     pd.DataFrame(columns=["時間點", "指標值", "與 X̄ 差", "觸發規則", "說明"])
     ).to_excel(writer, sheet_name="異常點明細", index=False)
    thr_df.to_excel(writer, sheet_name="年度閾值建議", index=False)

fname = re.sub(r"[\\/:*?\"<>|\s]+", "_", str(selected_group))[:50]
st.download_button(
    "⬇️ 下載 Excel 分析報表",
    data=buf.getvalue(),
    file_name=f"SPC_{fname}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

with st.expander("📘 計算邏輯說明"):
    st.markdown("""
- **中心線 X̄**：排除勾選為「已知特殊原因」之時間點後，剩餘資料之算術平均。
- **標準差 σ**：樣本標準差（n−1 分母）。
- **管制上下限**：UCL = X̄ + 3σ　，　LCL = X̄ − 3σ。
- **分區（Zone A/B/C）**：Zone C（±1σ 內）、Zone B（±1σ~±2σ）、Zone A（±2σ~±3σ）。
- **異常判讀規則**：
  - Rule 1：單點超出 ±3σ
  - Rule 2：連續 8 點位於中心線同一側
  - Rule 3：連續 6 點單調上升或下降
  - Rule 4：連續 3 點中有 2 點位於 ±2σ ~ ±3σ 區間（同側）
- **LCL 截斷**：不可為負之指標會將 LCL 顯示截斷於 0。
- **TCPI 檔案自動辨識**：系統識別「指標項目」「分子定義」「分母定義」「閾值」及 1月~12月欄位，
  自動擷取並支援下拉選擇指標。
    """)
