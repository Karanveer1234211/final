
# GUI v6.2 — Daily Cache Override (flat scan), inclusive-by-day filter,
# strict file exclusion (signals/.ok/intraday), no-reindex merge, diagnostics, prob_up_5d.
#
# Author: M365 Copilot for Singh, Karanveer

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import numpy as np
import joblib
import datetime as dt
from pathlib import Path
from typing import List, Dict, Optional, Tuple
import os, io, traceback, tempfile, shutil, subprocess, sys, concurrent.futures, re

# ==================== CONFIG / DEFAULT PATHS ====================

REPORT_WINDOWS = {
    "1D": 1, "5D": 5, "1W": 7, "1M": 30, "3M": 90, "6M": 180, "1Y": 365,
    "2Y": 730, "3Y": 1095, "4Y": 1460, "5Y": 1825,
}
DEFAULT_PANEL_BY_YEAR = r"C:\Users\karanvsi\PyCharmMiscProject\panel_by_year"
DEFAULT_M1CLS = r"C:\Users\karanvsi\PyCharmMiscProject\model_1d_cls_calib.joblib"
DEFAULT_M1REG = ""  # optional
DEFAULT_M3REG = r"C:\Users\karanvsi\PyCharmMiscProject\model_3d_rf.joblib"
DEFAULT_M5REG = r"C:\Users\karanvsi\PyCharmMiscProject\model_5d_rf.joblib"
DEFAULT_BASE_SAVE = r"C:\Users\karanvsi\Predictions\watchlist"
DEFAULT_OOS5_CSV = r"C:\Users\karanvsi\PyCharmMiscProject\oos_preds_5d.csv"
DEFAULT_DAILY_CACHE_DIR = r"C:\Users\karanvsi\Desktop\Pycharm\Cache\cache_daily_new"

PROB_STD_METHOD_DEFAULT = "residual"
PROB_STD_WINDOW_DEFAULT = 252
PROB_STD_MIN_ROWS_DEFAULT = 60

CLS_MARGIN = 0.08  # percent
MIN_CLOSE = 2.0
MIN_AVG20_VOL = 200_000

# ==================== TZ helpers / guards ====================

def ensure_kolkata_tz(series: pd.Series) -> pd.Series:
    ts = pd.to_datetime(series, errors="coerce", utc=True)
    try:
        return ts.dt.tz_convert("Asia/Kolkata")
    except Exception:
        return pd.to_datetime(series, errors="coerce").dt.tz_localize("Asia/Kolkata")

def _ensure_ts_ist(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["timestamp"] = ensure_kolkata_tz(df["timestamp"])
    return df

def _dedupe_columns(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated()]
    return df

# ==================== Features lists ====================

DAILY_BASE_FEATURES = [
    "D_golden_regime","D_ema_stack_20_50_100","D_rsi7","D_rsi14","D_rsi7_gt_rsi14",
    "D_adx14","D_pdi14","D_mdi14","D_ema20_angle_deg",
    "D_daily_trend","D_weekly_trend","D_monthly_trend",
    "D_cpr_pivot","D_cpr_bc","D_cpr_tc","D_cpr_width_pct",
    "D_tmr_cpr_bc","D_tmr_cpr_tc",
    "D_obv","D_obv_slope","D_price_and_obv_rising","D_vpoc","D_weekly_vpoc",
    "D_nr","D_nr_length","D_nr_day",
    "D_sma5","D_sma20","D_sma50","D_sma200",
    "D_atr14","D_atr30","D_atr_ratio_14_30","D_range_to_atr14",
    "D_hh","D_hl","D_lh","D_ll",
    "D_prev_high","D_prev_low","D_prev_close",
    "D_pivot","D_support1","D_resistance1","D_support2","D_resistance2",
    "D_oli","D_inside_day","D_prev_inside_day",
]
LAG_FEATURES = ["D_rsi14_lag1","D_rsi14_lag2","D_adx14_lag1","D_adx14_lag2","D_ema20_angle_deg_lag1","D_ema20_angle_deg_lag2","D_obv_slope_lag1","D_obv_slope_lag2"]
CPR_YDAY = [f"CPR_Yday_{x}" for x in ("Above","Below","Inside","Overlap")]
CPR_TMR  = [f"CPR_Tmr_{x}"  for x in ("Above","Below","Inside","Overlap")]
STRUCT_ONEHOT = ["Struct_uptrend","Struct_downtrend","Struct_range"]
DAYTYPE_ONEHOT = ["DayType_bullish","DayType_bearish","DayType_inside"]

# ==================== File discovery + symbol derivation ====================

_RE_BAD1 = re.compile(r'\)\.replace\("_daily\.csv",.*?\)')
_RE_BAD2 = re.compile(r'\)\.replace\("_daily\.parquet",.*?\)')
_RE_PERDAY = re.compile(r'^(?P<sym>[^_]+)_(?P<date>\d{4}-\d{2}-\d{2}).*$', re.IGNORECASE)
_RE_DAILY  = re.compile(r'^(?P<sym>[^_]+)_daily(?:\.[a-z0-9]+)?$', re.IGNORECASE)

def _strict_file_list(data_dir: str) -> List[Path]:
    """
    Scan folder for daily cache files, exclude intraday/minute, .ok markers, and signals-type files.
    Accepted:
      - *_daily.parquet / *_daily.csv / *_daily.pkl
      - SYMBOL_YYYY-MM-DD.{parquet,csv,pkl}
    """
    root = Path(data_dir)
    cands = list(root.glob("*.parquet")) + list(root.glob("*.csv")) + list(root.glob("*.pkl"))
    out = []
    for p in sorted(cands):
        nm = p.name.lower()
        if nm.endswith(".ok"):          continue
        if "signals" in nm:             continue
        if "5minute" in nm or "minute" in nm or "intraday" in nm:  continue
        if not (_RE_DAILY.match(p.stem) or _RE_PERDAY.match(p.stem)):  continue
        out.append(p)
    return out

def _derive_symbol_name(p: Path) -> str:
    name = _RE_BAD1.sub("", _RE_BAD2.sub("", p.stem))
    m = _RE_DAILY.match(name)
    if m: return m.group("sym")
    m2 = _RE_PERDAY.match(name)
    if m2: return m2.group("sym")
    base = name.split("_")[0].strip()
    if "replace(" in base or ").replace" in base:
        raise ValueError(f"Corrupt symbol derived from '{p.name}' -> '{base}'")
    return base

def _clean_symbol_label(label: str) -> str:
    s = str(label).strip()
    s = _RE_BAD1.sub("", _RE_BAD2.sub("", s))
    return s

# ==================== Load & featureize one file ====================

BASE_KEEP = ["timestamp","open","high","low","close","volume"]
ONEHOTS_SRC = ["D_cpr_vs_yday","D_tmr_cpr_vs_today","D_structure_trend","D_day_type"]

def _cols_needed_for_features() -> List[str]:
    return list(set(BASE_KEEP + DAILY_BASE_FEATURES + LAG_FEATURES + ONEHOTS_SRC))

def load_one(path: Path, usecols: Optional[List[str]] = None) -> pd.DataFrame:
    try:
        if path.suffix.lower() == ".parquet":
            df = pd.read_parquet(path, columns=usecols if usecols else None)
        elif path.suffix.lower() == ".csv":
            _csv_kwargs = {}
            try: _csv_kwargs["engine"] = "pyarrow"
            except Exception: pass
            try:
                df = pd.read_csv(path, parse_dates=["timestamp"], infer_datetime_format=True, usecols=usecols if usecols else None, **_csv_kwargs)
            except ValueError:
                df = pd.read_csv(path, usecols=usecols if usecols else None)
        elif path.suffix.lower() == ".pkl":
            df = pd.read_pickle(path)
            if not isinstance(df, pd.DataFrame):
                df = pd.DataFrame(df)
        else:
            raise RuntimeError(f"Unsupported extension: {path.suffix}")
    except Exception as e:
        raise RuntimeError(f"Load failed: {e}")

    if "timestamp" not in df.columns:
        for alt in ("date","Date","datetime","Datetime"):
            if alt in df.columns:
                df = df.rename(columns={alt: "timestamp"})
                break
    if "timestamp" not in df.columns:
        raise RuntimeError("'timestamp' column missing")

    df["timestamp"] = pd.to_datetime(df["timestamp"], errors="coerce")
    df = _ensure_ts_ist(df)
    df = df.dropna(subset=["timestamp"]).sort_values("timestamp").drop_duplicates(subset=["timestamp"], keep="last").reset_index(drop=True)
    return df

def add_targets(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for h in (1,3,5):
        df[f"ret_{h}d_close_pct"] = (df["close"].shift(-h) / df["close"] - 1) * 100
        hi = df["high"].shift(-1).rolling(h, min_periods=1).max()
        lo = df["low"].shift(-1).rolling(h, min_periods=1).min()
        df[f"mfe_{h}d_pct"] = (hi / df["close"] - 1) * 100
        df[f"mae_{h}d_pct"] = (lo / df["close"] - 1) * 100
    df["ret_1d_sign"] = np.sign(df["ret_1d_close_pct"])
    return df

def add_lags(df: pd.DataFrame, cols: List[str], lags: Tuple[int,int]=(1,2)):
    df = df.copy()
    for c in cols:
        if c in df.columns:
            for L in lags:
                df[f"{c}_lag{L}"] = df[c].shift(L)
    return df

def _unify_categorical(df: pd.DataFrame, base_name: str) -> pd.Series:
    cols = [c for c in df.columns if c == base_name or c.startswith(base_name + "__dup")]
    if not cols:
        return pd.Series(index=df.index, dtype="object")
    s = pd.Series(index=df.index, dtype="object")
    for c in cols:
        sc = df[c].astype("string")
        s = sc.where(sc.notna(), s)
    return s

def featureize(df: pd.DataFrame) -> Tuple[pd.DataFrame, List[str]]:
    df = add_lags(df, ["D_rsi14","D_adx14","D_ema20_angle_deg","D_obv_slope"], lags=(1,2))

    yday_unified = _unify_categorical(df, "D_cpr_vs_yday")
    tmr_unified  = _unify_categorical(df, "D_tmr_cpr_vs_today")

    if yday_unified.notna().any():
        df = df.drop(columns=[c for c in df.columns if c == "D_cpr_vs_yday" or c.startswith("D_cpr_vs_yday__dup")], errors="ignore")
        df["D_cpr_vs_yday_unified"] = pd.Categorical(yday_unified, categories=["Above","Below","Inside","Overlap"])
        dmy = pd.get_dummies(df["D_cpr_vs_yday_unified"], prefix="CPR_Yday")
        for col in CPR_YDAY:
            if col not in dmy.columns: dmy[col] = 0
        df = pd.concat([df, dmy[CPR_YDAY]], axis=1)
    else:
        for col in CPR_YDAY:
            if col not in df.columns: df[col] = 0

    if tmr_unified.notna().any():
        df = df.drop(columns=[c for c in df.columns if c == "D_tmr_cpr_vs_today" or c.startswith("D_tmr_cpr_vs_today__dup")], errors="ignore")
        df["D_tmr_cpr_vs_today_unified"] = pd.Categorical(tmr_unified, categories=["Above","Below","Inside","Overlap"])
        dmt = pd.get_dummies(df["D_tmr_cpr_vs_today_unified"], prefix="CPR_Tmr")
        for col in CPR_TMR:
            if col not in dmt.columns: dmt[col] = 0
        df = pd.concat([df, dmt[CPR_TMR]], axis=1)
    else:
        for col in CPR_TMR:
            if col not in df.columns: df[col] = 0

    if "D_structure_trend" in df.columns:
        dms = pd.get_dummies(df["D_structure_trend"].astype("string"), prefix="Struct")
        for col in STRUCT_ONEHOT:
            if col not in dms.columns: dms[col] = 0
        df = pd.concat([df, dms[STRUCT_ONEHOT]], axis=1)
    else:
        for col in STRUCT_ONEHOT:
            if col not in df.columns: df[col] = 0

    if "D_day_type" in df.columns:
        dmd = pd.get_dummies(df["D_day_type"].astype("string"), prefix="DayType")
        for col in DAYTYPE_ONEHOT:
            if col not in dmd.columns: dmd[col] = 0
        df = pd.concat([df, dmd[DAYTYPE_ONEHOT]], axis=1)
    else:
        for col in DAYTYPE_ONEHOT:
            if col not in df.columns: df[col] = 0

    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.duplicated()]
    feats = DAILY_BASE_FEATURES + LAG_FEATURES + CPR_YDAY + CPR_TMR + STRUCT_ONEHOT + DAYTYPE_ONEHOT
    return df, feats

def score_bias(df: pd.DataFrame) -> pd.DataFrame:
    col = lambda c: df[c] if c in df.columns else pd.Series([np.nan]*len(df))
    golden = col("D_golden_regime").fillna(False).astype(bool)
    ema_stack = col("D_ema_stack_20_50_100").fillna(False).astype(bool)
    rsi14 = pd.to_numeric(col("D_rsi14"), errors="coerce")
    rsi_cross = col("D_rsi7_gt_rsi14").fillna(False).astype(bool)
    adx14 = pd.to_numeric(col("D_adx14"), errors="coerce")
    pdi14 = pd.to_numeric(col("D_pdi14"), errors="coerce")
    mdi14 = pd.to_numeric(col("D_mdi14"), errors="coerce")
    obv_rise = col("D_price_and_obv_rising").fillna(False).astype(bool)
    atr14 = pd.to_numeric(col("D_atr14"), errors="coerce")
    cpr_w = pd.to_numeric(col("D_cpr_width_pct"), errors="coerce")
    vol = pd.to_numeric(df["volume"], errors="coerce")
    avg20 = vol.rolling(20, min_periods=1).mean()
    cpr_above = (df.get("CPR_Yday_Above", 0) == 1)
    cpr_below = (df.get("CPR_Yday_Below", 0) == 1)

    long_score = ((golden*2).astype(float) + (ema_stack*2).astype(float) + (rsi_cross*1).astype(float)
                  + ((rsi14.between(50,70, inclusive="both").fillna(False)).astype(float)*1)
                  + ((((adx14>20)&(pdi14>mdi14)).fillna(False)).astype(float)*1.5)
                  + (obv_rise*1).astype(float) + cpr_above.astype(float)*0.5
                  + (((pd.to_numeric(col("D_daily_trend"), errors="coerce")==1)
                      & (pd.to_numeric(col("D_weekly_trend"), errors="coerce")==1)).fillna(False).astype(float)*0.5))
    short_score = (((~golden)*1).astype(float) + ((~ema_stack)*1).astype(float)
                   + ((rsi14<45).fillna(False).astype(float)*1)
                   + (((adx14>20)&(mdi14>pdi14)).fillna(False).astype(float)*1.5)
                   + cpr_below.astype(float)*0.5
                   + (((pd.to_numeric(col("D_daily_trend"), errors="coerce")==-1)
                       & (pd.to_numeric(col("D_weekly_trend"), errors="coerce")==-1)).fillna(False).astype(float)*0.5))
    atr_pct = (atr14/df["close"]).replace([np.inf,-np.inf],np.nan)*100
    risk_pen = (atr_pct>4).fillna(False).astype(float)*0.5 + (cpr_w>1.0).fillna(False).astype(float)*0.3
    liq_pen  = (avg20<MIN_AVG20_VOL).fillna(False).astype(float)*0.5
    df["long_score"] = long_score - risk_pen - liq_pen
    df["short_score"] = short_score - risk_pen - liq_pen
    return df

def feature_columns_from_panel(panel: pd.DataFrame) -> List[str]:
    cols = list(panel.columns)
    feats = [c for c in cols if (c.startswith("D_") or c.startswith("CPR_Yday_") or c.startswith("CPR_Tmr_")
                                 or c.startswith("Struct_") or c.startswith("DayType_"))]
    return feats

def sanitize_feature_matrix(X: pd.DataFrame) -> pd.DataFrame:
    X = X.copy()
    if X.columns.duplicated().any(): X = X.loc[:, ~X.columns.duplicated()]
    for c in X.columns:
        ser = X[c];  X[c] = ser.iloc[:,0] if isinstance(ser, pd.DataFrame) else ser
        if ser.dtype == bool: X[c] = ser.astype(int)
        elif ser.dtype == object:
            s = ser.astype(str).str.lower()
            uniq = set(s.unique())
            if uniq <= {"true","false","nan"}: X[c] = s.map({"true":1,"false":0}).astype("Int64").fillna(0).astype(int)
            else: X[c] = pd.to_numeric(s, errors="coerce")
        if c.startswith(("CPR_Yday_","CPR_Tmr_","Struct_","DayType_")):
            X[c] = pd.to_numeric(X[c], errors="coerce").fillna(0).astype(int)
    return X

# ==================== Models / Predict hooks ====================

def load_model(path_str: str):
    if not path_str: return None
    p = Path(path_str)
    if not p.exists(): return None
    try: return joblib.load(p)
    except Exception as e:
        print(f"[WARN] Failed to load {p}: {e}"); return None

def predict_prob_1d(model, X_df):
    if model is None: return np.full(len(X_df), np.nan)
    try: return model.predict_proba(X_df)[:, 1]
    except Exception:
        try:
            raw = model.predict(X_df); return 1/(1+np.exp(-np.clip(raw, -10, 10)))
        except Exception: return np.full(len(X_df), np.nan)

def predict_reg(model, X_df):
    if model is None: return np.full(len(X_df), np.nan)
    try:
        it = getattr(model, "best_iteration_", None)
        return model.predict(X_df, num_iteration=it)
    except Exception:
        try: return model.predict(X_df)
        except Exception: return np.full(len(X_df), np.nan)

# ==================== Metrics helpers ====================

def is_percent_units(arr: np.ndarray) -> bool:
    aa = np.abs(arr[np.isfinite(arr)])
    if aa.size == 0: return False
    q95 = np.nanpercentile(aa, 95)
    return (q95 > 5) or (np.nanmedian(aa) > 1)

def scale_series_fraction_to_percent(s: pd.Series, decimals: int = 2) -> pd.Series:
    a = pd.to_numeric(s, errors="coerce").to_numpy()
    if not is_percent_units(a): a = a * 100.0
    return pd.Series(np.round(a, decimals), index=s.index)

def wilson_ci(k: int, n: int, z: float = 1.96):
    if n <= 0: return (np.nan, np.nan)
    phat = k / n; denom = 1 + z**2/n
    center = (phat + z**2/(2*n)) / denom
    margin = z * np.sqrt((phat*(1-phat) + z**2/(4*n)) / n) / denom
    return (center - margin, center + margin)

def _to_fraction(series: pd.Series) -> pd.Series:
    s = pd.to_numeric(series, errors="coerce")
    return s/100.0 if np.nanmedian(np.abs(s)) > 1.0 else s

def _bucket_edges_labels(step=0.10):
    edges = np.linspace(0.0, 1.0, int(1/step)+1)
    labels = [f"{int(edges[i]*100)}–{int(edges[i+1]*100)}" for i in range(len(edges)-1)]
    return edges, labels

def consolidated_bucket_view(df: pd.DataFrame, step: float = 0.10, reg_buffer_pct: float = 1.0) -> pd.DataFrame:
    edges, labels = _bucket_edges_labels(step)
    p1  = pd.to_numeric(df.get("prob_up_1d"), errors="coerce")
    r1f = _to_fraction(df.get("ret_1d_close_pct"))
    b1 = pd.DataFrame({"bucket": pd.cut(p1, bins=edges, labels=labels, include_lowest=True, right=False),
                       "hit_up_1d": (r1f > 0).astype(float)}).dropna(subset=["bucket"])
    g1b = b1.groupby("bucket", dropna=False, observed=False)["hit_up_1d"]
    n1, m1, k1 = g1b.size(), g1b.mean(), (g1b.sum()).astype(int)
    wl1, wh1 = [], []
    for k, n in zip(k1.values, n1.values):
        lo, hi = wilson_ci(int(k), int(n))
        wl1.append(round(lo*100,2) if np.isfinite(lo) else np.nan)
        wh1.append(round(hi*100,2) if np.isfinite(hi) else np.nan)
    g1 = pd.DataFrame({"bucket": n1.index, "n_1d": n1.values.astype(int),
                       "1d_hit_rate_%": (m1.values*100).round(2), "1d_wilson_low": wl1, "1d_wilson_high": wh1})

    p5  = pd.to_numeric(df.get("prob_up_5d"), errors="coerce")
    r5f = _to_fraction(df.get("ret_5d_close_pct"))
    pred5 = pd.to_numeric(df.get("pred_ret_5d_pct"), errors="coerce")
    b5 = pd.DataFrame({"bucket": pd.cut(p5, bins=edges, labels=labels, include_lowest=True, right=False),
                       "hit_up_5d": (r5f > 0).astype(float),
                       "hit_buf_5d": (pred5 >= (r5f*100.0 - float(reg_buffer_pct))).astype(float)}).dropna(subset=["bucket"])
    g5b = b5.groupby("bucket", dropna=False, observed=False)
    n5 = g5b["hit_up_5d"].size(); m5 = g5b["hit_up_5d"].mean(); k5 = (g5b["hit_up_5d"].sum()).astype(int)
    wl5, wh5 = [], []
    for k, n in zip(k5.values, n5.values):
        lo, hi = wilson_ci(int(k), int(n))
        wl5.append(round(lo*100,2) if np.isfinite(lo) else np.nan)
        wh5.append(round(hi*100,2) if np.isfinite(hi) else np.nan)
    g5 = pd.DataFrame({"bucket": n5.index, "n_5d": n5.values.astype(int),
                       "5d_hit_rate_%": (m5.values*100).round(2), "5d_wilson_low": wl5, "5d_wilson_high": wh5,
                       "5d_hit_rate_buf_%": (g5b["hit_buf_5d"].mean().values*100).round(2)})

    r3f = _to_fraction(df.get("ret_3d_close_pct"))
    pred3 = pd.to_numeric(df.get("pred_ret_3d_pct"), errors="coerce")
    b3 = pd.DataFrame({"bucket": pd.cut(p5, bins=edges, labels=labels, include_lowest=True, right=False),
                       "hit_up_3d": (r3f > 0).astype(float),
                       "hit_buf_3d": (pred3 >= (r3f*100.0 - float(reg_buffer_pct))).astype(float)}).dropna(subset=["bucket"])
    g3b = b3.groupby("bucket", dropna=False, observed=False)
    m3 = g3b["hit_up_3d"].mean(); k3 = (g3b["hit_up_3d"].sum()).astype(int); n3 = g3b["hit_up_3d"].size()
    wl3, wh3 = [], []
    for k, n in zip(k3.values, n3.values):
        lo, hi = wilson_ci(int(k), int(n))
        wl3.append(round(lo*100,2) if np.isfinite(lo) else np.nan)
        wh3.append(round(hi*100,2) if np.isfinite(hi) else np.nan)
    g3 = pd.DataFrame({"bucket": n3.index,
                       "3d_hit_rate_%": (m3.values*100).round(2), "3d_wilson_low": wl3, "3d_wilson_high": wh3,
                       "3d_hit_rate_buf_%": (g3b["hit_buf_3d"].mean().values*100).round(2)})

    out = pd.DataFrame({"bucket": pd.Categorical(labels, categories=labels, ordered=True)})
    out = out.merge(g1, on="bucket", how="left").merge(g3, on="bucket", how="left").merge(g5, on="bucket", how="left")
    return out

def _mae_rmse(pred: pd.Series, real: pd.Series) -> Dict[str, float]:
    pred = pd.to_numeric(pred, errors="coerce"); real = pd.to_numeric(real, errors="coerce")
    mask = pred.notna() & real.notna()
    if mask.sum() == 0: return {"rows": 0, "mae": np.nan, "rmse": np.nan}
    e = real.loc[mask].astype(float).values - pred.loc[mask].astype(float).values
    return {"rows": int(mask.sum()), "mae": float(np.mean(np.abs(e))), "rmse": float(np.sqrt(np.mean(e**2)))}

def compute_metrics_1d(df: pd.DataFrame) -> Dict[str, float]:
    try:
        from sklearn.metrics import brier_score_loss, log_loss
    except Exception:
        return {"rows_1d": 0, "brier_1d": np.nan, "logloss_1d": np.nan}
    p = pd.to_numeric(df.get("prob_up_1d"), errors="coerce")
    r1 = pd.to_numeric(df.get("ret_1d_close_pct"), errors="coerce")
    y = pd.Series(np.nan, index=df.index)
    y[(r1 > CLS_MARGIN)] = 1; y[(r1 < -CLS_MARGIN)] = 0
    mask = y.notna() & p.notna()
    if mask.sum() == 0: return {"rows_1d": 0, "brier_1d": np.nan, "logloss_1d": np.nan}
    yv = y.loc[mask].astype(int).values; pv = p.loc[mask].astype(float).values
    try: brier = float(brier_score_loss(yv, pv))
    except Exception: brier = np.nan
    try: logl = float(log_loss(yv, pv))
    except Exception: logl = np.nan
    return {"rows_1d": int(mask.sum()), "brier_1d": brier, "logloss_1d": logl}

def compute_metrics_3d5d(df: pd.DataFrame) -> Dict[str, float]:
    m3 = _mae_rmse(df.get("pred_ret_3d_pct"), df.get("ret_3d_close_pct"))
    m5 = _mae_rmse(df.get("pred_ret_5d_pct"), df.get("ret_5d_close_pct"))
    return {"rows_3d": m3["rows"], "mae_3d_%": m3["mae"], "rmse_3d_%": m3["rmse"],
            "rows_5d": m5["rows"], "mae_5d_%": m5["mae"], "rmse_5d_%": m5["rmse"]}

def save_metrics_summary(df: pd.DataFrame, p_csv: Path, log: Optional[tk.Text] = None) -> Dict[str, float]:
    out = {**compute_metrics_1d(df), **compute_metrics_3d5d(df)}
    try:
        pd.DataFrame([out]).to_csv(p_csv, index=False)
        if log is not None:
            log.configure(state="normal"); log.insert("end", f"[Metrics] Saved: {p_csv.name} — {out}\n"); log.configure(state="disabled")
    except Exception as e:
        if log is not None:
            log.configure(state="normal"); log.insert("end", f"[WARN] Metrics save failed: {e}\n"); log.configure(state="disabled")
    return out

# ==================== prob_up_5d (Gaussian) ====================

def _phi_approx(z: np.ndarray) -> np.ndarray:
    z = np.asarray(z, dtype=float); out = np.empty_like(z, dtype=float)
    pos_inf = np.isposinf(z); neg_inf = np.isneginf(z); out[pos_inf] = 1.0; out[neg_inf] = 0.0
    finite = np.isfinite(z)
    if np.any(finite):
        x = z[finite]; t = 1.0/(1.0+0.2316419*np.abs(x))
        a1,a2,a3,a4,a5 = 0.319381530,-0.356563782,1.781477937,-1.821255978,1.330274429
        poly = ((((a5*t + a4)*t + a3)*t + a2)*t + a1) * t
        nd = (1.0/np.sqrt(2.0*np.pi)) * np.exp(-0.5*x*x)
        approx = 1.0 - nd * poly
        out[finite] = np.where(x >= 0, approx, 1.0 - approx)
    return out

def prob_up_from_gaussian(mean, std):
    mean = np.asarray(mean, dtype=float); std = np.asarray(std, dtype=float)
    z = np.divide(mean, std, out=np.full_like(mean, np.nan, dtype=float), where=(std > 0))
    p = _phi_approx(z); fallback = np.where(mean > 0, 0.75, np.where(mean < 0, 0.25, 0.50))
    p = np.where(np.isfinite(p), p, fallback)
    return np.clip(p, 0.0, 1.0)

def _cross_sectional_std(values: np.ndarray, floor: float = 1e-6) -> float:
    s = float(np.nanstd(values)); return s if np.isfinite(s) and s > floor else 1.0

def _symbol_hist_roll_std(panel: pd.DataFrame, window: int, min_rows: int) -> pd.Series:
    df = panel.sort_values(["symbol","timestamp"])
    grp = df.groupby("symbol", sort=False)
    roll = grp["ret_5d_close_pct"].apply(lambda x: pd.to_numeric(x, errors="coerce").rolling(window, min_periods=min_rows).std())
    df2 = df.copy(); df2["roll_std_5d"] = roll.values
    last = df2.groupby("symbol", as_index=True)["roll_std_5d"].tail(1)
    return last

def _residual_std_5d(panel: pd.DataFrame, oos5_df: pd.DataFrame) -> Dict[str, float]:
    if oos5_df is None or oos5_df.empty: return {}
    idx = oos5_df["panel_idx"].values; pred = pd.to_numeric(oos5_df["oos_pred"], errors="coerce").values
    in_panel = np.isin(idx, panel.index.values); idx = idx[in_panel]; pred = pred[in_panel]
    reals = pd.to_numeric(panel.loc[idx, "ret_5d_close_pct"], errors="coerce").values
    syms = panel.loc[idx, "symbol"].values; resid = reals - pred
    df = pd.DataFrame({"symbol": syms, "resid": resid})
    stds = df.groupby("symbol")["resid"].std().to_dict()
    return {k: float(v) for k, v in stds.items() if np.isfinite(v) and v > 1e-6}

# ==================== Override collection (inclusive-by-day) ====================

def last_ts_by_symbol(panel: pd.DataFrame) -> Dict[str, pd.Timestamp]:
    if panel is None or panel.empty: return {}
    df = panel.copy()
    df["symbol"] = df["symbol"].astype(str).map(_clean_symbol_label)
    df["timestamp"] = ensure_kolkata_tz(pd.to_datetime(df["timestamp"], errors="coerce"))
    df = df.dropna(subset=["timestamp"])
    last = df.sort_values(["symbol","timestamp"]).groupby("symbol")["timestamp"].tail(1)
    return (df.loc[last.index, ["symbol","timestamp"]].set_index("symbol")["timestamp"].to_dict())

def _prepare_inference_rows(path_obj: Path, min_ts_map: Dict[str, pd.Timestamp]) -> Tuple[str, Optional[pd.DataFrame], Optional[Exception]]:
    sym = _derive_symbol_name(path_obj)
    try:
        df = load_one(path_obj, usecols=None)
        df["timestamp"] = ensure_kolkata_tz(df["timestamp"])

        # Inclusive-by-day prefilter (>= normalized base day)
        min_ts_raw = min_ts_map.get(sym, None)
        if min_ts_raw is not None:
            base_day = pd.to_datetime(min_ts_raw).tz_convert("Asia/Kolkata").normalize()
            df = df[df["timestamp"].dt.normalize() >= base_day]

        if df.empty: return sym, None, None

        keepable = set(_cols_needed_for_features())
        cols = [c for c in df.columns if c in keepable]
        base = df[cols].copy()

        base = add_targets(base)
        base, feats = featureize(base)
        base = score_bias(base)
        base["symbol"] = sym

        keep_cols = ["timestamp","symbol","open","high","low","close","volume"] + feats + [
            "ret_1d_close_pct","ret_3d_close_pct","ret_5d_close_pct",
            "long_score","short_score","D_atr14","D_cpr_width_pct"
        ]
        rows = base[[c for c in keep_cols if c in base.columns]].copy()

        # Keep only the latest calendar day per symbol
        ts_norm = ensure_kolkata_tz(rows["timestamp"]).dt.normalize()
        latest_day = ts_norm.max()
        rows = rows[ts_norm == latest_day].copy()

        return sym, rows, None
    except Exception as e:
        return sym, None, e

def collect_inference_latest(daily_cache_dir: Path, min_ts_map: Dict[str, pd.Timestamp], workers: int = 8, log: Optional[tk.Text] = None) -> pd.DataFrame:
    if not daily_cache_dir.exists():
        if log is not None:
            log.configure(state="normal"); log.insert("end", f"[INFO] Daily cache dir not found: {daily_cache_dir}\n"); log.configure(state="disabled")
        return pd.DataFrame()

    paths = _strict_file_list(str(daily_cache_dir))
    if log is not None:
        log.configure(state="normal")
        log.insert("end", f"[Override][Diag] Found {len(paths)} files under {daily_cache_dir}\n")
        for p in paths[:20]: log.insert("end", f"   - {p.name}\n")
        log.configure(state="disabled")

    if len(paths) == 0:
        if log is not None:
            log.configure(state="normal"); log.insert("end", "[INFO] No suitable daily files in cache; override skipped.\n"); log.configure(state="disabled")
        return pd.DataFrame()

    parts: List[pd.DataFrame] = []
    errs = 0

    def _go(pth: Path) -> Tuple[Path, Tuple[str, Optional[pd.DataFrame], Optional[Exception]]]:
        return pth, _prepare_inference_rows(pth, min_ts_map)

    try:
        max_w = max(1, int(workers))
        if max_w > 1:
            with concurrent.futures.ThreadPoolExecutor(max_workers=max_w) as ex:
                for path_obj, result in ex.map(_go, paths):
                    sym, rows, err = result
                    if isinstance(err, Exception):
                        errs += 1
                        if log is not None:
                            log.configure(state="normal"); log.insert("end", f"[WARN] Override ERR ({path_obj.name} → {sym}): {err}\n"); log.configure(state="disabled")
                        continue
                    if rows is None or rows.empty: continue
                    parts.append(rows)
        else:
            for path_obj in paths:
                sym, rows, err = _prepare_inference_rows(path_obj, min_ts_map)
                if isinstance(err, Exception):
                    errs += 1
                    if log is not None:
                        log.configure(state="normal"); log.insert("end", f"[WARN] Override ERR ({path_obj.name} → {sym}): {err}\n"); log.configure(state="disabled")
                    continue
                if rows is None or rows.empty: continue
                parts.append(rows)
    except KeyboardInterrupt:
        raise

    if not parts:
        if log is not None:
            log.configure(state="normal"); log.insert("end", "[INFO] No override rows collected; cache may be older than panel.\n"); log.configure(state="disabled")
        return pd.DataFrame()

    infer = pd.concat(parts, ignore_index=True, sort=False)
    infer = _dedupe_columns(infer)
    infer = infer.sort_values(["symbol","timestamp"]).groupby("symbol", as_index=False).tail(1).reset_index(drop=True)

    if log is not None and not infer.empty:
        by_day = infer["timestamp"].dt.normalize().value_counts().sort_index()
        log.configure(state="normal")
        log.insert("end", f"[Override] Collected {len(infer)} latest rows from cache; errors={errs}\n")
        log.insert("end", "[Override][Diag] Override rows by day:\n")
        for day, cnt in by_day.items(): log.insert("end", f"   {day.date()}: {cnt}\n")
        log.configure(state="disabled")

    return infer

# ==================== No‑reindex merge (column‑intersection) ====================

def merge_panel_with_override(panel: pd.DataFrame, override: pd.DataFrame, log: Optional[tk.Text] = None) -> pd.DataFrame:
    """Symbol-wise safe merge without column reindexing."""
    if override is None or override.empty: return panel

    panel = _dedupe_columns(panel.reset_index(drop=True))
    override = _dedupe_columns(override.reset_index(drop=True))

    # operate on intersection (preserve panel order)
    panel_cols = list(panel.columns)
    common_cols = [c for c in panel_cols if c in override.columns]

    base_last = (panel.sort_values(["symbol","timestamp"])
                      .groupby("symbol", as_index=False).tail(1)[common_cols].reset_index(drop=True))
    over_last = (override.sort_values(["symbol","timestamp"])
                       .groupby("symbol", as_index=False).tail(1)[common_cols].reset_index(drop=True))

    merged_tails_common = (pd.concat([base_last, over_last], ignore_index=True, sort=False)
                             .sort_values(["symbol","timestamp"])
                             .groupby("symbol", as_index=False).tail(1).reset_index(drop=True))

    # panel minus tails via slicing
    panel_no_tail_parts = []
    for sym, g in panel.sort_values(["symbol","timestamp"]).groupby("symbol", sort=False):
        if len(g) > 1: panel_no_tail_parts.append(g.iloc[:-1].copy())
    panel_no_tail = pd.concat(panel_no_tail_parts, ignore_index=True, sort=False) if panel_no_tail_parts else pd.DataFrame(columns=panel.columns)

    # Re-expand merged tails to full panel schema
    merged_tails_full = merged_tails_common.reindex(columns=panel.columns)

    out = pd.concat([panel_no_tail, merged_tails_full], ignore_index=True, sort=False)
    out = out.sort_values(["symbol","timestamp"]).reset_index(drop=True)

    if log is not None:
        base_map = base_last.set_index("symbol")["timestamp"].to_dict()
        over_map = over_last.set_index("symbol")["timestamp"].to_dict()
        log.configure(state="normal")
        log.insert("end", "[Watchlist] Chosen timestamp per symbol (panel vs override):\n")
        for _, r in merged_tails_common.sort_values("symbol").iterrows():
            sym = r["symbol"]; ts = r["timestamp"]
            src = "override" if (sym in over_map and (sym not in base_map or over_map[sym] >= base_map[sym])) else "panel"
            log.insert("end", f"  {sym}: {ts} via {src}\n")
        log.configure(state="disabled")

    return out

# ==================== Predictions (rows) ====================

def build_day_predictions(panel_sorted: pd.DataFrame, feats: List[str], models: Dict[str, object], day_ts: pd.Timestamp) -> pd.DataFrame:
    mask = panel_sorted["timestamp"].dt.date == day_ts.date()
    day_df = panel_sorted.loc[mask].copy()
    if day_df.empty: day_df = panel_sorted.groupby("symbol", as_index=False).tail(1).copy()

    X = sanitize_feature_matrix(day_df[feats].copy())
    prob_up_1d = predict_prob_1d(models.get('m1_cls'), X)
    pred_ret_1d = predict_reg(models.get('m1_reg'), X)
    pred_ret_3d = predict_reg(models.get('m3_reg'), X)
    pred_ret_5d = predict_reg(models.get('m5_reg'), X)

    out = day_df[["symbol","timestamp","close","volume","avg20_vol","D_atr14","D_cpr_width_pct","long_score","short_score"]].copy()
    out["bias"] = np.where(out["long_score"] >= out["short_score"], "LONG", "SHORT")
    out["prob_up_1d"] = prob_up_1d
    out["pred_ret_1d_pct"] = pd.to_numeric(pred_ret_1d, errors="coerce")
    out["pred_ret_3d_pct"] = pd.to_numeric(pred_ret_3d, errors="coerce")
    out["pred_ret_5d_pct"] = pd.to_numeric(pred_ret_5d, errors="coerce")
    for rc in ["ret_1d_close_pct","ret_3d_close_pct","ret_5d_close_pct"]:
        out[rc] = pd.to_numeric(day_df.get(rc), errors="coerce")

    out = out[(pd.to_numeric(out["close"], errors="coerce") >= MIN_CLOSE) &
              (pd.to_numeric(out["avg20_vol"], errors="coerce") >= MIN_AVG20_VOL)]
    return out

def build_backtest_range(panel_sorted: pd.DataFrame, feats: List[str], models: Dict[str, object], start_date: dt.date, end_date: dt.date) -> pd.DataFrame:
    rows = []
    cur = start_date
    while cur <= end_date:
        day_ts = pd.Timestamp(cur)
        out = build_day_predictions(panel_sorted, feats, models, day_ts)
        out = out.loc[out["timestamp"].dt.date == cur].copy()
        if not out.empty: rows.append(out)
        cur += dt.timedelta(days=1)
    if not rows: return pd.DataFrame()

    df = pd.concat(rows, ignore_index=True)
    order = ["symbol","timestamp","close","avg20_vol","D_atr14","D_cpr_width_pct","long_score","short_score","bias",
             "prob_up_1d","pred_ret_1d_pct","pred_ret_3d_pct","ret_3d_close_pct",
             "pred_ret_5d_pct","ret_5d_close_pct","ret_1d_close_pct","volume"]
    for c in order:  df[c] = df.get(c, np.nan)
    df = df[order].sort_values(["timestamp","prob_up_1d"], ascending=[True, False]).reset_index(drop=True)
    return df

# ==================== Save / UI helpers ====================

def _atomic_write_bytes(data: bytes, dst: Path):
    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=str(dst.parent), delete=False) as tmp:
        tmp.write(data); tmp.flush(); os.fsync(tmp.fileno()); tmp_name = tmp.name
    shutil.move(tmp_name, str(dst))

def _verify_nonempty(p: Path) -> bool:
    try: return p.exists() and p.stat().st_size > 0
    except Exception: return False

def save_df(df: pd.DataFrame, p_csv: Path, p_xlsx: Optional[Path] = None, log: Optional[tk.Text] = None):
    try:
        buf = io.StringIO(); df.to_csv(buf, index=False)
        _atomic_write_bytes(buf.getvalue().encode("utf-8-sig"), p_csv)
        if not _verify_nonempty(p_csv): raise IOError("CSV empty after write.")
    except Exception as e:
        err_file = p_csv.parent / "save_error.txt"
        try: _atomic_write_bytes((f"CSV save failed: {e}\n{traceback.format_exc()}").encode("utf-8"), err_file)
        except Exception: pass
        if log is not None:
            log.configure(state="normal"); log.insert("end", f"[WARN] CSV save failed; see: {err_file}\n"); log.configure(state="disabled")

    if p_xlsx is not None:
        try:
            df.to_excel(p_xlsx, index=False, engine="openpyxl")
            if not _verify_nonempty(p_xlsx): raise IOError("XLSX empty after write.")
        except Exception as e:
            err_file = p_csv.parent / "save_error.txt"
            try: _atomic_write_bytes((f"XLSX save failed: {e}\n{traceback.format_exc()}").encode("utf-8"), err_file)
            except Exception: pass
            if log is not None:
                log.configure(state="normal"); log.insert("end", f"[WARN] XLSX save failed; see: {err_file}\n"); log.configure(state="disabled")

def open_in_explorer(p: Path):
    try:
        if sys.platform.startswith("win"):
            subprocess.run(["explorer", str(p.resolve())], check=False)
    except Exception:
        pass

def color_tag_for_prob(prob: float) -> str:
    if not np.isfinite(prob): return "tag_na"
    if prob >= 0.70: return "tag_high"
    if prob >= 0.60: return "tag_mid"
    return "tag_low"

def show_table(parent: tk.Toplevel, df: pd.DataFrame, title: str):
    win = tk.Toplevel(parent); win.title(title)
    frame = ttk.Frame(win); frame.pack(fill="both", expand=True)
    cols = list(df.columns) if not df.empty else (list(df.columns) or ["info"])
    tv = ttk.Treeview(frame, columns=cols, show="headings", height=20)
    for c in cols:
        tv.heading(c, text=c); tv.column(c, width=max(92, int(9.8*len(c))))
    tv.pack(fill="both", expand=True)
    tv.tag_configure("tag_high", background="#ccffcc")
    tv.tag_configure("tag_mid", background="#ffffcc")
    tv.tag_configure("tag_low", background="#ffcccc")
    tv.tag_configure("tag_na", background="#eeeeee")
    if df.empty:
        tv.insert("", "end", values=["No rows"], tags=("tag_na",))
    else:
        for _, r in df.iterrows():
            prob = r.get("prob_up_1d", np.nan)
            tag = color_tag_for_prob(float(prob)) if pd.notna(prob) else "tag_na"
            values = [r.get(c, "") for c in cols]
            tv.insert("", "end", values=values, tags=(tag,))
    btns = ttk.Frame(win); btns.pack(fill="x", pady=8)
    ttk.Button(btns, text="Close", command=win.destroy).pack(side="right", padx=6)
    return win

# ==================== GUI App ====================

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Daily Metrics (GUI v6.2, NSE‑aware)")
        self.geometry("1480x1200"); self.resizable(True, True)

        menubar = tk.Menu(self); filemenu = tk.Menu(menubar, tearoff=0)
        filemenu.add_command(label="Run", accelerator="Ctrl+R", command=self.run)
        filemenu.add_separator(); filemenu.add_command(label="Exit", accelerator="Ctrl+Q", command=self.destroy)
        menubar.add_cascade(label="File", menu=filemenu); self.config(menu=menubar)
        self.bind_all("<Control-r>", lambda e: self.run()); self.bind_all("<Control-q>", lambda e: self.destroy())

        header = ttk.Frame(self, padding=8); header.pack(fill="x")
        ttk.Button(header, text="Run", command=self.run).pack(side="left", padx=(0,8))
        ttk.Button(header, text="Exit", command=self.destroy).pack(side="left")

        frm = ttk.Frame(self, padding=12); frm.pack(fill=tk.BOTH, expand=True)

        self.save_base_dir_var = tk.StringVar(value=DEFAULT_BASE_SAVE)
        ttk.Label(frm, text="Base save folder:").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.save_base_dir_var, width=64).grid(row=0, column=1, sticky="we", columnspan=2)
        ttk.Button(frm, text="Browse", command=self.choose_save_dir).grid(row=0, column=3, padx=6)

        self.mode_var = tk.StringVar(value="backtest")
        ttk.Label(frm, text="Run mode:").grid(row=1, column=0, sticky="w")
        ttk.Radiobutton(frm, text="Back‑test", variable=self.mode_var, value="backtest").grid(row=1, column=1, sticky="w")
        ttk.Radiobutton(frm, text="New Watchlist", variable=self.mode_var, value="new_watchlist").grid(row=1, column=2, sticky="w")
        ttk.Radiobutton(frm, text="On‑Demand Report", variable=self.mode_var, value="on_demand").grid(row=1, column=3, sticky="w")

        self.panel_dir_var = tk.StringVar(value=DEFAULT_PANEL_BY_YEAR)
        self.m1cls_var = tk.StringVar(value=DEFAULT_M1CLS)
        self.m1reg_var = tk.StringVar(value=DEFAULT_M1REG)
        self.m3reg_var = tk.StringVar(value=DEFAULT_M3REG)
        self.m5reg_var = tk.StringVar(value=DEFAULT_M5REG)

        ttk.Label(frm, text="Panel directory (parquet by year):").grid(row=2, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.panel_dir_var, width=64).grid(row=2, column=1, sticky="we", columnspan=2)
        ttk.Button(frm, text="Browse", command=self.choose_panel_dir).grid(row=2, column=3, padx=6)

        ttk.Label(frm, text="1D Classifier joblib:").grid(row=3, column=0, sticky="w", pady=(8,0))
        ttk.Entry(frm, textvariable=self.m1cls_var, width=64).grid(row=3, column=1, sticky="we", pady=(8,0), columnspan=2)
        ttk.Button(frm, text="Browse", command=lambda: self.pick_model(self.m1cls_var)).grid(row=3, column=3, padx=6, pady=(8,0))

        ttk.Label(frm, text="1D Regressor joblib (optional):").grid(row=4, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.m1reg_var, width=64).grid(row=4, column=1, sticky="we", columnspan=2)
        ttk.Button(frm, text="Browse", command=lambda: self.pick_model(self.m1reg_var)).grid(row=4, column=3, padx=6)

        ttk.Label(frm, text="3D Regressor joblib:").grid(row=5, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.m3reg_var, width=64).grid(row=5, column=1, sticky="we", columnspan=2)
        ttk.Button(frm, text="Browse", command=lambda: self.pick_model(self.m3reg_var)).grid(row=5, column=3, padx=6)

        ttk.Label(frm, text="5D Regressor joblib:").grid(row=6, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.m5reg_var, width=64).grid(row=6, column=1, sticky="we", columnspan=2)
        ttk.Button(frm, text="Browse", command=lambda: self.pick_model(self.m5reg_var)).grid(row=6, column=3, padx=6)

        self.start_date_var = tk.StringVar()
        self.end_date_var = tk.StringVar()
        self.upcoming_date_var = tk.StringVar()
        ttk.Label(frm, text="Start (YYYY‑MM‑DD):").grid(row=7, column=0, sticky="w", pady=(8,0))
        ttk.Entry(frm, textvariable=self.start_date_var, width=18).grid(row=7, column=1, sticky="w", pady=(8,0))
        ttk.Label(frm, text="End (YYYY‑MM‑DD):").grid(row=7, column=2, sticky="e", pady=(8,0))
        ttk.Entry(frm, textvariable=self.end_date_var, width=18).grid(row=7, column=3, sticky="w", pady=(8,0))
        ttk.Label(frm, text="Upcoming date [New Watchlist]:").grid(row=8, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.upcoming_date_var, width=18).grid(row=8, column=1, sticky="w")

        self.override_cache_var = tk.BooleanVar(value=True)
        self.daily_cache_dir_var = tk.StringVar(value=DEFAULT_DAILY_CACHE_DIR)
        ttk.Checkbutton(frm, text="Use Daily Cache Override (freshest features)", variable=self.override_cache_var).grid(row=9, column=0, sticky="w", pady=(8,0))
        ttk.Entry(frm, textvariable=self.daily_cache_dir_var, width=64).grid(row=9, column=1, sticky="we", pady=(8,0), columnspan=2)
        ttk.Button(frm, text="Browse", command=self.choose_cache_dir).grid(row=9, column=3, padx=6, pady=(8,0))

        self.status = tk.Text(frm, height=18, width=160); self.status.grid(row=10, column=0, columnspan=4, sticky="we")
        self.status.configure(state="disabled")

        self._panel = None; self._feats = None; self._models = None

    def log(self, msg: str):
        self.status.configure(state="normal"); self.status.insert("end", msg + "\n"); self.status.see("end"); self.status.configure(state="disabled"); self.update_idletasks()

    def choose_save_dir(self):
        d = filedialog.askdirectory(title="Select base save folder");  self.save_base_dir_var.set(d or self.save_base_dir_var.get())

    def choose_panel_dir(self):
        d = filedialog.askdirectory(title="Select panel directory");   self.panel_dir_var.set(d or self.panel_dir_var.get())

    def choose_cache_dir(self):
        d = filedialog.askdirectory(title="Select daily cache directory"); self.daily_cache_dir_var.set(d or self.daily_cache_dir_var.get())

    def pick_model(self, var):
        f = filedialog.askopenfilename(title="Select model", filetypes=[("Model files","*.joblib;*.pkl"), ("All","*.*")]);  var.set(f or var.get())

    def run(self):
        try:
            panel_dir = Path(self.panel_dir_var.get().strip())
            if not panel_dir.exists():
                messagebox.showerror("Error", "Panel directory does not exist."); return
            base_dir = Path(self.save_base_dir_var.get().strip()); base_dir.mkdir(parents=True, exist_ok=True)

            self.log(f"Loading panel from: {panel_dir}")
            panel = self.read_panel_from_dir(panel_dir)
            panel = panel.reset_index(drop=True); panel = _dedupe_columns(panel)

            if "avg20_vol" not in panel.columns:
                panel["avg20_vol"] = panel.groupby("symbol")["volume"].transform(lambda s: s.rolling(20, min_periods=1).mean())

            models = {'m1_cls': load_model(self.m1cls_var.get().strip()),
                      'm1_reg': load_model(self.m1reg_var.get().strip()),
                      'm3_reg': load_model(self.m3reg_var.get().strip()),
                      'm5_reg': load_model(self.m5reg_var.get().strip())}
            for k, v in models.items(): self.log(f"{k}: {'OK' if v is not None else 'MISSING'}")

            feats = feature_columns_from_panel(panel)
            panel_sorted = panel.sort_values(["symbol","timestamp"]).copy()

            if self.override_cache_var.get():
                try:
                    min_ts_map = last_ts_by_symbol(panel_sorted)
                    cache_dir = Path(self.daily_cache_dir_var.get().strip())
                    self.log(f"[Override] Collecting latest engineered rows from cache: {cache_dir}")
                    infer_latest = collect_inference_latest(cache_dir, min_ts_map, workers=max(1, os.cpu_count() or 8), log=self.status)

                    if not infer_latest.empty:
                        avg20_map = panel_sorted.sort_values(["symbol","timestamp"]).groupby("symbol")["volume"].apply(lambda s: s.tail(20).mean())
                        infer_latest["avg20_vol"] = infer_latest["symbol"].map(avg20_map).fillna(infer_latest.get("volume", np.nan))
                        panel_sorted = merge_panel_with_override(panel_sorted, infer_latest, log=self.status)
                    else:
                        self.log("[Override] No override rows; using panel tail.")
                except Exception as e:
                    self.log(f"[WARN] Cache override failed: {e}\nFalling back to panel tail.")
            else:
                self.log("[Override] Disabled by user; using panel only.")

            panel_sorted = panel_sorted.reset_index(drop=True)

            self._panel = panel_sorted; self._feats = feats; self._models = models

            mode = self.mode_var.get()
            if mode == "on_demand":
                self.open_on_demand(panel_sorted, feats, models, base_dir); return

            start = pd.to_datetime(self.start_date_var.get().strip()).date() if self.start_date_var.get().strip() else None
            end   = pd.to_datetime(self.end_date_var.get().strip()).date() if self.end_date_var.get().strip() else None

            if mode == "backtest":
                if not start or not end or start > end:
                    messagebox.showerror("Error", "Provide valid Start and End dates for back‑test."); return
                self.log(f"Back‑test range: {start} .. {end}")
                df = build_backtest_range(panel_sorted, feats, models, start, end)
                if df.empty: messagebox.showwarning("Empty", "No rows produced for the given range."); return
                df_disp = df.copy()
                for c in ["ret_3d_close_pct","ret_5d_close_pct","ret_1d_close_pct"]:
                    if c in df_disp.columns: df_disp[c] = scale_series_fraction_to_percent(df_disp[c])
                ts = dt.datetime.now().strftime("%H%M%S"); sub = base_dir / f"{start}_{end}_{ts}"; sub.mkdir(parents=True, exist_ok=True)
                save_df(df_disp, sub / "backtest_rows.csv", None, self.status)
                cons = consolidated_bucket_view(df, step=0.10, reg_buffer_pct=1.0)
                save_df(cons, sub / "consolidated_bucket_view.csv", None, self.status)
                save_df(cons, sub / "metrics_by_bucket.csv", None, self.status)
                save_metrics_summary(df, sub / "metrics_summary.csv", self.status)
                w1 = show_table(self, df_disp, f"backtest_rows_{start}_{end}"); w1.lift(); w1.focus_force(); w1.attributes("-topmost", True); w1.after(300, lambda: w1.attributes("-topmost", False))
                w2 = show_table(self, cons, "Consolidated_bucket_view (with 95% CIs)"); w2.lift(); w2.focus_force(); w2.attributes("-topmost", True); w2.after(300, lambda: w2.attributes("-topmost", False))
                open_in_explorer(sub); return

            if mode == "new_watchlist":
                panel_last_ts = pd.to_datetime(panel_sorted["timestamp"]).max().normalize()
                upcoming_input = self.upcoming_date_var.get().strip()
                nextday = pd.to_datetime(upcoming_input).normalize() if upcoming_input else (panel_last_ts + pd.Timedelta(days=1))
                self.log(f"New Watchlist for: {nextday.date()}")

                out = build_day_predictions(panel_sorted, feats, models, nextday)
                if out.empty: messagebox.showwarning("Empty", "No rows for latest day."); return

                # pred_std_5d + prob_up_5d
                try:
                    method = PROB_STD_METHOD_DEFAULT.lower(); win_days = PROB_STD_WINDOW_DEFAULT; min_rows = PROB_STD_MIN_ROWS_DEFAULT
                    residual_map = {}
                    pth = Path(DEFAULT_OOS5_CSV)
                    if method == "residual" and pth.exists():
                        try:
                            oos5_df = pd.read_csv(pth); residual_map = _residual_std_5d(panel_sorted, oos5_df)
                            self.log(f"[Std] residual map built for {len(residual_map)} symbols.")
                        except Exception as e:
                            self.log(f"[WARN] residual std failed: {e}")
                    std5 = out["symbol"].map(residual_map).astype(float).values if residual_map else np.full(len(out), np.nan, dtype=float)

                    need_fallback = (np.isnan(std5).mean() > 0.5)
                    if need_fallback:
                        try:
                            sym_hist = _symbol_hist_roll_std(panel_sorted, window=win_days, min_rows=min_rows)
                            std_map2 = sym_hist.to_dict()
                            sh = out["symbol"].map(std_map2).astype(float).values
                            std5 = np.where(np.isfinite(std5), std5, sh)
                            self.log("[Std] symbol_hist fallback applied.")
                        except Exception as e:
                            self.log(f"[WARN] symbol_hist std failed: {e}")

                    need_cross = (np.isnan(std5).mean() > 0.5)
                    if need_cross:
                        cs = _cross_sectional_std(pd.to_numeric(out["pred_ret_5d_pct"], errors="coerce").values)
                        std5 = np.where(np.isfinite(std5), std5, cs)
                        self.log("[Std] cross-sectional fallback applied.")

                    out["pred_std_5d"] = std5
                    out["prob_up_5d"] = prob_up_from_gaussian(out["pred_ret_5d_pct"].values, out["pred_std_5d"].values)
                except Exception as e:
                    self.log(f"[WARN] prob_up_5d computation failed: {e}")
                    out["pred_std_5d"] = np.nan; out["prob_up_5d"] = np.nan

                out_disp = out.copy()
                for c in ["ret_3d_close_pct","ret_5d_close_pct","ret_1d_close_pct"]:
                    if c in out_disp.columns: out_disp[c] = scale_series_fraction_to_percent(out_disp[c])

                order = ["symbol","timestamp","close","avg20_vol","D_atr14","D_cpr_width_pct","long_score","short_score","bias",
                         "prob_up_1d","pred_ret_1d_pct","pred_ret_3d_pct","ret_3d_close_pct",
                         "pred_ret_5d_pct","pred_std_5d","prob_up_5d","ret_5d_close_pct","ret_1d_close_pct","volume"]
                for c in order: out_disp[c] = out_disp.get(c, np.nan)
                out_disp = out_disp[order].sort_values(["prob_up_1d","pred_ret_5d_pct"], ascending=[False, False]).reset_index(drop=True)

                ts = dt.datetime.now().strftime("%H%M%S")
                sub = base_dir / f"{nextday.date()}_{ts}"; sub.mkdir(parents=True, exist_ok=True)
                save_df(out_disp, sub / "watchlist.csv", None, self.status)
                m = save_metrics_summary(out, sub / "metrics_summary.csv", self.status)
                try:
                    cons_day = consolidated_bucket_view(out, step=0.10, reg_buffer_pct=1.0)
                    if not cons_day.empty and (cons_day[["n_1d","n_5d"]].fillna(0).sum(axis=1) > 0).any():
                        save_df(cons_day, sub / "metrics_by_bucket.csv", None, self.status)
                except Exception:
                    pass
                if (m.get("rows_1d", 0) == 0 and m.get("rows_3d", 0) == 0 and m.get("rows_5d", 0) == 0):
                    self.log("[Metrics] Not enough realized returns for this day; metrics will be NaN (expected for upcoming day).")

                w = show_table(self, out_disp, f"watchlist_{nextday.date()}"); w.lift(); w.focus_force(); w.attributes("-topmost", True); w.after(300, lambda: w.attributes("-topmost", False))
                open_in_explorer(sub); return

        except Exception as e:
            messagebox.showerror("Error", str(e))

    @staticmethod
    def read_panel_from_dir(panel_dir: Path) -> pd.DataFrame:
        files = sorted(list(panel_dir.glob('*.parquet')))
        if not files: raise FileNotFoundError(f"No parquet files found in {panel_dir}")
        dfs = [pd.read_parquet(f) for f in files]
        panel = pd.concat(dfs, ignore_index=True)
        panel["timestamp"] = pd.to_datetime(panel["timestamp"], errors="coerce")
        panel["timestamp"] = ensure_kolkata_tz(panel["timestamp"])
        panel["symbol"] = panel["symbol"].astype(str).map(_clean_symbol_label)
        panel = panel.dropna(subset=["timestamp"]).sort_values(["symbol","timestamp"]).reset_index(drop=True)
        return panel

    def open_on_demand(self, panel: pd.DataFrame, feats: List[str], models: Dict[str, object], base_dir: Path):
        win = tk.Toplevel(self); win.title("On‑Demand Performance Report")
        top = ttk.Frame(win); top.pack(fill="x", padx=8, pady=8)
        ttk.Label(top, text="Select Window").grid(row=0, column=0, sticky="w")
        sel = tk.StringVar(value="1Y")
        cmb = ttk.Combobox(top, values=list(REPORT_WINDOWS.keys()), textvariable=sel, state="readonly", width=10)
        cmb.grid(row=0, column=1, sticky="w", padx=6)
        ttk.Label(top, text="Std method").grid(row=0, column=2, sticky="e")
        std_method_var = tk.StringVar(value=PROB_STD_METHOD_DEFAULT)
        std_cmb = ttk.Combobox(top, values=["residual","symbol_hist","cross","none"], textvariable=std_method_var, state="readonly", width=12)
        std_cmb.grid(row=0, column=3, sticky="w", padx=6)
        ttk.Label(top, text="Window").grid(row=0, column=4, sticky="e")
        std_win_var = tk.StringVar(value=str(PROB_STD_WINDOW_DEFAULT)); ttk.Entry(top, textvariable=std_win_var, width=6).grid(row=0, column=5, sticky="w")
        ttk.Label(top, text="Min rows").grid(row=0, column=6, sticky="e")
        std_min_var = tk.StringVar(value=str(PROB_STD_MIN_ROWS_DEFAULT)); ttk.Entry(top, textvariable=std_min_var, width=6).grid(row=0, column=7, sticky="w")
        ttk.Label(top, text="OOS 5D CSV").grid(row=1, column=0, sticky="w", pady=(6,0))
        oos5_var = tk.StringVar(value=DEFAULT_OOS5_CSV)
        ttk.Entry(top, textvariable=oos5_var, width=56).grid(row=1, column=1, columnspan=5, sticky="we", pady=(6,0))
        ttk.Button(top, text="Browse", command=lambda: oos5_var.set(filedialog.askopenfilename(title="Select oos_preds_5d.csv", filetypes=[("CSV","*.csv"),("All","*.*")]))).grid(row=1, column=6, padx=6, pady=(6,0))
        out = tk.Text(win, height=8, width=100); out.pack(fill="x", padx=8, pady=8)

        def run_report():
            out.delete("1.0", tk.END)
            try:
                wdays = REPORT_WINDOWS.get(sel.get(), 30)
                cutoff = panel["timestamp"].max() - pd.Timedelta(days=wdays)
                df = panel[panel["timestamp"] >= cutoff].copy()
                if df.empty:
                    out.insert(tk.END, "No data available for selected window.\n"); return
                X = sanitize_feature_matrix(df[feats].copy())
                if models.get("m1_cls") is not None and "prob_up_1d" not in df.columns:
                    df["prob_up_1d"] = predict_prob_1d(models["m1_cls"], X)
                if models.get("m3_reg") is not None and "pred_ret_3d_pct" not in df.columns:
                    df["pred_ret_3d_pct"] = predict_reg(models["m3_reg"], X)
                if models.get("m5_reg") is not None and "pred_ret_5d_pct" not in df.columns:
                    m5 = models.get("m5_reg")
                    df["pred_ret_5d_pct"] = m5.predict(X, num_iteration=getattr(m5, "best_iteration_", None)) if m5 is not None else np.nan

                method = std_method_var.get().strip().lower()
                win_days = int(std_win_var.get().strip() or PROB_STD_WINDOW_DEFAULT)
                min_rows = int(std_min_var.get().strip() or PROB_STD_MIN_ROWS_DEFAULT)
                residual_map = {}
                if method == "residual":
                    pth = Path(oos5_var.get().strip()) if oos5_var.get().strip() else None
                    if pth and pth.exists():
                        try:
                            oos5_df = pd.read_csv(pth); residual_map = _residual_std_5d(panel, oos5_df)
                        except Exception as e:
                            out.insert(tk.END, f"[WARN] residual std failed: {e}\n")
                    else:
                        out.insert(tk.END, "[INFO] Residual std selected but OOS 5D CSV not provided; will fallback.\n")
                std5 = df["symbol"].map(residual_map).astype(float).values if residual_map else np.full(len(df), np.nan, dtype=float)
                if (method in ("residual","symbol_hist") and np.isnan(std5).mean() > 0.5) or method == "symbol_hist":
                    try:
                        sym_hist = _symbol_hist_roll_std(panel, window=win_days, min_rows=min_rows)
                        std_map2 = sym_hist.to_dict()
                        sh = df["symbol"].map(std_map2).astype(float).values
                        std5 = np.where(np.isfinite(std5), std5, sh)
                    except Exception as e:
                        out.insert(tk.END, f"[WARN] symbol_hist std failed: {e}\n")
                if ((method in ("residual","symbol_hist","cross") and np.isnan(std5).mean() > 0.5) or method == "cross"):
                    cs = _cross_sectional_std(pd.to_numeric(df["pred_ret_5d_pct"], errors="coerce").values)
                    std5 = np.where(np.isfinite(std5), std5, cs)
                if method == "none": std5 = np.full(len(df), 1.0, dtype=float)

                df["pred_std_5d"] = std5
                df["prob_up_5d"] = prob_up_from_gaussian(df["pred_ret_5d_pct"].values, df["pred_std_5d"].values)

                cons = consolidated_bucket_view(df, step=0.10, reg_buffer_pct=1.0)
                ts = dt.datetime.now().strftime("%H%M%S"); sub = base_dir / f"report_{sel.get()}_{ts}"; sub.mkdir(parents=True, exist_ok=True)
                pd.DataFrame(cons).to_csv(sub / "consolidated_bucket_view.csv", index=False)
                out.insert(tk.END, f"Saved report to: {sub}\n")
                twin = show_table(win, cons, "Consolidated_bucket_view (with 95% CIs)")
                twin.lift(); twin.focus_force(); twin.attributes("-topmost", True); twin.after(300, lambda: twin.attributes("-topmost", False))
                open_in_explorer(sub)
            except Exception as e:
                out.insert(tk.END, f"[ERROR] {e}\n")

        ttk.Button(top, text="Generate Report", command=run_report).grid(row=0, column=8, padx=(12,0))

if __name__ == '__main__':
    App().mainloop()
