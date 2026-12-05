"""
İhale Pursantajı, Monte Carlo İş Programı & Aylık Hakediş Nakit Akışı Modülü
Sürüm v1.7 (Teknik Kullanım Rehberi Sekmesi + Excel Tip Koruması + Ayrı Başlık Satırları + 10 Parçalı P6 Eğrileri)
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import re
import io
import json
import os
from datetime import date, timedelta

# ==========================================
# 1. YARDIMCI FONKSİYONLAR VE 10 PARÇALI KAYNAK EĞRİLERİ
# ==========================================
SATIR_BASLIK = "📁 Başlık"
SATIR_AKTIVITE = "✅ Aktivite"

PRESET_CURVES = {
    "Doğrusal (Linear)": [10, 10, 10, 10, 10, 10, 10, 10, 10, 10],
    "Çan Eğrisi (Bell)": [2, 5, 10, 15, 18, 18, 15, 10, 5, 2],
    "Ön Yüklü (Front Loaded)": [22, 18, 15, 12, 10, 8, 6, 4, 3, 2],
    "Arka Yüklü (Back Loaded)": [2, 3, 4, 6, 8, 10, 12, 15, 18, 22],
    "Çift Tepe (10 Parça Kesikli)": [20, 25, 10, 0, 0, 0, 0, 15, 20, 10],
}

def safe_float(val, default=0.0):
    if pd.isna(val) or val is None or str(val).strip().lower() in ["", "none", "nan", "-"]:
        return default
    try:
        f = float(str(val).replace(",", "."))
        return f if np.isfinite(f) else default
    except Exception:
        return default

def safe_str(val):
    if pd.isna(val) or val is None or str(val).strip().lower() in ["", "none", "nan", "-"]:
        return ""
    return str(val).strip()

def to_date(val, fallback):
    if pd.isna(val) or val is None or str(val).strip().lower() in ["", "none", "nat", "nan"]:
        return fallback
    try:
        return pd.to_datetime(val).date()
    except Exception:
        return fallback

def parse_custom_curve(custom_str: str, n_slices: int = 10):
    s = safe_str(custom_str)
    if not s:
        return None
    parts = [p.strip() for p in re.split(r"[,;]+", s) if p.strip() != ""]
    vals = []
    for p in parts:
        try:
            v = float(p)
            vals.append(max(v, 0.0) if np.isfinite(v) else 0.0)
        except Exception:
            return None
    if not vals or sum(vals) <= 0:
        return None
    if len(vals) < n_slices:
        vals.extend([0.0] * (n_slices - len(vals)))
    elif len(vals) > n_slices:
        vals = vals[:n_slices]
    return vals if sum(vals) > 0 else None

def get_daily_weights(delta_days: int, curve_type: str, custom_str: str) -> np.ndarray:
    n_days = max(int(delta_days), 1)
    weights = None

    if curve_type == "Özel / Kesikli":
        weights = parse_custom_curve(custom_str, n_slices=10)
    elif curve_type in PRESET_CURVES:
        weights = PRESET_CURVES[curve_type]

    if not weights or sum(weights) <= 0:
        return np.full(n_days, 1.0 / n_days, dtype=float)

    w_arr = np.array(weights, dtype=float)
    w_arr = w_arr / w_arr.sum()
    n_bins = len(w_arr)

    daily = np.zeros(n_days, dtype=float)
    for d in range(n_days):
        t0 = (d / n_days) * n_bins
        t1 = ((d + 1) / n_days) * n_bins
        b_start = int(np.floor(t0))
        b_end = min(int(np.ceil(t1)), n_bins)
        val = 0.0
        for b in range(b_start, b_end):
            overlap = min(t1, b + 1) - max(t0, b)
            if overlap > 0:
                val += overlap * w_arr[b]
        daily[d] = val

    total = daily.sum()
    return daily / total if total > 0 else np.full(n_days, 1.0 / n_days, dtype=float)

def parse_single_pred(p):
    p = str(p).upper().strip()
    if not p:
        return "", "FS", 0.0
    match = re.search(r"(FS|SS|FF|SF)", p)
    if match:
        link_type = match.group(1)
        parts = p.split(link_type)
        pred_id = parts[0].strip()
        lag_str = parts[1].replace(" ", "") if len(parts) > 1 and parts[1].strip() else "0"
        try:
            lag = float(lag_str)
        except Exception:
            lag = 0.0
        return pred_id, link_type, lag
    else:
        match = re.search(r"([+-]\s*\d+(?:\.\d+)?)", p)
        if match:
            lag_str = match.group(1).replace(" ", "")
            pred_id = p.replace(match.group(1), "").strip()
            try:
                lag = float(lag_str)
            except Exception:
                lag = 0.0
            return pred_id, "FS", lag
        return p.strip(), "FS", 0.0

def ensure_task_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "Satır Tipi" not in out.columns:
        insert_pos = out.columns.get_loc("ID") + 1 if "ID" in out.columns else 0
        out.insert(insert_pos, "Satır Tipi", SATIR_AKTIVITE)
    else:
        out["Satır Tipi"] = out["Satır Tipi"].apply(
            lambda x: SATIR_BASLIK if "başlık" in safe_str(x).lower() else SATIR_AKTIVITE
        )

    if "Disiplin / Alt Grup" not in out.columns:
        insert_pos = out.columns.get_loc("Ana Grup") + 1 if "Ana Grup" in out.columns else 3
        out.insert(insert_pos, "Disiplin / Alt Grup", "")
    if "Hakediş Eğrisi" not in out.columns:
        out["Hakediş Eğrisi"] = "Doğrusal (Linear)"
    if "Özel Eğri Dilimleri" not in out.columns:
        out["Özel Eğri Dilimleri"] = ""

    text_cols = [
        "ID", "Ana Grup", "Disiplin / Alt Grup", "İş Kalemi",
        "Özel Eğri Dilimleri", "Öncüller", "Risk / Fırsat ID"
    ]
    for col in text_cols:
        if col in out.columns:
            out[col] = out[col].apply(safe_str).astype(str)

    for col in ["Dağılım Tipi", "Hakediş Eğrisi"]:
        if col in out.columns:
            out[col] = out[col].apply(lambda x: None if safe_str(x) == "" else safe_str(x)).astype(object)

    return out

def _build_wbs_parent_map(wbs_list):
    parent_map = {}
    stack = []
    for wbs in wbs_list:
        w_str = safe_str(wbs)
        if not w_str:
            continue
        depth = len(w_str.split(".")) - 1
        while stack and stack[-1][0] >= depth:
            stack.pop()
        parent_map[w_str] = stack[-1][1] if stack else "KÖK"
        stack.append((depth, w_str))
    return parent_map

def parse_pursantaj_v2_json(raw_list, ust_grup_carpan: float, yer_teslim: date, is_bitim: date):
    df_p = pd.DataFrame(raw_list)
    if "WBS" not in df_p.columns or "Ad" not in df_p.columns:
        raise ValueError("JSON dosyası `2_pursantaj.py` formatında değil ('WBS' ve 'Ad' sütunları gerekli).")

    df_p["WBS"] = df_p["WBS"].astype(str).str.strip()
    df_p["Ad"] = df_p["Ad"].astype(str).str.strip()
    df_p["Yerel_%"] = df_p["Yerel_%"].apply(safe_float) if "Yerel_%" in df_p.columns else 0.0

    parent_map = _build_wbs_parent_map(df_p["WBS"].tolist())
    ebeveyn_set = set(parent_map.values()) - {"KÖK"}
    ad_map = dict(zip(df_p["WBS"], df_p["Ad"]))
    yerel_map = dict(zip(df_p["WBS"], df_p["Yerel_%"]))

    mid_dur = max((is_bitim - yer_teslim).days, 30)
    rows = []

    for _, r in df_p.iterrows():
        wbs = r["WBS"]
        is_header = wbs in ebeveyn_set

        chain = []
        curr = wbs
        ziyaret = set()
        while curr != "KÖK" and curr not in ziyaret:
            ziyaret.add(curr)
            chain.append(curr)
            curr = parent_map.get(curr, "KÖK")
        chain.reverse()

        if is_header:
            if len(chain) == 1:
                ust_p = (yerel_map[chain[0]] / 100.0) * ust_grup_carpan
                genel_p, alt_p = 100.0, 100.0
                ana_grup, disiplin = ad_map[chain[0]], ""
            elif len(chain) == 2:
                ust_p = (yerel_map[chain[0]] / 100.0) * ust_grup_carpan
                genel_p, alt_p = yerel_map[chain[1]], 100.0
                ana_grup, disiplin = ad_map[chain[0]], ad_map[chain[1]]
            else:
                ust_carpim = 1.0
                for anc in chain[:-1]:
                    ust_carpim *= (yerel_map[anc] / 100.0)
                ust_p = ust_carpim * ust_grup_carpan
                genel_p, alt_p = yerel_map[chain[-1]], 100.0
                ana_grup = ad_map[chain[-2]]
                disiplin = ad_map[chain[-1]]

            rows.append({
                "ID": wbs,
                "Satır Tipi": SATIR_BASLIK,
                "Ana Grup": ana_grup,
                "Disiplin / Alt Grup": disiplin,
                "İş Kalemi": r["Ad"],
                "Üst Grup %": round(ust_p, 4),
                "Genel Pursantaj %": round(genel_p, 4),
                "İmalat Alt %": round(alt_p, 4),
                "Dağılım Tipi": None,
                "Hakediş Eğrisi": None,
                "Özel Eğri Dilimleri": "",
                "Başlangıç Tarihi": None,
                "İyimser Bitiş": None,
                "Olası Bitiş": None,
                "Kötümser Bitiş": None,
                "Öncüller": "",
                "Risk / Fırsat ID": "",
            })
        else:
            if len(chain) == 1:
                ust_p, genel_p, alt_p = ust_grup_carpan, yerel_map[chain[0]], 100.0
                ana_grup, disiplin = ad_map[chain[0]], ad_map[chain[0]]
            elif len(chain) == 2:
                ust_p, genel_p, alt_p = (yerel_map[chain[0]] / 100.0) * ust_grup_carpan, yerel_map[chain[1]], 100.0
                ana_grup, disiplin = ad_map[chain[0]], ad_map[chain[0]]
            else:
                ust_carpim = 1.0
                for anc in chain[:-2]:
                    ust_carpim *= (yerel_map[anc] / 100.0)
                ust_p, genel_p, alt_p = ust_carpim * ust_grup_carpan, yerel_map[chain[-2]], yerel_map[chain[-1]]
                ana_grup = ad_map[chain[-3]]
                disiplin = ad_map[chain[-2]]

            rows.append({
                "ID": wbs,
                "Satır Tipi": SATIR_AKTIVITE,
                "Ana Grup": ana_grup,
                "Disiplin / Alt Grup": disiplin,
                "İş Kalemi": r["Ad"],
                "Üst Grup %": round(ust_p, 4),
                "Genel Pursantaj %": round(genel_p, 4),
                "İmalat Alt %": round(alt_p, 4),
                "Dağılım Tipi": "BetaPERT",
                "Hakediş Eğrisi": "Doğrusal (Linear)",
                "Özel Eğri Dilimleri": "",
                "Başlangıç Tarihi": yer_teslim,
                "İyimser Bitiş": yer_teslim + timedelta(days=int(mid_dur * 0.85)),
                "Olası Bitiş": is_bitim,
                "Kötümser Bitiş": yer_teslim + timedelta(days=int(mid_dur * 1.15)),
                "Öncüller": "",
                "Risk / Fırsat ID": "",
            })
    return ensure_task_columns(pd.DataFrame(rows))

def _normalize_to_100(weights):
    n = len(weights)
    if n == 0:
        return []
    total = sum(weights)
    if total <= 0:
        base = round(100.0 / n, 4)
        res = [base] * n
    else:
        res = [round((w / total) * 100.0, 4) for w in weights]
    diff = round(100.0 - sum(res), 4)
    res[-1] = round(max(0.0, res[-1] + diff), 4)
    return res

def export_for_pursantaj_v2(df_tasks_calc: pd.DataFrame) -> str:
    df_v = ensure_task_columns(df_tasks_calc)
    if df_v.empty:
        return json.dumps([], ensure_ascii=False, indent=4)

    has_headers = (df_v["Satır Tipi"] == SATIR_BASLIK).any()

    if has_headers:
        df_v = df_v.copy()
        df_v["ID"] = df_v["ID"].apply(safe_str)
        df_v = df_v[df_v["ID"] != ""].drop_duplicates(subset=["ID"], keep="first").reset_index(drop=True)

        wbs_list = df_v["ID"].tolist()
        parent_map = _build_wbs_parent_map(wbs_list)
        children_map = {}
        for w in wbs_list:
            p = parent_map.get(w, "KÖK")
            children_map.setdefault(p, []).append(w)

        row_map = {r["ID"]: r for _, r in df_v.iterrows()}
        weight_cache = {}

        def get_node_weight(w, stack=None):
            if w in weight_cache:
                return weight_cache[w]
            if stack is None:
                stack = set()
            if w in stack:
                return 0.0
            stack.add(w)
            kids = children_map.get(w, [])
            r = row_map[w]
            if kids:
                val = sum(get_node_weight(c, stack) for c in kids)
                if val <= 0:
                    val = safe_float(r.get("Net Pursantaj (%)"))
            else:
                val = safe_float(r.get("Net Pursantaj (%)")) if r["Satır Tipi"] == SATIR_AKTIVITE else 0.0
            stack.remove(w)
            weight_cache[w] = val
            return val

        for w in wbs_list:
            get_node_weight(w)

        yerel_map = {}
        for p, kids in children_map.items():
            kid_weights = [weight_cache.get(k, 0.0) for k in kids]
            norm_w = _normalize_to_100(kid_weights)
            for k, nw in zip(kids, norm_w):
                yerel_map[k] = nw

        records = []
        for _, r in df_v.iterrows():
            w = r["ID"]
            records.append({
                "WBS": w,
                "Ad": safe_str(r.get("İş Kalemi")) or "İsimsiz Kalem",
                "Yerel_%": yerel_map.get(w, 0.0),
                "Kilit": True,
                "İlerleme_%": 0.0,
                "Grup 1": safe_str(r.get("Ana Grup")) or "-",
                "Grup 2": safe_str(r.get("Disiplin / Alt Grup")) or "-",
                "Grup 3": safe_str(r.get("Hakediş Eğrisi")) or "-",
            })
        return json.dumps(records, ensure_ascii=False, indent=4)

    df_valid = df_v[df_v["Satır Tipi"] == SATIR_AKTIVITE].copy()
    df_valid["Ana Grup"] = df_valid["Ana Grup"].apply(lambda x: safe_str(x) or "GENEL İŞLER")
    df_valid["Disiplin / Alt Grup"] = df_valid["Disiplin / Alt Grup"].apply(lambda x: safe_str(x) or "Diğer")
    df_valid["İş Kalemi"] = df_valid["İş Kalemi"].apply(lambda x: safe_str(x) or "İsimsiz Kalem")
    df_valid["Net Pursantaj (%)"] = df_valid["Net Pursantaj (%)"].apply(safe_float)

    if df_valid.empty:
        return json.dumps([], ensure_ascii=False, indent=4)

    records = []
    ana_gruplar = list(dict.fromkeys(df_valid["Ana Grup"].tolist()))
    ana_weights = [float(df_valid.loc[df_valid["Ana Grup"] == ag, "Net Pursantaj (%)"].sum()) for ag in ana_gruplar]
    ana_yerel_list = _normalize_to_100(ana_weights)

    for i_ag, (ag, ag_yerel) in enumerate(zip(ana_gruplar, ana_yerel_list), start=1):
        wbs_ag = str(i_ag)
        records.append({"WBS": wbs_ag, "Ad": ag, "Yerel_%": ag_yerel, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": ag, "Grup 2": "-", "Grup 3": "-"})
        df_ag = df_valid[df_valid["Ana Grup"] == ag]
        disiplinler = list(dict.fromkeys(df_ag["Disiplin / Alt Grup"].tolist()))
        dis_weights = [float(df_ag.loc[df_ag["Disiplin / Alt Grup"] == d, "Net Pursantaj (%)"].sum()) for d in disiplinler]
        dis_yerel_list = _normalize_to_100(dis_weights)

        for i_dis, (dis, dis_yerel) in enumerate(zip(disiplinler, dis_yerel_list), start=1):
            wbs_dis = f"{wbs_ag}.{i_dis}"
            records.append({"WBS": wbs_dis, "Ad": dis, "Yerel_%": dis_yerel, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": ag, "Grup 2": dis, "Grup 3": "-"})
            df_dis = df_ag[df_ag["Disiplin / Alt Grup"] == dis]
            item_yerel_list = _normalize_to_100(df_dis["Net Pursantaj (%)"].tolist())
            for i_it, ((_, r_it), it_yerel) in enumerate(zip(df_dis.iterrows(), item_yerel_list), start=1):
                records.append({"WBS": f"{wbs_dis}.{i_it}", "Ad": r_it["İş Kalemi"], "Yerel_%": it_yerel, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": ag, "Grup 2": dis, "Grup 3": safe_str(r_it.get("Hakediş Eğrisi")) or "-"})

    return json.dumps(records, ensure_ascii=False, indent=4)

def export_for_pursantaj_revize(df_tasks_calc: pd.DataFrame) -> str:
    df_act = df_tasks_calc[df_tasks_calc["Satır Tipi"] == SATIR_AKTIVITE]
    records = []
    for _, r in df_act.iterrows():
        kalem_ad = safe_str(r.get("İş Kalemi"))
        if not kalem_ad:
            continue
        records.append({
            "Kalem": kalem_ad,
            "Eski %": round(safe_float(r.get("Net Pursantaj (%)")), 4),
            "Eski TL": round(safe_float(r.get("Tutar (TL)")), 2),
            "Durum": "TL Sabit",
        })
    return json.dumps(records, ensure_ascii=False, indent=4)

def get_default_tasks(yer_teslim: date):
    return ensure_task_columns(pd.DataFrame([
        {"ID": "1", "Satır Tipi": SATIR_BASLIK, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "", "İş Kalemi": "ÜSTYAPI İNŞAATLARI", "Üst Grup %": 61.40, "Genel Pursantaj %": 100.00, "İmalat Alt %": 100.00, "Dağılım Tipi": None, "Hakediş Eğrisi": None, "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": None, "İyimser Bitiş": None, "Olası Bitiş": None, "Kötümser Bitiş": None, "Öncüller": "", "Risk / Fırsat ID": ""},
        {"ID": "1.1", "Satır Tipi": SATIR_BASLIK, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "KAZI VE DOLGU İŞLERİ", "İş Kalemi": "KAZI VE DOLGU İŞLERİ", "Üst Grup %": 61.40, "Genel Pursantaj %": 10.62, "İmalat Alt %": 100.00, "Dağılım Tipi": None, "Hakediş Eğrisi": None, "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": None, "İyimser Bitiş": None, "Olası Bitiş": None, "Kötümser Bitiş": None, "Öncüller": "", "Risk / Fırsat ID": ""},
        {"ID": "1.1.1", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "KAZI VE DOLGU İŞLERİ", "İş Kalemi": "KAZI VE ŞANTİYE DIŞI NAKLİYE İŞLERİ", "Üst Grup %": 61.40, "Genel Pursantaj %": 10.62, "İmalat Alt %": 69.70, "Dağılım Tipi": "Triangular", "Hakediş Eğrisi": "Ön Yüklü (Front Loaded)", "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": yer_teslim, "İyimser Bitiş": yer_teslim + timedelta(days=45), "Olası Bitiş": yer_teslim + timedelta(days=60), "Kötümser Bitiş": yer_teslim + timedelta(days=80), "Öncüller": "", "Risk / Fırsat ID": "R-01"},
        {"ID": "1.1.2", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "KAZI VE DOLGU İŞLERİ", "İş Kalemi": "DOLGU YAPILMASI VE SIKIŞTIRILMASI", "Üst Grup %": 61.40, "Genel Pursantaj %": 10.62, "İmalat Alt %": 30.30, "Dağılım Tipi": "Triangular", "Hakediş Eğrisi": "Özel / Kesikli", "Özel Eğri Dilimleri": "25, 25, 0, 0, 0, 0, 0, 0, 25, 25", "Başlangıç Tarihi": yer_teslim + timedelta(days=50), "İyimser Bitiş": yer_teslim + timedelta(days=110), "Olası Bitiş": yer_teslim + timedelta(days=120), "Kötümser Bitiş": yer_teslim + timedelta(days=140), "Öncüller": "1.1.1FS-10", "Risk / Fırsat ID": ""},
        {"ID": "1.2", "Satır Tipi": SATIR_BASLIK, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "TEMEL VE ÜSTYAPI KALIP-DEMİR-BETON", "İş Kalemi": "TEMEL VE ÜSTYAPI KALIP-DEMİR-BETON İŞLERİ", "Üst Grup %": 61.40, "Genel Pursantaj %": 29.03, "İmalat Alt %": 100.00, "Dağılım Tipi": None, "Hakediş Eğrisi": None, "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": None, "İyimser Bitiş": None, "Olası Bitiş": None, "Kötümser Bitiş": None, "Öncüller": "", "Risk / Fırsat ID": ""},
        {"ID": "1.2.1", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "TEMEL VE ÜSTYAPI KALIP-DEMİR-BETON", "İş Kalemi": "TEMEL; KALIP, DEMİR, BETON VB.", "Üst Grup %": 61.40, "Genel Pursantaj %": 29.03, "İmalat Alt %": 15.60, "Dağılım Tipi": "BetaPERT", "Hakediş Eğrisi": "Çan Eğrisi (Bell)", "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": yer_teslim + timedelta(days=60), "İyimser Bitiş": yer_teslim + timedelta(days=110), "Olası Bitiş": yer_teslim + timedelta(days=130), "Kötümser Bitiş": yer_teslim + timedelta(days=160), "Öncüller": "1.1.1FS", "Risk / Fırsat ID": "R-02"},
        {"ID": "1.2.2", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "TEMEL VE ÜSTYAPI KALIP-DEMİR-BETON", "İş Kalemi": "BODRUM+ZEMİN+NORMAL+ÇATI KAT KALIP, DEMİR, BETON", "Üst Grup %": 61.40, "Genel Pursantaj %": 29.03, "İmalat Alt %": 84.40, "Dağılım Tipi": "BetaPERT", "Hakediş Eğrisi": "Çan Eğrisi (Bell)", "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": yer_teslim + timedelta(days=130), "İyimser Bitiş": yer_teslim + timedelta(days=290), "Olası Bitiş": yer_teslim + timedelta(days=330), "Kötümser Bitiş": yer_teslim + timedelta(days=390), "Öncüller": "1.2.1FS", "Risk / Fırsat ID": "R-02"},
        {"ID": "1.3", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "ÜSTYAPI İNŞAATLARI", "Disiplin / Alt Grup": "DUVAR KAPLAMA VE İNCE İŞLER", "İş Kalemi": "DUVAR, DÖŞEME VE DİĞER ÜSTYAPI İŞLERİ", "Üst Grup %": 61.40, "Genel Pursantaj %": 60.35, "İmalat Alt %": 100.00, "Dağılım Tipi": "Triangular", "Hakediş Eğrisi": "Doğrusal (Linear)", "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": yer_teslim + timedelta(days=210), "İyimser Bitiş": yer_teslim + timedelta(days=440), "Olası Bitiş": yer_teslim + timedelta(days=480), "Kötümser Bitiş": yer_teslim + timedelta(days=540), "Öncüller": "1.2.2SS+80", "Risk / Fırsat ID": ""},
        {"ID": "2", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "ZEMİN İYİLEŞTİRME", "Disiplin / Alt Grup": "ZEMİN İYİLEŞTİRME İŞLERİ", "İş Kalemi": "ZEMİN İYİLEŞTİRME İŞLERİ", "Üst Grup %": 30.10, "Genel Pursantaj %": 100.00, "İmalat Alt %": 100.00, "Dağılım Tipi": "BetaPERT", "Hakediş Eğrisi": "Doğrusal (Linear)", "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": yer_teslim, "İyimser Bitiş": yer_teslim + timedelta(days=70), "Olası Bitiş": yer_teslim + timedelta(days=85), "Kötümser Bitiş": yer_teslim + timedelta(days=110), "Öncüller": "", "Risk / Fırsat ID": "R-01"},
        {"ID": "3", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "ALTYAPI VE ÇEVRE", "Disiplin / Alt Grup": "ADAİÇİ ALTYAPI VE ÇEVRE", "İş Kalemi": "ADAİÇİ ALTYAPI VE ÇEVRE DÜZENLEME", "Üst Grup %": 3.50, "Genel Pursantaj %": 100.00, "İmalat Alt %": 100.00, "Dağılım Tipi": "Triangular", "Hakediş Eğrisi": "Arka Yüklü (Back Loaded)", "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": yer_teslim + timedelta(days=420), "İyimser Bitiş": yer_teslim + timedelta(days=485), "Olası Bitiş": yer_teslim + timedelta(days=510), "Kötümser Bitiş": yer_teslim + timedelta(days=550), "Öncüller": "", "Risk / Fırsat ID": ""},
        {"ID": "4", "Satır Tipi": SATIR_AKTIVITE, "Ana Grup": "RESMİ VE KABUL", "Disiplin / Alt Grup": "RESMİ VE KABUL İŞLERİ", "İş Kalemi": "KAT İRTİFAKI, GEÇİCİ/KESİN KABUL VE İSKAN", "Üst Grup %": 5.00, "Genel Pursantaj %": 100.00, "İmalat Alt %": 100.00, "Dağılım Tipi": "Uniform", "Hakediş Eğrisi": "Arka Yüklü (Back Loaded)", "Özel Eğri Dilimleri": "", "Başlangıç Tarihi": yer_teslim + timedelta(days=510), "İyimser Bitiş": yer_teslim + timedelta(days=545), "Olası Bitiş": yer_teslim + timedelta(days=560), "Kötümser Bitiş": yer_teslim + timedelta(days=590), "Öncüller": "1.3FS, 3FS", "Risk / Fırsat ID": ""},
    ]))

def get_default_risks():
    return pd.DataFrame([
        {"ID": "R-01", "Tip": "Risk", "Tanım": "Zemin Suyu / Kaya Çıkması", "İhtimal (%)": 30.0, "Etki (Gün)": 20.0},
        {"ID": "R-02", "Tip": "Risk", "Tanım": "Kış Şartları / Beton Döküm Gecikmesi", "İhtimal (%)": 40.0, "Etki (Gün)": 15.0},
        {"ID": "O-01", "Tip": "Fırsat", "Tanım": "Ek Kalıp Ekibi Takviyesi", "İhtimal (%)": 25.0, "Etki (Gün)": 12.0},
    ])

def serialize_tasks_for_export(df: pd.DataFrame) -> pd.DataFrame:
    out = ensure_task_columns(df)
    for col in ["Başlangıç Tarihi", "İyimser Bitiş", "Olası Bitiş", "Kötümser Bitiş"]:
        if col in out.columns:
            out[col] = pd.to_datetime(out[col], errors="coerce").dt.strftime("%Y-%m-%d").replace("NaT", "")
    return out

def deserialize_tasks(df: pd.DataFrame, fallback_date: date) -> pd.DataFrame:
    out = ensure_task_columns(df)
    for col in ["Başlangıç Tarihi", "İyimser Bitiş", "Olası Bitiş", "Kötümser Bitiş"]:
        if col in out.columns:
            out[col] = out.apply(
                lambda r: None if r["Satır Tipi"] == SATIR_BASLIK else to_date(r[col], fallback_date),
                axis=1
            )
    return out

def generate_excel_template(yer_teslim: date):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        serialize_tasks_for_export(get_default_tasks(yer_teslim)).to_excel(writer, index=False, sheet_name="Is_Kalemleri")
        get_default_risks().to_excel(writer, index=False, sheet_name="Riskler")
    return output.getvalue()

def export_hakedis_excel(df_monthly: pd.DataFrame, df_tasks_calc: pd.DataFrame, meta: dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame([meta]).T.rename(columns={0: "Değer"}).to_excel(writer, sheet_name="Proje_Kunyesi")
        df_monthly.to_excel(writer, index=False, sheet_name="Aylik_Hakedis_Akisi")
        serialize_tasks_for_export(df_tasks_calc).to_excel(writer, index=False, sheet_name="Is_Kalemleri_Detay")
    return output.getvalue()

# ==========================================
# 2. MONTE CARLO VE NAKİT AKIŞI MOTORU
# ==========================================
def run_date_based_mcs(t_df: pd.DataFrame, r_df: pd.DataFrame, ref_date: date, n_iter: int, cancelled_risks=None):
    cancelled_set = {safe_str(x).upper() for x in (cancelled_risks or [])}
    risk_dict = {}
    for _, r in r_df.iterrows():
        rid = safe_str(r.get("ID")).upper()
        if rid and rid not in cancelled_set:
            risk_dict[rid] = {
                "prob": np.clip(safe_float(r.get("İhtimal (%)")) / 100.0, 0.0, 1.0),
                "impact": max(safe_float(r.get("Etki (Gün)")), 0.0),
                "mult": -1.0 if "fırsat" in safe_str(r.get("Tip")).lower() else 1.0,
            }

    durations, manual_starts, preds_dict = {}, {}, {}

    for _, row in t_df.iterrows():
        if row.get("Satır Tipi") == SATIR_BASLIK:
            continue
        tid = safe_str(row.get("ID")).upper()
        if not tid:
            continue
        s_dt = to_date(row.get("Başlangıç Tarihi"), ref_date)
        iy_dt = to_date(row.get("İyimser Bitiş"), s_dt + timedelta(days=1))
        ol_dt = to_date(row.get("Olası Bitiş"), iy_dt)
        ko_dt = to_date(row.get("Kötümser Bitiş"), ol_dt)

        d_iy = max(float((iy_dt - s_dt).days), 1.0)
        d_ol = max(d_iy, float((ol_dt - s_dt).days))
        d_ko = max(d_ol, float((ko_dt - s_dt).days))

        dist = safe_str(row.get("Dağılım Tipi")) or "BetaPERT"
        if d_ko <= d_iy:
            base_dur = np.full(n_iter, d_ol, dtype=float)
        elif dist == "Uniform":
            base_dur = np.random.uniform(d_iy, d_ko, n_iter)
        elif dist == "BetaPERT":
            alpha = 1.0 + 4.0 * (d_ol - d_iy) / (d_ko - d_iy)
            beta_p = 1.0 + 4.0 * (d_ko - d_ol) / (d_ko - d_iy)
            base_dur = d_iy + np.random.beta(alpha, beta_p, n_iter) * (d_ko - d_iy)
        elif dist == "Normal":
            mu = (d_iy + 4.0 * d_ol + d_ko) / 6.0
            sigma = max((d_ko - d_iy) / 6.0, 0.1)
            base_dur = np.clip(np.random.normal(mu, sigma, n_iter), d_iy, d_ko)
        else:
            base_dur = np.random.triangular(d_iy, d_ol, d_ko, n_iter)

        for rid in [x.strip().upper() for x in safe_str(row.get("Risk / Fırsat ID")).split(",") if x.strip()]:
            if rid in risk_dict:
                rinfo = risk_dict[rid]
                base_dur += np.random.binomial(1, rinfo["prob"], n_iter) * rinfo["impact"] * rinfo["mult"]

        durations[tid] = np.maximum(base_dur, 1.0)
        manual_starts[tid] = float((s_dt - ref_date).days)
        preds_dict[tid] = safe_str(row.get("Öncüller"))

    start_times, end_times = {}, {}

    def calc_times(task_id, stack=None):
        if stack is None:
            stack = set()
        if task_id in stack:
            return np.full(n_iter, manual_starts[task_id]), np.full(n_iter, manual_starts[task_id]) + durations[task_id]
        if task_id in start_times:
            return start_times[task_id], end_times[task_id]

        stack.add(task_id)
        p_str = preds_dict.get(task_id, "")
        t_dur = durations[task_id]

        if not p_str:
            st_arr = np.full(n_iter, manual_starts[task_id], dtype=float)
        else:
            p_reqs = []
            for p in [x.strip() for x in p_str.split(",") if x.strip()]:
                pid, ltype, plag = parse_single_pred(p)
                if pid in durations:
                    p_st, p_en = calc_times(pid, stack)
                    if ltype == "FS":
                        p_reqs.append(p_en + plag)
                    elif ltype == "SS":
                        p_reqs.append(p_st + plag)
                    elif ltype == "FF":
                        p_reqs.append(p_en + plag - t_dur)
                    elif ltype == "SF":
                        p_reqs.append(p_st + plag - t_dur)
            st_arr = np.maximum.reduce(p_reqs) if p_reqs else np.full(n_iter, manual_starts[task_id], dtype=float)

        start_times[task_id] = st_arr
        end_times[task_id] = st_arr + t_dur
        stack.remove(task_id)
        return start_times[task_id], end_times[task_id]

    for tid in durations.keys():
        calc_times(tid)

    total_end = np.maximum.reduce(list(end_times.values())) if end_times else np.zeros(n_iter)
    return start_times, end_times, total_end

def build_monthly_cashflow(df_tasks_calc: pd.DataFrame, start_times: dict, end_times: dict, ref_date: date, metric_mode: str):
    daily_tl_list, daily_pct_list, gantt_rows = [], [], []
    ref_ts = pd.Timestamp(ref_date)

    for _, row in df_tasks_calc.iterrows():
        if row.get("Satır Tipi") == SATIR_BASLIK:
            continue
        tid = safe_str(row.get("ID")).upper()
        if tid not in start_times:
            continue

        if metric_mode == "Ortalama":
            s_day, e_day = float(np.mean(start_times[tid])), float(np.mean(end_times[tid]))
        elif metric_mode == "P50 (Medyan)":
            s_day, e_day = float(np.percentile(start_times[tid], 50)), float(np.percentile(end_times[tid], 50))
        else:
            s_day, e_day = float(np.percentile(start_times[tid], 80)), float(np.percentile(end_times[tid], 80))

        s_dt = ref_ts + timedelta(days=round(s_day))
        e_dt = ref_ts + timedelta(days=round(e_day))
        if e_dt <= s_dt:
            e_dt = s_dt + timedelta(days=1)

        delta_days = max((e_dt - s_dt).days, 1)
        tutar = safe_float(row.get("Tutar (TL)"))
        net_pct = safe_float(row.get("Net Pursantaj (%)"))
        disiplin = safe_str(row.get("Disiplin / Alt Grup")) or "Belirtilmemiş"
        curve_type = safe_str(row.get("Hakediş Eğrisi")) or "Doğrusal (Linear)"
        custom_str = safe_str(row.get("Özel Eğri Dilimleri"))

        gantt_rows.append({
            "ID": tid,
            "Ana Grup": safe_str(row.get("Ana Grup")) or "Diğer",
            "Disiplin / Alt Grup": disiplin,
            "Hakediş Eğrisi": curve_type,
            "Görev": f"{tid} - [{disiplin}] {safe_str(row.get('İş Kalemi'))}",
            "Başlangıç": s_dt,
            "Bitiş": e_dt,
            "Süre (Gün)": delta_days,
            "Tutar (TL)": tutar,
            "Net Pursantaj (%)": net_pct,
        })

        idx_days = pd.date_range(start=s_dt, periods=delta_days, freq="D")
        w_daily = get_daily_weights(delta_days, curve_type, custom_str)
        if tutar > 0:
            daily_tl_list.append(pd.Series(tutar * w_daily, index=idx_days))
        if net_pct > 0:
            daily_pct_list.append(pd.Series(net_pct * w_daily, index=idx_days))

    df_gantt = pd.DataFrame(gantt_rows).sort_values(by=["Başlangıç", "ID"]) if gantt_rows else pd.DataFrame()

    if daily_tl_list or daily_pct_list:
        s_tl = pd.concat(daily_tl_list).groupby(level=0).sum() if daily_tl_list else pd.Series(dtype=float)
        s_pct = pd.concat(daily_pct_list).groupby(level=0).sum() if daily_pct_list else pd.Series(dtype=float)
        df_daily = pd.DataFrame({"Aylık Hakediş (TL)": s_tl, "Aylık İlerleme (%)": s_pct}).fillna(0.0)
        df_m = df_daily.resample("ME").sum().reset_index()
        df_m["Ay"] = df_m["index"].dt.strftime("%Y-%m")
        df_m["Kümülatif Hakediş (TL)"] = df_m["Aylık Hakediş (TL)"].cumsum()
        df_m["Kümülatif İlerleme (%)"] = df_m["Aylık İlerleme (%)"].cumsum()
        df_m = df_m[["Ay", "Aylık Hakediş (TL)", "Kümülatif Hakediş (TL)", "Aylık İlerleme (%)", "Kümülatif İlerleme (%)"]]
    else:
        df_m = pd.DataFrame()

    return df_m, df_gantt

# ==========================================
# 3. TEKNİK KULLANIM REHBERİ SEKMESİ
# ==========================================
def render_technical_guide():
    st.header("📖 Teknik Kullanım Rehberi & Sistem Metodolojisi")
    st.caption("İhale Pursantajı, Stokastik İş Programı (MCS) ve Aylık Hakediş Nakit Akışı Modülü Referans Dokümanı")

    st.markdown("### 1. Amaç ve İki Aşamalı Sistem Mimarisi")
    st.markdown(
        "Bu modül, götürü bedel / pursantaj esaslı inşaat projelerinde **iş programı belirsizliklerini** ve **şantiye üretim temposunu** "
        "birleştirerek, aylık bazda beklenen **parasal (TL)** ve **fiziksel (%)** hakediş nakit akışını (S-Eğrisi) öngörmek amacıyla tasarlanmıştır. "
        "Sistem art arda çalışan iki bağımsız matematiksel motordan oluşur:"
    )
    c1, c2 = st.columns(2)
    with c1:
        st.info(
            "**1. Aşama — Stokastik Süre Motoru (Monte Carlo):**\n\n"
            "Her aktivitenin *İyimser / Olası / Kötümser* bitiş tarihlerinden süre belirsizliğini çıkarır, "
            "atanan risk/fırsatları ve öncül–ardıl (PDM) ağını her iterasyonda (örn. 1.000 kez) çözer. "
            "Çıktısı: her aktivitenin **Ortalama / P50 / P80** başlangıç–bitiş tarih aralığıdır."
        )
    with c2:
        st.success(
            "**2. Aşama — Deterministik Nakit Akışı Motoru (P6 Eğrileri):**\n\n"
            "1. aşamada belirlenen tarih aralığının içine ilgili iş kaleminin toplam bütçesini (TL) ve pursantajını (%), "
            "seçilen **10 parçalı kaynak/hakediş eğrisine** göre günlük olarak dağıtır ve ay sonlarına (`ME`) toplayarak "
            "aylık/kümülatif hakediş tablolarını üretir."
        )

    st.markdown("---")
    st.markdown("### 2. 3 Katmanlı Pursantaj Yapısı ve Çift Sayım Koruması")
    st.latex(r"\text{Nihai Proje Pursantajı (\%)} = \frac{\text{1. Üst Grup (\%)} \times \text{2. Genel (\%)} \times \text{3. İmalat Alt (\%)}}{10\,000}")
    st.latex(r"\text{Kalem Bütçesi (TL)} = \frac{\text{Nihai Proje Pursantajı (\%)}}{100} \times \text{Sözleşme Bedeli (TL)}")
    st.markdown(
        "* **Alt kırılımı olmayan kalemlerde** (örn. *Kat İrtifakı, Geçici Kabul*) `2. Genel %` ve `3. İmalat Alt %` değerleri `100.00` bırakılır.\n"
        "* **`📁 Başlık` ve `✅ Aktivite` Ayrımı:** Tabloda WBS hiyerarşisini korumak ve modüller arası kıyas yapmak için bulunan `📁 Başlık` satırları "
        "yalnızca görsel referanstır. Toplam bütçe, simülasyon, nakit akışı ve Gantt hesabına **yalnızca `✅ Aktivite` satırları** dahil edilir (çift sayım engellenir)."
    )

    st.markdown("---")
    st.markdown("### 3. Öncül–Ardıl İlişkileri (PDM) Sözdizimi")
    st.markdown(
        "* **Öncül hücresi boş bırakılırsa:** Aktivite, tabloda yazılan kendi **Başlangıç Tarihi**'nde sabit olarak başlar.\n"
        "* **Öncül tanımlanırsa:** Aktivitenin süreleri girilen tarih farklarından ($T_{\\text{iyimser}}, T_{\\text{olası}}, T_{\\text{kötümser}}$) hesaplanır; "
        "başlangıç tarihi öncül aktivitenin simülasyondaki gerçekleşmesine göre dinamik olarak kaydırılır. Birden fazla öncül **virgül (`,`)** ile ayrılır."
    )
    st.table(pd.DataFrame([
        {"İlişki Kodu": "1.1.1FS", "Tip": "Finish-to-Start (Bitişten Başlangıca)", "Matematiksel Kural": "Başlangıç = Öncül Bitiş", "Örnek Kullanım": "Kazı bitmeden temel betonu başlamaz"},
        {"İlişki Kodu": "1.1.1FS+5", "Tip": "FS + Gecikme (Lag)", "Matematiksel Kural": "Başlangıç = Öncül Bitiş + 5 Gün", "Örnek Kullanım": "Beton dökümünden 5 gün sonra kalıp sökümü"},
        {"İlişki Kodu": "1.1.1FS-10", "Tip": "FS + Bindirme (Lead)", "Matematiksel Kural": "Başlangıç = Öncül Bitiş - 10 Gün", "Örnek Kullanım": "Kazı bitimine 10 gün kala dolguya başlama"},
        {"İlişki Kodu": "1.2.2SS+80", "Tip": "Start-to-Start (Başlangıçtan Başlangıca)", "Matematiksel Kural": "Başlangıç = Öncül Başlangıç + 80 Gün", "Örnek Kullanım": "Kaba inşaat başladıktan 80 gün sonra duvar/ince işler"},
        {"İlişki Kodu": "2.1FF+7", "Tip": "Finish-to-Finish (Bitişten Bitişe)", "Matematiksel Kural": "Bitiş = Öncül Bitiş + 7 Gün", "Örnek Kullanım": "Test/devreye alma, montaj bittikten 7 gün sonra biter"},
        {"İlişki Kodu": "1.3FS, 3FS", "Tip": "Çoklu Öncül", "Matematiksel Kural": "Başlangıç = max(Öncül 1, Öncül 2)", "Örnek Kullanım": "Hem üstyapı hem altyapı bitmeden geçici kabul başlamaz"},
    ]))

    st.markdown("---")
    st.markdown("### 4. Süre Dağılım Fonksiyonları ve P50 / P80 Metrikleri")
    st.markdown(
        "İyimser ($a$), Olası ($m$) ve Kötümser ($b$) süreler ($a \\le m \\le b$) üzerinden seçilen olasılık dağılımı her iterasyonda rastgele süre üretir:"
    )
    st.table(pd.DataFrame([
        {"Dağılım": "BetaPERT", "Karakteristik": "Olası değer (m) etrafında yumuşak tepe; uçlara düşük ağırlık. μ = (a + 4m + b) / 6", "Önerilen Kullanım": "Kaba inşaat, cephe, mekanik/elektrik"},
        {"Dağılım": "Triangular", "Karakteristik": "Keskin üçgen; kötümser senaryolara BetaPERT'ten daha yüksek olasılık. μ = (a + m + b) / 3", "Önerilen Kullanım": "Hafriyat, dolgu, belirsizliği yüksek işler"},
        {"Dağılım": "Uniform", "Karakteristik": "[a, b] aralığında her gün eşit olasılıklıdır (m etkisizdir). μ = (a + b) / 2", "Önerilen Kullanım": "İskan, resmi kurum onayları, kabul süreçleri"},
        {"Dağılım": "Normal", "Karakteristik": "Ortalama etrafında simetrik çan eğrisi ([a, b] aralığında kırpılmış)", "Önerilen Kullanım": "Tekrarlı, standart kat imalatları"},
    ]))
    st.markdown(
        "* **Ortalama:** Tüm iterasyonların aritmetik ortalamasıdır.\n"
        "* **P50 (Medyan):** İterasyonların %50'sinde işin bu tarihte veya daha erken bittiği orta noktadır (gerçekçi baz plan).\n"
        "* **P80 (Güvenli):** %80 güvenilirlik sınırıdır; nakit akışı ve finansman planlamasında ihtiyatlı senaryo olarak kullanılır.\n"
        "* *Not:* İyimser, Olası ve Kötümser bitiş tarihleri eşit girilirse süre deterministik (sabit) kabul edilir."
    )

    st.markdown("---")
    st.markdown("### 5. P6 Kaynak Eğrileri ve 10 Parçalı Kesikli Hakediş Tanımlama")
    st.markdown(
        "Bir aktivitenin süresi ($N$ gün) belirlendikten sonra toplam bütçe ($B$), **10 eşit zaman dilimine (%10'luk bloklara)** ayrılır. "
        "Girilen ağırlıklar $W = [w_1, w_2, \\dots, w_{10}]$ otomatik olarak normalize edilir ($\\sum \\hat{w}_k = 1$), böylece toplam bütçe kuruşu kuruşuna korunur."
    )
    st.table(pd.DataFrame([
        {"Hakediş Eğrisi": "Doğrusal (Linear)", "10 Dilim Profili": "10, 10, 10, 10, 10, 10, 10, 10, 10, 10", "Şantiye Karşılığı": "Sabit ekip ve sabit tempo ile ilerleyen işler"},
        {"Hakediş Eğrisi": "Çan Eğrisi (Bell)", "10 Dilim Profili": "2, 5, 10, 15, 18, 18, 15, 10, 5, 2", "Şantiye Karşılığı": "Yavaş başlayıp ortada pik yapan işler (kaba inşaat, cephe)"},
        {"Hakediş Eğrisi": "Ön Yüklü (Front Loaded)", "10 Dilim Profili": "22, 18, 15, 12, 10, 8, 6, 4, 3, 2", "Şantiye Karşılığı": "Ağır malzeme/kazı/ekipman ağırlığı başta olan işler"},
        {"Hakediş Eğrisi": "Arka Yüklü (Back Loaded)", "10 Dilim Profili": "2, 3, 4, 6, 8, 10, 12, 15, 18, 22", "Şantiye Karşılığı": "Test, devreye alma ve kabul odaklı ödemeler"},
        {"Hakediş Eğrisi": "Özel / Kesikli", "10 Dilim Profili": "Kullanıcı tanımlar (Örn: 25, 25, 0, 0, 0, 0, 0, 0, 25, 25)", "Şantiye Karşılığı": "Ara verilen / iki fazlı imalatlar (0 yazılan dilimde ödeme 0 TL olur)"},
    ]))
    st.caption("ℹ️ `Özel / Kesikli` modunda 10'dan az değer girilirse kalan dilimler otomatik `0` ile tamamlanır; sayıların toplamının 100 olması zorunlu değildir.")

    st.markdown("---")
    st.markdown("### 6. Risk ve Fırsat Kütüğü: Veri Girişi ve Etki Süresi Hesabı")
    st.markdown(
        "Risk kütüğünde tanımlanan her kayıt (`R-01`, `O-01` vb.), ilgili aktivitenin **Risk / Fırsat ID** hücresine yazılarak (çoklu atama için virgülle: `R-01, R-02`) ilişkilendirilir."
    )
    st.latex(r"T_{\text{nihai}}^{(i)} = \max\!\left(1,\; T_{\text{baz}}^{(i)} + \sum_{k} B_k^{(i)} \cdot E_k \cdot s_k\right)")
    st.markdown(
        "* $B_k^{(i)} \\sim \\text{Bernoulli}(p_k)$: Her iterasyonda ($i$) riskin gerçekleşip gerçekleşmediğini belirler ($1$ veya $0$). $p_k = \\text{İhtimal (\\%)} / 100$.\n"
        "* $E_k$: Risk gerçekleştiğinde eklenecek/düşülecek **Etki (Gün)** değeridir.\n"
        "* $s_k$: **Risk** için $+1$ (süreyi uzatır), **Fırsat** için $-1$ (süreyi kısaltır).\n"
        "* **Beklenen Değer (Ortalama Etki):** Örneğin `%30` ihtimalli ve `20 gün` etkili bir risk, iterasyonların yaklaşık %30'unda aktiviteye tam `+20 gün` ekler, %70'inde `0 gün` ekler (ortalama beklenen gecikme: $0.30 \\times 20 = 6$ gün).\n"
        "* **Senaryo (What-If) — Risk İptali:** Sol menüden bir veya daha fazla risk seçildiğinde, ilgili risklerin etkisi sıfırlanarak simülasyon ikinci kez koşulur ve **Baz Durum** ile histogram üzerinde kıyaslanır."
    )

    st.markdown("---")
    st.markdown("### 7. Portal Modülleri Arası Çift Yönlü Veri Akışı")
    st.markdown(
        "* **`2_pursantaj.py` → Bu Modül:** `pursantaj.json` yüklendiğinde tüm WBS başlıkları (`📁 Başlık`) ve yaprak aktiviteler (`✅ Aktivite`) bozulmadan gelir. Tek bir blok yükleniyorsa *Üst Grup Çarpanı (%)* ile bloğun proje içindeki payı tanımlanabilir.\n"
        "* **Bu Modül → `2_pursantaj.py`:** Mevcut başlıklar korunarak her kırılımın `Yerel_%` ağırlıkları `%100`'e dengelenir ve doğrudan `2_pursantaj.py`'ye yüklenebilir JSON üretilir.\n"
        "* **Bu Modül ↔ `6_pursantaj_revize.py`:** Sadece `✅ Aktivite` satırlarının nihai `Eski %` ve `Eski TL` değerleri doğrudan revize pursantaj motoruna aktarılabilir."
    )

# ==========================================
# 4. STREAMLIT ARAYÜZÜ
# ==========================================
def render_app():
    # Lokalde test için açık; ana portala yüklerken başına '#' koyun:
    # st.set_page_config(page_title="Hakediş & Nakit Akışı MCS", page_icon="💰", layout="wide")

    bugun = date.today()
    if "hak_proje_adi" not in st.session_state:
        st.session_state.hak_proje_adi = "Fikirtepe 3468/11 Parsel Ortaokul İnşaatı"
    if "hak_sozlesme_bedeli" not in st.session_state:
        st.session_state.hak_sozlesme_bedeli = 433444000.00
    if "hak_sozlesme_tarihi" not in st.session_state:
        st.session_state.hak_sozlesme_tarihi = bugun
    if "hak_yer_teslim" not in st.session_state:
        st.session_state.hak_yer_teslim = bugun + timedelta(days=10)
    if "hak_is_bitim" not in st.session_state:
        st.session_state.hak_is_bitim = bugun + timedelta(days=560)
    if "hak_tasks_df" not in st.session_state:
        st.session_state.hak_tasks_df = get_default_tasks(st.session_state.hak_yer_teslim)
    else:
        st.session_state.hak_tasks_df = ensure_task_columns(st.session_state.hak_tasks_df)
    if "hak_risk_df" not in st.session_state:
        st.session_state.hak_risk_df = get_default_risks()
    if "hak_sim_results" not in st.session_state:
        st.session_state.hak_sim_results = None

    st.title("💰 3 Katmanlı Pursantaj & Aylık Hakediş Simülatörü (MCS)")
    st.caption("Ayrı başlık satırları (çift sayım korumalı), 10 parçalı P6 eğrileri ve Monte Carlo nakit akışı.")

    with st.sidebar:
        st.header("🏢 Proje Künyesi & Sözleşme")
        st.session_state.hak_proje_adi = st.text_input("Proje Adı", value=st.session_state.hak_proje_adi)
        st.session_state.hak_sozlesme_bedeli = st.number_input(
            "Sözleşme Bedeli (TL)", min_value=0.0, value=float(st.session_state.hak_sozlesme_bedeli), step=1000000.0, format="%.2f"
        )
        st.session_state.hak_sozlesme_tarihi = st.date_input("Sözleşme Tarihi", value=st.session_state.hak_sozlesme_tarihi)
        st.session_state.hak_yer_teslim = st.date_input("Yer Teslim Tarihi", value=st.session_state.hak_yer_teslim)
        st.session_state.hak_is_bitim = st.date_input("Sözleşme İş Bitim Tarihi", value=st.session_state.hak_is_bitim)

        sozlesme_suresi = (st.session_state.hak_is_bitim - st.session_state.hak_yer_teslim).days
        st.info(f"📅 Sözleşme Süresi: **{max(sozlesme_suresi, 0)} Gün**")

        st.markdown("---")
        st.header("🎲 Simülasyon & What-If")
        n_sim = st.slider("İterasyon Sayısı", 100, 5000, 1000, step=100)

        risk_options = list(st.session_state.hak_risk_df["ID"].dropna().astype(str).unique())
        iptal_riskler = st.multiselect(
            "🛡️ Senaryo (What-If): İptal Edilecek Riskler",
            options=risk_options,
            default=[],
            help="Seçilen risklerin gecikme etkisi sıfırlanarak Baz Durum ile kıyaslanır."
        )

        st.markdown("---")
        st.header("🔗 Portal Modül Entegrasyonları")

        with st.expander("🏗️ 2_pursantaj.py'den Çek (JSON)", expanded=False):
            p2_carpan = st.number_input("Üst Grup Çarpanı (%)", min_value=0.01, max_value=100.0, value=100.0, step=0.5)
            p2_mod = st.radio("Aktarım Modu", ["Tabloyu Değiştir", "Mevcut Tabloya Ekle"], horizontal=True)
            p2_json = st.file_uploader("pursantaj.json seçin", type=["json"], key="hak_p2_up", label_visibility="collapsed")
            if p2_json is not None and st.button("📥 Pursantaj Ağacını Aktar", use_container_width=True):
                try:
                    raw_p2 = json.load(p2_json)
                    df_imp = parse_pursantaj_v2_json(raw_p2, p2_carpan, st.session_state.hak_yer_teslim, st.session_state.hak_is_bitim)
                    if p2_mod == "Mevcut Tabloya Ekle":
                        st.session_state.hak_tasks_df = ensure_task_columns(pd.concat([st.session_state.hak_tasks_df, df_imp], ignore_index=True))
                    else:
                        st.session_state.hak_tasks_df = df_imp
                    st.session_state.hak_sim_results = None
                    n_h = int((df_imp["Satır Tipi"] == SATIR_BASLIK).sum())
                    n_a = int((df_imp["Satır Tipi"] == SATIR_AKTIVITE).sum())
                    st.success(f"{n_h} başlık + {n_a} aktivite aktarıldı!")
                    st.rerun()
                except Exception as e:
                    st.error(f"Aktarım hatası: {e}")

        with st.expander("⚖️ 6_pursantaj_revize.py'den Çek (JSON)", expanded=False):
            revize_json = st.file_uploader("revize_pursantaj_sonuc.json seçin", type=["json"], key="hak_revize_up", label_visibility="collapsed")
            if revize_json is not None and st.button("📥 Revize Kalemleri Aktar", use_container_width=True):
                try:
                    raw_data = json.load(revize_json)
                    if isinstance(raw_data, list) and len(raw_data) > 0 and "Kalem" in raw_data[0]:
                        df_rev = pd.DataFrame(raw_data)
                        yt, ib = st.session_state.hak_yer_teslim, st.session_state.hak_is_bitim
                        mid_dur = max((ib - yt).days, 30)

                        for col_tl in ["İdare Ödeme (TL)", "Yeni TL", "Eski TL"]:
                            if col_tl in df_rev.columns and df_rev[col_tl].astype(float).sum() > 0:
                                st.session_state.hak_sozlesme_bedeli = float(round(df_rev[col_tl].astype(float).sum(), 2))
                                break

                        pct_col = "Yeni %" if "Yeni %" in df_rev.columns else ("Eski %" if "Eski %" in df_rev.columns else None)
                        yeni_rows = []
                        for i, r in df_rev.iterrows():
                            p_val = safe_float(r.get(pct_col, 0.0)) if pct_col else 0.0
                            yeni_rows.append({
                                "ID": str(i + 1),
                                "Satır Tipi": SATIR_AKTIVITE,
                                "Ana Grup": "FİZİKİ ÜST GRUP",
                                "Disiplin / Alt Grup": "",
                                "İş Kalemi": safe_str(r.get("Kalem")),
                                "Üst Grup %": p_val,
                                "Genel Pursantaj %": 100.0,
                                "İmalat Alt %": 100.0,
                                "Dağılım Tipi": "BetaPERT",
                                "Hakediş Eğrisi": "Doğrusal (Linear)",
                                "Özel Eğri Dilimleri": "",
                                "Başlangıç Tarihi": yt,
                                "İyimser Bitiş": yt + timedelta(days=int(mid_dur * 0.85)),
                                "Olası Bitiş": ib,
                                "Kötümser Bitiş": yt + timedelta(days=int(mid_dur * 1.15)),
                                "Öncüller": "",
                                "Risk / Fırsat ID": "",
                            })
                        st.session_state.hak_tasks_df = ensure_task_columns(pd.DataFrame(yeni_rows))
                        st.session_state.hak_sim_results = None
                        st.success(f"{len(yeni_rows)} kalem aktarıldı!")
                        st.rerun()
                    else:
                        st.error("Dosya `6_pursantaj_revize.py` formatında değil.")
                except Exception as e:
                    st.error(f"Aktarım hatası: {e}")

        st.markdown("---")
        st.header("💾 Proje Kayıt & Şablon")

        def build_project_json():
            payload = {
                "meta": {
                    "proje_adi": st.session_state.hak_proje_adi,
                    "sozlesme_bedeli": st.session_state.hak_sozlesme_bedeli,
                    "sozlesme_tarihi": str(st.session_state.hak_sozlesme_tarihi),
                    "yer_teslim": str(st.session_state.hak_yer_teslim),
                    "is_bitim": str(st.session_state.hak_is_bitim),
                },
                "tasks": serialize_tasks_for_export(st.session_state.hak_tasks_df).to_dict(orient="records"),
                "risks": st.session_state.hak_risk_df.to_dict(orient="records"),
            }
            return json.dumps(payload, ensure_ascii=False, indent=4)

        def build_project_excel():
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                serialize_tasks_for_export(st.session_state.hak_tasks_df).to_excel(writer, index=False, sheet_name="Is_Kalemleri")
                st.session_state.hak_risk_df.to_excel(writer, index=False, sheet_name="Riskler")
            return output.getvalue()

        slug = re.sub(r"[^a-zA-Z0-9_-]", "_", st.session_state.hak_proje_adi)[:35] or "hakedis_projesi"
        c_dl1, c_dl2 = st.columns(2)
        with c_dl1:
            st.download_button("📥 JSON", data=build_project_json(), file_name=f"{slug}.json", mime="application/json", use_container_width=True)
        with c_dl2:
            st.download_button("📥 EXCEL", data=build_project_excel(), file_name=f"{slug}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

        proj_file = st.file_uploader("Kayıtlı proje yükle (JSON / Excel)", type=["json", "xlsx"], key="hak_proj_up")
        if proj_file is not None and st.button("🔄 Projeyi Yükle", type="primary", use_container_width=True):
            try:
                if proj_file.name.endswith(".json"):
                    data = json.load(proj_file)
                    if "meta" in data:
                        m = data["meta"]
                        st.session_state.hak_proje_adi = m.get("proje_adi", st.session_state.hak_proje_adi)
                        st.session_state.hak_sozlesme_bedeli = safe_float(m.get("sozlesme_bedeli"), st.session_state.hak_sozlesme_bedeli)
                        st.session_state.hak_sozlesme_tarihi = to_date(m.get("sozlesme_tarihi"), st.session_state.hak_sozlesme_tarihi)
                        st.session_state.hak_yer_teslim = to_date(m.get("yer_teslim"), st.session_state.hak_yer_teslim)
                        st.session_state.hak_is_bitim = to_date(m.get("is_bitim"), st.session_state.hak_is_bitim)
                    st.session_state.hak_tasks_df = deserialize_tasks(pd.DataFrame(data["tasks"]), st.session_state.hak_yer_teslim)
                    st.session_state.hak_risk_df = pd.DataFrame(data["risks"])
                else:
                    st.session_state.hak_tasks_df = deserialize_tasks(pd.read_excel(proj_file, sheet_name="Is_Kalemleri"), st.session_state.hak_yer_teslim)
                    st.session_state.hak_risk_df = pd.read_excel(proj_file, sheet_name="Riskler")
                st.session_state.hak_sim_results = None
                st.success("Proje başarıyla yüklendi!")
                st.rerun()
            except Exception as e:
                st.error(f"Yükleme hatası: {e}")

        st.download_button("📄 Boş Excel Şablonu İndir", data=generate_excel_template(st.session_state.hak_yer_teslim), file_name="Hakedis_MCS_Sablon.xlsx", use_container_width=True)

    # ÜST DÜZEY SEKMELER: ÇALIŞMA ALANI VE TEKNİK REHBER
    main_tab1, main_tab2 = st.tabs(["🧮 Çalışma Alanı & Simülasyon", "📖 Teknik Kullanım Rehberi & Metodoloji"])

    with main_tab2:
        render_technical_guide()

    with main_tab1:
        with st.expander("🚨 Risk ve Fırsat Kütüğü (İsteğe Bağlı)", expanded=False):
            st.session_state.hak_risk_df = st.data_editor(
                st.session_state.hak_risk_df,
                num_rows="dynamic",
                use_container_width=True,
                height=180,
                column_config={
                    "Tip": st.column_config.SelectboxColumn("Tip", options=["Risk", "Fırsat"], required=True),
                    "İhtimal (%)": st.column_config.NumberColumn("İhtimal (%)", min_value=0.0, max_value=100.0, format="%.1f"),
                    "Etki (Gün)": st.column_config.NumberColumn("Etki (Gün)", min_value=0.0, format="%.1f"),
                },
                key="hak_risk_editor"
            )

        st.subheader("📋 3 Katmanlı İhale Pursantajları, Başlıklar, 10 Parçalı Eğriler ve Tarihler")
        st.caption("**📁 Başlık** satırları yalnızca hiyerarşi ve kıyas içindir; toplam tutar, simülasyon ve nakit akışına **yalnızca ✅ Aktivite** satırları girer.")

        curve_options = list(PRESET_CURVES.keys()) + ["Özel / Kesikli"]
        st.session_state.hak_tasks_df = st.data_editor(
            st.session_state.hak_tasks_df,
            num_rows="dynamic",
            use_container_width=True,
            height=420,
            column_config={
                "Satır Tipi": st.column_config.SelectboxColumn("Tip", options=[SATIR_BASLIK, SATIR_AKTIVITE], default=SATIR_AKTIVITE, required=True, width="small"),
                "Disiplin / Alt Grup": st.column_config.TextColumn("Disiplin / Alt Grup", help="Örn: KAZI VE DOLGU İŞLERİ, DUVAR KAPLAMA İŞLERİ"),
                "Üst Grup %": st.column_config.NumberColumn("1. Üst Grup %", min_value=0.0, max_value=100.0, default=100.0, format="%.2f"),
                "Genel Pursantaj %": st.column_config.NumberColumn("2. Genel %", min_value=0.0, max_value=100.0, default=100.0, format="%.2f"),
                "İmalat Alt %": st.column_config.NumberColumn("3. İmalat Alt %", min_value=0.0, max_value=100.0, default=100.0, format="%.2f"),
                "Dağılım Tipi": st.column_config.SelectboxColumn("Süre Dağılımı", options=["BetaPERT", "Triangular", "Uniform", "Normal"], default="BetaPERT", required=False),
                "Hakediş Eğrisi": st.column_config.SelectboxColumn("Hakediş Eğrisi (P6)", options=curve_options, default="Doğrusal (Linear)", required=False),
                "Özel Eğri Dilimleri": st.column_config.TextColumn("Özel Eğri (10 Parça)", help="10 eşit zaman dilimi ağırlıkları. Örn: 25, 25, 0, 0, 0, 0, 0, 0, 25, 25"),
                "Başlangıç Tarihi": st.column_config.DateColumn("Başlangıç", format="DD.MM.YYYY"),
                "İyimser Bitiş": st.column_config.DateColumn("İyimser Bitiş", format="DD.MM.YYYY"),
                "Olası Bitiş": st.column_config.DateColumn("Olası Bitiş", format="DD.MM.YYYY"),
                "Kötümser Bitiş": st.column_config.DateColumn("Kötümser Bitiş", format="DD.MM.YYYY"),
            },
            key="hak_tasks_editor"
        )

        df_check = ensure_task_columns(st.session_state.hak_tasks_df)
        df_check["Net Pursantaj (%)"] = df_check.apply(
            lambda r: (
                safe_float(r.get("Üst Grup %"), 100.0)
                * safe_float(r.get("Genel Pursantaj %"), 100.0)
                * safe_float(r.get("İmalat Alt %"), 100.0)
            ) / 10000.0,
            axis=1,
        )
        df_check["Tutar (TL)"] = (df_check["Net Pursantaj (%)"] / 100.0) * st.session_state.hak_sozlesme_bedeli

        act_mask = df_check["Satır Tipi"] == SATIR_AKTIVITE
        toplam_net_pct = float(df_check.loc[act_mask, "Net Pursantaj (%)"].sum())
        toplam_tutar = float(df_check.loc[act_mask, "Tutar (TL)"].sum())

        with st.sidebar:
            st.markdown("---")
            st.markdown("**📤 Diğer Portal Modüllerine Aktar**")
            st.download_button(
                label="🏗️ Pursantaj.py'ye Aktar (.json)",
                data=export_for_pursantaj_v2(df_check),
                file_name=f"{slug}_pursantaj_v2.json",
                mime="application/json",
                use_container_width=True,
            )
            st.download_button(
                label="⚖️ Revize Pursantaj'a Aktar (.json)",
                data=export_for_pursantaj_revize(df_check),
                file_name=f"{slug}_revize_pursantaj.json",
                mime="application/json",
                use_container_width=True,
            )

        chk1, chk2, chk3, chk4 = st.columns(4)
        chk1.metric("Toplam Nihai Pursantaj (Aktiviteler)", f"% {toplam_net_pct:.2f}", delta=f"{toplam_net_pct - 100.0:+.2f}%" if abs(toplam_net_pct - 100.0) > 0.01 else "Tam (%100)")
        chk2.metric("Hesaplanan Kalem Toplamı", f"{toplam_tutar:,.2f} ₺")
        chk3.metric("Sözleşme Bedeli", f"{st.session_state.hak_sozlesme_bedeli:,.2f} ₺")
        chk4.metric("Satır Dağılımı", f"{int(act_mask.sum())} Aktivite", delta=f"{int((~act_mask).sum())} Başlık", delta_color="off")

        if st.button("🚀 Monte Carlo Simülasyonunu ve Hakediş Akışını Hesapla", type="primary", use_container_width=True):
            with st.spinner("Monte Carlo iterasyonları ve aylık hakediş dağıtımı hesaplanıyor..."):
                ref_d = st.session_state.hak_yer_teslim
                st_base, et_base, tot_base = run_date_based_mcs(df_check, st.session_state.hak_risk_df, ref_d, n_sim, cancelled_risks=[])

                if iptal_riskler:
                    st_act, et_act, tot_act = run_date_based_mcs(df_check, st.session_state.hak_risk_df, ref_d, n_sim, cancelled_risks=iptal_riskler)
                    scen_label = f"Risk İptali: {', '.join(iptal_riskler)}"
                else:
                    st_act, et_act, tot_act = st_base, et_base, tot_base
                    scen_label = "Baz Durum"

                st.session_state.hak_sim_results = {
                    "ref_date": ref_d,
                    "df_tasks_calc": df_check.copy(),
                    "st_act": st_act,
                    "et_act": et_act,
                    "tot_base": tot_base,
                    "tot_act": tot_act,
                    "scen_label": scen_label,
                }

        if st.session_state.hak_sim_results is not None:
            res = st.session_state.hak_sim_results
            ref_d, tot_act, tot_base = res["ref_date"], res["tot_act"], res["tot_base"]
            soz_bitis_ts = pd.Timestamp(st.session_state.hak_is_bitim)
            soz_bitis_gun = (st.session_state.hak_is_bitim - ref_d).days

            st.divider()
            metric_mode = st.radio(
                "📊 Nakit Akışı ve Gantt İçin Simülasyon Metriği Seçin:",
                options=["Ortalama", "P50 (Medyan)", "P80 (Güvenli)"],
                index=1,
                horizontal=True
            )

            df_m, df_gantt = build_monthly_cashflow(res["df_tasks_calc"], res["st_act"], res["et_act"], ref_d, metric_mode)

            if metric_mode == "Ortalama":
                secili_bitis_gun = float(np.mean(tot_act))
            elif metric_mode == "P50 (Medyan)":
                secili_bitis_gun = float(np.percentile(tot_act, 50))
            else:
                secili_bitis_gun = float(np.percentile(tot_act, 80))

            tahmini_bitis_dt = ref_d + timedelta(days=round(secili_bitis_gun))
            sapma_gun = (tahmini_bitis_dt - st.session_state.hak_is_bitim).days
            yetisme_olasiligi = float(np.mean(tot_act <= soz_bitis_gun) * 100.0)

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Sözleşme İş Bitim Tarihi", st.session_state.hak_is_bitim.strftime("%d.%m.%Y"))
            k2.metric(
                f"Tahmini Bitiş ({metric_mode})",
                tahmini_bitis_dt.strftime("%d.%m.%Y"),
                delta=f"{abs(sapma_gun)} Gün {'Gecikme' if sapma_gun > 0 else 'Erken'}" if sapma_gun != 0 else "Tam Zamanında",
                delta_color="inverse" if sapma_gun > 0 else "normal"
            )
            k3.metric("Sözleşmeye Yetişme Olasılığı", f"% {yetisme_olasiligi:.1f}")
            if not df_m.empty:
                zirve_ay = df_m.loc[df_m["Aylık Hakediş (TL)"].idxmax(), "Ay"]
                zirve_tutar = df_m["Aylık Hakediş (TL)"].max()
                k4.metric("Zirve Hakediş Ayı", zirve_ay, delta=f"{zirve_tutar:,.0f} ₺", delta_color="off")

            tab1, tab2, tab3 = st.tabs([
                "💰 Aylık Hakediş & Nakit Akışı (TL ve %)",
                "📅 Gantt İş Programı",
                "🔄 Senaryo (What-If) & Dağılım Analizi"
            ])

            with tab1:
                if not df_m.empty:
                    ay_listesi = df_m["Ay"].tolist()
                    soz_bitis_ay_str = st.session_state.hak_is_bitim.strftime("%Y-%m")
                    soz_x_idx = ay_listesi.index(soz_bitis_ay_str) if soz_bitis_ay_str in ay_listesi else None

                    st.markdown(f"### 💵 Aylık Parasal Hakediş & Kümülatif S-Eğrisi (TL) — *{metric_mode}*")
                    fig_tl = go.Figure()
                    fig_tl.add_trace(go.Bar(x=df_m["Ay"], y=df_m["Aylık Hakediş (TL)"], name="Aylık Hakediş (TL)", marker_color="#0F2044", yaxis="y1"))
                    fig_tl.add_trace(go.Scatter(x=df_m["Ay"], y=df_m["Kümülatif Hakediş (TL)"], name="Kümülatif Hakediş (TL)", mode="lines+markers", line=dict(color="#D97706", width=3), yaxis="y2"))
                    if soz_x_idx is not None:
                        fig_tl.add_vline(x=soz_x_idx, line_dash="dash", line_color="red", annotation_text="Sözleşme Bitişi", annotation_position="top left")
                    fig_tl.update_layout(
                        plot_bgcolor="white", hovermode="x unified", height=430,
                        xaxis=dict(type="category", title="Ay"),
                        yaxis=dict(title="Aylık Hakediş (TL)", side="left", showgrid=True, gridcolor="#F0F0F0"),
                        yaxis2=dict(title="Kümülatif Hakediş (TL)", side="right", overlaying="y", showgrid=False),
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                    )
                    st.plotly_chart(fig_tl, use_container_width=True)

                    st.markdown("---")

                    st.markdown(f"### 📈 Aylık Fiziksel İlerleme & Kümülatif S-Eğrisi (%) — *{metric_mode}*")
                    fig_pct = go.Figure()
                    fig_pct.add_trace(go.Bar(x=df_m["Ay"], y=df_m["Aylık İlerleme (%)"], name="Aylık İlerleme (%)", marker_color="#2563EB", yaxis="y1"))
                    fig_pct.add_trace(go.Scatter(x=df_m["Ay"], y=df_m["Kümülatif İlerleme (%)"], name="Kümülatif İlerleme (%)", mode="lines+markers", line=dict(color="#DC2626", width=3), yaxis="y2"))
                    if soz_x_idx is not None:
                        fig_pct.add_vline(x=soz_x_idx, line_dash="dash", line_color="red", annotation_text="Sözleşme Bitişi", annotation_position="top left")
                    fig_pct.update_layout(
                        plot_bgcolor="white", hovermode="x unified", height=430,
                        xaxis=dict(type="category", title="Ay"),
                        yaxis=dict(title="Aylık İlerleme (%)", side="left", showgrid=True, gridcolor="#F0F0F0"),
                        yaxis2=dict(title="Kümülatif İlerleme (%)", side="right", overlaying="y", range=[0, 105], showgrid=False),
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                    )
                    st.plotly_chart(fig_pct, use_container_width=True)

                    st.markdown("---")
                    st.markdown("### 📋 Aylık Hakediş Tablosu")
                    st.dataframe(
                        df_m.style.format({
                            "Aylık Hakediş (TL)": "{:,.2f} ₺",
                            "Kümülatif Hakediş (TL)": "{:,.2f} ₺",
                            "Aylık İlerleme (%)": "% {:.2f}",
                            "Kümülatif İlerleme (%)": "% {:.2f}",
                        }),
                        use_container_width=True,
                        hide_index=True
                    )

                    meta_export = {
                        "Proje Adı": st.session_state.hak_proje_adi,
                        "Sözleşme Bedeli (TL)": st.session_state.hak_sozlesme_bedeli,
                        "Sözleşme Tarihi": st.session_state.hak_sozlesme_tarihi.strftime("%d.%m.%Y"),
                        "Yer Teslim Tarihi": st.session_state.hak_yer_teslim.strftime("%d.%m.%Y"),
                        "Sözleşme İş Bitim Tarihi": st.session_state.hak_is_bitim.strftime("%d.%m.%Y"),
                        "Seçili Simülasyon Metriği": metric_mode,
                        "Tahmini Bitiş Tarihi": tahmini_bitis_dt.strftime("%d.%m.%Y"),
                        "Sözleşmeye Yetişme Olasılığı (%)": round(yetisme_olasiligi, 1),
                        "Aktif Senaryo": res["scen_label"],
                    }
                    st.download_button(
                        label="📥 Aylık Hakediş Tablosunu Excel Olarak İndir",
                        data=export_hakedis_excel(df_m, res["df_tasks_calc"], meta_export),
                        file_name=f"{slug}_Aylik_Hakedis_{metric_mode.split()[0]}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )
                else:
                    st.warning("Nakit akışı oluşturmak için en az bir geçerli iş kalemi ve pursantaj değeri girilmelidir.")

            with tab2:
                if not df_gantt.empty:
                    c_g1, c_g2 = st.columns([3, 1])
                    with c_g1:
                        st.markdown(f"### 📅 İş Programı (Gantt) — *{metric_mode}*")
                    with c_g2:
                        gantt_color_by = st.selectbox("Renklendirme:", ["Disiplin / Alt Grup", "Ana Grup", "Hakediş Eğrisi"], label_visibility="collapsed")

                    fig_g = px.timeline(
                        df_gantt, x_start="Başlangıç", x_end="Bitiş", y="Görev",
                        color=gantt_color_by, text="Süre (Gün)",
                        hover_data={"Ana Grup": True, "Disiplin / Alt Grup": True, "Hakediş Eğrisi": True, "Tutar (TL)": ":,.0f", "Net Pursantaj (%)": ":.2f"}
                    )
                    fig_g.add_vline(x=pd.Timestamp(st.session_state.hak_yer_teslim).timestamp() * 1000, line_dash="dot", line_color="green", annotation_text="Yer Teslim")
                    fig_g.add_vline(x=soz_bitis_ts.timestamp() * 1000, line_dash="dash", line_color="red", annotation_text="Sözleşme Bitişi")
                    fig_g.update_layout(plot_bgcolor="white", yaxis=dict(autorange="reversed"), height=max(450, len(df_gantt) * 38), margin=dict(l=10, r=20, t=40, b=10))
                    st.plotly_chart(fig_g, use_container_width=True)

            with tab3:
                st.markdown("### 🔄 Proje Bitiş Tarihi Olasılık Dağılımı (Baz Durum vs What-If)")
                dates_base = [ref_d + timedelta(days=int(round(x))) for x in tot_base]
                dates_act = [ref_d + timedelta(days=int(round(x))) for x in tot_act]

                fig_h = go.Figure()
                fig_h.add_trace(go.Histogram(x=dates_base, name="Baz Durum", opacity=0.6, marker_color="slategray"))
                if res["scen_label"] != "Baz Durum":
                    fig_h.add_trace(go.Histogram(x=dates_act, name=res["scen_label"], opacity=0.65, marker_color="#2563EB"))

                p50_dt = ref_d + timedelta(days=int(round(np.percentile(tot_act, 50))))
                p80_dt = ref_d + timedelta(days=int(round(np.percentile(tot_act, 80))))

                fig_h.add_vline(x=pd.Timestamp(st.session_state.hak_is_bitim).timestamp() * 1000, line_dash="solid", line_color="red", annotation_text="Sözleşme Bitişi")
                fig_h.add_vline(x=pd.Timestamp(p50_dt).timestamp() * 1000, line_dash="dot", line_color="green", annotation_text="P50")
                fig_h.add_vline(x=pd.Timestamp(p80_dt).timestamp() * 1000, line_dash="dash", line_color="black", annotation_text="P80")

                fig_h.update_layout(barmode="overlay", plot_bgcolor="white", xaxis_title="Tahmini Bitiş Tarihi", yaxis_title="İterasyon Sayısı", height=450)
                st.plotly_chart(fig_h, use_container_width=True)


if not os.environ.get("HAKEDIS_TEST_MODE"):
    render_app()