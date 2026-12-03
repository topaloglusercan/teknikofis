import datetime
import html
import io
import json
import os
import re
import sqlite3
import tempfile
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --- 1. SABİTLER VE TEMEL TEMİZLİK / TÜRKÇE FORMAT YARDIMCILARI ---
BASE_COLUMNS = [
    "WBS", "Ad", "Yerel_%", "Kilit", "İlerleme_%",
    "Grup 1", "Grup 2", "Grup 3",
    "Birim", "Metraj", "Birim_Fiyat_Katsayi",
]
GRUP_COLUMNS = ["Grup 1", "Grup 2", "Grup 3"]


def varsayilan_db_yolu():
    """Kalıcı JSON veritabanı dosyasının yolunu döndürür (pursantaj_verileri.json)."""
    try:
        klasor = os.path.dirname(os.path.abspath(__file__))
    except NameError:
        klasor = os.getcwd()
    return os.path.join(klasor, "pursantaj_verileri.json")


def temizle_metin(val, varsayilan=""):
    """None, NaN veya boşluklu değerleri güvenli temiz string'e çevirir."""
    if val is None:
        return varsayilan
    try:
        if pd.isna(val):
            return varsayilan
    except (TypeError, ValueError):
        pass
    metin = str(val).strip()
    return metin if metin else varsayilan


def temizle_grup_degeri(val):
    """Grup hücrelerindeki None/NaN/boş değerleri '-' yapar, baş/son boşlukları siler."""
    temiz = temizle_metin(val, varsayilan="-")
    if temiz.lower() in {"nan", "none", "null"}:
        return "-"
    return temiz


def guvenli_yuzde(val, varsayilan=0.0):
    """Yüzde değerlerini güvenli float'a çevirir ve [0.0, 100.0] aralığına sabitler."""
    if val is None:
        return float(varsayilan)
    try:
        if pd.isna(val):
            return float(varsayilan)
        f = float(val)
        if not np.isfinite(f):
            return float(varsayilan)
        return float(np.clip(f, 0.0, 100.0))
    except (TypeError, ValueError):
        return float(varsayilan)


def guvenli_pozitif_sayi(val, varsayilan=0.0):
    """Metraj, birim fiyat veya katsayı değerlerini >= 0.0 güvenli float'a çevirir."""
    if val is None:
        return float(varsayilan)
    try:
        if pd.isna(val):
            return float(varsayilan)
        f = float(val)
        if not np.isfinite(f) or f < 0:
            return float(varsayilan)
        return f
    except (TypeError, ValueError):
        return float(varsayilan)


def bedel_metni_cozumle(metin):
    """Türkçe ('1.000.000,50') ve uluslararası ('1000000.50') para metinlerini float'a çevirir."""
    ham = temizle_metin(metin, "")
    if not ham:
        return None
    sadece_rakam_ve_ayirici = re.sub(r"[^\d.,]", "", ham)
    if not sadece_rakam_ve_ayirici:
        return None

    virgul_sayisi = sadece_rakam_ve_ayirici.count(",")
    nokta_sayisi = sadece_rakam_ve_ayirici.count(".")

    if virgul_sayisi > 0 and nokta_sayisi > 0:
        if sadece_rakam_ve_ayirici.rfind(",") > sadece_rakam_ve_ayirici.rfind("."):
            temiz = sadece_rakam_ve_ayirici.replace(".", "").replace(",", ".")
        else:
            temiz = sadece_rakam_ve_ayirici.replace(",", "")
    elif virgul_sayisi == 1:
        sag = sadece_rakam_ve_ayirici.split(",")[1]
        temiz = sadece_rakam_ve_ayirici.replace(",", ".") if len(sag) in (1, 2) else sadece_rakam_ve_ayirici.replace(",", "")
    elif virgul_sayisi > 1:
        temiz = sadece_rakam_ve_ayirici.replace(",", "")
    elif nokta_sayisi == 1:
        sag = sadece_rakam_ve_ayirici.split(".")[1]
        temiz = sadece_rakam_ve_ayirici if len(sag) in (1, 2) else sadece_rakam_ve_ayirici.replace(".", "")
    elif nokta_sayisi > 1:
        temiz = sadece_rakam_ve_ayirici.replace(".", "")
    else:
        temiz = sadece_rakam_ve_ayirici

    try:
        deger = float(temiz)
        if not np.isfinite(deger) or deger < 0:
            return None
        return deger
    except ValueError:
        return None


def bedel_bicimlendir(deger):
    """Float değeri Türkçe sayı formatına ('1.000.000,00') çevirir."""
    try:
        val = float(deger)
        if not np.isfinite(val):
            val = 0.0
    except (TypeError, ValueError):
        val = 0.0
    return f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def para_bicimlendir_tr(deger):
    """Float değeri Türkçe para formatına ('1.000.000,00 ₺') çevirir."""
    return f"{bedel_bicimlendir(deger)} ₺"


def yuzde_bicimlendir_tr(deger):
    """Float değeri Türkçe yüzde formatına ('%13,50') çevirir."""
    try:
        val = float(deger)
        if not np.isfinite(val):
            val = 0.0
    except (TypeError, ValueError):
        val = 0.0
    return f"%{val:.2f}".replace(".", ",")


# --- 2. VERİ MODELİ VE ALFANÜMERİK SIRALAMA ---
def wbs_sort_key(wbs_str):
    parts = str(wbs_str).strip().split(".")
    key_parts = []
    for p in parts:
        p = p.strip()
        if p.isdigit():
            key_parts.append((0, int(p), ""))
        else:
            match = re.match(r"^([a-zA-ZçğıöşüÇĞIÖŞÜ]+)(\d+)$", p)
            if match:
                key_parts.append((1, match.group(1).upper(), int(match.group(2))))
            else:
                key_parts.append((2, p.upper(), 0))
    return tuple(key_parts)


def wbs_sirala(df_to_sort):
    if df_to_sort is None or df_to_sort.empty:
        return pd.DataFrame(columns=BASE_COLUMNS) if df_to_sort is None else df_to_sort.copy().reset_index(drop=True)
    df_copy = df_to_sort.copy()
    df_copy["_sort_key"] = df_copy["WBS"].astype(str).apply(wbs_sort_key)
    df_copy = df_copy.sort_values(by="_sort_key", kind="mergesort").drop(columns=["_sort_key"])
    return df_copy.reset_index(drop=True)


def varsayilan_veri_olustur():
    data = [
        {"WBS": "DUV", "Ad": "DUVAR KAPLAMA İŞLERİ", "Yerel_%": 100.0, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-", "Birim": "-", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0},
        {"WBS": "DUV.1", "Ad": "İZOLASYON İŞLERİ (ISI,SES VE SU)", "Yerel_%": 13.5, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-", "Birim": "m²", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0},
        {"WBS": "DUV.2", "Ad": "BRÜT YÜZEY TAMİR, KARA SIVA VE ALÇI SIVA İŞLERİ", "Yerel_%": 48.9, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-", "Birim": "m²", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0},
        {"WBS": "DUV.3", "Ad": "SERAMİK KAPLAMA İŞLERİ", "Yerel_%": 14.5, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-", "Birim": "m²", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0},
        {"WBS": "DUV.4", "Ad": "AHŞAP KAPLAMA İŞLERİ", "Yerel_%": 9.4, "Kilit": True, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-", "Birim": "m²", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0},
        {"WBS": "DUV.5", "Ad": "BOYA İŞLERİ", "Yerel_%": 13.7, "Kilit": False, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-", "Birim": "m²", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0},
    ]
    return veri_cercevesini_normalize_et(pd.DataFrame(data))


def veri_cercevesini_normalize_et(df_raw):
    if df_raw is None or df_raw.empty:
        return pd.DataFrame(columns=BASE_COLUMNS)

    df_norm = df_raw.copy()
    if "WBS" not in df_norm.columns or "Ad" not in df_norm.columns:
        raise ValueError("Veri tablosunda 'WBS' ve 'Ad' sütunları zorunludur.")

    df_norm["WBS"] = df_norm["WBS"].apply(lambda x: temizle_metin(x, ""))
    df_norm = df_norm[df_norm["WBS"] != ""].copy()

    df_norm["Ad"] = df_norm["Ad"].apply(lambda x: temizle_metin(x, "İsimsiz Kalem"))
    if "Yerel_%" not in df_norm.columns:
        df_norm["Yerel_%"] = 0.0
    df_norm["Yerel_%"] = df_norm["Yerel_%"].apply(guvenli_yuzde).round(4)

    if "Kilit" not in df_norm.columns:
        df_norm["Kilit"] = False
    df_norm["Kilit"] = df_norm["Kilit"].fillna(False).astype(bool)

    if "İlerleme_%" not in df_norm.columns:
        df_norm["İlerleme_%"] = 0.0
    df_norm["İlerleme_%"] = df_norm["İlerleme_%"].apply(guvenli_yuzde).round(2)

    for g_col in GRUP_COLUMNS:
        if g_col not in df_norm.columns:
            df_norm[g_col] = "-"
        df_norm[g_col] = df_norm[g_col].apply(temizle_grup_degeri)

    if "Birim" not in df_norm.columns:
        df_norm["Birim"] = "-"
    df_norm["Birim"] = df_norm["Birim"].apply(temizle_grup_degeri)

    if "Metraj" not in df_norm.columns:
        df_norm["Metraj"] = 0.0
    df_norm["Metraj"] = df_norm["Metraj"].apply(guvenli_pozitif_sayi).round(4)

    if "Birim_Fiyat_Katsayi" not in df_norm.columns:
        df_norm["Birim_Fiyat_Katsayi"] = 0.0
    df_norm["Birim_Fiyat_Katsayi"] = df_norm["Birim_Fiyat_Katsayi"].apply(guvenli_pozitif_sayi).round(4)

    return wbs_sirala(df_norm[BASE_COLUMNS])


# --- 3. DİNAMİK EBEVEYN VE ALT AĞAÇ HARİTALARI (O(N)) ---
def _wbs_depth(wbs_str):
    return len(str(wbs_str).strip().split(".")) - 1


def ebeveyn_haritasi_olustur(df):
    if df is None or df.empty:
        return {}
    df_sorted = wbs_sirala(df)
    parent_map = {}
    stack = []
    for wbs in df_sorted["WBS"].astype(str):
        depth = _wbs_depth(wbs)
        while stack and stack[-1][0] >= depth:
            stack.pop()
        parent_map[wbs] = stack[-1][1] if stack else "KÖK"
        stack.append((depth, wbs))
    return parent_map


def cocuk_haritasi_olustur(df, parent_map=None):
    df_sorted = wbs_sirala(df)
    if parent_map is None:
        parent_map = ebeveyn_haritasi_olustur(df_sorted)
    children_map = {}
    for wbs in df_sorted["WBS"].astype(str):
        p = parent_map.get(wbs, "KÖK")
        children_map.setdefault(p, []).append(wbs)
    return children_map


def alt_agac_wbsleri(df, kok_wbs, parent_map=None):
    kok_str = str(kok_wbs)
    children_map = cocuk_haritasi_olustur(df, parent_map)
    sonuc = []
    ziyaret = set()

    def _gez(w):
        if w in ziyaret:
            return
        ziyaret.add(w)
        sonuc.append(w)
        for c in children_map.get(w, []):
            _gez(c)

    if kok_str in set(df["WBS"].astype(str).tolist()):
        _gez(kok_str)
    return sonuc


def get_dynamic_parent(df, target_wbs):
    target_wbs = str(target_wbs).strip()
    if _wbs_depth(target_wbs) == 0:
        return "KÖK"
    return ebeveyn_haritasi_olustur(df).get(target_wbs, "KÖK")


def gorsel_derinlik_haritasi_olustur(parent_map):
    depth_map = {}
    for wbs in parent_map:
        d = 0
        curr = parent_map[wbs]
        ziyaret = {wbs}
        while curr != "KÖK" and curr not in ziyaret:
            ziyaret.add(curr)
            d += 1
            curr = parent_map.get(curr, "KÖK")
        depth_map[wbs] = d
    return depth_map


def etkin_grup_haritasi_olustur(df, grup_col, parent_map):
    ham_harita = {
        str(w): temizle_grup_degeri(g)
        for w, g in zip(df["WBS"].astype(str), df[grup_col])
    }
    etkin_harita = {}
    for wbs in ham_harita:
        curr = wbs
        ziyaret = set()
        bulunan = "-"
        while curr != "KÖK" and curr not in ziyaret:
            ziyaret.add(curr)
            val = ham_harita.get(curr, "-")
            if val != "-":
                bulunan = val
                break
            curr = parent_map.get(curr, "KÖK")
        etkin_harita[wbs] = bulunan
    return etkin_harita


# --- 4. ALFANÜMERİK WBS İŞLEMLERİ ---
def sonraki_wbs_uret(parent_wbs, current_df):
    mevcut_set = set(current_df["WBS"].astype(str).tolist()) if not current_df.empty else set()
    if parent_wbs == "KÖK":
        sayilar = [int(w) for w in mevcut_set if "." not in w and w.isdigit()]
        aday_num = (max(sayilar) + 1) if sayilar else 1
        while str(aday_num) in mevcut_set:
            aday_num += 1
        return str(aday_num)
    prefix = str(parent_wbs) + "."
    parent_parts_len = len(str(parent_wbs).split("."))
    cocuklar = [w for w in mevcut_set if w.startswith(prefix) and len(w.split(".")) == parent_parts_len + 1]
    max_num = 0
    for cocuk in cocuklar:
        son_kisim = cocuk.split(".")[-1]
        if son_kisim.isdigit():
            max_num = max(max_num, int(son_kisim))
        else:
            match = re.search(r"\d+$", son_kisim)
            if match:
                max_num = max(max_num, int(match.group()))
    aday_num = max_num + 1
    while f"{prefix}{aday_num}" in mevcut_set:
        aday_num += 1
    return f"{prefix}{aday_num}"


def wbs_alt_agac_yeniden_numarala_haritasi(dataframe, eski_kok, yeni_kok):
    eski_str = str(eski_kok)
    yeni_str = str(yeni_kok)
    parent_map = ebeveyn_haritasi_olustur(dataframe)
    children_map = cocuk_haritasi_olustur(dataframe, parent_map)
    yeni_harita = {}
    ziyaret = set()

    def _ata(eski_w, yeni_w):
        if eski_w in ziyaret:
            return
        ziyaret.add(eski_w)
        yeni_harita[eski_w] = yeni_w
        for idx_c, cocuk_w in enumerate(children_map.get(eski_w, []), start=1):
            _ata(cocuk_w, f"{yeni_w}.{idx_c}")

    if eski_str in set(dataframe["WBS"].astype(str).tolist()):
        _ata(eski_str, yeni_str)
    return yeni_harita


def wbs_degistir(eski_kok, yeni_kok, dataframe):
    df_copy = dataframe.copy()
    yeni_harita = wbs_alt_agac_yeniden_numarala_haritasi(df_copy, eski_kok, yeni_kok)
    if not yeni_harita:
        return df_copy
    df_copy["WBS"] = df_copy["WBS"].astype(str).apply(lambda x: yeni_harita.get(x, x))
    return df_copy


def wbs_degistir_guvenli(eski_kok, yeni_kok, dataframe):
    eski_str = temizle_metin(eski_kok, "")
    yeni_str = temizle_metin(yeni_kok, "")
    if not yeni_str:
        return False, "❌ Hata: WBS kodu boş olamaz!", {}
    if yeni_str == eski_str:
        return True, dataframe.copy(), {}

    yeni_harita = wbs_alt_agac_yeniden_numarala_haritasi(dataframe, eski_str, yeni_str)
    if not yeni_harita:
        return False, f"❌ Hata: '{eski_str}' numaralı WBS kodu bulunamadı!", {}

    wbs_series = dataframe["WBS"].astype(str)
    tasinan_set = set(yeni_harita.keys())
    diger_wbsler = set(wbs_series[~wbs_series.isin(tasinan_set)].tolist())
    cakisanlar = diger_wbsler.intersection(set(yeni_harita.values()))
    if cakisanlar:
        ornek = sorted(cakisanlar)[0]
        return False, f"❌ Hata: '{ornek}' numaralı WBS kodu zaten kullanılıyor!", {}

    guncel = dataframe.copy()
    guncel["WBS"] = guncel["WBS"].astype(str).apply(lambda x: yeni_harita.get(x, x))
    return True, wbs_sirala(guncel), yeni_harita


def akilli_dengele(old_df, new_df):
    if new_df is None or new_df.empty:
        return pd.DataFrame(columns=BASE_COLUMNS) if new_df is None else new_df.copy()

    temp_df = new_df.copy().reset_index(drop=True)
    temp_df["Yerel_%"] = temp_df["Yerel_%"].apply(guvenli_yuzde)
    temp_df["Kilit"] = temp_df["Kilit"].fillna(False).astype(bool)

    parent_map = ebeveyn_haritasi_olustur(temp_df)
    temp_df["Dyn_Parent"] = temp_df["WBS"].astype(str).map(parent_map)

    old_yerel_map = {}
    if old_df is not None and not old_df.empty:
        old_yerel_map = {str(w): guvenli_yuzde(v) for w, v in zip(old_df["WBS"].astype(str), old_df["Yerel_%"])}

    for p in temp_df["Dyn_Parent"].unique():
        mask = temp_df["Dyn_Parent"] == p
        grup_idx = temp_df.index[mask].tolist()

        degisen_idx = [
            idx for idx in grup_idx
            if str(temp_df.at[idx, "WBS"]) in old_yerel_map
            and not np.isclose(old_yerel_map[str(temp_df.at[idx, "WBS"])], float(temp_df.at[idx, "Yerel_%"]), atol=0.001)
        ]
        if degisen_idx:
            temp_df.loc[degisen_idx, "Kilit"] = True

        locked_mask = mask & temp_df["Kilit"]
        unlocked_mask = mask & ~temp_df["Kilit"]
        locked_sum = float(temp_df.loc[locked_mask, "Yerel_%"].sum())

        if unlocked_mask.sum() == 0 and not np.isclose(locked_sum, 100.0, atol=0.01):
            acilacak_idx = [idx for idx in grup_idx if idx not in degisen_idx]
            if acilacak_idx:
                temp_df.loc[acilacak_idx, "Kilit"] = False
                locked_mask = mask & temp_df["Kilit"]
                unlocked_mask = mask & ~temp_df["Kilit"]
                locked_sum = float(temp_df.loc[locked_mask, "Yerel_%"].sum())

        unlocked_indices = temp_df.index[unlocked_mask].tolist()
        if unlocked_indices:
            remaining = max(0.0, round(100.0 - locked_sum, 4))
            unlocked_current_sum = float(temp_df.loc[unlocked_indices, "Yerel_%"].sum())
            if unlocked_current_sum > 0:
                yeni_degerler = [round(float(temp_df.at[idx, "Yerel_%"]) * (remaining / unlocked_current_sum), 4) for idx in unlocked_indices]
            else:
                esit_pay = round(remaining / len(unlocked_indices), 4)
                yeni_degerler = [esit_pay for _ in unlocked_indices]
            if yeni_degerler:
                fark = round(remaining - sum(yeni_degerler), 4)
                yeni_degerler[-1] = round(max(0.0, yeni_degerler[-1] + fark), 4)
            for idx, val in zip(unlocked_indices, yeni_degerler):
                temp_df.at[idx, "Yerel_%"] = val

    temp_df["Yerel_%"] = temp_df["Yerel_%"].round(4)
    return temp_df.drop(columns=["Dyn_Parent"])


def metrajdan_agirlik_hesapla(raw_df):
    """Hibrit Metraj × Birim Fiyat/Katsayı ağırlık hesabı (Planlama ağırlıklarını korur)."""
    df = veri_cercevesini_normalize_et(raw_df)
    if df.empty:
        return False, "Tablo boş olduğu için ağırlık hesaplanamadı.", 0.0

    parent_map = ebeveyn_haritasi_olustur(df)
    gorsel_derinlik = gorsel_derinlik_haritasi_olustur(parent_map)
    ebeveyn_set = set(parent_map.values()) - {"KÖK"}

    tutar_map = {
        str(row["WBS"]): (float(row["Metraj"]) * float(row["Birim_Fiyat_Katsayi"]) if str(row["WBS"]) not in ebeveyn_set else 0.0)
        for _, row in df.iterrows()
    }

    max_d = max(gorsel_derinlik.values()) if gorsel_derinlik else 0
    children_map = cocuk_haritasi_olustur(df, parent_map)
    for d in range(max_d, -1, -1):
        for w, wd in gorsel_derinlik.items():
            if wd == d and w in ebeveyn_set:
                tutar_map[w] = sum(tutar_map.get(c, 0.0) for c in children_map.get(w, []))

    kok_toplam = sum(tutar_map.get(c, 0.0) for c in children_map.get("KÖK", []))
    if kok_toplam <= 0.0:
        return False, "⚠️ Ağırlık hesaplamak için en az bir alt aktivitede Metraj ve Birim Fiyat/Katsayı değeri sıfırdan büyük olmalıdır.", 0.0

    mevcut_yerel_map = {str(w): float(v) for w, v in zip(df["WBS"].astype(str), df["Yerel_%"])}

    for _, cocuklar in children_map.items():
        metrajli = [c for c in cocuklar if tutar_map.get(c, 0.0) > 0.0]
        planlamali = [c for c in cocuklar if tutar_map.get(c, 0.0) <= 0.0 and mevcut_yerel_map.get(c, 0.0) > 0.0]
        if not metrajli:
            continue

        korunan_toplam = round(sum(mevcut_yerel_map.get(c, 0.0) for c in planlamali), 4)
        if 0.0 < korunan_toplam < 100.0:
            dagitilacak_pay = round(100.0 - korunan_toplam, 4)
        else:
            planlamali = []
            dagitilacak_pay = 100.0

        grup_metraj_toplam = sum(tutar_map.get(c, 0.0) for c in metrajli)
        yeni_paylar = {}
        for c in cocuklar:
            if c in planlamali:
                yeni_paylar[c] = round(mevcut_yerel_map[c], 4)
            elif c in metrajli:
                yeni_paylar[c] = round((tutar_map[c] / grup_metraj_toplam) * dagitilacak_pay, 4)
            else:
                yeni_paylar[c] = 0.0

        hedef_c = metrajli[-1]
        fark = round(100.0 - sum(yeni_paylar.values()), 4)
        yeni_paylar[hedef_c] = round(max(0.0, yeni_paylar[hedef_c] + fark), 4)

        for c in cocuklar:
            df.loc[df["WBS"].astype(str) == c, "Yerel_%"] = yeni_paylar[c]
            df.loc[df["WBS"].astype(str) == c, "Kilit"] = True

    return True, df, round(kok_toplam, 2)


def wbs_hedefe_tasi_coklu_df(df, kaynak_wbs_listesi, hedef_parent_wbs):
    df_temp = df.copy()
    parent_map = ebeveyn_haritasi_olustur(df_temp)
    kokler = {w for w, p in parent_map.items() if p == "KÖK"}
    hedef_str = str(hedef_parent_wbs)

    adaylar = []
    for k_wbs in kaynak_wbs_listesi:
        k_str = str(k_wbs)
        if k_str in kokler or k_str == hedef_str or k_str not in parent_map:
            continue
        if hedef_str in set(alt_agac_wbsleri(df_temp, k_str, parent_map)):
            continue
        adaylar.append(k_str)

    aday_set = set(adaylar)
    gecerli_kaynaklar = []
    for k_str in adaylar:
        ust_secili = False
        curr = parent_map.get(k_str, "KÖK")
        while curr != "KÖK":
            if curr in aday_set:
                ust_secili = True
                break
            curr = parent_map.get(curr, "KÖK")
        if not ust_secili:
            gecerli_kaynaklar.append(k_str)

    if not gecerli_kaynaklar:
        return df_temp

    tasinan_tum = set()
    for k in gecerli_kaynaklar:
        tasinan_tum.update(alt_agac_wbsleri(df_temp, k, parent_map))
    df_temp.loc[df_temp["WBS"].astype(str).isin(tasinan_tum), "Kilit"] = False

    for k_wbs in gecerli_kaynaklar:
        yeni_wbs = sonraki_wbs_uret(hedef_str, df_temp)
        df_temp = wbs_degistir(k_wbs, yeni_wbs, df_temp)

    df_temp = wbs_sirala(df_temp)
    return akilli_dengele(df_temp, df_temp)


def wbs_girinti_artir_df(df, kaynak_wbs):
    kaynak_str = str(kaynak_wbs)
    parent_map = ebeveyn_haritasi_olustur(df)
    parent = parent_map.get(kaynak_str, "KÖK")
    if parent == "KÖK":
        return df.copy(), kaynak_str
    kardesler = wbs_sirala(pd.DataFrame({"WBS": [w for w, p in parent_map.items() if p == parent]}))["WBS"].tolist()
    if kaynak_str not in kardesler:
        return df.copy(), kaynak_str
    idx = kardesler.index(kaynak_str)
    if idx > 0:
        yeni_wbs = sonraki_wbs_uret(kardesler[idx - 1], df)
        yeni_df = wbs_sirala(wbs_degistir(kaynak_str, yeni_wbs, df))
        return akilli_dengele(yeni_df, yeni_df), yeni_wbs
    return df.copy(), kaynak_str


def wbs_girinti_azalt_df(df, kaynak_wbs):
    kaynak_str = str(kaynak_wbs)
    if "." not in kaynak_str:
        return df.copy(), kaynak_str
    parent_map = ebeveyn_haritasi_olustur(df)
    parent = parent_map.get(kaynak_str, "KÖK")
    if parent == "KÖK":
        return df.copy(), kaynak_str
    yeni_wbs = sonraki_wbs_uret(parent_map.get(parent, "KÖK"), df)
    yeni_df = wbs_sirala(wbs_degistir(kaynak_str, yeni_wbs, df))
    return akilli_dengele(yeni_df, yeni_df), yeni_wbs


def wbs_tasi_df(df, kaynak_wbs, yon):
    kaynak_str = str(kaynak_wbs)
    parent_map = ebeveyn_haritasi_olustur(df)
    parent = parent_map.get(kaynak_str, "KÖK")
    kardesler = wbs_sirala(pd.DataFrame({"WBS": [w for w, p in parent_map.items() if p == parent]}))["WBS"].tolist()
    if kaynak_str not in kardesler:
        return df.copy(), kaynak_str
    idx = kardesler.index(kaynak_str)
    hedef_wbs = kardesler[idx - 1] if (yon == "yukari" and idx > 0) else (
        kardesler[idx + 1] if (yon == "asagi" and idx < len(kardesler) - 1) else None
    )
    if hedef_wbs:
        temp_wbs = f"__TEMP_SWAP_{kaynak_str}__"
        df_temp = wbs_degistir(kaynak_str, temp_wbs, df)
        df_temp = wbs_degistir(hedef_wbs, kaynak_str, df_temp)
        df_temp = wbs_degistir(temp_wbs, hedef_wbs, df_temp)
        return wbs_sirala(df_temp), hedef_wbs
    return df.copy(), kaynak_str


def wbs_agaci_kopyala_df(df, kaynak_wbs, kopya_sayisi):
    kaynak_str = str(kaynak_wbs)
    parent_map = ebeveyn_haritasi_olustur(df)
    alt_wbsler = alt_agac_wbsleri(df, kaynak_str, parent_map)
    if not alt_wbsler or kopya_sayisi < 1:
        return df.copy()
    kaynak_agac = df[df["WBS"].astype(str).isin(alt_wbsler)].copy()
    parent = parent_map.get(kaynak_str, "KÖK")
    df_temp = df.copy()
    for i in range(int(kopya_sayisi)):
        yeni_kok_wbs = sonraki_wbs_uret(parent, df_temp)
        yeni_harita = wbs_alt_agac_yeniden_numarala_haritasi(kaynak_agac, kaynak_str, yeni_kok_wbs)
        kopya_agac_i = kaynak_agac.copy()
        kopya_agac_i["WBS"] = kopya_agac_i["WBS"].astype(str).map(yeni_harita)
        kopya_agac_i.loc[kopya_agac_i["WBS"] == yeni_kok_wbs, "Ad"] += f" (Kopya {i + 1})"
        kopya_agac_i["İlerleme_%"] = 0.0
        kopya_agac_i["Kilit"] = False
        df_temp = pd.concat([df_temp, kopya_agac_i], ignore_index=True)
    df_temp = wbs_sirala(df_temp)
    return akilli_dengele(df_temp, df_temp)


def wbs_sil_df(df, silinecek_wbs_listesi):
    if df.empty or not silinecek_wbs_listesi:
        return False, "Silinecek kalem seçilmedi."
    parent_map = ebeveyn_haritasi_olustur(df)
    silinecek_tum = set()
    for w in silinecek_wbs_listesi:
        silinecek_tum.update(alt_agac_wbsleri(df, str(w), parent_map))
    kalan = df[~df["WBS"].astype(str).isin(silinecek_tum)].copy().reset_index(drop=True)
    if kalan.empty:
        return False, "❌ Projedeki tüm kalemler silinemez; en az bir kalem kalmalıdır."
    kalan = wbs_sirala(kalan)
    return True, akilli_dengele(kalan, kalan)


# --- 5. HESAPLAMA MOTORU VE PİVOT ---
def gorsel_isim_olustur(row):
    derinlik = int(row["Gorsel_Derinlik"])
    if row["Dyn_Parent"] == "KÖK":
        icon = "🏗️"
    elif derinlik == 1:
        icon = "🏢"
    elif derinlik == 2:
        icon = "🗂️"
    elif derinlik == 3:
        icon = "📂"
    elif derinlik == 4:
        icon = "📑"
    else:
        icon = "📄"
    prefix = "  " * derinlik + ("└─ " if derinlik > 0 else "")
    return f"{prefix}{icon} {row['Ad']}"


def hesapla_pursantaj(raw_df, proje_bedeli):
    base_df = veri_cercevesini_normalize_et(raw_df)
    if base_df.empty:
        bos = base_df.copy()
        for col in [
            "Dyn_Parent", "Derinlik", "Gorsel_Derinlik", "Is_Leaf", "Kalem Tipi",
            "Ağaç Görünümü", "Genel_%", "Bütçe (TL)", "Hakediş (TL)",
            "Bütçe (TR)", "Hakediş (TR)", "Metraj_Tutar",
            "Etkin_Grup 1", "Etkin_Grup 2", "Etkin_Grup 3",
        ]:
            bos[col] = pd.Series(dtype="object")
        return bos, base_df

    df = base_df.copy()
    parent_map = ebeveyn_haritasi_olustur(df)
    gorsel_derinlik_map = gorsel_derinlik_haritasi_olustur(parent_map)

    df["Dyn_Parent"] = df["WBS"].astype(str).map(parent_map)
    df["Derinlik"] = df["WBS"].astype(str).apply(_wbs_depth)
    df["Gorsel_Derinlik"] = df["WBS"].astype(str).map(gorsel_derinlik_map)

    ebeveyn_set = set(df["Dyn_Parent"].tolist()) - {"KÖK"}
    df["Is_Leaf"] = ~df["WBS"].astype(str).isin(ebeveyn_set)
    df["Kalem Tipi"] = np.where(df["Is_Leaf"], "✅ Aktivite", "🔒 Ana Başlık (Oto)")
    df["Ağaç Görünümü"] = df.apply(gorsel_isim_olustur, axis=1)

    for g_col in GRUP_COLUMNS:
        df[f"Etkin_{g_col}"] = df["WBS"].astype(str).map(etkin_grup_haritasi_olustur(df, g_col, parent_map))

    genel_map = {}
    max_g_derinlik = int(df["Gorsel_Derinlik"].max())
    for d in range(0, max_g_derinlik + 1):
        for idx, row in df[df["Gorsel_Derinlik"] == d].iterrows():
            w = str(row["WBS"])
            rp = row["Dyn_Parent"]
            genel_val = float(row["Yerel_%"]) if rp == "KÖK" else (float(row["Yerel_%"]) / 100.0) * genel_map.get(rp, 100.0)
            genel_map[w] = genel_val
            df.at[idx, "Genel_%"] = genel_val

    df["Bütçe (TL)"] = ((df["Genel_%"] / 100.0) * float(proje_bedeli)).round(2)
    df["Hakediş (TL)"] = 0.0
    leaf_mask = df["Is_Leaf"]
    df.loc[leaf_mask, "Hakediş (TL)"] = (df.loc[leaf_mask, "Bütçe (TL)"] * (df.loc[leaf_mask, "İlerleme_%"] / 100.0)).round(2)

    df["Metraj_Tutar"] = 0.0
    df.loc[leaf_mask, "Metraj_Tutar"] = (df.loc[leaf_mask, "Metraj"] * df.loc[leaf_mask, "Birim_Fiyat_Katsayi"]).round(2)

    for d in range(max_g_derinlik, -1, -1):
        for idx, row in df[df["Gorsel_Derinlik"] == d].iterrows():
            if not row["Is_Leaf"]:
                child_mask = df["Dyn_Parent"] == row["WBS"]
                child_hakedis_sum = float(df.loc[child_mask, "Hakediş (TL)"].sum())
                child_metraj_tutar = float(df.loc[child_mask, "Metraj_Tutar"].sum())
                df.at[idx, "Hakediş (TL)"] = round(child_hakedis_sum, 2)
                df.at[idx, "Metraj_Tutar"] = round(child_metraj_tutar, 2)
                butce = float(df.at[idx, "Bütçe (TL)"])
                calculated_progress = round(min(100.0, max(0.0, (child_hakedis_sum / butce) * 100.0)), 2) if butce > 0 else 0.0
                df.at[idx, "İlerleme_%"] = calculated_progress
                base_df.at[idx, "İlerleme_%"] = calculated_progress

    df["Bütçe (TR)"] = df["Bütçe (TL)"].apply(para_bicimlendir_tr)
    df["Hakediş (TR)"] = df["Hakediş (TL)"].apply(para_bicimlendir_tr)
    return df, base_df


def pivot_tablo_olustur(computed_df, grup_col):
    if computed_df is None or computed_df.empty:
        bos = pd.DataFrame(columns=[
            grup_col, "Kalem_Sayisi", "Toplam_Butce", "Gerceklesen_Hakedis",
            "Bütçe (TR)", "Hakediş (TR)", "Gerçekleşme (%)"
        ])
        return bos, []

    etkin_col = f"Etkin_{grup_col}"
    etkin_seri = computed_df[etkin_col] if etkin_col in computed_df.columns else computed_df["WBS"].astype(str).map(
        etkin_grup_haritasi_olustur(computed_df, grup_col, ebeveyn_haritasi_olustur(computed_df))
    )

    yaprak_df = computed_df[computed_df["Is_Leaf"]].copy()
    yaprak_df[grup_col] = etkin_seri[computed_df["Is_Leaf"]].apply(temizle_grup_degeri)
    if yaprak_df.empty:
        bos = pd.DataFrame(columns=[
            grup_col, "Kalem_Sayisi", "Toplam_Butce", "Gerceklesen_Hakedis",
            "Bütçe (TR)", "Hakediş (TR)", "Gerçekleşme (%)"
        ])
        return bos, []

    pivot_data = (
        yaprak_df.groupby(grup_col, dropna=False)
        .agg(Kalem_Sayisi=("WBS", "count"), Toplam_Butce=("Bütçe (TL)", "sum"), Gerceklesen_Hakedis=("Hakediş (TL)", "sum"))
        .reset_index()
    )
    pivot_data["Toplam_Butce"] = pivot_data["Toplam_Butce"].round(2)
    pivot_data["Gerceklesen_Hakedis"] = pivot_data["Gerceklesen_Hakedis"].round(2)
    pivot_data["Bütçe (TR)"] = pivot_data["Toplam_Butce"].apply(para_bicimlendir_tr)
    pivot_data["Hakediş (TR)"] = pivot_data["Gerceklesen_Hakedis"].apply(para_bicimlendir_tr)
    pivot_data["Gerçekleşme (%)"] = np.where(
        pivot_data["Toplam_Butce"] > 0,
        np.clip((pivot_data["Gerceklesen_Hakedis"] / pivot_data["Toplam_Butce"]) * 100.0, 0.0, 100.0),
        0.0,
    ).round(2)

    ebeveyn_gruplari = set(computed_df.loc[~computed_df["Is_Leaf"], grup_col].apply(temizle_grup_degeri).tolist()) - {"-"}
    ezilen_ebeveyn_gruplari = sorted(ebeveyn_gruplari - set(pivot_data[grup_col].tolist()))
    return pivot_data, ezilen_ebeveyn_gruplari


# --- 6. ÇOKLU PROJE JSON VERİTABANI (ATOMİK YAZMA + ESKİ SQLITE MİGRASYONU) ---
def _varsayilan_json_db():
    simdi = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    vars_kayitlar = json.loads(varsayilan_veri_olustur().to_json(orient="records", force_ascii=False))
    return {
        "format_versiyon": "3.0",
        "tip": "pursantaj_veritabani",
        "son_proje_id": 1,
        "son_kayit_id": 0,
        "projeler": [
            {
                "id": 1,
                "ad": "Ana Proje",
                "bedel": 1_000_000.0,
                "guncelleme_zamani": simdi,
                "veri": vars_kayitlar,
            }
        ],
        "ilerleme_kayitlari": [],
    }


def _json_db_yaz(yol, data):
    """JSON veritabanını geçici dosya üzerinden atomik olarak yazar (bozulma koruması)."""
    klasor = os.path.dirname(os.path.abspath(yol))
    os.makedirs(klasor, exist_ok=True)
    icerik = json.dumps(data, ensure_ascii=False, indent=2)
    fd, tmp_yol = tempfile.mkstemp(prefix=".pursantaj_tmp_", suffix=".json", dir=klasor)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(icerik)
        os.replace(tmp_yol, yol)
    except Exception:
        if os.path.exists(tmp_yol):
            try:
                os.remove(tmp_yol)
            except OSError:
                pass
        raise


def sqlite_dan_json_veritabanina_donustur(sqlite_yol):
    """Mevcut bir pursantaj_verileri.db dosyasını v3.0 JSON veritabanı sözlüğüne dönüştürür."""
    with sqlite3.connect(sqlite_yol) as conn:
        projeler = []
        proje_var = conn.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='projeler'").fetchone()
        if proje_var:
            for r in conn.execute("SELECT id, ad, bedel, veri_json, guncelleme_zamani FROM projeler ORDER BY id ASC"):
                df_p = veri_cercevesini_normalize_et(pd.read_json(io.StringIO(r[3])))
                projeler.append({
                    "id": int(r[0]),
                    "ad": str(r[1]),
                    "bedel": float(r[2]),
                    "guncelleme_zamani": str(r[4]),
                    "veri": json.loads(df_p.to_json(orient="records", force_ascii=False)),
                })

        kayitlar = []
        kayit_var = conn.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='ilerleme_kayitlari'").fetchone()
        if kayit_var:
            cols = [c[1] for c in conn.execute("PRAGMA table_info(ilerleme_kayitlari)").fetchall()]
            has_pid = "proje_id" in cols
            sql = (
                "SELECT id, proje_id, guncelleme_tarihi, aciklama, kayit_zamani, bedel, toplam_butce, toplam_hakedis, genel_ilerleme, veri_json, grup_ozet_json FROM ilerleme_kayitlari ORDER BY id ASC"
                if has_pid
                else "SELECT id, 1, guncelleme_tarihi, aciklama, kayit_zamani, bedel, toplam_butce, toplam_hakedis, genel_ilerleme, veri_json, grup_ozet_json FROM ilerleme_kayitlari ORDER BY id ASC"
            )
            for r in conn.execute(sql):
                df_k = veri_cercevesini_normalize_et(pd.read_json(io.StringIO(r[9])))
                kayitlar.append({
                    "id": int(r[0]),
                    "proje_id": int(r[1]),
                    "guncelleme_tarihi": str(r[2]),
                    "aciklama": str(r[3]),
                    "kayit_zamani": str(r[4]),
                    "bedel": float(r[5]),
                    "toplam_butce": float(r[6]),
                    "toplam_hakedis": float(r[7]),
                    "genel_ilerleme": float(r[8]),
                    "veri": json.loads(df_k.to_json(orient="records", force_ascii=False)),
                    "grup_ozet": json.loads(r[10]) if r[10] else {},
                })

    if not projeler:
        return _varsayilan_json_db()

    return {
        "format_versiyon": "3.0",
        "tip": "pursantaj_veritabani",
        "son_proje_id": max(p["id"] for p in projeler),
        "son_kayit_id": max((k["id"] for k in kayitlar), default=0),
        "projeler": projeler,
        "ilerleme_kayitlari": kayitlar,
    }


def _json_db_oku(db_path=None):
    yol = db_baslat(db_path)
    with open(yol, "r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict) or not data.get("projeler"):
        data = _varsayilan_json_db()
        _json_db_yaz(yol, data)
    return yol, data


def db_baslat(db_path=None):
    """JSON veritabanını hazırlar; yoksa aynı klasördeki eski .db dosyasını otomatik taşır."""
    yol = db_path or varsayilan_db_yolu()
    if not os.path.exists(yol):
        eski_sqlite = os.path.join(os.path.dirname(os.path.abspath(yol)), "pursantaj_verileri.db")
        if db_path is None and os.path.exists(eski_sqlite):
            try:
                data = sqlite_dan_json_veritabanina_donustur(eski_sqlite)
            except Exception:
                data = _varsayilan_json_db()
        else:
            data = _varsayilan_json_db()
        _json_db_yaz(yol, data)
    return yol


def projeleri_listele(db_path=None):
    _, data = _json_db_oku(db_path)
    sirali = sorted(data["projeler"], key=lambda p: int(p["id"]))
    return [
        {
            "id": int(p["id"]),
            "ad": str(p["ad"]),
            "bedel": float(p["bedel"]),
            "guncelleme_zamani": str(p.get("guncelleme_zamani", "")),
        }
        for p in sirali
    ]


def proje_yukle(proje_id, db_path=None):
    _, data = _json_db_oku(db_path)
    for p in data["projeler"]:
        if int(p["id"]) == int(proje_id):
            df = veri_cercevesini_normalize_et(pd.DataFrame(p.get("veri", [])))
            return {
                "id": int(p["id"]),
                "ad": str(p["ad"]),
                "bedel": float(p["bedel"]),
                "df": df,
                "guncelleme_zamani": str(p.get("guncelleme_zamani", "")),
            }
    return None


def proje_olustur(ad, bedel=1_000_000.0, raw_df=None, db_path=None):
    yol, data = _json_db_oku(db_path)
    temiz_ad = temizle_metin(ad, "")
    if not temiz_ad:
        return False, "Proje adı boş olamaz."
    if any(str(p["ad"]).strip().lower() == temiz_ad.lower() for p in data["projeler"]):
        return False, f"'{temiz_ad}' adında bir proje zaten mevcut."

    yeni_id = max([int(p["id"]) for p in data["projeler"]] + [int(data.get("son_proje_id", 0))]) + 1
    df_init = veri_cercevesini_normalize_et(raw_df) if raw_df is not None else varsayilan_veri_olustur()
    simdi = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    data["projeler"].append({
        "id": yeni_id,
        "ad": temiz_ad,
        "bedel": float(bedel),
        "guncelleme_zamani": simdi,
        "veri": json.loads(df_init.to_json(orient="records", force_ascii=False)),
    })
    data["son_proje_id"] = yeni_id
    _json_db_yaz(yol, data)
    return True, yeni_id


def proje_yeniden_adlandir(proje_id, yeni_ad, db_path=None):
    yol, data = _json_db_oku(db_path)
    temiz_ad = temizle_metin(yeni_ad, "")
    if not temiz_ad:
        return False, "Proje adı boş olamaz."
    for p in data["projeler"]:
        if int(p["id"]) != int(proje_id) and str(p["ad"]).strip().lower() == temiz_ad.lower():
            return False, f"'{temiz_ad}' adında başka bir proje zaten var."
    for p in data["projeler"]:
        if int(p["id"]) == int(proje_id):
            p["ad"] = temiz_ad
            _json_db_yaz(yol, data)
            return True, "Proje adı güncellendi."
    return False, "Proje bulunamadı."


def proje_sil(proje_id, db_path=None):
    yol, data = _json_db_oku(db_path)
    if len(data["projeler"]) <= 1:
        return False, "Sistemdeki son proje silinemez."
    data["projeler"] = [p for p in data["projeler"] if int(p["id"]) != int(proje_id)]
    data["ilerleme_kayitlari"] = [k for k in data["ilerleme_kayitlari"] if int(k["proje_id"]) != int(proje_id)]
    _json_db_yaz(yol, data)
    return True, "Proje silindi."


def aktif_durum_kaydet(raw_df, bedel, proje_id=1, db_path=None):
    yol, data = _json_db_oku(db_path)
    temiz_df = veri_cercevesini_normalize_et(raw_df)
    veri_list = json.loads(temiz_df.to_json(orient="records", force_ascii=False))
    simdi = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for p in data["projeler"]:
        if int(p["id"]) == int(proje_id):
            p["bedel"] = float(bedel)
            p["veri"] = veri_list
            p["guncelleme_zamani"] = simdi
            break
    _json_db_yaz(yol, data)
    return simdi


def guncelleme_kaydet(guncelleme_tarihi, aciklama, raw_df, bedel, proje_id=1, db_path=None):
    yol, data = _json_db_oku(db_path)
    comp_df, synced_base = hesapla_pursantaj(raw_df, bedel)
    toplam_butce = round(float(comp_df.loc[comp_df["Is_Leaf"], "Bütçe (TL)"].sum()), 2) if not comp_df.empty else 0.0
    toplam_hakedis = round(float(comp_df.loc[comp_df["Is_Leaf"], "Hakediş (TL)"].sum()), 2) if not comp_df.empty else 0.0
    genel_ilerleme = round((toplam_hakedis / toplam_butce * 100.0), 2) if toplam_butce > 0 else 0.0

    grup_ozet = {}
    for g_col in GRUP_COLUMNS:
        piv, _ = pivot_tablo_olustur(comp_df, g_col)
        grup_ozet[g_col] = [
            {
                "Grup": str(r[g_col]),
                "Kalem_Sayisi": int(r["Kalem_Sayisi"]),
                "Toplam_Butce": float(r["Toplam_Butce"]),
                "Gerceklesen_Hakedis": float(r["Gerceklesen_Hakedis"]),
                "Gerceklesme_%": float(r["Gerçekleşme (%)"]),
            }
            for _, r in piv.iterrows()
        ]

    tarih_str = (
        guncelleme_tarihi.strftime("%Y-%m-%d")
        if isinstance(guncelleme_tarihi, (datetime.date, datetime.datetime))
        else temizle_metin(guncelleme_tarihi, datetime.date.today().strftime("%Y-%m-%d"))
    )
    aciklama_str = temizle_metin(aciklama, f"{tarih_str} Güncellemesi")
    kayit_zamani = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    veri_list = json.loads(synced_base.to_json(orient="records", force_ascii=False))

    yeni_kid = max([int(k["id"]) for k in data["ilerleme_kayitlari"]] + [int(data.get("son_kayit_id", 0))]) + 1
    data["ilerleme_kayitlari"].append({
        "id": yeni_kid,
        "proje_id": int(proje_id),
        "guncelleme_tarihi": tarih_str,
        "aciklama": aciklama_str,
        "kayit_zamani": kayit_zamani,
        "bedel": float(bedel),
        "toplam_butce": toplam_butce,
        "toplam_hakedis": toplam_hakedis,
        "genel_ilerleme": genel_ilerleme,
        "veri": veri_list,
        "grup_ozet": grup_ozet,
    })
    data["son_kayit_id"] = yeni_kid

    for p in data["projeler"]:
        if int(p["id"]) == int(proje_id):
            p["bedel"] = float(bedel)
            p["veri"] = veri_list
            p["guncelleme_zamani"] = kayit_zamani
            break

    _json_db_yaz(yol, data)
    return yeni_kid


def guncellemeleri_listele(proje_id=1, db_path=None):
    _, data = _json_db_oku(db_path)
    eslesen = [k for k in data["ilerleme_kayitlari"] if int(k["proje_id"]) == int(proje_id)]
    eslesen.sort(key=lambda k: (str(k["guncelleme_tarihi"]), int(k["id"])), reverse=True)
    return [
        {
            "id": int(k["id"]),
            "guncelleme_tarihi": str(k["guncelleme_tarihi"]),
            "aciklama": str(k["aciklama"]),
            "kayit_zamani": str(k.get("kayit_zamani", "")),
            "bedel": float(k["bedel"]),
            "toplam_butce": float(k["toplam_butce"]),
            "toplam_hakedis": float(k["toplam_hakedis"]),
            "genel_ilerleme": float(k["genel_ilerleme"]),
            "grup_ozet": k.get("grup_ozet", {}),
        }
        for k in eslesen
    ]


def guncelleme_detay_getir(kayit_id, db_path=None):
    _, data = _json_db_oku(db_path)
    for k in data["ilerleme_kayitlari"]:
        if int(k["id"]) == int(kayit_id):
            df = veri_cercevesini_normalize_et(pd.DataFrame(k.get("veri", [])))
            return {
                "id": int(k["id"]),
                "proje_id": int(k["proje_id"]),
                "guncelleme_tarihi": str(k["guncelleme_tarihi"]),
                "aciklama": str(k["aciklama"]),
                "kayit_zamani": str(k.get("kayit_zamani", "")),
                "bedel": float(k["bedel"]),
                "toplam_butce": float(k["toplam_butce"]),
                "toplam_hakedis": float(k["toplam_hakedis"]),
                "genel_ilerleme": float(k["genel_ilerleme"]),
                "df": df,
                "grup_ozet": k.get("grup_ozet", {}),
            }
    return None


def guncelleme_sil(kayit_id, db_path=None):
    yol, data = _json_db_oku(db_path)
    data["ilerleme_kayitlari"] = [k for k in data["ilerleme_kayitlari"] if int(k["id"]) != int(kayit_id)]
    _json_db_yaz(yol, data)


# --- 7. TAM VERİTABANI & TEK PROJE JSON YEDEKLEME / GERİ YÜKLEME ---
def tum_veritabani_json_olustur(db_path=None):
    """Tüm projeleri ve tüm geçmiş kayıtları içeren pursantaj_verileri.json metnini döndürür."""
    _, data = _json_db_oku(db_path)
    return json.dumps(data, ensure_ascii=False, indent=2)


def tam_paket_json_olustur(proje_adi, raw_df, bedel, proje_id=1, db_path=None):
    """Aktif projenin tablosu, sözleşme bedeli ve geçmiş güncellemelerini tek JSON paketine çevirir."""
    temiz_df = veri_cercevesini_normalize_et(raw_df)
    kayitlar = guncellemeleri_listele(proje_id=proje_id, db_path=db_path)
    detayli_kayitlar = []
    for k in reversed(kayitlar):
        d = guncelleme_detay_getir(k["id"], db_path=db_path)
        if d:
            detayli_kayitlar.append({
                "guncelleme_tarihi": d["guncelleme_tarihi"],
                "aciklama": d["aciklama"],
                "kayit_zamani": d["kayit_zamani"],
                "bedel": d["bedel"],
                "veri": json.loads(d["df"].to_json(orient="records", force_ascii=False)),
            })

    paket = {
        "format_versiyon": "2.0",
        "tip": "pursantaj_tam_paket",
        "olusturma_zamani": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "proje_adi": proje_adi,
        "bedel": float(bedel),
        "aktif_veri": json.loads(temiz_df.to_json(orient="records", force_ascii=False)),
        "kayitli_guncellemeler": detayli_kayitlar,
    }
    return json.dumps(paket, ensure_ascii=False, indent=2)


def tam_paket_json_yukle(json_icerik, proje_id=1, db_path=None):
    """
    3 JSON formatını otomatik algılar:
      1) 'pursantaj_veritabani' (tüm projeler + tüm geçmiş -> tüm veritabanını geri yükler)
      2) 'pursantaj_tam_paket' (aktif proje + bedel + geçmiş)
      3) Eski liste formatı ([{WBS, Ad, ...}])
    """
    veri = json.loads(json_icerik) if isinstance(json_icerik, (str, bytes)) else json_icerik

    if isinstance(veri, list):
        df = dosya_yukle_df(pd.DataFrame(veri))
        return {"tip": "liste", "df": df, "bedel": None, "yuklenen_kayit_sayisi": 0, "proje_adi": None}

    if isinstance(veri, dict) and veri.get("tip") == "pursantaj_veritabani":
        if not veri.get("projeler"):
            raise ValueError("JSON veritabanında proje bulunamadı.")
        yol = db_baslat(db_path)
        # Her proje verisini normalize ederek güvenli yaz
        temiz_projeler = []
        for p in veri["projeler"]:
            df_p = dosya_yukle_df(pd.DataFrame(p.get("veri", [])))
            temiz_projeler.append({
                "id": int(p["id"]),
                "ad": temizle_metin(p.get("ad"), f"Proje {p['id']}"),
                "bedel": float(p.get("bedel", 1_000_000.0)),
                "guncelleme_zamani": str(p.get("guncelleme_zamani", "")),
                "veri": json.loads(df_p.to_json(orient="records", force_ascii=False)),
            })
        kayitlar = veri.get("ilerleme_kayitlari", [])
        yeni_db = {
            "format_versiyon": "3.0",
            "tip": "pursantaj_veritabani",
            "son_proje_id": max(p["id"] for p in temiz_projeler),
            "son_kayit_id": max((int(k["id"]) for k in kayitlar), default=0),
            "projeler": temiz_projeler,
            "ilerleme_kayitlari": kayitlar,
        }
        _json_db_yaz(yol, yeni_db)
        ilk = proje_yukle(temiz_projeler[0]["id"], db_path=yol)
        return {
            "tip": "veritabani",
            "proje_id": ilk["id"],
            "proje_adi": ilk["ad"],
            "df": ilk["df"],
            "bedel": ilk["bedel"],
            "yuklenen_kayit_sayisi": len(kayitlar),
            "yuklenen_proje_sayisi": len(temiz_projeler),
        }

    if isinstance(veri, dict) and veri.get("tip") == "pursantaj_tam_paket":
        df = dosya_yukle_df(pd.DataFrame(veri.get("aktif_veri", [])))
        bedel = float(veri.get("bedel", 1_000_000.0))
        kayitlar = veri.get("kayitli_guncellemeler", [])

        yol, data = _json_db_oku(db_path)
        data["ilerleme_kayitlari"] = [k for k in data["ilerleme_kayitlari"] if int(k["proje_id"]) != int(proje_id)]
        _json_db_yaz(yol, data)

        eklenen = 0
        for k in kayitlar:
            k_df = dosya_yukle_df(pd.DataFrame(k.get("veri", [])))
            guncelleme_kaydet(
                guncelleme_tarihi=k.get("guncelleme_tarihi", datetime.date.today().strftime("%Y-%m-%d")),
                aciklama=k.get("aciklama", "Yedekten Yüklendi"),
                raw_df=k_df,
                bedel=float(k.get("bedel", bedel)),
                proje_id=proje_id,
                db_path=yol,
            )
            eklenen += 1

        aktif_durum_kaydet(df, bedel, proje_id=proje_id, db_path=yol)
        return {
            "tip": "tam_paket",
            "df": df,
            "bedel": bedel,
            "yuklenen_kayit_sayisi": eklenen,
            "proje_adi": veri.get("proje_adi"),
        }

    raise ValueError("Desteklenmeyen JSON dosya formatı.")


# --- 8. TREND VE İKİ DÖNEM ARASI HAKEDİŞ FARKI ---
def grup_trend_tablosu_olustur(kayitlar, grup_col):
    if not kayitlar:
        return pd.DataFrame()
    sirali = sorted(kayitlar, key=lambda x: (x["guncelleme_tarihi"], x["id"]))
    satirlar = []
    etiket_sayac = {}
    for k in sirali:
        baz_etiket = k["guncelleme_tarihi"]
        etiket_sayac[baz_etiket] = etiket_sayac.get(baz_etiket, 0) + 1
        etiket = baz_etiket if etiket_sayac[baz_etiket] == 1 else f"{baz_etiket} (#{etiket_sayac[baz_etiket]})"
        satir = {"Tarih": etiket, "Genel Proje (%)": float(k["genel_ilerleme"])}
        for item in k.get("grup_ozet", {}).get(grup_col, []):
            satir[str(item["Grup"])] = float(item["Gerceklesme_%"])
        satirlar.append(satir)
    return pd.DataFrame(satirlar).set_index("Tarih").fillna(0.0)


def ilerleme_trend_kombo_verisi(kayitlar, grup_col, secili_seri="Genel Proje (%)"):
    trend_df = grup_trend_tablosu_olustur(kayitlar, grup_col)
    if trend_df.empty:
        return pd.DataFrame(columns=["Tarih", "Kümülatif İlerleme (%)", "Periyodik İlerleme (%)"])
    if secili_seri not in trend_df.columns:
        secili_seri = "Genel Proje (%)"
    kumulatif = trend_df[secili_seri].astype(float).tolist()
    tarihler = trend_df.index.tolist()
    periyodik = [round(val, 2) if i == 0 else round(val - kumulatif[i - 1], 2) for i, val in enumerate(kumulatif)]
    return pd.DataFrame({
        "Tarih": tarihler,
        "Kümülatif İlerleme (%)": [round(v, 2) for v in kumulatif],
        "Periyodik İlerleme (%)": periyodik,
    })


def donem_farki_hesapla(eski_raw_df, eski_bedel, yeni_raw_df, yeni_bedel):
    eski_comp, _ = hesapla_pursantaj(eski_raw_df, eski_bedel)
    yeni_comp, _ = hesapla_pursantaj(yeni_raw_df, yeni_bedel)

    eski_map = {
        str(r["WBS"]): {"İlerleme_%": float(r["İlerleme_%"]), "Hakediş (TL)": float(r["Hakediş (TL)"])}
        for _, r in eski_comp.iterrows()
    }

    satirlar = []
    for _, r in yeni_comp.iterrows():
        w = str(r["WBS"])
        e = eski_map.get(w, {"İlerleme_%": 0.0, "Hakediş (TL)": 0.0})
        yeni_il, eski_il = float(r["İlerleme_%"]), float(e["İlerleme_%"])
        yeni_hak, eski_hak = float(r["Hakediş (TL)"]), float(e["Hakediş (TL)"])
        satirlar.append({
            "WBS": w,
            "Ağaç Görünümü": r["Ağaç Görünümü"],
            "Ad": r["Ad"],
            "Kalem Tipi": r["Kalem Tipi"],
            "Is_Leaf": bool(r["Is_Leaf"]),
            "Etkin_Grup 1": r["Etkin_Grup 1"],
            "Bütçe (TL)": float(r["Bütçe (TL)"]),
            "Bütçe (TR)": r["Bütçe (TR)"],
            "Önceki İlerleme (%)": round(eski_il, 2),
            "Yeni İlerleme (%)": round(yeni_il, 2),
            "Dönem İlerleme Farkı (%)": round(yeni_il - eski_il, 2),
            "Önceki Hakediş (TL)": round(eski_hak, 2),
            "Yeni Hakediş (TL)": round(yeni_hak, 2),
            "Bu Dönem Hakedişi (TL)": round(yeni_hak - eski_hak, 2),
            "Önceki Hakediş (TR)": para_bicimlendir_tr(eski_hak),
            "Yeni Hakediş (TR)": para_bicimlendir_tr(yeni_hak),
            "Bu Dönem Hakedişi (TR)": para_bicimlendir_tr(yeni_hak - eski_hak),
        })

    wbs_fark_df = wbs_sirala(pd.DataFrame(satirlar))
    yaprak = wbs_fark_df[wbs_fark_df["Is_Leaf"]].copy()
    if not yaprak.empty:
        grup_fark_df = (
            yaprak.groupby("Etkin_Grup 1", dropna=False)
            .agg(
                Kalem_Sayisi=("WBS", "count"),
                Butce=("Bütçe (TL)", "sum"),
                Onceki_Hakedis=("Önceki Hakediş (TL)", "sum"),
                Yeni_Hakedis=("Yeni Hakediş (TL)", "sum"),
                Donem_Hakedis=("Bu Dönem Hakedişi (TL)", "sum"),
            )
            .reset_index()
            .rename(columns={"Etkin_Grup 1": "Grup 1"})
        )
        grup_fark_df["Önceki (%)"] = np.where(grup_fark_df["Butce"] > 0, (grup_fark_df["Onceki_Hakedis"] / grup_fark_df["Butce"] * 100.0), 0.0).round(2)
        grup_fark_df["Yeni (%)"] = np.where(grup_fark_df["Butce"] > 0, (grup_fark_df["Yeni_Hakedis"] / grup_fark_df["Butce"] * 100.0), 0.0).round(2)
        grup_fark_df["Dönem Farkı (%)"] = (grup_fark_df["Yeni (%)"] - grup_fark_df["Önceki (%)"]).round(2)
        grup_fark_df["Bütçe (TR)"] = grup_fark_df["Butce"].apply(para_bicimlendir_tr)
        grup_fark_df["Önceki Hakediş (TR)"] = grup_fark_df["Onceki_Hakedis"].apply(para_bicimlendir_tr)
        grup_fark_df["Bu Dönem Hakedişi (TR)"] = grup_fark_df["Donem_Hakedis"].apply(para_bicimlendir_tr)
        grup_fark_df["Yeni Hakediş (TR)"] = grup_fark_df["Yeni_Hakedis"].apply(para_bicimlendir_tr)
    else:
        grup_fark_df = pd.DataFrame()

    onceki_butce = float(eski_comp.loc[eski_comp["Is_Leaf"], "Bütçe (TL)"].sum()) if not eski_comp.empty else 0.0
    onceki_hak = float(eski_comp.loc[eski_comp["Is_Leaf"], "Hakediş (TL)"].sum()) if not eski_comp.empty else 0.0
    yeni_butce = float(yeni_comp.loc[yeni_comp["Is_Leaf"], "Bütçe (TL)"].sum()) if not yeni_comp.empty else 0.0
    yeni_hak = float(yeni_comp.loc[yeni_comp["Is_Leaf"], "Hakediş (TL)"].sum()) if not yeni_comp.empty else 0.0

    onceki_pct = round((onceki_hak / onceki_butce * 100.0), 2) if onceki_butce > 0 else 0.0
    yeni_pct = round((yeni_hak / yeni_butce * 100.0), 2) if yeni_butce > 0 else 0.0

    ozet = {
        "eski_bedel": float(eski_bedel),
        "yeni_bedel": float(yeni_bedel),
        "onceki_hakedis": round(onceki_hak, 2),
        "yeni_hakedis": round(yeni_hak, 2),
        "bu_donem_hakedis": round(yeni_hak - onceki_hak, 2),
        "onceki_ilerleme": onceki_pct,
        "yeni_ilerleme": yeni_pct,
        "donem_ilerleme_farki": round(yeni_pct - onceki_pct, 2),
    }
    return wbs_fark_df, grup_fark_df, ozet


# --- 9. EDİTÖR GÜNCELLEME VE DOSYA YÜKLEME ---
def editor_degisikliklerini_uygula(ana_df, gosterilecek_df, edited_df):
    sonuc = {
        "df": ana_df.copy(),
        "degisim_var": False,
        "wbs_degisti": False,
        "hata": None,
        "engellenen_ebeveynler": [],
        "wbs_yeniden_esleme": {},
    }
    if gosterilecek_df.empty or edited_df.empty:
        return sonuc

    yeni_ana_df = ana_df.copy()
    for i in range(len(gosterilecek_df)):
        eski_w = temizle_metin(gosterilecek_df.iloc[i]["WBS"], "")
        yeni_w = temizle_metin(edited_df.iloc[i]["WBS"], "")
        if eski_w != yeni_w:
            basarili, res, yeni_harita = wbs_degistir_guvenli(eski_w, yeni_w, yeni_ana_df)
            if not basarili:
                sonuc["hata"] = res
                return sonuc
            sonuc["df"] = res
            sonuc["degisim_var"] = True
            sonuc["wbs_degisti"] = True
            sonuc["wbs_yeniden_esleme"] = yeni_harita
            return sonuc

    for i in range(len(gosterilecek_df)):
        eski_row = gosterilecek_df.iloc[i]
        yeni_row = edited_df.iloc[i]
        wbs = str(eski_row["WBS"])
        is_leaf = bool(eski_row["Is_Leaf"])
        hedef_mask = yeni_ana_df["WBS"].astype(str) == wbs

        if temizle_metin(eski_row["Ad"], "İsimsiz Kalem") != temizle_metin(yeni_row["Ad"], "İsimsiz Kalem"):
            yeni_ana_df.loc[hedef_mask, "Ad"] = temizle_metin(yeni_row["Ad"], "İsimsiz Kalem")
            sonuc["degisim_var"] = True

        yeni_kilit = bool(yeni_row["Kilit"]) if pd.notna(yeni_row["Kilit"]) else False
        if bool(eski_row["Kilit"]) != yeni_kilit:
            yeni_ana_df.loc[hedef_mask, "Kilit"] = yeni_kilit
            sonuc["degisim_var"] = True

        for g_col in GRUP_COLUMNS:
            if g_col in edited_df.columns:
                if temizle_grup_degeri(eski_row[g_col]) != temizle_grup_degeri(yeni_row[g_col]):
                    yeni_ana_df.loc[hedef_mask, g_col] = temizle_grup_degeri(yeni_row[g_col])
                    sonuc["degisim_var"] = True

        if "Yerel_%" in edited_df.columns:
            if not np.isclose(guvenli_yuzde(eski_row["Yerel_%"]), guvenli_yuzde(yeni_row["Yerel_%"]), atol=0.005):
                yeni_ana_df.loc[hedef_mask, "Yerel_%"] = guvenli_yuzde(yeni_row["Yerel_%"])
                sonuc["degisim_var"] = True

        if "İlerleme_%" in edited_df.columns:
            if not np.isclose(guvenli_yuzde(eski_row["İlerleme_%"]), guvenli_yuzde(yeni_row["İlerleme_%"]), atol=0.005):
                if is_leaf:
                    yeni_ana_df.loc[hedef_mask, "İlerleme_%"] = round(guvenli_yuzde(yeni_row["İlerleme_%"]), 2)
                    sonuc["degisim_var"] = True
                else:
                    sonuc["engellenen_ebeveynler"].append(wbs)

    if sonuc["degisim_var"]:
        dengeli_df = akilli_dengele(ana_df, yeni_ana_df)
        dengeli_df["Yerel_%"] = dengeli_df["Yerel_%"].round(4)
        sonuc["df"] = dengeli_df
    return sonuc


def metraj_editor_degisikliklerini_uygula(ana_df, yaprak_gosterim_df, edited_metraj_df):
    yeni_df = ana_df.copy()
    degisti = False
    for i in range(len(yaprak_gosterim_df)):
        wbs = str(yaprak_gosterim_df.iloc[i]["WBS"])
        mask = yeni_df["WBS"].astype(str) == wbs
        if not mask.any():
            continue
        if temizle_grup_degeri(yaprak_gosterim_df.iloc[i]["Birim"]) != temizle_grup_degeri(edited_metraj_df.iloc[i]["Birim"]):
            yeni_df.loc[mask, "Birim"] = temizle_grup_degeri(edited_metraj_df.iloc[i]["Birim"])
            degisti = True
        yeni_m = round(guvenli_pozitif_sayi(edited_metraj_df.iloc[i]["Metraj"]), 4)
        if not np.isclose(guvenli_pozitif_sayi(yaprak_gosterim_df.iloc[i]["Metraj"]), yeni_m, atol=0.0001):
            yeni_df.loc[mask, "Metraj"] = yeni_m
            degisti = True
        yeni_bf = round(guvenli_pozitif_sayi(edited_metraj_df.iloc[i]["Birim_Fiyat_Katsayi"]), 4)
        if not np.isclose(guvenli_pozitif_sayi(yaprak_gosterim_df.iloc[i]["Birim_Fiyat_Katsayi"]), yeni_bf, atol=0.0001):
            yeni_df.loc[mask, "Birim_Fiyat_Katsayi"] = yeni_bf
            degisti = True
    return yeni_df, degisti


def yaprak_ilerleme_guncelle(ana_df, computed_df, wbs_ilerleme_eslesmesi):
    yeni_df = ana_df.copy()
    leaf_map = dict(zip(computed_df["WBS"].astype(str), computed_df["Is_Leaf"].astype(bool)))
    degisti = False
    engellenenler = []
    for wbs, yeni_val in wbs_ilerleme_eslesmesi.items():
        wbs_str = str(wbs)
        if not leaf_map.get(wbs_str, False):
            engellenenler.append(wbs_str)
            continue
        temiz_val = round(guvenli_yuzde(yeni_val), 2)
        mask = yeni_df["WBS"].astype(str) == wbs_str
        if mask.any() and not np.isclose(guvenli_yuzde(yeni_df.loc[mask, "İlerleme_%"].iloc[0]), temiz_val, atol=0.005):
            yeni_df.loc[mask, "İlerleme_%"] = temiz_val
            degisti = True
    return yeni_df, degisti, engellenenler


def dosya_yukle_df(imp_df):
    if imp_df is None or imp_df.empty:
        raise ValueError("Yüklenen dosya boş.")
    if "WBS" not in imp_df.columns or "Ad" not in imp_df.columns:
        raise ValueError("Dosyada 'WBS' ve 'Ad' sütunları bulunamadı.")
    temiz = veri_cercevesini_normalize_et(imp_df)
    if temiz.empty:
        raise ValueError("Dosyada geçerli WBS satırı bulunamadı.")
    if temiz["WBS"].duplicated().any():
        tekrar = temiz.loc[temiz["WBS"].duplicated(), "WBS"].unique().tolist()
        raise ValueError(f"Dosyada mükerrer WBS kodları bulundu: {', '.join(tekrar[:5])}")
    return akilli_dengele(temiz, temiz)


# --- 10. ÇOK SAYFALI YÖNETİM EXCEL RAPORU & TEK SAYFA DÖNEM FARKI RAPORLARI ---
def _oto_sutun_genisligi(ws, maks=55):
    for col_idx, col in enumerate(ws.columns, start=1):
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 10), maks)


def excel_sablon_olustur():
    df_sablon = pd.DataFrame({
        "WBS": ["DUV", "DUV.1", "DUV.1.1", "DUV.1.2", "DUV.2"],
        "Ad": ["Duvar İşleri", "Üst Yapı", "Kaba İnşaat", "İnce İşler", "Alt Yapı"],
        "Birim": ["-", "-", "m²", "m²", "m²"],
        "Metraj": [0, 0, 500, 350, 200],
        "Birim_Fiyat_Katsayi": [0, 0, 400, 600, 250],
    })
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_sablon.to_excel(writer, index=False, sheet_name="WBS_Aktarim")
    return output.getvalue()


def excel_olustur(veri_df, proje_bedeli, kayitlar=None, proje_adi="Pursantaj Projesi"):
    veri_df = wbs_sirala(veri_df).reset_index(drop=True)
    wb = Workbook()

    navy_fill = PatternFill(start_color="0F2044", end_color="0F2044", fill_type="solid")
    sub_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    white_bold = Font(bold=True, color="FFFFFF")
    dark_bold = Font(bold=True, color="0F2044")

    ws = wb.active
    ws.title = "Pursantaj_İlerleme"
    ws["A1"] = f"Proje: {proje_adi}"
    ws["A1"].font = Font(bold=True, size=12, color="0F2044")
    ws["L1"] = "Sözleşme Bedeli:"
    ws["L1"].font = Font(bold=True)
    ws["M1"] = float(proje_bedeli)
    ws["M1"].number_format = '#,##0.00 "₺"'

    headers = [
        "WBS", "Ağaç Görünümü", "Kalem Adı", "Yerel Pay (%)", "Genel Pay (%)",
        "İlerleme (%)", "Bütçe (TL)", "Hakediş (TL)", "Grup 1", "Grup 2", "Grup 3",
        "Birim", "Metraj", "Birim Fiyat/Katsayı",
    ]
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_num, value=header)
        cell.font = white_bold
        cell.fill = navy_fill

    wbs_to_row = {str(wbs): idx + 3 for idx, wbs in enumerate(veri_df["WBS"])}

    for idx, row in veri_df.iterrows():
        r = idx + 3
        ws.cell(row=r, column=1, value=str(row["WBS"]))
        ws.cell(row=r, column=2, value=str(row["Ağaç Görünümü"]))
        ws.cell(row=r, column=3, value=str(row["Ad"]))
        ws.cell(row=r, column=4, value=float(row["Yerel_%"]) / 100.0).number_format = "0.00%"

        if row["Dyn_Parent"] == "KÖK" or str(row["Dyn_Parent"]) not in wbs_to_row:
            ws.cell(row=r, column=5, value=f"=D{r}").number_format = "0.00%"
        else:
            ws.cell(row=r, column=5, value=f"=D{r}*E{wbs_to_row[str(row['Dyn_Parent'])]}").number_format = "0.00%"

        if row["Is_Leaf"]:
            ws.cell(row=r, column=6, value=float(row["İlerleme_%"]) / 100.0).number_format = "0.00%"
        else:
            ws.cell(row=r, column=6, value=f"=IF(G{r}>0, H{r}/G{r}, 0)").number_format = "0.00%"

        ws.cell(row=r, column=7, value=f"=$M$1*E{r}").number_format = '#,##0.00 "₺"'

        if row["Is_Leaf"]:
            ws.cell(row=r, column=8, value=f"=G{r}*F{r}").number_format = '#,##0.00 "₺"'
        else:
            real_children = veri_df[veri_df["Dyn_Parent"] == row["WBS"]]["WBS"].astype(str).tolist()
            child_rows = [str(wbs_to_row[c]) for c in real_children if c in wbs_to_row]
            ws.cell(row=r, column=8, value=("=" + "+".join([f"H{cr}" for cr in child_rows])) if child_rows else 0).number_format = '#,##0.00 "₺"'

        ws.cell(row=r, column=9, value=temizle_grup_degeri(row.get("Etkin_Grup 1", row["Grup 1"])))
        ws.cell(row=r, column=10, value=temizle_grup_degeri(row.get("Etkin_Grup 2", row["Grup 2"])))
        ws.cell(row=r, column=11, value=temizle_grup_degeri(row.get("Etkin_Grup 3", row["Grup 3"])))
        ws.cell(row=r, column=12, value=temizle_grup_degeri(row.get("Birim", "-")))
        ws.cell(row=r, column=13, value=float(row.get("Metraj", 0.0))).number_format = "#,##0.00"
        ws.cell(row=r, column=14, value=float(row.get("Birim_Fiyat_Katsayi", 0.0))).number_format = "#,##0.00"

    _oto_sutun_genisligi(ws)

    ws_piv = wb.create_sheet(title="Grup_Pivot_Ozeti")
    curr_row = 1
    for g_col in GRUP_COLUMNS:
        ws_piv.cell(row=curr_row, column=1, value=f"{g_col} Bazlı Özet").font = Font(bold=True, size=11, color="0F2044")
        curr_row += 1
        piv_headers = [g_col, "Aktivite Adedi", "Toplam Bütçe (TL)", "Gerçekleşen Hakediş (TL)", "Fiziksel İlerleme (%)"]
        for c_idx, h in enumerate(piv_headers, 1):
            cell = ws_piv.cell(row=curr_row, column=c_idx, value=h)
            cell.font = white_bold
            cell.fill = navy_fill
        curr_row += 1

        piv_df, _ = pivot_tablo_olustur(veri_df, g_col)
        start_r = curr_row
        for _, prow in piv_df.iterrows():
            ws_piv.cell(row=curr_row, column=1, value=str(prow[g_col]))
            ws_piv.cell(row=curr_row, column=2, value=int(prow["Kalem_Sayisi"]))
            ws_piv.cell(row=curr_row, column=3, value=float(prow["Toplam_Butce"])).number_format = '#,##0.00 "₺"'
            ws_piv.cell(row=curr_row, column=4, value=float(prow["Gerceklesen_Hakedis"])).number_format = '#,##0.00 "₺"'
            ws_piv.cell(row=curr_row, column=5, value=f"=IF(C{curr_row}>0, D{curr_row}/C{curr_row}, 0)").number_format = "0.00%"
            curr_row += 1
        end_r = curr_row - 1
        if end_r >= start_r:
            ws_piv.cell(row=curr_row, column=1, value="GENEL TOPLAM").font = dark_bold
            ws_piv.cell(row=curr_row, column=2, value=f"=SUM(B{start_r}:B{end_r})").font = dark_bold
            c_tot = ws_piv.cell(row=curr_row, column=3, value=f"=SUM(C{start_r}:C{end_r})")
            c_tot.font = dark_bold
            c_tot.number_format = '#,##0.00 "₺"'
            h_tot = ws_piv.cell(row=curr_row, column=4, value=f"=SUM(D{start_r}:D{end_r})")
            h_tot.font = dark_bold
            h_tot.number_format = '#,##0.00 "₺"'
            p_tot = ws_piv.cell(row=curr_row, column=5, value=f"=IF(C{curr_row}>0, D{curr_row}/C{curr_row}, 0)")
            p_tot.font = dark_bold
            p_tot.number_format = "0.00%"
            for ci in range(1, 6):
                ws_piv.cell(row=curr_row, column=ci).fill = sub_fill
            curr_row += 2
    _oto_sutun_genisligi(ws_piv)

    ws_gec = wb.create_sheet(title="Donemsel_Gecmis")
    gec_headers = [
        "Güncelleme Tarihi", "Dönem / Açıklama", "Sözleşme Bedeli (TL)",
        "Kümülatif Hakediş (TL)", "Dönem Hakediş Farkı (TL)",
        "Kümülatif İlerleme (%)", "Periyodik İlerleme (%)",
    ]
    for ci, h in enumerate(gec_headers, 1):
        cell = ws_gec.cell(row=1, column=ci, value=h)
        cell.font = white_bold
        cell.fill = navy_fill

    if kayitlar:
        sirali = sorted(kayitlar, key=lambda x: (x["guncelleme_tarihi"], x["id"]))
        onceki_hak, onceki_pct = 0.0, 0.0
        for idx_k, k in enumerate(sirali, start=2):
            hak, pct = float(k["toplam_hakedis"]), float(k["genel_ilerleme"])
            ws_gec.cell(row=idx_k, column=1, value=k["guncelleme_tarihi"])
            ws_gec.cell(row=idx_k, column=2, value=k["aciklama"])
            ws_gec.cell(row=idx_k, column=3, value=float(k["bedel"])).number_format = '#,##0.00 "₺"'
            ws_gec.cell(row=idx_k, column=4, value=hak).number_format = '#,##0.00 "₺"'
            ws_gec.cell(row=idx_k, column=5, value=round(hak - onceki_hak, 2)).number_format = '#,##0.00 "₺"'
            ws_gec.cell(row=idx_k, column=6, value=pct / 100.0).number_format = "0.00%"
            ws_gec.cell(row=idx_k, column=7, value=round(pct - onceki_pct, 2) / 100.0).number_format = "0.00%"
            onceki_hak, onceki_pct = hak, pct
    else:
        ws_gec.cell(row=2, column=1, value="Henüz kayıtlı dönem güncellemesi bulunmamaktadır.")
    _oto_sutun_genisligi(ws_gec)

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def donem_farki_excel_olustur(proje_adi, eski_etiket, yeni_etiket, wbs_fark_df, grup_fark_df, ozet):
    wb = Workbook()
    ws = wb.active
    ws.title = "Donem_Farki_Ozeti"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    navy = PatternFill(start_color="0F2044", end_color="0F2044", fill_type="solid")
    soft = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    accent = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    white_bold = Font(bold=True, color="FFFFFF")

    ws.merge_cells("A1:I1")
    ws["A1"] = f"{proje_adi} — İKİ DÖNEM ARASI HAKEDİŞ & İLERLEME ÖZET RAPORU"
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["A1"].fill = navy
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:I2")
    ws["A2"] = f"Karşılaştırılan Dönemler: [{eski_etiket}]  →  [{yeni_etiket}]  |  Rapor Tarihi: {datetime.date.today().strftime('%d.%m.%Y')}"
    ws["A2"].font = Font(italic=True, size=10, color="334155")
    ws["A2"].alignment = Alignment(horizontal="center")

    kpi_labels = [
        ("A4", "Sözleşme Bedeli", ozet["yeni_bedel"], '#,##0.00 "₺"'),
        ("C4", "Önceki Kümülatif Hakediş", ozet["onceki_hakedis"], '#,##0.00 "₺"'),
        ("E4", "BU DÖNEM HAKEDİŞİ", ozet["bu_donem_hakedis"], '#,##0.00 "₺"'),
        ("G4", "Yeni Kümülatif Hakediş", ozet["yeni_hakedis"], '#,##0.00 "₺"'),
        ("I4", "Dönem İlerleme Farkı", ozet["donem_ilerleme_farki"] / 100.0, "+0.00%;-0.00%;0.00%"),
    ]
    for cell_ref, lbl, val, num_fmt in kpi_labels:
        col_l = cell_ref[0]
        ws[f"{col_l}4"] = lbl
        ws[f"{col_l}4"].font = Font(bold=True, size=9, color="475569")
        ws[f"{col_l}5"] = val
        ws[f"{col_l}5"].font = Font(bold=True, size=11, color="0F2044")
        ws[f"{col_l}5"].number_format = num_fmt
        ws[f"{col_l}5"].fill = accent if lbl == "BU DÖNEM HAKEDİŞİ" else soft

    headers = [
        "WBS", "Kalem / Hiyerarşi", "Bütçe (TL)",
        "Önceki (%)", "Yeni (%)", "Dönem Farkı (%)",
        "Önceki Hakediş (TL)", "Bu Dönem Hakedişi (TL)", "Yeni Hakediş (TL)",
    ]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=7, column=ci, value=h)
        c.font = white_bold
        c.fill = navy

    r = 8
    for _, row in wbs_fark_df.iterrows():
        ws.cell(row=r, column=1, value=str(row["WBS"]))
        ws.cell(row=r, column=2, value=str(row["Ağaç Görünümü"]))
        ws.cell(row=r, column=3, value=float(row["Bütçe (TL)"])).number_format = '#,##0.00 "₺"'
        ws.cell(row=r, column=4, value=float(row["Önceki İlerleme (%)"]) / 100.0).number_format = "0.00%"
        ws.cell(row=r, column=5, value=float(row["Yeni İlerleme (%)"]) / 100.0).number_format = "0.00%"
        ws.cell(row=r, column=6, value=float(row["Dönem İlerleme Farkı (%)"]) / 100.0).number_format = "+0.00%;-0.00%;0.00%"
        ws.cell(row=r, column=7, value=float(row["Önceki Hakediş (TL)"])).number_format = '#,##0.00 "₺"'
        c_don = ws.cell(row=r, column=8, value=float(row["Bu Dönem Hakedişi (TL)"]))
        c_don.number_format = '#,##0.00 "₺"'
        if float(row["Bu Dönem Hakedişi (TL)"]) > 0:
            c_don.fill = accent
        ws.cell(row=r, column=9, value=float(row["Yeni Hakediş (TL)"])).number_format = '#,##0.00 "₺"'
        if not row["Is_Leaf"]:
            for ci in range(1, 10):
                ws.cell(row=r, column=ci).font = Font(bold=True)
                ws.cell(row=r, column=ci).fill = soft
        r += 1

    _oto_sutun_genisligi(ws, maks=45)
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def donem_farki_html_ozet_olustur(proje_adi, eski_etiket, yeni_etiket, wbs_fark_df, grup_fark_df, ozet):
    p_ad = html.escape(str(proje_adi))
    e_et = html.escape(str(eski_etiket))
    y_et = html.escape(str(yeni_etiket))
    bugun = datetime.date.today().strftime("%d.%m.%Y")

    grup_satirlari = ""
    if grup_fark_df is not None and not grup_fark_df.empty:
        for _, gr in grup_fark_df.iterrows():
            fark_cls = "pos" if float(gr["Donem_Hakedis"]) > 0 else ""
            grup_satirlari += f"""
            <tr>
                <td><strong>{html.escape(str(gr['Grup 1']))}</strong></td>
                <td class="num">{int(gr['Kalem_Sayisi'])}</td>
                <td class="num">{html.escape(str(gr['Bütçe (TR)']))}</td>
                <td class="num">{yuzde_bicimlendir_tr(gr['Önceki (%)'])}</td>
                <td class="num">{yuzde_bicimlendir_tr(gr['Yeni (%)'])}</td>
                <td class="num {fark_cls}">+{yuzde_bicimlendir_tr(gr['Dönem Farkı (%)'])}</td>
                <td class="num {fark_cls}"><strong>{html.escape(str(gr['Bu Dönem Hakedişi (TR)']))}</strong></td>
            </tr>"""

    wbs_satirlari = ""
    for _, wr in wbs_fark_df.iterrows():
        row_cls = "parent-row" if not wr["Is_Leaf"] else ""
        fark_val = float(wr["Bu Dönem Hakedişi (TL)"])
        fark_cls = "pos" if fark_val > 0 else ("neg" if fark_val < 0 else "")
        wbs_satirlari += f"""
        <tr class="{row_cls}">
            <td class="mono">{html.escape(str(wr['WBS']))}</td>
            <td>{html.escape(str(wr['Ağaç Görünümü']))}</td>
            <td class="num">{html.escape(str(wr['Bütçe (TR)']))}</td>
            <td class="num">{yuzde_bicimlendir_tr(wr['Önceki İlerleme (%)'])}</td>
            <td class="num">{yuzde_bicimlendir_tr(wr['Yeni İlerleme (%)'])}</td>
            <td class="num {fark_cls}">{yuzde_bicimlendir_tr(wr['Dönem İlerleme Farkı (%)'])}</td>
            <td class="num">{html.escape(str(wr['Önceki Hakediş (TR)']))}</td>
            <td class="num {fark_cls}"><strong>{html.escape(str(wr['Bu Dönem Hakedişi (TR)']))}</strong></td>
            <td class="num">{html.escape(str(wr['Yeni Hakediş (TR)']))}</td>
        </tr>"""

    return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<title>{p_ad} — Dönem Farkı Özet Raporu</title>
<style>
  @page {{ size: A4 landscape; margin: 10mm; }}
  * {{ box-sizing: border-box; font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, sans-serif; }}
  body {{ margin: 0; padding: 18px; color: #0f172a; background: #ffffff; font-size: 11px; }}
  .header {{ background: linear-gradient(135deg, #0F2044, #1e3a8a); color: #fff; padding: 14px 20px; border-radius: 8px; display: flex; justify-content: space-between; align-items: center; margin-bottom: 14px; }}
  .header h1 {{ margin: 0; font-size: 16px; letter-spacing: 0.3px; }}
  .header .sub {{ font-size: 11px; color: #cbd5e1; margin-top: 3px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(5, 1fr); gap: 10px; margin-bottom: 14px; }}
  .kpi {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 6px; padding: 10px 12px; }}
  .kpi.highlight {{ background: #ecfdf5; border-color: #10b981; }}
  .kpi .lbl {{ font-size: 9px; text-transform: uppercase; color: #64748b; font-weight: 700; letter-spacing: 0.6px; }}
  .kpi .val {{ font-size: 14px; font-weight: 700; color: #0f172a; margin-top: 3px; }}
  .kpi.highlight .val {{ color: #047857; }}
  h2 {{ font-size: 12px; color: #0F2044; margin: 12px 0 6px; border-left: 3px solid #2563eb; padding-left: 8px; }}
  table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; }}
  th {{ background: #0F2044; color: #fff; text-align: left; padding: 6px 8px; font-size: 10px; font-weight: 600; }}
  td {{ padding: 5px 8px; border-bottom: 1px solid #e2e8f0; }}
  th.num, td.num {{ text-align: right; white-space: nowrap; }}
  td.mono {{ font-family: monospace; font-weight: 600; color: #1e40af; }}
  tr.parent-row td {{ background: #f1f5f9; font-weight: 700; }}
  td.pos {{ color: #047857; }}
  td.neg {{ color: #b91c1c; }}
  .footer {{ text-align: right; font-size: 9px; color: #94a3b8; margin-top: 8px; }}
</style>
</head>
<body>
  <div class="header">
    <div>
      <h1>🏗️ {p_ad} — İki Dönem Arası Hakediş & İlerleme Özeti</h1>
      <div class="sub">Baz Dönem: <strong>{e_et}</strong> &nbsp;→&nbsp; Yeni Dönem: <strong>{y_et}</strong></div>
    </div>
    <div style="text-align:right; font-size:10px; color:#e2e8f0;">Rapor Tarihi<br><strong>{bugun}</strong></div>
  </div>

  <div class="kpis">
    <div class="kpi"><div class="lbl">Sözleşme Bedeli</div><div class="val">{para_bicimlendir_tr(ozet['yeni_bedel'])}</div></div>
    <div class="kpi"><div class="lbl">Önceki Hakediş ({yuzde_bicimlendir_tr(ozet['onceki_ilerleme'])})</div><div class="val">{para_bicimlendir_tr(ozet['onceki_hakedis'])}</div></div>
    <div class="kpi highlight"><div class="lbl">Bu Dönem Hakedişi (+{yuzde_bicimlendir_tr(ozet['donem_ilerleme_farki'])})</div><div class="val">{para_bicimlendir_tr(ozet['bu_donem_hakedis'])}</div></div>
    <div class="kpi"><div class="lbl">Yeni Kümülatif Hakediş</div><div class="val">{para_bicimlendir_tr(ozet['yeni_hakedis'])}</div></div>
    <div class="kpi"><div class="lbl">Yeni Genel İlerleme</div><div class="val">{yuzde_bicimlendir_tr(ozet['yeni_ilerleme'])}</div></div>
  </div>

  <h2>Grup 1 Bazlı Dönem Özeti</h2>
  <table>
    <thead>
      <tr>
        <th>Grup 1</th><th class="num">Aktivite</th><th class="num">Bütçe</th>
        <th class="num">Önceki (%)</th><th class="num">Yeni (%)</th>
        <th class="num">Dönem Farkı</th><th class="num">Bu Dönem Hakedişi</th>
      </tr>
    </thead>
    <tbody>{grup_satirlari}</tbody>
  </table>

  <h2>WBS Kalem Bazlı Dönem Karşılaştırması</h2>
  <table>
    <thead>
      <tr>
        <th>WBS</th><th>Kalem / Hiyerarşi</th><th class="num">Bütçe</th>
        <th class="num">Önceki (%)</th><th class="num">Yeni (%)</th><th class="num">Fark (%)</th>
        <th class="num">Önceki Hakediş</th><th class="num">Bu Dönem Hakedişi</th><th class="num">Yeni Hakediş</th>
      </tr>
    </thead>
    <tbody>{wbs_satirlari}</tbody>
  </table>
  <div class="footer">Profesyonel Pursantaj Yönetimi — Tek Sayfa Yönetici Özeti (Yazdırmak / PDF yapmak için Ctrl+P)</div>
</body>
</html>"""