from datetime import datetime
import io
import re
import json
import requests
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from bs4 import BeautifulSoup

#st.set_page_config(page_title="Hakediş Endeks Çekici", layout="wide")

URL_YAPIM = "https://www.hakedis.org/endeksler/yapim-isleri-fiyat-farki-endeksleri-kasim-2013-sonrasi"
URL_AKARYAKIT = "https://www.hakedis.org/endeksler/epdk-akaryakit-bayi-satis-fiyatlari-aylik-ortalama"

AYLAR = [
    "OCAK", "ŞUBAT", "MART", "NİSAN", "MAYIS", "HAZİRAN",
    "TEMMUZ", "AĞUSTOS", "EYLÜL", "EKİM", "KASIM", "ARALIK"
]

AY_GORUNUM = {
    "OCAK": "Ocak", "ŞUBAT": "Şubat", "MART": "Mart", "NİSAN": "Nisan",
    "MAYIS": "Mayıs", "HAZİRAN": "Haziran", "TEMMUZ": "Temmuz", "AĞUSTOS": "Ağustos",
    "EYLÜL": "Eylül", "EKİM": "Ekim", "KASIM": "Kasım", "ARALIK": "Aralık",
}

AY_ESLEME = {
    "OCAK": ["ocak", "01"],
    "ŞUBAT": ["şubat", "subat", "02"],
    "MART": ["mart", "03"],
    "NİSAN": ["nisan", "04"],
    "MAYIS": ["mayıs", "mayis", "05"],
    "HAZİRAN": ["haziran", "06"],
    "TEMMUZ": ["temmuz", "07"],
    "AĞUSTOS": ["ağustos", "agustos", "08"],
    "EYLÜL": ["eylül", "eylul", "09"],
    "EKİM": ["ekim", "10"],
    "KASIM": ["kasım", "kasim", "11"],
    "ARALIK": ["aralık", "aralik", "12"],
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
}


def norm(text: str) -> str:
    t = str(text).strip().replace("İ", "i").replace("I", "ı").lower()
    return re.sub(r"\s+", " ", t)


def ay_eslesir_mi(metin: str, ay: str) -> bool:
    t = norm(metin)
    return any(k == t or k in t for k in AY_ESLEME[ay])


def onceki_donem(yil: int, ay: str) -> tuple[int, str]:
    idx = AYLAR.index(ay)
    if idx == 0:
        return yil - 1, AYLAR[-1]
    return yil, AYLAR[idx - 1]


def tr_float(deger: str) -> float | None:
    s = str(deger).strip()
    if not s or s in ("-", "nan", "None", "Bulunamadı"):
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def format_tr(sayi: float | None, ondalik: int = 6) -> str:
    if sayi is None:
        return "Bulunamadı"
    return f"{sayi:.{ondalik}f}".replace(".", ",")


@st.cache_data(ttl=1800, show_spinner=False)
def sayfa_cek(url: str):
    resp = requests.get(url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    resp.encoding = resp.apparent_encoding or "utf-8"

    tablolar = []
    soup = BeautifulSoup(resp.text, "html.parser")
    for idx, table in enumerate(soup.find_all("table")):
        prev_h = table.find_previous(["h1", "h2", "h3", "h4", "h5", "caption", "p", "div"])
        baslik = prev_h.get_text(" ", strip=True)[:100] if prev_h else f"Tablo {idx+1}"

        rows = []
        for tr in table.find_all("tr"):
            cells = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
            if cells:
                rows.append(cells)

        if len(rows) >= 2:
            max_len = max(len(r) for r in rows)
            rows = [r + [""] * (max_len - len(r)) for r in rows]
            df = pd.DataFrame(rows[1:], columns=rows[0])
            tablolar.append((baslik, df))

    return tablolar


def yapim_degerlerini_bul(tablolar, yil: int, ay: str) -> dict[str, dict]:
    """
    Yapım işleri tablosundan endeksleri çeker.
    İşçilik (I) kuralı:
      - yil >= 2025 -> 2025=100 bazlı TÜFE satırı
      - yil <  2025 -> 2003=100 bazlı TÜFE satırı
    """
    bulunanlar = {}
    hedef_kodlar = {
        "23": ["metalik olmayan diğer mineral"],
        "24": ["ana metaller"],
        "19": ["kok ve rafine petrol"],
        "16": ["ağaç ve mantar"],
        "Yİ-ÜFE": ["yi-üfe genel", "(genel) yi-üfe"],
        "28": ["makine ve ekipmanlar b.y.s"],
    }

    iscilik_adaylari = []

    for baslik, df in tablolar:
        cols_norm = [norm(c) for c in df.columns]
        if not (str(yil) in baslik or any(str(yil) in c for c in cols_norm)):
            continue

        hedef_col = next((col for col, cn in zip(df.columns, cols_norm) if ay_eslesir_mi(cn, ay)), None)
        if hedef_col is None:
            continue

        for _, row in df.iterrows():
            ham_deger = str(row[hedef_col]).strip()
            sayi = tr_float(ham_deger)
            if sayi is None:
                continue

            ilk_ham = str(row.values[0]).strip()
            ikinci_ham = str(row.values[1]).strip() if len(row.values) > 1 else ""
            ilk_norm = norm(ilk_ham)
            ikinci_norm = norm(ikinci_ham)
            satir_norm = f"{ilk_norm} {ikinci_norm}"

            kayit = {
                "deger": sayi,
                "ham_deger": ham_deger,
                "ham_satir": f"{ilk_ham} | {ikinci_ham}".strip(" |"),
                "kaynak_tablo": baslik,
                "sutun": str(hedef_col),
            }

            # 1) İşçilik (I) satırlarını ayrı topla (Asgari Ücret satırını hariç tut)
            if "asgari ücret" not in satir_norm and (
                "tüketici fiyatları" in satir_norm or (ilk_norm == "ı" and "işçilik" in satir_norm)
            ):
                iscilik_adaylari.append((satir_norm, kayit))
                continue

            # 2) Diğer endeksler (23, 24, 19, 16, Yİ-ÜFE, 28)
            for kod, anahtarlar in hedef_kodlar.items():
                if kod in bulunanlar:
                    continue
                if ilk_norm == norm(kod) or any(k in satir_norm for k in anahtarlar):
                    bulunanlar[kod] = kayit

    # İşçilik (I) baz yılı seçimi
    if iscilik_adaylari:
        secilen = None
        if yil >= 2025:
            # Öncelik: 2025=100
            for metin, kayit in iscilik_adaylari:
                if "2025=100" in metin or "2025 = 100" in metin:
                    secilen = kayit
                    break
        else:
            # Öncelik: 2003=100 (veya 2025=100 olmayan eski satır)
            for metin, kayit in iscilik_adaylari:
                if "2003=100" in metin or "2003 = 100" in metin:
                    secilen = kayit
                    break
            if secilen is None:
                for metin, kayit in iscilik_adaylari:
                    if "2025=100" not in metin:
                        secilen = kayit
                        break

        # Yedek: eşleşme olmazsa ilk adayı al
        bulunanlar["I"] = secilen if secilen is not None else iscilik_adaylari[0][1]

    return bulunanlar


def motorin_kdv_haric_bul(tablolar, yil: int, ay: str, kdv_orani: float = 0.20) -> dict | None:
    """EPDK tablosundan Motorin değerini çeker, KDV hariç hesaplar ve kaynak kanıtıyla döner."""
    for baslik, df in tablolar:
        if str(yil) not in baslik:
            continue

        cols_norm = [norm(c) for c in df.columns]
        hedef_col = next((col for col, cn in zip(df.columns, cols_norm) if ay_eslesir_mi(cn, ay)), None)
        if hedef_col is None:
            continue

        for _, row in df.iterrows():
            tur_ham = str(row.values[0]).strip()
            tur_norm = norm(tur_ham)
            if tur_norm == "motorin" or tur_norm.startswith("motorin"):
                ham_deger = str(row[hedef_col]).strip()
                sayi = tr_float(ham_deger)
                if sayi is not None:
                    kdv_haric = round(sayi / (1.0 + kdv_orani), 5)
                    bolen = f"{1.0 + kdv_orani:.2f}".replace(".", ",")
                    return {
                        "deger": kdv_haric,
                        "ham_deger": f"{ham_deger} / {bolen} = {format_tr(kdv_haric, 5)}",
                        "ham_satir": tur_ham,
                        "kaynak_tablo": baslik,
                        "sutun": str(hedef_col),
                    }
    return None


def teyit_kontrolu(mevcut: float | None, onceki: float | None, baz_degisti: bool = False) -> tuple[str, str]:
    """Önceki aya göre %25'ten fazla sapma varsa şüpheli olarak işaretler."""
    if mevcut is None:
        return "❌ Eksik", "Değer bulunamadı"
    if baz_degisti:
        return "ℹ️ Baz Değişimi", "2003=100 → 2025=100 geçişi"
    if onceki is None or onceki == 0:
        return "ℹ️ İlk/Tek Veri", "Önceki ay verisi yok"

    degisim = ((mevcut - onceki) / onceki) * 100
    degisim_str = f"%{degisim:+.2f}".replace(".", ",")
    if abs(degisim) > 25:
        return "⚠️ Şüpheli", f"Önceki aya göre {degisim_str} (Yanlış satır olabilir!)"
    return "✅ Teyitli", f"Önceki aya göre {degisim_str}"


def donem_endekslerini_cek(
    yil: int,
    ay: str,
    akaryakit_kaynak: str = "epdk",  # "epdk" veya "endeks_19"
    kdv_orani: float = 0.20,
) -> dict:
    """
    Başka Streamlit modüllerinden (ör. İdari Hakediş) doğrudan import edilip kullanılabilir:
        from endeks_app import donem_endekslerini_cek
    """
    yapim_tablolar = sayfa_cek(URL_YAPIM)
    yapim_verileri = yapim_degerlerini_bul(yapim_tablolar, yil, ay)

    o_yil, o_ay = onceki_donem(yil, ay)
    onceki_yapim = yapim_degerlerini_bul(yapim_tablolar, o_yil, o_ay)

    if akaryakit_kaynak == "epdk":
        akar_tablolar = sayfa_cek(URL_AKARYAKIT)
        akar_veri = motorin_kdv_haric_bul(akar_tablolar, yil, ay, kdv_orani=kdv_orani)
        onceki_akar = motorin_kdv_haric_bul(akar_tablolar, o_yil, o_ay, kdv_orani=kdv_orani)
        akar_kod = ""
        akar_ad = "Motorin (Kdv Hâriç - EPDK)"
        akar_ondalik = 5
    else:
        akar_veri = yapim_verileri.get("19")
        onceki_akar = onceki_yapim.get("19")
        akar_kod = "19"
        akar_ad = "Kok ve rafine petrol ürünleri (KDV Hariç)"
        akar_ondalik = 2

    baz_etiket = "2025=100" if yil >= 2025 else "2003=100"
    hedef_liste = [
        ("I", f'İŞÇİLİK, Tüketici Fiyatları Endeksi "Genel" ({baz_etiket})', "İn", yapim_verileri.get("I"), onceki_yapim.get("I"), 2),
        ("23", "Metalik olmayan diğer mineral ürünler", "Çn-23", yapim_verileri.get("23"), onceki_yapim.get("23"), 2),
        ("24", "Ana metaller", "Dn-24", yapim_verileri.get("24"), onceki_yapim.get("24"), 2),
        (akar_kod, akar_ad, "Ayn", akar_veri, onceki_akar, akar_ondalik),
        ("16", "Ağaç ve mantar ürünleri (mobilya hariç)", "Kn-16", yapim_verileri.get("16"), onceki_yapim.get("16"), 2),
        ("Yİ-ÜFE", "(GENEL) Yİ-ÜFE Genel, Üretici Fiyatları Alt Sektörlere Göre Endeks Sonuçları Tablosu (2003=100)", "Gn Yİ-ÜFE", yapim_verileri.get("Yİ-ÜFE"), onceki_yapim.get("Yİ-ÜFE"), 2),
        ("28", "Makine ve ekipmanlar b.y.s.", "Mn-28", yapim_verileri.get("28"), onceki_yapim.get("28"), 2),
    ]

    donem_etiket = f"{AY_GORUNUM[ay]} {yil}"
    onceki_etiket = f"{AY_GORUNUM[o_ay]} {o_yil}"

    dikey_satirlar = []
    teyit_satirlar = []
    yatay_satir = {"Temel endeks": donem_etiket}
    sayisal_sozluk = {}
    supheli_sayisi = 0
    eksik_sayisi = 0

    for kod, uzun_ad, sutun_ad, kayit, onceki_kayit, ondalik_dikey in hedef_liste:
        sayi = kayit["deger"] if kayit else None
        onceki_sayi = onceki_kayit["deger"] if onceki_kayit else None
        sayisal_sozluk[sutun_ad] = sayi

        dikey_str = format_tr(sayi, ondalik=ondalik_dikey)
        yatay_str = format_tr(sayi, ondalik=6)
        onceki_str = format_tr(onceki_sayi, ondalik=ondalik_dikey)

        # Ocak 2025'te 2003=100 -> 2025=100 baz geçişi olduğu için şüpheli uyarısı verme
        baz_degisti = (kod == "I" and yil == 2025 and ay == "OCAK")
        durum, aciklama = teyit_kontrolu(sayi, onceki_sayi, baz_degisti=baz_degisti)
        if "Şüpheli" in durum:
            supheli_sayisi += 1
        elif "Eksik" in durum:
            eksik_sayisi += 1

        dikey_satirlar.append({
            "ENDEKS KODU": kod,
            "ENDEKS ADI": uzun_ad,
            "ENDEKS": dikey_str,
        })
        yatay_satir[sutun_ad] = yatay_str
        teyit_satirlar.append({
            "Sütun": sutun_ad,
            "Durum": durum,
            "Çekilen Değer": dikey_str,
            f"Önceki Ay ({onceki_etiket})": onceki_str,
            "Değişim / Not": aciklama,
            "Sitedeki Ham Veri / Hesap": kayit["ham_deger"] if kayit else "-",
            "Sitedeki Ham Satır": kayit["ham_satir"] if kayit else "-",
            "Kaynak Tablo": kayit["kaynak_tablo"] if kayit else "-",
        })

    return {
        "donem_etiket": donem_etiket,
        "dikey_df": pd.DataFrame(dikey_satirlar),
        "yatay_df": pd.DataFrame([yatay_satir]),
        "teyit_df": pd.DataFrame(teyit_satirlar),
        "sayisal": sayisal_sozluk,
        "supheli_sayisi": supheli_sayisi,
        "eksik_sayisi": eksik_sayisi,
    }


def kopyala_butonu(metin: str, buton_adi: str, renk: str = "#0d6efd", key_id: str = "btn1"):
    """Tarayıcı panosuna tek tıkla sekme-ayırmalı (TSV) satır kopyalar."""
    js_metin = json.dumps(metin)
    html = f"""
    <button id="{key_id}" style="
        width: 100%;
        padding: 0.55rem 1rem;
        background-color: {renk};
        color: white;
        border: none;
        border-radius: 0.5rem;
        font-size: 0.90rem;
        font-weight: 600;
        cursor: pointer;
    ">{buton_adi}</button>
    <script>
        const btn = document.getElementById("{key_id}");
        btn.addEventListener("click", async () => {{
            try {{
                await navigator.clipboard.writeText({js_metin});
                const eski = btn.innerText;
                btn.innerText = "✓ Kopyalandı! (Ctrl+V ile yapıştırın)";
                btn.style.backgroundColor = "#198754";
                setTimeout(() => {{
                    btn.innerText = eski;
                    btn.style.backgroundColor = "{renk}";
                }}, 2200);
            }} catch (err) {{
                btn.innerText = "Kopyalama engellendi, alttaki kutuyu kullanın";
            }}
        }});
    </script>
    """
    components.html(html, height=48)


# --- ARAYÜZ ---
def main():
    st.title("Hakediş Fiyat Farkı & Akaryakıt Endeksleri")

    col_sol, col_sag = st.columns([1.1, 3.2], gap="large")

    with col_sol:
        mevcut_yil = datetime.now().year
        yil_listesi = list(range(mevcut_yil + 1, 2012, -1))
        yil = st.selectbox("Yıl Seçiniz:", yil_listesi, index=1)
        ay = st.selectbox("Ay Seçiniz:", AYLAR, index=10)  # Varsayılan: KASIM

        st.caption(f"İşçilik (I) Baz Yılı: **{'2025=100' if yil >= 2025 else '2003=100'}** (Otomatik)")

        akar_secim = st.radio(
            "Akaryakıt (Ayn) Kaynağı:",
            options=["epdk", "endeks_19"],
            format_func=lambda x: (
                "EPDK Motorin (KDV Düşülür)"
                if x == "epdk"
                else "19 - Kok ve rafine petrol ürünleri (KDV Hariç)"
            ),
            index=0,
        )

        if akar_secim == "epdk":
            kdv_yuzde = st.number_input("Motorin KDV Oranı (%)", min_value=0, max_value=50, value=20, step=1)
        else:
            kdv_yuzde = 0
            st.caption("19 kodlu endeks zaten KDV hariçtir, KDV düşülmez.")

        verileri_getir = st.button("Verileri Getir", type="primary", use_container_width=True)

        if st.button("Önbelleği Temizle", use_container_width=True):
            st.cache_data.clear()
            st.toast("Önbellek temizlendi, veriler siteden taze çekilecek.")

    with col_sag:
        if verileri_getir:
            with st.spinner(f"{yil} {ay} verileri hakedis.org üzerinden çekiliyor..."):
                try:
                    sonuc = donem_endekslerini_cek(
                        yil,
                        ay,
                        akaryakit_kaynak=akar_secim,
                        kdv_orani=kdv_yuzde / 100.0,
                    )
                    st.session_state["sonuc"] = sonuc
                    st.session_state["donem_dosya"] = f"{yil}_{ay}_{akar_secim}"
                except Exception as e:
                    st.error(f"Veri çekilirken hata oluştu: {e}")

        if "sonuc" in st.session_state:
            sonuc = st.session_state["sonuc"]
            dikey_df = sonuc["dikey_df"]
            yatay_df = sonuc["yatay_df"]
            teyit_df = sonuc["teyit_df"]

            if sonuc["eksik_sayisi"] == 0 and sonuc["supheli_sayisi"] == 0:
                st.success(f"✅ {sonuc['donem_etiket']} dönemine ait 7 endeksin tamamı çekildi ve teyit edildi.")
            else:
                st.warning(
                    f"⚠️ Dikkat: {sonuc['eksik_sayisi']} eksik, {sonuc['supheli_sayisi']} şüpheli endeks tespit edildi. "
                    "Alttaki Teyit Raporunu kontrol edin."
                )

            # 1) Yatay Hakediş Tablosu
            st.subheader(f"Hakediş Endeks Satırı ({sonuc['donem_etiket']})")
            st.dataframe(yatay_df, use_container_width=True, hide_index=True)

            deger_sutunlari = ["İn", "Çn-23", "Dn-24", "Ayn", "Kn-16", "Gn Yİ-ÜFE", "Mn-28"]
            tsv_sadece_degerler = "\t".join(str(yatay_df.iloc[0][c]) for c in deger_sutunlari)
            tsv_donem_dahil = "\t".join(str(yatay_df.iloc[0][c]) for c in ["Temel endeks"] + deger_sutunlari)

            b1, b2 = st.columns(2)
            with b1:
                kopyala_butonu(tsv_sadece_degerler, "📋 Satıra Yapıştır (İn → Mn-28)", "#0d6efd", "copy_vals")
            with b2:
                kopyala_butonu(tsv_donem_dahil, "📋 Dönem Dahil Kopyala (Temel endeks → Mn-28)", "#495057", "copy_all")

            with st.expander("Manuel Kopyalama (Sekme Ayırmalı Satır)"):
                st.caption("İn hücresine tıklayıp yapıştırmak için:")
                st.code(tsv_sadece_degerler, language="text")
                st.caption("Temel endeks hücresine tıklayıp yapıştırmak için:")
                st.code(tsv_donem_dahil, language="text")

            # 2) Veri Doğrulama & Teyit Raporu
            with st.expander("🔍 Veri Doğrulama & Teyit Raporu (Kaynak Kanıtı + Önceki Ay Kıyaslaması)", expanded=True):
                st.markdown(
                    f"**Resmi Kaynaklar:** [Yapım İşleri Endeksleri]({URL_YAPIM}) | "
                    f"[EPDK Akaryakıt Fiyatları]({URL_AKARYAKIT})"
                )
                st.dataframe(teyit_df, use_container_width=True, hide_index=True)

            # 3) Dikey Görünüm & Excel İndirme
            with st.expander("Detaylı Endeks Listesi (Dikey Görünüm)"):
                st.dataframe(dikey_df, use_container_width=True, hide_index=True)

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                yatay_df.to_excel(writer, index=False, sheet_name="Hakedis_Yatay")
                dikey_df.to_excel(writer, index=False, sheet_name="Endeks_Detay")
                teyit_df.to_excel(writer, index=False, sheet_name="Teyit_Raporu")

            st.download_button(
                "📥 Excel (.xlsx) Olarak İndir (Yatay + Detay + Teyit)",
                data=buf.getvalue(),
                file_name=f"endeksler_{st.session_state['donem_dosya']}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        else:
            st.info("Soldan Yıl, Ay ve Akaryakıt kaynağını seçip **Verileri Getir** butonuna tıklayın.")
main()
