import datetime
import os
import sys
import numpy as np
import pandas as pd
import streamlit as st

_APP_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_APP_DIR)
for _d in (_APP_DIR, _ROOT_DIR):
    if _d not in sys.path:
        sys.path.insert(0, _d)

import pursantaj_motor as pm


def _proje_durumunu_oturuma_yukle(proje_id, db_yol):
    veri = pm.proje_yukle(proje_id, db_path=db_yol)
    if veri is None:
        return
    st.session_state.aktif_proje_id = veri["id"]
    st.session_state.aktif_proje_adi = veri["ad"]
    st.session_state.df = veri["df"]
    st.session_state.bedel = veri["bedel"]
    st.session_state.bedel_str = pm.bedel_bicimlendir(veri["bedel"])
    st.session_state.son_yerel_kayit = veri["guncelleme_zamani"]
    st.session_state.secili_wbs_listesi = [veri["df"].iloc[0]["WBS"]] if not veri["df"].empty else []
    st.session_state.kesilen_wbs_listesi = []
    st.session_state.editor_version = st.session_state.get("editor_version", 0) + 1
    st.session_state.bedel_version = st.session_state.get("bedel_version", 0) + 1


def render_app(db_path=None):
    db_yol = pm.db_baslat(db_path)

    st.markdown("""
    <style>
        .block-container {
            max-width: 95% !important;
            padding-top: 1.6rem !important;
            padding-bottom: 2rem !important;
        }
        .info-box { background-color: #0F2044; color: white; padding: 16px 18px; border-radius: 8px; margin-bottom: 10px; box-shadow: 0 4px 6px rgba(0,0,0,0.08); }
        .info-label { font-size: 0.72rem; color: #94a3b8; text-transform: uppercase; letter-spacing: 1.1px; font-weight: 600;}
        .info-val { font-size: 1.45rem; font-weight: 700; margin-top: 4px; color: #f8fafc; }
        .filter-container { background-color: #f8fafc; padding: 14px; border-radius: 8px; border: 1px solid #e2e8f0; margin-bottom: 14px; }
        .kpi-diff { background: #ecfdf5; border: 1px solid #10b981; border-radius: 8px; padding: 12px 16px; margin-bottom: 10px; }
        .kpi-diff-lbl { font-size: 0.72rem; color: #047857; text-transform: uppercase; font-weight: 700; letter-spacing: 0.8px; }
        .kpi-diff-val { font-size: 1.35rem; font-weight: 700; color: #065f46; margin-top: 2px; }

        .selected-card {
            background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
            border-left: 4px solid #3b82f6;
            border-radius: 8px;
            padding: 15px 20px;
            color: white;
            margin-bottom: 15px;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
        }
        .sc-title { font-size: 0.82rem; color: #94a3b8; font-weight: 600; text-transform: uppercase; margin-bottom: 5px; }
        .sc-name { font-size: 1.25rem; font-weight: 700; color: #f8fafc; margin-bottom: 2px; }
        .sc-wbs { font-size: 0.9rem; color: #60a5fa; font-family: monospace; }
        .sc-metrics { display: flex; justify-content: space-between; margin-top: 12px; padding-top: 12px; border-top: 1px solid rgba(255,255,255,0.1); }
        .sc-metric-box { text-align: left; }
        .sc-metric-lbl { font-size: 0.72rem; color: #94a3b8; }
        .sc-metric-val { font-size: 1.05rem; font-weight: 600; color: #10b981; }
    </style>
    """, unsafe_allow_html=True)

    projeler = pm.projeleri_listele(db_path=db_yol)
    proje_id_list = [p["id"] for p in projeler]

    if "aktif_proje_id" not in st.session_state or st.session_state.aktif_proje_id not in proje_id_list:
        _proje_durumunu_oturuma_yukle(projeler[0]["id"], db_yol)

    if "df" not in st.session_state:
        _proje_durumunu_oturuma_yukle(st.session_state.aktif_proje_id, db_yol)
    if "bedel" not in st.session_state:
        st.session_state.bedel = 1_000_000.0
    if "bedel_str" not in st.session_state:
        st.session_state.bedel_str = pm.bedel_bicimlendir(st.session_state.bedel)
    if "kesilen_wbs_listesi" not in st.session_state:
        st.session_state.kesilen_wbs_listesi = []
    if "secili_wbs_listesi" not in st.session_state:
        st.session_state.secili_wbs_listesi = [st.session_state.df.iloc[0]["WBS"]] if not st.session_state.df.empty else []
    if "editor_version" not in st.session_state:
        st.session_state.editor_version = 0
    if "bedel_version" not in st.session_state:
        st.session_state.bedel_version = 0
    if "bilgi_mesaji" not in st.session_state:
        st.session_state.bilgi_mesaji = None
    if "son_yerel_kayit" not in st.session_state:
        st.session_state.son_yerel_kayit = None

    aktif_proje_id = int(st.session_state.aktif_proje_id)
    aktif_proje_adi = st.session_state.get("aktif_proje_adi", "Ana Proje")

    df, synced_base = pm.hesapla_pursantaj(st.session_state.df, st.session_state.bedel)
    st.session_state.df = synced_base
    kayitlar = pm.guncellemeleri_listele(proje_id=aktif_proje_id, db_path=db_yol)

    # --- ÜST BAR: BAŞLIK, ÇOKLU PROJE SEÇİCİ VE KAYDET ---
    top_c1, top_c2, top_c3 = st.columns([2.2, 1.5, 1.1])
    with top_c1:
        st.title("🏗️ Profesyonel Pursantaj Yönetimi")
    with top_c2:
        proje_secenek = {f"📁 {p['ad']}": p["id"] for p in projeler}
        mevcut_idx = next((i for i, p in enumerate(projeler) if p["id"] == aktif_proje_id), 0)
        secili_p_label = st.selectbox(
            "Aktif Şantiye / Proje:",
            options=list(proje_secenek.keys()),
            index=mevcut_idx,
            key="proje_secici_box",
        )
        yeni_p_id = proje_secenek[secili_p_label]
        if yeni_p_id != aktif_proje_id:
            pm.aktif_durum_kaydet(st.session_state.df, st.session_state.bedel, proje_id=aktif_proje_id, db_path=db_yol)
            _proje_durumunu_oturuma_yukle(yeni_p_id, db_yol)
            st.rerun()
    with top_c3:
        st.markdown("<div style='margin-top: 26px;'></div>", unsafe_allow_html=True)
        if st.button("💾 Kaydet (JSON)", use_container_width=True, type="primary"):
            zaman = pm.aktif_durum_kaydet(st.session_state.df, st.session_state.bedel, proje_id=aktif_proje_id, db_path=db_yol)
            st.session_state.son_yerel_kayit = zaman
            st.session_state.bilgi_mesaji = f"✅ '{aktif_proje_adi}' projesi kaydedildi ({zaman})."
            st.rerun()
        if st.session_state.son_yerel_kayit:
            st.caption(f"🕒 Son kayıt: {st.session_state.son_yerel_kayit}")

    # Özet KPI Kartları
    toplam_butce = float(df.loc[df["Is_Leaf"], "Bütçe (TL)"].sum()) if not df.empty else 0.0
    toplam_hakedis = float(df.loc[df["Is_Leaf"], "Hakediş (TL)"].sum()) if not df.empty else 0.0
    genel_ilerleme = (toplam_hakedis / toplam_butce * 100.0) if toplam_butce > 0 else 0.0

    m1, m2, m3 = st.columns(3)
    with m1:
        st.markdown(f"<div class='info-box'><div class='info-label'>Sözleşme Bedeli</div><div class='info-val'>{pm.para_bicimlendir_tr(st.session_state.bedel)}</div></div>", unsafe_allow_html=True)
    with m2:
        st.markdown(f"<div class='info-box'><div class='info-label'>Toplam Hakediş</div><div class='info-val'>{pm.para_bicimlendir_tr(toplam_hakedis)}</div></div>", unsafe_allow_html=True)
    with m3:
        st.markdown(f"<div class='info-box'><div class='info-label'>Genel Fiziksel İlerleme</div><div class='info-val'>{pm.yuzde_bicimlendir_tr(genel_ilerleme)}</div></div>", unsafe_allow_html=True)

    if st.session_state.bilgi_mesaji:
        st.success(st.session_state.bilgi_mesaji)
        st.session_state.bilgi_mesaji = None

    # --- PROJE YÖNETİMİ & DOSYA İŞLEMLERİ (TAM PAKET JSON + 3 SAYFALI EXCEL) ---
    with st.expander("📂 Proje Yönetimi & Dosya İşlemleri (Çoklu Proje / Tam Paket JSON / 3 Sayfalı Excel)", expanded=False):
        t_c1, t_c2, t_c3 = st.columns([1.2, 1.2, 1.5])
        with t_c1:
            yeni_bedel_str = st.text_input(
                "Sözleşme Bedeli (₺)",
                value=st.session_state.bedel_str,
                key=f"bedel_input_{st.session_state.bedel_version}",
            )
            yeni_bedel_float = pm.bedel_metni_cozumle(yeni_bedel_str)
            if yeni_bedel_float is not None and not np.isclose(yeni_bedel_float, st.session_state.bedel, atol=0.005):
                st.session_state.bedel = yeni_bedel_float
                st.session_state.bedel_str = pm.bedel_bicimlendir(yeni_bedel_float)
                st.session_state.bedel_version += 1
                st.rerun()

            st.download_button(
                "📊 Yönetim Raporu İndir (3 Sayfalı Excel)",
                data=pm.excel_olustur(df, st.session_state.bedel, kayitlar=kayitlar, proje_adi=aktif_proje_adi),
                file_name=f"{aktif_proje_adi.replace(' ', '_')}_yonetim_raporu.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            st.download_button(
                "📥 Excel Yükleme Şablonunu İndir",
                data=pm.excel_sablon_olustur(),
                file_name="wbs_sablon.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with t_c2:
            st.markdown("**📦 JSON Veritabanı & Yedekleme (GitHub / Web)**")
            tum_db_json = pm.tum_veritabani_json_olustur(db_path=db_yol)
            st.download_button(
                "📥 Tüm Veritabanını İndir (pursantaj_verileri.json)",
                data=tum_db_json,
                file_name="pursantaj_verileri.json",
                mime="application/json",
                use_container_width=True,
            )
            tam_json_str = pm.tam_paket_json_olustur(
                proje_adi=aktif_proje_adi,
                raw_df=st.session_state.df,
                bedel=st.session_state.bedel,
                proje_id=aktif_proje_id,
                db_path=db_yol,
            )
            st.download_button(
                "📥 Sadece Aktif Projeyi Yedekle (.json)",
                data=tam_json_str,
                file_name=f"{aktif_proje_adi.replace(' ', '_')}_tam_yedek.json",
                mime="application/json",
                use_container_width=True,
            )

            uploaded_file = st.file_uploader("📤 JSON Veritabanı / Proje / Excel Yükle", type=["xlsx", "xls", "json"])
            if "son_yuklenen_dosya_id" not in st.session_state:
                st.session_state.son_yuklenen_dosya_id = None

            if uploaded_file is not None:
                if st.session_state.son_yuklenen_dosya_id != uploaded_file.file_id:
                    try:
                        if uploaded_file.name.lower().endswith(".json"):
                            icerik = uploaded_file.read().decode("utf-8")
                            yuk_sonuc = pm.tam_paket_json_yukle(icerik, proje_id=aktif_proje_id, db_path=db_yol)
                            if yuk_sonuc.get("tip") == "veritabani":
                                _proje_durumunu_oturuma_yukle(yuk_sonuc["proje_id"], db_yol)
                                st.session_state.bilgi_mesaji = (
                                    f"✅ Tüm JSON veritabanı yüklendi ({yuk_sonuc['yuklenen_proje_sayisi']} proje, "
                                    f"{yuk_sonuc['yuklenen_kayit_sayisi']} geçmiş kayıt)."
                                )
                            else:
                                st.session_state.df = yuk_sonuc["df"]
                                if yuk_sonuc["bedel"] is not None:
                                    st.session_state.bedel = yuk_sonuc["bedel"]
                                    st.session_state.bedel_str = pm.bedel_bicimlendir(yuk_sonuc["bedel"])
                                    st.session_state.bedel_version += 1
                                st.session_state.bilgi_mesaji = (
                                    f"✅ JSON yedeği yüklendi ({yuk_sonuc['yuklenen_kayit_sayisi']} geçmiş dönem kaydı aktarıldı)."
                                )
                        else:
                            imp_df = pd.read_excel(uploaded_file)
                            yuklenen = pm.dosya_yukle_df(imp_df)
                            st.session_state.df = yuklenen
                            st.session_state.bilgi_mesaji = "✅ Excel proje dosyası başarıyla yüklendi."
                        st.session_state.son_yuklenen_dosya_id = uploaded_file.file_id
                        st.session_state.secili_wbs_listesi = [st.session_state.df.iloc[0]["WBS"]]
                        st.session_state.editor_version += 1
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ Dosya okuma hatası: {e}")
                else:
                    st.success("✅ Dosya yüklendi!")

        with t_c3:
            st.markdown("**🏗️ Çoklu Proje Yönetimi**")
            yeni_proje_ad = st.text_input("Yeni Proje Adı:", placeholder="Örn: B Blok İnce İşler", key="yeni_proje_ad_input")
            p_b1, p_b2 = st.columns(2)
            with p_b1:
                if st.button("➕ Yeni Proje Oluştur", use_container_width=True):
                    ok_p, res_p = pm.proje_olustur(yeni_proje_ad, db_path=db_yol)
                    if not ok_p:
                        st.error(res_p)
                    else:
                        pm.aktif_durum_kaydet(st.session_state.df, st.session_state.bedel, proje_id=aktif_proje_id, db_path=db_yol)
                        _proje_durumunu_oturuma_yukle(res_p, db_yol)
                        st.session_state.bilgi_mesaji = f"✅ '{yeni_proje_ad}' projesi oluşturuldu."
                        st.rerun()
            with p_b2:
                if st.button("✏️ Aktif Projeyi Adlandır", use_container_width=True):
                    ok_r, msg_r = pm.proje_yeniden_adlandir(aktif_proje_id, yeni_proje_ad, db_path=db_yol)
                    if not ok_r:
                        st.error(msg_r)
                    else:
                        st.session_state.aktif_proje_adi = yeni_proje_ad.strip()
                        st.session_state.bilgi_mesaji = f"✅ Proje adı '{yeni_proje_ad.strip()}' olarak güncellendi."
                        st.rerun()

            if len(projeler) > 1:
                if st.button(f"🗑️ '{aktif_proje_adi}' Projesini Sil", use_container_width=True):
                    ok_s, msg_s = pm.proje_sil(aktif_proje_id, db_path=db_yol)
                    if not ok_s:
                        st.error(msg_s)
                    else:
                        kalan_p = pm.projeleri_listele(db_path=db_yol)
                        _proje_durumunu_oturuma_yukle(kalan_p[0]["id"], db_yol)
                        st.session_state.bilgi_mesaji = f"🗑️ '{aktif_proje_adi}' projesi silindi."
                        st.rerun()

    st.divider()
    tab1, tab_metraj, tab2, tab_kayitlar, tab3 = st.tabs([
        "📋 Planlama & Master Tablo",
        "🧮 Metraj & Birim Fiyat (Ağırlık Hesabı)",
        "✅ İlerleme Girişi (Alt Aktiviteler)",
        "🗂️ Kayıtlı Güncellemeler & Dönem Farkı",
        "📈 Pivot & Grup Grafikleri",
    ])

    # =========================================================================
    # SEKME 1: PLANLAMA VE MASTER TABLO
    # =========================================================================
    with tab1:
        col_sol, col_sag = st.columns([3.5, 1.2])

        with col_sol:
            st.markdown("<div class='filter-container'>", unsafe_allow_html=True)
            f_c1, f_c2, f_c3, f_c4, f_c5 = st.columns([1.5, 1, 1, 1, 1.5])
            with f_c1:
                filtre_ad = st.text_input("Arama (Kalem Adı/WBS):")
            with f_c2:
                filtre_g1 = st.selectbox("Grup 1:", ["Tümü"] + sorted(df["Etkin_Grup 1"].unique().tolist()))
            with f_c3:
                filtre_g2 = st.selectbox("Grup 2:", ["Tümü"] + sorted(df["Etkin_Grup 2"].unique().tolist()))
            with f_c4:
                filtre_g3 = st.selectbox("Grup 3:", ["Tümü"] + sorted(df["Etkin_Grup 3"].unique().tolist()))
            with f_c5:
                mevcut_seviyeler = sorted(df["Gorsel_Derinlik"].unique().tolist())
                secilen_seviyeler = st.multiselect(
                    "Gösterilecek Seviyeler:",
                    options=mevcut_seviyeler,
                    default=mevcut_seviyeler,
                    format_func=lambda x: f"Seviye {x + 1}",
                )
            st.markdown("</div>", unsafe_allow_html=True)

            gosterilecek_df = df.copy()
            if filtre_ad:
                gosterilecek_df = gosterilecek_df[
                    gosterilecek_df["Ad"].astype(str).str.contains(filtre_ad, case=False, regex=False, na=False)
                    | gosterilecek_df["WBS"].astype(str).str.contains(filtre_ad, case=False, regex=False, na=False)
                ]
            if filtre_g1 != "Tümü":
                gosterilecek_df = gosterilecek_df[gosterilecek_df["Etkin_Grup 1"] == filtre_g1]
            if filtre_g2 != "Tümü":
                gosterilecek_df = gosterilecek_df[gosterilecek_df["Etkin_Grup 2"] == filtre_g2]
            if filtre_g3 != "Tümü":
                gosterilecek_df = gosterilecek_df[gosterilecek_df["Etkin_Grup 3"] == filtre_g3]
            if secilen_seviyeler:
                gosterilecek_df = gosterilecek_df[gosterilecek_df["Gorsel_Derinlik"].isin(secilen_seviyeler)]

            gosterilecek_df = pm.wbs_sirala(gosterilecek_df).reset_index(drop=True)

            edit_cols = [
                "WBS", "Ağaç Görünümü", "Kalem Tipi", "Ad", "Kilit",
                "Yerel_%", "Bütçe (TR)", "Grup 1", "Grup 2", "Grup 3",
            ]

            edited_df = st.data_editor(
                gosterilecek_df[edit_cols],
                use_container_width=True,
                hide_index=True,
                num_rows="fixed",
                height=600,
                column_config={
                    "WBS": st.column_config.TextColumn("✏️ WBS", width="small"),
                    "Ağaç Görünümü": st.column_config.TextColumn("Hiyerarşi (Görsel)", width="medium", disabled=True),
                    "Kalem Tipi": st.column_config.TextColumn("Durum", width="small", disabled=True),
                    "Ad": st.column_config.TextColumn("✏️ Kalem Adı"),
                    "Kilit": st.column_config.CheckboxColumn("🔒 Kilit", width="small"),
                    "Yerel_%": st.column_config.NumberColumn("Ağırlık (%)", format="%.2f %%", min_value=0.0, max_value=100.0, width="small"),
                    "Bütçe (TR)": st.column_config.TextColumn("Bütçe (₺)", disabled=True, width="small"),
                    "Grup 1": st.column_config.TextColumn("Grup 1", width="small"),
                    "Grup 2": st.column_config.TextColumn("Grup 2", width="small"),
                    "Grup 3": st.column_config.TextColumn("Grup 3", width="small"),
                },
                key=f"master_editor_{st.session_state.editor_version}",
            )

            st.caption(
                "ℹ️ Ağırlıkları elle girmek yerine **🧮 Metraj & Birim Fiyat** sekmesinden otomatik hesaplayabilir, "
                "ilerleme ve tarihli kayıtları **✅ İlerleme Girişi** sekmesinden yönetebilirsiniz."
            )

            sonuc = pm.editor_degisikliklerini_uygula(st.session_state.df, gosterilecek_df, edited_df)
            if sonuc["hata"]:
                st.error(sonuc["hata"])
                st.stop()
            if sonuc["degisim_var"]:
                st.session_state.df = sonuc["df"]
                if sonuc["wbs_degisti"] and sonuc["wbs_yeniden_esleme"]:
                    harita = sonuc["wbs_yeniden_esleme"]
                    st.session_state.secili_wbs_listesi = [harita.get(x, x) for x in st.session_state.secili_wbs_listesi]
                    st.session_state.kesilen_wbs_listesi = [harita.get(x, x) for x in st.session_state.kesilen_wbs_listesi]
                    st.session_state.editor_version += 1
                st.rerun()

        with col_sag:
            st.markdown("### 🛠️ İşlem Paneli")
            wbs_to_display = {w: f"[{w}] {a}" for w, a in zip(df["WBS"], df["Ad"])}
            display_to_wbs = {v: k for k, v in wbs_to_display.items()}
            gecerli_secimler = [w for w in st.session_state.secili_wbs_listesi if w in wbs_to_display]
            mevcut_display = [wbs_to_display[w] for w in gecerli_secimler]

            yeni_secim = st.multiselect(
                "👉 İşlem Yapılacak Kalem(ler):",
                options=list(wbs_to_display.values()),
                default=mevcut_display,
                help="Kalem arayabilir veya çoklu seçim yapabilirsiniz.",
            )
            if set(yeni_secim) != set(mevcut_display):
                st.session_state.secili_wbs_listesi = [display_to_wbs[v] for v in yeni_secim]
                st.rerun()

            secili_wbsler = gecerli_secimler
            is_single = len(secili_wbsler) == 1
            is_multi = len(secili_wbsler) > 0
            ilk_secili_wbs = secili_wbsler[0] if is_multi else None

            if not is_multi:
                st.info("👆 Lütfen işlem yapmak için yukarıdaki kutudan kalem seçiniz.")
            elif is_single:
                secili_row = df[df["WBS"] == ilk_secili_wbs].iloc[0]
                secili_is_leaf = bool(secili_row["Is_Leaf"])
                st.markdown(f"""
                <div class="selected-card">
                    <div class="sc-title">SEÇİLİ ÖĞE ({'ALT AKTİVİTE' if secili_is_leaf else 'ANA BAŞLIK'})</div>
                    <div class="sc-name">{secili_row['Ad']}</div>
                    <div class="sc-wbs">WBS: {secili_row['WBS']}</div>
                    <div class="sc-metrics">
                        <div class="sc-metric-box">
                            <div class="sc-metric-lbl">BÜTÇE</div>
                            <div class="sc-metric-val">{pm.para_bicimlendir_tr(secili_row['Bütçe (TL)'])}</div>
                        </div>
                        <div class="sc-metric-box" style="text-align: right;">
                            <div class="sc-metric-lbl">GENEL PAY</div>
                            <div class="sc-metric-val" style="color: #60a5fa;">{pm.yuzde_bicimlendir_tr(secili_row['Genel_%'])}</div>
                        </div>
                    </div>
                </div>
                """, unsafe_allow_html=True)
            else:
                toplam_secili_butce = float(df[df["WBS"].isin(secili_wbsler)]["Bütçe (TL)"].sum())
                toplam_secili_pay = float(df[df["WBS"].isin(secili_wbsler)]["Genel_%"].sum())
                st.markdown(f"""
                <div class="selected-card" style="border-left-color: #f59e0b;">
                    <div class="sc-title">ÇOKLU SEÇİM</div>
                    <div class="sc-name">{len(secili_wbsler)} Öğe Seçildi</div>
                    <div class="sc-metrics">
                        <div class="sc-metric-box">
                            <div class="sc-metric-lbl">TOPLAM BÜTÇE</div>
                            <div class="sc-metric-val" style="color: #fcd34d;">{pm.para_bicimlendir_tr(toplam_secili_butce)}</div>
                        </div>
                        <div class="sc-metric-box" style="text-align: right;">
                            <div class="sc-metric-lbl">TOPLAM PAY</div>
                            <div class="sc-metric-val" style="color: #fcd34d;">{pm.yuzde_bicimlendir_tr(toplam_secili_pay)}</div>
                        </div>
                    </div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("#### Hiyerarşi & Sıralama")
            s1, s2 = st.columns(2)
            with s1:
                if st.button("⬆️ Yukarı", use_container_width=True, disabled=not is_single):
                    yeni_df, yeni_sec = pm.wbs_tasi_df(st.session_state.df, ilk_secili_wbs, "yukari")
                    st.session_state.df = yeni_df
                    st.session_state.secili_wbs_listesi = [yeni_sec]
                    st.session_state.editor_version += 1
                    st.rerun()
            with s2:
                if st.button("⬇️ Aşağı", use_container_width=True, disabled=not is_single):
                    yeni_df, yeni_sec = pm.wbs_tasi_df(st.session_state.df, ilk_secili_wbs, "asagi")
                    st.session_state.df = yeni_df
                    st.session_state.secili_wbs_listesi = [yeni_sec]
                    st.session_state.editor_version += 1
                    st.rerun()
            i1, i2 = st.columns(2)
            with i1:
                if st.button("➡️ İçeri (Girinti)", use_container_width=True, disabled=not is_single):
                    yeni_df, yeni_sec = pm.wbs_girinti_artir_df(st.session_state.df, ilk_secili_wbs)
                    st.session_state.df = yeni_df
                    st.session_state.secili_wbs_listesi = [yeni_sec]
                    st.session_state.editor_version += 1
                    st.rerun()
            with i2:
                if st.button("⬅️ Dışarı", use_container_width=True, disabled=not is_single):
                    yeni_df, yeni_sec = pm.wbs_girinti_azalt_df(st.session_state.df, ilk_secili_wbs)
                    st.session_state.df = yeni_df
                    st.session_state.secili_wbs_listesi = [yeni_sec]
                    st.session_state.editor_version += 1
                    st.rerun()

            st.markdown("#### Ekle / Sil / Kopyala")
            c1, c2 = st.columns(2)
            with c1:
                if st.button("➕ Alt Kırılım", use_container_width=True, disabled=not is_single):
                    yeni_wbs = pm.sonraki_wbs_uret(ilk_secili_wbs, st.session_state.df)
                    yeni_satir = pd.DataFrame([{
                        "WBS": yeni_wbs, "Ad": "Yeni Kırılım", "Yerel_%": 0.0,
                        "Kilit": False, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-",
                        "Birim": "m²", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0,
                    }])
                    birlesik = pm.wbs_sirala(pd.concat([st.session_state.df, yeni_satir], ignore_index=True))
                    st.session_state.df = pm.akilli_dengele(birlesik, birlesik)
                    st.session_state.secili_wbs_listesi = [yeni_wbs]
                    st.session_state.editor_version += 1
                    st.rerun()
            with c2:
                if st.button("↔️ Kardeş Ekle", use_container_width=True, disabled=not is_single):
                    yeni_wbs = pm.sonraki_wbs_uret(pm.get_dynamic_parent(st.session_state.df, ilk_secili_wbs), st.session_state.df)
                    yeni_satir = pd.DataFrame([{
                        "WBS": yeni_wbs, "Ad": "Yeni Kardeş", "Yerel_%": 0.0,
                        "Kilit": False, "İlerleme_%": 0.0, "Grup 1": "-", "Grup 2": "-", "Grup 3": "-",
                        "Birim": "m²", "Metraj": 0.0, "Birim_Fiyat_Katsayi": 0.0,
                    }])
                    birlesik = pm.wbs_sirala(pd.concat([st.session_state.df, yeni_satir], ignore_index=True))
                    st.session_state.df = pm.akilli_dengele(birlesik, birlesik)
                    st.session_state.secili_wbs_listesi = [yeni_wbs]
                    st.session_state.editor_version += 1
                    st.rerun()

            c_kopya1, c_kopya2 = st.columns([1, 1])
            with c_kopya1:
                kopya_adet = st.number_input("Adet", min_value=1, max_value=50, value=1, disabled=not is_single)
            with c_kopya2:
                st.markdown("<div style='margin-top: 28px;'></div>", unsafe_allow_html=True)
                if st.button("📋 Kopyala", use_container_width=True, disabled=not is_single):
                    st.session_state.df = pm.wbs_agaci_kopyala_df(st.session_state.df, ilk_secili_wbs, int(kopya_adet))
                    st.session_state.editor_version += 1
                    st.rerun()

            if st.button("🗑️ Seçili Kalemleri Sil", use_container_width=True, type="primary", disabled=not is_multi):
                basarili, res = pm.wbs_sil_df(st.session_state.df, secili_wbsler)
                if not basarili:
                    st.error(res)
                else:
                    st.session_state.df = res
                    st.session_state.secili_wbs_listesi = [res.iloc[0]["WBS"]]
                    st.session_state.editor_version += 1
                    st.rerun()

            st.markdown("#### 📦 Çoklu Taşıma (Kes/Yapıştır)")
            kokler = df[df["Dyn_Parent"] == "KÖK"]["WBS"].astype(str).tolist()
            k1, k2 = st.columns(2)
            with k1:
                if st.button("✂️ Kes", use_container_width=True, disabled=not is_multi):
                    if any(k in secili_wbsler for k in kokler):
                        st.error("Ana Kök kesilemez.")
                    else:
                        st.session_state.kesilen_wbs_listesi = secili_wbsler.copy()
                        st.rerun()
            with k2:
                yapistir_disabled = len(st.session_state.kesilen_wbs_listesi) == 0 or not is_single
                if st.button("📋 İçine Yapıştır", use_container_width=True, disabled=yapistir_disabled):
                    st.session_state.df = pm.wbs_hedefe_tasi_coklu_df(
                        st.session_state.df, st.session_state.kesilen_wbs_listesi, ilk_secili_wbs
                    )
                    st.session_state.kesilen_wbs_listesi = []
                    st.session_state.secili_wbs_listesi = [ilk_secili_wbs]
                    st.session_state.editor_version += 1
                    st.rerun()
            if st.session_state.kesilen_wbs_listesi:
                st.warning(f"📦 **{len(st.session_state.kesilen_wbs_listesi)}** öğe kesildi.")

    # =========================================================================
    # SEKME 2: METRAJ & BİRİM FİYAT / KATSAYI İLE AĞIRLIK HESABI
    # =========================================================================
    with tab_metraj:
        st.markdown("### 🧮 Metraj × Birim Fiyat / Katsayı ile Ağırlık Hesabı")
        st.caption(
            "Planlama'dan ağırlık verilen kalemlerde Metraj ve Birim Fiyat boş görünür ve mevcut ağırlıkları korunur. "
            "Metraj ve Birim Fiyat/Katsayı girilen kalemlerin ağırlıkları otomatik hesaplanıp Planlama'ya aktarılır."
        )

        yaprak_metraj_df = pm.wbs_sirala(df[df["Is_Leaf"]][
            ["WBS", "Ağaç Görünümü", "Ad", "Birim", "Metraj", "Birim_Fiyat_Katsayi", "Metraj_Tutar", "Yerel_%", "Genel_%"]
        ]).reset_index(drop=True)
        toplam_metraj_tutar = float(yaprak_metraj_df["Metraj_Tutar"].sum()) if not yaprak_metraj_df.empty else 0.0

        mt_c1, mt_c2, mt_c3 = st.columns([1.1, 2.0, 1.4])
        with mt_c1:
            hesap_modu = st.radio("Hesaplama Yöntemi:", options=["Birim Fiyat (₺)", "Katsayı"], horizontal=True)
        with mt_c2:
            bedeli_esitle = st.checkbox(
                "Uygularken Sözleşme Bedelini de toplam (Metraj × Birim Fiyat) tutarına eşitle",
                value=True,
                disabled=(hesap_modu != "Birim Fiyat (₺)"),
            )
            tutar_etiket = (
                pm.para_bicimlendir_tr(toplam_metraj_tutar)
                if hesap_modu == "Birim Fiyat (₺)"
                else f"{pm.bedel_bicimlendir(toplam_metraj_tutar)} Puan"
            )
            st.caption(f"📌 Toplam Metraj × {hesap_modu}: **{tutar_etiket}**")
        with mt_c3:
            st.markdown("<div style='margin-top: 8px;'></div>", unsafe_allow_html=True)
            uygula_tiklandi = st.button(
                "⚡ Ağırlıkları Planlamaya Uygula",
                use_container_width=True,
                type="primary",
                key="metraj_uygula_btn",
            )

        ok_oniz, oniz_df, _ = pm.metrajdan_agirlik_hesapla(st.session_state.df)
        if ok_oniz:
            oniz_comp, _ = pm.hesapla_pursantaj(oniz_df, st.session_state.bedel)
            oniz_pay_map = dict(zip(oniz_comp["WBS"].astype(str), oniz_comp["Genel_%"].round(2)))
        else:
            oniz_pay_map = dict(zip(yaprak_metraj_df["WBS"].astype(str), yaprak_metraj_df["Genel_%"].round(2)))

        yaprak_metraj_df["Kaynak"] = np.where(
            yaprak_metraj_df["Metraj_Tutar"] > 0,
            "📐 Metraj",
            np.where(yaprak_metraj_df["Genel_%"] > 0, "✏️ Planlama", "-"),
        )
        yaprak_metraj_df["Hesaplanan Tutar"] = yaprak_metraj_df.apply(
            lambda r: (
                pm.para_bicimlendir_tr(r["Metraj_Tutar"]) if hesap_modu == "Birim Fiyat (₺)" else pm.bedel_bicimlendir(r["Metraj_Tutar"])
            ) if r["Metraj_Tutar"] > 0 else "-",
            axis=1,
        )
        yaprak_metraj_df["Planlama Payı (%)"] = yaprak_metraj_df["Genel_%"].round(2)
        yaprak_metraj_df["Öngörülen Pay (%)"] = yaprak_metraj_df["WBS"].astype(str).map(oniz_pay_map).fillna(0.0).round(2)

        metraj_gosterim_df = yaprak_metraj_df[[
            "WBS", "Ağaç Görünümü", "Ad", "Kaynak", "Birim", "Metraj",
            "Birim_Fiyat_Katsayi", "Hesaplanan Tutar", "Planlama Payı (%)", "Öngörülen Pay (%)",
        ]].copy()
        metraj_gosterim_df["Metraj"] = metraj_gosterim_df["Metraj"].apply(lambda x: np.nan if float(x) == 0.0 else float(x))
        metraj_gosterim_df["Birim_Fiyat_Katsayi"] = metraj_gosterim_df["Birim_Fiyat_Katsayi"].apply(
            lambda x: np.nan if float(x) == 0.0 else float(x)
        )

        duzenlenen_metraj = st.data_editor(
            metraj_gosterim_df,
            use_container_width=True,
            hide_index=True,
            num_rows="fixed",
            height=420,
            column_config={
                "WBS": st.column_config.TextColumn("WBS", disabled=True, width="small"),
                "Ağaç Görünümü": st.column_config.TextColumn("Hiyerarşi", disabled=True, width="medium"),
                "Ad": st.column_config.TextColumn("Aktivite Adı", disabled=True),
                "Kaynak": st.column_config.TextColumn("Ağırlık Kaynağı", disabled=True, width="small"),
                "Birim": st.column_config.TextColumn("✏️ Birim", width="small"),
                "Metraj": st.column_config.NumberColumn("✏️ Metraj", format="%.2f", min_value=0.0, width="small"),
                "Birim_Fiyat_Katsayi": st.column_config.NumberColumn(f"✏️ {hesap_modu}", format="%.2f", min_value=0.0, width="small"),
                "Hesaplanan Tutar": st.column_config.TextColumn(
                    "Çarpım Tutarı (₺)" if hesap_modu == "Birim Fiyat (₺)" else "Ağırlık Puanı",
                    disabled=True,
                    width="small",
                ),
                "Planlama Payı (%)": st.column_config.NumberColumn("Planlama Payı (%)", format="%.2f %%", disabled=True, width="small"),
                "Öngörülen Pay (%)": st.column_config.NumberColumn("Öngörülen Pay (%)", format="%.2f %%", disabled=True, width="small"),
            },
            key=f"metraj_editor_{st.session_state.editor_version}",
        )

        guncel_metraj_df, metraj_degisti = pm.metraj_editor_degisikliklerini_uygula(
            st.session_state.df, yaprak_metraj_df, duzenlenen_metraj
        )
        aktif_metraj_kaynak = guncel_metraj_df if metraj_degisti else st.session_state.df

        if uygula_tiklandi:
            ok, sonuc_df_veya_hata, yeni_toplam = pm.metrajdan_agirlik_hesapla(aktif_metraj_kaynak)
            if not ok:
                st.error(sonuc_df_veya_hata)
            else:
                st.session_state.df = sonuc_df_veya_hata
                if bedeli_esitle and hesap_modu == "Birim Fiyat (₺)" and yeni_toplam > 0:
                    st.session_state.bedel = yeni_toplam
                    st.session_state.bedel_str = pm.bedel_bicimlendir(yeni_toplam)
                    st.session_state.bedel_version += 1
                zaman = pm.aktif_durum_kaydet(st.session_state.df, st.session_state.bedel, proje_id=aktif_proje_id, db_path=db_yol)
                st.session_state.son_yerel_kayit = zaman
                st.session_state.editor_version += 1
                bedel_notu = f" Sözleşme Bedeli {pm.para_bicimlendir_tr(st.session_state.bedel)} olarak güncellendi." if (bedeli_esitle and hesap_modu == "Birim Fiyat (₺)") else ""
                st.session_state.bilgi_mesaji = f"✅ Ağırlıklar Planlama tablosuna aktarıldı!{bedel_notu}"
                st.rerun()
        elif metraj_degisti:
            st.session_state.df = guncel_metraj_df
            st.session_state.editor_version += 1
            st.rerun()

    # =========================================================================
    # SEKME 3: İLERLEME GİRİŞİ + TARİHLİ KAYIT
    # =========================================================================
    with tab2:
        st.markdown("### ✅ Hızlı İlerleme Girişi (Sadece Çocuğu Olmayan Aktiviteler)")
        st.caption(
            "Bu bölüm yalnızca ilerleme yüzdelerinin girilmesi ve tarihli dönem kaydı alınması içindir. "
            "Alt kırılımı bulunan ana başlıklar aşağıda salt okunur özet olarak otomatik hesaplanır."
        )

        st.markdown("<div class='filter-container'>", unsafe_allow_html=True)
        k_c1, k_c2, k_c3 = st.columns([1.1, 2.0, 1.3])
        with k_c1:
            guncelleme_tarihi = st.date_input("📅 Güncelleme Tarihi:", value=datetime.date.today())
        with k_c2:
            guncelleme_aciklama = st.text_input("📝 Dönem / Güncelleme Notu:", placeholder="Örn: 1. Hakediş / Kasım Hafta 3")
        with k_c3:
            st.markdown("<div style='margin-top: 28px;'></div>", unsafe_allow_html=True)
            if st.button("💾 İlerleme Güncellemesini Kaydet", use_container_width=True, type="primary"):
                kayit_id = pm.guncelleme_kaydet(
                    guncelleme_tarihi=guncelleme_tarihi,
                    aciklama=guncelleme_aciklama,
                    raw_df=st.session_state.df,
                    bedel=st.session_state.bedel,
                    proje_id=aktif_proje_id,
                    db_path=db_yol,
                )
                st.session_state.son_yerel_kayit = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                st.session_state.bilgi_mesaji = (
                    f"✅ #{kayit_id} numaralı güncelleme ({guncelleme_tarihi.strftime('%Y-%m-%d')}) kaydedildi!"
                )
                st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

        yaprak_giris_df = pm.wbs_sirala(df[df["Is_Leaf"]][
            ["WBS", "Ağaç Görünümü", "Ad", "Genel_%", "Bütçe (TR)", "İlerleme_%", "Hakediş (TR)"]
        ]).reset_index(drop=True)

        duzenlenen_yaprak = st.data_editor(
            yaprak_giris_df,
            use_container_width=True,
            hide_index=True,
            num_rows="fixed",
            height=420,
            column_config={
                "WBS": st.column_config.TextColumn("WBS", disabled=True, width="small"),
                "Ağaç Görünümü": st.column_config.TextColumn("Hiyerarşi", disabled=True, width="medium"),
                "Ad": st.column_config.TextColumn("Aktivite Adı", disabled=True),
                "Genel_%": st.column_config.NumberColumn("Genel Pay (%)", format="%.2f %%", disabled=True, width="small"),
                "Bütçe (TR)": st.column_config.TextColumn("Bütçe (₺)", disabled=True, width="small"),
                "İlerleme_%": st.column_config.NumberColumn("✏️ İlerleme (%)", format="%.2f %%", min_value=0.0, max_value=100.0, width="small"),
                "Hakediş (TR)": st.column_config.TextColumn("Hakediş (₺)", disabled=True, width="small"),
            },
            key=f"leaf_progress_editor_{st.session_state.editor_version}",
        )

        yaprak_eslesme = {
            str(duzenlenen_yaprak.iloc[i]["WBS"]): duzenlenen_yaprak.iloc[i]["İlerleme_%"]
            for i in range(len(duzenlenen_yaprak))
        }
        yeni_yaprak_df, yaprak_degisti, _ = pm.yaprak_ilerleme_guncelle(st.session_state.df, df, yaprak_eslesme)
        if yaprak_degisti:
            st.session_state.df = yeni_yaprak_df
            st.session_state.editor_version += 1
            st.rerun()

        ana_basliklar_df = pm.wbs_sirala(df[~df["Is_Leaf"]][
            ["WBS", "Ağaç Görünümü", "Genel_%", "Bütçe (TR)", "İlerleme_%", "Hakediş (TR)"]
        ]).reset_index(drop=True)
        if not ana_basliklar_df.empty:
            st.markdown("#### 🔒 Ana Başlıklar (Salt Okunur — Alt Aktivitelerden Otomatik Hesaplanır)")
            st.dataframe(
                ana_basliklar_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "WBS": st.column_config.TextColumn("WBS", width="small"),
                    "Ağaç Görünümü": st.column_config.TextColumn("Ana Başlık", width="medium"),
                    "Genel_%": st.column_config.NumberColumn("Genel Pay (%)", format="%.2f %%", width="small"),
                    "Bütçe (TR)": st.column_config.TextColumn("Bütçe (₺)", width="small"),
                    "İlerleme_%": st.column_config.ProgressColumn("Otomatik İlerleme (%)", format="%.2f %%", min_value=0.0, max_value=100.0),
                    "Hakediş (TR)": st.column_config.TextColumn("Hakediş (₺)", width="small"),
                },
            )

    # =========================================================================
    # SEKME 4: KAYITLI GÜNCELLEMELER ARŞİVİ + İKİ DÖNEM ARASI FARK & TEK SAYFA RAPOR
    # =========================================================================
    with tab_kayitlar:
        st.markdown("### 🗂️ Kayıtlı İlerleme Güncellemeleri & İki Dönem Arası Hakediş Farkı")

        if not kayitlar:
            st.info(
                "Henüz kaydedilmiş bir ilerleme güncellemesi yok. "
                "**✅ İlerleme Girişi** sekmesinden tarih girip kayıt aldığınızda burada arşivlenecek ve dönem farkı raporu aktif olacaktır."
            )
        else:
            # --- BÖLÜM A: İKİ DÖNEM ARASI HAKEDİŞ FARKI + TEK SAYFA ÖZET RAPOR ---
            st.markdown("#### ⚖️ İki Dönem Arası Hakediş Farkı & Tek Sayfa Özet Rapor")
            donem_secenekleri = {}
            for k in kayitlar:
                etk = f"#{k['id']} | {k['guncelleme_tarihi']} — {k['aciklama']} ({pm.yuzde_bicimlendir_tr(k['genel_ilerleme'])})"
                donem_secenekleri[etk] = ("kayit", k["id"])
            donem_secenekleri[f"🟢 Mevcut Aktif Çalışma ({pm.yuzde_bicimlendir_tr(genel_ilerleme)})"] = ("aktif", None)

            secenek_list = list(donem_secenekleri.keys())
            d_c1, d_c2 = st.columns(2)
            with d_c1:
                eski_varsayilan_idx = 1 if len(kayitlar) >= 2 else 0
                eski_sec_label = st.selectbox(
                    "📌 Baz (Önceki) Dönem:",
                    options=secenek_list,
                    index=eski_varsayilan_idx,
                    key="donem_eski_sec",
                )
            with d_c2:
                yeni_varsayilan_idx = 0 if len(kayitlar) >= 2 else len(secenek_list) - 1
                yeni_sec_label = st.selectbox(
                    "🎯 Karşılaştırılan (Yeni) Dönem:",
                    options=secenek_list,
                    index=yeni_varsayilan_idx,
                    key="donem_yeni_sec",
                )

            def _donem_verisi_al(sec_tuple):
                tip, kid = sec_tuple
                if tip == "aktif":
                    return st.session_state.df, st.session_state.bedel
                det = pm.guncelleme_detay_getir(kid, db_path=db_yol)
                return det["df"], det["bedel"]

            eski_df_k, eski_bedel_k = _donem_verisi_al(donem_secenekleri[eski_sec_label])
            yeni_df_k, yeni_bedel_k = _donem_verisi_al(donem_secenekleri[yeni_sec_label])
            wbs_fark_df, grup_fark_df, ozet = pm.donem_farki_hesapla(eski_df_k, eski_bedel_k, yeni_df_k, yeni_bedel_k)

            # Özet 4 KPI + Tek Sayfa Rapor İndirme Butonları
            fk1, fk2, fk3, fk4 = st.columns(4)
            with fk1:
                st.markdown(f"<div class='kpi-diff' style='background:#f8fafc;border-color:#cbd5e1;'><div class='kpi-diff-lbl' style='color:#475569;'>Önceki Hakediş ({pm.yuzde_bicimlendir_tr(ozet['onceki_ilerleme'])})</div><div class='kpi-diff-val' style='color:#0f172a;'>{pm.para_bicimlendir_tr(ozet['onceki_hakedis'])}</div></div>", unsafe_allow_html=True)
            with fk2:
                st.markdown(f"<div class='kpi-diff'><div class='kpi-diff-lbl'>BU DÖNEM HAKEDİŞİ (+{pm.yuzde_bicimlendir_tr(ozet['donem_ilerleme_farki'])})</div><div class='kpi-diff-val'>{pm.para_bicimlendir_tr(ozet['bu_donem_hakedis'])}</div></div>", unsafe_allow_html=True)
            with fk3:
                st.markdown(f"<div class='kpi-diff' style='background:#f8fafc;border-color:#cbd5e1;'><div class='kpi-diff-lbl' style='color:#475569;'>Yeni Kümülatif ({pm.yuzde_bicimlendir_tr(ozet['yeni_ilerleme'])})</div><div class='kpi-diff-val' style='color:#0f172a;'>{pm.para_bicimlendir_tr(ozet['yeni_hakedis'])}</div></div>", unsafe_allow_html=True)
            with fk4:
                html_rapor = pm.donem_farki_html_ozet_olustur(
                    aktif_proje_adi, eski_sec_label, yeni_sec_label, wbs_fark_df, grup_fark_df, ozet
                )
                excel_fark = pm.donem_farki_excel_olustur(
                    aktif_proje_adi, eski_sec_label, yeni_sec_label, wbs_fark_df, grup_fark_df, ozet
                )
                st.download_button(
                    "📄 Tek Sayfa Özet Rapor (Yazdır / PDF)",
                    data=html_rapor.encode("utf-8"),
                    file_name=f"{aktif_proje_adi.replace(' ', '_')}_donem_ozeti.html",
                    mime="text/html",
                    use_container_width=True,
                )
                st.download_button(
                    "📊 Dönem Farkı Excel (Tek Sayfa A4)",
                    data=excel_fark,
                    file_name=f"{aktif_proje_adi.replace(' ', '_')}_donem_farki.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

            st.dataframe(
                wbs_fark_df[[
                    "WBS", "Ağaç Görünümü", "Bütçe (TR)",
                    "Önceki İlerleme (%)", "Yeni İlerleme (%)", "Dönem İlerleme Farkı (%)",
                    "Önceki Hakediş (TR)", "Bu Dönem Hakedişi (TR)", "Yeni Hakediş (TR)",
                ]],
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Önceki İlerleme (%)": st.column_config.NumberColumn("Önceki (%)", format="%.2f %%"),
                    "Yeni İlerleme (%)": st.column_config.NumberColumn("Yeni (%)", format="%.2f %%"),
                    "Dönem İlerleme Farkı (%)": st.column_config.NumberColumn("Fark (%)", format="%.2f %%"),
                },
            )

            st.divider()

            # --- BÖLÜM B: TÜM KAYITLI GÜNCELLEMELER ARŞİVİ ---
            st.markdown("#### 📚 Kayıtlı Güncellemeler Listesi")
            ozet_tablo = pd.DataFrame([
                {
                    "Kayıt No": k["id"],
                    "Güncelleme Tarihi": k["guncelleme_tarihi"],
                    "Açıklama": k["aciklama"],
                    "Sözleşme Bedeli (₺)": pm.para_bicimlendir_tr(k["bedel"]),
                    "Toplam Hakediş (₺)": pm.para_bicimlendir_tr(k["toplam_hakedis"]),
                    "Genel İlerleme (%)": k["genel_ilerleme"],
                    "Kayıt Zamanı": k["kayit_zamani"],
                }
                for k in kayitlar
            ])
            st.dataframe(
                ozet_tablo,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Kayıt No": st.column_config.NumberColumn("No", format="%d", width="small"),
                    "Genel İlerleme (%)": st.column_config.ProgressColumn(
                        "Genel İlerleme (%)", format="%.2f %%", min_value=0.0, max_value=100.0
                    ),
                },
            )

            secenek_haritasi = {
                f"#{k['id']} | {k['guncelleme_tarihi']} — {k['aciklama']} ({pm.yuzde_bicimlendir_tr(k['genel_ilerleme'])})": k["id"]
                for k in kayitlar
            }
            secili_etiket = st.selectbox("🔍 Detayını İncelemek İstediğiniz Kaydı Seçin:", list(secenek_haritasi.keys()))
            secili_id = secenek_haritasi[secili_etiket]
            detay = pm.guncelleme_detay_getir(secili_id, db_path=db_yol)

            if detay:
                detay_comp, _ = pm.hesapla_pursantaj(detay["df"], detay["bedel"])
                detay_comp = pm.wbs_sirala(detay_comp)
                a1, a2, a3 = st.columns([1.4, 1.4, 1.2])
                with a1:
                    if st.button("↩️ Bu Kaydı Aktif Çalışmaya Geri Yükle", use_container_width=True):
                        st.session_state.df = detay["df"]
                        st.session_state.bedel = detay["bedel"]
                        st.session_state.bedel_str = pm.bedel_bicimlendir(detay["bedel"])
                        st.session_state.bedel_version += 1
                        st.session_state.secili_wbs_listesi = [detay["df"].iloc[0]["WBS"]]
                        st.session_state.editor_version += 1
                        st.session_state.bilgi_mesaji = f"✅ #{detay['id']} ({detay['guncelleme_tarihi']}) kaydı aktif çalışmaya yüklendi."
                        st.rerun()
                with a2:
                    st.download_button(
                        "📊 Bu Kaydın Excel Raporunu İndir",
                        data=pm.excel_olustur(detay_comp, detay["bedel"], kayitlar=kayitlar, proje_adi=aktif_proje_adi),
                        file_name=f"pursantaj_{detay['guncelleme_tarihi']}_#{detay['id']}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
                with a3:
                    if st.button("🗑️ Bu Kaydı Sil", use_container_width=True, type="primary"):
                        pm.guncelleme_sil(secili_id, db_path=db_yol)
                        st.session_state.bilgi_mesaji = f"🗑️ #{secili_id} numaralı kayıt silindi."
                        st.rerun()

                st.dataframe(
                    detay_comp[[
                        "WBS", "Ağaç Görünümü", "Kalem Tipi", "Yerel_%", "Genel_%",
                        "Bütçe (TR)", "İlerleme_%", "Hakediş (TR)", "Etkin_Grup 1", "Etkin_Grup 2", "Etkin_Grup 3"
                    ]],
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Yerel_%": st.column_config.NumberColumn("Yerel (%)", format="%.2f %%"),
                        "Genel_%": st.column_config.NumberColumn("Genel (%)", format="%.2f %%"),
                        "İlerleme_%": st.column_config.ProgressColumn("İlerleme (%)", format="%.2f %%", min_value=0.0, max_value=100.0),
                    },
                )

    # =========================================================================
    # SEKME 5: PİVOT RAPOR VE GRUP BAZLI GRAFİKSEL TAKİP
    # =========================================================================
    with tab3:
        st.markdown("### 📊 Dinamik Pivot Rapor & Grup Bazlı Grafiksel İlerleme Takibi")
        p_col1, p_col2 = st.columns([1, 3])
        with p_col1:
            grup_secim = st.selectbox("Raporlama & Grafik Kriterini Seçin:", pm.GRUP_COLUMNS)
            st.caption(
                "ℹ️ Bir ana başlığa atanan grup, altındaki grupsuz (`-`) aktivitelere otomatik olarak aktarılır; "
                "böylece bütçe çift sayılmadan tüm gruplar pivota ve grafiklere yansır."
            )
        with p_col2:
            pivot_data, ezilen_gruplar = pm.pivot_tablo_olustur(df, grup_secim)
            pivot_gosterim = pivot_data[[
                grup_secim, "Kalem_Sayisi", "Bütçe (TR)", "Hakediş (TR)", "Gerçekleşme (%)"
            ]].copy()
            st.dataframe(
                pivot_gosterim,
                use_container_width=True,
                hide_index=True,
                column_config={
                    grup_secim: st.column_config.TextColumn(grup_secim, width="medium"),
                    "Kalem_Sayisi": st.column_config.NumberColumn("Kalem Adedi (Aktivite)", format="%d"),
                    "Bütçe (TR)": st.column_config.TextColumn("Bütçe (₺)", width="medium"),
                    "Hakediş (TR)": st.column_config.TextColumn("Hakediş (₺)", width="medium"),
                    "Gerçekleşme (%)": st.column_config.ProgressColumn(
                        "Fiziksel İlerleme (%)", format="%.2f %%", min_value=0.0, max_value=100.0
                    ),
                },
            )
            if ezilen_gruplar:
                st.info(
                    f"ℹ️ Not: Üst başlığa atanan **{', '.join(ezilen_gruplar)}** grubu, altındaki tüm aktivitelerin "
                    "kendi özel grubu bulunduğu için bütçe çift sayımını önlemek adına ayrı satır olarak eklenmedi."
                )

        if not pivot_data.empty:
            st.markdown(f"#### 📊 {grup_secim} Bazlı Mevcut Durum Grafikleri")
            g1, g2 = st.columns(2)
            with g1:
                st.markdown("**Fiziksel İlerleme (%) — Gruplara Göre**")
                st.bar_chart(pivot_data.set_index(grup_secim)[["Gerçekleşme (%)"]])
            with g2:
                st.markdown("**Bütçe vs. Gerçekleşen Hakediş (₺)**")
                butce_grafik_df = pivot_data.set_index(grup_secim)[["Toplam_Butce", "Gerceklesen_Hakedis"]].rename(
                    columns={"Toplam_Butce": "Bütçe (₺)", "Gerceklesen_Hakedis": "Hakediş (₺)"}
                )
                st.bar_chart(butce_grafik_df)

        st.markdown(f"#### 📈 Zaman İçinde {grup_secim} İlerleme Trendi (Kümülatif Çizgi + Periyodik Sütun Bar)")
        if not kayitlar:
            st.info(
                "Tarihsel ilerleme grafiğini görmek için **✅ İlerleme Girişi** sekmesinden "
                "en az bir tarihli güncelleme kaydedin."
            )
        else:
            trend_df = pm.grup_trend_tablosu_olustur(kayitlar, grup_secim)
            if not trend_df.empty:
                secilebilir_seriler = trend_df.columns.tolist()
                secili_kombo_seri = st.selectbox(
                    "Kümülatif (Çizgi) & Periyodik (Bar) Analiz Edilecek Seri:",
                    options=secilebilir_seriler,
                    index=0,
                    key="kombo_seri_secim",
                )
                kombo_df = pm.ilerleme_trend_kombo_verisi(kayitlar, grup_secim, secili_kombo_seri)

                st.caption("🔵 **Mavi Sütunlar:** Dönemsel (Periyodik) İlerleme (%)  |  🔴 **Kırmızı Çizgi:** Kümülatif İlerleme (%)")
                st.vega_lite_chart(
                    kombo_df,
                    {
                        "height": 360,
                        "encoding": {
                            "x": {
                                "field": "Tarih",
                                "type": "ordinal",
                                "sort": None,
                                "title": "Güncelleme Tarihi",
                                "axis": {"labelAngle": -25},
                            }
                        },
                        "layer": [
                            {
                                "mark": {
                                    "type": "bar",
                                    "color": "#3b82f6",
                                    "opacity": 0.65,
                                    "cornerRadiusTopLeft": 4,
                                    "cornerRadiusTopRight": 4,
                                    "size": 36,
                                },
                                "encoding": {
                                    "y": {
                                        "field": "Periyodik İlerleme (%)",
                                        "type": "quantitative",
                                        "title": "İlerleme (%)",
                                        "scale": {"domainMin": 0, "domainMax": 100},
                                    },
                                    "tooltip": [
                                        {"field": "Tarih", "type": "ordinal"},
                                        {"field": "Periyodik İlerleme (%)", "type": "quantitative", "format": ".2f"},
                                        {"field": "Kümülatif İlerleme (%)", "type": "quantitative", "format": ".2f"},
                                    ],
                                },
                            },
                            {
                                "mark": {
                                    "type": "line",
                                    "color": "#ef4444",
                                    "strokeWidth": 3,
                                    "point": {"filled": True, "size": 75, "color": "#ef4444"},
                                },
                                "encoding": {
                                    "y": {"field": "Kümülatif İlerleme (%)", "type": "quantitative"},
                                    "tooltip": [
                                        {"field": "Tarih", "type": "ordinal"},
                                        {"field": "Kümülatif İlerleme (%)", "type": "quantitative", "format": ".2f"},
                                        {"field": "Periyodik İlerleme (%)", "type": "quantitative", "format": ".2f"},
                                    ],
                                },
                            },
                        ],
                    },
                    use_container_width=True,
                )

                with st.expander("📋 Kümülatif / Periyodik Trend Veri Tablosu ve Çoklu Grup Karşılaştırması", expanded=False):
                    st.dataframe(kombo_df, use_container_width=True, hide_index=True)
                    secili_seriler = st.multiselect(
                        "Çoklu Grup Karşılaştırma (Kümülatif Çizgi):",
                        options=secilebilir_seriler,
                        default=secilebilir_seriler,
                    )
                    if secili_seriler:
                        st.line_chart(trend_df[secili_seriler])


if not os.environ.get("PURSANTAJ_TEST_MODE"):
    render_app()