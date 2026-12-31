import streamlit as st
import pandas as pd
import os, io
from datetime import date

st.set_page_config(
    page_title="Mfumo wa Matokeo ya Usaili",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
.block-container { border: 6px solid #0047AB; border-radius: 16px; padding: 2rem 1.8rem !important; margin: 1.5rem auto; background: #FFF; box-shadow: 0 6px 20px rgba(0,71,171,0.18); }
.block-container, .block-container p, .block-container span, .block-container label, .block-container h1, .block-container h2, .block-container h3, .block-container div, [data-testid="stMetricValue"], [data-testid="stMetricLabel"] {
    color: #006400 !important;
    font-weight: 800 !important;
}
.kichwa-kijani { color: #006400 !important; font-size: 2rem; font-weight: 900 !important; margin-bottom: 0; line-height: 1.2; }
.maelezo-kijani { color: #008000 !important; font-size: 0.95rem; font-weight: 800 !important; margin: 4px 0 18px 0; }
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button {
    font-weight: 900 !important;
    font-size: 0.96rem !important;
    border-width: 2px !important;
    border-radius: 10px !important;
    padding: 0.55rem 1rem !important;
    box-shadow: 0 3px 8px rgba(0,0,0,0.14) !important;
}
div.stButton > button *, div.stDownloadButton > button *, div.stFormSubmitButton > button * { color: #FFFFFF !important; }
div.stButton > button[kind="secondary"] *, div.stDownloadButton > button[kind="secondary"] * { color: #006400 !important; }
div[data-baseweb="tab-list"] {
    gap: 8px !important;
    flex-wrap: wrap !important;
    margin-bottom: 10px !important;
}
button[data-baseweb="tab"] {
    background-color: #111111 !important;
    border: 2px solid #000000 !important;
    border-radius: 10px !important;
    padding: 10px 16px !important;
    box-shadow: 0 3px 6px rgba(0,0,0,0.25) !important;
}
button[data-baseweb="tab"] * {
    color: #FFFFFF !important;
    font-weight: 900 !important;
}
button[data-baseweb="tab"][aria-selected="true"] {
    background-color: #000000 !important;
    border: 3px solid #008000 !important;
    transform: translateY(-1px);
}
</style>
""", unsafe_allow_html=True)

F_DATA, F_HIFADHI, F_KAZIDATA = "matokeo_usaili.csv", "kumbukumbu_zote.csv", "kazidata_ufaulu.csv"
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

def pakia(f):
    if os.path.exists(f) and os.path.getsize(f) > 0:
        try:
            return pd.read_csv(f).to_dict("records")
        except Exception:
            pass
    return []

def hifadhi(d, f):
    try:
        if len(d) > 0:
            pd.DataFrame(d).to_csv(f, index=False)
        elif os.path.exists(f):
            os.remove(f)
    except Exception:
        pass

def tengeneza_excel_kada(df_w, df_f, kichwa):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        pd.DataFrame([[kichwa]]).to_excel(w, index=False, header=False, sheet_name="Waliofaulu", startrow=0)
        df_f.to_excel(w, index=False, sheet_name="Waliofaulu", startrow=2)
        pd.DataFrame([[kichwa]]).to_excel(w, index=False, header=False, sheet_name="Matokeo Yote", startrow=0)
        df_w.to_excel(w, index=False, sheet_name="Matokeo Yote", startrow=2)
    return out.getvalue()

def tengeneza_excel_zote(df_k, kichwa="MATOKEO YA KADA"):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df_k.to_excel(w, index=False, sheet_name="Jumla_Zote")
        if "Kada" in df_k.columns:
            used = {"Jumla_Zote"}
            for idx, (k_jina, k_df) in enumerate(df_k.groupby("Kada"), start=1):
                base = "".join(c for c in str(k_jina) if c.isalnum() or c == " ").strip()[:24] or f"Kada_{idx}"
                s_name = base if base not in used else f"{base[:20]}_{idx}"
                used.add(s_name)
                pd.DataFrame([[f"{kichwa}: {k_jina}"]]).to_excel(w, index=False, header=False, sheet_name=s_name, startrow=0)
                k_df.to_excel(w, index=False, sheet_name=s_name, startrow=2)
    return out.getvalue()

def tengeneza_template():
    out = io.BytesIO()
    df_t = pd.DataFrame({"Namba": ["PSRS/2026/001"], "Jina Kamili": ["JUMA BAKARI JUMA"], "Jinsia": ["ME"], "Alama (%)": [78.5]})
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df_t.to_excel(w, index=False, sheet_name="Kiolezo")
    return out.getvalue()

def onyesha_majedwali(df_src, prefix):
    for idx, (k_jina, k_df) in enumerate(df_src.groupby("Kada")):
        rangi = "#0047AB" if idx % 2 == 0 else "#6A0DAD"
        bg = "#F0F5FF" if idx % 2 == 0 else "#F8F0FF"
        html_tbl = k_df.to_html(index=False, border=0)
        st.markdown(
            f'<div style="border:4px solid {rangi};border-radius:12px;padding:12px;background:{bg};margin-bottom:14px;overflow-x:auto;">'
            f'<div style="color:#006400 !important;font-weight:900;margin-bottom:8px;">📌 KADA: {k_jina} ({len(k_df)} Wasailiwa)</div>'
            f'<style>.{prefix}-{idx} table{{width:100%;border-collapse:collapse;background:#FFF;font-size:0.88rem;}}'
            f'.{prefix}-{idx} th{{background-color:{rangi};color:#FFF !important;font-weight:900;padding:8px;text-align:left;}}'
            f'.{prefix}-{idx} td{{padding:7px 8px;border-bottom:1px solid #E0E0E0;color:#006400 !important;font-weight:800;}}</style>'
            f'<div class="{prefix}-{idx}">{html_tbl}</div></div>',
            unsafe_allow_html=True
        )

for k_st, d_val in [("wasailiwa", pakia(F_DATA)), ("kumbukumbu", pakia(F_HIFADHI)), ("kazidata", pakia(F_KAZIDATA)), ("u_key", 0), ("ujumbe_mpya", "")]:
    if k_st not in st.session_state:
        st.session_state[k_st] = d_val

with st.sidebar:
    st.markdown("## 👤 Wasifu (Profile)")
    picha_prof = st.file_uploader("Badili Picha ya Wasifu:", type=["png", "jpg", "jpeg"], key="prof_pic")
    if picha_prof is not None:
        st.image(picha_prof, width=110)
    else:
        st.markdown(
            '<div style="width:85px;height:85px;border-radius:50%;background:#0047AB;color:#FFF !important;'
            'display:flex;align-items:center;justify-content:center;font-size:2.2rem;margin-bottom:8px;">👨‍💼</div>',
            unsafe_allow_html=True
        )
    jina_msimamizi = st.text_input("Jina la Msimamizi:", value="Paul MWASAMBAPA")
    cheo_msimamizi = st.text_input("Cheo / Idara:", value="Mchambuzi wa Usaili (PSRS)")
    st.caption(f"🟢 **Mtumiaji:** {jina_msimamizi} ({cheo_msimamizi})")

    st.divider()

    st.markdown("## 📊 Dashibodi ya Jumla")
    if not st.session_state.wasailiwa:
        st.info("Bado hakuna takwimu. Ingiza wasailiwa ili kuona dashibodi.")
    else:
        df_dash = pd.DataFrame(st.session_state.wasailiwa)
        df_dash["Alama (%)"] = pd.to_numeric(df_dash["Alama (%)"], errors="coerce").fillna(0.0)
        if "Kada" not in df_dash.columns:
            df_dash["Kada"] = "KADA"

        d1, d2 = st.columns(2)
        d1.metric("Jumla ya Kada", df_dash["Kada"].nunique())
        d2.metric("Wasailiwa Wote", len(df_dash))

        d3, d4 = st.columns(2)
        d3.metric("Waliofaulu (≥50%)", len(df_dash[df_dash["Alama (%)"] >= 50.0]))
        d4.metric("Wastani (%)", f"{df_dash['Alama (%)'].mean():.1f}%")

        st.markdown("**📈 Idadi ya Wasailiwa Kwa Kada:**")
        st.bar_chart(df_dash.groupby("Kada")["Namba"].count(), height=200)

st.markdown('<div class="kichwa-kijani">📋 Mfumo wa Kupanga Matokeo ya Usaili</div>', unsafe_allow_html=True)
st.markdown('<div class="maelezo-kijani">✨ Paul MWASAMBAPA designer | Mfumo wa Kuchakata Matokeo (Ajira Portal)</div>', unsafe_allow_html=True)

kada_zilizopo = sorted(list({str(m.get("Kada", "")).strip().upper() for m in st.session_state.wasailiwa if str(m.get("Kada", "")).strip()}))

with st.container(border=True):
    st.markdown("**⚙️ Mipangilio ya Usaili (Chagua Kada, Andika Mpya au Ondoa Kada)**")
    col_sel, col_del = st.columns([3, 1.3])
    chaguo_orodha = ["➕ Andika Kada Mpya..."] + kada_zilizopo
    chaguo_kada = col_sel.selectbox("📂 Chagua Kada Zilizopo:", chaguo_orodha, index=1 if kada_zilizopo else 0)
    if chaguo_kada != "➕ Andika Kada Mpya...":
        col_del.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if col_del.button("🗑️ Ondoa Kada Hii", use_container_width=True):
            st.session_state.wasailiwa = [m for m in st.session_state.wasailiwa if str(m.get("Kada", "")).strip().upper() != chaguo_kada]
            hifadhi(st.session_state.wasailiwa, F_DATA)
            st.session_state.ujumbe_mpya = f"🗑️ Kada ya **{chaguo_kada}** imeondolewa!"
            st.rerun()
    c1, c2, c3 = st.columns([2, 1.5, 1.5])
    if chaguo_kada == "➕ Andika Kada Mpya...":
        kada = c1.text_input("Andika Jina la Kada Mpya:", value="Afisa TEHAMA II", placeholder="Mfano: WALIMU, TEHAMA")
    else:
        kada = c1.text_input("Kada Iliyochaguliwa:", value=chaguo_kada)
    tarehe_u = c2.date_input("Chagua Tarehe:", value=date.today())
    pass_mark = c3.number_input("Alama ya Ufaulu (%):", 1.0, 100.0, 50.0, 1.0)
    t_str = tarehe_u.strftime("%d/%m/%Y")
    kada_safi = kada.strip().upper() or "KADA ISIYOTAJWA"

wasailiwa_kada = [m for m in st.session_state.wasailiwa if str(m.get("Kada", kada_safi)).strip().upper() == kada_safi]

df_sasa = pd.DataFrame()
if wasailiwa_kada:
    df_sasa = pd.DataFrame(wasailiwa_kada)
    if "Tarehe" not in df_sasa.columns:
        df_sasa["Tarehe"] = t_str
    df_sasa["Kada"] = kada_safi
    df_sasa["Alama (%)"] = pd.to_numeric(df_sasa["Alama (%)"], errors="coerce").fillna(0.0)
    df_sasa = df_sasa.sort_values(by=["Alama (%)", "Jina Kamili"], ascending=[False, True]).reset_index(drop=True)
    df_sasa.insert(0, "Nafasi", df_sasa["Alama (%)"].rank(ascending=False, method="min").astype(int))
    df_sasa["Hali"] = df_sasa["Alama (%)"].apply(lambda x: "AMEFAULU" if x >= pass_mark else "AMEFELI")

with t2:
    b1, b2 = st.columns([2.5, 1.5])
    b1.info(f"Safu: **Namba**, **Jina Kamili**, **Jinsia**, **Alama (%)** (Kada: **{kada_safi}**)")
    b2.download_button("📄 Pakua Kiolezo", tengeneza_template(), "Kiolezo_Usaili.xlsx", EXCEL_MIME, use_container_width=True)
    f_up = st.file_uploader("Chagua faili:", type=["csv", "xlsx"], key=f"up_{st.session_state.u_key}")
    if f_up is not None:
        try:
            df_u = pd.read_csv(f_up) if f_up.name.endswith(".csv") else pd.read_excel(f_up)
            df_u.columns = df_u.columns.str.strip()
            if {"Namba", "Jina Kamili", "Alama (%)"}.issubset(df_u.columns):
                df_u["Jinsia"] = "-" if "Jinsia" not in df_u.columns else df_u["Jinsia"].fillna("-").astype(str).str.strip().str.upper()
                df_u = df_u.dropna(subset=["Namba", "Jina Kamili"]).copy()
                df_u["Namba"] = df_u["Namba"].astype(str).str.strip().str.upper()
                df_u["Jina Kamili"] = df_u["Jina Kamili"].astype(str).str.strip().str.upper()
                df_u = df_u.drop_duplicates(subset=["Namba"])
                df_u["Alama (%)"] = pd.to_numeric(df_u["Alama (%)"].astype(str).str.replace("%", "", regex=False).str.strip(), errors="coerce").fillna(0.0).clip(0.0, 100.0)
                if "Tarehe" not in df_u.columns:
                    df_u["Tarehe"] = t_str
                df_u["Kada"] = kada_safi
                wapya = df_u[~df_u["Namba"].isin({str(m["Namba"]).strip().upper() for m in wasailiwa_kada})]
                if not wapya.empty:
                    st.session_state.wasailiwa.extend(wapya[["Namba", "Jina Kamili", "Jinsia", "Kada", "Tarehe", "Alama (%)"]].to_dict("records"))
                    hifadhi(st.session_state.wasailiwa, F_DATA)
                    st.session_state.u_key += 1
                    st.rerun()
                else:
                    st.warning("⚠️ Hakuna wasailiwa wapya; namba zote zipo.")
            else:
                st.error("⚠️ Faili halina safu sahihi (Namba, Jina Kamili, Alama (%)).")
        except Exception as e:
            st.error(f"Hitilafu: {e}")

with t3:
    st.subheader("🗄️ Kumbukumbu (Fremu ya Bluu na Zambarau Kila Kada)")
    if not st.session_state.kumbukumbu:
        st.info("Bado hakuna taarifa zilizohifadhiwa kwenye Kumbukumbu.")
    else:
        df_k = pd.DataFrame(st.session_state.kumbukumbu)
        tk = st.text_input("🔍 Tafuta Kwenye Kumbukumbu:", placeholder="Mfano: JUMA, WALIMU, TEHAMA...")
        df_ko = df_k[df_k.apply(lambda r: r.astype(str).str.contains(tk, case=False, regex=False, na=False).any(), axis=1)] if tk else df_k
        if df_ko.empty:
            st.warning("Hakuna matokeo yanayolingana.")
        else:
            st.markdown(f"**📋 Jedwali Kuu la Kumbukumbu ({len(df_ko)} Wasailiwa):**")
            st.dataframe(df_ko, use_container_width=True, hide_index=True)
            if "Kada" in df_ko.columns:
                onyesha_majedwali(df_ko, "tbl")
        if "Kada" in df_k.columns:
            with st.expander("🗑️ Ondoa Kada Moja Kwenye Kumbukumbu"):
                ch_k_kada = st.selectbox("Chagua kada:", sorted(df_k["Kada"].dropna().unique().tolist()))
                if st.button("Ondoa Kada Hii Kwenye Kumbukumbu"):
                    st.session_state.kumbukumbu = [k for k in st.session_state.kumbukumbu if k.get("Kada") != ch_k_kada]
                    hifadhi(st.session_state.kumbukumbu, F_HIFADHI)
                    st.rerun()
        k1, k2 = st.columns(2)
        k1.download_button("📗 Pakua Kumbukumbu (Excel)", tengeneza_excel_zote(df_k), "Kumbukumbu_Kada_Zote.xlsx", EXCEL_MIME, type="primary", use_container_width=True)
        if k2.button("🗑️ Futa Kumbukumbu Zote", use_container_width=True):
            st.session_state.kumbukumbu = list()
            hifadhi(list(), F_HIFADHI)
            st.rerun()

with t4:
    st.subheader("🗃️ Kazidata (Hifadhi Kwa Condition ya Alama za Ufaulu)")
    with st.container(border=True):
        st.markdown("**🎯 Weka Sharti (Condition) la Kuingiza Kwenye Kazidata**")
        cond1, cond2 = st.columns(2)
        alama_min = cond1.number_input("Alama ya Chini (Kuanzia %):", 0.0, 100.0, 50.0, 0.5, key="kd_min")
        alama_max = cond2.number_input("Alama ya Juu (Hadi %):", 0.0, 100.0, 60.0, 0.5, key="kd_max")
        b_kd1, b_kd2 = st.columns(2)
        if b_kd1.button(f"📥 Ingiza {kada_safi} ({alama_min}% - {alama_max}%)", type="primary", use_container_width=True):
            if df_sasa.empty:
                st.warning(f"⚠️ Hakuna wasailiwa kwenye kada ya **{kada_safi}** kwa sasa.")
            elif alama_min > alama_max:
                st.error("⚠️ Alama ya chini haiwezi kuwa kubwa kuliko ya juu!")
            else:
                w_chag = df_sasa[(df_sasa["Alama (%)"] >= alama_min) & (df_sasa["Alama (%)"] <= alama_max)].copy()
                if w_chag.empty:
                    st.warning(f"⚠️ Hakuna msailiwa wa **{kada_safi}** kati ya {alama_min}% na {alama_max}%.")
                else:
                    w_chag = w_chag.sort_values(by=["Alama (%)", "Jina Kamili"], ascending=[False, True]).reset_index(drop=True)
                    w_chag["Nafasi Kazidata"] = w_chag["Alama (%)"].rank(ascending=False, method="min").astype(int)
                    w_chag["Sharti"] = f"{alama_min}% - {alama_max}%"
                    safu_kd = ["Nafasi Kazidata", "Kada", "Tarehe", "Namba", "Jina Kamili", "Jinsia", "Alama (%)", "Sharti"]
                    rek_kd = w_chag[safu_kd].to_dict("records")
                    f_kd = {(x["Kada"], x["Namba"]) for x in rek_kd}
                    kd_safi = [k for k in st.session_state.kazidata if (k.get("Kada"), k.get("Namba")) not in f_kd]
                    kd_safi.extend(rek_kd)
                    st.session_state.kazidata = kd_safi
                    hifadhi(st.session_state.kazidata, F_KAZIDATA)
                    st.rerun()
        if b_kd2.button(f"📥 Ingiza KADA ZOTE ({alama_min}% - {alama_max}%)", use_container_width=True):
            if not st.session_state.wasailiwa:
                st.warning("⚠️ Hakuna wasailiwa walioingizwa kwenye mfumo bado.")
            elif alama_min > alama_max:
                st.error("⚠️ Alama ya chini haiwezi kuwa kubwa kuliko ya juu!")
            else:
                df_all = pd.DataFrame(st.session_state.wasailiwa)
                df_all["Alama (%)"] = pd.to_numeric(df_all["Alama (%)"], errors="coerce").fillna(0.0)
                if "Tarehe" not in df_all.columns:
                    df_all["Tarehe"] = t_str
                w_all = df_all[(df_all["Alama (%)"] >= alama_min) & (df_all["Alama (%)"] <= alama_max)].copy()
                if w_all.empty:
                    st.warning(f"⚠️ Hakuna msailiwa yeyote kati ya {alama_min}% na {alama_max}%.")
                else:
                    rek_zote = list()
                    for k_name, k_grp in w_all.groupby("Kada"):
                        k_grp = k_grp.sort_values(by=["Alama (%)", "Jina Kamili"], ascending=[False, True]).reset_index(drop=True)
                        k_grp["Nafasi Kazidata"] = k_grp["Alama (%)"].rank(ascending=False, method="min").astype(int)
                        k_grp["Sharti"] = f"{alama_min}% - {alama_max}%"
                        safu_kd = ["Nafasi Kazidata", "Kada", "Tarehe", "Namba", "Jina Kamili", "Jinsia", "Alama (%)", "Sharti"]
                        rek_zote.extend(k_grp[safu_kd].to_dict("records"))
                    f_kd = {(x["Kada"], x["Namba"]) for x in rek_zote}
                    kd_safi = [k for k in st.session_state.kazidata if (k.get("Kada"), k.get("Namba")) not in f_kd]
                    kd_safi.extend(rek_zote)
                    st.session_state.kazidata = kd_safi
                    hifadhi(st.session_state.kazidata, F_KAZIDATA)
                    st.rerun()

    if not st.session_state.kazidata:
        st.info("Kazidata bado haina wasailiwa. Weka sharti (mfano 50 - 60) hapo juu na ubofye kuwaingiza.")
    else:
        df_kd = pd.DataFrame(st.session_state.kazidata)
        df_kd["Alama (%)"] = pd.to_numeric(df_kd["Alama (%)"], errors="coerce").fillna(0.0)
        df_kd = df_kd.sort_values(by=["Kada", "Alama (%)", "Jina Kamili"], ascending=[True, False, True]).reset_index(drop=True)
        st.markdown(f"**📋 Jedwali Kuu la Kazidata ({len(df_kd)} Wasailiwa):**")
        st.dataframe(df_kd, use_container_width=True, hide_index=True)
        onyesha_majedwali(df_kd, "kd")
        kd1, kd2 = st.columns(2)
        kd1.download_button("📗 Pakua Kazidata Yote (Excel)", tengeneza_excel_zote(df_kd, "KAZIDATA YA KADA"), "Kazidata_Ufaulu_Kada.xlsx", EXCEL_MIME, type="primary", use_container_width=True)
        if kd2.button("🗑️ Futa Kazidata Yote", use_container_width=True):
            st.session_state.kazidata = list()
            hifadhi(list(), F_KAZIDATA)
            st.rerun()

st.divider()

if df_sasa.empty:
    st.info(f"Bado hakuna matokeo yaliyoingizwa kwa kada ya **{kada_safi}**. Tumia fomu hapo juu kuanza.")
else:
    faulu, feli = df_sasa[df_sasa["Alama (%)"] >= pass_mark], df_sasa[df_sasa["Alama (%)"] < pass_mark]
    st.subheader(f"📊 Matokeo ya Usaili: {kada_safi} ({t_str})")
    m1, m2, m3 = st.columns(3)
    m1.metric("Jumla ya Wasailiwa", len(df_sasa))
    m2.metric("Waliofaulu (✅)", len(faulu))
    m3.metric("Waliofeli (❌)", len(feli))

    tf = st.text_input("🔍 Tafuta Msailiwa:", placeholder="Mfano: JUMA au PSRS/2026/001...")
    df_o = df_sasa[df_sasa["Jina Kamili"].str.contains(tf, case=False, regex=False, na=False) | df_sasa["Namba"].str.contains(tf, case=False, regex=False, na=False)] if tf else df_sasa
    w1, w2, w3 = st.tabs([f"📋 Orodha Kuu ({len(df_o)})", f"✅ Waliofaulu ({len(faulu)})", f"❌ Waliofeli ({len(feli)})"])
    with w1:
        st.dataframe(df_o, use_container_width=True, hide_index=True)
    with w2:
        st.dataframe(faulu, use_container_width=True, hide_index=True)
    with w3:
        st.dataframe(feli, use_container_width=True, hide_index=True)

