import streamlit as st
import pandas as pd
import os
import io
from datetime import date

st.set_page_config(page_title="Mfumo wa Matokeo ya Usaili", page_icon="📋", layout="centered")

st.markdown("""
    <style>
    .stApp {
        border: 8px solid #0047AB;
        border-radius: 15px;
        margin: 10px;
        box-shadow: 0 4px 15px rgba(0, 71, 171, 0.25);
    }
    </style>
""", unsafe_allow_html=True)

F_DATA = "matokeo_usaili.csv"
F_HIFADHI = "kumbukumbu_zote.csv"

def pakia(faili):
    if os.path.exists(faili) and os.path.getsize(faili) > 0:
        try:
            df = pd.read_csv(faili)
            if not df.empty:
                return df.to_dict("records")
        except Exception:
            pass
    return list()

def hifadhi(data, faili):
    try:
        if len(data) > 0:
            pd.DataFrame(data).to_csv(faili, index=False)
        elif os.path.exists(faili):
            os.remove(faili)
    except Exception:
        pass

def tengeneza_excel(df_wote, df_faulu, kada, tarehe_str):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        kichwa = f"MATOKEO YA USAILI - {kada.upper()} | TAREHE: {tarehe_str}"
        pd.DataFrame([[kichwa]]).to_excel(writer, index=False, header=False, sheet_name="Waliofaulu", startrow=0)
        df_faulu.to_excel(writer, index=False, sheet_name="Waliofaulu", startrow=2)
        pd.DataFrame([[kichwa]]).to_excel(writer, index=False, header=False, sheet_name="Matokeo Yote", startrow=0)
        df_wote.to_excel(writer, index=False, sheet_name="Matokeo Yote", startrow=2)
    return output.getvalue()

def tengeneza_template():
    df_temp = pd.DataFrame({
        "Namba": ["PSRS/2026/001", "PSRS/2026/002"],
        "Jina Kamili": ["JUMA BAKARI JUMA", "NEEMA JOHN PETER"],
        "Jinsia": ["ME", "KE"],
        "Alama (%)": [78.5, 45.0]
    })
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_temp.to_excel(writer, index=False, sheet_name="Kiolezo")
    return output.getvalue()

if "wasailiwa" not in st.session_state:
    st.session_state.wasailiwa = pakia(F_DATA)
if "kumbukumbu" not in st.session_state:
    st.session_state.kumbukumbu = pakia(F_HIFADHI)
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

st.title("📋 Mfumo wa Kupanga Matokeo ya Usaili")
st.caption("✨ Paul MWASAMBAPA designer | Mfumo wa Kuchakata Matokeo (Ajira Portal)")

with st.container(border=True):
    col_p1, col_p2, col_p3 = st.columns([2, 1.5, 1.5])
    kada = col_p1.text_input("Jina la Kada / Nafasi:", value="Afisa TEHAMA II")
    tarehe_usaili = col_p2.date_input("Tarehe ya Usaili:", value=date.today())
    pass_mark = col_p3.number_input("Pass Mark (%):", min_value=1.0, max_value=100.0, value=50.0, step=1.0)
    tarehe_str = tarehe_usaili.strftime("%d/%m/%Y")

tab1, tab2, tab3 = st.tabs(["✍️ Ingiza Msailiwa", "📤 Pakia Faili (Excel/CSV)", "🗄️ Kumbukumbu Zilizohifadhiwa"])

with tab1:
    with st.form("fomu_usaili", clear_on_submit=True):
        c1, c2 = st.columns(2)
        namba = c1.text_input("Namba ya Usaili (Index/PSRS No):")
        jina = c2.text_input("Jina Kamili la Msailiwa:")
        c3, c4 = st.columns(2)
        jinsia = c3.selectbox("Jinsia:", ["ME", "KE"])
        alama = c4.number_input("Alama Aliyopata (%):", min_value=0.0, max_value=100.0, value=50.0, step=0.5)
        
        if st.form_submit_button("➕ Hifadhi Matokeo", type="primary", use_container_width=True):
            namba_safi = namba.strip().upper()
            jina_safi = jina.strip().upper()
            if namba_safi and jina_safi:
                namba_zilizopo = {m["Namba"] for m in st.session_state.wasailiwa}
                if namba_safi in namba_zilizopo:
                    st.error(f"⚠️ Namba ya usaili **{namba_safi}** tayari imeshasajiliwa!")
                else:
                    st.session_state.wasailiwa.append({"Namba": namba_safi, "Jina Kamili": jina_safi, "Jinsia": jinsia, "Alama (%)": float(alama), "Tarehe": tarehe_str})
                    hifadhi(st.session_state.wasailiwa, F_DATA)
                    st.toast(f"✅ {jina_safi} ameingizwa kikamilifu!")
                    st.rerun()
            else:
                st.warning("⚠️ Tafadhali jaza Namba na Jina la msailiwa.")

with tab2:
    col_info, col_temp = st.columns([3, 1])
    col_info.info("Pakia faili lenye safu: **Namba**, **Jina Kamili**, **Jinsia**, **Alama (%)**")
    col_temp.download_button(label="📄 Kiolezo", data=tengeneza_template(), file_name="Kiolezo_Usaili.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    faili_pakia = st.file_uploader("Chagua faili la Excel au CSV:", type=["csv", "xlsx"], key=f"uploader_{st.session_state.uploader_key}")
    if faili_pakia is not None:
        try:
            df_up = pd.read_csv(faili_pakia) if faili_pakia.name.endswith(".csv") else pd.read_excel(faili_pakia)
            df_up.columns = df_up.columns.str.strip()
            if {"Namba", "Jina Kamili", "Alama (%)"}.issubset(df_up.columns):
                df_up["Jinsia"] = "-" if "Jinsia" not in df_up.columns else df_up["Jinsia"].fillna("-").astype(str).str.strip().str.upper()
                df_up = df_up.dropna(subset=["Namba", "Jina Kamili"])
                df_up["Namba"] = df_up["Namba"].astype(str).str.strip().str.upper()
                df_up["Jina Kamili"] = df_up["Jina Kamili"].astype(str).str.strip().str.upper()
                df_up["Alama (%)"] = pd.to_numeric(df_up["Alama (%)"].astype(str).str.replace("%", "", regex=False).str.strip(), errors="coerce").fillna(0.0).clip(0.0, 100.0)
                if "Tarehe" not in df_up.columns:
                    df_up["Tarehe"] = tarehe_str
                df_up = df_up.drop_duplicates(subset=["Namba"], keep="first")
                namba_zilizopo = {m["Namba"] for m in st.session_state.wasailiwa}
                wapya = df_up[~df_up["Namba"].isin(namba_zilizopo)]
                if not wapya.empty:
                    st.session_state.wasailiwa.extend(wapya[["Namba", "Jina Kamili", "Jinsia", "Alama (%)", "Tarehe"]].to_dict("records"))
                    hifadhi(st.session_state.wasailiwa, F_DATA)
                    st.session_state.uploader_key += 1
                    st.toast(f"✅ Wasailiwa wapya {len(wapya)} wamepakiwa!")
                    st.rerun()
                else:
                    st.warning("⚠️ Hakuna wasailiwa wapya; namba zote tayari zipo.")
            else:
                st.error("⚠️ Faili halina safu sahihi (Namba, Jina Kamili, Alama (%)).")
        except Exception as e:
            st.error(f"Hitilafu ya kusoma faili: {e}")

with tab3:
    st.subheader("🗄️ Hifadhi ya Majina na Tarehe za Usaili")
    if not st.session_state.kumbukumbu:
        st.info("Bado hakuna kumbukumbu zilizohifadhiwa. Ukimaliza kuingiza matokeo hapo chini, bofya kitufe cha **Hifadhi Kwenye Kumbukumbu**.")
    else:
        df_kumb = pd.DataFrame(st.session_state.kumbukumbu)
        tafuta_kumb = st.text_input("🔍 Tafuta kwenye kumbukumbu (Jina, Namba, Kada au Tarehe):", placeholder="Mfano: 30/12/2026 au JUMA...")
        if tafuta_kumb:
            mask = df_kumb.apply(lambda row: row.astype(str).str.contains(tafuta_kumb.upper(), case=False).any(), axis=1)
            df_kumb_onyesha = df_kumb[mask]
        else:
            df_kumb_onyesha = df_kumb

        st.dataframe(df_kumb_onyesha, use_container_width=True, hide_index=True)

        c_k1, c_k2 = st.columns(2)
        csv_backup = df_kumb.to_csv(index=False).encode("utf-8")
        c_k1.download_button(label="💾 Pakua Hifadhi Yote (CSV)", data=csv_backup, file_name="Hifadhi_Kumbukumbu_Usaili.csv", mime="text/csv", use_container_width=True)
        if c_k2.button("🗑️ Futa Kumbukumbu Zote", use_container_width=True):
            st.session_state.kumbukumbu = list()
            hifadhi(list(), F_HIFADHI)
            st.rerun()

st.divider()

if not st.session_state.wasailiwa:
    st.info("Bado hakuna matokeo mapya yaliyoingizwa. Tumia fomu hapo juu kuanza.")
else:
    try:
        df = pd.DataFrame(st.session_state.wasailiwa)
        if "Tarehe" not in df.columns:
            df["Tarehe"] = tarehe_str
        df["Alama (%)"] = pd.to_numeric(df["Alama (%)"], errors="coerce").fillna(0.0)
        df = df.sort_values(by=["Alama (%)", "Jina Kamili"], ascending=[False, True]).reset_index(drop=True)
        df.insert(0, "Nafasi", df["Alama (%)"].rank(ascending=False, method="min").astype(int))
        df["Hali"] = df["Alama (%)"].apply(lambda x: "AMEFAULU" if x >= pass_mark else "AMEFELI")

        waliofaulu = df[df["Alama (%)"] >= pass_mark]
        waliofeli = df[df["Alama (%)"] < pass_mark]

        st.subheader(f"📊 Matokeo: {kada} ({tarehe_str})")
        m1, m2, m3 = st.columns(3)
        m1.metric("Jumla ya Wasailiwa", len(df))
        m2.metric("Waliofaulu (✅)", len(waliofaulu))
        m3.metric("Waliofeli (❌)", len(waliofeli))

        tafuta = st.text_input("🔍 Tafuta msailiwa kwa Jina au Namba:", placeholder="Andika hapa kutafuta...")
        df_onyesha = df[df["Jina Kamili"].str.contains(tafuta.upper(), na=False) | df["Namba"].str.contains(tafuta.upper(), na=False)] if tafuta else df

        t_wote, t_faulu, t_feli = st.tabs([f"📋 Orodha Kuu ({len(df_onyesha)})", f"✅ Waliofaulu ({len(waliofaulu)})", f"❌ Waliofeli ({len(waliofeli)})"])
        with t_wote:
            st.dataframe(df_onyesha, use_container_width=True, hide_index=True)
        with t_faulu:
            st.dataframe(waliofaulu, use_container_width=True, hide_index=True)
        with t_feli:
            st.dataframe(waliofeli, use_container_width=True, hide_index=True)

        with st.expander("✏️ Futa Msailiwa Mmoja (Endapo umekosea)"):
            chaguo_futa = st.selectbox("Chagua msailiwa wa kufuta:", df["Namba"] + " - " + df["Jina Kamili"])
            if st.button("Futa Huyu Tu"):
                namba_ya_kufuta = chaguo_futa.split(" - ")[0]
