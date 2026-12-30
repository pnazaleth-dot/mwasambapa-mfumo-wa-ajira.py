import streamlit as st
import pandas as pd
import os
import io

st.set_page_config(page_title="Mfumo wa Matokeo ya Usaili", page_icon="📋", layout="centered")

F_DATA = "matokeo_usaili.csv"

def pakia():
    if os.path.exists(F_DATA) and os.path.getsize(F_DATA) > 0:
        try:
            df = pd.read_csv(F_DATA)
            if not df.empty:
                return df.to_dict("records")
        except Exception:
            pass
    return []

def hifadhi(data):
    if len(data) > 0:
        pd.DataFrame(data).to_csv(F_DATA, index=False)
    elif os.path.exists(F_DATA):
        os.remove(F_DATA)

def tengeneza_excel(df_wote, df_faulu, kada):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_faulu.to_excel(writer, index=False, sheet_name="Waliofaulu")
        df_wote.to_excel(writer, index=False, sheet_name="Matokeo Yote")
    return output.getvalue()

if "wasailiwa" not in st.session_state:
    st.session_state.wasailiwa = pakia()

st.title("📋 Mfumo wa Kupanga Matokeo ya Usaili")
st.caption("✨ Paul MWASAMBAPA designer | Mfumo wa Kuchakata Matokeo (Ajira Portal)")

# 1. Mipangilio ya Alama ya Ufaulu (Pass Mark)
with st.container(border=True):
    col_p1, col_p2 = st.columns(2)
    kada = col_p1.text_input("Jina la Kada / Nafasi:", value="Afisa TEHAMA II")
    pass_mark = col_p2.number_input("Alama ya Ufaulu (Pass Mark %):", min_value=1.0, max_value=100.0, value=50.0, step=1.0)

# 2. Sehemu ya Kuingiza Msailiwa Mmoja au Kupakia Faili
tab1, tab2 = st.tabs(["✍️ Ingiza Msailiwa Mmoja", "📤 Pakia Faili (Excel / CSV)"])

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
                # Kagua kama namba ya usaili tayari ipo
                namba_zilizopo = [m["Namba"] for m in st.session_state.wasailiwa]
                if namba_safi in namba_zilizopo:
                    st.error(f"⚠️ Namba ya usaili **{namba_safi}** tayari imeshasajiliwa!")
                else:
                    st.session_state.wasailiwa.append({
                        "Namba": namba_safi,
                        "Jina Kamili": jina_safi,
                        "Jinsia": jinsia,
                        "Alama (%)": float(alama)
                    })
                    hifadhi(st.session_state.wasailiwa)
                    st.success(f"✅ {jina_safi} ameingizwa kikamilifu!")
                    st.rerun()
            else:
                st.warning("⚠️ Tafadhali jaza Namba na Jina la msailiwa.")

with tab2:
    st.info("Pakia faili la **Excel (.xlsx)** au **CSV (.csv)** lenye vichwa vya safu: **Namba**, **Jina Kamili**, **Jinsia**, **Alama (%)**")
    faili_pakia = st.file_uploader("Chagua faili:", type=["csv", "xlsx"])
    if faili_pakia is not None:
        try:
            if faili_pakia.name.endswith(".csv"):
                df_up = pd.read_csv(faili_pakia)
            else:
                df_up = pd.read_excel(faili_pakia)
                
            if {"Namba", "Jina Kamili", "Alama (%)"}.issubset(df_up.columns):
                if "Jinsia" not in df_up.columns:
                    df_up["Jinsia"] = "-"
                
                df_up["Namba"] = df_up["Namba"].astype(str).str.strip().str.upper()
                df_up["Jina Kamili"] = df_up["Jina Kamili"].astype(str).str.strip().str.upper()
                
                namba_zilizopo = {m["Namba"] for m in st.session_state.wasailiwa}
                wapya = df_up[~df_up["Namba"].isin(namba_zilizopo)]
                
                if not wapya.empty:
                    st.session_state.wasailiwa.extend(wapya[["Namba", "Jina Kamili", "Jinsia", "Alama (%)"]].to_dict("records"))
                    hifadhi(st.session_state.wasailiwa)
                    st.success(f"✅ Wasailiwa wapya {len(wapya)} wamepakiwa kikamilifu!")
                    st.rerun()
                else:
                    st.warning("⚠️ Hakuna wasailiwa wapya; namba zote kwenye faili tayari zipo kwenye mfumo.")
            else:
                st.error("⚠️ Faili halina safu sahihi (Lazima liwe na: Namba, Jina Kamili, Alama (%)).")
        except Exception as e:
            st.error(f"Hitilafu ya kusoma faili: {e}")

st.divider()

# 3. Uchakataji na Upangaji wa Matokeo
if not st.session_state.wasailiwa:
    st.info("Bado hakuna matokeo yaliyoingizwa. Tumia fomu hapo juu kuanza.")
else:
    df = pd.DataFrame(st.session_state.wasailiwa)
    df["Alama (%)"] = pd.to_numeric(df["Alama (%)"], errors="coerce").fillna(0.0)
    
    # Panga kuanzia alama ya juu kwenda chini (Ranking inayozingatia wanaolingana alama)
    df = df.sort_values(by=["Alama (%)", "Jina Kamili"], ascending=[False, True]).reset_index(drop=True)
    df.insert(0, "Nafasi", df["Alama (%)"].rank(ascending=False, method="min").astype(int))
    df["Hali"] = df["Alama (%)"].apply(lambda x: "AMEFAULU" if x >= pass_mark else "AMEFELI")

    waliofaulu = df[df["Alama (%)"] >= pass_mark]
    waliofeli = df[df["Alama (%)"] < pass_mark]

    # Muhtasari wa Takwimu
    st.subheader(f"📊 Matokeo ya Usaili: {kada}")
    m1, m2, m3 = st.columns(3)
    m1.metric("Jumla ya Wasailiwa", len(df))
    m2.metric("Waliofaulu (✅)", len(waliofaulu))
    m3.metric("Waliofeli (❌)", len(waliofeli))

    # Vichupo vya kuangalia matokeo
    t_wote, t_faulu, t_feli = st.tabs([
        f"📋 Orodha Kuu ({len(df)})", 
        f"✅ Waliofaulu ({len(waliofaulu)})", 
        f"❌ Waliofeli ({len(waliofeli)})"
    ])

    with t_wote:
        st.dataframe(df, use_container_width=True, hide_index=True)
    with t_faulu:
        st.dataframe(waliofaulu, use_container_width=True, hide_index=True)
    with t_feli:
        st.dataframe(waliofeli, use_container_width=True, hide_index=True)

    # Sehemu ya Kufuta Msailiwa Mmoja aliyekosewa
    with st.expander("✏️ Futa Msailiwa Mmoja (Endapo umekosea)"):
        chaguo_futa = st.selectbox("Chagua msailiwa wa kufuta:", df["Namba"] + " - " + df["Jina Kamili"])
        if st.button("Futa Huyu Tu"):
            namba_ya_kufuta = chaguo_futa.split(" - ")[0]
            st.session_state.wasailiwa = [m for m in st.session_state.wasailiwa if m["Namba"] != namba_ya_kufuta]
            hifadhi(st.session_state.wasailiwa)
            st.rerun()

    # Vitufe vya Kupakua Excel na Kufuta Orodha Yote
    st.subheader("📥 Pakua Ripoti")
    jina_faili_safi = kada.strip().replace(" ", "_")
    excel_data = tengeneza_excel(df, waliofaulu, kada)
    
    st.download_button(
        label="📗 Pakua Matokeo Kwenye Excel (.xlsx)",
        data=excel_data,
        file_name=f"Matokeo_Usaili_{jina_faili_safi}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary"
    )

    if st.button("🗑️ Futa Orodha Yote Kuanza Upya", use_container_width=True):
        st.session_state.wasailiwa = []
        hifadhi([])
        st.rerun()
