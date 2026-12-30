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
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

def pakia(faili):
    if os.path.exists(faili) and os.path.getsize(faili) > 0:
        try:
            df = pd.read_csv(faili)
            if not df.empty:
                return df.to_dict("records")
        except Exception:
            pass
    return []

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
    output = io.BytesIO()
    df_t = pd.DataFrame({
        "Namba": ["PSRS/2026/001", "PSRS/2026/002"],
        "Jina Kamili": ["JUMA BAKARI JUMA", "NEEMA JOHN PETER"],
        "Jinsia": ["ME", "KE"],
        "Alama (%)": [78.5, 45.0]
    })
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_t.to_excel(writer, index=False, sheet_name="Kiolezo")
    return output.getvalue()

if "wasailiwa" not in st.session_state:
    st.session_state.wasailiwa = pakia(F_DATA)
if "kumbukumbu" not in st.session_state:
    st.session_state.kumbukumbu = pakia(F_HIFADHI)
if "u_key" not in st.session_state:
    st.session_state.u_key = 0

st.title("📋 Mfumo wa Kupanga Matokeo ya Usaili")
st.caption("✨ Paul MWASAMBAPA designer | Mfumo wa Kuchakata Matokeo (Ajira Portal)")

with st.container(border=True):
    c1, c2, c3 = st.columns([2, 1.5, 1.5])
    kada = c1.text_input("Jina la Kada / Nafasi:", value="Afisa TEHAMA II")
    tarehe_u = c2.date_input("Tarehe ya Usaili:", value=date.today())
    pass_mark = c3.number_input("Pass Mark (%):", min_value=1.0, max_value=100.0, value=50.0, step=1.0)
    t_str = tarehe_u.strftime("%d/%m/%Y")

t1, t2, t3 = st.tabs(["✍️ Ingiza Msailiwa", "📤 Pakia Faili", "🗄️ Kumbukumbu Zilizohifadhiwa"])

with t1:
    with st.form("fomu_usaili", clear_on_submit=True):
        a1, a2 = st.columns(2)
        namba = a1.text_input("Namba ya Usaili (Index/PSRS No):")
        jina = a2.text_input("Jina Kamili la Msailiwa:")
        a3, a4 = st.columns(2)
        jinsia = a3.selectbox("Jinsia:", ["ME", "KE"])
        alama = a4.number_input("Alama (%):", min_value=0.0, max_value=100.0, value=50.0, step=0.5)
        
        if st.form_submit_button("➕ Hifadhi Matokeo", type="primary", use_container_width=True):
            n_s = namba.strip().upper()
            j_s = jina.strip().upper()
            if n_s and j_s:
                if n_s in {m["Namba"] for m in st.session_state.wasailiwa}:
                    st.error(f"⚠️ Namba **{n_s}** tayari ipo kwenye orodha!")
                else:
                    st.session_state.wasailiwa.append({
                        "Namba": n_s,
                        "Jina Kamili": j_s,
                        "Jinsia": jinsia,
                        "Alama (%)": float(alama),
                        "Tarehe": t_str
                    })
                    hifadhi(st.session_state.wasailiwa, F_DATA)
                    st.rerun()
            else:
                st.warning("⚠️ Tafadhali jaza Namba na Jina la msailiwa.")

with t2:
    b1, b2 = st.columns([3, 1])
    b1.info("Safu zinazohitajika: **Namba**, **Jina Kamili**, **Jinsia**, **Alama (%)**")
    b2.download_button(
        label="📄 Kiolezo",
        data=tengeneza_template(),
        file_name="Kiolezo_Usaili.xlsx",
        mime=EXCEL_MIME,
        use_container_width=True
    )
    f_up = st.file_uploader("Chagua faili la Excel au CSV:", type=["csv", "xlsx"], key=f"up_{st.session_state.u_key}")
    if f_up is not None:
        try:
            df_u = pd.read_csv(f_up) if f_up.name.endswith(".csv") else pd.read_excel(f_up)
            df_u.columns = df_u.columns.str.strip()
            if {"Namba", "Jina Kamili", "Alama (%)"}.issubset(df_u.columns):
                if "Jinsia" not in df_u.columns:
                    df_u["Jinsia"] = "-"
                else:
                    df_u["Jinsia"] = df_u["Jinsia"].fillna("-").astype(str).str.strip().str.upper()
                
                df_u = df_u.dropna(subset=["Namba", "Jina Kamili"]).drop_duplicates(subset=["Namba"])
                df_u["Namba"] = df_u["Namba"].astype(str).str.strip().str.upper()
                df_u["Jina Kamili"] = df_u["Jina Kamili"].astype(str).str.strip().str.upper()
                df_u["Alama (%)"] = pd.to_numeric(
                    df_u["Alama (%)"].astype(str).str.replace("%", "", regex=False).str.strip(),
                    errors="coerce"
                ).fillna(0.0).clip(0.0, 100.0)
                
                if "Tarehe" not in df_u.columns:
                    df_u["Tarehe"] = t_str
                
                zilizopo = {m["Namba"] for m in st.session_state.wasailiwa}
                wapya = df_u[~df_u["Namba"].isin(zilizopo)]
                if not wapya.empty:
                    st.session_state.wasailiwa.extend(
                        wapya[["Namba", "Jina Kamili", "Jinsia", "Alama (%)", "Tarehe"]].to_dict("records")
                    )
                    hifadhi(st.session_state.wasailiwa, F_DATA)
                    st.session_state.u_key += 1
                    st.rerun()
                else:
                    st.warning("⚠️ Hakuna wasailiwa wapya; namba zote tayari zipo.")
            else:
                st.error("⚠️ Faili halina safu sahihi (Namba, Jina Kamili, Alama (%)).")
        except Exception as e:
            st.error(f"Hitilafu ya kusoma faili: {e}")

with t3:
    if not st.session_state.kumbukumbu:
        st.info("Bado hakuna kumbukumbu zilizohifadhiwa. Tumia kitufe cha 'Hifadhi Kwenye Kumbukumbu' hapo chini.")
    else:
        df_k = pd.DataFrame(st.session_state.kumbukumbu)
        tk = st.text_input("🔍 Tafuta Kumbukumbu (Jina, Namba, Kada au Tarehe):", placeholder="Andika hapa...")
        if tk:
            mask = df_k.apply(lambda r: r.astype(str).str.contains(tk, case=False, regex=False, na=False).any(), axis=1)
            df_ko = df_k[mask]
        else:
            df_ko = df_k
            
        st.dataframe(df_ko, use_container_width=True, hide_index=True)
        k1, k2 = st.columns(2)
        k1.download_button(
            label="💾 Pakua Hifadhi (CSV)",
            data=df_k.to_csv(index=False).encode("utf-8"),
            file_name="Hifadhi_Usaili.csv",
            mime="text/csv",
            use_container_width=True
        )
        if k2.button("🗑️ Futa Kumbukumbu", use_container_width=True):
            st.session_state.kumbukumbu = []
            hifadhi([], F_HIFADHI)
            st.rerun()

st.divider()

if not st.session_state.wasailiwa:
    st.info("Bado hakuna matokeo mapya yaliyoingizwa. Tumia fomu hapo juu kuanza.")
else:
    df = pd.DataFrame(st.session_state.wasailiwa)
    if "Tarehe" not in df.columns:
        df["Tarehe"] = t_str
    df["Alama (%)"] = pd.to_numeric(df["Alama (%)"], errors="coerce").fillna(0.0)
    df = df.sort_values(by=["Alama (%)", "Jina Kamili"], ascending=[False, True]).reset_index(drop=True)
    df.insert(0, "Nafasi", df["Alama (%)"].rank(ascending=False, method="min").astype(int))
    df["Hali"] = df["Alama (%)"].apply(lambda x: "AMEFAULU" if x >= pass_mark else "AMEFELI")
    
    faulu = df[df["Alama (%)"] >= pass_mark]
    feli = df[df["Alama (%)"] < pass_mark]

    st.subheader(f"📊 Matokeo: {kada} ({t_str})")
    m1, m2, m3 = st.columns(3)
    m1.metric("Jumla", len(df))
    m2.metric("Waliofaulu ✅", len(faulu))
    m3.metric("Waliofeli ❌", len(feli))

    tf = st.text_input("🔍 Tafuta msailiwa:", placeholder="Andika jina au namba...")
    if tf:
        df_o = df[
            df["Jina Kamili"].str.contains(tf, case=False, regex=False, na=False) |
            df["Namba"].str.contains(tf, case=False, regex=False, na=False)
        ]
    else:
        df_o = df

    w1, w2, w3 = st.tabs([
        f"📋 Wote ({len(df_o)})",
        f"✅ Waliofaulu ({len(faulu)})",
        f"❌ Waliofeli ({len(feli)})"
    ])
    with w1:
        st.dataframe(df_o, use_container_width=True, hide_index=True)
    with w2:
        st.dataframe(faulu, use_container_width=True, hide_index=True)
    with w3:
        st.dataframe(feli, use_container_width=True, hide_index=True)

    with st.expander("✏️ Futa Msailiwa Mmoja"):
        ch = st.selectbox("Chagua msailiwa:", df["Namba"] + " - " + df["Jina Kamili"])
        if st.button("Futa Huyu"):
            nf = ch.split(" - ")[0]
            st.session_state.wasailiwa = [m for m in st.session_state.wasailiwa if m["Namba"] != nf]
            hifadhi(st.session_state.wasailiwa, F_DATA)
            st.rerun()

    st.subheader("📥 Hifadhi & Pakua")
    r1, r2 = st.columns(2)
    if r1.button("🗄️ Hifadhi Kwenye Kumbukumbu", use_container_width=True):
        df_hm = df.copy()
        df_hm["Kada"] = kada.strip().upper()
