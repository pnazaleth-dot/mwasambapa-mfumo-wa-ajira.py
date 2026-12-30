import streamlit as st
import pandas as pd
import os, io
from datetime import date

st.set_page_config(page_title="Mfumo wa Matokeo ya Usaili", page_icon="📋", layout="centered")

st.markdown("""
<style>
.block-container {
    border: 6px solid #0047AB;
    border-radius: 16px;
    padding: 2rem 1.8rem !important;
    margin-top: 1.5rem;
    margin-bottom: 1.5rem;
    background-color: #FFFFFF;
    box-shadow: 0 6px 20px rgba(0, 71, 171, 0.18);
}
.kichwa-bluu { color: #0047AB; font-size: 2rem; font-weight: 800; margin-bottom: 0px; line-height: 1.2; }
.maelezo-bluu { color: #1E56A0; font-size: 0.95rem; font-weight: 600; margin-top: 4px; margin-bottom: 18px; }
</style>
""", unsafe_allow_html=True)

F_DATA, F_HIFADHI = "matokeo_usaili.csv", "kumbukumbu_zote.csv"
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

def pakia(f):
    if os.path.exists(f) and os.path.getsize(f) > 0:
        try: return pd.read_csv(f).to_dict("records")
        except Exception: pass
    return list()

def hifadhi(d, f):
    try:
        if len(d) > 0: pd.DataFrame(d).to_csv(f, index=False)
        elif os.path.exists(f): os.remove(f)
    except Exception: pass

def tengeneza_excel_kada(df_w, df_f, kichwa_ripoti):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        pd.DataFrame([[kichwa_ripoti]]).to_excel(w, index=False, header=False, sheet_name="Waliofaulu", startrow=0)
        df_f.to_excel(w, index=False, sheet_name="Waliofaulu", startrow=2)
        pd.DataFrame([[kichwa_ripoti]]).to_excel(w, index=False, header=False, sheet_name="Matokeo Yote", startrow=0)
        df_w.to_excel(w, index=False, sheet_name="Matokeo Yote", startrow=2)
    return out.getvalue()

def tengeneza_excel_kumbukumbu_zote(df_k):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df_k.to_excel(w, index=False, sheet_name="Jumla_Zote")
        if "Kada" in df_k.columns:
            used = {"Jumla_Zote"}
            for idx, (k_jina, k_df) in enumerate(df_k.groupby("Kada"), start=1):
                base = "".join(c for c in str(k_jina) if c.isalnum() or c == " ").strip()[:24] or f"Kada_{idx}"
                s_name = base if base not in used else f"{base[:20]}_{idx}"
                used.add(s_name)
                pd.DataFrame([[f"MATOKEO YA KADA: {k_jina}"]]).to_excel(w, index=False, header=False, sheet_name=s_name, startrow=0)
                k_df.to_excel(w, index=False, sheet_name=s_name, startrow=2)
    return out.getvalue()

def tengeneza_template():
    out = io.BytesIO()
    df_t = pd.DataFrame({"Namba": ["PSRS/2026/001"], "Jina Kamili": ["JUMA BAKARI JUMA"], "Jinsia": ["ME"], "Alama (%)": [78.5]})
    with pd.ExcelWriter(out, engine="openpyxl") as w: df_t.to_excel(w, index=False, sheet_name="Kiolezo")
    return out.getvalue()

if "wasailiwa" not in st.session_state: st.session_state.wasailiwa = pakia(F_DATA)
if "kumbukumbu" not in st.session_state: st.session_state.kumbukumbu = pakia(F_HIFADHI)
if "u_key" not in st.session_state: st.session_state.u_key = 0
if "ujumbe_mpya" not in st.session_state: st.session_state.ujumbe_mpya = ""

st.markdown('<div class="kichwa-bluu">📋 Mfumo wa Kupanga Matokeo ya Usaili</div>', unsafe_allow_html=True)
st.markdown('<div class="maelezo-bluu">✨ Paul MWASAMBAPA designer | Mfumo wa Kuchakata Matokeo (Ajira Portal)</div>', unsafe_allow_html=True)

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
            st.session_state.ujumbe_mpya = f"🗑️ Kada ya **{chaguo_kada}** imeondolewa kikamilifu!"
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
    if "Tarehe" not in df_sasa.columns: df_sasa["Tarehe"] = t_str
    df_sasa["Kada"] = kada_safi
    df_sasa["Alama (%)"] = pd.to_numeric(df_sasa["Alama (%)"], errors="coerce").fillna(0.0)
    df_sasa = df_sasa.sort_values(by=["Alama (%)", "Jina Kamili"], ascending=[False, True]).reset_index(drop=True)
    df_sasa.insert(0, "Nafasi", df_sasa["Alama (%)"].rank(ascending=False, method="min").astype(int))
    df_sasa["Hali"] = df_sasa["Alama (%)"].apply(lambda x: "AMEFAULU" if x >= pass_mark else "AMEFELI")

t1, t2, t3 = st.tabs(["✍️ Ingiza Msailiwa Mmoja", "📤 Pakia Faili (Excel / CSV)", "🗄️ Kumbukumbu (Kila Kada)"])

with t1:
    if st.session_state.ujumbe_mpya:
        st.success(st.session_state.ujumbe_mpya)
        st.session_state.ujumbe_mpya = ""
    with st.form("fomu_usaili", clear_on_submit=True):
        st.caption(f"Jaza taarifa za msailiwa mmoja wa kada ya **{kada_safi}** kisha ubofye kuhifadhi.")
        a1, a2 = st.columns(2)
        namba = a1.text_input("Namba ya Usaili (Index/PSRS No):", placeholder="Mfano: PSRS/2026/001")
        jina = a2.text_input("Jina Kamili la Msailiwa:", placeholder="Mfano: JUMA BAKARI JUMA")
        a3, a4 = st.columns(2)
        jinsia = a3.selectbox("Jinsia:", ["ME", "KE"])
        alama = a4.number_input("Alama Aliyopata (%):", 0.0, 100.0, 50.0, 0.5)
        if st.form_submit_button("➕ Hifadhi Matokeo", type="primary", use_container_width=True):
            n_s, j_s = namba.strip().upper(), jina.strip().upper()
            if n_s and j_s:
                if n_s in {m["Namba"] for m in wasailiwa_kada}:
                    st.error(f"⚠️ Namba ya usaili **{n_s}** tayari imeshasajiliwa!")
                else:
                    st.session_state.wasailiwa.append({"Namba": n_s, "Jina Kamili": j_s, "Jinsia": jinsia, "Kada": kada_safi, "Tarehe": t_str, "Alama (%)": float(alama)})
                    hifadhi(st.session_state.wasailiwa, F_DATA)
                    st.session_state.ujumbe_mpya = f"✅ **{j_s}** ({n_s}) ameingizwa kikamilifu kwenye jedwali la **{kada_safi}**!"
                    st.rerun()
            else:
                st.warning("⚠️ Tafadhali jaza Namba na Jina la msailiwa.")
    if not df_sasa.empty:
        st.markdown(f"**📋 Jedwali la Wasailiwa Walioingizwa ({kada_safi} - {len(df_sasa)}):**")
        st.dataframe(df_sasa, use_container_width=True, hide_index=True)

with t2:
    b1, b2 = st.columns([2.5, 1.5])
    b1.info(f"Pakia faili la **Excel (.xlsx)** au **CSV (.csv)** lenye safu: **Namba**, **Jina Kamili**, **Jinsia**, **Alama (%)** (Kada: **{kada_safi}**)")
    b2.download_button("📄 Pakua Kiolezo", tengeneza_template(), "Kiolezo_Usaili.xlsx", EXCEL_MIME, use_container_width=True)
    f_up = st.file_uploader("Chagua faili:", type=["csv", "xlsx"], key=f"up_{st.session_state.u_key}")
    if f_up is not None:
        try:
            df_u = pd.read_csv(f_up) if f_up.name.endswith(".csv") else pd.read_excel(f_up)
            df_u.columns = df_u.columns.str.strip()
            if {"Namba", "Jina Kamili", "Alama (%)"}.issubset(df_u.columns):
                df_u["Jinsia"] = "-" if "Jinsia" not in df_u.columns else df_u["Jinsia"].fillna("-").astype(str).str.strip().str.upper()
                df_u = df_u.dropna(subset=["Namba", "Jina Kamili"]).drop_duplicates(subset=["Namba"])
                df_u["Namba"] = df_u["Namba"].astype(str).str.strip().str.upper()
                df_u["Jina Kamili"] = df_u["Jina Kamili"].astype(str).str.strip().str.upper()
                df_u["Alama (%)"] = pd.to_numeric(df_u["Alama (%)"].astype(str).str.replace("%", "", regex=False).str.strip(), errors="coerce").fillna(0.0).clip(0.0, 100.0)
                if "Tarehe" not in df_u.columns: df_u["Tarehe"] = t_str
                df_u["Kada"] = kada_safi
                wapya = df_u[~df_u["Namba"].isin({m["Namba"] for m in wasailiwa_kada})]
                if not wapya.empty:
                    st.session_state.wasailiwa.extend(wapya[["Namba", "Jina Kamili", "Jinsia", "Kada", "Tarehe", "Alama (%)"]].to_dict("records"))
                    hifadhi(st.session_state.wasailiwa, F_DATA)
                    st.session_state.u_key += 1
                    st.rerun()
                else:
                    st.warning("⚠️ Hakuna wasailiwa wapya; namba zote kwenye faili tayari zipo kwenye mfumo.")
            else:
                st.error("⚠️ Faili halina safu sahihi (Lazima liwe na: Namba, Jina Kamili, Alama (%)).")
        except Exception as e:
            st.error(f"Hitilafu ya kusoma faili: {e}")

with t3:
    st.subheader("🗄️ Kumbukumbu (Fremu ya Bluu na Zambarau Kila Kada)")
    if not st.session_state.kumbukumbu:
        st.info("Bado hakuna taarifa zilizohifadhiwa. Ukimaliza kuingiza matokeo ya kada, bofya 'Hifadhi Kwenye Kumbukumbu'.")
    else:
        df_k = pd.DataFrame(st.session_state.kumbukumbu)
