import io
import os
import re
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(
    page_title="GAF — Tour de Contrôle Koesio",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# -------------------------------------------------------------------
# UTILITAIRES DE NETTOYAGE & CALCUL
# -------------------------------------------------------------------
REQUIRED_SHEET = "a_tableauPrefaturationFournis"


def infer_filiale_name(filename: str) -> str:
    base = os.path.splitext(filename)[0]
    cleaned = re.sub(r"artis[_\- ]*(abonnement|achat)?[_\- ]*", "", base, flags=re.I)
    cleaned = re.sub(r"_?\d{8}", "", cleaned)
    cleaned = cleaned.replace("_", " ").replace("-", " ").strip().upper()
    return cleaned if cleaned else base.upper()


def load_simulation_file(uploaded_file, exclude_divers: bool = True):
    name = uploaded_file.name
    if name.lower().endswith(".csv"):
        df = pd.read_csv(uploaded_file, sep=None, engine="python")
    else:
        xls = pd.ExcelFile(uploaded_file)
        sheet = REQUIRED_SHEET if REQUIRED_SHEET in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=sheet)

    sup_col = "Fournisseur" if "Fournisseur" in df.columns else "Nom fournisseur"
    amt_col = "Total HT" if "Total HT" in df.columns else "Montant HT"
    ssc_col = "SSC" if "SSC" in df.columns else "Code SSC"
    rfc_col = "RFC (ARTICLE)" if "RFC (ARTICLE)" in df.columns else "Libellé RFC"

    excluded_count = 0
    if exclude_divers and sup_col in df.columns:
        mask = df[sup_col].astype(str).str.contains(r"diver|autre", case=False, na=False)
        excluded_count = int(mask.sum())
        df = df[~mask].copy()

    df["Du"] = pd.to_datetime(df["Du"], errors="coerce")
    df["Total HT"] = pd.to_numeric(df[amt_col], errors="coerce").fillna(0.0)
    df["_Fournisseur"] = df[sup_col].astype(str) if sup_col in df.columns else "N/A"
    df["_SSC"] = df[ssc_col].astype(str) if ssc_col in df.columns else "N/A"
    df["_RFC"] = df[rfc_col].astype(str) if rfc_col in df.columns else "N/A"

    return df, excluded_count


def compute_metrics(df: pd.DataFrame, ref_date: pd.Timestamp, fixe_cutoff: pd.Timestamp):
    ok_cutoff = (ref_date - pd.DateOffset(months=2)).replace(day=1)
    tot_m = float(df["Total HT"].sum())
    tot_l = int(len(df))
    fourn_cnt = int(df["_Fournisseur"].nunique())
    ssc_cnt = int(df["_SSC"].nunique())
    rfc_cnt = int(df["_RFC"].nunique())

    recur = df[df["Du"] >= ref_date]
    toler = df[(df["Du"] >= ok_cutoff) & (df["Du"] < ref_date)]
    ok_all = df[df["Du"] >= ok_cutoff]
    pok_gliss = df[df["Du"] < ok_cutoff]
    pok_fixe = df[df["Du"] < fixe_cutoff]

    return {
        "tot_m": tot_m,
        "tot_l": tot_l,
        "fourn": fourn_cnt,
        "ssc": ssc_cnt,
        "rfc": rfc_cnt,
        "recur_m": float(recur["Total HT"].sum()),
        "recur_l": int(len(recur)),
        "toler_m": float(toler["Total HT"].sum()),
        "toler_l": int(len(toler)),
        "ok_m": float(ok_all["Total HT"].sum()),
        "ok_l": int(len(ok_all)),
        "ok_pct": (len(ok_all) / tot_l * 100) if tot_l else 0.0,
        "pok_gliss_m": float(pok_gliss["Total HT"].sum()),
        "pok_gliss_l": int(len(pok_gliss)),
        "pok_gliss_lpct": (len(pok_gliss) / tot_l * 100) if tot_l else 0.0,
        "pok_fixe_m": float(pok_fixe["Total HT"].sum()),
        "pok_fixe_l": int(len(pok_fixe)),
        "ok_cutoff": ok_cutoff,
        "df_pok_gliss": pok_gliss,
        "df_pok_fixe": pok_fixe,
    }


def to_excel_bytes(df_export: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_export.to_excel(writer, index=False, sheet_name="Consolidation_GAF")
    return buf.getvalue()


# -------------------------------------------------------------------
# SIDEBAR (MÊME LOGIQUE QUE GRIFF)
# -------------------------------------------------------------------
with st.sidebar:
    if os.path.exists("LOGO-HD-Court-Image+Nom.png"):
        st.image("LOGO-HD-Court-Image+Nom.png", use_container_width=True)

    st.markdown("### 📂 Chargement des simulations")
    st.caption("Téléversez vos exports Artis du mois pour générer l'analyse. Aucune donnée n'est conservée en ligne.")

    if st.button("🔄 Remise à zéro (RAZ)", use_container_width=True):
        st.session_state.clear()
        st.rerun()

    st.divider()

    uploaded_sims = st.file_uploader(
        "Simulations Abonnements Fournisseurs (.xlsx, .csv)",
        type=["xlsx", "csv"],
        accept_multiple_files=True,
        key="sims_uploader",
    )

    exclude_divers = st.checkbox("Exclure les comptes DIVERS / AUTRES", value=True)

    ref_date_input = st.date_input(
        "Date de référence de la simulation",
        value=pd.Timestamp("2026-11-01").date(),
        format="DD/MM/YYYY",
    )
    fixe_cutoff_input = st.date_input(
        "Seuil Stock Mort Historique Fixe (<)",
        value=pd.Timestamp("2026-07-01").date(),
        format="DD/MM/YYYY",
    )

    st.divider()

    st.markdown("### 📜 Historique M-1 (Tableau Maître)")
    uploaded_hist = st.file_uploader(
        "Fichier de comparaison précédent (.xlsx, .csv)",
        type=["xlsx", "csv"],
        accept_multiple_files=False,
        key="hist_uploader",
    )

# -------------------------------------------------------------------
# HEADER PRINCIPAL
# -------------------------------------------------------------------
st.title("📊 GAF — Tour de Contrôle Koesio")
st.info(
    "**GAF : Gestion Abonnement Fournisseur**\n\n"
    "Application d'analyse mensuelle et de contrôle automatisé des abonnements fournisseurs "
    "(RFC de type AF) dans les filiales Koesio."
)
st.divider()

tab_filiale, tab_groupe, tab_hist = st.tabs([
    "🏢 Vision Filiale (Rapport & Détail)",
    "🌍 Consolidation Groupe",
    "📜 Historique & Comparaison M-1",
])

if not uploaded_sims:
    with tab_filiale:
        st.subheader("📊 Bilan d'Analyse — En attente de fichier...")
        st.warning("👉 Veuillez déposer un ou plusieurs fichiers de simulation d'abonnements dans le panneau latéral.")
    with tab_groupe:
        st.warning("👉 Déposez vos fichiers dans le panneau latéral pour afficher la consolidation Groupe.")
    with tab_hist:
        st.warning("👉 Déposez vos nouvelles simulations **et** votre fichier Historique M-1 pour comparer l'évolution.")
    st.stop()

# Traitement de tous les fichiers déposés
ref_ts = pd.Timestamp(ref_date_input)
fixe_ts = pd.Timestamp(fixe_cutoff_input)

filiales_data = {}
conso_rows = []

for f in uploaded_sims:
    fname = infer_filiale_name(f.name)
    df_clean, excl = load_simulation_file(f, exclude_divers=exclude_divers)
    m = compute_metrics(df_clean, ref_ts, fixe_ts)
    filiales_data[fname] = {"df": df_clean, "metrics": m, "excluded": excl, "filename": f.name}

    conso_rows.append({
        "Filiale": fname,
        "Montant HT (€)": round(m["tot_m"], 2),
        "Lignes RFC": m["tot_l"],
        "Nb Fournisseurs": m["fourn"],
        "Nb SSC": m["ssc"],
        "Lignes OK": m["ok_l"],
        "% OK": round(m["ok_pct"], 1),
        "Stock Mort Glissant (€)": round(m["pok_gliss_m"], 2),
        "Stock Mort Glissant (L)": m["pok_gliss_l"],
        "Stock Mort Fixe (€)": round(m["pok_fixe_m"], 2),
        "Stock Mort Fixe (L)": m["pok_fixe_l"],
    })

df_conso = pd.DataFrame(conso_rows).sort_values(by=["% OK", "Lignes RFC"], ascending=[False, False]).reset_index(drop=True)

# -------------------------------------------------------------------
# ONGLET 1 : VISION FILIALE
# -------------------------------------------------------------------
with tab_filiale:
    selected_filiale = st.selectbox("Sélectionner une filiale :", list(filiales_data.keys()))
    info = filiales_data[selected_filiale]
    df_f = info["df"]
    m = info["metrics"]

    if info["excluded"] > 0:
        st.caption(f"ℹ️ {info['excluded']} ligne(s) générique(s) DIVERS / AUTRES exclue(s).")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Montant HT Total", f"{m['tot_m']:,.2f} €".replace(",", " "))
    c2.metric("Volume Lignes (RFC)", f"{m['tot_l']:,}".replace(",", " "))
    c3.metric("Conformité (% OK)", f"{m['ok_pct']:.1f} %")
    c4.metric("Stock Mort Fixe", f"{m['pok_fixe_m']:,.2f} €".replace(",", " "), f"{m['pok_fixe_l']:,} L".replace(",", " "), delta_color="off")

    st.markdown("#### 1. Volumétrie par catégorie")
    ok_cut_str = m["ok_cutoff"].strftime("%m/%Y")
    fixe_cut_str = (fixe_ts - pd.Timedelta(days=1)).strftime("%m/%Y")
    df_cat = pd.DataFrame([
        {"Catégorie": f"🟢 Récurrent strict (≥ {ref_ts.strftime('%d/%m/%Y')})", "Montant HT (€)": m["recur_m"], "Lignes": m["recur_l"], "Part Lignes (%)": m["recur_l"]/m["tot_l"]*100 if m["tot_l"] else 0},
        {"Catégorie": f"🟧 Tolérance retard (≥ {ok_cut_str})", "Montant HT (€)": m["toler_m"], "Lignes": m["toler_l"], "Part Lignes (%)": m["toler_l"]/m["tot_l"]*100 if m["tot_l"] else 0},
        {"Catégorie": f"🔴 Stock mort glissant (< {ok_cut_str})", "Montant HT (€)": m["pok_gliss_m"], "Lignes": m["pok_gliss_l"], "Part Lignes (%)": m["pok_gliss_l"]/m["tot_l"]*100 if m["tot_l"] else 0},
        {"Catégorie": f"⚫ Dont stock mort fixe (≤ {fixe_cut_str})", "Montant HT (€)": m["pok_fixe_m"], "Lignes": m["pok_fixe_l"], "Part Lignes (%)": m["pok_fixe_l"]/m["tot_l"]*100 if m["tot_l"] else 0},
    ])
    st.dataframe(df_cat.style.format({"Montant HT (€)": "{:,.2f} €", "Part Lignes (%)": "{:.1f} %"}), use_container_width=True, hide_index=True)

    st.markdown("#### 2. Top Fournisseurs en Stock Mort Glissant")
    pok_df = m["df_pok_gliss"]
    if len(pok_df) > 0:
        sup_agg = (
            pok_df.groupby("_Fournisseur")
            .agg(Montant_HT=("Total HT", "sum"), Lignes=("Total HT", "count"), SSC=("_SSC", "nunique"))
            .sort_values("Montant_HT", ascending=False)
            .reset_index()
            .rename(columns={"_Fournisseur": "Fournisseur", "Montant_HT": "Montant HT (€)"})
        )
        mode = st.radio("Afficher le graphique en :", ["Montant HT (€)", "Lignes"], horizontal=True)
        fig = px.bar(
            sup_agg.head(10).sort_values(mode, ascending=True),
            x=mode,
            y="Fournisseur",
            orientation="h",
            title=f"Top 10 fournisseurs en stock mort glissant — {selected_filiale}",
            template="plotly_dark",
        )
        st.plotly_chart(fig, use_container_width=True)
        st.dataframe(sup_agg.style.format({"Montant HT (€)": "{:,.2f} €"}), use_container_width=True, hide_index=True)
    else:
        st.success("🎉 Aucun stock mort glissant sur cette filiale !")

# -------------------------------------------------------------------
# ONGLET 2 : CONSOLIDATION GROUPE
# -------------------------------------------------------------------
with tab_groupe:
    st.subheader(f"🌍 Synthèse Consolidée ({len(df_conso)} filiale(s))")
    g1, g2, g3, g4 = st.columns(4)
    g_tot_m = df_conso["Montant HT (€)"].sum()
    g_tot_l = int(df_conso["Lignes RFC"].sum())
    g_ok_l = int(df_conso["Lignes OK"].sum())
    g_pok_fixe_m = df_conso["Stock Mort Fixe (€)"].sum()

    g1.metric("Total HT Groupe", f"{g_tot_m:,.2f} €".replace(",", " "))
    g2.metric("Total Lignes RFC", f"{g_tot_l:,}".replace(",", " "))
    g3.metric("Conformité Groupe", f"{(g_ok_l / g_tot_l * 100) if g_tot_l else 0:.1f} %")
    g4.metric("Stock Mort Fixe Groupe", f"{g_pok_fixe_m:,.2f} €".replace(",", " "))

    st.dataframe(
        df_conso.style.format({
            "Montant HT (€)": "{:,.2f} €",
            "% OK": "{:.1f} %",
            "Stock Mort Glissant (€)": "{:,.2f} €",
            "Stock Mort Fixe (€)": "{:,.2f} €",
        }),
        use_container_width=True,
        hide_index=True,
    )

    fig_grp = px.bar(
        df_conso.sort_values("% OK", ascending=True),
        x="% OK",
        y="Filiale",
        orientation="h",
        title="Taux de conformité (% OK) par filiale",
        template="plotly_dark",
    )
    st.plotly_chart(fig_grp, use_container_width=True)

    st.download_button(
        label="📥 Télécharger la consolidation Excel (sert d'Historique M-1)",
        data=to_excel_bytes(df_conso),
        file_name=f"GAF_Consolidation_{ref_ts.strftime('%Y_%m')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

# -------------------------------------------------------------------
# ONGLET 3 : HISTORIQUE & COMPARAISON M-1
# -------------------------------------------------------------------
with tab_hist:
    st.subheader("📜 Comparaison vs Historique M-1")
    if not uploaded_hist:
        st.info("👉 Déposez un export Excel généré précédemment par **GAF** dans la section **Historique M-1** à gauche.")
    else:
        if uploaded_hist.name.lower().endswith(".csv"):
            df_old = pd.read_csv(uploaded_hist, sep=None, engine="python")
        else:
            df_old = pd.read_excel(uploaded_hist)

        if {"Filiale", "% OK", "Stock Mort Fixe (€)"}.issubset(df_old.columns):
            comp = pd.merge(
                df_conso[["Filiale", "% OK", "Stock Mort Fixe (€)", "Stock Mort Fixe (L)"]],
                df_old[["Filiale", "% OK", "Stock Mort Fixe (€)", "Stock Mort Fixe (L)"]],
                on="Filiale",
                how="left",
                suffixes=("_Actuel", "_M-1"),
            )
            comp["Δ % OK (pts)"] = (comp["% OK_Actuel"] - comp["% OK_M-1"]).round(1)
            comp["Δ Stock Mort Fixe (€)"] = (comp["Stock Mort Fixe (€)_Actuel"] - comp["Stock Mort Fixe (€)_M-1"]).round(2)
            comp["Δ Stock Mort Fixe (L)"] = comp["Stock Mort Fixe (L)_Actuel"] - comp["Stock Mort Fixe (L)_M-1"]

            st.dataframe(
                comp.style.format({
                    "% OK_Actuel": "{:.1f} %",
                    "% OK_M-1": "{:.1f} %",
                    "Δ % OK (pts)": "{:+.1f}",
                    "Stock Mort Fixe (€)_Actuel": "{:,.2f} €",
                    "Stock Mort Fixe (€)_M-1": "{:,.2f} €",
                    "Δ Stock Mort Fixe (€)": "{:+,.2f} €",
                }),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.error("Le fichier historique doit contenir les colonnes : `Filiale`, `% OK`, `Stock Mort Fixe (€)`, `Stock Mort Fixe (L)`.")
