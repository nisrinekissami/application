"""
app.py
------
Dashboard de diagnostic automatisé des temps d'arrêt (downtime)
Projet PFA - Génie Mécatronique - Cas Aptiv

Lancer avec :
    streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
from io import BytesIO

from utils import (
    load_data, standardize_columns, clean_data,
    compute_pareto, compute_pareto_level2, compute_paynter,
    compute_alerts, predict_next_week, summary_kpis,
    generate_text_summary, build_action_plan_template,
    format_excel_sheet, REQUIRED_COLUMNS,
    ensure_category_column, compute_pareto_by_category,
    compute_donut_breakdown, CATEGORY_ORDER,
)

st.set_page_config(page_title="Dashboard Downtime - Aptiv", layout="wide", page_icon="🛠️")


def fig_to_png_bytes(fig):
    """Convertit un graphique Plotly en image PNG téléchargeable (pour rapport/PPT)."""
    try:
        return fig.to_image(format="png", scale=2, width=1100, height=550)
    except Exception:
        return None

# ---------------------------------------------------------------------------
# EN-TÊTE
# ---------------------------------------------------------------------------
st.title("🛠️ Dashboard de diagnostic automatisé des temps d'arrêt")
st.caption(
    "Projet PFA — Génie Mécatronique | Remplace le calcul manuel Pareto / 5 Why / "
    "Paynter Chart réalisé aujourd'hui dans Excel."
)

with st.expander("ℹ️ Comment utiliser ce dashboard (à lire la première fois)"):
    st.markdown("""
    1. Charge un fichier Excel/CSV de pannes dans la barre latérale (ou utilise le
       **jeu de données d'exemple** pour tester tout de suite).
    2. Si les noms de colonnes de ton fichier sont différents, fais la correspondance
       dans la section **"Correspondance des colonnes"**.
    3. Les graphiques (Pareto, Paynter) et les alertes se génèrent automatiquement.
    4. Tu peux exporter les tableaux calculés en Excel via les boutons de téléchargement.
    """)

# ---------------------------------------------------------------------------
# BARRE LATÉRALE : CHARGEMENT DES DONNÉES
# ---------------------------------------------------------------------------
st.sidebar.header("1. Données")

use_sample = st.sidebar.checkbox("Utiliser le jeu de données d'exemple (Aptiv)", value=True)

uploaded_file = None
if not use_sample:
    uploaded_file = st.sidebar.file_uploader(
        "Charger un fichier de pannes (.xlsx ou .csv)", type=["xlsx", "csv"]
    )

raw_df = None
if use_sample:
    raw_df = pd.read_excel("donnees_pannes_exemple.xlsx")
    st.sidebar.success("Jeu de données d'exemple chargé (basé sur les causes réelles Aptiv).")
elif uploaded_file is not None:
    try:
        raw_df = load_data(uploaded_file)
        st.sidebar.success(f"Fichier chargé : {len(raw_df)} lignes.")
    except Exception as e:
        st.sidebar.error(f"Erreur de lecture du fichier : {e}")

if raw_df is None:
    st.info("👈 Charge un fichier de données ou coche la case d'exemple pour démarrer.")
    st.stop()

# ---------------------------------------------------------------------------
# CORRESPONDANCE DES COLONNES (rend l'outil compatible avec n'importe quel export Aptiv)
# ---------------------------------------------------------------------------
st.sidebar.header("2. Correspondance des colonnes")
cols = list(raw_df.columns)

def guess(col_name, candidates):
    for c in candidates:
        for col in cols:
            if c.lower() in str(col).lower():
                return col
    return cols[0] if cols else None

mapping_ui = {}
mapping_ui["Date"] = st.sidebar.selectbox(
    "Colonne Date", cols, index=cols.index(guess("Date", ["date"])) if guess("Date", ["date"]) in cols else 0
)
mapping_ui["Machine"] = st.sidebar.selectbox(
    "Colonne Machine", cols, index=cols.index(guess("Machine", ["machine", "equipement", "équipement"])) if guess("Machine", ["machine"]) in cols else 0
)
mapping_ui["Cause"] = st.sidebar.selectbox(
    "Colonne Cause", cols, index=cols.index(guess("Cause", ["cause", "reason"])) if guess("Cause", ["cause"]) in cols else 0
)
mapping_ui["Duree_min"] = st.sidebar.selectbox(
    "Colonne Durée (minutes)", cols, index=cols.index(guess("Duree", ["duree", "durée", "duration"])) if guess("Duree", ["duree"]) in cols else 0
)

# Colonne Catégorie d'équipement (Cutting Machine / Kit Seal / Outils / Press),
# optionnelle : si l'export contient déjà une colonne du style "Sub Description"
# (RadGrid Aptiv), on l'utilise telle quelle. Sinon, la catégorie est déduite
# automatiquement à partir du nom de la machine (voir utils.infer_category).
categorie_guess = guess("Categorie", ["sub description", "sous-description", "categorie", "catégorie", "family", "famille"])
categorie_options = ["(Détection automatique)"] + cols
default_cat_index = categorie_options.index(categorie_guess) if categorie_guess in cols else 0
mapping_ui["Categorie"] = st.sidebar.selectbox(
    "Colonne Catégorie d'équipement (Cutting Machine / Kit Seal / Outils / Press)",
    categorie_options, index=default_cat_index,
    help="Comme la colonne 'Sub Description' d'un export RadGrid Aptiv. "
         "Laisse sur détection automatique si absente de ton fichier."
)

# Inverse le mapping : {nom_colonne_fichier: nom_standard} (Categorie est gérée à part
# car optionnelle, donc exclue de la vérification stricte des colonnes requises)
inverse_mapping = {v: k for k, v in mapping_ui.items() if k != "Categorie"}
categorie_col_choice = mapping_ui["Categorie"]

try:
    df = standardize_columns(raw_df, inverse_mapping)
    df = clean_data(df)
    if categorie_col_choice != "(Détection automatique)" and categorie_col_choice in df.columns:
        df = ensure_category_column(df, category_col=categorie_col_choice)
    else:
        df = ensure_category_column(df)
except Exception as e:
    st.error(f"Erreur de préparation des données : {e}")
    st.stop()

if df.attrs.get("lignes_supprimees", 0) > 0:
    st.sidebar.warning(f"{df.attrs['lignes_supprimees']} ligne(s) invalide(s) ignorée(s) (date ou durée manquante).")

# ---------------------------------------------------------------------------
# FILTRES
# ---------------------------------------------------------------------------
st.sidebar.header("3. Filtres")
machines = sorted(df["Machine"].unique().tolist())
selected_machines = st.sidebar.multiselect("Filtrer par machine", machines, default=machines)
df = df[df["Machine"].isin(selected_machines)]

date_min, date_max = df["Date"].min(), df["Date"].max()
if pd.notna(date_min) and pd.notna(date_max):
    date_range = st.sidebar.date_input("Période", value=(date_min.date(), date_max.date()))
    if len(date_range) == 2:
        df = df[(df["Date"] >= pd.to_datetime(date_range[0])) & (df["Date"] <= pd.to_datetime(date_range[1]))]

if df.empty:
    st.warning("Aucune donnée pour ces filtres.")
    st.stop()

# ---------------------------------------------------------------------------
# KPIs
# ---------------------------------------------------------------------------
kpis = summary_kpis(df)
c1, c2, c3, c4 = st.columns(4)
c1.metric("Nombre de pannes", kpis["nb_evenements"])
c2.metric("Downtime total", f"{kpis['duree_totale_h']} h")
c3.metric("Machine la plus critique", kpis["machine_top"])
c4.metric("Cause la plus fréquente", kpis["cause_top"])

pareto1_preview = compute_pareto(df, group_col="Cause")
resume_text = generate_text_summary(df, pareto1_preview, group_col="Cause")
st.info(f"📝 **Résumé automatique** (copiable pour ton rapport) :\n\n{resume_text}")

st.divider()

# ---------------------------------------------------------------------------
# PARETO NIVEAU 1
# ---------------------------------------------------------------------------
st.header("📊 Pareto Niveau 1 — Causes de panne")

pareto1 = pareto1_preview

fig1 = go.Figure()
fig1.add_bar(x=pareto1["Cause"], y=pareto1["Duree_totale_min"], name="Durée (min)", marker_color="#1f77b4")
fig1.add_trace(go.Scatter(
    x=pareto1["Cause"], y=pareto1["Cumul_%"], name="Cumul %",
    yaxis="y2", mode="lines+markers", line=dict(color="red")
))
fig1.add_hline(y=80, line_dash="dash", line_color="gray", yref="y2")
fig1.update_layout(
    yaxis=dict(title="Durée totale (min)"),
    yaxis2=dict(title="Cumul %", overlaying="y", side="right", range=[0, 100]),
    xaxis=dict(tickangle=-45),
    legend=dict(orientation="h", y=1.1),
    height=450,
)
st.plotly_chart(fig1, use_container_width=True)

with st.expander("Voir le tableau Pareto niveau 1"):
    st.dataframe(pareto1, use_container_width=True)

# Export
col_exp1, col_exp2 = st.columns(2)
buf1 = BytesIO()
pareto1.to_excel(buf1, index=False)
col_exp1.download_button("⬇️ Télécharger le tableau (Excel)", buf1.getvalue(),
                          file_name="pareto_niveau1.xlsx", key="dl_pareto1_xlsx")

png1 = fig_to_png_bytes(fig1)
if png1:
    col_exp2.download_button("🖼️ Télécharger le graphique (image PNG)", png1,
                              file_name="pareto_niveau1.png", mime="image/png", key="dl_pareto1_png")

st.divider()

# ---------------------------------------------------------------------------
# PARETO PAR CATÉGORIE D'ÉQUIPEMENT (comme le rapport Aptiv "Cutting Analysis")
# ---------------------------------------------------------------------------
st.header("🧩 Pareto par catégorie d'équipement — Cutting Machine / Kit Seal / Outils / Press")
st.caption(
    "Comme dans le rapport de référence « Cutting Analysis Week 27 » : au lieu d'un seul "
    "Pareto qui mélange toutes les pannes, chaque famille d'équipement a son propre Pareto "
    "indépendant (basé sur la colonne « Sub Description »/Catégorie, ou déduit automatiquement "
    "du nom de la machine)."
)

pareto_by_cat = compute_pareto_by_category(df, category_col="Categorie", cause_col="Machine")

if pareto_by_cat:
    cat_tabs = st.tabs(list(pareto_by_cat.keys()))
    for tab, (cat_name, pareto_cat) in zip(cat_tabs, pareto_by_cat.items()):
        with tab:
            if pareto_cat.empty:
                st.info("Pas de données pour cette catégorie.")
                continue

            fig_cat = go.Figure()
            fig_cat.add_bar(x=pareto_cat["Machine"], y=pareto_cat["Duree_totale_min"],
                             name="Durée (min)", marker_color="#1f77b4")
            fig_cat.add_trace(go.Scatter(
                x=pareto_cat["Machine"], y=pareto_cat["Cumul_%"], name="Cumul %",
                yaxis="y2", mode="lines+markers", line=dict(color="red")
            ))
            fig_cat.add_hline(y=80, line_dash="dash", line_color="gray", yref="y2")
            fig_cat.update_layout(
                title=f"Pareto — {cat_name}",
                yaxis=dict(title="Durée totale (min)"),
                yaxis2=dict(title="Cumul %", overlaying="y", side="right", range=[0, 100]),
                xaxis=dict(tickangle=-45),
                legend=dict(orientation="h", y=1.1),
                height=420,
            )
            st.plotly_chart(fig_cat, use_container_width=True)

            with st.expander(f"Voir le tableau Pareto — {cat_name}"):
                st.dataframe(pareto_cat, use_container_width=True)

            safe_key = cat_name.lower().replace(" ", "_")
            col_cat1, col_cat2 = st.columns(2)
            buf_cat = BytesIO()
            pareto_cat.to_excel(buf_cat, index=False)
            col_cat1.download_button(
                "⬇️ Télécharger le tableau (Excel)", buf_cat.getvalue(),
                file_name=f"pareto_{safe_key}.xlsx", key=f"dl_pareto_cat_xlsx_{safe_key}",
            )
            png_cat = fig_to_png_bytes(fig_cat)
            if png_cat:
                col_cat2.download_button(
                    "🖼️ Télécharger le graphique (image PNG)", png_cat,
                    file_name=f"pareto_{safe_key}.png", mime="image/png",
                    key=f"dl_pareto_cat_png_{safe_key}",
                )
else:
    st.info("Pas de catégorie détectée pour ces données.")

st.divider()

# ---------------------------------------------------------------------------
# PARETO NIVEAU 2
# ---------------------------------------------------------------------------
st.header("🔍 Pareto Niveau 2 — Répartition en % par machine pour une cause")

top_cause = st.selectbox("Choisir la cause à décomposer", pareto1["Cause"].tolist())
pareto2 = compute_pareto_level2(df, top_value=top_cause, level1_col="Cause", level2_col="Machine")

if not pareto2.empty:
    donut_data = compute_donut_breakdown(pareto2, group_col="Machine", top_n=6)
    fig2 = go.Figure(data=[go.Pie(
        labels=donut_data["Machine"],
        values=donut_data["Pourcentage_%"],
        hole=0.45,
        textinfo="label+percent",
        textposition="outside",
    )])
    fig2.update_layout(
        title=f"Répartition en % par machine — cause : {top_cause}",
        height=450,
    )
    st.plotly_chart(fig2, use_container_width=True)
    st.dataframe(pareto2, use_container_width=True)

    col_exp3, col_exp4 = st.columns(2)
    buf2 = BytesIO()
    pareto2.to_excel(buf2, index=False)
    col_exp3.download_button("⬇️ Télécharger le tableau (Excel)", buf2.getvalue(),
                              file_name="pareto_niveau2.xlsx", key="dl_pareto2_xlsx")

    png2 = fig_to_png_bytes(fig2)
    if png2:
        col_exp4.download_button("🖼️ Télécharger le graphique (image PNG)", png2,
                                  file_name="pareto_niveau2.png", mime="image/png", key="dl_pareto2_png")
else:
    st.info("Pas assez de données pour cette cause.")

st.divider()

# ---------------------------------------------------------------------------
# PAYNTER CHART
# ---------------------------------------------------------------------------
st.header("📈 Paynter Chart — Évolution hebdomadaire des causes")

paynter = compute_paynter(df, group_col="Cause")

if not paynter.empty and paynter.shape[1] > 0:
    fig3 = go.Figure()
    for cause in paynter.index:
        fig3.add_trace(go.Scatter(
            x=paynter.columns, y=paynter.loc[cause], mode="lines+markers", name=cause
        ))
    fig3.update_layout(xaxis_title="Semaine", yaxis_title="Durée (min)", height=450)
    st.plotly_chart(fig3, use_container_width=True)

    with st.expander("Voir le tableau Paynter"):
        st.dataframe(paynter, use_container_width=True)

    col_exp5, col_exp6 = st.columns(2)
    buf3 = BytesIO()
    paynter.to_excel(buf3)
    col_exp5.download_button("⬇️ Télécharger le tableau (Excel)", buf3.getvalue(),
                              file_name="paynter_chart.xlsx", key="dl_paynter_xlsx")

    png3 = fig_to_png_bytes(fig3)
    if png3:
        col_exp6.download_button("🖼️ Télécharger le graphique (image PNG)", png3,
                                  file_name="paynter_chart.png", mime="image/png", key="dl_paynter_png")
else:
    st.info("Pas assez de semaines différentes dans les données pour tracer un Paynter chart.")

st.divider()

# ---------------------------------------------------------------------------
# ALERTES
# ---------------------------------------------------------------------------
st.header("🚨 Alertes machines critiques")

threshold = st.slider("Seuil d'alerte (minutes cumulées sur la période)", min_value=10, max_value=500, value=100, step=10)
alerts = compute_alerts(df, threshold_min=threshold, group_col="Machine")

if not alerts.empty:
    st.error(f"{len(alerts)} machine(s) dépassent le seuil de {threshold} min :")
    st.dataframe(alerts, use_container_width=True)
else:
    st.success("Aucune machine ne dépasse le seuil actuel.")

st.divider()

# ---------------------------------------------------------------------------
# PRÉDICTION SIMPLE
# ---------------------------------------------------------------------------
st.header("🔮 Prédiction — downtime probable la semaine prochaine")

if not paynter.empty:
    cause_pred = st.selectbox("Choisir la cause à prédire", paynter.index.tolist(), key="pred")
    result = predict_next_week(paynter, cause_pred)
    if result["prediction"] is not None:
        st.metric(f"Prédiction pour « {cause_pred} »", f"{result['prediction']} min",
                   help=f"Méthode utilisée : {result['methode']}")
    else:
        st.info("Pas assez de données pour prédire.")
else:
    st.info("Pas assez de données pour une prédiction.")

st.divider()

# ---------------------------------------------------------------------------
# EXPORT COMPLET — RAPPORT EXCEL PROFESSIONNEL (le livrable final pour Aptiv)
# ---------------------------------------------------------------------------
st.header("📦 Rapport Excel complet — prêt pour l'équipe maintenance")
st.caption(
    "Un seul fichier Excel, mis en forme et prêt à partager : synthèse, Pareto niveau 1 & 2, "
    "Paynter chart, alertes, et un plan d'action pré-rempli avec les causes prioritaires — "
    "au même format que le suivi 4Q déjà utilisé chez Aptiv. L'équipe maintenance n'a plus qu'à "
    "compléter les colonnes d'actions correctives."
)

action_plan = build_action_plan_template(pareto1, group_col="Cause", top_n=5)

buf_all = BytesIO()
with pd.ExcelWriter(buf_all, engine="openpyxl") as writer:
    # Feuille 1 : synthèse lisible en 30 secondes par un manager
    synthese = pd.DataFrame({
        "Indicateur": ["Période analysée", "Nombre de pannes", "Downtime total (h)",
                       "Machine la plus critique", "Cause la plus fréquente", "Résumé"],
        "Valeur": [
            f"{kpis['periode_debut'].date() if pd.notna(kpis['periode_debut']) else 'N/A'} au "
            f"{kpis['periode_fin'].date() if pd.notna(kpis['periode_fin']) else 'N/A'}",
            kpis["nb_evenements"], kpis["duree_totale_h"],
            kpis["machine_top"], kpis["cause_top"], resume_text,
        ],
    })
    synthese.to_excel(writer, sheet_name="Synthèse", index=False)
    format_excel_sheet(writer.sheets["Synthèse"], n_cols=2)

    pareto1.to_excel(writer, sheet_name="Pareto niveau 1", index=False)
    format_excel_sheet(writer.sheets["Pareto niveau 1"], n_cols=len(pareto1.columns))

    # Un onglet par catégorie d'équipement (Cutting Machine / Kit Seal / Outils / Press),
    # comme dans le rapport de référence "Cutting Analysis Week 27"
    for cat_name, pareto_cat in pareto_by_cat.items():
        if pareto_cat.empty:
            continue
        sheet_name = f"Pareto - {cat_name}"[:31]  # limite Excel : 31 caractères
        pareto_cat.to_excel(writer, sheet_name=sheet_name, index=False)
        format_excel_sheet(writer.sheets[sheet_name], n_cols=len(pareto_cat.columns))

    if not pareto2.empty:
        pareto2.to_excel(writer, sheet_name="Pareto niveau 2", index=False)
        format_excel_sheet(writer.sheets["Pareto niveau 2"], n_cols=len(pareto2.columns))

    if not paynter.empty:
        paynter.reset_index().to_excel(writer, sheet_name="Paynter chart", index=False)
        format_excel_sheet(writer.sheets["Paynter chart"], n_cols=len(paynter.columns) + 1)

    if not alerts.empty:
        alerts.to_excel(writer, sheet_name="Alertes", index=False)
        format_excel_sheet(writer.sheets["Alertes"], n_cols=len(alerts.columns))

    if not action_plan.empty:
        action_plan.to_excel(writer, sheet_name="Plan d'action", index=False)
        format_excel_sheet(writer.sheets["Plan d'action"], n_cols=len(action_plan.columns), header_color="C0392B")

st.download_button(
    "📦 Télécharger le rapport Excel complet (prêt à partager)",
    buf_all.getvalue(),
    file_name=f"Rapport_Downtime_Aptiv_{pd.Timestamp.today().date()}.xlsx",
    key="dl_all",
)

with st.expander("🗂️ Aperçu du plan d'action pré-rempli inclus dans le rapport"):
    st.dataframe(action_plan, use_container_width=True)
    st.caption(
        "Ces lignes sont générées automatiquement à partir des causes les plus impactantes du "
        "Pareto. L'ingénieur maintenance n'a plus qu'à compléter la cause racine détaillée, "
        "l'action corrective, le responsable et l'échéance — au lieu de partir d'une page blanche."
    )

st.divider()
st.caption(
    "Développé dans le cadre d'un Projet de Fin d'Année — Génie Mécatronique d'Automobile. "
    "Basé sur les données réelles de suivi downtime Aptiv (Kaizen Event 4Q)."
)
