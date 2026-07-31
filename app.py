# -*- coding: utf-8 -*-
"""
Analyseur Automatique des Arrêts de Production (FA Downtime Analyzer)
========================================================================
Application Streamlit generique : on depose n'importe quel fichier Excel
de suivi des arrets de production (structure "categories + sous-causes",
en une seule feuille evenementielle OU en classeur mensuel multi-feuilles
avec une feuille recap "All month" + une feuille par jour), et l'appli
detecte automatiquement la structure, calcule tous les indicateurs
(Pareto, tendance, equipes/postes, presences, alertes objectifs, Ishikawa,
plan d'action) et genere un rapport Excel pret a partager.

Auteur : genere avec Claude - a adapter/rebrander librement.
"""

from datetime import datetime

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from core import (
    MAPPING_5M, DEPARTMENT_LABELS,
    load_workbook as _load_workbook,
    pareto, comment_word_freq, build_action_plan, build_alerts,
    build_executive_summary, build_escalation_notes, generate_excel_report,
)

# ----------------------------------------------------------------------------
# CONFIG GENERALE / THEME
# ----------------------------------------------------------------------------
st.set_page_config(
    page_title="Analyseur des Arrets de Production",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded",
)

PRIMARY = "#0B3D91"
ACCENT = "#F2A900"
OK = "#2E9E4F"
BAD = "#D64545"

CUSTOM_CSS = f"""
<style>
.stApp {{ background-color: #FAFBFC; }}
h1, h2, h3 {{ color: {PRIMARY}; font-family: 'Segoe UI', sans-serif; }}
.kpi-card {{
    background: white;
    border-radius: 14px;
    padding: 18px 20px;
    box-shadow: 0 2px 10px rgba(11,61,145,0.08);
    border-left: 6px solid {PRIMARY};
    text-align: center;
}}
.kpi-value {{ font-size: 26px; font-weight: 700; color: {PRIMARY}; }}
.kpi-label {{ font-size: 12px; color: #666; text-transform: uppercase; letter-spacing: .5px;}}
.section-badge {{
    display:inline-block; background:{ACCENT}; color:white; font-weight:600;
    padding:3px 12px; border-radius:20px; font-size:12px; margin-bottom:6px;
}}
.exec-summary {{
    background: white; border-radius: 14px; padding: 18px 22px;
    box-shadow: 0 2px 10px rgba(11,61,145,0.08); border-left: 6px solid {ACCENT};
    font-size: 15px; line-height: 1.55; color: #222;
}}
.alert-card {{
    background: #FFF4F4; border-left: 6px solid {BAD}; border-radius: 10px;
    padding: 10px 16px; margin-bottom: 8px;
}}
[data-testid="stSidebar"] {{ background-color: {PRIMARY}; }}
[data-testid="stSidebar"] * {{ color: white !important; }}
div.stButton > button {{
    background-color:{ACCENT}; color:white; border:none; border-radius:8px; font-weight:600;
}}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def load_workbook(file_bytes, filename, month=None, year=None, deep_month=False):
    return _load_workbook(file_bytes, filename, month=month, year=year, deep_month=deep_month)


# ----------------------------------------------------------------------------
# UI - SIDEBAR
# ----------------------------------------------------------------------------
st.title("🏭 Analyseur d'Arrets & Escalade Production")
st.caption("La Production ne repare pas elle-meme ses arrets : cette appli identifie automatiquement "
           "**quel departement (Maintenance, MPC, Process, IT, Qualite, RH...) est responsable** de "
           "combien de temps perdu, et genere des **notes d'escalade pretes a envoyer** — "
           "en plus du Pareto, des equipes, des alertes et du plan d'action.")

with st.sidebar:
    st.markdown("## ⚙️ Parametres")
    uploaded = st.file_uploader("Fichier Excel (.xlsx / .xlsm)", type=["xlsx", "xlsm"])
    st.markdown("---")
    st.markdown("**Classeur mensuel multi-feuilles ?**")
    deep = st.checkbox("Analyser le detail par cause (plus lent)", value=False,
                       help="Necessaire pour le Pareto par equipement/projet en minutes reelles, "
                            "les commentaires et l'Ishikawa detaille sur un classeur mensuel.")
    col1, col2 = st.columns(2)
    month = col1.selectbox("Mois", list(range(1, 13)), index=6, format_func=lambda m: f"{m:02d}")
    year = col2.number_input("Annee", min_value=2020, max_value=2035, value=2026, step=1)
    st.markdown("---")
    st.info("Structure attendue : colonnes de base (Date/Project/Fam/Eq/SH/Per) "
            "+ blocs categorie (sous-causes, Tot, Com), comme dans les exports "
            "de suivi d'arrets standards.")

if not uploaded:
    st.warning("👆 Depose un fichier pour lancer l'analyse automatique.")
    st.stop()

with st.spinner("Analyse en cours..."):
    data = load_workbook(uploaded.getvalue(), uploaded.name, month=month, year=year, deep_month=deep)

mode = data["mode"]
records, facts, trend_df, attendance_df = data["records"], data["facts"], data["trend"], data["attendance"]

st.success(f"Fichier charge — mode detecte : **{'Classeur mensuel (multi-feuilles)' if mode == 'monthly' else 'Feuille evenementielle (hebdo/brute)'}**"
           + (f" · {len(data['day_sheets'])} feuilles-jour trouvees" if data["day_sheets"] else ""))

has_detail = not facts.empty
tabs = st.tabs(["📊 Vue d'ensemble", "📉 Pareto", "📨 Escalade Departements",
                "👥 Equipes & Presences", "🚨 Alertes Objectifs", "📅 Tendance",
                "🐟 Ishikawa (5M)", "📝 Plan d'action", "📤 Export Excel"])

# ---- calculs communs ----
trend_cat = trend_df[trend_df["Level"] == "category"] if (not trend_df.empty and "Level" in trend_df.columns) else pd.DataFrame()
trend_sub = trend_df[trend_df["Level"] == "subcause"] if (not trend_df.empty and "Level" in trend_df.columns) else pd.DataFrame()

cat_pareto = pareto(facts[facts["Level"] == "category"], "Category") if has_detail else pd.DataFrame()
sub_pareto = pareto(facts[facts["Level"] == "subcause"], ["Category", "SubCause"]) if has_detail else pd.DataFrame()

dt_unit = "min"
if cat_pareto.empty and not trend_cat.empty:
    cat_pareto = pareto(trend_cat.rename(columns={"PctDT": "DT_min"}), "Category")
    dt_unit = "% cumule (proxy)"
if sub_pareto.empty and not trend_sub.empty:
    sub_pareto = pareto(trend_sub.rename(columns={"PctDT": "DT_min"}), ["Category", "SubCause"])
    dt_unit = "% cumule (proxy)"
if not sub_pareto.empty:
    sub_pareto = sub_pareto.sort_values(["Category", "DT_min"], ascending=[True, False])

eq_pareto = pd.DataFrame()
project_pareto = pd.DataFrame()
shift_pareto = pd.DataFrame()
if not records.empty and records["TotalDT"].notna().any():
    recs = records.rename(columns={"TotalDT": "DT_min"})
    eq_pareto = pareto(recs, "Eq")
    if "Project" in recs.columns:
        project_pareto = pareto(recs, "Project")
    if "SH" in recs.columns:
        shift_pareto = pareto(recs, "SH")

alerts_df = build_alerts(trend_cat)
period_label = f"le mois {month:02d}/{year}" if mode == "monthly" else "la periode analysee"
escalation_notes = build_escalation_notes(cat_pareto, sub_pareto, dt_unit=dt_unit, period_label=period_label)

total_dt_min = float(cat_pareto["DT_min"].sum()) if not cat_pareto.empty else (
    float(records["TotalDT"].sum()) if not records.empty else 0.0)
n_records = len(records) if not records.empty else int(trend_cat["Category"].nunique()) if not trend_cat.empty else 0
top_cat = cat_pareto.iloc[0]["Category"] if not cat_pareto.empty else "-"

kpis = {
    f"Total arrets analyses ({dt_unit})": round(total_dt_min, 1),
    "Nombre d'enregistrements / categories": n_records,
    "Categorie la plus impactante": top_cat,
    "Mode d'analyse": "Detaille (minutes)" if dt_unit == "min" else "Rapide (proxy %DT mensuel)",
}
if dt_unit == "min":
    kpis["Total heures d'arret"] = round(total_dt_min / 60, 1)
if not alerts_df.empty:
    kpis["Depassements d'objectif detectes"] = len(alerts_df)

exec_summary = build_executive_summary(kpis, cat_pareto, sub_pareto, shift_pareto,
                                       alerts_df, attendance_df, dt_unit)

# ================= TAB 1 : VUE D'ENSEMBLE =================
with tabs[0]:
    st.markdown('<span class="section-badge">RESUME EXECUTIF (AUTO-REDIGE)</span>', unsafe_allow_html=True)
    st.markdown(f'<div class="exec-summary">📝 {exec_summary}</div>', unsafe_allow_html=True)
    st.markdown("### ")

    st.markdown('<span class="section-badge">INDICATEURS CLES</span>', unsafe_allow_html=True)
    kpi_items = list(kpis.items())
    cols = st.columns(len(kpi_items))
    for col, (label, val) in zip(cols, kpi_items):
        col.markdown(f"""<div class="kpi-card"><div class="kpi-value">{val}</div>
                     <div class="kpi-label">{label}</div></div>""", unsafe_allow_html=True)

    st.markdown("### ")
    colA, colB = st.columns(2)
    if not cat_pareto.empty:
        fig = px.pie(cat_pareto, names="Category", values="DT_min", hole=0.45,
                     title="Repartition des arrets par categorie",
                     color_discrete_sequence=px.colors.sequential.Blues_r)
        colA.plotly_chart(fig, use_container_width=True)

    if not eq_pareto.empty:
        fig2 = px.bar(eq_pareto.head(10), x="Eq", y="DT_min", title="Top 10 equipements impactes",
                      color="DT_min", color_continuous_scale="Blues")
        colB.plotly_chart(fig2, use_container_width=True)
    elif not sub_pareto.empty:
        fig2 = px.bar(sub_pareto.head(10), x="SubCause", y="DT_min", title="Top 10 sous-causes",
                      color="DT_min", color_continuous_scale="Oranges")
        colB.plotly_chart(fig2, use_container_width=True)

# ================= TAB 2 : PARETO =================
with tabs[1]:
    if cat_pareto.empty and trend_cat.empty:
        st.info("Pas assez de detail dans ce fichier pour un Pareto (essaie d'activer l'analyse detaillee dans la barre laterale).")
    else:
        st.markdown('<span class="section-badge">PARETO PAR CATEGORIE</span>', unsafe_allow_html=True)
        fig = go.Figure()
        fig.add_bar(x=cat_pareto["Category"], y=cat_pareto["DT_min"], name=dt_unit, marker_color=PRIMARY)
        fig.add_trace(go.Scatter(x=cat_pareto["Category"], y=cat_pareto["Cumul_%"], name="Cumul %",
                                  yaxis="y2", mode="lines+markers", line=dict(color=ACCENT, width=3)))
        fig.update_layout(yaxis2=dict(overlaying="y", side="right", range=[0, 105], title="Cumul %"),
                           yaxis=dict(title=dt_unit), title="Diagramme de Pareto - Categories")
        st.plotly_chart(fig, use_container_width=True)
        st.dataframe(cat_pareto, use_container_width=True)

        if not sub_pareto.empty:
            st.markdown('<span class="section-badge">PARETO DETAILLE PAR SOUS-CAUSE</span>', unsafe_allow_html=True)
            cat_choice = st.selectbox("Filtrer par categorie", ["Toutes"] + list(cat_pareto["Category"]))
            df_show = sub_pareto if cat_choice == "Toutes" else sub_pareto[sub_pareto["Category"] == cat_choice]
            fig3 = px.bar(df_show.head(15), x="SubCause", y="DT_min", color="Category",
                         title="Top sous-causes")
            st.plotly_chart(fig3, use_container_width=True)
            st.dataframe(df_show, use_container_width=True)

        colE, colP = st.columns(2)
        if not eq_pareto.empty:
            with colE:
                st.markdown('<span class="section-badge">PAR EQUIPEMENT / LIGNE</span>', unsafe_allow_html=True)
                st.dataframe(eq_pareto, use_container_width=True, height=300)
        if not project_pareto.empty:
            with colP:
                st.markdown('<span class="section-badge">PAR PROJET / ASS</span>', unsafe_allow_html=True)
                st.dataframe(project_pareto, use_container_width=True, height=300)

        if has_detail:
            st.markdown('<span class="section-badge">MOTS-CLES FREQUENTS DANS LES COMMENTAIRES</span>', unsafe_allow_html=True)
            wf = comment_word_freq(facts)
            if wf:
                wf_df = pd.DataFrame(wf, columns=["Mot", "Occurrences"])
                st.dataframe(wf_df, use_container_width=True, height=250)

# ================= TAB 2 bis : ESCALADE DEPARTEMENTS =================
with tabs[2]:
    st.markdown('<span class="section-badge">QUI EST RESPONSABLE DE VOS ARRETS ?</span>', unsafe_allow_html=True)
    if not escalation_notes:
        st.info("Pas assez de detail pour identifier les departements responsables "
                "(active l'analyse detaillee dans la barre laterale).")
    else:
        fig = px.bar(pd.DataFrame(escalation_notes), x="Departement", y="Part_%",
                    title="Part de responsabilite par departement externe", color="Part_%",
                    color_continuous_scale="Reds")
        st.plotly_chart(fig, use_container_width=True)

        st.markdown('<span class="section-badge">NOTES PRETES A ENVOYER (copier-coller)</span>', unsafe_allow_html=True)
        for note in escalation_notes:
            with st.expander(f"📨 {note['Departement']} — {note['Part_%']}% des arrets ({note['Impact']} {dt_unit})"):
                st.caption(f"Causes principales : {note['Causes_principales']}")
                st.text_area("Objet", value=note["Objet"], key=f"obj_{note['Departement']}", height=60)
                st.text_area("Message", value=note["Message"], key=f"msg_{note['Departement']}", height=180)
        st.caption("Ces notes sont generees automatiquement depuis le Pareto — relis-les avant envoi, "
                   "elles servent de base chiffree pour l'escalade, pas de message final valide.")

# ================= TAB 3 : EQUIPES & PRESENCES =================
with tabs[3]:
    if shift_pareto.empty and attendance_df.empty:
        st.info("Pas d'information equipe/poste ou de presence detectee dans ce fichier "
                "(active 'Analyser le detail par cause' pour un classeur mensuel, "
                "ou depose un fichier evenementiel avec colonne SH).")
    else:
        if not shift_pareto.empty:
            st.markdown('<span class="section-badge">PERFORMANCE PAR EQUIPE / POSTE</span>', unsafe_allow_html=True)
            colS1, colS2 = st.columns([1, 1])
            fig = px.bar(shift_pareto, x="SH", y="DT_min", color="DT_min",
                        title="Arrets cumules par equipe/poste (SH)", color_continuous_scale="Reds")
            colS1.plotly_chart(fig, use_container_width=True)
            colS2.dataframe(shift_pareto, use_container_width=True, height=350)

        if not attendance_df.empty:
            st.markdown('<span class="section-badge">PRESENCES / HEURES PAYEES PAR JOUR</span>', unsafe_allow_html=True)
            att = attendance_df.dropna(subset=["Date"]) if "Date" in attendance_df.columns else attendance_df
            presence_cols = [c for c in ("Actif", "CTP", "ABS", "Pré", "Pre") if c in att.columns]
            if presence_cols and "Date" in att.columns:
                melted = att.melt(id_vars=["Date"], value_vars=presence_cols,
                                  var_name="Statut", value_name="Valeur")
                fig2 = px.area(melted, x="Date", y="Valeur", color="Statut",
                              title="Repartition des heures payees par statut, jour par jour")
                st.plotly_chart(fig2, use_container_width=True)

                if "ABS" in att.columns:
                    total_all = att[presence_cols].sum().sum()
                    abs_rate = att["ABS"].sum() / total_all * 100 if total_all else 0
                    st.metric("Taux d'absenteisme moyen sur la periode", f"{abs_rate:.1f} %")
            st.dataframe(att, use_container_width=True, height=300)

# ================= TAB 4 : ALERTES OBJECTIFS =================
with tabs[4]:
    st.markdown('<span class="section-badge">DEPASSEMENTS CIBLE VS REEL</span>', unsafe_allow_html=True)
    if alerts_df.empty:
        st.success("✅ Aucun depassement d'objectif detecte (ou pas de cible disponible dans ce fichier — "
                   "les cibles proviennent de la feuille recap 'All month' d'un classeur mensuel).")
    else:
        st.warning(f"⚠️ {len(alerts_df)} depassement(s) d'objectif detecte(s) automatiquement.")
        for _, row in alerts_df.head(10).iterrows():
            st.markdown(f"""<div class="alert-card">🚨 <b>{row['Category']}</b> — jour {int(row['Day'])} :
                        reel {row['PctDT']}% vs cible {row['Target']}%
                        (<b style="color:{BAD}">+{row['Ecart_pts']} pts</b>)</div>""",
                        unsafe_allow_html=True)
        st.markdown("#### Detail complet")
        st.dataframe(alerts_df, use_container_width=True)
        fig = px.bar(alerts_df.head(20), x="Category", y="Ecart_pts", color="Ecart_pts",
                    title="Top 20 ecarts cible vs reel (points de %DT)", color_continuous_scale="Reds")
        st.plotly_chart(fig, use_container_width=True)

# ================= TAB 5 : TENDANCE =================
with tabs[5]:
    st.markdown('<span class="section-badge">EVOLUTION TEMPORELLE</span>', unsafe_allow_html=True)
    if not trend_cat.empty:
        fig = px.line(trend_cat, x="Day", y="PctDT", color="Category", markers=True,
                      title="Evolution journaliere du %DT par categorie")
        if "Target" in trend_cat.columns:
            for cat_name, grp in trend_cat.groupby("Category"):
                tgt = grp["Target"].dropna()
                if not tgt.empty:
                    fig.add_hline(y=tgt.iloc[0], line_dash="dot", line_color="gray", opacity=0.3)
        st.plotly_chart(fig, use_container_width=True)
        piv = trend_cat.pivot_table(index="Category", columns="Day", values="PctDT", aggfunc="sum")
        st.markdown("**Carte de chaleur (Paynter chart)**")
        fig_hm = px.imshow(piv, aspect="auto", color_continuous_scale="OrRd",
                           labels=dict(color="%DT"))
        st.plotly_chart(fig_hm, use_container_width=True)
    elif not records.empty and records["Date"].notna().any():
        trend2 = records.dropna(subset=["Date"]).groupby("Date")["TotalDT"].sum().reset_index()
        fig = px.bar(trend2, x="Date", y="TotalDT", title="Minutes d'arret par jour")
        st.plotly_chart(fig, use_container_width=True)
    else:
        st.info("Pas de donnees temporelles disponibles dans ce fichier.")

# ================= TAB 6 : ISHIKAWA =================
with tabs[6]:
    st.markdown('<span class="section-badge">DIAGRAMME ISHIKAWA (5M) - AUTO-GENERE</span>', unsafe_allow_html=True)
    if not cat_pareto.empty:
        bucket = {}
        for _, row in cat_pareto.iterrows():
            m = MAPPING_5M.get(row["Category"], "Autre")
            bucket.setdefault(m, []).append((row["Category"], row["DT_min"]))

        fig = go.Figure()
        spine_y = 0
        fig.add_shape(type="line", x0=0, x1=10, y0=spine_y, y1=spine_y, line=dict(color=PRIMARY, width=4))
        fig.add_annotation(x=10.3, y=spine_y, text="<b>EFFET :<br>Arrets de<br>production</b>",
                           showarrow=False, font=dict(size=13, color=PRIMARY))
        n = len(bucket)
        xs = [2 + i * (7 / max(n - 1, 1)) for i in range(n)]
        for i, (m, causes) in enumerate(bucket.items()):
            x = xs[i]
            up = i % 2 == 0
            y_end = 2.2 if up else -2.2
            fig.add_shape(type="line", x0=x, x1=x - 1, y0=spine_y, y1=y_end, line=dict(color=ACCENT, width=2))
            label = f"<b>{m}</b><br>" + "<br>".join(f"- {c} ({v:.0f} {dt_unit})" for c, v in causes[:4])
            fig.add_annotation(x=x - 1, y=y_end, text=label, showarrow=False,
                               font=dict(size=10), align="left" if up else "left",
                               yshift=20 if up else -20)
        fig.update_xaxes(visible=False, range=[0, 12])
        fig.update_yaxes(visible=False, range=[-3, 3])
        fig.update_layout(height=520, title="Diagramme causes-effet (genere depuis le Pareto)")
        st.plotly_chart(fig, use_container_width=True)
        st.caption("Classement automatique par famille 5M : Machine / Methode / Matiere / Main-d'oeuvre / Milieu, "
                   "a affiner en atelier avec les techniciens.")
    else:
        st.info("Pas assez de detail pour construire l'Ishikawa (active l'analyse detaillee).")

# ================= TAB 7 : PLAN D'ACTION =================
with tabs[7]:
    st.markdown('<span class="section-badge">PLAN D\'ACTION PROPOSE</span>', unsafe_allow_html=True)
    if not cat_pareto.empty:
        action_plan = build_action_plan(cat_pareto, sub_pareto if not sub_pareto.empty else pd.DataFrame(columns=["Category", "SubCause"]))
        st.dataframe(action_plan, use_container_width=True, height=280)
        st.caption("Genere automatiquement a partir du Pareto (regle 80/20) — a valider et completer "
                   "(responsable / delai) avec l'equipe avant diffusion.")
    else:
        action_plan = pd.DataFrame()
        st.info("Pas assez de detail pour generer un plan d'action.")

# ================= TAB 8 : EXPORT =================
with tabs[8]:
    st.markdown('<span class="section-badge">EXPORT DU RAPPORT</span>', unsafe_allow_html=True)
    st.write("Genere un fichier Excel complet (resume executif, Pareto, escalade departements, "
             "equipes/presences, alertes, tendance, plan d'action) pret a partager.")
    if st.button("📥 Generer le rapport Excel"):
        buf = generate_excel_report(
            kpis, cat_pareto if not cat_pareto.empty else pd.DataFrame(columns=["Category", "DT_min", "Part_%", "Cumul_%"]),
            sub_pareto if not sub_pareto.empty else pd.DataFrame(columns=["Category", "SubCause", "DT_min", "Part_%", "Cumul_%"]),
            eq_pareto if not eq_pareto.empty else pd.DataFrame(columns=["Eq", "DT_min", "Part_%", "Cumul_%"]),
            trend_df, action_plan if not action_plan.empty else pd.DataFrame(), mode,
            exec_summary=exec_summary, shift_pareto=shift_pareto, project_pareto=project_pareto,
            alerts_df=alerts_df, attendance_df=attendance_df, escalation_notes=escalation_notes)
        st.download_button("⬇️ Telecharger le rapport (.xlsx)", data=buf,
                           file_name=f"Rapport_Arrets_Production_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
