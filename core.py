# -*- coding: utf-8 -*-
"""
core.py — logique metier pure (parsing + analytics + export) de l'Analyseur
des Arrets de Production. Aucune dependance a Streamlit ici : testable en
ligne de commande, reutilisable dans un script batch ou un autre front-end.
"""

import io
import re
from collections import Counter
from datetime import date, datetime

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PRIMARY = "#0B3D91"
ACCENT = "#F2A900"

# 5M mapping (Ishikawa) + suggestions d'action generiques, reutilisables sur
# n'importe quelle usine ayant ce type de nomenclature de categories.
MAPPING_5M = {
    "Cutting & LP": "Matiere",
    "Maintenance": "Machine",
    "Maintenence": "Machine",
    "MPC": "Methode",
    "ME/PROCESS": "Methode",
    "ME/Process": "Methode",
    "Reseau": "Milieu",
    "Réseau": "Milieu",
    "Incident qualite": "Matiere",
    "Incident qualité": "Matiere",
    "AB & L.M": "Main-d'oeuvre",
    "Autre": "Autre",
}

ACTION_TEMPLATES = {
    "Cutting & LP": "Controler la qualite du fil / matiere et le calibrage des machines de coupe.",
    "Maintenance": "Renforcer la maintenance preventive (TPM) sur l'equipement concerne.",
    "Maintenence": "Renforcer la maintenance preventive (TPM) sur l'equipement concerne.",
    "MPC": "Revoir la planification / l'approvisionnement pour eviter les ruptures.",
    "ME/PROCESS": "Analyser le process avec l'equipe Ingenierie et revalider le standard.",
    "ME/Process": "Analyser le process avec l'equipe Ingenierie et revalider le standard.",
    "Reseau": "Escalader vers l'IT : verifier la stabilite reseau / scanners / terminaux.",
    "Réseau": "Escalader vers l'IT : verifier la stabilite reseau / scanners / terminaux.",
    "Incident qualite": "Ouvrir une fiche de non-conformite et lancer une analyse qualite.",
    "Incident qualité": "Ouvrir une fiche de non-conformite et lancer une analyse qualite.",
    "AB & L.M": "Revoir le plan de polyvalence et la gestion des effectifs / absences.",
    "Autre": "Investiguer la cause racine (categorie non standard).",
}

# Les "categories" du fichier de suivi des arrets correspondent en realite a
# des departements EXTERNES a la Production, responsables d'une partie du
# temps d'arret (la Production elle-meme ne repare rien : elle subit et doit
# escalader). Ce mapping sert a nommer clairement le departement destinataire
# de chaque note d'escalade automatique.
DEPARTMENT_LABELS = {
    "Cutting & LP": "Cutting & Local Production",
    "Maintenance": "Maintenance",
    "Maintenence": "Maintenance",
    "MPC": "MPC (Planification / Logistique)",
    "ME/PROCESS": "Ingenierie Process (ME)",
    "ME/Process": "Ingenierie Process (ME)",
    "Reseau": "IT / Reseau",
    "Réseau": "IT / Reseau",
    "Incident qualite": "Qualite",
    "Incident qualité": "Qualite",
    "AB & L.M": "RH / Gestion des effectifs",
    "Autre": "A identifier",
}

BASE_FIELDS = {"date", "project", "fam", "eq", "sh", "per",
               "total tps d'arret", "%dt"}
STOP_WORDS = set("""de la le les un une des du et en a au aux pour sur par avec sans
panne probleme problème arret arrêt suite non plus min mn""".split())


# ----------------------------------------------------------------------------
# PARSING GENERIQUE : detection auto de la structure "categories + causes"
# ----------------------------------------------------------------------------
def _norm(v):
    if v is None:
        return None
    return str(v).strip()


def find_header_rows(ws, max_scan=40):
    """Cherche la vraie ligne d'en-tete de tableau (col A = 'Date' ou 'Project',
    ET plusieurs colonnes voisines remplies -- pour ne pas confondre avec une
    simple cellule metadonnee "Date: 01/07/2026" en haut de feuille) et
    retourne (idx_ligne_categories, idx_ligne_entetes)."""
    for r in range(1, max_scan + 1):
        v = _norm(ws.cell(row=r, column=1).value)
        if not v or v.lower() not in ("date", "project"):
            continue
        filled = sum(1 for c in range(1, 9) if ws.cell(row=r, column=c).value is not None)
        if filled >= 5:
            return r - 1, r
    return None, None


def build_column_map(ws, header_row, cat_row):
    """Associe a chaque colonne : label d'entete + categorie (par forward-fill
    de la ligne de categories fusionnee)."""
    max_col = ws.max_column
    cols = []
    current_cat = None
    for c in range(1, max_col + 1):
        cat_val = _norm(ws.cell(row=cat_row, column=c).value) if cat_row else None
        if cat_val:
            current_cat = cat_val
        label = _norm(ws.cell(row=header_row, column=c).value)
        cols.append({"col": c, "label": label, "category": current_cat if label else None})
    return cols


def parse_sheet_tidy(ws, fixed_date=None):
    """Transforme une feuille (evenementielle ou 'jour') en 2 DataFrames :
    - records_df : 1 ligne par enregistrement (Date/Project/Fam/Eq/SH/Per/TotalDT/%DT)
    - facts_df   : forme longue (categorie / sous-cause / minutes / commentaire)
    """
    cat_row, header_row = find_header_rows(ws)
    if header_row is None:
        return pd.DataFrame(), pd.DataFrame()

    colmap = build_column_map(ws, header_row, cat_row)
    label_of = {c["col"]: c["label"] for c in colmap}
    cat_of = {c["col"]: c["category"] for c in colmap}

    # colonnes de base
    base_cols = {}
    for c in colmap:
        if c["label"] and c["label"].lower() in BASE_FIELDS:
            base_cols[c["label"].lower()] = c["col"]

    # groupement des colonnes par categorie
    cats = {}
    for c in colmap:
        if c["category"] and c["label"]:
            cats.setdefault(c["category"], []).append(c)

    records, facts = [], []
    r = header_row + 1
    empty_streak = 0
    max_row = ws.max_row
    while r <= max_row and empty_streak < 15:
        row_vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        if all(v is None for v in row_vals):
            empty_streak += 1
            r += 1
            continue
        empty_streak = 0

        def gv(key):
            col = base_cols.get(key)
            return ws.cell(row=r, column=col).value if col else None

        rec_date = fixed_date if fixed_date is not None else gv("date")
        project = gv("project")
        fam = gv("fam")
        eq = gv("eq")
        sh = gv("sh")
        per = gv("per")
        total_dt = gv("total tps d'arret")
        pct_dt = gv("%dt")

        key = (rec_date, project, fam, eq, sh, per, r)
        if project is not None or eq is not None:
            records.append({
                "Date": rec_date, "Project": project, "Fam": fam, "Eq": eq,
                "SH": sh, "Per": per,
                "TotalDT": total_dt if isinstance(total_dt, (int, float)) else None,
                "PctDT": pct_dt if isinstance(pct_dt, (int, float)) else None,
                "_key": key,
            })

        for cat_name, colinfo in cats.items():
            tot_col = next((x["col"] for x in colinfo if x["label"] == "Tot"), None)
            com_col = next((x["col"] for x in colinfo if x["label"] == "Com"), None)
            comment_val = ws.cell(row=r, column=com_col).value if com_col else None

            if tot_col:
                v = ws.cell(row=r, column=tot_col).value
                if isinstance(v, (int, float)) and v not in (0, None):
                    facts.append({"_key": key, "Category": cat_name, "SubCause": None,
                                  "Level": "category", "DT_min": v, "Comment": comment_val})

            for x in colinfo:
                if x["label"] in ("Tot", "Com"):
                    continue
                v = ws.cell(row=r, column=x["col"]).value
                if isinstance(v, (int, float)) and v not in (0, None):
                    facts.append({"_key": key, "Category": cat_name, "SubCause": x["label"],
                                  "Level": "subcause", "DT_min": v, "Comment": comment_val})
        r += 1

    records_df = pd.DataFrame(records)
    facts_df = pd.DataFrame(facts)
    if not records_df.empty:
        records_df = records_df.drop_duplicates(subset="_key")
    return records_df, facts_df


_JUNK_AREA_LABELS = {"fa", "total", "grand total", "piad hours", "paid hours", "area"}


def _parse_area_table(ws, header_row, has_motif):
    """Parse un bloc 'AREA [/ MOTIF] / TARGET / All Month / 1..31' commencant
    a header_row. Retourne une liste de dicts (une ligne par jour renseigne)."""
    headers = [_norm(ws.cell(row=header_row, column=c).value) for c in range(1, ws.max_column + 1)]
    day_cols = {}
    for i, h in enumerate(headers, start=1):
        if h and re.fullmatch(r"\d{1,2}", h):
            day_cols[int(h)] = i
    target_col = 3 if has_motif else 2
    out = []
    r = header_row + 1
    empty_streak = 0
    while r <= ws.max_row and empty_streak < 3:
        area = _norm(ws.cell(row=r, column=1).value)
        motif = _norm(ws.cell(row=r, column=2).value) if has_motif else None
        if not area:
            empty_streak += 1
            r += 1
            continue
        empty_streak = 0
        if area.lower() in _JUNK_AREA_LABELS:
            r += 1
            continue
        target = ws.cell(row=r, column=target_col).value
        target = target if isinstance(target, (int, float)) and target < 0.5 else None
        for day, c in day_cols.items():
            val = ws.cell(row=r, column=c).value
            if isinstance(val, (int, float)):
                out.append({"Category": area, "SubCause": motif, "Day": day,
                            "PctDT": val, "Target": target,
                            "Level": "subcause" if has_motif else "category"})
        r += 1
    return out


def parse_all_month_sheet(ws):
    """Parse la feuille recap 'All month' : peut contenir 2 blocs -
    un par categorie (AREA/TARGET/All Month/1..31) et un plus detaille par
    sous-cause (AREA/MOTIF/TARGET/All Month/1..31). Retourne un DataFrame
    tidy combinant les deux (colonne Level distingue les deux granularites)."""
    rows = []
    for r in range(1, ws.max_row + 1):
        v = _norm(ws.cell(row=r, column=1).value)
        if v and v.lower() == "area":
            v2 = _norm(ws.cell(row=r, column=2).value)
            has_motif = bool(v2 and v2.lower() == "motif")
            rows.extend(_parse_area_table(ws, r, has_motif))
    return pd.DataFrame(rows)


def parse_daily_summary(ws, fixed_date=None, max_scan=15):
    """Extrait le petit bloc recap en tete des feuilles-jour :
    'Total heures d'arrets' (valeur) + 'Total heures Payees' avec sa
    ventilation (Actif/CTP/ABS/Pre...). Retourne un dict plat, vide si le
    bloc n'existe pas dans ce fichier (format hebdo par ex.)."""
    result = {"Date": fixed_date}
    for r in range(1, max_scan + 1):
        lbl = _norm(ws.cell(row=r, column=1).value)
        if not lbl:
            continue
        low = lbl.lower()
        if "heure" in low and ("arret" in low or "arrêt" in low) and "payée" not in low and "payee" not in low:
            val = ws.cell(row=r + 1, column=1).value
            if isinstance(val, (int, float)):
                result["TotalHeuresArret"] = val
        elif "heure" in low and ("pay" in low):
            subs = {}
            for c in range(2, ws.max_column + 1):
                sub_lbl = _norm(ws.cell(row=r, column=c).value)
                if sub_lbl:
                    v = ws.cell(row=r + 1, column=c).value
                    if isinstance(v, (int, float)):
                        subs[sub_lbl] = v
            tv = ws.cell(row=r + 1, column=1).value
            if isinstance(tv, (int, float)):
                result["TotalHeuresPayees"] = tv
            result.update(subs)
    return result if len(result) > 1 else {}


# ----------------------------------------------------------------------------
# CHARGEMENT FICHIER (detection auto weekly vs monthly)
# ----------------------------------------------------------------------------
def load_workbook(file_bytes, filename, month=None, year=None, deep_month=False):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True,
                                 keep_vba=filename.lower().endswith(".xlsm"))
    sheet_names = wb.sheetnames
    day_sheets = sorted([s for s in sheet_names if s.strip().isdigit()],
                         key=lambda x: int(x))
    mode = "monthly" if ("All month" in sheet_names or day_sheets) else "weekly"

    records_all, facts_all, trend_df = pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    attendance_df = pd.DataFrame()

    if mode == "monthly":
        if "All month" in sheet_names:
            trend_df = parse_all_month_sheet(wb["All month"])

        if day_sheets and month and year:
            att_rows = []
            rec_list, fact_list = [], []
            for s in day_sheets:
                try:
                    d = date(int(year), int(month), int(s))
                except ValueError:
                    continue
                summ = parse_daily_summary(wb[s], fixed_date=d)
                if summ:
                    att_rows.append(summ)
                if deep_month:
                    rdf, fdf = parse_sheet_tidy(wb[s], fixed_date=d)
                    if not rdf.empty:
                        rec_list.append(rdf)
                    if not fdf.empty:
                        fact_list.append(fdf)
            if att_rows:
                attendance_df = pd.DataFrame(att_rows)
                attendance_df = attendance_df.rename(columns={"Act": "Actif"})
            if rec_list:
                records_all = pd.concat(rec_list, ignore_index=True)
            if fact_list:
                facts_all = pd.concat(fact_list, ignore_index=True)
    else:
        target_sheet = "Data En" if "Data En" in sheet_names else sheet_names[0]
        records_all, facts_all = parse_sheet_tidy(wb[target_sheet])

    return {
        "mode": mode, "sheet_names": sheet_names, "day_sheets": day_sheets,
        "records": records_all, "facts": facts_all, "trend": trend_df,
        "attendance": attendance_df,
    }


# ----------------------------------------------------------------------------
# ANALYTICS
# ----------------------------------------------------------------------------
def pareto(df, group_col, value_col="DT_min"):
    if df.empty:
        return pd.DataFrame(columns=[group_col, value_col, "Cumul_%"])
    g = df.groupby(group_col, dropna=True)[value_col].sum().sort_values(ascending=False).reset_index()
    total = g[value_col].sum()
    g["Part_%"] = (g[value_col] / total * 100).round(1) if total else 0
    g["Cumul_%"] = g["Part_%"].cumsum().round(1)
    return g


def comment_word_freq(facts_df, top_n=20):
    text = " ".join(str(c) for c in facts_df.get("Comment", pd.Series(dtype=str)).dropna())
    text = re.sub(r'\d+["\']', " ", text)
    words = re.findall(r"[A-Za-zÀ-ÿ]{3,}", text.lower())
    words = [w for w in words if w not in STOP_WORDS]
    return Counter(words).most_common(top_n)


def build_alerts(trend_cat_df, threshold_ratio=1.0):
    """Compare le %DT reel vs la cible (colonne Target) sur la feuille recap
    mensuelle et retourne les depassements tries par ecart decroissant."""
    if trend_cat_df.empty or "Target" not in trend_cat_df.columns:
        return pd.DataFrame(columns=["Category", "Day", "PctDT", "Target", "Ecart_pts"])
    df = trend_cat_df.dropna(subset=["Target"]).copy()
    df = df[df["PctDT"] > df["Target"] * threshold_ratio]
    df["Ecart_pts"] = ((df["PctDT"] - df["Target"]) * 100).round(2)
    df["PctDT"] = (df["PctDT"] * 100).round(2)
    df["Target"] = (df["Target"] * 100).round(2)
    return df[["Category", "Day", "PctDT", "Target", "Ecart_pts"]].sort_values(
        "Ecart_pts", ascending=False).reset_index(drop=True)


def build_executive_summary(kpis, cat_pareto, sub_pareto, shift_pareto, alerts_df, attendance_df, dt_unit):
    """Genere un court resume en francais, pret a coller dans un mail/rapport,
    a partir des indicateurs deja calcules (pas d'appel externe)."""
    lines = []
    total = kpis.get(f"Total arrets analyses ({dt_unit})")
    lines.append(f"Sur la periode analysee, le volume total d'arrets s'eleve a {total} ({dt_unit}).")

    if not cat_pareto.empty:
        top = cat_pareto.iloc[0]
        lines.append(f"La categorie « {top['Category']} » concentre a elle seule {top['Part_%']}% des arrets"
                      + (f" (top 2 categories = {cat_pareto.iloc[:2]['Part_%'].sum():.1f}% du total)."
                         if len(cat_pareto) > 1 else "."))
    if not sub_pareto.empty:
        top_sub = sub_pareto.iloc[0]
        cause_lbl = top_sub.get("SubCause") or "-"
        lines.append(f"La cause la plus frequente est « {cause_lbl} » (categorie {top_sub['Category']}).")

    if not shift_pareto.empty and len(shift_pareto) > 1:
        worst = shift_pareto.iloc[0]
        lines.append(f"L'equipe/poste le plus impacte est « {worst['SH']} » avec {worst['Part_%']}% des arrets — "
                      "un point a investiguer en priorite (formation, effectif, consignes).")

    if not alerts_df.empty:
        n_alerts = len(alerts_df)
        worst_alert = alerts_df.iloc[0]
        lines.append(f"{n_alerts} depassement(s) d'objectif detecte(s), le plus marquant sur "
                      f"« {worst_alert['Category']} » (jour {int(worst_alert['Day'])}) avec un ecart de "
                      f"{worst_alert['Ecart_pts']} points au-dessus de la cible.")

    if not attendance_df.empty:
        cols = [c for c in ("Actif", "CTP", "ABS", "Pré", "Pre") if c in attendance_df.columns]
        if "ABS" in attendance_df.columns and "Actif" in attendance_df.columns:
            abs_rate = (attendance_df["ABS"].sum() / attendance_df[cols].sum().sum() * 100) if cols else None
            if abs_rate is not None:
                lines.append(f"Le taux d'absenteisme moyen sur la periode est d'environ {abs_rate:.1f}% "
                              "des heures payees.")

    lines.append("Voir les onglets Pareto / Equipes / Alertes pour le detail chiffre, "
                  "et le Plan d'action pour les actions proposees.")
    return " ".join(lines)


def build_action_plan(cat_pareto, sub_pareto, top_n=6):
    rows = []
    for _, row in cat_pareto.head(top_n).iterrows():
        cat = row["Category"]
        sub_rows = sub_pareto[sub_pareto["Category"] == cat] if "Category" in sub_pareto.columns else pd.DataFrame()
        top_cause = sub_rows.iloc[0]["SubCause"] if not sub_rows.empty else "-"
        rows.append({
            "Categorie": cat,
            "Cause principale": top_cause,
            "Impact (min)": round(row["DT_min"], 1),
            "Part (%)": row["Part_%"],
            "Action proposee": ACTION_TEMPLATES.get(cat, "A definir avec l'equipe concernee."),
            "Pilote 5M": MAPPING_5M.get(cat, "Autre"),
            "Responsable": "",
            "Delai": "",
            "Statut": "A planifier",
        })
    return pd.DataFrame(rows)


def build_escalation_notes(cat_pareto, sub_pareto, dt_unit="min", period_label="la periode analysee", top_n=5):
    """Genere, pour chaque departement externe responsable d'une part des
    arrets de Production, une note d'escalade prete a copier-coller/envoyer
    (objet + corps de message chiffre). C'est le coeur de l'outil : la
    Production ne repare pas elle-meme, elle doit prouver et escalader."""
    notes = []
    if cat_pareto.empty:
        return notes
    for _, row in cat_pareto.head(top_n).iterrows():
        cat = row["Category"]
        dept = DEPARTMENT_LABELS.get(cat, cat)
        sub_rows = sub_pareto[sub_pareto["Category"] == cat] if "Category" in sub_pareto.columns else pd.DataFrame()
        top_causes = sub_rows.head(3)["SubCause"].tolist() if not sub_rows.empty else []
        causes_txt = ", ".join(str(c) for c in top_causes) if top_causes else "detail non disponible dans ce fichier"

        subject = f"[Arrets Production] {dept} — {row['Part_%']}% des arrets sur {period_label}"
        body = (
            f"Bonjour,\n\n"
            f"Sur {period_label}, le departement {dept} est a l'origine de {row['Part_%']}% "
            f"des arrets de production, soit {round(row['DT_min'], 1)} {dt_unit}.\n"
            f"Principales causes identifiees : {causes_txt}.\n\n"
            f"Merci de prioriser une action corrective de votre cote. "
            f"Restons disponibles pour echanger sur le detail (Pareto/comment. joint).\n\n"
            f"Cordialement,\nProduction"
        )
        notes.append({
            "Departement": dept, "Categorie_source": cat, "Impact": round(row["DT_min"], 1),
            "Part_%": row["Part_%"], "Causes_principales": causes_txt,
            "Objet": subject, "Message": body,
        })
    return notes


# ----------------------------------------------------------------------------
# EXPORT EXCEL
# ----------------------------------------------------------------------------
def style_header(ws, row, ncols, fill="0B3D91"):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(color="FFFFFF", bold=True, name="Arial", size=11)
        cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(*(Side(style="thin", color="CCCCCC"),) * 4)


def autosize(ws):
    for col in ws.columns:
        length = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(length + 3, 10), 45)


def write_df(ws, df, start_row=1, title=None, fill="0B3D91"):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=13, color=PRIMARY.replace("#", ""))
        r += 2
    for j, col in enumerate(df.columns, start=1):
        ws.cell(row=r, column=j, value=str(col))
    style_header(ws, r, len(df.columns), fill)
    header_row = r
    for i, row in enumerate(df.itertuples(index=False), start=1):
        for j, val in enumerate(row, start=1):
            cell = ws.cell(row=header_row + i, column=j, value=val)
            cell.font = Font(name="Arial", size=10)
            cell.border = Border(*(Side(style="thin", color="EEEEEE"),) * 4)
    return header_row, header_row + len(df)


def generate_excel_report(kpis, cat_pareto, sub_pareto, eq_pareto, trend_df, action_plan, mode,
                           exec_summary="", shift_pareto=None, project_pareto=None,
                           alerts_df=None, attendance_df=None, escalation_notes=None):
    shift_pareto = shift_pareto if shift_pareto is not None else pd.DataFrame()
    project_pareto = project_pareto if project_pareto is not None else pd.DataFrame()
    alerts_df = alerts_df if alerts_df is not None else pd.DataFrame()
    attendance_df = attendance_df if attendance_df is not None else pd.DataFrame()
    escalation_notes = escalation_notes if escalation_notes is not None else []

    wb = openpyxl.Workbook()

    # --- Résumé ---
    ws = wb.active
    ws.title = "Resume"
    ws["A1"] = "RAPPORT AUTOMATIQUE - ARRETS DE PRODUCTION"
    ws["A1"].font = Font(bold=True, size=16, color="0B3D91")
    ws["A2"] = f"Genere le {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws["A2"].font = Font(italic=True, size=10, color="666666")
    r = 4
    for label, val in kpis.items():
        ws.cell(row=r, column=1, value=label).font = Font(bold=True, name="Arial", size=11)
        ws.cell(row=r, column=2, value=val).font = Font(name="Arial", size=11, color="0B3D91")
        r += 1
    if exec_summary:
        r += 1
        ws.cell(row=r, column=1, value="Resume executif").font = Font(bold=True, size=12, color="0B3D91")
        r += 1
        ws.cell(row=r, column=1, value=exec_summary).font = Font(name="Arial", size=10)
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        ws.row_dimensions[r].height = 90
    autosize(ws)

    # --- Pareto catégories ---
    ws2 = wb.create_sheet("Pareto Categories")
    hr, end = write_df(ws2, cat_pareto, title="Pareto par categorie de panne")
    if not cat_pareto.empty:
        chart = BarChart()
        chart.title = "Pareto des categories"
        chart.y_axis.title = "Volume"
        data = Reference(ws2, min_col=2, min_row=hr, max_row=end)
        cats = Reference(ws2, min_col=1, min_row=hr + 1, max_row=end)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        line = LineChart()
        data2 = Reference(ws2, min_col=4, min_row=hr, max_row=end)
        line.add_data(data2, titles_from_data=True)
        line.y_axis.axId = 200
        line.y_axis.title = "Cumul %"
        chart += line
        ws2.add_chart(chart, f"G{hr}")
    autosize(ws2)

    # --- Pareto causes détaillées ---
    ws3 = wb.create_sheet("Pareto Causes")
    write_df(ws3, sub_pareto, title="Pareto detaille par sous-cause")
    autosize(ws3)

    # --- Pareto équipements / projets ---
    ws4 = wb.create_sheet("Pareto Equip. Projets")
    hr4, end4 = write_df(ws4, eq_pareto, title="Pareto par equipement / ligne")
    if not eq_pareto.empty:
        chart = BarChart()
        chart.title = "Top equipements impactes"
        data = Reference(ws4, min_col=2, min_row=hr4, max_row=min(end4, hr4 + 15))
        cats = Reference(ws4, min_col=1, min_row=hr4 + 1, max_row=min(end4, hr4 + 15))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        ws4.add_chart(chart, f"F{hr4}")
    if not project_pareto.empty:
        hr4b, end4b = write_df(ws4, project_pareto, start_row=end4 + 4, title="Pareto par projet / ASS")
    autosize(ws4)

    # --- Equipes / postes + Présences ---
    if not shift_pareto.empty or not attendance_df.empty:
        ws7 = wb.create_sheet("Equipes et Presences")
        next_row = 1
        if not shift_pareto.empty:
            hr7, end7 = write_df(ws7, shift_pareto, start_row=next_row, title="Pareto par equipe / poste (SH)")
            next_row = end7 + 4
        if not attendance_df.empty:
            write_df(ws7, attendance_df, start_row=next_row, title="Heures payees / presences par jour")
        autosize(ws7)

    # --- Alertes cible vs réel ---
    if not alerts_df.empty:
        ws8 = wb.create_sheet("Alertes Objectifs")
        write_df(ws8, alerts_df, title="Depassements Cible vs Reel (%DT)", fill="D64545")
        autosize(ws8)

    # --- Tendance ---
    if not trend_df.empty:
        ws5 = wb.create_sheet("Tendance")
        write_df(ws5, trend_df, title="Evolution journaliere")
        autosize(ws5)

    # --- Notes d'escalade par departement ---
    if escalation_notes:
        ws9 = wb.create_sheet("Escalade Departements")
        esc_df = pd.DataFrame([{k: v for k, v in n.items() if k != "Message"} for n in escalation_notes])
        hr9, end9 = write_df(ws9, esc_df, title="Responsabilite par departement externe (a escalader)", fill="D64545")
        r9 = end9 + 3
        ws9.cell(row=r9, column=1, value="Messages prets a envoyer").font = Font(bold=True, size=12, color="0B3D91")
        r9 += 1
        for note in escalation_notes:
            ws9.cell(row=r9, column=1, value=f"Objet : {note['Objet']}").font = Font(bold=True, size=10)
            r9 += 1
            ws9.cell(row=r9, column=1, value=note["Message"]).font = Font(size=10)
            ws9.cell(row=r9, column=1).alignment = Alignment(wrap_text=True, vertical="top")
            ws9.merge_cells(start_row=r9, start_column=1, end_row=r9, end_column=6)
            ws9.row_dimensions[r9].height = 110
            r9 += 2
        autosize(ws9)

    # --- Plan d'action ---
    ws6 = wb.create_sheet("Plan d'action")
    write_df(ws6, action_plan, title="Plan d'action propose (a valider en equipe)", fill="F2A900")
    autosize(ws6)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


