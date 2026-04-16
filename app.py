"""
RenovScan Pro - Application de chiffrage de chantiers de rénovation
Streamlit desktop app pour marchand de biens.
"""
import json
import io
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

APP_DIR = Path(__file__).parent
GEO_FILE = APP_DIR / "geography_index.json"
PRICES_FILE = APP_DIR / "prices.json"

NIVEAUX = ["bas", "moyen", "haut", "division"]
NIVEAUX_LABELS = {
    "bas": "Bas de gamme",
    "moyen": "Moyen de gamme",
    "haut": "Haut de gamme",
    "division": "Division (lots)",
}

SCENARIOS_DEFAULTS = [
    {"nom": "Révision légère", "niveau": "bas", "couleur": "#2ECC71"},
    {"nom": "Rénovation lourde", "niveau": "moyen", "couleur": "#3498DB"},
    {"nom": "Division", "niveau": "division", "couleur": "#E74C3C"},
]


# =============================================================================
# Chargement des données
# =============================================================================
@st.cache_data
def load_geography() -> dict:
    with open(GEO_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


@st.cache_data
def load_prices() -> dict:
    with open(PRICES_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


# =============================================================================
# Logique de calcul
# =============================================================================
def resolve_coefficient(geo: dict, ville: str, zone_manuelle: str | None) -> tuple[float, str]:
    """Retourne (coefficient, libellé source) selon ville ou zone manuelle."""
    villes = geo["villes"]
    ville_norm = ville.strip().lower() if ville else ""
    for nom, data in villes.items():
        if nom.lower() == ville_norm:
            return data["coefficient"], f"{nom} (zone Pinel {data['zone']})"
    if zone_manuelle:
        z = geo["_metadata"]["zones_manuelles"].get(zone_manuelle)
        if z:
            return z["coefficient"], f"Zone manuelle {zone_manuelle}"
    return 1.0, "Base nationale (ville inconnue)"


def compute_line_total(
    prix_unitaire: float,
    quantite: float,
    coef_localite: float,
    coef_acces: float,
) -> float:
    """Applique coefficients localité + difficulté d'accès sur une ligne."""
    return prix_unitaire * quantite * coef_localite * (1 + coef_acces)


def build_postes_rows(prices: dict) -> list[dict]:
    """Aplatit le catalogue en lignes activables pour chaque catégorie."""
    rows = []
    for famille_key, famille_label in [("interieur", "Intérieur"), ("exterieur", "Extérieurs")]:
        famille = prices[famille_key]
        for categorie, postes in famille.items():
            for poste_key, poste in postes.items():
                rows.append({
                    "famille": famille_label,
                    "categorie": categorie,
                    "poste_key": poste_key,
                    "label": poste.get("description", poste_key),
                    "unite": poste["unite"],
                    "prix": {n: poste[n] for n in NIVEAUX},
                })
    return rows


def compute_scenario(
    postes_state: dict,
    scenario: dict,
    coef_localite: float,
    coef_acces: float,
    forfait_evac: float,
    marge_securite: float,
    prices: dict,
) -> dict:
    """Calcule le total d'un scénario avec toutes les majorations."""
    niveau = scenario["niveau"]
    lignes = []
    sous_total = 0.0

    for poste_id, state in postes_state.items():
        if not state["actif"]:
            continue
        qte = state["quantite"]
        if qte <= 0:
            continue

        pu_ref = state["prix_par_niveau"][niveau]
        pu = state["prix_force"] if state["prix_force"] is not None else pu_ref
        ligne_total = compute_line_total(pu, qte, coef_localite, coef_acces)
        sous_total += ligne_total
        lignes.append({
            "Famille": state["famille"],
            "Catégorie": state["categorie"].replace("_", " ").title(),
            "Poste": state["label"],
            "Qté": qte,
            "Unité": state["unite"],
            "PU HT (€)": round(pu, 2),
            "Coef. loc.": coef_localite,
            "Total HT (€)": round(ligne_total, 2),
        })

    total_avec_evac = sous_total + forfait_evac
    total_avec_marge = total_avec_evac * (1 + marge_securite)
    tva = total_avec_marge * prices["_metadata"]["tva"]
    total_ttc = total_avec_marge + tva

    return {
        "nom": scenario["nom"],
        "niveau": niveau,
        "lignes": lignes,
        "sous_total_ht": sous_total,
        "forfait_evacuation": forfait_evac,
        "marge_securite_eur": total_avec_evac * marge_securite,
        "total_ht": total_avec_marge,
        "tva": tva,
        "total_ttc": total_ttc,
    }


# =============================================================================
# Exports
# =============================================================================
def build_excel_export(scenarios: list[dict], meta: dict) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame([meta]).to_excel(writer, sheet_name="Projet", index=False)
        synth = pd.DataFrame([
            {
                "Scénario": s["nom"],
                "Niveau": NIVEAUX_LABELS[s["niveau"]],
                "Sous-total HT": round(s["sous_total_ht"], 2),
                "Évacuation": round(s["forfait_evacuation"], 2),
                "Marge sécurité": round(s["marge_securite_eur"], 2),
                "Total HT": round(s["total_ht"], 2),
                "TVA": round(s["tva"], 2),
                "Total TTC": round(s["total_ttc"], 2),
            }
            for s in scenarios
        ])
        synth.to_excel(writer, sheet_name="Synthèse", index=False)
        for s in scenarios:
            df = pd.DataFrame(s["lignes"])
            sheet = s["nom"][:31]
            if df.empty:
                df = pd.DataFrame([{"info": "Aucun poste activé"}])
            df.to_excel(writer, sheet_name=sheet, index=False)
    return buffer.getvalue()


def build_pdf_export(scenarios: list[dict], meta: dict) -> bytes:
    """Génération PDF via reportlab (fallback texte si indispo)."""
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import (
            SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak,
        )
    except ImportError:
        txt = f"RenovScan Pro - Chiffrage\n{meta}\n\n"
        for s in scenarios:
            txt += f"\n=== {s['nom']} ===\nTotal HT: {s['total_ht']:.2f} €\nTotal TTC: {s['total_ttc']:.2f} €\n"
        return txt.encode("utf-8")

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, title="RenovScan Pro")
    styles = getSampleStyleSheet()
    story = []
    story.append(Paragraph("<b>RenovScan Pro — Chiffrage chantier</b>", styles["Title"]))
    story.append(Spacer(1, 12))
    for k, v in meta.items():
        story.append(Paragraph(f"<b>{k}:</b> {v}", styles["Normal"]))
    story.append(Spacer(1, 18))

    synth_data = [["Scénario", "Niveau", "Sous-total HT", "Total HT", "Total TTC"]]
    for s in scenarios:
        synth_data.append([
            s["nom"], NIVEAUX_LABELS[s["niveau"]],
            f"{s['sous_total_ht']:.0f} €",
            f"{s['total_ht']:.0f} €",
            f"{s['total_ttc']:.0f} €",
        ])
    t = Table(synth_data, hAlign="LEFT")
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#34495E")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
    ]))
    story.append(Paragraph("<b>Synthèse des scénarios</b>", styles["Heading2"]))
    story.append(t)
    story.append(PageBreak())

    for s in scenarios:
        story.append(Paragraph(f"<b>{s['nom']} — {NIVEAUX_LABELS[s['niveau']]}</b>", styles["Heading2"]))
        if s["lignes"]:
            cols = ["Famille", "Poste", "Qté", "Unité", "PU HT (€)", "Total HT (€)"]
            data = [cols] + [[str(row[c]) for c in cols] for row in s["lignes"]]
            tbl = Table(data, hAlign="LEFT", repeatRows=1)
            tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#ECF0F1")),
                ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
            ]))
            story.append(tbl)
        story.append(Spacer(1, 12))
        story.append(Paragraph(f"Total HT: <b>{s['total_ht']:.2f} €</b> — TTC: <b>{s['total_ttc']:.2f} €</b>", styles["Normal"]))
        story.append(PageBreak())

    doc.build(story)
    return buf.getvalue()


# =============================================================================
# Interface Streamlit
# =============================================================================
def init_session_state(postes_rows: list[dict]):
    if "postes_state" not in st.session_state:
        st.session_state.postes_state = {}
    for row in postes_rows:
        pid = f"{row['famille']}|{row['categorie']}|{row['poste_key']}"
        if pid not in st.session_state.postes_state:
            st.session_state.postes_state[pid] = {
                "famille": row["famille"],
                "categorie": row["categorie"],
                "label": row["label"],
                "unite": row["unite"],
                "prix_par_niveau": row["prix"],
                "actif": False,
                "quantite": 0.0,
                "prix_force": None,
            }


def sidebar_controls(geo: dict, prices: dict) -> dict:
    st.sidebar.title("RenovScan Pro")
    st.sidebar.caption("Chiffrage marchand de biens • Base 2026")

    st.sidebar.header("Projet")
    nom_projet = st.sidebar.text_input("Nom du projet", value="Bien X — Rue Y")
    adresse = st.sidebar.text_input("Adresse", value="")
    surface = st.sidebar.number_input("Surface totale (m²)", min_value=0.0, value=80.0, step=5.0)

    st.sidebar.header("Localisation")
    villes_list = sorted(geo["villes"].keys())
    ville = st.sidebar.selectbox(
        "Ville",
        options=[""] + villes_list,
        index=0,
        help="Sélectionnez une ville du référentiel ou laissez vide pour choisir une zone manuelle.",
    )
    zone_manuelle = None
    if not ville:
        zone_manuelle = st.sidebar.radio(
            "Zone manuelle (ville inconnue)",
            options=["A", "B", "C"],
            format_func=lambda z: geo["_metadata"]["zones_manuelles"][z]["label"],
            horizontal=True,
        )
    coef_localite, source_coef = resolve_coefficient(geo, ville, zone_manuelle)
    st.sidebar.metric("Coefficient localité", f"×{coef_localite:.2f}", help=source_coef)

    st.sidebar.header("Variables métier")
    acces_difficile = st.sidebar.toggle("Difficulté d'accès (+15%)", value=False)
    acces_extreme = st.sidebar.toggle("Accès extrême (+25%)", value=False)
    evac_complexe = st.sidebar.toggle("Évacuation gravats complexe", value=False)

    coef_acces = 0.0
    if acces_difficile:
        coef_acces += prices["variables_metier"]["difficulte_acces"]["coefficient_defaut"]
    if acces_extreme:
        coef_acces += prices["variables_metier"]["difficulte_acces_extreme"]["coefficient_defaut"]

    marge = st.sidebar.slider(
        "Marge de sécurité (imprévus)",
        min_value=0.0, max_value=0.30,
        value=prices["variables_metier"]["marge_securite_defaut"]["coefficient_defaut"],
        step=0.01, format="%.2f",
    )

    st.sidebar.header("Scénarios comparés")
    scenarios = []
    for i, default in enumerate(SCENARIOS_DEFAULTS):
        with st.sidebar.expander(f"Scénario {i+1}", expanded=(i == 0)):
            nom = st.text_input(f"Nom #{i+1}", value=default["nom"], key=f"sc_nom_{i}")
            niv = st.selectbox(
                f"Niveau #{i+1}",
                options=NIVEAUX,
                format_func=lambda n: NIVEAUX_LABELS[n],
                index=NIVEAUX.index(default["niveau"]),
                key=f"sc_niv_{i}",
            )
            scenarios.append({"nom": nom, "niveau": niv, "couleur": default["couleur"]})

    return {
        "nom_projet": nom_projet,
        "adresse": adresse,
        "surface": surface,
        "ville": ville or f"Zone {zone_manuelle}",
        "coef_localite": coef_localite,
        "source_coef": source_coef,
        "coef_acces": coef_acces,
        "evac_complexe": evac_complexe,
        "marge": marge,
        "scenarios": scenarios,
    }


def render_postes_tab(postes_rows: list[dict], ctx: dict):
    """Tableau ON/OFF par famille/catégorie avec modulation manuelle."""
    familles = {}
    for row in postes_rows:
        familles.setdefault(row["famille"], {}).setdefault(row["categorie"], []).append(row)

    niveau_affichage = ctx["scenarios"][0]["niveau"]
    st.caption(
        f"Prix affichés pour niveau de référence : **{NIVEAUX_LABELS[niveau_affichage]}** "
        f"(scénario 1). Le coefficient de localité (×{ctx['coef_localite']:.2f}) n'est pas encore appliqué ici."
    )

    for famille, categories in familles.items():
        st.subheader(f"🏠 {famille}" if famille == "Intérieur" else f"🌳 {famille}")
        tabs = st.tabs([cat.replace("_", " ").title() for cat in categories.keys()])
        for tab, (cat_name, postes) in zip(tabs, categories.items()):
            with tab:
                for row in postes:
                    pid = f"{row['famille']}|{row['categorie']}|{row['poste_key']}"
                    state = st.session_state.postes_state[pid]
                    prix_ref = state["prix_par_niveau"][niveau_affichage]

                    col_act, col_lbl, col_qte, col_pu, col_force = st.columns([0.8, 4, 1.5, 1.5, 1.5])
                    with col_act:
                        state["actif"] = st.checkbox(
                            "ON", value=state["actif"], key=f"act_{pid}", label_visibility="collapsed",
                        )
                    with col_lbl:
                        st.markdown(f"**{row['label']}**")
                        st.caption(f"Unité : {row['unite']} — Réf. {niveau_affichage} : {prix_ref:.0f} €")
                    with col_qte:
                        state["quantite"] = st.number_input(
                            "Qté", min_value=0.0, value=float(state["quantite"]),
                            step=1.0, key=f"qte_{pid}", label_visibility="collapsed",
                        )
                    with col_pu:
                        st.text(f"{prix_ref:.0f} €/{row['unite']}")
                    with col_force:
                        forcer = st.checkbox("Forcer PU", key=f"force_chk_{pid}", value=state["prix_force"] is not None)
                        if forcer:
                            state["prix_force"] = st.number_input(
                                "PU forcé", min_value=0.0,
                                value=float(state["prix_force"] if state["prix_force"] is not None else prix_ref),
                                step=5.0, key=f"force_val_{pid}", label_visibility="collapsed",
                            )
                        else:
                            state["prix_force"] = None


def render_comparison_tab(scenarios_results: list[dict], ctx: dict):
    """Affichage côte à côte des 3 scénarios."""
    cols = st.columns(len(scenarios_results))
    for col, result, sc_def in zip(cols, scenarios_results, ctx["scenarios"]):
        with col:
            st.markdown(
                f"<div style='background:{sc_def['couleur']};padding:10px;border-radius:8px;"
                f"color:white;text-align:center;'><b>{result['nom']}</b><br/>"
                f"<small>{NIVEAUX_LABELS[result['niveau']]}</small></div>",
                unsafe_allow_html=True,
            )
            st.metric("Sous-total HT", f"{result['sous_total_ht']:,.0f} €".replace(",", " "))
            st.metric("Évacuation", f"{result['forfait_evacuation']:,.0f} €".replace(",", " "))
            st.metric("Marge sécurité", f"{result['marge_securite_eur']:,.0f} €".replace(",", " "))
            st.metric("Total HT", f"{result['total_ht']:,.0f} €".replace(",", " "))
            st.metric("TVA", f"{result['tva']:,.0f} €".replace(",", " "))
            st.metric("**TOTAL TTC**", f"{result['total_ttc']:,.0f} €".replace(",", " "))
            if ctx["surface"] > 0:
                st.caption(f"≈ {result['total_ttc'] / ctx['surface']:,.0f} €/m² TTC".replace(",", " "))

    st.divider()
    st.subheader("Graphe comparatif")
    df_graph = pd.DataFrame([
        {"Scénario": r["nom"], "Total HT": r["total_ht"], "Total TTC": r["total_ttc"]}
        for r in scenarios_results
    ]).set_index("Scénario")
    st.bar_chart(df_graph)

    st.subheader("Détail du scénario principal")
    main_result = scenarios_results[0]
    if main_result["lignes"]:
        st.dataframe(pd.DataFrame(main_result["lignes"]), use_container_width=True, hide_index=True)
    else:
        st.info("Aucun poste activé. Activez des postes dans l'onglet Saisie.")


def main():
    st.set_page_config(page_title="RenovScan Pro", page_icon="🏗️", layout="wide")
    geo = load_geography()
    prices = load_prices()
    postes_rows = build_postes_rows(prices)
    init_session_state(postes_rows)

    ctx = sidebar_controls(geo, prices)

    st.title("🏗️ RenovScan Pro")
    st.caption(
        f"Projet **{ctx['nom_projet']}** • {ctx['ville']} • "
        f"Coef. localité ×{ctx['coef_localite']:.2f} ({ctx['source_coef']}) • "
        f"Surface {ctx['surface']:.0f} m²"
    )

    tabs = st.tabs(["🧮 Saisie postes", "📊 Comparateur scénarios", "📤 Export"])

    with tabs[0]:
        render_postes_tab(postes_rows, ctx)

    niveau_evac = ctx["scenarios"][0]["niveau"]
    forfait_evac = (
        prices["variables_metier"]["evacuation_gravats_forfait"][niveau_evac]
        if ctx["evac_complexe"] else 0.0
    )
    scenarios_results = [
        compute_scenario(
            st.session_state.postes_state,
            sc,
            ctx["coef_localite"],
            ctx["coef_acces"],
            (
                prices["variables_metier"]["evacuation_gravats_forfait"][sc["niveau"]]
                if ctx["evac_complexe"] else 0.0
            ),
            ctx["marge"],
            prices,
        )
        for sc in ctx["scenarios"]
    ]

    with tabs[1]:
        render_comparison_tab(scenarios_results, ctx)

    with tabs[2]:
        meta = {
            "Projet": ctx["nom_projet"],
            "Adresse": ctx["adresse"],
            "Ville": ctx["ville"],
            "Surface": f"{ctx['surface']:.0f} m²",
            "Coef. localité": f"×{ctx['coef_localite']:.2f}",
            "Coef. accès": f"+{ctx['coef_acces']*100:.0f}%",
            "Marge sécurité": f"{ctx['marge']*100:.0f}%",
            "Date": datetime.now().strftime("%Y-%m-%d %H:%M"),
        }
        c1, c2 = st.columns(2)
        with c1:
            xls = build_excel_export(scenarios_results, meta)
            st.download_button(
                "📥 Télécharger Excel",
                data=xls,
                file_name=f"renovscan_{datetime.now():%Y%m%d_%H%M}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with c2:
            pdf = build_pdf_export(scenarios_results, meta)
            st.download_button(
                "📥 Télécharger PDF",
                data=pdf,
                file_name=f"renovscan_{datetime.now():%Y%m%d_%H%M}.pdf",
                mime="application/pdf",
            )
        st.json(meta)


if __name__ == "__main__":
    main()
