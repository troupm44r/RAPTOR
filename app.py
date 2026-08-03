import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
from matplotlib import rcParams

# ==========================================
# CONFIGURATION
# ==========================================
st.set_page_config(page_title="ORGC Analytics", layout="wide")
rcParams['font.family'] = 'DejaVu Sans'

COLONNES = {
    "annee": "Campagne", "modalite": "Pratique", "technicien": "Technicien",
    "dpt": "Dpt", "secteur": "Secteur", "commune": "Commune",
    "sol": "Type sol", "systeme": "Système", "culture": "Culture",
    "rdt": "Rdt net(q/ha)", "proteine": "protéine", "ps": "PS",
    "calibrage": "calibrage", "remarque": "remarque",
}

# Thème vert
VERT_FONCE  = "#166534"
VERT_MED    = "#16a34a"
VERT_CLAIR  = "#dcfce7"
VERT_BORDER = "#bbf7d0"

st.markdown(f"""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap');
    html, body, [class*="css"] {{ font-family: 'Inter', sans-serif; }}
    .stApp {{ background-color: #f0fdf4; }}

    /* Header natif Streamlit coloré en vert */
    header[data-testid="stHeader"] {{
        background: linear-gradient(90deg, {VERT_FONCE} 0%, {VERT_MED} 100%) !important;
        box-shadow: 0 3px 8px rgba(0,0,0,0.2) !important;
        height: 3.5rem !important;
    }}
    /* Icônes du header en blanc */
    header[data-testid="stHeader"] button,
    header[data-testid="stHeader"] svg {{ color: white !important; fill: white !important; }}

    /* Titre fixe collé au header */
    .app-title {{
        background: linear-gradient(90deg, {VERT_FONCE} 0%, {VERT_MED} 100%);
        color: white; font-size: 1.15rem; font-weight: 700;
        padding: 0.6rem 1.5rem; margin: 0 0 1rem 0;
        box-shadow: 0 2px 6px rgba(0,0,0,0.12);
    }}

    /* Panels compacts */
    .panel {{
        background: white; border-radius: 8px; padding: 0.9rem 1rem;
        margin-bottom: 0.7rem; box-shadow: 0 1px 4px rgba(0,0,0,0.07);
        border: 1px solid {VERT_BORDER};
    }}
    .panel-title {{
        color: {VERT_FONCE}; font-size: 0.85rem; font-weight: 700;
        margin-bottom: 0.5rem; padding-bottom: 0.35rem;
        border-bottom: 2px solid {VERT_MED};
        text-transform: uppercase; letter-spacing: 0.03em;
    }}

    /* Stats box verte */
    .stats-box {{
        background: linear-gradient(135deg, #f0fdf4 0%, {VERT_CLAIR} 100%);
        border-radius: 8px; padding: 0.9rem 1rem;
        border-left: 4px solid {VERT_MED}; font-size: 0.92rem;
        color: #14532d; margin: 0.5rem 0;
    }}

    /* Bouton vert */
    .stButton > button {{
        background: linear-gradient(90deg, {VERT_MED} 0%, {VERT_FONCE} 100%) !important;
        color: white !important; border: none !important; border-radius: 6px !important;
        padding: 0.45rem 1rem !important; font-weight: 600 !important;
        font-size: 0.88rem !important; width: 100% !important;
        margin-top: 0.3rem !important;
    }}

    /* Espacement général */
    .block-container {{ padding-top: 0 !important; padding-left: 1.5rem !important;
                        padding-right: 1.5rem !important; padding-bottom: 1rem !important; }}
    div[data-testid="stVerticalBlock"] > div {{ gap: 0rem !important; }}
    .stMarkdown p {{ margin-bottom: 0.2rem !important; }}
    .stMultiSelect {{ margin-bottom: 0.1rem !important; }}

    /* Multiselect couleur verte */
    .stMultiSelect [data-baseweb="tag"] {{
        background-color: {VERT_MED} !important;
    }}
    div[data-baseweb="select"] > div:first-child {{
        border-color: {VERT_BORDER} !important;
    }}
    div[data-baseweb="select"] > div:first-child:focus-within {{
        border-color: {VERT_MED} !important;
        box-shadow: 0 0 0 2px {VERT_BORDER} !important;
    }}

    /* Caption plus petite */
    .stCaption {{ font-size: 0.72rem !important; color: #6b7280 !important;
                  margin-top: 0 !important; margin-bottom: 0.1rem !important; }}

    /* Réduire padding des columns */
    [data-testid="column"] {{ padding: 0 0.3rem !important; }}
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="app-title">🌿 ORGC Analytics — Dashboard Professionnel</div>', unsafe_allow_html=True)

# ==========================================
# CHARGEMENT
# ==========================================
@st.cache_data
def load_data():
    try:
        df = pd.read_excel("synthese ORGC 2024-25.xlsx", sheet_name="BDD épurée")
        df.columns = [str(c).strip() for c in df.columns]
        colonnes_vitales = ["annee", "modalite", "commune", "culture", "rdt"]
        manquantes = [COLONNES[k] for k in colonnes_vitales if COLONNES[k] not in df.columns]
        if manquantes:
            st.error(f"❌ Colonnes introuvables : {', '.join(manquantes)}")
            return None
        for col_key, col_name in COLONNES.items():
            if col_name in df.columns and col_key != "rdt":
                df[col_name] = df[col_name].astype(str).str.strip()
        df[COLONNES["rdt"]] = pd.to_numeric(df[COLONNES["rdt"]], errors="coerce")
        df[COLONNES["commune"]] = df[COLONNES["commune"]].str.upper()
        df[COLONNES["modalite"]] = df[COLONNES["modalite"]].str.upper()
        return df
    except Exception as e:
        st.error(f"❌ Erreur de chargement : {e}")
        return None

df = load_data()
if df is None:
    st.stop()

def uniques(col_key):
    col = COLONNES.get(col_key)
    if not col or col not in df.columns:
        return []
    vals = df[col].dropna().astype(str).unique()
    return sorted([v for v in vals if v.strip() not in ("", "nan", "None")])

opts = {k: uniques(k) for k in ["modalite", "commune", "annee", "culture", "dpt", "secteur", "sol", "systeme"]}

for k in ["f_pratiques", "f_commune", "f_annee", "f_culture",
          "f_dpt", "f_secteur", "f_sol", "f_systeme"]:
    if k not in st.session_state:
        st.session_state[k] = []

def reset_filters():
    for k in ["f_pratiques", "f_commune", "f_annee", "f_culture",
              "f_dpt", "f_secteur", "f_sol", "f_systeme"]:
        st.session_state[k] = []
    st.rerun()

def get_filtered_data():
    dff = df.copy()
    mapping = {
        "f_pratiques": "modalite", "f_commune": "commune", "f_annee": "annee",
        "f_culture": "culture", "f_dpt": "dpt", "f_secteur": "secteur",
        "f_sol": "sol", "f_systeme": "systeme",
    }
    for state_key, col_key in mapping.items():
        sel = st.session_state[state_key]
        if sel:
            col = COLONNES[col_key]
            if col in dff.columns:
                dff = dff[dff[col].astype(str).isin(sel)]
    return dff

# ==========================================
# LAYOUT
# ==========================================
col_g, col_d = st.columns([1, 2.5], gap="medium")

# ===== GAUCHE =====
with col_g:
    st.markdown('<div class="panel"><div class="panel-title">🎯 1. Pratiques</div>', unsafe_allow_html=True)
    st.multiselect("Pratiques", options=opts["modalite"], key="f_pratiques", label_visibility="collapsed")
    st.caption("Vide = toutes")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="panel"><div class="panel-title">📍 2. Localisation & Année</div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Commune**")
        st.multiselect("Commune", options=opts["commune"], key="f_commune", label_visibility="collapsed")
    with c2:
        st.markdown("**Année**")
        st.multiselect("Année", options=opts["annee"], key="f_annee", label_visibility="collapsed")
    st.caption("Vide = toutes les valeurs")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="panel"><div class="panel-title">🔍 3. Filtres avancés</div>', unsafe_allow_html=True)
    st.caption("Vide = tout inclus")
    for key, label in [("culture","🌱 Culture"),("dpt","📌 Département"),
                        ("secteur","🗺️ Secteur"),("sol","🪨 Sol"),("systeme","⚙️ Système")]:
        st.markdown(f"**{label}**")
        st.multiselect(label, options=opts[key], key=f"f_{key}", label_visibility="collapsed")
    st.button("🔄 Réinitialiser", on_click=reset_filters)
    st.markdown('</div>', unsafe_allow_html=True)

# ===== DROITE =====
with col_d:
    dff = get_filtered_data()
    pratiques = st.session_state.f_pratiques

    col_m   = COLONNES["modalite"]
    col_rdt = COLONNES["rdt"]
    col_an  = COLONNES["annee"]
    col_cu  = COLONNES["culture"]
    col_co  = COLONNES["commune"]

    filtre_actif = bool(
        st.session_state.f_pratiques and
        st.session_state.f_commune and
        st.session_state.f_annee
    )

    pratiques_actives = pratiques if pratiques else sorted(dff[col_m].dropna().unique().tolist())
    dff_p = dff[dff[col_m].isin(pratiques_actives)]

    # Pivot calculé une seule fois
    df_pivot = pd.DataFrame()
    n_essais = 0
    if filtre_actif and len(dff_p) > 0:
        try:
            df_pivot = dff_p.pivot_table(
                index=[col_an, col_cu, col_co],
                columns=col_m,
                values=col_rdt,
                aggfunc="mean"
            ).reset_index()
            df_pivot.columns = [str(c) for c in df_pivot.columns]
            n_essais = len(df_pivot)
        except Exception as e:
            st.error(f"Erreur pivot : {e}")

    # --- SYNTHÈSE ---
    st.markdown('<div class="panel"><div class="panel-title">📈 Synthèse statistique</div>', unsafe_allow_html=True)
    if not filtre_actif:
        st.info("👈 Sélectionnez une pratique, une commune **et** une année pour commencer.")
    elif len(dff_p) == 0:
        st.warning("⚠️ Aucune donnée pour ces filtres.")
    else:
        st.markdown(f"**Lignes :** {len(dff_p)} &nbsp;|&nbsp; **Sites :** {n_essais}", unsafe_allow_html=True)
        if n_essais > 0:
            lines = []
            for p in pratiques_actives:
                if p in df_pivot.columns:
                    moy = pd.to_numeric(df_pivot[p], errors="coerce").mean()
                    if not np.isnan(moy):
                        lines.append(f"&nbsp;&nbsp;• <b>{p}</b> : {moy:.1f} q/ha")
            if lines:
                st.markdown(
                    '<div class="stats-box">📊 <b>Rendements moyens :</b><br>' + "<br>".join(lines) + '</div>',
                    unsafe_allow_html=True
                )
    st.markdown('</div>', unsafe_allow_html=True)

    # --- DÉTAIL ---
    st.markdown('<div class="panel"><div class="panel-title">📋 Détail des essais</div>', unsafe_allow_html=True)
    if not filtre_actif:
        st.info("Aucun filtre actif.")
    elif len(dff_p) > 0:
        cols_disp = [c for c in COLONNES.values() if c in dff_p.columns]
        st.dataframe(dff_p[cols_disp], use_container_width=True, height=260, hide_index=True)
    else:
        st.info("Aucune donnée à afficher.")
    st.markdown('</div>', unsafe_allow_html=True)

    # --- GRAPHIQUE ---
    st.markdown('<div class="panel"><div class="panel-title">📊 Rendements nets comparés (q/ha)</div>', unsafe_allow_html=True)

    if not filtre_actif:
        st.info("👈 Pratique + commune + année requis pour afficher le graphique.")
    elif n_essais > 0 and len(df_pivot) > 0:

        chart_slot = st.empty()
        chart_slot.markdown("⏳ Génération du graphique...", unsafe_allow_html=True)
        if True:
            couleurs = ["#16a34a","#dc2626","#2563eb","#9333ea","#f59e0b","#06b6d4","#ec4899","#84cc16"]

            if n_essais > 12:
                pratiques_dispo = [p for p in pratiques_actives if p in df_pivot.columns]
                df_plot = df_pivot.groupby([col_co, col_cu])[pratiques_dispo].mean().reset_index()
                labels_x = (df_plot[col_co] + "\n" + df_plot[col_cu]).tolist()
                sub = "Moyennes par Commune + Culture"
            else:
                pratiques_dispo = [p for p in pratiques_actives if p in df_pivot.columns]
                df_plot = df_pivot.copy()
                labels_x = (df_plot[col_co] + "\n(" + df_plot[col_an] + ")\n" + df_plot[col_cu]).tolist()
                sub = "Détail par site"

            if pratiques_dispo and len(df_plot) > 0:
                n_sites = len(df_plot)
                # Largeur dynamique : min 8, +1.2 par site, max 20
                fig_w = min(max(8, n_sites * 1.4 * len(pratiques_dispo)), 22)
                fig_h = 5.5

                fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=100)
                fig.patch.set_facecolor("#f0fdf4")
                ax.set_facecolor("#f0fdf4")

                indices = np.arange(n_sites)
                n_bars  = len(pratiques_dispo)
                bar_w   = min(0.7 / n_bars, 0.25)

                for i, p in enumerate(pratiques_dispo):
                    vals   = pd.to_numeric(df_plot[p], errors="coerce").values
                    offset = (i - (n_bars - 1) / 2) * bar_w
                    bars   = ax.bar(indices + offset, vals, bar_w,
                                    label=p, color=couleurs[i % len(couleurs)],
                                    edgecolor="white", linewidth=1.2)
                    for bar in bars:
                        h = bar.get_height()
                        if not np.isnan(h) and h > 0:
                            ax.text(bar.get_x() + bar.get_width()/2, h + 0.4,
                                    f"{h:.1f}", ha="center", va="bottom",
                                    fontsize=7.5, fontweight="bold", color="#14532d")

                # Labels x avec rotation adaptative
                rot = 0 if n_sites <= 4 else 25
                ax.set_xticks(indices)
                ax.set_xticklabels(labels_x, rotation=rot,
                                   ha="right" if rot else "center",
                                   fontsize=8, color="#374151")

                ax.set_ylabel("Rendement Net (q/ha)", fontsize=10,
                              fontweight="bold", color="#374151")
                # Titre en deux lignes pour éviter le dépassement
                ax.set_title(f"Comparaison des rendements\n{sub}",
                             fontsize=11, fontweight="bold",
                             color="#14532d", pad=10)
                ax.legend(frameon=True, facecolor="white",
                          edgecolor=VERT_BORDER, fontsize=8,
                          loc="upper right", framealpha=0.95)
                ax.grid(axis="y", linestyle="--", alpha=0.4, color="#bbf7d0")
                for spine in ax.spines.values():
                    spine.set_color(VERT_BORDER)

                # Marge haute pour les étiquettes de valeurs
                ymax = ax.get_ylim()[1]
                ax.set_ylim(0, ymax * 1.12)

                plt.tight_layout(pad=1.5)
                chart_slot.pyplot(fig, use_container_width=True)
                plt.close(fig)
            else:
                st.info("Pas assez de données pour tracer le graphique.")
    else:
        st.warning("Aucune donnée disponible pour le graphique.")

    st.markdown('</div>', unsafe_allow_html=True)


# test 