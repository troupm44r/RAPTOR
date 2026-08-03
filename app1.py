import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
from matplotlib import rcParams

# ==========================================
# CONFIGURATION INITIALE
# ==========================================
st.set_page_config(
    page_title="ORGC Analytics",
    layout="wide",  # Utilise toute la largeur de l'écran
    initial_sidebar_state="expanded"
)

rcParams['font.family'] = 'Segoe UI, Tahoma, Geneva, Verdana, sans-serif'
COLONNES = {
    "annee": "Campagne", "modalite": "Pratique", "technicien": "Technicien",
    "dpt": "Dpt", "secteur": "Secteur", "commune": "Commune",
    "sol": "Type sol", "systeme": "Système", "culture": "Culture",
    "rdt": "Rdt net(q/ha)", "proteine": "protéine", "ps": "PS",
    "calibrage": "calibrage", "remarque": "remarque",
}

# ========== STYLE MODERNE ET LARGE ==========
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap');
    html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
    .stApp { background-color: #f8fafc; }

    /* Bannière large */
    .banner {
        background: linear-gradient(90deg, #1e3a8a 0%, #1e40af 100%);
        color: white;
        padding: 1.5rem 3rem;
        font-size: 1.5rem;
        font-weight: 700;
        height: 80px;
        display: flex;
        align-items: center;
        box-shadow: 0 4px 6px rgba(0,0,0,0.1);
    }

    /* Panneaux extra-larges */
    .panel {
        background: white;
        border-radius: 10px;
        padding: 2rem;
        margin-bottom: 2rem;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
        border: 1px solid #e5e7eb;
    }

    .panel-title {
        color: #1e293b;
        font-size: 1.1rem;
        font-weight: 700;
        margin-bottom: 1.5rem;
        padding-bottom: 0.75rem;
        border-bottom: 3px solid #3b82f6;
    }

    /* Widgets élargis */
    .stMultiSelect [data-baseweb=select] span {
        font-family: 'Inter', sans-serif;
        font-size: 1rem;
        min-height: 40px;
    }
    .stMultiSelect div[role="button"] {
        height: 44px;
        padding: 8px 12px;
        font-size: 1rem;
    }
    .stMultiSelect label { display: none; }

    /* Boutons premium */
    .stButton > button {
        background: linear-gradient(90deg, #10b981 0%, #059669 100%) !important;
        color: white !important;
        border: none !important;
        border-radius: 8px !important;
        padding: 0.75rem 2rem !important;
        font-weight: 600 !important;
        font-size: 1rem !important;
        box-shadow: 0 4px 8px rgba(0,0,0,0.15) !important;
    }
    .stButton > button:hover {
        background: linear-gradient(90deg, #059669 0%, #047857 100%) !important;
        transform: translateY(-2px) !important;
    }

    /* Zone de stats élargie */
    .stats-box {
        background: linear-gradient(135deg, #f0f9ff 0%, #e0f2fe 100%);
        border-radius: 10px;
        padding: 2rem;
        border-left: 5px solid #3b82f6;
        font-family: 'Consolas', monospace;
        font-size: 1rem;
        color: #1e293b;
        margin: 1.5rem 0;
    }

    /* Tableau et graphique */
    .dataframe {
        border-radius: 10px;
        overflow: hidden;
        font-size: 0.95rem;
    }
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }
    .st-emotion-cache-1v0mbdj {
        padding: 0;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# BANNIÈRE LARGE
# ==========================================
st.markdown('<div class="banner">📊 ORGC Analytics — Dashboard Professionnel</div>', unsafe_allow_html=True)

# ==========================================
# CHARGEMENT DES DONNÉES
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
        for col_key in COLONNES:
            col_name = COLONNES[col_key]
            if col_name in df.columns:
                df[col_name] = df[col_name].astype(str).str.strip()
        df[COLONNES["commune"]] = df[COLONNES["commune"]].str.upper()
        df[COLONNES["modalite"]] = df[COLONNES["modalite"]].str.upper()
        return df
    except Exception as e:
        st.error(f"❌ Erreur de chargement : {e}")
        return None

df = load_data()
if df is None:
    st.stop()

# ==========================================
# PRÉ-CALCUL DE TOUTES LES VALEURS (avec 'modalite' !)
# ==========================================
toutes_les_valeurs = {
    'modalite': sorted(list(df[COLONNES["modalite"]].dropna().unique().astype(str))),  # ← CORRECTION : ajout de modalite
    'commune': sorted(list(df[COLONNES["commune"]].dropna().unique().astype(str))),
    'annee': sorted(list(df[COLONNES["annee"]].dropna().unique().astype(str))),
    'culture': sorted(list(df[COLONNES["culture"]].dropna().unique().astype(str))),
    'dpt': sorted(list(df[COLONNES["dpt"]].dropna().unique().astype(str))),
    'secteur': sorted(list(df[COLONNES["secteur"]].dropna().unique().astype(str))),
    'sol': sorted(list(df[COLONNES["sol"]].dropna().unique().astype(str))),
    'systeme': sorted(list(df[COLONNES["systeme"]].dropna().unique().astype(str))),
}

# ==========================================
# INITIALISATION DE SESSION_STATE
# ==========================================
if 'pratiques' not in st.session_state:
    st.session_state.pratiques = []  # ❌ Non coché par défaut

if 'filters' not in st.session_state:
    st.session_state.filters = {
        'commune': [],    # ❌ Non coché
        'annee': [],      # ❌ Non coché
        'culture': toutes_les_valeurs['culture'],  # ✅ Coché par défaut
        'dpt': toutes_les_valeurs['dpt'],          # ✅ Coché par défaut
        'secteur': toutes_les_valeurs['secteur'],  # ✅ Coché par défaut
        'sol': toutes_les_valeurs['sol'],          # ✅ Coché par défaut
        'systeme': toutes_les_valeurs['systeme'],  # ✅ Coché par défaut
    }

# ==========================================
# FONCTIONS
# ==========================================
def reset_filters():
    st.session_state.pratiques = []
    for key in st.session_state.filters:
        st.session_state.filters[key] = []
    st.rerun()

def get_filtered_data():
    dff = df.copy()
    for key, selection in st.session_state.filters.items():
        if selection:
            col_name = COLONNES[key]
            dff = dff[dff[col_name].astype(str).isin(selection)]
    if st.session_state.pratiques:
        dff = dff[dff[COLONNES["modalite"]].astype(str).isin(st.session_state.pratiques)]
    return dff

# ==========================================
# LAYOUT PRINCIPAL (2 colonnes larges)
# ==========================================
col1, col2 = st.columns([1, 2.5], gap="large")

# ========== PANNEAU GAUCHE (30% de l'écran) ==========
with col1:
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="panel-title">🎯 1. SÉLECTION DES PRATIQUES</div>', unsafe_allow_html=True)
    st.multiselect(
        "Sélectionnez les pratiques à analyser",
        options=toutes_les_valeurs['modalite'],  # ← CORRECTION : utilise modalite
        key="pratiques",
        help="⚠️ Au moins une pratique doit être sélectionnée"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="panel-title">📍 2. LOCALISATION ET ANNÉE</div>', unsafe_allow_html=True)
    col_commune, col_annee = st.columns(2)
    with col_commune:
        st.markdown("**Commune**")
        st.multiselect(
            "Filtrer par commune",
            options=toutes_les_valeurs['commune'],
            key="commune"
        )
    with col_annee:
        st.markdown("**Année**")
        st.multiselect(
            "Filtrer par année",
            options=toutes_les_valeurs['annee'],
            key="annee"
        )
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="panel-title">🔍 3. FILTRES AVANCÉS</div>', unsafe_allow_html=True)

    filtres_avances = [
        ("culture", "🌱 Culture"),
        ("dpt", "📌 Département"),
        ("secteur", "🗺️ Secteur"),
        ("sol", "🪨 Type de sol"),
        ("systeme", "⚙️ Système"),
    ]

    for key, label in filtres_avances:
        st.markdown(f"**{label}**")
        st.multiselect(
            f"Filtrer par {label.split()[-1]}",
            options=toutes_les_valeurs[key],
            key=key,
            help="Coché par défaut : toutes les valeurs"
        )

    st.button("🔄 Réinitialiser tous les filtres", on_click=reset_filters, use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

# ========== PANNEAU DROIT (70% de l'écran) ==========
with col2:
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="panel-title">📈 SYNTHÈSE STATISTIQUE</div>', unsafe_allow_html=True)
    stats_placeholder = st.empty()
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="panel-title">📋 DÉTAIL DES ESSAIS</div>', unsafe_allow_html=True)
    detail_placeholder = st.empty()
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="panel-title">📊 RENDEMENTS NETS COMPARÉS (q/ha)</div>', unsafe_allow_html=True)
    chart_placeholder = st.empty()
    st.markdown('</div>', unsafe_allow_html=True)

# ==========================================
# MISE À JOUR DU DASHBOARD
# ==========================================
def update_dashboard():
    dff = get_filtered_data()
    pratiques_cochees = st.session_state.pratiques

    if not pratiques_cochees:
        stats_placeholder.markdown("""
        <div class="stats-box">
        ⚠️ Veuillez sélectionner au moins une pratique dans le panneau de gauche.
        </div>
        """, unsafe_allow_html=True)
        chart_placeholder.pyplot(plt.figure(figsize=(14, 7)))
        detail_placeholder.dataframe(pd.DataFrame(), use_container_width=True, height=400)
        return

    dff = dff[dff[COLONNES["modalite"]].isin(pratiques_cochees)]

    detail_placeholder.dataframe(
        dff[list(COLONNES.values())],
        use_container_width=True,
        height=400,
        hide_index=True
    )

    cles_essai = [COLONNES["annee"], COLONNES["culture"], COLONNES["commune"]]
    try:
        df_pivot = dff.pivot_table(
            index=cles_essai,
            columns=COLONNES["modalite"],
            values=COLONNES["rdt"],
            aggfunc="mean"
        ).reset_index()
    except Exception:
        df_pivot = pd.DataFrame()

    n_essais = len(df_pivot)
    if n_essais == 0:
        stats_placeholder.markdown("""
        <div class="stats-box">
        ⚠️ Aucun essai ne correspond aux filtres sélectionnés.
        </div>
        """, unsafe_allow_html=True)
        chart_placeholder.pyplot(plt.figure(figsize=(14, 7)))
        return

    txt_stats = f"📌 **Nombre d'essais** : {n_essais} site(s)\\n\\n"
    txt_stats += "📊 **Rendements moyens par pratique** :\\n"
    for p in pratiques_cochees:
        if p in df_pivot.columns:
            moy_p = df_pivot[p].mean()
            txt_stats += f"   • {p} : **{moy_p:.1f} q/ha**\\n"

    stats_placeholder.markdown(f'<div class="stats-box">{txt_stats}</div>', unsafe_allow_html=True)

    fig, ax = plt.subplots(figsize=(14, 7), dpi=100)
    fig.patch.set_facecolor('#f8fafc')
    couleurs = ["#3b82f6", "#ef4444", "#10b981", "#8b5cf6", "#f59e0b", "#06b6d4"]

    if n_essais > 12:
        df_plot = df_pivot.groupby([COLONNES["commune"], COLONNES["culture"]])[pratiques_cochees].mean().reset_index()
        labels_x = df_plot[COLONNES["commune"]].astype(str) + "\n" + df_plot[COLONNES["culture"]].astype(str)
        sub_title = "Moyennes par Commune + Culture"
    else:
        df_plot = df_pivot.copy()
        labels_x = df_plot[COLONNES["commune"]].astype(str) + " (" + df_plot[COLONNES["annee"]].astype(str) + ")\n" + df_plot[COLONNES["culture"]].astype(str)
        sub_title = "Détail par site"

    indices = np.arange(len(df_plot))
    n_bars = len(pratiques_cochees)
    total_width = 0.75
    single_bar_width = total_width / n_bars

    for idx, p in enumerate(pratiques_cochees):
        if p in df_plot.columns:
            offset = (idx - (n_bars - 1) / 2) * single_bar_width
            bars = ax.bar(
                indices + offset,
                df_plot[p],
                single_bar_width,
                label=p,
                color=couleurs[idx % len(couleurs)],
                edgecolor="white",
                linewidth=2
            )
            for bar in bars:
                height = bar.get_height()
                if not pd.isna(height):
                    ax.text(
                        bar.get_x() + bar.get_width() / 2,
                        height + 0.5,
                        f"{height:.1f}",
                        ha="center", va="bottom", fontsize=10, fontweight="bold", color="#1e293b"
                    )

    ax.set_ylabel("Rendement Net (q/ha)", fontsize=12, fontweight="bold", color="#4b5563")
    ax.set_title(f"Comparaison des rendements\n{sub_title}", fontsize=14, fontweight="bold", color="#1e293b", pad=20)
    ax.set_xticks(indices)
    ax.set_xticklabels(labels_x, rotation=0, ha="center", fontsize=10, color="#4b5563")
    ax.legend(frameon=True, facecolor="white", edgecolor="#e5e7eb", fontsize=10, loc="upper right")
    ax.grid(axis="y", linestyle="--", alpha=0.4, color="#e5e7eb")
    ax.set_facecolor('#f8fafc')
    for spine in ax.spines.values():
        spine.set_color('#e5e7eb')
    plt.tight_layout()
    chart_placeholder.pyplot(fig)

# ==========================================
# MISE À JOUR INITIALE
# ==========================================
update_dashboard()