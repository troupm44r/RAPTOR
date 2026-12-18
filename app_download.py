"""
ORGC Analytics — tableau de bord des essais (rendements, protéines, PS…)
Lancer :  streamlit run app_orgc.py
Dépendances : streamlit, pandas, numpy, plotly, openpyxl
"""
import io
import os
import unicodedata

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# ==========================================================================
# CONFIGURATION
# ==========================================================================
st.set_page_config(page_title="ORGC Analytics", page_icon="🌿", layout="wide",
                   initial_sidebar_state="expanded")

FICHIER_DEFAUT = "synthese ORGC 2024-25.xlsx"
FEUILLE = "BDD épurée"

C = {  # noms de colonnes du fichier Excel
    "annee": "Campagne", "modalite": "Pratique", "technicien": "Technicien",
    "dpt": "Dpt", "secteur": "Secteur", "commune": "Commune",
    "sol": "Type sol", "systeme": "Système", "culture": "Culture",
    "variete": "variété", "precedent": "précédent", "travail": "travail sol (lab/TCS/SD)",
    "rdt": "Rdt net(q/ha)", "proteine": "protéine", "ps": "PS",
    "calibrage": "calibrage", "remarque": "remarque",
}
SITE = [C["annee"], C["commune"], C["culture"]]          # un « essai » = campagne × commune × culture
NR = "Non renseigné"

VARIABLES = {  # variable analysée -> (colonne, unité)
    "Rendement net": (C["rdt"], "q/ha"),
    "Protéines": (C["proteine"], "%"),
    "Poids spécifique (PS)": (C["ps"], "kg/hl"),
    "Calibrage": (C["calibrage"], "%"),
}

DPT_NOMS = {"54": "Meurthe-et-Moselle", "55": "Meuse", "57": "Moselle", "88": "Vosges"}

# --- Palette (UI verte, séries graphiques en ordre catégoriel fixe validé daltonisme) ---
VERT_FONCE, VERT_MED, VERT_CLAIR, VERT_BORDER = "#166534", "#16a34a", "#dcfce7", "#bbf7d0"
INK, INK_2, GRID = "#191919", "#666666", "#e7e7e7"
SERIES = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
ORDRE_PRATIQUES = ["Pratique agriculteur", "Témoin azote", "Témoin fongicide",
                   "Témoin insecticide", "Témoin bore", "Témoin soufre"]
POS, NEG, NEUTRE = "#257de0", "#ec4647", "#efefef"            # pôles divergents (gain / perte)
SEQ = ["#eef5fe", "#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0e3d7e"]

PLOTLY_CONFIG = {
    "displaylogo": False,
    "modeBarButtonsToRemove": ["lasso2d", "select2d", "autoScale2d"],
    "toImageButtonOptions": {"format": "png", "scale": 3, "filename": "ORGC_graphique"},
}

# ==========================================================================
# STYLE
# ==========================================================================
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"], .stApp {{ font-family: 'Inter', sans-serif; }}
.stApp {{ background: #f4faf5; }}
.block-container {{ padding-top: 3.2rem !important; padding-bottom: 2rem !important; max-width: 1500px; }}
header[data-testid="stHeader"] {{ background: transparent; }}

/* Bandeau titre */
.hero {{
  background: linear-gradient(120deg, {VERT_FONCE} 0%, {VERT_MED} 70%, #4ade80 100%);
  border-radius: 14px; padding: 1.1rem 1.5rem; color: white; margin-bottom: 0.9rem;
  box-shadow: 0 6px 18px rgba(22,101,52,.18); position: relative; overflow: hidden;
}}
.hero:after {{ content: "🌾"; position: absolute; right: 1.4rem; top: .2rem; font-size: 4.2rem; opacity: .18; }}
.hero h1 {{ font-size: 1.55rem; font-weight: 800; margin: 0; color: white; padding: 0; letter-spacing: -.01em; }}
.hero p {{ margin: .25rem 0 0 0; opacity: .92; font-size: .92rem; }}

/* Puces de filtres actifs */
.chips {{ display: flex; flex-wrap: wrap; gap: .35rem; margin: -.2rem 0 .8rem 0; }}
.chip {{ background: white; border: 1px solid {VERT_BORDER}; color: {VERT_FONCE};
        border-radius: 999px; padding: .15rem .65rem; font-size: .78rem; font-weight: 500; }}
.chip b {{ font-weight: 700; }}
.chip.muted {{ color: {INK_2}; border-style: dashed; }}

/* Cartes KPI */
div[data-testid="stMetric"] {{
  background: white; border: 1px solid {VERT_BORDER}; border-radius: 12px;
  padding: .75rem 1rem; box-shadow: 0 1px 4px rgba(0,0,0,.05); transition: transform .15s, box-shadow .15s;
}}
div[data-testid="stMetric"]:hover {{ transform: translateY(-2px); box-shadow: 0 6px 14px rgba(22,101,52,.12); }}
div[data-testid="stMetricLabel"] p {{ color: {INK_2} !important; font-size: .78rem !important;
  font-weight: 600 !important; text-transform: uppercase; letter-spacing: .03em; }}
div[data-testid="stMetricValue"] {{ color: {VERT_FONCE}; font-weight: 800; font-size: 1.6rem !important; }}

/* Onglets */
.stTabs [data-baseweb="tab-list"] {{ gap: .3rem; background: white; padding: .3rem; border-radius: 10px;
  border: 1px solid {VERT_BORDER}; }}
.stTabs [data-baseweb="tab"] {{ border-radius: 8px; padding: .45rem .9rem; font-weight: 600; color: {INK_2}; }}
.stTabs [aria-selected="true"] {{ background: {VERT_CLAIR}; color: {VERT_FONCE} !important; }}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display: none; }}

/* Conteneurs à bordure = cartes */
div[data-testid="stVerticalBlockBorderWrapper"] {{ background: white; border-radius: 12px !important;
  border-color: {VERT_BORDER} !important; }}
.card-title {{ color: {VERT_FONCE}; font-weight: 700; font-size: .95rem; margin-bottom: .1rem; }}
.card-sub {{ color: {INK_2}; font-size: .8rem; margin-bottom: .3rem; }}

/* Barre latérale */
section[data-testid="stSidebar"] {{ background: white; border-right: 1px solid {VERT_BORDER}; }}
section[data-testid="stSidebar"] h3 {{ color: {VERT_FONCE}; font-size: .8rem; text-transform: uppercase;
  letter-spacing: .05em; margin: .8rem 0 .2rem 0; border-bottom: 2px solid {VERT_MED}; padding-bottom: .2rem; }}
.stMultiSelect [data-baseweb="tag"] {{ background-color: {VERT_MED} !important; }}
.stButton > button, .stDownloadButton > button {{
  background: linear-gradient(90deg, {VERT_MED}, {VERT_FONCE}) !important; color: white !important;
  border: none !important; border-radius: 8px !important; font-weight: 600 !important; }}
.stButton > button:hover, .stDownloadButton > button:hover {{ filter: brightness(1.08); }}

/* Curseurs / interrupteurs en vert (si le thème n'est pas configuré) */
div[data-testid="stSlider"] div[role="slider"] {{ background-color: {VERT_MED} !important;
  box-shadow: 0 0 0 3px {VERT_CLAIR} !important; }}
div[data-testid="stSlider"] div[data-testid="stSliderThumbValue"],
div[data-testid="stSlider"] div[data-testid="stSliderTickBarMin"],
div[data-testid="stSlider"] div[data-testid="stSliderTickBarMax"] {{ color: {VERT_FONCE} !important; }}

/* Encart d'interprétation */
.insight {{ background: linear-gradient(135deg, #f0fdf4, {VERT_CLAIR}); border-left: 4px solid {VERT_MED};
  border-radius: 8px; padding: .6rem .9rem; color: #14532d; font-size: .88rem; margin: .3rem 0 .6rem 0; }}
</style>
""", unsafe_allow_html=True)


# ==========================================================================
# CHARGEMENT ET NETTOYAGE
# ==========================================================================
def _cle(s: str) -> str:
    """Clé de comparaison : sans accents, minuscules, tirets/espaces normalisés."""
    s = unicodedata.normalize("NFD", str(s))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return " ".join(s.lower().replace("-", " ").replace("_", " ").split())


def _harmoniser(serie: pd.Series, fmt=None) -> pd.Series:
    """Regroupe les variantes d'écriture et garde la graphie la plus fréquente."""
    s = serie.astype("string").str.strip()
    s = s.mask(s.isin(["", "nan", "None"]))
    cles = s.map(lambda v: _cle(v) if pd.notna(v) else pd.NA)
    canon = (pd.DataFrame({"v": s, "k": cles}).dropna()
             .groupby("k")["v"].agg(lambda x: x.value_counts().index[0]))
    out = cles.map(canon)
    return out.map(fmt) if fmt else out


def _maj1(v):
    return v if pd.isna(v) else v[0].upper() + v[1:]


def _phrase(v):
    return v if pd.isna(v) else v[0].upper() + v[1:].lower()


SOL_MAP = {
    "argilo limoneux": "Sols argilo-limoneux, limoneux (profonds et sains)",
    "limono argileux": "Sols argilo-limoneux, limoneux (profonds et sains)",
    "argilo calcaire": "Sols argilo-calcaires (40 à 80 cm de profondeur)",
    "argileux": "Sols argileux (profonds, plus ou moins hydromorphes)",
}
TRAVAIL_MAP = {"labour": "Labour", "tcs": "TCS", "tcs superficiel": "TCS", "sd": "SD", "sdsc": "SDSC",
               "strip till": "Strip-till", "stip till": "Strip-till"}


def nettoyer(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Pratiques : casse + « Témoin 0 soufre » = « Témoin soufre »
    p = df[C["modalite"]].astype("string").str.strip().str.lower().str.replace(r"^témoin 0 ", "témoin ", regex=True)
    df[C["modalite"]] = p.map(_phrase)

    df[C["culture"]] = _harmoniser(df[C["culture"]], _phrase).replace({"Avoine h": "Avoine hiver"})
    df[C["commune"]] = _harmoniser(df[C["commune"]]).str.upper()
    df[C["secteur"]] = _harmoniser(df[C["secteur"]], _maj1)
    df[C["annee"]] = df[C["annee"]].astype("string").str.strip()
    df[C["dpt"]] = (pd.to_numeric(df[C["dpt"]], errors="coerce").astype("Int64").astype("string"))

    if C["sol"] in df:
        sol = _harmoniser(df[C["sol"]])
        df[C["sol"]] = sol.map(lambda v: SOL_MAP.get(_cle(v), v) if pd.notna(v) else v)
    if C["systeme"] in df:
        df[C["systeme"]] = _harmoniser(df[C["systeme"]], _phrase)
    if C["technicien"] in df:
        df[C["technicien"]] = df[C["technicien"]].astype("string").str.strip().str.upper()
    if C["travail"] in df:
        t = df[C["travail"]].astype("string").str.strip()
        df[C["travail"]] = t.map(lambda v: TRAVAIL_MAP.get(_cle(v), v) if pd.notna(v) else v)
    if C["variete"] in df:
        df[C["variete"]] = df[C["variete"]].astype("string").str.strip().str.upper()
    if C["precedent"] in df:
        df[C["precedent"]] = _harmoniser(df[C["precedent"]], _phrase)

    for k in ["rdt", "proteine", "ps", "calibrage"]:
        if C[k] in df:
            df[C[k]] = pd.to_numeric(df[C[k]], errors="coerce")

    for k in ["secteur", "sol", "systeme", "technicien", "travail", "dpt"]:
        if C[k] in df:
            df[C[k]] = df[C[k]].fillna(NR)

    df = df.dropna(subset=[C["annee"], C["modalite"], C["commune"], C["culture"]])
    df["Site"] = df[C["commune"]] + " · " + df[C["culture"]]
    return df.reset_index(drop=True)


@st.cache_data(show_spinner="Chargement des données…")
def charger(source) -> tuple[pd.DataFrame | None, str | None]:
    try:
        brut = pd.read_excel(source, sheet_name=FEUILLE)
    except ValueError:
        return None, f"Feuille « {FEUILLE} » introuvable dans le fichier."
    except Exception as e:  # noqa: BLE001
        return None, f"Erreur de lecture : {e}"
    brut.columns = [str(c).strip() for c in brut.columns]
    manq = [C[k] for k in ["annee", "modalite", "commune", "culture", "rdt"] if C[k] not in brut.columns]
    if manq:
        return None, "Colonnes introuvables : " + ", ".join(manq)
    return nettoyer(brut), None


# ==========================================================================
# OUTILS GRAPHIQUES
# ==========================================================================
def couleur_pratique(p: str, toutes: list[str]) -> str:
    """Couleur liée à l'entité (jamais au rang) : stable quand les filtres changent."""
    ordre = ORDRE_PRATIQUES + [x for x in sorted(toutes) if x not in ORDRE_PRATIQUES]
    return SERIES[ordre.index(p) % len(SERIES)] if p in ordre else "#999999"


def mise_en_page(fig: go.Figure, titre: str = "", h: int = 420, y_titre: str = "", legende=True) -> go.Figure:
    fig.update_layout(
        title=dict(text=titre, font=dict(size=14, color=INK), x=0, xanchor="left") if titre else None,
        height=h, margin=dict(l=10, r=10, t=50 if titre else 20, b=10),
        paper_bgcolor="white", plot_bgcolor="white",
        font=dict(family="Inter, DejaVu Sans, sans-serif", size=12, color=INK_2),
        separators=", ", hoverlabel=dict(bgcolor="white", bordercolor=VERT_BORDER, font=dict(color=INK)),
        showlegend=legende,
        legend=dict(orientation="h", yanchor="bottom", y=1.0, xanchor="right", x=1,
                    font=dict(color=INK_2), bgcolor="rgba(0,0,0,0)"),
        barcornerradius=4, bargap=0.25, bargroupgap=0.08,
    )
    fig.update_xaxes(showgrid=False, linecolor=GRID, tickfont=dict(color=INK_2))
    fig.update_yaxes(gridcolor=GRID, zeroline=True, zerolinecolor="#c8c8c8", linecolor=GRID,
                     title=dict(text=y_titre, font=dict(color=INK_2)), tickfont=dict(color=INK_2))
    return fig


def afficher(fig: go.Figure, nom: str):
    cfg = dict(PLOTLY_CONFIG)
    cfg["toImageButtonOptions"] = {**PLOTLY_CONFIG["toImageButtonOptions"], "filename": f"ORGC_{nom}"}
    st.plotly_chart(fig, width="stretch", config=cfg, key=f"fig_{nom}")


def stats_groupe(d: pd.DataFrame, by, col: str) -> pd.DataFrame:
    g = d.groupby(by, observed=True)[col].agg(["mean", "std", "count", "median"]).reset_index()
    g["ic95"] = 1.96 * g["std"] / np.sqrt(g["count"].clip(lower=1))
    g.loc[g["count"] < 2, "ic95"] = np.nan
    return g


def pivot_sites(d: pd.DataFrame, col: str) -> pd.DataFrame:
    """Une ligne par essai (campagne × commune × culture), une colonne par pratique."""
    if d.empty:
        return pd.DataFrame()
    piv = d.pivot_table(index=SITE, columns=C["modalite"], values=col, aggfunc="mean")
    piv.columns = [str(c) for c in piv.columns]
    attrs = [C[k] for k in ["dpt", "secteur", "sol", "systeme"] if C[k] in d]
    info = d.groupby(SITE)[attrs].first()
    return piv.join(info).reset_index()


def ecarts(piv: pd.DataFrame, ref: str, temoin: str) -> pd.DataFrame:
    if piv.empty or ref not in piv or temoin not in piv:
        return pd.DataFrame()
    e = piv.dropna(subset=[ref, temoin]).copy()
    e["Écart"] = e[ref] - e[temoin]
    return e


def fmt(v, dec=1, unite=""):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "—"
    s = f"{v:,.{dec}f}".replace(",", " ").replace(".", ",")
    return f"{s} {unite}".strip()


def carte(titre: str, sous_titre: str = ""):
    st.markdown(f'<div class="card-title">{titre}</div>'
                + (f'<div class="card-sub">{sous_titre}</div>' if sous_titre else ""), unsafe_allow_html=True)


# ==========================================================================
# DONNÉES
# ==========================================================================
with st.sidebar:
    st.markdown("### 📂 Source")
    fichier = st.file_uploader("Remplacer le fichier Excel", type=["xlsx", "xlsm"],
                               help=f"Feuille attendue : « {FEUILLE} »", label_visibility="collapsed")

if fichier is not None:
    df, err = charger(io.BytesIO(fichier.getvalue()))
elif os.path.exists(FICHIER_DEFAUT):
    df, err = charger(FICHIER_DEFAUT)
else:
    df, err = None, f"Fichier « {FICHIER_DEFAUT} » introuvable : déposez-le dans la barre latérale."

if df is None:
    st.markdown('<div class="hero"><h1>ORGC Analytics</h1><p>Tableau de bord des essais</p></div>',
                unsafe_allow_html=True)
    st.error(f"❌ {err}")
    st.stop()

# ==========================================================================
# FILTRES (options croisées : chaque liste ne montre que les valeurs compatibles avec les autres filtres)
# ==========================================================================
FILTRES = {  # clé session -> (colonne, libellé, emoji)
    "f_culture": (C["culture"], "Culture", "🌱"),
    "f_pratiques": (C["modalite"], "Pratiques", "🎯"),
    "f_dpt": (C["dpt"], "Département", "🗺️"),
    "f_secteur": (C["secteur"], "Secteur", "📍"),
    "f_commune": (C["commune"], "Commune", "🏘️"),
    "f_sol": (C["sol"], "Type de sol", "🪨"),
    "f_systeme": (C["systeme"], "Système", "⚙️"),
    "f_travail": (C["travail"], "Travail du sol", "🚜"),
    "f_technicien": (C["technicien"], "Technicien", "👤"),
}
FILTRES = {k: v for k, v in FILTRES.items() if v[0] in df.columns}
CAMPAGNES = sorted(df[C["annee"]].unique().tolist())

for k in FILTRES:
    st.session_state.setdefault(k, [])
PERIODE_COMPLETE = (CAMPAGNES[0], CAMPAGNES[-1])


def periode() -> tuple[str, str]:
    """Période choisie ; toute valeur inattendue (ex. nouveau fichier) revient à la période complète."""
    v = st.session_state.get("f_campagnes")
    if isinstance(v, (list, tuple)) and len(v) == 2 and all(x in CAMPAGNES for x in v):
        return tuple(sorted(v))
    if isinstance(v, str) and v in CAMPAGNES:
        return (v, v)
    return PERIODE_COMPLETE


if "f_campagnes" in st.session_state and tuple(st.session_state["f_campagnes"] or ()) != periode():
    del st.session_state["f_campagnes"]   # valeur invalide : le curseur repart de la période complète


def masque(d: pd.DataFrame, sauf: str | None = None) -> pd.Series:
    m = pd.Series(True, index=d.index)
    a, b = periode()
    if sauf != "f_campagnes":
        m &= d[C["annee"]].between(a, b)
    for k, (col, *_r) in FILTRES.items():
        sel = st.session_state.get(k) or []
        if k != sauf and sel:
            m &= d[col].isin(sel)
    return m


# Options et comptes ; on purge les sélections devenues impossibles (avant création des widgets)
OPTIONS = {}
for _ in range(2):
    for k, (col, *_r) in FILTRES.items():
        vc = df.loc[masque(df, sauf=k), col].value_counts()
        OPTIONS[k] = vc
        st.session_state[k] = [v for v in st.session_state[k] if v in vc.index]


def tri_options(k):
    vc = OPTIONS[k]
    vals = list(vc.index)
    if k == "f_pratiques":
        return sorted(vals, key=lambda v: (ORDRE_PRATIQUES.index(v) if v in ORDRE_PRATIQUES else 99, v))
    return sorted(vals, key=lambda v: (v == NR, str(v)))


def reinitialiser():
    for k in FILTRES:
        st.session_state[k] = []
    st.session_state.pop("f_campagnes", None)   # le curseur reprend sa valeur par défaut
    st.session_state["complets"] = False


def _sync(k):
    """Recopie la valeur du widget dans l'état persistant (le widget peut être recréé quand ses options changent)."""
    st.session_state[k] = st.session_state[f"w_{k}"]


def widget_filtre(k):
    col, lib, emo = FILTRES[k]
    vc = OPTIONS[k]
    lab_fn = (lambda v: f"{v} – {DPT_NOMS.get(v, '')} ({vc.get(v, 0)})") if k == "f_dpt" \
        else (lambda v: f"{v} ({vc.get(v, 0)})")
    st.session_state[f"w_{k}"] = list(st.session_state[k])
    st.multiselect(f"{emo} {lib}", options=tri_options(k), key=f"w_{k}", format_func=lab_fn,
                   placeholder="Toutes / tous", on_change=_sync, args=(k,))


with st.sidebar:
    st.markdown("### 📅 Période")
    # Les options de ce curseur ne changent jamais : il garde directement sa valeur dans "f_campagnes"
    # value = (début, fin) : indispensable pour que le curseur fonctionne en mode « plage »
    st.select_slider("Campagnes", options=CAMPAGNES, value=PERIODE_COMPLETE, key="f_campagnes",
                     label_visibility="collapsed")
    st.markdown("### 🌾 Essai")
    for k in ["f_culture", "f_pratiques"]:
        if k in FILTRES:
            widget_filtre(k)
    st.markdown("### 📍 Localisation")
    for k in ["f_dpt", "f_secteur", "f_commune"]:
        if k in FILTRES:
            widget_filtre(k)
    with st.expander("🔍 Filtres avancés", expanded=False):
        for k in ["f_sol", "f_systeme", "f_travail", "f_technicien"]:
            if k in FILTRES:
                widget_filtre(k)
    st.markdown("### 📐 Analyse")
    vars_dispo = [v for v, (col, _) in VARIABLES.items() if col in df and df[col].notna().any()]
    variable = st.selectbox("Variable analysée", vars_dispo, key="variable")
    VAR, UNITE = VARIABLES[variable]
    complets = st.toggle("Essais complets uniquement", key="complets",
                         help="Ne garder que les essais où toutes les pratiques sélectionnées ont été mesurées "
                              "(sans sélection : pratique agriculteur + témoins azote et fongicide). "
                              "Comparaison plus juste entre pratiques.")
    st.button("🔄 Réinitialiser les filtres", on_click=reinitialiser, width="stretch")
    st.caption(f"Base : {len(df):,} lignes · {df[SITE].drop_duplicates().shape[0]:,} essais".replace(",", " "))

# ---- Application des filtres ----
dff = df[masque(df)].copy()
dff = dff[dff[VAR].notna()]
pratiques_presentes = sorted(
    dff[C["modalite"]].unique().tolist(),
    key=lambda v: (ORDRE_PRATIQUES.index(v) if v in ORDRE_PRATIQUES else 99, v))
TOUTES_PRATIQUES = df[C["modalite"]].unique().tolist()

if complets:
    # pratiques exigées : celles choisies, sinon le trio de base des essais ORGC
    exigees = st.session_state["f_pratiques"] or [
        p for p in ORDRE_PRATIQUES[:3] if p in pratiques_presentes]
    if len(exigees) > 1:
        presentes = dff.groupby(SITE)[C["modalite"]].agg(set)
        ok = presentes[presentes.map(lambda s_: set(exigees) <= s_)].index
        dff = dff.set_index(SITE).loc[lambda x: x.index.isin(ok)].reset_index()
        pratiques_presentes = [p for p in pratiques_presentes if p in set(dff[C["modalite"]])]

COUL = {p: couleur_pratique(p, TOUTES_PRATIQUES) for p in TOUTES_PRATIQUES}

# ==========================================================================
# EN-TÊTE
# ==========================================================================
a, b = periode()
st.markdown(f"""<div class="hero"><h1>ORGC Analytics</h1>
<p>Observatoire régional des grandes cultures · {variable.lower()} ({UNITE}) · campagnes {a} → {b}</p></div>""",
            unsafe_allow_html=True)

chips = [f'<span class="chip">📅 <b>{a} → {b}</b></span>']
for k, (col, lib, emo) in FILTRES.items():
    sel = st.session_state[k]
    if sel:
        txt = ", ".join(map(str, sel[:3])) + (f" +{len(sel) - 3}" if len(sel) > 3 else "")
        chips.append(f'<span class="chip">{emo} {lib} : <b>{txt}</b></span>')
if complets:
    chips.append('<span class="chip">✅ <b>Essais complets</b></span>')
if len(chips) == 1:
    chips.append('<span class="chip muted">Aucun autre filtre — toutes les données</span>')
st.markdown('<div class="chips">' + "".join(chips) + "</div>", unsafe_allow_html=True)

if dff.empty:
    st.warning("⚠️ Aucune donnée ne correspond à ces filtres "
               f"(ou la variable « {variable} » n'est pas mesurée sur cette sélection).")
    st.stop()

PIV = pivot_sites(dff, VAR)
REF = "Pratique agriculteur" if "Pratique agriculteur" in pratiques_presentes else pratiques_presentes[0]
TEMOINS = [p for p in pratiques_presentes if p != REF]

# ==========================================================================
# KPI
# ==========================================================================
k = st.columns(5)
k[0].metric("Observations", f"{len(dff):,}".replace(",", " "))
k[1].metric("Essais", f"{len(PIV):,}".replace(",", " "),
            help="Essai = campagne × commune × culture")
k[2].metric("Communes · campagnes", f"{dff[C['commune']].nunique()} · {dff[C['annee']].nunique()}")
k[3].metric("Moyenne " + ("agriculteur" if REF == "Pratique agriculteur" else REF.lower()), fmt(dff.loc[dff[C['modalite']] == REF, VAR].mean(), 1, UNITE))
kpi_tem = next((t for t in ["Témoin azote", "Témoin fongicide"] if t in TEMOINS), TEMOINS[0] if TEMOINS else None)
if kpi_tem:
    e = ecarts(PIV, REF, kpi_tem)
    lib_t = kpi_tem.replace("Témoin ", "")
    k[4].metric(f"Écart vs témoin {lib_t}", fmt(e["Écart"].mean(), 1, UNITE) if len(e) else "—",
                delta=f"{fmt((e['Écart'] > 0).mean() * 100, 1)} % positifs" if len(e) else None,
                delta_color="off", help=f"Moyenne des écarts appariés {REF} − {kpi_tem}, essai par essai ({len(e)} paires)")
else:
    k[4].metric("Pratiques", len(pratiques_presentes))

st.write("")

# ==========================================================================
# ONGLETS
# ==========================================================================
t1, t2, t3, t4, t5, t6 = st.tabs(["📊 Comparaison", "⚖️ Écarts appariés", "📈 Évolution",
                                  "🗺️ Territoires", "📍 Par essai", "📋 Données"])

# ---------------------------------------------------------------- 1. COMPARAISON
with t1:
    g = stats_groupe(dff, C["modalite"], VAR)
    g["ord"] = g[C["modalite"]].map(lambda v: pratiques_presentes.index(v))
    g = g.sort_values("ord")
    c1, c2 = st.columns([1, 1.25], gap="medium")
    with c1, st.container(border=True):
        carte(f"{variable} moyen par pratique", "Barre = moyenne · trait = intervalle de confiance à 95 %")
        fig = go.Figure(go.Bar(
            x=g[C["modalite"]], y=g["mean"],
            marker_color=[COUL[p] for p in g[C["modalite"]]],
            error_y=dict(type="data", array=g["ic95"], color="#555", thickness=1.2, width=5),
            text=[fmt(v, 1) for v in g["mean"]], textposition="inside", insidetextanchor="end",
            textfont=dict(color=[("#0b0b0b" if COUL[p] == "#f2a600" else "white") for p in g[C["modalite"]]],
                          size=12), textangle=0,
            customdata=np.c_[g["count"], g["median"], g["ic95"].fillna(0)],
            hovertemplate="<b>%{x}</b><br>Moyenne : %{y:.1f} " + UNITE +
                          "<br>Médiane : %{customdata[1]:.1f}<br>IC95 : ± %{customdata[2]:.1f}"
                          "<br>n = %{customdata[0]}<extra></extra>",
        ))
        mise_en_page(fig, h=400, y_titre=f"{variable} ({UNITE})", legende=False)
        fig.update_yaxes(rangemode="tozero")
        afficher(fig, "moyennes_pratiques")
    with c2, st.container(border=True):
        carte("Distribution des valeurs", "Boîte = 50 % central · points = observations individuelles")
        fig = go.Figure()
        for p in pratiques_presentes:
            v = dff.loc[dff[C["modalite"]] == p]
            fig.add_trace(go.Box(
                y=v[VAR], name=p, marker_color=COUL[p], line=dict(width=1.5),
                boxpoints="all" if len(v) <= 400 else "outliers", jitter=0.45, pointpos=0,
                marker=dict(size=4, opacity=0.45), boxmean=True, fillcolor="rgba(0,0,0,0)",
                customdata=np.c_[v[C["commune"]], v[C["annee"]], v[C["culture"]]],
                hovertemplate="<b>%{customdata[0]}</b> · %{customdata[2]}<br>%{customdata[1]}"
                              "<br>%{y:.1f} " + UNITE + "<extra>" + p + "</extra>",
            ))
        mise_en_page(fig, h=400, y_titre=f"{variable} ({UNITE})", legende=False)
        afficher(fig, "distribution_pratiques")

    # Comparaison par culture si plusieurs cultures
    if dff[C["culture"]].nunique() > 1:
        with st.container(border=True):
            carte(f"{variable} moyen par culture et pratique")
            gc = stats_groupe(dff, [C["culture"], C["modalite"]], VAR)
            ordre_cult = gc.groupby(C["culture"])["count"].sum().sort_values(ascending=False).index.tolist()
            fig = go.Figure()
            for p in pratiques_presentes:
                s = gc[gc[C["modalite"]] == p].set_index(C["culture"]).reindex(ordre_cult)
                fig.add_trace(go.Bar(
                    x=ordre_cult, y=s["mean"], name=p, marker_color=COUL[p],
                    error_y=dict(type="data", array=s["ic95"], color="#777", thickness=1, width=3),
                    customdata=s["count"].fillna(0),
                    hovertemplate="<b>%{x}</b> · " + p + "<br>%{y:.1f} " + UNITE +
                                  "<br>n = %{customdata}<extra></extra>"))
            mise_en_page(fig, h=380, y_titre=f"{variable} ({UNITE})")
            fig.update_layout(barmode="group")
            afficher(fig, "moyennes_cultures")

# ---------------------------------------------------------------- 2. ÉCARTS APPARIÉS
with t2:
    if not TEMOINS:
        st.info("Sélectionnez au moins deux pratiques pour comparer des écarts.")
    else:
        cc1, cc2 = st.columns(2)
        ref = cc1.selectbox("Pratique de référence", pratiques_presentes,
                            index=pratiques_presentes.index(REF), key="ref_ecart")
        autres = [p for p in pratiques_presentes if p != ref]
        tem = cc2.selectbox("Comparée à", autres, key="tem_ecart")
        E = ecarts(PIV, ref, tem)
        if E.empty:
            st.warning("Aucun essai ne contient ces deux pratiques avec la sélection actuelle.")
        else:
            moy, med = E["Écart"].mean(), E["Écart"].median()
            pos = (E["Écart"] > 0).mean()
            ic = 1.96 * E["Écart"].std() / np.sqrt(len(E)) if len(E) > 1 else np.nan
            m = st.columns(4)
            m[0].metric("Paires d'essais", len(E))
            m[1].metric("Écart moyen", fmt(moy, 1, UNITE), help="Moyenne de (référence − comparée) essai par essai")
            m[2].metric("Écart médian", fmt(med, 1, UNITE))
            m[3].metric("Essais où la référence fait mieux", f"{fmt(pos * 100, 1)} %")
            signif = "" if np.isnan(ic) else (
                " L'intervalle de confiance à 95 % (± " + fmt(ic, 1) + ") "
                + ("n'inclut pas 0 : l'écart est net." if abs(moy) > ic else "inclut 0 : l'écart n'est pas établi."))
            st.markdown(f'<div class="insight">💡 En moyenne, <b>{ref.lower()}</b> '
                        f'{"dépasse" if moy >= 0 else "est inférieure à"} <b>{tem.lower()}</b> de '
                        f'<b>{fmt(abs(moy), 1, UNITE)}</b> sur {len(E)} essais.{signif}</div>',
                        unsafe_allow_html=True)

            c1, c2 = st.columns(2, gap="medium")
            with c1, st.container(border=True):
                carte("Répartition des écarts", f"{ref} − {tem}, un essai = une observation")
                fig = go.Figure()
                for signe, couleur, nom in [(E["Écart"] >= 0, POS, "Référence ≥ comparée"),
                                            (E["Écart"] < 0, NEG, "Référence < comparée")]:
                    fig.add_trace(go.Histogram(x=E.loc[signe, "Écart"], name=nom, marker_color=couleur,
                                               xbins=dict(size=max(1.0, round((E["Écart"].max() - E["Écart"].min()) / 30, 1))),
                                               marker_line=dict(color="white", width=1),
                                               hovertemplate="%{x} " + UNITE + " : %{y} essais<extra></extra>"))
                fig.add_vline(x=moy, line=dict(color=INK, width=2, dash="dash"),
                              annotation_text=f"moyenne {fmt(moy, 1)}", annotation_font_color=INK,
                              annotation_position="top right", annotation_yshift=-18)
                mise_en_page(fig, h=380, y_titre="Nombre d'essais")
                fig.update_layout(barmode="overlay", bargap=0.02)
                fig.update_xaxes(title=dict(text=f"Écart ({UNITE})", font=dict(color=INK_2)))
                afficher(fig, "histogramme_ecarts")
            with c2, st.container(border=True):
                carte("Écart moyen par campagne", "Bleu = la référence fait mieux · rouge = moins bien")
                ga = E.groupby(C["annee"])["Écart"].agg(["mean", "count"]).reset_index()
                fig = go.Figure(go.Bar(
                    x=ga[C["annee"]], y=ga["mean"], marker_color=[POS if v >= 0 else NEG for v in ga["mean"]],
                    text=[fmt(v, 1) for v in ga["mean"]], textposition="outside", cliponaxis=False,
                    textfont=dict(color=INK, size=10), customdata=ga["count"],
                    hovertemplate="<b>%{x}</b><br>Écart moyen : %{y:.1f} " + UNITE +
                                  "<br>%{customdata} essais<extra></extra>"))
                mise_en_page(fig, h=380, y_titre=f"Écart ({UNITE})", legende=False)
                fig.update_xaxes(tickangle=-45)
                afficher(fig, "ecarts_campagne")

            with st.container(border=True):
                dims = {"Secteur": C["secteur"], "Département": C["dpt"], "Type de sol": C["sol"],
                        "Système": C["systeme"], "Culture": C["culture"]}
                dims = {k_: v for k_, v in dims.items() if v in E}
                h1, h2 = st.columns([3, 1])
                with h1:
                    carte("Écart moyen selon le contexte", "Trait = intervalle de confiance à 95 %")
                dim = h2.selectbox("Regrouper par", list(dims), key="dim_ecart", label_visibility="collapsed")
                gd = stats_groupe(E, dims[dim], "Écart").sort_values("mean")
                lab = gd[dims[dim]].astype(str)
                if dim == "Département":
                    lab = lab.map(lambda v: f"{v} – {DPT_NOMS.get(v, '')}")
                lab = [f"{l_}  <span style='color:#999'>n={n_}</span>" for l_, n_ in zip(lab, gd["count"])]
                fig = go.Figure(go.Bar(
                    y=lab, x=gd["mean"], orientation="h",
                    marker_color=[POS if v >= 0 else NEG for v in gd["mean"]],
                    error_x=dict(type="data", array=gd["ic95"], color="#777", thickness=1, width=3),
                    text=[fmt(v, 1) for v in gd["mean"]], textposition="inside", insidetextanchor="start",
                    textfont=dict(color="white", size=11), customdata=gd["count"],
                    hovertemplate="<b>%{y}</b><br>%{x:.1f} " + UNITE + " (n=%{customdata})<extra></extra>"))
                mise_en_page(fig, h=max(260, 34 * len(gd) + 80), legende=False)
                fig.update_xaxes(title=dict(text=f"Écart {ref} − {tem} ({UNITE})"), gridcolor=GRID, showgrid=True,
                                 zeroline=True, zerolinecolor="#999")
                fig.update_yaxes(showgrid=False, automargin=True)
                afficher(fig, "ecarts_contexte")

# ---------------------------------------------------------------- 3. ÉVOLUTION
with t3:
    with st.container(border=True):
        h1, h2 = st.columns([3, 1])
        with h1:
            carte(f"Évolution du {variable.lower()} par campagne",
                  "Moyenne par pratique · cliquez la légende pour afficher/masquer (pratiques rares masquées par défaut)")
        bande = h2.toggle("Intervalle de confiance", value=True, key="bande_ic")
        ge = stats_groupe(dff, [C["annee"], C["modalite"]], VAR)
        fig = go.Figure()
        for p in pratiques_presentes:
            s = ge[ge[C["modalite"]] == p].set_index(C["annee"])
            if s.empty:
                continue
            camp_vis = sorted(dff[C["annee"]].unique())
            s = s.reindex(camp_vis).reset_index().rename(columns={"index": C["annee"]})
            col = COUL[p]
            rare = (dff[C["modalite"]] == p).sum() < 30 and not st.session_state["f_pratiques"]
            if bande and s["ic95"].notna().any() and not rare:
                r, gg, bb = (int(col[i:i + 2], 16) for i in (1, 3, 5))
                sb = s.dropna(subset=["mean"])
                lo, hi = sb["mean"] - sb["ic95"].fillna(0), sb["mean"] + sb["ic95"].fillna(0)
                fig.add_trace(go.Scatter(x=list(sb[C["annee"]]) + list(sb[C["annee"]])[::-1],
                                         y=list(hi) + list(lo)[::-1], fill="toself",
                                         fillcolor=f"rgba({r},{gg},{bb},0.12)", line=dict(width=0),
                                         hoverinfo="skip", showlegend=False))
            fig.add_trace(go.Scatter(
                x=s[C["annee"]], y=s["mean"], name=p, mode="lines+markers",
                visible=True if (dff[C["modalite"]] == p).sum() >= 30 or st.session_state["f_pratiques"] else "legendonly",
                line=dict(color=col, width=2), connectgaps=False,
                marker=dict(size=8, color=col, line=dict(color="white", width=2)),
                customdata=s["count"],
                hovertemplate=p + " : <b>%{y:.1f}</b> " + UNITE + " (n=%{customdata})<extra></extra>"))
        mise_en_page(fig, h=460, y_titre=f"{variable} ({UNITE})")
        fig.update_layout(hovermode="x unified")
        fig.update_xaxes(categoryorder="array", categoryarray=sorted(dff[C["annee"]].unique()))
        fig.update_xaxes(showspikes=True, spikecolor="#bbb", spikethickness=1, spikedash="dot", tickangle=-45)
        afficher(fig, "evolution")

    with st.container(border=True):
        carte("Nombre d'observations par campagne", "Pour juger de la solidité de chaque point")
        nb = dff.groupby([C["annee"], C["modalite"]]).size().reset_index(name="n")
        fig = go.Figure()
        for p in pratiques_presentes:
            s = nb[nb[C["modalite"]] == p]
            fig.add_trace(go.Bar(x=s[C["annee"]], y=s["n"], name=p, marker_color=COUL[p],
                                 marker_line=dict(color="white", width=1),
                                 hovertemplate=p + " : %{y}<extra></extra>"))
        mise_en_page(fig, h=260, y_titre="Observations")
        fig.update_layout(barmode="stack", hovermode="x unified", barcornerradius=2,
                          legend_traceorder="normal")
        fig.update_xaxes(tickangle=-45)
        afficher(fig, "effectifs")

# ---------------------------------------------------------------- 4. TERRITOIRES
with t4:
    with st.container(border=True):
        dims = {"Secteur": C["secteur"], "Département": C["dpt"], "Type de sol": C["sol"],
                "Commune": C["commune"], "Culture": C["culture"], "Système": C["systeme"]}
        dims = {k_: v for k_, v in dims.items() if v in dff}
        q1, q2, q3 = st.columns(3)
        dim = q1.selectbox("Lignes", list(dims), key="dim_carte")
        mesures = [f"Moyenne – {p}" for p in pratiques_presentes]
        if TEMOINS:
            mesures = [f"Écart {REF} − {t}" for t in TEMOINS] + mesures
        mesure = q2.selectbox("Valeur affichée", mesures, key="mesure_carte")
        nmin = q3.slider("Essais minimum par case", 1, 10, 1, key="nmin_carte")

        carte(f"{mesure} — {variable.lower()} ({UNITE})", "Survolez une case pour voir le nombre d'essais")
        if mesure.startswith("Écart"):
            tem = mesure.split(" − ")[1]
            base = ecarts(PIV, REF, tem).rename(columns={"Écart": "_v"})
            divergent = True
        else:
            p = mesure.split(" – ")[1]
            base = dff[dff[C["modalite"]] == p].rename(columns={VAR: "_v"})
            divergent = False
        if base.empty:
            st.info("Pas de données pour cette combinaison.")
        else:
            agg = base.groupby([dims[dim], C["annee"]])["_v"].agg(["mean", "count"]).reset_index()
            agg.loc[agg["count"] < nmin, "mean"] = np.nan
            z = agg.pivot(index=dims[dim], columns=C["annee"], values="mean")
            n = agg.pivot(index=dims[dim], columns=C["annee"], values="count").reindex_like(z)
            z = z.dropna(how="all")
            n = n.reindex(z.index)
            if z.empty:
                st.info("Aucune case n'atteint le nombre minimum d'essais.")
            else:
                z = z.loc[z.mean(axis=1).sort_values().index]
                n = n.reindex(z.index)
                ylab = [f"{v} – {DPT_NOMS.get(v, '')}" if dim == "Département" else str(v) for v in z.index]
                if divergent:
                    lim = float(np.nanpercentile(np.abs(z.values), 95)) or 1.0
                    cs = [[0, NEG], [0.5, NEUTRE], [1, POS]]
                    zmin, zmax = -lim, lim
                else:
                    cs = [[i / (len(SEQ) - 1), c] for i, c in enumerate(SEQ)]
                    zmin, zmax = np.nanmin(z.values), np.nanmax(z.values)
                txt = np.where(np.isnan(z.values), "", np.vectorize(lambda v: fmt(v, 0))(np.nan_to_num(z.values)))
                fig = go.Figure(go.Heatmap(
                    z=z.values, x=z.columns, y=ylab, colorscale=cs, zmin=zmin, zmax=zmax,
                    text=txt, texttemplate="%{text}", textfont=dict(size=10),
                    customdata=n.values, xgap=2, ygap=2,
                    colorbar=dict(title=dict(text=UNITE, side="right"), thickness=12, outlinewidth=0),
                    hovertemplate="<b>%{y}</b> · %{x}<br>%{z:.1f} " + UNITE + "<br>n = %{customdata}<extra></extra>"))
                mise_en_page(fig, h=min(1400, max(320, 26 * len(z) + 140)), legende=False)
                fig.update_layout(margin=dict(t=70))
                fig.update_xaxes(side="top", tickangle=-45)
                fig.update_yaxes(showgrid=False, automargin=True)
                afficher(fig, "carte_chaleur")
                if divergent:
                    st.caption("Bleu : la pratique agriculteur fait mieux que le témoin · rouge : moins bien · gris : écart nul.")

# ---------------------------------------------------------------- 5. PAR ESSAI
with t5:
    if PIV.empty:
        st.info("Aucun essai.")
    else:
        mode = st.segmented_control("Affichage", ["Tous les essais", "Une campagne", "Suivi d'une commune"],
                                    default="Tous les essais", key="mode_essai")
        mode = mode or "Tous les essais"
        P = PIV.copy()
        titre = "Tous les essais sélectionnés"
        if mode == "Une campagne":
            camp = st.selectbox("Campagne", sorted(P[C["annee"]].unique(), reverse=True), key="camp_essai")
            P = P[P[C["annee"]] == camp]
            P["_lab"] = P[C["commune"]] + " · " + P[C["culture"]]
            titre = f"Campagne {camp}"
        elif mode == "Suivi d'une commune":
            comm_counts = P[C["commune"]].value_counts()
            comm = st.selectbox("Commune", comm_counts.index.tolist(), key="comm_essai",
                                format_func=lambda v: f"{v} ({comm_counts[v]} essais)")
            P = P[P[C["commune"]] == comm].sort_values(C["annee"])
            P["_lab"] = P[C["annee"]] + " · " + P[C["culture"]]
            titre = f"{comm} — évolution au fil des campagnes"
        else:
            P["_lab"] = P[C["commune"]] + " · " + P[C["culture"]] + " · " + P[C["annee"]]

        tri = st.radio("Trier par", ["Campagne", f"{REF} (décroissant)", "Écart au témoin (décroissant)"],
                       horizontal=True, key="tri_essai",
                       index=0) if mode != "Suivi d'une commune" else "Campagne"
        if tri.startswith(REF) and REF in P:
            P = P.sort_values(REF, ascending=False)
        elif tri.startswith("Écart") and kpi_tem and kpi_tem in P and REF in P:
            P = P.assign(_e=P[REF] - P[kpi_tem]).sort_values("_e", ascending=False, na_position="last")
        elif mode != "Suivi d'une commune":
            P = P.sort_values([C["annee"], C["commune"]])

        PAR_PAGE = 25
        n_pages = max(1, int(np.ceil(len(P) / PAR_PAGE)))
        page = 1
        if n_pages > 1:
            page = st.number_input(f"Page (sur {n_pages}) — {len(P)} essais, {PAR_PAGE} par page",
                                   1, n_pages, 1, key=f"page_{mode}")
        S = P.iloc[(page - 1) * PAR_PAGE: page * PAR_PAGE]
        prat = [p for p in pratiques_presentes if p in S and S[p].notna().any()]

        with st.container(border=True):
            fig = go.Figure()
            for p in prat:
                fig.add_trace(go.Bar(
                    y=S["_lab"], x=S[p], name=p, marker_color=COUL[p], orientation="h",
                    text=[fmt(v, 1) if pd.notna(v) else "" for v in S[p]],
                    textposition="outside", textfont=dict(size=10, color=INK_2), cliponaxis=False,
                    customdata=np.c_[S[C["secteur"]] if C["secteur"] in S else [""] * len(S),
                                     S[C["sol"]] if C["sol"] in S else [""] * len(S)],
                    hovertemplate="<b>%{y}</b><br>" + p + " : %{x:.1f} " + UNITE +
                                  "<br>Secteur : %{customdata[0]}<br>Sol : %{customdata[1]}<extra></extra>"))
            h = max(320, len(S) * (14 * max(1, len(prat)) + 14) + 110)
            mise_en_page(fig, f"{titre} — {variable.lower()} ({UNITE})", h=h)
            fig.update_layout(barmode="group", bargap=0.25, bargroupgap=0.05, legend_traceorder="normal")
            fig.update_yaxes(autorange="reversed", showgrid=False, automargin=True, tickfont=dict(size=11, color=INK))
            fig.update_xaxes(showgrid=True, gridcolor=GRID, rangemode="tozero",
                             title=dict(text=f"{variable} ({UNITE})", font=dict(color=INK_2)))
            afficher(fig, "par_essai")
            st.caption("📥 Icône appareil photo (en haut à droite du graphique) : export PNG haute définition.")

# ---------------------------------------------------------------- 6. DONNÉES
with t6:
    vue = st.segmented_control("Vue", ["Observations", "Tableau par essai"], default="Observations", key="vue_data")
    vue = vue or "Observations"
    if vue == "Observations":
        cols = [c for c in [C["annee"], C["modalite"], C["culture"], C["dpt"], C["secteur"], C["commune"],
                            C["sol"], C["systeme"], C["travail"], C["variete"], C["precedent"], C["technicien"],
                            C["rdt"], C["proteine"], C["ps"], C["calibrage"], C["remarque"]] if c in dff]
        T = dff[cols].sort_values([C["annee"], C["commune"], C["modalite"]])
    else:
        T = PIV.copy()
        if TEMOINS:
            for t in TEMOINS:
                if t in T and REF in T:
                    T[f"Écart vs {t.lower()}"] = T[REF] - T[t]
    num_cfg = {c: st.column_config.NumberColumn(c, format="%.1f") for c in T.select_dtypes("number").columns}
    if C["rdt"] in T:
        num_cfg[C["rdt"]] = st.column_config.ProgressColumn(
            "Rdt net (q/ha)", format="%.1f", min_value=0, max_value=float(df[C["rdt"]].max()))
    st.dataframe(T, width="stretch", height=480, hide_index=True, column_config=num_cfg)

    d1, d2, _ = st.columns([1, 1, 2])
    d1.download_button("⬇️ CSV", T.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       file_name="ORGC_selection.csv", mime="text/csv", width="stretch")
    xbuf = io.BytesIO()
    with pd.ExcelWriter(xbuf, engine="openpyxl") as w:
        dff.drop(columns=["Site"], errors="ignore").to_excel(w, sheet_name="Observations", index=False)
        PIV.to_excel(w, sheet_name="Par essai", index=False)
    d2.download_button("⬇️ Excel", xbuf.getvalue(), file_name="ORGC_selection.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       width="stretch")
    st.caption(f"{len(T):,} lignes affichées".replace(",", " "))