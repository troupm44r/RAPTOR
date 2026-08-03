import os
import tkinter as tk
from tkinter import messagebox, ttk
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# ==========================================
# CONFIGURATION DU CHEMIN DU FICHIER EXCEL
# ==========================================
FICHIER_EXCEL = "synthese ORGC 2024-25.xlsx"
ONGLET_BDD = "BDD épurée"

COLONNES = {
    "annee": "Campagne",
    "modalite": "Pratique",  
    "technicien": "Technicien",
    "dpt": "Dpt",
    "secteur": "Secteur",
    "commune": "Commune",
    "sol": "Type sol",
    "systeme": "Système",
    "culture": "Culture",
    "rdt": "Rdt net(q/ha)",  
    "proteine": "protéine",
    "ps": "PS",
    "calibrage": "calibrage",
    "remarque": "remarque",
}


class MultiChoiceCombobox(tk.Frame):
    """Composant personnalisé : Un menu déroulant contenant des cases à cocher"""
    def __init__(self, parent, choices, callback):
        super().__init__(parent, bg="white", relief="solid", bd=1)
        self.choices = choices
        self.callback = callback
        self.vars = {}

        # En-tête simulant une Combobox
        self.entry_frame = tk.Frame(self, bg="white")
        self.entry_frame.pack(fill=tk.X)

        self.lbl_display = tk.Label(self.entry_frame, text="Sélectionner les pratiques...", bg="white", anchor="w", font=("Segoe UI", 9))
        self.lbl_display.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5, pady=4)

        self.lbl_arrow = tk.Label(self.entry_frame, text="▼", bg="#E5E7EB", fg="#4B5563", width=3, relief="flat")
        self.lbl_arrow.pack(side=tk.RIGHT, fill=tk.Y)

        # Liaison des clics pour ouvrir/fermer le menu déroulant
        self.entry_frame.bind("<Button-1>", self.toggle_dropdown)
        self.lbl_display.bind("<Button-1>", self.toggle_dropdown)
        self.lbl_arrow.bind("<Button-1>", self.toggle_dropdown)

        # Fenêtre flottante (Dropdown)
        self.dropdown = tk.Toplevel(self)
        self.dropdown.withdraw()
        self.dropdown.overrideredirect(True)
        self.dropdown.configure(bg="white", relief="solid", bd=1)

        # Remplissage des choix avec cases à cocher (Tout coché par défaut)
        for choice in self.choices:
            var = tk.BooleanVar(value=False)
            self.vars[choice] = var
            cb = tk.Checkbutton(
                self.dropdown, text=choice, variable=var, bg="white", anchor="w",
                font=("Segoe UI", 9), command=self._on_check_change
            )
            cb.pack(fill=tk.X, padx=10, pady=3)

        # Ferme automatiquement la liste quand la souris quitte le menu déroulant
        self.dropdown.bind("<Leave>", lambda e: self.dropdown.withdraw())

    def toggle_dropdown(self, event=None):
        if self.dropdown.winfo_viewable():
            self.dropdown.withdraw()
        else:
            # Positionnement précis sous l'en-tête
            x = self.winfo_rootx()
            y = self.winfo_rooty() + self.winfo_height()
            w = self.winfo_width()
            self.dropdown.geometry(f"{w}x{len(self.choices)*30+10}+{x}+{y}")
            self.dropdown.deiconify()
            self.dropdown.lift()

    def _on_check_change(self):
        selected = [c for c, v in self.vars.items() if v.get()]
        if not selected:
            self.lbl_display.config(text="Aucune sélection")
        elif len(selected) == len(self.choices):
            self.lbl_display.config(text="TOUTES LES PRATIQUES")
        else:
            self.lbl_display.config(text=f"{len(selected)} pratique(s) cochée(s)")
        self.callback()

    def get_selected(self):
        return [c for c, v in self.vars.items() if v.get()]


class ORGCAnalyticsApp:

    def __init__(self, root):
        self.root = root
        self.root.title("ORGC Analytics — Filtres Avancés & Données Épurées")
        self.root.geometry("1300x850")
        self.root.minsize(1100, 750)

        if not self.load_real_data():
            self.root.destroy()
            return

        self.setup_styles()
        self.create_layout()
        self.populate_filters()
        self.update_dashboard()

    def load_real_data(self):
        if not os.path.exists(FICHIER_EXCEL):
            messagebox.showerror(
                "Fichier introuvable",
                f"Le fichier '{FICHIER_EXCEL}' est introuvable.\n\nVeuillez le placer dans le même dossier.",
            )
            return False

        try:
            self.df = pd.read_excel(FICHIER_EXCEL, sheet_name=ONGLET_BDD)
            self.df.columns = [str(c).strip() for c in self.df.columns]

            colonnes_vitales = ["annee", "modalite", "commune", "culture", "rdt"]
            manquantes = [COLONNES[k] for k in colonnes_vitales if COLONNES[k] not in self.df.columns]

            if manquantes:
                messagebox.showerror("En-têtes manquants", f"Colonnes introuvables :\n{manquantes}")
                return False

            # Nettoyage textuel global
            for col_key in ["annee", "modalite", "commune", "culture", "sol", "systeme", "secteur", "dpt"]:
                col_name = COLONNES[col_key]
                if col_name in self.df.columns:
                    self.df[col_name] = self.df[col_name].astype(str).str.strip()

            # --- CORRECTION 1 : VILLES ET PRATIQUES EN MAJUSCULES ---
            self.df[COLONNES["commune"]] = self.df[COLONNES["commune"]].str.upper()
            self.df[COLONNES["modalite"]] = self.df[COLONNES["modalite"]].str.upper()

            return True
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de la lecture du fichier Excel :\n{str(e)}")
            return False

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", background="#F5F6F8", foreground="#333333")
        style.configure("TLabelframe", background="#FFFFFF", bordercolor="#D1D5DB", relief="solid", borderwidth=1)
        style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"), foreground="#1F2937", background="#FFFFFF")
        style.configure("TLabel", background="#FFFFFF", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 9, "bold"), background="#059669", foreground="white")
        style.map("TButton", background=[("active", "#047857")])

    def create_layout(self):
        banner = tk.Frame(self.root, bg="#0F172A", height=60)
        banner.pack(fill=tk.X, side=tk.TOP)
        banner.pack_propagate(False)

        tk.Label(
            banner,
            text="ORGC Analytics — Comparatif Multi-Pratiques Déroulant",
            fg="#F8FAFC",
            bg="#0F172A",
            font=("Segoe UI", 12, "bold"),
        ).pack(side=tk.LEFT, padx=15, pady=15)

        main_body = tk.Frame(self.root, bg="#F5F6F8")
        main_body.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # PANNEAU GAUCHE
        left_panel = tk.Frame(main_body, width=340, bg="#F5F6F8")
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        left_panel.pack_propagate(False)

        # --- CORRECTION 2 : LISTE DÉROULANTE À COCHER ---
        grp_modalite = ttk.LabelFrame(left_panel, text=" 1. PRATIQUES À AFFICHER ")
        grp_modalite.pack(fill=tk.X, pady=(0, 10))

        toutes_modalites = sorted(list(self.df[COLONNES["modalite"]].dropna().unique().astype(str)))
        
        # Injection du nouveau composant multi-sélection déroulant
        self.combo_multi_pratiques = MultiChoiceCombobox(grp_modalite, toutes_modalites, self.update_dashboard)
        self.combo_multi_pratiques.pack(fill=tk.X, padx=10, pady=15)

        # 2. Bloc des Filtres Agronomiques
        grp_filtres = ttk.LabelFrame(left_panel, text=" 2. FILTRES DE SEGMENTATION ")
        grp_filtres.pack(fill=tk.BOTH, expand=True)

        self.filtres_config = [
            ("annee", "Campagne"),
            ("culture", "Culture"),
            ("commune", "Commune (MAJ)"),
            ("dpt", "Département"),
            ("secteur", "Secteur"),
            ("sol", "Type de sol"),
            ("systeme", "Système"),
        ]

        self.variables_filtres = {}
        self.widgets_combobox = {}

        for key, label_text in self.filtres_config:
            lbl = ttk.Label(grp_filtres, text=f"{label_text} :")
            lbl.pack(anchor=tk.W, padx=10, pady=(4, 1))

            var = tk.StringVar(value="TOUTES")
            self.variables_filtres[key] = var

            cb = ttk.Combobox(grp_filtres, textvariable=var, state="readonly")
            cb.pack(fill=tk.X, padx=10, pady=(0, 2))
            cb.bind("<<ComboboxSelected>>", lambda e: self.update_dashboard())
            self.widgets_combobox[key] = cb

        ttk.Button(grp_filtres, text="Réinitialiser les filtres", command=self.reset_filters).pack(fill=tk.X, padx=10, pady=15)

        # PANNEAU DROIT
        right_panel = tk.Frame(main_body, bg="#F5F6F8")
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        self.grp_stats = ttk.LabelFrame(right_panel, text=" SYNTHÈSE STATISTIQUE DES PRATIQUES ")
        self.grp_stats.pack(fill=tk.X, pady=(0, 10))

        self.lbl_stats_txt = tk.Label(
            self.grp_stats,
            text="",
            justify=tk.LEFT,
            font=("Consolas", 10),
            bg="#F8FAFC",
            fg="#1E293B",
            relief="sunken",
            borderwidth=1,
            padx=12,
            pady=12,
        )
        self.lbl_stats_txt.pack(fill=tk.X, padx=10, pady=10)

        self.grp_graph = ttk.LabelFrame(right_panel, text=" RENDEMENTS NETS COMPARÉS (q/ha) ")
        self.grp_graph.pack(fill=tk.BOTH, expand=True)

        self.fig, self.ax = plt.subplots(figsize=(6, 4), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.grp_graph)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    def populate_filters(self):
        for key, _ in self.filtres_config:
            col_name = COLONNES[key]
            if col_name in self.df.columns:
                valeurs = ["TOUTES"] + sorted(list(self.df[col_name].dropna().unique().astype(str)))
                self.widgets_combobox[key]["values"] = valeurs
            else:
                self.widgets_combobox[key]["values"] = ["TOUTES"]
        self.reset_filters(update=False)

    def reset_filters(self, update=True):
        for var in self.variables_filtres.values():
            var.set("TOUTES")
        if update:
            self.update_dashboard()

    def update_dashboard(self):
        dff = self.df.copy()

        # 1. Application des filtres classiques
        for key, var in self.variables_filtres.items():
            valeur = var.get()
            if valeur != "TOUTES":
                dff = dff[dff[COLONNES[key]].astype(str) == valeur]

        # 2. Récupération des pratiques cochées dans notre combobox personnalisée
        pratiques_cochees = self.combo_multi_pratiques.get_selected()

        self.ax.clear()

        if not pratiques_cochees:
            self.lbl_stats_txt.config(text="⚠️ Veuillez cocher au moins une pratique dans la liste déroulante.")
            self.ax.text(0.5, 0.5, "Aucune pratique cochée", ha="center", va="center", color="#DC2626", transform=self.ax.transAxes)
            self.canvas.draw()
            return

        dff = dff[dff[COLONNES["modalite"]].isin(pratiques_cochees)]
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
            self.lbl_stats_txt.config(text="⚠️ Aucun essai trouvé combinant ces filtres et ces pratiques.")
            self.ax.text(0.5, 0.5, "Pas de données correspondantes", ha="center", va="center", color="#DC2626", transform=self.ax.transAxes)
            self.canvas.draw()
            return

        # Synthèse textuelle
        txt_stats = f"• Nombre d'essais (N) identifiés : {n_essais} site(s)\n"
        txt_stats += "• Rendements moyens constatés sur cette sélection :\n"
        for p in pratiques_cochees:
            if p in df_pivot.columns:
                moy_p = df_pivot[p].mean()
                txt_stats += f"   - {p} : {moy_p:.1f} q/ha\n"
        self.lbl_stats_txt.config(text=txt_stats)

        # Graphique multi-barres
        if n_essais > 12:
            df_plot = df_pivot.groupby(COLONNES["commune"])[pratiques_cochees].mean().reset_index()
            labels_x = df_plot[COLONNES["commune"]].astype(str)
            sub_title = "(Moyennes regroupées par Commune)"
        else:
            df_plot = df_pivot.copy()
            labels_x = df_plot[COLONNES["commune"]].astype(str) + " (" + df_plot[COLONNES["annee"]].astype(str) + ")"
            sub_title = "(Détail individuel par site)"

        indices = np.arange(len(df_plot))
        n_bars = len(pratiques_cochees)
        total_width = 0.8
        single_bar_width = total_width / n_bars
        
        # Palette de couleurs fixes
        couleurs = ["#1E40AF", "#C2410C", "#065F46", "#7E22CE", "#9A3412", "#374151"]

        for idx, p in enumerate(pratiques_cochees):
            if p in df_plot.columns:
                offset = (idx - (n_bars - 1) / 2) * single_bar_width
                self.ax.bar(
                    indices + offset, 
                    df_plot[p], 
                    single_bar_width, 
                    label=p, 
                    color=couleurs[idx % len(couleurs)],
                    edgecolor="none"
                )

        self.ax.set_ylabel("Rendement Net (q/ha)", fontsize=10, fontweight="bold")
        self.ax.set_title(f"Analyse multi-conduites agronomiques\n{sub_title}", fontsize=11, color="#0F172A", fontweight="bold")
        self.ax.set_xticks(indices)
        self.ax.set_xticklabels(labels_x, rotation=20, ha="right", fontsize=9)
        self.ax.legend(frameon=True, facecolor="white", edgecolor="#E2E8F0")
        self.ax.grid(axis="y", linestyle="--", alpha=0.4)

        for edge in ["top", "right"]:
            self.ax.spines[edge].set_visible(False)

        self.fig.tight_layout()
        self.canvas.draw()


if __name__ == "__main__":
    root = tk.Tk()
    app = ORGCAnalyticsApp(root)
    root.mainloop()