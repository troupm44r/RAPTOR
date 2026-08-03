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


class CheckListCombobox(tk.Frame):
    """
    Menu déroulant à cases à cocher.
    """

    def __init__(self, parent, choices, callback, label_singulier="élément", placeholder="Tous", default_checked=True):
        super().__init__(parent, bg="white", relief="solid", bd=1)
        self.callback = callback
        self.label_singulier = label_singulier
        self.placeholder = placeholder
        self.all_choices = list(choices)
        self.choices = list(choices)
        self.vars = {}
        self.is_open = False
        self.default_checked = default_checked

        # En-tête simulant une Combobox
        self.entry_frame = tk.Frame(self, bg="white", cursor="hand2")
        self.entry_frame.pack(fill=tk.X)

        self.lbl_display = tk.Label(
            self.entry_frame, text=placeholder, bg="white", anchor="w",
            font=("Segoe UI", 9), cursor="hand2"
        )
        self.lbl_display.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6, pady=5)

        self.lbl_arrow = tk.Label(
            self.entry_frame, text="▼", bg="#E5E7EB", fg="#4B5563", width=3,
            relief="flat", cursor="hand2"
        )
        self.lbl_arrow.pack(side=tk.RIGHT, fill=tk.Y)

        self.entry_frame.bind("<Button-1>", self.toggle_dropdown)
        self.lbl_display.bind("<Button-1>", self.toggle_dropdown)
        self.lbl_arrow.bind("<Button-1>", self.toggle_dropdown)

        # Fenêtre flottante (Dropdown)
        self.dropdown = tk.Toplevel(self)
        self.dropdown.withdraw()
        self.dropdown.overrideredirect(True)
        self.dropdown.configure(bg="white")
        self.border_frame = tk.Frame(self.dropdown, bg="#9CA3AF", bd=0)
        self.border_frame.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)

        # Barre d'actions
        action_bar = tk.Frame(self.border_frame, bg="#F3F4F6")
        action_bar.pack(fill=tk.X)
        tk.Button(
            action_bar, text="Tout cocher", font=("Segoe UI", 8), bg="#F3F4F6",
            relief="flat", command=self.select_all, cursor="hand2"
        ).pack(side=tk.LEFT, padx=4, pady=2)
        tk.Button(
            action_bar, text="Tout décocher", font=("Segoe UI", 8), bg="#F3F4F6",
            relief="flat", command=self.deselect_all, cursor="hand2"
        ).pack(side=tk.LEFT, padx=4, pady=2)

        # Zone scrollable pour les cases à cocher
        self.canvas_zone = tk.Canvas(self.border_frame, bg="white", highlightthickness=0)
        self.items_frame = tk.Frame(self.canvas_zone, bg="white")

        self.items_frame.bind(
            "<Configure>",
            lambda e: self.canvas_zone.configure(scrollregion=self.canvas_zone.bbox("all"))
        )
        self.canvas_zone.create_window((0, 0), window=self.items_frame, anchor="nw")

        # Scrollbar verticale plus visible
        self.scrollbar = tk.Scrollbar(self.border_frame, orient="vertical", command=self.canvas_zone.yview, bg="#D1D5DB", activebackground="#9CA3AF", width=16)
        self.canvas_zone.configure(yscrollcommand=self.scrollbar.set)

        self.canvas_zone.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.canvas_zone.bind("<Enter>", lambda e: self.canvas_zone.bind_all("<MouseWheel>", self._on_mousewheel))
        self.canvas_zone.bind("<Leave>", lambda e: self.canvas_zone.unbind_all("<MouseWheel>"))

        self.set_choices(self.all_choices, preserve_selection=False)
        self.root_widget = self.winfo_toplevel()

    def _on_mousewheel(self, event):
        self.canvas_zone.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def set_choices(self, choices, preserve_selection=True):
        anciennes_selections = self.get_selected() if preserve_selection else []

        for widget in self.items_frame.winfo_children():
            widget.destroy()

        self.choices = list(choices)
        self.vars = {}

        for choice in self.choices:
            valeur_initiale = choice in anciennes_selections
            var = tk.BooleanVar(value=valeur_initiale)
            self.vars[choice] = var
            cb = tk.Checkbutton(
                self.items_frame, text=choice, variable=var, bg="white", anchor="w",
                font=("Segoe UI", 9), command=self._on_check_change, cursor="hand2",
                activebackground="#F3F4F6", selectcolor="white"
            )
            cb.pack(fill=tk.X, padx=10, pady=3)

        self._update_label()

    def toggle_dropdown(self, event=None):
        if self.is_open:
            self.close_dropdown()
        else:
            self.open_dropdown()

    def open_dropdown(self):
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        w = max(self.winfo_width(), 220)
        nb_items = max(len(self.choices), 1)
        h = min(nb_items * 28 + 40, 500)
        self.dropdown.geometry(f"{w}x{h}+{x}+{y}")
        self.dropdown.deiconify()
        self.dropdown.lift()
        self.is_open = True
        self.root_widget.bind_all("<Button-1>", self._check_click_outside, add="+")

    def close_dropdown(self):
        self.dropdown.withdraw()
        self.is_open = False
        try:
            self.root_widget.unbind_all("<Button-1>")
        except Exception:
            pass

    def _check_click_outside(self, event):
        widget_clique = event.widget
        widgets_internes = (self.entry_frame, self.lbl_display, self.lbl_arrow)
        if widget_clique in widgets_internes:
            return
        dans_dropdown = str(widget_clique).startswith(str(self.dropdown))
        if not dans_dropdown:
            self.close_dropdown()

    def select_all(self):
        for var in self.vars.values():
            var.set(True)
        self._on_check_change()

    def deselect_all(self):
        for var in self.vars.values():
            var.set(False)
        self._on_check_change()

    def _update_label(self):
        selected = self.get_selected()
        if not selected:
            self.lbl_display.config(text=f"Aucun {self.label_singulier} sélectionné")
        elif len(selected) == len(self.all_choices):
            self.lbl_display.config(text=self.placeholder)
        elif len(selected) == 1:
            self.lbl_display.config(text=selected[0])
        else:
            self.lbl_display.config(text=f"{len(selected)} {self.label_singulier}(s) sélectionné(s)")

    def _on_check_change(self):
        self._update_label()
        self.callback()

    def get_selected(self):
        return [c for c, v in self.vars.items() if v.get()]

    def get_selected_set(self):
        return set(self.get_selected())

    def is_all_selected(self):
        return len(self.get_selected()) == len(self.all_choices)


class ORGCAnalyticsApp:

    def __init__(self, root):
        self.root = root
        self.root.title("ORGC Analytics — Filtres")
        self.root.geometry("1400x880")
        self.root.minsize(1150, 780)

        if not self.load_real_data():
            self.root.destroy()
            return

        self.setup_styles()
        self.create_layout()
        self.populate_filters(initial=True)
        self.update_dashboard()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def on_close(self):
        try:
            for toplevel in getattr(self, "_toplevels_dropdown", []):
                try:
                    toplevel.destroy()
                except Exception:
                    pass
            plt.close(self.fig)
            plt.close("all")
            self.root.quit()
            self.root.destroy()
        finally:
            os._exit(0)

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

            for col_key in ["annee", "modalite", "commune", "culture", "sol", "systeme", "secteur", "dpt"]:
                col_name = COLONNES[col_key]
                if col_name in self.df.columns:
                    self.df[col_name] = self.df[col_name].astype(str).str.strip()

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
            text="ORGC Analytics — Filtres",
            fg="#F8FAFC",
            bg="#0F172A",
            font=("Segoe UI", 12, "bold"),
        ).pack(side=tk.LEFT, padx=15, pady=15)

        main_body = tk.Frame(self.root, bg="#F5F6F8")
        main_body.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # PANNEAU GAUCHE
        left_panel = tk.Frame(main_body, width=360, bg="#F5F6F8")
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        left_panel.pack_propagate(False)

        # --- 1. Pratiques à afficher ---
        grp_modalite = ttk.LabelFrame(left_panel, text=" 1. Pratiques à afficher ")
        grp_modalite.pack(fill=tk.X, pady=(0, 10))

        toutes_modalites = sorted(list(self.df[COLONNES["modalite"]].dropna().unique().astype(str)))
        if not hasattr(self, "_toplevels_dropdown"):
            self._toplevels_dropdown = []

        self.combo_pratiques = CheckListCombobox(
            grp_modalite, toutes_modalites, self.on_filters_changed,
            label_singulier="pratique", placeholder="TOUTES LES PRATIQUES"
        )
        self._toplevels_dropdown.append(self.combo_pratiques.dropdown)
        self.combo_pratiques.pack(fill=tk.X, padx=10, pady=10)

        # --- 2. Commune et Année ---
        grp_filtres_part1 = ttk.LabelFrame(left_panel, text=" 2. Commune et Année ")
        grp_filtres_part1.pack(fill=tk.X, pady=(0, 10))

        self.filtres_part1_config = [
            ("commune", "Commune (MAJ)"),
            ("annee", "Campagne"),
        ]

        self.combos_filtres_part1 = {}

        for key, label_text in self.filtres_part1_config:
            lbl = ttk.Label(grp_filtres_part1, text=f"{label_text} :", background="#FFFFFF")
            lbl.pack(anchor=tk.W, padx=10, pady=(6, 1))

            combo = CheckListCombobox(
                grp_filtres_part1, [], self.on_filters_changed,
                label_singulier=label_text.lower(), placeholder=f"TOUS ({label_text.upper()})",
                default_checked=False
            )
            combo.pack(fill=tk.X, padx=10, pady=(0, 8))
            self.combos_filtres_part1[key] = combo
            self._toplevels_dropdown.append(combo.dropdown)

        # --- 3. Autres filtres ---
        grp_filtres_part2 = ttk.LabelFrame(left_panel, text=" 3. Autres filtres ")
        grp_filtres_part2.pack(fill=tk.BOTH, expand=True)

        # Zone scrollable
        filtres_canvas = tk.Canvas(grp_filtres_part2, bg="#FFFFFF", highlightthickness=0)
        filtres_scroll = ttk.Scrollbar(grp_filtres_part2, orient="vertical", command=filtres_canvas.yview)
        filtres_inner = tk.Frame(filtres_canvas, bg="#FFFFFF")

        filtres_inner.bind(
            "<Configure>",
            lambda e: filtres_canvas.configure(scrollregion=filtres_canvas.bbox("all"))
        )
        filtres_canvas.create_window((0, 0), window=filtres_inner, anchor="nw", width=320)
        filtres_canvas.configure(yscrollcommand=filtres_scroll.set)
        filtres_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        filtres_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        filtres_canvas.bind("<Enter>", lambda e: filtres_canvas.bind_all("<MouseWheel>",
                             lambda ev: filtres_canvas.yview_scroll(int(-1 * (ev.delta / 120)), "units")))
        filtres_canvas.bind("<Leave>", lambda e: filtres_canvas.unbind_all("<MouseWheel>"))

        self.filtres_part2_config = [
            ("culture", "Culture"),
            ("dpt", "Département"),
            ("secteur", "Secteur"),
            ("sol", "Type de sol"),
            ("systeme", "Système"),
        ]

        self.combos_filtres_part2 = {}

        for key, label_text in self.filtres_part2_config:
            lbl = ttk.Label(filtres_inner, text=f"{label_text} :", background="#FFFFFF")
            lbl.pack(anchor=tk.W, padx=10, pady=(6, 1))

            combo = CheckListCombobox(
                filtres_inner, [], self.on_filters_changed,
                label_singulier=label_text.lower(), placeholder=f"TOUS ({label_text.upper()})",
                default_checked=True
            )
            combo.pack(fill=tk.X, padx=10, pady=(0, 8))
            self.combos_filtres_part2[key] = combo
            self._toplevels_dropdown.append(combo.dropdown)

        ttk.Button(filtres_inner, text="Réinitialiser tous les filtres", command=self.reset_filters).pack(
            fill=tk.X, padx=10, pady=15
        )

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

        # --- Bloc DÉTAIL DES ESSAIS ---
        self.grp_detail = ttk.LabelFrame(right_panel, text=" DÉTAIL DES ESSAIS — TOUTES LES VARIABLES ")
        self.grp_detail.pack(fill=tk.BOTH, expand=False)

        detail_container = tk.Frame(self.grp_detail, bg="#FFFFFF")
        detail_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        self.colonnes_affichees = list(COLONNES.keys())

        self.tree = ttk.Treeview(
            detail_container,
            columns=self.colonnes_affichees,
            show="headings",
            height=8,
        )
        for key in self.colonnes_affichees:
            entete = COLONNES[key]
            self.tree.heading(key, text=entete)
            largeur = 130 if key in ("remarque",) else 95
            self.tree.column(key, width=largeur, anchor="center", stretch=True)

        tree_scroll_y = ttk.Scrollbar(detail_container, orient="vertical", command=self.tree.yview)
        tree_scroll_x = ttk.Scrollbar(detail_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll_y.grid(row=0, column=1, sticky="ns")
        tree_scroll_x.grid(row=1, column=0, sticky="ew")
        detail_container.grid_rowconfigure(0, weight=1)
        detail_container.grid_columnconfigure(0, weight=1)

        self.grp_graph = ttk.LabelFrame(right_panel, text=" RENDEMENTS NETS COMPARÉS (q/ha) ")
        self.grp_graph.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        self.fig, self.ax = plt.subplots(figsize=(6, 4), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.grp_graph)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    def populate_filters(self, initial=False):
        # Partie 1 : toujours toutes les valeurs disponibles
        for key, label_text in self.filtres_part1_config:
            col_name = COLONNES[key]
            if col_name in self.df.columns:
                valeurs = sorted(list(self.df[col_name].dropna().unique().astype(str)))
            else:
                valeurs = []

            combo = self.combos_filtres_part1[key]
            combo.all_choices = valeurs
            if initial:
                combo.set_choices(valeurs, preserve_selection=False)
                if not combo.default_checked:
                    combo.deselect_all()
                else:
                    combo.select_all()
            else:
                combo.set_choices(valeurs, preserve_selection=True)

        # Partie 2 : toujours toutes les valeurs disponibles
        for key, label_text in self.filtres_part2_config:
            col_name = COLONNES[key]
            if col_name in self.df.columns:
                valeurs = sorted(list(self.df[col_name].dropna().unique().astype(str)))
            else:
                valeurs = []

            combo = self.combos_filtres_part2[key]
            combo.all_choices = valeurs
            if initial:
                combo.set_choices(valeurs, preserve_selection=False)
                if combo.default_checked:
                    combo.select_all()
                else:
                    combo.deselect_all()
            else:
                combo.set_choices(valeurs, preserve_selection=True)

        # Pratiques
        toutes_modalites = sorted(list(self.df[COLONNES["modalite"]].dropna().unique().astype(str)))
        self.combo_pratiques.all_choices = toutes_modalites
        if initial:
            self.combo_pratiques.set_choices(toutes_modalites, preserve_selection=False)
            self.combo_pratiques.deselect_all()
        else:
            self.combo_pratiques.set_choices(toutes_modalites, preserve_selection=True)

    def reset_filters(self):
        for combo in self.combos_filtres_part1.values():
            combo.set_choices(combo.all_choices, preserve_selection=False)
        for combo in self.combos_filtres_part2.values():
            combo.set_choices(combo.all_choices, preserve_selection=False)
        self.combo_pratiques.set_choices(self.combo_pratiques.all_choices, preserve_selection=False)
        self.populate_filters(initial=True)
        self.update_dashboard()

    def on_filters_changed(self):
        self.update_dashboard()

    def get_filtered_dataframe(self):
        dff = self.df.copy()

        # Appliquer les filtres de la partie 1
        for key, combo in self.combos_filtres_part1.items():
            if combo.all_choices and not combo.is_all_selected():
                selection = combo.get_selected_set()
                if selection:
                    dff = dff[dff[COLONNES[key]].astype(str).isin(selection)]
                else:
                    dff = dff.iloc[0:0]

        # Appliquer les filtres de la partie 2
        for key, combo in self.combos_filtres_part2.items():
            if combo.all_choices and not combo.is_all_selected():
                selection = combo.get_selected_set()
                if selection:
                    dff = dff[dff[COLONNES[key]].astype(str).isin(selection)]
                else:
                    dff = dff.iloc[0:0]

        # Appliquer les pratiques
        if self.combo_pratiques.all_choices and not self.combo_pratiques.is_all_selected():
            selection_pratiques = self.combo_pratiques.get_selected_set()
            if selection_pratiques:
                dff = dff[dff[COLONNES["modalite"]].astype(str).isin(selection_pratiques)]

        return dff

    def update_dashboard(self):
        dff = self.get_filtered_dataframe()
        pratiques_cochees = self.combo_pratiques.get_selected()

        self.ax.clear()
        self.tree.delete(*self.tree.get_children())

        if not pratiques_cochees:
            self.lbl_stats_txt.config(text="⚠️ Veuillez cocher au moins une pratique dans la liste déroulante.")
            self.ax.text(0.5, 0.5, "Aucune pratique cochée", ha="center", va="center", color="#DC2626", transform=self.ax.transAxes)
            self.canvas.draw()
            return

        dff = dff[dff[COLONNES["modalite"]].isin(pratiques_cochees)]

        for _, row in dff.iterrows():
            valeurs_ligne = []
            for key in self.colonnes_affichees:
                col_name = COLONNES[key]
                if col_name in dff.columns:
                    valeur = row[col_name]
                    valeurs_ligne.append("" if pd.isna(valeur) else str(valeur))
                else:
                    valeurs_ligne.append("")
            self.tree.insert("", tk.END, values=valeurs_ligne)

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

        txt_stats = f"• Nombre d'essais (N) identifiés : {n_essais} site(s)\n"
        txt_stats += "• Rendements moyens constatés sur cette sélection :\n"
        for p in pratiques_cochees:
            if p in df_pivot.columns:
                moy_p = df_pivot[p].mean()
                txt_stats += f"   - {p} : {moy_p:.1f} q/ha\n"
        self.lbl_stats_txt.config(text=txt_stats)

        # Graphique multi-barres
        if n_essais > 12:
            df_plot = df_pivot.groupby([COLONNES["commune"], COLONNES["culture"]])[pratiques_cochees].mean().reset_index()
            labels_x = df_plot[COLONNES["commune"]].astype(str) + "\n" + df_plot[COLONNES["culture"]].astype(str)
            sub_title = "(Moyennes regroupées par Commune + Culture)"
        else:
            df_plot = df_pivot.copy()
            labels_x = df_plot[COLONNES["commune"]].astype(str) + " (" + df_plot[COLONNES["annee"]].astype(str) + ")\n" + df_plot[COLONNES["culture"]].astype(str)
            sub_title = "(Détail individuel par site)"

        indices = np.arange(len(df_plot))
        n_bars = len(pratiques_cochees)
        total_width = 0.8
        single_bar_width = total_width / n_bars

        couleurs = ["#1E40AF", "#C2410C", "#065F46", "#7E22CE", "#9A3412", "#374151"]

        # Tracer les barres et ajouter les valeurs au-dessus
        for idx, p in enumerate(pratiques_cochees):
            if p in df_plot.columns:
                offset = (idx - (n_bars - 1) / 2) * single_bar_width
                bars = self.ax.bar(
                    indices + offset,
                    df_plot[p],
                    single_bar_width,
                    label=p,
                    color=couleurs[idx % len(couleurs)],
                    edgecolor="none"
                )
                
                # Ajouter les valeurs au-dessus des barres
                for i, bar in enumerate(bars):
                    height = bar.get_height()
                    if not pd.isna(height):
                        self.ax.text(
                            bar.get_x() + bar.get_width() / 2,
                            height + 0.3,
                            f"{height:.1f}",
                            ha="center",
                            va="bottom",
                            fontsize=8,
                            fontweight="bold"
                        )

        self.ax.set_ylabel("Rendement Net (q/ha)", fontsize=10, fontweight="bold")
        self.ax.set_title(f"Analyse multi-conduites agronomiques\n{sub_title}", fontsize=11, color="#0F172A", fontweight="bold")
        self.ax.set_xticks(indices)
        self.ax.set_xticklabels(labels_x, rotation=0, ha="center", fontsize=8)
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