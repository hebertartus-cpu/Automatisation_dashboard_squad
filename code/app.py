import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import subprocess
import sys
import os
import shutil
import json

# ─────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPT_CREATION = os.path.join(BASE_DIR, "test.py")
SCRIPT_MAJ = os.path.join(BASE_DIR, "test2.py")
TRIBES_FILE = os.path.join(BASE_DIR, "tribes.json")

# ─────────────────────────────────────────────────────────────────────
# Données par défaut : tribus + squads
# ─────────────────────────────────────────────────────────────────────

#Les tribus et squads ont été supprimés pour garder la confidentialité de l'organisation interne de CATS
DEFAULT_SQUADS = {
    "Tribu 1": ["Squad 1","Squad 2","Squad 3","Squad 4"],
    "Tribu 2": ["Squad 1","Squad 2","Squad 3","Squad 4","Squad 5"],
    "Tribu 3": ["Squad 1"],
    "Tribu 4": ["Squad 1","Squad 2"],
}

DEFAULT_TRIBES = sorted(DEFAULT_SQUADS.keys())


# ─────────────────────────────────────────────────────────────────────
# Persistance JSON (tribus + squads)
# ─────────────────────────────────────────────────────────────────────
def load_data():
    """Charge tribes.json ; retourne (liste_tribus, dict_squads)."""
    if os.path.exists(TRIBES_FILE):
        try:
            with open(TRIBES_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict) and "tribes" in data and "squads" in data:
                    return data["tribes"], data["squads"]
        except Exception:
            pass

    # Première fois : initialiser depuis les défauts
    save_data(DEFAULT_TRIBES, DEFAULT_SQUADS)
    return DEFAULT_TRIBES, {k: list(v) for k, v in DEFAULT_SQUADS.items()}


def save_data(tribes: list, squads: dict):
    with open(TRIBES_FILE, "w", encoding="utf-8") as f:
        json.dump({"tribes": tribes, "squads": squads}, f, ensure_ascii=False, indent=2)


# ─────────────────────────────────────────────────────────────────────
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


# ══════════════════════════════════════════════════════════════════════
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Gestionnaire de Tableaux")
        self.geometry("980x740")
        self.resizable(False, False)
        self.configure(fg_color="#F0F0F0")

        self.output_file = None  # fichier généré par étape 1
        self._tribes, self._squads = load_data()
        self._show_home()

    # ── Helpers UI ──────────────────────────────────────────────────────
    def _clear(self):
        for w in self.winfo_children():
            w.destroy()

    def _card(self, parent, **kwargs):
        kw = dict(fg_color="white", corner_radius=12,
                  border_width=1, border_color="#DEDEDE")
        kw.update(kwargs)
        return ctk.CTkFrame(parent, **kw)

    def _label(self, parent, text, size=13, weight="normal", color="#1A1A1A", **kw):
        return ctk.CTkLabel(parent, text=text,
                            font=ctk.CTkFont(size=size, weight=weight),
                            text_color=color, **kw)

    def _btn(self, parent, text, cmd, width=140, color="#2B6BE6"):
        return ctk.CTkButton(parent, text=text, command=cmd, width=width,
                             height=36, corner_radius=8,
                             fg_color=color, hover_color="#1A4FC4",
                             font=ctk.CTkFont(size=13))

    def _back_btn(self, target):
        ctk.CTkButton(self, text="← Retour", command=target,
                      fg_color="transparent", text_color="#2B6BE6",
                      hover_color="#E8EFFD", width=100, height=30,
                      font=ctk.CTkFont(size=12), anchor="w"
                      ).place(x=16, y=16)

    # ── Zone de dépôt de fichier ─────────────────────────────────────────
    def _drop_zone(self, parent, label="📂 Déposer un fichier", filetypes=None):
        if filetypes is None:
            filetypes = [("Tous les fichiers", "*.*")]

        path_var = tk.StringVar(value="")

        frame = ctk.CTkFrame(parent, fg_color="#F7F9FF",
                             corner_radius=8, border_width=2,
                             border_color="#C0D0F0", height=76)
        frame.pack_propagate(False)

        inner = ctk.CTkFrame(frame, fg_color="transparent")
        inner.place(relx=0.5, rely=0.5, anchor="center")

        icon_lbl = ctk.CTkLabel(inner, text=label,
                                font=ctk.CTkFont(size=12), text_color="#2B6BE6")
        icon_lbl.pack()

        path_lbl = ctk.CTkLabel(inner, text="Aucun fichier sélectionné",
                                font=ctk.CTkFont(size=10), text_color="#999")
        path_lbl.pack()

        def browse():
            f = filedialog.askopenfilename(filetypes=filetypes)
            if f:
                path_var.set(f)
                path_lbl.configure(text=os.path.basename(f), text_color="#333")
                frame.configure(border_color="#28A745")

        for widget in [frame, inner, icon_lbl, path_lbl]:
            widget.bind("<Button-1>", lambda e: browse())

        return frame, path_var

    # ── Dropdown tribu + gestion ─────────────────────────────────────────
    def _tribe_dropdown(self, parent, on_change=None):
        """Retourne (row_frame, tribe_var). on_change(tribe_name) appelé à chaque sélection."""
        tribe_var = tk.StringVar(value=self._tribes[0] if self._tribes else "—")

        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(pady=(18, 4), padx=30)

        self._label(row, "Tribu :", size=13, color="#444").pack(side="left", padx=(0, 10))

        menu = ctk.CTkOptionMenu(
            row, variable=tribe_var,
            values=self._tribes,
            width=300, height=34,
            fg_color="#2B6BE6", button_color="#1A4FC4",
            dropdown_fg_color="white",
            dropdown_text_color="#1A1A1A",
            font=ctk.CTkFont(size=13),
            command=lambda v: on_change(v) if on_change else None,
        )
        menu.pack(side="left")

        ctk.CTkButton(row, text="⚙", width=34, height=34,
                      fg_color="#EEEEEE", text_color="#444",
                      hover_color="#DDDDDD",
                      command=lambda: self._manage_tribes(menu, tribe_var, on_change)
                      ).pack(side="left", padx=(6, 0))

        return row, tribe_var

    # ── Panneau squads (affichage + ajout/suppression) ───────────────────
    def _squads_panel(self, parent, tribe_var):
        """
        Retourne un frame scrollable qui liste les squads de la tribu.
        Se rafraîchit automatiquement quand tribe_var change.
        """
        outer = ctk.CTkFrame(parent, fg_color="transparent")
        outer.pack(padx=30, fill="x", pady=(4, 8))

        header = ctk.CTkFrame(outer, fg_color="transparent")
        header.pack(fill="x")

        self._label(header, "Squads de la tribu :", size=12,
                    weight="bold", color="#333").pack(side="left")

        add_entry = ctk.CTkEntry(header, placeholder_text="Nouvelle squad…",
                                 width=200, height=28)
        add_entry.pack(side="right", padx=(0, 4))

        list_frame = ctk.CTkScrollableFrame(outer, width=860, height=130,
                                            fg_color="#FAFAFA",
                                            border_width=1, border_color="#DEDEDE",
                                            corner_radius=8)
        list_frame.pack(fill="x", pady=(6, 0))

        def refresh(tribe_name=None):
            if tribe_name is None:
                tribe_name = tribe_var.get()
            for w in list_frame.winfo_children():
                w.destroy()
            squads = self._squads.get(tribe_name, [])
            if not squads:
                self._label(list_frame, "Aucune squad pour cette tribu.",
                            size=11, color="#999").pack(pady=8)
                return
            for sq in squads:
                r = ctk.CTkFrame(list_frame, fg_color="transparent")
                r.pack(fill="x", pady=1)
                self._label(r, f"• {sq}", size=11, color="#333",
                            anchor="w").pack(side="left", expand=True, fill="x")
                ctk.CTkButton(r, text="✕", width=26, height=22,
                              fg_color="#FF4C4C", hover_color="#CC0000",
                              text_color="white", font=ctk.CTkFont(size=10),
                              command=lambda s=sq: remove_squad(s)
                              ).pack(side="right", padx=(0, 4))

        def remove_squad(name):
            t = tribe_var.get()
            if name in self._squads.get(t, []):
                self._squads[t].remove(name)
                save_data(self._tribes, self._squads)
                refresh(t)

        def add_squad():
            t = tribe_var.get()
            name = add_entry.get().strip()
            if not name:
                return
            if t not in self._squads:
                self._squads[t] = []
            if name in self._squads[t]:
                messagebox.showinfo("Info", f'"{name}" existe déjà.', parent=self)
                return
            self._squads[t].append(name)
            save_data(self._tribes, self._squads)
            add_entry.delete(0, "end")
            refresh(t)

        ctk.CTkButton(header, text="+ Ajouter", width=80, height=28,
                      command=add_squad).pack(side="right", padx=(0, 6))

        # Liaison : refresh quand la tribu change
        tribe_var.trace_add("write", lambda *_: refresh())
        refresh()

        return outer, refresh

    # ── Gestion des tribus ───────────────────────────────────────────────
    def _manage_tribes(self, menu_widget, tribe_var, on_change=None):
        win = ctk.CTkToplevel(self)
        win.title("Gérer les tribus")
        win.geometry("460x460")
        win.grab_set()
        win.resizable(False, False)

        self._label(win, "Gérer les tribus", size=15, weight="bold").pack(pady=(18, 10))

        list_frame = ctk.CTkScrollableFrame(win, width=400, height=240)
        list_frame.pack(padx=20, pady=4)

        def refresh_list():
            for w in list_frame.winfo_children():
                w.destroy()
            for t in self._tribes:
                r = ctk.CTkFrame(list_frame, fg_color="transparent")
                r.pack(fill="x", pady=2)
                self._label(r, t, size=12, anchor="w").pack(side="left", expand=True, fill="x")
                ctk.CTkButton(r, text="✕", width=28, height=26,
                              fg_color="#FF4C4C", hover_color="#CC0000",
                              text_color="white", font=ctk.CTkFont(size=11),
                              command=lambda name=t: remove_tribe(name)
                              ).pack(side="right")

        def remove_tribe(name):
            if len(self._tribes) <= 1:
                messagebox.showwarning("Attention", "Il faut au moins une tribu.", parent=win)
                return
            self._tribes.remove(name)
            save_data(self._tribes, self._squads)
            menu_widget.configure(values=self._tribes)
            if tribe_var.get() == name:
                tribe_var.set(self._tribes[0])
                menu_widget.set(self._tribes[0])
                if on_change:
                    on_change(self._tribes[0])
            refresh_list()

        add_row = ctk.CTkFrame(win, fg_color="transparent")
        add_row.pack(pady=12, padx=20, fill="x")
        new_entry = ctk.CTkEntry(add_row, placeholder_text="Nouvelle tribu…", width=280, height=34)
        new_entry.pack(side="left", padx=(0, 8))

        def add_tribe():
            name = new_entry.get().strip()
            if not name:
                return
            if name in self._tribes:
                messagebox.showinfo("Info", f'"{name}" existe déjà.', parent=win)
                return
            self._tribes.append(name)
            if name not in self._squads:
                self._squads[name] = []
            save_data(self._tribes, self._squads)
            menu_widget.configure(values=self._tribes)
            new_entry.delete(0, "end")
            refresh_list()

        ctk.CTkButton(add_row, text="Ajouter", width=90, height=34, command=add_tribe).pack(side="left")
        ctk.CTkButton(win, text="Fermer", width=120,
                      fg_color="#EEEEEE", text_color="#333", hover_color="#DDDDDD",
                      command=win.destroy).pack(pady=8)
        refresh_list()

    # ══ ÉCRAN 1 – Accueil ════════════════════════════════════════════════
    def _show_home(self):
        self._clear()
        self.output_file = None

        self._label(self, "En quoi puis-je vous aider ?",
                    size=20, weight="bold").pack(pady=(60, 40))

        row = ctk.CTkFrame(self, fg_color="transparent")
        row.pack(expand=True)

        self._home_card(row, "📋 Création de tableaux",
                        "Créez un nouveau tableau\nà partir de la tribu sélectionnée.",
                        self._show_creation).pack(side="left", padx=30)

        self._home_card(row, "🔄 Mise à jour d'un tableau",
                        "Mettez à jour les feuilles\nexistantes d'un tableau.",
                        self._show_update).pack(side="left", padx=30)

    def _home_card(self, parent, title, subtitle, cmd):
        card = self._card(parent, width=340, height=220)
        card.pack_propagate(False)
        self._label(card, title, size=14, weight="bold").pack(pady=(30, 8), padx=20)
        self._label(card, subtitle, size=12, color="#666666",
                    justify="center").pack(pady=(0, 20))
        self._btn(card, "Commencer", cmd, width=160).pack()
        return card

    # ══ ÉCRAN 2 – Création de tableaux ═══════════════════════════════════
    def _show_creation(self):
        self._clear()
        self._back_btn(self._show_home)

        self._label(self, "Création de tableaux",
                    size=18, weight="bold").pack(pady=(40, 4))
        self._label(self, "Sélectionnez la tribu et déposez les fichiers de données",
                    color="#555").pack(pady=(0, 8))

        card = self._card(self, width=900, height=560)
        card.pack(expand=True)
        card.pack_propagate(False)

        # Dropdown tribu
        _, tribe_var = self._tribe_dropdown(card)

        # Panneau squads
        self._squads_panel(card, tribe_var)

        # ── Zones de dépôt fichiers de données ──────────────────────────
        self._label(card, "Fichiers de données :", size=12,
                    weight="bold", color="#333").pack(pady=(6, 4))

        zones_frame = ctk.CTkFrame(card, fg_color="transparent")
        zones_frame.pack(padx=30, fill="x")

        col_config = {
            "MAPS": [("CSV", "*.csv"), ("Tous", "*.*")],
            "RisqueScore": [("Excel", "*.xlsx *.xlsm *.xls"), ("Tous", "*.*")],
            "TI": [("CSV", "*.csv"), ("Tous", "*.*")],
        }
        data_vars = {}
        for col, ftype in col_config.items():
            col_f = ctk.CTkFrame(zones_frame, fg_color="transparent")
            col_f.pack(side="left", expand=True, fill="both", padx=8)
            self._label(col_f, col, size=12, weight="bold", color="#333").pack(pady=(0, 4))
            dz, pv = self._drop_zone(col_f, label=f"📂 {col}", filetypes=ftype)
            dz.pack(fill="x")
            data_vars[col] = pv

        ctk.CTkFrame(card, fg_color="transparent", height=8).pack()

        # Bouton Créer
        self._btn(card, "Créer le tableau",
                  lambda: self._launch_creation(tribe_var.get(), data_vars),
                  width=200).pack(pady=10)

    # ══ ÉCRAN 3 – Mise à jour d'un tableau ═══════════════════════════════
    def _show_update(self):
        self._clear()
        self._back_btn(self._show_home)

        self._label(self, "Mise à jour d'un tableau",
                    size=18, weight="bold").pack(pady=(20, 2))
        self._label(self, "Sélectionnez votre tribu et déposez les fichiers",
                    size=12, color="#555").pack(pady=(0, 4))

        card = self._card(self, width=900, height=640)
        card.pack(expand=True)
        card.pack_propagate(False)

        # Dropdown tribu + gestion (identique à la création)
        _, tribe_var = self._tribe_dropdown(card)

        # Panneau squads (identique à la création)
        self._squads_panel(card, tribe_var)

        # Séparateur visuel
        sep = ctk.CTkFrame(card, fg_color="#E0E0E0", height=1)
        sep.pack(fill="x", padx=30, pady=(2, 8))

        # Tableau source
        self._label(card, "📊 Tableau source (.xlsx / .xlsm)",
                    size=12, weight="bold", color="#333").pack(pady=(0, 2))
        source_zone, source_pv = self._drop_zone(
            card, label="📊 Tableau source",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Tous", "*.*")]
        )
        source_zone.pack(padx=50, fill="x", pady=(0, 6))

        self._label(card,
                    "Déposez les bons fichiers à mettre à jour dans les bons endroits",
                    size=12, color="#555").pack(pady=(0, 4))

        zones_frame = ctk.CTkFrame(card, fg_color="transparent")
        zones_frame.pack(padx=20, fill="x")

        col_config = {
            "MAPS": [("CSV", "*.csv"), ("Tous", "*.*")],
            "RisqueScore": [("Excel", "*.xlsx *.xlsm *.xls"), ("Tous", "*.*")],
            "TI": [("CSV", "*.csv"), ("Tous", "*.*")],
        }
        path_vars = {}
        for col, ftype in col_config.items():
            col_f = ctk.CTkFrame(zones_frame, fg_color="transparent")
            col_f.pack(side="left", expand=True, fill="both", padx=8)
            self._label(col_f, col, size=12, weight="bold", color="#333").pack(pady=(0, 4))
            dz, pv = self._drop_zone(col_f, label=f"📂 {col}", filetypes=ftype)
            dz.pack(fill="x")
            path_vars[col] = pv

        ctk.CTkFrame(card, fg_color="transparent", height=6).pack()

        def on_maj():
            main_file = source_pv.get()
            if not main_file:
                messagebox.showwarning(
                    "Fichier manquant",
                    "Veuillez déposer le tableau source (.xlsx) avant de continuer.")
                return
            self._launch_maj(
                tribe=tribe_var.get(),
                main_file=main_file,
                maps=path_vars["MAPS"].get(),
                risque=path_vars["RisqueScore"].get(),
                ti=path_vars["TI"].get(),
            )

        self._btn(card, "Mettre à jour", on_maj, width=200).pack(pady=6)

    # ══ ÉCRAN 4 – Chargement ═════════════════════════════════════════════
    def _show_loading(self, script_thread: threading.Thread, on_done=None):
        self._clear()

        self._label(self, "Chargement", size=18, weight="bold").pack(pady=(120, 20))

        card = self._card(self, width=440, height=150)
        card.pack()
        card.pack_propagate(False)

        self._label(card, "Script en cours d'exécution…",
                    size=12, color="#555").pack(pady=(22, 10))

        progress = ctk.CTkProgressBar(card, width=360, height=18,
                                      corner_radius=9, mode="indeterminate")
        progress.pack(pady=4)
        progress.start()

        self._label(card, "Veuillez patienter", size=11, color="#888").pack(pady=4)

        def poll():
            if script_thread.is_alive():
                self.after(300, poll)
            else:
                progress.stop()
                if on_done:
                    on_done()
                else:
                    self._show_download()

        self.after(300, poll)

    # ══ ÉCRAN 5a – Après étape 1 : confidentialité + re-dépôt ════════════
    def _show_step1_done(self, tribe: str):
        self._clear()

        self._label(self, "📥 Étape 1 terminée — Tableau généré",
                    size=18, weight="bold").pack(pady=(30, 10))

        # ── Carte téléchargement ─────────────────────────────────────────
        card_dl = self._card(self, width=820)
        card_dl.pack(padx=60, pady=(0, 12), fill="x")

        self._label(card_dl, "✅ Votre tableau a été généré avec succès.",
                    size=13, weight="bold").pack(pady=(18, 4))
        self._label(card_dl,
                    "Téléchargez-le ci-dessous, puis définissez manuellement le niveau\n"
                    "de confidentialité directement dans Excel avant de continuer.",
                    size=12, color="#555", justify="center").pack(pady=(0, 14))
        self._btn(card_dl, "⬇ Télécharger le fichier",
                  self._download_file, width=220, color="#28A745").pack(pady=(0, 18))

        # ── Carte re-dépôt étape 2 ───────────────────────────────────────
        card_step2 = self._card(self, width=820)
        card_step2.pack(padx=60, pady=(0, 10), fill="x")

        self._label(card_step2, "📤 Étape 2 — Finalisation du tableau",
                    size=13, weight="bold").pack(pady=(18, 4))
        self._label(card_step2,
                    "Une fois la confidentialité définie, re-déposez le fichier ici\n"
                    "pour lancer le remplissage automatique des données.",
                    size=12, color="#555", justify="center").pack(pady=(0, 10))

        zone_frame, step2_pv = self._drop_zone(
            card_step2,
            label="📂 Re-déposer le fichier traité",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Tous", "*.*")]
        )
        zone_frame.pack(padx=60, fill="x", pady=(0, 12))

        def on_step2():
            f = step2_pv.get()
            if not f:
                messagebox.showwarning(
                    "Fichier manquant",
                    "Veuillez re-déposer le fichier avant de continuer.")
                return
            squads = self._squads.get(tribe, [])
            self._launch_step2(f, tribe, squads)

        self._btn(card_step2, "▶ Lancer l'étape 2",
                  on_step2, width=200).pack(pady=(0, 18))

        # ── Retour accueil ───────────────────────────────────────────────
        ctk.CTkButton(self, text="← Retour à l'accueil",
                      command=self._show_home,
                      fg_color="transparent", text_color="#2B6BE6",
                      hover_color="#E8EFFD", width=180, height=32,
                      font=ctk.CTkFont(size=12)).pack(pady=4)

    # ══ ÉCRAN 5b – Télécharger (fin normale) ═════════════════════════════
    def _show_download(self):
        self._clear()

        self._label(self, "✅ Traitement terminé !",
                    size=18, weight="bold").pack(pady=(100, 10))

        card = self._card(self, width=400, height=160)
        card.pack()
        card.pack_propagate(False)

        self._label(card, "Veuillez récupérer votre fichier",
                    size=13, color="#333").pack(pady=(28, 12))

        self._btn(card, "⬇ Télécharger", self._download_file,
                  width=180, color="#28A745").pack()

        ctk.CTkFrame(self, fg_color="transparent", height=20).pack()
        ctk.CTkButton(self, text="← Retour à l'accueil",
                      command=self._show_home,
                      fg_color="transparent", text_color="#2B6BE6",
                      hover_color="#E8EFFD", width=180, height=32,
                      font=ctk.CTkFont(size=12)).pack()

    # ══ Logique ═══════════════════════════════════════════════════════════
    def _launch_creation(self, tribe: str, data_vars: dict):
        if not os.path.exists(SCRIPT_CREATION):
            messagebox.showerror(
                "Script introuvable",
                f"test.py introuvable dans :\n{BASE_DIR}")
            return

        squads_json = json.dumps(self._squads.get(tribe, []))

        cmd = [
            sys.executable, SCRIPT_CREATION,
            "--step1",
            "--tribe", tribe,
            "--squads", squads_json,
            "--maps", data_vars["MAPS"].get() if data_vars["MAPS"].get() else "",
            "--risque", data_vars["RisqueScore"].get() if data_vars["RisqueScore"].get() else "",
            "--ti", data_vars["TI"].get() if data_vars["TI"].get() else "",
        ]

        def run():
            try:
                env = os.environ.copy()
                env["PYTHONIOENCODING"] = "utf-8"
                result = subprocess.run(
                    cmd, capture_output=True, text=True, encoding="utf-8", env=env
                )
                out = result.stdout.strip()
                first_line = out.splitlines()[0] if out else ""
                self.output_file = first_line if os.path.exists(first_line) else None
                if result.returncode != 0:
                    print(f"STDERR test.py step1 :", result.stderr)
            except Exception as e:
                print(f"Erreur step1 : {e}")
                self.output_file = None

        t = threading.Thread(target=run, daemon=True)
        t.start()
        self._show_loading(t, on_done=lambda: self._show_step1_done(tribe))

    def _launch_step2(self, file_path: str, tribe: str, squads: list):
        if not os.path.exists(SCRIPT_CREATION):
            messagebox.showerror("Script introuvable", f"test.py introuvable dans :\n{BASE_DIR}")
            return

        squads_json = json.dumps(squads)

        cmd = [
            sys.executable, SCRIPT_CREATION,
            "--step2",
            "--file", file_path,
            "--tribe", tribe,
            "--squads", squads_json,
        ]

        def run():
            try:
                env = os.environ.copy()
                env["PYTHONIOENCODING"] = "utf-8"
                result = subprocess.run(
                    cmd, capture_output=True, text=True, encoding="utf-8", env=env
                )
                out = result.stdout.strip()
                first_line = out.splitlines()[0] if out else ""
                self.output_file = first_line if os.path.exists(first_line) else None
                if result.returncode != 0:
                    print("STDERR test.py step2 :", result.stderr)
            except Exception as e:
                print(f"Erreur step2 : {e}")
                self.output_file = None

        t = threading.Thread(target=run, daemon=True)
        t.start()
        self._show_loading(t, on_done=self._show_download)

    def _launch_maj(self, tribe: str, main_file: str, maps: str, risque: str, ti: str):
        """Lance test2.py pour la mise à jour d'un tableau existant."""
        squads_json = json.dumps(self._squads.get(tribe, []))
        cmd = [sys.executable, SCRIPT_MAJ,
               "--tribe", tribe,
               "--squads", squads_json,
               "--main", main_file,
               "--maps", maps if maps else "",
               "--risque", risque if risque else "",
               "--ti", ti if ti else ""]

        def run():
            try:
                env = os.environ.copy()
                env["PYTHONIOENCODING"] = "utf-8"
                result = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", env=env)
                out = result.stdout.strip()
                first_line = out.splitlines()[0] if out else ""
                self.output_file = first_line if os.path.exists(first_line) else None
                if result.returncode != 0:
                    print("STDERR test2.py :", result.stderr)
            except Exception as e:
                print(f"Erreur script MAJ : {e}")
                self.output_file = None

        t = threading.Thread(target=run, daemon=True)
        t.start()
        self._show_loading(t)

    def _download_file(self):
        if not self.output_file or not os.path.exists(self.output_file):
            messagebox.showwarning(
                "Fichier introuvable",
                "Aucun fichier de sortie détecté.\n"
                "Vérifiez que le script affiche bien le chemin absolu sur stdout.")
            return
        dest = filedialog.asksaveasfilename(
            defaultextension=os.path.splitext(self.output_file)[1],
            initialfile=os.path.basename(self.output_file),
            filetypes=[("Tous les fichiers", "*.*")])
        if dest:
            shutil.copy(self.output_file, dest)
            messagebox.showinfo("Succès", f"Fichier sauvegardé :\n{dest}")


# ── Point d'entrée ──────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()