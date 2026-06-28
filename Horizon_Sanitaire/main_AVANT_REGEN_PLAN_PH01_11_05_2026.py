#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import json
import math
import re
import shutil
import subprocess
import time
import tkinter as tk
import sys
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageOps, ImageTk


APP_NAME = "Horizon Sanitaire"


def dossier_formes_3D() -> Path:
    dossier = Path("/Users/senterre/Desktop/Horizon_Sanitaire_Data/Formes_3D")
    dossier.mkdir(parents=True, exist_ok=True)
    return dossier


# =========================
# FICHIERS (STRICT / SANS REFONTE)
# =========================
PV_SOURCE = "soumission_chapelette__MAJ_PV_2026-01-29_13-52-57.xlsx"
PV_BACKUP = "soumission_chapelette__backup_avant_injectionPV_2026-01-29_13-52-57.xlsx"
PV_CORRIGE = "soumission_chapelette__MAJ_injection_CORRIGE_PV_2026-01-29_13-52-57.xlsx"
FICHIER_PV = PV_SOURCE


# =========================
# AppleScript helpers (Excel ouvert)
# =========================
def _osascript(script: str) -> str:
    p = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
    if p.returncode != 0:
        raise RuntimeError(p.stderr.strip() or "Erreur AppleScript")
    return (p.stdout or "").strip()


def _a1_to_col_row(a1: str) -> tuple[str, int]:
    """
    "C12" -> ("C", 12)
    """
    m = re.fullmatch(r"([A-Z]+)(\d+)", a1.strip().upper().replace("$", ""))
    if not m:
        raise ValueError(f"Adresse cellule invalide : {a1}")
    return m.group(1), int(m.group(2))


def _is_allowed_target(cell_a1: str) -> bool:
    """
    Sécurité absolue : n'autorise que
    - P3:P12  (matière)
    - P17:P26 (main-d'œuvre)
    """
    col, row = _a1_to_col_row(cell_a1)
    if col == "P" and 3 <= row <= 12:
        return True
    if col == "P" and 17 <= row <= 26:
        return True
    return False


def _normalize_excel_addr(addr: str) -> str:
    """
    Normalise:
    - "$P$3" -> "P3"
    - "P3"   -> "P3"
    """
    if not addr:
        return ""
    a = addr.strip().replace("$", "").upper()
    if re.fullmatch(r"[A-Z]+[0-9]+", a):
        return a
    return ""


def excel_find_first_empty_cell(workbook_hint: str, sheet_name: str, cell_range: str) -> str:
    """
    1ère cellule vide dans une plage (colonne unique) ex: P3:P12
    Retour "P3" ou "" si aucune.
    Robuste: retrouve le classeur par "contient" (Excel Mac change parfois le nom).
    """
    hint = (workbook_hint or "").strip()
    if not hint:
        return ""

    for _ in range(8):
        script = f'''
        tell application "Microsoft Excel"
            set wbRef to missing value
            repeat with w in workbooks
                try
                    set wn to (name of w as string)
                    if wn contains "{hint}" then
                        set wbRef to w
                        exit repeat
                    end if
                end try
            end repeat

            if wbRef is missing value then return ""

            tell wbRef
                activate
                try
                    tell worksheet "{sheet_name}"
                        activate
                        set rng to range "{cell_range}"
                        repeat with c in cells of rng
                            try
                                set v to value of c
                                set f to formula of c

                                if v is missing value then return (address of c) as string

                                try
                                    if (v as string) is "" then return (address of c) as string
                                end try

                                -- si formule et résultat vide
                                try
                                    if (f as string) is not "" then
                                        if (v as string) is "" then return (address of c) as string
                                    end if
                                end try

                            on error
                                return (address of c) as string
                            end try
                        end repeat
                    end tell
                end try
            end tell
        end tell
        return ""
        '''
        try:
            addr_raw = _osascript(script)
            addr = _normalize_excel_addr(addr_raw)
            if addr:
                return addr
        except Exception:
            pass

        time.sleep(0.2)

    return ""


def excel_set_cell_value(workbook_hint: str, sheet_name: str, cell_a1: str, value: str) -> None:
    """
    Écrit une valeur dans Excel (classeur déjà ouvert) sans fermer.
    Sécurité : n'écrit QUE dans P3:P12 ou P17:P26.
    Robuste: retrouve le classeur par "contient".
    """
    cell_a1 = (cell_a1 or "").strip().replace("$", "").upper()
    if not _is_allowed_target(cell_a1):
        raise ValueError(f"Sécurité: écriture interdite hors zones autorisées : {cell_a1}")

    hint = (workbook_hint or "").strip()
    if not hint:
        raise ValueError("Nom de classeur vide")

    safe_val = (value or "").replace('"', '\\"')

    script = f'''
    tell application "Microsoft Excel"
        set wbRef to missing value
        repeat with w in workbooks
            try
                set wn to (name of w as string)
                if wn contains "{hint}" then
                    set wbRef to w
                    exit repeat
                end if
            end try
        end repeat

        if wbRef is missing value then return

        tell wbRef
            if not (exists worksheet "{sheet_name}") then return
            tell worksheet "{sheet_name}"
                set value of range "{cell_a1}" to "{safe_val}"
            end tell
        end tell
        activate
    end tell
    '''
    _osascript(script)


# =========================
# Lecture bibliothèques (colonne A) - lecture seule
# =========================
def read_biblio_colA_openpyxl(pr_path: Path, sheet_name: str) -> list[str]:
    wb = load_workbook(pr_path, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Onglet introuvable : {sheet_name}")
        ws = wb[sheet_name]
        out: list[str] = []
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=1).value
            if v is None:
                continue
            s = str(v).strip()
            if s:
                out.append(s)
        return out
    finally:
        wb.close()


# =========================
# Popup recherche (20 résultats)
# =========================
def popup_search_20(parent: tk.Tk, titre: str, items: list[str], on_pick) -> None:
    win = tk.Toplevel(parent)
    win.title(titre)
    win.geometry("780x520")
    win.transient(parent)
    win.grab_set()

    frm = ttk.Frame(win, padding=12)
    frm.pack(fill="both", expand=True)

    ttk.Label(frm, text=titre, font=("Helvetica", 14, "bold")).pack(anchor="w")

    q = tk.StringVar()
    entry = ttk.Entry(frm, textvariable=q)
    entry.pack(fill="x", pady=(10, 8))
    entry.focus_set()

    lb = tk.Listbox(frm, height=18)
    lb.pack(fill="both", expand=True)

    ttk.Label(frm, text="Tape 2 lettres. Double-clic ou Entrée pour valider.", foreground="#555").pack(
        anchor="w", pady=(8, 0)
    )

    current: list[str] = []

    def refresh(*_):
        text = q.get().strip().lower()
        lb.delete(0, tk.END)

        if not text:
            current[:] = items[:20]
        else:
            filtered = [s for s in items if text in s.lower()]
            current[:] = filtered[:20]

        for s in current:
            lb.insert(tk.END, s)

        if current:
            lb.selection_set(0)

    def choose(_event=None):
        sel = lb.curselection()
        if not sel:
            return
        picked = current[sel[0]]
        try:
            on_pick(picked)
        finally:
            win.destroy()

    q.trace_add("write", refresh)
    lb.bind("<Double-Button-1>", choose)
    win.bind("<Return>", choose)

    refresh()


# ============================================================
# Montant en lettres FR (euros + centimes) - inchangé
# ============================================================
_UNITS = ["zéro", "un", "deux", "trois", "quatre", "cinq", "six", "sept", "huit", "neuf"]
_TEENS = ["dix", "onze", "douze", "treize", "quatorze", "quinze", "seize", "dix-sept", "dix-huit", "dix-neuf"]
_TENS = ["", "", "vingt", "trente", "quarante", "cinquante", "soixante", "soixante", "quatre-vingt", "quatre-vingt"]


def _below_100(n: int) -> str:
    assert 0 <= n < 100
    if n < 10:
        return _UNITS[n]
    if 10 <= n < 20:
        return _TEENS[n - 10]

    ten = n // 10
    unit = n % 10

    if ten == 7:
        return "soixante" + ("-" + _below_100(10 + unit) if unit else "-dix")
    if ten == 9:
        return "quatre-vingt" + ("-" + _below_100(10 + unit) if unit else "-dix")

    base = _TENS[ten]

    if ten == 8 and unit == 0:
        return "quatre-vingts"
    if unit == 0:
        return base

    if unit == 1 and ten in (2, 3, 4, 5, 6):
        return f"{base} et un"

    return f"{base}-{_UNITS[unit]}"


def _below_1000(n: int) -> str:
    assert 0 <= n < 1000
    if n < 100:
        return _below_100(n)

    hundred = n // 100
    rest = n % 100

    if hundred == 1:
        head = "cent"
    else:
        head = f"{_UNITS[hundred]} cent"

    if rest == 0 and hundred > 1:
        return head + "s"
    if rest == 0:
        return head

    return head + " " + _below_100(rest)


def _int_to_words_fr(n: int) -> str:
    if n == 0:
        return "zéro"

    parts: list[str] = []

    billions = n // 1_000_000_000
    n %= 1_000_000_000
    millions = n // 1_000_000
    n %= 1_000_000
    thousands = n // 1000
    n %= 1000
    rest = n

    if billions:
        parts.append("un milliard" if billions == 1 else _below_1000(billions) + " milliards")

    if millions:
        parts.append("un million" if millions == 1 else _below_1000(millions) + " millions")

    if thousands:
        parts.append("mille" if thousands == 1 else _below_1000(thousands) + " mille")

    if rest:
        parts.append(_below_1000(rest))

    return " ".join(parts)


def montant_en_lettres_fr(valeur: float) -> str:
    v = round(float(valeur), 2)
    euros = int(v)
    centimes = int(round((v - euros) * 100))
    if centimes == 100:
        euros += 1
        centimes = 0

    euros_txt = _int_to_words_fr(euros)
    euro_label = "euro" if euros == 1 else "euros"

    if centimes == 0:
        return f"{euros_txt} {euro_label}"

    cent_txt = _int_to_words_fr(centimes)
    cent_label = "centime" if centimes == 1 else "centimes"
    return f"{euros_txt} {euro_label} et {cent_txt} {cent_label}"


# ============================================================
# PR / PV (inchangés)
# ============================================================
def open_pr(chantier_dir: str | Path):
    chantier = Path(chantier_dir)
    pr = chantier / "data" / "prix_de_revient.xlsx"
    if not pr.exists():
        raise FileNotFoundError(f"PR introuvable : {pr}")
    subprocess.run(["open", str(pr)], check=False)


def inject_pv(chantier_dir: str | Path) -> int:
    chantier = Path(chantier_dir)
    pr_path = chantier / "data" / "prix_de_revient.xlsx"
    pv_path = chantier / PV_SOURCE

    if not pr_path.exists():
        raise FileNotFoundError(f"PR introuvable : {pr_path}")
    if not pv_path.exists():
        raise FileNotFoundError(f"PV source introuvable : {pv_path}")

    pr_wb = load_workbook(pr_path, data_only=True)
    pr_ws = pr_wb["Chiffrage"] if "Chiffrage" in pr_wb.sheetnames else pr_wb.active


    # trouver la 1ère ligne d'article à partir de A3
    row_article = None
    for r in range(3, pr_ws.max_row + 1):
        v = pr_ws.cell(row=r, column=1).value  # colonne A
        if v is not None and str(v).strip() != "":
            row_article = r
            break

    if row_article is None:
        pr_wb.close()
        raise ValueError("Aucun ARTICLE trouvé dans la colonne A (à partir de A3).")

    article = pr_ws.cell(row=row_article, column=1).value
    designation = pr_ws.cell(row=row_article, column=2).value

    # on garde ton prix comme avant
    price = pr_ws["E32"].value

    pr_wb.close()



    if article is None or str(article) == "":
        raise ValueError("ARTICLE vide dans PR (A3).")
    if price is None or str(price) == "":
        raise ValueError("PRIX vide dans PR (E32).")

    article = str(article)
    designation = "" if designation is None else str(designation)

    price_f = float(price)
    price_2d = round(price_f, 2)
    letters = montant_en_lettres_fr(price_2d)

    wb = load_workbook(pv_path)
    ws = wb["PV"] if "PV" in wb.sheetnames else wb.active

    row_found = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v is None:
            continue
        if str(v) == article:
            row_found = r
            break

    if row_found is None:
        wb.close()
        raise ValueError(f"Article introuvable dans PV source : '{article}'")

    ws.cell(row=row_found, column=2).value = designation

    g = ws.cell(row=row_found, column=7)
    g.value = price_2d
    g.number_format = "#,##0.00"

    ws.cell(row=row_found, column=8).value = letters

    wb.save(pv_path)
    wb.close()
    return 1


def sync_pv_to_copies(chantier_dir: str | Path) -> None:
    chantier = Path(chantier_dir)

    src = chantier / PV_SOURCE
    tgt_backup = chantier / PV_BACKUP
    tgt_corrige = chantier / PV_CORRIGE

    for p in (src, tgt_backup, tgt_corrige):
        if not p.exists():
            raise FileNotFoundError(f"Fichier introuvable : {p}")

    src_wb = load_workbook(src, data_only=True)
    src_ws = src_wb["PV"] if "PV" in src_wb.sheetnames else src_wb.active
    data = [row for row in src_ws.iter_rows(values_only=True)]
    src_wb.close()

    def _write(target: Path):
        wb = load_workbook(target)
        ws = wb["PV"] if "PV" in wb.sheetnames else wb.active

        for r_idx, row in enumerate(data, start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if cell.__class__.__name__ == "MergedCell":
                    continue
                cell.value = val

        wb.save(target)
        wb.close()

    _write(tgt_backup)
    _write(tgt_corrige)


# ---------------------------
# Dossiers (auto Chantier/Chantiers)
# ---------------------------
def dossier_base() -> Path:
    return Path.home() / "Desktop" / "Horizon_Sanitaire_Data"


def dossier_chantiers() -> Path:
    base = dossier_base()
    d1 = base / "Chantier"
    d2 = base / "Chantiers"
    if d1.exists():
        return d1
    if d2.exists():
        return d2
    d2.mkdir(parents=True, exist_ok=True)
    return d2
def ouvrir_doc(self, nom_fichier):
    sel = self.tree.selection()
    if not sel:
        messagebox.showwarning("Sélection", "Sélectionne un chantier.")
        return

    item = self.tree.item(sel[0])

    # 1) Nom sélectionné (text si présent, sinon values[0])
    chantier_sel = (item.get("text") or "").strip()
    if not chantier_sel:
        vals = item.get("values", [])
        chantier_sel = str(vals[0]).strip() if vals else ""

    base = dossier_chantiers()

    # 2) On cherche le dossier chantier qui existe vraiment
    dossier = base / chantier_sel
    if not dossier.exists():
        def norm(s):
            return s.lower().strip().replace(" ", "_").replace("-", "_")

        cible = norm(chantier_sel)
        dossier = next(
            (p for p in base.iterdir() if p.is_dir() and norm(p.name) == cible),
            None
        )

    if not dossier or not Path(dossier).exists():
        messagebox.showerror(
            "Introuvable",
            f"Dossier chantier introuvable pour :\n{chantier_sel}\n\nBase : {base}"
        )
        return

    chemin = Path(dossier) / nom_fichier

    if not chemin.exists():
        # Si on n'a pas trouvé le fichier, on tente l'autre dossier chantier
        # (ex: "soumission_chapelette" vs "Soumission Chapelette")
        def norm(s):
            return str(s).lower().strip().replace(" ", "_").replace("-", "_")

        cible = norm(chantier_sel)
        for p in base.iterdir():
            if p.is_dir() and norm(p.name) == cible:
                alt = p / nom_fichier
                if alt.exists():
                   chemin = alt
                   break

    if not chemin.exists():
        messagebox.showerror("Introuvable", f"Fichier absent :\n{chemin}")
        return

    if sys.platform == "darwin":
        subprocess.run(["open", str(chemin)], check=False)
    elif os.name == "nt":
        os.startfile(str(chemin))

def ouvrir_dossier(path: Path) -> None:
    try:
        subprocess.run(["open", str(path)], check=False)
    except Exception as e:
        messagebox.showerror("Erreur", f"Impossible d'ouvrir le dossier.\n{e}")


# ---------------------------
# Lecture chantier JSON
# ---------------------------
def lire_json(path: Path) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def ecrire_json(path: Path, data: dict) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def infos_chantier(chantier: dict) -> dict:
    return {
        "nom": chantier.get("nom", chantier.get("chantier", "")) or "",
        "client": chantier.get("client", "") or "",
        "etat": chantier.get("etat", chantier.get("type_travaux", "")) or "",
        "avancement": chantier.get("avancement", chantier.get("avancement_pct", 0)) or 0,
        "debut": chantier.get("date_debut", chantier.get("debut_travaux", "")) or "",
        "fin": chantier.get("date_fin", chantier.get("fin_prevue", chantier.get("date_fin_prevue", ""))) or "",
    }


# ---------------------------
# Fenêtre Bordereau (visu JSON)
# ---------------------------
def afficher_bordereau(parent: tk.Tk, chantier: dict, titre: str = "Bordereau") -> None:
    bord = chantier.get("bordereau", {})
    articles = bord.get("articles", {})

    if not articles:
        messagebox.showwarning("Bordereau", "Aucun bordereau dans ce chantier.")
        return

    win = tk.Toplevel(parent)
    win.title(titre)
    win.geometry("1200x650")

    cols = ("Article", "Libellé", "Unité", "Qté", "PU", "Total")

    tree = ttk.Treeview(win, columns=cols, show="headings")
    vsb = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(win, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

    for c in cols:
        tree.heading(c, text=c)
        if c == "Libellé":
            tree.column(c, width=700, anchor="w")
        elif c == "Article":
            tree.column(c, width=160, anchor="w")
        elif c == "Unité":
            tree.column(c, width=80, anchor="w")
        else:
            tree.column(c, width=120, anchor="e")

    def v(x):
        return "" if x is None else x

    for article_id in sorted(articles.keys()):
        a = articles[article_id] or {}
        tree.insert(
            "",
            "end",
            values=(
                v(a.get("article_id", article_id)),
                v(a.get("libelle", "")),
                v(a.get("unite", "")),
                v(a.get("quantite", 0)),
                v(a.get("pu_vente", 0)),
                v(a.get("total_vente", 0)),
            ),
        )

    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")

    win.grid_rowconfigure(0, weight=1)
    win.grid_columnconfigure(0, weight=1)

class HorizonSanitaireApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1400x1150")
        self.minsize(1300, 1000)

        self._build_ui()
        self.refresh_liste()

    def _action(self, nom_bouton: str):
        return lambda: print(nom_bouton)

    def _traiter_image_en_plan(self) -> None:
        input_path = filedialog.askopenfilename(
            title="Choisir une image",
            filetypes=(
                ("Images", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff"),
                ("Tous les fichiers", "*.*"),
            ),
        )
        if not input_path:
            return

        output_path = Path(__file__).resolve().parent / "plan.png"

        try:
            projet_racine = Path(__file__).resolve().parent.parent
            if str(projet_racine) not in sys.path:
                sys.path.insert(0, str(projet_racine))

            from image_plan_transformer import transformer_image_en_plan

            transformer_image_en_plan(input_path, str(output_path))
            self._afficher_plan(output_path)
        except Exception as erreur:
            messagebox.showerror(
                "Traitement d'image",
                f"Impossible de transformer l'image:\n{erreur}",
            )

    def ouvrir_module_dessin(self) -> None:
        fenetre = tk.Toplevel(self)
        fenetre.title("Module dessin")
        fenetre.geometry("760x560")

        champs = ttk.Frame(fenetre, padding=10)
        champs.pack(fill="x")

        largeur_var = tk.StringVar(value="100")
        hauteur_var = tk.StringVar(value="60")
        profondeur_var = tk.StringVar(value="40")
        mode_dessin = tk.StringVar(value="")
        texte_mode = tk.StringVar(value="Choisir une forme prédéfinie")
        prochain_numero = tk.IntVar(value=1)
        point_depart = None
        apercu_id = None
        points_face = []
        objets = []

        ttk.Label(champs, text="Largeur (cm)").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(champs, textvariable=largeur_var, width=10).grid(row=0, column=1, padx=(0, 12))
        ttk.Label(champs, text="Hauteur (cm)").grid(row=0, column=2, sticky="w", padx=(0, 8))
        ttk.Entry(champs, textvariable=hauteur_var, width=10).grid(row=0, column=3, padx=(0, 12))
        ttk.Label(champs, text="Profondeur (cm)").grid(row=0, column=4, sticky="w", padx=(0, 8))
        ttk.Entry(champs, textvariable=profondeur_var, width=10).grid(row=0, column=5)

        canvas = tk.Canvas(fenetre, bg="white", highlightthickness=1, highlightbackground="#cccccc")
        canvas.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        def definir_mode(mode: str, libelle: str) -> None:
            nonlocal point_depart, apercu_id
            mode_dessin.set(mode)
            texte_mode.set(f"Mode actif : {libelle}")
            point_depart = None
            if apercu_id is not None:
                canvas.delete(apercu_id)
                apercu_id = None

        def ajouter_objet(ids: list, points: list | None = None, donnees: dict | None = None) -> None:
            nonlocal points_face
            objets.append({"ids": ids, "points": points, "donnees": donnees})
            if points:
                points_face = points

        def effacer_dernier() -> None:
            if not objets:
                return
            objet = objets.pop()
            for item_id in objet["ids"]:
                canvas.delete(item_id)

        def lire_nombre(variable: tk.StringVar, libelle: str) -> float | None:
            try:
                valeur = float(variable.get().replace(",", "."))
            except ValueError:
                messagebox.showerror("Module dessin", f"{libelle} doit être un nombre.")
                return None
            if valeur <= 0:
                messagebox.showerror("Module dessin", f"{libelle} doit être supérieur à zéro.")
                return None
            return valeur

        def cadre_dessin() -> tuple[float, float, float, float, float] | None:
            largeur_cm = lire_nombre(largeur_var, "La largeur")
            hauteur_cm = lire_nombre(hauteur_var, "La hauteur")
            profondeur_cm = lire_nombre(profondeur_var, "La profondeur")
            if largeur_cm is None or hauteur_cm is None or profondeur_cm is None:
                return None

            fenetre.update_idletasks()
            marge = 70
            largeur_canvas = max(canvas.winfo_width(), 640)
            hauteur_canvas = max(canvas.winfo_height(), 360)
            echelle = min(
                (largeur_canvas - marge * 2) / largeur_cm,
                (hauteur_canvas - marge * 2) / hauteur_cm,
                5,
            )
            echelle = max(echelle, 1)
            largeur = largeur_cm * echelle
            hauteur = hauteur_cm * echelle
            profondeur = profondeur_cm * echelle
            x = (largeur_canvas - largeur) / 2
            y = (hauteur_canvas - hauteur) / 2
            return x, y, largeur, hauteur, profondeur

        def aplatir(points: list[tuple[float, float]]) -> list[float]:
            coords = []
            for x, y in points:
                coords.extend((x, y))
            return coords

        def tracer_polyligne(points: list[tuple[float, float]], fermer: bool = True) -> int:
            points_trace = points + [points[0]] if fermer else points
            return canvas.create_line(*aplatir(points_trace), fill="black", width=2)

        def tracer_forme(nom: str, points: list[tuple[float, float]], elements: list[dict] | None = None) -> None:
            ids = [tracer_polyligne(points)]
            donnees_elements = [{"type": "polyligne", "points": points, "couleur": "black"}]
            if elements:
                for element in elements:
                    if element["type"] == "ligne":
                        ids.append(canvas.create_line(*element["coords"], fill="black", width=2))
                    elif element["type"] == "courbe":
                        ids.append(canvas.create_line(*aplatir(element["points"]), fill="black", width=2))
                    donnees_elements.append(element)
            ajouter_objet(ids, points, {"type": "groupe", "elements": donnees_elements, "nom": nom})
            mode_dessin.set("")
            texte_mode.set(f"Forme créée : {nom}")

        def points_arc(cx: float, cy: float, rayon_x: float, rayon_y: float, depart: float, fin: float) -> list[tuple[float, float]]:
            points = []
            for index in range(25):
                t = depart + (fin - depart) * index / 24
                points.append((cx + rayon_x * math.cos(t), cy + rayon_y * math.sin(t)))
            return points

        def dessiner_pierre_rectangulaire() -> None:
            cadre = cadre_dessin()
            if not cadre:
                return
            x, y, largeur, hauteur, _profondeur = cadre
            tracer_forme(
                "Pierre rectangulaire",
                [(x, y), (x + largeur, y), (x + largeur, y + hauteur), (x, y + hauteur)],
            )

        def dessiner_linteau_cintre() -> None:
            cadre = cadre_dessin()
            if not cadre:
                return
            x, y, largeur, hauteur, _profondeur = cadre
            fleche = min(hauteur * 0.45, largeur * 0.5)
            naissance = y + fleche
            arc = points_arc(x + largeur / 2, naissance, largeur / 2, fleche, math.pi, 0)
            points = [(x, y + hauteur), (x, naissance)] + arc[1:-1] + [(x + largeur, naissance), (x + largeur, y + hauteur)]
            tracer_forme("Linteau cintré", points)

        def dessiner_arc_plein_cintre() -> None:
            cadre = cadre_dessin()
            if not cadre:
                return
            x, y, largeur, hauteur, _profondeur = cadre
            epaisseur = min(largeur, hauteur) * 0.14
            rayon = largeur / 2
            naissance = y + rayon
            hauteur_pied = max(epaisseur, hauteur - rayon)
            bas = naissance + hauteur_pied
            arc_exterieur = points_arc(x + rayon, naissance, rayon, rayon, math.pi, 0)
            points = [(x, bas), (x, naissance)] + arc_exterieur[1:-1] + [(x + largeur, naissance), (x + largeur, bas)]
            rayon_interieur = max(1, rayon - epaisseur)
            naissance_interieure = naissance
            arc_interieur = points_arc(
                x + rayon,
                naissance_interieure,
                rayon_interieur,
                rayon_interieur,
                math.pi,
                0,
            )
            elements = [
                {"type": "courbe", "points": arc_interieur, "couleur": "black"},
                {"type": "ligne", "coords": (x + epaisseur, naissance, x + epaisseur, bas), "couleur": "black"},
                {"type": "ligne", "coords": (x + largeur - epaisseur, naissance, x + largeur - epaisseur, bas), "couleur": "black"},
            ]
            tracer_forme("Arc plein cintre", points, elements)

        def dessiner_colonne_simple() -> None:
            cadre = cadre_dessin()
            if not cadre:
                return
            x, y, largeur, hauteur, _profondeur = cadre
            fut_x = x + largeur * 0.24
            fut_l = largeur * 0.52
            base_h = hauteur * 0.14
            chapiteau_h = hauteur * 0.14
            points = [(x, y + hauteur), (x + largeur, y + hauteur), (x + largeur, y + hauteur - base_h), (fut_x + fut_l, y + hauteur - base_h), (fut_x + fut_l, y + chapiteau_h), (x + largeur, y + chapiteau_h), (x + largeur, y), (x, y), (x, y + chapiteau_h), (fut_x, y + chapiteau_h), (fut_x, y + hauteur - base_h), (x, y + hauteur - base_h)]
            elements = [
                {"type": "ligne", "coords": (fut_x, y + chapiteau_h, fut_x + fut_l, y + chapiteau_h), "couleur": "black"},
                {"type": "ligne", "coords": (fut_x, y + hauteur - base_h, fut_x + fut_l, y + hauteur - base_h), "couleur": "black"},
            ]
            tracer_forme("Colonne simple", points, elements)

        def dessiner_appui_seuil() -> None:
            cadre = cadre_dessin()
            if not cadre:
                return
            x, y, largeur, hauteur, profondeur = cadre
            bec = min(hauteur * 0.28, max(8, profondeur * 0.12))
            pente = min(hauteur * 0.18, 18)
            points = [
                (x, y + pente),
                (x + largeur, y),
                (x + largeur, y + hauteur - bec),
                (x + largeur * 0.88, y + hauteur),
                (x + largeur * 0.12, y + hauteur),
                (x, y + hauteur - bec),
            ]
            tracer_forme("Appui / seuil", points)

        def debuter_dessin(event) -> None:
            nonlocal point_depart
            mode = mode_dessin.get()
            if mode == "profondeur":
                point_depart = (event.x, event.y)
            elif mode == "numero":
                numero = prochain_numero.get()
                rayon = 16
                oval_id = canvas.create_oval(
                    event.x - rayon,
                    event.y - rayon,
                    event.x + rayon,
                    event.y + rayon,
                    outline="black",
                    width=2,
                    fill="white",
                )
                text_id = canvas.create_text(
                    event.x,
                    event.y,
                    text=str(numero),
                    fill="black",
                    font=("Helvetica", 14, "bold"),
                )
                ajouter_objet(
                    [oval_id, text_id],
                    None,
                    {
                        "type": "numero",
                        "x": event.x,
                        "y": event.y,
                        "numero": numero,
                        "couleur": "black",
                    },
                )
                prochain_numero.set(numero + 1)

        def deplacer_dessin(event) -> None:
            nonlocal apercu_id
            if point_depart is None or mode_dessin.get() != "profondeur":
                return

            if apercu_id is not None:
                canvas.delete(apercu_id)

            x1, y1 = point_depart
            apercu_id = canvas.create_line(x1, y1, event.x, event.y, fill="black", width=2, dash=(4, 2))

        def terminer_dessin(event) -> None:
            nonlocal point_depart, apercu_id
            if point_depart is None or mode_dessin.get() != "profondeur":
                return

            if apercu_id is not None:
                canvas.delete(apercu_id)
                apercu_id = None

            x1, y1 = point_depart
            x2, y2 = event.x, event.y
            item_id = canvas.create_line(x1, y1, x2, y2, fill="black", width=2, dash=(4, 2))
            points = [(x1, y1), (x2, y2)]
            donnees = {"type": "ligne", "coords": (x1, y1, x2, y2), "couleur": "black", "dash": True}

            ajouter_objet([item_id], points, donnees)
            point_depart = None

        def generer_3D() -> None:
            if len(points_face) < 2:
                messagebox.showerror("Bloc 3D", "Dessinez d'abord une face.")
                return

            try:
                profondeur = max(1.0, float(profondeur_var.get().replace(",", ".")))
            except ValueError:
                messagebox.showerror("Bloc 3D", "La profondeur doit être un nombre.")
                return

            decalage = min(90, max(20, profondeur * 0.6))
            dx = decalage
            dy = -decalage
            face_avant = points_face + [points_face[0]]
            face_arriere = [(x + dx, y + dy) for x, y in face_avant]
            ids = []

            coords_arriere = []
            for x, y in face_arriere:
                coords_arriere.extend((x, y))
            ids.append(canvas.create_line(*coords_arriere, fill="black", width=2))

            coords_avant = []
            for x, y in face_avant:
                coords_avant.extend((x, y))
            ids.append(canvas.create_line(*coords_avant, fill="black", width=2))

            pas = max(1, len(points_face) // 6)
            elements = [
                {"type": "polyligne", "points": face_arriere[:-1], "couleur": "black"},
                {"type": "polyligne", "points": points_face[:], "couleur": "black"},
            ]
            for index, (x, y) in enumerate(points_face):
                if index % pas == 0:
                    ids.append(canvas.create_line(x, y, x + dx, y + dy, fill="black", width=2))
                    elements.append({"type": "ligne", "coords": (x, y, x + dx, y + dy), "couleur": "black"})

            objets.append({"ids": ids, "points": None, "donnees": {"type": "groupe", "elements": elements}})

        def ligne_pointillee(draw, coords: tuple, couleur: str) -> None:
            x1, y1, x2, y2 = coords
            segments = 24
            for i in range(0, segments, 2):
                xa = x1 + (x2 - x1) * i / segments
                ya = y1 + (y2 - y1) * i / segments
                xb = x1 + (x2 - x1) * (i + 1) / segments
                yb = y1 + (y2 - y1) * (i + 1) / segments
                draw.line((xa, ya, xb, yb), fill=couleur, width=2)

        def dessiner_png(draw, donnees: dict) -> None:
            if not donnees:
                return
            if donnees["type"] == "groupe":
                for element in donnees["elements"]:
                    dessiner_png(draw, element)
            elif donnees["type"] == "ligne":
                if donnees.get("dash"):
                    ligne_pointillee(draw, donnees["coords"], donnees["couleur"])
                else:
                    draw.line(donnees["coords"], fill=donnees["couleur"], width=2)
            elif donnees["type"] == "rectangle":
                draw.rectangle(donnees["coords"], outline=donnees["couleur"], width=2)
            elif donnees["type"] == "polyligne":
                points = donnees["points"]
                if len(points) >= 2:
                    draw.line(points + [points[0]], fill=donnees["couleur"], width=2)
            elif donnees["type"] == "courbe":
                points = donnees["points"]
                if len(points) >= 2:
                    draw.line(points, fill=donnees["couleur"], width=2)
            elif donnees["type"] == "numero":
                x = donnees["x"]
                y = donnees["y"]
                rayon = 16
                couleur = donnees["couleur"]
                draw.ellipse((x - rayon, y - rayon, x + rayon, y + rayon), outline=couleur, fill="white", width=2)
                draw.text((x - 5, y - 8), str(donnees["numero"]), fill=couleur)

        def enregistrer_png() -> None:
            try:
                dossier = self._dossier_chantier_selectionne() / "Dessins"
                dossier.mkdir(parents=True, exist_ok=True)
            except Exception as erreur:
                messagebox.showerror("Module dessin", f"Impossible de trouver le chantier:\n{erreur}")
                return

            largeur = max(1, canvas.winfo_width())
            hauteur = max(1, canvas.winfo_height())
            image = Image.new("RGB", (largeur, hauteur), "white")
            draw = ImageDraw.Draw(image)
            for objet in objets:
                dessiner_png(draw, objet.get("donnees"))

            chemin = dossier / f"dessin_{time.strftime('%Y%m%d_%H%M%S')}.png"
            image.save(chemin)
            messagebox.showinfo("Module dessin", f"Dessin enregistré:\n{chemin}")

        ttk.Button(champs, text="Pierre rectangulaire", command=dessiner_pierre_rectangulaire).grid(
            row=1, column=0, pady=(10, 0), sticky="w"
        )
        ttk.Button(champs, text="Linteau cintré", command=dessiner_linteau_cintre).grid(
            row=1, column=1, pady=(10, 0), sticky="w"
        )
        ttk.Button(champs, text="Arc plein cintre", command=dessiner_arc_plein_cintre).grid(
            row=1, column=2, pady=(10, 0), sticky="w"
        )
        ttk.Button(champs, text="Colonne simple", command=dessiner_colonne_simple).grid(
            row=1, column=3, pady=(10, 0), sticky="w"
        )
        ttk.Button(champs, text="Appui / seuil", command=dessiner_appui_seuil).grid(
            row=1, column=4, pady=(10, 0), sticky="w"
        )
        ttk.Button(champs, text="Profondeur", command=lambda: definir_mode("profondeur", "Profondeur")).grid(
            row=2, column=0, pady=(8, 0), sticky="w"
        )
        ttk.Button(champs, text="Texte / Numéro", command=lambda: definir_mode("numero", "Texte / Numéro")).grid(
            row=2, column=1, pady=(8, 0), sticky="w"
        )
        ttk.Button(champs, text="Effacer dernier", command=effacer_dernier).grid(
            row=2, column=2, pady=(8, 0), sticky="w"
        )
        ttk.Button(champs, text="Enregistrer PNG", command=enregistrer_png).grid(
            row=2, column=3, pady=(8, 0), sticky="w"
        )
        ttk.Label(champs, textvariable=texte_mode).grid(
            row=3, column=0, columnspan=6, pady=(8, 0), sticky="w"
        )

        canvas.bind("<ButtonPress-1>", debuter_dessin)
        canvas.bind("<B1-Motion>", deplacer_dessin)
        canvas.bind("<ButtonRelease-1>", terminer_dessin)

    def dessiner_bloc_3D(self) -> None:
        self.ouvrir_module_dessin()

    def creer_bloc_3d_depuis_crayon(self) -> None:
        fenetre = tk.Toplevel(self)
        fenetre.title("Bloc 3D")
        fenetre.geometry("1080x780")

        barre = ttk.Frame(fenetre, padding=8)
        barre.pack(fill="x")

        canvas = tk.Canvas(
            fenetre,
            width=1000,
            height=700,
            bg="white",
            highlightthickness=1,
            highlightbackground="#cccccc",
        )
        canvas.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        taille_grille = 20
        mode_dessin = tk.StringVar(value="ligne")
        couleur_dessin = tk.StringVar(value="black")
        longueur_var = tk.StringVar(value="")
        hauteur_var = tk.StringVar(value="")
        largeur_var = tk.StringVar(value="")
        point_courant = None
        points_polygone = []
        points_courbe = []
        apercu_id = None
        poignee_active = None
        objet_selectionne = None
        dernier_objet_dessine = None
        dernier_bloc_3d = None
        compteur_objets = 0
        objets = []

        def snap(x: int, y: int) -> tuple[int, int]:
            return (
                round(x / taille_grille) * taille_grille,
                round(y / taille_grille) * taille_grille,
            )

        def coords_points(points: list) -> list:
            coords = []
            for x, y in points:
                coords.extend((x, y))
            return coords

        def dessiner_quadrillage() -> None:
            canvas.delete("grille")
            largeur = max(canvas.winfo_width(), 1000)
            hauteur = max(canvas.winfo_height(), 700)
            for x in range(0, largeur + taille_grille, taille_grille):
                canvas.create_line(x, 0, x, hauteur, fill="#e0e0e0", tags=("grille",))
            for y in range(0, hauteur + taille_grille, taille_grille):
                canvas.create_line(0, y, largeur, y, fill="#e0e0e0", tags=("grille",))
            canvas.tag_lower("grille")

        def choisir_mode(mode: str) -> None:
            nonlocal points_polygone, points_courbe, apercu_id
            mode_dessin.set(mode)
            points_polygone = []
            points_courbe = []
            if apercu_id is not None:
                canvas.delete(apercu_id)
                apercu_id = None

        def effacer_dernier() -> None:
            nonlocal apercu_id, points_polygone, points_courbe, point_courant, objet_selectionne, dernier_objet_dessine
            if apercu_id is not None:
                canvas.delete(apercu_id)
                apercu_id = None
            points_polygone = []
            points_courbe = []
            if objets:
                objet = objets.pop()
                if objet_selectionne is objet:
                    objet_selectionne = None
                for item_id in objet["ids"]:
                    canvas.delete(item_id)
            point_courant = dernier_point_dessin()
            dernier_objet_dessine = dernier_objet_ligne_ou_courbe()

        def definir_couleur(couleur: str) -> None:
            couleur_dessin.set(couleur)

        def prochain_tag_objet() -> str:
            nonlocal compteur_objets
            compteur_objets += 1
            return f"objet_bloc_3d_{compteur_objets}"

        def dernier_point_dessin() -> tuple[int, int] | None:
            for objet in reversed(objets):
                if objet["type"] != "3d" and objet.get("points"):
                    return objet["points"][-1]
            return None

        def dernier_objet_ligne_ou_courbe() -> dict | None:
            for objet in reversed(objets):
                if objet["type"] in ("ligne", "courbe"):
                    return objet
            return None

        def style_objet(objet: dict, selectionne: bool = False) -> None:
            couleur = "#1565C0" if selectionne else objet.get("couleur", "black")
            largeur = 4 if selectionne else 2
            if objet["type"] in ("ligne", "courbe"):
                item_id = objet["ids"][0]
                canvas.itemconfigure(item_id, fill=couleur, width=largeur)
            elif objet["type"] == "polygone":
                canvas.itemconfigure(objet["ids"][0], outline=couleur, width=largeur)

        def selectionner_objet(objet: dict | None) -> None:
            nonlocal objet_selectionne
            if objet_selectionne is not None:
                style_objet(objet_selectionne, False)
            objet_selectionne = objet
            if objet_selectionne is not None:
                style_objet(objet_selectionne, True)

        def objet_depuis_item(item_id: int) -> dict | None:
            tags = set(canvas.gettags(item_id))
            for objet in reversed(objets):
                if objet["type"] in ("ligne", "courbe", "polygone") and objet.get("tag") in tags:
                    return objet
            return None

        def clic_selection(event) -> bool:
            item_ids = canvas.find_overlapping(event.x - 4, event.y - 4, event.x + 4, event.y + 4)
            for item_id in reversed(item_ids):
                objet = objet_depuis_item(item_id)
                if objet is not None:
                    selectionner_objet(objet)
                    return True
            selectionner_objet(None)
            return False

        def creer_ligne(points: list, couleur: str) -> dict:
            tag = prochain_tag_objet()
            item_id = canvas.create_line(*coords_points(points), fill=couleur, width=2, tags=(tag,))
            return {"type": "ligne", "ids": [item_id], "points": points[:], "couleur": couleur, "tag": tag}

        def creer_courbe(points: list, couleur: str) -> dict:
            tag = prochain_tag_objet()
            courbe_id = canvas.create_line(
                *coords_points(points),
                fill=couleur,
                width=2,
                smooth=True,
                tags=(tag,),
            )
            objet = {
                "type": "courbe",
                "ids": [],
                "courbe_id": courbe_id,
                "points": points[:],
                "couleur": couleur,
                "tag": tag,
            }
            creer_poignees_courbe(objet)
            return objet

        def dupliquer_selection() -> None:
            nonlocal point_courant, dernier_objet_dessine
            if objet_selectionne is None:
                return
            points = [(x, y + 40) for x, y in objet_selectionne["points"]]
            if objet_selectionne["type"] == "ligne":
                copie = creer_ligne(points, objet_selectionne.get("couleur", "black"))
            elif objet_selectionne["type"] == "courbe":
                copie = creer_courbe(points, objet_selectionne.get("couleur", "black"))
            else:
                return
            objets.append(copie)
            dernier_objet_dessine = copie
            selectionner_objet(copie)
            point_courant = dernier_point_dessin()

        def creer_poignees_courbe(objet: dict) -> None:
            objet["ids"] = [objet["courbe_id"]]
            for index, (x, y) in enumerate(objet["points"]):
                rayon = 5
                poignee_id = canvas.create_oval(
                    x - rayon,
                    y - rayon,
                    x + rayon,
                    y + rayon,
                    outline="black",
                    fill="white",
                    width=2,
                )
                objet["ids"].append(poignee_id)
                canvas.tag_bind(
                    poignee_id,
                    "<ButtonPress-1>",
                    lambda event, item=objet, numero=index: demarrer_deplacement_courbe(event, item, numero),
                )
                canvas.tag_bind(poignee_id, "<B1-Motion>", deplacer_poignee_courbe)
                canvas.tag_bind(poignee_id, "<ButtonRelease-1>", terminer_deplacement_courbe)

        def mettre_a_jour_courbe(objet: dict) -> None:
            canvas.coords(objet["courbe_id"], *coords_points(objet["points"]))
            for index, poignee_id in enumerate(objet["ids"][1:]):
                x, y = objet["points"][index]
                rayon = 5
                canvas.coords(poignee_id, x - rayon, y - rayon, x + rayon, y + rayon)

        def demarrer_deplacement_courbe(event, objet: dict, index: int) -> str:
            nonlocal poignee_active
            poignee_active = {"objet": objet, "index": index}
            return "break"

        def deplacer_poignee_courbe(event) -> str:
            nonlocal point_courant
            if poignee_active is None:
                return "break"
            x, y = snap(event.x, event.y)
            objet = poignee_active["objet"]
            objet["points"][poignee_active["index"]] = (x, y)
            mettre_a_jour_courbe(objet)
            point_courant = dernier_point_dessin()
            return "break"

        def terminer_deplacement_courbe(event) -> str:
            nonlocal poignee_active
            poignee_active = None
            return "break"

        def transformer_en_3d() -> None:
            nonlocal dernier_bloc_3d, apercu_id, dernier_objet_dessine, points_polygone, point_courant
            objet_source = objet_selectionne if objet_selectionne is not None else dernier_objet_dessine
            if mode_dessin.get() == "polygone" and len(points_polygone) >= 3:
                if apercu_id is not None:
                    canvas.delete(apercu_id)
                    apercu_id = None
                tag = prochain_tag_objet()
                item_id = canvas.create_polygon(
                    *coords_points(points_polygone),
                    outline=couleur_dessin.get(),
                    fill="",
                    width=2,
                    tags=(tag,),
                )
                objet_source = {
                    "type": "polygone",
                    "ids": [item_id],
                    "points": points_polygone[:],
                    "couleur": couleur_dessin.get(),
                    "tag": tag,
                }
                objets.append(objet_source)
                dernier_objet_dessine = objet_source
                points_polygone = []
                point_courant = objet_source["points"][-1]
            if objet_source is None:
                return

            try:
                longueur = float(longueur_var.get().replace(",", "."))
            except ValueError:
                longueur = 100
            try:
                hauteur = float(hauteur_var.get().replace(",", "."))
            except ValueError:
                hauteur = 40
            try:
                largeur = float(largeur_var.get().replace(",", "."))
            except ValueError:
                largeur = 40
            dx = largeur
            dy = -largeur * 0.6
            ids = []
            type_objet = objet_source.get("type")
            if type_objet in ("polygon", "polyline", "polyligne"):
                type_objet = "polygone"
            elif objet_source.get("ids"):
                for item_id in objet_source["ids"]:
                    if canvas.type(item_id) == "polygon":
                        type_objet = "polygone"
                        break
            points = objet_source.get("points") or []
            if type_objet == "polygone" and len(points) < 3 and objet_source.get("ids"):
                coords_polygone = canvas.coords(objet_source["ids"][0])
                points = list(zip(coords_polygone[0::2], coords_polygone[1::2]))
                objet_source["points"] = points
            if not points and type_objet != "polygone":
                return
            if type_objet == "ligne" and len(points) == 2:
                x1, y1 = points[0]
                x_orientation, y_orientation = points[-1]
                direction_x = x_orientation - x1
                direction_y = y_orientation - y1
                longueur_direction = math.hypot(direction_x, direction_y)
                if longueur_direction == 0:
                    return
                dx_normalise = direction_x / longueur_direction
                dy_normalise = direction_y / longueur_direction
                px = -dy_normalise
                py = dx_normalise
                x2 = x1 + dx_normalise * longueur
                y2 = y1 + dy_normalise * longueur
                x3 = x2 + px * hauteur
                y3 = y2 + py * hauteur
                x4 = x1 + px * hauteur
                y4 = y1 + py * hauteur
                face_avant = [
                    (x1, y1),
                    (x2, y2),
                    (x3, y3),
                    (x4, y4),
                ]
                face_arriere = [(x + dx, y + dy) for x, y in face_avant]
                for face in (face_avant, face_arriere):
                    for index in range(len(face)):
                        depart = face[index]
                        arrivee = face[(index + 1) % len(face)]
                        ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2))
                for depart, arrivee in zip(face_avant, face_arriere):
                    ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2))
            elif type_objet == "courbe" and len(points) >= 2:
                x1, y1 = points[0]
                x_orientation, y_orientation = points[-1]
                direction_x = x_orientation - x1
                direction_y = y_orientation - y1
                longueur_direction = math.hypot(direction_x, direction_y)
                if longueur_direction == 0:
                    return
                dx_normalise = direction_x / longueur_direction
                dy_normalise = direction_y / longueur_direction
                px = -dy_normalise
                py = dx_normalise
                facteur_longueur = longueur / longueur_direction
                courbe_avant = []
                for x, y in points:
                    vx = x - x1
                    vy = y - y1
                    projection = vx * dx_normalise + vy * dy_normalise
                    ecart = vx * px + vy * py
                    courbe_avant.append((
                        x1 + dx_normalise * projection * facteur_longueur + px * ecart,
                        y1 + dy_normalise * projection * facteur_longueur + py * ecart,
                    ))
                courbe_haute = [(x + px * hauteur, y + py * hauteur) for x, y in courbe_avant]
                courbe_arriere = [(x + dx, y + dy) for x, y in courbe_avant]
                courbe_haute_arriere = [(x + dx, y + dy) for x, y in courbe_haute]
                for courbe in (courbe_avant, courbe_haute, courbe_arriere, courbe_haute_arriere):
                    ids.append(canvas.create_line(*coords_points(courbe), fill="black", width=2, smooth=True))
                for depart, arrivee in (
                    (courbe_avant[0], courbe_haute[0]),
                    (courbe_avant[-1], courbe_haute[-1]),
                    (courbe_arriere[0], courbe_haute_arriere[0]),
                    (courbe_arriere[-1], courbe_haute_arriere[-1]),
                    (courbe_avant[0], courbe_arriere[0]),
                    (courbe_avant[-1], courbe_arriere[-1]),
                    (courbe_haute[0], courbe_haute_arriere[0]),
                    (courbe_haute[-1], courbe_haute_arriere[-1]),
                ):
                    ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2))
            elif type_objet == "polygone":
                if dernier_bloc_3d is not None:
                    for item_id in dernier_bloc_3d["ids"]:
                        canvas.delete(item_id)
                    dernier_bloc_3d = None
                coords = canvas.coords(objet_source["ids"][0])
                if not coords:
                    return
                points_polygone_3d = list(zip(coords[0::2], coords[1::2]))
                if len(points_polygone_3d) >= 2 and points_polygone_3d[0] == points_polygone_3d[-1]:
                    points_polygone_3d = points_polygone_3d[:-1]
                if len(points_polygone_3d) < 3:
                    return
                face_avant = points_polygone_3d
                face_arriere = [(x + dx, y + dy) for x, y in face_avant]
                ids.append(canvas.create_line(*coords_points(face_avant + [face_avant[0]]), fill="black", width=2))
                ids.append(canvas.create_line(*coords_points(face_arriere + [face_arriere[0]]), fill="black", width=2))
                for depart, arrivee in zip(face_avant, face_arriere):
                    ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2))

            for item_id in ids:
                canvas.tag_raise(item_id)

            if ids:
                dernier_bloc_3d = {"type": "3d", "ids": ids, "points": []}
                objets.append(dernier_bloc_3d)
                selectionner_objet(None)
                for item_id in objet_source["ids"]:
                    canvas.itemconfigure(item_id, state="hidden")

        def rotation_bloc_3d() -> None:
            if dernier_bloc_3d is None:
                return
            coords = []
            for item_id in dernier_bloc_3d["ids"]:
                coords.extend(canvas.coords(item_id))
            if not coords:
                return
            points = list(zip(coords[0::2], coords[1::2]))
            cx = sum(x for x, _y in points) / len(points)
            cy = sum(y for _x, y in points) / len(points)
            angle = math.radians(15)
            cos_angle = math.cos(angle)
            sin_angle = math.sin(angle)
            for item_id in dernier_bloc_3d["ids"]:
                item_coords = canvas.coords(item_id)
                nouveaux_coords = []
                for x, y in zip(item_coords[0::2], item_coords[1::2]):
                    nouveaux_coords.extend((
                        cx + (x - cx) * cos_angle - (y - cy) * sin_angle,
                        cy + (x - cx) * sin_angle + (y - cy) * cos_angle,
                    ))
                canvas.coords(item_id, *nouveaux_coords)

        def clic_canvas(event) -> None:
            nonlocal point_courant, points_polygone, points_courbe, apercu_id, dernier_objet_dessine
            x, y = snap(event.x, event.y)
            mode = mode_dessin.get()

            if mode == "selection":
                clic_selection(event)
                return

            if mode == "ligne":
                if point_courant is None:
                    point_courant = (x, y)
                else:
                    x1, y1 = point_courant
                    objet = creer_ligne([(x1, y1), (x, y)], couleur_dessin.get())
                    objets.append(objet)
                    dernier_objet_dessine = objet
                    point_courant = (x, y)
                return

            if mode == "polygone":
                if point_courant is None:
                    point_courant = (x, y)
                    points_polygone = [(x, y)]
                    return
                if not points_polygone:
                    points_polygone = [point_courant]
                points_polygone.append((x, y))
                point_courant = (x, y)
                if apercu_id is not None:
                    canvas.delete(apercu_id)
                if len(points_polygone) >= 2:
                    apercu_id = canvas.create_line(
                        *coords_points(points_polygone),
                        fill=couleur_dessin.get(),
                        width=2,
                    )
                return

            if mode == "arc":
                if point_courant is None:
                    point_courant = (x, y)
                    return
                points_courbe.append((x, y))
                if len(points_courbe) == 2:
                    points = [point_courant, points_courbe[0], points_courbe[1]]
                    objet = creer_courbe(points, couleur_dessin.get())
                    objets.append(objet)
                    dernier_objet_dessine = objet
                    selectionner_objet(objet)
                    point_courant = points[-1]
                    points_courbe = []
                return

            if mode == "texte":
                texte = simpledialog.askstring("Texte", "Texte à ajouter :", parent=fenetre)
                if not texte:
                    return
                item_id = canvas.create_text(x, y, text=texte, fill=couleur_dessin.get(), font=("Helvetica", 14))
                objets.append(
                    {
                        "type": "texte",
                        "ids": [item_id],
                        "points": [(x, y)],
                        "texte": texte,
                        "couleur": couleur_dessin.get(),
                    }
                )

        def fermer_polygone(event) -> str | None:
            nonlocal points_polygone, apercu_id, point_courant, dernier_objet_dessine
            if mode_dessin.get() != "polygone" or len(points_polygone) < 3:
                return None
            if apercu_id is not None:
                canvas.delete(apercu_id)
                apercu_id = None
            tag = prochain_tag_objet()
            item_id = canvas.create_polygon(
                *coords_points(points_polygone),
                outline=couleur_dessin.get(),
                fill="",
                width=2,
                tags=(tag,),
            )
            objet = {
                "type": "polygone",
                "ids": [item_id],
                "points": points_polygone[:],
                "couleur": couleur_dessin.get(),
                "tag": tag,
            }
            objets.append(objet)
            dernier_objet_dessine = objet
            selectionner_objet(objet)
            points_polygone = []
            point_courant = objet["points"][-1]
            return "break"

        def enregistrer_pierre() -> None:
            fenetre_save = tk.Toplevel(fenetre)
            fenetre_save.title("Enregistrer pierre")
            fenetre_save.geometry("360x190")
            fenetre_save.transient(fenetre)

            try:
                dossier_elements = self._dossier_elements_chantier()
                numero_defaut = self._prochain_numero_element(dossier_elements, "DS")
            except Exception:
                dossier_elements = None
                numero_defaut = ""

            numero_var = tk.StringVar(value=numero_defaut)
            commentaire_var = tk.StringVar()

            ttk.Label(fenetre_save, text="Numéro pierre").pack(anchor="w", padx=12, pady=(12, 3))
            ttk.Entry(fenetre_save, textvariable=numero_var, width=32).pack(fill="x", padx=12)
            ttk.Label(fenetre_save, text="Commentaire").pack(anchor="w", padx=12, pady=(10, 3))
            ttk.Entry(fenetre_save, textvariable=commentaire_var, width=32).pack(fill="x", padx=12)

            def valider() -> None:
                numero = numero_var.get().strip()
                if not numero:
                    messagebox.showerror("Enregistrer pierre", "Indiquez un numéro de pierre.", parent=fenetre_save)
                    return
                if numero.upper().startswith("DS") and numero[2:].isdigit():
                    nom_fichier = f"DS{int(numero[2:]):02d}"
                elif numero.isdigit():
                    nom_fichier = f"DS{int(numero):02d}"
                else:
                    messagebox.showerror("Enregistrer pierre", "Utilisez un numéro de type DS01, DS02, DS03...", parent=fenetre_save)
                    return
                nom_fichier = re.sub(r"[^A-Za-z0-9_-]", "_", nom_fichier)

                try:
                    dossier = dossier_elements if dossier_elements is not None else self._dossier_elements_chantier()
                except Exception as erreur:
                    messagebox.showerror("Enregistrer pierre", f"Impossible de trouver le chantier:\n{erreur}", parent=fenetre_save)
                    return

                type_pierre = ""
                for objet in reversed(objets):
                    if objet.get("type") != "3d":
                        type_pierre = objet.get("type", "")
                        break

                objets_export = []
                for objet in objets:
                    ids_export = []
                    for item_id in objet.get("ids", []):
                        ids_export.append(
                            {
                                "id": item_id,
                                "type_canvas": canvas.type(item_id),
                                "coords": canvas.coords(item_id),
                                "state": canvas.itemcget(item_id, "state"),
                            }
                        )
                    objets_export.append(
                        {
                            "type": objet.get("type"),
                            "points": objet.get("points"),
                            "couleur": objet.get("couleur"),
                            "tag": objet.get("tag"),
                            "ids": ids_export,
                        }
                    )

                donnees = {
                    "numero": nom_fichier,
                    "element": "Pierre 3D",
                    "commentaire": commentaire_var.get().strip(),
                    "type_pierre": type_pierre,
                    "cotes": {
                        "longueur": longueur_var.get().strip(),
                        "hauteur": hauteur_var.get().strip(),
                        "largeur": largeur_var.get().strip(),
                    },
                    "objets": objets_export,
                }

                chemin = dossier / f"{nom_fichier}_Pierre_3D.json"
                chemin_png = dossier / f"{nom_fichier}.png"
                if chemin.exists() or chemin_png.exists():
                    messagebox.showerror("Enregistrer pierre", f"Le numéro {nom_fichier} existe déjà.", parent=fenetre_save)
                    return
                self._valider_numero_element(dossier, "DS", nom_fichier)
                canvas.update_idletasks()
                image = Image.new("RGB", (max(1, canvas.winfo_width()), max(1, canvas.winfo_height())), "white")
                draw = ImageDraw.Draw(image)
                for item_id in canvas.find_all():
                    if canvas.itemcget(item_id, "state") == "hidden":
                        continue
                    item_type = canvas.type(item_id)
                    coords = canvas.coords(item_id)
                    if item_type == "line" and len(coords) >= 4:
                        points = list(zip(coords[0::2], coords[1::2]))
                        couleur = canvas.itemcget(item_id, "fill") or "black"
                        largeur_trait = int(float(canvas.itemcget(item_id, "width") or 1))
                        draw.line(points, fill=couleur, width=largeur_trait)
                    elif item_type == "polygon" and len(coords) >= 6:
                        points = list(zip(coords[0::2], coords[1::2]))
                        remplissage = canvas.itemcget(item_id, "fill")
                        contour = canvas.itemcget(item_id, "outline")
                        if remplissage:
                            draw.polygon(points, fill=remplissage)
                        if contour:
                            draw.line(points + [points[0]], fill=contour, width=1)
                image.save(chemin_png)
                ecrire_json(chemin, donnees)
                messagebox.showinfo("Enregistrer pierre", f"Pierre enregistrée:\n{chemin_png}\n{chemin}", parent=fenetre_save)
                fenetre_save.destroy()

            ttk.Button(fenetre_save, text="Valider", command=valider).pack(pady=14)

        def afficher_mode_emploi() -> None:
            fenetre_aide = tk.Toplevel(fenetre)
            fenetre_aide.title("Mode d’emploi")
            fenetre_aide.geometry("900x600")
            fenetre_aide.minsize(820, 520)

            header = ttk.Frame(fenetre_aide, padding=(18, 16, 18, 10))
            header.pack(fill="x")

            tk.Label(
                header,
                text="MODE D’EMPLOI — BLOC 3D",
                font=("Helvetica", 20, "bold"),
                fg="#C00000",
                bg="#FFF176",
                padx=12,
                pady=10,
            ).pack(fill="x")

            ttk.Label(
                header,
                text="Guide rapide pour dessiner une pierre et obtenir son volume.",
                font=("Helvetica", 10),
                foreground="#4F6475",
            ).pack(anchor="w", pady=(8, 0))

            ttk.Separator(fenetre_aide).pack(fill="x")

            corps = ttk.Frame(fenetre_aide, padding=(14, 12, 14, 8))
            corps.pack(fill="both", expand=True)
            corps.columnconfigure(0, weight=1)
            corps.rowconfigure(0, weight=1)

            texte = tk.Text(
                corps,
                wrap="word",
                font=("Helvetica", 11),
                relief="flat",
                bd=0,
                padx=22,
                pady=18,
                spacing1=2,
                spacing3=7,
                background="#F2F2F2",
                foreground="#1E1E1E",
                insertwidth=0,
            )
            texte.grid(row=0, column=0, sticky="nsew")

            scroll = ttk.Scrollbar(corps, orient="vertical", command=texte.yview)
            scroll.grid(row=0, column=1, sticky="ns")
            texte.configure(yscrollcommand=scroll.set)

            texte.tag_configure("titre", font=("Helvetica", 19, "bold"), foreground="#163A59", spacing3=14)
            texte.tag_configure("intro", font=("Helvetica", 11), foreground="#405261", spacing3=10)
            texte.tag_configure("section", font=("Helvetica", 14, "bold"), foreground="#1F4E79", spacing1=14, spacing3=8)
            texte.tag_configure("texte", font=("Helvetica", 11), foreground="#1E1E1E", spacing3=6)
            texte.tag_configure("liste", font=("Helvetica", 11), foreground="#1E1E1E", lmargin1=22, lmargin2=42, spacing3=4)
            texte.tag_configure("regle", font=("Helvetica", 12, "bold"), foreground="#8A1C1C", background="#FFF3CD", spacing1=8, spacing3=10, lmargin1=10, lmargin2=10)
            texte.tag_configure("ok", font=("Helvetica", 11, "bold"), foreground="#1E6B34", spacing3=4)
            texte.tag_configure("attention", font=("Helvetica", 11, "bold"), foreground="#9C4F00", background="#FFF3CD", spacing3=4)
            texte.tag_configure("danger", font=("Helvetica", 11, "bold"), foreground="#B42318", spacing3=4)
            texte.tag_configure("fin", font=("Helvetica", 10, "italic"), foreground="#4F6475", spacing1=8, spacing3=10)

            contenu = [
                ("titre", "Mode d’emploi — Bloc 3D\n"),
                ("intro", "Cette fenêtre est prévue pour qu’un collègue perdu sache quoi faire, dans quel ordre, et quelles cotes remplir.\n"),
                ("regle", "⚠ RÈGLE PRINCIPALE : le dessin donne la forme, les cotes donnent les dimensions réelles.\n"),
                ("liste", "✔ Le dessin n’a pas besoin d’être parfaitement précis.\n"),
                ("liste", "✔ Le volume apparaît après le clic sur Transformer en 3D.\n"),
                ("liste", "❌ Ne pas remplir Longueur pour un polygone.\n"),

                ("section", "\n1. PIERRE DROITE — bouton Ligne\n"),
                ("texte", "Utiliser ce mode pour une pierre droite.\n"),
                ("liste", "✔ Cliquer sur Ligne.\n"),
                ("liste", "✔ Tracer une ligne.\n"),
                ("liste", "✔ Saisir Longueur.\n"),
                ("liste", "✔ Saisir Hauteur.\n"),
                ("liste", "✔ Saisir Largeur.\n"),
                ("liste", "✔ Cliquer sur Transformer en 3D.\n"),
                ("ok", "Cotes à remplir : Longueur OUI / Hauteur OUI / Largeur OUI\n"),

                ("section", "\n2. PIERRE COURBE / CINTRE — bouton Courbe\n"),
                ("texte", "Utiliser ce mode pour une pierre courbe ou un cintre.\n"),
                ("liste", "✔ Cliquer sur Courbe.\n"),
                ("liste", "✔ Tracer la courbe.\n"),
                ("liste", "✔ Saisir Longueur.\n"),
                ("liste", "✔ Saisir Hauteur.\n"),
                ("liste", "✔ Saisir Largeur.\n"),
                ("liste", "✔ Cliquer sur Transformer en 3D.\n"),
                ("ok", "Cotes à remplir : Longueur OUI / Hauteur OUI / Largeur OUI\n"),

                ("section", "\n3. PIERRE LIBRE — bouton Polygone\n"),
                ("texte", "Utiliser ce mode pour une pierre de forme libre.\n"),
                ("liste", "✔ Cliquer sur Polygone.\n"),
                ("liste", "✔ Cliquer les points autour de la forme.\n"),
                ("liste", "✔ Saisir Hauteur.\n"),
                ("liste", "✔ Saisir Largeur.\n"),
                ("liste", "✔ Cliquer sur Transformer en 3D.\n"),
                ("attention", "⚠ Important : pour le polygone, ne pas remplir Longueur.\n"),
                ("liste", "✔ La forme est donnée par le dessin.\n"),
                ("liste", "✔ La hauteur et la largeur donnent le volume.\n"),
                ("ok", "Cotes à remplir : Longueur NON / Hauteur OUI / Largeur OUI\n"),

                ("section", "\n4. APRÈS LA 3D\n"),
                ("liste", "✔ Le volume apparaît automatiquement.\n"),
                ("liste", "✔ Les traits noirs représentent les arêtes de la pierre.\n"),
                ("liste", "⚠ Si le résultat ne convient pas, effacer et recommencer.\n"),

                ("section", "\nRÈGLE À RETENIR\n"),
                ("liste", "✔ Ligne = pierre droite.\n"),
                ("liste", "✔ Courbe = pierre courbe / cintre.\n"),
                ("liste", "✔ Polygone = pierre libre.\n"),
                ("regle", "Le dessin donne la forme.\nLes cotes donnent les dimensions réelles.\n"),
                ("fin", "\nFin du mode d’emploi Bloc 3D.\n"),
            ]

            for tag, bloc in contenu:
                texte.insert("end", bloc, tag)
            texte.configure(state="disabled")
            texte.yview_moveto(0)

        bloc_dessin = ttk.LabelFrame(barre, text="Dessin", padding=6)
        bloc_dessin.pack(side="left", anchor="n", padx=(0, 8))
        ttk.Button(bloc_dessin, text="Ligne", command=lambda: choisir_mode("ligne")).pack(fill="x", pady=2)
        ttk.Button(bloc_dessin, text="Polygone", command=lambda: choisir_mode("polygone")).pack(fill="x", pady=2)
        ttk.Button(bloc_dessin, text="Courbe", command=lambda: choisir_mode("arc")).pack(fill="x", pady=2)
        ttk.Button(bloc_dessin, text="Texte", command=lambda: choisir_mode("texte")).pack(fill="x", pady=2)

        bloc_edition = ttk.LabelFrame(barre, text="Édition", padding=6)
        bloc_edition.pack(side="left", anchor="n", padx=(0, 8))
        ttk.Button(bloc_edition, text="Sélection", command=lambda: choisir_mode("selection")).pack(fill="x", pady=2)
        ttk.Button(bloc_edition, text="Dupliquer", command=dupliquer_selection).pack(fill="x", pady=2)
        ttk.Button(bloc_edition, text="Effacer dernier", command=effacer_dernier).pack(fill="x", pady=2)

        bloc_3d = ttk.LabelFrame(barre, text="Bloc 3D", padding=6)
        bloc_3d.pack(side="left", anchor="n", padx=(0, 8))
        ttk.Button(bloc_3d, text="Transformer en 3D", command=transformer_en_3d).pack(fill="x", pady=2)
        ttk.Button(bloc_3d, text="Rotation", command=rotation_bloc_3d).pack(fill="x", pady=2)
        ttk.Button(bloc_3d, text="Enregistrer pierre", command=enregistrer_pierre).pack(fill="x", pady=2)

        bloc_aide = ttk.LabelFrame(barre, text="Aide", padding=6)
        bloc_aide.pack(side="left", anchor="n", padx=(0, 8))
        button_mode_emploi = tk.Button(bloc_aide, text="Mode d'emploi", command=afficher_mode_emploi)
        button_mode_emploi.config(
            bg="#FFD700",
            fg="red",
            font=("Arial", 12, "bold"),
            activebackground="#FFC300",
            padx=10,
            pady=4,
        )
        button_mode_emploi["highlightbackground"] = "#FFD700"
        button_mode_emploi.pack(fill="x", pady=2)

        bloc_options = ttk.LabelFrame(barre, text="Options", padding=6)
        bloc_options.pack(side="left", anchor="n", padx=(0, 8))
        bouton_couleur = ttk.Menubutton(bloc_options, text="Couleur")
        menu_couleur = tk.Menu(bouton_couleur, tearoff=False)
        menu_couleur.add_command(label="Vert - greffon", command=lambda: definir_couleur("#2E7D32"))
        menu_couleur.add_command(label="Rouge - réparation", command=lambda: definir_couleur("#C62828"))
        menu_couleur.add_command(label="Bleu - finition", command=lambda: definir_couleur("#1565C0"))
        menu_couleur.add_command(label="Noir - broche", command=lambda: definir_couleur("black"))
        bouton_couleur.configure(menu=menu_couleur)
        bouton_couleur.pack(fill="x", pady=2)

        bloc_cotes = ttk.LabelFrame(barre, text="Cotes", padding=6)
        bloc_cotes.pack(side="left", anchor="n", padx=(0, 8))
        ttk.Label(bloc_cotes, text="Longueur").pack(anchor="w")
        ttk.Entry(bloc_cotes, textvariable=longueur_var, width=8).pack(fill="x", pady=(0, 2))
        ttk.Label(bloc_cotes, text="Hauteur").pack(anchor="w")
        ttk.Entry(bloc_cotes, textvariable=hauteur_var, width=8).pack(fill="x", pady=(0, 2))
        ttk.Label(bloc_cotes, text="Largeur").pack(anchor="w")
        ttk.Entry(bloc_cotes, textvariable=largeur_var, width=8).pack(fill="x", pady=(0, 2))

        canvas.bind("<Button-1>", clic_canvas)
        canvas.bind("<Double-Button-1>", fermer_polygone)
        canvas.bind("<Configure>", lambda _event: dessiner_quadrillage())
        dessiner_quadrillage()

    def _afficher_plan(self, image_path: Path, mode_affichage: str = "plan") -> None:
        fenetre = tk.Toplevel(self)
        fenetre.title("Plan généré")
        fenetre.geometry("1700x1050")
        fenetre.minsize(1500, 900)

        image_originale = Image.open(image_path).convert("RGB")
        if mode_affichage == "photo":
            image_plan_affichee = image_originale.copy()
        else:
            gris = ImageOps.grayscale(image_originale)
            largeur_reduite = max(1, gris.width // 4)
            hauteur_reduite = max(1, gris.height // 4)
            structure = gris.resize((largeur_reduite, hauteur_reduite), Image.Resampling.BILINEAR)
            structure = structure.resize(gris.size, Image.Resampling.BICUBIC)
            structure = structure.filter(ImageFilter.MedianFilter(size=11))
            structure = structure.filter(ImageFilter.GaussianBlur(radius=2.8))
            structure = ImageEnhance.Contrast(structure).enhance(0.62)
            structure = ImageOps.autocontrast(structure, cutoff=7)

            contours = structure.filter(ImageFilter.FIND_EDGES)
            contours = contours.filter(ImageFilter.GaussianBlur(radius=1.0))
            contours = ImageOps.autocontrast(contours, cutoff=10)
            masque_traits = contours.point(lambda p: 255 if p >= 118 else 0)
            masque_traits = masque_traits.filter(ImageFilter.MedianFilter(size=5))
            masque_traits = masque_traits.filter(ImageFilter.MinFilter(size=3))
            masque_traits = masque_traits.filter(ImageFilter.MaxFilter(size=5))
            masque_traits = masque_traits.filter(ImageFilter.GaussianBlur(radius=0.25))

            fond_blanc = Image.new("L", gris.size, 255)
            calque_traits = Image.new("L", gris.size, 76)
            image_plan_affichee = Image.composite(calque_traits, fond_blanc, masque_traits).convert("RGB")
        chemin_numeros = image_path.with_name(f"{image_path.stem}_numeros.json")
        chemin_zones = image_path.with_name(f"{image_path.stem}_zones.json")
        zoom = tk.DoubleVar(value=0.25)
        zones = []
        if chemin_zones.exists():
            try:
                zones = lire_json(chemin_zones).get("zones", [])
            except Exception:
                zones = []
        numeros = []
        if chemin_numeros.exists():
            try:
                numeros = lire_json(chemin_numeros).get("numeros", [])
            except Exception:
                numeros = []
        compteurs_image = {"PH": 0, "PL": 0, "DS": 0}
        type_numero = tk.StringVar(value="")
        numero_actif = tk.StringVar(value="")
        mode_dessin = tk.StringVar(value="")
        debut_zone = None
        points_crayon = []
        apercu_zone_id = None
        ligne_temporaire_id = None
        distance_min_point_polygone = 0
        distance_min_apercu_polygone = 0
        zone_ids = []
        zone_images = []
        dernier_contour_crayon = None

        couleurs_zones = {
            "remplacement": {"label": "Remplacement pierre", "couleur": "#C62828", "alpha": 55},
            "greffon": {"label": "Greffon", "couleur": "#1565C0", "alpha": 55},
            "mortier": {"label": "Mortier minéral", "couleur": "#EF6C00", "alpha": 55},
            "reparation": {"label": "Réparation locale", "couleur": "#7B1FA2", "alpha": 55},
            "injection": {"label": "Injection / traitement", "couleur": "#2E7D32", "alpha": 55},
            "broches": {"label": "Broches", "couleur": "#777777", "width": 5},
            "fissures": {"label": "Fissures", "couleur": "#C62828", "width": 2},
            "finition": {"label": "Finition", "couleur": "", "stipple": ""},
        }
        metier_zone = tk.StringVar(value="remplacement")
        couleur_zone = tk.StringVar(value=couleurs_zones["remplacement"]["couleur"])
        annotation_zone = tk.StringVar(value="")
        annotations_zone = (
            "Remplacement de l'élément",
            "Greffon",
            "Réparation",
            "Mortier minéral",
            "Broche",
            "Fissure",
            "Finition",
        )
        self._creer_bloc_3d_depuis_dernier_crayon = None
        self._creer_bloc_3d_depuis_photo = None
        self._proposer_forme_pierre_depuis_photo = None

        barre_zoom = ttk.Frame(fenetre, padding=8)
        barre_zoom.pack(fill="x")
        bloc_types = ttk.LabelFrame(barre_zoom, text="Types et textes", padding=8)
        bloc_types.pack(side="left", anchor="n", padx=(0, 8), pady=(0, 4))
        bloc_dessin = ttk.LabelFrame(barre_zoom, text="Dessin", padding=8)
        bloc_dessin.pack(side="left", anchor="n", padx=(0, 8), pady=(0, 4))
        bloc_actions = ttk.LabelFrame(barre_zoom, text="Actions", padding=8)
        bloc_actions.pack(side="left", anchor="n", padx=(0, 8), pady=(0, 4))
        bloc_vue = ttk.LabelFrame(barre_zoom, text="Vue", padding=8)
        bloc_vue.pack(side="left", anchor="n", padx=(0, 8), pady=(0, 4))

        frame = ttk.Frame(fenetre)
        frame.pack(fill="both", expand=True)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        canvas = tk.Canvas(frame, bg="white", highlightthickness=0)
        scroll_y = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        scroll_x = ttk.Scrollbar(frame, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)

        canvas.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")

        image_id = None

        def fermer_fenetre() -> None:
            if getattr(self, "_creer_bloc_3d_depuis_dernier_crayon", None) == creer_bloc_3d_depuis_dernier_crayon:
                self._creer_bloc_3d_depuis_dernier_crayon = None
            if getattr(self, "_creer_bloc_3d_depuis_photo", None) == creer_bloc_3d_depuis_photo:
                self._creer_bloc_3d_depuis_photo = None
            if getattr(self, "_proposer_forme_pierre_depuis_photo", None) == proposer_forme_pierre_depuis_photo:
                self._proposer_forme_pierre_depuis_photo = None
            fenetre.destroy()

        def _coords_image(event) -> tuple:
            facteur = zoom.get()
            x = canvas.canvasx(event.x) / facteur
            y = canvas.canvasy(event.y) / facteur
            x = max(0, min(image_originale.width, x))
            y = max(0, min(image_originale.height, y))
            return x, y

        def _coords_canvas(zone: dict) -> tuple:
            facteur = zoom.get()
            return (
                zone["x1"] * facteur,
                zone["y1"] * facteur,
                zone["x2"] * facteur,
                zone["y2"] * facteur,
            )

        def _coords_ligne(points: list) -> list:
            facteur = zoom.get()
            coords = []
            for x, y in points:
                coords.extend((x * facteur, y * facteur))
            return coords

        def _points_canvas(points: list) -> list:
            facteur = zoom.get()
            return [(x * facteur, y * facteur) for x, y in points]

        def _polygone_canvas(points: list) -> list:
            coords = []
            for x, y in _points_canvas(points):
                coords.extend((x, y))
            return coords

        def _hex_rgba(couleur: str, alpha: int) -> tuple[int, int, int, int]:
            couleur = (couleur or "#000000").lstrip("#")
            if len(couleur) != 6:
                return (0, 0, 0, alpha)
            return (
                int(couleur[0:2], 16),
                int(couleur[2:4], 16),
                int(couleur[4:6], 16),
                alpha,
            )

        def _dessiner_remplissage_rgba(points: list, couleur: str, alpha: int) -> int | None:
            if len(points) < 3:
                return None
            facteur = zoom.get()
            largeur = max(1, int(image_originale.width * facteur))
            hauteur = max(1, int(image_originale.height * facteur))
            couche = Image.new("RGBA", image_originale.size, (0, 0, 0, 0))
            dessin = ImageDraw.Draw(couche)
            dessin.polygon([(float(x), float(y)) for x, y in points], fill=_hex_rgba(couleur, alpha))
            couche_zoom = couche.resize((largeur, hauteur), Image.Resampling.LANCZOS)
            photo_zone = ImageTk.PhotoImage(couche_zoom)
            zone_images.append(photo_zone)
            return canvas.create_image(0, 0, anchor="nw", image=photo_zone)

        def _centre_points(points: list) -> tuple:
            if not points:
                return 0, 0
            return (
                sum(point[0] for point in points) / len(points),
                sum(point[1] for point in points) / len(points),
            )

        def _point_dans_polygone(x: float, y: float, points: list) -> bool:
            dedans = False
            j = len(points) - 1
            for i, (xi, yi) in enumerate(points):
                xj, yj = points[j]
                if (yi > y) != (yj > y):
                    x_intersection = (xj - xi) * (y - yi) / ((yj - yi) or 1e-9) + xi
                    if x < x_intersection:
                        dedans = not dedans
                j = i
            return dedans

        def _fermer_points_crayon(points: list) -> list:
            if len(points) < 3:
                return []
            x1, y1 = points[0]
            x2, y2 = points[-1]
            if math.hypot(x2 - x1, y2 - y1) <= 25:
                return points[:] if points[-1] == points[0] else points[:] + [points[0]]
            return []

        def _trouver_contour_crayon(x: float, y: float) -> dict | None:
            if dernier_contour_crayon is not None:
                points = dernier_contour_crayon.get("points", [])
                points_fermes = _fermer_points_crayon(points)
                if points_fermes and _point_dans_polygone(x, y, points_fermes):
                    contour = dernier_contour_crayon.copy()
                    contour["points"] = points_fermes
                    return contour

            for zone in reversed(zones):
                points = zone.get("points", [])
                points_fermes = _fermer_points_crayon(points)
                if (
                    zone.get("type") == "crayon"
                    and points_fermes
                    and _point_dans_polygone(x, y, points_fermes)
                ):
                    contour = zone.copy()
                    contour["points"] = points_fermes
                    return contour
            return None

        def _detecter_contour_pierre(x: float, y: float) -> list:
            try:
                import cv2
                import numpy as np
            except Exception as erreur:
                messagebox.showerror("Bloc 3D", f"OpenCV est nécessaire pour détecter les contours:\n{erreur}")
                return []

            rayon = int(max(80, min(260, min(image_originale.width, image_originale.height) * 0.16)))
            gauche = max(0, int(x - rayon))
            haut = max(0, int(y - rayon))
            droite = min(image_originale.width, int(x + rayon))
            bas = min(image_originale.height, int(y + rayon))
            if droite - gauche < 20 or bas - haut < 20:
                return []

            image_zone = image_originale.crop((gauche, haut, droite, bas)).convert("RGB")
            image_np = np.array(image_zone)
            gris = cv2.cvtColor(image_np, cv2.COLOR_RGB2GRAY)
            gris = cv2.equalizeHist(gris)
            gris = cv2.GaussianBlur(gris, (5, 5), 0)
            contours = cv2.Canny(gris, 40, 120)
            kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3))
            contours = cv2.dilate(contours, kernel, iterations=1)
            contours = cv2.morphologyEx(contours, cv2.MORPH_CLOSE, kernel, iterations=2)

            resultats, _hierarchie = cv2.findContours(contours, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
            if not resultats:
                return [
                    (x - rayon * 0.55, y - rayon * 0.30),
                    (x - rayon * 0.15, y - rayon * 0.48),
                    (x + rayon * 0.45, y - rayon * 0.36),
                    (x + rayon * 0.55, y + rayon * 0.12),
                    (x + rayon * 0.25, y + rayon * 0.46),
                    (x - rayon * 0.42, y + rayon * 0.38),
                ]

            centre_local = (x - gauche, y - haut)
            meilleur = None
            meilleur_score = None
            for contour in resultats:
                aire = cv2.contourArea(contour)
                if aire < 250:
                    continue
                bx, by, bw, bh = cv2.boundingRect(contour)
                contient_clic = bx <= centre_local[0] <= bx + bw and by <= centre_local[1] <= by + bh
                distance = abs((bx + bw / 2) - centre_local[0]) + abs((by + bh / 2) - centre_local[1])
                score = distance - (aire * 0.01) - (1000 if contient_clic else 0)
                if meilleur_score is None or score < meilleur_score:
                    meilleur = contour
                    meilleur_score = score

            if meilleur is None:
                meilleur = max(resultats, key=cv2.contourArea)

            epsilon = max(2.0, cv2.arcLength(meilleur, True) * 0.025)
            contour = cv2.approxPolyDP(meilleur, epsilon, True)
            points = [(float(gauche + point[0][0]), float(haut + point[0][1])) for point in contour]
            return points if len(points) >= 3 else []

        def _ajouter_forme_pierre_depuis_point(x: float, y: float) -> None:
            points = _detecter_contour_pierre(x, y)
            if not points:
                messagebox.showerror("Bloc 3D", "Forme non détectée autour de cette pierre.")
                return
            zones.append({"type": "pierre_auto", "points": points})
            sauvegarder_zones()
            redessiner_zones()

        def _infos_metier(zone: dict) -> dict:
            return couleurs_zones.get(zone.get("metier"), {})

        def _textes_zone(zone: dict) -> list:
            textes = []
            for annotation in zone.get("annotations", []):
                if isinstance(annotation, dict) and annotation.get("texte"):
                    textes.append(annotation)
            if zone.get("annotation"):
                textes.append({"texte": zone["annotation"], "dx": 0, "dy": 0})
            return textes

        def redessiner_legende() -> None:
            metiers_utilises = []
            for zone in zones:
                metier = zone.get("metier")
                if metier in couleurs_zones and metier not in metiers_utilises:
                    metiers_utilises.append(metier)
            if not metiers_utilises:
                return

            facteur = zoom.get()
            x0 = canvas.canvasx(12)
            y0 = canvas.canvasy(12)
            largeur = 235
            hauteur_ligne = 22
            hauteur = 12 + hauteur_ligne * len(metiers_utilises)
            fond_id = canvas.create_rectangle(
                x0,
                y0,
                x0 + largeur,
                y0 + hauteur,
                fill="white",
                outline="#777777",
            )
            zone_ids.append(fond_id)
            for index, metier in enumerate(metiers_utilises):
                infos = couleurs_zones[metier]
                y = y0 + 10 + index * hauteur_ligne
                couleur = infos.get("couleur") or "black"
                if metier in ("fissures", "finition"):
                    symbole_id = canvas.create_line(x0 + 10, y + 7, x0 + 32, y + 7, fill=couleur, width=2)
                elif metier == "broches":
                    symbole_id = canvas.create_rectangle(
                        x0 + 10,
                        y + 2,
                        x0 + 32,
                        y + 14,
                        fill=couleur,
                        outline=couleur,
                    )
                else:
                    symbole_id = canvas.create_rectangle(
                        x0 + 10,
                        y + 2,
                        x0 + 32,
                        y + 14,
                        fill=couleur,
                        outline=couleur,
                    )
                texte_id = canvas.create_text(
                    x0 + 40,
                    y + 8,
                    text=f"{infos['label']}",
                    anchor="w",
                    fill="black",
                    font=("Arial", max(9, int(10 * facteur))),
                )
                zone_ids.extend([symbole_id, texte_id])

        def redessiner_zones() -> None:
            nonlocal apercu_zone_id, ligne_temporaire_id
            for zone_id in zone_ids:
                canvas.delete(zone_id)
            if apercu_zone_id is not None:
                canvas.delete(apercu_zone_id)
            if ligne_temporaire_id is not None:
                canvas.delete(ligne_temporaire_id)
            zone_ids.clear()
            zone_images.clear()
            apercu_zone_id = None
            ligne_temporaire_id = None

            for zone in zones:
                if zone.get("type") != "remplissage":
                    continue
                infos = _infos_metier(zone)
                metier = zone.get("metier")
                if metier == "fissures":
                    continue
                if metier == "broches":
                    remplissage_id = canvas.create_polygon(
                        *_polygone_canvas(zone["points"]),
                        fill=zone.get("couleur") or infos.get("couleur", "black"),
                        outline="",
                    )
                else:
                    remplissage_id = _dessiner_remplissage_rgba(
                        zone["points"],
                        zone.get("couleur") or infos.get("couleur", "black"),
                        int(infos.get("alpha", zone.get("alpha", 80))),
                    )
                if remplissage_id is not None:
                    zone_ids.append(remplissage_id)

            for zone in zones:
                if zone.get("type") == "crayon":
                    infos = _infos_metier(zone)
                    if zone.get("metier") != "finition":
                        item_id = canvas.create_line(
                            *_coords_ligne(zone["points"]),
                            fill=zone.get("couleur") or infos.get("couleur", "black"),
                            width=infos.get("width", 3),
                            smooth=False,
                        )
                        zone["ids"] = [item_id]
                        zone_ids.append(item_id)
                    textes = _textes_zone(zone)
                    if textes:
                        x, y = _centre_points(zone["points"])
                        facteur = zoom.get()
                        for annotation in textes:
                            zone_ids.append(
                                canvas.create_text(
                                    (x + annotation.get("dx", 0)) * facteur,
                                    (y + annotation.get("dy", 0)) * facteur,
                                    text=annotation["texte"],
                                    fill="black",
                                    font=("Arial", 20, "bold"),
                                )
                            )
                elif zone.get("type") == "surligneur":
                    zone_ids.append(
                        canvas.create_line(
                            *_coords_ligne(zone["points"]),
                            fill=zone["couleur"],
                            width=35,
                            smooth=False,
                            capstyle="round",
                            joinstyle="round",
                        )
                    )
                elif zone.get("type") == "pierre_auto":
                    zone_ids.append(
                        canvas.create_polygon(
                            *_polygone_canvas(zone["points"]),
                            fill="#F2F2F2",
                            outline="black",
                            width=3,
                        )
                    )
                elif zone.get("type") == "profondeur":
                    zone_ids.append(
                        canvas.create_line(
                            *_coords_ligne(zone["points"]),
                            fill="black",
                            width=2,
                            dash=(4, 2),
                        )
                    )
                elif zone.get("type") == "remplissage":
                    continue

            redessiner_numeros()
            redessiner_legende()

        def redessiner_numeros() -> None:
            facteur = zoom.get()
            rayon = 22
            taille_texte = 16

            for numero in numeros:
                x = numero["x"] * facteur
                y = numero["y"] * facteur
                prefixe = str(numero["numero"])[:2].upper()
                remplissage = numero.get("couleur") or {"PH": "white", "PL": "#BBDEFB", "DS": "#FFE0B2"}.get(prefixe, "white")
                zone_ids.append(
                    canvas.create_oval(
                        x - rayon,
                        y - rayon,
                        x + rayon,
                        y + rayon,
                        outline="black",
                        width=2,
                        fill=remplissage,
                    )
                )
                zone_ids.append(
                    canvas.create_text(
                        x,
                        y,
                        text=str(numero["numero"]),
                        fill="black",
                        font=("Arial", taille_texte, "bold"),
                    )
                )

        def sauvegarder_numeros() -> None:
            ecrire_json(
                chemin_numeros,
                {
                    "image": image_path.name,
                    "numeros": numeros,
                },
            )

        def sauvegarder_zones() -> None:
            zones_json = []
            for zone in zones:
                zone_json = {cle: valeur for cle, valeur in zone.items() if cle != "ids"}
                zones_json.append(zone_json)
            ecrire_json(
                chemin_zones,
                {
                    "image": image_path.name,
                    "zones": zones_json,
                },
            )

        def afficher_image() -> None:
            nonlocal image_id
            facteur = zoom.get()
            largeur = max(1, int(image_originale.width * facteur))
            hauteur = max(1, int(image_originale.height * facteur))
            image_zoom = image_plan_affichee.resize((largeur, hauteur), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(image_zoom)
            canvas.image = photo

            if image_id is None:
                image_id = canvas.create_image(0, 0, anchor="nw", image=photo)
            else:
                canvas.itemconfigure(image_id, image=photo)

            canvas.configure(scrollregion=(0, 0, largeur, hauteur))
            redessiner_zones()

        def zoom_plus() -> None:
            zoom.set(min(zoom.get() * 1.15, 8.0))
            afficher_image()

        def zoom_moins() -> None:
            zoom.set(max(zoom.get() / 1.15, 0.1))
            afficher_image()

        def zoom_100() -> None:
            zoom.set(1.0)
            afficher_image()

        def choisir_couleur(metier: str) -> None:
            nonlocal points_crayon, apercu_zone_id, ligne_temporaire_id, debut_zone
            infos = couleurs_zones[metier]
            metier_zone.set(metier)
            couleur_zone.set(infos.get("couleur") or "black")
            mode_dessin.set("crayon")
            type_numero.set("")
            numero_actif.set("")
            points_crayon = []
            debut_zone = None
            if apercu_zone_id is not None:
                canvas.delete(apercu_zone_id)
                apercu_zone_id = None
            if ligne_temporaire_id is not None:
                canvas.delete(ligne_temporaire_id)
                ligne_temporaire_id = None

        def choisir_annotation_zone(texte: str) -> None:
            annotation_zone.set(texte)
            if dernier_contour_crayon is not None and dernier_contour_crayon.get("metier") != "fissures":
                if texte:
                    annotations = dernier_contour_crayon.setdefault("annotations", [])
                    if not annotations or annotations[-1].get("texte") != texte:
                        annotations.append({"texte": texte, "dx": 0, "dy": 0})
                else:
                    if "annotation" in dernier_contour_crayon:
                        del dernier_contour_crayon["annotation"]
                    dernier_contour_crayon["annotations"] = []
                sauvegarder_zones()
                redessiner_zones()

        def deplacer_dernier_texte_zone(dx: int, dy: int) -> None:
            if dernier_contour_crayon is None or dernier_contour_crayon.get("metier") == "fissures":
                return
            annotations = dernier_contour_crayon.setdefault("annotations", [])
            if not annotations and dernier_contour_crayon.get("annotation"):
                annotations.append({"texte": dernier_contour_crayon["annotation"], "dx": 0, "dy": 0})
                del dernier_contour_crayon["annotation"]
            if not annotations:
                return
            annotations[-1]["dx"] = annotations[-1].get("dx", 0) + dx
            annotations[-1]["dy"] = annotations[-1].get("dy", 0) + dy
            sauvegarder_zones()
            redessiner_zones()

        def effacer_derniere_zone() -> None:
            nonlocal dernier_contour_crayon
            if zones:
                zone_supprimee = zones.pop()
                if zone_supprimee is dernier_contour_crayon:
                    dernier_contour_crayon = None
                sauvegarder_zones()
                redessiner_zones()

        def finaliser_contour_crayon(points: list) -> None:
            nonlocal dernier_contour_crayon, points_crayon, apercu_zone_id, ligne_temporaire_id, debut_zone
            metier = metier_zone.get()
            if metier in ("fissures", "broches"):
                if len(points) < 2:
                    return
                points_enregistres = points[:]
            elif len(points) < 3:
                return
            else:
                points_enregistres = points[:] if points[-1] == points[0] else points[:] + [points[0]]
            if apercu_zone_id is not None:
                canvas.delete(apercu_zone_id)
                apercu_zone_id = None
            if ligne_temporaire_id is not None:
                canvas.delete(ligne_temporaire_id)
                ligne_temporaire_id = None
            dernier_contour_crayon = {
                "type": "crayon",
                "ids": [],
                "points": points_enregistres,
                "couleur": couleur_zone.get(),
                "metier": metier,
            }
            if annotation_zone.get() and metier != "fissures":
                dernier_contour_crayon["annotations"] = [{"texte": annotation_zone.get(), "dx": 0, "dy": 0}]
            zones.append(dernier_contour_crayon)
            points_crayon = []
            debut_zone = None
            mode_dessin.set("")
            sauvegarder_zones()
            redessiner_zones()

        def fermer_derniere_forme_crayon() -> None:
            nonlocal dernier_contour_crayon, points_crayon, apercu_zone_id, ligne_temporaire_id, debut_zone
            if metier_zone.get() == "fissures" and len(points_crayon) >= 2:
                finaliser_contour_crayon(points_crayon)
                return
            if len(points_crayon) >= 3:
                finaliser_contour_crayon(points_crayon)
                return

            if dernier_contour_crayon is not None and dernier_contour_crayon.get("metier") != "fissures":
                points = dernier_contour_crayon.get("points", [])
                if len(points) >= 3:
                    if points[-1] != points[0]:
                        dernier_contour_crayon["points"] = points[:] + [points[0]]
                    points_crayon = []
                    debut_zone = None
                    if apercu_zone_id is not None:
                        canvas.delete(apercu_zone_id)
                        apercu_zone_id = None
                    if ligne_temporaire_id is not None:
                        canvas.delete(ligne_temporaire_id)
                        ligne_temporaire_id = None
                    mode_dessin.set("")
                    sauvegarder_zones()
                    redessiner_zones()
                    return

            for zone in reversed(zones):
                points = zone.get("points", [])
                if zone.get("type") == "crayon" and zone.get("metier") != "fissures" and len(points) >= 3:
                    dernier_contour_crayon = zone
                    if points[-1] != points[0]:
                        zone["points"] = points[:] + [points[0]]
                    points_crayon = []
                    debut_zone = None
                    if apercu_zone_id is not None:
                        canvas.delete(apercu_zone_id)
                        apercu_zone_id = None
                    if ligne_temporaire_id is not None:
                        canvas.delete(ligne_temporaire_id)
                        ligne_temporaire_id = None
                    mode_dessin.set("")
                    sauvegarder_zones()
                    redessiner_zones()
                    return
            messagebox.showerror("Fermer la forme", "Aucun contour crayon à fermer.")

        def creer_bloc_3d_depuis_dernier_crayon() -> None:
            dernier_crayon = None
            for zone in reversed(zones):
                if zone.get("type") == "crayon" and len(zone.get("points", [])) >= 2:
                    dernier_crayon = zone
                    break

            if dernier_crayon is None:
                messagebox.showerror("Bloc 3D", "Dessinez d'abord le contour de la pierre au crayon.")
                return

            zones.append(
                {
                    "type": "pierre_auto",
                    "points": dernier_crayon["points"][:],
                }
            )
            sauvegarder_zones()
            redessiner_zones()

        def creer_bloc_3d_depuis_photo() -> None:
            proposer_forme_pierre_depuis_photo()

        def proposer_forme_pierre_depuis_photo() -> None:
            mode_dessin.set("pierre_auto_selection")
            messagebox.showinfo("Bloc 3D", "Cliquez sur une pierre dans la photo.")

        self._creer_bloc_3d_depuis_dernier_crayon = creer_bloc_3d_depuis_dernier_crayon
        self._creer_bloc_3d_depuis_photo = creer_bloc_3d_depuis_photo
        self._proposer_forme_pierre_depuis_photo = proposer_forme_pierre_depuis_photo
        fenetre.protocol("WM_DELETE_WINDOW", fermer_fenetre)

        def activer_crayon() -> None:
            nonlocal points_crayon, apercu_zone_id, ligne_temporaire_id, debut_zone
            if mode_dessin.get() == "crayon":
                mode_dessin.set("")
                points_crayon = []
                debut_zone = None
                if apercu_zone_id is not None:
                    canvas.delete(apercu_zone_id)
                    apercu_zone_id = None
                if ligne_temporaire_id is not None:
                    canvas.delete(ligne_temporaire_id)
                    ligne_temporaire_id = None
                return
            mode_dessin.set("crayon")

        def activer_numero() -> None:
            if mode_dessin.get() == "numero":
                mode_dessin.set("")
                type_numero.set("")
                numero_actif.set("")
                return
            choix = simpledialog.askstring("Numéro", "Type d'élément (PH / PL / DS) :", parent=fenetre)
            if not choix:
                return
            choix = choix.strip().upper()
            if choix not in ("PH", "PL", "DS"):
                messagebox.showerror("Numéro", "Type invalide. Utilisez PH, PL ou DS.", parent=fenetre)
                return
            type_numero.set(choix)
            numero_actif.set("")
            mode_dessin.set("numero")

        def activer_profondeur() -> None:
            mode_dessin.set("profondeur" if mode_dessin.get() != "profondeur" else "")

        def activer_remplir() -> None:
            mode_dessin.set("remplir" if mode_dessin.get() != "remplir" else "")
            type_numero.set("")
            numero_actif.set("")

        def remplir_zone(event) -> None:
            x, y = _coords_image(event)
            contour = _trouver_contour_crayon(x, y)
            if contour is None:
                messagebox.showerror("Remplir", "Cliquez à l'intérieur d'un contour fermé dessiné au crayon.")
                return
            zones.append(
                {
                    "type": "remplissage",
                    "points": contour["points"][:],
                    "couleur": contour.get("couleur", couleur_zone.get()),
                    "metier": contour.get("metier", metier_zone.get()),
                }
            )
            sauvegarder_zones()
            redessiner_zones()

        def placer_numero(event) -> None:
            x, y = _coords_image(event)
            code = type_numero.get()
            if code not in compteurs_image:
                return
            compteurs_image[code] += 1
            numero = f"{code}{compteurs_image[code]:02d}"
            couleur = {"PH": "white", "PL": "#BBDEFB", "DS": "#FFE0B2"}.get(code, "white")
            numeros.append(
                {
                    "x": x,
                    "y": y,
                    "numero": numero,
                    "couleur": couleur,
                }
            )
            sauvegarder_numeros()
            redessiner_zones()

        def arreter_numero(_event=None) -> str:
            if mode_dessin.get() == "numero":
                mode_dessin.set("")
                type_numero.set("")
                numero_actif.set("")
                return "break"
            return ""

        def debuter_zone(event) -> None:
            nonlocal debut_zone, points_crayon, apercu_zone_id, ligne_temporaire_id, dernier_contour_crayon
            if mode_dessin.get() == "numero":
                placer_numero(event)
                return
            if mode_dessin.get() == "remplir":
                remplir_zone(event)
                return
            if mode_dessin.get() == "pierre_auto_selection":
                x, y = _coords_image(event)
                _ajouter_forme_pierre_depuis_point(x, y)
                mode_dessin.set("")
                return

            if mode_dessin.get() == "crayon":
                point = _coords_image(event)
                if ligne_temporaire_id is not None:
                    canvas.delete(ligne_temporaire_id)
                    ligne_temporaire_id = None
                if not points_crayon:
                    points_crayon = [point]
                    debut_zone = point
                    return
                distance_min_image = distance_min_point_polygone / max(zoom.get(), 0.1)
                if math.hypot(point[0] - points_crayon[-1][0], point[1] - points_crayon[-1][1]) < distance_min_image:
                    return
                if point != points_crayon[-1]:
                    points_crayon.append(point)
                if len(points_crayon) >= 2:
                    infos = couleurs_zones.get(metier_zone.get(), {})
                    if apercu_zone_id is None:
                        apercu_zone_id = canvas.create_line(
                            *_coords_ligne(points_crayon),
                            fill=couleur_zone.get(),
                            width=infos.get("width", 3),
                            smooth=False,
                        )
                    else:
                        canvas.coords(apercu_zone_id, *_coords_ligne(points_crayon))
                return

            debut_zone = _coords_image(event)
            if apercu_zone_id is not None:
                canvas.delete(apercu_zone_id)

            if mode_dessin.get() == "profondeur":
                facteur = zoom.get()
                x, y = debut_zone
                apercu_zone_id = canvas.create_line(
                    x * facteur,
                    y * facteur,
                    x * facteur,
                    y * facteur,
                    fill="black",
                    width=2,
                    dash=(4, 2),
                )
                return

            if mode_dessin.get() == "surligneur":
                points_crayon = [debut_zone, debut_zone]
                apercu_zone_id = canvas.create_line(
                    *_coords_ligne(points_crayon),
                    fill=couleur_zone.get(),
                    width=35,
                    smooth=False,
                    capstyle="round",
                    joinstyle="round",
                )
                return

            debut_zone = None

        def deplacer_zone(event) -> None:
            nonlocal ligne_temporaire_id
            if mode_dessin.get() == "crayon":
                if event.state & 0x100 and points_crayon:
                    dernier_point = points_crayon[-1]
                    point_souris = _coords_image(event)
                    distance_min_image = distance_min_apercu_polygone / max(zoom.get(), 0.1)
                    if math.hypot(point_souris[0] - dernier_point[0], point_souris[1] - dernier_point[1]) < distance_min_image:
                        return
                    infos = couleurs_zones.get(metier_zone.get(), {})
                    if ligne_temporaire_id is None:
                        ligne_temporaire_id = canvas.create_line(
                            *_coords_ligne([dernier_point, point_souris]),
                            fill=couleur_zone.get(),
                            width=infos.get("width", 3),
                            smooth=False,
                        )
                    else:
                        canvas.coords(ligne_temporaire_id, *_coords_ligne([dernier_point, point_souris]))
                    return
                if ligne_temporaire_id is not None:
                    canvas.delete(ligne_temporaire_id)
                    ligne_temporaire_id = None
                return

            if debut_zone is None or apercu_zone_id is None:
                return

            if mode_dessin.get() == "surligneur":
                points_crayon.append(_coords_image(event))
                if len(points_crayon) >= 2:
                    canvas.coords(apercu_zone_id, *_coords_ligne(points_crayon))
                return

            if mode_dessin.get() == "profondeur":
                x1, y1 = debut_zone
                x2, y2 = _coords_image(event)
                facteur = zoom.get()
                canvas.coords(
                    apercu_zone_id,
                    x1 * facteur,
                    y1 * facteur,
                    x2 * facteur,
                    y2 * facteur,
                )
                return

            return

        def valider_zone(event) -> None:
            nonlocal debut_zone, points_crayon, apercu_zone_id, ligne_temporaire_id, dernier_contour_crayon
            if debut_zone is None:
                return

            if mode_dessin.get() == "crayon":
                if metier_zone.get() in ("broches", "fissures") and points_crayon:
                    point = _coords_image(event)
                    distance_min_image = distance_min_point_polygone / max(zoom.get(), 0.1)
                    if point != points_crayon[-1] and math.hypot(point[0] - points_crayon[-1][0], point[1] - points_crayon[-1][1]) >= distance_min_image:
                        points_crayon.append(point)
                    if ligne_temporaire_id is not None:
                        canvas.delete(ligne_temporaire_id)
                        ligne_temporaire_id = None
                    if len(points_crayon) >= 2:
                        finaliser_contour_crayon(points_crayon)
                    return
                if ligne_temporaire_id is not None:
                    canvas.delete(ligne_temporaire_id)
                    ligne_temporaire_id = None
                return

            if mode_dessin.get() == "surligneur":
                points_crayon.append(_coords_image(event))
                if apercu_zone_id is not None:
                    canvas.delete(apercu_zone_id)
                    apercu_zone_id = None

                if len(points_crayon) >= 2:
                    zones.append(
                        {
                            "type": "surligneur",
                            "points": points_crayon[:],
                            "couleur": couleur_zone.get(),
                            "metier": metier_zone.get(),
                        }
                    )
                    sauvegarder_zones()
                    redessiner_zones()

                debut_zone = None
                points_crayon = []
                return

            if mode_dessin.get() == "profondeur":
                x1, y1 = debut_zone
                x2, y2 = _coords_image(event)
                if apercu_zone_id is not None:
                    canvas.delete(apercu_zone_id)
                    apercu_zone_id = None

                zones.append(
                    {
                        "type": "profondeur",
                        "points": [(x1, y1), (x2, y2)],
                    }
                )
                sauvegarder_zones()
                redessiner_zones()
                debut_zone = None
                return

            if apercu_zone_id is not None:
                canvas.delete(apercu_zone_id)
                apercu_zone_id = None

            debut_zone = None

        bouton_metier = ttk.Menubutton(bloc_types, text="Type zone")
        menu_metier = tk.Menu(bouton_metier, tearoff=False)
        for metier, infos in couleurs_zones.items():
            menu_metier.add_command(
                label=infos["label"],
                command=lambda valeur=metier: choisir_couleur(valeur),
            )
        bouton_metier.configure(menu=menu_metier)
        bouton_metier.grid(row=0, column=0, padx=(0, 6), pady=(0, 6), sticky="ew")
        bouton_annotation = ttk.Menubutton(bloc_types, text="Texte zone")
        menu_annotation = tk.Menu(bouton_annotation, tearoff=False)
        for annotation in annotations_zone:
            menu_annotation.add_command(
                label=annotation,
                command=lambda valeur=annotation: choisir_annotation_zone(valeur),
            )
        menu_annotation.add_separator()
        menu_annotation.add_command(label="Sans texte", command=lambda: choisir_annotation_zone(""))
        bouton_annotation.configure(menu=menu_annotation)
        bouton_annotation.grid(row=0, column=1, padx=(0, 6), pady=(0, 6), sticky="ew")
        ttk.Button(bloc_types, text="Texte gauche", command=lambda: deplacer_dernier_texte_zone(-20, 0)).grid(
            row=0, column=2, padx=(0, 6), pady=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_types, text="Texte droite", command=lambda: deplacer_dernier_texte_zone(20, 0)).grid(
            row=1, column=2, padx=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_types, text="Texte haut", command=lambda: deplacer_dernier_texte_zone(0, -20)).grid(
            row=1, column=0, padx=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_types, text="Texte bas", command=lambda: deplacer_dernier_texte_zone(0, 20)).grid(
            row=1, column=1, padx=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_dessin, text="✏️ Crayon", command=activer_crayon).grid(
            row=0, column=0, padx=(0, 6), pady=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_dessin, text="Fermer la forme", command=fermer_derniere_forme_crayon).grid(
            row=0, column=1, pady=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_dessin, text="📏 Profondeur", command=activer_profondeur).grid(
            row=1, column=0, padx=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_dessin, text="🪣 Remplir", command=activer_remplir).grid(
            row=1, column=1, sticky="ew"
        )
        ttk.Button(bloc_actions, text="🔢 Numéro", command=activer_numero).grid(
            row=0, column=0, padx=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_actions, text="Effacer dernière zone", command=effacer_derniere_zone).grid(
            row=0, column=1, sticky="ew"
        )
        ttk.Button(bloc_vue, text="Zoom +", command=zoom_plus).grid(row=0, column=0, padx=(0, 6), sticky="ew")
        ttk.Button(bloc_vue, text="Zoom -", command=zoom_moins).grid(row=0, column=1, padx=(0, 6), sticky="ew")
        ttk.Button(bloc_vue, text="100%", command=zoom_100).grid(row=0, column=2, sticky="ew")

        canvas.bind("<ButtonPress-1>", debuter_zone)
        canvas.bind("<Motion>", deplacer_zone)
        canvas.bind("<B1-Motion>", deplacer_zone)
        canvas.bind("<ButtonRelease-1>", valider_zone)
        canvas.bind("<Button-3>", arreter_numero)
        fenetre.bind("<Escape>", arreter_numero)

        afficher_image()

    def _ajouter_bloc(self, parent, titre: str, boutons: tuple) -> None:
        couleur_titre = "#C62828" if titre == "AIDE" else "#0052cc"
        taille_titre = 14 if titre == "GESTION" else 15
        marge_titre = (0, 2) if titre == "GESTION" else (2, 4)

        ttk.Separator(parent, orient="horizontal").pack(fill="x", pady=10)
        tk.Label(
            parent,
            text=titre,
            fg=couleur_titre,
            bg="#f0f0f0",
            font=("Helvetica", taille_titre, "bold"),
        ).pack(anchor="w", pady=marge_titre)
        ttk.Separator(parent, orient="horizontal").pack(fill="x", pady=(0, 8))

        for texte, commande in boutons:
            ttk.Button(
                parent,
                text=texte,
                command=commande,
                style="BoutonBloc.TButton",
            ).pack(fill="x", pady=3)

    def _build_ui(self) -> None:
        self.configure(bg="#f0f0f0")

        root = ttk.Frame(self, padding=18, style="Fond.TFrame")
        root.pack(fill="both", expand=True)

        style = ttk.Style()
        style.configure("Fond.TFrame", background="#f0f0f0")
        style.configure(
            "TitreBloc.TLabel",
            background="#f0f0f0",
            font=("Helvetica", 13, "bold"),
            foreground="#0052cc",
        )
        style.configure(
            "BoutonBloc.TButton",
            background="#ffffff",
            padding=(8, 4),
        )

        title = ttk.Label(
            root,
            text=APP_NAME,
            font=("Helvetica", 22, "bold"),
            background="#f0f0f0",
        )
        title.pack(anchor="w")

        self.lbl_path = ttk.Label(
            root,
            text="Emplacement: Chantiers",
            background="#f0f0f0",
        )
        self.lbl_path.pack(fill="x", pady=(4, 8))

        cols = ("Chantier", "Client", "État", "Avancement", "Début", "Fin prévue")

        zone = ttk.Frame(root, style="Fond.TFrame")
        zone.pack(fill="both", expand=True)

        zone.columnconfigure(0, weight=0)
        zone.columnconfigure(1, weight=1)
        zone.columnconfigure(2, weight=0)
        zone.rowconfigure(0, weight=1)

        frame_gauche = ttk.Frame(zone, style="Fond.TFrame")
        frame_gauche.grid(row=0, column=0, sticky="ns", padx=(0, 12))

        frame_centre = ttk.Frame(zone, style="Fond.TFrame")
        frame_centre.grid(row=0, column=1, sticky="nsew")

        frame_droite = ttk.Frame(zone, style="Fond.TFrame")
        frame_droite.grid(row=0, column=2, sticky="ns", padx=(12, 0))

        self.tree = ttk.Treeview(frame_centre, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=c)
            if c == "Chantier":
                self.tree.column(c, width=260, anchor="w")
            elif c == "Client":
                self.tree.column(c, width=180, anchor="w")
            elif c == "État":
                self.tree.column(c, width=120, anchor="w")
            elif c == "Avancement":
                self.tree.column(c, width=110, anchor="e")
            else:
                self.tree.column(c, width=120, anchor="w")

        self.tree.pack(fill="both", expand=True)

        # -------------------------
        # GAUCHE
        # -------------------------

        self._ajouter_bloc(
            frame_gauche,
            "AIDE",
            (
                ("🛠️ Aide / Dépannage", self.ouvrir_aide),
            ),
        )

        self._ajouter_bloc(
            frame_gauche,
            "GESTION",
            (
                ("📄 Ouvrir dans le logiciel", self.ouvrir_chantier),
                ("➕ Nouveau chantier", self.nouveau_chantier),
                ("✏️ Modifier", self.modifier_chantier),
                ("🗑️ Supprimer", self.supprimer_chantier),
                ("🔄 Rafraîchir", self.refresh_liste),
            ),
        )

        self._ajouter_bloc(
            frame_gauche,
            "DOCUMENTS",
            (
                ("📁 Ce chantier", self.dossier_du_chantier),
                ("🔎 Dossier administratif", self.dossier_administratif),
                (
                    "📄 Cahier des charges administratif",
                    self.cahier_administratif,
                ),
                (
                    "🛠️ Cahier des charges technique",
                    self.cahier_technique,
                ),
                ("📐 Postes / Métré", self.postes_metre),
            ),
        )

        # -------------------------
        # DROITE
        # -------------------------

        self._ajouter_bloc(
            frame_droite,
            "CALCULS",
            (
                ("🔎 Coût de la sécurité", self.cout_securite),
                ("📐 Formule de révision", self.formule_revision),
                ("💰 Prix de revient", self.prix_revient),
                ("🔍 Vérifier PR", self.verifier_pr),
                ("⚙️ Calcul / Reca", self.calcul_reca),
            ),
        )

        self._ajouter_bloc(
            frame_droite,
            "ÉTAT D’AVANCEMENT",
            (
                ("📊 État d’avancement", self.etat_avancement),
                ("📊 Calcul état", self.calcul_etat_avancement),
                ("♻️ Clôturer état", self.mise_a_zero_etat),
            ),
        )

        self._ajouter_bloc(
            frame_droite,
            "ÉTAT SANITAIRE",
            (
                ("📥 Importer photo", self.importer_photos_sanitaire),
                ("🖼️ Photo / Plan", self.generer_plan_depuis_photo),
                ("🔢 Numéroter", self._action("Numéroter")),
                ("✏️ Annoter", self.dessiner_bloc_3D),
                ("🧱 Bloc 3D", self.creer_bloc_3d_depuis_crayon),
                ("⚠️ État", self._action("État sanitaire")),
                ("💾 Sauver", self._action("Sauver état sanitaire")),
            ),
        )

        self._ajouter_bloc(
            frame_droite,
            "PILOTAGE",
            (
                ("🧭 Pilotage", self.pilotage_chantier),
                ("📊 Pilotage délai", self.pilotage_delai),
                ("⏱️ Rendements", self.rendements_chantier),
            ),
        )

    def ouvrir_aide_mode_emploi(self) -> None:
            self.ouvrir_aide()

    def calcul_etat_avancement(self):
            chemin = next(
                Path(
                    dossier_chantiers() / self.tree.item(self.tree.selection()[0])["values"][0]
                ).glob("Etat_avancement*.xlsm")
            ).as_posix()

            feuille = "Bordereau"

            wb = load_workbook(chemin, keep_vba=True)
            ws = wb[feuille]

            def normaliser_libelle(valeur):
                texte = str(valeur or "").strip().lower()
                texte = texte.replace("é", "e").replace("è", "e").replace("ê", "e").replace("ë", "e")
                texte = texte.replace("à", "a").replace("â", "a").replace("ä", "a")
                texte = texte.replace("ù", "u").replace("û", "u").replace("ü", "u")
                texte = texte.replace("î", "i").replace("ï", "i")
                texte = texte.replace("ô", "o").replace("ö", "o")
                texte = texte.replace("ç", "c")
                texte = texte.replace("\n", " ")
                texte = re.sub(r"\s+", " ", texte)
                return texte

            def trouver_colonne_bordereau(alias):
                alias_normalises = {normaliser_libelle(a) for a in alias}
                max_ligne_entete = min(15, ws.max_row)
                for ligne in range(1, max_ligne_entete + 1):
                    for col in range(1, ws.max_column + 1):
                        libelle = normaliser_libelle(ws.cell(ligne, col).value)
                        if libelle in alias_normalises or any(a in libelle for a in alias_normalises):
                            return ws.cell(ligne, col).column_letter
                return None

            col_quantite = trouver_colonne_bordereau({"quantite", "qte", "qte.", "qte :", "qte/", "qté"})
            col_prix_unitaire = trouver_colonne_bordereau({"prix unitaire", "pu", "p.u.", "prix unit"})

            if not col_quantite or not col_prix_unitaire:
                erreurs = []
                if not col_quantite:
                    erreurs.append("colonne quantité introuvable (attendu : quantité, quantite, qté, qte)")
                if not col_prix_unitaire:
                    erreurs.append("colonne prix unitaire introuvable (attendu : prix unitaire, pu, p.u., prix unit)")
                wb.close()
                messagebox.showerror("Calcul état", "Impossible de recalculer la feuille Bordereau.\n" + "\n".join(erreurs))
                return

            def nombre(valeur):
                if valeur in (None, "", "-", "—"):
                    return 0
                try:
                    return float(str(valeur).replace("€", "").replace(" ", "").replace(",", "."))
                except:
                    return 0

            def ligne_bordereau_valide(ligne):
                c = ws[f"C{ligne}"].value
                j = ws[f"{col_quantite}{ligne}"].value
                l = ws[f"{col_prix_unitaire}{ligne}"].value
                p = ws[f"P{ligne}"].value
                q = ws[f"Q{ligne}"].value

                return any(v not in (None, "", "-", "—") for v in [c, j, l, p, q])

            def derniere_ligne_bordereau():
                derniere = 24
                lignes_vides = 0

                for ligne in range(24, ws.max_row + 1):
                    if ligne_bordereau_valide(ligne):
                        derniere = ligne
                        lignes_vides = 0
                    else:
                        lignes_vides += 1

                        # dès qu'on a plusieurs lignes vides d'affilée,
                        # on considère que le bordereau est terminé
                        if lignes_vides >= 5:
                            break

                return derniere

            fin = derniere_ligne_bordereau()

            for ligne in range(24, fin + 1):
                if not ligne_bordereau_valide(ligne):
                    continue

                j = nombre(ws[f"{col_quantite}{ligne}"].value)
                l = nombre(ws[f"{col_prix_unitaire}{ligne}"].value)
                p = nombre(ws[f"P{ligne}"].value)
                q = nombre(ws[f"Q{ligne}"].value)

                r = p + q
                s = 0 if j == 0 else r / j
                t = r * l
                u = q
                v = l
                w = u * v

                ws[f"R{ligne}"] = r
                ws[f"S{ligne}"] = s
                ws[f"T{ligne}"] = t
                ws[f"U{ligne}"] = u
                ws[f"V{ligne}"] = v
                ws[f"W{ligne}"] = w

        

            wb.save(chemin)
            print("Etat recalculé")

    def mise_a_zero_etat(self):
            chemin = next(
                Path(
                    dossier_chantiers() / self.tree.item(self.tree.selection()[0])["values"][0]
                ).glob("Etat_avancement*.xlsm")
            ).as_posix()

            feuille = "Bordereau"

            wb = load_workbook(chemin, keep_vba=True)
            ws = wb[feuille]

            ligne = 24

            while ligne <= ws.max_row:
                ws[f"P{ligne}"] = ws[f"R{ligne}"].value
                ws[f"Q{ligne}"] = 0
                ligne += 1

            wb.save(chemin)
            self.calcul_etat_avancement()
            print("Clôture état effectuée")

    def verifier_pr(self):
            p = self._chemin_chantier_selectionne()
            if not p:
                messagebox.showwarning("PR", "Sélectionne un chantier dans la liste.")
                return

            dossier_chantier = self._dossier_chantier_selectionne()
            chemin = dossier_chantier / "data" / "prix_de_revient.xlsx"

            import os
            from datetime import datetime

            if not chemin.exists():
                messagebox.showwarning(
                    "Vérifier PR",
                    "Le fichier prix_de_revient.xlsx est introuvable."
                )
                return

            timestamp = os.path.getmtime(chemin)
            date_modif = datetime.fromtimestamp(timestamp).strftime("%d/%m/%Y %H:%M:%S")

            messagebox.showinfo(
                "Date du PR",
                f"Dernier enregistrement du PR :\n{date_modif}\n\n"
                "⚠️ Si tu viens de modifier le PR :\n"
                "➡️ fais CMD + S dans Excel\n"
                "➡️ puis clique sur Vérifier PR"
            )
        
            wb = load_workbook(chemin, data_only=True)
            ws = wb["Chiffrage"]

            def nombre(v):
                if v in (None, "", "-", "—"):
                    return 0
                try:
                    return float(str(v).replace("€", "").replace(" ", "").replace(",", "."))
                except:
                    return 0

            erreurs = []

            # MATIÈRE
            for ligne in range(3, 13):
                i = nombre(ws[f"I{ligne}"].value)
                j = nombre(ws[f"J{ligne}"].value)
                h = nombre(ws[f"H{ligne}"].value)

                attendu_k = i * (1 + j)
                attendu_l = h * attendu_k

                k = nombre(ws[f"K{ligne}"].value)
                l = nombre(ws[f"L{ligne}"].value)

                if abs(k - attendu_k) > 0.01:
                    erreurs.append(f"Ligne {ligne} PU corrigé faux")

                if abs(l - attendu_l) > 0.01:
                    erreurs.append(f"Ligne {ligne} Total matière faux")

            # MAIN-D’ŒUVRE
            for ligne in range(16, 26):
                c = nombre(ws[f"C{ligne}"].value)
                h = nombre(ws[f"H{ligne}"].value)
                j = nombre(ws[f"J{ligne}"].value)

                attendu_i = c * h
                attendu_k = attendu_i * j

                i = nombre(ws[f"I{ligne}"].value)
                k = nombre(ws[f"K{ligne}"].value)

                if abs(i - attendu_i) > 0.01:
                    erreurs.append(f"Ligne {ligne} Heures fausses")

                if abs(k - attendu_k) > 0.01:
                    erreurs.append(f"Ligne {ligne} Coût MO faux")

            if erreurs:
                messagebox.showwarning("PR", "\n".join(erreurs))
            else:
                messagebox.showinfo("PR", "✔ Tous les calculs sont corrects")

            # 🔒 Sécurisation automatique du PR
            wb = load_workbook(chemin)

            def est_cellule_gris_clair(cell):
                fill = cell.fill
                if fill is None or fill.fill_type != "solid":
                    return False

                couleurs_gris_clair = {
                    "FFD9D9D9", "00D9D9D9",
                    "FFDDDDDD", "00DDDDDD",
                    "FFEDEDED", "00EDEDED",
                    "FFF2F2F2", "00F2F2F2",
                    "FFF3F3F3", "00F3F3F3",
                }

                for couleur in (fill.fgColor, fill.start_color):
                    if getattr(couleur, "type", None) == "rgb":
                        rgb = (getattr(couleur, "rgb", None) or "").upper()
                        if rgb in couleurs_gris_clair:
                            return True
                return False

            for ws in wb.worksheets:
                for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                    for cell in row:
                        if cell.__class__.__name__ == "MergedCell":
                            continue

                        est_formule = (
                            cell.value is not None
                            and isinstance(cell.value, str)
                            and cell.value.startswith("=")
                        )
                        est_gris_clair = est_cellule_gris_clair(cell)

                        cell.protection = cell.protection.copy(
                            locked=not est_gris_clair or est_formule
                        )

                ws.protection.sheet = True
                ws.protection.password = "1234"

            wb.save(chemin)

    def pilotage_chantier(self):
            import os
            import subprocess
            import tempfile
            from datetime import datetime
            import matplotlib.pyplot as plt
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
            from reportlab.lib import colors
            from reportlab.lib.units import mm
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import ParagraphStyle
            from reportlab.lib.enums import TA_RIGHT, TA_CENTER

            chemin = next(
                Path(
                    dossier_chantiers() / self.tree.item(self.tree.selection()[0])["values"][0]
                ).glob("Etat_avancement*.xlsm")
            ).as_posix()

            wb = load_workbook(chemin, data_only=True)
            ws = wb["Bordereau"]
        

            def nombre(val):
                if val in (None, "", "-", "—"):
                    return 0
                try:
                    return float(str(val).replace("€", "").replace(" ", "").replace(",", "."))
                except:
                    return 0

            def texte(val):
                return str(val or "").strip().lower()

            def trouver_ligne_libelle(mots):
                for row in range(ws.max_row, 1, -1):
                    for col in range(1, ws.max_column + 1):
                        val = texte(ws.cell(row=row, column=col).value)
                        if not val:
                            continue
                        if all(mot in val for mot in mots):
                            return row, col
                return None, None

            def premiere_valeur_a_droite(row, col_depart, max_ecart=3):
                if not row or not col_depart:
                    return 0

                col_fin = min(col_depart + max_ecart, ws.max_column)

                for col in range(col_depart + 1, col_fin + 1):
                    val = ws.cell(row=row, column=col).value

                    # Ignore les cellules vides ou décoratives
                    if val in (None, "", "-", "—"):
                        continue

                    # Si Excel renvoie déjà un nombre, on le prend tel quel
                    if isinstance(val, (int, float)):
                        return float(val)

                    # Sinon on passe par le parseur existant
                    num = nombre(val)
                    txt = str(val).strip()

                    # Conserve aussi un vrai zéro explicite
                    if num != 0 or txt in {"0", "0,0", "0.0", "0,00", "0.00"}:
                        return num

                return 0

            def valeur_soumission_publique(libelles):
                for libelle in libelles:
                    row, col = trouver_ligne_libelle([libelle])
                    if row and col:
                        return premiere_valeur_a_droite(row, col), row, col
                return 0, None, None

            nom_chantier = self.tree.item(self.tree.selection()[0])['values'][0]
            fichier_prive = (
                "Avenants" in wb.sheetnames
                and "Revision_global" in wb.sheetnames
                and "Révision" in wb.sheetnames
            )

            if fichier_prive:
                ws_rev = wb["Révision"]
                ws_glob = wb["Revision_global"]
                ws_avenants = wb["Avenants"]

                revision = nombre(ws_rev["F32"].value)
                revision_cumulee = nombre(ws_glob["D62"].value)

                avenants_plus = nombre(ws_avenants["D62"].value)
                avenants_moins = nombre(ws_avenants["E62"].value)

                ligne_soumission, col_soumission = trouver_ligne_libelle(["soumission", "tva"])
                ligne_mois, col_mois = trouver_ligne_libelle(["total", "mois", "tva"])
                ligne_execute, col_execute = trouver_ligne_libelle(["exécuté"])

                if not ligne_execute:
                    ligne_execute, col_execute = trouver_ligne_libelle(["execute"])

                montant_soumission = premiere_valeur_a_droite(ligne_soumission, col_soumission)
                total_mois = premiere_valeur_a_droite(ligne_mois, col_mois)
                total_realise = premiere_valeur_a_droite(ligne_execute, col_execute)
                total_marche = nombre(ws_avenants["E65"].value)
            else:
                montant_soumission, ligne_soumission, col_soumission = valeur_soumission_publique(
                    ["total soumission hors tva"]
                )
                _total_etat_cumule, _ligne_etat_cumule, _col_etat_cumule = valeur_soumission_publique(
                    ["total état cumulé hors tva", "total etat cumulé hors tva"]
                )
                total_mois, ligne_mois, col_mois = valeur_soumission_publique(
                    ["total du mois hors tva", "total du mois hors tva"]
                )
                avenants_plus, _ligne_avenants, _col_avenants = valeur_soumission_publique(
                    ["total des avenants cumulé", "total des avenants cumule"]
                )
                total_realise, ligne_execute, col_execute = valeur_soumission_publique(
                    ["total exécuté", "total execute"]
                )
                revision_cumulee, _ligne_revision, _col_revision = valeur_soumission_publique(
                    ["total des révision cumulé", "total des revision cumule"]
                )
                _montant_global, _ligne_global, _col_global = valeur_soumission_publique(
                    ["montant global à facturer", "montant global a facturer"]
                )

                revision = 0
                avenants_moins = 0
                total_marche = montant_soumission + avenants_plus - avenants_moins

            print("revision =", revision)
            print("revision_cumulee =", revision_cumulee)
            print("avenants_plus =", avenants_plus)
            print("avenants_moins =", avenants_moins)

            print("ligne_mois =", ligne_mois, "col_mois =", col_mois)
            print("total_mois =", total_mois)
       

    
            date_du_jour = datetime.now().strftime("%d/%m/%Y")
            realise_mois = total_mois
            realise_cumule = total_realise
            production_mois = realise_mois + revision
            production_cumulee = realise_cumule + revision_cumulee
            reste_a_facturer = total_marche - production_cumulee
            avancement = 0 if total_marche == 0 else (production_cumulee / total_marche) * 100

            texte_popup = f"""PILOTAGE CHANTIER

       
        Chantier : {nom_chantier}
        Date     : {date_du_jour}

        Montant soumission              : {montant_soumission:,.2f} €
        Avenants cumulés en plus        : {avenants_plus:,.2f} €
        Avenants cumulés en moins       : {avenants_moins:,.2f} €
        Marché total                    : {total_marche:,.2f} €
        Réalisé du mois                 : {realise_mois:,.2f} €
        Révision du mois                : {revision:,.2f} €
        Production du mois              : {production_mois:,.2f} €
        Réalisé cumulé                  : {realise_cumule:,.2f} €
        Révision cumulée                : {revision_cumulee:,.2f} €
        Production cumulée              : {production_cumulee:,.2f} €
        Reste à facturer                : {reste_a_facturer:,.2f} €
        Avancement                      : {avancement:.1f} %
        """

            pdf_path = str(Path(chemin).with_name("pilotage_chantier.pdf"))
            wb.close()

            doc = SimpleDocTemplate(
                pdf_path,
                pagesize=landscape(A4),
                leftMargin=8 * mm,
                rightMargin=8 * mm,
                topMargin=5 * mm,
                bottomMargin=5 * mm,
            )

            elements = []
            graphique_tmp = None
            logo_path = str(dossier_base() / "logo_jt_bati.png")

            style_titre = ParagraphStyle(
                "PilotageTitre",
                fontName="Helvetica-Bold",
                fontSize=18,
                leading=18,
                alignment=TA_CENTER,
                textColor=colors.HexColor("#163A59"),
            )
            style_meta_label = ParagraphStyle(
                "PilotageMetaLabel",
                fontName="Helvetica-Bold",
                fontSize=8.5,
                leading=9,
                textColor=colors.HexColor("#36556F"),
            )
            style_meta_valeur = ParagraphStyle(
                "PilotageMetaValeur",
                fontName="Helvetica",
                fontSize=8.8,
                leading=9.2,
                textColor=colors.black,
            )
            style_bloc_titre = ParagraphStyle(
                "PilotageBlocTitre",
                fontName="Helvetica-Bold",
                fontSize=9.6,
                leading=10,
                alignment=TA_CENTER,
                textColor=colors.white,
            )
            style_libelle = ParagraphStyle(
                "PilotageLibelle",
                fontName="Helvetica",
                fontSize=8.6,
                leading=9,
                textColor=colors.black,
            )
            style_valeur = ParagraphStyle(
                "PilotageValeur",
                fontName="Helvetica-Bold",
                fontSize=8.8,
                leading=9,
                alignment=TA_RIGHT,
                textColor=colors.black,
            )
            style_carte_label = ParagraphStyle(
                "PilotageCarteLabel",
                fontName="Helvetica-Bold",
                fontSize=7.6,
                leading=8,
                textColor=colors.HexColor("#5A7086"),
            )
            style_carte_valeur = ParagraphStyle(
                "PilotageCarteValeur",
                fontName="Helvetica-Bold",
                fontSize=11.2,
                leading=11.4,
                alignment=TA_RIGHT,
                textColor=colors.HexColor("#173C5A"),
            )
            style_carte_valeur_finale = ParagraphStyle(
                "PilotageCarteValeurFinale",
                fontName="Helvetica-Bold",
                fontSize=12.2,
                leading=12.2,
                alignment=TA_RIGHT,
                textColor=colors.HexColor("#2E7D32"),
            )
            style_bandeau = ParagraphStyle(
                "PilotageBandeau",
                fontName="Helvetica-Bold",
                fontSize=9.3,
                leading=9.8,
                textColor=colors.HexColor("#173C5A"),
            )
            style_avancement_titre = ParagraphStyle(
                "PilotageAvancementTitre",
                fontName="Helvetica-Bold",
                fontSize=8,
                leading=8.2,
                alignment=TA_CENTER,
                textColor=colors.HexColor("#5A7086"),
            )
            style_avancement_valeur = ParagraphStyle(
                "PilotageAvancementValeur",
                fontName="Helvetica-Bold",
                fontSize=10.5,
                leading=10.8,
                alignment=TA_CENTER,
                textColor=colors.HexColor("#163A59"),
            )

            logo_cell = Spacer(1, 1)
            if os.path.exists(logo_path):
                try:
                    logo_cell = Image(logo_path, width=27 * mm, height=10.8 * mm)
                    logo_cell.hAlign = "LEFT"
                except:
                    logo_cell = Spacer(1, 1)

            meta_table = Table([
                [
                    Paragraph("CHANTIER", style_meta_label),
                    Paragraph(nom_chantier, style_meta_valeur),
                    Paragraph("DATE", style_meta_label),
                    Paragraph(date_du_jour, style_meta_valeur),
                ]
            ], colWidths=[18 * mm, 47 * mm, 12 * mm, 22 * mm])
            meta_table.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]))

            header_table = Table([
                [logo_cell, Paragraph("PILOTAGE CHANTIER", style_titre), meta_table]
            ], colWidths=[34 * mm, 158 * mm, 74 * mm])
            header_table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F4F8FB")),
                ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#D9E4EE")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ALIGN", (1, 0), (1, 0), "CENTER"),
                ("ALIGN", (2, 0), (2, 0), "RIGHT"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]))
            elements.append(header_table)
            elements.append(Spacer(1, 3))

            valeurs_graphique = [total_marche, production_cumulee, reste_a_facturer]
            valeurs_plot = [max(total_marche, 0), max(production_cumulee, 0), max(reste_a_facturer, 0)]
            etiquettes_graphique = ["Marché\ntotal", "Production\ncumulée", "Reste à\nfacturer"]
            couleurs_graphique = ["#1F4E79", "#E69138", "#70AD47"]

            fig, ax = plt.subplots(figsize=(3.1, 3.7), facecolor="white")
            barres = ax.bar(
                range(3),
                valeurs_plot,
                width=0.55,
                color=couleurs_graphique,
                edgecolor="#FFFFFF",
                linewidth=0.8,
                zorder=3,
            )

            max_valeur = max([abs(v) for v in valeurs_plot] + [1])
            marge = max_valeur * 0.18
            ax.set_ylim(0, max(max(valeurs_plot), 1) + marge)
            ax.set_xticks(range(3), etiquettes_graphique)
            ax.tick_params(axis="x", labelsize=7.8, colors="#173C5A", length=0, pad=6)
            ax.tick_params(axis="y", labelsize=7.5, colors="#6A7E90")
            ax.grid(axis="y", color="#D9E4EE", linewidth=0.8, alpha=0.8, zorder=0)
            ax.set_axisbelow(True)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color("#D9E4EE")
            ax.spines["bottom"].set_color("#D9E4EE")

            for barre, valeur in zip(barres, valeurs_graphique):
                ax.text(
                    barre.get_x() + barre.get_width() / 2,
                    barre.get_height() + max(marge * 0.08, 0.6),
                    f"{valeur:,.2f} €",
                    ha="center",
                    va="bottom",
                    fontsize=7.8,
                    fontweight="bold",
                    color="#173C5A",
                )

            with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                graphique_tmp = tmp.name

            plt.tight_layout()
            plt.savefig(graphique_tmp, dpi=220, bbox_inches="tight", facecolor="white")
            plt.close(fig)

            graphique = Image(graphique_tmp, width=66 * mm, height=66 * mm)
            graphique.hAlign = "CENTER"

            largeur_blocs_gauche = [95 * mm, 30 * mm]
            largeur_blocs_droite = [38 * mm, 24 * mm]

            bloc_1 = Table([
                ["CONSTRUCTION", ""],
                [Paragraph("Montant soumission", style_libelle), Paragraph(f"{montant_soumission:,.2f} €", style_valeur)],
                [Paragraph("+ Avenants cumulés en plus", style_libelle), Paragraph(f"{avenants_plus:,.2f} €", style_valeur)],
                [Paragraph("- Avenants cumulés en moins", style_libelle), Paragraph(f"{avenants_moins:,.2f} €", style_valeur)],
                [Paragraph("= Marché total", style_libelle), Paragraph(f"{total_marche:,.2f} €", style_valeur)],
            ], colWidths=largeur_blocs_gauche)
            bloc_1.hAlign = "CENTER"
            bloc_1.setStyle(TableStyle([
                ("SPAN", (0, 0), (1, 0)),
                ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#1F4E79")),
                ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (1, 0), 12),
                ("BACKGROUND", (0, 1), (1, -1), colors.white),
                ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#F8FBFF")]),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B7C5D3")),
                ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ("BACKGROUND", (0, 4), (1, 4), colors.HexColor("#FFF2CC")),
                ("FONTNAME", (0, 4), (1, 4), "Helvetica-Bold"),
            ]))

            bloc_2 = Table([
                ["RÉALISÉ", ""],
                [Paragraph("Réalisé du mois", style_libelle), Paragraph(f"{realise_mois:,.2f} €", style_valeur)],
                [Paragraph("+ Révision du mois", style_libelle), Paragraph(f"{revision:,.2f} €", style_valeur)],
                [Paragraph("= Production du mois", style_libelle), Paragraph(f"{production_mois:,.2f} €", style_valeur)],
                [Paragraph("Réalisé cumulé", style_libelle), Paragraph(f"{realise_cumule:,.2f} €", style_valeur)],
                [Paragraph("+ Révision cumulée", style_libelle), Paragraph(f"{revision_cumulee:,.2f} €", style_valeur)],
                [Paragraph("= Production cumulée", style_libelle), Paragraph(f"{production_cumulee:,.2f} €", style_valeur)],
            ], colWidths=largeur_blocs_gauche)
            bloc_2.hAlign = "CENTER"
            bloc_2.setStyle(TableStyle([
                ("SPAN", (0, 0), (1, 0)),
                ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#4F81BD")),
                ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (1, 0), 12),
                ("BACKGROUND", (0, 1), (1, -1), colors.white),
                ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#F7FAFD")]),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B7C5D3")),
                ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ("BACKGROUND", (0, 3), (1, 3), colors.HexColor("#FFF2CC")),
                ("FONTNAME", (0, 3), (1, 3), "Helvetica-Bold"),
                ("BACKGROUND", (0, 6), (1, 6), colors.HexColor("#FFF2CC")),
                ("FONTNAME", (0, 6), (1, 6), "Helvetica-Bold"),
            ]))

            bloc_3 = Table([
                ["RÉSULTAT", ""],
                [Paragraph("Reste à facturer", style_libelle), Paragraph(f"{reste_a_facturer:,.2f} €", style_valeur)],
                [Paragraph("Avancement", style_libelle), Paragraph(f"{avancement:.1f} %", style_valeur)],
                [Paragraph("Écart financier final", style_libelle), Paragraph(f"{reste_a_facturer:,.2f} €", style_valeur)],
            ], colWidths=largeur_blocs_gauche)
            bloc_3.hAlign = "CENTER"
            bloc_3.setStyle(TableStyle([
                ("SPAN", (0, 0), (1, 0)),
                ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#C0504D")),
                ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (1, 0), 12),
                ("BACKGROUND", (0, 1), (1, -1), colors.white),
                ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#FCF7F7")]),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#C9B1B1")),
                ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ("BACKGROUND", (0, 1), (1, 1), colors.HexColor("#D9EAD3")),
                ("FONTNAME", (0, 1), (1, 1), "Helvetica-Bold"),
                ("BACKGROUND", (0, 3), (1, 3), colors.HexColor("#D9EAD3")),
                ("FONTNAME", (0, 3), (1, 3), "Helvetica-Bold"),
            ]))

            colonne_gauche = Table([
                [bloc_1],
                [bloc_2],
                [bloc_3],
            ], colWidths=[125 * mm])
            colonne_gauche.setStyle(TableStyle([
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]))

            bloc_graphique = Table([
                [Paragraph("RÉSUMÉ VISUEL", style_bloc_titre)],
                [graphique],
            ], colWidths=[70 * mm])
            bloc_graphique.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#173C5A")),
                ("BACKGROUND", (0, 1), (0, 1), colors.white),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C5D3")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            ]))

            indicateurs_table = Table([
                [Paragraph("Marché total", style_carte_label), Paragraph(f"{total_marche:,.2f} €", style_carte_valeur)],
                [Paragraph("Production du mois", style_carte_label), Paragraph(f"{production_mois:,.2f} €", style_carte_valeur)],
                [Paragraph("Production cumulée", style_carte_label), Paragraph(f"{production_cumulee:,.2f} €", style_carte_valeur)],
                [Paragraph("Avancement %", style_carte_label), Paragraph(f"{avancement:.1f} %", style_carte_valeur)],
                [Paragraph("Reste à facturer", style_carte_label), Paragraph(f"{reste_a_facturer:,.2f} €", style_carte_valeur_finale)],
                [Paragraph("Écart financier final", style_carte_label), Paragraph(f"{reste_a_facturer:,.2f} €", style_carte_valeur_finale)],
            ], colWidths=largeur_blocs_droite)
            indicateurs_table.setStyle(TableStyle([
                ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.white, colors.HexColor("#F6F9FC")]),
                ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#D6E0EA")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ("BACKGROUND", (0, 4), (1, 4), colors.HexColor("#D9EAD3")),
                ("BACKGROUND", (0, 5), (1, 5), colors.HexColor("#D9EAD3")),
            ]))

            indicateurs_cles = Table([
                [Paragraph("INDICATEURS CLÉS", style_bloc_titre)],
                [indicateurs_table],
            ], colWidths=[70 * mm])
            indicateurs_cles.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#365F91")),
                ("BACKGROUND", (0, 1), (0, 1), colors.white),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C5D3")),
                ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            ]))

            colonne_droite = Table([
                [bloc_graphique],
                [indicateurs_cles],
            ], colWidths=[70 * mm])
            colonne_droite.setStyle(TableStyle([
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]))

            corps = Table([
                [colonne_gauche, colonne_droite]
            ], colWidths=[128 * mm, 70 * mm])
            corps.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]))
            elements.append(corps)
            elements.append(Spacer(1, 2))

            footer_row_height = 14.5 * mm
            footer_split_height = 5.2 * mm

            avancement_table = Table([
                [Paragraph("AVANCEMENT", style_avancement_titre)],
                [Paragraph(f"{avancement:.1f} %", style_avancement_valeur)],
            ], colWidths=[30 * mm], rowHeights=[footer_split_height, footer_row_height - footer_split_height])
            avancement_table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EAF1F8")),
                ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#B7C5D3")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]))

            footer_explication = Table([
                [
                    Paragraph(
                        f"Reste à facturer = Marché total - Production cumulée<br/>{total_marche:,.2f} € - {production_cumulee:,.2f} € = {reste_a_facturer:,.2f} €",
                        style_bandeau,
                    )
                ]
            ], colWidths=[168 * mm], rowHeights=[footer_row_height])
            footer_explication.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#FFF2CC")),
                ("BOX", (0, 0), (0, 0), 0.7, colors.HexColor("#D6B656")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]))

            footer_table = Table([
                [footer_explication, avancement_table]
            ], colWidths=[168 * mm, 30 * mm], rowHeights=[footer_row_height])
            footer_table.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]))
            elements.append(footer_table)

            doc.build(elements)

            if graphique_tmp and os.path.exists(graphique_tmp):
                try:
                    os.unlink(graphique_tmp)
                except:
                    pass

            subprocess.run(["open", pdf_path])

        
            messagebox.showinfo("Pilotage chantier", texte_popup)

    def pilotage_delai(self):
            import os
            import subprocess
            import tempfile
            from datetime import datetime
            import matplotlib.pyplot as plt
            from openpyxl import load_workbook
            from tkinter import messagebox
            from reportlab.platypus import SimpleDocTemplate, Spacer, Table, TableStyle, Image, Paragraph
            from reportlab.lib import colors
            from reportlab.lib.units import mm
            from reportlab.lib.styles import ParagraphStyle
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.enums import TA_RIGHT, TA_CENTER

            def nombre(valeur):
                try:
                    if valeur is None:
                        return 0
                    if isinstance(valeur, str):
                        valeur = valeur.replace("%", "").replace("€", "").replace(" ", "").replace(",", ".").strip()
                        if valeur in ("", "-", "—"):
                            return 0
                    return float(valeur)
                except:
                    return 0

            try:
                if not self.tree.selection():
                    messagebox.showwarning("Attention", "Veuillez sélectionner un chantier.")
                    return

                nom_chantier = self.tree.item(self.tree.selection()[0])["values"][0]
                dossier_chantier = dossier_chantiers() / nom_chantier
                fichier_delai = os.path.join(dossier_chantier, "Delai.xlsx")

                if not os.path.exists(fichier_delai):
                    messagebox.showerror("Erreur", f"Fichier introuvable :\n{fichier_delai}")
                    return

                wb = load_workbook(fichier_delai, data_only=True)
                ws = wb.active

                def lire_valeur_delai(libelles):
                    if isinstance(libelles, str):
                        libelles = [libelles]
                    for row in range(1, ws.max_row + 1):
                        libelle = str(ws[f"M{row}"].value or "").strip().lower()
                        for recherche in libelles:
                            if recherche in libelle:
                                return nombre(ws[f"O{row}"].value)
                    return 0

                # Bloc haut : délai corrigé
                delai_soumission_jour = lire_valeur_delai("délai soumission jour")
                jours_avenant_plus = lire_valeur_delai("jour accordes avenant en plus")
                jours_attente_technique = lire_valeur_delai("jour accordes dû à une attente technique")
                jours_imprevu = lire_valeur_delai("jour accordes dû à imprévu, prévisible non visible")
                delai_corrige_jour = lire_valeur_delai("délai corrigé en jour")

                # Bloc bas : délai consommé
                jours_consommes = lire_valeur_delai(["jours actif consommé", "jours consommé"])
                jours_avenant_moins = lire_valeur_delai("jour accordes avenant en moins")
                jours_intemperies = lire_valeur_delai("jour intempéries")
                conges = lire_valeur_delai(["congé/ferrier/compensatoire jour", "congé/ferrier/compensatoire"])
                delai_consomme = lire_valeur_delai(["délai consommé jour", "délai consommé"])

                # Résultat
                jours_restants = lire_valeur_delai("jours restant pour exécution")
                depassement = lire_valeur_delai("ecart en jour en moins")
                ecart_pct = lire_valeur_delai("ecart en %")

                if ecart_pct <= 1 and ecart_pct not in (0,):
                    ecart_pct = ecart_pct * 100

                texte = (
                    f"Chantier : {nom_chantier}\n\n"

                    f"DÉLAI CORRIGÉ\n"
                    f"Délai soumission jour : {delai_soumission_jour:.2f} j\n"
                    f"Jour accordés avenant en plus : {jours_avenant_plus:.2f} j\n"
                    f"Jour accordés dû à une attente Technique : {jours_attente_technique:.2f} j\n"
                    f"Jour accordés dû à imprévu, prévisible non visible : {jours_imprevu:.2f} j\n"
                    f"Délai corrigé en jour : {delai_corrige_jour:.2f} j\n\n"

                    f"DÉLAI CONSOMMÉ\n"
                    f"Jours actif consommé : {jours_consommes:.2f} j\n"
                    f"Jour accordés avenant en moins : {jours_avenant_moins:.2f} j\n"
                    f"Jour intempéries : {jours_intemperies:.2f} j\n"
                    f"Congé/ferrier/compensatoire : {conges:.2f} j\n"
                    f"Délai consommé : {delai_consomme:.2f} j\n\n"

                    f"RÉSULTAT\n"
                    f"Jours restant pour exécution : {jours_restants:.2f} j\n"
                    f"Ecart en jour en moins : {depassement:.2f} j\n"
                    f"Ecart en % : {ecart_pct:.1f} %"
                )

                # Popup
                messagebox.showinfo("📊 Pilotage délai", texte)

                # PDF
                wb.close()
                pdf_path = os.path.join(dossier_chantier, "pilotage_delai.pdf")
                doc = SimpleDocTemplate(
                    pdf_path,
                    pagesize=landscape(A4),
                    leftMargin=10 * mm,
                    rightMargin=10 * mm,
                    topMargin=8 * mm,
                    bottomMargin=8 * mm,
                )

                elements = []
                graphique_tmp = None
                logo_path = str(dossier_base() / "logo_jt_bati.png")
                date_du_jour = datetime.now().strftime("%d/%m/%Y")

                style_titre = ParagraphStyle(
                    "DelaiTitre",
                    fontName="Helvetica-Bold",
                    fontSize=18,
                    leading=20,
                    alignment=TA_CENTER,
                    textColor=colors.HexColor("#163A59"),
                )
                style_meta_label = ParagraphStyle(
                    "DelaiMetaLabel",
                    fontName="Helvetica-Bold",
                    fontSize=8.5,
                    leading=10,
                    textColor=colors.HexColor("#36556F"),
                )
                style_meta_valeur = ParagraphStyle(
                    "DelaiMetaValeur",
                    fontName="Helvetica",
                    fontSize=8.8,
                    leading=10.5,
                    textColor=colors.black,
                )
                style_bloc_titre = ParagraphStyle(
                    "DelaiBlocTitre",
                    fontName="Helvetica-Bold",
                    fontSize=9.4,
                    leading=10.5,
                    alignment=TA_CENTER,
                    textColor=colors.white,
                )
                style_libelle = ParagraphStyle(
                    "DelaiLibelle",
                    fontName="Helvetica",
                    fontSize=7.8,
                    leading=8.8,
                    textColor=colors.black,
                )
                style_valeur = ParagraphStyle(
                    "DelaiValeur",
                    fontName="Helvetica-Bold",
                    fontSize=8.1,
                    leading=9.2,
                    alignment=TA_RIGHT,
                    textColor=colors.black,
                )
                style_carte_label = ParagraphStyle(
                    "DelaiCarteLabel",
                    fontName="Helvetica-Bold",
                    fontSize=7.4,
                    leading=8.4,
                    textColor=colors.HexColor("#5A7086"),
                )
                style_carte_valeur = ParagraphStyle(
                    "DelaiCarteValeur",
                    fontName="Helvetica-Bold",
                    fontSize=10.8,
                    leading=12,
                    alignment=TA_RIGHT,
                    textColor=colors.HexColor("#173C5A"),
                )
                style_carte_valeur_finale = ParagraphStyle(
                    "DelaiCarteValeurFinale",
                    fontName="Helvetica-Bold",
                    fontSize=11.6,
                    leading=12.8,
                    alignment=TA_RIGHT,
                    textColor=colors.HexColor("#9C3B32"),
                )
                style_bandeau = ParagraphStyle(
                    "DelaiBandeau",
                    fontName="Helvetica-Bold",
                    fontSize=9.1,
                    leading=10.5,
                    textColor=colors.HexColor("#173C5A"),
                )
                style_ecart_titre = ParagraphStyle(
                    "DelaiEcartTitre",
                    fontName="Helvetica-Bold",
                    fontSize=8,
                    leading=9,
                    alignment=TA_CENTER,
                    textColor=colors.HexColor("#5A7086"),
                )
                style_ecart_valeur = ParagraphStyle(
                    "DelaiEcartValeur",
                    fontName="Helvetica-Bold",
                    fontSize=10.4,
                    leading=12,
                    alignment=TA_CENTER,
                    textColor=colors.HexColor("#163A59"),
                )

                logo_cell = Spacer(1, 1)
                if os.path.exists(logo_path):
                    try:
                        logo_cell = Image(logo_path, width=30 * mm, height=12 * mm)
                        logo_cell.hAlign = "LEFT"
                    except:
                        logo_cell = Spacer(1, 1)

                meta_table = Table([
                    [
                        Paragraph("CHANTIER", style_meta_label),
                        Paragraph(nom_chantier, style_meta_valeur),
                        Paragraph("DATE", style_meta_label),
                        Paragraph(date_du_jour, style_meta_valeur),
                    ]
                ], colWidths=[18 * mm, 47 * mm, 12 * mm, 22 * mm])
                meta_table.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]))

                header_table = Table([
                    [logo_cell, Paragraph("PILOTAGE DÉLAI", style_titre), meta_table]
                ], colWidths=[34 * mm, 158 * mm, 74 * mm])
                header_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F4F8FB")),
                    ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#D9E4EE")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (1, 0), (1, 0), "CENTER"),
                    ("ALIGN", (2, 0), (2, 0), "RIGHT"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ]))
                elements.append(header_table)
                elements.append(Spacer(1, 4))

                valeurs_graphique = [delai_corrige_jour, delai_consomme, jours_restants]
                valeurs_plot = [max(delai_corrige_jour, 0), max(delai_consomme, 0), max(jours_restants, 0)]
                etiquettes_graphique = ["Délai\ncorrigé", "Délai\nconsommé", "Jours\nrestants"]
                couleurs_graphique = ["#1F4E79", "#E69138", "#70AD47"]

                fig, ax = plt.subplots(figsize=(3.2, 4.0), facecolor="white")
                barres = ax.bar(
                    range(3),
                    valeurs_plot,
                    width=0.55,
                    color=couleurs_graphique,
                    edgecolor="#FFFFFF",
                    linewidth=0.8,
                    zorder=3,
                )

                max_valeur = max([abs(v) for v in valeurs_plot] + [1])
                marge = max_valeur * 0.18
                ax.set_ylim(0, max(max(valeurs_plot), 1) + marge)
                ax.set_xticks(range(3), etiquettes_graphique)
                ax.tick_params(axis="x", labelsize=7.6, colors="#173C5A", length=0, pad=6)
                ax.tick_params(axis="y", labelsize=7.2, colors="#6A7E90")
                ax.grid(axis="y", color="#D9E4EE", linewidth=0.8, alpha=0.8, zorder=0)
                ax.set_axisbelow(True)
                ax.spines["top"].set_visible(False)
                ax.spines["right"].set_visible(False)
                ax.spines["left"].set_color("#D9E4EE")
                ax.spines["bottom"].set_color("#D9E4EE")

                for barre, valeur in zip(barres, valeurs_graphique):
                    ax.text(
                        barre.get_x() + barre.get_width() / 2,
                        barre.get_height() + max(marge * 0.08, 0.3),
                        f"{valeur:.2f} j",
                        ha="center",
                        va="bottom",
                        fontsize=7.6,
                        fontweight="bold",
                        color="#173C5A",
                    )

                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                    graphique_tmp = tmp.name

                plt.tight_layout()
                plt.savefig(graphique_tmp, dpi=220, bbox_inches="tight", facecolor="white")
                plt.close(fig)

                graphique = Image(graphique_tmp, width=72 * mm, height=72 * mm)
                graphique.hAlign = "CENTER"

                largeur_blocs_gauche = [96 * mm, 29 * mm]
                largeur_blocs_droite = [38 * mm, 24 * mm]

                bloc_1 = Table([
                    ["CONSTRUCTION", ""],
                    [Paragraph("Délai soumission jour", style_libelle), Paragraph(f"{delai_soumission_jour:.2f} j", style_valeur)],
                    [Paragraph("+ Jour accordés avenant en plus", style_libelle), Paragraph(f"{jours_avenant_plus:.2f} j", style_valeur)],
                    [Paragraph("+ Jour accordés dû à une attente Technique", style_libelle), Paragraph(f"{jours_attente_technique:.2f} j", style_valeur)],
                    [Paragraph("+ Jour accordés dû à imprévu, prévisible non visible", style_libelle), Paragraph(f"{jours_imprevu:.2f} j", style_valeur)],
                    [Paragraph("= Délai corrigé en jour", style_libelle), Paragraph(f"{delai_corrige_jour:.2f} j", style_valeur)],
                ], colWidths=largeur_blocs_gauche)
                bloc_1.hAlign = "CENTER"
                bloc_1.setStyle(TableStyle([
                    ("SPAN", (0, 0), (1, 0)),
                    ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#1F4E79")),
                    ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                    ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (1, 0), 11),
                    ("BACKGROUND", (0, 1), (1, -1), colors.white),
                    ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#F8FBFF")]),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B7C5D3")),
                    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                    ("BACKGROUND", (0, 5), (1, 5), colors.HexColor("#FFF2CC")),
                    ("FONTNAME", (0, 5), (1, 5), "Helvetica-Bold"),
                ]))

                bloc_2 = Table([
                    ["CONSOMMÉ", ""],
                    [Paragraph("Jours actif consommé", style_libelle), Paragraph(f"{jours_consommes:.2f} j", style_valeur)],
                    [Paragraph("- Jour accordés avenant en moins", style_libelle), Paragraph(f"{jours_avenant_moins:.2f} j", style_valeur)],
                    [Paragraph("- Jour intempéries", style_libelle), Paragraph(f"{jours_intemperies:.2f} j", style_valeur)],
                    [Paragraph("- Congé/ferrier/compensatoire", style_libelle), Paragraph(f"{conges:.2f} j", style_valeur)],
                    [Paragraph("= Délai consommé", style_libelle), Paragraph(f"{delai_consomme:.2f} j", style_valeur)],
                ], colWidths=largeur_blocs_gauche)
                bloc_2.hAlign = "CENTER"
                bloc_2.setStyle(TableStyle([
                    ("SPAN", (0, 0), (1, 0)),
                    ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#4F81BD")),
                    ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                    ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (1, 0), 11),
                    ("BACKGROUND", (0, 1), (1, -1), colors.white),
                    ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#F7FAFD")]),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B7C5D3")),
                    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                    ("BACKGROUND", (0, 5), (1, 5), colors.HexColor("#FFF2CC")),
                    ("FONTNAME", (0, 5), (1, 5), "Helvetica-Bold"),
                ]))

                bloc_3 = Table([
                    ["RÉSULTAT", ""],
                    [Paragraph("Jours restant pour exécution", style_libelle), Paragraph(f"{jours_restants:.2f} j", style_valeur)],
                    [Paragraph("Ecart en jour en moins", style_libelle), Paragraph(f"{depassement:.2f} j", style_valeur)],
                    [Paragraph("Ecart en %", style_libelle), Paragraph(f"{ecart_pct:.1f} %", style_valeur)],
                ], colWidths=largeur_blocs_gauche)
                bloc_3.hAlign = "CENTER"
                bloc_3.setStyle(TableStyle([
                    ("SPAN", (0, 0), (1, 0)),
                    ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#C0504D")),
                    ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                    ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (1, 0), 11),
                    ("BACKGROUND", (0, 1), (1, -1), colors.white),
                    ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#FCF7F7")]),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#C9B1B1")),
                    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                    ("BACKGROUND", (0, 1), (1, 1), colors.HexColor("#E7E7E7")),
                    ("BACKGROUND", (0, 3), (1, 3), colors.HexColor("#D9EAD3")),
                    ("FONTNAME", (0, 3), (1, 3), "Helvetica-Bold"),
                ]))

                colonne_gauche = Table([
                    [bloc_1],
                    [bloc_2],
                    [bloc_3],
                ], colWidths=[125 * mm])
                colonne_gauche.setStyle(TableStyle([
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]))

                bloc_graphique = Table([
                    [Paragraph("RÉSUMÉ VISUEL", style_bloc_titre)],
                    [graphique],
                ], colWidths=[70 * mm])
                bloc_graphique.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#173C5A")),
                    ("BACKGROUND", (0, 1), (0, 1), colors.white),
                    ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C5D3")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]))

                indicateurs_table = Table([
                    [Paragraph("Délai corrigé", style_carte_label), Paragraph(f"{delai_corrige_jour:.2f} j", style_carte_valeur)],
                    [Paragraph("Jours actif consommé", style_carte_label), Paragraph(f"{jours_consommes:.2f} j", style_carte_valeur)],
                    [Paragraph("Délai consommé", style_carte_label), Paragraph(f"{delai_consomme:.2f} j", style_carte_valeur)],
                    [Paragraph("Jours restants", style_carte_label), Paragraph(f"{jours_restants:.2f} j", style_carte_valeur)],
                    [Paragraph("Ecart en %", style_carte_label), Paragraph(f"{ecart_pct:.1f} %", style_carte_valeur_finale)],
                ], colWidths=largeur_blocs_droite)
                indicateurs_table.setStyle(TableStyle([
                    ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.white, colors.HexColor("#F6F9FC")]),
                    ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#D6E0EA")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("BACKGROUND", (0, 4), (1, 4), colors.HexColor("#D9EAD3")),
                ]))

                indicateurs_cles = Table([
                    [Paragraph("INDICATEURS CLÉS", style_bloc_titre)],
                    [indicateurs_table],
                ], colWidths=[70 * mm])
                indicateurs_cles.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#365F91")),
                    ("BACKGROUND", (0, 1), (0, 1), colors.white),
                    ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C5D3")),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]))

                colonne_droite = Table([
                    [bloc_graphique],
                    [indicateurs_cles],
                ], colWidths=[70 * mm])
                colonne_droite.setStyle(TableStyle([
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]))

                corps = Table([
                    [colonne_gauche, colonne_droite]
                ], colWidths=[128 * mm, 70 * mm])
                corps.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]))
                elements.append(corps)
                elements.append(Spacer(1, 4))

                footer_row_height = 18 * mm
                footer_split_height = 6.5 * mm

                ecart_table = Table([
                    [Paragraph("ECART %", style_ecart_titre)],
                    [Paragraph(f"{ecart_pct:.1f} %", style_ecart_valeur)],
                ], colWidths=[30 * mm], rowHeights=[footer_split_height, footer_row_height - footer_split_height])
                ecart_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EAF1F8")),
                    ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#B7C5D3")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]))

                footer_explication = Table([
                    [
                        Paragraph(
                            f"Jours restant pour exécution = Délai corrigé - Délai consommé<br/>{delai_corrige_jour:.2f} j - {delai_consomme:.2f} j = {jours_restants:.2f} j",
                            style_bandeau,
                        )
                    ]
                ], colWidths=[168 * mm], rowHeights=[footer_row_height])
                footer_explication.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#FFF2CC")),
                    ("BOX", (0, 0), (0, 0), 0.7, colors.HexColor("#D6B656")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]))

                footer_table = Table([
                    [footer_explication, ecart_table]
                ], colWidths=[168 * mm, 30 * mm], rowHeights=[footer_row_height])
                footer_table.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]))
                elements.append(footer_table)

                doc.build(elements)

                if graphique_tmp and os.path.exists(graphique_tmp):
                    try:
                        os.unlink(graphique_tmp)
                    except:
                        pass

                subprocess.run(["open", pdf_path])

            except Exception as e:
                if 'graphique_tmp' in locals() and graphique_tmp and os.path.exists(graphique_tmp):
                    try:
                        os.unlink(graphique_tmp)
                    except:
                        pass
                messagebox.showerror("Erreur pilotage délai", str(e))

    def rendements_chantier(self):
            import os
            import subprocess
            import tempfile
            from datetime import datetime
            import matplotlib.pyplot as plt
            from openpyxl import load_workbook
            from tkinter import messagebox
            from reportlab.platypus import SimpleDocTemplate, Spacer, Table, TableStyle, Image, Paragraph
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.units import mm
            from reportlab.lib.styles import ParagraphStyle
            from reportlab.lib.enums import TA_RIGHT, TA_CENTER
            from reportlab.lib.pagesizes import A4, landscape

            def nombre(valeur):
                try:
                    if valeur is None:
                        return 0
                    if isinstance(valeur, str):
                        valeur = valeur.replace("%", "").replace("€", "").replace(" ", "").replace(",", ".").strip()
                        if valeur in ("", "-", "—"):
                            return 0
                    return float(valeur)
                except:
                    return 0

            try:
                if not self.tree.selection():
                    messagebox.showwarning("Attention", "Veuillez sélectionner un chantier.")
                    return

                nom_chantier = self.tree.item(self.tree.selection()[0])["values"][0]
                dossier_chantier = dossier_chantiers() / nom_chantier
                fichier_delai = os.path.join(dossier_chantier, "Rendement.xlsx")

                if not os.path.exists(fichier_delai):
                    messagebox.showerror("Erreur", f"Fichier introuvable :\n{fichier_delai}")
                    return

                wb = load_workbook(fichier_delai, data_only=True)
                ws = wb.active

                heures_soumission = nombre(ws["O65"].value)
                heures_avenant_plus = nombre(ws["O69"].value)
                heures_attente_technique = nombre(ws["O73"].value)
                heures_imprevu = nombre(ws["O75"].value)
                heures_consommees = nombre(ws["O67"].value)
                heures_avenant_moins = nombre(ws["O71"].value)
                heures_corrigees = heures_soumission + heures_avenant_plus + heures_attente_technique + heures_imprevu - heures_avenant_moins
                heures_consommees_finales = heures_consommees + heures_avenant_moins
                heures_delai_consomme = heures_consommees_finales
                heures_restantes = heures_corrigees - heures_delai_consomme
                ecart_heures = heures_consommees_finales - heures_corrigees
                ecart_pct = nombre(ws["O82"].value)

                if ecart_pct <= 1 and ws["O82"].value not in (None, "", 0):
                    ecart_pct = ecart_pct * 100

                valorisation_finale = ecart_heures * 55
                wb.close()

                texte = (
                    f"Chantier : {nom_chantier}\n\n"

                    f"CONSTRUCTION DU DÉLAI\n"
                    f"Heures soumission : {heures_soumission:.2f} h\n"
                    f"Heures accordées avenant en plus : {heures_avenant_plus:.2f} h\n"
                    f"Heures accordées dû à une attente Technique : {heures_attente_technique:.2f} h\n"
                    f"Heures accordées dû à imprévu, prévisible non visible : {heures_imprevu:.2f} h\n"
                    f"Délai corrigé en heures : {heures_corrigees:.2f} h\n\n"

                    f"CONSOMMÉ\n"
                    f"Heures consommées : {heures_consommees:.2f} h\n"
                    f"Heures accordées avenant en moins : {heures_avenant_moins:.2f} h\n"
                    f"Heures consommées finales / délai consommé en heures : {heures_delai_consomme:.2f} h\n\n"

                    f"RÉSULTAT\n"
                    f"Heures restantes pour exécution : {heures_restantes:.2f} h\n"
                    f"Écart en heures : {ecart_heures:.2f} h\n"
                    f"Pourcentage : {ecart_pct:.1f} %\n"
                    f"Valorisation financière finale : {valorisation_finale:,.2f} €"
                )

                messagebox.showinfo("⏱ Rendement chantier", texte)

                pdf_path = os.path.join(dossier_chantier, "rendement_chantier.pdf")
                doc = SimpleDocTemplate(
                    pdf_path,
                    pagesize=landscape(A4),
                    leftMargin=10 * mm,
                    rightMargin=10 * mm,
                    topMargin=8 * mm,
                    bottomMargin=8 * mm,
                )

                elements = []
                graphique_tmp = None

                logo_path = str(dossier_base() / "logo_jt_bati.png")
                date_du_jour = datetime.now().strftime("%d/%m/%Y")
                style_titre = ParagraphStyle(
                    "RendementTitre",
                    fontName="Helvetica-Bold",
                    fontSize=18,
                    leading=20,
                    alignment=TA_CENTER,
                    textColor=colors.HexColor("#163A59"),
                )
                style_meta_label = ParagraphStyle(
                    "RendementMetaLabel",
                    fontName="Helvetica-Bold",
                    fontSize=8.5,
                    leading=10,
                    textColor=colors.HexColor("#36556F"),
                )
                style_meta_valeur = ParagraphStyle(
                    "RendementMetaValeur",
                    fontName="Helvetica",
                    fontSize=8.8,
                    leading=10.5,
                    textColor=colors.black,
                )
                style_bloc_titre = ParagraphStyle(
                    "RendementBlocTitre",
                    fontName="Helvetica-Bold",
                    fontSize=9.6,
                    leading=11,
                    alignment=TA_CENTER,
                    textColor=colors.white,
                )
                style_libelle = ParagraphStyle(
                    "RendementLibelle",
                    fontName="Helvetica",
                    fontSize=8.6,
                    leading=9.8,
                    textColor=colors.black,
                )
                style_valeur = ParagraphStyle(
                    "RendementValeur",
                    fontName="Helvetica-Bold",
                    fontSize=8.8,
                    leading=10,
                    alignment=TA_RIGHT,
                    textColor=colors.black,
                )
                style_carte_label = ParagraphStyle(
                    "RendementCarteLabel",
                    fontName="Helvetica-Bold",
                    fontSize=7.6,
                    leading=8.6,
                    textColor=colors.HexColor("#5A7086"),
                )
                style_carte_valeur = ParagraphStyle(
                    "RendementCarteValeur",
                    fontName="Helvetica-Bold",
                    fontSize=11.2,
                    leading=12.5,
                    alignment=TA_RIGHT,
                    textColor=colors.HexColor("#173C5A"),
                )
                style_carte_valeur_finale = ParagraphStyle(
                    "RendementCarteValeurFinale",
                    fontName="Helvetica-Bold",
                    fontSize=12.2,
                    leading=13.5,
                    alignment=TA_RIGHT,
                    textColor=colors.HexColor("#9C3B32"),
                )
                style_bandeau = ParagraphStyle(
                    "RendementBandeau",
                    fontName="Helvetica-Bold",
                    fontSize=9.3,
                    leading=11,
                    textColor=colors.HexColor("#173C5A"),
                )
                style_bandeau_valeur = ParagraphStyle(
                    "RendementBandeauValeur",
                    fontName="Helvetica-Bold",
                    fontSize=10.3,
                    leading=11.5,
                    alignment=TA_RIGHT,
                    textColor=colors.HexColor("#9C3B32"),
                )
                style_taux_titre = ParagraphStyle(
                    "RendementTauxTitre",
                    fontName="Helvetica-Bold",
                    fontSize=8,
                    leading=9,
                    alignment=TA_CENTER,
                    textColor=colors.HexColor("#5A7086"),
                )
                style_taux_valeur = ParagraphStyle(
                    "RendementTauxValeur",
                    fontName="Helvetica-Bold",
                    fontSize=10.5,
                    leading=12,
                    alignment=TA_CENTER,
                    textColor=colors.HexColor("#163A59"),
                )

                logo_cell = Spacer(1, 1)
                if os.path.exists(logo_path):
                    try:
                        logo_cell = Image(logo_path, width=30 * mm, height=12 * mm)
                        logo_cell.hAlign = "LEFT"
                    except:
                        logo_cell = Spacer(1, 1)

                meta_table = Table([
                    [
                        Paragraph("CHANTIER", style_meta_label),
                        Paragraph(nom_chantier, style_meta_valeur),
                        Paragraph("DATE", style_meta_label),
                        Paragraph(date_du_jour, style_meta_valeur),
                    ]
                ], colWidths=[18 * mm, 47 * mm, 12 * mm, 22 * mm])
                meta_table.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]))

                header_table = Table([
                    [logo_cell, Paragraph("RENDEMENT CHANTIER", style_titre), meta_table]
                ], colWidths=[34 * mm, 158 * mm, 74 * mm])
                header_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F4F8FB")),
                    ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#D9E4EE")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (1, 0), (1, 0), "CENTER"),
                    ("ALIGN", (2, 0), (2, 0), "RIGHT"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ]))
                elements.append(header_table)
                elements.append(Spacer(1, 5))

                valeurs_graphique = [heures_corrigees, heures_delai_consomme, heures_restantes]
                etiquettes_graphique = ["Délai\ncorrigé", "Consommé\nfinal", "Heures\nrestantes"]
                couleurs_graphique = ["#1F4E79", "#E69138", "#70AD47"]

                fig, ax = plt.subplots(figsize=(3.25, 4.1), facecolor="white")
                barres = ax.bar(
                    range(3),
                    valeurs_graphique,
                    width=0.55,
                    color=couleurs_graphique,
                    edgecolor="#FFFFFF",
                    linewidth=0.8,
                    zorder=3,
                )

                max_valeur = max([abs(v) for v in valeurs_graphique] + [1])
                marge = max_valeur * 0.18
                ax.set_ylim(0, max(max(valeurs_graphique), 1) + marge)
                ax.set_xticks(range(3), etiquettes_graphique)
                ax.tick_params(axis="x", labelsize=7.8, colors="#173C5A", length=0, pad=6)
                ax.tick_params(axis="y", labelsize=7.5, colors="#6A7E90")
                ax.grid(axis="y", color="#D9E4EE", linewidth=0.8, alpha=0.8, zorder=0)
                ax.set_axisbelow(True)
                ax.spines["top"].set_visible(False)
                ax.spines["right"].set_visible(False)
                ax.spines["left"].set_color("#D9E4EE")
                ax.spines["bottom"].set_color("#D9E4EE")

                for barre, valeur in zip(barres, valeurs_graphique):
                    ax.text(
                        barre.get_x() + barre.get_width() / 2,
                        barre.get_height() + max(marge * 0.08, 0.6),
                        f"{valeur:.2f} h",
                        ha="center",
                        va="bottom",
                        fontsize=7.8,
                        fontweight="bold",
                        color="#173C5A",
                    )

                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                    graphique_tmp = tmp.name

                plt.tight_layout()
                plt.savefig(graphique_tmp, dpi=220, bbox_inches="tight", facecolor="white")
                plt.close(fig)

                graphique = Image(graphique_tmp, width=74 * mm, height=74 * mm)
                graphique.hAlign = "CENTER"

                largeur_blocs_gauche = [95 * mm, 30 * mm]
                largeur_blocs_droite = [38 * mm, 24 * mm]

                bloc_1 = Table([
                    ["CONSTRUCTION DU DÉLAI", ""],
                    [Paragraph("Heures soumission", style_libelle), Paragraph(f"{heures_soumission:.2f} h", style_valeur)],
                    [Paragraph("+ Heures accordées avenant en plus", style_libelle), Paragraph(f"{heures_avenant_plus:.2f} h", style_valeur)],
                    [Paragraph("+ Heures accordées dû à une attente Technique", style_libelle), Paragraph(f"{heures_attente_technique:.2f} h", style_valeur)],
                    [Paragraph("+ Heures accordées dû à imprévu, prévisible non visible", style_libelle), Paragraph(f"{heures_imprevu:.2f} h", style_valeur)],
                    [Paragraph("= Délai corrigé en heures", style_libelle), Paragraph(f"{heures_corrigees:.2f} h", style_valeur)],
                ], colWidths=largeur_blocs_gauche)
                bloc_1.hAlign = "CENTER"
                bloc_1.setStyle(TableStyle([
                    ("SPAN", (0, 0), (1, 0)),
                    ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#1F4E79")),
                    ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                    ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (1, 0), 12),
                    ("BACKGROUND", (0, 1), (1, -1), colors.white),
                    ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#F8FBFF")]),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B7C5D3")),
                    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("BACKGROUND", (0, 5), (1, 5), colors.HexColor("#FFF2CC")),
                    ("FONTNAME", (0, 5), (1, 5), "Helvetica-Bold"),
                ]))

                bloc_2 = Table([
                    ["CONSOMMÉ", ""],
                    [Paragraph("- Heures consommées", style_libelle), Paragraph(f"{heures_consommees:.2f} h", style_valeur)],
                    [Paragraph("- Heures accordées avenant en moins", style_libelle), Paragraph(f"{heures_avenant_moins:.2f} h", style_valeur)],
                    [Paragraph("= Heures consommées finales / délai consommé en heures", style_libelle), Paragraph(f"{heures_delai_consomme:.2f} h", style_valeur)],
                ], colWidths=largeur_blocs_gauche)
                bloc_2.hAlign = "CENTER"
                bloc_2.setStyle(TableStyle([
                    ("SPAN", (0, 0), (1, 0)),
                    ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#4F81BD")),
                    ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                    ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (1, 0), 12),
                    ("BACKGROUND", (0, 1), (1, -1), colors.white),
                    ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#F7FAFD")]),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B7C5D3")),
                    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("BACKGROUND", (0, 3), (1, 3), colors.HexColor("#FFF2CC")),
                    ("FONTNAME", (0, 3), (1, 3), "Helvetica-Bold"),
                ]))

                bloc_3 = Table([
                    ["RÉSULTAT", ""],
                    [Paragraph("Heures restantes pour exécution", style_libelle), Paragraph(f"{heures_restantes:.2f} h", style_valeur)],
                    [Paragraph("Écart en heures", style_libelle), Paragraph(f"{ecart_heures:.2f} h", style_valeur)],
                    [Paragraph("Pourcentage d’avancement", style_libelle), Paragraph(f"{ecart_pct:.1f} %", style_valeur)],
                    [Paragraph("Valorisation financière finale (Écart en heures × 55 €)", style_libelle), Paragraph(f"{valorisation_finale:,.2f} €", style_valeur)],
                ], colWidths=largeur_blocs_gauche)
                bloc_3.hAlign = "CENTER"
                bloc_3.setStyle(TableStyle([
                    ("SPAN", (0, 0), (1, 0)),
                    ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#C0504D")),
                    ("TEXTCOLOR", (0, 0), (1, 0), colors.white),
                    ("FONTNAME", (0, 0), (1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (1, 0), 12),
                    ("BACKGROUND", (0, 1), (1, -1), colors.white),
                    ("ROWBACKGROUNDS", (0, 1), (1, -1), [colors.white, colors.HexColor("#FCF7F7")]),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#C9B1B1")),
                    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("BACKGROUND", (0, 1), (1, 1), colors.HexColor("#E7E7E7")),
                    ("BACKGROUND", (0, 4), (1, 4), colors.HexColor("#D9EAD3")),
                    ("FONTNAME", (0, 4), (1, 4), "Helvetica-Bold"),
                ]))

                colonne_gauche = Table([
                    [bloc_1],
                    [bloc_2],
                    [bloc_3],
                ], colWidths=[125 * mm])
                colonne_gauche.setStyle(TableStyle([
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]))

                bloc_graphique = Table([
                    [Paragraph("RÉSUMÉ VISUEL", style_bloc_titre)],
                    [graphique],
                ], colWidths=[70 * mm])
                bloc_graphique.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#173C5A")),
                    ("BACKGROUND", (0, 1), (0, 1), colors.white),
                    ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C5D3")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]))

                indicateurs_table = Table([
                    [Paragraph("Délai corrigé en heures", style_carte_label), Paragraph(f"{heures_corrigees:.2f} h", style_carte_valeur)],
                    [Paragraph("Heures consommées finales", style_carte_label), Paragraph(f"{heures_delai_consomme:.2f} h", style_carte_valeur)],
                    [Paragraph("Heures restantes", style_carte_label), Paragraph(f"{heures_restantes:.2f} h", style_carte_valeur)],
                    [Paragraph("Écart en heures", style_carte_label), Paragraph(f"{ecart_heures:.2f} h", style_carte_valeur)],
                    [Paragraph("Pourcentage d’avancement", style_carte_label), Paragraph(f"{ecart_pct:.1f} %", style_carte_valeur)],
                    [Paragraph("Valorisation financière finale", style_carte_label), Paragraph(f"{valorisation_finale:,.2f} €", style_carte_valeur_finale)],
                ], colWidths=largeur_blocs_droite)
                indicateurs_table.setStyle(TableStyle([
                    ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.white, colors.HexColor("#F6F9FC")]),
                    ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#D6E0EA")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("BACKGROUND", (0, 5), (1, 5), colors.HexColor("#D9EAD3")),
                ]))

                indicateurs_cles = Table([
                    [Paragraph("INDICATEURS CLÉS", style_bloc_titre)],
                    [indicateurs_table],
                ], colWidths=[70 * mm])
                indicateurs_cles.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#365F91")),
                    ("BACKGROUND", (0, 1), (0, 1), colors.white),
                    ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C5D3")),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]))

                colonne_droite = Table([
                    [bloc_graphique],
                    [indicateurs_cles],
                ], colWidths=[70 * mm])
                colonne_droite.setStyle(TableStyle([
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]))

                corps = Table([
                    [colonne_gauche, colonne_droite]
                ], colWidths=[128 * mm, 70 * mm])
                corps.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]))
                elements.append(corps)
                elements.append(Spacer(1, 4))

                footer_row_height = 18 * mm
                footer_split_height = 6.5 * mm

                taux_table = Table([
                    [Paragraph("TAUX HORAIRE", style_taux_titre)],
                    [Paragraph("55.00 €/h", style_taux_valeur)],
                ], colWidths=[30 * mm], rowHeights=[footer_split_height, footer_row_height - footer_split_height])
                taux_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EAF1F8")),
                    ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#B7C5D3")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]))

                footer_explication = Table([
                    [
                        Paragraph(
                            f"Valorisation financière finale = Écart en heures × 55 €/h<br/>{ecart_heures:.2f} h × 55 €/h = {valorisation_finale:,.2f} €",
                            style_bandeau,
                        )
                    ]
                ], colWidths=[168 * mm], rowHeights=[footer_row_height])
                footer_explication.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#FFF2CC")),
                    ("BOX", (0, 0), (0, 0), 0.7, colors.HexColor("#D6B656")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]))

                footer_table = Table([
                    [footer_explication, taux_table]
                ], colWidths=[168 * mm, 30 * mm], rowHeights=[footer_row_height])
                footer_table.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]))
                elements.append(footer_table)

                doc.build(elements)

                if graphique_tmp and os.path.exists(graphique_tmp):
                    try:
                        os.unlink(graphique_tmp)
                    except:
                        pass

                subprocess.run(["open", pdf_path])

            except Exception as e:
                if 'graphique_tmp' in locals() and graphique_tmp and os.path.exists(graphique_tmp):
                    try:
                        os.unlink(graphique_tmp)
                    except:
                        pass
                messagebox.showerror("Erreur rendement chantier", str(e))

    def _chemin_chantier_selectionne(self) -> Path | None:
            sel = self.tree.selection()
            if not sel:
                return None
            return Path(sel[0])

    def refresh_liste(self) -> None:
            self.lbl_path.config(text=f"Emplacement: {dossier_chantiers()}")
            for item in self.tree.get_children():
                self.tree.delete(item)

            d = dossier_chantiers()
            fichiers = sorted(d.glob("*.json"))

            for p in fichiers:
                try:
                    chantier = lire_json(p)
                    info = infos_chantier(chantier)
                    av = info["avancement"]
                    try:
                        av_txt = f"{float(av):.0f}%"
                    except Exception:
                        av_txt = str(av)

                    self.tree.insert(
                        "",
                        "end",
                        iid=str(p),
                        values=(info["nom"], info["client"], info["etat"], av_txt, info["debut"], info["fin"]),
                    )
                except Exception:
                    continue

    def _pr_path_and_hint(self) -> tuple[Path, str]:
            p = self._chemin_chantier_selectionne()
            if not p:
                raise ValueError("Sélectionne un chantier dans la liste.")
            dossier_chantier = p.parent / p.stem
            pr_path = dossier_chantier / "data" / "prix_de_revient.xlsx"
            if not pr_path.exists():
                raise FileNotFoundError(f"PR introuvable : {pr_path}")
            hint = pr_path.name
            return pr_path, hint

    def importer_bordereau(self) -> None:
            p = self._chemin_chantier_selectionne()
            if not p:
                messagebox.showwarning("Bordereau", "Sélectionne un chantier dans la liste.")
                return

            try:
                from app.bordereau import importer_bordereau_vso_xlsx
            except Exception as e:
                messagebox.showwarning("Bordereau", f"Import bordereau indisponible.\n{e}")
                return

            xlsx_path = filedialog.askopenfilename(
                title="Choisir le bordereau VSO (Excel)",
                filetypes=[("Excel", "*.xlsx;*.xlsm")],
            )
            if not xlsx_path:
                return

            dossier_chantier = p.parent / p.stem
            bordereau_xlsx = dossier_chantier / FICHIER_PV
            try:
                shutil.copy2(xlsx_path, bordereau_xlsx)
            except Exception as e:
                messagebox.showerror("Erreur", f"Impossible de copier le bordereau dans le chantier.\n{e}")
                return

            try:
                chantier = lire_json(p)
                chantier = importer_bordereau_vso_xlsx(xlsx_path, chantier)
                ecrire_json(p, chantier)
                self.refresh_liste()
                afficher_bordereau(self, chantier, "Bordereau (JSON)")
                messagebox.showinfo("Bordereau", f"Bordereau importé.\nCopie locale: {bordereau_xlsx}")
            except Exception as e:
                messagebox.showerror("Erreur", f"Import bordereau impossible.\n{e}")

    def prix_revient(self) -> None:
            p = self._chemin_chantier_selectionne()
            if not p:
                messagebox.showwarning("Prix de revient", "Sélectionne un chantier dans la liste.")
                return
            dossier_chantier = p.parent / p.stem
            try:
                open_pr(dossier_chantier)
            except Exception as e:
                messagebox.showerror("Prix de revient", str(e))

    def recherche_matiere(self) -> None:
            try:
                pr_path, hint = self._pr_path_and_hint()
                subprocess.run(["open", str(pr_path)], check=False)
                time.sleep(0.3)

                items = read_biblio_colA_openpyxl(pr_path, "Bibliothèque_Matière.xlsx")

                def on_pick(txt: str):
                    target = excel_find_first_empty_cell(hint, "Chiffrage", "P3:P12")
                    if not target:
                        messagebox.showwarning("Matière", "Zone P3:P12 pleine ou Excel pas prêt.")
                        return
                    excel_set_cell_value(hint, "Chiffrage", target, txt)

                popup_search_20(self, "Matière → Chiffrage (P3:P12)", items, on_pick)

            except Exception as e:
                messagebox.showerror("Matière", str(e))

    def recherche_mo(self) -> None:
            try:
                pr_path, hint = self._pr_path_and_hint()
                subprocess.run(["open", str(pr_path)], check=False)
                time.sleep(0.3)

                items = read_biblio_colA_openpyxl(pr_path, "Bibliothèque_MainOeuvre")

                def on_pick(txt: str):
                    target = excel_find_first_empty_cell(hint, "Chiffrage", "P17:P26")
                    if not target:
                        messagebox.showwarning("Main-d'œuvre", "Zone P17:P26 pleine ou Excel pas prêt.")
                        return
                    excel_set_cell_value(hint, "Chiffrage", target, txt)

                popup_search_20(self, "Main-d’œuvre → Chiffrage (P17:P26)", items, on_pick)

            except Exception as e:
                messagebox.showerror("Main-d'œuvre", str(e))

    def calcul_reca(self) -> None:
            import os
            from datetime import datetime
            from tkinter import messagebox

            p = self._chemin_chantier_selectionne()
            if not p:
                messagebox.showwarning("Calcul / Reca", "Sélectionne un chantier.")
                return

            dossier = self._dossier_chantier_selectionne()
            chemin_pr = dossier / "data" / "prix_de_revient.xlsx"

            if not chemin_pr.exists():
                messagebox.showwarning(
                    "Date du PR",
                    "Le fichier prix_de_revient.xlsx est introuvable."
                )
                return

            timestamp = os.path.getmtime(chemin_pr)
            date_modif = datetime.fromtimestamp(timestamp).strftime("%d/%m/%Y %H:%M:%S")

            messagebox.showinfo(
                "Date du PR",
                f"Dernier enregistrement du PR :\n{date_modif}\n\n"
                "⚠️ Si tu viens de modifier le PR :\n"
                "➡️ fais CMD + S dans Excel\n"
                "➡️ puis clique sur Calcul / Reca"
            )

            try:
                self.importer_pr_dans_etat()
                messagebox.showinfo(
                    "Calcul / Reca",
                    "Prix de revient importé dans l'état d'avancement."
                )
            except Exception as e:
                messagebox.showerror("Erreur", str(e))

    def _dossier_chantier_selectionne(self) -> Path:
            sel = self.tree.selection()
            if not sel:
                raise ValueError("Sélectionne un chantier dans la liste.")

            item = self.tree.item(sel[0])
            vals = item.get("values", [])
            chantier_sel = str(vals[0]).strip() if vals else ""

            base = dossier_chantiers()
            return base / chantier_sel

    def _dossier_elements_chantier(self) -> Path:
            dossier = self._dossier_chantier_selectionne() / "Photos"
            dossier.mkdir(parents=True, exist_ok=True)
            return dossier

    def _chemin_compteurs_elements(self, dossier_elements: Path) -> Path:
            return dossier_elements.parent / "compteurs.json"

    def _lire_compteurs_elements(self, dossier_elements: Path) -> dict:
            chemin = self._chemin_compteurs_elements(dossier_elements)
            if chemin.exists():
                compteurs = lire_json(chemin)
            else:
                compteurs = {"PH": 0, "PL": 0, "DS": 0}
                if dossier_elements.exists():
                    for fichier in dossier_elements.iterdir():
                        match = re.fullmatch(r"(PH|PL|DS)(\d+).*", fichier.stem.upper())
                        if match:
                            code, numero = match.groups()
                            compteurs[code] = max(compteurs.get(code, 0), int(numero))
            for code in ("PH", "PL", "DS"):
                try:
                    compteurs[code] = int(compteurs.get(code, 0))
                except (TypeError, ValueError):
                    compteurs[code] = 0
            return compteurs

    def _ecrire_compteurs_elements(self, dossier_elements: Path, compteurs: dict) -> None:
            ecrire_json(self._chemin_compteurs_elements(dossier_elements), compteurs)

    def _prochain_numero_element(self, dossier: Path, code: str) -> str:
            code = code.upper()
            compteurs = self._lire_compteurs_elements(dossier)
            return f"{code}{compteurs.get(code, 0) + 1:02d}"

    def _consommer_numero_element(self, dossier: Path, code: str) -> str:
            code = code.upper()
            compteurs = self._lire_compteurs_elements(dossier)
            compteurs[code] = compteurs.get(code, 0) + 1
            self._ecrire_compteurs_elements(dossier, compteurs)
            return f"{code}{compteurs[code]:02d}"

    def _valider_numero_element(self, dossier: Path, code: str, numero: str) -> None:
            code = code.upper()
            match = re.fullmatch(rf"{re.escape(code)}(\d+)", numero.upper())
            if not match:
                return
            compteurs = self._lire_compteurs_elements(dossier)
            compteurs[code] = max(compteurs.get(code, 0), int(match.group(1)))
            self._ecrire_compteurs_elements(dossier, compteurs)

    def importer_pr_dans_etat(self):
            dossier = self._dossier_chantier_selectionne()
            chantier_nom = dossier.name.strip().lower()
            chemin_pr = dossier / "data" / "prix_de_revient.xlsx"

            try:
                chemin_etat = next(dossier.glob("Etat_avancement*.xlsm"))
            except StopIteration:
               return

            if not chemin_pr.exists():
                return

            wb_pr = load_workbook(chemin_pr, data_only=True)
            ws_pr = wb_pr["Chiffrage"]

            wb_etat = load_workbook(chemin_etat, keep_vba=True)
            ws_etat = wb_etat["Bordereau"]
            nb_importes = 0

            def clean_article(val):
                if val is None:
                    return ""

                txt = str(val).strip().replace("\xa0", " ").replace(",", ".").lower()
                txt = re.sub(r"\s+", "", txt)
                if not txt:
                    return ""

                parts = []
                for part in txt.split("."):
                    if not part:
                        continue

                    match = re.fullmatch(r"(\d+)([a-z]+)?", part)
                    if match:
                        numero = str(int(match.group(1)))
                        suffixe = match.group(2) or ""
                        parts.append(numero + suffixe)
                        continue

                    cleaned = re.sub(r"[^0-9a-z]+", "", part)
                    if cleaned:
                        parts.append(cleaned)

                article = ".".join(parts)
                return article if any(c.isdigit() for c in article) else ""

            def cell_to_float(val):
                if isinstance(val, (int, float)):
                    return float(val)
                if val is None:
                    return 0.0
                txt = str(val).strip().replace("\xa0", " ").replace(" ", "").replace(",", ".")
                try:
                    return float(txt)
                except ValueError:
                    return 0.0

            pr_map = {}
            for row in range(3, ws_pr.max_row + 1):
                article = clean_article(ws_pr[f"B{row}"].value)
                if not article:
                    continue

                ligne_valeur = row + 27
                valeur = ws_pr[f"F{ligne_valeur}"].value

                if isinstance(valeur, (int, float)):
                    pr_map[article] = float(valeur)

            for row in range(24, ws_etat.max_row + 1):
                article = clean_article(ws_etat[f"B{row}"].value)
                if not article:
                    continue

                if article in pr_map:
                    prix = pr_map[article]
                    if chantier_nom == "001_chapelette":
                        quantite = cell_to_float(ws_etat[f"E{row}"].value)
                        montant = round(quantite * prix, 2)
                        ws_etat[f"H{row}"] = prix
                        ws_etat[f"J{row}"] = montant
                        ws_etat[f"I{row}"] = montant_en_lettres_fr(montant)
                    else:
                        ws_etat[f"L{row}"] = prix
                    nb_importes += 1

            wb_etat.save(chemin_etat)
            wb_pr.close()
            wb_etat.close()

            from tkinter import messagebox
            messagebox.showinfo("Import PR", f"{nb_importes} article(s) importé(s).")

    def ouvrir_chantier(self) -> None:
            p = self._chemin_chantier_selectionne()
            if not p:
                messagebox.showwarning("Chantier", "Sélectionne un chantier dans la liste.")
                return
            try:
                chantier = lire_json(p)
                if chantier.get("bordereau", {}).get("articles"):
                    afficher_bordereau(self, chantier, "Bordereau (JSON)")
                else:
                    messagebox.showinfo("Chantier", "Chantier ouvert. (Pas encore de bordereau dans ce chantier.)")
            except Exception as e:
                messagebox.showerror("Erreur", f"Impossible d'ouvrir le chantier.\n{e}")

    def dossier_du_chantier(self) -> None:
            p = self._chemin_chantier_selectionne()
            if not p:
                messagebox.showwarning("Chantier", "Sélectionne un chantier dans la liste.")
                return
            ouvrir_dossier(p.parent)

    def nouveau_chantier(self) -> None:
            win = tk.Toplevel(self)
            win.title("Nouveau chantier")
            win.geometry("820x260")
            win.resizable(False, False)

            client_var = tk.StringVar(value="")
            chantier_var = tk.StringVar(value="")
            adresse_var = tk.StringVar(value="")

            frame = ttk.Frame(win, padding=14)
            frame.grid(row=0, column=0, sticky="nsew")
            win.columnconfigure(0, weight=1)
            win.rowconfigure(0, weight=1)

            ttk.Label(frame, text="Nom du client").grid(row=0, column=0, sticky="w")
            e_client = ttk.Entry(frame, textvariable=client_var, width=90)
            e_client.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(2, 8))

            ttk.Label(frame, text="Nom du chantier").grid(row=2, column=0, sticky="w")
            e_chantier = ttk.Entry(frame, textvariable=chantier_var, width=90)
            e_chantier.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(2, 8))

            ttk.Label(frame, text="Adresse").grid(row=4, column=0, sticky="w")
            e_adresse = ttk.Entry(frame, textvariable=adresse_var, width=90)
            e_adresse.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(2, 12))

            def valider():
                nom_client = e_client.get().strip()
                nom_chantier = e_chantier.get().strip()
                adresse_chantier = e_adresse.get().strip()

                self.nom_client = nom_client
                self.nom_chantier = nom_chantier
                self.adresse_chantier = adresse_chantier

                if not nom_chantier:
                    messagebox.showwarning("Nouveau chantier", "Renseigne le nom du chantier.")
                    return

                nom_fichier = nom_chantier.replace("/", "_").replace("\\", "_")
                base = dossier_chantiers()
                json_path = base / f"{nom_fichier}.json"
                dossier_path = base / nom_fichier

                if json_path.exists() or dossier_path.exists():
                    messagebox.showwarning("Nouveau chantier", "Ce chantier existe déjà.")
                    return

                chantier = {
                    "chantier": nom_chantier,
                    "client": nom_client,
                    "adresse": adresse_chantier,
                    "etat": "Devis",
                    "avancement": 0,
                    "bordereau": {"source": {}, "articles": {}},
                }

                try:
                    dossier_path.mkdir(parents=True, exist_ok=False)
                    (dossier_path / "data").mkdir(exist_ok=True)
                    ecrire_json(json_path, chantier)
                    self.refresh_liste()
                    if self.tree.exists(str(json_path)):
                        self.tree.selection_set(str(json_path))
                        self.tree.focus(str(json_path))
                    win.destroy()
                    return
                except Exception as e:
                    messagebox.showerror("Nouveau chantier", f"Impossible de créer le chantier.\n{e}")
                    return

                win.destroy()

            btns = ttk.Frame(frame)
            btns.grid(row=6, column=0, columnspan=2, sticky="e")
            ttk.Button(btns, text="Annuler", command=win.destroy).pack(side="right")
            ttk.Button(btns, text="Valider", command=valider).pack(side="right", padx=(0, 8))

            frame.columnconfigure(0, weight=1)
            e_client.focus_set()
            win.grab_set()

    def modifier_chantier(self) -> None:
            messagebox.showinfo("Info", "Modifier chantier (à brancher)")

    def supprimer_chantier(self) -> None:
            messagebox.showinfo("Info", "Supprimer chantier (à brancher)")


    def _nom_chantier_selectionne(self) -> str | None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Chantier", "Sélectionne un chantier dans la liste.")
            return None
        vals = self.tree.item(sel[0]).get("values", [])
        nom = str(vals[0]).strip() if vals else ""
        if not nom:
            messagebox.showwarning("Chantier", "Nom de chantier introuvable.")
            return None
        return nom

    def _ouvrir_element_chantier(self, relatif: str, titre: str) -> None:
        nom = self._nom_chantier_selectionne()
        if not nom:
            return
        chemin = dossier_chantiers() / nom / relatif
        if not chemin.exists():
            messagebox.showerror(titre, f"Fichier ou dossier absent :\n{chemin}")
            return
        ouvrir_dossier(chemin)

    def dossier_administratif(self) -> None:
        self._ouvrir_element_chantier("Administratif", "Dossier administratif")

    def cahier_administratif(self) -> None:
        self._ouvrir_element_chantier("Cahier_administratif.pdf", "Cahier des charges administratif")

    def cahier_technique(self) -> None:
        self._ouvrir_element_chantier("Cahier_technique.pdf", "Cahier des charges technique")

    def postes_metre(self) -> None:
        self._ouvrir_element_chantier("Metre_detaille.pdf", "Postes / Métré")

    def cout_securite(self) -> None:
        self._ouvrir_element_chantier("Cout_securite.xlsx", "Coût de la sécurité")

    def formule_revision(self) -> None:
        self._ouvrir_element_chantier("Formule_révision.xlsm", "Formule de révision")

    def etat_avancement(self) -> None:
        nom = self._nom_chantier_selectionne()
        if not nom:
            return
        dossier = dossier_chantiers() / nom
        try:
            chemin = next(dossier.glob("Etat_avancement*.xlsm"))
        except StopIteration:
            messagebox.showerror("État d'avancement", f"Fichier Etat_avancement*.xlsm introuvable :\n{dossier}")
            return
        ouvrir_dossier(chemin)

    def importer_photos_sanitaire(self) -> None:
        nom = self._nom_chantier_selectionne()
        if not nom:
            messagebox.showerror("Import photos", "Aucun chantier sélectionné.")
            return

        dossier_chantier = dossier_chantiers() / nom
        if not dossier_chantier.exists():
            messagebox.showerror("Import photos", f"Dossier chantier introuvable :\n{dossier_chantier}")
            return

        dossier_elements = dossier_chantier / "Photos"
        dossier_elements.mkdir(parents=True, exist_ok=True)

        fichiers = filedialog.askopenfilenames(
            title="Importer des photos sanitaires",
            initialdir=dossier_elements,
            filetypes=(
                ("Images", "*.jpg *.jpeg *.png *.heic"),
                ("Tous les fichiers", "*.*"),
            ),
        )
        if not fichiers:
            return

        extensions_autorisees = {".jpg", ".jpeg", ".png", ".heic"}
        nb_importees = 0
        for fichier in fichiers:
            source = Path(fichier)
            if source.suffix.lower() not in extensions_autorisees:
                continue
            numero = self._consommer_numero_element(dossier_elements, "PH")
            shutil.copy2(source, dossier_elements / f"{numero}_Photo{source.suffix.lower()}")
            nb_importees += 1

        messagebox.showinfo(
            "Import photos",
            f"{nb_importees} élément(s) ajouté(s) dans la liste Photos :\n{dossier_elements}",
        )

    def generer_plan_depuis_photo(self) -> None:
        try:
            import cv2
        except ImportError:
            messagebox.showerror(
                "Photo en plan",
                "OpenCV est nécessaire pour générer un plan.\nInstalle opencv-python.",
            )
            return

        nom = self._nom_chantier_selectionne()
        if not nom:
            messagebox.showerror("Photo en plan", "Aucun chantier sélectionné.")
            return

        dossier_chantier = dossier_chantiers() / nom
        dossier_photos = dossier_chantier / "Photos"
        dossier_plans = dossier_chantier / "Plans"

        if not dossier_photos.exists():
            messagebox.showerror("Photo en plan", f"Dossier Photos introuvable :\n{dossier_photos}")
            return

        reponse = messagebox.askquestion(
            "Choix affichage",
            "Voulez-vous voir :\n\nOui = Photo\nNon = Plan"
        )

        if reponse == "yes":
            photo_path = filedialog.askopenfilename(
                title="Choisir une photo sanitaire",
                initialdir=dossier_photos,
                filetypes=(
                    ("Images", "*.jpg *.jpeg *.png *.heic"),
                    ("Tous les fichiers", "*.*"),
                ),
            )
            if photo_path:
                self._afficher_plan(Path(photo_path), mode_affichage="photo")
            return

        if reponse == "no":
            dossiers_plans = [d for d in (dossier_plans, dossier_photos) if d.exists()]
            fichiers_plans = [
                fichier
                for dossier in dossiers_plans
                for fichier in dossier.iterdir()
                if fichier.is_file()
                and fichier.suffix.lower() == ".png"
                and ("plan" in fichier.stem.lower() or fichier.stem.upper().startswith("PL"))
            ]
            if not fichiers_plans:
                messagebox.showinfo("Photo en plan", "Aucun plan disponible, générez-en un d’abord.")
                return
            plan_path = filedialog.askopenfilename(
                title="Choisir un plan généré",
                initialdir=dossier_plans if dossier_plans.exists() else dossier_photos,
                filetypes=(
                    ("Plans", "*.png"),
                    ("Tous les fichiers", "*.*"),
                ),
            )
            if plan_path:
                self._afficher_plan(Path(plan_path))
            return

        photo_path = filedialog.askopenfilename(
            title="Choisir une photo sanitaire",
            initialdir=dossier_photos,
            filetypes=(
                ("Images", "*.jpg *.jpeg *.png *.heic"),
                ("Tous les fichiers", "*.*"),
            ),
        )
        if not photo_path:
            return

        source = Path(photo_path)
        image = cv2.imread(str(source))
        if image is None:
            messagebox.showerror("Photo en plan", f"Image illisible par OpenCV :\n{source}")
            return

        gris = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
        flou = cv2.GaussianBlur(gris, (5, 5), 0)

        # contours modérés, sans dilatation agressive
        contours = cv2.Canny(flou, 50, 150)

        nombre_labels, labels, stats, _ = cv2.connectedComponentsWithStats(contours, connectivity=8)
        contours_nettoyes = contours.copy()
        contours_nettoyes[:] = 0
        for label in range(1, nombre_labels):
            aire = stats[label, cv2.CC_STAT_AREA]
            if aire >= 25:
                contours_nettoyes[labels == label] = 255
        contours = contours_nettoyes

        # fond blanc
        plan = 255 - contours

        numero_plan = self._consommer_numero_element(dossier_photos, "PL")
        sortie = dossier_photos / f"{numero_plan}_Plan.png"
        cv2.imwrite(str(sortie), plan)
        messagebox.showinfo("Photo en plan", f"Plan généré :\n{sortie}")
        self._afficher_plan(sortie)

    def ouvrir_aide(self) -> None:
        existing = getattr(self, "_help_window", None)
        if existing and existing.winfo_exists():
            existing.deiconify()
            existing.lift()
            existing.focus_force()
            return

        win = tk.Toplevel(self)
        self._help_window = win
        win.title("Aide / Mode d’emploi - Horizon Chantier")
        win.geometry("900x600")
        win.minsize(820, 520)
        win.transient(self)
        topmost_var = tk.BooleanVar(value=True)

        def appliquer_toujours_visible() -> None:
            try:
                win.attributes("-topmost", topmost_var.get())
            except Exception:
                pass

        def fermer() -> None:
            self._help_window = None
            win.destroy()

        win.protocol("WM_DELETE_WINDOW", fermer)
        appliquer_toujours_visible()

        header = ttk.Frame(win, padding=(18, 16, 18, 10))
        header.pack(fill="x")

        ttk.Label(
            header,
            text="Aide / Mode d’emploi - Horizon Chantier",
            font=("Helvetica", 20, "bold"),
            foreground="#163A59",
        ).pack(anchor="w")

        ttk.Label(
            header,
            text="Choisir le guide à afficher puis suivre les consignes sans modifier les formules Excel.",
            font=("Helvetica", 10),
            foreground="#4F6475",
        ).pack(anchor="w", pady=(4, 0))

        zone_choix = ttk.Frame(header)
        zone_choix.pack(anchor="w", pady=(10, 0))
        ttk.Label(zone_choix, text="Aide :", font=("Helvetica", 10, "bold")).pack(side="left", padx=(0, 8))
        aide_var = tk.StringVar(value="Mode d’emploi")
        choix_aide = ttk.Combobox(
            zone_choix,
            textvariable=aide_var,
            values=["Mode d’emploi", "Dépannage PR"],
            state="readonly",
            width=18,
        )
        choix_aide.pack(side="left")

        ttk.Separator(win).pack(fill="x")

        corps = ttk.Frame(win, padding=(14, 12, 14, 8))
        corps.pack(fill="both", expand=True)
        corps.columnconfigure(0, weight=1)
        corps.rowconfigure(0, weight=1)

        texte = tk.Text(
            corps,
            wrap="word",
            font=("Helvetica", 11),
            relief="flat",
            bd=0,
            padx=22,
            pady=18,
            spacing1=2,
            spacing3=7,
            background="#FFFFFF",
            foreground="#1E1E1E",
            insertwidth=0,
        )
        texte.grid(row=0, column=0, sticky="nsew")

        scroll = ttk.Scrollbar(corps, orient="vertical", command=texte.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        texte.configure(yscrollcommand=scroll.set)

        texte.tag_configure("titre", font=("Helvetica", 19, "bold"), foreground="#163A59", spacing3=14)
        texte.tag_configure("intro", font=("Helvetica", 11), foreground="#405261", spacing3=10)
        texte.tag_configure("section", font=("Helvetica", 14, "bold"), foreground="#1F4E79", spacing1=14, spacing3=8)
        texte.tag_configure("texte", font=("Helvetica", 11), foreground="#1E1E1E", spacing3=6)
        texte.tag_configure("liste", font=("Helvetica", 11), foreground="#1E1E1E", lmargin1=22, lmargin2=42, spacing3=4)
        texte.tag_configure("regle", font=("Helvetica", 12, "bold"), foreground="#8A1C1C", background="#FFF3CD", spacing1=8, spacing3=10, lmargin1=10, lmargin2=10)
        texte.tag_configure("formule", font=("Courier", 11, "bold"), foreground="#163A59", spacing3=4, lmargin1=22, lmargin2=42)
        texte.tag_configure("ok", font=("Helvetica", 11, "bold"), foreground="#1E6B34", spacing3=4)
        texte.tag_configure("attention", font=("Helvetica", 11, "bold"), foreground="#9C4F00", spacing3=4)
        texte.tag_configure("danger", font=("Helvetica", 11, "bold"), foreground="#B42318", spacing3=4)
        texte.tag_configure("aide", font=("Helvetica", 11, "bold"), foreground="#5B3F99", spacing3=4)
        texte.tag_configure("fin", font=("Helvetica", 10, "italic"), foreground="#4F6475", spacing1=8, spacing3=10)

        contenu_mode_emploi = [
            ("titre", "Mode d’emploi complet\n"),
            ("intro", "Cette fenêtre est prévue pour qu’un collègue perdu clique sur AIDE et sache quoi faire, dans quel ordre, et surtout ce qu’il ne faut jamais modifier.\n"),
            ("regle", "🎯 RÈGLE PRINCIPALE : si la cellule n’est pas gris clair, on ne touche pas.\n"),
            ("liste", "⚠️ Une cellule blanche, calculée ou décorative ne doit pas être modifiée.\n"),
            ("liste", "❌ Ne jamais corriger un résultat en touchant une formule.\n"),
            ("liste", "✅ En cas de doute: arrêter, enregistrer, fermer Excel si nécessaire, puis relire ce guide.\n"),

            ("section", "\n🧱 1. Créer un chantier\n"),
            ("liste", "✅ Sélectionner la fonction Nouveau chantier.\n"),
            ("liste", "✅ Renseigner les informations de base du chantier.\n"),
            ("liste", "✅ Vérifier que le dossier du chantier a bien été créé.\n"),
            ("liste", "🔍 Le logiciel a besoin de ce dossier pour retrouver les fichiers Excel et produire les documents ensuite.\n"),

            ("section", "\n🔍 2. Importer manuellement les fichiers Excel dans le dossier chantier\n"),
            ("liste", "✅ Une fois le chantier créé, copier manuellement dans le dossier chantier les fichiers Excel nécessaires au chantier.\n"),
            ("liste", "✅ Les fichiers courants sont notamment: prix de revient, état d’avancement, délai, révision, avenants et documents de calcul associés.\n"),
            ("liste", "⚠️ Les noms de fichiers et la structure du dossier doivent rester cohérents avec ce que le logiciel attend.\n"),
            ("liste", "❌ Ne pas renommer ou déplacer un fichier utilisé par le logiciel sans raison précise.\n"),

            ("section", "\n🟨 3. Fonctionnement du PR\n"),
            ("texte", "Le PR est le fichier Prix de revient. Il sert de base pour les prix, les vérifications et certaines injections dans l’état d’avancement.\n"),
            ("liste", "✅ Ouvrir le PR avec le bouton Prix de revient.\n"),
            ("liste", "✅ Encoder uniquement dans les cellules gris clair prévues à cet effet.\n"),
            ("liste", "⚠️ Enregistrer Excel après toute modification.\n"),
            ("liste", "❌ Ne jamais modifier une formule pour forcer un résultat.\n"),

            ("section", "\n✅ 4. Vérifier PR\n"),
            ("texte", "Le bouton Vérifier PR sert à contrôler la cohérence des calculs du fichier PR.\n"),
            ("liste", "✅ À utiliser après encodage et après enregistrement du fichier Excel.\n"),
            ("liste", "🔍 Si une erreur apparaît, il faut corriger la donnée d’entrée dans le PR, pas le résultat calculé ailleurs.\n"),
            ("liste", "⚠️ Si Excel est encore ouvert et que les données n’ont pas été enregistrées, la vérification peut porter sur une ancienne version du fichier.\n"),

            ("section", "\n🟩 5. Importer PR\n"),
            ("texte", "Dans Horizon Chantier, l’import PR se fait via le bouton Calcul / Reca.\n"),
            ("liste", "✅ Ouvrir le PR, encoder ce qui doit l’être, puis enregistrer.\n"),
            ("liste", "✅ Lancer Vérifier PR si nécessaire.\n"),
            ("liste", "✅ Ensuite lancer Calcul / Reca pour importer les données utiles du PR et recalculer ce qui doit l’être.\n"),
            ("liste", "⚠️ Si un fichier est verrouillé ou occupé, fermer Excel puis relancer l’action.\n"),

            ("section", "\n🟨 6. Encoder l’état d’avancement\n"),
            ("liste", "✅ Ouvrir le fichier État d’avancement depuis le bouton prévu.\n"),
            ("liste", "✅ Encoder uniquement les cellules gris clair prévues pour la période en cours.\n"),
            ("liste", "✅ Enregistrer le fichier avant de revenir dans Horizon Chantier.\n"),
            ("liste", "❌ Ne pas écrire dans une cellule calculée pour corriger un total manuellement.\n"),

            ("section", "\n✅ 7. Recalculer\n"),
            ("texte", "Après encodage, le recalcul permet de mettre à jour les colonnes et montants calculés.\n"),
            ("liste", "✅ Utiliser Calcul état pour recalculer l’état d’avancement.\n"),
            ("liste", "✅ Utiliser Clôturer état uniquement quand la période doit être clôturée et reportée dans le cumulé.\n"),
            ("liste", "⚠️ Si le calcul ne prend pas, vérifier que le fichier Excel est enregistré et, si nécessaire, fermé.\n"),

            ("section", "\n🟦 8. Pilotage chantier\n"),
            ("texte", "Le pilotage chantier génère une lecture synthétique du marché, du réalisé, de la production cumulée, du reste à facturer et de l’avancement.\n"),
            ("liste", "✅ À lancer uniquement après encodage correct et recalcul.\n"),
            ("liste", "🔍 Le PDF de pilotage est une sortie de lecture. La source de vérité reste Excel.\n"),

            ("section", "\n🟪 9. Pilotage délai\n"),
            ("texte", "Le pilotage délai sert à suivre le délai corrigé, le délai consommé, les jours restants et les écarts.\n"),
            ("liste", "✅ Utiliser ce bouton lorsque le fichier délai est à jour et enregistré.\n"),
            ("liste", "⚠️ Si le résultat paraît faux, vérifier d’abord les données du fichier délai.\n"),

            ("section", "\n✅ 10. Rendement\n"),
            ("texte", "Le bouton Rendements donne une lecture synthétique du rendement chantier.\n"),
            ("liste", "✅ Il permet d’évaluer les heures consommées, corrigées, restantes et les écarts utiles au suivi.\n"),
            ("liste", "🔍 Comme pour les autres documents, le résultat dépend entièrement de la qualité des données Excel de départ.\n"),

            ("section", "\n❌ 11. Erreurs fréquentes\n"),
            ("liste", "❌ Modifier une formule pour corriger rapidement un chiffre.\n"),
            ("liste", "❌ Encoder dans une cellule qui n’est pas gris clair.\n"),
            ("liste", "❌ Oublier d’enregistrer Excel avant une vérification, un import ou un calcul.\n"),
            ("liste", "❌ Lancer plusieurs fois une action sans contrôler les données d’entrée.\n"),
            ("liste", "❌ Travailler sur le mauvais chantier sélectionné dans la liste.\n"),
            ("liste", "❌ Croire que le PDF doit être corrigé manuellement alors que la vraie correction doit se faire dans Excel.\n"),

            ("section", "\n🆘 12. Quoi faire en cas de problème\n"),
            ("liste", "🆘 Arrêter les manipulations manuelles hasardeuses.\n"),
            ("liste", "🔍 Identifier le chantier concerné et le bouton utilisé.\n"),
            ("liste", "⚠️ Vérifier immédiatement si Excel est ouvert, non enregistré ou verrouillé.\n"),
            ("liste", "✅ Enregistrer les fichiers Excel puis fermer Excel si le logiciel doit reprendre la main.\n"),
            ("liste", "✅ Relancer une seule fois l’action.\n"),
            ("liste", "❌ Si le problème persiste, ne pas toucher aux formules pour forcer le résultat.\n"),
            ("liste", "🆘 Remonter le problème avec le nom du chantier, l’étape bloquante et le message vu à l’écran.\n"),

            ("section", "\n🎯 Rappel final\n"),
            ("ok", "✅ Bon réflexe: encoder dans les cellules gris clair, enregistrer Excel, puis utiliser Horizon Chantier.\n"),
            ("danger", "❌ Mauvais réflexe: corriger un total à la main dans une cellule calculée.\n"),
            ("aide", "🆘 En cas de doute: revenir dans cette aide avant de continuer.\n"),
            ("fin", "\nFin du mode d’emploi.\n"),
        ]

        contenu_depannage_pr = [
            ("titre", "PR (PRIX DE REVIENT) - FORMULES & DÉPANNAGE\n"),
            ("intro", "Cette aide rappelle les formules clés du PR et les points de contrôle à ne jamais casser.\n"),
            ("regle", "RÈGLE : Si la cellule n’est pas gris clair → TU NE TOUCHES PAS\n"),

            ("section", "\nMATIÈRE (P13)\n"),
            ("formule", "=SIERREUR(SOMME(P3:P11)/P12;0)\n"),

            ("section", "\nMAIN-D’ŒUVRE (P26)\n"),
            ("formule", "=SIERREUR(SOMME(P16:P24)/P25;0)\n"),

            ("section", "\nRÉCAPITULATIF\n"),
            ("formule", "C28 = P13\n"),
            ("formule", "C29 = P26\n"),
            ("formule", "C30 = C28 + C29\n"),

            ("section", "\nPRIX DE VENTE\n"),
            ("formule", "J28 = C30 * F28\n"),
            ("formule", "J29 = (C30 + J28) * F29\n"),
            ("formule", "F30 = C30 + J28 + J29\n"),
            ("formule", "F32 = F30 * (1 + F31)\n"),

            ("section", "\nLISTES DÉROULANTES\n"),
            ("texte", "Si la flèche disparaît :\n"),
            ("liste", "1. Données\n"),
            ("liste", "2. Validation des données\n"),
            ("liste", "3. Autoriser : Liste\n"),
            ("texte", "\nSource :\n"),
            ("formule", "Matière -> Bibliothèque_Matière!A2:A500\n"),
            ("formule", "Main d’œuvre -> Bibliothèque_MainOeuvre!A2:A500\n"),

            ("section", "\nIMPORTANT\n"),
            ("danger", "Ne jamais modifier les formules\n"),
            ("fin", "\nFin de l’aide PR.\n"),
        ]

        def afficher_aide(*_):
            texte.configure(state="normal")
            texte.delete("1.0", "end")

            if aide_var.get() == "Dépannage PR":
                contenu = contenu_depannage_pr
            else:
                contenu = contenu_mode_emploi

            for tag, bloc in contenu:
                texte.insert("end", bloc, tag)

            texte.configure(state="disabled")
            texte.yview_moveto(0)

        choix_aide.bind("<<ComboboxSelected>>", afficher_aide)
        afficher_aide()

        footer = ttk.Frame(win, padding=(14, 0, 14, 14))
        footer.pack(fill="x")
        ttk.Checkbutton(
            footer,
            text="Toujours visible",
            variable=topmost_var,
            command=appliquer_toujours_visible,
        ).pack(side="left")
        ttk.Button(footer, text="Fermer", command=fermer).pack(side="right")

if __name__ == "__main__":
    app = HorizonSanitaireApp()
    app.mainloop()
