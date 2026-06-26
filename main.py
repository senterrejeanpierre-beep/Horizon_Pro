#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import json
import subprocess
import shutil
import re
import math
import os
import platform
import time
import unicodedata
import tkinter as tk
import sys

from copy import copy
from datetime import datetime
from pathlib import Path

os.environ["LANG"] = "fr_FR.UTF-8"
os.environ["LC_ALL"] = "fr_FR.UTF-8"

sys.path.insert(0, str(Path(__file__).resolve().parent))

from tkinter import filedialog, messagebox, simpledialog, ttk

from openpyxl import load_workbook

from PIL import Image, ImageDraw, ImageTk

APP_NAME = "Horizon Pro"


def _racine_application() -> Path:
    return Path(__file__).resolve().parent


def _systeme_exploitation() -> str:
    return platform.system().lower()


def _est_macos() -> bool:
    return _systeme_exploitation() == "darwin"


def _est_windows() -> bool:
    return _systeme_exploitation() == "windows"


def _ouvrir_path(path: str | Path) -> None:
    chemin = Path(path)
    if _est_macos():
        subprocess.run(["open", str(chemin)], check=False)
    elif _est_windows():
        os.startfile(str(chemin))
    else:
        subprocess.run(["xdg-open", str(chemin)], check=False)


def _ouvrir_path_detache(path: str | Path) -> None:
    chemin = Path(path)
    if _est_macos():
        subprocess.Popen(["open", str(chemin)])
    elif _est_windows():
        os.startfile(str(chemin))
    else:
        subprocess.Popen(["xdg-open", str(chemin)])


def _commande_ghostscript() -> str:
    candidats = []
    if _est_macos():
        candidats.extend(("/usr/local/bin/gs", "/opt/homebrew/bin/gs", "gs"))
    elif _est_windows():
        candidats.extend(("gswin64c", "gswin32c", "gs"))
    else:
        candidats.append("gs")

    for candidat in candidats:
        chemin = Path(candidat)
        if chemin.is_absolute() and chemin.exists():
            return str(chemin)
        trouve = shutil.which(candidat)
        if trouve:
            return trouve
    return candidats[0]

def choisir_taille(parent=None):
    choix = tk.StringVar(value="moyen")

    fenetre_choix = tk.Toplevel(parent)
    fenetre_choix.title("Taille du dessin")
    fenetre_choix.transient(parent)
    fenetre_choix.grab_set()

    ttk.Radiobutton(fenetre_choix, text="Petit", variable=choix, value="petit").pack(anchor="w", padx=16, pady=(12, 4))
    ttk.Radiobutton(fenetre_choix, text="Moyen", variable=choix, value="moyen").pack(anchor="w", padx=16, pady=4)
    ttk.Radiobutton(fenetre_choix, text="Grand", variable=choix, value="grand").pack(anchor="w", padx=16, pady=4)
    ttk.Button(fenetre_choix, text="OK", command=fenetre_choix.destroy).pack(padx=16, pady=(8, 12))

    fenetre_choix.wait_window()
    return choix.get()


def _texte_cellule(valeur) -> str:
    return str(valeur or "").strip()


def _echapper_applescript(valeur: str) -> str:
    return str(valeur).replace("\\", "\\\\").replace('"', '\\"')


def _extraire_metre_depuis_canvas(canvas_source) -> tuple[str, dict[str, str]]:
    textes_principaux = []
    for item_id in canvas_source.find_all():
        tags = set(canvas_source.gettags(item_id))
        if "grille" in tags or "infos_cotes_3d" in tags:
            continue
        if canvas_source.type(item_id) == "text":
            texte = canvas_source.itemcget(item_id, "text").strip()
            if texte:
                textes_principaux.append(texte)

    texte_infos = ""
    for item_id in canvas_source.find_withtag("infos_cotes_3d"):
        if canvas_source.type(item_id) == "text":
            texte_infos = canvas_source.itemcget(item_id, "text")
            break

    valeurs = {}
    for libelle in ("Longueur", "Hauteur", "Profondeur", "Surface", "Volume"):
        match = re.search(rf"{libelle}\s*:\s*([^\n]+)", texte_infos)
        valeurs[libelle] = match.group(1).strip().replace(".", ",") if match else ""

    if len(textes_principaux) > 1:
        raise ValueError("Plusieurs textes métier trouvés dans le canvas.")

    texte_principal = textes_principaux[0] if textes_principaux else ""
    return texte_principal, valeurs


def _lignes_donnees_metre(ws) -> list[int]:
    lignes = []
    for ligne in range(1, ws.max_row):
        if (
            _texte_cellule(ws.cell(ligne, 2).value) == "Définition"
            and _texte_cellule(ws.cell(ligne, 3).value) == "Longueur"
            and _texte_cellule(ws.cell(ligne, 4).value) == "Hauteur"
            and _texte_cellule(ws.cell(ligne, 5).value) == "Profondeur"
            and _texte_cellule(ws.cell(ligne, 6).value) == "Surface"
            and _texte_cellule(ws.cell(ligne, 7).value) == "Volume"
        ):
            lignes.append(ligne + 2)
    return lignes


def _ligne_destination_metre(chemin: Path, texte_principal: str) -> tuple[str, int]:
    wb = load_workbook(chemin, data_only=True)
    ws = wb.active
    try:
        lignes = _lignes_donnees_metre(ws)
        texte_normalise = texte_principal.strip()

        for ligne in lignes:
            if _texte_cellule(ws.cell(ligne, 2).value) == texte_normalise:
                return ws.title, ligne

        for ligne in lignes:
            if not _texte_cellule(ws.cell(ligne, 2).value):
                return ws.title, ligne
    finally:
        wb.close()

    raise ValueError("Aucun bloc libre trouvé dans Metre_detaille.xlsx.")


def importer_canvas_vers_metre_detaille(canvas_source, dossier_chantier: Path) -> int:
    texte_principal, valeurs = _extraire_metre_depuis_canvas(canvas_source)
    if not texte_principal:
        raise ValueError("Texte principal introuvable dans le canvas.")

    chemin = Path(dossier_chantier) / "Metre_detaille.xlsx"
    if not chemin.exists():
        raise FileNotFoundError(f"Fichier introuvable : {chemin}")

    feuille, ligne = _ligne_destination_metre(chemin, texte_principal)
    if not _est_macos():
        wb = load_workbook(chemin)
        try:
            ws = wb[feuille]
            ws[f"B{ligne}"] = texte_principal
            ws[f"C{ligne}"] = valeurs["Longueur"]
            ws[f"D{ligne}"] = valeurs["Hauteur"]
            ws[f"E{ligne}"] = valeurs["Profondeur"]
            ws[f"F{ligne}"] = valeurs["Surface"]
            ws[f"G{ligne}"] = valeurs["Volume"]
            wb.save(chemin)
        finally:
            wb.close()
        return ligne

    commandes = [
        f'set value of range "B{ligne}" to "{_echapper_applescript(texte_principal)}"',
        f'set value of range "C{ligne}" to "{_echapper_applescript(valeurs["Longueur"])}"',
        f'set value of range "D{ligne}" to "{_echapper_applescript(valeurs["Hauteur"])}"',
        f'set value of range "E{ligne}" to "{_echapper_applescript(valeurs["Profondeur"])}"',
        f'set value of range "F{ligne}" to "{_echapper_applescript(valeurs["Surface"])}"',
        f'set value of range "G{ligne}" to "{_echapper_applescript(valeurs["Volume"])}"',
    ]
    script = "\n".join([
        'tell application "Microsoft Excel"',
        'set etape to "1. lancement Excel"',
        'try',
        'log etape',
        'launch',
        'set etape to "2. ouverture workbook"',
        'log etape',
        'set display alerts to false',
        f'set classeur to open workbook workbook file name "{_echapper_applescript(str(chemin))}"',
        'set etape to "3. sélection worksheet"',
        'log etape',
        'tell classeur',
        f'tell worksheet "{_echapper_applescript(feuille)}"',
        'set etape to "4. écriture cellules"',
        'log etape',
        *commandes,
        'end tell',
        'end tell',
        'set etape to "5. sauvegarde"',
        'log etape',
        'save classeur',
        'set etape to "6. fermeture"',
        'log etape',
        'close classeur saving no',
        'set display alerts to true',
        'on error errMsg number errNum',
        'try',
        'set display alerts to true',
        'end try',
        'error ("Instruction AppleScript échouée : " & etape & " — " & errMsg) number errNum',
        'end try',
        'end tell',
    ])
    print(script)
    resultat = subprocess.run(
        ["osascript", "-e", script],
        capture_output=True,
        text=True
    )

    print("CODE RETOUR :", resultat.returncode)
    print("STDOUT :", resultat.stdout)
    print("STDERR :", resultat.stderr)
    if resultat.returncode != 0:
        raise RuntimeError(resultat.stderr.strip() or "Erreur AppleScript")
    return ligne

def imprimer_canvas(canvas_source, titre_sanitaire: str = "HORIRON_Sanitaire", parent=None):
    import tempfile
    import os
    from datetime import datetime
    from pathlib import Path
    from PIL import Image, ImageTk

    parent_fenetre = parent or canvas_source.winfo_toplevel()
    choix_taille = choisir_taille(parent_fenetre)
    FACTEUR_TAILLE = {"petit": 0.45, "moyen": 0.60, "grand": 0.75}.get(choix_taille, 0.45)

    fenetre = tk.Toplevel(parent_fenetre)
    fenetre.title("Impression sanitaire")
    
    largeur_page = 1123
    hauteur_page = 794
    marge = 42

    feuille = tk.Canvas(
        fenetre,
        width=largeur_page,
        height=hauteur_page,
        bg="white",
        highlightthickness=1,
        highlightbackground="#bdbdbd"
    )
    feuille.pack(padx=16, pady=16)

    # ================= HEADER =================

    header_y = 110
    header_h = 76

    # fond
    feuille.create_rectangle(
        marge,
        header_y,
        largeur_page - marge,
        header_y + header_h,
        fill="#E9EEF5",
        outline="#C7D0DD"
    )

    # LOGO
    logo_path = str(dossier_base() / "logo_jt_bati.png")

    if os.path.exists(logo_path):
        logo_img = Image.open(logo_path)
        logo_img.thumbnail((150, 70))
        logo_tk = ImageTk.PhotoImage(logo_img)
        feuille.logo = logo_tk

        feuille.create_image(
            marge,
            30,
           image=logo_tk,
           anchor="w"
    )

    # 👉 DONNÉES (TEMPORAIRE POUR TEST)
    numero_chantier = "001"
    nom_chantier = "Porche Blanmont"

    # TITRE PRINCIPAL (gauche-centre)
    feuille.create_text(
        largeur_page / 2 - 120,
        header_y + header_h / 2,
        text=APP_NAME,
        font=("Helvetica", 18, "bold"),
        fill="#000000",
        anchor="w"
    )

    # NOM CHANTIER (centre-droit)
    feuille.create_text(
        largeur_page / 2 + 80,
        header_y + header_h / 2,
        text=f"{numero_chantier}_{nom_chantier}",
        font=("Helvetica", 18),
        fill="#000000",
        anchor="w"
    )

    # DATE (droite)
    feuille.create_text(
        largeur_page - marge - 20,
        header_y + header_h / 2,
        text=time.strftime("%d/%m/%Y"),
        anchor="e",
        font=("Helvetica", 18),
        fill="#000000"
    )

    

    def redessiner_canvas_impression():
        canvas_source.update_idletasks()
        items = []
        for item in canvas_source.find_withtag("dessin_3d"):
            tags = set(canvas_source.gettags(item))
            if "grille" in tags or "infos_cotes_3d" in tags:
                continue
            if canvas_source.type(item) not in ("line", "polygon"):
                continue
            items.append(item)

        if not items:
            return

        bbox = canvas_source.bbox(*items)
        if not bbox:
            return

        x1, y1, x2, y2 = bbox
        largeur_dessin = max(1, x2 - x1)
        hauteur_dessin = max(1, y2 - y1)
        scale_x = (zone_dessin_l - 20) / largeur_dessin
        scale_y = (zone_h - 20) / hauteur_dessin
        scale = min(scale_x, scale_y) * FACTEUR_TAILLE
        offset_x = zone_dessin_x + (zone_dessin_l - largeur_dessin * scale) / 2
        offset_y = zone_y + (zone_h - hauteur_dessin * scale) / 2
        lignes_deja_dessinees = set()

        for item in items:
            coords = canvas_source.coords(item)
            coords_feuille = []
            for index, coord in enumerate(coords):
                if index % 2 == 0:
                    coords_feuille.append(offset_x + (coord - x1) * scale)
                else:
                    coords_feuille.append(offset_y + (coord - y1) * scale)

            type_item = canvas_source.type(item)
            couleur = canvas_source.itemcget(item, "fill") or canvas_source.itemcget(item, "outline") or "black"
            largeur_trait = max(1, int(float(canvas_source.itemcget(item, "width") or 1)))

            if type_item == "line":
                if len(coords_feuille) == 4:
                    x1_ligne, y1_ligne, x2_ligne, y2_ligne = coords_feuille
                    ligne = tuple(sorted([(x1_ligne, y1_ligne), (x2_ligne, y2_ligne)]))
                    if ligne in lignes_deja_dessinees:
                        continue
                    lignes_deja_dessinees.add(ligne)
                smooth = canvas_source.itemcget(item, "smooth")
                feuille.create_line(*coords_feuille, fill=couleur, width=largeur_trait, smooth=smooth)
            elif type_item == "polygon":
                couleur = canvas_source.itemcget(item, "outline") or couleur
                points = list(zip(coords_feuille[0::2], coords_feuille[1::2]))
                if points:
                    feuille.create_line(*(coords_feuille + [points[0][0], points[0][1]]), fill=couleur, width=largeur_trait)
        items_texte = canvas_source.find_all()
        x_texte = zone_dessin_x + zone_dessin_l / 2
        y_texte = offset_y + hauteur_dessin * scale + 35
        for item in items_texte:
            tags = set(canvas_source.gettags(item))
            if "grille" in tags or "infos_cotes_3d" in tags:
                continue
            if canvas_source.type(item) == "text":
                texte = canvas_source.itemcget(item, "text")
                police_texte = ("Helvetica", 22, "bold")
                feuille.create_text(
                    x_texte,
                    y_texte,
                    text=texte,
                    anchor="center",
                    font=police_texte
                )

    def texte_dimensions_canvas():
        for item_id in canvas_source.find_withtag("infos_cotes_3d"):
            if canvas_source.type(item_id) == "text":
                texte = canvas_source.itemcget(item_id, "text")
                if texte:
                    return texte
        return None

    # ================= ZONE DESSIN =================
   
    zone_y = header_y + header_h + 34
    zone_h = hauteur_page - zone_y - marge

    # ================= LAYOUT PRO =================

    zone_y = header_y + header_h + 34
    zone_h = hauteur_page - zone_y - marge

    # largeur gauche (dessin)
    zone_dessin_l = int((largeur_page - 2 * marge) * 0.7)

    # largeur droite (côtes)
    zone_info_l = (largeur_page - 2 * marge) - zone_dessin_l - 10

    zone_dessin_x = marge
    zone_info_x = zone_dessin_x + zone_dessin_l + 10

    # --- ZONE DESSIN ---
    feuille.create_rectangle(
        zone_dessin_x,
        zone_y,
        zone_dessin_x + zone_dessin_l,
        zone_y + zone_h,
        fill="white",
        outline="#E5E7EB"
    )

    # dessin canvas
    redessiner_canvas_impression()

    # --- ZONE INFOS (côtes) ---
    feuille.create_rectangle(
        zone_info_x,
        zone_y,
        zone_info_x + zone_info_l,
        zone_y + zone_h,
        fill="#F9FAFB",
        outline="#D1D5DB"
    )
    
    # TITRE bloc infos
    feuille.create_text(
        zone_info_x + 10,
        zone_y + 20,
        text="Dimensions",
        anchor="w",
        font=("Helvetica", 14, "bold"),
        fill="#000000"
    )

    # CONTENU (à adapter avec tes vraies valeurs)
    texte_infos = (
        "Longueur : 63.0 cm\n"
        "Hauteur : 20.0 cm\n"
        "Profondeur : 10.0 cm\n\n"
        "Surface : 0.1260 m²\n"
        "Volume : 0.0126 m³"
    )
    texte_infos = texte_dimensions_canvas() or texte_infos

    feuille.create_text(
        zone_info_x + 10,
        zone_y + 50,
        text=texte_infos,
        anchor="nw",
        font=("Helvetica", 14, "bold"),
        fill="#000000"
    )

    def enregistrer_feuille_affichee_image():
        from PIL import ImageColor, ImageFont

        nom = simpledialog.askstring("Enregistrer", "Nom du fichier :", parent=fenetre)
        if not nom:
            return

        nom = re.sub(r"[^A-Za-z0-9_-]", "_", nom.strip())
        if not nom:
            messagebox.showerror("Enregistrer", "Nom de fichier invalide.", parent=fenetre)
            return

        dossier = dossier_base() / "Impression"
        dossier.mkdir(parents=True, exist_ok=True)
        sortie = dossier / f"{nom}.png"

        feuille.update_idletasks()

        try:
            import subprocess, os, shutil

            ps_tmp = str(dossier / "temp_impression.ps")
            png_tmp = str(dossier / "temp_impression.png")

            feuille.postscript(file=ps_tmp, colormode="color", pagewidth=hauteur_page, pageheight=largeur_page, rotate=True)

            subprocess.run([
                _commande_ghostscript(), "-dNOPAUSE", "-dBATCH", "-sDEVICE=png16m",
                "-dDEVICEWIDTHPOINTS=1123",
                "-dDEVICEHEIGHTPOINTS=794",
                "-dFIXEDMEDIA", "-r144", f"-sOutputFile={png_tmp}", ps_tmp
            ], check=True, capture_output=True)

            shutil.move(png_tmp, str(sortie))
            os.unlink(ps_tmp)

            messagebox.showinfo("Enregistrer", f"Feuille enregistrée :\n{sortie}", parent=fenetre)
            app = getattr(parent_fenetre, "master", None)
            if hasattr(app, "_dossier_chantier_selectionne"):
                dossier_chantier = app._dossier_chantier_selectionne()
                chemin_metre = dossier_chantier / "Metre_detaille.xlsx"
                timestamp_avant = os.path.getmtime(chemin_metre) if chemin_metre.exists() else None
                importer_canvas_vers_metre_detaille(canvas_source, dossier_chantier)
                timestamp_apres = os.path.getmtime(chemin_metre)
                if timestamp_avant != timestamp_apres:
                    date_modif = datetime.fromtimestamp(timestamp_apres).strftime("%d/%m/%Y %H:%M:%S")
                    messagebox.showinfo(
                        "Date du métré détaillé",
                        f"Dernier enregistrement du métré détaillé :\n{date_modif}",
                        parent=fenetre,
                    )
        
              
        except Exception as erreur:
            messagebox.showerror("Enregistrer", f"Impossible d'enregistrer la feuille :\n{erreur}", parent=fenetre)

    ttk.Button(fenetre, text="Enregistrer image", command=enregistrer_feuille_affichee_image).pack(pady=(0, 12))

def dossier_formes_3D() -> Path:
    dossier = dossier_base() / "Formes_3D"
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




# =========================
# Lecture bibliothèques (colonne A) - lecture seule
# =========================
# =========================
# Popup recherche (20 résultats)
# =========================
# ============================================================
# Montant en lettres FR (euros + centimes) - inchangé
# ============================================================
_UNITS = ["zéro", "un", "deux", "trois", "quatre", "cinq", "six", "sept", "huit", "neuf"]
_TEENS = ["dix", "onze", "douze", "treize", "quatorze", "quinze", "seize", "dix-sept", "dix-huit", "dix-neuf"]
_TENS = ["", "", "vingt", "trente", "quarante", "cinquante", "soixante", "soixante", "quatre-vingt", "quatre-vingt"]


# ============================================================
# PR / PV (inchangés)
# ============================================================






# ---------------------------
# Dossiers (auto Chantier/Chantiers)
# ---------------------------



# ---------------------------
# Lecture chantier JSON
# ---------------------------
# ---------------------------
# Fenêtre Bordereau (visu JSON)
# ---------------------------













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
    if not _est_macos():
        raise RuntimeError("AppleScript est disponible uniquement sur macOS")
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


def _excel_workbook_windows(workbook_hint: str):
    try:
        import win32com.client
    except Exception as erreur:
        raise RuntimeError(f"Microsoft Excel Windows indisponible : {erreur}")

    excel = win32com.client.Dispatch("Excel.Application")
    hint = (workbook_hint or "").strip().lower()
    for wb in excel.Workbooks:
        try:
            if hint in str(wb.Name).lower():
                return excel, wb
        except Exception:
            continue
    return excel, None


def excel_find_first_empty_cell(workbook_hint: str, sheet_name: str, cell_range: str) -> str:
    """
    1ère cellule vide dans une plage (colonne unique) ex: P3:P12
    Retour "P3" ou "" si aucune.
    Robuste: retrouve le classeur par "contient" (Excel Mac change parfois le nom).
    """
    hint = (workbook_hint or "").strip()
    if not hint:
        return ""

    if _est_windows():
        for _ in range(8):
            try:
                _excel, wb = _excel_workbook_windows(hint)
                if wb is None:
                    return ""
                ws = wb.Worksheets(sheet_name)
                for cell in ws.Range(cell_range).Cells:
                    formule = str(cell.Formula or "")
                    valeur = cell.Value
                    if formule:
                        continue
                    if valeur is None or str(valeur) == "":
                        return _normalize_excel_addr(cell.Address)
            except Exception:
                pass
            time.sleep(0.2)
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

                                try
                                    if (f as string) is not "" then
                                        -- ne jamais proposer une cellule contenant une formule
                                    else
                                        if v is missing value then return (address of c) as string
                                        try
                                            if (v as string) is "" then return (address of c) as string
                                        end try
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

    if _est_windows():
        _excel, wb = _excel_workbook_windows(hint)
        if wb is None:
            return
        ws = wb.Worksheets(sheet_name)
        cell = ws.Range(cell_a1)
        if str(cell.Formula or ""):
            raise RuntimeError("Cellule formule protégée")
        cell.Value = value or ""
        _excel.Visible = True
        return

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
                if ((formula of range "{cell_a1}") as string) is not "" then error "Cellule formule protégée"
                set value of range "{cell_a1}" to "{safe_val}"
            end tell
        end tell
        activate
    end tell
    '''
    _osascript(script)


def _is_archive_or_history_path(path: Path) -> bool:
    ignored = {"archives", "archive", "harchives", "harchive", "historique_sauvegardes"}
    return any(part.lower() in ignored for part in path.parts)


def _chantier_root_for_path(path: str | Path) -> Path:
    src = Path(path).resolve()
    try:
        rel = src.relative_to(dossier_chantiers().resolve())
        if rel.parts:
            return dossier_chantiers() / rel.parts[0]
    except Exception:
        pass
    return src.parent.parent if src.parent.name == "data" else src.parent


def _historique_key(chantier_dir: Path, path: str | Path) -> str:
    src = Path(path)
    try:
        rel = src.relative_to(chantier_dir)
    except ValueError:
        rel = Path(src.name)
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", "__".join(rel.parts))


def _backup_excel_before_write(path: str | Path) -> Path:
    src = Path(path)
    chantier_dir = _chantier_root_for_path(src)
    backup_dir = chantier_dir / "Historique_Sauvegardes"
    backup_dir.mkdir(exist_ok=True)

    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    key = _historique_key(chantier_dir, src)
    dst = backup_dir / f"{stamp}_{key}"
    if dst.exists():
        i = 2
        while True:
            candidate = backup_dir / f"{stamp}_{i}_{key}"
            if not candidate.exists():
                dst = candidate
                break
            i += 1

    shutil.copy2(src, dst)
    return dst


def _normaliser_libelle_excel(valeur):
    txt = str(valeur or "").strip().lower()
    txt = txt.replace("é", "e").replace("è", "e").replace("ê", "e").replace("ë", "e")
    txt = txt.replace("à", "a").replace("â", "a").replace("ä", "a")
    txt = txt.replace("ù", "u").replace("û", "u").replace("ü", "u")
    txt = txt.replace("î", "i").replace("ï", "i")
    txt = txt.replace("ô", "o").replace("ö", "o")
    txt = txt.replace("ç", "c")
    txt = re.sub(r"\s+", " ", txt)
    return txt


def _premiere_ligne_synthese_etat(ws) -> int:
    libelles_synthese = (
        "total soumission hors tva",
        "total etat cumule hors tva",
        "total du mois hors tva",
        "total des avenants cumule",
        "montant global a facturer",
        "total execute",
        "tva",
        "revision",
        "avenant",
    )

    for ligne in range(24, ws.max_row + 1):
        contenu = " ".join(
            _normaliser_libelle_excel(ws.cell(ligne, col).value)
            for col in range(1, ws.max_column + 1)
        )
        if any(libelle in contenu for libelle in libelles_synthese):
            return ligne

    return ws.max_row + 1


def _montant_diminution_avenant(montant: float) -> float:
    return abs(montant)


def _normaliser_dossier_data(dossier_chantier: Path) -> Path:
    data_path = dossier_chantier / "data"
    if not dossier_chantier.exists() or data_path.exists():
        return data_path

    for candidat in dossier_chantier.iterdir():
        if candidat.is_dir() and candidat.name.strip() == "data":
            candidat.rename(data_path)
            return data_path

    return data_path


def _chemin_fichier_chantier(dossier_chantier: Path, nom_fichier: str) -> Path:
    if Path(nom_fichier).parts and Path(nom_fichier).parts[0].strip() == "data":
        _normaliser_dossier_data(dossier_chantier)

    chemin = dossier_chantier / nom_fichier
    if dossier_chantier.exists():
        for candidat in dossier_chantier.iterdir():
            if candidat.name == nom_fichier:
                return candidat

        attendu = unicodedata.normalize("NFC", nom_fichier)
        for candidat in dossier_chantier.iterdir():
            if unicodedata.normalize("NFC", candidat.name) == attendu:
                return candidat

    if chemin.exists():
        return chemin

    return chemin


def _lire_synthese_avenants_pilotage(ws, convertir_nombre):
    avenants_plus = _lire_montant_synthese_colonne(ws, "E", convertir_nombre)
    avenants_moins = _montant_diminution_avenant(
        _lire_montant_synthese_colonne(ws, "G", convertir_nombre)
    )
    return avenants_plus, avenants_moins


def _lire_revision_globale_pilotage(ws, convertir_nombre):
    return _lire_montant_synthese_colonne(ws, "E", convertir_nombre)


def _lire_montant_synthese_colonne(ws, colonne: str, convertir_nombre) -> float:
    for ligne in range(ws.max_row, 0, -1):
        valeur = ws[f"{colonne}{ligne}"].value
        if valeur in (None, "", "-", "—"):
            continue
        montant = convertir_nombre(valeur)
        texte_valeur = str(valeur).strip()
        if montant != 0 or texte_valeur in {"0", "0,0", "0.0", "0,00", "0.00"}:
            return montant
    return 0


def _set_cell_protection(cell, locked: bool, hidden: bool = False) -> None:
    prot = copy(cell.protection)
    prot.locked = locked
    prot.hidden = hidden
    cell.protection = prot


def _protect_formula_cells(wb, source_path: str | Path | None = None) -> None:
    filename = Path(source_path).name.lower() if source_path else ""

    for ws in wb.worksheets:
        synthese_debut = None
        if "etat_avancement" in filename and ws.title == "Bordereau":
            synthese_debut = _premiere_ligne_synthese_etat(ws)

        for row in ws.iter_rows():
            for cell in row:
                if cell.__class__.__name__ == "MergedCell":
                    continue

                in_synthese = synthese_debut is not None and cell.row >= synthese_debut
                has_formula = cell.data_type == "f" or (
                    isinstance(cell.value, str) and cell.value.startswith("=")
                )

                if in_synthese:
                    _set_cell_protection(cell, locked=False, hidden=False)
                else:
                    _set_cell_protection(cell, locked=bool(has_formula), hidden=bool(has_formula))

        ws.protection.sheet = True
        ws.protection.set_password("1234")


def _prepare_excel_file_before_write(path: str | Path, keep_vba: bool = False) -> None:
    _backup_excel_before_write(path)
    path = Path(path)
    wb = load_workbook(path, keep_vba=keep_vba or path.suffix.lower() == ".xlsm")
    _protect_formula_cells(wb, path)
    wb.save(path)
    wb.close()


def _export_excel_to_pdf(excel_path: str | Path, pdf_path: str | Path) -> None:
    import xlwings as xw

    excel_path = Path(excel_path).resolve()
    pdf_path = Path(pdf_path)
    book = None
    opened_here = False

    for app in xw.apps:
        for candidate in app.books:
            try:
                if Path(candidate.fullname).resolve() == excel_path:
                    book = candidate
                    break
            except Exception:
                continue
        if book is not None:
            break

    if book is None:
        book = xw.Book(str(excel_path))
        opened_here = True

    try:
        book.to_pdf(str(pdf_path))
    finally:
        if opened_here:
            book.close()


def _chemin_classeur_excel_actif() -> Path | None:
    import xlwings as xw

    apps = []
    try:
        apps.append(xw.apps.active)
    except Exception:
        pass

    try:
        for app in xw.apps:
            if app not in apps:
                apps.append(app)
    except Exception:
        pass

    for app in apps:
        try:
            book = app.books.active
            chemin = Path(book.fullname)
        except Exception:
            continue
        if chemin.suffix.lower() in {".xlsx", ".xlsm", ".xls"} and chemin.exists():
            return chemin

    return None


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
    pr = _normaliser_dossier_data(chantier) / "prix_de_revient.xlsx"
    if not pr.exists():
        raise FileNotFoundError(f"PR introuvable : {pr}")
    _ouvrir_path(pr)


def inject_pv(chantier_dir: str | Path) -> int:
    chantier = Path(chantier_dir)
    pr_path = _normaliser_dossier_data(chantier) / "prix_de_revient.xlsx"
    pv_path = chantier / PV_SOURCE

    if not pr_path.exists():
        raise FileNotFoundError(f"PR introuvable : {pr_path}")
    if not pv_path.exists():
        raise FileNotFoundError(f"PV source introuvable : {pv_path}")

    pr_wb = load_workbook(pr_path, data_only=True)
    pr_ws = pr_wb["Chiffrage"] if "Chiffrage" in pr_wb.sheetnames else pr_wb.active


    # trouver la 1ère ligne d'article à partir de B3
    row_article = None
    for r in range(3, pr_ws.max_row + 1):
        v = pr_ws.cell(row=r, column=2).value  # colonne B
        if v is not None and str(v).strip() != "":
            row_article = r
            break

    if row_article is None:
        pr_wb.close()
        raise ValueError("Aucun ARTICLE trouvé dans la colonne B (à partir de B3).")

    article = pr_ws.cell(row=row_article, column=2).value
    designation = pr_ws.cell(row=row_article, column=3).value

    price = pr_ws["F32"].value

    pr_wb.close()



    if article is None or str(article) == "":
        raise ValueError("ARTICLE vide dans PR (B3).")
    if price is None or str(price) == "":
        raise ValueError("PRIX vide dans PR (F32).")

    article = str(article)
    designation = "" if designation is None else str(designation)

    price_f = float(price)
    price_2d = round(price_f, 2)
    letters = montant_en_lettres_fr(price_2d)

    _backup_excel_before_write(pv_path)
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

    _protect_formula_cells(wb, pv_path)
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
        _backup_excel_before_write(target)
        wb = load_workbook(target)
        ws = wb["PV"] if "PV" in wb.sheetnames else wb.active

        for r_idx, row in enumerate(data, start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if cell.__class__.__name__ == "MergedCell":
                    continue
                cell.value = val

        _protect_formula_cells(wb, target)
        wb.save(target)
        wb.close()

    _write(tgt_backup)
    _write(tgt_corrige)


# ---------------------------
# Dossiers (auto Chantier/Chantiers)
# ---------------------------
def dossier_base() -> Path:
    return _racine_application()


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

    if not self._preparer_ouverture_document(chemin):
        return

    _ouvrir_path(chemin)
    if self._doit_rappeler_pdf_historique(chemin):
        self._planifier_rappel_pdf_historique_ouverture()

def ouvrir_dossier(path: Path) -> None:
    try:
        _ouvrir_path(path)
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


# ---------------------------
# App
# ---------------------------
class HorizonProApp(tk.Tk):


    def __init__(self) -> None:
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1400x800")
        self.minsize(1300, 950)
        self.dernier_fichier_excel_ouvert: Path | None = None
        self.rappel_pdf_historique_fenetre = None
        self._rappel_pdf_historique_after_id = None

        self._build_ui()
        self.refresh_liste()

    def _nom_chantier_selectionne(self) -> str | None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Chantier", "Sélectionne un chantier dans la liste.")
            return None
        vals = self.tree.item(sel[0]).get("values", [])
        return str(vals[0]).strip() if vals else ""

    def _ouvrir_fichier_chantier(self, nom_fichier: str) -> None:
        nom_chantier = self._nom_chantier_selectionne()
        if not nom_chantier:
            return
        chemin = _chemin_fichier_chantier(dossier_chantiers() / nom_chantier, nom_fichier)
        if not chemin.exists():
            messagebox.showerror("Introuvable", f"Fichier absent :\n{chemin}")
            return
        if not self._preparer_ouverture_document(chemin):
            return
        _ouvrir_path_detache(chemin)
        if self._doit_rappeler_pdf_historique(chemin):
            self._planifier_rappel_pdf_historique_ouverture()

    def _ouvrir_premier_fichier_chantier(self, motif: str) -> None:
        nom_chantier = self._nom_chantier_selectionne()
        if not nom_chantier:
            return
        try:
            chemin = next((dossier_chantiers() / nom_chantier).glob(motif))
        except StopIteration:
            messagebox.showerror("Introuvable", f"Fichier absent :\n{motif}")
            return
        if not self._preparer_ouverture_document(chemin):
            return
        _ouvrir_path_detache(chemin)
        if self._doit_rappeler_pdf_historique(chemin):
            self._planifier_rappel_pdf_historique_ouverture()

    def _dossier_depuis_json(self, p: Path) -> Path:
        try:
            chantier = lire_json(p)
            info = infos_chantier(chantier)
            nom = str(info.get("nom") or "").strip()
            if nom:
                return p.parent / nom
        except Exception:
            pass
        return p.parent / p.stem

    def _memoriser_fichier_excel(self, chemin: Path, afficher_rappel: bool = True) -> None:
        if chemin.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
            self.dernier_fichier_excel_ouvert = chemin

    def _preparer_ouverture_document(self, chemin: Path) -> bool:
        if chemin.is_dir():
            if not self._dossier_contient_fichier_excel(chemin):
                return True
            return self._confirmer_ouverture_document_excel()

        if chemin.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
            return True
        if not self._confirmer_ouverture_document_excel():
            return False
        self._memoriser_fichier_excel(chemin)
        return True

    def _dossier_contient_fichier_excel(self, dossier: Path) -> bool:
        try:
            return any(
                fichier.is_file() and fichier.suffix.lower() in {".xlsx", ".xlsm", ".xls"}
                for fichier in dossier.rglob("*")
            )
        except Exception:
            return False

    def _doit_rappeler_pdf_historique(self, chemin: Path) -> bool:
        if chemin.is_dir():
            return self._dossier_contient_fichier_excel(chemin)
        return chemin.suffix.lower() in {".xlsx", ".xlsm", ".xls"}

    def _planifier_rappel_pdf_historique_ouverture(self) -> None:
        if self._rappel_pdf_historique_after_id is not None:
            return
        self._rappel_pdf_historique_after_id = self.after(1200, self._afficher_rappel_pdf_historique_ouverture)

    def _afficher_rappel_pdf_historique_ouverture(self) -> None:
        self._rappel_pdf_historique_after_id = None
        if self.rappel_pdf_historique_fenetre and self.rappel_pdf_historique_fenetre.winfo_exists():
            self.rappel_pdf_historique_fenetre.lift()
            return

        win = tk.Toplevel(self)
        win.title("Sauvegarde PDF Historique")
        win.resizable(False, False)
        win.geometry("560x340")
        self.rappel_pdf_historique_fenetre = win
        try:
            win.attributes("-topmost", True)
        except Exception:
            pass

        cadre = ttk.Frame(win, padding=32)
        cadre.pack(fill="both", expand=True)

        tk.Label(
            cadre,
            text="⚠️",
            font=("Helvetica", 54, "bold"),
            fg="#b45309",
        ).pack(pady=(0, 8))
        tk.Label(
            cadre,
            text="ATTENTION - SAUVEGARDE OBLIGATOIRE",
            font=("Helvetica", 19, "bold"),
            wraplength=480,
            justify="center",
            fg="#7c2d12",
        ).pack(pady=(0, 18))
        tk.Label(
            cadre,
            text=(
                "N'oubliez pas d'enregistrer vos modifications dans Excel.\n\n"
                "Après vos modifications importantes, créez votre PDF Historique.\n\n"
                "Ce PDF est votre copie de sécurité en cas de modification ou d'erreur ultérieure."
            ),
            font=("Helvetica", 14, "bold"),
            wraplength=490,
            justify="center",
        ).pack(pady=(0, 26))

        def fermer():
            self.rappel_pdf_historique_fenetre = None
            win.destroy()

        ttk.Button(cadre, text="✓ OK, j'ai compris", command=fermer).pack()

        win.protocol("WM_DELETE_WINDOW", fermer)
        win.update_idletasks()
        largeur_ecran = win.winfo_screenwidth()
        hauteur_ecran = win.winfo_screenheight()
        x = self.winfo_rootx() + self.winfo_width() + 16
        if x + win.winfo_width() > largeur_ecran - 24:
            x = largeur_ecran - win.winfo_width() - 24
        y = self.winfo_rooty() + 80
        if y + win.winfo_height() > hauteur_ecran - 24:
            y = max(24, hauteur_ecran - win.winfo_height() - 24)
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def _confirmer_ouverture_document_excel(self) -> bool:
        confirmation = tk.BooleanVar(value=False)

        win = tk.Toplevel(self)
        win.title("Règles de travail obligatoires")
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)

        cadre = ttk.Frame(win, padding=28)
        cadre.pack(fill="both", expand=True)

        tk.Label(
            cadre,
            text="⚠️ ATTENTION - RÈGLES DE TRAVAIL OBLIGATOIRES",
            font=("Helvetica", 18, "bold"),
            fg="#7c2d12",
            wraplength=620,
            justify="center",
        ).pack(pady=(0, 18))
        tk.Label(
            cadre,
            text=(
                "Vous allez ouvrir un document de travail.\n\n"
                "Avant de continuer, vous confirmez avoir compris les règles suivantes :\n\n"
                "• Enregistrer votre fichier Excel après chaque modification.\n"
                "• Créer votre PDF Historique après vos modifications importantes.\n"
                "• Respecter les cellules protégées et les zones prévues dans les modèles Horizon Pro."
            ),
            font=("Helvetica", 13, "bold"),
            wraplength=620,
            justify="left",
        ).pack(pady=(0, 24))

        def confirmer():
            confirmation.set(True)
            win.destroy()

        ttk.Button(
            cadre,
            text="✓ J'ai compris - Ouvrir le document",
            command=confirmer,
        ).pack()

        win.protocol("WM_DELETE_WINDOW", lambda: win.destroy())
        win.bind("<Escape>", lambda _event: win.destroy())
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.wait_window(win)
        return confirmation.get()

    def sauvegarde_pdf_historique(self) -> bool:
        chemin = _chemin_classeur_excel_actif() or self.dernier_fichier_excel_ouvert
        if not chemin or not chemin.exists():
            messagebox.showwarning(
                "Sauvegarde PDF Historique",
                "Aucun fichier Excel ouvert n'a été trouvé."
            )
            return False
        self._memoriser_fichier_excel(chemin, afficher_rappel=False)

        try:
            dossier_chantier = _chantier_root_for_path(chemin)
            historique = dossier_chantier / "Historique_Sauvegardes"
            historique.mkdir(exist_ok=True)

            nom_source = re.sub(r"\.[^.]+$", "", chemin.name)
            nom_pdf = f"{datetime.now().strftime('%Y-%m-%d_%H-%M')}_{nom_source}.pdf"
            destination = historique / nom_pdf

            _export_excel_to_pdf(chemin, destination)
            messagebox.showinfo(
                "Sauvegarde PDF Historique",
                f"PDF historique créé :\n{destination}"
            )
            return True
        except Exception as e:
            messagebox.showerror("Sauvegarde PDF Historique", f"Impossible de créer le PDF.\n{e}")
            return False

    def _confirmer_cloture_etat(self) -> bool:
        confirmation = tk.BooleanVar(value=False)

        win = tk.Toplevel(self)
        win.title("Clôture de l'État")
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)

        cadre = ttk.Frame(win, padding=28)
        cadre.pack(fill="both", expand=True)

        tk.Label(
            cadre,
            text="⚠️",
            font=("Helvetica", 54, "bold"),
            fg="#b42318",
        ).pack(pady=(0, 8))
        tk.Label(
            cadre,
            text="ATTENTION - CLÔTURE IRRÉVERSIBLE",
            font=("Helvetica", 20, "bold"),
            fg="#b42318",
            wraplength=580,
            justify="center",
        ).pack(pady=(0, 18))
        tk.Label(
            cadre,
            text=(
                "Vous allez clôturer l'État d'avancement.\n\n"
                "Cette opération effectue la mise à zéro des quantités du mois "
                "et il sera impossible de revenir à l'état précédent.\n\n"
                "Avez-vous créé votre PDF Historique de sauvegarde ?"
            ),
            font=("Helvetica", 13, "bold"),
            wraplength=590,
            justify="center",
        ).pack(pady=(0, 24))

        boutons = ttk.Frame(cadre)
        boutons.pack(fill="x")

        def annuler():
            confirmation.set(False)
            win.destroy()

        def confirmer():
            confirmation.set(True)
            win.destroy()

        bouton_annuler = ttk.Button(boutons, text="❌ Annuler", command=annuler)
        bouton_annuler.pack(side="left")
        ttk.Button(
            boutons,
            text="✅ Oui, j'ai créé mon PDF Historique et je confirme la clôture",
            command=confirmer,
        ).pack(side="right", padx=(20, 0))

        win.protocol("WM_DELETE_WINDOW", annuler)
        bouton_annuler.focus_set()
        win.bind("<Return>", lambda _event: None)
        win.bind("<Escape>", lambda _event: annuler())
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.wait_window(win)
        return confirmation.get()

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=18)
        root.pack(fill="both", expand=True)
        style = ttk.Style()
        style.configure("TitreBloc.TLabel",
                font=("Helvetica", 12, "bold"),
                foreground="#1f4e79")
                
        title = ttk.Label(root, text=APP_NAME, font=("Helvetica", 22, "bold"))
        title.pack(anchor="w")

        self.lbl_path = ttk.Label(root, text=f"Emplacement: {dossier_chantiers()}")
        self.lbl_path.pack(fill="x", pady=(4, 8))

        cols = ("Chantier", "Client", "État", "Avancement", "Début", "Fin prévue")

        zone = ttk.Frame(root)
        zone.pack(fill="both", expand=True)

        zone.columnconfigure(0, weight=0)
        zone.columnconfigure(1, weight=1)
        zone.columnconfigure(2, weight=0)
        zone.rowconfigure(0, weight=1)

        frame_gauche = ttk.Frame(zone)
        frame_gauche.grid(row=0, column=0, sticky="ns", padx=(0, 12))

        frame_centre = ttk.Frame(zone)
        frame_centre.grid(row=0, column=1, sticky="nsew")

        frame_droite = ttk.Frame(zone)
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

        ttk.Separator(frame_gauche).pack(fill="x", pady=10)
        tk.Label(frame_gauche, text="AIDE",
            font=("Helvetica", 15, "bold"),
            fg="#C62828").pack(anchor="w", pady=(2, 4))
        ttk.Separator(frame_gauche).pack(fill="x", pady=(0, 8))
        ttk.Button(frame_gauche, text="Aide / Dépannage", command=self.ouvrir_aide).pack(fill="x", pady=3)

        ttk.Separator(frame_gauche).pack(fill="x", pady=10)
        tk.Label(frame_gauche, text="GESTION",
            font=("Helvetica", 14, "bold"),
            fg="#0052cc").pack(anchor="w", pady=(0, 2))
        ttk.Separator(frame_gauche).pack(fill="x", pady=(0, 8))

        ttk.Button(frame_gauche, text="📄 Ouvrir dans le logiciel", command=self.ouvrir_chantier).pack(fill="x", pady=3)
        ttk.Button(frame_gauche, text="➕ Nouveau chantier", command=self.nouveau_chantier).pack(fill="x", pady=3)
        ttk.Button(frame_gauche, text="✏️ Modifier", command=self.modifier_chantier).pack(fill="x", pady=3)
        ttk.Button(frame_gauche, text="🗑️ Supprimer", command=self.supprimer_chantier).pack(fill="x", pady=3)
        ttk.Button(frame_gauche, text="🔄 Rafraîchir", command=self.refresh_liste).pack(fill="x", pady=3)
        tk.Button(
            frame_gauche,
            text="Sauvegarde PDF Historique",
            command=self.sauvegarde_pdf_historique,
            bg="yellow",
            background="yellow",
            fg="black",
            foreground="black",
            activebackground="yellow",
            activeforeground="black",
            font=("Helvetica", 12, "bold"),
            relief="raised",
            bd=2,
            highlightbackground="yellow",
            highlightcolor="yellow",
            highlightthickness=2,
            padx=8,
            pady=6,
        ).pack(fill="x", pady=(6, 4))

        ttk.Separator(frame_gauche).pack(fill="x", pady=10)

        tk.Label(frame_gauche, text="DOCUMENTS",
         font=("Helvetica", 15, "bold"),
         fg="#0052cc").pack(anchor="w", pady=(2, 4))
        ttk.Separator(frame_gauche).pack(fill="x", pady=(0, 8))

        ttk.Button(frame_gauche, text="📁 Ce chantier", command=self.dossier_du_chantier).pack(fill="x", pady=3)

        ttk.Button(
            frame_gauche,
            text="🔎 Dossier administratif",
            command=lambda: self._ouvrir_fichier_chantier("Administratif")
        ).pack(fill="x", pady=3)

        ttk.Button(
            frame_gauche,
            text="📄 Cahier des charges administratif",
            command=lambda: self._ouvrir_fichier_chantier("Cahier_administratif.pdf")
        ).pack(fill="x", pady=3)

        ttk.Button(
           frame_gauche,
            text="🛠 Cahier des charges technique",
            command=lambda: self._ouvrir_fichier_chantier("Cahier_technique.pdf")
        ).pack(fill="x", pady=3)

        ttk.Button(
            frame_gauche,
            text="📐 Postes / Métré",
            command=lambda: self._ouvrir_fichier_chantier("Metre_detaille.pdf")
        ).pack(fill="x", pady=3)

        ttk.Button(
            frame_gauche,
            text="🦺 Plan de sécurité (PSS)",
            command=lambda: self._ouvrir_fichier_chantier("PSS.pdf")
        ).pack(fill="x", pady=3)

        ttk.Button(
            frame_gauche,
            text="📄 Décompte intempéries",
            command=lambda: self._ouvrir_fichier_chantier("Décompte_intempéries.doc")
        ).pack(fill="x", pady=3)

        # -------------------------
        # DROITE
        # -------------------------

        

        ttk.Separator(frame_droite).pack(fill="x", pady=10)

        tk.Label(frame_droite, text="EXECUTION",
         font=("Helvetica", 15, "bold"),
         fg="#0052cc").pack(anchor="w", pady=(2, 4))
        ttk.Separator(frame_droite).pack(fill="x", pady=(0, 8))

        ttk.Button(
            frame_droite,
            text="📅 Planning d’exécution",
            command=lambda: self._ouvrir_fichier_chantier("Planning_execution.xlsx")
        ).pack(fill="x", pady=3)

        ttk.Separator(frame_droite).pack(fill="x", pady=10)

        tk.Label(frame_droite, text="CALCULS",
         font=("Helvetica", 15, "bold"),
         fg="#0052cc").pack(anchor="w", pady=(2, 4))
        ttk.Separator(frame_droite).pack(fill="x", pady=(0, 8))

        ttk.Button(
            frame_droite,
            text="🔎 Coût de la sécurité",
            command=lambda: self._ouvrir_fichier_chantier("Cout_securite.xlsx")
        ).pack(fill="x", pady=3)

        ttk.Button(
            frame_droite,
            text="📐 Formule de révision",
            command=lambda: self._ouvrir_fichier_chantier("Formule_révision.xlsm")
        ).pack(fill="x", pady=3)

        ttk.Button(
            frame_droite,
            text="💰 Prix de revient",
            command=lambda: self._ouvrir_fichier_chantier("data/prix_de_revient.xlsx")
        ).pack(fill="x", pady=3)

        ttk.Button(frame_droite, text="🔍 Vérifier PR", command=self.verifier_pr).pack(fill="x", pady=3)
        ttk.Button(frame_droite, text="⚙️ Calcul / Reca", command=self.calcul_reca).pack(fill="x", pady=3)

        ttk.Separator(frame_droite).pack(fill="x", pady=10)

        tk.Label(frame_droite, text="ETAT D'AVANCEMENT",
         font=("Helvetica", 15, "bold"),
         fg="#0052cc").pack(anchor="w", pady=(2, 4))
        ttk.Separator(frame_droite).pack(fill="x", pady=(0, 8))

        ttk.Button(
            frame_droite,
            text="📊 État d'avancement",
            command=lambda: self._ouvrir_premier_fichier_chantier("Etat_avancement*.xlsm")
        ).pack(fill="x", pady=3)

        ttk.Button(frame_droite, text="📊 Calcul état", command=self.calcul_etat_avancement).pack(fill="x", pady=3)
        btn_cloturer = tk.Label(
            frame_droite,
            text="♻️ Clôturer état",
            bg="#EF8F8F",
            fg="black",
            font=("Helvetica", 14, "bold"),
            relief="flat",
            bd=0,
            padx=8,
            pady=6,
            cursor="hand2",
        )
        btn_cloturer.bind("<Button-1>", lambda _event: self.mise_a_zero_etat())
        btn_cloturer.pack(fill="x", pady=3)

        ttk.Separator(frame_droite).pack(fill="x", pady=10)

        tk.Label(frame_droite, text="MODULE SANITAIRE",
         font=("Helvetica", 15, "bold"),
         fg="#0052cc").pack(anchor="w", pady=(2, 4))
        ttk.Separator(frame_droite).pack(fill="x", pady=(0, 8))

        ttk.Button(frame_droite, text="📥 Importer photo", command=self.importer_photos_sanitaire).pack(fill="x", pady=3)
        ttk.Button(frame_droite, text="🖼️ Photos / Plans / Dessins", command=self.generer_plan_depuis_photo).pack(fill="x", pady=3)
        ttk.Button(frame_droite, text="Impressions", command=self.ouvrir_impressions).pack(fill="x", pady=3)
        ttk.Button(frame_droite, text="🧱 Bloc 3D", command=self.creer_bloc_3d_depuis_crayon).pack(fill="x", pady=3)

        ttk.Separator(frame_droite).pack(fill="x", pady=10)

        tk.Label(frame_droite, text="PILOTAGE",
         font=("Helvetica", 15, "bold"),
         fg="#0052cc").pack(anchor="w", pady=(2, 4))
        ttk.Separator(frame_droite).pack(fill="x", pady=(0, 8))

        ttk.Button(frame_droite, text="🧭 Pilotage", command=self.pilotage_chantier).pack(fill="x", pady=3)
        ttk.Button(frame_droite, text="📊 Pilotage délai", command=self.pilotage_delai).pack(fill="x", pady=3)
        ttk.Button(frame_droite, text="⏱ Rendements", command=self.rendements_chantier).pack(fill="x", pady=3)
       
       

    def ouvrir_aide(self) -> None:
        existing = getattr(self, "_help_window", None)
        if existing and existing.winfo_exists():
            existing.deiconify()
            existing.lift()
            existing.focus_force()
            return

        win = tk.Toplevel(self)
        self._help_window = win
        win.title("Aide / Mode d’emploi - Horizon Pro")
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
            text="Aide / Mode d’emploi - Horizon Pro",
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
            values=["Mode d’emploi", "🔧 Dépannage"],
            state="readonly",
            width=24,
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
            ("titre", "Mode d’emploi par bouton - Horizon Pro\n"),
            ("intro", "Ce guide explique l’utilisation normale du logiciel Horizon Pro. Il reprend les boutons comme ils apparaissent dans l’application.\n"),
            ("regle", "RÈGLE PRINCIPALE : ne jamais modifier les formules, validations, feuilles, colonnes ou structures des fichiers Excel.\n"),
            ("section", "\nRègle générale de saisie\n"),
            ("regle", "Dans tous les fichiers Excel utilisés par Horizon Pro, les cellules grisées sont les zones de saisie prévues pour l’utilisateur.\n"),
            ("liste", "✅ L’utilisateur peut uniquement compléter ou modifier ces zones grisées.\n"),
            ("liste", "❌ Toutes les autres cellules contiennent des calculs, des formules ou des informations générées par le logiciel.\n"),
            ("liste", "❌ Elles ne doivent jamais être modifiées manuellement.\n"),
            ("liste", "✅ L’utilisateur n’a pas à contrôler ou corriger les calculs du logiciel.\n"),
            ("liste", "✅ Il doit uniquement introduire les données demandées dans les zones prévues.\n"),
            ("attention", "⚠️ Cette règle est une base obligatoire pour utiliser correctement Horizon Pro.\n"),

            ("section", "\nAIDE\n"),
            ("section", "\nAide / Dépannage\n"),
            ("texte", "Ouvre la fenêtre contenant le mode d’emploi.\n"),

            ("section", "\nGESTION\n"),
            ("section", "\n📄 Ouvrir dans le logiciel\n"),
            ("texte", "Ouvre la fiche du chantier sélectionné dans Horizon Pro.\n"),
            ("liste", "✅ Sélectionner un chantier dans la liste avant de cliquer.\n"),
            ("liste", "✅ Utiliser ce bouton pour consulter les informations du chantier dans le logiciel.\n"),

            ("section", "\n➕ Nouveau chantier\n"),
            ("texte", "Crée un nouveau chantier complet avec les documents de travail prévus.\n"),
            ("liste", "✅ Renseigner le client, le nom du chantier et les informations demandées.\n"),
            ("liste", "✅ Horizon prépare automatiquement le dossier et les documents du chantier.\n"),
            ("liste", "❌ Ne pas créer manuellement un dossier chantier à la place du logiciel.\n"),

            ("section", "\n✏️ Modifier\n"),
            ("texte", "Permet de modifier les informations générales du chantier sélectionné.\n"),
            ("liste", "✅ Utiliser ce bouton pour mettre à jour les informations administratives du chantier.\n"),
            ("liste", "❌ Ne pas utiliser ce bouton pour modifier les fichiers Excel.\n"),

            ("section", "\n🗑️ Supprimer\n"),
            ("texte", "Supprime le chantier sélectionné si l’action est confirmée.\n"),
            ("liste", "⚠️ À utiliser uniquement si la suppression est réellement voulue.\n"),
            ("liste", "❌ Ne pas supprimer un chantier actif ou contenant des documents utiles.\n"),

            ("section", "\n🔄 Rafraîchir\n"),
            ("texte", "Recharge la liste des chantiers affichés dans Horizon Pro.\n"),
            ("liste", "✅ À utiliser après création, modification ou si un chantier n’apparaît pas immédiatement.\n"),

            ("section", "\nSauvegarde PDF Historique\n"),
            ("texte", "Crée le PDF de sécurité du document Excel sur lequel vous venez de travailler.\n"),
            ("liste", "✅ Ouvrir le fichier Excel du chantier.\n"),
            ("liste", "✅ Modifier uniquement les zones prévues dans Excel.\n"),
            ("liste", "✅ Enregistrer le fichier dans Excel.\n"),
            ("liste", "✅ Revenir dans Horizon Pro.\n"),
            ("liste", "✅ Cliquer sur Sauvegarde PDF Historique.\n"),
            ("liste", "✅ Le PDF est créé dans Historique_Sauvegardes avec la date, l’heure et le nom du document.\n"),
            ("attention", "⚠️ Si plusieurs fichiers Excel sont ouverts, afficher d’abord le bon document Excel avant de lancer la sauvegarde PDF.\n"),

            ("section", "\nDOCUMENTS\n"),
            ("section", "\n📁 Ce chantier\n"),
            ("texte", "Ouvre le dossier complet du chantier sélectionné.\n"),
            ("liste", "✅ Cliquer sur Ce chantier.\n"),
            ("liste", "✅ Choisir le fichier Excel ou document souhaité dans le dossier.\n"),
            ("liste", "✅ Travailler dans Excel uniquement dans les zones prévues.\n"),
            ("liste", "✅ Enregistrer le fichier.\n"),
            ("liste", "✅ Revenir dans Horizon Pro et cliquer sur Sauvegarde PDF Historique si le fichier Excel a été modifié.\n"),

            ("section", "\n🔎 Dossier administratif\n"),
            ("texte", "Ouvre le dossier Administratif du chantier.\n"),
            ("liste", "✅ Utiliser ce bouton pour accéder aux documents administratifs du chantier.\n"),

            ("section", "\n📄 Cahier des charges administratif\n"),
            ("texte", "Ouvre le fichier Cahier_administratif.pdf du chantier.\n"),

            ("section", "\n🛠 Cahier des charges technique\n"),
            ("texte", "Ouvre le fichier Cahier_technique.pdf du chantier.\n"),

            ("section", "\n📐 Postes / Métré\n"),
            ("texte", "Ouvre le fichier Metre_detaille.pdf du chantier.\n"),

            ("section", "\n🦺 Plan de sécurité (PSS)\n"),
            ("texte", "Ouvre le fichier PSS.pdf du chantier.\n"),

            ("section", "\n📄 Décompte intempéries\n"),
            ("texte", "Ouvre le document Décompte_intempéries.doc du chantier.\n"),

            ("section", "\nEXECUTION\n"),
            ("section", "\n📅 Planning d’exécution\n"),
            ("texte", "Ouvre le planning d’exécution du chantier.\n"),
            ("liste", "✅ Modifier uniquement les zones prévues dans Excel.\n"),
            ("liste", "✅ Enregistrer puis créer une Sauvegarde PDF Historique si le planning a été modifié.\n"),

            ("section", "\nCALCULS\n"),
            ("section", "\n🔎 Coût de la sécurité\n"),
            ("texte", "Ouvre le document de coût de la sécurité du chantier.\n"),
            ("liste", "✅ Encoder uniquement les zones de saisie prévues.\n"),
            ("liste", "✅ Enregistrer puis créer une Sauvegarde PDF Historique après modification.\n"),

            ("section", "\n📐 Formule de révision\n"),
            ("texte", "Ouvre le document de formule de révision du chantier.\n"),
            ("liste", "✅ Utiliser les zones prévues pour les informations de révision.\n"),
            ("liste", "✅ La révision globale est gérée dans un document séparé, en colonne E.\n"),
            ("liste", "✅ La révision du mois reste encodée manuellement.\n"),
            ("liste", "❌ Aucune automatisation n’est prévue pour la révision mensuelle.\n"),
            ("liste", "❌ Ne pas modifier les formules, la structure ou les protections du document.\n"),

            ("section", "\n💰 Prix de revient\n"),
            ("texte", "Ouvre le Prix de revient du chantier.\n"),
            ("liste", "✅ Encoder les informations de PR uniquement dans les zones prévues.\n"),
            ("liste", "✅ Enregistrer le PR avant Vérifier PR ou Calcul / Reca.\n"),
            ("liste", "❌ Ne pas modifier les formules, les feuilles de bibliothèque ou les listes déroulantes.\n"),

            ("section", "\n🔍 Vérifier PR\n"),
            ("texte", "Lance le contrôle du Prix de revient enregistré.\n"),
            ("liste", "✅ À lancer après avoir enregistré le PR dans Excel.\n"),
            ("liste", "✅ Lire le résultat affiché par Horizon.\n"),
            ("liste", "✅ Reprendre uniquement les zones de saisie prévues si une correction métier est nécessaire.\n"),
            ("liste", "❌ Ne pas modifier une formule pour faire disparaître une erreur.\n"),

            ("section", "\n⚙️ Calcul / Reca\n"),
            ("texte", "Lance la mise à jour prévue par Horizon Pro à partir des documents enregistrés.\n"),
            ("liste", "✅ Enregistrer le PR et les fichiers concernés avant de cliquer.\n"),
            ("liste", "✅ Laisser Horizon lire les documents et effectuer la mise à jour prévue.\n"),

            ("section", "\nETAT D'AVANCEMENT\n"),
            ("section", "\n📊 État d'avancement\n"),
            ("texte", "Ouvre l’État d’avancement du chantier.\n"),
            ("liste", "✅ L’état d’avancement représente uniquement les travaux réellement exécutés.\n"),
            ("liste", "✅ Il contient les quantités réalisées, les montants exécutés et les montants réellement facturables.\n"),
            ("liste", "✅ Encoder les avancements et informations métier dans les zones prévues.\n"),
            ("liste", "✅ La synthèse reste une zone libre pour les ajustements métier prévus.\n"),
            ("liste", "✅ L’état d’avancement doit rester le reflet fidèle de la réalité exécutée du chantier.\n"),
            ("liste", "❌ Les avenants en moins ne font pas partie de l’état d’avancement.\n"),
            ("liste", "❌ Les corrections financières de pilotage ne font pas partie de l’état d’avancement.\n"),
            ("liste", "✅ Enregistrer avant Calcul état ou Clôturer état.\n"),

            ("section", "\n📊 Calcul état\n"),
            ("texte", "Demande à Horizon Pro de mettre à jour l’état d’avancement enregistré.\n"),
            ("liste", "✅ À lancer après avoir enregistré l’état d’avancement dans Excel.\n"),
            ("liste", "❌ Ne pas modifier les cellules calculées pour forcer un résultat.\n"),

            ("section", "\n♻️ Clôturer état\n"),
            ("texte", "Clôture l’état d’avancement terminé pour préparer l’état suivant.\n"),
            ("liste", "✅ À utiliser uniquement lorsque la période est validée.\n"),
            ("danger", "⚠️⚠️ ATTENTION - OPÉRATION IRRÉVERSIBLE ⚠️⚠️\n"),
            ("danger", "La fonction Clôturer état réalise une mise à zéro de l’état d’avancement pour préparer l’état suivant.\n"),
            ("danger", "Avant de lancer la clôture, il est OBLIGATOIRE de créer une Sauvegarde PDF Historique du document.\n"),
            ("liste", "✅ Vérifier que l’état d’avancement est terminé et enregistré.\n"),
            ("liste", "✅ Créer une Sauvegarde PDF Historique du document.\n"),
            ("liste", "✅ Vérifier que le PDF a bien été créé dans le dossier Historique_Sauvegardes.\n"),
            ("liste", "✅ Seulement après cette vérification, lancer le bouton Clôturer état.\n"),
            ("danger", "Si la clôture est réalisée sans PDF Historique : les quantités du mois sont remises à zéro, l’état précédent n’est plus récupérable sous sa forme de travail, et il est impossible de revenir en arrière.\n"),
            ("danger", "RÈGLE ABSOLUE : aucune clôture ne doit être réalisée sans cette sauvegarde préalable.\n"),

            ("section", "\nPILOTAGE\n"),
            ("section", "\n🧭 Pilotage\n"),
            ("texte", "Affiche ou génère la synthèse financière globale du chantier.\n"),
            ("liste", "✅ Le pilotage représente la situation financière globale du chantier.\n"),
            ("liste", "✅ Le pilotage lit les résultats des documents spécialisés.\n"),
            ("liste", "✅ Il prend en compte la soumission, les avenants en plus, les avenants en moins, les révisions, la production cumulée, le reste à facturer et l’avancement financier.\n"),
            ("liste", "✅ Les avenants sont gérés dans un document séparé.\n"),
            ("liste", "✅ Les avenants en plus sont encodés en colonne E.\n"),
            ("liste", "✅ Les avenants en moins sont encodés en colonne G.\n"),
            ("liste", "✅ Les avenants servent au pilotage financier.\n"),
            ("liste", "❌ Ils ne modifient pas la synthèse de l’état d’avancement.\n"),
            ("liste", "❌ Le pilotage ne modifie jamais les fichiers Excel.\n"),
            ("liste", "✅ Il effectue uniquement une lecture des résultats.\n"),
            ("liste", "✅ À lancer après enregistrement et calcul des fichiers concernés.\n"),

            ("section", "\n📊 Pilotage délai\n"),
            ("texte", "Affiche ou génère la synthèse du délai chantier.\n"),
            ("liste", "✅ Vérifier que le fichier délai ou planning est à jour avant de cliquer.\n"),

            ("section", "\n⏱ Rendements\n"),
            ("texte", "Affiche ou génère la lecture des rendements du chantier.\n"),
            ("liste", "✅ Vérifier que les données de rendement sont enregistrées avant de cliquer.\n"),

            ("section", "\nRègles définitives sur les fichiers Excel\n"),
            ("liste", "❌ Ne pas modifier la structure des modèles Excel.\n"),
            ("liste", "❌ Ne pas modifier les formules.\n"),
            ("liste", "❌ Ne pas modifier les validations de données ou listes déroulantes.\n"),
            ("liste", "❌ Ne pas renommer les feuilles.\n"),
            ("liste", "✅ Les cellules de calcul doivent être préservées.\n"),
            ("liste", "✅ Les zones de saisie prévues par le logiciel sont les seules zones à modifier.\n"),
            ("liste", "✅ Respecter les zones de saisie prévues garantit une utilisation correcte du logiciel.\n"),

            ("section", "\nBon réflexe de fin de travail Excel\n"),
            ("ok", "✅ Enregistrer Excel.\n"),
            ("ok", "✅ Revenir dans Horizon Pro.\n"),
            ("ok", "✅ Cliquer sur Sauvegarde PDF Historique.\n"),
            ("ok", "✅ Vérifier que le PDF daté est présent dans Historique_Sauvegardes.\n"),
            ("danger", "❌ Ne jamais attendre plusieurs jours avant de créer le PDF Historique d’un document important.\n"),

            ("section", "\nPhilosophie Horizon Pro\n"),
            ("liste", "✅ Horizon privilégie une architecture simple et robuste.\n"),
            ("liste", "✅ Les calculs restent réalisés dans les documents Excel spécialisés.\n"),
            ("liste", "✅ Horizon lit les résultats et assure le pilotage.\n"),
            ("liste", "✅ Les corrections doivent rester ciblées.\n"),
            ("liste", "✅ Les utilisateurs ne doivent modifier que les zones prévues.\n"),
            ("fin", "\nFin du mode d’emploi.\n"),
        ]

        contenu_depannage_complet = [
            ("titre", "🔧 DÉPANNAGE\n"),

            ("section", "\n💰 PR (PRIX DE REVIENT) - FORMULES & DÉPANNAGE\n"),
            ("intro", "Cette aide rappelle les formules clés du PR et les points de contrôle à ne jamais casser.\n"),

            ("section", "\n📌 Règle importante\n"),
            ("liste", "✅ Si la cellule n’est pas gris clair → TU NE TOUCHES PAS.\n"),
            ("danger", "❌ Ne jamais modifier les formules.\n"),

            ("texte", "\n---\n"),

            ("section", "\n💰 MATIÈRE (P13)\n"),
            ("formule", "=SIERREUR(SOMME(P3:P11)/P12;0)\n"),

            ("texte", "\n---\n"),

            ("section", "\n💰 MAIN-D’ŒUVRE (P26)\n"),
            ("formule", "=SIERREUR(SOMME(P16:P24)/P25;0)\n"),

            ("texte", "\n---\n"),

            ("section", "\n📊 RÉCAPITULATIF\n"),
            ("formule", "C28 = P13\n"),
            ("formule", "C29 = P26\n"),
            ("formule", "C30 = C28 + C29\n"),

            ("texte", "\n---\n"),

            ("section", "\n💰 PRIX DE VENTE\n"),
            ("formule", "J28 = C30 * F28\n"),
            ("formule", "J29 = (C30 + J28) * F29\n"),
            ("formule", "F30 = C30 + J28 + J29\n"),
            ("formule", "F32 = F30 * (1 + F31)\n"),

            ("texte", "\n---\n"),

            ("section", "\n📋 LISTES DÉROULANTES\n"),
            ("danger", "⚠️ Si la flèche disparaît :\n"),
            ("liste", "✅ 1. Données\n"),
            ("liste", "✅ 2. Validation des données\n"),
            ("liste", "✅ 3. Autoriser : Liste\n"),
            ("texte", "\n📌 Source :\n"),
            ("formule", "Matière → Bibliothèque_Matière!A2:A500\n"),
            ("formule", "Main d’œuvre → Bibliothèque_MainOeuvre!A2:A500\n"),

            ("texte", "\n---\n"),

            ("section", "\n📌 IMPORTANT\n"),
            ("danger", "❌ Ne jamais modifier les formules.\n"),

            ("texte", "\n---\n"),

            ("section", "\n💰 AVENANTS EN PLUS\n"),
            ("liste", "✅ Les avenants en plus sont repris dans la colonne E.\n"),
            ("liste", "✅ Vérifier que la saisie est faite dans la bonne ligne et dans la colonne E.\n"),
            ("danger", "❌ Ne pas déplacer les colonnes.\n"),
            ("danger", "❌ Ne pas modifier les formules liées aux avenants.\n"),

            ("texte", "\n---\n"),

            ("section", "\n💰 AVENANTS EN MOINS\n"),
            ("liste", "✅ Les avenants en moins sont repris dans la colonne G.\n"),
            ("liste", "✅ Vérifier que la saisie est faite dans la bonne ligne et dans la colonne G.\n"),
            ("danger", "⚠️ Ne pas inverser les avenants en plus et les avenants en moins.\n"),
            ("danger", "❌ Ne pas modifier les formules pour corriger un résultat.\n"),

            ("texte", "\n---\n"),

            ("section", "\n💰 RÉVISION GLOBALE\n"),
            ("liste", "✅ La révision globale est reprise dans la colonne E.\n"),
            ("liste", "✅ La colonne E doit rester la référence pour la révision globale.\n"),
            ("danger", "❌ Ne pas déplacer la révision globale vers une autre colonne.\n"),
            ("danger", "❌ Ne pas modifier les formules liées à la révision globale.\n"),

            ("texte", "\n---\n"),

            ("section", "\n💰 RÉVISION DU MOIS MANUELLE\n"),
            ("liste", "✅ La révision du mois peut être saisie manuellement uniquement dans la zone prévue.\n"),
            ("danger", "❌ Ne pas écrire dans une cellule de calcul.\n"),
            ("danger", "❌ Ne pas forcer un total en remplaçant une formule.\n"),

            ("texte", "\n---\n"),

            ("section", "\n🧭 PILOTAGE\n"),
            ("liste", "✅ Le pilotage sert à contrôler et suivre les écarts.\n"),
            ("liste", "✅ Les documents Excel restent les sources de travail.\n"),
            ("liste", "✅ Horizon Pro lit, contrôle et regroupe les informations disponibles.\n"),
            ("liste", "✅ En cas d’écart, vérifier d’abord les fichiers sources, les enregistrements Excel et les zones de saisie prévues.\n"),
            ("danger", "❌ Ne pas modifier les structures Excel pour obtenir un résultat attendu.\n"),

            ("texte", "\n---\n"),

            ("section", "\n🔍 VÉRIFIER PR\n"),
            ("liste", "✅ Enregistrer le PR dans Excel avant de cliquer sur Vérifier PR.\n"),
            ("liste", "✅ Si un message apparaît, lire le message et reprendre uniquement les zones de saisie prévues.\n"),
            ("liste", "✅ Si le fichier est verrouillé, fermer Excel puis relancer l’action.\n"),
            ("danger", "❌ Ne pas modifier une formule pour changer un résultat.\n"),

            ("texte", "\n---\n"),

            ("section", "\n⚙️ CALCUL / RECA\n"),
            ("liste", "✅ Vérifier que le bon chantier est sélectionné.\n"),
            ("liste", "✅ Enregistrer le PR et l’état d’avancement avant de cliquer.\n"),
            ("liste", "✅ Si l’action ne se termine pas, fermer Excel puis relancer une seule fois.\n"),
            ("danger", "⚠️ Si le problème continue, noter le message affiché et demander de l’aide.\n"),

            ("texte", "\n---\n"),

            ("section", "\n📊 ÉTAT D’AVANCEMENT\n"),
            ("liste", "✅ Si l’état ne s’ouvre pas, essayer d’abord Ce chantier.\n"),
            ("liste", "✅ Enregistrer Excel avant Calcul état ou Clôturer état.\n"),
            ("liste", "✅ La synthèse reste libre pour les ajustements métier prévus.\n"),
            ("danger", "❌ Ne pas écrire dans les cellules de calcul pour forcer un total.\n"),

            ("texte", "\n---\n"),

            ("section", "\n📊 CALCUL ÉTAT\n"),
            ("liste", "✅ Enregistrer l’état d’avancement dans Excel avant de cliquer.\n"),
            ("liste", "✅ Si un résultat paraît anormal, contrôler uniquement les zones de saisie prévues ou demander de l’aide.\n"),
            ("liste", "✅ Relancer une seule fois après avoir enregistré Excel.\n"),
            ("danger", "❌ Ne pas modifier les formules.\n"),

            ("texte", "\n---\n"),

            ("section", "\n📄 PDF HISTORIQUE\n"),
            ("liste", "✅ Vérifier qu’un fichier Excel est ouvert.\n"),
            ("liste", "✅ Si plusieurs classeurs sont ouverts, afficher le bon document Excel avant de revenir dans Horizon.\n"),
            ("liste", "✅ Enregistrer le fichier dans Excel avant de créer le PDF.\n"),
            ("liste", "✅ Vérifier que le PDF apparaît dans Historique_Sauvegardes du chantier.\n"),
            ("danger", "⚠️ Si Excel affiche une fenêtre, la lire et la fermer correctement avant de relancer la sauvegarde PDF.\n"),
            ("danger", "❌ Ne pas déplacer ou renommer le fichier Excel pendant la génération du PDF.\n"),
            ("texte", "\n📌 Le PDF Historique sert de trace avant calcul, clôture ou modification importante.\n"),

            ("texte", "\n---\n"),

            ("section", "\n📊 CLÔTURE ÉTAT\n"),
            ("danger", "⚠️ ATTENTION - OPÉRATION IRRÉVERSIBLE\n"),
            ("texte", "Clôturer état remet à zéro l’état d’avancement pour préparer l’état suivant.\n"),
            ("liste", "✅ Utiliser ce bouton uniquement quand la période est validée.\n"),
            ("liste", "✅ Avant toute clôture, vérifier que l’état d’avancement est terminé et enregistré.\n"),
            ("liste", "✅ Créer une Sauvegarde PDF Historique du document.\n"),
            ("liste", "✅ Vérifier que le PDF a bien été créé dans Historique_Sauvegardes.\n"),
            ("liste", "✅ Seulement ensuite, lancer Clôturer état.\n"),
            ("liste", "✅ Vérifier que le bon chantier et le bon état sont sélectionnés.\n"),
            ("danger", "\n⚠️ Sans PDF Historique, les quantités du mois sont remises à zéro et l’état précédent n’est plus récupérable sous sa forme de travail.\n"),
            ("danger", "❌ Aucune clôture ne doit être réalisée sans cette sauvegarde préalable.\n"),
            ("danger", "❌ Ne pas clôturer pour tester.\n"),

            ("texte", "\n---\n"),

            ("section", "\n🔗 LIENS EXTERNES EXCEL\n"),
            ("danger", "⚠️ Si Excel signale des liens externes, ne pas supprimer les liens sans consigne.\n"),
            ("liste", "✅ Lire le message Excel avant de répondre.\n"),
            ("liste", "✅ Si le fichier provient d’un modèle ou d’un ancien chantier, noter le message affiché.\n"),
            ("danger", "❌ Ne pas casser les liaisons pour ouvrir plus vite le fichier.\n"),

            ("texte", "\n---\n"),

            ("section", "\n🛠 RÉPARATION XML EXCEL\n"),
            ("danger", "⚠️ Si Excel propose une réparation XML, ne pas continuer sans prudence.\n"),
            ("liste", "✅ Enregistrer une copie avant toute action risquée si Excel le permet.\n"),
            ("liste", "✅ Noter le message exact affiché par Excel.\n"),
            ("danger", "⚠️ Si Excel supprime des éléments pendant la réparation, demander de l’aide avant de poursuivre le travail.\n"),

            ("texte", "\n---\n"),

            ("section", "\n♻️ RÉCUPÉRATION AUTOMATIQUE EXCEL\n"),
            ("liste", "✅ Si Excel propose une récupération automatique, vérifier le nom du fichier récupéré.\n"),
            ("danger", "❌ Ne pas écraser le fichier de travail sans certitude.\n"),
            ("liste", "✅ Comparer le fichier récupéré avec le fichier attendu.\n"),
            ("liste", "✅ Enregistrer correctement le fichier seulement après vérification.\n"),

            ("texte", "\n---\n"),

            ("section", "\n📂 FICHIER DÉJÀ OUVERT\n"),
            ("liste", "✅ Si Excel indique que le fichier est déjà ouvert, vérifier les fenêtres Excel ouvertes.\n"),
            ("liste", "✅ Fermer le fichier déjà ouvert si nécessaire.\n"),
            ("danger", "❌ Ne pas ouvrir une deuxième version en lecture seule pour travailler dessus.\n"),
            ("danger", "⚠️ Si le fichier est utilisé par une autre personne ou une autre session, attendre ou demander confirmation.\n"),

            ("texte", "\n---\n"),

            ("section", "\n📂 DEUX FICHIERS PORTANT LE MÊME NOM\n"),
            ("liste", "✅ Vérifier leur emplacement complet.\n"),
            ("danger", "❌ Ne pas se baser uniquement sur le nom affiché dans Excel.\n"),
            ("liste", "✅ Contrôler le dossier du chantier avant de travailler.\n"),
            ("danger", "❌ Ne pas enregistrer dans le mauvais dossier.\n"),

            ("texte", "\n---\n"),

            ("section", "\n🔒 CELLULES PROTÉGÉES OU FORMULES INVISIBLES\n"),
            ("liste", "✅ Les cellules contenant des formules sont protégées pour éviter les erreurs de manipulation.\n"),
            ("liste", "✅ Les formules peuvent être masquées dans la barre de formule lorsque la feuille est protégée.\n"),
            ("liste", "✅ Les zones de saisie prévues restent modifiables.\n"),
            ("liste", "✅ La synthèse de l’état d’avancement reste libre pour les ajustements métier prévus.\n"),
            ("danger", "❌ Ne pas enlever les protections pour travailler plus vite.\n"),

            ("texte", "\n---\n"),

            ("section", "\n⚠️ ERREURS COURANTES\n"),
            ("danger", "❌ Travailler sur le mauvais chantier sélectionné.\n"),
            ("danger", "❌ Oublier d’enregistrer Excel avant un calcul ou un PDF Historique.\n"),
            ("danger", "❌ Ouvrir plusieurs fichiers Excel et laisser le mauvais classeur actif avant la sauvegarde PDF.\n"),
            ("danger", "❌ Renommer un fichier utilisé par Horizon.\n"),
            ("danger", "❌ Copier-coller sur des cellules de calcul.\n"),
            ("danger", "❌ Modifier le dossier Modèles pour intervenir sur un chantier existant.\n"),

            ("texte", "\n---\n"),

            ("section", "\n🧭 PROCÉDURE GÉNÉRALE EN CAS DE BLOCAGE\n"),
            ("liste", "✅ 1. Arrêter les modifications hasardeuses.\n"),
            ("liste", "✅ 2. Identifier le chantier sélectionné et le fichier concerné.\n"),
            ("liste", "✅ 3. Enregistrer Excel si possible.\n"),
            ("liste", "✅ 4. Créer une Sauvegarde PDF Historique si le document est lisible et important.\n"),
            ("liste", "✅ 5. Fermer les boîtes de dialogue Excel puis relancer une seule fois l’action.\n"),
            ("liste", "✅ 6. Si le problème persiste, noter le message affiché, le bouton utilisé et le nom du chantier.\n"),
            ("danger", "❌ Ne jamais modifier une formule, une validation, une feuille ou une structure pour dépanner dans l’urgence.\n"),

            ("texte", "\n---\n"),

            ("fin", "\nFin du dépannage.\n"),
        ]

        def afficher_aide(*_):
            texte.configure(state="normal")
            texte.delete("1.0", "end")

            if aide_var.get() == "🔧 Dépannage":
                contenu = contenu_depannage_complet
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

    def ouvrir_aide_mode_emploi(self) -> None:
        self.ouvrir_aide()

    def calcul_etat_avancement(self):
        nom_chantier = self._nom_chantier_selectionne()
        if not nom_chantier:
            return
        chemin = next(
            Path(
                dossier_chantiers() / nom_chantier
            ).glob("Etat_avancement*.xlsm")
        ).as_posix()

        feuille = "Bordereau"

        _backup_excel_before_write(chemin)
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
                ws[f"S{ligne}"] = None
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

            if j == 0 and l == 0:
                continue

            ws[f"R{ligne}"] = r
            ws[f"S{ligne}"] = f'=IF(AND(OR(P{ligne}="",P{ligne}=0),OR(Q{ligne}="",Q{ligne}=0),OR(R{ligne}="",R{ligne}=0)),"",IFERROR(R{ligne}/J{ligne},0))'
            ws[f"S{ligne}"].number_format = "0.00%"
            ws[f"T{ligne}"] = t
            ws[f"U{ligne}"] = u
            ws[f"V{ligne}"] = v
            ws[f"W{ligne}"] = w

        

        _protect_formula_cells(wb, chemin)
        wb.save(chemin)
        print("Etat recalculé")


       

    def mise_a_zero_etat(self):
        if not self._confirmer_cloture_etat():
            return

        nom_chantier = self._nom_chantier_selectionne()
        if not nom_chantier:
            return
        chemin = next(
            Path(
                dossier_chantiers() / nom_chantier
            ).glob("Etat_avancement*.xlsm")
        ).as_posix()

        feuille = "Bordereau"

        _backup_excel_before_write(chemin)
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

        libelles_synthese = (
            "total soumission hors tva",
            "total etat cumule hors tva",
            "total du mois hors tva",
            "total des avenants cumule",
            "montant global a facturer",
            "total execute",
        )

        def est_ligne_synthese(ligne):
            contenu = " ".join(
                normaliser_libelle(ws.cell(ligne, col).value)
                for col in range(1, ws.max_column + 1)
            )
            return any(libelle in contenu for libelle in libelles_synthese)

        def premiere_ligne_synthese():
            for ligne in range(24, ws.max_row + 1):
                if est_ligne_synthese(ligne):
                    return ligne
            return ws.max_row + 1

        def ligne_bordereau_a_cloturer(ligne):
            valeurs = [
                ws[f"B{ligne}"].value,
                ws[f"C{ligne}"].value,
                ws[f"J{ligne}"].value,
                ws[f"L{ligne}"].value,
                ws[f"P{ligne}"].value,
                ws[f"Q{ligne}"].value,
            ]
            return any(v not in (None, "", "-", "—") for v in valeurs)

        fin_bordereau = premiere_ligne_synthese() - 1

        for ligne in range(24, fin_bordereau + 1):
            if not ligne_bordereau_a_cloturer(ligne):
                continue
            ws[f"P{ligne}"] = ws[f"R{ligne}"].value
            ws[f"Q{ligne}"] = 0

        _protect_formula_cells(wb, chemin)
        wb.save(chemin)
        self.calcul_etat_avancement()
        print("Clôture état effectuée")

    def verifier_pr(self):
        p = self._chemin_chantier_selectionne()
        if not p:
            messagebox.showwarning("PR", "Sélectionne un chantier dans la liste.")
            return

        dossier_chantier = self._dossier_chantier_selectionne()
        chemin = _normaliser_dossier_data(dossier_chantier) / "prix_de_revient.xlsx"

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

        wb.close()


            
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

        nom_chantier = self._nom_chantier_selectionne()
        if not nom_chantier:
            return

        chemin = next(
            Path(
                dossier_chantiers() / nom_chantier
            ).glob("Etat_avancement*.xlsm")
        ).as_posix()

        wb = load_workbook(chemin, data_only=True)
        ws = wb["Bordereau"]
        

        def nombre(val):
            if val in (None, "", "-", "—"):
                return 0
            try:
                texte_nombre = str(val)
                texte_nombre = texte_nombre.replace("€", "")
                texte_nombre = texte_nombre.replace("−", "-")
                texte_nombre = texte_nombre.replace(" ", "")
                texte_nombre = texte_nombre.replace("\xa0", "")
                texte_nombre = texte_nombre.replace("\u202f", "")
                texte_nombre = texte_nombre.replace(",", ".")
                return float(texte_nombre)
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
        revision, _ligne_revision, _col_revision = valeur_soumission_publique(
            ["montant de la révision", "montant de la revision"]
        )
        revision_globale = revision
        _montant_global, _ligne_global, _col_global = valeur_soumission_publique(
            ["montant global à facturer", "montant global a facturer"]
        )

        if "Avenants" in wb.sheetnames:
            ws_avenants = wb["Avenants"]
            avenants_plus, avenants_moins = _lire_synthese_avenants_pilotage(
                ws_avenants,
                nombre,
            )
        else:
            avenants_moins = 0
            chemin_avenants = Path(chemin).with_name("Avenants.xlsx")
            if chemin_avenants.exists():
                wb_avenants = load_workbook(chemin_avenants, data_only=True)
                ws_avenants = wb_avenants["Avenants"] if "Avenants" in wb_avenants.sheetnames else wb_avenants.active
                avenants_plus, avenants_moins = _lire_synthese_avenants_pilotage(
                    ws_avenants,
                    nombre,
                )
                wb_avenants.close()
        total_marche = montant_soumission + avenants_plus - avenants_moins

        chemin_revision_globale = Path(chemin).with_name("Revision_global.xlsx")
        if chemin_revision_globale.exists():
            wb_revision_globale = load_workbook(chemin_revision_globale, data_only=True)
            ws_revision_globale = wb_revision_globale.active
            revision_globale = _lire_revision_globale_pilotage(ws_revision_globale, nombre)
            wb_revision_globale.close()

        print("avenants_plus =", avenants_plus)
        print("avenants_moins =", avenants_moins)

        print("ligne_mois =", ligne_mois, "col_mois =", col_mois)
        print("total_mois =", total_mois)
       

    
        date_du_jour = datetime.now().strftime("%d/%m/%Y")
        realise_mois = total_mois
        realise_cumule = total_realise
        production_mois = realise_mois + revision
        production_cumulee = realise_cumule + revision_globale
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
    Révision renseignée             : {revision:,.2f} €
    Production du mois              : {production_mois:,.2f} €
    Réalisé cumulé                  : {realise_cumule:,.2f} €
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
            [Paragraph("+ Révision renseignée", style_libelle), Paragraph(f"{revision:,.2f} €", style_valeur)],
            [Paragraph("= Production du mois", style_libelle), Paragraph(f"{production_mois:,.2f} €", style_valeur)],
            [Paragraph("Réalisé cumulé", style_libelle), Paragraph(f"{realise_cumule:,.2f} €", style_valeur)],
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
            ("BACKGROUND", (0, 5), (1, 5), colors.HexColor("#FFF2CC")),
            ("FONTNAME", (0, 5), (1, 5), "Helvetica-Bold"),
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

        _ouvrir_path(pdf_path)

        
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
            nom_chantier = self._nom_chantier_selectionne()
            if not nom_chantier:
                return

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

            _ouvrir_path(pdf_path)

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
            nom_chantier = self._nom_chantier_selectionne()
            if not nom_chantier:
                return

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

            _ouvrir_path(pdf_path)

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
        fichiers_illisibles = []

        for p in fichiers:
            if p.stat().st_size == 0:
                continue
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
            except Exception as e:
                fichiers_illisibles.append(f"{p.name} ({e})")
                continue

        if fichiers_illisibles:
            messagebox.showwarning(
                "Chantier",
                "Fichier chantier illisible :\n" + "\n".join(fichiers_illisibles)
            )

    def _pr_path_and_hint(self) -> tuple[Path, str]:
        p = self._chemin_chantier_selectionne()
        if not p:
            raise ValueError("Sélectionne un chantier dans la liste.")
        dossier_chantier = self._dossier_depuis_json(p)
        pr_path = _normaliser_dossier_data(dossier_chantier) / "prix_de_revient.xlsx"
        if not pr_path.exists():
            raise FileNotFoundError(f"PR introuvable : {pr_path}")
        hint = pr_path.name
        return pr_path, hint

    def prix_revient(self) -> None:
        p = self._chemin_chantier_selectionne()
        if not p:
            messagebox.showwarning("Prix de revient", "Sélectionne un chantier dans la liste.")
            return
        dossier_chantier = self._dossier_depuis_json(p)
        try:
            pr_path = _normaliser_dossier_data(dossier_chantier) / "prix_de_revient.xlsx"
            if not self._preparer_ouverture_document(pr_path):
                return
            open_pr(dossier_chantier)
            self._planifier_rappel_pdf_historique_ouverture()
        except Exception as e:
            messagebox.showerror("Prix de revient", str(e))

    # ======================================================
    # ✅ OBJECTIF UNIQUE : AUTOMATISATION TEXTE -> COLONNE P
    # Matière  : P3:P12
    # MainOeuvre: P17:P26
    # ======================================================
    def recherche_matiere(self) -> None:
        try:
            pr_path, hint = self._pr_path_and_hint()
            if not self._preparer_ouverture_document(pr_path):
                return
            _prepare_excel_file_before_write(pr_path)
            _ouvrir_path(pr_path)
            self._planifier_rappel_pdf_historique_ouverture()
            time.sleep(0.3)

            items = read_biblio_colA_openpyxl(pr_path, "Bibliothèque_Matière")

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
            if not self._preparer_ouverture_document(pr_path):
                return
            _prepare_excel_file_before_write(pr_path)
            _ouvrir_path(pr_path)
            self._planifier_rappel_pdf_historique_ouverture()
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

    # ---------------------------
    # Boutons non prioritaires (inchangés)
    # ---------------------------
    
    def calcul_reca(self) -> None:
        import os
        from datetime import datetime
        from tkinter import messagebox

        p = self._chemin_chantier_selectionne()
        if not p:
            messagebox.showwarning("Calcul / Reca", "Sélectionne un chantier.")
            return

        dossier = self._dossier_chantier_selectionne()
        chemin_pr = _normaliser_dossier_data(dossier) / "prix_de_revient.xlsx"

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

    def importer_pr_dans_etat(self):
        dossier = self._dossier_chantier_selectionne()
        chemin_pr = _normaliser_dossier_data(dossier) / "prix_de_revient.xlsx"

        try:
            chemin_etat = next(dossier.glob("Etat_avancement*.xlsm"))
        except StopIteration:
           return

        if not chemin_pr.exists():
            return

        wb_pr = load_workbook(chemin_pr, data_only=True)
        ws_pr = wb_pr["Chiffrage"]

        _backup_excel_before_write(chemin_etat)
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

        def normaliser_libelle(val):
            txt = str(val or "").strip().lower()
            txt = txt.replace("é", "e").replace("è", "e").replace("ê", "e").replace("ë", "e")
            txt = txt.replace("à", "a").replace("â", "a").replace("ä", "a")
            txt = txt.replace("ù", "u").replace("û", "u").replace("ü", "u")
            txt = txt.replace("î", "i").replace("ï", "i")
            txt = txt.replace("ô", "o").replace("ö", "o")
            txt = txt.replace("ç", "c")
            txt = re.sub(r"\s+", " ", txt)
            return txt

        def est_modele_marche_public():
            for ligne in range(1, min(ws_etat.max_row, 25) + 1):
                h = normaliser_libelle(ws_etat[f"H{ligne}"].value)
                i = normaliser_libelle(ws_etat[f"I{ligne}"].value)
                j = normaliser_libelle(ws_etat[f"J{ligne}"].value)
                if "en chiffres" in h and "en lettres" in i and "somme" in j:
                    return True
            return False

        marche_public = est_modele_marche_public()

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
                if marche_public:
                    ws_etat[f"H{row}"] = prix
                else:
                    ws_etat[f"L{row}"] = prix
                nb_importes += 1

        _protect_formula_cells(wb_etat, chemin_etat)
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
        dossier = self._dossier_depuis_json(p)
        if not self._preparer_ouverture_document(dossier):
            return
        ouvrir_dossier(dossier)
        if self._doit_rappeler_pdf_historique(dossier):
            self._planifier_rappel_pdf_historique_ouverture()

    def nouveau_chantier(self) -> None:
        win = tk.Toplevel(self)
        win.title("Nouveau chantier")
        win.geometry("820x320")
        win.resizable(False, False)

        client_var = tk.StringVar(value="")
        chantier_var = tk.StringVar(value="")
        adresse_var = tk.StringVar(value="")
        type_etat_var = tk.StringVar(value="Privé")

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

        ttk.Label(frame, text="Type d'état d'avancement").grid(row=6, column=0, sticky="w")
        choix_etat = ttk.Frame(frame)
        choix_etat.grid(row=7, column=0, columnspan=2, sticky="w", pady=(2, 12))
        ttk.Radiobutton(choix_etat, text="Privé", variable=type_etat_var, value="Privé").pack(side="left", padx=(0, 18))
        ttk.Radiobutton(choix_etat, text="Public", variable=type_etat_var, value="Public").pack(side="left")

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
                modeles_path = base / "Modèles"
                if not modeles_path.exists():
                    raise FileNotFoundError(f"Dossier modèles introuvable : {modeles_path}")
                nom_modele_etat = (
                    "Etat_avancement_Public.xlsm"
                    if type_etat_var.get() == "Public"
                    else "Etat_avancement_Privé.xlsm"
                )
                modele_etat = modeles_path / nom_modele_etat
                if not modele_etat.exists():
                    raise FileNotFoundError(f"Modèle état d'avancement introuvable : {modele_etat}")

                def ignorer_etats_avancement(src, names):
                    if Path(src) == modeles_path:
                        return [name for name in names if name.startswith("Etat_avancement") and name.endswith(".xlsm")]
                    return []

                shutil.copytree(modeles_path, dossier_path, dirs_exist_ok=True, ignore=ignorer_etats_avancement)
                shutil.copy2(modele_etat, dossier_path / nom_modele_etat)
                data_path = _normaliser_dossier_data(dossier_path)
                data_path.mkdir(exist_ok=True)
                pr_modele = modeles_path / "prix_de_revient.xlsx"
                pr_data = data_path / "prix_de_revient.xlsx"
                if pr_modele.exists() and not pr_data.exists():
                    shutil.copy2(pr_modele, pr_data)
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
        btns.grid(row=8, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Annuler", command=win.destroy).pack(side="right")
        ttk.Button(btns, text="Valider", command=valider).pack(side="right", padx=(0, 8))

        frame.columnconfigure(0, weight=1)
        e_client.focus_set()
        win.grab_set()



    def modifier_chantier(self) -> None:
        messagebox.showinfo("Info", "Modifier chantier (à brancher)")


    def supprimer_chantier(self) -> None:
        messagebox.showinfo("Info", "Supprimer chantier (à brancher)")


    def postes_metre(self) -> None:
        messagebox.showinfo("Info", "Postes / Métré (à faire)")

    def ouvrir_impressions(self) -> None:
        dossier = dossier_base() / "Impression"
        dossier.mkdir(parents=True, exist_ok=True)
        ouvrir_dossier(dossier)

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
        bouton_gauche_enfonce = False
        points_face = []
        objets = []

        ttk.Label(champs, text="Longueur (cm)").grid(row=0, column=0, sticky="w", padx=(0, 8))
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
            return valeur / 10

        def cadre_dessin() -> tuple[float, float, float, float, float] | None:
            largeur_cm = lire_nombre(largeur_var, "La longueur")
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
            nonlocal point_depart, bouton_gauche_enfonce
            bouton_gauche_enfonce = True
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
            nonlocal point_depart, apercu_id
            if not bouton_gauche_enfonce or not (event.state & 0x100):
                if apercu_id is not None:
                    canvas.delete(apercu_id)
                    apercu_id = None
                point_depart = None
                return
            if point_depart is None or mode_dessin.get() != "profondeur":
                return

            if apercu_id is not None:
                canvas.delete(apercu_id)

            x1, y1 = point_depart
            apercu_id = canvas.create_line(x1, y1, event.x, event.y, fill="black", width=2, dash=(4, 2))

        def terminer_dessin(event) -> None:
            nonlocal point_depart, apercu_id, bouton_gauche_enfonce
            bouton_gauche_enfonce = False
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
                messagebox.showerror("Module dessin", f"Impossible de trouver le sanitaire:\n{erreur}")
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
        ttk.Button(champs, text="Imprimer", command=lambda: imprimer_canvas(canvas, "Sanitaire", fenetre)).grid(
            row=2, column=4, pady=(8, 0), sticky="w"
        )
       
        ttk.Label(champs, textvariable=texte_mode).grid(
            row=3, column=0, columnspan=6, pady=(8, 0), sticky="w"
        )

        canvas.bind("<Button-1>", debuter_dessin)
        canvas.bind("<B1-Motion>", deplacer_dessin)
        canvas.bind("<ButtonRelease-1>", terminer_dessin)

    def dessiner_bloc_3D(self) -> None:
        self.ouvrir_module_dessin()

    def creer_bloc_3d_depuis_crayon(self, dessin_path: Path | None = None) -> None:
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
        texte_selectionne = None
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
            nonlocal points_polygone, points_courbe, point_courant, apercu_id
            mode_dessin.set(mode)
            points_polygone = []
            points_courbe = []
            point_courant = None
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

        def distance_point_segment(px: float, py: float, ax: float, ay: float, bx: float, by: float) -> float:
            dx = bx - ax
            dy = by - ay
            if dx == 0 and dy == 0:
                return math.hypot(px - ax, py - ay)
            t = max(0, min(1, ((px - ax) * dx + (py - ay) * dy) / (dx * dx + dy * dy)))
            x = ax + t * dx
            y = ay + t * dy
            return math.hypot(px - x, py - y)

        def objet_proche(x: float, y: float, tolerance: float = 14) -> dict | None:
            meilleur_objet = None
            meilleure_distance = tolerance
            for objet in reversed(objets):
                if objet["type"] not in ("ligne", "courbe", "polygone"):
                    continue
                points = objet.get("points") or []
                if len(points) < 2:
                    continue
                segments = list(zip(points, points[1:]))
                if objet["type"] == "polygone" and len(points) > 2:
                    segments.append((points[-1], points[0]))
                for (ax, ay), (bx, by) in segments:
                    distance = distance_point_segment(x, y, ax, ay, bx, by)
                    if distance <= meilleure_distance:
                        meilleure_distance = distance
                        meilleur_objet = objet
            return meilleur_objet

        def clic_selection(event) -> bool:
            item_ids = canvas.find_overlapping(event.x - 12, event.y - 12, event.x + 12, event.y + 12)
            for item_id in reversed(item_ids):
                objet = objet_depuis_item(item_id)
                if objet is not None:
                    selectionner_objet(objet)
                    return True
            objet = objet_proche(event.x, event.y)
            if objet is not None:
                selectionner_objet(objet)
                return True
            selectionner_objet(None)
            return False

        def creer_ligne(points: list, couleur: str, dash=None) -> dict:
            tag = prochain_tag_objet()
            options = {"fill": couleur, "width": 2, "tags": (tag,)}
            if dash is not None:
                options["dash"] = dash
            item_id = canvas.create_line(*coords_points(points), **options)
            objet = {"type": "ligne", "ids": [item_id], "points": points[:], "couleur": couleur, "tag": tag}
            if dash is not None:
                objet["dash"] = dash
            return objet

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
            objet_source = objet_selectionne if objet_selectionne is not None else dernier_objet_dessine
            if objet_source is None:
                messagebox.showinfo("Dupliquer", "Aucun élément à dupliquer.", parent=fenetre)
                return
            points = [(x, y + 40) for x, y in objet_source.get("points", [])]
            if objet_source["type"] == "ligne":
                copie = creer_ligne(points, objet_source.get("couleur", "black"), dash=objet_source.get("dash"))
            elif objet_source["type"] == "courbe":
                copie = creer_courbe(points, objet_source.get("couleur", "black"))
            elif objet_source["type"] == "polygone":
                tag = prochain_tag_objet()
                item_id = canvas.create_polygon(
                    *coords_points(points),
                    outline=objet_source.get("couleur", "black"),
                    fill="",
                    width=2,
                    tags=(tag,),
                )
                copie = {
                    "type": "polygone",
                    "ids": [item_id],
                    "points": points,
                    "couleur": objet_source.get("couleur", "black"),
                    "tag": tag,
                }
            else:
                messagebox.showinfo("Dupliquer", "Cet élément ne peut pas être dupliqué.", parent=fenetre)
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

        def deformation_courbe(event) -> None:
            if texte_selectionne is not None and canvas.type(texte_selectionne) == "text":
                canvas.coords(texte_selectionne, event.x, event.y)
                return
            if mode_dessin.get() not in ("arc", "courbe"):
                return
            if dernier_objet_dessine is None or dernier_objet_dessine.get("type") != "courbe":
                return
            x, y = snap(event.x, event.y)
            dernier_objet_dessine["points"][1] = (x, y)
            mettre_a_jour_courbe(dernier_objet_dessine)

        def terminer_deplacement_texte(_event) -> None:
            nonlocal texte_selectionne
            texte_selectionne = None

        def transformer_en_3d() -> None:
            nonlocal dernier_bloc_3d, apercu_id, dernier_objet_dessine, points_polygone, point_courant
            canvas.delete("dessin_3d")
            objets[:] = [objet for objet in objets if objet.get("type") != "3d"]
            dernier_bloc_3d = None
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

            def lire_cote_brute(valeur: str, defaut: float) -> float:
                try:
                    return float(valeur.replace(",", "."))
                except ValueError:
                    return defaut

            def convertir_cote(valeur: str, defaut: float) -> float:
                cote = lire_cote_brute(valeur, defaut)
                return cote * taille_grille / 50

            def afficher_cotes(longueur_saisie: float, hauteur_saisie: float, largeur_saisie: float) -> None:
                canvas.delete("infos_cotes_3d")
                longueur_cm = longueur_saisie / 10
                hauteur_cm = hauteur_saisie / 10
                largeur_cm = largeur_saisie / 10
                surface_m2 = (longueur_cm * hauteur_cm) / 10000
                volume_m3 = (longueur_cm * hauteur_cm * largeur_cm) / 1000000
                texte = (
                    f"Longueur : {longueur_cm:.1f} cm\n"
                    f"Hauteur : {hauteur_cm:.1f} cm\n"
                    f"Profondeur : {largeur_cm:.1f} cm\n"
                    f"Surface : {surface_m2:.4f} m²\n"
                    f"Volume : {volume_m3:.4f} m³"
                )
                canvas.create_rectangle(
                    20,
                    20,
                    190,
                    140,
                    fill="white",
                    outline="#777777",
                    tags=("infos_cotes_3d",),
                )
                canvas.create_text(
                    32,
                    32,
                    text=texte,
                    anchor="nw",
                    fill="black",
                    font=("Arial", 12, "bold"),
                    tags=("infos_cotes_3d",),
                )

            longueur_saisie = lire_cote_brute(longueur_var.get(), 100)
            hauteur_saisie = lire_cote_brute(hauteur_var.get(), 40)
            largeur_saisie = lire_cote_brute(largeur_var.get(), 40)
            longueur = convertir_cote(longueur_var.get(), 100)
            hauteur = convertir_cote(hauteur_var.get(), 40)
            largeur = convertir_cote(largeur_var.get(), 40)
            depth_scale = 0.5
            dx = largeur * depth_scale
            dy = -largeur * 0.6 * depth_scale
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
                        ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2, tags=("dessin_3d",)))
                for depart, arrivee in zip(face_avant, face_arriere):
                    ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2, tags=("dessin_3d",)))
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
                    ids.append(canvas.create_line(*coords_points(courbe), fill="black", width=2, smooth=True, tags=("dessin_3d",)))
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
                    ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2, tags=("dessin_3d",)))
            elif type_objet == "polygone":
                coords = canvas.coords(objet_source["ids"][0])
                if not coords:
                    return
                points_polygone_3d = list(zip(coords[0::2], coords[1::2]))
                if len(points_polygone_3d) >= 2 and points_polygone_3d[0] == points_polygone_3d[-1]:
                    points_polygone_3d = points_polygone_3d[:-1]
                if len(points_polygone_3d) < 3:
                    return
                min_x = min(x for x, _y in points_polygone_3d)
                max_x = max(x for x, _y in points_polygone_3d)
                min_y = min(y for _x, y in points_polygone_3d)
                max_y = max(y for _x, y in points_polygone_3d)
                largeur_source = max_x - min_x
                hauteur_source = max_y - min_y
                if largeur_source <= 0 or hauteur_source <= 0:
                    return
                face_avant = [
                    (
                        min_x + ((x - min_x) / largeur_source) * longueur,
                        min_y + ((y - min_y) / hauteur_source) * hauteur,
                    )
                    for x, y in points_polygone_3d
                ]
                face_arriere = [(x + dx, y + dy) for x, y in face_avant]
                ids.append(canvas.create_line(*coords_points(face_avant + [face_avant[0]]), fill="black", width=2, tags=("dessin_3d",)))
                ids.append(canvas.create_line(*coords_points(face_arriere + [face_arriere[0]]), fill="black", width=2, tags=("dessin_3d",)))
                for depart, arrivee in zip(face_avant, face_arriere):
                    ids.append(canvas.create_line(*depart, *arrivee, fill="black", width=2, tags=("dessin_3d",)))

            for item_id in ids:
                canvas.tag_raise(item_id)

            if ids:
                dernier_bloc_3d = {"type": "3d", "ids": ids, "points": []}
                objets.append(dernier_bloc_3d)
                selectionner_objet(None)
                for item_id in objet_source["ids"]:
                    canvas.itemconfigure(item_id, state="hidden")
                afficher_cotes(longueur_saisie, hauteur_saisie, largeur_saisie)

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
            angle = math.radians(90)
            cos_angle = math.cos(angle)
            sin_angle = math.sin(angle)
            for item_id in dernier_bloc_3d["ids"]:
                item_coords = canvas.coords(item_id)
                nouveaux_coords = []
                for x, y in zip(item_coords[0::2], item_coords[1::2]):
                    xr = (x - cx) * cos_angle - (y - cy) * sin_angle
                    yr = (x - cx) * sin_angle + (y - cy) * cos_angle
                    nouveaux_coords.extend((
                        cx + xr,
                        cy + yr,
                    ))
                canvas.coords(item_id, *nouveaux_coords)

        def clic_canvas(event) -> None:
            nonlocal point_courant, points_polygone, points_courbe, apercu_id, dernier_objet_dessine, texte_selectionne
            x, y = snap(event.x, event.y)
            mode = mode_dessin.get()
            item = canvas.find_closest(event.x, event.y)

            if item and canvas.type(item[0]) == "text":
                texte_selectionne = item[0]
                canvas.coords(item[0], event.x, event.y)
                return
            texte_selectionne = None
            if mode == "selection":
                clic_selection(event)
                return

            if mode in ["ligne", "pointille"]:
                if point_courant is None:
                    # Ignore clics parasites trop proches du dernier point
                    if dernier_objet_dessine:
                        x_last, y_last = dernier_objet_dessine["points"][-1]
                        if abs(x - x_last) < 5 and abs(y - y_last) < 5:
                            return
                    point_courant = (x, y)
                else:
                    x1, y1 = point_courant
                    if mode == "pointille":
                        objet = creer_ligne([(x1, y1), (x, y)], couleur_dessin.get(), dash=(4, 2))
                    else:
                        objet = creer_ligne([(x1, y1), (x, y)], couleur_dessin.get())
                    objets.append(objet)
                    dernier_objet_dessine = objet
                    point_courant = None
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
                x1, y1 = point_courant
                points = [point_courant, ((x1 + x) / 2, (y1 + y) / 2), (x, y)]
                objet = creer_courbe(points, couleur_dessin.get())
                objets.append(objet)
                dernier_objet_dessine = objet
                selectionner_objet(objet)
                point_courant = None
                points_courbe = []
                return

            if mode == "texte":
                texte = simpledialog.askstring("Texte", "Texte à ajouter :", parent=fenetre)
                if not texte:
                    return

                item_id = canvas.create_text(
                    x, y,
                    text=texte,
                    fill=couleur_dessin.get(),
                    font=("Helvetica", 16),
                    tags=("draggable_text",)
                )

                objets.append({
                    "type": "texte",
                    "ids": [item_id],
                    "points": [(x, y)],
                    "texte": texte,
                    "couleur": couleur_dessin.get(),
                })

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
            fenetre_save.title("Enregistrer")
            fenetre_save.geometry("360x190")
            fenetre_save.transient(fenetre)

            try:
                dossier_elements = self._dossier_elements_chantier("DS")
                numero_defaut = self._prochain_numero_dessin_associe()
            except Exception:
                dossier_elements = None
                numero_defaut = ""

            numero_var = tk.StringVar(value=numero_defaut)
            commentaire_var = tk.StringVar()

            ttk.Label(fenetre_save, text="Numéro").pack(anchor="w", padx=12, pady=(12, 3))
            ttk.Entry(fenetre_save, textvariable=numero_var, width=32).pack(fill="x", padx=12)
            ttk.Label(fenetre_save, text="Commentaire").pack(anchor="w", padx=12, pady=(10, 3))
            ttk.Entry(fenetre_save, textvariable=commentaire_var, width=32).pack(fill="x", padx=12)

            def valider() -> None:
                numero = numero_var.get().strip()
                if not numero:
                    messagebox.showerror("Enregistrer", "Indiquez un numéro.", parent=fenetre_save)
                    return
                if numero.upper().startswith("DS") and numero[2:].isdigit():
                    nom_fichier = f"DS{int(numero[2:]):02d}"
                elif numero.isdigit():
                    nom_fichier = f"DS{int(numero):02d}"
                else:
                    messagebox.showerror("Enregistrer", "Utilisez un numéro de type DS01, DS02, DS03...", parent=fenetre_save)
                    return
                nom_fichier = re.sub(r"[^A-Za-z0-9_-]", "_", nom_fichier)

                try:
                    dossier = dossier_elements if dossier_elements is not None else self._dossier_elements_chantier("DS")
                except Exception as erreur:
                    messagebox.showerror("Enregistrer", f"Impossible de trouver le sanitaire:\n{erreur}", parent=fenetre_save)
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
                chemin_png = dossier / f"{nom_fichier}_Dessin.png"
                if chemin.exists() or chemin_png.exists():
                    messagebox.showerror("Enregistrer", f"Le numéro {nom_fichier} existe déjà.", parent=fenetre_save)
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
                self.refresh_liste()
                messagebox.showinfo("Enregistrer", f"Enregistré:\n{chemin_png}\n{chemin}", parent=fenetre_save)
                fenetre_save.destroy()

            ttk.Button(fenetre_save, text="Valider", command=valider).pack(pady=14)

        def afficher_cotes_enregistrees(cotes: dict) -> None:
            canvas.delete("infos_cotes_3d")
            longueur_txt = str(cotes.get("longueur", "")).strip()
            hauteur_txt = str(cotes.get("hauteur", "")).strip()
            largeur_txt = str(cotes.get("largeur", "")).strip()

            def nombre(valeur: str) -> float:
                try:
                    return float(valeur.replace(",", "."))
                except ValueError:
                    return 0.0

            longueur_cm = nombre(longueur_txt) / 10
            hauteur_cm = nombre(hauteur_txt) / 10
            largeur_cm = nombre(largeur_txt) / 10
            surface_m2 = (longueur_cm * hauteur_cm) / 10000
            volume_m3 = (longueur_cm * hauteur_cm * largeur_cm) / 1000000
            texte = (
                f"Longueur : {longueur_cm:.1f} cm\n"
                f"Hauteur : {hauteur_cm:.1f} cm\n"
                f"Profondeur : {largeur_cm:.1f} cm\n"
                f"Surface : {surface_m2:.4f} m²\n"
                f"Volume : {volume_m3:.4f} m³"
            )
            canvas.create_rectangle(
                20,
                20,
                190,
                140,
                fill="white",
                outline="#777777",
                tags=("infos_cotes_3d",),
            )
            canvas.create_text(
                32,
                32,
                text=texte,
                anchor="nw",
                fill="black",
                font=("Arial", 12, "bold"),
                tags=("infos_cotes_3d",),
            )

        def charger_dessin_3d(path: Path) -> None:
            nonlocal dernier_objet_dessine, dernier_bloc_3d, point_courant
            try:
                donnees = lire_json(path)
            except Exception as erreur:
                messagebox.showerror("Bloc 3D", f"Impossible d'ouvrir le dessin :\n{erreur}", parent=fenetre)
                return

            cotes = donnees.get("cotes", {})
            longueur_var.set(str(cotes.get("longueur", "")))
            hauteur_var.set(str(cotes.get("hauteur", "")))
            largeur_var.set(str(cotes.get("largeur", "")))

            for objet_data in donnees.get("objets", []):
                ids = []
                tag = objet_data.get("tag") or prochain_tag_objet()
                tags_canvas = (tag, "dessin_3d") if objet_data.get("type") == "3d" else (tag,)
                type_objet = objet_data.get("type")
                for item in objet_data.get("ids", []):
                    coords = item.get("coords") or []
                    type_canvas = item.get("type_canvas")
                    state = item.get("state") or ""
                    item_id = None
                    if type_canvas == "line" and len(coords) >= 4:
                        item_id = canvas.create_line(
                            *coords,
                            fill=objet_data.get("couleur") or "black",
                            width=2,
                            smooth=(type_objet == "courbe"),
                            tags=tags_canvas,
                        )
                    elif type_canvas == "polygon" and len(coords) >= 6:
                        item_id = canvas.create_polygon(
                            *coords,
                            outline=objet_data.get("couleur") or "black",
                            fill="",
                            width=2,
                            tags=tags_canvas,
                        )
                    elif type_canvas == "oval" and len(coords) >= 4:
                        item_id = canvas.create_oval(
                            *coords,
                            outline="black",
                            fill="white",
                            width=2,
                            tags=tags_canvas,
                        )
                    elif type_canvas == "text" and len(coords) >= 2:
                        item_id = canvas.create_text(
                            coords[0],
                            coords[1],
                            text=objet_data.get("texte", ""),
                            fill=objet_data.get("couleur") or "black",
                            font=("Helvetica", 14),
                            tags=tags_canvas,
                        )
                    if item_id is not None:
                        if state:
                            canvas.itemconfigure(item_id, state=state)
                        ids.append(item_id)

                if not ids:
                    continue
                objet = {
                    "type": type_objet,
                    "ids": ids,
                    "points": objet_data.get("points") or [],
                    "couleur": objet_data.get("couleur"),
                    "tag": tag,
                }
                if type_objet == "courbe":
                    objet["courbe_id"] = ids[0]
                objets.append(objet)
                if type_objet == "3d":
                    dernier_bloc_3d = objet
                elif type_objet in ("ligne", "courbe", "polygone"):
                    dernier_objet_dessine = objet

            point_courant = dernier_point_dessin()
            afficher_cotes_enregistrees(cotes)
            fenetre.title(f"Bloc 3D - {donnees.get('numero', path.stem)}")

        def afficher_mode_emploi() -> None:
            fenetre_aide = tk.Toplevel(fenetre)
            fenetre_aide.title("Mode d’emploi")
            fenetre_aide.geometry("900x600")
            fenetre_aide.minsize(820, 520)

            header = ttk.Frame(fenetre_aide, padding=(18, 16, 18, 10))
            header.pack(fill="x")

            tk.Label(
                header,
                text="MODE D’EMPLOI & DÉPANNAGE — BLOC 3D",
                font=("Helvetica", 20, "bold"),
                fg="#C00000",
                bg="#FFF176",
                padx=12,
                pady=10,
            ).pack(fill="x")

            ttk.Label(
                header,
                text="Choisir Mode d’emploi ou Dépannage selon le besoin.",
                font=("Helvetica", 10),
                foreground="#4F6475",
            ).pack(anchor="w", pady=(8, 0))

            choix_var = tk.StringVar(value="📘 Mode d’emploi")
            choix = ttk.Combobox(
                header,
                textvariable=choix_var,
                values=("📘 Mode d’emploi", "🔧 Dépannage"),
                state="readonly",
                width=24,
            )
            choix.pack(anchor="w", pady=(10, 0))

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

            contenu_mode_emploi = [
                ("titre", "📘 MODE D’EMPLOI — BLOC 3D\n"),
                ("section", "\n🎯 OBJECTIF\n"),
                ("texte", "Le module Bloc 3D sert à dessiner, mesurer et documenter les pierres, briques, greffons et éléments complexes directement depuis le chantier.\n"),
                ("texte", "Il permet de préparer une fiche claire avec dimensions, surface et volume calculés automatiquement.\n"),
                ("liste", "✔ Surface calculée en m²\n"),
                ("liste", "✔ Volume calculé en m³\n"),
                ("liste", "✔ Dessin imprimable avec les cotes utiles\n"),

                ("section", "\n🖊 OUTILS DE DESSIN\n"),
                ("texte", "Choisir l’outil adapté avant de commencer le tracé.\n"),
                ("liste", "📏 Ligne : pierres droites, seuils, linteaux et éléments simples.\n"),
                ("liste", "➖ Pointillé : repères, axes, alignements ou tracés auxiliaires.\n"),
                ("liste", "🔷 Polygone : formes irrégulières, découpes et pierres complexes.\n"),
                ("liste", "〰️ Courbe : arcs, cintres, pierres arrondies ou profils cintrés.\n"),
                ("liste", "📝 Texte : annotations visibles sur la fiche.\n"),

                ("section", "\n🧱 TRANSFORMER EN 3D\n"),
                ("texte", "Le bouton Transformer en 3D convertit la forme dessinée en bloc avec profondeur.\n"),
                ("liste", "1. Dessiner la forme.\n"),
                ("liste", "2. Fermer correctement la forme si nécessaire.\n"),
                ("liste", "3. Encoder Longueur, Hauteur et Profondeur.\n"),
                ("liste", "4. Cliquer sur Transformer en 3D.\n"),
                ("ok", "✔ Le logiciel affiche le bloc et calcule automatiquement la surface et le volume.\n"),

                ("section", "\n🎨 COULEURS\n"),
                ("texte", "Les couleurs servent à rendre le dessin lisible et exploitable sur chantier.\n"),
                ("liste", "🟢 Vert : greffon.\n"),
                ("liste", "🔴 Rouge : réparation.\n"),
                ("liste", "🔵 Bleu : finition.\n"),
                ("liste", "⚫ Noir : broche ou repère technique.\n"),

                ("section", "\n🔄 ROTATION\n"),
                ("texte", "Le bouton Rotation modifie l’orientation du bloc 3D affiché.\n"),
                ("texte", "Utiliser la rotation pour présenter la pierre dans le sens le plus lisible avant impression ou contrôle.\n"),

                ("section", "\n🖨 IMPRESSION\n"),
                ("texte", "Le bouton Imprimer génère la fiche du bloc avec son dessin et ses dimensions.\n"),
                ("texte", "Avant impression, vérifier que les cotes, les couleurs et les annotations sont correctes.\n"),

                ("section", "\n⚠️ BONNES PRATIQUES\n"),
                ("danger", "🔴 Toujours terminer un dessin avant d’en commencer un autre.\n"),
                ("danger", "🔴 Toujours vérifier Longueur, Hauteur et Profondeur avant impression.\n"),
                ("danger", "🔴 Toujours contrôler visuellement le résultat 3D.\n"),
                ("texte", "En cas d’erreur, supprimer l’élément incorrect puis recommencer proprement.\n"),
                ("ok", "✔ Un dessin propre produit un métré plus précis et un meilleur suivi chantier.\n"),
                ("fin", "\nFin du mode d’emploi Bloc 3D.\n"),
            ]

            contenu_depannage = [
                ("titre", "🔧 DÉPANNAGE — BLOC 3D\n"),
                ("section", "\n❌ PROBLÈME : La ligne part n’importe où\n"),
                ("texte", "➡️ Cliquer une fois pour réinitialiser.\n"),
                ("section", "\n❌ PROBLÈME : La ligne ne s’arrête pas\n"),
                ("texte", "➡️ Cliquer une fois pour arrêter.\n"),
                ("section", "\n❌ PROBLÈME : Rien ne se dessine\n"),
                ("texte", "➡️ Vérifier le mode actif.\n"),
                ("section", "\n❌ PROBLÈME : La courbe ne fonctionne pas\n"),
                ("texte", "➡️ Maintenir le clic et déplacer la souris.\n"),
                ("section", "\n❌ PROBLÈME : Le polygone ne se ferme pas\n"),
                ("texte", "➡️ Double clic ou revenir au point de départ.\n"),
                ("section", "\n❌ PROBLÈME : La forme est incorrecte\n"),
                ("liste", "➡️ Vérifier les points\n"),
                ("liste", "➡️ Éviter les croisements\n"),
                ("section", "\n❌ PROBLÈME : La 3D ne fonctionne pas\n"),
                ("liste", "➡️ Vérifier que la forme est fermée\n"),
                ("liste", "➡️ Vérifier les dimensions\n"),
                ("section", "\n❌ PROBLÈME : Volume incorrect\n"),
                ("texte", "➡️ Vérifier Longueur / Hauteur / Profondeur.\n"),
                ("section", "\n❌ PROBLÈME : Logiciel bloqué\n"),
                ("liste", "➡️ Enregistrer\n"),
                ("liste", "➡️ Fermer\n"),
                ("liste", "➡️ Réouvrir\n"),
                ("regle", "\n⚠️ RÈGLE FINALE\n🔴 Si quelque chose ne va pas : arrêter, cliquer une fois, recommencer calmement.\n"),
                ("danger", "Ne jamais cliquer rapidement partout.\n"),
            ]

            def afficher_contenu(_event=None) -> None:
                blocs = contenu_depannage if choix_var.get() == "🔧 Dépannage" else contenu_mode_emploi
                texte.configure(state="normal")
                texte.delete("1.0", "end")
                for tag, bloc in blocs:
                    texte.insert("end", bloc, tag)
                texte.configure(state="disabled")
                texte.yview_moveto(0)

            choix.bind("<<ComboboxSelected>>", afficher_contenu)
            afficher_contenu()

        bloc_dessin = ttk.LabelFrame(barre, text="Dessin", padding=6)
        bloc_dessin.pack(side="left", padx=(0, 8), anchor="n")
        ttk.Button(bloc_dessin, text="Ligne", command=lambda: choisir_mode("ligne")).grid(row=0, column=0, padx=(0, 6), pady=(0, 4), sticky="ew")
        ttk.Button(bloc_dessin, text="Pointillé", command=lambda: choisir_mode("pointille")).grid(row=0, column=1, pady=(0, 4), sticky="ew")
        ttk.Button(bloc_dessin, text="Polygone", command=lambda: choisir_mode("polygone")).grid(row=1, column=0, padx=(0, 6), sticky="ew")
        ttk.Button(bloc_dessin, text="Courbe", command=lambda: choisir_mode("arc")).grid(row=1, column=1, sticky="ew")

        bloc_edition = ttk.LabelFrame(barre, text="Édition / 3D", padding=6)
        bloc_edition.pack(side="left", padx=(0, 8), anchor="n")
        ttk.Button(bloc_edition, text="Texte", command=lambda: choisir_mode("texte")).grid(row=0, column=0, padx=(0, 6), pady=(0, 4), sticky="ew")
        ttk.Button(bloc_edition, text="Effacer dernier", command=effacer_dernier).grid(row=1, column=1, pady=(0, 4), sticky="ew")
        ttk.Button(bloc_edition, text="Transformer en 3D", command=transformer_en_3d).grid(row=2, column=0, columnspan=2, pady=(0, 4), sticky="ew")
        ttk.Button(bloc_edition, text="Rotation", command=rotation_bloc_3d).grid(row=3, column=0, padx=(0, 6), sticky="ew")
        ttk.Button(bloc_edition, text="Imprimer", command=lambda: imprimer_canvas(canvas, "Sanitaire", fenetre)).grid(row=4, column=0, columnspan=2, pady=(4, 0), sticky="ew")

        bloc_cotes = ttk.LabelFrame(barre, text="Dimensions / aide", padding=6)
        bloc_cotes.pack(side="left", anchor="n")

        bouton_couleur = ttk.Menubutton(bloc_cotes, text="Couleur")
        menu_couleur = tk.Menu(bouton_couleur, tearoff=False)
        menu_couleur.add_command(label="Vert - greffon", command=lambda: definir_couleur("#2E7D32"))
        menu_couleur.add_command(label="Rouge - réparation", command=lambda: definir_couleur("#C62828"))
        menu_couleur.add_command(label="Bleu - finition", command=lambda: definir_couleur("#1565C0"))
        menu_couleur.add_command(label="Noir - broche", command=lambda: definir_couleur("black"))
        bouton_couleur.configure(menu=menu_couleur)
        bouton_couleur.grid(row=0, column=0, columnspan=2, pady=(0, 4), sticky="ew")

        ttk.Label(bloc_cotes, text="Longueur").grid(row=1, column=0, padx=(0, 4), pady=(0, 4), sticky="e")
        ttk.Entry(bloc_cotes, textvariable=longueur_var, width=8).grid(row=1, column=1, pady=(0, 4), sticky="w")
        ttk.Label(bloc_cotes, text="Hauteur").grid(row=2, column=0, padx=(0, 4), pady=(0, 4), sticky="e")
        ttk.Entry(bloc_cotes, textvariable=hauteur_var, width=8).grid(row=2, column=1, pady=(0, 4), sticky="w")
        ttk.Label(bloc_cotes, text="Profondeur").grid(row=3, column=0, padx=(0, 4), pady=(0, 4), sticky="e")
        ttk.Entry(bloc_cotes, textvariable=largeur_var, width=8).grid(row=3, column=1, pady=(0, 4), sticky="w")

        button_mode_emploi = tk.Button(bloc_cotes, text="Mode d'emploi", command=afficher_mode_emploi)
        button_mode_emploi.config(
            bg="#FFD700",
            fg="red",
            font=("Arial", 12, "bold"),
            activebackground="#FFC300",
            padx=10,
            pady=4,
        )
        button_mode_emploi["highlightbackground"] = "#FFD700"
        button_mode_emploi.grid(row=4, column=0, columnspan=2, sticky="ew")

        canvas.bind("<Button-1>", clic_canvas)
        canvas.bind("<B1-Motion>", deformation_courbe)
        canvas.bind("<ButtonRelease-1>", terminer_deplacement_texte)
        canvas.bind("<Double-Button-1>", fermer_polygone)
        canvas.bind("<Configure>", lambda _event: dessiner_quadrillage())
        dessiner_quadrillage()
        if dessin_path is not None:
            charger_dessin_3d(dessin_path)

    def _afficher_plan(self, image_path: Path, mode_affichage: str = "plan") -> None:
        fenetre = tk.Toplevel(self)
        fenetre.title("Plan généré")
        fenetre.geometry("1700x1050")
        fenetre.minsize(1500, 900)

        image_originale = Image.open(image_path).convert("RGB")
        if mode_affichage == "photo":
            image_plan_affichee = image_originale.copy()
        else:
            image_plan_affichee = image_originale.copy()
        chemin_numeros = image_path.with_name(f"{image_path.stem}_numeros.json")
        chemin_zones = image_path.with_name(f"{image_path.stem}_zones.json")
        numero_image_ouverte = re.search(r"(PH|PL)\s*0*(\d+)", image_path.stem.upper())
        if numero_image_ouverte:
            numero_image_ouverte = numero_image_ouverte.group(2)
            dossiers_json = (image_path.parent, image_path.parent.parent / "Photos", image_path.parent.parent / "Plans")
            if not chemin_numeros.exists():
                for dossier_json in dossiers_json:
                    for fichier_json in dossier_json.glob("*_numeros.json"):
                        numero_json = re.search(r"(PH|PL)\s*0*(\d+)", fichier_json.stem.upper())
                        if numero_json and numero_json.group(2) == numero_image_ouverte:
                            chemin_numeros = fichier_json
                            break
                    if chemin_numeros.exists():
                        break
            if not chemin_zones.exists():
                for dossier_json in dossiers_json:
                    for fichier_json in dossier_json.glob("*_zones.json"):
                        numero_json = re.search(r"(PH|PL)\s*0*(\d+)", fichier_json.stem.upper())
                        if numero_json and numero_json.group(2) == numero_image_ouverte:
                            chemin_zones = fichier_json
                            break
                    if chemin_zones.exists():
                        break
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
        for numero in numeros:
            match_numero = re.fullmatch(r"(PH|PL|DS)\s*0*(\d+)", str(numero.get("numero", "")).upper())
            if match_numero:
                code_numero, valeur_numero = match_numero.groups()
                compteurs_image[code_numero] = max(compteurs_image[code_numero], int(valeur_numero))
        type_numero = tk.StringVar(value="")
        numero_actif = tk.StringVar(value="")
        mode_dessin = tk.StringVar(value="")
        debut_zone = None
        points_crayon = []
        apercu_zone_id = None
        ligne_temporaire_id = None
        bouton_gauche_enfonce = False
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
                            texte_id = canvas.create_text(
                                (x + annotation.get("dx", 0)) * facteur,
                                (y + annotation.get("dy", 0)) * facteur,
                                text=annotation["texte"],
                                fill="black",
                                font=("Arial", 20, "bold"),
                            )
                            annotation["canvas_id"] = texte_id
                            zone_ids.append(texte_id)
                            position_drag = {}

                            def debut_deplacement_texte(event, texte_id=texte_id, position_drag=position_drag):
                                position_drag["x"] = canvas.canvasx(event.x)
                                position_drag["y"] = canvas.canvasy(event.y)
                                canvas.tag_raise(texte_id)
                                return "break"

                            def deplacer_texte(event, annotation=annotation, texte_id=texte_id, position_drag=position_drag):
                                if "x" not in position_drag or "y" not in position_drag:
                                    return "break"
                                x_canvas = canvas.canvasx(event.x)
                                y_canvas = canvas.canvasy(event.y)
                                dx_canvas = x_canvas - position_drag["x"]
                                dy_canvas = y_canvas - position_drag["y"]
                                position_drag["x"] = x_canvas
                                position_drag["y"] = y_canvas
                                canvas.move(texte_id, dx_canvas, dy_canvas)
                                facteur = zoom.get()
                                annotation["dx"] = annotation.get("dx", 0) + dx_canvas / facteur
                                annotation["dy"] = annotation.get("dy", 0) + dy_canvas / facteur
                                return "break"

                            def finir_deplacement_texte(_event, position_drag=position_drag):
                                position_drag.clear()
                                sauvegarder_zones()
                                return "break"

                            canvas.tag_bind(texte_id, "<ButtonPress-1>", debut_deplacement_texte)
                            canvas.tag_bind(texte_id, "<B1-Motion>", deplacer_texte)
                            canvas.tag_bind(texte_id, "<ButtonRelease-1>", finir_deplacement_texte)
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
                oval_id = canvas.create_oval(
                    x - rayon,
                    y - rayon,
                    x + rayon,
                    y + rayon,
                    outline="black",
                    width=2,
                    fill=remplissage,
                )
                texte_id = canvas.create_text(
                    x,
                    y,
                    text=str(numero["numero"]),
                    fill="black",
                    font=("Arial", taille_texte, "bold"),
                )
                zone_ids.extend([oval_id, texte_id])

                position_drag = {}

                def debut_deplacement_numero(event, oval_id=oval_id, texte_id=texte_id, position_drag=position_drag):
                    position_drag["x"] = canvas.canvasx(event.x)
                    position_drag["y"] = canvas.canvasy(event.y)
                    canvas.tag_raise(oval_id)
                    canvas.tag_raise(texte_id)
                    return "break"

                def deplacer_numero(event, numero=numero, oval_id=oval_id, texte_id=texte_id, position_drag=position_drag):
                    if "x" not in position_drag or "y" not in position_drag:
                        return "break"
                    x_canvas = canvas.canvasx(event.x)
                    y_canvas = canvas.canvasy(event.y)
                    dx_canvas = x_canvas - position_drag["x"]
                    dy_canvas = y_canvas - position_drag["y"]
                    position_drag["x"] = x_canvas
                    position_drag["y"] = y_canvas
                    canvas.move(oval_id, dx_canvas, dy_canvas)
                    canvas.move(texte_id, dx_canvas, dy_canvas)
                    facteur = zoom.get()
                    numero["x"] = numero.get("x", 0) + dx_canvas / facteur
                    numero["y"] = numero.get("y", 0) + dy_canvas / facteur
                    return "break"

                def finir_deplacement_numero(_event, position_drag=position_drag):
                    position_drag.clear()
                    sauvegarder_numeros()
                    return "break"

                for item_id in (oval_id, texte_id):
                    canvas.tag_bind(item_id, "<ButtonPress-1>", debut_deplacement_numero)
                    canvas.tag_bind(item_id, "<B1-Motion>", deplacer_numero)
                    canvas.tag_bind(item_id, "<ButtonRelease-1>", finir_deplacement_numero)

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
                if "annotations" in zone_json:
                    zone_json["annotations"] = [
                        {cle: valeur for cle, valeur in annotation.items() if cle != "canvas_id"}
                        for annotation in zone_json["annotations"]
                    ]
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

        def rotation_gauche() -> None:
            nonlocal image_originale, image_plan_affichee
            image_originale = image_originale.rotate(-90, expand=True)
            image_plan_affichee = image_plan_affichee.rotate(-90, expand=True)
            afficher_image()

        def rotation_droite() -> None:
            nonlocal image_originale, image_plan_affichee
            image_originale = image_originale.rotate(90, expand=True)
            image_plan_affichee = image_plan_affichee.rotate(90, expand=True)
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
            texte_id = annotations[-1].get("canvas_id")
            if texte_id is not None:
                facteur = zoom.get()
                canvas.move(texte_id, dx * facteur, dy * facteur)
            sauvegarder_zones()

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
            choix = simpledialog.askstring("Numéro", "Numéro d'élément (PH01 / PL01 / DS01) :", parent=fenetre)
            if not choix:
                return
            choix = choix.strip().upper()
            match = re.fullmatch(r"(PH|PL|DS)\s*0*(\d+)", choix)
            if not match:
                messagebox.showerror("Numéro", "Numéro invalide. Utilisez PH01, PL01 ou DS01.", parent=fenetre)
                return
            code, numero = match.groups()
            type_numero.set(code)
            numero_actif.set(f"{code}{int(numero):02d}")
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
            numero = numero_actif.get()
            if code not in compteurs_image or not numero:
                return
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
            mode_dessin.set("")
            type_numero.set("")
            numero_actif.set("")

        def arreter_numero(_event=None) -> str:
            if mode_dessin.get() == "numero":
                mode_dessin.set("")
                type_numero.set("")
                numero_actif.set("")
                return "break"
            return ""

        def debuter_zone(event) -> None:
            nonlocal debut_zone, points_crayon, apercu_zone_id, ligne_temporaire_id, dernier_contour_crayon, bouton_gauche_enfonce
            bouton_gauche_enfonce = True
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
            if not bouton_gauche_enfonce or not (event.state & 0x100):
                if ligne_temporaire_id is not None:
                    canvas.delete(ligne_temporaire_id)
                    ligne_temporaire_id = None
                return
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
            nonlocal debut_zone, points_crayon, apercu_zone_id, ligne_temporaire_id, dernier_contour_crayon, bouton_gauche_enfonce
            bouton_gauche_enfonce = False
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
        ttk.Button(bloc_vue, text="100%", command=zoom_100).grid(row=0, column=2, padx=(0, 6), sticky="ew")
        ttk.Button(bloc_vue, text="Rotation gauche (-90°)", command=rotation_gauche).grid(
            row=0, column=3, padx=(0, 6), sticky="ew"
        )
        ttk.Button(bloc_vue, text="Rotation droite (+90°)", command=rotation_droite).grid(
            row=0, column=4, sticky="ew"
        )

        canvas.bind("<Button-1>", debuter_zone)
        canvas.bind("<B1-Motion>", deplacer_zone)
        canvas.bind("<ButtonRelease-1>", valider_zone)
        canvas.bind("<Button-3>", arreter_numero)
        fenetre.bind("<Escape>", arreter_numero)

        afficher_image()

    def _dossier_elements_chantier(self, code: str = "PH") -> Path:
            sous_dossiers = {"PH": "Photos", "PL": "Plans", "DS": "Dessins"}
            code = code.upper()
            if code not in sous_dossiers:
                raise ValueError(f"Type d'élément inconnu : {code}")
            dossier = self._dossier_chantier_selectionne() / sous_dossiers[code]
            dossier.mkdir(parents=True, exist_ok=True)
            return dossier

    def _chemin_compteurs_elements(self, dossier_elements: Path) -> Path:
            return dossier_elements.parent / "compteurs.json"

    def _lire_compteurs_elements(self, dossier_elements: Path) -> dict:
            compteurs = {"PH": 0, "PL": 0, "DS": 0}
            if dossier_elements.exists():
                for fichier in dossier_elements.iterdir():
                    match = re.fullmatch(r"(PH|PL|DS)\s?(\d+).*", fichier.stem.upper())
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

    def _prochain_numero_dessin_associe(self) -> str:
            dossier_chantier = self._dossier_chantier_selectionne()
            dossiers_sources = (dossier_chantier / "Photos", dossier_chantier / "Plans")
            dossier_dessins = dossier_chantier / "Dessins"
            numeros_sources = set()
            numeros_dessins = set()

            for dossier in dossiers_sources:
                if not dossier.exists():
                    continue
                for fichier in dossier.iterdir():
                    match = re.match(r"(PH|PL)\s?(\d+)", fichier.stem.upper())
                    if match:
                        numeros_sources.add(int(match.group(2)))

            if dossier_dessins.exists():
                for fichier in dossier_dessins.iterdir():
                    match = re.match(r"DS\s?(\d+)", fichier.stem.upper())
                    if match:
                        numeros_dessins.add(int(match.group(1)))

            for numero in sorted(numeros_sources):
                if numero not in numeros_dessins:
                    return f"DS{numero:02d}"

            prochain = (max(numeros_dessins) + 1) if numeros_dessins else 1
            return f"DS{prochain:02d}"

    def _consommer_numero_element(self, dossier: Path, code: str) -> str:
            code = code.upper()
            compteurs = self._lire_compteurs_elements(dossier)
            numero = compteurs.get(code, 0) + 1
            return f"{code}{numero:02d}"

    def _valider_numero_element(self, dossier: Path, code: str, numero: str) -> None:
            code = code.upper()
            match = re.fullmatch(rf"{re.escape(code)}(\d+)", numero.upper())
            if not match:
                return
            return None

    def importer_photos_sanitaire(self) -> None:
        nom = self._nom_chantier_selectionne()
        if not nom:
            messagebox.showerror("Import photos", "Aucun sanitaire sélectionné.")
            return

        dossier_chantier = dossier_chantiers() / nom
        if not dossier_chantier.exists():
            messagebox.showerror("Import photos", "Dossier sanitaire introuvable.")
            return

        dossier_elements = self._dossier_elements_chantier("PH")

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
            messagebox.showerror("Photo en plan", "Aucun sanitaire sélectionné.")
            return

        dossier_chantier = dossier_chantiers() / nom
        dossier_photos = dossier_chantier / "Photos"
        dossier_plans = dossier_chantier / "Plans"
        dossier_dessins = dossier_chantier / "Dessins"
        if not dossier_photos.exists():
            messagebox.showerror("Photo en plan", f"Dossier Photos introuvable :\n{dossier_photos}")
            return

        def lister_elements_existants() -> list[tuple[str, str, Path]]:
            elements = []
            dossiers = (
                ("PH", "Photo", dossier_photos),
                ("PL", "Plan", dossier_plans),
                ("DS", "Dessin", dossier_dessins),
            )
            for prefixe, libelle, dossier in dossiers:
                if not dossier.exists():
                    continue
                for fichier in sorted(dossier.iterdir(), key=lambda p: p.name.lower()):
                    if not fichier.is_file():
                        continue
                    if not fichier.name.lower().endswith((".png", ".jpg", ".jpeg", ".pdf")):
                        continue
                    match = re.search(r"\d+", fichier.stem)
                    numero = f"{prefixe}{int(match.group(0)):02d}" if match else prefixe
                    elements.append((numero, libelle, fichier))
            return sorted(elements, key=lambda item: (item[1], item[2].name.lower()))

        def choisir_element_existant() -> Path | None:
            elements = lister_elements_existants()
            if not elements:
                return None

            selection = {"path": None}
            win = tk.Toplevel(self)
            win.title("Photos / Plans / Dessins")
            win.geometry("780x430")
            win.minsize(680, 360)
            win.transient(self)

            frame = ttk.Frame(win, padding=12)
            frame.pack(fill="both", expand=True)
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)

            colonnes = ("numero", "type", "fichier")
            tree = ttk.Treeview(frame, columns=colonnes, show="headings", height=14)
            tree.heading("numero", text="Numéro")
            tree.heading("type", text="Type")
            tree.heading("fichier", text="Fichier")
            tree.column("numero", width=90, anchor="w")
            tree.column("type", width=110, anchor="w")
            tree.column("fichier", width=520, anchor="w")
            tree.grid(row=0, column=0, sticky="nsew")

            scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
            scroll.grid(row=0, column=1, sticky="ns")
            tree.configure(yscrollcommand=scroll.set)

            chemins = {}

            def remplir_liste() -> None:
                chemins.clear()
                elements_tree = tree.get_children()
                if elements_tree:
                    tree.delete(*elements_tree)
                for index, (numero, libelle, fichier) in enumerate(lister_elements_existants()):
                    iid = str(index)
                    chemins[iid] = fichier
                    tree.insert("", "end", iid=iid, values=(numero, libelle, fichier.name))
                if chemins:
                    tree.selection_set("0")
                    tree.focus("0")

            remplir_liste()

            def valider(_event=None) -> None:
                sel = tree.selection()
                if not sel:
                    return
                selection["path"] = chemins.get(sel[0])
                win.destroy()

            def supprimer_selection() -> None:
                sel = tree.selection()
                if not sel:
                    return
                fichier = chemins.get(sel[0])
                if fichier is None:
                    return
                if not messagebox.askyesno("Supprimer", f"Supprimer ce fichier ?\n{fichier.name}", parent=win):
                    return
                try:
                    fichier.unlink()
                    remplir_liste()
                except Exception as erreur:
                    messagebox.showerror("Supprimer", f"Impossible de supprimer le fichier:\n{erreur}", parent=win)

            def renommer_selection() -> None:
                sel = tree.selection()
                if not sel:
                    return
                fichier = chemins.get(sel[0])
                if fichier is None:
                    return
                nouveau_nom = simpledialog.askstring(
                    "Renommer",
                    "Nouveau nom du fichier :",
                    initialvalue=fichier.name,
                    parent=win,
                )
                if not nouveau_nom:
                    return
                nouveau_nom = nouveau_nom.strip()
                if not nouveau_nom:
                    return
                nouveau_chemin = fichier.with_name(nouveau_nom)
                if nouveau_chemin.suffix == "":
                    nouveau_chemin = nouveau_chemin.with_suffix(fichier.suffix)
                if nouveau_chemin.exists():
                    messagebox.showerror("Renommer", "Un fichier porte déjà ce nom.", parent=win)
                    return
                try:
                    fichier.rename(nouveau_chemin)
                    remplir_liste()
                except Exception as erreur:
                    messagebox.showerror("Renommer", f"Impossible de renommer le fichier:\n{erreur}", parent=win)

            def annuler() -> None:
                win.destroy()

            boutons = ttk.Frame(frame)
            boutons.grid(row=1, column=0, columnspan=2, sticky="e", pady=(10, 0))
            ttk.Button(boutons, text="Annuler", command=annuler).pack(side="right")
            ttk.Button(boutons, text="Ouvrir", command=valider).pack(side="right", padx=(0, 8))
            ttk.Button(boutons, text="Renommer", command=renommer_selection).pack(side="right", padx=(0, 8))
            ttk.Button(boutons, text="Supprimer", command=supprimer_selection).pack(side="right", padx=(0, 8))

            tree.bind("<Double-Button-1>", valider)
            win.grab_set()
            self.wait_window(win)
            return selection["path"]

        element_path = choisir_element_existant()
        if element_path:
            if element_path.suffix.lower() == ".pdf":
                _ouvrir_path(element_path)
            else:
                mode = "photo" if element_path.parent == dossier_photos else "plan"
                self._afficher_plan(element_path, mode_affichage=mode)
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
            plans_existants = sorted(dossier_plans.glob("PL*_Plan.png")) + sorted(dossier_photos.glob("PL*_Plan.png"))
            if plans_existants:
                plan_path = filedialog.askopenfilename(
                    title="Choisir un plan généré",
                    initialdir=plans_existants[0].parent,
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

        # améliorer contraste
        gris = cv2.equalizeHist(gris)

        # flou plus fort pour enlever le bruit
        gris = cv2.GaussianBlur(gris, (7, 7), 0)

        # détection contours plus propre
        contours = cv2.Canny(gris, 30, 100)

        # épaissir les traits
        kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (2, 2))
        contours = cv2.dilate(contours, kernel)

        # fond blanc
        plan = 255 - contours

        dossier_plans.mkdir(parents=True, exist_ok=True)
        match_photo = re.match(r"PH\s*0*(\d+)", source.stem.upper())
        if match_photo:
            numero_plan = f"PL{int(match_photo.group(1)):02d}"
            self._valider_numero_element(dossier_plans, "PL", numero_plan)
        else:
            numero_plan = self._consommer_numero_element(dossier_plans, "PL")
        sortie = dossier_plans / f"{numero_plan}_Plan.png"
        cv2.imwrite(str(sortie), plan)
        messagebox.showinfo("Photo en plan", f"Plan généré :\n{sortie}")
        self._afficher_plan(sortie)


print("JE SUIS DANS LE BON FICHIER")

if __name__ == "__main__":
    app = HorizonProApp()
    app.mainloop()
