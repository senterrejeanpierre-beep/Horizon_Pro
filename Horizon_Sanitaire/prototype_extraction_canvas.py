#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import json
from collections import Counter
from pathlib import Path
import tkinter as tk

import main


DRAWING_PATH = Path(
    "/Users/senterre/Desktop/Horizon_Sanitaire_Data/Chantiers/001_Porche Blanmont/Dessins/DS01_Pierre_3D.json"
)


OPTIONS_BY_TYPE = {
    "rectangle": ("fill", "outline", "width", "dash", "stipple", "state"),
    "line": ("fill", "width", "smooth", "dash", "capstyle", "joinstyle", "arrow", "state"),
    "text": ("text", "font", "fill", "anchor", "justify", "width", "state"),
    "image": ("image", "anchor", "state"),
}


def load_source_canvas(root: tk.Tk, drawing_path: Path) -> tuple[tk.Canvas, dict]:
    data = json.loads(drawing_path.read_text(encoding="utf-8"))
    canvas = tk.Canvas(root, width=1000, height=700, bg="white")
    canvas.pack()

    for obj in data.get("objets", []):
        obj_type = obj.get("type")
        color = obj.get("couleur") or "black"
        tag = obj.get("tag") or ""
        tags = (tag, "dessin_3d") if obj_type == "3d" else (tag,)

        for item in obj.get("ids", []):
            coords = item.get("coords") or []
            item_type = item.get("type_canvas")
            if item_type == "line" and len(coords) >= 4:
                canvas.create_line(
                    *coords,
                    fill=color,
                    width=2,
                    smooth=(obj_type == "courbe"),
                    tags=tags,
                )
            elif item_type == "polygon" and len(coords) >= 6:
                canvas.create_polygon(
                    *coords,
                    outline=color,
                    fill="",
                    width=2,
                    tags=tags,
                )

    cotes = data.get("cotes", {})
    dimensions = "\n".join(
        [
            f"Longueur : {cotes.get('longueur', '')} cm",
            f"Hauteur : {cotes.get('hauteur', '')} cm",
            f"Profondeur : {cotes.get('largeur', '')} cm",
        ]
    )
    canvas.create_text(
        20,
        20,
        text=dimensions,
        anchor="nw",
        font=("Helvetica", 14, "bold"),
        tags=("infos_cotes_3d",),
    )

    return canvas, data


def find_final_print_canvas(root: tk.Tk) -> tk.Canvas:
    for window in root.winfo_children():
        if isinstance(window, tk.Toplevel) and window.title() == "Impression sanitaire":
            for child in window.winfo_children():
                if isinstance(child, tk.Canvas):
                    return child
    raise RuntimeError("Canvas final 'Impression sanitaire' introuvable.")


def extract_canvas_items(canvas: tk.Canvas) -> list[dict]:
    extracted = []
    for item_id in canvas.find_all():
        item_type = canvas.type(item_id)
        if item_type not in OPTIONS_BY_TYPE:
            continue

        options = {}
        missing = []
        for option in OPTIONS_BY_TYPE[item_type]:
            try:
                options[option] = canvas.itemcget(item_id, option)
            except tk.TclError:
                missing.append(option)

        extracted.append(
            {
                "id": item_id,
                "type": item_type,
                "coords": canvas.coords(item_id),
                "tags": canvas.gettags(item_id),
                "options": options,
                "missing_options": missing,
            }
        )
    return extracted


def print_report(drawing_path: Path, source_data: dict, extracted: list[dict]) -> None:
    counts = Counter(item["type"] for item in extracted)
    print("RAPPORT EXTRACTION CANVAS FINAL")
    print("=" * 80)
    print(f"Dessin source utilise pour generer la feuille: {drawing_path}")
    print(f"Numero dessin: {source_data.get('numero', '')}")
    print()
    print("NOMBRE REEL D'OBJETS EXTRAITS")
    print(f"rectangles: {counts.get('rectangle', 0)}")
    print(f"lignes:     {counts.get('line', 0)}")
    print(f"textes:     {counts.get('text', 0)}")
    print(f"images:     {counts.get('image', 0)}")
    print()
    print("LISTE REELLE DES OBJETS EXTRAITS")
    print("-" * 80)
    for index, item in enumerate(extracted, start=1):
        print(f"{index:03d}. id={item['id']} type={item['type']}")
        print(f"     coords={item['coords']}")
        print(f"     tags={item['tags']}")
        for key, value in item["options"].items():
            print(f"     {key}={value!r}")
        if item["missing_options"]:
            print(f"     options_introuvables={item['missing_options']}")
        print()

    print("INFORMATIONS REELLEMENT PERDUES / NON PRESENTES DANS LA FEUILLE FINALE")
    print("-" * 80)
    print("- Les polygones source ne sont plus des objets 'polygon' dans la feuille finale;")
    print("  ils apparaissent comme des objets 'line' fermes si leur contour a ete recopie.")
    print("- Le type metier original des objets source n'est pas conserve sur les items finaux.")
    print("- Les tags source du dessin ne sont pas presents sur les items crees dans la feuille finale.")
    print("- L'image donne une reference Tk interne; le chemin fichier original n'est pas une option Canvas.")
    print("- Les options non recopiees par imprimer_canvas() depuis le canvas source ne sont pas recuperables ici.")


def main_cli() -> None:
    if not DRAWING_PATH.exists():
        raise FileNotFoundError(DRAWING_PATH)

    root = tk.Tk()
    root.title("Prototype extraction Canvas")

    try:
        main.choisir_taille = lambda parent=None: "moyen"
        source_canvas, source_data = load_source_canvas(root, DRAWING_PATH)
        root.update_idletasks()

        main.imprimer_canvas(source_canvas, "Sanitaire", root)
        root.update_idletasks()

        final_canvas = find_final_print_canvas(root)
        extracted = extract_canvas_items(final_canvas)
        print_report(DRAWING_PATH, source_data, extracted)
    finally:
        root.destroy()


if __name__ == "__main__":
    main_cli()
