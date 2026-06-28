#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

from pathlib import Path

import main as horizon
from prototype_extraction_canvas import (
    DRAWING_PATH,
    extract_canvas_items,
    find_final_print_canvas,
    load_source_canvas,
)
import tkinter as tk


OUT = Path("/private/tmp/horizon_sanitaire_feuille_test.ps")


def main() -> int:
    root = tk.Tk()
    root.withdraw()
    try:
        horizon.choisir_taille = lambda parent=None: "moyen"
        source_canvas, _source_data = load_source_canvas(root, DRAWING_PATH)
        root.update_idletasks()

        horizon.imprimer_canvas(source_canvas, "Sanitaire", root)
        root.update_idletasks()

        feuille = find_final_print_canvas(root)
        feuille.update_idletasks()
        extracted = extract_canvas_items(feuille)

        ps = feuille.postscript(
            colormode="color",
            x=0,
            y=0,
            width=1123,
            height=794,
            pagewidth="1123p",
            pageheight="794p",
        )
        OUT.write_text(ps, encoding="utf-8", errors="replace")

        print(f"POSTSCRIPT={OUT}")
        print(f"TAILLE_POSTSCRIPT={len(ps)}")
        print("OBJETS_CANVAS")
        for item in extracted:
            print(f"{item['id']}|{item['type']}|{item['coords']}|{item['options']}")
        print("MARQUEURS_POSTSCRIPT")
        for marker in (
            "Horizon Sanitaire",
            "001_Porche Blanmont",
            "29/05/2026",
            "Dimensions",
            "Longueur",
            "TkPhoto",
            "colorimage",
            "image",
            "curveto",
            "lineto",
            "rectfill",
        ):
            print(f"{marker}={marker in ps}")
    finally:
        root.destroy()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
