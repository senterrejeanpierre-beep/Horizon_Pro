#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import sys
import tkinter as tk

import main as horizon
from prototype_extraction_canvas import (
    DRAWING_PATH,
    extract_canvas_items,
    find_final_print_canvas,
    load_source_canvas,
)


def _hex_to_nscolor(value):
    from AppKit import NSColor

    if not value:
        return None
    if value == "black":
        return NSColor.blackColor()
    if value == "white":
        return NSColor.whiteColor()
    if isinstance(value, str) and value.startswith("#") and len(value) == 7:
        r = int(value[1:3], 16) / 255.0
        g = int(value[3:5], 16) / 255.0
        b = int(value[5:7], 16) / 255.0
        return NSColor.colorWithCalibratedRed_green_blue_alpha_(r, g, b, 1.0)
    return NSColor.blackColor()


def _font_from_tk(font_value):
    from AppKit import NSFont

    parts = str(font_value or "").split()
    size = 12.0
    bold = False
    for part in parts:
        if part.isdigit():
            size = float(part)
        elif part.lower() == "bold":
            bold = True
    if bold:
        return NSFont.boldSystemFontOfSize_(size)
    return NSFont.systemFontOfSize_(size)


def _text_point(coords, text, font, anchor):
    x = coords[0] if coords else 0.0
    y = coords[1] if len(coords) > 1 else 0.0
    size = text.size()
    width = size.width
    height = size.height

    if anchor in ("center", "c"):
        return x - width / 2.0, y - height / 2.0
    if anchor in ("e", "ne", "se"):
        x -= width
    elif anchor in ("n", "s"):
        x -= width / 2.0

    if anchor in ("w", "e", "center", "c"):
        y -= height / 2.0
    elif anchor in ("sw", "s", "se"):
        y -= height

    return x, y


def run_macos_print_test(objects, width, height) -> bool:
    try:
        from AppKit import (
            NSApplication,
            NSAttributedString,
            NSBezierPath,
            NSColor,
            NSFontAttributeName,
            NSForegroundColorAttributeName,
            NSMakePoint,
            NSMakeRect,
            NSPrintInfo,
            NSPrintOperation,
            NSView,
        )
    except Exception as exc:
        print(f"ECHEC: import AppKit/PyObjC impossible: {exc}")
        return False

    class ExtractedPrintView(NSView):
        def isFlipped(self):
            return True

        def drawRect_(self, rect):
            NSColor.whiteColor().setFill()
            NSBezierPath.fillRect_(self.bounds())

            for item in objects:
                item_type = item["type"]
                coords = item["coords"]
                options = item["options"]

                if item_type == "rectangle" and len(coords) >= 4:
                    fill = _hex_to_nscolor(options.get("fill"))
                    outline = _hex_to_nscolor(options.get("outline"))
                    path = NSBezierPath.bezierPathWithRect_(
                        NSMakeRect(coords[0], coords[1], coords[2] - coords[0], coords[3] - coords[1])
                    )
                    if fill:
                        fill.setFill()
                        path.fill()
                    if outline:
                        outline.setStroke()
                        path.setLineWidth_(float(options.get("width") or 1))
                        path.stroke()

                elif item_type == "line" and len(coords) >= 4:
                    color = _hex_to_nscolor(options.get("fill"))
                    if color:
                        color.setStroke()
                    path = NSBezierPath.bezierPath()
                    path.moveToPoint_(NSMakePoint(coords[0], coords[1]))
                    for x, y in zip(coords[2::2], coords[3::2]):
                        path.lineToPoint_(NSMakePoint(x, y))
                    path.setLineWidth_(float(options.get("width") or 1))
                    path.stroke()

                elif item_type == "text" and len(coords) >= 2:
                    font = _font_from_tk(options.get("font"))
                    color = _hex_to_nscolor(options.get("fill")) or NSColor.blackColor()
                    text = NSAttributedString.alloc().initWithString_attributes_(
                        options.get("text") or "",
                        {
                            NSFontAttributeName: font,
                            NSForegroundColorAttributeName: color,
                        },
                    )
                    x, y = _text_point(coords, text, font, options.get("anchor") or "center")
                    text.drawAtPoint_(NSMakePoint(x, y))

    try:
        NSApplication.sharedApplication()
        view = ExtractedPrintView.alloc().initWithFrame_(NSMakeRect(0, 0, width, height))
        print_info = NSPrintInfo.sharedPrintInfo().copy()
        print_info.setOrientation_(1)
        operation = NSPrintOperation.printOperationWithView_printInfo_(view, print_info)
        operation.setShowsPrintPanel_(True)
        operation.setShowsProgressPanel_(True)
        return bool(operation.runOperation())
    except Exception as exc:
        print(f"ECHEC: operation impression impossible: {exc}")
        return False


def main() -> int:
    if sys.platform != "darwin":
        print("ECHEC: ce test est macOS uniquement")
        return 1

    root = tk.Tk()
    root.title("Test impression feuille extraite")
    root.geometry("360x120")

    result = {"ok": False}

    def start_test():
        horizon.choisir_taille = lambda parent=None: "moyen"
        source_canvas, _source_data = load_source_canvas(root, DRAWING_PATH)
        root.update_idletasks()

        horizon.imprimer_canvas(source_canvas, "Sanitaire", root)
        root.update_idletasks()

        final_canvas = find_final_print_canvas(root)
        extracted = [
            item
            for item in extract_canvas_items(final_canvas)
            if item["type"] in ("rectangle", "line", "text")
        ]

        print("OBJETS TESTES: rectangles/lignes/textes uniquement")
        print(f"rectangles={sum(1 for item in extracted if item['type'] == 'rectangle')}")
        print(f"lignes={sum(1 for item in extracted if item['type'] == 'line')}")
        print(f"textes={sum(1 for item in extracted if item['type'] == 'text')}")

        result["ok"] = run_macos_print_test(extracted, 1123, 794)
        root.after(100, root.destroy)

    tk.Label(root, text="Test impression native depuis objets extraits").pack(pady=20)
    root.after(300, start_test)
    root.mainloop()

    print("SUCCES" if result["ok"] else "ECHEC")
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
