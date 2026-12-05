# -*- coding: utf-8 -*-
"""Vuelca el esqueleto de un pptx: título de cada diapositiva y su texto.

Sirve para preparar el guion de un tema sin abrir PowerPoint.
Uso:  python -I herramientas/esquema-pptx.py "ruta.pptx" [ancho]
"""
import sys

from pptx import Presentation

# Las presentaciones usan fuentes de símbolos (Wingdings) cuyos caracteres no
# existen en la consola: se sustituyen en lugar de abortar.
sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def texto(formas, acc):
    for f in formas:
        if f.shape_type == 6:          # grupo
            texto(f.shapes, acc)
        elif f.has_text_frame and f.text_frame.text.strip():
            acc.append(f)
    return acc


def main(ruta, ancho=70):
    pres = Presentation(ruta)
    for n, d in enumerate(pres.slides, 1):
        oculta = d._element.get("show") == "0"
        tit = d.shapes.title
        el_tit = tit._element if tit is not None else None
        titulo = tit.text_frame.text.strip().replace("\n", " ") if tit is not None else ""
        print("\n%2d.%s %s" % (n, " [oculta]" if oculta else "", titulo or "(sin título)"))
        for f in texto(d.shapes, []):
            if f._element is el_tit:
                continue
            for p in f.text_frame.paragraphs:
                t = "".join(r.text for r in p.runs).strip()
                if t:
                    print("    %s%s" % ("  " * p.level, t[:ancho]))


if __name__ == "__main__":
    main(sys.argv[1], int(sys.argv[2]) if len(sys.argv) > 2 else 70)
