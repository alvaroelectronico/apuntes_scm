# -*- coding: utf-8 -*-
"""Extrae figuras vectoriales de un pptx de la asignatura.

Exporta la presentación completa a PDF con PowerPoint (vectorial) y recorta
cada figura usando las coordenadas reales de las formas que la componen, de
modo que el resultado es un PDF de una página por figura, sin título de
diapositiva ni pies de fuente.

Uso:  python herramientas/extraer-figuras.py tema-01
"""
import os
import sys

import fitz  # pymupdf
from pptx import Presentation

EMU_POR_PUNTO = 12700
MARGEN = 4  # puntos de aire alrededor de la figura

# Por tema: pptx de origen y figuras a extraer.
#   nombre del fichero -> (nº de diapositiva, índices 1..n de las formas que
#   forman la figura [, recorte extra en puntos (arriba, derecha, abajo,
#   izquierda) para quitar restos que la forma arrastra])
TEMAS = {
    "tema-01": {
        "pptx": (
            r"C:\Users\alvaro\OneDrive - Universidad Politécnica de Madrid"
            r"\docencia\rs_teams\General\tema1_concepto_rs\RS_T1_ConceptoRS.pptx"
        ),
        "figuras": {
            "red-cerveza":        (6,  list(range(3, 29))),
            "actores-lambert":    (7,  [1]),
            "red-multiplanta":    (9,  list(range(2, 80))),
            "cadena-compleja":    (10, [2]),
            "scor":               (12, [2]),
            "subsistemas":        (13, [1, 2, 3, 5, 6, 7, 8, 9] + list(range(10, 28))),
            "flujos":             (15, [3]),
            "logistica-scm":      (17, list(range(4, 58))),
            "niveles-decision":   (19, list(range(3, 10))),
            "cycle-view":         (25, [4]),
            "codp":               (27, [2, 3]),
            "to-order-to-stock":  (28, list(range(2, 40))),
            "dell-directa":       (29, [2]),
            "dell-tradicional":   (30, [3]),
            "dell-merge":         (31, [3]),
            "dell-distribuidor":  (34, [2]),
            "ciclo-quote-to-cash": (35, list(range(3, 10))),
            "qtc-ptp":            (36, list(range(3, 10))),
            "cash-to-cash":       (37, list(range(3, 12))),
        },
    },
    "tema-06": {
        "pptx": (
            r"C:\Users\alvaro\OneDrive - Universidad Politécnica de Madrid"
            r"\docencia\rs_teams\General\tema6_redes_de_distribucion"
            r"\Redes_de_distribucion2026.pptx"
        ),
        "figuras": {
            "evolucion-modos":          (9,  [3]),
            "puerto-seco":              (20, [2]),
            "inventario-instalaciones": (28, [1]),
            "agregacion-inventarios":   (29, [2, 3], (12, 0, 0, 0)),
            "transporte-instalaciones": (30, [1]),
            "coste-instalaciones":      (31, [3, 4, 5, 6]),
            "tiempo-respuesta":         (32, [1]),
            "costes-totales":           (33, [2]),
            "coste-nivel-servicio":     (34, [2]),
            "envio-directo":            (37, [2]),
            "cd-almacenaje":            (38, [2]),
            "cross-docking":            (40, [2]),
            "milk-runs":                (44, [2]),
            "cd-milk-runs":             (46, [2]),
            "merge-in-transit":         (47, [3]),
        },
    }
}


def _partes(valor):
    """(diapositiva, formas, recorte) a partir de la tupla de configuración."""
    n_diapo, indices = valor[0], valor[1]
    recorte = valor[2] if len(valor) > 2 else (0, 0, 0, 0)
    return n_diapo, indices, recorte


def _quitar(forma):
    el = forma._element
    el.getparent().remove(el)


def _limpiar_fondo(pres):
    """Quita de patrones y diseños los adornos (logos, bandas, filetes).

    No son formas de la diapositiva, así que podar esta no los elimina: se
    cuelan en el PDF y aparecen dentro del recorte de la figura. Se respetan
    los marcadores de posición, de los que las formas conservadas heredan
    tamaño y posición.
    """
    for patron in pres.slide_masters:
        contenedores = [patron] + list(patron.slide_layouts)
        for c in contenedores:
            for forma in reversed(list(c.shapes)):
                if not forma.is_placeholder:
                    _quitar(forma)


def preparar_copia(ruta_pptx, figuras, destino_pptx):
    """Copia el pptx dejando en cada diapositiva solo las formas de la figura.

    Así el PDF no arrastra el título ni el texto del cuerpo que se solapa con
    la figura, y el recorte posterior sale limpio. También quita la marca de
    oculta: si no, esas diapositivas no salen en el PDF.
    """
    import shutil

    shutil.copy2(ruta_pptx, destino_pptx)
    pres = Presentation(destino_pptx)
    _limpiar_fondo(pres)
    diapositivas = list(pres.slides)
    quedarse = {v[0]: set(v[1]) for v in figuras.values()}

    for n, d in enumerate(diapositivas, 1):
        d._element.set("show", "1")
        if n not in quedarse:
            continue
        # Las animaciones referencian las formas por id: si se borran formas y
        # se deja el bloque de tiempos, PowerPoint da el fichero por corrupto.
        for timing in d._element.findall(
                "{http://schemas.openxmlformats.org/presentationml/2006/main}timing"):
            d._element.remove(timing)
        for i, forma in reversed(list(enumerate(d.shapes, 1))):
            if i not in quedarse[n]:
                _quitar(forma)

    pres.save(destino_pptx)
    return destino_pptx


def exportar_pdf(ruta_pptx, destino):
    """Exporta un pptx a PDF con PowerPoint (salida vectorial)."""
    import win32com.client

    app = win32com.client.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Open(ruta_pptx, WithWindow=False)
    try:
        pres.SaveCopyAs(destino, 32)  # 32 = ppSaveAsPDF
    finally:
        pres.Close()
        app.Quit()
    return destino


def caja(diapositiva):
    """Rectángulo en puntos que envuelve todas las formas de la diapositiva."""
    sel = [f for f in diapositiva.shapes
           if None not in (f.left, f.top, f.width, f.height)]
    if not sel:
        raise ValueError("diapositiva sin formas")
    x0 = min(f.left for f in sel) / EMU_POR_PUNTO
    y0 = min(f.top for f in sel) / EMU_POR_PUNTO
    x1 = max(f.left + f.width for f in sel) / EMU_POR_PUNTO
    y1 = max(f.top + f.height for f in sel) / EMU_POR_PUNTO
    return fitz.Rect(x0 - MARGEN, y0 - MARGEN, x1 + MARGEN, y1 + MARGEN)


def recortar_al_dibujo(pagina, margen=MARGEN, dpi=150):
    """Ajusta el cropbox al contenido que realmente se ve (quita el blanco)."""
    px = pagina.get_pixmap(dpi=dpi)
    caja_tinta = px.color_topusage  # fuerza el cálculo del mapa de color
    del caja_tinta
    datos = px.samples
    ancho, alto, n = px.width, px.height, px.n
    x0, y0, x1, y1 = ancho, alto, 0, 0
    for y in range(alto):
        fila = datos[y * ancho * n:(y + 1) * ancho * n]
        for x in range(ancho):
            if fila[x * n] < 250 or fila[x * n + 1] < 250 or fila[x * n + 2] < 250:
                if x < x0:
                    x0 = x
                if x > x1:
                    x1 = x
                if y < y0:
                    y0 = y
                if y > y1:
                    y1 = y
    if x1 <= x0 or y1 <= y0:
        return
    k = 72.0 / dpi
    base = pagina.cropbox
    r = fitz.Rect(base.x0 + x0 * k - margen, base.y0 + y0 * k - margen,
                  base.x0 + (x1 + 1) * k + margen, base.y0 + (y1 + 1) * k + margen)
    pagina.set_cropbox(r & pagina.mediabox)


def main(tema):
    cfg = TEMAS[tema]
    salida = os.path.join("figuras", tema)
    os.makedirs(salida, exist_ok=True)

    # Carpeta de trabajo dentro del repositorio: PowerPoint bloquea con la
    # vista protegida los ficheros abiertos desde la carpeta temporal.
    trabajo = os.path.abspath(os.path.join("build", "_figuras"))
    os.makedirs(trabajo, exist_ok=True)
    pptx_podado = os.path.join(trabajo, "podado.pptx")
    pdf = os.path.abspath(os.path.join(trabajo, "podado.pdf"))

    print("Podando una copia del pptx...")
    preparar_copia(cfg["pptx"], cfg["figuras"], pptx_podado)
    print("Exportando a PDF con PowerPoint...")
    exportar_pdf(pptx_podado, pdf)

    pres = Presentation(pptx_podado)
    diapositivas = list(pres.slides)
    doc = fitz.open(pdf)

    for nombre, valor in cfg["figuras"].items():
        n_diapo, _, recorte = _partes(valor)
        try:
            r = caja(diapositivas[n_diapo - 1]) & doc[n_diapo - 1].rect
        except (ValueError, IndexError) as e:
            print("  !! %s (diapositiva %d): %s" % (nombre, n_diapo, e))
            continue
        arriba, derecha, abajo, izquierda = recorte
        r = fitz.Rect(r.x0 + izquierda, r.y0 + arriba,
                      r.x1 - derecha, r.y1 - abajo)
        out = fitz.open()
        out.insert_pdf(doc, from_page=n_diapo - 1, to_page=n_diapo - 1)
        out[0].set_cropbox(r)
        recortar_al_dibujo(out[0])
        r = out[0].cropbox
        destino = os.path.join(salida, "%s.pdf" % nombre)
        out.save(destino, garbage=4, deflate=True, clean=True)
        out.close()
        print("  %-22s diapositiva %2d  %4.0f x %4.0f pt" % (nombre, n_diapo, r.width, r.height))

    doc.close()
    import shutil
    shutil.rmtree(trabajo, ignore_errors=True)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "tema-01")
