# -*- coding: utf-8 -*-
"""Captura rangos de los xlsx de la asignatura como PDF vectorial.

Los libros de Excel del material docente son el enunciado y la solución de
los ejercicios: los apuntes remiten a ellos, así que conviene reproducir la
hoja tal cual la ve el alumno. En vez de una captura de pantalla en mapa de
bits, se fija el rango como área de impresión y se exporta a PDF con Excel,
que es vectorial: el texto se puede seleccionar y la hoja se lee a cualquier
tamaño. Se imprimen la cuadrícula y los encabezados de fila y columna, para
que el texto pueda citar celdas concretas (B35, H25...).

Uso:  python -I herramientas/capturar-xlsx.py tema-05
      python -I herramientas/capturar-xlsx.py tema-05 telecom-optic
"""
import os
import shutil
import sys

import fitz  # pymupdf

MARGEN = 4  # puntos de aire alrededor de la captura

BASE = (
    r"C:\Users\alvaro\OneDrive - Universidad Politécnica de Madrid"
    r"\docencia\rs_teams\General"
)

# Por tema: libros de origen y capturas a extraer.
#   nombre del fichero -> (libro, hoja, rango [, recorte extra en puntos
#   (arriba, derecha, abajo, izquierda)])
TEMAS = {
    "tema-02": {
        "libros": {
            "ejemplos": os.path.join(
                BASE, "tema2_prevision", "RS_T2_Prevision_Ejemplos.xlsx"),
        },
        "capturas": {
            "xls-estacionario": ("ejemplos", "Estacionario", "B3:I16"),
            "xls-tendencia":    ("ejemplos", "Tendencia", "B4:G21"),
            "xls-winters":      ("ejemplos", "Silver-Winters", "B3:J28"),
            "xls-errores":      ("ejemplos", "Errores", "B3:K16"),
        },
    },
    "tema-04": {
        "libros": {
            "xyz": os.path.join(
                BASE, "tema4_s&op", "caso_vollmann_esp", "SOP_XYZ_sol_pub.xlsx"),
            "tomato": os.path.join(
                BASE, "tema4_s&op", "caso_red_tomato",
                "caso_red_tomato_plantilla_solucion.xlsx"),
        },
        "capturas": {
            "xls-sop-optimo":   ("xyz", "Opt", "A1:R35"),
            "xls-red-tomato":   ("tomato", "Caso base", "A1:P25"),
        },
    },
    "tema-05": {
        "libros": {
            "telecom": os.path.join(
                BASE, "tema5_localizacion", "Caso TelecomOne y HighOptic.xlsx"),
            "cobertura": os.path.join(
                BASE, "tema5_localizacion", "Cobertura total y parcial.xlsx"),
        },
        "capturas": {
            "xls-transporte":        ("telecom", "Telecom One", "A4:H35"),
            "xls-localizacion":      ("telecom", "Telecom-optic", "A4:I43"),
            "xls-single-sourcing":   ("telecom", "Telecom-optic_Single sourcing",
                                      "A4:I49"),
            "xls-cobertura-total":   ("cobertura", "cobertura_total", "A1:K19"),
            "xls-cobertura-parcial": ("cobertura", "cobertuta_parcial_maximademanda",
                                      "A1:M22"),
        },
    },
}


def _partes(valor):
    """(libro, hoja, rango, recorte) a partir de la tupla de configuración."""
    libro, hoja, rango = valor[0], valor[1], valor[2]
    recorte = valor[3] if len(valor) > 3 else (0, 0, 0, 0)
    return libro, hoja, rango, recorte


def exportar_pdf(app, libro, nombre_hoja, rango, destino):
    """Exporta un rango de una hoja a PDF, en vectorial y en una sola página."""
    hoja = libro.Worksheets(nombre_hoja)
    hoja.Activate()
    ps = hoja.PageSetup
    ps.PrintArea = rango
    ps.Orientation = 2            # xlLandscape
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = 1
    ps.PrintGridlines = True      # se vea que es una hoja de cálculo
    ps.PrintHeadings = True       # ...y se puedan citar las celdas
    ps.CenterHeader = ""
    ps.CenterFooter = ""
    ps.LeftHeader = ps.RightHeader = ""
    ps.LeftFooter = ps.RightFooter = ""
    for lado in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin"):
        setattr(ps, lado, app.InchesToPoints(0.2))
    ps.HeaderMargin = ps.FooterMargin = app.InchesToPoints(0)
    hoja.ExportAsFixedFormat(0, destino)  # 0 = xlTypePDF
    return destino


def recortar_al_dibujo(pagina, margen=MARGEN, dpi=150):
    """Ajusta el cropbox al contenido que realmente se ve (quita el blanco)."""
    px = pagina.get_pixmap(dpi=dpi)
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


def main(tema, solo=None):
    import win32com.client

    cfg = TEMAS[tema]
    capturas = cfg["capturas"]
    if solo:
        if solo not in capturas:
            raise SystemExit("no hay ninguna captura llamada %r en %s" % (solo, tema))
        capturas = {solo: capturas[solo]}

    salida = os.path.join("figuras", tema)
    os.makedirs(salida, exist_ok=True)

    # Carpeta de trabajo dentro del repositorio: Excel abre en vista protegida
    # los ficheros que vienen de la carpeta temporal, y entonces no deja
    # cambiar el area de impresion. Se trabaja siempre sobre una copia: el
    # material docente es de solo lectura.
    trabajo = os.path.abspath(os.path.join("build", "_xlsx"))
    os.makedirs(trabajo, exist_ok=True)

    copias = {}
    for alias in {_partes(v)[0] for v in capturas.values()}:
        destino = os.path.join(trabajo, "%s.xlsx" % alias)
        shutil.copy2(cfg["libros"][alias], destino)
        copias[alias] = destino

    app = win32com.client.Dispatch("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    abiertos = {}
    try:
        for alias, ruta in copias.items():
            abiertos[alias] = app.Workbooks.Open(ruta, ReadOnly=False)
        for nombre, valor in capturas.items():
            alias, hoja, rango, recorte = _partes(valor)
            pdf = os.path.join(trabajo, "%s.pdf" % nombre)
            exportar_pdf(app, abiertos[alias], hoja, rango, pdf)
            doc = fitz.open(pdf)
            arriba, derecha, abajo, izquierda = recorte
            r = doc[0].cropbox
            doc[0].set_cropbox(fitz.Rect(r.x0 + izquierda, r.y0 + arriba,
                                         r.x1 - derecha, r.y1 - abajo))
            recortar_al_dibujo(doc[0])
            r = doc[0].cropbox
            destino = os.path.join(salida, "%s.pdf" % nombre)
            doc.save(destino, garbage=4, deflate=True, clean=True)
            doc.close()
            print("  %-24s %-34s %4.0f x %4.0f pt"
                  % (nombre, "%s!%s" % (hoja, rango), r.width, r.height))
    finally:
        for wb in abiertos.values():
            wb.Close(SaveChanges=False)
        app.Quit()

    shutil.rmtree(trabajo, ignore_errors=True)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "tema-05",
         sys.argv[2] if len(sys.argv) > 2 else None)
