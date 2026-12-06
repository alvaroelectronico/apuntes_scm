# -*- coding: utf-8 -*-
"""Compila a PDF las figuras que se dibujan en TikZ, no se extraen del pptx.

Cada figura es un documento `standalone` en figuras/<tema>/tikz/<nombre>.tex
que empieza con \\input{figuras/_tikz-base}; el PDF resultante se deja en
figuras/<tema>/<nombre>.pdf, junto a las figuras extraídas del pptx, para que
el texto las inserte igual con \\figuraRS.

Hay que ejecutarlo desde la raíz del repositorio, porque las figuras cargan el
preámbulo común por una ruta relativa a ella.

Uso:  python -I herramientas/compilar-tikz.py tema-06
      python -I herramientas/compilar-tikz.py tema-06 coste-instalaciones
"""
import glob
import os
import shutil
import subprocess
import sys

TRABAJO = os.path.join("build", "_tikz")


def compilar(fuente, salida):
    nombre = os.path.splitext(os.path.basename(fuente))[0]
    orden = [
        "latexmk", "-pdf", "-silent", "-interaction=nonstopmode",
        "-outdir=" + TRABAJO, fuente,
    ]
    r = subprocess.run(orden, capture_output=True, text=True, errors="replace")
    generado = os.path.join(TRABAJO, nombre + ".pdf")
    if r.returncode != 0 or not os.path.exists(generado):
        print("  !! %s: latexmk ha fallado" % nombre)
        registro = os.path.join(TRABAJO, nombre + ".log")
        if os.path.exists(registro):
            print("     ver %s" % registro)
        return False
    destino = os.path.join(salida, nombre + ".pdf")
    shutil.copyfile(generado, destino)
    print("  %-26s -> %s" % (nombre, destino))
    return True


def main(tema, solo=None):
    fuentes = os.path.join("figuras", tema, "tikz")
    salida = os.path.join("figuras", tema)
    if not os.path.isdir(fuentes):
        sys.exit("No existe %s" % fuentes)
    os.makedirs(TRABAJO, exist_ok=True)

    lista = sorted(glob.glob(os.path.join(fuentes, "*.tex")))
    if solo:
        lista = [f for f in lista
                 if os.path.splitext(os.path.basename(f))[0] == solo]
        if not lista:
            sys.exit("No hay ninguna figura que se llame %s en %s"
                     % (solo, fuentes))

    bien = sum(compilar(f, salida) for f in lista)
    print("%d de %d figuras" % (bien, len(lista)))
    if bien == len(lista):
        shutil.rmtree(TRABAJO, ignore_errors=True)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "tema-06",
         sys.argv[2] if len(sys.argv) > 2 else None)
