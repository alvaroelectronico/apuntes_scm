#!/usr/bin/env bash
# Compila los apuntes con cada estilo de estilos/ y deja un PDF por estilo en
# build/, para compararlos: build/apuntes-clasico.pdf, build/apuntes-moderno.pdf...
# No modifica main.tex: usa un envoltorio temporal que fija \estilo.
# Uso: ./compilar-estilos.sh [estilo ...]      (sin argumentos, todos)
set -u
cd "$(dirname "$0")"
mkdir -p build

if [ $# -gt 0 ]; then
  estilos=("$@")
else
  estilos=()
  for f in estilos/*.tex; do
    b=$(basename "$f" .tex)
    case "$b" in _*) continue;; esac   # los que empiezan por _ no son estilos
    estilos+=("$b")
  done
fi

for e in "${estilos[@]}"; do
  echo "== $e =="
  w="_estilo_$e.tex"
  echo "\def\estilo{$e}\input{main}" > "$w"
  if latexmk -pdf -silent -interaction=nonstopmode -outdir="build/$e" "$w" >"build/$e.log" 2>&1; then
    cp "build/$e/_estilo_$e.pdf" "build/apuntes-$e.pdf"
    echo "   build/apuntes-$e.pdf"
  else
    echo "   ERROR: ver build/$e/_estilo_$e.log"
  fi
  rm -f "$w"
done
