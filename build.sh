#!/bin/sh
# Arma dist/ con los archivos que publica Vercel (ver vercel.json).
set -e
rm -rf dist
mkdir -p dist/scripts dist/data
cp web/index.html app.py Manual_de_usuario_Reseguimientos.pdf dist/
cp scripts/consolidar_data.py scripts/validaciones.py scripts/asignacion.py dist/scripts/
# La base de asignación cifrada es opcional: sin ella la página funciona sin el cruce
if [ -f data/asignacion.enc ]; then
  cp data/asignacion.enc dist/data/
fi
