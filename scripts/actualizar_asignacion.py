# -*- coding: utf-8 -*-
"""
Actualiza la base de asignación que usa la página (data/asignacion.enc).

  1. Lee el Excel de asignación de OneDrive (hoja 'Datos').
  2. Deja solo las columnas necesarias y lo cifra con una contraseña.
  3. Opcional: lo sube a GitHub para que Vercel publique la nueva versión.

Uso:  actualizar_asignacion.bat            (usa la ruta de OneDrive por defecto)
      python scripts/actualizar_asignacion.py "C:\\ruta\\otro archivo.xlsx"
"""

import getpass
import subprocess
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
import asignacion as asg  # noqa: E402

RAIZ = Path(__file__).resolve().parent.parent
ARCHIVO_DEFECTO = (Path.home() / "OneDrive - SOULMEDICAL LTDA" / "Amgen" / "1.PACIENTES 360"
                   / "1.Reportes" / "Base Asignación Enfermeros - Actualizado.xlsx")
HOJA = "Datos"
DESTINO = RAIZ / "data" / "asignacion.enc"
MIN_LARGO_CLAVE = 12


def pedir_contrasena() -> str:
    print(f"\nContraseña para la base (mínimo {MIN_LARGO_CLAVE} caracteres).")
    print("Es la que escribirán las líderes en la página. Si la cambias, avísales.")
    while True:
        c1 = getpass.getpass("Contraseña: ")
        if len(c1) < MIN_LARGO_CLAVE:
            print(f"  Muy corta: usa al menos {MIN_LARGO_CLAVE} caracteres.")
            continue
        if getpass.getpass("Repite la contraseña: ") != c1:
            print("  No coinciden, intenta de nuevo.")
            continue
        return c1


def main():
    origen = Path(sys.argv[1]) if len(sys.argv) > 1 else ARCHIVO_DEFECTO
    print("=" * 65)
    print("  ACTUALIZAR BASE DE ASIGNACIÓN")
    print("=" * 65)
    if not origen.exists():
        print(f"\nNo se encontró el archivo:\n  {origen}")
        print("Pasa la ruta como argumento si el archivo cambió de lugar.")
        sys.exit(1)

    print(f"\nLeyendo {origen.name} (hoja '{HOJA}')...")
    base = asg.preparar_base(pd.read_excel(origen, sheet_name=HOJA, usecols=list(asg.COLUMNAS_BASE)))
    periodos = sorted(base[asg.COL_PERIODO].unique())
    ultimo = base[base[asg.COL_PERIODO] == periodos[-1]]
    print(f"  {len(base):,} asignaciones | periodos {periodos[0]} a {periodos[-1]}".replace(",", "."))
    print(f"  Último periodo: {len(ultimo):,} casos, {ultimo[asg.COL_ENFERMERO].nunique()} enfermeros"
          .replace(",", "."))

    clave = pedir_contrasena()
    contenido = asg.cifrar(base, clave)
    asg.descifrar(contenido, clave)  # verificación
    DESTINO.parent.mkdir(exist_ok=True)
    DESTINO.write_bytes(contenido)
    print(f"\nBase cifrada guardada en {DESTINO.relative_to(RAIZ)} ({len(contenido) / 1e6:.1f} MB)")

    if input("\n¿Subir a GitHub para publicarla en la página? (s/n): ").strip().lower() != "s":
        print("No se subió. Puedes subirla después con git.")
        return
    git = ["git", "-C", str(RAIZ)]
    subprocess.run(git + ["add", str(DESTINO.relative_to(RAIZ))], check=True)
    r = subprocess.run(git + ["commit", "-m", f"Actualizar base de asignación (hasta {periodos[-1]})"])
    if r.returncode != 0:
        print("No hubo cambios para subir.")
        return
    subprocess.run(git + ["push"], check=True)
    print("Listo: Vercel publicará la nueva base en 1-2 minutos.")


if __name__ == "__main__":
    main()
