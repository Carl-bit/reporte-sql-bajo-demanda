"""Crea la base SQLite de ejemplo, con datos ficticios.

Los datos se definen en crear_base_ejemplo(), dentro de src/reporte.py, para
que quien descargue solo ese archivo tambien pueda crearla.

Uso:
    python ejemplos/crear_base.py
"""
import sys
from pathlib import Path

CARPETA = Path(__file__).resolve().parent
sys.path.insert(0, str(CARPETA.parent / "src"))   # Permite importar reporte.py.

from reporte import crear_base_ejemplo  # noqa: E402

RUTA = CARPETA / "empresa.db"
RUTA.unlink(missing_ok=True)
crear_base_ejemplo(RUTA)
print(f"Base de ejemplo creada en {RUTA} (600 ventas de 2026).")
