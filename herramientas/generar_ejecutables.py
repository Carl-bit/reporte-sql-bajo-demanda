"""Genera el archivo .bat que descargan los usuarios de Windows.

El .bat contiene DOS programas en un solo archivo:
  1. Un lanzador en Batch, que busca Python y ofrece instalarlo si falta.
     Tiene que ser Batch porque un .py no puede ejecutarse sin Python.
  2. El codigo completo de src/, sin cambios.

Como conviven: Windows ejecuta la primera linea y salta a :inicio. Python se
llama con -x, que ignora esa primera linea, y ve el resto del lanzador como un
texto entre comillas triples, que no hace nada.

No edites el .bat a mano: cambia src/ y vuelve a generar.

Uso:
    python herramientas/generar_ejecutables.py
    python herramientas/generar_ejecutables.py --comprobar   # avisa si quedo desactualizado
"""
import argparse
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent

LANZADOR = r"""@echo off & setlocal & goto inicio
r'''
rem Archivo generado por herramientas/generar_ejecutables.py. No editar a mano.
:inicio
rem Seguridad: no usar programas ni modulos que esten sueltos en esta carpeta
rem (por ejemplo, un python.exe desconocido en Descargas).
set "NoDefaultCurrentDirectoryInExePath=1"
set "PYTHONSAFEPATH=1"
rem Evita que el comando "py" instale Python por su cuenta, sin preguntar.
set "PYLAUNCHER_ALLOW_INSTALL="
set "PYTHON_MANAGER_AUTOMATIC_INSTALL=false"

set "PY="
call :buscar
if defined PY goto ejecutar

echo.
echo Este programa necesita Python 3.10 o superior, y no se encontro en este equipo.
where winget >nul 2>nul
if errorlevel 1 goto sin_python
echo Se puede descargar e instalar ahora: Python 3.13, version oficial de python.org.
echo Si respondes S, tambien aceptas su licencia: https://docs.python.org/3/license.html
echo.
choice /c SN /n /m "Autorizas descargar e instalar Python? [S/N] "
if errorlevel 2 goto sin_python
if not errorlevel 1 goto sin_python

echo.
call winget install -e --id Python.Python.3.13 --source winget --scope user --accept-package-agreements --accept-source-agreements
call :buscar
if defined PY goto ejecutar
echo.
echo No se pudo completar la instalacion de Python.

:sin_python
echo.
echo Se necesita Python 3.10 o superior instalado para usar este programa.
echo Puedes instalarlo desde https://www.python.org/downloads/ y volver a abrir este archivo.
echo.
pause
exit /b 1

:ejecutar
%PY% -x "%~f0" %*
exit /b %errorlevel%

rem Busca en el PATH y tambien en las carpetas de instalacion habituales: tras
rem instalar Python, esta ventana todavia no conoce el PATH nuevo.
:buscar
call :probar python
if not defined PY call :probar py -3
for /d %%D in ("%LocalAppData%\Programs\Python\Python3*" "%ProgramFiles%\Python3*") do if not defined PY call :probar "%%~D\python.exe"
exit /b

rem Ejecutarlo de verdad descarta el "python" falso que abre Microsoft Store.
rem "call" es necesario si python es otro .bat (pyenv-win): sin el, no volveria aqui.
:probar
call %* -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>nul
if %errorlevel%==0 set PY=%*
exit /b
'''
"""


def construir(programa: Path) -> bytes:
    """Une lanzador y programa. Batch necesita saltos de linea de Windows (CRLF)."""
    texto = LANZADOR + programa.read_text(encoding="utf-8")
    return texto.replace("\n", "\r\n").encode("utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Genera el .bat de descarga a partir de src/.")
    parser.add_argument("--comprobar", action="store_true", help="Solo verifica que este al dia")
    args = parser.parse_args()

    (programa,) = (RAIZ / "src").glob("*.py")     # Falla si hubiera mas de un programa.
    destino = RAIZ / f"{programa.stem}.bat"
    contenido = construir(programa)
    if not args.comprobar:
        destino.write_bytes(contenido)
        print(f"Generado: {destino.name}")
        return 0
    if not destino.is_file() or destino.read_bytes() != contenido:
        print(f"Desactualizado: {destino.name}. Ejecuta: python herramientas/generar_ejecutables.py")
        return 1
    print(f"{destino.name} esta al dia.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
