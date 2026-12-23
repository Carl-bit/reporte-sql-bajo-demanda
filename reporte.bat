@echo off & setlocal & goto inicio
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
Reporte SQL bajo demanda.

Herramienta que se ejecuta A MANO cuando alguien necesita un reporte:
eliges un reporte del catalogo, le pasas sus parametros y obtienes un
CSV o un Excel. No es una automatizacion programada.

El catalogo es la carpeta consultas/: cada archivo .sql es un reporte.
Su encabezado dice el nombre, la descripcion y los parametros:

    -- nombre: Ventas por mes
    -- descripcion: Total vendido por mes en un rango de fechas.
    -- parametros: desde, hasta
    SELECT ... WHERE fecha BETWEEN :desde AND :hasta

Agregar un reporte nuevo = crear un .sql. No hay que tocar este codigo.

Uso:
    python reporte.py                    # sin argumentos: pregunta paso a paso
    python src/reporte.py --listar
    python src/reporte.py ventas_por_mes --desde 2026-01-01 --hasta 2026-06-30
    python src/reporte.py productos_mas_vendidos --desde 2026-01-01 --hasta 2026-12-31 --limite 3 --formato xlsx
"""

import argparse
import csv
import importlib.util
import random
import re
import site
import sqlite3
import subprocess
import sys
from contextlib import closing
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

# En el proyecto completo, consultas/ esta un nivel arriba de src/. Si se
# descarga solo este archivo, todo se busca y se crea junto a el.
AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parent if (AQUI.parent / "consultas").is_dir() else AQUI
CARPETA_CONSULTAS = RAIZ / "consultas"
CARPETA_REPORTES = RAIZ / "reportes"
ARCHIVO_ENV = RAIZ / ".env"

# Copia de las consultas del proyecto, para que el programa tambien funcione
# si se descarga solo este archivo. Si existe la carpeta consultas/, ella manda.
CONSULTAS_INCLUIDAS = {
    "empleados_por_area": """\
-- nombre: Empleados de un area
-- descripcion: Lista de empleados de un area especifica.
-- parametros: area
-- ejemplo_area: Ventas
SELECT e.nombre AS empleado, a.nombre AS area
FROM empleados e
JOIN areas a ON a.id = e.area_id
WHERE a.nombre = :area
ORDER BY e.nombre;
""",
    "productos_mas_vendidos": """\
-- nombre: Productos mas vendidos
-- descripcion: Los N productos con mas unidades vendidas en un rango de fechas.
-- parametros: desde, hasta, limite
SELECT producto,
       SUM(cantidad)                        AS unidades,
       SUM(cantidad * precio_unitario)      AS total_vendido
FROM ventas
WHERE fecha BETWEEN :desde AND :hasta
GROUP BY producto
ORDER BY unidades DESC
LIMIT :limite;
""",
    "ventas_por_mes": """\
-- nombre: Ventas por mes
-- descripcion: Total vendido y cantidad de ventas por mes, en un rango de fechas.
-- parametros: desde, hasta
SELECT substr(fecha, 1, 7)                  AS mes,
       COUNT(*)                             AS cantidad_ventas,
       SUM(cantidad * precio_unitario)      AS total_vendido
FROM ventas
WHERE fecha BETWEEN :desde AND :hasta
GROUP BY mes
ORDER BY mes;
""",
    "ventas_por_vendedor": """\
-- nombre: Ventas por vendedor
-- descripcion: Ranking de vendedores por monto vendido en un rango de fechas.
-- parametros: desde, hasta
SELECT e.nombre                             AS vendedor,
       COUNT(v.id)                          AS cantidad_ventas,
       SUM(v.cantidad * v.precio_unitario)  AS total_vendido
FROM ventas v
JOIN empleados e ON e.id = v.vendedor_id
WHERE v.fecha BETWEEN :desde AND :hasta
GROUP BY e.nombre
ORDER BY total_vendido DESC;
""",
}

# En SQLite, "LIMIT -1" significa "sin limite".
SIN_LIMITE = "-1"


@dataclass
class Reporte:
    id: str                # nombre del archivo sin .sql: "ventas_por_mes"
    nombre: str
    descripcion: str
    parametros: list[str] = field(default_factory=list)
    sql: str = ""
    ejemplos: dict[str, str] = field(default_factory=dict)   # {"area": "Ventas"}


# --- Configuracion (.env) -----------------------------------------------------
def leer_env(ruta: Path) -> dict[str, str]:
    """Lee un archivo .env simple (CLAVE=valor) y devuelve un diccionario.

    Existe la libreria python-dotenv para esto, pero hacerlo a mano muestra
    que no hay magia: es leer lineas e ignorar comentarios.
    """
    valores = {}
    if ruta.is_file():
        for linea in ruta.read_text(encoding="utf-8").splitlines():
            linea = linea.strip()
            if linea and not linea.startswith("#") and "=" in linea:
                clave, valor = linea.split("=", 1)
                valores[clave.strip()] = valor.strip().strip('"')
    return valores


def ruta_base_de_datos() -> Path:
    """Ruta de la base: la del .env si existe, o la de ejemplo."""
    ruta = leer_env(ARCHIVO_ENV).get("DB_PATH", "ejemplos/empresa.db")
    ruta = Path(ruta)
    return ruta if ruta.is_absolute() else RAIZ / ruta


# --- Catalogo -----------------------------------------------------------------
def interpretar_reporte(id_: str, sql: str) -> Reporte:
    """Extrae el encabezado de una consulta con expresiones regulares."""

    def campo(nombre: str) -> str:
        # Busca una linea "-- nombre: valor" y devuelve "valor".
        coincidencia = re.search(rf"^--\s*{nombre}:\s*(.+)$", sql, re.MULTILINE)
        return coincidencia.group(1).strip() if coincidencia else ""

    parametros = [p.strip() for p in campo("parametros").split(",") if p.strip()]
    # Lineas opcionales "-- ejemplo_area: Ventas": el modo interactivo las muestra.
    ejemplos = {p: campo(f"ejemplo_{p}") for p in parametros if campo(f"ejemplo_{p}")}
    return Reporte(id=id_, nombre=campo("nombre") or id_, descripcion=campo("descripcion"),
                   parametros=parametros, sql=sql, ejemplos=ejemplos)


def cargar_catalogo(carpeta: Path = CARPETA_CONSULTAS) -> dict[str, Reporte]:
    """Lee los .sql de la carpeta. Si no hay ninguno, usa las consultas incluidas."""
    consultas = {a.stem: a.read_text(encoding="utf-8") for a in sorted(carpeta.glob("*.sql"))}
    return {id_: interpretar_reporte(id_, sql)
            for id_, sql in (consultas or CONSULTAS_INCLUIDAS).items()}


# --- Parametros ---------------------------------------------------------------
def leer_parametros(extras: list[str]) -> dict[str, str]:
    """Convierte ['--desde', '2026-01-01', '--hasta', '2026-06-30'] en un diccionario.

    Asi cada reporte puede tener sus propios parametros sin declararlos en
    argparse: basta con que esten en el encabezado del .sql.
    """
    if len(extras) % 2 != 0:
        raise ValueError(f"Parametros incompletos: {' '.join(extras)}")
    parametros = {}
    for clave, valor in zip(extras[::2], extras[1::2]):
        if not clave.startswith("--"):
            raise ValueError(f"Se esperaba un parametro con --, se recibio '{clave}'")
        parametros[clave[2:]] = valor
    return parametros


def validar_parametros(reporte: Reporte, parametros: dict[str, str]) -> None:
    faltan = [p for p in reporte.parametros if p not in parametros]
    sobran = [p for p in parametros if p not in reporte.parametros]
    if faltan:
        raise ValueError(f"Faltan parametros: {', '.join('--' + p for p in faltan)}")
    if sobran:
        raise ValueError(f"Parametros que este reporte no usa: {', '.join('--' + p for p in sobran)}")


# --- Ejecucion ----------------------------------------------------------------
def ejecutar(reporte: Reporte, parametros: dict[str, str], base: Path,
             max_filas: int | None = None) -> tuple[list[str], list[tuple]]:
    """Ejecuta la consulta y devuelve (columnas, filas), con un maximo opcional de filas.

    MUY IMPORTANTE: los parametros se pasan aparte (segundo argumento de
    execute), NUNCA pegados dentro del texto SQL. Asi la base de datos los
    trata siempre como datos y no como codigo, y la inyeccion SQL es imposible.

        MAL:  f"... WHERE area = '{area}'"      <- vulnerable
        BIEN: execute("... WHERE area = :area", {"area": area})
    """
    # closing() asegura que la conexion se cierre al terminar, incluso si hay error.
    with closing(sqlite3.connect(base)) as conexion:
        cursor = conexion.execute(reporte.sql, parametros)
        columnas = [descripcion[0] for descripcion in cursor.description]
        filas = cursor.fetchall() if max_filas is None else cursor.fetchmany(max_filas)
        return columnas, filas


# --- Exportacion --------------------------------------------------------------
def nombre_archivo(reporte: Reporte, parametros: dict[str, str], formato: str,
                   max_filas: int | None = None) -> str:
    """'ventas_por_mes_2026-01-01_2026-06-30.xlsx'. Solo caracteres seguros."""
    partes = [reporte.id] + ["todos" if (p, parametros[p]) == ("limite", SIN_LIMITE) else parametros[p]
                             for p in reporte.parametros]
    if max_filas is not None:      # Un reporte recortado no debe pisar al completo.
        partes.append(f"max{max_filas}")
    base = "_".join(re.sub(r"[^\w\-]", "", parte) for parte in partes)
    return f"{base}.{formato}"


def exportar_csv(columnas, filas, destino: Path) -> None:
    with open(destino, "w", newline="", encoding="utf-8-sig") as f:
        escritor = csv.writer(f, delimiter=";")
        escritor.writerow(columnas)
        escritor.writerows(filas)


def tiene_openpyxl() -> bool:
    return importlib.util.find_spec("openpyxl") is not None


def instalar_openpyxl() -> bool:
    """Instala openpyxl con pip. Devuelve True si quedo disponible."""
    # sys.executable es el Python que ejecuta este programa: asi se instala en el correcto.
    subprocess.run([sys.executable, "-m", "pip", "install", "openpyxl"], check=False)
    # Python revisa las carpetas de librerias al iniciar; hay que avisarle de lo nuevo.
    if site.ENABLE_USER_SITE:
        site.addsitedir(site.getusersitepackages())
    importlib.invalidate_caches()
    return tiene_openpyxl()


def exportar_xlsx(columnas, filas, destino: Path, titulo: str) -> None:
    # Se importa aqui adentro: si solo usas CSV, no necesitas instalar openpyxl.
    from openpyxl import Workbook
    from openpyxl.styles import Font

    libro = Workbook()
    hoja = libro.active
    hoja.title = titulo[:31]            # Excel limita los nombres de hoja a 31 caracteres.
    hoja.append(columnas)
    for celda in hoja[1]:
        celda.font = Font(bold=True)
    for fila in filas:
        hoja.append(list(fila))
    for columna in hoja.columns:        # Ancho de columna segun el texto mas largo.
        largo = max(len(str(c.value)) if c.value is not None else 0 for c in columna)
        hoja.column_dimensions[columna[0].column_letter].width = min(largo + 2, 50)
    libro.save(destino)


# --- Base de ejemplo ----------------------------------------------------------
def crear_base_ejemplo(ruta: Path) -> None:
    """Crea una base SQLite con datos ficticios: areas, empleados y 600 ventas de 2026."""
    azar = random.Random(42)   # Semilla fija: siempre se generan los mismos datos.
    areas = ["Ventas", "TI", "Finanzas", "Operaciones"]
    empleados = [
        ("Ana Rojas", "Ventas"), ("Pedro Nunez", "Ventas"), ("Camila Soto", "Ventas"),
        ("Luis Perez", "TI"), ("Maria Gonzalez", "TI"),
        ("Jorge Diaz", "Finanzas"), ("Sofia Munoz", "Operaciones"), ("Diego Silva", "Operaciones"),
    ]
    productos = [("Notebook", 650000), ("Monitor", 180000), ("Teclado", 35000),
                 ("Mouse", 15000), ("Impresora", 120000), ("Licencia anual", 90000)]

    ruta.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(ruta)) as con:
        con.executescript("""
            CREATE TABLE areas     (id INTEGER PRIMARY KEY, nombre TEXT NOT NULL UNIQUE);
            CREATE TABLE empleados (id INTEGER PRIMARY KEY, nombre TEXT NOT NULL,
                                    area_id INTEGER NOT NULL REFERENCES areas(id));
            CREATE TABLE ventas    (id INTEGER PRIMARY KEY, fecha TEXT NOT NULL,
                                    vendedor_id INTEGER NOT NULL REFERENCES empleados(id),
                                    producto TEXT NOT NULL, cantidad INTEGER NOT NULL,
                                    precio_unitario INTEGER NOT NULL);
        """)
        con.executemany("INSERT INTO areas (nombre) VALUES (?)", [(a,) for a in areas])
        con.executemany("INSERT INTO empleados (nombre, area_id) "
                        "VALUES (?, (SELECT id FROM areas WHERE nombre = ?))", empleados)
        vendedores = [r[0] for r in con.execute(
            "SELECT e.id FROM empleados e JOIN areas a ON a.id = e.area_id WHERE a.nombre = 'Ventas'")]
        inicio = date(2026, 1, 1)
        for _ in range(600):
            producto, precio = azar.choice(productos)
            con.execute("INSERT INTO ventas (fecha, vendedor_id, producto, cantidad, precio_unitario) "
                        "VALUES (?, ?, ?, ?, ?)",
                        ((inicio + timedelta(days=azar.randint(0, 364))).isoformat(),
                         azar.choice(vendedores), producto, azar.randint(1, 5), precio))
        con.commit()


# --- Interfaz -----------------------------------------------------------------
def listar(catalogo: dict[str, Reporte]) -> None:
    print("Reportes disponibles:\n")
    for r in catalogo.values():
        parametros = " ".join(f"--{p} VALOR" for p in r.parametros)
        print(f"  {r.id}")
        print(f"      {r.nombre}: {r.descripcion}")
        print(f"      uso: python src/reporte.py {r.id} {parametros}\n")


def validar_entero(texto: str) -> int:
    if not (texto.isascii() and texto.isdigit() and int(texto) > 0):
        raise ValueError(f"'{texto}' no es un numero entero mayor que cero.")
    return int(texto)


def leer_argumentos(argv=None):
    parser = argparse.ArgumentParser(
        description="Ejecuta un reporte SQL guardado y lo exporta a CSV o Excel.",
        epilog="Los parametros de cada reporte se pasan como --nombre valor. Usa --listar para verlos.",
    )
    parser.add_argument("reporte", nargs="?", help="Id del reporte (ver --listar)")
    parser.add_argument("--listar", action="store_true", help="Muestra los reportes disponibles")
    parser.add_argument("--formato", choices=["csv", "xlsx"], default="csv", help="Formato de salida")
    parser.add_argument("--salida", type=Path, default=CARPETA_REPORTES, help="Carpeta de salida")
    parser.add_argument("--base", type=Path, help="Ruta de la base SQLite (por defecto, la del .env)")
    parser.add_argument("--max-filas", type=validar_entero, help="Exportar solo las primeras N filas")
    # parse_known_args deja aparte lo que argparse no conoce: los parametros del reporte.
    return parser.parse_known_args(argv)


def main(argv=None) -> int:
    args, extras = leer_argumentos(argv)
    catalogo = cargar_catalogo()

    if args.listar or not args.reporte:
        listar(catalogo)
        return 0
    if args.reporte not in catalogo:
        print(f"Error: no existe el reporte '{args.reporte}'. Usa --listar.")
        return 1

    if args.formato == "xlsx" and not tiene_openpyxl():
        print("Error: para exportar a Excel se necesita openpyxl. Instalalo con: pip install openpyxl")
        return 1

    reporte = catalogo[args.reporte]
    base = args.base or ruta_base_de_datos()
    if not base.is_file():
        print(f"Error: no se encontro la base de datos '{base}'. "
              "Para la de ejemplo: python ejemplos/crear_base.py")
        return 1

    try:
        parametros = leer_parametros(extras)
        validar_parametros(reporte, parametros)
        columnas, filas = ejecutar(reporte, parametros, base, args.max_filas)
    except (ValueError, sqlite3.Error) as error:
        print(f"Error: {error}")
        return 1

    args.salida.mkdir(parents=True, exist_ok=True)
    destino = args.salida / nombre_archivo(reporte, parametros, args.formato, args.max_filas)
    if args.formato == "xlsx":
        exportar_xlsx(columnas, filas, destino, reporte.nombre)
    else:
        exportar_csv(columnas, filas, destino)

    print(f"{reporte.nombre}: {len(filas)} fila(s).")
    print(f"Guardado en: {destino}")
    return 0


# --- Modo interactivo --------------------------------------------------------
# Se activa al ejecutar el programa SIN argumentos (o con doble clic). Este
# bloque se repite en cada herramienta a proposito: asi cada una funciona
# descargando un solo archivo, sin depender de modulos compartidos.
def preguntar(etiqueta: str, ejemplo: str, validar, defecto: str | None = None,
              texto_enter: str | None = None):
    """Muestra que se pide y un ejemplo, y repite hasta recibir algo valido.

    'validar' es una funcion que recibe el texto y devuelve el valor listo
    para usar, o lanza ValueError con el motivo por el que no sirve.
    """
    print(f"\n{etiqueta}")
    print(f"  Ejemplo: {ejemplo}")
    if defecto is not None:
        print(f"  Enter = {texto_enter or defecto}")
    while True:
        respuesta = input("> ").strip()
        if not respuesta and defecto is not None:
            respuesta = defecto
        try:
            return validar(respuesta)
        except ValueError as error:
            print(f"  {error}\n  Intenta de nuevo.")


def confirmar_accion(pregunta: str) -> bool:
    """Pregunta de si o no. Cualquier respuesta que no sea 'si' significa no."""
    return input(f"\n{pregunta} [s/N] ").strip().lower() in ("s", "si", "y")


def limpiar_ruta(texto: str) -> Path:
    """Acepta rutas pegadas con comillas o arrastradas a la ventana."""
    texto = texto.removeprefix("& ").strip().strip("\"'")
    if not texto:
        raise ValueError("Falta escribir la ruta.")
    return Path(texto).expanduser()


def validar_base(texto: str) -> Path:
    ruta = limpiar_ruta(texto)
    if not ruta.is_file():
        raise ValueError(f"No existe el archivo '{ruta}'.")
    with open(ruta, "rb") as f:      # Toda base SQLite comienza con este texto.
        if f.read(16) != b"SQLite format 3\x00":
            raise ValueError(f"'{ruta}' no es una base de datos SQLite.")
    return ruta


def validar_formato(texto: str) -> str:
    formato = {"1": "csv", "2": "xlsx", "excel": "xlsx"}.get(texto.lower(), texto.lower())
    if formato not in ("csv", "xlsx"):
        raise ValueError("Escribe 1 o 2.")
    if formato == "xlsx" and not tiene_openpyxl():
        print("  Para crear archivos Excel se necesita openpyxl, una libreria gratuita de Python.")
        if not confirmar_accion("Autorizas descargarla e instalarla ahora?"):
            raise ValueError("Se necesita openpyxl instalado para usar Excel. "
                             "Puedes elegir 1 (CSV), que tambien se abre en Excel.")
        if not instalar_openpyxl():
            raise ValueError("No se pudo instalar openpyxl. Puedes elegir 1 (CSV), que tambien se abre en Excel.")
    return formato


def validar_fecha(texto: str) -> str:
    try:
        # strptime acepta "2026-1-5"; isoformat lo deja como "2026-01-05".
        return datetime.strptime(texto, "%Y-%m-%d").date().isoformat()
    except ValueError:
        raise ValueError(f"'{texto}' no es una fecha valida. Usa ano-mes-dia.") from None


def validar_texto(texto: str) -> str:
    if not texto:
        raise ValueError("Este dato es obligatorio.")
    return texto


def elegir_reporte(catalogo: dict[str, Reporte]) -> Reporte:
    """Muestra el catalogo numerado. Acepta el numero o el nombre."""
    reportes = list(catalogo.values())
    print("\nReportes disponibles:")
    for numero, r in enumerate(reportes, start=1):
        print(f"  {numero}. {r.nombre}: {r.descripcion}")

    def validar(texto: str) -> Reporte:
        if texto in catalogo:
            return catalogo[texto]
        if texto.isascii() and texto.isdigit() and 1 <= int(texto) <= len(reportes):
            return reportes[int(texto) - 1]
        raise ValueError(f"Escribe un numero del 1 al {len(reportes)}.")

    return preguntar("Numero del reporte que necesitas", "1", validar)


def preguntar_parametro(reporte: Reporte, nombre: str, anteriores: dict[str, str]) -> str:
    """Pide un parametro del reporte. 'desde' y 'hasta' se validan como fechas."""
    if nombre == "desde":
        return preguntar("Fecha de inicio (ano-mes-dia)", "2026-01-01", validar_fecha)
    if nombre == "hasta":
        def validar_hasta(texto: str) -> str:
            fecha = validar_fecha(texto)
            if fecha < anteriores.get("desde", fecha):
                raise ValueError(f"Debe ser igual o posterior a {anteriores['desde']}.")
            return fecha
        return preguntar("Fecha de termino (ano-mes-dia)", "2026-12-31", validar_hasta)
    return preguntar(f"Valor para '{nombre}'", reporte.ejemplos.get(nombre, "un texto o numero"),
                     validar_texto)


def modo_interactivo() -> int:
    """Pregunta base, formato y limite; despues el reporte y los datos que ese reporte usa."""
    print("REPORTES SQL")
    print("Consulta una base de datos SQLite y guarda el resultado en un archivo.")

    base_defecto = ruta_base_de_datos()
    if base_defecto.is_file():
        base = preguntar("Archivo de la base de datos", r"C:\Users\ana\Documents\empresa.db",
                         validar_base, defecto=str(base_defecto))
    else:
        base = preguntar("Archivo de la base de datos", r"C:\Users\ana\Documents\empresa.db",
                         lambda texto: validar_base(texto) if texto else None,
                         defecto="", texto_enter="usar una base de ejemplo con ventas ficticias de 2026")
        if base is None:
            base = AQUI / "empresa_ejemplo.db" if RAIZ == AQUI else RAIZ / "ejemplos" / "empresa.db"
            if not base.is_file():
                crear_base_ejemplo(base)
                print(f"  Base de ejemplo creada en: {base}")

    formato = preguntar("Formato del archivo: 1 = CSV, 2 = Excel", "2", validar_formato,
                        defecto="1", texto_enter="1 (CSV)")
    limite = preguntar("Cantidad maxima de filas", "10",
                       lambda texto: validar_entero(texto) if texto else None,
                       defecto="", texto_enter="todas")

    reporte = elegir_reporte(cargar_catalogo())
    argumentos = [reporte.id, "--base", str(base), "--formato", formato]
    # Si la consulta tiene su propio :limite se usa ese; si no, se recorta el resultado.
    if limite is not None and "limite" not in reporte.parametros:
        argumentos += ["--max-filas", str(limite)]

    valores: dict[str, str] = {}
    for nombre in reporte.parametros:
        if nombre == "limite":
            valores[nombre] = SIN_LIMITE if limite is None else str(limite)
        else:
            valores[nombre] = preguntar_parametro(reporte, nombre, valores)
        argumentos += [f"--{nombre}", valores[nombre]]
    print()
    return main(argumentos)


def iniciar(argv: list[str]) -> int:
    """Con argumentos funciona como comando; sin argumentos, hace preguntas."""
    if argv:
        return main(argv)
    try:
        try:
            codigo = modo_interactivo()
        except OSError as error:     # Por ejemplo, el archivo de salida esta abierto en Excel.
            print(f"\nError: {error}")
            codigo = 1
        # Sin esta pausa, la ventana abierta con doble clic se cerraria de golpe.
        input("\nPresiona Enter para cerrar...")
        return codigo
    except (KeyboardInterrupt, EOFError):
        print("\nPrograma cerrado.")
        return 1


if __name__ == "__main__":
    sys.exit(iniciar(sys.argv[1:]))
