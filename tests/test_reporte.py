"""Pruebas del reporte SQL bajo demanda.

La 'fixture' base crea una base SQLite pequena y conocida para cada prueba.
"""
import csv
import sqlite3

import pytest

import reporte


@pytest.fixture
def base(tmp_path):
    ruta = tmp_path / "prueba.db"
    con = sqlite3.connect(ruta)
    con.executescript("""
        CREATE TABLE areas (id INTEGER PRIMARY KEY, nombre TEXT);
        CREATE TABLE empleados (id INTEGER PRIMARY KEY, nombre TEXT, area_id INTEGER);
        CREATE TABLE ventas (id INTEGER PRIMARY KEY, fecha TEXT, vendedor_id INTEGER,
                             producto TEXT, cantidad INTEGER, precio_unitario INTEGER);
        INSERT INTO areas VALUES (1, 'Ventas'), (2, 'TI');
        INSERT INTO empleados VALUES (1, 'Ana', 1), (2, 'Luis', 2);
        INSERT INTO ventas VALUES
            (1, '2026-01-10', 1, 'Mouse', 2, 1000),
            (2, '2026-01-20', 1, 'Teclado', 1, 3000),
            (3, '2026-02-05', 1, 'Mouse', 1, 1000);
    """)
    con.commit()
    con.close()
    return ruta


def leer_csv(ruta):
    with open(ruta, encoding="utf-8-sig") as f:
        return list(csv.reader(f, delimiter=";"))


def test_catalogo_lee_encabezados():
    catalogo = reporte.cargar_catalogo()
    assert catalogo["ventas_por_mes"].parametros == ["desde", "hasta"]
    assert catalogo["empleados_por_area"].nombre == "Empleados de un area"


def test_parametros_desde_la_terminal():
    assert reporte.leer_parametros(["--desde", "2026-01-01", "--hasta", "2026-01-31"]) == \
        {"desde": "2026-01-01", "hasta": "2026-01-31"}
    with pytest.raises(ValueError):
        reporte.leer_parametros(["--desde"])


def test_faltan_o_sobran_parametros():
    r = reporte.cargar_catalogo()["ventas_por_mes"]
    with pytest.raises(ValueError, match="Faltan"):
        reporte.validar_parametros(r, {"desde": "2026-01-01"})
    with pytest.raises(ValueError, match="no usa"):
        reporte.validar_parametros(r, {"desde": "a", "hasta": "b", "area": "TI"})


def test_ventas_por_mes(base, tmp_path):
    codigo = reporte.main(["ventas_por_mes", "--desde", "2026-01-01", "--hasta", "2026-12-31",
                           "--base", str(base), "--salida", str(tmp_path / "out")])
    assert codigo == 0
    filas = leer_csv(tmp_path / "out" / "ventas_por_mes_2026-01-01_2026-12-31.csv")
    assert filas == [["mes", "cantidad_ventas", "total_vendido"],
                     ["2026-01", "2", "5000"], ["2026-02", "1", "1000"]]


def test_limite_funciona(base, tmp_path):
    reporte.main(["productos_mas_vendidos", "--desde", "2026-01-01", "--hasta", "2026-12-31",
                  "--limite", "1", "--base", str(base), "--salida", str(tmp_path)])
    filas = leer_csv(tmp_path / "productos_mas_vendidos_2026-01-01_2026-12-31_1.csv")
    assert len(filas) == 2 and filas[1][0] == "Mouse"


def test_inyeccion_sql_no_afecta_la_base(base, tmp_path):
    malicioso = "TI'; DROP TABLE ventas; --"
    codigo = reporte.main(["empleados_por_area", "--area", malicioso,
                           "--base", str(base), "--salida", str(tmp_path)])
    assert codigo == 0
    con = sqlite3.connect(base)
    assert con.execute("SELECT COUNT(*) FROM ventas").fetchone()[0] == 3   # la tabla sigue ahi
    con.close()


def test_exporta_excel(base, tmp_path):
    from openpyxl import load_workbook
    reporte.main(["empleados_por_area", "--area", "Ventas", "--formato", "xlsx",
                  "--base", str(base), "--salida", str(tmp_path)])
    hoja = load_workbook(tmp_path / "empleados_por_area_Ventas.xlsx").active
    assert [c.value for c in hoja[1]] == ["empleado", "area"]
    assert hoja["A2"].value == "Ana"


def test_reporte_inexistente(base):
    assert reporte.main(["no_existe", "--base", str(base)]) == 1


def test_nuevo_reporte_sin_tocar_codigo(tmp_path):
    (tmp_path / "mi_reporte.sql").write_text(
        "-- nombre: Prueba\n-- descripcion: x\n-- parametros: anio\nSELECT :anio AS anio;\n")
    catalogo = reporte.cargar_catalogo(tmp_path)
    assert catalogo["mi_reporte"].parametros == ["anio"]


def test_leer_env(tmp_path):
    env = tmp_path / ".env"
    env.write_text('# comentario\nDB_PATH="datos/mi.db"\n\nOTRA=1\n')
    assert reporte.leer_env(env) == {"DB_PATH": "datos/mi.db", "OTRA": "1"}


# --- Modo interactivo ---------------------------------------------------------
def responder(monkeypatch, *respuestas):
    """Simula a una persona que escribe estas respuestas, en orden."""
    cola = iter(respuestas)
    monkeypatch.setattr("builtins.input", lambda _="": next(cola))


def test_interactivo_formato_y_limite_antes_que_reporte_y_fechas(base, tmp_path, monkeypatch):
    monkeypatch.setattr(reporte, "CARPETA_REPORTES", tmp_path)
    responder(monkeypatch, str(base), "1", "1", "ventas_por_mes",
              "2026-13-45", "2026-01-01", "2025-01-01", "2026-12-31", "")
    assert reporte.iniciar([]) == 0
    # El limite recorta el resultado y queda indicado en el nombre.
    filas = leer_csv(tmp_path / "ventas_por_mes_2026-01-01_2026-12-31_max1.csv")
    assert filas[1:] == [["2026-01", "2", "5000"]]


def test_interactivo_sin_limite(base, tmp_path, monkeypatch):
    monkeypatch.setattr(reporte, "CARPETA_REPORTES", tmp_path)
    responder(monkeypatch, str(base), "", "", "productos_mas_vendidos", "2026-01-01", "2026-12-31", "")
    assert reporte.iniciar([]) == 0
    assert len(leer_csv(tmp_path / "productos_mas_vendidos_2026-01-01_2026-12-31_todos.csv")) == 3


def test_excel_sin_openpyxl_y_sin_autorizacion(monkeypatch):
    monkeypatch.setattr(reporte, "tiene_openpyxl", lambda: False)
    monkeypatch.setattr(reporte, "instalar_openpyxl", lambda: pytest.fail("instalo sin permiso"))
    responder(monkeypatch, "")
    with pytest.raises(ValueError, match="Se necesita openpyxl"):
        reporte.validar_formato("2")


def test_excel_sin_openpyxl_con_autorizacion(monkeypatch):
    monkeypatch.setattr(reporte, "tiene_openpyxl", lambda: False)
    monkeypatch.setattr(reporte, "instalar_openpyxl", lambda: True)
    responder(monkeypatch, "s")
    assert reporte.validar_formato("2") == "xlsx"


def test_comando_excel_sin_openpyxl_devuelve_error(base, monkeypatch):
    monkeypatch.setattr(reporte, "tiene_openpyxl", lambda: False)
    assert reporte.main(["empleados_por_area", "--area", "TI", "--formato", "xlsx", "--base", str(base)]) == 1


def test_consultas_incluidas_iguales_a_la_carpeta(tmp_path):
    assert reporte.cargar_catalogo(tmp_path) == reporte.cargar_catalogo()


def test_base_que_no_es_sqlite(tmp_path):
    (tmp_path / "x.db").write_text("no soy una base")
    with pytest.raises(ValueError, match="SQLite"):
        reporte.validar_base(str(tmp_path / "x.db"))
