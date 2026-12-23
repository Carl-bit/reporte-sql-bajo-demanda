# Reporte SQL bajo demanda

Saca reportes de una base de datos SQLite sin escribir consultas: eliges un reporte de una lista, indicas las fechas y obtienes un archivo CSV o Excel.

## Qué necesitas descargar

Un solo archivo; no hace falta descargar el repositorio.

1. Abre [`reporte.bat`](reporte.bat) en GitHub.
2. Presiona el botón **Download raw file** (flecha hacia abajo), arriba a la derecha del código.

**Python 3.10 o superior** también es necesario, pero no tienes que instalarlo antes. Si no lo tienes, el programa pide tu autorización para descargarlo. Si respondes que no, te indica cómo instalarlo y se cierra sin cambiar nada.

**openpyxl** solo se necesita para crear archivos Excel. Si eliges Excel y no lo tienes, el programa también pide autorización para instalarlo. Si respondes que no, puedes usar CSV, que también se abre en Excel.

En Linux o Mac, descarga [`reporte.py`](src/reporte.py) y ejecuta `python3 reporte.py`.

## Cómo usarlo

1. Haz doble clic en `reporte.bat`.
2. Escribe la ruta de tu base de datos. Si no tienes una, presiona Enter para crear una de ejemplo.
3. Elige el formato y la cantidad máxima de filas.
4. Elige el reporte y completa los datos que pide, como las fechas.

```
Numero del reporte que necesitas
  Ejemplo: 1
> 3

Fecha de inicio (ano-mes-dia)
  Ejemplo: 2026-01-01
> 2026-01-01
```

El archivo queda en la carpeta `reportes`, junto al programa.

Los reportes incluidos funcionan con las tablas de la base de ejemplo. Para consultar tu propia base, crea una carpeta `consultas` junto al programa con tus archivos `.sql`, siguiendo el formato de [estos ejemplos](consultas/).

> Windows puede mostrar "Windows protegió su PC" porque el archivo viene de internet y no está firmado. Puedes revisar su contenido con el Bloc de notas. Para abrirlo: **Más información > Ejecutar de todas formas**.

---

## Desarrollo

Lo que sigue documenta cómo se construyó la herramienta. No hace falta para usarla.

**Estado:** nivel 1 terminado. Nivel 2 en curso.

### Problema

Cada vez que alguien pide datos de una base ("ventas del mes", "usuarios activos por área"), hay que escribir la consulta, ejecutarla y armar el archivo a mano.

### Objetivo

Una herramienta que se **ejecuta manualmente cuando se necesita un reporte**: el usuario elige un reporte de un catálogo de consultas guardadas, indica sus parámetros (por ejemplo, un rango de fechas) y obtiene el resultado en CSV o Excel. No es una automatización programada: es una herramienta de consulta rápida y reutilizable.

### Nivel 1 (mínimo para considerarla terminada)

- [x] Catálogo de reportes: cada reporte es un archivo `.sql` en una carpeta `consultas/`, con un nombre y una descripción.
- [x] Comando para listar los reportes disponibles.
- [x] Ejecución de un reporte con parámetros desde la terminal (`--desde`, `--hasta`, `--area`).
- [x] Usa **consultas parametrizadas** (nunca concatenar texto en el SQL) para evitar inyección SQL.
- [x] Exporta el resultado a CSV o Excel con nombre automático (`ventas_2026-12-01_2026-12-31.xlsx`).
- [x] Datos de conexión en un archivo `.env`, fuera del repositorio.
- [x] Incluye una base SQLite de ejemplo con datos ficticios para probarla.

### Nivel 2 (extras)

- [ ] Soporte para PostgreSQL además de SQLite.
- [ ] Validación de parámetros (fechas válidas, rango correcto) antes de ejecutar.
- [ ] Hoja de resumen en el Excel (totales, conteos) y formato de columnas.
- [x] Menú interactivo en la terminal para elegir el reporte y los parámetros sin recordar los argumentos.
- [ ] Conexión en modo solo lectura.

### Criterios de aceptación

- Agregar un reporte nuevo solo requiere crear un archivo `.sql`, sin tocar el código.
- Un parámetro malicioso (por ejemplo `'; DROP TABLE ventas; --`) no afecta la base.
- El archivo generado se abre correctamente en Excel.

### Uso avanzado

Con argumentos no hace preguntas, lo que sirve para automatizarlo. `--help` muestra todas las opciones.

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt

python ejemplos/crear_base.py
python src/reporte.py --listar
python src/reporte.py ventas_por_mes --desde 2026-01-01 --hasta 2026-06-30
python src/reporte.py productos_mas_vendidos --desde 2026-01-01 --hasta 2026-12-31 --limite 3 --formato xlsx
pytest
```

Cada reporte es un archivo `.sql` en `consultas/`. Una línea opcional `-- ejemplo_area: Ventas` define el ejemplo que se muestra al pedir ese parámetro. `--max-filas N` recorta el resultado de cualquier reporte. La ruta de la base se configura en `.env` (ver `env.ejemplo`).

El `.bat` contiene una copia de `src/`. Después de cambiar el código, se genera de nuevo con `python herramientas/generar_ejecutables.py`.

### Qué practico

SQL (consultas con filtros, agrupaciones y uniones), conexión a bases con Python, consultas parametrizadas y seguridad, exportación con `pandas` u `openpyxl`, y diseño de herramientas extensibles.
