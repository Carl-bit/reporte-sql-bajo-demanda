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
