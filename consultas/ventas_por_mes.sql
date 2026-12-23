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
