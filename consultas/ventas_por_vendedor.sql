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
