-- nombre: Empleados de un area
-- descripcion: Lista de empleados de un area especifica.
-- parametros: area
-- ejemplo_area: Ventas
SELECT e.nombre AS empleado, a.nombre AS area
FROM empleados e
JOIN areas a ON a.id = e.area_id
WHERE a.nombre = :area
ORDER BY e.nombre;
