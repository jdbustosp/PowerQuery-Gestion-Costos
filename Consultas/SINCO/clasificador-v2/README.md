# Clasificador v2 (2026-12-01)

Versión de las consultas que leen con `FxGitHub("SINCO/clasificador-v2/<nombre>")` (desde 2026-12-23; antes
iban incrustadas, así que un cambio aquí llega a todos esos libros al actualizar) los libros con el catálogo de 5 columnas
(Centro de Costos, Codigo ins, Ins, Clasificador, Estado; regla manual = Estado `MANUAL`) y sin la tabla
Clasificador. Se guarda aquí para no adelantar a los demás libros, que siguen leyendo `Consultas/SINCO/<nombre>.m`.

- `BD_Origen.m`: clasificador por etapas; el MANUAL del catálogo manda primero. Columnas Fecha factura y Fecha OC/entrada.
- `CATALOGO_INSUMOS_CC.m`: 5 columnas; MANUAL / MANUAL (heredado) / CLASIFICADO / PENDIENTE / REVISAR.
- `COMPRAS.m`, `F_Globales.m`, `LISTAS_DESPLEGABLES.m` (lista CLASIFICADORES para la validación del catálogo).

`BD` sigue siendo `Consultas/SINCO/BD.m` (común): desde 2026-12-01 lee las reglas MANUAL del catálogo v2 y respeta
el clasificador de BD_Origen antes de "mayoritario"/zOtros; con el catálogo anterior se comporta igual que antes.
