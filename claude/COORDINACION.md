# Coordinación entre conversaciones (acordado el 24/12/2026)

Dos conversaciones trabajan sobre este repositorio. Antes de subir nada, descargar lo último (`git pull`).

## RECOGIDA (dueña de la app de recogida)
- Todo lo que toque la app: Contadores, Recepción, restos, litros reales, viajes.
- Los ficheros R y D para el programa de Bernardo se tocan **solo** aquí.
- REAL y RESTO **no** se añaden al fichero D hasta que Bernardo confirme el formato y diga que lo tiene listo
  (si llegan antes, su importación puede dar error). Propuesta enviada: al final del D, 18 columnas, como el agua:
  `dd/mm/aaaa;T;0;REAL;;litros;dep;litros;;;;;;;;;;` y `dd/mm/aaaa;T;0;RESTO;;litros;dep;litros;;;;;;;;;;`
- Respuestas de Bernardo (24/12): el resto va con la fecha del día en que se usa (el parte de ese día);
  importar varias veces machaca lo anterior; formato: pendiente de confirmar.

## ANALÍTICAS (oficina.html, repositorio tracequeso)
Lee los datos con la acción `litrosAnaliticas` de `gas/Api.gs`. **No cambiar sin avisar a Joaquín** para que
se ajuste a la vez en ANALÍTICAS:
- Nombres y orden de lo que devuelve: `rec, dep, agua, restos, mirilla, avisos` (añadir datos nuevos al final sí vale).
- Formato de las columnas RESTOS y MIRILLA de PARTE_DIA: `deposito:litros:especie` separados por `|`.
- Enlace a Contadores de un día: `recogida/?desde=oficina&dia=aaaammdd`.
