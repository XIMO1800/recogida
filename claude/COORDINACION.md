# Coordinación entre conversaciones (acordado el 24/12/2026)

Dos conversaciones trabajan sobre este repositorio. Antes de subir nada, descargar lo último (`git pull`).

## RECOGIDA (dueña de la app de recogida)
- Todo lo que toque la app: Contadores, Recepción, restos, litros reales, viajes.
- Los ficheros R y D para el programa de Bernardo se tocan **solo** aquí.
- REAL y RESTO **ya van en el fichero D** desde el 26/12/2026 (API 33), cuando Bernardo instaló su lectura.
  Al final del D, 18 columnas, como el agua (función lineasRealResto_):
  `dd/mm/aaaa;T;0;REAL;;litros;dep;litros;;;;;;;;;;` y `dd/mm/aaaa;T;0;RESTO;;litros;dep;litros;;;;;;;;;;`
- Respuestas de Bernardo (24/12): el resto va con la fecha del día en que se usa (el parte de ese día);
  importar varias veces machaca lo anterior; formato: aceptado tal cual.
- El D se rehace al guardar el parte (restos) y al guardar los litros reales (guardarMirilla).
- Tipo de queso de cada depósito (API 38, 27/12/2026): columna QUESO de PARTE_DIA, `2:ME|3:OV`, con los códigos T.Q. del programa
  de gestión. Formato aceptado por Bernardo el 28/12/2026, en la 5.ª columna de REAL. **Encendido** el
  28/12/2026 con Bernardo ya preparado (hoja CONFIG, `QUESO_EN_D` = `SI`; para apagarlo, `NO`):
  `dd/mm/aaaa;T;0;REAL;ME;litros;dep;litros;;;;;;;;;;`

## ANALÍTICAS (oficina.html, repositorio tracequeso)
Lee los datos con la acción `litrosAnaliticas` de `gas/Api.gs`. **No cambiar sin avisar a Joaquín** para que
se ajuste a la vez en ANALÍTICAS:
- Nombres y orden de lo que devuelve: `rec, dep, agua, restos, mirilla, avisos` (añadir datos nuevos al final sí vale).
- Formato de las columnas RESTOS y MIRILLA de PARTE_DIA: `deposito:litros:especie` separados por `|`.
- Enlace a Contadores de un día: `recogida/?desde=oficina&dia=aaaammdd`.
