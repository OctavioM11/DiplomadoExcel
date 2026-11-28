---
title: "Consistencia de ventas: IDVenta, DetalleVentas y modelo estrella"
---

# **Objetivo**

Resolver tres dudas que aparecen al revisar el libro del curso: dónde se aplica `DetalleVentas`, por qué se repite `IDVenta` en `Ventas` y si las cifras que coinciden esconden algún error. La idea central es que el paquete entregable usa un **modelo estrella a nivel línea** en `datos\ventas.csv` y en la tabla `Ventas` de `08_Ventas`, mientras que `DetalleVentas` pertenece solo al modelo 3NF de referencia.

Esta nota es para instructor y alumnos. Se trabaja con Excel en español (México): los argumentos de las fórmulas se separan con **coma** y las funciones de DAX se dejan en inglés.

# **Respuesta corta**

- **No hay duplicado.** `IDVenta` es el folio del ticket, no una llave de línea: un ticket con varios productos repite ese folio de forma legítima.
- **`DetalleVentas` es referencia 3NF.** Está documentado en `docs\01_modelo_relacional.md` y `docs\modelo_relacional_visual.svg`, pero no está implementado en los CSV ni en el libro.
- **La confusión es comprensible, pero el sistema es consistente.** Estás comparando dos modelos distintos; los conteos y el total de `Importe` cuadran.

# **Por qué se repite IDVenta**

El grano de la tabla `Ventas` es **una fila por producto vendido dentro de un ticket**. `IDVenta` identifica el ticket completo; por eso se repite en cada línea de ese mismo ticket. El ejemplo real del paquete es el ticket 1001:

| IDVenta | IDProducto | NombreProducto | Línea del ticket |
|---:|---|---|---:|
| 1001 | P0001 | Playera básica cuello redondo | 1 |
| 1001 | P0034 | Abrigo largo | 2 |
| 1001 | P0070 | Cinturón | 3 |

Las tres filas son tres ventas distintas de producto, no tres copias de una misma venta. La llave lógica de la tabla de hechos es la combinación `IDVenta + IDProducto` (o `IDVenta + fila` dentro del libro). **No existe una columna `IDLineaVenta` en el paquete actual y no debe inventarse** para resolver la duda.

Los números del paquete confirman este grano: hay **3,000 líneas** y **1,200 tickets**, es decir, un promedio de **2.5 líneas por ticket**. Un promedio mayor que 1 es precisamente lo que se espera cuando un ticket lleva varios productos.

# **Dónde quedó DetalleVentas**

| Aspecto | Modelo 3NF de referencia | Modelo estrella entregable |
|---|---|---|
| Dónde vive | `docs\01_modelo_relacional.md` y `docs\modelo_relacional_visual.svg` | `datos\ventas.csv` y tabla `Ventas` de `08_Ventas` |
| Qué representa `Ventas` | Encabezado del ticket: una fila por ticket | Hechos a nivel línea: una fila por producto del ticket |
| Qué representa `DetalleVentas` | Las líneas de cada ticket | No existe: `Ventas` ya contiene las líneas |
| Llave de línea | `IDVenta` en `Ventas` más `IDVenta + IDProducto` en `DetalleVentas` | `IDVenta + IDProducto` (o `IDVenta + fila` en el libro) |
| Estado en el paquete | Explicación teórica; no está implementado | Implementado; es el que usan las dinámicas y el modelo |

En 3NF la separación tiene sentido: `Ventas` guarda folio, fecha, cliente, vendedor, método de pago y total; `DetalleVentas` guarda producto, cantidad, precio, descuento e importe de cada línea. En estrella esa separación se deshace de manera deliberada: `Ventas` ya es la tabla de hechos a nivel línea y las dimensiones (`Productos`, `Clientes`, `Vendedores`, `MetodosPago`, `Calendario`) rodean esa tabla, con `Categorias` y `Generos` como tablas maestras en `02_Parametros`. Por eso **no hace falta una tabla de detalle separada**.

La regla de clase se mantiene: **se explica el modelo normalizado, se implementa el modelo en estrella**. Confundir ambos es normal la primera vez; el error sería buscar en el libro una tabla que solo existe en el dibujo de referencia.

# **Qué hacen las tablas dinámicas**

Las tablas dinámicas y las gráficas dinámicas **no duplican IDs**: solo agrupan las filas que ya existen en `Ventas`. Si en una dinámica aparece el mismo `IDVenta` más de una vez, significa que se arrastró `IDVenta` junto con `IDProducto` o `Categoría`. El campo `IDVenta` se está usando como etiqueta de línea, no como conteo de tickets.

Para contar tickets, la medida de DAX correcta es:

```dax
Tickets = DISTINCTCOUNT(Ventas[IDVenta])
```

En Excel, sin modelo de datos, la distinción queda así:

```excel
=CONTARA(Ventas[IDVenta])
=SUMAPRODUCTO(1/CONTAR.SI(Ventas[IDVenta],Ventas[IDVenta]))
```

La primera cuenta **líneas** y devuelve 3,000; la segunda cuenta **tickets distintos** y devuelve 1,200. `UNICOS` sirve para lo mismo en Microsoft 365, pero se dejó fuera para conservar compatibilidad con versiones anteriores. Si necesitas ver el desglose en una dinámica, deja `IDProducto` o `Categoría` en Filas y usa la medida `Tickets` en Valores: verás cuántos tickets distintos contribuyen a cada grupo, sin repetir folios como si fueran registros nuevos.

# **Inconsistencias que sí se corrigieron**

Hubo una inconsistencia documental real y ya se corrigió: antes se afirmaba que la condición **"Frecuente con cantidad >= 3"** daba un 5 % de descuento. En los datos generados, **Frecuente siempre recibe 5 %** y **Mayoreo 10 %**; además, hay una promoción ocasional que puede subir el descuento hasta **15 %**. La regla por cantidad no forma parte del descuento aplicado en el paquete.

Tampoco busques los porcentajes en `B2`, `B3` o `B4`. Los descuentos viven en la tabla `DescuentosTipoCliente`, en `02_Parametros!A11:B14`:

| TipoCliente | Descuento |
|---|---:|
| Público general | 0 % |
| Frecuente | 5 % |
| Mayoreo | 10 % |

La promoción ocasional se aplica sobre esos valores base. `02_Parametros` es una de las hojas ocultas a propósito: `02_Parametros`, `08_Ventas`, `09_Calculos`, `12_Modelo` y `15_DatosSucios`. Para verlas, haz clic derecho en la pestaña → **Mostrar**. No las modifiques solo por revisarlas.

# **Lista de verificación**

Con la tabla `Ventas` visible, comprueba estos cuatro resultados. Si los cuatro coinciden, el paquete está consistente y el `IDVenta` repetido es esperado.

| Verificación | Fórmula | Resultado esperado |
|---|---|---:|
| Líneas de venta | `=CONTARA(Ventas[IDVenta])` | 3000 |
| Tickets distintos | `=SUMAPRODUCTO(1/CONTAR.SI(Ventas[IDVenta],Ventas[IDVenta]))` | 1200 |
| Líneas sin producto | `=CONTAR.SI(Ventas[IDProducto],"")` | 0 |
| Total de importes | `=SUMA(Ventas[Importe])` | 1787099.15 |

```excel
=CONTARA(Ventas[IDVenta])
=SUMAPRODUCTO(1/CONTAR.SI(Ventas[IDVenta],Ventas[IDVenta]))
=CONTAR.SI(Ventas[IDProducto],"")
=SUMA(Ventas[Importe])
```

El cociente entre la primera y la segunda cifra es 3000 / 1200 = 2.5 líneas por ticket, exactamente el promedio documentado. La tercera fórmula confirma que ninguna línea quedó sin `IDProducto`, y la cuarta cierra el total de `Importe` del paquete.

Conclusión: no le falta una tabla al paquete; está usando el modelo estrella, y el ID repetido es el folio del ticket.
