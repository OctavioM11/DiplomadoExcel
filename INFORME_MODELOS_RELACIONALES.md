# Reporte: los dos modelos del proyecto y cómo se usan

> **Generado:** 27 de noviembre de 2026
> **Alcance:** revisión de solo lectura para generar este informe; el paquete final sí fue regenerado después.

---

## Estado final del paquete

- El contrato canónico está en `docs\01_modelo_relacional.md:10` y en los propios CSV entregables.
- Archivos limpios: `datos\categorias.csv` (6), `datos\generos.csv` (5), `datos\clientes.csv` (61), `datos\vendedores.csv` (6), `datos\metodospago.csv` (3), `datos\calendario.csv` (365), `datos\productos.csv` (80 SKU) y `datos\ventas.csv` (3,000 líneas / 1,200 tickets). UTF-8 con BOM, separador de argumentos coma, funciones en español México.
- No existe `datos\variantes.csv`; Talla y Color viven en `productos.csv` junto con `PrecioCosto` y `PrecioVenta`.
- `datos_sucios` se deja sucio a propósito como ejercicio de limpieza.
- Cualquier cifra, fórmula o nombre anterior que aparezca más abajo describe el estado "antes" o el análisis histórico, no el paquete entregable.

---

## 1. Resumen ejecutivo

Sí existen dos modelos, pero **no son dos modelos “relacionales compitiendo”**:

| Modelo | Nombre del documento | Propósito | Dónde está |
|---|---|---|---|
| **Modelo lógico 3NF** | Modelo operativo / normalizado | Capturar y operar sin redundancias | SVG + `docs/01_modelo_relacional.md:54-323` |
| **Modelo analítico en estrella** | Modelo para análisis | Alimentar tablas dinámicas y dashboard | Forma de los datos en `Tienda de ropa (en desarrollo).xlsx` |

La frase clave está en `docs/01_modelo_relacional.md:3-8`: **se explica el modelo normalizado, se implementa el modelo en estrella**. No se mezclan en la misma explicación.

La confusión viene de tres cosas concretas:

1. **`Ventas` significa dos cosas distintas.** En 3NF es el **encabezado del ticket** (una fila por ticket). En la estrella es la **tabla de hechos** (una fila por línea de ticket).
2. **`Productos` también significa dos cosas.** En 3NF es el **estilo** (“Playera básica”); en la estrella es el **SKU** (“Playera básica / M / Negro”).
3. **`12_Modelo` parece un modelo, pero es una hoja que documenta tablas, relaciones y medidas como texto.** No es un modelo de Power Pivot ejecutándose.

---

## 2. Modelo 3NF: para operar

Es el modelo del SVG. Responde a: **¿cómo debería guardarse la información en un sistema real de punto de venta?**

Características (`docs/01_modelo_relacional.md:203-231`):

- `Ventas` = encabezado del ticket: `IDVenta`, `Fecha`, `Hora`, `IDCliente`, `IDVendedor`, `IDMetodoPago`, totales, estado.
- `DetalleVentas` = líneas: `IDDetalleVenta` (PK), `IDVenta` (FK), `IDVariante` (FK), `Cantidad`, `PrecioUnitario`, `CostoUnitario`, `Importe`.
- `Productos` = estilo; `VariantesProducto` = SKU con talla, color, precio y costo.
- Catálogos separados: `Categorias`, `Marcas`, `Tallas`, `Colores`, `TiposCliente`.

**Ventaja:** no hay anomalías de actualización, borrado ni inserción (`docs/01_modelo_relacional.md:249-277`). Si cambia el turno de Ana, se cambia una fila en `Vendedores`, no 500 ventas.

**Estado real:** este modelo **no está implementado en ningún libro**. Está en el SVG y en la documentación. El SVG muestra 12 tablas; `Calendario` se documenta aparte en el modelo lógico (`INFORME_DE_TRABAJO.md:89`) y aparece completo en el modelo estrella.

---

## 3. Modelo estrella: para analizar

Responde a: **¿cómo acomodo los datos para que una tabla dinámica responda rápido y sea fácil de arrastrar campos?**

Estructura (`docs/01_modelo_relacional.md:325-443`):

- **Hecho:** `Ventas`, una fila por línea de ticket.
- **Dimensiones:** `Productos` (nivel SKU), `Clientes`, `Vendedores`, `MetodosPago`, `Calendario`.

Mapeo desde el 3NF:

| 3NF | Estrella | Transformación |
|---|---|---|
| `Productos` + `VariantesProducto` + `Categorias` + `Tallas` + `Colores` + `Marcas` | `Productos` | Se aplana en una fila por SKU |
| `Clientes` + `TiposCliente` | `Clientes` | `TipoCliente` queda como columna |
| `Ventas` + `DetalleVentas` | `Ventas` | Se aplana encabezado + detalle |

### Ejemplo con el mismo ticket

Ticket `1001` con dos productos:

**En 3NF:**

| Ventas (encabezado) | |
|---|---|
| 1001 | 2025-01-01, C000, V01, MP01 |

| DetalleVentas | IDVenta | Producto |
|---|---|---|
| 1 | 1001 | P0001 |
| 2 | 1001 | P0034 |

`IDVenta` se repite en el detalle, pero ahí **no es PK**: la PK es `IDDetalleVenta`. Por eso no se invalida nada.

**En estrella:**

| Ventas (hecho) | IDVenta | IDProducto | Cantidad | Importe |
|---|---|---|---|---|
| Línea 1 | 1001 | P0001 | 1 | 189.05 |
| Línea 2 | 1001 | P0034 | 1 | 1199 |

Aquí `IDVenta` se repite **en la tabla de hechos**, y eso está bien: el grano es la línea. Los tickets se cuentan con `DISTINCTCOUNT(Ventas[IDVenta])`, no con `COUNT`.

**Conclusión:** no se elimina `DetalleVentas` para evitar la relación muchos-a-muchos. En 3NF esa tabla **es** la solución. En la estrella se funde con el encabezado, pero mantiene una fila por línea.

---

## 4. ¿Por qué se desnormaliza?

Está en `docs/01_modelo_relacional.md:445-452` y en `proyecto_integrador_excel_punto_de_venta.md:71-78`:

1. **Compresión:** Power Pivot guarda columnas por valor; repetir “Playeras” es barato.
2. **Simplicidad:** una estrella de 5 dimensiones es más fácil de enseñar que un modelo de 11 tablas con relaciones encadenadas.
3. **Consultas:** puedes arrastrar `Categoria`, `Talla` o `NombreVendedor` directo al panel de tablas dinámicas.
4. **Redundancia controlada:** `PrecioUnitario` y `CostoUnitario` se guardan como “foto” para que la venta histórica no cambie (`docs/01_modelo_relacional.md:279-285`).

En resumen: **se desnormaliza para analizar, no para capturar**. La captura sigue siendo el modelo 3NF.

---

## 5. Cómo se está usando realmente en el libro

Esto es lo que generó la ambigüedad. En el libro entregable `Tienda de ropa (en desarrollo).xlsx` (antes se revisó `Tienda_Ropa_Propuesta.xlsm` como contexto histórico):

| Hoja | Qué es en realidad |
|---|---|
| `03_Productos` | Dimensión `Productos` del estrella, a nivel SKU |
| `04_Clientes`, `05_Vendedores`, `06_MetodosPago`, `07_Calendario` | Dimensiones del estrella |
| `08_Ventas` | Tabla de hechos del estrella, una fila por línea |
| `09_Calculos` | Capa de apoyo: trae nombres con fórmulas y calcula utilidad, margen, mes |
| `11_Analisis` | Resúmenes con `SUMIFS` sobre `Calculos` + gráficas |
| `12_Modelo` | Documentación del modelo + 4 tablas dinámicas normales y segmentación |
| `13_Dashboard` | KPIs con `SUM(Calculos[Importe])` y gráficas |

Puntos importantes:

- `08_Ventas` incluye columnas de apoyo: `NombreProducto`, `Categoria`, `NombreVendedor`. En un estrella real con Power Pivot, esas columnas vendrían de las dimensiones con `RELATED`, no se repetirían en el hecho.
- `11_Analisis` usa `SUMIFS`, **no DAX**.
- `12_Modelo` lista relaciones y medidas DAX como texto, pero **el archivo no contiene un modelo de Power Pivot real**: no hay `xl/model/item1.data` dentro del `.xlsx` entregable. Las 4 tablas dinámicas usan una caché normal.
- Por lo tanto, la estrella está aplicada en la **forma de los datos**, pero no en el **motor** (relaciones + medidas DAX).

---

## 6. Veredicto de corrección

| Afirmación | Veredicto |
|---|---|
| “El libro implementa el modelo 3NF” | **Falso.** Solo está en el SVG y en la documentación. |
| “El libro implementa un estrella” | **Parcialmente cierto.** La forma sí; el modelo de Power Pivot no. |
| “Las tablas dinámicas usan el estrella” | **Cierto en forma**, técnicamente usan caché normal y columnas de apoyo. |
| “Hay medidas DAX funcionando” | **No.** Están documentadas en `ModeloMedidas`, pero no se ejecutan. |
| “El dashboard sirve para analizar ventas” | **Sí.** Funciona sobre `Calculos` con fórmulas y gráficas. |
| “Tu libro ‘en desarrollo’ tiene alguno de los dos modelos completo” | **Estrella en forma, sí:** el libro regenerado trae `Ventas` a nivel línea con 3,000 filas y dimensiones planas. El 3NF sigue solo documentado. |

Conclusión: el diseño conceptual es correcto y está bien justificado. La **ambigüedad está en la implementación**, no en la teoría. El libro hace una simulación didáctica del estrella porque el curso es de Excel, no de bases de datos ni de DAX avanzado.

---

## 7. ¿Sirven para generar el análisis?

Sí, pero con matices:

- El **modelo 3NF por sí solo no es cómodo** para un dashboard: obligaría a unir encabezado, detalle, variantes, tallas y colores antes de graficar.
- El **estrella es el que habilita el análisis**: por eso existe `08_Ventas` a nivel línea y `09_Calculos` con los atributos ya resueltos.
- El dashboard de `13_Dashboard` y los resúmenes de `11_Analisis` funcionan y son válidos como análisis de datos.
- Lo que no funcionaría es prometer “Power Pivot con medidas DAX” si no se construye el modelo real.

---

## 8. Recomendación para eliminar la ambigüedad

Elige una de estas dos rutas antes de seguir:

**Ruta A — Mantener el curso como está.** Está bien para Excel básico/intermedio. Solo conviene renombrar `12_Modelo` a **“Modelo (documentado)”** y decir explícitamente: “las relaciones se simulan con columnas de apoyo y `SUMIFS`”.

**Ruta B — Hacer el estrella real.** Cargar `08_Ventas` y las dimensiones al modelo de Power Pivot, crear las 5 relaciones, definir las medidas DAX y quitar `NombreProducto`, `Categoria` y `NombreVendedor` del hecho. Entonces sí se estaría usando el estrella de verdad.

Para el libro “en desarrollo” ya no hay decisión pendiente: el generador carga una sola `Ventas` a nivel línea con las 3,000 filas y mantiene el 3NF solo en la documentación.

---

## 9. Alcance y riesgo

No se modificó ningún archivo mientras se generaba este reporte; el paquete final sí fue regenerado después.

Riesgo: el dictamen sobre Power Pivot se basa en la inspección interna del libro (sin `xl/model/`). Si se construye un modelo real en otro equipo, confirma en la cinta antes de darlo por definitivo.
