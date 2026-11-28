# Diagnóstico del archivo `DIPLOMADI.xlsx`

Este documento analiza el archivo que ya existe y sirve como punto de partida. La conclusión es simple: **es un buen borrador de ventas, pero no es todavía un modelo de punto de venta ni una base lista para Power Pivot**. Se puede usar como ejemplo de "antes" en clase, no como base del curso.

---

## 1. Qué contiene el archivo

| Hoja | Tabla | Filas de datos | Columnas | Observación |
|---|---|---:|---:|---|
| `clientes` | `Clientes` | 3 | 12 | Datos incompletos y géneros inconsistentes |
| `productos` | `Productos` | 4 | 7 | Producto y variante mezclados |
| `vendedores` | `Vendedor` | 3 | 4 | Nombre de tabla en singular y un typo en una columna |
| `ventas` | `Ventas` | 6 | 5 | Encabezado de ticket; 3 ventas sin detalle |
| `dVentas` | `dVenta` | 5 | 6 | Detalle de venta; total manual fuera de la tabla |

Es un esquema de ventas con encabezado y detalle, que es una buena dirección. El problema es que está a medio camino: no termina de normalizar, no separa producto de variante, no tiene calendario ni métodos de pago, y los datos no alcanzan para demostrar nada.

---

## Estado final del paquete

- El contrato canónico está en `docs\01_modelo_relacional.md:10` y en los propios CSV entregables.
- Archivos limpios: `datos\categorias.csv` (6), `datos\generos.csv` (5), `datos\clientes.csv` (61), `datos\vendedores.csv` (6), `datos\metodospago.csv` (3), `datos\calendario.csv` (365), `datos\productos.csv` (80 SKU) y `datos\ventas.csv` (3,000 líneas / 1,200 tickets). UTF-8 con BOM, separador de argumentos coma, funciones en español México.
- No existe `datos\variantes.csv`; Talla y Color viven en `productos.csv` junto con `PrecioCosto` y `PrecioVenta`. Categoría y Género ya no son texto en ese archivo: viven en `categorias.csv` y `generos.csv` y se referencian con `IDCategoria`/`IDGenero`.
- `datos_sucios` se deja sucio a propósito como ejercicio de limpieza.
- Cualquier cifra, fórmula o nombre anterior que aparezca más abajo describe el estado "antes" o el análisis histórico, no el paquete entregable.

---

## 2. Lo que sí sirve

- Las tablas están separadas por hoja, no todo en una sola hoja.
- Existe una separación incipiente entre `Ventas` (encabezado) y `dVenta` (detalle).
- El detalle usa `ID_Producto` como llave foránea, que es la idea correcta.
- Se usan tablas de Excel y referencias estructuradas en algunas fórmulas.
- El catálogo de productos tiene costo y precio de venta, que permite calcular utilidad.
- El concepto de traer el precio desde el catálogo es correcto; solo está mal implementado (ver más abajo).

---

## 3. Problemas encontrados

### 3.1 El modelo está incompleto para un punto de venta

Faltan piezas que un punto de venta mínimo necesita para operar y para analizar:

| Falta | Por qué importa |
|---|---|
| Tabla de calendario | Sin ella no se puede agrupar por mes, trimestre, día de la semana ni comparar periodos |
| Catálogo de métodos de pago | El método de pago es texto libre o no existe; no se puede analizar |
| Tipo de cliente | No se puede aplicar descuento ni segmentar |
| Descuento por línea o por ticket | No se puede explicar cuánto se dejó de ingresar |
| Hora de la venta | No se pueden analizar horas pico |
| Estado de la venta | No se distingue pagada, cancelada o devuelta |
| Devoluciones | No se puede analizar qué se devuelve |
| Inventario, compras y proveedores | No se puede administrar el stock; se puede dejar como módulo opcional |
| Sucursal o caja | No se puede separar una tienda de otra o un turno de otro |
| Diccionario de datos | Nadie sabe qué significa cada columna ni cuáles son las reglas |

No todo debe ir en el curso. Pero el modelo lógico debe al menos reconocerlo y decidir qué queda dentro y qué queda como "hacia dónde seguir".

### 3.2 No está bien normalizado

**Producto y variante están mezclados.** En `Productos`, cada fila tiene `Talla` y `Color`. Eso significa que cada fila es en realidad una variante vendible (un SKU), no un producto. El nombre del producto se repite en cada talla y color. Para una tienda de ropa esto es importante: "Playera básica" es el producto; "Playera básica / M / Negro" es la variante que se vende.

**La categoría está mal usada.** En los datos, `Categoria` toma valores como "Dama" y "niño", que en realidad son género o segmento, mientras que el tipo de producto está en `Nombre Producto` ("Playera", "Abrigo", "Pantalon", "Blusa"). La categoría debería ser Playeras, Blusas, Pantalones, Vestidos, Abrigos, Accesorios; el género debería ser una columna aparte (Dama, Caballero, Niño, Niña, Unisex).

**Los catálogos son texto repetido.** `Categoria`, `Talla`, `Color`, `Turno` y `TipoCliente` viven como texto dentro de las tablas transaccionales. Eso permite "Hombre", "hombre", "HOMBRE" y "Hombres" en la misma columna, como de hecho ocurre. La solución es tener catálogos y validación.

**Nota:** Las fórmulas en inglés (`SUMIF`, `IFERROR`, `VLOOKUP`, `SUM`) son citas del archivo original `DIPLOMADI.xlsx`. En el paquete entregable se usa es-MX con coma; por ejemplo, `=SI.ERROR(BUSCARV(A2,Productos,6,FALSO),0)` y `=SUMA(F2,F3,F6)`.

**El total del encabezado se calcula con `SUMIF` dentro de la tabla de encabezado.** La columna `Total Venta` de `Ventas` es una columna calculada que suma el detalle:

```excel
=SUMIF(dVenta[ID_Venta],Ventas[[#This Row],[ID_Ventas]],dVenta[Total])
```

Funciona, pero es un agregado a nivel de encabezado guardado en una tabla de filas. Es frágil, redundante y no es la forma correcta de modelar: el total del ticket debe ser una medida o una columna calculada en el detalle, no una columna que mira otra tabla.

**El precio del detalle es una fórmula, no una foto.** En `dVenta`, `Precio Venta` se obtiene con:

```excel
=IFERROR(VLOOKUP(dVenta[[#This Row],[ID_Producto]],Productos[],6,FALSE),0)
```

Eso significa que si mañana cambia el precio del producto, **las ventas de ayer cambian también**. El precio debe guardarse como valor en el momento de la venta. Es el concepto de "foto del dato". Lo mismo pasa con el costo: no se guarda, y la utilidad histórica se calcula con el costo actual.

**El total manual está fuera de la tabla y está mal.** En `dVentas`, la celda `F8` tiene:

```excel
=SUM(F2,F3,F6)
```

Eso suma 750 + 700 + 560 = 2010, pero el detalle completo suma 750 + 700 + 600 + 200 + 560 = 2810. La celda no incluye las filas 4 y 5 y además está fuera de la tabla, así que no crece cuando se agregan líneas. El total de `Ventas` sí da 2810, así que hay una inconsistencia visible entre las dos hojas.

### 3.3 Hay problemas de llaves y tipos de dato

| Problema | Evidencia | Consecuencia |
|---|---|---|
| Llaves de distinto tipo | `Clientes[ID_Cliente]` es número (1005); `Vendedor[ID_Vendedor]` es texto (`V01`) | Las relaciones son más frágiles y difíciles de explicar |
| Nombres inconsistentes | `Ventas[ID_Ventas]` contra `dVenta[ID_Venta]`; `Id_cliente` contra `ID_Cliente`; `Id_Vendedor` contra `ID_Vendedor` | Al relacionar, es fácil equivocarse de columna |
| Tablas en singular y plural | `Vendedor` y `dVenta` en singular; las hojas en plural | Confusión al escribir fórmulas y al hablar en clase |
| Typo en una columna | `Fechalngreso` (ele en lugar de i) | Fórmulas y relaciones que "no encuentran" la columna |
| Nombres con espacios y paréntesis | `Nombre(s)`, `Precio Costo`, `Precio Venta`, `Total Venta` | Las fórmulas necesitan corchetes y son más difíciles de leer |
| Sin `C000` de público general | No existe un cliente comodín | Toda venta debería tener cliente; si no, hay huecos en la relación |
| Sin vendedor comodín | No existe un vendedor "mostrador" | Lo mismo para vendedor |

### 3.4 Los datos están sucios

- `Genero`: "Hombre", "hombre", "HOMBRE", "Hombres" en la misma columna.
- `Talla`: "chica", "Mediano", "Grande", "Extra Grande"; mezcla de idiomas, mayúsculas y criterios.
- Hay filas con datos faltantes (por ejemplo, cliente sin teléfono o sin dirección).
- Hay ventas sin detalle: `Ventas` tiene 6 filas, pero `dVenta` solo tiene líneas para las ventas 1, 2 y 3. Las ventas 4, 5 y 6 tienen total 0.
- Todos los datos de venta están en la misma fecha, así que no se puede mostrar una tendencia.
- Solo hay 3 clientes, 4 productos, 3 vendedores y 5 líneas. No alcanza para una tabla dinámica interesante ni para un dashboard.

### 3.5 No hay nada de análisis ni de automatización

- No hay tabla de calendario.
- No hay tablas dinámicas.
- No hay gráficas.
- No hay segmentaciones.
- No hay modelo de Power Pivot ni relaciones.
- No hay medidas.
- No hay dashboard.
- No hay macros ni botones.
- No hay hoja de parámetros.
- No hay validación de datos ni formato condicional.
- No hay hoja de instrucciones ni diccionario.

---

## 4. Resumen de severidad

| Severidad | Problema | Qué hacer |
|---|---|---|
| Alta | Producto y variante mezclados | Separar en el modelo lógico; en el modelo analítico usar una dimensión de producto a nivel SKU |
| Alta | Categoría usada como género | Separar `Categoria` de `Genero` |
| Alta | Precio y costo no son foto | Guardar `PrecioUnitario` y `CostoUnitario` como valores en la venta |
| Alta | Llaves de distinto tipo y nombres inconsistentes | Estandarizar todas las llaves como texto con prefijo y nombres sin espacios |
| Alta | Sin calendario | Crear `Calendario` y relacionarlo |
| Alta | Datos insuficientes | Generar 1,200 tickets y 3,000 líneas con patrones realistas |
| Media | Total de encabezado con `SUMIF` | Quitar la columna y usar medidas o el total del detalle |
| Media | Total manual fuera de tabla y mal sumado | Eliminar; usar totales de tabla o medidas |
| Media | Sin métodos de pago, tipo de cliente, descuento | Agregar al modelo |
| Media | Sin `C000` de público general | Agregar cliente comodín |
| Baja | Nombres con espacios y paréntesis | Renombrar columnas |
| Baja | Typo `Fechalngreso` | Corregir a `FechaIngreso` |
| Baja | Sin diccionario | Crear hoja de diccionario |

---

## 5. Veredicto

El archivo actual sirve para dos cosas:

1. **Como ejemplo de "antes" en clase.** Se puede mostrar para que los participantes identifiquen redundancia, datos sucios y errores de llave. Es un ejercicio muy bueno.
2. **Como inspiración para los nombres y las columnas.** De ahí se pueden rescatar los nombres de los productos, las tallas, los colores y los vendedores.

No sirve como base del curso porque:

- No tiene el alcance de un punto de venta mínimo.
- No está normalizado.
- No tiene datos suficientes.
- No tiene calendario ni métodos de pago.
- No está preparado para Power Pivot.
- No tiene análisis ni automatización.

La recomendación es **rediseñar el modelo** con los documentos [`01_modelo_relacional.md`](01_modelo_relacional.md) y [`02_datos_y_archivos.md`](02_datos_y_archivos.md), y conservar el archivo actual como material didáctico para la primera sesión.
