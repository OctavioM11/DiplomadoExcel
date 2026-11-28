# Modelo relacional y modelo analítico

Este documento tiene dos partes que conviene no mezclar:

1. **Modelo lógico normalizado (3NF):** el modelo "correcto" para operar la tienda. Sirve para explicar entidades, llaves, relaciones y normalización.
2. **Modelo analítico en estrella:** el que se implementa en Power Pivot. Es una desnormalización deliberada para analizar rápido.

La regla para la clase es: **se explica el modelo normalizado, se implementa el modelo en estrella**. Así el participante entiende por qué el modelo analítico repite algunas cosas y por qué eso no es un error.

## Contrato implementado en datos/*.csv

Estas son las cabeceras exactas, en orden, de los ocho CSV limpios del paquete entregable:

| Archivo | Cabeceras |
|---|---|
| `datos/categorias.csv` | `IDCategoria`, `Categoria` |
| `datos/generos.csv` | `IDGenero`, `Genero` |
| `datos/clientes.csv` | `IDCliente`, `NombreCompleto`, `TipoCliente`, `Genero`, `Municipio`, `Estado`, `FechaAlta`, `Activo` |
| `datos/vendedores.csv` | `IDVendedor`, `NombreVendedor`, `Turno`, `FechaIngreso`, `Activo` |
| `datos/metodospago.csv` | `IDMetodoPago`, `NombreMetodo`, `Activo` |
| `datos/calendario.csv` | `Fecha`, `Anio`, `Mes`, `NombreMes`, `Trimestre`, `DiaSemana`, `NombreDia`, `Semana`, `EsFinSemana` |
| `datos/productos.csv` | `IDProducto`, `NombreProducto`, `IDCategoria`, `IDGenero`, `Talla`, `OrdenTalla`, `Color`, `Marca`, `PrecioCosto`, `PrecioVenta`, `Activo` |
| `datos/ventas.csv` | `IDVenta`, `Fecha`, `IDCliente`, `IDVendedor`, `IDMetodoPago`, `IDProducto`, `Cantidad`, `PrecioUnitario`, `Descuento`, `Importe`, `CostoUnitario`, `NombreProducto`, `Categoria`, `NombreVendedor`, `Mes` |

`modelo_relacional_visual.svg` es un diseño 3NF de referencia para explicar entidades, llaves y normalización; no describe los archivos que se entregan. El entregable usa el modelo estrella: `Ventas` como tabla de hechos y `Clientes`, `Vendedores`, `MetodosPago`, `Productos` y `Calendario` como dimensiones. `categorias.csv` y `generos.csv` son apoyo; en el libro legacy `Categoria` y `Genero` son texto en `03_Productos!C:D`.

No existe `datos/variantes.csv` en el paquete limpio. El SKU vive en `Productos`, con `Talla`, `Color`, `PrecioCosto` y `PrecioVenta`, y con `IDCategoria`/`IDGenero` como llaves foráneas en el CSV. El libro legacy no incluye `Clave`: la combinación `NombreProducto|Talla|Color` identifica el SKU en los CSV. Las variantes aparecen solo en el modelo 3NF de referencia y en `datos_sucios/`, archivos que se dejan sucios a propósito como ejercicio de limpieza.

---

## 1. Alcance del negocio

**Caso:** tienda de ropa de un solo local, con ventas en mostrador.

**Operaciones que se modelan en el curso**

- Vender uno o varios productos en un ticket.
- Aplicar descuentos por tipo de cliente y por cantidad.
- Registrar la forma de pago.
- Analizar ventas por periodo, categoría, producto, vendedor, cliente y forma de pago.
- Calcular utilidad y margen con el costo del momento de la venta.

**Operaciones que se explican pero no se implementan**

- Devoluciones y cancelaciones.
- Inventario, compras y proveedores.
- Varias sucursales y turnos de caja.
- Facturación e impuestos reales.
- Usuarios y permisos.

La razón es de tiempo: el curso es de Excel, no de sistemas. El modelo lógico muestra hacia dónde crecería el sistema; el modelo analítico se queda con el núcleo de ventas.

---

## 2. Conceptos que el instructor debe dominar

| Concepto | Definición corta | Ejemplo en el proyecto |
|---|---|---|
| Entidad | Objeto del negocio que se quiere guardar | Producto, cliente, venta |
| Atributo | Dato de una entidad | Nombre del producto, precio |
| Llave primaria (PK) | Columna que identifica de forma única una fila | `IDProducto` |
| Llave foránea (FK) | Columna que apunta a la llave primaria de otra tabla | `Ventas[IDProducto]` |
| Relación | Vínculo entre dos entidades | Un cliente tiene muchas ventas |
| Cardinalidad | Cuántos registros se relacionan con cuántos | Uno a muchos (1:*), muchos a muchos (*:*) |
| Grano | Qué representa una fila de la tabla | Una línea de ticket |
| Normalización | Organizar los datos para evitar redundancia y anomalías | Separar categoría de producto |
| Esquema en estrella | Una tabla de hechos al centro y dimensiones alrededor | `Ventas` + `Productos`, `Clientes`, etc. |
| Medida | Cálculo que se agrega en el momento de la consulta | Total de ventas, tickets |
| Columna calculada | Cálculo fila por fila que se guarda en la tabla | Importe de una línea |

---

## 3. Modelo lógico normalizado (3NF)

### 3.1 Diagrama

```
                         Categorias
                             │ 1
                             │
                             │ *
   Marcas 1 ────────────  Productos
                             │ 1
                             │
                             │ *
   Tallas 1 ────────  VariantesProducto  ──────── 1 Colores
                             │ 1
                             │
                             │ *
                        DetalleVentas
                             │ *
                             │
                             │ 1
                          Ventas
                         │   │   │
             ┌───────────┘   │   └───────────┐
             │               │               │
             │ *             │ *             │ *
             │               │               │
        1 Clientes      1 Vendedores    1 MetodosPago
             │
             │ *
             │
        1 TiposCliente
```

Lectura: la venta es el encabezado del ticket; el detalle son las líneas. Cada línea apunta a una variante vendible. La variante apunta a un producto, una talla y un color. El producto apunta a una categoría y una marca. La venta apunta a un cliente, un vendedor y un método de pago. El cliente apunta a un tipo de cliente.

### 3.2 Entidades y atributos

#### Catálogos

**`Categorias`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDCategoria` | Texto | PK. En el entregable: `C01` a `C06` |
| `Categoria` | Texto | Playeras, Blusas, Pantalones, Vestidos, Abrigos, Accesorios |
| `Orden` | Entero | Para ordenar en reportes; solo en el modelo lógico |
| `Activo` | Texto | Sí/No; solo en el modelo lógico |

**`Generos`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDGenero` | Texto | PK. En el entregable: `G01` a `G05` |
| `Genero` | Texto | Dama, Caballero, Unisex, Niño, Niña |

**`Marcas`** (opcional, pero útil)

| Columna | Tipo | Regla |
|---|---|---|
| `IDMarca` | Texto | PK. Ejemplo `MAR01` |
| `NombreMarca` | Texto | Básica, Urbana, Elegante, Infantil |
| `Activo` | Texto | Sí/No |

**`Tallas`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDTalla` | Texto | PK. Ejemplo `TAL01` |
| `NombreTalla` | Texto | XS, S, M, L, XL, XXL, 28, 30, 32, 34, 36, 38, 2, 4, 6, 8, 10 |
| `TipoTalla` | Texto | Adulto, Niño |
| `Orden` | Entero | Para ordenar de chica a grande |
| `Activo` | Texto | Sí/No |

**`Colores`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDColor` | Texto | PK. Ejemplo `COL01` |
| `NombreColor` | Texto | Negro, Blanco, Azul, Rosa, Beige, Verde, Rojo |
| `CodigoHex` | Texto | Opcional, para formato |
| `Activo` | Texto | Sí/No |

**`Productos`** (el estilo, no la variante)

| Columna | Tipo | Regla |
|---|---|---|
| `IDProducto` | Texto | PK. Ejemplo `PRO001` |
| `NombreProducto` | Texto | "Playera básica cuello redondo" |
| `IDCategoria` | Texto | FK a `Categorias` |
| `IDGenero` | Texto | FK a `Generos` |
| `IDMarca` | Texto | FK a `Marcas` |
| `Genero` | Texto | Dama, Caballero, Niño, Niña, Unisex; calculado en el entregable |
| `Descripcion` | Texto | Opcional |
| `Activo` | Texto | Sí/No |

**`VariantesProducto`** (el SKU que se vende)

| Columna | Tipo | Regla |
|---|---|---|
| `IDVariante` | Texto | PK. Es el SKU. Ejemplo `P0001` |
| `IDProducto` | Texto | FK a `Productos` |
| `IDTalla` | Texto | FK a `Tallas` |
| `IDColor` | Texto | FK a `Colores` |
| `CodigoBarras` | Texto | Único, opcional |
| `PrecioCosto` | Moneda | Costo actual |
| `PrecioVenta` | Moneda | Precio actual de lista |
| `Activo` | Texto | Sí/No |

**`TiposCliente`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDTipoCliente` | Texto | PK. Ejemplo `TC01` |
| `NombreTipoCliente` | Texto | Público general, Frecuente, Mayoreo |
| `DescuentoBase` | Porcentaje | 0 %, 5 %, 10 % |
| `Activo` | Texto | Sí/No |

**`Clientes`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDCliente` | Texto | PK. `C000` = Público general |
| `Nombre` | Texto | |
| `ApellidoPaterno` | Texto | |
| `ApellidoMaterno` | Texto | |
| `Telefono` | Texto | |
| `Email` | Texto | Opcional |
| `IDTipoCliente` | Texto | FK a `TiposCliente` |
| `Genero` | Texto | Dama, Caballero, Otro, No especificado |
| `Municipio` | Texto | |
| `Estado` | Texto | |
| `FechaAlta` | Fecha | |
| `Activo` | Texto | Sí/No |

Nota de normalización: `Municipio` y `Estado` podrían ser catálogos (`Municipios`, `Estados`) para evitar redundancia. En el curso se dejan como texto con validación porque no se analizan a ese nivel; en un modelo más estricto se separan.

**`Vendedores`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDVendedor` | Texto | PK. Ejemplo `V01` |
| `NombreVendedor` | Texto | |
| `Turno` | Texto | Matutino, Vespertino, Mixto |
| `FechaIngreso` | Fecha | |
| `Activo` | Texto | Sí/No |

**`MetodosPago`**

| Columna | Tipo | Regla |
|---|---|---|
| `IDMetodoPago` | Texto | PK. Ejemplo `MP01` |
| `NombreMetodo` | Texto | Efectivo, Tarjeta, Transferencia |
| `Activo` | Texto | Sí/No |

#### Transacciones

**`Ventas`** (encabezado del ticket)

| Columna | Tipo | Regla |
|---|---|---|
| `IDVenta` | Entero | PK. Folio del ticket |
| `Fecha` | Fecha | Fecha de la venta |
| `Hora` | Hora | Hora de la venta |
| `IDCliente` | Texto | FK a `Clientes`; siempre existe |
| `IDVendedor` | Texto | FK a `Vendedores` |
| `IDMetodoPago` | Texto | FK a `MetodosPago` |
| `Subtotal` | Moneda | Suma de `Cantidad * PrecioUnitario` antes de descuentos |
| `DescuentoTotal` | Moneda | Suma de descuentos de las líneas |
| `Impuesto` | Moneda | 0 en el curso; se puede explicar |
| `Total` | Moneda | `Subtotal - DescuentoTotal + Impuesto` |
| `Estado` | Texto | Pagada, Cancelada, Devuelta |
| `Observaciones` | Texto | Opcional |

**`DetalleVentas`** (líneas del ticket)

| Columna | Tipo | Regla |
|---|---|---|
| `IDDetalleVenta` | Entero | PK. Identifica la línea |
| `IDVenta` | Entero | FK a `Ventas` |
| `IDVariante` | Texto | FK a `VariantesProducto` |
| `Cantidad` | Entero | Mayor que cero |
| `PrecioUnitario` | Moneda | Precio cobrado en ese momento (foto) |
| `DescuentoLinea` | Porcentaje | 0 a 1 |
| `Importe` | Moneda | `Cantidad * PrecioUnitario * (1 - DescuentoLinea)` |
| `CostoUnitario` | Moneda | Costo en ese momento (foto) |

### 3.3 Relaciones

| Lado uno | Lado muchos | Cardinalidad | Regla |
|---|---|---|---|
| `Categorias[IDCategoria]` | `Productos[IDCategoria]` | 1:* | Una categoría tiene muchos productos |
| `Marcas[IDMarca]` | `Productos[IDMarca]` | 1:* | Una marca tiene muchos productos |
| `Productos[IDProducto]` | `VariantesProducto[IDProducto]` | 1:* | Un producto tiene muchas variantes |
| `Tallas[IDTalla]` | `VariantesProducto[IDTalla]` | 1:* | Una talla tiene muchas variantes |
| `Colores[IDColor]` | `VariantesProducto[IDColor]` | 1:* | Un color tiene muchas variantes |
| `TiposCliente[IDTipoCliente]` | `Clientes[IDTipoCliente]` | 1:* | Un tipo tiene muchos clientes |
| `Clientes[IDCliente]` | `Ventas[IDCliente]` | 1:* | Un cliente tiene muchas ventas |
| `Vendedores[IDVendedor]` | `Ventas[IDVendedor]` | 1:* | Un vendedor tiene muchas ventas |
| `MetodosPago[IDMetodoPago]` | `Ventas[IDMetodoPago]` | 1:* | Un método tiene muchas ventas |
| `Ventas[IDVenta]` | `DetalleVentas[IDVenta]` | 1:* | Una venta tiene muchas líneas |
| `VariantesProducto[IDVariante]` | `DetalleVentas[IDVariante]` | 1:* | Una variante aparece en muchas líneas |

### 3.4 Normalización explicada con el caso

**Primera forma normal (1NF): cada celda es atómica y no hay grupos repetidos.**
Mal: una venta con columnas `Producto1`, `Producto2`, `Producto3`. Bien: una fila por línea en `DetalleVentas`.

**Segunda forma normal (2NF): cada atributo depende de la llave completa.**
En `DetalleVentas`, el nombre del producto no depende de la línea; depende de la variante. Por eso el nombre, la talla, el color y la categoría van a `VariantesProducto` y `Productos`, no al detalle.

**Tercera forma normal (3NF): no hay dependencias transitivas.**
La categoría depende del producto, no de la venta. El turno depende del vendedor, no de la venta. El tipo de cliente depende del cliente, no de la venta. Por eso se separan en dimensiones.

**Ejemplo para clase: la tabla plana.**

Imagina una sola hoja con:

| Folio | Fecha | Cliente | TipoCliente | Vendedor | Turno | Producto | Categoria | Talla | Color | Cantidad | Precio | Importe |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 1 | 2025-03-15 | María | Frecuente | Ana | Matutino | Playera básica | Playeras | M | Negro | 2 | 199 | 398 |
| 1 | 2025-03-15 | María | Frecuente | Ana | Matutino | Pantalón recto | Pantalones | 30 | Azul | 1 | 499 | 499 |
| 2 | 2025-03-15 | José | Mayoreo | Carlos | Vespertino | Playera básica | Playeras | M | Negro | 5 | 199 | 995 |

Preguntas para el grupo:

- ¿Qué pasa si Ana cambia de turno? Hay que actualizar muchas filas.
- ¿Qué pasa si se elimina la última venta de un producto? Se pierde el dato del producto.
- ¿Qué pasa si se quiere agregar un producto que todavía no se ha vendido? No hay dónde ponerlo.
- ¿Qué se repite en cada fila? Cliente, tipo, vendedor, turno, producto, categoría, talla, color.

Esas son las anomalías de actualización, borrado e inserción. La solución es separar catálogos de transacciones.

### 3.5 Redundancias deliberadas (no son errores)

- **`PrecioUnitario` y `CostoUnitario` en el detalle.** Se guardan como foto para que la venta histórica no cambie cuando cambie el catálogo.
- **`Subtotal`, `DescuentoTotal` y `Total` en `Ventas`.** En un sistema real se guardan para auditoría y para no recalcular el ticket. En el curso se pueden calcular, pero se explican como columnas de control.
- **`Importe` en `DetalleVentas`.** Es derivado, pero se guarda para que el análisis sea simple y para auditar lo que se cobró.

La diferencia entre redundancia controlada y redundancia problemática es: la controlada tiene una regla clara y una sola fuente de verdad; la problemática se puede editar en dos lugares y se desincroniza.

### 3.6 Módulos opcionales (para explicar hacia dónde crece)

**Devoluciones**

- `Devoluciones`: `IDDevolucion` (PK), `IDVenta` (FK), `Fecha`, `Motivo`, `Total`.
- `DetalleDevoluciones`: `IDDetalleDevolucion` (PK), `IDDevolucion` (FK), `IDVariante` (FK), `Cantidad`, `PrecioUnitario`, `Importe`, `CostoUnitario`.

**Inventario y compras**

- `Proveedores`: `IDProveedor` (PK), `NombreProveedor`, `Contacto`, `Telefono`, `Activo`.
- `Compras`: `IDCompra` (PK), `Fecha`, `IDProveedor` (FK), `Total`, `Estado`.
- `DetalleCompras`: `IDDetalleCompra` (PK), `IDCompra` (FK), `IDVariante` (FK), `Cantidad`, `CostoUnitario`, `Importe`.
- `MovimientosInventario`: `IDMovimiento` (PK), `Fecha`, `IDVariante` (FK), `TipoMovimiento` (Entrada, Salida, Ajuste), `Cantidad`, `CostoUnitario`, `Referencia`.
- `InventarioSnapshot` (opcional): `Fecha`, `IDVariante`, `Stock`, `CostoPromedio`.

La regla de normalización es: **el stock no se guarda en `Productos`**; se deriva de los movimientos. Si se guarda, se desincroniza. Para el curso se puede mostrar un snapshot mensual como simplificación.

**Caja y turnos**

Para operar un punto de venta real, conviene registrar la sesión de caja:

- `Sucursales` (opcional si hay un solo local): `IDSucursal` (PK), `NombreSucursal`, `Direccion`, `Activo`.
- `Cajas`: `IDCaja` (PK), `IDSucursal` (FK), `NombreCaja`, `Activo`.
- `SesionesCaja`: `IDSesionCaja` (PK), `IDCaja` (FK), `IDVendedor` (FK), `FechaApertura`, `FechaCierre`, `MontoInicial`, `MontoFinal`, `Estado`.
- `Ventas[IDSesionCaja]` (FK): permite saber qué ventas pertenecen a qué turno.

Sirve para cuadrar la caja, analizar turnos y separar responsabilidades. En el curso no se implementa; se menciona como extensión.

**Pagos divididos**

Si un ticket se paga con dos métodos, el método no va en `Ventas`; va en `PagosVenta`:

- `PagosVenta`: `IDPago` (PK), `IDVenta` (FK), `IDMetodoPago` (FK), `Monto`, `Referencia`.

En el curso se asume un solo método por ticket para no complicar el modelo. Se menciona como extensión.

---

## 4. Modelo analítico en estrella para Power Pivot

### 4.1 Grano de la tabla de hechos

**Una fila por línea de ticket.** Es el mismo grano que `DetalleVentas`, pero con los datos del encabezado repetidos en cada línea.

¿Por qué no una fila por ticket? Porque se perdería el detalle de producto, categoría y cantidad. ¿Por qué no dos tablas de hechos? Porque para un curso introductorio es más simple una sola tabla y las medidas de ticket se resuelven con `DISTINCTCOUNT`.

### 4.2 Tablas del modelo

**`Ventas` (hechos)**

| Columna | Tipo | PK/FK | Regla |
|---|---|---|---|
| `IDVenta` | Entero | Dimensión degenerada | Folio; se repite en cada línea |
| `Fecha` | Fecha | FK a `Calendario` | Fecha de la venta |
| `IDCliente` | Texto | FK a `Clientes` | `C000` siempre existe |
| `IDVendedor` | Texto | FK a `Vendedores` | |
| `IDMetodoPago` | Texto | FK a `MetodosPago` | |
| `IDProducto` | Texto | FK a `Productos` | SKU vendible |
| `Cantidad` | Entero | | Mayor que cero |
| `PrecioUnitario` | Moneda | | Foto del precio |
| `Descuento` | Porcentaje | | 0 a 0.15 |
| `Importe` | Moneda | | `Cantidad * PrecioUnitario * (1 - Descuento)` |
| `CostoUnitario` | Moneda | | Foto del costo |
| `NombreProducto` | Texto | Columna de apoyo | Copia del catálogo `Productos` |
| `Categoria` | Texto | Columna de apoyo | Copia del catálogo `Productos` |
| `NombreVendedor` | Texto | Columna de apoyo | Copia del catálogo `Vendedores` |
| `Mes` | Entero | Columna de apoyo | Mes numérico de la fecha |

Nota: `CostoTotal`, `Utilidad` y `Margen` se calculan como medidas, no como columnas. Así la tabla de hechos queda limpia y el modelo pesa menos.

`Hora` no forma parte del núcleo del curso. Si se quiere analizar por hora, se agrega después de `Fecha`, se agrega la columna en la caja y se ajustan las fórmulas de `A9:P13`.

**`Productos` (dimensión, una fila por SKU)**

| Columna | Tipo | PK/FK | Regla |
|---|---|---|---|
| `IDProducto` | Texto | PK | SKU. Ejemplo `P0001` |
| `NombreProducto` | Texto | | "Playera básica cuello redondo" |
| `IDCategoria` | Texto | FK | `C01` a `C06`, contra `Categorias` |
| `IDGenero` | Texto | FK | `G01` a `G05`, contra `Generos` |
| `Talla` | Texto | | XS, S, M, L, XL, XXL, 28, 30, 32, 34, 36, 38, 2, 4, 6, 8, 10 |
| `OrdenTalla` | Entero | | Para ordenar tallas |
| `Color` | Texto | | Negro, Blanco, Azul, Rosa, Beige, Verde, Rojo |
| `Marca` | Texto | | Básica, Urbana, Elegante, Infantil |
| `PrecioCosto` | Moneda | | Costo actual |
| `PrecioVenta` | Moneda | | Precio actual de lista |
| `Activo` | Texto | | Sí/No |
| `Categoria`, `Genero` | Texto | En CSV: FK; en libro legacy: columnas C y D | Valores canónicos de `categorias.csv` y `generos.csv` |
| `Clave` | Texto | Solo referencia histórica | `NombreProducto|Talla|Color`; no aparece en el entregable legacy |

En el modelo analítico, `Productos` está al nivel SKU. En el modelo lógico de referencia, esa tabla se llama `VariantesProducto`. Es la misma información con los atributos del producto, la talla, el color y la categoría juntos. En el paquete limpio no hay `datos/variantes.csv`: `Productos` trae `Talla`, `Color`, `PrecioCosto`, `PrecioVenta`, `IDCategoria` e `IDGenero`; el libro legacy escribe `Categoria` y `Genero` como texto y no incluye `Clave`.

**`Clientes` (dimensión)**

| Columna | Tipo | PK/FK | Regla |
|---|---|---|---|
| `IDCliente` | Texto | PK | `C000` = Público general |
| `NombreCompleto` | Texto | | `Nombre + Apellidos` |
| `TipoCliente` | Texto | | Público general, Frecuente, Mayoreo |
| `Genero` | Texto | | Dama, Caballero, Otro, No especificado |
| `Municipio` | Texto | | |
| `Estado` | Texto | | |
| `FechaAlta` | Fecha | | |
| `Activo` | Texto | | Sí/No |

**`Vendedores` (dimensión)**

| Columna | Tipo | PK/FK | Regla |
|---|---|---|---|
| `IDVendedor` | Texto | PK | `V01` |
| `NombreVendedor` | Texto | | |
| `Turno` | Texto | | Matutino, Vespertino, Mixto |
| `FechaIngreso` | Fecha | | |
| `Activo` | Texto | | Sí/No |

**`MetodosPago` (dimensión)**

| Columna | Tipo | PK/FK | Regla |
|---|---|---|---|
| `IDMetodoPago` | Texto | PK | `MP01` |
| `NombreMetodo` | Texto | | Efectivo, Tarjeta, Transferencia |
| `Activo` | Texto | | Sí/No |

**`Calendario` (dimensión)**

| Columna | Tipo | PK/FK | Regla |
|---|---|---|---|
| `Fecha` | Fecha | PK | Una fila por día del año |
| `Anio` | Entero | | `AÑO(Fecha)` |
| `Mes` | Entero | | 1 a 12 |
| `NombreMes` | Texto | | enero a diciembre |
| `Trimestre` | Texto | | `T1` a `T4` |
| `DiaSemana` | Entero | | 1 = lunes, 7 = domingo |
| `NombreDia` | Texto | | lunes a domingo |
| `Semana` | Entero | | Número de semana del año |
| `EsFinSemana` | Texto | | Sí/No |

`Mes` y `DiaSemana` son numéricos para ordenar `NombreMes` y `NombreDia` cronológicamente y no alfabéticamente. En Power Pivot se usa "Ordenar por columna".

### 4.3 Relaciones del modelo analítico

Todas son uno a muchos, con el filtro desde la dimensión hacia los hechos:

| Tabla de hechos (muchos) | Tabla de dimensión (uno) |
|---|---|
| `Ventas[Fecha]` | `Calendario[Fecha]` |
| `Ventas[IDCliente]` | `Clientes[IDCliente]` |
| `Ventas[IDVendedor]` | `Vendedores[IDVendedor]` |
| `Ventas[IDProducto]` | `Productos[IDProducto]` |
| `Ventas[IDMetodoPago]` | `MetodosPago[IDMetodoPago]` |

**Estado implementado:** `productos.csv` guarda `IDCategoria` e `IDGenero` como llaves foráneas; `categorias.csv` y `generos.csv` son archivos de apoyo. En el entregable, `03_Productos!C:D` guarda `Categoria` y `Genero` como texto, sin columna `Clave`. La relación encadenada en Power Pivot se menciona solo como extensión opcional.

### 4.4 Mapeo del modelo lógico al modelo analítico

| Modelo lógico | Modelo analítico | Transformación |
|---|---|---|
| `Productos` + `VariantesProducto` + `Categorias` + `Generos` + `Tallas` + `Colores` + `Marcas` | `Productos` | Se desnormaliza a una fila por SKU; `Categoria` y `Genero` quedan como texto en `03_Productos` |
| `Clientes` + `TiposCliente` | `Clientes` | `TipoCliente` queda como atributo |
| `Vendedores` | `Vendedores` | Directo |
| `MetodosPago` | `MetodosPago` | Directo |
| `Ventas` + `DetalleVentas` | `Ventas` | Se aplana el encabezado en cada línea |
| `Calendario` | `Calendario` | Directo |

### 4.5 Por qué se desnormaliza

- **Velocidad:** Power Pivot trabaja con columnas comprimidas; repetir atributos es barato.
- **Simplicidad:** una sola tabla de hechos y cinco dimensiones se entiende mejor que un modelo con encabezado, detalle y dimensiones de venta.
- **Consultas:** las tablas dinámicas necesitan arrastrar campos de distintas tablas; con la estrella es directo.
- **Medidas:** `DISTINCTCOUNT(Ventas[IDVenta])` resuelve los tickets sin necesidad de una tabla de encabezado.

Lo que no se debe hacer es desnormalizar en el modelo lógico o en la captura. La captura se hace en `Ventas` + `DetalleVentas`; la desnormalización es solo para el análisis.

---

## 5. Medidas DAX del proyecto

En Power Pivot, los nombres de funciones DAX suelen aparecer en inglés. Si tu versión los muestra en español, usa el equivalente.

| Medida | Fórmula | Para qué |
|---|---|---|
| `Total Ventas` | `=SUM(Ventas[Importe])` | Ingreso total |
| `Unidades` | `=SUM(Ventas[Cantidad])` | Piezas vendidas |
| `Tickets` | `=DISTINCTCOUNT(Ventas[IDVenta])` | Número de tickets |
| `Ticket Promedio` | `=DIVIDE([Total Ventas],[Tickets])` | Gasto promedio por ticket |
| `Costo Total` | `=SUMX(Ventas,Ventas[Cantidad]*Ventas[CostoUnitario])` | Costo histórico |
| `Utilidad` | `=[Total Ventas]-[Costo Total]` | Utilidad bruta |
| `Margen %` | `=DIVIDE([Utilidad],[Total Ventas])` | Rentabilidad |
| `Lineas` | `=COUNTROWS(FILTER(Ventas,LEN(TRIM(Ventas[IDProducto]))>0))` | Líneas vendidas, sin contar filas vacías |
| `Clientes Activos` | `=DISTINCTCOUNT(Ventas[IDCliente])` | Clientes que compraron |
| `Descuento Otorgado` | `=SUMX(Ventas,Ventas[Cantidad]*Ventas[PrecioUnitario]*Ventas[Descuento])` | Cuánto se dejó de ingresar |
| `Precio Promedio` | `=DIVIDE([Total Ventas],[Unidades])` | Precio efectivo por pieza |

Opcionales, solo si el grupo va bien y el calendario está marcado como tabla de fechas:

| Medida | Fórmula | Para qué |
|---|---|---|
| `Ventas Mes Anterior` | `=CALCULATE([Total Ventas],DATEADD(Calendario[Fecha],-1,MONTH))` | Comparar contra el mes anterior |
| `Ventas YTD` | `=TOTALYTD([Total Ventas],Calendario[Fecha])` | Acumulado del año |
| `Participacion %` | `=DIVIDE([Total Ventas],CALCULATE([Total Ventas],ALLSELECTED(Productos)))` | Participación de cada producto o categoría |

**Errores típicos con las medidas**

- Usar `COUNT(Ventas[IDVenta])` en lugar de `DISTINCTCOUNT`: cuenta líneas, no tickets.
- Usar `SUM(Ventas[Cantidad])` para tickets: suma piezas, no tickets.
- Calcular la utilidad con `RELATED(Productos[PrecioCosto])`: usa el costo actual, no el histórico. Por eso el costo se guarda en la venta.
- Dividir sin `DIVIDE`: aparece `#¡DIV/0!` cuando no hay tickets.

---

## 6. Reglas de integridad y calidad

### 6.1 Reglas del modelo

1. Toda llave primaria es única y no está vacía.
2. Toda llave foránea existe en su dimensión.
3. Las llaves son del mismo tipo en los dos lados de la relación.
4. Las llaves de las dimensiones son texto con prefijo y sin espacios: `C000`, `P0001`, `V01`, `MP01`, `C01`, `G01`, `TAL01`, `COL01`, `MAR01`, `TC01`. `IDVenta` es entero porque es un folio numérico.
5. Las fechas son fechas, no texto.
6. Los porcentajes son decimales con formato de porcentaje.
7. Las cantidades son enteras y mayores que cero.
8. El precio de venta es mayor o igual al costo.
9. El descuento está entre 0 y 1.
10. Toda venta tiene cliente, vendedor y método de pago.
11. `C000` existe siempre y se llama exactamente "Público general".
12. El calendario cubre todas las fechas de venta.

### 6.2 Reglas de nombres

- Tablas en plural: `Ventas`, `Productos`, `Clientes`, `Vendedores`, `MetodosPago`, `Categorias`, `Generos`, `Tallas`, `Colores`, `Marcas`, `TiposCliente`, `Calendario`.
- Columnas en PascalCase, sin espacios, sin acentos y sin paréntesis: `IDProducto`, `NombreProducto`, `PrecioVenta`, `FechaIngreso`.
- Nada de `Nombre(s)`, `Precio Costo`, `Total Venta`, `Fechalngreso`.
- Las llaves llevan el nombre de la entidad: `IDCliente`, `IDProducto`, `IDVendedor`.
- Las llaves foráneas se llaman igual que la llave primaria a la que apuntan.

### 6.3 Reglas de datos

- Sin espacios al inicio o al final de los textos.
- Sin valores duplicados en catálogos.
- Sin valores inconsistentes: "Hombre", "hombre" y "HOMBRE" no pueden convivir.
- Sin filas huérfanas.
- Sin ventas sin detalle.
- Sin líneas con producto inexistente.
- Sin fechas fuera del calendario.

El control de calidad detallado está en [`02_datos_y_archivos.md`](02_datos_y_archivos.md).

---

## 7. Cómo explicar el modelo en clase

### 7.1 Guion corto (15 minutos)

1. Muestra la tabla plana con todo repetido.
2. Pregunta qué se repite y qué pasaría si cambia un dato.
3. Introduce las palabras entidad, atributo, llave primaria y llave foránea.
4. Separa en el pizarrón: catálogos a la izquierda, transacciones a la derecha.
5. Dibuja la estrella: hechos al centro, dimensiones alrededor.
6. Explica que el modelo normalizado es para operar y la estrella es para analizar.
7. Cierra con la frase: "No repetimos datos para guardarlos; los repetimos para analizarlos rápido".

### 7.2 Preguntas para guiar la discusión

- ¿Un producto puede tener varias tallas y colores? Entonces, ¿qué es el producto y qué es la variante?
- ¿La categoría depende del producto o de la venta?
- ¿El turno depende del vendedor o de la venta?
- ¿Qué pasa si cambia el precio del producto? ¿Debe cambiar la venta de ayer?
- ¿Qué pasa si un cliente no está registrado? ¿Qué cliente usamos?
- ¿Por qué no guardamos el stock en la tabla de productos?
- ¿Por qué la tabla de hechos repite el cliente, el vendedor y la fecha en cada línea?

### 7.3 Errores que conviene anticipar

- Confundir producto con variante.
- Confundir categoría con género.
- Poner el total del ticket en la tabla de detalle.
- Poner el nombre del producto en la tabla de hechos.
- Usar texto libre en lugar de catálogos.
- Mezclar llaves numéricas y de texto.
- Creer que la estrella es "menos normalizada" y por eso está mal.
- Creer que la tabla de hechos debe tener una fila por ticket.

La respuesta corta para todas: el modelo analítico es una foto para analizar, no la base de captura. La base de captura es el modelo normalizado.
