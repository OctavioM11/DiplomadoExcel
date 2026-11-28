---
title: "Caja: entregable legacy y prototipo con formulario"
---

# **Objetivo**

Explicar los dos estados que conviven hoy:

1. **Entregable versionado:** `Tienda de ropa (en desarrollo).xlsx`, generado por `tools\build_tienda.py`, con la caja legacy basada en `IDProducto`.
2. **Prototipo:** `Nueva carpeta\Tienda de ropa (en desarrollo) legacy.xlsm`, donde el cajero elige por categoría, género, producto, talla, color, marca y precio. No está versionado ni es el entregable final.

Trabajarás con **Excel en español (México)**. Los argumentos de las fórmulas se separan con coma.

---

# **1. Entregable versionado: caja legacy**

El archivo es `.xlsx`. No contiene `vbaProject.bin`, aunque la hoja conserva formas VML con textos de botones que apuntan a macros. Las macros fuente están en `tools\modPOS.bas` y para usarlas hay que convertir/importar en un `.xlsm`.

## Mapa de `10_Caja`

| Celda | Contenido | Origen |
|---|---|---|
| `B2` / `B3` | Folio / Fecha | Fórmulas sobre `Ventas` |
| `B4` / `C4` | Vendedor / `IDVendedor` | `ListaVendedoresNombres` + `INDICE` + `COINCIDIR` |
| `B5` / `C5` | Cliente / `IDCliente` | `ListaClientesNombres` + `INDICE` + `COINCIDIR` |
| `B6` / `C6` | Método de pago / `IDMetodoPago` | `ListaMetodosNombres` + `INDICE` + `COINCIDIR` |
| `D5` | Tipo de cliente | `INDICE` + `COINCIDIR` sobre `04_Clientes` |
| `E9:E13` | `IDProducto` | `ListaProductosIDs` |
| `F9:F13` | Cantidad | Entero de 0 a 10 |
| `A9:P13` | Líneas del ticket | Cálculo con `BUSCARV` |
| `I15`, `L15`, `N15` | Importe, costo y utilidad totales | `SUMA` de `I9:I13`, `L9:L13` y `M9:M13` |
| `A18:P18` | Instrucción de uso | Texto fijo |

Solo hay cuatro nombres definidos:

- `ListaClientesNombres`
- `ListaMetodosNombres`
- `ListaProductosIDs`
- `ListaVendedoresNombres`

`03_Productos` tiene 80 SKU y columnas `A:K`: `IDProducto`, `NombreProducto`, `Categoria`, `Genero`, `Talla`, `OrdenTalla`, `Color`, `Marca`, `PrecioCosto`, `PrecioVenta` y `Activo`. Categoría y género son texto, no IDs. `OrdenTalla` es solo un orden numérico para ordenar tallas.

## Prueba rápida

| Revisión | Resultado esperado |
|---|---|
| `B4`, `B5`, `B6` | Laura Gómez / Público general / Efectivo |
| `D5` | Público general |
| `E9` | `P0001` |
| `F9` | `1` |
| `I9` | `199` |
| `N9` | Playera básica cuello redondo |
| `I15` | Total de las cinco líneas |
| Nombres definidos | Cuatro |

## Uso

1. Abre `Tienda de ropa (en desarrollo).xlsx`.
2. Elige vendedor, cliente y método de pago en `B4:B6`.
3. Elige productos en `E9:E13` y cantidades en `F9:F13`.
4. En un `.xlsm` con `tools\modPOS.bas`, usa `NuevoTicket` y `CobrarTicket`. En el `.xlsx` sin VBA, copia `A9:P13` con Pegado especial → Valores a `08_Ventas`.
5. Actualiza el dashboard con `ActualizarTablero` o con Datos → Actualizar todo.

Limitación: hay cinco líneas fijas. Para más productos se necesita VBA o ampliar el bloque y ajustar el macro.

---

# **2. Prototipo con formulario**

El prototipo está en `Nueva carpeta\Tienda de ropa (en desarrollo) legacy.xlsm`. Es un avance para mejorar la UX: el cajero no teclea ni busca el `IDProducto`.

## Mapa del formulario

| Celda | Dato | Origen |
|---|---|---|
| `H4` | Categoría | Nombre definido `listaCategorias = Productos[Categoria]` |
| `H5` | Género | Derrame de `UNIQUE(FILTER(Productos[Genero], ...))` en `R4` |
| `H6` | Producto | Derrame filtrado por categoría y género en `S4` |
| `H7` | Talla | Derrame filtrado en `T4` |
| `J4` | Color | Derrame filtrado en `U4` |
| `J5` | Marca | Derrame filtrado en `V4` |
| `J6` | Precio | `=$W$4`, primer precio del derrame filtrado |
| `J7` | Cantidad | Entrada manual; hoy no tiene etiqueta visible |

El bloque de líneas bajó a `A11:P16` y vive en la tabla `datosCaja`. La columna `E` resuelve el ID con `INDICE` + `COINCIDIR` sobre `datosCaja[[#This Row],[Producto]]`. Las validaciones de cantidad están en `F16:F18`, fuera de la tabla.

El botón **Agregar Producto** llama a `agregarProducto`, grabado en `Module1` del `.xlsm`.

## Estado de la revisión

Lo que ya funciona:

- Selección en cascada sin escribir IDs.
- Precio, nombre, talla y color se copian a la línea.
- El botón está enlazado a la macro grabada.

Pendientes antes de adoptarlo:

- Importar también `tools\modPOS.bas`: los botones `NuevoTicket`, `CobrarTicket` y `ActualizarTablero` están referenciados, pero ese módulo no existe dentro del `.xlsm`.
- Cambiar `Rows("12:12").Insert` por `ListRows.Add` sobre `datosCaja` para que la tabla, las validaciones y los totales crezcan juntos.
- Corregir totales: hoy `I20=SUMA(I16:I18)` excluye las filas `12:15`. Conviene `=SUMA(datosCaja[Importe])`, `=SUMA(datosCaja[CostoTotal])` y `=SUMA(datosCaja[Utilidad])`.
- Etiquetar `I7` como `Cantidad:` y mover la validación a `datosCaja[Cantidad]`.
- Resolver el ID con `NombreProducto|Talla|Color`; `NombreProducto` solo puede repetirse con distintas tallas, colores o precios.
- Cambiar `listaCategorias` a una lista sin duplicados, por ejemplo `UNICOS(Productos[Categoria])`.
- Evitar `Select`/`Activate` en la macro y fijar `Application.ScreenUpdating = False`.

## Compatibilidad

El prototipo depende de `UNICOS`, `FILTRAR` y `ANCHORARRAY` (fórmulas guardadas como `_xlfn.*`). Requiere Microsoft 365 o Excel 2021. En versiones anteriores mostrará `#NOMBRE?`. El entregable `.xlsx` no tiene esta dependencia.

---

# **3. Regla para el curso**

Usar el entregable `.xlsx` para la clase compatible y repetible. Mostrar el prototipo solo como extensión opcional de Microsoft 365/VBA, y no mezclarlo con las instrucciones del libro versionado hasta que los pendientes anteriores estén resueltos.
