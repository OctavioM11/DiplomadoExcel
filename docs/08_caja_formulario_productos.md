---
title: "Caja sin macros: catálogos maestros y lista en cascada"
---

# **Objetivo**

Configurar `10_Caja` para que el cajero elija los datos en una secuencia de listas desplegables: **categoría → género → producto → talla → color**. La captura ocurre en `R4:W8`; las cinco líneas de `A9:P13` se calculan solas con fórmulas. No hay botones ni VBA.

El archivo de trabajo es `Tienda de ropa (en desarrollo).xlsx`, generado con `tools\build_tienda.py`. No se genera `Tienda de ropa (con formulario).xlsm` ni se usa `tools\build_caja_xlsm.py`: ese diseño quedó retirado porque dependía de macros y de una hoja auxiliar difícil de explicar en clase.

Trabajarás con **Excel en español (México)**. Los argumentos de las fórmulas se separan con coma y no se escribe punto y coma dentro de una fórmula.

# **Compatibilidad**

La caja no usa `UNICOS`, `FILTRAR` ni otras funciones dinámicas de Microsoft 365. Las listas dependientes se resuelven con nombres definidos y `INDIRECTO`, disponibles en versiones anteriores. Tampoco usa `OFFSET`: las listas apuntan a rangos fijos y claros dentro de `02_Parametros`.

La tabla maestra es `Categorias`, no un resultado calculado desde `Productos`. `Generos` también es maestra. `Productos` guarda `IDCategoria` e `IDGenero` como llaves foráneas; las columnas `Categoria`, `Genero` y `Clave` son cálculos de apoyo para lectura y búsqueda. Así, al dar de alta un producto nuevo se elige una categoría existente y no se escribe texto libre.

# **Tablas maestras**

En la hoja oculta `02_Parametros` están:

| Tabla | Columnas | Uso |
|---|---|---|
| `Categorias` | `IDCategoria`, `Categoria` | Maestra de categorías; origen de `ListaCategorias`. |
| `Generos` | `IDGenero`, `Genero` | Maestra de géneros. |
| `DescuentosTipoCliente` | `TipoCliente`, `Descuento` | 0 %, 5 % y 10 %. |

`03_Productos` conserva la tabla `Productos` con 80 SKU y estas columnas relevantes:

| Columna | Contenido |
|---|---|
| `IDProducto` | `P0001` a `P0080`. |
| `NombreProducto` | Nombre del estilo. |
| `IDCategoria` | FK a `Categorias`. |
| `IDGenero` | FK a `Generos`. |
| `Talla`, `Color` | Variante del SKU. |
| `Categoria`, `Genero` | `BUSCARV` de apoyo para los alumnos. |
| `Clave` | `NombreProducto|Talla|Color`, usada para encontrar el SKU exacto. |

# **Formulario visible**

El formulario está a la derecha de `10_Caja`, en `R2:Y8`:

| Celda | Dato | Origen |
|---|---|---|
| `R4:R8` | Categoría | `ListaCategorias`. |
| `S4:S8` | Género | `Gen_Playeras`, `Gen_Blusas`, etc., según la categoría. |
| `T4:T8` | Producto | `Prod_Categoria_Genero`, según categoría y género. |
| `U4:U8` | Talla | `Talla_NombreProducto`, según el producto. |
| `V4:V8` | Color | `Color_NombreProducto_Talla`, según producto y talla. |
| `W4:W8` | Cantidad | Entero de 1 a 10. |
| `X4:X8` | `IDProducto` | `INDICE` + `COINCIDIR` sobre la columna `Clave`. |
| `Y4:Y8` | Importe | `Cantidad × PrecioUnitario × (1 − Descuento)`. |

Las listas dependientes usan nombres definidos directos. No hay una hoja `16_Formulario` ni fórmulas `OFFSET`.

# **Uso paso a paso**

1. Abre `Tienda de ropa (en desarrollo).xlsx`. No pide habilitar macros.
2. Confirma que `B4`, `B5`, `D5` y `B6` tengan vendedor, cliente, tipo de cliente y método de pago.
3. En `R4` elige una categoría, por ejemplo `Playeras`.
4. En `S4` elige un género, por ejemplo `Unisex`.
5. En `T4` elige el producto `Playera básica cuello redondo`.
6. En `U4` elige `S` y en `V4` elige `Negro`.
7. Escribe la cantidad en `W4`.
8. Revisa `X4` e `Y4`: el resultado esperado es `P0001` y `199` para `Público general`.
9. Repite en `R5:W8` para capturar hasta cinco líneas.
10. Las filas `9:13` de `A:P` se llenan solas. Para pasarlas a `08_Ventas`, selecciona `A9:P13`, copia y pega con **Pegado especial → Valores** al final de la tabla `Ventas`.

**No escribas en `E9:P13` a mano.** Esa tabla es un reflejo calculado de la captura. Si cambias categoría o género después de elegir producto, revisa que producto, talla y color sigan siendo válidos; la caja no puede limpiar celdas sin VBA.

# **Prueba rápida**

| Revisión | Resultado esperado |
|---|---|
| `R4` | `Playeras` |
| `S4` | `Unisex` |
| `T4` | `Playera básica cuello redondo` |
| `U4` | `S` |
| `V4` | `Negro` |
| `W4` | `1` |
| `X4` | `P0001` |
| `Y4` | `199` |
| `E9` | `P0001` |
| `N9` | `Playera básica cuello redondo` |

# **Checklist final**

| Revisión | Resultado esperado |
|---|---|
| Macros | Cero; el libro es `.xlsx` y no contiene VBA. |
| Listas | Categoría, género, producto, talla y color dependientes. |
| Catálogos | `Categorias` y `Generos` existen como tablas maestras. |
| Captura | Solo `R4:W8`; la tabla `A9:P13` se calcula sola. |
| Producto repetido | La `Clave` distingue talla y color. |
| Filas | Máximo cinco líneas por ticket. |
| Nombres definidos | Rangos directos; no hay `OFFSET` ni listas vacías. |
