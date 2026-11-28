---
title: "Práctica 0.2: Catálogo relámpago"
---

# **Objetivo**

Configurar y probar los catálogos cerrados de `Tienda de ropa (en desarrollo).xlsx` para que en la caja nadie capture datos escritos a mano. Al terminar, el encabezado solo aceptará vendedores, clientes y métodos de pago existentes, y la captura de producto seguirá la secuencia categoría → género → producto → talla → color.

Para esta práctica necesitas **Excel en español (México)**. Los argumentos de las fórmulas se separan con coma, por ejemplo `=SI(A2>10,1,0)`.

# **Archivos y hojas de la práctica**

Trabajas en el libro entregable, generado con `tools\build_tienda.py`:

- `02_Parametros`: contiene `Categorias`, `Generos`, `DescuentosTipoCliente`, `ListaCategorias`, `ListaGeneros` y los nombres definidos `Gen_*`, `Prod_*`, `Talla_*` y `Color_*`.
- `03_Productos`: contiene los 80 SKU, con `IDCategoria`, `IDGenero`, `Categoria`, `Genero` y `Clave`.
- `10_Caja`: contiene el encabezado en `B4:C6`, la captura en `R4:W8`, los ID calculados en `X4:X8` y las líneas del ticket en `A9:P13`.

# **Por qué usar listas y no captura libre**

Si el cajero escribe el nombre del vendedor, aparecen variantes como "Juan", "JUAN" o " juan ". Para Excel son tres valores distintos y las búsquedas empiezan a fallar. Si elige de una lista, el dato nace igual siempre.

| Situación | Con captura libre | Con catálogo y lista |
|---|---|---|
| Nombre del vendedor | "Juan", "JUAN", " juan " | Una sola opción: Juan |
| Búsqueda posterior | Puede fallar | Siempre encuentra |
| Producto inválido | Se guarda sin aviso | La cascada no lo ofrece |
| Catálogo nuevo | Hay que corregir a mano | Aparece solo en la lista |

**Criterio de la práctica:** los campos de catálogo se eligen de una lista; el ID de producto se calcula, no se escribe.

# **Herramientas que vas a usar**

| Herramienta | Qué hace | Ejemplo |
|---|---|---|
| Tabla de Excel | Convierte el catálogo en un rango que crece solo | `Ctrl + T` sobre el catálogo |
| Validación de datos | Crea la lista desplegable y bloquea valores fuera del catálogo | Origen: `=ListaCategorias` |
| Nombre definido | Permite que `INDIRECTO` resuelva la lista dependiente | `Gen_Vestidos` |
| `INDIRECTO` | Convierte el texto de la selección en un rango | `=INDIRECTO("Gen_"&$R4)` |
| `SUSTITUIR` | Normaliza espacios y la `ñ` en los nombres definidos | `SUSTITUIR($R4,"ñ","n")` |
| `INDICE` + `COINCIDIR` | Devuelve el `IDProducto` a partir de la clave calculada | `=INDICE('03_Productos'!$A$2:$A$81,COINCIDIR(...))` |

# **Ejercicio: Catálogo relámpago**

**Paso 1. Revisar las maestras.** Abre `02_Parametros` y confirma que `Categorias` ocupa `A17:B23` y `Generos` `D17:E22`. Cada categoría y género tiene un ID propio; no se derivan desde `03_Productos`.

**Paso 2. Probar el encabezado.** En `10_Caja`, abre los desplegables de `B4`, `B5` y `B6`. Deben mostrar Vendedores, Clientes y Métodos de pago. Intenta escribir un vendedor que no exista: Excel debe bloquearlo.

**Paso 3. Probar la cascada.** En `R4`, elige `Vestidos`. En `S4`, elige `Niña`. En `T4`, elige `Vestido infantil`. En `U4`, elige `4`. En `V4`, elige `Rosa`. Cada lista debe contener solo opciones válidas para la selección anterior.

**Paso 4. Verificar el ID calculado.** Mira `X4`. Debe mostrar `P0077`. La fórmula busca la concatenación `Vestido infantil|4|Rosa` en `03_Productos!$N$2:$N$81` y devuelve el `IDProducto` correspondiente.

**Paso 5. Repetir en dos líneas.** Captura una segunda línea en `R5:W5`. Confirma que `X5` muestra un ID válido y que `A9:P13` refleja ambas líneas con precio, descuento, importe, costo y utilidad.

**Paso 6. Probar el límite.** Cambia `R4` a `Playeras` sin borrar `S4:V4`. Observa que las celdas dependientes no se limpian solas: este libro no usa VBA. Corrige manualmente la selección antes de copiar el ticket.

**Resultado esperado:**

| Celda o rango | Qué debe pasar |
|---|---|
| `B4` Vendedor | Solo permite nombres de `Vendedores` |
| `B5` Cliente | Solo permite nombres de `Clientes` |
| `B6` Método de pago | Solo permite nombres de `MetodosPago` |
| `R4:R8` Categoría | Solo permite categorías de `ListaCategorias` |
| `S4:S8` Género | Solo permite géneros de esa categoría |
| `T4:T8` Producto | Solo permite productos de esa categoría y género |
| `U4:U8` Talla | Solo permite tallas de ese producto |
| `V4:V8` Color | Solo permite colores de esa talla |
| `X4:X8` ID | Muestra el `IDProducto` calculado |
| `A9:P13` Líneas | Se actualizan solas con la captura |

# **Errores comunes**

| Síntoma | Causa probable | Solución |
|---|---|---|
| El desplegable de categoría muestra celdas vacías | El rango `ListaCategorias` no coincide con la tabla | Revisar `02_Parametros!$B$18:$B$23` |
| El desplegable de género sale en blanco | El nombre `Gen_*` no existe o no coincide con la categoría | Revisar los nombres definidos en `02_Parametros` |
| Falla una categoría con `ñ` | El nombre definido se construyó sin normalizar la `ñ` | Confirmar que la fórmula usa `SUSTITUIR(...,"ñ","n")` |
| `X4` muestra cadena vacía | La combinación producto, talla y color no existe | Elegir una combinación válida en `T4:V4` |
| `A9:P13` no se actualiza | La captura está fuera de `R4:W8` | Capturar solo en las cinco filas preparadas |

# **Consejos**

1. No edites los nombres definidos `Gen_*`, `Prod_*`, `Talla_*` ni `Color_*`; las validaciones dependen de ellos.
2. Usa las listas en orden. Cambiar una selección anterior no limpia las siguientes.
3. Si una lista no aparece, revisa primero el nombre definido y después la celda de la cascada.
4. El separador de fórmulas en este paquete es coma; no escribas puntos y comas.
5. Este libro no contiene macros ni botones. Para registrar ventas, copia `A9:P13` como valores a `08_Ventas` y ejecuta Datos → Actualizar todo.

# **Resumen: qué herramienta para qué problema**

| Problema | Herramienta | Ejemplo |
|---|---|---|
| Elegir solo valores del catálogo | Validación de datos | `=ListaCategorias` |
| Que la lista dependa de otra celda | Nombre definido + `INDIRECTO` | `=INDIRECTO("Gen_"&$R4)` |
| Normalizar texto para el nombre | `SUSTITUIR` | `SUSTITUIR($S4,"ñ","n")` |
| Obtener el ID del SKU | `INDICE` + `COINCIDIR` | Clave `Producto|Talla|Color` |
| Calcular las líneas del ticket | Fórmulas en `A9:P13` | `BUSCARV` sobre `03_Productos` |

# **Reto extra**

Captura una línea con `Blusas / Dama / Blusa manga larga / M / Rosa`. Anota el ID que devuelve `X5`, verifica el precio en `G10` y explica por qué el descuento depende del tipo de cliente y no de la cantidad.

# **Entregable**

Guarda el libro como `Apellido_Nombre_Bloque00.xlsx` y entrega una captura con:

- Los seis desplegables del encabezado funcionando.
- La cascada completa de `R4:W8` probada en dos líneas.
- `X4:X5` con IDs válidos.
- `A9:P13` con precio, descuento, importe, costo y utilidad.

**Listo cuando:** puedes explicar cómo un cambio en `R4` afecta `S4:X4` y por qué ninguna parte depende de macros.
