---
title: "Práctica 0.2: Catálogo relámpago"
---

# **Objetivo**

Configurar y probar los catálogos cerrados de `Tienda de ropa (en desarrollo).xlsx` para que en la caja nadie capture datos escritos a mano. Al terminar, el encabezado solo aceptará vendedores, clientes y métodos de pago existentes, y el producto se elegirá por `IDProducto` desde una lista.

Para esta práctica necesitas **Excel en español (México)**. Los argumentos de las fórmulas se separan con coma, por ejemplo `=SI(A2>10,1,0)`.

# **Archivos y hojas de la práctica**

Trabajas en el libro entregable, generado con `tools\build_tienda.py`:

- `02_Parametros`: hoja oculta con los descuentos en `A11:B14` y los cuatro nombres definidos `ListaVendedoresNombres`, `ListaClientesNombres`, `ListaMetodosNombres` y `ListaProductosIDs`.
- `03_Productos`: 80 SKU en columnas `A:K`, con `Categoria` y `Genero` como texto y `OrdenTalla` para ordenar tallas. No hay columna `Clave`.
- `10_Caja`: encabezado en `B4:C6` y `D5`, selección de producto en `E9:E13`, cantidades en `F9:F13` y líneas del ticket en `A9:P13`.

El prototipo con cascada `UNICOS`/`FILTRAR` vive en `Nueva carpeta\Tienda de ropa (en desarrollo) legacy.xlsm` y no forma parte de esta práctica.

# **Por qué usar listas y no captura libre**

Si el cajero escribe el nombre del vendedor, aparecen variantes como "Juan", "JUAN" o " juan ". Para Excel son tres valores distintos y las búsquedas empiezan a fallar. Si elige de una lista, el dato nace igual siempre.

| Situación | Con captura libre | Con catálogo y lista |
|---|---|---|
| Nombre del vendedor | "Juan", "JUAN", " juan " | Una sola opción: Juan |
| Búsqueda posterior | Puede fallar | Siempre encuentra |
| Producto inválido | Se guarda sin aviso | La lista solo ofrece IDs existentes |
| Catálogo nuevo | Hay que corregir a mano | Aparece solo en la lista |

**Criterio de la práctica:** los campos de catálogo se eligen de una lista; el ID de producto se elige, no se escribe.

# **Herramientas que vas a usar**

| Herramienta | Qué hace | Ejemplo |
|---|---|---|
| Tabla de Excel | Convierte el catálogo en un rango que crece solo | `Ctrl + T` sobre `Productos` |
| Validación de datos | Crea la lista desplegable y bloquea valores fuera del catálogo | Origen: `=ListaProductosIDs` |
| Nombre definido | Apunta a la columna de IDs del catálogo | `ListaProductosIDs` |
| `BUSCARV` | Trae precio, nombre, talla y color desde `03_Productos` | `=BUSCARV(E9,'03_Productos'!$A$2:$K$81,10,FALSO)` |
| `INDICE` + `COINCIDIR` | Devuelve el ID en el encabezado | `C4`, `C5` y `C6` |

# **Ejercicio: Catálogo relámpago**

**Paso 1. Revisar el apoyo.** Muestra `02_Parametros` y confirma que los descuentos están en `A11:B14`. Vuelve a ocultarla.

**Paso 2. Probar el encabezado.** En `10_Caja`, abre los desplegables de `B4`, `B5` y `B6`. Deben mostrar Vendedores, Clientes y Métodos de pago. Intenta escribir un vendedor que no exista: Excel debe bloquearlo.

**Paso 3. Verificar los IDs del encabezado.** Revisa que `C4`, `C5` y `C6` muestren los IDs y que `D5` muestre el tipo de cliente. De ahí sale el descuento de todas las líneas.

**Paso 4. Elegir producto.** En `E9`, elige `P0001` desde `ListaProductosIDs`. Escribe `1` en `F9`.

**Paso 5. Verificar la línea calculada.** Confirma que `G9` muestra `199`, `N9` muestra `Playera básica cuello redondo` y que `H9`, `I9`, `K9`, `L9` y `M9` se calculan solos.

**Paso 6. Repetir en dos líneas.** Captura una segunda línea con `P0017` y cantidad `1`. Revisa `A9:P13` con precio, descuento, importe, costo y utilidad. Después borra ambas cantidades y comprueba que la línea queda en blanco.

**Paso 7. Probar el límite.** La caja tiene solo cinco líneas fijas. No hay botón que escriba en `08_Ventas`; copia `A9:P13` como valores y ejecuta Datos → Actualizar todo.

**Resultado esperado:**

| Celda o rango | Qué debe pasar |
|---|---|
| `B4` Vendedor | Solo permite nombres de `Vendedores` |
| `B5` Cliente | Solo permite nombres de `Clientes` |
| `B6` Método de pago | Solo permite nombres de `MetodosPago` |
| `C4:C6`, `D5` | Muestran IDs y tipo de cliente |
| `E9:E13` Producto | Solo permite IDs de `ListaProductosIDs` |
| `F9:F13` Cantidad | Solo permite enteros de 0 a 10 |
| `A9:P13` Líneas | Se actualizan solas con la selección |

# **Errores comunes**

| Síntoma | Causa probable | Solución |
|---|---|---|
| El desplegable de producto sale vacío | Falta `ListaProductosIDs` o cambió el rango | Revisar los cuatro nombres definidos y `03_Productos!$A$2:$A$81` |
| `G9` muestra `#N/A` | El ID elegido ya no existe en `03_Productos` | Elegir un ID de la lista |
| El descuento no cambia | El cliente en `B5` no es el esperado | Revisar `D5` y la tabla de descuentos |
| `A9:P13` no se actualiza | La captura está fuera de `E9:F13` | Capturar solo en las cinco filas preparadas |
| La lista de vendedores no aparece | Falta `ListaVendedoresNombres` | Revisar los cuatro nombres definidos |

# **Consejos**

1. No edites los nombres definidos; las validaciones dependen de ellos.
2. Usa `IDProducto`, no el nombre: hay estilos repetidos con distinta talla y color.
3. Si una lista no aparece, revisa primero el nombre definido y después la celda.
4. El separador de fórmulas en este paquete es coma; no escribas puntos y comas.
5. Este libro no contiene macros ni VBA; los botones que aparecen son legacy y no ejecutan código en el entregable.

# **Resumen: qué herramienta para qué problema**

| Problema | Herramienta | Ejemplo |
|---|---|---|
| Elegir solo valores del catálogo | Validación de datos | `=ListaProductosIDs` |
| Obtener el ID del encabezado | `INDICE` + `COINCIDIR` | `C4`, `C5`, `C6` |
| Traer precio y datos del SKU | `BUSCARV` | `G9`, `N9`, `O9`, `P9` |
| Calcular las líneas del ticket | Fórmulas en `A9:P13` | `I9 = F9*G9*(1-H9)` |
| Registrar la venta | Copiar como valores | `08_Ventas` + Actualizar todo |

# **Reto extra**

Captura una línea con `P0061` y cantidad `2`. Anota el precio, el descuento y el importe; después explica por qué el descuento depende del tipo de cliente y no de la cantidad.

# **Entregable**

Guarda el libro como `Apellido_Nombre_Bloque00.xlsx` y entrega una captura con:

- Los tres desplegables del encabezado funcionando.
- `E9:E10` con IDs válidos y cantidades en `F9:F10`.
- `A9:P13` con precio, descuento, importe, costo y utilidad.

**Listo cuando:** puedes explicar cómo un cambio en `B5` afecta `D5` y a todas las líneas, y por qué ninguna parte depende de VBA.
