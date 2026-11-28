---
title: "Reemplazo de datos: volver a cargar Ventas"
---

# **Objetivo**

Volver a mandar los datos al libro en desarrollo después de haberlos cargado
una primera vez. Al terminar, la tabla `Ventas` debe contener exactamente una
copia del CSV vigente: 15 columnas, 3,000 líneas y 1,200 tickets.

La idea central es **reemplazar, no agregar abajo**. El libro ya trae 3,000
líneas de detalle. Si pegas el archivo nuevo en `A3002`, tendrás 6,000 líneas,
los 1,200 tickets se duplican y todos los resúmenes se inflan.

Para esta práctica necesitas **Excel en español (México)**. Los argumentos de
las fórmulas se separan con coma, por ejemplo `=SI(A2>10,1,0)`.

# **Contexto: por qué se reemplaza**

| Acción sobre `A2:O3001` | Resultado en el libro |
|-------------------------|-----------------------|
| Suprimir contenidos y pegar desde `A2` | Una sola copia: 3,000 líneas |
| Pegar desde `A3002` | Dos copias: 6,000 líneas |
| Borrar la tabla y volver a crearla | Referencias rotas y `#REF!` |

Las tablas dinámicas, `SUMA`, `CONTAR.SI` y `CONTAR.SI.CONJUNTO` leen la tabla
completa. Si hay filas duplicadas, el total de ventas y el número de tickets
suben aunque el negocio no haya vendido más.

**Regla de oro:** el cuerpo de la tabla se reescribe; la fila de encabezados y
el nombre de la tabla no se tocan.

# **Hojas que intervienen**

| Hoja | Rol en el reemplazo |
|------|---------------------|
| `08_Ventas` | Tabla de hechos `Ventas`, oculta; aquí se reemplazan las 3,000 líneas |
| `02_Parametros` | Tablas maestras `Categorias`/`Generos` y listas dependientes de la caja |
| `03_Productos` | Catálogo de SKU con `IDCategoria`, `IDGenero`, `Categoria`, `Genero` y `Clave`; valida `IDProducto` |
| `04_Clientes` | Catálogo de clientes; valida `IDCliente` |
| `05_Vendedores` | Catálogo de vendedores; valida `IDVendedor` |
| `06_MetodosPago` | Catálogo de métodos de pago; valida `IDMetodoPago` |
| `07_Calendario` | Calendario; valida que cada `Fecha` exista |
| `09_Calculos` | Fórmulas de control y revisión de los totales |
| `10_Caja` | Operación diaria; no se reemplaza, consume los catálogos y las listas dependientes de `02_Parametros` |

`08_Ventas` está oculta a propósito para que el libro se abra en la caja o en el
dashboard sin exponer la tabla de hechos. Para mostrarla: **clic derecho en la
pestaña → Mostrar → `08_Ventas`**. Cuando termines, vuelve a ocultarla con
**clic derecho en la pestaña → Ocultar**. No elimines la hoja ni la tabla.

# **Método recomendado: consulta y Actualizar**

1. Muestra `08_Ventas` y comprueba que la tabla se llama `Ventas` en
   **Diseño de tabla → Nombre de tabla**.
2. Ve a **Datos → Desde texto/CSV → elegir archivo `datos\ventas.csv`** (o el
   CSV que te entreguen los otros CSV del proyecto).
3. En el cuadro de importación elige **Codificación: UTF-8** y **Delimitador:
   coma**. Así se conservan los acentos y no aparece mojibake.
4. Presiona **Transformar datos** (CX/CSUPD, Cambiar tipo). Revisa que `Fecha`
   sea fecha, `IDVenta` sea número y `Importe` sea número decimal; ajusta los
   tipos con **Transformar → Cambiar tipo** si hace falta.
5. En **Inicio → Cargar → Cargar en**, marca **Tabla existente** y selecciona
   `Ventas`. Confirmas así que la salida de la consulta va al lugar correcto.
6. De ahora en adelante, para volver a mandar datos usa **Datos → Actualizar
   todo**, o **clic derecho en la tabla → Actualizar**.

**Actualizar vuelve a ejecutar la consulta y reescribe por completo la salida
ya cargada.** No concatena una copia debajo de la anterior. Por eso no tienes
que borrar filas a mano cada vez que cambia el CSV.

**Nota:** si el CSV nuevo trae los mismos encabezados que la fila 1, la consulta
los respeta. Si vienen con otro nombre, Excel crea columnas nuevas y las
fórmulas estructuradas dejan de encontrar el campo.

# **Método manual: copiar y pegar**

Usa este método solo si no puedes crear la consulta.

1. Abre el CSV (o un TSV) y copia desde la fila 1 hasta la fila 3,001.
2. En `08_Ventas`, revisa que `A1:O1` tenga los 15 encabezados y que la tabla
   siga llamándose `Ventas`.
3. En el cuadro de nombres escribe `A2:O3001` y presiona Enter. Queda
   seleccionado **solo el cuerpo**, sin la fila de encabezados.
4. Presiona **Suprimir** y elige **Suprimir contenidos**. No elijas
   **Eliminar filas**.
5. Selecciona `A2` y pega con `Ctrl + V`. Si quieres solo valores, usa
   **Pegado especial → Valores**.
6. Si el archivo viene como TSV, copia el texto y pega en `A2`: Excel separa
   las columnas por tabulador. Comprueba que los datos queden de `A` a `O`.

| No hagas | Consecuencia |
|----------|--------------|
| Borrar la tabla | Las referencias `Ventas[Columna]` se vuelven `#REF!` |
| Borrar la fila 1 | Desaparecen los nombres de campo |
| Pegar en `A3002` | Se duplican los 1,200 tickets |
| Pegar en `A1` | Sobrescribes los encabezados |
| Usar Eliminar filas | La tabla se encoge y los rangos dejan de coincidir |

**Suprimir contenidos** limpia valores y deja la estructura; **Eliminar filas**
cambia el tamaño de la tabla. La diferencia importa porque las fórmulas, las
tablas dinámicas y el modelo apuntan al nombre `Ventas`.

# **Validación después del reemplazo**

Escribe estas pruebas en celdas libres de `09_Calculos`:

```excel
=CONTARA(Ventas[IDVenta])
```

```excel
=SUMAPRODUCTO(1/CONTAR.SI(Ventas[IDVenta],Ventas[IDVenta]))
```

```excel
=CONTAR.SI(Ventas[IDProducto],"")
```

```excel
=SUMA(Ventas[Importe])
```

| Fórmula | Resultado esperado | Qué comprueba |
|---------|--------------------|---------------|
| `=CONTARA(Ventas[IDVenta])` | 3000 | No hay líneas vacías ni pérdida de filas |
| `=SUMAPRODUCTO(1/CONTAR.SI(Ventas[IDVenta],Ventas[IDVenta]))` | 1200 | Hay 1,200 tickets distintos |
| `=CONTAR.SI(Ventas[IDProducto],"")` | 0 | Ninguna línea se quedó sin producto |
| `=SUMA(Ventas[Importe])` | 1787099.15 | El total no se duplicó |

`IDVenta` repetido es **normal**: es el folio del ticket, no la llave de cada
línea. Un ticket con tres artículos repite tres veces el mismo folio. Por eso
las líneas se cuentan con `CONTARA` y los tickets con `SUMAPRODUCTO` +
`CONTAR.SI`. En Microsoft 365 también sirve `CONTARA(UNICOS(...))`, pero se
deja fuera para mantener compatibilidad con versiones anteriores.

Para revisar fechas fuera del calendario:

```excel
=CONTAR.SI.CONJUNTO(Ventas[Fecha],"<"&MIN(Calendario[Fecha]),Ventas[Fecha],">"&MAX(Calendario[Fecha]))
```

Debe dar 0. Para localizar un registro específico usa `BUSCARX` o `BUSCARV`
contra los catálogos, el Autofiltro de la tabla para ver todas las líneas de un
ticket y `SI.ERROR` para mostrar "No existe" en lugar de `#N/A`.

| Función | Uso en esta práctica |
|---------|----------------------|
| `CONTARA` | Contar líneas con dato |
| `SUMAPRODUCTO` + `CONTAR.SI` | Contar tickets distintos sin `UNICOS`; `UNICOS` queda opcional en Microsoft 365 |
| `CONTAR.SI` | Detectar campos vacíos |
| `CONTAR.SI.CONJUNTO` | Detectar fechas fuera de rango |
| `SUMA` | Comparar el importe total |
| `BUSCARX`, `BUSCARV` | Traer datos de los catálogos |
| Autofiltro de tabla | Mostrar las líneas de un folio; `FILTRAR` solo en Microsoft 365, no en la caja |
| `SI.ERROR` | Evitar `#N/A` en las búsquedas |

# **Checklist final**

| Revisión | Resultado esperado |
|----------|--------------------|
| Columnas | 15, de `A` a `O` |
| Líneas de detalle | 3,000 |
| Tickets distintos | 1,200 |
| FK válidos | `IDProducto`, `IDCliente`, `IDVendedor`, `IDMetodoPago` y `Fecha` existen en su catálogo |
| Importe | `1787099.15` |
| Nombres | Sin mojibake: ni `Ã±` ni `Ã©` |
| Errores | Sin `#REF!` en fórmulas ni tablas dinámicas |
| Tabla | Se llama `Ventas` y no aparece `Ventas1` |

**Si traes exactamente los mismos CSV, los valores no cambian: solo se
reescriben igual.** Los totales y los resúmenes cambian solo si traes filas
nuevas, filas quitadas o importes distintos. Guarda el libro y actualiza el
dashboard antes de entregarlo.
