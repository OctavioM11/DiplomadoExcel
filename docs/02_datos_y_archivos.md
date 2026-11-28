# Datos, archivos y control de calidad

Este documento explica cómo preparar los datos ficticios, cómo organizar los libros y las hojas, y cómo revisar que todo esté consistente antes de la clase.

---

## 1. Volúmenes y rangos

| Tabla | Filas sugeridas | Detalle |
|---|---:|---|
| `Categorias` | 6 | Playeras, Blusas, Pantalones, Vestidos, Abrigos, Accesorios. Entregable en `datos/categorias.csv`; en el libro legacy son texto en `03_Productos!C` |
| `Generos` | 5 | Dama, Caballero, Unisex, Niño, Niña. Entregable en `datos/generos.csv`; en el libro legacy son texto en `03_Productos!D` |
| `Marcas` | 4 | Básica, Urbana, Elegante, Infantil |
| `Tallas` | 17 | XS, S, M, L, XL, XXL, 28, 30, 32, 34, 36, 38, 2, 4, 6, 8, 10 |
| `Colores` | 7 | Negro, Blanco, Azul, Rosa, Beige, Verde, Rojo |
| `Productos` (estilos) | 20 | 20 estilos distintos |
| `VariantesProducto` / `Productos` del modelo | 80 | 20 estilos × 4 combinaciones de talla/color |
| `TiposCliente` | 3 | Público general, Frecuente, Mayoreo |
| `Clientes` | 60 + `C000` | Incluye el cliente comodín |
| `Vendedores` | 6 | `V01` a `V06` |
| `MetodosPago` | 3 | Efectivo, Tarjeta, Transferencia |
| `Calendario` | 365 | Un año completo, por ejemplo 2025 |
| `Ventas` (hechos) | 3,000 líneas | 1,200 tickets con 2.5 líneas promedio |

**Rango de fechas:** 2025-01-01 a 2025-12-31. Un año completo permite mostrar tendencia, comparación de meses, trimestres y días de la semana. Si se usa el año en curso, el calendario debe cubrir hasta la última venta.

**Por qué 3,000 líneas:** es suficiente para que las tablas dinámicas y el modelo se sientan "reales", pero sigue siendo manejable en un equipo de laboratorio. Menos de 1,000 líneas se ve pobre; más de 10,000 no aporta nada al curso y hace más lento el archivo.

---

## 2. Reglas para generar los datos ficticios

Los datos deben tener patrones para que las gráficas cuenten una historia. Si todo es aleatorio, el dashboard no dice nada.

### 2.1 Estacionalidad mensual

| Mes | Peso aproximado | Historia |
|---|---:|---|
| Enero | 0.06 | Mes flojo después de fiestas |
| Febrero | 0.07 | Arranque lento |
| Marzo | 0.08 | Temporada de primavera |
| Abril | 0.09 | Sube la demanda |
| Mayo | 0.10 | Buen mes |
| Junio | 0.09 | Temporada de verano |
| Julio | 0.08 | Vacaciones |
| Agosto | 0.07 | Mes flojo |
| Septiembre | 0.08 | Regreso a clases |
| Octubre | 0.09 | Preparación de fin de año |
| Noviembre | 0.09 | Buen Fin |
| Diciembre | 0.10 | Mes fuerte por regalos |

Los pesos suman 1.00. Ajusta si quieres que diciembre sea el pico más claro.

### 2.2 Día de la semana

| Día | Peso aproximado |
|---|---:|
| Lunes | 0.12 |
| Martes | 0.12 |
| Miércoles | 0.13 |
| Jueves | 0.14 |
| Viernes | 0.16 |
| Sábado | 0.19 |
| Domingo | 0.14 |

Sábado es el día más fuerte. Esto permite una gráfica de ventas por día de la semana con una conclusión clara.

### 2.3 Hora del día (opcional)

| Franja | Peso aproximado |
|---|---:|
| 10:00 a 13:00 | 0.35 |
| 14:00 a 16:00 | 0.20 |
| 17:00 a 20:00 | 0.40 |
| 20:00 a 21:00 | 0.05 |

Si se incluye `Hora`, se puede hacer un análisis de horas pico. Si no, se omite y se explica como extensión.

### 2.4 Mezcla de categorías

| Categoría | Participación |
|---|---:|
| Playeras | 30 % |
| Blusas | 20 % |
| Pantalones | 20 % |
| Vestidos | 10 % |
| Abrigos | 10 % |
| Accesorios | 10 % |

Playeras es la categoría estrella. Sirve para mostrar concentración y para preguntar qué pasaría si se reduce el margen de esa categoría.

### 2.5 Mezcla de vendedores

| Vendedor | Participación |
|---|---:|
| V01 | 22 % |
| V02 | 20 % |
| V03 | 18 % |
| V04 | 16 % |
| V05 | 14 % |
| V06 | 10 % |

V06 vende menos. Sirve para una conversación sobre desempeño, sin que sea un caso extremo.

### 2.6 Mezcla de métodos de pago

| Método | Participación |
|---|---:|
| Efectivo | 45 % |
| Tarjeta | 40 % |
| Transferencia | 15 % |

### 2.7 Mezcla de tipos de cliente

| Tipo | Participación |
|---|---:|
| Público general | 50 % |
| Frecuente | 35 % |
| Mayoreo | 15 % |

### 2.8 Tamaño del ticket

| Líneas por ticket | Probabilidad |
|---:|---:|
| 1 | 30 % |
| 2 | 30 % |
| 3 | 20 % |
| 4 | 10 % |
| 5 | 7 % |
| 6 | 3 % |

Promedio aproximado: 2.5 líneas por ticket.

### 2.9 Cantidad por línea

| Cantidad | Probabilidad |
|---:|---:|
| 1 | 70 % |
| 2 | 20 % |
| 3 | 10 % |

### 2.10 Descuentos

| Regla | Descuento |
|---|---:|
| Público general | 0 % |
| Frecuente | 5 % |
| Mayoreo | 10 % |
| Promoción ocasional sobre el descuento base | Hasta 15 % |

Las reglas deben vivir en la hoja `Parametros`, no escritas dentro de las fórmulas.

### 2.11 Precios

- El costo debe ser entre 45 % y 60 % del precio de venta.
- Los precios de venta deben terminar en 9 o en 0: 99, 149, 199, 249, 299, 399, 499, 599, 799, 999, 1,199, 1,499.
- Los precios deben ser coherentes por categoría: accesorios más baratos, abrigos más caros.
- Redondea el costo a múltiplos de 5 o 10.

### 2.12 Reglas de consistencia

Antes de dar los datos por buenos:

1. Toda venta tiene al menos una línea.
2. Toda línea apunta a un producto que existe.
3. Toda venta apunta a un cliente, un vendedor y un método de pago que existen.
4. Toda fecha de venta existe en el calendario.
5. No hay llaves primarias duplicadas.
6. No hay cantidades cero o negativas.
7. No hay precios de venta menores al costo.
8. No hay textos con espacios al inicio o al final.
9. No hay valores inconsistentes en los catálogos.
10. El total de la venta coincide con la suma de sus líneas.

---

## 3. Datos de ejemplo para arrancar

Estos son ejemplos mínimos. El resto se puede generar siguiendo las reglas.

Las tablas de esta sección son referencia de diseño para explicar catálogos separados. El paquete entregable en `datos/*.csv` usa exactamente el contrato de `docs/01_modelo_relacional.md`: categorías y géneros tienen archivos propios (`categorias.csv`, `generos.csv`) y `productos.csv` guarda `IDCategoria`/`IDGenero`. El libro legacy guarda `Categoria` y `Genero` como texto en `03_Productos!C:D` y no incluye `Clave`. Tallas, colores y tipos de cliente siguen como texto en `productos.csv` y `clientes.csv`. `datos_sucios/` se mantiene sucio a propósito como ejercicio de limpieza.

### 3.1 Categorías

| IDCategoria | Categoria |
|---|---|
| C01 | Playeras |
| C02 | Blusas |
| C03 | Pantalones |
| C04 | Vestidos |
| C05 | Abrigos |
| C06 | Accesorios |

### 3.2 Géneros

| IDGenero | Genero |
|---|---|
| G01 | Dama |
| G02 | Caballero |
| G03 | Unisex |
| G04 | Niño |
| G05 | Niña |

### 3.3 Tallas

| IDTalla | NombreTalla | TipoTalla | Orden | Activo |
|---|---|---|---|---|
| TAL01 | XS | Adulto | 1 | Sí |
| TAL02 | S | Adulto | 2 | Sí |
| TAL03 | M | Adulto | 3 | Sí |
| TAL04 | L | Adulto | 4 | Sí |
| TAL05 | XL | Adulto | 5 | Sí |
| TAL06 | XXL | Adulto | 6 | Sí |
| TAL07 | 28 | Adulto | 7 | Sí |
| TAL08 | 30 | Adulto | 8 | Sí |
| TAL09 | 32 | Adulto | 9 | Sí |
| TAL10 | 34 | Adulto | 10 | Sí |
| TAL11 | 36 | Adulto | 11 | Sí |
| TAL12 | 38 | Adulto | 12 | Sí |
| TAL13 | 2 | Niño | 13 | Sí |
| TAL14 | 4 | Niño | 14 | Sí |
| TAL15 | 6 | Niño | 15 | Sí |
| TAL16 | 8 | Niño | 16 | Sí |
| TAL17 | 10 | Niño | 17 | Sí |

### 3.3 Colores

| IDColor | NombreColor | Activo |
|---|---|---|
| COL01 | Negro | Sí |
| COL02 | Blanco | Sí |
| COL03 | Azul | Sí |
| COL04 | Rosa | Sí |
| COL05 | Beige | Sí |
| COL06 | Verde | Sí |
| COL07 | Rojo | Sí |

### 3.4 Tipos de cliente

| IDTipoCliente | NombreTipoCliente | DescuentoBase | Activo |
|---|---|---|---|
| TC01 | Público general | 0 % | Sí |
| TC02 | Frecuente | 5 % | Sí |
| TC03 | Mayoreo | 10 % | Sí |

### 3.5 Métodos de pago

| IDMetodoPago | NombreMetodo | Activo |
|---|---|---|
| MP01 | Efectivo | Sí |
| MP02 | Tarjeta | Sí |
| MP03 | Transferencia | Sí |

### 3.6 Vendedores

| IDVendedor | NombreVendedor | Turno | FechaIngreso | Activo |
|---|---|---|---|---|
| V01 | Ana López | Matutino | 2023-02-15 | Sí |
| V02 | Carlos Ruiz | Vespertino | 2023-06-01 | Sí |
| V03 | María Torres | Matutino | 2024-01-10 | Sí |
| V04 | José Ramírez | Vespertino | 2024-03-20 | Sí |
| V05 | Laura Méndez | Mixto | 2024-08-05 | Sí |
| V06 | Diego Herrera | Vespertino | 2025-01-15 | Sí |

### 3.7 Clientes

| IDCliente | Nombre | ApellidoPaterno | ApellidoMaterno | IDTipoCliente | Genero | Municipio | Estado | FechaAlta | Activo |
|---|---|---|---|---|---|---|---|---|---|
| C000 | Público | General | | TC01 | No especificado | | | 2025-01-01 | Sí |
| C001 | María | Hernández | López | TC02 | Dama | Texcoco | México | 2024-03-12 | Sí |
| C002 | José | Martínez | García | TC03 | Caballero | Texcoco | México | 2023-11-05 | Sí |
| C003 | Ana | Pérez | Sánchez | TC02 | Dama | Chiconcuac | México | 2024-07-19 | Sí |
| C004 | Luis | Ramírez | Cruz | TC01 | Caballero | Texcoco | México | 2025-01-20 | Sí |

Nota: `C000` debe llamarse exactamente "Público general" en la columna `NombreCompleto` del modelo analítico. Si se separa en nombre y apellidos, se puede usar "Público" + "General".

### 3.8 Productos (modelo analítico, nivel SKU)

| IDProducto | NombreProducto | IDCategoria | IDGenero | Talla | OrdenTalla | Color | Marca | PrecioCosto | PrecioVenta | Activo |
|---|---|---|---|---|---|---|---|---|---|---|---|
| P0001 | Playera básica cuello redondo | C01 | G03 | S | 2 | Negro | Básica | 80 | 199 | Sí |
| P0002 | Playera básica cuello redondo | C01 | G03 | M | 3 | Negro | Básica | 80 | 199 | Sí |
| P0003 | Playera básica cuello redondo | C01 | G03 | L | 4 | Negro | Básica | 80 | 199 | Sí |
| P0004 | Playera básica cuello redondo | C01 | G03 | M | 3 | Blanco | Básica | 80 | 199 | Sí |
| P0005 | Blusa manga larga | C02 | G01 | S | 2 | Rosa | Urbana | 120 | 299 | Sí |
| P0006 | Blusa manga larga | C02 | G01 | M | 3 | Rosa | Urbana | 120 | 299 | Sí |
| P0007 | Pantalón recto | C03 | G02 | 30 | 4 | Azul | Urbana | 250 | 499 | Sí |
| P0008 | Pantalón recto | C03 | G02 | 32 | 5 | Azul | Urbana | 250 | 499 | Sí |
| P0009 | Vestido casual | C04 | G01 | M | 3 | Beige | Elegante | 300 | 699 | Sí |
| P0010 | Abrigo largo | C05 | G01 | L | 4 | Negro | Elegante | 550 | 1,199 | Sí |

`Categoria` y `Genero` no están en el CSV: el libro legacy los escribe como texto desde `categorias.csv` y `generos.csv`. Tampoco hay columna `Clave`; la combinación `NombreProducto|Talla|Color` identifica el SKU en los CSV.

En el modelo lógico, `P0001` es una variante y pertenece al producto `PRO001` "Playera básica cuello redondo". En el modelo analítico se aplana y se llama `Productos`.

---

## 4. Organización de libros y hojas

### 4.1 La decisión: un libro por capas, no un libro por tabla

**Recomendado para el curso:** un solo libro `.xlsx` con hojas separadas por capas. Las hojas de datos, cálculos y apoyo se pueden ocultar al final.

Razones:

- No hay enlaces entre libros que se rompan.
- El modelo de Power Pivot queda dentro del mismo archivo.
- Las listas de catálogo, nombres definidos y fórmulas viven en el mismo lugar; no hay VBA ejecutable, aunque el libro conserva botones legacy sin código.
- Es más fácil distribuir un solo archivo.
- El participante ve el flujo completo en un solo lugar.

**No recomendado:** un libro por tabla. Multiplica archivos, rompe relaciones y complica la clase.

**Para mostrar como buena práctica al final:** un libro de datos (`Tienda_Datos.xlsx`) y un libro de tablero (`Tienda_Tablero.xlsx`) conectados por Power Pivot. Se explica que en una empresa real los datos los administra una persona y el tablero otra, pero que en el curso se usa un solo libro por robustez. No se usa para el entregable.

`tools\build_tienda.py` genera los ocho CSV limpios y `Tienda de ropa (en desarrollo).xlsx` con esta misma estructura; ejecútalo cuando necesites recrear el paquete.

### 4.2 Estructura del libro final

| # | Hoja | Tipo | Contenido | Visible |
|---:|---|---|---|---|
| 1 | `00_Inicio` | Presentación | Portada, índice, instrucciones, versión | Sí |
| 2 | `01_Diccionario` | Apoyo | Tablas, columnas, tipos, reglas | Sí |
| 3 | `02_Parametros` | Apoyo | Descuentos y valores de apoyo | No |
| 4 | `03_Productos` | Datos | Catálogo de SKU | Sí |
| 5 | `04_Clientes` | Datos | Catálogo de clientes | Sí |
| 6 | `05_Vendedores` | Datos | Catálogo de vendedores | Sí |
| 7 | `06_MetodosPago` | Datos | Catálogo de métodos de pago | Sí |
| 8 | `07_Calendario` | Datos | Calendario | Sí |
| 9 | `08_Ventas` | Datos | Tabla de hechos | No |
| 10 | `09_Calculos` | Cálculos | Columnas con funciones y resumen | No |
| 11 | `10_Caja` | Operación | Punto de venta | Sí |
| 12 | `11_Analisis` | Análisis | Tablas y gráficas dinámicas | Sí |
| 13 | `12_Modelo` | Análisis | Tablas dinámicas del modelo | No |
| 14 | `13_Dashboard` | Presentación | Tablero | Sí |
| 15 | `14_Ayuda` | Apoyo | Problemas frecuentes y atajos | Sí |
| 16 | `15_DatosSucios` | Laboratorio | Datos inconsistentes para limpieza | No |

No es obligatorio tener las 16 hojas. Se pueden agrupar catálogos en una sola hoja si el grupo es muy principiante, pero una tabla por hoja es más limpio y más fácil de explicar.

La hoja `08_Ventas` agrega cuatro columnas de apoyo (`NombreProducto`, `Categoria`, `NombreVendedor`, `Mes`) para que las tablas dinámicas clásicas lean directo de la tabla de hechos. Esas columnas vienen en `ventas.csv`; al registrar un ticket, las líneas se pasan a `08_Ventas` con Pegado especial → Valores, sin macro.

### 4.3 Colores de pestaña

| Color | Tipo de hoja |
|---|---|
| Azul | Datos |
| Gris | Cálculos |
| Verde | Operación (caja) |
| Naranja | Análisis |
| Morado | Dashboard |
| Amarillo | Apoyo (parámetros, diccionario, ayuda) |

Los colores ayudan a que el participante se ubique y a que el instructor diga "vamos a la hoja azul de ventas" sin perder tiempo.

### 4.4 Archivos de rescate

| Archivo | Se entrega al iniciar | Contenido |
|---|---|---|
| `Tienda_00_Base.xlsx` | Bloque 0 | Catálogos y ventas limpias, sin fórmulas de apoyo |
| `Tienda_01_Funciones.xlsx` | Bloque 2 | Columnas de apoyo, parámetros y hoja de resumen |
| `Tienda_02_Dinamicas.xlsx` | Bloque 3 | Tablas y gráficas dinámicas básicas |
| `Tienda_03_Modelo.xlsx` | Bloque 4 | Modelo de Power Pivot, relaciones y medidas |
| `Tienda_04_Final.xlsx` | Bloque 5 y cierre | Dashboard, caja legacy y cierre |

Cada archivo es una foto del anterior más lo construido en el bloque. Si alguien se atrasa o se le descompone el archivo, empieza el siguiente bloque con tu versión.

### 4.5 Convenciones de nombres

**Tablas**

- En plural y sin prefijo: `Ventas`, `Productos`, `Clientes`, `Vendedores`, `MetodosPago`, `Calendario`.
- Si el curso usa prefijo `tbl`, sé consistente: `tblVentas`, `tblProductos`, etc. No mezcles.

**Columnas**

- PascalCase, sin espacios, sin acentos, sin paréntesis: `IDProducto`, `NombreProducto`, `PrecioVenta`, `FechaIngreso`.
- Llaves con el nombre de la entidad: `IDCliente`, `IDProducto`, `IDVendedor`, `IDMetodoPago`.
- Nada de `Nombre(s)`, `Precio Costo`, `Total Venta`, `Fechalngreso`.

**Hojas**

- Número al inicio para ordenar: `00_Inicio`, `03_Productos`, `13_Dashboard`.
- Sin espacios.
- Sin acentos.

**Archivos**

- `Tienda_Ropa_<Etapa>_<Version>.xlsx` para los rescates.
- `Tienda_Ropa_Apellido_Nombre.xlsx` para el entregable del participante.
- Sin espacios, sin acentos, sin "final final".

### 4.6 Qué se oculta y qué se protege

- Se ocultan `02_Parametros`, `08_Ventas`, `09_Calculos`, `12_Modelo` y `15_DatosSucios` en la versión final.
- Se protege el dashboard para que no se muevan gráficas y segmentaciones.
- No se protege `10_Caja` para poder editar `E9:F13` y conservar las validaciones de las listas.
- Se deja visible `00_Inicio`, `10_Caja`, `11_Analisis`, `13_Dashboard` y `14_Ayuda`.

---

## 5. Hoja de diccionario de datos

Además del diccionario en Markdown, conviene tener una hoja `01_Diccionario` en el libro. Es útil para el participante y para el instructor.

Plantilla:

| Tabla | Columna | Tipo | PK/FK | Descripción | Regla |
|---|---|---|---|---|---|
| `Ventas` | `IDVenta` | Entero | Dimensión degenerada | Folio del ticket | Se repite en cada línea |
| `Ventas` | `Fecha` | Fecha | FK `Calendario` | Fecha de la venta | Debe existir en el calendario |
| `Ventas` | `IDProducto` | Texto | FK `Productos` | SKU vendido | Debe existir en `Productos` |
| ... | ... | ... | ... | ... | ... |

La hoja se puede llenar a mano al inicio y sirve como entregable de documentación. No es indispensable para el dashboard, pero es una buena práctica y un buen ejercicio de orden.

---

## 6. Control de calidad

### 6.1 Revisión de llaves

**Llaves duplicadas en una dimensión**

```excel
=SUMAPRODUCTO(--(COUNTIF(Productos[IDProducto],Productos[IDProducto])>1))
```

Debe dar 0.

**Llaves nulas**

```excel
=COUNTBLANK(Productos[IDProducto])
```

Debe dar 0.

### 6.2 Revisión de huérfanos

Agrega una columna auxiliar en `Ventas`:

```excel
=SI(CONTAR.SI(Productos[IDProducto],[@IDProducto])=0,"Huérfano","OK")
```

Luego cuenta:

```excel
=CONTAR.SI(Ventas[ProductoExiste],"Huérfano")
```

Debe dar 0. Repite para `Clientes`, `Vendedores` y `MetodosPago`.

### 6.3 Revisión de fechas

```excel
=CONTAR.SI.CONJUNTO(Ventas[Fecha],"<"&MIN(Calendario[Fecha]))+CONTAR.SI.CONJUNTO(Ventas[Fecha],">"&MAX(Calendario[Fecha]))
```

Debe dar 0.

### 6.4 Revisión de cantidades y precios

```excel
=CONTAR.SI(Ventas[Cantidad],"<=0")
```

Debe dar 0.

```excel
=SUMAPRODUCTO(--(Productos[PrecioVenta]<Productos[PrecioCosto]))
```

Debe dar 0.

### 6.5 Revisión de tickets y líneas

En Excel normal, sin Power Pivot:

```excel
=SUMAPRODUCTO(1/COUNTIF(Ventas[IDVenta],Ventas[IDVenta]))
```

Ese cálculo da el número de tickets distintos, pero es pesado con muchas filas. Es solo para verificar. En Power Pivot se usa `DISTINCTCOUNT`.

Debe coincidir con el número de tickets esperado: 1,200.

Líneas esperadas: 3,000.

Promedio de líneas por ticket: `3,000 / 1,200 = 2.5`.

### 6.6 Revisión de totales

En el modelo lógico, el total del encabezado debe coincidir con la suma del detalle:

```excel
=SUMA(Ventas[Total])-SUMA(DetalleVentas[Importe])
```

Debe dar 0 solo si estás probando el modelo 3NF de referencia. En el paquete entregable hay una sola tabla de hechos, así que no hay doble total que comparar.

### 6.7 Revisión en Power Pivot

Crea una tabla dinámica de control con:

- `Total Ventas` = `SUM(Ventas[Importe])`
- `Tickets` = `DISTINCTCOUNT(Ventas[IDVenta])`
- `Lineas` = `COUNTROWS(FILTER(Ventas,LEN(TRIM(Ventas[IDProducto]))>0))`
- `Ticket Promedio` = `DIVIDE([Total Ventas],[Tickets])`

Compara contra los totales de Excel. Deben coincidir.

Para verificar huérfanos en el modelo:

```dax
Filas sin producto :=
SUMX(
    Ventas,
    IF(ISBLANK(RELATED(Productos[IDProducto])),1,0)
)
```

Debe dar 0. Repite con las otras dimensiones.

### 6.8 Lista de verificación rápida

| Revisión | Resultado esperado |
|---|---|
| Llaves duplicadas en dimensiones | 0 |
| Llaves nulas | 0 |
| Huérfanos en ventas | 0 |
| Fechas fuera del calendario | 0 |
| Cantidades menores o iguales a cero | 0 |
| Precio de venta menor al costo | 0 |
| Tickets distintos | 1,200 |
| Líneas | 3,000 |
| Promedio de líneas por ticket | 2.5 |
| Total de ventas contra detalle | 0 de diferencia |

---

## 7. Problemas frecuentes y cómo resolverlos

| Problema | Causa probable | Solución |
|---|---|---|
| No aparece Power Pivot | Edición de Office o complemento deshabilitado | Opciones → Complementos → Complementos COM → Power Pivot |
| La relación no se puede crear | Llaves duplicadas o tipos distintos | Revisar unicidad y tipo de dato |
| La relación "no encuentra" los datos | Espacios al final o mayúsculas inconsistentes | `ESPACIOS`, `MAYUSC`, o limpiar con Power Query |
| Los meses salen en orden alfabético | Falta ordenar por `Mes` | En Power Pivot: Ordenar por columna |
| La tabla dinámica no muestra la venta nueva | Falta actualizar | Datos → Actualizar todo; no hay botón |
| La lista de productos no muestra opciones | Falta `ListaProductosIDs` o cambió el rango | Revisar los cuatro nombres definidos y `03_Productos!$A$2:$A$81` |
| `BUSCARX` no existe | Excel anterior a 2021 | Usar `BUSCARV` o `INDICE` + `COINCIDIR` |
| Las fórmulas piden `;` en lugar de `,` | Configuración regional distinta de es-MX | Configurar Excel en español México; el material usa coma y no se reescribe con punto y coma |
| Folio repetido | La tabla de ventas quedó vacía o con texto en el folio | Revisar `MAX(Ventas[IDVenta])` y el tipo de dato |
| El dashboard no cambia | Segmentación no conectada o modelo sin actualizar | Conexiones de informe y Actualizar todo |
| `#¡DIV/0!` en ticket promedio | No hay tickets en el filtro | Usar `DIVIDE` |
| El total del ticket no coincide | Se sumó mal el detalle o hay líneas huérfanas | Revisar totales y huérfanos |
| La tabla de hechos tiene filas vacías | Se pegaron líneas vacías desde `10_Caja` | Ignorarlas en medidas o borrarlas a mano; no hay macro de limpieza |
| El archivo se puso lento | Demasiadas columnas calculadas o fórmulas volátiles | Quitar columnas de apoyo, usar medidas |
| Se rompió una relación al renombrar una tabla | Power Pivot no actualizó el nombre | Revisar el modelo y volver a crear la relación |

---

## 8. Generación de datos: opciones

**Opción A: a mano en Excel.** Sirve para 20 o 30 filas, no para 3,000. No se recomienda para el curso.

**Opción B: con fórmulas de Excel.** Se puede hacer una tabla de 3,000 filas con `ALEATORIO.ENTRE`, `BUSCARX`, `SI` y `ORDENAR`. Es un ejercicio interesante, pero consume tiempo de clase y no es el objetivo.

**Opción C: con un script.** Es la forma más rápida y confiable para generar 3,000 líneas con integridad referencial. El instructor lo corre una vez, revisa el resultado y guarda el archivo base. Si se necesita, se puede preparar un generador en Python con `openpyxl` o en Power Query.

Para el curso, la recomendación es la **opción C** para el instructor y la **opción B** solo como demostración opcional. Lo importante es que los datos tengan patrones y que pasen el control de calidad de la sección 6.
