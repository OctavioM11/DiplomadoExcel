# Temario, actividades y plan de clase

Este documento convierte el proyecto en un curso. La idea es que cada bloque tenga una actividad concreta dentro del mismo caso, un reto corto y un entregable. Nada de "ahora abran un libro nuevo".

---

## 1. Mapa de herramientas y problemas del negocio

| Problema que aparece en la tienda | Herramienta | Bloque |
|---|---|---|
| "Quiero escribir un código y que Excel ponga solo el nombre y el precio" | `BUSCARX` / `BUSCARV` | 1 |
| "Quiero que el descuento se calcule solo según el tipo de cliente" | `SI`, `Y`, `O`, `SI.ERROR` | 1 |
| "Quiero resumir ventas por categoría o vendedor sin tabla dinámica" | `SUMAR.SI.CONJUNTO`, `CONTAR.SI.CONJUNTO` | 1 |
| "Quiero limpiar nombres y armar textos para el informe" | `ESPACIOS`, `NOMPROPIO`, `TEXTO`, `UNIRCADENAS` | 1 |
| "Tengo 3,000 líneas y quiero respuestas" | Tablas dinámicas | 2 |
| "Quiero verlo en gráficas y filtrar por mes o vendedor" | Gráficas dinámicas, segmentaciones, escala de tiempo | 2 |
| "No puedo contar tickets distintos ni usar varias tablas a la vez" | Power Pivot | 3 |
| "Quiero todo en una sola pantalla" | Dashboard | 4 |
| "Cada vez que cobro repito los mismos pasos" | Listas dependientes y fórmulas en `10_Caja` | 5 |

El hilo conductor es: **capturar → calcular → resumir → relacionar → automatizar con fórmulas → presentar**.

---

## 2. Bloques del curso

### Bloque 0. Nivelación (10 % del tiempo)

**Objetivo:** que todos puedan leer, escribir y mantener una tabla de Excel.

**Conceptos**

- Qué es una tabla de Excel (`Ctrl + T`) y por qué conviene usarla.
- Nombres de tabla y referencias estructuradas.
- Referencias relativas, absolutas y mixtas.
- Formatos de moneda, fecha, número y porcentaje.
- Ordenar, filtrar y congelar paneles.
- Validación de datos con listas desplegables.
- Formato condicional básico.

**Actividad en el proyecto**

- Revisar las tablas del libro base.
- Crear listas desplegables para vendedor, cliente y método de pago.
- Aplicar formatos a precios, fechas e importes.
- Resaltar ventas con importe alto y códigos inexistentes.

**Reto**

- Convertir una hoja de datos en tabla, nombrarla y usarla en una fórmula.

**Entregable**

- Libro base con tablas nombradas, formatos y listas.

**Checkpoint**

- La tabla crece al escribir debajo y las fórmulas la leen por nombre.

---

### Bloque 1. Funciones avanzadas (25 % del tiempo)

**Objetivo:** automatizar cálculos y preparar los datos para el análisis.

**Conceptos**

- Búsqueda: `BUSCARX`, `BUSCARV`, `INDICE` + `COINCIDIR`.
- Lógicas: `SI`, `Y`, `O`, `SI.ERROR`, `SI.CONJUNTO`.
- Agregación condicional: `SUMAR.SI.CONJUNTO`, `CONTAR.SI.CONJUNTO`, `PROMEDIO.SI.CONJUNTO`, `MAX.SI.CONJUNTO`.
- Texto: `TEXTO`, `CONCAT`, `UNIRCADENAS`, `IZQUIERDA`, `DERECHA`, `EXTRAE`, `LARGO`, `ESPACIOS`, `MAYUSC`, `MINUSC`, `NOMPROPIO`, `SUSTITUIR`. `DIVIDIRTEXTO`, `TEXTBEFORE` y `TEXTAFTER` solo si hay Microsoft 365.
- Fechas: `HOY`, `AHORA`, `AÑO`, `MES`, `DIA`, `DIASEM`, `NUM.DE.SEMANA`, `FECHA`, `FIN.MES`.
- Funciones dinámicas (tema opcional si hay Microsoft 365): `FILTRAR`, `UNICOS`, `ORDENAR`, `ORDENARPOR`, `SECUENCIA`. **No se usan en `10_Caja`**: la caja emplea `INDIRECTO` y nombres definidos para conservar compatibilidad.
- `IMPORTARDATOSDINAMICOS` para leer una tabla dinámica.
- Parámetros en una hoja aparte.

**Actividad en el proyecto**

- En la hoja `09_Calculos`, agregar columnas de apoyo a las ventas:
  - `Producto`, `Categoria`, `Genero`, `Talla`, `Color`, `Vendedor`, `TipoCliente`.
  - `Costo = Cantidad * CostoUnitario`.
  - `Utilidad = Importe - Costo`.
  - `Mes = TEXTO(Fecha,"mmmm")`.
  - `DiaSemana = TEXTO(Fecha,"dddd")`.
  - `DescripcionCompleta = NombreProducto & " / " & Talla & " / " & Color`.
- En la hoja `02_Parametros`, revisar `DescuentosTipoCliente` en `A11:B14` y las tablas maestras `Categorias`/`Generos`.
- En la hoja `10_Caja`, revisar la captura en cascada en `R4:W8` y las líneas calculadas en `A9:P13`.
- En una hoja de resumen, calcular ventas por categoría y por vendedor con `SUMAR.SI.CONJUNTO`.
- En una hoja de informe, armar frases con `TEXTO` y `UNIRCADENAS`.

**Fórmulas de referencia para la caja**

Encabezado: igual que antes, con `B4`, `B5` y `B6` como listas de apoyo y `C4`, `C5`, `D5`, `C6` calculados con `BUSCARV`.

Captura en `R4:W8` (ejemplo para la fila 4):

```excel
R4  Categoria:  lista =ListaCategorias
S4  Genero:     =INDIRECTO("Gen_"&SUSTITUIR(SUSTITUIR($R4," ","_"),"ñ","n"))
T4  Producto:   =INDIRECTO("Prod_"&SUSTITUIR(SUSTITUIR($R4," ","_"),"ñ","n")&"_"&SUSTITUIR(SUSTITUIR($S4," ","_"),"ñ","n"))
U4  Talla:      =INDIRECTO("Talla_"&SUSTITUIR(SUSTITUIR($T4," ","_"),"ñ","n"))
V4  Color:      =INDIRECTO("Color_"&SUSTITUIR(SUSTITUIR($T4," ","_"),"ñ","n")&"_"&SUSTITUIR(SUSTITUIR($U4," ","_"),"ñ","n"))
W4  Cantidad:   entero de 1 a 10
X4  IDProducto: =SI(O($T4="",$U4="",$V4=""),"",SI.ERROR(INDICE('03_Productos'!$A$2:$A$81,COINCIDIR($T4&"|"&$U4&"|"&$V4,'03_Productos'!$N$2:$N$81,0)),"")))
```

Líneas del ticket, filas 9 a 13: `E`, `F`, `N`, `O` y `P` reflejan `X`, `W`, `T`, `U` y `V` de la captura. `G`, `H`, `I`, `K`, `L` y `M` se calculan con `BUSCARV` sobre `03_Productos!$A$2:$N$81` y `02_Parametros!$A$11:$B$14`. Total del ticket: `=SUMA(I9:I13)`.

Nota: la caja evita `BUSCARX`, `FILTRAR` y `UNICOS` para funcionar en versiones anteriores; `BUSCARV` e `INDICE` + `COINCIDIR` son suficientes.

**Reto**

- Calcular el descuento correcto para un cliente Frecuente que lleva 2 piezas y para uno que lleva 3.
- Construir una frase de informe: "La categoría Playeras vendió $X, que representa Y % del total".

**Entregable**

- Hoja de cálculos completa, caja con fórmulas y resumen por categoría y vendedor.

**Checkpoint**

- Al cambiar la selección en `R4:W8`, se actualizan el ID en `X` y las líneas en `A9:P13`.
- Al cambiar el tipo de cliente, se actualiza el descuento.

---

### Bloque 2. Tablas y gráficas dinámicas (15 % del tiempo)

**Objetivo:** responder preguntas del negocio sin escribir fórmulas.

**Conceptos**

- Qué es una tabla dinámica y sus cuatro áreas: filas, columnas, valores, filtros.
- Agrupar fechas por mes, trimestre y año.
- Ordenar, filtrar y mostrar los 10 mejores.
- Mostrar valores como porcentaje del total.
- Gráficas dinámicas.
- Segmentaciones de datos y escala de tiempo.
- Límites de la tabla dinámica normal.

**Actividad en el proyecto**

En la hoja `11_Analisis`, crear al menos cuatro tablas dinámicas:

| Tabla dinámica | Filas | Valores | Gráfica |
|---|---|---|---|
| Ventas por categoría | `Categoria` | Suma de `Importe` | Barras |
| Ventas por mes | `Fecha` agrupada por mes | Suma de `Importe` | Línea o columnas |
| Productos más vendidos | `NombreProducto` (Top 10) | Suma de `Cantidad` | Barras horizontales |
| Ventas por vendedor y método de pago | `Vendedor` / `MetodoPago` | Suma de `Importe` | Columnas apiladas |

Agregar segmentaciones de categoría, vendedor y método de pago. Agregar una escala de tiempo sobre la fecha.

**El momento clave de la clase**

Intentar calcular tickets y ticket promedio con una tabla dinámica normal. No se puede resolver bien porque `IDVenta` se repite en cada línea. Ese es el gancho para Power Pivot.

**Reto**

- Responder: ¿cuál es la categoría con más ingresos?, ¿cuál vende más piezas?, ¿qué vendedor tiene el ticket promedio más alto?
- Mostrar la participación porcentual de cada categoría.

**Entregable**

- Cuatro tablas dinámicas con gráficas y segmentaciones.

**Checkpoint**

- Al filtrar por mes, todas las gráficas cambian.
- La tabla de productos muestra solo el Top 10.

---

### Bloque 3. Power Pivot (20 % del tiempo)

**Objetivo:** relacionar varias tablas y crear medidas que no se pueden hacer con una tabla dinámica normal.

**Conceptos**

- Modelo de datos.
- Tabla de hechos y tablas de dimensión.
- Llave primaria y llave foránea.
- Relaciones uno a muchos en la vista de diagrama.
- Tabla de calendario.
- Medidas en DAX: `SUM`, `DISTINCTCOUNT`, `DIVIDE`, `SUMX`.
- Diferencia entre columna calculada y medida.
- Contexto de fila y contexto de filtro (explicación sencilla).

**Actividad en el proyecto**

1. Agregar las tablas al modelo de datos.
2. Abrir Power Pivot → Administrar modelo de datos → Vista de diagrama.
3. Crear las cinco relaciones:
   - `Ventas[Fecha]` → `Calendario[Fecha]`
   - `Ventas[IDCliente]` → `Clientes[IDCliente]`
   - `Ventas[IDVendedor]` → `Vendedores[IDVendedor]`
   - `Ventas[IDProducto]` → `Productos[IDProducto]`
   - `Ventas[IDMetodoPago]` → `MetodosPago[IDMetodoPago]`
4. Marcar `Calendario` como tabla de fechas.
5. Ordenar `NombreMes` por `Mes` y `NombreDia` por `DiaSemana`.
6. Crear las medidas.
7. Crear una tabla dinámica desde el modelo en `12_Modelo`.
8. Comparar con la tabla dinámica normal: ocultar las columnas de apoyo de `09_Calculos` y verificar que los resultados son los mismos.

**Medidas mínimas**

| Medida | Fórmula |
|---|---|
| `Total Ventas` | `=SUM(Ventas[Importe])` |
| `Unidades` | `=SUM(Ventas[Cantidad])` |
| `Tickets` | `=DISTINCTCOUNT(Ventas[IDVenta])` |
| `Ticket Promedio` | `=DIVIDE([Total Ventas],[Tickets])` |
| `Costo Total` | `=SUMX(Ventas,Ventas[Cantidad]*Ventas[CostoUnitario])` |
| `Utilidad` | `=[Total Ventas]-[Costo Total]` |
| `Margen %` | `=DIVIDE([Utilidad],[Total Ventas])` |

**Reto**

- Agregar `Descuento Otorgado` y `Clientes Activos`.
- Comparar la utilidad calculada con el costo histórico contra la calculada con el costo actual. Explicar por qué difieren.

**Entregable**

- Modelo con cinco relaciones, calendario y siete medidas.
- Tabla dinámica desde el modelo.

**Checkpoint**

- `Tickets` da 1,200 y no 3,000.
- `Ticket Promedio` cambia al filtrar por vendedor.
- `Utilidad` usa el costo del momento de la venta.

---

### Bloque 4. Dashboard (15 % del tiempo)

**Objetivo:** presentar todo en una pantalla que se lea en cinco segundos.

**Conceptos**

- Diseño de una pantalla: jerarquía, color, espacio, alineación.
- Tarjetas de indicadores con `IMPORTARDATOSDINAMICOS`.
- Segmentaciones conectadas a varias tablas dinámicas.
- Gráficas dinámicas combinadas.
- Ocultar hojas de apoyo y proteger el tablero.
- Formato condicional para alertas.

**Actividad en el proyecto**

En la hoja `13_Dashboard`, armar:

```
┌──────────────────────────────────────────────────────────────┐
│ MI TIENDA DE ROPA – Tablero de ventas          [Actualizar]  │
├──────────────────────────────────────────────────────────────┤
│ [Total Ventas] [Tickets] [Ticket Prom.] [Utilidad] [Margen%] │
├───────────────┬──────────────────────────────────────────────┤
│ Segmentaciones│  Ventas por mes (línea / columnas)           │
│  - Año / Mes  │                                              │
│  - Categoría  ├───────────────────────┬──────────────────────┤
│  - Género     │ Top 10 productos      │ Ventas por categoría │
│  - Vendedor   │ (barras)              │ (barras o anillo)    │
│  - Método pago│                       │                      │
│               ├───────────────────────┼──────────────────────┤
│  [Exportar PDF]│ Ventas por vendedor  │ Ventas por día de la │
│               │                       │ semana               │
└───────────────┴───────────────────────┴──────────────────────┘
```

**Buenas prácticas**

- Una sola pantalla, sin scroll.
- Máximo cinco o seis visuales.
- Un solo tipo de letra.
- Colores consistentes: un color principal, uno de acento, grises.
- Sin gráficas 3D, sin sombras exageradas, sin pastel con muchas categorías.
- Etiquetas con unidades y periodo.
- Título con el nombre del negocio y la fecha de actualización.
- Pie con la fuente de datos.

**Reto**

- Agregar una tarjeta de "Participación de Playeras" y una alerta si el margen baja de un umbral.
- Conectar una segmentación a todas las tablas dinámicas del tablero.

**Entregable**

- Dashboard de una pantalla, con filtros y tarjetas.

**Checkpoint**

- Al cambiar una segmentación, cambian todos los visuales.
- Al actualizar, se reflejan las ventas nuevas.

---

### Bloque 5. Caja sin macros y cierre (15 % del tiempo)

**Objetivo:** capturar un ticket con listas dependientes y cerrar el proyecto con una demostración. No hay VBA, botones ni `.xlsm`.

**Conceptos**

- Tablas maestras `Categorias` y `Generos` en `02_Parametros`.
- Llaves foráneas `IDCategoria` e `IDGenero` en `Productos`.
- Nombres definidos directos y `INDIRECTO` para listas dependientes.
- `BUSCARV`, `INDICE` + `COINCIDIR` y validaciones de tabla.
- Pegado especial → Valores y Datos → Actualizar todo.

**Actividad en el proyecto**

- Revisar que `Categorias` y `Generos` sean tablas, no texto dentro de `Productos`.
- Capturar en `R4:W8`: categoría → género → producto → talla → color → cantidad.
- Comprobar que `X4:X8` devuelve el `IDProducto` correcto y que `A9:P13` se llena solo.
- Copiar `A9:P13`, pegar como valores al final de `08_Ventas` y actualizar el tablero.

**Entregable**

- Caja sin macros con cinco líneas calculadas y listas dependientes funcionando.

**Checkpoint**

- El participante captura un ticket, pega las líneas y el dashboard cambia después de actualizar.

---

## 3. Caja sin macros: alcance y limitaciones

### 3.1 Lo que se puede y lo que no

**Se puede hacer sin macros**

- Usar tablas maestras y llaves foráneas para dar de alta productos.
- Crear listas dependientes con nombres definidos e `INDIRECTO`.
- Calcular `IDProducto`, precio, descuento e importe con fórmulas.
- Copiar las cinco líneas calculadas y pegarlas como valores.
- Actualizar todo con el comando de Datos.

**No se puede hacer sin macros**

- Limpiar automáticamente producto, talla y color cuando cambia la categoría.
- Escribir nuevas filas en `08_Ventas` con un botón.
- Insertar un número variable de filas según las líneas del ticket.
- Mostrar mensajes personalizados de error.

**Decisión del curso:** la caja de práctica tiene **cinco líneas fijas**. Las líneas vacías se ignoran en el análisis. Si se quisiera un botón que escriba filas o que limpie la captura, se necesitaría VBA; queda fuera del entregable y se menciona solo como extensión posterior.

### 3.2 Mapa de la hoja `10_Caja`

Encabezado:

| Celda | Contenido |
|---|---|
| `B2` | Folio |
| `B3` | Fecha |
| `B4` / `C4` | Vendedor / IDVendedor |
| `B5` / `C5` / `D5` | Cliente / IDCliente / TipoCliente |
| `B6` / `C6` | Método de pago / IDMetodoPago |

Captura, filas 4 a 8:

| Columna | Contenido | Origen |
|---|---|---|
| R | `Categoria` | `ListaCategorias` |
| S | `Genero` | `Gen_Categoria` con `INDIRECTO` |
| T | `NombreProducto` | `Prod_Categoria_Genero` con `INDIRECTO` |
| U | `Talla` | `Talla_NombreProducto` con `INDIRECTO` |
| V | `Color` | `Color_NombreProducto_Talla` con `INDIRECTO` |
| W | `Cantidad` | Entero de 1 a 10 |
| X | `IDProducto` | `INDICE` + `COINCIDIR` sobre `Productos[Clave]` |
| Y | `Importe` | Cantidad × precio × (1 − descuento) |

Líneas calculadas, filas 9 a 13, columnas `A:P`. Las columnas `A:K` siguen el orden de la tabla `Ventas`; `L:M` son apoyo visual y `N:P` muestran nombre, talla y color.

Total del ticket: `I15`, con `=SUMA(I9:I13)`.

La tabla `Ventas` del curso no incluye `Hora`. Si quieres analizar horas pico, agrega `Hora` después de `Fecha`, agrega la columna en la captura y ajusta las fórmulas de `A9:P13`.

### 3.3 Revisar las listas dependientes

1. En `R4` elige una categoría, por ejemplo `Playeras`.
2. En `S4` comproba que el género ofrecido corresponda, por ejemplo `Unisex`.
3. En `T4` elige `Playera básica cuello redondo`.
4. En `U4` elige `S` y en `V4` elige `Negro`.
5. Escribe `1` en `W4` y confirma que `X4` devuelve `P0001`.
6. Repite en las filas 5 a 8 y revisa que `A9:P13` cambie sola.

### 3.4 Pasar las líneas a `Ventas`

1. Selecciona `A9:P13` en `10_Caja`.
2. Copia.
3. Muestra `08_Ventas` y selecciona la primera fila vacía de la tabla.
4. Pega con **Pegado especial → Valores**, solo en las columnas `A:O`.
5. Oculta `08_Ventas` y ejecuta Datos → Actualizar todo.

**Advertencia:** copia solo las líneas que quieras registrar. Si pegas las cinco filas, las vacías se convierten en filas vacías; las medidas las ignoran, pero `CONTAR.SI` sobre `IDProducto` dejará de dar cero.

### 3.5 Actualizar el tablero

1. Ve a Datos → Actualizar todo.
2. Recalcula con `F9` si hace falta.
3. Revisa `13_Dashboard`.

### 3.6 Exportar el tablero (opcional)

1. Ve a `13_Dashboard`.
2. Archivo → Exportar → Crear PDF/XPS.
3. Guarda el PDF en la carpeta del participante.

### 3.7 Compatibilidad

- El libro es `.xlsx`; no pide habilitar macros.
- Las listas usan nombres definidos e `INDIRECTO`, no `OFFSET`.
- La caja no usa `FILTRAR` ni `UNICOS`; esas funciones pueden enseñarse como tema opcional de Microsoft 365.

### 3.8 Lo que no se evalúa

- Escribir VBA.
- Grabar macros ni asignarlas a botones.
- Usar funciones dinámicas de Microsoft 365 en la caja.
- Modificar el generador `tools\build_tienda.py`.

---

## 4. Plan de sesiones

### 4.1 Ruta estándar: 8 sesiones de 3 horas (24 horas)

| Sesión | Bloque | Temas | Actividad | Entregable |
|---:|---|---|---|---|
| 1 | 0 | Tablas, referencias, formatos, listas | Revisar el libro base y preparar catálogos | Libro base ordenado |
| 2 | 1 | Búsqueda y lógicas | Fórmulas de la caja y descuentos | Caja con búsquedas |
| 3 | 1 | Agregación, texto y fechas | Hoja de cálculos y resumen | Resumen por categoría y vendedor |
| 4 | 2 | Tablas dinámicas | Cuatro tablas dinámicas | Tablas y gráficas |
| 5 | 2 | Gráficas, segmentaciones y límites | Segmentaciones y escala de tiempo | Análisis interactivo |
| 6 | 3 | Modelo y relaciones | Cargar tablas, relaciones, calendario | Modelo relacionado |
| 7 | 3 | Medidas y comparación | Siete medidas y tabla desde el modelo | Modelo con medidas |
| 8 | 4 y 5 | Dashboard y cierre | Tablero, caja con listas dependientes, demostración | Libro final `.xlsx` sin macros |

### 4.2 Ruta corta: 6 sesiones de 3 horas (18 horas)

| Sesión | Bloques | Qué se recorta |
|---:|---|---|
| 1 | 0 y 1 | Nivelación rápida y funciones de búsqueda |
| 2 | 1 | Lógicas, agregación y texto esencial |
| 3 | 2 | Tablas dinámicas y gráficas |
| 4 | 2 y 3 | Segmentaciones y modelo |
| 5 | 3 | Medidas esenciales |
| 6 | 4 y 5 | Dashboard y caja sin macros |

Se recortan las funciones dinámicas, la inteligencia de tiempo, la exportación a PDF y el análisis por hora.

### 4.3 Ruta completa: 10 sesiones de 3 horas (30 horas)

Agrega:

- Una sesión de limpieza de datos con funciones de texto y Power Query.
- Una sesión de dashboard avanzado y presentación.
- Una sesión de repaso y evaluación.

### 4.4 Reparto de tiempo dentro de cada sesión

| Momento | Tiempo | Qué pasa |
|---|---:|---|
| Repaso | 10 min | Qué vimos y qué sigue |
| Demostración | 20 min | El instructor muestra el resultado |
| Práctica guiada | 60 min | Todos hacen lo mismo, paso a paso |
| Reto | 40 min | Cada quien resuelve con menos ayuda |
| Puesta en común | 30 min | Se comparten resultados y errores |
| Cierre | 20 min | Entregable y tarea |

---

## 5. Rúbrica de evaluación

| Criterio | Peso | Evidencia | Insuficiente | Suficiente | Excelente |
|---|---:|---|---|---|---|
| Calidad de datos | 15 % | Tablas limpias, llaves únicas, sin huérfanos | Hay duplicados o huérfanos | Sin huérfanos, con algunos avisos | Todo validado y documentado |
| Funciones | 20 % | Caja y cálculos con búsqueda, lógicas, texto y resumen | Fórmulas incompletas | Fórmulas funcionando | Fórmulas parametrizadas y limpias |
| Tablas dinámicas | 15 % | Cuatro tablas con gráficas y segmentaciones | Menos de tres tablas | Cuatro tablas | Cuatro tablas bien diseñadas y conectadas |
| Power Pivot | 20 % | Modelo, relaciones, calendario y medidas | Faltan relaciones o medidas | Modelo funcionando | Modelo completo y explicado |
| Dashboard | 15 % | Una pantalla, indicadores, filtros, diseño | Dashboard incompleto | Dashboard funcional | Dashboard claro y bien diseñado |
| Caja sin macros | 10 % | `R4:W8` con listas dependientes y `A9:P13` calculadas | Listas vacías o líneas estáticas | Caja funcional | Caja limpia, compatible y bien explicada |
| Presentación | 5 % | Explica el flujo y los resultados | No explica | Explica lo básico | Explica con claridad y defiende decisiones |

---

## 6. Materiales y preparación

### 6.1 Antes del curso

- Confirmar la versión de Excel y si tiene Power Pivot.
- Confirmar que la caja solo necesita `INDIRECTO` y nombres definidos; `FILTRAR` y `UNICOS` son tema opcional de Microsoft 365.
- Probar las listas dependientes en el mismo tipo de equipo del laboratorio.
- Generar los datos y pasar el control de calidad.
- Preparar los cinco archivos de rescate.
- Preparar el libro final de solución.
- Imprimir o compartir el diccionario de datos.
- Preparar la rúbrica y los ejercicios.
- Tener una copia de los archivos en USB y en la nube.
- Confirmar que los nombres definidos de `02_Parametros` viajan en el archivo entregable.
- Revisar la resolución del proyector.
- Preparar tickets de ejemplo para la demostración.

### 6.2 Durante el curso

- Recordar el hilo conductor al inicio de cada bloque.
- Mostrar el "antes" y el "después" de cada herramienta.
- No avanzar sin el checkpoint.
- Guardar una versión al final de cada bloque.
- Dejar tiempo para los errores típicos.
- Pedir a los participantes que expliquen con sus palabras.

### 6.3 Después del curso

- Compartir el libro final y el diccionario.
- Pedir el entregable con nombre y apellido.
- Aplicar la rúbrica.
- Guardar una copia de los mejores trabajos como ejemplo.
- Anotar qué funcionó y qué se debe ajustar.

---

## 7. Qué se puede recortar si el tiempo aprieta

**Se puede recortar**

- Funciones dinámicas (`FILTRAR`, `UNICOS`, `ORDENAR`); son tema opcional y no intervienen en la caja.
- Inteligencia de tiempo (`DATEADD`, `TOTALYTD`).
- Exportación a PDF.
- Análisis por hora.
- Módulo de devoluciones e inventario.
- Limpieza de datos con Power Query.

**No conviene recortar**

- Relaciones del modelo.
- Medida de tickets (`DISTINCTCOUNT`).
- Tabla de calendario.
- Dashboard con segmentaciones.
- Caja sin macros (`R4:W8` + `A9:P13`).
- Demostración final.

Si se recorta lo primero, el hilo del curso se mantiene. Si se recorta lo segundo, el proyecto deja de ser un punto de venta integrado y vuelve a ser un conjunto de temas sueltos.

---

## 8. Guion de cierre

1. Abrir el libro final en la hoja `13_Dashboard`.
2. Mostrar los indicadores y filtrar por categoría y por mes.
3. Explicar qué significa cada indicador.
4. Ir a `10_Caja`.
5. Capturar un ticket de dos líneas con un cliente Frecuente.
6. Copiar `A9:P13` y pegar como valores en `08_Ventas`.
7. Ejecutar Datos → Actualizar todo.
8. Volver al dashboard y mostrar cómo cambió.
9. Abrir `12_Modelo` y mostrar el diagrama de relaciones documentado.
10. Mostrar las listas dependientes y explicar que usan `INDIRECTO` y nombres definidos, sin macros.
11. Cerrar con el hilo conductor: capturar → calcular → resumir → relacionar → automatizar → presentar.
12. Preguntar: "¿Qué otra pregunta del negocio podríamos responder con lo que construimos?".

---

## 9. Preguntas frecuentes del instructor

**¿Por qué no usamos `BUSCARV` dentro de Power Pivot?**
Porque las relaciones reemplazan las búsquedas. En el modelo, el nombre del producto se obtiene por la relación, no por una fórmula.

**¿Por qué el precio se guarda en la venta si ya está en el producto?**
Porque el precio puede cambiar y la venta de ayer no debe cambiar. Es una foto del dato.

**¿Por qué la tabla de hechos repite cliente, vendedor y fecha en cada línea?**
Porque es una tabla para analizar, no para capturar. La repetición es deliberada y hace que las consultas sean simples.

**¿Por qué no hay inventario?**
Porque el curso se enfoca en ventas y análisis. El inventario se explica como módulo opcional en el modelo lógico. Si se incluye, el proyecto se vuelve más largo y se aleja de los temas del diplomado.

**¿Por qué la caja no usa macros?**
Porque `R4:W8` y `A9:P13` resuelven el flujo con tablas, nombres definidos y fórmulas. El objetivo es que el archivo sea `.xlsx`, compatible y fácil de explicar; VBA queda como extensión posterior.

**¿Qué hago si un equipo no tiene Power Pivot?**
Puede trabajar con tablas dinámicas normales y compartir el modelo con un compañero. Se le sugiere Power BI como siguiente paso. No se debe frenar la clase por un equipo.

**¿Qué hago si no tienen `BUSCARX`?**
Usar `BUSCARV` o `INDICE` + `COINCIDIR`. La lógica es la misma y el ejercicio se adapta.

**¿Cómo actualizo el dashboard?**
Datos → Actualizar todo; no hay botón. Si hay conexiones externas, revisar que la ruta esté disponible.

**¿Se puede usar una sola hoja para todo?**
Se puede, pero es más difícil de mantener y de explicar. La separación por capas es parte de la enseñanza.

**¿El modelo en estrella es "menos normalizado"?**
Sí, y es a propósito. El modelo normalizado es para operar; la estrella es para analizar. No es un error, es una decisión de diseño.
