# Proyecto integrador del diplomado: "Mi Tienda de Ropa"

Documento índice para el instructor. El caso es una tienda de ropa con un punto de venta sencillo. Todo el diplomado gira alrededor del mismo negocio: se captura una venta, se calcula, se resume, se relaciona, se automatiza y se presenta.

## Estado final del paquete

- El contrato canónico está en `docs\01_modelo_relacional.md:10` y en los propios CSV entregables.
- Archivos limpios: `datos\categorias.csv` (6), `datos\generos.csv` (5), `datos\clientes.csv` (61), `datos\vendedores.csv` (6), `datos\metodospago.csv` (3), `datos\calendario.csv` (365), `datos\productos.csv` (80 SKU), `datos\ventas.csv` (3,000 líneas / 1,200 tickets). UTF-8 con BOM, separador de argumentos coma, funciones en español México.
- No existe `datos\variantes.csv`; Talla y Color viven en `productos.csv` junto con `PrecioCosto` y `PrecioVenta`.
- `datos_sucios` se deja sucio a propósito como ejercicio de limpieza.
- Cualquier cifra, fórmula o nombre anterior que aparezca más abajo describe el estado "antes" o el análisis histórico, no el paquete entregable.
- El entregable versionado es la caja legacy de `Tienda de ropa (en desarrollo).xlsx`. El prototipo con formulario dinámico vive en `Nueva carpeta\Tienda de ropa (en desarrollo) legacy.xlsm` y no forma parte del paquete.

Este documento reemplaza la versión anterior. El detalle está separado en cuatro documentos para que puedas preparar cada parte de la clase sin mezclar conceptos:

| Documento | Qué contiene | Cuándo usarlo |
|---|---|---|
| [`docs/00_diagnostico.md`](docs/00_diagnostico.md) | Análisis del archivo `DIPLOMADI.xlsx`: qué sirve, qué falla y por qué no alcanza para el curso | Antes de diseñar; también como ejemplo de "antes" en clase |
| [`docs/01_modelo_relacional.md`](docs/01_modelo_relacional.md) | Modelo lógico normalizado, modelo en estrella para Power Pivot, diccionario de datos, relaciones y medidas DAX | Para explicar el modelo y construir Power Pivot |
| [`docs/02_datos_y_archivos.md`](docs/02_datos_y_archivos.md) | Volúmenes, reglas para generar datos ficticios, organización de libros y hojas, convenciones y control de calidad | Para preparar los archivos y los datos antes del curso |
| [`docs/03_temario_y_clase.md`](docs/03_temario_y_clase.md) | Temario por bloques, actividades, caja legacy, plan de sesiones, rúbrica y guion de cierre | Para dar la clase |

---

## 1. La idea en una frase

Un solo caso, un solo libro que crece por capas y un cierre donde el participante cobra un ticket y ve cambiar el tablero. Ningún tema aparece "porque sí": cada herramienta resuelve un problema que surge en el propio proyecto.

```
Catálogos  →  Caja  →  Ventas  →  Modelo  →  Tablero
   │           │         │          │          │
 funciones   listas   tablas    Power Pivot  dashboard
 búsqueda   ligadas  dinámicas  relaciones   segmentaciones
 lógicas              gráficas   medidas
 texto
```

El hilo conductor es: **capturar → calcular → resumir → relacionar → automatizar → presentar**.

---

## 2. Alcance del caso

**Incluye**

- Una tienda de ropa de un solo local.
- Catálogos de productos vendibles (SKU), clientes, vendedores, categorías, métodos de pago y calendario.
- Ventas con varias líneas por ticket, descuentos por tipo de cliente y cantidad, y métodos de pago.
- Análisis de ventas por periodo, categoría, producto, vendedor, cliente y forma de pago.
- Margen y utilidad con el costo histórico guardado en la venta.
- Un dashboard de una pantalla y una caja legacy: `E9:E13` selecciona `IDProducto`, `F9:F13` captura cantidad y `A9:P13` calcula el ticket. El formulario dinámico se muestra solo como extensión opcional.

**No incluye** (se menciona como "hacia dónde seguir")

- Inventario completo, compras, proveedores y kardex. Se explican como módulo opcional en el modelo lógico.
- Devoluciones y cancelaciones completas. Se explican como extensión opcional.
- Facturación, impuestos reales, impresión térmica, usuarios y contraseñas.
- VBA y macros ejecutables en el entregable versionado. El prototipo con `agregarProducto` se deja fuera del paquete hasta que se alineen tablas, totales y el resto de macros.
- Power Query a fondo, DAX avanzado, conexión a bases de datos externas.

---

## 3. Decisiones de diseño que conviene tener claras

### 3.1 Un solo libro, varias capas

Para el curso se trabaja con **un solo libro** que va creciendo. Las hojas se separan por capas y se distinguen por color:

- Datos (catálogos y ventas).
- Cálculos (columnas con funciones y resúmenes).
- Operación (caja).
- Análisis (tablas y gráficas dinámicas).
- Presentación (dashboard).
- Apoyo (parámetros, diccionario, ayuda).

La razón es práctica: los enlaces entre libros se rompen, las rutas cambian y los participantes se pierden. Un solo libro es más robusto para el laboratorio.

Al final del curso se puede mostrar, como buena práctica, un libro de datos separado de un libro de tablero. Pero no se usa para el entregable.

### 3.2 Modelo lógico normalizado + modelo analítico en estrella

Son dos cosas distintas y conviene enseñarlas así:

- **Modelo lógico normalizado (3NF):** es el modelo "correcto" para operar. Separa productos de variantes, ventas de detalle, clientes de tipos de cliente, etc. Sirve para explicar normalización.
- **Modelo analítico en estrella:** es el que se implementa en Power Pivot. Una tabla de hechos (`Ventas`) y dimensiones (`Productos`, `Clientes`, `Vendedores`, `Calendario`, `MetodosPago`). Es una desnormalización deliberada para analizar rápido.

El detalle está en [`docs/01_modelo_relacional.md`](docs/01_modelo_relacional.md).

### 3.3 Caja legacy y prototipo

El entregable es `.xlsx` y no contiene VBA. En `10_Caja`, el encabezado usa `B4:B6` para vendedor, cliente y método de pago; sus IDs se calculan en `C4:C6`. El producto se elige por `IDProducto` en `E9:E13` desde `ListaProductosIDs`, la cantidad se captura en `F9:F13` y las cinco líneas de `A9:P13` se calculan con `BUSCARV`.

Solo existen cuatro nombres definidos: `ListaClientesNombres`, `ListaMetodosNombres`, `ListaProductosIDs` y `ListaVendedoresNombres`. La limitación de cinco líneas fijas se explica en [`docs/08_caja_formulario_productos.md`](docs/08_caja_formulario_productos.md), donde también se documenta el prototipo con `UNICOS`/`FILTRAR` y la macro `agregarProducto`. Ese prototipo es extensión opcional, no el entregable.

### 3.4 Los datos se guardan como "foto"

En la venta se guarda el precio y el costo del momento. Aunque el catálogo cambie mañana, la venta de hoy no cambia. Es el concepto de "foto del dato" y es una redundancia controlada, no un error de normalización.

---

## 4. Ruta de aprendizaje

| Bloque | Tema | Qué se construye | Archivo de rescate |
|---|---|---|---|
| 0 | Nivelación | Tablas con nombre, referencias, formatos, listas desplegables | `Tienda_00_Base.xlsx` |
| 1 | Funciones | Columnas de apoyo con búsqueda, lógicas, texto, fechas y resúmenes | `Tienda_01_Funciones.xlsx` |
| 2 | Tablas y gráficas dinámicas | Tablas dinámicas, gráficas, segmentaciones y límites | `Tienda_02_Dinamicas.xlsx` |
| 3 | Power Pivot | Modelo, relaciones, calendario y medidas | `Tienda_03_Modelo.xlsx` |
| 4 | Dashboard | Tablero de una pantalla con indicadores y filtros | `Tienda_04_Final.xlsx` |
| 5 | Caja legacy y cierre | Caja funcionando, demostración final | `Tienda_04_Final.xlsx` |

La carga sugerida y el plan de sesiones están en [`docs/03_temario_y_clase.md`](docs/03_temario_y_clase.md).

---

## 5. Entregables

**Tú preparas antes del curso**

1. Los datos ficticios validados.
2. Los cinco archivos de rescate.
3. El libro final probado en el mismo tipo de equipo del laboratorio.
4. El diccionario de datos y la guía de problemas frecuentes.
5. La rúbrica y los ejercicios.

**Cada participante entrega**

Un libro `Tienda_Ropa_Apellido_Nombre.xlsx` con:

- Tablas limpias y relacionadas.
- Hoja de cálculos con funciones.
- Al menos cuatro tablas dinámicas con gráficas y segmentaciones.
- Modelo de Power Pivot con relaciones, calendario y medidas.
- Dashboard de una pantalla.
- Caja legacy con selección de producto en `E9:E13`, cantidades en `F9:F13` y líneas calculadas en `A9:P13`.

---

## 6. Cómo usar estos documentos

1. Lee primero el diagnóstico para entender qué se puede rescatar del archivo actual y qué no.
2. Usa el modelo relacional para decidir las tablas, las llaves y las relaciones. No empieces a capturar datos hasta tener claro el modelo.
3. Usa la guía de datos y archivos para generar los datos, nombrar las tablas y armar los archivos de rescate.
4. Usa el temario para dar la clase y ajustar tiempos.
5. Al final, compara el "antes" (`DIPLOMADI.xlsx`) con el "después" (el libro final). Esa comparación es una de las mejores clases del diplomado.

---

## 7. Requisitos técnicos

Conviene confirmarlos en el laboratorio antes de empezar. Para el estado final canónico del paquete, consulta la sección "Estado final del paquete" al inicio de este documento.

| Herramienta | Requisito | Si no está |
|---|---|---|
| Power Pivot | Excel para Windows, Microsoft 365 o Professional Plus; el complemento debe aparecer en la cinta | Trabajar con tablas dinámicas normales o compartir el modelo con un compañero |
| `BUSCARX`, `FILTRAR`, `UNICOS` | Excel 2021 o Microsoft 365 | No los usa el entregable; usar `BUSCARV` o `INDICE` + `COINCIDIR`. El prototipo sí depende de `FILTRAR`/`UNICOS` |
| Caja legacy | Cuatro nombres definidos y validación de `ListaProductosIDs` en cualquier Excel de escritorio | No se necesita habilitar contenido; revisar que los nombres viajen en el archivo |
| Separador de funciones | Coma, según la configuración es-MX del paquete | No usar punto y coma en las fórmulas del material |
| Pantalla | Resolución suficiente para ver el dashboard en una sola pantalla | Ajustar el zoom y probar el diseño antes de la clase |

Power Pivot no está en todas las ediciones de Office (por ejemplo, algunas versiones "Hogar y Estudiantes") y en Excel para Mac o en la web no se puede crear ni editar el modelo de la misma manera. Verificarlo antes de prometer el bloque completo.

---

## 8. Pendientes que conviene definir antes de arrancar

1. Duración total y número de sesiones.
2. Versión de Excel y sistema operativo de los equipos.
3. Si los participantes usan equipos propios o compartidos.
4. Nivel real de entrada del grupo.
5. Si habrá presentación final del proyecto.
6. Si se incluye el módulo opcional de inventario o devoluciones.
